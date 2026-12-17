// 명령줄 변환기 — 화면 없이 원본 파일들을 편집기 결과 파일(통장변환결과와 같은 모양)로 만든다.
// 세무프로그램 [📂 통장 가져오기]가 증권사 원본을 바로 읽을 때 부른다(세무프로그램 HANDOFF 8, 2026-12-15 사용자 "추천대로").
// 엔진(engine/)·사전(dictionary/institutions.js)은 화면과 같은 것을 그대로 쓴다 — 사전을 두 벌 두지 않는다.
//
// 사용: node tools/convert-cli.js --결과 <결과.xlsx> --요약 <요약.json> [--넣기 "<계좌명>"]... <원본 파일>...
//  - 결과 파일에 넣는 계좌: 상태가 '자동 완료'(ready)·'현금거래 없음'(nocash)인 것만. 그 밖(확인 필요·잔액 불일치·실패)은
//    --넣기 로 계좌명을 적었을 때만 넣는다(화면에서 '넣기' 체크를 사람이 켜는 것과 같음). 넣을 계좌가 하나도 없으면 결과 파일을 만들지 않는다.
//  - 요약(JSON): 엔진·사전 판, 계좌마다 상태·줄 수·잔액·확인 사유·넣었는지. 원본 파일은 읽기만 한다.
//  - 끝 코드: 0 = 됨(넣지 않은 계좌가 있어도), 2 = 사용법·파일 문제, 1 = 그 밖 오류.
'use strict';
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');

const root = path.resolve(__dirname, '..');
const XLSX = require(path.join(root, 'node_modules', 'xlsx'));
XLSX.set_cptable(require(path.join(root, 'node_modules', 'xlsx', 'dist', 'cpexcel.js')));

const AUTO_INCLUDE = new Set(['ready', 'nocash']);
const STATUS_LABEL = { ready: '자동 완료', review: '확인 필요', mismatch: '잔액 불일치', fail: '실패', nocash: '현금거래 없음', confirmed: '사용자 확인' };
const ENGINE_FILES = ['engine/engine.js', 'engine/securities-legacy.js', 'engine/convert.js', 'engine/dictionary.js'];

function parseArgs(argv) {
  const a = { out: null, summary: null, include: [], files: [] };
  for (let i = 0; i < argv.length; i++) {
    const k = argv[i];
    if (k === '--결과' || k === '--out') a.out = argv[++i];
    else if (k === '--요약' || k === '--summary') a.summary = argv[++i];
    else if (k === '--넣기' || k === '--include') a.include.push(String(argv[++i] || ''));
    else if (k.startsWith('--')) throw new Error(`모르는 옵션: ${k}`);
    else a.files.push(k);
  }
  if (!a.summary) throw new Error('--요약 <요약.json> 을 적어 주세요');
  if (!a.files.length) throw new Error('원본 파일을 하나 이상 적어 주세요');
  return a;
}

function fingerprint() {
  const h = crypto.createHash('sha256');
  ENGINE_FILES.forEach(f => h.update(fs.readFileSync(path.join(root, f))));
  return h.digest('hex').slice(0, 12);
}

const num = v => (typeof v === 'number' && isFinite(v) ? Math.round(v) : null);

function run(args) {
  require(path.join(root, 'dictionary', 'institutions.js'));
  const dictionary = globalThis.BANKBOOK_DICTIONARY;
  const E = require(path.join(root, 'engine', 'engine.js'));
  require(path.join(root, 'engine', 'securities-legacy.js'));
  const C = require(path.join(root, 'engine', 'convert.js'));
  for (const f of args.files) if (!fs.existsSync(f)) throw Object.assign(new Error(`파일이 없습니다: ${f}`), { code: 2 });

  const results = args.files.flatMap(f => E.analyzeFile(XLSX, new Uint8Array(fs.readFileSync(f)), path.basename(f), dictionary));
  const accounts = C.buildAccounts(results, dictionary);
  const want = new Set(args.include);
  const seen = {};
  accounts.forEach(a => {
    seen[a.title] = (seen[a.title] || 0) + 1;
    a.include = !!(a.output && a.output.sheet) && (AUTO_INCLUDE.has(a.status) || want.has(a.title));
  });
  const included = accounts.filter(a => a.include);
  if (included.length && args.out) {
    const wb = C.buildWorkbook(XLSX, accounts, {});
    fs.mkdirSync(path.dirname(path.resolve(args.out)), { recursive: true });
    XLSX.writeFile(wb, args.out);
  }
  const summary = {
    ok: true,
    editor: { engine: fingerprint(), dictionaryVersion: dictionary.version ?? null, dictionaryUpdatedAt: dictionary.updatedAt ?? null },
    result: included.length && args.out ? path.resolve(args.out) : null,
    files: args.files.map(f => path.resolve(f)),
    unknownInclude: [...want].filter(t => !seen[t]),
    accounts: accounts.map(a => {
      const v = (a.output && a.output.verification) || {};
      return {
        title: a.title, file: a.fileName, sheet: a.sheetName || '', kind: a.kind === 'bank' ? '은행' : a.kind === 'securities' ? '증권' : '',
        institution: a.institution || '', account: a.account || '', status: a.status, statusLabel: STATUS_LABEL[a.status] || a.status,
        rows: a.output && a.output.sheet ? a.output.sheet.length - 1 : 0, included: a.include, duplicateTitle: seen[a.title] > 1,
        base: num(v.baseBalance), end: num(v.calculated), original: num(v.original), mismatch: v.mismatchCount ?? null,
        reasons: [...(a.status === 'mismatch' ? [`잔액이 원본과 ${v.mismatchCount ?? '?'}곳 안 맞음(계산 기말 ${num(v.calculated)?.toLocaleString('ko-KR') ?? '-'} · 원본 기말 ${num(v.original)?.toLocaleString('ko-KR') ?? '-'})`] : []),
          ...(a.reviewReasons || []), ...((a.output && a.output.reviewReasons) || []), ...((a.output && a.output.issues) || []),
          ...((a.output && a.output.error) ? [a.output.error] : []), ...(a.messages || [])].map(String).slice(0, 8),
        basis: a.basis || ''
      };
    })
  };
  fs.writeFileSync(args.summary, JSON.stringify(summary, null, 1), 'utf8');
  return summary;
}

if (require.main === module) {
  let args;
  try { args = parseArgs(process.argv.slice(2)); } catch (e) { console.error(e.message); process.exit(2); }
  try {
    const s = run(args);
    s.accounts.forEach(a => console.log(`${a.included ? '넣음' : '뺌  '}\t${a.statusLabel}\t${a.title}\t${a.rows}줄`));
    console.log(s.result ? `결과: ${s.result}` : '결과 파일 없음(넣을 계좌가 없음)');
  } catch (e) {
    console.error(e.message);
    process.exit(e.code === 2 ? 2 : 1);
  }
}

module.exports = { parseArgs, run, AUTO_INCLUDE };
