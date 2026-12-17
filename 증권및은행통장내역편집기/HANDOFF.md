# HANDOFF — 통합 통장내역 편집기

- 작업 ID: 20261217-044
- 마지막 갱신: 2026-12-17 (KST)
- 상태: (044) 사람이 은행을 고르면 잔액 열 없는 입금·출금 내역도 은행형(확인 필요), 입출금 줄에 잔액이 없을 때 입출금외 정산 줄(주식매도입금 등) 잔액을 기준점으로(기초잔액 역산·검증), 사전 v38(한국투자 형식2 타사이체입고 = 제거), tests/run-settlement-anchor.js. GitHub 미반영. (043) 명령줄 변환기 tools/convert-cli.js — 세무프로그램 [통장 가져오기]가 증권사 원본을 이 엔진·사전으로 바로 바꿔 읽음. **엔진·결과 시트 모양을 바꾸면 tests/run-cli.js 와 세무프로그램 tests/test_editor_bridge.py 를 함께 돌릴 것.** (042) 입출금외(제거) 거래 비용으로 예수금이 0이 될 때 비용 출금 행이 빠지던 문제 수정(042, 유진 출고 수수료, tests/run-removal-zero.js). GitHub 미반영. 이전: 다운로드 파일에 `증권거래상세` 시트 추가(041, 세무프로그램 주식 설계 편1 — 원본 거래별 결과 줄 번호·정산금액, 결과 6열 그대로). GitHub 에는 아직 안 올림(요청 시). 이전: 사전 v37 반영·업로드(040, ilsintax/work 2553c88). 웹페이지(HTML) xls 글자 날짜가 하루 앞당겨지던 문제 수정(038, keepHtmlDateText·tests/run-html-date.js). 이전: 사전 v34(037, 대신 현금매도 형식만 입금·공통 분류 제외) GitHub 업로드. 이전: NH 한 줄 외화매도 처리(036)·사전 v33(016e762).
- 작업 컴퓨터: 사무실 PC (Windows 11, SynologyDrive 동기화 폴더)
- 마지막 작업본: index.html, engine/(engine.js, convert.js, dictionary.js, securities-legacy.js), dictionary/institutions.js(구조 2, 내용 버전 22) — 다음 작업 시작 시 sha256sum 으로 확인
- 사용자 확인 완료: 키움해외 원화 입금 누락 = 입금·출금 중 하나만 조회한 파일(20261110-016). 맞추려면 "전체"로 다시 받기
- 사용자 확인 완료: (계좌번호) 거래내역 = 미래에셋증권 → 형식2로 사전 기록(20261111-021)
- 다음 단계
  1. GitHub 업로드 — 올릴 파일은 README "GitHub에 올리는 파일" 참고(공개/비공개·저장소 이름 결정 대기), iM증권 형식 배포 사전 반영 여부
- 명령: `npm run test:all`, `npm run check-dictionary [-- 파일]`, `npm run check-publish`, `npm run analyze -- <파일>`, 백업 `bash tools/backup.sh <작업명> <작업ID> <파일...>`
- Node 경로: bash 에서는 `export PATH="/c/Program Files/nodejs:$PATH"` 필요
- 알려진 문제: 편집기 화면에 [은행형으로 읽기] 단추는 없음(통장변환도우미에만, 편집기는 기관 칸에서 은행 고르기). 통화 분리 설정은 키움 해외 형식1에만 있음. 은행형은 하루 단위 검증·잔액 보정 없음. 잔액 0 + 금액 있는 행은 기존 엔진 규칙상 기준점 아님. 공통 백업 도구 실행 불가(대체 방식). 테스트는 샘플이 있는 PC에서만.
- 동기화: SynologyDrive. 다른 PC는 Node 설치 후 `npm install`.
