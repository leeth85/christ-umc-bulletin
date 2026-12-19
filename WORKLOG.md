# WORKLOG — Christ UMC Digital Bulletin

## 2026-12-19 (Google Sheets 웹앱 연결 완료)
- **사용한 도구**: Antigravity + Aside Browser + Git/GitHub CLI
- **바꾼 내용**:
  - 새 구글 스프레드시트(`Christ UMC Digital Bulletin & Attendance`) 및 바인딩된 Apps Script(`Christ UMC Bulletin Backend`) 생성, `GoogleSheets_Code.gs` 배포(`Execute as: Me`, `Who has access: Anyone`)
  - 배포된 `/exec` 웹앱 URL을 `docs/index.html`의 `store.globalWebhook`에 연결 및 릴리스 버전 갱신(`20261219-cumc-4`)
- **다음 할 일**:
  - Admin 모드에서 `Private Sheet Admin Key` 최초 설정, 이메일 라우팅·주일 리포트 스케줄 저장 및 Admin 기본 비밀번호 변경
  - 원하실 경우 전용 PDF 드래그&드롭 주보 발행 페이지(관리자용) 구축 및 이번 주 실제 주보 업데이트

## 2026-12-19 (2차 — 10:00 AM Sanctuary 단일 예배 전환 & 방문자 자동화 Connect Card 직결)
- **사용한 도구**: Antigravity (Node syntax check, Aside mobile 390px QA, Git/GitHub)
- **바꾼 내용**:
  - `docs/index.html` 예배 시간·장소를 **`10:00 AM Sanctuary (Door #2)`** 단일 예배로 통일(`serviceInfo` 및 `serviceOptions`: `["10:00 AM Sanctuary", "Online Worship"]`, 기존 8:00 AM·Dining Room·Youth Room 제거)하고 `deploymentTimestamp`를 갱신해 기존 기기 캐시 자동 업데이트 적용
  - 온라인 주보의 **Digital Connect Card** UI와 `submitConnectCard()`를 **Christ UMC 방문자 자동화 시스템(Google Form)**과 1:1 직결(First/Last Name, Email, Phone, Mailing Address, Contact 선호, First-time 여부, 7개 사역 관심사 + Kids 이름·나이, 기도제목, Permission 동의 체크박스 모두 매핑 + `heard`에 `Online Bulletin (10:00 AM Sanctuary)` 자동 태깅)
  - Connect Card 상단에 Pastor Caleb 환영 영상(`I'm New` 페이지) 바로가기 안내 추가
- **다음 할 일**:
  - 주보에서 본인 이메일로 Connect Card 1회 테스트 제출해 방문자 시트 기록 및 Pastor Caleb 다음날 아침 환영 이메일 정상 발송 확인
  - `christumc/index.html`에서도 8:00 AM 표기 제거 여부 확인

## 2026-12-19
- **사용한 도구**: Antigravity (Playwright headless mobile Chrome 테스트, Node/Python 검증, Git/GitHub CLI)
- **바꾼 내용**:
  - 전체 앱 버그·보안 감사 후 7가지 핵심 버그/취약점 수정 (`docs/index.html`, `GoogleSheets_Code.gs`):
    1. 초기 로드 시 `handleLogoError is not defined` JS 오류 수정
    2. 출석 체크인 날짜를 주보 발행일 대신 **실제 예배 당일 로컬 날짜**로 기록하도록 수정 (주보가 지난 주 날짜여도 당일 출석으로 정상 집계)
    3. `First-Time Guest`로 등록한 교인이 다음 주 재방문 시 자동으로 `Returning Guest`로 전환되도록 수정 (매주 첫 방문자로 중복 집계 방지)
    4. 이름·예배명에 아포스트로피(`O'Brien`, `O'Neil` 등)가 들어갈 때 `onclick` 구문이 깨지는 이스케이프 버그 수정 (`jsArg`)
    5. 데스크톱 PC 브라우저에서 불필요한 모바일 설치 배너가 뜨지 않도록 정리
    6. Google Sheets 날짜 셀 자동 변환으로 통계 조회(`readAttendanceRecords_`, `readHeadcountsForDate_`)가 0으로 누락되는 버그 수정 및 일요일 자동 리포트의 과거 날짜 오발송 방지
    7. Google Sheets 웹앱 보안 강화: 개인 이메일 하드코딩(오타 포함)을 공개 HTML에서 완전 제거하고, 비공개 `Private Sheet Admin Key`로 통계 조회·종이출석 입력·삭제·이메일 설정 보호 + 스팸 릴레이 방지 일일 발송 한도 적용
- **다음 할 일**:
  - Google Sheets 스프레드시트 생성 및 `GoogleSheets_Code.gs` Apps Script 웹앱(`/exec`) 배포 후 URL 연결
  - Admin 모드에서 `Private Sheet Admin Key` 설정 및 이메일 자동화·주일 리포트 테스트
  - Admin 기본 비밀번호 변경 및 이번 주 실제 주보(12월) 내용 업데이트

## 2026-11-24
- **사용한 도구**: Antigravity
- **바꾼 내용**:
  - 아이폰(Safari)·안드로이드(Chrome) 홈 화면 추가 가이드 배너 및 모달 구현
  - 컨넥트 카드·첫 방문자 환영 이메일 및 기도제목(목회자 전용 비밀보장 포함)·심방/RSVP 즉시 이메일 자동화 추가
  - 연령대별(Adult / Young Adult / Youth / Child) 원터치 가족 출석 체크인, 어드민 통계 대시보드, 종이 출석부 통합 및 주일 자동 이메일 리포트 추가
- **다음 할 일**:
  - 버그 점검 및 Google Sheets 연동 마무리

## 2026-11-23
- **사용한 도구**: Antigravity
- **바꾼 내용**:
  - Christ UMC 영문 디지털 주보 앱 구축, Tithe.ly 헌금·YouTube 생중계 연동, GitHub Pages(`/docs`) 배포, 인쇄용 QR 코드 사인 생성
- **다음 할 일**:
  - 원터치 출석 체크인 및 Google Sheets 자동화 구축
