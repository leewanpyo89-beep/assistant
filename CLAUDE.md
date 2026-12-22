# CLAUDE.md

이 저장소에서 작업할 때 참고하는 프로젝트 안내입니다.

## 프로젝트 개요

**내 통합 비서**: 가계부와 일정을 한 화면에서 관리하는 개인용 모바일 웹앱(PWA)입니다.
빌드 도구나 패키지 없이 정적 파일만으로 동작하며, 데이터는 사용자가 따로 배포한
**Google Apps Script 웹앱**(`https://script.google.com/macros/s/…/exec`)에 저장됩니다.
Apps Script 백엔드 코드는 `apps-script/` 폴더에 두고, clasp로 Apps Script 프로젝트와 연결합니다.

## 파일 구조

| 파일 | 역할 |
|---|---|
| `index.html` | 앱 전체(HTML + CSS + JS)가 들어 있는 단일 파일. 약 2,400줄 |
| `sw.js` | 서비스 워커. 앱 파일을 캐시해 오프라인에서도 열리게 함 |
| `manifest.json` | PWA 설정(앱 이름, 아이콘, 테마색, 공유 대상 `share_target`) |
| `icon-192.png`, `icon-512.png` | 앱 아이콘 |
| `apps-script/` | Apps Script 백엔드 코드(`Code.js` 등)와 clasp 연결 정보 `.clasp.json` |

## index.html 구성

- **`<style>`**: 테마 변수(`navy`, `indigo`, `charcoal`, `[data-theme]`로 전환), 헤더(hero), 탭, 카드, 모달 스타일.
- **본문 탭**(`switchTab`): `내역`(`#view-list`), `일정`(`#view-schedule`), `통계`(`#view-stats`), `부채`(`#view-debt`).
- **`<script>`**(대략 763줄부터): 전역 상태 변수 → 상수(`CAT` 카테고리 색/아이콘, `BUDGET_CATS`, `BANKS`, `THEMES`) → 기능별 함수.
  - 시작: `window.onload` — 테마 복원, 서비스 워커 등록, 공유 파라미터 처리, 연결 정보가 없으면 설정 모달(`openSetup`).
  - 서버 통신: `api(action, extra)` — 설정된 URL로 `POST`(`Content-Type: text/plain`, 본문 JSON `{ token, action, ... }`).
    응답 `status`가 `forbidden`이면 설정 모달을 다시 엶, `error`이면 예외.
  - 렌더링: `renderAll`, `renderHero`, `renderList`, `renderSchedule`, `renderStats`, `renderDebt` 등.
  - 모달: 항목 수정/삭제(`openEditModal`), 예산(`openBudgetModal`), 부채(`openDebtModal`), 고정지출, 잔액(`openCash`), AI 조언(`openAdvice`).

### 서버 API action 목록

| action | 용도 |
|---|---|
| `dashboard` | 월별 내역·일정·요약 데이터 |
| `submit` | 자연어 입력(또는 공유받은 텍스트)을 서버가 해석해 기록 |
| `update` / `delete` | 내역·일정 항목 수정/삭제 |
| `stats` | 월/연 단위 통계 |
| `budgetSave` | 카테고리별 예산 저장 |
| `subs` | 구독·반복결제 목록 (`refresh: true`면 다시 계산). 응답 `subs`, `splits`(떼어낸 이름), `monthlyTotal` |
| `subSave` | 구독 저장. `payload.op`: `status`(상태 바꾸기) · `edit`(직접 추가·수정, 자동으로 찾은 것은 카드·메모만) · `split`/`unsplit`(이름 떼어내기/다시 묶기) |
| `subDelete` | 직접 넣은 구독 삭제 (자동으로 찾은 것은 "구독 아님"으로 표시) |
| `subImport` | 카드 이용내역 파일에서 읽은 결제(`rows: [{date, name, amount}]`, `card`)를 보내 반복 결제 찾기 |
| `advice` | 지출 조언 |
| `debts` | 부채·고정지출·저축 목록 |
| `debtSave` / `debtDelete` | 부채 저장/삭제 |
| `fixedSave` / `fixedDelete` | 고정지출 저장/삭제 |
| `ping` | 폰 '연결확인' 매크로가 2시간마다 보냄(토큰은 URL 쿼리). 스크립트 속성 `LAST_PING`에 시각만 저장, 수신로그엔 안 남김 |

### 매크로드로이드(문자·알림) 요청

- `action` 없이 `text`(문자) 또는 `src=noti`, `app`, `title`, `text`(앱 알림)로 들어옴. 처리 결과는 시트 [수신로그]에 남음.
- 응답에 `"clear":"CLEARNOTI"`가 있으면 매크로가 폰 알림을 지움. 가계부에 정상 기록됐거나(지출·수입·이체·대출 상환) 제외 키워드·KB Pay 사용 알림일 때만 넣고,
  확인 필요·중복·처리할 내역 없음·입출금 알림 아님·30만원 이상 출금·카카오페이 알림은 넣지 않음 (`canClearNoti_`, `notiOut_`).
- 문자·알림·ping이 8시간 넘게 없으면 앱에 "폰 자동 연동이 끊긴 것 같아요" 경고 (`pingAlert_`).
- 카카오페이(카톡 알림, 제목에 '카카오페이')는 은행 알림과 따로 처리 (`handleKakaoPay_`). 문구 확인 전이라 제목+본문을 1000자까지 남김.
- 배달의민족 앱 알림(`handleBaemin_`): "주문이 접수됐어요" 알림의 가게 이름을 비슷한 시각(결제 후 30분 안)의 배민 카드 결제(원문에 '우아한형제들')에 붙여 "배민 · 가게 이름"으로 바꾸고 식비 / 카페·간식으로 나눔.
  분류 순서는 같은 가게의 예전 카테고리(앱에서 고친 값 포함) → AI → 구글 검색(`SEARCH_MODEL`) → 식비. 알림이 먼저 오면 스크립트 속성 `BAEMIN_WAIT`에 24시간 기억했다가 카드 문자가 기록될 때 붙임.
  새 줄은 만들지 않고 폰 알림도 지우지 않음. 배민클럽 구독료는 건드리지 않고, 수신로그에는 접수·취소 알림만 남김(도착 예정·배달 시작·완료·광고는 남기지 않음). "배민 · 가게 이름" 내역은 구독 후보에서 뺌.
- 농협 계좌 출금 알림과 농협 체크카드 승인 문자가 10분 안에 같은 금액이면 내역은 하나만 남김 (수신로그에 "체크카드 중복").
- 마통 한도초과(이자) 안내 문자("한도초과", "초과금액 N원")에 [자동분류] 마통 키워드가 있으면 가계부엔 안 적고 금액을 3일 동안 기억(스크립트 속성 `LOAN_INT_WAIT`)하고 부채 잔액에 더함.
  그 안에 같은 금액이 일반 계좌에서 출금되면 이체 대신 "<항목명> 이자" 지출로 적고 부채 잔액에서 다시 뺌 (`parseLoanOverLimit_`, `takeLoanInterest_`).
- 마통에 넣은 돈("상환")과 마통에서 빠진 이자가 3일 안에 같은 금액이면 지출은 "<항목명> 이자" 하나만 남기고, 넣은 돈은 이체로 적음 (`findLoanLedgerRow_`).

새 action을 추가하거나 응답 형식을 바꾸려면 `apps-script/`의 코드도 함께 바꾸고, 아래 "작업 흐름"대로 clasp push와 배포 갱신까지 해야 합니다.

### localStorage 키

- `apiUrl`, `apiToken`: 서버 연결 정보(기기에만 저장)
- `assistantTheme`: 선택한 테마
- `dash_<YYYY-MM>`, `dash_current`: 월별 대시보드 캐시
- `stats_<mode>_<period>`: 통계 캐시
- `debts_cache`, `advice_cache`: 부채·조언 캐시
- `subs_cache`: 구독 목록 캐시

## 동작 방식 메모

- **캐시 우선 표시**: 저장된 캐시를 먼저 그리고, 서버 응답이 오면 갱신합니다.
- **서비스 워커**(`sw.js`): 같은 출처의 GET 요청은 네트워크 우선, 실패하면 캐시로 응답합니다.
  캐시 이름은 `assistant-v1`입니다. 캐시할 파일 목록(`SHELL`)을 바꾸면 버전도 올려 주세요.
- **공유 기능**: 다른 앱에서 이 앱으로 공유하면 `?title=&text=&url=` 파라미터로 열리고, `readShareParams` → `handleShare`가 `submit`으로 보냅니다.

## 작업 규칙

- 빌드·테스트 도구가 없습니다. 수정 후 브라우저에서 `index.html`을 직접 열거나
  `python3 -m http.server`로 띄워 확인합니다(서비스 워커는 http(s)에서만 동작).
- 외부 의존성은 Pretendard 웹폰트(jsDelivr CDN) 하나뿐입니다. 프레임워크나 라이브러리를 추가하지 말고 지금처럼 순수 JS(ES5 스타일: `var`, `function`, Promise `.then`)로 작성합니다.
- 화면 문구와 코드 주석은 한국어로 씁니다.
- 사용자 입력을 HTML에 넣을 때는 `esc()`로 이스케이프합니다.
- 모바일(최대 폭 430px) 기준 레이아웃입니다.

## 작업 흐름 (회사 PC·집 PC 공통)

회사 PC와 집 PC가 같은 코드를 쓰도록 항상 이 순서를 지킵니다.
clasp 명령은 `.clasp.json`이 있는 `apps-script/` 폴더 안에서 실행합니다.

### 시작할 때: 최신 코드 받기

1. 저장소 폴더에서 `git pull`
2. `apps-script/`에서 `clasp pull`
3. `clasp pull` 뒤 `git status`에 `apps-script/` 변경이 보이면, 다른 PC나 Apps Script 편집기에서 바꾸고 저장소에 안 올린 코드입니다. 작업 전에 사용자에게 알립니다.

### 끝낼 때: 올리기

- **화면(웹)**: `index.html`, `sw.js`, `manifest.json` 등을 커밋하고 `git push`로 `main`에 반영합니다.
- **데이터 처리(apps-script)**:
  1. `apps-script/`에서 `clasp push`
  2. `clasp version "변경 설명"`으로 새 버전을 만들고 버전 번호를 확인
  3. `clasp redeploy <기존 배포 ID> -V <새 버전 번호> -d "변경 설명"`으로 **기존 배포를 새 버전으로 갱신**
  4. 같은 코드를 커밋하고 `git push`해서 저장소의 `apps-script/`에도 올림
- **새 배포는 만들지 않습니다.** 웹앱 주소가 바뀌면 매크로드로이드와 폰 앱 연결이 끊깁니다.
  `-i` 없는 `clasp deploy`나 편집기의 "새 배포"를 쓰지 말고, 반드시 기존 배포를 갱신합니다.
- 기존 배포 ID는 `clasp deployments`에서 확인합니다. `@HEAD`가 아닌 배포 중 가장 높은 버전을 가리키는 것이 폰 앱이 쓰는 배포입니다.
  다른(오래된) 배포는 건드리지 않고, 헷갈리면 사용자에게 확인합니다.

### 보안

- 이 저장소는 **공개** 저장소입니다. API 키, 접속 토큰, 비밀번호, 웹앱 배포 ID·주소를 코드·커밋·저장소·답변 어디에도 쓰지 않습니다.
- Apps Script의 키·토큰은 코드에 직접 쓰지 않고 스크립트 속성(`PropertiesService.getScriptProperties()`)에서 읽습니다.
  필요한 스크립트 속성: `GEMINI_API_KEY`(AI 해석·조언), `SECRET_TOKEN`(접속 토큰, 비어 있으면 모든 요청 차단).
  코드에 직접 적힌 키가 있으면 저장소에 올리기 전에 사용자에게 알리고 스크립트 속성으로 옮깁니다.
- 토큰을 바꿀 때는 스크립트 속성만 바꾸면 되고(재배포 불필요), 폰 앱 설정과 매크로드로이드의 토큰도 같이 바꿔야 합니다.
- 실명·가족·지인 이름, 회사, 계좌·카드·대출 번호, 잔액·금리 같은 **개인 정보도 코드에 쓰지 않습니다.**
  구글 시트([자동분류], [기억], [저축현황], [부채현황] 등)나 스크립트 속성에 두고, 코드의 기본값(`*_DEFAULTS`)은 비우거나 일반 예시만 넣습니다.
  예: 공유 대화에서 쓰는 본인 이름은 [자동분류] 시트의 `내이름` 규칙에서 읽습니다.
- clasp 로그인 정보(`~/.clasprc.json`)는 저장소에 넣지 않습니다.

### 마무리

- 작업이 끝나면 바꾼 내용을 한국어로 짧게 정리합니다.
