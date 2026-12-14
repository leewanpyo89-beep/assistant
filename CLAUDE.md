# CLAUDE.md

이 저장소에서 작업할 때 참고하는 프로젝트 안내입니다.

## 프로젝트 개요

**내 통합 비서**: 가계부와 일정을 한 화면에서 관리하는 개인용 모바일 웹앱(PWA)입니다.
빌드 도구나 패키지 없이 정적 파일만으로 동작하며, 데이터는 사용자가 따로 배포한
**Google Apps Script 웹앱**(`https://script.google.com/macros/s/…/exec`)에 저장됩니다.
Apps Script 백엔드 코드는 이 저장소에 **없습니다**.

## 파일 구조

| 파일 | 역할 |
|---|---|
| `index.html` | 앱 전체(HTML + CSS + JS)가 들어 있는 단일 파일. 약 2,400줄 |
| `sw.js` | 서비스 워커. 앱 파일을 캐시해 오프라인에서도 열리게 함 |
| `manifest.json` | PWA 설정(앱 이름, 아이콘, 테마색, 공유 대상 `share_target`) |
| `icon-192.png`, `icon-512.png` | 앱 아이콘 |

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
| `advice` | 지출 조언 |
| `debts` | 부채·고정지출·저축 목록 |
| `debtSave` / `debtDelete` | 부채 저장/삭제 |
| `fixedSave` / `fixedDelete` | 고정지출 저장/삭제 |

새 action을 추가하거나 응답 형식을 바꾸려면 저장소 밖의 Apps Script도 함께 바꿔야 합니다.

### localStorage 키

- `apiUrl`, `apiToken`: 서버 연결 정보(기기에만 저장)
- `assistantTheme`: 선택한 테마
- `dash_<YYYY-MM>`, `dash_current`: 월별 대시보드 캐시
- `stats_<mode>_<period>`: 통계 캐시
- `debts_cache`, `advice_cache`: 부채·조언 캐시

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
