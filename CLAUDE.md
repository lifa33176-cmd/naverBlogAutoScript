# Naver Blog Auto Script — Claude 작업 지침

Playwright 기반 네이버 블로그 브라우저 자동화 프로젝트 (TypeScript/Node.js).

## 스택

- Runtime: Node.js (`npm start` → `chcp 65001 && node --loader ts-node/esm src/main.ts`)
- Language: TypeScript (ESM 모듈)
- Framework: Playwright
- 주요 의존성: exceljs, google-auth-library, google-spreadsheet

## 프로젝트 구조

- `src/` — 소스 파일
- `html_snapshots/` — 페이지 HTML 스냅샷 (selector 파악용)
- `googleDriveDownload/` — 구글 드라이브 다운로드 저장 폴더
- `chrome_data/` — Chrome 프로필 (세션 재사용)
- `logs/` — 실행 로그 (날짜별 `YYYY-MM-DD.log`, gitignore)
- `config.json` — 사용자별 설정 (gitignore, `config.example.json` 참고)

---

## 코딩 대원칙

다음 규칙은 모든 소스 파일 작성·수정 시 반드시 적용한다.

### 1. 소스 최상단 한국어 주석 요약

모든 소스 파일 최상단에 해당 파일의 기능을 **한국어 주석**으로 요약한다.

```typescript
/**
 * [기능 요약]
 * - 기능 1: ...
 * - 기능 2: ...
 */
```

### 2. 전역 변수화

URL, ID, 비밀번호, 설정값 등은 **소스 최상단에 전역 변수**로 선언한다.
`const` 대신 `let`을 사용하여 런타임 변경이 가능하도록 한다.

```typescript
// ===================== 전역 설정 =====================
let NAVER_ID      = 'myNaverId';
let NAVER_PWD     = 'myPassword';
let BLOG_TITLE    = '포스팅 제목';
let BLOG_CONTENT  = '포스팅 내용';
let BLOG_CATEGORY = '카테고리명';
let BLOG_TAGS     = '태그1,태그2,태그3';
// ====================================================
```

### 3. 페이지 HTML 저장

새로운 페이지를 방문할 때마다 해당 페이지의 HTML을 `html_snapshots/` 폴더에 저장한다.

```typescript
import * as fs from 'fs';
fs.writeFileSync('html_snapshots/pageName.html', await page.content(), 'utf-8');
console.log('📄 HTML 저장 완료: html_snapshots/pageName.html');
```

- 파일명은 페이지를 식별할 수 있는 이름으로 한다. (예: `blogEditor.html`, `loginPage.html`)
- **기능 추가 요청이 오면 반드시 먼저 `html_snapshots/` 폴더의 HTML 파일을 읽어** selector를 파악한 후 코드를 작성한다.
- URL을 직접 fetch하여 selector를 파악하려 하지 않는다. (로그인 필요 페이지는 실제 HTML을 얻을 수 없음)

### 5. 로그 파일 우선 확인

오류 원인 파악 시 **반드시 `logs/YYYY-MM-DD.log` 파일을 먼저 Read**한다.
모든 `console.log / console.error / console.warn` 출력은 실행 시 자동으로 날짜별 로그 파일에 기록된다.

```typescript
// src/main.ts 최상단에서 console을 오버라이드해 파일에도 동시 출력
// logs/2026-06-03.log 형식으로 자동 생성됨
```

- 사용자가 직접 실행한 경우 Claude가 콘솔 출력을 볼 수 없으므로, 로그 파일이 유일한 근거다.
- 오류 세션 시작 시: `logs/` 폴더의 가장 최근 `.log` 파일을 Read로 읽어 전체 흐름과 오류 메시지를 파악한 후 코드를 분석한다.
- 로그 파일 없이 코드만 보고 원인을 단정하지 않는다.

### 4. 상세 로직 설명 주석

전역 설정 변수 블록 바로 아래에 `/* 상세 로직 설명 */` 주석을 반드시 추가한다.
코드를 읽지 않고 이 주석만 보고도 전체 흐름을 파악할 수 있도록 슈도코드 형식으로 작성한다.
함수 목록, 분기 조건, 루프 구조, 핵심 판단 기준을 포함한다.

```typescript
/*
 * 【상세 로직 설명】
 *
 * [함수 목록]
 *   - login()          : 네이버 로그인 (ID + PW 입력 → 로그인 버튼 클릭)
 *   - openEditor()     : 블로그 에디터 열기 (글쓰기 페이지 이동)
 *   - fillPost()       : 포스팅 내용 입력 (제목, 본문, 카테고리, 태그)
 *   - publishPost()    : 발행 버튼 클릭 → 완료 확인
 *
 * [실행 흐름]
 *   1. 브라우저 실행 → 네이버 접속
 *   2. 로그인 (ID + 비밀번호)
 *   3. 블로그 에디터 이동
 *   4. 포스팅 작성 (제목, 본문, 카테고리, 태그 입력)
 *   5. 발행 버튼 클릭
 *      5-1. 성공 팝업 확인 → 성공 로그 출력 → 종료
 *      5-2. 오류 팝업 확인 → 오류 로그 출력 → 종료
 */
```
