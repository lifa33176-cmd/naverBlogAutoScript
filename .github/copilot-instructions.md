# Naver Blog Auto Script Project

This is a Playwright-based browser automation project for Naver Blog, written in TypeScript.

## Stack
- Runtime: Node.js
- Language: TypeScript
- Framework: Playwright

## Project Structure
- `src/` - Source files
- `tests/` - Test/automation scripts
- `html_snapshots/` - Saved HTML snapshots for page structure analysis

---

## 코딩 대원칙 (Coding Conventions)

다음 규칙은 모든 소스 파일에 반드시 적용한다.

### 1. 소스 최상단 한국어 주석 요약
- 모든 소스 파일 최상단에 해당 파일의 기능을 **한국어 주석**으로 요약한다.
- 형식 예시:
  ```typescript
  /**
   * [기능 요약]
   * - 기능 1: ...
   * - 기능 2: ...
   */
  ```

### 2. 전역 변수화
- URL, ID, 비밀번호, 블로그 제목, 태그, 카테고리 등 설정값은 **소스 최상단에 전역 변수**로 선언한다.
- `const`가 아닌 `let`을 사용하여 런타임에서 변경 가능하도록 한다.
- 형식 예시:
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
- 새로운 페이지를 방문할 때마다 해당 페이지의 HTML을 **`html_snapshots/` 폴더에 파일로 저장**한다.
- 파일명은 페이지를 식별할 수 있는 이름으로 한다. (예: `blogEditor.html`, `loginPage.html`)
- 저장된 HTML은 이후 기능 추가 시 **페이지 구조 파악 용도**로 활용한다.
- 기능 추가 요청이 오면 **먼저 `html_snapshots/` 폴더의 HTML 파일을 읽어** selector를 파악한 후 코드를 작성한다.
- URL을 직접 fetch하여 selector를 파악하려 하지 않는다. (로그인이 필요한 페이지는 실제 HTML을 얻을 수 없음)
- HTML 저장 코드 형식:
  ```typescript
  import * as fs from 'fs';
  // 페이지 HTML 저장
  fs.writeFileSync('html_snapshots/pageName.html', await page.content(), 'utf-8');
  console.log('📄 HTML 저장 완료: html_snapshots/pageName.html');
  ```

### 4. 상세 로직 설명 주석
- 전역 설정 변수 블록 바로 아래에 `/* 상세 로직 설명 */` 주석을 반드시 추가한다.
- 소스 코드를 읽지 않고 이 주석만 보고도 전체 흐름을 파악할 수 있도록 슈도코드 형식으로 작성한다.
- 함수 목록, 분기 조건, 루프 구조, 핵심 판단 기준을 포함한다.
- 형식 예시:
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
