/**
 * [기능 요약]
 * - Login Process        : 로그인 세션 준비 (전역 토글로 켜진 사이트만 로그인)
 *   - Login A            : 네이버 로그인 (LOGIN_NAVER = true 일 때 실행)
 *   - Login B            : 구글 로그인  (LOGIN_GOOGLE = true 일 때 실행)
 * - GangNam Process      : 강남맛집.net 관련 전체 처리
 *   - GangNam 1          : 강남맛집.net 이동
 *   - GangNam 2          : 강남맛집.net 로그인 → 네이버 SNS 로그인
 *   - GangNam 3          : 마이페이지 → 선정된 캠페인 수집 (참여중지 skip)
 *   - GangNam 4          : 수집된 캠페인을 Google 스프레드시트에 기록 ← 현재 주석처리 (Sheets API 미결재)
 *   - GangNam 5          : 수집된 캠페인을 로컬 엑셀 파일(체험단선정목록.xlsx)에 저장 (중복 skip)
 * - GoogleDrive Process  : 구글 드라이브 파일 처리
 *   - GDrive 1           : 구글 드라이브로 이동
 *   - GDrive 2           : 내 드라이브로 이동
 *   - GDrive 3           : GDRIVE_TARGET_FOLDER 폴더 진입 → 내부 가게이름 폴더 탐색
 *                          → 로컬에 폴더가 없는 경우만 생성 후 내부 파일 전부 다운로드
 *                          → 다운로드 버튼: 상단 툴바 우선, 없으면 Escape 후 재클릭(최대 3회)
 *                          → 다운로드 완료 폴더는 구글 드라이브에서 자동 삭제
 *   - gdriveDeleteFolder : GDRIVE_TARGET_FOLDER 내 가게 폴더 삭제 (Delete 키, GDrive 3 내부 호출)
 * - ClaudeAI Process     : Claude AI 방문 → Google 로그인 → 이미지 업로드 → Gemini 프롬프트 수신 → 응답 추출
 *   - Claude 1           : claude.ai 방문 → HTML 저장
 *   - Claude 2           : "Google로 계속하기" 버튼 클릭 → 계정 선택 → 동의 확인
 *   - selectGoogleAccount    : Google 계정 선택 팝업 처리 (이메일/이름으로 자동 선택)
 *   - confirmGoogleContinue  : Google 동의 화면 "계속" 버튼 자동 클릭
 *   - listPendingFolders      : googleDriveDownload 내 _완료 미붙은 폴더 목록 반환
 *   [폴더별 루프] — _완료 없는 폴더를 순서대로 처리, 완료 시 폴더명에 _완료 추가
 *   - uploadClaudeImages     : 새 채팅(claude.ai/new) → 해당 폴더 이미지 전체 업로드
 *   - getPromptFromGeminiPage: gemini-code HTML 탭 열기 → 사용자 "프롬프트 복사하기" 클릭 대기 → 프롬프트 반환
 *   - sendClaudePrompt       : 파일명 목록 + 프롬프트를 Claude 입력창에 붙여넣기 후 전송
 *   - waitAndCopyClaudeResponse: 스트리밍 완료 감지 → 응답 텍스트 추출 및 콘솔 출력
 *                              → 루프 1회 완료 시 폴더명 → {폴더명}_완료 리네임
 * - NaverBlog Process    : ClaudeAI 루프 내부에서 자동 호출 (독립 토글 없음)
 *   - naverBlogProcess   : 블로그 에디터 이동 → 임시저장 모달 취소 → 제목(가게이름)/본문(응답텍스트) 입력
 *                          → 응답텍스트 내 [사진: 파일명] 위치에 실제 이미지 업로드 → 저장
 */

import { chromium, type Page, type Browser, type Frame } from 'playwright';
import * as fs from 'fs';
import * as path from 'path';
import ExcelJS from 'exceljs';
// import { GoogleSpreadsheet } from 'google-spreadsheet';  // GangNam 4 비활성화 (Sheets API 미결재)
// import { JWT } from 'google-auth-library';               // GangNam 4 비활성화 (Sheets API 미결재)

// ===================== 로그 파일 설정 =====================
const _LOG_DIR = path.resolve('logs');
if (!fs.existsSync(_LOG_DIR)) fs.mkdirSync(_LOG_DIR, { recursive: true });
const _logStream = fs.createWriteStream(
  path.join(_LOG_DIR, `${new Date().toISOString().slice(0, 10)}.log`),
  { flags: 'a' }
);
const _writeLog = (level: string, args: any[]) => {
  const ts  = new Date().toISOString().replace('T', ' ').slice(0, 19);
  const msg = args.map((a) => {
    if (typeof a === 'string') return a;
    try { return JSON.stringify(a); } catch { return String(a); }
  }).join(' ');
  _logStream.write(`[${ts}] [${level}] ${msg}\n`);
};
const _origLog   = console.log.bind(console);
const _origError = console.error.bind(console);
const _origWarn  = console.warn.bind(console);
console.log   = (...args: any[]) => { _origLog(...args);   _writeLog('LOG', args); };
console.error = (...args: any[]) => { _origError(...args); _writeLog('ERR', args); };
console.warn  = (...args: any[]) => { _origWarn(...args);  _writeLog('WRN', args); };
// ==========================================================

// ===================== 설정 파일 로드 (config.json) =====================
interface AppConfig {
  NAVER_ID?:           string;
  GOOGLE_ID?:          string;
  GDRIVE_DL_DIR?:           string;
  GDRIVE_DL_YEARS?:         number;
  GDRIVE_TARGET_FOLDER?:    string;
  CHROME_USER_DATA?:   string;
  HTML_SNAPSHOTS_DIR?: string;
  GEMINI_HTML_FILE?:   string;
  PROMPT_OUTPUT_DIR?:  string;
  LOGIN_NAVER?:        boolean;
  LOGIN_GOOGLE?:       boolean;
  RUN_GANGNAM?:        boolean;
  RUN_GDRIVE?:         boolean;
  RUN_CLAUDE?:         boolean;
  RUN_PROMPT_ONLY?:    boolean;
}
const _cfg: AppConfig = (() => {
  const p = path.resolve('config.json');
  if (!fs.existsSync(p)) {
    console.warn('⚠️  config.json 없음 — 기본값 사용 (config.example.json 참고)');
    return {};
  }
  return JSON.parse(fs.readFileSync(p, 'utf-8')) as AppConfig;
})();
// ===================== 전역 설정 =====================
let NAVER_URL          = 'https://www.naver.com';
let NAVER_ID           = _cfg.NAVER_ID           ?? 'your_naver_id';
let GOOGLE_URL         = 'https://accounts.google.com';
let GOOGLE_ID          = _cfg.GOOGLE_ID          ?? 'your_email@gmail.com';
let GANGNAM_URL        = 'https://xn--939au0g4vj8sq.net';
let GDRIVE_DL_DIR         = path.resolve(_cfg.GDRIVE_DL_DIR         ?? 'googleDriveDownload');
let GDRIVE_DL_YEARS       = _cfg.GDRIVE_DL_YEARS       ?? 2;
let GDRIVE_TARGET_FOLDER  = _cfg.GDRIVE_TARGET_FOLDER  ?? '체험단사진'; // 탐색할 구글 드라이브 폴더명
let CHROME_USER_DATA   = path.resolve(_cfg.CHROME_USER_DATA   ?? 'chrome_data');
let CLAUDE_URL         = 'https://claude.ai';
let HTML_SNAPSHOTS_DIR = path.resolve(_cfg.HTML_SNAPSHOTS_DIR ?? 'html_snapshots');
let GEMINI_HTML_FILE   = path.resolve(_cfg.GEMINI_HTML_FILE   ?? 'naverBlogAiGuideline.html');
let PROMPT_OUTPUT_DIR  = path.resolve(_cfg.PROMPT_OUTPUT_DIR  ?? 'prompt_responses');
// let SPREADSHEET_ID   = '...';  // GangNam 4 비활성화
// let CREDENTIALS_FILE = 'google-credentials.json';  // GangNam 4 비활성화

//  Login 토글 (true = 로그인 실행 / false = 건너뜀)
let LOGIN_NAVER  = _cfg.LOGIN_NAVER  ?? true;
let LOGIN_GOOGLE = _cfg.LOGIN_GOOGLE ?? true;

//  Process 실행 토글 (true = 실행 / false = 건너뜀)
let RUN_GANGNAM  = _cfg.RUN_GANGNAM  ?? false;
let RUN_GDRIVE   = _cfg.RUN_GDRIVE   ?? true;
let RUN_CLAUDE   = _cfg.RUN_CLAUDE   ?? true;
// NaverBlog Process는 ClaudeAI Process 루프 내부에서 자동 호출 (독립 토글 없음)
let RUN_PROMPT_ONLY = _cfg.RUN_PROMPT_ONLY ?? false; // 프롬프트만 실행 모드 (Claude 프롬프트 → txt 저장)
// ====================================================

/*
 * 【상세 로직 설명】
 *
 * [함수 목록]
 *   - loginProcess()         : 로그인 세션 준비 래퍼 (토글 변수에 따라 필요한 사이트만 로그인)
 *   - loginA()               : 네이버 로그인 (LOGIN_NAVER = true)
 *                              naver.com 접속 → 로그인 버튼 클릭 → ID 자동입력
 *                              → 비밀번호 필드 포커스 후 사용자 직접 입력 대기 → 로그인 페이지 이탈 감지
 *   - loginB()               : 구글 로그인 (LOGIN_GOOGLE = true)
 *                              accounts.google.com 접속 → 이메일 자동입력 → 다음 클릭
 *                              → 비밀번호 필드 포커스 후 사용자 직접 입력 대기 → 도메인 이탈 감지
 *   - gangnamProcess()       : GangNam 1~5 순서 실행 래퍼
 *   - gangnam1()             : 강남맛집.net 이동 → HTML 저장
 *   - gangnam2()             : 로그인 버튼 클릭 → 네이버로 로그인 클릭 → OAuth 복귀 대기
 *   - gangnam3()             : 마이페이지 → 선정된 캠페인 탭 → 아이템 루프
 *                              (참여중지 skip / 상세페이지 정보 추출) → CampaignInfo[] 반환
 *   - gangnam4()             : [주석처리] 캠페인 배열 → Google 스프레드시트 기록 (Sheets API 미결재)
 *   - gangnam5()             : 캠페인 배열 → 체험단선정목록.xlsx "캠페인" 탭에 저장
 *                              (가게이름 중복 skip / 파일 없으면 신규 생성)
 *   - gdrive1()              : drive.google.com 이동 → HTML 저장
 *   - gdrive2()              : 좌측 "내 드라이브" 클릭 → 이동 → HTML 저장
 *   - gdriveDeleteFolder()   : 내 드라이브에서 특정 폴더명 찾아 Delete 키로 삭제
 *   - gdrive3()              : 내 드라이브에서 GDRIVE_TARGET_FOLDER 폴더 진입
 *                              → 내부 가게이름 폴더 목록 수집
 *                              → 로컬에 없는 폴더만 생성 후 내부 파일 전체 다운로드
 *                              → 다운로드 버튼 없으면 Escape 후 재클릭(최대 3회 재시도)
 *                              → download 이벤트 수신 후 saveAs()로 저장
 *   - gdriveProcess()        : gdrive1 → gdrive2 → gdrive3 순서 실행 래퍼
 *   - claude1()              : claude.ai 방문 → HTML 저장
 *   - claude2()              : "Google로 계속하기" 버튼 클릭 → 새 탭 감지
 *                              → selectGoogleAccount() → confirmGoogleContinue()
 *   - selectGoogleAccount()  : Google 계정 선택 팝업 → 이메일/이름으로 자동 선택
 *   - confirmGoogleContinue(): Google 동의 화면 "계속/Continue" 버튼 자동 클릭
 *   - listPendingFolders()   : googleDriveDownload 내 _완료 미붙은 폴더 목록 반환
 *   - listImageFiles()       : 폴더 내 이미지 파일(.png/.jpg/.jpeg/.webp/.gif/.avif) 목록 반환
 *   - uploadClaudeImages()   : 지정 폴더 이미지 전체를 Claude 업로드 input에 setInputFiles
 *   - sendClaudePrompt()     : Claude 채팅 입력창에 프롬프트 타이핑 후 전송 버튼 or Enter
 *   - claudeProcess()        : claude1 → claude2 → [폴더 루프: 업로드→프롬프트→응답→_완료 리네임]
 *   - naverBlogProcess()     : 블로그 에디터(iframe) 진입 → 임시저장 모달 취소
 *                              → 제목/본문 입력 → 사진 버튼 → 개별사진 선택 → 저장
 *
 * [실행 흐름]
 *   1. Chrome 브라우저 실행 (headless: false, acceptDownloads: true, 기존 프로필 재사용)
 *      navigator.webdriver 제거 (봇 감지 우회)
 *
 *   [Login Process]
 *   A. LOGIN_NAVER  = true → 네이버 로그인 실행 (HTML 저장 × 2)
 *   B. LOGIN_GOOGLE = true → 구글 로그인 실행 (HTML 저장 × 2)
 *      → 이미 로그인 상태면 자동 감지 후 skip
 *
 *   [GangNam Process]  RUN_GANGNAM = true 일 때 실행
 *   A. 강남맛집.net 접속 → HTML 저장
 *   B. 로그인 → 네이버 OAuth 복귀 → HTML 저장
 *   C. 마이페이지 → 선정된 캠페인 탭 → 아이템 루프 (참여중지 skip) → 수집
 *   E. 체험단선정목록.xlsx 저장 (중복 skip)
 *
 *   [GDrive Process]  RUN_GDRIVE = true 일 때 실행
 *   1. drive.google.com 접속 → HTML 저장
 *   2. 내 드라이브 이동 → HTML 저장
 *   3. GDRIVE_TARGET_FOLDER 폴더 진입 → 내부 가게이름 폴더 목록 수집
 *      → 로컬 폴더 있으면 ⏭️ skip
 *      → 없으면 로컬 폴더 생성 → 가게 폴더 URL 이동 → 내부 파일 루프
 *         파일별: Escape+재클릭(최대 3회) → 툴바 다운로드 버튼 → download 이벤트 → saveAs()
 *         파일 완료 후 가게 폴더 URL 복귀 / 폴더 완료 후 GDRIVE_TARGET_FOLDER 폴더 복귀
 *      → HTML 저장
 *
 *   [ClaudeAI Process]  RUN_CLAUDE = true 일 때 실행
 *   1. claude.ai 방문 → HTML 저장
 *   2. "Google로 계속하기" 클릭 → 새 탭 or 기존 탭에서 Google 인증
 *      → 계정 선택 → 동의 → HTML + 스크린샷 저장
 *   3. googleDriveDownload 첫 번째 폴더 이미지 전체 업로드
 *   4. "이미지를 요약해" 프롬프트 전송
 *
 *   [NaverBlog Process]  ClaudeAI 루프 내 waitAndCopyClaudeResponse 완료 후 자동 호출
 *   1. blog.naver.com/GoBlogWrite.naver 이동
 *   2. 임시저장 모달 감지 → "취소" 클릭 (새 글 작성)
 *   3. 제목 = 가게이름(폴더명) 입력
 *   4. 응답텍스트를 [사진: 파일명 - 설명] 패턴으로 파싱 → 텍스트/이미지 교대 입력
 *      텍스트 구간: 본문에 타이핑 / 이미지 구간: 사진 버튼 → 해당 파일 업로드 → 개별사진 선택
 *   5. 저장 버튼 클릭 (data-click-area="tpb.save", 발행 버튼 아님)
 *
 *   RUN_GANGNAM    = true → GangNam Process 실행   / false → skip
 *   RUN_GDRIVE     = true → GDrive Process 실행    / false → skip
 *   RUN_CLAUDE     = true → ClaudeAI Process 실행  / false → skip
 *   RUN_PROMPT_ONLY = true → Prompt Only 모드 실행 (프롬프트만 Claude에 전송, txt 저장)
 *   5분 대기 후 브라우저 종료 (Ctrl+C 로 즉시 종료 가능)
 */

// 
// Login A: 네이버 로그인
// 
async function loginA(page: Page): Promise<void> {
  console.log('\n [Login A] 네이버 로그인 시작');

  console.log(` 접속 중: ${NAVER_URL}`);
  await page.goto(NAVER_URL, { waitUntil: 'load' });
  console.log(' 네이버 접속 완료');
  fs.writeFileSync('html_snapshots/naverMain.html', await page.content(), 'utf-8');
  console.log(' HTML 저장 완료: html_snapshots/naverMain.html');

  // 이미 로그인 상태 감지: 로그인 버튼이 없으면 건너뜀
  const loginBtn = page.locator('a.MyView-module__link_login___HpHMW');
  const isLoginBtnVisible = await loginBtn.isVisible({ timeout: 5000 }).catch(() => false);
  if (!isLoginBtnVisible) {
    console.log(' [Login A] 이미 네이버 로그인 상태 — 로그인 단계 건너뜀');
    return;
  }

  console.log('  로그인 버튼 클릭...');
  await loginBtn.click();
  await page.waitForLoadState('load');
  console.log(' 로그인 페이지 이동 완료');
  fs.writeFileSync('html_snapshots/loginPage.html', await page.content(), 'utf-8');
  console.log(' HTML 저장 완료: html_snapshots/loginPage.html');

  console.log('  아이디 자동 입력...');
  await page.fill('#id', NAVER_ID);

  await page.focus('#pw');
  console.log('');
  console.log(' ========================================');
  console.log(' 비밀번호를 직접 입력해 주세요.');
  console.log(' 입력 후 Enter 또는 로그인 버튼을 클릭하세요.');
  console.log(' ========================================');
  console.log('');

  await page.waitForURL((url) => !url.toString().includes('nidlogin.login'), { timeout: 120000 });
  await page.waitForLoadState('load');

  console.log(' [Login A] 네이버 로그인 완료');
}

// 
// Login B: 구글 로그인
// 
async function loginB(page: Page): Promise<void> {
  console.log('\n [Login B] 구글 로그인 시작');

  console.log(` 접속 중: ${GOOGLE_URL}`);
  await page.goto(GOOGLE_URL, { waitUntil: 'load' });
  console.log(' 구글 로그인 페이지 접속 완료');
  fs.writeFileSync('html_snapshots/googleLogin.html', await page.content(), 'utf-8');
  console.log(' HTML 저장 완료: html_snapshots/googleLogin.html');

  // ── 이미 로그인된 경우 조기 종료 ──────────────────────────────────────
  // accounts.google.com 에 email 입력창이 없으면 이미 로그인 상태로 간주
  const emailInput = page.locator('input[type="email"]');
  const hasEmailField = await emailInput.isVisible({ timeout: 5000 }).catch(() => false);

  if (!hasEmailField) {
    console.log(' [Login B] 이미 구글 로그인 상태 — 로그인 단계 건너뜀');
    fs.writeFileSync('html_snapshots/googleAfterLogin.html', await page.content(), 'utf-8');
    console.log(' HTML 저장 완료: html_snapshots/googleAfterLogin.html');
    console.log(' [Login B] 구글 로그인 완료 (이미 인증됨)');
    return;
  }

  // 이메일 한 글자씩 입력 (봇 감지 우회)
  console.log('  이메일 자동 입력...');
  await emailInput.click();
  await page.waitForTimeout(500);
  await page.type('input[type="email"]', GOOGLE_ID, { delay: 80 });
  await page.waitForTimeout(700);

  console.log('  다음 버튼 클릭...');
  await page.locator('#identifierNext').click();
  await page.waitForTimeout(3000);

  // aria-hidden 숨김 필드 제외하고 실제 비밀번호 입력창 대기
  await page.waitForSelector('input[type="password"]:not([aria-hidden="true"])', { timeout: 15000 });
  await page.focus('input[type="password"]:not([aria-hidden="true"])');
  console.log('');
  console.log(' ========================================');
  console.log(' 구글 비밀번호를 직접 입력해 주세요.');
  console.log(' 입력 후 Enter 또는 다음 버튼을 클릭하세요.');
  console.log(' ========================================');
  console.log('');

  // accounts.google.com 을 벗어날 때까지 대기 (최대 2분)
  await page.waitForURL(
    (url) => !url.toString().includes('accounts.google.com'),
    { timeout: 120000 }
  );
  fs.writeFileSync('html_snapshots/googleAfterLogin.html', await page.content(), 'utf-8');
  console.log(' HTML 저장 완료: html_snapshots/googleAfterLogin.html');

  console.log(' [Login B] 구글 로그인 완료');
}

// 
// Login Process: 로그인 세션 준비 래퍼
// 
async function loginProcess(page: Page): Promise<void> {
  console.log('\n');
  console.log(' [Login Process] 로그인 세션 준비 시작');
  console.log('');

  if (LOGIN_NAVER) {
    await loginA(page);
  } else {
    console.log('    [Login A] 네이버 로그인 skip (LOGIN_NAVER = false)');
  }

  if (LOGIN_GOOGLE) {
    await loginB(page);
  } else {
    console.log('    [Login B] 구글 로그인 skip (LOGIN_GOOGLE = false)');
  }

  // 추후 다른 사이트 로그인 추가:
  // if (LOGIN_XXX) await loginC(page);

  console.log('\n [Login Process] 로그인 세션 준비 완료');
}

// 
// GangNam 1: 강남맛집.net 이동
// 
async function gangnam1(page: Page): Promise<void> {
  console.log('\n [GangNam 1] 강남맛집.net 이동 시작');

  await page.goto(GANGNAM_URL, { waitUntil: 'domcontentloaded' }).catch(() => {});
  console.log(` ${GANGNAM_URL} 이동 완료`);
  const html = await page.content().catch(() => '');
  if (html) {
    fs.writeFileSync('html_snapshots/gangnamFood.html', html, 'utf-8');
    console.log(' HTML 저장 완료: html_snapshots/gangnamFood.html');
  }

  console.log(' [GangNam 1] 완료');
}

// 
// GangNam 2: 강남맛집.net 로그인  네이버 SNS 로그인
// 
async function gangnam2(page: Page): Promise<void> {
  console.log('\n [GangNam 2] 강남맛집.net 로그인 시작');

  console.log('  로그인 버튼 클릭...');
  await page.click('a[href*="bbs/login.php"]');
  await page.waitForLoadState('domcontentloaded');
  console.log(' 로그인 페이지 이동 완료');
  fs.writeFileSync('html_snapshots/gangnamFoodLogin.html', await page.content(), 'utf-8');
  console.log(' HTML 저장 완료: html_snapshots/gangnamFoodLogin.html');

  console.log('  네이버로 로그인 버튼 클릭...');
  await page.evaluate(() => {
    const el = document.querySelector<HTMLAnchorElement>('a.sns-naver');
    if (el) { el.target = '_self'; el.click(); }
  });

  await page.waitForURL(
    (url) => url.toString().includes('xn--939au0g4vj8sq.net') || url.toString().includes('gangnamFood'),
    { timeout: 60000 }
  );
  await page.waitForLoadState('domcontentloaded');
  console.log(' [GangNam 2] 네이버 로그인 완료, 강남맛집.net 복귀');
  fs.writeFileSync('html_snapshots/gangnamFoodAfterNaverLogin.html', await page.content(), 'utf-8');
  console.log(' HTML 저장 완료: html_snapshots/gangnamFoodAfterNaverLogin.html');
}

// 
// GangNam 3: 마이페이지  선정된 캠페인 수집
// 

interface CampaignInfo {
  index:        number;
  가게이름:     string;
  체험권정보:   string;
  리뷰등록기간: string;
  가이드라인:   string;
  url:          string;
}

async function gangnam3(page: Page): Promise<CampaignInfo[]> {
  console.log('\n [GangNam 3] 마이페이지 이동');

  console.log('  프로필 클릭...');
  await page.click('.hd_top_member, .member_top, .user_info, img.profile, .profile_img, #member_info, a[href*="mypage"]');
  await page.waitForLoadState('domcontentloaded');
  console.log(' 마이페이지 이동 완료');
  fs.writeFileSync('html_snapshots/mypage.html', await page.content(), 'utf-8');
  console.log(' HTML 저장 완료: html_snapshots/mypage.html');

  console.log('  선정된 캠페인 클릭...');
  await page.click('button[data-sort="sel"]');
  await page.waitForTimeout(2000);
  fs.writeFileSync('html_snapshots/mypageCampaign.html', await page.content(), 'utf-8');
  console.log(' HTML 저장 완료: html_snapshots/mypageCampaign.html');

  const items = await page.$$eval(
    '.list_item',
    (els) => els.map((el) => ({
      url:    (el.querySelector('a[href*="cp/?id="]') as HTMLAnchorElement)?.href ?? '',
      status: (el.querySelector('em.day_c') as HTMLElement)?.innerText?.trim() ?? '',
      name:   (el.querySelector('dt.tit a, .tit a') as HTMLElement)?.innerText?.trim() ?? '',
    })).filter((item) => item.url !== '')
  );
  console.log(` 수집된 캠페인 수: ${items.length}개`);

  if (items.length === 0) {
    console.log('  선정된 캠페인 아이템이 없습니다.');
    return [];
  }

  const results: CampaignInfo[] = [];

  for (let i = 0; i < items.length; i++) {
    const item = items[i]!;
    const url = item.url;

    if (item.status.includes('참여중지')) {
      console.log(`\n    [${i + 1}/${items.length}] "${item.name}"  참여중지  skip`);
      continue;
    }

    console.log(`\n   [${i + 1}/${items.length}] 상세 페이지 이동: ${item.name}`);

    await page.goto(url, { waitUntil: 'domcontentloaded' });
    fs.writeFileSync(`html_snapshots/campaign_detail_${i + 1}.html`, await page.content(), 'utf-8');

    const info = await page.evaluate(() => {
      const getText = (selector: string) =>
        (document.querySelector(selector) as HTMLElement)?.innerText?.trim() ?? '';

      const 가게이름 =
        getText('.cp_title') || getText('h1') || getText('.store_name') || getText('.tit') || '';

      const getByLabel = (keyword: string): string => {
        const rows = Array.from(document.querySelectorAll('tr, .info_row, .detail_row, li'));
        for (const row of rows) {
          if (row.textContent?.includes(keyword)) {
            const td = row.querySelector('td:last-child, .value, span:last-child');
            if (td) return (td as HTMLElement).innerText.trim();
            return (row as HTMLElement).innerText.replace(keyword, '').trim();
          }
        }
        return '';
      };

      const 체험권정보  = getText('.sub_tit') || getByLabel('체험권') || getByLabel('제공내역') || getByLabel('혜택');
      const 리뷰등록기간 = (() => {
        const dts = Array.from(document.querySelectorAll('.rightArea .cmp_info li dl dt'));
        for (const dt of dts) {
          if (dt.textContent?.includes('리뷰 등록기간')) {
            return (dt.nextElementSibling as HTMLElement)?.innerText?.trim() ?? '';
          }
        }
        return '';
      })();
      const 가이드라인 = getByLabel('가이드라인') || getByLabel('가이드') || getText('.guideline') || '';

      return { 가게이름, 체험권정보, 리뷰등록기간, 가이드라인 };
    });

    results.push({ index: results.length + 1, ...info, url });
    console.log(`   수집 완료: ${info.가게이름 || '(이름 미파악)'}`);
  }

  console.log('\n');
  console.log('');
  console.log(' 선정된 캠페인 수집 결과');
  console.log('');
  for (const item of results) {
    console.log(`\n[${item.index}번] ${item.가게이름 || '(가게이름 미파악)'}`);
    console.log(`  - 체험권 정보  : ${item.체험권정보   || '(정보 없음)'}`);
    console.log(`  - 리뷰등록기간 : ${item.리뷰등록기간 || '(정보 없음)'}`);
    console.log(`  - 가이드라인   : ${item.가이드라인   || '(정보 없음)'}`);
    console.log(`  - URL          : ${item.url}`);
  }
  console.log('\n');
  console.log(` [GangNam 3] 총 ${results.length}개 캠페인 수집 완료`);
  return results;
}

// 
// GangNam 4: Google 스프레드시트 기록 (비활성화 - Sheets API 미결재 시 주석 해제)
// 
/*
async function gangnam4(results: CampaignInfo[]): Promise<void> {
  console.log('\n [GangNam 4] Google 스프레드시트 기록 시작');

  if (results.length === 0) {
    console.log('  기록할 캠페인 데이터가 없습니다.');
    return;
  }

  const creds = JSON.parse(fs.readFileSync(CREDENTIALS_FILE, 'utf-8'));
  const auth = new JWT({
    email: creds.client_email,
    key:   creds.private_key,
    scopes: ['https://www.googleapis.com/auth/spreadsheets'],
  });

  const doc = new GoogleSpreadsheet(SPREADSHEET_ID, auth);
  await doc.loadInfo();
  console.log(` 스프레드시트 연결 완료: "${doc.title}"`);

  for (const campaign of results) {
    const sheetTitle = campaign.가게이름 || `캠페인_${campaign.index}`;

    let sheet = doc.sheetsByTitle[sheetTitle];
    if (!sheet) {
      sheet = await doc.addSheet({ title: sheetTitle });
      console.log(`   새 탭 생성: "${sheetTitle}"`);
    } else {
      await sheet.clear();
      console.log(`   기존 탭 초기화: "${sheetTitle}"`);
    }

    await sheet.setHeaderRow(['가게이름', '체험권정보', '리뷰등록기간', '가이드라인', 'URL']);
    await sheet.addRow({
      가게이름:     campaign.가게이름,
      체험권정보:   campaign.체험권정보,
      리뷰등록기간: campaign.리뷰등록기간,
      가이드라인:   campaign.가이드라인,
      URL:          campaign.url,
    });
    console.log(`   기록 완료: "${sheetTitle}"`);
  }

  console.log(`\n [GangNam 4] 총 ${results.length}개 캠페인 스프레드시트 기록 완료`);
  console.log(`    https://docs.google.com/spreadsheets/d/${SPREADSHEET_ID}/edit`);
}
*/

// 
// GangNam 5: 로컬 엑셀 파일 저장
// 
const EXCEL_FILE    = '체험단선정목록.xlsx';
const EXCEL_SHEET   = '캠페인';
const EXCEL_HEADERS = ['가게이름', '체험권정보', '리뷰등록기간', '가이드라인', 'URL'];

async function gangnam5(results: CampaignInfo[]): Promise<void> {
  console.log('\n [GangNam 5] 로컬 엑셀 저장 시작');

  if (results.length === 0) {
    console.log('  기록할 캠페인 데이터가 없습니다.');
    return;
  }

  const workbook = new ExcelJS.Workbook();

  if (fs.existsSync(EXCEL_FILE)) {
    await workbook.xlsx.readFile(EXCEL_FILE);
    console.log(` 기존 파일 불러오기: ${EXCEL_FILE}`);
  } else {
    console.log(` 새 파일 생성: ${EXCEL_FILE}`);
  }

  let sheet = workbook.getWorksheet(EXCEL_SHEET);
  if (!sheet) {
    sheet = workbook.addWorksheet(EXCEL_SHEET);
    console.log(`   새 탭 생성: "${EXCEL_SHEET}"`);
  }

  if (sheet.rowCount === 0) {
    sheet.addRow(EXCEL_HEADERS);
    const headerRow = sheet.getRow(1);
    headerRow.font = { bold: true };
    headerRow.commit();
  }

  const existingNames = new Set<string>();
  const col1Values = sheet.getColumn(1).values;
  for (let i = 2; i < col1Values.length; i++) {
    const name = String(col1Values[i] ?? '').trim();
    if (name) existingNames.add(name);
  }

  let addedCount = 0;
  for (const campaign of results) {
    const name = campaign.가게이름?.trim() ?? '';

    if (existingNames.has(name)) {
      console.log(`    중복 skip: "${name}"`);
      continue;
    }

    sheet.addRow([
      campaign.가게이름,
      campaign.체험권정보,
      campaign.리뷰등록기간,
      campaign.가이드라인,
      campaign.url,
    ]);
    existingNames.add(name);
    addedCount++;
    console.log(`   행 추가: "${name}"`);
  }

  sheet.columns.forEach((col) => {
    let maxLen = 10;
    col.eachCell?.({ includeEmpty: true }, (cell) => {
      const len = String(cell.value ?? '').length;
      if (len > maxLen) maxLen = len;
    });
    col.width = Math.min(maxLen + 2, 60);
  });

  await workbook.xlsx.writeFile(EXCEL_FILE);
  console.log(`\n [GangNam 5] 엑셀 저장 완료: ${EXCEL_FILE} (신규 ${addedCount}개 추가)`);
}

// 
// GangNam Process: 강남맛집.net 전체 처리
// 
async function gangnamProcess(page: Page): Promise<void> {
  console.log('\n');
  console.log(' [GangNam Process] 강남맛집.net 전체 처리 시작');
  console.log('');
  await gangnam1(page);
  await gangnam2(page);
  const results = await gangnam3(page);
  // await gangnam4(results);  // GangNam 4 비활성화 (Sheets API 미결재 시 주석 해제)
  await gangnam5(results);
  console.log('\n [GangNam Process] 강남맛집.net 전체 처리 완료');
}

// 
// GDrive 1: 구글 드라이브 이동
// 
async function gdrive1(page: Page): Promise<void> {
  console.log('\n [GDrive 1] 구글 드라이브 이동 시작');
  await page.bringToFront();
  await page.goto('https://drive.google.com', { waitUntil: 'load' });
  console.log(' 구글 드라이브 이동 완료');
  fs.writeFileSync('html_snapshots/gdrive1.html', await page.content(), 'utf-8');
  console.log(' HTML 저장 완료: html_snapshots/gdrive1.html');
  console.log(' [GDrive 1] 완료');
}

// 
// GDrive 2: 좌측 "내 드라이브" 클릭
// 
async function gdrive2(page: Page): Promise<void> {
  console.log('\n [GDrive 2] 내 드라이브 클릭 시작');
  await page.bringToFront();

  // 좌측 사이드바 "내 드라이브" 클릭 - 텍스트 기반 탐색 또는 직접 URL 이동
  // Google Drive는 SPA라 href 셀렉터보다 직접 URL 이동이 안정적
  await page.goto('https://drive.google.com/drive/my-drive', { waitUntil: 'load' });
  console.log(' 내 드라이브 이동 완료');

  fs.writeFileSync('html_snapshots/gdrive2.html', await page.content(), 'utf-8');
  console.log(' HTML 저장 완료: html_snapshots/gdrive2.html');
  console.log(' [GDrive 2] 완료');
}

//
// GDrive 2.5: 구글 드라이브 폴더 삭제 (parentFolderId 지정 시 해당 폴더 내에서 삭제)
//
async function gdriveDeleteFolder(page: Page, folderName: string, parentFolderId?: string): Promise<void> {
  console.log(`  🗑️  구글 드라이브 폴더 삭제 시도: ${folderName}`);
  const targetUrl = parentFolderId
    ? `https://drive.google.com/drive/folders/${parentFolderId}`
    : 'https://drive.google.com/drive/my-drive';
  await page.goto(targetUrl, { waitUntil: 'load' });
  await page.waitForSelector('tr[data-id]', { timeout: 15000 });
  await page.waitForTimeout(1000);

  const folderRow = page.locator('tr[data-id]').filter({ hasText: folderName }).first();
  if (await folderRow.count() === 0) {
    throw new Error('삭제할 폴더 항목을 찾을 수 없습니다');
  }

  await folderRow.click({ force: true });
  await page.waitForTimeout(800);
  await page.keyboard.press('Delete');

  await page.waitForFunction(
    (name) => !Array.from(document.querySelectorAll('tr[data-id]')).some((el) => el.textContent?.includes(name)),
    folderName,
    { timeout: 10000 }
  );
  console.log(`  🗑️  구글 드라이브 폴더 삭제 완료: ${folderName}`);
}

//
// GDrive 3: GDRIVE_TARGET_FOLDER 폴더 진입 → 내부 가게이름 폴더 탐색 → 로컬에 없는 폴더만 생성 후 내부 파일 전체 다운로드
//
async function gdrive3(page: Page): Promise<void> {
  console.log(`\n [GDrive 3] ${GDRIVE_TARGET_FOLDER} 폴더 다운로드 시작`);

  // 다운로드 루트 폴더 생성 및 UUID 임시파일 정리
  if (!fs.existsSync(GDRIVE_DL_DIR)) {
    fs.mkdirSync(GDRIVE_DL_DIR, { recursive: true });
    console.log(` 📁 다운로드 폴더 생성: ${GDRIVE_DL_DIR}`);
  } else {
    console.log(` 📁 다운로드 폴더: ${GDRIVE_DL_DIR}`);
  }
  const uuidPat = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
  const stale   = fs.readdirSync(GDRIVE_DL_DIR).filter((f) => uuidPat.test(f));
  if (stale.length > 0) {
    stale.forEach((f) => fs.unlinkSync(path.join(GDRIVE_DL_DIR, f)));
    console.log(` 🗑️  UUID 임시파일 ${stale.length}개 삭제`);
  }

  // ── 내 드라이브에서 GDRIVE_TARGET_FOLDER 폴더 탐색 ──────────────────────────────
  console.log('  폴더 목록 로드 대기...');
  await page.waitForSelector('tr[data-id]', { timeout: 15000 });
  await page.waitForTimeout(1500);

  const allItems = await page.$$eval('tr[data-id]', (rows) => {
    return rows.map((row) => {
      const id      = row.getAttribute('data-id') ?? '';
      const nameEl  = row.querySelector('strong.DNoYtb');
      const name    = nameEl?.textContent?.trim() ?? '';
      const nameDiv = row.querySelector('[data-column-field="6"] .JxSEve') as HTMLElement | null;
      const label   = nameDiv?.getAttribute('aria-label') ?? '';
      const isFolder = /folder|폴더/i.test(label);
      return { id, name, isFolder };
    }).filter((f) => f.id !== '' && f.name !== '');
  });

  const 체험단폴더 = allItems.find((f) => f.isFolder && f.name === GDRIVE_TARGET_FOLDER);
  if (!체험단폴더) {
    console.log(` ⚠️  "${GDRIVE_TARGET_FOLDER}" 폴더를 찾을 수 없습니다.`);
    console.log(' [GDrive 3] 완료');
    return;
  }
  console.log(` "${GDRIVE_TARGET_FOLDER}" 폴더 발견`);

  // ── GDRIVE_TARGET_FOLDER 폴더 진입 → 가게이름 하위 폴더 목록 수집 ───────────────
  await page.goto(`https://drive.google.com/drive/folders/${체험단폴더.id}`, { waitUntil: 'load' });
  const hasSubItems = await page.waitForSelector('tr[data-id]', { timeout: 15000 }).then(() => true).catch(() => false);
  if (!hasSubItems) {
    console.log(` ⚠️  "${GDRIVE_TARGET_FOLDER}" 내에 하위 폴더가 없습니다.`);
    console.log(' [GDrive 3] 완료');
    return;
  }
  await page.waitForTimeout(1500);

  const subFolders = await page.$$eval('tr[data-id]', (rows) => {
    return rows.map((row) => {
      const id      = row.getAttribute('data-id') ?? '';
      const nameEl  = row.querySelector('strong.DNoYtb');
      const name    = nameEl?.textContent?.trim() ?? '';
      const nameDiv = row.querySelector('[data-column-field="6"] .JxSEve') as HTMLElement | null;
      const label   = nameDiv?.getAttribute('aria-label') ?? '';
      const isFolder = /folder|폴더/i.test(label);
      return { id, name, isFolder };
    }).filter((f) => f.id !== '' && f.name !== '' && f.isFolder);
  });

  console.log(` 가게 폴더 수: ${subFolders.length}개`);

  if (subFolders.length === 0) {
    console.log(` ⚠️  "${GDRIVE_TARGET_FOLDER}" 내에 하위 폴더가 없습니다.`);
    console.log(' [GDrive 3] 완료');
    return;
  }

  let cdpSession = await page.context().newCDPSession(page);
  let folderSuccess = 0;
  let folderSkip    = 0;
  let folderFail    = 0;

  // ── 가게 폴더별 처리 ───────────────────────────────────────────────────────
  for (const folder of subFolders) {
    const localDir = path.join(GDRIVE_DL_DIR, folder.name);
    console.log(`\n 📂 [${folder.name}]`);

    const hasFiles = fs.existsSync(localDir) && fs.readdirSync(localDir).length > 0;
    if (hasFiles || fs.existsSync(localDir + '_완료')) {
      console.log(`  ⏭️  이미 존재 (건너뜀)`);
      folderSkip++;
      continue;
    }

    fs.mkdirSync(localDir, { recursive: true });
    // CDP로 Chrome 다운로드 경로를 localDir로 직접 지정 (Playwright saveAs 충돌 우회)
    try {
      await cdpSession.send('Browser.setDownloadBehavior', {
        behavior: 'allow', downloadPath: path.resolve(localDir), eventsEnabled: true,
      });
    } catch {
      cdpSession = await page.context().newCDPSession(page);
      await cdpSession.send('Browser.setDownloadBehavior', {
        behavior: 'allow', downloadPath: path.resolve(localDir), eventsEnabled: true,
      });
    }

    try {
      await page.goto(`https://drive.google.com/drive/folders/${folder.id}`, { waitUntil: 'load' });
      await page.waitForSelector('tr[data-id]', { timeout: 15000 });
      await page.waitForTimeout(1500);

      // 파일만 수집 (하위 폴더 제외)
      const innerFiles = await page.$$eval('tr[data-id]', (rows) => {
        return rows.map((row) => {
          const id      = row.getAttribute('data-id') ?? '';
          const name    = row.querySelector('strong.DNoYtb')?.textContent?.trim() ?? '';
          const nameDiv = row.querySelector('[data-column-field="6"] .JxSEve') as HTMLElement | null;
          const label   = nameDiv?.getAttribute('aria-label') ?? '';
          const isFolder = /folder|폴더/i.test(label);
          return { id, name, isFolder };
        }).filter((f) => f.id !== '' && f.name !== '' && !f.isFolder);
      });

      console.log(`  내부 파일 ${innerFiles.length}개`);

      let ok = 0; let skip = 0; let fail = 0;

      for (const file of innerFiles) {
        const savePath = path.join(localDir, file.name);

        if (fs.existsSync(savePath)) {
          console.log(`    ⏭️  ${file.name}`);
          skip++;
          continue;
        }

        try {
          const row = page.locator(`tr[data-id="${file.id}"]`);
          const toolbarDl = page.locator(
            'div[role="button"][aria-label="다운로드"], div[role="button"][aria-label="Download"]'
          ).first();

          let dlBtn = null;
          for (let attempt = 1; attempt <= 3; attempt++) {
            await row.click();
            await page.waitForTimeout(800);
            if (await toolbarDl.isVisible().catch(() => false)) {
              dlBtn = toolbarDl;
              break;
            }
            console.log(`    🔄 선택 해제 후 재시도 ${attempt}/3 — ${file.name}`);
            await page.keyboard.press('Escape');
            await page.waitForTimeout(800);
          }

          if (!dlBtn) {
            console.log(`    ⏭️  ${file.name} (다운로드 버튼 없음)`);
            await page.keyboard.press('Escape');
            skip++;
            continue;
          }

          const beforeFiles = new Set(fs.readdirSync(localDir));
          await dlBtn.click();

          const dlgEnd = Date.now() + 15000;
          while (Date.now() < dlgEnd) {
            await page.waitForTimeout(1200).catch(() => {});
            const ignBtn = page.locator('button:has-text("무시하고 다운로드")');
            if (await ignBtn.isVisible().catch(() => false)) {
              console.log(`    ⚠️  경고 A → 무시하고 다운로드`);
              await ignBtn.click(); continue;
            }
            const virBtn = page.locator('button').filter({ hasText: /^다운로드$/ });
            if (await virBtn.isVisible().catch(() => false)) {
              console.log(`    ⚠️  경고 B → 다운로드`);
              await virBtn.click(); break;
            }
            break;
          }

          // CDP가 localDir에 직접 저장 — .crdownload 제외하고 새 파일 대기
          let savedName: string | null = null;
          const dlDeadline = Date.now() + 60000;
          while (Date.now() < dlDeadline) {
            await page.waitForTimeout(1000);
            const newFiles = fs.readdirSync(localDir).filter(
              (f) => !beforeFiles.has(f) && !f.endsWith('.crdownload') && !f.endsWith('.tmp')
            );
            if (newFiles.length > 0) { savedName = newFiles[0]!; break; }
          }

          if (savedName) {
            console.log(`    ✅ ${savedName}`);
            ok++;
          } else {
            console.log(`    ❌ ${file.name} (파일 미생성)`);
            fail++;
          }

        } catch (e) {
          const msg = e instanceof Error ? e.message.split('\n')[0] : String(e);
          console.log(`    ❌ ${file.name} — ${msg}`);
          fail++;
        }

        // 파일 간 대기 + 가게 폴더 URL 복귀
        try {
          await page.goto(`https://drive.google.com/drive/folders/${folder.id}`, { waitUntil: 'load' });
          await page.waitForSelector('tr[data-id]', { timeout: 10000 });
          await page.waitForTimeout(800);
        } catch { /* ignore */ }
      }

      console.log(`  📊 성공: ${ok}  건너뜀: ${skip}  오류: ${fail}`);
      if (fail === 0) {
        folderSuccess++;
        try {
          await gdriveDeleteFolder(page, folder.name, 체험단폴더.id);
        } catch (err) {
          const msg = err instanceof Error ? err.message.split('\n')[0] : String(err);
          console.log(`  ⚠️  폴더 삭제 실패: ${msg}`);
        }
      } else {
        folderFail++;
      }

    } catch (err) {
      const msg = err instanceof Error ? err.message.split('\n')[0] : String(err);
      console.log(`  ❌ 폴더 처리 오류: ${msg}`);
      folderFail++;
    }

    // 다음 폴더를 위해 GDRIVE_TARGET_FOLDER 폴더 복귀
    try {
      await page.goto(`https://drive.google.com/drive/folders/${체험단폴더.id}`, { waitUntil: 'load' });
      await page.waitForSelector('tr[data-id]', { timeout: 10000 });
      await page.waitForTimeout(1000);
    } catch { /* ignore */ }
  }

  fs.writeFileSync('html_snapshots/gdrive3.html', await page.content(), 'utf-8');
  console.log('\n 📄 HTML 저장 완료: html_snapshots/gdrive3.html');
  console.log(`\n [GDrive 3] 완료 — 폴더 성공: ${folderSuccess}  건너뜀: ${folderSkip}  오류: ${folderFail}`);
}

// 
// GDrive Process: 구글 드라이브 전체 처리
// 
async function gdriveProcess(page: Page): Promise<void> {
  console.log('\n');
  console.log(' [GDrive Process] 구글 드라이브 처리 시작');
  console.log('');
  await gdrive1(page);
  await gdrive2(page);
  await gdrive3(page);
  console.log('\n [GDrive Process] 완료');
}

// 
// Claude 1: claude.ai 방문
// 
async function claude1(page: Page): Promise<void> {
  console.log('\n [Claude 1] claude.ai 방문 시작');
  await page.goto(CLAUDE_URL, { waitUntil: 'domcontentloaded' });
  await page.waitForLoadState('networkidle', { timeout: 3000 }).catch(() => {});
  console.log(` claude.ai 이동 완료 (현재 URL: ${page.url()})`);
  try {
    fs.writeFileSync('html_snapshots/claudeHome.html', await page.content(), 'utf-8');
    console.log(' HTML 저장 완료: html_snapshots/claudeHome.html');
  } catch (e) {
    console.log(' HTML 저장 스킵 (페이지 전환 중)');
  }
  console.log(' [Claude 1] 완료');
}

// 
// Claude 2: Claude AI에서 Google로 계속하기 클릭
// 
async function claude2(page: Page): Promise<Page> {
  console.log('\n [Claude 2] Claude AI Google 계속하기 시작');
  await page.waitForLoadState('networkidle', { timeout: 3000 }).catch(() => {});
  await page.waitForTimeout(500);

  // 이미 로그인된 상태 감지: 채팅 입력창이 있으면 로그인 완료로 간주
  const alreadyIn = page.locator('[data-testid="chat-input"], div[contenteditable="true"]').first();
  if (await alreadyIn.isVisible().catch(() => false)) {
    console.log(' [Claude 2] 이미 Claude 로그인 상태 — Google 로그인 단계 건너뜀');
    return page;
  }

  const selectors = [
    'button:has-text("Continue with Google")',
    'button:has-text("구글로 계속하기")',
    'button:has-text("Google")',
    'button:has-text("구글")',
    'a:has-text("Continue with Google")',
    'a:has-text("구글")',
    '[role="button"]:has-text("Google")',
    '[role="button"]:has-text("구글")',
  ];

  let providerLocator = page.locator(selectors.join(', ')).first();
  if (await providerLocator.count() === 0) {
    const candidates = page.locator('button, [role="button"]');
    const count = await candidates.count();
    for (let i = 0; i < count; i++) {
      const item = candidates.nth(i);
      const text = (await item.innerText().catch(() => '')).trim();
      if (/Google|구글/i.test(text) && text.length < 50) {
        providerLocator = item;
        break;
      }
    }
  }

  if (await providerLocator.count() === 0) {
    console.log(' ⚠️ Google 로그인 버튼을 찾을 수 없습니다. 페이지 HTML 및 스크린샷을 저장합니다.');
    fs.writeFileSync('html_snapshots/claudeGoogleButtonMissing.html', await page.content(), 'utf-8');
    await page.screenshot({ path: 'html_snapshots/claudeGoogleButtonMissing.png', fullPage: true }).catch(() => {});
    console.log(' HTML 저장 완료: html_snapshots/claudeGoogleButtonMissing.html');
    console.log(' 스크린샷 저장 완료: html_snapshots/claudeGoogleButtonMissing.png');
    return page;
  }

  console.log('  Google 로그인 버튼 클릭...');

  const newPagePromise = page.context().waitForEvent('page', { timeout: 30000 }).catch(() => null);
  await providerLocator.click({ force: true });
  const newPage = await newPagePromise;

  let destinationPage = page;
  if (newPage) {
    destinationPage = newPage;
    await destinationPage.waitForLoadState('networkidle').catch(() => {});
    console.log('  새 탭이 열렸습니다. 새 탭으로 이동했습니다.');
  }

  const currentUrl = destinationPage.url();
  const isGooglePage = /accounts\.google\.com|google\.com/.test(currentUrl);
  if (!isGooglePage) {
    await destinationPage.waitForURL(
      (url) => /accounts\.google\.com|google\.com/.test(url.toString()),
      { timeout: 30000 }
    ).catch(() => null);
  }

  await destinationPage.waitForLoadState('networkidle').catch(() => {});
  await destinationPage.waitForTimeout(1200);

  const finalUrl = destinationPage.url();
  if (/accounts\.google\.com|google\.com/.test(finalUrl)) {
    console.log('  Google 인증 페이지로 이동됨');
    await selectGoogleAccount(destinationPage);
    await confirmGoogleContinue(destinationPage);
  } else {
    console.log('  Google 인증 URL 이동이 감지되지 않았습니다. 현재 URL:', finalUrl);
  }

  fs.writeFileSync('html_snapshots/claudeGoogleContinue.html', await destinationPage.content(), 'utf-8');
  await destinationPage.screenshot({ path: 'html_snapshots/claudeGoogleContinue.png', fullPage: true }).catch(() => {});
  console.log(' HTML 저장 완료: html_snapshots/claudeGoogleContinue.html');
  console.log(' 스크린샷 저장 완료: html_snapshots/claudeGoogleContinue.png');
  console.log(' [Claude 2] 완료');
  return destinationPage;
}

async function selectGoogleAccount(page: Page): Promise<void> {
  console.log('  Google 계정 선택 창 검사 중...');
  await page.waitForTimeout(1000);

  const normalizedEmail = GOOGLE_ID.trim();
  const emailName = normalizedEmail.split('@')[0] ?? '';

  const accountCandidates = page.locator(
    `div[role="link"], [role="button"], button, a, div[data-identifier], div[data-email]`
  );

  const accountButton = accountCandidates.filter({ hasText: normalizedEmail }).first();
  const fallbackButton = accountCandidates.filter({ hasText: emailName }).first();

  if (await accountButton.count() > 0) {
    console.log(`  계정 '${normalizedEmail}' 선택 중...`);
    await accountButton.click({ force: true });
    await page.waitForTimeout(1000);
    await page.waitForLoadState('networkidle').catch(() => {});
    console.log('  계정 선택 클릭 완료');
  } else if (await fallbackButton.count() > 0) {
    console.log(`  계정 이름 '${emailName}'으로 선택 중...`);
    await fallbackButton.click({ force: true });
    await page.waitForTimeout(1000);
    await page.waitForLoadState('networkidle').catch(() => {});
    console.log('  계정 선택 클릭 완료 (이메일 이름 기준)');
  } else {
    console.log('  ⚠️ 알맞은 Google 계정 항목을 찾을 수 없습니다. 계정 선택 화면을 저장합니다.');
    fs.writeFileSync('html_snapshots/claudeGoogleAccountChooser.html', await page.content(), 'utf-8');
    await page.screenshot({ path: 'html_snapshots/claudeGoogleAccountChooser.png', fullPage: true }).catch(() => {});
    console.log('  HTML 저장 완료: html_snapshots/claudeGoogleAccountChooser.html');
    console.log('  스크린샷 저장 완료: html_snapshots/claudeGoogleAccountChooser.png');
  }

  await page.waitForTimeout(1200);
  await page.waitForURL(
    (url) => !/accountchooser|signin\/accountchooser/.test(url.toString()),
    { timeout: 30000 }
  ).catch(() => {});
}

async function confirmGoogleContinue(page: Page): Promise<void> {
  console.log('  Google 동의 화면 확인 중...');
  await page.waitForTimeout(1000);

  const continueButton = page.locator('button, [role="button"], input[type="submit"]').filter({ hasText: /계속|Continue/i }).first();
  if (await continueButton.count() > 0) {
    console.log('  계속 버튼 클릭 중...');
    await continueButton.click({ force: true });
    await page.waitForTimeout(1200);
    await page.waitForLoadState('networkidle').catch(() => {});
    console.log('  계속 클릭 완료');
    return;
  }

  console.log('  ⚠️ Google 계속 버튼을 찾을 수 없습니다. 동의 화면을 저장합니다.');
  fs.writeFileSync('html_snapshots/claudeGoogleConsent.html', await page.content(), 'utf-8');
  await page.screenshot({ path: 'html_snapshots/claudeGoogleConsent.png', fullPage: true }).catch(() => {});
  console.log('  HTML 저장 완료: html_snapshots/claudeGoogleConsent.html');
  console.log('  스크린샷 저장 완료: html_snapshots/claudeGoogleConsent.png');
}

function listPendingFolders(): string[] {
  if (!fs.existsSync(GDRIVE_DL_DIR)) return [];
  return fs.readdirSync(GDRIVE_DL_DIR, { withFileTypes: true })
    .filter((e) => e.isDirectory() && !e.name.endsWith('_완료'))
    .sort((a, b) => a.name.localeCompare(b.name, 'ko', { numeric: true }))
    .map((e) => path.join(GDRIVE_DL_DIR, e.name));
}

function listImageFiles(folderPath: string): string[] {
  const supported = new Set(['.png', '.jpg', '.jpeg', '.webp', '.gif', '.avif']);
  return fs.readdirSync(folderPath)
    .filter((name) => supported.has(path.extname(name).toLowerCase()))
    .map((name) => path.join(folderPath, name));
}

async function uploadClaudeImages(page: Page, folderPath: string): Promise<string[]> {
  console.log(`  Claude에 이미지 업로드 시작: ${path.basename(folderPath)}`);

  const MAX_UPLOAD = 20;
  const allFiles = listImageFiles(folderPath);
  if (allFiles.length === 0) {
    console.log(`  ⚠️ 이미지 파일이 없습니다: ${folderPath}`);
    return [];
  }
  const files = allFiles.slice(0, MAX_UPLOAD);
  if (allFiles.length > MAX_UPLOAD) {
    console.log(`  ⚠️ 이미지 ${allFiles.length}개 중 최대 ${MAX_UPLOAD}개만 업로드`);
  }

  console.log(`  첫번째 폴더 선택: ${folderPath}`);
  console.log(`  업로드할 이미지 수: ${files.length}`);

  // 채팅 입력창이 완전히 렌더링될 때까지 대기
  await page.waitForSelector(
    '#chat-input-file-upload-bottom, #chat-input-file-upload-onpage, [data-testid="chat-input"]',
    { timeout: 5000 }
  ).catch(() => {});

  const uploadInput = page.locator('#chat-input-file-upload-bottom, #chat-input-file-upload-onpage').first();
  if (await uploadInput.count() === 0) {
    console.log('  ⚠️ Claude 업로드 input을 찾을 수 없습니다. HTML 저장을 시도합니다.');
    fs.writeFileSync('html_snapshots/claudeUploadMissing.html', await page.content(), 'utf-8');
    return [];
  }

  await uploadInput.setInputFiles(files);
  await page.waitForTimeout(2500);
  console.log('  이미지 업로드 파일 입력 완료');
  // 업로드 후 HTML 저장 (전송 버튼 selector 파악용)
  fs.writeFileSync('html_snapshots/claudeAfterUpload.html', await page.content(), 'utf-8');
  console.log('  HTML 저장 완료: html_snapshots/claudeAfterUpload.html');

  // 업로드된 파일명 목록 반환 (파일명만, 경로 제거)
  return files.map(f => path.basename(f));
}

async function sendClaudePrompt(page: Page, promptText: string): Promise<void> {
  console.log(`  Claude에 프롬프트 전송: ${promptText}`);

  const chatInput = page.locator('[data-testid="chat-input"]');
  if (await chatInput.count() === 0) {
    console.log('  ⚠️ Claude 채팅 입력창을 찾을 수 없습니다.');
    fs.writeFileSync('html_snapshots/claudeChatInputMissing.html', await page.content(), 'utf-8');
    return;
  }

  // 입력창 클릭 → 포커스 확보 후 클립보드 붙여넣기
  // (keyboard.type 사용 시 \n 이 Enter 로 처리되어 중간 전송 발생 → Ctrl+V 방식으로 교체)
  await chatInput.click({ clickCount: 1 });
  await page.waitForTimeout(400);

  // 브라우저 클립보드에 프롬프트 텍스트 세팅 후 Ctrl+V로 한 번에 붙여넣기
  await page.evaluate((text) => navigator.clipboard.writeText(text), promptText);
  await page.keyboard.press('Control+v');
  await page.waitForTimeout(800);

  // 전송 버튼 탐색 (aria-label 기준 — 텍스트 없는 아이콘 버튼)
  const sendBtn = page.locator(
    'button[aria-label="Send Message"], button[aria-label="메시지 전송"], button[aria-label="전송"], button[aria-label="Send"]'
  ).first();

  if (await sendBtn.isVisible().catch(() => false)) {
    await sendBtn.click({ force: true });
    console.log('  전송 버튼 클릭 완료');
  } else {
    // fallback: 입력창 재포커스 후 Enter
    await chatInput.click();
    await page.waitForTimeout(200);
    await page.keyboard.press('Enter');
    console.log('  Enter 키로 전송 시도');
  }

  await page.waitForTimeout(2000);
  console.log('  Claude 프롬프트 전송 완료');

  // 전송 후 URL이 /new → /chat/[id]로 바뀌는 경우 navigation 완료 대기
  const currentUrl = page.url();
  if (currentUrl.includes('/new') || !currentUrl.includes('/chat')) {
    console.log('  URL 이동 대기 중...');
    await page.waitForURL('**/chat/**', { timeout: 15000 }).catch(() => {});
    console.log(`  URL 이동 완료: ${page.url()}`);
  }
  await page.waitForLoadState('domcontentloaded').catch(() => {});
  await page.waitForTimeout(1000);
}

// 
// waitAndCopyClaudeResponse: Claude 응답이 완전히 끝날 때까지 대기 후 전체 텍스트 추출
// 감지 방법: div[role="status"] 안의 "Claude가 응답 중입니다" 텍스트가 사라질 때 완료
// 텍스트 추출: .font-claude-response-body p 태그 (실제 DOM 확인된 selector)
async function waitAndCopyClaudeResponse(page: Page): Promise<string> {
  console.log('  ⏳ Claude 응답 대기 중...');

  const TIMEOUT_MS = 600000;  // 최대 대기 10분
  const startedAt  = Date.now();

  // 응답 텍스트 추출 헬퍼 — 실제 HTML에서 확인된 selector: .font-claude-response-body
  const getLastResponse = () => page.evaluate(() => {
    // 1순위: .font-claude-response-body p 태그들 (실제 DOM 확인)
    const paras = Array.from(document.querySelectorAll('.font-claude-response-body'));
    if (paras.length > 0) {
      return paras.map(p => p.textContent?.trim() ?? '').filter(t => t.length > 0).join('\n');
    }
    // 2순위: .font-claude-response 전체 컨테이너
    const container = document.querySelector('.font-claude-response');
    if (container) return container.textContent?.trim() ?? '';
    return '';
  });

  // Phase 1: "Claude가 응답 중입니다" sr-only 텍스트 출현 대기 (스트리밍 시작 신호)
  // div[role="status"] 안에 "Claude가 응답 중입니다" 텍스트가 채워지면 스트리밍 시작
  console.log('  🔍 스트리밍 시작 감지 대기...');
  try {
    await page.waitForFunction(
      () => {
        const statusEl = document.querySelector('div[role="status"].sr-only');
        return statusEl && statusEl.textContent?.includes('응답 중');
      },
      null,
      { timeout: 30000 }
    );
    console.log('  🔄 스트리밍 시작됨');
  } catch {
    console.log('  ⚠️ 스트리밍 시작 신호 미감지 (이미 시작됐을 수 있음)');
  }

  // Phase 2: "Claude가 응답 중입니다" 텍스트가 사라질 때까지 대기 (스트리밍 완료 신호)
  const remaining = TIMEOUT_MS - (Date.now() - startedAt);
  try {
    await page.waitForFunction(
      () => {
        const statusEl = document.querySelector('div[role="status"].sr-only');
        // 엘리먼트가 없거나 텍스트가 비어있으면 완료
        return !statusEl || !statusEl.textContent?.includes('응답 중');
      },
      null,
      { timeout: remaining }
    );
    console.log(`  ✅ 응답 완료 (스트리밍 종료 감지, ${Math.round((Date.now() - startedAt) / 1000)}초 소요)`);
  } catch {
    console.log(`  ⚠️ timeout → 현재 텍스트로 추출 시도`);
  }

  // 응답 완료 후 약간 대기 후 스냅샷 저장
  await page.waitForTimeout(500).catch(() => {});
  try {
    fs.writeFileSync('html_snapshots/claudeAfterResponse.html', await page.content(), 'utf-8');
    console.log('  📄 HTML 저장: html_snapshots/claudeAfterResponse.html');
  } catch { /* 페이지 전환 중이면 무시 */ }

  // 최종 텍스트 추출
  const responseText = await getLastResponse().catch(() => '');

  if (responseText) {
    const preview = responseText.slice(0, 300).replace(/\n/g, ' ');
    console.log(`\n ── Claude 응답 (${responseText.length}자) ──────────────────`);
    console.log(` ${preview}${responseText.length > 300 ? '...' : ''}`);
    console.log(` ─────────────────────────────────────────────────────\n`);
  } else {
    console.log('  ⚠️ 응답 텍스트를 추출하지 못했습니다.');
    fs.writeFileSync('html_snapshots/claudeResponseMissing.html', await page.content(), 'utf-8');
    console.log('  HTML 저장: html_snapshots/claudeResponseMissing.html');
  }

  return responseText;
}

// 
// getPromptFromGeminiPage: gemini-code HTML을 새 탭으로 열고
// 사용자가 "프롬프트 복사하기" 버튼을 누를 때까지 대기 → 클립보드 내용 반환
// 
async function getPromptFromGeminiPage(page: Page): Promise<string> {
  const htmlPath  = GEMINI_HTML_FILE;
  const fileUrl   = `file:///${htmlPath.replace(/\\/g, '/')}`;
  const context   = page.context();

  console.log('  📋 프롬프트 생성 페이지 열기...');
  const geminiPage = await context.newPage();
  await geminiPage.goto(fileUrl, { waitUntil: 'domcontentloaded' });
  await geminiPage.waitForTimeout(500);

  console.log('  ⏳ "프롬프트 복사하기" 버튼을 눌러주세요...');

  // "프롬프트 복사하기" 버튼 클릭될 때까지 대기 (최대 10분)
  // — 버튼 텍스트가 "✅ 복사 완료!" 로 바뀌는 순간을 감지
  // waitForFunction(fn, arg, options) 순서 — arg는 null, options에 timeout 지정
  await geminiPage.waitForFunction(
    () => {
      const btn = document.getElementById('copyBtn');
      return btn && btn.innerText.includes('복사 완료');
    },
    null,
    { timeout: 600000 }
  );
  console.log('  ✅ 복사 완료 감지!');

  // DOM hidden element에서 프롬프트 읽기 (file:// 에서 clipboard.readText는 차단됨)
  const clipText = await geminiPage.evaluate(
    () => document.getElementById('__playwright_prompt__')?.textContent ?? ''
  );

  // 팝업 닫기
  await geminiPage.close();
  console.log('  📋 프롬프트 페이지 닫힘');

  return clipText;
}

// 
// ClaudeAI Process: claude.ai 관련 처리
// 
async function claudeProcess(page: Page): Promise<void> {
  console.log('\n');
  console.log(' [ClaudeAI Process] 시작');
  console.log('');
  await claude1(page);
  const claudePage = await claude2(page);

  const pendingFolders = listPendingFolders();
  if (pendingFolders.length === 0) {
    console.log('  ⚠️ 처리할 폴더가 없습니다. (googleDriveDownload 내 _완료 제외 폴더 없음)');
    console.log('\n [ClaudeAI Process] 완료');
    return;
  }
  console.log(`  처리 대상 폴더: ${pendingFolders.length}개`);

  for (const folderPath of pendingFolders) {
    const folderName = path.basename(folderPath);
    console.log(`\n 📂 [${folderName}] 처리 시작`);

    try {
      // 폴더마다 새 채팅 페이지로 이동 (루트로 이동 후 SPA가 /new로 리다이렉트)
      await claudePage.goto('https://claude.ai', { waitUntil: 'domcontentloaded', timeout: 60000 });
      await claudePage.waitForURL('**/new', { timeout: 10000 }).catch(() => {});
      await claudePage.waitForLoadState('networkidle', { timeout: 5000 }).catch(() => {});

      // 이미지 업로드
      const uploadedFileNames = await uploadClaudeImages(claudePage, folderPath);
      if (uploadedFileNames.length === 0) {
        console.log(`  ⚠️ 업로드할 이미지 없음 — 건너뜀`);
        continue;
      }

      // 프롬프트 생성 페이지에서 사용자가 복사할 때까지 대기
      let promptText = await getPromptFromGeminiPage(claudePage);
      if (!promptText.trim()) {
        console.log('  ⚠️ 프롬프트가 비어있어 기본값 사용');
        promptText = '이미지를 요약해';
      } else {
        console.log(`  📋 프롬프트 수신 완료 (${promptText.length}자)`);
        const fileListStr = uploadedFileNames.map((f, i) => `${i + 1}. ${f}`).join('\n');
        const photoInstruction =
          `## 0. 업로드된 사진 파일 목록 (반드시 준수)\n` +
          `아래 파일명을 순서대로 글 본문의 [사진: ...] 위치에 배치한다.\n` +
          `형식: [사진: 파일명.jpg - 내용 설명]\n` +
          `파일 목록:\n${fileListStr}\n\n`;
        promptText = photoInstruction + promptText;
        console.log(`  📎 사진 파일명 ${uploadedFileNames.length}개 프롬프트에 추가됨`);
      }

      await sendClaudePrompt(claudePage, promptText);
      const responseText = await waitAndCopyClaudeResponse(claudePage);

      // NaverBlog Process: 응답텍스트를 블로그에 등록 (제목=가게이름, 본문=응답텍스트+이미지)
      await naverBlogProcess(claudePage, folderName, responseText, folderPath);

      // 완료 처리: 폴더명 뒤에 _완료 추가
      const donePath = folderPath + '_완료';
      fs.renameSync(folderPath, donePath);
      console.log(`  ✅ 완료 — ${folderName} → ${folderName}_완료`);

    } catch (err) {
      const msg = err instanceof Error ? err.message.split('\n')[0] : String(err);
      console.log(`  ❌ [${folderName}] 오류: ${msg}`);
    }
  }

  console.log('\n [ClaudeAI Process] 완료');
}

//
// NaverBlog Process: 네이버 블로그 글 등록
//
// 사진 1개를 현재 커서 위치에 업로드하는 헬퍼
async function uploadSingleImage(page: Page, mainFrame: Frame, filePath: string): Promise<boolean> {
  try {
    const fileChooserPromise = page.waitForEvent('filechooser', { timeout: 8000 });
    await mainFrame.locator('button[data-group="documentToolbar"][data-name="image"]').click();
    const fileChooser = await fileChooserPromise;
    await fileChooser.setFiles([filePath]);
    try {
      await mainFrame.waitForSelector('.se-popup-image-type', { timeout: 5000 });
      await mainFrame.locator('input#image-type-list').click({ force: true });
      await page.waitForTimeout(3000);
    } catch {
      await page.waitForTimeout(2000);
    }
    return true;
  } catch {
    return false;
  }
}

// 응답텍스트를 [사진: 파일명 - 설명] 패턴으로 파싱 → 텍스트/이미지 세그먼트 배열 반환
type BodySegment = { type: 'text'; content: string } | { type: 'image'; filename: string };
function parseBodySegments(responseText: string): BodySegment[] {
  const segments: BodySegment[] = [];
  const pattern = /\[사진:\s*([^\]\-\n]+?)(?:\s*-[^\]]*?)?\]/g;
  let lastIndex = 0;
  let match: RegExpExecArray | null;
  while ((match = pattern.exec(responseText)) !== null) {
    const textBefore = responseText.slice(lastIndex, match.index).trim();
    if (textBefore) segments.push({ type: 'text', content: textBefore });
    segments.push({ type: 'image', filename: match[1]!.trim() });
    lastIndex = match.index + match[0].length;
  }
  const tail = responseText.slice(lastIndex).trim();
  if (tail) segments.push({ type: 'text', content: tail });
  return segments;
}

async function naverBlogProcess(page: Page, folderName: string, responseText: string, folderPath: string): Promise<void> {
  console.log(`\n [NaverBlog Process] 시작 — ${folderName}`);

  // Step 1: 블로그 에디터 이동
  await page.goto('https://blog.naver.com/GoBlogWrite.naver', { waitUntil: 'domcontentloaded' });
  await page.waitForLoadState('networkidle', { timeout: 5000 }).catch(() => {});
  console.log(`  이동 완료 (현재 URL: ${page.url()})`);
  fs.writeFileSync('html_snapshots/naverBlogEditor.html', await page.content(), 'utf-8');

  const mainFrame = page.frame('mainFrame');
  if (!mainFrame) { console.log('  ⚠️ mainFrame 없음'); return; }
  await mainFrame.waitForSelector('.se-title-text', { timeout: 15000 });
  console.log('  에디터 로드 완료');

  // 임시저장 모달 → 취소 클릭 (새 글 작성)
  try {
    await mainFrame.waitForSelector('button:has-text("취소")', { timeout: 8000 });
    await mainFrame.locator('button:has-text("취소")').last().click({ force: true });
    console.log('  임시저장 모달 → 취소 클릭');
    await page.waitForTimeout(1000);
  } catch {
    console.log('  임시저장 모달 없음 — 새 글 진행');
  }

  // Step 2: 제목 = 폴더명(가게이름)
  await mainFrame.locator('.se-documentTitle').click();
  await page.waitForTimeout(300);
  await page.keyboard.press('Control+a');
  await page.keyboard.press('Delete');
  await page.keyboard.type(folderName);
  console.log(`  제목 입력 완료: ${folderName}`);

  // Step 3: 본문 — 응답텍스트를 파싱해 텍스트/이미지 교대 입력
  await mainFrame.locator('.se-component.se-text:not(.se-documentTitle)').first().click();
  await page.waitForTimeout(300);
  await page.keyboard.press('Control+a');
  await page.keyboard.press('Delete');

  // 이전 드래프트에서 상속된 잔여 서식 제거 (취소선 등)
  // Smart Editor v3는 execCommand/queryCommandState로 내부 상태를 조회할 수 없음
  // → propertyToolbar 버튼의 se-is-selected 클래스로 활성 여부 판별 후 직접 클릭으로 토글
  const fmtBtns = [
    { name: 'strikethrough', label: '취소선' },
    { name: 'bold',          label: '굵게'   },
    { name: 'italic',        label: '기울임' },
    { name: 'underline',     label: '밑줄'   },
  ];
  for (const { name, label } of fmtBtns) {
    const isActive = await mainFrame.evaluate((n: string) => {
      const btn = document.querySelector<HTMLElement>(
        `button[data-name="${n}"][data-group="propertyToolbar"]`
      );
      return btn ? btn.classList.contains('se-is-selected') : false;
    }, name);
    if (isActive) {
      await mainFrame.locator(
        `button[data-name="${name}"][data-group="propertyToolbar"]`
      ).click({ force: true });
      await page.waitForTimeout(100);
      console.log(`  ${label} 서식 비활성화`);
    }
  }
  console.log('  본문 서식 초기화 완료');

  const fileMap = new Map(listImageFiles(folderPath).map(f => [path.basename(f), f]));
  const segments = parseBodySegments(responseText);
  let imageCount = 0;

  for (const seg of segments) {
    if (seg.type === 'text') {
      // ~~text~~ 취소선 자동변환 방지 + keyboard.type 순차입력 대신 클립보드 붙여넣기
      const cleaned = seg.content.replace(/~~([^~\n]*?)~~/g, '$1');
      await page.evaluate((t) => navigator.clipboard.writeText(t), cleaned);
      await page.keyboard.press('Control+v');
      await page.waitForTimeout(200);
    } else {
      const filePath = fileMap.get(seg.filename);
      if (filePath) {
        const ok = await uploadSingleImage(page, mainFrame, filePath);
        if (ok) {
          imageCount++;
          console.log(`  이미지 삽입: ${seg.filename}`);
        } else {
          console.log(`  ⚠️ 이미지 삽입 실패: ${seg.filename}`);
        }
      } else {
        console.log(`  ⚠️ 파일 없음: ${seg.filename}`);
      }
    }
  }
  console.log(`  본문 입력 완료 (이미지 ${imageCount}개 삽입)`);

  // Step 4: 저장 버튼 클릭 (발행 버튼 아님)
  const saveBtn = mainFrame.locator('button[data-click-area="tpb.save"]');
  if (await saveBtn.isVisible({ timeout: 3000 }).catch(() => false)) {
    await saveBtn.click();
    console.log('  저장 버튼 클릭 완료');
    await page.waitForTimeout(2000);
  } else {
    console.log('  ⚠️ 저장 버튼 없음');
  }

  fs.writeFileSync('html_snapshots/naverBlogEditorFrame.html', await mainFrame.content(), 'utf-8');
  console.log('\n [NaverBlog Process] 완료');
}

//
// 프롬프트 전용 모드 Process
// Claude AI 방문 → 프롬프트 입력 → 응답 받음 → txt 파일로 저장
//
async function promptOnlyProcess(page: Page): Promise<void> {
  console.log('\n');
  console.log(' [Prompt Only] Claude AI 프롬프트 실행 모드');
  console.log('');

  try {
    // Claude 방문
    await claude1(page);
    const claudePage = await claude2(page);

    // 새 채팅 페이지로 이동
    await claudePage.goto('https://claude.ai', { waitUntil: 'domcontentloaded', timeout: 60000 });
    await claudePage.waitForURL('**/new', { timeout: 10000 }).catch(() => {});
    await claudePage.waitForLoadState('networkidle', { timeout: 5000 }).catch(() => {});

    // Gemini HTML 파일에서 프롬프트 복사
    let promptText = await getPromptFromGeminiPage(claudePage);
    if (!promptText.trim()) {
      console.log('  ⚠️ 프롬프트가 비어있음 — 기본값 사용');
      promptText = 'Please analyze this request.';
    } else {
      console.log(`  📋 프롬프트 수신 완료 (${promptText.length}자)`);
    }

    // Claude에 프롬프트 전송
    await sendClaudePrompt(claudePage, promptText);
    
    // 응답 대기 및 복사
    const responseText = await waitAndCopyClaudeResponse(claudePage);

    // 응답을 txt 파일로 저장
    const timestamp = new Date().toISOString().replace(/[:.]/g, '-').slice(0, 19);
    const outputFile = path.join(PROMPT_OUTPUT_DIR, `prompt_response_${timestamp}.txt`);
    const content = `【프롬프트 실행 결과】\n날짜: ${new Date().toISOString()}\n\n【프롬프트】\n${promptText}\n\n【응답】\n${responseText}\n`;
    
    fs.writeFileSync(outputFile, content, 'utf-8');
    console.log(`\n  ✅ 응답이 저장되었습니다: ${outputFile}`);
    console.log(`\n 💬 응답 텍스트:\n${responseText}\n`);

    console.log(' [Prompt Only] 완료');
  } catch (err) {
    const msg = err instanceof Error ? err.message.split('\n')[0] : String(err);
    console.log(`  ❌ 오류 발생: ${msg}`);
  }
}

//
// Main
//
async function main(): Promise<void> {
  // 필수 폴더 자동 생성 (새 PC 환경 대응)
  for (const dir of [HTML_SNAPSHOTS_DIR, GDRIVE_DL_DIR, PROMPT_OUTPUT_DIR]) {
    if (!fs.existsSync(dir)) {
      fs.mkdirSync(dir, { recursive: true });
      console.log(` 📁 폴더 생성: ${dir}`);
    }
  }

  // launchPersistentContext: Chrome 기존 프로필 재사용 → 구글 로그인 세션 유지
  const context = await chromium.launchPersistentContext(CHROME_USER_DATA, {
    headless: false,
    channel: 'chrome',
    acceptDownloads: true,  // Playwright가 다운로드를 가로챔 → saveAs()로 저장, 임시파일 자동 정리
    args: [
      '--disable-blink-features=AutomationControlled',
    ],
  });

  // navigator.webdriver 속성 제거 (Google 봇 감지 우회)
  await context.addInitScript(() => {
    Object.defineProperty(navigator, 'webdriver', { get: () => undefined });
  });

  // 기존 탭 재사용 또는 새 탭 열기
  const pages = context.pages();
  const page: Page = pages.length > 0 ? pages[0]! : await context.newPage();

  // ===== 프롬프트 전용 모드 =====
  if (RUN_PROMPT_ONLY) {
    console.log('\n 💡 프롬프트 전용 모드 실행\n');
    await loginProcess(page);
    await promptOnlyProcess(page);
    await context.close().catch(() => {});
    console.log(' 브라우저 종료');
    return;
  }

  await loginProcess(page);

  if (RUN_GANGNAM)  await gangnamProcess(page);
  else console.log('\n    [GangNam Process] skip (RUN_GANGNAM = false)');

  if (RUN_GDRIVE)   await gdriveProcess(page);
  else console.log('\n    [GDrive Process] skip (RUN_GDRIVE = false)');

  if (RUN_CLAUDE)   await claudeProcess(page);
  else console.log('\n    [ClaudeAI Process] skip (RUN_CLAUDE = false)');

  // Process 4 removed to avoid confusion

  console.log('\n 5분 대기 중... (확인 후 Ctrl+C 로 종료하세요)');
  await new Promise((resolve) => setTimeout(resolve, 300000));

  await context.close().catch(() => {});
  console.log(' 브라우저 종료');
}

main().catch((err) => {
  console.error(' 오류 발생:', err);
  process.exit(0);
});
