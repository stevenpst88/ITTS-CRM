require('dotenv').config();
const express = require('express');
const cors = require('cors');
const multer = require('multer');
const path = require('path');
const fs = require('fs');
const { v4: uuidv4 } = require('uuid');
const XLSX = require('xlsx');
const xlsxGuard = require('./lib/xlsxSafe').uploadGuard();   // SEC-05：匯入檔先過安全閘門（xlsx 有界解壓＋重新封裝）再交給 SheetJS
const session = require('express-session');
const bcrypt = require('bcryptjs');
const { rateLimit, ipKeyGenerator } = require('express-rate-limit');
const helmet = require('helmet');
const compression = require('compression');
const crypto = require('crypto');
const db = require('./db');
const { deriveGitInfo } = require('./lib/gitInfo');   // 版本資訊頁：Vercel 部署提交資訊（白名單變數）
const { deriveRuntimeInfo } = require('./lib/runtimeInfo');   // 版本資訊頁：由真實環境推導部署／資料庫型態
const AuditStore = require('./lib/auditStore');   // 稽核事件（只增不改）的篩選／輸出共用函式
const jwtSession = require('./middleware/jwtSession');
const storage = require('./storage');
const gemini = require('./ai/gemini');
const apiMonitor = require('./lib/apiMonitor');
const pushNotify = require('./lib/pushNotify');
const pipelineDateWarning = require('./lib/pipelineDateWarning');   // 商機動態報表：反覆延後警示／台北月界
const secretBox = require('./lib/secretBox');
const SU = require('./lib/safeUrl');   // SEC-08：外連 URL 的 SSRF 防護（與稽核錨點 webhook 共用）
const productCatalog = require('./lib/productCatalog');
const WONC = require('./lib/wonAutoCustomer');   // 商機成交→綁定名片自動轉客戶（WON_AUTO_CUSTOMER=0 關閉）
const NTA = require('./lib/notifActions');   // 鈴鐺：清除通知（DELETE /api/notifications）與合約到期提醒「已處理」（POST /api/contract-reminders/:id/dismiss）的純邏輯
const MA = require('./lib/maTracking');   // 成交納管／任務卡／合約串接的純邏輯（MA_TRACKING=1 才啟用；與 QTERM 同一個開關）
const MAR = require('./lib/maRoutes');   // 其端點、稽核與通知；register 在檔案尾端，PUT／DELETE／restore 內呼叫掛鉤
const MRR = require('./lib/maReminderRoutes');   // 到期「活規則」提醒（P3a）：規則設定／試算器端點、掃描（cron＋poll-bundle 補掃）、動態鈴鐺 maReminders；MA_TRACKING=1 才啟用
const QTERM = require('./lib/quoteTerms');   // 報價單品項服務期間／商品類型（MA_TRACKING=1 才啟用，預設關閉）
const CREQ = require('./lib/companyRequests');   // 統編查無→申請行銷建檔（COMPANY_REQUESTS=off 整個關閉）
const cardTasks = require('./lib/companyCardTasks');   // 企業主檔責任業務＋待補名片待辦（推導狀態；COMPANY_CARD_TASKS=off 整個關閉）
const createPlanGuard = require('./middleware/planGuard');
const createAiCreditsMiddleware = require('./middleware/aiCredits');

const app = express();
// 帳號鎖定／閒置逾時（兩個開關預設關閉；見 lib/loginGuard.js）。鎖定狀態存在主資料 blob 的 loginFailures
const accessReview = require('./lib/accessReview');   // 季度帳號與權限覆核報表（純函式）
const loginGuard = require('./lib/loginGuard').create({ store: { load: () => db.load(), save: (d) => db.save(d) }, sharedStore: process.env.DB_BACKEND === 'postgres' });
const PORT = process.env.PORT || 3000;

// ── 信任 Vercel 代理（取得正確的 req.ip / HTTPS 判斷）──
if (process.env.NODE_ENV === 'production') {
  app.set('trust proxy', 1);
}

// ── API 路徑大小寫防護 ──────────────────────────────────
// Express 路由預設不分大小寫（/API/quotations 會命中 /api/quotations 的路由），
// 但下方多個 middleware（唯讀/路徑白名單/強制改密碼…）用區分大小寫的 startsWith('/api/') 判斷，
// 大寫路徑會整個繞過它們。這裡統一擋掉「前綴不是小寫 /api/」的 API 路徑。
app.use((req, res, next) => {
  if (/^\/api\//i.test(req.path) && !req.path.startsWith('/api/')) {
    return res.status(404).json({ error: '找不到此 API 端點' });
  }
  next();
});

// ── CSP Report-Only 違規回報端點（CSP_REPORT_ONLY=off 時完全不註冊）──────────────────────
// 公開（登入頁也會回報）、放在 db.ready／session／全域 apiLimiter 之前：回報洪水不能吃掉使用者的 API 速率額度、
// 也不能每筆都觸發一次資料庫 stale check。清洗／限流／去重／稽核預算全在 lib/cspReport.js。
const cspReport = require('./lib/cspReport');
const cspReportOn = cspReport.reportOnlyEnabled(process.env);
const cspRep = cspReport.create({
  env: process.env,
  writeLog: (action, operator, target, detail, req) => writeLog(action, operator, target, detail, req),
  holdForFlush: (req) => flushAuditBeforeEnd(req),
  auditMode: () => db.auditStore.mode(),
});
if (cspReportOn) cspRep.register(app, express);

// ── Postgres backend：每個 API 請求前 ready()（會做輕量 stale check 確保跨實例新鮮）──
// 只套用在 /api/：靜態檔（JS/CSS/圖）不需要 DB，跳過以免每個資產都打一次 DB 拖慢載入。
// 啟動預熱改成「懶載入」：模組載入時不碰資料庫（Vercel 一次載入約 40 個靜態檔、各起一個冷實例，
// 原本每個實例都在 import 時 db.ready()＋遷移＋apiMonitor.ready()，造成連線風暴與多實例同時讀改寫）。
// 實例內第一次 ready 成功之後，遷移與到期提醒只跑一次（見 startInstanceTasksOnce）。
let _instanceTasksStarted = false;   // 只在 db.ready() 成功後才設；ready 失敗時保持 false，下個請求會重試
let _apiMonitorLoading = false;
let _apiMonitorLoaded = false;
function startInstanceTasksOnce() {
  if (!_instanceTasksStarted) {
    _instanceTasksStarted = true;
    // 不阻塞請求、失敗只記 console；順序與原本啟動預熱相同
    try {
      migrateOwner();
      migrateStage成交ToWon();
      checkOverdueReminders();
    } catch (e) { console.error('[db] post-ready tasks failed:', e); }
  }
  if (!_apiMonitorLoaded && !_apiMonitorLoading) {
    _apiMonitorLoading = true;
    apiMonitor.ready()
      .then(() => { _apiMonitorLoaded = true; })
      .catch((e) => console.error('[apiMonitor] preload failed:', e))
      .finally(() => { _apiMonitorLoading = false; });
  }
}
// 共用：等 db.ready()；成功後觸發一次性工作；失敗回 503
function dbReadyMiddleware(req, res, next) {
  db.ready().then(() => {
    startInstanceTasksOnce();
    next();
  }).catch((err) => {
    console.error('[db] ready middleware error:', err);
    res.status(503).json({ error: '資料庫初始化失敗，請稍後再試' });
  });
}
if (process.env.DB_BACKEND === 'postgres') {
  app.use((req, res, next) => {
    if (!req.path.startsWith('/api/')) return next();
    return dbReadyMiddleware(req, res, next);
  });
}

// ── Session 設定 ────────────────────────────────────────
// Vercel Serverless 無持久記憶體：改用 JWT + httpOnly cookie
// 本地開發可用舊 express-session（若 SESSION_BACKEND=memory）
const SESSION_BACKEND = process.env.SESSION_BACKEND || 'jwt';
// 注意：閒置 30 分鐘自動登出（滑動視窗）只實作在 jwt 模式（middleware/jwtSession.js，正式站與預設本機都用這個）；
// SESSION_BACKEND=memory 的舊 express-session 路徑只有 8 小時 cookie，前端的 idle-timeout.js 仍會在 30 分鐘後自行登出。

if (SESSION_BACKEND === 'memory') {
  // 本地/傳統伺服器用
  app.use(session({
    secret: process.env.SESSION_SECRET || (() => { throw new Error('SESSION_SECRET 未設定，請建立 .env 檔案'); })(),
    resave: false,
    saveUninitialized: false,
    cookie: {
      maxAge: 8 * 60 * 60 * 1000,
      httpOnly: true,
      sameSite: 'strict',
      secure: process.env.NODE_ENV === 'production'
    }
  }));
} else {
  // Serverless / Vercel 用（推薦）
  app.use(jwtSession);
}

// ── 每次請求即時比對帳號現況（內控：停用／降權／離職立即生效）──────────────
// JWT 是 stateless（8 小時），本地 express-session 也是登入當下的快照。這裡在所有受保護邏輯之前，
// 以 auth 帳號紀錄為準：帳號不存在或 active===false → 清 cookie、回 401；其餘用 DB 現值覆寫
// session 內的 role / displayName / bu / viewOwnerScope / viewGroupId（就地修改，不重簽 cookie，不信任 cookie 副本）。
// 成本：Postgres 模式 db.load() 為記憶體快照（stale check 已在上方 ready 中介層）；JSON 模式以 auth.json 的
// mtime+size 判斷變動、並有 5 秒 TTL 後備，saveAuth() 也會主動作廢，所以不會每次請求都讀檔。
const SESSION_PWD_BINDING = !/^(off|0|false|no)$/i.test(String(process.env.SESSION_PWD_BINDING || '').trim());   // 預設開
const SESSION_ACCT_TTL_MS = 5000;
let _sessAcctCache = null; // { t, key, map }
function invalidateSessionAcctCache() { _sessAcctCache = null; }
function _authFileKey() {
  try { const st = fs.statSync(path.join(__dirname, 'auth.json')); return st.mtimeMs + ':' + st.size; } catch { return ''; }
}
function lookupAccountForSession(username) {
  if (_USE_DB_FOR_META) return loadAuth().users.find(u => u.username === username) || null;
  const key = _authFileKey();
  const now = Date.now();
  if (!_sessAcctCache || _sessAcctCache.key !== key || now - _sessAcctCache.t > SESSION_ACCT_TTL_MS) {
    const map = new Map();
    loadAuth().users.forEach(u => map.set(u.username, u));
    _sessAcctCache = { t: now, key, map };
  }
  return _sessAcctCache.map.get(username) || null;
}
const _sessRejectLogAt = new Map(); // username -> 上次寫稽核的時間（每人每分鐘最多一筆）
function _logSessionRejected(req, username, reason) {
  const now = Date.now();
  const last = _sessRejectLogAt.get(username) || 0;
  if (now - last < 60000) return;
  _sessRejectLogAt.set(username, now);
  if (_sessRejectLogAt.size > 500) { for (const [k, t] of _sessRejectLogAt) if (now - t > 60000) _sessRejectLogAt.delete(k); }
  try {
    flushAuditBeforeEnd(req);
    writeLog('SESSION_REJECTED_INACTIVE', username, username,
      `已登入的連線被拒絕：${reason}（請求 ${req.method} ${String(req.path).slice(0, 80)}）；連線已強制登出`, req);
  } catch (e) { console.error('[session-reject log]', e); }
}
// 純靜態資產（GET/HEAD＋_client 內實際存在的檔案）不做「帳號不存在／停用／密碼已變更 → 強制登出」判斷：
// 這類請求不經過 db.ready()（只套 /api/），跨實例時記憶體快取可能過期，會把剛建立／剛改密碼的帳號誤踢（載入畫面約 40 個靜態檔幾乎必中）。
// 靜態檔不含資料，存取仍由後面的 requireAuth 把關；/api/ 開頭的請求、/uploads、/admin.html、其他動態路由維持原判斷。（lib/staticAssets.js）
const staticAssets = require('./lib/staticAssets').create(path.join(__dirname, '_client'));
app.use((req, res, next) => {
  const su = req.session && req.session.user;
  if (!su || !su.username) return next();
  if (staticAssets.isStaticAsset(req)) return next();
  let acct;
  try { acct = lookupAccountForSession(su.username); } catch (e) { console.error('[session-refresh]', e); return next(); }
  // 資安審查 M6：登入憑證綁密碼版本。舊 token（部署前簽發、沒有 pwa 欄位）一律放行（寬限，最長 8 小時自然汰換）；SESSION_PWD_BINDING=off 可整個關掉
  const pwdStale = !!acct && acct.active !== false && SESSION_PWD_BINDING && typeof su.pwa === 'string' && su.pwa !== (acct.passwordChangedAt || '');
  const bad = !acct ? '帳號已不存在' : (acct.active === false ? '帳號已停用' : (pwdStale ? '密碼已變更，舊的登入已失效' : null));
  if (bad) {
    _logSessionRejected(req, su.username, bad);
    const finish = () => {
      if (req.path.startsWith('/api/') && req.path !== '/api/login' && req.path !== '/api/logout') {
        res.set('X-Session-Expired', '1');
        return res.status(401).json({ error: '帳號已停用或不存在，請重新登入', code: 'SESSION_INVALID' });
      }
      next();
    };
    try { req.session.destroy(() => { try { res.clearCookie('connect.sid'); } catch {} finish(); }); }
    catch (e) { finish(); }
    return;
  }
  // 以 DB 現值為準（就地更新，不重簽 cookie）
  su.role = acct.role || 'user';
  if (acct.displayName) su.displayName = acct.displayName;
  su.bu = normalizeBu(acct.bu);
  su.quoteMode = QM.modeOf(acct);   // 只進自己的 session（/api/me 回給本人）；他人的 quoteMode 只有 GET /api/admin/users 給管理員
  if (su.role === 'tecopm' || su.role === 'groupsales') {
    su.viewOwnerScope = acct.viewOwnerScope || null;
    su.viewGroupId = acct.viewGroupId || null;
    try { const g = (db.load().groups || []).find(x => x.id === su.viewGroupId); su.viewGroupName = (g && g.name) || ''; } catch {}
  } else {
    delete su.viewOwnerScope; delete su.viewGroupId; delete su.viewGroupName;
  }
  next();
});

// ── 閒置逾時（M-01：單一機制）────────────────────────────────────────────────────────────
// JWT 模式（正式站與預設本機）：閒置長度與 8 小時上限由 middleware/jwtSession.js 一手負責（SESSION_IDLE_MINUTES 也由它讀，未設定＝30 分鐘）；
//   它判定逾時時只在 req 上標記，這裡負責補寫 SESSION_IDLE_TIMEOUT 稽核（同一人 60 秒內最多一筆）。
// SESSION_BACKEND=memory：由 loginGuard.idleMiddleware 執行（SESSION_IDLE_MINUTES>0 才啟用）。
// 輪詢端點（poll-bundle／notifications／announcements/active 的 GET）兩邊都不算活動，路徑清單共用 lib/sessionIdle.js。
const _idleLogAt = new Map();
function idleExpireAudit(req, username, kind) {
  const now = Date.now();
  if (!username || now - (_idleLogAt.get(username) || 0) < 60000) return;
  _idleLogAt.set(username, now);
  if (_idleLogAt.size > 500) { for (const [k, t] of _idleLogAt) if (now - t > 60000) _idleLogAt.delete(k); }
  flushAuditBeforeEnd(req);
  const mins = Math.round((jwtSession.IDLE_MS / 60000) * 100) / 100;
  writeLog('SESSION_IDLE_TIMEOUT', username, username,
    kind === 'idle' ? `閒置超過 ${(loginGuard.config.idleMinutes || mins)} 分鐘，連線已強制登出（請求 ${req.method} ${String(req.path).slice(0, 80)}）`
      : `登入已超過 8 小時，連線已強制登出（請求 ${req.method} ${String(req.path).slice(0, 80)}）`, req);
}
app.use((req, res, next) => {
  if (req._sessionIdleExpired && req._sessionIdleUser) { try { idleExpireAudit(req, req._sessionIdleUser, 'idle'); } catch (e) { console.error('[idle audit]', e && e.message); } }
  next();
});
app.use(loginGuard.idleMiddleware({
  isJwt: SESSION_BACKEND !== 'memory',
  onExpire: (req, username, kind) => idleExpireAudit(req, username, kind),
}));

// ── 安全 HTTP Headers (helmet) ────────────────────────────
app.use(helmet({
  // Content Security Policy：useDefaults:false 完全自訂，避免 Helmet v8 預設
  // 加入 script-src-attr 'none' 封鎖 onclick= 等 HTML 內嵌事件處理器
  contentSecurityPolicy: {
    useDefaults: false,
    directives: {
      "default-src":      ["'self'"],
      "script-src":       ["'self'", "'unsafe-inline'", "https://cdn.jsdelivr.net"],
      "script-src-attr":  ["'unsafe-inline'"],   // 允許 onclick/onchange 等行內事件
      "style-src":        ["'self'", "'unsafe-inline'"],
      "img-src":          ["'self'", "data:", "blob:"],
      "connect-src":      ["'self'"],
      "font-src":         ["'self'"],
      "object-src":       ["'none'"],
      "frame-src":        ["'none'"],
      "frame-ancestors":  ["'none'"],
      "base-uri":         ["'self'"],
      "form-action":      ["'self'"],
      "upgrade-insecure-requests": []
    }
  },
  crossOriginEmbedderPolicy: false,  // 避免影響現有圖片/資源載入
  xFrameOptions:      { action: 'DENY' },          // 雙重防止 Clickjacking
  xContentTypeOptions: true,                        // 防止 MIME sniffing
  referrerPolicy:     { policy: 'strict-origin-when-cross-origin' },
  // HSTS：強制 HTTPS（僅在 production 啟用，避免本地開發 HTTP 卡關）
  strictTransportSecurity: process.env.NODE_ENV === 'production'
    ? { maxAge: 31536000, includeSubDomains: true, preload: false }
    : false
}));

// Permissions-Policy：禁用不需要的瀏覽器 API（攝影機、麥克風、地理位置等）
app.use((req, res, next) => {
  res.setHeader('Permissions-Policy',
    'geolocation=(), microphone=(), camera=(), payment=(), usb=()');
  next();
});

// ── CSP Report-Only：目標嚴格政策只「觀察」，不影響上面 helmet 的強制 CSP（CSP_REPORT_ONLY=off 時不加標頭）──
// 違規回報 → POST /api/csp-report → 稽核 CSP_VIOLATION；摘要見後台版本資訊頁。規劃與分期見 lib/cspReport.js 檔頭。
{ const cspRo = cspReport.reportOnlyMiddleware(process.env); if (cspRo) app.use(cspRo); }

// ── CORS：限制只允許本機與同網域 ────────────────────────────
const ALLOWED_ORIGINS = (process.env.ALLOWED_ORIGINS || 'http://localhost:3000')
  .split(',').map(s => s.trim());

app.use(cors({
  origin: (origin, cb) => {
    // 允許無 Origin（server-to-server 或同頁導覽）
    if (!origin) return cb(null, true);
    // 允許明確設定的來源
    if (ALLOWED_ORIGINS.includes(origin)) return cb(null, true);
    // 允許 Vercel 自動注入的 VERCEL_URL（形如 itts-crm.vercel.app）
    if (process.env.VERCEL_URL && origin === `https://${process.env.VERCEL_URL}`) return cb(null, true);
    // 允許 VERCEL_BRANCH_URL / VERCEL_PROJECT_PRODUCTION_URL（多 alias 部署）
    const vercelProd = process.env.VERCEL_PROJECT_PRODUCTION_URL;
    if (vercelProd && origin === `https://${vercelProd}`) return cb(null, true);
    cb(new Error('CORS 不允許此來源'));
  },
  credentials: true
}));

// ── 登入速率限制 ──────────────────────────────────────────
const loginLimiter = rateLimit({
  windowMs: 15 * 60 * 1000,
  max: 20,
  standardHeaders: true,
  legacyHeaders: false,
  handler: (req, res) => {
    apiMonitor.recordRateLimit('login');
    try { auditLoginRateLimited(req); } catch (e) { console.error('[login-rate audit]', e && e.message); }
    res.status(429).json({ success: false, message: '嘗試次數過多，請 15 分鐘後再試' });
  }
});

// ── API 全域速率限制 ──────────────────────────────────────
const apiLimiter = rateLimit({
  windowMs: 60 * 1000,
  max: 300,
  standardHeaders: true,
  legacyHeaders: false,
  skip: req => /\.(css|js|png|svg|ico|woff2?)$/.test(req.path),
  handler: (req, res) => {
    apiMonitor.recordRateLimit('api');
    res.status(429).json({ error: '請求過於頻繁，請稍後再試' });
  }
});

app.use(express.json({ limit: '2mb' }));        // 限制 request body 大小
app.use(express.urlencoded({ extended: false, limit: '2mb' }));

// ── 回應壓縮（gzip）：JSON / HTML 回應省 60-80% 頻寬 ───────────
app.use(compression({
  threshold: 1024,    // <1KB 不壓縮（壓縮反而變大）
  level: 6,           // 預設等級，平衡壓縮率與 CPU
}));

// ── DB 寫入完成保證 middleware ─────────────────────────────
// 修復 bug：在 Vercel serverless，db.save() 是非同步背景寫入，
// 若 function 在寫入完成前被回收，資料會遺失，過幾分鐘 cold start 從 DB 拉回舊資料 → 用戶看到「資料還原」
// 解法：在 POST/PUT/DELETE/PATCH 的 response 送出前，自動 await db.flush()
app.use((req, res, next) => {
  if (!['POST', 'PUT', 'DELETE', 'PATCH'].includes(req.method)) return next();
  const origEnd = res.end.bind(res);
  res.end = function (...args) {
    // 簽核信件：先等這個請求累積的寄信工作做完（lib/mail/quoteMail.js 把 promise 放進 req._mailPending；永不 reject），
    // 再 flush（寄信會寫稽核）。Vercel 回應送出後實例可能被凍結，所以不能像 Web Push 那樣發了就不管。沒有寄信時幾乎零成本。
    // 有時限：waitPending 最多等 12 秒（每封寄信 promise 本身另有 10 秒上限）；outbox／資料庫卡住時放手，業務回應照送。
    quoteMail.waitPending(req)
      .then(() => (db.flush ? db.flush() : null))
      .catch((e) => console.error('[db.flush] error before response:', e))
      .finally(() => origEnd(...args));
    return res;
  };
  next();
});

// ── Phase 3：View / Edit 模式攔截 ─────────────────────────
// 若使用者 accessMode === 'view'，所有寫入操作回 403。
// admin 角色永遠視為 edit（即使 accessMode 被設成 view 也忽略）。
const _ACCESS_VIEW_EXEMPT_PATHS = new Set([
  '/api/login',
  '/api/logout',
  '/api/user/password',     // 唯讀使用者仍可改自己密碼
]);
app.use((req, res, next) => {
  if (!['POST', 'PUT', 'DELETE', 'PATCH'].includes(req.method)) return next();
  if (_ACCESS_VIEW_EXEMPT_PATHS.has(req.path)) return next();
  // 報價單 PDF 下載的稽核紀錄：唯讀帳號也能下載 PDF（和 Excel 的 GET 一樣），不能因為是 POST 而漏記
  if (/^\/api\/quotations\/[^/]+\/(?:export-log|issue)$/.test(req.path)) return next();   // issue＝正式文件發出（唯讀帳號也能下載，必須留紀錄）
  // 公告「我知道了」：只寫入自己的已讀回條，唯讀帳號也必須能確認，否則一次性公告會永遠彈出
  if (/^\/api\/announcements\/[^/]+\/ack$/.test(req.path)) return next();
  // 顧問成本草稿試算（cost-sync）：用 POST 帶草稿內容，但伺服器端完全不寫入（只回算好的數字／預覽），與 export-log 同理不受唯讀模式影響
  if (/^\/api\/quotations\/[^/]+\/cost-draft\/(?:summary|pnl-preview)$/.test(req.path)) return next();
  if (!req.session || !req.session.user) return next(); // 未登入交由後續 requireAuth 處理
  try {
    const auth = loadAuth();
    const u = auth.users.find(x => x.username === req.session.user.username);
    if (!u) return next();
    if (u.role === 'admin') return next(); // admin 強制 edit
    if (u.accessMode === 'view') {
      return res.status(403).json({ error: '您目前為唯讀模式，無法執行此操作' });
    }
  } catch (e) {
    console.error('[access-view middleware]', e);
  }
  next();
});

// ── AI 功能速率限制（每人每分鐘 5 次）─────────────────────
const aiLimiter = rateLimit({
  windowMs: 60 * 1000,
  max: 5,
  standardHeaders: true,
  legacyHeaders: false,
  keyGenerator: (req) => req.session?.user?.username || ipKeyGenerator(req),
  handler: (req, res) => {
    apiMonitor.recordRateLimit('ai');
    const user = req.session?.user?.username || req.ip;
    console.warn(`[aiLimiter] 429 triggered by ${user} on ${req.path}`);
    res.status(429).json({ error: 'AI 功能使用過於頻繁，請 1 分鐘後再試（每分鐘上限 5 次）' });
  }
});

// ── API 全域速率限制套用 ──────────────────────────────────
app.use('/api/', apiLimiter);

// ── 訂閱方案存取管控（需在 apiLimiter 後）────────────────
const planGuard = createPlanGuard(loadAuth);
app.use('/api/', planGuard);

// ── AI Credits 扣點中介（每功能獨立呼叫）──────────────────
const aiCreditsGuard = createAiCreditsMiddleware(loadAuth, saveAuth);

// ── 輸入清理工具函式 ──────────────────────────────────────
/**
 * 從 body 取出字串，限制最大長度，去除首尾空白
 * @param {any} val
 * @param {number} maxLen
 * @returns {string}
 */
function sanitizeStr(val, maxLen = 500) {
  if (val === null || val === undefined) return '';
  return String(val).trim().slice(0, maxLen);
}
/** 驗證整數範圍，回傳 NaN 代表失敗 */
function sanitizeInt(val, min = -Infinity, max = Infinity) {
  const n = parseInt(val, 10);
  if (isNaN(n) || n < min || n > max) return NaN;
  return n;
}
/** 驗證正浮點數 */
function sanitizePositiveFloat(val) {
  const n = parseFloat(val);
  if (isNaN(n) || n < 0) return NaN;
  return n;
}
/** 簡易 Email 格式驗證 */
function isValidEmail(val) {
  return /^[^\s@]{1,100}@[^\s@]{1,254}$/.test(String(val));
}

// ── 驗證 Middleware ──────────────────────────────────────
// 登入失效的 401 一律帶 X-Session-Expired（idle＝因為閒置逾時；1＝其他原因），前端 idle-timeout.js 靠這個標頭
// 判斷「是登入過期」而不是「舊密碼不正確」之類的業務 401，不必解析回應內容
function sessionExpiredHeader(req, res) {
  res.set('X-Session-Expired', req._sessionIdleExpired ? 'idle' : '1');
}
function requireAuth(req, res, next) {
  if (req.session && req.session.user) return next();
  if (req.path.startsWith('/api/')) { sessionExpiredHeader(req, res); return res.status(401).json(req._sessionIdleExpired ? { error: '閒置過久，已自動登出，請重新登入', code: 'SESSION_IDLE_TIMEOUT' } : { error: '請先登入' }); }
  res.redirect('/login.html');
}

// ── Auth helpers ────────────────────────────────────────
// Serverless 相容：當 DB_BACKEND=postgres 時，auth / audit 也存在 app_data.content 裡
const _USE_DB_FOR_META = (process.env.DB_BACKEND === 'postgres');

// ── 角色功能權限（Phase 1：功能可見性勾選表）─────────────
// 18 個側邊導覽功能 + 各角色預設可見性
const FEATURE_REGISTRY = [
  { key: 'home',            label: '首頁',                  icon: '🏠', navId: 'navHome' },
  { key: 'managerHome',     label: '主管首頁',              icon: '👔', navId: 'navManagerHome' },
  { key: 'execDash',        label: 'Executive Dashboard',   icon: '📈', navId: 'navExecDash' },
  { key: 'prospects',       label: '潛在客戶',              icon: '🌱', navId: 'navProspects' },
  { key: 'contacts',        label: '聯絡人',                icon: '👤', navId: 'navContacts' },
  { key: 'companyMaster',   label: '企業主檔',              icon: '🏢', navId: 'navCompanyMaster' },
  { key: 'visits',          label: '拜訪記錄',              icon: '📋', navId: 'navVisits' },
  { key: 'targets',         label: '業績目標',              icon: '🎯', navId: 'navTargets' },
  { key: 'forecast',        label: '銷售預測報表',          icon: '📊', navId: 'navForecast' },
  { key: 'pipeline',        label: '商機看板',              icon: '💼', navId: 'navPipeline' },
  { key: 'pipelineReport',  label: '商機動態報表',          icon: '📑', navId: 'navPipelineReport' },
  { key: 'bizAnalysis',     label: '商機分析',              icon: '📊', navId: 'navBizAnalysis' },
  { key: 'yoy',             label: 'YoY 營收同期比',        icon: '📅', navId: 'navYoy' },
  { key: 'contractGroup',   label: '合約管理',              icon: '📄', navId: 'navContractGroup' },
  { key: 'accountingGroup', label: '帳務管理',              icon: '💰', navId: 'navAccountingGroup' },
  { key: 'lostOpp',         label: '流失商機',              icon: '🪦', navId: 'navLostOpp' },
  { key: 'keyAccount',      label: 'Key Account（重點客戶）', icon: '⭐', navId: 'navKeyAccount' },
  { key: 'transfer',        label: '名單移轉',              icon: '🔄', navId: 'navTransfer' },
  { key: 'campaigns',       label: '行銷活動',              icon: '🎪', navId: 'navCampaigns' },
  { key: 'leads',           label: 'Lead 管理',             icon: '🎣', navId: 'navLeads' },
  { key: 'quotations',      label: '報價單',                icon: '📋', navId: 'navQuotations' },
  // 職能專屬首頁（玻璃 UI 階段 2c）：只預設開給對應角色；其他角色在「功能權限」頁可自行勾選
  { key: 'marketingHome',   label: '行銷首頁',              icon: '🎣', navId: 'navMarketingHome' },
  { key: 'consultHome',     label: '顧問首頁（報價成本）',  icon: '🧮', navId: 'navConsultHome' },
];
// 秘書唯讀客戶視圖（SECRETARY_CUSTOMERS=1 才登錄功能鍵；關閉時 FEATURE_REGISTRY／DEFAULT_ROLE_PERMISSIONS 與原本完全相同）
const SCU = require('./lib/secretaryCustomers');
if (SCU.enabled()) FEATURE_REGISTRY.push({ key: 'secretaryCustomers', label: '我的客戶（唯讀・秘書）', icon: '📮', navId: 'navSecretaryCustomers' });
const KNOWN_ROLES = ['admin','executive','manager1','manager2','secretary','tecopm','groupsales','marketing','user','accounting_manager','finance_manager','consult_manager_south','consult_manager_north'];
const ALL_FEATURES = FEATURE_REGISTRY.map(f => f.key);
// 跨 BU 全公司視角的角色（不受 BU 隔離限制）
const CROSS_BU_ROLES = ['admin','executive','accounting_manager','finance_manager'];
const DEFAULT_ROLE_PERMISSIONS = {
  admin:              ALL_FEATURES,
  executive:          ['home','managerHome','execDash','prospects','contacts','companyMaster','visits','targets','forecast','pipeline','pipelineReport','bizAnalysis','contractGroup','accountingGroup','quotations','keyAccount'],
  manager1:           ['home','managerHome','execDash','prospects','contacts','companyMaster','visits','targets','forecast','pipeline','pipelineReport','bizAnalysis','contractGroup','accountingGroup','lostOpp','transfer','quotations','keyAccount'],
  manager2:           ['home','managerHome','execDash','prospects','contacts','companyMaster','visits','targets','forecast','pipeline','pipelineReport','bizAnalysis','contractGroup','accountingGroup','lostOpp','transfer','quotations','keyAccount'],
  secretary:          ['home','managerHome','targets','forecast','accountingGroup','yoy','quotations'],
  tecopm:             ['forecast','prospects','contacts','visits','pipeline'],
  groupsales:         ['forecast','prospects','contacts','visits','pipeline'],
  marketing:          ['marketingHome','campaigns','leads','contacts','prospects','companyMaster','pipeline'],
  user:               ['home','prospects','contacts','companyMaster','visits','targets','forecast','pipeline','pipelineReport','bizAnalysis','contractGroup','accountingGroup','lostOpp','quotations','keyAccount'],
  accounting_manager: ['home','execDash','accountingGroup','quotations','keyAccount','bizAnalysis'],
  finance_manager:    ['home','execDash','targets','forecast','pipeline','accountingGroup','keyAccount','bizAnalysis'],
  // 南區／北區顧問主管：目前只開「首頁」與「報價單」（主要用途是擔任報價單的成本填寫人，名單在報價單頁的簽核設定維護）。
  // 資料可視範圍沿用「未列舉角色」的預設＝只看自己；要放寬（例如看顧問團隊）需另外決定，管理員可在「功能權限」頁調整導覽。
  consult_manager_south: ['home','consultHome','quotations'],
  consult_manager_north: ['home','consultHome','quotations'],
};
// 預設只給秘書。已存過權限矩陣的環境，getRolePermissions 會把「DEFAULT 含它、且儲存時尚未知道」的全新功能自動補上
if (SCU.enabled()) DEFAULT_ROLE_PERMISSIONS.secretary = DEFAULT_ROLE_PERMISSIONS.secretary.concat([SCU.FEATURE_KEY]);

function getRolePermissions() {
  const data = db.load();
  const stored = data.rolePermissions || {};
  const hasAnyStored = Object.keys(stored).length > 0;

  // 偵測「程式新增、admin 還沒設定過」的 feature，依 DEFAULT 自動補上（避免新 nav 看不到）。
  // 關鍵：用「上次儲存權限時記錄的已知功能集合」(rolePermissionsKnownFeatures) 來判斷，
  //   才能區分 (a) 真的程式新加的功能 vs (b) admin 故意從所有角色移除的功能。
  //   若只看「有沒有出現在任何角色」，會把「被刻意停用的功能」誤判成新功能而自動加回（bug）。
  // 向下相容：舊資料沒有 knownFeatures 紀錄時，退回「曾出現過的功能」當已知集合。
  let knownFeatures;
  if (Array.isArray(data.rolePermissionsKnownFeatures)) {
    knownFeatures = new Set(data.rolePermissionsKnownFeatures);
  } else {
    knownFeatures = new Set();
    Object.values(stored).forEach(arr => { if (Array.isArray(arr)) arr.forEach(k => knownFeatures.add(k)); });
  }
  const brandNewFeatures = hasAnyStored
    ? ALL_FEATURES.filter(k => !knownFeatures.has(k))
    : [];

  const result = {};
  KNOWN_ROLES.forEach(role => {
    const defaults = (DEFAULT_ROLE_PERMISSIONS[role] || []).slice();
    if (Array.isArray(stored[role])) {
      const merged = stored[role].filter(k => ALL_FEATURES.includes(k));
      // 補上「全新功能」：若 DEFAULT 該角色包含此 brand-new feature，自動加入
      brandNewFeatures.forEach(k => {
        if (defaults.includes(k) && !merged.includes(k)) merged.push(k);
      });
      result[role] = merged;
    } else {
      result[role] = defaults;
    }
  });
  // admin 永遠擁有所有功能（無法被勾掉）
  result.admin = ALL_FEATURES.slice();
  return result;
}

function saveRolePermissions(matrix) {
  const data = db.load();
  if (!data.rolePermissions) data.rolePermissions = {};
  KNOWN_ROLES.forEach(role => {
    if (role === 'admin') return; // admin 永遠保留全部，不存
    if (Array.isArray(matrix[role])) {
      data.rolePermissions[role] = matrix[role].filter(k => ALL_FEATURES.includes(k));
    }
  });
  // 記錄「此次設定時已知的所有功能」→ 之後只有「比這更新的功能」才算 brand-new（自動補回）；
  // 被 admin 從所有角色移除的功能仍在已知集合內，不會被誤判成新功能加回。
  data.rolePermissionsKnownFeatures = ALL_FEATURES.slice();
  db.save(data);
}

function getUserFeatures(role) {
  if (!role) role = 'user';
  if (role === 'admin') return ALL_FEATURES.slice();
  const matrix = getRolePermissions();
  return matrix[role] || (DEFAULT_ROLE_PERMISSIONS[role] || []).slice();
}

function requireAdmin(req, res, next) {
  if (!req.session || !req.session.user) { sessionExpiredHeader(req, res); return res.status(401).json(req._sessionIdleExpired ? { error: '閒置過久，已自動登出，請重新登入', code: 'SESSION_IDLE_TIMEOUT' } : { error: '請先登入' }); }
  const authData = loadAuth();
  const user = authData.users.find(u => u.username === req.session.user.username);
  if (!user || user.role !== 'admin' || user.active === false)
    return res.status(403).json({ error: '無管理者權限' });
  next();
}

// 客戶池虛擬使用者：客戶可暫存於此，Manager 再分配給實際業務
// - 不可登入（password: null）
// - 不參與業務 KPI 計算
// - 系統自動維護（首次 loadAuth() 時補建）
const POOL_USERNAME = '_pool';
const POOL_USER = {
  username: POOL_USERNAME,
  displayName: '📋 客戶池',
  role: 'pool',
  bu: [],
  active: true,
  accessMode: 'view',
  password: null,
  isSystemAccount: true,
  canDownloadContacts: false,
  canSetTargets: false,
  createdAt: '2026-01-01T00:00:00.000Z'
};

function _ensurePoolUser(auth) {
  if (!auth || !Array.isArray(auth.users)) return auth;
  const existing = auth.users.find(u => u.username === POOL_USERNAME);
  if (!existing) {
    auth.users.push({ ...POOL_USER });
    // 寫回（保存 _pool 為持久使用者）
    try {
      if (_USE_DB_FOR_META) {
        const d = db.load();
        d._auth = auth;
        db.save(d);
      } else {
        fs.writeFileSync(path.join(__dirname, 'auth.json'), JSON.stringify(auth, null, 2), 'utf8');
      }
    } catch (e) {
      console.error('[ensurePoolUser] save failed:', e);
    }
  }
  return auth;
}

/**
 * 人名顯示規則（報表、篩選下拉、通知、匯出的「業務」欄）：暱稱（後台統一設定）> 顯示名稱 > 帳號。
 * 用途：不同 BU 有同名業務（例如 MDM 與 ERP 各有一位 Steven）時，由管理員在後台設不同暱稱來區分。
 * 不可用在「對客戶的文件」（報價單廠商資料的我方業務姓名）：那裡維持業務自填的聯絡資訊／顯示名稱，避免內部暱稱外流。
 * fallback：找不到使用者物件時回傳 fallback（通常是 owner 帳號字串）。
 */
function userLabel(u, fallback) {
  return (u && (u.nickname || u.displayName || u.username)) || fallback || '';
}

function loadAuth() {
  let auth;
  if (_USE_DB_FOR_META) {
    const d = db.load();
    auth = d._auth || { users: [] };
  } else {
    auth = JSON.parse(fs.readFileSync(path.join(__dirname, 'auth.json'), 'utf8'));
  }
  return _ensurePoolUser(auth);
}

function saveAuth(data) {
  invalidateSessionAcctCache();
  if (_USE_DB_FOR_META) {
    const d = db.load();
    d._auth = data;
    db.save(d);
    return;
  }
  fs.writeFileSync(path.join(__dirname, 'auth.json'), JSON.stringify(data, null, 2), 'utf8');
}

function writeLog(action, operator, target, detail, req) {
  // 稽核事件只增不改（lib/auditStore.js）：Postgres＝audit_events 單列 INSERT（不讀-改-寫、不依賴快取、無筆數上限）；
  // 本機 JSON＝audit.log.jsonl 附加一行。舊資料（audit_log 整包 JSONB／audit.log.json）保留為唯讀歷史。
  // insertAuditEvent 永不 reject：失敗會重試一次，仍失敗記 AUDIT_WRITE_FAILED（console＋備援檔＋計數），請求不受影響。
  db.insertAuditEvent({
    kind: 'log',
    action, operator, target, detail,
    ip: (req && req.ip) || '',
    ua: (req && req.headers && req.headers['user-agent']) || '',
  });
}

/**
 * 資料匯出稽核：每個「把資料帶出系統」的匯出端點在送出檔案前呼叫。
 * 只記筆數、範圍條件、格式，不記個資內容；detail 附「該使用者今日第 N 次匯出」供異常量查核
 * （計數存在行程記憶體，Vercel 多實例各自計數，只作輔助指標；權威紀錄是每次匯出各一筆稽核）。
 */
// ── 登入失敗／登出稽核 ─────────────────────────────────────
// LOGIN_FAIL 的 HTTP 回應一律是同一句通用訊息（不洩漏帳號是否存在、是否停用）；真正的原因（UNKNOWN_USER／BAD_PASSWORD／INACTIVE…）只寫進稽核。
// 嘗試的帳號字串可能是使用者誤把密碼打進帳號欄：只留前 40 字、去控制字元與 < >。
// 同一 IP＋同一帳號 30 秒內重複失敗只記第一筆，之後合併成計數，下一筆會註明「前一段期間另有 N 次」，避免撞庫／暴力試密碼洗版。
const LOGIN_FAIL_THROTTLE_MS = 30000;
const _loginFailSeen = new Map();   // 'ip|username' -> { t, n }
function sanitizeAttemptName(v) {
  return String(v == null ? '' : v).split('').map((ch) => { const c = ch.charCodeAt(0); return (c < 32 || c === 127 || ch === '<' || ch === '>') ? ' ' : ch; }).join('').trim().slice(0, 40);
}
function auditLoginFail(req, attempted, reason) {
  try {
    const name = sanitizeAttemptName(attempted);
    const key = (req.ip || '') + '|' + name.toLowerCase() + '|' + reason;   // 原因納入鍵：同一帳號先密碼錯、後來「停用帳號用對密碼」是不同事件，不能被前者吞掉
    const now = Date.now();
    const seen = _loginFailSeen.get(key);
    if (seen && now - seen.t < LOGIN_FAIL_THROTTLE_MS) { seen.n++; return; }
    const merged = seen && seen.n > 0 ? seen.n : 0;
    _loginFailSeen.set(key, { t: now, n: 0 });
    if (_loginFailSeen.size > 2000) { for (const [k, v] of _loginFailSeen) if (now - v.t > LOGIN_FAIL_THROTTLE_MS) _loginFailSeen.delete(k); }
    writeLog('LOGIN_FAIL', name || '(空白)', name || '(空白)',
      `登入失敗：原因=${reason}${merged ? `；此 IP 對此帳號先前 ${Math.round(LOGIN_FAIL_THROTTLE_MS / 1000)} 秒窗內另有 ${merged} 次相同失敗已合併` : ''}`, req);
  } catch (e) { console.error('[auditLoginFail]', e && e.message); }
}
/** 登入失敗：寫稽核（30 秒節流）＋累計鎖定計數（LOGIN_LOCKOUT=1 才有作用）；剛達門檻時另記 LOGIN_LOCKED */
function loginFailed(req, attempted, reason) {
  auditLoginFail(req, attempted, reason);
  try {
    const r = loginGuard.recordFailure(attempted, req.ip);
    if (r && r.justLocked) {
      const name = sanitizeAttemptName(attempted);
      writeLog('LOGIN_LOCKED', name || '(空白)', name || '(空白)',
        `連續登入失敗達 ${loginGuard.config.maxFails} 次，帳號名稱已鎖定至 ${new Date(r.until).toISOString()}（第 ${r.lockCount} 次鎖定；鎖定期間連正確密碼也拒絕，管理員可於後台解鎖）`, req);
    }
  } catch (e) { console.error('[loginFailed]', e && e.message); }
}
const _loginRateSeen = new Map();   // ip -> t
function auditLoginRateLimited(req) {
  const ip = req.ip || '';
  const now = Date.now();
  if (now - (_loginRateSeen.get(ip) || 0) < 60000) return;
  _loginRateSeen.set(ip, now);
  if (_loginRateSeen.size > 1000) { for (const [k, t] of _loginRateSeen) if (now - t > 60000) _loginRateSeen.delete(k); }
  writeLog('LOGIN_RATE_LIMITED', '(未登入)', ip || '(未知 IP)', '登入嘗試次數過多，已暫時封鎖此 IP（15 分鐘窗）', req);
}
// 不存在的帳號也做一次等成本的 bcrypt 比對，讓「帳號不存在／停用／密碼錯」的回應時間相近（成本 12 與新建密碼一致）
let _dummyHashPromise = null;
function dummyBcryptCompare(password) {
  if (!_dummyHashPromise) _dummyHashPromise = bcrypt.hash(crypto.randomBytes(16).toString('hex'), 12);
  return _dummyHashPromise.then(h => bcrypt.compare(String(password), h)).then(() => false);
}

/** GET 請求不會經過上面「寫入型請求 flush」中介層；稽核事件（匯出、停用連線被拒）在 Vercel 上要在回應送出前確保寫入完成，否則實例凍結會漏記 */
function flushAuditBeforeEnd(req) {
  const res = req && req.res;
  if (!res || res._auditFlushWrapped || typeof db.flush !== 'function') return;
  res._auditFlushWrapped = true;
  const origEnd = res.end.bind(res);
  res.end = function (...args) {
    Promise.resolve().then(() => db.flush()).catch((e) => console.error('[audit flush]', e)).finally(() => origEnd(...args));
    return res;
  };
}
const _exportDaily = new Map(); // 'user|YYYY-MM-DD' -> n
function auditExport(req, action, count, scope, format) {
  try {
    const user = (req.session && req.session.user && req.session.user.username) || '?';
    const day = new Date(Date.now() + 8 * 3600e3).toISOString().slice(0, 10);   // 台北日期
    const key = user + '|' + day;
    const n = (_exportDaily.get(key) || 0) + 1;
    _exportDaily.set(key, n);
    if (_exportDaily.size > 2000) { for (const k of _exportDaily.keys()) if (!k.endsWith('|' + day)) _exportDaily.delete(k); }
    flushAuditBeforeEnd(req);
    writeLog(action, user, '資料匯出', `匯出 ${count} 筆；範圍：${scope}；格式：${format || 'xlsx'}；該帳號今日第 ${n} 次匯出`, req);
  } catch (e) { console.error('[auditExport]', e && e.message); }
}

// ── 簽核信件派送（E1–E6）單例 ─────────────────────────────
// 規格與模組分工見 lib/mail/README.md。MAIL_MODE 未設＝off（安全預設）：完全不寄、不渲染、不碰儲存體。
// 本階段真傳輸（Microsoft Graph）還沒實作，live 模式是 stub（回 NOT_CONFIGURED）→ 任何模式都不會真的寄出。
// outbox：雲端（DB_BACKEND=postgres）用獨立資料表（不放進 app_data 主 blob，避免整 row 後寫覆蓋）；本機用 JSON 檔（MAIL_OUTBOX_FILE，預設 mail-outbox.json，已在 .gitignore）。
const { getMailConfig } = require('./lib/mail/config');
const { createOutbox, jsonFileAdapter, postgresAdapter } = require('./lib/mail/outbox');
const { createQuoteMail } = require('./lib/mail/quoteMail');
const { registerMailRoutes } = require('./lib/mail/routes');
const { renderJumpPage } = require('./lib/mail/link');
const { validateUserEmail, maskedAuditDetail } = require('./lib/mail/userEmail');
const AD = require('./lib/auditDiff');
const QM = require('./lib/quoteMode');   // 報價單權限類型 quoteMode（簽核／唯讀二擇一）：非建單角色帳號的職能分工
const mailConfig = getMailConfig();
let _mailPool = null;
/** outbox 專用的 pg 連線（沿用 db/postgres.js、lib/apiMonitor.js 的慣例：max 2、ssl、connectionTimeoutMillis 5000）；第一次查詢才建立 */
function mailPgQuery(sql, params) {
  if (!_mailPool) {
    const { Pool } = require('pg');
    _mailPool = new Pool({
      connectionString: process.env.DATABASE_URL,
      ssl: { rejectUnauthorized: false },
      max: 2,
      idleTimeoutMillis: 10000,
      connectionTimeoutMillis: 5000,
    });
    _mailPool.on('error', (err) => console.error('[mail] pool error:', err));
  }
  return _mailPool.query(sql, params);
}
let mailOutbox = null;
try {
  const mailAdapter = _USE_DB_FOR_META
    ? postgresAdapter({ query: mailPgQuery })
    : jsonFileAdapter({ file: path.resolve(__dirname, mailConfig.outboxFile) });
  mailOutbox = createOutbox(mailAdapter, { config: mailConfig });
} catch (e) {
  console.error('[mail] 寄件匣初始化失敗，簽核信件功能停用（簽核與站內通知不受影響）:', e && e.message);
}
const quoteMail = createQuoteMail({ config: mailConfig, outbox: mailOutbox, db, loadAuth, writeLog });
mailConfig.warnings.forEach((w) => console.warn('[mail config]', w));
/** GET /api/poll-bundle 的機會式清理（每個實例至少間隔 60 秒、最久等 4 秒；MAIL_MODE=off 時零成本）。放在 ETag／304 短路之前，不改 ETag 計算 */
function mailPollDrain(req, res, next) {
  if (!quoteMail.enabled()) return next();
  quoteMail.pollDrain().then(() => next(), () => next());
}

// ── 聯絡人欄位中文標籤 ───────────────────────────────────
const FIELD_LABELS = {
  name:'姓名', nameEn:'英文名', company:'公司', title:'職稱',
  phone:'電話', mobile:'手機', ext:'分機', email:'Email',
  address:'地址', website:'網站', taxId:'統一編號',
  industry:'產業屬性', opportunityStage:'商機分類',
  isPrimary:'主要聯繫窗口', isResigned:'離職狀態', employmentStatus:'人員狀態',
  systemVendor:'系統廠商',
  systemProduct:'系統產品', note:'備註', jobFunction:'職能分類',
  mailingAddress:'郵寄地址', mailingSameAsCompany:'郵寄地址同公司地址'
};

// ── 聯絡人稽核日誌（欄位級異動）：與一般稽核同一個只增不改的事件表（kind='contact'）。
// 舊版寫本機 contact_audit.json（Vercel 唯讀 → 雲端等於沒記）；該檔若存在仍當唯讀歷史合併顯示。
function writeContactAudit(action, req, target, changes) {
  const u = (req && req.session && req.session.user) || {};
  const extra = {
    userName: u.displayName || u.username || '',
    targetId: target.id,
    targetName: target.name || '',
    targetCompany: target.company || '',
    changes: changes || [],
  };
  db.insertAuditEvent({
    kind: 'contact',
    action,          // CREATE | UPDATE | DELETE | RESTORE | PERMANENT_DELETE
    operator: u.username || '',
    target: String(target.id || ''),
    detail: AuditStore.contactDetail(extra),
    ip: (req && req.ip) || '',
    ua: (req && req.headers && req.headers['user-agent']) || '',
    extra,
  });
}

// ── 欄位白名單（Mass Assignment 防護）────────────────────
function pickFields(obj, fields) {
  return fields.reduce((acc, f) => { if (f in obj) acc[f] = obj[f]; return acc; }, {});
}
// ── 名片圖片欄位驗證（防儲存型 XSS：cardImage 會被前端放進 <img src>）──
// 只接受：空值，或本系統上傳回傳的網址 /uploads/<uuid>.<副檔名>（storage/local.js、storage/supabase.js 皆為 uuid+ext）。
// 程式庫內沒有任何流程會產生 data: URL，所以不放行。
const CARD_IMAGE_RE = /^\/uploads\/[0-9a-fA-F-]{36}\.[A-Za-z0-9]{1,10}$/;
function isValidCardImage(v) { return !v || (typeof v === 'string' && CARD_IMAGE_RE.test(v)); }
const CARD_IMAGE_ERR = '名片圖片網址格式不正確（僅接受系統上傳的圖片）';
const CONTACT_FIELDS   = ['name','nameEn','company','title','phone','mobile','ext','email','address','website','taxId','isForeign','industry','opportunityStage','isPrimary','isResigned','employmentStatus','systemVendor','systemProduct','note','cardImage','jobFunction','customerType','productLine','personalDrink','personalHobbies','personalDiet','personalBirthday','personalMemo','bu','mailingAddress','mailingSameAsCompany'];
// 郵寄地址（秘書寄信用）：旗標為 true 時 mailingAddress 一律等於該名片的 address（存算好的結果）；舊名片沒有這兩個鍵
const MAILING_MAX_LEN = 200;
function mailingFlag(v) { return v === true || v === 'true'; }
function mailingLenError(v) {
  if (v === undefined || v === null) return '';
  if (typeof v !== 'string') return '郵寄地址格式不正確';
  if ([...v.trim()].length > MAILING_MAX_LEN) return '郵寄地址不可超過 ' + MAILING_MAX_LEN + ' 字';
  return '';
}
const VISIT_FIELDS     = ['contactId','contactName','visitDate','visitType','topic','content','nextAction','bu','oppId'];
const quoteOppLink = require('./lib/quoteOppLink');   // 報價單 ↔ 商機連結（q.oppId）的共用純函式
const OPP_FIELDS       = ['contactId','contactName','company','category','product','amount','expectedDate','description','stage','visitId','achievedDate','grossMarginRate','bu','businessType','kpiExcluded','dealId'];
// ── 商機 Deal ID（商品目錄標記「需要 Deal ID」的商品，商機必填；規則在 lib/productCatalog.js）──
// 回 { error?, status?, code?, dealId? }：呼叫端 res.status(r.status).json({ error, code })。
// effProduct／effDealId 為「這次寫入後」的有效值；只有呼叫端判斷「這次請求動到 product 或 dealId」才會呼叫（偏更新 {stage} 不呼叫）。
// legacyDealId：商機資料裡「現有」的 dealId（只有 PUT 會傳）。這次送的值與它完全相同（舊資料不是 9 碼）→ 放行不重驗（grandfather）；改成別的值才驗 9 碼數字。
function checkOppDealId(data, effProduct, rawDealId, legacyDealId) {
  let n;
  const legacy = typeof legacyDealId === 'string' ? legacyDealId : '';
  if (legacy && typeof rawDealId === 'string' && rawDealId.trim() === legacy.trim()) n = { ok: true, value: legacy.trim() };
  else n = productCatalog.normalizeDealId(rawDealId);
  if (!n.ok) return { status: 400, code: n.code, error: n.error };
  const rule = productCatalog.resolveDealIdRule(data.productCatalog, effProduct);
  if (rule.requires && !n.value) {
    return { status: 400, code: 'DEAL_ID_REQUIRED', error: '此商品需要填寫 SAP Deal ID（請先到外部網站註冊商機，再把取得的 SAP Deal ID 貼到欄位）' };
  }
  return { dealId: n.value, rule };
}
const CONTRACT_FIELDS  = ['contractNo','company','contactName','product','startDate','endDate','renewDate','amount','yearAmounts','tcv','salesPerson','note','type'];
const RECEIVABLE_FIELDS= ['company','contactName','invoiceNo','invoiceDate','dueDate','amount','paidAmount','currency','note','status'];

// ── KPI 過濾 helper ─────────────────────────────────────
// kpiExcluded = true 表示「歷史補登」，仍存在於商機列表 / 漏斗 / 分類，
// 但不計入業績達成率、月度趨勢、BU 對比、轉換率等 KPI 指標。
const isKpiCounting = (o) => !o.kpiExcluded;

// ── 網址安全驗證 ──────────────────────────────────────────
function sanitizeUrl(url) {
  if (!url) return '';
  const trimmed = url.trim();
  // 只接受 http:// 或 https:// 開頭，防止 javascript: 注入
  return /^https?:\/\//i.test(trimmed) ? trimmed : '';
}

// ── 公司層級欄位同步（新增/更新名片時自動補齊同公司空白欄位）──
// taxId 也納入：補了一張名片的統編，存檔後同步給同公司其他空白名片，
// 再跑「建立/更新企業主檔」即可收成單一統編主檔。
const COMPANY_SYNC_FIELDS = ['phone', 'industry', 'address', 'website', 'systemVendor', 'taxId'];
function syncCompanyFields(data, contact) {
  if (!contact.company) return;
  const siblings = data.contacts.filter(c =>
    !c.deleted && c.owner === contact.owner &&
    c.company === contact.company && c.id !== contact.id
  );
  if (siblings.length === 0) return;
  COMPANY_SYNC_FIELDS.forEach(field => {
    const val = contact[field];
    if (!val) return;          // 來源欄位是空的，無需同步
    siblings.forEach(c => {
      if (!c[field]) {
        c[field] = val;  // 只補空白，不蓋掉已有值
        if (field === 'address' && c.mailingSameAsCompany === true) c.mailingAddress = c.address;   // 已勾「同公司地址」的名片：郵寄地址跟著補上的地址
      }
    });
  });
}

// 主檔產業屬性「覆蓋式」下放到該公司所有名片（依 companyId）：不只補空白、不限 owner，
// 已有值也覆蓋。回傳實際變更的名片數。（不逐張寫稽核以免效能問題；由呼叫端寫一筆摘要 log。）
function overwriteContactsIndustryByCompany(data, companyId, industry) {
  if (!companyId) return 0;
  const ind = String(industry || '');
  let n = 0;
  (data.contacts || []).forEach(c => {
    if (c.deleted || c.companyId !== companyId) return;
    if ((c.industry || '') === ind) return;   // 已相同則略過
    c.industry = ind;
    n++;
  });
  return n;
}

// ════════════════════════════════════════════════════════════
// 🏢 企業主檔（Company Master）— Phase 1 地基
//   一統編一主檔：統編優先當唯一鍵，無統編用「正規化公司名」fallback
//   主檔為「附加參照層」，不影響既有 company 字串 / contactId 連結邏輯
// ════════════════════════════════════════════════════════════
// 統編↔公司名稱一致性規則（前後端單一來源；Vercel includeFiles 已含 _client/**）
const TaxIdGuard = require('./_client/taxid-guard.js');
// 正規化公司名（fallback 比對鍵）：去全形/一般空白、去頭尾、轉小寫
function normalizeCompanyName(s) {
  return String(s || '')
    .replace(/　/g, '')   // 全形空白
    .replace(/\s+/g, '')      // 一般空白
    .trim()
    .toLowerCase();
}
// 更寬鬆的正規化（去公司後綴與標點）：只用於 YoY↔企業主檔 名稱「疑似」比對，不影響主檔比對鍵
function normalizeCompanyLoose(s) {
  let v = normalizeCompanyName(s);
  v = v.replace(/股份有限公司|股份公司|有限公司|企業社|商行|\(股\)|（股）/g, '')
       .replace(/companylimited|co\.?,?ltd\.?|limited|ltd\.?|inc\.?|corp\.?|corporation/g, '')
       .replace(/[.,，、。·\-_/\\()（）「」【】]/g, '');
  return v.trim();
}
// 計算主檔比對鍵：有統編→tax:統編；否則→name:正規化公司名；都沒有→''（無法建檔）
function companyMatchKey(taxId, company) {
  const t = String(taxId || '').trim();
  if (t) return 'tax:' + t;
  const n = normalizeCompanyName(company);
  return n ? 'name:' + n : '';
}
// find-or-create 企業主檔（唯一的主檔比對邏輯，migration / 新增名片 / 未來匯入共用）
// 回傳 master 物件；無統編且無公司名時回 null（無法建檔）
function ensureCompanyMaster(data, src) {
  if (!data.companies) data.companies = [];
  const key = companyMatchKey(src.taxId, src.company);
  if (!key) return null;
  let m = data.companies.find(c => c.matchKey === key);
  if (m) return m;
  m = {
    id: uuidv4(),
    taxId: String(src.taxId || '').trim(),
    matchKey: key,
    name: String(src.company || '').trim(),
    shortName: '',
    capital: null,
    industry: String(src.industry || '').trim(),
    address: String(src.address || '').trim(),
    phone: String(src.phone || '').trim(),
    website: String(src.website || '').trim(),
    region: '',
    customerCode: '',
    buImport: [],
    groupId: null,
    gcisEnriched: false,
    source: src._source || 'manual',
    createdAt: new Date().toISOString(),
    updatedAt: new Date().toISOString(),
  };
  data.companies.push(m);
  return m;
}

// 企業主檔 BU（自動）：名片擁有者(username) 的帳號 BU ∪ 匯入寫入的 buImport，過濾為合法 BU 並依 VALID_BUS 順序輸出
function companyBuUnion(ownerUsernames, buImport, usersByName) {
  const set = new Set();
  (Array.isArray(buImport) ? buImport : []).forEach(b => { if (VALID_BUS.includes(b)) set.add(b); });
  (ownerUsernames || []).forEach(un => {
    const u = usersByName && usersByName[un];
    if (u) normalizeBu(u.bu).forEach(b => { if (VALID_BUS.includes(b)) set.add(b); });
  });
  return VALID_BUS.filter(b => set.has(b));
}

// 跑一遍企業主檔匯入（在傳入的 working 物件上操作）
//   - 正式寫入：working = db.load() 的真實物件，呼叫端負責 db.save()
//   - 乾跑/預覽：working = { companies, industries } 的 clone，丟棄即可不落地
//   比對/建檔沿用 ensureCompanyMaster（唯一主檔邏輯），確保預覽數字 == 實際結果。
//   額外偵測「疑似重複」：某列會新建主檔，但已存在同名（正規化）卻比對鍵不同的主檔
//   （= 一邊有統編、一邊沒有，最典型的歷史資料重複來源）。
function runCompanyImport(working, rows, COL, ctx) {
  if (!working.companies) working.companies = [];
  if (!working.industries) working.industries = [];
  const existingInd = new Set(working.industries);
  // 既有主檔索引：正規化公司名 → [主檔...]（偵測同名但不同鍵的疑似重複）
  const byNorm = new Map();
  const addNorm = (c) => {
    const nn = normalizeCompanyLoose(c.name);
    if (nn.length < 2) return;
    if (!byNorm.has(nn)) byNorm.set(nn, []);
    byNorm.get(nn).push(c);
  };
  working.companies.forEach(addNorm);

  let created = 0, updated = 0, skipped = 0, duplicates = 0, noTaxId = 0;
  const addedInd = new Set();
  const dupList = [], updateList = [], noTaxIdList = [];
  const touchedById = new Map(); // 本次處理到的主檔（去重，供客戶池 placeholder 候選判斷）
  // 責任業務統計（COMPANY_CARD_TASKS=off 或呼叫端沒給 ctx.responsible 時為 null → 完全不碰責任業務）
  const RS = (ctx && ctx.responsible && ctx.responsible.on) ? {
    overwrite: !!ctx.responsible.overwrite, nowIso: ctx.responsible.nowIso || new Date().toISOString(),
    assigned: 0, kept: 0, unchanged: 0, notFoundCount: 0, notFoundNames: [], ineligible: [], addedByUser: {}, samples: [],
  } : null;

  rows.forEach((r, idx) => {
    const rowNum = idx + 2; // 檔案第 1 列為標頭
    const name = COL.name >= 0 ? String(r[COL.name] ?? '').trim() : '';
    const taxId = COL.taxId >= 0 ? String(r[COL.taxId] ?? '').trim() : '';
    const industry = COL.industry >= 0 ? String(r[COL.industry] ?? '').trim() : '';
    const region = (COL.region >= 0) ? String(r[COL.region] ?? '').trim() : '';
    const customerCode = (COL.customerCode >= 0) ? String(r[COL.customerCode] ?? '').trim() : '';
    const foreignRaw = (COL.foreign >= 0) ? String(r[COL.foreign] ?? '').trim().toLowerCase() : '';
    const foreignSet = /^(是|y|yes|true|1|境外|v|✓)$/.test(foreignRaw) ? true : (/^(否|n|no|false|0|國內|境內)$/.test(foreignRaw) ? false : null);   // 其他／空白＝不變更
    const serviceOwnerRaw = (COL.serviceOwner >= 0) ? String(r[COL.serviceOwner] ?? '').trim() : '';
    if (!name && !taxId) { skipped++; return; }
    const key = companyMatchKey(taxId, name);
    if (!key) { skipped++; return; }

    const before = working.companies.length;
    const m = ensureCompanyMaster(working, { taxId, company: name });
    if (!m) { skipped++; return; }
    touchedById.set(m.id, m);
    const isCreate = working.companies.length > before;

    if (isCreate) {
      const nn = normalizeCompanyLoose(name);
      const twins = nn.length >= 2 ? (byNorm.get(nn) || []).filter(c => c !== m && c.matchKey !== key) : [];
      if (twins.length) {
        duplicates++;
        const t = twins[0];
        const reason = taxId && !t.taxId ? 'import-has-taxid-existing-none'
                     : (!taxId && t.taxId ? 'import-no-taxid-existing-has' : 'different-key');
        if (dupList.length < 200) {
          dupList.push({ rowNum, name, taxId, industry, existingName: t.name || '', existingTaxId: t.taxId || '', reason });
        }
      } else {
        created++;
        // 無統編的新公司（如國外客戶）→ 列入警示（仍可匯入，只是改以公司名比對、無法用統編去重）
        if (!taxId && foreignSet !== true) {
          noTaxId++;
          if (noTaxIdList.length < 200) noTaxIdList.push({ rowNum, name });
        }
      }
      addNorm(m); // 納入索引，讓檔案內後續同名列也能偵測
    } else {
      updated++;
      const changes = [];
      if (name && (m.name || '') !== name) changes.push({ field: 'name', from: m.name || '', to: name });
      if (taxId && !m.taxId) changes.push({ field: 'taxId', from: '', to: taxId });
      if (industry && (m.industry || '') !== industry) changes.push({ field: 'industry', from: m.industry || '', to: industry });
      if (updateList.length < 200) {
        updateList.push({ rowNum, name: m.name || name, taxId: m.taxId || taxId, changes });
      }
    }

    // 套用欄位更新（與既有匯入邏輯一致）
    if (name) m.name = name;
    if (taxId && !m.taxId) { m.taxId = taxId; m.matchKey = 'tax:' + taxId; }
    if (industry) {
      m.industry = industry;
      m.industrySource = '行銷匯入';
      if (!existingInd.has(industry)) { working.industries.push(industry); existingInd.add(industry); addedInd.add(industry); }
      // 覆蓋同步到該公司名片（首頁圖/名片層級讀 contact.industry；dryRun 的 working 無 contacts → 自動跳過）
      if (working.contacts) overwriteContactsIndustryByCompany(working, m.id, industry);
    }
    if (region) m.region = region;
    if (customerCode) m.customerCode = customerCode;
    if (foreignSet !== null) m.foreign = foreignSet;
    // 服務業務欄 → 對應到該業務帳號的 BU，累加進 buImport（可多位，逗號/頓號/斜線分隔）
    if (serviceOwnerRaw && ctx && ctx.usersByName) {
      const bus = new Set(Array.isArray(m.buImport) ? m.buImport : []);
      const resolvedUsers = [];
      serviceOwnerRaw.split(/[,，、/;；]+/).map(s => s.trim()).filter(Boolean).forEach(nm => {
        const un = ctx.usersByName[nm] ? nm : (ctx.displayToUser && ctx.displayToUser[nm]);
        const u = un ? ctx.usersByName[un] : null;
        if (u) {
          normalizeBu(u.bu).forEach(b => { if (VALID_BUS.includes(b)) bus.add(b); });
          if (!resolvedUsers.includes(u.username)) resolvedUsers.push(u.username);
        } else if (RS) {
          RS.notFoundCount++;
          if (RS.notFoundNames.length < 50 && !RS.notFoundNames.includes(nm)) RS.notFoundNames.push(nm);
        }
      });
      m.buImport = VALID_BUS.filter(b => bus.has(b));
      // 同時寫入「責任業務」（既有的 BU 累加行為不變）：只收可擁有名片的帳號；公司已有責任業務時預設不覆蓋
      if (RS && resolvedUsers.length) {
        const elig = resolvedUsers.filter(un => cardTasks.eligibleOwner(ctx.usersByName[un]));
        resolvedUsers.filter(un => !elig.includes(un)).forEach(un => { if (RS.ineligible.length < 50 && !RS.ineligible.includes(un)) RS.ineligible.push(un); });
        if (elig.length) {
          const hasExisting = Array.isArray(m.responsibleSales) && m.responsibleSales.length > 0;
          if (hasExisting && !RS.overwrite) RS.kept++;
          else {
            const diff = cardTasks.applyResponsibleSales(m, elig, RS.nowIso, []);
            if (diff.changed) {
              RS.assigned++;
              diff.added.forEach(un => { (RS.addedByUser[un] = RS.addedByUser[un] || []).push(m.id); });
              if (RS.samples.length < 20) RS.samples.push({ company: m.name || name, from: diff.before, to: diff.after });
            } else RS.unchanged++;
          }
        }
      }
    }
    m.updatedAt = new Date().toISOString();
  });

  const touched = [...touchedById.values()].map(m => ({ id: m.id, name: m.name, taxId: m.taxId || '' }));
  return { created, updated, duplicates, skipped, noTaxId, industriesAdded: [...addedInd], dupList, updateList, noTaxIdList, touched, responsible: RS };
}

// 建立「客戶池待補名片」placeholder（企業主檔匯入用）：owner=_pool，待 Manager 分配給業務。
// 欄位比照商機匯入的 ensurePoolPlaceholder；companyId 由呼叫端帶入（已知主檔 id）。
function createPoolPlaceholder(data, { company, taxId, companyId }, req) {
  if (!data.contacts) data.contacts = [];
  const now = new Date().toISOString();
  const p = {
    id: uuidv4(),
    owner: POOL_USERNAME,
    ...(req?.session?.user ? creatorFields(req) : {}),
    name: '（待補名片）',
    nameEn: '',
    company: company || '',
    title: '', phone: '', mobile: '', ext: '', email: '', address: '', website: '',
    taxId: taxId || '',
    industry: '',
    note: '企業主檔匯入自動建立（待 Manager 在客戶池分配給業務）',
    bu: [],
    isPlaceholder: true,
    companyId: companyId || null,
    createdAt: now,
    importedAt: now,
  };
  data.contacts.push(p);
  try { writeContactAudit('CREATE', req, p, []); } catch {}
  return p;
}

// 業務替「已有待補名片」的公司新增真名片後，自動軟刪除同公司同 owner 的舊 placeholder。
// 回傳清掉張數。excludeId 用來排除剛建立的那張本體（避免誤刪自己）。
function cleanupOwnerPlaceholder(data, owner, companyId, req, excludeId) {
  if (!owner || !companyId || !Array.isArray(data.contacts)) return 0;
  const operator = (req && req.session && req.session.user && req.session.user.username) || 'system';
  let n = 0;
  for (const c of data.contacts) {
    if (c.deleted || !c.isPlaceholder) continue;
    if (c.owner !== owner || c.companyId !== companyId) continue;
    if (excludeId && c.id === excludeId) continue;
    c.deleted = true;
    c.deletedAt = new Date().toISOString();
    c.deletedBy = operator;
    c.deletedReason = '業務補真名片，自動清除待補名片';
    try { writeContactAudit('DELETE', req, c, []); } catch {}
    n++;
  }
  if (n) {
    try { writeLog('CLEANUP_PLACEHOLDER', operator, companyId, `補真名片後自動清除待補名片 ${n} 張`, req); } catch {}
  }
  return n;
}

// 統編感知去重：有統編用「業務+姓名+統編」；無統編退回「業務+姓名+公司名」
// （抓出「同一人同公司、但公司名打法不同」的重複）
function findDuplicateContact(data, owner, name, company, taxId) {
  const t = String(taxId || '').trim();
  const nm = String(name || '').trim();
  return (data.contacts || []).find(c => {
    if (c.deleted || c.owner !== owner) return false;
    if (String(c.name || '').trim() !== nm) return false;
    if (t) return String(c.taxId || '').trim() === t;
    return String(c.company || '').trim() === String(company || '').trim();
  });
}

// ── 公開路由（不需驗證，必須在 requireAuth 之前）─────────
// Static assets：圖片快取 1 天；HTML/JS/CSS 不快取（確保部署後立即生效）
const STATIC_CACHE      = { maxAge: '1d' };
const STATIC_NO_CACHE   = { maxAge: 0, etag: false, lastModified: false };
// 測試環境標示（APP_ENV_LABEL；未設定時整段不註冊、HTML 不改寫＝與沒有此功能時逐位元相同）。邏輯與說明見 lib/envLabel.js
const envLabel = require('./lib/envLabel');
const ENV_LABEL = envLabel.getEnvLabel(process.env);
if (ENV_LABEL) {
  app.get('/env-label.js', (req, res) => { res.setHeader('Content-Type', 'application/javascript; charset=utf-8'); res.setHeader('Cache-Control', 'no-store'); res.send(envLabel.CLIENT_JS); });
  app.get('/login.html', (req, res, next) => {
    fs.readFile(path.join(__dirname, '_client', 'login.html'), 'utf8', (err, html) => {
      if (err) return next();
      res.setHeader('Cache-Control', 'public, max-age=0'); res.setHeader('Content-Type', 'text/html; charset=UTF-8');
      res.send(envLabel.injectEnvLabel(html, ENV_LABEL));
    });
  });
}
app.use('/login.html', express.static(path.join(__dirname, '_client', 'login.html'), STATIC_NO_CACHE));
// 登入頁的外部樣式／腳本（登入前就要能載入，所以必須公開；不可放進 requireAuth 之後的 _client 靜態檔）
app.use('/login-cinematic.css', express.static(path.join(__dirname, '_client', 'login-cinematic.css'), STATIC_NO_CACHE));
app.use('/login-cinematic.js', express.static(path.join(__dirname, '_client', 'login-cinematic.js'), STATIC_NO_CACHE));
app.use('/login-boot.js', express.static(path.join(__dirname, '_client', 'login-boot.js'), STATIC_NO_CACHE));
app.use('/itts-logo.png', express.static(path.join(__dirname, '_client', 'itts-logo.png'), STATIC_CACHE));
app.use('/itts-logo.svg', express.static(path.join(__dirname, '_client', 'itts-logo.svg'), STATIC_CACHE));

// PWA：manifest、service worker、icons 必須公開（不可 auth-gated）
app.use('/manifest.webmanifest', express.static(path.join(__dirname, '_client', 'manifest.webmanifest'), STATIC_NO_CACHE));
app.get('/sw.js', (req, res) => {
  res.setHeader('Content-Type', 'application/javascript; charset=utf-8');
  res.setHeader('Cache-Control', 'no-store');
  res.setHeader('Service-Worker-Allowed', '/');
  res.sendFile(path.join(__dirname, '_client', 'sw.js'));
});
app.use('/icon.svg', express.static(path.join(__dirname, '_client', 'icon.svg'), STATIC_CACHE));
app.use('/icon-192.png', express.static(path.join(__dirname, '_client', 'icon-192.png'), STATIC_CACHE));
app.use('/icon-512.png', express.static(path.join(__dirname, '_client', 'icon-512.png'), STATIC_CACHE));
app.use('/apple-touch-icon.png', express.static(path.join(__dirname, '_client', 'apple-touch-icon.png'), STATIC_CACHE));

// PWA：VAPID 公鑰需公開，瀏覽器在訂閱前就要拿到
app.get('/api/push/vapid-public-key', (req, res) => {
  res.json({ key: pushNotify.getPublicKey(), enabled: pushNotify.isEnabled() });
});
// 公開簡報頁面（不需登入）
app.use('/product-plan.html', express.static(path.join(__dirname, '_client', 'product-plan.html'), STATIC_NO_CACHE));
app.use('/product-spec.html', express.static(path.join(__dirname, '_client', 'product-spec.html'), STATIC_NO_CACHE));
// admin.html 已移至受保護路由（需登入 + admin 角色）

// ── 強制變更密碼 middleware：使用者 mustChangePassword=true 時，僅放行少數端點 ──
const PWCHG_ALLOWED_PATHS = new Set(['/api/me', '/api/session/touch', '/api/logout', '/api/user/password', '/api/login']);
app.use((req, res, next) => {
  // 非 API 請求（靜態檔）一律放行；登入相關端點放行
  if (!req.path.startsWith('/api/')) return next();
  if (!req.session?.user?.mustChangePassword) return next();
  if (PWCHG_ALLOWED_PATHS.has(req.path)) return next();
  return res.status(403).json({
    error: '請先完成密碼更換',
    code: 'MUST_CHANGE_PASSWORD',
    reason: req.session.user.passwordChangeReason || 'must_change'
  });
});

// ── 集團PM（tecopm）唯讀 + 路徑白名單 middleware ────────────
// tecopm 角色：1) 只能 GET（不可 POST/PUT/DELETE）2) 只能存取以下 API 端點
const TECOPM_ALLOWED_PATHS = new Set([
  '/api/me', '/api/me/permissions', '/api/session/touch', '/api/logout',
  '/api/opportunities',     // 商機 + 預測表共用
  '/api/contacts',          // 客戶/聯絡人
  '/api/visits',            // 拜訪記錄
  '/api/groups',            // 載入 group → 取 memberCompanies
  '/api/usermap',           // 預測表業務員名稱對應
  '/api/product-catalog',   // 商機商品下拉目錄（跨 ERP/ITS/CRM/MDM/資安 五類產品；GET 唯讀）
  '/api/announcements/active', // 公告彈窗（GET）
]);
// 帳號安全端點：即使唯讀角色（集團PM）也必須能改自己密碼 / 登出
// （否則被 admin 強制改密碼時，PUT /api/user/password 會被下方「非 GET 一律擋」攔死，永遠卡在改密碼畫面）
const TECOPM_WRITE_EXEMPT_PATHS = new Set(['/api/user/password', '/api/logout']);
// 集團業務（groupsales）：可讀可寫，但只在下列端點內；用前綴比對以涵蓋 /:id 子路徑
// （PUT /api/opportunities/xxx 這種路徑不會出現在精確比對的 Set 裡）。
// 刻意不放行 contracts / receivables / targets / poll-bundle 等：
// 那些路由內部會用 getViewableOwners 取到 viewOwnerScope 那位業務的資料，超出本角色職掌。
const GROUPSALES_ALLOWED_PREFIXES = [
  '/api/me', '/api/session/touch', '/api/logout', '/api/user/password',
  '/api/opportunities', '/api/contacts', '/api/visits',
  '/api/groups', '/api/usermap', '/api/company-lookup',
  '/api/product-catalog',   // 商機商品下拉目錄（跨 ERP/ITS/CRM/MDM/資安 五類產品；GET 唯讀）
  '/api/announcements',     // 公告彈窗：GET active、POST :id/ack（只寫自己的已讀）
  '/api/company-requests',  // 統編查無→申請建檔：GET 自己的申請、POST :id/cancel（核可／退回由 handler 限行銷／管理員）
  '/api/my-tasks',          // 我的待辦（待補名片）：GET、POST dismiss——只讀寫呼叫者自己的待辦，集團業務是可擁有名片的角色
];
// 成交納管（MA_TRACKING=1 才放行）：集團業務是可擁有商機的角色，成交後要能處理自己的簽約確認任務卡、看到期管理（範圍仍由 handler 的可視範圍收斂）。關閉時不放行＝與以前相同（403）。
const MA_GROUPSALES_PREFIXES = ['/api/ma-items', '/api/deal-tasks'];
app.use((req, res, next) => {
  const role = req.session?.user?.role;
  if (!GROUP_SCOPED_ROLES.includes(role)) return next();
  const rp = req.path.toLowerCase();   // 路由不分大小寫，白名單比對也必須不分大小寫（雙保險；最上方已擋非小寫 /api/ 前綴）
  if (!rp.startsWith('/api/')) return next();
  if (TECOPM_WRITE_EXEMPT_PATHS.has(rp)) return next(); // 改密碼/登出放行（含強制改密碼流程）
  if (req.method === 'POST' && /^\/api\/announcements\/[^/]+\/ack$/.test(rp)) return next(); // 公告已讀回條：集團PM 雖唯讀，仍須能按「我知道了」

  if (role === 'tecopm') {
    if (req.method !== 'GET') return res.status(403).json({ error: '集團PM 為唯讀角色' });
    if (!TECOPM_ALLOWED_PATHS.has(rp)) return res.status(403).json({ error: '無權存取此資源' });
    return next();
  }

  // groupsales：讀寫皆可，但限於白名單端點
  const ok = GROUPSALES_ALLOWED_PREFIXES.some(p => rp === p || rp.startsWith(p + '/')) || (MA.enabled() && MA_GROUPSALES_PREFIXES.some(p => rp === p || rp.startsWith(p + '/')));
  if (!ok) return res.status(403).json({ error: '無權存取此資源' });
  next();
});

// ── 後端功能權限驗證（FEATURE_GUARD_MODE=off|log|enforce，預設 log＝只記錄不阻擋；見 lib/featureGuard.js）──
// 放在「帳號即時比對」「唯讀」「集團角色路徑白名單」之後、所有業務路由之前；角色以 DB 現值（上方已覆寫 session）為準，
// 功能清單用 getUserFeatures（與前端導覽同一份矩陣），所以矩陣一改立即生效。
const featureGuardLib = require('./lib/featureGuard');
const featureGuard = featureGuardLib.create({
  getFeatures: (role) => getUserFeatures(role),
  audit: (req, action, operator, target, detail) => { flushAuditBeforeEnd(req); writeLog(action, operator, target, detail, req); },
});
app.use('/api/', featureGuard.middleware);

app.post('/api/login', loginLimiter, async (req, res) => {
  try {
    const { username, password } = req.body;
    if (!username || !password) return res.status(400).json({ success: false, message: '請輸入帳號與密碼' });
    const authData = loadAuth();
    const user = authData.users.find(u => u.username === username);
    const GENERIC_FAIL = { success: false, message: '帳號或密碼錯誤' };   // 不存在／停用／密碼錯：同一句、同一狀態碼
    // 帳號鎖定（LOGIN_LOCKOUT=1 才生效）：鎖定期間連「正確密碼」也拒絕，且回應與密碼錯完全相同（同訊息、同狀態碼、同成本的 bcrypt 比對）；不存在的帳號名稱也會鎖，行為一致
    if (loginGuard.checkLocked(username, req.ip).locked) {
      await dummyBcryptCompare(password);
      auditLoginFail(req, username, 'LOCKED');
      return res.status(401).json(GENERIC_FAIL);
    }
    if (!user) {
      await dummyBcryptCompare(password);   // 等成本比對，避免用回應時間探測帳號是否存在
      loginFailed(req, username, 'UNKNOWN_USER');
      return res.status(401).json(GENERIC_FAIL);
    }

    // 一律 bcrypt 比對（明文遷移已於 2026-05 完成，移除 fallback 以消除 timing attack 風險）
    let isValid = false;
    const hashOk = !!(user.password && user.password.startsWith('$2b$'));
    if (hashOk) {
      isValid = await bcrypt.compare(password, user.password);
    } else {
      await dummyBcryptCompare(password);
    }
    // 若密碼非 bcrypt 格式，視為帳號異常，要求管理員重設

    // D-05：bcrypt 比對要數百毫秒，這段期間同時進來的請求都已通過最前面的 checkLocked。比對完成後（成功分支之前）再檢查一次：
    // 期間若已被鎖定（別的並發請求把失敗次數推過門檻），就算這個請求猜中密碼也一律當失敗，回應與鎖定時完全相同
    if (loginGuard.checkLocked(username, req.ip).locked) {
      auditLoginFail(req, username, 'LOCKED');
      return res.status(401).json(GENERIC_FAIL);
    }

    // 停用帳號：即使密碼正確也不得登入；稽核區分「停用帳號仍在嘗試登入（密碼對）」與一般失敗，回應與密碼錯完全相同
    if (user.active === false) {
      loginFailed(req, username, isValid ? 'INACTIVE_CORRECT_PASSWORD' : 'INACTIVE');
      return res.status(401).json(GENERIC_FAIL);
    }
    if (!isValid) {
      loginFailed(req, username, hashOk ? 'BAD_PASSWORD' : 'NO_VALID_HASH');
      return res.status(401).json(GENERIC_FAIL);
    }
    try { loginGuard.recordSuccess(username, req.ip); } catch (e) { console.error('[loginGuard success]', e && e.message); }   // 成功登入清掉失敗計數（沒有紀錄就不寫入）
    // 最後登入時間（季度帳號覆核用）：寫在帳號紀錄上，同一人 6 小時內最多寫一次，所以一般登入幾乎不增加寫入；失敗不影響登入
    try {
      if (accessReview.shouldStampLogin(user, Date.now())) {
        const iso = new Date().toISOString();
        user.lastLoginAt = iso;
        if (!authData.lastLoginTrackingSince) authData.lastLoginTrackingSince = iso;
        saveAuth(authData);
      }
    } catch (e) { console.error('[lastLoginAt]', e && e.message); }
    const userBus = Array.isArray(user.bu) ? user.bu : (user.bu ? [user.bu] : []);
    const pwReason = getPasswordChangeRequired(user);
    const role = user.role || 'user';

    // 集團PM 額外查詢 group 名稱（顯示在頂部 badge 用）
    let tecopmExtra = {};
    if (GROUP_SCOPED_ROLES.includes(role)) {
      const data = db.load();
      const grp = (data.groups || []).find(g => g.id === user.viewGroupId);
      tecopmExtra = {
        viewOwnerScope: user.viewOwnerScope || null,
        viewGroupId:    user.viewGroupId    || null,
        viewGroupName:  grp?.name || ''
      };
    }

    // 重新登入＝新的 8 小時上限起點（即使同一個帳號在登入狀態下又登入一次，也不能繼承舊的登入時間，
    // 否則會在舊上限到時被突然登出；jwtSession 對「同一人改個人資料重簽」才沿用）
    if (typeof req.session.lgn !== 'undefined') req.session.lgn = 0;
    req.session.user = {
      username: user.username,
      displayName: user.displayName,
      role,
      bu: userBus,
      mustChangePassword: !!pwReason,
      passwordChangeReason: pwReason,
      loginAt: Date.now(),   // 公告「每次登入」判斷用：每次真正登入都換新值，F5/還原 session 不變
      pwa: user.passwordChangedAt || '',   // 資安審查 M6：登入當下的密碼版本；之後密碼被改（自己改或管理員重設）→ 這張舊登入憑證失效
      ...tecopmExtra
    };
    writeLog('LOGIN', username, username, `登入成功${pwReason ? `（需更換密碼:${pwReason}）` : ''}`, req);
    res.json({
      success: true,
      displayName: user.displayName,
      role,
      bu: userBus,
      mustChangePassword: !!pwReason,
      passwordChangeReason: pwReason,
      ...tecopmExtra
    });
  } catch (e) {
    console.error('[LOGIN ERROR]', e);
    res.status(500).json({ success: false, message: '登入服務暫時無法使用，請稍後再試' });
  }
});

// 前端 idle-timeout.js 在使用者有操作時定期呼叫：本身沒有業務邏輯，目的是讓 jwtSession 滑動延長閒置視窗
// （背景輪詢 /api/poll-bundle 刻意不算活動）。沒登入 → requireAuth 回 401＋X-Session-Expired。
app.get('/api/session/touch', requireAuth, (req, res) => {
  res.set('Cache-Control', 'no-store');
  res.json({ ok: true, idleMs: jwtSession.IDLE_MS });
});

app.post('/api/logout', (req, res) => {
  const outUser = req.session && req.session.user && req.session.user.username;
  if (outUser) writeLog('LOGOUT', outUser, outUser, '登出', req);
  req.session.destroy(() => {
    res.clearCookie('connect.sid');
    res.json({ success: true });
  });
});

// ── 簽核信件：公開跳板頁、登入頁用的 deep-link.js、Cron／後台寄信路由 ─────────
// 必須在 requireAuth 與下方 _client 靜態檔之前（信內連結 /q/<單據id> 沒有登入也要打得開）。
// /q/<id> 不查資料庫、不洩漏單據是否存在；自帶比 helmet 更嚴的標頭（res.set 會取代同名標頭）。
// 用 req.path 而不是 /q/:id 的路徑參數：Express 會對參數做 decodeURIComponent，壞掉的百分比編碼（例如 %E0%A4%A）會在進路由前就被丟成 400，
// 內容就和其他無效 id 的 404 頁不同。單據 id 只可能是 [A-Za-z0-9_-]，所以直接拿「未解碼」的路徑片段，含 / 或 % 的一律是無效 id → 同一頁 404。
// /deep-link.js 必須有自己的公開路由：其他 _client/*.js 都在 requireAuth 之後，login.html 載入它時會被導向登入頁（靜默失效）。
// registerMailRoutes 裡的 /api/* 路由要在上面的「強制改密碼」「集團角色路徑白名單」middleware 之後註冊（所以放在這裡，不是更前面）。
app.get(/^\/q\/.*$/i, (req, res) => {
  const r = renderJumpPage({ quoteId: req.path.slice(3), cost: req.query.cost });
  res.status(r.status).set(r.headers).send(r.body);
});
app.use('/deep-link.js', express.static(path.join(__dirname, '_client', 'deep-link.js'), STATIC_NO_CACHE));
registerMailRoutes(app, { requireAdmin, quoteMail, loadAuth, saveAuth, writeLog, db, backend: _USE_DB_FOR_META ? 'postgres' : 'json',
  // MA_TRACKING=1：每日一次的 mail-outbox cron 處理完信件後順便掃描到期提醒（不新增 vercel.json cron——Hobby 方案 cron 數量有限）；關閉時回 null＝不多任何輸出
  maSweep: () => MRR.sweepReminders({ mode: 'cron' }) });
// 稽核防竄改（hash chain／錨點／每日排程／簽核歷程鏈檢查）；預設關閉（AUDIT_CHAIN 沒設成 1 時只回報「未啟用」）。放在強制改密碼與角色白名單 middleware 之後。
require('./lib/auditChainRoutes').register(app, { requireAdmin, writeLog, db });

// ── 受保護路由（需驗證）─────────────────────────────────
// 伺服器啟動時間戳，用於前端資源版本控制（每次重啟強制瀏覽器重抓）
const BUILD_VERSION = Date.now().toString();

function serveHtmlWithVersion(htmlPath, res) {
  fs.readFile(htmlPath, 'utf8', (err, html) => {
    if (err) { res.status(500).send('Internal Server Error'); return; }
    const versioned = html
      .replace(/href="style\.css"/g,    `href="style.css?v=${BUILD_VERSION}"`)
      .replace(/src="app\.js"/g,        `src="app.js?v=${BUILD_VERSION}"`)
      .replace(/src="idle-timeout\.js"/g, `src="idle-timeout.js?v=${BUILD_VERSION}"`)
      .replace(/src="tw-workdays\.js"/g, `src="tw-workdays.js?v=${BUILD_VERSION}"`)
      .replace(/src="quote-terms\.js"/g, `src="quote-terms.js?v=${BUILD_VERSION}"`)
      .replace(/src="taxid-guard\.js"/g, `src="taxid-guard.js?v=${BUILD_VERSION}"`)
      .replace(/src="quote-pricebook\.js"/g, `src="quote-pricebook.js?v=${BUILD_VERSION}"`)
      .replace(/src="quote-costlines\.js"/g, `src="quote-costlines.js?v=${BUILD_VERSION}"`)
      .replace(/src="quote\.js"/g,      `src="quote.js?v=${BUILD_VERSION}"`)
      .replace(/src="quote-steps\.js"/g, `src="quote-steps.js?v=${BUILD_VERSION}"`)
      .replace(/src="quote-preview\.js"/g, `src="quote-preview.js?v=${BUILD_VERSION}"`)
      .replace(/src="quote-pdf\.js"/g,     `src="quote-pdf.js?v=${BUILD_VERSION}"`)
      .replace(/src="config-review\.js"/g, `src="config-review.js?v=${BUILD_VERSION}"`)
      .replace(/src="quote-flow-cards\.js"/g, `src="quote-flow-cards.js?v=${BUILD_VERSION}"`)
      .replace(/src="quote-approval\.js"/g, `src="quote-approval.js?v=${BUILD_VERSION}"`)
      .replace(/src="quote-coststeps\.js"/g, `src="quote-coststeps.js?v=${BUILD_VERSION}"`)
      .replace(/src="admin-users-view\.js"/g, `src="admin-users-view.js?v=${BUILD_VERSION}"`)
      .replace(/src="admin\.js"/g,      `src="admin.js?v=${BUILD_VERSION}"`);
    res.setHeader('Cache-Control', 'no-store');
    res.setHeader('Content-Type', 'text/html; charset=utf-8');
    res.send(ENV_LABEL ? envLabel.injectEnvLabel(versioned, ENV_LABEL) : versioned);
  });
}

// 根路徑與 /index.html：動態注入版本號到 JS/CSS 連結
app.get(['/', '/index.html'], requireAuth, (req, res) => {
  serveHtmlWithVersion(path.join(__dirname, '_client', 'index.html'), res);
});

// 操作手冊（登入後可存取）
app.get('/help', requireAuth, (req, res) => {
  res.sendFile(path.join(__dirname, '_client', 'help.html'));
});
app.get('/help.html', requireAuth, (req, res) => {
  res.sendFile(path.join(__dirname, '_client', 'help.html'));
});
app.use('/help-img', requireAuth, express.static(path.join(__dirname, '_client', 'help-img'), STATIC_NO_CACHE));

// admin.html：需登入且需 admin 角色，且帳號必須為啟用狀態
app.get('/admin.html', requireAuth, ...(process.env.DB_BACKEND === 'postgres' ? [dbReadyMiddleware] : []), (req, res) => {
  const auth = loadAuth();
  const user = auth.users.find(u => u.username === req.session.user.username);
  if (!user || user.role !== 'admin' || user.active === false) return res.redirect('/');
  serveHtmlWithVersion(path.join(__dirname, '_client', 'admin.html'), res);
});
// ── 上傳檔案路由：改由 storage 模組代理（支援本地/Supabase）──
// SEC-02：名片照片屬於個資。原本只要登入就能下載任何 key（檔名雖是 UUID，但知道網址就拿得到別人的名片照）。
// 現在下載前先找出「引用這個 key 的聯絡人」，並用和 GET /api/contacts 完全相同的可視範圍判斷（visibleContactsOf）：
//   · 找不到任何聯絡人引用這個 key（含上傳了但還沒存成名片、已被永久刪除的）→ 一律 404
//   · 引用它的聯絡人都不在目前使用者的可視範圍 → 404（刻意不用 403，避免洩漏「這個檔案存在」）
//   · 管理員（role=admin）維持可看全部「有被引用」的名片圖（含已軟刪除、客戶池的聯絡人）
// 目前經 /uploads 提供的只有「既有的名片舊圖」（值存在 contacts[].cardImage；上傳入口 POST /api/upload 已停用，名片圖不再儲存），
// 沒有任何「全員共用」的檔案（公告附件、公司 logo 等都不走 /uploads）。日後若新增別種經 /uploads 提供的檔案，
// 必須在 canViewUpload 明確加上它的授權規則——沒有被任何規則認領的 key 一律 404（預設拒絕）。
// 未登入回 401（不是導向登入頁：這是圖片資源，不是頁面）。postgres 模式要先 db.ready()（/uploads 不在 /api/ 底下，
// 不會經過上面的 dbReadyMiddleware；canViewUpload 要讀資料）。
const UPLOAD_KEY_RE = /^[0-9a-fA-F-]{36}\.[A-Za-z0-9]{1,10}$/;
function uploadsRequireLogin(req, res, next) {
  if (req.session && req.session.user) return next();
  res.status(401).end();
}
function canViewUpload(req, key) {
  if (typeof key !== 'string' || !UPLOAD_KEY_RE.test(key)) return false;   // 非本系統產生的檔名格式 → 沒有任何紀錄會引用它
  const data = db.load();
  const refs = (data.contacts || []).filter(c => c && typeof c.cardImage === 'string' && path.posix.basename(c.cardImage) === key);
  if (!refs.length) return false;
  if (req.session.user.role === 'admin') return true;
  return visibleContactsOf(req, data, loadAuth(), refs).length > 0;
}
app.get('/uploads/:key', uploadsRequireLogin, ...(process.env.DB_BACKEND === 'postgres' ? [dbReadyMiddleware] : []), (req, res, next) => {
  if (!canViewUpload(req, req.params.key)) return res.status(404).end();
  Promise.resolve(storage.serveFile(req, res, req.params.key)).catch(next);
});
// （上面這段刻意放在下一行 app.use(requireAuth, express.static…) 之前：那一行對所有路徑都先要求登入、未登入會 302 導向登入頁；
//   /uploads 是圖片資源，未登入要回 401，所以要先被上面的路由處理。）
app.use(requireAuth, express.static(path.join(__dirname, '_client'), STATIC_NO_CACHE));
app.get('/api/me', requireAuth, (req, res) => {
  // 補上 bu 資訊（session 內可能沒有，從 auth.json 即時讀取最新）
  const auth = loadAuth();
  const me = auth.users.find(u => u.username === req.session.user.username);
  const { pwa: _pwa, ...pub } = req.session.user;   // pwa（密碼版本）只給伺服器比對用，不回前端
  res.json({ ...pub, bu: normalizeBu(me?.bu), ...(oppRequireContactOn() ? {} : { oppRequireContact: false }) });   // 只有「關閉」時多帶一個旗標，開著時輸出與舊版相同
});

// ── Web Push 推播訂閱 ────────────────────────────────────
// 訂閱：把瀏覽器產生的 PushSubscription 物件存到該 user 帳號
app.post('/api/push/subscribe', requireAuth, async (req, res) => {
  const sub = req.body;
  if (!sub || !sub.endpoint || !sub.keys || !sub.keys.p256dh || !sub.keys.auth) {
    return res.status(400).json({ success: false, message: '訂閱資料格式不正確' });
  }
  // SEC-08b：endpoint 是使用者提交的網址、伺服器之後會對它送請求 → 只收 https／443／解析後全是公開位址的端點（不寫死推播服務白名單）
  { const chk = await pushNotify.validateEndpoint(sub.endpoint); if (!chk.ok) return res.status(400).json({ success: false, message: '推播端點不符合安全規定：' + chk.message }); }
  const auth = loadAuth();
  const user = auth.users.find(u => u.username === req.session.user.username);
  if (!user) return res.status(404).json({ success: false, message: '帳號不存在' });

  if (!Array.isArray(user.pushSubscriptions)) user.pushSubscriptions = [];
  // 同 endpoint 視為同一裝置 → 覆蓋（避免重複堆積）
  user.pushSubscriptions = user.pushSubscriptions.filter(s => s.endpoint !== sub.endpoint);
  user.pushSubscriptions.push({
    endpoint: sub.endpoint,
    keys: { p256dh: sub.keys.p256dh, auth: sub.keys.auth },
    ua: req.get('user-agent') || '',
    addedAt: new Date().toISOString()
  });
  saveAuth(auth);
  writeLog('PUSH_SUBSCRIBE', user.username, user.username, `新增 ${user.pushSubscriptions.length} 個裝置訂閱`, req);
  res.json({ success: true, count: user.pushSubscriptions.length });
});

// 取消訂閱：依 endpoint 移除
app.post('/api/push/unsubscribe', requireAuth, (req, res) => {
  const { endpoint } = req.body || {};
  if (!endpoint) return res.status(400).json({ success: false, message: '需要 endpoint' });
  const auth = loadAuth();
  const user = auth.users.find(u => u.username === req.session.user.username);
  if (!user || !Array.isArray(user.pushSubscriptions)) return res.json({ success: true, removed: 0 });

  const before = user.pushSubscriptions.length;
  user.pushSubscriptions = user.pushSubscriptions.filter(s => s.endpoint !== endpoint);
  saveAuth(auth);
  writeLog('PUSH_UNSUBSCRIBE', user.username, user.username, `移除 ${before - user.pushSubscriptions.length} 個訂閱`, req);
  res.json({ success: true, removed: before - user.pushSubscriptions.length });
});

// 自我測試：對自己送一則 hello world 推播（可放 admin only，但給每個 user 自己測訂閱有效性比較直覺）
app.post('/api/push/test', requireAuth, async (req, res) => {
  const username = req.session.user.username;
  const result = await pushNotify.sendToUser(loadAuth, saveAuth, username, {
    title: '🔔 ITTS CRM 測試推播',
    body: '如果您看到這則通知，代表訂閱已生效！',
    tag: 'test',
    data: { type: 'test', url: '/' }
  });
  res.json({ success: result.sent > 0, ...result });
});

// ── Admin: 模擬實際業務情境推播（QA 用）─────────────────
// POST /api/admin/push/simulate
//   body: { type?: 'all'|'contract_30'|'contract_7'|'birthday'|'receivable'|'test', target?: <username> }
// 預設：對自己發送 4 種推播（讓您一次驗證所有情境的內容、icon、點擊跳轉）
app.post('/api/admin/push/simulate', requireAdmin, (req, res) => {
  const { type = 'all', target } = req.body || {};
  const targetUser = target || req.session.user.username;

  const scenarios = {
    test: {
      type: 'test', refId: null,
      title: '🔔 ITTS CRM 測試推播',
      body: 'admin 觸發的測試推播 — 如果看到代表訂閱+SW 都正常'
    },
    contract_30: {
      type: 'contract_expiring_30', refId: 'demo-contract-30',
      title: '📅 合約 30 天內到期預警',
      body: '示範公司 合約（DEMO-2026-A）將於 28 天後（2026-06-06）到期，請預作續約安排'
    },
    contract_7: {
      type: 'contract_expiring_7', refId: 'demo-contract-7',
      title: '⚠️ 合約即將到期',
      body: '示範公司 合約（DEMO-2026-B）將於 5 天後（2026-05-14）到期，請確認是否續約'
    },
    birthday: {
      type: 'birthday', refId: 'demo-contact',
      title: '🎂 客戶生日提醒',
      body: '今天是您的客戶 王大明 經理（示範公司）的生日，記得送上祝福'
    },
    receivable: {
      type: 'receivable_overdue', refId: 'demo-receivable',
      title: '🔴 帳款逾期未收',
      body: '示範公司 發票 INV-2026-DEMO 已逾期 5 天（到期：2026-05-04），請催收'
    }
  };

  const types = type === 'all' ? ['test', 'contract_30', 'contract_7', 'birthday', 'receivable'] : [type];
  const sent = [];
  for (const t of types) {
    const sc = scenarios[t];
    if (!sc) continue;
    // 間隔 800ms 送出，避免推播被 OS 合併（同一秒進來會疊在同一條 banner）
    setTimeout(() => pushNotification(targetUser, sc.type, sc.title, sc.body, sc.refId), sent.length * 800);
    sent.push(t);
  }
  if (sent.length === 0) return res.status(400).json({ error: 'unknown type', valid: Object.keys(scenarios).concat('all') });
  res.json({ success: true, target: targetUser, sent, message: `已排程送出 ${sent.length} 則推播給 ${targetUser}（每則間隔 0.8 秒）` });
});

// ── 密碼到期 / 強制更換策略 ────────────────────────────────
const PASSWORD_MAX_AGE_DAYS = 90;

// 回傳 'must_change' / 'never_changed' / 'expired' / null
function getPasswordChangeRequired(user) {
  if (user.mustChangePassword === true) return 'must_change';
  if (!user.passwordChangedAt) return 'never_changed';
  const ageMs = Date.now() - new Date(user.passwordChangedAt).getTime();
  if (ageMs > PASSWORD_MAX_AGE_DAYS * 86400000) return 'expired';
  return null;
}

// ── 密碼強度檢查（12+ 字元 + 至少 3 種字元類型）────────────
// 字元類型：小寫、大寫、數字、特殊符號
function validatePasswordStrength(pw) {
  if (typeof pw !== 'string' || pw.length < 12) {
    return '密碼至少需要 12 個字元';
  }
  let categories = 0;
  if (/[a-z]/.test(pw)) categories++;
  if (/[A-Z]/.test(pw)) categories++;
  if (/[0-9]/.test(pw)) categories++;
  if (/[^a-zA-Z0-9]/.test(pw)) categories++;
  if (categories < 3) {
    return '密碼必須至少包含 3 種類型：大寫、小寫、數字、特殊符號';
  }
  // 排除常見弱密碼（簡易檢查）
  const lower = pw.toLowerCase();
  const weak = ['password', 'admin123', 'qwerty', 'letmein', '12345678'];
  if (weak.some(w => lower.includes(w))) {
    return '密碼包含常見弱字串，請避免';
  }
  return null; // 通過
}

// ── 自助更改密碼（登入者本人）────────────────────────────
app.put('/api/user/password', requireAuth, async (req, res) => {
  try {
    const { currentPassword, newPassword } = req.body;
    if (!currentPassword || !newPassword)
      return res.status(400).json({ error: '請填寫舊密碼與新密碼' });
    const pwErr = validatePasswordStrength(newPassword);
    if (pwErr) return res.status(400).json({ error: pwErr });

    const auth = loadAuth();
    const user = auth.users.find(u => u.username === req.session.user.username);
    if (!user) return res.status(404).json({ error: '找不到帳號' });

    const valid = await bcrypt.compare(currentPassword, user.password);
    if (!valid) return res.status(401).json({ error: '舊密碼不正確' });

    // 拒絕新密碼等於目前密碼
    const sameAsOld = await bcrypt.compare(newPassword, user.password);
    if (sameAsOld) return res.status(400).json({ error: '新密碼不得與目前密碼相同' });

    user.password = await bcrypt.hash(newPassword, 12);
    user.passwordChangedAt = new Date().toISOString();
    user.mustChangePassword = false;
    saveAuth(auth);
    // 同步 session（解除強制變更狀態）
    // 注意：必須整個物件重新賦值才會觸發 jwtSession Proxy 的 set trap → 重簽 JWT cookie
    // 若直接 req.session.user.mustChangePassword = false 只會改記憶體物件，
    // 不會更新 cookie，導致下次請求讀到舊 JWT 仍是 mustChangePassword=true
    if (req.session.user) {
      req.session.user = {
        ...req.session.user,
        mustChangePassword: false,
        passwordChangeReason: null,
        pwa: user.passwordChangedAt   // 自己改密碼：本機換發新版本；其他裝置／被竊的舊 cookie 因版本不符失效
      };
    }
    writeLog('CHANGE_PASSWORD', req.session.user.username, req.session.user.username, '自行更改密碼', req);
    res.json({ success: true });
  } catch (e) {
    console.error('[CHANGE_PASSWORD ERROR]', e);
    res.status(500).json({ error: '更改密碼失敗，請稍後再試' });
  }
});

// ════════════════════════════════════════════════════════
// ── AI 功能（Google Gemini）──────────────────────────────
// ════════════════════════════════════════════════════════

// 共用：未設定 API Key 時的回應
function requireAi(req, res, next) {
  if (!gemini.isConfigured()) return res.status(503).json({ error: 'AI_NOT_CONFIGURED' });
  next();
}

// ── Feature 1：名片 AI 辨識 ─────────────────────────────
// SEC-09：業務版與管理員版共用同一套圖片檢查（lib/ocrImage.js）：multer 的 fileFilter（MIME＋副檔名白名單）→ 大小上限 →
// 檔頭 magic bytes（ocrImageGate）。**這些全部在 aiCreditsGuard（扣 AI 額度）與 Gemini 呼叫之前**——不合格直接 400、不扣額度；
// requireAi 也放在扣額度之前（沒設 Gemini 金鑰就不該扣點）。multer 的錯誤一律轉成 400 JSON（不再掉到預設錯誤處理）。
// 送進 Gemini 的 MIME 用檔頭偵測的類型（req.file.detectedMime），不用用戶端宣稱的。
const OCR_IMG = require('./lib/ocrImage');
function ocrUploadMw(maxBytes) {
  const up = multer({ storage: multer.memoryStorage(), limits: { fileSize: maxBytes, files: 1 }, fileFilter: OCR_IMG.fileFilter });
  return (req, res, next) => up.single('card')(req, res, (err) => {
    if (!err) return next();
    if (err.code === 'OCR_BAD_TYPE') return res.status(400).json({ error: OCR_IMG.BAD_IMAGE_MSG, code: 'INVALID_IMAGE' });
    if (err.code === 'LIMIT_FILE_SIZE') return res.status(400).json({ error: `圖片太大，請壓縮到 ${Math.round(maxBytes / 1024 / 1024)}MB 以內再上傳`, code: 'IMAGE_TOO_LARGE' });
    return res.status(400).json({ error: '圖片上傳失敗，請重新選擇', code: 'UPLOAD_FAILED' });
  });
}
function ocrImageGate(req, res, next) {
  if (!req.file) return res.status(400).json({ error: '未收到圖片' });
  const detected = OCR_IMG.sniffImageType(req.file.buffer);
  if (!detected) return res.status(400).json({ error: OCR_IMG.BAD_IMAGE_MSG, code: 'INVALID_IMAGE' });
  req.file.detectedMime = detected;
  next();
}
const uploadOcrAdmin = ocrUploadMw(10 * 1024 * 1024);   // 管理員版上限維持 10MB
const uploadOcrUser  = ocrUploadMw(8 * 1024 * 1024);    // 業務版上限維持 8MB

app.post('/api/admin/ai-ocr-card', requireAdmin, uploadOcrAdmin, ocrImageGate, requireAi, aiCreditsGuard('admin-ocr-card'),
  async (req, res) => {
    try {
      if (!req.file) return res.status(400).json({ error: '未收到圖片' });
      const base64 = req.file.buffer.toString('base64');
      const mimeType = req.file.detectedMime;

      const model = gemini.getModel();
      const result = await model.generateContent([
        {
          inlineData: { mimeType, data: base64 }
        },
        `你是名片 OCR 助手。請從這張名片圖片中擷取所有聯絡資訊。
回傳一個 JSON 陣列，每位聯絡人一個物件，使用以下欄位名稱（沒有的填空字串 ""）：
name（中文姓名）, nameEn（英文姓名）, company（公司名稱）, title（職稱）,
phone（市話，含區碼）, mobile（手機）, ext（分機號碼）, email（Email）,
address（地址）, website（網址，需含 http/https）, taxId（統一編號 8 碼）, industry（產業）

只回傳 JSON 陣列，不要任何說明或 markdown。`
      ]);

      apiMonitor.recordGemini('admin-ocr-card', result.response.usageMetadata);
      const text = result.response.text();
      let contacts;
      try {
        contacts = gemini.parseJson(text);
        if (!Array.isArray(contacts)) contacts = [contacts];
      } catch {
        return res.status(500).json({ error: 'AI 回應格式錯誤，請重試', raw: text.slice(0, 200) });
      }

      res.json({ contacts });
    } catch (e) {
      console.error('[ai-ocr-card admin]', e.message);
      apiMonitor.recordGemini('admin-ocr-card', null);
      const is429 = e.status === 429 || String(e.message).includes('429') || String(e.message).includes('quota') || String(e.message).includes('RESOURCE_EXHAUSTED');
      res.status(is429 ? 429 : 500).json({ error: is429 ? 'AI 服務暫時忙碌，請稍後再試' : 'AI 辨識失敗：' + e.message });
    }
  }
);

// ── 業務名片拍照辨識（業務可用，單張填入）────────────────
app.post('/api/ai/ocr-card', requireAuth, aiLimiter, uploadOcrUser, ocrImageGate, requireAi, aiCreditsGuard('ocr-card'),
  async (req, res) => {
    try {
      if (!req.file) return res.status(400).json({ error: '未收到圖片' });
      const base64 = req.file.buffer.toString('base64');
      const mimeType = req.file.detectedMime;

      const model = gemini.getModel();
      const result = await model.generateContent([
        { inlineData: { mimeType, data: base64 } },
        `你是名片 OCR 助手。請從這張名片圖片中擷取聯絡資訊。
回傳一個 JSON 物件（單一聯絡人），使用以下欄位名稱（沒有的填空字串 ""）：
name（中文姓名）, nameEn（英文姓名）, company（公司名稱）, title（職稱）,
phone（市話，含區碼）, mobile（手機）, ext（分機號碼）, email（Email）,
address（地址）, website（網址，需含 http/https）, taxId（統一編號 8 碼）, industry（產業）

只回傳 JSON 物件，不要任何說明或 markdown。`
      ]);

      apiMonitor.recordGemini('ocr-card', result.response.usageMetadata);
      const text = result.response.text();
      let contact;
      try {
        const parsed = gemini.parseJson(text);
        contact = Array.isArray(parsed) ? parsed[0] : parsed;
      } catch {
        return res.status(500).json({ error: 'AI 回應格式錯誤，請重試' });
      }

      res.json({ contact });
    } catch (e) {
      console.error('[ai/ocr-card]', e.message);
      apiMonitor.recordGemini('ocr-card', null);
      const is429 = e.status === 429 || String(e.message).includes('429') || String(e.message).includes('quota') || String(e.message).includes('RESOURCE_EXHAUSTED');
      res.status(is429 ? 429 : 500).json({ error: is429 ? 'AI 服務暫時忙碌，請稍後再試' : 'AI 辨識失敗：' + e.message });
    }
  }
);

// ── Feature 2：拜訪記錄 AI 建議 ──────────────────────────
app.post('/api/ai/visit-suggest', requireAuth, aiLimiter, aiCreditsGuard('visit-suggest'), requireAi, async (req, res) => {
  try {
    const { topic, content, visitType, contactName, company } = req.body;
    if (!content || content.trim().length < 10)
      return res.status(400).json({ error: '請先填寫會談內容（至少 10 字）' });

    const model = gemini.getModel();
    const result = await model.generateContent(
      `你是一位 B2B 業務顧問。以下是一筆拜訪記錄：
客戶：${company || '（未填）'} / ${contactName || '（未填）'}
拜訪方式：${visitType || ''}
主題：${topic || '（未填）'}
內容：${content}

請根據內容：
1. 建議一個具體的「下一步行動」（30 字以內，繁體中文）
2. 列出 2–3 個關鍵重點（每點 20 字以內，繁體中文）

只回傳 JSON，不要其他說明：
{"nextAction":"...","keyTakeaways":["...","..."]}`
    );

    apiMonitor.recordGemini('visit-suggest', result.response.usageMetadata);
    const text = result.response.text();
    try {
      const data = gemini.parseJson(text);
      res.json(data);
    } catch {
      res.status(500).json({ error: 'AI 回應格式錯誤，請重試' });
    }
  } catch (e) {
    apiMonitor.recordGemini('visit-suggest', null);
    const is429 = e.status === 429 || String(e.message).includes('429') || String(e.message).includes('RESOURCE_EXHAUSTED'); const status = is429 ? 429 : 500;
    const msg = is429 ? 'AI 服務暫時忙碌，請稍後再試' : ('AI 發生錯誤：' + e.message);
    res.status(status).json({ error: msg });
  }
});

// ── Feature 3：商機贏率預測 ──────────────────────────────
app.post('/api/ai/opp-win-rate', requireAuth, aiLimiter, aiCreditsGuard('opp-win-rate'), requireAi, async (req, res) => {
  try {
    const { oppId } = req.body;
    if (!oppId) return res.status(400).json({ error: '缺少 oppId' });

    const data   = db.load();
    const viewable = getViewableOwners(req, 'opportunities');
    const candidate = (data.opportunities || []).find(o => o.id === oppId && viewable.includes(o.owner));
    if (!candidate) return res.status(404).json({ error: '找不到此商機' });
    const visibleAfterBu = filterByBu(req, [candidate]);
    if (!visibleAfterBu.length) return res.status(404).json({ error: '找不到此商機' });
    const opp = candidate;

    // 統計拜訪活躍度
    const now = Date.now();
    const visits = (data.visits || []).filter(v => {
      if (opp.contactId && v.contactId === opp.contactId) return true;
      if (opp.company && v.contactName && (data.contacts || []).some(c => c.id === v.contactId && c.company === opp.company)) return true;
      return false;
    });
    const visits30 = visits.filter(v => v.visitDate && (now - new Date(v.visitDate)) < 30*86400000).length;
    const visits60 = visits.filter(v => v.visitDate && (now - new Date(v.visitDate)) < 60*86400000).length;
    const hist = opp.stageHistory || [];
    const promotions = hist.filter(h => ['D','C','B','A'].indexOf(h.to) > ['D','C','B','A'].indexOf(h.from)).length;
    const demotions  = hist.filter(h => ['D','C','B','A'].indexOf(h.to) < ['D','C','B','A'].indexOf(h.from)).length;
    const daysToClose = opp.expectedDate
      ? Math.round((new Date(opp.expectedDate) - new Date()) / 86400000)
      : null;
    const STAGE_LABEL_AI = { D:'D（靜止）', C:'C（Pipeline）', B:'B（Upside）', A:'A（Commit）', Won:'Won' };

    const model = gemini.getModel();
    const result = await model.generateContent(
      `你是 B2B 銷售預測分析師。請根據以下資料預測商機贏率（0–100 整數）：

商機：${opp.company} / ${opp.product || opp.description || '未填'}
現在階段：${STAGE_LABEL_AI[opp.stage] || opp.stage}
金額：${opp.amount || '未填'} K
距預計成交：${daysToClose !== null ? daysToClose + ' 天' : '未設定'}
最近 30 天拜訪：${visits30} 次，60 天：${visits60} 次
歷史晉升：${promotions} 次，退後：${demotions} 次
說明：${opp.description || '（無）'}

只回傳 JSON：{"winRate":72,"reasoning":"20字內說明","factors":{"stage":35,"activity":10,"timeline":20,"amount":7}}
winRate 是 0–100 整數，factors 各項加總約等於 winRate。`
    );

    apiMonitor.recordGemini('opp-win-rate', result.response.usageMetadata);
    const text = result.response.text();
    try {
      const aiData = gemini.parseJson(text);
      // 快取到商機物件
      const idx = data.opportunities.findIndex(o => o.id === oppId);
      if (idx !== -1) {
        data.opportunities[idx].aiWinRate   = aiData.winRate;
        data.opportunities[idx].aiWinRateAt = new Date().toISOString();
        db.save(data);
      }
      res.json(aiData);
    } catch {
      res.status(500).json({ error: 'AI 回應格式錯誤，請重試' });
    }
  } catch (e) {
    apiMonitor.recordGemini('opp-win-rate', null);
    const is429 = e.status === 429 || String(e.message).includes('429') || String(e.message).includes('RESOURCE_EXHAUSTED'); const status = is429 ? 429 : 500;
    const msg = is429 ? 'AI 服務暫時忙碌，請稍後再試' : ('AI 發生錯誤：' + e.message);
    res.status(status).json({ error: msg });
  }
});

// ── Feature 4：客戶輪廓 AI 摘要 ──────────────────────────
app.post('/api/ai/contact-summary', requireAuth, aiLimiter, aiCreditsGuard('contact-summary'), requireAi, async (req, res) => {
  try {
    const { contactId } = req.body;
    if (!contactId) return res.status(400).json({ error: '缺少 contactId' });

    const data  = db.load();
    const username = req.session.user.username;
    const viewable = getViewableOwners(req, 'contacts');
    const candidate = (data.contacts || []).find(c => c.id === contactId && viewable.includes(c.owner) && !c.deleted);
    if (!candidate) return res.status(404).json({ error: '找不到此聯絡人' });
    // BU 過濾
    const visibleAfterBu = filterByBu(req, [candidate]);
    if (!visibleAfterBu.length) return res.status(404).json({ error: '找不到此聯絡人' });
    const contact = visibleAfterBu[0];

    // 最近 5 筆拜訪
    const visits = (data.visits || [])
      .filter(v => v.contactId === contactId)
      .sort((a, b) => (b.visitDate || '').localeCompare(a.visitDate || ''))
      .slice(0, 5);

    const daysSinceVisit = visits[0]?.visitDate
      ? Math.round((Date.now() - new Date(visits[0].visitDate)) / 86400000) : null;

    const visitSummary = visits.length
      ? visits.map(v => `・${v.visitDate} ${v.visitType}：${v.topic || ''} ${v.content ? '— ' + v.content.slice(0, 40) : ''}`).join('\n')
      : '（尚無拜訪記錄）';

    // 進行中商機
    const opps = (data.opportunities || []).filter(o =>
      o.contactId === contactId && o.stage !== 'D' && o.stage !== 'Won'
    );
    const oppSummary = opps.length
      ? opps.map(o => `${o.company} ${o.product || ''} ${o.stage} $${o.amount || '?'}K`).join('；')
      : '（無進行中商機）';

    const model = gemini.getModel();
    const result = await model.generateContent(
      `你是一位 B2B 業務關係分析師。請根據以下資料，用繁體中文生成一段 100–150 字的「客戶輪廓摘要」：
1. 先判斷關係健康度（良好 / 普通 / 需關注）
2. 近期拜訪重點摘要
3. 商機現況
4. 一個具體的關係維護建議

客戶：${contact.name || ''}，${contact.title || ''}，${contact.company || ''}
產業：${contact.industry || '（未填）'}
距上次拜訪：${daysSinceVisit !== null ? daysSinceVisit + ' 天' : '未知'}
最近拜訪：
${visitSummary}
進行中商機：${oppSummary}

只回傳 JSON：{"summary":"...","health":"良好"}`
    );

    apiMonitor.recordGemini('contact-summary', result.response.usageMetadata);
    const text = result.response.text();
    try {
      const aiData = gemini.parseJson(text);
      // 快取到聯絡人
      const idx = data.contacts.findIndex(c => c.id === contactId);
      if (idx !== -1) {
        data.contacts[idx].aiSummary       = aiData.summary;
        data.contacts[idx].aiSummaryHealth = aiData.health;
        data.contacts[idx].aiSummaryAt     = new Date().toISOString();
        db.save(data);
      }
      res.json(aiData);
    } catch {
      res.status(500).json({ error: 'AI 回應格式錯誤，請重試' });
    }
  } catch (e) {
    apiMonitor.recordGemini('contact-summary', null);
    const is429 = e.status === 429 || String(e.message).includes('429') || String(e.message).includes('RESOURCE_EXHAUSTED'); const status = is429 ? 429 : 500;
    const msg = is429 ? 'AI 服務暫時忙碌，請稍後再試' : ('AI 發生錯誤：' + e.message);
    res.status(status).json({ error: msg });
  }
});

// ── Feature 5：個人化跟進信件草稿 ──────────────────────
app.post('/api/ai/follow-up-email', requireAuth, aiLimiter, aiCreditsGuard('follow-up-email'), requireAi, async (req, res) => {
  try {
    const { contactName, company, title, visitType, topic, content, nextAction } = req.body;
    if (!content && !topic)
      return res.status(400).json({ error: '請先填寫拜訪主題或會談內容' });

    const model = gemini.getModel();
    const result = await model.generateContent(
      `你是 B2B 業務助理。根據以下拜訪記錄，以繁體中文撰寫一封專業的後續跟進信件（Email）草稿。
客戶：${company || '（未填）'} / ${contactName || '（未填）'}${title ? `（${title}）` : ''}
拜訪方式：${visitType || ''}，主題：${topic || '（未填）'}
會談內容：${content || '（未填）'}
下一步行動：${nextAction || '（未填）'}

要求：
- 主旨簡短（20 字以內）
- 信件內容 150–250 字，語氣專業且友善
- 開頭問候，摘要本次討論重點，提及後續行動，結尾署名「[您的姓名]」

只回傳 JSON，不要任何說明：{"subject":"...","body":"..."}`
    );

    apiMonitor.recordGemini('follow-up-email', result.response.usageMetadata);
    const text = result.response.text();
    try {
      const data = gemini.parseJson(text);
      res.json(data);
    } catch {
      res.status(500).json({ error: 'AI 回應格式錯誤，請重試' });
    }
  } catch (e) {
    apiMonitor.recordGemini('follow-up-email', null);
    const is429 = e.status === 429 || String(e.message).includes('429') || String(e.message).includes('RESOURCE_EXHAUSTED');
    res.status(is429 ? 429 : 500).json({ error: is429 ? 'AI 服務暫時忙碌，請稍後再試' : ('AI 發生錯誤：' + e.message) });
  }
});

// ── Feature 6：AI 公司背景分析（網頁 fetch + Gemini）───
// 使用者自填網址的外送抓取（SEC-08b）：與整合區同一份 lib/safeUrl.js；只允許 443、回應上限 2MB。新增「使用者可控網址」的外送請用 publicFetch。
const PUBLIC_FETCH_OPTS = { ports: ['443'], timeoutMs: 10000, maxBytes: 2 * 1024 * 1024 };
function publicFetch(url, init) { return SU.safeFetch(url, init, PUBLIC_FETCH_OPTS); }
app.post('/api/ai/company-insight', requireAuth, aiLimiter, aiCreditsGuard('company-insight'), requireAi, async (req, res) => {
  try {
    const { url } = req.body;
    if (!url || typeof url !== 'string' || !/^https?:\/\//i.test(url))
      return res.status(400).json({ error: '請提供有效的網址（需包含 https://）' });
    // SEC-08b：使用者自填的網址由伺服器端抓取 → 與整合區同一套檢查（只收 https／443／解析後全是公開位址、連線釘 IP、轉址逐跳重檢、10 秒、上限 2MB）
    { const chk = await SU.validateUrl(url, PUBLIC_FETCH_OPTS); if (!chk.ok) return res.status(400).json({ error: '此網址不符合安全規定：' + chk.message }); }

    // 抓取網頁內容（逾時由 safeFetch 控制）
    let pageText;
    try {
      const resp = await publicFetch(url, {
        headers: { 'User-Agent': 'Mozilla/5.0 (compatible; CRM-AI-Bot/1.0)' }
      });
      if (!resp.ok) throw new Error(`HTTP ${resp.status}`);
      const html = await resp.text();
      // 移除 script / style 區塊及 HTML tags
      pageText = html
        .replace(/<script[\s\S]*?<\/script>/gi, '')
        .replace(/<style[\s\S]*?<\/style>/gi, '')
        .replace(/<[^>]+>/g, ' ')
        .replace(/\s{2,}/g, ' ')
        .trim()
        .slice(0, 6000);
    } catch (fetchErr) {
      return res.status(400).json({ error: '無法存取此網址，請確認網址是否正確或網站是否允許存取' });
    }

    if (!pageText || pageText.length < 30)
      return res.status(400).json({ error: '網頁內容過少，無法分析' });

    const model = gemini.getModel();
    const result = await model.generateContent(
      `你是一位頂尖的 B2B Key Account 業務顧問，熟悉 ERP/IT 解決方案銷售。
以下是客戶公司官網的文字內容（已移除 HTML）：
${pageText}

請從 KA 業務視角，對這家公司進行五構面分析。對於無法從官網確認的數據，請誠實標注「⚠️ 資料有限」並給出補充建議，不要捏造數字。
只回傳 JSON，繁體中文，不要任何說明：
{"companyName":"公司全名","analysisBase":"本次分析依據（如：官網首頁、產品頁、徵才頁等，20字內）","strategic":{"signal":"green|yellow|red","marketPosition":"市場定位與競爭態勢觀察（40字內）","industryTrend":"行業趨勢與政策風險推斷（40字內）","growthDriver":"增長動能與創新信號（40字內）","salesHook":"業務切入話題建議（30字內）"},"financial":{"signal":"green|yellow|red","profitability":"獲利能力推斷（40字內，資料不足請標注⚠️）","cashFlow":"現金流與投資傾向推斷（40字內）","capexSignal":"資本支出需求信號（40字內）","salesHook":"財務面切入話題（30字內）"},"operational":{"signal":"green|yellow|red","efficiency":"營運效率與IT成熟度觀察（40字內）","riskExposure":"合規與供應鏈風險點（40字內）","itNeed":"IT/ERP需求痛點推斷（40字內）","salesHook":"營運面切入話題（30字內）"},"humanCapital":{"signal":"green|yellow|red","talentStrategy":"人才策略與組織信號（40字內）","cultureSignal":"企業文化與轉型準備度（40字內）","leadershipSignal":"領導層穩定性觀察（40字內）","salesHook":"人力面切入話題（30字內）"},"customerBrand":{"signal":"green|yellow|red","brandStrength":"品牌影響力與客戶黏性觀察（40字內）","esgSignal":"ESG與社會責任信號（40字內）","loyaltySignal":"客戶忠誠度與口碑推斷（40字內）","salesHook":"品牌面切入話題（30字內）"},"executiveSummary":"給KA業務的整體建議與優先行動（120字內）","topOpportunities":["機會點1（25字內）","機會點2（25字內）","機會點3（25字內）"]}`
    );

    apiMonitor.recordGemini('company-insight', result.response.usageMetadata);
    const text = result.response.text();
    try {
      const data = gemini.parseJson(text);
      res.json(data);
    } catch {
      res.status(500).json({ error: 'AI 回應格式錯誤，請重試' });
    }
  } catch (e) {
    apiMonitor.recordGemini('company-insight', null);
    const is429 = e.status === 429 || String(e.message).includes('429') || String(e.message).includes('RESOURCE_EXHAUSTED');
    res.status(is429 ? 429 : 500).json({ error: is429 ? 'AI 服務暫時忙碌，請稍後再試' : ('AI 發生錯誤：' + e.message) });
  }
});

// 公用/免費信箱網域（非公司官網，需排除）
const PUBLIC_EMAIL_DOMAINS = new Set([
  'gmail.com','googlemail.com','yahoo.com','yahoo.com.tw','kimo.com','hotmail.com','hotmail.com.tw',
  'outlook.com','msn.com','live.com','live.com.tw','icloud.com','me.com','aol.com','mail.com',
  'qq.com','163.com','126.com','sina.com','sina.com.tw','foxmail.com','pchome.com.tw','xuite.net',
]);
// ISP 信箱網域字尾（如 name@ms21.hinet.net），非公司官網，需排除
const PUBLIC_EMAIL_SUFFIXES = ['hinet.net','seed.net.tw','so-net.net.tw','giga.net.tw','url.com.tw','tcts.com.tw'];
// 從名片 email 推得公司官網（B2B 最可靠來源，且系統已有資料）：排除公用/ISP 信箱與郵件子網域
function websiteFromContactEmails(contacts) {
  for (const c of contacts || []) {
    const email = String(c.email || '').trim().toLowerCase();
    const at = email.lastIndexOf('@');
    if (at < 1) continue;
    let dom = email.slice(at + 1).trim().replace(/^(mail|email|smtp|mx|webmail|pop|imap|mailgw)\./, '');
    if (!dom || /\s/.test(dom) || !dom.includes('.') || dom.length < 4) continue;
    if (PUBLIC_EMAIL_DOMAINS.has(dom)) continue;
    if (PUBLIC_EMAIL_SUFFIXES.some(s => dom === s || dom.endsWith('.' + s))) continue;
    return 'https://www.' + dom;
  }
  return '';
}

// ── Admin: 批次填入官網（分批分頁，避免 Vercel timeout）──
app.post('/api/admin/bulk-fill-website', requireAdmin, async (req, res) => {
  const BATCH = 15; // 每批處理幾家公司（並行）
  const offset = parseInt(req.body?.offset ?? req.query?.offset ?? 0);

  const data     = db.load();
  const contacts = (data.contacts || []).filter(c => !c.deleted);
  const targets  = contacts.filter(c => !c.website);

  // 聚合：同統編只查一次，同公司名只查一次
  const taxIdGroups = {};
  const nameGroups  = {};
  for (const c of targets) {
    const tid = (c.taxId || '').trim();
    if (tid && /^\d{8}$/.test(tid)) {
      (taxIdGroups[tid] = taxIdGroups[tid] || []).push(c);
    } else {
      const key = (c.company || '').trim();
      if (key) (nameGroups[key] = nameGroups[key] || []).push(c);
    }
  }

  // 合併成任務清單 [ { key, group, taxId, companyName } ]
  const allTasks = [
    ...Object.entries(taxIdGroups).map(([tid, g]) => ({ key: tid,  group: g, taxId: tid,  companyName: g[0].company || '' })),
    ...Object.entries(nameGroups) .map(([nm,  g]) => ({ key: '_'+nm, group: g, taxId: '',   companyName: nm })),
  ];

  const totalCompanies = allTasks.length;
  const batch = allTasks.slice(offset, offset + BATCH);
  const hasMore = offset + BATCH < totalCompanies;

  if (batch.length === 0) {
    return res.json({ success: true, updated: 0, notFound: 0, skipped: 0,
                      totalContacts: targets.length, totalCompanies, offset, hasMore: false });
  }

  // 只在第一批時載入上市/上櫃清單（避免重複下載）
  let lists = { twse: [], tpex: [] };
  try { lists = await getCompanyLists(); } catch {}

  // 並行查詢這批公司的官網
  const results = await Promise.allSettled(
    batch.map(async task => {
      // 優先：名片 email 網域（最可靠的 B2B 官網來源，系統已有資料、免外部查詢）
      const emailWeb = websiteFromContactEmails(task.group);
      if (emailWeb) {
        return { task, website: emailWeb, debug: 'Email網域 ✓', stockCode: '', listedType: '' };
      }
      // 備援：上市櫃 OpenAPI / DDG 等外部來源（GCIS 通訊資料 API 已失效）
      let stockCode = '', listedType = '';
      if (task.taxId) {
        const twseM = (lists.twse || []).find(c => c['營利事業統一編號'] === task.taxId);
        const tpexM = !twseM && (lists.tpex || []).find(c => c['UnifiedBusinessNo.'] === task.taxId);
        if (twseM) { stockCode = twseM['公司代號'] || ''; listedType = '上市'; }
        else if (tpexM) { stockCode = tpexM.SecuritiesCompanyCode || ''; listedType = '上櫃'; }
      }
      const { website, debug } = await fetchWebsiteOnly(task.taxId, task.companyName, stockCode, listedType);
      return { task, website: website || '', debug: 'Email網域✗ → ' + debug, stockCode, listedType };
    })
  );

  // 回填資料
  let updated = 0, notFound = 0;
  const debugSamples = [];
  for (const r of results) {
    if (r.status !== 'fulfilled') {
      notFound += r.reason?.task?.group?.length || 1;
      debugSamples.push({ company: '?', err: String(r.reason?.message || r.reason) });
      continue;
    }
    const { task, website, debug, stockCode, listedType } = r.value;
    if (website) {
      task.group.forEach(c => { c.website = website; });
      updated += task.group.length;
    } else {
      notFound += task.group.length;
    }
    if (debugSamples.length < 5) {
      debugSamples.push({
        company: task.companyName, taxId: task.taxId,
        stockCode, listedType, website, debug
      });
    }
  }

  db.save(data);
  res.json({
    success: true, updated, notFound, skipped: 0,
    totalContacts: targets.length, totalCompanies,
    offset, nextOffset: offset + BATCH, hasMore,
    debugSamples
  });
});

// 合法 BU 值
const VALID_BUS = ['ERP', 'ITS', 'MDM', 'CRM', '資安'];
// 集團PM（tecopm）= 唯讀角色，不走 BU 過濾、改用 viewOwnerScope + viewGroupId 二維過濾
const READONLY_ROLES = ['tecopm'];
// 以「集團」而非 BU 界定範圍的角色：一律 bu=null，改用 viewOwnerScope + viewGroupId 過濾。
//   tecopm      集團PM   — 純唯讀
//   groupsales  集團業務 — 可在該集團範圍內新增/修改自己與部屬的資料
const GROUP_SCOPED_ROLES = ['tecopm', 'groupsales'];
// 跨 BU 角色（bu 應為 null）— 定義在前面 FEATURE_REGISTRY 區塊，這裡不重新宣告

// ── Admin: get all users ─────────────────────────────────
app.get('/api/admin/users', requireAdmin, (req, res) => {
  const auth = loadAuth();
  const emailStatus = quoteMail.emailStatusMap(auth.users);   // OK｜NO_EMAIL｜BAD_EMAIL｜DOMAIN_NOT_ALLOWED（與寄信的收件人檢查同一套規則）
  const users = auth.users.map(u => ({
    username: u.username,
    displayName: u.displayName,
    nickname: u.nickname || '',   // 後台統一設定的暱稱（報表／下拉優先顯示；空＝沿用顯示名稱）
    // 簽核信件的收件位址：只有這個管理員端點會回傳（不進 /api/me、JWT、/api/me/contact；那是印在客戶報價單上的聯絡資訊）
    email: u.email || '',
    emailStatus: emailStatus[u.username] || 'OK',
    role: u.role || 'user',
    bu: normalizeBu(u.bu),
    canDownloadContacts: u.canDownloadContacts || false,
    canSetTargets: u.canSetTargets || false,
    active: u.active !== false,
    // Phase 3：存取模式（admin 永遠 edit）
    accessMode: (u.role === 'admin') ? 'edit' : (u.accessMode === 'view' ? 'view' : 'edit'),
    // 報價單權限類型：'approver'(簽核)｜'readonly'(唯讀)｜''(未設定)；applicable＝此帳號是否適用（非建單角色，或列在總經理／董事長名冊）、required＝適用且角色有報價單功能（新增／改角色時必填）
    quoteMode: QM.modeOf(u),
    quoteModeApplicable: QM.isApplicable(u.role || 'user', u.username, quoteRosterOf()),
    quoteModeRequired: QM.isApplicable(u.role || 'user', u.username, quoteRosterOf()) && quoteFeatureOn(u.role || 'user'),
    // 集團PM 專用欄位（其他角色為 undefined）
    viewOwnerScope: u.viewOwnerScope || null,
    viewGroupId:    u.viewGroupId    || null,
    // 直屬主管（組織階層；空值 = 頂層或未設定）
    supervisor:     u.supervisor     || '',
    // 唯讀掛名主管（業績由部屬彙總，不計本人）——供帳號編輯器勾選框回填
    pureSupervisor: !!u.pureSupervisor,
    // 帳號鎖定（LOGIN_LOCKOUT=1 才會有值）：後台列表顯示「已鎖定」徽章
    locked: loginGuard.lockoutEnabled ? !!loginGuard.getLock(u.username) : false,
    lockUntil: loginGuard.lockoutEnabled ? ((loginGuard.getLock(u.username) || {}).lockUntil || null) : null
  }));
  res.json(users);
});

// ── 報價單權限類型（quoteMode）輔助 ───────────────────────────
/** 簽核名冊（data.quoteApproval.roster）；用來判斷「列在總經理／董事長名冊的人」也算非建單者 */
function quoteRosterOf() { try { return ((db.load().quoteApproval) || {}).roster || {}; } catch { return {}; } }
/** 角色是否開了「報價單」功能（功能權限矩陣） */
function quoteFeatureOn(role) { return role === 'admin' || getUserFeatures(role).includes('quotations'); }
/**
 * 決定這次請求後帳號的 quoteMode。回 { error:{code,message} } 或 { value, prev, notice }。
 *  · before：既有帳號（新增時為 null）；effRole：套用本次請求後的角色；roleChanged：本次是否改了角色
 *  · 適用（applicable）＝非建單角色或在總經理／董事長名冊；必填（required）＝適用且該角色有報價單功能
 *  · 新增帳號、或這次把角色改成「原本不適用→適用」且角色有報價單功能 → 必填（QUOTE_MODE_REQUIRED）；
 *    舊帳號原樣編輯其他欄位不強迫補（不自動遷移，後台標『未設定』＋報表）；但已設定過的不能清回未設定
 *  · 建單角色（不適用）送來的值一律不存（notice『此角色為建單角色，不適用』）；
 *    由『簽核』改成建單角色必須同時明確清除（送空字串），否則 QUOTE_MODE_ROLE_CONFLICT（避免簽核人同時是建單者）；『唯讀』改建單角色則自動清除
 */
function resolveQuoteMode({ body, before, username, effRole, roleChanged }) {
  const pi = QM.parseInput(body && body.quoteMode);
  if (!pi.ok) return { error: { code: 'BAD_QUOTE_MODE', message: '報價單權限類型只能是「簽核」或「唯讀」' } };
  const prev = QM.modeOf(before);
  const roster = quoteRosterOf();
  const applicable = QM.isApplicable(effRole, username, roster);
  const wasApplicable = before ? QM.isApplicable(before.role || 'user', username, roster) : false;
  const required = applicable && quoteFeatureOn(effRole);
  if (roleChanged && !applicable && prev === 'approver' && !(pi.present && pi.value === '')) {
    return { error: { code: 'QUOTE_MODE_ROLE_CONFLICT', message: '此帳號目前的報價單權限類型是『簽核』；要改成建單角色（業務／二級主管等）前，請同時清除報價單權限類型（簽核人與建單者不能是同一人）' } };
  }
  let value = prev, notice = null;
  if (pi.present) {
    if (!pi.value) {
      if (required && prev) return { error: { code: 'QUOTE_MODE_REQUIRED', message: '報價單權限類型為必填（此角色有報價單功能且不建單），不能清回未設定；請選「簽核」或「唯讀」' } };
      value = '';
    } else if (!applicable) {
      value = ''; notice = '此角色為建單角色，不適用';
    } else value = pi.value;
  } else if (roleChanged && !applicable && prev) {
    value = ''; notice = '此角色為建單角色，不適用；已自動清除原有的報價單權限類型';
  }
  if (required && !value && (!before || (roleChanged && !wasApplicable))) {
    return { error: { code: 'QUOTE_MODE_REQUIRED', message: '請選擇「報價單權限類型」（簽核／唯讀）：此角色有報價單功能且不建立報價單，必須明確指定是否擔任簽核人' } };
  }
  return { value, prev, notice };
}
/** 稽核 + 通知：quoteMode 有變動才寫 QUOTE_MODE_CHANGE（before→after，走 lib/auditDiff）；改成『簽核』另通知被設定的人 */
function auditQuoteModeChange(req, username, role, displayName, prev, next) {
  if (prev === next) return;
  const fmt = (v) => (v ? QM.MODE_LABEL[v] : '未設定');
  const diff = AD.fieldDiff({ quoteMode: prev }, { quoteMode: next }, [{ key: 'quoteMode', label: '報價單權限類型', fmt }]);
  const opName = req.session.user.username;
  writeLog('QUOTE_MODE_CHANGE', opName, username, `${diff.join('；')}｜帳號 ${username}（${displayName || ''}）角色=${role}`, req);
  if (next === 'approver') {
    try {
      const opLabel = userLabel(loadAuth().users.find(x => x.username === opName), opName);
      pushNotification(username, 'quote_mode_changed', '🔏 報價單簽核權限已變更', `你的報價單簽核權限已由管理員 ${opLabel} 設為『簽核』`);
    } catch (e) { console.warn('[quoteMode notify]', e && e.message); }
  }
}

/** 角色功能權限變動後：哪些「新開了報價單功能的非建單角色」還有帳號沒設定 quoteMode（只列出、不阻擋） */
function quoteModeMissingAfterPermChange(before, after) {
  const out = [];
  QM.NON_CREATOR_ROLES.forEach((role) => {
    const gained = !(before[role] || []).includes('quotations') && (after[role] || []).includes('quotations');
    if (!gained) return;
    const users = loadAuth().users.filter(x => x.role === role && x.active !== false && !QM.modeOf(x)).map(x => x.username);
    if (users.length) out.push({ role, users });
  });
  return out;
}
const quoteModeMissingNote = (m) => (m.length ? '｜新開報價單功能但未設定報價單權限類型的帳號：' + m.map(x => x.role + '(' + x.users.join(',') + ')').join('、') : '');

// 校驗直屬主管：不可指向自己、必須存在、不可形成循環（A→B→A）
function validateSupervisor(users, username, supervisorInput) {
  const sup = String(supervisorInput || '').trim();
  if (!sup) return { supervisor: '' };
  if (sup === username) return { error: '直屬主管不可指定為自己' };
  if (!users.find(u => u.username === sup)) return { error: '指定的直屬主管帳號不存在' };
  // 往上追溯主管鏈，若回到自己表示形成循環
  const seen = new Set([username]);
  let cur = sup;
  while (cur) {
    if (seen.has(cur)) return { error: '直屬主管設定形成循環（該主管的上級鏈已包含此帳號）' };
    seen.add(cur);
    cur = (users.find(u => u.username === cur) || {}).supervisor || '';
  }
  return { supervisor: sup };
}

/**
 * 校驗暱稱：由後台統一設定，用來在報表與下拉選單區分「同名」的業務（例如 MDM 與 ERP 各有一位 Steven）。
 * 空白＝清除（沿用顯示名稱）；最多 20 字；不可含 < > & " ' 與控制字元（暱稱會被許多畫面用 innerHTML 顯示）；
 * 全站唯一：不分大小寫與前後空白，不得與「其他」帳號的帳號、顯示名稱、暱稱相同（自己的不算）。
 * 只在送入暱稱時才檢查，所以既有的重複顯示名稱（兩位 Steven）不會讓其他欄位的修改被卡住。
 */
// ── 帳號／顯示名稱規則（只套用在「新建」與「變更」的值；既有帳號不在登入或讀取時強制，見 GET /api/admin/users/name-violations）──
// 帳號會被放進許多 innerHTML／inline onclick，所以新帳號限定英數與 . _ -
const USERNAME_RE = /^[A-Za-z0-9._-]{1,50}$/;
// 顯示名稱：去掉 < > 與控制字元後 trim（保留中文、空白、括號、emoji）
function cleanDisplayName(v) { return String(v == null ? '' : v).replace(/[<>\u0000-\u001f\u007f]/g, '').trim(); }
function hasBadDisplayName(v) { return /[<>\u0000-\u001f\u007f]/.test(String(v == null ? '' : v)); }
function validateNickname(users, nicknameInput, selfUsername) {
  const raw = String(nicknameInput == null ? '' : nicknameInput).trim();
  if (!raw) return { nickname: '' };
  if (raw.length > 20) return { error: '暱稱最多 20 個字' };
  if (/[<>&"'\u0000-\u001f]/.test(raw)) return { error: '暱稱不可包含 < > & " \' 或控制字元' };
  const key = raw.toLowerCase();
  const clash = (users || []).find(u => u.username !== selfUsername && u.role !== 'pool'
    && [u.username, u.displayName, u.nickname].some(x => x && String(x).trim().toLowerCase() === key));
  if (clash) return { error: `暱稱「${raw}」已被帳號 ${clash.username}（${clash.displayName || ''}）使用，或與其顯示名稱相同；暱稱必須全站唯一才能區分同名` };
  return { nickname: raw };
}

// 校驗並回傳 finalBu（陣列）；錯誤時回傳 { error }
function validateBuInput(role, buInput) {
  if (CROSS_BU_ROLES.includes(role)) return { bu: null }; // 跨 BU 角色一律 null
  if (GROUP_SCOPED_ROLES.includes(role)) return { bu: null }; // 集團範圍角色不走 BU，一律 null
  const arr = Array.isArray(buInput) ? buInput : (buInput ? [buInput] : []);
  const cleaned = [...new Set(arr.filter(b => VALID_BUS.includes(b)))];
  if (cleaned.length === 0) {
    return { error: '此角色必須至少指定一個 BU（ERP / ITS / MDM / CRM / 資安）' };
  }
  return { bu: cleaned };
}

// ── Admin: create user ───────────────────────────────────
// 唯讀：列出「既有」不符合新規則的帳號（只回帳號代碼與違規類型，不回顯名稱內容；不自動修改任何資料）
app.get('/api/admin/users/name-violations', requireAdmin, (req, res) => {
  const auth = loadAuth();
  const usernameViolations = [], displayNameViolations = [], nicknameViolations = [];
  (auth.users || []).forEach(u => {
    if (!USERNAME_RE.test(String(u.username || ''))) usernameViolations.push(u.username);
    if (hasBadDisplayName(u.displayName)) displayNameViolations.push(u.username);
    if (/[<>&"'\u0000-\u001f]/.test(String(u.nickname || ''))) nicknameViolations.push(u.username);
  });
  res.json({ total: (auth.users || []).length, usernameViolations, displayNameViolations, nicknameViolations,
    count: new Set([...usernameViolations, ...displayNameViolations, ...nicknameViolations]).size });
});

app.post('/api/admin/users', requireAdmin, async (req, res) => {
  const { username, password, displayName, nickname, role, bu, canDownloadContacts, canSetTargets,
          accessMode, viewOwnerScope, viewGroupId, supervisor, pureSupervisor } = req.body;
  if (!username || !password) return res.status(400).json({ error: '帳號與密碼為必填' });
  const pwErr = validatePasswordStrength(password);
  if (pwErr) return res.status(400).json({ error: pwErr });
  if (!USERNAME_RE.test(String(username).trim())) return res.status(400).json({ error: '帳號只能使用英文、數字與 . _ -（最多 50 字）' });
  const auth = loadAuth();
  if (auth.users.find(u => u.username === username)) return res.status(400).json({ error: '帳號已存在' });

  const finalRole = role || 'user';
  if (!KNOWN_ROLES.includes(finalRole)) return res.status(400).json({ error: `未知的角色代碼：${String(finalRole).slice(0, 40)}` });
  const nickCheck = validateNickname(auth.users, nickname, username.trim());
  if (nickCheck.error) return res.status(400).json({ error: nickCheck.error });
  // 簽核信件的 Email：body 有帶 email 欄位才驗證（空字串／null＝不設定）；格式、網域白名單、全站唯一都由 lib/mail/userEmail 把關
  let emailCheck = null;
  if (req.body && 'email' in req.body) {
    emailCheck = validateUserEmail(req.body.email, { config: mailConfig, users: auth.users, selfUsername: username.trim() });
    if (!emailCheck.ok) return res.status(400).json({ error: emailCheck.error, code: emailCheck.code, ...(emailCheck.conflictUsername ? { conflictUsername: emailCheck.conflictUsername } : {}) });
  }
  const buCheck = validateBuInput(finalRole, bu);
  if (buCheck.error) return res.status(400).json({ error: buCheck.error });

  const supCheck = validateSupervisor(auth.users, username.trim(), supervisor);
  if (supCheck.error) return res.status(400).json({ error: supCheck.error });
  const qmRes = resolveQuoteMode({ body: req.body, before: null, username: username.trim(), effRole: finalRole, roleChanged: false });
  if (qmRes.error) return res.status(400).json({ error: qmRes.error.message, code: qmRes.error.code });

  // 集團PM 必須指定 viewOwnerScope + viewGroupId
  if (GROUP_SCOPED_ROLES.includes(finalRole)) {
    if (!viewOwnerScope) return res.status(400).json({ error: '集團PM 必須指定查看的業務（viewOwnerScope）' });
    if (!viewGroupId)    return res.status(400).json({ error: '集團PM 必須指定查看的集團（viewGroupId）' });
    if (!auth.users.find(u => u.username === viewOwnerScope)) {
      return res.status(400).json({ error: `查看的業務 ${viewOwnerScope} 不存在` });
    }
    const data = db.load();
    if (!(data.groups || []).find(g => g.id === viewGroupId)) {
      return res.status(400).json({ error: '指定的集團不存在' });
    }
  }

  const hashedPassword = await bcrypt.hash(password, 12);
  // 存取模式：admin 永遠 edit，其餘看送入值，預設 edit
  const finalAccessMode = (finalRole === 'admin') ? 'edit' : (accessMode === 'view' ? 'view' : 'edit');
  const newUser = {
    username: username.trim(),
    password: hashedPassword,
    displayName: cleanDisplayName(displayName) || username.trim(),
    ...(nickCheck.nickname ? { nickname: nickCheck.nickname } : {}),
    ...(emailCheck && emailCheck.value ? { email: emailCheck.value } : {}),
    role: finalRole,
    bu: buCheck.bu,
    canDownloadContacts: !!canDownloadContacts,
    canSetTargets: !!canSetTargets,
    accessMode: finalAccessMode,
    active: true,
    createdAt: new Date().toISOString(),
    mustChangePassword: true,   // 第一次登入必須更換密碼
    supervisor: supCheck.supervisor,
    pureSupervisor: !!pureSupervisor,
    ...(qmRes.value ? { quoteMode: qmRes.value } : {}),
    ...(GROUP_SCOPED_ROLES.includes(finalRole) ? { viewOwnerScope, viewGroupId } : {})
  };
  auth.users.push(newUser);
  saveAuth(auth);
  const buLabel = buCheck.bu ? buCheck.bu.join('+') : '全公司';
  const scopeLabel = GROUP_SCOPED_ROLES.includes(finalRole) ? `；只看 ${viewOwnerScope} 的集團 ${viewGroupId.slice(0,8)}` : '';
  writeLog('CREATE_USER', req.session.user.username, username, `新增帳號 ${username}（${newUser.displayName}${newUser.nickname ? '／暱稱 ' + newUser.nickname : ''}）角色=${finalRole} BU=${buLabel}${scopeLabel}` + (newUser.email ? '；' + maskedAuditDetail('', newUser.email) : '') + (newUser.quoteMode ? `；報價單權限類型=${QM.MODE_LABEL[newUser.quoteMode]}` : ''), req);
  if (finalRole === 'admin') adminAccountChange(req, 'CREATE_ADMIN', newUser.username, '');   // 資安審查 H1：通知其他管理員
  auditQuoteModeChange(req, newUser.username, finalRole, newUser.displayName, '', qmRes.value);   // 新增就設定也要有 QUOTE_MODE_CHANGE（未設定→簽核／唯讀）；設為簽核另通知本人
  res.json({ success: true, quoteMode: qmRes.value, ...(qmRes.notice ? { notice: qmRes.notice } : {}) });
});

// 帳號異動稽核用的欄位快照／欄位清單（不含 password、passwordChangedAt、email 位址等機敏資料）
const USER_AUDIT_FIELDS = [
  { key: 'displayName', label: '顯示名稱' }, { key: 'nickname', label: '暱稱' }, { key: 'role', label: '角色' }, { key: 'bu', label: 'BU' },
  { key: 'active', label: '啟用' }, { key: 'accessMode', label: '存取模式' }, { key: 'canDownloadContacts', label: '可下載客戶名單' },
  { key: 'canSetTargets', label: '可設定目標' }, { key: 'pureSupervisor', label: '純主管(唯讀掛名)' }, { key: 'supervisor', label: '直屬主管' },
  { key: 'viewOwnerScope', label: '查看業務範圍' }, { key: 'viewGroupId', label: '查看集團' },
  { key: 'quoteMode', label: '報價單權限類型', fmt: (v) => (v ? QM.MODE_LABEL[v] : '未設定') },
];
function userAuditSnap(u) {
  const x = u || {};
  const role = x.role || 'user';
  return {
    displayName: x.displayName || '', nickname: x.nickname || '', role, bu: normalizeBu(x.bu),
    active: x.active !== false, accessMode: role === 'admin' ? 'edit' : (x.accessMode === 'view' ? 'view' : 'edit'),
    canDownloadContacts: !!x.canDownloadContacts, canSetTargets: !!x.canSetTargets, pureSupervisor: !!x.pureSupervisor,
    supervisor: x.supervisor || '', viewOwnerScope: x.viewOwnerScope || '', viewGroupId: x.viewGroupId || '',
    quoteMode: QM.modeOf(x),
  };
}

/** 啟用中的管理員人數（_pool 等系統帳號不算；role==='admin' 且 active!==false） */
function countActiveAdmins(users) { return (users || []).filter(x => x.role === 'admin' && x.active !== false).length; }
/** 管理員安全護欄被觸發：回應 + 稽核（ADMIN_RAIL_BLOCKED，記下誰、對誰、想做什麼、為什麼被擋） */
function adminRailBlock(req, res, status, code, message, target, attempted) {
  try { writeLog('ADMIN_RAIL_BLOCKED', req.session.user.username, target, `被攔截（${code}）：${attempted}`, req); } catch (e) { console.error('[adminRail log]', e && e.message); }
  return res.status(status).json({ error: message, code });
}

// ── Admin: update user ───────────────────────────────────
app.put('/api/admin/users/:username', requireAdmin, (req, res) => {
  const auth = loadAuth();
  const idx = auth.users.findIndex(u => u.username === req.params.username);
  if (idx === -1) return res.status(404).json({ error: '找不到此帳號' });
  const { displayName, nickname, role, bu, canDownloadContacts, canSetTargets, active,
          accessMode, viewOwnerScope, viewGroupId, supervisor, pureSupervisor } = req.body;
  // 先驗證再改動：auth 在雲端模式是共用快取，驗證失敗不能留下半套修改
  if (role !== undefined && !KNOWN_ROLES.includes(role)) return res.status(400).json({ error: `未知的角色代碼：${String(role).slice(0, 40)}` });
  let nickCheck = null;
  if (nickname !== undefined) {
    nickCheck = validateNickname(auth.users, nickname, req.params.username);
    if (nickCheck.error) return res.status(400).json({ error: nickCheck.error });
  }
  // 簽核信件的 Email：body 有帶 email 欄位才處理（空字串／null＝清除；沒帶＝不動）。格式、網域白名單、全站唯一由 lib/mail/userEmail 把關。
  // 稽核只記「未設定→已設定／已變更／已清除」，絕不寫完整位址
  let emailCheck = null;
  if (req.body && 'email' in req.body) {
    emailCheck = validateUserEmail(req.body.email, { config: mailConfig, users: auth.users, selfUsername: req.params.username });
    if (!emailCheck.ok) return res.status(400).json({ error: emailCheck.error, code: emailCheck.code, ...(emailCheck.conflictUsername ? { conflictUsername: emailCheck.conflictUsername } : {}) });
  }
  const userBefore = userAuditSnap(auth.users[idx]);   // 異動前快照（只含可編輯的非機敏欄位；不含密碼雜湊／Email 位址）
  // 報價單權限類型（quoteMode）：先驗證再改動。管理員不能改自己的（避免自己給自己簽核權限；也不能自己解除）
  const qmPi = QM.parseInput(req.body && req.body.quoteMode);
  if (!qmPi.ok) return res.status(400).json({ error: '報價單權限類型只能是「簽核」或「唯讀」', code: 'BAD_QUOTE_MODE' });
  if (req.params.username === req.session.user.username && qmPi.present && qmPi.value !== QM.modeOf(auth.users[idx])) {
    return adminRailBlock(req, res, 403, 'QUOTE_MODE_SELF_CHANGE_FORBIDDEN',
      '管理員不能變更自己的報價單權限類型（避免自我授權），請由另一位管理員操作',
      req.params.username, `管理員嘗試把自己的報價單權限類型 ${QM.modeOf(auth.users[idx]) ? QM.MODE_LABEL[QM.modeOf(auth.users[idx])] : '未設定'}→${qmPi.value ? QM.MODE_LABEL[qmPi.value] : '未設定'}`);
  }
  // ── 管理員安全護欄（內控）：避免自我提權／自我鎖死，且系統永遠至少留一位啟用中的管理員 ──
  {
    const opName0 = req.session.user.username;
    const effRole = role !== undefined ? role : userBefore.role;
    const effActive = active !== undefined ? !!active : userBefore.active;
    const effAccess = effRole === 'admin' ? 'edit' : (accessMode !== undefined ? (accessMode === 'view' ? 'view' : 'edit') : userBefore.accessMode);
    const changes = [];
    if (effRole !== userBefore.role) changes.push(`角色 ${userBefore.role}→${effRole}`);
    if (effActive !== userBefore.active) changes.push(`啟用 ${userBefore.active ? '是' : '否'}→${effActive ? '是' : '否'}`);
    if (effAccess !== userBefore.accessMode) changes.push(`存取模式 ${userBefore.accessMode}→${effAccess}`);
    if (userBefore.role === 'admin' && userBefore.active && (effRole !== 'admin' || !effActive) && countActiveAdmins(auth.users) <= 1) {
      return adminRailBlock(req, res, 400, 'LAST_ADMIN_PROTECTED',
        '無法停用或降級最後一位啟用中的管理員，請先建立或啟用另一位管理員',
        req.params.username, `嘗試${changes.join('、') || '停用／降級'}，但這是最後一位啟用中的管理員`);
    }
    if (req.params.username === opName0 && changes.length) {
      return adminRailBlock(req, res, 403, 'ADMIN_SELF_CHANGE_FORBIDDEN',
        '管理員不能變更自己的角色、啟用狀態或存取模式（避免自我提權或把自己鎖在系統外），請由另一位管理員操作',
        req.params.username, `管理員嘗試變更自己的${changes.join('、')}`);
    }
  }
  // 管理員安全護欄之後才驗證 quoteMode（護欄的 403 優先於 quoteMode 的 400）
  const qmRes = resolveQuoteMode({ body: req.body, before: auth.users[idx], username: req.params.username,
    effRole: role !== undefined ? role : userBefore.role, roleChanged: role !== undefined && role !== userBefore.role });
  if (qmRes.error) return res.status(400).json({ error: qmRes.error.message, code: qmRes.error.code });
  const emailBefore = auth.users[idx].email || '';
  const nickBefore = auth.users[idx].nickname || '';
  const roleBefore = auth.users[idx].role || 'user';
  // 所有修改先套在「副本」u 上，全部驗證通過才寫回 auth.users[idx]：
  // Postgres 模式 loadAuth() 回傳的是共用快取，若驗證失敗（400）前已就地改了欄位，半套修改會被下一次任何存檔寫進資料庫
  const u = Object.assign({}, auth.users[idx]);
  if (supervisor !== undefined) {
    const supCheck = validateSupervisor(auth.users, req.params.username, supervisor);
    if (supCheck.error) return res.status(400).json({ error: supCheck.error });
    u.supervisor = supCheck.supervisor;
  }
  // 顯示名稱：值有變動才去除 < > 與控制字元（未變動的舊值原樣保留，不因為存其他欄位而被改寫）
  if (displayName !== undefined)        u.displayName = (String(displayName) === String(u.displayName == null ? '' : u.displayName)) ? displayName : cleanDisplayName(displayName);
  if (nickCheck) { if (nickCheck.nickname) u.nickname = nickCheck.nickname; else delete u.nickname; }
  if (emailCheck) { if (emailCheck.value) u.email = emailCheck.value; else delete u.email; }
  if (role !== undefined)               u.role = role;
  const effectiveRole = u.role;
  if (bu !== undefined || role !== undefined) {
    const buCheck = validateBuInput(effectiveRole, bu !== undefined ? bu : u.bu);
    if (buCheck.error) return res.status(400).json({ error: buCheck.error });
    u.bu = buCheck.bu;
  }
  if (canDownloadContacts !== undefined) u.canDownloadContacts = !!canDownloadContacts;
  if (canSetTargets !== undefined)       u.canSetTargets = !!canSetTargets;
  if (pureSupervisor !== undefined)      u.pureSupervisor = !!pureSupervisor;
  if (qmRes.value) u.quoteMode = qmRes.value; else delete u.quoteMode;
  if (active !== undefined)             u.active = !!active;
  // Phase 3：存取模式（admin 永遠 edit）
  if (effectiveRole === 'admin') {
    u.accessMode = 'edit';
  } else if (accessMode !== undefined) {
    u.accessMode = (accessMode === 'view') ? 'view' : 'edit';
  }

  // 集團PM 唯讀範圍欄位
  if (GROUP_SCOPED_ROLES.includes(effectiveRole)) {
    if (viewOwnerScope !== undefined) u.viewOwnerScope = viewOwnerScope || null;
    if (viewGroupId    !== undefined) u.viewGroupId    = viewGroupId    || null;
    // 校驗（更新後值）
    const finalScope = u.viewOwnerScope;
    const finalGid   = u.viewGroupId;
    if (!finalScope) return res.status(400).json({ error: '集團PM 必須指定查看的業務' });
    if (!finalGid)   return res.status(400).json({ error: '集團PM 必須指定查看的集團' });
    if (!auth.users.find(x => x.username === finalScope)) {
      return res.status(400).json({ error: `查看的業務 ${finalScope} 不存在` });
    }
    const data = db.load();
    if (!(data.groups || []).find(g => g.id === finalGid)) {
      return res.status(400).json({ error: '指定的集團不存在' });
    }
  } else {
    // 角色改為非集團範圍角色時清掉相關欄位避免殘留
    delete u.viewOwnerScope;
    delete u.viewGroupId;
  }

  // 到這裡所有驗證都過了，才真正改動共用資料。保持「同一個物件」就地同步（而不是換成 u）：
  // 改密碼路由在 await bcrypt 期間持有舊的 user 參照，物件被換掉的話它之後寫入的新密碼會落在已被丟棄的舊物件上
  const target = auth.users[idx];
  Object.keys(target).forEach(k => { if (!(k in u)) delete target[k]; });
  Object.assign(target, u);
  saveAuth(auth);
  const buLabel = u.bu ? u.bu.join('+') : '全公司';
  // 異動前→後（欄位層級）。Email 只記「未設定→已設定／已變更／已清除」，絕不寫位址
  const userAfter = userAuditSnap(u);
  const diffs = AD.fieldDiff(userBefore, userAfter, USER_AUDIT_FIELDS);
  if (emailCheck && maskedAuditDetail(emailBefore, emailCheck.value) !== maskedAuditDetail('', '')) diffs.push(maskedAuditDetail(emailBefore, emailCheck.value));
  const opName = req.session.user.username;
  writeLog('UPDATE_USER', opName, req.params.username, AD.joinCapped(diffs, { prefix: `更新帳號設定（BU=${buLabel}）｜變更：`, max: AD.MAX_DETAIL }) + (diffs.length ? '' : '無欄位變更'), req);
  // 重要權限異動另寫「獨立動作」，稽核人員可直接用動作名稱篩選
  const who = `${req.params.username}（${u.displayName || ''}）`;
  if (userBefore.active !== userAfter.active) writeLog(userAfter.active ? 'ENABLE_USER' : 'DISABLE_USER', opName, req.params.username, `${userAfter.active ? '啟用' : '停用'}帳號 ${who}；角色=${userAfter.role}；停用後既有連線下一個請求即失效`, req);
  if (userBefore.canDownloadContacts !== userAfter.canDownloadContacts) writeLog(userAfter.canDownloadContacts ? 'GRANT_DOWNLOAD_PERMISSION' : 'REVOKE_DOWNLOAD_PERMISSION', opName, req.params.username, `${userAfter.canDownloadContacts ? '開通' : '收回'}客戶名單下載權限：${who}`, req);
  if (userBefore.accessMode !== userAfter.accessMode) writeLog(userAfter.accessMode === 'view' ? 'SET_READONLY' : 'SET_EDITABLE', opName, req.params.username, `存取模式 ${userBefore.accessMode}→${userAfter.accessMode}（${userAfter.accessMode === 'view' ? '改為唯讀' : '改為可編輯'}）：${who}`, req);
  if (userBefore.role !== userAfter.role) writeLog('CHANGE_USER_ROLE', opName, req.params.username, `角色 ${userBefore.role}→${userAfter.role}：${who}`, req);
  if (userBefore.role !== userAfter.role && userAfter.role === 'admin') adminAccountChange(req, 'PROMOTE_ADMIN', req.params.username, `角色 ${userBefore.role}→admin`);   // 資安審查 H1：升格為管理員也通知其他管理員
  auditQuoteModeChange(req, req.params.username, userAfter.role, u.displayName, userBefore.quoteMode, userAfter.quoteMode);
  res.json({ success: true, quoteMode: userAfter.quoteMode, ...(qmRes.notice ? { notice: qmRes.notice } : {}) });
});

// ── Admin: reset password ────────────────────────────────
app.put('/api/admin/users/:username/password', requireAdmin, async (req, res) => {
  const { password } = req.body;
  if (!password) return res.status(400).json({ error: '新密碼不能為空' });
  const pwErr = validatePasswordStrength(password);
  if (pwErr) return res.status(400).json({ error: pwErr });
  const auth = loadAuth();
  const user = auth.users.find(u => u.username === req.params.username);
  if (!user) return res.status(404).json({ error: '找不到此帳號' });
  user.password = await bcrypt.hash(password, 12);
  user.passwordChangedAt = new Date().toISOString();
  user.mustChangePassword = true;
  saveAuth(auth);
  try { loginGuard.unlock(req.params.username); } catch (e) { console.error('[unlock on reset]', e && e.message); }   // 管理員重設密碼＝同時解除登入鎖定
  // 管理員重設的是自己的密碼：本機換發新版本，避免把自己登出（重設別人的密碼 → 對方所有舊登入失效）
  if (req.session.user && req.session.user.username === user.username) req.session.user = { ...req.session.user, pwa: user.passwordChangedAt };
  writeLog('RESET_PASSWORD', req.session.user.username, req.params.username, `重設密碼（強制使用者下次登入更換）`, req);
  if (user.role === 'admin') adminAccountChange(req, 'RESET_ADMIN_PASSWORD', req.params.username, '');   // 資安審查 H1：重設管理員密碼通知其他管理員（含被重設的本人）
  res.json({ success: true });
});

// ── Admin: delete user ───────────────────────────────────
app.delete('/api/admin/users/:username', requireAdmin, (req, res) => {
  if (req.params.username === POOL_USERNAME) {
    return res.status(400).json({ error: '系統帳號（客戶池）不可刪除' });
  }
  const auth = loadAuth();
  const idx = auth.users.findIndex(u => u.username === req.params.username);
  if (idx === -1) return res.status(404).json({ error: '找不到此帳號' });
  if (auth.users[idx].role === 'admin' && (auth.users.filter(u => u.role === 'admin').length <= 1 || (auth.users[idx].active !== false && countActiveAdmins(auth.users) <= 1)))
    return adminRailBlock(req, res, 400, 'LAST_ADMIN_PROTECTED', '無法刪除最後一位管理者', req.params.username, '嘗試刪除最後一位啟用中的管理員');
  const deleted = auth.users[idx];
  auth.users.splice(idx, 1);
  saveAuth(auth);
  writeLog('DELETE_USER', req.session.user.username, deleted.username, `刪除帳號 ${deleted.username}`, req);
  res.json({ success: true });
});

// ── 季度帳號與權限覆核（admin 專用；報表不含密碼雜湊／token／email 位址）────────────────
function buildAccessReport() {
  const auth = loadAuth();
  const matrix = getRolePermissions();
  return accessReview.buildReport({
    users: auth.users, data: db.load(), now: Date.now(), trackingSince: auth.lastLoginTrackingSince || null,
    featuresFor: (role) => role === 'admin' ? ALL_FEATURES.slice() : (matrix[role] || (DEFAULT_ROLE_PERMISSIONS[role] || [])).slice(),
    userLabel: (u) => userLabel(u, u.username),
    featureRouteMap: featureGuardLib.describe(FEATURE_REGISTRY),
  });
}
app.get('/api/admin/access-review', requireAdmin, (req, res) => {
  const report = buildAccessReport();
  if (String(req.query.format || 'json').toLowerCase() === 'csv') {
    auditExport(req, 'EXPORT_ACCESS_REVIEW', report.accounts.length, '季度帳號與權限覆核報表（不含密碼／email 位址）', 'csv');
    const day = new Date(Date.now() + 8 * 3600e3).toISOString().slice(0, 10);
    res.set({ 'Content-Type': 'text/csv; charset=utf-8', 'Content-Disposition': `attachment; filename="access-review-${day}.csv"`, 'Cache-Control': 'no-store' });
    return res.send(accessReview.toCsv(report));
  }
  res.set('Cache-Control', 'no-store');
  res.json(Object.assign({}, report, { snapshotHash: accessReview.snapshotHash(report) }));
});
app.get('/api/admin/access-review/history', requireAdmin, (req, res) => {
  const report = buildAccessReport();
  res.set('Cache-Control', 'no-store');
  res.json(Object.assign({ currentHash: accessReview.snapshotHash(report) }, accessReview.historyView(db.load().accessReviews || [], accessReview.snapshotHash(report))));
});
// 簽核：只增不改（沒有任何修改／刪除路由）；每筆帶 prevHash／recordHash 鏈，被改動會被 verifyChain 抓到。
// 目前只需一位管理員；若日後要雙人覆核，比照核決設定的兩人覆核機制加在此處（見 lib/accessReview.js 檔頭備註）。
app.post('/api/admin/access-review/signoff', requireAdmin, (req, res) => {
  const auth = loadAuth();
  const v = accessReview.validateSignoff(req.body, auth.users.map(u => u.username));
  if (v.error) return res.status(400).json({ error: v.error });
  const d = db.load();
  if (!Array.isArray(d.accessReviews)) d.accessReviews = [];
  if (!accessReview.verifyChain(d.accessReviews).ok) return res.status(409).json({ error: '既有簽核紀錄的雜湊鏈驗證失敗，請先查明原因再簽核', code: 'CHAIN_BROKEN' });
  const report = buildAccessReport();
  const rec = accessReview.makeSignoffRecord({ list: d.accessReviews, v, by: req.session.user.username, at: new Date().toISOString(), report });
  d.accessReviews.push(rec);
  db.save(d);
  writeLog('ACCESS_REVIEW_SIGNOFF', req.session.user.username, v.quarter, `完成 ${v.quarter} 季度帳號覆核簽核：${rec.accountCount} 個帳號、例外 ${v.exceptions.length} 筆、快照 ${rec.snapshotHash.slice(0, 12)}`, req);
  res.json({ success: true, record: rec });
});

// ── 路由 → 功能對照表（稽核用）：同一份資料也是後端功能權限驗證實際使用的表 ──
app.get('/api/admin/feature-route-map', requireAdmin, (req, res) => {
  res.json({
    mode: featureGuard.mode,
    counters: featureGuard.snapshot(),
    kinds: {
      FEATURES: '需擁有 features 其中之一（ANY-of）', ANY: '需擁有至少一個功能（全域唯讀清單）', ALWAYS: '登入後一律放行',
      SELF: '由路由自身的角色／名冊／關係檢查把關', ADMIN: 'requireAdmin', UNCLASSIFIED: '尚未歸類：視同放行，每個路由只記錄一次',
    },
    features: FEATURE_REGISTRY.map(f => ({ key: f.key, label: f.label })),
    routes: featureGuardLib.describe(FEATURE_REGISTRY),
    unmappedRegistered: featureGuardLib.unmappedRegistered(app),   // 已註冊卻不在對照表的非管理員 /api 路由（應為空）
    observedUnclassified: Array.from(featureGuard.unclassifiedSeen),
  });
});

// ── 帳號鎖定：管理員檢視／解鎖（LOGIN_LOCKOUT=1 才有鎖定資料）─────────────────────────────
app.get('/api/admin/login-locks', requireAdmin, (req, res) => {
  const known = new Set(loadAuth().users.map(u => String(u.username).toLowerCase()));
  res.json({
    enabled: loginGuard.lockoutEnabled,
    maxFails: loginGuard.config.maxFails,
    locks: loginGuard.listLocks().map(l => ({ ...l, exists: known.has(l.username) })),
  });
});
app.post('/api/admin/users/:username/unlock', requireAdmin, (req, res) => {
  const target = String(req.params.username || '');
  const had = loginGuard.unlock(target);
  writeLog('LOGIN_UNLOCK', req.session.user.username, target.slice(0, 40), had ? `管理員解除帳號 ${target.slice(0, 40)} 的登入鎖定` : `管理員對 ${target.slice(0, 40)} 執行解鎖（原本沒有鎖定紀錄）`, req);
  res.json({ success: true, wasLocked: had });
});

// ── 訂閱方案 API ──────────────────────────────────────────

// GET /api/plan — 回傳當前訂閱狀態（任何登入使用者可查詢）
app.get('/api/plan', requireAuth, (req, res) => {
  const auth = loadAuth();
  const sub = auth._subscription || null;
  if (!sub) return res.json({ plan: 'enterprise', managed: false });
  const now = new Date();
  res.json({
    plan:          sub.plan || 'enterprise',
    planExpiry:    sub.planExpiry || null,
    aiCredits:     sub.aiCredits != null ? sub.aiCredits : null,
    trialUntil:    sub.trialUntil || null,
    addons:        sub.addons || [],
    isTrialActive: sub.trialUntil ? new Date(sub.trialUntil) >= now : false,
    isExpired:     sub.planExpiry ? new Date(sub.planExpiry) < now : false,
    managed:       true,
  });
});

// POST /api/admin/plan — 管理員設定訂閱方案
app.post('/api/admin/plan', requireAdmin, (req, res) => {
  const { plan, planExpiry, aiCredits, addons, trialUntil, addCredits } = req.body;
  const VALID_PLANS = ['starter', 'growth', 'pro', 'enterprise'];
  if (plan !== undefined && !VALID_PLANS.includes(plan))
    return res.status(400).json({ error: '無效的方案名稱' });

  const auth = loadAuth();
  if (!auth._subscription) auth._subscription = {};
  const sub = auth._subscription;

  if (plan       !== undefined) sub.plan       = plan;
  if (planExpiry !== undefined) sub.planExpiry = planExpiry;
  if (trialUntil !== undefined) sub.trialUntil = trialUntil;
  if (addons     !== undefined) sub.addons     = Array.isArray(addons) ? addons : [];
  if (aiCredits  !== undefined) sub.aiCredits  = Number(aiCredits);
  if (addCredits !== undefined) sub.aiCredits  = (sub.aiCredits || 0) + Number(addCredits);

  saveAuth(auth);
  writeLog('UPDATE_PLAN', req.session.user.username, 'system',
    `訂閱方案更新: ${sub.plan}, 到期: ${sub.planExpiry || '無'}, Credits: ${sub.aiCredits ?? '不限'}`, req);
  res.json({ success: true, subscription: sub });
});

// GET /api/admin/usage — AI Credits 使用明細
app.get('/api/admin/usage', requireAdmin, (req, res) => {
  const auth = loadAuth();
  const sub = auth._subscription || {};
  const log = Array.isArray(sub._creditLog) ? sub._creditLog : [];
  res.json({
    plan:      sub.plan || 'enterprise',
    aiCredits: sub.aiCredits != null ? sub.aiCredits : null,
    creditLog: log.slice(0, 200),
  });
});

// ── Admin: get audit logs ────────────────────────────────
// 稽核查詢條件：kind（預設 log；contact／quote-edit／all）、action、operator、from／to（YYYY-MM-DD＝台北日）、q（文字）
function auditFiltersFromQuery(q, defKind) {
  return { kind: q.kind || defKind || 'log', action: q.action, operator: q.operator, from: q.from, to: q.to, q: q.q };
}
// 不帶分頁參數＝舊行為相容（純陣列、最新 5000 筆）；帶 paged=1／limit／offset＝{ total, limit, offset, rows }
app.get('/api/admin/logs', requireAdmin, async (req, res) => {
  try {
    const q = req.query;
    const filters = auditFiltersFromQuery(q, 'log');
    const paged = q.paged === '1' || q.limit != null || q.offset != null;
    if (!paged) {
      const r = await db.auditStore.list(filters, { limit: 5000, offset: 0, cap: 5000 });
      return res.json(r.rows.map(AuditStore.toApi));
    }
    const r = await db.auditStore.list(filters, { limit: q.limit || 200, offset: q.offset || 0 });
    res.json({ total: r.total, limit: r.limit, offset: r.offset, rows: r.rows.map(AuditStore.toApi) });
  } catch (e) {
    console.error('[/api/admin/logs]', e);
    res.status(500).json({ error: '讀取日誌失敗' });
  }
});

// ── Admin: 稽核日誌匯出（CSV／JSON，分段串流；匯出本身也寫稽核 EXPORT_AUDIT_LOG）──
app.get('/api/admin/logs/export', requireAdmin, async (req, res) => {
  const q = req.query;
  const format = q.format === 'json' ? 'json' : 'csv';
  const filters = auditFiltersFromQuery(q, 'log');
  let n;
  try { n = await db.auditStore.total(filters); }
  catch (e) { console.error('[logs/export]', e); return res.status(500).json({ error: '匯出失敗' }); }
  auditExport(req, 'EXPORT_AUDIT_LOG', n, `類型 ${filters.kind}；日期 ${q.from || '不限'} ~ ${q.to || '不限'}${filters.action ? '；動作 ' + filters.action : ''}${filters.operator ? '；操作者 ' + filters.operator : ''}${filters.q ? '；含文字篩選' : ''}`, format);
  const stamp = new Date().toISOString().slice(0, 10);
  res.setHeader('Content-Type', format === 'json' ? 'application/json; charset=utf-8' : 'text/csv; charset=utf-8');
  res.setHeader('Content-Disposition', `attachment; filename="audit-log-${stamp}.${format}"`);
  const write = (chunk) => (res.write(chunk) ? null : new Promise((r) => res.once('drain', r)));
  try {
    if (format === 'csv') res.write('\uFEFF' + AuditStore.CSV_HEAD.map(AuditStore.csvCell).join(',') + '\r\n');
    else res.write('[');
    let first = true, buf = [], bytes = 0;
    for await (const r of db.auditStore.iterate(filters)) {
      if (res.destroyed || res.writableEnded) break;
      const piece = format === 'csv'
        ? AuditStore.csvLine(r)
        : (first ? '' : ',') + JSON.stringify({ id: r.id, ts: r.ts, kind: r.kind, action: r.action, operator: r.operator, target: r.target, detail: r.detail, ip: r.ip, ua: r.ua, extra: r.extra });
      first = false;
      buf.push(piece); bytes += piece.length;
      if (bytes > 65536) { await write(buf.join('')); buf = []; bytes = 0; }
    }
    if (buf.length) await write(buf.join(''));
    if (format === 'json') res.write(']');
  } catch (e) {
    console.error('[logs/export] 串流中斷', e);
  }
  res.end();
});

// ── Admin: 名片資料普及率 ──────────────────────────────────
app.get('/api/admin/contact-completeness', requireAdmin, (req, res) => {
  const data = db.load();
  const auth = loadAuth();
  const contacts = (data.contacts || []).filter(c => !c.deleted);

  const CORE_FIELDS = [
    { key: 'company',      label: '公司',     check: c => !!c.company },
    { key: 'title',        label: '職稱',     check: c => !!c.title },
    { key: 'phone',        label: '電話',     check: c => !!(c.phone || c.mobile) },
    { key: 'email',        label: 'Email',    check: c => !!c.email },
    { key: 'industry',     label: '產業別',   check: c => !!c.industry },
    { key: 'taxId',        label: '統一編號', check: c => !!c.taxId },
    { key: 'address',      label: '地址',     check: c => !!c.address },
    { key: 'website',      label: '網站',     check: c => !!c.website },
    { key: 'systemVendor', label: '系統廠商', check: c => !!c.systemVendor },
  ];

  const total = contacts.length;
  const fields = CORE_FIELDS.map(f => {
    const filled = contacts.filter(c => f.check(c)).length;
    return { key: f.key, label: f.label, filled, total,
             pct: total > 0 ? Math.round(filled / total * 100) : 0 };
  });

  const byOwnerMap = {};
  contacts.forEach(c => {
    const o = c.owner || 'unknown';
    if (!byOwnerMap[o]) byOwnerMap[o] = [];
    byOwnerMap[o].push(c);
  });

  const userMap = {};
  (auth.users || []).forEach(u => { userMap[u.username] = userLabel(u); });

  const byOwner = Object.entries(byOwnerMap).map(([username, cs]) => {
    const ownerFields = CORE_FIELDS.map(f => {
      const filled = cs.filter(c => f.check(c)).length;
      return { key: f.key, label: f.label, filled, total: cs.length,
               pct: cs.length > 0 ? Math.round(filled / cs.length * 100) : 0 };
    });
    const totalFilled   = ownerFields.reduce((s, f) => s + f.filled, 0);
    const totalPossible = CORE_FIELDS.length * cs.length;
    return {
      username, displayName: userMap[username] || username,
      total: cs.length,
      pct: totalPossible > 0 ? Math.round(totalFilled / totalPossible * 100) : 0,
      fields: ownerFields
    };
  }).sort((a, b) => a.pct - b.pct);

  res.json({ fields, byOwner, total, updatedAt: new Date().toISOString() });
});

// ── Admin: check current user permissions ────────────────
app.get('/api/me/permissions', requireAuth, (req, res) => {
  const auth = loadAuth();
  const user = auth.users.find(u => u.username === req.session.user.username);
  if (!user) return res.status(404).json({ error: '找不到帳號' });
  const role = user.role || 'user';
  // admin 永遠 edit；其他角色看 accessMode 欄位（缺失預設 edit）
  const accessMode = (role === 'admin')
    ? 'edit'
    : (user.accessMode === 'view' ? 'view' : 'edit');
  res.json({
    role,
    bu: normalizeBu(user.bu),
    canDownloadContacts: user.canDownloadContacts || false,
    canSetTargets: user.canSetTargets || false,
    active: user.active !== false,
    accessMode,                       // Phase 3：View / Edit 模式
    quoteMode: QM.modeOf(user),       // 報價單權限類型（本人的）：''｜approver｜readonly
    features: getUserFeatures(role)   // Phase 1：依角色功能權限矩陣
  });
});

// ── Admin: 角色功能權限矩陣（Phase 1）──────────────────────
app.get('/api/admin/role-permissions', requireAdmin, (req, res) => {
  res.json({
    features: FEATURE_REGISTRY,
    roles: KNOWN_ROLES,
    matrix: getRolePermissions(),
    nonCreatorQuoteRoles: QM.NON_CREATOR_ROLES   // 不建立報價單的角色：這些角色的帳號若有報價單功能，必須指定報價單權限類型（簽核／唯讀）。帳號表單用它判斷要不要顯示欄位
  });
});

app.put('/api/admin/role-permissions', requireAdmin, (req, res) => {
  const { matrix } = req.body || {};
  if (!matrix || typeof matrix !== 'object') {
    return res.status(400).json({ error: '格式錯誤：須提供 matrix 物件' });
  }
  const permBefore = JSON.parse(JSON.stringify(getRolePermissions()));
  saveRolePermissions(matrix);
  const permAfter = getRolePermissions();
  // 逐角色列出新增／移除的功能（用中文功能名稱）；沒有變動就明說
  const fLabel = (k) => ((FEATURE_REGISTRY.find(f => f.key === k) || {}).label) || k;
  const permDiffs = [];
  KNOWN_ROLES.forEach(role => {
    if (role === 'admin') return;
    const d = AD.setDiff(permBefore[role] || [], permAfter[role] || []);
    if (d.add.length || d.del.length) permDiffs.push(`${role}${d.add.length ? ' 新增[' + d.add.map(fLabel).join('、') + ']' : ''}${d.del.length ? ' 移除[' + d.del.map(fLabel).join('、') + ']' : ''}`);
  });
  const qmMissing = quoteModeMissingAfterPermChange(permBefore, permAfter);
  writeLog('UPDATE_ROLE_PERMISSIONS', req.session.user.username, 'system', (permDiffs.length ? AD.joinCapped(permDiffs, { prefix: '更新角色功能權限矩陣｜異動：' }) : '更新角色功能權限矩陣｜無實際異動') + quoteModeMissingNote(qmMissing), req);
  res.json({ success: true, ...(qmMissing.length ? { quoteModeMissing: qmMissing, quoteModeNotice: '以下角色新開了報價單功能，但仍有帳號未設定報價單權限類型（簽核／唯讀）；不會被擋，請到使用者管理逐一設定，或看 /api/admin/quote-mode-report' } : {}) });
});

// 還原為系統預設（刪掉 data.rolePermissions → getRolePermissions 會 fallback 預設）
app.delete('/api/admin/role-permissions', requireAdmin, (req, res) => {
  const data = db.load();
  const resetBefore = JSON.parse(JSON.stringify(getRolePermissions()));
  if (data.rolePermissions || data.rolePermissionsKnownFeatures) {
    delete data.rolePermissions;
    delete data.rolePermissionsKnownFeatures;
    db.save(data);
  }
  const resetAfter = getRolePermissions();
  const resetFLabel = (k) => ((FEATURE_REGISTRY.find(f => f.key === k) || {}).label) || k;
  const resetDiffs = [];
  KNOWN_ROLES.forEach(role => {
    if (role === 'admin') return;
    const d = AD.setDiff(resetBefore[role] || [], resetAfter[role] || []);
    if (d.add.length || d.del.length) resetDiffs.push(`${role}${d.add.length ? ' 新增[' + d.add.map(resetFLabel).join('、') + ']' : ''}${d.del.length ? ' 移除[' + d.del.map(resetFLabel).join('、') + ']' : ''}`);
  });
  const qmMissingR = quoteModeMissingAfterPermChange(resetBefore, resetAfter);
  writeLog('RESET_ROLE_PERMISSIONS', req.session.user.username, 'system', (resetDiffs.length ? AD.joinCapped(resetDiffs, { prefix: '重置角色功能權限為系統預設｜異動：' }) : '重置角色功能權限為系統預設｜無實際異動') + quoteModeMissingNote(qmMissingR), req);
  res.json({ success: true, ...(qmMissingR.length ? { quoteModeMissing: qmMissingR } : {}) });
});

// ── 角色可視範圍：取得此用戶可見的 owner 清單 ──────────────
// 將 bu 欄位正規化為陣列（向下相容舊的 string 格式）
function normalizeBu(bu) {
  if (Array.isArray(bu)) return bu.filter(Boolean);
  if (typeof bu === 'string' && bu.trim()) return [bu.trim()];
  return [];
}

// ── 組織階層 ────────────────────────────────────────────────
// 以帳號的 supervisor（直屬主管）欄位為準；未設定者沿用舊的 role+BU 推斷（過渡相容）。
// 注意：同 BU 有多位同級主管時，BU 推斷會把部屬全歸給第一個命中者，
//       故正式階層一律以 supervisor 為準，BU 推斷僅為未設定時的退路。
function isDirectReport(x, boss) {
  if (!x || !boss || x.username === boss.username) return false;
  if (x.supervisor) return x.supervisor === boss.username;   // 有設定 → 只認設定值
  const xBus = normalizeBu(x.bu), bossBus = normalizeBu(boss.bu);
  if (!xBus.some(b => bossBus.includes(b))) return false;     // 未設定 → 同 BU 才算
  if (boss.role === 'manager1') return ['user', 'manager2', 'secretary'].includes(x.role);
  if (boss.role === 'manager2') return x.role === 'user';
  return false;
}

// 整棵子樹的 username（含間接部屬）；seen 防止 supervisor 迴圈造成無限遞迴
function collectSubtree(boss, users, seen) {
  seen = seen || new Set([boss.username]);
  const out = [];
  users.forEach(x => {
    if (seen.has(x.username) || !isDirectReport(x, boss)) return;
    seen.add(x.username);
    out.push(x.username, ...collectSubtree(x, users, seen));
  });
  return out;
}

// 直屬部屬（僅一層）
function directReportsOf(boss, users) {
  return users.filter(x => isDirectReport(x, boss));
}

function getViewableOwners(req, dataType) {
  const { username, role } = req.session.user;
  const auth = loadAuth();
  const me = auth.users.find(u => u.username === username);
  const myBus = normalizeBu(me?.bu);

  // 跨 BU 全看（系統管理員、董事長/總經理、會計主管、財務主管）
  // 排除 _pool 虛擬使用者（客戶池資料不混入業務報表，需專用 endpoint 查）
  if (CROSS_BU_ROLES.includes(role)) {
    return auth.users.filter(u => u.username !== POOL_USERNAME).map(u => u.username);
  }

  // 集團PM（唯讀）：只能看設定的 viewOwnerScope 那位 owner 的資料
  if (role === 'tecopm') {
    const ownerScope = req.session.user.viewOwnerScope;
    return ownerScope ? [ownerScope] : [];
  }

  // 集團業務：看「viewOwnerScope 那位 + 綁定同一集團的所有帳號 + 自己 + 部屬」，
  // 再由 filterByViewGroup 收斂到該集團的公司。
  //  - 自己與部屬要納入，否則自己新增的資料會看不到（可見範圍原本只綁在別人身上）
  //  - 同集團帳號互相可見：助理要看得到主管的案子才能協助；日後加人也不必再調設定
  //    （可「編輯」的範圍仍只有自己與部屬，見 getEditableOwners）
  if (role === 'groupsales') {
    const out = new Set([username]);
    const scope = req.session.user.viewOwnerScope;
    if (scope) out.add(scope);
    const gid = req.session.user.viewGroupId;
    if (gid) auth.users.forEach(u => { if (u.viewGroupId === gid) out.add(u.username); });
    if (me) collectSubtree(me, auth.users).forEach(u => out.add(u));
    return [...out];
  }

  // 同 BU 判斷：viewer 的任一 BU 與目標的任一 BU 有交集
  const sameBu = u => {
    if (!myBus.length) return false;
    const userBus = normalizeBu(u.bu);
    return userBus.some(b => myBus.includes(b));
  };

  // 主管只看得到「自己這條線」的資料：自己 + supervisor 鏈上的整棵子樹。
  // 未設定 supervisor 的帳號，isDirectReport 會退回同 BU 推斷（過渡相容）。
  // 秘書另外處理：他們掛在管理部主管底下、不在業務子樹內，但仍需支援同 BU 業務，
  // 故一級主管一併保留同 BU 秘書的可見性（否則會看不到秘書經手的資料）。
  if (role === 'manager1' || role === 'manager2') {
    const subtree = new Set(collectSubtree(me, auth.users));
    return auth.users
      .filter(u => u.username === username ||
                   subtree.has(u.username) ||
                   (role === 'manager1' && u.role === 'secretary' && sameBu(u)))
      .map(u => u.username);
  }
  if (role === 'secretary') {
    // 秘書可看同 BU 的商機預測及應收帳款（業務 + 二級 + 一級主管）
    if (dataType === 'opportunities' || dataType === 'receivables') {
      return auth.users
        .filter(u => sameBu(u) && (u.role === 'user' || u.role === 'manager2' || u.role === 'manager1'))
        .map(u => u.username);
    }
    return []; // 聯絡人、拜訪記錄、合約、年度目標秘書看不到
  }
  if (role === 'marketing') {
    // 活動與 Lead：只看自己的
    if (dataType === 'campaigns' || dataType === 'leads') return [username];
    // 客戶 / 商機 / 企業主檔：可「檢視」全部業務（編輯仍受 owner 檢查 → 只能改自己建立的）
    if (dataType === 'contacts' || dataType === 'opportunities') {
      return auth.users.filter(u => u.username !== POOL_USERNAME).map(u => u.username);
    }
    return []; // 其他（合約/帳款/年度目標等）不開放
  }
  return [username]; // 一般業務只看自己
}

// 可「編輯」的 owner 範圍 —— 與可「檢視」的範圍刻意分離。
// 集團業務看得到 viewOwnerScope 那位業務的資料（例如 Peter），但不得修改他的，
// 只能改自己與自己部屬建立的。其餘角色維持原本「看得到就能改」的行為
// （對主管而言，可視範圍本來就是自己的子樹）。
function getEditableOwners(req) {
  const { username, role } = req.session.user;
  if (role !== 'groupsales') return getViewableOwners(req, 'opportunities');
  const auth = loadAuth();
  const me = auth.users.find(u => u.username === username);
  const out = new Set([username]);
  if (me) collectSubtree(me, auth.users).forEach(u => out.add(u));
  return [...out];
}

// 取得使用者所屬 BU（陣列形式，向下相容舊資料）
function getMyBus(req) {
  const auth = loadAuth();
  const me = auth.users.find(u => u.username === req.session.user.username);
  return normalizeBu(me?.bu);
}

// 為單一資料推斷 BU：優先用 item.bu，其次回退到 owner 的第一個 BU
function inferItemBu(item, authOrUsersArr) {
  if (item && item.bu && typeof item.bu === 'string' && VALID_BUS.includes(item.bu)) {
    return item.bu;
  }
  const users = Array.isArray(authOrUsersArr) ? authOrUsersArr : (authOrUsersArr?.users || []);
  const owner = users.find(u => u.username === item.owner);
  if (!owner) return null;
  const ownerBus = normalizeBu(owner.bu);
  return ownerBus[0] || null;
}

// 依「資料 BU」過濾：admin/executive 全可看；其他角色看自己的或 BU 在自己範圍內的
// items 已先經過 owner 過濾（getViewableOwners）
function filterByBu(req, items) {
  const role = req.session.user.role;
  if (CROSS_BU_ROLES.includes(role)) return items;
  // 行銷非 BU 制：可見範圍已由 getViewableOwners 控管（客戶/商機=全部），不再走 BU 過濾
  if (role === 'marketing') return items;
  // 唯讀角色（tecopm）不走 BU 過濾，後續會由 filterByViewGroup() 用集團 memberCompanies 做公司過濾
  if (GROUP_SCOPED_ROLES.includes(role)) return items;   // 集團範圍角色不受 BU 隔離
  const myBus = getMyBus(req);
  const myUsername = req.session.user.username;
  if (!myBus.length) return items.filter(it => it.owner === myUsername);
  const auth = loadAuth();
  return items.filter(item => {
    if (item.owner === myUsername) return true;       // 自己的資料一律可見
    const itemBu = inferItemBu(item, auth);
    return itemBu && myBus.includes(itemBu);
  });
}

// 集團PM（tecopm）的「集團公司」過濾：只看 viewGroupId 對應 group 的 memberCompanies
// 非 tecopm 直接放行；getCompany(item, data) 回傳該筆資料對應的公司名稱
function filterByViewGroup(req, items, getCompany) {
  const role = req.session?.user?.role;
  if (!GROUP_SCOPED_ROLES.includes(role)) return items;  // 只有集團範圍角色需要集團過濾
  const gid = req.session.user.viewGroupId;
  if (!gid) return [];                         // 沒設定 group → 看不到任何資料（fail-safe）
  const data = db.load();
  const group = (data.groups || []).find(g => g.id === gid);
  if (!group) return [];                       // group 已被刪除 → 看不到
  const allowed = new Set(group.memberCompanies || []);
  if (!allowed.size) return [];                // 集團 memberCompanies 為空 → 看不到
  return items.filter(it => {
    const co = getCompany(it, data);
    return co && allowed.has(co);
  });
}

// 集團範圍角色「寫入」時的公司檢查：公司必須屬於自己綁定的集團。
// 這道檢查一定要在後端做——前端隱藏按鈕擋不住直接打 API，
// 否則「限定某集團」的設定形同虛設（可建到集團外的公司上）。
// 回傳 { error } 表示不允許；回傳 {} 表示放行（非集團範圍角色一律放行）。
function checkGroupScopeWrite(req, companyName) {
  const role = req.session?.user?.role;
  if (!GROUP_SCOPED_ROLES.includes(role)) return {};
  const gid = req.session.user.viewGroupId;
  if (!gid) return { error: '此帳號未綁定集團，無法建立或修改資料' };
  const data = db.load();
  const group = (data.groups || []).find(g => g.id === gid);
  if (!group) return { error: '綁定的集團已不存在，請聯絡管理員' };
  const co = String(companyName || '').trim();
  if (!co) return { error: '公司名稱為必填' };
  if (!(group.memberCompanies || []).includes(co)) {
    return { error: `「${co}」不屬於${group.name}，無法建立資料。若為新成立的關係企業，請先將它加入集團。` };
  }
  return {};
}

// 為新建資料決定 bu：若 body 給了則驗證，否則預設用建立者的第一個 BU
// 建立紀錄用：回傳「誰執行了這次建立動作」，與 owner（可被名單移轉改變）脫鉤、永久不變
function creatorFields(req) {
  const u = req.session.user;
  const myBus = getMyBus(req);
  // session（JWT）快照不含暱稱 → 以帳號現況查出完整使用者再取暱稱>顯示名稱，否則同名業務在建立者欄仍分不出來
  // 批次匯入會對每一列呼叫本函式，地端 JSON 模式 loadAuth() 每次都重讀檔案 → 每個請求只查一次
  if (req._creatorAuthUser === undefined) req._creatorAuthUser = (loadAuth().users || []).find(x => x.username === u.username) || null;
  const authU = req._creatorAuthUser;
  return {
    createdBy: u.username,
    createdByName: userLabel(authU || u, u.username),
    createdByBu: myBus.length ? myBus.join('/') : '',
  };
}

function resolveItemBuOnCreate(req, bodyBu) {
  const role = req.session.user.role;
  // 集團範圍角色（集團PM／集團業務）本來就沒有 BU，其資料以集團界定範圍，不掛 BU
  if (GROUP_SCOPED_ROLES.includes(role)) return { bu: null };
  // admin / executive 不一定有 BU，允許指定也可以為 null
  if (CROSS_BU_ROLES.includes(role)) {
    if (bodyBu && VALID_BUS.includes(bodyBu)) return { bu: bodyBu };
    return { bu: null };
  }
  const myBus = getMyBus(req);
  if (!myBus.length) return { error: '使用者尚未指派 BU，無法建立資料' };
  if (bodyBu) {
    if (!VALID_BUS.includes(bodyBu)) return { error: '無效的 BU' };
    if (!myBus.includes(bodyBu)) return { error: '不能建立非自己 BU 的資料' };
    return { bu: bodyBu };
  }
  return { bu: myBus[0] }; // 預設第一個 BU
}

// 為更新資料驗證 bu（若 body 含 bu 才會呼叫）
function resolveItemBuOnUpdate(req, bodyBu) {
  const role = req.session.user.role;
  if (CROSS_BU_ROLES.includes(role)) {
    if (bodyBu === null || bodyBu === '') return { bu: null };
    if (!VALID_BUS.includes(bodyBu)) return { error: '無效的 BU' };
    return { bu: bodyBu };
  }
  const myBus = getMyBus(req);
  if (!VALID_BUS.includes(bodyBu)) return { error: '無效的 BU' };
  if (!myBus.includes(bodyBu)) return { error: '不能將資料指派到非自己 BU' };
  return { bu: bodyBu };
}

// ── 生日提醒（N 天內）──────────────────────────────────
app.get('/api/birthday-reminders', requireAuth, (req, res) => {
  const days = parseInt(req.query.days) || 3;   // 預設提前 3 天
  const data = db.load();
  const auth = loadAuth();
  const role = req.session.user.role;

  // secretary 不看個人資訊
  if (role === 'secretary') return res.json([]);

  const owners = getViewableOwners(req, 'contacts');
  let contacts = (data.contacts || []).filter(c =>
    !c.deleted && owners.includes(c.owner) && c.personalBirthday
  );
  contacts = filterByBu(req, contacts);

  const today = new Date();
  today.setHours(0, 0, 0, 0);

  const upcoming = [];
  contacts.forEach(c => {
    const parts = c.personalBirthday.split('/').map(Number);
    if (parts.length < 2) return;
    const [mm, dd] = parts;
    if (!mm || !dd || mm < 1 || mm > 12 || dd < 1 || dd > 31) return;

    // 計算今年或明年的下一個生日
    let bDate = new Date(today.getFullYear(), mm - 1, dd);
    if (bDate < today) bDate = new Date(today.getFullYear() + 1, mm - 1, dd);

    const diffDays = Math.round((bDate - today) / 86400000);
    if (diffDays < 0 || diffDays > days) return;

    const ownerUser = auth.users.find(u => u.username === c.owner);
    upcoming.push({
      id:               c.id,
      name:             c.name,
      nameEn:           c.nameEn || '',
      company:          c.company || '',
      title:            c.title  || '',
      personalBirthday: c.personalBirthday,
      owner:            c.owner,
      ownerName:        userLabel(ownerUser, c.owner),
      daysLeft:         diffDays,
      birthdayFull:     `${bDate.getFullYear()}/${String(mm).padStart(2,'0')}/${String(dd).padStart(2,'0')}`
    });
  });

  upcoming.sort((a, b) => a.daysLeft - b.daysLeft);
  res.json(upcoming);
});

// ── Key Account（重點客戶）─────────────────────────────
// 資料模型：data.keyAccounts = [{ id, owner, company, createdAt, note }]
// 設計（Phase A v2，跨 BU 共享）：
//   - 一家公司只能有一位 Account Owner（第一位標記者）
//   - 全公司可見（除 secretary/marketing/tecopm 不顯示）
//   - 只有 Account Owner 或 admin 能移除

const _KA_HIDDEN_ROLES = new Set(['secretary','marketing','tecopm']);

app.get('/api/key-accounts', requireAuth, (req, res) => {
  const role = req.session.user.role;
  if (_KA_HIDDEN_ROLES.has(role)) return res.json([]);
  const data = db.load();
  const auth = loadAuth();
  const usernameToDisplay = {};
  (auth.users || []).forEach(u => { usernameToDisplay[u.username] = userLabel(u); });

  // 全公司可見；同公司可能有歷史重複資料 → 依 company dedupe，取最早 createdAt 為 Account Owner
  const byCompany = new Map();
  (data.keyAccounts || []).forEach(ka => {
    const existing = byCompany.get(ka.company);
    if (!existing || (ka.createdAt && existing.createdAt && ka.createdAt < existing.createdAt)) {
      byCompany.set(ka.company, ka);
    }
  });
  const list = [...byCompany.values()].map(ka => ({
    ...ka,
    ownerDisplayName: usernameToDisplay[ka.owner] || ka.owner
  }));
  res.json(list);
});

app.post('/api/key-accounts', requireAuth, (req, res) => {
  const { company, note } = req.body || {};
  if (!company || !company.trim()) {
    return res.status(400).json({ error: '公司名稱為必填' });
  }
  const role = req.session.user.role;
  if (_KA_HIDDEN_ROLES.has(role)) {
    return res.status(403).json({ error: '此角色無法操作 Key Account' });
  }
  const owner = req.session.user.username;
  const data = db.load();
  if (!data.keyAccounts) data.keyAccounts = [];
  // 唯一性：同公司只能有一筆（不論 owner）
  const dup = data.keyAccounts.find(ka => ka.company === company.trim());
  if (dup) {
    const auth = loadAuth();
    const dupOwner = (auth.users || []).find(u => u.username === dup.owner);
    return res.status(409).json({
      error: '此公司已是 Key Account',
      id: dup.id,
      existingOwner: dup.owner,
      existingOwnerDisplayName: userLabel(dupOwner, dup.owner)
    });
  }
  const ka = {
    id: 'ka_' + uuidv4(),
    owner,
    company: company.trim(),
    createdAt: new Date().toISOString(),
    note: (note || '').trim()
  };
  data.keyAccounts.push(ka);
  db.save(data);
  writeLog('CREATE_KEY_ACCOUNT', owner, company.trim(), `標記為 Key Account（Account Owner）`, req);
  res.json(ka);
});

app.delete('/api/key-accounts/:id', requireAuth, (req, res) => {
  const username = req.session.user.username;
  const data = db.load();
  if (!data.keyAccounts) data.keyAccounts = [];
  const idx = data.keyAccounts.findIndex(ka => ka.id === req.params.id);
  if (idx === -1) return res.status(404).json({ error: '找不到此 Key Account' });
  const ka = data.keyAccounts[idx];
  // 只有 Account Owner 本人或 admin 可移除
  if (ka.owner !== username && req.session.user.role !== 'admin') {
    return res.status(403).json({ error: '此 Key Account 由其他業務管理，無權移除' });
  }
  data.keyAccounts.splice(idx, 1);
  db.save(data);
  writeLog('DELETE_KEY_ACCOUNT', username, ka.company, `取消 Key Account 標記`, req);
  res.json({ success: true });
});

// 成交自動轉客戶的稽核（只記 id，不記姓名／電話／Email）
function logWonAutoCustomer(req, operator, opp, r) {
  if (!r || r.status === 'already') return;
  const who = operator || 'system';
  const tgt = opp.company || '（無公司名）';   // 公司空白時不退用 contactName（人名）
  if (r.status === 'converted') {
    // 名片欄位稽核（沿用 writeContactAudit）：只放名片 id＋公司名，不放姓名（targetName 留空）、無電話／Email
    try { writeContactAudit('UPDATE', req, { id: r.contactId, name: '', company: opp.company || '' }, [{ field: 'customerType', fieldLabel: '客戶身分（成交自動轉換）', oldValue: r.prevType || '', newValue: 'customer' }]); } catch {}
    writeLog('WON_AUTO_CUSTOMER', who, tgt, `商機 ${opp.id} 成交，系統自動將綁定名片 ${r.contactId} 轉為客戶（操作者 ${who}，商機擁有者 ${opp.owner}）`, req);
  } else {
    writeLog('WON_AUTO_CUSTOMER_PENDING', who, tgt, `商機 ${opp.id} 成交但無可轉換的綁定名片（${WONC.REASON_TEXT[r.reason] || r.reason}），待人工處理`, req);
  }
}

// ── Admin: 依成交商機重新同步客戶身分（預設 dryRun；apply:true 才寫入）──
app.post('/api/admin/won-resync-customers', requireAdmin, (req, res) => {
  if (!WONC.enabled()) return res.status(404).json({ error: '功能未啟用' });
  const apply = !!req.body && req.body.apply === true;
  const data = db.load();
  const rep = WONC.resync(data, { apply, cap: 200, normalizeLoose: normalizeCompanyLoose });
  if (apply && rep.converted > 0) db.save(data);
  writeLog(apply ? 'WON_RESYNC_CUSTOMERS' : 'WON_RESYNC_CUSTOMERS_DRYRUN', req.session.user.username, 'system',
    `${apply ? '已轉換' : '預覽'}：${rep.candidateTotal} 張名片${apply ? `（實際轉換 ${rep.converted}）` : ''}；成交但無綁定名片 ${rep.unboundTotal} 筆`, req);
  res.json({ success: true, ...rep });
});

// ── Admin: 修復同公司聯絡人 customerType 不一致 ──────────
// 邏輯：依 (owner, company) 分組。若該組內有任一聯絡人是 customer，
//   則把同組其他聯絡人也設為 customer，并補上 productLine（取多數決或第一個 customer 的）
//   不會把 customer 降為 prospect，只會單向修復。
app.post('/api/admin/repair-customer-type', requireAdmin, (req, res) => {
  const data = db.load();
  const groups = new Map(); // key: owner|company → contacts[]
  (data.contacts || []).filter(c => !c.deleted && c.company).forEach(c => {
    const key = (c.owner || '') + '|' + c.company;
    if (!groups.has(key)) groups.set(key, []);
    groups.get(key).push(c);
  });

  const fixedCompanies = [];
  let fixedContactCount = 0;

  groups.forEach((arr, key) => {
    const customers = arr.filter(c => c.customerType === 'customer');
    if (customers.length === 0) return; // 整組都不是 customer，跳過
    const nonCustomers = arr.filter(c => c.customerType !== 'customer');
    if (nonCustomers.length === 0) return; // 已全 customer，沒事

    // 決定要套用的 productLine：取 customer 中出現最多次的（多數決），都空白則 fallback ''
    const plCount = {};
    customers.forEach(c => {
      const pl = c.productLine || '';
      plCount[pl] = (plCount[pl] || 0) + 1;
    });
    let bestPl = '';
    let bestCnt = -1;
    Object.entries(plCount).forEach(([pl, cnt]) => {
      if (cnt > bestCnt) { bestCnt = cnt; bestPl = pl; }
    });

    // 把 nonCustomers 全部 promote 為 customer
    nonCustomers.forEach(c => {
      c.customerType = 'customer';
      if (!c.productLine) c.productLine = bestPl;
      fixedContactCount++;
    });

    const [owner, company] = key.split('|');
    fixedCompanies.push({
      owner, company,
      promoted: nonCustomers.length,
      productLine: bestPl || '(未填)'
    });
  });

  db.save(data);
  writeLog('REPAIR_CUSTOMER_TYPE', req.session.user.username, 'system',
    `修復 ${fixedCompanies.length} 家公司、${fixedContactCount} 位聯絡人 customer 一致性`, req);
  res.json({
    success: true,
    fixedCompanies,
    totalCompaniesFixed: fixedCompanies.length,
    totalContactsFixed: fixedContactCount
  });
});

// ── 取得所有聯絡人 ──────────────────────────────────────
// ════════════════════════════════════════════════════════════
// ⭐ Key Account 跨部門協作：共用 helper
//   原則：KA 公司的資料「只往跨部門打開」，同部門照舊各看各的（ERP A 不看 ERP B）。
// ════════════════════════════════════════════════════════════
function kaCompanySet(data) {
  const s = new Set();
  (data.keyAccounts || []).forEach(ka => { const c = (ka.company || '').trim(); if (c) s.add(c); });
  return s;
}
// 回傳 viewer 因「KA 跨部門共享」而『額外』看得到的資料（不含自己本來就看得到的）。
//   - type='opportunities'：只開放給「該商機類別部門」，且類別 ≠ 建立者部門（跨部門）才加
//   - type='contacts'/'visits'：跨部門（viewer 部門 ∩ owner 部門為空）才加
//   - secretary：支援角色，只加 KA 公司的『商機』（不分部門）。聯絡人／拜訪一律不加：
//     秘書刻意看不到聯絡人與拜訪（基底清單為 []），KA 合併不得繞過（會帶出 phone/mobile/email/note/cardImage）
//   僅 BU 制角色（user/manager1/manager2/secretary）適用；cross-BU/唯讀角色另有規則，不在此加。
function crossDeptKaVisible(req, data, auth, items, type) {
  const role = req.session && req.session.user && req.session.user.role;
  if (!['user', 'manager1', 'manager2', 'secretary'].includes(role)) return [];
  const kaSet = kaCompanySet(data);
  if (!kaSet.size) return [];
  const me = req.session.user.username;
  const isSecretary = role === 'secretary';
  if (isSecretary && type !== 'opportunities') return [];   // 秘書不看聯絡人／拜訪（個資）：KA 共享不得繞過
  const myBus = getMyBus(req);
  if (!isSecretary && !myBus.length) return [];
  const buCache = new Map();
  const buOf = (username) => {
    if (buCache.has(username)) return buCache.get(username);
    const u = (auth.users || []).find(x => x.username === username);
    const bus = normalizeBu(u && u.bu);
    buCache.set(username, bus);
    return bus;
  };
  const companyOf = type === 'visits'
    ? (it) => { const c = (data.contacts || []).find(x => x.id === it.contactId); return (((c && c.company) || it.company) || '').trim(); }
    : (it) => (it.company || '').trim();
  const out = [];
  for (const it of items) {
    if (it.deleted) continue;
    const co = companyOf(it);
    if (!co || !kaSet.has(co)) continue;
    if (it.owner === me) continue;                 // 自己的本來就看得到
    if (isSecretary) { out.push(it); continue; }   // 秘書：KA 全看
    const ownerBus = buOf(it.owner);
    if (type === 'opportunities') {
      const cat = it.category;
      if (!cat || !VALID_BUS.includes(cat)) continue;  // 類別不是有效部門
      if (ownerBus.includes(cat)) continue;            // 類別=建立者部門 → 非跨部門
      if (!myBus.includes(cat)) continue;              // viewer 不在類別部門
    } else {
      if (!ownerBus.length) continue;
      if (ownerBus.some(b => myBus.includes(b))) continue;  // 同部門 → 不加
    }
    out.push(it);
  }
  return out;
}
// 合併 KA 跨部門資料進既有清單（依 id 去重）
function mergeKaVisible(baseList, req, data, auth, allItems, type) {
  const have = new Set(baseList.map(x => x.id));
  crossDeptKaVisible(req, data, auth, allItems, type).forEach(x => {
    if (have.has(x.id)) return;
    // _kaOnly：這筆純粹因 KA 跨部門共享才看得到，不屬於檢視者自己的範圍。
    // 前端據此把它排除在商機預算比等統計之外（KA 頁面與看板仍照常顯示）。
    // 註：不能改用 _kaShared 判斷——那個標記另有用途（確認接手 UI），
    //     且只在 viewerCanCrossDeptOpp 為真時才加，角色白名單不含秘書。
    baseList.push({ ...x, _kaOnly: true });
    have.add(x.id);
  });
  return baseList;
}
// KA 公司有「跨部門商機」建立（類別部門 ≠ 建立者部門）→ 通知該類別部門的業務+主管
function notifyKaCrossDeptOpp(req, data, opp, ownerUsername) {
  try {
    if (!opp.company || !kaCompanySet(data).has((opp.company || '').trim())) return 0;
    const cat = opp.category;
    if (!cat || !VALID_BUS.includes(cat)) return 0;
    const auth = loadAuth();
    const ownerUser = (auth.users || []).find(u => u.username === ownerUsername);
    const ownerBus = normalizeBu(ownerUser && ownerUser.bu);
    if (ownerBus.includes(cat)) return 0;   // 類別=建立者部門 → 非跨部門，不通知
    const ownerName = userLabel(ownerUser, ownerUsername);
    const recipients = (auth.users || []).filter(u =>
      u.username !== ownerUsername && u.active !== false &&
      ['user', 'manager1', 'manager2'].includes(u.role) &&
      normalizeBu(u.bu).includes(cat)
    );
    const title = '⭐ Key Account 新商機';
    const prod = opp.product || '(未指定商品)';
    const amt = opp.amount ? `，金額 ${opp.amount}` : '';
    const body = `KA「${opp.company}」有新的 ${cat} 商機：${prod}${amt}（由 ${ownerName} 建立），請協同經營。`;
    recipients.forEach(u => { try { pushNotification(u.username, 'ka_opp_created', title, body, opp.id); } catch {} });
    return recipients.length;
  } catch (e) { console.warn('[notifyKaCrossDeptOpp]', e.message); return 0; }
}
// viewer 是否能「跨部門協作」某 KA 商機（能看到 → 可確認接手 / 寫商機日報）：
//   公司是 KA + viewer 在該商機「類別」部門 + 類別≠建立者部門 + viewer≠建立者 + 為業務/主管角色
function viewerCanCrossDeptOpp(req, data, auth, opp) {
  if (!opp || !opp.company || !opp.owner) return false;
  const me = req.session.user.username;
  if (opp.owner === me) return false;
  if (!['user', 'manager1', 'manager2'].includes(req.session.user.role)) return false;
  if (!kaCompanySet(data).has((opp.company || '').trim())) return false;
  const cat = opp.category;
  if (!cat || !VALID_BUS.includes(cat)) return false;
  const ownerBus = normalizeBu((auth.users.find(u => u.username === opp.owner) || {}).bu);
  if (ownerBus.includes(cat)) return false;            // 非跨部門
  return getMyBus(req).includes(cat);                   // viewer 在該類別部門
}
function isKaConfirmed(opp, username) {
  return (opp.kaParticipants || []).some(p => p.user === username);
}

const { buildHealthScorer } = require('./lib/contactHealth');   // 客戶健康分數（索引化，M-02）
// 目前使用者「看得到」的聯絡人（可視範圍的單一來源）：GET /api/contacts 與 GET /uploads/:key（SEC-02）共用，
// 兩邊永遠同一套規則。allContacts 是要判斷的候選清單（GET /api/contacts 傳全部；/uploads 只傳引用該檔案的幾筆——
// 這幾個過濾函式都是逐筆判斷，所以對子集合算出的結果和對全部算再取交集相同）。
function visibleContactsOf(req, data, auth, allContacts) {
  const role = req.session.user.role;
  let contacts = [];
  if (role !== 'secretary') {
    const owners = getViewableOwners(req, 'contacts');
    contacts = (allContacts || []).filter(c => owners.includes(c.owner) && !c.deleted);
    contacts = filterByBu(req, contacts);
    contacts = filterByViewGroup(req, contacts, c => c.company);   // tecopm: 限定 group memberCompanies
  }
  // ⭐ KA 跨部門共享：其他部門（+秘書）看得到 KA 公司的聯絡人；同部門不加
  mergeKaVisible(contacts, req, data, auth, allContacts || [], 'contacts');
  return contacts;
}
app.get('/api/contacts', requireAuth, (req, res) => {
  const { search } = req.query;
  const data = db.load();
  const role = req.session.user.role;
  const _auth = loadAuth();
  const _ownerNameMap = {};
  (_auth.users || []).forEach(u => { _ownerNameMap[u.username] = userLabel(u); });
  let contacts = visibleContactsOf(req, data, _auth, data.contacts || []);
  if (search) {
    const kw = search.toLowerCase();
    contacts = contacts.filter(c =>
      (c.name || '').toLowerCase().includes(kw) ||
      (c.company || '').toLowerCase().includes(kw) ||
      (c.title || '').toLowerCase().includes(kw) ||
      (c.phone || '').includes(kw) ||
      (c.email || '').toLowerCase().includes(kw) ||
      (c.note || '').toLowerCase().includes(kw)
    );
  }
  // ── 客戶健康分數（rule-based）──
  // M-02：先對 visits／receivables／contracts／opportunities 建一次索引，再逐筆查表（原本每筆名片各掃全表，O(n²)）。
  // 規則與原版逐筆相同（scripts/check-contacts-health-perf.js 鎖定），細節見 lib/contactHealth.js。
  const _healthOf = buildHealthScorer(data);
  contacts = contacts.map(c => {
    const h = _healthOf(c);
    return { ...c, healthScore: h.score, healthIcon: h.icon, ownerDisplayName: _ownerNameMap[c.owner] || c.owner };
  });

  contacts.sort((a, b) => (a.name || '').localeCompare(b.name || '', 'zh-TW'));
  res.json(contacts);
});

// ── 秘書唯讀客戶視圖（SECRETARY_CUSTOMERS=1 才註冊；關閉時這兩條路由不存在＝404）──
// 只有 role=secretary 且擁有 secretaryCustomers 功能者可用；回應一律走 lib/secretaryCustomers 的白名單（不輸出電話／Email／備註等）。
if (SCU.enabled()) {
  const _scuViewAudit = new Map();   // 'user|contactId' → t（同一人同一客戶 10 分鐘內只記一筆）
  const _scuListAudit = new Map();   // user → t（同一秘書 10 分鐘內載入清單只記一筆彙總；記憶體＝serverless 實例重啟或多實例時各自計，可能多記幾筆，不會漏記）
  const _scuGate = (req, res) => {
    const u = req.session.user;
    if (u.role !== 'secretary' || !getUserFeatures(u.role).includes(SCU.FEATURE_KEY)) { res.status(403).json({ error: '無權限' }); return null; }
    const auth = loadAuth();
    return { auth, me: (auth.users || []).find(x => x.username === u.username) };
  };
  const _scuList = (g) => {
    const labelOf = (name) => userLabel((g.auth.users || []).find(x => x.username === name), name);
    return SCU.listFor(db.load(), g.auth.users || [], g.me, labelOf);
  };
  app.get('/api/secretary/customers', requireAuth, (req, res) => {
    const g = _scuGate(req, res); if (!g) return;
    const customers = _scuList(g);
    // 彙總稽核：整份清單（含電話／分機／手機）一次交出，記一筆「筆數＋是否含電話欄位」；不逐筆、不記任何客戶名／電話／內容。10 分鐘節流
    {
      const uk = req.session.user.username, now = Date.now();
      if (!(_scuListAudit.get(uk) > now - 10 * 60 * 1000)) {
        _scuListAudit.set(uk, now);
        if (_scuListAudit.size > 1000) for (const [kk, t] of _scuListAudit) if (t < now - 10 * 60 * 1000) _scuListAudit.delete(kk);
        writeLog('SECRETARY_LIST_CUSTOMERS', uk, 'list', `秘書載入客戶清單：${customers.length} 家公司，含電話／分機／手機欄位`, req);
      }
    }
    res.json({ piiMasked: true, count: customers.length, customers });
  });
  // 開啟單一客戶詳情：回傳白名單內容並記稽核（只記聯絡人 id 與公司名，不記任何個資）。用 POST 因為會寫稽核（GET 不寫入原則）
  app.post('/api/secretary/customers/:id/view', requireAuth, (req, res) => {
    const g = _scuGate(req, res); if (!g) return;
    const c = _scuList(g).find(x => x.id === req.params.id);
    if (!c) return res.status(404).json({ error: '找不到客戶' });
    const k = req.session.user.username + '|' + c.id, now = Date.now();
    if (!(_scuViewAudit.get(k) > now - 10 * 60 * 1000)) {
      _scuViewAudit.set(k, now);
      if (_scuViewAudit.size > 5000) for (const [kk, t] of _scuViewAudit) if (t < now - 10 * 60 * 1000) _scuViewAudit.delete(kk);
      writeLog('SECRETARY_VIEW_CUSTOMER', req.session.user.username, c.id, `秘書開啟客戶詳情：${c.company}`, req);
    }
    res.json({ piiMasked: true, customer: c });
  });
}

// ── 新增聯絡人 ──────────────────────────────────────────
app.post('/api/contacts', requireAuth, (req, res) => {
  const owner = req.session.user.username;
  // 公司名稱為必填（新增名片/新客戶一律要有公司，才能掛企業主檔）
  if (!String(req.body.company || '').trim()) {
    return res.status(400).json({ error: '公司名稱為必填' });
  }
  // 統一編號必填（境外公司免填：前端勾「境外公司」時送 isForeign=true）
  const _isForeign = req.body.isForeign === true || req.body.isForeign === 'true';
  if (!_isForeign) {
    const _tax = String(req.body.taxId || '').trim();
    if (!_tax) return res.status(400).json({ error: '統一編號為必填（境外公司請勾選「境外公司（無統一編號）」）' });
    if (!/^\d{8}$/.test(_tax)) return res.status(400).json({ error: '統一編號需為 8 碼數字' });
  }
  // 名片圖不再儲存：新建名片的 cardImage 一律 ''（忽略請求值，不報錯）
  const buCheck = resolveItemBuOnCreate(req, req.body.bu);
  if (buCheck.error) return res.status(400).json({ error: buCheck.error });
  if (!mailingFlag(req.body.mailingSameAsCompany)) { const _me = mailingLenError(req.body.mailingAddress); if (_me) return res.status(400).json({ error: _me }); }
  const gScopeC = checkGroupScopeWrite(req, req.body.company);   // 集團範圍角色：公司須在自己的集團內
  if (gScopeC.error) return res.status(403).json({ error: gScopeC.error });
  const data = db.load();
  // 統編↔公司名稱一致性（只比對內部主檔、不打外部）：公司欄純數字 / 與主檔官方名稱不符 → 400
  const _tg = TaxIdGuard.checkSave({ company: req.body.company, taxId: req.body.taxId, isForeign: _isForeign, companies: data.companies });
  if (_tg) return res.status(400).json(_tg);
  // 統編查無→申請行銷建檔（COMPANY_REQUESTS=off 或沒帶 companyRequest：以下完全不執行）。主檔已有此統編時不需要申請，忽略
  let _creqIn = null;
  if (CREQ.enabled() && req.body.companyRequest != null && !_isForeign && !CREQ.masterExists(data, req.body.taxId)) {
    const _cv = CREQ.validateRequest(req.body.companyRequest);
    if (!_cv.ok) return res.status(400).json({ error: _cv.error, code: _cv.code });
    _creqIn = _cv.value;
  }
  const contact = {
    id: uuidv4(),
    owner,
    bu: buCheck.bu,
    ...creatorFields(req),
    name: req.body.name || '',
    nameEn: req.body.nameEn || '',
    company: req.body.company || '',
    title: req.body.title || '',
    phone: req.body.phone || '',
    mobile: req.body.mobile || '',
    ext: req.body.ext || '',
    email: req.body.email || '',
    address: req.body.address || '',
    website: sanitizeUrl(req.body.website),
    taxId: _isForeign ? '' : (req.body.taxId || ''),
    isForeign: _isForeign,
    industry: isAdminOrMarketing(req) ? (req.body.industry || '') : '',
    opportunityStage: req.body.opportunityStage || '',
    isPrimary: req.body.isPrimary === true || req.body.isPrimary === 'true',
    employmentStatus: ['active','pending','resigned'].includes(req.body.employmentStatus) ? req.body.employmentStatus : 'active',
    isResigned: req.body.employmentStatus === 'resigned',
    systemVendor: req.body.systemVendor || '',
    systemProduct: req.body.systemProduct || '',
    note: req.body.note || '',
    cardImage: '',
    createdAt: new Date().toISOString()
  };
  // 郵寄地址：只在有值／勾選時才寫入鍵（沒送的請求產出與舊版逐位元相同）
  if (mailingFlag(req.body.mailingSameAsCompany)) { contact.mailingSameAsCompany = true; contact.mailingAddress = contact.address; }
  else if (typeof req.body.mailingAddress === 'string' && req.body.mailingAddress.trim()) contact.mailingAddress = req.body.mailingAddress.trim();
  // 若設為主要聯繫窗口，取消同公司（同擁有者）其他人的主要狀態
  if (contact.isPrimary && contact.company) {
    data.contacts.forEach(c => {
      if (!c.deleted && c.owner === owner && c.company === contact.company) c.isPrimary = false;
    });
  }
  // 企業主檔：自動掛勾（找不到對應主檔則自動建立），維持主檔不過期
  const _before = (data.companies || []).length;
  const _master = _creqIn ? null : ensureCompanyMaster(data, contact);   // 申請建檔期間不建主檔（否則會以業務填的子單位名稱先佔位），核可時才建
  if (_master) contact.companyId = _master.id;
  // 產業屬性僅行銷／管理員可設；其餘角色一律沿用企業主檔既有產業別（行銷維護的結果），不吃使用者輸入
  if (!isAdminOrMarketing(req)) contact.industry = (_master && _master.industry) ? _master.industry : '';
  // 全新客戶判斷：依公司名/統編比對，這張名片「新建」了一筆主檔（系統首次出現此公司）
  const _isNewCompany = !!_master && data.companies.length > _before;
  const _creqRes = _creqIn ? CREQ.submitRequest(data, { contact, user: req.session.user, request: _creqIn, now: new Date().toISOString(), genId: uuidv4 }) : null;
  data.contacts.push(contact);
  syncCompanyFields(data, contact);  // 同步公司層級欄位到同公司其他空白名片
  // 補真名片後，自動清除同公司同 owner 的「待補名片」placeholder（企業主檔匯入分配而來）
  if (!contact.isPlaceholder && contact.companyId) {
    cleanupOwnerPlaceholder(data, owner, contact.companyId, req, contact.id);
  }
  db.save(data);
  writeContactAudit('CREATE', req, contact, []);
  if (_creqRes) creqAfterSubmit(req, contact, _creqRes);
  // 全新客戶 → 通知行銷補產業屬性（行銷自己建的不重複通知）。pushNotification 自帶 load/save，故在 db.save 後呼叫
  let notifiedMarketing = 0;
  if (_isNewCompany && req.session.user.role !== 'marketing') {
    notifiedMarketing = notifyMarketingNewCompany(req, _master, owner);
  }
  res.status(201).json({ ...contact, newCompany: _isNewCompany, notifiedMarketing, ...(_creqRes ? { companyRequest: { id: _creqRes.request.id, merged: _creqRes.merged } } : {}) });
});

// ── 更新聯絡人 ──────────────────────────────────────────
app.put('/api/contacts/:id', requireAuth, (req, res) => {
  const owner = req.session.user.username;
  const role = req.session.user.role;
  const data = db.load();
  // 既有角色維持「只能改自己的」；集團業務可改自己與部屬的
  const editOwners = role === 'groupsales' ? getEditableOwners(req) : [owner];
  const idx = data.contacts.findIndex(c => c.id === req.params.id && editOwners.includes(c.owner) && !c.deleted);

  // 行銷例外：可修改「任何」名片的「產業屬性」，但僅此一欄（其他欄位一律忽略）
  if (idx === -1 && role === 'marketing' && req.body.industry !== undefined) {
    const mIdx = data.contacts.findIndex(c => c.id === req.params.id && !c.deleted);
    if (mIdx !== -1) {
      const c = data.contacts[mIdx];
      const oldInd = c.industry || '';
      const newInd = String(req.body.industry || '').trim();
      if (newInd !== oldInd) {
        c.industry = newInd;
        c.updatedAt = new Date().toISOString();
        db.save(data);
        writeContactAudit('UPDATE', req, c, [{ field: 'industry', fieldLabel: '產業屬性', oldValue: oldInd, newValue: newInd }]);
      }
      return res.json(c);
    }
  }

  if (idx === -1) return res.status(404).json({ error: '找不到此聯絡人' });
  const old = data.contacts[idx];
  const safeBody = pickFields(req.body, CONTACT_FIELDS);
  // 產業屬性僅行銷／管理員可改；其餘角色即使前端送出也一律忽略（後端雙保險，維持 industry 由行銷維護）
  if (!isAdminOrMarketing(req) && 'industry' in safeBody) delete safeBody.industry;
  // 名片圖不再儲存：cardImage 只允許「維持原值」或「清空」。
  // 相同→放行不變（舊前端會把現有值原樣送回，含舊資料中不合規的值）；非空且不同→忽略（維持原值，不報錯）；'' →清掉舊圖；沒送→不變。
  if (safeBody.cardImage !== undefined) {
    const _ci = safeBody.cardImage;
    if (_ci === null || _ci === '') safeBody.cardImage = '';
    else if (typeof _ci !== 'string' || _ci !== String(old.cardImage || '')) delete safeBody.cardImage;
  }
  // 郵寄地址：勾「同公司地址」時以 address 為準（不檢查長度）；否則限 200 字
  const _mFlagIn = safeBody.mailingSameAsCompany !== undefined ? mailingFlag(safeBody.mailingSameAsCompany) : !!old.mailingSameAsCompany;
  if (!_mFlagIn && safeBody.mailingAddress !== undefined) { const _me = mailingLenError(safeBody.mailingAddress); if (_me) return res.status(400).json({ error: _me }); }
  // 統一編號：非境外時，若有動到 taxId 就必須是 8 碼（清空或格式錯都擋）；不帶 taxId 的偏更新（看板拖曳等）不受影響
  if (req.body.taxId !== undefined) {
    const effForeign = req.body.isForeign !== undefined ? (req.body.isForeign === true || req.body.isForeign === 'true') : !!old.isForeign;
    const t = String(req.body.taxId || '').trim();
    if (!effForeign && !/^\d{8}$/.test(t)) {
      return res.status(400).json({ error: t ? '統一編號需為 8 碼數字' : '統一編號為必填（境外公司請勾選「境外公司（無統一編號）」）' });
    }
    if (effForeign) safeBody.taxId = '';   // 境外 → 統編清空（企業主檔改以公司名為鍵）
  }
  // 統編↔公司名稱一致性：只在「公司或統編有被改動」時才驗（舊資料無關欄位的編輯不受影響，看板拖曳等偏更新亦不受影響）
  if (safeBody.company !== undefined || req.body.taxId !== undefined) {
    const _effForeign = safeBody.isForeign !== undefined ? (safeBody.isForeign === true || safeBody.isForeign === 'true') : !!old.isForeign;
    const _tg = TaxIdGuard.checkSave({
      company: safeBody.company !== undefined ? safeBody.company : old.company,
      taxId: safeBody.taxId !== undefined ? safeBody.taxId : old.taxId,
      isForeign: _effForeign, companies: data.companies,
      oldCompany: old.company, oldTaxId: old.isForeign ? '' : old.taxId, isUpdate: true
    });
    if (_tg) return res.status(400).json(_tg);
  }
  // 統編查無→申請行銷建檔（重新申請／改統編後申請）。COMPANY_REQUESTS=off 或沒帶 companyRequest：以下完全不執行
  let _creqIn = null;
  if (CREQ.enabled() && req.body.companyRequest != null) {
    const _fx = safeBody.isForeign !== undefined ? (safeBody.isForeign === true || safeBody.isForeign === 'true') : !!old.isForeign;
    const _tx = safeBody.taxId !== undefined ? safeBody.taxId : old.taxId;
    if (!_fx && /^\d{8}$/.test(String(_tx || '').trim()) && !CREQ.masterExists(data, _tx)) {
      const _cv = CREQ.validateRequest(req.body.companyRequest);
      if (!_cv.ok) return res.status(400).json({ error: _cv.error, code: _cv.code });
      _creqIn = _cv.value;
    }
  }
  if (safeBody.website !== undefined) safeBody.website = sanitizeUrl(safeBody.website);
  if (safeBody.bu !== undefined) {
    // 若 bu 沒變動，跳過驗證（避免未設 BU 的使用者只想改其他欄位時被 BU 驗證擋下）
    const normBu = (v) => (v === undefined || v === null || v === '') ? null : v;
    const newBuNorm = normBu(safeBody.bu);
    const oldBuNorm = normBu(old.bu);
    if (newBuNorm !== oldBuNorm) {
      const buCheck = resolveItemBuOnUpdate(req, safeBody.bu);
      if (buCheck.error) return res.status(400).json({ error: buCheck.error });
      safeBody.bu = buCheck.bu;
    } else {
      // BU 沒改 → 保留原值，不送驗證
      safeBody.bu = old.bu;
    }
  }
  const updated = { ...old, ...safeBody, id: req.params.id, owner };
  updated.isPrimary = req.body.isPrimary === true || req.body.isPrimary === 'true';
  // 郵寄地址同步：旗標沒送沿用舊值；舊名片且送空值／false 時不憑空新增鍵
  if (safeBody.mailingSameAsCompany !== undefined) {
    const f = mailingFlag(safeBody.mailingSameAsCompany);
    if (f || 'mailingSameAsCompany' in old) updated.mailingSameAsCompany = f; else delete updated.mailingSameAsCompany;
  }
  if (safeBody.mailingAddress !== undefined) {
    const m = String(safeBody.mailingAddress == null ? '' : safeBody.mailingAddress).trim();
    if (m || 'mailingAddress' in old) updated.mailingAddress = m; else delete updated.mailingAddress;
  }
  if (updated.mailingSameAsCompany === true) updated.mailingAddress = updated.address || '';
  // 人員狀態：只在前端有送 employmentStatus 時才正規化，並同步回寫 isResigned（向下相容）
  if (safeBody.employmentStatus !== undefined) {
    const effStatus = ['active','pending','resigned'].includes(safeBody.employmentStatus) ? safeBody.employmentStatus : 'active';
    updated.employmentStatus = effStatus;
    updated.isResigned = effStatus === 'resigned';
  }
  // 若設為主要聯繫窗口，取消同公司（同擁有者）其他人的主要狀態
  if (updated.isPrimary && updated.company) {
    data.contacts.forEach((c, i) => {
      if (i !== idx && !c.deleted && c.owner === owner && c.company === updated.company) c.isPrimary = false;
    });
  }
  // 建檔申請狀態（COMPANY_REQUESTS=off 時整段不執行）：改統編→舊綁定作廢；帶 companyRequest→（重新）送出；改統編卻沒帶＝前端已驗證通過→解除待確認
  let _creqRes = null, _creqVoided = null;
  if (CREQ.enabled()) {
    const _taxChanged = String(updated.taxId || '').trim() !== String(old.taxId || '').trim() || !!updated.isForeign !== !!old.isForeign;
    const _nowIso = new Date().toISOString();
    if (_taxChanged && CREQ.isBlockingVerify(old)) _creqVoided = CREQ.detachContact(data, old, _nowIso, owner);
    if (_creqIn) _creqRes = CREQ.submitRequest(data, { contact: updated, user: req.session.user, request: _creqIn, now: _nowIso, genId: uuidv4 });
    else if (_taxChanged && CREQ.isBlockingVerify(old)) CREQ.clearVerify(updated);
  }
  // 企業主檔：公司/統編可能變動 → 重新掛勾（找不到則自動建立）。仍在待確認／被退回且主檔還沒建 → 不建（核可時才建，避免以子單位名稱佔位）
  const _skipMaster = CREQ.enabled() && CREQ.isBlockingVerify(updated) && !CREQ.masterExists(data, updated.taxId);
  const _master = _skipMaster ? null : ensureCompanyMaster(data, updated);
  updated.companyId = _master ? _master.id : (updated.companyId || '');
  // 待補名片被業務編輯成真名片（填了真實姓名）→ 轉正、清掉 placeholder 旗標，
  // 避免日後新增別張卡時被自動清理而誤刪
  if (old.isPlaceholder && updated.name && updated.name.trim() && updated.name.trim() !== '（待補名片）') {
    updated.isPlaceholder = false;
  }
  // 計算變更 diff
  const changes = CONTACT_FIELDS
    .filter(f => String(old[f] ?? '') !== String(updated[f] ?? ''))
    .map(f => ({ field: f, fieldLabel: FIELD_LABELS[f] || f, oldValue: old[f] ?? '', newValue: updated[f] ?? '' }));
  data.contacts[idx] = updated;
  syncCompanyFields(data, updated);  // 同步公司層級欄位到同公司其他空白名片
  db.save(data);
  if (changes.length > 0) writeContactAudit('UPDATE', req, updated, changes);
  if (_creqVoided) writeLog('COMPANY_REQUEST_CANCEL', owner, _creqVoided.taxId, `改統編，申請自動作廢｜申請 ${_creqVoided.id}`, req);
  if (_creqRes) creqAfterSubmit(req, updated, _creqRes);
  res.json(data.contacts[idx]);
});

// ── 刪除聯絡人（軟刪除）────────────────────────────────
// 本人可刪自己的名片；系統管理員可刪除任何人的名片（跨 BU 全權管理）
app.delete('/api/contacts/:id', requireAuth, (req, res) => {
  const username = req.session.user.username;
  const isAdmin = req.session.user.role === 'admin';
  const data = db.load();
  const idx = data.contacts.findIndex(c => c.id === req.params.id && !c.deleted && (c.owner === username || isAdmin));
  if (idx === -1) return res.status(404).json({ error: '找不到此聯絡人，或您無權刪除' });
  const contact = data.contacts[idx];
  // 軟刪除：標記而不移除（圖片保留，等永久刪除時才移除）
  contact.deleted = true;
  contact.deletedAt = new Date().toISOString();
  contact.deletedBy = username;
  contact.deletedByName = req.session.user.displayName || username;
  db.save(data);
  writeContactAudit('DELETE', req, contact, []);
  res.json({ success: true });
});

// ── Admin: 列出全系統所有集團（供後台設定 tecopm 的 viewGroupId）──
app.get('/api/admin/all-groups', requireAdmin, (req, res) => {
  const data = db.load();
  res.json((data.groups || []).map(g => ({
    id: g.id,
    name: g.name,
    owner: g.owner,
    memberCount: (g.memberCompanies || []).length
  })));
});

// ── 集團 CRUD ──────────────────────────────────────────────
app.get('/api/groups', requireAuth, (req, res) => {
  const owner = req.session.user.username;
  const role = req.session.user.role;
  const data = db.load();
  if (!data.groups) data.groups = [];
  // 集團範圍角色（集團PM／集團業務）：只能看自己 viewGroupId 對應的那一筆 group
  // （前端用它取 memberCompanies，集團業務另可據以維護成員公司）
  if (GROUP_SCOPED_ROLES.includes(role)) {
    const gid = req.session.user.viewGroupId;
    return res.json(data.groups.filter(g => g.id === gid));
  }
  res.json(data.groups.filter(g => g.owner === owner));
});

app.post('/api/groups', requireAuth, (req, res) => {
  const owner = req.session.user.username;
  const { name, taxId, industry, website, address, note, memberCompanies } = req.body;
  if (!name || !name.trim()) return res.status(400).json({ error: '集團名稱為必填' });
  const data = db.load();
  if (!data.groups) data.groups = [];
  const group = {
    id: uuidv4(), owner, name: name.trim(), taxId: taxId || '', industry: industry || '',
    website: website || '', address: address || '', note: note || '',
    memberCompanies: Array.isArray(memberCompanies) ? memberCompanies : [],
    createdAt: new Date().toISOString()
  };
  data.groups.push(group);
  db.save(data);
  writeLog('CREATE_GROUP', owner, group.name, `集團：${group.name}`, req);
  res.json(group);
});

app.put('/api/groups/:id', requireAuth, (req, res) => {
  const owner = req.session.user.username;
  const role = req.session.user.role;
  const data = db.load();
  if (!data.groups) data.groups = [];
  // 集團業務：可維護「自己綁定的那個集團」的成員公司（新關係企業成立時要能加入），
  // 但不得改名、也動不了其他集團 → 只放行 viewGroupId 相符者，且僅允許更新 memberCompanies。
  const isGroupSales = role === 'groupsales';
  const idx = data.groups.findIndex(g =>
    g.id === req.params.id &&
    (g.owner === owner || (isGroupSales && g.id === req.session.user.viewGroupId))
  );
  if (idx === -1) return res.status(404).json({ error: '找不到此集團' });

  if (isGroupSales && data.groups[idx].owner !== owner) {
    const mc = req.body.memberCompanies;
    if (!Array.isArray(mc)) return res.status(400).json({ error: '此角色僅可調整集團的成員公司' });
    const cleaned = [...new Set(mc.map(x => String(x || '').trim()).filter(Boolean))];
    data.groups[idx] = { ...data.groups[idx], memberCompanies: cleaned, updatedAt: new Date().toISOString() };
    db.save(data);
    writeLog('UPDATE_GROUP_MEMBERS', owner, data.groups[idx].name,
      `集團成員公司調整為 ${cleaned.length} 家`, req);
    return res.json(data.groups[idx]);
  }

  const { name, taxId, industry, website, address, note, memberCompanies } = req.body;
  if (!name || !name.trim()) return res.status(400).json({ error: '集團名稱為必填' });
  data.groups[idx] = {
    ...data.groups[idx], name: name.trim(), taxId: taxId || '',
    industry: industry || '', website: website || '', address: address || '', note: note || '',
    memberCompanies: Array.isArray(memberCompanies) ? memberCompanies : [],
    updatedAt: new Date().toISOString()
  };
  db.save(data);
  writeLog('UPDATE_GROUP', owner, name, `集團：${name}`, req);
  res.json(data.groups[idx]);
});

app.delete('/api/groups/:id', requireAuth, (req, res) => {
  const owner = req.session.user.username;
  const data = db.load();
  if (!data.groups) data.groups = [];
  const idx = data.groups.findIndex(g => g.id === req.params.id && g.owner === owner);
  if (idx === -1) return res.status(404).json({ error: '找不到此集團' });
  const [deleted] = data.groups.splice(idx, 1);
  db.save(data);
  writeLog('DELETE_GROUP', owner, deleted.name, `集團：${deleted.name}`, req);
  res.json({ success: true });
});

// ── 名片圖片上傳：已停用（名片圖不再儲存於伺服器；名片只用 AI 辨識取欄位後即丟棄）──
// 刻意不掛 multer：不解析 multipart、不寫任何檔案（舊分頁／舊快取的前端送來也不會寫檔、不會 500）。
// 未登入仍由 requireAuth 回 401。/uploads/:key 的讀取（既有舊圖）與刪名片時刪檔仍由 storage 模組處理。
const CARD_UPLOAD_GONE_MSG = '名片圖片已不再儲存於伺服器；請使用「AI 辨識」讀取名片資料';
app.post('/api/upload', requireAuth, (req, res) => {
  res.status(410).json({ error: CARD_UPLOAD_GONE_MSG, code: 'CARD_UPLOAD_DISABLED' });
});

// ── 匯出 Excel ──────────────────────────────────────────
app.get('/api/export', requireAuth, (req, res, next) => {
  const auth = loadAuth();
  const user = auth.users.find(u => u.username === req.session.user.username);
  if (!user || (!user.canDownloadContacts && user.role !== 'admin')) {
    return res.status(403).json({ error: '您沒有下載客戶名單的權限' });
  }
  next();
}, (req, res) => {
  const data = db.load();
  const exportOwners = getViewableOwners(req, 'contacts');
  let exportRows = (data.contacts || []).filter(c => exportOwners.includes(c.owner) && !c.deleted);
  exportRows = filterByBu(req, exportRows);
  const rows = exportRows.map(c => ({
    '姓名': c.name,
    '英文名稱': c.nameEn,
    '公司': c.company,
    '職稱': c.title,
    '電話': c.phone,
    '分機': c.ext,
    '手機': c.mobile,
    'Email': c.email,
    '地址': c.address,
    '郵寄地址': c.mailingAddress || '',
    '網站': c.website,
    '統一編號': c.taxId,
    '產業屬性': c.industry,
    '商機分類': c.opportunityStage || '',
    '使用中系統': c.systemVendor,
    '系統產品': c.systemProduct,
    '備註': c.note,
    '建立時間': c.createdAt ? new Date(c.createdAt).toLocaleString('zh-TW') : ''
  }));
  const ws = XLSX.utils.json_to_sheet(rows);
  ws['!cols'] = [14,20,12,14,14,24,30,20,16,30,12,14,14,20,16].map(w => ({ wch: w }));
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, '聯絡人');
  const buf = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
  auditExport(req, 'EXPORT_CONTACTS', rows.length, `聯絡人名單；依角色(${req.session.user.role})可視範圍：${exportOwners.length} 位業務、BU=${normalizeBu(req.session.user.bu).join('+') || '不限'}`, 'xlsx');
  res.setHeader('Content-Disposition', 'attachment; filename="contacts.xlsx"');
  res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  res.send(buf);
});

// ── 拜訪記錄 CRUD ────────────────────────────────────────
app.get('/api/visits', requireAuth, (req, res) => {
  const data = db.load();
  const role = req.session.user.role;
  const _auth = loadAuth();
  let filtered = [];
  if (role !== 'secretary') {
    const owners = getViewableOwners(req, 'visits');
    const items = (data.visits || []).filter(v => owners.includes(v.owner) && !v.deleted);
    filtered = filterByBu(req, items);
    // tecopm: 拜訪本身無 company 欄位，要從 contactId join contacts 取公司名再用 group 過濾
    filtered = filterByViewGroup(req, filtered, (v, d) => {
      const c = (d.contacts || []).find(c => c.id === v.contactId);
      return c?.company || v.company || '';
    });
  }
  // ⭐ KA 跨部門共享：其他部門（+秘書）看得到 KA 公司的拜訪記錄；同部門不加
  mergeKaVisible(filtered, req, data, _auth, data.visits || [], 'visits');
  res.json(filtered);
});

app.post('/api/visits', requireAuth, (req, res) => {
  const owner = req.session.user.username;
  const buCheck = resolveItemBuOnCreate(req, req.body.bu);
  if (buCheck.error) return res.status(400).json({ error: buCheck.error });
  const data = db.load();
  if (!data.visits) data.visits = [];
  // ⭐ 商機日報：拜訪可綁定商機(oppId)。若綁的是 KA 跨部門商機 → 須為建立者或「已確認接手者」
  const oppId = String(req.body.oppId || '').trim();
  let _notifyOppOwner = '';
  if (oppId) {
    const opp = (data.opportunities || []).find(o => o.id === oppId);
    if (!opp) return res.status(404).json({ error: '找不到此商機' });
    if (opp.owner !== owner) {
      const auth = loadAuth();
      if (!viewerCanCrossDeptOpp(req, data, auth, opp)) {
        return res.status(403).json({ error: '無權針對此商機填寫日報' });
      }
      if (!isKaConfirmed(opp, owner)) {
        return res.status(403).json({ error: '請先「確認接手」此商機，才能填寫商機日報' });
      }
      _notifyOppOwner = opp.owner;   // 跨部門協作者寫日報 → 通知建立者
    }
  }
  // 集團範圍角色：拜訪對象所屬公司須在自己的集團內（公司由該聯絡人推得）
  if (GROUP_SCOPED_ROLES.includes(req.session.user.role)) {
    const _ct = (data.contacts || []).find(c => c.id === (req.body.contactId || ''));
    const gScopeV = checkGroupScopeWrite(req, _ct ? _ct.company : req.body.company);
    if (gScopeV.error) return res.status(403).json({ error: gScopeV.error });
  }
  const visit = {
    id: uuidv4(),
    owner,
    bu: buCheck.bu,
    contactId:   req.body.contactId   || '',
    contactName: req.body.contactName || '',
    visitDate:   req.body.visitDate   || '',
    visitType:   req.body.visitType   || '親訪',
    topic:       req.body.topic       || '',
    content:     req.body.content     || '',
    nextAction:  req.body.nextAction  || '',
    oppId:       oppId,
    createdAt:   new Date().toISOString()
  };
  data.visits.push(visit);
  db.save(data);
  writeLog('CREATE_VISIT', owner, visit.contactName || visit.id,
    `${visit.visitType} ${visit.visitDate} 主題:${visit.topic}`, req);
  // 商機日報 → 通知建立者（協作者填的）
  if (_notifyOppOwner) {
    const auth = loadAuth();
    const meName = userLabel(auth.users.find(u => u.username === owner), owner);
    try {
      pushNotification(_notifyOppOwner, 'ka_opp_report', '⭐ KA 商機新增日報',
        `${meName} 針對你的 KA 商機填了一筆日報：${visit.topic || visit.content || visit.visitType}`, oppId);
    } catch {}
  }
  res.status(201).json(visit);
});

app.put('/api/visits/:id', requireAuth, (req, res) => {
  const owner = req.session.user.username;
  const data = db.load();
  if (!data.visits) data.visits = [];
  const idx = data.visits.findIndex(v => v.id === req.params.id && v.owner === owner);
  if (idx === -1) return res.status(404).json({ error: '找不到此記錄' });
  if (req.body.bu !== undefined) {
    const buCheck = resolveItemBuOnUpdate(req, req.body.bu);
    if (buCheck.error) return res.status(400).json({ error: buCheck.error });
    req.body.bu = buCheck.bu;
  }
  data.visits[idx] = { ...data.visits[idx], ...pickFields(req.body, VISIT_FIELDS), id: req.params.id, owner };
  db.save(data);
  writeLog('UPDATE_VISIT', owner, data.visits[idx].contactName || req.params.id,
    `${data.visits[idx].visitType} ${data.visits[idx].visitDate}`, req);
  res.json(data.visits[idx]);
});

app.delete('/api/visits/:id', requireAuth, (req, res) => {
  const owner = req.session.user.username;
  const data = db.load();
  if (!data.visits) return res.json({ success: true });
  const v = data.visits.find(v => v.id === req.params.id && v.owner === owner);
  if (!v) return res.json({ success: true });
  v.deleted   = true;
  v.deletedAt = new Date().toISOString();
  v.deletedBy = owner;
  db.save(data);
  writeLog('DELETE_VISIT', owner, v.contactName || req.params.id,
    `${v.visitType} ${v.visitDate}`, req);
  res.json({ success: true });
});

// ── 主管業績達成率總覽 ───────────────────────────────────
app.get('/api/manager/achievement', requireAuth, (req, res) => {
  const { role, username } = req.session.user;
  if (!['manager1', 'manager2', 'admin', 'executive', 'secretary'].includes(role)) {
    return res.status(403).json({ error: '權限不足' });
  }
  const year = parseInt(req.query.year) || new Date().getFullYear();
  const auth = loadAuth();
  const data = db.load();
  const viewableUsernames = getViewableOwners(req, 'opportunities');

  // 只列業務 & 二級主管（依角色過濾顯示範圍）
  const salesUsers = auth.users.filter(u => viewableUsernames.includes(u.username));

  const yearStart = new Date(year, 0, 1);
  const yearEnd   = new Date(year, 11, 31, 23, 59, 59);

  // 唯讀掛名主管（pureSupervisor，例：Kane）：本身不背業績，業績達成率一律由部屬即時彙總，
  // 其名下若有殘留的鏡射目標/實績記錄一律不計，避免上層主管加總時重複疊加。
  const pureSupervisors = new Set(auth.users.filter(x => x.pureSupervisor).map(x => x.username));

  // 建構一筆 row。一級主管與唯讀掛名主管是「部屬加總」，其餘（含二級主管）一律顯示本人業績，
  // 底下的人各自有節點，要看整條線的總和由樹狀層級呈現即可。
  function buildRow(u) {
    const effRole = u.role;
    const uBus = normalizeBu(u.bu);

    // 一級主管、或唯讀掛名主管：彙總整棵子樹（含二級主管底下的業務）
    const isPure  = pureSupervisors.has(u.username);
    const rollsUp = effRole === 'manager1' || isPure;
    // 子樹（不含自己），並排除所有 pureSupervisor 自身記錄，避免祖先重複疊加
    const uSubordinates = rollsUp
      ? collectSubtree(u, auth.users).filter(name => !pureSupervisors.has(name))
      : [];

    // 目標：依角色決定加總範圍
    let targetAmount;
    if (rollsUp) {
      targetAmount = (data.targets || [])
        .filter(t => t.year === year && uSubordinates.includes(t.owner))
        .reduce((s, t) => s + (parseFloat(t.amount) || 0), 0) || null;
    } else {
      // 二級主管與業務一律只算本人（部屬各自有節點，整條線的總和由樹狀層級呈現）
      const t = (data.targets || []).find(t2 => t2.owner === u.username && t2.year === year);
      targetAmount = t ? parseFloat(t.amount) || 0 : null;
    }
    const target = targetAmount !== null ? { amount: targetAmount } : null;

    // 此列要統計的 owner 範圍：
    //  一級主管＝本人＋子樹；唯讀掛名主管＝只有子樹（自己的鏡射記錄不計）；其餘＝本人
    const rowOwners = rollsUp
      ? (isPure ? [...uSubordinates] : [u.username, ...uSubordinates])
      : [u.username];

    const myOpps = (data.opportunities || []).filter(o => {
      if (!rowOwners.includes(o.owner)) return false;
      if (!uBus.length) return true;
      const itemBu = inferItemBu(o, auth);
      return !itemBu || uBus.includes(itemBu);
    });

    // 實際達成：只算 Debbie 手動輸入的金額（actuals），不再 fallback 自動加總 Won
    let achieved = 0;
    const monthlyBudgetsData = data.monthlyBudgets || [];
    rowOwners.forEach(owner => {
      const ownerBus = normalizeBu(auth.users.find(uu => uu.username === owner)?.bu);
      const ownerPrimaryBu = ownerBus[0] || null;
      // 手動認列只計入 owner 主 BU；非主 BU 的 viewer 不算
      const countsManual = !uBus.length || (ownerPrimaryBu && uBus.includes(ownerPrimaryBu));
      if (!countsManual) return;
      const budRec = monthlyBudgetsData.find(b => b.owner === owner && b.year === year);
      if (!budRec || !budRec.actuals) return;
      for (let m = 1; m <= 12; m++) {
        const v = budRec.actuals[m - 1];
        if (v !== null && v !== undefined) achieved += v;
      }
    });

    const pipeline = myOpps
      .filter(o => !['Won','D'].includes(o.stage))
      .reduce((s, o) => s + (parseFloat(o.amount) || 0), 0);

    const wonCount = myOpps.filter(o => o.stage === 'Won' && isKpiCounting(o) && (() => {
      const d = new Date(o.achievedDate || o.updatedAt || o.createdAt);
      return d >= yearStart && d <= yearEnd;
    })()).length;

    const targetAmt = target ? (parseFloat(target.amount) || 0) : 0;
    const rate = targetAmt > 0 ? Math.round(achieved / targetAmt * 100) : null;

    // viewMode 只影響「是否為部屬加總」：一級主管與唯讀掛名主管是加總，其餘二級主管顯示本人業績。
    // rowKey 則以角色決定錨點——主管一律用 :team，部屬的 parentRowKey 才有固定對象可指。
    const viewMode = (effRole === 'manager1' || isPure) ? 'team' : 'individual';
    const rowKey   = (effRole === 'manager1' || effRole === 'manager2')
      ? `${u.username}:team` : `${u.username}:individual`;
    return {
      username:    u.username,
      displayName: userLabel(u),
      role:        effRole,
      actualRole:  u.role,        // 原始角色（給前端參考；不影響顯示）
      viewMode,                   // 'team' = 部屬加總（一級主管或唯讀掛名主管），'individual' = 本人業績
      pureSupervisor: isPure,     // 前端季度加總用：唯讀掛名主管自身季度目標不計
      rowKey,
      target:      targetAmt,
      achieved,
      pipeline,
      wonCount,
      rate,
    };
  }

  // 只有業務階層的角色會進組織樹；秘書 / admin / 行銷 / 集團PM 不背業績，不畫節點
  const TREE_ROLES = ['manager1', 'manager2', 'user'];
  // 每人一個節點（二級主管不再一拆二；他的業績就是本人業績，部屬另有自己的節點）
  const rows = salesUsers.flatMap(u => TREE_ROLES.includes(u.role) ? [buildRow(u)] : []);

  // ── 計算 parentRowKey（組織樹層級）─────────────────────────
  // 有設定 supervisor → 直接掛在該主管的 team row 底下
  // 未設定 → 沿用舊的同 BU 推斷（manager2 找 manager1；user 找 manager2、無則 manager1）
  const findMgrTeamKey = (uBus, role) => {
    const m = auth.users.find(x =>
      x.role === role &&
      normalizeBu(x.bu).some(b => uBus.includes(b))
    );
    return m ? `${m.username}:team` : null;
  };
  rows.forEach(r => {
    const u = auth.users.find(x => x.username === r.username);
    if (!u) { r.parentRowKey = null; return; }
    const uBus = normalizeBu(u.bu);
    if (u.role === 'manager1') {
      r.parentRowKey = u.supervisor ? `${u.supervisor}:team` : null;
    } else if (u.supervisor) {
      r.parentRowKey = `${u.supervisor}:team`;    // 有設定主管一律以此為準
    } else if (u.role === 'manager2') {
      r.parentRowKey = findMgrTeamKey(uBus, 'manager1');
    } else if (u.role === 'user') {
      r.parentRowKey = findMgrTeamKey(uBus, 'manager2') || findMgrTeamKey(uBus, 'manager1');
    } else {
      r.parentRowKey = null;
    }
  });

  // 按達成率降冪，未設目標排最後
  rows.sort((a, b) => {
    if (a.rate === null && b.rate === null) return b.achieved - a.achieved;
    if (a.rate === null) return 1;
    if (b.rate === null) return -1;
    return b.rate - a.rate;
  });

  res.json({ year, rows });
});

// ── 主管幫特定業務設定年度目標 ──────────────────────────
app.put('/api/manager/target/:username', requireAuth, (req, res) => {
  const { role } = req.session.user;
  if (!['manager1', 'manager2', 'admin', 'executive', 'secretary'].includes(role)) {
    return res.status(403).json({ error: '權限不足' });
  }
  const targetUsername = req.params.username;
  const viewable = getViewableOwners(req, 'opportunities');
  if (!viewable.includes(targetUsername)) {
    return res.status(403).json({ error: '無權限編輯此業務目標' });
  }
  const year   = parseInt(req.body.year);
  const amount = parseFloat(req.body.amount);
  if (!year || isNaN(amount) || amount < 0) {
    return res.status(400).json({ error: '請輸入正確的年度與金額' });
  }
  const data = db.load();
  if (!data.targets) data.targets = [];
  const existing = data.targets.find(t => t.year === year && t.owner === targetUsername);
  if (existing) {
    existing.amount = amount;
    existing.updatedAt = new Date().toISOString();
    existing.setByManager = req.session.user.username;
  } else {
    data.targets.push({
      id: require('crypto').randomUUID(),
      owner: targetUsername, year, amount,
      createdAt: new Date().toISOString(),
      setByManager: req.session.user.username,
    });
  }
  db.save(data);
  res.json({ success: true, username: targetUsername, year, amount });
});

// ── 年度目標 CRUD ────────────────────────────────────────
app.get('/api/targets', requireAuth, (req, res) => {
  const data = db.load();
  const role = req.session.user.role;
  if (role === 'secretary') return res.json([]);
  const owners = getViewableOwners(req, 'targets');
  res.json((data.targets || []).filter(t => owners.includes(t.owner)));
});

app.post('/api/targets', requireAuth, (req, res) => {
  const owner = req.session.user.username;
  const data = db.load();
  if (!data.targets) data.targets = [];
  const year = parseInt(req.body.year);
  const amount = parseFloat(req.body.amount) || 0;
  const existing = data.targets.find(t => t.year === year && t.owner === owner);
  if (existing) {
    existing.amount = amount;
    existing.updatedAt = new Date().toISOString();
    db.save(data);
    writeLog('SET_TARGET', owner, owner, `${year} 年目標更新為 ${amount}`, req);
    return res.json(existing);
  }
  const target = { id: uuidv4(), owner, year, amount, createdAt: new Date().toISOString() };
  data.targets.push(target);
  db.save(data);
  writeLog('SET_TARGET', owner, owner, `${year} 年目標 ${amount}`, req);
  res.status(201).json(target);
});

// ── 季度配比設定 ─────────────────────────────────────────
// GET  /api/settings/quarter-ratios          → { "2026":[20,30,30,20], ... }
// PUT  /api/settings/quarter-ratios          → body { year, ratios:[q1,q2,q3,q4] }
app.get('/api/settings/quarter-ratios', requireAuth, (req, res) => {
  const data = db.load();
  res.json((data.settings && data.settings.quarterRatios) || {});
});

app.put('/api/settings/quarter-ratios', requireAdmin, (req, res) => {
  const { year, ratios } = req.body;
  const y = parseInt(year);
  if (!y || !Array.isArray(ratios) || ratios.length !== 4) {
    return res.status(400).json({ error: '格式錯誤：需提供 year 與 ratios[4]' });
  }
  const data = db.load();
  if (!data.settings) data.settings = {};
  if (!data.settings.quarterRatios) data.settings.quarterRatios = {};
  data.settings.quarterRatios[y] = ratios.map(v => parseFloat(v) || 0);
  db.save(data);
  writeLog('SET_QUARTER_RATIO', req.session.user.username, String(y),
    `Q1~Q4目標金額: ${ratios.join('/')}`, req);
  res.json({ success: true, year: y, ratios: data.settings.quarterRatios[y] });
});

// ── 個人季度配比 ─────────────────────────────────────────
// GET /api/settings/user-quarter-ratios
// PUT /api/settings/user-quarter-ratios  body { username, year, ratios:[4] }
app.get('/api/settings/user-quarter-ratios', requireAuth, (req, res) => {
  const data = db.load();
  const role = req.session.user.role;
  const username = req.session.user.username;
  const all = (data.settings && data.settings.userQuarterRatios) || {};
  // admin/executive：全部；manager1/secretary：只給同 BU 的；其他：只給自己
  if (CROSS_BU_ROLES.includes(role)) return res.json(all);
  if (role === 'manager1' || role === 'secretary') {
    const owners = new Set(getViewableOwners(req, 'opportunities'));
    const filtered = {};
    Object.entries(all).forEach(([u, v]) => { if (owners.has(u)) filtered[u] = v; });
    return res.json(filtered);
  }
  return res.json(all[username] ? { [username]: all[username] } : {});
});

app.put('/api/settings/user-quarter-ratios', requireAuth, (req, res) => {
  const role = req.session.user.role;
  if (!['admin', 'secretary'].includes(role)) {
    return res.status(403).json({ error: '無設定權限' });
  }
  const { username, year, ratios, clearPersonal } = req.body;
  const y = parseInt(year);
  if (!username || !y) {
    return res.status(400).json({ error: '格式錯誤：需提供 username, year' });
  }
  if (role === 'secretary') {
    const viewable = getViewableOwners(req, 'opportunities');
    if (!viewable.includes(username)) {
      return res.status(403).json({ error: '無權限設定此業務的季度目標（不在你的 BU 管轄範圍）' });
    }
  }
  const data = db.load();
  if (!data.settings) data.settings = {};
  if (!data.settings.userQuarterRatios) data.settings.userQuarterRatios = {};

  // 清除個人配比（回到全域預設）
  if (clearPersonal) {
    if (data.settings.userQuarterRatios[username]) {
      delete data.settings.userQuarterRatios[username][y];
      if (Object.keys(data.settings.userQuarterRatios[username]).length === 0) {
        delete data.settings.userQuarterRatios[username];
      }
    }
    db.save(data);
    writeLog('CLEAR_USER_QR', req.session.user.username, username, `清除 ${y}年個人配比`, req);
    return res.json({ success: true, cleared: true });
  }

  if (!Array.isArray(ratios) || ratios.length !== 4) {
    return res.status(400).json({ error: '格式錯誤：需提供 ratios[4]' });
  }
  if (!data.settings.userQuarterRatios[username]) data.settings.userQuarterRatios[username] = {};
  data.settings.userQuarterRatios[username][y] = ratios.map(v => parseFloat(v) || 0);
  db.save(data);
  writeLog('SET_USER_QR', req.session.user.username, username,
    `${y}年個人季度目標: ${ratios.join('/')}`, req);
  res.json({ success: true });
});

// GET  /api/settings/opr-range → { min:1.1, max:1.2 }
// PUT  /api/settings/opr-range → body { min, max }
app.get('/api/settings/opr-range', requireAuth, (req, res) => {
  const data = db.load();
  res.json((data.settings && data.settings.oprRange) || { min: 1.1, max: 1.2 });
});

app.put('/api/settings/opr-range', requireAdmin, (req, res) => {
  const min = parseFloat(req.body.min);
  const max = parseFloat(req.body.max);
  if (isNaN(min) || isNaN(max) || min <= 0 || max <= min) {
    return res.status(400).json({ error: '格式錯誤：min/max 需為正數且 min < max' });
  }
  const data = db.load();
  if (!data.settings) data.settings = {};
  data.settings.oprRange = { min, max };
  db.save(data);
  writeLog('SET_OPR_RANGE', req.session.user.username, '-', `OPR範圍: ${min}~${max}`, req);
  res.json({ success: true, min, max });
});

// ── 月度業績預算 ──────────────────────────────────────────
// GET /api/monthly-budget — 依可見範圍過濾（含 BU 隔離）
app.get('/api/monthly-budget', requireAuth, (req, res) => {
  const data = db.load();
  const budgets = data.monthlyBudgets || [];
  const owners = getViewableOwners(req, 'opportunities');
  res.json(budgets.filter(b => owners.includes(b.owner)));
});

// GET /api/pure-supervisors — 唯讀掛名主管 username 清單（供前端 dashboard/execDash 各彙總統一排除鏡射記錄）
app.get('/api/pure-supervisors', requireAuth, (req, res) => {
  const auth = loadAuth();
  res.json(auth.users.filter(u => u.pureSupervisor).map(u => u.username));
});

// PUT /api/monthly-budget — manager/admin 設定某業務某年的 12 月預算
app.put('/api/monthly-budget', requireAuth, (req, res) => {
  const role = req.session.user.role;
  if (!['admin', 'manager1', 'manager2', 'executive', 'secretary'].includes(role)) {
    return res.status(403).json({ error: '無設定權限' });
  }
  const { username, year, months, grossMargin } = req.body;
  if (!username || !year || !Array.isArray(months) || months.length !== 12) {
    return res.status(400).json({ error: '參數錯誤：需提供 username, year, months[12]' });
  }
  // BU 隔離：manager1/manager2 只能改同 BU 同管轄範圍的人
  const viewable = getViewableOwners(req, 'opportunities');
  if (!viewable.includes(username)) {
    return res.status(403).json({ error: '無權限設定此業務的月度預算（不在你的 BU 管轄範圍）' });
  }
  const data = db.load();
  if (!data.monthlyBudgets) data.monthlyBudgets = [];
  const y = parseInt(year);
  const idx = data.monthlyBudgets.findIndex(b => b.owner === username && b.year === y);
  const now = new Date().toISOString();
  const existing = idx >= 0 ? data.monthlyBudgets[idx] : {};
  const record = {
    id: existing.id || uuidv4(),
    owner: username,
    year: y,
    months: months.map(v => parseFloat(v) || 0),
    grossMargin: Array.isArray(grossMargin) && grossMargin.length === 12
      ? grossMargin.map(v => parseFloat(v) || 0)
      : (existing.grossMargin || Array(12).fill(0)),
    actuals: existing.actuals || null,
    grossMarginActuals: existing.grossMarginActuals || null,
    createdAt: existing.createdAt || now,
    updatedAt: now,
    setBy: req.session.user.username
  };
  if (idx >= 0) data.monthlyBudgets[idx] = record;
  else data.monthlyBudgets.push(record);
  db.save(data);
  writeLog('SET_MONTHLY_BUDGET', req.session.user.username, username, `月度預算 ${y}年`, req);
  res.json({ success: true, record });
});

// PUT /api/monthly-budget/actuals — admin/secretary 手動輸入每月認列實際值
app.put('/api/monthly-budget/actuals', requireAuth, (req, res) => {
  const role = req.session.user.role;
  if (!['admin', 'secretary', 'executive'].includes(role)) {
    return res.status(403).json({ error: '僅 admin / 秘書 / 董總可設定認列值' });
  }
  const { username, year, actuals, grossMarginActuals } = req.body;
  if (!username || !year || !Array.isArray(actuals) || actuals.length !== 12) {
    return res.status(400).json({ error: '參數錯誤：需提供 username, year, actuals[12]' });
  }
  // BU 隔離：secretary 只能設定同 BU 範圍內的人；admin / executive 跨 BU
  const viewable = getViewableOwners(req, 'opportunities');
  if (!viewable.includes(username)) {
    return res.status(403).json({ error: '無權限設定此業務的認列值（不在你的 BU 管轄範圍）' });
  }
  const data = db.load();
  if (!data.monthlyBudgets) data.monthlyBudgets = [];
  const y = parseInt(year);
  let idx = data.monthlyBudgets.findIndex(b => b.owner === username && b.year === y);
  if (idx < 0) {
    // 尚無預算記錄時自動建立空預算
    const now = new Date().toISOString();
    data.monthlyBudgets.push({ id: uuidv4(), owner: username, year: y,
      months: Array(12).fill(0), grossMargin: Array(12).fill(0),
      createdAt: now, updatedAt: now, setBy: req.session.user.username });
    idx = data.monthlyBudgets.length - 1;
  }
  const parseActuals = arr => arr.map(v =>
    (v === null || v === '' || v === undefined) ? null : parseFloat(v)
  );
  data.monthlyBudgets[idx].actuals = parseActuals(actuals);
  if (Array.isArray(grossMarginActuals) && grossMarginActuals.length === 12) {
    data.monthlyBudgets[idx].grossMarginActuals = parseActuals(grossMarginActuals);
  }
  data.monthlyBudgets[idx].updatedAt = new Date().toISOString();
  db.save(data);
  writeLog('SET_MONTHLY_ACTUALS', req.session.user.username, username, `月度認列 ${y}年`, req);
  res.json({ success: true });
});

// ── 商機 CRUD ────────────────────────────────────────────
app.get('/api/opportunities', requireAuth, (req, res) => {
  const data = db.load();
  const _auth = loadAuth();
  const owners = getViewableOwners(req, 'opportunities');
  const items = (data.opportunities || []).filter(o => owners.includes(o.owner));
  let filtered = filterByBu(req, items);
  filtered = filterByViewGroup(req, filtered, o => o.company);    // tecopm: 限定 group memberCompanies
  // ⭐ KA 跨部門共享：該商機「類別」部門看得到 KA 公司的商機（類別≠建立者部門時）
  mergeKaVisible(filtered, req, data, _auth, data.opportunities || [], 'opportunities');
  // 標記跨部門 KA 商機（給前端顯示「確認接手 / 填商機日報」）
  const _me = req.session.user.username;
  const _kaSet = kaCompanySet(data);
  if (_kaSet.size) {
    filtered = filtered.map(o => {
      if (!_kaSet.has((o.company || '').trim()) || !viewerCanCrossDeptOpp(req, data, _auth, o)) return o;
      const ownerU = (_auth.users || []).find(u => u.username === o.owner);
      return { ...o, _kaShared: true, _kaConfirmed: isKaConfirmed(o, _me), ownerDisplayName: userLabel(ownerU, o.owner) };
    });
  }
  // 連結的報價單數（報價單 q.oppId）：算一次對照表；沒有連結的商機不多任何鍵（舊資料外形不變）
  const _qc = quoteOppLink.countByOpp(data);
  // linkedQuoteCount＝算數的（沒失效的）張數；linkedQuoteInvalid＝失效的張數（只在有時才出現）
  if (_qc.size) filtered = filtered.map(o => { const c = _qc.get(o.id); if (!c) return o; const r = { ...o }; if (c.live) r.linkedQuoteCount = c.live; if (c.invalid) r.linkedQuoteInvalid = c.invalid; return r; });
  res.json(filtered);
});

// ── 商機必須綁定一張「存在且操作者看得到」的名片（OPP_REQUIRE_CONTACT=0 關閉，預設開）──
// 可視判斷與 GET /api/contacts 共用 visibleContactsOf（含 KA 跨部門共享、BU、集團範圍；秘書只剩 KA 共享）。
function oppRequireContactOn() { const v = String(process.env.OPP_REQUIRE_CONTACT == null ? '' : process.env.OPP_REQUIRE_CONTACT).trim().toLowerCase(); return !(v === '0' || v === 'off' || v === 'false'); }
// 名片公司與商機公司是否「寬鬆一致」（normalizeCompanyLoose：去空白／大小寫／公司後綴／標點）。任一邊為空、或正規化後為空 → 不比對（視為一致）
function oppContactCompanyMismatch(contact, company) {
  const a = normalizeCompanyForOpp(company), b = normalizeCompanyForOpp(contact && contact.company);
  return !!(a && b && a !== b);
}
// 商機↔名片公司比對專用（不動 normalizeCompanyLoose：它另有 8 處呼叫，行為不可變）：NFKC（全形→半形、全形括號→半形）＋臺→台，再套 normalizeCompanyLoose
function normalizeCompanyForOpp(s) { return normalizeCompanyLoose(String(s == null ? '' : s).normalize('NFKC').replace(/臺/g, '台')); }
const OPP_CONTACT_MISMATCH = { status: 400, code: 'OPP_CONTACT_COMPANY_MISMATCH', error: '選擇的聯絡人所屬公司與商機的公司不一致，請重新選擇聯絡人或修正公司名稱' };
// 回傳 { error, status, code } 或 { cid, contact }（cid 為 trim 後的字串，呼叫端要存這個值）。company＝這張商機（修改後）的公司名，空白則不比對
function checkOppContact(req, data, contactId, company) {
  if (contactId != null && typeof contactId !== 'string') return { status: 400, code: 'OPP_CONTACT_INVALID', error: '聯絡人欄位格式不正確（須為單一名片 ID）' };
  const cid = typeof contactId === 'string' ? contactId.trim() : '';
  if (!cid) return { status: 400, code: 'OPP_CONTACT_REQUIRED', error: '請先選擇聯絡人（商機必須綁定一張名片；若還沒有名片，請先建立名片）' };
  const c = (data.contacts || []).find(x => x && x.id === cid && !x.deleted);
  if (!c) return { status: 400, code: 'OPP_CONTACT_NOT_FOUND', error: '選擇的聯絡人不存在或已刪除，請重新選擇' };
  if (!visibleContactsOf(req, data, loadAuth(), [c]).length) return { status: 403, code: 'OPP_CONTACT_FORBIDDEN', error: '無權限使用此聯絡人建立商機' };
  if (oppContactCompanyMismatch(c, company)) return OPP_CONTACT_MISMATCH;
  return { cid, contact: c };
}

app.post('/api/opportunities', requireAuth, (req, res) => {
  const owner = req.session.user.username;
  const buCheck = resolveItemBuOnCreate(req, req.body.bu);
  if (buCheck.error) return res.status(400).json({ error: buCheck.error });
  const gScope = checkGroupScopeWrite(req, req.body.company);   // 集團範圍角色：公司須在自己的集團內
  if (gScope.error) return res.status(403).json({ error: gScope.error });
  // 正常表單建立一律要求預計簽約日（新建 stage 固定為 C，不涉 Won 豁免）
  if (!String(req.body.expectedDate || '').trim()) {
    return res.status(400).json({ error: '請填寫預計簽約日' });
  }
  const data = db.load();
  if (!data.opportunities) data.opportunities = [];
  let _postContact = null;   // OPP_REQUIRE_CONTACT 開時：{ cid(trim 後), contact }
  if (oppRequireContactOn()) {
    const _rc = checkOppContact(req, data, req.body.contactId, String(req.body.company == null ? '' : req.body.company).trim());
    if (_rc.error) return res.status(_rc.status).json({ error: _rc.error, code: _rc.code });
    _postContact = _rc;
  }
  const _dl = checkOppDealId(data, req.body.product, req.body.dealId);   // 商品要求 Deal ID 卻沒填 → 400（前端另有檢查，這裡是強制）
  if (_dl.error) return res.status(_dl.status).json({ error: _dl.error, code: _dl.code });
  const opp = {
    id: uuidv4(),
    owner,
    bu: buCheck.bu,
    contactId:       _postContact ? _postContact.cid : (req.body.contactId || ''),   // 開關開：存 trim 後的字串
    contactName:     req.body.contactName     || '',
    company:         req.body.company         || (_postContact ? (_postContact.contact.company || '') : ''),   // 開關開且沒帶公司：由名片帶入
    category:        req.body.category        || '',
    product:         req.body.product         || '',
    amount:          req.body.amount          || '',
    expectedDate:    req.body.expectedDate    || '',
    description:     req.body.description     || '',
    grossMarginRate: req.body.grossMarginRate || '',
    stage:           'C',
    visitId:         req.body.visitId         || '',
    ...(_dl.dealId ? { dealId: _dl.dealId } : {}),   // 沒有值就不多一個鍵（舊資料外形不變）
    createdAt:       new Date().toISOString()
  };
  data.opportunities.push(opp);
  if (opp.expectedDate) {
    if (!data.opportunityDateChanges) data.opportunityDateChanges = [];
    data.opportunityDateChanges.push({
      dealId: opp.id, dealValue: parseFloat(opp.amount) || 0,
      oldDate: null, newDate: opp.expectedDate,
      changedAt: new Date().toISOString(), owner: opp.owner
    });
  }
  db.save(data);
  writeLog('CREATE_OPP', owner, opp.company || opp.contactName,
    `${opp.product} 階段:C 金額:${opp.amount}${opp.dealId ? ' DealID:' + opp.dealId : ''}`, req);
  // ⭐ KA 公司 + 跨部門商機（類別部門≠建立者部門）→ 通知該類別部門的業務+主管（pushNotification 自帶 load/save，於 db.save 後呼叫）
  const _kaNotified = notifyKaCrossDeptOpp(req, data, opp, owner);
  res.status(201).json({ ...opp, kaNotified: _kaNotified });
});

// ⭐ KA 跨部門「確認接手」：該商機所屬部門的跨部門業務確認後，才能寫商機日報。不能取消。
//    通知：商機建立者 + 確認者的部門主管。
app.post('/api/opportunities/:id/ka-confirm', requireAuth, (req, res) => {
  const data = db.load();
  const auth = loadAuth();
  const opp = (data.opportunities || []).find(o => o.id === req.params.id);
  if (!opp) return res.status(404).json({ error: '找不到此商機' });
  if (!viewerCanCrossDeptOpp(req, data, auth, opp)) {
    return res.status(403).json({ error: '只有該商機所屬部門的跨部門業務可確認接手' });
  }
  const me = req.session.user.username;
  if (!Array.isArray(opp.kaParticipants)) opp.kaParticipants = [];
  if (isKaConfirmed(opp, me)) {
    return res.json({ success: true, already: true, kaParticipants: opp.kaParticipants });
  }
  const meUser = (auth.users || []).find(u => u.username === me) || {};
  const myBu = (getMyBus(req) || [])[0] || '';
  const meName = userLabel(meUser, me);
  opp.kaParticipants.push({ user: me, displayName: meName, bu: myBu, confirmedAt: new Date().toISOString() });
  db.save(data);
  writeLog('KA_OPP_CONFIRM', me, opp.company, `確認接手 KA 商機（${opp.category}）`, req);
  // 通知建立者 + 確認者的部門主管（pushNotification 自帶 load/save，於 db.save 後）
  const title = '⭐ KA 商機已被接手';
  const body = `${meName}（${myBu}）已確認接手 KA「${opp.company}」的 ${opp.category} 商機，將協同經營。`;
  try { pushNotification(opp.owner, 'ka_opp_confirmed', title, body, opp.id); } catch {}
  (auth.users || [])
    .filter(u => u.username !== me && u.active !== false && ['manager1', 'manager2'].includes(u.role) && normalizeBu(u.bu).includes(myBu))
    .forEach(u => { try { pushNotification(u.username, 'ka_opp_confirmed', title, body, opp.id); } catch {} });
  res.json({ success: true, kaParticipants: opp.kaParticipants });
});

app.put('/api/opportunities/:id', requireAuth, (req, res) => {
  const { username, role } = req.session.user;
  const data = db.load();
  if (!data.opportunities) data.opportunities = [];
  // 一般業務只能改自己的；主管/admin 可改其可查看範圍內的商機（owner 不變）。
  // 集團業務例外：看得到 viewOwnerScope 那位業務的商機，但只能改自己與部屬的
  // → 故此處用「可編輯範圍」而非「可檢視範圍」。
  const editable = getEditableOwners(req);
  const idx = data.opportunities.findIndex(o =>
    o.id === req.params.id && editable.includes(o.owner)
  );
  if (idx === -1) return res.status(404).json({ error: '找不到此商機' });
  // 集團範圍角色：連改動的對象也必須落在自己的集團內（PUT 原本完全沒有集團檢查）
  const gScopeU = checkGroupScopeWrite(req, req.body.company !== undefined ? req.body.company : data.opportunities[idx].company);
  if (gScopeU.error) return res.status(403).json({ error: gScopeU.error });
  // 已有報價單連結到這筆商機時，不可改公司（報價單的客戶以商機為準；要換客戶請另建商機）。階段（含轉 Won）、金額等其他欄位不受影響
  if (req.body.company !== undefined && String(req.body.company || '').trim() !== String(data.opportunities[idx].company || '').trim()) {
    const _lq = quoteOppLink.linkedQuotes(data, req.params.id);
    if (_lq.length) return res.status(409).json({ error: `已有 ${_lq.length} 張報價單連結到這筆商機，不能更改公司；要換客戶請另外建立新的商機`, code: 'OPP_COMPANY_LOCKED', linkedQuoteCount: _lq.length });
  }
  const owner = data.opportunities[idx].owner; // 保留原始 owner
  const oldStage = data.opportunities[idx].stage;
  const _oldCid = String(data.opportunities[idx].contactId || '');   // 成交後改綁名片要轉新名片
  const oldAmount = parseFloat(data.opportunities[idx].amount) || 0;
  const oldExpectedDate = data.opportunities[idx].expectedDate || null;
  // BU 更新驗證
  if (req.body.bu !== undefined) {
    const buCheck = resolveItemBuOnUpdate(req, req.body.bu);
    if (buCheck.error) return res.status(400).json({ error: buCheck.error });
    req.body.bu = buCheck.bu;
  }
  // 業務類型 enum 驗證（空字串視為清除回自動分類）
  if (req.body.businessType !== undefined &&
      !['new','recurring','expansion','', null].includes(req.body.businessType)) {
    return res.status(400).json({ error: 'businessType 值無效（須為 new/recurring/expansion 或空白）' });
  }
  if (req.body.businessType === '') req.body.businessType = null;
  // 表單編輯若動到預計簽約日、清成空、且非 Won → 擋（拖曳等不帶 expectedDate 的偏更新不受影響）
  if (req.body.expectedDate !== undefined && !String(req.body.expectedDate || '').trim()) {
    const effStage = req.body.stage !== undefined ? req.body.stage : data.opportunities[idx].stage;
    if (effStage !== 'Won') return res.status(400).json({ error: '請填寫預計簽約日' });
  }
  // Deal ID：只有這次請求帶了 product 或 dealId（＝表單送出）才檢查；看板拖曳／階段快速變更只送 {stage}，不受影響。
  // 舊商機沒有 dealId 不追溯——只在「表單編輯且商品需要」時要求補填。
  // 聯絡人綁定：只在「本次請求明確改 contactId」且新值與現有值不同時檢查（不可清空、不可指向不存在／看不到的名片）；舊的無名片商機照常編輯其他欄位
  // 另外：contactId 一律 trim 後存入；非字串（陣列／物件／數字）→ 400；改了 contactId 或改了公司時，名片公司要與商機公司寬鬆一致（舊資料原樣送回不檢查）
  if (oppRequireContactOn()) {
    const _cur = data.opportunities[idx];
    const _rawC = req.body.contactId;
    if (_rawC !== undefined && _rawC !== null && typeof _rawC !== 'string') return res.status(400).json({ error: '聯絡人欄位格式不正確（須為單一名片 ID）', code: 'OPP_CONTACT_INVALID' });
    const _curCid = String(_cur.contactId || '');
    const _newCid = _rawC === undefined ? _curCid : String(_rawC || '').trim();
    const _effCompany = String(req.body.company !== undefined ? (req.body.company == null ? '' : req.body.company) : (_cur.company || '')).trim();
    const _cidChanged = _newCid !== _curCid;
    const _companyChanged = req.body.company !== undefined && _effCompany !== String(_cur.company || '').trim();
    if (_companyChanged && !_effCompany && _newCid) return res.status(400).json({ error: '已綁定聯絡人的商機不可把公司名稱清空', code: 'OPP_COMPANY_REQUIRED' });   // 防「先清空公司再改綁別家名片」繞過一致性檢查
    if (_cidChanged) {
      const _rc = checkOppContact(req, data, _newCid, _effCompany);
      if (_rc.error) return res.status(_rc.status).json({ error: _rc.error, code: _rc.code });
      if (!_effCompany && _rc.contact && _rc.contact.company) req.body.company = _rc.contact.company;   // 綁定時商機公司是空的 → 用名片公司補上
    } else if (_companyChanged && _newCid) {
      const _ec = (data.contacts || []).find(x => x && x.id === _newCid && !x.deleted);
      if (_ec && oppContactCompanyMismatch(_ec, _effCompany)) return res.status(OPP_CONTACT_MISMATCH.status).json({ error: OPP_CONTACT_MISMATCH.error, code: OPP_CONTACT_MISMATCH.code });
    }
    if (_rawC !== undefined) req.body.contactId = _newCid;
  }
  const oldDealId = data.opportunities[idx].dealId || '';
  if (req.body.product !== undefined || req.body.dealId !== undefined) {
    const _dl = checkOppDealId(data,
      req.body.product !== undefined ? req.body.product : data.opportunities[idx].product,
      req.body.dealId !== undefined ? req.body.dealId : oldDealId, oldDealId);
    if (_dl.error) return res.status(_dl.status).json({ error: _dl.error, code: _dl.code });
    if (req.body.dealId !== undefined) req.body.dealId = _dl.dealId;   // 存正規化後的值（去控制字元／前後空白）
  }
  // 成交納管（MA_TRACKING=1）：階段變 Won 的檢查一律在這裡做（看板拖曳、表單、表格、直接打 API 都走這支）。缺服務期間 → 400 TERM_REQUIRED，且在任何資料變更之前回應（無副作用）。
  let _maPlan = null, _maUnwon = false;
  if (MA.enabled() && typeof req.body.stage === 'string') {
    if (req.body.stage === 'Won' && oldStage !== 'Won') {
      const _pl = MA.planWon(data, { id: req.params.id, product: req.body.product !== undefined ? req.body.product : data.opportunities[idx].product }, req.body);
      if (!_pl.ok) return res.status(_pl.status).json({ error: _pl.message, code: _pl.code });
      if (_pl.track) _maPlan = _pl;
    } else if (oldStage === 'Won' && req.body.stage !== 'Won') _maUnwon = true;
  }
  data.opportunities[idx] = { ...data.opportunities[idx], ...pickFields(req.body, OPP_FIELDS), id: req.params.id, owner };
  if (data.opportunities[idx].dealId === '') delete data.opportunities[idx].dealId;   // 清空＝移除鍵
  const newStage = data.opportunities[idx].stage;
  // 記錄預計簽約日變動歷史
  const newExpectedDate = data.opportunities[idx].expectedDate || null;
  if (newExpectedDate && oldExpectedDate !== newExpectedDate) {
    if (!data.opportunityDateChanges) data.opportunityDateChanges = [];
    data.opportunityDateChanges.push({
      dealId: req.params.id, dealValue: parseFloat(data.opportunities[idx].amount) || 0,
      oldDate: oldExpectedDate, newDate: newExpectedDate,
      changedAt: new Date().toISOString(), owner
    });
  }
  // 記錄階段變動歷史（含金額快照）
  const newAmount = parseFloat(data.opportunities[idx].amount) || 0;
  if (oldStage && newStage && oldStage !== newStage) {
    if (!data.opportunities[idx].stageHistory) data.opportunities[idx].stageHistory = [];
    data.opportunities[idx].stageHistory.push({
      from: oldStage, to: newStage,
      amountFrom: oldAmount, amountTo: newAmount,
      date: new Date().toISOString(),
      changedBy: owner
    });
  }
  // 記錄金額變動歷史（獨立於 stage 變動，只要金額有改就記）
  if (oldAmount !== newAmount) {
    if (!data.opportunityAmountChanges) data.opportunityAmountChanges = [];
    data.opportunityAmountChanges.push({
      dealId: req.params.id,
      oldAmount, newAmount,
      changedAt: new Date().toISOString(),
      owner
    });
  }
  // 成交（非 Won → Won）自動把綁定名片轉為客戶；系統自動行為，不看名片 owner。已是客戶不重寫（冪等）、Won 回退不降級。
  const _newCidSaved = String(data.opportunities[idx].contactId || '');
  const _won = (WONC.enabled() && newStage === 'Won' && (oldStage !== 'Won' || (_newCidSaved && _newCidSaved !== _oldCid))) ? WONC.convertForWonOpp(data, data.opportunities[idx]) : null;   // 非 Won→Won，或已是 Won 但改綁了別張名片（舊名片不降級）
  // 成交納管：建立／重開納管項與任務卡，或在離開 Won 時取消／作廢（與商機更新同一次 db.save）
  let _maRes = null, _maUn = null;
  if (_maPlan) _maRes = MA.applyWon(data, data.opportunities[idx], _maPlan, { by: username, nowIso: new Date().toISOString() });
  else if (_maUnwon) _maUn = MA.applyUnwon(data, req.params.id, { by: username, nowIso: new Date().toISOString() }, 'STAGE_REVERTED');
  db.save(data);
  if (_won) logWonAutoCustomer(req, username, data.opportunities[idx], _won);
  const stageDetail = oldStage !== newStage ? ` 階段:${oldStage}→${newStage}` : ` 階段:${newStage}`;
  const newDealId = data.opportunities[idx].dealId || '';
  const dealDetail = oldDealId !== newDealId ? ` DealID:${oldDealId || '（空）'}→${newDealId || '（空）'}` : '';   // Deal ID 變更要留稽核
  writeLog('UPDATE_OPP', username, data.opportunities[idx].company || data.opportunities[idx].contactName,
    `${data.opportunities[idx].product}${stageDetail}${dealDetail}`, req);
  if (_maRes) MAR.afterWon(req, data.opportunities[idx], _maRes, username);
  if (_maUn) MAR.afterUnwon(req, data.opportunities[idx], _maUn, 'STAGE_REVERTED', username);
  // 有納管動作才多回 ma 區塊（前端據此提示「已建立任務卡」）；沒有就與以前相同
  if ((_maRes && (_maRes.items.length || _maRes.task)) || (_maUn && (_maUn.cancelledTasks.length || _maUn.voidedItems.length))) {
    return res.json({ ...data.opportunities[idx], ma: { items: _maRes ? _maRes.items.length : 0, createdItems: _maRes ? _maRes.createdItems.length : 0, taskId: _maRes && _maRes.task ? _maRes.task.id : '', taskAction: _maRes ? _maRes.taskAction : '', cancelledTasks: _maUn ? _maUn.cancelledTasks.length : 0, voidedItems: _maUn ? _maUn.voidedItems.length : 0 } });
  }
  res.json(data.opportunities[idx]);
});

// ── Pipeline 月度變動報表 ─────────────────────────────────
app.get('/api/pipeline-date-changes', requireAuth, (req, res) => {
  const { role } = req.session.user;
  if (!['admin', 'manager1', 'secretary', 'executive'].includes(role)) {
    return res.status(403).json({ error: '無此頁面權限' });
  }
  const year = parseInt(req.query.year) || new Date().getFullYear();
  const data = db.load();
  const viewable = new Set(getViewableOwners(req, 'opportunities'));
  const changes = (data.opportunityDateChanges || []).filter(c => viewable.has(c.owner));

  const months = Array.from({ length: 12 }, (_, i) => {
    const m = i + 1;
    const pfx = `${year}-${String(m).padStart(2, '0')}`;

    // 補進：newDate 落在此月，且 oldDate 不在此月（或 oldDate 為 null）
    const inflow = changes
      .filter(c => c.newDate && c.newDate.startsWith(pfx) &&
                   (c.oldDate === null || !c.oldDate.startsWith(pfx)))
      .reduce((s, c) => s + (c.dealValue || 0), 0);

    // 退後：oldDate 落在此月，且 newDate 比 oldDate 更晚（且不在同月）
    const outflow = changes
      .filter(c => c.oldDate && c.oldDate.startsWith(pfx) &&
                   c.newDate && c.newDate > c.oldDate &&
                   !c.newDate.startsWith(pfx))
      .reduce((s, c) => s + (c.dealValue || 0), 0);

    return { month: m, label: `${m}月`, inflow, outflow, diff: inflow - outflow };
  });

  res.json({ year, months });
});

// ── 商機動態報表 ──────────────────────────────────────────
// 從低到高排列：D(靜止) → C(Pipeline) → B(Upside) → A(Commit) → Won
const STAGE_ORDER = ['D','C','B','A','Won'];
const STAGE_LABEL = { D:'D｜靜止中', C:'C｜Pipeline', B:'B｜Upside', A:'A｜Commit', Won:'🏆 Won' };
app.get('/api/pipeline-report', requireAuth, (req, res) => {
  const { from, to, owner: ownerFilter } = req.query;
  const now = new Date();
  // 未帶 from/to 時預設「台北當月」（前端一律帶參數；Vercel 為 UTC，若用 server 本地月界會差 8 小時）
  const _tpMonth = pipelineDateWarning.taipeiMonthRange(now);
  const fromDate = from ? new Date(from) : _tpMonth.from;
  const toDate   = to   ? new Date(to)   : _tpMonth.to;
  const allOwners = getViewableOwners(req, 'opportunities');
  // 若前端指定了特定業務且在可視範圍內，就篩選該業務
  const owners = (ownerFilter && allOwners.includes(ownerFilter)) ? [ownerFilter] : allOwners;
  const data   = db.load();
  const auth   = loadAuth();
  // 建立業務人員選單（顯示名稱），只有多人可選時才有意義
  const ownerOptions = allOwners.length > 1
    ? allOwners.map(u => {
        const usr = auth.users.find(x => x.username === u);
        return { username: u, displayName: userLabel(usr, u) };
      })
    : [];
  const opps   = filterByBu(req, (data.opportunities || []).filter(o => owners.includes(o.owner)));
  const lostAll= filterByBu(req, (data.lostOpportunities || []).filter(o => owners.includes(o.owner)));

  // 當前各階段漏斗（排除成交，成交單獨計算）
  const funnel = STAGE_ORDER.map(stage => {
    const list = opps.filter(o => o.stage === stage);
    return {
      stage,
      label: STAGE_LABEL[stage] || stage,
      count: list.length,
      amount: list.reduce((s,o) => s+(parseFloat(o.amount)||0), 0),
      deals: list.map(o=>({id:o.id,company:o.company,product:o.product,amount:parseFloat(o.amount)||0,owner:o.owner}))
    };
  });

  // 期間新增
  const newDeals = opps.filter(o => { const d=new Date(o.createdAt); return d>=fromDate&&d<=toDate; });

  // 期間流失
  const lostDeals = lostAll.filter(o => { const d=new Date(o.deletedAt); return d>=fromDate&&d<=toDate; });

  // ── 預先準備：owner set、opp 索引、期間內金額變動 by dealId ──
  // 必須在 promoted/demoted forEach 之前定義，避免 TDZ
  const ownerSet = new Set(owners);
  const oppById  = new Map(opps.map(o => [o.id, o]));
  const amtByDeal = {};
  (data.opportunityAmountChanges || []).forEach(c => {
    if (!ownerSet.has(c.owner)) return;
    if (!oppById.has(c.dealId)) return;
    const d = new Date(c.changedAt);
    if (d < fromDate || d > toDate) return;
    if (!amtByDeal[c.dealId]) amtByDeal[c.dealId] = [];
    amtByDeal[c.dealId].push(c);
  });
  Object.keys(amtByDeal).forEach(k => {
    amtByDeal[k].sort((a, b) => new Date(a.changedAt) - new Date(b.changedAt));
  });

  // 期間階段晉升 / 退後
  // 同一商機同一天若多次調整，只保留「淨移動」（當天第一筆 from → 最後一筆 to）
  const promoted=[], demoted=[];
  opps.forEach(o => {
    // 篩出期間內的歷史，按時間升冪排序
    const inRange = (o.stageHistory||[])
      .filter(h => { const d=new Date(h.date); return d>=fromDate&&d<=toDate; })
      .sort((a,b)=>new Date(a.date)-new Date(b.date));

    if (!inRange.length) return;

    // 以「日曆天 YYYY-MM-DD」為 key 分組
    const byDay = {};
    inRange.forEach(h => {
      const dayKey = h.date.slice(0,10);
      if (!byDay[dayKey]) byDay[dayKey] = [];
      byDay[dayKey].push(h);
    });

    // 每天取淨移動：第一筆的 from → 最後一筆的 to
    Object.entries(byDay).forEach(([day, entries]) => {
      const netFrom = entries[0].from;
      const netTo   = entries[entries.length-1].to;
      if (netFrom === netTo) return;   // 來回抵銷，略過
      const fi = STAGE_ORDER.indexOf(netFrom);
      const ti = STAGE_ORDER.indexOf(netTo);
      if (fi === -1 || ti === -1) return;
      // 金額快照：優先用「期間內金額變動歷史」（涵蓋 stage 沒同時改的情況），
      // fallback 到 stageHistory snapshot（舊版邏輯、僅 stage 變動瞬間記錄）
      let amountFrom = entries[0].amountFrom;
      let amountTo   = entries[entries.length-1].amountTo;
      const amtList = amtByDeal[o.id];
      if (amtList && amtList.length > 0) {
        amountFrom = amtList[0].oldAmount;
        amountTo   = amtList[amtList.length - 1].newAmount;
      }
      const item = {
        id:      o.id, company: o.company, product: o.product,
        amount:  parseFloat(o.amount)||0,
        amountFrom: amountFrom != null ? amountFrom : null,
        amountTo:   amountTo   != null ? amountTo   : null,
        from:    netFrom, to: netTo,
        date:    entries[entries.length-1].date,   // 使用當天最後操作時間
        owner:   o.owner
      };
      if (ti > fi) promoted.push(item);
      else          demoted.push(item);
    });
  });

  // 期間預計簽約日調整：篩出 changedAt 在 [from, to] 且 owner 可見的紀錄
  // 同一商機同期內若多次調整，合併為「期初 oldDate → 期末 newDate」（避免重複呈現）
  // ownerSet / oppById 已在前面宣告
  const allDC = (data.opportunityDateChanges || []).filter(c => {
    if (!ownerSet.has(c.owner)) return false;
    if (!oppById.has(c.dealId)) return false;
    const d = new Date(c.changedAt);
    return d >= fromDate && d <= toDate;
  });
  // 依 dealId 分組、按 changedAt 升冪
  const dcByDeal = {};
  allDC.forEach(c => {
    if (!dcByDeal[c.dealId]) dcByDeal[c.dealId] = [];
    dcByDeal[c.dealId].push(c);
  });
  // 全歷史（不受 from/to 限制）依 dealId 分組，供累計延後計算
  const fullDCByDeal = {};
  (data.opportunityDateChanges || []).forEach(c => {
    if (!oppById.has(c.dealId)) return;
    (fullDCByDeal[c.dealId] = fullDCByDeal[c.dealId] || []).push(c);
  });
  const dateChanges = [];
  Object.entries(dcByDeal).forEach(([dealId, list]) => {
    list.sort((a, b) => new Date(a.changedAt) - new Date(b.changedAt));
    const first = list[0];
    const last  = list[list.length - 1];
    if (first.oldDate === last.newDate) return; // 來回抵銷
    const opp = oppById.get(dealId);
    if (!opp) return;
    const oldD = first.oldDate || null;
    const newD = last.newDate || null;
    // 跳過「首次設定 + 立刻取消」這種雜訊
    if (!oldD && !newD) return;
    // 計算天數差（首次設定時為 null）
    let daysDiff = null;
    if (oldD && newD) {
      daysDiff = Math.round((new Date(newD) - new Date(oldD)) / 86400000);
    }
    // 反覆延後警示：用該商機「全歷史」的日期異動（不侷限本期）
    const warn = pipelineDateWarning.evaluate(opp, fullDCByDeal[dealId], now);
    dateChanges.push({
      id:      dealId,
      company: opp.company,
      product: opp.product,
      amount:  parseFloat(opp.amount) || 0,
      stage:   opp.stage,
      oldDate: oldD,
      newDate: newD,
      daysDiff,
      changedAt: last.changedAt,
      owner:    opp.owner,
      postponeCount: warn.postponeCount,
      postponeDays:  warn.postponeDays,
      stageDays:     warn.stageDays,
      repeated:      warn.repeated
    });
  });
  // 排序：反覆延後優先 → 累計延後天數大 → 本期延後天數大 → 最近異動在前
  dateChanges.sort(pipelineDateWarning.compareEntries);
  const postponedCount = dateChanges.filter(c => c.daysDiff != null && c.daysDiff > 0).length;
  const repeatedCount  = dateChanges.filter(c => c.repeated).length;
  const advancedCount  = dateChanges.filter(c => c.daysDiff != null && c.daysDiff < 0).length;

  // 獨立「金額調整」：純改金額沒 stage 變動的（已在 promoted/demoted 顯示的不重複）
  const promotedIds = new Set(promoted.map(p => p.id));
  const demotedIds  = new Set(demoted.map(d => d.id));
  const amountChanges = [];
  Object.entries(amtByDeal).forEach(([dealId, list]) => {
    if (promotedIds.has(dealId) || demotedIds.has(dealId)) return;
    const first = list[0];
    const last  = list[list.length - 1];
    if (first.oldAmount === last.newAmount) return; // 來回抵銷
    const opp = oppById.get(dealId);
    if (!opp) return;
    amountChanges.push({
      id:      dealId,
      company: opp.company,
      product: opp.product,
      stage:   opp.stage,
      amount:  parseFloat(opp.amount) || 0,
      amountFrom: first.oldAmount,
      amountTo:   last.newAmount,
      diff:       (last.newAmount || 0) - (first.oldAmount || 0),
      changedAt:  last.changedAt,
      owner:      opp.owner
    });
  });
  amountChanges.sort((a, b) => {
    if (a.diff !== b.diff) return a.diff - b.diff; // 減幅大（負數小）在前
    return (b.changedAt || '').localeCompare(a.changedAt || '');
  });

  const sum = arr => arr.reduce((s,o)=>s+(parseFloat(o.amount)||0),0);
  res.json({
    period: { from: fromDate.toISOString(), to: toDate.toISOString() },
    ownerOptions,
    funnel,
    newDeals:   newDeals.map(o=>({id:o.id,company:o.company,product:o.product,amount:parseFloat(o.amount)||0,stage:o.stage,owner:o.owner,createdAt:o.createdAt})),
    lostDeals:  lostDeals.map(o=>({id:o.id,company:o.company,product:o.product,amount:parseFloat(o.amount)||0,stage:o.stage,deleteReason:o.deleteReason,deletedAt:o.deletedAt,owner:o.owner})),
    promoted, demoted,
    dateChanges,
    repeatRule: pipelineDateWarning.getRules(),
    amountChanges,
    summary: {
      totalPipeline: sum(opps.filter(o=>o.stage!=='Won'&&o.stage!=='D')),
      totalCount:    opps.filter(o=>o.stage!=='Won'&&o.stage!=='D').length,
      newAmount:  sum(newDeals), newCount: newDeals.length,
      lostAmount: sum(lostDeals), lostCount: lostDeals.length,
      promotedAmount: sum(promoted), promotedCount: promoted.length,
      demotedAmount:  sum(demoted),  demotedCount: demoted.length,
      dateChangeCount: dateChanges.length,
      postponedCount, advancedCount, repeatedCount,
      amountChangeCount: amountChanges.length,
    }
  });
});

// 刪除商機的權限：商機 owner 本人、其上級主管（可編輯範圍＝與 PUT 商機一致）、管理員（任何 owner，含已停用／已改角色／已不存在的帳號）。
// 秘書（全程唯讀）、行銷、集團PM、會計／財務主管不可刪（即使是自己名下的舊商機）。
const OPP_DELETE_ROLES = ['user', 'manager1', 'manager2', 'executive', 'admin', 'groupsales'];
function canDeleteOpp(req, opp) {
  const { username, role } = req.session.user;
  if (!OPP_DELETE_ROLES.includes(role)) return false;
  if (role === 'admin') return true;
  if (opp.owner === username) return true;
  return getEditableOwners(req).includes(opp.owner);
}

app.delete('/api/opportunities/:id', requireAuth, (req, res) => {
  const owner = req.session.user.username;   // 實際操作者（稽核／deletedBy 用）；商機歸屬一律以 opp.owner 為準
  const { deleteReason } = req.body || {};
  // 防呆：選「其他」為刪除原因時必須補充說明（deleteReason 格式為「類別：說明」）
  const _rCat  = String(deleteReason || '').split('：')[0].trim();
  const _rNote = String(deleteReason || '').split('：').slice(1).join('：').trim();
  if (_rCat === '其他' && !_rNote) {
    return res.status(400).json({ error: '選擇「其他」為刪除原因時，請補充說明' });
  }
  const data = db.load();
  if (!data.opportunities) return res.json({ success: true });
  const opp = data.opportunities.find(o => o.id === req.params.id);
  if (!opp) return res.status(404).json({ error: '找不到此商機' });
  if (!canDeleteOpp(req, opp)) return res.status(403).json({ error: '您沒有刪除此商機的權限' });
  // 保存到 lostOpportunities 供事後分析
  if (!data.lostOpportunities) data.lostOpportunities = [];
  data.lostOpportunities.push({
    ...opp,
    deleteReason: deleteReason || '',
    deletedAt: new Date().toISOString(),
    deletedBy: owner,
    deletedByName: req.session.user.displayName || owner
  });
  data.opportunities = data.opportunities.filter(o => o !== opp);
  // 連結到這筆商機的報價單同時失效（草稿／被退回／簽核中／已核准都一樣；簽核中的待簽關卡一併關閉）。與商機搬進流失清單在同一次 db.save。
  // 中途丟例外就把已動到的報價單還原、連商機一起不刪（不留下一半）。
  const _linked = quoteOppLink.linkedQuotes(data, opp.id);
  const _bak = JSON.stringify(_linked);
  let _inv = [];
  try {
    _inv = quoteOppLink.invalidateForOpp(data, opp, owner, new Date().toISOString());
  } catch (e) {
    const orig = JSON.parse(_bak);
    _linked.forEach((q, i) => { Object.keys(q).forEach(k => delete q[k]); Object.assign(q, orig[i]); });
    data.opportunities.push(opp); data.lostOpportunities.pop();
    console.error('[opp void cascade]', e);
    return res.status(500).json({ error: '商機作廢時處理連結的報價單失敗，商機未刪除，請重試', code: 'OPP_VOID_CASCADE_FAILED' });
  }
  const _maDel = MA.enabled() ? MA.applyUnwon(data, opp.id, { by: owner, nowIso: new Date().toISOString() }, 'OPP_DELETED') : null;   // 成交納管：商機刪除 → 任務卡取消、納管項作廢（可還原）
  db.save(data);
  if (_maDel) MAR.afterUnwon(req, opp, _maDel, 'OPP_DELETED', owner);
  writeLog('DELETE_OPP', owner, opp.company || opp.contactName,
    `${opp.product} 原因:${deleteReason || '未說明'}${_inv.length ? '｜連結報價單 ' + _inv.length + ' 張同時失效（' + _inv.map(x => x.q.quoteNo || '草稿').slice(0, 10).join('、') + '）' : ''}`, req);
  // 站內通知報價單擁有者（pushNotification 自帶 load/save，必須在 db.save 之後）
  _inv.forEach(({ q }) => {
    try { pushNotification(q.owner, 'quote_voided', '⚠️ 報價單已失效：' + (q.quoteNo || '草稿'), '連結的商機「' + (opp.company || '') + ' ' + (opp.product || '') + '」已作廢，這張報價單同時失效（唯讀；簽核中的已關閉）。商機若還原，報價單會恢復。', q.id); } catch (e) { /* 通知失敗不影響作廢 */ }
  });
  res.json({ success: true, invalidatedQuotes: _inv.length });
});

// ── 取得流失商機（主管 / 管理員）─────────────────────────────
app.get('/api/lost-opportunities', requireAuth, (req, res) => {
  const data = db.load();
  const owners = new Set(getViewableOwners(req, 'opportunities'));
  let list = (data.lostOpportunities || []).filter(o => owners.has(o.owner));
  list = filterByBu(req, list);
  list = list.sort((a, b) => (b.deletedAt || '').localeCompare(a.deletedAt || ''));
  res.json(list);
});

// ── 殭屍商機偵測 ──────────────────────────────────────────
// 規則：
//   C 級：最後聯繫距今 > 14 天（或從未聯繫）
//   B 級：最後親訪/視訊/展覽 > 24 天 OR 最後電話 > 14 天
//   A 級：任何聯繫形式距今 > 7 天
app.get('/api/zombie-opportunities', requireAuth, (req, res) => {
  const data  = db.load();
  const auth  = loadAuth();
  const owners = getViewableOwners(req, 'opportunities');
  const today  = new Date(); today.setHours(0,0,0,0);

  // contactId → company 對照表
  const contactCo = {};
  (data.contacts || []).forEach(c => { contactCo[c.id] = (c.company || '').trim(); });

  // 建立拜訪索引（依 contactId 與公司名）
  const byContact = {};   // contactId  → visit[]
  const byCompany = {};   // company    → visit[]
  (data.visits || []).filter(v => owners.includes(v.owner) && v.visitDate).forEach(v => {
    if (v.contactId) {
      (byContact[v.contactId] = byContact[v.contactId] || []).push(v);
    }
    const co = contactCo[v.contactId] || '';
    if (co) (byCompany[co] = byCompany[co] || []).push(v);
  });

  const daysSince = d => {
    if (!d) return Infinity;
    const t = new Date(d); t.setHours(0,0,0,0);
    return Math.floor((today - t) / 86400000);
  };

  const FACE_TYPES  = new Set(['親訪','視訊','展覽']);
  const PHONE_TYPES = new Set(['電話']);

  const zombies = [];

  filterByBu(req, (data.opportunities || []).filter(o => owners.includes(o.owner) && o.stage !== 'Won'))
    .forEach(o => {
      // 彙整此商機相關的所有拜訪
      const seen = new Set();
      const visits = [];
      const addV = v => { if (!seen.has(v.id)) { seen.add(v.id); visits.push(v); } };
      if (o.contactId && byContact[o.contactId]) byContact[o.contactId].forEach(addV);
      const co = (o.company || '').trim();
      if (co && byCompany[co]) byCompany[co].forEach(addV);

      // 最後各類型聯繫日期
      const lastAny   = visits.map(v=>v.visitDate).sort().reverse()[0] || null;
      const lastFace  = visits.filter(v=>FACE_TYPES.has(v.visitType)) .map(v=>v.visitDate).sort().reverse()[0] || null;
      const lastPhone = visits.filter(v=>PHONE_TYPES.has(v.visitType)).map(v=>v.visitDate).sort().reverse()[0] || null;

      const dAny   = daysSince(lastAny);
      const dFace  = daysSince(lastFace);
      const dPhone = daysSince(lastPhone);

      let isZombie = false, reasons = [], severity = 'warn';

      if (o.stage === 'C') {
        if (dAny > 14) {
          isZombie = true;
          reasons.push(lastAny ? `最後聯繫距今 ${dAny} 天（超過 14 天）` : '從未有日報記錄');
          if (dAny > 30) severity = 'danger';
        }
      } else if (o.stage === 'B') {
        if (dFace > 24) {
          isZombie = true;
          reasons.push(lastFace ? `最後拜訪距今 ${dFace} 天（超過 24 天）` : '從未有拜訪記錄');
        }
        if (dPhone > 14) {
          isZombie = true;
          reasons.push(lastPhone ? `最後電話距今 ${dPhone} 天（超過 14 天）` : '從未有電話記錄');
        }
        if (isZombie && (dFace > 48 || dPhone > 28)) severity = 'danger';
      } else if (o.stage === 'A') {
        if (dAny > 7) {
          isZombie = true;
          reasons.push(lastAny ? `最後聯繫距今 ${dAny} 天（超過 7 天）` : '從未有聯繫記錄');
          severity = 'danger';
        }
      }

      // 預期成交日逾期也算殭屍（獨立條件）
      const todayStr2 = new Date().toISOString().slice(0, 10);
      if (!isZombie && o.expectedDate && o.expectedDate < todayStr2) {
        isZombie = true;
        reasons.push(`預期成交日（${o.expectedDate}）已逾期`);
        severity = 'danger';
      }

      if (!isZombie) return;

      const overdueExpectedDate = !!(o.expectedDate && o.expectedDate < todayStr2);

      const u = auth.users.find(u => u.username === o.owner);
      zombies.push({
        id:          o.id,
        company:     o.company     || '',
        contactName: o.contactName || '',
        product:     o.product     || '',
        amount:      o.amount      || 0,
        stage:       o.stage,
        expectedDate:o.expectedDate|| '',
        createdAt:   o.createdAt   || '',
        owner:       o.owner,
        ownerName:   userLabel(u, o.owner),
        lastVisit:   lastAny,
        lastFace,
        lastPhone,
        daysSinceAny:   dAny   === Infinity ? null : dAny,
        daysSinceFace:  dFace  === Infinity ? null : dFace,
        daysSincePhone: dPhone === Infinity ? null : dPhone,
        reasons,
        severity,
        overdueExpectedDate
      });
    });

  // 排序：danger 優先 → daysSinceAny 由多到少
  zombies.sort((a,b) => {
    if (a.severity !== b.severity) return a.severity === 'danger' ? -1 : 1;
    return (b.daysSinceAny||0) - (a.daysSinceAny||0);
  });

  res.json(zombies);
});

// ── 還原誤刪商機 ──────────────────────────────────────────
app.post('/api/opportunities/restore/:id', requireAuth, (req, res) => {
  const { username, role } = req.session.user;
  const data = db.load();
  if (!data.lostOpportunities) return res.status(404).json({ error: '找不到此流失商機' });

  const idx = data.lostOpportunities.findIndex(o => o.id === req.params.id);
  if (idx === -1) return res.status(404).json({ error: '找不到此流失商機' });

  const opp = data.lostOpportunities[idx];
  // 權限：依可視範圍（已含 BU 隔離）
  const restoreOwners = new Set(getViewableOwners(req, 'opportunities'));
  if (!restoreOwners.has(opp.owner)) {
    return res.status(403).json({ error: '無權限還原此商機' });
  }

  // 還原：移除 deleted 相關欄位，設為 C 階段（或原始 stage）
  const restored = { ...opp };
  delete restored.deletedAt;
  delete restored.deleteReason;
  delete restored.deletedBy;
  delete restored.deletedByName;
  if (!restored.stage || restored.stage === '流失') restored.stage = 'C';

  if (!data.opportunities) data.opportunities = [];
  data.opportunities.push(restored);
  data.lostOpportunities.splice(idx, 1);
  // 因這筆商機作廢而失效的報價單恢復（簽核中被關閉的回到草稿，需重新送簽）
  const _rev = quoteOppLink.revalidateForOpp(data, restored, username, new Date().toISOString());
  const _maRs = MA.enabled() && restored.stage === 'Won' ? MA.applyRestore(data, restored, { by: username, nowIso: new Date().toISOString() }) : null;   // 成交納管：還原 Won 商機 → 重開作廢的納管項與任務卡
  db.save(data);
  if (_maRs && (_maRs.items.length || _maRs.task)) MAR.afterWon(req, restored, _maRs, username);
  if (_rev.length) writeLog('RESTORE_OPP_QUOTES', username, restored.company || restored.contactName, `商機還原，${_rev.length} 張報價單恢復`, req);
  _rev.forEach(q => { try { pushNotification(q.owner, 'quote_voided', '✅ 報價單已恢復：' + (q.quoteNo || '草稿'), '連結的商機已還原，這張報價單恢復可用。', q.id); } catch (e) { /* 忽略 */ } });
  res.json({ success: true, opportunity: restored, revalidatedQuotes: _rev.length });
});

// ── 銷售預測 Excel 匯出 ──────────────────────────────────
const STAGE_CONF       = { D: 10, C: 25, B: 50, A: 90, Won: 100 };
const STAGE_LABEL_EXPORT = { A: 'Commit', B: 'Upside', C: 'Pipeline', Won: 'Won' };
const FORECAST_FILTER_STAGES = ['A', 'B', 'C', 'Won'];   // 匯出可篩選的階段（D 不納入預測）

app.get('/api/forecast/export', requireAuth, (req, res) => {
  // 集團PM 不可下載 Excel（深度防禦：tecopm middleware 已用路徑白名單擋下，這裡再多一層）
  if (req.session.user.role === 'tecopm') {
    return res.status(403).json({ error: '集團PM 不可下載 Excel' });
  }
  const yr   = parseInt(req.query.year) || new Date().getFullYear();
  const data = db.load();
  const user = req.session.user;
  const auth = loadAuth();
  // session（JWT）快照不含暱稱 → 以帳號現況取暱稱>顯示名稱
  const salesPerson = userLabel((auth.users || []).find(x => x.username === user.username) || user);

  // 篩選當年度商機（依預定簽約日，依角色可視範圍）
  const forecastOwners = getViewableOwners(req, 'opportunities');
  // 畫面篩選（可選）：owner／stages／bu。只能「再縮小」可視範圍——owner 與 forecastOwners 取交集（不在可視範圍的值 → 不會多出任何資料），
  // 沒帶任何參數時 fOwners/fStages/fBu 全為空，下面的過濾條件恆為真，輸出與舊版相同。
  const _q1 = (v) => (typeof v === 'string' ? v.trim() : '');
  // owner 可重複帶（owner=a&owner=b；也收 owner[]=a 寫法），舊的單一字串呼叫照舊：最多 200 個值、單一值最多 128 字
  // （超長截斷，仍是「不會命中任何人」的值，不會變成不篩）；每個值再與 forecastOwners 取交集（只縮小）；全部無效／未帶＝不篩。
  // 直接解析原始查詢字串：Express 的 qs 在重複鍵超過 20 個時會把陣列轉成物件（舊寫法會因此整個被忽略而變成「不篩」＝匯出全部可視資料），
  // 且 owner[x]=…／巢狀物件之類的畸形鍵在這裡根本不會被當成 owner（元素一律是字串）。
  let _ownerRaw = [];
  try { const sp = new URLSearchParams(String(req.originalUrl || '').split('?')[1] || ''); _ownerRaw = sp.getAll('owner').concat(sp.getAll('owner[]')); } catch (e) { _ownerRaw = []; }
  const fOwners = new Set(_ownerRaw.slice(0, 200).map(v => v.trim().slice(0, 128)).filter(Boolean));
  const fStages = _q1(req.query.stages).split(',').map(s => s.trim()).filter(s => FORECAST_FILTER_STAGES.includes(s));
  const fBu     = _q1(req.query.bu);
  const opps = (data.opportunities || [])
    .filter(o => forecastOwners.includes(o.owner) && o.expectedDate && new Date(o.expectedDate).getFullYear() === yr && o.stage !== 'D')
    .filter(o => (!fOwners.size || fOwners.has(o.owner)) && (!fStages.length || fStages.includes(o.stage)) && (!fBu || o.category === fBu))
    .sort((a, b) => (a.expectedDate || '').localeCompare(b.expectedDate || ''));

  // 標題列
  const titleRow = ['未來商機預測'];

  // 表頭列
  const headers = [
    '客戶名稱', '銷售案名', 'BU', '預定簽約日',
    '業務人員', '把握度', '預估毛利率',
    '合約金額(NT$K)', '毛利金額(NT$K)'
  ];

  // 資料列 (amount 已是 K)
  const rows = opps.map(o => {
    const amt    = parseFloat(o.amount) || 0;
    const gm     = parseFloat(o.grossMarginRate) || 0;
    const profit = Math.round(amt * gm / 100);
    return [
      o.company      || '',
      o.product      || o.description || '',
      o.category     || '',
      o.expectedDate || '',
      userLabel(auth.users.find(u => u.username === o.owner), o.owner) || salesPerson,
      STAGE_LABEL_EXPORT[o.stage] || '',
      gm   ? gm   + '%' : '',
      amt  || '',
      profit || ''
    ];
  });

  // 合計列 (amount 已是 K)
  const totAmt    = opps.reduce((s, o) => s + (parseFloat(o.amount) || 0), 0);
  const totProfit = Math.round(opps.reduce((s, o) => {
    const a = parseFloat(o.amount) || 0;
    const g = parseFloat(o.grossMarginRate) || 0;
    return s + a * g / 100;
  }, 0));
  const totalRow = [
    `合計（${opps.length}筆）`, '', '', '', '',
    '', '',
    totAmt || '', totProfit || ''
  ];

  const wsData = [titleRow, headers, ...rows, totalRow];

  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet(wsData);

  // 欄寬
  ws['!cols'] = [
    { wch: 28 }, { wch: 30 }, { wch: 8 }, { wch: 14 },
    { wch: 12 }, { wch: 10 }, { wch: 12 }, { wch: 16 }, { wch: 16 }
  ];

  // 合併標題列 A1:I1
  ws['!merges'] = [{ s: { r: 0, c: 0 }, e: { r: 0, c: 8 } }];

  // 儲存格樣式（標題粗體大字）
  const titleCell = ws['A1'];
  if (titleCell) {
    titleCell.s = {
      font: { bold: true, sz: 16 },
      alignment: { horizontal: 'center', vertical: 'center' }
    };
  }

  const sheetName = `${yr}年`;
  XLSX.utils.book_append_sheet(wb, ws, sheetName);

  const buf = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
  const today = new Date();
  const dateStr = `${today.getFullYear()}${String(today.getMonth()+1).padStart(2,'0')}${String(today.getDate()).padStart(2,'0')}`;
  // 稽核描述限長：每個值 64 字、owner 總長 ≤ 300 字（超過加「…」）；BU 也限 64 字
  const _cut = (v, n) => (v.length > n ? v.slice(0, n) + '…' : v);
  let _ownDesc = [...fOwners].map(v => _cut(v, 64)).join('/');
  if (_ownDesc.length > 300) _ownDesc = _ownDesc.slice(0, 300) + '…';
  const _fDesc = (fOwners.size || fStages.length || fBu) ? `；篩選：${[fOwners.size && '業務=' + _ownDesc, fStages.length && '階段=' + fStages.join('/'), fBu && 'BU=' + _cut(fBu, 64)].filter(Boolean).join('、')}` : '';
  auditExport(req, 'EXPORT_FORECAST', opps.length, `${yr} 年度商機預測；依角色(${user.role})可視範圍：${forecastOwners.length} 位業務${_fDesc}`, 'xlsx');
  const fname = `${yr}%E5%B9%B4SalesPipeline_${encodeURIComponent(salesPerson || 'export')}_${dateStr}.xlsx`;
  res.setHeader('Content-Disposition', `attachment; filename*=UTF-8''${fname}`);
  res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  res.send(buf);
});

// ── 商機全量匯出（Admin）─────────────────────────────────
app.get('/api/admin/opportunities/export', requireAdmin, (req, res) => {
  const data = db.load();
  const auth = loadAuth();
  const userMap = {};
  (auth.users || []).forEach(u => { userMap[u.username] = userLabel(u); });

  const STAGE_LABELS = { A: 'Commit', B: 'Upside', C: 'Pipeline', C2: 'Pipeline', D: 'D', Won: 'Won' };

  const headers = [
    '客戶名稱', '聯絡人', '銷售案名', 'BU(category)', '預定簽約日',
    '業務帳號(owner)', '業務姓名', '把握度階段(A/B/C/Won)',
    '合約金額(K)', '預估毛利率(%)', '備註(description)',
    '建立日期', '成交日期', '歷史紀錄(Y/N)',
    '商機ID', 'SAP Deal ID'
  ];

  const rows = (data.opportunities || []).map(o => [
    o.company      || '',
    o.contactName  || '',
    o.product      || '',
    o.category     || '',
    o.expectedDate || '',
    o.owner        || '',
    userMap[o.owner] || o.owner || '',
    o.stage        || '',
    o.amount       || '',
    o.grossMarginRate || '',
    o.description  || '',
    o.createdAt    ? o.createdAt.slice(0, 10) : '',
    o.achievedDate || '',
    o.kpiExcluded  ? 'Y' : '',
    o.id           || '',
    o.dealId       || ''
  ]);

  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet([headers, ...rows]);
  ws['!cols'] = [
    { wch: 28 }, { wch: 14 }, { wch: 30 }, { wch: 10 }, { wch: 14 },
    { wch: 14 }, { wch: 12 }, { wch: 18 },
    { wch: 14 }, { wch: 14 }, { wch: 30 },
    { wch: 12 }, { wch: 12 }, { wch: 14 },
    { wch: 36 }, { wch: 22 }
  ];
  XLSX.utils.book_append_sheet(wb, ws, '商機資料');

  const buf = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
  const today = new Date();
  const dateStr = `${today.getFullYear()}${String(today.getMonth()+1).padStart(2,'0')}${String(today.getDate()).padStart(2,'0')}`;
  auditExport(req, 'EXPORT_OPPORTUNITIES', rows.length, '商機資料（管理員全量，不分業務）', 'xlsx');
  res.setHeader('Content-Disposition', `attachment; filename*=UTF-8''%E5%95%86%E6%A9%9F%E8%B3%87%E6%96%99_${dateStr}.xlsx`);
  res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  res.send(buf);
});

// ── 客戶資料匯出（Admin）────────────────────────────────
app.get('/api/admin/contacts/export', requireAdmin, (req, res) => {
  const data = db.load();
  const auth = loadAuth();
  const userMap = {};
  (auth.users || []).forEach(u => { userMap[u.username] = userLabel(u); });

  const headers = [
    '姓名', '英文名稱', '公司', '職稱', '電話', '分機', '手機', 'Email',
    '地址', '郵寄地址', '網站', '統一編號', '產業屬性', '商機分類', '使用中系統', '系統產品',
    '備註', '業務帳號(owner)', '業務姓名', '建立時間', '聯絡人ID'
  ];

  const rows = (data.contacts || []).filter(c => !c.deleted).map(c => [
    c.name        || '',
    c.nameEn      || '',
    c.company     || '',
    c.title       || '',
    c.phone       || '',
    c.ext         || '',
    c.mobile      || '',
    c.email       || '',
    c.address     || '',
    c.mailingAddress || '',
    c.website     || '',
    c.taxId       || '',
    c.industry    || '',
    c.opportunityStage || '',
    c.systemVendor || '',
    c.systemProduct || '',
    c.note        || '',
    c.owner       || '',
    userMap[c.owner] || c.owner || '',
    c.createdAt   ? c.createdAt.slice(0, 10) : '',
    c.id          || ''
  ]);

  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet([headers, ...rows]);
  ws['!cols'] = [
    { wch: 14 }, { wch: 18 }, { wch: 26 }, { wch: 14 },
    { wch: 14 }, { wch: 8  }, { wch: 14 }, { wch: 28 },
    { wch: 30 }, { wch: 30 }, { wch: 24 }, { wch: 12 }, { wch: 14 },
    { wch: 12 }, { wch: 16 }, { wch: 16 },
    { wch: 30 }, { wch: 14 }, { wch: 12 }, { wch: 12 }, { wch: 36 }
  ];
  XLSX.utils.book_append_sheet(wb, ws, '客戶資料');

  const buf = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
  const today = new Date();
  const dateStr = `${today.getFullYear()}${String(today.getMonth()+1).padStart(2,'0')}${String(today.getDate()).padStart(2,'0')}`;
  auditExport(req, 'EXPORT_CONTACTS_ADMIN', rows.length, '客戶/聯絡人資料（管理員全量，不分業務，未刪除者）', 'xlsx');
  res.setHeader('Content-Disposition', `attachment; filename*=UTF-8''%E5%AE%A2%E6%88%B6%E8%B3%87%E6%96%99_${dateStr}.xlsx`);
  res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  res.send(buf);
});

// ── 客戶資料批次匯入（Admin）────────────────────────────
app.post('/api/admin/contacts/import', requireAdmin,
  (req, res, next) => uploadImport.single('file')(req, res, next), xlsxGuard,
  async (req, res) => {
    try {
      if (!req.file) return res.status(400).json({ error: '請上傳 Excel 檔案' });

      const { defaultOwner, skipDuplicates } = req.body;

      const buf  = req.file.buffer;
      const wb   = XLSX.read(buf, { type: 'buffer' });
      const ws   = wb.Sheets[wb.SheetNames[0]];
      const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });

      if (rows.length < 2) return res.status(400).json({ error: '檔案無資料列' });

      const header = rows[0].map(h => String(h).trim());

      // 欄位 index 對應（容錯：取包含關鍵字的欄位）
      const col = k => header.findIndex(h => h.includes(k));
      const COL = {
        name:           col('姓名'),
        nameEn:         col('英文名稱'),
        company:        col('公司'),
        title:          col('職稱'),
        phone:          col('電話'),
        ext:            col('分機'),
        mobile:         col('手機'),
        email:          col('Email'),
        address:        header.findIndex(h => h.includes('地址') && !h.includes('郵寄')),
        mailingAddress: col('郵寄地址'),
        website:        col('網站'),
        taxId:          col('統一編號'),
        industry:       col('產業屬性'),
        opportunityStage: col('商機分類'),
        systemVendor:   col('使用中系統'),
        systemProduct:  col('系統產品'),
        note:           col('備註'),
        owner:          col('業務帳號'),
      };

      const auth = loadAuth();
      const usernames = new Set((auth.users || []).map(u => u.username));
      const displayToUser = {};
      (auth.users || []).forEach(u => { displayToUser[u.displayName || u.username] = u.username; });
      (auth.users || []).forEach(u => { if (u.nickname) displayToUser[u.nickname] = u.username; });   // 暱稱全站唯一：同名者可用暱稱指定

      const data = db.load();
      if (!data.contacts) data.contacts = [];
      const _companiesBefore = (data.companies || []).length;

      let imported = 0, skipped = 0;
      const errors = [];

      rows.slice(1).forEach((row, i) => {
        const rowNum = i + 2;
        if (!row.some(c => String(c).trim())) return; // 空列

        const get = idx => idx >= 0 ? String(row[idx] ?? '').trim() : '';

        const name    = get(COL.name);
        const company = get(COL.company);
        if (!name && !company) { skipped++; return; }

        // 解析 owner
        let owner = get(COL.owner);
        if (owner && !usernames.has(owner)) {
          owner = displayToUser[owner] || owner;
        }
        if (!owner || !usernames.has(owner)) {
          if (defaultOwner && usernames.has(defaultOwner)) {
            owner = defaultOwner;
          } else {
            errors.push(`第${rowNum}列：業務帳號「${owner}」不存在，請填寫或設定預設業務`);
            return;
          }
        }

        // 重複檢查（統編感知：有統編用 業務+姓名+統編，否則 業務+姓名+公司名）
        if (skipDuplicates === 'true') {
          const dup = findDuplicateContact(data, owner, name, company, get(COL.taxId));
          if (dup) { skipped++; return; }
        }

        let website = get(COL.website);
        if (website && !/^https?:\/\//i.test(website)) website = '';

        const contact = {
          id: uuidv4(), owner, createdAt: new Date().toISOString(),
          name, nameEn: get(COL.nameEn), company, title: get(COL.title),
          phone: get(COL.phone), ext: get(COL.ext), mobile: get(COL.mobile),
          email: get(COL.email), address: get(COL.address), website,
          taxId: get(COL.taxId), industry: get(COL.industry),
          opportunityStage: get(COL.opportunityStage),
          systemVendor: get(COL.systemVendor), systemProduct: get(COL.systemProduct),
          note: get(COL.note), isPrimary: false, cardImage: '',
          deleted: false
        };
        { const _ma = [...get(COL.mailingAddress)].slice(0, MAILING_MAX_LEN).join(''); if (_ma) contact.mailingAddress = _ma; }
        // 企業主檔：自動掛勾（統編沒見過則自動建立主檔）
        const _m = ensureCompanyMaster(data, contact);
        if (_m) contact.companyId = _m.id;
        data.contacts.push(contact);
        imported++;
      });

      const companiesCreated = (data.companies || []).length - _companiesBefore;
      db.save(data);
      writeLog('IMPORT_CONTACTS_ADMIN', req.session.user.username, 'admin',
        `Admin 批次匯入客戶：${imported} 筆成功，${skipped} 筆略過，${errors.length} 筆錯誤、新建主檔 ${companiesCreated} 家`, req);

      res.json({ success: true, imported, skipped, errors, companiesCreated });
    } catch (e) {
      console.error('[import-contacts]', e);
      res.status(500).json({ error: '匯入失敗：' + e.message });
    }
  }
);

// ── 商機批次匯入（Admin）─────────────────────────────────
app.post('/api/admin/opportunities/import', requireAdmin, (req, res, next) => uploadImport.single('file')(req, res, next), xlsxGuard, async (req, res) => {
  try {
    if (!req.file) return res.status(400).json({ error: '請上傳 Excel 檔案' });

    const buf  = req.file.buffer || require('fs').readFileSync(req.file.path);
    const wb   = XLSX.read(buf, { type: 'buffer' });
    const ws   = wb.Sheets[wb.SheetNames[0]];
    const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });

    if (rows.length < 2) return res.status(400).json({ error: '檔案無資料列' });

    // 找標頭列（允許第一列是標頭）
    const header = rows[0].map(h => String(h).trim());
    const COL = {
      company:      header.findIndex(h => h.includes('客戶名稱')),
      product:      header.findIndex(h => h.includes('銷售案名')),
      category:     header.findIndex(h => h.includes('BU')),
      expectedDate: header.findIndex(h => h.includes('預定簽約日')),
      owner:        header.findIndex(h => h.includes('業務帳號')),
      stage:        header.findIndex(h => h.includes('把握度')),
      amount:       header.findIndex(h => h.includes('合約金額')),
      grossMarginRate: header.findIndex(h => h.includes('毛利率')),
      description:  header.findIndex(h => h.includes('備註')),
      contactName:  header.findIndex(h => h.includes('聯絡人')),
      createdAt:    header.findIndex(h => h.includes('建立日期') || h.includes('建立時間')),
      achievedDate: header.findIndex(h => h.includes('成交日期')),
      kpiExcluded:  header.findIndex(h => h.includes('歷史紀錄')),
      dealId:       header.findIndex(h => /^(sap)?dealid(?![a-z0-9])/.test(h.replace(/\s+/g, '').toLowerCase())),   // 選填欄；匯入不強制（避免批次被擋）
    };

    const auth = loadAuth();
    const usernames = new Set((auth.users || []).map(u => u.username));
    // displayName → username 反查
    const displayToUser = {};
    (auth.users || []).forEach(u => { displayToUser[u.displayName || u.username] = u.username; });
      (auth.users || []).forEach(u => { if (u.nickname) displayToUser[u.nickname] = u.username; });   // 暱稱全站唯一：同名者可用暱稱指定

    const VALID_STAGES = new Set(['A', 'B', 'C', 'D', 'Won']);

    const data = db.load();
    if (!data.opportunities) data.opportunities = [];

    // Phase B: 建立公司 → contacts 索引（依公司名連結 contactId）
    const contactsByCompany = new Map();
    (data.contacts || []).forEach(c => {
      if (c.deleted || !c.company) return;
      const key = c.company.trim();
      if (!contactsByCompany.has(key)) contactsByCompany.set(key, []);
      contactsByCompany.get(key).push(c);
    });

    // Phase B: 日期解析 helper（Excel 序號 / ISO / YYYY-MM-DD / YYYY/MM/DD）
    const parseDate = (v) => {
      if (v === '' || v == null) return '';
      if (typeof v === 'number') {
        const ms = (v - 25569) * 86400 * 1000;
        const d = new Date(ms);
        if (!isNaN(d.getTime())) return d.toISOString().slice(0, 10);
        return '';
      }
      const s = String(v).trim();
      if (!s) return '';
      const d = new Date(s.replace(/\//g, '-'));
      if (!isNaN(d.getTime())) return d.toISOString().slice(0, 10);
      return '';
    };

    const dryRun = String(req.body?.dryRun || '') === '1';   // 預檢模式：只驗證不寫入
    let created = 0, linkedContacts = 0, createdPoolContacts = 0;
    let missingDealId = 0, invalidDealId = 0;   // 商品要求 Deal ID 但匯入列沒填（只統計，不擋）／SAP Deal ID 欄位值不合格（非 9 碼數字，丟棄該欄值）
    const errors = [];
    const unmatchedCompanies = new Map();   // 預檢：真實業務 + 公司名對不到既有名片（可能名稱不一致）
    const fieldErrors = [];                 // 欄位異常（如缺預計簽約日）→ 略過該列
    const requireContactImport = oppRequireContactOn();
    const wonOn = WONC.enabled();
    let wonConverted = 0, wonPending = 0; const wonSeen = new Set(), wonConvertedIds = [], wonPendingLogs = [];   // 匯入成交列自動轉客戶統計（稽核彙總一筆＋待人工逐筆上限 20）
    const noContactErrors = [];             // OPP_REQUIRE_CONTACT：沒有名片可綁的列（拒絕）
    // 寬鬆正規化公司名 → 既有名片原始公司名（供預檢「近似建議」，抓 股份有限公司/空白/標點差異）
    const looseCompanyToOriginal = new Map();
    (data.contacts || []).forEach(c => {
      if (c.deleted || !c.company) return;
      const loose = normalizeCompanyLoose(c.company);
      if (loose && !looseCompanyToOriginal.has(loose)) looseCompanyToOriginal.set(loose, String(c.company).trim());
    });

    // 選項 A: owner=_pool 但 contacts 找不到對應公司 → 自動建 placeholder 名片
    // 同次匯入「同公司+同聯絡人」共用一張（key 小寫去空白），避免一公司被建出多張
    const placeholderByKey = new Map();
    const ensurePoolPlaceholder = (company, contactName, createdAtISO) => {
      const key = `${company.toLowerCase()}|${(contactName || '').toLowerCase()}`;
      let p = placeholderByKey.get(key);
      if (p) return p;
      p = {
        id: uuidv4(),
        owner: POOL_USERNAME,
        name: contactName || '（未指定聯絡人）',
        nameEn: '',
        company,
        title: '',
        phone: '',
        mobile: '',
        ext: '',
        email: '',
        address: '',
        website: '',
        taxId: '',
        industry: '',
        note: '從歷史商機匯入自動建立（可由 Manager 在客戶池分配給業務）',
        bu: [],
        isPlaceholder: true,
        createdAt: createdAtISO || new Date().toISOString(),
        importedAt: new Date().toISOString(),
      };
      placeholderByKey.set(key, p);
      if (!dryRun) {
        if (!data.contacts) data.contacts = [];
        // 企業主檔：placeholder 也掛主檔（無統編 → 以公司名為鍵）
        const _pm = ensureCompanyMaster(data, p);
        if (_pm) p.companyId = _pm.id;
        data.contacts.push(p);
        // 同步進 contactsByCompany 索引，讓後續同公司其他聯絡人也能查到本次新建的
        if (!contactsByCompany.has(company)) contactsByCompany.set(company, []);
        contactsByCompany.get(company).push(p);
        // 寫名片稽核（CREATE）— 留下「placeholder 從哪來」追溯線
        try { writeContactAudit('CREATE', req, p, []); } catch {}
      }
      createdPoolContacts++;
      return p;
    };

    rows.slice(1).forEach((row, i) => {
      const rowNum = i + 2;
      if (!row.some(c => String(c).trim())) return; // 空列跳過

      const company = String(row[COL.company] ?? '').trim();
      if (!company) { errors.push(`第${rowNum}列：客戶名稱不可空白`); return; }

      // owner 解析：優先用帳號欄，找不到再用姓名欄
      let owner = String(row[COL.owner] ?? '').trim();
      if (!usernames.has(owner)) {
        const byName = displayToUser[owner];
        if (byName) owner = byName;
        else { errors.push(`第${rowNum}列：找不到業務帳號「${owner}」`); return; }
      }

      const stage = String(row[COL.stage] ?? '').trim();
      // 允許中文別名
      const stageMap = { 'Commit': 'A', 'commit': 'A', 'Upside': 'B', 'upside': 'B', 'Pipeline': 'C', 'pipeline': 'C', 'won': 'Won', '成交': 'Won' };
      const resolvedStage = VALID_STAGES.has(stage) ? stage : (stageMap[stage] || 'C');

      // 欄位異常：非 Won 的列必須有預計簽約日（Won 用成交日期歸屬、豁免）
      const parsedExpectedDate = parseDate(row[COL.expectedDate]) || String(row[COL.expectedDate] ?? '').trim();
      if (resolvedStage !== 'Won' && !parsedExpectedDate) {
        fieldErrors.push(`第${rowNum}列：缺預計簽約日（${company}）`);
        return;
      }

      // Phase B: 依公司名連結 contactId
      const contactNameInput = COL.contactName >= 0 ? String(row[COL.contactName] ?? '').trim() : '';
      let contactId = '';
      let resolvedContactName = contactNameInput;
      const candidates = contactsByCompany.get(company) || [];
      if (candidates.length > 0) {
        let match = null;
        let matchedPlaceholder = false;
        if (contactNameInput) {
          // 完全相符 name 優先：含本次新建的 placeholder（同名重用）
          match = candidates.find(c => (c.name || '').trim() === contactNameInput);
          if (match && match.isPlaceholder) matchedPlaceholder = true;
        }
        if (!match) {
          // fallback 到 primary / 任一名片，但排除本次新建的 placeholder
          // （避免「同公司不同聯絡人」被誤連到剛建的他人 placeholder）
          const real = candidates.filter(c => !c.isPlaceholder);
          match = real.find(c => c.isPrimary) || real[0] || null;
        }
        if (match) {
          contactId = match.id;
          if (!resolvedContactName) resolvedContactName = match.name || '';
          if (!matchedPlaceholder) linkedContacts++;
        }
      }

      // Phase B: 日期欄解析
      const parsedCreatedAt = COL.createdAt >= 0 ? parseDate(row[COL.createdAt]) : '';
      const parsedAchievedDate = COL.achievedDate >= 0 ? parseDate(row[COL.achievedDate]) : '';

      // 選項 A: 若 owner=_pool 且仍沒連到 contactId（contacts 內無對應公司）→ 自動建 placeholder
      if (!contactId && owner === POOL_USERNAME && company) {
        const createdAtISO = parsedCreatedAt
          ? new Date(parsedCreatedAt + 'T00:00:00.000Z').toISOString()
          : new Date().toISOString();
        const placeholder = ensurePoolPlaceholder(company, contactNameInput, createdAtISO);
        contactId = placeholder.id;
        if (!resolvedContactName) resolvedContactName = placeholder.name;
      }

      // 商機必須綁名片：對不到名片的列直接拒絕並列出原因（_pool 列上面已自動建待補名片，所以不會走到這裡）
      if (!contactId && requireContactImport) {
        noContactErrors.push(`第${rowNum}列：找不到「${company}」的名片，商機必須綁定名片，請先建立名片或修正公司名稱`);
        return;
      }
      // 預檢：真實業務 + 公司名對不到既有名片（且非 _pool 待補）→ 潛在名稱不一致
      if (!contactId && owner !== POOL_USERNAME) {
        const rec = unmatchedCompanies.get(company) || { company, rows: [], suggestion: '' };
        rec.rows.push(rowNum);
        if (!rec.suggestion) {
          const near = looseCompanyToOriginal.get(normalizeCompanyLoose(company));
          if (near && near !== company) rec.suggestion = near;
        }
        unmatchedCompanies.set(company, rec);
      }

      // Phase B: 歷史紀錄欄判定（Y/Yes/True/1/是 → kpiExcluded）
      const kpiRaw = COL.kpiExcluded >= 0 ? String(row[COL.kpiExcluded] ?? '').trim() : '';
      const isHistorical = /^(Y|y|Yes|yes|YES|TRUE|true|True|1|是)$/.test(kpiRaw);

      const _dlN = COL.dealId >= 0 ? productCatalog.normalizeDealId(row[COL.dealId]) : { ok: true, value: '' };
      if (!_dlN.ok) invalidDealId++;
      const _dealId = _dlN.ok ? _dlN.value : '';
      const opp = {
        id:             uuidv4(),
        owner,
        company,
        product:        String(row[COL.product]      ?? '').trim(),
        category:       String(row[COL.category]     ?? '').trim(),
        expectedDate:   parsedExpectedDate,
        stage:          resolvedStage,
        amount:         String(row[COL.amount]       ?? '').trim(),
        grossMarginRate:String(row[COL.grossMarginRate] ?? '').trim(),
        description:    String(row[COL.description]  ?? '').trim(),
        contactId,
        contactName:    resolvedContactName,
        visitId:        '',
        createdAt:      parsedCreatedAt ? new Date(parsedCreatedAt + 'T00:00:00.000Z').toISOString() : new Date().toISOString(),
        importedAt:     new Date().toISOString(),
        ...(parsedAchievedDate ? { achievedDate: parsedAchievedDate } : {}),
        ...(isHistorical ? { kpiExcluded: true } : {}),
        ...(_dealId ? { dealId: _dealId } : {}),
      };
      if (!_dealId && productCatalog.resolveDealIdRule(data.productCatalog, opp.product).requires) missingDealId++;
      if (!dryRun) data.opportunities.push(opp);
      created++;
      // 成交列：匯入當下就把綁定名片轉客戶（WON_AUTO_CUSTOMER 開）；沒有可轉的名片 → 計入待人工。預檢只計數不寫入
      if (wonOn && opp.stage === 'Won') {
        if (dryRun) {
          const _f = WONC.findBoundContact(data, opp);
          if (_f.contact && _f.contact.customerType !== 'customer' && !wonSeen.has(_f.contact.id)) { wonSeen.add(_f.contact.id); wonConverted++; }
          else if (!_f.contact) { wonPending++; }
        } else {
          const _r = WONC.convertForWonOpp(data, opp);
          if (_r.status === 'converted') { wonConverted++; if (wonConvertedIds.length < 50) wonConvertedIds.push(_r.contactId); }
          else if (_r.status === 'skipped') { wonPending++; if (wonPendingLogs.length < 20) wonPendingLogs.push({ opp, r: _r }); }
        }
      }
    });

    if (dryRun) {
      return res.json({
        dryRun: true,
        wouldCreate: created,                        // 可匯入筆數
        missingDealId, invalidDealId,                // 商品要求 Deal ID 卻沒填的筆數（提醒用，不擋匯入）／Deal ID 欄位值不合格被丟棄的筆數
        skipped: errors.length + fieldErrors.length + noContactErrors.length, // 會被略過（業務對不到 / 欄位異常 / 無名片可綁）
        ownerErrors: errors,                         // 業務對不到的詳細列
        fieldErrors,                                 // 欄位異常（如缺預計簽約日）
        ...(requireContactImport ? { noContactErrors } : {}),   // 無名片可綁而被拒絕的列
        ...(wonOn ? { wonAutoConverted: wonConverted, wonPending } : {}),   // 成交列：會自動轉客戶／待人工的筆數
        linkedContacts,                              // 會連到既有名片
        wouldCreatePoolPlaceholders: createdPoolContacts,  // _pool 會新建的客戶池名片
        unmatchedCompanies: [...unmatchedCompanies.values()],  // 公司名對不到既有名片（附近似建議）
      });
    }

    if (created > 0 || createdPoolContacts > 0) db.save(data);
    if (wonOn && (wonConverted || wonPending)) {
      const _who = req.session.user.username;
      writeLog('WON_AUTO_CUSTOMER_IMPORT', _who, 'import', `Excel 匯入成交列：自動轉客戶 ${wonConverted} 筆、待人工 ${wonPending} 筆${wonConvertedIds.length ? '（名片 id：' + wonConvertedIds.join(',') + (wonConverted > wonConvertedIds.length ? ' …' : '') + '）' : ''}`, req);
      wonPendingLogs.forEach(p => logWonAutoCustomer(req, _who, p.opp, p.r));
    }

    res.json({ success: true, created, linkedContacts, createdPoolContacts, errors, fieldErrors, missingDealId, invalidDealId, ...(requireContactImport ? { noContactErrors } : {}), ...(wonOn ? { wonAutoConverted: wonConverted, wonPending } : {}) });
  } catch (err) {
    console.error('[import opp]', err);
    res.status(500).json({ error: '匯入失敗：' + err.message });
  }
});

// ── 日報（拜訪記錄）匯出（Admin）────────────────────────
app.get('/api/admin/visits/export', requireAdmin, (req, res) => {
  const data = db.load();
  const auth = loadAuth();
  const userMap = {};
  (auth.users || []).forEach(u => { userMap[u.username] = userLabel(u); });

  const headers = [
    '拜訪日期', '拜訪方式', '客戶姓名', '拜訪主題', '會談內容', '下一步行動',
    '業務帳號(owner)', '業務姓名', '建立時間', '記錄ID'
  ];

  const rows = (data.visits || []).map(v => [
    v.visitDate    || '',
    v.visitType    || '',
    v.contactName  || '',
    v.topic        || '',
    v.content      || '',
    v.nextAction   || '',
    v.owner        || '',
    userMap[v.owner] || v.owner || '',
    v.createdAt    ? v.createdAt.slice(0, 10) : '',
    v.id           || ''
  ]);

  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet([headers, ...rows]);
  ws['!cols'] = [
    { wch: 12 }, { wch: 10 }, { wch: 14 }, { wch: 24 }, { wch: 40 }, { wch: 30 },
    { wch: 14 }, { wch: 12 }, { wch: 12 }, { wch: 36 }
  ];
  XLSX.utils.book_append_sheet(wb, ws, '日報記錄');

  const buf = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
  const today = new Date();
  const dateStr = `${today.getFullYear()}${String(today.getMonth()+1).padStart(2,'0')}${String(today.getDate()).padStart(2,'0')}`;
  auditExport(req, 'EXPORT_VISITS', rows.length, '拜訪/日報記錄（管理員全量，不分業務）', 'xlsx');
  res.setHeader('Content-Disposition', `attachment; filename*=UTF-8''%E6%97%A5%E5%A0%B1%E8%A8%98%E9%8C%84_${dateStr}.xlsx`);
  res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  res.send(buf);
});

// ── 日報（拜訪記錄）批次匯入（Admin）──────────────────────
app.post('/api/admin/visits/import', requireAdmin,
  (req, res, next) => uploadImport.single('file')(req, res, next), xlsxGuard,
  async (req, res) => {
    try {
      if (!req.file) return res.status(400).json({ error: '請上傳 Excel 檔案' });

      const buf  = req.file.buffer;
      const wb   = XLSX.read(buf, { type: 'buffer' });
      const ws   = wb.Sheets[wb.SheetNames[0]];
      const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
      if (rows.length < 2) return res.status(400).json({ error: '檔案無資料列' });

      const header = rows[0].map(h => String(h).trim());
      const COL = {
        visitDate:   header.findIndex(h => h.includes('拜訪日期')),
        visitType:   header.findIndex(h => h.includes('拜訪方式')),
        contactName: header.findIndex(h => h.includes('客戶姓名')),
        topic:       header.findIndex(h => h.includes('拜訪主題')),
        content:     header.findIndex(h => h.includes('會談內容')),
        nextAction:  header.findIndex(h => h.includes('下一步行動')),
        owner:       header.findIndex(h => h.includes('業務帳號')),
      };

      const auth = loadAuth();
      const usernames = new Set((auth.users || []).map(u => u.username));
      const displayToUser = {};
      (auth.users || []).forEach(u => { displayToUser[u.displayName || u.username] = u.username; });
      (auth.users || []).forEach(u => { if (u.nickname) displayToUser[u.nickname] = u.username; });   // 暱稱全站唯一：同名者可用暱稱指定

      const data = db.load();
      if (!data.visits) data.visits = [];

      let created = 0;
      const errors = [];

      rows.slice(1).forEach((row, i) => {
        const rowNum = i + 2;
        if (!row.some(c => String(c).trim())) return;

        // owner 解析
        let owner = String(row[COL.owner] ?? '').trim();
        if (!usernames.has(owner)) {
          const byName = displayToUser[owner];
          if (byName) owner = byName;
          else { errors.push(`第${rowNum}列：找不到業務帳號「${owner}」`); return; }
        }

        const visitDate = String(row[COL.visitDate] ?? '').trim();
        if (!visitDate) { errors.push(`第${rowNum}列：拜訪日期不可空白`); return; }

        const visit = {
          id:          uuidv4(),
          owner,
          contactId:   '',
          contactName: String(row[COL.contactName] ?? '').trim(),
          visitDate,
          visitType:   String(row[COL.visitType]   ?? '').trim() || '其他',
          topic:       String(row[COL.topic]        ?? '').trim(),
          content:     String(row[COL.content]      ?? '').trim(),
          nextAction:  String(row[COL.nextAction]   ?? '').trim(),
          createdAt:   new Date().toISOString(),
          importedAt:  new Date().toISOString(),
        };
        data.visits.push(visit);
        created++;
      });

      if (created > 0) db.save(data);
      res.json({ success: true, created, errors });
    } catch (err) {
      console.error('[import visits]', err);
      res.status(500).json({ error: '匯入失敗：' + err.message });
    }
  }
);

// ── 合約管理匯出（Admin）─────────────────────────────────
app.get('/api/admin/contracts/export', requireAdmin, (req, res) => {
  const data = db.load();
  const auth = loadAuth();
  const userMap = {};
  (auth.users || []).forEach(u => { userMap[u.username] = userLabel(u); });

  const headers = [
    '合約編號', '客戶名稱', '聯絡人', '產品/服務', '合約開始日', '合約結束日',
    '合約金額(K)', '業務人員', '類型', '備註',
    '業務帳號(owner)', '業務姓名', '建立時間', '合約ID'
  ];

  const rows = (data.contracts || []).map(c => [
    c.contractNo   || '',
    c.company      || '',
    c.contactName  || '',
    c.product      || '',
    c.startDate    || '',
    c.endDate      || '',
    c.amount       || '',
    c.salesPerson  || '',
    c.type         || '',
    c.note         || '',
    c.owner        || '',
    userMap[c.owner] || c.owner || '',
    c.createdAt    ? c.createdAt.slice(0, 10) : '',
    c.id           || ''
  ]);

  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet([headers, ...rows]);
  ws['!cols'] = [
    { wch: 16 }, { wch: 28 }, { wch: 14 }, { wch: 24 },
    { wch: 14 }, { wch: 14 }, { wch: 14 }, { wch: 12 },
    { wch: 10 }, { wch: 30 }, { wch: 14 }, { wch: 12 },
    { wch: 12 }, { wch: 36 }
  ];
  XLSX.utils.book_append_sheet(wb, ws, '合約資料');

  const buf = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
  const today = new Date();
  const dateStr = `${today.getFullYear()}${String(today.getMonth()+1).padStart(2,'0')}${String(today.getDate()).padStart(2,'0')}`;
  auditExport(req, 'EXPORT_CONTRACTS', rows.length, '合約資料（管理員全量，不分業務）', 'xlsx');
  res.setHeader('Content-Disposition', `attachment; filename*=UTF-8''%E5%90%88%E7%B4%84%E8%B3%87%E6%96%99_${dateStr}.xlsx`);
  res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  res.send(buf);
});

// ── 合約管理批次匯入（Admin）─────────────────────────────
app.post('/api/admin/contracts/import', requireAdmin,
  (req, res, next) => uploadImport.single('file')(req, res, next), xlsxGuard,
  async (req, res) => {
    try {
      if (!req.file) return res.status(400).json({ error: '請上傳 Excel 檔案' });

      const buf  = req.file.buffer;
      const wb   = XLSX.read(buf, { type: 'buffer' });
      const ws   = wb.Sheets[wb.SheetNames[0]];
      const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
      if (rows.length < 2) return res.status(400).json({ error: '檔案無資料列' });

      const header = rows[0].map(h => String(h).trim());
      const COL = {
        contractNo:   header.findIndex(h => h.includes('合約編號')),
        company:      header.findIndex(h => h.includes('客戶名稱')),
        contactName:  header.findIndex(h => h.includes('聯絡人')),
        product:      header.findIndex(h => h.includes('產品')),
        startDate:    header.findIndex(h => h.includes('開始日')),
        endDate:      header.findIndex(h => h.includes('結束日')),
        amount:       header.findIndex(h => h.includes('合約金額')),
        salesPerson:  header.findIndex(h => h.includes('業務人員')),
        type:         header.findIndex(h => h.includes('類型')),
        note:         header.findIndex(h => h.includes('備註')),
        owner:        header.findIndex(h => h.includes('業務帳號')),
      };

      const auth = loadAuth();
      const usernames = new Set((auth.users || []).map(u => u.username));
      const displayToUser = {};
      (auth.users || []).forEach(u => { displayToUser[u.displayName || u.username] = u.username; });
      (auth.users || []).forEach(u => { if (u.nickname) displayToUser[u.nickname] = u.username; });   // 暱稱全站唯一：同名者可用暱稱指定

      const data = db.load();
      if (!data.contracts) data.contracts = [];

      let created = 0;
      const errors = [];

      rows.slice(1).forEach((row, i) => {
        const rowNum = i + 2;
        if (!row.some(c => String(c).trim())) return;

        const company = String(row[COL.company] ?? '').trim();
        if (!company) { errors.push(`第${rowNum}列：客戶名稱不可空白`); return; }

        let owner = String(row[COL.owner] ?? '').trim();
        if (!usernames.has(owner)) {
          const byName = displayToUser[owner];
          if (byName) owner = byName;
          else { errors.push(`第${rowNum}列：找不到業務帳號「${owner}」`); return; }
        }

        const contract = {
          id:          uuidv4(),
          owner,
          contractNo:  String(row[COL.contractNo]  ?? '').trim(),
          company,
          contactName: String(row[COL.contactName] ?? '').trim(),
          product:     String(row[COL.product]      ?? '').trim(),
          startDate:   String(row[COL.startDate]    ?? '').trim(),
          endDate:     String(row[COL.endDate]      ?? '').trim(),
          amount:      String(row[COL.amount]        ?? '').trim(),
          salesPerson: String(row[COL.salesPerson]  ?? '').trim(),
          type:        String(row[COL.type]          ?? '').trim(),
          note:        String(row[COL.note]          ?? '').trim(),
          createdAt:   new Date().toISOString(),
          importedAt:  new Date().toISOString(),
        };
        data.contracts.push(contract);
        created++;
      });

      if (created > 0) db.save(data);
      res.json({ success: true, created, errors });
    } catch (err) {
      console.error('[import contracts]', err);
      res.status(500).json({ error: '匯入失敗：' + err.message });
    }
  }
);

// ── 合約管理 CRUD ─────────────────────────────────────────
app.get('/api/contracts', requireAuth, (req, res) => {
  const data = db.load();
  const role = req.session.user.role;
  if (role === 'secretary') return res.json([]);
  const owners = getViewableOwners(req, 'contracts');
  res.json((data.contracts || []).filter(c => owners.includes(c.owner) && !c.deleted));
});

app.post('/api/contracts', requireAuth, (req, res) => {
  const owner = req.session.user.username;
  const data = db.load();
  if (!data.contracts) data.contracts = [];
  const c = {
    id:           uuidv4(),
    owner,
    contractNo:   req.body.contractNo   || '',
    company:      req.body.company      || '',
    contactName:  req.body.contactName  || '',
    product:      req.body.product      || '',
    startDate:    req.body.startDate    || '',
    endDate:      req.body.endDate      || '',
    amount:       req.body.amount       || '',
    salesPerson:  req.body.salesPerson  || '',
    note:         req.body.note         || '',
    type:         req.body.type         || 'ERP_MA',
    createdAt:    new Date().toISOString()
  };
  data.contracts.push(c);
  db.save(data);
  writeLog('CREATE_CONTRACT', owner, c.company,
    `合約No:${c.contractNo} 產品:${c.product} 金額:${c.amount}`, req);
  res.status(201).json(c);
});

app.put('/api/contracts/:id', requireAuth, (req, res) => {
  const { username } = req.session.user;
  const data = db.load();
  if (!data.contracts) data.contracts = [];
  // 依可視範圍查找（已含 BU 隔離）；user 只能改自己的
  const contractOwners = new Set(getViewableOwners(req, 'contracts'));
  const idx = data.contracts.findIndex(c =>
    c.id === req.params.id && contractOwners.has(c.owner)
  );
  if (idx === -1) return res.status(404).json({ error: '找不到此合約' });
  const owner = data.contracts[idx].owner; // 保留原 owner，不讓前端改
  const _oldCn = data.contracts[idx].contractNo;
  data.contracts[idx] = { ...data.contracts[idx], ...pickFields(req.body, CONTRACT_FIELDS), id: req.params.id, owner };
  // 成交納管：由任務卡建立的合約（有 maItemId）改合約編號 → 同步回納管項並留 history（舊合約沒有 maItemId，完全不進這裡）
  if (MA.enabled() && data.contracts[idx].maItemId && data.contracts[idx].contractNo !== _oldCn) {
    (data.maItems || []).filter(it => it && it.contractId === req.params.id).forEach(it => { it.contractNo = data.contracts[idx].contractNo; it.updatedAt = new Date().toISOString(); it.history.push({ at: it.updatedAt, by: username, action: 'CONTRACT_NO_EDIT', note: '合約編號修改', from: _oldCn, to: data.contracts[idx].contractNo }); });
  }
  db.save(data);
  writeLog('UPDATE_CONTRACT', username, data.contracts[idx].company,
    `合約No:${data.contracts[idx].contractNo}`, req);
  res.json(data.contracts[idx]);
});

app.delete('/api/contracts/:id', requireAuth, (req, res) => {
  const owner = req.session.user.username;
  const data = db.load();
  if (!data.contracts) return res.json({ success: true });
  const c = data.contracts.find(c => c.id === req.params.id && c.owner === owner);
  if (!c) return res.json({ success: true });
  // 成交納管：已刪除的 SERVICE_MA 合約再刪一次 → 直接成功，不重複解除連結／重開任務卡／通知（冪等）
  if (MA.enabled() && c.maItemId && c.deleted) return res.json({ success: true });
  c.deleted   = true;
  c.deletedAt = new Date().toISOString();
  c.deletedBy = owner;
  // 成交納管：刪除由任務卡建立的合約 → 納管項解除合約連結，任務卡已完成者重開（業務可重新簽約，編號可重新使用）
  const _maCd = MA.enabled() && c.maItemId ? MA.applyContractDeleted(data, c, { by: owner, nowIso: c.deletedAt }) : null;
  db.save(data);
  writeLog('DELETE_CONTRACT', owner, c.company, `合約No:${c.contractNo}`, req);
  if (_maCd) MAR.afterContractDeleted(req, c, _maCd, owner);
  res.json({ success: true });
});

// ── 公司查詢快取 ────────────────────────────────────────
let companyCache = { twse: null, tpex: null, ts: 0 };

// ── 財務報表快取（損益表）────────────────────────────────
let finCache = { tse: {}, tpex: {}, dataYear: null, ts: 0 };

// ── Yahoo Finance crumb 快取 ─────────────────────────────
let yahooCache = { cookies: '', crumb: '', ts: 0 };

// 用 Node https 模組抓取，繞開 fetch 的潛在問題
function fetchJsonWithHttps(url, timeoutMs = 20000) {
  return new Promise((resolve, reject) => {
    const https = require('https');
    const http  = require('http');
    const lib   = url.startsWith('https') ? https : http;
    const urlObj = new URL(url);
    let raw = '';
    const req = lib.get({
      hostname: urlObj.hostname,
      path: urlObj.pathname + urlObj.search,
      headers: { 'User-Agent': 'Mozilla/5.0', 'Accept': 'application/json' }
    }, res => {
      if (res.statusCode >= 300 && res.statusCode < 400 && res.headers.location) {
        return fetchJsonWithHttps(res.headers.location, timeoutMs).then(resolve).catch(reject);
      }
      res.setEncoding('utf8');
      res.on('data', chunk => { raw += chunk; });
      res.on('end', () => {
        try {
          const data = JSON.parse(raw);
          resolve(data);
        } catch (e) {
          reject(new Error('JSON parse error: ' + e.message + ' (first 100 chars: ' + raw.slice(0,100) + ')'));
        }
      });
    });
    req.setTimeout(timeoutMs, () => { req.destroy(); reject(new Error('timeout after ' + timeoutMs + 'ms')); });
    req.on('error', reject);
  });
}

async function getCompanyLists() {
  // 只在有效快取（且確實有資料）時才使用快取
  if (companyCache.twse && companyCache.twse.length > 0 && (Date.now() - companyCache.ts) < 86400000) {
    return companyCache;
  }

  const results = await Promise.allSettled([
    fetchJsonWithHttps('https://openapi.twse.com.tw/v1/opendata/t187ap03_L', 20000),
    fetchJsonWithHttps('https://www.tpex.org.tw/openapi/v1/mopsfin_t187ap03_O', 15000)
  ]);

  const twseResult = results[0];
  const tpexResult = results[1];

  if (twseResult.status === 'fulfilled' && Array.isArray(twseResult.value) && twseResult.value.length > 0) {
    companyCache.twse = twseResult.value;
    console.log('[TWSE] 載入成功，', companyCache.twse.length, '家上市公司');
  } else {
    // 失敗時不更新 twse，保留舊快取（若有），只記錄錯誤
    console.log('[TWSE] 載入失敗:', twseResult.reason?.message || '未知錯誤');
    if (!companyCache.twse) companyCache.twse = [];
  }

  if (tpexResult.status === 'fulfilled' && Array.isArray(tpexResult.value) && tpexResult.value.length > 0) {
    companyCache.tpex = tpexResult.value;
    console.log('[TPEX] 載入成功，', companyCache.tpex.length, '家上櫃公司');
  } else {
    console.log('[TPEX] 載入失敗（可能為正常，將改用名稱比對）:', tpexResult.reason?.message || '未知錯誤');
    if (!companyCache.tpex) companyCache.tpex = [];
  }

  // 只在 TWSE 成功時才更新快取時間戳（避免失敗快取）
  if (companyCache.twse.length > 0) {
    companyCache.ts = Date.now();
  }

  return companyCache;
}

// ── 上市/上櫃公司詳細資料快取（含公司網址欄位）──────────
let _listedDetailsCache = null;
let _listedDetailsCachedAt = 0;
const LISTED_DETAILS_TTL = 24 * 3600 * 1000;

async function getListedCompanyDetails() {
  const now = Date.now();
  if (_listedDetailsCache && now - _listedDetailsCachedAt < LISTED_DETAILS_TTL) {
    return _listedDetailsCache;
  }
  const cache = { byStock: {} };

  // TWSE 上市
  try {
    const r = await fetch('https://openapi.twse.com.tw/v1/opendata/t187ap03_L', {
      headers: { 'User-Agent': 'Mozilla/5.0', 'Accept': 'application/json' },
      signal: AbortSignal.timeout(15000)
    });
    if (r.ok) {
      const arr = await r.json();
      for (const it of arr) {
        const code = (it['公司代號'] || '').toString().trim();
        const web  = (it['公司網址'] || '').trim();
        if (code) cache.byStock[code] = web;
      }
    }
  } catch (e) { console.warn('[TWSE OpenAPI]', e.message); }

  // TPEX 上櫃
  try {
    const r = await fetch('https://www.tpex.org.tw/openapi/v1/mopsfin_t187ap03_O', {
      headers: { 'User-Agent': 'Mozilla/5.0', 'Accept': 'application/json' },
      signal: AbortSignal.timeout(15000)
    });
    if (r.ok) {
      const arr = await r.json();
      for (const it of arr) {
        const code = (it['公司代號'] || it.SecuritiesCompanyCode || '').toString().trim();
        const web  = (it['公司網址'] || it.CompanyWebsite || '').trim();
        if (code) cache.byStock[code] = web;
      }
    }
  } catch (e) { console.warn('[TPEX OpenAPI]', e.message); }

  _listedDetailsCache = cache;
  _listedDetailsCachedAt = now;
  return cache;
}

// ── 共用：只查官網（給 bulk 及 company-lookup 使用）──────
async function fetchWebsiteOnly(taxId, companyName, stockCode, listedType) {
  let website = '';
  let emailDomain = '';
  const debug = [];

  // 1. TWSE/TPEX OpenAPI（上市/上櫃，公司網址欄位）
  if (!website && stockCode) {
    try {
      const det = await getListedCompanyDetails();
      const raw = (det.byStock[stockCode] || '').trim();
      if (raw && raw.length > 4) {
        website = (/^https?:\/\//i.test(raw) ? raw : 'https://' + raw).replace(/\/$/, '');
        debug.push('TWSE/TPEX OpenAPI ✓');
      } else { debug.push('TWSE/TPEX 無資料'); }
    } catch (e) { debug.push('TWSE/TPEX err: ' + e.message); }
  }

  // 2. GCIS 通訊資料（有統編才查）
  if (!website && taxId) {
    try {
      const r = await fetch(
        `https://data.gcis.nat.gov.tw/od/data/api/9A6764F8-C567-4B97-985A-B2FFA47A7B4F?$format=json&$filter=Business_Accounting_NO eq ${taxId}&$skip=0&$top=1`,
        { headers: { 'User-Agent': 'Mozilla/5.0', 'Accept': 'application/json' }, signal: AbortSignal.timeout(6000) }
      );
      if (r.ok) {
        const d = await r.json();
        if (d?.[0]) {
          const raw = d[0].Company_Website || d[0].Website || d[0].website || '';
          if (raw && raw.length > 4) {
            website = (/^https?:\/\//i.test(raw) ? raw : 'https://' + raw).replace(/\/$/, '');
            debug.push('GCIS ✓');
          }
          const email = d[0].Company_Email || d[0].E_Mail || '';
          if (!website && email && email.includes('@')) {
            const dom = email.split('@')[1].toLowerCase().trim();
            const PUBLIC = ['gmail.com','yahoo.com','yahoo.com.tw','hotmail.com','outlook.com'];
            if (dom && !PUBLIC.includes(dom)) emailDomain = 'https://www.' + dom;
          }
        } else { debug.push('GCIS 查無資料'); }
      } else { debug.push('GCIS HTTP ' + r.status); }
    } catch (e) { debug.push('GCIS err: ' + e.message); }
  }

  // 3. DuckDuckGo Instant Answer
  if (!website && companyName) {
    try {
      const q = encodeURIComponent(companyName + ' 官方網站');
      const r = await fetch(
        `https://api.duckduckgo.com/?q=${q}&format=json&no_redirect=1&no_html=1&skip_disambig=1`,
        { headers: { 'User-Agent': 'Mozilla/5.0' }, signal: AbortSignal.timeout(5000) }
      );
      if (r.ok) {
        const ddg = await r.json();
        const webItem = (ddg.Infobox?.content || []).find(
          item => /^(website|official website|官網|網址|homepage)/i.test(item.label || '')
        );
        if (webItem?.value && /^https?:\/\//i.test(webItem.value)) {
          website = webItem.value.replace(/\/+$/, '');
          debug.push('DDG Infobox ✓');
        } else if (ddg.AbstractURL && !/wikipedia|wikimedia/i.test(ddg.AbstractURL)) {
          website = ddg.AbstractURL;
          debug.push('DDG Abstract ✓');
        } else { debug.push('DDG 無相符結果'); }
      } else { debug.push('DDG HTTP ' + r.status); }
    } catch (e) { debug.push('DDG err: ' + e.message); }
  }

  // 4. Email domain 備援
  if (!website && emailDomain) {
    website = emailDomain;
    debug.push('Email domain ✓');
  }

  return { website, debug: debug.join(' / ') };
}

function formatCapital(amount) {
  const num = parseInt(amount);
  if (!num || isNaN(num)) return '';
  if (num >= 100000000) return `NT$ ${(num / 100000000).toFixed(1)} 億`;
  if (num >= 10000) return `NT$ ${(num / 10000).toFixed(0)} 萬`;
  return `NT$ ${num.toLocaleString()}`;
}

// ── GCIS 公司基本資料查詢（給企業主檔補全用，回傳原始資本額數字）──
// 來源：經濟部商業司 5F64D864（公司基本資料）。
// 回傳：有資料→物件；確定查無（200+空）→ {notFound:true}；逾時/錯誤→ null（可重試）
async function fetchGcisCompany(taxId) {
  const t = String(taxId || '').trim();
  if (!/^\d{8}$/.test(t)) return { notFound: true };
  try {
    const r = await fetch(
      `https://data.gcis.nat.gov.tw/od/data/api/5F64D864-61CB-4D0D-8AD9-492047CC1EA6?$format=json&$filter=Business_Accounting_NO eq ${t}&$skip=0&$top=1`,
      { headers: { 'User-Agent': 'Mozilla/5.0', 'Accept': 'application/json' }, signal: AbortSignal.timeout(8000) }
    );
    if (!r.ok) return null;                 // 5xx 等 → 視為暫時性，可重試
    // GCIS 對「非公司登記」統編（醫院/診所/企業社/分公司/法人/外國公司）或統編有誤者
    // 會回 200 + 空 body。直接 r.json() 會丟例外被誤判成逾時 → 永遠重試卡住，故先取 text 安全解析。
    const text = await r.text();
    if (!text || !text.trim()) return { notFound: true };  // 200 + 空 body → 公司登記查無（非逾時）
    let data;
    try { data = JSON.parse(text); } catch { return { notFound: true }; } // 200 但非 JSON → 視為查無
    const row = data && data[0];
    if (!row) return { notFound: true };    // 200 + 空陣列 → 確定查無，不再重試
    // 資本額：優先登記資本額（Capital_Stock_Amount），為 0/空時改用實收資本額（Paid_In_Capital_Amount）。
    // 有些公司登記資本額為 0、真正金額在實收資本，僅讀前者會變成 0。
    const pickCapital = (...vals) => {
      for (const v of vals) { const n = parseInt(v); if (!isNaN(n) && n > 0) return n; }
      return null;
    };
    return {
      name: row.Company_Name || '',
      capital: pickCapital(row.Capital_Stock_Amount, row.Paid_In_Capital_Amount),
      address: row.Company_Location || '',
      representative: row.Responsible_Name || '',
      status: row.Company_Status_Desc || '',
    };
  } catch {
    return null;                            // 逾時/網路錯誤 → 可重試
  }
}

// ── 證交所「上市公司基本資料」資本額對照（統編→名稱/實收資本額）──
// GCIS「公司登記-應用二」不含資本額5億以上、商業發展署登記的大公司，
// 這類上市公司會被誤標「GCIS查無」；以證交所清單做 fallback 補回。每日快取。
let _twseCapCache = { ts: 0, map: {} };
async function getTwseCapitalMap() {
  if (_twseCapCache.ts && (Date.now() - _twseCapCache.ts) < 86400000 && Object.keys(_twseCapCache.map).length) {
    return _twseCapCache.map;
  }
  const map = {};
  try {
    const arr = await fetchJsonWithHttps('https://openapi.twse.com.tw/v1/opendata/t187ap03_L', 25000);
    (arr || []).forEach(r => {
      const id = String(r['營利事業統一編號'] || '').trim();
      const cap = parseInt(r['實收資本額']);
      if (/^\d{8}$/.test(id)) map[id] = { name: r['公司名稱'] || '', capital: (!isNaN(cap) && cap > 0) ? cap : null };
    });
    if (Object.keys(map).length) _twseCapCache = { ts: Date.now(), map };
  } catch (e) {
    console.error('[twseCapitalMap]', e.message);
  }
  return _twseCapCache.map;
}

// ── 取得 TWSE + TPEX 損益表快取 ─────────────────────────────
async function getFinancialLists() {
  const now = Date.now();
  if (finCache.ts > 0 && (now - finCache.ts) < 86400000 && Object.keys(finCache.tse).length > 0) {
    return finCache;
  }

  const [tseResult, tpexResult] = await Promise.allSettled([
    fetchJsonWithHttps('https://openapi.twse.com.tw/v1/opendata/t187ap06_L_ci', 30000),
    fetchJsonWithHttps('https://www.tpex.org.tw/openapi/v1/mopsfin_t187ap06_O_ci', 25000)
  ]);

  function indexByCode(rows, codeField, revField, gpFields, yearField, yearIsROC) {
    const map = {};
    (rows || []).forEach(row => {
      const code = (row[codeField] || '').replace(/\*/g, '').trim();
      if (!code) return;
      const rev = parseFloat(row[revField]) || 0;
      const gp = parseFloat(gpFields.map(f => row[f]).find(v => v && parseFloat(v) !== 0) || '0') || 0;
      const rawYear = parseInt(row[yearField]) || 0;
      const westYear = yearIsROC ? rawYear + 1911 : rawYear;
      const epsRaw = parseFloat(row['基本每股盈餘（元）']) || null;
      map[code] = { year: westYear, revRaw: rev, gpRaw: gp,
        grossMargin: rev > 0 ? ((gp / rev) * 100).toFixed(1) + '%' : 'N/A',
        eps: epsRaw !== null ? epsRaw.toFixed(2) : 'N/A' };
    });
    return map;
  }

  if (tseResult.status === 'fulfilled' && Array.isArray(tseResult.value) && tseResult.value.length > 0) {
    finCache.tse = indexByCode(tseResult.value, '公司代號', '營業收入',
      ['營業毛利（毛損）淨額', '營業毛利（毛損）'], '年度', true);
    const sample = Object.values(finCache.tse)[0];
    if (sample) finCache.dataYear = sample.year;
    console.log('[FinCache] TSE 損益表載入成功，', Object.keys(finCache.tse).length, '家，年度:', finCache.dataYear);
  } else {
    console.log('[FinCache] TSE 損益表載入失敗:', tseResult.reason?.message || '未知');
  }

  if (tpexResult.status === 'fulfilled' && Array.isArray(tpexResult.value) && tpexResult.value.length > 0) {
    finCache.tpex = indexByCode(tpexResult.value, 'SecuritiesCompanyCode', '營業收入',
      ['營業毛利（毛損）淨額', '營業毛利（毛損）'], 'Year', true);
    console.log('[FinCache] TPEX 損益表載入成功，', Object.keys(finCache.tpex).length, '家');
  } else {
    console.log('[FinCache] TPEX 損益表載入失敗:', tpexResult.reason?.message || '未知');
  }

  if (Object.keys(finCache.tse).length > 0) finCache.ts = now;
  return finCache;
}

// ── 取得 Yahoo Finance crumb（用於查詢年度營收/毛利）──────────────
// 處理：(1) Consent redirect (2) cookie 累積 (3) 多重嘗試 query1/query2
async function getYahooCrumb() {
  const now = Date.now();
  if (yahooCache.crumb && (now - yahooCache.ts) < 3600000) return yahooCache;

  const https = require('https');

  // 跟隨 redirect、累積所有 set-cookie，最多跳 3 次
  function fetchHtmlAccumCookies(url, cookieJar = {}, hops = 0) {
    return new Promise(resolve => {
      if (hops > 3) return resolve({ cookies: cookieJarToString(cookieJar), finalUrl: url });
      const u = new URL(url);
      const req = https.get({
        hostname: u.hostname, path: u.pathname + u.search,
        headers: {
          'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/130',
          'Accept': 'text/html,application/xhtml+xml',
          'Accept-Language': 'en-US,en;q=0.9',
          'Cookie': cookieJarToString(cookieJar) || ''
        }
      }, r => {
        // 累積 cookies
        (r.headers['set-cookie'] || []).forEach(c => {
          const [pair] = c.split(';');
          const eq = pair.indexOf('=');
          if (eq > 0) cookieJar[pair.slice(0, eq).trim()] = pair.slice(eq + 1).trim();
        });
        r.resume();
        r.on('end', () => {
          if (r.statusCode >= 300 && r.statusCode < 400 && r.headers.location) {
            const next = r.headers.location.startsWith('http') ? r.headers.location : `https://${u.hostname}${r.headers.location}`;
            resolve(fetchHtmlAccumCookies(next, cookieJar, hops + 1));
          } else {
            resolve({ cookies: cookieJarToString(cookieJar), finalUrl: url });
          }
        });
      });
      req.setTimeout(10000, () => { req.destroy(); resolve({ cookies: cookieJarToString(cookieJar), finalUrl: url }); });
      req.on('error', () => resolve({ cookies: cookieJarToString(cookieJar), finalUrl: url }));
    });
  }

  function cookieJarToString(jar) {
    return Object.entries(jar).map(([k, v]) => `${k}=${v}`).join('; ');
  }

  function fetchCrumb(host, cookies) {
    return new Promise(resolve => {
      const req = https.get({
        hostname: host, path: '/v1/test/getcrumb',
        headers: {
          'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/130',
          'Accept': '*/*',
          'Cookie': cookies
        }
      }, r => {
        let raw = '';
        r.on('data', c => raw += c);
        r.on('end', () => resolve({ status: r.statusCode, body: raw.trim() }));
      });
      req.setTimeout(8000, () => { req.destroy(); resolve({ status: 0, body: '' }); });
      req.on('error', () => resolve({ status: 0, body: '' }));
    });
  }

  // Step 1: 取得 cookies（含 Consent redirect 處理）
  const { cookies } = await fetchHtmlAccumCookies('https://finance.yahoo.com/quote/2330.TW');
  if (!cookies) {
    console.log('[Yahoo] 無法取得 cookies');
    return yahooCache;
  }

  // Step 2: 嘗試 query1 / query2 兩個 host 取 crumb
  for (const host of ['query2.finance.yahoo.com', 'query1.finance.yahoo.com']) {
    const r = await fetchCrumb(host, cookies);
    // crumb 是約 11 字元的隨機字串；錯誤回應通常是長 JSON
    if (r.status === 200 && r.body && r.body.length > 0 && r.body.length < 50 && !r.body.startsWith('{')) {
      yahooCache = { cookies, crumb: r.body, ts: Date.now() };
      console.log(`[Yahoo] crumb 更新成功 (${host}, length=${r.body.length})`);
      return yahooCache;
    }
  }

  console.log('[Yahoo] 所有 host 都無法取得 crumb');
  return yahooCache;
}

// Yahoo Finance API 帶 cookies 與 crumb 的請求（quoteSummary 等需要）
function fetchYahooApi(host, path, cookies) {
  return new Promise((resolve, reject) => {
    const https = require('https');
    let raw = '';
    const req = https.get({
      hostname: host, path,
      headers: {
        'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/130',
        'Accept': 'application/json',
        'Cookie': cookies
      }
    }, r => {
      r.setEncoding('utf8');
      r.on('data', c => raw += c);
      r.on('end', () => {
        try { resolve(JSON.parse(raw)); }
        catch (e) { reject(new Error('Yahoo JSON parse: ' + e.message + ' first200=' + raw.slice(0, 200))); }
      });
    });
    req.setTimeout(10000, () => { req.destroy(); reject(new Error('Yahoo timeout')); });
    req.on('error', reject);
  });
}

// ── 查詢財務數據：先 TWSE/TPEX 官方 API（含毛利率），缺資料則 fallback Yahoo（僅營收）──
async function fetchFinancialData(stockCode, year, exchange) {
  const result = { revenue: '尚未公布', grossMargin: '尚未公布', eps: 'N/A' };
  try {
    const fins = await getFinancialLists();
    const lookup = exchange === 'OTC' ? fins.tpex[stockCode] : fins.tse[stockCode];

    if (lookup && lookup.year === year) {
      // 官方 API 有此年度資料（完整：含毛利率＋EPS）
      result.revenue = formatCapital(lookup.revRaw * 1000);
      result.grossMargin = lookup.grossMargin;
      result.eps = lookup.eps;
      return result;
    }

    // Fallback：Yahoo Finance 年度損益表（incomeStatementHistory 含 4 年年報）
    // 注意：Yahoo 對台股通常只有 totalRevenue，grossProfit 多為 0 → 毛利率仍可能「尚未公布」
    const suffix = exchange === 'OTC' ? '.TWO' : '.TW';
    const ticker = stockCode + suffix;
    const yahoo = await getYahooCrumb();
    if (!yahoo.crumb || !yahoo.cookies) {
      console.log(`[fetchFinancialData] ${stockCode} ${year}: Yahoo crumb/cookies 缺，跳過`);
      return result;
    }

    const path = `/v10/finance/quoteSummary/${encodeURIComponent(ticker)}?modules=incomeStatementHistory&crumb=${encodeURIComponent(yahoo.crumb)}`;
    const data = await fetchYahooApi('query1.finance.yahoo.com', path, yahoo.cookies).catch(e => {
      console.log(`[fetchFinancialData] ${stockCode} ${year}: Yahoo fetch 失敗`, e.message);
      return null;
    });
    const stmts = data?.quoteSummary?.result?.[0]?.incomeStatementHistory?.incomeStatementHistory;
    if (stmts && stmts.length > 0) {
      const match = stmts.find(s => s.endDate?.fmt?.startsWith(String(year)));
      if (match) {
        if (match.totalRevenue?.raw) result.revenue = formatCapital(match.totalRevenue.raw);
        // Yahoo 對台股大多 grossProfit=0；只有非零才算毛利率
        if (match.grossProfit?.raw && match.totalRevenue?.raw && match.grossProfit.raw > 0) {
          const margin = (match.grossProfit.raw / match.totalRevenue.raw) * 100;
          result.grossMargin = margin.toFixed(1) + '%';
        }
      }
    }
  } catch (e) {
    console.log(`[fetchFinancialData] ${stockCode} ${year} 失敗:`, e.message);
  }
  return result;
}

// ── 用統編查「內部企業主檔」（命中就免爬外部 GCIS）──
app.get('/api/company-master', requireAuth, (req, res) => {
  const tid = String(req.query.taxId || '').trim();
  if (!/^\d{8}$/.test(tid)) return res.json({ found: false });
  const data = db.load();
  const m = (data.companies || []).find(c => c.matchKey === 'tax:' + tid || c.taxId === tid);
  if (!m) return res.json({ found: false });
  res.json({ found: true, company: {
    id: m.id, name: m.name || '', taxId: m.taxId || '',
    address: m.address || '', industry: m.industry || '',
    website: m.website || '', capital: (m.capital != null ? m.capital : null),
  } });
});

// ── 建卡前：以「寬鬆同名」偵測疑似重複的企業主檔（提醒用，不阻擋）──
app.get('/api/company-similar', requireAuth, (req, res) => {
  const name = String(req.query.name || '').trim();
  const taxId = String(req.query.taxId || '').trim();
  if (!name) return res.json({ matches: [] });
  const loose = normalizeCompanyLoose(name);
  if (!loose) return res.json({ matches: [] });
  const selfKey = companyMatchKey(taxId, name);   // 同 matchKey = 同一家，不算重複
  const data = db.load();
  const matches = (data.companies || [])
    .filter(c => c.matchKey !== selfKey && normalizeCompanyLoose(c.name) === loose)
    .slice(0, 5)
    .map(c => ({ name: c.name || '', taxId: c.taxId || '' }));
  res.json({ matches });
});

// ── 公司查詢 API ─────────────────────────────────────────
app.get('/api/company-lookup', requireAuth, async (req, res) => {
  const { taxId } = req.query;
  if (!taxId || !/^\d{8}$/.test(taxId)) return res.status(400).json({ error: '請輸入正確的統一編號（8碼數字）' });

  const result = {
    companyName: '', representative: '', capital: '', address: '', companyStatus: '',
    listedType: '未上市櫃', stockCode: '', exchange: '', website: '',
    revenue2025: 'N/A', grossMargin2025: 'N/A',
    revenue2024: 'N/A', grossMargin2024: 'N/A',
    eps: 'N/A', epsYear: '',
    lookupStatus: 'error',   // found / notfound（GCIS 確定查無）/ error（逾時或錯誤，無法驗證）——供統編↔公司名一致性守門區分
  };

  // 1. 經濟部商業司（基本資料 + 通訊資料）
  try {
    const r = await fetch(
      `https://data.gcis.nat.gov.tw/od/data/api/5F64D864-61CB-4D0D-8AD9-492047CC1EA6?$format=json&$filter=Business_Accounting_NO eq ${taxId}&$skip=0&$top=1`,
      { headers: { 'User-Agent': 'Mozilla/5.0', 'Accept': 'application/json' }, signal: AbortSignal.timeout(8000) }
    );
    if (r.ok) {
      // GCIS 對查無的統編可能回 200 + 空 body；先取 text 安全解析，才能分辨「查無」與「錯誤」
      const _txt = await r.text();
      let data = [];
      if (_txt && _txt.trim()) { try { data = JSON.parse(_txt); } catch { data = []; } }
      result.lookupStatus = data?.[0] ? 'found' : 'notfound';
      if (data?.[0]) {
        result.companyName   = data[0].Company_Name || '';
        result.representative = data[0].Responsible_Name || '';
        result.capital       = formatCapital(data[0].Capital_Stock_Amount);
        result.address       = data[0].Company_Location || '';
        result.companyStatus = data[0].Company_Status_Desc || '';
        // GCIS 有時含 Email 欄位，可推算官網 domain
        const gcisEmail = data[0].Company_Email || data[0].E_Mail || '';
        if (gcisEmail && gcisEmail.includes('@')) {
          const domain = gcisEmail.split('@')[1].toLowerCase().trim();
          if (domain && !domain.includes('gmail') && !domain.includes('yahoo') &&
              !domain.includes('hotmail') && !domain.includes('outlook')) {
            result._emailDomain = 'https://www.' + domain; // 暫存，稍後用作備援
          }
        }
      }
    }
  } catch (e) { /* ignore */ }

  // 1.5 GCIS 通訊資料（含公司網址欄位）
  try {
    const r2 = await fetch(
      `https://data.gcis.nat.gov.tw/od/data/api/9A6764F8-C567-4B97-985A-B2FFA47A7B4F?$format=json&$filter=Business_Accounting_NO eq ${taxId}&$skip=0&$top=1`,
      { headers: { 'User-Agent': 'Mozilla/5.0', 'Accept': 'application/json' }, signal: AbortSignal.timeout(6000) }
    );
    if (r2.ok) {
      const d2 = await r2.json();
      if (d2?.[0]) {
        const rawWeb = d2[0].Company_Website || d2[0].Website || d2[0].website || '';
        if (rawWeb && rawWeb.length > 4) {
          result.website = /^https?:\/\//i.test(rawWeb) ? rawWeb : 'https://' + rawWeb;
          result.website = result.website.replace(/\/$/, '');
        }
        // 備援 email domain
        if (!result._emailDomain) {
          const email2 = d2[0].Company_Email || d2[0].E_Mail || '';
          if (email2 && email2.includes('@')) {
            const domain = email2.split('@')[1].toLowerCase().trim();
            if (domain && !['gmail.com','yahoo.com','yahoo.com.tw','hotmail.com','outlook.com'].includes(domain)) {
              result._emailDomain = 'https://www.' + domain;
            }
          }
        }
      }
    }
  } catch { /* ignore */ }

  // ── 基本模式（統編輸入自動帶入用）──────────────────────────
  // 只需 GCIS 的公司名/地址/官網，跳過慢速的上市櫃清單與財務查詢。
  // 完整資料（上市櫃/財務/官網爬取）保留給「公司資訊」分頁的查詢按鈕（使用者主動等待）。
  // 避免冷啟動時 getCompanyLists() 抓 TWSE/TPEX 大清單耗時 → 超過 Vercel maxDuration 逾時。
  if (req.query.basic === '1') {
    if (!result.website && result._emailDomain) result.website = result._emailDomain;
    delete result._emailDomain;
    apiMonitor.recordCompanyLookup({
      gcisSuccess: result.companyName ? 1 : 0,
      gcisError:   result.companyName ? 0 : 1,
      twseTpexSuccess: 0, ddgSuccess: 0, ddgError: 0,
    });
    return res.json(result);
  }

  // 2. 上市/上櫃判斷
  try {
    const lists = await getCompanyLists();

    // 優先：TWSE（上市）- 直接用統一編號比對（欄位名稱：營利事業統一編號）
    console.log('[Lookup] taxId:', taxId, '| TWSE筆數:', (lists.twse||[]).length, '| TPEX筆數:', (lists.tpex||[]).length);
    const twseMatch = (lists.twse || []).find(c => c['營利事業統一編號'] === taxId);
    console.log('[Lookup] TWSE比對結果:', twseMatch ? twseMatch['公司代號'] + ' ' + twseMatch['公司名稱'] : '未找到');
    if (twseMatch) {
      result.listedType = '上市';
      result.stockCode = twseMatch['公司代號'] || '';
      result.exchange = 'TSE';
      // 補強公司名稱（若 GCIS 未取到）
      if (!result.companyName) result.companyName = twseMatch['公司名稱'] || '';
      if (!result.representative) result.representative = twseMatch['董事長'] || '';
      if (!result.address) result.address = twseMatch['住址'] || '';
    }

    // 其次：TPEX（上櫃）- 直接用統一編號比對
    if (!result.stockCode) {
      const tpexMatch = (lists.tpex || []).find(c => c['UnifiedBusinessNo.'] === taxId);
      if (tpexMatch) {
        result.listedType = '上櫃';
        result.stockCode = tpexMatch.SecuritiesCompanyCode || '';
        result.exchange = 'OTC';
        if (!result.companyName) result.companyName = tpexMatch.CompanyName || '';
        if (!result.representative) result.representative = tpexMatch.Chairman || '';
        if (!result.address) result.address = tpexMatch.Address || '';
      }
    }

    // 最後備援：TWSE 名稱比對（處理統一編號不一致的特殊情況）
    if (!result.stockCode && result.companyName) {
      const twseFallback = (lists.twse || []).find(c => {
        const full = (c['公司名稱'] || '').trim();
        const abbr = (c['公司簡稱'] || '').replace(/[*＊]/g, '').trim();
        return full === result.companyName ||
          (abbr.length >= 2 && result.companyName.includes(abbr));
      });
      if (twseFallback) {
        result.listedType = '上市';
        result.stockCode = twseFallback['公司代號'] || '';
        result.exchange = 'TSE';
      }
    }
  } catch (e) { /* ignore */ }

  // 2.5 抓取公司官網（TWSE/TPEX OpenAPI - 含公司網址欄位）
  if (!result.website && result.stockCode) {
    try {
      const det = await getListedCompanyDetails();
      const raw = (det.byStock[result.stockCode] || '').trim();
      if (raw && raw.length > 4) {
        result.website = (/^https?:\/\//i.test(raw) ? raw : 'https://' + raw).replace(/\/$/, '');
      }
    } catch { /* ignore */ }
  }

  // 2.6 未上市/上櫃備援：DuckDuckGo Instant Answer（免費，無需 API Key）
  if (!result.website && result.companyName) {
    try {
      const query = encodeURIComponent(result.companyName + ' 官方網站');
      const ddgR = await fetch(
        `https://api.duckduckgo.com/?q=${query}&format=json&no_redirect=1&no_html=1&skip_disambig=1`,
        { headers: { 'User-Agent': 'Mozilla/5.0' }, signal: AbortSignal.timeout(5000) }
      );
      if (ddgR.ok) {
        const ddg = await ddgR.json();
        // 從 Infobox 找 Website 欄位（知名企業通常有）
        const infoItems = ddg.Infobox?.content || [];
        const webItem = infoItems.find(item =>
          /^(website|official website|官網|網址|home ?page)/i.test(item.label || '')
        );
        if (webItem?.value && /^https?:\/\//i.test(webItem.value)) {
          result.website = webItem.value.replace(/\/+$/, '');
        }
        // 備援：AbstractURL 非 wikipedia 則使用
        if (!result.website && ddg.AbstractURL &&
            !/wikipedia|wikimedia/i.test(ddg.AbstractURL)) {
          result.website = ddg.AbstractURL;
        }
      }
    } catch { /* ignore */ }
  }

  // 2.7 最終備援：使用 GCIS Email 推算 domain（已知不是公版信箱）
  if (!result.website && result._emailDomain) {
    result.website = result._emailDomain;
  }
  delete result._emailDomain; // 清除暫存欄位

  // 3. 財務數據（僅上市/上櫃）
  if (result.stockCode) {
    const fins = await getFinancialLists();
    const currentYear = fins.dataYear || (new Date().getFullYear() - 1);
    const prevYear = currentYear - 1;
    result.dataYear1 = currentYear;
    result.dataYear2 = prevYear;

    const [fin1, fin2] = await Promise.allSettled([
      fetchFinancialData(result.stockCode, currentYear, result.exchange),
      fetchFinancialData(result.stockCode, prevYear, result.exchange)
    ]);
    if (fin1.status === 'fulfilled') {
      result.revenue2025 = fin1.value.revenue;
      result.grossMargin2025 = fin1.value.grossMargin;
      if (fin1.value.eps && fin1.value.eps !== 'N/A') {
        result.eps = fin1.value.eps;
        result.epsYear = String(currentYear);
      }
    }
    if (fin2.status === 'fulfilled') { result.revenue2024 = fin2.value.revenue; result.grossMargin2024 = fin2.value.grossMargin; }
  }

  apiMonitor.recordCompanyLookup({
    gcisSuccess:     result.companyName ? 1 : 0,
    gcisError:       result.companyName ? 0 : 1,
    twseTpexSuccess: result.listedType !== '未上市櫃' ? 1 : 0,
    ddgSuccess:      0,
    ddgError:        0,
  });
  res.json(result);
});

// ── 用戶 BU 對應表（admin / executive / manager1 用於跨 BU 顯示）─────
app.get('/api/users-bu', requireAuth, (req, res) => {
  const role = req.session.user.role;
  if (!['admin', 'executive', 'manager1', 'manager2', 'secretary'].includes(role)) {
    return res.status(403).json({ error: '無權限' });
  }
  const auth = loadAuth();
  const map = {};
  auth.users.forEach(u => { map[u.username] = normalizeBu(u.bu); });
  res.json(map);
});

// ── 可視用戶名稱對應表（供前端顯示業務人員姓名）──────────────
app.get('/api/usermap', requireAuth, (req, res) => {
  const { username } = req.session.user;
  const auth = loadAuth();
  // 透過 getViewableOwners 取得可見範圍（已內建 BU 過濾）
  const viewable = new Set(getViewableOwners(req, 'opportunities'));
  // 自己一定包含
  viewable.add(username);
  const map = {};
  // ?detail=1：值改為 {label, displayName, nickname}，供「可搜尋人員下拉」用名稱／暱稱／帳號比對；不帶時回傳格式與舊版完全相同
  const detail = req.query.detail === '1';
  auth.users.filter(u => viewable.has(u.username)).forEach(u => {
    map[u.username] = detail ? { label: userLabel(u), displayName: u.displayName || '', nickname: u.nickname || '' } : userLabel(u);
  });
  res.json(map);
});

// ── 通知輔助 ─────────────────────────────────────────────
// 站內通知（寫入 data.notifications）+ Web Push（瀏覽器/手機背景）雙軌
/**
 * 資安審查 H1（最低限度）：建立／升格系統管理員、重設管理員密碼 → 稽核 ADMIN_ACCOUNT_CHANGE ＋ 站內通知「其他現任管理員」（含被重設密碼的那位本人）。
 * 一位管理員可以用「新增另一個管理員帳號」或「重設另一位管理員密碼」自己充當第二位覆核人；這裡不阻擋（完整解法需使用者決策），
 * 但保證其他管理員第一時間知道。通知只有帳號名稱與動作，不含任何密碼。任何錯誤都吞掉，不影響主流程。
 */
function adminAccountChange(req, kind, targetUsername, detail) {
  const KIND_LABEL = { CREATE_ADMIN: '新增管理員帳號', PROMOTE_ADMIN: '升格為管理員', RESET_ADMIN_PASSWORD: '重設管理員密碼' };
  const actor = (req.session && req.session.user && req.session.user.username) || '?';
  try { writeLog('ADMIN_ACCOUNT_CHANGE', actor, targetUsername, `${KIND_LABEL[kind] || kind}｜操作者 ${actor}｜對象 ${targetUsername}${detail ? '｜' + detail : ''}`, req); } catch (e) { console.error('[adminAccountChange log]', e && e.message); }
  try {
    const others = loadAuth().users.filter(u => u.role === 'admin' && u.active !== false && u.username !== actor);
    others.forEach(u => pushNotification(u.username, 'admin_account_change', '管理員帳號異動：' + (KIND_LABEL[kind] || kind),
      `${actor} ${KIND_LABEL[kind] || kind}（對象：${targetUsername}）。若這不是你們事先同意的操作，請立即到「稽核紀錄」查看 ADMIN_ACCOUNT_CHANGE。`, targetUsername));
  } catch (e) { console.error('[adminAccountChange notify]', e && e.message); }
}

// 第 6 個參數 callerData（選用，BUG-03）：
//   · 沒傳（既有的幾十個呼叫點）＝原行為：自己 load → 加通知 → save → 發 Web Push。**陷阱**：JSON 後端每次 load() 都回傳「新物件」，
//     呼叫端若在 pushNotification 之前就 load 了快照、之後又用那份快照 save，會把剛推的通知蓋掉——所以這類呼叫點一律「先 db.save 再通知」。
//   · 有傳＝只改這個物件（unshift＋500 筆上限），**不 load、不 save、不發 Web Push**，回傳新增的通知物件；呼叫端自行 save，
//     save 成功後再對回傳的通知呼叫 sendWebPush（checkOverdueReminders 就是這樣：單次 load → 全寫進同一個 data → 只 save 一次）。
function pushNotification(toUsername, type, title, body, refId, callerData) {
  const data = callerData || db.load();
  if (!data.notifications) data.notifications = [];
  const n = {
    id: uuidv4(), to: toUsername, type, title, body, refId,
    read: false, createdAt: new Date().toISOString()
  };
  data.notifications.unshift(n);
  if (data.notifications.length > 500) data.notifications = data.notifications.slice(0, 500);
  if (callerData) return n;
  db.save(data);
  sendWebPush(toUsername, type, title, body, refId);
  return n;
}

// Web Push：fire-and-forget（不阻塞既有流程，失敗自動清除過期訂閱）
function sendWebPush(toUsername, type, title, body, refId) {
  if (pushNotify.isEnabled()) {
    pushNotify.sendToUser(loadAuth, saveAuth, toUsername, {
      title,
      body,
      tag: `${type}:${refId || ''}`,        // 同 ref 的通知會合併不重疊
      data: { type, refId, url: notificationUrlFor(type, refId) }
    }).catch(e => console.warn('[pushNotify] sendToUser failed:', e.message));
  }
}

// 點擊推播後要打開的頁面（SW 收到後 navigate 到這個 URL）
function notificationUrlFor(type, refId) {
  // 成本請求帶 :cost → 前端開「填成本」；其他開簽核面板
  if (String(type || '').startsWith('quote_')) return refId ? `/index.html#quote:${refId}${type === 'quote_cost_request' ? ':cost' : ''}` : '/index.html#quotations';
  switch (type) {
    case 'contract_expiring':
    case 'contract_expiring_30':
    case 'contract_expiring_7':
      return refId ? `/index.html#contract:${refId}` : '/index.html#contracts';
    case 'receivable_overdue':
      return refId ? `/index.html#receivable:${refId}` : '/index.html#receivables';
    case 'birthday':
      return refId ? `/index.html#contact:${refId}` : '/index.html#birthdays';
    case 'company_request_new':
      return '/index.html#creq';   // 前端 company-requests.js 處理：開企業主檔「建檔申請」
    case 'company_request_done':
      return refId ? `/index.html#contact:${refId}` : '/index.html#contacts';
    case 'company_card_task':
      return '/index.html#cardtasks';   // 前端 company-card-tasks.js 處理：開「待補名片」彙總視窗
    case 'deal_task':
      return '/index.html#dealtasks';   // 成交簽約確認任務卡（MA_TRACKING；前端 P2b 處理：開「待簽約確認」彙總視窗）
    case 'deal_task_skipped':
      return '/index.html#maitems';    // 業務回報「此案不簽合約」→ 行銷／主管開到期管理頁
    case 'ma_reminder':
    case 'ma_not_renew':
      return '/index.html#maitems';    // MA／License 到期提醒（P3）、業務標記不續約 → 開到期管理頁
    default:
      return '/';
  }
}

// 業務建立「全新客戶」（首次出現的公司、剛新建主檔）→ 通知所有行銷補產業屬性。
// 回傳通知到的行銷人數。
function notifyMarketingNewCompany(req, master, ownerUsername) {
  const auth = loadAuth();
  const ownerName = userLabel(auth.users.find(u => u.username === ownerUsername), ownerUsername);
  const mkts = (auth.users || []).filter(u => u.role === 'marketing' && u.active !== false);
  if (!mkts.length) return 0;
  const co = master.name || '(未命名公司)';
  const tax = master.taxId ? `（統編 ${master.taxId}）` : '（無統編）';
  const indNote = master.industry ? `，業務暫填產業：${master.industry}` : '（尚無產業）';
  const title = '🏢 新客戶待補產業屬性';
  const body = `業務 ${ownerName} 新增了全新客戶「${co}」${tax}${indNote}，請至企業主檔確認/設定產業屬性。`;
  mkts.forEach(u => { try { pushNotification(u.username, 'new_company_industry', title, body, master.id); } catch {} });
  return mkts.length;
}

// ════════════════════════════════════════════════════════════
// 🏛️ 統編查無 → 申請行銷建檔（lib/companyRequests.js；COMPANY_REQUESTS=off 整個關閉：端點回 404、名片流程與沒有此功能時相同）
//   - 業務儲存名片時帶 companyRequest{category,note} → 建立名片＋申請（同統編已有待處理申請則併單）；申請期間不建企業主檔
//   - 行銷／管理員核可＝ensureCompanyMaster 建主檔（產業只由核可者填）並清掉所有同統編名片的待確認標記；退回必填原因
//   - 待確認／被退回期間只擋「報價單送簽」與「推送 SAP」（lib/quoteRoutes.js、integrations/push/batch）
// ════════════════════════════════════════════════════════════
function creqOff(res) { return res.status(404).json({ error: '建檔申請功能未啟用', code: 'COMPANY_REQUESTS_OFF' }); }
function creqNotifyMarketing(title, body, refId) {
  let n = 0;
  try {
    (loadAuth().users || []).filter(u => u.role === 'marketing' && u.active !== false).forEach(u => {
      try { pushNotification(u.username, 'company_request_new', title, body, refId); n++; } catch { /* 通知失敗不影響主流程 */ }
    });
  } catch (e) { console.error('[creqNotifyMarketing]', e && e.message); }
  return n;
}
// 名片存檔（POST／PUT）送出申請後的稽核＋通知。併單不重複通知行銷（避免洗版）
function creqAfterSubmit(req, contact, res0) {
  const r = res0.request;
  const who = req.session.user.username;
  writeLog('COMPANY_REQUEST_CREATE', who, r.taxId, `${res0.merged ? '併入既有申請' : '新建申請'}｜類別 ${CREQ.categoryLabel(((r.requesters || []).find(x => x.contactId === contact.id) || {}).category) || r.category}｜公司「${contact.company || ''}」｜名片 ${contact.id}｜申請 ${r.id}`, req);
  if (!res0.merged) {
    const label = userLabel(loadAuth().users.find(u => u.username === who), who);
    creqNotifyMarketing('🏛️ 有新的建檔申請待處理',
      `業務 ${label} 申請建檔「${contact.company || ''}」（統編 ${r.taxId}，${CREQ.categoryLabel(r.category)}）：${r.note}。請至企業主檔「建檔申請」核對後核可或退回。`, r.id);
  }
}
function creqViewer(req) { return { username: req.session.user.username, canResolve: isAdminOrMarketing(req) }; }

app.get('/api/company-requests', requireAuth, (req, res) => {
  if (!CREQ.enabled()) return creqOff(res);
  const data = db.load();
  const viewer = creqViewer(req);
  const nowMs = Date.now();
  // 逾期提醒（lazy）：行銷／管理員載入清單時，把「待處理超過 3 天且今天還沒提醒」的申請各提醒行銷一次（同一筆每天最多一次）
  if (viewer.canResolve) {
    const ymd = new Date(nowMs + 8 * 3600000).toISOString().slice(0, 10);   // 台北日期
    const due = CREQ.dueReminders(data, nowMs, ymd);
    if (due.length) {
      due.forEach(r => { r.lastRemindedDate = ymd; });
      db.save(data);
      due.forEach(r => creqNotifyMarketing('⏰ 建檔申請已等待 ' + CREQ.ageDays(r, nowMs) + ' 天',
        `「${r.companyName || ''}」（統編 ${r.taxId}）的建檔申請尚未處理，請至企業主檔「建檔申請」核可或退回。`, r.id));
    }
  }
  const { usersByName } = respAuthIndex();
  const items = CREQ.visibleList(data, viewer, nowMs, usersByName, userLabel)
    .sort((a, b) => (a.status === 'pending' ? 0 : 1) - (b.status === 'pending' ? 0 : 1) || (a.status === 'pending' ? b.days - a.days : String(b.resolvedAt || b.requestedAt).localeCompare(String(a.resolvedAt || a.requestedAt))))
    .slice(0, 500);
  res.json({
    enabled: true, canResolve: viewer.canResolve, items, pending: items.filter(x => x.status === 'pending').length,
    overdueDays: CREQ.OVERDUE_DAYS, remindDays: CREQ.REMIND_DAYS, noteMin: CREQ.NOTE_MIN, noteMax: CREQ.NOTE_MAX,
    categories: CREQ.CATEGORIES, rejectReasons: CREQ.REJECT_REASONS,
  });
});

app.post('/api/company-requests/:id/approve', requireAuth, (req, res) => {
  if (!CREQ.enabled()) return creqOff(res);
  if (!isAdminOrMarketing(req)) return res.status(403).json({ error: '無權限（限行銷／管理員）' });
  const data = db.load();
  const r = (data.companyRequests || []).find(x => x.id === req.params.id);
  if (!r) return res.status(404).json({ error: '找不到此建檔申請' });
  if (r.status !== 'pending') return res.status(409).json({ error: '這筆申請已處理完畢', code: 'ALREADY_RESOLVED' });
  const b = req.body || {};
  const name = String(b.name == null ? r.companyName : b.name).trim();
  if (!name) return res.status(400).json({ error: '請填寫公司正式名稱' });
  if ([...name].length > 100) return res.status(400).json({ error: '公司正式名稱不可超過 100 字' });
  if (TaxIdGuard.isDigitsOnly(name)) return res.status(400).json({ error: TaxIdGuard.evaluate({ company: name, taxId: r.taxId, strictDigits: true }).error });
  const address = String(b.address || '').trim();
  const industry = String(b.industry || '').trim();
  if ([...address].length > 200) return res.status(400).json({ error: '地址不可超過 200 字' });
  if ([...industry].length > 50) return res.status(400).json({ error: '產業名稱不可超過 50 字' });
  const now = new Date().toISOString();
  const actor = req.session.user.username;
  let master = (data.companies || []).find(c => c.matchKey === 'tax:' + r.taxId || c.taxId === r.taxId);
  const created = !master;
  if (!master) master = ensureCompanyMaster(data, { taxId: r.taxId, company: name, address, industry: '', _source: 'company-request' });
  else if (address && !master.address) master.address = address;   // 主檔已存在（核可前被別的路徑建好）：不改名，只補空白地址
  if (industry) {
    master.industry = industry; master.industrySource = '手動';
    if (!data.industries) data.industries = [];
    if (!data.industries.includes(industry)) data.industries.push(industry);
  }
  master.updatedAt = now;
  const ap = CREQ.applyApproval(data, r, master, actor, now, { name: master.name, address: master.address || address, industry: master.industry || '' });
  const synced = industry ? overwriteContactsIndustryByCompany(data, master.id, industry) : 0;
  db.save(data);
  writeLog('COMPANY_REQUEST_APPROVE', actor, r.taxId, `核可建檔「${master.name}」${created ? '（新建企業主檔）' : '（主檔已存在，沿用）'}｜產業=${industry || '(未填)'}｜解除待確認名片 ${ap.touched.length} 張${synced ? `，同步產業 ${synced} 張` : ''}｜申請 ${r.id}`, req);
  ap.notify.forEach(x => {
    try { pushNotification(x.username, 'company_request_done', '✅ 建檔申請已核可', `統編 ${r.taxId} 的「${master.name}」已建立企業主檔。之後輸入此統編會直接帶入正式名稱。`, x.contactId); } catch { /* ignore */ }
  });
  const { usersByName } = respAuthIndex();
  res.json({ success: true, companyId: master.id, created, cleared: ap.touched.length, request: CREQ.serialize(r, Date.now(), creqViewer(req), usersByName, userLabel) });
});

app.post('/api/company-requests/:id/reject', requireAuth, (req, res) => {
  if (!CREQ.enabled()) return creqOff(res);
  if (!isAdminOrMarketing(req)) return res.status(403).json({ error: '無權限（限行銷／管理員）' });
  const data = db.load();
  const r = (data.companyRequests || []).find(x => x.id === req.params.id);
  if (!r) return res.status(404).json({ error: '找不到此建檔申請' });
  if (r.status !== 'pending') return res.status(409).json({ error: '這筆申請已處理完畢', code: 'ALREADY_RESOLVED' });
  const v = CREQ.validateReject(req.body);
  if (!v.ok) return res.status(400).json({ error: v.error, code: v.code });
  const now = new Date().toISOString();
  const actor = req.session.user.username;
  const ap = CREQ.applyReject(data, r, actor, v.value, now);
  db.save(data);
  writeLog('COMPANY_REQUEST_REJECT', actor, r.taxId, `退回｜原因 ${ap.text}｜申請 ${r.id}`, req);
  ap.notify.forEach(x => {
    try { pushNotification(x.username, 'company_request_done', '↩️ 建檔申請被退回', `統編 ${r.taxId} 的建檔申請被退回：${ap.text}。請修正統編後重新送出（名片暫時不能送簽報價單、推送 SAP）。`, x.contactId); } catch { /* ignore */ }
  });
  const { usersByName } = respAuthIndex();
  res.json({ success: true, request: CREQ.serialize(r, Date.now(), creqViewer(req), usersByName, userLabel) });
});

app.post('/api/company-requests/:id/cancel', requireAuth, (req, res) => {
  if (!CREQ.enabled()) return creqOff(res);
  const data = db.load();
  const actor = req.session.user.username;
  const c = CREQ.cancelRequest(data, req.params.id, actor, new Date().toISOString());
  if (!c.ok) return res.status(c.status).json({ error: c.error });
  db.save(data);
  writeLog('COMPANY_REQUEST_CANCEL', actor, c.request.taxId, `申請人取消${c.fullyCancelled ? '（申請作廢）' : '（仍有其他申請人）'}｜名片保留待確認狀態｜申請 ${c.request.id}`, req);
  res.json({ success: true, fullyCancelled: c.fullyCancelled });
});

// ── 合約到期提醒 API ────────────────────────────────────
app.get('/api/contract-reminders', requireAuth, (req, res) => {
  const { username, role } = req.session.user;
  if (role === 'secretary') return res.json([]);   // 秘書不看合約

  const data = db.load();
  const auth = loadAuth();

  // 可視合約範圍一律走 getViewableOwners（原本自行硬寫階層，manager1 會看到全公司、
  // manager2 會看到全部業務，兩者都無視 BU 與組織線，是可見性破口）
  const owners = getViewableOwners(req, 'contracts');

  const contracts = (data.contracts || []).filter(c => owners.includes(c.owner) && !(MA.enabled() && c.type === 'SERVICE_MA'));   // MA_TRACKING=1：SERVICE_MA 由到期提醒規則處理，避免重複

  const today = new Date(); today.setHours(0, 0, 0, 0);

  // ── 套用與前端相同的 contractStatus 邏輯（共用 lib/notifActions.contractReminderStatus，與 poll-bundle 同一份）──
  const calcStatus = (c) => NTA.contractReminderStatus(c, today);

  const reminders = [];
  contracts.forEach(c => {
    const st = calcStatus(c);
    if (!st) return;

    const ownerUser = auth.users.find(u => u.username === c.owner);
    const ownerName = userLabel(ownerUser, c.owner);

    let title, body, icon;
    if (st.key === 'expired') {
      icon  = '🔴';
      title = `合約逾期：${c.company}`;
      body  = `${c.product || '合約'} 已逾期 ${st.days} 天，請盡速處理${role !== 'user' ? `（業務：${ownerName}）` : ''}`;
    } else if (st.key === 'urgent') {
      icon  = '🟠';
      title = `合約即將到期：${c.company}`;
      body  = `${c.product || '合約'} 剩餘 ${st.days} 天${st.isRenewed ? '（已續約）' : ''}到期${role !== 'user' ? `，業務：${ownerName}` : ''}`;
    } else {
      icon  = '🟡';
      title = `合約 90 天內到期：${c.company}`;
      body  = `${c.product || '合約'} 剩餘 ${st.days} 天${st.isRenewed ? '（已續約）' : ''}到期${role !== 'user' ? `，業務：${ownerName}` : ''}`;
    }

    reminders.push({
      id:         `contract_${c.id}`,
      type:       `contract_${st.key}`,
      title:      `${icon} ${title}`,
      body,
      days:       st.days,
      isRenewed:  st.isRenewed,
      contractId: c.id,
      contractType: c.type || 'ERP_MA',   // 鈴鐺點擊導向用（ERP_MA／SAP_MA／SERVICE_MA 各有自己的合約子頁）
      company:    c.company,
      product:    c.product || '',
      endDate:    c.endDate,
      renewDate:  c.renewDate || null,
      ownerName,
    });
  });

  // 排序：逾期 → urgent → expiring，同類型依天數升冪
  const ORDER = { expired: 0, contract_expired: 0, contract_urgent: 1, contract_expiring: 2 };
  reminders.sort((a, b) => (ORDER[a.type] ?? 9) - (ORDER[b.type] ?? 9) || a.days - b.days);

  // 本人已按「已處理」且迄日沒變的合約不再提醒（沒有任何紀錄時原陣列原樣回傳）
  res.json(NTA.filterDismissed(data.contractReminderDismissals, username, reminders));
});

// 動態合約到期提醒「已處理」：提醒是每次由合約即時推導的（沒有儲存的通知可刪），所以只記一筆旁路紀錄
// data.contractReminderDismissals[`${本人}|${合約 id}|${迄日}`] = ISO 時間；GET 端（poll-bundle、/api/contract-reminders）據此過濾。
// 鍵含迄日：合約續約改了迄日，鍵就對不上，提醒自動重新出現。只有「POST」會寫入與清理（上限 5000 筆、迄日早於今天 400 天以上者清掉）。
// 可視判斷與提醒本身完全相同（getViewableOwners('contracts')＋MA 開啟時排除 SERVICE_MA）；看不到、不存在、目前沒有提醒的合約一律同樣的 404，不洩漏合約是否存在。
// 只影響本人（鍵含 username），不改合約、不通知任何人，所以不寫稽核（與「標已讀」同性質的個人偏好）。
app.post('/api/contract-reminders/:id/dismiss', requireAuth, (req, res) => {
  const { username, role } = req.session.user;
  const NOT_FOUND = () => res.status(404).json({ error: '找不到這筆合約提醒（可能已處理、合約已刪除，或你沒有檢視權限）' });
  if (role === 'secretary') return NOT_FOUND();   // 秘書不看合約，也沒有合約提醒
  const id = req.params.id;
  if (!NTA.isValidId(id)) return NOT_FOUND();
  const data = db.load();
  const owners = getViewableOwners(req, 'contracts');
  const c = (data.contracts || []).find(x => x.id === id && owners.includes(x.owner) && !(MA.enabled() && x.type === 'SERVICE_MA'));
  if (!c) return NOT_FOUND();
  const today = new Date(); today.setHours(0, 0, 0, 0);
  if (!NTA.contractReminderStatus(c, today)) return NOT_FOUND();   // 目前沒有這筆提醒（已續約、尚未進入 90 天…）
  NTA.recordDismissal(data, username, c.id, c.endDate, new Date().toISOString());
  db.save(data);
  res.json({ success: true });
});

// ── 通知 API ─────────────────────────────────────────────
app.get('/api/notifications', requireAuth, (req, res) => {
  const username = req.session.user.username;
  const data = db.load();
  const list = MRR.scrub(req.session.user.role, (data.notifications || []).filter(n => n.to === username));
  res.json(list);
});

// ── 通知合併端點：notifications + contract-reminders + birthday-reminders ──
// 單次 db.load() 完成三組計算 + ETag 支援，省 Supabase egress
app.get('/api/poll-bundle', requireAuth, mailPollDrain, MRR.lazyMiddleware, (req, res) => {
  const username = req.session.user.username;
  const role     = req.session.user.role;
  // MA_TRACKING=1：到期提醒的補掃由上面的 MRR.lazyMiddleware 先做完；這裡做通知自動解除（可能寫入）與動態推導，再載入資料；關閉時回 null、什麼都不做
  const _maReminders = MRR.poll(req);
  const data = db.load();
  const auth = loadAuth();

  // ── 1. 一般通知 ──
  const notifications = MRR.scrub(role, (data.notifications || []).filter(n => n.to === username));   // MA_TRACKING 關閉或非秘書：原陣列原樣回傳

  // ── 2. 合約到期提醒 ──
  let contractReminders = [];
  if (role !== 'secretary') {
    // 同 /api/contract-reminders：一律走 getViewableOwners，不再自行硬寫階層
    const owners = getViewableOwners(req, 'contracts');
    // MA_TRACKING=1：SERVICE_MA 合約由『到期提醒規則』處理（鈴鐺的 maReminders），這裡排除避免重複提醒；ERP_MA／SAP_MA 與其他合約行為不變
    const contracts = (data.contracts || []).filter(c => owners.includes(c.owner) && !(MA.enabled() && c.type === 'SERVICE_MA'));
    const today = new Date(); today.setHours(0, 0, 0, 0);
    const calcStatus = (c) => NTA.contractReminderStatus(c, today);
    contracts.forEach(c => {
      const st = calcStatus(c);
      if (!st) return;
      const ownerUser = auth.users.find(u => u.username === c.owner);
      const ownerName = userLabel(ownerUser, c.owner);
      let title, body, icon;
      if (st.key === 'expired') {
        icon  = '🔴';
        title = `合約逾期：${c.company}`;
        body  = `${c.product || '合約'} 已逾期 ${st.days} 天，請盡速處理${role !== 'user' ? `（業務：${ownerName}）` : ''}`;
      } else if (st.key === 'urgent') {
        icon  = '🟠';
        title = `合約即將到期：${c.company}`;
        body  = `${c.product || '合約'} 剩餘 ${st.days} 天${st.isRenewed ? '（已續約）' : ''}到期${role !== 'user' ? `，業務：${ownerName}` : ''}`;
      } else {
        icon  = '🟡';
        title = `合約 90 天內到期：${c.company}`;
        body  = `${c.product || '合約'} 剩餘 ${st.days} 天${st.isRenewed ? '（已續約）' : ''}到期${role !== 'user' ? `，業務：${ownerName}` : ''}`;
      }
      contractReminders.push({
        id:         `contract_${c.id}`,
        type:       `contract_${st.key}`,
        title:      `${icon} ${title}`,
        body,
        days:       st.days,
        isRenewed:  st.isRenewed,
        contractId: c.id,
        contractType: c.type || 'ERP_MA',   // 同 /api/contract-reminders
        company:    c.company,
        product:    c.product || '',
        endDate:    c.endDate,
        renewDate:  c.renewDate || null,
        ownerName,
      });
    });
    const ORDER = { expired: 0, contract_expired: 0, contract_urgent: 1, contract_expiring: 2 };
    contractReminders.sort((a, b) => (ORDER[a.type] ?? 9) - (ORDER[b.type] ?? 9) || a.days - b.days);
    // 本人已按「已處理」且迄日沒變的合約不再提醒。必須在序列化與 ETag 計算之前過濾，才不會在處理後被 304 沿用舊內容；沒有任何紀錄時原陣列原樣回傳
    contractReminders = NTA.filterDismissed(data.contractReminderDismissals, username, contractReminders);
  }

  // ── 3. 生日提醒 ──
  let birthdayReminders = [];
  if (role !== 'secretary') {
    const days = parseInt(req.query.days) || 3;
    const owners = getViewableOwners(req, 'contacts');
    let contacts = (data.contacts || []).filter(c => !c.deleted && owners.includes(c.owner) && c.personalBirthday);
    contacts = filterByBu(req, contacts);
    const today = new Date(); today.setHours(0, 0, 0, 0);
    contacts.forEach(c => {
      const parts = c.personalBirthday.split('/').map(Number);
      if (parts.length < 2) return;
      const [mm, dd] = parts;
      if (!mm || !dd || mm < 1 || mm > 12 || dd < 1 || dd > 31) return;
      let bDate = new Date(today.getFullYear(), mm - 1, dd);
      if (bDate < today) bDate = new Date(today.getFullYear() + 1, mm - 1, dd);
      const diffDays = Math.round((bDate - today) / 86400000);
      if (diffDays < 0 || diffDays > days) return;
      const ownerUser = auth.users.find(u => u.username === c.owner);
      birthdayReminders.push({
        id:               c.id,
        name:             c.name,
        nameEn:           c.nameEn || '',
        company:          c.company || '',
        title:            c.title  || '',
        personalBirthday: c.personalBirthday,
        owner:            c.owner,
        ownerName:        userLabel(ownerUser, c.owner),
        daysLeft:         diffDays,
        birthdayFull:     `${bDate.getFullYear()}/${String(mm).padStart(2,'0')}/${String(dd).padStart(2,'0')}`
      });
    });
    birthdayReminders.sort((a, b) => a.daysLeft - b.daysLeft);
  }

  // ── 4. MA／License 到期提醒（MA_TRACKING=1 才有；動態推導，條件不再成立就自動消失）──
  const body = { notifications, contractReminders, birthdayReminders };
  if (_maReminders) body.maReminders = _maReminders;

  // ── 序列化 + ETag ──
  const json = JSON.stringify(body);
  const etag = 'W/"' + crypto.createHash('sha1').update(json).digest('base64').slice(0, 22) + '"';
  if (req.headers['if-none-match'] === etag) {
    res.set('ETag', etag);
    return res.status(304).end();
  }
  res.set('ETag', etag);
  res.set('Cache-Control', 'private, no-cache');
  res.type('application/json').send(json);
});

app.put('/api/notifications/:id/read', requireAuth, (req, res) => {
  const username = req.session.user.username;
  const data = db.load();
  if (!data.notifications) return res.json({ success: true });
  const n = data.notifications.find(n => n.id === req.params.id && n.to === username);
  if (n) { n.read = true; db.save(data); }
  res.json({ success: true });
});

app.put('/api/notifications/read-all', requireAuth, (req, res) => {
  const username = req.session.user.username;
  const data = db.load();
  if (!data.notifications) return res.json({ success: true });
  data.notifications.filter(n => n.to === username).forEach(n => n.read = true);
  db.save(data);
  res.json({ success: true });
});

// 清除（解除）通知：只能動「自己的」。已讀只是取消未讀樣式、項目仍留在清單；使用者要把處理完的通知移走就用這兩支。
// 不自動刪除已讀（避免誤刪歷史）。通知本身不是稽核資料，所以不寫稽核。注意 /read 必須先於 /:id 註冊（否則 "read" 會被當成通知 id）。
app.delete('/api/notifications/read', requireAuth, (req, res) => {
  const username = req.session.user.username;
  const data = db.load();
  const removed = NTA.removeRead(data, username);
  if (removed) db.save(data);
  res.json({ success: true, removed });
});

app.delete('/api/notifications/:id', requireAuth, (req, res) => {
  const username = req.session.user.username;
  const data = db.load();
  // 找不到與「不是自己的」回同一個 404，不洩漏他人通知是否存在
  if (!NTA.removeNotification(data, req.params.id, username)) return res.status(404).json({ error: '找不到這則通知' });
  db.save(data);
  res.json({ success: true });
});

// ── 帳務管理：應收帳款 CRUD ───────────────────────────────
app.get('/api/receivables', requireAuth, (req, res) => {
  const role = req.session.user.role;
  if (role === 'secretary') return res.json([]);
  const owners = getViewableOwners(req, 'receivables');
  const data = db.load();
  res.json((data.receivables || []).filter(r => owners.includes(r.owner)));
});

app.post('/api/receivables', requireAuth, (req, res) => {
  const owner = req.session.user.username;
  const data = db.load();
  if (!data.receivables) data.receivables = [];
  const item = {
    id: uuidv4(), owner,
    company:     req.body.company     || '',
    contactName: req.body.contactName || '',
    invoiceNo:   req.body.invoiceNo   || '',
    invoiceDate: req.body.invoiceDate || '',
    dueDate:     req.body.dueDate     || '',
    amount:      parseFloat(req.body.amount) || 0,
    paidAmount:  parseFloat(req.body.paidAmount) || 0,
    currency:    req.body.currency    || 'NTD',
    note:        req.body.note        || '',
    status:      'pending',
    createdAt:   new Date().toISOString()
  };
  data.receivables.push(item);
  db.save(data);
  writeLog('CREATE_RECEIVABLE', owner, item.company,
    `發票:${item.invoiceNo} 金額:${item.amount}`, req);
  res.status(201).json(item);
});

app.put('/api/receivables/:id', requireAuth, (req, res) => {
  const owner = req.session.user.username;
  const data = db.load();
  const idx = (data.receivables || []).findIndex(r => r.id === req.params.id && r.owner === owner);
  if (idx === -1) return res.status(404).json({ error: '找不到此帳款' });
  data.receivables[idx] = { ...data.receivables[idx], ...pickFields(req.body, RECEIVABLE_FIELDS), id: req.params.id, owner };
  if (req.body.amount !== undefined) data.receivables[idx].amount = parseFloat(req.body.amount) || 0;
  if (req.body.paidAmount !== undefined) data.receivables[idx].paidAmount = parseFloat(req.body.paidAmount) || 0;
  db.save(data);
  writeLog('UPDATE_RECEIVABLE', owner, data.receivables[idx].company,
    `發票:${data.receivables[idx].invoiceNo} 狀態:${data.receivables[idx].status}`, req);
  res.json(data.receivables[idx]);
});

app.delete('/api/receivables/:id', requireAuth, (req, res) => {
  const owner = req.session.user.username;
  const data = db.load();
  const r = (data.receivables || []).find(r => r.id === req.params.id && r.owner === owner);
  data.receivables = (data.receivables || []).filter(r => !(r.id === req.params.id && r.owner === owner));
  db.save(data);
  if (r) writeLog('DELETE_RECEIVABLE', owner, r.company, `發票:${r.invoiceNo}`, req);
  res.json({ success: true });
});

// ── 異質系統整合：連線設定（SAP Sales Cloud V2 等）─────────────
// 僅 admin。機敏欄位（password / clientSecret）以 AES-256-GCM 加密存，永不回傳明碼。
// 目前僅「連線設定」：欄位對照 / 推送 / 紀錄為後續階段。
const INTEGRATION_SECRET_FIELDS = ['password', 'clientSecret'];

// 回給前端時遮蔽機敏值：password → hasPassword(boolean)，不外洩密文或明碼
function maskIntegration(it) {
  if (!it) return it;
  const out = { ...it };
  INTEGRATION_SECRET_FIELDS.forEach(f => {
    out['has' + f.charAt(0).toUpperCase() + f.slice(1)] = !!it[f];
    delete out[f];
  });
  return out;
}

// ── 已存機敏值不得被送往「被改掉的目標」（SEC-08b）──
// 密碼（Basic）會隨請求送到 Base URL；clientSecret（OAuth）送到 Token Endpoint，換到的 token 再送到 Base URL。
// 若網址的來源（協定＋主機＋埠）被改掉，而這次沒有同時提供新的機敏值，已存的舊值就會被送到新位址（被盜管理員 session 的外洩路徑）。
// 規則：來源有變 → 受影響的已存機敏值視為「失效」：目前認證方式需要的那一個必須重新輸入（否則存檔／測試回 400），用不到的直接清掉。
function integOrigin(u) {
  const t = String(u || '').trim();
  if (!t) return '';
  try { const x = new URL(t); return (x.protocol + '//' + x.host).toLowerCase(); } catch { return t.toLowerCase(); }
}
// 這個已存機敏值（field）在新的 baseUrl／tokenEndpoint 下是否失效。prev 為已存設定；沒有已存值就沒有東西可外洩
function integSecretTainted(prev, field, baseUrl, tokenEndpoint) {
  if (!prev || !prev[field]) return false;
  const baseChanged = integOrigin(prev.baseUrl) !== integOrigin(baseUrl);
  const tokChanged = integOrigin(prev.tokenEndpoint) !== integOrigin(tokenEndpoint);
  return field === 'password' ? baseChanged : (baseChanged || tokChanged);
}
const INTEG_SECRET_NEEDED = { basic: 'password', oauth: 'clientSecret' };
const INTEG_REENTER_MSG = 'Base URL 或 Token Endpoint 的主機已變更：為避免已儲存的密碼被送到新位址，請同時重新輸入密碼（OAuth 為 Client Secret）';

app.get('/api/admin/integrations', requireAdmin, (req, res) => {
  const data = db.load();
  res.json((data.integrations || []).map(maskIntegration));
});

// 新增 / 更新連線（單一 SAP 連線：以 id 或 type 比對既有）
app.post('/api/admin/integrations', requireAdmin, (req, res) => {
  const operator = req.session.user.username;
  const data = db.load();
  if (!Array.isArray(data.integrations)) data.integrations = [];
  const b = req.body || {};
  const now = new Date().toISOString();

  let idx = -1;
  if (b.id) idx = data.integrations.findIndex(x => x.id === b.id);
  if (idx === -1 && b.type) idx = data.integrations.findIndex(x => x.type === b.type);
  const prev = idx >= 0 ? data.integrations[idx] : null;

  const pick = (k, def) => (b[k] != null ? b[k] : (prev ? prev[k] : def));
  const item = {
    id:            prev ? prev.id : uuidv4(),
    type:          pick('type', 'sap-sales-cloud-v2') || 'sap-sales-cloud-v2',
    name:          (pick('name', 'SAP Sales Cloud V2') || 'SAP Sales Cloud V2'),
    enabled:       b.enabled != null ? !!b.enabled : (prev ? !!prev.enabled : false),
    baseUrl:       String(pick('baseUrl', '') || '').trim().replace(/\/+$/, ''),
    authType:      pick('authType', 'basic') || 'basic',
    username:      String(pick('username', '') || ''),
    clientId:      String(pick('clientId', '') || ''),
    tokenEndpoint: String(pick('tokenEndpoint', '') || '').trim(),
    // 機敏欄位：預設沿用舊密文；前端有填新值才重新加密
    password:      prev ? (prev.password || '') : '',
    clientSecret:  prev ? (prev.clientSecret || '') : '',
    createdAt:     prev ? prev.createdAt : now,
    updatedAt:     now,
    updatedBy:     operator,
  };

  INTEGRATION_SECRET_FIELDS.forEach(f => {
    if (typeof b[f] === 'string' && b[f] !== '') {
      try { item[f] = secretBox.encrypt(b[f]); }
      catch (e) { console.error('[integrations] 加密失敗', f, e.message); }
    }
  });
  // SEC-08b：目標來源變了但沒重新輸入的機敏值 → 需要的那個擋下（400），用不到的清掉（見上方 integSecretTainted）
  if (prev) {
    for (const f of INTEGRATION_SECRET_FIELDS) {
      if (typeof b[f] === 'string' && b[f] !== '') continue;
      if (!integSecretTainted(prev, f, item.baseUrl, item.tokenEndpoint)) continue;
      if (INTEG_SECRET_NEEDED[item.authType] === f) return res.status(400).json({ error: INTEG_REENTER_MSG, code: 'SECRET_REENTRY_REQUIRED' });
      item[f] = '';
    }
  }

  if (idx >= 0) data.integrations[idx] = item;
  else data.integrations.push(item);
  db.save(data);
  // 異動前→後（只列非機敏欄位；密碼／clientSecret 只標示「已更新」，絕不寫值或密文）
  const intDiffs = prev ? AD.fieldDiff(prev, item, [
    { key: 'name', label: '名稱' }, { key: 'enabled', label: '啟用' }, { key: 'baseUrl', label: 'baseUrl' }, { key: 'authType', label: '認證方式' },
    { key: 'username', label: '使用者名稱' }, { key: 'clientId', label: 'clientId' }, { key: 'tokenEndpoint', label: 'tokenEndpoint' },
  ]) : [`新增整合：baseUrl=${AD.show(item.baseUrl, 80)}、使用者=${AD.show(item.username)}`];
  INTEGRATION_SECRET_FIELDS.forEach(f => { if (typeof b[f] === 'string' && b[f] !== '' && (!prev || prev[f] !== item[f])) intDiffs.push(`${f} 已更新（值不記錄）`); });
  writeLog('SAVE_INTEGRATION', operator, item.name,
    AD.joinCapped(intDiffs, { prefix: `type:${item.type} enabled:${item.enabled} auth:${item.authType}｜異動：` }) + (intDiffs.length ? '' : '無欄位變更'), req);
  res.json(maskIntegration(item));
});

// ── 整合 URL 的 SSRF 防護（SEC-08）──────────────────────────
// 管理員設定的 Base URL／Token Endpoint 由伺服器端發出請求；被盜的管理員 session 可借 Vercel 出口探測內網或雲端 metadata。
// 整合區（測試連線、sap-inspect、推送 SAP）所有外連一律走 integFetch（lib/safeUrl.js 的 safeFetch，與稽核錨點 webhook 共用同一套檢查）：
//   只允許 https、不可帶帳密、連接埠白名單（預設 443）、DNS 解析後每個位址都必須是公開位址、連線釘在驗證過的 IP、
//   轉址每一跳重新檢查（最多 3 跳）、整體逾時 10 秒、回應上限 5MB。不合格回 400＋中文訊息（不回顯網址內容）。
// 環境變數 INTEGRATION_URL_PORTS（逗號分隔，預設 443）：SAP 租戶若用非 443 的連接埠才需要設定。
// 新增整合相關外連請用 integFetch，不要用全域 fetch（scripts/check-safe-url.js 的靜態守門會變紅）。
const INTEGRATION_FETCH_OPTS = { ports: SU.parsePorts(process.env.INTEGRATION_URL_PORTS), timeoutMs: 10000 };
function integFetch(url, init) { return SU.safeFetch(url, init, INTEGRATION_FETCH_OPTS); }
// 回 null 表示通過；否則回中文原因（label 例如 'Base URL'）。含 DNS 檢查，所以是 async。
async function checkIntegrationUrl(url, label) {
  const v = await SU.validateUrl(String(url || ''), INTEGRATION_FETCH_OPTS);
  return v.ok ? null : `${label} 不符合安全規定：${v.message}`;
}

// 測試連線：伺服器端對 SAP 發一筆認證查詢，回報結果（不寫入、不送客戶資料）
app.post('/api/admin/integrations/test', requireAdmin, async (req, res) => {
  const b = req.body || {};
  const data = db.load();
  let stored = null;
  if (b.id) stored = (data.integrations || []).find(x => x.id === b.id);
  if (!stored && b.type) stored = (data.integrations || []).find(x => x.type === b.type);

  const baseUrl = String((b.baseUrl != null ? b.baseUrl : (stored && stored.baseUrl)) || '').trim().replace(/\/+$/, '');
  const authType = b.authType || (stored && stored.authType) || 'basic';
  if (!baseUrl) return res.json({ ok: false, reason: '缺少 Base URL' });
  { const bad = await checkIntegrationUrl(baseUrl, 'Base URL'); if (bad) return res.status(400).json({ ok: false, error: bad, reason: bad }); }

  // 機敏值：前端有填用前端的；否則解密存檔值
  const resolveSecret = (field) => {
    if (typeof b[field] === 'string' && b[field] !== '') return b[field];
    // SEC-08b：目標來源被改掉時，不拿已存的舊機敏值去送（見 integSecretTainted）
    if (stored && stored[field] && !integSecretTainted(stored, field, baseUrl, String((b.tokenEndpoint != null ? b.tokenEndpoint : stored.tokenEndpoint) || '').trim())) { try { return secretBox.decrypt(stored[field]); } catch { return ''; } }
    return '';
  };
  const _needF = INTEG_SECRET_NEEDED[authType];
  if (stored && _needF && !(typeof b[_needF] === 'string' && b[_needF] !== '') && integSecretTainted(stored, _needF, baseUrl, String((b.tokenEndpoint != null ? b.tokenEndpoint : stored.tokenEndpoint) || '').trim()))
    return res.status(400).json({ ok: false, error: INTEG_REENTER_MSG, reason: INTEG_REENTER_MSG, code: 'SECRET_REENTRY_REQUIRED' });
  const username      = b.username != null ? b.username : ((stored && stored.username) || '');
  const password      = resolveSecret('password');
  const clientId      = b.clientId != null ? b.clientId : ((stored && stored.clientId) || '');
  const clientSecret  = resolveSecret('clientSecret');
  const tokenEndpoint = String((b.tokenEndpoint != null ? b.tokenEndpoint : (stored && stored.tokenEndpoint)) || '').trim();

  let authHeader = '';
  if (authType === 'basic') {
    if (!username || !password) return res.json({ ok: false, reason: '帳號或密碼未填' });
    authHeader = 'Basic ' + Buffer.from(username + ':' + password).toString('base64');
  } else if (authType === 'oauth') {
    if (!tokenEndpoint || !clientId || !clientSecret)
      return res.json({ ok: false, reason: 'OAuth 參數不完整（需 Token Endpoint / Client ID / Client Secret）' });
    { const bad = await checkIntegrationUrl(tokenEndpoint, 'Token Endpoint'); if (bad) return res.status(400).json({ ok: false, error: bad, reason: bad }); }
    let tokenResp;
    try {
      tokenResp = await integFetch(tokenEndpoint, {
        method: 'POST',
        headers: {
          'Authorization': 'Basic ' + Buffer.from(clientId + ':' + clientSecret).toString('base64'),
          'Content-Type': 'application/x-www-form-urlencoded',
          'Accept': 'application/json',
        },
        body: 'grant_type=client_credentials',
        signal: AbortSignal.timeout(8000),
      });
    } catch (e) {
      return res.json({ ok: false, reason: e.name === 'TimeoutError' ? 'Token Endpoint 連線逾時' : '無法連線 Token Endpoint：' + e.message });
    }
    const ttext = await tokenResp.text();
    let tjson = null; try { tjson = JSON.parse(ttext); } catch {}
    if (!tokenResp.ok || !tjson || !tjson.access_token)
      return res.json({ ok: false, status: tokenResp.status, reason: 'OAuth 取得 token 失敗（HTTP ' + tokenResp.status + '）' });
    authHeader = 'Bearer ' + tjson.access_token;
  } else {
    return res.json({ ok: false, reason: '不支援的認證方式：' + authType });
  }

  // 對 Account service 打一筆輕量查詢（$top=1）
  const url = baseUrl + '/sap/c4c/api/v1/account-service/accounts?$top=1';
  let r;
  try {
    r = await integFetch(url, { headers: { 'Authorization': authHeader, 'Accept': 'application/json' }, signal: AbortSignal.timeout(8000) });
  } catch (e) {
    return res.json({ ok: false, reason: e.name === 'TimeoutError' ? '連線逾時（8 秒）' : '無法連線：' + e.message });
  }
  if (!r.ok) {
    const reason = r.status === 401 ? '認證失敗（帳密 / 權限不符）'
                 : r.status === 403 ? '權限不足（API User 缺 Account 權限）'
                 : r.status === 404 ? 'Base URL 或 API 路徑不存在'
                 : 'HTTP ' + r.status;
    return res.json({ ok: false, status: r.status, reason });
  }
  const text = await r.text();           // 防呆：不直接 r.json()
  let body = null; try { body = JSON.parse(text); } catch {}
  return res.json({ ok: true, status: r.status, note: body ? '已成功取得 Account 回應' : '連線成功（回應非 JSON）' });
});

// ── 異質系統整合：查詢 SAP 欄位代碼（暫時用，確認 roleCode / identificationTypeCode）──
app.get('/api/admin/integrations/sap-inspect', requireAdmin, async (req, res) => {
  const data = db.load();
  const config = (data.integrations || []).find(x => x.type === 'sap-sales-cloud-v2');
  if (!config || !config.enabled) return res.status(400).json({ error: '連線未啟用' });
  const baseUrl = config.baseUrl;
  if (!baseUrl) return res.status(400).json({ error: '缺少 Base URL' });
  { const bad = await checkIntegrationUrl(baseUrl, 'Base URL'); if (bad) return res.status(400).json({ error: bad }); }
  if (config.authType !== 'basic') return res.status(400).json({ error: '僅支援 Basic 認證' });
  const pw = config.password ? (() => { try { return secretBox.decrypt(config.password); } catch { return ''; } })() : '';
  if (!config.username || !pw) return res.status(400).json({ error: '帳號或密碼未設定' });
  const auth = 'Basic ' + Buffer.from(config.username + ':' + pw).toString('base64');

  try {
    const headers = { Authorization: auth, Accept: 'application/json' };

    // 查前 3 筆 Account 的 customerRole 和 identifications
    const rAcc = await integFetch(`${baseUrl}/sap/c4c/api/v1/account-service/accounts?$top=3&$select=id,firstLineName,customerRole,identifications`, { headers });
    const tAcc = await rAcc.text();
    let bAcc = null; try { bAcc = JSON.parse(tAcc); } catch {}
    const accounts = (bAcc?.value || bAcc?.d?.results || bAcc?.data || []).map(a => ({
      id: a.id, name: a.firstLineName, customerRole: a.customerRole, identifications: a.identifications,
    }));

    // 找有 identifications 的 Account（掃前 50 筆取第一個有值的）
    let sampleWithId = null;
    const rScan = await integFetch(`${baseUrl}/sap/c4c/api/v1/account-service/accounts?$top=50&$select=id,firstLineName,identifications`, { headers });
    if (rScan.ok) {
      const tScan = await rScan.text();
      let bScan = null; try { bScan = JSON.parse(tScan); } catch {}
      const all = bScan?.value || bScan?.d?.results || bScan?.data || [];
      sampleWithId = all.find(a => Array.isArray(a.identifications) && a.identifications.length > 0) || null;
      if (sampleWithId) sampleWithId = { id: sampleWithId.id, name: sampleWithId.firstLineName, identifications: sampleWithId.identifications };
    }

    // 嘗試 OData 識別類型代碼清單
    let idTypesMeta = null;
    const metaEps = [
      '/sap/c4c/odata/v1/c4codata/IdentificationTypeCodeCollection?$top=20&$format=json',
      '/sap/c4c/odata/v1/businesspartner/IdentificationTypeCodeCollection?$top=20&$format=json',
    ];
    for (const ep of metaEps) {
      try {
        const r2 = await integFetch(baseUrl + ep, { headers });
        if (r2.ok) { const t2 = await r2.text(); try { idTypesMeta = { endpoint: ep, data: JSON.parse(t2) }; break; } catch {} }
      } catch {}
    }

    // 抓一筆完整 Account（不 $select）看真實欄位結構：externalIds / defaultAddress 等
    let fullAccount = null;
    const rFull = await integFetch(`${baseUrl}/sap/c4c/api/v1/account-service/accounts?$top=1`, { headers });
    if (rFull.ok) {
      const tFull = await rFull.text();
      let bFull = null; try { bFull = JSON.parse(tFull); } catch {}
      const arr = bFull?.value || bFull?.d?.results || bFull?.data || [];
      fullAccount = arr[0] || null;
    }

    // 探測正確的 Contact 端點路徑（GET 各候選，回傳 JSON=可用，HTML=路徑錯誤）
    const contactCandidates = [
      '/sap/c4c/api/v1/contact-service/contacts',
      '/sap/c4c/api/v1/contactperson-service/contactPersons',
      '/sap/c4c/api/v1/contactperson-service/contactpersons',
      '/sap/c4c/api/v1/contact-service/contactPersons',
      '/sap/c4c/api/v1/contactperson-service/contacts',
      '/sap/c4c/api/v1/individualcustomer-service/individualCustomers',
      '/sap/c4c/api/v1/contact-person-service/contactPersons',
    ];
    const contactProbe = [];
    for (const ep of contactCandidates) {
      try {
        const rp = await integFetch(`${baseUrl}${ep}?$top=1`, { headers });
        const tp = (await rp.text()).trim();
        const isJson = tp.startsWith('{') || tp.startsWith('[');
        contactProbe.push({ endpoint: ep, status: rp.status, isJson, sample: isJson ? tp.slice(0, 200) : tp.slice(0, 60) });
      } catch (e) {
        contactProbe.push({ endpoint: ep, status: 'ERR', isJson: false, sample: e.message });
      }
    }

    // 抓真實 contactPerson 看 eMail / 帳號關聯 / 職稱 等欄位真實結構
    let fullContact = null, contactWithEmail = null, contactKeys = [];
    const rC = await integFetch(`${baseUrl}/sap/c4c/api/v1/contact-person-service/contactPersons?$top=20`, { headers });
    if (rC.ok) {
      const tC = await rC.text();
      let bC = null; try { bC = JSON.parse(tC); } catch {}
      const arr = bC?.value || bC?.d?.results || bC?.data || [];
      fullContact = arr[0] || null;
      const keySet = new Set();
      for (const c of arr) Object.keys(c || {}).forEach(k => keySet.add(k));
      contactKeys = [...keySet];
      contactWithEmail = arr.find(c => JSON.stringify(c).match(/mail|@/i)) || null;
    }

    // 探測 Account 地址結構（用已知有地址的帳號 新東陽 019d2d14...，從名片 accountId 得知）
    const addrAcctId = '019d2d14-d1fd-7225-aede-063c549b7947';
    let addressProbe = [];
    const addrEps = [
      `/sap/c4c/api/v1/account-service/accounts/${addrAcctId}/addresses`,
      `/sap/c4c/api/v1/account-service/accounts/${addrAcctId}?$expand=addresses`,
      `/sap/c4c/api/v1/account-service/accounts/${addrAcctId}/defaultAddress`,
    ];
    for (const ep of addrEps) {
      try {
        const ra = await integFetch(baseUrl + ep, { headers });
        const ta = (await ra.text()).trim();
        const isJson = ta.startsWith('{') || ta.startsWith('[');
        addressProbe.push({ endpoint: ep, status: ra.status, isJson, sample: isJson ? ta.slice(0, 600) : ta.slice(0, 50) });
      } catch (e) {
        addressProbe.push({ endpoint: ep, status: 'ERR', isJson: false, sample: e.message });
      }
    }

    return res.json({ ok: true, accounts, sampleWithId, idTypesMeta, fullAccount, contactProbe, fullContact, contactWithEmail, contactKeys, addressProbe });
  } catch (e) {
    return res.status(500).json({ error: e.message });
  }
});

// 從 SAP 建立(POST)回應中盡力擷取新物件 ID：回應主體 → Location 標頭 → 內文 UUID
function extractSapId(rawText, headers) {
  let jb = null; try { jb = JSON.parse(rawText); } catch {}
  const fromBody = jb?.id || jb?.value?.id || jb?.d?.id || jb?.accountID || jb?.contactID || jb?.ID;
  if (fromBody) return fromBody;
  const loc = headers && typeof headers.get === 'function' ? (headers.get('location') || '') : '';
  const fromLoc = loc.split('?')[0].split('/').filter(Boolean).pop();
  if (fromLoc && /[0-9a-f-]{8,}/i.test(fromLoc)) return fromLoc;
  const m = (rawText || '').match(/[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}/i);
  return m ? m[0] : null;
}

// 確保 SAP Account 至少有一筆預設地址（Contact 掛載 workplace 需 org 有地址，否則 missingOrgAddressInfo）。
// 地址為 /accounts/{id}/addresses 子資源；已有地址則略過（idempotent，重推不重複建立）。
// SAP 規則：有 street 就必須有 postalCode。台灣名片地址多無郵遞區號 → 以候選序列降級嘗試直到成功。
async function ensureAccountAddress(baseUrl, auth, sapAccId, addressText) {
  const base = `${baseUrl}/sap/c4c/api/v1/account-service/accounts/${sapAccId}/addresses`;
  const s = String(addressText || '').trim();
  const lead = s.match(/^(\d{3,6})\b[\s,]*/);          // 開頭若有 3~6 碼數字，視為郵遞區號
  const candidates = [];
  if (lead) candidates.push({ isDefaultAddress: true, country: 'TW', postalCode: lead[1].slice(0, 5), streetPrefixName: (s.slice(lead[0].length).trim() || s).slice(0, 240) });
  candidates.push({ isDefaultAddress: true, country: 'TW', cityName: s.slice(0, 120) });   // 地址放 cityName（非 street，避開 postalCode 必填）
  candidates.push({ isDefaultAddress: true, country: 'TW' });                               // 最低限度：僅國別
  try {
    const rg = await integFetch(`${base}?$top=1`, { headers: { Authorization: auth, Accept: 'application/json' }, signal: AbortSignal.timeout(10000) });
    if (rg.ok) {
      let bg = null; try { bg = JSON.parse(await rg.text()); } catch {}
      const existing = bg?.value || bg?.d?.results || bg?.data || [];
      if (existing.length > 0) return { ok: true, created: false };
    }
    let last = '';
    for (const body of candidates) {
      const rp = await integFetch(base, {
        method: 'POST',
        headers: { Authorization: auth, 'Content-Type': 'application/json', Accept: 'application/json' },
        body: JSON.stringify(body),
        signal: AbortSignal.timeout(10000),
      });
      const tp = await rp.text();
      if (rp.ok) return { ok: true, created: true, used: Object.keys(body).join(',') };
      last = `HTTP ${rp.status}: ${tp.slice(0, 160)}`;
    }
    return { ok: false, resp: last };
  } catch (e) { return { ok: false, error: e.message }; }
}

// ── 異質系統整合：欄位對照（SAP Sales Cloud V2）──────────────
const SAP_DEFAULT_MAPPING = {
  account: {
    customerRole: '',
    identificationType: '',
    fields: [
      { crmField: 'name',     sapField: 'firstLineName',    label: '公司名稱', mode: 'direct', push: true,  isKey: false, locked: true  },
      { crmField: 'taxId',    sapField: 'identifications',  label: '統一編號', mode: 'direct', push: true,  isKey: true,  locked: true  },
      { crmField: 'industry', sapField: 'industrialSector', label: '產業',    mode: 'lookup', push: true,  isKey: false, locked: false },
      { crmField: 'address',  sapField: 'defaultAddress',   label: '地址',    mode: 'direct', push: false, isKey: false, locked: false },
    ],
    industryMap: [],
  },
  contact: {
    fields: [
      { crmField: 'name',  sapField: 'familyName',          label: '姓名',  mode: 'direct', push: true,  locked: true  },
      { crmField: 'title', sapField: 'functionalTitleName', label: '職稱',  mode: 'direct', push: true,  locked: false },
      { crmField: 'email', sapField: 'eMail',               label: 'Email', mode: 'direct', push: true,  locked: false },
    ],
  },
};

app.get('/api/admin/integrations/mappings', requireAdmin, (req, res) => {
  const data = db.load();
  const m = ((data.integrationMappings || {})['sap-sales-cloud-v2']) || {};
  const mergeFields = (defaults, stored) => {
    if (!Array.isArray(stored) || !stored.length) return defaults.map(d => ({ ...d }));
    return defaults.map(d => { const s = stored.find(x => x.crmField === d.crmField); return { ...d, push: s ? !!s.push : d.push }; });
  };
  res.json({
    account: {
      customerRole:       m.account?.customerRole       ?? '',
      identificationType: m.account?.identificationType ?? '',
      fields:     mergeFields(SAP_DEFAULT_MAPPING.account.fields,   m.account?.fields),
      industryMap: Array.isArray(m.account?.industryMap) ? m.account.industryMap : [],
    },
    contact: {
      fields: mergeFields(SAP_DEFAULT_MAPPING.contact.fields, m.contact?.fields),
    },
    updatedAt: m.updatedAt || null,
    updatedBy: m.updatedBy || null,
  });
});

app.post('/api/admin/integrations/mappings', requireAdmin, (req, res) => {
  const operator = req.session.user.username;
  const data = db.load();
  if (!data.integrationMappings) data.integrationMappings = {};
  const b = req.body || {};
  const now = new Date().toISOString();
  data.integrationMappings['sap-sales-cloud-v2'] = {
    account: {
      customerRole:       String(b.account?.customerRole || '').trim(),
      identificationType: String(b.account?.identificationType || '').trim(),
      fields: Array.isArray(b.account?.fields) ? b.account.fields : SAP_DEFAULT_MAPPING.account.fields.map(f => ({ ...f })),
      industryMap: Array.isArray(b.account?.industryMap) ? b.account.industryMap.filter(r => r.crmValue || r.sapCode) : [],
    },
    contact: {
      fields: Array.isArray(b.contact?.fields) ? b.contact.fields : SAP_DEFAULT_MAPPING.contact.fields.map(f => ({ ...f })),
    },
    updatedAt: now,
    updatedBy: operator,
  };
  db.save(data);
  writeLog('SAVE_INTEGRATION_MAPPINGS', operator, 'system', 'SAP Sales Cloud V2 欄位對照已更新', req);
  res.json({ success: true, updatedAt: now });
});

// ── 異質系統整合：推送預覽 ────────────────────────────────────
app.get('/api/admin/integrations/push/preview', requireAdmin, (req, res) => {
  const data = db.load();
  const config = (data.integrations || []).find(x => x.type === 'sap-sales-cloud-v2');
  if (!config)         return res.json({ ok: false, reason: '尚未設定連線，請至「連線設定」分頁填入' });
  if (!config.enabled) return res.json({ ok: false, reason: '連線未啟用，請至「連線設定」分頁開啟' });
  const linkedIds = new Set((data.integrationLinks || []).filter(l => l.crmType === 'company').map(l => l.crmId));
  const all = (data.companies || []).filter(c => !c.deleted && c.taxId);
  res.json({
    ok: true,
    toCreate: all.filter(c => !linkedIds.has(c.id)).length,
    toUpdate: all.filter(c =>  linkedIds.has(c.id)).length,
    total:    all.length,
    list: all.map(c => ({ id: c.id, name: c.name, taxId: c.taxId, industry: c.industry || '', isNew: !linkedIds.has(c.id) })),
  });
});

// ── 異質系統整合：批次推送（每次最多 10 家，前端循環呼叫）──────
app.post('/api/admin/integrations/push/batch', requireAdmin, async (req, res) => {
  const operator = req.session.user.username;
  const b = req.body || {};
  const companyIds = Array.isArray(b.companyIds) ? b.companyIds.slice(0, 10) : [];
  if (!companyIds.length) return res.json({ pushed: 0, failed: 0, records: [], logId: null });

  const data = db.load();
  // 建檔申請尚未通過（待確認／被退回）的公司不能推送 SAP（COMPANY_REQUESTS=off 時不檢查；放在建立推送紀錄之前，擋下時不留空紀錄）
  if (CREQ.enabled()) {
    const _blk = CREQ.blockForSapCompanies(data, (data.companies || []).filter(c => companyIds.includes(c.id) && !c.deleted));
    if (_blk) return res.status(409).json({ error: _blk.message, code: _blk.code, companies: _blk.names });
  }

  const config = (data.integrations || []).find(x => x.type === 'sap-sales-cloud-v2');
  if (!config || !config.enabled) return res.status(400).json({ error: '連線未啟用' });
  const baseUrl = config.baseUrl;
  if (!baseUrl) return res.status(400).json({ error: '缺少 Base URL' });
  { const bad = await checkIntegrationUrl(baseUrl, 'Base URL'); if (bad) return res.status(400).json({ error: bad }); }
  if (config.authType !== 'basic') return res.status(400).json({ error: 'OAuth 批次推送尚未支援，請改用 Basic 認證' });
  const pw = config.password ? (() => { try { return secretBox.decrypt(config.password); } catch { return ''; } })() : '';
  if (!config.username || !pw) return res.status(400).json({ error: '帳號或密碼未設定' });
  const auth = 'Basic ' + Buffer.from(config.username + ':' + pw).toString('base64');

  const mc = ((data.integrationMappings || {})['sap-sales-cloud-v2']) || {};
  const accF   = mc.account?.fields    || SAP_DEFAULT_MAPPING.account.fields;
  const conF   = mc.contact?.fields    || SAP_DEFAULT_MAPPING.contact.fields;
  const role   = (mc.account?.customerRole || '').trim();
  const idType = (mc.account?.identificationType || '').trim();
  const indMap = Object.fromEntries((mc.account?.industryMap || []).filter(r => r.crmValue && r.sapCode).map(r => [r.crmValue, r.sapCode]));
  const on = (field, list) => list.some(f => f.crmField === field && f.push !== false);

  // 前置驗證：customerRole 為 SAP 必填；identificationTypeCode 選填（未填則跳過統編欄位）
  if (!role) return res.status(400).json({ error: '推送前請至「欄位對照」填入 customerRole 角色碼' });

  if (!data.integrationLinks) data.integrationLinks = [];
  if (!data.integrationLogs)  data.integrationLogs  = [];
  const logId    = uuidv4();
  const logEntry = { id: logId, integrationId: config.id, startedAt: new Date().toISOString(), endedAt: null, operator, pushed: 0, failed: 0, records: [] };
  data.integrationLogs.unshift(logEntry);
  if (data.integrationLogs.length > 200) data.integrationLogs.length = 200;

  const companies = (data.companies || []).filter(c => companyIds.includes(c.id) && !c.deleted);
  for (const co of companies) {
    const eA = data.integrationLinks.find(l => l.crmType === 'company' && l.crmId === co.id && l.integrationId === config.id);
    const linkedA = !!(eA && eA.sapId);   // 只有真的有 SAP ID 才算已連結（避免 sapId:null 的殘留對照誤判為更新）
    const ap = {};
    if (on('name',     accF)) ap.firstLineName = co.name || '';
    if (on('taxId', accF) && co.taxId && idType) ap.identifications = [{ type: idType, identificationId: co.taxId }];
    if (on('industry', accF) && co.industry && indMap[co.industry]) ap.industrialSector = indMap[co.industry];
    // 地址非帳號本體欄位，而是 /accounts/{id}/addresses 子資源；於帳號 upsert 成功後另行 ensureAccountAddress 建立
    if (role) ap.customerRole = role;
    ap.country = 'TW';
    // SAP V2 的 externalIds 屬「外部 ID 對應」子系統，需先註冊 Communication System 才能寫入（否則 localIdMissing 400）；
    // CRM↔SAP 對應已由我方 integrationLinks 維護，故不送 externalIds。如未來要寫回 SAP 端交叉索引，再走 Communication System 設定。

    const aRec = { id: uuidv4(), type: 'account', crmId: co.id, crmName: co.name, action: null, sapId: null, status: null, sapResponse: '', error: '' };
    let sapAccId = (eA && eA.sapId) || null;
    try {
      const method = linkedA ? 'PATCH' : 'POST';
      const url    = linkedA ? `${baseUrl}/sap/c4c/api/v1/account-service/accounts/${sapAccId}` : `${baseUrl}/sap/c4c/api/v1/account-service/accounts`;
      const hdrs = { 'Authorization': auth, 'Content-Type': 'application/json', 'Accept': 'application/json' };
      if (method === 'PATCH') { hdrs['If-Match'] = '*'; hdrs['Content-Type'] = 'application/merge-patch+json'; }   // SAP V2 PATCH 需 If-Match 樂觀鎖 + merge-patch 內容型別
      const r = await integFetch(url, { method, headers: hdrs, body: JSON.stringify(ap), signal: AbortSignal.timeout(10000) });
      const rt = await r.text();
      if (!r.ok) throw new Error(`HTTP ${r.status}: ${rt.slice(0, 300)}`);
      if (!linkedA) {
        sapAccId = extractSapId(rt, r.headers);
        if (sapAccId) {
          if (eA) { eA.sapId = sapAccId; eA.syncedAt = new Date().toISOString(); }
          else data.integrationLinks.push({ crmType: 'company', crmId: co.id, integrationId: config.id, sapId: sapAccId, syncedAt: new Date().toISOString() });
        }
      } else { eA.syncedAt = new Date().toISOString(); }
      aRec.action = linkedA ? 'updated' : 'created'; aRec.sapId = sapAccId; aRec.status = 'ok';
      aRec.sapResponse = sapAccId ? `HTTP ${r.status}` : `HTTP ${r.status}（未取得 SAP ID，回應：${rt.slice(0, 150) || '空'}）`;
      logEntry.pushed++;
    } catch (e) {
      aRec.action = 'failed'; aRec.status = 'error'; aRec.error = e.message; logEntry.failed++;
    }
    logEntry.records.push(aRec);

    if (aRec.status === 'ok' && sapAccId) {
      const contacts = (data.contacts || []).filter(c => c.companyId === co.id && !c.deleted && !c.isPlaceholder);
      // Contact 掛載前先確保 Account 有地址（SAP 規則）；無地址且公司有名片時，於紀錄附註
      if (contacts.length && co.address) {
        const addrRes = await ensureAccountAddress(baseUrl, auth, sapAccId, co.address);
        if (!addrRes.ok) aRec.sapResponse += `；地址建立失敗：${addrRes.error || addrRes.resp || addrRes.status}`;
        else if (addrRes.created) aRec.sapResponse += '；已補建預設地址';
      } else if (contacts.length && !co.address) {
        aRec.sapResponse += '；⚠ 公司無地址，名片可能因 SAP 規則無法掛載';
      }
      for (const ct of contacts) {
        const eC = data.integrationLinks.find(l => l.crmType === 'contact' && l.crmId === ct.id && l.integrationId === config.id);
        const linkedC = !!(eC && eC.sapId);
        const cp = {};
        if (on('name',  conF)) { const nm = (ct.name || '').trim(); cp.familyName = nm.slice(0, 1); cp.givenName = nm.slice(1); }
        if (on('title', conF) && ct.title) cp.functionalTitleName = ct.title;
        if (on('email', conF) && ct.email) cp.eMail = ct.email;   // SAP V2 contactPerson 的 eMail 為字串，非陣列
        cp.accountId = sapAccId;
        // 同 Account：externalIds 需 Communication System 才能寫入，暫不送（對應由 integrationLinks 維護）
        const cRec = { id: uuidv4(), type: 'contact', crmId: ct.id, crmName: ct.name, action: null, sapId: null, status: null, sapResponse: '', error: '' };
        try {
          const method = linkedC ? 'PATCH' : 'POST';
          // 正確端點為 contact-person-service/contactPersons（contact-service/contacts 會落到 web UI → 405）
          const url    = linkedC ? `${baseUrl}/sap/c4c/api/v1/contact-person-service/contactPersons/${eC.sapId}` : `${baseUrl}/sap/c4c/api/v1/contact-person-service/contactPersons`;
          const hdrs2 = { 'Authorization': auth, 'Content-Type': 'application/json', 'Accept': 'application/json' };
          if (method === 'PATCH') { hdrs2['If-Match'] = '*'; hdrs2['Content-Type'] = 'application/merge-patch+json'; }
          const r2 = await integFetch(url, { method, headers: hdrs2, body: JSON.stringify(cp), signal: AbortSignal.timeout(10000) });
          const ct2 = await r2.text();
          if (!r2.ok) throw new Error(`HTTP ${r2.status}: ${ct2.slice(0, 300)}`);
          if (!linkedC) {
            const csid = extractSapId(ct2, r2.headers);
            if (csid) {
              if (eC) { eC.sapId = csid; eC.syncedAt = new Date().toISOString(); }
              else data.integrationLinks.push({ crmType: 'contact', crmId: ct.id, integrationId: config.id, sapId: csid, syncedAt: new Date().toISOString() });
            }
            cRec.sapId = csid;
          } else { eC.syncedAt = new Date().toISOString(); cRec.sapId = eC.sapId; }
          cRec.action = linkedC ? 'updated' : 'created'; cRec.status = 'ok';
          cRec.sapResponse = cRec.sapId ? `HTTP ${r2.status}` : `HTTP ${r2.status}（未取得 SAP ID，回應：${ct2.slice(0, 150) || '空'}）`;
          logEntry.pushed++;
        } catch (e) {
          cRec.action = 'failed'; cRec.status = 'error'; cRec.error = e.message; logEntry.failed++;
        }
        logEntry.records.push(cRec);
      }
    }
  }
  logEntry.endedAt = new Date().toISOString();
  db.save(data);
  writeLog('PUSH_INTEGRATION', operator, 'system', `SAP 批次推送 ${companies.length} 家：成功 ${logEntry.pushed} 筆、失敗 ${logEntry.failed} 筆`, req);
  res.json({ logId, pushed: logEntry.pushed, failed: logEntry.failed, records: logEntry.records });
});

// ── 異質系統整合：執行紀錄 ────────────────────────────────────
app.get('/api/admin/integrations/logs', requireAdmin, (req, res) => {
  const data = db.load();
  res.json((data.integrationLogs || []).slice(0, 50));
});

// ── 銷售商品目錄（Admin 維護）────────────────────────────────
// 讀：全站登入者可用（商機/合約下拉要吃）
app.get('/api/product-catalog', requireAuth, (req, res) => {
  const data = db.load();
  // MA_TRACKING 開啟 → 多帶 maTracking:true；關閉 → 去掉商品類型欄位（輸出與沒有此功能時逐位元相同）
  res.json(productCatalog.catalogForOutput(data.productCatalog || productCatalog.SEED_PRODUCT_CATALOG, QTERM.enabled()));
});

// 存：僅 admin。可帶 renames 連動改名 opp.product/contract.product；?preview=1 只回影響筆數不寫入
app.post('/api/admin/product-catalog', requireAdmin, (req, res) => {
  const operator = req.session.user.username;
  const b = req.body || {};
  const renames = Array.isArray(b.renames) ? b.renames : [];
  const data = db.load();

  // 預覽：只計算改名影響筆數，不寫入
  if (req.query.preview === '1') {
    const impact = productCatalog.applyCatalogRenames(data, renames, { dryRun: true });
    return res.json({ ok: true, preview: true, ...impact });
  }

  // 驗證目錄形狀後寫入
  let dealDiff = [], termDiff = [];
  if (b.catalog && b.catalog.bus && typeof b.catalog.bus === 'object' && !Array.isArray(b.catalog.bus)) {
    // Deal ID 設定（requiresDealId／dealRegisterUrl）：網址只收 http/https，驗證失敗整份不寫入
    const norm = productCatalog.normalizeCatalogDealSettings(b.catalog.bus);
    if (norm.errors.length) {
      const e0 = norm.errors[0];
      return res.status(400).json({ error: `商品「${e0.name}」：${e0.error}`, code: 'DEAL_URL_INVALID', details: norm.errors.slice(0, 20) });
    }
    dealDiff = productCatalog.diffDealSettings(data.productCatalog, norm.bus);
    // 商品類型（termKind／startsTask）：MA_TRACKING=1 才驗證並存；關閉時請求裡的這兩欄一律丟掉（稽核不記）
    if (QTERM.enabled()) {
      const tn = productCatalog.normalizeCatalogTermSettings(norm.bus);
      if (tn.errors.length) {
        const e0 = tn.errors[0];
        return res.status(400).json({ error: `商品「${e0.name}」：${e0.error}`, code: 'TERM_KIND_INVALID', details: tn.errors.slice(0, 20) });
      }
      termDiff = productCatalog.diffTermSettings(data.productCatalog, tn.bus);
      norm.bus = tn.bus;
    } else {
      // 審查修正 M4：關閉時請求裡的這兩欄一律丟掉（不輸出、不使用），但「已存的」類型設定必須保留——否則開關關閉期間存一次目錄就永久洗掉，再開啟後成交默默不納管
      norm.bus = productCatalog.preserveCatalogTermSettings(data.productCatalog, productCatalog.stripCatalogTermSettings(norm.bus), renames);
    }
    data.productCatalog = {
      bus: norm.bus,
      updatedAt: new Date().toISOString(),
      updatedBy: operator,
    };
  } else {
    return res.status(400).json({ error: '目錄格式不正確（需含 bus 物件）' });
  }

  // 連動改名（實際寫入歷史 opp.product / contract.product）
  const impact = productCatalog.applyCatalogRenames(data, renames, { dryRun: false });
  db.save(data);
  writeLog('SAVE_PRODUCT_CATALOG', operator, 'system',
    `銷售商品目錄更新；改名連動 商機 ${impact.updatedOpps} 筆、合約 ${impact.updatedContracts} 筆` +
    (dealDiff.length ? `；Deal ID 設定異動：${dealDiff.slice(0, 10).join('、')}${dealDiff.length > 10 ? ' 等 ' + dealDiff.length + ' 項' : ''}` : '') +
    (termDiff.length ? `；商品類型設定異動：${termDiff.slice(0, 10).join('、')}${termDiff.length > 10 ? ' 等 ' + termDiff.length + ' 項' : ''}` : ''), req);
  res.json({ ok: true, updatedAt: data.productCatalog.updatedAt, ...impact });
});

// ── 公告（announcements）────────────────────────────────────
// 儲存於主資料 blob 的 data.announcements（獨立命名空間）。邏輯在 lib/announcements.js。
// 使用者端：GET /api/announcements/active、POST /api/announcements/:id/ack（只寫自己的已讀回條）
// 管理端：/api/admin/announcements（CRUD，全部 requireAdmin + writeLog）
// 使用者「我知道了」不寫 writeLog：這是已讀回條不是業務異動，全員每次確認都寫會把 audit.log（地端僅留 500 筆）洗掉；已讀資訊本身存在 readBy。
const announcementsLib = require('./lib/announcements');

app.get('/api/announcements/active', requireAuth, (req, res) => {
  try {
    const data = db.load();
    const u = req.session.user;
    const now = Date.now();
    const items = announcementsLib.activeFor(data.announcements, { username: u.username, role: u.role }, now);
    // 強制閱讀防繞過：記下「送達時間」shownAt（ack 須晚於它至少 READ_MIN_MS）。同批一次存檔。
    let dirty = false;
    for (const it of items) {
      const a = data.announcements.find(x => x.id === it.id);
      if (a && announcementsLib.markShown(a, u.username, now)) dirty = true;
    }
    if (dirty) db.save(data);
    res.set('Cache-Control', 'no-store');
    res.json({ loginAt: u.loginAt || 0, items });
  } catch (e) {
    console.error('[ANNOUNCEMENTS ACTIVE ERROR]', e);
    res.status(500).json({ error: '公告載入失敗' });
  }
});

app.post('/api/announcements/:id/ack', requireAuth, (req, res) => {
  try {
    const u = req.session.user;
    const data = db.load();
    const a = (data.announcements || []).find(x => x.id === req.params.id);
    // 不存在或不是給這個角色的：一律當作不存在（不洩漏他人公告是否存在）
    if (!a || !announcementsLib.targetsRole(a, u.role)) return res.status(404).json({ error: '公告不存在' });
    // 強制閱讀：送達後不足 READ_MIN_MS（或根本沒被送達過）就 ack → 拒絕，不記已讀
    if (announcementsLib.ackTooEarly(a, u.username, Date.now())) {
      return res.status(409).json({ error: '請先閱讀公告內容', code: 'TOO_EARLY' });
    }
    // 以使用者看到的版本為準（上限為目前版本）：管理員在彈窗期間「重新公告」時，舊版確認不會吃掉新版
    let v = parseInt(req.body && req.body.version, 10);
    if (!Number.isFinite(v) || v < 1 || v > a.version) v = a.version;
    if (!a.readBy || typeof a.readBy !== 'object') a.readBy = {};
    const prev = a.readBy[u.username];
    if (!prev || prev.version < v) {
      a.readBy[u.username] = { version: v, at: new Date().toISOString() };
      db.save(data);
    } // 已確認過同版本就不重寫（everyLogin 每次登入都會 ack，避免每次登入都改寫整顆資料）
    res.json({ ok: true });
  } catch (e) {
    console.error('[ANNOUNCEMENTS ACK ERROR]', e);
    res.status(500).json({ error: '確認失敗，請稍後再試' });
  }
});

app.get('/api/admin/announcements', requireAdmin, (req, res) => {
  const data = db.load();
  const users = loadAuth().users || [];
  const now = Date.now();
  const list = (data.announcements || []).map(a => announcementsLib.adminView(a, users, now))
    .sort((x, y) => String(y.createdAt).localeCompare(String(x.createdAt)));
  res.set('Cache-Control', 'no-store');
  res.json({ items: list, roles: KNOWN_ROLES, limits: { title: announcementsLib.MAX_TITLE, body: announcementsLib.MAX_BODY, max: announcementsLib.MAX_ANNOUNCEMENTS } });
});

app.post('/api/admin/announcements', requireAdmin, (req, res) => {
  const operator = req.session.user.username;
  const v = announcementsLib.validateInput(req.body, KNOWN_ROLES, false);
  if (v.error) return res.status(400).json({ error: v.error });
  const werr = announcementsLib.checkWindow(v.fields);
  if (werr) return res.status(400).json({ error: werr });
  const data = db.load();
  if (!Array.isArray(data.announcements)) data.announcements = [];
  if (data.announcements.length >= announcementsLib.MAX_ANNOUNCEMENTS) {
    return res.status(400).json({ error: `公告數量已達上限 ${announcementsLib.MAX_ANNOUNCEMENTS} 則，請先刪除舊公告` });
  }
  const nowIso = new Date().toISOString();
  const a = {
    id: uuidv4(), version: 1, ...v.fields, readBy: {},
    createdAt: nowIso, createdBy: operator, updatedAt: nowIso, updatedBy: operator,
  };
  data.announcements.push(a);
  db.save(data);
  writeLog('CREATE_ANNOUNCEMENT', operator, a.id, `新增公告「${a.title}」（${a.mode === 'once' ? '一次性' : '每次登入'}，${a.enabled ? '啟用' : '停用'}）`, req);
  res.json({ ok: true, id: a.id });
});

app.put('/api/admin/announcements/:id', requireAdmin, (req, res) => {
  const operator = req.session.user.username;
  const data = db.load();
  const a = (data.announcements || []).find(x => x.id === req.params.id);
  if (!a) return res.status(404).json({ error: '公告不存在' });
  const v = announcementsLib.validateInput(req.body, KNOWN_ROLES, true);
  if (v.error) return res.status(400).json({ error: v.error });
  const merged = { ...a, ...v.fields };
  const werr = announcementsLib.checkWindow(merged);
  if (werr) return res.status(400).json({ error: werr });
  const changed = Object.keys(v.fields).filter(k => JSON.stringify(a[k]) !== JSON.stringify(v.fields[k]));
  Object.assign(a, v.fields);
  // 「重新公告給所有人」：版本 +1，所有人（含已確認者）會再看到一次
  const renotify = !!(req.body && req.body.renotify);
  if (renotify) a.version = (a.version || 1) + 1;
  if (!changed.length && !renotify) return res.json({ ok: true, version: a.version, unchanged: true });
  a.updatedAt = new Date().toISOString();
  a.updatedBy = operator;
  db.save(data);
  writeLog('UPDATE_ANNOUNCEMENT', operator, a.id,
    `更新公告「${a.title}」：${changed.join('、') || '（無欄位變更）'}${renotify ? `；重新公告給所有人（v${a.version}）` : ''}`, req);
  res.json({ ok: true, version: a.version });
});

app.delete('/api/admin/announcements/:id', requireAdmin, (req, res) => {
  const operator = req.session.user.username;
  const data = db.load();
  const list = data.announcements || [];
  const idx = list.findIndex(x => x.id === req.params.id);
  if (idx < 0) return res.status(404).json({ error: '公告不存在' });
  const [a] = list.splice(idx, 1);
  db.save(data);
  writeLog('DELETE_ANNOUNCEMENT', operator, a.id, `刪除公告「${a.title}」`, req);
  res.json({ ok: true });
});

// ════════════════════════════════════════════════════════
//  行銷管理：活動（campaigns）& 線索（leads）
// ════════════════════════════════════════════════════════

const CAMPAIGN_FIELDS = ['name','type','startDate','endDate','description','budget','targetCount','status'];
const LEAD_FIELDS     = ['campaignId','campaignName','company','contactName','title','phone','email','interest','note','status'];

// ── 行銷活動 CRUD ─────────────────────────────────────

app.get('/api/campaigns', requireAuth, (req, res) => {
  const { role, username } = req.session.user;
  const data = db.load();
  let list = data.campaigns || [];
  if (role === 'marketing') {
    list = list.filter(c => c.owner === username);
  } else if (!['admin','manager1','manager2','executive'].includes(role)) {
    return res.json([]);
  }
  // 附加每個活動的 lead 統計
  const leads = data.leads || [];
  list = list.map(c => ({
    ...c,
    leadCount:     leads.filter(l => l.campaignId === c.id).length,
    convertedCount: leads.filter(l => l.campaignId === c.id && l.status === 'converted').length,
  }));
  res.json(list.sort((a, b) => (b.createdAt || '').localeCompare(a.createdAt || '')));
});

app.post('/api/campaigns', requireAuth, (req, res) => {
  const { role, username } = req.session.user;
  if (!['marketing','admin','manager1','manager2','executive'].includes(role))
    return res.status(403).json({ error: '無權限' });
  const data = db.load();
  if (!data.campaigns) data.campaigns = [];
  const c = { id: uuidv4(), owner: username, ...pickFields(req.body, CAMPAIGN_FIELDS), createdAt: new Date().toISOString() };
  if (!c.name) return res.status(400).json({ error: '請填入活動名稱' });
  c.status = c.status || 'planned';
  data.campaigns.push(c);
  db.save(data);
  writeLog('CREATE_CAMPAIGN', username, c.name, `類型：${c.type || ''}`, req);
  res.status(201).json(c);
});

app.put('/api/campaigns/:id', requireAuth, (req, res) => {
  const { role, username } = req.session.user;
  const data = db.load();
  const idx = (data.campaigns || []).findIndex(c => c.id === req.params.id);
  if (idx === -1) return res.status(404).json({ error: '找不到活動' });
  const c = data.campaigns[idx];
  if (c.owner !== username && !['admin','manager1','manager2','executive'].includes(role))
    return res.status(403).json({ error: '無權限' });
  data.campaigns[idx] = { ...c, ...pickFields(req.body, CAMPAIGN_FIELDS), id: c.id, owner: c.owner };
  db.save(data);
  writeLog('UPDATE_CAMPAIGN', username, c.name, `ID：${c.id}`, req);
  res.json(data.campaigns[idx]);
});

app.delete('/api/campaigns/:id', requireAuth, (req, res) => {
  const { role, username } = req.session.user;
  const data = db.load();
  const idx = (data.campaigns || []).findIndex(c => c.id === req.params.id);
  if (idx === -1) return res.status(404).json({ error: '找不到活動' });
  if (data.campaigns[idx].owner !== username && !['admin','manager1','manager2','executive'].includes(role))
    return res.status(403).json({ error: '無權限' });
  const deletedCampaign = data.campaigns[idx];
  data.campaigns.splice(idx, 1);
  db.save(data);
  writeLog('DELETE_CAMPAIGN', username, deletedCampaign.name, `ID：${deletedCampaign.id}`, req);
  res.json({ success: true });
});

// ── Lead CRUD ─────────────────────────────────────────

app.get('/api/leads', requireAuth, (req, res) => {
  const { role, username } = req.session.user;
  const data = db.load();
  let list = data.leads || [];
  if (role === 'marketing') {
    list = list.filter(l => l.owner === username);
  } else if (role === 'user') {
    list = list.filter(l => l.assignedTo === username);
  } else if (!['admin','manager1','manager2','executive'].includes(role)) {
    return res.json([]);
  }
  // manager1/manager2 依 BU 可視範圍過濾指派對象
  if (role === 'manager1' || role === 'manager2') {
    const leadsViewable = new Set(getViewableOwners(req, 'opportunities'));
    const auth = loadAuth();
    const allMarketing = auth.users.filter(u => u.role === 'marketing').map(u => u.username);
    list = list.filter(l => allMarketing.includes(l.owner) || leadsViewable.has(l.assignedTo) || l.assignedTo === username);
  }
  res.json(list.sort((a, b) => (b.createdAt || '').localeCompare(a.createdAt || '')));
});

app.post('/api/leads', requireAuth, (req, res) => {
  const { role, username } = req.session.user;
  if (!['marketing','admin','manager1','manager2','executive'].includes(role))
    return res.status(403).json({ error: '無權限' });
  const data = db.load();
  if (!data.leads) data.leads = [];
  const l = {
    id: uuidv4(), owner: username,
    ...pickFields(req.body, LEAD_FIELDS),
    status: 'new',
    assignedTo: null, assignedBy: null, assignedAt: null,
    opportunityId: null, convertedAt: null,
    createdAt: new Date().toISOString()
  };
  if (!l.company && !l.contactName) return res.status(400).json({ error: '請填入公司或聯絡人' });
  data.leads.push(l);
  db.save(data);
  writeLog('CREATE_LEAD', username, l.company || l.contactName, `活動：${l.campaignName || ''}`, req);
  res.status(201).json(l);
});

app.put('/api/leads/:id', requireAuth, (req, res) => {
  const { role, username } = req.session.user;
  const data = db.load();
  const idx = (data.leads || []).findIndex(l => l.id === req.params.id);
  if (idx === -1) return res.status(404).json({ error: '找不到 Lead' });
  const l = data.leads[idx];
  if (l.owner !== username && !['admin','manager1','manager2','executive'].includes(role))
    return res.status(403).json({ error: '無權限' });
  data.leads[idx] = { ...l, ...pickFields(req.body, LEAD_FIELDS), id: l.id, owner: l.owner };
  db.save(data);
  writeLog('UPDATE_LEAD', username, l.company || l.contactName, `ID：${l.id}`, req);
  res.json(data.leads[idx]);
});

// 指派 Lead 給業務
app.post('/api/leads/:id/assign', requireAuth, (req, res) => {
  const { role, username } = req.session.user;
  if (!['admin','manager1','manager2','executive'].includes(role))
    return res.status(403).json({ error: '僅主管可指派 Lead' });
  const { assignedTo } = req.body;
  if (!assignedTo) return res.status(400).json({ error: '請選擇指派業務' });
  // 確認指派對象在自己 BU 可視範圍內
  const leadAssignViewable = getViewableOwners(req, 'opportunities');
  if (!leadAssignViewable.includes(assignedTo)) {
    return res.status(403).json({ error: '無法指派給此 BU 範圍外的業務' });
  }
  const data = db.load();
  const auth = loadAuth();
  const targetUser = auth.users.find(u => u.username === assignedTo && u.role === 'user');
  if (!targetUser) return res.status(400).json({ error: '找不到此業務帳號' });
  const l = (data.leads || []).find(l => l.id === req.params.id);
  if (!l) return res.status(404).json({ error: '找不到 Lead' });
  if (l.status === 'converted') return res.status(400).json({ error: 'Lead 已轉換，無法重新指派' });
  l.assignedTo  = assignedTo;
  l.assignedBy  = username;
  l.assignedAt  = new Date().toISOString();
  l.status      = 'assigned';
  db.save(data);
  writeLog('ASSIGN_LEAD', username, l.company || l.contactName, `指派給 ${assignedTo}`, req);
  // 通知業務
  pushNotification(assignedTo, 'lead_assigned', '🎯 新 Lead 指派',
    `${l.company || l.contactName} 已指派給您`, l.id);
  res.json(l);
});

// 轉換 Lead → Contact + Opportunity
app.post('/api/leads/:id/convert', requireAuth, (req, res) => {
  const { role, username } = req.session.user;
  if (!['admin','manager1','manager2','executive'].includes(role))
    return res.status(403).json({ error: '僅主管可轉換 Lead' });
  const data = db.load();
  const l = (data.leads || []).find(l => l.id === req.params.id);
  if (!l) return res.status(404).json({ error: '找不到 Lead' });
  if (l.status === 'converted') return res.status(400).json({ error: '此 Lead 已轉換' });

  const salesPerson = req.body.salesPerson || l.assignedTo;
  if (!salesPerson) return res.status(400).json({ error: '請指定負責業務' });
  // 確認指派業務在自己 BU 可視範圍內
  const convertViewable = getViewableOwners(req, 'opportunities');
  if (!convertViewable.includes(salesPerson)) {
    return res.status(403).json({ error: '無法轉換給此 BU 範圍外的業務' });
  }
  const { product, category, stage, oppName } = req.body;

  if (!data.contacts) data.contacts = [];
  if (!data.opportunities) data.opportunities = [];

  // 取得業務的 BU，讓新建資料正確標記
  const convertAuth = loadAuth();
  const salesUser = convertAuth.users.find(u => u.username === salesPerson);
  const salesBu = normalizeBu(salesUser?.bu)[0] || null;

  // 建立聯絡人（不重複）
  const exists = data.contacts.find(c =>
    c.owner === salesPerson &&
    ((l.company && c.company === l.company) || (l.contactName && c.name === l.contactName))
  );
  let contactId = exists ? exists.id : null;
  if (!exists) {
    const newContact = {
      id: uuidv4(), owner: salesPerson, bu: salesBu, ...creatorFields(req),
      name: l.contactName || '', company: l.company || '',
      title: l.title || '', phone: l.phone || '', email: l.email || '',
      note: `[Lead] ${l.campaignName || ''} - ${l.interest || ''}`,
      fromLeadId: l.id, createdAt: new Date().toISOString()
    };
    data.contacts.push(newContact);
    contactId = newContact.id;
  }

  // 建立商機
  const opp = {
    id: uuidv4(), owner: salesPerson, bu: salesBu,
    contactId: contactId || '',
    contactName: l.contactName || '', company: l.company || '',
    product: oppName || product || l.interest || '',
    category: category || '', stage: stage || 'C',
    amount: '', expectedDate: '', grossMarginRate: '',
    description: `來源活動：${l.campaignName || ''}`,
    fromLeadId: l.id, createdAt: new Date().toISOString()
  };
  data.opportunities.push(opp);

  l.status = 'converted';
  l.opportunityId = opp.id;
  l.convertedAt = new Date().toISOString();
  const _wonL = (WONC.enabled() && opp.stage === 'Won') ? WONC.convertForWonOpp(data, opp) : null;   // 轉換時直接指定成交：同樣把綁定名片轉客戶
  db.save(data);
  if (_wonL) logWonAutoCustomer(req, username, opp, _wonL);
  writeLog('CONVERT_LEAD', username, l.company || l.contactName, `轉換業務：${salesPerson}`, req);

  res.json({ lead: l, opportunity: opp, contactId });
});

// 標記不合格
app.post('/api/leads/:id/disqualify', requireAuth, (req, res) => {
  const { role, username } = req.session.user;
  if (!['admin','manager1','manager2','executive'].includes(role))
    return res.status(403).json({ error: '僅主管可標記不合格' });
  const data = db.load();
  const l = (data.leads || []).find(l => l.id === req.params.id);
  if (!l) return res.status(404).json({ error: '找不到 Lead' });
  l.status = 'disqualified';
  l.disqualifyReason = req.body.reason || '';
  l.disqualifiedAt = new Date().toISOString();
  db.save(data);
  writeLog('DISQUALIFY_LEAD', username, l.company || l.contactName, `原因：${l.disqualifyReason}`, req);
  res.json(l);
});

// ── 取得指定業務的客戶清單（供移轉功能使用）──────────────────
app.get('/api/contacts-by-owner', requireAuth, (req, res) => {
  const { username, role } = req.session.user;
  if (!['admin', 'manager1', 'manager2', 'executive'].includes(role)) {
    return res.status(403).json({ error: '無查詢權限' });
  }
  const { owner } = req.query;
  if (!owner) return res.status(400).json({ error: '請指定 owner' });

  // 確認查詢對象在自己 BU 可視範圍內（客戶池 _pool 例外：全域未分配池，供名單移轉指派用）
  const cboViewable = new Set(getViewableOwners(req, 'contacts'));
  if (owner !== '_pool' && !cboViewable.has(owner)) return res.status(403).json({ error: '超出 BU 可視範圍' });

  const data = db.load();
  const contacts = (data.contacts || []).filter(c => c.owner === owner && !c.deleted);
  res.json(contacts);
});

// ── 責任業務名單移轉 ──────────────────────────────────────────
app.post('/api/transfer-contacts', requireAuth, (req, res) => {
  const { username, role } = req.session.user;
  if (!['admin', 'manager1', 'manager2', 'executive'].includes(role)) {
    return res.status(403).json({ error: '無移轉權限' });
  }

  const { fromOwner, toOwner, contactIds } = req.body;
  if (!fromOwner || !toOwner) return res.status(400).json({ error: '請指定來源與目標業務' });
  if (fromOwner === toOwner) return res.status(400).json({ error: '來源與目標業務不能相同' });

  const auth = loadAuth();
  const fromUser = auth.users.find(u => u.username === fromOwner);
  const toUser   = auth.users.find(u => u.username === toOwner);
  if (!fromUser || !toUser) return res.status(400).json({ error: '指定的使用者不存在' });

  // 確認來源與目標都在自己 BU 可視範圍內（客戶池 _pool 例外：全域未分配池，可被指派出去）
  const transferViewable = new Set(getViewableOwners(req, 'contacts'));
  if (fromOwner !== '_pool' && !transferViewable.has(fromOwner)) return res.status(403).json({ error: '來源業務超出 BU 可視範圍' });
  if (!transferViewable.has(toOwner)) return res.status(403).json({ error: '目標業務超出 BU 可視範圍' });

  // 權限（名單移轉）：
  //   admin     ：user/manager1/manager2/secretary/pool
  //   manager1  ：user/manager2/pool（維持原行為；不含「自己名下」）
  //   manager2  ：二級主管是唯一可處理「自己名下客戶」的角色——
  //               來源可為 自己／部屬業務(user)／客戶池；目標只能是 部屬業務(user) 或 自己（把業務名單轉回自己）。
  //               可視範圍（自己＋部屬子樹）已在上方檢查，故碰不到其他二級主管或其他線的人。
  // 客戶池(_pool)可由 admin/主管指派給業務。
  if (role === 'manager2') {
    if (!(fromOwner === username || ['user','pool'].includes(fromUser.role)))
      return res.status(403).json({ error: '您無權移轉此業務的客戶名單' });
    if (!(toOwner === username || toUser.role === 'user'))
      return res.status(403).json({ error: '二級主管僅能將客戶移轉給所屬業務，或轉回自己' });
  } else {
    const transferableRoles = role === 'admin'    ? ['user','manager1','manager2','secretary','pool']
                            : role === 'manager1' ? ['user','manager2','pool']
                            : ['user','pool'];
    if (!transferableRoles.includes(fromUser.role))
      return res.status(403).json({ error: '您無權移轉此業務的客戶名單' });
  }

  const data = db.load();

  // 取得要移轉的聯絡人
  let toTransfer;
  if (!contactIds || contactIds === 'all') {
    toTransfer = (data.contacts || []).filter(c => c.owner === fromOwner);
  } else {
    const idSet = new Set(Array.isArray(contactIds) ? contactIds : [contactIds]);
    toTransfer = (data.contacts || []).filter(c => c.owner === fromOwner && idSet.has(c.id));
  }

  if (!toTransfer.length) return res.status(400).json({ error: '沒有可移轉的客戶資料' });

  const transferredIds      = new Set(toTransfer.map(c => c.id));
  const transferredCompanies = new Set(toTransfer.map(c => c.company).filter(Boolean));

  // 移轉各類資料
  let contactCount = 0, visitCount = 0, oppCount = 0, recvCount = 0;

  (data.contacts || []).forEach(c => {
    if (transferredIds.has(c.id)) { c.owner = toOwner; contactCount++; }
  });
  (data.visits || []).forEach(v => {
    if (v.owner === fromOwner && transferredIds.has(v.contactId)) { v.owner = toOwner; visitCount++; }
  });
  const _maOppIds = MA.enabled() ? new Set() : null;   // MA_TRACKING：被移轉的商機 id，用來帶走對應的納管項與任務卡（審查修正 M1）
  (data.opportunities || []).forEach(o => {
    if (o.owner === fromOwner && transferredIds.has(o.contactId)) { o.owner = toOwner; oppCount++; if (_maOppIds) _maOppIds.add(o.id); }
  });
  (data.receivables || []).forEach(r => {
    if (r.owner === fromOwner && transferredCompanies.has(r.company)) { r.owner = toOwner; recvCount++; }
  });
  const _maTr = _maOppIds && _maOppIds.size ? MA.transferOpps(data, _maOppIds, fromOwner, toOwner, { by: username, nowIso: new Date().toISOString() }) : null;

  db.save(data);
  writeLog('TRANSFER_CONTACTS', username, `${fromOwner}→${toOwner}`,
    `移轉 ${contactCount} 位客戶（拜訪 ${visitCount} 筆、商機 ${oppCount} 筆、帳款 ${recvCount} 筆）`, req);
  if (_maTr) MAR.afterTransfer(req, _maTr, fromOwner, toOwner, username);

  res.json(_maTr && (_maTr.items.length || _maTr.tasks.length)
    ? { success: true, contactCount, visitCount, oppCount, recvCount, maItemCount: _maTr.items.length, maTaskCount: _maTr.tasks.length }
    : { success: true, contactCount, visitCount, oppCount, recvCount });
});

// ════════════════════════════════════════════════════════════
// 🏢 企業主檔（Company Master）API — Phase 1
// ════════════════════════════════════════════════════════════
// 從現有名片建立企業主檔（一次性 migration，可重複執行、idempotent）
app.post('/api/admin/companies/build', requireAdmin, (req, res) => {
  const data = db.load();
  if (!data.companies) data.companies = [];
  const before = data.companies.length;
  let linked = 0, skipped = 0;
  const conflicts = []; // 同主檔但名片公司名與主檔正式名不一致
  (data.contacts || []).forEach(c => {
    if (c.deleted) return;
    const master = ensureCompanyMaster(data, c);
    if (!master) { skipped++; return; }   // 無統編且無公司名 → 無法掛勾
    if (master.taxId && (c.company || '').trim() && (c.company || '').trim() !== master.name) {
      conflicts.push({
        taxId: master.taxId, masterName: master.name,
        contactCompany: (c.company || '').trim(), contactId: c.id, contactName: c.name || ''
      });
    }
    c.companyId = master.id;
    linked++;
  });
  const created = data.companies.length - before;

  // 清理孤兒主檔：relink 後沒有任何有效名片指向的主檔
  // （例如名片補上統編、改用統編鍵後，原本的「公司名鍵」主檔變空殼）
  const liveIds = new Set();
  (data.contacts || []).forEach(c => { if (!c.deleted && c.companyId) liveIds.add(c.companyId); });
  const beforePrune = data.companies.length;
  data.companies = data.companies.filter(m => liveIds.has(m.id));
  const pruned = beforePrune - data.companies.length;

  db.save(data);
  writeLog('BUILD_COMPANIES', req.session.user.username, 'system',
    `建立企業主檔 ${created} 筆、掛勾名片 ${linked} 張、衝突 ${conflicts.length} 筆、清理空殼 ${pruned} 筆`, req);
  res.json({ success: true, created, totalCompanies: data.companies.length, linked, skipped, conflicts, pruned });
});

// 企業主檔：直接設定/修正統一編號（確定性，不依賴名片同步/重建時序）
// 同步把該主檔底下所有名片的 taxId 設為此值；若已有同統編主檔則合併過去
app.post('/api/admin/companies/:id/set-taxid', requireAdmin, (req, res) => {
  const t = String(req.body?.taxId || '').trim();
  if (!/^\d{8}$/.test(t)) return res.status(400).json({ error: '統一編號需為 8 碼數字' });
  const data = db.load();
  const master = (data.companies || []).find(c => c.id === req.params.id);
  if (!master) return res.status(404).json({ error: '找不到此企業主檔' });

  // 此主檔底下所有名片：統編一律設為 t
  let updatedContacts = 0;
  (data.contacts || []).forEach(c => {
    if (c.companyId === master.id) { c.taxId = t; updatedContacts++; }
  });

  // 是否已有別的主檔用此統編 → 合併（一統編一主檔）
  const existingTax = (data.companies || []).find(c => c.id !== master.id && c.matchKey === 'tax:' + t);
  let merged = false;
  if (existingTax) {
    (data.contacts || []).forEach(c => { if (c.companyId === master.id) c.companyId = existingTax.id; });
    data.companies = data.companies.filter(c => c.id !== master.id);
    merged = true;
  } else {
    master.taxId = t;
    master.matchKey = 'tax:' + t;
    master.gcisEnriched = false;      // 改鍵後允許重新 GCIS 補全
    master.updatedAt = new Date().toISOString();
  }

  db.save(data);
  writeLog('SET_COMPANY_TAXID', req.session.user.username, master.name || master.id,
    `設定統編 ${t}（同步名片 ${updatedContacts} 張${merged ? '、合併至既有統編主檔' : ''}）`, req);
  res.json({ success: true, taxId: t, updatedContacts, merged, mergedInto: merged ? existingTax.id : null });
});

// 行業代號（財政部稅籍/主計總處中類前 2 碼）→ 官方 19 大類名稱（第11次修訂）
function chapterFromIndustryCode(code) {
  const z = String(code || '').replace(/\D/g, '');
  if (z.length < 2) return '';
  const m = parseInt(z.slice(0, 2), 10);
  if (m >= 1 && m <= 3)   return '農、林、漁、牧業';
  if (m >= 5 && m <= 6)   return '礦業及土石採取業';
  if (m >= 8 && m <= 34)  return '製造業';
  if (m === 35)           return '電力及燃氣供應業';
  if (m >= 36 && m <= 39) return '用水供應及污染整治業';
  if (m >= 41 && m <= 43) return '營建工程業';
  if (m >= 45 && m <= 48) return '批發及零售業';
  if (m >= 49 && m <= 54) return '運輸及倉儲業';
  if (m >= 55 && m <= 56) return '住宿及餐飲業';
  if (m >= 58 && m <= 63) return '出版影音及資通訊業';
  if (m >= 64 && m <= 66) return '金融及保險業';
  if (m >= 67 && m <= 68) return '不動產業';
  if (m >= 69 && m <= 76) return '專業、科學及技術服務業';
  if (m >= 77 && m <= 82) return '支援服務業';
  if (m >= 83 && m <= 84) return '公共行政及國防';
  if (m === 85)           return '教育業';
  if (m >= 86 && m <= 88) return '醫療保健及社會工作服務業';
  if (m >= 90 && m <= 93) return '藝術、娛樂及休閒服務業';
  if (m >= 94 && m <= 96) return '其他服務業';
  return '';
}

// 官方行業批次補全（本地腳本爬財政部稅籍後回寫）：以統編對應，後端換算大類
app.post('/api/admin/companies/set-industry-batch', requireAdmin, (req, res) => {
  const items = Array.isArray(req.body && req.body.items) ? req.body.items : [];
  if (!items.length) return res.status(400).json({ error: '無資料（items 為空）' });
  const data = db.load();
  const byTax = {};
  (data.companies || []).forEach(c => {
    const t = String(c.taxId || '').trim();
    if (t) (byTax[t] = byTax[t] || []).push(c);
  });
  let updated = 0, matched = 0, unmatched = 0;
  items.forEach(it => {
    const t = String(it.taxId || '').trim();
    const code = String(it.industryCode || '').trim();
    const list = byTax[t];
    if (!list) { unmatched++; return; }
    const chapter = chapterFromIndustryCode(code);
    if (!chapter) return;
    matched++;
    list.forEach(m => {
      m.industry = chapter;
      m.industryCode = code;
      m.industrySource = '財政部稅籍';
      m.updatedAt = new Date().toISOString();
      overwriteContactsIndustryByCompany(data, m.id, chapter);   // 覆蓋同步到該公司名片
      updated++;
    });
  });
  db.save(data);
  writeLog('SET_INDUSTRY_BATCH', req.session.user.username, 'system',
    `官方行業批次補全：對到 ${matched} 統編、更新 ${updated} 主檔、查無 ${unmatched}`, req);
  res.json({ success: true, received: items.length, matched, updated, unmatched });
});

// 企業主檔列表（含每家掛勾名片數）
app.get('/api/admin/companies', requireAdmin, (req, res) => {
  const data = db.load();
  const auth = loadAuth();
  const ownerNameMap = {};
  const usersByName = {};
  (auth.users || []).forEach(u => { ownerNameMap[u.username] = userLabel(u); usersByName[u.username] = u; });
  const countById = {};
  const ownersById = {};   // companyId -> Set(服務業務顯示名)，僅算「真實名片」，排除客戶池 placeholder
  const ownerUserById = {};   // companyId -> Set(owner username)，供推導 BU
  const realCompanyIds = new Set();   // 有「真實名片」(非 placeholder) 的公司 → 歷史資料
  (data.contacts || []).forEach(c => {
    if (c.deleted || !c.companyId) return;
    countById[c.companyId] = (countById[c.companyId] || 0) + 1;
    if (!c.isPlaceholder) {
      realCompanyIds.add(c.companyId);
      if (c.owner) {
        (ownersById[c.companyId] = ownersById[c.companyId] || new Set()).add(ownerNameMap[c.owner] || c.owner);
        (ownerUserById[c.companyId] = ownerUserById[c.companyId] || new Set()).add(c.owner);
      }
    }
  });
  const RC = respCtx({ session: { user: { role: 'admin' } } }, data, usersByName);
  const list = (data.companies || [])
    .map(c => ({ ...respStrip(c, RC), ...(RC ? respFields(c, RC) : {}), contactCount: countById[c.id] || 0, isNewImport: !realCompanyIds.has(c.id), owners: [...(ownersById[c.id] || [])], bu: companyBuUnion([...(ownerUserById[c.id] || [])], c.buImport, usersByName), region: c.region || '', customerCode: c.customerCode || '' }))
    .sort((a, b) => (b.contactCount - a.contactCount) || (a.name || '').localeCompare(b.name || '', 'zh-TW'));
  res.json(list);
});

// 企業主檔：資料一致性檢查報告（唯讀，匯入前的資料品質檢視）
app.get('/api/admin/companies/report', requireAdmin, (req, res) => {
  const data = db.load();
  const companies = data.companies || [];
  const contacts = (data.contacts || []).filter(c => !c.deleted);

  // 每主檔下的名片
  const byCompanyId = {};
  contacts.forEach(c => {
    if (!c.companyId) return;
    (byCompanyId[c.companyId] = byCompanyId[c.companyId] || []).push(c);
  });

  // 🔴 公司名不一致：同主檔下名片公司名出現 >1 種寫法，或唯一寫法與主檔正式名不同
  const nameConflicts = [];
  companies.forEach(m => {
    const cs = byCompanyId[m.id] || [];
    const variants = {};
    cs.forEach(c => {
      const nm = (c.company || '').trim();
      if (nm) variants[nm] = (variants[nm] || 0) + 1;
    });
    const distinct = Object.keys(variants);
    const masterName = (m.name || '').trim();
    const differsFromMaster = distinct.some(n => n !== masterName);
    if (distinct.length > 1 || (distinct.length === 1 && differsFromMaster)) {
      nameConflicts.push({
        companyId: m.id, taxId: m.taxId || '', masterName,
        variants: distinct.map(n => ({ name: n, count: variants[n] })).sort((a, b) => b.count - a.count),
        contactCount: cs.length,
      });
    }
  });

  // 🟡 無統編主檔（只能靠公司名比對，匯入前建議補統編）
  const noTaxId = companies
    .filter(m => !m.taxId)
    .map(m => ({ companyId: m.id, masterName: m.name, contactCount: (byCompanyId[m.id] || []).length }))
    .sort((a, b) => b.contactCount - a.contactCount);

  // ⚪ 缺資本額（GCIS 補全候選）
  const missingCapital = companies
    .filter(m => m.capital == null || m.capital === '')
    .map(m => ({ companyId: m.id, taxId: m.taxId || '', masterName: m.name, gcisEnriched: !!m.gcisEnriched }));

  // 🟠 名片未掛主檔（理論上 build 後應為 0；若有代表無統編且無公司名）
  const unlinked = contacts.filter(c => !c.companyId).length;

  res.json({
    summary: {
      totalCompanies: companies.length,
      totalContacts: contacts.length,
      withTaxId: companies.filter(m => m.taxId).length,
      withoutTaxId: noTaxId.length,
      capitalFilled: companies.filter(m => m.capital != null && m.capital !== '').length,
      nameConflicts: nameConflicts.length,
      unlinked,
    },
    nameConflicts,
    noTaxId,
    missingCapital,
  });
});

// 企業主檔：GCIS 一鍵補全（正式名稱 + 資本額 + 地址）
// 每次取「最前面未補全的 N 家」處理，補成功者下次自動退出名單；
// 失敗者（GCIS 逾時等）留在名單下次重試 → 不會被跳過。前端 loop 到 remaining=0。
app.post('/api/admin/companies/enrich-gcis', requireAdmin, async (req, res) => {
  const BATCH = 8;
  const data = db.load();
  const companies = data.companies || [];

  // 候選：有 8 碼統編、未補全、未查無、未標記統編錯誤
  //  · 沒統編（或統編非 8 碼）→ 本來就不在候選內，自動跳過
  //  · gcisTaxIdError（有統編但 GCIS 比對不到）→ 已知統編有誤，跳過不再重複查
  const targets = companies.filter(m =>
    /^\d{8}$/.test(String(m.taxId || '').trim()) && !m.gcisEnriched && !m.gcisNoData && !m.gcisTaxIdError);
  const totalRemaining = targets.length;
  const batch = targets.slice(0, BATCH);   // 永遠取最前面 N 家

  if (batch.length === 0) {
    return res.json({ success: true, enriched: 0, taxIdError: 0, failed: 0, remaining: 0, samples: [] });
  }

  const results = await Promise.allSettled(batch.map(async m => ({ m, info: await fetchGcisCompany(m.taxId) })));
  const twCapMap = await getTwseCapitalMap();   // 證交所 fallback（GCIS 漏掉的大型上市公司）

  let enriched = 0, taxIdError = 0, failed = 0;
  const samples = [];
  for (const r of results) {
    if (r.status !== 'fulfilled' || r.value.info === null) { failed++; continue; }  // 逾時/5xx → 留著重試
    const { m, info } = r.value;
    if (info.notFound) {
      // GCIS 公司登記查無 → 先試證交所上市清單（GCIS 不含資本額5億以上、商業發展署登記的大公司）
      const tw = twCapMap[String(m.taxId || '').trim()];
      if (tw && (tw.capital || tw.name)) {
        if (tw.name) m.name = tw.name;
        if (tw.capital != null) m.capital = tw.capital;
        m.gcisEnriched = true;
        m.gcisNoData = false;
        m.gcisTaxIdError = false;
        if (!m.gcisStatus) m.gcisStatus = '上市（證交所）';
        m.updatedAt = new Date().toISOString();
        enriched++;
        if (samples.length < 5) samples.push({ name: m.name, taxId: m.taxId, capital: m.capital });
        continue;
      }
      // 證交所也無 → 標記「統編錯誤」並跳過（不再重複查；請至列表修正統編後重補）
      m.gcisTaxIdError = true;
      m.gcisTaxIdErrorAt = new Date().toISOString();
      m.updatedAt = new Date().toISOString();
      taxIdError++;
      continue;
    }
    if (info.name) m.name = info.name;                 // 正式名稱（權威覆蓋）
    if (info.capital != null) m.capital = info.capital; // 資本額（原始數字）
    if (info.address && !m.address) m.address = info.address; // 地址只補空白
    if (info.representative && !m.representative) m.representative = info.representative;
    if (info.status) m.gcisStatus = info.status;       // 公司狀態（核准設立 / 合併解散 / 解散已清算…）
    m.gcisEnriched = true;
    m.gcisNoData = false;
    m.gcisTaxIdError = false;   // 若先前誤判、改對統編後重補成功 → 清除錯誤標記
    m.updatedAt = new Date().toISOString();
    enriched++;
    if (samples.length < 5) samples.push({ name: m.name, taxId: m.taxId, capital: m.capital });
  }

  db.save(data);
  const remaining = totalRemaining - enriched - taxIdError;   // 只剩逾時待重試的
  if (remaining === 0) {
    writeLog('ENRICH_GCIS', req.session.user.username, 'system', `GCIS 補全完成`, req);
  }
  res.json({ success: true, enriched, taxIdError, failed, remaining, samples });
});

// 企業主檔：單一公司彙整明細（聯絡人 + 商機 + 合約 + 帳款）
app.get('/api/admin/companies/:id/detail', requireAdmin, (req, res) => {
  const data = db.load();
  const company = (data.companies || []).find(c => c.id === req.params.id);
  if (!company) return res.status(404).json({ error: '找不到此企業主檔' });

  const auth = loadAuth();
  const userMap = {};
  const usersByName = {};
  (auth.users || []).forEach(u => { userMap[u.username] = userLabel(u); usersByName[u.username] = u; });
  const od = o => userMap[o.owner] || o.owner || '';

  const RC = respCtx({ session: { user: { role: 'admin' } } }, data, usersByName);   // 管理員全可見
  // 掛在此主檔的名片
  const contacts = (data.contacts || []).filter(c => !c.deleted && c.companyId === company.id);
  const contactIds = new Set(contacts.map(c => c.id));
  // 比對用公司名集合（主檔正式名 + 名片上各種公司名寫法）
  const names = new Set();
  if ((company.name || '').trim()) names.add((company.name || '').trim());
  contacts.forEach(c => { const n = (c.company || '').trim(); if (n) names.add(n); });

  // 商機：contactId 命中 或 公司名命中
  const opps = (data.opportunities || []).filter(o =>
    (o.contactId && contactIds.has(o.contactId)) || names.has((o.company || '').trim())
  );
  // 合約 / 帳款：公司名命中
  const contracts = (data.contracts || []).filter(x => !x.deleted && names.has((x.company || '').trim()));
  const receivables = (data.receivables || []).filter(r => names.has((r.company || '').trim()));

  res.json({
    company: { ...respStrip(company, RC), ...(RC ? respFields(company, RC) : {}), bu: companyBuUnion([...new Set(contacts.filter(c => !c.isPlaceholder).map(c => c.owner))], company.buImport, usersByName) },
    contacts: contacts.map(c => ({
      id: c.id, name: c.name, title: c.title, phone: c.phone, mobile: c.mobile, email: c.email,
      ownerDisplay: od(c), isPrimary: !!c.isPrimary,
      employmentStatus: c.employmentStatus || (c.isResigned ? 'resigned' : 'active'),
    })),
    opps: opps.map(o => ({
      id: o.id, company: o.company, product: o.product || o.category || '', amount: parseFloat(o.amount) || 0,
      stage: o.stage, expectedDate: o.expectedDate || '', achievedDate: o.achievedDate || '', ownerDisplay: od(o),
    })),
    contracts: contracts.map(x => ({
      id: x.id, product: x.product || '', amount: parseFloat(x.amount) || 0,
      startDate: x.startDate || '', endDate: x.endDate || '', ownerDisplay: od(x),
    })),
    receivables: receivables.map(r => ({
      id: r.id, invoiceNo: r.invoiceNo || '', amount: parseFloat(r.amount) || 0,
      dueDate: r.dueDate || '', status: r.status || '', ownerDisplay: od(r),
    })),
  });
});

// ════════════════════════════════════════════════════════════
// 🏢 企業主檔（使用者端）— 依權限只看「自己轄下客戶」的公司
//   可見規則完全沿用 getViewableOwners + filterByBu，與聯絡人清單一致
// ════════════════════════════════════════════════════════════
// 我的企業主檔清單（有可見名片的公司才出現，contactCount 為可見名片數）
app.get('/api/companies', requireAuth, (req, res) => {
  const data = db.load();
  const owners = new Set(getViewableOwners(req, 'contacts'));
  let contacts = (data.contacts || []).filter(c => !c.deleted && owners.has(c.owner));
  contacts = filterByBu(req, contacts);

  const auth = loadAuth();
  const ownerNameMap = {};
  const usersByName = {};
  (auth.users || []).forEach(u => { ownerNameMap[u.username] = userLabel(u); usersByName[u.username] = u; });
  const ownersById = {};   // companyId -> Set(服務業務顯示名)，僅算「真實名片」
  const ownerUserById = {};   // companyId -> Set(owner username)，供推導 BU
  contacts.forEach(c => {
    if (c.companyId && !c.isPlaceholder && c.owner) {
      (ownersById[c.companyId] = ownersById[c.companyId] || new Set()).add(ownerNameMap[c.owner] || c.owner);
      (ownerUserById[c.companyId] = ownerUserById[c.companyId] || new Set()).add(c.owner);
    }
  });

  const countById = {};
  contacts.forEach(c => { if (c.companyId) countById[c.companyId] = (countById[c.companyId] || 0) + 1; });

  // 全域：哪些公司有「真實名片」(非 placeholder) → 區分歷史資料 vs 新匯入（與後台一致）
  const realCompanyIds = new Set();
  (data.contacts || []).forEach(c => { if (!c.deleted && !c.isPlaceholder && c.companyId) realCompanyIds.add(c.companyId); });

  // 行銷/admin 是企業主檔的維護者 → 連「尚無名片」的主檔（如剛匯入）也要看得到，
  // 數字才會與後台一致；一般業務維持只看「自己客戶所屬」的公司（有名片者）。
  const seeAll = isAdminOrMarketing(req);
  const RC = respCtx(req, data, usersByName);   // 責任業務欄位（COMPANY_CARD_TASKS=off 時為 null＝不多帶任何欄位）
  const companies = (data.companies || [])
    .filter(m => seeAll || countById[m.id])
    .map(m => ({
      ...(RC ? respFields(m, RC) : {}),
      id: m.id, name: m.name, taxId: m.taxId || '', capital: m.capital,
      industry: m.industry || '', address: m.address || '', website: m.website || '',
      representative: m.representative || '', gcisEnriched: !!m.gcisEnriched,
      contactCount: countById[m.id] || 0,
      isNewImport: !realCompanyIds.has(m.id),
      createdAt: m.createdAt || '',
      owners: [...(ownersById[m.id] || [])],
      bu: companyBuUnion([...(ownerUserById[m.id] || [])], m.buImport, usersByName),
      region: m.region || '',
      ...(m.foreign ? { foreign: true } : {}),
      customerCode: m.customerCode || '',
    }))
    .sort((a, b) => (b.contactCount - a.contactCount) || (a.name || '').localeCompare(b.name || '', 'zh-TW'));
  res.json(companies);
});

// ── 企業主檔「疑似重複」清單（只讀偵測＋「標記為非重複」；不合併、不刪除）。限行銷／管理員。邏輯在 lib/companyDuplicates.js ──
// 注意：必須註冊在 GET /api/companies/:id 之前。
const companyDup = require('./lib/companyDuplicates');
function dupScan(data) {
  const r = companyDup.run({ companies: data.companies || [], contacts: data.contacts || [], loose: normalizeCompanyLoose });
  const ign = data.companyDupIgnores || {};
  r.groups.forEach(g => { g.dismissed = !!ign[g.key]; if (g.dismissed) g.dismissedBy = ign[g.key].by || ''; });
  return r;
}
app.get('/api/companies/duplicates', requireAuth, (req, res) => {
  if (!isAdminOrMarketing(req)) return res.status(403).json({ error: '無權限（限管理員/行銷）' });
  const r = dupScan(db.load());
  const open = r.groups.filter(g => !g.dismissed);
  res.json({ groups: r.groups, summary: { open: open.length, high: open.filter(g => g.level === 'high').length, low: open.filter(g => g.level === 'low').length, dismissed: r.groups.length - open.length } });
});
app.post('/api/companies/duplicates/dismiss', requireAuth, (req, res) => {
  if (!isAdminOrMarketing(req)) return res.status(403).json({ error: '無權限（限管理員/行銷）' });
  const key = companyDup.keyOf((req.body || {}).ids);
  const undo = !!(req.body || {}).undo;
  const data = db.load();
  const g = dupScan(data).groups.find(x => x.key === key);
  if (!g) return res.status(404).json({ error: '找不到這組疑似重複（資料可能已變動，請重新整理）' });
  if (!data.companyDupIgnores) data.companyDupIgnores = {};
  const by = req.session.user.username;
  if (undo) delete data.companyDupIgnores[key];
  else {
    data.companyDupIgnores[key] = { by, at: new Date().toISOString() };
    const keys = Object.keys(data.companyDupIgnores);
    if (keys.length > 2000) keys.sort((a, b) => String(data.companyDupIgnores[a].at).localeCompare(String(data.companyDupIgnores[b].at))).slice(0, keys.length - 2000).forEach(k => delete data.companyDupIgnores[k]);
  }
  db.save(data);
  writeLog(undo ? 'RESTORE_COMPANY_DUP' : 'DISMISS_COMPANY_DUP', by, g.members.map(m => m.name).join(' / ').slice(0, 120), (undo ? '還原為疑似重複' : '標記為非重複') + `（${g.members.length} 筆主檔）`, req);
  res.json({ success: true });
});

// ── 企業主檔「篩選 TA」（EDM 用）：公司條件 → 聯絡人名單；範圍＝呼叫者本來看得到的名片／公司，客戶池排除 ──
// 查詢（數量）所有看得到企業主檔的人都可用；預覽 Email 與下載要有「可下載客戶名單」權限（與 GET /api/export 同一道）。邏輯在 lib/companyTa.js。
const companyTa = require('./lib/companyTa');
function taCanDownload(req) {
  const u = (loadAuth().users || []).find(x => x.username === req.session.user.username);
  return !!(u && (u.canDownloadContacts || u.role === 'admin'));
}
function taScope(req) {
  const data = db.load();
  const usersByName = {};
  (loadAuth().users || []).forEach(u => { usersByName[u.username] = u; });
  const owners = new Set(getViewableOwners(req, 'contacts'));
  let contacts = (data.contacts || []).filter(c => !c.deleted && c.owner !== POOL_USERNAME && owners.has(c.owner));
  contacts = filterByBu(req, contacts);
  contacts = filterByViewGroup(req, contacts, c => c.company);
  const countById = {};
  contacts.forEach(c => { if (c.companyId) countById[c.companyId] = (countById[c.companyId] || 0) + 1; });
  const seeAll = isAdminOrMarketing(req);
  const companies = (data.companies || []).filter(m => seeAll || countById[m.id]);
  const oOwners = new Set(getViewableOwners(req, 'opportunities'));
  const opps = filterByBu(req, (data.opportunities || []).filter(o => oOwners.has(o.owner)));
  return { data, usersByName, contacts, companies, opps, buUnion: (names, imp) => companyBuUnion(names, imp, usersByName) };
}
app.get('/api/companies/ta/options', requireAuth, (req, res) => {
  const s = taScope(req);
  const tally = key => { const m = new Map(); s.companies.forEach(c => { const v = String(c[key] || '').trim(); if (v) m.set(v, (m.get(v) || 0) + 1); }); return [...m].map(([name, n]) => ({ name, n })).sort((a, b) => a.name.localeCompare(b.name, 'zh-TW')); };
  const label = un => (s.usersByName[un] ? userLabel(s.usersByName[un]) : un);
  const svc = new Set(), resp = new Set();
  s.contacts.forEach(c => { if (!c.isPlaceholder && c.owner) svc.add(c.owner); });
  s.companies.forEach(c => (Array.isArray(c.responsibleSales) ? c.responsibleSales : []).forEach(u => resp.add(u)));
  const people = set => [...set].map(username => ({ username, label: label(username) })).sort((a, b) => a.label.localeCompare(b.label, 'zh-TW'));
  res.json({ industries: tally('industry'), regions: tally('region'), bus: VALID_BUS.slice(), services: people(svc), responsible: people(resp), canDownload: taCanDownload(req), total: s.companies.length });
});
app.post('/api/companies/ta/query', requireAuth, (req, res) => {
  const s = taScope(req);
  const r = companyTa.run({ companies: s.companies, contacts: s.contacts, opps: s.opps, buUnion: s.buUnion, filters: (req.body || {}).filters, opts: (req.body || {}).opts });
  const canDownload = taCanDownload(req);
  const preview = canDownload ? r.rows.slice(0, 20).map(x => ({ company: x.company.name || '', contact: x.contact.name || '', title: x.contact.title || '', email: x.contact.email || '' })) : [];
  res.json({ stats: r.stats, canDownload, preview });
});
app.post('/api/companies/ta/export', requireAuth, (req, res) => {
  if (!taCanDownload(req)) return res.status(403).json({ error: '您沒有下載客戶名單的權限' });
  const s = taScope(req);
  const body = req.body || {};
  const r = companyTa.run({ companies: s.companies, contacts: s.contacts, opps: s.opps, buUnion: s.buUnion, filters: body.filters, opts: body.opts });
  const mode = body.mode === 'companies' ? 'companies' : 'contacts';
  const buOf = new Map(r.matched.map(x => [x.company.id, x.bu.join('/')]));
  const capOf = m => { const n = Number(m.capital); return Number.isFinite(n) && n > 0 ? n : ''; };
  let rows;
  if (mode === 'companies') {
    const cnt = {}; r.rows.forEach(x => { cnt[x.company.id] = (cnt[x.company.id] || 0) + 1; });
    rows = r.matched.map(x => ({ '公司名稱': x.company.name || '', '統一編號': x.company.taxId || '', '產業': x.company.industry || '', '區域': x.company.region || '',
      '資本額': capOf(x.company), 'BU': x.bu.join('/'), '符合條件的聯絡人數': cnt[x.company.id] || 0, '地址': x.company.address || '', '官網': x.company.website || '' }));
  } else {
    rows = r.rows.map(x => ({ '公司名稱': x.company.name || '', '統一編號': x.company.taxId || '', '產業': x.company.industry || '', '區域': x.company.region || '',
      '資本額': capOf(x.company), 'BU': buOf.get(x.company.id) || '', '姓名': x.contact.name || '', '職稱': x.contact.title || '', 'Email': x.contact.email || '',
      '電話': x.contact.phone || '', '手機': x.contact.mobile || '' }));
  }
  if (rows.length > 50000) return res.status(413).json({ error: '符合筆數超過 5 萬，請縮小條件後再下載' });
  const ws = XLSX.utils.json_to_sheet(rows);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, mode === 'companies' ? '公司' : '聯絡人');
  const buf = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
  auditExport(req, 'EXPORT_TA', rows.length, `篩選TA（${mode === 'companies' ? '公司清單' : '聯絡人名單'}）；${companyTa.summarizeFilters(r.filters)}；${companyTa.summarizeOpts(r.opts)}；符合 ${r.stats.companies} 家公司`);
  res.setHeader('Content-Disposition', 'attachment; filename="ta-list.xlsx"');
  res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  res.send(buf);
});

// ── 權限：admin 或 marketing（企業主檔匯入匯出、產業分類管理）──
function isAdminOrMarketing(req) {
  return ['admin', 'marketing'].includes(req.session && req.session.user && req.session.user.role);
}
const sortZh = (a, b) => String(a).localeCompare(String(b), 'zh-TW');

// ── 產業分類清單（動態，初始空白，行銷/admin 可增刪）──
app.get('/api/industries', requireAuth, (req, res) => {
  const data = db.load();
  res.json((data.industries || []).slice().sort(sortZh));
});
app.post('/api/industries', requireAuth, (req, res) => {
  if (!isAdminOrMarketing(req)) return res.status(403).json({ error: '無權限（限管理員/行銷）' });
  const name = String(req.body && req.body.name || '').trim();
  if (!name) return res.status(400).json({ error: '請輸入分類名稱' });
  const data = db.load();
  if (!data.industries) data.industries = [];
  if (!data.industries.includes(name)) {
    data.industries.push(name);
    db.save(data);
    writeLog('ADD_INDUSTRY', req.session.user.username, name, '新增產業分類', req);
  }
  res.json({ success: true, industries: data.industries.slice().sort(sortZh) });
});
app.delete('/api/industries/:name', requireAuth, (req, res) => {
  if (!isAdminOrMarketing(req)) return res.status(403).json({ error: '無權限（限管理員/行銷）' });
  const name = decodeURIComponent(req.params.name || '');
  const data = db.load();
  data.industries = (data.industries || []).filter(x => x !== name);
  db.save(data);
  writeLog('DEL_INDUSTRY', req.session.user.username, name, '刪除產業分類', req);
  res.json({ success: true, industries: (data.industries || []).slice().sort(sortZh) });
});

// ── 批次覆蓋整份產業分類清單（限管理員/行銷）──
app.put('/api/industries', requireAuth, (req, res) => {
  if (!isAdminOrMarketing(req)) return res.status(403).json({ error: '無權限（限管理員/行銷）' });
  const raw = Array.isArray(req.body && req.body.industries) ? req.body.industries : null;
  if (!raw) return res.status(400).json({ error: '請提供 industries 陣列' });
  const seen = new Set(); const list = [];
  raw.forEach(x => { const n = String(x || '').trim(); if (n && !seen.has(n)) { seen.add(n); list.push(n); } });
  const data = db.load();
  const before = (data.industries || []).length;
  data.industries = list;
  db.save(data);
  writeLog('REPLACE_INDUSTRIES', req.session.user.username, 'system', `批次覆蓋產業清單：${before} → ${list.length} 項`, req);
  res.json({ success: true, industries: list.slice().sort(sortZh) });
});

// ── 清理不在清單內的產業值（清空）＋通知行銷（限管理員/行銷；?dryRun=1 只預覽不落地）──
app.post('/api/industries/cleanup', requireAuth, (req, res) => {
  if (!isAdminOrMarketing(req)) return res.status(403).json({ error: '無權限（限管理員/行銷）' });
  const dryRun = req.query.dryRun === '1' || !!(req.body && req.body.dryRun === true);
  const data = db.load();
  const set = new Set((data.industries || []).map(x => String(x || '').trim()).filter(Boolean));
  const offList = {};
  let contactsCleared = 0, companiesCleared = 0;
  (data.contacts || []).forEach(c => {
    if (c.deleted) return;
    const v = String(c.industry || '').trim();
    if (v && !set.has(v)) {
      (offList[v] = offList[v] || { contacts: 0, companies: 0 }).contacts++;
      contactsCleared++;
      if (!dryRun) c.industry = '';
    }
  });
  (data.companies || []).forEach(m => {
    const v = String(m.industry || '').trim();
    if (v && !set.has(v)) {
      (offList[v] = offList[v] || { contacts: 0, companies: 0 }).companies++;
      companiesCleared++;
      if (!dryRun) m.industry = '';
    }
  });
  const offListArr = Object.entries(offList).map(([value, n]) => ({ value, contacts: n.contacts, companies: n.companies }))
    .sort((a, b) => (b.contacts + b.companies) - (a.contacts + a.companies));
  // 待補公司數：有真實名片、且產業（清理後）為空的公司（willBeEmpty 對 dryRun 與正式都成立）
  const realCompanyIds = new Set();
  (data.contacts || []).forEach(c => { if (!c.deleted && !c.isPlaceholder && c.companyId) realCompanyIds.add(c.companyId); });
  let pendingCompanies = 0;
  (data.companies || []).forEach(m => {
    if (!realCompanyIds.has(m.id)) return;
    const v = String(m.industry || '').trim();
    if (!v || !set.has(v)) pendingCompanies++;
  });

  if (dryRun) {
    return res.json({ dryRun: true, contactsToClear: contactsCleared, companiesToClear: companiesCleared, offList: offListArr, pendingCompaniesAfter: pendingCompanies });
  }
  db.save(data);
  writeLog('CLEANUP_INDUSTRIES', req.session.user.username, 'system', `清空越界產業：名片 ${contactsCleared} 張、公司 ${companiesCleared} 家；待補公司 ${pendingCompanies} 家`, req);
  let notified = 0;
  if (contactsCleared || companiesCleared || pendingCompanies) {
    const auth = loadAuth();
    const mkts = (auth.users || []).filter(u => u.role === 'marketing' && u.active !== false);
    const title = '🏭 產業分類整頓：待補產業';
    const body = `已依最新產業清單清理：清空名片 ${contactsCleared} 張、公司 ${companiesCleared} 家的舊產業值。目前約 ${pendingCompanies} 家客戶產業待補，請至企業主檔設定正確產業。`;
    mkts.forEach(u => { try { pushNotification(u.username, 'industry_cleanup', title, body, null); } catch {} });
    notified = mkts.length;
  }
  res.json({ success: true, contactsCleared, companiesCleared, offList: offListArr, pendingCompaniesAfter: pendingCompanies, notifiedMarketers: notified });
});

// ── 企業主檔匯出（admin + 行銷）──
app.get('/api/companies/export', requireAuth, (req, res) => {
  if (!isAdminOrMarketing(req)) return res.status(403).json({ error: '無權限（限管理員/行銷）' });
  const data = db.load();
  const countById = {};
  (data.contacts || []).forEach(c => { if (!c.deleted && c.companyId) countById[c.companyId] = (countById[c.companyId] || 0) + 1; });
  const headers = ['公司名稱', '統一編號', '產業', '區域', '客戶代號', '境外', '資本額', '名片數', '資料來源'];
  const rows = (data.companies || []).map(m => [
    m.name || '', m.taxId || '', m.industry || '', m.region || '', m.customerCode || '', m.foreign ? '是' : '',
    (m.capital != null && m.capital !== '') ? m.capital : '',
    countById[m.id] || 0, m.industrySource || ''
  ]);
  const ws = XLSX.utils.aoa_to_sheet([headers, ...rows]);
  ws['!cols'] = [{ wch: 30 }, { wch: 14 }, { wch: 16 }, { wch: 10 }, { wch: 12 }, { wch: 8 }, { wch: 16 }, { wch: 8 }, { wch: 14 }];
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, '企業主檔');
  const buf = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
  auditExport(req, 'EXPORT_COMPANY_MASTER', rows.length, `企業主檔（角色=${req.session.user.role}，全量）`, 'xlsx');
  res.setHeader('Content-Disposition', `attachment; filename*=UTF-8''${encodeURIComponent('企業主檔.xlsx')}`);
  res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  res.send(buf);
});

// ── 企業主檔匯入（admin + 行銷）──
// 最基本：公司名稱 + 統一編號（可含產業）；upsert by 統編；新產業自動加入清單
// ?dryRun=1：只試算不寫入，回傳將新增/更新/疑似重複的明細供前端預覽確認
app.post('/api/companies/import', requireAuth,
  (req, res, next) => uploadImport.single('file')(req, res, next), xlsxGuard,
  (req, res) => {
    if (!isAdminOrMarketing(req)) return res.status(403).json({ error: '無權限（限管理員/行銷）' });
    if (!req.file) return res.status(400).json({ error: '請上傳 Excel 檔案' });
    let rows;
    try {
      const wb = XLSX.read(req.file.buffer, { type: 'buffer' });
      rows = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, defval: '' });
    } catch (e) { return res.status(400).json({ error: '檔案解析失敗，請確認格式' }); }
    if (rows.length < 2) return res.status(400).json({ error: '檔案無資料列' });
    const header = rows[0].map(h => String(h).trim());
    const find = (...keys) => { for (const k of keys) { const i = header.findIndex(h => h.includes(k)); if (i >= 0) return i; } return -1; };
    const COL = { name: find('公司名稱', '公司'), taxId: find('統一編號', '統編'), industry: find('產業'), serviceOwner: find('服務業務'), region: find('區域', '地區'), customerCode: find('客戶代號', '客戶編號'), foreign: find('境外') };
    if (COL.name < 0 && COL.taxId < 0) return res.status(400).json({ error: '缺少「公司名稱」或「統一編號」欄位' });

    const dryRun = req.query.dryRun === '1';
    const toPool = req.query.toPool === '1';   // 匯入後把「無名片主檔」建成客戶池待補名片
    const dataRows = rows.slice(1);
    const data = db.load();
    // 乾跑：在 companies/industries 的 clone 上跑，丟棄不落地；正式：直接在 data 上跑
    const working = dryRun
      ? { companies: JSON.parse(JSON.stringify(data.companies || [])), industries: [...(data.industries || [])] }
      : data;
    const _authImp = loadAuth();
    const _usersByName = {}; const _displayToUser = {};
    (_authImp.users || []).forEach(u => { _usersByName[u.username] = u; _displayToUser[u.displayName || u.username] = u.username; });
    (_authImp.users || []).forEach(u => { if (u.nickname) _displayToUser[u.nickname] = u.username; });
    const _respNow = new Date().toISOString();
    const out = runCompanyImport(working, dataRows, COL, {
      usersByName: _usersByName, displayToUser: _displayToUser,
      // 服務業務欄同時寫入「責任業務」（預設只在公司尚無責任業務時填入；?overwriteResponsible=1 才覆蓋）。COMPANY_CARD_TASKS=off 時 null＝完全不碰
      responsible: cardTasks.enabled() ? { on: true, overwrite: req.query.overwriteResponsible === '1', nowIso: _respNow } : null,
    });
    const _respOut = out.responsible ? {
      assigned: out.responsible.assigned, kept: out.responsible.kept, unchanged: out.responsible.unchanged,
      notFound: out.responsible.notFoundCount, notFoundNames: out.responsible.notFoundNames,
      ineligible: out.responsible.ineligible, overwrite: out.responsible.overwrite,
    } : null;

    // 客戶池候選：本次處理到、但「目前沒有任何名片」的主檔（用真實 data.contacts 判斷；
    // 已含上次建的 placeholder，重匯不會重複）。dryRun/commit 一致。
    const contactCompanyIds = new Set();
    (data.contacts || []).forEach(c => { if (!c.deleted && c.companyId) contactCompanyIds.add(c.companyId); });
    const poolCandidates = (out.touched || []).filter(t => !contactCompanyIds.has(t.id));

    if (dryRun) {
      return res.json({
        dryRun: true,
        totalRows: dataRows.length,
        created: out.created, updated: out.updated, duplicates: out.duplicates, skipped: out.skipped,
        noTaxId: out.noTaxId,                      // 無統編的新公司數（如國外客戶）→ 警示
        industriesAdded: out.industriesAdded,
        duplicateSamples: out.dupList.slice(0, 50),
        updateSamples: out.updateList.slice(0, 50),
        noTaxIdSamples: out.noTaxIdList.slice(0, 50),
        poolPlaceholders: poolCandidates.length,   // 勾選放入池時，將建立的待補名片數
        ...(_respOut ? { responsible: _respOut } : {}),   // 責任業務：已指定／沿用既有（未覆蓋）／找不到的名稱
      });
    }

    let poolCreated = 0;
    if (toPool) {
      for (const t of poolCandidates) {
        createPoolPlaceholder(data, { company: t.name, taxId: t.taxId, companyId: t.id }, req);
        poolCreated++;
      }
    }

    db.save(data);
    writeLog('IMPORT_COMPANIES', req.session.user.username, 'system',
      `企業主檔匯入：新增 ${out.created}、更新 ${out.updated}、疑似重複 ${out.duplicates}、略過 ${out.skipped}、新產業 ${out.industriesAdded.length}` +
      (toPool ? `、客戶池待補名片 ${poolCreated}` : '') +
      (_respOut ? `、責任業務指定 ${_respOut.assigned} 家（沿用既有 ${_respOut.kept}、找不到名稱 ${_respOut.notFound}）` : ''), req);
    let _respNotified = 0;
    if (out.responsible && out.responsible.assigned) {
      const smp = out.responsible.samples.map(x => `${x.company}：${(x.from || []).join('、') || '(空)'} → ${(x.to || []).join('、')}`).join('；');
      writeLog('SET_COMPANY_RESPONSIBLE', req.session.user.username, 'import',
        `企業主檔匯入指定責任業務 ${out.responsible.assigned} 家${out.responsible.overwrite ? '（覆蓋模式）' : ''}${smp ? '｜例：' + smp : ''}`, req);
      _respNotified = respNotifyAssigned(out.responsible.addedByUser);
    }
    res.json({ success: true, created: out.created, updated: out.updated, duplicates: out.duplicates, skipped: out.skipped, industriesAdded: out.industriesAdded, poolCreated,
      ...(_respOut ? { responsible: Object.assign({}, _respOut, { notifiedUsers: _respNotified }) } : {}) });
  });

// ── 企業主檔單筆新增（admin + 行銷）──
// 與匯入共用 runCompanyImport（唯一建檔邏輯）；已存在同比對鍵 → 409 EXISTS；同名不同鍵（疑似重複）→ 409 SIMILAR，帶 force 才建
app.post('/api/companies', requireAuth, (req, res) => {
  if (!isAdminOrMarketing(req)) return res.status(403).json({ error: '無權限（限管理員/行銷）' });
  const b = req.body || {};
  const cl = (v, n) => String(v == null ? '' : v).replace(/[\u0000-\u001f\u007f]/g, ' ').trim().slice(0, n);
  const name = cl(b.name, 120), taxId = cl(b.taxId, 8), industry = cl(b.industry, 60), region = cl(b.region, 40), customerCode = cl(b.customerCode, 40);
  const foreign = b.foreign === true;
  if (!name) return res.status(400).json({ error: '請輸入公司名稱' });
  if (foreign && taxId) return res.status(400).json({ error: '境外公司不填統一編號（若有統編請取消勾選境外）' });
  if (taxId && !/^\d{8}$/.test(taxId)) return res.status(400).json({ error: '統一編號須為 8 碼數字（無統編請留空）' });
  const data = db.load();
  if (industry && !(data.industries || []).includes(industry)) return res.status(400).json({ error: '產業不在分類清單內，請先到「產業分類」新增' });
  const key = companyMatchKey(taxId, name);
  const exist = (data.companies || []).find(c => c.matchKey === key);
  if (exist) return res.status(409).json({ code: 'EXISTS', error: '此企業主檔已存在：' + (exist.name || ''), existing: { id: exist.id, name: exist.name || '', taxId: exist.taxId || '' } });
  const nn = normalizeCompanyLoose(name);
  const twins = nn.length >= 2 ? (data.companies || []).filter(c => !c.deleted && normalizeCompanyLoose(c.name) === nn).slice(0, 5) : [];
  if (twins.length && b.force !== true) return res.status(409).json({ code: 'SIMILAR', error: '已有名稱相近的企業主檔，確認不是同一家才可繼續建立', similar: twins.map(c => ({ id: c.id, name: c.name || '', taxId: c.taxId || '' })) });
  const out = runCompanyImport(data, [[name, taxId, industry, region, customerCode, foreign ? '是' : '']], { name: 0, taxId: 1, industry: 2, region: 3, customerCode: 4, foreign: 5, serviceOwner: -1 }, { usersByName: {}, displayToUser: {}, responsible: null });
  const t = (out.touched || [])[0];
  if (!t || !(out.created + out.duplicates)) return res.status(400).json({ error: '無法建立（資料不完整）' });
  let poolCreated = 0;
  if (b.toPool === true) { createPoolPlaceholder(data, { company: t.name, taxId: t.taxId, companyId: t.id }, req); poolCreated = 1; }
  db.save(data);
  writeLog('CREATE_COMPANY', req.session.user.username, t.name, `單筆新增企業主檔｜統編=${t.taxId || '無'}${foreign ? '｜境外' : ''}${industry ? '｜產業=' + industry : ''}${region ? '｜區域=' + region : ''}${poolCreated ? '｜放入客戶池' : ''}${twins.length ? '｜已確認非重複（' + twins.length + ' 筆同名）' : ''}`, req);
  res.json({ success: true, id: t.id, name: t.name, poolCreated });
});

// ── 企業主檔匯入範本下載（admin + 行銷）──
// 欄位須與 POST /api/companies/import 實際解析的欄位一致（見該處的 COL）；
// 匯入只讀「第一個工作表」，所以說明頁一定要放第二張，否則會被當成資料列。
app.get('/api/companies/import-template', requireAuth, (req, res) => {
  if (!isAdminOrMarketing(req)) return res.status(403).json({ error: '無權限（限管理員/行銷）' });
  const headers = ['公司名稱', '統一編號', '產業', '服務業務', '區域', '客戶代號', '境外'];
  const sample1 = ['台灣積體電路製造股份有限公司', '22099131', '半導體', 'David', '新竹', 'C0001', ''];
  const sample2 = ['中國砂輪企業股份有限公司', '03089008', '製造業', 'David、Peter', '台北', '', ''];
  const ws = XLSX.utils.aoa_to_sheet([headers, sample1, sample2]);
  ws['!cols'] = [{ wch: 34 }, { wch: 14 }, { wch: 16 }, { wch: 18 }, { wch: 10 }, { wch: 12 }, { wch: 8 }];

  const guide = [
    ['欄位', '必填', '說明'],
    ['公司名稱', '與統一編號擇一', '公司正式名稱。有統編時以統編比對既有主檔，沒有統編才以公司名稱比對。'],
    ['統一編號', '與公司名稱擇一', '同統編的公司會「更新」而不是重複新增；既有主檔已有統編時不會被覆蓋。無統編（如國外客戶）仍可匯入，但只能用公司名稱去重。'],
    ['產業', '否', '填了就覆蓋既有產業。產業清單中沒有的名稱會被自動新增為新產業，請留意不要打錯字。'],
    ['服務業務', '否', cardTasks.enabled()
      ? '填業務的「帳號」或「顯示名稱」，多位用「、」「,」「/」分隔。系統會做兩件事：①依該業務所屬的 BU，把 BU 標到這家公司（只增加、不移除）；' +
        '②把找到的業務指定為這家公司的「責任業務」——該業務名下若還沒有這家公司的名片，登入時會收到「請補名片」待辦，補上名片後自動消失。' +
        '公司已經有責任業務時預設不覆蓋（匯入畫面可勾「覆蓋既有責任業務」）。注意：這不是指定名片擁有者——列表上「服務業務」欄的人名，仍由該公司名下名片的擁有者自動帶出。' +
        '名字在系統中找不到、或該帳號不能擁有名片（例如行銷、停用帳號）時，不會指定責任業務，預覽與結果會列出。'
      : '填業務的「帳號」或「顯示名稱」，多位用「、」「,」「/」分隔。系統會依該業務所屬的 BU，把 BU 標到這家公司（只增加、不移除）。' +
        '注意：這不是指定名片擁有者——列表上「服務業務」欄的人名，是由該公司名下名片的擁有者自動帶出。名字在系統中找不到時會被忽略，不會報錯。'],
    ['區域', '否', '自由文字（例：北區、新竹）。'],
    ['客戶代號', '否', 'ERP／客戶端的代號，自由文字。'],
    ['境外', '否', '境外（無統編）公司填「是」；國內填「否」；留空＝不變更。境外公司不會出現在匯入預覽的「無統編」警示，之後也可在 EDM 篩選用「境外」條件。'],
    ['通用規則', '', '格子留空＝不變更既有資料（不會清空）。「範例」兩列請先刪除再匯入。'],
  ];
  const wsGuide = XLSX.utils.aoa_to_sheet(guide);
  wsGuide['!cols'] = [{ wch: 12 }, { wch: 16 }, { wch: 100 }];

  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, '企業主檔匯入範本');   // 必須是第一張（匯入只讀這張）
  XLSX.utils.book_append_sheet(wb, wsGuide, '填寫說明');
  const buf = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
  res.setHeader('Content-Disposition', `attachment; filename*=UTF-8''${encodeURIComponent('企業主檔匯入範本.xlsx')}`);
  res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  res.send(buf);
});

// ════════════════════════════════════════════════════════════
//  YoY 營收同期比（BI 報表）— 與 CRM 名片/商機資料完全區隔
//  資料存於 data.yoyRevenue（獨立命名空間），CRM 營運邏輯不會碰它。
//  匯入：admin（日後加 'secretary' 即可開放秘書）；檢視：admin + executive（長官）。
// ════════════════════════════════════════════════════════════
// 檢視（view）：併入「角色功能權限表」的 'yoy' 功能 → admin 可在勾選表逐角色開放。
// 匯入（import）：仍以角色硬編，限 admin + 秘書（避免他人誤改歷史營收資料），不放進勾選表。
const YOY_IMPORT_ROLES = ['admin', 'secretary'];
function canViewYoy(req) {
  const role = req.session.user && req.session.user.role;
  if (!role) return false;
  // 有 'yoy' 功能權限者可看；匯入角色（admin/秘書）一定可看（否則無法操作上傳）
  return getUserFeatures(role).includes('yoy') || YOY_IMPORT_ROLES.includes(role);
}
function canImportYoy(req) { return !!(req.session.user && YOY_IMPORT_ROLES.includes(req.session.user.role)); }

// 解析 YoY 活頁簿：每個「四位數年份」工作表 → 該年資料列（依表頭文字定位欄位，容忍欄位順序不同）
function parseYoyWorkbook(buffer) {
  const wb = XLSX.read(buffer, { type: 'buffer' });
  const years = {};
  const warnings = [];
  for (const sheetName of wb.SheetNames) {
    const ym = String(sheetName).trim().match(/^(\d{4})$/);
    if (!ym) continue;                          // 只處理「西元年」工作表；BP 客戶對照表等其他工作表一律忽略、不解析、不儲存
    const year = ym[1];
    const rows = XLSX.utils.sheet_to_json(wb.Sheets[sheetName], { header: 1, defval: null, blankrows: false });
    if (!rows.length) continue;
    const header = (rows[0] || []).map(h => (h == null ? '' : String(h).trim()));
    const find = (...keys) => { for (const k of keys) { const i = header.findIndex(h => h.includes(k)); if (i >= 0) return i; } return -1; };
    const colProject  = find('專案');
    const colCustomer = find('客戶名稱', '客戶');
    const colDept     = find('部門');
    const colService  = find('服務項目', '項目別');
    const colTotal    = find('合計');
    const colMargin   = find('平均毛利', '毛利');
    const monthCols = {};                        // 月份(1-12) → 欄索引（表頭含「N月」）
    header.forEach((h, i) => { const m = h.match(/(\d{1,2})\s*月/); if (m) { const n = +m[1]; if (n >= 1 && n <= 12 && monthCols[n] === undefined) monthCols[n] = i; } });
    if (Object.keys(monthCols).length === 0) { warnings.push(`工作表「${sheetName}」找不到月份欄（如「1月」），已略過`); continue; }
    if (colService < 0) { warnings.push(`工作表「${sheetName}」找不到「服務項目別」欄，已略過`); continue; }
    const out = [];
    for (let r = 1; r < rows.length; r++) {
      const row = rows[r] || [];
      const num = (i) => { if (i < 0) return null; const v = row[i]; if (v == null || v === '') return null; const f = parseFloat(String(v).replace(/[, ]/g, '')); return isNaN(f) ? null : f; };
      const str = (i) => { if (i < 0) return ''; const v = row[i]; return v == null ? '' : String(v).trim(); };
      const months = []; let hasMonth = false;
      for (let mo = 1; mo <= 12; mo++) { const v = monthCols[mo] !== undefined ? num(monthCols[mo]) : null; months.push(v); if (v != null) hasMonth = true; }
      const service = str(colService), dept = str(colDept), customer = str(colCustomer), project = str(colProject);
      if (!hasMonth && !service && !dept && !customer && !project) continue;   // 略過完全空白列
      const total = (colTotal >= 0 && num(colTotal) != null) ? num(colTotal) : months.reduce((s, v) => s + (v || 0), 0);
      out.push({ project, customer, dept, service, months, total, grossMargin: num(colMargin) });
    }
    years[year] = out;
  }
  return { years, warnings };
}

const YOY_NO_DEPT = '（未分類）';
// 計算匯入計畫：逐「年度×部門」列出 將取代/新增、列數、上次匯入時間（給乾跑預覽當卡控）
function yoyImportPlan(parsedYears, existing) {
  const exYears = (existing && existing.years) || {};
  const meta    = (existing && existing.deptMeta) || {};
  const plan = [];
  for (const y of Object.keys(parsedYears).sort()) {
    const byDept = {};
    parsedYears[y].forEach(r => { const d = r.dept || YOY_NO_DEPT; (byDept[d] = byDept[d] || []).push(r); });
    for (const d of Object.keys(byDept).sort()) {
      const newRows = byDept[d];
      const exRows  = (exYears[y] || []).filter(r => (r.dept || YOY_NO_DEPT) === d);
      plan.push({
        year: y, dept: d,
        newRows: newRows.length,
        newTotal: newRows.reduce((s, r) => s + (r.total || 0), 0),
        existingRows: exRows.length,
        action: exRows.length ? 'replace' : 'add',
        lastImportedAt: (meta[y] && meta[y][d] && meta[y][d].importedAt) || null,
      });
    }
  }
  return plan;
}

// 匯入（admin）：?dryRun=1 乾跑預覽；否則寫入。
// 累計快照模式 → 以「年度×部門」為單位整批取代：只動檔案裡出現的部門×年度，其餘（其他部門/其他年度）原封不動。
app.post('/api/yoy/import', requireAuth,
  (req, res, next) => uploadImport.single('file')(req, res, next), xlsxGuard,
  (req, res) => {
    if (!canImportYoy(req)) return res.status(403).json({ error: '無權限（限系統管理員）' });
    if (!req.file) return res.status(400).json({ error: '請上傳 Excel 檔案' });
    let parsed;
    try { parsed = parseYoyWorkbook(req.file.buffer); }
    catch (e) { return res.status(400).json({ error: '檔案解析失敗，請確認格式' }); }
    const yearKeys = Object.keys(parsed.years).sort();
    if (yearKeys.length === 0) return res.status(400).json({ error: '找不到任何「年份」工作表（工作表需以西元年命名，如 2024、2025）' });

    const data = db.load();
    if (!data.yoyRevenue || typeof data.yoyRevenue !== 'object') data.yoyRevenue = { years: {}, deptMeta: {} };
    if (!data.yoyRevenue.years)    data.yoyRevenue.years = {};
    if (!data.yoyRevenue.deptMeta) data.yoyRevenue.deptMeta = {};

    const plan = yoyImportPlan(parsed.years, data.yoyRevenue);
    if (req.query.dryRun === '1') return res.json({ dryRun: true, plan, warnings: parsed.warnings });

    const nowIso = new Date().toISOString();
    for (const y of yearKeys) {
      const newRows = parsed.years[y];
      const deptsInFile = new Set(newRows.map(r => r.dept || YOY_NO_DEPT));
      const existing = Array.isArray(data.yoyRevenue.years[y]) ? data.yoyRevenue.years[y] : [];
      const kept = existing.filter(r => !deptsInFile.has(r.dept || YOY_NO_DEPT));   // 保留「不在本檔部門」的既有列
      data.yoyRevenue.years[y] = [...kept, ...newRows];                            // 取代「本檔部門」的列
      if (!data.yoyRevenue.deptMeta[y]) data.yoyRevenue.deptMeta[y] = {};
      deptsInFile.forEach(d => {
        data.yoyRevenue.deptMeta[y][d] = {
          importedAt: nowIso, importedBy: req.session.user.username,
          rows: newRows.filter(r => (r.dept || YOY_NO_DEPT) === d).length,
        };
      });
    }
    data.yoyRevenue.updatedAt  = nowIso;
    data.yoyRevenue.updatedBy  = req.session.user.username;
    data.yoyRevenue.sourceFile = req.file.originalname || '';
    db.save(data);
    writeLog('IMPORT_YOY', req.session.user.username, yearKeys.join('、'),
      plan.map(p => `${p.year}/${p.dept}:${p.action === 'replace' ? '取代' : '新增'}${p.newRows}列`).join(' '), req);
    res.json({ success: true, plan, warnings: parsed.warnings });
  });

// 檢視報表（admin + executive）：回傳各年原始列，前端自行 pivot/繪圖
app.get('/api/yoy/report', requireAuth, (req, res) => {
  if (!canViewYoy(req)) return res.status(403).json({ error: '無權限' });
  const yoy = (db.load().yoyRevenue) || { years: {} };
  res.json({
    updatedAt:  yoy.updatedAt  || null,
    updatedBy:  yoy.updatedBy  || null,
    sourceFile: yoy.sourceFile || null,
    years:      yoy.years      || {},
    deptMeta:   yoy.deptMeta   || {},
    canImport:  canImportYoy(req),
  });
});

// 清除某年度資料（admin）
app.delete('/api/yoy/:year', requireAuth, (req, res) => {
  if (!canImportYoy(req)) return res.status(403).json({ error: '無權限（限系統管理員）' });
  const data = db.load();
  const y = String(req.params.year);
  if (data.yoyRevenue && data.yoyRevenue.years && data.yoyRevenue.years[y]) {
    delete data.yoyRevenue.years[y];
    data.yoyRevenue.updatedAt = new Date().toISOString();
    db.save(data);
    writeLog('DELETE_YOY', req.session.user.username, y, '清除 YoY 年度資料', req);
  }
  res.json({ success: true });
});

// ════════════════════════════════════════════════════════════
//  YoY 客戶 ↔ 企業主檔「對照層」(data.yoyLinks)
//  原則：原始 yoyRevenue 不動；對照只是一座可拆的橋。
//  客戶只有公司名（無統編）→ 名稱比對只能當「候選建議」，人工確認(confirmed)後才權威。
//  穩定鍵：customerKey = normalizeCompanyName(YoY客戶名)。companyId 會變故另存 taxId 備用。
// ════════════════════════════════════════════════════════════
// 取 YoY 所有 distinct 客戶：Map<customerKey, 原始客戶名>
function yoyDistinctCustomers(data) {
  const m = new Map();
  Object.values(((data.yoyRevenue || {}).years) || {}).forEach(rows =>
    (rows || []).forEach(r => { const raw = (r.customer || '').trim(); if (raw) m.set(normalizeCompanyName(raw), raw); }));
  return m;
}
// 主檔名稱索引（精確 + 去後綴鬆比對）
function _yoyMasterIndex(companies) {
  const exact = new Map(), loose = new Map();
  (companies || []).forEach(mst => {
    const ek = normalizeCompanyName(mst.name || '');
    if (ek && !exact.has(ek)) exact.set(ek, mst);
    const lk = normalizeCompanyLoose(mst.name || '');
    if (lk && lk.length >= 2) { if (!loose.has(lk)) loose.set(lk, []); loose.get(lk).push(mst); }
  });
  return { exact, loose };
}
// 單一客戶名 → 主檔比對（exact 高信心、suffix 疑似、ambiguous 多筆需人工）
function yoyMatchByName(rawCustomer, idx) {
  const ek = normalizeCompanyName(rawCustomer);
  if (!ek) return null;
  if (idx.exact.has(ek)) { const m = idx.exact.get(ek); return { companyId: m.id, matchName: m.name, taxId: m.taxId || '', matchType: 'exact' }; }
  const lk = normalizeCompanyLoose(rawCustomer);
  if (lk && lk.length >= 2 && idx.loose.has(lk)) {
    const arr = idx.loose.get(lk);
    if (arr.length === 1) { const m = arr[0]; return { companyId: m.id, matchName: m.name, taxId: m.taxId || '', matchType: 'suffix' }; }
    return { ambiguous: arr.length, matchType: 'ambiguous' };
  }
  return null;
}
// 解析 confirmed 綁定的「現存主檔」：companyId 仍在→用它；否則用 taxId 救回（合併後同統編主檔）；都不行→null（孤兒）
function _yoyResolveConfirmed(link, companies) {
  const byId = companies.find(c => c.id === link.companyId);
  if (byId) return { companyId: byId.id, matchName: byId.name };
  if (link.taxId) { const byTax = companies.find(c => (c.taxId || '') === link.taxId); if (byTax) return { companyId: byTax.id, matchName: byTax.name }; }
  return null;   // 主檔已被合併/刪除且無法用 taxId 救回
}
// 聚合各年營收（給定要計入的 customerKey 集合）
function _yoyAggYears(data, keySet) {
  const years = {};
  Object.entries(((data.yoyRevenue || {}).years) || {}).forEach(([y, rows]) => {
    const mine = (rows || []).filter(r => keySet.has(normalizeCompanyName((r.customer || '').trim())));
    if (!mine.length) return;
    const rev = mine.reduce((s, r) => s + (r.total || 0), 0);
    let gn = 0, gd = 0; mine.forEach(r => { if (r.grossMargin != null) { gn += (r.total || 0) * r.grossMargin; gd += (r.total || 0); } });
    years[y] = { revenue: rev, gm: gd ? gn / gd : null };
  });
  return years;
}
// 合併「人工綁定 + 自動比對」→ Map<customerKey, {status, companyId, matchName, matchType, rawCustomer}>（給對照面板）
function yoyResolveLinks(data) {
  const links = data.yoyLinks || {};
  const companies = data.companies || [];
  const idx = _yoyMasterIndex(companies);
  const out = new Map();
  yoyDistinctCustomers(data).forEach((raw, key) => {
    const link = links[key];
    if (link && link.status === 'none') { out.set(key, { rawCustomer: raw, status: 'ignored' }); return; }
    if (link && link.status === 'confirmed') {
      const rc = _yoyResolveConfirmed(link, companies);
      if (rc) { out.set(key, { rawCustomer: raw, status: 'confirmed', companyId: rc.companyId, matchName: rc.matchName, taxId: link.taxId || '', matchType: 'manual' }); return; }
      // 孤兒：綁定的主檔已不存在 → 退回名稱自動比對救援，而非帶死 id 消失
    }
    const a = yoyMatchByName(raw, idx);
    if (a && a.companyId) out.set(key, { rawCustomer: raw, status: 'auto', ...a });
    else if (a && a.ambiguous) out.set(key, { rawCustomer: raw, status: 'ambiguous', count: a.ambiguous });
    else out.set(key, { rawCustomer: raw, status: 'unmatched' });
  });
  return out;
}
// 某主檔的歷史 YoY 營收：只計入「人工確認 + 名稱精確自動命中」；suffix 疑似不自動計入（僅回報待確認數），避免短中文同名誤計
function getCompanyYoy(data, company) {
  const links = data.yoyLinks || {};
  const companies = data.companies || [];
  const idx = _yoyMasterIndex(companies);
  const counted = new Set(); const customers = []; let suffixPending = 0;
  yoyDistinctCustomers(data).forEach((raw, key) => {
    const link = links[key];
    if (link && link.status === 'none') return;
    if (link && link.status === 'confirmed') {
      const rc = _yoyResolveConfirmed(link, companies);
      if (rc) { if (rc.companyId === company.id) { counted.add(key); customers.push({ name: raw, status: 'confirmed', matchType: 'manual' }); } return; }
      // 孤兒 → 落到下方名稱自動比對救援
    }
    const a = yoyMatchByName(raw, idx);
    if (!a || a.companyId !== company.id) return;
    if (a.matchType === 'exact') { counted.add(key); customers.push({ name: raw, status: 'auto', matchType: 'exact' }); }
    else if (a.matchType === 'suffix') { suffixPending++; }   // 疑似 → 不自動計入營收，待人工確認
  });
  if (!counted.size && !suffixPending) return null;
  return { years: _yoyAggYears(data, counted), customers, suffixPending };
}

// 單一公司的歷史 YoY 營收（gate：canViewYoy；公司彙整頁的「歷史營收」卡用）
app.get('/api/companies/:id/yoy', requireAuth, (req, res) => {
  if (!canViewYoy(req)) return res.status(403).json({ error: '無權檢視 YoY 營收' });
  const data = db.load();
  const company = (data.companies || []).find(c => c.id === req.params.id);
  if (!company) return res.status(404).json({ error: '找不到此企業主檔' });
  res.json({ yoy: getCompanyYoy(data, company) });
});

// YoY 客戶 ↔ 主檔 對照表（coverage；給對照面板）
app.get('/api/yoy/links', requireAuth, (req, res) => {
  if (!canViewYoy(req)) return res.status(403).json({ error: '無權限' });
  const data = db.load();
  const revByKey = {};
  Object.values(((data.yoyRevenue || {}).years) || {}).forEach(rows => (rows || []).forEach(r => {
    const k = normalizeCompanyName((r.customer || '').trim()); if (k) revByKey[k] = (revByKey[k] || 0) + (r.total || 0);
  }));
  const out = [];
  yoyResolveLinks(data).forEach((v, key) => out.push({ customerKey: key, ...v, revenue: revByKey[key] || 0 }));
  out.sort((a, b) => b.revenue - a.revenue);
  const cnt = s => out.filter(x => x.status === s).length;
  res.json({
    links: out, canEdit: canImportYoy(req),
    stats: { total: out.length, confirmed: cnt('confirmed'), auto: cnt('auto'), suffix: out.filter(x => x.matchType === 'suffix').length, unmatched: cnt('unmatched'), ambiguous: cnt('ambiguous'), ignored: cnt('ignored') },
  });
});

// 設定／確認／忽略 對照（admin）
app.post('/api/yoy/links', requireAuth, (req, res) => {
  if (!canImportYoy(req)) return res.status(403).json({ error: '無權限（限系統管理員）' });
  const { customerKey, companyId, action } = req.body || {};
  if (!customerKey) return res.status(400).json({ error: '缺少 customerKey' });
  const data = db.load();
  if (!data.yoyLinks) data.yoyLinks = {};
  const now = new Date().toISOString(), by = req.session.user.username;
  if (action === 'ignore') { data.yoyLinks[customerKey] = { status: 'none', updatedBy: by, updatedAt: now }; }
  else if (action === 'clear') { delete data.yoyLinks[customerKey]; }
  else {
    const m = (data.companies || []).find(c => c.id === companyId);
    if (!m) return res.status(400).json({ error: '找不到該企業主檔' });
    data.yoyLinks[customerKey] = { status: 'confirmed', companyId: m.id, matchName: m.name, taxId: m.taxId || '', updatedBy: by, updatedAt: now };
  }
  db.save(data);
  writeLog('YOY_LINK', by, customerKey, action || ('綁定→' + (companyId || '')), req);
  res.json({ success: true });
});

// ── 單筆設定企業主檔產業（清單內直接下拉選取，admin + 行銷）──
app.post('/api/companies/:id/set-industry', requireAuth, (req, res) => {
  if (!isAdminOrMarketing(req)) return res.status(403).json({ error: '無權限（限管理員/行銷）' });
  const data = db.load();
  const m = (data.companies || []).find(c => c.id === req.params.id);
  if (!m) return res.status(404).json({ error: '找不到此企業主檔' });
  const industry = String(req.body && req.body.industry || '').trim();
  m.industry = industry;
  m.industrySource = '手動';
  m.updatedAt = new Date().toISOString();
  // 新分類自動加入清單
  if (industry) {
    if (!data.industries) data.industries = [];
    if (!data.industries.includes(industry)) data.industries.push(industry);
  }
  // 覆蓋式同步：主檔產業 → 該公司底下所有名片（含歷史資料，不一一手動調整）
  const synced = overwriteContactsIndustryByCompany(data, m.id, industry);
  db.save(data);
  writeLog('SET_COMPANY_INDUSTRY', req.session.user.username, m.name || m.id,
    `產業=${industry || '(清空)'}` + (synced ? `，覆蓋同步名片 ${synced} 張` : ''), req);
  res.json({ success: true, industry, synced });
});

// 設定企業主檔「區域」（自由文字，限管理員/行銷）
app.post('/api/companies/:id/set-region', requireAuth, (req, res) => {
  if (!isAdminOrMarketing(req)) return res.status(403).json({ error: '無權限（限管理員/行銷）' });
  const data = db.load();
  const m = (data.companies || []).find(c => c.id === req.params.id);
  if (!m) return res.status(404).json({ error: '找不到此企業主檔' });
  m.region = String(req.body && req.body.region || '').trim();
  m.updatedAt = new Date().toISOString();
  db.save(data);
  writeLog('SET_COMPANY_REGION', req.session.user.username, m.name || m.id, `區域=${m.region || '(清空)'}`, req);
  res.json({ success: true, region: m.region });
});

// 設定企業主檔「境外」旗標（限管理員/行銷；已有統編的公司不能標為境外）
app.post('/api/companies/:id/set-foreign', requireAuth, (req, res) => {
  if (!isAdminOrMarketing(req)) return res.status(403).json({ error: '無權限（限管理員/行銷）' });
  const data = db.load();
  const m = (data.companies || []).find(c => c.id === req.params.id);
  if (!m) return res.status(404).json({ error: '找不到此企業主檔' });
  const foreign = !!(req.body && req.body.foreign === true);
  if (foreign && /^\d{8}$/.test(String(m.taxId || ''))) return res.status(400).json({ error: '已有統一編號的公司不能標為境外' });
  if (!!m.foreign === foreign) return res.json({ success: true, foreign });
  m.foreign = foreign;
  m.updatedAt = new Date().toISOString();
  db.save(data);
  writeLog('SET_COMPANY_FOREIGN', req.session.user.username, m.name || m.id, `境外=${foreign ? '是' : '否'}`, req);
  res.json({ success: true, foreign });
});

// 設定企業主檔「客戶代號」（自由文字，限管理員/行銷；對應 ERP 客戶代號，潛客可留空）
app.post('/api/companies/:id/set-customer-code', requireAuth, (req, res) => {
  if (!isAdminOrMarketing(req)) return res.status(403).json({ error: '無權限（限管理員/行銷）' });
  const data = db.load();
  const m = (data.companies || []).find(c => c.id === req.params.id);
  if (!m) return res.status(404).json({ error: '找不到此企業主檔' });
  m.customerCode = String(req.body && req.body.customerCode || '').trim();
  m.updatedAt = new Date().toISOString();
  db.save(data);
  writeLog('SET_COMPANY_CUSTCODE', req.session.user.username, m.name || m.id, `客戶代號=${m.customerCode || '(清空)'}`, req);
  res.json({ success: true, customerCode: m.customerCode });
});

// ════════════════════════════════════════════════════════════
// 🧑‍💼 企業主檔「責任業務」＋「待補名片」待辦（lib/companyCardTasks.js；COMPANY_CARD_TASKS=off 整個關閉）
//   - 責任業務是「儲存欄位」（company.responsibleSales／responsibleAssignedAt）；列表上的「服務業務」仍是名片擁有者推導，兩者互不影響
//   - 待辦由名片資料即時推導（不另存任務）：責任業務名下對該公司的真實名片為零 → 有待辦；補一張真實名片就自動消失
//   - 只儲存「手動解除」紀錄（data.companyCardDismissals）；行銷重新指定 → 指定時間更新 → 舊解除自動失效
// ════════════════════════════════════════════════════════════
function cardTasksOff(res) { return res.status(404).json({ error: '待補名片待辦功能未啟用', code: 'CARD_TASKS_OFF' }); }
function respAuthIndex() {
  const auth = loadAuth();
  const usersByName = {};
  (auth.users || []).forEach(u => { usersByName[u.username] = u; });
  return { auth, usersByName };
}
// 列表／明細要帶責任業務欄位時用的共用脈絡（功能關閉回 null）：看得到的帳號集合＋名片索引＋解除紀錄
function respCtx(req, data, usersByName) {
  if (!cardTasks.enabled()) return null;
  return {
    visible: new Set(getViewableOwners(req, 'contacts')),
    usersByName,
    cardIdx: cardTasks.buildRealCardIndex(data.contacts || []),
    dismissals: data.companyCardDismissals || [],
  };
}
// 功能關閉時，把主檔上殘留的責任業務原始欄位也從輸出拿掉（確保關閉＝與沒有此功能時的輸出一致）
function respStrip(c, RC) {
  if (RC) return c;
  if (!c || (!('responsibleSales' in c) && !('responsibleAssignedAt' in c))) return c;
  const { responsibleSales, responsibleAssignedAt, ...rest } = c;   // eslint-disable-line no-unused-vars
  return rest;
}
// 單一公司的責任業務欄位：只輸出「呼叫者可視範圍內」的帳號（跨 BU 不外洩）
//   responsibleStatus：pending＝待補名片、dismissed＝業務已手動解除（回報給行銷）、ok＝已有名片、inactive＝帳號已停用／不能擁有名片
function respFields(m, RC) {
  const rs = Array.isArray(m.responsibleSales) ? m.responsibleSales : [];
  const vis = rs.filter(u => RC.visible.has(u));
  const at = {}, status = {};
  vis.forEach(un => {
    const a = cardTasks.assignedAtOf(m, un);
    at[un] = a;
    if (!cardTasks.eligibleOwner(RC.usersByName[un])) status[un] = 'inactive';
    else if (cardTasks.hasRealCard(RC.cardIdx, m, un)) status[un] = 'ok';
    else status[un] = cardTasks.activeDismissal(RC.dismissals, m.id, un, a) ? 'dismissed' : 'pending';
  });
  return {
    responsibleSales: vis,
    responsibleAssignedAt: at,
    responsibleStatus: status,
    responsibleSalesDisplay: vis.map(un => ({ username: un, label: userLabel(RC.usersByName[un], un), bu: normalizeBu(RC.usersByName[un] && RC.usersByName[un].bu) })),
  };
}
const respLabel = (usersByName, un) => `${userLabel(usersByName[un], un)}(${un})`;

// 被指定當下的彙總通知：每位業務「一則」（一次匯入／批次指定多家公司也只發一則）。
//   addedByUser：{ username: [companyId…] }；只通知「名下對該公司沒有真實名片」的（有名片就沒有待辦，不必吵）。回傳通知人數。
function respNotifyAssigned(addedByUser) {
  if (!cardTasks.enabled()) return 0;
  let n = 0;
  try {
    const data = db.load();
    const { usersByName } = respAuthIndex();
    const idx = cardTasks.buildRealCardIndex(data.contacts || []);
    const byId = {};
    (data.companies || []).forEach(m => { byId[m.id] = m; });
    Object.keys(addedByUser || {}).forEach(un => {
      if (!cardTasks.eligibleOwner(usersByName[un])) return;
      const names = [];
      new Set(addedByUser[un]).forEach(cid => {
        const m = byId[cid];
        if (m && Array.isArray(m.responsibleSales) && m.responsibleSales.includes(un) && !cardTasks.hasRealCard(idx, m, un)) names.push(m.name || '(未命名公司)');
      });
      if (!names.length) return;
      const shown = names.slice(0, 5).map(x => `「${x}」`).join('');
      const title = `🗂️ 請補名片：${names.length} 家公司指定你為責任業務`;
      const body = `你被指定為${shown}${names.length > 5 ? `等 ${names.length} 家` : ''}公司的責任業務，但你名下還沒有這些公司的名片。請到首頁「待辦事項」補上名片；補上後待辦會自動消失。`;
      try { pushNotification(un, 'company_card_task', title, body, null); n++; } catch { /* 通知失敗不影響指定 */ }
    });
  } catch (e) { console.error('[respNotifyAssigned]', e && e.message); }
  return n;
}

// 呼叫者能不能動這家公司的責任業務：行銷／管理員全部；主管與董總只限「自己看得到名片」的公司（與 GET /api/companies/:id 同一道閘門）
function respCanTouchCompany(req, data, company) {
  const role = req.session.user.role;
  if (role === 'admin' || role === 'marketing') return true;
  const owners = new Set(getViewableOwners(req, 'contacts'));
  let contacts = (data.contacts || []).filter(c => !c.deleted && c.companyId === company.id && owners.has(c.owner));
  contacts = filterByBu(req, contacts);
  return contacts.length > 0;
}

// 把「呼叫者送來的名單」套到一家公司上。mode: 'replace'（預設，只取代呼叫者可視範圍內的帳號）｜'add'（只增不減）
// 回傳 { error, status } 或 { diff }
function respApplyForActor(req, usersByName, company, submitted, mode, nowIso) {
  const sub = cardTasks.normList(submitted);
  const cur = Array.isArray(company.responsibleSales) ? company.responsibleSales : [];
  const v = cardTasks.validateNewOwners(sub.filter(u => !cur.includes(u)), usersByName);
  if (!v.ok) return { status: 400, error: v.error };
  const viewable = new Set(getViewableOwners(req, 'contacts'));
  const outside = sub.find(u => !viewable.has(u));
  if (outside) return { status: 403, error: `帳號「${outside}」超出您的可視範圍，不能指定` };
  let finalList;
  if (mode === 'add') finalList = cur.concat(sub.filter(u => !cur.includes(u)));
  else {
    const keepOutside = cur.filter(u => !viewable.has(u));   // 看不到的人不能被我移除
    finalList = keepOutside.concat(sub.filter(u => !keepOutside.includes(u)));
  }
  if (finalList.length > cardTasks.MAX_RESPONSIBLE) return { status: 400, error: `責任業務最多 ${cardTasks.MAX_RESPONSIBLE} 位` };
  const diff = cardTasks.applyResponsibleSales(company, finalList, nowIso, []);
  if (diff.changed) company.updatedAt = nowIso;
  return { diff };
}
function respLogChange(req, usersByName, company, diff, extra) {
  const f = (arr) => (arr.length ? arr.map(u => respLabel(usersByName, u)).join('、') : '(空)');
  writeLog('SET_COMPANY_RESPONSIBLE', req.session.user.username, company.name || company.id,
    `責任業務：${f(diff.before)} → ${f(diff.after)}` + (diff.added.length ? `｜新增 ${diff.added.length} 位` : '') + (diff.removed.length ? `｜移除 ${diff.removed.length} 位` : '') + (extra ? `｜${extra}` : ''), req);
}

// 可被選為責任業務的帳號（呼叫者可視範圍內、可擁有名片、啟用中）——企業主檔編輯／批次指定的選單來源
app.get('/api/company-responsible/candidates', requireAuth, (req, res) => {
  if (!cardTasks.enabled()) return res.json({ enabled: false, users: [] });
  if (!cardTasks.WRITE_ROLES.includes(req.session.user.role)) return res.status(403).json({ error: '無權限（限行銷／管理員／主管）' });
  const { auth } = respAuthIndex();
  const viewable = new Set(getViewableOwners(req, 'contacts'));
  const users = (auth.users || []).filter(u => viewable.has(u.username) && cardTasks.eligibleOwner(u))
    .map(u => ({ username: u.username, label: userLabel(u, u.username), role: u.role, bu: normalizeBu(u.bu) }))
    .sort((a, b) => a.label.localeCompare(b.label, 'zh-TW'));
  res.json({ enabled: true, users });
});

// 設定單一公司的責任業務（行銷／管理員／主管；主管只能動自己看得到的公司與帳號）
app.post('/api/companies/:id/set-responsible-sales', requireAuth, (req, res) => {
  if (!cardTasks.enabled()) return cardTasksOff(res);
  if (!cardTasks.WRITE_ROLES.includes(req.session.user.role)) return res.status(403).json({ error: '無權限（限行銷／管理員／主管）' });
  if (!req.body || !Array.isArray(req.body.responsibleSales)) return res.status(400).json({ error: '請提供 responsibleSales 陣列' });
  const data = db.load();
  const m = (data.companies || []).find(c => c.id === req.params.id);
  if (!m) return res.status(404).json({ error: '找不到此企業主檔' });
  if (!respCanTouchCompany(req, data, m)) return res.status(403).json({ error: '無權限（此公司不在您的可視範圍）' });
  const { usersByName } = respAuthIndex();
  const nowIso = new Date().toISOString();
  const r = respApplyForActor(req, usersByName, m, req.body.responsibleSales, 'replace', nowIso);
  if (r.error) return res.status(r.status).json({ error: r.error });
  if (r.diff.changed) {
    db.save(data);
    respLogChange(req, usersByName, m, r.diff);
  }
  const notified = r.diff.added.length ? respNotifyAssigned(Object.fromEntries(r.diff.added.map(u => [u, [m.id]]))) : 0;
  res.json({ success: true, changed: r.diff.changed, added: r.diff.added, removed: r.diff.removed, notifiedUsers: notified,
    ...respFields(m, respCtx(req, data, usersByName)) });
});

// 批次指定（選多家公司 → 指定責任業務）：mode=add（預設，只加）｜replace
app.post('/api/companies/responsible-sales-batch', requireAuth, (req, res) => {
  if (!cardTasks.enabled()) return cardTasksOff(res);
  if (!cardTasks.WRITE_ROLES.includes(req.session.user.role)) return res.status(403).json({ error: '無權限（限行銷／管理員／主管）' });
  const b = req.body || {};
  if (!Array.isArray(b.companyIds) || !b.companyIds.length) return res.status(400).json({ error: '請選擇要指定的公司' });
  if (b.companyIds.length > 500) return res.status(400).json({ error: '一次最多 500 家公司' });
  if (!Array.isArray(b.usernames) || !b.usernames.length) return res.status(400).json({ error: '請選擇責任業務' });
  const mode = b.mode === 'replace' ? 'replace' : 'add';
  const data = db.load();
  const { usersByName } = respAuthIndex();
  const nowIso = new Date().toISOString();
  const byId = {};
  (data.companies || []).forEach(m => { byId[m.id] = m; });
  const addedByUser = {};
  const denied = [];
  let updated = 0, unchanged = 0;
  const logs = [];
  const seen = new Set();
  for (const id of b.companyIds) {
    if (typeof id !== 'string' || seen.has(id)) continue;
    seen.add(id);
    const m = byId[id];
    if (!m) { denied.push({ id, error: '找不到此企業主檔' }); continue; }
    if (!respCanTouchCompany(req, data, m)) { denied.push({ id, name: m.name || '', error: '此公司不在您的可視範圍' }); continue; }
    const r = respApplyForActor(req, usersByName, m, b.usernames, mode, nowIso);
    if (r.error) {
      // 帳號本身不合法／超出可視範圍（所有公司都一樣）→ 整批直接拒絕，不做半套
      return res.status(r.status).json({ error: r.error });
    }
    if (r.diff.changed) {
      updated++;
      logs.push([m, r.diff]);
      r.diff.added.forEach(u => { (addedByUser[u] = addedByUser[u] || []).push(m.id); });
    } else unchanged++;
  }
  if (updated) {
    db.save(data);
    logs.slice(0, 200).forEach(([m, diff]) => respLogChange(req, usersByName, m, diff, `批次指定（${mode === 'add' ? '加入' : '取代'}）`));
  }
  const notified = respNotifyAssigned(addedByUser);
  res.json({ success: true, updated, unchanged, denied, notifiedUsers: notified });
});

// ── 待辦：登入者自己的「請補名片」──
app.get('/api/my-tasks/company-cards', requireAuth, (req, res) => {
  if (!cardTasks.enabled()) return res.json({ enabled: false, items: [], total: 0, dismissed: 0, overdueDays: cardTasks.OVERDUE_DAYS });
  const me = req.session.user.username;
  const data = db.load();
  const { usersByName } = respAuthIndex();
  const mine = cardTasks.deriveTasks(data, usersByName, new Date()).filter(t => t.username === me);
  const items = mine.filter(t => !t.dismissal)
    .sort((a, b) => (b.days - a.days) || a.name.localeCompare(b.name, 'zh-TW'))
    .map(t => ({ companyId: t.companyId, name: t.name, taxId: t.taxId, industry: t.industry, address: t.address, website: t.website,
      assignedAt: t.assignedAt, days: t.days, overdue: t.days > cardTasks.OVERDUE_DAYS }));
  res.json({ enabled: true, items, total: items.length, dismissed: mine.length - items.length, overdueDays: cardTasks.OVERDUE_DAYS,
    reasons: Object.entries(cardTasks.DISMISS_REASONS).map(([key, label]) => ({ key, label })) });
});

// 手動解除（只能解除自己的；原因必選，「其他」必填說明）→ 回報給行銷與主管
app.post('/api/my-tasks/company-cards/dismiss', requireAuth, (req, res) => {
  if (!cardTasks.enabled()) return cardTasksOff(res);
  const me = req.session.user.username;
  const b = req.body || {};
  if (typeof b.companyId !== 'string' || !b.companyId) return res.status(400).json({ error: '缺少 companyId' });
  const data = db.load();
  const { usersByName } = respAuthIndex();
  const r = cardTasks.dismissTask(data, usersByName, { companyId: b.companyId, username: me, reason: b.reason, note: b.note }, new Date());
  if (!r.ok) return res.status(r.status).json({ error: r.error });
  db.save(data);
  writeLog('DISMISS_COMPANY_CARD_TASK', me, r.task.name || b.companyId,
    `手動解除待補名片待辦｜原因：${r.dismissal.reasonLabel}${r.dismissal.note ? '｜說明：' + r.dismissal.note : ''}｜責任業務 ${respLabel(usersByName, me)}｜已回報行銷與主管`, req);
  res.json({ success: true });
});

// ── 行銷：業務回報待修清單 ──
function respFeedbackView(items, usersByName, data) {
  const byId = {};
  ((data && data.companies) || []).forEach(m => { byId[m.id] = m; });
  return items.map(f => ({ ...f, responsibleSales: ((byId[f.companyId] || {}).responsibleSales || []).slice(), userLabel: userLabel(usersByName[f.username], f.username), bu: normalizeBu(usersByName[f.username] && usersByName[f.username].bu) }));
}
app.get('/api/marketing/responsibility-feedback', requireAuth, (req, res) => {
  if (!cardTasks.enabled()) return res.json({ enabled: false, items: [], count: 0 });
  if (!['marketing', 'admin'].includes(req.session.user.role)) return res.status(403).json({ error: '無權限（限行銷／管理員）' });
  const data = db.load();
  const { usersByName } = respAuthIndex();
  const items = respFeedbackView(cardTasks.feedbackItems(data, usersByName, new Date(), 'open'), usersByName, data);
  res.json({ enabled: true, items, count: items.length });
});
// action: 'handled'（標示已處理，解除維持有效）｜'reassign'（重新指定責任業務＝重置該業務的解除，並更新指定時間）
app.post('/api/marketing/responsibility-feedback/:id/resolve', requireAuth, (req, res) => {
  if (!cardTasks.enabled()) return cardTasksOff(res);
  const actor = req.session.user.username;
  if (!['marketing', 'admin'].includes(req.session.user.role)) return res.status(403).json({ error: '無權限（限行銷／管理員）' });
  const b = req.body || {};
  const action = b.action === 'reassign' ? 'reassign' : (b.action === 'handled' ? 'handled' : '');
  if (!action) return res.status(400).json({ error: 'action 必須是 handled 或 reassign' });
  const data = db.load();
  const { usersByName } = respAuthIndex();
  const d = (data.companyCardDismissals || []).find(x => x && x.id === req.params.id);
  if (!d) return res.status(404).json({ error: '找不到這筆回報' });
  if (d.status !== 'open') return res.status(409).json({ error: '這筆回報已經處理過了' });
  const nowIso = new Date().toISOString();
  let notified = 0;
  if (action === 'reassign') {
    const m = (data.companies || []).find(c => c.id === d.companyId);
    if (!m) return res.status(404).json({ error: '找不到此企業主檔' });
    const list = cardTasks.normList(b.responsibleSales);
    if (!list.length) return res.status(400).json({ error: '重新指定時請至少選一位責任業務' });
    if (list.length > cardTasks.MAX_RESPONSIBLE) return res.status(400).json({ error: `責任業務最多 ${cardTasks.MAX_RESPONSIBLE} 位` });
    const v = cardTasks.validateNewOwners(list, usersByName);   // 重新指定＝全部重驗（含原本就在名單上的人）
    if (!v.ok) return res.status(400).json({ error: v.error });
    const diff = cardTasks.applyResponsibleSales(m, list, nowIso, list);   // 全部重蓋指定時間 → 舊的解除自動失效
    m.updatedAt = nowIso;
    cardTasks.resolveFeedback(data, d.id, actor, 'reassign', b.note, nowIso);
    db.save(data);
    respLogChange(req, usersByName, m, diff, `處理業務回報（${respLabel(usersByName, d.username)}：${d.reasonLabel}）→ 重新指定`);
    notified = respNotifyAssigned(Object.fromEntries(list.map(u => [u, [m.id]])));
  } else {
    cardTasks.resolveFeedback(data, d.id, actor, 'handled', b.note, nowIso);
    db.save(data);
  }
  writeLog('RESOLVE_COMPANY_CARD_FEEDBACK', actor, d.companyName || d.companyId,
    `業務回報已處理（${action === 'reassign' ? '重新指定責任業務' : '標示已處理'}）｜回報人 ${respLabel(usersByName, d.username)}｜原因：${d.reasonLabel}${d.note ? '｜說明：' + d.note : ''}`, req);
  res.json({ success: true, action, notifiedUsers: notified });
});

// ── 主管首頁：責任業務被指定超過 14 天仍未處理 ＋ 業務已回報待行銷處理（依可視範圍）──
app.get('/api/manager/company-card-overdue', requireAuth, (req, res) => {
  if (!cardTasks.enabled()) return res.json({ enabled: false, overdue: [], dismissed: [], overdueDays: cardTasks.OVERDUE_DAYS });
  if (!['admin', 'executive', 'manager1', 'manager2'].includes(req.session.user.role)) return res.status(403).json({ error: '無權限（限主管）' });
  const data = db.load();
  const { usersByName } = respAuthIndex();
  const visible = new Set(getViewableOwners(req, 'contacts'));
  const now = new Date();
  const lab = (un) => ({ userLabel: userLabel(usersByName[un], un), bu: normalizeBu(usersByName[un] && usersByName[un].bu) });
  const overdue = cardTasks.deriveTasks(data, usersByName, now)
    .filter(t => visible.has(t.username) && !t.dismissal && t.days > cardTasks.OVERDUE_DAYS)
    .sort((a, b) => b.days - a.days)
    .map(t => ({ companyId: t.companyId, name: t.name, taxId: t.taxId, username: t.username, assignedAt: t.assignedAt, days: t.days, ...lab(t.username) }));
  const dismissed = respFeedbackView(cardTasks.feedbackItems(data, usersByName, now, 'open').filter(f => visible.has(f.username)), usersByName, data)
    .map(({ responsibleSales, ...rest }) => rest);   // 主管看不到完整責任業務名單（可能含可視範圍外的人）
  res.json({ enabled: true, overdue, dismissed, overdueDays: cardTasks.OVERDUE_DAYS });
});

// ── 刪除企業主檔（admin + 行銷）──
// 主檔是衍生參照層：底下尚有「真實名片」時一律擋下（會在「建立/更新」時依名片重建，硬刪無意義且危險）。
// 只剩「待補名片」(客戶池 placeholder) 或完全無名片時才可刪，並連帶軟刪除那些待補名片。
app.delete('/api/companies/:id', requireAuth, (req, res) => {
  if (!isAdminOrMarketing(req)) return res.status(403).json({ error: '無權限（限管理員/行銷）' });
  const data = db.load();
  const id = req.params.id;
  const idx = (data.companies || []).findIndex(c => c.id === id);
  if (idx === -1) return res.status(404).json({ error: '找不到此企業主檔' });
  const master = data.companies[idx];
  const linked = (data.contacts || []).filter(c => c.companyId === id && !c.deleted);
  const real = linked.filter(c => !c.isPlaceholder);
  if (real.length) {
    return res.status(409).json({
      error: `此公司底下尚有 ${real.length} 張名片，無法刪除主檔。請先移轉或刪除這些名片（主檔會在「建立/更新企業主檔」時依名片自動重建）。`,
      realContacts: real.length,
    });
  }
  // 連帶軟刪除待補名片（客戶池 placeholder）
  let placeholderRemoved = 0;
  linked.filter(c => c.isPlaceholder).forEach(c => {
    c.deleted = true;
    c.deletedAt = new Date().toISOString();
    c.deletedBy = req.session.user.username;
    c.deletedReason = '企業主檔刪除（連帶待補名片）';
    try { writeContactAudit('DELETE', req, c, []); } catch {}
    placeholderRemoved++;
  });
  // 硬刪除主檔（衍生層，可由「建立/更新」依名片重建）
  data.companies.splice(idx, 1);
  db.save(data);
  writeLog('DELETE_COMPANY', req.session.user.username, master.name || master.taxId || id,
    `刪除企業主檔${placeholderRemoved ? `（連帶待補名片 ${placeholderRemoved} 張）` : ''}`, req);
  res.json({ success: true, name: master.name || '', placeholderRemoved });
});

// 單一公司彙整明細（明細內容亦過濾到可見範圍，避免跨 BU 外洩）
app.get('/api/companies/:id', requireAuth, (req, res) => {
  const data = db.load();
  const company = (data.companies || []).find(c => c.id === req.params.id);
  if (!company) return res.status(404).json({ error: '找不到此企業主檔' });

  const owners = new Set(getViewableOwners(req, 'contacts'));
  const auth = loadAuth();
  const userMap = {};
  const usersByName = {};
  (auth.users || []).forEach(u => { userMap[u.username] = userLabel(u); usersByName[u.username] = u; });
  const od = o => userMap[o.owner] || o.owner || '';
  const RC = respCtx(req, data, usersByName);

  // 可見名片（依擁有者 + BU）
  let contacts = (data.contacts || []).filter(c => !c.deleted && c.companyId === company.id && owners.has(c.owner));
  contacts = filterByBu(req, contacts);
  // 權限閘門：至少要有一張可見名片才看得到此公司。
  // 行銷／管理員是企業主檔的維護者，列表本來就看得到「尚無名片」或「只有客戶池待補名片」的主檔，
  // 明細也要打得開（與 GET /api/companies、respCanTouchCompany 同一規則）；內容仍只含可見範圍內的資料。
  if (contacts.length === 0 && !isAdminOrMarketing(req)) return res.status(403).json({ error: '無權檢視此企業主檔' });

  const contactIds = new Set(contacts.map(c => c.id));
  const names = new Set();
  if ((company.name || '').trim()) names.add((company.name || '').trim());
  contacts.forEach(c => { const n = (c.company || '').trim(); if (n) names.add(n); });

  const matchByCo = co => names.has((co || '').trim());
  let opps = (data.opportunities || []).filter(o => owners.has(o.owner) &&
    ((o.contactId && contactIds.has(o.contactId)) || matchByCo(o.company)));
  opps = filterByBu(req, opps);
  let contracts = (data.contracts || []).filter(x => !x.deleted && owners.has(x.owner) && matchByCo(x.company));
  contracts = filterByBu(req, contracts);
  let receivables = (data.receivables || []).filter(r => owners.has(r.owner) && matchByCo(r.company));
  receivables = filterByBu(req, receivables);

  res.json({
    company: {
      id: company.id, name: company.name, taxId: company.taxId || '', capital: company.capital,
      industry: company.industry || '', address: company.address || '', website: company.website || '',
      representative: company.representative || '', gcisEnriched: !!company.gcisEnriched,
      bu: companyBuUnion([...new Set(contacts.filter(c => !c.isPlaceholder).map(c => c.owner))], company.buImport, usersByName),
      region: company.region || '',
      ...(company.foreign ? { foreign: true } : {}),
      customerCode: company.customerCode || '',
      ...(RC ? respFields(company, RC) : {}),
    },
    contacts: contacts.map(c => ({
      id: c.id, name: c.name, title: c.title, phone: c.phone, mobile: c.mobile, email: c.email,
      ownerDisplay: od(c), isPrimary: !!c.isPrimary,
      employmentStatus: c.employmentStatus || (c.isResigned ? 'resigned' : 'active'),
    })),
    opps: opps.map(o => ({
      id: o.id, product: o.product || o.category || '', amount: parseFloat(o.amount) || 0,
      stage: o.stage, expectedDate: o.expectedDate || '', achievedDate: o.achievedDate || '', ownerDisplay: od(o),
    })),
    contracts: contracts.map(x => ({
      id: x.id, product: x.product || '', amount: parseFloat(x.amount) || 0,
      startDate: x.startDate || '', endDate: x.endDate || '', ownerDisplay: od(x),
    })),
    receivables: receivables.map(r => ({
      id: r.id, invoiceNo: r.invoiceNo || '', amount: parseFloat(r.amount) || 0,
      dueDate: r.dueDate || '', status: r.status || '', ownerDisplay: od(r),
    })),
  });
});

// ════════════════════════════════════════════════════════════
// 📋 客戶池（Pool）：歷史客戶 / 尚未指派業務的客戶暫存區
// ════════════════════════════════════════════════════════════

// 列出池中所有客戶（admin / manager1 / manager2 可看）
app.get('/api/admin/pool/contacts', requireAuth, (req, res) => {
  const { role } = req.session.user;
  if (!['admin','manager1','manager2','executive'].includes(role)) {
    return res.status(403).json({ error: '無客戶池查看權限' });
  }
  const data = db.load();
  const auth = loadAuth();
  const list = (data.contacts || []).filter(c => c.owner === POOL_USERNAME && !c.deleted);

  // 每筆 contact 附加：商機數、拜訪數、合約數、應收筆數
  const result = list.map(c => {
    const oppCount  = (data.opportunities || []).filter(o => o.owner === POOL_USERNAME && (o.contactId === c.id || (c.company && o.company === c.company))).length;
    const visitCount = (data.visits || []).filter(v => v.owner === POOL_USERNAME && v.contactId === c.id).length;
    const contractCount = (data.contracts || []).filter(x => x.owner === POOL_USERNAME && c.company && x.company === c.company).length;
    return {
      id: c.id,
      name: c.name || '',
      company: c.company || '',
      title: c.title || '',
      phone: c.phone || '',
      email: c.email || '',
      industry: c.industry || '',
      productLine: c.productLine || '',
      customerType: c.customerType || '',
      createdAt: c.createdAt || '',
      importedAt: c.importedAt || c.createdAt || '',
      bu: Array.isArray(c.bu) ? c.bu : (c.bu ? [c.bu] : []),
      isPlaceholder: !!c.isPlaceholder,
      note: c.note || '',
      oppCount, visitCount, contractCount
    };
  });
  // 列出可分配的目標業務（依操作者角色決定範圍）
  const transferViewable = new Set(getViewableOwners(req, 'contacts'));
  const assignableTargets = (auth.users || [])
    .filter(u => transferViewable.has(u.username) && u.role !== 'pool' && u.active !== false)
    .filter(u => ['user','manager2','manager1'].includes(u.role))
    .map(u => ({ username: u.username, displayName: userLabel(u), role: u.role, bu: u.bu || [] }));
  res.json({ contacts: result, assignableTargets });
});

// Manager 軟刪除池中客戶：把該 placeholder 名片 + 相關池內 opps/visits/contracts 一併標記 deleted
// （可從「已刪除名單」還原；對應的商機去 /api/lost-opportunities 看）
app.post('/api/admin/pool/contacts/:id/delete', requireAuth, (req, res) => {
  const { username, role } = req.session.user;
  if (!['admin','manager1','manager2','executive'].includes(role)) {
    return res.status(403).json({ error: '無客戶池操作權限' });
  }
  const data = db.load();
  const contact = (data.contacts || []).find(c => c.id === req.params.id && c.owner === POOL_USERNAME && !c.deleted);
  if (!contact) return res.status(404).json({ error: '找不到該客戶池名片' });

  // 名片本身軟刪除
  contact.deleted      = true;
  contact.deletedAt    = new Date().toISOString();
  contact.deletedBy    = username;
  contact.deletedByName= req.session.user.displayName || username;

  const company = (contact.company || '').trim();

  // 判斷該公司還有沒有「其他未刪除的 placeholder」— 用來決定 company-fallback cascade 是否安全
  const companyHasOtherPlaceholder = company && (data.contacts || []).some(c =>
    c.id !== contact.id &&
    c.owner === POOL_USERNAME &&
    !c.deleted &&
    (c.company || '').trim() === company
  );

  // Cascade opps：
  //   - 精確比對：contactId === 該名片 → 一定拉走
  //   - 孤兒 opp（owner=_pool 但 contactId 空）→ 用 company match 拉走，
  //     除非公司還有其他未刪 placeholder（那讓那張 placeholder 接手）
  let oppMoved = 0;
  if (!data.lostOpportunities) data.lostOpportunities = [];
  const keepOpps = [];
  (data.opportunities || []).forEach(o => {
    if (o.owner !== POOL_USERNAME) { keepOpps.push(o); return; }
    const byContactId = o.contactId && o.contactId === contact.id;
    const orphanByCompany = !o.contactId && company && (o.company || '').trim() === company && !companyHasOtherPlaceholder;
    if (byContactId || orphanByCompany) {
      data.lostOpportunities.push({
        ...o,
        deleteReason: '客戶池名片刪除（cascade）',
        deletedAt:    new Date().toISOString(),
        deletedBy:    username,
        deletedByName:req.session.user.displayName || username,
      });
      oppMoved++;
    } else {
      keepOpps.push(o);
    }
  });
  data.opportunities = keepOpps;

  // Cascade visits：同樣 contactId 精確比對 + 孤兒 fallback
  let visitDel = 0, contractDel = 0;
  (data.visits || []).forEach(v => {
    if (v.owner !== POOL_USERNAME || v.deleted) return;
    const byContactId = v.contactId && v.contactId === contact.id;
    const orphanByCompany = !v.contactId && company && (v.company || '').trim() === company && !companyHasOtherPlaceholder;
    if (byContactId || orphanByCompany) {
      v.deleted = true; v.deletedAt = new Date().toISOString(); v.deletedBy = username;
      visitDel++;
    }
  });
  // Cascade contracts：contracts 沒 contactId 欄，只能用 company。
  // 若公司還有其他 placeholder 就不拉（保險）
  (data.contracts || []).forEach(x => {
    if (x.owner !== POOL_USERNAME || x.deleted) return;
    if (company && (x.company || '').trim() === company && !companyHasOtherPlaceholder) {
      x.deleted = true; x.deletedAt = new Date().toISOString(); x.deletedBy = username;
      contractDel++;
    }
  });

  db.save(data);
  try { writeContactAudit('DELETE', req, contact, []); } catch {}
  writeLog('POOL_DELETE_CONTACT', username, contact.name || contact.company || contact.id,
    `刪除池中名片（連帶商機 ${oppMoved}、拜訪 ${visitDel}、合約 ${contractDel}）`, req);
  res.json({ success: true, oppMoved, visitDel, contractDel });
});

// Manager 分配：把多筆池中客戶（含相關 opps/visits/contracts/receivables）轉給指定業務
app.post('/api/admin/pool/assign', requireAuth, (req, res) => {
  const { username, role } = req.session.user;
  if (!['admin','manager1','manager2','executive'].includes(role)) {
    return res.status(403).json({ error: '無客戶池分配權限' });
  }
  const { contactIds, targetOwner } = req.body || {};
  if (!Array.isArray(contactIds) || !contactIds.length) {
    return res.status(400).json({ error: '請提供要分配的客戶 ID 陣列' });
  }
  if (!targetOwner || targetOwner === POOL_USERNAME) {
    return res.status(400).json({ error: '請指定有效的目標業務' });
  }
  const auth = loadAuth();
  const toUser = auth.users.find(u => u.username === targetOwner);
  if (!toUser) return res.status(400).json({ error: '目標業務不存在' });
  if (toUser.role === 'pool') return res.status(400).json({ error: '不能分配給客戶池本身' });

  // 確認 targetOwner 在操作者的 BU 可視範圍內
  const viewable = new Set(getViewableOwners(req, 'contacts'));
  if (!viewable.has(targetOwner)) {
    return res.status(403).json({ error: '目標業務超出您的可視範圍' });
  }

  const data = db.load();
  const idSet = new Set(contactIds);

  // 只處理池中的客戶（不含已被分配出去的）
  const toTransfer = (data.contacts || []).filter(c => c.owner === POOL_USERNAME && idSet.has(c.id) && !c.deleted);
  if (!toTransfer.length) {
    return res.status(400).json({ error: '所選客戶都不在池中' });
  }

  const transferredIds       = new Set(toTransfer.map(c => c.id));
  const transferredCompanies = new Set(toTransfer.map(c => c.company).filter(Boolean));

  let contactCount = 0, visitCount = 0, oppCount = 0, recvCount = 0, contractCount = 0;

  (data.contacts || []).forEach(c => {
    if (transferredIds.has(c.id)) { c.owner = targetOwner; contactCount++; }
  });
  // 拜訪：池中 owner 且關聯到該 contact 的
  (data.visits || []).forEach(v => {
    if (v.owner === POOL_USERNAME && (transferredIds.has(v.contactId) ||
        (v.company && transferredCompanies.has(v.company)))) {
      v.owner = targetOwner; visitCount++;
    }
  });
  // 商機：池中 owner 且 contactId 或 company 比對到的
  const _maPoolOpps = MA.enabled() ? new Set() : null;   // MA_TRACKING：連動帶走納管項與任務卡（審查修正 M1）
  (data.opportunities || []).forEach(o => {
    if (o.owner === POOL_USERNAME && (transferredIds.has(o.contactId) ||
        (o.company && transferredCompanies.has(o.company)))) {
      o.owner = targetOwner; oppCount++; if (_maPoolOpps) _maPoolOpps.add(o.id);
    }
  });
  const _maPoolTr = _maPoolOpps && _maPoolOpps.size ? MA.transferOpps(data, _maPoolOpps, POOL_USERNAME, targetOwner, { by: username, nowIso: new Date().toISOString() }) : null;
  // 合約
  (data.contracts || []).forEach(x => {
    if (x.owner === POOL_USERNAME && x.company && transferredCompanies.has(x.company)) {
      x.owner = targetOwner; contractCount++;
    }
  });
  // 應收
  (data.receivables || []).forEach(r => {
    if (r.owner === POOL_USERNAME && r.company && transferredCompanies.has(r.company)) {
      r.owner = targetOwner; recvCount++;
    }
  });

  db.save(data);
  writeLog('POOL_ASSIGN', username, `${POOL_USERNAME}→${targetOwner}`,
    `分配 ${contactCount} 位客戶（拜訪 ${visitCount}、商機 ${oppCount}、合約 ${contractCount}、帳款 ${recvCount} 筆）`, req);
  if (_maPoolTr) MAR.afterTransfer(req, _maPoolTr, POOL_USERNAME, targetOwner, username);
  res.json(_maPoolTr && (_maPoolTr.items.length || _maPoolTr.tasks.length)
    ? { success: true, contactCount, visitCount, oppCount, contractCount, recvCount, maItemCount: _maPoolTr.items.length, maTaskCount: _maPoolTr.tasks.length }
    : { success: true, contactCount, visitCount, oppCount, contractCount, recvCount });
});

// ── 客戶名單匯入：下載範本 ────────────────────────────────────
app.get('/api/admin/import-template', requireAdmin, (req, res) => {
  const headers = ['姓名','英文名稱','公司','職稱','電話','分機','手機','Email','地址','郵寄地址','網站','統一編號','產業屬性','備註'];
  const sample  = ['王大明','David Wang','東捷資訊','業務經理','02-12345678','123','0912-345678','david@itts.com.tw','台北市信義區','台北市信義區','https://www.itts.com.tw','12345678','資訊服務','重要客戶'];
  const ws = XLSX.utils.aoa_to_sheet([headers, sample]);
  ws['!cols'] = [10,12,18,12,14,6,14,24,24,24,28,10,12,16].map(w => ({ wch: w }));
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, '客戶名單');
  const buf = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
  res.setHeader('Content-Disposition', 'attachment; filename*=UTF-8\'\'%E5%AE%A2%E6%88%B6%E5%90%8D%E5%96%AE%E5%8C%AF%E5%85%A5%E7%AF%84%E6%9C%AC.xlsx');
  res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  res.send(buf);
});

// ── 商機匯入：下載範本 ────────────────────────────────────────
// 標頭與 /api/admin/opportunities/export 完全一致，老闆下載後可立刻填入並匯入
app.get('/api/admin/opportunity-import-template', requireAdmin, (req, res) => {
  const headers = [
    '客戶名稱', '聯絡人', '銷售案名', 'BU(category)', '預定簽約日',
    '業務帳號(owner)', '業務姓名', '把握度階段(A/B/C/Won)',
    '合約金額(K)', '預估毛利率(%)', '備註(description)',
    '建立日期', '成交日期', '歷史紀錄(Y/N)',
    '商機ID', 'SAP Deal ID(選填，9碼數字)'
  ];
  // 示範列 1：歷史補登 + 暫放客戶池等 Manager 分配
  const sample1 = [
    '東捷資訊', '王大明', 'ERP 顧問導入 PE', 'ERP', '2024-08-15',
    '_pool', '', 'Won', 1500, 30, '已驗收結案（歷史補登）',
    '2024-01-10', '2024-08-15', 'Y', '', ''
  ];
  // 示範列 2：目前進行中的正常商機
  const sample2 = [
    '台積電股份有限公司', '李小美', 'CRM 二期擴充', 'CRM', '2026-09-30',
    'Stevenlee', '', 'B', 800, 25, '報價中',
    '', '', '', '', '306538617'
  ];
  const ws = XLSX.utils.aoa_to_sheet([headers, sample1, sample2]);
  ws['!cols'] = [
    { wch: 28 }, { wch: 14 }, { wch: 30 }, { wch: 10 }, { wch: 14 },
    { wch: 14 }, { wch: 12 }, { wch: 18 },
    { wch: 14 }, { wch: 14 }, { wch: 30 },
    { wch: 12 }, { wch: 12 }, { wch: 14 },
    { wch: 36 }, { wch: 26 }
  ];
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, '商機匯入範本');
  const buf = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
  const fname = encodeURIComponent('商機匯入範本.xlsx');
  res.setHeader('Content-Disposition', `attachment; filename*=UTF-8''${fname}`);
  res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  res.send(buf);
});

// ── 客戶名單匯入：上傳並匯入 ──────────────────────────────────
const uploadImport = multer({
  storage: multer.memoryStorage(),
  limits: { fileSize: 10 * 1024 * 1024 },
  fileFilter: (req, file, cb) => {
    const ok = /xlsx|xls|csv/.test(path.extname(file.originalname).toLowerCase())
             || /spreadsheet|csv/.test(file.mimetype);
    ok ? cb(null, true) : cb(new Error('只支援 .xlsx / .xls / .csv 格式'));
  }
});

app.post('/api/admin/import-contacts', requireAdmin, uploadImport.single('file'), xlsxGuard, (req, res) => {
  if (!req.file) return res.status(400).json({ error: '未收到檔案' });
  const { targetOwner, skipDuplicates } = req.body;
  if (!targetOwner) return res.status(400).json({ error: '請指定匯入對象' });

  const auth = loadAuth();
  if (!auth.users.find(u => u.username === targetOwner))
    return res.status(400).json({ error: '指定的使用者不存在' });

  // 解析 Excel
  let rows;
  try {
    const wb = XLSX.read(req.file.buffer, { type: 'buffer' });
    const ws = wb.Sheets[wb.SheetNames[0]];
    rows = XLSX.utils.sheet_to_json(ws, { defval: '' });
  } catch (e) {
    return res.status(400).json({ error: '檔案解析失敗，請確認格式正確' });
  }

  if (!rows.length) return res.status(400).json({ error: '檔案內無資料列' });

  const COL_MAP = {
    '姓名': 'name', '英文名稱': 'nameEn', '公司': 'company', '職稱': 'title',
    '電話': 'phone', '分機': 'ext', '手機': 'mobile', 'Email': 'email',
    '地址': 'address', '郵寄地址': 'mailingAddress', '網站': 'website', '統一編號': 'taxId',
    '產業屬性': 'industry', '備註': 'note'
  };

  const data = db.load();
  if (!data.contacts) data.contacts = [];
  const _companiesBefore = (data.companies || []).length;

  let imported = 0, skipped = 0, errors = 0;
  const errorDetails = [];

  rows.forEach((row, i) => {
    try {
      const contact = { id: uuidv4(), owner: targetOwner, createdAt: new Date().toISOString(), ...creatorFields(req),
        name:'', nameEn:'', company:'', title:'', phone:'', ext:'', mobile:'', email:'',
        address:'', website:'', taxId:'', industry:'', note:'',
        opportunityStage:'', isPrimary: false, systemVendor:'', systemProduct:'', cardImage:'' };

      Object.entries(COL_MAP).forEach(([col, field]) => {
        if (row[col] !== undefined && row[col] !== '') contact[field] = String(row[col]).trim();
      });

      if (contact.mailingAddress !== undefined) { contact.mailingAddress = [...contact.mailingAddress].slice(0, MAILING_MAX_LEN).join(''); }
      if (!contact.name && !contact.company) { skipped++; return; }

      // 驗證網址
      if (contact.website && !/^https?:\/\//i.test(contact.website)) contact.website = '';

      // 重複檢查（統編感知：有統編用 業務+姓名+統編，否則 業務+姓名+公司名）
      if (skipDuplicates === 'true') {
        const dup = findDuplicateContact(data, targetOwner, contact.name, contact.company, contact.taxId);
        if (dup) { skipped++; return; }
      }

      // 企業主檔：自動掛勾（統編沒見過則自動建立主檔）
      const _m = ensureCompanyMaster(data, contact);
      if (_m) contact.companyId = _m.id;
      data.contacts.push(contact);
      imported++;
    } catch (e) {
      errors++;
      errorDetails.push(`第 ${i + 2} 列：${e.message}`);
    }
  });

  const companiesCreated = (data.companies || []).length - _companiesBefore;
  db.save(data);
  writeLog('IMPORT_CONTACTS', req.session.user.username, targetOwner,
    `批次匯入客戶名單：${imported} 筆成功，${skipped} 筆略過，${errors} 筆錯誤、新建主檔 ${companiesCreated} 家`, req);

  res.json({ success: true, imported, skipped, errors, errorDetails, companiesCreated });
});

// ── 名片辨識 JSON 批次匯入 ────────────────────────────────────
app.post('/api/admin/import-contacts-json', requireAdmin, (req, res) => {
  const { targetOwner, contacts: rows, skipDuplicates } = req.body;
  if (!targetOwner) return res.status(400).json({ error: '請指定匯入對象' });
  if (!Array.isArray(rows) || !rows.length) return res.status(400).json({ error: '無資料' });

  const auth = loadAuth();
  if (!auth.users.find(u => u.username === targetOwner))
    return res.status(400).json({ error: '指定的使用者不存在' });

  const data = db.load();
  if (!data.contacts) data.contacts = [];
  const _companiesBefore = (data.companies || []).length;

  let imported = 0, skipped = 0;
  rows.forEach(row => {
    if (!row.name && !row.company) { skipped++; return; }
    if (skipDuplicates) {
      const dup = findDuplicateContact(data, targetOwner, row.name || '', row.company || '', row.taxId || '');
      if (dup) { skipped++; return; }
    }
    const contact = {
      id: uuidv4(), owner: targetOwner, createdAt: new Date().toISOString(), ...creatorFields(req),
      name: row.name||'', nameEn: row.nameEn||'', company: row.company||'',
      title: row.title||'', phone: row.phone||'', ext: row.ext||'',
      mobile: row.mobile||'', email: row.email||'', address: row.address||'',
      website: row.website||'', taxId: row.taxId||'', industry: row.industry||'',
      note: row.note||'', isPrimary: false, systemVendor:'', systemProduct:'',
      cardImage:'', customerType:'', productLine:'', isResigned: false
    };
    // 企業主檔：自動掛勾（統編沒見過則自動建立主檔）
    const _m = ensureCompanyMaster(data, contact);
    if (_m) contact.companyId = _m.id;
    data.contacts.push(contact);
    imported++;
  });

  const companiesCreated = (data.companies || []).length - _companiesBefore;
  db.save(data);
  writeLog('IMPORT_JSON', req.session.user.username, targetOwner,
    `名片辨識匯入：${imported} 筆成功，${skipped} 筆略過、新建主檔 ${companiesCreated} 家`, req);
  res.json({ success: true, imported, skipped, companiesCreated });
});

// ── 資料遷移：為舊資料加上 owner ────────────────────────────
// 一次性遷移：將資料庫中所有 stage==='成交' 改為 'Won'
function migrateStage成交ToWon() {
  const data = db.load();
  let changed = 0;
  ['opportunities', 'lostOpportunities'].forEach(key => {
    if (!Array.isArray(data[key])) return;
    data[key].forEach(o => {
      if (o.stage === '成交') { o.stage = 'Won'; changed++; }
      // 也修正 stageHistory 中的 from/to 欄位
      if (Array.isArray(o.stageHistory)) {
        o.stageHistory.forEach(h => {
          if (h.from === '成交') { h.from = 'Won'; changed++; }
          if (h.to   === '成交') { h.to   = 'Won'; changed++; }
        });
      }
    });
  });
  if (changed > 0) {
    db.save(data);
    console.log(`[migrate] 成交→Won: 更新了 ${changed} 筆資料`);
  }
}

function migrateOwner() {
  const data = db.load();
  let changed = false;
  const DEFAULT_OWNER = 'Stevenlee';
  ['contacts','visits','opportunities','contracts','targets'].forEach(key => {
    if (Array.isArray(data[key])) {
      data[key].forEach(item => {
        if (!item.owner) { item.owner = DEFAULT_OWNER; changed = true; }
      });
    }
  });
  if (changed) {
    db.save(data);
    console.log(`✅ 資料遷移完成：舊資料已歸屬至 ${DEFAULT_OWNER}`);
  }
}

// ── 職能分類 Auto-Mapping（伺服器端）────────────────────
const JOB_FUNCTION_CATEGORIES_SVR = [
  { key: 'management', keywords: ['董事長','副董事長','總經理','副總','協理','總監','CEO','COO','CFO','CTO','CMO','VP','Vice President','President','Director','執行長','執行副總'] },
  { key: 'operations', keywords: ['廠長','生管','物管','資材','MC','課長','組長','班長','Supervisor','作業員','技術員','OP','Technician','生產','製造','倉管','物料','採購主管','廠務','現場'] },
  { key: 'engineering', keywords: ['研發工程師','R&D','研發','製程工程師','製程','PE','設備工程師','設備','EE','工業工程師','工業工程','IE','產品經理','PM','Product Manager','軟體工程師','系統工程師','MIS','IT工程','架構師','開發工程師','韌體','硬體','機械工程師'] },
  { key: 'quality', keywords: ['品保','品管','IQC','IPQC','OQC','測試工程師','QA','QC','TE','品質','品控','稽核','驗證','認證','可靠度'] },
  { key: 'admin', keywords: ['業務','Sales','採購','Buyer','財務','會計','人力資源','HR','環安衛','ESH','行政','秘書','助理','公關','行銷','Marketing','法務','企劃','客服','業務專員','業務經理','業務副理'] }
];

function autoMapJobFunctionSvr(title) {
  if (!title) return '';
  const t = title.toLowerCase();
  for (const cat of JOB_FUNCTION_CATEGORIES_SVR) {
    if (cat.keywords.some(kw => t.includes(kw.toLowerCase()))) return cat.key;
  }
  return '';
}

// ── 管理員：取得聯絡人稽核日誌 ──────────────────────────────
// 不帶 paged／limit／offset＝舊行為相容（純陣列、最多 500 筆）；帶了＝{ total, limit, offset, rows }
app.get('/api/admin/contact-audit', requireAdmin, async (req, res) => {
  try {
    const q = req.query;
    const filters = { kind: 'contact', operator: q.userId, action: q.action, from: q.dateFrom, to: q.dateTo, q: q.q };
    const paged = q.paged === '1' || q.limit != null || q.offset != null;
    if (!paged) {
      const r = await db.auditStore.list(filters, { limit: 500, offset: 0 });
      return res.json(r.rows.map(AuditStore.toApiContact));
    }
    const r = await db.auditStore.list(filters, { limit: q.limit || 200, offset: q.offset || 0 });
    res.json({ total: r.total, limit: r.limit, offset: r.offset, rows: r.rows.map(AuditStore.toApiContact) });
  } catch (e) {
    console.error('[/api/admin/contact-audit]', e);
    res.status(500).json({ error: '讀取名片稽核失敗' });
  }
});

// ── 管理員：取得已軟刪除的聯絡人 ───────────────────────────
app.get('/api/admin/deleted-contacts', requireAdmin, (req, res) => {
  const data = db.load();
  const deleted = (data.contacts || [])
    .filter(c => c.deleted)
    .sort((a, b) => (b.deletedAt || '').localeCompare(a.deletedAt || ''));
  res.json(deleted);
});

// ── 管理員：還原已刪除的聯絡人 ─────────────────────────────
app.post('/api/admin/contacts/:id/restore', requireAdmin, (req, res) => {
  const data = db.load();
  const idx = data.contacts.findIndex(c => c.id === req.params.id && c.deleted);
  if (idx === -1) return res.status(404).json({ error: '找不到此已刪除聯絡人' });
  const contact = data.contacts[idx];
  delete contact.deleted;
  delete contact.deletedAt;
  delete contact.deletedBy;
  delete contact.deletedByName;
  db.save(data);
  writeContactAudit('RESTORE', req, contact, []);
  res.json({ success: true });
});

// ── 管理員：永久刪除聯絡人（含圖片）───────────────────────
app.delete('/api/admin/contacts/:id/permanent', requireAdmin, (req, res) => {
  const data = db.load();
  const contact = data.contacts.find(c => c.id === req.params.id && c.deleted);
  if (!contact) return res.status(404).json({ error: '找不到此已刪除聯絡人' });
  // 這時才真正刪除圖片
  if (contact.cardImage) {
    const basename = path.basename(contact.cardImage);
    if (/^[0-9a-f-]{36}\.(jpg|jpeg|png|gif|webp)$/i.test(basename)) {
      const imgPath = path.join(__dirname, 'uploads', basename);
      if (fs.existsSync(imgPath)) try { fs.unlinkSync(imgPath); } catch {}
    }
  }
  writeContactAudit('PERMANENT_DELETE', req, contact, []);
  data.contacts = data.contacts.filter(c => c.id !== req.params.id);
  db.save(data);
  res.json({ success: true });
});

// ── 管理員：批次自動 Mapping 職能分類 ──────────────────────
app.post('/api/admin/migrate-job-function', requireAdmin, (req, res) => {
  const data = db.load();
  let mapped = 0, skipped = 0;
  (data.contacts || []).forEach(c => {
    if (c.jobFunction) { skipped++; return; } // 已有值不覆蓋
    const key = autoMapJobFunctionSvr(c.title || '');
    if (key) { c.jobFunction = key; mapped++; }
  });
  db.save(data);
  writeLog('MIGRATE_JOB_FUNCTION', 'admin', 'all', `職能分類批次 Mapping：${mapped} 筆已更新，${skipped} 筆已略過`, req);
  res.json({ success: true, mapped, skipped });
});

// ── 版本資訊 ────────────────────────────────────────────
const os = require('os');
const SERVER_START_TIME = new Date();

app.get('/api/admin/version', requireAdmin, (req, res) => {
  // 讀取 package.json
  let pkg = {};
  try { pkg = JSON.parse(fs.readFileSync(path.join(__dirname, 'package.json'), 'utf8')); } catch {}

  // 取各套件實際安裝版本
  const getVer = (name) => {
    try {
      const p = JSON.parse(fs.readFileSync(path.join(__dirname, 'node_modules', name, 'package.json'), 'utf8'));
      return p.version;
    } catch { return '—'; }
  };

  const uptimeSec = Math.floor((Date.now() - SERVER_START_TIME.getTime()) / 1000);
  const d = Math.floor(uptimeSec / 86400);
  const h = Math.floor((uptimeSec % 86400) / 3600);
  const m = Math.floor((uptimeSec % 3600) / 60);
  const s = uptimeSec % 60;
  const uptimeStr = `${d > 0 ? d + ' 天 ' : ''}${h > 0 ? h + ' 時 ' : ''}${m} 分 ${s} 秒`;

  const rt = deriveRuntimeInfo(process.env);
  res.json({
    // 報價文件發出機制的目前開關（只回布林）：未核准可否發出草稿、草稿浮水印是否啟用
    quoteIssuance: { draftIssueAllowed: require('./lib/quoteIssuance').allowUnapprovedIssue(), draftWatermark: require('./lib/quoteIssuance').draftWatermarkEnabled() },
    auditStore: db.auditStore.mode(),   // 'legacy'（預設，舊路徑）｜'table'（AUDIT_EVENTS_TABLE=1 且自我檢查通過）
    featureGuard: featureGuard.snapshot(),   // 後端功能權限驗證：{ mode, wouldDeny, denied, unclassified }
    loginGuard: { lockout: loginGuard.lockoutEnabled, maxFails: loginGuard.config.maxFails, lockMinutes: loginGuard.config.lockMs / 60000, idleMinutes: loginGuard.config.idleMinutes },   // 兩個開關的現況（預設皆關）
    auditWrites: db.auditStore.stats(),   // 稽核寫入統計：failed>0 代表有稽核事件未能寫入資料庫（見 AUDIT_WRITE_FAILED 日誌）
    approvalConfigDualReview: require('./lib/configReview').isEnabled(process.env),   // 簽核設定變更「兩人覆核」開關（環境變數 APPROVAL_CONFIG_DUAL_REVIEW=1；只讀，畫面不可切換）
    app: {
      name:        pkg.name        || 'business-card-crm',
      version:     pkg.version     || '1.0.0',
      description: pkg.description || '名片管理 CRM 系統',
      startTime:   SERVER_START_TIME.toISOString(),
      uptime:      uptimeStr,
    },
    runtime: {
      node:      process.version,
      platform:  os.platform() === 'win32' ? 'Windows' : os.platform() === 'darwin' ? 'macOS' : 'Linux',
      arch:      os.arch(),
      hostname:  os.hostname(),
      cpus:      os.cpus().length,
      cpuModel:  os.cpus()[0]?.model || '—',
      totalMem:  os.totalmem(),
      freeMem:   os.freemem(),
      osUptime:  Math.floor(os.uptime()),
    },
    backend: [
      { name: 'Express',            ver: getVer('express'),            desc: 'Web 框架',              icon: '🚀' },
      { name: 'express-session',    ver: getVer('express-session'),    desc: 'Session 管理',          icon: '🔐' },
      { name: 'bcryptjs',           ver: getVer('bcryptjs'),           desc: '密碼雜湊加密',          icon: '🔒' },
      { name: 'helmet',             ver: getVer('helmet'),             desc: 'HTTP 安全標頭',         icon: '🛡️' },
      { name: 'express-rate-limit', ver: getVer('express-rate-limit'), desc: '登入速率限制',          icon: '⏱️' },
      { name: 'multer',             ver: getVer('multer'),             desc: '檔案上傳處理',          icon: '📤' },
      { name: 'xlsx',               ver: getVer('xlsx'),               desc: 'Excel 匯出',            icon: '📊' },
      { name: 'uuid',               ver: getVer('uuid'),               desc: '唯一識別碼產生',        icon: '🔑' },
      { name: 'dotenv',             ver: getVer('dotenv'),             desc: '環境變數管理',          icon: '⚙️' },
      { name: 'cors',               ver: getVer('cors'),               desc: 'CORS 跨域控制',         icon: '🌐' },
    ],
    frontend: [
      { name: 'Vanilla JS (ES2022)',  ver: '—',        desc: '前端互動邏輯',     icon: '🟨' },
      { name: 'Chart.js',             ver: '4.4.0',    desc: '圖表視覺化',       icon: '📈' },
      { name: 'HTML5 / CSS3',         ver: '—',        desc: '頁面結構與樣式',   icon: '🎨' },
    ],
    database: rt.database,   // 由真實 DB_BACKEND 推導（postgres／json），不含連線字串
    deploy:   Object.assign({}, rt.deploy, { git: deriveGitInfo(process.env) }),   // { kind, vercelEnv, label, git:{sha7,sha,ref,message,repoUrl}|null }（git 僅取 Vercel 白名單變數）
    backends: { db: rt.dbBackend, storage: rt.storageBackend, session: rt.sessionBackend },
    generatedAt: new Date().toISOString(),
  });
});

// ── CSP 違規摘要（唯讀）：近 7 天違規筆數、前 5 名指令／來源／頁面；資料來自稽核 CSP_VIOLATION ──────────
// 只讀稽核，不寫入。最多取最新 1000 筆做排名（truncated=true 代表超過，排名為近似值）。
app.get('/api/admin/csp-summary', requireAdmin, async (req, res) => {
  try {
    const days = 7;
    const from = cspReport.taipeiDate(Date.now() - (days - 1) * 86400000);
    const rows = [];
    let total = 0;
    for (const action of [cspReport.ACTION, cspReport.THROTTLE_ACTION]) {
      const r = await db.auditStore.list({ kind: 'log', action, from }, { limit: 1000, offset: 0, cap: 1000 });
      rows.push(...r.rows);
      if (action === cspReport.ACTION) total = r.total;
    }
    const sum = cspReport.summarize(rows);
    res.json({
      days, since: from,
      enabled: cspReportOn, styleReport: cspReport.styleReportEnabled(process.env),
      truncated: total > 1000,
      ...sum,
      memory: cspRep.stats(),   // 本實例自啟動以來的處理計數（Vercel 多實例各自計數，只作輔助）
    });
  } catch (e) {
    console.error('[/api/admin/csp-summary]', e);
    res.status(500).json({ error: '讀取 CSP 違規摘要失敗' });
  }
});

// ── 容量空間監控 ──────────────────────────────────────────
app.get('/api/admin/storage', requireAdmin, (req, res) => {
  try {
    const data = db.load();
    const auth = loadAuth();
    const dbPath = path.join(__dirname, 'data.json');
    const uploadsPath = path.join(__dirname, 'uploads');

    // data.json 大小
    const dbStat = fs.existsSync(dbPath) ? fs.statSync(dbPath) : null;
    const dbSize = dbStat ? dbStat.size : 0;

    // uploads 資料夾
    let uploadsSize = 0, uploadsCount = 0;
    const uploadsFiles = [];
    if (fs.existsSync(uploadsPath)) {
      const walkDir = (dir) => {
        const files = fs.readdirSync(dir);
        files.forEach(f => {
          const fp = path.join(dir, f);
          const st = fs.statSync(fp);
          if (st.isDirectory()) { walkDir(fp); }
          else {
            uploadsSize += st.size;
            uploadsCount++;
            uploadsFiles.push({ name: f, size: st.size, mtime: st.mtime });
          }
        });
      };
      walkDir(uploadsPath);
    }
    // 最近 10 個檔案（依修改時間排序）
    uploadsFiles.sort((a, b) => new Date(b.mtime) - new Date(a.mtime));

    // 各集合筆數
    const collections = [
      { key: 'contacts',           label: '聯絡人名片',   icon: '👤' },
      { key: 'opportunities',      label: '商機記錄',     icon: '💡' },
      { key: 'lostOpportunities',  label: '流失商機',     icon: '💔' },
      { key: 'visits',             label: '業務日報',     icon: '📋' },
      { key: 'contracts',          label: '合約管理',     icon: '📄' },
      { key: 'receivables',        label: '應收帳款',     icon: '💰' },
      { key: 'targets',            label: '業績目標',     icon: '🎯' },
    ].map(c => ({
      ...c,
      count: Array.isArray(data[c.key]) ? data[c.key].length : 0,
    }));

    const totalRecords = collections.reduce((s, c) => s + c.count, 0);

    res.json({
      dbSize,
      uploadsSize,
      uploadsCount,
      recentFiles: uploadsFiles.slice(0, 10),
      collections,
      totalRecords,
      users: (auth.users || []).length,
      generatedAt: new Date().toISOString()
    });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

// ── 雲端基礎設施監控 ──────────────────────────────────────
app.get('/api/admin/infra-stats', requireAdmin, async (req, res) => {
  const result = {
    db:      null,
    storage: null,
    runtime: null,
    vercel:  null,
    auditStore: db.auditStore.mode(),   // 'legacy'｜'table'
    auditWrites: db.auditStore.stats(),   // failed>0 ＝ 有稽核事件寫入失敗（console 有 AUDIT_WRITE_FAILED、備援檔有內容）
  };

  // ── 1. Supabase PostgreSQL 統計（需要 postgres 後端）──
  if (process.env.DB_BACKEND === 'postgres' && process.env.DATABASE_URL) {
    try {
      const { Pool } = require('pg');
      const pool = new Pool({
        connectionString: process.env.DATABASE_URL,
        ssl: { rejectUnauthorized: false },
        max: 1, connectionTimeoutMillis: 5000,
      });
      const [sizeRow, connRow, tablesRow, storageRow] = await Promise.all([
        pool.query(`SELECT pg_database_size(current_database()) AS db_bytes,
                          pg_size_pretty(pg_database_size(current_database())) AS db_pretty`),
        pool.query(`SELECT count(*) FILTER (WHERE state = 'active') AS active,
                          count(*) AS total
                   FROM pg_stat_activity`),
        pool.query(`SELECT relname AS name,
                          n_live_tup AS rows,
                          pg_size_pretty(pg_total_relation_size(relid)) AS size,
                          pg_total_relation_size(relid) AS size_bytes
                   FROM pg_stat_user_tables
                   ORDER BY pg_total_relation_size(relid) DESC
                   LIMIT 10`),
        pool.query(`SELECT COUNT(*) AS files,
                          COALESCE(SUM((metadata->>'size')::bigint), 0) AS total_bytes
                   FROM storage.objects
                   WHERE bucket_id = $1`, [process.env.SUPABASE_BUCKET || 'uploads']),
      ]);
      await pool.end();

      result.db = {
        sizeBytes:   parseInt(sizeRow.rows[0].db_bytes),
        sizePretty:  sizeRow.rows[0].db_pretty,
        connections: { active: parseInt(connRow.rows[0].active), total: parseInt(connRow.rows[0].total) },
        tables:      tablesRow.rows.map(r => ({ name: r.name, rows: parseInt(r.rows), size: r.size, sizeBytes: parseInt(r.size_bytes) })),
      };
      result.storage = {
        files:      parseInt(storageRow.rows[0].files),
        totalBytes: parseInt(storageRow.rows[0].total_bytes),
        bucket:     process.env.SUPABASE_BUCKET || 'uploads',
      };
    } catch (e) {
      result.db = { error: e.message };
    }
  }

  // ── 2. 執行時資訊（本地 + Vercel 都能取得）──
  const mem = process.memoryUsage();
  result.runtime = {
    uptimeSeconds: Math.floor(process.uptime()),
    nodeVersion:   process.version,
    env:           process.env.NODE_ENV || 'development',
    heapUsed:      mem.heapUsed,
    heapTotal:     mem.heapTotal,
    rss:           mem.rss,
    backend:       process.env.DB_BACKEND || 'json',
    storageBackend: process.env.STORAGE_BACKEND || 'local',
  };

  // ── 3. Vercel 環境（只在 Vercel 上有值）──
  result.vercel = {
    url:        process.env.VERCEL_URL || null,
    productionUrl: process.env.VERCEL_PROJECT_PRODUCTION_URL || null,
    region:     process.env.VERCEL_REGION || (process.env.VERCEL_URL ? 'hnd1' : null),
    isVercel:   !!process.env.VERCEL_URL,
  };

  result.generatedAt = new Date().toISOString();
  res.json(result);
});

// ── API 使用量監控 ────────────────────────────────────────
app.get('/api/admin/api-stats', requireAdmin, (req, res) => {
  try {
    const summary = apiMonitor.getSummary();
    summary.generatedAt = new Date().toISOString();
    res.json(summary);
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

// ── 報價單功能 ─────────────────────────────────────────────
const QUOTE_TEMPLATE = path.join(__dirname, 'templates', 'quotation_template.xlsx');
const { buildQuoteWorkbook, taipeiToday } = require('./lib/quoteExcel');   // 給客戶的報價單：直接填範本，保留框線／logo／列印設定

function genQuoteNo(data) {
  // 單號＝QU-<台灣年月>-<流水號>，例：QU-202610-001＝2026 年 10 月第 1 張；由系統給號，前端不可指定。
  // 流水號用「永不倒退的計數器」(data.quoteSeq)，不是「現有張數+1」：後者在刪掉中間一張草稿後會撞號，
  // 也會重用已刪除單據的號碼。計數器與現有最大號取較大者再 +1，所以舊資料也能銜接。
  const yyyymm = taipeiToday().slice(0, 7).replace('-', '');   // 台灣年月（不可用伺服器本地時間：Vercel 為 UTC）
  const prefix = `QU-${yyyymm}-`;
  let maxSerial = 0;
  (data.quotations || []).forEach(q => {
    if (q.quoteNo && q.quoteNo.startsWith(prefix)) {
      const n = parseInt(q.quoteNo.slice(prefix.length), 10);
      if (n > maxSerial) maxSerial = n;
    }
  });
  if (!data.quoteSeq) data.quoteSeq = {};
  const seq = Math.max(data.quoteSeq[yyyymm] || 0, maxSerial) + 1;
  data.quoteSeq[yyyymm] = seq;
  return prefix + String(seq).padStart(3, '0');
}

// 毛利分析（內部用，含成本與毛利）：獨立模組，自己組 xlsx 才能控制格線顏色／填色／數字格式（SheetJS 社群版會忽略所有樣式）
const { buildQuotePnlExcel } = require('./lib/quotePnlExcel');

// ── 業務聯絡資訊（印在報價單右上「廠商資料」框；由業務自行維護，之後自動套用）────────────
const CONTACT_PHONE_RE = /^[0-9+\-()#.,\s]*$/;
function readContactInfo(u) {
  const c = (u && u.contactInfo) || {};
  return { name: c.name || '', phone: c.phone || '', ext: c.ext || '', mobile: c.mobile || '' };
}
/** 報價單上的我方業務資訊。姓名未維護時退回帳號顯示名稱，避免「聯絡人」整格空白；isSet＝電話或手機至少維護了一個 */
function resolveIssuer(ownerUsername) {
  const u = loadAuth().users.find(x => x.username === ownerUsername);
  const info = readContactInfo(u);
  return {
    name: info.name || (u && (u.displayName || u.username)) || ownerUsername || '',
    phone: info.phone, ext: info.ext, mobile: info.mobile,
    isSet: !!(info.phone || info.mobile),
  };
}
app.get('/api/me/contact', requireAuth, (req, res) => {
  const u = loadAuth().users.find(x => x.username === req.session.user.username);
  res.json({ ...readContactInfo(u), displayName: (u && u.displayName) || req.session.user.username });
});
app.put('/api/me/contact', requireAuth, (req, res) => {
  const b = req.body || {};
  const info = { name: sanitizeStr(b.name, 50), phone: sanitizeStr(b.phone, 40), ext: sanitizeStr(b.ext, 10), mobile: sanitizeStr(b.mobile, 30) };
  for (const [k, label] of [['phone', '電話'], ['ext', '分機'], ['mobile', '手機']]) {
    if (!CONTACT_PHONE_RE.test(info[k])) return res.status(400).json({ error: label + '格式不正確（僅限數字與 + - ( ) # . , 與空白）' });
  }
  const auth = loadAuth();
  const idx = auth.users.findIndex(x => x.username === req.session.user.username);
  if (idx === -1) return res.status(404).json({ error: '找不到使用者' });
  auth.users[idx].contactInfo = info;
  saveAuth(auth);
  writeLog('UPDATE_CONTACT_INFO', req.session.user.username, req.session.user.username, '更新報價單聯絡資訊', req);
  res.json({ success: true, ...info });
});

// ── 報價單：CRUD、成本填寫、簽核、簽核設定、報價章、匯出 ─────────────────────
// 實作在 lib/quoteRoutes.js（權限／狀態機／通知／稽核），規則在 lib/quoteApproval.js（核決表、毛利精算、內容雜湊）。
let _quoteConfigReview = null;
require('./lib/quoteRoutes')(app, {
  db, loadAuth, saveAuth, requireAuth, requireAdmin, writeLog, pushNotification, getViewableOwners,
  sanitizeStr, genQuoteNo, taipeiToday, resolveIssuer, buildQuoteWorkbook, buildQuotePnlExcel,
  QUOTE_TEMPLATE, uuidv4, normalizeBu, getUserFeatures,
  flushAuditBeforeEnd,   // GET 路徑的稽核事件（流程引擎預覽的影子／熔斷）在回應送出前確保寫入
  mail: quoteMail,   // 簽核信件（E1–E6）；MAIL_MODE=off 時 notifyMail 立刻返回
  exposeConfigReview: (cr) => { _quoteConfigReview = cr; },   // 提醒規則（MA_TRACKING）登錄自己的兩人覆核種類
  maRenewOfCheck: (req, data, id, company) => MRR.checkRenewOf(req, data, id, company),   // 報價單 renewOf 驗證（MA_TRACKING=1 才會被呼叫）
});

// ── 成交納管／任務卡／到期管理（MA_TRACKING=1 才啟用；關閉時端點等同未登記）──────────
// 實作在 lib/maRoutes.js，純邏輯在 lib/maTracking.js。商機成交／回退／刪除／還原的掛鉤在上面的商機端點內。
MAR.register(app, { db, loadAuth, requireAuth, writeLog, pushNotification, getViewableOwners, filterByBu, filterByViewGroup, userLabel });
// 到期提醒規則（後台設定／試算器）、單項時間軸、不續約／撤銷、續約候選；掃描與動態鈴鐺見 MRR.sweepReminders／MRR.poll
MRR.register(app, { db, loadAuth, requireAuth, requireAdmin, writeLog, pushNotification, webPush: sendWebPush, configReview: _quoteConfigReview });

// ── 全域錯誤處理（必須在所有路由之後）─────────────────────
// eslint-disable-next-line no-unused-vars
app.use((err, req, res, next) => {
  // 記錄到 console，不輸出 stack 給用戶端
  console.error('[ERROR]', new Date().toISOString(), req.method, req.path,
    err.status || err.statusCode || 500, err.message);
  const statusCode = err.status || err.statusCode || 500;
  // 生產環境不暴露錯誤細節
  const message = process.env.NODE_ENV === 'production' ? '伺服器內部錯誤' : err.message;
  if (!res.headersSent) res.status(statusCode).json({ error: message });
});

// ── 管理儀表板 API ────────────────────────────────────────

function getOwnerOptions(req) {
  const auth = loadAuth();
  const allOwners = getViewableOwners(req, 'opportunities');
  return allOwners.length > 1
    ? allOwners.map(u => {
        const usr = auth.users.find(x => x.username === u);
        return { username: u, displayName: userLabel(usr, u) };
      })
    : [];
}

// ── 主管首頁 Dashboard ─────────────────────────────────
// 達成儀表盤 / 本月可成交 / 商機 Aging / 客戶 TOP 10
app.get('/api/manager-home', requireAuth, (req, res) => {
  try {
    const role = req.session.user.role;
    if (!['manager1','manager2','admin','executive','secretary'].includes(role)) {
      return res.status(403).json({ error: '權限不足' });
    }
    const yearNum = parseInt(req.query.year) || new Date().getFullYear();
    const ownerFilter = req.query.owner || '';

    const data = db.load();
    const allOwners = getViewableOwners(req, 'opportunities');
    const owners = (ownerFilter && allOwners.includes(ownerFilter)) ? [ownerFilter] : allOwners;

    // manager1 的目標應由部屬加總，永遠排除任何 manager1 自身的個人目標記錄；
    // 唯讀掛名主管(pureSupervisor，如 Kane)的鏡射記錄也一律排除（比照 buildRow）
    const authForRoles = loadAuth();
    const isManager1User = (u) => authForRoles.users.find(x => x.username === u)?.role === 'manager1';
    const pureSupervisors = new Set(authForRoles.users.filter(x => x.pureSupervisor).map(x => x.username));

    const opps = filterByBu(req, (data.opportunities || []).filter(o => owners.includes(o.owner) && !pureSupervisors.has(o.owner)));

    const targetOwners = (role === 'manager1'
      ? owners.filter(u => u !== req.session.user.username)
      : owners
    ).filter(u => !isManager1User(u) && !pureSupervisors.has(u));
    const targets = (data.targets || []).filter(t => targetOwners.includes(t.owner) && t.year === yearNum);

    // ── 1. 業績達成度 ──
    // manager1：目標來自月度預算收入金額加總（排除自身）；admin/executive 也排除任何 manager1
    let totalTarget;
    if (role === 'manager1' || role === 'secretary') {
      // 秘書代看＝比照該 BU 的一級主管：月度預算收入加總、排除所有 manager1 自身記錄
      totalTarget = (data.monthlyBudgets || [])
        .filter(b => b.year === yearNum && owners.includes(b.owner) && !isManager1User(b.owner) && !pureSupervisors.has(b.owner))
        .reduce((sum, b) => sum + b.months.reduce((s, v) => s + (v || 0), 0), 0);
      // 若無月度預算資料，fallback 到 targets（已排除所有 manager1）
      if (!totalTarget) totalTarget = targets.reduce((s, t) => s + (parseFloat(t.amount) || 0), 0);
    } else {
      totalTarget = targets.reduce((s, t) => s + (parseFloat(t.amount) || 0), 0);
    }

    // 已達成拆成兩條互斥指標（避免「混合值」造成的重複與混淆）：
    //   ① 成交達成率：當年度 Won 金額加總 ÷ 目標（業務成交進度；已 BU 過濾、排除 kpiExcluded 歷史補登）
    //   ② 認列達成率：秘書手動認列加總 ÷ 目標（財務認列進度；只算 owner 主 BU 屬於 viewer 範圍者）
    const monthlyBudgets = data.monthlyBudgets || [];
    const authForBu = loadAuth();
    const myBus = getMyBus(req); // viewer 的 BU 範圍
    const isCrossBuViewer = CROSS_BU_ROLES.includes(role);

    // ① 成交（Won）：不分有無認列，全年加總（opps 已 filterByBu）
    const wonAchieved = opps
      .filter(o => o.stage === 'Won' && isKpiCounting(o))
      .filter(o => {
        const d = new Date(o.achievedDate || o.updatedAt || o.createdAt);
        return d.getFullYear() === yearNum;
      })
      .reduce((s, o) => s + (parseFloat(o.amount) || 0), 0);

    // ② 認列（手動）：只算此 viewer 有權「認」的 owner（admin/executive 永遠認；BU manager 限主 BU）
    let recognizedAchieved = 0;
    owners.forEach(owner => {
      if (pureSupervisors.has(owner)) return;   // 唯讀掛名主管的鏡射認列不計
      const ownerBus = normalizeBu(authForBu.users.find(u => u.username === owner)?.bu);
      const ownerPrimaryBu = ownerBus[0] || null;
      const countsManualForViewer = isCrossBuViewer ||
        (ownerPrimaryBu && myBus.includes(ownerPrimaryBu));
      if (!countsManualForViewer) return;
      const budRec = monthlyBudgets.find(b => b.owner === owner && b.year === yearNum);
      if (budRec && Array.isArray(budRec.actuals)) {
        for (let m = 0; m < 12; m++) {
          const v = budRec.actuals[m];
          if (v !== null && v !== undefined) recognizedAchieved += v;
        }
      }
    });

    const wonPct        = totalTarget > 0 ? Math.round((wonAchieved        / totalTarget) * 100) : null;
    const recognizedPct = totalTarget > 0 ? Math.round((recognizedAchieved / totalTarget) * 100) : null;
    // gapAnalysis 與向下相容欄位以「成交(Won)」為主軸
    const achieved = wonAchieved;
    const achievementPct = wonPct;

    // ── 2. 本月可望成交（expectedDate 落在當月、stage 非 Won/D）──
    const now = new Date();
    const monthStart = new Date(now.getFullYear(), now.getMonth(), 1);
    const monthEnd = new Date(now.getFullYear(), now.getMonth() + 1, 0, 23, 59, 59);
    const monthDeals = opps.filter(o => {
      if (!o.expectedDate || ['Won','D'].includes(o.stage)) return false;
      const ed = new Date(o.expectedDate);
      return ed >= monthStart && ed <= monthEnd;
    });
    const daysSince = (createdAt) => Math.floor((Date.now() - new Date(createdAt).getTime()) / 86400000);
    const slim = (o) => ({
      id: o.id, company: o.company, product: o.product || o.category || '',
      amount: parseFloat(o.amount) || 0, stage: o.stage,
      expectedDate: o.expectedDate, days: daysSince(o.createdAt), owner: o.owner
    });
    const confirmed = monthDeals.filter(o => o.stage === 'A' && daysSince(o.createdAt) <= 60);
    const atRisk    = monthDeals.filter(o => ['A','B'].includes(o.stage) && daysSince(o.createdAt) > 60);
    const uncertain = monthDeals.filter(o => o.stage === 'B' && daysSince(o.createdAt) <= 60);
    const sumAmt = arr => arr.reduce((s, o) => s + (parseFloat(o.amount) || 0), 0);

    // ── 3. 商機 Aging（依 stage × 天數區間，計件數 + 細項）──
    const stages = ['A','B','C','D'];
    const buckets = ['0-7','8-30','31-60','61-90','90+'];
    const agingOwner = req.query.agingOwner || '';
    const agingOwners = (agingOwner && allOwners.includes(agingOwner)) ? [agingOwner] : allOwners;
    const agingOpps = filterByBu(req, (data.opportunities || []).filter(o => agingOwners.includes(o.owner)));
    const aging = {};
    const agingItems = {};
    stages.forEach(s => {
      aging[s] = {};
      agingItems[s] = {};
      buckets.forEach(b => { aging[s][b] = 0; agingItems[s][b] = []; });
    });
    agingOpps.filter(o => stages.includes(o.stage)).forEach(o => {
      const d = daysSince(o.createdAt);
      const b = d <= 7 ? '0-7' : d <= 30 ? '8-30' : d <= 60 ? '31-60' : d <= 90 ? '61-90' : '90+';
      aging[o.stage][b]++;
      agingItems[o.stage][b].push({ company: o.company || '—', product: o.product || o.category || '' });
    });
    // 算出「需介入」案件數（停滯 >60 天且階段 >=C）
    const stalledCount = agingOpps.filter(o => ['C','B','A'].includes(o.stage) && daysSince(o.createdAt) > 60).length;

    // ── 4. 客戶 TOP 10（歷史成交 + 在手商機 累計金額）──
    const byCompany = {};
    opps.forEach(o => {
      const c = o.company || '（未填公司）';
      if (!byCompany[c]) byCompany[c] = { company: c, total: 0, won: 0, active: 0, count: 0 };
      const amt = parseFloat(o.amount) || 0;
      byCompany[c].total += amt;
      byCompany[c].count++;
      if (o.stage === 'Won') byCompany[c].won += amt;
      else if (['C','B','A'].includes(o.stage)) byCompany[c].active += amt;
    });
    const topCustomers = Object.values(byCompany)
      .sort((a, b) => b.total - a.total)
      .slice(0, 10);

    // ── 業務篩選器選項（同 exec dashboard 模式）──
    const auth = loadAuth();
    const ownerOptions = (auth.users || [])
      .filter(u => allOwners.includes(u.username))
      .map(u => ({ username: u.username, displayName: userLabel(u) }));

    // ── Gap 分析（年底預測達成 vs 目標）──
    const dayOfYear = (d) => {
      const start = new Date(d.getFullYear(), 0, 0);
      return Math.floor((d - start) / 86400000);
    };
    const today2 = new Date();
    const yearLen = (yearNum % 4 === 0 && (yearNum % 100 !== 0 || yearNum % 400 === 0)) ? 366 : 365;
    let gapAnalysis = null;
    if (yearNum === today2.getFullYear() && totalTarget > 0) {
      const dayProgress = dayOfYear(today2) / yearLen; // 0~1
      const yearEndForecast = dayProgress > 0 ? Math.round(achieved / dayProgress) : 0;
      const gap = totalTarget - yearEndForecast;
      const forecastPct = Math.round((yearEndForecast / totalTarget) * 100);
      gapAnalysis = { yearEndForecast, gap, forecastPct, dayProgress: Math.round(dayProgress * 100) };
    }

    res.json({
      year: yearNum,
      achievement: {
        target: totalTarget,
        won:        { achieved: wonAchieved,        pct: wonPct },        // 成交達成率：Won ÷ 目標
        recognized: { achieved: recognizedAchieved, pct: recognizedPct }, // 認列達成率：手動認列 ÷ 目標
        achieved, pct: achievementPct,                                    // 向下相容（＝成交）
      },
      thisMonthCommit: {
        confirmed: { count: confirmed.length, amount: sumAmt(confirmed), items: confirmed.map(slim) },
        atRisk:    { count: atRisk.length,    amount: sumAmt(atRisk),    items: atRisk.map(slim) },
        uncertain: { count: uncertain.length, amount: sumAmt(uncertain), items: uncertain.map(slim) },
      },
      aging: { stages, buckets, data: aging, items: agingItems, stalledCount },
      topCustomers,
      ownerOptions,
      gapAnalysis,
    });
  } catch (e) {
    console.error('[manager-home]', e);
    res.status(500).json({ error: '載入失敗：' + e.message });
  }
});

// ── 商機分析（New / Recurring / Expansion） ─────────────────
// 規則：
//   1) opp.businessType 已手動設定（非 null/空）→ 該值
//   2) product 命中 RECURRING_PATTERN → 'recurring'
//   3) opp 建立日之前，該 company 已有 Won → 'expansion'
//   4) 否則 → 'new'
// 注意：英文部分必須用 \b word boundary，避免「Emarsys」內含「ma」誤判
// 中文部分不需邊界（中文字本身就是邊界）
const _RECURRING_PATTERN = /\b(MA|License\s*MA|Service\s*MA|Basis\s*MA|PCOE\s*License|PCE\s*License|PE\s*License)\b|續約|維運合約|維護合約|保固|年費|月費/i;
const _BIZ_TYPES = ['new','recurring','expansion'];
const _normCompany = (s) => (s || '').trim().toLowerCase();
function classifyOpportunity(opp, wonCompaniesMap) {
  const manual = opp && opp.businessType;
  if (manual && _BIZ_TYPES.includes(manual)) return manual;
  const product = opp.product || '';
  if (_RECURRING_PATTERN.test(product)) return 'recurring';
  const coKey = _normCompany(opp.company);
  if (!coKey) return 'new';
  const earliestWon = wonCompaniesMap.get(coKey);
  if (!earliestWon) return 'new';
  const oppDate = new Date(opp.createdAt || opp.expectedDate || Date.now()).getTime();
  // 該公司的最早 Won 早於此 opp → expansion；否則本身就是「客戶化轉換點」前 → new
  return earliestWon < oppDate ? 'expansion' : 'new';
}
// 預先建立 全公司歷史 Won Map<company, earliestDateMs>（不受 viewer BU 限制）
function _buildWonCompaniesMap(allOpps) {
  const m = new Map();
  for (const o of allOpps) {
    if (o.stage !== 'Won') continue;
    const k = _normCompany(o.company);
    if (!k) continue;
    const d = new Date(o.achievedDate || o.updatedAt || o.createdAt || Date.now()).getTime();
    if (!m.has(k) || d < m.get(k)) m.set(k, d);
  }
  return m;
}

app.get('/api/manager/business-type-analysis', requireAuth, (req, res) => {
  try {
    const yearNum = parseInt(req.query.year) || new Date().getFullYear();
    const granularity = ['year','quarter','month'].includes(req.query.granularity) ? req.query.granularity : 'month';
    const ownerFilter = req.query.owner || '';

    const data = db.load();
    const auth = loadAuth();
    const allOpps = data.opportunities || [];

    // 全公司 Won 公司 Map（決定 new vs expansion）— 不受 viewer 限制
    const wonCompaniesMap = _buildWonCompaniesMap(allOpps);

    // 視圖範圍
    const allOwners = getViewableOwners(req, 'opportunities');
    const owners = (ownerFilter && allOwners.includes(ownerFilter)) ? [ownerFilter] : allOwners;
    let opps = allOpps.filter(o => owners.includes(o.owner));
    opps = filterByBu(req, opps);

    // 限定本年（依 expectedDate 落點為主，沒值則 createdAt）
    const inYear = (o) => {
      const d = new Date(o.expectedDate || o.createdAt || 0);
      return d.getFullYear() === yearNum;
    };
    opps = opps.filter(inYear);

    // 分類 + 加聚合
    const summary = {
      new:       { count: 0, amount: 0, wonCount: 0, wonAmount: 0 },
      recurring: { count: 0, amount: 0, wonCount: 0, wonAmount: 0 },
      expansion: { count: 0, amount: 0, wonCount: 0, wonAmount: 0 },
    };
    const drilldown = { new: [], recurring: [], expansion: [] };
    const ownerAgg = new Map();
    const trendMap = new Map(); // bucket → {new, recurring, expansion}

    const userByName = {};
    (auth.users || []).forEach(u => { userByName[u.username] = userLabel(u); });

    const bucketOf = (d) => {
      const dt = new Date(d || 0);
      if (granularity === 'month') return `${dt.getFullYear()}-${String(dt.getMonth()+1).padStart(2,'0')}`;
      if (granularity === 'quarter') return `${dt.getFullYear()}-Q${Math.ceil((dt.getMonth()+1)/3)}`;
      return String(dt.getFullYear());
    };

    for (const o of opps) {
      const t = classifyOpportunity(o, wonCompaniesMap);
      if (!_BIZ_TYPES.includes(t)) continue;
      const amt = parseFloat(o.amount) || 0;
      summary[t].count++;
      summary[t].amount += amt;
      if (o.stage === 'Won') {
        summary[t].wonCount++;
        summary[t].wonAmount += amt;
      }
      // drilldown slim
      drilldown[t].push({
        id: o.id,
        company: o.company || '',
        product: o.product || '',
        amount: amt,
        stage: o.stage,
        expectedDate: o.expectedDate || '',
        achievedDate: o.achievedDate || '',
        owner: o.owner,
        ownerDisplay: userByName[o.owner] || o.owner,
        bu: o.bu || '',
        manualType: !!o.businessType,
      });
      // by owner
      if (!ownerAgg.has(o.owner)) {
        ownerAgg.set(o.owner, {
          owner: o.owner,
          displayName: userByName[o.owner] || o.owner,
          new:       { count: 0, amount: 0 },
          recurring: { count: 0, amount: 0 },
          expansion: { count: 0, amount: 0 },
        });
      }
      const agg = ownerAgg.get(o.owner);
      agg[t].count++;
      agg[t].amount += amt;
      // trend bucket
      const bk = bucketOf(o.expectedDate || o.createdAt);
      if (!trendMap.has(bk)) trendMap.set(bk, { bucket: bk, new: 0, recurring: 0, expansion: 0 });
      trendMap.get(bk)[t] += amt;
    }

    // 排序 trend
    const trend = [...trendMap.values()].sort((a, b) => a.bucket.localeCompare(b.bucket));

    // byOwner 排序：依三類總金額 desc
    const byOwner = [...ownerAgg.values()].sort((a, b) => {
      const sa = a.new.amount + a.recurring.amount + a.expansion.amount;
      const sb = b.new.amount + b.recurring.amount + b.expansion.amount;
      return sb - sa;
    });

    // owner 選單
    const ownerOptions = (auth.users || [])
      .filter(u => allOwners.includes(u.username))
      .map(u => ({ username: u.username, displayName: userLabel(u) }));

    // drilldown 排序：金額 desc
    _BIZ_TYPES.forEach(t => drilldown[t].sort((a, b) => b.amount - a.amount));

    // 數字一致性檢核（dev console.warn）
    const totalSummary = _BIZ_TYPES.reduce((s, t) => s + summary[t].amount, 0);
    const totalTrend   = trend.reduce((s, b) => s + b.new + b.recurring + b.expansion, 0);
    if (Math.abs(totalSummary - totalTrend) > 0.5) {
      console.warn('[biz-analysis] summary/trend mismatch:', totalSummary, 'vs', totalTrend);
    }

    res.json({
      year: yearNum,
      granularity,
      summary,
      trend,
      byOwner,
      drilldown,
      ownerOptions,
    });
  } catch (e) {
    console.error('[biz-analysis]', e);
    res.status(500).json({ error: '載入失敗：' + e.message });
  }
});

// 轉換率漏斗
app.get('/api/exec/conversion', requireAuth, (req, res) => {
  const { year, owner } = req.query;
  const data = db.load();
  const allOwners = getViewableOwners(req, 'opportunities');
  const owners = (owner && allOwners.includes(owner)) ? [owner] : allOwners;
  const yearNum = year ? parseInt(year) : new Date().getFullYear();

  const opps = filterByBu(req, (data.opportunities || []).filter(o => owners.includes(o.owner)));
  const lost = filterByBu(req, (data.lostOpportunities || []).filter(o => {
    if (!owners.includes(o.owner)) return false;
    const d = o.deletedAt || o.createdAt;
    return d && new Date(d).getFullYear() === yearNum;
  }));

  const wonOpps = opps.filter(o => {
    if (o.stage !== 'Won') return false;
    if (!isKpiCounting(o)) return false;  // 排除 kpiExcluded 歷史補登
    const d = o.achievedDate || o.updatedAt || o.createdAt;
    return d && new Date(d).getFullYear() === yearNum;
  });

  const totalWon = wonOpps.length;
  const totalLost = lost.length;
  const totalClosed = totalWon + totalLost;
  const winRate = totalClosed > 0 ? Math.round(totalWon / totalClosed * 1000) / 10 : null;

  const cycleDays = wonOpps
    .filter(o => o.achievedDate && o.createdAt)
    .map(o => Math.round((new Date(o.achievedDate) - new Date(o.createdAt)) / 86400000))
    .filter(d => d >= 0);
  const avgCycleDays = cycleDays.length > 0
    ? Math.round(cycleDays.reduce((a, b) => a + b, 0) / cycleDays.length) : null;

  const TRANSITIONS = [
    { from: 'C', to: 'B' },
    { from: 'B', to: 'A' },
    { from: 'A', to: 'Won' },
  ];

  const stages = TRANSITIONS.map(({ from, to }) => {
    const atFrom = new Set();
    const movedOn = new Set();
    const daysArr = [];

    opps.forEach(o => {
      const hist = (o.stageHistory || []).slice()
        .sort((a, b) => (a.date || '').localeCompare(b.date || ''));
      if (o.stage === from) atFrom.add(o.id);
      hist.forEach((h, i) => {
        if (h.from === from || h.to === from) atFrom.add(o.id);
        if (h.from === from && h.to === to) {
          movedOn.add(o.id);
          // 找進入 from 的時間
          let entryDate = null;
          for (let j = i - 1; j >= 0; j--) {
            if (hist[j].to === from) { entryDate = hist[j].date; break; }
          }
          if (!entryDate && from === 'C') entryDate = o.createdAt;
          if (entryDate) {
            const days = Math.round((new Date(h.date) - new Date(entryDate)) / 86400000);
            if (days >= 0 && days < 1000) daysArr.push(days);
          }
        }
      });
    });

    const rate = atFrom.size > 0 ? Math.round(movedOn.size / atFrom.size * 1000) / 10 : null;
    const avgDays = daysArr.length > 0
      ? Math.round(daysArr.reduce((a, b) => a + b, 0) / daysArr.length) : null;
    return { from, to, count: movedOn.size, total: atFrom.size, rate, avgDays };
  });

  const stageCounts = ['C', 'B', 'A', 'Won'].reduce((acc, s) => {
    acc[s] = opps.filter(o => o.stage === s).length;
    return acc;
  }, {});

  res.json({ winRate, avgCycleDays, stages, totalClosed, totalWon, totalLost, stageCounts, ownerOptions: getOwnerOptions(req) });
});

// 月度業績趨勢（近 24 個月）
app.get('/api/exec/trend', requireAuth, (req, res) => {
  const { owner } = req.query;
  const data = db.load();
  const allOwners = getViewableOwners(req, 'opportunities');
  const owners = (owner && allOwners.includes(owner)) ? [owner] : allOwners;

  const wonOpps = (data.opportunities || []).filter(o =>
    o.stage === 'Won' && isKpiCounting(o) && owners.includes(o.owner)
  );

  const now = new Date();
  const months = [];
  for (let i = 23; i >= 0; i--) {
    const d = new Date(now.getFullYear(), now.getMonth() - i, 1);
    months.push(`${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}`);
  }
  const map = {};
  months.forEach(m => { map[m] = { month: m, amount: 0, count: 0 }; });
  wonOpps.forEach(o => {
    const month = (o.achievedDate || '').slice(0, 7);
    if (map[month]) {
      map[month].amount += parseFloat(o.amount) || 0;
      map[month].count++;
    }
  });
  res.json(months.map(m => map[m]));
});

// 產品 / BU 分析
app.get('/api/exec/product-analysis', requireAuth, (req, res) => {
  const { year, owner } = req.query;
  const data = db.load();
  const allOwners = getViewableOwners(req, 'opportunities');
  const owners = (owner && allOwners.includes(owner)) ? [owner] : allOwners;
  const yearNum = year ? parseInt(year) : new Date().getFullYear();

  const inYear = (o, isLost) => {
    const d = isLost
      ? (o.deletedAt || o.createdAt)
      : (o.stage === 'Won' ? (o.achievedDate || o.updatedAt || o.createdAt) : (o.expectedDate || o.createdAt));
    return !yearNum || (d && new Date(d).getFullYear() === yearNum);
  };

  const opps = (data.opportunities || []).filter(o => owners.includes(o.owner) && inYear(o, false));
  const lost = (data.lostOpportunities || []).filter(o => owners.includes(o.owner) && inYear(o, true));

  const grouped = {};
  const add = (o, isLost) => {
    const cat = (o.category || '（未分類）').trim();
    if (!grouped[cat]) grouped[cat] = { category: cat, count: 0, wonCount: 0, lostCount: 0, pipelineAmount: 0, wonAmount: 0, grossTotal: 0, grossCount: 0 };
    const g = grouped[cat];
    const amt = parseFloat(o.amount) || 0;
    if (isLost) { g.lostCount++; g.count++; return; }
    g.count++;
    if (o.stage === 'Won') { g.wonCount++; g.wonAmount += amt; }
    else { g.pipelineAmount += amt; }
    if (o.grossMarginRate) { g.grossTotal += parseFloat(o.grossMarginRate); g.grossCount++; }
  };
  opps.forEach(o => add(o, false));
  lost.forEach(o => add(o, true));

  const result = Object.values(grouped).map(g => ({
    category: g.category,
    count: g.count,
    wonCount: g.wonCount,
    lostCount: g.lostCount,
    pipelineAmount: Math.round(g.pipelineAmount * 10) / 10,
    wonAmount: Math.round(g.wonAmount * 10) / 10,
    winRate: (g.wonCount + g.lostCount) > 0
      ? Math.round(g.wonCount / (g.wonCount + g.lostCount) * 1000) / 10 : null,
    avgGrossMargin: g.grossCount > 0
      ? Math.round(g.grossTotal / g.grossCount * 10) / 10 : null,
  })).sort((a, b) => (b.wonAmount + b.pipelineAmount) - (a.wonAmount + a.pipelineAmount));

  res.json(result);
});

// ── BU 間績效對比（Exec Dash）────────────────────────────
app.get('/api/exec/bu-comparison', requireAuth, (req, res) => {
  const { role } = req.session.user;
  if (!['admin', 'executive'].includes(role)) {
    return res.status(403).json({ error: '僅 exec/admin 可查看 BU 對比' });
  }
  const yearNum = parseInt(req.query.year) || new Date().getFullYear();
  const data = db.load();
  const auth = loadAuth();
  const BUS = ['ERP', 'ITS', 'MDM', 'CRM', '資安'];

  const result = BUS.map(bu => {
    // 屬於此 BU 的業務人員
    const buUsers = auth.users
      .filter(u => normalizeBu(u.bu).includes(bu) && ['user','manager1','manager2'].includes(u.role) && !u.pureSupervisor)
      .map(u => u.username);

    const opps = (data.opportunities || []).filter(o => buUsers.includes(o.owner));
    const wonOpps = opps.filter(o => o.stage === 'Won' && isKpiCounting(o) &&
      new Date(o.achievedDate || o.updatedAt || o.createdAt).getFullYear() === yearNum);
    const activeOpps = opps.filter(o => ['A','B','C'].includes(o.stage));

    // 年度目標（月度預算優先，fallback 傳統目標）
    let target = (data.monthlyBudgets || [])
      .filter(b => b.year === yearNum && buUsers.includes(b.owner))
      .reduce((s, b) => s + b.months.reduce((ms, v) => ms + (v || 0), 0), 0);
    if (!target) {
      target = (data.targets || [])
        .filter(t => t.year === yearNum && buUsers.includes(t.owner))
        .reduce((s, t) => s + (parseFloat(t.amount) || 0), 0);
    }

    // 已達成（手動認列優先）
    let achieved = 0;
    buUsers.forEach(owner => {
      const budRec = (data.monthlyBudgets || []).find(b => b.owner === owner && b.year === yearNum);
      for (let m = 1; m <= 12; m++) {
        if (budRec?.actuals) {
          const v = budRec.actuals[m - 1];
          if (v !== null && v !== undefined) { achieved += v; continue; }
        }
        achieved += wonOpps
          .filter(o => o.owner === owner)
          .filter(o => {
            const d = new Date(o.achievedDate || o.updatedAt || o.createdAt);
            return d.getFullYear() === yearNum && d.getMonth() + 1 === m;
          })
          .reduce((s, o) => s + (parseFloat(o.amount) || 0), 0);
      }
    });

    const pct = target > 0 ? Math.round((achieved / target) * 100) : null;
    return {
      bu, target, achieved, pct,
      oppCount: activeOpps.length,
      wonCount: wonOpps.length,
      pipeline: activeOpps.reduce((s, o) => s + (parseFloat(o.amount) || 0), 0),
    };
  });

  res.json({ year: yearNum, bus: result });
});

// ════════════════════════════════════════════════════════════
//  逾期自動推播：合約即將到期 + 帳款逾期未付
//  每次 cold start 執行一次；以「當天日期」作為去重 key，
//  同一合約/帳款當天只推一次。
// ════════════════════════════════════════════════════════════
async function checkOverdueReminders() {
  try {
    await db.ready();
    const data   = db.load();
    const auth   = loadAuth();
    const today  = new Date(); today.setHours(0, 0, 0, 0);
    const todayStr = today.toISOString().slice(0, 10); // 'YYYY-MM-DD'
    const in7days  = new Date(today); in7days.setDate(in7days.getDate() + 7);
    const in30days = new Date(today); in30days.setDate(in30days.getDate() + 30);
    let changed = false;
    // BUG-03：只 load 一次，通知與提醒標記都寫進同一個 data，最後只 save 一次；Web Push 等 save 成功後才發（避免存檔失敗卻已推播、隔天重發）。
    const pending = [];
    const notify = (to, type, title, msg, refId) => { pending.push(pushNotification(to, type, title, msg, refId, data)); };

    // helper：找 manager1（同 BU）
    // 找該業務的一級主管（合約到期 / 帳款逾期要一併通知）。
    // 優先沿 supervisor 鏈往上走到 manager1；沒設定才退回同 BU 推斷。
    // 註：舊版只做同 BU find()，同 BU 有多位 manager1（含已停用者）時會通知到錯的人。
    function findManager1(ownerUsername) {
      const seen = new Set();
      let cur = auth.users.find(x => x.username === ownerUsername);
      if (!cur) return null;
      const start = cur;
      while (cur && cur.supervisor && !seen.has(cur.username)) {
        seen.add(cur.username);
        const up = auth.users.find(x => x.username === cur.supervisor);
        if (!up) break;
        if (up.role === 'manager1' && up.active !== false) return up.username;
        cur = up;
      }
      const ownerBu = normalizeBu(start.bu);
      return auth.users.find(x =>
        x.role === 'manager1' && x.active !== false &&
        normalizeBu(x.bu).some(b => ownerBu.includes(b))
      )?.username || null;
    }

    // ── 合約：endDate 在 30 天內且未設 renewDate ───────
    // D-30 預警（每份合約只送一次）+ D-7 急迫提醒（每天送，直到處理）
    for (const c of (data.contracts || [])) {
      if (!c.endDate || c.renewDate || c.deleted) continue;
      if (MA.enabled() && c.type === 'SERVICE_MA') continue;   // MA_TRACKING=1：SERVICE_MA 由到期提醒規則處理，避免重複提醒
      const end = new Date(c.endDate); end.setHours(0, 0, 0, 0);
      if (end < today || end > in30days) continue;
      const daysLeft = Math.round((end - today) / 86400000);

      // D-7 區段：每天提醒一次
      if (daysLeft <= 7) {
        if (c._contractReminderDate === todayStr) continue;
        const msg = `${c.company} 合約（${c.contractNo || c.product}）將於 ${daysLeft} 天後（${c.endDate}）到期，請確認是否續約`;
        notify(c.owner, 'contract_expiring_7', '⚠️ 合約即將到期', msg, c.id);
        const mgr = findManager1(c.owner);
        if (mgr && mgr !== c.owner) notify(mgr, 'contract_expiring_7', '⚠️ 合約即將到期', msg, c.id);
        c._contractReminderDate = todayStr;
        changed = true;
      } else if (daysLeft <= 30 && !c._contract30Reminded) {
        // D-30 預警：整份合約只送一次（標記後不再重發）
        const msg = `${c.company} 合約（${c.contractNo || c.product}）將於 ${daysLeft} 天後（${c.endDate}）到期，請預作續約安排`;
        notify(c.owner, 'contract_expiring_30', '📅 合約 30 天內到期預警', msg, c.id);
        const mgr = findManager1(c.owner);
        if (mgr && mgr !== c.owner) notify(mgr, 'contract_expiring_30', '📅 合約 30 天內到期預警', msg, c.id);
        c._contract30Reminded = todayStr;
        changed = true;
      }
    }

    // ── 生日：今天是聯絡人的生日 → 通知該名片擁有者 ─
    for (const c of (data.contacts || [])) {
      if (c.deleted || !c.personalBirthday) continue;
      const parts = String(c.personalBirthday).split('/').map(Number);
      if (parts.length < 2) continue;
      const [mm, dd] = parts;
      if (!mm || !dd) continue;
      if (mm !== today.getMonth() + 1 || dd !== today.getDate()) continue;
      if (c._birthdayReminderYear === today.getFullYear()) continue; // 今年已推過

      const display = c.name + (c.title ? ` ${c.title}` : '') + (c.company ? `（${c.company}）` : '');
      const msg = `今天是您的客戶 ${display} 的生日，記得送上祝福`;
      notify(c.owner, 'birthday', '🎂 客戶生日提醒', msg, c.id);
      c._birthdayReminderYear = today.getFullYear();
      changed = true;
    }

    // ── 帳款：dueDate 已過且未付清 ─────────────────────
    for (const r of (data.receivables || [])) {
      if (!r.dueDate || r.status === 'paid') continue;
      const due = new Date(r.dueDate); due.setHours(0, 0, 0, 0);
      if (due >= today) continue;                           // 未到期
      if (r._receivableReminderDate === todayStr) continue; // 今天已推過

      const daysOverdue = Math.round((today - due) / 86400000);
      const msg = `${r.company} 發票 ${r.invoiceNo || ''} 已逾期 ${daysOverdue} 天（到期：${r.dueDate}），請催收`;
      notify(r.owner, 'receivable_overdue', '🔴 帳款逾期未收', msg, r.id);
      const mgr = findManager1(r.owner);
      if (mgr && mgr !== r.owner) notify(mgr, 'receivable_overdue', '🔴 帳款逾期未收', msg, r.id);
      r._receivableReminderDate = todayStr;
      changed = true;
    }

    if (changed) {
      db.save(data);
      if (typeof db.flush === 'function') await db.flush();
      pending.forEach(n => sendWebPush(n.to, n.type, n.title, n.body, n.refId));
    }
    console.log('[checkOverdueReminders] 執行完成');
  } catch (e) {
    console.error('[checkOverdueReminders] 失敗:', e.message);
  }
}

// ── 404 fallback ─────────────────────────────────────────
app.use((req, res) => {
  if (req.path.startsWith('/api/')) return res.status(404).json({ error: '找不到此 API 端點' });
  res.redirect('/login.html');
});

// ════════════════════════════════════════════════════════════
//  雙模啟動：本地直接 listen；Vercel serverless 只 export app
// ════════════════════════════════════════════════════════════
if (require.main === module) {
  // 本地執行：node server.js
  (async () => {
    try { await db.ready(); } catch (e) { console.error('[db] ready failed:', e); }
    try { await apiMonitor.ready(); } catch (e) { console.error('[apiMonitor] ready failed:', e); }
    app.listen(PORT, () => {
      _instanceTasksStarted = true; _apiMonitorLoaded = true;   // 本機直接執行：下面已跑過，避免第一個 API 請求再跑一次
      migrateOwner();
      migrateStage成交ToWon();
      checkOverdueReminders();
      console.log(`\n✅ 業務名片管理系統已啟動`);
      console.log(`👉 請開啟瀏覽器，前往 http://localhost:${PORT}\n`);
    });
  })();
} else {
  // 被 import（如 api/index.js）：只 export app，由 serverless 呼叫
  // Postgres 模式：import 時不預熱（會造成冷啟動連線風暴）；
  // db.ready()／遷移／apiMonitor.ready() 改由實例內第一次 /api/ 請求觸發（見上方 dbReadyMiddleware）
}

module.exports = app;
// 測試掛鉤（僅供單元測試 require，不經 HTTP 暴露）
module.exports._test = { normalizeCompanyName, companyMatchKey, ensureCompanyMaster, runCompanyImport, notificationUrlFor, pushNotification, checkOverdueReminders };
