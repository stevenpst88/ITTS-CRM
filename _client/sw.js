/* ITTS CRM Service Worker
 *
 * 策略：
 *   - /api/*                → 永遠 network-only（live data + auth，絕不 cache）
 *   - /uploads/*            → network-only（簽署 URL / auth-gated）
 *   - /q/*                  → network-only（簽核信件的深層連結跳板頁，不可快取）
 *   - HTML（含 /, /admin.html, /login.html, /help, /help.html）
 *                          → network-first，失敗時回 cache，最後 fallback offline
 *   - /sw.js, /manifest.webmanifest
 *                          → network-only（避免 cache 自身造成升級問題）
 *   - JS / CSS              → network-first（離線才退回快取）
 *                            理由：HTML 是 network-first，程式碼若吃舊快取會新舊錯配；
 *                            本系統資料全靠 API、本來就需連線。
 *   - 圖片 / 字型等其他靜態  → stale-while-revalidate
 *
 * 升級流程：
 *   - 改 SW_VERSION 觸發新版本
 *   - install 立即 skipWaiting()，但不主動 controllerchange，靠頁面收到 message 後自行 reload
 *   - 客戶端可 postMessage({type:'SKIP_WAITING'}) 強制接管
 */

// ⚠️ 每次部署有改到 app.js / CSS 時都要提版號，否則使用者不會收到「有新版本可用」提示，
//    app.js 走 stale-while-revalidate 會繼續回舊檔（HTML 是 network-first 會更新 → 新舊錯配）。
const SW_VERSION = 'itts-crm-v56';  // v56：看板商機卡片顯示業務（多業務時）與建立日期（app.js buildKanbanCard）。v55：認列金額視窗對比修正（PR #77）。v54：商機刪除權限（主管／管理員可刪下屬商機；秘書、行銷不顯示刪除鈕，app.js _setOppModalMode）。v53：License／MA 服務期間（quote-terms.js、報價單品項類型與起訖日）、成交納管與簽約任務卡（ma-tasks.js、到期管理頁、Service MA）、到期提醒規則與鈴鐺群組（ma-reminders*.js、後台提醒規則頁）；MA_TRACKING 關閉時前端不載入也不顯示。v52：鈴鐺通知可清除與導向（app.js 每則 ✕／清除已讀／合約提醒「已處理」「開啟合約」、contract_*／lead_assigned／receivable_overdue 點擊導向、#contract:<id> 深連結；style.css .nt-*）。v51：商機視窗的「請先選擇聯絡人」前置檢查認伺服器 OPP_REQUIRE_CONTACT 開關（/api/me 旗標）。v50：新增商機視窗未選聯絡人時前端先提示（商機必須綁名片）。v49：可搜尋下拉面板開啟時夾在視窗內（手機按鈕靠右時不再被切掉）。v48：銷售預測業務篩選改多選（勾選集合；匯出以重複參數 owner 帶多位）。v47：銷售預測業務篩選改可搜尋下拉（新增 searchable-select.js）＋匯出 Excel 帶畫面篩選。v46：商機編輯儲存不再把選不到原值的商品清成空字串（app.js _oppEditOrig）。v45：名片圖不再上傳儲存（移除名片表單的上傳區，只保留既有舊圖的唯讀預覽＋移除鈕；POST /api/upload 回 410）。v44：SEC-02 名片圖下載加可視範圍檢查（app.js 上傳後的預覽改用本機 blob URL，因為還沒存成名片的新上傳在 /uploads 會是 404）。v43：秘書客戶視圖首次載入入口不出現修正（secretary-customers.js 移到 app.js 之前、探測失敗不記住、補呼叫）。v42：秘書客戶視圖開放主要聯絡人電話／分機／手機（只改 secretary-customers.js／style.css）。v41：秘書唯讀客戶視圖改一家公司一列（主要聯絡人；只改 secretary-customers.js／style.css）。v40：企業主檔篩選 TA 客戶狀態改兩類（潛在客戶／我的客戶，無新增快取檔）。v39：秘書唯讀客戶視圖（新增 secretary-customers.js、.scu-* 樣式）。v38：名片郵寄地址（郵寄地址欄＋同公司地址勾選，無新增快取檔）。v37：SAP Deal ID 9 碼規則（新增 deal-id-format.js）。v36：測試環境標示（APP_ENV_LABEL，伺服器端注入，無新增快取檔）。v35：企業主檔「境外」標記（列表徽章／單筆新增／匯入匯出／TA 篩選）。v34：企業主檔單筆新增（company-create.js）＋列表／明細顯示區域。v33：企業主檔疑似重複清單（company-dups.js）。v32：企業主檔篩選 TA（company-ta.js）。v31：移除 Call-in Pass（與 Hotline 重疊；側欄／首頁待辦卡／對話框／樣式／app.js 區段）。v30：統編查無改為申請行銷建檔（company-requests.js）。歷史請看 git log -- _client/sw.js
const STATIC_CACHE = `${SW_VERSION}-static`;
const HTML_CACHE = `${SW_VERSION}-html`;

const PRECACHE_URLS = [
  '/icon.svg',
  '/icon-192.png',
  '/icon-512.png',
  '/itts-logo.png',
  '/itts-logo.svg',
  '/manifest.webmanifest',
];

self.addEventListener('install', (event) => {
  event.waitUntil(
    caches.open(STATIC_CACHE).then((cache) =>
      cache.addAll(PRECACHE_URLS).catch(() => {}),
    ),
  );
});

self.addEventListener('activate', (event) => {
  event.waitUntil(
    (async () => {
      const keys = await caches.keys();
      await Promise.all(
        keys
          .filter((k) => !k.startsWith(SW_VERSION))
          .map((k) => caches.delete(k)),
      );
      await self.clients.claim();
    })(),
  );
});

self.addEventListener('message', (event) => {
  if (event.data && event.data.type === 'SKIP_WAITING') {
    self.skipWaiting();
  }
});

function isNetworkOnly(url) {
  return (
    url.pathname.startsWith('/api/') ||
    url.pathname.startsWith('/uploads/') ||
    url.pathname.startsWith('/q/') ||            // 簽核信件的深層連結跳板頁（伺服器即時產生、每次都要走網路；Cache API 不理會 no-store）
    url.pathname === '/sw.js' ||
    url.pathname === '/manifest.webmanifest'
  );
}

function isAppCode(url) {
  return /\.(js|css)$/i.test(url.pathname);
}

function isHtmlRequest(request, url) {
  if (request.mode === 'navigate') return true;
  if (request.destination === 'document') return true;
  const accept = request.headers.get('accept') || '';
  if (accept.includes('text/html')) return true;
  return /\.html$/.test(url.pathname);
}

self.addEventListener('fetch', (event) => {
  const { request } = event;

  if (request.method !== 'GET') return;

  const url = new URL(request.url);

  if (url.origin !== self.location.origin) return;

  if (isNetworkOnly(url)) return;

  if (isHtmlRequest(request, url)) {
    event.respondWith(networkFirstHtml(request));
    return;
  }

  // JS / CSS 一律 network-first：HTML 本來就是 network-first，若程式碼還吃舊快取
  // 會造成「新 HTML 配舊 JS」的錯配。本系統資料全靠 API、本來就需連線，
  // 保留舊程式碼備用的價值遠低於版本錯配的風險。
  if (isAppCode(url)) {
    event.respondWith(networkFirstCode(request));
    return;
  }

  // 圖片 / 字型等：維持 stale-while-revalidate（幾乎不變，快取價值高）
  event.respondWith(staleWhileRevalidate(request));
});

async function networkFirstHtml(request) {
  const cache = await caches.open(HTML_CACHE);
  try {
    const fresh = await fetch(request);
    if (fresh && fresh.ok) cache.put(request, fresh.clone());
    return fresh;
  } catch (err) {
    const cached = await cache.match(request);
    if (cached) return cached;
    return new Response(
      '<!doctype html><meta charset="utf-8"><title>離線</title>' +
        '<body style="font-family:-apple-system,sans-serif;text-align:center;padding:60px 20px;color:#1a3c7a">' +
        '<h2>📡 網路連線中斷</h2><p>請確認連線後重新整理。</p></body>',
      { status: 503, headers: { 'Content-Type': 'text/html; charset=utf-8' } },
    );
  }
}

// 程式碼用：優先取網路最新版；離線時才退回快取（仍保有離線可用性）
async function networkFirstCode(request) {
  const cache = await caches.open(STATIC_CACHE);
  try {
    const fresh = await fetch(request);
    if (fresh && fresh.ok) cache.put(request, fresh.clone());
    return fresh;
  } catch (err) {
    const cached = await cache.match(request);
    if (cached) return cached;
    throw err;
  }
}

async function staleWhileRevalidate(request) {
  const cache = await caches.open(STATIC_CACHE);
  const cached = await cache.match(request);
  const fetchPromise = fetch(request)
    .then((res) => {
      if (res && res.ok) cache.put(request, res.clone());
      return res;
    })
    .catch(() => cached);
  return cached || fetchPromise;
}

// ── Web Push 推播 ─────────────────────────────────────────
self.addEventListener('push', (event) => {
  let payload = {};
  try {
    payload = event.data ? event.data.json() : {};
  } catch (_) {
    payload = { title: 'ITTS CRM', body: event.data ? event.data.text() : '' };
  }

  const title = payload.title || 'ITTS CRM';
  const options = {
    body: payload.body || '',
    icon: payload.icon || '/icon-192.png',
    badge: payload.badge || '/icon-192.png',
    tag: payload.tag || 'itts-crm',
    renotify: !!payload.renotify,
    requireInteraction: !!payload.requireInteraction,
    data: payload.data || {},
  };

  event.waitUntil(self.registration.showNotification(title, options));
});

// 點擊通知 → 帶到對應頁面（已開的 tab 優先 focus，沒有就開新的）
self.addEventListener('notificationclick', (event) => {
  event.notification.close();

  const targetUrl = (event.notification.data && event.notification.data.url) || '/';

  event.waitUntil((async () => {
    const all = await self.clients.matchAll({ type: 'window', includeUncontrolled: true });
    // 先找已開的同來源 tab
    for (const client of all) {
      const u = new URL(client.url);
      if (u.origin === self.location.origin) {
        await client.focus();
        // 用 message 通知前端內部 navigate（避免整頁 reload 失去未存資料）
        try {
          client.postMessage({ type: 'NAVIGATE', url: targetUrl });
        } catch (_) {}
        return;
      }
    }
    // 沒有 tab → 開新的
    if (self.clients.openWindow) {
      await self.clients.openWindow(targetUrl);
    }
  })());
});

// 訂閱失效（瀏覽器主動撤銷）→ 嘗試重新訂閱（最佳努力，失敗就算了，下次使用者開頁面會重新跑訂閱流程）
self.addEventListener('pushsubscriptionchange', (event) => {
  event.waitUntil((async () => {
    try {
      const r = await fetch('/api/push/vapid-public-key');
      const { key } = await r.json();
      if (!key) return;
      const sub = await self.registration.pushManager.subscribe({
        userVisibleOnly: true,
        applicationServerKey: urlBase64ToUint8Array(key),
      });
      await fetch('/api/push/subscribe', {
        method: 'POST',
        credentials: 'include',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(sub),
      });
    } catch (_) {}
  })());
});

function urlBase64ToUint8Array(base64String) {
  const padding = '='.repeat((4 - (base64String.length % 4)) % 4);
  const base64 = (base64String + padding).replace(/-/g, '+').replace(/_/g, '/');
  const raw = atob(base64);
  const out = new Uint8Array(raw.length);
  for (let i = 0; i < raw.length; i++) out[i] = raw.charCodeAt(i);
  return out;
}
