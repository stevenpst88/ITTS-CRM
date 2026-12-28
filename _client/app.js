const API = '/api';

// ── XSS 防護：HTML 字符轉義 ───────────────────────────────
// 內嵌 onclick 的字串參數：JSON 編碼（成為合法 JS 字串字面值）再 HTML 跳脫（屬性值）
function jsArg(v) { return escapeHtml(JSON.stringify(String(v === null || v === undefined ? '' : v))); }
function escapeHtml(str) {
  if (str === null || str === undefined) return '';
  return String(str)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#039;');
}

// ── 安全 href：防止 javascript: scheme XSS ───────────────
function safeHref(url) {
  if (!url) return '#';
  const trimmed = String(url).trim();
  return /^https?:\/\//i.test(trimmed) ? trimmed : '#';
}

let userPermissions = { role: 'user', canDownloadContacts: false, canSetTargets: false, accessMode: 'edit' };

async function loadPermissions() {
  try {
    const r = await fetch(`${API}/me/permissions`);
    if (r.ok) {
      userPermissions = await r.json();
      applyPermissions();
      applyAccessMode();
    }
  } catch {}
}

// ── Phase 3：唯讀模式 banner + fetch 攔截器 ─────────────────
function applyAccessMode() {
  if (userPermissions.accessMode !== 'view') return;
  document.body.classList.add('access-view');
  // 在 topbar 下方插入唯讀提示條（如未存在）
  if (!document.getElementById('viewModeBanner')) {
    const banner = document.createElement('div');
    banner.id = 'viewModeBanner';
    banner.innerHTML = '🔒 <b>唯讀模式</b>：您目前為唯讀模式，無法新增、編輯或刪除資料。如需修改權限，請聯繫管理員。';
    // 插到 body 最前面，CSS sticky 確保始終可見
    document.body.insertBefore(banner, document.body.firstChild);
  }
}

// 全域 fetch 攔截：唯讀模式下擋下所有 POST/PUT/DELETE/PATCH（除白名單外）
const _ACCESS_VIEW_EXEMPT_CLIENT = ['/api/logout', '/api/user/password'];
(function patchFetch() {
  const _origFetch = window.fetch.bind(window);
  window.fetch = function (url, opts) {
    if (userPermissions && userPermissions.accessMode === 'view') {
      const method = ((opts && opts.method) || 'GET').toUpperCase();
      if (['POST','PUT','DELETE','PATCH'].includes(method)) {
        const u = String(url);
        const exempt = _ACCESS_VIEW_EXEMPT_CLIENT.some(p => u.includes(p));
        if (!exempt) {
          // 顯示 toast（若 showToast 存在）
          try { if (typeof showToast === 'function') showToast('🔒 您目前為唯讀模式，無法執行此操作'); } catch {}
          return Promise.resolve(new Response(JSON.stringify({ error: '您目前為唯讀模式，無法執行此操作' }), {
            status: 403,
            headers: { 'Content-Type': 'application/json' }
          }));
        }
      }
    }
    return _origFetch(url, opts);
  };
})();

function applyPermissions() {
  // ── 集團PM（tecopm）— 唯讀角色，最高優先級處理 ──────────────
  // 只允許 4 個 nav：銷售預測 / 商機列表 / 客戶 / 拜訪
  if (userPermissions.role === 'tecopm') {
    document.body.classList.add('role-tecopm');
    // CSS 保險：注入一段樣式，確保動作按鈕即使被 modal 開啟邏輯重新 display 也仍然隱藏
    if (!document.getElementById('tecopmStyleGuard')) {
      const st = document.createElement('style');
      st.id = 'tecopmStyleGuard';
      st.textContent = `
        body.role-tecopm #viewEditBtn,
        body.role-tecopm #viewDeleteBtn,
        body.role-tecopm #visitViewEditBtn,
        body.role-tecopm #visitViewDeleteBtn,
        body.role-tecopm #cOppSaveBtn,
        body.role-tecopm #visitSaveBtn,
        body.role-tecopm #contractSaveBtn,
        body.role-tecopm #leadModalSaveBtn,
        body.role-tecopm #campaignModalSaveBtn,
        body.role-tecopm #groupModalSaveBtn,
        body.role-tecopm #groupModalDeleteBtn,
        body.role-tecopm #groupListAddBtn,
        body.role-tecopm #saveBtn,
        body.role-tecopm #saveTargetBtn,
        body.role-tecopm #addContactBtn,
        body.role-tecopm #addBtn,
        body.role-tecopm #addVisitBtn,
        body.role-tecopm #addOppBtn,
        body.role-tecopm #addProspectBtn,
        body.role-tecopm #addCampaignBtn,
        body.role-tecopm #addLeadBtn,
        body.role-tecopm #addQuotationBtn,
        body.role-tecopm #addQuoteBtn,
        body.role-tecopm #addContractBtn,
        body.role-tecopm #addSapContractBtn,
        body.role-tecopm #addReceivableBtn,
        body.role-tecopm #newContactBtn,
        body.role-tecopm #exportBtn,
        body.role-tecopm #forecastExportBtn,
        body.role-tecopm #manageGroupsBtn,
        body.role-tecopm #manageGroupsBtnP,
        body.role-tecopm #adminPanelLink {
          display: none !important;
        }
      `;
      document.head.appendChild(st);
    }

    const TECOPM_NAV_ALLOW = new Set(['navForecast','navPipeline','navContacts','navVisits']);
    document.querySelectorAll('.sidebar-nav-item, .sidebar-nav-group').forEach(el => {
      const id = el.id;
      if (!id) return;
      if (el.classList.contains('sidebar-nav-item') && !el.classList.contains('sidebar-nav-group-hd')) {
        el.style.display = TECOPM_NAV_ALLOW.has(id) ? '' : 'none';
      } else {
        // group 容器：一律隱藏（合約 / 帳務群組對 tecopm 都不需要）
        el.style.display = 'none';
      }
    });

    // 隱藏管理者後台、名單移轉、Excel 匯出、集團管理按鈕
    ['adminPanelLink','exportBtn','manageGroupsBtn','manageGroupsBtnP','forecastExportBtn',
     // 所有「新增」按鈕（tecopm 不可寫入）
     'addContactBtn','addBtn','addVisitBtn','addOppBtn','addProspectBtn','addCampaignBtn','addLeadBtn',
     'addQuotationBtn','addQuoteBtn','addContractBtn','addSapContractBtn','addReceivableBtn',
     'newContactBtn',
     // 所有「儲存 / 編輯 / 刪除」按鈕（modal 內）
     'viewEditBtn','viewDeleteBtn','visitViewEditBtn','visitViewDeleteBtn',
     'cOppSaveBtn','visitSaveBtn','contractSaveBtn','leadModalSaveBtn','campaignModalSaveBtn',
     'groupModalSaveBtn','groupModalDeleteBtn','groupListAddBtn','saveBtn','saveTargetBtn'
    ].forEach(id => {
      const el = $(id); if (el) el.style.display = 'none';
    });
    return;   // tecopm 不執行後續其他角色邏輯
  }

  // ── 集團業務（groupsales）── 與集團PM 同樣只看 4 個 nav，但可新增/編輯，
  // 故不隱藏動作按鈕。真正的權限（只能動自己與部屬的、且限該集團）由後端把關。
  if (userPermissions.role === 'groupsales') {
    document.body.classList.add('role-groupsales');
    const GS_NAV_ALLOW = new Set(['navForecast', 'navPipeline', 'navContacts', 'navVisits']);
    document.querySelectorAll('.sidebar-nav-item, .sidebar-nav-group').forEach(el => {
      const id = el.id;
      if (!id) return;
      if (el.classList.contains('sidebar-nav-item') && !el.classList.contains('sidebar-nav-group-hd')) {
        el.style.display = GS_NAV_ALLOW.has(id) ? '' : 'none';
      } else {
        el.style.display = 'none';
      }
    });
    // 這些仍然不開放：後台、名單移轉、Excel 匯出、業績目標設定
    ['adminPanelLink', 'exportBtn', 'forecastExportBtn', 'saveTargetBtn'].forEach(id => {
      const el = $(id); if (el) el.style.display = 'none';
    });
    return;
  }

  // 業績目標：只有有權限才能儲存
  const saveTargetBtn = $('saveTargetBtn');
  if (saveTargetBtn) {
    if (!userPermissions.canSetTargets && userPermissions.role !== 'admin') {
      saveTargetBtn.style.display = 'none';
      const notice = document.createElement('div');
      notice.style.cssText = 'font-size:12px;color:#e65100;margin-top:8px;';
      notice.textContent = '⚠️ 您沒有設定業績目標的權限，請聯繫管理者';
      notice.id = 'noTargetPermNotice';
      if (!$('noTargetPermNotice')) saveTargetBtn.parentNode.appendChild(notice);
    } else {
      saveTargetBtn.style.display = '';
    }
  }
  // 下載客戶名單：只有有權限才顯示匯出按鈕
  const exportBtn = $('exportBtn');
  if (exportBtn) {
    exportBtn.style.display = (userPermissions.canDownloadContacts || userPermissions.role === 'admin') ? '' : 'none';
  }
  // 管理者後台入口：只有 admin 才顯示
  const adminLink = $('adminPanelLink');
  if (adminLink) adminLink.style.display = (userPermissions.role === 'admin') ? 'block' : 'none';

  // ── Phase 1：資料驅動的 nav 顯示（伺服器回傳 features 陣列）──
  // features = ['home','contacts','pipeline',...] 中有的才顯示
  const FEATURE_NAV_MAP = {
    home: 'navHome',
    managerHome: 'navManagerHome',
    marketingHome: 'navMarketingHome',
    consultHome: 'navConsultHome',
    execDash: 'navExecDash',
    prospects: 'navProspects',
    contacts: 'navContacts',
    companyMaster: 'navCompanyMaster',
    visits: 'navVisits',
    targets: 'navTargets',
    forecast: 'navForecast',
    pipeline: 'navPipeline',
    pipelineReport: 'navPipelineReport',
    bizAnalysis: 'navBizAnalysis',
    contractGroup: 'navContractGroup',
    accountingGroup: 'navAccountingGroup',
    lostOpp: 'navLostOpp',
    keyAccount: 'navKeyAccount',
    transfer: 'navTransfer',
    campaigns: 'navCampaigns',
    leads: 'navLeads',
    quotations: 'navQuotations',
    yoy: 'navYoy'
  };
  const allowedFeatures = new Set(userPermissions.features || []);
  Object.entries(FEATURE_NAV_MAP).forEach(([key, navId]) => {
    const el = $(navId);
    if (el) el.style.display = allowedFeatures.has(key) ? '' : 'none';
  });
  // 顧問角色有專屬首頁時，不再顯示業務版「首頁」（避免兩個首頁）；其他角色不受影響
  if (allowedFeatures.has('consultHome') && (userPermissions.role === 'consult_manager_south' || userPermissions.role === 'consult_manager_north')) {
    const nh = $('navHome'); if (nh) nh.style.display = 'none';
  }
  // YoY 營收同期比（BI 報表）：併入角色功能權限表（key 'yoy'），由上方迴圈統一控管；伺服器端 /api/yoy 另有把關

  // Pipeline 月度變動：嵌入商機動態報表下方（仍以角色硬編，未列入勾選表）
  const role = userPermissions.role;
  const pdcSec = $('pdcSection');
  const canSeePDC = ['manager1','secretary','admin'].includes(role);
  if (pdcSec) pdcSec.style.display = canSeePDC ? '' : 'none';
}

let allContacts = [];
let allOpportunities = [];
let allKeyAccounts = [];      // [{ id, owner, company, createdAt, note }]
let contactsKaFilterMode = 'all'; // 'all' | 'ka' | 'non-ka'
let _kaCompanyIndex = null;   // normalizedName → companyId；admin 進入 KA 頁時預載，供 YoY 串流用
let currentViewId = null;

// ── 職能分類 ─────────────────────────────────────────────
const JOB_FUNCTION_CATEGORIES = [
  {
    key: 'management',
    label: '決策領導層',
    sublabel: 'Top Management',
    color: '#c0392b',
    bg: '#fce8e6',
    keywords: ['董事長','副董事長','總經理','副總','協理','總監','CEO','COO','CFO','CTO','CMO','VP','Vice President','President','Director','執行長','執行副總']
  },
  {
    key: 'operations',
    label: '營運與生產核心',
    sublabel: 'Production & Operations',
    color: '#e67e22',
    bg: '#fff3e0',
    keywords: ['廠長','生管','物管','資材','MC','課長','組長','班長','Supervisor','作業員','技術員','OP','Technician','生產','製造','倉管','物料','採購主管','廠務','現場']
  },
  {
    key: 'engineering',
    label: '研發與技術工程',
    sublabel: 'R&D & Engineering',
    color: '#1565c0',
    bg: '#e8f0fe',
    keywords: ['研發工程師','R&D','研發','製程工程師','製程','PE','設備工程師','設備','EE','工業工程師','工業工程','IE','產品經理','PM','Product Manager','軟體工程師','系統工程師','MIS','IT工程','架構師','開發工程師','韌體','硬體','機械工程師']
  },
  {
    key: 'quality',
    label: '品質控管體系',
    sublabel: 'Quality Assurance',
    color: '#1b7e34',
    bg: '#e6f4ea',
    keywords: ['品保','品管','IQC','IPQC','OQC','測試工程師','QA','QC','TE','品質','品控','稽核','驗證','認證','可靠度']
  },
  {
    key: 'admin',
    label: '行政與市場幕僚',
    sublabel: 'Administration & Sales',
    color: '#6a1b9a',
    bg: '#f3e5f5',
    keywords: ['業務','Sales','採購','Buyer','財務','會計','人力資源','HR','環安衛','ESH','行政','秘書','助理','公關','行銷','Marketing','法務','企劃','客服','業務專員','業務經理','業務副理']
  }
];

// 自動 Mapping 職稱到職能分類
function autoMapJobFunction(title) {
  if (!title) return '';
  const t = title.toLowerCase();
  for (const cat of JOB_FUNCTION_CATEGORIES) {
    if (cat.keywords.some(kw => t.includes(kw.toLowerCase()))) {
      return cat.key;
    }
  }
  return '';
}

// ── 系統選單資料 ─────────────────────────────────────────
const SYSTEMS = {
  '鼎新系統': ['Tiptop ERP', 'Workflow ERP', 'Smart ERP'],
  'SAP': ['SAP ECC', 'SAP Public Cloud', 'SAP Private Cloud', 'SAP OP S/4 HANA', 'SAP B1'],
  'Oracle': ['Fusion', 'EBS', 'NetSuite'],
  '文中': [],
  '正航': [],
  '自行開發': null,
  '其他': null
};

// ── 工具函式 ─────────────────────────────────────────────
function $(id) { return document.getElementById(id); }

function showToast(msg, duration = 2500) {
  const t = $('toast');
  t.textContent = msg;
  t.classList.add('show');
  clearTimeout(showToast._t);   // 連續呼叫時，前一個 toast 的計時器不能把後一個提早收掉
  showToast._t = setTimeout(() => t.classList.remove('show'), duration);
}

function getInitial(name) {
  if (!name) return '?';
  return name.charAt(0);
}

function avatarColor(name) {
  const colors = [
    ['#1a73e8','#34a853'], ['#ea4335','#fbbc04'],
    ['#9c27b0','#e91e63'], ['#00bcd4','#009688'],
    ['#ff5722','#ff9800'], ['#3f51b5','#2196f3']
  ];
  const idx = (name || '?').charCodeAt(0) % colors.length;
  return colors[idx];
}

// ── 頁面區塊切換 ─────────────────────────────────────────
let currentSection = null; // null = dashboard, 'contacts', 'visits'

// ── 色盤（與漏斗 gray/blue/orange/red 色系呼應）──────────
const PALETTE_3D = [
  '#2563eb','#e11d48','#d97706','#16a34a',
  '#7c3aed','#0891b2','#dc2626','#ca8a04',
  '#059669','#9333ea','#0284c7','#db2777',
  '#65a30d','#0d9488'
];

function hexDarken(hex, amt) {
  const r=parseInt(hex.slice(1,3),16), g=parseInt(hex.slice(3,5),16), b=parseInt(hex.slice(5,7),16);
  const f=1-amt;
  return `rgb(${~~(r*f)},${~~(g*f)},${~~(b*f)})`;
}
function hexLighten(hex, amt) {
  const r=parseInt(hex.slice(1,3),16), g=parseInt(hex.slice(3,5),16), b=parseInt(hex.slice(5,7),16);
  return `rgb(${~~Math.min(255,r+(255-r)*amt)},${~~Math.min(255,g+(255-g)*amt)},${~~Math.min(255,b+(255-b)*amt)})`;
}

// ── 3D 圓餅 SVG 生成 ──────────────────────────────────────
function build3DPieSVG(labels, data, palette) {
  const total = data.reduce((a,b)=>a+b,0);
  if (!total) return '';
  const W=270, cx=135, cy=80, Rx=100, Ry=38, depth=22;
  const H = cy + Ry + depth + 12;
  const font="-apple-system,BlinkMacSystemFont,'Microsoft JhengHei',sans-serif";
  const epx = a => cx + Rx*Math.cos(a);
  const epy = a => cy + Ry*Math.sin(a);

  let cum = -Math.PI/2;
  const slices = data.map((d,i) => {
    const s=cum, sw=(d/total)*Math.PI*2; cum+=sw;
    return { start:s, end:cum, mid:s+sw/2, d, i, c:palette[i%palette.length] };
  });

  let defs = `<defs><radialGradient id="topShine" cx="42%" cy="38%" r="55%">
    <stop offset="0%" stop-color="rgba(255,255,255,0.38)"/>
    <stop offset="100%" stop-color="rgba(255,255,255,0)"/>
  </radialGradient>`;

  let arcSvg='', radSvg='', topSvg='';

  // ① 弧牆（前半圓）
  slices.forEach(sl => {
    const cd=hexDarken(sl.c, 0.38);
    const steps=Math.max(4, Math.ceil(Math.abs(sl.end-sl.start)/(Math.PI/10)));
    for (let j=0;j<steps;j++) {
      const a1=sl.start+(sl.end-sl.start)*j/steps;
      const a2=sl.start+(sl.end-sl.start)*(j+1)/steps;
      const ma=(a1+a2)/2;
      if (Math.sin(ma) > -0.05) {
        const x1=epx(a1),y1=epy(a1),x2=epx(a2),y2=epy(a2);
        const op=(0.52+Math.max(0,Math.sin(ma))*0.36).toFixed(2);
        arcSvg+=`<path d="M${x1},${y1} L${x1},${y1+depth} L${x2},${y2+depth} L${x2},${y2} Z" fill="${cd}" opacity="${op}"/>`;
      }
    }
    // ② 徑向側面
    [sl.start, sl.end].forEach(a => {
      if (Math.sin(a) > -0.12) {
        const ax=epx(a),ay=epy(a);
        radSvg+=`<path d="M${cx},${cy} L${cx},${cy+depth} L${ax},${ay+depth} L${ax},${ay} Z" fill="${hexDarken(sl.c,0.44)}" opacity="0.72"/>`;
      }
    });
  });

  // ③ 頂面切片
  slices.forEach(sl => {
    const la=(sl.end-sl.start)>Math.PI?1:0;
    const x1=epx(sl.start),y1=epy(sl.start),x2=epx(sl.end),y2=epy(sl.end);
    const gId=`tg${sl.i}`;
    defs+=`<linearGradient id="${gId}" x1="0%" y1="0%" x2="85%" y2="100%">
      <stop offset="0%" stop-color="${hexLighten(sl.c,0.34)}"/>
      <stop offset="100%" stop-color="${sl.c}"/>
    </linearGradient>`;
    topSvg+=`<path d="M${cx},${cy} L${x1},${y1} A${Rx},${Ry} 0 ${la} 1 ${x2},${y2} Z"
      fill="url(#${gId})" stroke="rgba(255,255,255,0.55)" stroke-width="0.9"/>`;
  });

  // ④ 橢圓高光 + 邊框
  topSvg+=`<ellipse cx="${cx}" cy="${cy}" rx="${Rx}" ry="${Ry}" fill="url(#topShine)"/>
    <ellipse cx="${cx}" cy="${cy}" rx="${Rx}" ry="${Ry}" fill="none" stroke="rgba(255,255,255,0.28)" stroke-width="1.2"/>`;

  defs+='</defs>';
  return `<svg viewBox="0 0 ${W} ${H}" xmlns="http://www.w3.org/2000/svg"
    style="width:100%;display:block;filter:drop-shadow(0 5px 16px rgba(0,0,0,0.24))">
    ${defs}${arcSvg}${radSvg}${topSvg}</svg>`;
}

// 共用：建立圖例清單 HTML
function buildLegendHTML(labels, data, colors, unit = '家') {
  const total = data.reduce((a, b) => a + b, 0);
  return labels.map((label, i) => {
    const pct = total > 0 ? Math.round(data[i] / total * 100) : 0;
    return `<div class="chart-legend-row">
      <span class="chart-legend-dot" style="background:${colors[i]}"></span>
      <span class="chart-legend-label">${label}</span>
      <span class="chart-legend-count">${data[i]} ${unit}</span>
      <span class="chart-legend-pct">${pct}%</span>
    </div>`;
  }).join('');
}

function countOppStage(stage) {
  // 只統計商機記錄中的等級（不含名片的 opportunityStage 欄位）；KA 跨部門共享不計入
  return ownScopeOpps().filter(o => o.stage === stage).length;
}

// ── 生日提醒 ──────────────────────────────────────────────
async function loadBirthdayReminders() {
  const card = $('birthdayReminderCard');
  if (!card) return;
  try {
    const res = await fetch(`${API}/birthday-reminders?days=3`);
    if (!res.ok) { card.style.display = 'none'; return; }
    const list = await res.json();
    if (!list.length) { card.style.display = 'none'; return; }

    // 是否被本次 session 關閉過（當天）
    const dismissedKey = 'bdayDismissed_' + new Date().toISOString().slice(0,10);
    if (sessionStorage.getItem(dismissedKey)) { card.style.display = 'none'; return; }

    const dayLabel = d => d === 0 ? '🎉 今天' : d === 1 ? '明天' : `${d} 天後`;
    const urgency  = d => d === 0 ? 'bday-today' : d === 1 ? 'bday-tomorrow' : '';

    $('bdayList').innerHTML = list.map(p => `
      <div class="bday-item ${urgency(p.daysLeft)}">
        <div class="bday-item-left">
          <span class="bday-days ${urgency(p.daysLeft)}">${dayLabel(p.daysLeft)}</span>
          <div class="bday-name">${escapeHtml(p.name)}
            ${p.nameEn ? `<span class="bday-en">${escapeHtml(p.nameEn)}</span>` : ''}
          </div>
          <div class="bday-company">${escapeHtml(p.company)}${p.title ? ' · ' + escapeHtml(p.title) : ''}</div>
        </div>
        <div class="bday-item-right">
          <span class="bday-date">🎂 ${p.personalBirthday}</span>
          <span class="bday-owner">負責：${escapeHtml(p.ownerName)}</span>
        </div>
      </div>`).join('');

    card.style.display = '';

    const btn = $('bdayDismiss');
    if (btn) btn.onclick = () => {
      sessionStorage.setItem(dismissedKey, '1');
      card.style.display = 'none';
    };
  } catch(e) { console.warn('[birthday card]', e); }
}

// ── 殭屍商機：首頁警示卡 ──────────────────────────────────
async function loadZombieAlertCard() {
  const card = $('zombieAlertCard');
  if (!card) return;
  try {
    const res = await fetch(`${API}/zombie-opportunities`);
    if (!res.ok) { card.style.display = 'none'; return; }
    allZombieOpps = await res.json();
    if (!allZombieOpps.length) { card.style.display = 'none'; return; }

    const dismissedKey = 'zombieDismissed_' + new Date().toDateString();
    if (sessionStorage.getItem(dismissedKey)) { card.style.display = 'none'; return; }

    const danger = allZombieOpps.filter(z => z.severity === 'danger').length;
    const warn   = allZombieOpps.length - danger;
    const stageCount = { A:0, B:0, C:0 };
    allZombieOpps.forEach(z => { if (stageCount[z.stage] !== undefined) stageCount[z.stage]++; });

    $('zombieAlertSub').textContent = `共 ${allZombieOpps.length} 筆商機需要關注` +
      (danger ? `，其中 ${danger} 筆情況緊急` : '');

    $('zombieAlertChips').innerHTML = [
      stageCount.A ? `<span class="z-chip z-chip-a z-chip-danger">A 級 ${stageCount.A} 筆</span>` : '',
      stageCount.B ? `<span class="z-chip z-chip-b ${stageCount.B>0?'':''}">B 級 ${stageCount.B} 筆</span>` : '',
      stageCount.C ? `<span class="z-chip z-chip-c">C 級 ${stageCount.C} 筆</span>` : '',
    ].join('');

    card.style.display = '';

    $('zombieAlertGoto').onclick = () => showSection('targets');
    $('zombieAlertDismiss').onclick = () => {
      sessionStorage.setItem(dismissedKey, '1');
      card.style.display = 'none';
    };
  } catch { if (card) card.style.display = 'none'; }
}

// ── 殭屍商機：年度目標頁詳細區塊 ───────────────────────────
function renderZombieSection() {
  const sec  = $('zombieSection');
  const tbody = $('zombieTableBody');
  const cnt   = $('zombieSectionCount');
  if (!sec || !tbody) return;

  if (!allZombieOpps.length) { sec.style.display = 'none'; return; }
  sec.style.display = '';
  cnt.textContent = `${allZombieOpps.length} 筆`;

  const STAGE_COLOR = { A:'#c5221f', B:'#e37400', C:'#1a73e8', D:'#888' };
  const VISIT_TYPE_ICONS = { '親訪':'🤝','電話':'📞','視訊':'💻','Email':'📧','展覽':'🎪' };

  tbody.innerHTML = allZombieOpps.map(z => {
    const sevCls = z.severity === 'danger' ? 'z-sev-danger' : 'z-sev-warn';
    const sevLabel = z.severity === 'danger'
      ? '<span class="z-sev-badge z-sev-danger">🔴 緊急</span>'
      : '<span class="z-sev-badge z-sev-warn">🟡 警示</span>';
    const stageStyle = `color:${STAGE_COLOR[z.stage]||'#333'};font-weight:700`;
    const lastVisitTxt = z.lastVisit
      ? `${escapeHtml(z.lastVisit)}<br><small style="color:#aaa">${z.daysSinceAny} 天前</small>`
      : '<span style="color:#e74c3c">從未</span>';
    const reasonHtml = z.reasons.map(r => `<div class="z-reason-item">• ${escapeHtml(r)}</div>`).join('');
    return `<tr class="z-row ${sevCls}" data-id="${z.id}">
      <td>${sevLabel}</td>
      <td><strong>${escapeHtml(z.company||'-')}</strong></td>
      <td>${escapeHtml(z.contactName||'-')}</td>
      <td style="max-width:140px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap" title="${escapeHtml(z.product||'')}">${escapeHtml(z.product||'-')}</td>
      <td style="text-align:right">${z.amount?Number(z.amount).toLocaleString():'-'}</td>
      <td><span style="${stageStyle}">${escapeHtml(z.stage)}</span></td>
      <td style="white-space:nowrap">${lastVisitTxt}</td>
      <td class="z-reasons">${reasonHtml}</td>
      <td>${escapeHtml(z.ownerName||z.owner)}</td>
    </tr>`;
  }).join('');

  // 收合按鈕
  const colBtn = $('zombieCollapseBtn');
  if (colBtn) {
    colBtn.onclick = () => {
      const body = $('zombieSectionBody');
      const collapsed = body.style.display === 'none';
      body.style.display = collapsed ? '' : 'none';
      colBtn.textContent = collapsed ? '▲' : '▼';
    };
  }
}

// 屬於自己範圍的名片：排除純因 KA 跨部門共享才看得到的（_kaOnly）。
// 公司數／名片數是「個人管理個人的」統計，只算自己的，不混入別人的 KA 名片。
function ownScopeContacts() {
  return allContacts.filter(c => !c._kaOnly);
}

function updateStatCards() {
  const mine = ownScopeContacts();
  const uniqueCompanies = new Set(mine.map(c => c.company).filter(Boolean)).size;
  $('statCompanies').textContent = uniqueCompanies;
  $('statContacts').textContent  = mine.length;
  $('statCommit').textContent    = countOppStage('A');
  $('statUpside').textContent    = countOppStage('B');
  $('statPipeline').textContent  = countOppStage('C');
}

function renderDashboardCharts() {
  // ── 產業圓餅圖（以公司為單位，同公司只算一次）──
  // 先建立每家公司的代表聯絡人（主要聯繫人優先，否則取第一筆）
  const companyRepMap = new Map();
  ownScopeContacts().forEach(c => {
    const key = (c.company || '').trim();
    if (!key) {
      // 無公司名稱：個人各自計入
      companyRepMap.set('__individual__' + c.id, c);
    } else if (!companyRepMap.has(key) || c.isPrimary) {
      companyRepMap.set(key, c);
    }
  });
  const industryMap = {};
  companyRepMap.forEach(c => {
    const ind = c.industry || '未分類';
    industryMap[ind] = (industryMap[ind] || 0) + 1;
  });
  // 依數量排序（多的在前）
  const iSorted = Object.entries(industryMap).sort((a, b) => b[1] - a[1]);
  const iLabels  = iSorted.map(e => e[0]);
  const iData    = iSorted.map(e => e[1]);
  const iColors = iLabels.map((_, i) => PALETTE_3D[i % PALETTE_3D.length]);

  const iEmpty  = $('industryChartEmpty');
  const iChart  = $('industryChart3D');
  const iLegend = $('industryLegend');
  if (iLabels.length === 0) {
    iChart.innerHTML = '';
    iEmpty.classList.add('visible');
    iLegend.innerHTML = '';
  } else {
    iEmpty.classList.remove('visible');
    iChart.innerHTML = build3DPieSVG(iLabels, iData, iColors);
    iLegend.innerHTML = buildLegendHTML(iLabels, iData, iColors, '家公司');
  }

  // ── 商機漏斗 SVG 3D（D頂→A底）──
  const OPP_FUNNEL = [
    { key:'D', name:'靜止中',   base:'#8d8d8d', light:'#c8c8c8', dark:'#4a4a4a', rim:'#b0b0b0' },
    { key:'C', name:'Pipeline', base:'#1a73e8', light:'#6ab0ff', dark:'#0a3d8f', rim:'#4d9fff' },
    { key:'B', name:'Upside',   base:'#f57c00', light:'#ffb74d', dark:'#8f3e00', rim:'#ffa040' },
    { key:'A', name:'Commit',   base:'#d32f2f', light:'#ff6b6b', dark:'#7f0000', rim:'#f05050' },
  ];
  // 商機漏斗來源：只使用實際商機記錄（與商機推進進度一致）；
  // 排除他人的 KA 共享商機，否則會與同頁「商機推進進度」的口徑不一致
  const oppMap = {};
  ownScopeOpps().forEach(o => {
    if (o.stage) oppMap[o.stage] = (oppMap[o.stage] || 0) + 1;
  });
  const oppTotal = OPP_FUNNEL.reduce((s, st) => s + (oppMap[st.key] || 0), 0);

  const oEmpty  = $('opportunityChartEmpty');
  const oFunnel = $('opportunityFunnel');

  if (oppTotal === 0) {
    oFunnel.innerHTML = '';
    oEmpty.classList.add('visible');
  } else {
    oEmpty.classList.remove('visible');

    const W = 380, H = 360, cx = W / 2;
    const f  = "-apple-system,BlinkMacSystemFont,'Microsoft JhengHei',sans-serif";
    const ryF = 0.19; // 橢圓扁率（模擬透視）

    // 各邊界的 y 座標與半寬（加寬後等比放大）
    const bounds = [
      { y: 6,   hw: 168 },
      { y: 96,  hw: 124 },
      { y: 186, hw: 84  },
      { y: 276, hw: 48  },
      { y: 350, hw: 22  },
    ];

    let defs = '<defs>';
    // 共用垂直高光漸層
    defs += `<linearGradient id="shineV" x1="0%" y1="0%" x2="0%" y2="100%">
      <stop offset="0%" stop-color="white" stop-opacity="0.22"/>
      <stop offset="55%" stop-color="white" stop-opacity="0.04"/>
      <stop offset="100%" stop-color="white" stop-opacity="0"/>
    </linearGradient>`;
    // 文字陰影 filter（讓白字在淺色區段也清晰）
    defs += `<filter id="txtShadow" x="-20%" y="-20%" width="140%" height="140%">
      <feDropShadow dx="0" dy="1" stdDeviation="2" flood-color="rgba(0,0,0,0.65)"/>
    </filter>`;

    let fills = '', rims = '', shines = '', labels = '';

    OPP_FUNNEL.forEach((s, i) => {
      const b0 = bounds[i], b1 = bounds[i + 1];
      const ry0 = b0.hw * ryF, ry1 = b1.hw * ryF;
      const midY = (b0.y + b1.y) / 2 + 2;
      const count = oppMap[s.key] || 0;
      const pct   = Math.round(count / oppTotal * 100);
      const op    = count === 0 ? 0.38 : 1;
      const gId   = `hg${s.key}`;

      // 水平漸層：左暗→中亮→右暗（製造圓柱感）
      defs += `<linearGradient id="${gId}" x1="0%" y1="0%" x2="100%" y2="0%">
        <stop offset="0%"   stop-color="${s.dark}"/>
        <stop offset="28%"  stop-color="${s.base}"/>
        <stop offset="52%"  stop-color="${s.light}"/>
        <stop offset="75%"  stop-color="${s.base}"/>
        <stop offset="100%" stop-color="${s.dark}"/>
      </linearGradient>`;

      // ① 梯形主體
      fills += `<polygon opacity="${op}"
        points="${cx-b0.hw},${b0.y} ${cx+b0.hw},${b0.y} ${cx+b1.hw},${b1.y} ${cx-b1.hw},${b1.y}"
        fill="url(#${gId})"/>`;

      // ② 高光覆蓋（頂部反光條）
      shines += `<polygon opacity="${op * 0.9}"
        points="${cx-b0.hw},${b0.y} ${cx+b0.hw},${b0.y} ${cx+b1.hw},${b1.y} ${cx-b1.hw},${b1.y}"
        fill="url(#shineV)"/>`;

      // ③ 頂部橢圓環（模擬開口深度）— 在所有梯形之後畫
      rims += `
        <ellipse cx="${cx}" cy="${b0.y}" rx="${b0.hw}" ry="${ry0}"
          fill="${s.dark}" opacity="${op * 0.55}"/>
        <ellipse cx="${cx}" cy="${b0.y}" rx="${b0.hw * 0.72}" ry="${ry0 * 0.72}"
          fill="${s.light}" opacity="${op * 0.35}"/>
        <ellipse cx="${cx}" cy="${b0.y}" rx="${b0.hw}" ry="${ry0}"
          fill="none" stroke="${s.rim}" stroke-width="1.2" opacity="${op * 0.7}"/>`;

      // ④ 文字標籤（套用 SVG filter 陰影，白字在各顏色段皆清晰）
      labels += `
        <text x="${cx}" y="${midY - 8}" text-anchor="middle" opacity="${op}"
          fill="white" font-size="19" font-weight="bold" font-family="${f}"
          filter="url(#txtShadow)">${count} 家</text>
        <text x="${cx}" y="${midY + 14}" text-anchor="middle" opacity="${op}"
          fill="white" font-size="13" font-family="${f}"
          filter="url(#txtShadow)">${s.key}｜${s.name}　${pct}%</text>`;
    });

    // 底部橢圓封口
    const bLast = bounds[bounds.length - 1];
    rims += `<ellipse cx="${cx}" cy="${bLast.y}" rx="${bLast.hw}" ry="${bLast.hw * ryF}"
      fill="rgba(0,0,0,0.4)"/>`;

    defs += '</defs>';
    oFunnel.innerHTML = `<svg viewBox="0 0 ${W} ${H}" xmlns="http://www.w3.org/2000/svg"
      style="width:100%;display:block;max-height:400px;filter:drop-shadow(0 6px 18px rgba(0,0,0,0.28))">
      ${defs}${fills}${shines}${rims}${labels}
    </svg>`;
  }

  // ── 首頁商機推進進度摘要 ──
  const DASH_STAGES = [
    { key:'D', name:'D｜靜止中',   cls:'dpc-d' },
    { key:'C', name:'C｜Pipeline', cls:'dpc-c' },
    { key:'B', name:'B｜Upside',   cls:'dpc-b' },
    { key:'A', name:'A｜Commit',   cls:'dpc-a' },
  ];
  const pipelineCols = $('dashPipelineCols');
  if (pipelineCols) {
    pipelineCols.innerHTML = '';
    DASH_STAGES.forEach(({ key, name, cls }) => {
      const stageOpps = ownScopeOpps().filter(o => o.stage === key);
      const total = stageOpps.reduce((s, o) => s + (parseFloat(o.amount) || 0), 0);
      const col = document.createElement('div');
      col.className = `dash-pipeline-col ${cls}`;
      col.innerHTML = `
        <div class="dash-pipeline-col-name">${name}</div>
        <div class="dash-pipeline-col-count">${stageOpps.length}</div>
        <div class="dash-pipeline-col-label">筆商機</div>
        <div class="dash-pipeline-col-amt">$ ${total.toLocaleString()} K</div>`;
      col.addEventListener('click', () => showSection('pipeline'));
      pipelineCols.appendChild(col);
    });
  }
}

function getWonContactIds() {
  const ids = new Set(allOpportunities.filter(o => o.stage === 'Won').map(o => o.contactId));
  // 以公司為單位：同公司任一人設為 customer，整公司都算
  const customerCompanies = new Set(
    allContacts.filter(c => c.customerType === 'customer' && c.company).map(c => c.company)
  );
  allContacts.forEach(c => {
    if (c.customerType === 'customer' || (c.company && customerCompanies.has(c.company))) {
      ids.add(c.id);
    }
  });
  return ids;
}

function setActiveNav(section) {
  ['navHome','navManagerHome','navMarketingHome','navConsultHome','navProspects','navContacts','navCompanyMaster','navKeyAccount','navVisits','navTargets','navPipeline','navForecast','navLostOpp','navExecDash','navYoy','navCampaigns','navLeads','navQuotations','navPipelineReport','navBizAnalysis','navErpMa','navSapMa','navReceivables','navTransfer'].forEach(id => { const el=$(id); if(el) el.classList.remove('active'); });
  const map = { null:'navHome', managerHome:'navManagerHome', marketingHome:'navMarketingHome', consultHome:'navConsultHome', prospects:'navProspects', contacts:'navContacts', companyMaster:'navCompanyMaster', keyAccount:'navKeyAccount', visits:'navVisits', targets:'navTargets', pipeline:'navPipeline', forecast:'navForecast', lostOpp:'navLostOpp', execDash:'navExecDash', yoy:'navYoy', campaigns:'navCampaigns', leads:'navLeads', quotations:'navQuotations', pipelineReport:'navPipelineReport', bizAnalysis:'navBizAnalysis', 'erp-ma':'navErpMa', 'sap-ma':'navSapMa', receivables:'navReceivables', transfer:'navTransfer' };
  const el = $(map[section]);
  if (el) el.classList.add('active');
  const titles = { null:'首頁', managerHome:'主管首頁', marketingHome:'行銷首頁', consultHome:'顧問首頁', prospects:'潛在客戶', contacts:'我的客戶', companyMaster:'企業主檔', keyAccount:'Key Account', visits:'業務日報', targets:'業務年度目標', pipeline:'商機推進進度', forecast:'銷售預測報表', lostOpp:'流失商機分析', execDash:'管理儀表板', yoy:'YoY 營收同期比', campaigns:'行銷活動', leads:'Lead 管理', quotations:'報價單管理', pipelineReport:'商機動態報表', bizAnalysis:'商機分析', 'erp-ma':'ERP MA 合約管理', 'sap-ma':'SAP License MA 管理', receivables:'應收帳款逾期', transfer:'責任業務名單移轉' };
  $('topbarTitle').textContent = titles[section] ?? '首頁';
  if (section === 'erp-ma' || section === 'sap-ma') {
    $('subMenuContract').classList.add('open');
    $('navContractGroup').querySelector('.nav-arrow').classList.add('open');
  }
  if (section === 'receivables') {
    $('subMenuAccounting').classList.add('open');
    $('navAccountingGroup').querySelector('.nav-arrow').classList.add('open');
  }
  if (window.NavGroups) window.NavGroups.onActive();   // 側欄分組：展開所在組並移動滑動膠囊
}

function showDashboard() {
  currentSection = null;
  localStorage.setItem('lastSection', 'dashboard');
  $('dashboardView').style.display = '';
  // 把所有 section view 全部隱藏
  ['prospectsView','contactsView','companyMasterView','keyAccountView','visitsView','targetsView','pipelineView',
   'forecastView','lostOppView','execDashView','yoyView','managerHomeView','marketingHomeView','consultHomeView','campaignsView','leadsView',
   'quotationsView','pipelineReportView','bizAnalysisView','erpMaView','sapMaView',
   'receivablesView','transferView'].forEach(id => {
    const el = $(id); if (el) el.style.display = 'none';
  });
  $('prospectsToolbar').style.display = 'none';
  $('contactsToolbar').style.display  = 'none';
  $('visitsToolbar').style.display    = 'none';
  if (window.ITTSSecCust) window.ITTSSecCust.setActive(false);
  setActiveNav(null);
  _maSection(null);
  updateStatCards();
  Promise.all([loadOpportunities(), loadTargets(), loadQuarterRatios(), loadOprRange(), loadUserQuarterRatios(), loadMonthlyBudget(), loadUserBu(), loadPureSupervisors()]).then(() => {
    renderDashboardCharts();
    updateTargetCard();
    renderMonthBudgetCard();
    _revealIn(document.querySelectorAll('#dashboardView > div'));
  });
  loadBirthdayReminders();
  loadZombieAlertCard();
  _cardTasksRefresh();
}
// 待補名片待辦：回到任何首頁／補完名片後重新查（失敗靜默）
function _cardTasksRefresh() { try { if (window.ITTSCardTasks) window.ITTSCardTasks.refreshSoon(); } catch (_) { /* ignore */ } }

// 唯讀掛名主管（pureSupervisor）名單：供 dashboard/execDash 各彙總統一排除鏡射記錄
function _isPureSup(u) { return !!(window._pureSupervisorSet && window._pureSupervisorSet.has(u)); }
async function loadPureSupervisors() {
  try {
    const r = await fetch('/api/pure-supervisors', { credentials: 'include' });
    window._pureSupervisorSet = new Set(r.ok ? await r.json() : []);
  } catch { window._pureSupervisorSet = new Set(); }
}

// ── UI 手感 helper（只加動畫、沿用既有色系；漸進增強）──
function _prefersReduce() { return matchMedia('(prefers-reduced-motion: reduce)').matches; }
function _revealIn(els) {
  els = [...els].filter(el => el && el.offsetParent !== null);   // 只動可見的
  if (!els.length || _prefersReduce()) return;
  els.forEach(el => el.classList.add('reveal-init'));
  requestAnimationFrame(() => els.forEach((el, i) => setTimeout(() => el.classList.add('reveal-in'), i * 55)));
}
function _countUp(el, to, opts) {
  if (!el) return;
  opts = opts || {};
  const suffix = opts.suffix || '', dur = opts.dur || 850;
  const fmt = opts.fmt || (n => Math.round(n).toLocaleString());
  to = Number(to) || 0;
  el.dataset.to = String(to);   // 終值（玻璃首頁 glass-dash.js 讀這個，動畫途中 textContent 是中間值）
  if (_prefersReduce()) { el.textContent = fmt(to) + suffix; return; }
  const start = performance.now();
  (function tick(now) {
    const t = Math.min(1, (now - start) / dur);
    el.textContent = fmt(to * (1 - Math.pow(1 - t, 3))) + suffix;
    if (t < 1) requestAnimationFrame(tick);
  })(start);
}

// 文件仍在解析（script 尚未全部執行）時，把 fn 延後到 DOMContentLoaded；期間若已切到別區段就放棄。
function _whenScriptsReady(section, fn) {
  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', () => { if (currentSection === section) fn(); }, { once: true });
  } else {
    fn();
  }
}
// 已下架的區段（Call-in Pass 已移除）：上次停在這裡的人 F5／登入後回首頁，不能落到全空白頁。函式宣告會被提升，解析期的 restoreLastSection 也能用
function _savedSection() {
  let last = null;
  try { last = localStorage.getItem('lastSection'); } catch (e) { /* 無痕等 */ }
  if (last === 'callin') { try { localStorage.removeItem('lastSection'); } catch (e) { /* ignore */ } return null; }
  return last;
}
function showSection(section) {
  currentSection = section;
  localStorage.setItem('lastSection', section);
  $('dashboardView').style.display    = 'none';
  $('prospectsView').style.display    = section === 'prospects'   ? '' : 'none';
  $('contactsView').style.display     = section === 'contacts'    ? '' : 'none';
  if ($('companyMasterView')) $('companyMasterView').style.display = section === 'companyMaster' ? '' : 'none';
  if ($('keyAccountView')) $('keyAccountView').style.display = section === 'keyAccount' ? '' : 'none';
  $('visitsView').style.display       = section === 'visits'      ? '' : 'none';
  $('targetsView').style.display      = section === 'targets'     ? '' : 'none';
  $('pipelineView').style.display     = section === 'pipeline'    ? '' : 'none';
  $('forecastView').style.display     = section === 'forecast'    ? '' : 'none';
  $('execDashView').style.display     = section === 'execDash'    ? '' : 'none';
  if ($('yoyView')) $('yoyView').style.display = section === 'yoy' ? '' : 'none';
  $('managerHomeView').style.display  = section === 'managerHome' ? '' : 'none';
  if ($('marketingHomeView')) $('marketingHomeView').style.display = section === 'marketingHome' ? '' : 'none';
  if ($('consultHomeView')) $('consultHomeView').style.display = section === 'consultHome' ? '' : 'none';
  $('campaignsView').style.display    = section === 'campaigns'   ? '' : 'none';
  $('leadsView').style.display        = section === 'leads'       ? '' : 'none';
  $('lostOppView').style.display          = section === 'lostOpp'        ? '' : 'none';
  $('quotationsView').style.display       = section === 'quotations'     ? '' : 'none';
  $('pipelineReportView').style.display        = section === 'pipelineReport'      ? '' : 'none';
  if ($('bizAnalysisView')) $('bizAnalysisView').style.display = section === 'bizAnalysis' ? '' : 'none';
  $('erpMaView').style.display        = section === 'erp-ma'      ? '' : 'none';
  $('sapMaView').style.display        = section === 'sap-ma'      ? '' : 'none';
  $('receivablesView').style.display  = section === 'receivables' ? '' : 'none';
  $('transferView').style.display     = section === 'transfer'    ? '' : 'none';
  $('prospectsToolbar').style.display = section === 'prospects' ? 'flex' : 'none';
  $('contactsToolbar').style.display  = section === 'contacts'  ? 'flex' : 'none';
  $('visitsToolbar').style.display    = section === 'visits'    ? 'flex' : 'none';
  setActiveNav(section);
  if (section === 'prospects')   { loadContacts(); loadGroups(); }
  if (section === 'contacts')    { loadContacts(); loadGroups(); loadKeyAccounts(); }
  if (section === 'keyAccount')  loadKeyAccountView();
  if (section === 'companyMaster') loadCompanyMasterView();
  if (section === 'visits')      { loadVisits(); if (allContacts.length === 0) loadContacts(); }
  if (section === 'targets')     loadTargetsView();
  if (section === 'pipeline')    loadPipelineView();
  if (section === 'forecast')    loadForecastView();
  if (section === 'execDash')    loadExecDash();
  if (section === 'yoy')         loadYoyView();
  if (section === 'managerHome') { loadManagerHome(); _cardTasksRefresh(); }
  // 後載 script（role-homes.js／quote.js）定義的 loader：app.js 解析期的 restoreLastSection（F5 還原）時尚未存在，
  // 文件仍在載入就延後到 DOMContentLoaded（此時 classic script 都已執行完）再呼叫；其餘時機行為不變。
  if (section === 'marketingHome') _whenScriptsReady(section, () => { if (window.RoleHomes) { window.RoleHomes.loadMarketing(); _cardTasksRefresh(); } });
  if (section === 'consultHome') _whenScriptsReady(section, () => { if (window.RoleHomes) window.RoleHomes.loadConsult(); });
  if (section === 'campaigns')   loadCampaignsView();
  if (section === 'leads')       loadLeadsView();
  if (section === 'lostOpp')         loadLostOppView();
  if (section === 'quotations')      _whenScriptsReady(section, () => loadQuotationsView());
  if (section === 'pipelineReport')      { loadPipelineReport(); if ($('pdcSection') && $('pdcSection').style.display !== 'none') loadPipelineDateChange(); }
  if (section === 'bizAnalysis')         loadBizAnalysisView();
  if (section === 'erp-ma')      loadErpMaView();
  if (section === 'sap-ma')      loadSapMaView();
  if (section === 'receivables') loadReceivablesView();
  if (section === 'transfer')    loadTransferView();
  // 秘書唯讀客戶視圖（secretary-customers.js，後載 script；後端 SECRETARY_CUSTOMERS 關閉或非秘書時 show() 會退回首頁）
  if (window.ITTSSecCust) window.ITTSSecCust.setActive(false);
  if (section === 'secretaryCustomers') _whenScriptsReady(section, () => { if (window.ITTSSecCust) window.ITTSSecCust.show(); else showDashboard(); });
  _maSection(section);
}
// MA／License 到期管理與 Service MA 區段（ma-tasks.js 啟用後才動態建立 view 與側欄項；未啟用時什麼都不做）
function _maSection(section) { try { if (window.ITTSMaTasks) window.ITTSMaTasks.onSection(section); } catch (_) { /* ignore */ } }

// ════════════════════════════════════════════════════════════
// 🏢 企業主檔（使用者端，依權限只看自己客戶）
// ════════════════════════════════════════════════════════════
let _cmData = [];
let _cmFilter = '';
let _cmIndustryFilter = '';   // '' = 全部；'__none__' = 未分類；其餘 = 指定產業
let _cmRespOn = false;         // 後端是否帶了責任業務欄位（COMPANY_CARD_TASKS=off 時沒有）
const _cmSel = new Set();      // 批次指定：勾選的公司 id
let _cmVisibleIds = [];        // 目前列表（含篩選）顯示的公司 id，供「全選」
function cmCanAssign() { return !!(_cmRespOn && window.ITTSCardTasks && window.ITTSCardTasks.canAssign(userPermissions.role)); }
// 責任業務欄：名稱＋BU，後面接狀態標記（待補名片／業務已回報／帳號停用）；有權限者多一個 ✎ 編輯鈕
function cmRespCell(c) {
  const disp = c.responsibleSalesDisplay || [];
  let h = disp.map(u => {
    const st = (c.responsibleStatus || {})[u.username];
    const mark = st === 'pending' ? '<span class="cct-badge cct-badge-pending">待補名片</span>'
      : st === 'dismissed' ? '<span class="cct-badge cct-badge-dismissed">業務已回報</span>'
      : st === 'inactive' ? '<span class="cct-badge cct-badge-off">帳號停用</span>' : '';
    return `<span class="cct-resp-chip">${escapeHtml(u.label)}${(u.bu && u.bu.length) ? `<small>${escapeHtml(u.bu.join('/'))}</small>` : ''}${mark}</span>`;
  }).join('');
  if (!disp.length) h = '<span class="cm-label">-</span>';
  if (cmCanAssign()) h += ` <button type="button" class="cct-resp-edit" data-id="${escapeHtml(c.id)}" aria-label="設定「${escapeHtml(c.name)}」的責任業務" title="設定責任業務">✎</button>`;
  return h;
}
function cmUpdateBatchBar() {
  const bar = $('cmBatchBar');
  if (!bar) return;
  bar.hidden = !cmCanAssign();
  const n = _cmSel.size;
  const cnt = $('cmBatchCount'); if (cnt) cnt.textContent = '已選 ' + n + ' 家';
  const b = $('cmBatchBtn'); if (b) b.disabled = n === 0;
  const all = $('cmSelAll');
  if (all) all.checked = _cmVisibleIds.length > 0 && _cmVisibleIds.every(id => _cmSel.has(id));
}
// 填充使用者端企業主檔的「產業」篩選下拉（含各產業家數 + 未分類）
function cmPopulateIndustryFilter() {
  const sel = $('cmIndustryFilter');
  if (!sel) return;
  const counts = {}; let none = 0;
  (_cmData || []).forEach(c => { const i = (c.industry || '').trim(); if (i) counts[i] = (counts[i] || 0) + 1; else none++; });
  const cats = (_industryList || []).slice();
  Object.keys(counts).forEach(k => { if (!cats.includes(k)) cats.push(k); });
  cats.sort((a, b) => a.localeCompare(b, 'zh-TW'));
  let html = `<option value="">🏷️ 全部產業（${_cmData.length}）</option>`;
  cats.forEach(n => { html += `<option value="${escapeHtml(n)}">${escapeHtml(n)}（${counts[n] || 0}）</option>`; });
  if (none) html += `<option value="__none__">（未分類）（${none}）</option>`;
  sel.innerHTML = html;
  sel.value = _cmIndustryFilter || '';
}
const CM_STAGE_LABEL = { D:'D 靜止', C:'C Pipeline', B:'B Upside', A:'A Commit', Won:'🏆 Won' };
const CM_EMP_LABEL = { active:'在職', pending:'❓待確認', resigned:'🚫已離職' };
function cmFmtCap(n) {
  const num = parseInt(n);
  if (!num || isNaN(num)) return '—';
  if (num >= 100000000) return 'NT$ ' + (num / 100000000).toFixed(1) + ' 億';
  if (num >= 10000) return 'NT$ ' + Math.round(num / 10000) + ' 萬';
  return 'NT$ ' + num.toLocaleString();
}

async function loadCompanyMasterView() {
  const wrap = $('cmDetailWrap'), listWrap = $('cmListWrap');
  if (wrap) { wrap.style.display = 'none'; wrap.innerHTML = ''; }
  if (listWrap) listWrap.style.display = '';
  const tools = $('cmAdminTools');
  if (tools) tools.style.display = cmCanManage() ? 'inline-flex' : 'none';
  const actTh = $('cmActionTh');
  if (actTh) actTh.style.display = cmCanManage() ? '' : 'none';
  const hint = $('cmHint');
  if (hint) hint.textContent = cmCanManage()
    ? '顯示全部企業主檔（含尚無名片的公司，例如剛匯入者）。點任一列查看該公司彙整。'
    : '只顯示你（及轄下業務）名下客戶所屬的公司。點任一列查看該公司彙整。';
  const tbody = $('cmTbody');
  if (tbody) tbody.innerHTML = '<tr><td colspan="5" style="text-align:center;color:#9ca3af;padding:28px">載入中…</td></tr>';
  try {
    if (cmCanManage() && !_industryList.length) { try { await loadIndustryOptions(); } catch {} }
    const r = await fetch(`${API}/companies`);
    if (!r.ok) throw new Error('載入失敗 (' + r.status + ')');
    _cmData = await r.json();
    _cmRespOn = _cmData.length > 0 && Array.isArray(_cmData[0].responsibleSalesDisplay);
    _cmSel.clear();
    cmPopulateIndustryFilter();
    renderCompanyMasterList();
    if (window.ITTSCompanyDups && cmCanManage()) window.ITTSCompanyDups.mount();   // 疑似重複主檔（行銷／管理員）
    if (window.ITTSCompanyTa) window.ITTSCompanyTa.mount();   // 篩選 TA（EDM 名單）
  } catch (e) {
    if (tbody) tbody.innerHTML = `<tr><td colspan="5" style="text-align:center;color:#e74c3c;padding:28px">${escapeHtml(e.message)}</td></tr>`;
  }
}

function renderCompanyMasterList() {
  const tbody = $('cmTbody'), countEl = $('cmCount');
  const kw = _cmFilter.toLowerCase();
  const indF = _cmIndustryFilter;
  const list = (_cmData || []).filter(c => {
    const kwOk = !kw || (c.name || '').toLowerCase().includes(kw) || (c.taxId || '').includes(kw);
    if (!kwOk) return false;
    if (!indF) return true;
    const ind = (c.industry || '').trim();
    return indF === '__none__' ? !ind : ind === indF;
  });
  const hasFilter = !!(kw || indF);
  if (countEl) countEl.textContent = `共 ${_cmData.length} 家` + (hasFilter ? `（顯示 ${list.length}）` : '');
  if (!tbody) return;
  const canManage = cmCanManage();
  const respTh = $('cmRespTh'); if (respTh) respTh.hidden = !_cmRespOn;
  const owTog = document.querySelector('.cct-import-ow'); if (owTog) owTog.hidden = !_cmRespOn;
  const colspan = 7 + (canManage ? 1 : 0) + (_cmRespOn ? 1 : 0);
  _cmVisibleIds = list.map(c => c.id);
  if (!list.length) {
    tbody.innerHTML = `<tr><td colspan="${colspan}" class="cm-empty">${hasFilter ? '查無符合' : '目前沒有可顯示的客戶公司'}</td></tr>`;
    cmUpdateBatchBar();
    return;
  }
  const canAssign = cmCanAssign();
  const rowHtml = (c, isNew) => `
    <tr class="cm-row" data-id="${escapeHtml(c.id)}"${isNew ? ' style="background:rgba(59,130,246,0.07)"' : ''}>
      <td>${canAssign ? `<input type="checkbox" class="cm-sel" data-id="${escapeHtml(c.id)}" aria-label="選取「${escapeHtml(c.name)}」"${_cmSel.has(c.id) ? ' checked' : ''}> ` : ''}<strong>${escapeHtml(c.name)}</strong>${c.foreign ? ' <span class="cm-foreign" title="境外公司（無統編）">境外</span>' : ''}${isNew ? ' <span style="display:inline-block;background:#dbeafe;color:#1d4ed8;border-radius:4px;font-size:10px;padding:1px 5px;vertical-align:middle">新匯入</span>' : ''} <span class="cm-label">›</span></td>
      <td>${c.taxId ? escapeHtml(c.taxId) : '<span class="cm-label">無</span>'}</td>
      <td>${c.contactCount || 0}</td>
      <td>${(c.owners && c.owners.length) ? `<span style="font-size:12px">${c.owners.map(escapeHtml).join('、')}</span>` : '<span class="cm-label">-</span>'}</td>
      ${_cmRespOn ? `<td class="cct-resp-td">${cmRespCell(c)}</td>` : ''}
      <td>${cmFmtCap(c.capital)}</td>
      <td>${cmIndustryCell(c)}</td>
      <td>${cmRegionCell(c)}</td>
      ${canManage ? `<td><button class="cm-del" data-id="${escapeHtml(c.id)}" data-name="${escapeHtml(c.name)}" style="background:#fde2e2;color:#b91c1c;border:none;border-radius:6px;font-size:12px;padding:4px 8px;cursor:pointer">🗑️</button></td>` : ''}
    </tr>`;
  const groupHeader = (icon, text, n, bg) => `<tr class="cm-group-hd"><td colspan="${colspan}" style="background:${bg};font-weight:700;font-size:13px;padding:8px 10px">${icon} ${text} · ${n} 家</td></tr>`;
  // 區隔：新匯入（尚無真實名片）排上方、歷史資料（已有名片）排下方
  const newImports = list.filter(c => c.isNewImport).sort((a, b) => (b.createdAt || '').localeCompare(a.createdAt || ''));
  const historical = list.filter(c => !c.isNewImport);
  let html = '';
  if (newImports.length) {
    html += groupHeader('🆕', '新匯入（待補名片 / 待分配）', newImports.length, 'rgba(37,99,235,0.13)');
    html += newImports.map(c => rowHtml(c, true)).join('');
  }
  if (historical.length) {
    html += groupHeader('📚', '歷史資料（已有名片）', historical.length, 'rgba(100,116,139,0.12)');
    html += historical.map(c => rowHtml(c, false)).join('');
  }
  tbody.innerHTML = html;
  tbody.querySelectorAll('.cm-row').forEach(tr =>
    tr.addEventListener('click', () => openCompanyMasterDetail(tr.dataset.id)));
  // 責任業務：✎ 編輯（不觸發開明細）、勾選批次指定
  tbody.querySelectorAll('.cct-resp-edit').forEach(b => b.addEventListener('click', e => {
    e.stopPropagation();
    const comp = _cmData.find(x => x.id === b.dataset.id);
    if (!comp || !window.ITTSCardTasks) return;
    window.ITTSCardTasks.openCompanyPicker(comp, resp => { Object.assign(comp, resp); renderCompanyMasterList(); });
  }));
  tbody.querySelectorAll('.cm-sel').forEach(cb => {
    cb.addEventListener('click', e => e.stopPropagation());
    cb.addEventListener('change', () => { if (cb.checked) _cmSel.add(cb.dataset.id); else _cmSel.delete(cb.dataset.id); cmUpdateBatchBar(); });
  });
  cmUpdateBatchBar();
  // 刪除主檔（admin/行銷；阻止冒泡，不觸發開明細）
  tbody.querySelectorAll('.cm-del').forEach(btn => {
    btn.addEventListener('click', async e => {
      e.stopPropagation();
      const id = btn.dataset.id, name = btn.dataset.name || '';
      if (!confirm(`確定刪除企業主檔「${name}」？\n\n・底下若還有「真實名片」會被擋下\n・若只有客戶池「待補名片」會一併移除\n此動作無法復原。`)) return;
      btn.disabled = true;
      try {
        const r = await fetch(`${API}/companies/${encodeURIComponent(id)}`, { method: 'DELETE' });
        const d = await r.json().catch(() => ({}));
        if (!r.ok) throw new Error(d.error || '刪除失敗');
        if (typeof showToast === 'function') showToast(`🗑️ 已刪除「${name}」` + (d.placeholderRemoved ? `（連帶待補名片 ${d.placeholderRemoved} 張）` : ''));
        loadCompanyMasterView();
      } catch (err) { alert('❌ ' + err.message); btn.disabled = false; }
    });
  });
  // 產業下拉：admin/行銷 可直接選取即存
  tbody.querySelectorAll('.cm-reg-inp').forEach(inp => {
    inp.addEventListener('click', e => e.stopPropagation());
    inp.addEventListener('change', async () => {
      const comp = _cmData.find(x => x.id === inp.dataset.id); if (!comp) return;
      const region = inp.value.trim();
      try {
        const r = await fetch(`${API}/companies/${encodeURIComponent(comp.id)}/set-region`, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ region }) });
        if (!r.ok) throw new Error('儲存失敗 (' + r.status + ')');
        comp.region = region; showToast('✓ 區域已更新');
      } catch (err) { alert('❌ ' + err.message); inp.value = comp.region || ''; }
    });
  });
  tbody.querySelectorAll('.cm-for-chk').forEach(cb => {
    cb.addEventListener('click', e => e.stopPropagation());
    cb.addEventListener('change', async () => {
      const comp = _cmData.find(x => x.id === cb.dataset.id); if (!comp) return;
      try {
        const r = await fetch(`${API}/companies/${encodeURIComponent(comp.id)}/set-foreign`, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ foreign: cb.checked }) });
        const d = await r.json().catch(() => ({}));
        if (!r.ok) throw new Error(d.error || ('儲存失敗 (' + r.status + ')'));
        comp.foreign = cb.checked; renderCompanyMasterList(); showToast(cb.checked ? '✓ 已標為境外' : '✓ 已取消境外');
      } catch (err) { alert('❌ ' + err.message); cb.checked = !!comp.foreign; }
    });
  });
  tbody.querySelectorAll('.cm-ind-sel').forEach(sel => {
    sel.addEventListener('click', e => e.stopPropagation());
    sel.addEventListener('change', async e => {
      e.stopPropagation();
      const id = sel.dataset.id, industry = sel.value;
      sel.disabled = true;
      try {
        const r = await fetch(`${API}/companies/${encodeURIComponent(id)}/set-industry`, {
          method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ industry })
        });
        const d = await r.json().catch(() => ({}));
        if (!r.ok) throw new Error(d.error || '儲存失敗');
        const comp = _cmData.find(x => x.id === id); if (comp) comp.industry = industry;
        if (industry && !_industryList.includes(industry)) { _industryList.push(industry); rebuildIndustrySelect(); }
        cmPopulateIndustryFilter();   // 刷新篩選下拉家數（保留目前選擇）
        if (d.synced > 0 && typeof showToast === 'function') showToast(`✓ 產業已更新，覆蓋同步該公司 ${d.synced} 張名片`);
      } catch (err) { alert('❌ ' + err.message); }
      finally { sel.disabled = false; }
    });
  });
}

// 區域欄：admin/行銷 → 可直接編輯（離開欄位即存）；其他角色 → 純文字
function cmRegionCell(c) {
  if (!cmCanManage()) return c.region ? escapeHtml(c.region) : '<span class="cm-label">-</span>';
  const hasTax = /^\d{8}$/.test(c.taxId || '');
  const fchk = `<label class="cm-foreign-tog" title="標為境外公司（有統編者不可）"><input type="checkbox" class="cm-for-chk" data-id="${escapeHtml(c.id)}"${c.foreign ? ' checked' : ''}${hasTax ? ' disabled' : ''}> 境外</label>`;
  return `<input class="cm-reg-inp" data-id="${escapeHtml(c.id)}" value="${escapeHtml(c.region || '')}" maxlength="40" placeholder="—" aria-label="區域" style="width:80px;font-size:13px;padding:3px 6px;border:1px solid #d1d5db;border-radius:6px"> ${fchk}`;
}

// 企業主檔列表的產業欄：admin/行銷 → 下拉可選；其他角色 → 純文字
function cmIndustryCell(c) {
  const cur = c.industry || '';
  if (!cmCanManage()) return escapeHtml(cur);
  const arr = _industryList.slice();
  if (cur && !arr.includes(cur)) arr.unshift(cur);
  const opts = '<option value="">—</option>'
    + arr.map(n => `<option value="${escapeHtml(n)}" ${n === cur ? 'selected' : ''}>${escapeHtml(n)}</option>`).join('');
  return `<select class="cm-ind-sel" data-id="${escapeHtml(c.id)}" style="font-size:13px;padding:3px 6px;border:1px solid #d1d5db;border-radius:6px;max-width:150px">${opts}</select>`;
}

let _cmDetailSeq = 0;   // 公司詳情世代：攔截快速切換公司時晚到的非同步回應（YoY 卡）
async function openCompanyMasterDetail(id) {
  const wrap = $('cmDetailWrap'), listWrap = $('cmListWrap');
  const seq = ++_cmDetailSeq;
  wrap.innerHTML = '<div style="padding:24px;color:#9ca3af">載入中…</div>';
  listWrap.style.display = 'none'; wrap.style.display = '';
  try {
    const r = await fetch(`${API}/companies/${encodeURIComponent(id)}`);
    const d = await r.json();
    if (!r.ok) throw new Error(d.error || '載入失敗');
    if (seq !== _cmDetailSeq) return;   // 期間已切換到別家公司 → 丟棄
    _cmRespOn = Array.isArray(d.company.responsibleSalesDisplay);
    wrap.innerHTML = renderCompanyMasterDetail(d);
    wrap.querySelectorAll('.cct-resp-edit').forEach(b => b.addEventListener('click', () => {
      if (window.ITTSCardTasks) window.ITTSCardTasks.openCompanyPicker(d.company, () => openCompanyMasterDetail(id));
    }));
    appendCompanyYoyCard(id, wrap, seq); // 有 YoY 檢視權限且命中才會附上「歷史 YoY 營收」卡
  } catch (e) {
    if (seq !== _cmDetailSeq) return;
    wrap.innerHTML = `<div style="padding:16px;color:#c62828">❌ ${escapeHtml(e.message)} <button class="btn-back-cm" style="margin-left:8px">返回</button></div>`;
  }
  wrap.querySelectorAll('.btn-back-cm').forEach(b => b.addEventListener('click', () => {
    _cmDetailSeq++;   // 返回後讓任何在途回應失效，避免孤兒卡塞回已清空的 wrap
    wrap.style.display = 'none'; wrap.innerHTML = ''; listWrap.style.display = '';
  }));
}

function renderCompanyMasterDetail(d) {
  const c = d.company;
  const fmtK = n => '$' + (Number(n) || 0).toLocaleString() + ' K';
  const card = (inner) => `<div class="cm-card">${inner}</div>`;
  const info = [
    ['統一編號', escapeHtml(c.taxId || '無')],
    ['資本額', cmFmtCap(c.capital)],
    ['產業', escapeHtml(c.industry || '—')],
    ['區域', escapeHtml(c.region || '—') + (c.foreign ? ' <span class="cm-foreign">境外</span>' : '')],
    ['負責人', escapeHtml(c.representative || '—')],
    ['地址', escapeHtml(c.address || '—')],
    ['官網', c.website ? `<a href="${escapeHtml(c.website)}" target="_blank" rel="noopener">${escapeHtml(c.website)}</a>` : '—'],
    ...(Array.isArray(c.responsibleSalesDisplay) ? [['責任業務', cmRespCell(c)]] : []),
  ].map(([k, v]) => `<div style="min-width:190px"><span class="cm-label">${k}</span><br><span style="font-size:14px">${v}</span></div>`).join('');

  const tbl = (title, headers, rows) => card(`
    <div class="cm-card-title">${title}（${rows.length}）</div>
    ${rows.length ? `<div style="overflow-x:auto"><table class="cm-table" style="min-width:auto"><thead><tr>${headers.map(h => `<th>${h}</th>`).join('')}</tr></thead><tbody>${rows.join('')}</tbody></table></div>`
      : '<div class="cm-label" style="padding:6px 0">無資料</div>'}`);

  const td = (v, extra = '') => `<td style="${extra}">${v}</td>`;
  const contactRows = d.contacts.map(c => `<tr>
    ${td((c.isPrimary ? '⭐ ' : '') + escapeHtml(c.name))}${td(escapeHtml(c.title || ''))}
    ${td(escapeHtml(c.phone || c.mobile || ''))}${td(escapeHtml(c.email || ''))}
    ${td(CM_EMP_LABEL[c.employmentStatus] || '在職')}${td(escapeHtml(c.ownerDisplay || ''))}</tr>`);
  const oppRows = d.opps.map(o => `<tr>
    ${td(escapeHtml(o.product || ''))}${td(escapeHtml(CM_STAGE_LABEL[o.stage] || o.stage || ''))}
    ${td(fmtK(o.amount), 'text-align:right')}${td(escapeHtml(o.stage === 'Won' ? (o.achievedDate || '') : (o.expectedDate || '')))}
    ${td(escapeHtml(o.ownerDisplay || ''))}</tr>`);
  const ctrRows = d.contracts.map(x => `<tr>
    ${td(escapeHtml(x.product || ''))}${td(fmtK(x.amount), 'text-align:right')}
    ${td(escapeHtml((x.startDate || '') + ' ~ ' + (x.endDate || '')))}${td(escapeHtml(x.ownerDisplay || ''))}</tr>`);
  const recvRows = d.receivables.map(r => `<tr>
    ${td(escapeHtml(r.invoiceNo || ''))}${td(fmtK(r.amount), 'text-align:right')}
    ${td(escapeHtml(r.dueDate || ''))}${td(escapeHtml(r.status || ''))}${td(escapeHtml(r.ownerDisplay || ''))}</tr>`);

  return `
    ${card(`
      <div style="display:flex;align-items:center;gap:12px;flex-wrap:wrap">
        <button class="btn-back-cm cm-back-btn">← 返回清單</button>
        <span class="cm-co-name">${c.gcisEnriched ? '🏛️ ' : '🏢 '}${escapeHtml(c.name)}</span>
        ${c.gcisEnriched ? '<span class="cm-gcis-badge">GCIS 已補全</span>' : ''}
      </div>
      <div style="display:flex;gap:18px;flex-wrap:wrap;margin-top:14px">${info}</div>`)}
    ${tbl('📇 聯絡人', ['姓名', '職稱', '電話', 'Email', '人員狀態', '業務'], contactRows)}
    ${tbl('📊 商機', ['銷售案名', '把握度', '金額', '日期', '業務'], oppRows)}
    ${tbl('📄 合約', ['產品', '金額', '期間', '業務'], ctrRows)}
    ${tbl('💰 帳款', ['發票號', '金額', '到期日', '狀態', '業務'], recvRows)}
  `;
}

// 公司彙整頁附加「歷史 YoY 營收」卡（獨立 BI 對照層；無權限或未命中則靜默不顯示）
async function appendCompanyYoyCard(id, wrap, seq) {
  let d;
  try {
    const r = await fetch(`${API}/companies/${encodeURIComponent(id)}/yoy`);
    if (!r.ok) return;                 // 403（無 YoY 權限）等 → 不顯示
    d = await r.json();
  } catch { return; }
  if (seq !== undefined && seq !== _cmDetailSeq) return;   // 期間已切換公司／已返回 → 丟棄，避免張冠李戴
  if (!d.yoy) return;
  const years = Object.keys(d.yoy.years || {}).sort();
  const pending = d.yoy.suffixPending || 0;
  if (!years.length && !pending) return;
  const fmtK = n => '$' + (Number(n) || 0).toLocaleString() + ' K';
  let tableHtml = '', yoyHtml = '', custHtml = '';
  if (years.length) {
    const rowsHtml = years.map(y => {
      const yy = d.yoy.years[y];
      return `<tr><td>${y}</td><td style="text-align:right">${fmtK(yy.revenue)}</td><td style="text-align:right">${yy.gm != null ? (yy.gm * 100).toFixed(1) + '%' : '—'}</td></tr>`;
    }).join('');
    tableHtml = `<div style="overflow-x:auto"><table class="cm-table" style="min-width:auto"><thead><tr><th>年度</th><th style="text-align:right">營收（K）</th><th style="text-align:right">平均毛利率</th></tr></thead><tbody>${rowsHtml}</tbody></table></div>`;
    if (years.length >= 2) {
      const a = d.yoy.years[years[years.length - 2]].revenue, b = d.yoy.years[years[years.length - 1]].revenue;
      const pct = a ? Math.round((b - a) / Math.abs(a) * 1000) / 10 : (b ? 100 : 0);
      const col = (b - a) >= 0 ? '#1e8e3e' : '#d93025';
      yoyHtml = `<div style="margin-top:8px;font-size:13px">YoY（${years[years.length - 2]} → ${years[years.length - 1]}）：<b style="color:${col}">${b - a >= 0 ? '+' : ''}${pct}%</b>　（${b - a >= 0 ? '+' : ''}${fmtK(b - a)}）</div>`;
    }
    const custTxt = (d.yoy.customers || []).map(c => escapeHtml(c.name) + (c.status === 'confirmed' ? '（已確認）' : '（名稱精確對應）')).join('、');
    custHtml = `<div style="margin-top:8px;font-size:12px;color:#9ca3af">對應 YoY 客戶：${custTxt}　｜　獨立 BI 歷史資料，與上方商機／合約／帳款<b>不重複計算</b></div>`;
  } else {
    custHtml = `<div style="margin-top:4px;font-size:12px;color:#9ca3af">尚無已確認對應的 YoY 客戶。</div>`;
  }
  const pendingHtml = pending
    ? `<div style="margin-top:8px;font-size:12px;color:#d97706">⚠️ 另有 <b>${pending}</b> 筆「疑似」客戶（去後綴比對）尚未確認、<b>暫不計入</b>；請至「YoY 營收同期比 → 客戶對照」確認後才會納入。</div>`
    : '';
  const div = document.createElement('div');
  div.className = 'cm-card';
  div.innerHTML = `<div class="cm-card-title">📊 歷史 YoY 營收（系統建置前）</div>${tableHtml}${yoyHtml}${pendingHtml}${custHtml}`;
  wrap.appendChild(div);
}

// ── 產業分類清單（動態）──
let _industryList = [];
async function loadIndustryOptions() {
  try {
    const r = await fetch(`${API}/industries`);
    if (!r.ok) return;
    _industryList = await r.json();
  } catch { return; }
  rebuildIndustrySelect();
}
function rebuildIndustrySelect(currentVal) {
  const sel = $('industry');
  if (!sel) return;
  const cur = currentVal !== undefined ? currentVal : sel.value;
  const list = _industryList.slice();
  if (cur && !list.includes(cur)) list.push(cur); // 舊值不在清單也要顯示
  sel.innerHTML = '<option value="">-- 請選擇 --</option>'
    + list.map(n => `<option value="${escapeHtml(n)}">${escapeHtml(n)}</option>`).join('');
  sel.value = cur || '';
}

// ── 企業主檔：匯入/匯出 + 產業分類管理（admin + 行銷）──
function cmCanManage() { return ['admin', 'marketing'].includes(userPermissions.role); }

function renderIndustryList() {
  const box = $('industryListBox');
  if (!box) return;
  if (!_industryList.length) {
    box.innerHTML = '<div style="color:#9ca3af;font-size:13px;padding:10px 0">尚無分類，請於上方新增（或匯入時自動建立）。</div>';
    return;
  }
  box.innerHTML = _industryList.slice().map(n => `
    <div style="display:flex;align-items:center;justify-content:space-between;padding:7px 4px;border-bottom:1px solid #f0f2f5">
      <span>${escapeHtml(n)}</span>
      <button class="ind-del" data-name="${escapeHtml(n)}" style="background:#fde2e2;color:#b91c1c;border:none;border-radius:6px;font-size:12px;padding:3px 8px;cursor:pointer">刪除</button>
    </div>`).join('');
  box.querySelectorAll('.ind-del').forEach(b => b.addEventListener('click', async () => {
    if (!confirm(`刪除分類「${b.dataset.name}」？（已套用此分類的公司不會被清空，只是清單移除）`)) return;
    const r = await fetch(`${API}/industries/${encodeURIComponent(b.dataset.name)}`, { method: 'DELETE' });
    if (r.ok) { _industryList = await r.json(); renderIndustryList(); rebuildIndustrySelect(); }
  }));
}

// ── 企業主檔匯入：乾跑預覽 → 確認寫入 ──
let _cmImportFile = null;
let _cmImportToPool = true;
function cmDupReasonText(reason) {
  if (reason === 'import-has-taxid-existing-none') return '現有同名主檔無統編、此列帶統編 → 會各自獨立成兩筆（建議先為現有主檔設定統編）';
  if (reason === 'import-no-taxid-existing-has')   return '此列未填統編、現有同名主檔已有統編 → 會新增一筆無統編重複（建議補上統編）';
  return '與現有同名主檔比對鍵不同，可能重複';
}
function cmChangeText(c) {
  if (c.field === 'name')     return `公司名：「${c.from || '(空)'}」→「${c.to}」`;
  if (c.field === 'taxId')    return `補統編：${c.to}`;
  if (c.field === 'industry') return `產業：「${c.from || '(空)'}」→「${c.to}」`;
  return '';
}
// 「覆蓋既有責任業務」勾選 → 查詢參數（預設只在公司尚無責任業務時填入）
function cmImportOverwriteQS(first) {
  const cb = document.getElementById('cmImportOverwriteResp');
  return (cb && cb.checked) ? (first ? '?' : '&') + 'overwriteResponsible=1' : '';
}
// 匯入「服務業務」欄 → 責任業務的說明區塊（預覽與結果共用）；名稱一律 escapeHtml
function cmRespImportHtml(r) {
  if (!r) return '';
  const nf = (r.notFoundNames || []).map(escapeHtml).join('、');
  const inel = (r.ineligible || []).map(escapeHtml).join('、');
  return `<div class="cct-import-note">🧑‍💼 服務業務欄 → 責任業務：${r.overwrite ? '（覆蓋模式）' : ''}已指定 <b>${r.assigned}</b> 家`
    + (r.kept ? `、沿用既有 <b>${r.kept}</b> 家（不覆蓋）` : '')
    + (r.notFound ? `、<span class="cct-warn">找不到名稱 <b>${r.notFound}</b> 個</span>（${nf}）` : '')
    + (inel ? `、<span class="cct-warn">不能擁有名片（未指定）</span>：${inel}` : '')
    + `</div>`;
}
async function cmImportPreview(file) {
  const resEl = document.getElementById('cmImportResult');
  const toPoolEl = document.getElementById('cmImportToPool');
  _cmImportToPool = toPoolEl ? toPoolEl.checked : true;
  resEl.style.color = '#1a73e8'; resEl.textContent = '分析中…';
  let d;
  try {
    const fd = new FormData(); fd.append('file', file);
    const r = await fetch(`${API}/companies/import?dryRun=1${_cmImportToPool ? '&toPool=1' : ''}${cmImportOverwriteQS()}`, { method: 'POST', body: fd });
    d = await r.json();
    if (!r.ok) throw new Error(d.error || '分析失敗');
  } catch (err) { resEl.style.color = '#c62828'; resEl.textContent = '❌ ' + err.message; return; }
  resEl.textContent = '';
  _cmImportFile = file;
  cmShowImportPreview(d);
}
function cmShowImportPreview(d) {
  const chip = (label, val, color) => `<span style="display:inline-block;background:${color}1a;color:${color};border:1px solid ${color}55;border-radius:999px;padding:4px 12px;font-size:13px;font-weight:600;margin:2px 4px 2px 0">${label} <b>${val}</b></span>`;
  let html = `<div style="margin-bottom:12px">`
    + chip('將新增', d.created, '#1e8e3e')
    + chip('將更新', d.updated, '#1a73e8')
    + chip('疑似重複', d.duplicates, d.duplicates ? '#d97706' : '#9ca3af')
    + (d.noTaxId ? chip('無統編', d.noTaxId, '#ea580c') : '')
    + chip('略過', d.skipped, '#9ca3af')
    + (_cmImportToPool && d.poolPlaceholders ? chip('客戶池待補', d.poolPlaceholders, '#7c3aed') : '')
    + `<span style="color:#9ca3af;font-size:12px;margin-left:6px">共 ${d.totalRows} 列</span></div>`;

  if (d.noTaxId > 0) {
    html += `<div style="background:#fff7ed;border:1px solid #fed7aa;border-radius:8px;padding:10px 12px;margin-bottom:10px;color:#9a3412;font-size:13px">🌐 偵測到 <b>${d.noTaxId}</b> 筆<b>無統一編號</b>的新公司（如國外客戶）。將以<b>公司名</b>比對（無法用統編去重，日後同名易產生重複）。確認後仍會照常匯入。</div>`;
    html += `<div style="overflow:auto;max-height:160px;border:1px solid #eee;border-radius:8px;margin-bottom:12px"><table style="width:100%;border-collapse:collapse;font-size:12px"><thead><tr style="background:#fff7ed"><th style="padding:6px 8px;text-align:left;width:60px">列</th><th style="padding:6px 8px;text-align:left">公司名稱（無統編）</th></tr></thead><tbody>`;
    html += (d.noTaxIdSamples || []).map(s => `<tr style="border-top:1px solid #f0f0f0"><td style="padding:6px 8px;color:#6b7280">${s.rowNum}</td><td style="padding:6px 8px">${escapeHtml(s.name || '(空白公司名)')}</td></tr>`).join('');
    html += `</tbody></table></div>`;
    if (d.noTaxId > (d.noTaxIdSamples || []).length) html += `<div style="font-size:12px;color:#9ca3af;margin:-6px 0 12px">（僅顯示前 ${d.noTaxIdSamples.length} 筆，共 ${d.noTaxId} 筆）</div>`;
  }

  if (_cmImportToPool && d.poolPlaceholders > 0) {
    html += `<div style="background:#f5f3ff;border:1px solid #ddd6fe;border-radius:8px;padding:10px 12px;margin-bottom:10px;color:#5b21b6;font-size:13px">📋 將建立 <b>${d.poolPlaceholders}</b> 筆「待補名片」放入客戶池（無名片的公司），供 Manager 分配給業務後再補真實名片。</div>`;
  }

  if (d.duplicates > 0) {
    html += `<div style="background:#fffbeb;border:1px solid #fde68a;border-radius:8px;padding:10px 12px;margin-bottom:10px;color:#92400e;font-size:13px">⚠️ 偵測到 <b>${d.duplicates}</b> 筆疑似與現有歷史資料重複。寫入後會「新增」成另一筆主檔（<b>不會覆蓋</b>現有資料）。建議取消後補上統編再匯入，或確認後再手動合併。</div>`;
    html += `<div style="overflow:auto;max-height:240px;border:1px solid #eee;border-radius:8px;margin-bottom:12px"><table style="width:100%;border-collapse:collapse;font-size:12px"><thead><tr style="background:#faf5eb"><th style="padding:6px 8px;text-align:left">列</th><th style="padding:6px 8px;text-align:left">匯入公司</th><th style="padding:6px 8px;text-align:left">統編</th><th style="padding:6px 8px;text-align:left">原因 / 對應現有主檔</th></tr></thead><tbody>`;
    html += (d.duplicateSamples || []).map(s => `<tr style="border-top:1px solid #f0f0f0"><td style="padding:6px 8px">${s.rowNum}</td><td style="padding:6px 8px">${escapeHtml(s.name)}</td><td style="padding:6px 8px">${escapeHtml(s.taxId || '—')}</td><td style="padding:6px 8px;color:#92400e">${escapeHtml(cmDupReasonText(s.reason))}<br><span style="color:#6b7280">現有：${escapeHtml(s.existingName || '—')}${s.existingTaxId ? '（' + escapeHtml(s.existingTaxId) + '）' : ''}</span></td></tr>`).join('');
    html += `</tbody></table></div>`;
    if (d.duplicates > (d.duplicateSamples || []).length) html += `<div style="font-size:12px;color:#9ca3af;margin:-6px 0 12px">（僅顯示前 ${d.duplicateSamples.length} 筆，共 ${d.duplicates} 筆）</div>`;
  }

  if (d.updated > 0) {
    const withChanges = (d.updateSamples || []).filter(u => u.changes && u.changes.length);
    if (withChanges.length) {
      html += `<details style="margin-bottom:8px"><summary style="cursor:pointer;font-size:13px;color:#1a73e8">將更新 ${d.updated} 筆既有主檔（點開看覆蓋內容）</summary><div style="overflow:auto;max-height:200px;border:1px solid #eee;border-radius:8px;margin-top:8px"><table style="width:100%;border-collapse:collapse;font-size:12px"><tbody>`;
      html += withChanges.map(u => `<tr style="border-top:1px solid #f0f0f0"><td style="padding:6px 8px;white-space:nowrap;color:#6b7280">列 ${u.rowNum}</td><td style="padding:6px 8px"><b>${escapeHtml(u.name)}</b><br>${u.changes.map(c => escapeHtml(cmChangeText(c))).join('<br>')}</td></tr>`).join('');
      html += `</tbody></table></div></details>`;
    } else {
      html += `<div style="font-size:13px;color:#6b7280;margin-bottom:8px">將更新 ${d.updated} 筆既有主檔（內容相同，僅更新時間）。</div>`;
    }
  }

  html += cmRespImportHtml(d.responsible);
  if (d.industriesAdded && d.industriesAdded.length) {
    html += `<div style="font-size:13px;color:#6b7280">將新增產業分類 ${d.industriesAdded.length} 個：${d.industriesAdded.map(escapeHtml).join('、')}</div>`;
  }

  document.getElementById('cmPreviewBody').innerHTML = html;
  const confirmBtn = document.getElementById('cmPreviewConfirm');
  confirmBtn.textContent = d.duplicates > 0 ? `仍要寫入（含 ${d.duplicates} 筆疑似重複）` : '✅ 確認寫入';
  confirmBtn.style.cssText = d.duplicates > 0 ? 'background:#d97706;color:#fff' : '';
  document.getElementById('cmPreviewOverlay').classList.add('open');
}
async function cmCommitImport() {
  const file = _cmImportFile; if (!file) return;
  document.getElementById('cmPreviewOverlay').classList.remove('open');
  const resEl = document.getElementById('cmImportResult');
  resEl.style.color = '#1a73e8'; resEl.textContent = '寫入中…';
  try {
    const fd = new FormData(); fd.append('file', file);
    const r = await fetch(`${API}/companies/import${_cmImportToPool ? '?toPool=1' : ''}${cmImportOverwriteQS(!_cmImportToPool)}`, { method: 'POST', body: fd });
    const d = await r.json();
    if (!r.ok) throw new Error(d.error || '匯入失敗');
    resEl.style.color = '#1e8e3e';
    resEl.innerHTML = `✅ 匯入完成：新增 <b>${d.created}</b>、更新 <b>${d.updated}</b>`
      + (d.duplicates ? `、<span style="color:#d97706">疑似重複 <b>${d.duplicates}</b></span>` : '')
      + `、略過 ${d.skipped}`
      + (d.poolCreated ? `、<span style="color:#7c3aed">📋 客戶池待補名片 <b>${d.poolCreated}</b></span>` : '')
      + (d.industriesAdded && d.industriesAdded.length ? `、新產業分類 ${d.industriesAdded.length} 個` : '')
      + (d.responsible ? `、🧑‍💼 責任業務指定 <b>${d.responsible.assigned}</b> 家${d.responsible.notFound ? `（<span class="cct-warn">找不到名稱 ${d.responsible.notFound} 個</span>）` : ''}${d.responsible.notifiedUsers ? `，已通知 ${d.responsible.notifiedUsers} 位業務` : ''}` : '');
    await loadIndustryOptions();
    loadCompanyMasterView();
  } catch (err) { resEl.style.color = '#c62828'; resEl.textContent = '❌ ' + err.message; }
  finally { _cmImportFile = null; }
}

document.addEventListener('DOMContentLoaded', () => {
  const cmSearch = document.getElementById('cmSearchInput');
  if (cmSearch) cmSearch.addEventListener('input', e => { _cmFilter = e.target.value.trim(); renderCompanyMasterList(); });
  const cmIndFilter = document.getElementById('cmIndustryFilter');
  if (cmIndFilter) cmIndFilter.addEventListener('change', e => { _cmIndustryFilter = e.target.value; renderCompanyMasterList(); });
  // 批次指定責任業務
  const selAll = document.getElementById('cmSelAll');
  if (selAll) selAll.addEventListener('change', () => {
    _cmVisibleIds.forEach(id => { if (selAll.checked) _cmSel.add(id); else _cmSel.delete(id); });
    renderCompanyMasterList();
  });
  const batchBtn = document.getElementById('cmBatchBtn');
  if (batchBtn) batchBtn.addEventListener('click', () => {
    if (!_cmSel.size || !window.ITTSCardTasks) return;
    window.ITTSCardTasks.openBatchPicker([..._cmSel], () => { _cmSel.clear(); loadCompanyMasterView(); });
  });
  const batchClr = document.getElementById('cmBatchClear');
  if (batchClr) batchClr.addEventListener('click', () => { _cmSel.clear(); renderCompanyMasterList(); });

  // 下載匯入範本
  const tplBtn = document.getElementById('cmTemplateBtn');
  if (tplBtn) tplBtn.addEventListener('click', () => { window.location.href = `${API}/companies/import-template`; });

  // 單筆新增
  const crBtn = document.getElementById('cmCreateBtn');
  if (crBtn) crBtn.addEventListener('click', async () => {
    if (!window.ITTSCompanyCreate) return;
    if (!_industryList.length) { try { await loadIndustryOptions(); } catch {} }
    window.ITTSCompanyCreate.open({ industries: _industryList.slice(), onDone: () => loadCompanyMasterView() });
  });

  // 匯出
  const expBtn = document.getElementById('cmExportBtn');
  if (expBtn) expBtn.addEventListener('click', () => { window.location.href = `${API}/companies/export`; });

  // 匯入
  const impBtn = document.getElementById('cmImportBtn');
  const impFile = document.getElementById('cmImportFile');
  if (impBtn && impFile) {
    impBtn.addEventListener('click', () => impFile.click());
    impFile.addEventListener('change', e => {
      const file = e.target.files[0];
      impFile.value = '';            // 先清空，保留 file 參照供乾跑 + 寫入兩次上傳
      if (file) cmImportPreview(file);
    });
    // 匯入預覽 modal：關閉 / 取消 / 確認
    const cmPvOverlay = document.getElementById('cmPreviewOverlay');
    const cmPvClose = document.getElementById('cmPreviewClose');
    const cmPvCancel = document.getElementById('cmPreviewCancel');
    const cmPvConfirm = document.getElementById('cmPreviewConfirm');
    if (cmPvClose) cmPvClose.addEventListener('click', () => cmPvOverlay.classList.remove('open'));
    if (cmPvCancel) cmPvCancel.addEventListener('click', () => cmPvOverlay.classList.remove('open'));
    if (cmPvOverlay) cmPvOverlay.addEventListener('click', ev => { if (ev.target === cmPvOverlay) cmPvOverlay.classList.remove('open'); });
    if (cmPvConfirm) cmPvConfirm.addEventListener('click', cmCommitImport);
  }

  // 產業分類管理 modal
  const indBtn = document.getElementById('cmIndustryBtn');
  if (indBtn) indBtn.addEventListener('click', async () => {
    await loadIndustryOptions();
    renderIndustryList();
    document.getElementById('industryModalOverlay').classList.add('open');
  });
  const indClose = document.getElementById('industryModalClose');
  if (indClose) indClose.addEventListener('click', () => document.getElementById('industryModalOverlay').classList.remove('open'));
  const addInd = document.getElementById('addIndustryBtn');
  const newInd = document.getElementById('newIndustryInput');
  const doAdd = async () => {
    const name = (newInd.value || '').trim(); if (!name) return;
    const r = await fetch(`${API}/industries`, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ name }) });
    const d = await r.json();
    if (r.ok) { _industryList = d.industries; newInd.value = ''; renderIndustryList(); rebuildIndustrySelect(); }
    else alert(d.error || '新增失敗');
  };
  if (addInd) addInd.addEventListener('click', doAdd);
  if (newInd) newInd.addEventListener('keydown', e => { if (e.key === 'Enter') { e.preventDefault(); doAdd(); } });
});

$('navHome').addEventListener('click', showDashboard);
$('navProspects').addEventListener('click', () => showSection('prospects'));
$('navContacts').addEventListener('click',  () => showSection('contacts'));
if ($('navCompanyMaster')) $('navCompanyMaster').addEventListener('click', () => showSection('companyMaster'));
if ($('navKeyAccount')) $('navKeyAccount').addEventListener('click', () => showSection('keyAccount'));
// 「我的客戶」頁面的 KA 篩選下拉
if ($('contactsKaFilter')) {
  $('contactsKaFilter').addEventListener('change', e => {
    contactsKaFilterMode = e.target.value;
    if (Array.isArray(allContacts)) renderContacts(allContacts);
  });
}
$('navVisits').addEventListener('click',    () => showSection('visits'));
$('navTargets').addEventListener('click',   () => showSection('targets'));
$('navPipeline').addEventListener('click',  () => showSection('pipeline'));
$('navForecast').addEventListener('click',  () => showSection('forecast'));
$('navLostOpp').addEventListener('click',         () => showSection('lostOpp'));
$('navExecDash').addEventListener('click',        () => showSection('execDash'));
if ($('navYoy')) $('navYoy').addEventListener('click', () => showSection('yoy'));
$('navManagerHome').addEventListener('click',     () => showSection('managerHome'));
$('navMarketingHome').addEventListener('click',   () => showSection('marketingHome'));
$('navConsultHome').addEventListener('click',      () => showSection('consultHome'));
$('navCampaigns').addEventListener('click',       () => showSection('campaigns'));
$('navLeads').addEventListener('click',           () => showSection('leads'));
$('navQuotations').addEventListener('click',      () => showSection('quotations'));
$('navPipelineReport').addEventListener('click',       () => showSection('pipelineReport'));
if ($('navBizAnalysis')) $('navBizAnalysis').addEventListener('click', () => showSection('bizAnalysis'));
$('navErpMa').addEventListener('click',     () => showSection('erp-ma'));
$('navSapMa').addEventListener('click',     () => showSection('sap-ma'));
$('navReceivables').addEventListener('click',() => showSection('receivables'));
if ($('navTransfer')) $('navTransfer').addEventListener('click', () => showSection('transfer'));  // 名單移轉（主管/admin）
$('goSetTargetBtn').addEventListener('click', () => showSection('targets'));

// ── 合約管理側邊欄群組展開/收合 ─────────────────────────
$('navContractGroup').addEventListener('click', () => {
  const sub   = $('subMenuContract');
  const arrow = $('navContractGroup').querySelector('.nav-arrow');
  const isOpen = sub.classList.toggle('open');
  arrow.classList.toggle('open', isOpen);
  if (window.NavGroups) window.NavGroups.reflow();
});

// ── 帳務管理側邊欄群組展開/收合 ──────────────────────────
$('navAccountingGroup').addEventListener('click', () => {
  const sub   = $('subMenuAccounting');
  const arrow = $('navAccountingGroup').querySelector('.nav-arrow');
  const isOpen = sub.classList.toggle('open');
  arrow.classList.toggle('open', isOpen);
  if (window.NavGroups) window.NavGroups.reflow();
});

// ── 載入聯絡人 ───────────────────────────────────────────
let isSearchMode = false;

async function loadContacts(search = '') {
  try {
    isSearchMode = search.length > 0;
    const url = search ? `${API}/contacts?search=${encodeURIComponent(search)}` : `${API}/contacts`;
    const [res] = await Promise.all([
      fetch(url),
      allVisits.length === 0        ? fetch(`${API}/visits`).then(r => r.json()).then(d => { allVisits = d; }) : Promise.resolve(),
      allOpportunities.length === 0 ? fetch(`${API}/opportunities`).then(r => r.json()).then(d => { allOpportunities = d; }) : Promise.resolve(),
      allKeyAccounts.length === 0   ? loadKeyAccounts() : Promise.resolve(),
    ]);
    const data = await res.json();
    if (!isSearchMode) allContacts = data;
    updateCompanyDatalist(allContacts);

    // 依 section 過濾
    const wonIds = getWonContactIds();
    let displayed = data;
    if (currentSection === 'prospects') {
      displayed = data.filter(c => !wonIds.has(c.id));
    } else if (currentSection === 'contacts') {
      displayed = data.filter(c => wonIds.has(c.id));
    }

    renderContacts(displayed);

    // 更新計數
    if (currentSection === 'prospects') {
      const cos = new Set(displayed.filter(c => c.company).map(c => c.company)).size;
      $('prospectCompanyCount').textContent = `${cos} 家公司`;
      $('prospectContactCount').textContent = `${displayed.length} 位潛在客戶`;
    } else {
      const mine = ownScopeContacts();
      const uniqueCompanies = new Set(mine.map(c => c.company).filter(Boolean)).size;
      $('companyCount2').textContent = `${uniqueCompanies} 家公司`;
      $('contactCount2').textContent = `${mine.length} 位聯絡人`;
    }
    updateStatCards();
    if (currentSection === null) renderDashboardCharts();
  } catch {
    showToast('無法連線至伺服器');
  }
}

// ── 建立單張聯絡人卡片 ───────────────────────────────────
// ════════════════════════════════════════════════════════
// ── ⭐ Key Account（跨 BU 共享，one Owner per company）─
// ════════════════════════════════════════════════════════
async function loadKeyAccounts() {
  try {
    const r = await fetch(`${API}/key-accounts`);
    allKeyAccounts = r.ok ? await r.json() : [];
  } catch { allKeyAccounts = []; }
}

// 渲染名單期間（renderContacts／fillContactList）才存在的 公司名 → KA 紀錄 索引：名單有數百～上千張卡，
// 每張卡都 .some／.find 掃一遍 allKeyAccounts 是 O(卡數×KA數)。只在「一次渲染」內有效、結束就丟，不會有過期問題。
let _kaBatch = null;
function _kaBatchStart() {
  if (_kaBatch) return false;   // 外層已建立（巢狀呼叫）：由外層負責結束
  const m = new Map();
  allKeyAccounts.forEach(ka => { if (!m.has(ka.company)) m.set(ka.company, ka); });   // 與 .find 一致：同公司取第一筆
  _kaBatch = m;
  return true;
}
function _kaBatchEnd(started) { if (started) _kaBatch = null; }

// 該公司是否為 KA（任何人標的都算）
function isKeyAccount(companyName) {
  if (!companyName) return false;
  if (_kaBatch) return _kaBatch.has(companyName);
  return allKeyAccounts.some(ka => ka.company === companyName);
}

// 取得該公司的 KA 紀錄（dedupe by company，由 server 端保證唯一）
function getKaRecord(companyName) {
  if (!companyName) return null;
  if (_kaBatch) return _kaBatch.get(companyName) || null;
  return allKeyAccounts.find(ka => ka.company === companyName) || null;
}

// 自己是否為該公司的 Account Owner
function isMyKa(companyName) {
  const ka = getKaRecord(companyName);
  if (!ka) return false;
  return ka.owner === (window._myUsername || '');
}

// 公司名稱前綴 ⭐ 標記（KA 才回傳，否則回空字串）
// 用法：${kaCompanyMark(opp.company)}${escapeHtml(opp.company)}
function kaCompanyMark(companyName) {
  if (!isKeyAccount(companyName)) return '';
  const ka = getKaRecord(companyName);
  const ownerDisp = ka ? (ka.ownerDisplayName || ka.owner) : '';
  const titleTxt = ownerDisp ? `Key Account（Account Owner：${ownerDisp}）` : 'Key Account';
  return `<span class="ka-mark" title="${escapeHtml(titleTxt)}">⭐</span>`;
}

async function toggleKeyAccount(companyName) {
  if (!companyName) { showToast('此名片無公司名稱，無法標記'); return; }
  const existing = getKaRecord(companyName);
  // 情境 1：別人標的 → 無權變更
  if (existing && existing.owner !== (window._myUsername || '')) {
    showToast(`⭐ 已由 ${existing.ownerDisplayName || existing.owner} 標為 Key Account，無權移除`);
    return;
  }
  try {
    if (existing) {
      // 情境 2：自己標的 → 取消
      const r = await fetch(`${API}/key-accounts/${existing.id}`, { method: 'DELETE' });
      if (!r.ok) throw new Error('刪除失敗');
      allKeyAccounts = allKeyAccounts.filter(ka => ka.id !== existing.id);
      showToast(`已取消 ${companyName} 的 Key Account 標記`);
    } else {
      // 情境 3：無人標 → 我成為 Account Owner
      const r = await fetch(`${API}/key-accounts`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ company: companyName })
      });
      if (!r.ok) {
        const err = await r.json().catch(() => ({}));
        // 競態：剛好有人同時標到 → 提示誰標走了
        if (r.status === 409 && err.existingOwnerDisplayName) {
          showToast(`⭐ 剛剛已由 ${err.existingOwnerDisplayName} 標為 KA`);
          await loadKeyAccounts(); // refresh 同步
        } else {
          throw new Error(err.error || '標記失敗');
        }
      } else {
        const ka = await r.json();
        allKeyAccounts.push(ka);
        showToast(`⭐ 已標記 ${companyName} 為 Key Account（你是 Account Owner）`);
      }
    }
    // 重新渲染聯絡人卡（更新該公司所有卡的 ⭐ 狀態）
    if (currentSection === 'contacts' || currentSection === 'prospects') {
      renderContacts(allContacts);
    }
  } catch (e) {
    showToast('❌ ' + e.message);
  }
}

// 載入並渲染 KA 主頁（4 KPI + 列表 + 可展開的在手商機）
async function loadKeyAccountView() {
  // 先確保資料齊備
  await Promise.all([
    loadKeyAccounts(),
    allOpportunities.length === 0 ? fetch(`${API}/opportunities`).then(r => r.json()).then(d => { allOpportunities = d; }) : Promise.resolve(),
    allContacts.length === 0 ? loadContacts() : Promise.resolve(),
  ]);
  // 預載企業主檔名稱→ID 索引，供展開列 YoY 串流用（非 admin 403 → 靜默略過）
  _kaCompanyIndex = null;
  try {
    const r = await fetch(`${API}/admin/companies`);
    if (r.ok) {
      const list = await r.json();
      _kaCompanyIndex = {};
      list.forEach(c => {
        if (c.id && c.name) _kaCompanyIndex[c.name.replace(/\s+/g, '').toLowerCase()] = c.id;
      });
    }
  } catch {}
  renderKeyAccountView();
}

function renderKeyAccountView() {
  const tbody = $('kaTbody');
  const kpiRow = $('kaKpiRow');
  if (!tbody || !kpiRow) return;

  const me = window._myUsername || '';
  // 該登入者可看的 KA（後端已過濾）
  const kas = allKeyAccounts.slice();
  // 排序：今年成交金額 desc
  const now = new Date();
  const curYear = now.getFullYear();
  const lastYear = curYear - 1;

  // 計算每個 KA 的數字
  const stats = kas.map(ka => {
    const oppsOfCo = allOpportunities.filter(o => o.company === ka.company);
    const wonThisYear = oppsOfCo.filter(o => {
      if (o.stage !== 'Won') return false;
      const d = new Date(o.achievedDate || o.updatedAt || o.createdAt);
      return d.getFullYear() === curYear;
    });
    const wonLastYear = oppsOfCo.filter(o => {
      if (o.stage !== 'Won') return false;
      const d = new Date(o.achievedDate || o.updatedAt || o.createdAt);
      return d.getFullYear() === lastYear;
    });
    const inHandOpps = oppsOfCo.filter(o => ['A','B','C','D'].includes(o.stage));
    const ytdAmt = wonThisYear.reduce((s, o) => s + (parseFloat(o.amount) || 0), 0);
    const lastYearAmt = wonLastYear.reduce((s, o) => s + (parseFloat(o.amount) || 0), 0);
    const inHandAmt = inHandOpps.reduce((s, o) => s + (parseFloat(o.amount) || 0), 0);
    let diffPct;
    if (lastYearAmt === 0 && ytdAmt === 0) diffPct = 0;
    else if (lastYearAmt === 0) diffPct = 100;
    else diffPct = Math.round((ytdAmt - lastYearAmt) / lastYearAmt * 100);
    return {
      ka,
      ytdAmt,
      lastYearAmt,
      diffPct,
      wonCount: wonThisYear.length,
      inHandOpps,
      inHandCount: inHandOpps.length,
      inHandAmt,
    };
  });
  stats.sort((a, b) => b.ytdAmt - a.ytdAmt);

  // KPI 計算
  const kaCount = stats.length;
  const totalYtd = stats.reduce((s, x) => s + x.ytdAmt, 0);
  const totalLastYear = stats.reduce((s, x) => s + x.lastYearAmt, 0);
  const avgPerKa = kaCount > 0 ? Math.round(totalYtd / kaCount) : 0;
  const totalInHand = stats.reduce((s, x) => s + x.inHandAmt, 0);
  const totalInHandCount = stats.reduce((s, x) => s + x.inHandCount, 0);
  let totalDiff = 0;
  if (totalLastYear > 0) totalDiff = Math.round((totalYtd - totalLastYear) / totalLastYear * 100);
  else if (totalYtd > 0) totalDiff = 100;

  const fmt = (n) => Number(n || 0).toLocaleString('zh-TW');
  const diffHtml = (pct) => {
    if (pct === 0) return '<span style="color:#9ca3af">—</span>';
    return pct > 0
      ? `<span class="ka-diff-pos">▲ ${pct}%</span>`
      : `<span class="ka-diff-neg">▼ ${Math.abs(pct)}%</span>`;
  };

  kpiRow.innerHTML = `
    <div class="ka-kpi-card ka-kpi-gold">
      <div class="ka-kpi-label">⭐ 重點客戶數</div>
      <div class="ka-kpi-value">${kaCount} 家</div>
      <div class="ka-kpi-sub">${kaCount === 0 ? '尚未標記' : '已標記 Key Account'}</div>
    </div>
    <div class="ka-kpi-card ka-kpi-blue">
      <div class="ka-kpi-label">今年 YTD 成交（K）</div>
      <div class="ka-kpi-value">${fmt(totalYtd)}</div>
      <div class="ka-kpi-sub">較去年同期 ${diffHtml(totalDiff)}</div>
    </div>
    <div class="ka-kpi-card ka-kpi-green">
      <div class="ka-kpi-label">平均單客貢獻（K）</div>
      <div class="ka-kpi-value">${fmt(avgPerKa)}</div>
      <div class="ka-kpi-sub">${kaCount > 0 ? `共 ${kaCount} 家平均` : '尚無資料'}</div>
    </div>
    <div class="ka-kpi-card ka-kpi-purple">
      <div class="ka-kpi-label">KA 在手商機（K）</div>
      <div class="ka-kpi-value">${fmt(totalInHand)}</div>
      <div class="ka-kpi-sub">共 ${totalInHandCount} 筆</div>
    </div>
  `;

  // 列表
  if (stats.length === 0) {
    tbody.innerHTML = `<tr><td colspan="9" class="ka-empty">
      尚未標記任何 Key Account<br>
      <span style="font-size:12px;color:#9ca3af">請到「我的客戶」分頁，於客戶卡片右上角點 ⭐ 標記為 Key Account</span>
    </td></tr>`;
    return;
  }

  const myUsername = window._myUsername || '';
  const myRole = userPermissions.role || '';
  tbody.innerHTML = '';
  stats.forEach((s) => {
    const tr = document.createElement('tr');
    tr.className = 'ka-row';
    const isMine = s.ka.owner === myUsername;
    const canRemove = isMine || myRole === 'admin';
    const ownerDisp = escapeHtml(s.ka.ownerDisplayName || s.ka.owner);
    const ownerChip = isMine
      ? `<span class="ka-owner-chip ka-owner-mine" title="你是這個 KA 的 Account Owner">${ownerDisp}（我）</span>`
      : `<span class="ka-owner-chip" title="Account Owner：${ownerDisp}">${ownerDisp}</span>`;
    const removeBtnHtml = canRemove
      ? `<button class="ka-remove-btn" data-ka-id="${escapeHtml(s.ka.id)}" title="取消標記">✕</button>`
      : `<button class="ka-remove-btn ka-disabled" disabled title="此 KA 由 ${ownerDisp} 管理，無權移除">✕</button>`;
    tr.innerHTML = `
      <td><span class="ka-expand-icon">▶</span></td>
      <td><span class="ka-company"><span class="ka-star">⭐</span> ${escapeHtml(s.ka.company)}</span></td>
      <td>${ownerChip}</td>
      <td class="ka-amount">${fmt(s.ytdAmt)} K</td>
      <td class="ka-amount ka-muted">${fmt(s.lastYearAmt)} K</td>
      <td class="ka-amount">${diffHtml(s.diffPct)}</td>
      <td style="text-align:center">${s.wonCount} 筆</td>
      <td style="text-align:center">${
        s.inHandCount > 0
          ? `<span class="ka-pipeline-badge">${s.inHandCount} 筆 · ${fmt(s.inHandAmt)} K</span>`
          : '<span style="color:#9ca3af">—</span>'
      }</td>
      <td style="text-align:center">
        ${removeBtnHtml}
      </td>
    `;
    // 展開列：在手商機明細
    const pipelineTr = document.createElement('tr');
    pipelineTr.className = 'ka-pipeline-row';
    pipelineTr.style.display = 'none';
    let pipelineBody;
    if (s.inHandOpps.length > 0) {
      const rows = s.inHandOpps
        .sort((a, b) => (a.expectedDate || '').localeCompare(b.expectedDate || ''))
        .map(o => {
          const amt = parseFloat(o.amount) || 0;
          const stageBadge = `<span class="ka-stage-${escapeHtml(o.stage)}">${escapeHtml(o.stage)}</span>`;
          return `<tr>
            <td style="width:60px">${stageBadge}</td>
            <td>${escapeHtml(o.product || o.description || '—')}</td>
            <td style="text-align:right">${escapeHtml(o.expectedDate || '—')}</td>
            <td style="text-align:right">把握 ${escapeHtml(String(STAGE_CONFIDENCE[o.stage] ?? '—'))}%</td>
            <td style="text-align:right;font-weight:600">${fmt(amt)} K</td>
          </tr>`;
        }).join('');
      pipelineBody = `<table class="ka-pipeline-table">${rows}</table>`;
    } else {
      pipelineBody = `<div style="padding:14px;text-align:center;color:#9ca3af;font-size:12px">無在手商機</div>`;
    }
    // 只有業務／主管可建立商機（秘書/董總/行銷唯讀；tecopm 進不來此頁）
    const canAddOpp = ['user', 'manager1', 'manager2'].includes(myRole);
    const addOppFooter = canAddOpp
      ? `<div style="padding:10px 14px;text-align:right;border-top:1px solid #f1f3f5;background:#fafbfc">
           <button class="ka-add-opp-btn btn btn-primary btn-sm" type="button">➕ 新增商機</button>
         </div>`
      : '';
    pipelineTr.innerHTML = `<td colspan="9" style="padding:0">
      ${pipelineBody}
      ${addOppFooter}
      <div class="ka-yoy-wrap"></div>
    </td>`;
    const addOppBtn = pipelineTr.querySelector('.ka-add-opp-btn');
    if (addOppBtn) {
      addOppBtn.addEventListener('click', (e) => {
        e.stopPropagation();
        openOppCreate(s.ka.company);
      });
    }
    tr.addEventListener('click', e => {
      if (e.target.closest('.ka-remove-btn')) return; // 點 X 不展開
      const isOpen = pipelineTr.style.display !== 'none';
      pipelineTr.style.display = isOpen ? 'none' : '';
      tr.classList.toggle('expanded', !isOpen);
      // 首次展開：若有主檔對應則串流 YoY 歷史營收卡片
      if (!isOpen && _kaCompanyIndex) {
        const normName = s.ka.company.replace(/\s+/g, '').toLowerCase();
        const cmId = _kaCompanyIndex[normName];
        if (cmId) {
          const yoyWrap = pipelineTr.querySelector('.ka-yoy-wrap');
          if (yoyWrap && !yoyWrap.dataset.loaded) {
            yoyWrap.dataset.loaded = '1';
            appendCompanyYoyCard(cmId, yoyWrap, undefined);
          }
        }
      }
    });
    const removeBtn = tr.querySelector('.ka-remove-btn');
    if (removeBtn) {
      removeBtn.addEventListener('click', async (e) => {
        e.stopPropagation();
        if (!confirm(`取消「${s.ka.company}」的 Key Account 標記？`)) return;
        await toggleKeyAccount(s.ka.company);
        renderKeyAccountView();
      });
    }
    tbody.appendChild(tr);
    tbody.appendChild(pipelineTr);
  });
}

function buildContactCard(c, extraClass = '') {
  const [c1, c2] = avatarColor(c.name);
  const card = document.createElement('div');
  const isCustomer = c.customerType === 'customer';
  const isKa = isCustomer && isKeyAccount(c.company);
  card.className = 'contact-card' + (isKa ? ' is-ka' : '') + (extraClass ? ' ' + extraClass : '');
  card.dataset.id = c.id;
  const titleOnly = c.title || '';
  const imageThumb = c.cardImage ? `<img class="card-image-thumb" src="${escapeHtml(c.cardImage)}" alt="名片">` : '';
  const oppBadge = c.opportunityStage
    ? `<span class="opp-badge opp-card ${OPPORTUNITY_LABELS[c.opportunityStage]?.cls || ''}">${escapeHtml(c.opportunityStage)}｜${OPPORTUNITY_LABELS[c.opportunityStage]?.label.split('｜')[1] || ''}</span>`
    : '';
  const primaryMark = c.isPrimary ? `<span class="primary-badge">&#11088; 主要</span>` : '';
  // 人員狀態 badge（向下相容：舊資料只有 isResigned）
  const empStatus = c.employmentStatus || (c.isResigned ? 'resigned' : 'active');
  const resignedBadge = empStatus === 'resigned'
    ? `<span class="resigned-badge">&#128683; 離職</span>`
    : empStatus === 'pending'
    ? `<span class="pending-badge">&#10067; 待確認</span>`
    : '';
  const relLabel = isCustomer ? `我的客戶${c.productLine ? '｜' + c.productLine : ''}` : '潛在客戶';
  const relClass = isCustomer ? 'rel-customer' : 'rel-prospect';
  const healthIcon = c.healthIcon || '';
  const healthTitle = c.healthScore !== undefined
    ? `健康分數 ${c.healthScore}（${c.healthScore >= 70 ? '良好' : c.healthScore >= 40 ? '待關注' : '風險'}）`
    : '';
  // KA ⭐ 按鈕：僅「我的客戶」（customerType==='customer'）顯示，避免在潛在客戶上看到
  const kaRec = isKa ? getKaRecord(c.company) : null;
  const kaIsMine = kaRec && kaRec.owner === (window._myUsername || '');
  const kaOwnerDisp = kaRec ? (kaRec.ownerDisplayName || kaRec.owner) : '';
  let kaTooltip;
  if (!isKa) kaTooltip = '標記為 Key Account';
  else if (kaIsMine) kaTooltip = `取消 Key Account 標記（你是 Account Owner）`;
  else kaTooltip = `⭐ Account Owner: ${kaOwnerDisp}（無權移除）`;
  const kaBtn = isCustomer && c.company
    ? `<button class="ka-star-btn ${isKa ? 'active' : ''}${isKa && !kaIsMine ? ' ka-star-others' : ''}" data-ka-company="${escapeHtml(c.company)}" title="${escapeHtml(kaTooltip)}">${isKa ? '⭐' : '☆'}</button>`
    : '';
  const kaChip = isKa
    ? `<span class="ka-chip" title="Account Owner: ${escapeHtml(kaOwnerDisp)}">⭐ KEY ACCOUNT${kaIsMine ? '（我管理）' : ''}</span>`
    : '';
  card.innerHTML = `
    <div class="card-top" style="position:relative">
      <div class="avatar" style="background:linear-gradient(135deg,${c1},${c2})">${escapeHtml(getInitial(c.name))}</div>
      <div class="card-name-block">
        <div class="card-name">${escapeHtml(c.name) || '-'} ${primaryMark}</div>
        <div class="card-title-company">${escapeHtml(titleOnly) || '&nbsp;'}</div>
      </div>
      ${resignedBadge}
      ${healthIcon ? `<span class="contact-health-icon" title="${escapeHtml(healthTitle)}">${healthIcon}</span>` : ''}
      ${imageThumb}
      ${kaBtn}
    </div>
    <div class="card-info">
      ${c.phone  ? `<div class="card-info-row"><span class="info-icon">&#128222;</span><span class="info-text">${escapeHtml(c.phone)}</span></div>` : ''}
      ${c.mobile ? `<div class="card-info-row"><span class="info-icon">&#128241;</span><span class="info-text">${escapeHtml(c.mobile)}</span></div>` : ''}
      ${c.email  ? `<div class="card-info-row"><span class="info-icon">&#128140;</span><span class="info-text">${escapeHtml(c.email)}</span></div>` : ''}
      ${(c.ownerDisplayName && c.owner !== (window._myUsername || '')) ? `<div class="card-info-row"><span class="info-icon">&#128100;</span><span class="info-text">服務業務：${escapeHtml(c.ownerDisplayName)}</span></div>` : ''}
    </div>
    ${oppBadge ? `<div class="card-opp-row">${oppBadge}</div>` : ''}
    <div class="card-rel-row">
      <span class="card-company" title="${escapeHtml(c.company || '')}">${escapeHtml(c.company || '')}</span>
      <span class="card-rel-tags">
        <span class="contact-rel-badge ${relClass}" data-cid="${escapeHtml(c.id)}">${escapeHtml(relLabel)}</span>
        ${kaChip}
      </span>
    </div>`;
  if (window.ITTSCompanyReq) window.ITTSCompanyReq.decorateCard(card, c);   // 待行銷確認公司／建檔被退回徽章
  card.addEventListener('click', () => openView(c.id));
  const relBadge = card.querySelector('.contact-rel-badge');
  relBadge.addEventListener('click', e => { e.stopPropagation(); openRelPicker(c, relBadge); });
  const kaStarBtn = card.querySelector('.ka-star-btn');
  if (kaStarBtn) {
    kaStarBtn.addEventListener('click', e => {
      e.stopPropagation();
      toggleKeyAccount(c.company);
    });
  }
  return card;
}

// ── 客戶關係徽章互動 ─────────────────────────────────────
function openRelPicker(c, anchor) {
  document.querySelectorAll('.rel-picker').forEach(p => p.remove());
  const picker = document.createElement('div');
  picker.className = 'rel-picker';
  picker.innerHTML = `
    <div class="rel-picker-item" data-val="prospect">潛在客戶</div>
    <div class="rel-picker-item" data-val="customer">我的客戶</div>`;
  const rect = anchor.getBoundingClientRect();
  picker.style.top  = (rect.bottom + 4) + 'px';
  picker.style.left = rect.left + 'px';
  document.body.appendChild(picker);
  picker.querySelectorAll('.rel-picker-item').forEach(item => {
    item.addEventListener('click', async e => {
      e.stopPropagation();
      picker.remove();
      if (item.dataset.val === 'customer') {
        openProductLineModal(c);
      } else {
        await setCustomerType(c.id, 'prospect', '');
      }
    });
  });
  setTimeout(() => document.addEventListener('click', () => picker.remove(), { once: true }), 0);
}

function openProductLineModal(c) {
  document.querySelectorAll('.product-line-overlay').forEach(p => p.remove());
  const overlay = document.createElement('div');
  overlay.className = 'product-line-overlay';
  overlay.innerHTML = `
    <div class="product-line-modal">
      <div class="product-line-title">選擇客戶類別</div>
      <div class="product-line-sub">請選擇此客戶所屬的產品線</div>
      <div class="product-line-options">
        <button class="pl-btn pl-erp" data-pl="ERP">ERP</button>
        <button class="pl-btn pl-its" data-pl="ITS">ITS</button>
        <button class="pl-btn pl-crm" data-pl="CRM">CRM</button>
        <button class="pl-btn pl-mdm" data-pl="MDM">MDM</button>
        <button class="pl-btn pl-sec" data-pl="資安">資安</button>
      </div>
      <button class="pl-cancel">取消</button>
    </div>`;
  document.body.appendChild(overlay);
  overlay.querySelectorAll('.pl-btn').forEach(btn => {
    btn.addEventListener('click', async () => {
      const pl = btn.dataset.pl;
      overlay.remove();
      await setCustomerType(c.id, 'customer', pl);
    });
  });
  overlay.querySelector('.pl-cancel').addEventListener('click', () => overlay.remove());
}

async function setCustomerType(contactId, customerType, productLine) {
  const contact = allContacts.find(c => c.id === contactId);
  if (!contact) return;
  // 同公司所有聯絡人一起更新
  const targets = contact.company
    ? allContacts.filter(c => c.company === contact.company)
    : [contact];
  try {
    const results = await Promise.all(targets.map(c =>
      fetch(`/api/contacts/${c.id}`, {
        method: 'PUT',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ ...c, customerType, productLine })
      })
    ));
    // 檢查每個回應是否成功
    for (const r of results) {
      if (!r.ok) {
        const err = await r.json().catch(() => ({}));
        throw new Error(err.error || `HTTP ${r.status}`);
      }
    }
    const label = customerType === 'customer'
      ? `已將「${contact.company || contact.name}」設為我的客戶（${productLine}）`
      : `已將「${contact.company || contact.name}」移回潛在客戶`;
    showToast(label);
    await loadContacts();
  } catch(e) {
    console.error('setCustomerType error:', e);
    showToast('更新失敗：' + e.message);
  }
}

// ── 渲染名片列表 ─────────────────────────────────────────
function renderContacts(contacts) {
  const kaStarted = _kaBatchStart();
  try { return renderContactsImpl(contacts); } finally { _kaBatchEnd(kaStarted); }
}
function renderContactsImpl(contacts) {
  const isProspects = currentSection === 'prospects';
  const list = $(isProspects ? 'prospectList' : 'contactList');
  list.innerHTML = '';

  // Key Account 篩選（僅「我的客戶」分頁套用）
  if (!isProspects && contactsKaFilterMode !== 'all') {
    contacts = contacts.filter(c => {
      const ka = isKeyAccount(c.company);
      return contactsKaFilterMode === 'ka' ? ka : !ka;
    });
  }

  if (contacts.length === 0) {
    list.className = 'contact-list';
    // 有輸入搜尋或套用 Key Account 篩選而沒有結果時，不要顯示「尚無客戶」（會讓人誤以為資料不見了）
    const kaFiltered = !isProspects && contactsKaFilterMode !== 'all';
    if (isSearchMode || kaFiltered) {
      const box = document.createElement('div'); box.className = 'empty-state';
      const ic = document.createElement('div'); ic.className = 'empty-icon'; ic.textContent = '\u{1F50D}';
      const p1 = document.createElement('p');
      const term = ($('searchInput') && $('searchInput').value || '').trim();
      p1.textContent = isSearchMode ? ('找不到符合「' + term + '」的' + (isProspects ? '潛在客戶' : '客戶')) : '此篩選條件下沒有客戶';
      const p2 = document.createElement('p'); p2.className = 'empty-sub';
      p2.textContent = isSearchMode ? '請確認關鍵字，或清除搜尋後再試' : '請調整右上角的客戶篩選';
      box.appendChild(ic); box.appendChild(p1); box.appendChild(p2);
      if (isSearchMode) {
        const btn = document.createElement('button'); btn.type = 'button'; btn.className = 'btn btn-outline'; btn.textContent = '清除搜尋';
        btn.addEventListener('click', () => { const c = $('clearSearch'); if (c) c.click(); });
        box.appendChild(btn);
      }
      list.appendChild(box);
      return;
    }
    list.innerHTML = isProspects
      ? `<div class="empty-state"><div class="empty-icon">&#128270;</div><p>尚無潛在客戶</p><p class="empty-sub">點擊右上角「新增潛在客戶」開始建立</p></div>`
      : `<div class="empty-state"><div class="empty-icon">&#127942;</div><p>尚無成交客戶</p><p class="empty-sub">商機成交後客戶將自動移入此處</p></div>`;
    return;
  }

  // 自己範圍的客戶直接顯示；純因 Key Account 跨部門共享才看得到的（_kaOnly）收折在最下方
  const ownList = contacts.filter(c => !c._kaOnly);
  const kaOnlyList = contacts.filter(c => c._kaOnly);
  list.className = isSearchMode ? 'contact-list' : 'contact-list grouped';
  fillContactList(list, ownList);
  if (kaOnlyList.length) {
    const det = document.createElement('details');
    det.className = 'ka-shared-fold';
    det.open = isSearchMode;   // 搜尋時自動展開，避免找不到
    const sum = document.createElement('summary');
    sum.className = 'ka-shared-fold-sum';
    sum.textContent = '其他部門的 Key Account 客戶（' + kaOnlyList.length + ' 筆，點擊展開）';
    const wrap = document.createElement('div');
    wrap.className = isSearchMode ? 'contact-list' : 'contact-list grouped';
    det.appendChild(sum);
    det.appendChild(wrap);
    det.addEventListener('toggle', () => { if (det.open && !wrap.dataset.filled) { wrap.dataset.filled = '1'; fillContactList(wrap, kaOnlyList); } });
    if (det.open) { wrap.dataset.filled = '1'; fillContactList(wrap, kaOnlyList); }
    list.appendChild(det);
  }
}

// 把一組名片依「搜尋平鋪／集團→公司→聯絡人分組」渲染進 host
function fillContactList(host, items) {
  const kaStarted = _kaBatchStart();
  try { fillContactListImpl(host, items); } finally { _kaBatchEnd(kaStarted); }
}
// 一次建立「聯絡人 → 拜訪」「公司 → 商機」索引（保留 allVisits／allOpportunities 的原始順序，供每間公司取最近一筆）。
// 之前 buildCompanyGroupEl 對每間公司各掃＋排序一次全部拜訪與商機（O(公司數×資料量)）
function buildRecentIndex() {
  const visitsByContact = new Map();
  allVisits.forEach((v, i) => {
    let a = visitsByContact.get(v.contactId);
    if (!a) { a = []; visitsByContact.set(v.contactId, a); }
    a.push([i, v]);
  });
  const oppsByCompany = new Map();
  allOpportunities.forEach(o => {
    const k = o.company || '';
    let a = oppsByCompany.get(k);
    if (!a) { a = []; oppsByCompany.set(k, a); }
    a.push(o);
  });
  return { visitsByContact, oppsByCompany };
}
function fillContactListImpl(host, items) {
  if (isSearchMode) {
    // 搜尋模式：平鋪所有結果
    items.forEach(c => host.appendChild(buildContactCard(c)));
  } else {
    // 預設模式：集團卡 → 子公司卡 → 聯絡人卡 三層分組
    const withCompany = new Map();
    const noCompany = [];
    items.forEach(c => {
      if (c.company) {
        if (!withCompany.has(c.company)) withCompany.set(c.company, []);
        withCompany.get(c.company).push(c);
      } else {
        noCompany.push(c);
      }
    });

    // 建立 公司名 → 集團 的映射
    const companyToGroup = new Map();
    allGroups.forEach(g => g.memberCompanies.forEach(co => companyToGroup.set(co, g)));
    const groupedCompanyNames = new Set(companyToGroup.keys());
    const renderedGroupIds = new Set();
    const recentIdx = buildRecentIndex();

    // 先渲染集團卡（只渲染有聯絡人的集團）
    allGroups.forEach(group => {
      const hasContacts = group.memberCompanies.some(co => withCompany.has(co));
      if (!hasContacts || renderedGroupIds.has(group.id)) return;
      renderedGroupIds.add(group.id);
      host.appendChild(buildGroupCard(group, withCompany, recentIdx));
    });

    // 再渲染無集團的公司
    [...withCompany.entries()]
      .filter(([company]) => !groupedCompanyNames.has(company))
      .sort(([a], [b]) => a.localeCompare(b, 'zh-TW'))
      .forEach(([company, members]) => {
        host.appendChild(buildCompanyGroupEl(company, members, recentIdx));
      });

    // 無公司的聯絡人放最後
    if (noCompany.length > 0) {
      const section = document.createElement('div');
      section.className = 'no-company-section';
      section.innerHTML = `<div class="no-company-label">無公司聯絡人</div><div class="no-company-grid"></div>`;
      const grid = section.querySelector('.no-company-grid');
      noCompany.forEach(c => grid.appendChild(buildContactCard(c)));
      host.appendChild(section);
    }
  }
}

// ── 子公司卡（可獨立使用於集團展開區，或直接放在頂層） ──────────
function buildCompanyGroupEl(company, members, recentIdx) {
  const primary = members.find(c => c.isPrimary) || members[0];
  const opp = members.find(c => c.opportunityStage)?.opportunityStage;
  const industry = members.find(c => c.industry)?.industry;
  const [c1, c2] = avatarColor(company);
  const oppBadge = opp
    ? `<span class="opp-badge opp-card ${OPPORTUNITY_LABELS[opp]?.cls || ''}">${escapeHtml(opp)}｜${OPPORTUNITY_LABELS[opp]?.label.split('｜')[1] || ''}</span>` : '';
  const industryBadge = industry ? `<span class="industry-badge">${escapeHtml(industry)}</span>` : '';

  let recentVisit, recentOpp;
  if (recentIdx) {
    // 走索引：只取「這間公司成員的拜訪」「這間公司的商機」再排序（集合很小）；先還原成 allVisits 的原始順序，
    // 讓同日期（排序相等）時取到的仍是同一筆（與下方原本的全掃寫法結果一致）
    const mv = [];
    new Set(members.map(c => c.id)).forEach(id => { const a = recentIdx.visitsByContact.get(id); if (a) a.forEach(p => mv.push(p)); });
    mv.sort((x, y) => x[0] - y[0]);
    recentVisit = mv.map(p => p[1])
      .sort((a, b) => (b.visitDate || '').localeCompare(a.visitDate || ''))
      [0];
    recentOpp = (recentIdx.oppsByCompany.get(company) || [])
      .filter(o => o.stage !== 'Won')
      .sort((a, b) => new Date(b.createdAt) - new Date(a.createdAt))
      [0];
  } else {
    const memberIds = new Set(members.map(c => c.id));
    recentVisit = [...allVisits]
      .filter(v => memberIds.has(v.contactId))
      .sort((a, b) => (b.visitDate || '').localeCompare(a.visitDate || ''))
      [0];
    recentOpp = [...allOpportunities]
      .filter(o => (o.company || '') === company && o.stage !== 'Won')
      .sort((a, b) => new Date(b.createdAt) - new Date(a.createdAt))
      [0];
  }

  const recentVisitHtml = recentVisit
    ? `<div class="cg-recent-row">
         <span class="cg-recent-icon">&#128203;</span>
         <span class="cg-recent-date">${escapeHtml(recentVisit.visitDate || '')}</span>
         <span class="cg-recent-text">${escapeHtml(recentVisit.topic || '')}</span>
       </div>`
    : `<div class="cg-recent-row cg-recent-empty">尚無拜訪記錄</div>`;
  const recentOppHtml = recentOpp
    ? `<div class="cg-recent-row">
         <span class="cg-recent-icon">&#128161;</span>
         <span class="cg-opp-stage opp-${escapeHtml((recentOpp.stage||'').toLowerCase())}">${escapeHtml(recentOpp.stage)}</span>
         <span class="cg-recent-text">${escapeHtml(recentOpp.product || recentOpp.category || '')}</span>
         ${recentOpp.amount ? `<span class="cg-opp-amt">${Number(recentOpp.amount).toLocaleString()} K</span>` : ''}
       </div>`
    : '';

  const group = document.createElement('div');
  group.className = 'company-group';
  group.innerHTML = `
    <div class="company-group-header">
      <div class="company-avatar" style="background:linear-gradient(135deg,${c1},${c2})">${escapeHtml(company.charAt(0))}</div>
      <div class="company-group-info">
        <div class="company-group-name">${escapeHtml(company)}</div>
        <div class="company-group-primary">&#11088; ${escapeHtml(primary.name)}${primary.title ? '・' + escapeHtml(primary.title) : ''}</div>
        <div class="company-group-recent">${recentVisitHtml}${recentOppHtml}</div>
      </div>
      <div class="company-group-badges">${industryBadge}${oppBadge}</div>
      <div class="company-group-count">${members.length} 人</div>
      <button class="cg-add-contact-btn" title="新增此公司聯絡人">&#43; 新增聯絡人</button>
      <div class="company-group-chevron">&#9660;</div>
    </div>
    <div class="company-group-members collapsed"></div>`;

  const membersDiv = group.querySelector('.company-group-members');
  members.forEach(c => membersDiv.appendChild(buildContactCard(c, 'contact-card-sub')));

  group.querySelector('.cg-add-contact-btn').addEventListener('click', e => {
    e.stopPropagation();
    const ref = primary;
    openModalAddContact({
      company, phone: ref.phone || '', ext: '', address: ref.address || '',
      mailingAddress: ref.mailingAddress || '', mailingSameAsCompany: !!ref.mailingSameAsCompany,
      website: ref.website || '', taxId: ref.taxId || '',
      industry: ref.industry || (members.find(c => c.industry)?.industry || ''),
      systemVendor: ref.systemVendor || (members.find(c => c.systemVendor)?.systemVendor || ''),
      systemProduct: ref.systemProduct || '',
    });
  });
  group.querySelector('.company-group-header').addEventListener('click', () => {
    const isOpen = !membersDiv.classList.contains('collapsed');
    membersDiv.classList.toggle('collapsed', isOpen);
    group.classList.toggle('expanded', !isOpen);
  });
  return group;
}

// ── 集團卡（三層：集團 → 子公司 → 聯絡人） ──────────────────────
function buildGroupCard(group, withCompany, recentIdx) {
  const memberCompanies = group.memberCompanies.filter(co => withCompany.has(co));
  const totalContacts = memberCompanies.reduce((s, co) => s + (withCompany.get(co)?.length || 0), 0);

  const taxBadge = group.taxId ? `<span class="gc-badge gc-taxid">統編 ${escapeHtml(group.taxId)}</span>` : '';
  const indBadge = group.industry ? `<span class="gc-badge gc-industry">${escapeHtml(group.industry)}</span>` : '';

  const wrap = document.createElement('div');
  wrap.className = 'group-card';
  wrap.innerHTML = `
    <div class="group-card-header">
      <div class="group-card-avatar">&#127968;</div>
      <div class="group-card-info">
        <div class="group-card-name">${escapeHtml(group.name)}</div>
        <div class="group-card-badges">${taxBadge}${indBadge}</div>
        <div class="group-card-stats">${memberCompanies.length} 家公司・${totalContacts} 位聯絡人</div>
      </div>
      <button class="group-edit-btn" title="編輯集團">&#9998; 編輯</button>
      <div class="group-card-chevron">&#9660;</div>
    </div>
    <div class="group-card-body collapsed"></div>`;

  const body = wrap.querySelector('.group-card-body');
  memberCompanies
    .sort((a, b) => a.localeCompare(b, 'zh-TW'))
    .forEach(co => body.appendChild(buildCompanyGroupEl(co, withCompany.get(co), recentIdx)));

  wrap.querySelector('.group-edit-btn').addEventListener('click', e => {
    e.stopPropagation();
    openGroupModal(group);
  });
  wrap.querySelector('.group-card-header').addEventListener('click', () => {
    const isOpen = !body.classList.contains('collapsed');
    body.classList.toggle('collapsed', isOpen);
    wrap.classList.toggle('expanded', !isOpen);
  });
  return wrap;
}

// ── 集團管理 Modal ────────────────────────────────────────────────
function openGroupModal(group = null) {
  const isEdit = !!group;
  $('groupModalTitle').textContent = isEdit ? '編輯集團' : '新增集團';
  $('groupModalId').value = isEdit ? group.id : '';
  $('groupModalName').value = isEdit ? group.name : '';
  $('groupModalTaxId').value = isEdit ? (group.taxId || '') : '';
  $('groupModalIndustry').value = isEdit ? (group.industry || '') : '';
  $('groupModalWebsite').value = isEdit ? (group.website || '') : '';
  $('groupModalAddress').value = isEdit ? (group.address || '') : '';
  $('groupModalNote').value = isEdit ? (group.note || '') : '';
  $('groupModalDeleteBtn').style.display = isEdit ? '' : 'none';

  // 子公司 checkbox 清單
  const checklist = $('groupModalCompanyList');
  checklist.innerHTML = '';
  const selected = new Set(isEdit ? group.memberCompanies : []);
  // 從目前已載入聯絡人中取得公司名稱清單
  const companies = [...new Set(allContacts.map(c => c.company).filter(Boolean))].sort((a, b) => a.localeCompare(b, 'zh-TW'));
  if (companies.length === 0) {
    checklist.innerHTML = '<div style="color:#9ca3af;font-size:13px;padding:8px 0">尚無公司聯絡人</div>';
  } else {
    companies.forEach(co => {
      const label = document.createElement('label');
      label.className = 'group-co-check';
      label.innerHTML = `<input type="checkbox" value="${escapeHtml(co)}"${selected.has(co) ? ' checked' : ''}> ${escapeHtml(co)}`;
      checklist.appendChild(label);
    });
  }

  $('groupModalOverlay').classList.add('open');
  $('groupModalName').focus();
}

async function saveGroup() {
  const id = $('groupModalId').value;
  const name = $('groupModalName').value.trim();
  if (!name) { alert('集團名稱為必填'); return; }
  const memberCompanies = [...$('groupModalCompanyList').querySelectorAll('input[type=checkbox]:checked')]
    .map(cb => cb.value);
  const payload = {
    name,
    taxId:    $('groupModalTaxId').value.trim(),
    industry: $('groupModalIndustry').value,
    website:  $('groupModalWebsite').value.trim(),
    address:  $('groupModalAddress').value.trim(),
    note:     $('groupModalNote').value.trim(),
    memberCompanies
  };
  const url = id ? `${API}/groups/${id}` : `${API}/groups`;
  const method = id ? 'PUT' : 'POST';
  try {
    const r = await fetch(url, { method, headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(payload) });
    if (!r.ok) { const e = await r.json(); alert(e.error || '儲存失敗'); return; }
    $('groupModalOverlay').classList.remove('open');
    await loadGroups();
    loadContacts();
  } catch { alert('網路錯誤，請稍後再試'); }
}

async function deleteGroup(id) {
  if (!confirm('確定要刪除此集團？子公司聯絡人將回到未分組。')) return;
  try {
    const r = await fetch(`${API}/groups/${id}`, { method: 'DELETE' });
    if (!r.ok) { const e = await r.json(); alert(e.error || '刪除失敗'); return; }
    $('groupModalOverlay').classList.remove('open');
    await loadGroups();
    loadContacts();
  } catch { alert('網路錯誤，請稍後再試'); }
}

// 集團管理清單 Modal（manageGroupsBtn）
function openGroupListModal() {
  const overlay = $('groupListModalOverlay');
  const body = $('groupListModalBody');
  body.innerHTML = '';
  if (allGroups.length === 0) {
    body.innerHTML = '<div style="color:#9ca3af;text-align:center;padding:24px">尚無集團，請點擊「新增集團」建立</div>';
  } else {
    allGroups.forEach(g => {
      const row = document.createElement('div');
      row.className = 'glist-row';
      row.innerHTML = `
        <div class="glist-info">
          <div class="glist-name">&#127968; ${escapeHtml(g.name)}</div>
          <div class="glist-sub">${g.memberCompanies.length} 家子公司${g.industry ? '・' + escapeHtml(g.industry) : ''}</div>
        </div>
        <button class="btn btn-sm btn-outline glist-edit-btn">&#9998; 編輯</button>`;
      row.querySelector('.glist-edit-btn').addEventListener('click', () => {
        overlay.classList.remove('open');
        openGroupModal(g);
      });
      body.appendChild(row);
    });
  }
  overlay.classList.add('open');
}

// ── 頁簽切換 ─────────────────────────────────────────────
document.querySelectorAll('.tab-btn').forEach(btn => {
  btn.addEventListener('click', function () {
    document.querySelectorAll('.tab-btn').forEach(b => b.classList.remove('active'));
    document.querySelectorAll('.tab-content').forEach(c => c.classList.add('hidden'));
    this.classList.add('active');
    $(this.dataset.tab).classList.remove('hidden');

    if (this.dataset.tab === 'tab-company') {
      const tid = $('taxId').value.trim();
      $('lookupTaxIdDisplay').textContent = tid || '尚未填入統編';
    }

    // 切到商機頁簽
    if (this.dataset.tab === 'tab-opp') {
      $('saveBtn').style.display = 'none';
      $('cOppSaveBtn').style.display = '';
      const hasId = !!$('contactId').value;
      $('cOppNoIdNote').style.display = hasId ? 'none' : '';
      $('cOppForm').style.display     = hasId ? '' : 'none';
      $('cOppSaveBtn').disabled       = !hasId;
      setupBuSelector('cOppBu', 'cOppBuGroup');
    } else {
      $('saveBtn').style.display    = '';
      $('cOppSaveBtn').style.display = 'none';
    }
  });
});

// ── 商品「其他」自訂欄位 ─────────────────────────────────
function setupProductSelect(selectId, customId, subId) {
  const sel = $(selectId), inp = $(customId), sub = subId ? $(subId) : null;
  if (!sel) return;
  sel.addEventListener('change', () => {
    const val = sel.value;
    if (inp) {
      const isOther = val === '其他';
      inp.style.display = isOther ? '' : 'none';
      if (isOther) { inp.value = ''; inp.focus(); }
      else inp.value = '';
    }
    if (sub) {
      const subOpts = PRODUCT_SUBSELS[val];
      sub.innerHTML = '<option value="">-- 請選擇類型 --</option>';
      if (subOpts) {
        subOpts.forEach(opt => {
          const o = document.createElement('option');
          o.value = opt; o.textContent = opt;
          sub.appendChild(o);
        });
        sub.style.display = '';
      } else {
        sub.style.display = 'none';
      }
    }
  });
}

// 取得最終商品值（若選「其他」則回傳自訂輸入；若有子選單則組合值）
function getProductValue(selectId, customId, subId) {
  const sel = $(selectId), inp = $(customId), sub = subId ? $(subId) : null;
  if (sel && sel.value === '其他' && inp) return inp.value.trim() || '其他';
  if (sel && sub && PRODUCT_SUBSELS[sel.value] && sub.value) {
    return `${sel.value} ${sub.value}`;
  }
  return sel ? sel.value : '';
}

setupProductSelect('oppProduct',     'oppProductCustom',     'oppProductSub');
setupProductSelect('cOppProduct',    'cOppProductCustom',    'cOppProductSub');
setupProductSelect('oppEditProduct', 'oppEditProductCustom', 'oppEditProductSub');

// ── 聯絡人 Modal 商機 TAB ─────────────────────────────────
$('cOppCategory').addEventListener('change', function () {
  const ps = $('cOppProduct');
  const pg = $('cOppProductGroup');
  ps.innerHTML = '<option value="">-- 請選擇 --</option>';
  const subSel = $('cOppProductSub');
  if (subSel) { subSel.style.display = 'none'; subSel.innerHTML = '<option value="">-- 請選擇類型 --</option>'; }
  const catData = OPP_PRODUCTS[this.value];
  const groups  = catData && typeof catData === 'object' && !Array.isArray(catData) ? catData : null;
  const hasItems = groups && Object.values(groups).some(arr => arr.length > 0);
  if (hasItems) {
    Object.entries(groups).forEach(([groupLabel, items]) => {
      if (!items.length) return;
      const grp = document.createElement('optgroup');
      grp.label = groupLabel;
      items.forEach(p => {
        const o = document.createElement('option');
        o.value = p; o.textContent = p;
        grp.appendChild(o);
      });
      ps.appendChild(grp);
    });
    pg.style.display = '';
  } else {
    pg.style.display = 'none';
  }
});

$('cOppSaveBtn').addEventListener('click', async () => {
  const contactId = $('contactId').value;
  if (!contactId) { showToast('請先儲存聯絡人資料'); return; }
  const category = $('cOppCategory').value;
  if (!category)  { showToast('請選擇商機類別'); return; }
  if (!$('cOppExpectedDate').value) { showToast('請填寫預計成交日期'); return; }

  const contact = allContacts.find(c => c.id === contactId);
  const payload = {
    contactId,
    contactName:    contact ? contact.name    : $('name').value.trim(),
    company:        contact ? contact.company : $('company').value.trim(),
    category,
    product:        getProductValue('cOppProduct', 'cOppProductCustom', 'cOppProductSub'),
    stage:          $('cOppStage').value || 'C',
    amount:         $('cOppAmount').value,
    grossMarginRate:$('cOppGrossMargin').value,
    expectedDate:   $('cOppExpectedDate').value,
    description:    $('cOppDescription').value.trim(),
    bu:             ($('cOppBu') && $('cOppBu').value) || undefined,
  };
  if (!dealIdValidate('cOpp')) return;
  const _dlC = dealIdValue('cOpp'); if (_dlC) payload.dealId = _dlC;

  try {
    const _rC = await fetch(`${API}/opportunities`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(payload)
    });
    if (!_rC.ok) { const _eC = await _rC.json().catch(() => ({})); showToast(_eC.error || '新增失敗，請重試'); return; }
    showToast('✅ 商機已新增');
    // 重置表單
    $('cOppCategory').value    = '';
    $('cOppProduct').innerHTML = '<option value="">-- 請選擇 --</option>';
    $('cOppProductGroup').style.display = 'none';
    const _sub1 = $('cOppProductSub'); if (_sub1) { _sub1.style.display = 'none'; _sub1.innerHTML = '<option value="">-- 請選擇類型 --</option>'; }
    $('cOppStage').value       = 'C';
    $('cOppAmount').value      = '';
    $('cOppGrossMargin').value = '';
    $('cOppExpectedDate').value= '';
    $('cOppDescription').value = '';
    dealIdSet('cOpp', '');
    await loadOpportunities();
    updateStatCards();
  } catch { showToast('新增失敗，請重試'); }
});

function resetContactOppTab() {
  $('cOppCategory').value    = '';
  $('cOppProduct').innerHTML = '<option value="">-- 請選擇 --</option>';
  $('cOppProductGroup').style.display = 'none';
  const _sub2 = $('cOppProductSub'); if (_sub2) { _sub2.style.display = 'none'; _sub2.innerHTML = '<option value="">-- 請選擇類型 --</option>'; }
  $('cOppStage').value       = 'C';
  $('cOppAmount').value      = '';
  $('cOppGrossMargin').value = '';
  $('cOppExpectedDate').value= '';
  $('cOppDescription').value = '';
  dealIdSet('cOpp', '');
  $('saveBtn').style.display    = '';
  $('cOppSaveBtn').style.display = 'none';
  // 切回第一個 tab
  document.querySelectorAll('.tab-btn').forEach(b => b.classList.remove('active'));
  document.querySelectorAll('.tab-content').forEach(c => c.classList.add('hidden'));
  document.querySelector('[data-tab="tab-card"]').classList.add('active');
  $('tab-card').classList.remove('hidden');
}

// ── Email Domain 自動完成 ────────────────────────────────
function getHistoryDomains() {
  const domains = allContacts
    .map(c => (c.email || '').split('@')[1])
    .filter(Boolean);
  return [...new Set(domains)]; // 去重複
}

$('email').addEventListener('input', function () {
  const val = this.value;
  const atIdx = val.indexOf('@');
  const dropdown = $('domainDropdown');

  if (atIdx === -1) { dropdown.innerHTML = ''; dropdown.classList.remove('open'); return; }

  const typed = val.slice(atIdx + 1).toLowerCase();
  const domains = getHistoryDomains().filter(d => d.toLowerCase().startsWith(typed));

  if (domains.length === 0) { dropdown.innerHTML = ''; dropdown.classList.remove('open'); return; }

  dropdown.innerHTML = domains.map(d =>
    `<div class="domain-item" data-domain="${escapeHtml(d)}">${escapeHtml(val.slice(0, atIdx + 1))}<strong>${escapeHtml(d)}</strong></div>`
  ).join('');
  dropdown.classList.add('open');
});

$('email').addEventListener('blur', () => {
  setTimeout(() => { $('domainDropdown').classList.remove('open'); }, 150);
});

$('domainDropdown').addEventListener('click', function (e) {
  const item = e.target.closest('.domain-item');
  if (!item) return;
  const atIdx = $('email').value.indexOf('@');
  $('email').value = $('email').value.slice(0, atIdx + 1) + item.dataset.domain;
  this.classList.remove('open');
  this.innerHTML = '';
});

// ── 語音輸入統編 ─────────────────────────────────────────
const SpeechRecognition = window.SpeechRecognition || window.webkitSpeechRecognition;

function chineseToDigits(str) {
  const map = {
    '零':'0','一':'1','二':'2','三':'3','四':'4','五':'5','六':'6','七':'7','八':'8','九':'9',
    '壹':'1','貳':'2','參':'3','肆':'4','伍':'5','陸':'6','柒':'7','捌':'8','玖':'9',
    'O':'0','o':'0','Ｏ':'0','ｏ':'0'
  };
  return str.replace(/[零一二三四五六七八九壹貳參肆伍陸柒捌玖OoＯｏ]/g, c => map[c] || c)
            .replace(/[^0-9]/g, '');
}

if (SpeechRecognition) {
  const recognition = new SpeechRecognition();
  recognition.lang = 'zh-TW';
  recognition.interimResults = false;
  recognition.maxAlternatives = 1;

  const micBtn = $('taxIdMicBtn');

  micBtn.addEventListener('click', () => {
    if (micBtn.classList.contains('listening')) { recognition.stop(); return; }
    recognition.start();
  });

  recognition.addEventListener('start', () => {
    $('taxIdMicBtn').classList.add('listening');
    $('taxIdMicBtn').textContent = '⏹';
    $('taxIdMicBtn').title = '點擊停止';
    showToast('🎙 請說出統一編號數字...', 3000);
  });

  recognition.addEventListener('result', (e) => {
    const transcript = e.results[0][0].transcript;
    const digits = chineseToDigits(transcript).slice(0, 8);
    if (digits) {
      $('taxId').value = digits;
      $('taxId').dispatchEvent(new Event('input'));
      showToast(`✓ 語音辨識：${digits}`);
    } else {
      showToast('未辨識到數字，請再試一次');
    }
  });

  recognition.addEventListener('end', () => {
    $('taxIdMicBtn').classList.remove('listening');
    $('taxIdMicBtn').textContent = '🎙';
    $('taxIdMicBtn').title = '語音輸入統編';
  });

  recognition.addEventListener('error', (e) => {
    $('taxIdMicBtn').classList.remove('listening');
    $('taxIdMicBtn').textContent = '🎙';
    const msg = e.error === 'not-allowed' ? '請允許麥克風權限' : '語音辨識失敗，請再試';
    showToast(msg);
  });
} else {
  if ($('taxIdMicBtn')) $('taxIdMicBtn').style.display = 'none';
}

// ── 境外公司（無統編）：勾選 → 清空+停用統編欄、隱藏必填星號 ──
function syncForeignField() {
  const chk = $('isForeignChk'), tax = $('taxId'), star = $('taxIdStar');
  if (!chk || !tax) return;
  const form = $('contactForm');
  const mktReadonly = !!(form && form.classList.contains('mkt-readonly'));  // 行銷改他人卡：全表單唯讀
  if (chk.checked) {
    tax.value = '';
    tax.disabled = true;
    tax.placeholder = '境外公司，免填統編';
    if (star) star.style.display = 'none';
  } else {
    if (!mktReadonly) tax.disabled = false;   // 唯讀模式下不要把統編欄重新啟用
    tax.placeholder = '輸入 8 碼統編，自動帶入公司資料';
    if (star) star.style.display = '';
  }
}
if ($('isForeignChk')) $('isForeignChk').addEventListener('change', syncForeignField);

// ── 統編 ↔ 公司名稱一致性守門 ─────────────────────────────
// 規則本體在 taxid-guard.js（前後端單一來源）；這裡負責查詢、狀態、UI、擋存檔。
//   查詢順序：本頁快取 → 內部企業主檔（命中＝已驗證，GCIS 掛了也不影響）→ GCIS basic（8 秒逾時、自動重試 1 次）
//   擋存檔：統編有填且「新增 或 公司/統編被改動」時，必須「已比對且名稱一致」才能存；
//           無法驗證（逾時/GCIS 掛）也擋，提供「重新查詢」；查無此統編（GCIS 確定查無）只警告不擋；
//           公司欄純數字一律擋（含舊資料編輯）；沒填統編 / 境外 / 無關欄位的舊資料編輯維持原行為。
const TG = window.TaxIdGuard;
const TG_TIMEOUT_MS = 8000;
const taxGuard = { taxId: '', status: 'idle', officialName: '', source: '', seq: 0, pending: null,
                   cache: {}, isNew: true, origCompany: '', origTaxId: '' };

function tgFetchJson(url, ms) {
  const ac = new AbortController();
  const t = setTimeout(() => ac.abort(), ms);
  return fetch(url, { signal: ac.signal }).then(r => (r.ok ? r.json() : null)).catch(() => null).finally(() => clearTimeout(t));
}

// 只回傳結果物件，不碰 DOM：{status:'matched'|'notfound'|'unavailable', officialName, source, address, industry, gcis}
async function tgLookup(tid) {
  if (taxGuard.cache[tid]) return taxGuard.cache[tid];
  // ① 內部主檔（命中且名稱可用 = 已驗證）
  const md = await tgFetchJson(`/api/company-master?taxId=${tid}`, 6000);
  if (md && md.found && md.company && TG.isUsableOfficialName(md.company.name)) {
    const r = { status: 'matched', source: 'master', officialName: String(md.company.name).trim(),
                address: md.company.address || '', industry: md.company.industry || '', gcis: null };
    taxGuard.cache[tid] = r;
    return r;
  }
  // ② GCIS basic（失敗自動重試 1 次；確定查無不重試）
  for (let attempt = 0; attempt < 2; attempt++) {
    const d = await tgFetchJson(`/api/company-lookup?taxId=${tid}&basic=1`, TG_TIMEOUT_MS);
    if (d && d.companyName && TG.isUsableOfficialName(d.companyName)) {
      const r = { status: 'matched', source: 'gcis', officialName: String(d.companyName).trim(),
                  address: d.address || '', industry: '', gcis: d };
      taxGuard.cache[tid] = r;
      return r;
    }
    if (d && d.lookupStatus === 'notfound') return { status: 'notfound', source: 'gcis', officialName: '', address: '', industry: '', gcis: d };
  }
  return { status: 'unavailable', source: '', officialName: '', address: '', industry: '', gcis: null };
}

function tgIsForeign() { return !!($('isForeignChk') && $('isForeignChk').checked); }
function tgReadonly() { const f = $('contactForm'); return !!(f && f.classList.contains('mkt-readonly')); }

// 這次存檔是否需要「統編已驗證」：非境外、統編 8 碼、且是新增或公司/統編被改動
function tgNeedsVerify() {
  if (tgReadonly() || tgIsForeign()) return false;
  const tid = $('taxId').value.trim();
  if (!/^\d{8}$/.test(tid)) return false;
  if (taxGuard.isNew) return true;
  return tid !== taxGuard.origTaxId || $('company').value.trim() !== taxGuard.origCompany;
}

// 目前表單的守門結果：{ block: '原因'|'' , companyErr:{code,error}|null, status, need }
function tgState() {
  const company = $('company').value.trim();
  const tid = $('taxId').value.trim();
  const st = (taxGuard.taxId === tid) ? taxGuard.status : 'idle';
  const need = tgNeedsVerify();
  const official = (need && st === 'matched') ? taxGuard.officialName : '';
  // 純數字公司名：永遠擋；不符：只在需要驗證時才比
  let err = TG.evaluate({ company, taxId: tid, isForeign: tgIsForeign(), officialName: official, strictDigits: true });
  if (tgReadonly()) err = null;
  let block = '';
  if (err) block = err.error;
  else if (need && (st === 'idle' || st === 'loading')) block = '統編比對中，請稍候';
  else if (need && st === 'unavailable') block = '目前無法驗證統編，請稍後再試（可按「重新查詢」）';
  else if (need && st === 'notfound') block = (window.ITTSCompanyReq && window.ITTSCompanyReq.enabled()) ? window.ITTSCompanyReq.formError() : '查無此統編的公司登記資料，無法存檔，請聯繫行銷人員';   // 申請建檔功能開啟：改填申請區塊（類別＋說明）才能存檔
  return { block, companyErr: err, status: st, need };
}

function tgRender() {
  const box = $('taxGuardStatus'), cbox = $('companyGuardErr');
  if (!box || !cbox) return { block: '' };
  tgEnsureLookup();   // 統編被程式填入（OCR/歷史帶入/語音）而沒觸發 input 時也要補查
  const g = tgState();
  const tid = $('taxId').value.trim();
  const parts = [];
  let bg = '#eff6ff', fg = '#1d4ed8', bd = '#bfdbfe', show = true;
  if (!/^\d{8}$/.test(tid) || tgIsForeign() || tgReadonly()) show = false;
  else if (g.status === 'loading' || g.status === 'idle') parts.push('🔍 統編比對中…');
  else if (g.status === 'matched') {
    bg = '#f0fdf4'; fg = '#166534'; bd = '#bbf7d0';
    parts.push('✓ 已比對：' + escapeHtml(taxGuard.officialName) + (taxGuard.source === 'master' ? '（企業主檔）' : '（經濟部商業司）'));
  } else if (g.status === 'notfound' && (window.ITTSCompanyReq && window.ITTSCompanyReq.enabled())) {
    bg = '#fffbeb'; fg = '#92400e'; bd = '#fcd34d';   // 黃色提示：可改走「申請行銷建檔」
    parts.push('⚠ 查無此統編的公司登記資料（政府機關、學校、財團法人、行號等不在公司登記內）。請先確認統編沒有打錯；確定無誤請填寫下方「申請行銷建檔」後存檔。');
  } else if (g.status === 'notfound') {
    bg = '#fef2f2'; fg = '#b91c1c'; bd = '#fca5a5';
    parts.push('⛔ 查無此統編的公司登記資料，無法存檔，請聯繫行銷人員');
  } else if (g.status === 'unavailable') {
    bg = '#fef2f2'; fg = '#b91c1c'; bd = '#fca5a5';
    parts.push('⚠ 目前無法驗證統編，請稍後再試。 <button type="button" id="taxGuardRetry" style="margin-left:6px;padding:2px 10px;border:1px solid #b91c1c;background:#fff;color:#b91c1c;border-radius:4px;cursor:pointer">重新查詢</button>');
  }
  if (show && !TG.isValidTaxIdChecksum(tid) && g.status !== 'matched') {
    parts.push('<div style="color:#b45309">⚠ 統編檢查碼不符，請確認是否輸入錯誤</div>');
  }
  if (show) {
    box.style.cssText = `display:block;font-size:12.5px;line-height:1.5;margin-top:6px;padding:6px 10px;border-radius:6px;background:${bg};color:${fg};border:1px solid ${bd}`;
    box.dataset.tg = g.status === 'matched' ? 'ok' : (g.status === 'notfound' && (window.ITTSCompanyReq && window.ITTSCompanyReq.enabled())) ? 'warn' : (g.status === 'notfound' || g.status === 'unavailable') ? 'bad' : 'info';   // glass.css 用來換色（無玻璃時無作用）
    box.innerHTML = parts.join('');
    const rb = $('taxGuardRetry');
    if (rb) rb.addEventListener('click', () => tgStartLookup(true));
  } else { box.style.display = 'none'; box.innerHTML = ''; }

  if (g.companyErr) {
    let html = escapeHtml(g.companyErr.error);
    if (g.companyErr.code === 'TAXID_COMPANY_MISMATCH') {
      html += ' <button type="button" id="useOfficialNameBtn" style="margin-left:6px;padding:2px 10px;border:1px solid #b91c1c;background:#b91c1c;color:#fff;border-radius:4px;cursor:pointer">使用官方名稱</button>';
    }
    cbox.innerHTML = html;
    cbox.style.display = 'block';
    const ub = $('useOfficialNameBtn');
    if (ub) ub.addEventListener('click', () => { $('company').value = taxGuard.officialName; $('company').dispatchEvent(new Event('input')); });
  } else { cbox.style.display = 'none'; cbox.innerHTML = ''; }

  // 申請建檔區塊：只在「需要驗證且查無」時顯示（其他狀態一律收起，名片表單與原本相同）
  if (window.ITTSCompanyReq) window.ITTSCompanyReq.showForm((window.ITTSCompanyReq && window.ITTSCompanyReq.enabled()) && g.need && g.status === 'notfound');
  const sb = $('saveBtn');
  if (sb && !tgReadonly()) {
    sb.disabled = !!g.block;
    sb.title = g.block || '';
  }
  return g;
}

// 把查到的結果套用到表單（公司欄只在「空白 / 純數字」時自動填；不符則留給使用者按「使用官方名稱」）
function tgApply(r) {
  if (r.status !== 'matched') return;
  const cur = $('company').value.trim();
  if (!cur || TG.isDigitsOnly(cur)) $('company').value = r.officialName;
  if (r.address && $('address')) { $('address').value = r.address; mailingSyncUi(); }
  if (r.industry && !$('industry').disabled) {
    $('industry').value = r.industry;
    $('industry').dataset.manual = 'true';
    $('autoDetectBadge').style.display = 'none';
  }
  if (r.gcis) renderCompanyInfo(r.gcis);
  checkCompanySimilar();
}

function tgStartLookup(force) {
  const tid = $('taxId').value.trim();
  if (!/^\d{8}$/.test(tid)) return Promise.resolve();
  if (force) delete taxGuard.cache[tid];
  const seq = ++taxGuard.seq;
  taxGuard.taxId = tid; taxGuard.status = 'loading';
  $('taxIdLoadingBadge').style.display = 'inline';
  tgRender();
  const p = tgLookup(tid).then(r => {
    if (seq !== taxGuard.seq) return;             // 已被新的輸入取代
    taxGuard.status = r.status; taxGuard.officialName = r.officialName; taxGuard.source = r.source;
    $('taxIdLoadingBadge').style.display = 'none';
    if (r.status === 'matched') {
      $('taxIdOkBadge').style.display = 'inline';
      tgApply(r);
    }
    tgRender();
  });
  taxGuard.pending = p;
  return p;
}

// 表單開啟時重設守門狀態；contact=null 代表新增（含 prefill）
function taxGuardOpen(contact) {
  taxGuard.seq++;
  taxGuard.taxId = ''; taxGuard.status = 'idle'; taxGuard.officialName = ''; taxGuard.source = '';
  taxGuard.isNew = !contact;
  taxGuard.origCompany = contact ? String(contact.company || '').trim() : '';
  taxGuard.origTaxId = contact ? String(contact.taxId || '').trim() : '';
  if (window.ITTSCompanyReq && $('creqFormHost')) { window.ITTSCompanyReq.mountForm($('creqFormHost'), tgRender); window.ITTSCompanyReq.resetForm(); }
  $('taxIdLoadingBadge').style.display = 'none';
  tgEnsureLookup();
  tgRender();
}

// 需要驗證（或舊資料公司欄是純數字、要幫忙修）且尚未查 → 自動開始查
function tgEnsureLookup() {
  const tid = $('taxId').value.trim();
  if (!/^\d{8}$/.test(tid) || tgIsForeign() || tgReadonly()) return;
  if (taxGuard.taxId === tid && taxGuard.status !== 'idle') return;
  if (tgNeedsVerify() || TG.isDigitsOnly($('company').value)) tgStartLookup(false);
}

let taxIdTimer = null;
$('taxId').addEventListener('input', function () {
  const tid = this.value.trim();
  $('lookupTaxIdDisplay').textContent = tid || '尚未填入統編';
  $('taxIdOkBadge').style.display = 'none';
  clearTimeout(taxIdTimer);
  taxGuard.seq++;                                  // 作廢進行中的查詢
  taxGuard.taxId = ''; taxGuard.status = 'idle'; taxGuard.officialName = '';
  $('taxIdLoadingBadge').style.display = 'none';
  if (/^\d{8}$/.test(tid)) { taxGuard.status = 'loading'; taxGuard.taxId = tid; }
  tgRender();
  if (!/^\d{8}$/.test(tid)) return;
  taxIdTimer = setTimeout(() => tgStartLookup(false), 600);
});
$('company').addEventListener('input', () => { tgEnsureLookup(); tgRender(); });
if ($('isForeignChk')) $('isForeignChk').addEventListener('change', () => { tgRender(); });

// ── 公司查詢 ─────────────────────────────────────────────
$('lookupBtn').addEventListener('click', async () => {
  const taxId = $('taxId').value.trim();
  if (!taxId || taxId.length !== 8) {
    showToast('請先在名片資料頁簽填入 8 碼統一編號');
    return;
  }
  const result = $('companyInfoResult');
  result.innerHTML = `<div class="ci-loading"><span class="ci-spinner"></span>查詢中，請稍候...</div>`;
  try {
    const res = await fetch(`/api/company-lookup?taxId=${taxId}`);
    if (!res.ok) { showToast('查詢失敗，請稍後再試'); return; }
    const d = await res.json();
    renderCompanyInfo(d);
    // 自動回填 Tab1 欄位（如果是空的）
    if (d.companyName && !$('company').value) $('company').value = d.companyName;
    if (d.address   && !$('address').value)   { $('address').value = d.address; mailingSyncUi(); }
    if (d.website   && !$('website').value)   $('website').value = d.website;
    // 同步更新 AI 公司分析的網址欄位
    if (d.website) $('companyInsightUrl').value = d.website;
  } catch { showToast('查詢失敗，請確認網路連線'); result.innerHTML = '<div class="lookup-hint">查詢失敗，請稍後再試</div>'; }
});

function renderCompanyInfo(d) {
  const listedBadge = d.stockCode
    ? `<span class="${d.listedType === '上市' ? 'badge-listed' : 'badge-otc'}">${escapeHtml(d.listedType)}</span><span class="stock-code">${escapeHtml(d.stockCode)}</span><small style="color:#888;margin-left:6px">${escapeHtml(d.exchange)}</small>`
    : `<span class="badge-unlisted">未上市櫃</span>`;

  const yr1 = d.dataYear1 || 2025;
  const yr2 = d.dataYear2 || 2024;
  function finVal(v, strong) {
    if (!v || v === 'N/A' || v === '無法取得') return `<span class="fin-na">${v || 'N/A'}</span>`;
    return strong ? `<strong>${v}</strong>` : v;
  }
  const epsDisplay = (d.eps && d.eps !== 'N/A')
    ? `<span class="eps-badge">EPS &nbsp;${d.eps} 元<small style="opacity:.65;margin-left:6px">${d.epsYear} 全年</small></span>`
    : '';
  const finSection = d.stockCode ? `
    <div class="ci-section">
      <div class="ci-section-title">財務資訊</div>
      ${epsDisplay ? `<div class="ci-row" style="margin-bottom:10px"><span class="ci-label">最新 EPS</span><span class="ci-value">${epsDisplay}</span></div>` : ''}
      <table class="fin-table">
        <tr><th>項目</th><th>${yr1} 年度</th><th>${yr2} 年度</th></tr>
        <tr>
          <td>年度營業額</td>
          <td>${finVal(d.revenue2025, false)}</td>
          <td>${finVal(d.revenue2024, false)}</td>
        </tr>
        <tr>
          <td>毛利率</td>
          <td>${finVal(d.grossMargin2025, true)}</td>
          <td>${finVal(d.grossMargin2024, true)}</td>
        </tr>
      </table>
    </div>` : '';

  $('companyInfoResult').innerHTML = `
    <div class="company-info-card">
      <div class="ci-section">
        <div class="ci-section-title">基本資料</div>
        <div class="ci-row"><span class="ci-label">公司名稱</span><span class="ci-value">${escapeHtml(d.companyName || '-')}</span></div>
        <div class="ci-row"><span class="ci-label">負責人</span><span class="ci-value">${escapeHtml(d.representative || '-')}</span></div>
        <div class="ci-row"><span class="ci-label">公司狀態</span><span class="ci-value">${escapeHtml(d.companyStatus || '-')}</span></div>
        <div class="ci-row"><span class="ci-label">資本額</span><span class="ci-value">${escapeHtml(d.capital || '-')}</span></div>
        <div class="ci-row"><span class="ci-label">地址</span><span class="ci-value">${escapeHtml(d.address || '-')}</span></div>
      </div>
      <div class="ci-section">
        <div class="ci-section-title">上市／上櫃資訊</div>
        <div class="ci-row"><span class="ci-label">市場別</span><span class="ci-value"><span class="listed-badge">${listedBadge}</span></span></div>
      </div>
      ${finSection}
    </div>`;
}

// ── Feature 6：KA 客戶五構面分析 ─────────────────────────
function renderKaDim(title, dim) {
  const signalMap = {
    green:  { icon: '🟢', label: '正向', cls: 'ka-signal-green' },
    yellow: { icon: '🟡', label: '觀察', cls: 'ka-signal-yellow' },
    red:    { icon: '🔴', label: '風險', cls: 'ka-signal-red' }
  };
  const s = signalMap[dim?.signal] || signalMap.yellow;
  const rows = Object.entries(dim || {})
    .filter(([k]) => k !== 'signal' && k !== 'salesHook')
    .map(([, v]) => `<div class="ka-dim-row">${escapeHtml(String(v))}</div>`)
    .join('');
  return `
    <div class="ka-dim-card ${s.cls}">
      <div class="ka-dim-header">
        <span>${s.icon}</span>
        <span class="ka-dim-title">${title}</span>
        <span class="ka-signal-label">${s.label}</span>
      </div>
      <div class="ka-dim-body">${rows}</div>
      <div class="ka-dim-hook">💡 ${escapeHtml(dim?.salesHook || '')}</div>
    </div>`;
}

$('companyInsightBtn').addEventListener('click', async () => {
  const btn = $('companyInsightBtn');
  const url = $('companyInsightUrl').value.trim();
  if (!url) return showToast('請輸入公司官網網址', 'error');
  if (!/^https?:\/\//i.test(url)) return showToast('網址格式錯誤，請包含 https://', 'error');

  btn.disabled = true; btn.textContent = '分析中…';
  const resultDiv = $('companyInsightResult');
  resultDiv.style.display = '';
  resultDiv.innerHTML = '<div style="color:#888;font-size:13px;padding:8px 0">🤖 AI 正在進行五構面分析，請稍候（約 15-20 秒）…</div>';

  try {
    const r = await fetch(`${API}/ai/company-insight`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ url })
    });
    const d = await r.json();
    if (!r.ok) {
      resultDiv.innerHTML = `<div class="ai-insight-error">${escapeHtml(d.error || 'AI 發生錯誤，請重試')}</div>`;
      return;
    }
    const dims = [
      ['戰略與市場', d.strategic],
      ['財務構面',   d.financial],
      ['營運與風險', d.operational],
      ['人力資本',   d.humanCapital],
      ['客戶與品牌', d.customerBrand],
    ];
    const opps = (d.topOpportunities || [])
      .map((o, i) => `<span class="ka-opp-tag">${['①','②','③'][i]||'·'} ${escapeHtml(String(o))}</span>`)
      .join('');
    resultDiv.innerHTML = `
      <div class="ka-insight-wrap">
        <div class="ka-company-name">${escapeHtml(d.companyName||'')}</div>
        <div class="ka-analysis-base">📄 ${escapeHtml(d.analysisBase||'')}</div>
        ${dims.map(([t, dim]) => renderKaDim(t, dim)).join('')}
        <div class="ka-summary">
          <div class="ka-summary-title">📋 整體建議</div>
          <div class="ka-summary-text">${escapeHtml(d.executiveSummary||'')}</div>
        </div>
        <div class="ka-opps">
          <div class="ka-opps-title">⭐ 優先機會點</div>
          <div class="ka-opps-list">${opps}</div>
        </div>
      </div>`;
  } catch (e) {
    resultDiv.innerHTML = `<div class="ai-insight-error">網路錯誤：${escapeHtml(e.message)}</div>`;
  } finally {
    btn.disabled = false; btn.textContent = '🔍 分析';
  }
});

// ── 商機分類徽章 ─────────────────────────────────────────
const OPPORTUNITY_LABELS = {
  A: { label: 'A｜Commit', sub: '本月有案子可簽約',        cls: 'opp-a' },
  B: { label: 'B｜Upside', sub: '已報價，三個月內可落袋',  cls: 'opp-b' },
  C: { label: 'C｜Pipeline', sub: '有商機，需求已明確',    cls: 'opp-c' },
  D: { label: 'D｜靜止中', sub: '暫無商機',               cls: 'opp-d' },
};
function renderOpportunityBadge(stage) {
  const o = OPPORTUNITY_LABELS[stage];
  if (!o) return escapeHtml(stage);
  return `<span class="opp-badge ${o.cls}">${o.label}</span><span class="opp-sub">${o.sub}</span>`;
}

// ── 產業「自動判斷」已移除（2026-08：改由行銷從「產業分類清單」手動維護，避免灌入舊分類名稱造成重複桶）──

// ── 公司名稱自動完成 ─────────────────────────────────────
function updateCompanyDatalist(contacts) {
  const seen = new Set();
  const recent = [...contacts]
    .sort((a, b) => new Date(b.createdAt) - new Date(a.createdAt))
    .filter(c => c.company && !seen.has(c.company) && seen.add(c.company))
    .slice(0, 10)
    .map(c => c.company);

  const dl = $('companyList');
  dl.innerHTML = recent.map(name => `<option value="${escapeHtml(name)}">`).join('');
}

// ── 搜尋（200ms debounce：避免每鍵都打 API）──────────────────
let _searchDebounceTimer = null;
$('searchInput').addEventListener('input', function () {
  const val = this.value.trim();
  $('clearSearch').classList.toggle('visible', val.length > 0);
  clearTimeout(_searchDebounceTimer);
  _searchDebounceTimer = setTimeout(() => loadContacts(val), 200);
});
$('clearSearch').addEventListener('click', () => {
  $('searchInput').value = '';
  $('clearSearch').classList.remove('visible');
  loadContacts();
});

// ── 集團管理按鈕 ──────────────────────────────────────────────────
['manageGroupsBtn', 'manageGroupsBtnP'].forEach(btnId => {
  const btn = $(btnId);
  if (btn) btn.addEventListener('click', openGroupListModal);
});
// 集團清單 modal 關閉
$('groupListModalClose').addEventListener('click', () => $('groupListModalOverlay').classList.remove('open'));
$('groupListAddBtn').addEventListener('click', () => { $('groupListModalOverlay').classList.remove('open'); openGroupModal(); });
// 集團編輯 modal 按鈕
$('groupModalClose').addEventListener('click', () => $('groupModalOverlay').classList.remove('open'));
$('groupModalSaveBtn').addEventListener('click', saveGroup);
$('groupModalDeleteBtn').addEventListener('click', () => { const id = $('groupModalId').value; if (id) deleteGroup(id); });

// ── 職能分類選擇器渲染 ────────────────────────────────────
function renderJfSelector(selectedKey) {
  const container = $('jfSelector');
  if (!container) return;
  container.innerHTML = '';
  JOB_FUNCTION_CATEGORIES.forEach(cat => {
    const btn = document.createElement('button');
    btn.type = 'button';
    btn.className = 'jf-btn' + (cat.key === selectedKey ? ' active' : '');
    btn.dataset.key = cat.key;
    btn.style.setProperty('--jf-color', cat.color);
    btn.style.setProperty('--jf-bg', cat.bg);
    btn.innerHTML = `<span class="jf-btn-label">${cat.label}</span><span class="jf-btn-sub">${cat.sublabel}</span>`;
    btn.addEventListener('click', () => {
      const isActive = btn.classList.contains('active');
      container.querySelectorAll('.jf-btn').forEach(b => b.classList.remove('active'));
      if (!isActive) {
        btn.classList.add('active');
        $('jobFunction').value = cat.key;
      } else {
        $('jobFunction').value = '';
      }
    });
    container.appendChild(btn);
  });
}

// ── 新增/編輯 Modal ──────────────────────────────────────
// 填入 BU 下拉，並依用戶 BU 數量決定是否顯示
// selectId: BU select 的 id；groupId: 包外層 .form-group 的 id（控制顯示）
// presetBu: 編輯模式下預先選的值
function setupBuSelector(selectId, groupId, presetBu) {
  const sel = document.getElementById(selectId);
  const grp = document.getElementById(groupId);
  if (!sel || !grp) return;
  const myBus = window._myBus || [];
  const role = window._myRole || '';
  const isCrossBu = ['admin','executive','accounting_manager','finance_manager'].includes(role);
  const ALL_BUS = ['ERP','ITS','MDM','CRM','資安'];
  const options = isCrossBu ? ALL_BUS : myBus;

  if (options.length <= 1 && !isCrossBu) {
    // 單 BU 用戶：隱藏下拉（後端會自動帶入唯一 BU）
    grp.style.display = 'none';
    sel.innerHTML = '';
    if (options.length === 1) {
      const o = document.createElement('option');
      o.value = options[0]; o.textContent = options[0]; o.selected = true;
      sel.appendChild(o);
    }
    return;
  }

  // 多 BU 用戶 / 跨 BU 角色：顯示下拉
  grp.style.display = '';
  sel.innerHTML = '';
  options.forEach(b => {
    const o = document.createElement('option');
    o.value = b; o.textContent = b;
    sel.appendChild(o);
  });
  // 預設值：editing 用 preset；新建用第一個
  sel.value = presetBu || options[0] || '';
}

// ── 郵寄地址：勾「同公司地址」時郵寄地址欄唯讀並跟著公司地址欄走（伺服器端存檔時也會再算一次）──
function mailingSyncUi() {
  const chk = $('mailingSameAsCompany'), inp = $('mailingAddress');
  if (!chk || !inp) return;
  if (chk.checked) { inp.value = $('address') ? $('address').value : ''; inp.readOnly = true; }
  else inp.readOnly = false;
}
function mailingFormLoad(src) {
  const chk = $('mailingSameAsCompany'), inp = $('mailingAddress');
  if (!chk || !inp) return;
  chk.checked = !!(src && src.mailingSameAsCompany);
  inp.value = (src && src.mailingAddress) || '';
  mailingSyncUi();
}
function mailingBindUi() {
  const chk = $('mailingSameAsCompany'), addr = $('address');
  if (chk) chk.addEventListener('change', mailingSyncUi);
  if (addr) addr.addEventListener('input', mailingSyncUi);
}
if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', mailingBindUi, { once: true }); else mailingBindUi();

function openModal(contact = null) {
  $('contactForm').reset();
  $('contactId').value = '';
  $('cardImageUrl').value = '';
  $('previewImg').src = '';
  $('cardImageLegacy').style.display = 'none';

  // BU 下拉
  setupBuSelector('contactBu', 'contactBuGroup', contact?.bu);

  if (contact) {
    $('modalTitle').textContent = '編輯名片';
    $('contactId').value = contact.id;
    $('name').value = contact.name || '';
    $('nameEn').value = contact.nameEn || '';
    $('company').value = contact.company || '';
    $('title').value = contact.title || '';
    $('phone').value = contact.phone || '';
    $('mobile').value = contact.mobile || '';
    $('ext').value = contact.ext || '';
    $('email').value = contact.email || '';
    $('address').value = contact.address || '';
    mailingFormLoad(contact);
    $('website').value = contact.website || '';
    $('taxId').value = contact.taxId || '';
    if ($('isForeignChk')) $('isForeignChk').checked = !!contact.isForeign;
    rebuildIndustrySelect(contact.industry || '');
    $('industry').dataset.manual = contact.industry ? 'true' : 'false';
    $('autoDetectBadge').style.display = 'none';
    $('systemVendor').value = contact.systemVendor || '';
    updateSystemProduct(contact.systemVendor || '', contact.systemProduct || '');
    if ($('opportunityStage')) $('opportunityStage').value = contact.opportunityStage || '';
    $('note').value = contact.note || '';
    // 帶入主要聯繫窗口
    $('isPrimaryYes').checked = !!contact.isPrimary;
    $('isPrimaryNo').checked  = !contact.isPrimary;
    // 帶入人員狀態（向下相容：舊資料只有 isResigned）
    const empStatusVal = contact.employmentStatus || (contact.isResigned ? 'resigned' : 'active');
    const empRadio = document.querySelector(`input[name="employmentStatus"][value="${empStatusVal}"]`);
    if (empRadio) empRadio.checked = true;
    // 帶入個人資訊
    loadPersonalInfo(contact);
    if (contact.cardImage) {
      $('cardImageUrl').value = contact.cardImage;
      $('previewImg').src = contact.cardImage;
      $('cardImageLegacy').style.display = 'block';   // 既有舊圖：唯讀預覽＋「移除圖片」；名片圖已不再上傳儲存
    }
    // 職能分類：有存就用，沒有就嘗試自動 mapping
    const jfKey = contact.jobFunction || autoMapJobFunction(contact.title || '');
    $('jobFunction').value = jfKey;
    renderJfSelector(jfKey);
  } else {
    $('modalTitle').textContent = currentSection === 'prospects' ? '新增潛在客戶' : '新增名片';
    mailingFormLoad(null);
    if ($('isForeignChk')) $('isForeignChk').checked = false;
    rebuildIndustrySelect('');
    $('industry').dataset.manual = 'false';
    $('autoDetectBadge').style.display = 'none';
    if ($('opportunityStage')) $('opportunityStage').value = 'C'; // 預設 Pipeline
    $('isPrimaryNo').checked = true;
    const empActiveRadio = document.querySelector('input[name="employmentStatus"][value="active"]');
    if (empActiveRadio) empActiveRadio.checked = true;
    loadPersonalInfo({});
    updateSystemProduct('');
    $('jobFunction').value = '';
    renderJfSelector('');
  }
  // AI 公司背景分析：帶入官網網址、清空上次結果
  $('companyInsightUrl').value            = contact?.website || '';
  $('companyInsightResult').style.display = 'none';
  $('companyInsightResult').innerHTML     = '';

  const ro = applyContactFormReadonly(contact);
  syncForeignField();   // 依「境外公司」勾選狀態設定統編欄（須排在 applyContactFormReadonly 還原 disabled 之後）
  taxGuardOpen(contact);   // 統編↔公司名稱守門：重設狀態（須在 applyContactFormReadonly 之後，才不會被還原 disabled）
  $('modalOverlay').classList.add('open');
  (ro ? $('industry') : $('name')).focus();
}

// 行銷編輯「非自己擁有」的名片時：只開放「產業屬性」，其餘反灰唯讀
// 回傳 true 表示套用了唯讀模式
function applyContactFormReadonly(contact) {
  const form = $('contactForm');
  if (!form) return false;
  const all = form.querySelectorAll('input, select, textarea, button');
  all.forEach(el => { el.disabled = false; });            // 先全部還原可編輯
  form.classList.remove('mkt-readonly');
  if ($('mktReadonlyHint')) $('mktReadonlyHint').style.display = 'none';
  if ($('industryLockHint')) $('industryLockHint').style.display = 'none';

  const role = userPermissions.role;
  // 行銷編輯「非自己擁有」的名片：只開放「產業屬性」，其餘反灰唯讀
  const ro = role === 'marketing'
    && contact && contact.owner && contact.owner !== window._myUsername;
  if (ro) {
    all.forEach(el => { if (el.id !== 'industry') el.disabled = true; }); // 只留產業
    // 存檔/取消/關閉 維持可用（要能存產業、能關閉）
    ['saveBtn', 'cancelBtn', 'modalClose'].forEach(id => { if ($(id)) $(id).disabled = false; });
    form.classList.add('mkt-readonly');
    if ($('mktReadonlyHint')) $('mktReadonlyHint').style.display = 'block';
    return true;
  }

  // 產業屬性僅行銷／管理員可維護：其餘角色（含新增名片）一律反灰，其他欄位照常可編
  if (role !== 'marketing' && role !== 'admin') {
    if ($('industry')) $('industry').disabled = true;
    if ($('industryLockHint')) $('industryLockHint').style.display = 'block';
  }
  return false;
}

function closeModal() {
  $('modalOverlay').classList.remove('open');
  _cardTasksRefresh();   // 新增名片後，待補名片待辦若已滿足會自動消失
  if (typeof resetContactOppTab === 'function') resetContactOppTab();
}

// ── 個人資訊 Tab 讀寫 ─────────────────────────────────────
function loadPersonalInfo(c) {
  // 清除所有勾選
  document.querySelectorAll('#tab-personal input[type="checkbox"]').forEach(cb => cb.checked = false);
  // 飲料偏好
  const drinks = (c.personalDrink || '').split(',').map(s => s.trim()).filter(Boolean);
  document.querySelectorAll('input[name="drinkPref"]').forEach(cb => {
    if (drinks.includes(cb.value)) cb.checked = true;
  });
  // 興趣愛好
  const hobbies = (c.personalHobbies || '').split(',').map(s => s.trim()).filter(Boolean);
  document.querySelectorAll('input[name="hobbies"]').forEach(cb => {
    if (hobbies.includes(cb.value)) cb.checked = true;
  });
  // 飲食禁忌
  const diet = (c.personalDiet || '').split(',').map(s => s.trim()).filter(Boolean);
  document.querySelectorAll('input[name="diet"]').forEach(cb => {
    if (diet.includes(cb.value)) cb.checked = true;
  });
  // 生日 & 備忘
  $('personalBirthday').value = c.personalBirthday || '';
  $('personalMemo').value     = c.personalMemo     || '';
}

function getPersonalInfo() {
  const drinks  = [...document.querySelectorAll('input[name="drinkPref"]:checked')].map(cb => cb.value).join(',');
  const hobbies = [...document.querySelectorAll('input[name="hobbies"]:checked')].map(cb => cb.value).join(',');
  const diet    = [...document.querySelectorAll('input[name="diet"]:checked')].map(cb => cb.value).join(',');
  return {
    personalDrink:    drinks,
    personalHobbies:  hobbies,
    personalDiet:     diet,
    personalBirthday: $('personalBirthday').value.trim(),
    personalMemo:     $('personalMemo').value.trim()
  };
}

// ── 從既有公司快速新增聯絡人（帶入公司基本資訊）──────────
function openModalAddContact(prefill = {}) {
  $('contactForm').reset();
  $('contactId').value = '';
  $('cardImageUrl').value = '';
  $('previewImg').src = '';
  $('cardImageLegacy').style.display = 'none';

  $('modalTitle').textContent = '新增聯絡人';

  // 帶入公司資訊，其餘留空
  $('company').value  = prefill.company  || '';
  $('phone').value    = prefill.phone    || '';
  $('ext').value      = ''; // 分機不帶入，由使用者填寫
  $('address').value  = prefill.address  || '';
  mailingFormLoad({ mailingAddress: prefill.mailingAddress, mailingSameAsCompany: prefill.mailingSameAsCompany });
  $('website').value  = prefill.website  || '';
  $('taxId').value    = prefill.taxId    || '';
  if ($('isForeignChk')) $('isForeignChk').checked = !!prefill.isForeign;
  syncForeignField();
  // 帶入產業（從同公司繼承）
  if (prefill.industry) {
    $('industry').value = prefill.industry;
    $('industry').dataset.manual = 'true';
  } else {
    $('industry').value = '';
    $('industry').dataset.manual = 'false';
  }
  // 帶入系統廠商
  if (prefill.systemVendor) {
    $('systemVendor').value = prefill.systemVendor;
    updateSystemProduct(prefill.systemVendor, prefill.systemProduct || '');
  } else {
    updateSystemProduct('');
  }
  $('autoDetectBadge').style.display = 'none';
  if ($('opportunityStage')) $('opportunityStage').value = '';
  $('isPrimaryNo').checked = true;
  $('jobFunction').value = '';
  renderJfSelector('');

  // 職稱、姓名、英文名、手機、Email 留空讓使用者填寫
  $('title').value   = '';
  $('name').value    = '';
  $('nameEn').value  = '';
  $('mobile').value  = '';
  $('email').value   = '';

  taxGuardOpen(null);   // 統編↔公司名稱守門：新增（帶入公司/統編時自動比對）
  $('modalOverlay').classList.add('open');
  $('name').focus();
}

// ── 公司名稱輸入：自動帶入歷史資料 ──────────────────────
let companyFillTimer = null;
function triggerCompanyFill() {
  clearTimeout(companyFillTimer);
  const val = $('company').value.trim();
  if (!val) return;
  companyFillTimer = setTimeout(() => {
    if ($('contactId').value) return; // 編輯模式不觸發
    const match = allContacts.find(c => (c.company || '').trim().toLowerCase() === val.toLowerCase());
    if (!match) return;

    const fill = (id, val) => { if (val && !$(id).value) $(id).value = val; };
    fill('phone',   match.phone);
    fill('ext',     match.ext);
    fill('address', match.address);
    if (!$('mailingAddress').value && !$('mailingSameAsCompany').checked) {
      if (match.mailingSameAsCompany) $('mailingSameAsCompany').checked = true;
      else if (match.mailingAddress) $('mailingAddress').value = match.mailingAddress;
    }
    mailingSyncUi();
    fill('website', match.website);
    fill('taxId',   match.taxId);
    // 產業
    if (match.industry && !$('industry').value) {
      $('industry').value = match.industry;
      $('industry').dataset.manual = 'true';
      $('autoDetectBadge').style.display = 'none';
    }
    // 使用中系統
    if (match.systemVendor && !$('systemVendor').value) {
      $('systemVendor').value = match.systemVendor;
      updateSystemProduct(match.systemVendor, match.systemProduct || '');
    }
    // 同步統編顯示
    if (match.taxId) $('lookupTaxIdDisplay').textContent = match.taxId;

    showToast(`✓ 已帶入「${match.company}」的歷史資料`);
    tgEnsureLookup(); tgRender();   // 歷史資料帶入統編後也要比對
  }, 300);
}
$('company').addEventListener('input',  triggerCompanyFill);
$('company').addEventListener('change', triggerCompanyFill);

// 公司欄位變更時：自動判斷是否為全新公司，若是則預設為主要聯繫窗口
let primaryAutoTimer = null;
$('company').addEventListener('input', function () {
  if ($('contactId').value) return; // 編輯模式不自動覆蓋
  clearTimeout(primaryAutoTimer);
  primaryAutoTimer = setTimeout(() => {
    const val = this.value.trim().toLowerCase();
    if (!val) { $('isPrimaryNo').checked = true; return; }
    const exists = allContacts.some(c => (c.company || '').trim().toLowerCase() === val);
    if (!exists) {
      $('isPrimaryYes').checked = true; // 新公司：自動設為主要
    } else {
      $('isPrimaryNo').checked = true;  // 已有公司：預設否
    }
  }, 350);
});

$('industry').addEventListener('change', function () {
  this.dataset.manual = 'true';
  $('autoDetectBadge').style.display = 'none';
});

// ── 建卡前：偵測疑似重複的企業主檔（寬鬆同名，提醒不阻擋）──
let companySimTimer = null;
async function checkCompanySimilar() {
  const box = $('companySimDup');
  if (!box) return;
  const name = $('company').value.trim();
  const taxId = $('taxId').value.trim();
  if (!name) { box.style.display = 'none'; return; }
  try {
    const res = await fetch(`/api/company-similar?name=${encodeURIComponent(name)}&taxId=${encodeURIComponent(taxId)}`);
    if (!res.ok) { box.style.display = 'none'; return; }
    const d = await res.json();
    if (d.matches && d.matches.length) {
      const list = d.matches.map(m => m.taxId ? `${escapeHtml(m.name)}（統編 ${escapeHtml(m.taxId)}）` : escapeHtml(m.name)).join('、');
      box.innerHTML = `⚠ 系統已有相似公司：${list}。請確認是否為同一家，避免重複建檔（如是同一家，建議填該公司統編或通知行銷合併主檔）。`;
      box.style.display = 'block';
    } else {
      box.style.display = 'none';
    }
  } catch { box.style.display = 'none'; }
}
$('company').addEventListener('input', function () {
  clearTimeout(companySimTimer);
  companySimTimer = setTimeout(checkCompanySimilar, 500);
});

// ── 系統子選單聯動 ───────────────────────────────────────
function updateSystemProduct(vendor, selectedProduct = '') {
  const group = $('systemProductGroup');
  const select = $('systemProduct');
  const text = $('systemProductText');
  const products = SYSTEMS[vendor];

  // 無子選單（文中、正航、空值）
  if (!vendor || (Array.isArray(products) && products.length === 0)) {
    group.style.display = 'none';
    select.style.display = 'select';
    text.style.display = 'none';
    select.innerHTML = '<option value="">-- 請選擇 --</option>';
    text.value = '';
    return;
  }

  group.style.display = 'flex';
  group.style.flexDirection = 'column';

  // 自由輸入（自行開發、其他）
  if (products === null) {
    select.style.display = 'none';
    text.style.display = 'block';
    text.value = selectedProduct;
    return;
  }

  // 下拉選單（鼎新、SAP、Oracle）
  select.style.display = 'block';
  text.style.display = 'none';
  text.value = '';
  select.innerHTML = '<option value="">-- 請選擇 --</option>' +
    products.map(p => `<option value="${p}" ${p === selectedProduct ? 'selected' : ''}>${p}</option>`).join('');
}

$('systemVendor').addEventListener('change', function () {
  updateSystemProduct(this.value);
});

$('addBtn').addEventListener('click', () => openModal());
$('addProspectBtn').addEventListener('click', () => openModal());

// 潛在客戶搜尋
$('prospectSearchInput').addEventListener('input', function () {
  $('prospectClearSearch').classList.toggle('visible', this.value.length > 0);
  loadContacts(this.value);
});
$('prospectClearSearch').addEventListener('click', () => {
  $('prospectSearchInput').value = '';
  $('prospectClearSearch').classList.remove('visible');
  loadContacts();
});
$('modalClose').addEventListener('click', closeModal);

// ── 職稱輸入時自動判斷職能分類 ────────────────────────────
let jfAutoTimer = null;
$('title').addEventListener('input', function () {
  clearTimeout(jfAutoTimer);
  jfAutoTimer = setTimeout(() => {
    // 若已手動選取職能分類則不覆蓋
    if ($('jobFunction').value) return;
    const mapped = autoMapJobFunction(this.value.trim());
    if (mapped) {
      $('jobFunction').value = mapped;
      renderJfSelector(mapped);
    }
  }, 400);
});
$('cancelBtn').addEventListener('click', closeModal);

// 名片圖不再上傳儲存（伺服器 POST /api/upload 已停用 410）；這裡只剩「移除既有舊圖」
// 儲存時 cardImage 帶現有值（沒動）或 ''（已移除）；伺服器忽略任何新的非空值
$('removeImage').addEventListener('click', () => {
  $('cardImageUrl').value = '';
  $('previewImg').src = '';
  $('cardImageLegacy').style.display = 'none';
});

// 儲存
$('saveBtn').addEventListener('click', async () => {
  const name = $('name').value.trim();
  if (!name) { showToast('請輸入姓名'); $('name').focus(); return; }
  const company = $('company').value.trim();
  if (!company) { showToast('請輸入公司名稱'); $('company').focus(); return; }
  const email = $('email').value.trim();
  if (!email) { showToast('請輸入 Email'); $('email').focus(); return; }
  const isForeign = !!($('isForeignChk') && $('isForeignChk').checked);
  const taxIdVal = $('taxId').value.trim();
  if (!isForeign) {
    if (!taxIdVal) { showToast('請輸入統一編號（境外公司請勾選「境外公司（無統一編號）」）'); $('taxId').focus(); return; }
    if (!/^\d{8}$/.test(taxIdVal)) { showToast('統一編號需為 8 碼數字'); $('taxId').focus(); return; }
  }

  // 統編↔公司名稱守門（按鈕被 disabled 時點不到；這裡是程式觸發/競態的最後防線）
  const tg = tgRender();
  if (tg.block) { showToast(tg.block); return; }

  const payload = {
    name,
    nameEn: $('nameEn').value.trim(),
    company,
    title: $('title').value.trim(),
    phone: $('phone').value.trim(),
    mobile: $('mobile').value.trim(),
    ext: $('ext').value.trim(),
    email: $('email').value.trim(),
    address: $('address').value.trim(),
    mailingAddress: $('mailingSameAsCompany').checked ? $('address').value.trim() : $('mailingAddress').value.trim(),
    mailingSameAsCompany: $('mailingSameAsCompany').checked,
    website: $('website').value.trim(),
    taxId: taxIdVal,
    isForeign,
    industry: $('industry').value,
    systemVendor: $('systemVendor').value,
    systemProduct: SYSTEMS[$('systemVendor').value] === null
      ? $('systemProductText').value.trim()
      : $('systemProduct').value,
    opportunityStage: $('opportunityStage') ? $('opportunityStage').value : '',
    isPrimary: $('isPrimaryYes').checked,
    employmentStatus: (document.querySelector('input[name="employmentStatus"]:checked')?.value) || 'active',
    isResigned: ((document.querySelector('input[name="employmentStatus"]:checked')?.value) || 'active') === 'resigned',
    note: $('note').value.trim(),
    cardImage: $('cardImageUrl').value,
    jobFunction: $('jobFunction').value,
    bu: ($('contactBu') && $('contactBu').value) || undefined,
    ...getPersonalInfo()
  };
  // 統編查無且走「申請行銷建檔」：帶 companyRequest，伺服器建立名片＋申請（功能關閉或其他狀態不帶，payload 與原本相同）
  const creqSent = (window.ITTSCompanyReq && window.ITTSCompanyReq.enabled()) && tg.need && tg.status === 'notfound';
  if (creqSent) payload.companyRequest = window.ITTSCompanyReq.getRequest();

  const id = $('contactId').value;
  try {
    let r;
    if (id) {
      r = await fetch(`/api/contacts/${id}`, { method: 'PUT', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(payload) });
    } else {
      r = await fetch(`/api/contacts`, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(payload) });
    }
    if (!r.ok) {
      const err = await r.json().catch(() => ({}));
      throw new Error(err.error || `HTTP ${r.status}`);
    }
    const d = await r.json().catch(() => ({}));
    if (!id && d && d.newCompany) {
      // 全新客戶（系統首次出現此公司）→ 已自動通知行銷補產業屬性
      showToast(d.notifiedMarketing > 0
        ? `🏢 全新客戶「${d.company || ''}」已建立，已通知行銷（${d.notifiedMarketing} 位）補產業屬性`
        : '🏢 全新客戶已建立', 4000);
    } else if (creqSent) {
      showToast('已存檔並送出建檔申請，等行銷確認', 4000);
    } else {
      showToast(id ? '已更新聯絡人' : '已新增聯絡人');
    }
    closeModal();
    loadContacts($('searchInput').value.trim());
  } catch(e) { showToast('儲存失敗：' + e.message); }
});

// ── 檢視 Modal ───────────────────────────────────────────
function openView(id) {
  const c = allContacts.find(x => x.id === id);
  if (!c) return;
  currentViewId = id;
  $('viewName').textContent = c.name || '聯絡人';

  const [c1, c2] = avatarColor(c.name);
  let html = '';

  if (c.cardImage) {
    html += `<img class="view-card-image" src="${escapeHtml(c.cardImage)}" alt="名片圖片">`;
  }

  html += `
    <div class="view-section">
      <div class="view-row"><span class="view-label">姓名</span><span class="view-value">${escapeHtml(c.name) || '-'}${c.nameEn ? `<span class="muted-13" style="margin-left:8px">${escapeHtml(c.nameEn)}</span>` : ''}${c.isPrimary ? ' <span class="primary-badge">&#11088; 主要聯繫窗口</span>' : ''}</span></div>
      <div class="view-row"><span class="view-label">公司</span><span class="view-value">${escapeHtml(c.company) || '-'}</span></div>
      <div class="view-row"><span class="view-label">統編</span><span class="view-value">${escapeHtml(c.taxId) || '-'}</span></div>
      <div class="view-row"><span class="view-label">職稱</span><span class="view-value">${escapeHtml(c.title) || '-'}</span></div>
      <div class="view-row"><span class="view-label">職能分類</span><span class="view-value">${(() => { const jfCat = JOB_FUNCTION_CATEGORIES.find(cat => cat.key === (c.jobFunction || autoMapJobFunction(c.title || ''))); return jfCat ? `<span class="jf-badge" style="background:${jfCat.bg};color:${jfCat.color};border-color:${jfCat.color}20">${jfCat.label}<small style="opacity:.7;margin-left:6px">${jfCat.sublabel}</small></span>` : '-'; })()}</span></div>
      <div class="view-row"><span class="view-label">產業</span><span class="view-value">${c.industry ? `<span class="industry-badge">${escapeHtml(c.industry)}</span>` : '-'}</span></div>
      <div class="view-row"><span class="view-label">商機分類</span><span class="view-value">${c.opportunityStage ? renderOpportunityBadge(c.opportunityStage) : '-'}</span></div>
    </div>
    <div class="view-section">
      <div class="view-section-title">聯絡方式</div>
      <div class="view-row"><span class="view-label">電話</span><span class="view-value">${c.phone ? `<a href="tel:${escapeHtml(c.phone)}">${escapeHtml(c.phone)}</a>` : '-'}${c.ext ? `<span class="muted-13" style="margin-left:8px">分機 ${escapeHtml(c.ext)}</span>` : ''}</span></div>
      <div class="view-row"><span class="view-label">手機</span><span class="view-value">${c.mobile ? `<a href="tel:${escapeHtml(c.mobile)}">${escapeHtml(c.mobile)}</a>` : '-'}</span></div>
      <div class="view-row"><span class="view-label">Email</span><span class="view-value">${c.email ? `<a href="mailto:${escapeHtml(c.email)}">${escapeHtml(c.email)}</a>` : '-'}</span></div>
      <div class="view-row"><span class="view-label">地址</span><span class="view-value">${escapeHtml(c.address) || '-'}</span></div>
      <div class="view-row"><span class="view-label">郵寄地址</span><span class="view-value">${escapeHtml(c.mailingAddress) || '-'}${c.mailingSameAsCompany ? '<span class="muted-13" style="margin-left:8px">（同公司地址）</span>' : ''}</span></div>
      <div class="view-row"><span class="view-label">網站</span><span class="view-value">${c.website ? `<a href="${safeHref(c.website)}" target="_blank" rel="noopener noreferrer">${escapeHtml(c.website)}</a>` : '-'}</span></div>
    </div>
    ${(c.systemVendor || c.systemProduct) ? `
    <div class="view-section">
      <div class="view-section-title">使用中系統</div>
      ${c.systemVendor ? `<div class="view-row"><span class="view-label">系統</span><span class="view-value">${escapeHtml(c.systemVendor)}</span></div>` : ''}
      ${c.systemProduct ? `<div class="view-row"><span class="view-label">產品</span><span class="view-value system-badge">${escapeHtml(c.systemProduct)}</span></div>` : ''}
    </div>` : ''}
    ${c.note ? `<div class="view-section"><div class="view-section-title">備註</div><div class="view-row"><span class="view-value" style="white-space:pre-wrap">${escapeHtml(c.note)}</span></div></div>` : ''}
    <div class="view-section">
      <div class="view-section-title">建立資訊</div>
      <div class="view-row"><span class="view-label">目前服務業務</span><span class="view-value">${escapeHtml(c.ownerDisplayName) || '-'}</span></div>
      <div class="view-row"><span class="view-label">建立單位</span><span class="view-value">${escapeHtml(c.createdByBu) || '-'}</span></div>
      <div class="view-row"><span class="view-label">建立人</span><span class="view-value">${escapeHtml(c.createdByName || c.createdBy) || '-'}</span></div>
      <div class="view-row"><span class="view-label">建立時間</span><span class="view-value">${c.createdAt ? new Date(c.createdAt).toLocaleString('zh-TW') : '-'}</span></div>
    </div>`;

  $('viewBody').innerHTML = html;
  if (window.ITTSCompanyReq) window.ITTSCompanyReq.decorateView($('viewBody'), c);   // 建檔狀態提示＋取消／重新申請
  $('viewOverlay').classList.add('open');
}

$('viewClose').addEventListener('click', () => $('viewOverlay').classList.remove('open'));

$('viewEditBtn').addEventListener('click', () => {
  $('viewOverlay').classList.remove('open');
  const c = allContacts.find(x => x.id === currentViewId);
  if (c) openModal(c);
});

// ── 刪除 ─────────────────────────────────────────────────
$('viewDeleteBtn').addEventListener('click', () => {
  const c = allContacts.find(x => x.id === currentViewId);
  if (!c) return;
  $('deleteContactName').textContent = c.name;
  $('viewOverlay').classList.remove('open');
  $('confirmOverlay').classList.add('open');
});

$('confirmCancel').addEventListener('click', () => $('confirmOverlay').classList.remove('open'));

$('confirmDelete').addEventListener('click', async () => {
  try {
    const r = await fetch(`${API}/contacts/${currentViewId}`, { method: 'DELETE' });
    if (!r.ok) {
      const e = await r.json().catch(() => ({}));
      showToast(`刪除失敗：${e.error || ('HTTP ' + r.status)}`);
      return;
    }
    showToast('已刪除聯絡人（可從管理員後台「已刪除名單」還原）');
    $('confirmOverlay').classList.remove('open');
    loadContacts($('searchInput').value.trim());
  } catch (err) {
    showToast('刪除失敗：' + (err.message || '請重試'));
  }
});

// ── 匯出 Excel ───────────────────────────────────────────
$('exportBtn').addEventListener('click', async () => {
  // 先重新取得最新權限
  await loadPermissions();
  if (!userPermissions.canDownloadContacts && userPermissions.role !== 'admin') {
    showToast('⛔ 您沒有下載客戶名單的權限，請聯繫管理者');
    return;
  }
  try {
    const r = await fetch(`${API}/export`);
    if (!r.ok) {
      let errMsg = '⛔ 無法下載客戶名單';
      try { const j = await r.json(); errMsg = '⛔ ' + (j.error || errMsg); } catch {}
      showToast(errMsg, 3000);
      // 重新載入最新權限並套用
      await loadPermissions();
      return;
    }
    const blob = await r.blob();
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    const today = new Date();
    const ds = `${today.getFullYear()}${String(today.getMonth()+1).padStart(2,'0')}${String(today.getDate()).padStart(2,'0')}`;
    a.href = url;
    a.download = `客戶名單_${ds}.xlsx`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  } catch {
    showToast('⛔ 下載失敗，請重試');
  }
});

// ── 登入者資訊 & 登出 ────────────────────────────────────
window._myRole = 'user'; // 全域存角色，供其他函式判斷
// 信件深層連結（deep-link.js）：導向登入頁之前，把網址上合法的 #quote:… 片段存進 sessionStorage，登入成功後由 login.html 帶回。
// deep-link.js 載入失敗或格式不合時什麼都不做（不影響導向）。
function _rememberDeepLink(forLogin) {
  try { if (window.ITTSDeepLink) { if (forLogin) window.ITTSDeepLink.rememberForLogin(window.location.hash); else window.ITTSDeepLink.remember(window.location.hash); } } catch (_) { /* 忽略 */ }
}
// 登出時一律清掉暫存的深層連結：下一位在同分頁登入的人不能被帶去上一位的單據（login.html 載入時也會再清一次沒上膛的暫存）
function _clearDeepLink() {
  try { if (window.ITTSDeepLink) window.ITTSDeepLink.clear(); } catch (_) { /* 忽略 */ }
}
// 行銷／顧問專屬首頁：回傳 section 名稱或 ''（features 來自 /api/me/permissions，載入後存在 userPermissions）
function _roleHomeSection(role, user) {
  const f = new Set((userPermissions && userPermissions.features) || []);
  if (role === 'marketing' && f.has('marketingHome')) return 'marketingHome';
  if ((role === 'consult_manager_south' || role === 'consult_manager_north') && f.has('consultHome')) return 'consultHome';
  return '';
}
async function initUser() {
  try {
    const res = await fetch('/api/me');
    if (res.status === 401) { _rememberDeepLink(true); window.location.href = '/login.html'; return; }
    const user = await res.json();
    window._myRole = user.role || 'user';
    window._myUsername = user.username || '';
    window._oppRequireContact = user.oppRequireContact !== false;   // 伺服器 OPP_REQUIRE_CONTACT=0 時為 false
    // 強制變更密碼：彈出 modal 並中斷後續初始化（API 已被 middleware 阻擋）
    if (user.mustChangePassword === true) {
      window._displayName = user.displayName || '';
      // 改完密碼會 location.reload()：網址上的 #quote:… 此時還在（_handleQuoteDeepLink 要到初始化完成才會清掉），
      // 這裡再存一份當保險，重新載入後 initUser 結尾會接著開啟那張單。
      _rememberDeepLink();
      openForcePasswordModal(user.passwordChangeReason);
      return;
    }
    const myBus = Array.isArray(user.bu) ? user.bu : (user.bu ? [user.bu] : []);
    window._myBus = myBus;
    $('sidebarUser').textContent = user.displayName;

    // 頂部工具列也顯示角色 + BU 徽章（方便快速核對權限狀態）
    const topbarBadge = document.getElementById('topbarUserBadge');
    if (topbarBadge) {
      const ROLE_LBL = { admin:'系統管理員', executive:'董事長/總經理', manager1:'一級主管', manager2:'二級主管', accounting_manager:'會計主管', finance_manager:'財務主管', secretary:'秘書', user:'業務', marketing:'行銷', tecopm:'集團PM（唯讀）', groupsales:'集團業務', consult_manager_south:'南區顧問主管', consult_manager_north:'北區顧問主管' };
      const BU_C = {ERP:'#1a73e8',ITS:'#0a8a4a',MDM:'#e37400',CRM:'#7c3aed','資安':'#e11d48','全公司':'#d97706'};
      // 集團範圍角色：badge 顯示集團名稱（取代 BU 徽章）
      if (user.role === 'tecopm' || user.role === 'groupsales') {
        const groupName = user.viewGroupName || '未設定集團';
        topbarBadge.innerHTML = `
          <span style="font-size:12px;color:#6b7280;font-weight:600">${ROLE_LBL[user.role]}</span>
          <span style="background:#6b728020;color:#6b7280;font-size:11px;font-weight:700;padding:3px 8px;border-radius:99px">🔒 ${escapeHtml(groupName)}</span>`;
      } else {
        const isCross = user.role === 'admin' || user.role === 'executive';
        const buHtml = isCross
          ? `<span style="background:${BU_C['全公司']}20;color:${BU_C['全公司']};font-size:11px;font-weight:700;padding:3px 8px;border-radius:99px">全公司</span>`
          : myBus.map(b => {
              const c = BU_C[b] || '#6b7280';
              return `<span style="background:${c}20;color:${c};font-size:11px;font-weight:700;padding:3px 8px;border-radius:99px">${b}</span>`;
            }).join(' ') || `<span class="gc-bu-missing" style="font-size:11px;font-weight:700;padding:3px 8px;border-radius:99px">⚠️ 未設定 BU</span>`;
        topbarBadge.innerHTML = `
          <span style="font-size:12px;color:#6b7280;font-weight:600">${ROLE_LBL[user.role] || user.role}</span>
          ${buHtml}`;
      }
    }
    const ROLE_LABEL = { admin:'系統管理員', executive:'董事長/總經理', manager1:'一級主管', manager2:'二級主管', accounting_manager:'會計主管', finance_manager:'財務主管', secretary:'秘書', user:'', marketing:'行銷人員', consult_manager_south:'南區顧問主管', consult_manager_north:'北區顧問主管' };
    const roleLabel = ROLE_LABEL[user.role] || '';
    const isCrossBu = user.role === 'admin' || user.role === 'executive';
    if (roleLabel || myBus.length || isCrossBu) {
      const metaEl = document.createElement('div');
      metaEl.style.cssText = 'font-size:10px;color:rgba(255,255,255,0.65);margin-top:2px;display:flex;gap:4px;align-items:center;flex-wrap:wrap';
      const parts = [];
      if (roleLabel) parts.push(`<span>${roleLabel}</span>`);
      const BU_COLOR = {ERP:'#60a5fa',ITS:'#34d399',MDM:'#fb923c',CRM:'#a78bfa','資安':'#fb7185','全公司':'#fbbf24'};
      if (isCrossBu && myBus.length === 0) {
        parts.push(`<span style="background:${BU_COLOR['全公司']}33;color:${BU_COLOR['全公司']};padding:1px 6px;border-radius:6px;font-weight:600">全公司</span>`);
      } else {
        myBus.forEach(b => {
          const c = BU_COLOR[b] || '#9ca3af';
          parts.push(`<span style="background:${c}33;color:${c};padding:1px 6px;border-radius:6px;font-weight:600">${b}</span>`);
        });
      }
      metaEl.innerHTML = parts.join('');
      $('sidebarUser').parentNode.appendChild(metaEl);
    }
    const h = new Date().getHours();
    const greet = h < 12 ? '早安' : h < 18 ? '午安' : '晚安';
    $('dashboardGreeting').textContent = greet + '，' + user.displayName + ' 👋';

    // ── 登入後依角色決定預設頁面 ──────────────────────────
    // 行銷／顧問要依功能權限決定首頁：features 可能還沒回來（loadPermissions 與 initUser 並行），先等
    if ((user.role === 'marketing' || /^consult_manager_/.test(user.role || '')) && !userPermissions.features) await loadPermissions();
    const isFirstLoad = !!sessionStorage.getItem('justLoggedIn');
    if (isFirstLoad) {
      sessionStorage.removeItem('justLoggedIn');
      const role = user.role || 'user';
      if (role === 'tecopm') {
        // 集團PM → 一律進銷售預測報表
        showSection('forecast');
      } else if (role === 'manager1' || role === 'manager2' || role === 'executive') {
        // 一級 / 二級主管 / 董總 → 主管首頁
        showSection('managerHome');
      } else if (_roleHomeSection(role, user)) {
        // 行銷 → 行銷首頁；南／北區顧問主管 → 顧問首頁（該角色有對應功能權限才導向）
        showSection(_roleHomeSection(role, user));
      } else {
        // 其他角色（業務、秘書、行銷、admin 等）→ 一般首頁
        // 若有上次記錄則還原，否則顯示首頁
        const last = _savedSection();
        if (last && last !== 'dashboard') {
          showSection(last);
        } else {
          showDashboard();
        }
      }
    } else if ((user.role || 'user') === 'tecopm') {
      // 非首次載入時的安全網：tecopm 一律強制進預測表
      showSection('forecast');
    } else if (currentSection === null && _roleHomeSection(user.role, user)) {
      // 重新整理後落在業務版首頁（舊 lastSection=dashboard）：行銷／顧問改進自己的首頁
      showSection(_roleHomeSection(user.role, user));
    }
    // 推播深連結（/index.html#quote:<id>）：登入初始化完成後開啟該張報價單。
    // 信件連結（/q/<id> → 登入頁 → 這裡）：網址片段優先；網址上沒有時改用 sessionStorage 暫存的那一份（取一次即清，不會重複開）
    if (typeof _handleQuoteDeepLink === 'function') {
      let stored = '';
      try { stored = window.ITTSDeepLink ? window.ITTSDeepLink.consume() : ''; } catch (_) { stored = ''; }
      if (!_handleQuoteDeepLink() && stored) _handleQuoteDeepLink(stored);
    }
    // 推播深連結 #contract:<id>（合約到期類通知）：同樣登入初始化完成後處理
    if (typeof _handleContractDeepLink === 'function') _handleContractDeepLink();
    // 公告彈窗（announcements.js）：不 await、自帶 try/catch，失敗絕不影響登入與載入
    try { if (window.ITTSAnnounce) window.ITTSAnnounce.start(user); } catch (_) { /* ignore */ }
    // 待補名片待辦（company-card-tasks.js）：不 await、自帶錯誤處理；isFirstLoad＝剛登入的第一次載入才跳彙總視窗
    try { if (window.ITTSCardTasks) window.ITTSCardTasks.start(user, { login: isFirstLoad }); } catch (_) { /* ignore */ }
    try { if (window.ITTSCompanyReq) window.ITTSCompanyReq.start(user); } catch (_) { /* ignore */ }
    try { if (window.ITTSSecCust) window.ITTSSecCust.start(user); } catch (_) { /* ignore */ }
    // 成交納管任務卡＋到期管理（ma-tasks.js；MA_TRACKING 未啟用時後端回 404 → 什麼都不顯示）
    try { if (window.ITTSMaTasks) window.ITTSMaTasks.start(user, { login: isFirstLoad }); } catch (_) { /* ignore */ }
  } catch { window.location.href = '/login.html'; }
}

$('logoutBtn').addEventListener('click', async () => {
  _clearDeepLink();
  await fetch('/api/logout', { method: 'POST' });
  window.location.href = '/login.html';
});

// ── 更改密碼 ─────────────────────────────────────────────
function openChangePw() {
  $('changePwOld').value     = '';
  $('changePwNew').value     = '';
  $('changePwConfirm').value = '';
  $('changePwError').style.display = 'none';
  $('changePwOverlay').classList.add('open');
  setTimeout(() => $('changePwOld').focus(), 60);
}
function closeChangePw() {
  $('changePwOverlay').classList.remove('open');
}

$('changePwBtn').addEventListener('click', openChangePw);
$('changePwClose').addEventListener('click', closeChangePw);
$('changePwCancel').addEventListener('click', closeChangePw);

// Enter 鍵送出
['changePwOld','changePwNew','changePwConfirm'].forEach(id => {
  $(id).addEventListener('keydown', e => { if (e.key === 'Enter') $('changePwSubmit').click(); });
});

$('changePwSubmit').addEventListener('click', async () => {
  const errEl  = $('changePwError');
  const oldPw  = $('changePwOld').value.trim();
  const newPw  = $('changePwNew').value;
  const confPw = $('changePwConfirm').value;
  const btn    = $('changePwSubmit');

  const showErr = msg => { errEl.textContent = msg; errEl.style.display = ''; };
  errEl.style.display = 'none';

  if (!oldPw)           return showErr('請輸入舊密碼');
  if (!newPw)           return showErr('請輸入新密碼');
  if (newPw.length < 12) return showErr('新密碼至少需要 12 個字元');
  if (newPw !== confPw) return showErr('兩次輸入的新密碼不一致');

  btn.disabled = true;
  btn.textContent = '更新中...';
  try {
    const r = await fetch(`${API}/user/password`, {
      method: 'PUT',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ currentPassword: oldPw, newPassword: newPw })
    });
    const data = await r.json();
    if (!r.ok) return showErr(data.error || '更改失敗，請稍後再試');
    closeChangePw();
    showToast('✅ 密碼已成功更新');
  } catch {
    showErr('網路錯誤，請稍後再試');
  } finally {
    btn.disabled = false;
    btn.textContent = '確認更改';
  }
});

// ── 拜訪記錄 ─────────────────────────────────────────────
let allVisits = [];
let currentVisitId = null;

function $v(id) { return document.getElementById(id); }

// 載入商機
async function loadOpportunities() {
  try {
    const res = await fetch(`${API}/opportunities`);
    allOpportunities = await res.json();
  } catch { /* ignore */ }
}

// ── 業務日報日曆 ─────────────────────────────────────────
let calYear  = new Date().getFullYear();
let calMonth = new Date().getMonth(); // 0-based

async function loadVisits() {
  try {
    const res = await fetch(`${API}/visits`);
    allVisits = await res.json();
    await loadOwnerMap();
    buildOwnerSelect('visitsOwnerSel', 'visitsOwnerWrap', visitsOwnerFilter, () => {
      visitsOwnerFilter = $('visitsOwnerSel').value;
      renderCalendar();
    });
    renderCalendar();
  } catch { showToast('無法載入拜訪記錄'); }
}

// 保留供相容性（舊地方呼叫 renderVisits 時改為呼叫 renderCalendar）
function renderVisits() { renderCalendar(); }

function renderCalendar() {
  const today = new Date();
  const firstDay = new Date(calYear, calMonth, 1);
  const lastDay  = new Date(calYear, calMonth + 1, 0);
  const startDow = firstDay.getDay(); // 0=Sun

  // 月份標題
  $('calMonthTitle').textContent =
    `${calYear} 年 ${calMonth + 1} 月`;

  // 建立日期→拜訪 map（依業務篩選）
  const visitsFiltered = visitsOwnerFilter
    ? allVisits.filter(v => v.owner === visitsOwnerFilter)
    : allVisits;
  const visitMap = {};
  visitsFiltered.forEach(v => {
    if (!v.visitDate) return;
    (visitMap[v.visitDate] = visitMap[v.visitDate] || []).push(v);
  });

  const grid = $('calGrid');
  grid.innerHTML = '';

  // 前置空格（上月尾日）
  for (let i = 0; i < startDow; i++) {
    const prev = new Date(calYear, calMonth, -startDow + i + 1);
    grid.appendChild(makeCell(prev, visitMap, today, true));
  }
  // 本月
  for (let d = 1; d <= lastDay.getDate(); d++) {
    const date = new Date(calYear, calMonth, d);
    grid.appendChild(makeCell(date, visitMap, today, false));
  }
  // 後置空格（下月初）
  const totalCells = startDow + lastDay.getDate();
  const remainder  = totalCells % 7 === 0 ? 0 : 7 - (totalCells % 7);
  for (let i = 1; i <= remainder; i++) {
    const next = new Date(calYear, calMonth + 1, i);
    grid.appendChild(makeCell(next, visitMap, today, true));
  }
}

function makeCell(date, visitMap, today, otherMonth) {
  const cell = document.createElement('div');
  const dow  = date.getDay();
  const dateStr = `${date.getFullYear()}-${String(date.getMonth()+1).padStart(2,'0')}-${String(date.getDate()).padStart(2,'0')}`;
  const isToday = dateStr === `${today.getFullYear()}-${String(today.getMonth()+1).padStart(2,'0')}-${String(today.getDate()).padStart(2,'0')}`;

  let cls = 'cal-cell';
  if (otherMonth) cls += ' other-month';
  if (isToday)    cls += ' today';
  if (dow === 0)  cls += ' sunday';
  if (dow === 6)  cls += ' saturday';
  cell.className = cls;

  // 日期數字
  const dateDiv = document.createElement('div');
  dateDiv.className = 'cal-date';
  dateDiv.textContent = date.getDate();
  cell.appendChild(dateDiv);

  // 拜訪記錄
  const visitsDiv = document.createElement('div');
  visitsDiv.className = 'cal-visits';
  const dayVisits = visitMap[dateStr] || [];
  const MAX_SHOW = 3;
  dayVisits.slice(0, MAX_SHOW).forEach(v => {
    const contact = allContacts.find(c => c.id === v.contactId);
    const name = contact ? contact.name : v.contactName || '';
    const company = contact?.company || '';
    const vt = v.visitType || '親訪';
    const badge = document.createElement('div');
    badge.className = `cal-visit-badge vt-${vt}`;
    badge.title = `${vt}｜${name}${company ? '・' + company : ''}\n${v.topic || ''}`;
    badge.innerHTML = `<span class="badge-type">${escapeHtml(vt)}</span>${escapeHtml(name)}${company ? '・' + escapeHtml(company) : ''}`;
    badge.addEventListener('click', e => { e.stopPropagation(); openVisitView(v.id); });
    visitsDiv.appendChild(badge);
  });
  if (dayVisits.length > MAX_SHOW) {
    const more = document.createElement('div');
    more.className = 'cal-more';
    more.textContent = `+${dayVisits.length - MAX_SHOW} 筆`;
    more.addEventListener('click', e => { e.stopPropagation(); openAllVisitsOfDay(dateStr, dayVisits); });
    visitsDiv.appendChild(more);
  }
  cell.appendChild(visitsDiv);

  // + 新增按鈕
  const addBtn = document.createElement('button');
  addBtn.className = 'cal-add-btn';
  addBtn.textContent = '+';
  addBtn.title = '新增此日拜訪記錄';
  addBtn.addEventListener('click', e => {
    e.stopPropagation();
    openVisitModalOnDate(dateStr);
  });
  cell.appendChild(addBtn);

  return cell;
}

// 點格子內 +，帶入指定日期開啟 Modal
function openVisitModalOnDate(dateStr) {
  if (allContacts.length === 0) {
    loadContacts().then(() => { openVisitModal(); $v('visitDate').value = dateStr; });
  } else {
    openVisitModal();
    $v('visitDate').value = dateStr;
  }
}

// 超過 3 筆：展示當日所有記錄（重用 openVisitView 流程，先用 toast 提示）
function openAllVisitsOfDay(dateStr, visits) {
  // 簡單：把當天的用一個輕量 overlay 列表展示
  // 用現有 visitViewOverlay 方式，點擊各筆再開詳情
  const list = visits.map(v => {
    const contact = allContacts.find(c => c.id === v.contactId);
    const name = contact ? contact.name : v.contactName || '';
    return `<div class="day-visit-row" data-id="${escapeHtml(v.id)}">
      <span class="visit-type-badge">${escapeHtml(v.visitType||'親訪')}</span>
      <span style="font-weight:600;margin:0 6px">${escapeHtml(name)}</span>
      <span style="color:#555">${escapeHtml(v.topic||'')}</span>
    </div>`;
  }).join('');
  const overlay = document.createElement('div');
  overlay.className = 'modal-overlay open';
  overlay.innerHTML = `<div class="modal modal-sm" style="width:420px">
    <div class="modal-header"><h2>${escapeHtml(dateStr)} 拜訪記錄</h2>
      <button class="modal-close" id="dayListClose">✕</button></div>
    <div class="modal-body" style="display:flex;flex-direction:column;gap:10px">${list}</div>
  </div>`;
  document.body.appendChild(overlay);
  overlay.querySelector('#dayListClose').addEventListener('click', () => overlay.remove());
  overlay.querySelectorAll('.day-visit-row').forEach(row => {
    row.style.cursor = 'pointer';
    row.style.padding = '8px 10px';
    row.style.borderRadius = '8px';
    row.style.transition = 'background .15s';
    row.addEventListener('mouseenter', () => row.style.background = '#f0f6ff');
    row.addEventListener('mouseleave', () => row.style.background = '');
    row.addEventListener('click', () => { overlay.remove(); openVisitView(row.dataset.id); });
  });
}

// 日曆導覽
$('calPrevBtn').addEventListener('click', () => {
  calMonth--;
  if (calMonth < 0) { calMonth = 11; calYear--; }
  renderCalendar();
});
$('calNextBtn').addEventListener('click', () => {
  calMonth++;
  if (calMonth > 11) { calMonth = 0; calYear++; }
  renderCalendar();
});
$('calTodayBtn').addEventListener('click', () => {
  calYear  = new Date().getFullYear();
  calMonth = new Date().getMonth();
  renderCalendar();
});

// 填充客戶公司搜尋輸入框（編輯時帶入預選值）
function populateCompanySelect(selectedCompany = '') {
  const inp = $v('visitCompanyInput');
  const hidden = $v('visitCompany');
  inp.value = selectedCompany;
  hidden.value = selectedCompany;
  $v('visitCompanyDropdown').classList.remove('open');
  if (selectedCompany) populateContactSelect(selectedCompany);
}

// 初始化公司關鍵字搜尋（只需執行一次）
function setupCompanySearch() {
  const inp      = $v('visitCompanyInput');
  const hidden   = $v('visitCompany');
  const dropdown = $v('visitCompanyDropdown');

  function getCompanies() {
    return [...new Set(allContacts.map(c => c.company).filter(Boolean))]
      .sort((a, b) => a.localeCompare(b, 'zh-TW'));
  }

  function showDropdown(list) {
    if (list.length === 0) { dropdown.innerHTML = ''; dropdown.classList.remove('open'); return; }
    dropdown.innerHTML = list.map(c =>
      `<div class="csd-item" data-val="${escapeHtml(c)}">${escapeHtml(c)}</div>`
    ).join('');
    dropdown.classList.add('open');
  }

  function selectCompany(val) {
    inp.value = val;
    hidden.value = val;
    dropdown.classList.remove('open');
    populateContactSelect(val);
  }

  inp.addEventListener('input', () => {
    const q = inp.value.trim().toLowerCase();
    hidden.value = '';        // 清空已選，等使用者從清單點選
    populateContactSelect('');
    const matches = q ? getCompanies().filter(c => c.toLowerCase().includes(q)) : getCompanies();
    showDropdown(matches);
  });

  inp.addEventListener('focus', () => {
    // 聚焦時若為空或尚未從清單選取，顯示全部清單
    if (!hidden.value) {
      const q = inp.value.trim().toLowerCase();
      const matches = q ? getCompanies().filter(c => c.toLowerCase().includes(q)) : getCompanies();
      showDropdown(matches);
    }
  });

  dropdown.addEventListener('mousedown', e => {
    // mousedown 在 blur 之前，避免 blur 先把 dropdown 關掉
    e.preventDefault();
    const item = e.target.closest('.csd-item');
    if (item) selectCompany(item.dataset.val);
  });

  inp.addEventListener('blur', () => {
    // 若輸入的文字不在清單內，清空（避免半輸入狀態）
    setTimeout(() => {
      dropdown.classList.remove('open');
      if (!hidden.value) { inp.value = ''; populateContactSelect(''); }
    }, 150);
  });
}

// 依公司填充聯絡人下拉選單
function populateContactSelect(company = '', selectedContactId = '') {
  const sel = $v('visitContactId');
  if (!company) {
    sel.innerHTML = '<option value="">-- 請先選擇客戶 --</option>';
    sel.disabled = true;
    return;
  }
  const contacts = allContacts.filter(c => c.company === company);
  sel.innerHTML = '<option value="">-- 請選擇聯絡人 --</option>';
  contacts.sort((a, b) => (a.name || '').localeCompare(b.name || '', 'zh-TW')).forEach(c => {
    const opt = document.createElement('option');
    opt.value = c.id;
    opt.textContent = c.name + (c.title ? `（${c.title}）` : '');
    if (c.id === selectedContactId) opt.selected = true;
    sel.appendChild(opt);
  });
  sel.disabled = false;
  // 若該公司只有一位聯絡人，自動選取
  if (contacts.length === 1) sel.value = contacts[0].id;
}

// 初始化搜尋（首次載入時執行）
setupCompanySearch();

// ── 商機類別 → 商品選單 ──────────────────────────────────
// 註：以下為「預設 fallback」。app 啟動時 loadProductCatalog() 會從 /api/product-catalog
//     取回 Admin 維護的目錄並覆寫這兩個變數；API 失敗則沿用此處寫死值，不會壞。
// Deal ID 規則：商品名稱 → { requires, url }（含已停用的商品，與伺服器 resolveDealIdRule 一致；由 loadProductCatalog 填入）
let DEAL_ID_RULES = {};
let OPP_PRODUCTS = {
  ERP: {
    '一般商品': [
      'SAP Public Cloud License',
      'SAP Private Cloud License',
      'ERP 顧問導入專案 PE',
      'ERP 顧問導入專案 PCE',
      'SAP CCFLEX',
      '其他',
    ],
    '─── License MA ───': [
      'SAP PCOE License MA',
      'SAP PCE License MA',
      'SAP PE License MA',
    ],
    '─── Service MA ───': [
      'Service MA（Basis）',
      'Service MA（AP）',
      'Service MA（Basis & AP）',
    ],
    '─── SAP 延伸解決方案 ───': [
      'SAP CRM',
      'SAP Analytics Cloud（SAC）',
      'SAP Customer Data Platform（CDP）',
      'SAP Engagement Cloud（Emarsys）',
    ],
  },
  ITS: {
    'ITS 產品': [
      'MES',
      'WMS',
      'ESG',
      'DMS',
    ],
  }
};

let PRODUCT_SUBSELS = {
  'SAP CCFLEX': ['C&S', 'A&O'],
};

// 從後端載入 Admin 維護的銷售商品目錄，衍生成上面兩個下拉變數（只取 enabled）。
// 與 lib/productCatalog.js 的 deriveDropdowns 邏輯一致。失敗則保留寫死 fallback。
async function loadProductCatalog() {
  try {
    const res = await fetch('/api/product-catalog');
    if (!res.ok) return;
    const cat = await res.json();
    const bus = cat && cat.bus;
    if (!bus || typeof bus !== 'object') return;
    const opp = {}, subs = {};
    for (const bu of Object.keys(bus)) {
      const groups = Array.isArray(bus[bu]) ? bus[bu] : [];
      const out = {};
      for (const g of groups) {
        if (!g || g.enabled === false) continue;
        const names = (g.items || []).filter(it => it && it.enabled !== false).map(it => it.name);
        if (names.length) out[g.group] = names;
        for (const it of (g.items || [])) {
          if (it && it.enabled !== false && Array.isArray(it.subs) && it.subs.length) subs[it.name] = it.subs.slice();
        }
      }
      opp[bu] = out;
    }
    OPP_PRODUCTS = opp;
    PRODUCT_SUBSELS = subs;
    const rules = Object.create(null);   // 商品名稱是管理員輸入：用無原型物件，避免名稱撞到 constructor／__proto__ 等
    for (const bu of Object.keys(bus)) {
      for (const g of (Array.isArray(bus[bu]) ? bus[bu] : [])) {
        for (const it of ((g && g.items) || [])) {
          if (!it || typeof it.name !== 'string' || !it.name) continue;
          const r = rules[it.name] || (rules[it.name] = { requires: false, url: '' });
          if (it.requiresDealId === true) { r.requires = true; if (!r.url && typeof it.dealRegisterUrl === 'string') r.url = it.dealRegisterUrl; }
        }
      }
    }
    DEAL_ID_RULES = rules;
    ['opp', 'cOpp', 'oppEdit'].forEach(k => { try { dealIdRefresh(k); } catch (e) { /* 表單尚未就緒 */ } });
  } catch (e) { /* 保留 fallback */ }
}

$v('oppCategory').addEventListener('change', function () {
  const cat = this.value;
  const pg = $v('oppProductGroup');
  const ps = $v('oppProduct');
  ps.innerHTML = '<option value="">-- 請選擇 --</option>';
  const subSel = $v('oppProductSub');
  if (subSel) { subSel.style.display = 'none'; subSel.innerHTML = '<option value="">-- 請選擇類型 --</option>'; }
  const catData = OPP_PRODUCTS[cat];
  const groups = catData && typeof catData === 'object' && !Array.isArray(catData) ? catData : null;
  const hasItems = groups && Object.values(groups).some(arr => arr.length > 0);
  if (hasItems) {
    Object.entries(groups).forEach(([groupLabel, items]) => {
      if (!items.length) return;
      const grp = document.createElement('optgroup');
      grp.label = groupLabel;
      items.forEach(p => {
        const o = document.createElement('option');
        o.value = p; o.textContent = p;
        grp.appendChild(o);
      });
      ps.appendChild(grp);
    });
    pg.style.display = '';
  } else {
    pg.style.display = 'none';
  }
});

// ── 拜訪 Modal Tab 切換 ───────────────────────────────────
document.querySelectorAll('[data-vtab]').forEach(btn => {
  btn.addEventListener('click', function () {
    document.querySelectorAll('[data-vtab]').forEach(b => b.classList.remove('active'));
    this.classList.add('active');
    const target = this.dataset.vtab;
    ['vtab-visit', 'vtab-opportunity'].forEach(id => {
      $v(id).style.display = id === target ? '' : 'none';
    });
  });
});

function resetVisitModalTabs() {
  document.querySelectorAll('[data-vtab]').forEach(b => b.classList.remove('active'));
  const first = document.querySelector('[data-vtab="vtab-visit"]');
  if (first) first.classList.add('active');
  $v('vtab-visit').style.display = '';
  $v('vtab-opportunity').style.display = 'none';
  // reset opportunity fields
  $v('oppCategory').value = '';
  $v('oppProduct').innerHTML = '<option value="">-- 請選擇 --</option>';
  $v('oppProductGroup').style.display = 'none';
  const _sub3 = $v('oppProductSub'); if (_sub3) { _sub3.style.display = 'none'; _sub3.innerHTML = '<option value="">-- 請選擇類型 --</option>'; }
  $v('oppAmount').value = '';
  $v('oppExpectedDate').value = '';
  $v('oppDescription').value = '';
  dealIdSet('opp', '');
}

// 開啟新增/編輯 Modal
function openVisitModal(visit = null) {
  _visitOppId = '';   // 一般拜訪不綁商機（商機日報走 openOppReport）
  $v('visitForm').reset();
  $v('visitId').value = '';
  $v('visitDate').value = new Date().toISOString().slice(0, 10);
  resetVisitModalTabs();
  // 商機 Tab 的 BU 下拉
  setupBuSelector('oppBu', 'oppBuGroup', visit?.bu);

  if (visit) {
    const contact = allContacts.find(c => c.id === visit.contactId);
    const company = contact?.company || '';
    populateCompanySelect(company);
    populateContactSelect(company, visit.contactId || '');
    $v('visitModalTitle').textContent = '編輯拜訪記錄';
    $v('visitId').value = visit.id;
    $v('visitDate').value = visit.visitDate || '';
    $v('visitType').value = visit.visitType || '親訪';
    $v('visitTopic').value = visit.topic || '';
    $v('visitContent').value = visit.content || '';
    $v('visitNextAction').value = visit.nextAction || '';
  } else {
    populateCompanySelect();
    populateContactSelect();
    $v('visitModalTitle').textContent = '新增拜訪記錄';
  }
  $v('visitModalOverlay').classList.add('open');
}

function closeVisitModal() { $v('visitModalOverlay').classList.remove('open'); }

// 儲存拜訪記錄（+ 商機）
$v('visitSaveBtn').addEventListener('click', async () => {
  const contactId = $v('visitContactId').value;
  const topic = $v('visitTopic').value.trim();
  const visitDate = $v('visitDate').value;
  if (!contactId) { showToast('請選擇聯絡人'); return; }
  if (!visitDate) { showToast('請填入拜訪日期'); return; }
  if (!topic)     { showToast('請填入拜訪主題'); return; }
  if (!_visitOppId && $v('oppCategory').value && !$v('oppExpectedDate').value) {
    showToast('填了商機類別就必須填預計成交日期'); return;
  }
  // Deal ID：在儲存拜訪之前先檢查（拜訪與商機是兩次請求，先存拜訪再發現商機被擋會留下半套資料）
  if (!_visitOppId && $v('oppCategory').value && !dealIdValidate('opp')) return;

  const contact = allContacts.find(c => c.id === contactId);
  const visitPayload = {
    contactId,
    contactName: contact ? contact.name : '',
    visitDate,
    visitType: $v('visitType').value,
    topic,
    content: $v('visitContent').value.trim(),
    nextAction: $v('visitNextAction').value.trim(),
    bu: ($v('oppBu') && $v('oppBu').value) || undefined,
    oppId: _visitOppId || undefined,   // ⭐ 商機日報：綁定該商機
  };

  const id = $v('visitId').value;
  try {
    let visitId = id;
    if (id) {
      await fetch(`${API}/visits/${id}`, { method: 'PUT', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(visitPayload) });
    } else {
      const r = await fetch(`${API}/visits`, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(visitPayload) });
      const saved = await r.json().catch(() => ({}));
      if (!r.ok) { showToast(saved.error || '儲存失敗，請重試'); return; }
      visitId = saved.id;
    }

    // ⭐ 商機日報模式（綁了既有商機）→ 不再同步建立新商機
    const oppCat = _visitOppId ? '' : $v('oppCategory').value;
    if (oppCat) {
      const oppPayload = {
        contactId,
        contactName: contact ? contact.name : '',
        company: contact ? (contact.company || '') : '',
        category: oppCat,
        product: getProductValue('oppProduct', 'oppProductCustom', 'oppProductSub'),
        amount: $v('oppAmount').value,
        expectedDate: $v('oppExpectedDate').value,
        description: $v('oppDescription').value.trim(),
        visitId,
        bu: ($v('oppBu') && $v('oppBu').value) || undefined,
      };
      const _dlV = dealIdValue('opp'); if (_dlV) oppPayload.dealId = _dlV;
      const _rV = await fetch(`${API}/opportunities`, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(oppPayload) });
      if (!_rV.ok) {   // 拜訪已存、商機被伺服器擋下：明講，避免使用者以為商機也建好了
        const _eV = await _rV.json().catch(() => ({}));
        showToast('拜訪記錄已儲存，但商機未建立：' + (_eV.error || '請重試'));
        closeVisitModal(); loadVisits(); return;
      }
      await loadOpportunities();
      updateStatCards();
      showToast(id ? '已更新拜訪記錄' : '已新增拜訪記錄 及 商機（Pipeline）');
    } else {
      showToast(_visitOppId ? '✅ 已新增商機日報' : (id ? '已更新拜訪記錄' : '已新增拜訪記錄'));
    }

    const wasOppReport = !!_visitOppId;
    _visitOppId = '';
    closeVisitModal();
    loadVisits();
    if (wasOppReport) loadOpportunities();
    if (currentSection === null) renderDashboardCharts();
  } catch { showToast('儲存失敗，請重試'); }
});

$v('addVisitBtn').addEventListener('click', () => {
  if (allContacts.length === 0) loadContacts().then(openVisitModal);
  else openVisitModal();
});
$v('visitModalClose').addEventListener('click', closeVisitModal);
$v('visitCancelBtn').addEventListener('click', closeVisitModal);

// 檢視拜訪記錄
function openVisitView(id) {
  const v = allVisits.find(x => x.id === id);
  if (!v) return;
  currentVisitId = id;
  const contact = allContacts.find(c => c.id === v.contactId);
  const contactLabel = contact
    ? `${escapeHtml(contact.name)}${contact.company ? '<span class="visit-contact-co" style="font-size:13px;margin-left:6px">' + escapeHtml(contact.company) + '</span>' : ''}`
    : escapeHtml(v.contactName) || '-';
  $v('visitViewTitle').textContent = v.topic || '拜訪記錄';
  $v('visitViewBody').innerHTML = `
    <div class="view-section">
      <div class="view-row"><span class="view-label">日期</span><span class="view-value">${escapeHtml(v.visitDate) || '-'}</span></div>
      <div class="view-row"><span class="view-label">方式</span><span class="view-value">${escapeHtml(v.visitType) || '-'}</span></div>
      <div class="view-row"><span class="view-label">聯絡人</span><span class="view-value">${contactLabel}</span></div>
      <div class="view-row"><span class="view-label">主題</span><span class="view-value" style="font-weight:700">${escapeHtml(v.topic) || '-'}</span></div>
    </div>
    ${v.content ? `<div class="view-section"><div class="view-section-title">會談內容</div><div class="visit-detail-content" style="font-size:14px;line-height:1.7;white-space:pre-wrap">${escapeHtml(v.content)}</div></div>` : ''}
    ${v.nextAction ? `<div class="view-section"><div class="view-section-title">下一步行動</div><div class="visit-detail-next" style="font-size:14px;font-weight:600;line-height:1.7;white-space:pre-wrap">${escapeHtml(v.nextAction)}</div></div>` : ''}`;
  $v('visitViewOverlay').classList.add('open');
}

$v('visitViewClose').addEventListener('click', () => $v('visitViewOverlay').classList.remove('open'));
$v('visitViewEditBtn').addEventListener('click', () => {
  $v('visitViewOverlay').classList.remove('open');
  const v = allVisits.find(x => x.id === currentVisitId);
  if (v) openVisitModal(v);
});
$v('visitViewDeleteBtn').addEventListener('click', () => {
  $v('visitViewOverlay').classList.remove('open');
  $v('visitConfirmOverlay').classList.add('open');
});
$v('visitConfirmCancel').addEventListener('click', () => $v('visitConfirmOverlay').classList.remove('open'));
$v('visitConfirmDelete').addEventListener('click', async () => {
  try {
    await fetch(`${API}/visits/${currentVisitId}`, { method: 'DELETE' });
    showToast('已刪除拜訪記錄');
    $v('visitConfirmOverlay').classList.remove('open');
    loadVisits();
  } catch { showToast('刪除失敗，請重試'); }
});

// ── 商機推進看板（Kanban）────────────────────────────────
const KANBAN_STAGES = [
  { key:'D',   label:'D｜靜止中',  color:'#9e9e9e' },
  { key:'C',   label:'C｜Pipeline',color:'#1a73e8' },
  { key:'B',   label:'B｜Upside',  color:'#f57c00' },
  { key:'A',   label:'A｜Commit',  color:'#d32f2f' },
  { key:'Won', label:'🏆 Won',     color:'#1e8e3e' },
];

let dragOppId = null;

// 一筆商機歸屬哪一年：Won→成交日；其他→預計簽約日；兩者皆空→建立日 fallback
function oppKanbanYear(o) {
  const d = o.stage === 'Won' ? (o.achievedDate || o.createdAt) : (o.expectedDate || o.createdAt);
  if (!d) return null;
  const y = new Date(d).getFullYear();
  return isNaN(y) ? null : y;
}

// 依現有資料動態填年份下拉（新到舊），保留先前選擇
function populateKanbanYears() {
  const sel = $('kanbanYearSel');
  if (!sel) return;
  const years = new Set();
  allOpportunities.forEach(o => { const y = oppKanbanYear(o); if (y) years.add(y); });
  const sorted = [...years].sort((a, b) => b - a);
  sel.innerHTML = '<option value="">全部年份</option>' +
    sorted.map(y => `<option value="${y}">${y} 年</option>`).join('');
  // 若先前選的年份仍存在就保留，否則重置為「全部」
  if (kanbanYearFilter && sorted.includes(parseInt(kanbanYearFilter))) {
    sel.value = kanbanYearFilter;
  } else {
    sel.value = '';
    kanbanYearFilter = '';
  }
}

// 綁定搜尋框 + 清除鈕 + 年份下拉事件（用 dataset.bound 避免重複綁）
function bindKanbanControls() {
  const input = $('kanbanSearchInput');
  const clear = $('kanbanSearchClear');
  const yearSel = $('kanbanYearSel');
  if (input && !input.dataset.bound) {
    input.dataset.bound = '1';
    input.addEventListener('input', e => {
      kanbanSearchKw = e.target.value.trim();
      if (clear) clear.style.display = kanbanSearchKw ? '' : 'none';
      renderKanban();
    });
  }
  if (clear && !clear.dataset.bound) {
    clear.dataset.bound = '1';
    clear.addEventListener('click', () => {
      if (input) input.value = '';
      kanbanSearchKw = '';
      clear.style.display = 'none';
      renderKanban();
      if (input) input.focus();
    });
  }
  if (yearSel && !yearSel.dataset.bound) {
    yearSel.dataset.bound = '1';
    yearSel.addEventListener('change', e => {
      kanbanYearFilter = e.target.value;
      renderKanban();
    });
  }
}

// 更新右上角結果提示
function updateKanbanResultHint(count) {
  const hint = $('kanbanResultHint');
  if (!hint) return;
  const bits = [];
  if (kanbanSearchKw)   bits.push(`「${kanbanSearchKw}」`);
  if (kanbanYearFilter) bits.push(`${kanbanYearFilter} 年`);
  if (kanbanOwnerFilter) {
    bits.push((_ownerMapCache && _ownerMapCache[kanbanOwnerFilter]) || kanbanOwnerFilter);
  }
  hint.innerHTML = bits.length
    ? `篩選：${bits.map(escapeHtml).join('・')} → 共 <b style="color:#1a73e8">${count}</b> 筆`
    : `共 <b style="color:#1a73e8">${count}</b> 筆商機`;
}

async function loadPipelineView() {
  await Promise.all([loadOpportunities(), loadOwnerMap(), loadKeyAccounts()]);
  buildOwnerSelect('kanbanOwnerSel', 'kanbanOwnerWrap', kanbanOwnerFilter, () => {
    kanbanOwnerFilter = $('kanbanOwnerSel').value;
    renderKanban();
  });
  populateKanbanYears();
  bindKanbanControls();
  renderKanban();
}

function renderKanban() {
  // 看板每欄有金額與筆數合計 → 必須排除他人的 KA 共享商機，否則會灌進自己的數字
  let activeOpps = kanbanOwnerFilter
    ? ownScopeOpps().filter(o => o.owner === kanbanOwnerFilter)
    : ownScopeOpps();

  // 年份篩選（Won→成交日；其他→預計簽約日；皆空→建立日）
  if (kanbanYearFilter) {
    const yr = parseInt(kanbanYearFilter);
    activeOpps = activeOpps.filter(o => oppKanbanYear(o) === yr);
  }

  // 名稱搜尋（公司 / 聯絡人 / 案名 / BU，大小寫不分、部分比對）
  if (kanbanSearchKw) {
    const kw = kanbanSearchKw.toLowerCase();
    activeOpps = activeOpps.filter(o =>
      (o.company || '').toLowerCase().includes(kw) ||
      (o.contactName || '').toLowerCase().includes(kw) ||
      (o.product || '').toLowerCase().includes(kw) ||
      (o.category || '').toLowerCase().includes(kw)
    );
  }

  updateKanbanResultHint(activeOpps.length);

  // 卡片「業務」：目前看得到的商機屬於 2 位以上不同業務時才顯示（只看自己的商機時是多餘的）
  _kanbanShowOwner = new Set(ownScopeOpps().map(o => o.owner).filter(Boolean)).size >= 2;

  KANBAN_STAGES.forEach(({ key }) => {
    const stageOpps = activeOpps.filter(o => o.stage === key);
    const total = stageOpps.reduce((s, o) => s + (parseFloat(o.amount) || 0), 0);

    $('kanbanBadge' + key).textContent = stageOpps.length;
    $('kanbanTotal' + key).innerHTML =
      '$' + total.toLocaleString() + '<span class="kanban-col-total-label">K</span>';

    const container = $('kanbanCards' + key);
    container.innerHTML = '';

    if (stageOpps.length === 0) {
      container.innerHTML = '<div class="kanban-empty-col">尚無商機</div>';
    } else {
      stageOpps
        .sort((a, b) => (parseFloat(b.amount)||0) - (parseFloat(a.amount)||0))
        .forEach(o => container.appendChild(buildKanbanCard(o)));
    }

    // Drag-and-drop 事件（用 AbortController 避免 renderKanban 多次呼叫疊加監聽器）
    if (container._dndController) container._dndController.abort();
    container._dndController = new AbortController();
    const sig = { signal: container._dndController.signal };

    container.addEventListener('dragover', e => {
      e.preventDefault();
      container.classList.add('drag-over');
    }, sig);
    container.addEventListener('dragleave', () => container.classList.remove('drag-over'), sig);
    container.addEventListener('drop', async e => {
      e.preventDefault();
      container.classList.remove('drag-over');
      if (!dragOppId) return;
      const newStage = container.dataset.stage;
      const opp = allOpportunities.find(x => x.id === dragOppId);
      if (!opp || opp.stage === newStage) return;
      try {
        const body = { stage: newStage };
        if (newStage === 'Won' && !opp.achievedDate) {
          body.achievedDate = new Date().toISOString().slice(0, 10);
        }
        const r = await oppPutWithTerm(dragOppId, body, opp, opp.product);
        if (r === null) return;   // 成交期間視窗取消：不改階段，卡片留在原欄
        if (!r.ok) {
          const err = await r.json().catch(() => ({}));
          showToast('❌ 更新失敗：' + (err.error || r.status));
          return;
        }
        // 先在記憶體直接更新，保證 renderKanban 立即看到新狀態
        Object.assign(opp, body);
        renderKanban();
        updateStatCards();
        renderDashboardCharts();
        if (newStage === 'Won') {
          celebrateWon(opp);
          setTimeout(() => promptConvertToCustomer(opp), 3600);
        } else {
          const stageLabel = KANBAN_STAGES.find(s => s.key === newStage)?.label.split('｜')[1] || newStage;
          showToast(`✅ 已移至 ${newStage}｜${stageLabel}`);
        }
        // 背景同步，確保資料一致
        loadOpportunities();
      } catch (err) { showToast('❌ 網路錯誤，請重試'); }
    }, sig);
  });
}

// ── 成交入口共用（MA_TRACKING）：License／MA 商品變 Won 時先跳「服務期間」視窗，伺服器回 TERM_REQUIRED／TERM_INVALID 也開同一個視窗 ──
// 回傳 Response；null＝使用者取消（不改階段）。功能未啟用（ITTSMaTasks.enabled() 為假）＝與直接 fetch 完全相同。
async function oppPutWithTerm(id, body, opp, product) {
  const M = window.ITTSMaTasks;
  const doPut = b => fetch(`${API}/opportunities/${id}`, { method: 'PUT', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(b) });
  if (!(body && body.stage === 'Won' && M && M.enabled())) return doPut(body);
  let extra = await M.wonTerm(opp, { product });
  if (extra === null) return null;
  for (let i = 0; i < 4; i++) {
    const r = await doPut(Object.assign({}, body, extra));
    if (r.ok) { M.refreshSoon(); try { _refreshBell(); } catch (_) { /* ignore */ } return r; }   // 成交會建立任務卡與通知：首頁待辦與鈴鐺跟著更新
    const e = await r.clone().json().catch(() => ({}));
    if (e.code !== 'TERM_REQUIRED' && e.code !== 'TERM_INVALID') return r;
    extra = await M.wonTerm(opp, { product, force: true, message: e.error, prefill: extra });
    if (extra === null) return null;
  }
  return doPut(Object.assign({}, body, extra));
}

// ── 簽約慶祝動畫 ─────────────────────────────────────────
function celebrateWon(opp) {
  const overlay = document.getElementById('wonCelebration');
  const card    = document.getElementById('wonCelebCard');
  const canvas  = document.getElementById('wonConfettiCanvas');
  if (!overlay || !card || !canvas) return;

  // 填入商機資訊
  document.getElementById('wonCelebCompany').textContent = opp.company || '';
  const amt = opp.amount ? `合約金額：$${Number(opp.amount).toLocaleString()} K` : '';
  document.getElementById('wonCelebAmount').textContent = amt;

  // 顯示 overlay
  overlay.style.display = '';
  card.className = '';
  void card.offsetWidth; // reflow
  card.className = 'won-celeb-in';

  // Canvas confetti
  const ctx = canvas.getContext('2d');
  canvas.width  = window.innerWidth;
  canvas.height = window.innerHeight;
  const COLORS = ['#1e8e3e','#34a853','#fbbc04','#ea4335','#4285f4','#ff6d00','#ab47bc'];
  const pieces = Array.from({ length: 120 }, () => ({
    x: Math.random() * canvas.width,
    y: Math.random() * canvas.height - canvas.height,
    w: 8 + Math.random() * 10,
    h: 14 + Math.random() * 10,
    color: COLORS[Math.floor(Math.random() * COLORS.length)],
    rot: Math.random() * 360,
    vx: (Math.random() - .5) * 3,
    vy: 3 + Math.random() * 5,
    vr: (Math.random() - .5) * 8,
    alpha: 1,
  }));

  let frame, start = null;
  const DURATION = 3200; // ms

  function draw(ts) {
    if (!start) start = ts;
    const elapsed = ts - start;
    ctx.clearRect(0, 0, canvas.width, canvas.height);
    pieces.forEach(p => {
      p.x  += p.vx;
      p.y  += p.vy;
      p.vy += 0.12; // gravity
      p.rot += p.vr;
      if (elapsed > DURATION * .6) p.alpha = Math.max(0, p.alpha - .02);
      ctx.save();
      ctx.globalAlpha = p.alpha;
      ctx.translate(p.x + p.w / 2, p.y + p.h / 2);
      ctx.rotate(p.rot * Math.PI / 180);
      ctx.fillStyle = p.color;
      ctx.fillRect(-p.w / 2, -p.h / 2, p.w, p.h);
      ctx.restore();
    });
    if (elapsed < DURATION) {
      frame = requestAnimationFrame(draw);
    } else {
      ctx.clearRect(0, 0, canvas.width, canvas.height);
      // 關閉彈窗
      card.className = 'won-celeb-out';
      setTimeout(() => { overlay.style.display = 'none'; card.className = ''; }, 400);
    }
  }
  cancelAnimationFrame(frame);
  frame = requestAnimationFrame(draw);

  // 點擊提早關閉
  overlay.style.pointerEvents = 'auto';
  overlay.onclick = () => {
    cancelAnimationFrame(frame);
    ctx.clearRect(0, 0, canvas.width, canvas.height);
    card.className = 'won-celeb-out';
    setTimeout(() => { overlay.style.display = 'none'; card.className = ''; overlay.style.pointerEvents = 'none'; overlay.onclick = null; }, 400);
  };
}

// ── 成交後自動提示轉換為我的客戶 ─────────────────────────
async function promptConvertToCustomer(opp) {
  if (!opp || !opp.company) return;

  // 確保 allContacts 已載入
  if (allContacts.length === 0) {
    try {
      const r = await fetch(`${API}/contacts`);
      if (r.ok) allContacts = await r.json();
    } catch { return; }
  }

  // 確認此公司是否仍有「潛在客戶」身份的名片
  const companyContacts = allContacts.filter(c => c.company === opp.company);
  const hasProspects = companyContacts.some(c => c.customerType !== 'customer');
  if (!hasProspects) return; // 已全部是我的客戶，略過

  // 找到關聯名片（優先用 contactId，次選同公司第一筆）
  const linkedContact = allContacts.find(c => c.id === opp.contactId) || companyContacts[0];
  if (!linkedContact) return;

  // 顯示 ERP / ITS / MDM / CRM / 資安 選擇對話框
  document.querySelectorAll('.product-line-overlay').forEach(el => el.remove());
  const overlay = document.createElement('div');
  overlay.className = 'product-line-overlay';
  overlay.innerHTML = `
    <div class="product-line-modal">
      <div class="product-line-title">🎉 轉換為我的客戶</div>
      <div class="product-line-sub">「${escapeHtml(opp.company)}」已成交！<br>請選擇客戶類別，系統將自動更新該公司所有名片狀態。</div>
      <div class="product-line-options">
        <button class="pl-btn pl-erp" data-pl="ERP">ERP 客戶</button>
        <button class="pl-btn pl-its" data-pl="ITS">ITS 客戶</button>
        <button class="pl-btn pl-crm" data-pl="CRM">CRM 客戶</button>
        <button class="pl-btn pl-mdm" data-pl="MDM">MDM 客戶</button>
        <button class="pl-btn pl-sec" data-pl="資安">資安 客戶</button>
      </div>
      <button class="pl-cancel">稍後再設定</button>
    </div>`;
  document.body.appendChild(overlay);
  overlay.querySelectorAll('.pl-btn').forEach(btn => {
    btn.addEventListener('click', async () => {
      const pl = btn.dataset.pl;
      overlay.remove();
      await setCustomerType(linkedContact.id, 'customer', pl);
    });
  });
  overlay.querySelector('.pl-cancel').addEventListener('click', () => overlay.remove());
}

let _kanbanShowOwner = false; // renderKanban 每次重算

// 建立日期（台北時區 YYYY-MM-DD）；缺欄位或無法解析回空字串（卡片就不顯示，不出現 Invalid Date）
function kanbanCreatedDate(o) {
  if (!o || !o.createdAt) return '';
  const d = new Date(o.createdAt);
  if (isNaN(d.getTime())) return '';
  try { return new Intl.DateTimeFormat('en-CA', { timeZone: 'Asia/Taipei', year: 'numeric', month: '2-digit', day: '2-digit' }).format(d); }
  catch { return ''; }
}

function buildKanbanCard(o) {
  const card = document.createElement('div');
  const isWon = o.stage === 'Won';
  card.className = 'kanban-card' + (isWon ? ' kanban-card-won' : '');
  card.draggable = !isWon; // Won 卡片不可再拖移
  card.dataset.id = o.id;

  const amt  = o.amount ? '$' + Number(o.amount).toLocaleString() : '金額未填';
  const cat  = o.category ? `<span class="kanban-card-cat">${escapeHtml(o.category)}</span>` : '';
  const prod = o.product  ? `<div class="kanban-card-product" title="${escapeHtml(o.product)}">${escapeHtml(o.product)}</div>` : '';
  const amtStyle = o.amount ? '' : 'color:#bbb;font-weight:400';

  // Won 顯示成交日；其他顯示預計結案日
  const dateLabel = isWon
    ? (o.achievedDate ? `🏆 ${o.achievedDate}` : '🏆 已成交')
    : (o.expectedDate || '');

  // 預期成交日逾期警示
  const isOverdueExpected = !isWon && o.expectedDate &&
    new Date(o.expectedDate) < new Date(new Date().toDateString());
  const overdueTag = isOverdueExpected
    ? `<div class="kanban-card-overdue">⚠️ 已逾預期成交日</div>`
    : '';

  card.innerHTML = `
    <div class="kanban-card-company">${kaCompanyMark(o.company)}${escapeHtml(o.company) || '（未填公司）'}</div>
    <div class="kanban-card-contact">${escapeHtml(o.contactName) || ''}</div>
    ${cat}${prod}${overdueTag}
    <div class="kanban-card-footer">
      <span class="kanban-card-amount" style="${amtStyle}">${escapeHtml(amt)} K</span>
      <span class="kanban-card-date" style="${isOverdueExpected ? 'color:#e74c3c;font-weight:600' : ''}">${escapeHtml(dateLabel)}</span>
    </div>
    <div class="kanban-card-edit-hint">點擊編輯</div>`;
  // 業務（多位業務時）＋建立日期；textContent 寫入，缺資料就不顯示該段
  {
    const ownerTxt = _kanbanShowOwner
      ? ((_ownerMapCache && _ownerMapCache[o.owner]) || o.ownerDisplayName || o.owner || '') : '';
    const createdTxt = kanbanCreatedDate(o);
    if (ownerTxt || createdTxt) {
      const meta = document.createElement('div');
      meta.className = 'kanban-card-meta';
      if (ownerTxt) {
        const a = document.createElement('span');
        a.className = 'kanban-card-meta-owner';
        a.textContent = '業務：' + ownerTxt;
        a.title = '業務：' + ownerTxt;
        meta.appendChild(a);
      }
      if (createdTxt) {
        const b = document.createElement('span');
        b.className = 'kanban-card-meta-created';
        b.textContent = '建立：' + createdTxt;
        meta.appendChild(b);
      }
      card.insertBefore(meta, card.querySelector('.kanban-card-footer'));
    }
  }
  // 已連結的報價單張數（報價單的 oppId；沒有連結的商機沒有這個欄位）
  if (o.linkedQuoteCount) {
    const qn = document.createElement('div');
    qn.className = 'kanban-card-quotes';
    qn.title = '已連結 ' + o.linkedQuoteCount + ' 張報價單';
    qn.style.cssText = 'font-size:11px;color:#6b7686;margin-top:4px';
    qn.textContent = '📄 報價單 ' + o.linkedQuoteCount + ' 張';
    card.insertBefore(qn, card.querySelector('.kanban-card-edit-hint'));
  }

  // Deal ID（有值才顯示；textContent 寫入，不經 HTML）
  if (o.dealId) {
    const di = document.createElement('div');
    di.className = 'kanban-card-dealid';
    di.title = 'SAP Deal ID：' + o.dealId;
    di.textContent = 'SAP Deal ID：' + o.dealId;
    card.insertBefore(di, card.querySelector('.kanban-card-edit-hint'));
  }

  if (!isWon) {
    card.addEventListener('dragstart', () => {
      dragOppId = o.id;
      setTimeout(() => card.classList.add('dragging'), 0);
    });
    card.addEventListener('dragend', () => {
      dragOppId = null;
      card.classList.remove('dragging');
    });
  }
  // 點擊開啟編輯（拖曳時不觸發）
  card.addEventListener('click', () => {
    if (dragOppId) return;
    openOppEdit(o.id);
  });

  return card;
}

// ── 商機編輯 Modal ────────────────────────────────────────
// ⭐ 商機 modal 在「新增 / 編輯」兩種模式間切換（同一個 oppEditOverlay 共用）
function _setOppModalMode(mode) {
  const isCreate = mode === 'create';
  const title = $('oppEditTitle'); if (title) title.textContent = isCreate ? '新增商機' : '編輯商機';
  // 聯絡人：新增用下拉挑選、編輯維持唯讀文字
  const cText = $('oppEditContact');       if (cText) cText.style.display = isCreate ? 'none' : '';
  const cSel  = $('oppEditContactSelect'); if (cSel)  cSel.style.display  = isCreate ? '' : 'none';
  // 以下欄位／按鈕只在「既有案件」才有意義 → 新增模式隱藏
  const hideOnCreate = (el) => { const g = el && el.closest('.form-group'); if (g) g.style.display = isCreate ? 'none' : ''; };
  hideOnCreate($('oppEditStage'));
  hideOnCreate($('oppEditBusinessType'));   // 後端建立時自動分類，避免誤以為手動設定有效
  if ($('oppEditAchievedDateGroup')) $('oppEditAchievedDateGroup').style.display = 'none';
  // 刪除鈕：秘書（唯讀）、行銷等無刪除權限的角色不顯示；角色清單與伺服器 OPP_DELETE_ROLES 一致（最終仍以伺服器判斷，403 會顯示原因）
  const _canDelOpp = ['user', 'manager1', 'manager2', 'executive', 'admin', 'groupsales'].includes((typeof userPermissions !== 'undefined' && userPermissions && userPermissions.role) || window._myRole || '');
  if ($('oppEditDelete')) $('oppEditDelete').style.display = (isCreate || !_canDelOpp) ? 'none' : '';
  if ($('oppWinRateBtn')) $('oppWinRateBtn').style.display = isCreate ? 'none' : '';
  const panel = $('oppWinRatePanel'); if (panel) panel.style.display = 'none';
  if (isCreate) { const qr = $('oppEditQuoteRow'); if (qr) qr.style.display = 'none'; }   // 報價單列只在既有商機才有意義
}

// ⭐ 從「Key Account」頁直接為某客戶新增商機（點客戶 → 新增商機）
function openOppCreate(company) {
  setOppEditReadonly(false);                       // 清掉上次跨部門檢視留下的唯讀狀態
  const bar = $('oppKaBar'); if (bar) { bar.style.display = 'none'; bar.innerHTML = ''; }
  _setOppModalMode('create');

  $('oppEditId').value      = '';                  // 空 id = 新增模式
  $('oppEditCompany').value = company || '';
  $('oppEditStage').value   = 'C';                 // 後端建立時固定 C，這裡同步

  // 聯絡人下拉：填入該公司名片（可不指定）
  const sel = $('oppEditContactSelect');
  if (sel) {
    const contacts = allContacts
      .filter(c => c.company === company && !c.isPlaceholder && !c.deleted)
      .sort((a, b) => (a.name || '').localeCompare(b.name || '', 'zh-TW'));
    sel.innerHTML = '<option value="">-- 請選擇聯絡人（必選）--</option>';   // 商機必須綁名片
    contacts.forEach(c => {
      const opt = document.createElement('option');
      opt.value = c.id;
      opt.textContent = c.name + (c.title ? `（${c.title}）` : '');
      sel.appendChild(opt);
    });
    const primary = contacts.find(c => c.isPrimary);
    if (primary) sel.value = primary.id;
    else if (contacts.length === 1) sel.value = contacts[0].id;
  }

  // BU：預設為建立者自己的部門（業績歸建立者；跨部門路由靠「商機類別」）
  setupBuSelector('oppEditBu', 'oppEditBuGroup', undefined);

  // 清空其餘欄位
  $('oppEditCategory').value     = '';
  $('oppEditAmount').value       = '';
  $('oppEditGrossMargin').value  = '';
  $('oppEditExpectedDate').value = '';
  $('oppEditAchievedDate').value = '';
  if ($('oppEditBusinessType')) $('oppEditBusinessType').value = '';
  $('oppEditDescription').value  = '';
  _oppEditOrig = null;                             // 新增模式沒有「原值」
  populateOppEditProduct('', '');                  // 清空商品下拉
  dealIdSet('oppEdit', '');

  $('oppEditOverlay').classList.add('open');
}

// ⭐ 新增模式：送出建立商機（POST），與編輯模式（PUT）區分
async function _createOppFromModal() {
  const company  = $('oppEditCompany').value.trim();
  const category = $('oppEditCategory').value;
  if (!category) { showToast('請選擇商機類別'); return; }
  if (!$('oppEditExpectedDate').value) { showToast('請填寫預定簽約日期'); return; }
  if (!dealIdValidate('oppEdit')) return;
  const sel       = $('oppEditContactSelect');
  const contactId = sel ? sel.value : '';
  if (!contactId && window._oppRequireContact !== false) { showToast('請先選擇聯絡人（商機必須綁定名片；若還沒有名片請先建立）'); return; }   // 後端 OPP_REQUIRE_CONTACT 也會擋，這裡提早提示；開關=0 時（/api/me 帶 oppRequireContact:false）不擋
  const contact   = contactId ? allContacts.find(c => c.id === contactId) : null;
  const gmRaw     = $('oppEditGrossMargin').value;
  const payload = {
    company,
    contactId:       contactId || '',
    contactName:     contact ? contact.name : '',
    category,
    product:         getProductValue('oppEditProduct', 'oppEditProductCustom', 'oppEditProductSub'),
    amount:          $('oppEditAmount').value,
    grossMarginRate: gmRaw !== '' ? parseFloat(gmRaw) : '',
    expectedDate:    $('oppEditExpectedDate').value,
    description:     $('oppEditDescription').value.trim(),
    bu:              ($('oppEditBu') && $('oppEditBu').value) || undefined,
  };
  const _dlN = dealIdValue('oppEdit'); if (_dlN) payload.dealId = _dlN;
  // 防連點：送出期間禁用儲存鈕（disabled 的按鈕不觸發 click），避免重複建立商機
  const saveBtn = $('oppEditSave');
  if (saveBtn) saveBtn.disabled = true;
  try {
    const r = await fetch(`${API}/opportunities`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(payload)
    });
    const saved = await r.json().catch(() => ({}));
    if (!r.ok) { showToast(saved.error || '建立失敗，請重試'); return; }
    closeOppEdit();
    await loadOpportunities();
    updateStatCards();
    renderDashboardCharts();
    if (currentSection === 'keyAccount') renderKeyAccountView();
    showToast(saved.kaNotified ? '✅ 商機已建立，已通知跨部門協作夥伴' : '✅ 商機已建立');
    // 從「新增報價單 → 找不到？先建立商機」進來的：通知報價單視窗自動選取剛建好的商機
    if (typeof window.onOppCreatedForQuote === 'function') { try { await window.onOppCreatedForQuote(saved); } catch (e) { console.warn('onOppCreatedForQuote', e); } }
  } catch { showToast('建立失敗，請重試'); }
  finally { if (saveBtn) saveBtn.disabled = false; }
}

function openOppEdit(id) {
  const o = allOpportunities.find(x => x.id === id);
  if (!o) return;
  _setOppModalMode('edit');

  $('oppEditId').value             = o.id;
  $('oppEditCompany').value        = o.company         || '';
  $('oppEditContact').value        = o.contactName     || '';
  setupBuSelector('oppEditBu', 'oppEditBuGroup', o.bu);
  $('oppEditCategory').value       = o.category        || '';
  $('oppEditStage').value          = o.stage           || 'C';
  $('oppEditAmount').value         = o.amount          || '';
  $('oppEditGrossMargin').value    = o.grossMarginRate !== undefined ? o.grossMarginRate : '';
  $('oppEditExpectedDate').value   = o.expectedDate    || '';
  $('oppEditAchievedDate').value   = o.achievedDate    || '';
  if ($('oppEditBusinessType')) $('oppEditBusinessType').value = o.businessType || '';
  $('oppEditDescription').value    = o.description     || '';

  // 成交日期欄位：stage=Won 時顯示，否則隱藏
  const _toggleAchievedDate = () => {
    const isWon = $('oppEditStage').value === 'Won';
    $('oppEditAchievedDateGroup').style.display = isWon ? '' : 'none';
    // 切到 Won 但沒值時預設今天（避免使用者忘了填）
    if (isWon && !$('oppEditAchievedDate').value) {
      $('oppEditAchievedDate').value = new Date().toISOString().slice(0, 10);
    }
  };
  _toggleAchievedDate();
  if (!$('oppEditStage')._achBound) {
    $('oppEditStage')._achBound = true;
    $('oppEditStage').addEventListener('change', _toggleAchievedDate);
  }

  // 商品選單（先記下原類別／原商品：下拉可能選不到原值，見 _oppEditOrig 說明）
  _oppEditOrig = { category: o.category || '', product: o.product || '', productTouched: false, categoryTouched: false };
  populateOppEditProduct(o.category, o.product);
  // Deal ID：商品需要卻沒填（舊商機不追溯，但編輯存檔時要補）→ 立刻提示；已有值則一律顯示
  dealIdSet('oppEdit', o.dealId || '', { nag: !o._kaShared });

  // 重置 AI 贏率面板
  const _panel = $('oppWinRatePanel');
  if (_panel) _panel.style.display = 'none';

  // ⭐ 跨部門 KA 商機：唯讀 + 確認接手/商機日報 操作列
  renderOppKaBar(o);

  // 已連結的報價單＋「建立報價單」（只有能建單的角色、自己的 A／B／C／D 商機；邏輯在 quote.js 的 qOppModalRow）
  if (typeof qOppModalRow === 'function') qOppModalRow(o).catch(() => {});

  $('oppEditOverlay').classList.add('open');
}

// 編輯商機時的「原值」。商品下拉可能選不到原本的商品：類別是空的（API／Excel 匯入／Lead 轉換建的舊商機）、
// 類別在目錄裡沒有商品（MDM／CRM／資安，商品群組整個隱藏）、商品已改名或停用。這些情況下儲存會把 product 送成空字串，
// 後端 PUT 會照單全收 → 舊商機的商品被清空。所以：使用者沒動過商品欄（沒有 change／input）、目前值又是空的，
// 就不送 product（類別同理）。使用者主動把下拉選回「-- 請選擇 --」仍會清空（那是他明確的操作）。
let _oppEditOrig = null;   // { category, product, productTouched, categoryTouched }；null＝新增模式
function oppEditProductPreserved() { return !!(_oppEditOrig && !_oppEditOrig.productTouched && _oppEditOrig.product); }
function oppEditCategoryPreserved() { return !!(_oppEditOrig && !_oppEditOrig.categoryTouched && _oppEditOrig.category); }
// 目前生效的商品值（Deal ID 規則、刪除視窗用）：下拉為空但原值被保留時，視為原值
function oppEditProductEffective() {
  const v = getProductValue('oppEditProduct', 'oppEditProductCustom', 'oppEditProductSub');
  return (!v && oppEditProductPreserved()) ? _oppEditOrig.product : v;
}
['oppEditProduct', 'oppEditProductSub'].forEach(id => { const el = $(id); if (el) el.addEventListener('change', () => { if (_oppEditOrig) _oppEditOrig.productTouched = true; }); });
{ const el = $('oppEditProductCustom'); if (el) el.addEventListener('input', () => { if (_oppEditOrig) _oppEditOrig.productTouched = true; }); }

function populateOppEditProduct(category, selected = '') {
  const ps = $('oppEditProduct');
  const pg = $('oppEditProductGroup');
  ps.innerHTML = '<option value="">-- 請選擇 --</option>';
  const catData = OPP_PRODUCTS[category];
  const groups = catData && typeof catData === 'object' && !Array.isArray(catData) ? catData : null;
  const hasItems = groups && Object.values(groups).some(arr => arr.length > 0);
  if (hasItems) {
    Object.entries(groups).forEach(([groupLabel, items]) => {
      if (!items.length) return;
      const grp = document.createElement('optgroup');
      grp.label = groupLabel;
      items.forEach(p => {
        const o = document.createElement('option');
        o.value = p; o.textContent = p;
        if (p === selected) o.selected = true;
        grp.appendChild(o);
      });
      ps.appendChild(grp);
    });
    pg.style.display = '';
    // 若 selected 不在清單中（自訂商機名稱）→ 選「其他」並填入自訂欄
    const allValues = groups ? Object.values(groups).flat() : [];
    const customInp = $('oppEditProductCustom');
    const subEl = $('oppEditProductSub');

    // 子選單產品（如 "SAP CCFLEX C&S"）
    let foundSub = false;
    if (selected && subEl) {
      for (const [prod, subOpts] of Object.entries(PRODUCT_SUBSELS)) {
        if (selected === prod || selected.startsWith(prod + ' ')) {
          const subVal = selected.startsWith(prod + ' ') ? selected.slice(prod.length + 1) : '';
          ps.value = prod;
          subEl.innerHTML = '<option value="">-- 請選擇類型 --</option>';
          subOpts.forEach(opt => {
            const o = document.createElement('option');
            o.value = opt; o.textContent = opt;
            if (opt === subVal) o.selected = true;
            subEl.appendChild(o);
          });
          subEl.style.display = '';
          foundSub = true;
          break;
        }
      }
    }
    if (!foundSub) {
      if (subEl) { subEl.style.display = 'none'; subEl.innerHTML = '<option value="">-- 請選擇類型 --</option>'; }
      if (selected && selected !== '其他' && !allValues.includes(selected)) {
        if (allValues.includes('其他')) {
          ps.value = '其他';
          if (customInp) { customInp.style.display = ''; customInp.value = selected; }
        } else {
          // 此類別的清單沒有「其他」可承接（商品已改名／停用、或資料來自 API／匯入）→ 補一個「（原值）」選項，儲存時不把商品清掉
          const og = document.createElement('option');
          og.value = selected; og.textContent = '（原值）' + selected;
          ps.appendChild(og);
          ps.value = selected;
          if (customInp) { customInp.style.display = 'none'; customInp.value = ''; }
        }
      } else {
        if (customInp) { customInp.style.display = ps.value === '其他' ? '' : 'none'; customInp.value = ''; }
      }
    }
  } else {
    pg.style.display = 'none';
  }
}

$('oppEditCategory').addEventListener('change', function () {
  $('oppEditProductCustom').style.display = 'none';
  $('oppEditProductCustom').value = '';
  const subEl = $('oppEditProductSub');
  if (subEl) { subEl.style.display = 'none'; subEl.innerHTML = '<option value="">-- 請選擇類型 --</option>'; }
  const st = _oppEditOrig;
  if (!st) { populateOppEditProduct(this.value); return; }
  st.categoryTouched = this.value !== st.category;       // 改回原類別＝等於沒動
  if (this.value === st.category) { st.productTouched = false; populateOppEditProduct(this.value, st.product); }   // 改回原類別：還原原商品
  else if (!st.category) populateOppEditProduct(this.value, st.product);   // 原本沒類別：補上類別時嘗試帶出原商品，不算動過商品
  else { st.productTouched = true; populateOppEditProduct(this.value); }   // 原本有類別、改成別的：商品依新類別重選（原行為）
});

// ── Deal ID（商品目錄標記「需要 Deal ID」的商品必填；規則與伺服器 lib/productCatalog.js 一致，伺服器仍會強制檢查）──
// 三個建立／編輯表單共用：opp＝拜訪視窗的商機頁籤、cOpp＝名片視窗的商機頁籤、oppEdit＝商機視窗（新增／編輯）。
// 所有使用者輸入（Deal ID、網址）只經 value／textContent／href 屬性寫入，不拼 HTML。
// SAP Deal ID 格式規則（9 碼數字）的單一來源是 deal-id-format.js（window.DealIdFormat，與伺服器共用）
const DealIdFmt = window.DealIdFormat;   // index.html 在 app.js 之前載入 deal-id-format.js
const DEAL_FORMS = {
  opp:     { sel: 'oppProduct',     custom: 'oppProductCustom',     sub: 'oppProductSub' },
  cOpp:    { sel: 'cOppProduct',    custom: 'cOppProductCustom',    sub: 'cOppProductSub' },
  oppEdit: { sel: 'oppEditProduct', custom: 'oppEditProductCustom', sub: 'oppEditProductSub' },
};
const DEAL_CTRL_RE = /[\u0000-\u001f\u007f-\u009f\u2028\u2029]/g;
function dealIdClean(v) { return String(v == null ? '' : v).replace(DEAL_CTRL_RE, '').trim(); }
// 依商品文字查規則：先完全相符，否則取「名稱 + 空白」前綴最長者（明細組合值如 'SAP CCFLEX C&S'）；不在目錄＝不需要
function dealIdRuleFor(product) {
  const p = String(product == null ? '' : product).trim();
  if (!p) return { requires: false, url: '' };
  let best = null;
  for (const name of Object.keys(DEAL_ID_RULES)) {
    const exact = p === name;
    if (!exact && !p.startsWith(name + ' ')) continue;
    const rank = exact ? Infinity : name.length;
    if (!best || rank > best.rank) best = { rank, rule: DEAL_ID_RULES[name] };
  }
  return best ? { requires: !!best.rule.requires, url: best.rule.url || '' } : { requires: false, url: '' };
}
// 註冊網址只接受 http/https（伺服器存檔時已驗證；這裡再擋一次，避免被竄改的資料變成 javascript: 連結）
function dealIdSafeUrl(u) {
  try { const x = new URL(String(u || '')); return (x.protocol === 'http:' || x.protocol === 'https:') ? x.href : ''; } catch (e) { return ''; }
}
function dealIdEls(k) {
  return { grp: $(k + 'DealIdGroup'), inp: $(k + 'DealId'), link: $(k + 'DealIdLink'), hint: $(k + 'DealIdHint'), err: $(k + 'DealIdErr'), star: $(k + 'DealIdStar') };
}
function dealIdProduct(k) { if (k === 'oppEdit') return oppEditProductEffective(); const f = DEAL_FORMS[k]; return getProductValue(f.sel, f.custom, f.sub); }
function dealIdSetError(k, msg) {
  const e = dealIdEls(k); if (!e.err) return;
  e.err.textContent = msg || '';
  if (msg) e.inp.setAttribute('aria-invalid', 'true'); else e.inp.removeAttribute('aria-invalid');
  e.inp.classList.toggle('deal-id-invalid', !!msg);
}
// 依目前選的商品更新欄位：需要→顯示＋必填標示＋連結／提示；不需要→隱藏（編輯既有商機且已有 Deal ID 時保留顯示為選填）。
// opts.nag：編輯既有商機時，需要但還沒填 → 立刻顯示「請補填」提示
function dealIdRefresh(k, opts) {
  const e = dealIdEls(k); if (!e.grp) return;
  const rule = dealIdRuleFor(dealIdProduct(k));
  const keep = e.grp.dataset.keep === '1';
  const show = rule.requires || keep;
  e.grp.hidden = !show;
  e.inp.setAttribute('aria-required', rule.requires ? 'true' : 'false');
  if (e.star) e.star.hidden = !rule.requires;
  const href = rule.requires ? dealIdSafeUrl(rule.url) : '';
  if (href) { e.link.href = href; e.link.hidden = false; } else { e.link.removeAttribute('href'); e.link.hidden = true; }
  e.grp.classList.toggle('deal-id-has-link', !!href);
  if (rule.requires) {
    e.hint.dataset.base = href ? '請先到外部網站註冊商機，再把取得的 SAP Deal ID（9 碼數字）貼到這裡' : '請洽管理員設定註冊網址（此商品需要 SAP Deal ID，可先向管理員取得註冊網站）';
  } else {
    e.hint.dataset.base = show ? '此商品不強制填寫 SAP Deal ID（9 碼數字，可留空或清除）' : '';
  }
  dealIdPaintHint(k);
  if (!rule.requires || dealIdClean(e.inp.value)) dealIdSetError(k, dealIdFormatError(k));
  else if (opts && opts.nag) dealIdSetError(k, '此商機的商品需要 SAP Deal ID，請補填後才能儲存');
}
// 軟性重複提醒（不擋存檔）：同一個 Deal ID 已出現在其他商機（只比對目前載入、看得到的商機；不分大小寫）
function dealIdDuplicateOf(k) {
  const e = dealIdEls(k), v = dealIdClean(e.inp.value).toLowerCase();
  if (!v || typeof allOpportunities === 'undefined') return null;
  const curId = k === 'oppEdit' ? ($('oppEditId').value || '') : '';
  return allOpportunities.find(o => o.id !== curId && o.dealId && String(o.dealId).trim().toLowerCase() === v) || null;
}
function dealIdPaintHint(k) {
  const e = dealIdEls(k); if (!e.hint) return;
  const dup = dealIdDuplicateOf(k);
  e.hint.textContent = (e.hint.dataset.base || '') + (dup ? (e.hint.dataset.base ? ' ' : '') + '⚠ 提醒：此 SAP Deal ID 已用於「' + (dup.company || '（未填公司）') + '／' + (dup.product || '（未填商品）') + '」，仍可儲存。' : '');
}
// 欄位目前內容的格式錯誤訊息（'' 表示沒問題）。沿用舊商機的非 9 碼值（與開啟時完全相同）不算錯（grandfather，伺服器同規則）。
function dealIdFormatError(k) {
  const e = dealIdEls(k), v = dealIdClean(e.inp.value);
  if (!v) return '';
  if (e.inp.dataset.orig && v === e.inp.dataset.orig) return '';
  if (DealIdFmt.RE.test(v)) return '';
  return DealIdFmt.MESSAGE + (/^[0-9]*$/.test(v) ? '（目前 ' + v.length + ' 碼）' : '');
}
function dealIdOnInput(k) {
  const e = dealIdEls(k);
  // 即時濾掉非數字（全形數字先轉半形）、超過 9 碼截斷；沿用舊值時不動它，使用者一改動就套用新規則
  if (!(e.inp.dataset.orig && dealIdClean(e.inp.value) === e.inp.dataset.orig)) {
    const f = DealIdFmt.sanitizeInput(e.inp.value);
    if (f !== e.inp.value) e.inp.value = f;
  }
  const v = dealIdClean(e.inp.value);
  dealIdPaintHint(k);
  const rule = dealIdRuleFor(dealIdProduct(k));
  if (!v && rule.requires && e.err.textContent) dealIdSetError(k, '請填寫 SAP Deal ID');
  else dealIdSetError(k, dealIdFormatError(k));
}
// 貼上：先正規化（306-538-617、全形數字、前後空白）再插入，避免 maxlength 在濾除前就把後面的數字截掉
function dealIdOnPaste(k, ev) {
  const e = dealIdEls(k);
  const cd = ev.clipboardData || window.clipboardData;
  if (!cd) return;
  ev.preventDefault();
  const t = DealIdFmt.sanitizeInput(cd.getData('text'));
  const i = e.inp, st = i.selectionStart == null ? i.value.length : i.selectionStart, en = i.selectionEnd == null ? i.value.length : i.selectionEnd;
  i.value = DealIdFmt.sanitizeInput(i.value.slice(0, st) + t + i.value.slice(en));
  dealIdOnInput(k);
}
// 送出前檢查：回 true＝可送出。失敗時在欄位旁顯示錯誤、聚焦、並跳 toast。
function dealIdValidate(k) {
  const e = dealIdEls(k); if (!e.grp) return true;
  const rule = dealIdRuleFor(dealIdProduct(k));
  const v = dealIdClean(e.inp.value);
  let msg = '';
  if (rule.requires && !v) msg = '請填寫 SAP Deal ID（此商品必填）';
  else msg = dealIdFormatError(k);
  if (!msg) { dealIdSetError(k, ''); return true; }
  e.grp.hidden = false;
  dealIdSetError(k, msg);
  try { e.inp.focus(); } catch (x) { /* ignore */ }
  showToast(msg);
  return false;
}
// 欄位目前可見才送值；不可見（商品不需要）時回 undefined → 不放進 payload（編輯時不動既有值）
function dealIdValue(k) {
  const e = dealIdEls(k);
  return (e.grp && !e.grp.hidden) ? dealIdClean(e.inp.value) : undefined;
}
// 開啟／重設表單時填值：value=既有 Deal ID（沒有就空）；keep=已有值時，即使商品不需要也顯示
function dealIdSet(k, value, opts) {
  const e = dealIdEls(k); if (!e.grp) return;
  const v = dealIdClean(value);
  e.inp.value = v;
  e.inp.dataset.orig = (v && !DealIdFmt.RE.test(v)) ? v : '';   // 舊資料非 9 碼：原值照舊可存（grandfather）
  e.grp.dataset.keep = v ? '1' : '';
  dealIdSetError(k, '');
  dealIdRefresh(k, opts);
}
Object.keys(DEAL_FORMS).forEach(k => {
  const f = DEAL_FORMS[k], e = dealIdEls(k);
  [f.sel, f.sub].forEach(id => { const el = $(id); if (el) el.addEventListener('change', () => dealIdRefresh(k)); });
  const c = $(f.custom); if (c) c.addEventListener('input', () => dealIdRefresh(k));
  if (e.inp) { e.inp.addEventListener('input', () => dealIdOnInput(k)); e.inp.addEventListener('paste', (ev) => dealIdOnPaste(k, ev)); }
});
// 類別一變商品下拉會被清空（程式改值不會觸發 change）→ 另外聽類別
[['opp', 'oppCategory'], ['cOpp', 'cOppCategory'], ['oppEdit', 'oppEditCategory']].forEach(([k, id]) => {
  const el = $(id); if (el) el.addEventListener('change', () => dealIdRefresh(k));
});

function closeOppEdit() { $('oppEditOverlay').classList.remove('open'); }

// ⭐ 跨部門 KA 商機：唯讀切換 + 確認接手 + 商機日報
function setOppEditReadonly(ro) {
  const modal = $('oppEditOverlay');
  if (!modal) return;
  modal.querySelectorAll('.modal-body input, .modal-body select, .modal-body textarea').forEach(el => {
    if (el.id === 'oppEditId') return;
    el.disabled = ro;
  });
  const save = $('oppEditSave'); if (save) save.style.display = ro ? 'none' : '';
}
function renderOppKaBar(o) {
  const bar = $('oppKaBar');
  if (!bar) return;
  if (!o || !o._kaShared) { bar.style.display = 'none'; bar.innerHTML = ''; setOppEditReadonly(false); return; }
  setOppEditReadonly(true);   // 他部門商機 → 唯讀
  bar.style.display = '';
  const ownerName = o.ownerDisplayName || o.owner || '';
  const actions = o._kaConfirmed
    ? `<span style="color:#1e8e3e;font-weight:700">✓ 已接手</span><button id="oppKaReportBtn" class="btn btn-primary" style="margin-left:10px;padding:5px 12px;font-size:13px">📝 填寫商機日報</button>`
    : `<button id="oppKaConfirmBtn" class="btn btn-primary" style="padding:5px 12px;font-size:13px">✋ 確認接手</button><span style="color:#888;font-size:12px;margin-left:8px">確認後才能填寫商機日報</span>`;
  bar.innerHTML = `<div style="background:#eef2ff;border:1px solid #c7d2fe;border-radius:8px;padding:10px 12px;margin-bottom:12px;font-size:13px">
    <div style="color:#3730a3;font-weight:700;margin-bottom:4px">⭐ 跨部門 Key Account 商機（${escapeHtml(o.category || '')}）</div>
    <div style="color:#555;margin-bottom:8px">他部門商機，僅供協同經營（唯讀）。建立者：${escapeHtml(ownerName)}</div>
    <div>${actions}</div></div>`;
  const cb = $('oppKaConfirmBtn'); if (cb) cb.addEventListener('click', () => kaConfirmOpp(o.id));
  const rb = $('oppKaReportBtn'); if (rb) rb.addEventListener('click', () => openOppReport(o));
}
async function kaConfirmOpp(id) {
  const btn = $('oppKaConfirmBtn'); if (btn) { btn.disabled = true; btn.textContent = '處理中…'; }
  try {
    const r = await fetch(`${API}/opportunities/${encodeURIComponent(id)}/ka-confirm`, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: '{}' });
    const d = await r.json().catch(() => ({}));
    if (!r.ok) throw new Error(d.error || '確認失敗');
    if (typeof showToast === 'function') showToast('✅ 已確認接手，可填寫商機日報');
    const o = allOpportunities.find(x => x.id === id);
    if (o) { o._kaConfirmed = true; renderOppKaBar(o); }
  } catch (e) { alert('❌ ' + e.message); if (btn) { btn.disabled = false; btn.textContent = '✋ 確認接手'; } }
}
let _visitOppId = '';
function openOppReport(o) {
  closeOppEdit();
  _visitOppId = o.id;
  $v('visitForm').reset();
  $v('visitId').value = '';
  $v('visitDate').value = new Date().toISOString().slice(0, 10);
  resetVisitModalTabs();
  setupBuSelector('oppBu', 'oppBuGroup', undefined);
  populateCompanySelect(o.company);
  populateContactSelect(o.company, o.contactId || '');
  $v('visitModalTitle').textContent = '填寫商機日報 — ' + (o.company || '');
  $v('visitModalOverlay').classList.add('open');
}
$('oppEditClose').addEventListener('click', closeOppEdit);
$('oppEditCancel').addEventListener('click', closeOppEdit);

// 刪除案件 → 開啟填寫原因 Modal
$('oppEditDelete').addEventListener('click', () => {
  const company = $('oppEditCompany').value || '';
  const product = oppEditProductEffective() ||
                  $('oppEditProduct').value || '';
  $('oppDeleteCompany').value = company;
  $('oppDeleteProduct').value = product;
  $('oppDeleteReasonSel').value = '';
  $('oppDeleteReasonNote').value = '';
  $('oppDeleteReasonNote').placeholder = '補充說明（選填）';
  // 連結的報價單會同時失效：確認前先警告（linkedQuoteCount＝尚未失效的張數）
  { const _o = allOpportunities.find(x => x.id === $('oppEditId').value), _n = (_o && _o.linkedQuoteCount) || 0, _w = $('oppDeleteQuoteWarn');
    if (_w) { _w.textContent = _n ? `⚠️ 將同時使 ${_n} 張報價單失效（失效的報價單只能檢視，簽核中的會被關閉；商機若還原，報價單會恢復）。` : ''; _w.style.display = _n ? '' : 'none'; } }
  $('oppDeleteModal').classList.add('open');
});

function closeOppDeleteModal() {
  $('oppDeleteModal').classList.remove('open');
}
$('oppDeleteClose').addEventListener('click', closeOppDeleteModal);
$('oppDeleteCancel').addEventListener('click', closeOppDeleteModal);
// 選「其他」時，說明欄提示改為必填（實際擋在送出時與後端）
$('oppDeleteReasonSel').addEventListener('change', function () {
  $('oppDeleteReasonNote').placeholder =
    this.value === '其他' ? '選「其他」請務必說明流失原因（必填）' : '補充說明（選填）';
});

$('oppDeleteConfirm').addEventListener('click', async () => {
  const reasonSel  = $('oppDeleteReasonSel').value.trim();
  const reasonNote = $('oppDeleteReasonNote').value.trim();
  if (!reasonSel) { alert('請選擇刪除原因'); return; }
  if (reasonSel === '其他' && !reasonNote) {
    alert('選擇「其他」時，請於下方補充說明流失原因');
    $('oppDeleteReasonNote').focus();
    return;
  }
  const deleteReason = reasonNote ? `${reasonSel}：${reasonNote}` : reasonSel;
  const id = $('oppEditId').value;
  try {
    const r = await fetch(`/api/opportunities/${id}`, {
      method: 'DELETE',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ deleteReason })
    });
    if (!r.ok) throw new Error((await r.json()).error || '刪除失敗');
    closeOppDeleteModal();
    closeOppEdit();
    await loadOpportunities();
    renderForecastTable();
  } catch (e) { alert('刪除失敗：' + e.message); }
});

$('oppEditSave').addEventListener('click', async () => {
  const id = $('oppEditId').value;
  if (!id) { await _createOppFromModal(); return; }   // ⭐ 新增模式（從 KA 頁建立商機）
  const newStage = $('oppEditStage').value;
  if (newStage !== 'Won' && !$('oppEditExpectedDate').value) { showToast('請填寫預定簽約日期'); return; }
  if (!dealIdValidate('oppEdit')) return;
  const gmRaw = $('oppEditGrossMargin').value;
  const payload = {
    category:        $('oppEditCategory').value,
    product:         getProductValue('oppEditProduct', 'oppEditProductCustom', 'oppEditProductSub'),
    stage:           newStage,
    amount:          $('oppEditAmount').value,
    grossMarginRate: gmRaw !== '' ? parseFloat(gmRaw) : '',
    expectedDate:    $('oppEditExpectedDate').value,
    achievedDate:    $('oppEditAchievedDate').value || '',
    description:     $('oppEditDescription').value.trim(),
    bu:              ($('oppEditBu') && $('oppEditBu').value) || undefined,
    businessType:    ($('oppEditBusinessType') && $('oppEditBusinessType').value) || '',
  };
  // 商品／類別：使用者沒動過、下拉又選不到原值（值為空）→ 不送，保留資料庫裡的原值（後端對空字串會照單全收覆寫）
  if (!payload.product && oppEditProductPreserved()) delete payload.product;
  if (!payload.category && oppEditCategoryPreserved()) delete payload.category;
  const _dlE = dealIdValue('oppEdit'); if (_dlE !== undefined) payload.dealId = _dlE;   // 欄位可見才送（可清空）；隱藏＝商品不需要且本來沒有值
  // 若標記為 Won 但使用者沒填成交日期，預設今天
  if (newStage === 'Won' && !payload.achievedDate) {
    payload.achievedDate = new Date().toISOString().slice(0, 10);
  }
  try {
    const _rE = await oppPutWithTerm(id, payload, allOpportunities.find(x => x.id === id), payload.product);
    if (_rE === null) return;   // 成交期間視窗取消：留在表單、不改階段
    if (!_rE.ok) {   // 伺服器擋下（例如 Deal ID 必填）：留在視窗內、顯示原因，不要假裝已更新
      const _eE = await _rE.json().catch(() => ({}));
      if (_eE.code === 'DEAL_ID_REQUIRED' || _eE.code === 'DEAL_ID_FORMAT' || _eE.code === 'DEAL_ID_INVALID') { const _g = $('oppEditDealIdGroup'); if (_g) _g.hidden = false; dealIdSetError('oppEdit', _eE.error); }
      showToast(_eE.error || '儲存失敗，請重試');
      return;
    }
    await loadOpportunities();
    renderKanban();
    updateStatCards();
    renderDashboardCharts();
    updateTargetCard();
    if (currentSection === 'targets') renderOppTable();
    if (currentSection === 'prospects' || currentSection === 'contacts') loadContacts();
    closeOppEdit();
    showToast('商機已更新');
    if (newStage === 'Won') {
      const wonOpp = allOpportunities.find(x => x.id === id);
      if (wonOpp) {
        celebrateWon(wonOpp);
        setTimeout(() => promptConvertToCustomer(wonOpp), 3600);
      }
    }
  } catch { showToast('儲存失敗，請重試'); }
});

// ── 主管業績達成率總覽 ────────────────────────────────────
let managerAchYearBuilt = false;

async function loadManagerAchievement(year) {
  const section = $('managerAchSection');
  if (!section) return;
  try {
    const res = await fetch(`/api/manager/achievement?year=${year}`);
    if (!res.ok) return;
    const { rows } = await res.json();
    const container = $('managerAchTable');

    if (!rows.length) { container.innerHTML = '<div class="empty-msg" style="text-align:center;padding:20px">暫無資料</div>'; return; }

    const fmt = n => (n || 0).toLocaleString();
    const rateColor = r => r === null ? '#bbb' : r >= 100 ? '#0a8a4a' : r >= 70 ? '#1a73e8' : r >= 40 ? '#f59e0b' : '#e53e3e';
    const rateText  = r => r === null ? '–' : r + '%';
    const ROLE_BADGE = { manager1:'一級主管', manager2:'二級主管', user:'業務' };

    // ── SVG 半圓油表產生器 ──────────────────────────────────
    // center(100,108) radius=80, 弧長=π*80≈251.3
    function makeGaugeSvg(rate, color) {
      const R = 80, cx = 100, cy = 108;
      const arcLen = Math.PI * R;                      // ≈251.33
      const progress = rate === null ? 0 : Math.min(rate, 100) / 100 * arcLen;
      const lx = cx - R, rx = cx + R;                  // (20,108),(180,108)
      // M lx cy  A R R 0 0 0 rx cy  → 從左經頂部到右（sweep=0=逆時針在screen=往上）
      const d = `M ${lx} ${cy} A ${R} ${R} 0 0 0 ${rx} ${cy}`;

      // 顏色分段刻度（背景分5格）
      const ticks = [0, 0.25, 0.5, 0.75, 1.0].map(p => {
        const a = Math.PI * (1 - p);
        return { x: cx + R * Math.cos(a), y: cy - R * Math.sin(a) };
      });
      const tickMarks = ticks.map(t =>
        `<circle cx="${t.x.toFixed(1)}" cy="${t.y.toFixed(1)}" r="3" fill="#e0e7ef"/>`
      ).join('');

      // 中心文字
      const pctTxt = rate === null ? '—' : (rate > 999 ? '>999' : rate) + '%';
      const txtColor = rate === null ? '#bbb' : color;

      return `<svg viewBox="0 0 200 120" width="170" height="102" style="display:block;margin:0 auto">
        <!-- 背景弧 -->
        <path d="${d}" stroke="#e8ecf4" stroke-width="18" fill="none" stroke-linecap="round"/>
        <!-- 進度弧 -->
        <path d="${d}" stroke="${color}" stroke-width="18" fill="none" stroke-linecap="round"
          stroke-dasharray="${progress.toFixed(1)} ${arcLen.toFixed(1)}"/>
        ${tickMarks}
        <!-- 百分比文字 -->
        <text x="100" y="94" text-anchor="middle" font-size="26" font-weight="800"
          font-family="-apple-system,sans-serif" fill="${txtColor}">${pctTxt}</text>
        <!-- 0% / 100% 標籤 -->
        <text x="${lx - 4}" y="${cy + 18}" text-anchor="middle" font-size="9" fill="#bbb">0%</text>
        <text x="${rx + 4}" y="${cy + 18}" text-anchor="middle" font-size="9" fill="#bbb">100%</text>
      </svg>`;
    }

    // ── 卡片渲染函數 ─────────────────────────────────────────
    const canManage = ['admin', 'secretary'].includes(window._myRole);
    function renderCard(r) {
      const color = rateColor(r.rate);
      const badge = ROLE_BADGE[r.role] ? `<span class="gc-chip-info" style="font-size:10px;border-radius:10px;padding:1px 7px;margin-left:6px;font-weight:600">${ROLE_BADGE[r.role]}</span>` : '';
      const qVals = r.qVals || [0, 0, 0, 0];
      const isTeamView = r.viewMode === 'team';
      const teamHint = isTeamView ? '<span class="gc-chip-navy" style="font-size:9px;padding:1px 5px;border-radius:6px;margin-left:4px">部屬加總</span>' : '';
      // 季度目標已改為「月度預算每 3 個月加總」的推導值，不再提供直接編輯
      // （手動改了也會被月度預算蓋掉）。要調整請走下方「設定月度預算」。
      const budgetBtn = (canManage && !isTeamView)
        ? `<button onclick="openMbBudgetModal(${jsArg(r.username)},${year})" style="width:100%;font-size:11px;padding:5px;background:#f0fdf4;color:#166534;border:1px solid #bbf7d0;border-radius:6px;cursor:pointer">📆 設定月度預算</button>`
        : '';
      const manageBlock = canManage ? `
        <div style="margin-top:10px;padding-top:10px;border-top:1px solid #f0f0f0">
          <div class="qr-row" data-user="${escapeHtml(r.username)}" data-year="${year}" style="margin-bottom:8px">
            <div style="display:flex;align-items:center;justify-content:space-between;margin-bottom:4px">
              <span style="font-size:11px;color:#666;font-weight:600">季度目標（K）${teamHint}</span>
              <span style="font-size:9px;color:#9ca3af">月度預算加總</span>
            </div>
            <div class="qr-display" style="display:flex;gap:3px">
              ${['Q1','Q2','Q3','Q4'].map((q,i) => `<span class="gc-qcell" style="flex:1;text-align:center;border-radius:4px;padding:3px 0;font-size:10px"><span class="gc-qcell-q">${q}</span><br><strong class="gc-qcell-v">${qVals[i] > 0 ? qVals[i].toLocaleString() : '–'}</strong></span>`).join('')}
            </div>
          </div>
          ${budgetBtn}
        </div>` : '';
      return `
      <div class="ach-gauge-card gauge-card-light" style="border-radius:14px;padding:14px 16px;width:250px;box-sizing:border-box;box-shadow:0 2px 8px rgba(0,0,0,0.06)">
        <div style="font-size:17px;font-weight:700;color:#1a2d52;margin-bottom:6px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis">
          ${escapeHtml(r.displayName)}${badge}
        </div>
        ${makeGaugeSvg(r.rate, color)}
        <div class="mgr-target-cell" data-user="${escapeHtml(r.username)}" data-year="${year}" data-amount="${r.target || ''}"
            style="display:flex;align-items:center;justify-content:center;gap:6px;margin:8px 0 4px">
          <span style="font-size:11px;color:#888">目標</span>
          <span class="mgr-target-display" title="點擊編輯目標"
            style="font-size:16px;font-weight:700;color:${r.target ? '#1a2d52' : '#ccc'};border-bottom:1px dashed #bbb;cursor:pointer;padding-bottom:1px">
            ${r.target ? r.target.toLocaleString() + ' K' : '未設定'}
          </span>
          <span style="font-size:11px;color:#aaa">✎</span>
        </div>
        <div style="display:flex;justify-content:space-around;margin-top:10px;padding-top:10px;border-top:1px solid #f0f0f0;font-size:12px;color:#555;text-align:center">
          <div><div style="font-weight:700;font-size:16px;color:#0a8a4a">${fmt(r.achieved)}</div><div style="color:#aaa;margin-top:2px">已成交（K）</div></div>
          <div style="width:1px;background:#f0f0f0"></div>
          <div><div style="font-weight:700;font-size:16px;color:#1a73e8">${fmt(r.pipeline)}</div><div style="color:#aaa;margin-top:2px">在手商機（K）</div></div>
          <div style="width:1px;background:#f0f0f0"></div>
          <div><div style="font-weight:700;font-size:16px;color:#555">${r.wonCount}</div><div style="color:#aaa;margin-top:2px">成交件數</div></div>
        </div>
        ${manageBlock}
      </div>`;
    }

    // ── 把 rows 組成樹狀結構 ─────────────────────────────────
    const byKey = {};
    rows.forEach(r => { byKey[r.rowKey] = Object.assign({}, r, { children: [] }); });
    const roots = [];
    rows.forEach(r => {
      const node = byKey[r.rowKey];
      if (r.parentRowKey && byKey[r.parentRowKey]) {
        byKey[r.parentRowKey].children.push(node);
      } else {
        roots.push(node);
      }
    });
    // 過濾零散帳號（admin/secretary/marketing/tecopm 等不在業務階層內的獨立節點）。
    // 注意：改以「角色」判斷，不可用「有沒有子節點」判斷 —— 否則沒有部屬的主管
    // （新上任、團隊還在招募中）會整個從畫面消失，看起來像系統壞掉。
    const HIERARCHY_ROLES = ['manager1', 'manager2', 'user'];
    const visibleRoots = roots.filter(r => r.children.length > 0 || HIERARCHY_ROLES.includes(r.role));

    // 後序遍歷計算 qVals。注意：一律遞迴走訪子節點（不能因為節點自己不加總就停下來，
    // 否則一級主管的加總會漏掉「二級主管底下的業務」這層孫節點）。
    // 顯示值：viewMode==='team'（一級主管）= 整個子樹加總；其餘 = 本人季度目標。
    // 回傳值：一律回「本人 + 子樹」，供上層加總使用。
    function computeQVals(node) {
      // 卡片式季度呈現一律用「季度考核目標」（Admin 直接輸入的 K），
      // 與月度營運預算脫鉤、互不覆蓋；未設定即顯示 0。
      // 唯讀掛名主管（pureSupervisor）自身季度目標一律不計（可能是鏡射殘值），
      // 其卡片與回傳值一律由部屬彙總，避免祖先重複疊加。
      const isPure = !!node.pureSupervisor;
      const own = isPure ? [0, 0, 0, 0] : quarterTargetOf(node.username, year);
      const childSum = [0, 0, 0, 0];
      node.children.forEach(c => {
        const cQ = computeQVals(c);
        for (let i = 0; i < 4; i++) childSum[i] += cQ[i] || 0;
      });
      node.qVals = (node.viewMode === 'team' || isPure)
        ? childSum.map(v => Math.round(v))
        : own;
      return [0,1,2,3].map(i => own[i] + childSum[i]);
    }
    visibleRoots.forEach(computeQVals);

    function renderNode(node) {
      const hasKids = node.children.length > 0;
      const childrenHtml = hasKids
        ? `<ul class="org-children">${node.children.map(renderNode).join('')}</ul>`
        : '';
      const toggle = hasKids
        ? `<button class="org-toggle" type="button" title="展開／收合部屬">–</button>`
        : '';
      return `<li class="org-node">${renderCard(node)}${toggle}${childrenHtml}</li>`;
    }

    // 注入樹狀圖 CSS（只注入一次）
    if (!document.getElementById('orgChartStyle')) {
      const style = document.createElement('style');
      style.id = 'orgChartStyle';
      style.textContent = `
        .org-tree, .org-children { list-style:none; padding:0; margin:0; }
        .org-tree { display:flex; justify-content:safe center; padding:8px 4px 14px; overflow-x:auto; }
        .org-children { position:relative; display:flex; justify-content:center; padding-top:28px; gap:18px; }
        .org-children::before { content:''; position:absolute; top:0; left:50%; width:2px; height:14px; background:#f59e0b; }
        .org-node { position:relative; display:flex; flex-direction:column; align-items:center; padding:0 4px; }
        .org-children > .org-node::before { content:''; position:absolute; top:-14px; left:0; width:100%; height:2px; background:#f59e0b; }
        .org-children > .org-node::after  { content:''; position:absolute; top:-14px; left:50%; width:2px; height:14px; background:#f59e0b; }
        .org-children > .org-node:only-child::before { display:none; }
        .org-children > .org-node:first-child:not(:only-child)::before { left:50%; width:50%; }
        .org-children > .org-node:last-child:not(:only-child)::before  { width:50%; }
        /* 根層不要連線 */
        .org-tree > .org-node::before, .org-tree > .org-node::after { display:none; }
        /* 折疊控制鈕（位在卡片與部屬連線之間） */
        .org-toggle { margin-top:6px; width:24px; height:24px; border-radius:50%; border:1px solid #d0d5dd; background:#fff; color:#667085; font-size:15px; font-weight:700; line-height:1; cursor:pointer; z-index:2; transition:background .15s, color .15s, border-color .15s; }
        .org-toggle:hover { background:#f2f4f7; }
        .org-node.collapsed > .org-toggle { color:#f59e0b; border-color:#f59e0b; background:#fff7ed; }
        .org-node.collapsed > .org-children { display:none; }
      `;
      document.head.appendChild(style);
    }

    container.innerHTML = visibleRoots.length
      ? `<ul class="org-tree">${visibleRoots.map(renderNode).join('')}</ul>`
      : '<div class="empty-msg" style="text-align:center;padding:20px">暫無團隊資料</div>';

    // ── 節點折疊／展開（事件委派；每次 render 以指派方式覆寫，不疊加）──
    container.onclick = (e) => {
      const btn = e.target.closest('.org-toggle');
      if (!btn || !container.contains(btn)) return;
      const node = btn.closest('.org-node');
      if (!node) return;
      const collapsed = node.classList.toggle('collapsed');
      btn.textContent = collapsed ? '+' : '–';
    };

    // ── Inline 編輯：點擊目標欄位 ──
    container.querySelectorAll('.mgr-target-cell').forEach(cell => {
      const display = cell.querySelector('.mgr-target-display');
      display.addEventListener('click', () => {
        if (cell.querySelector('input')) return; // 已在編輯中
        const username = cell.dataset.user;
        const yr       = parseInt(cell.dataset.year);
        const curAmt   = cell.dataset.amount || '';

        // 換成 input + 確認/取消
        cell.innerHTML = `
          <div style="display:flex;align-items:center;gap:4px;justify-content:flex-end">
            <input type="number" value="${curAmt}" min="0" placeholder="金額"
              style="width:90px;font-size:13px;padding:3px 6px;border:1.5px solid #1a73e8;border-radius:5px;text-align:right">
            <button class="mgr-save-btn" style="padding:3px 8px;font-size:12px;background:#1a73e8;color:#fff;border:none;border-radius:4px;cursor:pointer">✓</button>
            <button class="mgr-cancel-btn" style="padding:3px 8px;font-size:12px;background:#eee;color:#555;border:none;border-radius:4px;cursor:pointer">✕</button>
          </div>`;

        const input  = cell.querySelector('input');
        const saveBtn   = cell.querySelector('.mgr-save-btn');
        const cancelBtn = cell.querySelector('.mgr-cancel-btn');
        input.focus(); input.select();

        const cancel = () => loadManagerAchievement(yr); // 取消重新渲染

        const save = async () => {
          const newAmt = parseFloat(input.value);
          if (isNaN(newAmt) || newAmt < 0) { showToast('請輸入有效金額'); return; }
          saveBtn.disabled = true; saveBtn.textContent = '…';
          try {
            const r = await fetch(`/api/manager/target/${encodeURIComponent(username)}`, {
              method: 'PUT',
              headers: { 'Content-Type': 'application/json' },
              body: JSON.stringify({ year: yr, amount: newAmt }),
            });
            if (!r.ok) { const e = await r.json(); showToast(e.error || '儲存失敗'); return; }
            showToast('✅ 目標已更新');
            loadManagerAchievement(yr); // 重新載入整個表格
          } catch { showToast('儲存失敗，請重試'); }
        };

        saveBtn.addEventListener('click', save);
        cancelBtn.addEventListener('click', cancel);
        input.addEventListener('keydown', e => {
          if (e.key === 'Enter') save();
          if (e.key === 'Escape') cancel();
        });
      });
    });

    // 季度目標已改為月度預算的推導值，不再有 inline 編輯（原本的 .qr-edit-btn 綁定已移除）。
    // 要調整季度目標請改月度預算：卡片下方「📆 設定月度預算」。

  } catch (e) {
    console.error('loadManagerAchievement error', e);
  }
}

// ── 年度目標管理 ─────────────────────────────────────────
let allTargets = [];
let allLostOppsForTargets = [];
let allZombieOpps = [];

let allQuarterRatios = {}; // { "2026": [20,30,30,20] }  — 全域預設配比
let allUserQuarterRatios = {}; // { username: { "2026": [20,30,30,20] } } — 個人配比
let allOprRange = { min: 1.1, max: 1.2 };
let allMonthlyBudgets  = []; // [{ owner, year, months:[12] }]
let _userBuCache       = {}; // { username: bu | null } - 給 admin/executive 做 BU 拆分用
let visitsOwnerFilter  = ''; // 業務日報篩選
let kanbanOwnerFilter  = ''; // 商機推進進度篩選
let kanbanSearchKw     = ''; // 看板名稱搜尋（公司/聯絡人/案名/BU）
let kanbanYearFilter   = ''; // 看板年份篩選（Won→成交日；其他→預計簽約日）
let _ownerMapCache     = null; // { username: displayName }
let allGroups          = []; // 集團清單

async function loadOwnerMap() {
  if (_ownerMapCache) return _ownerMapCache;
  try {
    const r = await fetch(`${API}/usermap`);
    _ownerMapCache = r.ok ? await r.json() : {};
  } catch { _ownerMapCache = {}; }
  return _ownerMapCache;
}

// 填充業務篩選下拉選單（僅主管/秘書/admin 才顯示）
function buildOwnerSelect(selId, wrapId, currentVal, onChange) {
  const canFilter = ['admin','manager1','manager2','secretary'].includes(userPermissions.role);
  const wrap = $(wrapId);
  const sel  = $(selId);
  if (!wrap || !sel) return;
  if (!canFilter || !_ownerMapCache || Object.keys(_ownerMapCache).length <= 1) {
    wrap.style.display = 'none';
    return;
  }
  wrap.style.display = 'flex';
  // 填入選項（避免重複）
  const existing = new Set(Array.from(sel.options).map(o => o.value));
  Object.entries(_ownerMapCache).forEach(([username, displayName]) => {
    if (!existing.has(username)) {
      const o = document.createElement('option');
      o.value = username; o.textContent = displayName || username;
      sel.appendChild(o);
    }
  });
  sel.value = currentVal;
  if (!sel.dataset.bound) {
    sel.dataset.bound = '1';
    sel.addEventListener('change', onChange);
  }
}

async function loadTargets() {
  try {
    const res = await fetch(`${API}/targets`);
    allTargets = await res.json();
  } catch { /* ignore */ }
}

async function loadQuarterRatios() {
  try {
    const res = await fetch(`${API}/settings/quarter-ratios`);
    allQuarterRatios = res.ok ? await res.json() : {};
  } catch { allQuarterRatios = {}; }
}

async function loadUserQuarterRatios() {
  try {
    const res = await fetch(`${API}/settings/user-quarter-ratios`);
    allUserQuarterRatios = res.ok ? await res.json() : {};
  } catch { allUserQuarterRatios = {}; }
}

// 取得某業務在某年度的季度配比（個人配比 → 全域配比 → 預設等分）
function getUserRatios(username, year) {
  const yStr = String(year);
  if (allUserQuarterRatios[username]) {
    const r = allUserQuarterRatios[username][year] || allUserQuarterRatios[username][yStr];
    if (r) return r;
  }
  return allQuarterRatios[year] || allQuarterRatios[yStr] || null;
}

// ── 三層目標各司其職，互不覆蓋 ──────────────────────────────
//   data.targets        年度考核目標（業績目標頁設定）
//   userQuarterRatios   季度考核目標（Admin →「季度業績配比設定」直接輸入 K）← 本函式
//   monthlyBudgets      月度營運預算（各卡片「📆 設定月度預算」，供月報表用）
// 季度考核目標未設定即為 0，不會退回月度預算或全域百分比。
function quarterTargetOf(username, year) {
  const rec = allUserQuarterRatios[username];
  const r = rec && (rec[year] || rec[String(year)]);
  return [0, 1, 2, 3].map(i => (r ? Math.round(r[i] || 0) : 0));
}

// 月度營運預算每 3 個月加總（月報表／一級主管年度目標用，非考核季度目標）
function quarterFromMonthlyBudget(username, year) {
  const q = [0, 0, 0, 0];
  const budget = (allMonthlyBudgets || []).find(b => b.owner === username && b.year === year);
  if (budget && Array.isArray(budget.months)) {
    for (let qi = 0; qi < 4; qi++) {
      for (let m = 0; m < 3; m++) q[qi] += parseFloat(budget.months[qi * 3 + m]) || 0;
    }
  }
  return q.map(v => Math.round(v));
}

async function loadOprRange() {
  try {
    const res = await fetch(`${API}/settings/opr-range`);
    allOprRange = res.ok ? await res.json() : { min: 1.1, max: 1.2 };
  } catch { allOprRange = { min: 1.1, max: 1.2 }; }
}

async function loadMonthlyBudget() {
  try {
    const res = await fetch(`${API}/monthly-budget`);
    allMonthlyBudgets = res.ok ? await res.json() : [];
  } catch { allMonthlyBudgets = []; }
}

async function loadUserBu() {
  // 僅 admin / executive / 主管 / 秘書 可呼叫
  const role = window._myRole || '';
  if (!['admin','executive','manager1','manager2','secretary'].includes(role)) return;
  try {
    const res = await fetch(`${API}/users-bu`);
    _userBuCache = res.ok ? await res.json() : {};
  } catch { _userBuCache = {}; }
}

// 取得某業務某年某月的實際成交金額（從 Won 商機的 achievedDate）
function getMonthActual(year, month, ownerFilter = '') {
  return ownScopeOpps()
    .filter(o => o.stage === 'Won')
    .filter(o => !ownerFilter || o.owner === ownerFilter)
    .filter(o => {
      const d = new Date(o.achievedDate || o.createdAt);
      return d.getFullYear() === year && d.getMonth() + 1 === month;
    })
    .reduce((s, o) => s + (parseFloat(o.amount) || 0), 0);
}

// 取得用戶的 BU 陣列（向下相容）
function _userBus(username) {
  const v = _userBuCache[username];
  if (Array.isArray(v)) return v;
  return v ? [v] : [];
}
function _userPrimaryBu(username) {
  return _userBus(username)[0] || null;
}

// 推斷單筆資料 BU：item.bu 優先，缺則用 owner 第一個 BU
function _inferItemBu(item) {
  if (item && item.bu) return item.bu;
  return _userPrimaryBu(item.owner);
}

// 渲染 BU 業績拆分卡（僅 executive / admin 看得到）
// 規則：
//   ① 目標不均分：多 BU 業務的月度預算「全額計入」每個所屬 BU
//   ② 達成依商機 BU 標籤分流：opp.bu='ERP' 算進 ERP；opp.bu='ITS' 算進 ITS
//   ③ 手動認列只計入 owner 主 BU（陣列第一個）
function renderBuBreakdown() {
  const wrap = $('buBreakdownWrap');
  if (!wrap) return;
  const role = window._myRole || '';
  if (role !== 'executive' && role !== 'admin') {
    wrap.style.display = 'none';
    return;
  }
  const year = new Date().getFullYear();
  const BUS = ['ERP','ITS','MDM','CRM','資安'];
  const BU_COLOR = {ERP:'#1a73e8',ITS:'#0a8a4a',MDM:'#e37400',CRM:'#7c3aed','資安':'#e11d48'};

  const cards = BUS.map(bu => {
    // 此 BU 包含的人員（用於 target / 手動認列計算）
    const usersInBu = Object.keys(_userBuCache).filter(u => _userBus(u).includes(bu) && !_isPureSup(u));
    if (!usersInBu.length) {
      return `<div class="bu-card" style="border-top-color:${BU_COLOR[bu]};opacity:.45">
        <div class="bu-card-name" style="color:${BU_COLOR[bu]}">${bu}</div>
        <div style="font-size:11px;color:#9ca3af;margin-top:8px">無人員</div>
      </div>`;
    }

    // ① 目標：全額計入（不切分）
    let target = 0;
    allMonthlyBudgets
      .filter(b => b.year === year && usersInBu.includes(b.owner))
      .forEach(b => { target += b.months.reduce((s, v) => s + (v || 0), 0); });

    // ② / ③ 達成：依月份計算
    //   - 若該月有手動認列值且 owner 主 BU 為當前 BU → 用手動認列值
    //   - 否則用該月「BU 標籤=此 BU」的 Won 商機加總
    let achieved = 0;
    usersInBu.forEach(owner => {
      const isOwnerPrimary = _userPrimaryBu(owner) === bu;
      const budRec = allMonthlyBudgets.find(b => b.owner === owner && b.year === year);
      for (let m = 1; m <= 12; m++) {
        const manual = budRec && budRec.actuals ? budRec.actuals[m - 1] : null;
        if (manual !== null && manual !== undefined) {
          if (isOwnerPrimary) achieved += manual;
          // 非主 BU：手動認列不算進此 BU；該月也不再加 Won 商機（避免雙重計算）
          continue;
        }
        // 無手動認列 → 該月該 BU 的 Won 商機
        achieved += allOpportunities
          .filter(o => o.stage === 'Won' && o.owner === owner && _inferItemBu(o) === bu)
          .filter(o => {
            const d = new Date(o.achievedDate || o.createdAt);
            return d.getFullYear() === year && d.getMonth() + 1 === m;
          })
          .reduce((s, o) => s + (parseFloat(o.amount) || 0), 0);
      }
    });

    target = Math.round(target);
    achieved = Math.round(achieved);
    const rate = target > 0 ? Math.min(100, Math.round(achieved / target * 100)) : 0;
    const color = rate >= 90 ? '#10b981' : rate >= 60 ? '#f59e0b' : '#ef4444';
    return `<div class="bu-card" style="border-top-color:${BU_COLOR[bu]}">
      <div class="bu-card-name" style="color:${BU_COLOR[bu]}">${bu} <span style="font-size:10px;color:#9ca3af;font-weight:500">${usersInBu.length}人</span></div>
      <div class="bu-card-row"><span class="bu-card-lbl">目標</span><span class="bu-card-val">${target > 0 ? target.toLocaleString() : '—'} K</span></div>
      <div class="bu-card-row"><span class="bu-card-lbl">已達</span><span class="bu-card-val">${achieved > 0 ? achieved.toLocaleString() : '—'} K</span></div>
      <div class="bu-card-rate" style="color:${color}">${target > 0 ? rate + '%' : '—'}</div>
      <div class="bu-card-bar"><div class="bu-card-bar-fill" style="width:${rate}%;background:${color}"></div></div>
    </div>`;
  }).join('');

  wrap.style.display = '';
  wrap.innerHTML = `
    <div class="bu-breakdown-card">
      <div class="bu-breakdown-header">
        <span class="bu-breakdown-title">📊 各 BU 業績總覽 — ${year} 年</span>
        <span style="font-size:11px;color:#9ca3af">目標全額計入｜達成依商機 BU 標籤分流</span>
      </div>
      <div class="bu-breakdown-grid">${cards}</div>
    </div>
  `;
}

// 渲染月度業績計畫卡
function renderMonthBudgetCard() {
  const wrap = $('monthBudgetWrap');
  if (!wrap) return;

  const year = new Date().getFullYear();
  const nowMonth = new Date().getMonth() + 1; // 1~12
  const role = window._myRole || '';
  const myUsername = window._myUsername || '';

  // 決定要顯示哪些業務的資料
  // manager1 視角：顯示全團隊彙總
  // 其他：只顯示自己
  let budgetRows; // [{ displayName, months:[12預算], owner }]

  if (['admin', 'manager1', 'manager2', 'secretary'].includes(role)) {
    // 主管視角：每一位有預算的業務各一行（或顯示合計）
    // 這裡為了簡潔，主管看的是自己的預算（如果有）+ 可切換年度
    // 若想看全體，後台有設定頁面
    budgetRows = allMonthlyBudgets.filter(b => b.year === year);
  } else {
    budgetRows = allMonthlyBudgets.filter(b => b.year === year && b.owner === myUsername);
  }

  if (!budgetRows.length) {
    // 主管以上不顯示（他們有更多視角）；一般業務顯示「尚未設定」提示
    if (['admin','manager1','manager2','secretary'].includes(role)) {
      wrap.style.display = 'none';
      return;
    }
    wrap.style.display = '';
    wrap.innerHTML = `
      <div class="mb-card">
        <div class="mb-card-header">
          <span class="mb-card-title">📅 月度業績計畫</span>
          <span style="font-size:12px;color:#9ca3af">${year} 年</span>
        </div>
        <div style="padding:24px 18px;text-align:center;color:#9ca3af;font-size:13px">
          尚未設定月度預算，請聯繫主管於後台設定。
        </div>
      </div>`;
    return;
  }

  wrap.style.display = '';

  const canEditActuals = ['admin', 'secretary'].includes(role);
  const monthLabels = ['1月','2月','3月','4月','5月','6月','7月','8月','9月','10月','11月','12月'];

  // 月度認列格子格式化：負數以紅色括號呈現（會計慣例）-30→(30)、-38%→(38%)；0/無資料→—
  function mbFmtVal(v, budget, decimals) {
    if (v < 0) {
      const a = decimals ? parseFloat(Math.abs(v).toFixed(1)) : Math.abs(v);
      return { disp: `(${a.toLocaleString()})`, cls: 'mb-td-red' };
    }
    if (v > 0) {
      const val = decimals ? parseFloat(v.toFixed(1)) : v;
      return { disp: val.toLocaleString(), cls: budget > 0 ? (v >= budget ? 'mb-td-green' : 'mb-td-orange') : 'mb-td-orange' };
    }
    return { disp: '—', cls: 'mb-td-muted' };
  }
  function mbFmtPct(v, budget) {
    const p = (budget > 0 && v !== 0) ? Math.round(v / budget * 100) : null;
    if (p === null) return { disp: '—', cls: 'mb-td-muted' };
    if (p < 0)      return { disp: `(${Math.abs(p)}%)`, cls: 'mb-td-red' };
    return { disp: `${p}%`, cls: p >= 100 ? 'mb-td-green' : 'mb-td-orange' };
  }

  // 為每個業務（或合計）產生一個表格
  const tables = budgetRows.map(b => {
    // 收入實際：只算 Debbie 手動輸入（actuals），不 fallback Won
    const actuals = monthLabels.map((_, i) => {
      return (b.actuals && b.actuals[i] !== null && b.actuals[i] !== undefined) ? b.actuals[i] : 0;
    });
    const hasManual = (b.actuals && b.actuals.some(v => v !== null && v !== undefined)) ||
                      (b.grossMarginActuals && b.grossMarginActuals.some(v => v !== null && v !== undefined));

    const totalBudget = b.months.reduce((s, v) => s + v, 0);
    const totalActual = actuals.reduce((s, v) => s + v, 0);
    const totalRevPct = totalBudget > 0 ? Math.round(totalActual / totalBudget * 100) : 0;

    // ── 毛利 ──────────────────────────────────────────────────
    const gmBudget = b.grossMargin || Array(12).fill(0);
    // 毛利實際：只算 Debbie 手動輸入（grossMarginActuals），不 fallback Won × 毛利率
    const gmActuals = monthLabels.map((_, i) => {
      return (b.grossMarginActuals && b.grossMarginActuals[i] !== null && b.grossMarginActuals[i] !== undefined) ? b.grossMarginActuals[i] : 0;
    });
    const totalGmBudget = gmBudget.reduce((s, v) => s + v, 0);
    const totalGmActual = gmActuals.reduce((s, v) => s + v, 0);
    const totalGmPct = totalGmBudget > 0 ? Math.round(totalGmActual / totalGmBudget * 100) : 0;

    // 季度小計（每 3 個月）
    const qBudget   = [0,0,0,0], qActual  = [0,0,0,0];
    const qGmBudget = [0,0,0,0], qGmActual = [0,0,0,0];
    for (let i = 0; i < 12; i++) {
      const q = Math.floor(i / 3);
      qBudget[q]    += b.months[i]   || 0;
      qActual[q]    += actuals[i]    || 0;
      qGmBudget[q]  += gmBudget[i]   || 0;
      qGmActual[q]  += gmActuals[i]  || 0;
    }

    // 在每個月份 i=2,5,8,11 之後插入 Q 小計 cell
    function withQuarters(monthsHtml, quartersHtml) {
      let out = '';
      for (let i = 0; i < 12; i++) {
        out += monthsHtml[i];
        if ((i + 1) % 3 === 0) out += quartersHtml[(i + 1) / 3 - 1];
      }
      return out;
    }

    // Header
    const headerMonths = monthLabels.map((m, i) => {
      const isCur = (i + 1) === nowMonth;
      const label = isCur ? '▶' + m : m;
      return `<th class="mb-th${isCur ? ' mb-cur-month' : ''}">${label}</th>`;
    });
    const headerQuarters = ['Q1','Q2','Q3','Q4'].map(q => `<th class="mb-th mb-q-col">${q}</th>`);
    const headerCells = withQuarters(headerMonths, headerQuarters);

    // 收入金額
    const budgetMonths = b.months.map((v, i) => {
      const isCur = (i + 1) === nowMonth;
      return `<td class="mb-td${isCur ? ' mb-cur-month' : ''}">${v > 0 ? v.toLocaleString() : '—'}</td>`;
    });
    const budgetQuarters = qBudget.map(v => `<td class="mb-td mb-q-col">${v > 0 ? v.toLocaleString() : '—'}</td>`);
    const budgetCells = withQuarters(budgetMonths, budgetQuarters);

    // 收入實際
    const actualMonths = actuals.map((v, i) => {
      const isCur = (i + 1) === nowMonth;
      const isManual = b.actuals && b.actuals[i] !== null && b.actuals[i] !== undefined;
      const { disp, cls } = mbFmtVal(v, b.months[i], false);
      const manualDot = isManual ? '<span class="mb-manual-dot" title="手動認列">●</span>' : '';
      return `<td class="mb-td ${cls}${isCur ? ' mb-cur-month' : ''}">${disp}${manualDot}</td>`;
    });
    const actualQuarters = qActual.map((v, q) => {
      const { disp, cls } = mbFmtVal(v, qBudget[q], false);
      return `<td class="mb-td mb-q-col ${cls}">${disp}</td>`;
    });
    const actualCells = withQuarters(actualMonths, actualQuarters);

    // 收入達成 %
    const pctMonths = actuals.map((v, i) => {
      const isCur = (i + 1) === nowMonth;
      const { disp, cls } = mbFmtPct(v, b.months[i]);
      return `<td class="mb-td ${cls}${isCur ? ' mb-cur-month' : ''}">${disp}</td>`;
    });
    const pctQuarters = qActual.map((v, q) => {
      const { disp, cls } = mbFmtPct(v, qBudget[q]);
      return `<td class="mb-td mb-q-col ${cls}">${disp}</td>`;
    });
    const pctCells = withQuarters(pctMonths, pctQuarters);

    // 毛利金額
    const gmBudgetMonths = gmBudget.map((v, i) => {
      const isCur = (i + 1) === nowMonth;
      return `<td class="mb-td${isCur ? ' mb-cur-month' : ''}">${v > 0 ? v.toLocaleString() : '—'}</td>`;
    });
    const gmBudgetQuarters = qGmBudget.map(v => `<td class="mb-td mb-q-col">${v > 0 ? v.toLocaleString() : '—'}</td>`);
    const gmBudgetCells = withQuarters(gmBudgetMonths, gmBudgetQuarters);

    // 毛利實際
    const gmActualMonths = gmActuals.map((v, i) => {
      const isCur = (i + 1) === nowMonth;
      const isManual = b.grossMarginActuals && b.grossMarginActuals[i] !== null && b.grossMarginActuals[i] !== undefined;
      const { disp, cls } = mbFmtVal(v, gmBudget[i], true);
      const manualDot = isManual ? '<span class="mb-manual-dot" title="手動認列">●</span>' : '';
      return `<td class="mb-td ${cls}${isCur ? ' mb-cur-month' : ''}">${disp}${manualDot}</td>`;
    });
    const gmActualQuarters = qGmActual.map((v, q) => {
      const { disp, cls } = mbFmtVal(v, qGmBudget[q], true);
      return `<td class="mb-td mb-q-col ${cls}">${disp}</td>`;
    });
    const gmActualCells = withQuarters(gmActualMonths, gmActualQuarters);

    // 毛利達成 %
    const gmPctMonths = gmActuals.map((v, i) => {
      const isCur = (i + 1) === nowMonth;
      const { disp, cls } = mbFmtPct(v, gmBudget[i]);
      return `<td class="mb-td ${cls}${isCur ? ' mb-cur-month' : ''}">${disp}</td>`;
    });
    const gmPctQuarters = qGmActual.map((v, q) => {
      const { disp, cls } = mbFmtPct(v, qGmBudget[q]);
      return `<td class="mb-td mb-q-col ${cls}">${disp}</td>`;
    });
    const gmPctCells = withQuarters(gmPctMonths, gmPctQuarters);

    // 合計欄顏色
    // 全年合計欄：同樣套「負數紅色括號」規則
    const totalActualFmt   = mbFmtVal(totalActual, totalBudget, false);
    const totalRevPctFmt   = mbFmtPct(totalActual, totalBudget);
    const totalGmActualFmt = mbFmtVal(totalGmActual, totalGmBudget, true);
    const totalGmPctFmt    = mbFmtPct(totalGmActual, totalGmBudget);

    // 取得業務員 displayName（透過 ownerMap 或 username）
    const ownerLabel = (_ownerMapCache && _ownerMapCache[b.owner]) ? _ownerMapCache[b.owner] : b.owner;
    const editBtn = canEditActuals
      ? `<button class="btn btn-sm btn-outline mb-edit-actual-btn" onclick="openMbActualModal(${jsArg(b.owner)},${year})">✏️ 編輯認列</button>`
      : '';
    const manualTag = hasManual
      ? `<span class="mb-manual-tag">含手動認列</span>` : '';

    return `
      <div class="mb-section">
        <div class="mb-section-header">
          <span class="mb-year-badge">${year} 年</span>
          ${budgetRows.length > 1 ? `<span style="font-size:13px;font-weight:600;color:#374151">${escapeHtml(ownerLabel)}</span>` : ''}
          ${manualTag}
          ${editBtn}
        </div>
        <div class="mb-table-wrap">
          <table class="mb-table">
            <thead>
              <tr>
                <th class="mb-th-label"></th>
                ${headerCells}
                <th class="mb-th mb-total-col">合計</th>
              </tr>
            </thead>
            <tbody>
              <tr>
                <td class="mb-row-label">收入金額</td>
                ${budgetCells}
                <td class="mb-td mb-total-col">${totalBudget > 0 ? totalBudget.toLocaleString() : '—'}</td>
              </tr>
              <tr>
                <td class="mb-row-label">收入實際</td>
                ${actualCells}
                <td class="mb-td ${totalActualFmt.cls} mb-total-col">${totalActualFmt.disp}</td>
              </tr>
              <tr>
                <td class="mb-row-label">收入達成</td>
                ${pctCells}
                <td class="mb-td ${totalRevPctFmt.cls} mb-total-col">${totalRevPctFmt.disp}</td>
              </tr>
              <tr class="mb-gm-divider"><td colspan="18"></td></tr>
              <tr>
                <td class="mb-gm-label">毛利金額</td>
                ${gmBudgetCells}
                <td class="mb-td mb-total-col">${totalGmBudget > 0 ? totalGmBudget.toLocaleString() : '—'}</td>
              </tr>
              <tr>
                <td class="mb-gm-label">毛利實際</td>
                ${gmActualCells}
                <td class="mb-td ${totalGmActualFmt.cls} mb-total-col">${totalGmActualFmt.disp}</td>
              </tr>
              <tr>
                <td class="mb-gm-label">毛利達成</td>
                ${gmPctCells}
                <td class="mb-td ${totalGmPctFmt.cls} mb-total-col">${totalGmPctFmt.disp}</td>
              </tr>
            </tbody>
          </table>
        </div>
      </div>`;
  });

  wrap.innerHTML = `
    <div class="mb-card">
      <div class="mb-card-header">
        <span class="mb-card-title">📅 月度業績計畫</span>
      </div>
      ${tables.join('')}
    </div>`;
}

// ── 月度認列 Modal ────────────────────────────────────────
let _mbActualOwner = '';
let _mbActualYear  = 0;

function openMbActualModal(owner, year) {
  _mbActualOwner = owner;
  _mbActualYear  = year;
  const overlay = $('mbActualOverlay');
  const grid    = $('mbActualGrid');
  const gmGrid  = $('mbGmActualGrid');
  if (!overlay || !grid) return;

  const ownerLabel = (_ownerMapCache && _ownerMapCache[owner]) ? _ownerMapCache[owner] : owner;
  const titleEl = $('mbActualTitle');
  if (titleEl) titleEl.textContent = `✏️ 編輯認列金額 — ${ownerLabel} ${year} 年`;

  const monthLabels = ['1月','2月','3月','4月','5月','6月','7月','8月','9月','10月','11月','12月'];
  const rec = allMonthlyBudgets.find(b => b.owner === owner && b.year === year);
  const existActuals   = rec && rec.actuals            ? rec.actuals            : Array(12).fill(null);
  const existGmActuals = rec && rec.grossMarginActuals ? rec.grossMarginActuals : Array(12).fill(null);

  const buildInputs = (data, gridId) => {
    const g = $(gridId);
    if (!g) return;
    g.innerHTML = monthLabels.map((m, i) => {
      const val = data[i] !== null && data[i] !== undefined ? data[i] : '';
      return `<div>
        <div style="font-size:12px;font-weight:700;color:#374151;margin-bottom:5px;text-align:center;background:#f3f4f6;border-radius:6px;padding:3px 0">${m}</div>
        <input type="number" min="0" step="any" value="${val}" placeholder="自動"
          style="width:100%;padding:8px 4px;border:1px solid #d1d5db;border-radius:8px;font-size:13px;text-align:center;background:#fff"
          oninput="updateMbActualTotal()">
      </div>`;
    }).join('');
  };

  buildInputs(existActuals,   'mbActualGrid');
  buildInputs(existGmActuals, 'mbGmActualGrid');

  updateMbActualTotal();
  overlay.style.display = 'flex';
}

function closeMbActualModal() {
  const overlay = $('mbActualOverlay');
  if (overlay) overlay.style.display = 'none';
}

function updateMbActualTotal() {
  const revInputs = document.querySelectorAll('#mbActualGrid input');
  const gmInputs  = document.querySelectorAll('#mbGmActualGrid input');
  const revTotal  = Array.from(revInputs).reduce((s, inp) => s + (parseFloat(inp.value) || 0), 0);
  const gmTotal   = Array.from(gmInputs).reduce((s, inp)  => s + (parseFloat(inp.value) || 0), 0);
  const lbl   = $('mbActualTotalLabel');
  const gmLbl = $('mbGmActualTotalLabel');
  if (lbl)   lbl.textContent   = revTotal.toLocaleString();
  if (gmLbl) gmLbl.textContent = gmTotal.toLocaleString();
}

async function saveMbActuals() {
  const revInputs = document.querySelectorAll('#mbActualGrid input');
  const gmInputs  = document.querySelectorAll('#mbGmActualGrid input');
  const actuals = Array.from(revInputs).map(inp =>
    inp.value === '' ? null : parseFloat(inp.value)
  );
  const grossMarginActuals = Array.from(gmInputs).map(inp =>
    inp.value === '' ? null : parseFloat(inp.value)
  );
  try {
    const res = await fetch(`${API}/monthly-budget/actuals`, {
      method: 'PUT',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ username: _mbActualOwner, year: _mbActualYear, actuals, grossMarginActuals })
    });
    if (!res.ok) { const e = await res.json(); showToast(e.error || '儲存失敗', 'error'); return; }
    showToast('✅ 認列金額已儲存');
    closeMbActualModal();
    // 重新載入並渲染
    await loadMonthlyBudget();
    renderMonthBudgetCard();
  } catch(e) { showToast('儲存失敗：' + e.message, 'error'); }
}

// ── 月度預算設定 Modal（秘書 / Admin 用）────────────────────
let _mbBudgetOwner = '';
let _mbBudgetYear  = 0;

function openMbBudgetModal(owner, year) {
  _mbBudgetOwner = owner;
  _mbBudgetYear  = year;
  const overlay = $('mbBudgetOverlay');
  const grid    = $('mbBudgetGrid');
  const gmGrid  = $('mbBudgetGmGrid');
  if (!overlay || !grid) return;

  const ownerLabel = (_ownerMapCache && _ownerMapCache[owner]) ? _ownerMapCache[owner] : owner;
  const titleEl = $('mbBudgetTitle');
  if (titleEl) titleEl.textContent = `📆 設定月度預算 — ${ownerLabel} ${year} 年`;

  const monthLabels = ['1月','2月','3月','4月','5月','6月','7月','8月','9月','10月','11月','12月'];
  const rec = allMonthlyBudgets.find(b => b.owner === owner && b.year === year);
  const existMonths = rec && rec.months ? rec.months : Array(12).fill(null);
  const existGm     = rec && rec.grossMargin ? rec.grossMargin : Array(12).fill(null);

  const buildBudgetInputs = (data, gridId, totalId) => {
    const g = $(gridId);
    if (!g) return;
    g.innerHTML = monthLabels.map((m, i) => {
      const val = data[i] !== null && data[i] !== undefined ? data[i] : '';
      return `<div>
        <div class="mb-bgt-label">${m}</div>
        <input class="mb-bgt-input" type="number" min="0" step="any" value="${val}" placeholder="0"
          oninput="updateMbBudgetTotal()">
      </div>`;
    }).join('');
  };

  buildBudgetInputs(existMonths, 'mbBudgetGrid',   'mbBudgetTotalLabel');
  buildBudgetInputs(existGm,     'mbBudgetGmGrid', 'mbBudgetGmTotalLabel');

  updateMbBudgetTotal();
  overlay.style.display = 'flex';
}

function closeMbBudgetModal() {
  const overlay = $('mbBudgetOverlay');
  if (overlay) overlay.style.display = 'none';
}

function updateMbBudgetTotal() {
  const revInputs = document.querySelectorAll('#mbBudgetGrid input');
  const gmInputs  = document.querySelectorAll('#mbBudgetGmGrid input');
  const revTotal  = Array.from(revInputs).reduce((s, inp) => s + (parseFloat(inp.value) || 0), 0);
  const gmTotal   = Array.from(gmInputs).reduce((s, inp)  => s + (parseFloat(inp.value) || 0), 0);
  const lbl   = $('mbBudgetTotalLabel');
  const gmLbl = $('mbBudgetGmTotalLabel');
  if (lbl)   lbl.textContent   = revTotal.toLocaleString();
  if (gmLbl) gmLbl.textContent = gmTotal.toLocaleString();
}

async function saveMbBudget() {
  const revInputs = document.querySelectorAll('#mbBudgetGrid input');
  const gmInputs  = document.querySelectorAll('#mbBudgetGmGrid input');
  const months = Array.from(revInputs).map(inp =>
    inp.value === '' ? 0 : parseFloat(inp.value) || 0
  );
  const grossMargin = Array.from(gmInputs).map(inp =>
    inp.value === '' ? 0 : parseFloat(inp.value) || 0
  );
  try {
    const res = await fetch(`${API}/monthly-budget`, {
      method: 'PUT',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ username: _mbBudgetOwner, year: _mbBudgetYear, months, grossMargin })
    });
    if (!res.ok) { const e = await res.json(); showToast(e.error || '儲存失敗', 'error'); return; }
    showToast('✅ 月度預算已儲存');
    closeMbBudgetModal();
    await loadMonthlyBudget();
    renderMonthBudgetCard();
  } catch(e) { showToast('儲存失敗：' + e.message, 'error'); }
}

async function loadGroups() {
  try {
    const res = await fetch(`${API}/groups`);
    allGroups = res.ok ? await res.json() : [];
  } catch { allGroups = []; }
}

// 取得某年某季的 Pipeline 金額（A+B+C stage，預計成交日落在該季）
// 商機預算比的分子：該季度「預計簽約日」落在這季的商機總額
// 涵蓋：A/B/C/D/Won 五個 stage（依預計簽約日歸屬於該季度即計入）
// 排除：已刪除 (lostOpportunities，allOpportunities 本身就不含)
// 歸屬於自己（或自己部門）的商機：排除 KA 跨部門共享的那些。
// KA 的用意是「大家都看得到公司的主要 Key Account」——所以 KA 頁面、看板照常顯示；
// 但別部門的 KA 商機金額不可滾入本部門的商機預算比、業績統計等計算，否則數字會爆掉。
function ownScopeOpps() {
  return allOpportunities.filter(o => !o._kaOnly);
}

function getQuarterPipeline(year, q) {
  const qStart = (q - 1) * 3 + 1;
  const qEnd   = q * 3;
  return ownScopeOpps()
    .filter(o => ['A', 'B', 'C', 'D', 'Won'].includes(o.stage))
    .filter(o => {
      if (!o.expectedDate) return false;
      const d = new Date(o.expectedDate);
      const m = d.getMonth() + 1;
      return d.getFullYear() === year && m >= qStart && m <= qEnd;
    })
    .reduce((sum, o) => sum + (parseFloat(o.amount) || 0), 0);
}

// 指定 owner 版本：給銷售預測報表「個人季度業績進度」用
function getQuarterPipelineForOwner(year, q, owner) {
  if (!owner) return 0;
  const qStart = (q - 1) * 3 + 1;
  const qEnd   = q * 3;
  return ownScopeOpps()
    .filter(o => o.owner === owner)
    .filter(o => ['A', 'B', 'C', 'D', 'Won'].includes(o.stage))
    .filter(o => {
      if (!o.expectedDate) return false;
      const d = new Date(o.expectedDate);
      const m = d.getMonth() + 1;
      return d.getFullYear() === year && m >= qStart && m <= qEnd;
    })
    .reduce((sum, o) => sum + (parseFloat(o.amount) || 0), 0);
}

// 取得某業務員某月最終實際值（手動認列優先，否則從 Won 商機自動計算）
function getMonthActualFinal(year, month, owner) {
  // 只算 Debbie 手動輸入；BU 規則：非主 BU 的 viewer 不算
  const rec = allMonthlyBudgets.find(b => b.owner === owner && b.year === year);
  if (!rec || !rec.actuals) return 0;
  const v = rec.actuals[month - 1];
  if (v === null || v === undefined) return 0;
  const viewerRole = window._myRole;
  const viewerBus = window._myBus || [];
  const isSelf = owner === window._myUsername;
  const isCrossViewer = ['admin','executive','accounting_manager','finance_manager'].includes(viewerRole);
  if (isSelf || isCrossViewer) return v;
  const ownerBus = (typeof _userBus === 'function') ? _userBus(owner) : [];
  const ownerPrimaryBu = ownerBus[0] || null;
  if (!viewerBus.length || (ownerPrimaryBu && viewerBus.includes(ownerPrimaryBu))) return v;
  return 0;
}

// 取得某業務某月的毛利實際（從 Won 商機 amount × grossMarginRate 計算）
function getGmActual(year, month, ownerFilter) {
  return ownScopeOpps()
    .filter(o => o.stage === 'Won')
    .filter(o => !ownerFilter || o.owner === ownerFilter)
    .filter(o => {
      const d = new Date(o.achievedDate || o.createdAt);
      return d.getFullYear() === year && d.getMonth() + 1 === month;
    })
    .reduce(function(s, o) {
      var amt = parseFloat(o.amount) || 0;
      var gmr = parseFloat(o.grossMarginRate) || 0;
      return s + amt * gmr / 100;
    }, 0);
}

// 毛利實際：手動認列優先，否則自動計算（同樣套用 BU 規則：手動認列只算 owner 主 BU）
function getGmActualFinal(year, month, owner) {
  // 只算 Debbie 手動輸入；BU 規則：非主 BU 的 viewer 不算
  var rec = allMonthlyBudgets.find(function(b) { return b.owner === owner && b.year === year; });
  if (!rec || !rec.grossMarginActuals) return 0;
  var v = rec.grossMarginActuals[month - 1];
  if (v === null || v === undefined) return 0;
  var viewerRole = window._myRole;
  var viewerBus = window._myBus || [];
  var isSelf = owner === window._myUsername;
  var isCrossViewer = ['admin','executive','accounting_manager','finance_manager'].includes(viewerRole);
  if (isSelf || isCrossViewer) return v;
  var ownerBus = (typeof _userBus === 'function') ? _userBus(owner) : [];
  var ownerPrimaryBu = ownerBus[0] || null;
  if (!viewerBus.length || (ownerPrimaryBu && viewerBus.includes(ownerPrimaryBu))) return v;
  return 0;
}

// 取得某年某季的成交金額，考慮手動認列覆蓋
function getQuarterAchieved(year, q, isManager1Mode, ownerForUser) {
  const qStart = (q - 1) * 3 + 1;
  const qEnd   = q * 3;

  if (!isManager1Mode && ownerForUser) {
    // 一般業務 / manager2：逐月加總（手動認列優先）
    let sum = 0;
    for (let m = qStart; m <= qEnd; m++) {
      sum += getMonthActualFinal(year, m, ownerForUser);
    }
    return sum;
  }

  if (isManager1Mode) {
    // 一級主管：只算 Debbie 手動認列（不再 fallback Won）；排除唯讀掛名主管鏡射
    const budgetRecs = allMonthlyBudgets.filter(b => b.year === year && !_isPureSup(b.owner));
    let sum = 0;
    budgetRecs.forEach(b => {
      for (let m = qStart; m <= qEnd; m++) sum += getMonthActualFinal(year, m, b.owner);
    });
    return sum;
  }

  // 沒有任何預算記錄或非主管視角時：實際達成為 0（只認 Debbie 手動輸入）
  return 0;
}

function getAchievedAmount(year) {
  return ownScopeOpps()
    .filter(o => o.stage === 'Won')
    .filter(o => {
      const y = o.achievedDate ? new Date(o.achievedDate).getFullYear()
                               : new Date(o.createdAt).getFullYear();
      return y === year;
    })
    .reduce((sum, o) => sum + (parseFloat(o.amount) || 0), 0);
}

function updateTargetCard() {
  const year = new Date().getFullYear();
  $('targetAchYear').textContent = `${year} 年度業績目標`;
  // 年度達成：逐月加總（手動認列優先），12 個月加總
  const myUsername = window._myUsername || '';
  const isM1 = window._myRole === 'manager1';
  const isExec = window._myRole === 'executive';
  // 秘書自己不背業績，看的是「所屬部門」的彙總（等同該部門一級主管看到的數字）。
  // 秘書的可見範圍本來就是同 BU 的業務/主管，所以用同一套彙總邏輯即可。
  const isSecretary = window._myRole === 'secretary';
  const isAggregator = isM1 || isExec || isSecretary;
  let achieved = 0;
  if (isAggregator) {
    // 一級主管 / 董事長/總經理：只彙總有手動認列的部屬（不再 fallback Won）；排除唯讀掛名主管鏡射
    const budgetRecs = allMonthlyBudgets.filter(b => b.year === year && b.owner !== myUsername && !_isPureSup(b.owner));
    budgetRecs.forEach(b => {
      for (let m = 1; m <= 12; m++) achieved += getMonthActualFinal(year, m, b.owner);
    });
  } else {
    for (let m = 1; m <= 12; m++) achieved += getMonthActualFinal(year, m, myUsername);
  }
  _countUp($('targetAchievedDisplay'), achieved, { suffix: ' K' });

  if (isAggregator) {
    // 一級主管 / 董事長總經理 / 秘書：年度業績目標 = 所有可見部屬月度預算「收入金額」加總；排除唯讀掛名主管鏡射
    const budgetRecs = allMonthlyBudgets.filter(b => b.year === year && b.owner !== myUsername && !_isPureSup(b.owner));
    const totalAmount = budgetRecs.reduce(function(sum, b) {
      return sum + b.months.reduce(function(s, v) { return s + (v || 0); }, 0);
    }, 0);
    if (!totalAmount) {
      $('targetAmountDisplay').textContent = '部屬尚未設定目標';
      $('targetRateDisplay').textContent = '--';
      $('targetProgressFill').style.width = '0%';
      updateQuarterCards(null, year, true);
      renderBuBreakdown();
      return;
    }
    const rate = Math.min(100, Math.round(achieved / totalAmount * 100));
    _countUp($('targetAmountDisplay'), totalAmount, { suffix: ' K' });
    _countUp($('targetRateDisplay'), rate, { suffix: '%' });
    $('targetProgressFill').style.width = rate + '%';
    updateQuarterCards(totalAmount, year, true);
    renderBuBreakdown();
    return;
  }

  // 一般業務 / manager2：顯示自己的年度目標
  const target = allTargets.find(t => t.year === year && t.owner === myUsername)
               || allTargets.find(t => t.year === year); // fallback（未設 _myUsername 時）
  if (!target || !target.amount) {
    $('targetAmountDisplay').textContent = '尚未設定';
    $('targetRateDisplay').textContent = '--';
    $('targetProgressFill').style.width = '0%';
    updateQuarterCards(null, year);
    return;
  }
  const rate = Math.min(100, Math.round(achieved / target.amount * 100));
  _countUp($('targetAmountDisplay'), target.amount, { suffix: ' K' });
  _countUp($('targetRateDisplay'), rate, { suffix: '%' });
  $('targetProgressFill').style.width = rate + '%';
  updateQuarterCards(target.amount, year);
}

function updateQuarterCards(annualAmount, year, isManager1Mode = false) {
  const wrap = $('quarterCardsWrap');
  if (!wrap) return;

  // ── 計算每季目標金額 ─────────────────────────────────────
  let qTargets; // [q1, q2, q3, q4] 各季目標金額
  let qRatioDisplay; // [q1%, q2%, q3%, q4%] 用於顯示的配比數字

  // 卡片式季度呈現一律使用「季度考核目標」（Admin 直接輸入的 K），與月度營運預算脫鉤。
  if (isManager1Mode) {
    // 一級主管 / 秘書：彙總可見部屬的季度考核目標（排除自己）
    const myU = window._myUsername || '';
    qTargets = [0, 0, 0, 0];
    Object.keys(allUserQuarterRatios || {}).forEach(u => {
      if (u === myU || _isPureSup(u)) return;
      const t = quarterTargetOf(u, year);
      for (let q = 0; q < 4; q++) qTargets[q] += t[q];
    });
  } else {
    qTargets = quarterTargetOf(window._myUsername || '', year);
  }
  const totalQ = qTargets.reduce((s, v) => s + v, 0);
  qRatioDisplay = qTargets.map(v => (totalQ > 0 ? Math.round(v / totalQ * 100) : 0));
  if (!totalQ) { wrap.style.display = 'none'; return; }

  wrap.style.display = '';
  const now = new Date();
  const curQ = Math.ceil((now.getMonth() + 1) / 3); // 1~4

  const labels  = ['Q1','Q2','Q3','Q4'];
  const months  = ['1 月 — 3 月','4 月 — 6 月','7 月 — 9 月','10 月 — 12 月'];

  const grid = $('quarterGrid');
  grid.innerHTML = '';

  labels.forEach((label, i) => {
    const q = i + 1;
    const ratio   = qRatioDisplay[i] || 0;
    const qTarget = qTargets[i] || 0;
    const qAch    = getQuarterAchieved(year, q, isManager1Mode, isManager1Mode ? null : (window._myUsername || ''));
    const gap     = qAch - qTarget;
    const isFuture = q > curQ;
    const isCurrent = q === curQ;
    const pct     = qTarget > 0 ? Math.min(100, Math.round(qAch / qTarget * 100)) : 0;
    // 真實達成率（不封頂，用於文字顯示；qTarget=0 時不顯示）
    const achRate = qTarget > 0 ? Math.round(qAch / qTarget * 100) : null;

    const card = document.createElement('div');
    card.className = 'q-card' + (isCurrent ? ' q-current' : '');

    const gapClass = isFuture ? 'q-muted' : (gap >= 0 ? 'q-gap-pos' : 'q-gap-neg');
    const achSuffix = (achRate === null) ? '' : ` (${achRate}%)`;
    const gapText  = isFuture ? '—' : (gap >= 0
      ? `▲ ${Math.abs(gap).toLocaleString()} K${achSuffix}`
      : `▼ ${Math.abs(gap).toLocaleString()} K${achSuffix}`);

    // OPR 計算
    const pipeline = getQuarterPipeline(year, q);
    const opr = qTarget > 0 ? pipeline / qTarget : 0;
    const oprMin = allOprRange.min || 1.1;
    const oprMax = allOprRange.max || 1.2;
    let oprColorClass, oprStatusClass, oprStatusText;
    if (opr < 1.0)            { oprColorClass = 'opr-red';    oprStatusClass = 's-crit'; oprStatusText = '🔴 嚴重不足'; }
    else if (opr < oprMin)    { oprColorClass = 'opr-orange'; oprStatusClass = 's-low';  oprStatusText = '🟡 略低'; }
    else if (opr <= oprMax)   { oprColorClass = 'opr-green';  oprStatusClass = 's-ok';   oprStatusText = '🟢 達標 ✓'; }
    else                      { oprColorClass = 'opr-blue';   oprStatusClass = 's-hi';   oprStatusText = '🔵 充足'; }

    // Zone bar：以 2.0 為最大值做比例；min/max 綠帶位置
    const barMax = Math.max(oprMax * 1.8, 2.0);
    const zonePct  = (v) => Math.min(100, Math.round(v / barMax * 100));
    const zoneLeft = zonePct(oprMin);
    const zoneW    = zonePct(oprMax) - zoneLeft;
    const fillLeft = Math.min(100, Math.round(opr / barMax * 100));
    let fillColor;
    if (opr < 1.0)          fillColor = '#ef4444';
    else if (opr < oprMin)  fillColor = '#f59e0b';
    else if (opr <= oprMax) fillColor = '#10b981';
    else                    fillColor = '#3b82f6';

    card.innerHTML = `
      ${isCurrent ? '<div class="cur-strip">▶ 當前季度</div>' : ''}
      <div class="q-header">
        <div>
          <div class="q-label">${label}</div>
          <div class="q-months">${months[i]}</div>
        </div>
        <div class="q-ratio-badge" title="該季佔全年目標的比重（由月度預算加總推得，非可設定的配比）">佔 ${ratio}%</div>
      </div>
      <div class="q-nums">
        <div class="q-row">
          <span class="q-row-label">季度目標</span>
          <span class="q-row-val">${qTarget.toLocaleString()} K</span>
        </div>
        <div class="q-row">
          <span class="q-row-label">已達成</span>
          <span class="q-row-val ${isFuture ? 'q-muted' : ''}">${isFuture ? '—' : qAch.toLocaleString() + ' K'}</span>
        </div>
        <div class="q-row">
          <span class="q-row-label">落差</span>
          <span class="q-row-val ${gapClass}">${gapText}</span>
        </div>
      </div>
      <div class="q-prog-wrap">
        <div class="q-prog-fill ${pct >= 100 ? 'q-prog-over' : ''}" style="width:${pct}%"></div>
      </div>
      <div class="opr-divider"></div>
      <div class="opr-title-row">
        <span class="opr-label">📊 商機預算比</span>
        <span class="opr-val ${oprColorClass}">${Math.round(opr * 100)}%</span>
      </div>
      <span class="opr-status ${oprStatusClass}">${oprStatusText}（目標 ${Math.round(oprMin * 100)}%~${Math.round(oprMax * 100)}%）</span>
      <div class="zone-bar-wrap">
        <div class="zone-bar-zone" style="left:${zoneLeft}%;width:${zoneW}%"></div>
        <div class="zone-bar-fill" style="left:${fillLeft}%;background:${fillColor}"></div>
      </div>
      <div class="zone-bar-labels">
        <span>0%</span><span>${Math.round(oprMin * 100)}%</span><span>${Math.round(oprMax * 100)}%</span><span>${Math.round(barMax * 100)}%</span>
      </div>
      <div class="opr-pipeline" title="含 A/B/C/D/Won 全部商機，依預計簽約日歸屬該季度，排除已刪除案件">該季度商機 ${pipeline.toLocaleString()} K</div>`;
    grid.appendChild(card);
  });
}

async function loadTargetsView() {
  // loadMonthlyBudget / loadUserBu：本頁 updateTargetCard → getMonthActualFinal 需要（手動認列 + BU 對應）。
  // 主管落點為「主管首頁」、不經 showDashboard，若不在此補載，manager1 的季度「已達成」會是 0。
  await Promise.all([loadTargets(), loadOpportunities(), loadUserQuarterRatios(), loadKeyAccounts(), loadMonthlyBudget(), loadUserBu()]);
  try {
    const res = await fetch(`${API}/lost-opportunities`);
    allLostOppsForTargets = res.ok ? await res.json() : [];
  } catch { allLostOppsForTargets = []; }
  try {
    const res = await fetch(`${API}/zombie-opportunities`);
    allZombieOpps = res.ok ? await res.json() : [];
  } catch { allZombieOpps = []; }
  renderZombieSection();

  // ── 一級主管：隱藏手動輸入，顯示彙整說明 ────────────────
  const targetSetCard = document.querySelector('.target-set-card');
  if (targetSetCard) {
    if (window._myRole === 'manager1') {
      targetSetCard.style.display = 'none';
      if (!$('manager1TargetNote')) {
        const note = document.createElement('div');
        note.id = 'manager1TargetNote';
        note.style.cssText = 'background:#eff6ff;border:1px solid #bfdbfe;border-radius:12px;padding:14px 18px;margin-bottom:16px;font-size:13px;color:#1e40af;line-height:1.6';
        note.innerHTML = `<strong>📋 一級主管的年度業績目標</strong>由所有部屬（二級主管 + 業務）的月度預算<strong>自動加總</strong>，無需手動設定。<br>季度目標則由月度預算每 3 個月加總得出；要調整請至各業務卡片的「📆 設定月度預算」。`;
        targetSetCard.parentNode.insertBefore(note, targetSetCard);
      }
    } else if (window._myRole === 'secretary') {
      targetSetCard.style.display = 'none';
      if (!$('secretaryTargetNote')) {
        const note = document.createElement('div');
        note.id = 'secretaryTargetNote';
        note.style.cssText = 'background:#f0fdf4;border:1px solid #bbf7d0;border-radius:12px;padding:14px 18px;margin-bottom:16px;font-size:13px;color:#166534;line-height:1.6';
        note.innerHTML = `<strong>📋 秘書職能</strong>：在下方查看各業務員的達成率，並可為各業務員設定<strong>季度目標金額</strong>與<strong>月度業績預算</strong>。`;
        targetSetCard.parentNode.insertBefore(note, targetSetCard);
      }
    } else {
      targetSetCard.style.display = '';
    }
  }

  const curYear = new Date().getFullYear();

  if (window._myRole !== 'manager1' && window._myRole !== 'secretary') {
    // 年度選單
    const yearSel = $('targetYearSel');
    yearSel.innerHTML = '';
    for (let y = curYear + 1; y >= curYear - 3; y--) {
      const o = document.createElement('option');
      o.value = y; o.textContent = y + ' 年';
      if (y === curYear) o.selected = true;
      yearSel.appendChild(o);
    }
    // 帶入目前年度目標
    const myUsername = window._myUsername || '';
    const cur = allTargets.find(t => t.year === curYear && t.owner === myUsername)
              || allTargets.find(t => t.year === curYear);
    if (cur) $('targetAmountInput').value = cur.amount;

    if (!yearSel._listenerBound) {
      yearSel._listenerBound = true;
      yearSel.addEventListener('change', function () {
        const t = allTargets.find(x => x.year === parseInt(this.value) && x.owner === (window._myUsername || ''))
                || allTargets.find(x => x.year === parseInt(this.value));
        $('targetAmountInput').value = t ? t.amount : '';
      });
    }
  }

  // 歷史目標
  renderTargetHistory();

  // ── 主管業績達成率總覽（manager1 / manager2 / admin / secretary 才顯示）──
  if (['manager1', 'manager2', 'admin', 'secretary'].includes(window._myRole)) {
    const section = $('managerAchSection');
    if (section) {
      section.style.display = 'block';
      // 建立年度選單（只建一次）
      if (!managerAchYearBuilt) {
        managerAchYearBuilt = true;
        const achYearSel = $('managerAchYear');
        achYearSel.innerHTML = '';
        for (let y = curYear + 1; y >= curYear - 3; y--) {
          const opt = document.createElement('option');
          opt.value = y; opt.textContent = y + ' 年';
          if (y === curYear) opt.selected = true;
          achYearSel.appendChild(opt);
        }
        achYearSel.addEventListener('change', () => loadManagerAchievement(parseInt(achYearSel.value)));
      }
      loadManagerAchievement(curYear);
    }
  }

  // 商機列表篩選年度選單
  const oppYearSel = $('oppFilterYear');
  const years = [...new Set(allOpportunities.map(o =>
    new Date(o.createdAt).getFullYear()
  ))].sort((a,b) => b - a);
  oppYearSel.innerHTML = '<option value="">全部年度</option>';
  years.forEach(y => {
    const o = document.createElement('option');
    o.value = y; o.textContent = y + ' 年';
    if (y === curYear) o.selected = true;
    oppYearSel.appendChild(o);
  });

  renderOppTable();
  updateTargetCard();
}

function renderTargetHistory() {
  const hist = $('targetHistory');
  if (allTargets.length === 0) { hist.innerHTML = ''; return; }
  hist.innerHTML = allTargets
    .sort((a,b) => b.year - a.year)
    .map(t => {
      const ach = getAchievedAmount(t.year);
      const rate = t.amount ? Math.round(ach / t.amount * 100) : 0;
      return `<div class="target-history-chip">
        <span class="target-history-year">${t.year} 年</span>
        <span class="target-history-amt">目標 ${t.amount.toLocaleString()} K</span>
        <span class="target-history-ach">已達成 ${ach.toLocaleString()} K（${rate}%）</span>
      </div>`;
    }).join('');
}

$('saveTargetBtn').addEventListener('click', async () => {
  const year   = parseInt($('targetYearSel').value);
  const amount = parseFloat($('targetAmountInput').value);
  if (!year || isNaN(amount) || amount < 0) { showToast('請填入正確的目標金額'); return; }
  try {
    await fetch(`${API}/targets`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ year, amount })
    });
    await loadTargets();
    renderTargetHistory();
    updateTargetCard();
    showToast(`${year} 年度目標已儲存：${amount.toLocaleString()} K`);
  } catch { showToast('儲存失敗，請重試'); }
});

// ── 商機列表渲染 ─────────────────────────────────────────
const OPP_STAGE_LABELS = {
  A: 'A｜Commit', B: 'B｜Upside', C: 'C｜Pipeline',
  D: 'D｜靜止中', Won: '🏆 Won'
};
const OPP_STAGE_COLORS = {
  A: '#c5221f', B: '#e37400', C: '#1a73e8', D: '#888', Won: '#1e8e3e'
};

function renderOppTable() {
  const filterYear  = $('oppFilterYear').value;
  const filterStage = $('oppFilterStage').value;
  const tbody = $('oppTableBody');
  const empty = $('oppEmpty');

  const showingDeleted = filterStage === '已刪除';

  // ── 正常商機 ──
  let list = [];
  if (!showingDeleted) {
    list = [...allOpportunities];
    if (filterYear)  list = list.filter(o => new Date(o.createdAt).getFullYear() === parseInt(filterYear));
    if (filterStage) list = list.filter(o => o.stage === filterStage);
    list.sort((a,b) => new Date(b.createdAt) - new Date(a.createdAt));
  }

  // ── 已刪除商機（底部附加 or 獨立顯示）──
  let lostList = [];
  if (showingDeleted || !filterStage) {
    lostList = [...allLostOppsForTargets];
    if (filterYear) lostList = lostList.filter(o => new Date(o.createdAt||o.deletedAt).getFullYear() === parseInt(filterYear));
    lostList.sort((a,b) => new Date(b.deletedAt||0) - new Date(a.deletedAt||0));
  }

  const totalRows = list.length + lostList.length;
  if (totalRows === 0) {
    tbody.innerHTML = '';
    empty.style.display = 'block';
    return;
  }
  empty.style.display = 'none';

  // 殭屍商機 ID Set（供列標記用）
  const zombieMap = new Map(allZombieOpps.map(z => [z.id, z]));

  // ── 正常列渲染 ──
  const activeRows = list.map(o => {
    const won     = o.stage === 'Won';
    const zombie  = zombieMap.get(o.id);
    const zombieCls = zombie ? (zombie.severity === 'danger' ? 'opp-zombie-danger' : 'opp-zombie-warn') : '';
    const zombieBadge = zombie
      ? `<span class="opp-zombie-badge ${zombie.severity === 'danger' ? 'z-badge-danger' : 'z-badge-warn'}"
             title="${escapeHtml(zombie.reasons.join(' | '))}">🧟</span> `
      : '';
    const stageOpts = ['A','B','C','D','Won'].map(s =>
      `<option value="${s}" ${o.stage===s?'selected':''}>${OPP_STAGE_LABELS[s]||s}</option>`
    ).join('');
    return `<tr class="${won ? 'opp-won-row' : ''} ${zombieCls}" data-id="${o.id}">
      <td data-label="建立日期">${o.createdAt ? escapeHtml(o.createdAt.slice(0,10)) : ''}</td>
      <td data-label="客戶公司">${zombieBadge}${kaCompanyMark(o.company)}${escapeHtml(o.company||'-')}</td>
      <td data-label="聯絡人">${escapeHtml(o.contactName||'-')}</td>
      <td data-label="商機類別">${escapeHtml(o.category||'-')}</td>
      <td data-label="商品項目" style="max-width:160px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap" title="${escapeHtml(o.product||'')}">${escapeHtml(o.product||'-')}${o.dealId ? `<div class="opp-dealid-line" title="SAP Deal ID：${escapeHtml(o.dealId)}">SAP Deal ID：${escapeHtml(o.dealId)}</div>` : ''}</td>
      <td data-label="預估金額（K）" style="text-align:right;font-weight:700">${o.amount ? Number(o.amount).toLocaleString() : '-'}</td>
      <td data-label="預計成交日">${escapeHtml(o.expectedDate || '-')}</td>
      <td data-label="狀態">
        <select class="opp-stage-sel" data-id="${o.id}" style="color:${OPP_STAGE_COLORS[o.stage]||'#333'}">${stageOpts}</select>
      </td>
      <td data-label="操作">
        ${won
          ? `<span style="font-size:12px;color:#34a853">已計入業績</span>`
          : `<button class="btn btn-sm btn-primary opp-won-btn" data-id="${o.id}">標記成交</button>`
        }
      </td>
    </tr>`;
  }).join('');

  // ── 已刪除列渲染 ──
  // 分隔列：只要有 lost 資料就顯示（不管是否混合顯示）
  const deletedSeparator = lostList.length > 0
    ? `<tr class="opp-lost-separator"><td colspan="9">💔 已刪除商機（可還原）</td></tr>`
    : '';

  const lostRows = lostList.map(o => {
    const deletedDate = o.deletedAt ? o.deletedAt.slice(0,10) : '';
    const reason = o.deleteReason ? `<span class="opp-lost-reason" title="${escapeHtml(o.deleteReason)}">原因：${escapeHtml(o.deleteReason)}</span>` : '';
    return `<tr class="opp-lost-row" data-id="${o.id}">
      <td data-label="建立日期"><span class="opp-lost-date">${o.createdAt ? o.createdAt.slice(0,10) : '-'}</span></td>
      <td data-label="客戶公司">${kaCompanyMark(o.company)}${escapeHtml(o.company || '-')}</td>
      <td data-label="聯絡人">${escapeHtml(o.contactName || '-')}</td>
      <td data-label="商機類別">${escapeHtml(o.category || '-')}</td>
      <td data-label="商品項目" style="max-width:160px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap" title="${escapeHtml(o.product||'')}">${escapeHtml(o.product || '-')}</td>
      <td data-label="預估金額（K）" style="text-align:right">${o.amount ? Number(o.amount).toLocaleString() : '-'}</td>
      <td data-label="預計成交日">${escapeHtml(o.expectedDate || '-')}</td>
      <td data-label="狀態">
        <span class="opp-lost-badge">💔 流失</span>
        ${reason}
        ${deletedDate ? `<div style="font-size:11px;color:#aaa;margin-top:2px">刪除於 ${escapeHtml(deletedDate)}</div>` : ''}
      </td>
      <td data-label="操作">
        <button class="btn btn-sm opp-restore-btn" data-id="${o.id}" title="還原此商機至 Pipeline 階段">↩️ 還原</button>
      </td>
    </tr>`;
  }).join('');

  tbody.innerHTML = activeRows
    + (lostList.length > 0 ? deletedSeparator + lostRows : '');

  // 狀態下拉更新
  tbody.querySelectorAll('.opp-stage-sel').forEach(sel => {
    sel.addEventListener('change', async function () {
      await updateOppStage(this.dataset.id, this.value);
    });
  });

  // 標記成交按鈕
  tbody.querySelectorAll('.opp-won-btn').forEach(btn => {
    btn.addEventListener('click', async function () {
      await updateOppStage(this.dataset.id, 'Won', true);
    });
  });

  // 還原按鈕
  tbody.querySelectorAll('.opp-restore-btn').forEach(btn => {
    btn.addEventListener('click', async function () {
      const id = this.dataset.id;
      const opp = allLostOppsForTargets.find(o => o.id === id);
      const name = opp ? (opp.company || opp.product || id) : id;
      if (!confirm(`確定要還原商機「${name}」嗎？\n還原後將回到 C｜Pipeline 階段；因這筆商機作廢而失效的報價單會一併恢復。`)) return;
      try {
        const r = await fetch(`${API}/opportunities/restore/${id}`, { method: 'POST' });
        if (!r.ok) { const e = await r.json(); showToast('還原失敗：' + (e.error||'未知錯誤')); return; }
        showToast('✅ 商機已還原至 C｜Pipeline 階段');
        // 重新載入
        await loadOpportunities();
        const res2 = await fetch(`${API}/lost-opportunities`);
        allLostOppsForTargets = res2.ok ? await res2.json() : [];
        renderOppTable();
        updateTargetCard();
        updateStatCards();
        renderDashboardCharts();
      } catch { showToast('還原失敗，請重試'); }
    });
  });
}

async function updateOppStage(id, stage, confirmWon = false) {
  const isWon = stage === 'Won';
  if (confirmWon && !confirm(`確認將此商機標記為【${stage}】並計入年度業績？`)) return;
  try {
    const body = { stage };
    if (isWon) {
      // 補成交日期但不覆蓋已有值（讓使用者回填歷史資料時可保留舊日期）
      const opp = allOpportunities.find(o => o.id === id);
      if (!opp || !opp.achievedDate) {
        body.achievedDate = new Date().toISOString().slice(0, 10);
      }
    }
    const _oppT = allOpportunities.find(o => o.id === id);
    const _rT = await oppPutWithTerm(id, body, _oppT, _oppT && _oppT.product);
    if (_rT === null) { renderOppTable(); return; }   // 成交期間視窗取消：不改階段，下拉選單還原
    if (!_rT.ok && window.ITTSMaTasks && window.ITTSMaTasks.enabled()) {   // 功能啟用時才顯示失敗（未啟用維持原本不檢查的行為）
      const _eT = await _rT.json().catch(() => ({}));
      showToast('❌ 更新失敗：' + (_eT.error || _rT.status));
      renderOppTable();
      return;
    }
    await loadOpportunities();
    renderOppTable();
    renderTargetHistory();
    updateTargetCard();
    updateStatCards();
    renderDashboardCharts();
    if (currentSection === 'prospects' || currentSection === 'contacts') loadContacts();
    if (stage === 'Won') {
      const opp = allOpportunities.find(x => x.id === id);
      if (opp) {
        celebrateWon(opp);
        setTimeout(() => promptConvertToCustomer(opp), 3600);
      }
    } else {
      showToast(isWon ? `✅ 已標記成交，計入年度業績` : '商機狀態已更新');
    }
  } catch { showToast('更新失敗，請重試'); }
}

$('oppFilterYear').addEventListener('change', renderOppTable);
$('oppFilterStage').addEventListener('change', renderOppTable);

// ── 銷售預測報表 ─────────────────────────────────────────
let forecastYear = new Date().getFullYear();
let forecastSelectedStages = [];   // 空陣列 = 全部階段

// 階段 → 把握度%
const STAGE_CONFIDENCE = { D: 10, C: 25, B: 50, A: 90, Won: 100 };
// 階段 → 把握度顯示標籤
const STAGE_CONF_LABEL = { A: 'Commit', B: 'Upside', C: 'Pipeline', Won: 'Won' };

// 業務人員（從登入資訊取得）
let forecastSalesPerson = '';
// 用戶名稱對應表（username → displayName），供多用戶報表顯示
let forecastUserMap = {};
// username → [顯示名稱, 暱稱]（可搜尋人員下拉比對用；舊版後端沒有 detail 時為空）
let forecastUserAliases = {};
let forecastSalesSS = null;   // ITTSSearchSelect.enhance（多選模式）的回傳物件
// 業務篩選的「選取集合」（帳號陣列）：空陣列 = 全部業務（與 forecastSelectedStages 同語意）。
// 原 <select id="forecastSalesFilter"> 只當資料來源（選項清單）；多選模式下它的 .value 不可信（只反映第一個），所有讀取一律改用本陣列。
let forecastSelectedOwners = [];
// 表頭排序狀態：null = 預設（依預定簽約日）；'amount' = 合約金額；'profit' = 毛利金額
// 方向：'desc' | 'asc'
let forecastSortKey = null;
let forecastSortDir = 'desc';
// 表頭金額篩選狀態（null = 不套用）
let forecastFilterAmount = { min: null, max: null };
let forecastFilterProfit = { min: null, max: null };

async function loadForecastView() {
  await Promise.all([
    loadOpportunities(),
    allVisits.length === 0 ? fetch(`${API}/visits`).then(r=>r.json()).then(d=>{ allVisits=d; }) : Promise.resolve(),
    loadKeyAccounts(),
    // 季度「已達成」需要：① 秘書手動認列（月度預算 actuals）② BU 對應（認列的 BU 權限判斷）
    // 一級/二級主管、董總登入落點是「主管首頁」，不經過 showDashboard，這兩份資料不會被載入，
    // 導致 getMonthActualFinal 永遠讀到空陣列 → 已達成全 0。此處自行補載，讓本報表自給自足。
    loadMonthlyBudget(),
    loadUserBu()
  ]);
  if (!forecastSalesPerson) {
    try {
      const r = await fetch(`${API}/me`);
      const u = await r.json();
      forecastSalesPerson = u.displayName || u.username || '';
    } catch { /* ignore */ }
  }
  // 取得可見用戶名稱對應表（秘書/主管才有多筆）
  try {
    const r = await fetch(`${API}/usermap?detail=1`);
    if (r.ok) {
      const raw = await r.json();
      // ?detail=1 的值是 {label, displayName, nickname}；舊版後端回字串 → 相容處理
      forecastUserMap = {}; forecastUserAliases = {};
      Object.entries(raw).forEach(([u, v]) => {
        if (v && typeof v === 'object') { forecastUserMap[u] = v.label || u; forecastUserAliases[u] = [v.displayName, v.nickname].filter(Boolean); }
        else forecastUserMap[u] = v;
      });
    }
  } catch { /* ignore */ }
  initForecastYearSel();
  initForecastSalesFilter();   // 載入 userMap 後再填入業務選單
  renderForecastTable();
}

function initForecastYearSel() {
  const sel = $('forecastYear');
  if (sel.options.length) return;
  const cur = new Date().getFullYear();
  for (let y = cur - 1; y <= cur + 2; y++) {
    const o = document.createElement('option');
    o.value = y; o.textContent = `${y} 年`;
    if (y === forecastYear) o.selected = true;
    sel.appendChild(o);
  }
  sel.addEventListener('change', () => { forecastYear = parseInt(sel.value); renderForecastTable(); });

}

function initForecastSalesFilter() {
  // 集團PM 只看一位 owner（usermap 後端只回傳那一位），下拉沒意義 → 直接隱藏
  if (userPermissions.role === 'tecopm') {
    const salesFilter0 = $('forecastSalesFilter');
    if (salesFilter0) salesFilter0.style.display = 'none';
    if (forecastSalesSS) forecastSalesSS.setVisible(false);
    forecastSelectedOwners = [];
    return;
  }
  const canFilter = ['admin','manager1','manager2','secretary'].includes(userPermissions.role);
  const salesFilter = $('forecastSalesFilter');

  // 業務人員篩選：只限主管/秘書
  if (canFilter && salesFilter) {
    salesFilter.style.display = '';
    const existingVals = new Set(Array.from(salesFilter.options).map(o => o.value));
    Object.entries(forecastUserMap).forEach(([username, displayName]) => {
      if (!existingVals.has(username)) {
        const o = document.createElement('option');
        o.value = username;
        o.textContent = displayName || username;
        salesFilter.appendChild(o);
      }
    });
    if (!salesFilter.dataset.bound) {
      // 元件每次勾選／全選／清除都對 select 觸發 change：同步選取集合後重算（沒有元件時退回單選語意）
      salesFilter.addEventListener('change', () => {
        forecastSelectedOwners = forecastSalesSS ? forecastSalesSS.getSelected() : (salesFilter.value ? [salesFilter.value] : []);
        renderForecastTable();
      });
      salesFilter.dataset.bound = '1';
    }
    // 升級成可搜尋人員下拉：原 select 仍是資料來源（.value／change 不變），只是改由自訂面板操作
    if (window.ITTSSearchSelect) {
      if (!forecastSalesSS) forecastSalesSS = ITTSSearchSelect.enhance(salesFilter, { aliases: forecastUserAliases, multiple: true, allLabel: '全部業務' });
      else forecastSalesSS.refresh();
      forecastSelectedOwners = forecastSalesSS.getSelected();
      salesFilter.style.display = 'none';   // 上面 canFilter 分支每次呼叫都會把原 select 顯示出來，這裡再藏回去
      forecastSalesSS.setVisible(true);
    }
  }

  // BU 篩選：只對「可看全公司」的跨 BU 角色顯示（一般業務本來就只有自己 BU 的資料）
  const buFilter = $('forecastBuFilter');
  if (buFilter) {
    const isCrossBu = ['admin','executive','accounting_manager','finance_manager'].includes(userPermissions.role);
    buFilter.style.display = isCrossBu ? '' : 'none';
    if (isCrossBu && !buFilter.dataset.bound) {
      buFilter.addEventListener('change', renderForecastTable);
      buFilter.dataset.bound = '1';
    }
  }

  // 階段多選：所有角色都顯示
  initForecastStageMultiSel();
}

function initForecastStageMultiSel() {
  const wrap  = $('forecastStageWrap');
  const btn   = $('forecastStageBtn');
  const panel = $('forecastStagePanel');
  if (!wrap || !btn || !panel) return;
  if (wrap.dataset.bound) return;
  wrap.dataset.bound = '1';

  wrap.style.display = '';

  // 按鈕開/關 panel
  btn.addEventListener('click', (e) => {
    e.stopPropagation();
    const open = panel.style.display !== 'none';
    panel.style.display = open ? 'none' : '';
  });

  // 點 checkbox → 更新 state + 重算
  panel.addEventListener('change', (e) => {
    if (!e.target.classList.contains('fc-stage-chk')) return;
    forecastSelectedStages = Array.from(
      panel.querySelectorAll('.fc-stage-chk:checked')
    ).map(c => c.value);
    _updateForecastStageBtn();
    renderForecastTable();
  });

  // 點外部關閉
  document.addEventListener('click', (e) => {
    if (!wrap.contains(e.target)) panel.style.display = 'none';
  }, true);

  function _updateForecastStageBtn() {
    const n = forecastSelectedStages.length;
    const STAGE_NAMES = { A:'Commit', B:'Upside', C:'Pipeline', Won:'Won' };
    if (n === 0) {
      btn.textContent = '全部階段 ▾';
      btn.classList.remove('active');
    } else if (n === 1) {
      btn.textContent = (STAGE_NAMES[forecastSelectedStages[0]] || forecastSelectedStages[0]) + ' ▾';
      btn.classList.add('active');
    } else {
      btn.textContent = `已選 ${n} 個階段 ▾`;
      btn.classList.add('active');
    }
  }
}

function getForecastOpps(year) {
  const ownerSet = forecastSelectedOwners.length ? new Set(forecastSelectedOwners) : null;   // 空 = 不篩
  const buVal = $('forecastBuFilter') ? $('forecastBuFilter').value : '';

  return ownScopeOpps().filter(o => {
    if (!o.expectedDate) return false;
    if (o.stage === 'D') return false;          // D 階段不納入銷售預測
    if (new Date(o.expectedDate).getFullYear() !== year) return false;
    if (ownerSet && !ownerSet.has(o.owner)) return false;   // 業務人員篩選（可多位）
    if (buVal && o.category !== buVal) return false;      // BU 篩選（比對畫面顯示的「BU」欄＝o.category，資料齊全）
    if (forecastSelectedStages.length && !forecastSelectedStages.includes(o.stage)) return false;  // 多選階段篩選
    return true;
  });
}

// 開啟金額篩選浮窗（合約金額 / 毛利金額共用）
function openForecastFilterPopup(key, anchor) {
  // 移除已存在的浮窗
  document.querySelectorAll('.ft-filter-popup').forEach(p => p.remove());
  const cur = key === 'amount' ? forecastFilterAmount : forecastFilterProfit;
  const label = key === 'amount' ? '合約金額' : '毛利金額';
  const popup = document.createElement('div');
  popup.className = 'ft-filter-popup';
  popup.innerHTML = `
    <div class="ft-filter-title">🔍 篩選 ${label}（NT$K）</div>
    <div class="ft-filter-row">
      <span class="ft-filter-op">≥</span>
      <input type="number" id="ftFilterMin" placeholder="最小金額" value="${cur.min ?? ''}" step="1">
      <span class="ft-filter-unit">K</span>
    </div>
    <div class="ft-filter-row">
      <span class="ft-filter-op">≤</span>
      <input type="number" id="ftFilterMax" placeholder="最大金額" value="${cur.max ?? ''}" step="1">
      <span class="ft-filter-unit">K</span>
    </div>
    <div class="ft-filter-hint">兩個都填 = 範圍；只填一個 = 單邊；都空白 = 不篩選</div>
    <div class="ft-filter-btns">
      <button type="button" class="ft-filter-clear">清除</button>
      <button type="button" class="ft-filter-apply">套用</button>
    </div>
  `;
  // 定位：anchor 下方
  const rect = anchor.getBoundingClientRect();
  popup.style.position = 'fixed';
  popup.style.top  = (rect.bottom + 4) + 'px';
  popup.style.left = Math.max(8, rect.left - 80) + 'px';
  document.body.appendChild(popup);
  setTimeout(() => $v('ftFilterMin')?.focus(), 50);

  const closePopup = () => popup.remove();
  popup.querySelector('.ft-filter-clear').addEventListener('click', () => {
    if (key === 'amount') forecastFilterAmount = { min: null, max: null };
    else if (key === 'profit') forecastFilterProfit = { min: null, max: null };
    closePopup();
    renderForecastTable();
  });
  popup.querySelector('.ft-filter-apply').addEventListener('click', () => {
    const minV = popup.querySelector('#ftFilterMin').value.trim();
    const maxV = popup.querySelector('#ftFilterMax').value.trim();
    const min = minV === '' ? null : parseFloat(minV);
    const max = maxV === '' ? null : parseFloat(maxV);
    // 驗證：若兩者都填且 min > max → 提示
    if (min !== null && max !== null && min > max) {
      alert('「最小金額」不可大於「最大金額」');
      return;
    }
    if (key === 'amount') forecastFilterAmount = { min, max };
    else if (key === 'profit') forecastFilterProfit = { min, max };
    closePopup();
    renderForecastTable();
  });
  // Enter 套用、Esc 取消
  popup.querySelectorAll('input').forEach(inp => {
    inp.addEventListener('keydown', (e) => {
      if (e.key === 'Enter') popup.querySelector('.ft-filter-apply').click();
      if (e.key === 'Escape') closePopup();
    });
  });
  // 點外面關閉
  setTimeout(() => {
    document.addEventListener('click', function outsideClick(e) {
      if (!popup.contains(e.target) && !e.target.closest('.ft-filter-icon')) {
        closePopup();
        document.removeEventListener('click', outsideClick);
      }
    });
  }, 0);
}

function renderForecastTable() {
  const year = forecastYear;
  let opps = getForecastOpps(year);

  // ── 表頭金額篩選（合約金額 / 毛利金額）── 套用後再做摘要與排序
  const profitOf = (o) => (parseFloat(o.amount) || 0) * (parseFloat(o.grossMarginRate) || 0) / 100;
  const fa = forecastFilterAmount;
  const fp = forecastFilterProfit;
  if (fa.min !== null || fa.max !== null) {
    opps = opps.filter(o => {
      const v = parseFloat(o.amount) || 0;
      if (fa.min !== null && v < fa.min) return false;
      if (fa.max !== null && v > fa.max) return false;
      return true;
    });
  }
  if (fp.min !== null || fp.max !== null) {
    opps = opps.filter(o => {
      const v = profitOf(o);
      if (fp.min !== null && v < fp.min) return false;
      if (fp.max !== null && v > fp.max) return false;
      return true;
    });
  }

  // ── 摘要卡 ── (amount 已是 K，直接加總)
  const totContract = opps.reduce((s, o) => s + (parseFloat(o.amount) || 0), 0);
  const totGrossProfit = opps.reduce((s, o) => {
    const amt = parseFloat(o.amount) || 0;
    const gm  = parseFloat(o.grossMarginRate) || 0;
    return s + amt * gm / 100;
  }, 0);
  const wonOpps = opps.filter(o => o.stage === 'Won');
  const totWon = wonOpps.reduce((s, o) => s + (parseFloat(o.amount) || 0), 0);

  // ── 篩選標籤（顯示目前套用的條件）──
  const ownerLabels = forecastSelectedOwners.map(u => forecastUserMap[u] || u);
  // 人數多時摘要成「前 3 位＋等 N 人」，避免標籤列爆版
  const salesLabels = ownerLabels.length > 3 ? [...ownerLabels.slice(0, 3), `等 ${ownerLabels.length} 位業務`] : ownerLabels;
  const STAGE_TAG_NAMES = { A:'A｜Commit', B:'B｜Upside', C:'C｜Pipeline', Won:'Won' };
  const stageLabels = forecastSelectedStages.map(s => STAGE_TAG_NAMES[s] || s);
  const filterTags = [...salesLabels, ...stageLabels].filter(Boolean).map(t => escapeHtml(t));
  const filterHint = filterTags.length
    ? `<div style="font-size:12px;color:#1a73e8;margin-bottom:6px">
        篩選中：${filterTags.map(t=>`<span style="background:#e8f0fe;border-radius:4px;padding:2px 8px;margin-right:4px">${t}</span>`).join('')}
       </div>`
    : '';
  const hintEl = $('forecastFilterHint');
  if (hintEl) hintEl.innerHTML = filterHint;

  // ── 季度業績進度面板（僅「恰好選 1 位」業務時顯示；0 位或 2 位以上傳 '' → 面板隱藏） ──
  renderForecastQuarterPanel(forecastSelectedOwners.length === 1 ? forecastSelectedOwners[0] : '');

  $('forecastSummaryCards').innerHTML = `
    <div class="forecast-summary-card fsc-blue">
      <div class="fsc-label">商機筆數</div>
      <div class="fsc-value">${opps.length} 筆</div>
    </div>
    <div class="forecast-summary-card fsc-orange">
      <div class="fsc-label">合約金額合計（NT$K）</div>
      <div class="fsc-value">${totContract.toLocaleString()}</div>
    </div>
    <div class="forecast-summary-card fsc-green">
      <div class="fsc-label">預估毛利合計（NT$K）</div>
      <div class="fsc-value">${Math.round(totGrossProfit).toLocaleString()}</div>
    </div>
    <div class="forecast-summary-card fsc-red">
      <div class="fsc-label">已成交金額（NT$K）</div>
      <div class="fsc-value">${totWon.toLocaleString()}</div>
    </div>`;

  // ── 表頭（合約金額 / 毛利金額 可點擊排序 + 🔍 篩選）──
  const arrow = (key) => {
    if (forecastSortKey !== key) return '<span class="ft-sort-arrow">⇅</span>';
    return forecastSortDir === 'desc'
      ? '<span class="ft-sort-arrow active">↓</span>'
      : '<span class="ft-sort-arrow active">↑</span>';
  };
  // 套用中的篩選 chip
  const filterChip = (key) => {
    const f = key === 'amount' ? forecastFilterAmount : forecastFilterProfit;
    if (f.min === null && f.max === null) return '';
    const parts = [];
    if (f.min !== null) parts.push('≥' + Number(f.min).toLocaleString());
    if (f.max !== null) parts.push('≤' + Number(f.max).toLocaleString());
    return `<div class="ft-filter-chip" data-filter-key="${key}" title="點 × 清除">${parts.join(' · ')} <span class="ft-filter-chip-x" data-clear-filter="${key}">×</span></div>`;
  };
  // 🔍 篩選圖示（active 時變色）
  const filterIcon = (key) => {
    const f = key === 'amount' ? forecastFilterAmount : forecastFilterProfit;
    const active = (f.min !== null || f.max !== null);
    return `<span class="ft-filter-icon${active ? ' active' : ''}" data-filter-key="${key}" title="篩選金額範圍">🔍</span>`;
  };
  $('forecastThead').innerHTML = `
    <tr>
      <th class="ft-company-col">客戶名稱</th>
      <th class="ft-case-col">銷售案名</th>
      <th class="ft-bu-col">BU</th>
      <th>預定簽約日</th>
      <th>業務人員</th>
      <th class="ft-head-pink">把握度%</th>
      <th class="ft-head-pink">預估<br>毛利率</th>
      <th class="ft-head-yellow ft-sortable" data-sort-key="amount" title="點擊文字切換排序：降冪 → 升冪 → 取消；點 🔍 篩選金額">
        <span class="ft-head-text">合約金額<br>（NT$K）</span>${filterIcon('amount')}${arrow('amount')}
        ${filterChip('amount')}
      </th>
      <th class="ft-head-yellow ft-sortable" data-sort-key="profit" title="點擊文字切換排序：降冪 → 升冪 → 取消；點 🔍 篩選金額">
        <span class="ft-head-text">毛利金額<br>（NT$K）</span>${filterIcon('profit')}${arrow('profit')}
        ${filterChip('profit')}
      </th>
    </tr>`;
  // 排序：點擊 .ft-head-text 或 .ft-sort-arrow 才觸發排序（避免點 🔍 或 chip 也觸發）
  $('forecastThead').querySelectorAll('th.ft-sortable').forEach(th => {
    th.addEventListener('click', (e) => {
      // 點到篩選相關元素 → 不觸發排序
      if (e.target.closest('.ft-filter-icon') || e.target.closest('.ft-filter-chip')) return;
      const key = th.dataset.sortKey;
      if (forecastSortKey !== key) {
        forecastSortKey = key; forecastSortDir = 'desc';
      } else if (forecastSortDir === 'desc') {
        forecastSortDir = 'asc';
      } else {
        forecastSortKey = null; forecastSortDir = 'desc';
      }
      renderForecastTable();
    });
  });
  // 篩選 icon click → 開浮窗
  $('forecastThead').querySelectorAll('.ft-filter-icon').forEach(icon => {
    icon.addEventListener('click', (e) => {
      e.stopPropagation();
      openForecastFilterPopup(icon.dataset.filterKey, icon);
    });
  });
  // chip × click → 清除該欄篩選
  $('forecastThead').querySelectorAll('.ft-filter-chip-x').forEach(x => {
    x.addEventListener('click', (e) => {
      e.stopPropagation();
      const key = x.dataset.clearFilter;
      if (key === 'amount') forecastFilterAmount = { min: null, max: null };
      else if (key === 'profit') forecastFilterProfit = { min: null, max: null };
      renderForecastTable();
    });
  });

  // ── 資料列 ──
  const tbody = $('forecastTbody');
  tbody.innerHTML = '';

  if (opps.length === 0) {
    tbody.innerHTML = `<tr><td colspan="9" style="text-align:center;padding:40px;color:#bbb">
      ${year} 年尚無商機資料，請在商機編輯中填入「預定簽約日期」</td></tr>`;
    return;
  }

  // 排序：依目前排序狀態（profitOf 在前面已宣告）
  let sorted;
  if (forecastSortKey === 'amount') {
    sorted = [...opps].sort((a, b) => {
      const av = parseFloat(a.amount) || 0;
      const bv = parseFloat(b.amount) || 0;
      return forecastSortDir === 'desc' ? bv - av : av - bv;
    });
  } else if (forecastSortKey === 'profit') {
    sorted = [...opps].sort((a, b) => {
      const ap = profitOf(a), bp = profitOf(b);
      return forecastSortDir === 'desc' ? bp - ap : ap - bp;
    });
  } else {
    sorted = [...opps].sort((a, b) => (a.expectedDate || '').localeCompare(b.expectedDate || ''));
  }

  sorted.forEach(o => {
    const amt    = parseFloat(o.amount) || 0;                  // amount 已是 K
    const gm     = parseFloat(o.grossMarginRate) || 0;
    const profit = Math.round(amt * gm / 100);
    const confLabel   = STAGE_CONF_LABEL[o.stage] || null;
    const confDisplay = confLabel ? `<span class="ft-conf-label">${confLabel}</span>` : '—';
    const salesName = o.product || o.description || '—';
    const stageClass = o.stage === 'Won' ? 'ft-won' : (o.stage === 'A' ? 'ft-stage-a' : '');
    // 業務人員：優先用 owner 查對應表，找不到才用登入者名稱
    const salesPerson = (o.owner && forecastUserMap[o.owner])
      ? forecastUserMap[o.owner]
      : forecastSalesPerson || '—';

    const tr = document.createElement('tr');
    tr.className = stageClass;
    tr.style.cursor = 'pointer';
    tr.innerHTML = `
      <td class="ft-company-col">${kaCompanyMark(o.company)}${escapeHtml(o.company) || '—'}</td>
      <td class="ft-case-col" title="${escapeHtml(salesName)}">${escapeHtml(salesName)}</td>
      <td class="ft-bu-col">${escapeHtml(o.category) || '—'}</td>
      <td>${escapeHtml(o.expectedDate) || '—'}</td>
      <td>${escapeHtml(salesPerson)}</td>
      <td class="ft-cell-pink ft-center">${confDisplay}</td>
      <td class="ft-cell-pink ft-center">${gm ? escapeHtml(String(gm)) + '%' : '—'}</td>
      <td class="ft-cell-yellow ft-right">${amt ? amt.toLocaleString() : '—'}</td>
      <td class="ft-cell-yellow ft-right">${profit ? profit.toLocaleString() : '—'}</td>`;
    tr.addEventListener('click', () => openOppEdit(o.id));

    // ── 浮動拜訪記錄 tooltip ──
    tr.addEventListener('mouseenter', (e) => showOppVisitTooltip(e, o));
    tr.addEventListener('mousemove',  (e) => moveOppVisitTooltip(e));
    tr.addEventListener('mouseleave', ()  => hideOppVisitTooltip());

    tbody.appendChild(tr);
  });

  // 合計列
  const tr = document.createElement('tr');
  tr.className = 'ft-total-row';
  const avgConf = opps.length
    ? Math.round(opps.reduce((s, o) => s + (STAGE_CONFIDENCE[o.stage] ?? 0), 0) / opps.length)
    : 0;
  tr.innerHTML = `
    <td class="ft-company-col" colspan="5">合　計（${opps.length} 筆）</td>
    <td class="ft-cell-pink ft-center">—</td>
    <td class="ft-cell-pink ft-center">—</td>
    <td class="ft-cell-yellow ft-right">${Math.round(totContract).toLocaleString()}</td>
    <td class="ft-cell-yellow ft-right">${Math.round(totGrossProfit).toLocaleString()}</td>`;
  tbody.appendChild(tr);
}

// ── 銷售預測報表：個人季度業績進度面板 ─────────────────────
// 重用業績目標頁的 q-card 樣式 + getQuarterAchieved / getQuarterPipelineForOwner 邏輯
function renderForecastQuarterPanel(username) {
  const panel = $('forecastQuarterPanel');
  if (!panel) return;

  // 觸發條件：必須選定單一業務
  if (!username) { panel.style.display = 'none'; return; }
  // 一級主管選自己時隱藏（manager1 沒個人目標）
  if (username === window._myUsername && window._myRole === 'manager1') {
    panel.style.display = 'none'; return;
  }

  const year = forecastYear;
  const displayName = forecastUserMap[username] || username;

  // ── 計算季度目標 ──
  // 優先：月度業績計畫表設定的各月預算加總
  // Fallback：個人 / 全域季度配比
  let qTargets = [0, 0, 0, 0];
  const budget = allMonthlyBudgets.find(b => b.year === year && b.owner === username);
  if (budget && Array.isArray(budget.months)) {
    for (let qi = 0; qi < 4; qi++) {
      for (let m = 0; m < 3; m++) {
        qTargets[qi] += parseFloat(budget.months[qi * 3 + m]) || 0;
      }
    }
  }
  // 若月度預算全為 0 → 嘗試季度配比
  if (qTargets.every(v => !v)) {
    const ratios = getUserRatios(username, year);
    if (ratios) qTargets = ratios.map(r => Math.round(r || 0));
  }

  const totalTarget = qTargets.reduce((s, v) => s + v, 0);

  panel.style.display = '';
  $('forecastQTitle').textContent = `📊 ${displayName} 的 ${year} 年季度業績進度`;

  // 完全沒目標 → 顯示提示
  if (totalTarget === 0) {
    $('forecastQSub').textContent = '';
    $('forecastQGrid').innerHTML =
      `<div class="forecast-q-empty">${escapeHtml(displayName)} 在 ${year} 年尚未設定月度預算或季度配比</div>`;
    return;
  }

  const qRatios = qTargets.map(v => totalTarget > 0 ? Math.round(v / totalTarget * 100) : 0);
  $('forecastQSub').textContent =
    `年度配比：${qRatios.join('% / ')}%　目標合計 ${totalTarget.toLocaleString()} K`;

  // ── 渲染 4 張季度卡 ──
  const now = new Date();
  const isCurYear = year === now.getFullYear();
  const curQ = isCurYear ? Math.ceil((now.getMonth() + 1) / 3) : 0;
  const labels = ['Q1', 'Q2', 'Q3', 'Q4'];
  const months = ['1 月 — 3 月', '4 月 — 6 月', '7 月 — 9 月', '10 月 — 12 月'];

  const oprMin = allOprRange.min || 1.1;
  const oprMax = allOprRange.max || 1.2;

  let html = '';
  for (let i = 0; i < 4; i++) {
    const q = i + 1;
    const ratio   = qRatios[i] || 0;
    const qTarget = qTargets[i] || 0;
    const qAch    = getQuarterAchieved(year, q, false, username);
    const gap     = qAch - qTarget;
    const isFuture  = isCurYear && q > curQ;
    const isCurrent = q === curQ;
    const pct      = qTarget > 0 ? Math.min(100, Math.round(qAch / qTarget * 100)) : 0;
    const achRate  = qTarget > 0 ? Math.round(qAch / qTarget * 100) : null;

    // 商機預算比
    const pipeline = getQuarterPipelineForOwner(year, q, username);
    const opr = qTarget > 0 ? pipeline / qTarget : 0;
    let oprColorClass, oprStatusClass, oprStatusText;
    if (opr < 1.0)            { oprColorClass = 'opr-red';    oprStatusClass = 's-crit'; oprStatusText = '🔴 嚴重不足'; }
    else if (opr < oprMin)    { oprColorClass = 'opr-orange'; oprStatusClass = 's-low';  oprStatusText = '🟡 略低'; }
    else if (opr <= oprMax)   { oprColorClass = 'opr-green';  oprStatusClass = 's-ok';   oprStatusText = '🟢 達標 ✓'; }
    else                      { oprColorClass = 'opr-blue';   oprStatusClass = 's-hi';   oprStatusText = '🔵 充足'; }

    const barMax  = Math.max(oprMax * 1.8, 2.0);
    const zonePct = (v) => Math.min(100, Math.round(v / barMax * 100));
    const zoneLeft = zonePct(oprMin);
    const zoneW    = zonePct(oprMax) - zoneLeft;
    const fillLeft = Math.min(100, Math.round(opr / barMax * 100));
    let fillColor;
    if (opr < 1.0)          fillColor = '#ef4444';
    else if (opr < oprMin)  fillColor = '#f59e0b';
    else if (opr <= oprMax) fillColor = '#10b981';
    else                    fillColor = '#3b82f6';

    const gapClass = isFuture ? 'q-muted' : (gap >= 0 ? 'q-gap-pos' : 'q-gap-neg');
    const achSuffix = (achRate === null) ? '' : ` (${achRate}%)`;
    const gapText = isFuture ? '—' : (gap >= 0
      ? `▲ ${Math.abs(gap).toLocaleString()} K${achSuffix}`
      : `▼ ${Math.abs(gap).toLocaleString()} K${achSuffix}`);

    html += `
      <div class="q-card${isCurrent ? ' q-current' : ''}">
        ${isCurrent ? '<div class="cur-strip">▶ 當前季度</div>' : ''}
        <div class="q-header">
          <div>
            <div class="q-label">${labels[i]}</div>
            <div class="q-months">${months[i]}</div>
          </div>
          <div class="q-ratio-badge" title="該季佔全年目標的比重（由月度預算加總推得，非可設定的配比）">佔 ${ratio}%</div>
        </div>
        <div class="q-nums">
          <div class="q-row">
            <span class="q-row-label">季度目標</span>
            <span class="q-row-val">${qTarget.toLocaleString()} K</span>
          </div>
          <div class="q-row">
            <span class="q-row-label">已達成</span>
            <span class="q-row-val ${isFuture ? 'q-muted' : ''}">${isFuture ? '—' : qAch.toLocaleString() + ' K'}</span>
          </div>
          <div class="q-row">
            <span class="q-row-label">落差</span>
            <span class="q-row-val ${gapClass}">${gapText}</span>
          </div>
        </div>
        <div class="q-prog-wrap">
          <div class="q-prog-fill ${pct >= 100 ? 'q-prog-over' : ''}" style="width:${pct}%"></div>
        </div>
        <div class="opr-divider"></div>
        <div class="opr-title-row">
          <span class="opr-label">📊 商機預算比</span>
          <span class="opr-val ${oprColorClass}">${Math.round(opr * 100)}%</span>
        </div>
        <span class="opr-status ${oprStatusClass}">${oprStatusText}（目標 ${Math.round(oprMin * 100)}%~${Math.round(oprMax * 100)}%）</span>
        <div class="zone-bar-wrap">
          <div class="zone-bar-zone" style="left:${zoneLeft}%;width:${zoneW}%"></div>
          <div class="zone-bar-fill" style="left:${fillLeft}%;background:${fillColor}"></div>
        </div>
        <div class="zone-bar-labels">
          <span>0%</span><span>${Math.round(oprMin * 100)}%</span><span>${Math.round(oprMax * 100)}%</span><span>${Math.round(barMax * 100)}%</span>
        </div>
        <div class="opr-pipeline" title="含 A/B/C/D/Won，依預計簽約日歸屬該季度，排除已刪除案件">該季度商機 ${pipeline.toLocaleString()} K</div>
      </div>`;
  }
  $('forecastQGrid').innerHTML = html;
}

// ── 商機拜訪記錄浮動 Tooltip ─────────────────────────────
const _ovTip = () => $('oppVisitTooltip');

function showOppVisitTooltip(e, opp) {
  // 找最新一筆：先比對 contactId，沒有再比對公司名稱
  const latest = [...allVisits]
    .filter(v => (opp.contactId && v.contactId === opp.contactId) ||
                 (opp.company   && (allContacts.find(c => c.id === v.contactId)?.company === opp.company)))
    .sort((a, b) => (b.visitDate || '').localeCompare(a.visitDate || ''))[0];

  const tip = _ovTip();
  if (!latest) {
    tip.innerHTML = `
      <div class="ovt-header">📋 最新業務日報</div>
      <div class="ovt-empty">尚無拜訪記錄</div>`;
  } else {
    const typeIcon = { '親訪':'🤝','電話':'📞','視訊':'💻','Email':'📧','展覽':'🎪' }[latest.visitType] || '📋';
    const contentSnip = latest.content
      ? latest.content.length > 80 ? latest.content.slice(0, 80) + '…' : latest.content
      : '—';
    const nextAct = latest.nextAction || '—';
    tip.innerHTML = `
      <div class="ovt-header">📋 最新業務日報</div>
      <div class="ovt-meta">
        <span class="ovt-date">${escapeHtml(latest.visitDate || '')}</span>
        <span class="ovt-type">${typeIcon} ${escapeHtml(latest.visitType || '親訪')}</span>
      </div>
      <div class="ovt-topic">${escapeHtml(latest.topic || '—')}</div>
      ${contentSnip !== '—' ? `<div class="ovt-content">${escapeHtml(contentSnip)}</div>` : ''}
      <div class="ovt-next-label">⚡ 下一步行動</div>
      <div class="ovt-next">${escapeHtml(nextAct)}</div>`;
  }
  tip.style.display = 'block';
  moveOppVisitTooltip(e);
}

function moveOppVisitTooltip(e) {
  const tip = _ovTip();
  const vw = window.innerWidth, vh = window.innerHeight;
  const tw = tip.offsetWidth || 280, th = tip.offsetHeight || 160;
  let x = e.clientX + 18, y = e.clientY + 12;
  if (x + tw > vw - 12) x = e.clientX - tw - 12;
  if (y + th > vh - 12) y = e.clientY - th - 12;
  tip.style.left = x + 'px';
  tip.style.top  = y + 'px';
}

function hideOppVisitTooltip() {
  _ovTip().style.display = 'none';
}

// 匯出 Excel
// 帶上畫面目前的篩選（業務／階段／BU）；後端只會再縮小可視範圍。沒有任何篩選時網址與舊版相同
function buildForecastExportUrl() {
  const p = new URLSearchParams();
  p.set('year', String(forecastYear));
  const buEl = $('forecastBuFilter');
  // 多位業務用「重複參數」owner=a&owner=b（不用逗號：帳號可能含逗號）；空 = 不帶
  forecastSelectedOwners.forEach(u => p.append('owner', u));
  if (forecastSelectedStages.length) p.set('stages', forecastSelectedStages.join(','));
  if (buEl && buEl.value) p.set('bu', buEl.value);
  return `${API}/forecast/export?${p.toString()}`;
}
$('forecastExportBtn').addEventListener('click', () => {
  window.location.href = buildForecastExportUrl();
});

// ── ERP MA 合約管理 ───────────────────────────────────────
let allContracts = [];
let contractDeleteId = null;

function contractStatus(c) {
  const today = new Date(); today.setHours(0,0,0,0);
  const endDate   = (c && typeof c === 'object') ? c.endDate   : c;
  const renewDate = (c && typeof c === 'object') ? c.renewDate : null;
  const startDate = (c && typeof c === 'object') ? c.startDate : null;

  if (!endDate) return { key: 'active', label: '有效', days: null, pct: 100, color: 'green', isRenewed: false };

  const end     = new Date(endDate);
  // MA_TRACKING 開啟時，剩餘天數與「MA／License 到期管理」共用台北日曆日算法（ITTSMaTasks.daysLeft）；關閉時維持原算法
  const _maDl = (d) => { const M = window.ITTSMaTasks; return M && M.enabled && M.enabled() && M.daysLeft ? M.daysLeft(d) : null; };
  const _tpEnd = _maDl(endDate);
  const endDiff = _tpEnd !== null ? _tpEnd : Math.ceil((end - today) / 86400000);

  let effectiveEnd, effectiveStart, isRenewed = false;

  if (endDiff < 0 && renewDate) {
    // 已到期但有續約 → 改用續約日期
    effectiveEnd   = new Date(renewDate);
    const afterEnd = new Date(endDate);
    afterEnd.setDate(afterEnd.getDate() + 1);
    effectiveStart = afterEnd;
    isRenewed = true;
  } else if (endDiff < 0) {
    // 真正逾期，無續約
    return { key: 'expired', label: '逾期', days: Math.abs(endDiff), pct: 0, color: 'red', isRenewed: false };
  } else {
    effectiveEnd   = end;
    effectiveStart = startDate ? new Date(startDate) : null;
  }

  const _tpDiff = _maDl(isRenewed ? renewDate : endDate);
  const diff = _tpDiff !== null ? _tpDiff : Math.ceil((effectiveEnd - today) / 86400000);

  // 進度條：剩餘時間百分比
  let pct = 100;
  if (effectiveStart) {
    const total   = Math.ceil((effectiveEnd - effectiveStart) / 86400000);
    const elapsed = Math.ceil((today - effectiveStart) / 86400000);
    pct = total > 0 ? Math.max(0, Math.min(100, Math.round(((total - elapsed) / total) * 100))) : 0;
  }

  const color = diff <= 25 ? 'red' : diff <= 90 ? 'yellow' : 'green';

  if (diff <= 25)  return { key: 'urgent',   label: isRenewed ? '續約即將到期' : '即將到期', days: diff, pct, color, isRenewed };
  if (diff <= 90)  return { key: 'expiring', label: isRenewed ? '續約有效'     : '即將到期', days: diff, pct, color, isRenewed };
  return                  { key: 'active',   label: isRenewed ? '續約有效'     : '有效',     days: diff, pct, color, isRenewed };
}

// ── 流失商機分析 ──────────────────────────────────────────
let allLostOpps = [];
let lostOppListenersSet = false;

async function loadLostOppView() {
  try {
    const res = await fetch('/api/lost-opportunities');
    allLostOpps = await res.json();
    if (allKeyAccounts.length === 0) { try { await loadKeyAccounts(); } catch {} }
    renderLostOppTable();

    if (!lostOppListenersSet) {
      lostOppListenersSet = true;
      $('lostOppSearch').addEventListener('input', renderLostOppTable);
      $('lostOppReasonFilter').addEventListener('change', renderLostOppTable);
      $('lostOppMonth').addEventListener('change', renderLostOppTable);
      $('lostOppClear').addEventListener('click', () => {
        $('lostOppSearch').value = '';
        $('lostOppReasonFilter').value = '';
        $('lostOppMonth').value = '';
        renderLostOppTable();
      });
    }
  } catch (e) { console.error('loadLostOppView', e); }
}

function renderLostOppTable() {
  const keyword = ($('lostOppSearch').value || '').toLowerCase();
  const reasonF = $('lostOppReasonFilter').value;
  const monthF  = $('lostOppMonth').value;  // "YYYY-MM"

  let rows = allLostOpps.filter(o => {
    if (keyword && !((o.company||'').toLowerCase().includes(keyword) ||
                     (o.product||'').toLowerCase().includes(keyword))) return false;
    if (reasonF && !(o.deleteReason||'').startsWith(reasonF)) return false;
    if (monthF) {
      const d = (o.deletedAt||'').slice(0,7); // "YYYY-MM"
      if (d !== monthF) return false;
    }
    return true;
  });

  // 統計卡
  const totalAmt = rows.reduce((s,o) => s + (parseFloat(o.amount)||0), 0);
  const byReason = {};
  rows.forEach(o => {
    const r = (o.deleteReason||'未填').split('：')[0];
    byReason[r] = (byReason[r]||0) + 1;
  });
  const topReason = Object.entries(byReason).sort((a,b)=>b[1]-a[1])[0];

  $('lostOppStats').innerHTML = `
    <div class="view-stat-card" style="border-radius:8px;padding:14px 20px;min-width:140px">
      <div class="stat-label" style="font-size:11px;margin-bottom:4px">流失案件數</div>
      <div class="stat-val-red" style="font-size:22px;font-weight:700">${rows.length}</div>
    </div>
    <div class="view-stat-card" style="border-radius:8px;padding:14px 20px;min-width:140px">
      <div class="stat-label" style="font-size:11px;margin-bottom:4px">流失金額(K)</div>
      <div class="stat-val-orange" style="font-size:22px;font-weight:700">${totalAmt.toLocaleString()}</div>
    </div>
    ${topReason ? `<div class="view-stat-card" style="border-radius:8px;padding:14px 20px;min-width:140px">
      <div class="stat-label" style="font-size:11px;margin-bottom:4px">最常見原因</div>
      <div class="stat-val-text" style="font-size:16px;font-weight:600">${escapeHtml(topReason[0])}</div>
      <div class="stat-sub" style="font-size:12px">${topReason[1]} 件</div>
    </div>` : ''}
  `;

  $('lostOppCount').textContent = `共 ${rows.length} 筆`;

  const STAGE_COLORS = {
    '潛在機會':'#607d8b','初步接觸':'#2196f3','需求確認':'#9c27b0',
    '方案展示':'#ff9800','提案報價':'#ff5722','議價中':'#f44336','結案失敗':'#795548'
  };

  const tbody = $('lostOppTbody');
  if (!rows.length) {
    tbody.innerHTML = `<tr><td colspan="7" class="empty-msg" style="text-align:center;padding:40px">沒有符合條件的流失商機</td></tr>`;
    return;
  }

  tbody.innerHTML = rows.map(o => {
    const date = o.deletedAt ? new Date(o.deletedAt).toLocaleDateString('zh-TW') : '';
    const stageColor = STAGE_COLORS[o.stage] || '#aaa';
    const amt = parseFloat(o.amount) || 0;
    return `<tr style="border-bottom:1px solid #f0f0f0">
      <td style="padding:10px 14px;white-space:nowrap;color:#888;font-size:12px">${date}</td>
      <td style="padding:10px 14px;font-weight:500">${kaCompanyMark(o.company)}${escapeHtml(o.company||'')}</td>
      <td style="padding:10px 14px">${escapeHtml(o.product||'')}</td>
      <td style="padding:10px 14px">
        <span style="background:${stageColor}20;color:${stageColor};padding:2px 8px;border-radius:12px;font-size:12px;font-weight:500">${escapeHtml(o.stage||'')}</span>
      </td>
      <td style="padding:10px 14px;text-align:right;font-weight:500">${amt ? amt.toLocaleString() : '—'}</td>
      <td style="padding:10px 14px;color:#555">${escapeHtml(o.deleteReason||'—')}</td>
      <td style="padding:10px 14px;color:#888;font-size:12px">${escapeHtml(o.deletedByName||o.deletedBy||'')}</td>
    </tr>`;
  }).join('');
}

// ── 商機動態報表 ──────────────────────────────────────────
let prChart = null;          // Chart.js instance
let prCurrentPeriod = 'month';
let prCurrentOwner  = '';   // '' = 全部業務
let prListenersSet  = false;
let prOwnerBuilt    = false; // 業務下拉只建立一次

const STAGE_COLOR = {
  'A': '#d32f2f',   // Commit   紅
  'B': '#f57c00',   // Upside   橘
  'C': '#1a73e8',   // Pipeline 藍
  'D': '#9e9e9e',   // 靜止中   灰
  'Won':  '#1e8e3e',
  'Won': '#1e8e3e', // Won      深綠
};
const STAGE_LBL = {
  'A':'A｜Commit','B':'B｜Upside','C':'C｜Pipeline','D':'D｜靜止中','Won':'🏆 Won'
};

function getPrDateRange(period) {
  const now = new Date();
  let from, to;
  // 週的判定：以「週一 00:00」為起點
  const _mondayOf = (d) => {
    const x = new Date(d);
    const day = x.getDay() || 7;            // Sunday(0) → 7
    x.setDate(x.getDate() - (day - 1));     // 回退到本週一
    x.setHours(0, 0, 0, 0);
    return x;
  };
  if (period === 'week') {
    from = _mondayOf(now);
    to   = new Date(from); to.setDate(from.getDate() + 6); to.setHours(23, 59, 59, 999);
  } else if (period === 'lastweek') {
    const thisMon = _mondayOf(now);
    from = new Date(thisMon); from.setDate(thisMon.getDate() - 7);
    to   = new Date(thisMon); to.setDate(thisMon.getDate() - 1); to.setHours(23, 59, 59, 999);
  } else if (period === 'month') {
    from = new Date(now.getFullYear(), now.getMonth(), 1);
    to   = new Date(now.getFullYear(), now.getMonth() + 1, 0, 23, 59, 59);
  } else if (period === 'lastmonth') {
    from = new Date(now.getFullYear(), now.getMonth() - 1, 1);
    to   = new Date(now.getFullYear(), now.getMonth(), 0, 23, 59, 59);
  } else if (period === 'quarter') {
    const q = Math.floor(now.getMonth() / 3);
    from = new Date(now.getFullYear(), q * 3, 1);
    to   = new Date(now.getFullYear(), q * 3 + 3, 0, 23, 59, 59);
  } else if (period === 'custom') {
    const f = $('prFromDate').value, t = $('prToDate').value;
    // 日期輸入框是 YYYY-MM-DD：new Date('YYYY-MM-DD') 會被當成 UTC 00:00（台北 08:00），漏掉當天 0–8 點的異動 → 一律補本地 T00:00:00（to 已是本地 T23:59:59）
    from = f ? new Date(f + 'T00:00:00') : new Date(now.getFullYear(), now.getMonth(), 1);
    to   = t ? new Date(t + 'T23:59:59') : new Date(now.getFullYear(), now.getMonth() + 1, 0, 23, 59, 59);
  }
  return { from, to };
}

function fmtPeriodLabel(from, to) {
  const f = d => `${d.getFullYear()}/${String(d.getMonth()+1).padStart(2,'0')}/${String(d.getDate()).padStart(2,'0')}`;
  return `${f(from)} ～ ${f(to)}`;
}

// ── Pipeline 月度變動 ─────────────────────────────────────
async function loadPipelineDateChange() {
  const sel = $('pdcYearSel');
  const curYear = new Date().getFullYear();

  // 初始化年度選單（只建一次）
  if (sel && !sel.dataset.init) {
    sel.dataset.init = '1';
    for (let y = curYear; y >= curYear - 3; y--) {
      const opt = document.createElement('option');
      opt.value = y; opt.textContent = `${y} 年`;
      if (y === curYear) opt.selected = true;
      sel.appendChild(opt);
    }
    sel.addEventListener('change', loadPipelineDateChange);
    $('pdcRefreshBtn').addEventListener('click', loadPipelineDateChange);
  }

  const year = sel ? parseInt(sel.value) : curYear;

  try {
    const res = await fetch(`/api/pipeline-date-changes?year=${year}`);
    if (!res.ok) {
      $('pdcHead').innerHTML = '';
      $('pdcBody').innerHTML = '<tr><td style="padding:20px;text-align:center;color:#e53935">無權限或讀取失敗</td></tr>';
      return;
    }
    const { months } = await res.json();

    const CN_NUM = ['一','二','三','四','五','六','七','八','九','十','十一','十二'];
    const fmt = v => v.toLocaleString('zh-TW');
    const numCellBase = 'padding:10px 12px;text-align:right;border-left:1px solid #f2e8d6;white-space:nowrap';
    const headCellBase = 'padding:10px 12px;text-align:center;color:#7a5a30;font-weight:600;background:#fce8b6;border-left:1px solid #f2d9a0';

    // 表頭：預計簽約月份 + 一月～十二月
    $('pdcHead').innerHTML = `
      <tr>
        <th style="padding:10px 14px;text-align:left;color:#7a5a30;font-weight:700;background:#fce8b6;width:140px;border-bottom:2px solid #e0c890">預計簽約月份</th>
        ${CN_NUM.map(n => `<th style="${headCellBase};border-bottom:2px solid #e0c890">${n}月</th>`).join('')}
      </tr>
    `;

    const rowLabelStyle = 'padding:10px 14px;font-weight:600;color:#333;background:#fafafa;border-right:1px solid #eee';

    $('pdcBody').innerHTML = `
      <tr style="border-bottom:1px solid #f0f0f0">
        <td style="${rowLabelStyle}">商機退後</td>
        ${months.map(m => `<td style="${numCellBase};color:#e53935;font-weight:${m.outflow ? 500 : 400}">${m.outflow ? fmt(-m.outflow) : ''}</td>`).join('')}
      </tr>
      <tr style="border-bottom:1px solid #f0f0f0">
        <td style="${rowLabelStyle}">商機補進</td>
        ${months.map(m => `<td style="${numCellBase};color:#1976d2;font-weight:${m.inflow ? 500 : 400}">${m.inflow ? fmt(m.inflow) : ''}</td>`).join('')}
      </tr>
      <tr style="background:#f8f9fa">
        <td style="${rowLabelStyle};background:#f0f2f5">差異</td>
        ${months.map(m => {
          const c = m.diff > 0 ? '#1976d2' : m.diff < 0 ? '#e53935' : '#bbb';
          return `<td style="${numCellBase};color:${c};font-weight:700">${m.diff !== 0 ? fmt(m.diff) : ''}</td>`;
        }).join('')}
      </tr>
    `;
  } catch (e) {
    $('pdcHead').innerHTML = '';
    $('pdcBody').innerHTML = '<tr><td colspan="13" style="padding:20px;text-align:center;color:#999">載入失敗</td></tr>';
  }
}

async function loadPipelineReport() {
  const { from, to } = getPrDateRange(prCurrentPeriod);
  $('prPeriodLabel').textContent = fmtPeriodLabel(from, to);

  try {
    let qs = `from=${from.toISOString()}&to=${to.toISOString()}`;
    if (prCurrentOwner) qs += `&owner=${encodeURIComponent(prCurrentOwner)}`;
    const res = await fetch(`/api/pipeline-report?${qs}`);
    if (!res.ok) throw new Error('載入失敗');
    const data = await res.json();
    if (allKeyAccounts.length === 0) { try { await loadKeyAccounts(); } catch {} }

    // 第一次載入時建立業務人員篩選下拉
    if (!prOwnerBuilt && data.ownerOptions && data.ownerOptions.length > 1) {
      prOwnerBuilt = true;
      const wrap   = $('prOwnerWrap');
      const select = $('prOwnerSelect');
      // 清除舊 options 再填入
      select.innerHTML = '<option value="">全部業務</option>';
      data.ownerOptions.forEach(o => {
        const opt = document.createElement('option');
        opt.value = o.username;
        opt.textContent = o.displayName;
        select.appendChild(opt);
      });
      select.value = prCurrentOwner;
      wrap.style.display = 'flex';
      select.addEventListener('change', () => {
        prCurrentOwner = select.value;
        loadPipelineReport();
      });
    }

    renderPrSummary(data.summary);
    renderPrFunnel(data.funnel);
    renderPrMoves(data);
  } catch (e) {
    showToast('無法載入動態報表：' + e.message);
  }

  if (!prListenersSet) {
    prListenersSet = true;

    // 期間按鈕切換
    document.querySelectorAll('.pr-period-btn').forEach(btn => {
      btn.addEventListener('click', () => {
        document.querySelectorAll('.pr-period-btn').forEach(b => b.classList.remove('active'));
        btn.classList.add('active');
        prCurrentPeriod = btn.dataset.period;
        $('prCustomRange').style.display = prCurrentPeriod === 'custom' ? 'flex' : 'none';
        if (prCurrentPeriod !== 'custom') loadPipelineReport();
      });
    });

    $('prCustomApply').addEventListener('click', () => {
      prCurrentPeriod = 'custom';
      loadPipelineReport();
    });
  }
}

function renderPrSummary(s) {
  const cards = [
    { icon:'💼', label:'在手商機總額', value:`${(s.totalPipeline||0).toLocaleString()} K`, sub:`共 ${s.totalCount} 件`, color:'#1a73e8', bg:'#e8f0fe' },
    { icon:'✨', label:'本期新增商機', value:`${(s.newAmount||0).toLocaleString()} K`, sub:`${s.newCount} 件`, color:'#34a853', bg:'#e6f4ea' },
    { icon:'⬆️', label:'階段晉升', value:`${(s.promotedAmount||0).toLocaleString()} K`, sub:`${s.promotedCount} 次`, color:'#1e8e3e', bg:'#e6f4ea' },
    { icon:'⬇️', label:'階段退後', value:`${(s.demotedAmount||0).toLocaleString()} K`, sub:`${s.demotedCount} 次`, color:'#f57c00', bg:'#fff3e0' },
    { key:'date', icon:'📅', label:'日期延後', value:`${s.postponedCount||0} 件`, sub:`其中反覆延後 ${s.repeatedCount||0} 件`, color:'#6d28d9', bg:'#f3e8ff' },
    { icon:'💔', label:'本期流失', value:`${(s.lostAmount||0).toLocaleString()} K`, sub:`${s.lostCount} 件`, color:'#c62828', bg:'#fce8e6' },
  ];
  $('prSummaryCards').innerHTML = cards.map(c => `
    <div class="pr-summary-card"${c.key ? ` data-kpi="${c.key}"` : ''} style="border-top:3px solid ${c.color}">
      <div class="pr-summary-icon" style="background:${c.bg};color:${c.color}">${c.icon}</div>
      <div class="pr-summary-body">
        <div class="pr-summary-label">${c.label}</div>
        <div class="pr-summary-value" style="color:${c.color}">${c.value}</div>
        <div class="pr-summary-sub">${c.sub}</div>
      </div>
    </div>`).join('');
}

function renderPrFunnel(funnel) {
  // 橫條漏斗
  const maxAmt = Math.max(...funnel.map(f => f.amount), 1);
  $('prFunnelBars').innerHTML = funnel.slice().reverse().map(f => {
    const pct = Math.max((f.amount / maxAmt) * 100, f.count ? 4 : 0);
    const color = STAGE_COLOR[f.stage] || '#90a4ae';
    return `
      <div class="pr-funnel-row">
        <div class="pr-funnel-lbl">${escapeHtml(STAGE_LBL[f.stage]||f.stage)}</div>
        <div class="pr-funnel-bar-wrap">
          <div class="pr-funnel-bar" style="width:${pct}%;background:${color}"></div>
        </div>
        <div class="pr-funnel-meta">
          <span class="pr-funnel-amt">${f.amount ? f.amount.toLocaleString()+'K' : '—'}</span>
          <span class="pr-funnel-cnt">${f.count}件</span>
        </div>
      </div>`;
  }).join('');

  // Chart.js 圓形圖（只顯示有金額的）
  const active = funnel.filter(f => f.amount > 0);
  if (prChart) { prChart.destroy(); prChart = null; }
  const canvas = $('prFunnelChart');
  if (active.length === 0) {
    canvas.style.display = 'none';
    return;
  }
  canvas.style.display = '';
  prChart = new Chart(canvas, {
    type: 'doughnut',
    data: {
      labels: active.map(f => STAGE_LBL[f.stage]||f.stage),
      datasets: [{
        data: active.map(f => f.amount),
        backgroundColor: active.map(f => STAGE_COLOR[f.stage]||'#90a4ae'),
        borderWidth: 2,
        borderColor: '#fff'
      }]
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      plugins: {
        legend: { position:'bottom', labels:{ font:{size:10}, padding:8, boxWidth:10 } },
        tooltip: {
          callbacks: {
            label: ctx => ` ${ctx.label}：${ctx.parsed.toLocaleString()} K`
          }
        }
      },
      cutout: '52%'
    }
  });
}

function renderPrMoves(data) {
  const fmt = o => {
    const stageTag = o.stage ? `<span class="pr-stage-tag" style="background:${STAGE_COLOR[o.stage]||'#90a4ae'}20;color:${STAGE_COLOR[o.stage]||'#90a4ae'};border:1px solid ${STAGE_COLOR[o.stage]||'#90a4ae'}40">${escapeHtml(STAGE_LBL[o.stage]||o.stage)}</span>` : '';
    const amt = o.amount ? `<span class="pr-deal-amt">${o.amount.toLocaleString()}K</span>` : '';
    return `<div class="pr-deal-row">
      <div class="pr-deal-info">
        <div class="pr-deal-company">${kaCompanyMark(o.company)}${escapeHtml(o.company||'')}</div>
        <div class="pr-deal-product">${escapeHtml(o.product||'')}</div>
      </div>
      <div class="pr-deal-right">${stageTag}${amt}</div>
    </div>`;
  };

  const fmtMove = o => {
    const fi = STAGE_COLOR[o.from]||'#90a4ae', ti = STAGE_COLOR[o.to]||'#90a4ae';
    // 金額顯示：若有 before/after 快照且兩值不同，顯示「前 → 後」；否則顯示單一金額
    const aFrom = o.amountFrom, aTo = o.amountTo;
    let amtHtml;
    if (aFrom != null && aTo != null && aFrom !== aTo) {
      const diff = aTo - aFrom;
      const diffColor = diff > 0 ? '#0a8a4a' : '#c62828';
      const diffSign  = diff > 0 ? '+' : '';
      amtHtml = `<span class="pr-deal-amt" style="color:#888;text-decoration:line-through;font-weight:500">${aFrom.toLocaleString()}</span>
        <span style="color:#888;font-size:11px">→</span>
        <span class="pr-deal-amt">${aTo.toLocaleString()}K</span>
        <span style="color:${diffColor};font-size:11px;font-weight:600">(${diffSign}${diff.toLocaleString()})</span>`;
    } else {
      amtHtml = `<span class="pr-deal-amt">${(o.amount||0).toLocaleString()}K</span>`;
    }
    return `<div class="pr-deal-row">
      <div class="pr-deal-info">
        <div class="pr-deal-company">${kaCompanyMark(o.company)}${escapeHtml(o.company||'')}</div>
        <div class="pr-deal-product">${escapeHtml(o.product||'')}</div>
      </div>
      <div class="pr-deal-right">
        <span class="pr-stage-tag" style="background:${fi}20;color:${fi};border:1px solid ${fi}40">${escapeHtml(STAGE_LBL[o.from]||o.from)}</span>
        <span style="color:#888;font-size:11px">→</span>
        <span class="pr-stage-tag" style="background:${ti}20;color:${ti};border:1px solid ${ti}40">${escapeHtml(STAGE_LBL[o.to]||o.to)}</span>
        ${amtHtml}
      </div>
    </div>`;
  };

  // 晉升
  $('prPromotedCount').textContent = data.promoted.length;
  $('prPromotedList').innerHTML = data.promoted.length
    ? data.promoted.map(fmtMove).join('')
    : '<div class="pr-empty-row">本期無階段晉升記錄</div>';

  // 退後
  $('prDemotedCount').textContent = data.demoted.length;
  $('prDemotedList').innerHTML = data.demoted.length
    ? data.demoted.map(fmtMove).join('')
    : '<div class="pr-empty-row">本期無階段退後記錄</div>';

  // 新增
  $('prNewCount').textContent = data.newDeals.length;
  $('prNewList').innerHTML = data.newDeals.length
    ? data.newDeals.map(fmt).join('')
    : '<div class="pr-empty-row">本期無新增商機</div>';

  // 流失
  $('prLostCount').textContent = data.lostDeals.length;
  $('prLostList').innerHTML = data.lostDeals.length
    ? data.lostDeals.map(o => {
        const amt = o.amount ? `<span class="pr-deal-amt">${o.amount.toLocaleString()}K</span>` : '';
        return `<div class="pr-deal-row">
          <div class="pr-deal-info">
            <div class="pr-deal-company">${kaCompanyMark(o.company)}${escapeHtml(o.company||'')}</div>
            <div class="pr-deal-product">${escapeHtml(o.product||'')} ${o.deleteReason ? `<span style="color:#ea4335;font-size:11px">（${escapeHtml(o.deleteReason)}）</span>` : ''}</div>
          </div>
          <div class="pr-deal-right">${amt}</div>
        </div>`;
      }).join('')
    : '<div class="pr-empty-row">本期無流失商機</div>';

  // 金額調整（純改金額、沒 stage 變動）
  const acList = data.amountChanges || [];
  if ($('prAmountChangeCount')) $('prAmountChangeCount').textContent = acList.length;
  if ($('prAmountChangeList')) {
    $('prAmountChangeList').innerHTML = acList.length
      ? acList.map(c => {
          const stageTag = c.stage
            ? `<span class="pr-stage-tag" style="background:${(STAGE_COLOR[c.stage]||'#90a4ae')}20;color:${STAGE_COLOR[c.stage]||'#90a4ae'};border:1px solid ${(STAGE_COLOR[c.stage]||'#90a4ae')}40">${escapeHtml(STAGE_LBL[c.stage]||c.stage)}</span>`
            : '';
          const diffColor = c.diff > 0 ? '#0a8a4a' : c.diff < 0 ? '#c62828' : '#888';
          const diffSign = c.diff > 0 ? '+' : '';
          const amtHtml = `<span class="pr-deal-amt" style="color:#888;text-decoration:line-through;font-weight:500">${(c.amountFrom||0).toLocaleString()}</span>
            <span style="color:#888;font-size:11px">→</span>
            <span class="pr-deal-amt">${(c.amountTo||0).toLocaleString()}K</span>
            <span style="color:${diffColor};font-size:11px;font-weight:700">(${diffSign}${c.diff.toLocaleString()})</span>`;
          return `<div class="pr-deal-row">
            <div class="pr-deal-info">
              <div class="pr-deal-company">${kaCompanyMark(c.company)}${escapeHtml(c.company||'')}</div>
              <div class="pr-deal-product">${escapeHtml(c.product||'')}</div>
            </div>
            <div class="pr-deal-right">${stageTag}${amtHtml}</div>
          </div>`;
        }).join('')
      : '<div class="pr-empty-row">本期無金額調整（無 stage 變動的）</div>';
  }

  // 預計簽約日調整（顏色一律走 .pr-dc-* class，隨主題變數變化；不可再寫死 inline color）
  const dcList = data.dateChanges || [];
  if ($('prDateChangeCount')) $('prDateChangeCount').textContent = dcList.length;
  if ($('prDateChangeList')) {
    $('prDateChangeList').innerHTML = dcList.length
      ? dcList.map(c => {
          const amt = c.amount ? `<span class="pr-deal-amt">${c.amount.toLocaleString()}K</span>` : '';
          const stageTag = c.stage
            ? `<span class="pr-stage-tag" style="background:${(STAGE_COLOR[c.stage]||'#90a4ae')}20;color:${STAGE_COLOR[c.stage]||'#90a4ae'};border:1px solid ${(STAGE_COLOR[c.stage]||'#90a4ae')}40">${escapeHtml(STAGE_LBL[c.stage]||c.stage)}</span>`
            : '';
          let dateHtml;
          if (!c.oldDate && c.newDate) {
            // 首次設定
            dateHtml = `<span class="pr-dc-muted">📅 首次設定</span>
              <span class="pr-dc-new">${escapeHtml(c.newDate)}</span>`;
          } else if (c.oldDate && !c.newDate) {
            // 取消設定（罕見）
            dateHtml = `<span class="pr-dc-old">${escapeHtml(c.oldDate)}</span>
              <span class="pr-dc-arrow">→</span>
              <span class="pr-dc-muted">未設定</span>`;
          } else {
            // 一般變更
            const diff = c.daysDiff;
            const diffCls = diff > 0 ? 'pr-dc-late' : diff < 0 ? 'pr-dc-early' : 'pr-dc-muted';
            const diffSign = diff > 0 ? '延後' : diff < 0 ? '提前' : '同日';
            const diffAbs = Math.abs(diff);
            dateHtml = `<span class="pr-dc-old">${escapeHtml(c.oldDate)}</span>
              <span class="pr-dc-arrow">→</span>
              <span class="pr-dc-new">${escapeHtml(c.newDate)}</span>
              <span class="${diffCls}">${diff !== 0 ? `▶ ${diffSign} ${diffAbs} 天` : '＝ 同日'}</span>`;
          }
          // 累計延後（全歷史）：第 N 次延後｜累計 +N 天｜停在 B N 天；反覆延後者加徽章
          let metaHtml = '';
          if (c.repeated || c.postponeCount > 0) {
            const parts = [];
            if (c.postponeCount > 0) parts.push(`第 ${c.postponeCount} 次延後`, `累計 +${c.postponeDays||0} 天`);
            if (c.stageDays != null) parts.push(`停在 ${escapeHtml(c.stage||'')} ${c.stageDays} 天`);
            metaHtml = `<div class="pr-dc-meta">${c.repeated ? '<span class="pr-dc-badge" title="B／C 階段、多次或長期延後且停留過久，建議主管關注">⚠ 反覆延後</span>' : ''}<span>${parts.join('｜')}</span></div>`;
          }
          return `<div class="pr-deal-row pr-dc-row${c.repeated ? ' is-repeated' : ''}">
            <div class="pr-deal-info">
              <div class="pr-deal-company">${kaCompanyMark(c.company)}${escapeHtml(c.company||'')}</div>
              <div class="pr-deal-product">${escapeHtml(c.product||'')}</div>
              <div class="pr-dc-dates">${dateHtml}</div>
              ${metaHtml}
            </div>
            <div class="pr-deal-right">${stageTag}${amt}</div>
          </div>`;
        }).join('')
      : '<div class="pr-empty-row">本期無預計簽約日調整</div>';
  }
  // 超過 5 筆才出現「展開全部」，避免內層捲動區看不到後面的列（預設高度約 5 列，展開後不限）
  const dcToggle = $('prDateChangeToggle');
  if (dcToggle) {
    const list = $('prDateChangeList');
    list.classList.remove('expanded');
    dcToggle.textContent = `展開全部 (${dcList.length})`;
    dcToggle.setAttribute('aria-expanded', 'false');
    dcToggle.style.display = dcList.length > 5 ? '' : 'none';
    dcToggle.onclick = () => {
      const open = list.classList.toggle('expanded');
      dcToggle.textContent = open ? '收合' : `展開全部 (${dcList.length})`;
      dcToggle.setAttribute('aria-expanded', open ? 'true' : 'false');
    };
  }
}

// ── 合約資料載入（共用）──────────────────────────────────
async function fetchAllContracts() {
  const res = await fetch(`${API}/contracts`);
  allContracts = await res.json();
}

async function loadErpMaView() {
  try {
    await fetchAllContracts();
    if (allKeyAccounts.length === 0) { try { await loadKeyAccounts(); } catch {} }
    const list = allContracts.filter(c => !c.type || c.type === 'ERP_MA');
    renderContractStat(list, 'contractStatRow');
    renderContractTable(list, 'contractTbody',
      $('contractSearch').value, $('contractStatusFilter').value);
  } catch { showToast('無法載入合約資料'); }
}

async function loadSapMaView() {
  try {
    await fetchAllContracts();
    if (allKeyAccounts.length === 0) { try { await loadKeyAccounts(); } catch {} }
    const list = allContracts.filter(c => c.type === 'SAP_MA');
    renderSapNoticeBar(list);
    renderContractStat(list, 'sapStatRow');
    renderContractTable(list, 'sapContractTbody',
      $('sapContractSearch').value, $('sapContractStatusFilter').value);
  } catch { showToast('無法載入合約資料'); }
}

// ── Service MA 合約（MA_TRACKING；type==='SERVICE_MA' 由伺服器在任務卡「簽約確認」時建立）──────────────
// view／側欄項由 ma-tasks.js 啟用後才動態建立；既有 ERP_MA／SAP_MA 頁籤的篩選與提醒完全不動（它們的 filter 本來就只認自己的 type）
function _refreshBell() { _pollBundleEtag = null; pollNotifications(); }
async function loadServiceMaView() {
  try {
    await fetchAllContracts();
    if (allKeyAccounts.length === 0) { try { await loadKeyAccounts(); } catch {} }
    renderServiceMaList();
  } catch { showToast('無法載入合約資料'); }
}
function renderServiceMaList() {
  if (!$('serviceMaTbody')) return;
  const list = allContracts.filter(c => c.type === 'SERVICE_MA');
  renderContractStat(list, 'serviceMaStatRow');
  renderContractTable(list, 'serviceMaTbody', $('serviceMaSearch').value, $('serviceMaStatusFilter').value);
  decorateServiceMaRows();
}
// 來源連結（商機／到期管理項）；合約欄位 oppId／quoteId／maItemId 只由伺服器寫入，這裡全部唯讀、textContent
function decorateServiceMaRows() {
  const tbody = $('serviceMaTbody');
  if (!tbody) return;
  const rows = tbody.querySelectorAll('tr');
  if (rows.length === 1 && !rows[0].querySelector('.ct-btn-edit')) {
    const td = rows[0].querySelector('td');
    if (td) td.textContent = '尚無 Service MA 合約。License／MA 商機成交後，在任務卡確認「合約已簽訂」就會出現在這裡。';
    return;
  }
  rows.forEach(tr => {
    const eb = tr.querySelector('.ct-btn-edit');
    if (!eb) return;
    const c = allContracts.find(x => x.id === eb.dataset.id);
    const rn = tr.querySelector('.ct-btn-renew'); if (rn) rn.remove();   // 續約走到期管理（P4），Service MA 不從這裡手動複製
    if (!c) return;
    const td = tr.querySelector('td');
    if (!td) return;
    const box = document.createElement('div');
    box.className = 'mat-src';
    if (c.oppId) {
      const b = document.createElement('button'); b.type = 'button'; b.className = 'mat-link'; b.textContent = '來源商機';
      b.addEventListener('click', async () => {
        if (!allOpportunities.some(o => o.id === c.oppId)) { try { await loadOpportunities(); } catch {} }
        if (allOpportunities.some(o => o.id === c.oppId)) openOppEdit(c.oppId);
        else showToast('找不到這筆商機（可能已刪除或不在你的範圍）');
      });
      box.appendChild(b);
    }
    if (c.maItemId && window.ITTSMaTasks && window.ITTSMaTasks.itemsOn()) {
      const b2 = document.createElement('button'); b2.type = 'button'; b2.className = 'mat-link'; b2.textContent = '到期管理項';
      b2.addEventListener('click', () => showSection('maItems'));
      box.appendChild(b2);
    }
    const st = contractStatus(c);
    if (st.days !== null) { const sp = document.createElement('span'); sp.className = 'mat-src-days'; sp.textContent = st.key === 'expired' ? ('已逾期 ' + st.days + ' 天') : ('剩餘 ' + st.days + ' 天'); box.appendChild(sp); }
    td.appendChild(box);
  });
}
// 合約視窗開啟 SERVICE_MA 時，唯讀顯示來源（由伺服器寫入；儲存時 payload 不含這些欄位）。傳 null＝移除
function _contractSourceBox(c) {
  const old = document.getElementById('contractSourceBox');
  if (old) old.remove();
  if (!c) return;
  const body = $('contractModal').querySelector('.modal-body');
  if (!body) return;
  const box = document.createElement('div');
  box.id = 'contractSourceBox'; box.className = 'mat-srcbox';
  const h = document.createElement('div'); h.className = 'mat-srcbox-title'; h.textContent = '來源（系統寫入，不可修改）';
  box.appendChild(h);
  [['來源商機', c.oppId], ['來源報價單', c.quoteId], ['到期管理項', c.maItemId], ['簽約日', c.signedDate]].forEach(p => {
    if (!p[1]) return;
    const r = document.createElement('div'); r.className = 'mat-srcbox-row';
    const k = document.createElement('span'); k.className = 'mat-srcbox-k'; k.textContent = p[0];
    const v = document.createElement('code'); v.className = 'mat-srcbox-v'; v.textContent = p[1];
    r.appendChild(k); r.appendChild(v); box.appendChild(r);
  });
  body.appendChild(box);
}

// ── 年度通知判斷 ─────────────────────────────────────────
// PCE / PE License MA：起迄日超過1年 → 每年到期前90天顯示發票開立通知
// PCOE License MA：合約到期日前90天顯示客戶端續約通知
function getAnnualNotification(c) {
  if (!c.product || !c.endDate) return null;
  const isPCE  = c.product.includes('PCE License MA') && !c.product.includes('PCOE');
  const isPE   = c.product.includes('PE License MA')  && !c.product.includes('PCE') && !c.product.includes('PCOE');
  const isPCOE = c.product.includes('PCOE License MA');
  const isInvoiceType = isPCE || isPE;
  if (!isInvoiceType && !isPCOE) return null;

  const today = new Date(); today.setHours(0,0,0,0);
  const end   = new Date(c.endDate);

  // ── PCOE：直接判斷合約到期日前90天 ──────────────────────
  if (isPCOE) {
    const daysUntil = Math.ceil((end - today) / 86400000);
    if (daysUntil < 0 || daysUntil > 90) return null;
    return {
      type:     'renewal',
      label:    '🔄 客戶端續約通知',
      color:    '#e65100',
      bg:       '#fff3e0',
      nextDate: c.endDate,
      daysLeft: daysUntil
    };
  }

  // ── PCE / PE：合約超過1年，以年度到期日前90天通知 ───────
  if (c.startDate) {
    const durationDays = (end - new Date(c.startDate)) / 86400000;
    if (durationDays <= 365) return null;
  }

  const m = end.getMonth(), d = end.getDate();
  let nextAnnual = new Date(today.getFullYear(), m, d);
  if (nextAnnual <= today) nextAnnual = new Date(today.getFullYear() + 1, m, d);

  if (nextAnnual > end) return null;

  const daysUntil = Math.ceil((nextAnnual - today) / 86400000);
  if (daysUntil > 90) return null;

  return {
    type:     'invoice',
    label:    '📄 發票開立通知',
    color:    '#1565c0',
    bg:       '#e3f2fd',
    nextDate: nextAnnual.toISOString().slice(0, 10),
    daysLeft: daysUntil
  };
}

// ── 通知橫幅（SAP MA 專用）──────────────────────────────
function renderSapNoticeBar(list) {
  const bar = $('sapNoticeBar');
  if (!bar) return;
  const notices = list
    .map(c => ({ c, n: getAnnualNotification(c) }))
    .filter(x => x.n !== null);

  if (notices.length === 0) { bar.innerHTML = ''; bar.style.display = 'none'; return; }

  bar.style.display = 'block';
  bar.innerHTML = `
    <div class="sap-notice-title">🔔 年度合約通知（${notices.length} 筆）</div>
    ${notices.map(({ c, n }) => `
      <div class="sap-notice-item" style="border-left:4px solid ${n.color};background:${n.bg}">
        <span class="sap-notice-badge" style="color:${n.color}">${n.label}</span>
        <span class="sap-notice-co">${escapeHtml(c.company || '—')}</span>
        <span class="sap-notice-prod">【${escapeHtml(c.product)}】</span>
        年度到期日：<strong>${n.nextDate}</strong>，
        還有 <strong style="color:${n.daysLeft <= 30 ? '#c62828' : n.color}">${n.daysLeft} 天</strong>
        ${c.contractNo ? `<span class="sap-notice-no">（${escapeHtml(c.contractNo)}）</span>` : ''}
      </div>`).join('')}`;
}

async function reloadCurrentContractView() {
  if (currentSection === 'erp-ma') await loadErpMaView();
  else if (currentSection === 'sap-ma') await loadSapMaView();
  else if (currentSection === 'service-ma') await loadServiceMaView();
}

function renderContractStat(all, statRowId) {
  const active   = all.filter(c => contractStatus(c).key === 'active').length;
  const expiring = all.filter(c => ['expiring','urgent'].includes(contractStatus(c).key)).length;
  const expired  = all.filter(c => contractStatus(c).key === 'expired').length;
  const totAmt   = all.reduce((s, c) => s + (parseFloat(c.amount) || 0), 0);

  $(statRowId).innerHTML = `
    <div class="contract-stat-card csc-total">
      <div class="csc-label">合約總數</div>
      <div class="csc-value">${all.length}</div>
      <div class="csc-sub">年費合計 NT$${totAmt.toLocaleString()}K</div>
    </div>
    <div class="contract-stat-card csc-active">
      <div class="csc-label">&#9989; 有效合約</div>
      <div class="csc-value">${active}</div>
    </div>
    <div class="contract-stat-card csc-expiring">
      <div class="csc-label">&#9888; 即將到期（90天內）</div>
      <div class="csc-value">${expiring}</div>
    </div>
    <div class="contract-stat-card csc-expired">
      <div class="csc-label">&#10060; 逾期</div>
      <div class="csc-value">${expired}</div>
    </div>`;
}

function renderContractTable(baseList, tbodyId, search = '', filterStatus = '') {
  let list = [...baseList];

  // 排序：逾期最後，urgent/expiring 優先，依有效到期日
  list.sort((a, b) => {
    const sa = contractStatus(a), sb = contractStatus(b);
    const order = { urgent: 0, expiring: 1, active: 2, expired: 3 };
    if (order[sa.key] !== order[sb.key]) return order[sa.key] - order[sb.key];
    return (a.endDate || '').localeCompare(b.endDate || '');
  });

  if (search) {
    const kw = search.toLowerCase();
    list = list.filter(c =>
      (c.company || '').toLowerCase().includes(kw) ||
      (c.contractNo || '').toLowerCase().includes(kw) ||
      (c.product || '').toLowerCase().includes(kw) ||
      (c.salesPerson || '').toLowerCase().includes(kw)
    );
  }
  if (filterStatus) {
    if (filterStatus === 'expiring') {
      list = list.filter(c => ['expiring','urgent'].includes(contractStatus(c).key));
    } else {
      list = list.filter(c => contractStatus(c).key === filterStatus);
    }
  }

  const tbody = $(tbodyId);
  if (list.length === 0) {
    tbody.innerHTML = `<tr><td colspan="10" style="text-align:center;padding:40px;color:#bbb">
      尚無合約資料，點擊「+ 新增合約」建立第一筆</td></tr>`;
    return;
  }

  tbody.innerHTML = '';
  list.forEach(c => {
    const st = contractStatus(c);
    const badgeCls = {
      active:   'ct-badge-active',
      expiring: 'ct-badge-expiring',
      urgent:   'ct-badge-urgent',
      expired:  'ct-badge-expired'
    }[st.key] || 'ct-badge-active';
    const rowCls = { urgent:'ct-urgent', expiring:'ct-expiring', expired:'ct-expired' }[st.key] || '';

    // 到期日欄：原合約迄日 + 續約資訊 + 進度條 + 剩餘天數
    let endCellHtml = escapeHtml(c.endDate || '—');
    if (st.isRenewed) {
      endCellHtml += `<div class="ct-renew-label">→ 續約至: ${escapeHtml(c.renewDate)}</div>`;
    }
    if (st.days !== null) {
      const barHtml = `<div class="ct-progress-wrap">
        <div class="ct-progress-bar ct-progress-${st.color}" style="width:${st.pct}%"></div>
      </div>`;
      const dayCls  = st.key === 'expired' ? 'overdue' : (st.days <= 25 ? 'urgent' : '');
      const dayText = st.key === 'expired'
        ? `已逾期 ${st.days} 天`
        : `剩餘 ${st.days} 天`;
      endCellHtml += barHtml + `<div class="ct-days ${dayCls}">${dayText}</div>`;
    }

    const tr = document.createElement('tr');
    tr.className = rowCls;
    tr.innerHTML = `
      <td><strong>${escapeHtml(c.contractNo || '—')}</strong></td>
      <td>${kaCompanyMark(c.company)}<strong>${escapeHtml(c.company || '—')}</strong>${c.contactName ? `<div style="font-size:11px;color:#888">${escapeHtml(c.contactName)}</div>` : ''}</td>
      <td>${escapeHtml(c.product || '—')}</td>
      <td>${escapeHtml(c.startDate || '—')}</td>
      <td>${endCellHtml}</td>
      <td style="text-align:right">
        ${c.amount ? Number(c.amount).toLocaleString() : '—'}
        ${c.tcv ? `<div style="font-size:11px;color:#1565c0;font-weight:600;margin-top:2px">TCV ${Number(c.tcv).toLocaleString()}K</div>` : ''}
      </td>
      <td>${escapeHtml(c.salesPerson || '—')}</td>
      <td>
        <span class="ct-badge ${badgeCls}">${st.label}</span>
        ${(() => { const n = getAnnualNotification(c); return n ? `<div class="ct-notice-badge" style="color:${n.color};background:${n.bg}">${n.label}<br><span style="font-weight:400">${n.daysLeft}天後到期</span></div>` : ''; })()}
      </td>
      <td style="max-width:160px;overflow:hidden;text-overflow:ellipsis" title="${escapeHtml(c.note || '')}">${escapeHtml(c.note || '—')}</td>
      <td>
        <div class="ct-actions">
          <button class="ct-btn ct-btn-edit" data-id="${c.id}">編輯</button>
          <button class="ct-btn ct-btn-renew" data-id="${c.id}">續約</button>
          <button class="ct-btn ct-btn-delete" data-id="${c.id}">刪除</button>
        </div>
      </td>`;
    tbody.appendChild(tr);
  });

  // 事件綁定
  tbody.querySelectorAll('.ct-btn-edit').forEach(btn =>
    btn.addEventListener('click', () => openContractModal(btn.dataset.id)));
  tbody.querySelectorAll('.ct-btn-renew').forEach(btn =>
    btn.addEventListener('click', () => renewContract(btn.dataset.id)));
  tbody.querySelectorAll('.ct-btn-delete').forEach(btn =>
    btn.addEventListener('click', () => confirmDeleteContract(btn.dataset.id)));
}

// ── 多年合約費用明細 ──────────────────────────────────────
function updateMultiYearSection(prefillAmounts = []) {
  const start = $('contractStartDate').value;
  const end   = $('contractEndDate').value;
  const sec   = $('contractMultiYearSection');

  if (!start || !end) { sec.style.display = 'none'; return; }

  const diffDays = (new Date(end) - new Date(start)) / 86400000;
  if (diffDays <= 365) { sec.style.display = 'none'; return; }

  const years = Math.ceil(diffDays / 365);
  sec.style.display = '';

  const fieldsDiv = $('contractYearFields');
  // 保留已填數值（切換日期時不清空）
  const existing = [];
  fieldsDiv.querySelectorAll('.year-amount-input').forEach(i => existing.push(i.value));

  fieldsDiv.innerHTML = '';
  for (let i = 1; i <= years; i++) {
    const val = prefillAmounts[i - 1] ?? existing[i - 1] ?? '';
    const row = document.createElement('div');
    row.className = 'year-amount-row';
    row.innerHTML = `
      <label>第 ${i} 年（NT$K）</label>
      <input type="number" class="year-amount-input" data-year="${i}"
        value="${val}" placeholder="0" min="0">`;
    fieldsDiv.appendChild(row);
  }

  fieldsDiv.querySelectorAll('.year-amount-input').forEach(inp =>
    inp.addEventListener('input', calcTCV));
  calcTCV();
}

function calcTCV() {
  let total = 0;
  $('contractYearFields').querySelectorAll('.year-amount-input').forEach(inp => {
    total += parseFloat(inp.value) || 0;
  });
  $('contractTCV').value = total > 0 ? total : '';
}

$('contractStartDate').addEventListener('change', () => updateMultiYearSection());
$('contractEndDate').addEventListener('change',   () => updateMultiYearSection());

// ── 合約 Modal ───────────────────────────────────────────
function openContractModal(id = null, type = null) {
  const isEdit = !!id;
  const contractType = type || (id ? (allContracts.find(x => x.id === id)?.type || 'ERP_MA') : 'ERP_MA');
  const typeLabel = contractType === 'SAP_MA' ? 'SAP License MA' : (contractType === 'SERVICE_MA' ? 'Service MA' : 'ERP MA');
  $('contractModalTitle').textContent = isEdit ? `編輯 ${typeLabel} 合約` : `新增 ${typeLabel} 合約`;
  $('contractTypeHidden').value = contractType;
  $('contractId').value = id || '';

  if (isEdit) {
    const c = allContracts.find(x => x.id === id);
    if (!c) return;
    $('contractNo').value          = c.contractNo   || '';
    $('contractCompany').value     = c.company      || '';
    $('contractContact').value     = c.contactName  || '';
    $('contractProduct').value     = c.product      || '';
    $('contractStartDate').value   = c.startDate    || '';
    $('contractEndDate').value     = c.endDate      || '';
    $('contractRenewDate').value   = c.renewDate    || '';
    $('contractAmount').value      = c.amount       || '';
    $('contractSalesPerson').value = c.salesPerson  || '';
    $('contractNote').value        = c.note         || '';
    updateMultiYearSection(c.yearAmounts || []);
    if (c.tcv) $('contractTCV').value = c.tcv;
  } else {
    ['contractNo','contractCompany','contractContact','contractAmount','contractSalesPerson','contractNote'].forEach(id => $(id).value = '');
    $('contractProduct').value    = '';
    $('contractStartDate').value  = '';
    $('contractEndDate').value    = '';
    $('contractRenewDate').value  = '';
    $('contractMultiYearSection').style.display = 'none';
    $('contractYearFields').innerHTML = '';
    $('contractTCV').value = '';
  }
  _contractSourceBox(isEdit && contractType === 'SERVICE_MA' ? allContracts.find(x => x.id === id) : null);
  $('contractModal').classList.add('open');
}

function closeContractModal() { $('contractModal').classList.remove('open'); }

$('contractModalClose').addEventListener('click', closeContractModal);
$('contractCancelBtn').addEventListener('click',  closeContractModal);

$('contractSaveBtn').addEventListener('click', async () => {
  try {
    const company = ($('contractCompany').value || '').trim();
    if (!company) { showToast('請填入客戶名稱'); return; }
    const endDate = ($('contractEndDate').value || '').trim();
    if (!endDate) { showToast('請填入合約迄日'); return; }

    const id = $('contractId').value || '';
    const yearAmountInputs = $('contractYearFields')
      ? Array.from($('contractYearFields').querySelectorAll('.year-amount-input'))
      : [];

    const payload = {
      contractNo:  ($('contractNo').value || '').trim(),
      company,
      contactName: ($('contractContact').value || '').trim(),
      product:     $('contractProduct').value || '',
      startDate:   $('contractStartDate').value || '',
      endDate,
      renewDate:   $('contractRenewDate').value || '',
      amount:      $('contractAmount').value || '',
      yearAmounts: yearAmountInputs.map(i => parseFloat(i.value) || 0),
      tcv:         parseFloat($('contractTCV').value) || null,
      salesPerson: ($('contractSalesPerson').value || '').trim(),
      note:        ($('contractNote').value || '').trim(),
      type:        ($('contractTypeHidden').value || 'ERP_MA')
    };

    if (id) {
      const r = await fetch(`${API}/contracts/${id}`, {
        method: 'PUT',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(payload)
      });
      if (!r.ok) {
        const e = await r.json().catch(() => ({}));
        showToast('❌ 儲存失敗：' + (e.error || r.status));
        return;
      }
      showToast('合約已更新');
    } else {
      const r = await fetch(`${API}/contracts`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(payload)
      });
      if (!r.ok) {
        const e = await r.json().catch(() => ({}));
        showToast('❌ 新增失敗：' + (e.error || r.status));
        return;
      }
      showToast('合約已新增');
    }
    closeContractModal();
    await reloadCurrentContractView();
  } catch (err) {
    console.error('[contractSave]', err);
    showToast('❌ 儲存錯誤：' + (err.message || '請重試'));
  }
});

// ── 續約（複製並延長一年）────────────────────────────────
async function renewContract(id) {
  const c = allContracts.find(x => x.id === id);
  if (!c) return;
  const newStart = c.endDate ? (() => {
    const d = new Date(c.endDate); d.setDate(d.getDate() + 1);
    return d.toISOString().slice(0,10);
  })() : '';
  const newEnd = c.endDate ? (() => {
    const d = new Date(c.endDate); d.setFullYear(d.getFullYear() + 1);
    return d.toISOString().slice(0,10);
  })() : '';
  // 開啟新增 modal 並預填資料
  const typeLabel = c.type === 'SAP_MA' ? 'SAP License MA' : 'ERP MA';
  openContractModal(null, c.type || 'ERP_MA');
  $('contractNo').value          = c.contractNo ? c.contractNo + '-R' : '';
  $('contractCompany').value     = c.company      || '';
  $('contractContact').value     = c.contactName  || '';
  $('contractProduct').value     = c.product      || '';
  $('contractStartDate').value   = newStart;
  $('contractEndDate').value     = newEnd;
  $('contractAmount').value      = c.amount       || '';
  $('contractSalesPerson').value = c.salesPerson  || '';
  $('contractNote').value        = `（續約自 ${c.contractNo || id}）`;
  $('contractModalTitle').textContent = `續約 — ${typeLabel} 合約`;
}

// ── 刪除確認 ─────────────────────────────────────────────
function confirmDeleteContract(id) {
  contractDeleteId = id;
  $('contractDeleteModal').classList.add('open');
}
$('contractDeleteClose').addEventListener('click',  () => $('contractDeleteModal').classList.remove('open'));
$('contractDeleteCancel').addEventListener('click', () => $('contractDeleteModal').classList.remove('open'));
$('contractDeleteConfirm').addEventListener('click', async () => {
  if (!contractDeleteId) return;
  try {
    await fetch(`${API}/contracts/${contractDeleteId}`, { method: 'DELETE' });
    $('contractDeleteModal').classList.remove('open');
    contractDeleteId = null;
    showToast('合約已刪除');
    await reloadCurrentContractView();
    try { const M = window.ITTSMaTasks; if (M && M.enabled && M.enabled() && M.afterContractChange) M.afterContractChange(); } catch (_) { /* 刪除 Service MA 合約會重開簽約任務卡：首頁待辦、到期管理、鈴鐺跟著更新 */ }
  } catch { showToast('刪除失敗'); }
});

// ── 搜尋 & 篩選 ─── ERP MA ───────────────────────────────
$('contractSearch').addEventListener('input', () => {
  const list = allContracts.filter(c => !c.type || c.type === 'ERP_MA');
  renderContractTable(list, 'contractTbody', $('contractSearch').value, $('contractStatusFilter').value);
});
$('contractStatusFilter').addEventListener('change', () => {
  const list = allContracts.filter(c => !c.type || c.type === 'ERP_MA');
  renderContractTable(list, 'contractTbody', $('contractSearch').value, $('contractStatusFilter').value);
});
$('addContractBtn').addEventListener('click', () => openContractModal(null, 'ERP_MA'));

// ── 搜尋 & 篩選 ─── SAP MA ───────────────────────────────
$('sapContractSearch').addEventListener('input', () => {
  const list = allContracts.filter(c => c.type === 'SAP_MA');
  renderContractTable(list, 'sapContractTbody', $('sapContractSearch').value, $('sapContractStatusFilter').value);
});
$('sapContractStatusFilter').addEventListener('change', () => {
  const list = allContracts.filter(c => c.type === 'SAP_MA');
  renderContractTable(list, 'sapContractTbody', $('sapContractSearch').value, $('sapContractStatusFilter').value);
});
$('addSapContractBtn').addEventListener('click', () => openContractModal(null, 'SAP_MA'));

// ── 初始化 ───────────────────────────────────────────────
// ── 手機漢堡選單 ──────────────────────────────────────────
(function initMobileMenu() {
  const btn      = $('mobileMenuBtn');
  const sidebar  = document.querySelector('.sidebar');
  const overlay  = $('sidebarOverlay');
  if (!btn || !sidebar || !overlay) return;

  function openSidebar()  { sidebar.classList.add('mobile-open');  overlay.classList.add('show'); }
  function closeSidebar() { sidebar.classList.remove('mobile-open'); overlay.classList.remove('show'); }

  btn.addEventListener('click', openSidebar);
  overlay.addEventListener('click', closeSidebar);

  // 點選導覽項目後自動關閉 sidebar（手機）
  document.querySelectorAll('.sidebar-nav-item:not(.sidebar-nav-group-hd)').forEach(el => {
    el.addEventListener('click', () => { if (window.innerWidth <= 900) closeSidebar(); });
  });
})();

// ── 深色模式 ───────────────────────────────────────────────
function toggleDarkMode() {
  const isDark = document.body.classList.toggle('dark');
  localStorage.setItem('darkMode', isDark ? '1' : '0');
  const btn = document.getElementById('darkModeToggle');
  if (btn) btn.textContent = isDark ? '☀️' : '🌙';
}

(function initDarkMode() {
  // body 的 dark 由 index.html 開頭腳本決定（含「玻璃模式且未曾選擇 → 預設深色」）；這裡只同步按鈕圖示
  if (localStorage.getItem('darkMode') === '1') document.body.classList.add('dark');
  if (document.body.classList.contains('dark')) {
    const btn = document.getElementById('darkModeToggle');
    if (btn) btn.textContent = '☀️';
  }
})();

initUser();
loadPermissions();
loadContacts(); // 背景載入聯絡人，供圖表與拜訪記錄使用
loadIndustryOptions(); // 載入動態產業分類，建立名片表單下拉
loadProductCatalog(); // 載入 Admin 維護的銷售商品目錄（覆寫商機下拉；失敗沿用寫死 fallback）

// ── 側欄分組（手風琴）＋ 滑動膠囊 ＋ 組內拖動排序 ───────────────
// 五個領域分組（.sg）：標題列＝色點＋名稱＋「可見項目數」；一次只展開一組，並自動展開目前頁面所在的組。
// 項目本身的顯示/隱藏仍由既有權限迴圈以 style.display 控制；這裡用 MutationObserver 監看，
// 即時重算各組數量，0 個可見項目的組自動隱藏（class sg-empty，不動 style 屬性，避免觸發自己）。
// 滑動膠囊（#navPill）：目前頁面項目後方的玻璃膠囊，換頁時沿移動方向拉長再彈性定位；JS 未就緒時 .active 項目自帶底色（graceful fallback）。
// 拖動排序：僅限同組內；順序存 localStorage 'sidebarNavOrderV2'（{組名:[id,...]}），舊 key 'sidebarNavOrder' 不再讀取。
window.NavGroups = (function initNavGroups() {
  var nav = document.getElementById('sidebarNav');
  var pill = document.getElementById('navPill');
  if (!nav || !pill) return null;
  var groups = Array.prototype.slice.call(nav.querySelectorAll('.sg'));
  var reduce = !!(window.matchMedia && window.matchMedia('(prefers-reduced-motion: reduce)').matches);

  // ── 可見項目計數 ──
  function isHidden(el, stop) {
    for (var n = el; n && n !== stop; n = n.parentNode) {
      if (n.nodeType === 1 && n.style && n.style.display === 'none') return true;
    }
    // 子選單（合約/帳務）：標題列被權限隱藏時，底下子項目也算不可見
    var sg = el.closest('.sidebar-nav-group');
    if (sg && sg !== el) {
      var hd = sg.querySelector('.sidebar-nav-group-hd');
      if (hd && hd.style.display === 'none') return true;
    }
    return false;
  }
  function leafItems(g) {
    return Array.prototype.filter.call(g.querySelectorAll('.sidebar-nav-item:not(.sidebar-nav-group-hd)'), function (el) { return !isHidden(el, g); });
  }
  function refresh() {
    groups.forEach(function (g) {
      var n = leafItems(g).length;
      g.classList.toggle('sg-empty', n === 0);
      var c = g.querySelector('.sg-count'); if (c) c.textContent = n;
    });
    reflow();
  }

  // ── 展開/收合 ──
  function setOpen(g, open) {
    g.classList.toggle('sg-open', !!open);
    var hd = g.querySelector('.sg-hd'); if (hd) hd.setAttribute('aria-expanded', open ? 'true' : 'false');
  }
  function openOnly(g) { groups.forEach(function (x) { setOpen(x, x === g); }); }

  // ── 膠囊 ──
  var token = 0, anim = null, cur = null, settleTimer = null, pendingSettle = false;
  function activeEl() { return nav.querySelector('.sidebar-nav-item.active'); }
  function relRect(r) {
    var n = nav.getBoundingClientRect();
    return { t: r.top - n.top + nav.scrollTop, h: r.height, l: r.left - n.left + nav.scrollLeft, w: r.width };
  }
  function geoOf(el) {
    if (!el) return null;
    var g = el.closest('.sg');
    if (!g || !g.classList.contains('sg-open') || g.classList.contains('sg-empty')) return null;
    var r = el.getBoundingClientRect();
    if (!r.width || !r.height) return null;
    return relRect(r);
  }
  function css(o) { return { top: o.t + 'px', height: o.h + 'px', left: o.l + 'px', width: o.w + 'px' }; }
  function setPill(o) { pill.style.top = o.t + 'px'; pill.style.height = o.h + 'px'; pill.style.left = o.l + 'px'; pill.style.width = o.w + 'px'; }
  function stopAnim() { token++; if (anim) { try { anim.cancel(); } catch (e) {} anim = null; } }
  function hide() { stopAnim(); pill.classList.remove('on'); cur = null; }
  function placeNow(el) {
    var gm = geoOf(el);
    if (!gm) { hide(); return false; }
    stopAnim(); setPill(gm); pill.classList.add('on'); nav.classList.add('pill-on'); cur = el; return true;
  }
  function appear(el) {
    if (!placeNow(el)) return;
    if (reduce || !pill.animate) return;
    pill.animate([{ transform: 'scale(.9)', opacity: 0 }, { transform: 'scale(1)', opacity: 1 }], { duration: 340, easing: 'cubic-bezier(.34,1.56,.5,1)' });
  }
  // 沿移動方向拉長（約 25%）→ 彈性收斂到目標。inline 樣式「立刻」設成目標位置，動畫只負責過程（無 fill）：
  // 即使動畫被中斷、被瀏覽器丟棄或分頁在背景不跑動畫，膠囊最終一定停在正確位置。
  function glideTo(el) {
    var gm = geoOf(el);
    if (!gm) { hide(); return; }
    if (reduce || !pill.animate || !cur || !pill.classList.contains('on')) { placeNow(el); return; }
    var c = relRect(pill.getBoundingClientRect());   // 含進行中動畫的即時位置
    stopAnim(); setPill(gm); cur = el;
    var u = { t: Math.min(c.t, gm.t), l: Math.min(c.l, gm.l) };
    u.h = Math.max(c.t + c.h, gm.t + gm.h) - u.t; u.w = Math.max(c.l + c.w, gm.l + gm.w) - u.l;
    var k0 = css(c), k1 = css(u), k2 = css(gm);
    k0.offset = 0; k0.easing = 'cubic-bezier(.3,0,.6,1)';
    k1.offset = .25; k1.easing = 'cubic-bezier(.34,1.56,.5,1)';
    k2.offset = 1;
    anim = pill.animate([k0, k1, k2], { duration: 620 });
  }
  // 版面變動（視窗縮放、子選單展開）：不做動畫，直接對齊
  function reflow() {
    if (pendingSettle) return;
    var el = activeEl();
    if (!el) { hide(); return; }
    placeNow(el);
  }
  // 展開/收合動畫期間先藏膠囊；動畫結束（transitionend，保險用逾時）後，若目前頁所在組是開的才現身
  function finishSettle() {
    if (!pendingSettle) return;
    pendingSettle = false; clearTimeout(settleTimer);
    var el = activeEl();
    if (el) appear(el); else hide();
  }
  function settleThenAppear() {
    pendingSettle = true; hide();
    clearTimeout(settleTimer);
    settleTimer = setTimeout(finishSettle, reduce ? 0 : 900);
  }
  nav.addEventListener('transitionend', function (e) {
    if (e.propertyName === 'grid-template-rows' && e.target.classList && e.target.classList.contains('sg-body')) finishSettle();
  });

  // 換頁（setActiveNav 之後呼叫）
  function onActive() {
    var el = activeEl();
    groups.forEach(function (g) { g.classList.toggle('sg-has-active', !!el && g.contains(el)); });
    if (!el) { hide(); return; }
    var g = el.closest('.sg');
    if (g && !g.classList.contains('sg-open')) {   // 跨組：展開目標組，待動畫結束再讓膠囊現身
      openOnly(g);
      settleThenAppear();
    } else if (!pendingSettle) {
      glideTo(el);
    }
    try { el.scrollIntoView({ block: 'nearest' }); } catch (e) {}
  }

  // 標題列點擊：手風琴
  groups.forEach(function (g) {
    var hd = g.querySelector('.sg-hd');
    if (!hd) return;
    hd.addEventListener('click', function () {
      var willOpen = !g.classList.contains('sg-open');
      if (willOpen) openOnly(g); else setOpen(g, false);
      settleThenAppear();
    });
  });

  // 權限迴圈改 style.display → 重算數量（忽略膠囊自己的 style 變動）
  var raf = 0;
  new MutationObserver(function (muts) {
    for (var i = 0; i < muts.length; i++) {
      if (muts[i].target !== pill) {
        if (!raf) raf = setTimeout(function () { raf = 0; refresh(); }, 0);   // 不用 rAF：分頁在背景時 rAF 不會跑，數量會卡住
        return;
      }
    }
  }).observe(nav, { attributes: true, attributeFilter: ['style'], subtree: true });
  if (window.ResizeObserver) new ResizeObserver(function () { reflow(); }).observe(nav);
  window.addEventListener('resize', reflow);
  window.addEventListener('load', reflow);

  // ── 組內拖動排序 ──
  var KEY = 'sidebarNavOrderV2';
  var dragSrc = null;
  function inners() { return Array.prototype.slice.call(nav.querySelectorAll('.sg-inner')); }
  function saveOrder() {
    var o = {};
    inners().forEach(function (inn) {
      o[inn.getAttribute('data-sg-inner')] = Array.prototype.map.call(inn.children, function (el) { return el.id || ''; }).filter(Boolean);
    });
    try { localStorage.setItem(KEY, JSON.stringify(o)); } catch (e) {}
  }
  function restoreOrder() {
    var o;
    try { o = JSON.parse(localStorage.getItem(KEY) || 'null'); } catch (e) { return; }
    if (!o || typeof o !== 'object') return;
    inners().forEach(function (inn) {
      var ids = o[inn.getAttribute('data-sg-inner')];
      if (!Array.isArray(ids)) return;
      var orig = Array.prototype.map.call(inn.children, function (el) { return el.id || ''; });
      var saved = {}; ids.forEach(function (id) { saved[id] = true; });
      ids.forEach(function (id) {   // 只重排「本組」的項目；存檔裡屬於別組或已不存在的 id 一律忽略
        var el = id && document.getElementById(id);
        if (el && el.parentNode === inn) inn.appendChild(el);
      });
      orig.forEach(function (id, idx) {   // 新項目（不在存檔）依原順序插到「原本緊跟在後、且在存檔內」的項目之前
        if (!id || saved[id]) return;
        var el = document.getElementById(id);
        if (!el || el.parentNode !== inn) return;
        var anchor = null;
        for (var j = idx + 1; j < orig.length; j++) if (saved[orig[j]]) { anchor = document.getElementById(orig[j]); break; }
        if (anchor && anchor.parentNode === inn) inn.insertBefore(el, anchor); else inn.appendChild(el);
      });
    });
  }
  function clearInd() {
    Array.prototype.forEach.call(nav.querySelectorAll('.sidebar-drag-over-top,.sidebar-drag-over-bottom,.sidebar-drag-src'), function (el) {
      el.classList.remove('sidebar-drag-over-top', 'sidebar-drag-over-bottom', 'sidebar-drag-src');
    });
  }
  function sameGroup(el) { return dragSrc && el.parentNode === dragSrc.parentNode; }
  function onDragStart(e) {
    dragSrc = this; this.classList.add('sidebar-drag-src');
    e.dataTransfer.effectAllowed = 'move'; e.dataTransfer.setData('text/plain', this.id || '');
  }
  function onDragOver(e) {
    if (!sameGroup(this)) return;   // 跨組：不 preventDefault → 不允許放下
    e.preventDefault(); e.dataTransfer.dropEffect = 'move';
    if (this === dragSrc) return;
    clearInd(); dragSrc.classList.add('sidebar-drag-src');
    var r = this.getBoundingClientRect();
    this.classList.add(e.clientY < r.top + r.height / 2 ? 'sidebar-drag-over-top' : 'sidebar-drag-over-bottom');
  }
  function onDrop(e) {
    if (!sameGroup(this)) { clearInd(); return; }
    e.preventDefault(); e.stopPropagation();
    if (dragSrc === this) { clearInd(); return; }
    var r = this.getBoundingClientRect();
    if (e.clientY < r.top + r.height / 2) this.parentNode.insertBefore(dragSrc, this);
    else this.parentNode.insertBefore(dragSrc, this.nextSibling);
    clearInd(); saveOrder();
    var el = activeEl(); if (el) placeNow(el);
  }
  function onDragEnd() { clearInd(); dragSrc = null; }
  restoreOrder();
  inners().forEach(function (inn) {
    Array.prototype.forEach.call(inn.children, function (el) {
      el.setAttribute('draggable', 'true');
      el.addEventListener('dragstart', onDragStart);
      el.addEventListener('dragover', onDragOver);
      el.addEventListener('drop', onDrop);
      el.addEventListener('dragend', onDragEnd);
    });
  });

  // 初始：先算數量；目前頁面所在組展開，膠囊直接就位
  refresh();
  var first = activeEl();
  if (first) {
    var fg = first.closest('.sg');
    if (fg) { openOnly(fg); fg.classList.add('sg-has-active'); }
    setTimeout(function () { placeNow(first); }, 0);
  }
  return { refresh: refresh, onActive: onActive, reflow: reflow };
})();

// 還原上次所在頁面
// 若是剛登入（sessionStorage.justLoggedIn），暫不還原，讓 initUser 依角色決定
(function restoreLastSection() {
  if (sessionStorage.getItem('justLoggedIn')) return; // initUser 接手
  const last = _savedSection();
  if (!last || last === 'dashboard') {
    showDashboard();
  } else {
    showSection(last);
  }
})();

// ════════════════════════════════════════════════════════
// ── 通知系統 ─────────────────────────────────────────────
// ════════════════════════════════════════════════════════
let _notifPollTimer = null;

// 合約提醒已讀 key 格式：contract_{id}_{YYYY-MM-DD}
function _contractReadKey(id) {
  return `cr_read_${id}_${new Date().toISOString().slice(0,10)}`;
}
function isContractReminderRead(id) {
  return !!localStorage.getItem(_contractReadKey(id));
}
function markContractReminderRead(id) {
  localStorage.setItem(_contractReadKey(id), '1');
}

// ── 生日提醒已讀狀態（每日重置）────────────────────────────
function _birthdayReadKey(id) {
  return `bday_read_${id}_${new Date().toISOString().slice(0,10)}`;
}
function isBirthdayReminderRead(id) {
  return !!localStorage.getItem(_birthdayReadKey(id));
}
function markBirthdayReminderRead(id) {
  localStorage.setItem(_birthdayReadKey(id), '1');
}

let _pollBundleEtag = null;
let _pollBundleCache = null; // 快取上次 304 之前的 payload，避免重新 render

async function pollNotifications() {
  try {
    // 單一合併端點：notifications + contract-reminders + birthday-reminders
    const headers = _pollBundleEtag ? { 'If-None-Match': _pollBundleEtag } : {};
    const resp = await fetch(`${API}/poll-bundle?days=3`, { headers });

    // 304 Not Modified：資料沒變，無需重新 render（省 egress + CPU）
    if (resp.status === 304) return;
    if (!resp.ok) return;

    _pollBundleEtag = resp.headers.get('ETag') || null;
    const bundle = await resp.json();
    _pollBundleCache = bundle;

    const regularList  = bundle.notifications      || [];
    const contractList = bundle.contractReminders  || [];
    const birthdayList = bundle.birthdayReminders  || [];

    // 合約提醒轉換成統一格式（加 isContract flag 供 render 識別）
    const contractNotifs = contractList.map(c => ({
      id:        c.id,
      type:      c.type,
      title:     c.title,
      body:      c.body,
      read:      isContractReminderRead(c.id),
      createdAt: null,
      isContract: true,
      days:      c.days,
      contractId:   c.contractId || '',     // 點擊導向／「已處理」用（伺服器 poll-bundle 帶出；舊版回應沒有就沒有導向）
      contractType: c.contractType || '',
    }));

    // 生日提醒轉換成統一格式
    const birthdayNotifs = birthdayList.map(p => {
      const bdayId = `bday_${p.id}`;
      const whenTxt = p.daysLeft === 0 ? '今天！🎉' : p.daysLeft === 1 ? '明天' : `${p.daysLeft} 天後`;
      return {
        id:         bdayId,
        type:       'birthday',
        title:      `🎂 ${p.name} 生日${p.daysLeft === 0 ? '快樂！' : `即將到來（${whenTxt}）`}`,
        body:       `${p.company ? p.company + '・' : ''}${p.title ? p.title + '・' : ''}${p.personalBirthday}` +
                    (p.ownerName ? `　負責：${p.ownerName}` : ''),
        read:       isBirthdayReminderRead(bdayId),
        createdAt:  null,
        isBirthday: true,
        daysLeft:   p.daysLeft,
        contactId:  p.id
      };
    });

    // MA／License 到期提醒（P3b；MA_TRACKING=1 才有 maReminders 鍵）：依當下條件即時推導的「依人彙總」群組。
    // 儲存型 ma_reminder 只負責 Web Push／歷史，同一件事不重複顯示（條件不成立時伺服器也會把它標已讀）。沒有 maReminders 鍵＝與以前完全相同。
    const maList = Array.isArray(bundle.maReminders) ? bundle.maReminders : null;
    const maNotifs = (maList && maList.length && window.ITTSMaRem)
      ? [{ id: 'ma_summary', type: 'ma_summary', isMa: true, read: window.ITTSMaRem.allRead(maList), createdAt: null, items: maList }]
      : [];
    const shownRegular = maList ? regularList.filter(n => n.type !== 'ma_reminder') : regularList;

    // 合併：生日 → 合約 → MA／License → 一般通知
    const merged = [...birthdayNotifs, ...contractNotifs, ...maNotifs, ...shownRegular];

    // 未讀計算
    const unreadCount = merged.filter(n => !n.read).length;
    const badge = $('notifBadge');
    if (unreadCount > 0) {
      badge.textContent = unreadCount > 9 ? '9+' : unreadCount;
      badge.style.display = '';
    } else {
      badge.style.display = 'none';
    }

    renderNotifList(merged);
  } catch {}
}

function renderNotifList(list) {
  const el = $('notifList');
  if (!list.length) { el.innerHTML = '<div class="notif-empty">暫無通知</div>'; return; }

  const typeIcon = {
    contract_urgent:'🟠', contract_expiring:'🟡', contract_expired:'🔴', contract_expiring_30:'📅', contract_expiring_7:'⚠️', receivable_overdue:'🔴', lead_assigned:'🎯', birthday:'🎂',
    quote_cost_request:'🧾', quote_cost_done:'✅', quote_submitted:'📝', quote_step_approved:'☑️',
    quote_approved:'✅', quote_returned:'↩️', quote_withdrawn:'↩️', quote_voided:'⚠️', quote_board:'🏛️', quote_text_edited:'📝', quote_term_changed:'📅', quote_mode_changed:'🔏', admin_account_change:'🛡️',
    company_card_task:'🗂️', company_request_new:'🏛️', company_request_done:'📨',
    deal_task:'📝', deal_task_skipped:'⚠️', ma_reminder:'⏳', ma_not_renew:'🚫'
  };

  // 分組：生日 / 合約提醒 / 一般通知
  const birthdayItems  = list.filter(n => n.isBirthday);
  const contractItems  = list.filter(n => n.isContract);
  const maItems        = list.filter(n => n.isMa);
  const regularItems   = list.filter(n => !n.isContract && !n.isBirthday && !n.isMa);

  let html = '';

  // ── 生日提醒群組 ──
  if (birthdayItems.length) {
    html += `<div class="notif-group-hd">🎂 客戶生日提醒</div>`;
    html += birthdayItems.map(n => {
      const urgCls = n.daysLeft === 0 ? 'notif-bday-today'
                   : n.daysLeft === 1 ? 'notif-bday-soon'
                   : 'notif-bday-upcoming';
      return `
        <div class="notif-item notif-bday ${urgCls} ${n.read ? '' : 'unread'}" data-id="${escapeHtml(n.id)}" data-birthday="1">
          <div class="notif-icon">${n.daysLeft === 0 ? '🎉' : '🎂'}</div>
          <div class="notif-content">
            <div class="notif-title">${escapeHtml(n.title)}</div>
            <div class="notif-body">${escapeHtml(n.body)}</div>
          </div>
        </div>`;
    }).join('');
  }

  if (contractItems.length) {
    html += `<div class="notif-group-hd">📄 合約到期提醒</div>`;
    html += `<div class="nt-hint">點提醒可開啟合約；處理完請按「已處理」。續約後在合約填寫續約日期，提醒也會自動消失。</div>`;
    html += contractItems.map(n => {
      const urgClass = n.type === 'contract_expired'  ? 'notif-contract-expired'
                     : n.type === 'contract_urgent'   ? 'notif-contract-urgent'
                     : 'notif-contract-expiring';
      const cid = n.contractId ? escapeHtml(n.contractId) : '';
      return `
        <div class="notif-item notif-contract ${urgClass} ${n.read ? '' : 'unread'}" data-id="${escapeHtml(n.id)}" data-contract="1" data-contract-id="${cid}" data-contract-type="${escapeHtml(n.contractType || '')}">
          <div class="notif-icon">${typeIcon[n.type] || '📄'}</div>
          <div class="notif-content">
            <div class="notif-title">${escapeHtml(n.title)}</div>
            <div class="notif-body">${escapeHtml(n.body)}</div>
            ${n.days != null ? `<div class="notif-days-bar">
              <div class="notif-days-fill ${urgClass}" style="width:${Math.min(100, Math.max(4, 100 - n.days))}%"></div>
            </div>` : ''}
            ${cid ? `<div class="nt-actions">
              <button type="button" class="nt-btn nt-open" data-nt-contract-id="${cid}" data-nt-contract-type="${escapeHtml(n.contractType || '')}" aria-label="開啟這份合約">開啟合約</button>
              <button type="button" class="nt-btn nt-done" data-nt-contract-id="${cid}" aria-label="這份合約的到期提醒已處理，不再提醒">已處理</button>
            </div>` : ''}
          </div>
        </div>`;
    }).join('');
  }

  if (maItems.length) {
    html += `<div class="notif-group-hd">⏳ MA／License 到期提醒</div><div id="maRemBellHost"></div>`;
  }

  if (regularItems.length) {
    if (contractItems.length || maItems.length) html += `<div class="notif-group-hd">🔔 系統通知</div>`;
    html += regularItems.slice(0, 20).map(n => `
      <div class="notif-item ${n.read ? '' : 'unread'}" data-id="${escapeHtml(n.id)}" data-type="${escapeHtml(n.type || '')}" data-ref="${escapeHtml(n.refId || '')}">
        <div class="notif-icon">${typeIcon[n.type] || '🔔'}</div>
        <div class="notif-content">
          <div class="notif-title">${escapeHtml(n.title)}</div>
          <div class="notif-body">${escapeHtml(n.body)}</div>
          <div class="notif-time">${n.createdAt ? new Date(n.createdAt).toLocaleString('zh-TW') : ''}</div>
        </div>
        <button type="button" class="nt-x" data-nt-id="${escapeHtml(n.id)}" aria-label="清除這則通知" title="清除這則通知">✕</button>
      </div>`).join('');
  }

  el.innerHTML = html;

  // 點擊已讀
  el.querySelectorAll('.notif-item').forEach(item => {
    item.addEventListener('click', async () => {
      const id = item.dataset.id;
      if (item.dataset.birthday) {
        markBirthdayReminderRead(id);
        item.classList.remove('unread');
        _updateBadgeFromDOM(); // localStorage 變動：server 狀態未改，直接 DOM 算 badge
      } else if (item.dataset.contract) {
        markContractReminderRead(id);
        item.classList.remove('unread');
        _updateBadgeFromDOM();
        if (item.dataset.contractId) openContractFromBell(item.dataset.contractId, item.dataset.contractType);   // 點提醒本身＝開啟該合約（沒有 contractId＝舊版回應，維持只標已讀）
      } else {
        await fetch(`${API}/notifications/${id}/read`, { method: 'PUT' });
        item.classList.remove('unread');
        _pollBundleEtag = null; // server 狀態已改，強制下次取最新
        pollNotifications();
        if ((item.dataset.type || '').startsWith('quote_') && item.dataset.ref) openQuoteFromNotification(item.dataset.type, item.dataset.ref);
        if (item.dataset.type === 'company_request_new' && window.ITTSCompanyReq) {
          const dd = $('notifDropdown'); if (dd) dd.style.display = 'none';
          window.ITTSCompanyReq.openFromNotification();
        }
        if (item.dataset.type === 'company_request_done' && item.dataset.ref && typeof openView === 'function' && allContacts.some(x => x.id === item.dataset.ref)) {
          const dd = $('notifDropdown'); if (dd) dd.style.display = 'none';
          openView(item.dataset.ref);
        }
        if (item.dataset.type === 'company_card_task' && window.ITTSCardTasks) {
          const dd = $('notifDropdown'); if (dd) dd.style.display = 'none';
          window.ITTSCardTasks.openFromNotification();
        }
        if (item.dataset.type === 'deal_task' && window.ITTSMaTasks) {
          const dd = $('notifDropdown'); if (dd) dd.style.display = 'none';
          window.ITTSMaTasks.openFromNotification();
        }
        if (item.dataset.type === 'deal_task_skipped' && window.ITTSMaTasks) {
          const dd = $('notifDropdown'); if (dd) dd.style.display = 'none';
          window.ITTSMaTasks.openItemsFromNotification();
        }
        if ((item.dataset.type === 'ma_reminder' || item.dataset.type === 'ma_not_renew') && window.ITTSMaTasks) {   // 深連結 #maitems
          const dd = $('notifDropdown'); if (dd) dd.style.display = 'none';
          window.ITTSMaTasks.openItemsFromNotification();
        }
        _notifGoByType(item.dataset.type, item.dataset.ref);   // 合約到期（儲存型）、Call-in、Lead、應收逾期：之前點了沒有任何導向
      }
    });
  });

  // 每則儲存型通知右側的「✕」：只清除這一則，不觸發列的導向（stopPropagation；這個監聽器在按鈕自己身上，比列的先跑）
  el.querySelectorAll('.nt-x').forEach(btn => {
    btn.addEventListener('click', (ev) => {
      ev.stopPropagation();
      _notifDeleteOne(btn.dataset.ntId, btn.closest('.notif-item'));
    });
  });
  // 合約提醒列的「開啟合約」「已處理」：同樣不觸發列的點擊（列的點擊也會導向＋標已讀）
  el.querySelectorAll('.nt-open').forEach(btn => {
    btn.addEventListener('click', (ev) => {
      ev.stopPropagation();
      const row = btn.closest('.notif-item');
      if (row) { markContractReminderRead(row.dataset.id); row.classList.remove('unread'); _updateBadgeFromDOM(); }
      openContractFromBell(btn.dataset.ntContractId, btn.dataset.ntContractType);
    });
  });
  el.querySelectorAll('.nt-done').forEach(btn => {
    btn.addEventListener('click', (ev) => {
      ev.stopPropagation();
      _contractReminderDone(btn.dataset.ntContractId, btn);
    });
  });

  // MA／License 群組（動態內容；要在上面綁完 .notif-item 的點擊之後才畫，否則會被當成一般通知去呼叫 /notifications/:id/read）
  if (maItems.length && window.ITTSMaRem) {
    window.ITTSMaRem.paintBell($('maRemBellHost'), maItems[0].items, {
      open: (x) => {
        const dd = $('notifDropdown'); if (dd) dd.style.display = 'none';
        if (window.ITTSMaTasks) window.ITTSMaTasks.openItemsFromNotification(x && x.itemId);
      },
      onRead: () => _updateBadgeFromDOM(),
    });
  }
}

// ════════════════════════════════════════════════════════
// ── 鈴鐺：清除／已處理／點擊導向（feat/bell-actions）────────
// 儲存型通知：每則 ✕＝DELETE /api/notifications/:id；頁首「清除已讀」＝DELETE /api/notifications/read（都只動自己的）。
// 動態合約到期提醒：沒有東西可刪，「已處理」＝POST /api/contract-reminders/:id/dismiss（伺服器記錄，鍵含迄日，續約改迄日會重新提醒）。
// 刻意不自動刪除已讀通知（避免誤刪歷史）。導向對照表：contract_* → 合約管理對應子頁＋開合約視窗；lead_assigned → 潛在客戶；receivable_overdue → 應收帳款。
// ════════════════════════════════════════════════════════
function _ntCloseDropdown() { const dd = $('notifDropdown'); if (dd) dd.style.display = 'none'; }
// 功能鍵檢查：權限清單尚未載入時一律放行（由伺服器端把關）；管理員在伺服器端本來就擁有全部功能
function _ntCan(feature) { const f = userPermissions && userPermissions.features; return !Array.isArray(f) || f.includes(feature); }
// 操作完成後元素已被移除，焦點會掉回 body；把焦點交給清單（tabindex=-1），鍵盤使用者不會失去位置
function _ntRestoreFocus() {
  const el = $('notifList');
  if (el && (!document.activeElement || document.activeElement === document.body)) { if (!el.hasAttribute('tabindex')) el.setAttribute('tabindex', '-1'); try { el.focus({ preventScroll: true }); } catch (_) { /* ignore */ } }
}
async function _ntErr(r, fallback) { try { const e = await r.json(); return (e && e.error) || fallback; } catch (_) { return fallback; } }

async function _notifDeleteOne(id, itemEl) {
  if (!id) return;
  try {
    const r = await fetch(`${API}/notifications/${encodeURIComponent(id)}`, { method: 'DELETE' });
    if (!r.ok && r.status !== 404) { showToast(await _ntErr(r, '無法清除這則通知')); return; }   // 404＝已被清除過（別的分頁），也算完成
  } catch (_) { showToast('無法清除這則通知（網路問題）'); return; }
  if (itemEl && itemEl.parentNode) itemEl.remove();
  _pollBundleEtag = null;   // server 狀態已改，強制取最新（badge、第 21 則以後的通知補上來）
  await pollNotifications();
  _ntRestoreFocus();
}

async function _notifClearRead() {
  let removed = 0;
  try {
    const r = await fetch(`${API}/notifications/read`, { method: 'DELETE' });
    if (!r.ok) { showToast(await _ntErr(r, '無法清除已讀通知')); return; }
    const j = await r.json().catch(() => ({}));
    removed = Number(j && j.removed) || 0;
  } catch (_) { showToast('無法清除已讀通知（網路問題）'); return; }
  showToast(removed ? `已清除 ${removed} 則已讀通知` : '沒有已讀的通知可清除');
  _pollBundleEtag = null;
  await pollNotifications();
  _ntRestoreFocus();
}

async function _contractReminderDone(contractId, btn) {
  if (!contractId) return;
  if (btn) btn.disabled = true;
  try {
    const r = await fetch(`${API}/contract-reminders/${encodeURIComponent(contractId)}/dismiss`, { method: 'POST' });
    // 404＝這筆提醒已經不存在（別處已處理、已續約或合約已刪除）：結果相同，重新取清單即可
    if (!r.ok && r.status !== 404) { showToast(await _ntErr(r, '無法標記為已處理')); if (btn) btn.disabled = false; return; }
  } catch (_) { showToast('無法標記為已處理（網路問題）'); if (btn) btn.disabled = false; return; }
  _pollBundleEtag = null;
  await pollNotifications();
  showToast('已處理：這份合約不再提醒（若修改合約迄日會重新提醒）');
  _ntRestoreFocus();
}

// 開啟合約：ref＝合約 id（動態提醒與新的儲存型通知都是 id；舊資料可能是合約編號，找不到 id 時退而比對編號）。
// 依合約實際 type 切到對應子頁（ERP_MA→erp-ma、SAP_MA→sap-ma、SERVICE_MA→service-ma；Service MA 頁沒啟用時退回 erp-ma），再開編輯視窗。
async function openContractFromBell(ref, hintType) {
  _ntCloseDropdown();
  if (!_ntCan('contractGroup')) { showToast('你沒有「合約管理」的檢視權限'); return false; }
  if (!ref) { showSection('erp-ma'); return true; }   // 舊通知沒有帶合約：至少切到合約清單
  let list = null;
  try { const r = await fetch(`${API}/contracts`); if (r.ok) { const j = await r.json(); if (Array.isArray(j)) list = j; } } catch (_) { /* 下面統一處理 */ }
  if (!list) { showToast('無法載入合約資料，請稍後再試'); return false; }
  const c = list.find(x => x.id === ref) || list.find(x => x.contractNo && x.contractNo === ref);
  if (!c) { showToast('此合約已刪除或你沒有檢視權限'); return false; }
  const ctype = c.type || hintType || 'ERP_MA';
  const section = ctype === 'SAP_MA' ? 'sap-ma' : (ctype === 'SERVICE_MA' && document.getElementById('serviceMaView') ? 'service-ma' : 'erp-ma');
  allContracts = list;   // openContractModal 從這份找資料；showSection 隨後的載入會換成同一份最新資料
  showSection(section);
  openContractModal(c.id, ctype);
  return true;
}

// 儲存型通知的導向對照（只做「切到區段」，不強制開特定項目）
const _NT_SECTION_BY_TYPE = {
  lead_assigned: { section: 'leads', feature: 'leads', label: '潛在客戶' },
  receivable_overdue: { section: 'receivables', feature: 'accountingGroup', label: '應收帳款' },
};
function _notifGoByType(type, ref) {
  if (type === 'contract_expiring' || type === 'contract_expiring_30' || type === 'contract_expiring_7' || type === 'contract_urgent' || type === 'contract_expired') {
    openContractFromBell(ref, '');
    return true;
  }
  const t = Object.prototype.hasOwnProperty.call(_NT_SECTION_BY_TYPE, type) ? _NT_SECTION_BY_TYPE[type] : null;
  if (!t) return false;
  _ntCloseDropdown();
  if (!_ntCan(t.feature)) { showToast(`你沒有「${t.label}」的檢視權限`); return true; }
  showSection(t.section);
  return true;
}

// 推播深連結 #contract:<id>（server notificationUrlFor 對合約到期類回傳）：格式 英數底線連字號 1–64；處理完立刻清掉 hash（避免重新整理又開一次）。
// 與 #quote: 的差別：未登入時不會暫存到 sessionStorage（deep-link.js 只管 #quote:，登入後落在首頁）。
function _handleContractDeepLink(hashArg) {
  const h = typeof hashArg === 'string' ? hashArg : (window.location.hash || '');
  const m = h.length <= 80 ? /^#contract:([A-Za-z0-9_-]{1,64})$/.exec(h) : null;
  if (!m) return false;
  try { history.replaceState(null, '', window.location.pathname + window.location.search); } catch (_) { /* 忽略 */ }
  openContractFromBell(m[1], '');
  return true;
}
window.addEventListener('hashchange', _handleContractDeepLink);

// 簽核相關通知 → 切到報價單頁並開啟該張（成本請求開「填成本」，其餘開「簽核面板」）
function openQuoteFromNotification(type, id) {
  const dd = $('notifDropdown'); if (dd) dd.style.display = 'none';
  showSection('quotations');
  setTimeout(() => {
    const fn = type === 'quote_cost_request' ? window.openQuoteCostFill : window.openQuoteApproval;
    if (typeof fn === 'function') fn(id); else showToast('請在「報價單管理」查看這張報價單');
  }, 700);
}

// 推播通知點擊 → 網址帶 #quote:<id>（server 的 notificationUrlFor）。頁面載入（initUser 結尾）與 hashchange 都處理；
// 處理完立刻清掉 hash，避免重新整理又開一次。伺服器端仍會對該張單做權限檢查。
// 參數：可傳入字串片段（initUser 用暫存的深層連結）；省略時讀網址（hashchange 監聽器會傳 event 物件，不是字串 → 一律當省略）。
// 格式驗證與 deep-link.js 共用（ITTSDeepLink.isValidHash：#quote:<英數底線連字號 1–64>[:cost]）；單據 id 目前全是 uuid，行為與舊的 uuid 專用正規式一致。
// deep-link.js 沒載入時退回舊的 uuid 正規式。
function _handleQuoteDeepLink(hashArg) {
  const h = typeof hashArg === 'string' ? hashArg : (window.location.hash || '');
  const valid = window.ITTSDeepLink ? window.ITTSDeepLink.isValidHash(h) : /^#quote:[0-9a-fA-F-]{8,64}(:cost)?$/.test(h);
  const m = valid ? /^#quote:([A-Za-z0-9_-]+)(:cost)?$/.exec(h) : null;
  if (!m) return false;
  try { history.replaceState(null, '', window.location.pathname + window.location.search); } catch (_) { /* 忽略 */ }
  openQuoteFromNotification(m[2] ? 'quote_cost_request' : 'quote_submitted', m[1]);
  return true;
}
window.addEventListener('hashchange', _handleQuoteDeepLink);

// 由 DOM 重算未讀 badge（用於 localStorage 已讀，不需打 server）
function _updateBadgeFromDOM() {
  const unreadCount = document.querySelectorAll('#notifList .notif-item.unread').length;
  const badge = $('notifBadge');
  if (unreadCount > 0) {
    badge.textContent = unreadCount > 9 ? '9+' : unreadCount;
    badge.style.display = '';
  } else {
    badge.style.display = 'none';
  }
}

$('notifReadAll').addEventListener('click', async () => {
  // 生日提醒全標已讀（localStorage）
  document.querySelectorAll('.notif-item[data-birthday="1"]').forEach(item => {
    markBirthdayReminderRead(item.dataset.id);
  });
  // 合約提醒全標已讀（localStorage）
  document.querySelectorAll('.notif-item[data-contract="1"]').forEach(item => {
    markContractReminderRead(item.dataset.id);
  });
  // MA／License 到期提醒全標已讀（localStorage，每日重置；沒有 maReminders 就什麼都不做）
  if (window.ITTSMaRem && _pollBundleCache && Array.isArray(_pollBundleCache.maReminders)) window.ITTSMaRem.markAllRead(_pollBundleCache.maReminders);
  await fetch(`${API}/notifications/read-all`, { method: 'PUT' });
  _pollBundleEtag = null; // server 狀態已改，強制下次取最新
  pollNotifications();
});

$('notifClearRead').addEventListener('click', _notifClearRead);

$('notifBellBtn').addEventListener('click', () => {
  const dd = $('notifDropdown');
  dd.style.display = dd.style.display === 'none' ? '' : 'none';
  if (dd.style.display !== 'none') pollNotifications();
});


document.addEventListener('click', e => {
  if (!$('notifBellWrap').contains(e.target)) $('notifDropdown').style.display = 'none';
});

// 通知輪詢：90 秒一次（合併端點 + ETag 304 → 大幅降低 Supabase egress）
// + 分頁隱藏時暫停，回到可見立即觸發一次
const NOTIF_POLL_INTERVAL = 90000;
function _startNotifPolling() {
  if (_notifPollTimer) return;
  _notifPollTimer = setInterval(pollNotifications, NOTIF_POLL_INTERVAL);
}
function _stopNotifPolling() {
  if (_notifPollTimer) { clearInterval(_notifPollTimer); _notifPollTimer = null; }
}
document.addEventListener('visibilitychange', () => {
  if (document.visibilityState === 'hidden') {
    _stopNotifPolling();
  } else {
    _startNotifPolling();
    pollNotifications(); // 切回前景立即拉一次（多半 304 → 幾乎零成本）
  }
});
if (document.visibilityState !== 'hidden') _startNotifPolling();
pollNotifications(); // 立即執行一次

// ════════════════════════════════════════════════════════
// ── 應收帳款管理 ──────────────────────────────────────────
// ════════════════════════════════════════════════════════
let allReceivables = [];
let currentRtab = 'all';

async function loadReceivablesView() {
  try {
    const r = await fetch(`${API}/receivables`);
    if (!r.ok) return;
    allReceivables = await r.json();
  } catch { showToast('無法載入帳款資料'); return; }
  if (allKeyAccounts.length === 0) { try { await loadKeyAccounts(); } catch {} }
  renderReceivables();
}

function overdueDays(dueDateStr) {
  if (!dueDateStr) return 0;
  const diff = Date.now() - new Date(dueDateStr).getTime();
  return Math.max(0, Math.floor(diff / 86400000));
}

function receivableStatus(item) {
  const balance = item.amount - (item.paidAmount || 0);
  if (balance <= 0) return 'paid';
  if (overdueDays(item.dueDate) > 0) return 'overdue';
  return 'pending';
}

function renderReceivables() {
  const today = new Date();
  const search = ($('receivableSearch') ? $('receivableSearch').value : '').toLowerCase();
  const list = allReceivables.filter(r => {
    const st = receivableStatus(r);
    if (currentRtab !== 'all' && st !== currentRtab) return false;
    if (search) {
      const hay = ((r.company || '') + ' ' + (r.invoiceNo || '') + ' ' + (r.contactName || '')).toLowerCase();
      if (!hay.includes(search)) return false;
    }
    return true;
  });

  // 摘要統計
  const totalAmt = allReceivables.reduce((s, r) => s + (r.amount - (r.paidAmount || 0)), 0);
  const overdueAmt = allReceivables.filter(r => receivableStatus(r) === 'overdue')
    .reduce((s, r) => s + (r.amount - (r.paidAmount || 0)), 0);
  $('receivablesSummary').innerHTML = `
    <div class="recv-stat"><span class="recv-stat-label">總應收餘額</span><span class="recv-stat-val">${totalAmt.toLocaleString()}</span></div>
    <div class="recv-stat overdue-stat"><span class="recv-stat-label">逾期金額</span><span class="recv-stat-val" style="color:#d32f2f">${overdueAmt.toLocaleString()}</span></div>
    <div class="recv-stat"><span class="recv-stat-label">逾期筆數</span><span class="recv-stat-val">${allReceivables.filter(r => receivableStatus(r) === 'overdue').length}</span></div>`;

  const STATUS_LABEL = { paid:'已收款', pending:'待收款', overdue:'逾期' };
  const STATUS_CLS   = { paid:'badge-paid', pending:'badge-pending', overdue:'badge-overdue' };
  $('receivablesTbody').innerHTML = list.map(r => {
    const st = receivableStatus(r);
    const days = overdueDays(r.dueDate);
    const balance = r.amount - (r.paidAmount || 0);
    return `<tr>
      <td>${kaCompanyMark(r.company)}${escapeHtml(r.company || '-')}</td>
      <td>${escapeHtml(r.contactName || '-')}</td>
      <td>${escapeHtml(r.invoiceNo || '-')}</td>
      <td>${escapeHtml(r.invoiceDate || '-')}</td>
      <td>${escapeHtml(r.dueDate || '-')}</td>
      <td>${st === 'overdue' ? `<span style="color:#d32f2f;font-weight:700">${days} 天</span>` : '-'}</td>
      <td>${r.amount.toLocaleString()} ${escapeHtml(r.currency || 'NTD')}</td>
      <td>${balance.toLocaleString()} ${escapeHtml(r.currency || 'NTD')}</td>
      <td><span class="recv-badge ${STATUS_CLS[st]}">${STATUS_LABEL[st]}</span></td>
      <td>
        <button class="btn btn-sm" onclick="openEditReceivable('${r.id}')">編輯</button>
        <button class="btn btn-sm btn-danger" onclick="deleteReceivable('${r.id}')">刪除</button>
      </td>
    </tr>`;
  }).join('') || `<tr><td colspan="10" style="text-align:center;color:#bbb;padding:32px">暫無資料</td></tr>`;
}

// Tab 切換
document.querySelectorAll('[data-rtab]').forEach(btn => {
  btn.addEventListener('click', function() {
    document.querySelectorAll('[data-rtab]').forEach(b => b.classList.remove('active'));
    this.classList.add('active');
    currentRtab = this.dataset.rtab;
    renderReceivables();
  });
});

// 應收帳款搜尋
const _receivableSearchEl = $('receivableSearch');
if (_receivableSearchEl) _receivableSearchEl.addEventListener('input', renderReceivables);

// 新增帳款
$('addReceivableBtn').addEventListener('click', () => openReceivableModal());

function openReceivableModal(id) {
  const item = id ? allReceivables.find(r => r.id === id) : null;
  $('receivableId').value = id || '';
  $('receivableModalTitle').textContent = id ? '編輯帳款' : '新增帳款';
  $('rCompany').value   = item ? item.company : '';
  $('rContact').value   = item ? item.contactName : '';
  $('rInvoiceNo').value = item ? item.invoiceNo : '';
  $('rCurrency').value  = item ? (item.currency || 'NTD') : 'NTD';
  $('rInvoiceDate').value = item ? item.invoiceDate : '';
  $('rDueDate').value   = item ? item.dueDate : '';
  $('rAmount').value    = item ? item.amount : '';
  $('rPaidAmount').value= item ? (item.paidAmount || 0) : 0;
  $('rNote').value      = item ? (item.note || '') : '';
  $('receivableModalOverlay').style.display = 'flex';
}
function openEditReceivable(id) { openReceivableModal(id); }
$('receivableModalClose').addEventListener('click', () => $('receivableModalOverlay').style.display = 'none');
$('receivableModalCancel').addEventListener('click', () => $('receivableModalOverlay').style.display = 'none');

$('receivableModalSave').addEventListener('click', async () => {
  const id = $('receivableId').value;
  const payload = {
    company:     $('rCompany').value.trim(),
    contactName: $('rContact').value.trim(),
    invoiceNo:   $('rInvoiceNo').value.trim(),
    currency:    $('rCurrency').value,
    invoiceDate: $('rInvoiceDate').value,
    dueDate:     $('rDueDate').value,
    amount:      parseFloat($('rAmount').value) || 0,
    paidAmount:  parseFloat($('rPaidAmount').value) || 0,
    note:        $('rNote').value.trim()
  };
  if (!payload.company) { showToast('請填入公司名稱'); return; }
  if (!payload.amount)  { showToast('請填入應收金額'); return; }
  try {
    const r = await fetch(`${API}/receivables${id ? '/'+id : ''}`, {
      method: id ? 'PUT' : 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(payload)
    });
    if (!r.ok) { showToast('儲存失敗'); return; }
    showToast(id ? '✅ 帳款已更新' : '✅ 帳款已新增');
    $('receivableModalOverlay').style.display = 'none';
    loadReceivablesView();
  } catch { showToast('操作失敗'); }
});

async function deleteReceivable(id) {
  if (!confirm('確定刪除此帳款？')) return;
  await fetch(`${API}/receivables/${id}`, { method: 'DELETE' });
  showToast('✅ 已刪除');
  loadReceivablesView();
}

// ════════════════════════════════════════════════════════
// ── 責任業務名單移轉 ──────────────────────────────────────
// ════════════════════════════════════════════════════════
let transferViewLoaded = false;

async function loadTransferView() {
  if (!transferViewLoaded) {
    await populateTransferOwnerSelects();
    $('appTransferFromOwner').addEventListener('change', loadAppTransferFrom);
    $('appTransferToOwner').addEventListener('change', () => { loadAppTransferTo(); updateAppTransferUI(); });
    $('appTransferSelectAll').addEventListener('click', () => {
      const cbs = document.querySelectorAll('#appTransferFromList .transfer-cb');
      const allChecked = [...cbs].every(c => c.checked);
      cbs.forEach(cb => {
        cb.checked = !allChecked;
        cb.closest('.transfer-item').classList.toggle('selected', !allChecked);
      });
      $('appTransferSelectAll').textContent = allChecked ? '全選' : '全消';
      updateAppTransferUI();
    });
    $('appTransferConfirmBtn').addEventListener('click', doAppTransfer);
    transferViewLoaded = true;
  }
}

async function populateTransferOwnerSelects() {
  try {
    // 用 /api/usermap（requireAuth，回傳「可視範圍內業務」）→ 主管也可用；且不含客戶池 _pool。
    const r = await fetch(`${API}/usermap`);
    if (!r.ok) return;
    const map = await r.json();
    const entries = Object.entries(map)
      .filter(([un]) => un !== '_pool')
      .sort((a, b) => String(a[1]).localeCompare(String(b[1]), 'zh-TW'));
    // 來源下拉可加「客戶池」供 admin/主管把未分配客戶指派給業務（後端 _pool 已放行）
    const canPool = ['admin','manager1','manager2'].includes(window._myRole);
    ['appTransferFromOwner','appTransferToOwner'].forEach(id => {
      const sel = $(id);
      sel.innerHTML = '<option value="">-- 選取業務人員 --</option>';
      if (id === 'appTransferFromOwner' && canPool) {
        const po = document.createElement('option');
        po.value = '_pool';
        po.textContent = '📋 客戶池（未分配客戶）';
        sel.appendChild(po);
      }
      entries.forEach(([un, name]) => {
        const o = document.createElement('option');
        o.value = un;
        o.textContent = name || un;
        sel.appendChild(o);
      });
    });
  } catch {}
}

// 將聯絡人列表依公司分組，回傳 [{company, contacts:[]}] 陣列
function groupContactsByCompany(contacts) {
  const map = new Map();
  contacts.forEach(c => {
    const key = (c.company || '').trim() || '__no_company__';
    if (!map.has(key)) map.set(key, { company: key === '__no_company__' ? '' : key, contacts: [] });
    map.get(key).contacts.push(c);
  });
  // 有公司名稱的先排，再依名稱排序；無公司的放最後
  return [...map.values()].sort((a, b) => {
    if (!a.company && b.company) return 1;
    if (a.company && !b.company) return -1;
    return a.company.localeCompare(b.company, 'zh-TW');
  });
}

function renderAppTransferList(contacts, listId, checkable) {
  const el = $(listId);
  if (!contacts.length) {
    el.innerHTML = '<div class="transfer-item-empty">此業務目前無客戶資料</div>';
    return;
  }

  const groups = groupContactsByCompany(contacts);

  el.innerHTML = groups.map(g => {
    const companyLabel = g.company || '（無公司）';
    const names = g.contacts.map(c => escapeHtml(c.name || '？')).join('、');
    const ids = g.contacts.map(c => c.id).join(',');
    return `
    <div class="transfer-item transfer-company-item" data-ids="${escapeHtml(ids)}">
      ${checkable ? `<input type="checkbox" class="transfer-cb" data-ids="${escapeHtml(ids)}">` : ''}
      <div class="transfer-item-content">
        <div class="transfer-item-name">${escapeHtml(companyLabel)}</div>
        <div class="transfer-item-company">${g.contacts.length} 位聯絡人：${names}</div>
      </div>
    </div>`;
  }).join('');

  if (checkable) {
    el.querySelectorAll('.transfer-item').forEach(item => {
      item.addEventListener('click', e => {
        if (e.target.type === 'checkbox') return;
        const cb = item.querySelector('.transfer-cb');
        cb.checked = !cb.checked;
        item.classList.toggle('selected', cb.checked);
        updateAppTransferUI();
      });
      item.querySelector('.transfer-cb').addEventListener('change', function() {
        item.classList.toggle('selected', this.checked);
        updateAppTransferUI();
      });
    });
  }
}

function updateAppTransferUI() {
  const checked = document.querySelectorAll('#appTransferFromList .transfer-cb:checked');
  const totalContacts = [...checked].reduce((sum, cb) => sum + cb.dataset.ids.split(',').length, 0);
  $('appTransferSelectedCount').textContent = checked.length ? `已選 ${checked.length} 家公司（${totalContacts} 位聯絡人）` : '';
  $('appTransferConfirmBtn').disabled = !(checked.length > 0 && $('appTransferToOwner').value);
}

async function loadAppTransferFrom() {
  const owner = $('appTransferFromOwner').value;
  if (!owner) { $('appTransferFromList').innerHTML = '<div class="transfer-item-empty">請先選擇來源業務人員</div>'; return; }
  try {
    const r = await fetch(`${API}/contacts-by-owner?owner=${encodeURIComponent(owner)}`);
    const contacts = await r.json();
    const companyCount = new Set(contacts.map(c => c.company || '__')).size;
    $('appTransferFromCount').textContent = `${companyCount} 家公司・${contacts.length} 位聯絡人`;
    renderAppTransferList(contacts, 'appTransferFromList', true);
    updateAppTransferUI();
  } catch { showToast('載入失敗'); }
}

async function loadAppTransferTo() {
  const owner = $('appTransferToOwner').value;
  if (!owner) { $('appTransferToList').innerHTML = '<div class="transfer-item-empty">請先選擇目標業務人員</div>'; return; }
  try {
    const r = await fetch(`${API}/contacts-by-owner?owner=${encodeURIComponent(owner)}`);
    const contacts = await r.json();
    const companyCount = new Set(contacts.map(c => c.company || '__')).size;
    $('appTransferToCount').textContent = `${companyCount} 家公司・${contacts.length} 位聯絡人`;
    renderAppTransferList(contacts, 'appTransferToList', false);
  } catch {}
}

async function doAppTransfer() {
  const fromOwner = $('appTransferFromOwner').value;
  const toOwner   = $('appTransferToOwner').value;
  const checked   = [...document.querySelectorAll('#appTransferFromList .transfer-cb:checked')];
  if (!fromOwner || !toOwner || !checked.length) return;

  // 展開所有選中公司的聯絡人 ID
  const contactIds = checked.flatMap(cb => cb.dataset.ids.split(',').filter(Boolean));
  $('appTransferConfirmBtn').disabled = true;
  $('appTransferConfirmBtn').textContent = '移轉中...';

  try {
    const r = await fetch(`${API}/transfer-contacts`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ fromOwner, toOwner, contactIds })
    });
    const result = await r.json();
    const box = $('appTransferResultBox');
    box.style.display = 'block';
    if (result.success) {
      box.className = 'transfer-result success';
      box.innerHTML = `✅ 移轉完成！共移轉 <strong>${result.contactCount}</strong> 位客戶，
        拜訪記錄 <strong>${result.visitCount}</strong> 筆、
        商機 <strong>${result.oppCount}</strong> 筆、
        應收帳款 <strong>${result.recvCount}</strong> 筆`;
      showToast(`✅ 成功移轉 ${result.contactCount} 位客戶`);
      await loadAppTransferFrom();
      await loadAppTransferTo();
    } else {
      box.className = 'transfer-result error';
      box.innerHTML = `❌ 移轉失敗：${escapeHtml(result.error || '未知錯誤')}`;
    }
  } catch { showToast('移轉失敗，請重試'); }
  finally {
    $('appTransferConfirmBtn').disabled = false;
    $('appTransferConfirmBtn').textContent = '確認移轉';
    updateAppTransferUI();
  }
}

// ── AI 名片拍照辨識（業務用）─────────────────────────────
(function setupOcrCard() {
  const btn    = $('ocrCardBtn');
  const input  = $('ocrCardInput');
  const status = $('ocrCardStatus');
  if (!btn || !input) return;

  // 點按鈕 → 開啟相機或檔案選取
  btn.addEventListener('click', () => input.click());

  input.addEventListener('change', async () => {
    const file = input.files[0];
    if (!file) return;
    input.value = '';   // 允許重複選同一張

    // 前端壓縮到 1200px
    const compressed = await compressCardImage(file, 1200);

    btn.disabled = true;
    status.textContent = '🤖 AI 辨識中，請稍候…';

    try {
      const fd = new FormData();
      fd.append('card', compressed, 'card.jpg');
      const r = await fetch(`${API}/ai/ocr-card`, { method: 'POST', body: fd });
      const data = await r.json();

      if (!r.ok) {
        status.textContent = '❌ ' + (data.error || 'AI 辨識失敗，請重試');
        return;
      }

      const c = data.contact || {};
      // 填入表單欄位
      const fill = (id, val) => { const el = $(id); if (el && val) el.value = val; };
      fill('name',    c.name);
      fill('nameEn',  c.nameEn);
      fill('company', c.company);
      fill('title',   c.title);
      fill('phone',   c.phone);
      fill('mobile',  c.mobile);
      fill('ext',     c.ext);
      fill('email',   c.email);
      fill('address', c.address);
      mailingSyncUi();
      fill('website', c.website);
      fill('taxId',   c.taxId);
      if ($('isForeignChk')) $('isForeignChk').checked = false;
      syncForeignField();

      // 若有統編，觸發自動查詢
      if (c.taxId && c.taxId.length === 8) {
        $('taxId').dispatchEvent(new Event('input', { bubbles: true }));
      }
      // 若有產業，設定
      if (c.industry) {
        const indEl = $('industry');
        if (indEl) { indEl.value = c.industry; indEl.dataset.manual = 'true'; }
      }

      status.textContent = '✅ 辨識完成，請確認並補充資料後儲存';
      status.style.color = '#1e8e3e';
    } catch {
      status.textContent = '❌ 網路錯誤，請稍後再試';
    } finally {
      btn.disabled = false;
    }
  });

  // 壓縮圖片（Canvas resize）
  function compressCardImage(file, maxPx) {
    return new Promise(resolve => {
      const img = new Image();
      const url = URL.createObjectURL(file);
      img.onload = () => {
        URL.revokeObjectURL(url);
        let { width: w, height: h } = img;
        if (w > maxPx || h > maxPx) {
          if (w > h) { h = Math.round(h * maxPx / w); w = maxPx; }
          else       { w = Math.round(w * maxPx / h); h = maxPx; }
        }
        const canvas = document.createElement('canvas');
        canvas.width = w; canvas.height = h;
        canvas.getContext('2d').drawImage(img, 0, 0, w, h);
        canvas.toBlob(blob => resolve(new File([blob], 'card.jpg', { type: 'image/jpeg' })), 'image/jpeg', 0.88);
      };
      img.onerror = () => resolve(file);
      img.src = url;
    });
  }
})();

// ── AI 功能 ───────────────────────────────────────────────

// 拜訪記錄 AI 建議
const _visitAiBtn = $v('visitAiBtn');
if (_visitAiBtn) {
  _visitAiBtn.addEventListener('click', async () => {
    const topic       = $v('visitTopic').value.trim();
    const content     = $v('visitContent').value.trim();
    const visitType   = $v('visitType').value;
    const contactId   = $v('visitContactId').value;
    const contact     = allContacts.find(c => c.id === contactId);
    const contactName = contact?.name || '';
    const company     = contact?.company || '';

    if (!content && !topic) { showToast('請先填寫拜訪主題或內容再使用 AI 建議'); return; }

    _visitAiBtn.disabled = true;
    _visitAiBtn.textContent = '✨ 分析中…';
    $v('visitAiTakeaways').style.display = 'none';

    try {
      const r = await fetch(`${API}/ai/visit-suggest`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ topic, content, visitType, contactName, company })
      });
      const data = await r.json();
      if (!r.ok) {
        if (data.error === 'AI_NOT_CONFIGURED') showToast('⚠️ 未設定 GEMINI_API_KEY，請聯絡管理員');
        else showToast('AI 分析失敗：' + (data.error || '請重試'));
        return;
      }
      // 填入下一步建議（若空白則自動填入）
      if (data.nextAction && !$v('visitNextAction').value.trim()) {
        $v('visitNextAction').value = data.nextAction;
      }
      // 顯示關鍵重點
      if (data.keyTakeaways && data.keyTakeaways.length) {
        const taDiv = $v('visitAiTakeaways');
        taDiv.innerHTML = '<strong>🤖 AI 關鍵重點：</strong><ul style="margin:4px 0 0 16px;padding:0">' +
          data.keyTakeaways.map(t => `<li>${escapeHtml(t)}</li>`).join('') + '</ul>';
        if (data.nextAction) {
          taDiv.innerHTML += `<div style="margin-top:6px"><strong>💡 建議下一步：</strong>${escapeHtml(data.nextAction)}</div>`;
        }
        taDiv.style.display = '';
      }
    } catch { showToast('網路錯誤，請稍後再試'); }
    finally {
      _visitAiBtn.disabled = false;
      _visitAiBtn.textContent = '✨ AI 建議';
    }
  });
}

// ── Feature 1b：生成跟進信件草稿 ────────────────────────
const _visitEmailBtn = $v('visitEmailBtn');
if (_visitEmailBtn) {
  _visitEmailBtn.addEventListener('click', async () => {
    const topic   = $v('visitTopic').value.trim();
    const content = $v('visitContent').value.trim();
    if (!content && !topic) { showToast('請先填寫拜訪主題或會談內容再生成信件'); return; }

    const contactId = $v('visitContactId').value;
    const contact   = allContacts.find(c => c.id === contactId);

    _visitEmailBtn.disabled = true;
    _visitEmailBtn.textContent = '✉️ 產生中…';
    $v('visitEmailDraft').style.display = 'none';

    try {
      const r = await fetch(`${API}/ai/follow-up-email`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          contactName: contact?.name  || '',
          company:     contact?.company || '',
          title:       contact?.title  || '',
          visitType:   $v('visitType').value,
          topic,
          content,
          nextAction:  $v('visitNextAction').value.trim()
        })
      });
      const data = await r.json();
      if (!r.ok) {
        if (data.error === 'AI_NOT_CONFIGURED') showToast('⚠️ 未設定 GEMINI_API_KEY，請聯絡管理員');
        else showToast('AI 生成失敗：' + (data.error || '請重試'));
        return;
      }
      $v('visitEmailSubject').textContent = data.subject || '';
      $v('visitEmailBody').innerText      = data.body || '';
      $v('visitEmailDraft').style.display = '';
      // 捲動到草稿框
      $v('visitEmailDraft').scrollIntoView({ behavior: 'smooth', block: 'nearest' });
    } catch { showToast('網路錯誤，請稍後再試'); }
    finally {
      _visitEmailBtn.disabled = false;
      _visitEmailBtn.textContent = '✉️ 生成跟進信件';
    }
  });

  // 複製全文
  $v('visitEmailCopyBtn').addEventListener('click', () => {
    const subject = $v('visitEmailSubject').textContent.trim();
    const body    = $v('visitEmailBody').innerText.trim();
    const text    = `主旨：${subject}\n\n${body}`;
    navigator.clipboard.writeText(text)
      .then(() => showToast('已複製到剪貼簿', 'success'))
      .catch(() => showToast('複製失敗，請手動選取'));
  });

  // 開啟郵件程式（mailto）
  $v('visitEmailMailtoBtn').addEventListener('click', () => {
    const contactId = $v('visitContactId').value;
    const contact   = allContacts.find(c => c.id === contactId);
    const toEmail   = contact?.email || '';
    const subject   = encodeURIComponent($v('visitEmailSubject').textContent.trim());
    const body      = encodeURIComponent($v('visitEmailBody').innerText.trim());
    window.location.href = `mailto:${toEmail}?subject=${subject}&body=${body}`;
  });
}

// 商機贏率預測
const _oppWinRateBtn = $('oppWinRateBtn');
if (_oppWinRateBtn) {
  _oppWinRateBtn.addEventListener('click', async () => {
    const oppId = $('oppEditId').value;
    if (!oppId) return;

    _oppWinRateBtn.disabled = true;
    _oppWinRateBtn.textContent = '🤖 預測中…';

    try {
      const r = await fetch(`${API}/ai/opp-win-rate`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ oppId })
      });
      const data = await r.json();
      if (!r.ok) {
        if (data.error === 'AI_NOT_CONFIGURED') showToast('⚠️ 未設定 GEMINI_API_KEY，請聯絡管理員');
        else showToast('AI 分析失敗：' + (data.error || '請重試'));
        return;
      }
      // 顯示贏率面板
      const panel = $('oppWinRatePanel');
      if (panel) {
        $('oppWinRateValue').textContent = (data.winRate ?? '--') + '%';
        $('oppWinRateReasoning').textContent = data.reasoning || '';

        const f = data.factors || {};
        const factorsEl = $('oppWinRateFactors');
        if (factorsEl) {
          factorsEl.textContent = [
            f.stage    ? `階段：${f.stage}`       : '',
            f.activity ? `活躍度：${f.activity}` : '',
            f.timeline ? `時程：${f.timeline}`   : '',
            f.amount   ? `金額：${f.amount}`     : ''
          ].filter(Boolean).join('　');
        }
        panel.style.display = '';
        // 同步更新記憶體中的商機（快取）
        const oInMem = allOpportunities.find(x => x.id === oppId);
        if (oInMem) {
          oInMem.aiWinRate   = data.winRate;
          oInMem.aiWinRateAt = new Date().toISOString();
        }
      }
    } catch { showToast('網路錯誤，請稍後再試'); }
    finally {
      _oppWinRateBtn.disabled = false;
      _oppWinRateBtn.textContent = '🤖 預測贏率';
    }
  });
}

// 聯絡人 AI 摘要 —— tab 切換顯示快取、按鈕重新生成
(function setupContactAiTab() {
  // tab 切換時載入快取摘要
  const tabBtn = document.querySelector('[data-tab="tab-ai"]');
  if (!tabBtn) return;

  tabBtn.addEventListener('click', () => {
    const contactId = $('contactId').value;
    if (!contactId) return;
    const c = allContacts.find(x => x.id === contactId);
    if (!c) return;
    _renderAiSummary(c);
  });

  // 生成按鈕
  const genBtn = $('aiSummaryBtn');
  if (genBtn) {
    genBtn.addEventListener('click', async () => {
      const contactId = $('contactId').value;
      if (!contactId) return;

      genBtn.disabled = true;
      genBtn.textContent = '🤖 分析中…';
      $('aiSummaryStatus').textContent = '正在呼叫 AI，請稍候（約 5–15 秒）…';

      try {
        const r = await fetch(`${API}/ai/contact-summary`, {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ contactId })
        });
        const data = await r.json();
        if (!r.ok) {
          if (data.error === 'AI_NOT_CONFIGURED') {
            $('aiSummaryStatus').textContent = '⚠️ 未設定 GEMINI_API_KEY，請聯絡管理員';
          } else {
            $('aiSummaryStatus').textContent = '❌ ' + (data.error || 'AI 分析失敗，請重試');
          }
          return;
        }
        // 更新記憶體快取
        const c = allContacts.find(x => x.id === contactId);
        if (c) {
          c.aiSummary       = data.summary;
          c.aiSummaryHealth = data.health;
          c.aiSummaryAt     = new Date().toISOString();
          _renderAiSummary(c);
        }
        $('aiSummaryStatus').textContent = '';
      } catch {
        $('aiSummaryStatus').textContent = '❌ 網路錯誤，請稍後再試';
      } finally {
        genBtn.disabled = false;
        genBtn.textContent = '🤖 生成客戶輪廓摘要';
      }
    });
  }
})();

function _renderAiSummary(c) {
  const healthEl = $('aiSummaryHealth');
  const textEl   = $('aiSummaryText');
  const metaEl   = $('aiSummaryMeta');

  if (c.aiSummary) {
    textEl.textContent = c.aiSummary;
    if (metaEl && c.aiSummaryAt) {
      const d = new Date(c.aiSummaryAt);
      metaEl.textContent = `上次分析：${d.toLocaleDateString('zh-TW')} ${d.toLocaleTimeString('zh-TW', { hour: '2-digit', minute: '2-digit' })}`;
    }
    if (healthEl) {
      const hMap = { '良好': { bg: '#e8f5e9', color: '#1e8e3e', text: '✅ 關係良好' },
                     '普通': { bg: '#fff8e1', color: '#f9a825', text: '⚠️ 關係普通' },
                     '需關注': { bg: '#fce4ec', color: '#c62828', text: '🔴 需要關注' } };
      const h = hMap[c.aiSummaryHealth] || { bg: '#f5f5f5', color: '#666', text: c.aiSummaryHealth || '' };
      healthEl.style.background = h.bg;
      healthEl.style.color      = h.color;
      healthEl.textContent      = h.text;
      healthEl.style.display    = h.text ? 'inline-block' : 'none';
    }
  } else {
    textEl.textContent = '尚未生成摘要，點擊下方按鈕開始分析';
    if (healthEl) { healthEl.textContent = ''; healthEl.style.display = 'none'; }
    if (metaEl)   metaEl.textContent = '';
  }
}

// openModal 時控制 AI tab 顯示（僅編輯現有聯絡人時顯示）
// 利用 MutationObserver 監聽 modalOverlay class 變化
(function patchOpenModalForAiTab() {
  const tabAiBtn = document.getElementById('tabAiBtn');
  if (!tabAiBtn) return;
  const mo = new MutationObserver(() => {
    const isOpen = document.getElementById('modalOverlay').classList.contains('open');
    if (isOpen) {
      const hasId = !!document.getElementById('contactId').value;
      tabAiBtn.style.display = hasId ? 'inline-block' : 'none';
      if (!hasId) {
        // 若當前在 tab-ai，切回 tab-card
        if (!document.getElementById('tab-ai').classList.contains('hidden')) {
          document.querySelectorAll('.tab-btn').forEach(b => b.classList.remove('active'));
          document.querySelectorAll('.tab-content').forEach(c => c.classList.add('hidden'));
          document.querySelector('[data-tab="tab-card"]').classList.add('active');
          document.getElementById('tab-card').classList.remove('hidden');
        }
      }
    }
  });
  mo.observe(document.getElementById('modalOverlay'), { attributes: true, attributeFilter: ['class'] });
})();

// ════════════════════════════════════════════════════════
//  管理儀表板（Executive Dashboard）
// ════════════════════════════════════════════════════════
let execCurrentTab = 'conversion';
let execYear = new Date().getFullYear();
let execOwnerFilter = '';
let execData = { conversion: null, trend: null, product: null };

async function loadExecDash() {
  // 確保 KA 已載入
  if (allKeyAccounts.length === 0) { try { await loadKeyAccounts(); } catch {} }
  // 初始化年份選單
  const yrSel = $('execYearSel');
  if (!yrSel.options.length) {
    const cy = new Date().getFullYear();
    for (let y = cy + 1; y >= cy - 3; y--) {
      const o = document.createElement('option');
      o.value = y; o.textContent = y + ' 年';
      if (y === cy) o.selected = true;
      yrSel.appendChild(o);
    }
    yrSel.addEventListener('change', () => { execYear = parseInt(yrSel.value); loadExecDash(); });

    // Tab 切換
    document.querySelectorAll('.exec-tab-btn').forEach(btn => {
      btn.addEventListener('click', () => {
        document.querySelectorAll('.exec-tab-btn').forEach(b => b.classList.remove('active'));
        btn.classList.add('active');
        execCurrentTab = btn.dataset.tab;
        ['conversion','trend','product','buComparison'].forEach(t => {
          const key = t.charAt(0).toUpperCase() + t.slice(1);
          const el = $('execTab' + key);
          if (el) el.style.display = t === execCurrentTab ? '' : 'none';
        });
        renderExecCurrentTab();
      });
    });
  }

  // 拉取資料（三個 API 並行）
  const qs = `year=${execYear}${execOwnerFilter ? '&owner=' + execOwnerFilter : ''}`;
  const trendQs = execOwnerFilter ? `?owner=${execOwnerFilter}` : '';

  const [conv, trend, prod, buComp] = await Promise.all([
    fetch(`${API}/exec/conversion?${qs}`).then(r => r.json()).catch(() => null),
    fetch(`${API}/exec/trend${trendQs}`).then(r => r.json()).catch(() => []),
    fetch(`${API}/exec/product-analysis?${qs}`).then(r => r.json()).catch(() => []),
    fetch(`${API}/exec/bu-comparison?${qs}`).then(r => r.json()).catch(() => null),
  ]);
  execData = { conversion: conv, trend: trend || [], product: prod || [], buComparison: buComp };

  // 業務篩選器（主管才顯示）
  const ownerWrap = $('execOwnerWrap');
  if (conv && conv.ownerOptions && conv.ownerOptions.length > 0) {
    ownerWrap.style.display = 'flex';
    const sel = $('execOwnerSel');
    const curVal = sel.value;
    sel.innerHTML = '<option value="">全部業務</option>';
    conv.ownerOptions.forEach(u => {
      const o = document.createElement('option');
      o.value = u.username; o.textContent = u.displayName;
      if (u.username === curVal) o.selected = true;
      sel.appendChild(o);
    });
    if (!sel._bound) {
      sel._bound = true;
      sel.addEventListener('change', () => { execOwnerFilter = sel.value; loadExecDash(); });
    }
  } else {
    ownerWrap.style.display = 'none';
  }

  renderExecCurrentTab();
}

function renderExecCurrentTab() {
  if (execCurrentTab === 'conversion')   renderExecConversion(execData.conversion);
  else if (execCurrentTab === 'trend')   renderExecTrend(execData.trend);
  else if (execCurrentTab === 'product') renderExecProduct(execData.product);
  else if (execCurrentTab === 'buComparison') renderExecBuComparison(execData.buComparison);
}

// ── BU 績效對比 ──────────────────────────────────────────
function renderExecBuComparison(d) {
  const el = $('execTabBuComparison');
  if (!el) return;
  if (!d || !d.bus) { el.innerHTML = '<div class="exec-empty">載入中…</div>'; return; }
  const fmt  = (n) => Number(Math.round(n) || 0).toLocaleString('zh-TW');
  const maxAmt = Math.max(...d.bus.map(b => b.target || b.achieved || 1), 1);

  const rows = d.bus.map(b => {
    const pct = b.pct !== null ? b.pct : 0;
    const barColor = pct >= 90 ? '#1e8e3e' : pct >= 60 ? '#e37400' : '#c5221f';
    const barW = Math.min(100, Math.round((b.achieved / maxAmt) * 100));
    const tgtW = Math.min(100, Math.round((b.target  / maxAmt) * 100));
    return `
      <tr>
        <td style="font-weight:700;font-size:15px;width:60px">${escapeHtml(b.bu)}</td>
        <td style="width:240px">
          <div style="position:relative;height:18px;background:#eef0f3;border-radius:4px;overflow:hidden">
            <div style="position:absolute;height:100%;width:${tgtW}%;background:#d0d5e0;border-radius:4px"></div>
            <div style="position:absolute;height:100%;width:${barW}%;background:${barColor};border-radius:4px;opacity:.85"></div>
          </div>
        </td>
        <td style="text-align:right">${fmt(b.achieved)} K</td>
        <td style="text-align:right;color:#999">${b.target ? fmt(b.target) + ' K' : '—'}</td>
        <td style="text-align:center">
          <b style="color:${barColor}">${b.pct !== null ? b.pct + '%' : '—'}</b>
        </td>
        <td style="text-align:center">${b.wonCount}</td>
        <td style="text-align:center">${b.oppCount}</td>
        <td style="text-align:right;color:#1a73e8">${fmt(b.pipeline)} K</td>
      </tr>`;
  }).join('');

  el.innerHTML = `
    <div style="padding:8px 0 16px;font-size:13px;color:#666">
      ${d.year} 年度各 BU 業績對比（藍色=實際達成，灰色=目標）
    </div>
    <div class="table-wrap">
      <table class="data-table">
        <thead><tr>
          <th>BU</th><th style="min-width:200px">達成進度</th>
          <th style="text-align:right">已達成</th>
          <th style="text-align:right">目標</th>
          <th style="text-align:center">達成率</th>
          <th style="text-align:center">成交件</th>
          <th style="text-align:center">在手商機</th>
          <th style="text-align:right">Pipeline</th>
        </tr></thead>
        <tbody>${rows}</tbody>
      </table>
    </div>`;
}

// ── 轉換率漏斗 ──────────────────────────────────────────
function renderExecConversion(d) {
  const el = $('execTabConversion');
  if (!d) { el.innerHTML = '<div class="exec-empty">載入中…</div>'; return; }

  const STAGE_INFO = {
    C: { label: 'C｜Pipeline', color: '#1a73e8', bg: '#e8f0fe' },
    B: { label: 'B｜Upside',   color: '#e37400', bg: '#fef3e2' },
    A: { label: 'A｜Commit',   color: '#c5221f', bg: '#fce8e6' },
    Won: { label: '🏆 Won',    color: '#1e8e3e', bg: '#e6f4ea' },
  };
  const stages = ['C','B','A','Won'];

  // 摘要卡
  const wrCard = (label, val, sub) => `
    <div class="exec-kpi-card">
      <div class="exec-kpi-label">${label}</div>
      <div class="exec-kpi-val">${val ?? '—'}</div>
      ${sub ? `<div class="exec-kpi-sub">${sub}</div>` : ''}
    </div>`;

  const winRateColor = d.winRate === null ? '#888' : d.winRate >= 60 ? '#1e8e3e' : d.winRate >= 40 ? '#e37400' : '#c5221f';
  const summaryHtml = `
    <div class="exec-kpi-row">
      ${wrCard('整體 Win Rate', d.winRate !== null ? `<span style="color:${winRateColor}">${d.winRate}%</span>` : '—',
        `成交 ${d.totalWon} / 已關閉 ${d.totalClosed}`)}
      ${wrCard('平均成交週期', d.avgCycleDays !== null ? `${d.avgCycleDays} 天` : '—', '從建立到成交')}
      ${wrCard('本年成交件數', d.totalWon, `流失 ${d.totalLost} 件`)}
    </div>`;

  // 漏斗視覺（每個 stage box + 轉換箭頭）
  let funnelHtml = '<div class="exec-funnel">';
  stages.forEach((s, i) => {
    const info = STAGE_INFO[s];
    const count = d.stageCounts[s] || 0;
    funnelHtml += `
      <div class="exec-funnel-stage">
        <div class="exec-funnel-box" style="border-color:${info.color};background:${info.bg}">
          <div class="exec-funnel-box-label" style="color:${info.color}">${info.label}</div>
          <div class="exec-funnel-box-count" style="color:${info.color}">${count}</div>
          <div class="exec-funnel-box-unit">件在手</div>
        </div>
      </div>`;
    if (i < stages.length - 1) {
      const trans = d.stages[i];
      const rateStr = trans && trans.rate !== null ? `${trans.rate}%` : '—';
      const daysStr = trans && trans.avgDays !== null ? `avg ${trans.avgDays}d` : '';
      funnelHtml += `
        <div class="exec-funnel-arrow">
          <div class="exec-funnel-rate">${rateStr}</div>
          <div class="exec-funnel-arrow-line">→</div>
          <div class="exec-funnel-days">${daysStr}</div>
        </div>`;
    }
  });
  funnelHtml += '</div>';

  // 轉換率詳細表格
  const tableRows = (d.stages || []).map(s => `
    <tr>
      <td>${s.from} → ${s.to}</td>
      <td style="text-align:right">${s.total || 0}</td>
      <td style="text-align:right">${s.count || 0}</td>
      <td style="text-align:right">
        <span class="exec-rate-badge" style="background:${s.rate >= 60 ? '#e6f4ea' : s.rate >= 40 ? '#fef3e2' : '#fce8e6'};color:${s.rate >= 60 ? '#1e8e3e' : s.rate >= 40 ? '#e37400' : '#c5221f'}">
          ${s.rate !== null ? s.rate + '%' : '—'}
        </span>
      </td>
      <td style="text-align:right">${s.avgDays !== null ? s.avgDays + ' 天' : '—'}</td>
    </tr>`).join('');

  el.innerHTML = summaryHtml + funnelHtml + `
    <div class="exec-section-title">📋 階段轉換明細</div>
    <div class="view-stat-card stage-conv-wrap" style="overflow-x:auto;border-radius:10px;margin-top:8px">
      <table style="width:100%;border-collapse:collapse;font-size:13px">
        <thead>
          <tr class="stage-conv-thead">
            <th style="padding:10px 16px;text-align:left;font-weight:600">轉換路徑</th>
            <th style="padding:10px 16px;text-align:right;font-weight:600">進入數</th>
            <th style="padding:10px 16px;text-align:right;font-weight:600">晉升數</th>
            <th style="padding:10px 16px;text-align:right;font-weight:600">轉換率</th>
            <th style="padding:10px 16px;text-align:right;font-weight:600">平均停留</th>
          </tr>
        </thead>
        <tbody>${tableRows}</tbody>
      </table>
    </div>`;
}

// ── 月度業績趨勢 ─────────────────────────────────────────
function renderExecTrend(data) {
  const el = $('execTabTrend');
  if (!data || !data.length) { el.innerHTML = '<div class="exec-empty">暫無資料</div>'; return; }

  const cy = new Date().getFullYear();
  const maxAmt = Math.max(...data.map(d => d.amount), 1);
  const W = 700, H = 220, PAD_L = 56, PAD_B = 38, PAD_T = 20, PAD_R = 16;
  const chartW = W - PAD_L - PAD_R;
  const chartH = H - PAD_B - PAD_T;
  const barW = Math.max(4, Math.floor(chartW / data.length) - 3);

  // Y axis gridlines
  const yTicks = 4;
  let gridLines = '', yLabels = '';
  for (let i = 0; i <= yTicks; i++) {
    const y = PAD_T + chartH - (i / yTicks) * chartH;
    const val = Math.round(maxAmt * i / yTicks);
    gridLines += `<line x1="${PAD_L}" y1="${y}" x2="${W - PAD_R}" y2="${y}" stroke="#eee" stroke-width="1"/>`;
    yLabels += `<text x="${PAD_L - 6}" y="${y + 4}" font-size="10" fill="#aaa" text-anchor="end">${val}</text>`;
  }

  // Bars
  let bars = '', xLabels = '', tooltipData = [];
  data.forEach((d, i) => {
    const x = PAD_L + i * (chartW / data.length) + (chartW / data.length - barW) / 2;
    const barH = d.amount > 0 ? Math.max(2, (d.amount / maxAmt) * chartH) : 0;
    const y = PAD_T + chartH - barH;
    const isThisYear = d.month && d.month.startsWith(String(cy));
    const fill = isThisYear ? '#1a73e8' : '#c5d9f5';
    bars += `<rect x="${x.toFixed(1)}" y="${y.toFixed(1)}" width="${barW}" height="${barH.toFixed(1)}"
      rx="2" fill="${fill}" data-i="${i}" class="exec-bar">
      <title>${d.month}：${d.amount.toLocaleString()} K（${d.count} 件）</title>
    </rect>`;
    // X axis: show label every 3 months
    if (i % 3 === 0) {
      const lx = x + barW / 2;
      xLabels += `<text x="${lx.toFixed(1)}" y="${H - 6}" font-size="10" fill="#888" text-anchor="middle">${d.month.slice(0, 7)}</text>`;
    }
    tooltipData.push(d);
  });

  // Legend
  const legend = `
    <div class="exec-trend-legend">
      <span class="exec-legend-dot" style="background:#1a73e8"></span><span>${cy} 年</span>
      <span class="exec-legend-dot" style="background:#c5d9f5"></span><span>${cy - 1} 年</span>
    </div>`;

  // Total / summary
  const thisYearData = data.filter(d => d.month.startsWith(String(cy)));
  const totalAmt = thisYearData.reduce((s, d) => s + d.amount, 0);
  const totalCnt = thisYearData.reduce((s, d) => s + d.count, 0);
  const prevYearData = data.filter(d => d.month.startsWith(String(cy - 1)));
  const prevAmt = prevYearData.reduce((s, d) => s + d.amount, 0);
  const growth = prevAmt > 0 ? ((totalAmt - prevAmt) / prevAmt * 100).toFixed(1) : null;
  const growthStr = growth !== null
    ? `<span style="color:${parseFloat(growth) >= 0 ? '#1e8e3e' : '#c5221f'}">${parseFloat(growth) >= 0 ? '▲' : '▼'} ${Math.abs(growth)}%</span> vs 去年`
    : '';

  const kpis = `
    <div class="exec-kpi-row" style="margin-bottom:16px">
      <div class="exec-kpi-card">
        <div class="exec-kpi-label">${cy} 年 YTD 成交</div>
        <div class="exec-kpi-val">${totalAmt.toLocaleString()} K</div>
        <div class="exec-kpi-sub">${totalCnt} 件 ${growthStr}</div>
      </div>
      <div class="exec-kpi-card">
        <div class="exec-kpi-label">${cy - 1} 年全年成交</div>
        <div class="exec-kpi-val">${prevAmt.toLocaleString()} K</div>
        <div class="exec-kpi-sub">${prevYearData.reduce((s,d)=>s+d.count,0)} 件</div>
      </div>
    </div>`;

  el.innerHTML = kpis + legend + `
    <div class="exec-chart-wrap">
      <svg viewBox="0 0 ${W} ${H}" style="width:100%;max-width:${W}px;display:block">
        ${gridLines}${yLabels}
        <line x1="${PAD_L}" y1="${PAD_T}" x2="${PAD_L}" y2="${PAD_T + chartH}" stroke="#ddd" stroke-width="1"/>
        <line x1="${PAD_L}" y1="${PAD_T + chartH}" x2="${W - PAD_R}" y2="${PAD_T + chartH}" stroke="#ddd" stroke-width="1"/>
        ${bars}${xLabels}
      </svg>
    </div>`;
}

// ════════════════════════════════════════════════════════
//  行銷管理：行銷活動 & Lead
// ════════════════════════════════════════════════════════

const CAMPAIGN_TYPE_LABEL = { seminar:'研討會', webinar:'Webinar', digital:'數位廣告', exhibition:'展覽', other:'其他' };
const CAMPAIGN_STATUS_LABEL = { planned:'計畫中', active:'進行中', completed:'已完成', cancelled:'已取消' };
const CAMPAIGN_STATUS_COLOR = { planned:'#1a73e8', active:'#1e8e3e', completed:'#888', cancelled:'#c5221f' };
const LEAD_STATUS_LABEL = { new:'🆕 新進', assigned:'📋 已指派', contacted:'📞 已聯繫', converted:'✅ 已轉商機', disqualified:'❌ 不合格' };
const LEAD_STATUS_COLOR = { new:'#1a73e8', assigned:'#e37400', contacted:'#9c27b0', converted:'#1e8e3e', disqualified:'#888' };

let allCampaigns = [];
let allLeads     = [];
let salesUserList = []; // { username, displayName }

async function fetchSalesUsers() {
  if (salesUserList.length) return;
  try {
    const r = await fetch('/api/admin/users');
    if (!r.ok) return;
    const users = await r.json();
    salesUserList = users.filter(u => u.role === 'user' && u.active !== false)
      .map(u => ({ username: u.username, displayName: u.displayName || u.username }));
  } catch {}
}

// ── Lead Badge（業務看被分配的未處理 Lead）───────────────
async function refreshLeadsBadge() {
  try {
    const r = await fetch(`${API}/leads`);
    if (!r.ok) return;
    const leads = await r.json();
    const pending = leads.filter(l => l.status === 'assigned').length;
    const badge = $('leadsBadge');
    if (badge) {
      badge.textContent = pending;
      badge.style.display = pending > 0 ? '' : 'none';
    }
  } catch {}
}

// ════════════════════════════════════════════════════════
//  主管首頁（Manager Home）
// ════════════════════════════════════════════════════════
let mgrYear = new Date().getFullYear();
let mgrOwnerFilter = '';
let mgrAgingOwnerFilter = '';
const _mgrCharts = { gauge: null, aging: null, topCust: null };

async function loadManagerHome() {
  // 確保 KA 已載入（topCust 圖表、commit 區公司名 ⭐ 用）
  if (allKeyAccounts.length === 0) { try { await loadKeyAccounts(); } catch {} }
  // 初始化年份選單與事件（只綁一次）
  const yrSel = $('mgrYearSel');
  if (!yrSel.options.length) {
    const cy = new Date().getFullYear();
    for (let y = cy + 1; y >= cy - 3; y--) {
      const o = document.createElement('option');
      o.value = y; o.textContent = y + ' 年';
      if (y === cy) o.selected = true;
      yrSel.appendChild(o);
    }
    yrSel.addEventListener('change', () => { mgrYear = parseInt(yrSel.value); loadManagerHome(); });
    $('mgrRefreshBtn').addEventListener('click', () => loadManagerHome());
  }

  const qs = `year=${mgrYear}${mgrOwnerFilter ? '&owner=' + mgrOwnerFilter : ''}${mgrAgingOwnerFilter ? '&agingOwner=' + mgrAgingOwnerFilter : ''}`;
  let d;
  try {
    const r = await fetch(`${API}/manager-home?${qs}`);
    if (!r.ok) {
      const err = await r.json().catch(() => ({}));
      showToast(err.error || '載入主管首頁失敗', 'error');
      return;
    }
    d = await r.json();
  } catch (e) {
    showToast('網路錯誤：' + e.message, 'error');
    return;
  }

  // 全域業務篩選器
  const ownerWrap = $('mgrOwnerWrap');
  if (d.ownerOptions && d.ownerOptions.length > 1) {
    ownerWrap.style.display = 'flex';
    const sel = $('mgrOwnerSel');
    const cur = sel.value;
    sel.innerHTML = '<option value="">全公司</option>';
    d.ownerOptions.forEach(u => {
      const o = document.createElement('option');
      o.value = u.username; o.textContent = u.displayName;
      if (u.username === cur) o.selected = true;
      sel.appendChild(o);
    });
    if (!sel._bound) {
      sel._bound = true;
      sel.addEventListener('change', () => { mgrOwnerFilter = sel.value; loadManagerHome(); });
    }
  } else {
    ownerWrap.style.display = 'none';
  }

  // Aging 專屬業務篩選器
  const agingOwnerWrap = $('agingOwnerWrap');
  if (d.ownerOptions && d.ownerOptions.length > 1) {
    agingOwnerWrap.style.display = 'flex';
    const agingSel = $('agingOwnerSel');
    const agingCur = agingSel.value;
    agingSel.innerHTML = '<option value="">全部</option>';
    d.ownerOptions.forEach(u => {
      const o = document.createElement('option');
      o.value = u.username; o.textContent = u.displayName;
      if (u.username === agingCur) o.selected = true;
      agingSel.appendChild(o);
    });
    if (!agingSel._bound) {
      agingSel._bound = true;
      agingSel.addEventListener('change', () => { mgrAgingOwnerFilter = agingSel.value; loadManagerHome(); });
    }
  } else {
    agingOwnerWrap.style.display = 'none';
  }

  renderMgrGauge(d.achievement);
  renderMgrGap(d.gapAnalysis, d.achievement);
  renderMgrCommit(d.thisMonthCommit);
  _revealIn(document.querySelectorAll('#managerHomeView .mgr-card'));
  renderMgrAging(d.aging);
  renderMgrTopCust(d.topCustomers);
  if (window.GlassMgr) window.GlassMgr.update(d);   // 玻璃主管首頁摘要（glass-dash.js；沒開玻璃時 no-op）
}

// ── Gap 分析（年底預測）──────────────────────────────────
function renderMgrGap(gap, achievement) {
  const el = $('mgrGapBanner');
  if (!el) return;
  if (!gap || achievement.target <= 0) { el.style.display = 'none'; return; }
  const fmt = (n) => Number(Math.round(n) || 0).toLocaleString('zh-TW');
  const isAhead = gap.gap <= 0;
  const gapAbs  = Math.abs(gap.gap);
  const color   = gap.forecastPct >= 90 ? '#1e8e3e' : gap.forecastPct >= 60 ? '#e37400' : '#c5221f';
  el.style.display = '';
  el.style.background = isAhead ? '#e6f4ea' : '#fff3e0';
  el.style.borderLeft = `4px solid ${color}`;
  el.innerHTML = `
    <span style="font-size:20px">${isAhead ? '🎯' : '📈'}</span>
    <span style="flex:1">
      <b>年底預測達成：${fmt(gap.yearEndForecast)} K</b>（目標達成率 ${gap.forecastPct}%）
      ${isAhead
        ? `<span style="color:#1e8e3e;margin-left:8px">超前目標 ${fmt(gapAbs)} K ✅</span>`
        : `<span style="color:#e37400;margin-left:8px">距目標尚差 ${fmt(gapAbs)} K</span>`}
    </span>
    <span style="font-size:12px;color:#999">目前進度 ${gap.dayProgress}%</span>`;
}

// ── 1. 業績達成度：成交 / 認列 雙條進度 ───────────────────
function renderMgrGauge(a) {
  const el = $('mgrDualBars');
  if (!el) return;
  const fmt = (n) => Number(n || 0).toLocaleString('zh-TW');
  const target = a.target || 0;
  // 向下相容：舊回應只有 achieved/pct（＝成交）；新回應有 won / recognized
  const won = a.won || { achieved: a.achieved || 0, pct: a.pct };
  const rec = a.recognized || { achieved: 0, pct: target > 0 ? 0 : null };

  if (target <= 0) {
    el.innerHTML = `<div class="mgr-dual-empty" style="text-align:center;color:#9ca3af;font-size:15px;padding:24px 8px">
      尚未設定目標<br><span style="font-size:14px">本年成交 ${fmt(won.achieved)} K（無目標可比對）</span></div>`;
    return;
  }

  // 顏色：>=90 綠 / 60-89 橘 / <60 紅
  const barColor = (pct) => pct === null ? '#bbb' : pct >= 90 ? '#1e8e3e' : pct >= 60 ? '#e37400' : '#c5221f';
  const row = (label, sub, achieved, pct, hint) => {
    const color = barColor(pct);
    const w = pct === null ? 0 : Math.min(pct, 100);
    return `
      <div style="margin:6px 0 20px">
        <div style="display:flex;justify-content:space-between;align-items:baseline;margin-bottom:8px">
          <span style="font-size:18px;font-weight:700;color:#1a2d52">${label}
            <span style="font-size:13px;font-weight:500;color:#9ca3af">（${hint}）</span></span>
          <span class="mgr-pct" data-pct="${pct === null ? '' : pct}" style="font-size:30px;font-weight:800;color:${color};line-height:1">${pct === null ? '—' : '0%'}</span>
        </div>
        <div style="height:18px;background:#eef0f3;border-radius:9px;overflow:hidden">
          <div class="mgr-bar" data-w="${w}" style="height:100%;width:0%;background:${color};border-radius:9px;transition:width .8s var(--ease-out)"></div>
        </div>
        <div style="font-size:15px;color:#6b7280;margin-top:7px">
          ${sub} <b style="color:#374151">${fmt(achieved)}</b> K / 目標 <b style="color:#374151">${fmt(target)}</b> K</div>
      </div>`;
  };

  el.innerHTML =
    row('成交達成率', 'Won', won.achieved, won.pct, '業務成交進度') +
    row('認列達成率', '認列', rec.achieved, rec.pct, '財務認列進度');
  // 達成率 % count-up、長條從 0 填（只加動畫，不碰色）
  el.querySelectorAll('.mgr-pct').forEach(s => {
    const p = parseFloat(s.dataset.pct);
    if (!isNaN(p)) _countUp(s, p, { suffix: '%' });
  });
  requestAnimationFrame(() => el.querySelectorAll('.mgr-bar').forEach(b => { b.style.width = (b.dataset.w || 0) + '%'; }));
}

// ── 2. 本月可望成交 ─────────────────────────────────────
function renderMgrCommit(c) {
  const fmt = (n) => Number(n || 0).toLocaleString('zh-TW');
  const block = (label, color, group, hint) => {
    const items = group.items.slice(0, 4).map(o => `
      <div class="mgr-commit-item">
        <span class="mgr-commit-stage" style="background:${color}">${escapeHtml(o.stage)}</span>
        <span class="mgr-commit-co">${kaCompanyMark(o.company)}${escapeHtml(o.company || '—')}</span>
        <span class="mgr-commit-prod">${escapeHtml(o.product || '')}</span>
        <span class="mgr-commit-amt">${fmt(o.amount)}K</span>
      </div>`).join('');
    const more = group.items.length > 4 ? `<div class="mgr-commit-more">…還有 ${group.items.length - 4} 案</div>` : '';
    return `
      <div class="mgr-commit-block" style="border-left-color:${color}">
        <div class="mgr-commit-head">
          <span class="mgr-commit-label">${label}</span>
          <span class="mgr-commit-stat">${group.count} 案 · <b>${fmt(group.amount)}K</b></span>
        </div>
        <div class="mgr-commit-hint">${hint}</div>
        ${items || '<div class="mgr-commit-empty">本月無此類案件</div>'}
        ${more}
      </div>`;
  };
  $('mgrCommitContent').innerHTML =
    block('✅ 確定可成交', '#1e8e3e', c.confirmed, 'A 階段且推進中（建立 ≤60 天）') +
    block('⚠️ 風險案件',   '#c5221f', c.atRisk,    'A/B 階段但建立 >60 天，需介入') +
    block('❓ 變數較大',   '#e37400', c.uncertain, 'B 階段，需推進至 A 才有把握');
}

// ── 3. 商機 Aging（堆疊長條圖） ─────────────────────────
function renderMgrAging(a) {
  const bucketColors = {
    '0-7':   '#34a853',
    '8-30':  '#7cb342',
    '31-60': '#fbbc04',
    '61-90': '#fb8c00',
    '90+':   '#ea4335',
  };
  const datasets = a.buckets.map(b => ({
    label: b + ' 天',
    data: a.stages.map(s => a.data[s][b]),
    backgroundColor: bucketColors[b],
    borderWidth: 0,
    stack: 'stack-aging',
  }));
  const ctx = $('mgrAgingChart').getContext('2d');
  if (_mgrCharts.aging) _mgrCharts.aging.destroy();
  _mgrCharts.aging = new Chart(ctx, {
    type: 'bar',
    data: { labels: a.stages.map(s => ({ A:'A｜Commit', B:'B｜Upside', C:'C｜Pipeline', D:'D｜Idle' }[s] || s + ' 階段')), datasets },
    options: {
      responsive: true, maintainAspectRatio: false,
      indexAxis: 'y',
      scales: {
        x: { stacked: true, title: { display: true, text: '案件數' } },
        y: { stacked: true }
      },
      plugins: {
        legend: { position: 'bottom' },
        tooltip: {
          callbacks: {
            label: (c) => `${c.dataset.label}：${c.parsed.x} 件`,
            afterBody: (tooltipItems) => {
              const c = tooltipItems[0];
              if (!c) return [];
              const stage = a.stages[c.dataIndex];
              const bucket = a.buckets[c.datasetIndex];
              const list = ((a.items || {})[stage] || {})[bucket] || [];
              if (!list.length) return [];
              const lines = list.slice(0, 8).map(i => `  • ${i.company}${i.product ? '｜' + i.product : ''}`);
              if (list.length > 8) lines.push(`  … 還有 ${list.length - 8} 件`);
              return lines;
            }
          }
        }
      }
    }
  });
  $('mgrAgingHint').innerHTML = a.stalledCount > 0
    ? `<span style="color:#c5221f;font-weight:600">⚠️ 共 ${a.stalledCount} 案在 C/B/A 階段停滯超過 60 天，建議優先檢視</span>`
    : `<span style="color:#1e8e3e">✅ 各階段案件健康，無顯著停滯</span>`;
}

// ── 4. 客戶 TOP 10（橫條圖） ───────────────────────────
function renderMgrTopCust(list) {
  const ctx = $('mgrTopCustChart').getContext('2d');
  if (_mgrCharts.topCust) _mgrCharts.topCust.destroy();
  if (!list || list.length === 0) {
    ctx.clearRect(0, 0, ctx.canvas.width, ctx.canvas.height);
    return;
  }
  const labels = list.map(c => {
    const star = isKeyAccount(c.company) ? '⭐ ' : '';
    const name = c.company.length > 20 ? c.company.slice(0, 20) + '…' : c.company;
    return star + name;
  });
  _mgrCharts.topCust = new Chart(ctx, {
    type: 'bar',
    data: {
      labels,
      datasets: [
        { label: '已成交（Won）', data: list.map(c => c.won),    backgroundColor: '#1e8e3e', stack: 's' },
        { label: '在手商機',       data: list.map(c => c.active), backgroundColor: '#1a73e8', stack: 's' },
      ]
    },
    options: {
      responsive: true, maintainAspectRatio: false,
      indexAxis: 'y',
      scales: {
        x: { stacked: true, title: { display: true, text: '金額（K）' } },
        y: { stacked: true }
      },
      plugins: {
        legend: { position: 'bottom' },
        tooltip: {
          callbacks: {
            label: (c) => `${c.dataset.label}：${Number(c.parsed.x).toLocaleString('zh-TW')} K`,
            footer: (items) => {
              const idx = items[0].dataIndex;
              return `共 ${list[idx].count} 件商機`;
            }
          }
        }
      }
    }
  });
}

// ════════════════════════════════════════════════════════
//  行銷活動
// ════════════════════════════════════════════════════════

async function loadCampaignsView() {
  try {
    const r = await fetch(`${API}/campaigns`);
    allCampaigns = r.ok ? await r.json() : [];
  } catch { allCampaigns = []; }
  renderCampaignCards();

  // 新增按鈕（行銷 / manager / admin 才顯示）
  const addBtn = $('addCampaignBtn');
  const role = userPermissions.role;
  if (addBtn) {
    addBtn.style.display = role === 'marketing' ? '' : 'none';
    addBtn.onclick = () => openCampaignModal(null);
  }
  // 篩選
  ['campaignTypeFilter','campaignStatusFilter'].forEach(id => {
    const el = $(id); if (el) { el.onchange = renderCampaignCards; }
  });
}

function renderCampaignCards() {
  const container = $('campaignCards');
  if (!container) return;
  const typeF   = $('campaignTypeFilter')?.value   || '';
  const statusF = $('campaignStatusFilter')?.value || '';
  let list = allCampaigns.filter(c =>
    (!typeF   || c.type   === typeF) &&
    (!statusF || c.status === statusF)
  );
  if (!list.length) {
    container.innerHTML = '<div class="empty-msg" style="grid-column:1/-1;padding:48px;text-align:center">尚無行銷活動，點「新增活動」開始建立</div>';
    return;
  }
  const role = userPermissions.role;
  const canEdit = role === 'marketing';
  container.innerHTML = list.map(c => {
    const pct = c.targetCount > 0 ? Math.min(100, Math.round(c.leadCount / c.targetCount * 100)) : 0;
    const typeLabel   = CAMPAIGN_TYPE_LABEL[c.type]     || c.type    || '—';
    const statusLabel = CAMPAIGN_STATUS_LABEL[c.status] || c.status  || '—';
    const statusColor = CAMPAIGN_STATUS_COLOR[c.status] || '#888';
    const convRate    = c.leadCount > 0 ? Math.round(c.convertedCount / c.leadCount * 100) : 0;
    return `
      <div class="campaign-card" data-id="${c.id}">
        <div class="campaign-card-header">
          <span class="campaign-type-badge">${escapeHtml(typeLabel)}</span>
          <span class="campaign-status-badge" style="color:${statusColor};background:${statusColor}18">${escapeHtml(statusLabel)}</span>
        </div>
        <div class="campaign-card-name">${escapeHtml(c.name)}</div>
        <div class="campaign-card-date">${escapeHtml(c.startDate || '')}${c.endDate && c.endDate !== c.startDate ? ' ～ ' + escapeHtml(c.endDate) : ''}</div>
        ${c.description ? `<div class="campaign-card-desc">${escapeHtml(c.description)}</div>` : ''}
        <div class="campaign-card-stats">
          <div class="campaign-stat">
            <div class="campaign-stat-val">${c.leadCount}</div>
            <div class="campaign-stat-lbl">Lead 數</div>
          </div>
          <div class="campaign-stat">
            <div class="campaign-stat-val" style="color:#1e8e3e">${c.convertedCount}</div>
            <div class="campaign-stat-lbl">已轉商機</div>
          </div>
          <div class="campaign-stat">
            <div class="campaign-stat-val">${c.leadCount > 0 ? convRate + '%' : '—'}</div>
            <div class="campaign-stat-lbl">轉換率</div>
          </div>
          ${c.budget ? `<div class="campaign-stat"><div class="campaign-stat-val">$${escapeHtml(c.budget)}K</div><div class="campaign-stat-lbl">預算</div></div>` : ''}
        </div>
        ${c.targetCount > 0 ? `
          <div style="margin-top:10px">
            <div style="display:flex;justify-content:space-between;font-size:11px;color:#888;margin-bottom:4px">
              <span>Lead 進度</span><span>${c.leadCount} / ${c.targetCount}</span>
            </div>
            <div style="height:6px;background:#eee;border-radius:3px;overflow:hidden">
              <div style="width:${pct}%;height:100%;background:#1a73e8;border-radius:3px;transition:width .3s"></div>
            </div>
          </div>` : ''}
        <div class="campaign-card-actions">
          <button class="btn btn-sm btn-secondary" onclick="showSection('leads');filterLeadsByCampaign('${c.id}')">查看 Lead</button>
          ${canEdit ? `<button class="btn btn-sm btn-secondary" onclick="openCampaignModal('${c.id}')">編輯</button>` : ''}
        </div>
      </div>`;
  }).join('');
}

function filterLeadsByCampaign(campaignId) {
  const sel = $('leadCampaignFilter');
  if (sel) { sel.value = campaignId; renderLeadsTable(); }
}

function openCampaignModal(id) {
  const c = id ? allCampaigns.find(x => x.id === id) : null;
  $('campaignModalId').value   = c?.id   || '';
  $('campaignModalTitle').textContent = c ? '編輯行銷活動' : '新增行銷活動';
  $('campaignModalName').value   = c?.name        || '';
  $('campaignModalType').value   = c?.type        || 'seminar';
  $('campaignModalStatus').value = c?.status      || 'planned';
  $('campaignModalStart').value  = c?.startDate   || '';
  $('campaignModalEnd').value    = c?.endDate     || '';
  $('campaignModalTarget').value = c?.targetCount || '';
  $('campaignModalBudget').value = c?.budget      || '';
  $('campaignModalDesc').value   = c?.description || '';
  $('campaignModalOverlay').classList.add('open');
  setTimeout(() => $('campaignModalName').focus(), 60);
}
function closeCampaignModal() { $('campaignModalOverlay').classList.remove('open'); }

$('campaignModalSaveBtn').addEventListener('click', async () => {
  const name = $('campaignModalName').value.trim();
  if (!name) { showToast('請填入活動名稱'); return;  }
  const id = $('campaignModalId').value;
  const payload = {
    name,
    type:        $('campaignModalType').value,
    status:      $('campaignModalStatus').value,
    startDate:   $('campaignModalStart').value,
    endDate:     $('campaignModalEnd').value,
    targetCount: parseInt($('campaignModalTarget').value) || 0,
    budget:      parseFloat($('campaignModalBudget').value) || 0,
    description: $('campaignModalDesc').value.trim(),
  };
  try {
    const r = await fetch(`${API}/campaigns${id ? '/' + id : ''}`, {
      method: id ? 'PUT' : 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(payload)
    });
    if (!r.ok) { const e = await r.json().catch(()=>({})); showToast('❌ ' + (e.error||r.status)); return; }
    showToast(id ? '活動已更新' : '活動已建立');
    closeCampaignModal();
    await loadCampaignsView();
  } catch (e) { showToast('❌ 網路錯誤'); }
});

// ════════════════════════════════════════════════════════
//  Lead 管理
// ════════════════════════════════════════════════════════

async function loadLeadsView() {
  await fetchSalesUsers();
  try {
    const [lr, cr] = await Promise.all([
      fetch(`${API}/leads`),
      fetch(`${API}/campaigns`)
    ]);
    allLeads     = lr.ok ? await lr.json() : [];
    allCampaigns = cr.ok ? await cr.json() : allCampaigns;
  } catch { allLeads = []; }

  // 活動篩選下拉
  const campSel = $('leadCampaignFilter');
  if (campSel) {
    const curVal = campSel.value;
    campSel.innerHTML = '<option value="">全部活動</option>';
    allCampaigns.forEach(c => {
      const o = document.createElement('option');
      o.value = c.id; o.textContent = c.name;
      if (c.id === curVal) o.selected = true;
      campSel.appendChild(o);
    });
    campSel.onchange = renderLeadsTable;
  }

  // Lead Modal 活動下拉也更新
  const leadCampSel = $('leadModalCampaign');
  if (leadCampSel) {
    leadCampSel.innerHTML = '<option value="">-- 無活動 --</option>';
    allCampaigns.forEach(c => {
      const o = document.createElement('option');
      o.value = c.id; o.textContent = c.name;
      leadCampSel.appendChild(o);
    });
  }

  // 新增/搜尋事件
  const addBtn = $('addLeadBtn');
  const role = userPermissions.role;
  if (addBtn) {
    addBtn.style.display = role === 'marketing' ? '' : 'none';
    addBtn.onclick = () => openLeadModal(null);
  }
  const srch = $('leadSearch');
  if (srch) srch.oninput = renderLeadsTable;
  const statusF = $('leadStatusFilter');
  if (statusF) statusF.onchange = renderLeadsTable;

  renderLeadsTable();
}

function renderLeadsTable() {
  const role     = userPermissions.role;
  const canManage = ['manager1','manager2','admin'].includes(role);
  const srch     = ($('leadSearch')?.value || '').toLowerCase();
  const statusF  = $('leadStatusFilter')?.value || '';
  const campF    = $('leadCampaignFilter')?.value || '';

  let list = allLeads.filter(l =>
    (!statusF || l.status === statusF) &&
    (!campF   || l.campaignId === campF) &&
    (!srch    || (l.company||'').toLowerCase().includes(srch) || (l.contactName||'').toLowerCase().includes(srch))
  );

  const tbody = $('leadsTbody');
  if (!tbody) return;
  if (!list.length) {
    tbody.innerHTML = '<tr><td colspan="8" class="empty-msg" style="text-align:center;padding:32px">暫無 Lead 資料</td></tr>';
    return;
  }

  tbody.innerHTML = list.map(l => {
    const statusLabel = LEAD_STATUS_LABEL[l.status] || l.status;
    const statusColor = LEAD_STATUS_COLOR[l.status] || '#888';
    const assignedName = l.assignedTo
      ? (salesUserList.find(u => u.username === l.assignedTo)?.displayName || l.assignedTo)
      : '—';
    const actions = canManage ? buildLeadActions(l) : '';
    return `<tr>
      <td style="font-weight:500">${escapeHtml(l.company || '—')}</td>
      <td>${escapeHtml(l.contactName || '—')}</td>
      <td style="color:#888;font-size:12px">${escapeHtml(l.title || '—')}</td>
      <td style="font-size:12px;color:#555">${escapeHtml(l.campaignName || '—')}</td>
      <td><span class="lead-status-badge" style="color:${statusColor};background:${statusColor}18">${escapeHtml(statusLabel)}</span></td>
      <td style="font-size:12px">${escapeHtml(assignedName)}</td>
      <td style="font-size:12px;color:#aaa">${(l.createdAt||'').slice(0,10)}</td>
      <td style="white-space:nowrap">${actions}</td>
    </tr>`;
  }).join('');
}

function buildLeadActions(l) {
  const btns = [];
  btns.push(`<button class="btn btn-xs btn-secondary" onclick="openLeadModal('${l.id}')">編輯</button>`);
  if (l.status !== 'converted' && l.status !== 'disqualified') {
    btns.push(`<button class="btn btn-xs btn-primary" onclick="openAssignLeadModal('${l.id}')">指派</button>`);
    btns.push(`<button class="btn btn-xs" style="background:#1e8e3e;color:#fff" onclick="openConvertLeadModal('${l.id}')">轉商機</button>`);
    btns.push(`<button class="btn btn-xs btn-secondary" onclick="disqualifyLead('${l.id}')">不合格</button>`);
  }
  return btns.join(' ');
}

function openLeadModal(id) {
  const l = id ? allLeads.find(x => x.id === id) : null;
  $('leadModalId').value         = l?.id          || '';
  $('leadModalHeading').textContent = l ? '編輯 Lead' : '新增 Lead';
  $('leadModalCompany').value    = l?.company     || '';
  $('leadModalContact').value    = l?.contactName || '';
  $('leadModalJobTitle').value   = l?.title       || '';
  $('leadModalPhone').value      = l?.phone       || '';
  $('leadModalEmail').value      = l?.email       || '';
  $('leadModalInterest').value   = l?.interest    || '';
  $('leadModalNote').value       = l?.note        || '';
  const campSel = $('leadModalCampaign');
  if (campSel) campSel.value = l?.campaignId || '';
  $('leadModalOverlay').classList.add('open');
  setTimeout(() => $('leadModalCompany').focus(), 60);
}
function closeLeadModal() { $('leadModalOverlay').classList.remove('open'); }

$('leadModalSaveBtn').addEventListener('click', async () => {
  const company = $('leadModalCompany').value.trim();
  if (!company) { showToast('請填入公司名稱'); return; }
  const id = $('leadModalId').value;
  const campSel = $('leadModalCampaign');
  const campId  = campSel?.value || '';
  const campName = campId ? (allCampaigns.find(c => c.id === campId)?.name || '') : '';
  const payload = {
    company,
    contactName:  $('leadModalContact').value.trim(),
    title:        ($('leadModalJobTitle')?.value || '').trim(),
    phone:        $('leadModalPhone').value.trim(),
    email:        $('leadModalEmail').value.trim(),
    interest:     $('leadModalInterest').value.trim(),
    note:         $('leadModalNote').value.trim(),
    campaignId:   campId,
    campaignName: campName,
  };
  try {
    const r = await fetch(`${API}/leads${id ? '/' + id : ''}`, {
      method: id ? 'PUT' : 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(payload)
    });
    if (!r.ok) { const e = await r.json().catch(()=>({})); showToast('❌ ' + (e.error||r.status)); return; }
    showToast(id ? 'Lead 已更新' : 'Lead 已建立');
    closeLeadModal();
    await loadLeadsView();
  } catch { showToast('❌ 網路錯誤'); }
});

// ── 指派 Lead ─────────────────────────────────────────
async function openAssignLeadModal(leadId) {
  await fetchSalesUsers();
  const l = allLeads.find(x => x.id === leadId);
  if (!l) return;
  $('assignLeadId').value = leadId;
  $('assignLeadName').textContent = `${l.company || ''}${l.contactName ? ' / ' + l.contactName : ''}`;
  const sel = $('assignSalesSel');
  sel.innerHTML = '<option value="">請選擇業務…</option>';
  salesUserList.forEach(u => {
    const o = document.createElement('option');
    o.value = u.username; o.textContent = u.displayName;
    if (u.username === l.assignedTo) o.selected = true;
    sel.appendChild(o);
  });
  $('assignLeadOverlay').classList.add('open');
}
function closeAssignLeadModal() { $('assignLeadOverlay').classList.remove('open'); }

$('assignLeadConfirmBtn').addEventListener('click', async () => {
  const leadId = $('assignLeadId').value;
  const assignedTo = $('assignSalesSel').value;
  if (!assignedTo) { showToast('請選擇業務'); return; }
  try {
    const r = await fetch(`${API}/leads/${leadId}/assign`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ assignedTo })
    });
    if (!r.ok) { const e = await r.json().catch(()=>({})); showToast('❌ ' + (e.error||r.status)); return; }
    showToast('✅ Lead 已指派');
    closeAssignLeadModal();
    await loadLeadsView();
  } catch { showToast('❌ 網路錯誤'); }
});

// ── 轉換 Lead → 商機 ──────────────────────────────────
async function openConvertLeadModal(leadId) {
  await fetchSalesUsers();
  const l = allLeads.find(x => x.id === leadId);
  if (!l) return;
  $('convertLeadId').value = leadId;
  $('convertLeadCompany').value  = l.company     || '';
  $('convertLeadContact').value  = l.contactName || '';
  $('convertOppName').value      = l.interest    || '';
  $('convertOppCategory').value  = '';
  $('convertOppStage').value     = 'C';
  const sel = $('convertSalesSel');
  sel.innerHTML = '<option value="">請選擇業務…</option>';
  salesUserList.forEach(u => {
    const o = document.createElement('option');
    o.value = u.username; o.textContent = u.displayName;
    if (u.username === l.assignedTo) o.selected = true;
    sel.appendChild(o);
  });
  $('convertLeadOverlay').classList.add('open');
  setTimeout(() => $('convertOppName').focus(), 60);
}
function closeConvertLeadModal() { $('convertLeadOverlay').classList.remove('open'); }

$('convertLeadConfirmBtn').addEventListener('click', async () => {
  const leadId     = $('convertLeadId').value;
  const oppName    = $('convertOppName').value.trim();
  const salesPerson = $('convertSalesSel').value;
  if (!oppName)      { showToast('請填入商機名稱'); return; }
  if (!salesPerson)  { showToast('請選擇負責業務'); return; }
  try {
    const r = await fetch(`${API}/leads/${leadId}/convert`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        oppName,
        category:    $('convertOppCategory').value.trim(),
        stage:       $('convertOppStage').value,
        salesPerson,
      })
    });
    if (!r.ok) { const e = await r.json().catch(()=>({})); showToast('❌ ' + (e.error||r.status)); return; }
    showToast('🎉 Lead 已成功轉換為商機！');
    closeConvertLeadModal();
    await loadLeadsView();
  } catch { showToast('❌ 網路錯誤'); }
});

// ── 不合格 ────────────────────────────────────────────
async function disqualifyLead(leadId) {
  const l = allLeads.find(x => x.id === leadId);
  if (!l) return;
  if (!confirm(`確認將「${l.company || l.contactName}」標記為不合格 Lead？`)) return;
  try {
    const r = await fetch(`${API}/leads/${leadId}/disqualify`, {
      method: 'POST', headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ reason: '' })
    });
    if (!r.ok) { const e = await r.json().catch(()=>({})); showToast('❌ ' + (e.error||r.status)); return; }
    showToast('Lead 已標記為不合格');
    await loadLeadsView();
  } catch { showToast('❌ 網路錯誤'); }
}

// ── 產品 / BU 分析 ────────────────────────────────────────
let execProductSortKey = 'wonAmount';
let execProductSortAsc = false;

function renderExecProduct(data) {
  const el = $('execTabProduct');
  if (!data || !data.length) { el.innerHTML = '<div class="exec-empty">暫無資料</div>'; return; }

  const sorted = [...data].sort((a, b) => {
    const va = a[execProductSortKey] ?? -1;
    const vb = b[execProductSortKey] ?? -1;
    return execProductSortAsc ? va - vb : vb - va;
  });
  const maxWin = Math.max(...sorted.map(r => r.winRate || 0), 1);

  const thStyle = (key) => {
    const active = key === execProductSortKey;
    return `style="padding:10px 14px;text-align:${key==='category'?'left':'right'};font-weight:600;cursor:pointer;${active ? 'color:#1a73e8;' : ''};white-space:nowrap;user-select:none"
      data-sortkey="${key}"`;
  };

  const rows = sorted.map(r => {
    const winColor = r.winRate === null ? '#888' : r.winRate >= 60 ? '#1e8e3e' : r.winRate >= 40 ? '#e37400' : '#c5221f';
    const barPct = r.winRate !== null ? Math.round(r.winRate / 100 * 100) : 0;
    return `<tr class="exec-prod-row">
      <td style="padding:10px 14px;font-weight:500">${escapeHtml(r.category)}</td>
      <td style="padding:10px 14px;text-align:right">${r.count}</td>
      <td style="padding:10px 14px;text-align:right">${r.pipelineAmount.toLocaleString()}</td>
      <td style="padding:10px 14px;text-align:right;color:#1e8e3e;font-weight:600">${r.wonAmount.toLocaleString()}</td>
      <td style="padding:10px 14px;text-align:right">
        <div style="display:flex;align-items:center;gap:8px;justify-content:flex-end">
          <div style="width:64px;height:8px;background:#eee;border-radius:4px;overflow:hidden">
            <div style="width:${barPct}%;height:100%;background:${winColor};border-radius:4px"></div>
          </div>
          <span style="color:${winColor};font-weight:600;min-width:40px;text-align:right">${r.winRate !== null ? r.winRate + '%' : '—'}</span>
        </div>
      </td>
      <td style="padding:10px 14px;text-align:right">${r.avgGrossMargin !== null ? r.avgGrossMargin + '%' : '—'}</td>
    </tr>`;
  }).join('');

  const sortArrow = (key) => key === execProductSortKey ? (execProductSortAsc ? ' ▲' : ' ▼') : '';

  el.innerHTML = `
    <div style="overflow-x:auto;background:#fff;border-radius:10px;box-shadow:0 1px 4px rgba(0,0,0,.08)">
      <table style="width:100%;border-collapse:collapse;font-size:13px" id="execProdTable">
        <thead>
          <tr style="background:#fafafa;border-bottom:2px solid #eee">
            <th ${thStyle('category')}>產品線 / BU${sortArrow('category')}</th>
            <th ${thStyle('count')}>商機數${sortArrow('count')}</th>
            <th ${thStyle('pipelineAmount')}>在手金額(K)${sortArrow('pipelineAmount')}</th>
            <th ${thStyle('wonAmount')}>成交金額(K)${sortArrow('wonAmount')}</th>
            <th ${thStyle('winRate')}>Win Rate${sortArrow('winRate')}</th>
            <th ${thStyle('avgGrossMargin')}>平均毛利率${sortArrow('avgGrossMargin')}</th>
          </tr>
        </thead>
        <tbody>${rows}</tbody>
      </table>
    </div>`;

  // 排序事件
  el.querySelectorAll('th[data-sortkey]').forEach(th => {
    th.addEventListener('click', () => {
      const key = th.dataset.sortkey;
      if (execProductSortKey === key) execProductSortAsc = !execProductSortAsc;
      else { execProductSortKey = key; execProductSortAsc = false; }
      renderExecProduct(execData.product);
    });
  });
}

// 閒置自動登出：已改由 idle-timeout.js 負責（伺服器端強制 30 分鐘；警告視窗仍是 index.html 的 #idleTimeoutOverlay）

// ── 強制變更密碼 Modal ───────────────────────────────────
const FORCE_PWD_REASON_TXT = {
  never_changed: '您尚未變更過初始密碼，基於資安政策請立即設定新密碼。',
  expired:       '您的密碼已超過 90 天未更換，請設定新密碼。',
  must_change:   '管理員已重設您的密碼，請立即設定新密碼。'
};

function openForcePasswordModal(reason) {
  const overlay = document.getElementById('forcePwdOverlay');
  if (!overlay) return;
  // 若 modal 已開啟（背景 fetch 攔截器重複觸發），不重置輸入避免使用者打到一半被清空
  if (overlay.style.display === 'flex' || overlay.style.display === 'block') return;
  const reasonEl = document.getElementById('forcePwdReason');
  if (reasonEl) reasonEl.textContent = FORCE_PWD_REASON_TXT[reason] || FORCE_PWD_REASON_TXT.must_change;
  document.getElementById('forcePwdCurrent').value = '';
  document.getElementById('forcePwdNew').value = '';
  document.getElementById('forcePwdConfirm').value = '';
  document.getElementById('forcePwdError').textContent = '';
  updateForcePwdRules();   // 重置逐項打勾清單為「未達成」
  overlay.style.display = 'flex';
  setTimeout(() => document.getElementById('forcePwdCurrent').focus(), 100);
}

// ── 即時逐項打勾（規則與後端 validatePasswordStrength 完全對齊）──
const FPW_WEAK = ['password', 'admin123', 'qwerty', 'letmein', '12345678'];
function _fpwSetRule(id, ok) {
  const row = document.getElementById(id);
  if (!row) return;
  const ico = row.querySelector('.fpw-ico');
  if (ico) ico.textContent = ok ? '✅' : '⬜';
  row.style.color = ok ? '#1e8e3e' : '#9ca3af';
}
function updateForcePwdRules() {
  const cur  = (document.getElementById('forcePwdCurrent') || {}).value || '';
  const np   = (document.getElementById('forcePwdNew')     || {}).value || '';
  const conf = (document.getElementById('forcePwdConfirm') || {}).value || '';
  let cats = 0;
  if (/[a-z]/.test(np)) cats++;
  if (/[A-Z]/.test(np)) cats++;
  if (/[0-9]/.test(np)) cats++;
  if (/[^a-zA-Z0-9]/.test(np)) cats++;
  const lower = np.toLowerCase();
  // 類型數即時顯示（目前 N 種）
  const catTxt = document.querySelector('#fpwRuleCat .fpw-cat-txt');
  if (catTxt) catTxt.textContent = `含大寫 / 小寫 / 數字 / 符號 至少 3 種（目前 ${cats} 種）`;
  _fpwSetRule('fpwRuleLen',   np.length >= 12);
  _fpwSetRule('fpwRuleCat',   cats >= 3);
  _fpwSetRule('fpwRuleWeak',  np.length > 0 && !FPW_WEAK.some(w => lower.includes(w)));
  _fpwSetRule('fpwRuleMatch', np.length > 0 && np === conf);
  _fpwSetRule('fpwRuleDiff',  np.length > 0 && np !== cur);
}

async function submitForcePassword() {
  const cur  = document.getElementById('forcePwdCurrent').value;
  const np   = document.getElementById('forcePwdNew').value;
  const conf = document.getElementById('forcePwdConfirm').value;
  const errEl = document.getElementById('forcePwdError');
  const btn   = document.getElementById('forcePwdSubmit');
  errEl.textContent = '';
  if (!cur || !np || !conf) { errEl.textContent = '請填寫所有欄位'; return; }
  if (np.length < 12)        { errEl.textContent = '新密碼至少需 12 字元'; return; }
  if (np !== conf)           { errEl.textContent = '新密碼與確認不一致'; return; }
  if (np === cur)            { errEl.textContent = '新密碼不得與目前密碼相同'; return; }
  btn.disabled = true; btn.textContent = '更換中…';
  try {
    const r = await fetch('/api/user/password', {
      method: 'PUT',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ currentPassword: cur, newPassword: np })
    });
    const d = await r.json();
    if (!r.ok) {
      errEl.textContent = d.error || '更換失敗，請稍後再試';
      btn.disabled = false; btn.textContent = '完成更換';
      return;
    }
    // 成功 → 關閉 overlay 並 reload 進入主頁
    document.getElementById('forcePwdOverlay').style.display = 'none';
    location.reload();
  } catch (e) {
    errEl.textContent = '網路錯誤：' + e.message;
    btn.disabled = false; btn.textContent = '完成更換';
  }
}

(function bindForcePwd() {
  const submitBtn = document.getElementById('forcePwdSubmit');
  const logoutLink = document.getElementById('forcePwdLogout');
  if (submitBtn) submitBtn.addEventListener('click', submitForcePassword);
  if (logoutLink) logoutLink.addEventListener('click', async (e) => {
    e.preventDefault();
    _clearDeepLink();
    await fetch('/api/logout', { method: 'POST' });
    window.location.href = '/login.html';
  });
  // Enter 鍵送出 + 即時更新逐項打勾
  ['forcePwdCurrent','forcePwdNew','forcePwdConfirm'].forEach(id => {
    const el = document.getElementById(id);
    if (el) {
      el.addEventListener('keydown', e => { if (e.key === 'Enter') submitForcePassword(); });
      el.addEventListener('input', updateForcePwdRules);
    }
  });
})();

// 全域 fetch 攔截：若任何 API 回 403 MUST_CHANGE_PASSWORD，立即彈出強制變更 modal
(function installPwdInterceptor() {
  const origFetch = window.fetch;
  window.fetch = async function (...args) {
    const res = await origFetch.apply(this, args);
    try {
      // 只看 API 回應；clone 避免消費掉 body
      const url = (args[0] && args[0].url) || args[0] || '';
      // 伺服器端閒置逾時（SESSION_IDLE_MINUTES）／連線失效：留下提示後回登入頁，登入頁會顯示「閒置過久已登出」
      if (typeof url === 'string' && url.includes('/api/') && res.status === 401 && !url.includes('/api/login')) {
        const c401 = await res.clone().json().catch(() => null);
        if (c401 && (c401.code === 'SESSION_IDLE_TIMEOUT' || c401.code === 'SESSION_EXPIRED' || c401.code === 'SESSION_INVALID')) {
          try { sessionStorage.setItem('loginNotice', c401.code); } catch (_) { /* 無痕模式 */ }
          _rememberDeepLink(true);
          window.location.href = '/login.html';
        }
      }
      if (typeof url === 'string' && url.includes('/api/') && res.status === 403) {
        const cloned = res.clone();
        const data = await cloned.json().catch(() => null);
        if (data && data.code === 'MUST_CHANGE_PASSWORD') {
          openForcePasswordModal(data.reason || 'must_change');
        }
      }
    } catch { /* 忽略攔截器錯誤 */ }
    return res;
  };
})();

// ════════════════════════════════════════════════════════
// ── 📊 商機分析（New / Recurring / Expansion）─────────
// ════════════════════════════════════════════════════════
let bizYear = new Date().getFullYear();
let bizOwnerFilter = '';
let bizGranularity = 'month';
let bizData = null;
const _bizCharts = { donut: null, trend: null };
const BIZ_TYPE_LABEL = { new: '🌱 New Business', recurring: '🔄 Recurring', expansion: '📈 Expansion' };
const BIZ_TYPE_COLOR = { new: '#1a73e8', recurring: '#1e8e3e', expansion: '#9334e6' };
const BIZ_TYPE_SUBLABEL = { new: '新業務開拓', recurring: '穩定續約收入', expansion: '既有客戶擴張' };

async function loadBizAnalysisView() {
  // 初始化年份選單（首次）
  const yrSel = $('bizYearSel');
  if (yrSel && !yrSel.options.length) {
    const cy = new Date().getFullYear();
    for (let y = cy + 1; y >= cy - 3; y--) {
      const o = document.createElement('option');
      o.value = y; o.textContent = y + ' 年';
      if (y === bizYear) o.selected = true;
      yrSel.appendChild(o);
    }
    yrSel.addEventListener('change', () => { bizYear = parseInt(yrSel.value); loadBizAnalysisView(); });
  }
  // 粒度切換（首次綁定）
  document.querySelectorAll('.biz-gran-btn').forEach(btn => {
    if (btn._bound) return;
    btn._bound = true;
    btn.addEventListener('click', () => {
      document.querySelectorAll('.biz-gran-btn').forEach(b => b.classList.toggle('active', b === btn));
      bizGranularity = btn.dataset.gran;
      loadBizAnalysisView();
    });
  });
  // owner 選單事件（首次）
  const ownerSel = $('bizOwnerSel');
  if (ownerSel && !ownerSel._bound) {
    ownerSel._bound = true;
    ownerSel.addEventListener('change', () => {
      bizOwnerFilter = ownerSel.value;
      loadBizAnalysisView();
    });
  }
  // 關閉 drill modal
  if ($('bizDrillClose') && !$('bizDrillClose')._bound) {
    $('bizDrillClose')._bound = true;
    $('bizDrillClose').addEventListener('click', () => $('bizDrillOverlay').classList.remove('open'));
  }

  try {
    const qs = `year=${bizYear}&granularity=${bizGranularity}` + (bizOwnerFilter ? `&owner=${encodeURIComponent(bizOwnerFilter)}` : '');
    const r = await fetch(`${API}/manager/business-type-analysis?${qs}`);
    if (!r.ok) throw new Error('HTTP ' + r.status);
    bizData = await r.json();
    renderBizAnalysisView(bizData);
  } catch (e) {
    console.error('[bizAnalysis] load failed:', e);
    if ($('bizKpiRow')) $('bizKpiRow').innerHTML = `<div class="biz-empty">載入失敗：${escapeHtml(e.message)}</div>`;
  }
}

function renderBizAnalysisView(d) {
  if (!d) return;
  // 業務員下拉（manager / admin / exec 才顯示）
  const ownerWrap = $('bizOwnerSel');
  if (ownerWrap && d.ownerOptions && d.ownerOptions.length > 1) {
    ownerWrap.style.display = '';
    const exist = new Set(Array.from(ownerWrap.options).map(o => o.value));
    d.ownerOptions.forEach(u => {
      if (!exist.has(u.username)) {
        const o = document.createElement('option');
        o.value = u.username; o.textContent = u.displayName;
        ownerWrap.appendChild(o);
      }
    });
  } else if (ownerWrap) {
    ownerWrap.style.display = 'none';
  }

  renderBizSummaryCards(d.summary);
  renderBizDonut(d.summary);
  renderBizTrend(d.trend, d.granularity);
  renderBizByOwner(d.byOwner);
}

function renderBizSummaryCards(s) {
  const fmt = (n) => Number(n || 0).toLocaleString('zh-TW');
  const row = $('bizKpiRow');
  if (!row) return;
  const types = ['new','recurring','expansion'];
  const total = types.reduce((sum, t) => sum + (s[t].amount || 0), 0);
  const cards = types.map(t => {
    const obj = s[t];
    const color = BIZ_TYPE_COLOR[t];
    const pct = total > 0 ? Math.round(obj.amount / total * 100) : 0;
    return `
      <div class="biz-kpi-card biz-kpi-${t}" data-biz-type="${t}" title="點擊查看 ${BIZ_TYPE_LABEL[t]} 明細">
        <div class="biz-kpi-label">${BIZ_TYPE_LABEL[t]} <span class="biz-kpi-sublabel">${BIZ_TYPE_SUBLABEL[t]}</span></div>
        <div class="biz-kpi-value" style="color:${color}">${fmt(obj.amount)} <span class="biz-kpi-unit">K</span></div>
        <div class="biz-kpi-meta">
          <span>${obj.count} 筆</span>
          <span class="biz-kpi-pct">${pct}%</span>
        </div>
        <div class="biz-kpi-won">🏆 已成交：${obj.wonCount} 筆 / ${fmt(obj.wonAmount)} K</div>
      </div>`;
  }).join('');
  row.innerHTML = cards;
  // 點 KPI → 開 drilldown
  row.querySelectorAll('.biz-kpi-card').forEach(c => {
    c.addEventListener('click', () => openBizDrilldown(c.dataset.bizType));
  });
}

function renderBizDonut(s) {
  const ctx = $('bizDonutChart');
  if (!ctx || typeof Chart === 'undefined') return;
  if (_bizCharts.donut) { try { _bizCharts.donut.destroy(); } catch {} _bizCharts.donut = null; }
  const types = ['new','recurring','expansion'];
  const data = types.map(t => s[t].amount || 0);
  const total = data.reduce((a, b) => a + b, 0);
  _bizCharts.donut = new Chart(ctx.getContext('2d'), {
    type: 'doughnut',
    data: {
      labels: types.map(t => BIZ_TYPE_LABEL[t]),
      datasets: [{
        data,
        backgroundColor: types.map(t => BIZ_TYPE_COLOR[t]),
        borderWidth: 2,
        borderColor: '#fff'
      }]
    },
    options: {
      responsive: true, maintainAspectRatio: false,
      cutout: '60%',
      plugins: {
        legend: { position: 'bottom', labels: { font: { size: 12 } } },
        tooltip: {
          callbacks: {
            label: (ctx2) => {
              const v = ctx2.parsed || 0;
              const pct = total > 0 ? Math.round(v / total * 100) : 0;
              return `${ctx2.label}: ${v.toLocaleString()} K (${pct}%)`;
            }
          }
        }
      },
      onClick: (e, elements) => {
        if (elements.length) {
          const idx = elements[0].index;
          openBizDrilldown(types[idx]);
        }
      }
    }
  });
}

function renderBizTrend(trend, gran) {
  const ctx = $('bizTrendChart');
  if (!ctx || typeof Chart === 'undefined') return;
  if (_bizCharts.trend) { try { _bizCharts.trend.destroy(); } catch {} _bizCharts.trend = null; }
  if (!trend || !trend.length) {
    ctx.getContext('2d').clearRect(0, 0, ctx.width, ctx.height);
    return;
  }
  const labels = trend.map(b => b.bucket);
  _bizCharts.trend = new Chart(ctx.getContext('2d'), {
    type: 'bar',
    data: {
      labels,
      datasets: [
        { label: BIZ_TYPE_LABEL.new,       data: trend.map(b => b.new),       backgroundColor: BIZ_TYPE_COLOR.new,       stack: 's' },
        { label: BIZ_TYPE_LABEL.recurring, data: trend.map(b => b.recurring), backgroundColor: BIZ_TYPE_COLOR.recurring, stack: 's' },
        { label: BIZ_TYPE_LABEL.expansion, data: trend.map(b => b.expansion), backgroundColor: BIZ_TYPE_COLOR.expansion, stack: 's' },
      ]
    },
    options: {
      responsive: true, maintainAspectRatio: false,
      scales: {
        x: { stacked: true, title: { display: true, text: gran === 'year' ? '年度' : gran === 'quarter' ? '季度' : '月份' } },
        y: { stacked: true, title: { display: true, text: '金額 (K)' }, ticks: { callback: v => v.toLocaleString() } }
      },
      plugins: {
        legend: { position: 'bottom' },
        tooltip: { callbacks: { label: (c) => `${c.dataset.label}: ${c.parsed.y.toLocaleString()} K` } }
      }
    }
  });
}

function renderBizByOwner(arr) {
  const card = $('bizByOwnerCard');
  const tbody = $('bizByOwnerTbody');
  if (!card || !tbody) return;
  if (!arr || arr.length <= 1) { card.style.display = 'none'; return; }
  card.style.display = '';
  const fmt = (n) => Number(n || 0).toLocaleString('zh-TW');
  tbody.innerHTML = arr.map(r => {
    const total = (r.new.amount || 0) + (r.recurring.amount || 0) + (r.expansion.amount || 0);
    return `<tr>
      <td><strong>${escapeHtml(r.displayName || r.owner)}</strong></td>
      <td class="biz-num">${r.new.count}</td>
      <td class="biz-num biz-col-new">${fmt(r.new.amount)}</td>
      <td class="biz-num">${r.recurring.count}</td>
      <td class="biz-num biz-col-rec">${fmt(r.recurring.amount)}</td>
      <td class="biz-num">${r.expansion.count}</td>
      <td class="biz-num biz-col-exp">${fmt(r.expansion.amount)}</td>
      <td class="biz-num"><strong>${fmt(total)}</strong></td>
    </tr>`;
  }).join('');
}

function openBizDrilldown(type) {
  if (!bizData || !bizData.drilldown) return;
  const list = bizData.drilldown[type] || [];
  $('bizDrillTitle').textContent = `${BIZ_TYPE_LABEL[type]}（${BIZ_TYPE_SUBLABEL[type]}）— ${list.length} 筆`;
  const body = $('bizDrillBody');
  const fmt = (n) => Number(n || 0).toLocaleString('zh-TW');
  if (!list.length) {
    body.innerHTML = '<div class="biz-empty">無資料</div>';
  } else {
    const stageColor = { Won: '#1e8e3e', A: '#c5221f', B: '#e37400', C: '#1a73e8', D: '#888' };
    body.innerHTML = `
      <table class="biz-drill-tbl">
        <thead><tr>
          <th>客戶公司</th>
          <th>商品</th>
          <th style="text-align:right">金額 (K)</th>
          <th>階段</th>
          <th>預計成交</th>
          <th>業務</th>
          <th style="text-align:center">手動</th>
        </tr></thead>
        <tbody>
          ${list.map(o => `
            <tr>
              <td>${typeof kaCompanyMark === 'function' ? kaCompanyMark(o.company) : ''}${escapeHtml(o.company || '—')}</td>
              <td>${escapeHtml(o.product || '—')}</td>
              <td style="text-align:right;font-weight:600">${fmt(o.amount)}</td>
              <td><span style="background:${stageColor[o.stage]||'#aaa'}22;color:${stageColor[o.stage]||'#666'};padding:2px 8px;border-radius:99px;font-size:11px;font-weight:700">${escapeHtml(o.stage || '')}</span></td>
              <td>${escapeHtml(o.expectedDate || '—')}</td>
              <td>${escapeHtml(o.ownerDisplay || o.owner)}</td>
              <td style="text-align:center">${o.manualType ? '<span title="使用者手動覆寫">✋</span>' : '<span style="opacity:.3" title="自動分類">🤖</span>'}</td>
            </tr>
          `).join('')}
        </tbody>
      </table>`;
  }
  $('bizDrillOverlay').classList.add('open');
}

// ════════════════════════════════════════════════════════════
//  YoY 營收同期比（長官 BI 報表）— 與 CRM 營運資料完全區隔
//  資料來源：GET /api/yoy/report（data.yoyRevenue 獨立命名空間）
// ════════════════════════════════════════════════════════════
let _yoyReport = null;
let _yoyCharts = {};
let _yoyCustFilter = '';
const YOY_MONTHS = ['1月','2月','3月','4月','5月','6月','7月','8月','9月','10月','11月','12月'];
function yoyFmt(n){ return Math.round(Number(n)||0).toLocaleString('zh-TW'); }
function yoyPct(cur, base){ if(!base) return cur ? 100 : 0; return Math.round((cur-base)/Math.abs(base)*1000)/10; }
function yoyDeltaHtml(cur, base){
  const d = (cur||0)-(base||0), p = yoyPct(cur, base);
  if (Math.abs(d) < 0.5 && p === 0) return '<span class="yoy-flat">—</span>';
  const cls = d>=0 ? 'yoy-up' : 'yoy-down', arrow = d>=0 ? '▲' : '▼';
  return `<span class="${cls}">${arrow} ${yoyFmt(Math.abs(d))}（${d>=0?'+':''}${p}%）</span>`;
}

async function loadYoyView(){
  const empty=$('yoyEmpty'), content=$('yoyContent');
  try {
    const r = await fetch(`${API}/yoy/report`);
    if (!r.ok){ const e=await r.json().catch(()=>({})); empty.style.display=''; content.style.display='none'; empty.textContent=e.error||'無法載入 YoY 報表'; return; }
    _yoyReport = await r.json();
  } catch { empty.style.display=''; content.style.display='none'; empty.textContent='載入失敗，請重試'; return; }
  const impBtn=$('yoyImportBtn'); if(impBtn) impBtn.style.display = _yoyReport.canImport ? '' : 'none';
  const yrs = Object.keys(_yoyReport.years||{}).sort();
  const meta=$('yoyMeta');
  if (meta) meta.textContent = _yoyReport.updatedAt
    ? `資料更新：${new Date(_yoyReport.updatedAt).toLocaleString('zh-TW')}　|　來源：${_yoyReport.sourceFile||'—'}　|　年度：${yrs.join('、')}` : '';
  if (yrs.length===0){
    empty.style.display=''; content.style.display='none';
    empty.innerHTML = _yoyReport.canImport
      ? '尚無資料。請點右上角「⬆️ 匯入資料」上傳 Excel（工作表以西元年命名，如 <b>2024</b> / <b>2025</b>）。'
      : '尚無 YoY 資料，請通知系統管理員匯入。';
    return;
  }
  empty.style.display='none'; content.style.display='';
  const selA=$('yoyYearA'), selB=$('yoyYearB'), selD=$('yoyDeptSel');
  const opt = yrs.map(y=>`<option value="${y}">${y}</option>`).join('');
  selA.innerHTML=opt; selB.innerHTML=opt;
  selA.value = yrs[yrs.length-2] || yrs[0];
  selB.value = yrs[yrs.length-1];
  const depts=new Set(); yrs.forEach(y=>(_yoyReport.years[y]||[]).forEach(r=>{ if(r.dept) depts.add(r.dept); }));
  selD.innerHTML = '<option value="">全部部門</option>' + [...depts].sort().map(d=>`<option value="${escapeHtml(d)}">${escapeHtml(d)}</option>`).join('');
  renderYoyView();
}

function _yoyRows(year){
  const dept = $('yoyDeptSel') ? $('yoyDeptSel').value : '';
  let rows = (_yoyReport.years[year]||[]);
  if (dept) rows = rows.filter(r=>r.dept===dept);
  return rows;
}
const _ALL12=[0,1,2,3,4,5,6,7,8,9,10,11];
// 月別加總 + 各月是否有資料（用於圖表 & 判斷「同期」到第幾月）
function _yoyMonthly(rows){
  const months=Array(12).fill(0), present=Array(12).fill(false);
  rows.forEach(r=>{ (r.months||[]).forEach((v,i)=>{ if(i<12 && v!=null){ months[i]+=v; present[i]=true; } }); });
  return { months, present };
}
// 在指定月份集合上彙總營收 + 毛利率（毛利率以該月份集合的營收加權）
function _yoyAgg(rows, monthIdx){
  const idx=monthIdx||_ALL12; let rev=0, gpNum=0, gpDen=0;
  rows.forEach(r=>{ let rr=0; idx.forEach(i=>{ const v=r.months&&r.months[i]; if(v!=null) rr+=v; }); rev+=rr; if(r.grossMargin!=null){ gpNum+=rr*r.grossMargin; gpDen+=rr; } });
  return { revenue: rev, gm: gpDen ? gpNum/gpDen : null };
}
// 在指定月份集合上，依 key 彙總營收
function _yoyByKey(rows, keyFn, monthIdx){
  const idx=monthIdx||_ALL12; const m=new Map();
  rows.forEach(r=>{ const k=keyFn(r)||'（未指定）'; let v=0; idx.forEach(i=>{ const x=r.months&&r.months[i]; if(x!=null) v+=x; }); m.set(k,(m.get(k)||0)+v); });
  return m;
}

let _yoyYtdIdx=_ALL12;   // 目前同期月份集合（給客戶搜尋重繪用）
function renderYoyView(){
  if (!_yoyReport) return;
  const yA=$('yoyYearA').value, yB=$('yoyYearB').value;
  const rowsA=_yoyRows(yA), rowsB=_yoyRows(yB);
  const monA=_yoyMonthly(rowsA), monB=_yoyMonthly(rowsB);
  // 同期 YTD：以「較新年度 B」有資料的最後月份為界（B 到 3 月 → 兩年都只比 1–3 月）
  let lastB=-1; for(let i=0;i<12;i++) if(monB.present[i]) lastB=i;
  if(lastB<0) lastB=11;
  const ytdIdx=[]; for(let i=0;i<=lastB;i++) ytdIdx.push(i);
  _yoyYtdIdx=ytdIdx;
  renderYoyKpis(yA,yB,rowsA,rowsB,ytdIdx,lastB);
  renderYoyMonthlyChart(yA,yB,monA,monB);
  renderYoyCumChart(yA,yB,monA,monB,lastB);
  renderYoyServiceTable(yA,yB,rowsA,rowsB,ytdIdx);
  renderYoyCustomerTable(yA,yB,rowsA,rowsB,ytdIdx);
}

function renderYoyKpis(yA,yB,rowsA,rowsB,ytdIdx,lastB){
  const aS=_yoyAgg(rowsA,ytdIdx), bS=_yoyAgg(rowsB,ytdIdx);   // 同期
  const aFull=_yoyAgg(rowsA,null);                            // 去年全年（脈絡）
  const isFull = ytdIdx.length>=12;
  const period = isFull ? '全年' : `1–${lastB+1}月`;
  const growth=yoyPct(bS.revenue,aS.revenue), dAbs=bS.revenue-aS.revenue;
  const gmA=aS.gm!=null?aS.gm*100:null, gmB=bS.gm!=null?bS.gm*100:null;
  const gCls=dAbs>=0?'yoy-up':'yoy-down';
  let gmVal='—', gmSub='';
  if (gmA!=null&&gmB!=null){ gmVal=`${gmA.toFixed(1)}% → ${gmB.toFixed(1)}%`; const dd=gmB-gmA, c=dd>=0?'yoy-up':'yoy-down'; gmSub=`<span class="${c}">${dd>=0?'+':''}${dd.toFixed(1)} pp</span>`; }
  const kpis=[
    {label:`${yA} 同期（${period}）`, value:yoyFmt(aS.revenue), sub: isFull ? `平均毛利 ${gmA!=null?gmA.toFixed(1)+'%':'—'}` : `全年 ${yoyFmt(aFull.revenue)}`},
    {label:`${yB} ${isFull?'全年':'YTD'}（${period}）`, value:yoyFmt(bS.revenue), sub:`平均毛利 ${gmB!=null?gmB.toFixed(1)+'%':'—'}`},
    {label:`同期 YoY 成長`, value:`<span class="${gCls}">${dAbs>=0?'+':''}${growth}%</span>`, sub:`Δ ${dAbs>=0?'+':''}${yoyFmt(dAbs)} 千元`},
    {label:`毛利率對比（同期）`, value:gmVal, sub:gmSub},
  ];
  $('yoyKpiRow').innerHTML = kpis.map(k=>`<div class="yoy-kpi"><div class="yoy-kpi-label">${escapeHtml(k.label)}</div><div class="yoy-kpi-value">${k.value}</div><div class="yoy-kpi-sub">${k.sub}</div></div>`).join('');
}

function _yoyDestroy(key){ if(_yoyCharts[key]){ try{_yoyCharts[key].destroy();}catch{} delete _yoyCharts[key]; } }
function renderYoyMonthlyChart(yA,yB,monA,monB){
  _yoyDestroy('monthly'); const ctx=$('yoyMonthlyChart'); if(!ctx||!window.Chart) return;
  const dA=monA.months.map((v,i)=>monA.present[i]?Math.round(v):null);
  const dB=monB.months.map((v,i)=>monB.present[i]?Math.round(v):null);
  _yoyCharts.monthly=new Chart(ctx,{ type:'bar',
    data:{ labels:YOY_MONTHS, datasets:[
      {label:String(yA), data:dA, backgroundColor:'#94a3b8'},
      {label:String(yB), data:dB, backgroundColor:'#1a73e8'} ]},
    options:{ responsive:true, maintainAspectRatio:true, aspectRatio:2.2, plugins:{legend:{position:'top'}, tooltip:{callbacks:{label:c=>`${c.dataset.label}：${(c.parsed.y||0).toLocaleString()} K`}}}, scales:{y:{ticks:{callback:v=>v.toLocaleString()}}} } });
}
function _yoyCum(arr){ const out=[]; let s=0; arr.forEach(v=>{ s+=(v||0); out.push(Math.round(s)); }); return out; }
function renderYoyCumChart(yA,yB,monA,monB,lastB){
  _yoyDestroy('cum'); const ctx=$('yoyCumChart'); if(!ctx||!window.Chart) return;
  const cumB=_yoyCum(monB.months).map((v,i)=> i<=lastB ? v : null);   // B 過了最後有資料月份就截斷
  _yoyCharts.cum=new Chart(ctx,{ type:'line',
    data:{ labels:YOY_MONTHS, datasets:[
      {label:String(yA), data:_yoyCum(monA.months), borderColor:'#94a3b8', backgroundColor:'transparent', tension:.3, borderWidth:2},
      {label:String(yB), data:cumB, borderColor:'#1a73e8', backgroundColor:'transparent', tension:.3, borderWidth:2, spanGaps:false} ]},
    options:{ responsive:true, maintainAspectRatio:true, aspectRatio:2.2, plugins:{legend:{position:'top'}, tooltip:{callbacks:{label:c=>`${c.dataset.label}：${(c.parsed.y||0).toLocaleString()} K`}}}, scales:{y:{ticks:{callback:v=>v.toLocaleString()}}} } });
}

function renderYoyServiceTable(yA,yB,rowsA,rowsB,ytdIdx){
  const mA=_yoyByKey(rowsA,r=>r.service,ytdIdx), mB=_yoyByKey(rowsB,r=>r.service,ytdIdx);
  const rows=[...new Set([...mA.keys(),...mB.keys()])].map(k=>({k,a:mA.get(k)||0,b:mB.get(k)||0})).sort((x,y)=>y.b-x.b);
  const totA=rows.reduce((s,r)=>s+r.a,0), totB=rows.reduce((s,r)=>s+r.b,0);
  let html=`<table class="yoy-tbl"><thead><tr><th>服務項目別</th><th>${yA}</th><th>${yB}</th><th>YoY Δ／%</th></tr></thead><tbody>`;
  html+=rows.map(r=>`<tr><td>${escapeHtml(r.k)}</td><td>${yoyFmt(r.a)}</td><td>${yoyFmt(r.b)}</td><td>${yoyDeltaHtml(r.b,r.a)}</td></tr>`).join('');
  html+=`</tbody><tfoot><tr><td>合計</td><td>${yoyFmt(totA)}</td><td>${yoyFmt(totB)}</td><td>${yoyDeltaHtml(totB,totA)}</td></tr></tfoot></table>`;
  $('yoyServiceTable').innerHTML=html;
}

function renderYoyCustomerTable(yA,yB,rowsA,rowsB,ytdIdx){
  const mA=_yoyByKey(rowsA,r=>r.customer,ytdIdx), mB=_yoyByKey(rowsB,r=>r.customer,ytdIdx);
  let keys=[...new Set([...mA.keys(),...mB.keys()])];
  const f=_yoyCustFilter.trim(); if(f) keys=keys.filter(k=>k.includes(f));
  const rows=keys.map(k=>({k,a:mA.get(k)||0,b:mB.get(k)||0})).sort((x,y)=>y.b-x.b);
  const totA=rows.reduce((s,r)=>s+r.a,0), totB=rows.reduce((s,r)=>s+r.b,0);
  let html=`<table class="yoy-tbl"><thead><tr><th>客戶（${rows.length}）</th><th>${yA}</th><th>${yB}</th><th>YoY Δ／%</th></tr></thead><tbody>`;
  html+=rows.map(r=>`<tr class="yoy-cust-row" data-cust="${escapeHtml(r.k)}"><td>▸ ${escapeHtml(r.k)}</td><td>${yoyFmt(r.a)}</td><td>${yoyFmt(r.b)}</td><td>${yoyDeltaHtml(r.b,r.a)}</td></tr>`).join('');
  html+=`</tbody><tfoot><tr><td>合計</td><td>${yoyFmt(totA)}</td><td>${yoyFmt(totB)}</td><td>${yoyDeltaHtml(totB,totA)}</td></tr></tfoot></table>`;
  const wrap=$('yoyCustomerTable'); wrap.innerHTML=html;
  wrap.querySelectorAll('.yoy-cust-row').forEach(tr=>{ tr.addEventListener('click',()=>yoyToggleCustomer(tr,tr.dataset.cust,rowsA,rowsB,ytdIdx)); });
}
function yoyToggleCustomer(tr, cust, rowsA, rowsB, ytdIdx){
  if (tr._expanded){ let n=tr.nextElementSibling; while(n&&n.classList.contains('yoy-sub')){ const x=n; n=n.nextElementSibling; x.remove(); } tr._expanded=false; tr.querySelector('td').innerHTML='▸ '+escapeHtml(cust); return; }
  const subA=_yoyByKey(rowsA.filter(r=>(r.customer||'（未指定）')===cust), r=>r.service, ytdIdx);
  const subB=_yoyByKey(rowsB.filter(r=>(r.customer||'（未指定）')===cust), r=>r.service, ytdIdx);
  const keys=[...new Set([...subA.keys(),...subB.keys()])].map(k=>({k,a:subA.get(k)||0,b:subB.get(k)||0})).sort((x,y)=>y.b-x.b);
  let after=tr;
  keys.forEach(s=>{ const el=document.createElement('tr'); el.className='yoy-sub'; el.innerHTML=`<td>${escapeHtml(s.k)}</td><td>${yoyFmt(s.a)}</td><td>${yoyFmt(s.b)}</td><td>${yoyDeltaHtml(s.b,s.a)}</td>`; after.after(el); after=el; });
  tr._expanded=true; tr.querySelector('td').innerHTML='▾ '+escapeHtml(cust);
}

// ── 匯入流程（admin）：乾跑預覽 → 確認寫入 ──
let _yoyImportFile=null;
async function yoyImportPreview(file){
  try{
    const fd=new FormData(); fd.append('file',file);
    const r=await fetch(`${API}/yoy/import?dryRun=1`,{method:'POST',body:fd});
    const d=await r.json(); if(!r.ok) throw new Error(d.error||'分析失敗');
    _yoyImportFile=file; yoyShowImportPreview(d);
  }catch(e){ showToast('❌ '+e.message); }
}
function yoyShowImportPreview(d){
  const plan=d.plan||[];
  let html=`<div style="margin-bottom:10px;color:#374151">只會異動下列 <b>${plan.length}</b> 組（年度×部門），其餘部門／年度的資料<b>原封不動</b>：</div>`;
  html+=`<table class="yoy-tbl"><thead><tr><th>年度／部門</th><th>動作</th><th>新列數</th><th>營收（千元）</th><th>上次匯入</th></tr></thead><tbody>`;
  html+=plan.map(p=>{
    const act = p.action==='replace'
      ? `<span style="color:#d97706;font-weight:700">取代</span> <span style="color:#9ca3af;font-size:12px">原 ${p.existingRows} 列</span>`
      : `<span style="color:#1e8e3e;font-weight:700">新增</span>`;
    const last = p.lastImportedAt ? new Date(p.lastImportedAt).toLocaleString('zh-TW') : '—';
    return `<tr><td><b>${escapeHtml(p.year)}</b> ／ ${escapeHtml(p.dept)}</td><td>${act}</td><td>${p.newRows}</td><td>${yoyFmt(p.newTotal)}</td><td style="color:#9ca3af;font-size:12px">${last}</td></tr>`;
  }).join('');
  html+=`</tbody></table>`;
  if(d.warnings&&d.warnings.length) html+=`<div style="margin-top:10px;color:#b45309;font-size:13px">⚠️ ${d.warnings.map(escapeHtml).join('<br>')}</div>`;
  $('yoyImportPreviewBody').innerHTML=html;
  $('yoyImportOverlay').classList.add('open');
}
async function yoyCommitImport(){
  const file=_yoyImportFile; if(!file) return;
  $('yoyImportOverlay').classList.remove('open');
  try{
    const fd=new FormData(); fd.append('file',file);
    const r=await fetch(`${API}/yoy/import`,{method:'POST',body:fd});
    const d=await r.json(); if(!r.ok) throw new Error(d.error||'匯入失敗');
    showToast(`✅ 匯入完成：已更新 ${(d.plan||[]).length} 組（年度×部門）`);
    await loadYoyView();
  }catch(e){ showToast('❌ '+e.message); }
  finally{ _yoyImportFile=null; }
}

// ── YoY 客戶對照（YoY 客戶 ↔ 企業主檔）──
let _yoyLinksOpen=false, _yoyAllCompanies=null, _yoyBindKey=null;
async function loadYoyLinks(){
  const body=$('yoyLinksBody'), stat=$('yoyLinksStats'); if(!body) return;
  body.innerHTML='<div style="color:#9ca3af;padding:10px">載入中…</div>';
  try{ const r=await fetch(`${API}/yoy/links`); const d=await r.json(); if(!r.ok) throw new Error(d.error||'載入失敗'); renderYoyLinks(d); }
  catch(e){ body.innerHTML=`<div style="color:#c62828;padding:10px">❌ ${escapeHtml(e.message)}</div>`; if(stat) stat.textContent=''; }
}
function _yoyLinkBadge(v){
  if(v.status==='confirmed') return '<span style="color:#1e8e3e;font-weight:700">✓ 已確認</span>';
  if(v.status==='auto') return v.matchType==='suffix'?'<span style="color:#d97706;font-weight:600">疑似（去後綴）</span>':'<span style="color:#1a73e8;font-weight:600">自動命中</span>';
  if(v.status==='ambiguous') return `<span style="color:#d97706">多筆同名（${v.count}）</span>`;
  if(v.status==='ignored') return '<span style="color:#9ca3af">已忽略</span>';
  return '<span style="color:#d93025;font-weight:600">未對到</span>';
}
function renderYoyLinks(d){
  const stat=$('yoyLinksStats'), s=d.stats||{};
  if(stat) stat.innerHTML=`共 <b>${s.total||0}</b> 個 YoY 客戶　|　✓ 已確認 <b>${s.confirmed||0}</b>　|　自動命中 <b>${s.auto||0}</b>（疑似 ${s.suffix||0}）　|　<span style="color:#d93025">未對到 <b>${s.unmatched||0}</b></span>　|　多筆同名 ${s.ambiguous||0}　|　已忽略 ${s.ignored||0}`;
  const canEdit=!!d.canEdit;
  let html=`<table class="yoy-tbl"><thead><tr><th>YoY 客戶</th><th>營收（K）</th><th>狀態</th><th>對應企業主檔</th>${canEdit?'<th>操作</th>':''}</tr></thead><tbody>`;
  html+=(d.links||[]).map(v=>{
    const matched=v.matchName?escapeHtml(v.matchName):(v.status==='ambiguous'?'（需人工指定）':'—');
    const ops=canEdit?`<td style="white-space:nowrap;text-align:left">
      <button class="yoy-link-btn" data-act="bind" data-key="${escapeHtml(v.customerKey)}" data-raw="${escapeHtml(v.rawCustomer)}" style="font-size:12px;padding:3px 8px;margin-right:4px;border:1px solid #1a73e8;background:#fff;color:#1a73e8;border-radius:6px;cursor:pointer">${v.status==='confirmed'?'改綁':'綁定'}</button>${v.status==='ignored'?`<button class="yoy-link-btn" data-act="clear" data-key="${escapeHtml(v.customerKey)}" style="font-size:12px;padding:3px 8px;border:1px solid #d1d5db;background:#fff;border-radius:6px;cursor:pointer">還原</button>`:`<button class="yoy-link-btn" data-act="ignore" data-key="${escapeHtml(v.customerKey)}" style="font-size:12px;padding:3px 8px;border:1px solid #d1d5db;background:#fff;color:#6b7280;border-radius:6px;cursor:pointer">忽略</button>`}
    </td>`:'';
    return `<tr><td>${escapeHtml(v.rawCustomer)}</td><td>${yoyFmt(v.revenue)}</td><td>${_yoyLinkBadge(v)}</td><td>${matched}</td>${ops}</tr>`;
  }).join('');
  html+=`</tbody></table>`;
  const body=$('yoyLinksBody'); body.innerHTML=html;
  body.querySelectorAll('.yoy-link-btn').forEach(b=>b.addEventListener('click',()=>{
    const act=b.dataset.act, key=b.dataset.key;
    if(act==='bind') openYoyBind(key, b.dataset.raw); else yoyLinkPost({ customerKey:key, action:act });
  }));
}
async function yoyLinkPost(bodyObj){
  try{ const r=await fetch(`${API}/yoy/links`,{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(bodyObj)}); const d=await r.json(); if(!r.ok) throw new Error(d.error||'失敗'); showToast('✅ 已更新對照'); await loadYoyLinks(); if(_yoyReport) renderYoyView(); }
  catch(e){ showToast('❌ '+e.message); }
}
async function openYoyBind(key, raw){
  _yoyBindKey=key;
  $('yoyBindCust').textContent=raw;
  $('yoyBindSearch').value=''; $('yoyBindResults').innerHTML='<div style="color:#9ca3af;padding:8px">載入企業主檔…</div>';
  $('yoyBindOverlay').classList.add('open');
  try{ const r=await fetch(`${API}/admin/companies`); _yoyAllCompanies=r.ok?await r.json():[]; }catch{ _yoyAllCompanies=_yoyAllCompanies||[]; }   // 每次重抓，避免主檔在別處變更後清單陳舊
  renderYoyBindResults('');
  setTimeout(()=>{ const el=$('yoyBindSearch'); if(el) el.focus(); },50);
}
function renderYoyBindResults(q){
  const list=(_yoyAllCompanies||[]).filter(c=>{ if(!q) return true; return ((c.name||'')+(c.taxId||'')).toLowerCase().includes(q.toLowerCase()); }).slice(0,40);
  let html=`<table class="yoy-tbl"><tbody>`;
  html+=list.map(c=>`<tr class="yoy-bind-row" data-id="${escapeHtml(c.id)}" style="cursor:pointer"><td>${escapeHtml(c.name||'')}</td><td style="color:#9ca3af">${escapeHtml(c.taxId||'無統編')}</td></tr>`).join('') || '<tr><td style="color:#9ca3af;padding:8px">無符合的企業主檔</td></tr>';
  html+='</tbody></table>';
  const wrap=$('yoyBindResults'); wrap.innerHTML=html;
  wrap.querySelectorAll('.yoy-bind-row').forEach(tr=>tr.addEventListener('click',()=>{ $('yoyBindOverlay').classList.remove('open'); yoyLinkPost({ customerKey:_yoyBindKey, companyId:tr.dataset.id }); }));
}

(function initYoy(){
  const sa=$('yoyYearA'), sb=$('yoyYearB'), sd=$('yoyDeptSel');
  if(sa) sa.addEventListener('change', renderYoyView);
  if(sb) sb.addEventListener('change', renderYoyView);
  if(sd) sd.addEventListener('change', renderYoyView);
  const cs=$('yoyCustSearch'); if(cs) cs.addEventListener('input', e=>{ _yoyCustFilter=e.target.value; if(_yoyReport) renderYoyCustomerTable($('yoyYearA').value,$('yoyYearB').value,_yoyRows($('yoyYearA').value),_yoyRows($('yoyYearB').value),_yoyYtdIdx); });
  const ib=$('yoyImportBtn'), ifl=$('yoyImportFile');
  if(ib&&ifl){ ib.addEventListener('click',()=>ifl.click()); ifl.addEventListener('change', e=>{ const f=e.target.files[0]; ifl.value=''; if(f) yoyImportPreview(f); }); }
  ['yoyImportClose','yoyImportCancel'].forEach(id=>{ const el=$(id); if(el) el.addEventListener('click',()=>$('yoyImportOverlay').classList.remove('open')); });
  const ic=$('yoyImportConfirm'); if(ic) ic.addEventListener('click', yoyCommitImport);
  const pb=$('yoyPrintBtn'); if(pb) pb.addEventListener('click',()=>window.print());
  // 客戶對照面板（折疊；展開才載入）+ 綁定 modal
  const lt=$('yoyLinksToggle'); if(lt) lt.addEventListener('click',()=>{ _yoyLinksOpen=!_yoyLinksOpen; const w=$('yoyLinksWrap'); if(w) w.style.display=_yoyLinksOpen?'':'none'; const cr=$('yoyLinksCaret'); if(cr) cr.textContent=_yoyLinksOpen?'▾ 收合':'▸ 展開'; if(_yoyLinksOpen) loadYoyLinks(); });
  const bsr=$('yoyBindSearch'); if(bsr) bsr.addEventListener('input', e=>renderYoyBindResults(e.target.value.trim()));
  ['yoyBindClose','yoyBindCancel'].forEach(id=>{ const el=$(id); if(el) el.addEventListener('click',()=>$('yoyBindOverlay').classList.remove('open')); });
})();
