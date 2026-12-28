#!/usr/bin/env node
'use strict';
/**
 * 商機刪除權限檢查（真實 server.js、臨時沙盒帳號與資料）＋變異測試。
 * 規則：商機 owner 本人、其上級主管（與 PUT 商機同一個「可編輯範圍」）、管理員（任何 owner，含已停用／已不存在帳號）可刪；
 *       秘書／行銷／集團PM 不可刪；商機存在但無權 → 403，真的找不到 → 404；
 *       流失商機紀錄的 owner 仍是原 owner、deletedBy 是實際操作者；MA 納管項／任務卡取消與報價單失效照舊。
 *
 *   node scripts/check-opp-delete-permission.js          矩陣＋副作用
 *   OPPDEL_MUT=1 node scripts/check-opp-delete-permission.js   另外跑變異測試（每個變異都必須變紅）
 *   OPPDEL_PORT（預設 3460，須在 3460–3469）
 * 守門：工作樹已有 auth.json／data.json／audit.log.json 時拒絕執行；不含任何帳密（密碼隨機、只在記憶體）。
 */
const fs = require('fs');
const os = require('os');
const path = require('path');
const crypto = require('crypto');
const { spawn } = require('child_process');
const { assertPortFree } = require('./_port-free');

const ROOT = path.join(__dirname, '..');
const PORT = parseInt(process.env.OPPDEL_PORT || '3460', 10);
if ([3000, 3020, 3030].includes(PORT) || (PORT >= 3101 && PORT <= 3161)) { console.log('拒絕：此埠保留給其他 session'); process.exit(2); }
const FILES = ['auth.json', 'data.json', 'audit.log.json', 'mail-outbox.json', 'audit.log.jsonl', 'audit.failed.jsonl', 'contact_audit.json'].map((f) => path.join(ROOT, f));
{
  const g = FILES.filter((f) => /(auth|data|audit.log)\.jsonl?$/.test(f)).filter((f) => fs.existsSync(f));
  if (g.length) { console.log('拒絕：此工作樹已有', g.map((f) => path.basename(f)).join('/'), '（可能是真實資料），請在乾淨的 worktree 執行'); process.exit(2); }
}
const bcrypt = require(path.join(ROOT, 'node_modules', 'bcryptjs'));
let pass = 0, fail = 0;
const failures = [];
function ok(cond, name, extra) { if (cond) pass++; else { fail++; failures.push(name); console.log('  ✗ FAIL:', name, extra === undefined ? '' : '— ' + String(extra).slice(0, 300)); } }
const sleep = (n) => new Promise((r) => setTimeout(r, n));
const PW = 'Od' + crypto.randomBytes(9).toString('hex') + '!Z';
const BASE = `http://localhost:${PORT}`;
const nowIso = new Date().toISOString();
const YEAR = new Date().getFullYear();
const mkUser = (username, role, extra) => Object.assign({ username, displayName: username, role, active: true, password: bcrypt.hashSync(PW, 6), createdAt: nowIso, passwordChangedAt: nowIso, mustChangePassword: false, canSetTargets: false, canDownloadContacts: false, bu: ['ERP'] }, extra || {});

// 組織：m1a(一級,ERP) ← m2a(二級) ← u1；m1a ← u2；m1b(一級,ITS) ← ub；秘書 sec(ERP，原業務)；已停用 old（m2a 的部屬）；幽靈 owner _s_ghost 不在帳號表
const USERS = () => [
  mkUser('_s_adm', 'admin'),
  mkUser('_s_exe', 'executive', { bu: [] }),
  mkUser('_s_m1a', 'manager1'),
  mkUser('_s_m2a', 'manager2', { supervisor: '_s_m1a' }),
  mkUser('_s_u1', 'user', { supervisor: '_s_m2a' }),
  mkUser('_s_u2', 'user', { supervisor: '_s_m1a' }),
  mkUser('_s_old', 'user', { supervisor: '_s_m2a', active: false }),
  mkUser('_s_m1b', 'manager1', { bu: ['ITS'] }),
  mkUser('_s_ub', 'user', { bu: ['ITS'], supervisor: '_s_m1b' }),
  mkUser('_s_sec', 'secretary'),
  mkUser('_s_mkt', 'marketing', { bu: [] }),
  mkUser('_s_pm', 'tecopm', { bu: [] }),
  mkUser('_s_gs', 'groupsales', { bu: [] }),
];
// 矩陣：[操作者, 商機 owner, 預期狀態, 說明]
const CASES = [
  ['_s_u1', '_s_u1', 200, 'owner 自刪'],
  ['_s_m2a', '_s_u1', 200, '二級主管刪部屬'],
  ['_s_m1a', '_s_u1', 200, '一級主管刪間接部屬'],
  ['_s_m1a', '_s_u2', 200, '一級主管刪直屬部屬'],
  ['_s_m2a', '_s_u2', 403, '二級主管刪非自己線的業務'],
  ['_s_m1b', '_s_u1', 403, '他 BU 主管'],
  ['_s_ub', '_s_u1', 403, '同事（他 BU）'],
  ['_s_u2', '_s_u1', 403, '同 BU 同事'],
  ['_s_adm', '_s_u1', 200, '管理員刪一般業務'],
  ['_s_adm', '_s_ub', 200, '管理員刪他 BU 業務'],
  ['_s_adm', '_s_sec', 200, '管理員刪 owner 已是秘書的商機'],
  ['_s_adm', '_s_old', 200, '管理員刪 owner 已停用的商機'],
  ['_s_adm', '_s_ghost', 200, '管理員刪 owner 帳號已不存在的商機'],
  ['_s_m1a', '_s_sec', 200, '同 BU 一級主管刪 owner 已是秘書的商機'],
  ['_s_m1a', '_s_old', 200, '主管刪已停用部屬的商機'],
  ['_s_m1a', '_s_ghost', 403, '主管刪 owner 不存在的商機（只有管理員可）'],
  ['_s_m1b', '_s_sec', 403, '他 BU 一級主管刪秘書商機'],
  ['_s_exe', '_s_u1', 200, '董事長／總經理刪任何人商機'],
  ['_s_exe', '_s_ub', 200, '董事長／總經理刪他 BU 商機'],
  ['_s_sec', '_s_sec', 403, '秘書刪自己名下舊商機（唯讀）'],
  ['_s_sec', '_s_u1', 403, '秘書刪業務商機'],
  ['_s_mkt', '_s_u1', 403, '行銷'],
  ['_s_mkt', '_s_mkt', 403, '行銷刪自己名下'],
  ['_s_pm', '_s_u1', 403, '集團PM'],
  ['_s_gs', '_s_u1', 403, '集團業務刪非部屬商機'],
  ['_s_gs', '_s_gs', 200, '集團業務刪自己的'],
];
const caseId = (i) => 'o-case-' + i;
const mkOpp = (id, owner, extra) => Object.assign({ id, owner, bu: 'ERP', company: '沙盒公司A', contactId: '', contactName: '', category: 'ERP', product: '沙盒商品', amount: '100', expectedDate: YEAR + '-12-31', description: '', stage: 'C', visitId: '', createdAt: nowIso }, extra || {});
function seedFiles() {
  fs.writeFileSync(path.join(ROOT, 'auth.json'), JSON.stringify({ users: USERS() }, null, 2));
  const opps = CASES.map((c, i) => mkOpp(caseId(i), c[1], c[1] === '_s_ub' ? { bu: 'ITS' } : {}));
  opps.push(mkOpp('o-won', '_s_u1', { stage: 'Won', product: 'SAP Public Cloud License' }));
  opps.push(mkOpp('o-won-adm', '_s_u1', { stage: 'Won', product: 'SAP Public Cloud License' }));
  opps.push(mkOpp('o-rep', '_s_u1'));
  const d = {
    contacts: [], companies: [], visits: [], contracts: [], receivables: [], callins: [], keyAccounts: [], quotations: [],
    opportunities: opps,
    maItems: ['o-won', 'o-won-adm'].map((oid) => ({ id: 'ma-' + oid, oppId: oid, owner: '_s_u1', company: '沙盒公司A', product: 'SAP Public Cloud License', status: 'tracking', termKind: 'license', from: YEAR + '-01-01', to: YEAR + '-12-31', history: [] })),
    dealTasks: ['o-won', 'o-won-adm'].map((oid) => ({ id: 'dt-' + oid, oppId: oid, owner: '_s_u1', company: '沙盒公司A', product: 'SAP Public Cloud License', type: 'ma_sign', status: 'open', history: [] })),
  };
  fs.writeFileSync(path.join(ROOT, 'data.json'), JSON.stringify(d, null, 2));
}
const readData = () => JSON.parse(fs.readFileSync(path.join(ROOT, 'data.json'), 'utf8'));
function cleanupFiles() { FILES.forEach((f) => { try { fs.unlinkSync(f); } catch { /* 不存在 */ } }); }

const PRELOAD = path.join(os.tmpdir(), 'oppdel_preload_' + process.pid + '.js');
fs.writeFileSync(PRELOAD, [
  "const Module=require('module'),path=require('path');const orig=Module.prototype._compile;",
  "Module.prototype._compile=function(content,filename){const raw=process.env.OPPDEL_MUT_SPEC;",
  "if(raw){const m=JSON.parse(raw);if(path.resolve(filename)===path.resolve(process.env.OPPDEL_ROOT,m.file)){for(const e of m.edits){if(!content.includes(e.find))throw new Error('MUTATION ANCHOR MISSING: '+e.find.slice(0,60));content=content.replace(e.find,()=>e.rep);}}}",
  "return orig.call(this,content,filename);};",
].join('\n') + '\n');
let child = null, childPid = null;
async function startServer(mut) {
  const env = Object.assign({}, process.env, { PORT: String(PORT), JWT_SECRET: crypto.randomBytes(24).toString('hex'), SESSION_BACKEND: 'jwt', DB_BACKEND: 'json', NODE_ENV: 'development', ALLOWED_ORIGINS: BASE, OPP_REQUIRE_CONTACT: '0', MA_TRACKING: '1' });
  for (const k of ['DATABASE_URL', 'MAIL_MODE', 'VERCEL', 'AUDIT_EVENTS_TABLE', 'QUOTE_FLOW_ENGINE', 'QUOTE_FLOW_DESIGNER', 'FEATURE_GUARD_MODE', 'OPPDEL_MUT_SPEC']) delete env[k];
  if (mut && mut.file) { env.OPPDEL_MUT_SPEC = JSON.stringify(mut); env.OPPDEL_ROOT = ROOT; }
  await assertPortFree(PORT);
  child = spawn(process.execPath, ['-r', PRELOAD, path.join(ROOT, 'server.js')], { cwd: ROOT, env, stdio: ['ignore', 'pipe', 'pipe'] });
  childPid = child.pid;
  let out = '';
  child.stdout.on('data', (d) => { out += d; }); child.stderr.on('data', (d) => { out += d; });
  for (let i = 0; i < 100; i++) {
    await sleep(250);
    try { const r = await fetch(BASE + '/login.html'); if (r.ok) return; } catch { /* 尚未起來 */ }
    if (child.exitCode !== null) throw new Error('伺服器提前結束：' + out.slice(-600));
  }
  throw new Error('伺服器啟動逾時：' + out.slice(-600));
}
async function stopServer() {
  if (!child) return;
  try { process.kill(childPid); } catch { /* 已結束 */ }
  for (let i = 0; i < 30 && child.exitCode === null; i++) await sleep(100);
  child = null; await sleep(300);
}
let jar = {};
async function freshServer(mut) { await stopServer(); cleanupFiles(); seedFiles(); await startServer(mut); jar = {}; }
async function login(who) {
  const res = await fetch(BASE + '/api/login', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ username: who, password: PW }) });
  if (res.status === 200) jar[who] = (res.headers.getSetCookie ? res.headers.getSetCookie() : []).map((c) => c.split(';')[0]).join('; ');
  return res.status;
}
async function http(who, method, url, body) {
  const h = { 'Content-Type': 'application/json' };
  if (who && jar[who]) h.Cookie = jar[who];
  const res = await fetch(BASE + url, { method, headers: h, body: body === undefined ? undefined : JSON.stringify(body) });
  let json = null; try { json = await res.json(); } catch { /* 非 JSON */ }
  return { status: res.status, json };
}
const REASON = '價格：沙盒測試';

async function runMain() {
  await freshServer();
  for (const u of USERS()) { const s = await login(u.username); if (u.active !== false) ok(s === 200, '登入 ' + u.username, s); }
  console.log('[矩陣] 操作者 × 商機 owner');
  for (let i = 0; i < CASES.length; i++) {
    const [who, owner, exp, why] = CASES[i];
    const r = await http(who, 'DELETE', '/api/opportunities/' + caseId(i), { deleteReason: REASON });
    ok(r.status === exp, `M${i} ${why}（${who}→${owner}）預期 ${exp}`, `得到 ${r.status} ${JSON.stringify(r.json)}`);
    const d = readData();
    const still = d.opportunities.some((o) => o.id === caseId(i));
    const lost = (d.lostOpportunities || []).find((o) => o.id === caseId(i));
    if (exp === 200) {
      ok(!still && lost, `M${i} 已搬進流失清單`);
      ok(lost && lost.owner === owner, `M${i} 流失紀錄 owner 仍是原 owner`, lost && lost.owner);
      ok(lost && lost.deletedBy === who, `M${i} deletedBy 是實際操作者`, lost && lost.deletedBy);
      ok(lost && lost.deleteReason === REASON, `M${i} 刪除原因保留`);
      ok(JSON.stringify(r.json) === JSON.stringify({ success: true, invalidatedQuotes: 0 }), `M${i} 回應本文不變`, JSON.stringify(r.json));
    } else {
      ok(still && !lost, `M${i} 被拒後商機原封不動`);
      if (who !== '_s_pm') ok(r.json && r.json.error === (exp === 403 ? '您沒有刪除此商機的權限' : '找不到此商機'), `M${i} 錯誤訊息`, r.json && r.json.error);
    }
  }
  console.log('[找不到] 不存在 id／重複刪除');
  let r = await http('_s_adm', 'DELETE', '/api/opportunities/o-nope', { deleteReason: REASON });
  ok(r.status === 404 && r.json.error === '找不到此商機', '不存在 id → 404', r.status);
  r = await http('_s_adm', 'DELETE', '/api/opportunities/' + caseId(8), { deleteReason: REASON });
  ok(r.status === 404, '重複刪除（已被刪）→ 404', r.status);
  r = await http('_s_u1', 'DELETE', '/api/opportunities/o-rep', { deleteReason: '其他：' });
  ok(r.status === 400, '原因選「其他」未補說明 → 400（行為不變）', r.status);
  console.log('[副作用] Won＋MA 納管項／任務卡；稽核；流失商機篩選');
  for (const [who, oid] of [['_s_u1', 'o-won'], ['_s_adm', 'o-won-adm']]) {
    r = await http(who, 'DELETE', '/api/opportunities/' + oid, { deleteReason: REASON });
    ok(r.status === 200, `Won 商機由 ${who} 刪除 200`, r.status);
    const d = readData();
    const it = (d.maItems || []).find((x) => x.oppId === oid), tk = (d.dealTasks || []).find((x) => x.oppId === oid);
    ok(it && it.status === 'void', `${oid} MA 納管項作廢`, it && it.status);
    ok(tk && tk.status === 'cancelled', `${oid} 任務卡取消`, tk && tk.status);
    ok(it && it.owner === '_s_u1' && tk && tk.owner === '_s_u1', `${oid} 納管項／任務卡仍屬原 owner`);
    const lost = (d.lostOpportunities || []).find((o) => o.id === oid);
    ok(lost && lost.owner === '_s_u1' && lost.deletedBy === who && lost.stage === 'Won', `${oid} 流失紀錄 owner／deletedBy／stage`);
  }
  const logs = await http('_s_adm', 'GET', '/api/admin/logs');
  const arr = Array.isArray(logs.json) ? logs.json : [];
  const dels = arr.filter((l) => l.action === 'DELETE_OPP');
  ok(dels.some((l) => l.user === '_s_adm' || l.username === '_s_adm' || l.operator === '_s_adm'), '稽核 DELETE_OPP 記操作者（管理員）', JSON.stringify(dels[0] || {}).slice(0, 200));
  ok(dels.length >= 15, '稽核筆數', dels.length);
  const lostAdm = await http('_s_adm', 'GET', '/api/lost-opportunities');
  ok(Array.isArray(lostAdm.json) && lostAdm.json.some((o) => o.id === caseId(10) && o.owner === '_s_sec'), '管理員流失清單看得到秘書舊商機（owner 不變）');
  const lostM1 = await http('_s_m1a', 'GET', '/api/lost-opportunities');
  ok(Array.isArray(lostM1.json) && lostM1.json.some((o) => o.id === caseId(1) && o.owner === '_s_u1'), '主管流失清單看得到被刪部屬商機，歸屬仍是部屬');
  const lostU1 = await http('_s_u1', 'GET', '/api/lost-opportunities');
  ok(Array.isArray(lostU1.json) && lostU1.json.some((o) => o.id === caseId(1)), '原 owner 的流失清單看得到被主管刪掉的商機');
  await stopServer();
}

const MUTS = [
  ['拿掉管理員判斷', { file: 'server.js', edits: [{ find: "if (role === 'admin') return true;", rep: '' }] }],
  ['拿掉主管判斷（只剩 owner 本人）', { file: 'server.js', edits: [{ find: 'return getEditableOwners(req).includes(opp.owner);', rep: 'return false;' }] }],
  ['讓秘書／行銷可刪（拿掉角色白名單）', { file: 'server.js', edits: [{ find: "if (!OPP_DELETE_ROLES.includes(role)) return false;", rep: '' }] }],
  ['流失紀錄 deletedBy 記成原 owner', { file: 'server.js', edits: [{ find: 'deletedBy: owner,', rep: 'deletedBy: opp.owner,' }] }],
  ['移除商機改回只認操作者＝owner（admin／主管刪完商機還在）', { file: 'server.js', edits: [{ find: 'data.opportunities = data.opportunities.filter(o => o !== opp);', rep: 'data.opportunities = data.opportunities.filter(o => !(o.id === req.params.id && o.owner === owner));' }] }],
];
async function runMut() {
  console.log('[變異測試] 每個變異都必須讓檢查變紅');
  for (const [name, spec] of MUTS) {
    const before = fail;
    const origLog = console.log; console.log = () => {};
    try {
      await freshServer(spec);
      for (const u of USERS()) await login(u.username);
      for (let i = 0; i < CASES.length; i++) {
        const [who, owner, exp] = CASES[i];
        const r = await http(who, 'DELETE', '/api/opportunities/' + caseId(i), { deleteReason: REASON });
        const lost = (readData().lostOpportunities || []).find((o) => o.id === caseId(i));
        const bad = r.status !== exp || (exp === 200 && (!lost || lost.deletedBy !== who || lost.owner !== owner)) || (exp === 200 && readData().opportunities.some((o) => o.id === caseId(i)));
        if (bad) { fail++; failures.push('變異：' + name); break; }
      }
    } catch (e) { console.log = origLog; console.log('  變異 ' + name + ' 啟動失敗：' + e.message); fail++; }
    console.log = origLog;
    const red = fail > before;
    // 變異「變紅」是期望：把紅燈換成通過，沒紅才算失敗
    if (red) { fail = before; failures.length = Math.max(0, failures.length - 1); pass++; console.log('  ✓ 變紅（符合預期）：' + name); }
    else { fail++; failures.push('變異沒變紅：' + name); console.log('  ✗ 變異沒有變紅：' + name); }
  }
  await stopServer();
}

(async () => {
  try {
    await runMain();
    if (process.env.OPPDEL_MUT === '1') await runMut();
  } catch (e) { fail++; failures.push('例外：' + e.message); console.log('例外：', e.stack || e.message); }
  finally { await stopServer(); cleanupFiles(); try { fs.unlinkSync(PRELOAD); } catch { /* 無 */ } }
  console.log(`\n通過 ${pass}／失敗 ${fail}`);
  if (fail) console.log('失敗項目：', failures.join('；'));
  process.exit(fail ? 1 : 0);
})();
