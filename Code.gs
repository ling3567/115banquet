/**
 * 115/12/29 教學年終感謝餐會 — 桌號查詢＋報到＋抽獎登錄＋抽獎 後端 (Google Apps Script)
 *
 * 綁定在「餐會系統資料」Google 試算表上（擴充功能 → Apps Script）。
 * 工作表：名單 / 獎項 / 中獎紀錄（欄位見 HEADERS）。
 * 所有 API 一律用 GET（避開 GAS POST 轉址問題）。
 *
 * 第一次使用：
 *   1. 執行 setup()，授權後會建立缺少的工作表，並設定工作人員密碼（預設 1229）。
 *   2. 部署 → 新增部署作業 → 網頁應用程式；執行身分：我；存取權：所有人。
 *   3. 把網址貼到 index.html 最上方 CONFIG.GAS_URL。
 *
 * 抽獎資格：必須「抽獎登錄」過（與會者用手機自行登錄，或報到處代為登錄），
 *           「可抽獎」不是 N，而且還沒中過獎（含未到重抽）。
 *
 * 身分別名額（選用）：「獎項」工作表可加「院內同仁名額」「標準化病人名額」兩欄
 *   （執行一次 upgrade() 會自動補上欄位）。填了就是該身分別的「保障名額」：
 *   例：普獎 名額 10、院內同仁名額 8、標準化病人名額 2 → 一定是 8 位同仁＋2 位 SP。
 *   只填一欄（如 SP 2）→ 至少 2 位 SP，其餘名額大家一起抽。兩欄都空白＝不分身分。
 *   某身分別登錄人數不足時，空出的名額由另一身分別遞補，不會卡住。
 * 抽獎頁可再選「本輪抽：全部／院內同仁／標準化病人」，在名額允許範圍內只抽該身分。
 */

const SHEET_ID = '';            // 留空＝使用綁定的試算表；若為獨立專案請填試算表 ID
const TZ = 'Asia/Taipei';
const DEFAULT_KEY = '1229';     // 工作人員密碼（報到、抽獎頁使用）

// 抽獎登錄開放時間（「自動」模式時使用）；抽獎頁可手動改成「開放」或「截止」
const REG_START = '2026/12/23 17:00';
const REG_END   = '2026/12/29 22:00';

const TYPES = { staff: '院內同仁', sp: '標準化病人' };
const TYPE_KEYS = ['staff', 'sp'];
const QUOTA_COLS = { staff: '院內同仁名額', sp: '標準化病人名額' };   // 「獎項」選用欄位

const HEADERS = {
  '名單':     ['編號', '人事號', '桌號', '分桌', '姓名', '職稱', '單位', '葷素', '可抽獎', '報到時間', '抽獎登錄', '備註'],
  '獎項':     ['順序', '獎項', '獎品', '名額', '提供者'],
  '中獎紀錄': ['ID', '時間', '獎項', '編號', '姓名', '單位', '桌號', '狀態'],
};

/* ---------------- 入口 ---------------- */

function doGet(e) {
  const p = (e && e.parameter) || {};
  let out;
  try {
    out = route_(p);
  } catch (err) {
    out = { ok: false, error: String((err && err.message) || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out))
    .setMimeType(ContentService.MimeType.JSON);
}

function route_(p) {
  switch (p.action) {
    // 公開
    case 'find':      return find_(p.q);
    case 'ping':      return { ok: true };   // 首頁開啟時先喚醒伺服器，讓第一次查詢更快
    case 'regstatus': return regStatus_();
    case 'register':  return register_(p);
    // 工作人員
    case 'auth':      requireKey_(p); return { ok: true };
    case 'list':      requireKey_(p); return list_();
    case 'checkin':   requireKey_(p); return setCheckin_(p.id, true);
    case 'uncheckin': requireKey_(p); return setCheckin_(p.id, false);
    case 'walkin':    requireKey_(p); return walkin_(p);
    case 'staffreg':  requireKey_(p); return withLock_(() => markRegistered_(p.id, true));
    case 'setreg':    requireKey_(p); return setRegMode_(p.mode);
    case 'lottery':   requireKey_(p); return lottery_();
    case 'draw':      requireKey_(p); return withLock_(() => drawInner_(p.prize, Number(p.n || 1), p.type));
    case 'confirm':   requireKey_(p); return withLock_(() => setWinnerStatus_(p.wid, '已領獎'));
    case 'redraw':    requireKey_(p); return withLock_(() => redrawInner_(p.wid));
    default:          return { ok: false, error: 'unknown action' };
  }
}

/* ---------------- 設定 ---------------- */

function setup() {
  const ss = ss_();
  Object.keys(HEADERS).forEach(name => {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, HEADERS[name].length).setValues([HEADERS[name]]).setFontWeight('bold');
      sh.setFrozenRows(1);
    }
  });
  const props = PropertiesService.getScriptProperties();
  props.setProperty('STAFF_KEY', DEFAULT_KEY);
  if (!props.getProperty('REG_MODE')) props.setProperty('REG_MODE', 'auto');
  upgrade();
  Logger.log('完成：工作表已就緒，工作人員密碼＝' + DEFAULT_KEY);
}

// 在「獎項」工作表補上身分別名額欄位（已存在就略過；不動其他資料）
function upgrade() {
  const sh = ss_().getSheetByName('獎項');
  if (!sh || sh.getLastRow() === 0) return;
  const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(h => String(h).trim());
  TYPE_KEYS.forEach(k => {
    if (head.indexOf(QUOTA_COLS[k]) < 0) {
      head.push(QUOTA_COLS[k]);
      sh.getRange(1, head.length).setValue(QUOTA_COLS[k]).setFontWeight('bold');
    }
  });
  Logger.log('「獎項」欄位：' + head.join('、'));
}

// 工作人員密碼請到「專案設定 → 指令碼屬性」把 STAFF_KEY 改成 8 碼以上、不好猜的密碼
// （不要寫在程式碼裡，程式碼放在 GitHub 上別人看得到）。
function requireKey_(p) {
  const key = PropertiesService.getScriptProperties().getProperty('STAFF_KEY') || DEFAULT_KEY;
  if (String(p.key || '') !== String(key)) {
    Utilities.sleep(2000);   // 密碼錯誤時延遲回應，讓人無法快速一直猜
    throw new Error('密碼錯誤');
  }
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try { return fn(); } finally { lock.releaseLock(); }
}

/* ---------------- 讀寫工具 ---------------- */

function ss_() {
  return SHEET_ID ? SpreadsheetApp.openById(SHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
}

function table_(name) {
  const sh = ss_().getSheetByName(name);
  if (!sh) throw new Error('找不到工作表：' + name + '（請先執行 setup）');
  const values = sh.getDataRange().getValues();
  const head = values.shift().map(String);
  const col = {};
  head.forEach((h, i) => { col[h.trim()] = i; });
  HEADERS[name].forEach(h => { if (!(h in col)) throw new Error(name + ' 缺少欄位：' + h); });
  return { sh, head, col, rows: values };
}

function str_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, TZ, 'yyyy/MM/dd HH:mm:ss');
  return v === null || v === undefined ? '' : String(v).trim();
}
function now_() { return Utilities.formatDate(new Date(), TZ, 'yyyy/MM/dd HH:mm:ss'); }
function norm_(s) { return str_(s).replace(/\s+/g, ''); }
function normPid_(s) { return norm_(s).toUpperCase().replace(/^0+/, ''); }

// 院內造字（Unicode 私用區）在手機上打不出來：比對姓名時把造字位置當成「任何字」
function isPua_(ch) { const c = ch.codePointAt(0); return c >= 0xE000 && c <= 0xF8FF; }
function nameMatch_(stored, input) {
  const a = Array.from(norm_(stored)), b = Array.from(norm_(input));
  if (!a.length || a.length !== b.length) return false;
  return a.every((ch, i) => ch === b[i] || isPua_(ch));
}

function setCell_(t, i, header, value) {
  t.sh.getRange(i + 2, t.col[header] + 1).setNumberFormat('@').setValue(value);
  t.rows[i][t.col[header]] = value;
}

function typeOf_(table) { return str_(table) === 'SP' ? 'sp' : 'staff'; }

function person_(t, r) {
  const c = t.col;
  return {
    type: typeOf_(r[c['桌號']]),
    id: str_(r[c['編號']]),
    pid: str_(r[c['人事號']]),
    table: str_(r[c['桌號']]),
    group: str_(r[c['分桌']]),
    name: str_(r[c['姓名']]),
    title: str_(r[c['職稱']]),
    unit: str_(r[c['單位']]),
    diet: str_(r[c['葷素']]),
    eligible: str_(r[c['可抽獎']]).toUpperCase() !== 'N',
    checkin: str_(r[c['報到時間']]),
    reg: str_(r[c['抽獎登錄']]),
    note: str_(r[c['備註']]),
  };
}

function people_() {
  const t = table_('名單');
  return t.rows.map(r => person_(t, r)).filter(p => p.name);
}

/* ---------------- 查詢快取（加快桌號查詢） ----------------
   桌號查詢只需要「姓名、單位、桌號」，先存在快取裡（最多 10 分鐘），
   查詢時就不必每次打開試算表讀整張名單。
   ・工作人員頁每次同步名單時順便更新快取
   ・臨時出席新增人員、或手動編輯試算表時，自動清除快取
   ・若要立即生效，也可在編輯器執行 clearCache() */
const FIND_CACHE_KEY = 'findIndex_v1';
const FIND_CACHE_SEC = 600;

function cacheFindIndex_(people) {
  const idx = people.filter(p => p.table !== 'SP').map(p => [p.name, p.unit, p.table]);
  try { CacheService.getScriptCache().put(FIND_CACHE_KEY, JSON.stringify(idx), FIND_CACHE_SEC); } catch (e) {}
  return idx;
}

function findIndex_() {
  try {
    const hit = CacheService.getScriptCache().get(FIND_CACHE_KEY);
    if (hit) return JSON.parse(hit);
  } catch (e) {}
  return cacheFindIndex_(people_());
}

function clearCache() {
  CacheService.getScriptCache().remove(FIND_CACHE_KEY);
}

// 手動編輯試算表時自動清除快取（簡易觸發條件，不需另外設定）
function onEdit(e) {
  try { clearCache(); } catch (err) {}
}

/* ---------------- 桌號查詢（公開） ---------------- */

function find_(q) {
  q = norm_(q);
  if (q.length < 2) return { ok: false, error: '請輸入完整姓名（至少 2 個字）' };
  const results = findIndex_()
    .filter(([name]) => norm_(name).indexOf(q) >= 0)
    .slice(0, 10)
    .map(([name, unit, table]) => ({ name, unit, table }));
  return { ok: true, results };
}

/* ---------------- 抽獎登錄（公開） ---------------- */

function regMode_() {
  return PropertiesService.getScriptProperties().getProperty('REG_MODE') || 'auto';
}

function parseTime_(s) {
  const m = /^(\d{4})\/(\d{1,2})\/(\d{1,2})\s+(\d{1,2}):(\d{2})$/.exec(s);
  // 台灣時間 → UTC
  return new Date(Date.UTC(+m[1], +m[2] - 1, +m[3], +m[4] - 8, +m[5]));
}

function regStatus_() {
  const mode = regMode_();
  const now = new Date();
  let open, msg = '';
  if (mode === 'open') open = true;
  else if (mode === 'closed') { open = false; msg = '摸彩登錄已截止，感謝您的參與！'; }
  else {
    const s = parseTime_(REG_START), e = parseTime_(REG_END);
    open = now >= s && now <= e;
    if (now < s) msg = '摸彩登錄將於 ' + REG_START.slice(5) + ' 開放，敬請期待！';
    if (now > e) msg = '摸彩登錄已截止，感謝您的參與！';
  }
  return { ok: true, open, mode, msg, start: REG_START, end: REG_END };
}

function setRegMode_(mode) {
  if (['auto', 'open', 'closed'].indexOf(mode) < 0) throw new Error('模式錯誤');
  PropertiesService.getScriptProperties().setProperty('REG_MODE', mode);
  return regStatus_();
}

// 把第 i 列標記為已登錄；回傳給前端的資料只有姓名、桌號
function markRow_(t, i) {
  const p = person_(t, t.rows[i]);
  if (!p.eligible) return { ok: true, excluded: true, name: p.name };
  if (p.reg) return { ok: true, already: true, name: p.name, table: p.table };
  setCell_(t, i, '抽獎登錄', now_());
  return { ok: true, name: p.name, table: p.table, id: p.id };
}

function markRegistered_(id) {
  const t = table_('名單');
  const i = t.rows.findIndex(r => str_(r[t.col['編號']]) === str_(id));
  if (i < 0) throw new Error('找不到此人（編號 ' + id + '）');
  const r = markRow_(t, i);
  r.person = person_(t, t.rows[i]);
  return r;
}

function register_(p) {
  const st = regStatus_();
  if (!st.open) throw new Error(st.msg || '目前未開放登錄');
  const type = str_(p.type);
  const name = norm_(p.name);
  if (Array.from(name).length < 2 || Array.from(name).length > 10) throw new Error('請輸入完整姓名');

  return withLock_(() => {
    const t = table_('名單');
    const c = t.col;

    if (type === 'staff') {
      const pid = normPid_(p.pid);
      if (!pid) throw new Error('請輸入人事號');
      const byPid = t.rows.map((r, i) => i).filter(i => normPid_(t.rows[i][c['人事號']]) === pid);
      const i = byPid.find(k => nameMatch_(t.rows[k][c['姓名']], name));
      if (i === undefined) {
        if (byPid.length) throw new Error('人事號與姓名不符，請再確認一次');
        throw new Error('查無您的出席資料，請至報到處由工作人員協助登錄');
      }
      return markRow_(t, i);
    }

    if (type === 'sp') {
      const exist = t.rows.findIndex(r => str_(r[c['桌號']]) === 'SP' && norm_(r[c['姓名']]) === name);
      if (exist >= 0) return markRow_(t, exist);
      let n = 0;
      t.rows.forEach(r => {
        const m = /^S(\d+)$/.exec(str_(r[c['編號']]));
        if (m) n = Math.max(n, Number(m[1]));
      });
      const row = new Array(t.head.length).fill('');
      row[c['編號']] = 'S' + String(n + 1).padStart(3, '0');
      row[c['桌號']] = 'SP';
      row[c['分桌']] = '標準化病人';
      row[c['姓名']] = name;
      row[c['單位']] = '標準化病人';
      row[c['可抽獎']] = 'Y';
      row[c['備註']] = '自行登錄';
      t.sh.getRange(t.sh.getLastRow() + 1, 1, 1, row.length).setNumberFormat('@').setValues([row]);
      t.rows.push(row);
      return markRow_(t, t.rows.length - 1);
    }

    throw new Error('請選擇身分別');
  });
}

/* ---------------- 報到 ---------------- */

function list_() {
  const people = people_();
  cacheFindIndex_(people);
  return { ok: true, people, time: now_(), reg: regStatus_() };
}

function setCheckin_(id, on) {
  return withLock_(() => {
    const t = table_('名單');
    const i = t.rows.findIndex(r => str_(r[t.col['編號']]) === str_(id));
    if (i < 0) throw new Error('找不到此人（編號 ' + id + '）');
    setCell_(t, i, '報到時間', on ? (str_(t.rows[i][t.col['報到時間']]) || now_()) : '');
    return { ok: true, person: person_(t, t.rows[i]) };
  });
}

function walkin_(p) {
  const name = str_(p.name);
  if (!name) throw new Error('請輸入姓名');
  return withLock_(() => {
    const t = table_('名單');
    let n = 0;
    t.rows.forEach(r => {
      const m = /^W(\d+)$/.exec(str_(r[t.col['編號']]));
      if (m) n = Math.max(n, Number(m[1]));
    });
    const row = new Array(t.head.length).fill('');
    row[t.col['編號']] = 'W' + String(n + 1).padStart(3, '0');
    row[t.col['人事號']] = str_(p.pid);
    row[t.col['桌號']] = str_(p.table) || '3';
    row[t.col['分桌']] = '臨時出席';
    row[t.col['姓名']] = name;
    row[t.col['單位']] = str_(p.unit);
    row[t.col['葷素']] = str_(p.diet) || '葷';
    row[t.col['可抽獎']] = 'Y';
    row[t.col['報到時間']] = now_();
    row[t.col['備註']] = '現場新增';
    t.sh.getRange(t.sh.getLastRow() + 1, 1, 1, row.length).setNumberFormat('@').setValues([row]);
    t.rows.push(row);
    clearCache();
    return { ok: true, person: person_(t, row) };
  });
}

/* ---------------- 抽獎 ---------------- */

function prizes_() {
  const t = table_('獎項');
  const quotaOf = (r, k) => (QUOTA_COLS[k] in t.col) ? Math.max(0, Number(r[t.col[QUOTA_COLS[k]]]) || 0) : 0;
  return t.rows
    .filter(r => str_(r[t.col['獎項']]))
    .map(r => ({
      order: Number(r[t.col['順序']]) || 0,
      name: str_(r[t.col['獎項']]),
      item: str_(r[t.col['獎品']]),
      quota: Number(r[t.col['名額']]) || 0,
      sponsor: str_(r[t.col['提供者']]),
      quotaBy: { staff: quotaOf(r, 'staff'), sp: quotaOf(r, 'sp') },
    }))
    .sort((a, b) => a.order - b.order);
}

function winners_() {
  const t = table_('中獎紀錄');
  const c = t.col;
  return t.rows.filter(r => str_(r[c['ID']])).map(r => ({
    wid: str_(r[c['ID']]),
    time: str_(r[c['時間']]),
    prize: str_(r[c['獎項']]),
    id: str_(r[c['編號']]),
    name: str_(r[c['姓名']]),
    unit: str_(r[c['單位']]),
    table: str_(r[c['桌號']]),
    type: typeOf_(r[c['桌號']]),
    status: str_(r[c['狀態']]),
  }));
}

function lotteryState_() {
  const people = people_();
  const winners = winners_();
  const used = {};
  winners.forEach(w => { used[w.id] = true; });   // 抽中過（含未到）就不再抽
  const pool = people.filter(p => p.reg && p.eligible && !used[p.id]);
  const poolBy = { staff: pool.filter(p => p.type === 'staff').length, sp: pool.filter(p => p.type === 'sp').length };
  const prizes = prizes_().map(pr => {
    const won = winners.filter(w => w.prize === pr.name && w.status !== '未到重抽');
    const drawnBy = { staff: won.filter(w => w.type === 'staff').length, sp: won.filter(w => w.type === 'sp').length };
    const out = Object.assign(pr, { drawn: won.length, drawnBy, left: Math.max(0, pr.quota - won.length) });
    // 目前最多還能抽幾位（全部／只抽某身分）
    out.availBy = { all: countAvail_(out, poolBy, ''), staff: countAvail_(out, poolBy, 'staff'), sp: countAvail_(out, poolBy, 'sp') };
    if (pr.quotaBy.staff + pr.quotaBy.sp > pr.quota) out.warn = '身分別名額合計超過總名額，請檢查「獎項」工作表';
    return out;
  });
  return { pool, poolBy, prizes, winners, registered: people.filter(p => p.reg).length };
}

/*
 * 依身分別保障名額抽出 n 位（only＝'staff'／'sp'／'' 全部）。
 * 每次抽一位：先算各身分「目前還能抽」的上限（＝剩餘名額 − 另一身分尚未抽滿、且有人可遞補的保障名額），
 * 再從所有符合的人當中平均隨機抽出，所以每個人的機會相同。
 */
function pickWinners_(prize, pool, n, only) {
  const drawn = { staff: prize.drawnBy.staff, sp: prize.drawnBy.sp };
  const rest = { staff: pool.filter(p => p.type === 'staff'), sp: pool.filter(p => p.type === 'sp') };
  let left = prize.left;
  const picks = [];
  const cap = k => left - TYPE_KEYS.filter(u => u !== k)
    .reduce((s, u) => s + Math.min(Math.max(0, prize.quotaBy[u] - drawn[u]), rest[u].length), 0);
  while (picks.length < n && left > 0) {
    const ok = TYPE_KEYS.filter(k => (!only || k === only) && rest[k].length && cap(k) > 0);
    if (!ok.length) break;
    const cand = ok.reduce((a, k) => a.concat(rest[k]), []);
    const p = cand[Math.floor(Math.random() * cand.length)];
    rest[p.type].splice(rest[p.type].indexOf(p), 1);
    drawn[p.type]++; left--; picks.push(p);
  }
  return picks;
}

function countAvail_(prize, poolBy, only) {
  const fake = [];
  TYPE_KEYS.forEach(k => { for (let i = 0; i < poolBy[k]; i++) fake.push({ type: k }); });
  return pickWinners_(prize, fake, prize.left, only).length;
}

function lottery_() {
  const s = lotteryState_();
  return {
    ok: true,
    prizes: s.prizes,
    winners: s.winners,
    poolNames: s.pool.map(p => p.name),
    poolNamesBy: { staff: s.pool.filter(p => p.type === 'staff').map(p => p.name), sp: s.pool.filter(p => p.type === 'sp').map(p => p.name) },
    poolCount: s.pool.length,
    poolBy: s.poolBy,
    registered: s.registered,
    reg: regStatus_(),
  };
}

function drawInner_(prizeName, n, type) {
  const only = TYPES[type] ? type : '';                 // 'all' 或空白＝不限身分
  const s = lotteryState_();
  const prize = s.prizes.find(p => p.name === prizeName);
  if (!prize) throw new Error('找不到獎項：' + prizeName);
  if (prize.left <= 0) throw new Error(prizeName + ' 名額已抽完');
  n = Math.min(Math.max(1, n || 1), prize.left);
  if (!s.pool.length) throw new Error('目前沒有可抽獎的人（須已完成摸彩登錄且未中過獎）');

  const picks = pickWinners_(prize, s.pool, n, only);
  if (!picks.length) {
    throw new Error(only ? prizeName + '：' + TYPES[only] + '已無可抽名額或可抽人選（其餘名額保留給另一身分別）'
                         : '目前沒有可抽獎的人（須已完成摸彩登錄且未中過獎）');
  }
  const t = table_('中獎紀錄');
  const stamp = now_();
  const ids = [];
  const added = picks.map((p, k) => {
    const wid = 'L' + Date.now().toString(36) + k + Math.floor(Math.random() * 1e4);
    ids.push(wid);
    const row = new Array(t.head.length).fill('');
    row[t.col['ID']] = wid;
    row[t.col['時間']] = stamp;
    row[t.col['獎項']] = prize.name;
    row[t.col['編號']] = p.id;
    row[t.col['姓名']] = p.name;
    row[t.col['單位']] = p.unit;
    row[t.col['桌號']] = p.table;
    row[t.col['狀態']] = '待確認';
    return row;
  });
  t.sh.getRange(t.sh.getLastRow() + 1, 1, added.length, t.head.length).setNumberFormat('@').setValues(added);
  const result = lottery_();
  result.drawn = ids.map(id => result.winners.find(w => w.wid === id));
  return result;
}

function setWinnerStatus_(wid, status) {
  const t = table_('中獎紀錄');
  const i = t.rows.findIndex(r => str_(r[t.col['ID']]) === str_(wid));
  if (i < 0) throw new Error('找不到中獎紀錄');
  t.sh.getRange(i + 2, t.col['狀態'] + 1).setValue(status);
  return { ok: true, prize: str_(t.rows[i][t.col['獎項']]), type: typeOf_(t.rows[i][t.col['桌號']]) };
}

// 未到重抽：優先從同一身分別遞補；該身分已無人可抽時，改由不限身分遞補
function redrawInner_(wid) {
  const r = setWinnerStatus_(wid, '未到重抽');
  try { return drawInner_(r.prize, 1, r.type); }
  catch (err) { return drawInner_(r.prize, 1, ''); }
}
