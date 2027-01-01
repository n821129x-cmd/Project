/**
 * 每日工作追蹤系統｜Google 試算表 ＋ Apps Script
 *
 * 第一次使用：
 *   1. 試算表選單「代辦系統 → ① 初始化工作表」
 *   2. 在「人員」分頁填姓名、角色（主管／員工）、Email
 *   3. 部署 → 新增部署作業 → 網頁應用程式，把網址貼到「設定」分頁的「系統網址」
 *   4. 選單「代辦系統 → ② 安裝自動排程」
 *
 * 登入：
 *   帳號密碼寫在「人員」分頁的「帳號」「密碼」欄；預設管理者帳號 n821129x／n821129x
 *
 * 權限：
 *   主管：指派、轉派、確認完成、退回、刪除、看全部與統計圖表
 *   員工：自行新增工作、開始、回報、提報完成（送主管確認），只看得到自己的工作
 */

const SHEET = { PEOPLE: '人員', TASKS: '代辦事項', LOG: '回報歷程', CONFIG: '設定', REPORTS: '日報', LEAVES: '請假', EVENTS: '行事曆', PROJECTS: '專案', RECUR: '週期工作' };
const REPORT_COLS = ['日期', '姓名', '寄出時間', '回報說明', 'AI摘要', '工作數'];
const RECUR_COLS = ['編號', '頻率', '星期', '每月日', '期限天數', '開始日', '結束日', '承辦人', '類型', '專案', '工作內容', '連結', '寄信通知', '完成通知', '建立者', '狀態', '上次建立', '建立時間'];
const LEAVE_COLS = ['ID', '姓名', '開始日期', '結束日期', '時段', '假別', '原因', '登記人', '登記時間'];
const EVENT_COLS = ['ID', '日期', '結束日期', '開始時間', '結束時間', '行程', '地點', '參與者', '說明', '建立人', '建立時間'];
const PROJECT_COLS = ['案號', '專案名稱', '狀態', '備註'];
const OTHER_PROJECT = '其他交辦事項';
const DEFAULT_PROJECTS = [
  ['TSD115004', '建築模組化推廣計畫(二)'],
  ['TSD113001', '113年至114年圖資倉儲管理系統維運及圖資管理勞務服務案'],
  ['TSD111011', '桃園圖資案三期'],
  ['TSD113003', '桃園圖資案四期'],
  ['TSD114015', '桃園平台四期'],
  ['TSD114001', '桃園平台三期'],
  ['TSD111004', '中欣開發(維管系統)'],
  ['TSD114008', '南港機場案2'],
  ['TSD113007', '住都中心平台建置顧問案'],
  ['TSD113018', '台電工程減碳研究案(台電研究所)'],
  ['TSD115006', '循環建築設計整合標準化及數位化評估之研究建構結合生命週期成本 (LCC) 之循環建築整合評估模式'],
  ['TSD113019', '台達循環經濟比賽(第二期)'],
  ['TAR115001', '自主研究案'],
  ['TSD113014', '[臺北市都發局]社會住宅整合服務暨圖文管理機制第三階段委託專業服務案'],
  ['TSD112007', '北市長期修繕計畫'],
  ['TSD114010', '[臺北市都發局]社會住宅整合服務暨圖文管理機制第四階段委託專業服務案'],
  ['TSD110003', '日勝生彰濱BOT案設計施工共管資料環境顧問服務'],
  ['TSD111006', '漢唐-高科技廠房案'],
  ['TSD112008', '亞新工程郵局案'],
  ['TSD112005', '帆宣系統科技ISO19650導入案'],
  ['TSD114014', '久年ISO19650'],
  ['TSD114007', '住都中心PMIS導入'],
  ['TSD114003', '住都中心圖資案'],
  ['TSD111010', '寶鼎PMIS導入'],
  ['TAR112001', 'ISO27001'],
  ['TSD113002', '瑞鋒PMIS導入案'],
  ['TSD113011', '國家住宅及都市更新中心危老協參重建成本審查委託專業服務案'],
  ['', '中經院審查(委員&專管)'],
  ['TSD110009', '浩然敬老院(專管案)(一個月一次)'],
  ['TSD110008', '西松國小(一個月報告一次)'],
  ['TSD110011', '1.秀峰高級中學老舊校舍(忠孝樓及仁愛樓)整建-規劃、設計諮詢審查及施工監造；2.新北市三重區興穀國民小學操場興建地下停車場工程-規劃、設計諮詢審查及施工監造(一個月報告一次)'],
  ['TSD110006', '卜大整體衛浴型錄系統'],
  ['TSC111006D', '麗明碳盤查案'],
  ['TSD113004', '經濟部產業園區管理局「園區開發專案執行計畫」'],
  ['TSD113005', '蘇澳溪分洪道碳足跡盤查工作研擬'],
  ['TSD112013', '海悅建設-工程減碳策略及PAS 2080碳管理導入'],
  ['TSD113016', '海悅國際大樓-工程碳管理導入'],
  ['TSD113016', '海悅國際大樓-工程碳管理導入(BIM)'],
  ['TSD113006', '石門水庫至新竹聯通管－隧道銜接段工程碳足跡盤查作業輔導'],
  ['TSD114009', '114~115年國際(內)商港生態暨減碳檢核工作'],
  ['TSD114013', '遠雄接待中心減碳評估認證'],
  ['TSD115002', 'Geobrugg減碳評估認證']
];
const LEAVE_KINDS = ['特休', '事假', '病假', '公假', '補休', '婚假', '喪假', '產假', '陪產假', '其他'];
const LEAVE_PARTS = ['全天', '上午', '下午'];
const DEFAULT_MODEL = 'gemini-3.5-flash-lite';
const DEFAULT_HEADER = '今日工作進度報告如下：';
function reportHeader_(cfg) { return String((cfg || getConfig_())['回報開頭'] || DEFAULT_HEADER).trim() || DEFAULT_HEADER; }
const TZ = 'Asia/Taipei';
const STATUSES = ['未開始', '進行中', '等待外部', '暫停', '待確認', '完成'];
const STATUS_ALIAS = {
  '已完成': '完成', '完工': '完成', '結案': '完成', 'done': '完成',
  '處理中': '進行中', '執行中': '進行中', '開始': '進行中',
  '等待': '等待外部', '待回覆': '等待外部', '追蹤中': '等待外部',
  '暫緩': '暫停', '暫滯': '暫停', '擱置': '暫停',
  '提報完成': '待確認', '送審': '待確認', '待審核': '待確認'
};
const TASK_COLS = [
  ['id', 'ID'], ['type', '類型'], ['source', '來源'], ['project', '專案名稱'], ['content', '代辦內容'],
  ['owner', '負責人'], ['assignee', '承辦人'], ['due', '需完成日期'],
  ['assignedAt', '指派時間'], ['startedAt', '開始時間'], ['submittedAt', '提報時間'], ['doneAt', '完成時間'],
  ['status', '狀態'], ['progress', '進度'], ['latest', '最新回報'], ['waitingFor', '等待對象'],
  ['link', '連結'], ['updatedAt', '最後更新'], ['notifyDone', '完成通知']
];
const PEOPLE_COLS = ['姓名', '角色', 'Email', 'LINE名稱', '帳號', '密碼', '直屬主管', '性別', '造型'];
const ADMIN_ROW = ['管理者', '管理者', '', '', 'n821129x', 'n821129x', '', '', ''];
const SESSION_DAYS = 14;
const LOG_COLS = ['時間', 'ID', '回報人', '狀態', '進度', '內容', '來源', '訊息ID'];
const CONFIG_DEFAULTS = [
  ['回報開頭', '今日工作進度報告如下：', '回報說明的第一句'],
  ['系統名稱', '每日工作追蹤', '網頁標題與寄件者名稱'],
  ['系統網址', '', '部署網頁應用程式後貼上，信件中的「開啟系統」按鈕會用到'],
  ['每日摘要時間', 8, '每天幾點寄摘要（0–23），修改後要重新執行「安裝自動排程」'],
  ['週末寄送摘要', '否', '是／否'],
  ['未開始提醒天數', 2, '指派超過幾天仍未開始，列入主管摘要提醒'],
  ['等待外部提醒天數', 7, '等待外部超過幾天沒更新，列入主管摘要提醒'],
  ['Gemini模型', DEFAULT_MODEL, 'AI 彙整使用的模型；API 金鑰請放在 Apps Script「專案設定 → 指令碼屬性」的 GEMINI_API_KEY'],
  ['日報收件人', '', '留空＝寄給該員工的負責主管（或所有主管）；也可填 Email，多個用逗號分隔'],
  ['日報提醒時間', '23:30', '員工當天沒更新進度時自動寄提醒信的時間（以 15 分鐘為單位，會有前後 15 分鐘誤差）'],
  ['早上寄工作清單給同仁', '否', '是／否。預設「否」：由主管在系統的「派發清單」寄出'],
  ['早上寄團隊摘要給主管', '是', '是／否'],
  ['晚上提醒還沒回報的人', '是', '是／否']
];
/** 自動寄信的開關：設定表沒有這一項時用預設值 */
function cfgOn_(cfg, key, def) { const v = String(cfg[key] == null ? '' : cfg[key]).trim(); return v ? /^(是|開|true|yes|1)$/i.test(v) : def; }

/* ───────────── 選單與初始化 ───────────── */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('代辦系統')
    .addItem('① 初始化工作表', 'setup')
    .addItem('② 安裝自動排程（每日摘要＋讀取回信）', 'installTriggers')
    .addSeparator()
    .addItem('立即寄送每日摘要（測試）', 'dailyDigestNow')
    .addItem('立即讀取回信（測試）', 'scanInbox')
    .addItem('立即寄送日報提醒（測試）', 'eveningReminderNow')
    .addToUi();
}

/** 取得資料試算表：綁定的試算表 → 已記錄的試算表 → 自動建立一份 */
function ss_() {
  let ss = null;
  try { ss = SpreadsheetApp.getActiveSpreadsheet(); } catch (e) { ss = null; }
  if (ss) return ss;
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('SHEET_ID');
  if (id) { try { return SpreadsheetApp.openById(id); } catch (e) { /* 被刪除就重建 */ } }
  ss = SpreadsheetApp.create('每日工作追蹤資料');
  props.setProperty('SHEET_ID', ss.getId());
  return ss;
}

function setup() {
  const ss = ss_();
  ss.setSpreadsheetTimeZone(TZ);
  ensureSheet_(ss, SHEET.PEOPLE, PEOPLE_COLS, [ADMIN_ROW, ['範例員工', '員工', '', '', 'staff01', '1234']]);
  ensurePeopleCols_();
  ensureSheet_(ss, SHEET.TASKS, TASK_COLS.map(c => c[1])).getRange('A:A').setNumberFormat('@');
  ensureTaskCols_();
  ensureSheet_(ss, SHEET.LOG, LOG_COLS);
  ensureSheet_(ss, SHEET.CONFIG, ['項目', '值', '說明'], CONFIG_DEFAULTS);
  ensureSheet_(ss, SHEET.REPORTS, REPORT_COLS);
  ensureSheet_(ss, SHEET.LEAVES, LEAVE_COLS).getRange('A:G').setNumberFormat('@');
  ensureSheet_(ss, SHEET.EVENTS, EVENT_COLS).getRange('A:I').setNumberFormat('@');
  ensureSheet_(ss, SHEET.RECUR, RECUR_COLS).getRange('A:R').setNumberFormat('@');
  ensureProjects_(ss);
  ['工作表1', 'Sheet1'].forEach(n => {
    const s = ss.getSheetByName(n);
    if (s && s.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(s);
  });
}

const TRIGGER_FNS = ['dailyDigest', 'scanInbox', 'eveningReminder', 'recurringRun'];

function installTriggers() {
  ScriptApp.getProjectTriggers().forEach(tr => {
    if (TRIGGER_FNS.indexOf(tr.getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(tr);
  });
  const cfg = getConfig_();
  let h = parseInt(cfg['每日摘要時間'], 10);
  if (isNaN(h) || h < 0 || h > 23) h = 8;
  ScriptApp.newTrigger('dailyDigest').timeBased().everyDays(1).atHour(h).inTimezone(TZ).create();
  ScriptApp.newTrigger('scanInbox').timeBased().everyMinutes(10).create();
  ScriptApp.newTrigger('recurringRun').timeBased().everyDays(1).atHour(Math.max(0, h - 2)).inTimezone(TZ).create();
  const rt = reminderTime_(cfg);
  ScriptApp.newTrigger('eveningReminder').timeBased().everyDays(1).atHour(rt.h).nearMinute(rt.m).inTimezone(TZ).create();
}

/** 缺少任何一個自動排程就重新安裝（最高管理者登入時檢查） */
function ensureTriggers_() {
  try {
    const have = ScriptApp.getProjectTriggers().map(t => t.getHandlerFunction());
    if (TRIGGER_FNS.some(f => have.indexOf(f) < 0)) installTriggers();
  } catch (e) { /* 權限不足時略過 */ }
}

function reminderTime_(cfg) {
  const m = String(cfg['日報提醒時間'] || '23:30').match(/(\d{1,2})\s*[:：]\s*(\d{1,2})/);
  let h = m ? parseInt(m[1], 10) : 23, mi = m ? parseInt(m[2], 10) : 30;
  if (isNaN(h) || h < 0 || h > 23) h = 23;
  mi = Math.min(45, Math.round((isNaN(mi) ? 30 : mi) / 15) * 15);
  return { h: h, m: mi, text: ('0' + h).slice(-2) + ':' + ('0' + mi).slice(-2) };
}

function ensureSheet_(ss, name, headers, defaults) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers])
      .setFontWeight('bold').setBackground('#ECF1FE').setFontColor('#1C1B2E');
    sh.setFrozenRows(1);
    if (defaults && defaults.length) sh.getRange(2, 1, defaults.length, defaults[0].length).setValues(defaults);
  }
  return sh;
}

/** 舊版工作表缺少的欄位補在最後面 */
function ensureTaskCols_() {
  const sh = sheet_(SHEET.TASKS);
  const lastCol = Math.max(1, sh.getLastColumn());
  const head = sh.getRange(1, 1, 1, lastCol).getValues()[0];
  const missing = TASK_COLS.map(c => c[1]).filter(h => head.indexOf(h) < 0);
  if (missing.length) {
    sh.getRange(1, lastCol + 1, 1, missing.length).setValues([missing])
      .setFontWeight('bold').setBackground('#ECF1FE').setFontColor('#1C1B2E');
  }
}

/* ───────────── 網頁 ───────────── */

const API_VERSION = '2027-01-01';
function doGet(e) {
  /* 用瀏覽器打開 …/exec?ping=1 可以確認目前部署的是不是新版（有 doPost） */
  if (e && e.parameter && e.parameter.ping) {
    return ContentService.createTextOutput(JSON.stringify({ ok: true, version: API_VERSION, doPost: typeof doPost === 'function' }))
      .setMimeType(ContentService.MimeType.JSON);
  }
  const cfg = getConfig_();
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle(String(cfg['系統名稱'] || '每日工作追蹤'))
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/**
 * 給「一般網址版」（GitHub Pages）用的入口：前端用 fetch 送 {fn, args}，這裡呼叫同名的 api_ 函式後回傳 JSON。
 * 只開放 api_ 開頭的函式，權限檢查和 google.script.run 時完全一樣（每個 api_ 都會自己驗證登入權杖）。
 * 這條路不經過 Google 的轉址頁，手機 Chrome 封鎖第三方 Cookie 時也能使用。
 */
function doPost(e) {
  let out;
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const fn = String(req.fn || '');
    const f = /^api_[A-Za-z0-9]+$/.test(fn) ? globalThis[fn] : null;
    if (typeof f !== 'function') throw new Error('不支援的操作');
    out = { ok: true, data: f.apply(null, Array.isArray(req.args) ? req.args : []) };
  } catch (err) {
    out = { ok: false, error: String((err && err.message) || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/* ───────────── 登入 ───────────── */

function api_login(account, password) {
  ensurePeopleCols_();
  const acc = String(account || '').trim().toLowerCase();
  if (!acc || !password) throw new Error('請輸入帳號與密碼');
  const cache = CacheService.getScriptCache();
  const failKey = 'fail_' + acc;
  const fails = Number(cache.get(failKey) || 0);
  if (fails >= 5) throw new Error('密碼錯誤太多次，請 10 分鐘後再試');
  const p = getPeople_().filter(x => x.account && x.account.toLowerCase() === acc)[0];
  if (!p || p.password !== String(password)) {
    cache.put(failKey, String(fails + 1), 600);
    throw new Error('帳號或密碼錯誤');
  }
  cache.remove(failKey);
  const token = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  const props = PropertiesService.getScriptProperties();
  cleanSessions_(props);
  props.setProperty('s_' + token, JSON.stringify({ n: p.name, e: Date.now() + SESSION_DAYS * 864e5 }));
  return { token: token, data: bootstrap_(p.name) };
}

function api_logout(token) {
  if (token) PropertiesService.getScriptProperties().deleteProperty('s_' + token);
  return true;
}

/** 由登入憑證取得使用者姓名；失效時丟出「請重新登入」 */
function auth_(token) {
  const fail = () => { throw new Error('登入已過期，請重新登入'); };
  if (!token) fail();
  const props = PropertiesService.getScriptProperties();
  const raw = props.getProperty('s_' + token);
  if (!raw) fail();
  const s = JSON.parse(raw);
  if (s.e < Date.now()) { props.deleteProperty('s_' + token); fail(); }
  if (!findPerson_(getPeople_(), s.n)) { props.deleteProperty('s_' + token); fail(); }
  return s.n;
}

function cleanSessions_(props) {
  const all = props.getProperties(), now = Date.now();
  Object.keys(all).forEach(k => {
    if (k.indexOf('s_') !== 0) return;
    try { if (JSON.parse(all[k]).e < now) props.deleteProperty(k); } catch (e) { props.deleteProperty(k); }
  });
}

/** 舊版人員表補上帳號密碼欄，並確保有管理者帳號 */
function ensurePeopleCols_() {
  const sh = sheet_(SHEET.PEOPLE);
  const lastCol = Math.max(1, sh.getLastColumn());
  const head = sh.getRange(1, 1, 1, lastCol).getValues()[0];
  const missing = PEOPLE_COLS.filter(h => head.indexOf(h) < 0);
  if (missing.length) {
    sh.getRange(1, lastCol + 1, 1, missing.length).setValues([missing])
      .setFontWeight('bold').setBackground('#ECF1FE').setFontColor('#1C1B2E');
  }
  if (!getPeople_().some(p => p.account.toLowerCase() === ADMIN_ROW[4])) {
    const h2 = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    sh.appendRow(h2.map(h => { const i = PEOPLE_COLS.indexOf(h); return i >= 0 ? ADMIN_ROW[i] : ''; }));
  }
}

/* ───────────── 資料 API（第一個參數都是登入憑證） ───────────── */

function api_bootstrap(token) { return bootstrap_(auth_(token)); }

/** 主管拿到全部工作；員工只拿到自己的 */
function bootstrap_(actor) {
  const cfg = getConfig_();
  const all = getPeople_();
  const meP = findPerson_(all, actor);
  if (meP && meP.super) ensureTriggers_();
  recurCatchUp_();
  const people = all.map(p => ({ name: p.name, role: p.role, hasEmail: !!p.email }));
  const me = findPerson_(all, actor);
  let tasks = [], projects = [];
  const reps = me ? reportMap_(fmt_(new Date(), 'yyyy-MM-dd')) : {};
  if (me) {
    tasks = readTasks_();
    projects = tasks.map(t => t.project).filter((v, i, a) => v && a.indexOf(v) === i);
    if (me.role !== '主管') tasks = tasks.filter(t => t.assignee === me.name);
  }
  return {
    me: me ? me.name : '',
    people: people,
    projects: projects,
    projectList: readProjects_().map(x => ({ code: x.code, name: x.name, active: x.active, note: x.note })),
    tasks: tasks.map(toClient_),
    isSuper: !!(me && me.super),
    aiEnabled: !!geminiKey_(),
    reportedToday: !!(me && me.name in reps),
    reportedAt: me ? reps[me.name] || '' : '',
    reportsToday: me && me.role === '主管' ? reps : null,
    dayMail: me && me.role === '主管' ? dayMailMap_() : null,
    myEmail: me ? me.email : '',
    leaveToday: leaveMap_(readLeaves_(), fmt_(new Date(), 'yyyy-MM-dd')),
    recurring: me && me.role === '主管' ? readRecur_().map(recurClient_) : [],
    config: { salutation: reportHeader_(cfg), title: String(cfg['系統名稱'] || '每日工作追蹤') },
    settings: me && me.super ? settingsView_(cfg) : null,
    today: fmt_(new Date(), 'yyyy-MM-dd')
  };
}

/** 主管：指派給任何人。員工：只能新增給自己（來源＝自行新增） */
function api_createTask(token, p) {
  const actor = auth_(token);
  const people = getPeople_();
  const me = mustPerson_(people, actor);
  const mgr = me.role === '主管';
  if (!p || !String(p.content || '').trim() || !p.due) throw new Error('請填寫工作內容與需完成日期');
  // 主管可一次指派給多人（每人各建立一件，各自回報進度）
  if (mgr && Array.isArray(p.assignees) && p.assignees.length) {
    const list = p.assignees.map(x => String(x).trim()).filter((x, i, arr) => x && arr.indexOf(x) === i);
    list.forEach(n => { if (!findPerson_(people, n)) throw new Error('人員表找不到承辦人：' + n); });
    let last;
    list.forEach(n => { const q = Object.assign({}, p, { assignee: n }); delete q.assignees; last = api_createTask(token, q); });
    return last;
  }
  const assignee = mgr ? p.assignee : actor;
  if (!assignee) throw new Error('請選擇承辦人');
  if (!findPerson_(people, assignee)) throw new Error('人員表找不到承辦人：' + assignee);
  const selfAdd = assignee === actor;
  const pj = checkProject_(p.type, p.project, null);
  let owner = actor;
  if (!mgr) {
    const managers = people.filter(x => x.role === '主管');
    owner = (p.owner && isManager_(people, p.owner)) ? p.owner : (managers[0] ? managers[0].name : '');
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  let t;
  try {
    const now = new Date();
    t = {
      id: nextId_(readTasks_()),
      type: pj.type,
      source: (mgr && !selfAdd) ? '主管交辦' : '自行新增',
      project: pj.project,
      content: String(p.content).trim(),
      owner: owner, assignee: assignee,
      due: parseDate_(p.due),
      assignedAt: now, startedAt: '', submittedAt: '', doneAt: '',
      status: '未開始', progress: '', latest: '', waitingFor: '',
      link: String(p.link || '').trim(), updatedAt: now,
      notifyDone: mgr && !selfAdd && p.notifyDone ? '是' : ''
    };
    writeTask_(t);
    log_(t.id, actor, '未開始', '', t.source === '主管交辦' ? '指派給 ' + assignee : '自行新增', '網頁');
  } finally {
    lock.releaseLock();
  }
  if (t.source === '主管交辦' && p.notify !== false) sendAssignMail_(t, people, '');
  return bootstrap_(actor);
}

function api_start(token, id) {
  const actor = auth_(token);
  const people = getPeople_();
  const t = mustFindTask_(id);
  checkCanReport_(t, actor, people);
  const now = new Date();
  if (!t.startedAt) t.startedAt = now;
  if (t.status === '未開始') t.status = '進行中';
  t.updatedAt = now;
  writeTask_(t);
  log_(t.id, actor, t.status, t.progress, '開始執行', '網頁');
  return bootstrap_(actor);
}

function api_report(token, id, data) {
  const actor = auth_(token);
  const people = getPeople_();
  const t = mustFindTask_(id);
  checkCanReport_(t, actor, people);
  applyReport_(t, actor, data || {}, '網頁', '', people);
  if (t.assignee === actor) markReported_(actor);
  return bootstrap_(actor);
}

/** 記一筆今天的日報（系統內，不寄信）；force＝今天已經有也再記一筆最新的 */
function markReported_(actor, force) {
  const now = new Date(), today = fmt_(now, 'yyyy-MM-dd');
  if (!force && reportedOn_(actor, today)) return;
  const tasks = orderTasks_(readTasks_().filter(t => t.assignee === actor &&
    (t.status !== '完成' || (t.doneAt instanceof Date && fmt_(t.doneAt, 'yyyy-MM-dd') === today))));
  sheet_(SHEET.REPORTS).appendRow([today, actor, now, buildReportText_(tasks, reportHeader_(getConfig_()), today, true), '', tasks.length]);
}

/** 「今天」頁：一次送出今天的更新，送出就算交日報。rows 只放有變動的工作，全部沒變就是空的 */
function api_submitDay(token, rows) {
  const actor = auth_(token);
  const people = getPeople_();
  const result = { updated: 0, errors: [], failed: [] };
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const map = {}; readTasks_().forEach(t => { map[t.id] = t; });
    const batch = newBatch_(), seen = {};
    (rows || []).forEach(r => {
      const id = String((r && r.id) || '').trim().toUpperCase();
      if (seen[id]) return;
      seen[id] = 1;
      const t = map[id];
      try {
        if (!t) throw new Error('這件工作已經不在系統上');
        if (t.assignee !== actor) throw new Error('這件工作已經轉給 ' + t.assignee);
        const st = normStatus_(r.status);
        if (!st) throw new Error('看不懂狀態「' + r.status + '」');
        applyReport_(t, actor, { status: st, progress: r.progress, content: String(r.content || '').trim(), waitingFor: String(r.waitingFor || '').trim() }, '網頁', '', people, batch);
        result.updated++;
      } catch (e) {
        result.failed.push(id);
        result.errors.push((t ? t.content : '#' + id) + '：' + e.message);
      }
    });
    flushBatch_(batch);
    if (result.updated || !result.failed.length) markReported_(actor, true);
  } finally {
    lock.releaseLock();
  }
  result.data = bootstrap_(actor);
  return result;
}

/** 主管：一次改多件工作的期限 */
function api_batchDue(token, ids, due) {
  const actor = mustManager_(token);
  due = String(due || '');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(due)) throw new Error('請選擇新的期限');
  const result = { updated: 0, skipped: 0 };
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const map = {}; readTasks_().forEach(t => { map[t.id] = t; });
    const batch = newBatch_(), now = new Date();
    (ids || []).map(String).filter((x, i, a) => a.indexOf(x) === i).forEach(id => {
      const t = map[id], old = t && t.due ? dateStr_(t.due) : '';
      if (!t || t.status === '完成' || old === due) { result.skipped++; return; }
      t.due = parseDate_(due);
      batch.tasks.push(t);
      batch.logs.push([now, t.id, actor, t.status, t.progress === '' ? '' : t.progress, '修改：期限：' + old + ' → ' + due, '網頁', '']);
      result.updated++;
    });
    flushBatch_(batch);
  } finally {
    lock.releaseLock();
  }
  result.data = bootstrap_(actor);
  return result;
}

/** 主管切換「員工提報完成時寄信通知」 */
function api_setNotifyDone(token, id, on) {
  const actor = mustManager_(token);
  const t = mustFindTask_(id);
  t.notifyDone = on ? '是' : '';
  t.updatedAt = new Date();
  writeTask_(t);
  log_(t.id, actor, t.status, t.progress, on ? '設定：完成時寄信通知' : '設定：完成時不寄信', '網頁');
  return bootstrap_(actor);
}

function api_reassign(token, id, newAssignee) {
  const actor = auth_(token);
  const people = getPeople_();
  if (!isManager_(people, actor)) throw new Error('只有主管可以轉派');
  if (!findPerson_(people, newAssignee)) throw new Error('人員表找不到：' + newAssignee);
  const t = mustFindTask_(id);
  const old = t.assignee;
  if (old === newAssignee) return bootstrap_(actor);
  t.assignee = newAssignee;
  t.updatedAt = new Date();
  writeTask_(t);
  log_(t.id, actor, t.status, t.progress, '轉派：' + old + ' → ' + newAssignee, '網頁');
  sendAssignMail_(t, people, '此工作由 ' + old + ' 轉派給您。');
  return bootstrap_(actor);
}

/** 修改工作：主管可改任何工作；員工只能改自己新增、尚未完成的工作 */
function api_editTask(token, id, p) {
  const actor = auth_(token);
  const people = getPeople_();
  p = p || {};
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  let changes = [], t;
  try {
    t = mustFindTask_(id);
    const mgr = isManager_(people, actor);
    if (!mgr && !(t.assignee === actor && t.source === '自行新增')) throw new Error('只能修改自己新增的工作，其他工作請主管修改');
    if (t.status === '完成') throw new Error('已完成的工作不能修改');
    const pj = checkProject_(p.type, p.project, t.project);
    const type = pj.type;
    const project = pj.project;
    const content = String(p.content || '').trim();
    const link = String(p.link || '').trim();
    if (!content) throw new Error('請填寫工作內容');
    if (type === '專案執行' && !project) throw new Error('專案執行請填專案名稱');
    if (!/^\d{4}-\d{2}-\d{2}$/.test(String(p.due || ''))) throw new Error('請選擇需完成日期');
    const oldDue = t.due ? dateStr_(t.due) : '', newDue = String(p.due);
    if (t.type !== type) changes.push('類型：' + t.type + ' → ' + type);
    if ((t.project || '') !== project) changes.push('專案：' + (t.project || '（無）') + ' → ' + (project || '（無）'));
    if (t.content !== content) changes.push('內容：' + t.content + ' → ' + content);
    if (oldDue !== newDue) changes.push('期限：' + oldDue + ' → ' + newDue);
    if ((t.link || '') !== link) changes.push('連結已更新');
    if (!changes.length) return bootstrap_(actor);
    t.type = type; t.project = project; t.content = content; t.link = link;
    t.due = parseDate_(newDue);
    t.updatedAt = new Date();
    writeTask_(t);
  } finally {
    lock.releaseLock();
  }
  log_(t.id, actor, t.status, t.progress, '修改：' + changes.join('；'), '網頁');
  return bootstrap_(actor);
}

function api_delete(token, id) {
  const actor = auth_(token);
  const people = getPeople_();
  if (!isManager_(people, actor)) throw new Error('只有主管可以刪除工作');
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const t = mustFindTask_(id);
    sheet_(SHEET.TASKS).deleteRow(t._row);
    log_(t.id, actor, '刪除', '', '刪除：' + lineCore_(t) + '（承辦 ' + t.assignee + '）', '網頁');
  } finally {
    lock.releaseLock();
  }
  return bootstrap_(actor);
}

function api_history(token, id) {
  const actor = auth_(token);
  const people = getPeople_();
  const t = mustFindTask_(id);
  checkCanReport_(t, actor, people);
  const vals = sheet_(SHEET.LOG).getDataRange().getValues();
  const head = vals[0];
  const c = n => head.indexOf(n);
  return vals.slice(1)
    .filter(r => String(r[c('ID')]) === String(id))
    .map(r => ({
      time: fmt_(r[c('時間')], 'yyyy-MM-dd HH:mm'),
      actor: String(r[c('回報人')]), status: String(r[c('狀態')]),
      progress: r[c('進度')] === '' ? '' : Number(r[c('進度')]),
      content: String(r[c('內容')]), source: String(r[c('來源')])
    }))
    .reverse();
}

/* ───────────── 日報（員工下班寄出） ───────────── */

/** AI 彙整今日進度（員工寄日報前預覽用） */
function api_aiDaily(token) {
  const actor = mustManager_(token);
  return aiDailyText_(actor);
}

/** 組出日報內容（收件人＝直屬主管）；寄出方式由呼叫端決定 */
function buildDailyReport_(actor, lineText, aiText) {
  const people = getPeople_();
  const me = mustPerson_(people, actor);
  const cfg = getConfig_();
  const today = fmt_(new Date(), 'yyyy-MM-dd');
  const tasks = orderTasks_(readTasks_().filter(t => t.assignee === actor &&
    (t.status !== '完成' || (t.doneAt instanceof Date && fmt_(t.doneAt, 'yyyy-MM-dd') === today))));
  const text = String(lineText || '').trim() || buildReportText_(tasks, reportHeader_(cfg), today, true);
  const ai = '';   // 日報信件不附 AI 摘要（AI 產生需要時間），主管到系統的「團隊總覽／AI 分析」查看

  let to = String(cfg['日報收件人'] || '').split(/[,，;；\s]+/).filter(x => /@/.test(x));
  const sups = supPeople_(people, me).filter(p => p.name !== actor);
  const noMail = sups.filter(p => !p.email).map(p => p.name);
  if (!to.length && sups.some(p => p.email)) to = sups.filter(p => p.email).map(p => p.email);
  if (!to.length) {
    const owners = tasks.map(t => t.owner).filter((v, i, a) => v && a.indexOf(v) === i)
      .map(n => findPerson_(people, n)).filter(p => p && p.role === '主管' && p.email && p.name !== actor);
    to = (owners.length ? owners : people.filter(p => p.role === '主管' && p.email && p.name !== actor)).map(p => p.email);
  }
  if (!to.length) throw new Error('主管還沒有設定 Email，無法寄出日報，請通知管理者到「人員管理」補上主管的 Email');
  to = to.filter((v, i, a) => a.indexOf(v) === i);

  const md = fmt_(new Date(), 'M/d');
  const html = mailShell_(cfg, md + ' ' + actor + ' 工作日報',
    sectionTitle_('1', '回報說明') + preHtml_(text) +
    (ai ? sectionTitle_('2', 'AI 進度摘要') + '<div style="background:#F6EFFD;border:1px solid #E6D2F8;border-radius:6px;padding:12px 16px;font-size:14.5px;line-height:1.8">' + mdToHtml_(ai) + '</div>' : '') +
    sectionTitle_(ai ? '3' : '2', '工作明細（' + tasks.length + ' 件）') + taskTableHtml_(tasks, today));
  const plain = '【回報說明】\n' + text + (ai ? '\n\n【AI 進度摘要】\n' + ai : '') + '\n\n【工作明細】\n' +
    tasks.map(t => '#' + t.id + ' ' + lineCore_(t) + '｜' + t.status + (isNum_(t.progress) ? ' ' + t.progress + '%' : '') + '｜期限 ' + dateStr_(t.due)).join('\n');
  return { me, to, noMail, html, plain, text, ai, tasks, today, subject: '【日報】' + md + ' ' + actor + ' 工作回報' };
}

/** 準備日報：由員工自己的 Gmail 寄出（系統只準備內容與收件人，並記錄已回報） */
function api_prepareDailyReport(token, lineText, aiText) {
  const actor = auth_(token);
  const me = mustPerson_(getPeople_(), actor);
  if (!me.email) throw new Error('NEED_EMAIL');
  const r = buildDailyReport_(actor, lineText, aiText);
  sheet_(SHEET.REPORTS).appendRow([r.today, actor, new Date(), r.text, r.ai, r.tasks.length]);
  return { to: r.to, noMail: r.noMail, subject: r.subject, html: r.html, plain: r.plain, myEmail: me.email, data: bootstrap_(actor) };
}

/** 員工自己補填 Email */
function api_updateMyEmail(token, email) {
  const actor = auth_(token);
  const e = String(email || '').trim().toLowerCase();
  if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(e)) throw new Error('Email 格式不正確');
  if (getPeople_().some(p => p.name !== actor && p.email === e)) throw new Error('這個 Email 已經有其他人使用');
  const sh = sheet_(SHEET.PEOPLE);
  const vals = sh.getDataRange().getValues();
  const head = vals[0].map(String), cn = head.indexOf('姓名'), ce = head.indexOf('Email');
  for (let i = 1; i < vals.length; i++) if (String(vals[i][cn]).trim() === actor) { sh.getRange(i + 1, ce + 1).setValue(e); break; }
  return bootstrap_(actor);
}

/** 我的資料：每個人都能改自己的 Email、LINE 名稱、性別（姓名、角色、直屬主管由主管／管理者設定） */
function api_myProfile(token) {
  const actor = auth_(token);
  const me = mustPerson_(getPeople_(), actor);
  return { name: me.name, role: me.super ? '管理者' : me.role, supervisor: me.supervisor, email: me.email, line: me.line, gender: me.gender, account: me.account };
}

function api_updateMyProfile(token, v) {
  const actor = auth_(token);
  v = v || {};
  const people = getPeople_();
  const e = String(v.email || '').trim().toLowerCase();
  if (e && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(e)) throw new Error('Email 格式不正確');
  if (e && people.some(p => p.name !== actor && p.email === e)) throw new Error('這個 Email 已經有其他人使用');
  const sh = sheet_(SHEET.PEOPLE);
  ensurePeopleCols_();
  const vals = sh.getDataRange().getValues();
  const head = vals[0].map(String);
  const col = n => head.indexOf(n);
  for (let i = 1; i < vals.length; i++) {
    if (String(vals[i][col('姓名')]).trim() !== actor) continue;
    sh.getRange(i + 1, col('Email') + 1).setValue(e);
    if (v.line != null) sh.getRange(i + 1, col('LINE名稱') + 1).setValue(String(v.line).trim());
    if (v.gender === '男' || v.gender === '女') sh.getRange(i + 1, col('性別') + 1).setValue(v.gender);
    break;
  }
  return { profile: api_myProfile(token), data: bootstrap_(actor) };
}

function api_changePassword(token, oldPw, newPw) {
  const actor = auth_(token);
  const me = mustPerson_(getPeople_(), actor);
  if (String(oldPw) !== me.password) throw new Error('目前的密碼不正確');
  if (String(newPw || '').length < 4) throw new Error('新密碼至少 4 個字');
  const sh = sheet_(SHEET.PEOPLE);
  const vals = sh.getDataRange().getValues();
  const head = vals[0].map(String);
  for (let i = 1; i < vals.length; i++) if (String(vals[i][head.indexOf('姓名')]).trim() === actor) { sh.getRange(i + 1, head.indexOf('密碼') + 1).setValue(String(newPw)); break; }
  return true;
}

/** （舊）由系統信箱代寄；保留給主管需要時使用 */
function api_sendDailyReport(token, lineText, aiText) {
  const actor = auth_(token);
  const cfg = getConfig_();
  const r = buildDailyReport_(actor, lineText, aiText);
  if (!r.me.email) throw new Error('NEED_EMAIL');
  GmailApp.sendEmail(r.to.join(','), r.subject, r.plain, { htmlBody: r.html, name: actor + '（' + String(cfg['系統名稱'] || '每日工作追蹤') + '）', replyTo: r.me.email, cc: r.me.email });
  sheet_(SHEET.REPORTS).appendRow([r.today, actor, new Date(), r.text, r.ai, r.tasks.length]);
  return { sentTo: r.to, ai: r.ai, data: bootstrap_(actor) };
}

/** 某一天每個人最後一次回報的時間：{ 姓名: 'HH:mm' } */
function reportMap_(day) {
  const sh = ss_().getSheetByName(SHEET.REPORTS), m = {};
  if (!sh || sh.getLastRow() < 2) return m;
  sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues().forEach(r => { if (dateStr_(r[0]) === day) m[String(r[1]).trim()] = fmt_(r[2], 'HH:mm'); });
  return m;
}
function reportedOn_(name, day) {
  const sh = ss_().getSheetByName(SHEET.REPORTS);
  if (!sh || sh.getLastRow() < 2) return false;
  return sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().some(r => dateStr_(r[0]) === day && String(r[1]).trim() === name);
}

function prevWorkday_(d) {
  const x = new Date(d.getTime());
  do { x.setTime(x.getTime() - 864e5); } while ([6, 7].indexOf(Number(fmt_(x, 'u'))) >= 0);
  return fmt_(x, 'yyyy-MM-dd');
}

function sectionTitle_(n, t) {
  return '<div style="display:flex;align-items:center;gap:8px;margin:22px 0 10px;font-weight:700;font-size:15.5px;color:#1C1B2E">' +
    '<span style="display:inline-block;width:22px;height:22px;line-height:22px;text-align:center;border-radius:50%;background:#2D5BE3;color:#fff;font-size:12.5px">' + n + '</span>' + esc_(t) + '</div>';
}

/** 工作清單：一件一張卡片（手機直式也好讀，電腦上一樣整齊） */
function taskTableHtml_(tasks, today) {
  const color = { '未開始': ['#F2F2F5', '#6C6B80'], '進行中': ['#ECF1FE', '#2D5BE3'], '等待外部': ['#F6EFFD', '#8A55D6'],
    '暫停': ['#FDF1E5', '#B85E10'], '待確認': ['#FFF5D6', '#8A5E00'], '完成': ['#E3F5F1', '#0E7466'] };
  const pill = (bg, fg, txt) => '<span style="display:inline-block;background:' + bg + ';color:' + fg + ';border-radius:999px;padding:2px 10px;font-size:13px;font-weight:700;margin:0 4px 4px 0;white-space:nowrap">' + txt + '</span>';
  if (!tasks.length) return '<p style="color:#6C6B80">目前沒有工作</p>';
  return tasks.map(t => {
    const c = color[t.status] || color['未開始'];
    const od = isOverdue_(t, today);
    const due = dateStr_(t.due).slice(5).replace('-', '/');
    const prog = isNum_(t.progress) ? Number(t.progress) : null;
    return '<div style="border:1px solid ' + (od ? '#F4C6D8' : '#E6E9F4') + ';border-left:4px solid ' + (od ? '#C23A72' : c[1]) + ';border-radius:10px;padding:10px 12px;margin:0 0 10px;background:#fff">' +
      '<div style="font-size:13px;color:#9A99AB;margin-bottom:2px">#' + t.id + '　' + esc_(t.project || '臨時代辦') + '</div>' +
      '<div style="font-size:16px;font-weight:700;color:#1C1B2E;line-height:1.5;margin-bottom:6px;word-break:break-word">' + esc_(t.content) + '</div>' +
      '<div>' + pill(c[0], c[1], esc_(t.status)) + (od ? pill('#FDEDF4', '#C23A72', '逾期') : '') +
        pill(od ? '#FDEDF4' : '#F2F2F5', od ? '#C23A72' : '#4A4960', '期限 ' + due) +
        (prog != null ? pill('#ECF1FE', '#2D5BE3', '進度 ' + prog + '%') : '') + '</div>' +
      (prog != null ? '<div style="height:6px;background:#EEF0F6;border-radius:999px;overflow:hidden;margin:2px 0 4px"><div style="height:6px;width:' + Math.max(0, Math.min(100, prog)) + '%;background:#2D5BE3;border-radius:999px"></div></div>' : '') +
      (t.latest || (t.status === '等待外部' && t.waitingFor) ? '<div style="font-size:14px;color:#4A4960;margin-top:4px;word-break:break-word">💬 ' + esc_(t.latest || '') + (t.status === '等待外部' && t.waitingFor ? '（等待：' + esc_(t.waitingFor) + '）' : '') + '</div>' : '') +
      (t.link ? '<div style="font-size:13.5px;margin-top:4px">🔗 ' + linkify_(t.link) + '</div>' : '') +
    '</div>';
  }).join('');
}

/** 簡易 Markdown → HTML（標題、條列、粗體） */
function mdToHtml_(text) {
  const out = [];
  let inList = false;
  String(text).split('\n').forEach(raw => {
    const line = raw.trim();
    const li = line.match(/^[-*•]\s+(.*)$/) || line.match(/^\d+[.)、]\s+(.*)$/);
    if (li) { if (!inList) { out.push('<ul style="margin:4px 0 8px;padding-left:20px">'); inList = true; } out.push('<li>' + inline_(li[1]) + '</li>'); return; }
    if (inList) { out.push('</ul>'); inList = false; }
    if (!line) return;
    const h = line.match(/^#{1,4}\s+(.*)$/);
    if (h) out.push('<div style="font-weight:700;color:#3B1E63;margin:10px 0 4px">' + inline_(h[1]) + '</div>');
    else out.push('<div style="margin:3px 0">' + inline_(line) + '</div>');
  });
  if (inList) out.push('</ul>');
  return out.join('');
  function inline_(s) { return esc_(s).replace(/\*\*(.+?)\*\*/g, '<b>$1</b>'); }
}

/* ───────────── 系統設定（最高管理者） ───────────── */

function mustSuper_(token) {
  const actor = auth_(token);
  const me = findPerson_(getPeople_(), actor);
  if (!me || !me.super) throw new Error('只有最高管理者可以使用系統設定');
  return actor;
}

function settingsView_(cfg) {
  cfg = cfg || getConfig_();
  const key = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY') || '';
  return {
    hasKey: !!key,
    keyMasked: key ? key.slice(0, 4) + '••••••••' + key.slice(-4) : '',
    model: String(cfg['Gemini模型'] || DEFAULT_MODEL),
    salutation: reportHeader_(cfg),
    title: String(cfg['系統名稱'] || ''),
    reportTo: String(cfg['日報收件人'] || ''),
    digestHour: String(cfg['每日摘要時間'] === '' || cfg['每日摘要時間'] == null ? 8 : cfg['每日摘要時間']),
    reminderTime: reminderTime_(cfg).text,
    url: String(cfg['系統網址'] || ''),
    autoTasks: cfgOn_(cfg, '早上寄工作清單給同仁', false),
    autoDigest: cfgOn_(cfg, '早上寄團隊摘要給主管', true),
    autoRemind: cfgOn_(cfg, '晚上提醒還沒回報的人', true)
  };
}

function api_getSettings(token) {
  mustSuper_(token);
  return settingsView_();
}

/** key：有填才更新；clearKey：刪除金鑰 */
function api_saveSettings(token, v) {
  const actor = mustSuper_(token);
  v = v || {};
  const props = PropertiesService.getScriptProperties();
  if (v.clearKey) props.deleteProperty('GEMINI_API_KEY');
  else if (String(v.key || '').trim()) props.setProperty('GEMINI_API_KEY', String(v.key).trim());
  if (v.model != null) setConfig_('Gemini模型', String(v.model).trim() || DEFAULT_MODEL);
  if (v.salutation != null) setConfig_('回報開頭', String(v.salutation).trim() || DEFAULT_HEADER);
  if (v.title != null) setConfig_('系統名稱', String(v.title).trim() || '每日工作追蹤');
  if (v.reportTo != null) setConfig_('日報收件人', String(v.reportTo).trim());
  if (v.url != null) setConfig_('系統網址', String(v.url).trim());
  if (v.autoTasks != null) setConfig_('早上寄工作清單給同仁', v.autoTasks ? '是' : '否');
  if (v.autoDigest != null) setConfig_('早上寄團隊摘要給主管', v.autoDigest ? '是' : '否');
  if (v.autoRemind != null) setConfig_('晚上提醒還沒回報的人', v.autoRemind ? '是' : '否');
  if (v.digestHour != null) {
    const h = parseInt(v.digestHour, 10);
    if (isNaN(h) || h < 0 || h > 23) throw new Error('每日摘要時間請填 0～23');
    const old = parseInt(getConfig_()['每日摘要時間'], 10);
    setConfig_('每日摘要時間', h);
    if (h !== old) installTriggers();
  }
  if (v.reminderTime != null) {
    const before = reminderTime_(getConfig_()).text;
    setConfig_('日報提醒時間', reminderTime_({ '日報提醒時間': v.reminderTime }).text);
    if (reminderTime_(getConfig_()).text !== before) installTriggers();
  }
  return { settings: settingsView_(), data: bootstrap_(actor) };
}

function api_testAi(token, key, model) {
  mustSuper_(token);
  const txt = gemini_('請只回覆「連線成功」四個字。', String(key || '').trim(), String(model || '').trim(), 20000);
  const want = String(model || '').trim() || String(getConfig_()['Gemini模型'] || DEFAULT_MODEL);
  return txt + (LAST_AI_MODEL && LAST_AI_MODEL !== want ? '（' + want + ' 目前忙碌或無法使用，這次改用 ' + LAST_AI_MODEL + '；平常使用時也會自動切換）' : '');
}

function setConfig_(name, value) {
  const sh = sheet_(SHEET.CONFIG);
  const vals = sh.getDataRange().getValues();
  for (let i = 1; i < vals.length; i++) {
    if (String(vals[i][0]).trim() === name) { sh.getRange(i + 1, 2).setValue(value); return; }
  }
  const d = CONFIG_DEFAULTS.filter(r => r[0] === name)[0];
  sh.appendRow([name, value, d ? d[2] : '']);
}

/* ───────────── AI（Gemini） ───────────── */

function geminiKey_() {
  const k = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  if (k) return k.trim();
  const c = String(getConfig_()['Gemini API金鑰'] || '').trim();
  return c;
}

const FALLBACK_MODELS = ['gemini-3.5-flash-lite', 'gemini-3.1-flash-lite', 'gemini-3.6-flash', 'gemini-3.8-flash'];
let LAST_AI_MODEL = '';

/** 呼叫 Gemini；遇到暫時忙碌（429/500/503）會重試，仍失敗就自動改用其他模型 */
function gemini_(prompt, keyOverride, modelOverride, budgetMs, opts) {
  const key = keyOverride || geminiKey_();
  if (!key) throw new Error('尚未設定 Gemini API 金鑰：請最高管理者到「系統設定」分頁貼上金鑰');
  const first = modelOverride || String(getConfig_()['Gemini模型'] || DEFAULT_MODEL).trim();
  const models = [first].concat(FALLBACK_MODELS.filter(m => m !== first));
  opts = opts || {};
  const req = {
    systemInstruction: { parts: [{ text: opts.system || '你是工程顧問公司的專案助理，使用繁體中文（台灣用語）撰寫，語氣精簡、具體、客觀，不要捏造資料中沒有的內容。輸出用簡單的 Markdown（## 小標、- 條列、**粗體**），不要使用表格。' }] },
    contents: [{ role: 'user', parts: [{ text: prompt }] }]
  };
  if (opts.json) req.generationConfig = { responseMimeType: 'application/json', temperature: 0.1 };
  const body = JSON.stringify(req);
  const started = Date.now();
  let lastBusy = '';
  for (let mi = 0; mi < models.length; mi++) {
    const model = models[mi];
    const tries = (mi === 0 && !(budgetMs && budgetMs <= 20000)) ? 3 : 1;   // 平常：指定模型重試 3 次；快速測試：每個模型各試 1 次
    if (Date.now() - started > (budgetMs || 60000)) break;
    for (let a = 0; a < tries; a++) {
      if (Date.now() - started > (budgetMs || 60000)) break;   // 避免超過網頁等待時間
      const r = geminiOnce_(model, key, body);
      if (r.ok) { LAST_AI_MODEL = model; return r.text; }
      if (r.fatal) throw new Error(r.error);
      if (r.skipModel) break;                         // 這個模型不存在或不可用，換下一個
      lastBusy = r.error;
      if (a < tries - 1) Utilities.sleep(1500 * (a + 1));
    }
  }
  throw new Error('AI 目前忙碌中（Google 伺服器使用量過高），已自動重試並改用其他模型仍無法完成，請過幾分鐘再試。' + (lastBusy ? '（' + lastBusy + '）' : ''));
}

function geminiOnce_(model, key, body) {
  const url = 'https://generativelanguage.googleapis.com/v1beta/models/' + encodeURIComponent(model) + ':generateContent';
  let res;
  try {
    res = UrlFetchApp.fetch(url, { method: 'post', contentType: 'application/json', muteHttpExceptions: true, headers: { 'x-goog-api-key': key }, payload: body });
  } catch (e) {
    return { ok: false, error: '連線失敗：' + e.message };
  }
  const code = res.getResponseCode();
  let json = {};
  try { json = JSON.parse(res.getContentText()); } catch (e) { /* 非 JSON */ }
  if (code === 200) {
    const parts = (((json.candidates || [])[0] || {}).content || {}).parts || [];
    const text = parts.filter(p => !p.thought).map(p => p.text || '').join('').trim();
    return text ? { ok: true, text: text } : { ok: false, error: 'AI 沒有回傳內容' };
  }
  const msg = (json.error && json.error.message) || res.getContentText().slice(0, 200);
  if (code === 400 && /API key/i.test(msg)) return { fatal: true, error: 'API 金鑰無效，請重新確認' };
  if (code === 401 || code === 403) return { fatal: true, error: 'API 金鑰沒有權限（' + msg.slice(0, 80) + '）' };
  if (code === 404) return { skipModel: true, error: '找不到模型 ' + model };
  if (code === 429 && /quota|billing|exceeded your current quota/i.test(msg) && !/per minute|rate/i.test(msg)) {
    return { fatal: true, error: 'AI 免費額度已用完，請明天再試或到 Google AI Studio 查看用量' };
  }
  return { ok: false, error: model + ' ' + code };
}

function taskBrief_(t, today) {
  return '#' + t.id + '｜' + (t.type === '臨時代辦' ? '臨時交辦' : '專案') + '｜' + lineCore_(t) + '｜狀態：' + t.status +
    (isNum_(t.progress) ? '｜進度：' + t.progress + '%' : '') + (t.latest ? '｜最新回報：' + t.latest : '') +
    (t.waitingFor ? '｜等待：' + t.waitingFor : '') + '｜期限：' + dateStr_(t.due) + (isOverdue_(t, today) ? '（已逾期）' : '');
}

function logsBetween_(from, to, name) {
  const vals = sheet_(SHEET.LOG).getDataRange().getValues().slice(1);
  return vals.filter(r => {
    const d = dateStr_(r[0]);
    return d >= from && d <= to && (!name || String(r[2]).trim() === name);
  }).map(r => ({ day: dateStr_(r[0]), time: fmt_(r[0], 'MM/dd HH:mm'), id: String(r[1]), actor: String(r[2]), status: String(r[3]), progress: r[4], content: String(r[5]), source: String(r[6]) }));
}

function aiDailyText_(name) {
  const today = fmt_(new Date(), 'yyyy-MM-dd');
  const tasks = readTasks_().filter(t => t.assignee === name &&
    (t.status !== '完成' || (t.doneAt instanceof Date && fmt_(t.doneAt, 'yyyy-MM-dd') === today)));
  const logs = logsBetween_(today, today, name).filter(l => l.status !== '刪除');
  const prompt = '請根據以下資料，替「' + name + '」寫今天的工作進度摘要，給主管快速閱讀。\n' +
    '要求：3～6 行條列；先寫今天完成或有進展的事，再寫卡關／等待外部的事與需要主管協助之處，最後一行寫明日重點。不要逐項照抄。\n\n' +
    '【今天的回報紀錄】\n' + (logs.length ? logs.map(l => l.time + ' #' + l.id + ' ' + l.status + (l.progress !== '' ? ' ' + l.progress + '%' : '') + ' ' + l.content).join('\n') : '（今天沒有在系統更新）') +
    '\n\n【手上的工作】\n' + (tasks.length ? tasks.map(t => taskBrief_(t, today)).join('\n') : '（無）');
  return gemini_(prompt);
}

/** 團隊總覽：單一員工的 AI 簡要說明 */
function api_aiPerson(token, name) {
  mustManager_(token);
  const today = fmt_(new Date(), 'yyyy-MM-dd');
  const from = fmt_(new Date(Date.now() - 6 * 864e5), 'yyyy-MM-dd');
  const tasks = readTasks_().filter(t => t.assignee === name && (t.status !== '完成' || (t.doneAt instanceof Date && dateStr_(t.doneAt) >= from)));
  const logs = logsBetween_(from, today, name).filter(l => l.status !== '刪除');
  const prompt = '請用 2～4 句話，說明「' + name + '」目前的工作狀況，給主管參考：手上件數與重點工作、近 7 天的進展、逾期或卡關、是否需要協助。不要用條列，不要寫標題。\n\n' +
    '【工作】\n' + (tasks.length ? tasks.map(t => taskBrief_(t, today)).join('\n') : '（無）') +
    '\n\n【近 7 天回報】\n' + (logs.length ? logs.map(l => l.time + ' #' + l.id + ' ' + l.status + ' ' + l.content).join('\n') : '（沒有回報紀錄）');
  return gemini_(prompt);
}

/** 主管：把打字／貼上的工作清單交給 AI 整理成匯入用的表格列 */
function api_aiParseTasks(token, text, defaultDue) {
  mustManager_(token);
  text = String(text || '').trim();
  if (!text) throw new Error('請先輸入或貼上工作內容');
  if (text.length > 20000) throw new Error('文字太長（超過 2 萬字），請分成幾次整理');
  const people = getPeople_();
  const today = fmt_(new Date(), 'yyyy-MM-dd');
  const plist = readProjects_().filter(x => x.active);
  const projects = plist.length ? plist.map(x => (x.code ? x.code + ' ' : '') + x.name) : readTasks_().map(t => t.project).filter((v, i, a) => v && a.indexOf(v) === i).slice(0, 80);
  const roster = people.map(p => p.name + (p.line && p.line !== p.name ? '（LINE：' + p.line + '）' : '')).join('、');
  const system = '你是工程顧問公司的專案助理，負責把主管或同仁打的工作清單，整理成系統可以匯入的資料。只輸出 JSON，不要任何說明文字。不可捏造原文沒有的內容。';
  const prompt = '今天是 ' + today + '（台灣時間）。請把下面的文字整理成工作清單，輸出 JSON 陣列，每一件工作一個物件，欄位：\n' +
    '- assignee：承辦人姓名，必須是人員名單中的「姓名」；文字中出現 LINE 名稱、全名或暱稱時，換成對應的姓名。像「宇婷預計事項如下：」這類標題，代表後面的工作都屬於這個人，直到出現下一個人。看不出是誰就填空字串。\n' +
    '- type：有專案名稱填「專案執行」，否則填「臨時代辦」。\n' +
    (plist.length ? '- project：從【專案列表】挑出最符合的一個，只填列表裡的「專案名稱」原文（不含案號）；文字裡的簡稱或案號也要對應過去（例如「北市圖資案」可能對應社會住宅整合服務暨圖文管理機制）。找不到相符的就填空字串，視為其他交辦事項。\n' : '- project：專案或案件名稱（例如「國家住都中心-PMIS案」「北市圖資案」）。通常是工作開頭、逗號前的案名；優先使用既有專案名稱的寫法。沒有就填空字串。\n') +
    '- content：工作內容本身，去掉編號、案名與括號中的進度說明，保持原意與原用詞。\n' +
    '- due：需完成日期 yyyy-MM-dd。文字有寫「11/30前完成」「今日完成」「明天」等才填（今日完成＝今天）；沒寫就填空字串，不要自己推測。\n' +
    '- progress：文字中的百分比數字（例如 40% 或 (69%) 填 40、69），沒有填空字串。\n' +
    '- status：只能是「未開始」「進行中」「等待外部」「暫停」「完成」或空字串。寫「已完成」→完成；「待○○確認／等待○○／需○○協助」→等待外部；「暫停／暫緩／擱置」→暫停；有進度或「辦理中、調整中、撰寫中」→進行中；看不出來填空字串。\n' +
    '- waitingFor：狀態是等待外部時，等待的對象（例如「叡揚」「住都中心」），否則空字串。\n' +
    '- latest：括號或後半段的進度說明（例如「目前辦理至八德三號，先進行其他社宅的元件資訊更新」），沒有填空字串。\n' +
    '- link：工作下一行或文字中的網址，沒有填空字串。\n' +
    '忽略開頭的 @提及、問候語與「謝謝」。編號跳號或格式不一致沒關係，每一條工作都要保留，不要合併或刪減。\n\n' +
    '【人員名單】' + roster + '\n' +
    (plist.length ? '【專案列表】\n' + projects.join('\n') : '【既有專案名稱】' + (projects.length ? projects.join('、') : '（無）')) + '\n\n' +
    '【要整理的文字】\n' + text;
  const raw = gemini_(prompt, null, null, 90000, { json: true, system: system });
  let arr;
  try {
    const m = raw.replace(/^```(?:json)?\s*/i, '').replace(/```\s*$/, '').trim();
    arr = JSON.parse(m.slice(m.indexOf('['), m.lastIndexOf(']') + 1));
  } catch (e) {
    throw new Error('AI 回傳的格式無法辨識，請再試一次（或把文字分成幾段）');
  }
  if (!Array.isArray(arr)) throw new Error('AI 回傳的格式無法辨識，請再試一次');
  const names = people.map(p => p.name);
  const byLine = {}; people.forEach(p => { if (p.line) byLine[String(p.line).trim()] = p.name; });
  const s_ = v => (v == null ? '' : String(v)).trim();
  const rows = arr.filter(o => o && s_(o.content)).map(o => {
    let who = s_(o.assignee);
    if (who && names.indexOf(who) < 0) who = byLine[who] || names.find(n => who.indexOf(n) >= 0 || n.indexOf(who) >= 0) || who;
    const pg = parseFloat(String(o.progress == null ? '' : o.progress).replace('%', ''));
    const st = s_(o.status) ? (normStatus_(s_(o.status)) || '') : '';
    let pname = s_(o.project);
    if (pname && plist.length) pname = resolveProject_(plist, pname) || pname;
    return {
      assignee: who, type: !pname ? '臨時代辦' : '專案執行', project: pname, content: s_(o.content),
      due: /^\d{4}-\d{2}-\d{2}$/.test(s_(o.due)) ? s_(o.due) : '', progress: isNaN(pg) ? '' : Math.max(0, Math.min(100, Math.round(pg))),
      status: st === '待確認' ? '進行中' : st, waitingFor: st === '等待外部' ? s_(o.waitingFor) : '', latest: s_(o.latest), link: s_(o.link)
    };
  });
  if (!rows.length) throw new Error('AI 沒有整理出任何工作，請確認文字內容');
  return { rows: rows, model: LAST_AI_MODEL || '' };
}

/** 最高管理者：指定區間的員工辦理狀況分析 */
function api_aiRange(token, from, to, who) {
  const actor = auth_(token);
  const me = findPerson_(getPeople_(), actor);
  if (!me) throw new Error('請重新登入');
  if (me.role !== '主管') who = actor; /* 員工只能分析自己的工作 */
  if (!/^\d{4}-\d{2}-\d{2}$/.test(from) || !/^\d{4}-\d{2}-\d{2}$/.test(to) || from > to) throw new Error('請選擇正確的日期區間');
  const today = fmt_(new Date(), 'yyyy-MM-dd');
  const people = getPeople_().filter(p => !who || p.name === who);
  const all = readTasks_();
  const inRange = d => d && d >= from && d <= to;
  const blocks = people.map(p => {
    const mine = all.filter(t => t.assignee === p.name);
    const assigned = mine.filter(t => inRange(dateStr_(t.assignedAt)));
    const done = mine.filter(t => t.status === '完成' && inRange(dateStr_(t.doneAt)));
    const open = mine.filter(t => t.status !== '完成');
    const logs = logsBetween_(from, to, p.name).filter(l => l.status !== '刪除');
    if (!assigned.length && !done.length && !open.length && !logs.length) return '';
    return '### ' + p.name + '（' + p.role + '）\n' +
      '區間內新指派 ' + assigned.length + ' 件、完成 ' + done.length + ' 件、目前未完成 ' + open.length + ' 件（其中逾期 ' + open.filter(t => isOverdue_(t, today)).length + ' 件）、回報 ' + logs.length + ' 次\n' +
      '完成：\n' + (done.map(t => '- ' + lineCore_(t)).join('\n') || '- 無') + '\n' +
      '未完成：\n' + (open.map(t => '- ' + taskBrief_(t, today)).join('\n') || '- 無') + '\n' +
      '回報紀錄（最多 40 筆）：\n' + (logs.slice(-40).map(l => '- ' + l.time + ' #' + l.id + ' ' + l.status + ' ' + l.content).join('\n') || '- 無');
  }).filter(Boolean);
  if (!blocks.length) return '這段期間沒有任何工作或回報紀錄。';
  const prompt = '請分析 ' + from + ' 至 ' + to + ' 期間' + (who ? '「' + who + '」' : '團隊各員工') + '的工作辦理狀況，' + (me.role === '主管' ? '給公司最高管理者閱讀' : '給本人自我回顧，語氣具體，最後給出接下來的建議') + '。\n' +
    '請依序輸出：\n## 整體概況（2～3 句，含完成件數與重點）\n## 各員工辦理狀況（每人 2～3 點：完成什麼、進行中重點、效率與回報情形）\n## 風險與卡關（逾期、等待外部過久、久未回報）\n## 建議（3 點以內，具體可執行）\n\n' +
    blocks.join('\n\n');
  return gemini_(prompt);
}

/* ───────────── Excel 匯出（分天）與批次回報 ───────────── */

/** 匯出區間資料；員工只能匯出自己，主管可指定人員（空白＝全部） */
function api_exportRange(token, from, to, who) {
  const actor = auth_(token);
  const people = getPeople_();
  const me = mustPerson_(people, actor);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(from) || !/^\d{4}-\d{2}-\d{2}$/.test(to) || from > to) throw new Error('請選擇正確的日期區間');
  if (dayDiffStr_(from, to) > 366) throw new Error('區間最長一年');
  const mgr = me.role === '主管';
  const names = mgr ? (who ? [who] : people.map(p => p.name)) : [actor];
  const inNames = n => names.indexOf(n) >= 0;
  const tasks = readTasks_();
  const byId = {}; tasks.forEach(t => { byId[t.id] = t; });
  const today = fmt_(new Date(), 'yyyy-MM-dd');
  const logs = sheet_(SHEET.LOG).getDataRange().getValues().slice(1).filter(r => {
    const d = dateStr_(r[0]); const t = byId[String(r[1])];
    const owner = t ? t.assignee : String(r[2]);
    return d >= from && d <= to && inNames(owner);
  }).map(r => {
    const t = byId[String(r[1])] || {};
    return { day: dateStr_(r[0]), time: fmt_(r[0], 'HH:mm'), id: String(r[1]), assignee: t.assignee || String(r[2]), actor: String(r[2]),
      project: t.project || '', content: t.content || '', type: t.type || '', status: String(r[3]), progress: r[4] === '' ? '' : r[4], note: String(r[5] || ''), source: String(r[6] || '') };
  });
  const list = tasks.filter(t => inNames(t.assignee) && dateStr_(t.assignedAt) <= to && (t.status !== '完成' || dateStr_(t.doneAt) >= from))
    .map(t => ({ id: t.id, assignee: t.assignee, type: t.type, project: t.project, content: t.content, status: t.status, progress: t.progress, latest: t.latest,
      waitingFor: t.waitingFor, assignedAt: dateStr_(t.assignedAt), startedAt: dateStr_(t.startedAt), doneAt: dateStr_(t.doneAt), due: dateStr_(t.due), overdue: isOverdue_(t, today) }));
  const rsh = ss_().getSheetByName(SHEET.REPORTS);
  const reports = (rsh && rsh.getLastRow() > 1 ? rsh.getRange(2, 1, rsh.getLastRow() - 1, 6).getValues() : [])
    .filter(r => { const d = dateStr_(r[0]); return d >= from && d <= to && inNames(String(r[1]).trim()); })
    .map(r => ({ day: dateStr_(r[0]), name: String(r[1]).trim(), time: fmt_(r[2], 'HH:mm'), text: String(r[3] || ''), ai: String(r[4] || '') }));
  const leaves = readLeaves_().filter(l => l.from <= to && l.to >= from && inNames(l.name));
  return { from, to, who: mgr ? (who || '') : actor, names, logs, tasks: list, reports, leaves };
}
function dayDiffStr_(a, b) { return Math.round((new Date(b + 'T00:00:00Z') - new Date(a + 'T00:00:00Z')) / 864e5); }

/** 批次回報今日進度（Excel）：每列 {id, status, progress, content, waitingFor} */
function api_batchReport(token, rows) {
  const actor = auth_(token);
  const people = getPeople_();
  const result = { updated: 0, errors: [] };
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    let mine = false;
    const map = {}; readTasks_().forEach(t => { map[t.id] = t; });
    (rows || []).forEach((r, i) => {
      const rowNo = r._row || i + 2;
      const id = String(r.id || '').trim().toUpperCase();
      const t = map[id];
      try {
        if (!t) throw new Error('找不到工作 #' + id);
        checkCanReport_(t, actor, people);
        const st = r.status ? normStatus_(r.status) : '';
        if (r.status && !st) throw new Error('看不懂狀態「' + r.status + '」');
        applyReport_(t, actor, { status: st, progress: r.progress, content: String(r.content || '').trim(), waitingFor: String(r.waitingFor || '').trim() }, 'Excel', '', people);
        if (t.assignee === actor) mine = true;
        result.updated++;
      } catch (e) {
        result.errors.push('第 ' + rowNo + ' 列：' + e.message);
      }
    });
    if (mine) markReported_(actor);
  } finally {
    lock.releaseLock();
  }
  result.data = bootstrap_(actor);
  return result;
}

/* ───────────── 請假 ───────────── */

function readLeaves_() {
  const sh = ss_().getSheetByName(SHEET.LEAVES);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, LEAVE_COLS.length).getValues()
    .filter(r => String(r[0]).trim() && String(r[1]).trim())
    .map(r => {
      const from = dateStr_(r[2]);
      return {
        id: String(r[0]).trim(), name: String(r[1]).trim(), from: from, to: dateStr_(r[3]) || from,
        part: LEAVE_PARTS.indexOf(String(r[4]).trim()) >= 0 ? String(r[4]).trim() : '全天',
        kind: String(r[5] || '').trim(), reason: String(r[6] || ''), by: String(r[7] || ''),
        at: r[8] instanceof Date ? fmt_(r[8], 'yyyy-MM-dd HH:mm') : String(r[8] || '')
      };
    });
}

/** 某一天誰請假：{ 姓名: '全天'|'上午'|'下午' }（同一天上午＋下午都請＝全天） */
function leaveMap_(leaves, day) {
  const m = {};
  leaves.forEach(l => {
    if (day < l.from || day > l.to) return;
    const cur = m[l.name];
    m[l.name] = !cur ? l.part : (cur === l.part ? cur : '全天');
  });
  return m;
}

function leaveOn_(name, day) { return leaveMap_(readLeaves_().filter(l => l.name === name), day)[name] || ''; }

/** 主管看全部；員工只看自己。只回傳近 60 天與之後的紀錄 */
function api_leaves(token) {
  const actor = auth_(token);
  const people = getPeople_();
  const me = mustPerson_(people, actor);
  const since = fmt_(new Date(Date.now() - 60 * 864e5), 'yyyy-MM-dd');
  const list = readLeaves_().filter(l => l.to >= since && (me.role === '主管' || l.name === actor))
    .sort((a, b) => a.from < b.from ? 1 : a.from > b.from ? -1 : 0);
  return { leaves: list, kinds: LEAVE_KINDS, today: fmt_(new Date(), 'yyyy-MM-dd') };
}

/** 員工只能幫自己請假；主管可以幫任何人登記 */
function api_addLeave(token, p) {
  const actor = auth_(token);
  const people = getPeople_();
  const me = mustPerson_(people, actor);
  p = p || {};
  const name = me.role === '主管' ? String(p.name || actor).trim() : actor;
  if (!findPerson_(people, name)) throw new Error('找不到人員「' + name + '」');
  const from = String(p.from || '').trim(), to = String(p.to || p.from || '').trim();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(from) || !/^\d{4}-\d{2}-\d{2}$/.test(to)) throw new Error('請選擇請假日期');
  if (from > to) throw new Error('結束日期不能早於開始日期');
  if (dayDiffStr_(from, to) > 90) throw new Error('一次最多登記 90 天');
  const part = LEAVE_PARTS.indexOf(p.part) >= 0 ? p.part : '全天';
  if (part !== '全天' && from !== to) throw new Error('半天假只能選同一天');
  const kind = String(p.kind || '').trim() || '事假';
  const reason = String(p.reason || '').trim().slice(0, 200);
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const clash = readLeaves_().find(l => l.name === name && l.from <= to && l.to >= from &&
      (l.part === '全天' || part === '全天' || l.part === part));
    if (clash) throw new Error(name + ' 在 ' + clash.from + (clash.to !== clash.from ? '～' + clash.to : '') + ' 已經登記過' + clash.part + '請假');
    const id = 'L' + Utilities.getUuid().replace(/-/g, '').slice(0, 10).toUpperCase();
    sheet_(SHEET.LEAVES).appendRow([id, name, from, to, part, kind, reason, actor, new Date()]);
  } finally {
    lock.releaseLock();
  }
  const r = api_leaves(token);
  r.data = bootstrap_(actor);
  return r;
}

/** 員工只能刪自己的；主管可以刪任何人的 */
function api_deleteLeave(token, id) {
  const actor = auth_(token);
  const people = getPeople_();
  const me = mustPerson_(people, actor);
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sh = sheet_(SHEET.LEAVES);
    const n = sh.getLastRow() - 1;
    const ids = n > 0 ? sh.getRange(2, 1, n, 2).getValues() : [];
    const i = ids.findIndex(r => String(r[0]).trim() === String(id));
    if (i < 0) throw new Error('找不到這筆請假');
    if (me.role !== '主管' && String(ids[i][1]).trim() !== actor) throw new Error('只能刪除自己的請假');
    sh.deleteRow(i + 2);
  } finally {
    lock.releaseLock();
  }
  const r = api_leaves(token);
  r.data = bootstrap_(actor);
  return r;
}

/* ───────────── 專案列表 ───────────── */

function ensureProjects_(ss) {
  ss = ss || ss_();
  if (ss.getSheetByName(SHEET.PROJECTS)) return;
  const sh = ensureSheet_(ss, SHEET.PROJECTS, PROJECT_COLS);
  sh.getRange('A:D').setNumberFormat('@');
  if (DEFAULT_PROJECTS.length) sh.getRange(2, 1, DEFAULT_PROJECTS.length, 4).setValues(DEFAULT_PROJECTS.map(r => [r[0], r[1], '進行中', '']));
}

let PROJ_CACHE_ = null;  // 同一次執行內重複讀取時共用，寫入後清掉
function readProjects_() {
  if (PROJ_CACHE_) return PROJ_CACHE_;
  ensureProjects_();
  const sh = ss_().getSheetByName(SHEET.PROJECTS);
  if (!sh || sh.getLastRow() < 2) return (PROJ_CACHE_ = []);
  const list = sh.getRange(2, 1, sh.getLastRow() - 1, PROJECT_COLS.length).getValues()
    .map((r, i) => ({ row: i + 2, code: String(r[0] || '').trim(), name: String(r[1] || '').trim(), status: String(r[2] || '').trim() || '進行中', note: String(r[3] || '') }))
    .filter(x => x.name)
    .map(x => Object.assign(x, { active: x.status !== '結案' }));
  return (PROJ_CACHE_ = list);
}

const pkey_ = v => String(v || '').replace(/[\s「」『』"']/g, '').toLowerCase();

/** 依名稱或案號找專案，回傳專案名稱；找不到回傳空字串 */
function resolveProject_(list, v) {
  const k = pkey_(v);
  if (!k) return '';
  let hit = list.find(x => pkey_(x.name) === k) || list.find(x => x.code && pkey_(x.code) === k);
  if (!hit) { const m = String(v).match(/[A-Z]{3}\s*\d{6}[A-Z]?/i); if (m) hit = list.find(x => x.code && pkey_(x.code) === pkey_(m[0])); }
  return hit ? hit.name : '';
}

/**
 * 工作的專案檢查：有專案列表時，專案執行必須選列表裡（進行中）的專案；
 * 空白或「其他交辦事項」＝臨時代辦。keep：修改時保留原本的舊名稱也可以。
 */
function checkProject_(type, project, keep) {
  const raw = String(project || '').trim();
  if (/臨時/.test(String(type || '')) || !raw || raw === OTHER_PROJECT) return { type: '臨時代辦', project: '' };
  const list = readProjects_();
  if (!list.length) return { type: '專案執行', project: raw };
  if (keep && raw === keep) return { type: '專案執行', project: raw };
  const name = resolveProject_(list.filter(x => x.active), raw);
  if (!name) throw new Error('專案「' + raw + '」不在專案列表，請從清單選擇，或選「' + OTHER_PROJECT + '」');
  return { type: '專案執行', project: name };
}

/** 最高管理者：新增或修改專案；改名時，使用舊名稱的工作一起更新 */
function api_saveProject(token, p, original) {
  const actor = mustSuper_(token);
  p = p || {};
  const code = String(p.code || '').replace(/\s+/g, '').toUpperCase();
  const name = String(p.name || '').trim().slice(0, 200);
  const status = p.status === '結案' ? '結案' : '進行中';
  const note = String(p.note || '').trim().slice(0, 300);
  if (!name) throw new Error('請輸入專案名稱');
  if (name === OTHER_PROJECT) throw new Error('「' + OTHER_PROJECT + '」是保留選項，不用新增');
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  let renamed = 0;
  try {
    const list = readProjects_();
    const sh = sheet_(SHEET.PROJECTS);
    const dup = list.find(x => x.name === name && x.name !== original);
    if (dup) throw new Error('已經有「' + name + '」這個專案');
    if (original) {
      const old = list.find(x => x.name === original);
      if (!old) throw new Error('找不到專案「' + original + '」，可能已被刪除');
      sh.getRange(old.row, 1, 1, 4).setValues([[code, name, status, note]]);
      PROJ_CACHE_ = null;
      if (name !== original) {
        const tasks = readTasks_().filter(t => t.project === original);
        tasks.forEach(t => { t.project = name; writeTask_(t); });
        renamed = tasks.length;
      }
    } else {
      sh.appendRow([code, name, status, note]);
      PROJ_CACHE_ = null;
    }
  } finally {
    lock.releaseLock();
  }
  const r = bootstrap_(actor);
  r.renamed = renamed;
  return r;
}

/** 最高管理者：刪除專案（還有工作使用時不能刪，請改成結案） */
function api_deleteProject(token, name) {
  const actor = mustSuper_(token);
  const used = readTasks_().filter(t => t.project === name).length;
  if (used) throw new Error('還有 ' + used + ' 件工作使用「' + name + '」，不能刪除；可以把狀態改成「結案」');
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const hit = readProjects_().find(x => x.name === name);
    if (!hit) throw new Error('找不到專案「' + name + '」');
    sheet_(SHEET.PROJECTS).deleteRow(hit.row);
    PROJ_CACHE_ = null;
  } finally {
    lock.releaseLock();
  }
  return bootstrap_(actor);
}

/** 最高管理者：Excel 匯入專案（依專案名稱新增或更新） */
function api_importProjects(token, rows) {
  const actor = mustSuper_(token);
  const result = { added: 0, updated: 0, errors: [] };
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sh = sheet_(SHEET.PROJECTS);
    (rows || []).forEach((r, i) => {
      const name = String(r.name || '').trim();
      const code = String(r.code || '').replace(/\s+/g, '').toUpperCase();
      if (!name) { if (code) result.errors.push('第 ' + (r._row || i + 2) + ' 列：專案名稱空白'); return; }
      if (name === OTHER_PROJECT || /備標/.test(code)) return;
      const status = /結案|停用/.test(String(r.status || '')) ? '結案' : '進行中';
      const hit = readProjects_().find(x => x.name === name);
      if (hit) { sh.getRange(hit.row, 1, 1, 4).setValues([[code || hit.code, name, status, String(r.note || hit.note || '')]]); result.updated++; }
      else { sh.appendRow([code, name, status, String(r.note || '')]); result.added++; }
      PROJ_CACHE_ = null;
    });
  } finally {
    lock.releaseLock();
  }
  result.data = bootstrap_(actor);
  return result;
}

/* ───────────── 行事曆 ───────────── */

function readEvents_() {
  const sh = ss_().getSheetByName(SHEET.EVENTS);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, EVENT_COLS.length).getValues()
    .filter(r => String(r[0]).trim() && String(r[5]).trim())
    .map(r => {
      const from = dateStr_(r[1]);
      const tm = v => v instanceof Date ? fmt_(v, 'HH:mm') : String(v || '').trim().slice(0, 5);
      return {
        id: String(r[0]).trim(), from: from, to: dateStr_(r[2]) || from, start: tm(r[3]), end: tm(r[4]),
        title: String(r[5]).trim(), place: String(r[6] || '').trim(), who: String(r[7] || '').trim() || '全員',
        note: String(r[8] || ''), by: String(r[9] || '').trim()
      };
    });
}
function eventFor_(e, name) { return e.who === '全員' || supList_(e.who).indexOf(name) >= 0 || e.by === name; }

/** 行事曆：指定區間的行程與請假（主管看全部；員工看自己的與「全員」行程） */
function api_calendar(token, from, to) {
  const actor = auth_(token);
  const me = mustPerson_(getPeople_(), actor);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(from) || !/^\d{4}-\d{2}-\d{2}$/.test(to) || from > to) throw new Error('日期區間不正確');
  const mgr = me.role === '主管';
  const hit = x => x.from <= to && x.to >= from;
  return {
    from: from, to: to,
    events: readEvents_().filter(e => hit(e) && (mgr || eventFor_(e, actor))),
    leaves: readLeaves_().filter(l => hit(l) && (mgr || l.name === actor)).map(l => ({ id: l.id, name: l.name, from: l.from, to: l.to, part: l.part, kind: l.kind }))
  };
}

/** 新增或修改行程：建立的人或主管可以修改 */
function api_saveEvent(token, ev) {
  const actor = auth_(token);
  const people = getPeople_();
  const me = mustPerson_(people, actor);
  ev = ev || {};
  const title = String(ev.title || '').trim().slice(0, 100);
  if (!title) throw new Error('請輸入行程名稱');
  const from = String(ev.from || '').trim(), to = String(ev.to || ev.from || '').trim();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(from) || !/^\d{4}-\d{2}-\d{2}$/.test(to)) throw new Error('請選擇日期');
  if (from > to) throw new Error('結束日期不能早於開始日期');
  if (dayDiffStr_(from, to) > 60) throw new Error('一個行程最多 60 天');
  const tm = v => /^\d{1,2}:\d{2}$/.test(String(v || '').trim()) ? ('0' + String(v).trim()).slice(-5) : '';
  const start = tm(ev.start), end = tm(ev.end);
  if (start && end && from === to && end < start) throw new Error('結束時間不能早於開始時間');
  let who = Array.isArray(ev.who) ? ev.who : supList_(ev.who);
  who = who.map(x => String(x).trim()).filter((x, i, a) => x && a.indexOf(x) === i);
  if (who.indexOf('全員') >= 0) who = ['全員'];
  who.forEach(n => { if (n !== '全員' && !findPerson_(people, n)) throw new Error('找不到人員「' + n + '」'); });
  if (!who.length) who = [actor];
  const row = [null, from, to, start, end, title, String(ev.place || '').trim().slice(0, 100), who.join('、'), String(ev.note || '').trim().slice(0, 500)];
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sh = sheet_(SHEET.EVENTS);
    if (ev.id) {
      const n = sh.getLastRow() - 1;
      const ids = n > 0 ? sh.getRange(2, 1, n, 10).getValues() : [];
      const i = ids.findIndex(r => String(r[0]).trim() === String(ev.id));
      if (i < 0) throw new Error('找不到這個行程，可能已被刪除');
      if (me.role !== '主管' && String(ids[i][9]).trim() !== actor) throw new Error('只能修改自己建立的行程');
      row[0] = ev.id;
      sh.getRange(i + 2, 1, 1, row.length).setValues([row]);
    } else {
      row[0] = 'E' + Utilities.getUuid().replace(/-/g, '').slice(0, 10).toUpperCase();
      sh.appendRow(row.concat([actor, new Date()]));
    }
  } finally {
    lock.releaseLock();
  }
  return { id: row[0] };
}

function api_deleteEvent(token, id) {
  const actor = auth_(token);
  const me = mustPerson_(getPeople_(), actor);
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sh = sheet_(SHEET.EVENTS);
    const n = sh.getLastRow() - 1;
    const ids = n > 0 ? sh.getRange(2, 1, n, 10).getValues() : [];
    const i = ids.findIndex(r => String(r[0]).trim() === String(id));
    if (i < 0) throw new Error('找不到這個行程');
    if (me.role !== '主管' && String(ids[i][9]).trim() !== actor) throw new Error('只能刪除自己建立的行程');
    sh.deleteRow(i + 2);
  } finally {
    lock.releaseLock();
  }
  return true;
}

function eventLine_(e) {
  return (e.start ? e.start + (e.end ? '～' + e.end : '') + ' ' : '') + e.title + (e.place ? '（' + e.place + '）' : '') +
    (e.from !== e.to ? '［' + e.from.slice(5).replace('-', '/') + '～' + e.to.slice(5).replace('-', '/') + '］' : '');
}

/* ───────────── 人員管理（主管） ───────────── */

function mustManager_(token) {
  const actor = auth_(token);
  if (!isManager_(getPeople_(), actor)) throw new Error('只有主管可以使用此功能');
  return actor;
}

function peopleForAdmin_() {
  return getPeople_().map(p => ({ name: p.name, role: p.role, super: !!p.super, email: p.email, line: p.line, account: p.account, hasPassword: !!p.password,
    supervisor: p.supervisor, gender: p.gender, avatar: p.avatar }));
}

function api_people(token) {
  mustManager_(token);
  return peopleForAdmin_();
}

/** 新增或修改一位人員；original 為修改前姓名（新增時留空）；密碼留空表示不變 */
function api_savePerson(token, p, original) {
  const actor = mustManager_(token);
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    upsertPerson_(p, original || '', actor);
  } finally {
    lock.releaseLock();
  }
  return { people: peopleForAdmin_(), data: bootstrap_(actor) };
}

function api_deletePerson(token, name) {
  const actor = mustManager_(token);
  if (name === actor) throw new Error('不能刪除自己的帳號');
  const people = getPeople_();
  const target = findPerson_(people, name);
  if (!target) throw new Error('找不到人員：' + name);
  const meP = findPerson_(people, actor);
  if (target.role === '主管' && !(meP && meP.super)) throw new Error('只有管理者可以刪除主管');
  if (target.super) throw new Error('不能刪除管理者帳號');
  if (target.role === '主管' && people.filter(p => p.role === '主管').length <= 1) throw new Error('至少要保留一位主管');
  const open = readTasks_().filter(t => t.assignee === name && t.status !== '完成').length;
  if (open) throw new Error(name + ' 還有 ' + open + ' 件未完成的工作，請先轉派');
  const sh = sheet_(SHEET.PEOPLE);
  const vals = sh.getDataRange().getValues();
  const col = vals[0].map(String).indexOf('姓名');
  for (let i = vals.length - 1; i >= 1; i--) if (String(vals[i][col]).trim() === name) sh.deleteRow(i + 1);
  return { people: peopleForAdmin_(), data: bootstrap_(actor) };
}

/** Excel 批次匯入人員：依姓名比對，已存在就更新，不存在就新增 */
function api_importPeople(token, rows) {
  const actor = mustManager_(token);
  const result = { added: 0, updated: 0, errors: [] };
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    (rows || []).forEach((r, i) => {
      try {
        const exists = !!findPerson_(getPeople_(), String(r.name || '').trim());
        upsertPerson_(r, exists ? String(r.name).trim() : '', actor, true);
        if (exists) result.updated++; else result.added++;
      } catch (e) {
        result.errors.push('第 ' + (r._row || i + 2) + ' 列：' + e.message);
      }
    });
  } finally {
    lock.releaseLock();
  }
  result.people = peopleForAdmin_();
  result.data = bootstrap_(actor);
  return result;
}

function upsertPerson_(p, original, actor, fromImport) {
  const name = String(p.name || '').trim();
  const actorP = findPerson_(getPeople_(), actor);
  const isSuper = !!(actorP && actorP.super);
  let roleRaw = /管理者/.test(String(p.role || '')) ? '管理者' : (/主管/.test(String(p.role || '')) ? '主管' : '員工');
  const email = String(p.email || '').trim().toLowerCase();
  const account = String(p.account || '').trim();
  const password = p.password == null ? '' : String(p.password);
  if (!name) throw new Error('姓名不可空白');
  if (email && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) throw new Error('Email 格式不正確：' + email);
  const people = getPeople_();
  const others = people.filter(x => x.name !== original);
  if (others.some(x => x.name === name)) throw new Error('姓名「' + name + '」已存在');
  if (account && others.some(x => x.account && x.account.toLowerCase() === account.toLowerCase())) throw new Error('帳號「' + account + '」已被使用');
  const old = original ? findPerson_(people, original) : null;
  if (original && !old) throw new Error('找不到人員：' + original);
  // 角色與直屬主管只有管理者能設定；一般主管只能維護員工的基本資料
  let supervisor = p.supervisor == null ? (old ? old.supervisor : '') : String(p.supervisor || '').trim();
  if (!isSuper) {
    if (old && old.role === '主管' && old.name !== actor) throw new Error('只有管理者可以修改主管的資料');
    roleRaw = old ? (old.roleRaw || old.role) : '員工';
    supervisor = old ? old.supervisor : '';
  }
  if (old && old.super && roleRaw !== '管理者' && old.name === actor) roleRaw = '管理者';   // 管理者不能把自己降級
  const supNames = supList_(supervisor).filter(n => n !== name);
  supNames.forEach(n => { if (!people.some(x => x.name === n && x.role === '主管')) throw new Error('直屬主管「' + n + '」不是主管（請先建立這位主管）'); });
  supervisor = supNames.join('、');
  const gender = p.gender == null ? (old ? old.gender : '') : (p.gender === '女' ? '女' : (p.gender === '男' ? '男' : ''));
  const avatar = p.avatar == null ? (old ? old.avatar : 0) : (parseInt(p.avatar, 10) || 0);
  if (account && !password && !(old && old.password)) throw new Error('有帳號就要設定密碼');
  if (password && password.length < 4) throw new Error('密碼至少 4 個字');

  const sh = sheet_(SHEET.PEOPLE);
  ensurePeopleCols_();
  const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
  const rec = {
    '姓名': name, '角色': roleRaw, 'Email': email, '直屬主管': supervisor, '性別': gender, '造型': avatar || '',
    'LINE名稱': p.line == null && old ? old.line : String(p.line || '').trim(),
    '帳號': fromImport && !account && old ? old.account : account,
    '密碼': password || (old ? old.password : '')
  };
  if (old) {
    const vals = sh.getDataRange().getValues();
    const col = head.indexOf('姓名');
    let row = -1;
    for (let i = 1; i < vals.length; i++) if (String(vals[i][col]).trim() === original) { row = i + 1; break; }
    const cur = vals[row - 1];
    sh.getRange(row, 1, 1, head.length).setValues([head.map((h, i) => (h in rec) ? rec[h] : cur[i])]);
    if (name !== original) { renameInTasks_(original, name); renameSupervisor_(original, name); }
  } else {
    sh.appendRow(head.map(h => (h in rec) ? rec[h] : ''));
  }
}

function renameSupervisor_(from, to) {
  const sh = sheet_(SHEET.PEOPLE);
  const vals = sh.getDataRange().getValues();
  const c = vals[0].map(String).indexOf('直屬主管');
  if (c < 0 || vals.length < 2) return;
  sh.getRange(2, c + 1, vals.length - 1, 1).setValues(vals.slice(1).map(r => [supList_(r[c]).map(n => n === from ? to : n).join('、')]));
}

/** 改名時一併更新工作的承辦人／負責人 */
function renameInTasks_(from, to) {
  const sh = sheet_(SHEET.TASKS);
  const vals = sh.getDataRange().getValues();
  if (vals.length < 2) return;
  const head = vals[0].map(String);
  [head.indexOf('承辦人'), head.indexOf('負責人')].forEach(c => {
    if (c < 0) return;
    const colVals = vals.slice(1).map(r => [String(r[c]).trim() === from ? to : r[c]]);
    sh.getRange(2, c + 1, colVals.length, 1).setValues(colVals);
  });
}

/* ───────────── Excel 批次匯入工作（主管） ───────────── */

function api_importTasks(token, rows, notify) {
  const actor = mustManager_(token);
  const people = getPeople_();
  const result = { added: 0, errors: [] };
  const valid = [];
  (rows || []).forEach((r, i) => {
    const rowNo = r._row || i + 2;
    const content = String(r.content || '').trim();
    const assignee = String(r.assignee || '').trim();
    const due = String(r.due || '').trim();
    const errs = [];
    if (!content) errs.push('工作內容空白');
    if (!assignee) errs.push('承辦人空白');
    else if (!findPerson_(people, assignee)) errs.push('人員表沒有「' + assignee + '」');
    if (!/^\d{4}-\d{2}-\d{2}$/.test(due)) errs.push('需完成日期格式不正確');
    const st = r.status ? normStatus_(r.status) : '未開始';
    if (r.status && !st) errs.push('看不懂狀態「' + r.status + '」');
    let pj = null;
    try { pj = checkProject_(r.type, r.project, null); } catch (e) { errs.push(e.message); }
    if (errs.length) { result.errors.push('第 ' + rowNo + ' 列：' + errs.join('、')); return; }
    valid.push({ r: r, pj: pj, content: content, assignee: assignee, due: due, status: st === '待確認' ? '進行中' : st });
  });
  if (!valid.length) { result.data = bootstrap_(actor); return result; }

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  const created = [];
  try {
    ensureTaskCols_();
    const sh = sheet_(SHEET.TASKS);
    const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
    let next = parseInt(nextId_(readTasks_()).slice(1), 10);
    const now = new Date();
    const taskRows = [], logRows = [];
    valid.forEach(v => {
      const id = 'T' + ('000' + next++).slice(-4);
      const prog = isNum_(v.r.progress) ? Math.max(0, Math.min(100, Math.round(Number(v.r.progress)))) : '';
      const started = v.status !== '未開始';
      const t = {
        id: id, type: v.pj.type, source: '主管交辦',
        project: v.pj.project, content: v.content, owner: actor, assignee: v.assignee,
        due: parseDate_(v.due), assignedAt: now, startedAt: started ? now : '',
        submittedAt: v.status === '完成' ? now : '', doneAt: v.status === '完成' ? now : '',
        status: v.status, progress: v.status === '完成' && prog !== '' ? 100 : prog,
        latest: String(v.r.latest || '').trim(), waitingFor: v.status === '等待外部' ? String(v.r.waitingFor || '').trim() : '',
        link: String(v.r.link || '').trim(), updatedAt: now,
        notifyDone: /^(是|要|y|yes|v|true|1|✓|✔)$/i.test(String(v.r.notifyDone || '').trim()) ? '是' : ''
      };
      taskRows.push(head.map(h => { const c = TASK_COLS.filter(c => c[1] === h)[0]; return c ? (t[c[0]] == null ? '' : t[c[0]]) : ''; }));
      logRows.push([now, id, actor, t.status, t.progress, 'Excel 匯入，指派給 ' + t.assignee, 'Excel', '']);
      created.push(t);
    });
    sh.getRange(sh.getLastRow() + 1, 1, taskRows.length, head.length).setValues(taskRows);
    const log = sheet_(SHEET.LOG);
    log.getRange(log.getLastRow() + 1, 1, logRows.length, logRows[0].length).setValues(logRows);
    result.added = created.length;
  } finally {
    lock.releaseLock();
  }
  if (notify) {
    const byPerson = {};
    created.filter(t => t.status !== '完成').forEach(t => { (byPerson[t.assignee] = byPerson[t.assignee] || []).push(t); });
    Object.keys(byPerson).forEach(n => { try { sendBatchAssignMail_(n, byPerson[n], people, actor); } catch (e) { result.errors.push('寄信給 ' + n + ' 失敗：' + e.message); } });
  }
  result.data = bootstrap_(actor);
  return result;
}

/* ───────────── 回報邏輯 ───────────── */

/** batch 有給時先不寫入試算表，由 flushBatch_ 一次寫完（多件更新時快很多） */
function applyReport_(t, actor, data, source, msgId, people, batch) {
  const now = new Date();
  const mgr = isManager_(people, actor);
  const prev = t.status;
  let status = normStatus_(data.status) || prev || '未開始';
  if (status === '完成' && !mgr) status = '待確認';           // 員工按完成 → 送主管確認
  if (prev === '完成' && !mgr) throw new Error('此工作已由主管確認完成，如需修改請洽主管');
  if (status === '未開始' && (data.content || isNum_(data.progress))) status = '進行中';
  if (!t.startedAt && status !== '未開始') t.startedAt = now;
  if (isNum_(data.progress)) t.progress = Math.max(0, Math.min(100, Math.round(Number(data.progress))));

  if (status === '待確認') {
    if (prev !== '待確認') t.submittedAt = now;
    t.doneAt = '';
  } else if (status === '完成') {
    if (prev !== '完成') t.doneAt = now;
    if (!t.submittedAt) t.submittedAt = now;
    if (isNum_(t.progress)) t.progress = 100;
  } else {
    t.submittedAt = '';
    t.doneAt = '';
  }
  if (data.content) t.latest = String(data.content).trim();
  t.waitingFor = status === '等待外部' ? String(data.waitingFor || t.waitingFor || '').trim() : '';
  t.status = status;
  t.updatedAt = now;
  if (batch) {
    batch.tasks.push(t);
    batch.logs.push([now, t.id, actor, status, t.progress === '' ? '' : t.progress, data.content || '', source, msgId || '']);
  } else {
    writeTask_(t);
    log_(t.id, actor, status, t.progress, data.content || '', source, msgId);
  }

  if (status === '待確認' && prev !== '待確認' && t.notifyDone === '是') sendSubmitMail_(t, people);   // 只有主管指定「完成時通知」的工作才寄信
  if (status === '完成' && prev !== '完成' && actor !== t.assignee) sendResultMail_(t, people, true, data.content);
  if (prev === '待確認' && status !== '待確認' && status !== '完成' && mgr) sendResultMail_(t, people, false, data.content);
}

function newBatch_() { return { tasks: [], logs: [] }; }
function flushBatch_(b) {
  if (b.tasks.length) {
    ensureTaskCols_();
    const sh = sheet_(SHEET.TASKS);
    const all = sh.getDataRange().getValues(), head = all[0];
    const key = {}; TASK_COLS.forEach(x => { key[x[1]] = x[0]; });
    b.tasks.forEach(t => {
      const old = all[t._row - 1] || [];
      sh.getRange(t._row, 1, 1, head.length).setValues([head.map((h, i) => key[h] ? (t[key[h]] == null ? '' : t[key[h]]) : old[i])]);
    });
  }
  if (b.logs.length) {
    const sh = sheet_(SHEET.LOG);
    sh.getRange(sh.getLastRow() + 1, 1, b.logs.length, b.logs[0].length).setValues(b.logs);
  }
}

function checkCanReport_(t, actor, people) {
  if (t.assignee !== actor && !isManager_(people, actor)) throw new Error('這件工作的承辦人是 ' + t.assignee);
}

function normStatus_(v) {
  const s = String(v || '').trim();
  if (!s) return '';
  if (STATUSES.indexOf(s) >= 0) return s;
  if (STATUS_ALIAS[s]) return STATUS_ALIAS[s];
  for (let i = 0; i < STATUSES.length; i++) if (s.indexOf(STATUSES[i]) >= 0) return STATUSES[i];
  return '';
}

/* ───────────── Email ───────────── */

function subjectFor_(t) {
  const title = (t.project ? t.project + '｜' : '') + t.content;
  return '【代辦 #' + t.id + '】' + (title.length > 40 ? title.slice(0, 40) + '…' : title);
}

/** 通知對象：承辦人的直屬主管 → 工作負責主管 → 所有主管 */
function managersFor_(t, people) {
  const sups = supPeople_(people, findPerson_(people, t.assignee)).filter(p => p.email);
  if (sups.length) return sups;
  const owner = findPerson_(people, t.owner);
  if (owner && owner.role === '主管' && owner.email) return [owner];
  return people.filter(p => p.role === '主管' && p.email);
}

/** 信件裡的系統連結：系統設定有填就用填的，沒填就用 GitHub 網址（手機 Chrome 也能開） */
const DEFAULT_APP_URL = 'https://n821129x-cmd.github.io/Project/';
function appUrl_(cfg) { return String((cfg && cfg['系統網址']) || '').trim() || DEFAULT_APP_URL; }

const SYSTEM_HINT = '建議到系統上回報，進度、時間與歷程會記錄得最完整正確；不方便開系統時，也可以直接回覆這封信。';

function hintHtml_(cfg) {
  const url = appUrl_(cfg);
  return '<div style="background:#ECF1FE;border-left:4px solid #2D5BE3;border-radius:4px;padding:10px 14px;margin:0 0 16px;font-size:14px;color:#1C1B2E">' +
    '📌 <b>建議到系統上回報</b>：進度、時間與歷程會記錄得最完整正確' +
    (url ? '　<a href="' + esc_(url) + '" style="color:#2D5BE3;font-weight:600">開啟系統 →</a>' : '') +
    '<br><span style="color:#6C6B80;font-size:13px">不方便開系統時，也可以直接回覆這封信（格式見下方）。</span></div>';
}

/** 多件工作的回信格式說明（每日作業、匯入通知、提醒信共用） */
function multiGuideHtml_(tasks) {
  const ex = tasks.slice(0, 2).map((t, i) => '#' + t.id + (i === 0 ? ' 狀態：完成 內容：已寄出並通知對方' : ' 進度：60 內容：說明目前做了什麼'));
  return '<div style="margin-top:18px;background:#F6EFFD;border:1px solid #E6D2F8;border-radius:6px;padding:14px 16px">' +
    '<div style="font-weight:700;color:#3B1E63;margin-bottom:6px">也可以直接回覆這封信</div>' +
    '<div style="font-size:13.5px;color:#6C6B80;margin-bottom:8px">在回信最上面，一件工作寫一行，開頭是工作編號，只寫有變動的工作：</div>' +
    '<pre style="margin:0;font-family:inherit;background:#fff;border-radius:4px;padding:10px 12px;font-size:15px;white-space:pre-wrap;word-break:break-word">' + ex.map(esc_).join('\n') + '</pre>' +
    '<div style="font-size:13px;color:#6C6B80;margin-top:8px">狀態可填：進行中、等待外部、暫停、完成（完成會送主管確認）；可加「等待：對象」</div></div>';
}
function multiGuidePlain_(tasks) {
  return '──── 回信格式 ────\n在回信最上面，一件工作寫一行（只寫有變動的）：\n' +
    tasks.slice(0, 2).map((t, i) => '#' + t.id + (i === 0 ? ' 狀態：完成 內容：已寄出並通知對方' : ' 進度：60 內容：說明目前做了什麼')).join('\n') +
    '\n狀態可填：進行中、等待外部、暫停、完成';
}

/** Excel 匯入：每位員工只寄一封彙整通知 */
function sendBatchAssignMail_(name, tasks, people, actor) {
  const p = findPerson_(people, name);
  if (!p || !p.email || !tasks.length) return;
  const cfg = getConfig_();
  const today = fmt_(new Date(), 'yyyy-MM-dd');
  const list = orderTasks_(tasks);
  const html = mailShell_(cfg, '新的工作通知（共 ' + list.length + ' 件）',
    '<p style="margin:0 0 14px">' + esc_(name) + ' 您好，' + esc_(actor) + ' 指派了 ' + list.length + ' 件工作給您：</p>' +
    hintHtml_(cfg) + taskTableHtml_(list, today) + multiGuideHtml_(list));
  const plain = name + ' 您好，' + actor + ' 指派了 ' + list.length + ' 件工作給您：\n\n' +
    list.map(t => '#' + t.id + ' ' + lineCore_(t) + '｜期限 ' + dateStr_(t.due)).join('\n') + '\n\n' + SYSTEM_HINT +
    '\n開啟系統：' + appUrl_(cfg) + '\n\n' + multiGuidePlain_(list);
  GmailApp.sendEmail(p.email, '【代辦通知】' + fmt_(new Date(), 'M/d') + ' 新指派 ' + list.length + ' 件工作', plain,
    { htmlBody: html, name: String(cfg['系統名稱'] || '每日工作追蹤') });
}

/** 晚上提醒：今天還沒寄日報的員工 */
function eveningReminderNow() { eveningReminder_(true); }
function eveningReminder() { eveningReminder_(false); }
function eveningReminder_(force) {
  const cfg = getConfig_();
  if (!force && !cfgOn_(cfg, '晚上提醒還沒回報的人', true)) return;
  const now = new Date();
  if (!force && Number(fmt_(now, 'u')) >= 6 && String(cfg['週末寄送摘要']) !== '是') return;
  const today = fmt_(now, 'yyyy-MM-dd');
  const tasks = readTasks_();
  const lv = leaveMap_(readLeaves_(), today);
  getPeople_().forEach(p => {
    if (p.role === '主管' || !p.email || reportedOn_(p.name, today) || lv[p.name] === '全天') return;
    const mine = orderTasks_(tasks.filter(t => t.assignee === p.name && t.status !== '完成'));
    if (!mine.length) return;
    const url = appUrl_(cfg);
    const html = mailShell_(cfg, '提醒：今天還沒更新工作進度',
      '<p style="margin:0 0 14px">' + esc_(p.name) + ' 您好，系統沒有收到您今天（' + fmt_(now, 'M/d') + '）的進度更新。</p>' +
      '<div style="background:#FFF5D6;border-left:4px solid #C98A00;border-radius:4px;padding:10px 14px;margin:0 0 16px;font-size:14px">' +
      '打開系統的「工作回報」，有變動的工作點一下，再按 <b>「送出」</b> 就完成了。' + (url ? '　<a href="' + esc_(url) + '" style="color:#2D5BE3;font-weight:600">開啟系統 →</a>' : '') +
      '<br><span style="color:#6C6B80;font-size:13px">在系統上回報，進度與時間會記錄得最完整正確；也可以直接回覆這封信更新進度。</span></div>' +
      '<div style="font-weight:700;margin:6px 0 8px">您目前的工作（' + mine.length + ' 件）</div>' + taskTableHtml_(mine, today) + multiGuideHtml_(mine));
    const plain = p.name + ' 您好，系統沒有收到您今天的進度更新。\n打開系統的「工作回報」，有變動的工作點一下，再按「送出」就完成了。' +
      (url ? '\n開啟系統：' + url : '') + '\n\n' + mine.map(t => '#' + t.id + ' ' + lineCore_(t) + '｜' + t.status).join('\n') + '\n\n' + multiGuidePlain_(mine);
    GmailApp.sendEmail(p.email, '【代辦提醒】' + fmt_(now, 'M/d') + ' 今天還沒更新工作進度', plain, { htmlBody: html, name: String(cfg['系統名稱'] || '每日工作追蹤') });
  });
}

function sendAssignMail_(t, people, note) {
  const p = findPerson_(people, t.assignee);
  if (!p || !p.email) return;
  const cfg = getConfig_();
  const rows = [['類型', t.type], ['專案', t.project || '—'], ['內容', t.content],
    ['需完成日期', fmt_(t.due, 'yyyy/MM/dd')], ['負責人', t.owner]];
  if (t.link) rows.push(['連結', t.link]);
  const guide = ['狀態：進行中', '進度：50', '內容：說明目前做了什麼'];
  const plain = [
    t.assignee + ' 您好，', '',
    note || (t.owner + ' 指派了一項工作給您：'), '',
    rows.map(r => r[0] + '：' + r[1]).join('\n'), '',
    SYSTEM_HINT,
    '開啟系統：' + appUrl_(cfg) + '\n',
    '──── 回報方式 ────',
    '直接回覆這封信，在最上面照以下格式填寫（進度可省略）：', '',
    guide.join('\n'), '',
    '狀態可填：進行中、等待外部、暫停、完成（完成會送主管確認）',
    '等待外部時可加一行「等待：叡揚」'
  ].join('\n');
  const html = mailShell_(cfg, '新的工作 #' + t.id,
    '<p style="margin:0 0 14px">' + esc_(t.assignee) + ' 您好，' + esc_(note || (t.owner + ' 指派了一項工作給您：')) + '</p>' +
    hintHtml_(cfg) + tableHtml_(rows) + guideHtml_(guide));
  GmailApp.sendEmail(p.email, subjectFor_(t), plain, { htmlBody: html, name: String(cfg['系統名稱'] || '每日工作追蹤') });
}

/** 員工提報完成 → 通知主管確認 */
function sendSubmitMail_(t, people) {
  const to = managersFor_(t, people);
  if (!to.length) return;
  const cfg = getConfig_();
  const rows = [['承辦人', t.assignee], ['來源', t.source || '主管交辦'], ['專案', t.project || '—'], ['內容', t.content],
    ['需完成日期', fmt_(t.due, 'yyyy/MM/dd')],
    ['反應時間', t.startedAt ? durText_(t.assignedAt, t.startedAt) + '（指派 → 開始）' : '—'],
    ['執行時間', t.startedAt ? durText_(t.startedAt, t.submittedAt) + '（開始 → 提報）' : '—']];
  if (t.latest) rows.push(['完成說明', t.latest]);
  const plain = rows.map(r => r[0] + '：' + r[1]).join('\n') + '\n\n請到系統按「確認完成」或「退回」。\n開啟系統：' + appUrl_(cfg);
  const html = mailShell_(cfg, '待確認完成 #' + t.id, tableHtml_(rows) +
    '<p style="margin:14px 0 0;color:#6C6B80">請到系統按「確認完成」或「退回」。</p>');
  to.forEach(m => GmailApp.sendEmail(m.email, '【待確認 #' + t.id + '】' + t.assignee + '｜' + (t.project ? t.project + '｜' : '') + t.content,
    plain, { htmlBody: html, name: String(cfg['系統名稱'] || '每日工作追蹤') }));
}

/** 主管確認完成／退回 → 通知承辦人 */
function sendResultMail_(t, people, ok, note) {
  const p = findPerson_(people, t.assignee);
  if (!p || !p.email) return;
  const cfg = getConfig_();
  const title = ok ? '工作已確認完成 #' + t.id : '工作退回 #' + t.id;
  const rows = [['專案', t.project || '—'], ['內容', t.content], ['結果', ok ? '已確認完成' : '退回，請繼續處理']];
  if (note) rows.push(['主管說明', note]);
  const plain = rows.map(r => r[0] + '：' + r[1]).join('\n') + '\n\n開啟系統：' + appUrl_(cfg);
  GmailApp.sendEmail(p.email, (ok ? '【已完成 #' : '【退回 #') + t.id + '】' + (t.project ? t.project + '｜' : '') + t.content,
    plain, { htmlBody: mailShell_(cfg, title, tableHtml_(rows)), name: String(cfg['系統名稱'] || '每日工作追蹤') });
}

/* ───────────── 每日摘要 ───────────── */

function dailyDigestNow() { dailyDigest_(true); }
function dailyDigest() { dailyDigest_(false); }

function dailyDigest_(force) {
  try { runRecurring_(fmt_(new Date(), 'yyyy-MM-dd')); } catch (e) { console.error('週期工作', e); }
  const cfg = getConfig_();
  const now = new Date();
  const dow = Number(fmt_(now, 'u'));
  if (!force && dow >= 6 && String(cfg['週末寄送摘要']) !== '是') return;
  const people = getPeople_();
  const tasks = readTasks_();
  const today = fmt_(now, 'yyyy-MM-dd');
  const sal = reportHeader_(cfg);
  const name = String(cfg['系統名稱'] || '每日工作追蹤');
  const md = fmt_(now, 'M/d');
  const recentDone = t => t.status === '完成' && t.doneAt instanceof Date && now - t.doneAt < 864e5;

  const leaves = readLeaves_();
  const lvToday = leaveMap_(leaves, today);
  // 同仁：自己的清單。預設關閉，由主管在「派發清單」寄（今天全天請假就不寄）
  if (force || cfgOn_(cfg, '早上寄工作清單給同仁', false)) {
    const ctx = dayMailCtx_(cfg, tasks, now), sentTo = [];
    people.forEach(p => { if (p.email && lvToday[p.name] !== '全天' && sendDayMail_(p, ctx, '', '')) sentTo.push(p.name); });
    markDayMail_(sentTo);
  }

  // 主管：全員清單＋提醒
  if (!force && !cfgOn_(cfg, '早上寄團隊摘要給主管', true)) return;
  const managers = people.filter(p => p.role === '主管' && p.email);
  if (!managers.length) return;
  const notStartedDays = Number(cfg['未開始提醒天數']) || 2;
  const waitDays = Number(cfg['等待外部提醒天數']) || 7;
  const alerts = [];
  tasks.forEach(t => {
    if (t.status === '完成') return;
    if (t.status === '待確認') alerts.push('✅ 待確認｜' + t.assignee + '｜' + lineCore_(t));
    if (isOverdue_(t, today)) alerts.push('⚠ 逾期｜' + t.assignee + '｜' + lineCore_(t) + '（期限 ' + dateStr_(t.due) + '）');
    if (t.status === '未開始' && t.assignedAt instanceof Date && (now - t.assignedAt) / 864e5 >= notStartedDays)
      alerts.push('⏳ 指派 ' + Math.floor((now - t.assignedAt) / 864e5) + ' 天未開始｜' + t.assignee + '｜' + lineCore_(t));
    if (t.status === '等待外部' && t.updatedAt instanceof Date && (now - t.updatedAt) / 864e5 >= waitDays)
      alerts.push('🕓 等待外部 ' + Math.floor((now - t.updatedAt) / 864e5) + ' 天未更新｜' + t.assignee + '｜' + lineCore_(t));
  });
  const lastDay = prevWorkday_(now);
  const lvLast = leaveMap_(leaves, lastDay);
  const missing = people.filter(p => p.role !== '主管' && lvLast[p.name] !== '全天' && tasks.some(t => t.assignee === p.name && t.status !== '完成') && !reportedOn_(p.name, lastDay));
  if (missing.length) alerts.unshift('📭 ' + lastDay.slice(5).replace('-', '/') + ' 未更新進度：' + missing.map(p => p.name).join('、'));
  const onLeave = Object.keys(lvToday);
  if (onLeave.length) alerts.unshift('🏖 今日請假：' + onLeave.map(n => lvToday[n] === '全天' ? n : n + '（' + lvToday[n] + '）').join('、'));
  const sections = [];
  people.forEach(p => {
    const list = tasks.filter(t => t.assignee === p.name && (t.status !== '完成' || recentDone(t)));
    if (list.length) sections.push({ name: p.name, text: buildReportText_(list, sal, today, false) });
  });
  // 每位主管只收到自己的直屬員工；管理者與「未設定直屬主管」的員工全部主管都會收到
  managers.forEach(m => {
    const mine = n => { const p = findPerson_(people, n); return m.super || !p || !p.supervisor || supList_(p.supervisor).indexOf(m.name) >= 0 || n === m.name; };
    const al = alerts.filter(a => { const mm = a.match(/｜([^｜]+)｜/); return !mm || mine(mm[1]); })
      .map(a => /未更新進度|今日請假/.test(a) ? a.replace(/：(.*)$/, (x, list) => { const ns = list.split('、').filter(n => mine(n.replace(/（.*）$/, ''))); return ns.length ? '：' + ns.join('、') : ''; }) : a)
      .filter(a => !/(未更新進度|今日請假)：?$/.test(a));
    const sec = sections.filter(s => mine(s.name));
    if (!sec.length && !al.length) return;
    const plain = (al.length ? '【需要注意】\n' + al.join('\n') + '\n\n' : '') + sec.map(s => '■ ' + s.name + '\n' + s.text).join('\n\n') + '\n\n開啟系統：' + appUrl_(cfg);
    const html = mailShell_(cfg, md + ' 團隊作業摘要',
      (al.length ? '<div style="background:#FDEDF4;border-radius:4px;padding:10px 14px;margin-bottom:16px;color:#A2275C"><b>需要注意</b><br>' +
        al.map(esc_).join('<br>') + '</div>' : '') +
      sec.map(s => '<div style="font-weight:700;color:#2D5BE3;margin:18px 0 6px">■ ' + esc_(s.name) + '</div>' + preHtml_(s.text)).join(''));
    GmailApp.sendEmail(m.email, '【團隊摘要】' + md + ' 作業進度', plain, { htmlBody: html, name: name });
  });
}

/* ───────────── 派發清單：把今天的工作寄給同仁 ───────────── */

function dayMailCtx_(cfg, tasks, now) {
  const today = fmt_(now, 'yyyy-MM-dd');
  return {
    cfg: cfg, tasks: tasks, today: today, tomorrow: fmt_(new Date(now.getTime() + 864e5), 'yyyy-MM-dd'), md: fmt_(now, 'M/d'),
    sal: reportHeader_(cfg), name: String(cfg['系統名稱'] || '每日工作追蹤'),
    events: readEvents_().filter(e => e.from <= today && e.to >= today).sort((a, b) => (a.start || '99') < (b.start || '99') ? -1 : 1)
  };
}
/** 某個人今天的清單與提醒；沒有未完成的工作時回傳 null */
function dayListOf_(p, c) {
  const mine = orderTasks_(c.tasks.filter(t => t.assignee === p.name && t.status !== '完成'));
  if (!mine.length) return null;
  const alerts = [];
  const ev = c.events.filter(e => eventFor_(e, p.name));
  if (ev.length) alerts.push('📅 今日行程：' + ev.map(eventLine_).join('；'));
  mine.forEach(t => {
    const due = dateStr_(t.due);
    if (isOverdue_(t, c.today)) alerts.push('⚠ 逾期：' + lineCore_(t) + '（期限 ' + due + '）');
    else if (t.status !== '待確認' && (due === c.tomorrow || due === c.today)) alerts.push('⏰ ' + (due === c.today ? '今天' : '明天') + '到期：' + lineCore_(t));
  });
  return { tasks: mine, alerts: alerts };
}
function alertHtml_(alerts) {
  return alerts.length ? '<div style="background:#FDEDF4;border-radius:4px;padding:10px 14px;margin-bottom:14px;color:#A2275C">' + alerts.map(esc_).join('<br>') + '</div>' : '';
}
function noteHtml_(note) {
  return note ? '<div style="background:#FFF5D6;border-left:4px solid #C98A00;border-radius:4px;padding:10px 14px;margin:0 0 14px;font-size:16px;line-height:1.7">' + esc_(note).replace(/\n/g, '<br>') + '</div>' : '';
}
/** from：主管姓名（自動寄送時是空字串）；note：主管想說的話 */
function sendDayMail_(p, c, from, note) {
  const d = dayListOf_(p, c);
  if (!p.email || !d) return false;
  const text = buildReportText_(d.tasks, c.sal, c.today, true);
  const hi = from ? p.name + ' 您好，以下是您今天的工作（' + d.tasks.length + ' 件），麻煩協助辦理，謝謝。' : '';
  const html = mailShell_(c.cfg, c.md + ' 今日預計作業事項',
    (hi ? '<p style="margin:0 0 14px;font-size:16px;line-height:1.7">' + esc_(hi) + '<br>' + esc_(from) + '</p>' : '') + noteHtml_(note) +
    hintHtml_(c.cfg) + alertHtml_(d.alerts) + (from ? '' : preHtml_(text)) +
    '<div style="font-weight:700;margin:18px 0 8px">工作明細</div>' + taskTableHtml_(d.tasks, c.today) + multiGuideHtml_(d.tasks));
  const plain = (hi ? hi + '\n' + from + '\n\n' : '') + (note ? note + '\n\n' : '') + (d.alerts.length ? d.alerts.join('\n') + '\n\n' : '') + (from ? '' : text + '\n\n') +
    d.tasks.map(t => '#' + t.id + ' ' + lineCore_(t) + '｜期限 ' + dateStr_(t.due)).join('\n') + '\n\n' + SYSTEM_HINT + '\n開啟系統：' + appUrl_(c.cfg) + '\n\n' + multiGuidePlain_(d.tasks);
  GmailApp.sendEmail(p.email, '【代辦｜每日作業】' + c.md + ' ' + p.name + ' 今日預計作業事項', plain, { htmlBody: html, name: from ? from + '（' + c.name + '）' : c.name });
  return true;
}
/** 今天寄給誰、幾點寄的：{ 姓名: 'HH:mm' } */
function dayMailMap_() {
  let v = {};
  try { v = JSON.parse(PropertiesService.getScriptProperties().getProperty('DAY_MAIL') || '{}'); } catch (e) { v = {}; }
  return v.day === fmt_(new Date(), 'yyyy-MM-dd') ? v.m || {} : {};
}
function markDayMail_(names) {
  if (!names.length) return;
  const m = dayMailMap_(), at = fmt_(new Date(), 'HH:mm');
  names.forEach(n => { m[n] = at; });
  PropertiesService.getScriptProperties().setProperty('DAY_MAIL', JSON.stringify({ day: fmt_(new Date(), 'yyyy-MM-dd'), m: m }));
}
function pickPeople_(names) {
  const want = (Array.isArray(names) ? names : []).map(n => String(n).trim());
  const list = getPeople_().filter(p => want.indexOf(p.name) >= 0);
  if (!list.length) throw new Error('請選擇要寄給誰');
  return list;
}
/** 主管按「寄出」：每個人只收到自己的清單 */
function api_sendDayTasks(token, names, note) {
  const actor = mustManager_(token), list = pickPeople_(names), txt = String(note || '').trim().slice(0, 1000);
  const c = dayMailCtx_(getConfig_(), readTasks_(), new Date());
  const out = { sent: [], noMail: [], noTask: [], failed: [] };
  list.forEach(p => {
    if (!p.email) { out.noMail.push(p.name); return; }
    try { (sendDayMail_(p, c, actor, txt) ? out.sent : out.noTask).push(p.name); }
    catch (e) { console.error('派發清單', p.name, e); out.failed.push(p.name); }
  });
  markDayMail_(out.sent);
  out.data = bootstrap_(actor);
  return out;
}
/** 主管改用自己的 Gmail 寄：一封信，內容是選到的每個人 */
function api_prepareDayTasks(token, names, note) {
  const actor = mustManager_(token), list = pickPeople_(names), txt = String(note || '').trim().slice(0, 1000);
  const me = mustPerson_(getPeople_(), actor), c = dayMailCtx_(getConfig_(), readTasks_(), new Date());
  const secs = list.map(p => ({ p: p, d: dayListOf_(p, c) })).filter(x => x.d && x.p.email);
  if (!secs.length) throw new Error('選到的人都沒有 Email 或沒有未完成的工作');
  const hi = '各位好，以下是今天的工作，麻煩協助辦理，謝謝。';
  const html = mailShell_(c.cfg, c.md + ' 今日預計作業事項', '<p style="margin:0 0 14px;font-size:16px;line-height:1.7">' + hi + '</p>' + noteHtml_(txt) +
    secs.map(x => '<div style="font-weight:700;color:#2D5BE3;margin:20px 0 8px;font-size:17px">■ ' + esc_(x.p.name) + '（' + x.d.tasks.length + ' 件）</div>' + alertHtml_(x.d.alerts) + taskTableHtml_(x.d.tasks, c.today)).join(''));
  const plain = hi + '\n\n' + (txt ? txt + '\n\n' : '') + secs.map(x => '■ ' + x.p.name + '\n' + x.d.tasks.map((t, i) => (i + 1) + '.' + lineCore_(t) + '｜期限 ' + dateStr_(t.due)).join('\n')).join('\n\n') + '\n\n開啟系統：' + appUrl_(c.cfg);
  return { to: secs.map(x => x.p.email), noMail: [], subject: '【今日工作】' + c.md + ' 預計作業事項', html: html, plain: plain, myEmail: me.email };
}

/** 產生回報說明：第一句為「回報開頭」，下面逐項列出 */
function buildReportText_(tasks, salutation, today, withHeader) {
  const list = orderTasks_(tasks);
  const lines = withHeader ? [salutation, ''] : [];
  list.forEach((t, i) => {
    lines.push((i + 1) + '.' + reportLine_(t, today));
    if (t.link) lines.push(String(t.link));
  });
  return lines.join('\n');
}

function lineCore_(t) { return (t.project ? t.project + '，' : '') + t.content; }

function reportLine_(t, today) {
  let s = lineCore_(t);
  if (isNum_(t.progress)) s += '(' + t.progress + '%)';
  if (t.latest) s += '；' + String(t.latest).replace(/\s*\n+\s*/g, '，');
  s = s.replace(/[。．.]+$/, '');
  const tags = [];
  if (t.status === '完成') tags.push('已完成');
  else if (t.status === '待確認') tags.push('已完成，待主管確認');
  else if (t.status === '等待外部') tags.push('等待外部' + (t.waitingFor ? '：' + t.waitingFor : ''));
  else if (t.status === '暫停') tags.push('暫停');
  if (isOverdue_(t, today)) tags.push('逾期');
  if (tags.length) s += '（' + tags.join('，') + '）';
  return s + '。';
}

function orderTasks_(tasks) {
  const first = {};
  tasks.forEach(t => {
    const k = t.project ? t.project : '\uffff';
    const tm = toTime_(t.assignedAt);
    if (first[k] === undefined || tm < first[k]) first[k] = tm;
  });
  return tasks.slice().sort((a, b) => {
    const ka = a.project ? a.project : '\uffff', kb = b.project ? b.project : '\uffff';
    if (ka !== kb) {
      if (ka === '\uffff') return 1;
      if (kb === '\uffff') return -1;
      return first[ka] - first[kb] || (ka < kb ? -1 : 1);
    }
    return toTime_(a.assignedAt) - toTime_(b.assignedAt);
  });
}

function isOverdue_(t, today) {
  const d = dateStr_(t.due);
  return t.status !== '完成' && t.status !== '待確認' && !!d && d < today;
}

/* ───────────── 讀取回信 ───────────── */

function scanInbox() {
  const me = String(Session.getEffectiveUser().getEmail()).toLowerCase();
  const people = getPeople_();
  const processed = processedIds_();
  const okLabel = label_('代辦系統/已匯入');
  const failLabel = label_('代辦系統/需人工確認');
  const threads = GmailApp.search('subject:代辦 newer_than:7d', 0, 100);
  threads.forEach(th => {
    th.getMessages().forEach(msg => {
      const mid = msg.getId();
      if (processed[mid]) return;
      const subj = String(msg.getSubject());
      if (!/代辦/.test(subj)) return;
      const m = subj.match(/代辦\s*#\s*(T\d{3,})/i);
      const from = extractEmail_(msg.getFrom());
      if (from === me) return;
      let res;
      try {
        const body = msg.getPlainBody();
        const multi = /^\s*#?\s*T\d{3,}\b/im.test(stripQuoted_(body));
        res = (multi || !m) ? handleMultiReply_(from, body, people, mid) : handleReply_(m[1].toUpperCase(), from, body, people, mid);
      } catch (e) {
        res = { ok: false, error: e.message };
      }
      processed[mid] = true;
      if (res.ok) {
        th.addLabel(okLabel);
      } else {
        th.addLabel(failLabel);
        markFailed_(mid);
        msg.reply('這封回報沒有成功匯入系統：' + res.error + '\n\n' + SYSTEM_HINT + '\n\n' +
          '回信格式：在最上面一件工作寫一行，例如\n#T0012 狀態：完成 內容：已寄出\n#T0015 進度：60 內容：說明\n\n狀態可填：進行中、等待外部、暫停、完成');
      }
    });
  });
}

function handleReply_(id, from, body, people, mid) {
  const t = findTask_(id);
  if (!t) return { ok: false, error: '找不到工作 #' + id };
  const sender = people.filter(p => p.email && p.email === from)[0];
  if (!sender) return { ok: false, error: '您的 Email（' + from + '）不在人員名單中' };
  if (sender.name !== t.assignee && sender.role !== '主管') return { ok: false, error: '這件工作的承辦人是 ' + t.assignee };
  const data = parseReply_(stripQuoted_(body));
  if (!data) return { ok: false, error: '讀不到「狀態／進度／內容」任何一行' };
  if (data.statusRaw && !data.status) return { ok: false, error: '看不懂狀態「' + data.statusRaw + '」' };
  applyReport_(t, sender.name, data, 'Email', mid, people);
  return { ok: true };
}

/** 一封信回報多件：每段以 #T0012 開頭，可同一行或分行寫 狀態／進度／內容 */
function handleMultiReply_(from, body, people, mid) {
  const sender = people.filter(p => p.email && p.email === from)[0];
  if (!sender) return { ok: false, error: '您的 Email（' + from + '）不在人員名單中' };
  const text = stripQuoted_(body);
  const blocks = [];
  let cur = null;
  text.split('\n').forEach(raw => {
    const mm = raw.match(/^\s*#?\s*(T\d{3,})\b[\s:：,，、-]*(.*)$/i);
    if (mm) { cur = { id: mm[1].toUpperCase(), lines: [mm[2]] }; blocks.push(cur); return; }
    if (cur) cur.lines.push(raw);
  });
  if (!blocks.length) return { ok: false, error: '找不到工作編號（例如 #T0012）' };
  const errors = [];
  let done = 0;
  blocks.forEach(b => {
    const joined = b.lines.join('\n').replace(/[ \t　]*(狀態|進度|內容|等待對象|等待)\s*[:：]/g, '\n$1：');
    const data = parseReply_(joined);
    if (!data || (!data.status && data.progress === '' && !data.content && !data.waitingFor)) return;
    if (data.statusRaw && !data.status) { errors.push('#' + b.id + ' 看不懂狀態「' + data.statusRaw + '」'); return; }
    const t = findTask_(b.id);
    if (!t) { errors.push('#' + b.id + ' 找不到這件工作'); return; }
    if (sender.name !== t.assignee && sender.role !== '主管') { errors.push('#' + b.id + ' 的承辦人是 ' + t.assignee); return; }
    try { applyReport_(t, sender.name, data, 'Email', mid, people); done++; }
    catch (e) { errors.push('#' + b.id + ' ' + e.message); }
  });
  if (errors.length) return { ok: false, error: (done ? '已更新 ' + done + ' 件，但' : '') + errors.join('；') };
  if (!done) return { ok: false, error: '有寫工作編號，但沒有填狀態、進度或內容' };
  return { ok: true };
}

/** 只保留回覆內容，去掉引用的原信 */
function stripQuoted_(body) {
  const lines = String(body || '').replace(/\r/g, '').split('\n');
  const out = [];
  for (let i = 0; i < lines.length; i++) {
    const l = lines[i].trim();
    if (/^>/.test(l)) break;
    if (/wrote:\s*$/i.test(l) || /寫道[:：]?\s*$/.test(l)) {
      if (out.length && /^(On |在|於)/.test(out[out.length - 1].trim())) out.pop();
      break;
    }
    if (/^-{2,}\s*(Original Message|原始郵件)/i.test(l) || /^(From|寄件者)\s*[:：]/i.test(l) || /^─{4,}/.test(l)) break;
    out.push(lines[i]);
  }
  return out.join('\n');
}

function parseReply_(text) {
  const out = { status: '', statusRaw: '', progress: '', content: '', waitingFor: '' };
  let cur = null, found = false, ended = false;
  String(text).split('\n').forEach(raw => {
    if (ended) return;
    const line = raw.trim();
    if (line === '--' || line === '-- ') { ended = true; return; }
    const m = line.match(/^(狀態|進度|內容|等待對象|等待)\s*[:：]\s*(.*)$/);
    if (m) {
      found = true;
      const k = m[1], v = m[2].trim();
      if (k === '狀態') { out.statusRaw = v; out.status = normStatus_(v); cur = null; }
      else if (k === '進度') {
        const n = parseInt(v.replace(/[^\d]/g, ''), 10);
        out.progress = isNaN(n) ? '' : Math.max(0, Math.min(100, n));
        cur = null;
      }
      else if (k === '內容') { out.content = v; cur = '內容'; }
      else { out.waitingFor = v; cur = null; }
      return;
    }
    if (cur === '內容' && line) out.content += (out.content ? '\n' : '') + line;
  });
  return found ? out : null;
}

function processedIds_() {
  const map = {};
  const vals = sheet_(SHEET.LOG).getDataRange().getValues();
  const col = vals[0].indexOf('訊息ID');
  if (col >= 0) vals.slice(1).forEach(r => { if (r[col]) map[String(r[col])] = true; });
  failedIds_().forEach(id => { map[id] = true; });
  return map;
}
function failedIds_() {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('failedMsgIds') || '[]'); }
  catch (e) { return []; }
}
function markFailed_(id) {
  const a = failedIds_();
  a.push(id);
  PropertiesService.getScriptProperties().setProperty('failedMsgIds', JSON.stringify(a.slice(-200)));
}
function label_(name) { return GmailApp.getUserLabelByName(name) || GmailApp.createLabel(name); }
function extractEmail_(s) {
  const m = String(s).match(/<([^>]+)>/);
  return (m ? m[1] : String(s)).trim().toLowerCase();
}

/* ───────────── 試算表存取 ───────────── */

function sheet_(name) {
  let sh = ss_().getSheetByName(name);
  if (!sh) {                       // 第一次使用自動建立所有分頁
    setup();
    sh = ss_().getSheetByName(name);
  }
  if (!sh) throw new Error('找不到「' + name + '」分頁');
  return sh;
}

function getConfig_() {
  const sh = ss_().getSheetByName(SHEET.CONFIG);
  const out = {};
  if (!sh) return out;
  sh.getDataRange().getValues().slice(1).forEach(r => { if (r[0]) out[String(r[0]).trim()] = r[1]; });
  return out;
}

function getPeople_() {
  const vals = sheet_(SHEET.PEOPLE).getDataRange().getValues();
  const head = vals[0].map(h => String(h).trim());
  const col = n => head.indexOf(n);
  const get = (r, n) => col(n) >= 0 ? String(r[col(n)] == null ? '' : r[col(n)]).trim() : '';
  return vals.slice(1)
    .filter(r => get(r, '姓名'))
    .map(r => ({
      name: get(r, '姓名'),
      role: /^(主管|管理者)$/.test(get(r, '角色')) ? '主管' : '員工',
      roleRaw: get(r, '角色'),
      super: get(r, '角色') === '管理者' || get(r, '帳號').toLowerCase() === ADMIN_ROW[4],
      email: get(r, 'Email').toLowerCase(),
      line: get(r, 'LINE名稱'),
      account: get(r, '帳號'),
      password: get(r, '密碼'),
      supervisor: get(r, '直屬主管'),
      gender: get(r, '性別') === '女' ? '女' : (get(r, '性別') === '男' ? '男' : ''),
      avatar: parseInt(get(r, '造型'), 10) || 0
    }));
}
/** 直屬主管可填多位：「正翰、禎謙」 */
function supList_(v) { return String(v || '').split(/[、,，;；\/／\s]+/).map(x => x.trim()).filter((x, i, a) => x && a.indexOf(x) === i); }
function supPeople_(people, person) {
  return person ? supList_(person.supervisor).map(n => findPerson_(people, n)).filter(p => p && p.role === '主管') : [];
}
function findPerson_(people, name) { return people.filter(p => p.name === name)[0]; }
function mustPerson_(people, name) {
  const p = findPerson_(people, name);
  if (!p) throw new Error('人員表找不到：' + name + '，請重新選擇身分');
  return p;
}
function isManager_(people, name) { const p = findPerson_(people, name); return !!p && p.role === '主管'; }

function readTasks_() {
  const vals = sheet_(SHEET.TASKS).getDataRange().getValues();
  if (vals.length < 2) return [];
  const head = vals[0];
  const idx = TASK_COLS.map(c => head.indexOf(c[1]));
  return vals.slice(1).map((r, i) => {
    const t = { _row: i + 2 };
    TASK_COLS.forEach((c, k) => { t[c[0]] = idx[k] >= 0 ? r[idx[k]] : ''; });
    t.id = String(t.id).trim();
    ['type', 'source', 'project', 'content', 'owner', 'assignee', 'status', 'latest', 'waitingFor', 'link']
      .forEach(k => { t[k] = String(t[k] == null ? '' : t[k]).trim(); });
    t.status = normStatus_(t.status) || '未開始';
    t.source = t.source || '主管交辦';
    t.progress = isNum_(t.progress) ? Number(t.progress) : '';
    t.notifyDone = /^(是|true|TRUE)$/.test(String(t.notifyDone)) || t.notifyDone === true ? '是' : '';
    return t;
  }).filter(t => t.id);
}

function writeTask_(t) {
  ensureTaskCols_();
  const sh = sheet_(SHEET.TASKS);
  const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  const existing = t._row ? sh.getRange(t._row, 1, 1, head.length).getValues()[0] : head.map(() => '');
  const row = head.map((h, i) => {
    const c = TASK_COLS.filter(c => c[1] === h)[0];
    return c ? (t[c[0]] == null ? '' : t[c[0]]) : existing[i];
  });
  if (t._row) sh.getRange(t._row, 1, 1, row.length).setValues([row]);
  else { sh.appendRow(row); t._row = sh.getLastRow(); }
}

function findTask_(id) { return readTasks_().filter(t => t.id === String(id))[0]; }
function mustFindTask_(id) {
  const t = findTask_(id);
  if (!t) throw new Error('找不到工作 #' + id + '（可能已被刪除）');
  return t;
}

/** 編號也參考回報歷程，刪除後不會重複使用 */
function nextId_(tasks) {
  let max = 0;
  const bump = v => { const n = parseInt(String(v).replace(/\D/g, ''), 10); if (n > max) max = n; };
  tasks.forEach(t => bump(t.id));
  const log = sheet_(SHEET.LOG);
  if (log.getLastRow() > 1) log.getRange(2, 2, log.getLastRow() - 1, 1).getValues().forEach(r => bump(r[0]));
  return 'T' + ('000' + (max + 1)).slice(-4);
}

function log_(id, actor, status, progress, content, source, msgId) {
  sheet_(SHEET.LOG).appendRow([new Date(), id, actor, status, progress === '' ? '' : progress, content || '', source, msgId || '']);
}

function toClient_(t) {
  return {
    id: t.id, type: t.type || '專案執行', source: t.source || '主管交辦', project: t.project, content: t.content,
    owner: t.owner, assignee: t.assignee, due: dateStr_(t.due),
    assignedAt: fmt_(t.assignedAt, 'yyyy-MM-dd HH:mm'), startedAt: fmt_(t.startedAt, 'yyyy-MM-dd HH:mm'),
    submittedAt: fmt_(t.submittedAt, 'yyyy-MM-dd HH:mm'),
    doneAt: fmt_(t.doneAt, 'yyyy-MM-dd HH:mm'), updatedAt: fmt_(t.updatedAt, 'yyyy-MM-dd HH:mm'),
    status: t.status, progress: t.progress, latest: t.latest, waitingFor: t.waitingFor, link: t.link, notifyDone: t.notifyDone === '是'
  };
}

/* ───────────── 小工具 ───────────── */

function fmt_(v, pattern) {
  if (v instanceof Date && !isNaN(v)) return Utilities.formatDate(v, TZ, pattern);
  return v == null ? '' : String(v).replace(/\//g, '-');
}
function dateStr_(v) { return fmt_(v, 'yyyy-MM-dd').slice(0, 10); }
function parseDate_(s) { return new Date(String(s).slice(0, 10) + 'T00:00:00+08:00'); }
function toTime_(v) {
  if (v instanceof Date) return v.getTime();
  const n = Date.parse(String(v || '').replace(' ', 'T'));
  return isNaN(n) ? 0 : n;
}
function isNum_(v) { return v !== '' && v !== null && v !== undefined && !isNaN(Number(v)); }
function durText_(a, b) {
  const ms = Math.max(0, toTime_(b) - toTime_(a));
  const m = Math.floor(ms / 6e4);
  if (m < 60) return m + ' 分鐘';
  const h = Math.floor(m / 60);
  if (h < 24) return h + ' 小時';
  return Math.floor(h / 24) + ' 天 ' + (h % 24) + ' 小時';
}
function esc_(s) {
  return String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
}

function mailShell_(cfg, title, inner) {
  const url = appUrl_(cfg);
  const sys = String(cfg['系統名稱'] || '每日工作追蹤');
  return '<div style="font-family:\'Noto Sans TC\',\'PingFang TC\',\'Microsoft JhengHei\',Arial,sans-serif;background:#F1F1F3;padding:10px 4px;-webkit-text-size-adjust:100%">' +
    '<div style="max-width:680px;margin:0 auto;background:#fff;border:1px solid #E1E1E8;border-radius:12px;overflow:hidden">' +
    '<div style="height:5px;background:linear-gradient(90deg,#2D5BE3,#8A55D6,#E0508A,#E0791F)"></div>' +
    '<div style="background:#2D5BE3;color:#fff;padding:14px 16px">' +
      '<div style="font-size:12.5px;opacity:.85;margin-bottom:2px">' + esc_(sys) + '</div>' +
      '<div style="font-size:18px;font-weight:700;line-height:1.45">' + esc_(title) + '</div>' +
      '<a href="' + esc_(url) + '" style="display:inline-block;margin-top:10px;background:#fff;color:#2D5BE3;text-decoration:none;padding:7px 14px;border-radius:999px;font-size:14px;font-weight:700">開啟系統 →</a>' +
    '</div>' +
    '<div style="padding:16px 14px 6px;color:#1C1B2E;font-size:15.5px;line-height:1.75;word-break:break-word;overflow-wrap:anywhere">' + inner + '</div>' +
    '<div style="padding:10px 14px 18px">' +
      '<a href="' + esc_(url) + '" style="display:block;text-align:center;background:#2D5BE3;color:#fff;text-decoration:none;padding:13px 16px;border-radius:10px;font-size:16px;font-weight:700">開啟每日工作追蹤系統</a>' +
      '<div style="margin-top:8px;font-size:12.5px;color:#9A99AB;text-align:center;word-break:break-all">' + esc_(url) + '</div>' +
    '</div>' +
    '</div></div>';
}
/** 兩欄資料：手機也不會擠（標題在上、內容在下） */
function tableHtml_(rows) {
  return '<div style="border:1px solid #E6E9F4;border-radius:10px;overflow:hidden">' + rows.map((r, i) =>
    '<div style="padding:9px 12px;' + (i ? 'border-top:1px solid #EEF0F6;' : '') + '">' +
      '<div style="font-size:12.5px;color:#2D5BE3;font-weight:700;margin-bottom:1px">' + esc_(r[0]) + '</div>' +
      '<div style="font-size:15.5px;color:#1C1B2E;word-break:break-word;overflow-wrap:anywhere">' + linkify_(r[1]) + '</div>' +
    '</div>').join('') + '</div>';
}
function linkify_(s) {
  const t = String(s == null ? '' : s);
  return /^https?:\/\/\S+$/.test(t.trim()) ? '<a href="' + esc_(t.trim()) + '" style="color:#2D5BE3;word-break:break-all">' + esc_(t.trim()) + '</a>' : esc_(t);
}
function guideHtml_(lines) {
  return '<div style="margin-top:18px;background:#F6EFFD;border:1px solid #E6D2F8;border-radius:10px;padding:12px 14px">' +
    '<div style="font-weight:700;color:#3B1E63;margin-bottom:6px">也可以直接回覆這封信</div>' +
    '<div style="font-size:14px;color:#6C6B80;margin-bottom:8px">在回信最上面照以下格式填寫，進度可省略：</div>' +
    '<pre style="margin:0;font-family:inherit;background:#fff;border-radius:6px;padding:10px 12px;font-size:15px;white-space:pre-wrap;word-break:break-word">' + lines.map(esc_).join('\n') + '</pre>' +
    '<div style="font-size:13.5px;color:#6C6B80;margin-top:8px">狀態可填：進行中、等待外部、暫停、完成（完成會送主管確認）；等待外部時可加一行「等待：對象」</div></div>';
}
function preHtml_(text) {
  return '<pre style="white-space:pre-wrap;word-break:break-word;overflow-wrap:anywhere;margin:0;font-family:inherit;font-size:15px;line-height:1.8">' + esc_(text) + '</pre>';
}


/* ───────────── 週期工作（定期重複的作業） ───────────── */
/* 頻率：每天＝週一到週五；每週＝指定星期（可多選，1＝週一…7＝週日）；每月＝指定日期（大於當月天數就在月底）
   每次建立的工作，期限＝建立當天＋期限天數。由 recurringRun 每天早上建立，也會在任何人登入時補做當天的。 */
const RECUR_FREQ = { daily: '每天', weekly: '每週', monthly: '每月' };
function ensureRecurSheet_() {
  const ss = ss_();
  if (!ss.getSheetByName(SHEET.RECUR)) ensureSheet_(ss, SHEET.RECUR, RECUR_COLS).getRange('A:R').setNumberFormat('@');
  return ss.getSheetByName(SHEET.RECUR);
}
function readRecur_() {
  const sh = ss_().getSheetByName(SHEET.RECUR);
  if (!sh || sh.getLastRow() < 2) return [];
  const freqKey = v => { v = String(v); return Object.keys(RECUR_FREQ).filter(k => k === v || RECUR_FREQ[k] === v)[0] || 'weekly'; };
  return sh.getRange(2, 1, sh.getLastRow() - 1, RECUR_COLS.length).getValues().map((r, i) => ({
    row: i + 2, id: String(r[0]).trim(), freq: freqKey(r[1]),
    days: String(r[2]).split(/[^0-9]+/).map(Number).filter(n => n >= 1 && n <= 7),
    mday: Math.min(31, Math.max(1, parseInt(r[3], 10) || 1)), dueDays: Math.max(0, parseInt(r[4], 10) || 0),
    start: dateStr_(r[5]), end: dateStr_(r[6]), assignees: supList_(r[7]),
    type: String(r[8] || '專案執行'), project: String(r[9] || ''), content: String(r[10] || ''), link: String(r[11] || ''),
    notify: String(r[12]) !== '否', notifyDone: String(r[13]) === '是', by: String(r[14] || ''),
    active: String(r[15]) !== '暫停', last: dateStr_(r[16]), createdAt: fmt_(r[17], 'yyyy-MM-dd HH:mm')
  })).filter(x => x.id);
}
function recurClient_(r) {
  return { id: r.id, freq: r.freq, days: r.days, mday: r.mday, dueDays: r.dueDays, start: r.start, end: r.end, assignees: r.assignees,
    type: r.type, project: r.project, content: r.content, link: r.link, notify: r.notify, notifyDone: r.notifyDone, by: r.by, active: r.active, last: r.last };
}
function recurOccurs_(r, day) {
  const d = parseDate_(day), dow = Number(fmt_(d, 'u')), dom = Number(fmt_(d, 'd'));
  if (r.freq === 'daily') return dow <= 5;
  if (r.freq === 'weekly') return r.days.indexOf(dow) >= 0;
  const ym = fmt_(d, 'yyyy-MM'), last = new Date(Date.UTC(+ym.slice(0, 4), +ym.slice(5, 7), 0)).getUTCDate();
  return dom === r.mday || (r.mday > last && dom === last);
}
function addDaysStr_(day, n) { return fmt_(new Date(parseDate_(day).getTime() + n * 864e5 + 3600e3), 'yyyy-MM-dd'); }
/** 建立 day 當天該建立的週期工作；回傳 { 規則編號: 件數 } */
function runRecurring_(day, onlyId) {
  const rules = readRecur_().filter(r => r.active && (!onlyId || r.id === onlyId) && (!r.start || r.start <= day) && (!r.end || day <= r.end) && (!r.last || r.last < day) && recurOccurs_(r, day));
  const made = {};
  if (!rules.length) return made;
  const people = getPeople_();
  const mail = {};
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const fresh = readRecur_();
    const sh = ss_().getSheetByName(SHEET.RECUR);
    const tasks = readTasks_();
    rules.forEach(r0 => {
      const r = fresh.filter(x => x.id === r0.id)[0];
      if (!r || (r.last && r.last >= day)) return;
      const now = new Date();
      r.assignees.filter(n => findPerson_(people, n)).forEach(n => {
        const t = {
          id: nextId_(tasks), type: r.project ? '專案執行' : '臨時代辦', source: '主管交辦', project: r.project, content: r.content,
          owner: r.by, assignee: n, due: parseDate_(addDaysStr_(day, r.dueDays)),
          assignedAt: now, startedAt: '', submittedAt: '', doneAt: '', status: '未開始', progress: '', latest: '', waitingFor: '',
          link: r.link, updatedAt: now, notifyDone: r.notifyDone ? '是' : ''
        };
        writeTask_(t); tasks.push(t);
        log_(t.id, r.by || '系統', '未開始', '', '週期工作 ' + r.id + ' 自動建立，指派給 ' + n, '系統');
        made[r.id] = (made[r.id] || 0) + 1;
        if (r.notify) (mail[n] = mail[n] || { by: r.by, list: [] }).list.push(t);
      });
      sh.getRange(r.row, 17).setValue(day);
    });
  } finally { lock.releaseLock(); }
  Object.keys(mail).forEach(n => { try { sendBatchAssignMail_(n, mail[n].list, people, mail[n].by || '系統'); } catch (e) { console.error(e); } });
  return made;
}
function recurringRun() { runRecurring_(fmt_(new Date(), 'yyyy-MM-dd')); }
/** 排程沒跑到時，第一個登入的人會補建當天的週期工作 */
function recurCatchUp_() {
  try {
    const today = fmt_(new Date(), 'yyyy-MM-dd'), props = PropertiesService.getScriptProperties();
    if (props.getProperty('recur_day') === today) return;
    props.setProperty('recur_day', today);
    runRecurring_(today);
  } catch (e) { console.error('週期工作補建', e); }
}
function api_saveRecur(token, v) {
  const actor = mustManager_(token);
  const people = getPeople_();
  if (!v || !String(v.content || '').trim()) throw new Error('請填寫工作內容');
  const freq = RECUR_FREQ[v.freq] ? v.freq : '';
  if (!freq) throw new Error('請選擇重複方式');
  const days = (v.days || []).map(Number).filter(n => n >= 1 && n <= 7).sort();
  if (freq === 'weekly' && !days.length) throw new Error('每週重複請至少選一天');
  const assignees = (v.assignees || []).map(x => String(x).trim()).filter((x, i, a) => x && a.indexOf(x) === i);
  if (!assignees.length) throw new Error('請選擇承辦人');
  assignees.forEach(n => { if (!findPerson_(people, n)) throw new Error('人員表找不到承辦人：' + n); });
  const old = v.id ? readRecur_().filter(r => r.id === v.id)[0] : null;
  if (v.id && !old) throw new Error('找不到這個週期工作，可能已被刪除');
  const pj = checkProject_(v.type, v.project, old ? old.project : null);
  const today = fmt_(new Date(), 'yyyy-MM-dd');
  const start = v.start ? String(v.start).slice(0, 10) : today;
  const end = v.end ? String(v.end).slice(0, 10) : '';
  if (end && end < start) throw new Error('結束日期不能早於開始日期');
  const sh = ensureRecurSheet_();
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  let id;
  try {
    id = old ? old.id : 'R' + ('00' + (readRecur_().reduce((m, r) => Math.max(m, parseInt(r.id.replace(/\D/g, ''), 10) || 0), 0) + 1)).slice(-3);
    const row = [id, RECUR_FREQ[freq], days.join(','), String(Math.min(31, Math.max(1, parseInt(v.mday, 10) || 1))), String(Math.max(0, parseInt(v.dueDays, 10) || 0)),
      start, end, assignees.join('、'), pj.type, pj.project, String(v.content).trim(), String(v.link || '').trim(),
      v.notify === false ? '否' : '是', v.notifyDone ? '是' : '', old ? old.by : actor, old && !old.active ? '暫停' : '啟用',
      old ? old.last : '', old ? old.createdAt : fmt_(new Date(), 'yyyy-MM-dd HH:mm')];
    if (old) sh.getRange(old.row, 1, 1, row.length).setValues([row]); else sh.appendRow(row);
  } finally { lock.releaseLock(); }
  const made = runRecurring_(today, id);
  const res = bootstrap_(actor);
  res.recurMade = made[id] || 0;
  return res;
}
function api_recurStatus(token, id, active) {
  const actor = mustManager_(token);
  const r = readRecur_().filter(x => x.id === id)[0];
  if (!r) throw new Error('找不到這個週期工作');
  ss_().getSheetByName(SHEET.RECUR).getRange(r.row, 16).setValue(active ? '啟用' : '暫停');
  let made = 0;
  if (active) made = runRecurring_(fmt_(new Date(), 'yyyy-MM-dd'), id)[id] || 0;
  const res = bootstrap_(actor); res.recurMade = made; return res;
}
function api_deleteRecur(token, id) {
  const actor = mustManager_(token);
  const r = readRecur_().filter(x => x.id === id)[0];
  if (!r) throw new Error('找不到這個週期工作');
  ss_().getSheetByName(SHEET.RECUR).deleteRow(r.row);
  return bootstrap_(actor);
}
