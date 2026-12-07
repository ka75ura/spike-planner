/**
 * SPIKE 任務規劃台：Google Apps Script 後端
 * 資料存在綁定的 Google 試算表，分頁：Classes（班級設定）、Plans（每次送出的規劃與審核）、Joins（加入紀錄）
 * 第一次使用：在編輯器選 setup 執行一次，再「部署 → 新增部署 → 網頁應用程式」。
 */

const DEFAULT_PIN = '1234';           // 部署前請改成自己的教師密碼（或之後在「專案設定 → 指令碼屬性」修改 TEACHER_PIN）

/* ---------- 給 GitHub Pages 上的網頁呼叫的入口：只開放下面列出的功能 ---------- */
const API = ['listClasses', 'join', 'studentState', 'submitPlan', 'teacherLogin', 'teacherState', 'setUnit', 'setCondition', 'review', 'setResult', 'buildAnalysis', 'clearDemo'];
function doPost(e) {
  let out;
  try {
    const req = JSON.parse(e.postData.contents);
    if (API.indexOf(req.fn) < 0) throw new Error('不支援的功能');
    out = { ok: true, data: globalThis[req.fn](req.args || {}) };
  } catch (err) {
    out = { ok: false, error: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('SPIKE 任務規劃台')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* ---------- 初始化 ---------- */
function setup() {
  const props = PropertiesService.getScriptProperties();
  let ss = SpreadsheetApp.getActive();
  if (!ss && props.getProperty('SHEET_ID')) ss = SpreadsheetApp.openById(props.getProperty('SHEET_ID'));
  if (!ss) {                                    // 獨立的 Apps Script 專案：自動建立一個資料試算表
    ss = SpreadsheetApp.create('SPIKE 任務規劃台資料');
    props.setProperty('SHEET_ID', ss.getId());
  }
  const make = (name, header) => {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    if (sh.getLastRow() === 0) { sh.appendRow(header); sh.setFrozenRows(1); }
    return sh;
  };
  const cls = make('Classes', ['classId', '班級名稱', 'condition(exp/ctrl)', '組數', '目前單元']);
  if (cls.getLastRow() === 1) {
    cls.appendRow(['c1', '六年甲班', 'exp', 8, '']);
    cls.appendRow(['c2', '六年乙班', 'ctrl', 8, '']);
  }
  make('Plans', ['planId', '送出時間', 'classId', '組別條件', '組別', '組員', '單元', '版本',
    '問題分解(工作)', '工作數', '馬達用途', '感測器(JSON)', '感測器摘要(埠:感測器/方向)', '其他解法', '選擇理由', '工作與零件配對＋連動計畫',
    '狀態', '教師回饋', '審核時間', '回饋耗時(秒)', 'data(JSON)']);
  make('Joins', ['時間', 'classId', '組別', '組員']);
  if (!props.getProperty('TEACHER_PIN')) props.setProperty('TEACHER_PIN', DEFAULT_PIN);
  const blank = ss.getSheetByName('工作表1') || ss.getSheetByName('Sheet1');
  if (blank && ss.getSheets().length > 1 && blank.getLastRow() === 0) ss.deleteSheet(blank);
  Logger.log('資料試算表：' + ss.getUrl());
}

/* ---------- 共用 ---------- */
const P = { id: 0, at: 1, cls: 2, cond: 3, grp: 4, mem: 5, unit: 6, ver: 7, status: 16, fb: 17, rat: 18, sec: 19, data: 20 };
function ss_() {
  const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  return id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActive();
}
const sheet_ = n => ss_().getSheetByName(n);
function auth_(pin) {
  if (String(pin) !== PropertiesService.getScriptProperties().getProperty('TEACHER_PIN')) throw new Error('教師密碼錯誤');
}
function readClasses_() {
  const v = sheet_('Classes').getDataRange().getValues().slice(1);
  return v.filter(r => r[0]).map((r, i) => ({ row: i + 2, id: String(r[0]), name: String(r[1]), condition: String(r[2]) === 'ctrl' ? 'ctrl' : 'exp', groups: Number(r[3]) || 8, unit: String(r[4] || '') }));
}
function findClass_(id) {
  const c = readClasses_().find(x => x.id === id);
  if (!c) throw new Error('找不到班級');
  return c;
}
function readPlans_() {
  const sh = sheet_('Plans');
  const v = sh.getDataRange().getValues().slice(1);
  return v.map((r, i) => ({
    row: i + 2, planId: String(r[P.id]), submittedAt: r[P.at] instanceof Date ? r[P.at].getTime() : Number(r[P.at]),
    classId: String(r[P.cls]), condition: String(r[P.cond]), group: Number(r[P.grp]), members: String(r[P.mem]).split('、').filter(String),
    unitId: String(r[P.unit]), version: Number(r[P.ver]), status: String(r[P.status]), feedback: String(r[P.fb] || ''),
    reviewedAt: r[P.rat] instanceof Date ? r[P.rat].getTime() : (r[P.rat] ? Number(r[P.rat]) : null),
    data: (() => { try { return JSON.parse(r[P.data]); } catch (e) { return {}; } })()
  }));
}
function latestFor_(plans, classId, group, unitId) {
  return plans.filter(p => p.classId === classId && p.group === Number(group) && p.unitId === unitId)
    .sort((a, b) => b.version - a.version);
}
function strip_(p) { if (!p) return null; const o = Object.assign({}, p); delete o.row; return o; }
function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try { return fn(); } finally { lock.releaseLock(); }
}

/* ---------- 學生 ---------- */
function listClasses() {
  return readClasses_().map(c => ({ id: c.id, name: c.name, groups: c.groups }));
}
function join(a) {
  sheet_('Joins').appendRow([new Date(), a.classId, a.group, (a.members || []).join('、')]);
  return { ok: true };
}
function studentState(a) {
  const c = findClass_(a.classId);
  const plan = c.unit ? latestFor_(readPlans_(), c.id, a.group, c.unit)[0] : null;
  return { condition: c.condition, unit: c.unit, plan: strip_(plan) };
}
function submitPlan(a) {
  return withLock_(() => {
    const c = findClass_(a.classId);
    if (a.unitId !== c.unit) throw new Error('老師已經換了任務，請重新整理');
    const prev = latestFor_(readPlans_(), c.id, a.group, a.unitId)[0];
    if (prev && prev.status === 'approved') throw new Error('這個單元已經通過了');
    const d = a.data || {};
    const ports = d.ports || {};
    const sensors = Object.keys(ports).filter(k => ports[k] && ports[k].sensor).map(k => Object.assign({ port: k }, ports[k]));
    const builtin = Object.keys(d.builtin || {}).filter(k => d.builtin[k]);
    const works = d.works || [];
    const useName = id => id === 'M' ? 'C+D馬達' : id === 'H' ? '主機' : id + '埠';
    const matchText = works.map((w, i) => (i + 1) + '. ' + w.text + ' ← ' + ((d.match || {})[w.id] || []).map(useName).join('、') + '\n   計畫：' + ((d.plans || {})[w.id] || '')).join('\n');
    const summary = sensors.map(s => `${s.port}:${s.sensor}/${s.dir}`).concat(builtin.map(b => 'hub:' + b)).join('; ');
    const id = 'p' + Date.now() + Math.floor(Math.random() * 1000);
    const now = new Date();
    sheet_('Plans').appendRow([id, now, c.id, c.condition, Number(a.group), (a.members || []).join('、'), a.unitId, prev ? prev.version + 1 : 1,
      works.map((w, i) => (i + 1) + '. ' + w.text).join('\n'), works.length, d.motorUse || '',
      JSON.stringify(sensors), summary, d.alternatives || '', d.reason || '', matchText,
      'pending', '', '', '', JSON.stringify(d)]);
    return { planId: id, submittedAt: now.getTime(), version: prev ? prev.version + 1 : 1, status: 'pending' };
  });
}

/* ---------- 教師 ---------- */
function teacherLogin(a) { auth_(a.pin); return { ok: true }; }
function teacherState(a) {
  auth_(a.pin);
  const classes = readClasses_();
  const c = classes.find(x => x.id === a.classId) || classes[0];
  const plans = readPlans_();
  const results = latestResults_();
  const groups = [];
  for (let g = 0; g <= c.groups; g++) {        // 0＝示範組
    const all = c.unit ? latestFor_(plans, c.id, g, c.unit) : [];
    groups.push({ group: g, plan: strip_(all[0] || null), history: all.slice(1).map(strip_), result: results[c.id + '|' + g + '|' + c.unit] || null });
  }
  return { classes: classes.map(x => ({ id: x.id, name: x.name, condition: x.condition, groups: x.groups, unit: x.unit })), cls: strip_(c), groups: groups };
}
function setUnit(a) {
  auth_(a.pin);
  return withLock_(() => { sheet_('Classes').getRange(findClass_(a.classId).row, 5).setValue(a.unitId || ''); return { ok: true }; });
}
function setCondition(a) {
  auth_(a.pin);
  return withLock_(() => { sheet_('Classes').getRange(findClass_(a.classId).row, 3).setValue(a.condition === 'ctrl' ? 'ctrl' : 'exp'); return { ok: true }; });
}
function review(a) {
  auth_(a.pin);
  return withLock_(() => {
    const p = readPlans_().find(x => x.planId === a.planId);
    if (!p) throw new Error('找不到這份規劃');
    const now = new Date();
    const sh = sheet_('Plans');
    sh.getRange(p.row, P.status + 1, 1, 4).setValues([[a.status === 'approved' ? 'approved' : 'revise', a.feedback || '', now, Math.round((now.getTime() - p.submittedAt) / 1000)]]);
    return { ok: true };
  });
}

/* ---------- 任務結果（老師在學生完成任務後登記） ---------- */
const LEVEL_NAMES = ['未完成', '基本', '進階', '挑戰'];
const UNIT_NAMES = { u0: '0 倒車雷達（測試）', u1: '1 隧道開燈', u2: '2 人數計算', u3: '3 掃地機器人', u4: '4 智慧送餐' };
function resultsSheet_() {
  const ss = ss_();
  let sh = ss.getSheetByName('Results');
  if (!sh) { sh = ss.insertSheet('Results'); sh.appendRow(['登記時間', 'classId', '組別', '單元', '達成等級(0-3)', '等級名稱']); sh.setFrozenRows(1); }
  return sh;
}
function latestResults_() {              // 每組每單元只取最後一次登記
  const out = {};
  resultsSheet_().getDataRange().getValues().slice(1).forEach(r => {
    if (!r[1]) return;
    out[r[1] + '|' + Number(r[2]) + '|' + r[3]] = { level: Number(r[4]), at: r[0] instanceof Date ? r[0].getTime() : Number(r[0]) };
  });
  return out;
}
function setResult(a) {
  auth_(a.pin);
  return withLock_(() => {
    const lv = Math.max(0, Math.min(3, Number(a.level) || 0));
    resultsSheet_().appendRow([new Date(), a.classId, Number(a.group), a.unitId, lv, LEVEL_NAMES[lv]]);
    return { ok: true };
  });
}

/* ---------- 論文用分析表：按一次就重新整理三張表（不含學生姓名） ----------
   分析_摘要：每組每單元一列，給統計軟體用
   分析_編碼：每一版的每個工作一列，右邊四欄留給研究者編碼（重新產生時會保留已填的編碼）
   分析_歷程：每一版一列，依時間排列，方便閱讀與挑選個案 */
function buildAnalysis(a) {
  auth_(a.pin);
  return withLock_(() => {
    const classes = {}; readClasses_().forEach(c => classes[c.id] = c);
    const results = latestResults_();
    const plans = readPlans_().filter(p => p.group !== 0).sort((x, y) => x.submittedAt - y.submittedAt);   // 排除示範組
    const code = p => p.classId + '-G' + ('0' + p.group).slice(-2);
    const cond = p => p.condition === 'ctrl' ? '對照組' : '實驗組';
    const cname = p => (classes[p.classId] || {}).name || p.classId;
    const uname = p => UNIT_NAMES[p.unitId] || p.unitId;
    const portsOf = d => Object.keys(d.ports || {}).sort().filter(k => d.ports[k] && d.ports[k].sensor).map(k => Object.assign({ port: k }, d.ports[k]));
    const config = d => portsOf(d).map(s => s.port + ':' + s.sensor + '/' + s.dir).join('; ');
    const builtin = d => Object.keys(d.builtin || {}).filter(k => d.builtin[k]);
    const useName = id => id === 'M' ? 'C+D馬達' : id === 'H' ? '主機' : id + '埠';
    const works = d => (d.works || []);
    const matchCount = d => works(d).reduce((n, w) => n + ((d.match || {})[w.id] || []).length, 0);
    const wait = p => p.reviewedAt ? Math.round((p.reviewedAt - p.submittedAt) / 1000) : '';
    const SN = { color: '顏色感測器', distance: '距離感測器', force: '按壓感測器' }, DN = { down: '朝下', front: '朝前', back: '朝後', up: '朝上', side: '朝旁' };
    const BN = { button: '主機按鈕', gyro: '陀螺儀', matrix: '燈／喇叭' };
    const statusName = p => ({ approved: '通過', revise: '退回修改', pending: '待審核' })[p.status] || p.status;

    /* 摘要 */
    const groups = {}; const order = [];
    plans.forEach(p => { const k = p.classId + '|' + p.group + '|' + p.unitId; if (!groups[k]) { groups[k] = []; order.push(k); } groups[k].push(p); });
    const sumRows = order.sort().map(k => {
      const vs = groups[k].sort((x, y) => x.version - y.version), first = vs[0], last = vs[vs.length - 1];
      const ok = vs.find(v => v.status === 'approved');
      const waits = vs.map(wait).filter(x => x !== '');
      const res = results[k];
      return [cname(first), cond(first), code(first), uname(first), vs.length, ok ? '是' : '否', ok ? ok.version : '',
        new Date(first.submittedAt), ok && ok.reviewedAt ? new Date(ok.reviewedAt) : '',
        ok && ok.reviewedAt ? Math.round((ok.reviewedAt - first.submittedAt) / 6000) / 10 : '',
        waits.length ? Math.round(waits.reduce((x, y) => x + y, 0) / waits.length) : '',
        works(first.data).length, works(last.data).length, portsOf(last.data).length, config(last.data),
        builtin(last.data).join('、'), matchCount(last.data),
        config(first.data) === config(last.data) ? '否' : '是', config(first.data),
        (last.data.alternatives || '').trim() ? '有' : '無',
        res ? res.level : '', res ? LEVEL_NAMES[res.level] : ''];
    });
    writeSheet_('分析_摘要', ['班級', '組別條件', '組別代碼', '單元', '送出次數', '是否通過', '通過所需版本數', '首次送出時間', '通過時間',
      '規劃歷時(分)', '平均回饋等待(秒)', '初版工作數', '終版工作數', '終版感測器數', '終版感測器配置', '終版主機功能', '終版配對總數',
      '初版到終版是否更換感測器', '初版感測器配置', '是否寫出其他解法', '任務達成等級(0-3)', '任務達成等級名稱'], sumRows);

    /* 編碼：保留已填的編碼欄 */
    const CODE_HEAD = ['編碼_分解適切性', '編碼_配對正確性', '編碼_計畫含條件句', '編碼備註'];
    const kept = {};
    const oldSh = ss_().getSheetByName('分析_編碼');
    if (oldSh && oldSh.getLastRow() > 1) {
      const v = oldSh.getDataRange().getValues(), h = v[0], ci = h.indexOf(CODE_HEAD[0]);
      if (ci >= 0) v.slice(1).forEach(r => { kept[r[0] + '|' + r[7]] = r.slice(ci, ci + 4); });
    }
    const codeRows = [];
    plans.forEach(p => works(p.data).forEach((w, i) => {
      const d = p.data;
      codeRows.push([p.planId, cname(p), cond(p), code(p), uname(p), p.version, statusName(p), i + 1, w.text,
        ((d.match || {})[w.id] || []).map(useName).join('、'), (d.plans || {})[w.id] || '', p.feedback || '']
        .concat(kept[p.planId + '|' + (i + 1)] || ['', '', '', '']));
    }));
    writeSheet_('分析_編碼', ['planId', '班級', '組別條件', '組別代碼', '單元', '版本', '該版審核結果', '工作序號', '工作內容', '配對零件', '連動計畫', '該版教師回饋'].concat(CODE_HEAD), codeRows);

    /* 歷程 */
    const histRows = plans.slice().sort((x, y) => (code(x) + x.unitId).localeCompare(code(y) + y.unitId) || x.version - y.version).map(p => {
      const d = p.data;
      return [code(p), cname(p), cond(p), uname(p), p.version, new Date(p.submittedAt),
        works(d).map((w, i) => (i + 1) + '. ' + w.text).join('\n'),
        portsOf(d).map(s => s.port + '埠 ' + (SN[s.sensor] || s.sensor) + '（' + (DN[s.dir] || s.dir) + '）：' + (s.use || '')).join('\n'),
        d.motorUse || '', builtin(d).length ? builtin(d).map(b => BN[b] || b).join('、') + '：' + (d.builtinUse || '') : '',
        d.alternatives || '', d.reason || '',
        works(d).map((w, i) => (i + 1) + '. ' + w.text + ' ← ' + ((d.match || {})[w.id] || []).map(useName).join('、') + '｜' + ((d.plans || {})[w.id] || '')).join('\n'),
        statusName(p), p.feedback || '', p.reviewedAt ? new Date(p.reviewedAt) : '', wait(p)];
    });
    writeSheet_('分析_歷程', ['組別代碼', '班級', '組別條件', '單元', '版本', '送出時間', '問題分解', '感測器配置與用途', '馬達用途', '主機功能與用途',
      '其他解法', '選擇理由', '配對與連動計畫', '審核結果', '教師回饋', '審核時間', '回饋等待(秒)'], histRows);

    return { url: ss_().getUrl(), groups: sumRows.length, versions: plans.length };
  });
}
function writeSheet_(name, header, rows) {
  const ss = ss_();
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  sh.clearContents();
  sh.getRange(1, 1, 1, header.length).setValues([header]);
  if (rows.length) sh.getRange(2, 1, rows.length, header.length).setValues(rows);
  sh.setFrozenRows(1);
}

/* ---------- 示範組（組別 0）：清除某班某單元的示範紀錄，方便重新示範 ---------- */
function clearDemo(a) {
  auth_(a.pin);
  return withLock_(() => {
    const sh = sheet_('Plans'), v = sh.getDataRange().getValues();
    for (let i = v.length - 1; i >= 1; i--)
      if (String(v[i][P.cls]) === a.classId && Number(v[i][P.grp]) === 0 && String(v[i][P.unit]) === a.unitId) sh.deleteRow(i + 1);
    const rs = resultsSheet_(), w = rs.getDataRange().getValues();
    for (let i = w.length - 1; i >= 1; i--)
      if (String(w[i][1]) === a.classId && Number(w[i][2]) === 0 && String(w[i][3]) === a.unitId) rs.deleteRow(i + 1);
    return { ok: true };
  });
}
