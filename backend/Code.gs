/**
 * 聖誕銷售 庫存後台（Google Apps Script）
 *
 * 貼到「2026聖誕庫存」試算表的 擴充功能 → Apps Script，部署成網頁應用程式。
 * 試算表要有兩個分頁：「庫存」「訂單明細」（用 2026聖誕庫存_上傳用.xlsx 上傳即可）。
 * 「庫存」分頁的「瑕疵」欄用選單「聖誕庫存 → 加入「瑕疵」欄」建立；沒有這欄時，瑕疵品暫記在「已售」。
 *
 * 所有會改庫存的動作都在同一把鎖裡做，多台手機同時送單也不會超賣。
 */

const SHEET_STOCK = '庫存';
const SHEET_ORDERS = '訂單明細';
const HOLD_MINUTES = 10;           // 按「結帳」後暫留庫存的時間
const PROP_HOLDS = 'holds';

/* ===== 入口 ===== */
function doGet(e) {
  const p = (e && e.parameter) || {};
  try {
    if (p.action === 'stock') return json_({ ok: true, stock: stockView_() });
    return json_({ ok: true, msg: '聖誕銷售庫存後台運作中' });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

function doPost(e) {
  let req;
  try { req = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: '格式錯誤' }); }
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(25000);
  } catch (err) {
    return json_({ ok: false, error: '後台忙碌，請再按一次' });
  }
  try {
    let res;
    switch (req.action) {
      case 'hold':    res = hold_(req); break;
      case 'release': res = release_(req); break;
      case 'commit':  res = commit_(req); break;
      case 'void':    res = void_(req); break;
      default:        res = { ok: false, error: '未知動作' };
    }
    SpreadsheetApp.flush();
    res.stock = stockView_();
    return json_(res);
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  } finally {
    lock.releaseLock();
  }
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/* ===== 庫存表 ===== */
// App 用的 key：「App編號|規格|尺寸」，例如 "13|黑|M"、"9||"
const appKey_ = (no, spec, size) => `${no}|${spec || ''}|${size || ''}`;

function readStock_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET_STOCK);
  if (!sh) throw new Error('找不到「庫存」分頁');
  const values = sh.getDataRange().getValues();
  const head = values[0].map(String);
  const col = name => {
    const i = head.indexOf(name);
    if (i < 0) throw new Error(`「庫存」分頁缺少欄位：${name}`);
    return i;
  };
  const C = { sku: col('產品編號'), name: col('產品名稱'), no: col('App編號'), spec: col('規格'),
              size: col('尺寸'), total: col('下貨'), sold: col('已售'), bad: head.indexOf('瑕疵') };
  const rows = [];
  for (let r = 1; r < values.length; r++) {
    const v = values[r];
    const sku = String(v[C.sku]).trim();
    const no = v[C.no];
    if (!sku || no === '' || isNaN(Number(no))) continue; // 合計、說明等列跳過
    rows.push({ r: r + 1, sku, name: v[C.name], key: appKey_(Number(no), String(v[C.spec]).trim(), String(v[C.size]).trim()),
                total: Number(v[C.total]) || 0, sold: Number(v[C.sold]) || 0,
                bad: C.bad >= 0 ? Number(v[C.bad]) || 0 : 0 });
  }
  return { sh, rows, values, soldCol: C.sold + 1, badCol: C.bad >= 0 ? C.bad + 1 : 0,
           byKey: Object.fromEntries(rows.map(x => [x.key, x])),
           bySku: Object.fromEntries(rows.map(x => [x.sku, x])) };
}

function writeCol_(st, col, field) {
  // 一次寫整欄（逐格寫太慢）；非商品列（合計等）保持原值
  const last = Math.max(...st.rows.map(x => x.r));
  const rng = st.sh.getRange(2, col, last - 1, 1);
  const vals = rng.getValues();
  st.rows.forEach(x => { vals[x.r - 2][0] = x[field]; });
  rng.setValues(vals);
}
// 「已售」和「瑕疵」一起寫回
function writeSold_(st) {
  writeCol_(st, st.soldCol, 'sold');
  if (st.badCol) writeCol_(st, st.badCol, 'bad');
}
// 訂單明細的這一列是瑕疵品嗎（單號「瑕-001」）
const isDefectNo_ = no => String(no).indexOf('瑕-') === 0;
// 瑕疵品記在「瑕疵」欄；試算表還沒有這欄就記在「已售」
const field_ = (st, defect) => defect && st.badCol ? 'bad' : 'sold';

/* ===== 暫留 ===== */
function loadHolds_() {
  const raw = PropertiesService.getScriptProperties().getProperty(PROP_HOLDS);
  const holds = raw ? JSON.parse(raw) : {};
  const now = Date.now();
  Object.keys(holds).forEach(id => { if (holds[id].exp < now) delete holds[id]; });
  return holds;
}
function saveHolds_(holds) {
  PropertiesService.getScriptProperties().setProperty(PROP_HOLDS, JSON.stringify(holds));
}
function heldQty_(holds, exceptId) {
  const q = {};
  Object.keys(holds).forEach(id => {
    if (id === exceptId) return;
    Object.entries(holds[id].items).forEach(([k, n]) => { q[k] = (q[k] || 0) + n; });
  });
  return q;
}

// 各規格「可賣」＝ 下貨 − 已售 − 瑕疵 − 別人暫留
const onHand_ = x => x.total - x.sold - x.bad;
function stockView_() {
  const st = readStock_();
  const held = heldQty_(loadHolds_());
  const out = {};
  st.rows.forEach(x => { out[x.key] = { avail: onHand_(x) - (held[x.key] || 0), held: held[x.key] || 0 }; });
  return out;
}

// items: [{k, q}] → 合併成 {k: q}
function sumItems_(items) {
  const m = {};
  (items || []).forEach(it => { if (it.q > 0) m[it.k] = (m[it.k] || 0) + Number(it.q); });
  return m;
}

function shortage_(st, holds, want, exceptId) {
  const held = heldQty_(holds, exceptId);
  const short = [];
  Object.entries(want).forEach(([k, q]) => {
    const x = st.byKey[k];
    const avail = x ? onHand_(x) - (held[k] || 0) : 0;
    if (q > avail) short.push({ k, want: q, avail: Math.max(0, avail), missing: !x });
  });
  return short;
}

function hold_(req) {
  const st = readStock_();
  const holds = loadHolds_();
  if (req.holdId) delete holds[req.holdId];         // 購物車變了，舊的暫留先放掉
  const want = sumItems_(req.items);
  const short = shortage_(st, holds, want, null);
  if (short.length) { saveHolds_(holds); return { ok: false, short }; }
  const id = Utilities.getUuid();
  const exp = Date.now() + HOLD_MINUTES * 60000;
  holds[id] = { exp, staff: req.staff || '', items: want };
  saveHolds_(holds);
  return { ok: true, holdId: id, exp };
}

function release_(req) {
  const holds = loadHolds_();
  if (req.holdId) delete holds[req.holdId];
  saveHolds_(holds);
  return { ok: true };
}

/* ===== 送單 ===== */
function commit_(req) {
  const o = req.order;
  if (!o || !o.lines || !o.lines.length) return { ok: false, error: '訂單是空的' };
  const osh = SpreadsheetApp.getActive().getSheetByName(SHEET_ORDERS);
  if (!osh) throw new Error('找不到「訂單明細」分頁');

  // 同一筆重送（網路逾時後重試）：直接回傳原本的單號，不重複扣庫存
  if (req.clientId) {
    const hit = osh.getRange('R:R').createTextFinder(req.clientId).matchEntireCell(true).findNext();
    if (hit) return { ok: true, no: osh.getRange(hit.getRow(), 1).getValue(), dup: true };
  }

  // 補登：沿用原單號。原單要存在而且還有效；記下原單第一列（應稅／免稅／總額記在那一列）
  let origRow = 0;
  if (o.add) {
    const from = String(o.from || '');
    if (!from) return { ok: false, error: '補登沒有原單號' };
    const last = osh.getLastRow();
    const vals = last > 1 ? osh.getRange(2, 1, last - 1, 16).getValues() : [];
    const i = vals.findIndex(v => String(v[0]) === from);
    if (i < 0) return { ok: false, error: `試算表找不到原單 ${from}` };
    if (!vals.some(v => String(v[0]) === from && v[15] === '有效')) return { ok: false, error: `原單 ${from} 已作廢，不能補登` };
    origRow = i + 2;
  }

  const st = readStock_();
  const holds = loadHolds_();
  // 各規格淨數量：一般售出是正數；退換貨時，客人退回的商品是負數（加回庫存）
  const net = {};
  o.lines.forEach(l => (l.items || []).forEach(it => {
    const q = Number(it.q) || 0;
    if (q) net[it.k] = (net[it.k] || 0) + q;
  }));
  const want = {};
  Object.entries(net).forEach(([k, q]) => { if (q > 0) want[k] = q; });
  const short = shortage_(st, holds, want, req.holdId);
  if (short.length && !req.force) return { ok: false, short };

  // 扣庫存（退回的加回去）；瑕疵品記在「瑕疵」欄
  const f = field_(st, o.defect);
  Object.entries(net).forEach(([k, q]) => { if (st.byKey[k]) st.byKey[k][f] += q; });
  writeSold_(st);
  if (req.holdId) { delete holds[req.holdId]; saveHolds_(holds); }

  // 單號：經手人字首-流水號（後台統一編，多台手機不會撞號）；瑕疵品另編「瑕-流水號」；補登沿用原單號
  let no;
  if (o.add) no = String(o.from);
  else {
    const props = PropertiesService.getScriptProperties();
    const ini = o.defect ? '瑕' : String(o.staff || '?').charAt(0).toUpperCase();
    const seq = Number(props.getProperty('seq_' + ini) || 0) + 1;
    props.setProperty('seq_' + ini, String(seq));
    no = `${ini}-${String(seq).padStart(3, '0')}`;
  }

  const notes = [];
  if (o.defect) notes.push('瑕疵品' + (o.note ? `：${String(o.note).replace(/[\r\n]+/g, ' ')}` : '（未填描述）')
    + (st.badCol ? '' : '（試算表沒有「瑕疵」欄，暫記在已售）'));
  if (o.ret) notes.push('退換貨' + (o.from ? `（原單 ${o.from}）` : ''));
  if (o.add) notes.push('補登');
  else if (o.lines.some(l => l.add)) notes.push('含補登'); // 原單還沒送出就補登，整筆一起送
  if (req.offline) notes.push('離線補送');
  const over = Object.keys(net).filter(k => net[k] < 0 && st.byKey[k] && st.byKey[k].sold < 0);
  if (over.length) notes.push('退回多於已售：' + over.map(k => st.byKey[k].sku).join('、'));
  if (short.length) notes.push('超賣：' + short.map(s => {
    const x = st.byKey[s.k];
    return `${x ? `${x.sku} ${x.name}` : `無此規格 ${s.k}`} 要${s.want}剩${s.avail}`;
  }).join('；'));
  const rows = o.lines.map((l, i) => [
    no, o.date, o.time, o.staff, l.no, l.name, l.spec, l.qty, l.price, l.subtotal, l.tax + '稅',
    (l.items || []).map(it => (st.byKey[it.k] || {}).sku || ('?' + it.k)).join('+'),
    // 補登的列不寫金額，改加到原單第一列，這樣每個單號只有一個總額
    i === 0 && !o.add ? o.taxed : '', i === 0 && !o.add ? o.free : '', i === 0 && !o.add ? o.total : '',
    '有效', i === 0 ? notes.join('；') : '', i === 0 ? (req.clientId || '') : ''
  ]);
  osh.getRange(osh.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
  if (origRow) {
    const sum = osh.getRange(origRow, 13, 1, 3), t = sum.getValues()[0];
    sum.setValues([[(Number(t[0]) || 0) + (Number(o.taxed) || 0), (Number(t[1]) || 0) + (Number(o.free) || 0),
      (Number(t[2]) || 0) + (Number(o.total) || 0)]]);
  }
  return { ok: true, no, warn: short };
}

/* ===== 作廢：庫存加回去，紀錄保留 ===== */
function void_(req) {
  const osh = SpreadsheetApp.getActive().getSheetByName(SHEET_ORDERS);
  const values = osh.getDataRange().getValues();
  const st = readStock_();
  let found = 0;
  for (let r = 1; r < values.length; r++) {
    const v = values[r];
    if (String(v[0]) !== String(req.no) || v[15] !== '有效') continue;
    const f = field_(st, isDefectNo_(v[0]));
    String(v[11]).split('+').forEach(sku => { const x = st.bySku[sku]; if (x) x[f] -= Number(v[7]) || 0; });
    osh.getRange(r + 1, 16).setValue('作廢');
    if (!found) osh.getRange(r + 1, 17).setValue([v[16], `作廢 by ${req.staff || ''}`].filter(String).join('；'));
    found++;
  }
  if (!found) return { ok: false, error: `找不到有效訂單 ${req.no}` };
  writeSold_(st);
  return { ok: true };
}

/* ===== 試算表選單：手動修正時使用 ===== */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('聖誕庫存')
    .addItem('依訂單明細重新計算「已售」「瑕疵」', 'recalcSold')
    .addItem('清除所有暫留', 'clearHolds')
    .addItem('加入「瑕疵」欄（只要做一次）', 'addDefectColumn')
    .addSeparator()
    .addItem('活動前重置（清除測試資料）', 'resetForEvent')
    .addToUi();
}

// 結果用右下角的提示框顯示（按 X 才會關）。不用 ui.alert：alert 會讓程式暫停等按鈕，
// Google 有時接不回來，就會跳「恢復執行指令碼時出現錯誤」，雖然事情其實已經做完了。
function notify_(msg) {
  SpreadsheetApp.getActive().toast(String(msg).replace(/\n+/g, ' '), '聖誕庫存', -1);
}

// 清掉所有訂單、已售和瑕疵歸零、清暫留、單號從 001 重新開始。下貨數量不動。
function resetForEvent() {
  const ui = SpreadsheetApp.getUi();
  const ans = ui.prompt('活動前重置',
    '會刪除「訂單明細」的所有訂單、把「已售」「瑕疵」歸零、清除暫留，單號從 001 重新開始。\n' +
    '「下貨」數量不會動。活動開始後請勿使用！\n\n確定要重置，請輸入「重置」兩個字：',
    ui.ButtonSet.OK_CANCEL);
  if (ans.getSelectedButton() !== ui.Button.OK || ans.getResponseText().trim() !== '重置') {
    notify_('已取消，沒有任何變更。');
    return;
  }
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) { notify_('後台正在處理別的動作（可能有手機在送單），請稍後再試。'); return; }
  let n = 0, step = '檢查試算表';
  try {
    // 先把要用到的東西都檢查過，有問題就在刪任何資料之前停下來
    const osh = SpreadsheetApp.getActive().getSheetByName(SHEET_ORDERS);
    if (!osh) throw new Error(`找不到「${SHEET_ORDERS}」分頁（分頁名稱是不是被改了？）`);
    const st = readStock_();   // 缺「庫存」分頁或欄位名稱被改，會在這裡說是哪一個
    if (!st.rows.length) throw new Error('「庫存」分頁讀不到任何商品列（「產品編號」「App編號」欄是不是被清空或改成文字了？）');

    step = '清除「訂單明細」';
    const last = osh.getLastRow();
    if (last > 1) {
      n = new Set(osh.getRange(2, 1, last - 1, 1).getValues().map(r => String(r[0])).filter(String)).size;
      osh.getRange(2, 1, last - 1, osh.getMaxColumns()).clearContent(); // 不用 deleteRows：凍結列以下不能全刪
    }
    step = '把「已售」「瑕疵」歸零';
    st.rows.forEach(x => { x.sold = 0; x.bad = 0; });
    writeSold_(st);
    step = '清除暫留和單號';
    const props = PropertiesService.getScriptProperties();
    Object.keys(props.getProperties()).forEach(k => {
      if (k === PROP_HOLDS || k.indexOf('seq_') === 0) props.deleteProperty(k);
    });
  } catch (err) {
    notify_(`重置失敗（卡在：${step}）\n\n原因：${err && err.message || err}` +
      (step === '檢查試算表' ? '\n\n還沒有刪除任何資料，修正後再按一次即可。' : '\n\n修正後再按一次重置即可，會從頭再做一遍。'));
    return;
  } finally { lock.releaseLock(); }
  notify_(`重置完成：刪除 ${n} 筆訂單，已售和瑕疵歸零，單號從 001 開始。\n\n記得每台手機也要進「紀錄 → 清除全部」。`);
}

function recalcSold() {
  const lock = LockService.getScriptLock(); lock.waitLock(25000);
  let st;
  try {
    st = readStock_();
    st.rows.forEach(x => { x.sold = 0; x.bad = 0; });
    const values = SpreadsheetApp.getActive().getSheetByName(SHEET_ORDERS).getDataRange().getValues();
    for (let r = 1; r < values.length; r++) {
      if (values[r][15] !== '有效') continue;
      const f = field_(st, isDefectNo_(values[r][0]));
      String(values[r][11]).split('+').forEach(sku => { const x = st.bySku[sku]; if (x) x[f] += Number(values[r][7]) || 0; });
    }
    writeSold_(st);
  } finally { lock.releaseLock(); }
  notify_('已依訂單明細重新計算「已售」' + (st.badCol ? '和「瑕疵」。' : '。'));
}

// 在「已售」右邊插入「瑕疵」欄，剩餘改成 下貨 − 已售 − 瑕疵，合計列也加上加總。
// 已經記在「已售」的瑕疵單（單號 瑕-）會搬到「瑕疵」欄。
function addDefectColumn() {
  const lock = LockService.getScriptLock(); lock.waitLock(25000);
  let moved = 0;
  try {
    let st = readStock_();
    if (st.badCol) { notify_('「瑕疵」欄已經存在，不用再加。'); return; }
    const head = st.values[0].map(String);
    st.sh.insertColumnAfter(st.soldCol);
    const badCol = st.soldCol + 1;
    st.sh.getRange(1, badCol).setValue('瑕疵');
    // 插入後的欄號（在已售右邊的欄會被往右推一格）；找不到就是 0
    const newCol = name => { const i = head.indexOf(name); return i < 0 ? 0 : i + 1 + (i + 1 > st.soldCol ? 1 : 0); };
    const A1 = c => st.sh.getRange(1, c).getA1Notation().replace(/\d+/g, '');
    const cLeft = newCol('剩餘'), cBack = newCol('退貨'), cDiff = newCol('差異');
    const F = A1(newCol('下貨')), G = A1(st.soldCol), H = A1(badCol);
    const first = Math.min(...st.rows.map(x => x.r)), last = Math.max(...st.rows.map(x => x.r));
    st.rows.forEach(x => {
      const r = x.r;
      st.sh.getRange(r, badCol).setValue(0);
      // 剩餘＝還能賣的（扣掉瑕疵）
      if (cLeft) st.sh.getRange(r, cLeft).setFormula(`=${F}${r}-${G}${r}-${H}${r}`);
      // 差異：點貨時瑕疵品也一起算進「退貨」，所以要加回瑕疵
      if (cLeft && cBack && cDiff) {
        const I = A1(cLeft), J = A1(cBack);
        st.sh.getRange(r, cDiff).setFormula(`=IF(${J}${r}="","",${I}${r}+${H}${r}-${J}${r})`);
      }
    });
    const totalRow = st.values.findIndex(v => String(v[0]).trim() === '合計');
    if (totalRow > 0) st.sh.getRange(totalRow + 1, badCol).setFormula(`=SUM(${H}${first}:${H}${last})`);
    SpreadsheetApp.flush();

    // 之前記在「已售」的瑕疵品搬過來
    st = readStock_();
    const values = SpreadsheetApp.getActive().getSheetByName(SHEET_ORDERS).getDataRange().getValues();
    for (let r = 1; r < values.length; r++) {
      if (values[r][15] !== '有效' || !isDefectNo_(values[r][0])) continue;
      const q = Number(values[r][7]) || 0;
      String(values[r][11]).split('+').forEach(sku => { const x = st.bySku[sku]; if (x) { x.sold -= q; x.bad += q; moved += q; } });
    }
    if (moved) writeSold_(st);
  } finally { lock.releaseLock(); }
  notify_('已加入「瑕疵」欄。\n「剩餘」改成 下貨 − 已售 − 瑕疵（還能賣的件數）。\n「差異」改成 剩餘 + 瑕疵 − 退貨（點貨時瑕疵品一起算進退貨）。' +(moved ? `\n之前登記的 ${moved} 件瑕疵品已從「已售」搬到「瑕疵」。` : ''));
}

function clearHolds() {
  PropertiesService.getScriptProperties().deleteProperty(PROP_HOLDS);
  notify_('已清除所有暫留。');
}
