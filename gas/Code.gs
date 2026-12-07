/**
 * 会計アプリ（プロボクサー青色申告・アルバイト2件・借金・家計簿）
 * データはすべてスプレッドシート「会計アプリ」に保存します。
 * レシート画像はスプレッドシートと同じフォルダの「会計アプリ_レシート」に保存します。
 */
const SS_ID = '10Ll2uot8Dtr3fX4XA6YUzLGYsSCfIWgkFgW318vQxcw';
const TZ = 'Asia/Tokyo';
const S = {
  dash: 'ダッシュボード', biz: '事業取引', pay: '給与', debt: '借金',
  repay: '返済履歴', home: '家計簿', rcpt: 'レシート', cfg: '設定',
  plan: '定期予定', plog: '予定の実行記録'
};
// 各シートの ID 列（1始まり）
const ID_COL = { biz: 12, pay: 11, debt: 11, repay: 7, home: 10, plan: 1 };
const PLAN_KIND = { home_out: '家計の支出', home_in: '家計の収入', biz_out: '事業の経費', biz_in: '事業の収入' };
const INBOX_NAME = '受信箱（ここに入れた画像を自動で読み込み）';
const SAVED_NAME = '保存済み';
const PROPS = PropertiesService.getScriptProperties();

/* ===================== 画面 ===================== */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('会計アプリ')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1');
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('会計アプリ')
    .addItem('初期設定（最初に1回だけ）', 'setup')
    .addItem('受信箱のレシートを今すぐ読み込む', 'processInbox')
    .addItem('Gemini APIキーを設定（任意・読み取り精度UP）', 'setGeminiKey')
    .addToUi();
}

/* ===================== 初期設定 ===================== */
function setup() {
  const root = rootFolder_();
  const inbox = subFolder_('INBOX_ID', INBOX_NAME);
  subFolder_('SAVED_ID', SAVED_NAME);
  formatSheets_();
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'processInbox')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('processInbox').timeBased().everyHours(1).create();
  const msg = '初期設定が完了しました。\n\nレシート保存先:\n' + root.getUrl() +
    '\n\n受信箱（ここに画像を入れると1時間ごとに自動読み込み）:\n' + inbox.getUrl();
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) { Logger.log(msg); }
}

function setGeminiKey() {
  const ui = SpreadsheetApp.getUi();
  const r = ui.prompt('Gemini APIキー', 'Google AI Studio で発行したキーを貼り付けてください（空欄で削除）', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  const k = r.getResponseText().trim();
  if (k) PROPS.setProperty('GEMINI_API_KEY', k); else PROPS.deleteProperty('GEMINI_API_KEY');
  ui.alert(k ? '保存しました。次の読み取りから Gemini を使います。' : '削除しました。Google ドライブの文字認識を使います。');
}

function formatSheets_() {
  const YEN = '¥#,##0;-¥#,##0;"-"', D = 'yyyy/mm/dd', DT = 'yyyy/mm/dd hh:mm';
  const spec = {
    biz: [12, { A: D, D: YEN, H: '0%', I: YEN, K: DT }],
    pay: [11, { A: D, C: YEN, D: YEN, E: YEN, F: YEN, G: YEN, H: YEN, J: DT }],
    debt: [11, { B: D, C: YEN, D: '0.0%', E: '0"日"', F: YEN, G: YEN, H: YEN, I: '0%' }],
    repay: [7, { A: D, C: YEN, D: YEN, F: DT }],
    home: [10, { A: D, D: YEN, I: DT }],
    rcpt: [9, { A: DT, C: D, D: YEN }],
    cfg: [6, {}]
  };
  const head = r => r.setBackground('#21344f').setFontColor('#ffffff').setFontWeight('bold').setHorizontalAlignment('center');
  Object.keys(spec).forEach(k => {
    const sh = sh_(k), n = spec[k][0];
    head(sh.getRange(1, 1, 1, n));
    Object.entries(spec[k][1]).forEach(([c, p]) => sh.getRange(c + '2:' + c).setNumberFormat(p));
    sh.setFrozenRows(1);
    sh.autoResizeColumns(1, n);
  });
  const cfg = sh_('cfg');
  const list = v => SpreadsheetApp.newDataValidation().requireValueInList(v, true).build();
  const ref = r => SpreadsheetApp.newDataValidation().requireValueInRange(r, true).setAllowInvalid(true).build();
  sh_('biz').getRange('B2:B').setDataValidation(list(['収入', '経費']));
  sh_('biz').getRange('G2:G').setDataValidation(ref(cfg.getRange('F2:F30')));
  sh_('pay').getRange('B2:B').setDataValidation(ref(cfg.getRange('E2:E10')));
  sh_('repay').getRange('B2:B').setDataValidation(ref(sh_('debt').getRange('A2:A100')));
  sh_('home').getRange('B2:B').setDataValidation(list(['収入', '支出']));
  sh_('home').getRange('G2:G').setDataValidation(ref(cfg.getRange('F2:F30')));

  const j = ss_().getSheetByName('仕訳帳');
  if (j) { head(j.getRange('A1:F1')); j.getRange('A2:A').setNumberFormat(D); j.getRange('C2:C').setNumberFormat(YEN); j.getRange('E2:E').setNumberFormat(YEN); j.autoResizeColumns(1, 6); }

  const y = ss_().getSheetByName('年間集計');
  if (y) {
    head(y.getRange('A3:N3'));
    y.getRange('B1').setNumberFormat('0');
    y.getRange('B3:M3').setNumberFormat('0"月"');
    y.getRange('B5:N33').setNumberFormat(YEN);
    ['A4:N4', 'A8:N8', 'A9:N9', 'A32:N32', 'A33:N33'].forEach(a => y.getRange(a).setBackground('#dde8f7').setFontWeight('bold'));
    y.setColumnWidth(1, 200); y.setColumnWidths(2, 13, 90);
  }

  const d = sh_('dash');
  d.getRange('A1').setFontSize(16).setFontWeight('bold');
  d.getRange('B2').setNumberFormat('0').setBackground('#ffff99').setFontColor('#0000ff');
  d.getRange('B3').setNumberFormat('yyyy"年"m"月"');
  d.getRange('B6:B24').setNumberFormat(YEN);
  d.getRange('B26').setNumberFormat('0"枚"');
  [5, 10, 16, 21].forEach(r => head(d.getRange(r, 1, 1, 2)));
  d.setColumnWidth(1, 230); d.setColumnWidth(2, 140);
}

/* ===================== 共通 ===================== */
// 1回の実行の中では、スプレッドシートとシートを開き直さずに使い回す（速度対策）
let SS_CACHE = null;
const SH_CACHE = {};
function ss_() { return SS_CACHE || (SS_CACHE = SpreadsheetApp.openById(SS_ID)); }
function sh_(k) {
  if (SH_CACHE[k]) return SH_CACHE[k];
  const s = ss_().getSheetByName(S[k]);
  if (!s) throw new Error('シートが見つかりません: ' + S[k]);
  return (SH_CACHE[k] = s);
}
function newId_() { return Utilities.getUuid().slice(0, 8); }
function num_(x) {
  if (x === null || x === undefined || x === '') return 0;
  const n = Number(String(x).replace(/[,¥￥円\s]/g, ''));
  return isNaN(n) ? 0 : n;
}
function toDate_(s) {
  const m = String(s).match(/(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (!m) throw new Error('日付の形式が正しくありません: ' + s);
  return new Date(+m[1], +m[2] - 1, +m[3]);
}
function fmtDate_(d) { return d instanceof Date ? Utilities.formatDate(d, TZ, 'yyyy-MM-dd') : ''; }
function link_(url) { return url ? '=HYPERLINK("' + url + '","画像")' : ''; }
function safeText_(s) { s = String(s || ''); return /^[=+\-@]/.test(s) ? "'" + s : s; }

function lastRow_(sh) {
  const lr = sh.getLastRow();
  if (lr < 2) return 1;
  const v = sh.getRange(1, 1, lr, 1).getValues();
  for (let i = v.length - 1; i >= 0; i--) if (v[i][0] !== '') return i + 1;
  return 1;
}
/** undefined の列（自動計算の列）は書き込まずに飛ばす */
function writeRow_(sh, arr) {
  const r = lastRow_(sh) + 1;
  if (r > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 200);
  let start = null;
  for (let i = 0; i <= arr.length; i++) {
    if (i < arr.length && arr[i] !== undefined) { if (start === null) start = i; }
    else if (start !== null) { sh.getRange(r, start + 1, 1, i - start).setValues([arr.slice(start, i)]); start = null; }
  }
  return r;
}
function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}
function findRow_(sh, col, value) {
  const last = lastRow_(sh);
  if (last < 2) return 0;
  const hit = sh.getRange(2, col, last - 1, 1).createTextFinder(String(value)).matchEntireCell(true).findNext();
  return hit ? hit.getRow() : 0;
}

/* ===================== 画面用データ ===================== */
function readLists_() {
  const v = sh_('cfg').getRange('A2:F40').getValues();
  const col = i => v.map(r => String(r[i]).trim()).filter(Boolean);
  return { bizExp: col(0), bizInc: col(1), homeExp: col(2), homeInc: col(3), jobs: col(4), pay: col(5) };
}

function getInit() {
  return {
    lists: readLists_(),
    summary: getSummary(),
    debts: getDebts(),
    pending: getPendingReceipts(),
    recent: { biz: listRecent('biz'), pay: listRecent('pay'), repay: listRecent('repay'), home: listRecent('home') },
    homeMonth: homeMonth_(),
    plans: getPlans_(),
    today: Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'),
    ai: !!PROPS.getProperty('GEMINI_API_KEY'),
    sheetUrl: ss_().getUrl()
  };
}

function getSummary() {
  const v = sh_('dash').getRange('A1:B26').getValues();
  const n = r => Number(v[r - 1][1]) || 0;
  return {
    year: n(2), bizInc: n(6), bizExp: n(7), bizProfit: n(8),
    job1: { name: String(v[10][0]), amt: n(11) }, job2: { name: String(v[11][0]), amt: n(12) },
    payTotal: n(13), withheld: n(14),
    debtBal: n(17), debtMonthly: n(18), repaidYear: n(19),
    homeInc: n(22), homeExp: n(23), homeDiff: n(24), pending: n(26)
  };
}

function listRecent(kind, n) {
  n = n || 15;
  const sh = sh_(kind), last = lastRow_(sh);
  if (last < 2) return [];
  const start = Math.max(2, last - n + 1);
  const vals = sh.getRange(start, 1, last - start + 1, ID_COL[kind]).getDisplayValues();
  return vals.reverse().map(r => ({ c: r, id: r[ID_COL[kind] - 1] }));
}

function getDebts() {
  const sh = sh_('debt'), last = lastRow_(sh);
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, 11).getValues().filter(r => r[0] !== '').map(r => ({
    name: String(r[0]), date: fmtDate_(r[1]), amount: num_(r[2]), rate: num_(r[3]),
    day: r[4], monthly: num_(r[5]), paid: num_(r[6]), balance: num_(r[7]),
    progress: num_(r[8]), memo: String(r[9]), id: String(r[10])
  }));
}

function homeMonth_() {
  const sh = sh_('home'), last = lastRow_(sh);
  const ym = Utilities.formatDate(new Date(), TZ, 'yyyy-MM');
  const out = { ym: ym, cats: {} };
  if (last < 2) return out;
  sh.getRange(2, 1, last - 1, 4).getValues().forEach(r => {
    if (r[1] === '支出' && r[0] instanceof Date && Utilities.formatDate(r[0], TZ, 'yyyy-MM') === ym) {
      out.cats[r[2] || '未分類'] = (out.cats[r[2] || '未分類'] || 0) + num_(r[3]);
    }
  });
  return out;
}

/* ===================== 登録 ===================== */
function need_(o, keys) {
  keys.forEach(k => { if (o[k] === undefined || o[k] === null || o[k] === '') throw new Error('未入力の項目があります: ' + k); });
}

function saveBiz(o) {
  need_(o, ['date', 'kind', 'account', 'amount']);
  return withLock_(() => {
    const rate = o.kind === '経費' ? (o.rate === '' || o.rate == null ? 1 : num_(o.rate) / 100) : '';
    writeRow_(sh_('biz'), [toDate_(o.date), o.kind, o.account, num_(o.amount), safeText_(o.partner), safeText_(o.memo),
      o.method || '', rate, undefined, link_(o.receiptUrl), new Date(), newId_()]);
    if (o.receiptId) markReceipt_(o.receiptId, '事業', '登録済');
    return getInit();
  });
}

function savePay(o) {
  need_(o, ['date', 'job', 'gross']);
  return withLock_(() => {
    writeRow_(sh_('pay'), [toDate_(o.date), o.job, num_(o.gross), num_(o.commute), num_(o.tax), num_(o.social),
      num_(o.resident), undefined, safeText_(o.memo), new Date(), newId_()]);
    return getInit();
  });
}

function saveDebt(o) {
  need_(o, ['name', 'amount']);
  return withLock_(() => {
    if (getDebts().some(d => d.name === o.name)) throw new Error('同じ名前の借入先があります: ' + o.name);
    writeRow_(sh_('debt'), [safeText_(o.name), o.date ? toDate_(o.date) : '', num_(o.amount), num_(o.rate) / 100,
      o.day ? num_(o.day) : '', num_(o.monthly), undefined, undefined, undefined, safeText_(o.memo), newId_()]);
    return getInit();
  });
}

function saveRepay(o) {
  need_(o, ['date', 'name', 'amount']);
  return withLock_(() => {
    writeRow_(sh_('repay'), [toDate_(o.date), o.name, num_(o.amount), num_(o.interest), safeText_(o.memo), new Date(), newId_()]);
    return getInit();
  });
}

function saveHome(o) {
  need_(o, ['date', 'kind', 'cat', 'amount']);
  return withLock_(() => {
    writeRow_(sh_('home'), [toDate_(o.date), o.kind, o.cat, num_(o.amount), safeText_(o.store), safeText_(o.memo),
      o.method || '', link_(o.receiptUrl), new Date(), newId_()]);
    if (o.receiptId) markReceipt_(o.receiptId, '家計簿', '登録済');
    return getInit();
  });
}

function deleteEntry(kind, id) {
  if (!ID_COL[kind]) throw new Error('不明な種類です');
  return withLock_(() => {
    const sh = sh_(kind), r = findRow_(sh, ID_COL[kind], id);
    if (!r) throw new Error('対象の行が見つかりません');
    sh.deleteRow(r);
    return getInit();
  });
}

/* ===================== レシート ===================== */
function uploadReceipt(dataUrl, name) {
  const m = String(dataUrl).match(/^data:(.+?);base64,(.*)$/);
  if (!m) throw new Error('画像データを読み込めませんでした');
  const blob = Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], name || 'receipt.jpg');
  return withLock_(() => storeAndRead_(blob, null));
}

function storeAndRead_(blob, existing) {
  const now = new Date();
  const folder = monthFolder_(now);
  const ext = (blob.getContentType() || '').indexOf('pdf') >= 0 ? '.pdf' : '.jpg';
  let file;
  if (existing) { existing.moveTo(folder); file = existing; }
  else { file = folder.createFile(blob); }
  file.setName('レシート_' + Utilities.formatDate(now, TZ, 'yyyyMMdd_HHmmss') + '_' + file.getId().slice(0, 4) +
    (existing ? (existing.getName().match(/\.[^.]+$/) || [''])[0] : ext));
  let r;
  try { r = analyze_(blob); } catch (e) { r = { date: '', total: '', store: '', text: '読み取りに失敗しました: ' + e.message }; }
  const url = 'https://drive.google.com/file/d/' + file.getId() + '/view';
  writeRow_(sh_('rcpt'), [now, link_(url), r.date ? toDate_(r.date) : '', r.total || '', safeText_(r.store), '', '未登録',
    safeText_(String(r.text || '').slice(0, 5000)), file.getId()]);
  return Object.assign({ fileId: file.getId(), url: url }, r);
}

function getPendingReceipts() {
  const sh = sh_('rcpt'), last = lastRow_(sh);
  if (last < 2) return [];
  if (sh.getRange(2, 7, last - 1, 1).getValues().every(r => r[0] !== '未登録')) return [];
  return sh.getRange(2, 1, last - 1, 9).getValues()
    .filter(r => r[6] === '未登録')
    .map(r => {
      const g = guess_(String(r[4]) + '\n' + String(r[7]));
      return {
        fileId: String(r[8]), url: 'https://drive.google.com/file/d/' + r[8] + '/view',
        taken: r[0] instanceof Date ? Utilities.formatDate(r[0], TZ, 'M/d HH:mm') : '',
        date: fmtDate_(r[2]), total: num_(r[3]) || '', store: String(r[4]),
        bizAccount: g.biz, homeCategory: g.home
      };
    }).reverse();
}

function markReceipt_(fileId, dest, status) {
  const sh = sh_('rcpt'), r = findRow_(sh, 9, fileId);
  if (r) sh.getRange(r, 6, 1, 2).setValues([[dest, status]]);
}

function discardReceipt(fileId) {
  return withLock_(() => { markReceipt_(fileId, '', '対象外'); return getInit(); });
}

/** 受信箱フォルダの画像をまとめて読み込む（1時間ごとに自動実行） */
function processInbox() {
  const inbox = subFolder_('INBOX_ID', INBOX_NAME);
  const it = inbox.getFiles(), t0 = Date.now();
  let n = 0;
  while (it.hasNext() && Date.now() - t0 < 4.5 * 60 * 1000) {
    const f = it.next();
    if (!/^image\/|\/pdf$/.test(f.getMimeType())) continue;
    withLock_(() => storeAndRead_(f.getBlob(), f));
    n++;
  }
  Logger.log(n + '枚読み込みました');
  return n;
}

/* ---------- 読み取り ---------- */
function analyze_(blob) {
  const key = PROPS.getProperty('GEMINI_API_KEY');
  if (key) {
    try { return geminiRead_(blob, key); } catch (e) { console.warn('Gemini 失敗、OCRに切替: ' + e.message); }
  }
  const text = ocr_(blob);
  const p = parseReceipt_(text), g = guess_(p.store + '\n' + text);
  return Object.assign(p, { text: text, bizAccount: g.biz, homeCategory: g.home, engine: 'Drive OCR' });
}

/** Google ドライブの文字認識（無料）。拡張サービス「Drive API」が必要 */
function ocr_(blob) {
  let id;
  try {
    id = Drive.Files.create({ name: 'ocr_tmp', mimeType: 'application/vnd.google-apps.document' }, blob, { ocrLanguage: 'ja' }).id;
  } catch (e) {
    if (typeof Drive.Files.insert !== 'function') throw e;
    id = Drive.Files.insert({ title: 'ocr_tmp', mimeType: 'application/vnd.google-apps.document' }, blob, { ocr: true, ocrLanguage: 'ja' }).id;
  }
  try { return DocumentApp.openById(id).getBody().getText(); }
  finally { DriveApp.getFileById(id).setTrashed(true); }
}

function geminiRead_(blob, key) {
  const L = readLists_();
  const model = PROPS.getProperty('GEMINI_MODEL') || 'gemini-2.5-flash';
  const prompt = [
    'この画像は日本のレシートまたは領収書です。次の形式のJSONだけを返してください。',
    '{"date":"YYYY-MM-DD","total":税込合計の数値,"store":"店名","items":"主な品目を30字以内","bizAccount":"","homeCategory":"","text":"レシートの文字をすべて"}',
    'bizAccount は事業経費として使う場合の科目を次から1つ: ' + L.bizExp.join('、'),
    'homeCategory は家計の支出カテゴリを次から1つ: ' + L.homeExp.join('、'),
    '読めない項目は空文字にしてください。'
  ].join('\n');
  const res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + model + ':generateContent', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { 'x-goog-api-key': key },
    payload: JSON.stringify({
      contents: [{ parts: [{ text: prompt }, { inline_data: { mime_type: blob.getContentType(), data: Utilities.base64Encode(blob.getBytes()) } }] }],
      generationConfig: { responseMimeType: 'application/json', temperature: 0 }
    })
  });
  if (res.getResponseCode() !== 200) throw new Error('Gemini ' + res.getResponseCode() + ': ' + res.getContentText().slice(0, 200));
  const j = JSON.parse(res.getContentText());
  const o = JSON.parse(j.candidates[0].content.parts[0].text);
  const d = String(o.date || '').match(/(\d{4})-(\d{1,2})-(\d{1,2})/);
  return {
    date: d ? d[0] : '', total: num_(o.total) || '', store: String(o.store || ''), items: String(o.items || ''),
    bizAccount: L.bizExp.indexOf(o.bizAccount) >= 0 ? o.bizAccount : '',
    homeCategory: L.homeExp.indexOf(o.homeCategory) >= 0 ? o.homeCategory : '',
    text: String(o.text || ''), engine: 'Gemini'
  };
}

function z2h_(s) {
  return String(s || '').replace(/[！-～]/g, c => String.fromCharCode(c.charCodeAt(0) - 0xFEE0)).replace(/　/g, ' ');
}

/** OCR の文字列から 日付・合計金額・店名 を推定 */
function parseReceipt_(raw) {
  const t = z2h_(raw);
  const lines = t.split(/\r?\n/).map(s => s.trim()).filter(Boolean);
  const pad = n => ('0' + n).slice(-2);
  const ok = (y, m, d) => m >= 1 && m <= 12 && d >= 1 && d <= 31 && y >= 2000 && y <= 2100;
  let date = '', m;
  if ((m = t.match(/(20\d{2})\s*[年\/.\-]\s*(\d{1,2})\s*[月\/.\-]\s*(\d{1,2})/)) && ok(+m[1], +m[2], +m[3])) date = m[1] + '-' + pad(m[2]) + '-' + pad(m[3]);
  else if ((m = t.match(/(?:令和|R)\s*(\d{1,2}|元)\s*[年\/.\-]\s*(\d{1,2})\s*[月\/.\-]\s*(\d{1,2})/))) {
    const y = 2018 + (m[1] === '元' ? 1 : +m[1]);
    if (ok(y, +m[2], +m[3])) date = y + '-' + pad(m[2]) + '-' + pad(m[3]);
  } else if ((m = t.match(/(?:^|[^\d])(\d{2})[\/.\-](\d{1,2})[\/.\-](\d{1,2})(?:[^\d]|$)/)) && ok(2000 + +m[1], +m[2], +m[3])) {
    date = (2000 + +m[1]) + '-' + pad(m[2]) + '-' + pad(m[3]);
  }

  const money = line => {
    const s = line.replace(/(\d)[,，.](?=\d{3}(?!\d))/g, '$1');
    const marked = [];
    let x; const re = /[¥￥\\]\s*(\d+)|(\d+)\s*円/g;
    while ((x = re.exec(s))) marked.push(+(x[1] || x[2]));
    if (marked.length) return marked;
    return (s.match(/\d+/g) || []).map(Number).filter(v => v > 0 && v < 10000000);
  };
  const KEY = /(合計|総額|お会計|お買上|お買い上げ|ご請求|領収金額|支払金額|お支払|税込計)/;
  const NG = /(小計|対象|内税|消費税|税率|釣|預り|お預|ポイント|点数)/;
  let cands = [];
  lines.forEach((l, i) => {
    if (KEY.test(l) && !NG.test(l)) {
      let v = money(l.replace(/\d+\s*点/g, ''));
      if (!v.length && lines[i + 1]) v = money(lines[i + 1]);
      cands = cands.concat(v);
    }
  });
  if (!cands.length) {
    lines.forEach(l => { if (!NG.test(l) && /[¥￥\\円]/.test(l)) cands = cands.concat(money(l)); });
  }
  const total = cands.length ? Math.max.apply(null, cands) : '';

  const BAD = /(領収|レシート|receipt|TEL|電話|〒|http|www|登録番号|^\d|[¥￥\\]|令和|20\d{2}[年\/.\-]|^[\s\d\-\/:.,()（）*#=]+$)/i;
  const store = (lines.slice(0, 6).find(l => l.length >= 2 && l.length <= 30 && !BAD.test(l)) || '').slice(0, 30);
  return { date: date, total: total, store: store };
}

/** 店名・本文から科目を推定（外れたら画面で直せます） */
function guess_(s) {
  const RULES = [
    [/(ドラッグ|薬局|マツモトキヨシ|マツキヨ|ウエルシア|スギ薬局|ツルハ|サンドラッグ|病院|クリニック|医院|整骨|接骨)/, '', '医療費'],
    [/(JR|鉄道|駅|バス|タクシー|TAXI|交通|ENEOS|出光|コスモ石油|ガソリン|駐車|Suica|PASMO)/i, '旅費交通費', '交通費'],
    [/(docomo|ドコモ|ソフトバンク|SoftBank|楽天モバイル|ahamo|povo|UQ|ワイモバイル)/i, '通信費', '通信費'],
    [/(ボクシング|BOXING|ウイニング|WINNING|スポーツ|SPORTS|ゼビオ|アルペン|ヴィクトリア|ミズノ|アシックス|ナイキ|アディダス)/i, '消耗品費', '趣味・娯楽'],
    [/(ジム|GYM|会費)/i, 'ジム会費・指導料', '自己投資'],
    [/(ダイソー|セリア|ニトリ|無印|カインズ|コーナン|ホームセンター)/, '消耗品費', '日用品'],
    [/(Amazon|アマゾン|楽天市場)/i, '消耗品費', '日用品'],
    [/(セブン|ファミリーマート|ファミマ|ローソン|ミニストップ|スーパー|イオン|西友|ライフ|マルエツ|業務スーパー|まいばすけっと|オーケー|マクドナルド|すき家|吉野家|松屋|ガスト)/, '', '食費']
  ];
  for (const r of RULES) if (r[0].test(s)) return { biz: r[1], home: r[2] };
  return { biz: '', home: '' };
}

/* ---------- フォルダ ---------- */
function rootFolder_() {
  const id = PROPS.getProperty('ROOT_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) { /* 作り直す */ } }
  const ps = DriveApp.getFileById(SS_ID).getParents();
  const parent = ps.hasNext() ? ps.next() : DriveApp.getRootFolder();
  const it = parent.getFoldersByName('会計アプリ_レシート');
  const f = it.hasNext() ? it.next() : parent.createFolder('会計アプリ_レシート');
  PROPS.setProperty('ROOT_ID', f.getId());
  return f;
}
function subFolder_(key, name) {
  const id = PROPS.getProperty(key);
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) { /* 作り直す */ } }
  const root = rootFolder_(), it = root.getFoldersByName(name);
  const f = it.hasNext() ? it.next() : root.createFolder(name);
  PROPS.setProperty(key, f.getId());
  return f;
}
function monthFolder_(d) {
  const saved = subFolder_('SAVED_ID', SAVED_NAME);
  const name = Utilities.formatDate(d, TZ, 'yyyy-MM');
  const it = saved.getFoldersByName(name);
  return it.hasNext() ? it.next() : saved.createFolder(name);
}

/* ===================== カレンダー ===================== */
/** 指定月（yyyy-MM）の入金・出金・給料・返済・予定をまとめて返す */
function getCalendar(ym) {
  ensurePlanSheets_();
  const m = String(ym || '').match(/^(\d{4})-(\d{2})$/);
  const now = new Date();
  const y = m ? +m[1] : now.getFullYear(), mo = m ? +m[2] : now.getMonth() + 1;
  const start = new Date(y, mo - 1, 1), end = new Date(y, mo, 1);
  const pad = n => ('0' + n).slice(-2);
  const ymStr = y + '-' + pad(mo);
  const inMonth = d => d instanceof Date && d >= start && d < end;
  const rows = (k, n) => { const sh = sh_(k), last = lastRow_(sh); return last < 2 ? [] : sh.getRange(2, 1, last - 1, n).getValues(); };
  const ev = [], ids = {};
  rows('biz', 12).forEach(r => {
    ids[r[11]] = true;
    if (inMonth(r[0])) ev.push({ d: fmtDate_(r[0]), t: r[1] === '収入' ? 'in' : 'out', label: '事業 ' + r[2] + (r[4] ? '（' + r[4] + '）' : ''), amt: num_(r[3]) });
  });
  rows('pay', 8).forEach(r => {
    if (inMonth(r[0])) ev.push({ d: fmtDate_(r[0]), t: 'pay', label: '給料 ' + r[1], amt: num_(r[7]) || num_(r[2]) });
  });
  rows('home', 10).forEach(r => {
    ids[r[9]] = true;
    if (inMonth(r[0])) ev.push({ d: fmtDate_(r[0]), t: r[1] === '収入' ? 'in' : 'out', label: '家計 ' + r[2] + (r[4] ? '（' + r[4] + '）' : ''), amt: num_(r[3]) });
  });
  const paid = {};
  rows('repay', 7).forEach(r => {
    ids[r[6]] = true;
    if (inMonth(r[0])) { ev.push({ d: fmtDate_(r[0]), t: 'repay', label: '返済 ' + r[1], amt: num_(r[2]) }); paid[r[1]] = true; }
  });
  // カレンダーから記録した予定（記録した行を消したら未完了に戻る）
  const done = {};
  rows('plog', 4).forEach(r => { if (String(r[1]) === ymStr && ids[r[3]]) done[r[0]] = true; });
  const days = new Date(y, mo, 0).getDate();
  const dayOf = day => ymStr + '-' + pad(Math.min(day, days));
  getDebts().forEach(x => {
    const day = num_(x.day);
    if (!day || x.balance <= 0) return;
    const d = dayOf(day);
    if (x.date && d < x.date) return;
    const pid = 'debt:' + x.id;
    ev.push({ d: d, t: 'plan', pid: pid, kind: 'repay', label: '返済 ' + x.name, amt: x.monthly, done: !!(paid[x.name] || done[pid]) });
  });
  getPlans_().forEach(p => {
    if (!p.day) return;
    ev.push({ d: dayOf(p.day), t: 'plan', pid: p.id, kind: p.kind, label: p.name + '（' + PLAN_KIND[p.kind] + '）', amt: p.amount, done: !!done[p.id] });
  });
  ev.sort((a, b) => a.d < b.d ? -1 : a.d > b.d ? 1 : 0);
  return { ym: ymStr, ev: ev };
}

/* ===================== 毎月の固定予定 ===================== */
let PLAN_SHEETS_OK = false;
function ensurePlanSheets_() {
  if (PLAN_SHEETS_OK) return;
  PLAN_SHEETS_OK = true;
  const ss = ss_();
  [[S.plan, ['ID', '名前', '区分', '科目・カテゴリ', '金額', '毎月の日', '支払方法', '事業割合', 'メモ', '有効']],
   [S.plog, ['予定ID', '年月', '登録先', '登録ID', '登録日時']]].forEach(([n, h]) => {
    if (ss.getSheetByName(n)) return;
    const sh = ss.insertSheet(n);
    sh.getRange(1, 1, 1, h.length).setValues([h]).setBackground('#21344f').setFontColor('#ffffff').setFontWeight('bold').setHorizontalAlignment('center');
    sh.setFrozenRows(1);
    if (n === S.plan) { sh.getRange('E2:E').setNumberFormat('¥#,##0'); sh.getRange('H2:H').setNumberFormat('0%'); }
  });
}

function getPlans_() {
  ensurePlanSheets_();
  const sh = sh_('plan'), last = lastRow_(sh);
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, 10).getValues().filter(r => r[0] !== '' && r[9] !== false).map(r => ({
    id: String(r[0]), name: String(r[1]),
    kind: Object.keys(PLAN_KIND).find(k => PLAN_KIND[k] === r[2]) || String(r[2]),
    cat: String(r[3]), amount: num_(r[4]), day: num_(r[5]), method: String(r[6]),
    rate: r[7] === '' ? '' : num_(r[7]), memo: String(r[8])
  }));
}

function savePlan(o) {
  need_(o, ['name', 'kind', 'cat', 'amount', 'day']);
  if (!PLAN_KIND[o.kind]) throw new Error('区分が正しくありません');
  const day = num_(o.day);
  if (day < 1 || day > 31) throw new Error('毎月の日は1〜31で入れてください');
  return withLock_(() => {
    ensurePlanSheets_();
    writeRow_(sh_('plan'), [newId_(), safeText_(o.name), PLAN_KIND[o.kind], o.cat, num_(o.amount), day, o.method || '',
      o.kind === 'biz_out' ? (o.rate === '' || o.rate == null ? 1 : num_(o.rate) / 100) : '', safeText_(o.memo), true]);
    return getInit();
  });
}

/** カレンダーの予定を「支払った／入金された」にして、家計簿・事業取引・返済履歴に記録する */
function confirmPlan(o) {
  need_(o, ['pid', 'ym', 'date', 'amount']);
  return withLock_(() => {
    const ev = getCalendar(o.ym).ev.find(e => e.t === 'plan' && e.pid === o.pid);
    if (!ev) throw new Error('予定が見つかりません');
    if (ev.done) throw new Error('この予定は今月もう記録されています');
    const id = newId_(), now = new Date(), date = toDate_(o.date), amt = num_(o.amount);
    let dest;
    if (o.pid.indexOf('debt:') === 0) {
      const x = getDebts().find(d => 'debt:' + d.id === o.pid);
      if (!x) throw new Error('借入先が見つかりません');
      writeRow_(sh_('repay'), [date, x.name, amt, num_(o.interest), 'カレンダーの返済予定から記録', now, id]);
      dest = '返済履歴';
    } else {
      const p = getPlans_().find(q => q.id === o.pid);
      if (!p) throw new Error('固定予定が見つかりません');
      const memo = '固定予定: ' + p.name;
      if (p.kind === 'home_out' || p.kind === 'home_in') {
        writeRow_(sh_('home'), [date, p.kind === 'home_in' ? '収入' : '支出', p.cat, amt, safeText_(p.name), memo, p.method, '', now, id]);
        dest = '家計簿';
      } else {
        writeRow_(sh_('biz'), [date, p.kind === 'biz_in' ? '収入' : '経費', p.cat, amt, safeText_(p.name), memo, p.method,
          p.kind === 'biz_out' ? (p.rate === '' ? 1 : p.rate) : '', undefined, '', now, id]);
        dest = '事業取引';
      }
    }
    writeRow_(sh_('plog'), [o.pid, "'" + o.ym, dest, id, now]);
    return { cal: getCalendar(o.ym), init: getInit() };
  });
}
