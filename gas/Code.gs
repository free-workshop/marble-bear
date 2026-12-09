/**
 * マーブルベアワークショップ 応募受付スクリプト
 * ------------------------------------------------------------
 * ・LP（GitHub Pages）から送られた応募を「応募一覧」シートに1行ずつ追記
 * ・流入経路（?ref=a / ?ref=b / なし）で受付番号の頭文字を変える
 *     インフルエンサーA → X0001, X0002 …
 *     インフルエンサーB → Y0001, Y0002 …
 *     直接・その他      → Z0001, Z0002 …
 * ・LPのアクセス数も経路別にカウントし、同じシートの右側に集計表を表示
 *
 * 【使い方】
 * 1. 集計用スプレッドシートを開き「拡張機能 > Apps Script」にこのコードを貼り付けて保存
 * 2. 関数「setup」を1回実行（権限を許可）→ シートと集計表ができる
 * 3. 「デプロイ > 新しいデプロイ > ウェブアプリ」
 *      実行ユーザー：自分 / アクセスできるユーザー：全員
 *    → 表示された「ウェブアプリURL」を index.html の CONFIG.GAS_URL に貼り付け
 */

/* ========== 設定 ========== */
const SHEET_NAME = '応募一覧';

const ROUTES = {
  a:      { prefix: 'X', label: 'インフルエンサーA' },
  b:      { prefix: 'Y', label: 'インフルエンサーB' },
  direct: { prefix: 'Z', label: '直接・その他' }
};
const ROUTE_KEYS = ['a', 'b', 'direct'];

// 応募締切（日本時間）。締切後の送信はエラーにします（通信の遅延分として10分の猶予あり）
const DEADLINE = new Date('2026-12-18T23:59:59+09:00');
const GRACE_MINUTES = 10;

const DAYS = [['12/19', '土'], ['12/20', '日']];
const TIMES = ['10:30〜11:30', '11:30〜12:30', '12:30〜13:30', '13:30〜14:30', '14:30〜15:30', '15:30〜16:30', '16:30〜18:00'];
const SLOTS = DAYS.reduce((arr, d) => arr.concat(TIMES.map(t => d[0] + '(' + d[1] + ') ' + t)), []);
const COUNTS = ['1', '2', '3', '4', '5', '6+'];
const MAX_MEMBERS = 10;
const CARRIERS = ['ドコモ', 'au', 'ソフトバンク', '楽天モバイル', 'ahamo', 'povo', 'LINEMO', 'UQモバイル', 'ワイモバイル', 'その他（格安SIMなど）'];

const HEADERS = [
  '受付日時', '受付番号', '第1希望', '第2希望',
  '参加人数（人）', '参加人数（選択）', '当日ご参加される方', 'お名前（ニックネーム）', '携帯電話番号',
  'ご利用中の携帯キャリア', '個人情報同意', '電話番号の重複', '抽選結果', 'メモ'
];
// 列番号（1始まり）
// 流入経路は受付番号の頭文字（X=インフルエンサーA / Y=インフルエンサーB / Z=直接・その他）で判別
const COL = { time: 1, receipt: 2, first: 3, second: 4, total: 5, count: 6, members: 7, name: 8, phone: 9, carriers: 10, agree: 11, dup: 12, lottery: 13 };

// 集計表の位置（データ列の右側、1列あけて P列から）
const SUM_COL = 16;          // P列
const SUM_ROUTE_ROW = 3;     // 経路別集計のデータ開始行（3〜5行目：A/B/直接、6行目：合計）
const VISIT_COL = SUM_COL + 2; // R列：LPアクセス数

/* ========== メニュー ========== */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('応募フォーム')
    .addItem('初期設定（シート・集計表を作成）', 'setup')
    .addSeparator()
    .addItem('テストデータを消して本番を開始', 'resetForLaunch')
    .addToUi();
}

/* ========== 受信：応募 ========== */
function doPost(e) {
  let data;
  try {
    data = JSON.parse(e.postData.contents);
  } catch (err) {
    return json_({ ok: false, message: 'データの形式が正しくありません。' });
  }

  // スパム対策（ハニーポットに入力がある場合は保存せずに成功を返す）
  if (data.website) return json_({ ok: true, receiptNo: '----' });

  // 締切
  if (Date.now() > DEADLINE.getTime() + GRACE_MINUTES * 60 * 1000) {
    return json_({ ok: false, message: '応募受付は終了しました。' });
  }

  const msg = validate_(data);
  if (msg) return json_({ ok: false, message: msg });

  // 同じ送信の二重登録防止（通信エラーで再送された場合など）
  const cache = CacheService.getScriptCache();
  const tokenKey = data.token ? 'tok_' + String(data.token).slice(0, 80) : '';
  if (tokenKey) {
    const done = cache.get(tokenKey);
    if (done) return json_({ ok: true, receiptNo: done });
  }

  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(25000);
  } catch (err) {
    return json_({ ok: false, message: 'ただいま混み合っています。少し時間をおいてお試しください。' });
  }

  try {
    if (tokenKey) {
      const done = cache.get(tokenKey);
      if (done) return json_({ ok: true, receiptNo: done });
    }

    const sh = getSheet_();
    const routeKey = ROUTES[data.ref] ? data.ref : 'direct';
    const route = ROUTES[routeKey];

    // 受付番号（経路ごとの連番）
    const props = PropertiesService.getScriptProperties();
    const seqKey = 'SEQ_' + route.prefix;
    const seq = Number(props.getProperty(seqKey) || 0) + 1;
    props.setProperty(seqKey, String(seq));
    const receiptNo = route.prefix + ('000' + seq).slice(-4);

    // 電話番号の重複チェック
    const phoneDigits = String(data.phone).replace(/[^0-9]/g, '');
    const row = nextRow_(sh);
    let dup = '';
    if (row > 2) {
      const prev = sh.getRange(2, 1, row - 2, HEADERS.length).getValues();
      const hits = prev.filter(r => String(r[COL.phone - 1]).replace(/[^0-9]/g, '') === phoneDigits)
                       .map(r => r[COL.receipt - 1]);
      if (hits.length) dup = '重複あり（' + hits.join('・') + '）';
    }

    const values = [
      new Date(),
      receiptNo,
      data.first,
      data.second,
      Number(data.total),
      data.count === '6+' ? '6名以上' : data.count + '名',
      safe_(data.members),
      safe_(data.name),
      formatPhone_(phoneDigits),
      data.carriers.join('、'),
      '同意する',
      dup,
      '',
      ''
    ];
    sh.getRange(row, 1, 1, values.length).setValues([values]);
    SpreadsheetApp.flush();

    if (tokenKey) cache.put(tokenKey, receiptNo, 21600);
    return json_({ ok: true, receiptNo: receiptNo });
  } catch (err) {
    console.error(err);
    return json_({ ok: false, message: '送信に失敗しました。' });
  } finally {
    lock.releaseLock();
  }
}

/* ========== 受信：アクセス数カウント ========== */
function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.action === 'view') {
    const key = ROUTES[p.ref] ? p.ref : 'direct';
    const lock = LockService.getScriptLock();
    if (lock.tryLock(8000)) {
      try {
        const sh = getSheet_();
        const cell = sh.getRange(SUM_ROUTE_ROW + ROUTE_KEYS.indexOf(key), VISIT_COL);
        cell.setValue(Number(cell.getValue() || 0) + 1);
      } finally {
        lock.releaseLock();
      }
    }
    return ContentService.createTextOutput('ok');
  }
  return json_({ ok: true, message: 'marble-bear entry api is running' });
}

/* ========== 入力チェック ========== */
function validate_(d) {
  if (SLOTS.indexOf(d.first) < 0) return '第1希望の日時が正しくありません。';
  if (SLOTS.indexOf(d.second) < 0) return '第2希望の日時が正しくありません。';
  if (d.first === d.second) return '第2希望は第1希望と別の日時を選んでください。';
  if (COUNTS.indexOf(String(d.count)) < 0) return '参加人数が正しくありません。';
  const total = Number(d.total);
  if (d.count === '6+') {
    if (!(total >= 6 && total <= MAX_MEMBERS)) return '参加される方の人数が正しくありません。';
  } else if (total !== Number(d.count)) {
    return '参加人数と参加される方の人数が一致しません。';
  }
  if (!d.members || String(d.members).length > 200) return '参加される方の入力が正しくありません。';
  const name = String(d.name || '').trim();
  if (!name || name.length > 40) return 'お名前を正しく入力してください。';
  if (!/^0[789]0\d{8}$/.test(String(d.phone || '').replace(/[^0-9]/g, ''))) return '携帯電話番号が正しくありません。';
  if (!Array.isArray(d.carriers) || !d.carriers.length || d.carriers.some(c => CARRIERS.indexOf(c) < 0)) return '携帯キャリアの選択が正しくありません。';
  if (d.agree !== true) return '個人情報の取り扱いへの同意が必要です。';
  return '';
}

/* ========== 初期設定 ========== */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.setSpreadsheetTimeZone('Asia/Tokyo');
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) sh = ss.insertSheet(SHEET_NAME, 0);

  // 見出し
  sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS])
    .setFontWeight('bold').setFontColor('#ffffff').setBackground('#9A0F1F')
    .setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true);
  sh.setRowHeight(1, 42);
  sh.setFrozenRows(1);
  sh.setFrozenColumns(2);
  sh.getRange('A:A').setNumberFormat('yyyy/mm/dd hh:mm:ss');
  sh.getRange(1, COL.phone, sh.getMaxRows(), 1).setNumberFormat('@');
  sh.getRange(1, COL.total, sh.getMaxRows(), 1).setHorizontalAlignment('center');
  const widths = [150, 90, 170, 170, 90, 100, 220, 170, 130, 220, 90, 160, 90, 160];
  widths.forEach((w, i) => sh.setColumnWidth(i + 1, w));
  sh.setColumnWidth(SUM_COL - 1, 24);

  // 抽選結果の入力規則
  sh.getRange(2, COL.lottery, sh.getMaxRows() - 1, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(['当選', '落選', '補欠', 'キャンセル'], true).setAllowInvalid(true).build()
  );
  // 受付番号の頭文字で色分け
  const rules = [
    ['X', '#FDE4E6'], ['Y', '#E3F1E6'], ['Z', '#FFF6DA']
  ].map(([p, c]) => SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=LEFT($B2,1)="' + p + '"').setBackground(c)
      .setRanges([sh.getRange(2, 1, sh.getMaxRows() - 1, HEADERS.length)]).build());
  sh.setConditionalFormatRules(rules);

  buildSummary_(sh);
  safeAlert_('初期設定が完了しました。\n次に「デプロイ > 新しいデプロイ > ウェブアプリ」で公開してください。');
}

function buildSummary_(sh) {
  const c = SUM_COL;
  const A1 = (r, col) => sh.getRange(r, col).getA1Notation();
  const L = col => A1(1, col).replace(/\d+/g, '');            // 列記号
  const colRef = k => '$' + L(COL[k]) + ':$' + L(COL[k]);     // 例：$C:$C

  // 既存の集計表エリアを消してから作り直す（アクセス数は保持）
  const visits = sh.getRange(SUM_ROUTE_ROW, VISIT_COL, 3, 1).getValues();
  sh.getRange(1, c, 60, 8).clear();

  // ① 経路別集計
  sh.getRange(1, c).setValue('■ 流入経路別の集計（自動）').setFontWeight('bold').setFontSize(12);
  const head = ['流入経路', '受付番号', 'LPアクセス数', '応募数', '応募数（電話重複除く）', '応募人数の合計', '応募率（応募数÷アクセス）'];
  sh.getRange(2, c, 1, head.length).setValues([head]);
  ROUTE_KEYS.forEach((k, i) => {
    const r = SUM_ROUTE_ROW + i;
    const pre = '"' + ROUTES[k].prefix + '*"';   // 受付番号の頭文字で判別
    sh.getRange(r, c, 1, 2).setValues([[ROUTES[k].label, ROUTES[k].prefix + '0001〜']]);
    sh.getRange(r, VISIT_COL).setValue(Number(visits[i][0] || 0));
    sh.getRange(r, c + 3, 1, 4).setFormulas([[
      '=COUNTIF(' + colRef('receipt') + ',' + pre + ')',
      '=COUNTIFS(' + colRef('receipt') + ',' + pre + ',' + colRef('dup') + ',"")',
      '=SUMIF(' + colRef('receipt') + ',' + pre + ',' + colRef('total') + ')',
      '=IFERROR(' + A1(r, c + 3) + '/' + A1(r, VISIT_COL) + ',"-")'
    ]]);
  });
  const tr = SUM_ROUTE_ROW + 3;
  sh.getRange(tr, c).setValue('合計');
  [2, 3, 4, 5].forEach(off => {
    sh.getRange(tr, c + off).setFormula('=SUM(' + A1(SUM_ROUTE_ROW, c + off) + ':' + A1(SUM_ROUTE_ROW + 2, c + off) + ')');
  });
  sh.getRange(tr, c + 6).setFormula('=IFERROR(' + A1(tr, c + 3) + '/' + A1(tr, VISIT_COL) + ',"-")');
  styleTable_(sh.getRange(2, c, 5, head.length));
  sh.getRange(SUM_ROUTE_ROW, c + 6, 4, 1).setNumberFormat('0.0%');
  sh.getRange(SUM_ROUTE_ROW, c, 1, 2).setBackground('#FDE4E6');
  sh.getRange(SUM_ROUTE_ROW + 1, c, 1, 2).setBackground('#E3F1E6');
  sh.getRange(SUM_ROUTE_ROW + 2, c, 1, 2).setBackground('#FFF6DA');
  sh.getRange(tr, c, 1, head.length).setFontWeight('bold').setBackground('#F3EEE2');
  sh.getRange(tr + 1, c).setValue('※ LPアクセス数は、ページを開いた回数（同じブラウザのタブでの再読み込みは1回と数えます）').setFontSize(9).setFontColor('#7B6B5D');

  // ② 携帯キャリア（複数回答）× 経路
  let r0 = 10;
  sh.getRange(r0, c).setValue('■ ご利用中の携帯キャリア（複数回答）').setFontWeight('bold').setFontSize(12);
  sh.getRange(r0 + 1, c, 1, 5).setValues([['キャリア', 'インフルエンサーA（X）', 'インフルエンサーB（Y）', '直接・その他（Z）', '合計']]);
  CARRIERS.forEach((name, i) => {
    const r = r0 + 2 + i;
    sh.getRange(r, c).setValue(name);
    const f = ROUTE_KEYS.map((k, j) =>
      '=COUNTIFS(' + colRef('receipt') + ',"' + ROUTES[k].prefix + '*",' + colRef('carriers') + ',"*"&' + A1(r, c) + '&"*")');
    f.push('=SUM(' + A1(r, c + 1) + ':' + A1(r, c + 3) + ')');
    sh.getRange(r, c + 1, 1, 4).setFormulas([f]);
  });
  styleTable_(sh.getRange(r0 + 1, c, CARRIERS.length + 1, 5));

  // ③ 希望日時別
  r0 = r0 + CARRIERS.length + 4;
  sh.getRange(r0, c).setValue('■ 希望日時別の応募数').setFontWeight('bold').setFontSize(12);
  sh.getRange(r0 + 1, c, 1, 3).setValues([['日時', '第1希望', '第2希望']]);
  SLOTS.forEach((slot, i) => {
    const r = r0 + 2 + i;
    sh.getRange(r, c).setValue(slot);
    sh.getRange(r, c + 1, 1, 2).setFormulas([[
      '=COUNTIF(' + colRef('first') + ',' + A1(r, c) + ')',
      '=COUNTIF(' + colRef('second') + ',' + A1(r, c) + ')'
    ]]);
  });
  styleTable_(sh.getRange(r0 + 1, c, SLOTS.length + 1, 3));

  [150, 110, 110, 90, 140, 120, 160].forEach((w, i) => sh.setColumnWidth(c + i, w));
}

function styleTable_(range) {
  range.setBorder(true, true, true, true, true, true, '#D8CBB0', SpreadsheetApp.BorderStyle.SOLID);
  range.offset(0, 0, 1).setFontWeight('bold').setBackground('#155B2B').setFontColor('#ffffff').setWrap(true).setVerticalAlignment('middle');
}

/* ========== 移行用：旧レイアウトの「流入経路」列を削除して集計表を作り直す（1回だけ実行） ========== */
function removeRouteColumn() {
  const sh = getSheet_();
  if (sh.getRange(1, 3).getValue() === '流入経路') sh.deleteColumn(3);
  setup();
}

/* ========== テストデータ削除（本番前に1回） ========== */
function resetForLaunch() {
  const ui = SpreadsheetApp.getUi();
  const ans = ui.alert('本番開始の準備',
    '応募一覧のデータ行をすべて削除し、受付番号（X/Y/Z）を0001から、アクセス数を0からやり直します。\nこの操作は元に戻せません。実行しますか？',
    ui.ButtonSet.YES_NO);
  if (ans !== ui.Button.YES) return;
  const sh = getSheet_();
  const last = sh.getLastRow();
  if (last > 1) sh.getRange(2, 1, last - 1, HEADERS.length).clearContent();
  sh.getRange(SUM_ROUTE_ROW, VISIT_COL, 3, 1).setValue(0);
  const props = PropertiesService.getScriptProperties();
  Object.keys(ROUTES).forEach(k => props.deleteProperty('SEQ_' + ROUTES[k].prefix));
  ui.alert('リセットしました。次の応募から X0001 / Y0001 / Z0001 で採番されます。');
}

/* ========== 共通 ========== */
function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) throw new Error('シート「' + SHEET_NAME + '」がありません。setup を実行してください。');
  return sh;
}

// A列の最終入力行の次（右側の集計表に影響されないように）
function nextRow_(sh) {
  const last = sh.getLastRow();
  if (last < 2) return 2;
  const vals = sh.getRange(1, 1, last, 1).getValues();
  for (let i = vals.length - 1; i >= 0; i--) {
    if (vals[i][0] !== '') return i + 2;
  }
  return 2;
}

function formatPhone_(d) {
  return d.length === 11 ? d.slice(0, 3) + '-' + d.slice(3, 7) + '-' + d.slice(7) : d;
}

// 数式として解釈されないようにする
function safe_(v) {
  const s = String(v == null ? '' : v).slice(0, 200);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function safeAlert_(msg) {
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) { console.log(msg); }
}
