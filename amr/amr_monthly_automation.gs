/**
 * AMR（オーナー向け業績発表資料）月次自動化スクリプト
 *
 * できること
 *  ① 月間マネジメントシート（Driveフォルダの最新xls）を各店AMRシートの貼付エリアへ自動貼り付け
 *  ② 曜日差スプレッドシートから「曜日差」「近隣店舗の前年比」「きんぐ全体趨勢（新店除く）」を取り込み、数式で自動反映
 *  ③ 各店の臨店報告書から指導内容（前回指摘事項・本日指摘事項の上2つ）と標準比を転記
 *  ④ 値引実績CSV（discounteffect_total_店名.csv）から値引表（L50:S57）を分類集計
 *  ⑤ 数式の入っていないコメント欄（売上高分析 / 原価 / 人件費・利益 / 総評）を自動作成
 *     - ルール方式（APIキー不要・無料）
 *     - Claude方式（Script Properties に ANTHROPIC_API_KEY を登録した場合。失敗時はルール方式に自動切替）
 *
 * 初回のみ: メニュー「AMR自動化 → 0. 初期設定（設定シート作成・数式付け替え）」
 * 毎月:     メニュー「AMR自動化 → 月次一括更新（①→⑤）」
 *
 * 必要なサービス: Apps Scriptエディタ左の「サービス」から「Drive API」を追加（xls→スプレッドシート変換に使用）
 */

// ============================================================
// 定数
// ============================================================
const CFG_SHEET = 'AMR設定';
const DAYDIFF_SHEET = '_曜日差';   // 曜日差シートの当月分を値で保存する作業シート
const MGMT_TITLE = '月間マネジメントシート';
const REPORT_TITLE = '臨店報告書';
const GUIDANCE_PER_MONTH = 2;      // 臨店報告書の指摘事項は上から2つまで転記
const DISCOUNT_FILE = 'discounteffect';  // 値引実績CSVのファイル名（末尾に _店名）
const NEEDS_REVIEW = '（要確認）';        // 自動で補った文の目印（チャットでの仕上げ時に書き直す）

// 初期設定で書き込む既定値（今のAMR2610の内容から転記）
const DEFAULTS = {
  daydiffSpreadsheetId: '1sMU47rPKyaOK4HpFczWZXboncwTWq1SYzlIyYKp0ya8',
  folderId: '1-4Qb9bLUTo3tMmKrAp_v5cqGvi5-nBHg',
  discountRuleId: '1JyRohuDPQWo5mwBmXxqL47sUTcP7oCIz_C6oN7_gYJM',  // 値引き分類集計（コード分類表シート）
  stores: [
    // [AMRシート名, 店舗コード, 近隣店舗コード, 標準比平日, 標準比休日, 臨店報告書ID(空欄=フォルダから自動検索)]
    ['2002 鴨田AMR',   '2002', '2118,2161,2071,2097,2236,2280', 98.9, 100.5, ''],
    ['2036 春日井AMR', '2036', '2082,2180,2225,2339,2357',      107.8, 96.3, ''],
    ['2293 羽根AMR',   '2293', '2118,2161,2071,2097,2236,2280', 95.5, 94.4, ''],
    ['2329 犬山AMR',   '2329', '2082,2180,2083,2126',           105.1, 104.3, ''],
    ['2365 江南AMR',   '2365', '2082,2337,2083,2126',           97.1, 95.1, ''],
  ],
};

// 設定シートのセル位置
const C = {
  yymm: 'B3',
  daydiffId: 'B4',
  folderId: 'B5',
  mode: 'B6',
  lastImport: 'B7',
  discountRuleId: 'B8',
  // B11:D11 既存店前年比（新店除く）全体/直営/FC、B12:D12 曜日差抜き前年比 … いずれも曜日差シートから自動
  storeHeaderRow: 16,
  storeFirstRow: 17,
};

// ============================================================
// メニュー
// ============================================================
function onOpen() {
  SpreadsheetApp.getUi().createMenu('AMR自動化')
    .addItem('月次一括更新（①→⑤）', 'runMonthlyAll')
    .addSeparator()
    .addItem('① マネジメントシート取込（最新xls）', 'importManagementSheet')
    .addItem('② 曜日差・近隣趨勢・全体趨勢を更新', 'refreshDayDiff')
    .addItem('③ 指導内容・標準比を臨店報告書から取込', 'importGuidance')
    .addItem('④ 値引表を値引実績CSVから集計', 'importDiscount')
    .addItem('⑤ コメント作成（空欄のみ）', 'generateCommentsBlankOnly')
    .addItem('⑤ コメント作成（上書き）', 'generateCommentsOverwrite')
    .addItem('⑥ 語調チェック（オーナー様向けの言葉づかい）', 'checkTone')
    .addSeparator()
    .addItem('0. 初期設定（設定シート作成・数式付け替え）', 'setupAMR')
    .addItem('Claude APIキーを設定', 'setApiKey')
    .addToUi();
}

function runMonthlyAll() {
  const ui = SpreadsheetApp.getUi();
  const r = ui.alert('月次一括更新',
    '最新の月間マネジメントシートを貼り付け、曜日差を更新し、臨店報告書から指導内容を転記し、値引表を集計して、コメント欄（売上・原価・人件費・総評）を上書きで作成します。\n' +
    '※前月ファイルの場合は先にファイルをコピーしてから実行してください。続けますか？',
    ui.ButtonSet.OK_CANCEL);
  if (r !== ui.Button.OK) return;
  const log = [];
  log.push(importManagementSheet_(true));
  log.push(refreshDayDiff_());
  log.push(importGuidance_());
  log.push(importDiscount_());
  SpreadsheetApp.flush();
  log.push(generateComments_(true));
  log.push(checkTone_());
  ui.alert('完了', log.join('\n\n'), ui.ButtonSet.OK);
}

function importManagementSheet() { SpreadsheetApp.getUi().alert(importManagementSheet_(false)); }
function refreshDayDiff() { SpreadsheetApp.getUi().alert(refreshDayDiff_()); }
function importGuidance() { SpreadsheetApp.getUi().alert(importGuidance_()); }
function importDiscount() { SpreadsheetApp.getUi().alert(importDiscount_()); }
function generateCommentsBlankOnly() { SpreadsheetApp.getUi().alert(generateComments_(false)); }
function generateCommentsOverwrite() {
  const ui = SpreadsheetApp.getUi();
  if (ui.alert('確認', '全店のコメント欄を上書きします。よろしいですか？', ui.ButtonSet.OK_CANCEL) !== ui.Button.OK) return;
  ui.alert(generateComments_(true));
}

function checkTone() { SpreadsheetApp.getUi().alert(checkTone_()); }

function setApiKey() {
  const ui = SpreadsheetApp.getUi();
  const r = ui.prompt('Claude APIキー', 'Anthropic APIキー（sk-ant-...）を入力してください。\n空欄でOKを押すと削除します。', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  const key = r.getResponseText().trim();
  const props = PropertiesService.getScriptProperties();
  if (key) props.setProperty('ANTHROPIC_API_KEY', key); else props.deleteProperty('ANTHROPIC_API_KEY');
  ui.alert(key ? '保存しました。設定シートの「コメント生成方式」を Claude にすると使用します。' : '削除しました。');
}

// ============================================================
// 0. 初期設定
// ============================================================
function setupAMR() {
  const ss = SpreadsheetApp.getActive();
  let cfg = ss.getSheetByName(CFG_SHEET);
  if (!cfg) {
    cfg = ss.insertSheet(CFG_SHEET, 0);
    const yymm = (ss.getName().match(/AMR(\d{4})/) || [])[1] || '';
    cfg.getRange('A1').setValue('AMR自動化 設定').setFontWeight('bold').setFontSize(14);
    cfg.getRange('A3:B7').setValues([
      ['対象年月(YYMM)', yymm],
      ['曜日差スプレッドシートID', DEFAULTS.daydiffSpreadsheetId],
      ['マネジメントシート格納フォルダID', DEFAULTS.folderId],
      ['コメント生成方式', 'ルール'],
      ['最終取込', ''],
    ]);
    cfg.getRange(C.yymm).setNumberFormat('@');
    cfg.getRange(C.mode).setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(['ルール', 'Claude'], true).build());
    cfg.getRange(C.storeHeaderRow, 1, 1, 6).setValues([[
      'AMRシート名', '店舗コード', '近隣店舗コード（カンマ区切り）', '標準比 平日(%)', '標準比 休日(%)', '臨店報告書ID（空欄=フォルダから自動検索）']]).setFontWeight('bold').setBackground('#eeeeee');
    // 先に文字列書式にしてから書く（逆順だと「2118,2161,…」が1つの数値に変換される）
    cfg.getRange(C.storeFirstRow, 2, DEFAULTS.stores.length, 2).setNumberFormat('@');
    cfg.getRange(C.storeFirstRow, 1, DEFAULTS.stores.length, 6).setValues(DEFAULTS.stores);
    cfg.getRange('G3').setValue('すべてメニューから自動更新されます（標準比は臨店報告書から転記。手で直した場合は③の再実行で上書きされます）。').setFontColor('#c00000');
    cfg.setColumnWidth(1, 230); cfg.setColumnWidth(3, 260);
  }
  if (String(cfg.getRange('A8').getValue()) === '') {
    cfg.getRange('A8:B8').setValues([['値引き分類集計（コード分類表）ID', DEFAULTS.discountRuleId]]);
  }
  // きんぐ全体趨勢（新店除く）… 曜日差シートの「業態／直営／FC」行から自動取得
  const dd = "'" + DAYDIFF_SHEET + "'!$D:$H";
  cfg.getRange('A9').setValue('【きんぐ全体趨勢（新店除く）】（曜日差シートから自動）').setFontWeight('bold');
  cfg.getRange('A10:D12').setValues([
    ['', '全体', '直営', 'FC'],
    ['既存店前年比(%)', '', '', ''],
    ['曜日差抜き前年比(%)', '', '', ''],
  ]);
  cfg.getRange('B11:D12').setFormulas(['H', 'G'].map(colLetter => ['業態', '直営', 'FC'].map(k =>
    '=IFERROR(ROUND(VLOOKUP("' + k + '",' + dd + ',' + (colLetter === 'H' ? 5 : 4) + ',0)*100,1),"")')));
  cfg.getRange('A13:D13').clearContent();
  if (!ss.getSheetByName(DAYDIFF_SHEET)) {
    const s = ss.insertSheet(DAYDIFF_SHEET);
    s.getRange('A1').setValue('（②曜日差更新で自動作成されます）');
    s.hideSheet();
  }

  // 各AMRシートの数式を付け替え
  const done = [];
  getStores_().forEach(st => {
    const sh = ss.getSheetByName(st.sheet);
    if (!sh) return;
    const row = st.row;
    const cfgRef = "'" + CFG_SHEET + "'!";
    // 曜日差（%）… 曜日差シートE列
    sh.getRange('AA7').setFormula(
      '=IFERROR(ROUND(VLOOKUP(TO_TEXT(' + cfgRef + '$B$' + row + '),\'' + DAYDIFF_SHEET + '\'!$A:$H,6,0)*100,1),"")');
    // 曜日差抜き趨勢（旧数式は AH5-AA7 のまま利用）
    // 全体趨勢
    sh.getRange('K6').setFormula(
      '="【きんぐ全体趨勢（新店除く）】　既存店前年比 "&TEXT(' + cfgRef + '$B$11,"0.0")&"％  直営 "&TEXT(' + cfgRef + '$C$11,"0.0")&"％　FC "&TEXT(' + cfgRef + '$D$11,"0.0")' +
      '&"％　曜日差抜き "&TEXT(' + cfgRef + '$B$12,"0.0")&"％  直営 "&TEXT(' + cfgRef + '$C$12,"0.0")&"％　FC "&TEXT(' + cfgRef + '$D$12,"0.0")&"％"');
    // 近隣趨勢 … 近隣店舗コードごとに曜日差シートG列（売上前年比）を引く。休業・閉店（0%）は「休業」表示
    sh.getRange('K7').setFormula(
      '="【近隣趨勢】前年比　"&TEXTJOIN(" 　",TRUE,MAP(SPLIT(' + cfgRef + '$C$' + row + ',","),LAMBDA(c,' +
      'LET(k,TRIM(TO_TEXT(c)),n,IFERROR(VLOOKUP(k,\'' + DAYDIFF_SHEET + '\'!$A:$H,5,0),""),g,IFERROR(VLOOKUP(k,\'' + DAYDIFF_SHEET + '\'!$A:$H,8,0),""),' +
      'IF(n="","",REGEXREPLACE(REGEXREPLACE(n,"^焼肉きんぐ",""),"店$","")&" "&IF(OR(g="",g=0),"休業",TEXT(g*100,"0.0")&"％"))))))');
    // 標準比
    sh.getRange('AA26').setFormula('=' + cfgRef + '$D$' + row);
    sh.getRange('AA27').setFormula('=' + cfgRef + '$E$' + row);
    done.push(st.sheet);
  });
  if (linkCoverMonth_(ss)) done.push('表紙（〇月度売上報告）');
  SpreadsheetApp.getUi().alert('初期設定が完了しました。\n数式を付け替えたシート: ' + done.join('、') +
    '\n\n次に「② 曜日差・近隣趨勢・全体趨勢を更新」を実行してください。');
}

// 表紙の「〇月度売上報告」を対象年月（AMR設定 B3）に連動させる。
// 「表紙」で始まるシートから「月度売上報告」を含むセルを探して数式にする（すでに数式なら何もしない）。
function linkCoverMonth_(ss) {
  const ym = "'" + CFG_SHEET + "'!$B$3";
  const f = '=IFERROR(VALUE(RIGHT(TO_TEXT(' + ym + '),2))&"月度売上報告","月度売上報告")';
  let linked = false;
  ss.getSheets().filter(sh => /^表紙/.test(sh.getName())).forEach(sh => {
    const rg = sh.getRange(1, 1, Math.min(sh.getMaxRows(), 60), Math.min(sh.getMaxColumns(), 30));
    const vals = rg.getDisplayValues(), fx = rg.getFormulas();
    vals.forEach((row, r) => row.forEach((v, c) => {
      if (!/月度売上報告/.test(v)) return;
      if (fx[r][c].indexOf(CFG_SHEET) < 0) sh.getRange(r + 1, c + 1).setFormula(f);
      linked = true;
    }));
  });
  return linked;
}

// ============================================================
// 設定読み込み
// ============================================================
function cfgSheet_() {
  const s = SpreadsheetApp.getActive().getSheetByName(CFG_SHEET);
  if (!s) throw new Error('「' + CFG_SHEET + '」シートがありません。先に「0. 初期設定」を実行してください。');
  return s;
}

function getStores_() {
  const s = SpreadsheetApp.getActive().getSheetByName(CFG_SHEET);
  if (!s) return DEFAULTS.stores.map((r, i) => ({ sheet: r[0], code: String(r[1]), neighbors: r[2], stdWeekday: r[3], stdHoliday: r[4], reportId: r[5], row: C.storeFirstRow + i }));
  const last = s.getLastRow();
  if (last < C.storeFirstRow) return [];
  return s.getRange(C.storeFirstRow, 1, last - C.storeFirstRow + 1, 6).getValues()
    .map((r, i) => ({ sheet: String(r[0]), code: String(r[1]).replace(/^0+/, ''), neighbors: String(r[2]), stdWeekday: r[3], stdHoliday: r[4], reportId: String(r[5] || '').trim(), row: C.storeFirstRow + i }))
    .filter(st => st.sheet && st.code);
}

// きんぐ全体趨勢（新店除く）: 11行目=既存店前年比、12行目=曜日差抜き前年比
function getTrend_() {
  const s = cfgSheet_();
  const b = s.getRange('B11:D12').getValues();
  return { yoyAll: b[0][0], yoyDirect: b[0][1], yoyFC: b[0][2], noDayAll: b[1][0], noDayDirect: b[1][1], noDayFC: b[1][2] };
}

// ============================================================
// ① 月間マネジメントシート取込
// ============================================================
function importManagementSheet_(silent) {
  const cfg = cfgSheet_();
  const folderId = String(cfg.getRange(C.folderId).getValue()).trim();
  const file = findLatestMgmtFile_(folderId);
  if (!file) return '① フォルダ内に「' + MGMT_TITLE + '」のファイルが見つかりませんでした。';

  // xls / xlsx は一時的にスプレッドシートへ変換
  let tempId = null, src;
  if (file.getMimeType() === MimeType.GOOGLE_SHEETS) {
    src = SpreadsheetApp.openById(file.getId());
  } else {
    const copied = Drive.Files.copy(
      { name: '_tmp_' + file.getName(), mimeType: MimeType.GOOGLE_SHEETS, parents: [folderId] },
      file.getId(), { supportsAllDrives: true });
    tempId = copied.id;
    src = SpreadsheetApp.openById(tempId);
  }

  const ss = SpreadsheetApp.getActive();
  const stores = getStores_();
  const results = [];
  let yymm = '';
  try {
    src.getSheets().forEach(srcSheet => {
      const m = srcSheet.getName().match(/<0*(\d+)>/);
      if (!m) return;
      const st = stores.find(s => s.code === m[1]);
      if (!st) { results.push('・' + srcSheet.getName() + ' → 設定に店舗がないためスキップ'); return; }
      const dst = ss.getSheetByName(st.sheet);
      if (!dst) { results.push('・' + st.sheet + ' シートが見つかりません'); return; }

      const nRows = srcSheet.getLastRow(), nCols = Math.max(srcSheet.getLastColumn(), 24);
      const values = srcSheet.getRange(1, 1, nRows, nCols).getValues();
      const srcTitleRow = findRowInCol_(values, 4, MGMT_TITLE);           // xlsのE列「月間マネジメントシート」
      const dstTitleRow = findRowInSheet_(dst, 'E', MGMT_TITLE, 50, 200);  // AMR側の貼付エリア先頭
      if (srcTitleRow < 0 || dstTitleRow < 0) { results.push('・' + st.sheet + ' 貼付位置が特定できませんでした'); return; }

      const block = values.slice(srcTitleRow).map(row => row.map(protectText_));
      dst.getRange(dstTitleRow, 1, block.length, nCols).setValues(block);

      // 年月（xlsのB4）から対象年月を取得
      const ymCell = values.find(r => String(r[0]).indexOf('年月') === 0);
      if (ymCell && ymCell[1] instanceof Date) yymm = Utilities.formatDate(ymCell[1], 'Asia/Tokyo', 'yyMM');
      results.push('・' + st.sheet + ' に貼り付けました（' + block.length + '行）');
    });
  } finally {
    if (tempId) DriveApp.getFileById(tempId).setTrashed(true);
  }

  if (yymm) cfg.getRange(C.yymm).setValue(yymm);
  linkCoverMonth_(ss);
  cfg.getRange(C.lastImport).setValue(file.getName() + '（' + Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm') + '）');

  // ファイル名の年月と違えば注意を出す
  const fileYm = (ss.getName().match(/AMR(\d{4})/) || [])[1];
  const warn = (yymm && fileYm && yymm !== fileYm)
    ? '\n※ファイル名はAMR' + fileYm + 'ですが、取り込んだデータは' + yymm + '月分です。ファイル名を変更してください。' : '';
  return '① マネジメントシート取込: ' + file.getName() + (yymm ? '（' + yymm + '）' : '') + '\n' + results.join('\n') + warn;
}

function findLatestMgmtFile_(folderId) {
  const it = DriveApp.getFolderById(folderId).getFiles();
  let best = null;
  while (it.hasNext()) {
    const f = it.next();
    if (f.getName().indexOf(MGMT_TITLE) < 0 || f.getName().indexOf('_tmp_') === 0) continue;
    if (!best || f.getDateCreated() > best.getDateCreated()) best = f;
  }
  return best;
}

// "3707:45" や "11/2" などがシートで時刻・日付に化けないよう文字列として書き込む
function protectText_(v) {
  if (typeof v !== 'string') return v;
  if (/^-?\d+:\d{2}(:\d{2})?$/.test(v) || /^\d{1,4}[\/\-]\d{1,2}([\/\-]\d{1,4})?$/.test(v) || /^[=+]/.test(v)) return "'" + v;
  return v;
}

// ============================================================
// ② 曜日差・近隣趨勢
// ============================================================
function refreshDayDiff_() {
  const cfg = cfgSheet_();
  const yymm = String(cfg.getRange(C.yymm).getDisplayValue()).trim();
  const id = String(cfg.getRange(C.daydiffId).getValue()).trim();
  const src = SpreadsheetApp.openById(id).getSheetByName(yymm);
  if (!src) return '② 曜日差シートに「' + yymm + '」タブがまだありません。曜日差シートの更新後に再実行してください。';

  const values = src.getRange(1, 1, src.getLastRow(), 12).getValues(); // A:L
  // A列 = 店舗コード（文字列キー）、B:M = 元シートA:L
  const out = values.map(r => [r[2] === '' ? '' : String(r[2]).replace(/\.0$/, '')].concat(r));
  const ss = SpreadsheetApp.getActive();
  let dd = ss.getSheetByName(DAYDIFF_SHEET) || ss.insertSheet(DAYDIFF_SHEET);
  dd.clear();
  dd.getRange(1, 1, out.length, 1).setNumberFormat('@'); // 店舗コードを文字列キーとして保持（先に書式設定）
  dd.getRange(1, 1, out.length, out[0].length).setValues(out);
  dd.getRange(1, 14).setValue('取得元: 曜日差 ' + yymm + ' / ' + Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm'));

  // 各店の曜日差を報告
  const lines = getStores_().map(st => {
    const row = out.find(r => r[0] === st.code);
    return '・' + st.sheet + ' 曜日差 ' + (row && row[5] !== '' ? (Math.round(row[5] * 1000) / 10) + '％' : '（該当なし）');
  });
  return '② 曜日差（' + yymm + '）を更新しました\n' + lines.join('\n');
}

// ============================================================
// ③ 臨店報告書から指導内容・標準比を取込
// ============================================================
//  臨店報告書（各店1ファイル、毎月上書き）の
//   「2．前回指摘事項」… 前月の臨店で出した指導内容とその実施状況 → AMRの「M月の指導内容」
//   「3.本日指摘事項」… 今回の臨店で出した指導内容             → AMRの「M+1月の指導内容」
//  （M = AMRの対象月。臨店はM+1月に行う前提。報告書の日付がM+1月でなければ転記しない）
//   「4．前月営業結果」の平日／土日標準比 → 設定シートの標準比
const REPORT_CACHE_ = {};

function importGuidance_() {
  const cfg = cfgSheet_();
  const ss = SpreadsheetApp.getActive();
  const yymm = String(cfg.getRange(C.yymm).getDisplayValue()).trim();
  if (!/^\d{4}$/.test(yymm)) return '③ 設定シートの対象年月(YYMM)が未設定です。';
  const month = Number(yymm.slice(2)), nextMonth = month % 12 + 1;
  const logs = [];

  getStores_().forEach(st => {
    const sh = ss.getSheetByName(st.sheet);
    if (!sh) return;
    let rep;
    try { rep = loadReport_(st); } catch (e) { logs.push('・' + st.sheet + ' 臨店報告書を読めませんでした: ' + e.message); return; }
    if (!rep) { logs.push('・' + st.sheet + ' 臨店報告書が見つかりません（フォルダ内に「【店名】…臨店報告書」を置くか、設定シートF列にIDを入力）'); return; }
    if (rep.month !== nextMonth) {
      logs.push('・' + st.sheet + ' 臨店報告書の日付が' + rep.year + '/' + rep.month + '/' + rep.day + 'のため転記しませんでした（' + nextMonth + '月の臨店分に更新後、再実行してください）');
      return;
    }
    const written = writeGuidance_(sh, month, rep.prev, rep.today);
    if (!isNaN(rep.stdWeekday)) cfg.getRange(st.row, 4).setValue(rep.stdWeekday);
    if (!isNaN(rep.stdHoliday)) cfg.getRange(st.row, 5).setValue(rep.stdHoliday);
    logs.push('・' + st.sheet + ' ← ' + rep.fileName + '（' + rep.month + '/' + rep.day + '臨店）: ' + written +
      (!isNaN(rep.stdWeekday) ? '／標準比 平日' + rep.stdWeekday + '％・土日' + rep.stdHoliday + '％' : ''));
  });
  return '③ 指導内容の取込（' + month + '月・' + nextMonth + '月）\n' + logs.join('\n');
}

function loadReport_(st) {
  if (REPORT_CACHE_[st.sheet] !== undefined) return REPORT_CACHE_[st.sheet];
  let file = null;
  if (st.reportId) file = DriveApp.getFileById(st.reportId);
  else {
    const short = st.sheet.replace(/^\d+\s*/, '').replace(/AMR$/, '').trim();
    const folderId = String(cfgSheet_().getRange(C.folderId).getValue()).trim();
    const it = DriveApp.getFolderById(folderId).getFiles();
    while (it.hasNext()) {
      const f = it.next();
      const n = f.getName();
      if (n.indexOf(REPORT_TITLE) < 0 || f.getMimeType() !== MimeType.GOOGLE_SHEETS) continue;
      const m = n.match(/【([^】]+)】/);
      if (!m || (m[1].indexOf(short) < 0 && short.indexOf(m[1]) < 0)) continue;
      if (!file || f.getLastUpdated() > file.getLastUpdated()) file = f;
    }
  }
  if (!file) return (REPORT_CACHE_[st.sheet] = null);

  const book = SpreadsheetApp.openById(file.getId());
  const sheet = book.getSheets().find(x => x.getName().trim() === REPORT_TITLE);
  if (!sheet) throw new Error('「' + REPORT_TITLE + '」シートがありません');
  const v = sheet.getRange(1, 1, Math.min(sheet.getLastRow(), 60), Math.min(sheet.getLastColumn(), 81)).getValues();
  const rep = parseReport_(v);
  rep.fileName = file.getName().trim();
  if (rep.code && rep.code !== st.code) throw new Error('店舗コードが一致しません（報告書: ' + rep.code + '）');
  return (REPORT_CACHE_[st.sheet] = rep);
}

// 臨店報告書シートの値（2次元配列）から必要な項目を取り出す（テストしやすいよう独立させている）
function parseReport_(v) {
  const s = x => String(x == null ? '' : x).trim();
  const rep = { prev: [], today: [], amComment: '', stdWeekday: NaN, stdHoliday: NaN };
  // 1行目: 2026 年 12 月 5 日
  const r0 = v[0] || [];
  const before = label => { const i = r0.findIndex(x => s(x) === label); for (let j = i - 1; j >= 0; j--) if (s(r0[j]) !== '') return Number(r0[j]); return NaN; };
  rep.year = before('年'); rep.month = before('月'); rep.day = before('日');
  // 2行目: <02293>焼肉きんぐ羽根
  const codeCell = (v[1] || []).map(s).find(x => /^<\d+>/.test(x));
  rep.code = codeCell ? codeCell.match(/^<0*(\d+)>/)[1] : '';

  const items = headerRe => {
    const out = [];
    const h = v.findIndex(row => headerRe.test(s(row[0])));
    if (h < 0) return out;
    for (let r = h + 1; r <= h + 3 && r < v.length; r++) {
      const row = v[r].map(s);
      const marks = [];
      row.forEach((x, i) => { if (/^[①②③④⑤]$/.test(x)) marks.push(i); });
      if (!marks.length) continue;
      const title = row[marks[0] + 2] || '';
      const body = marks.length > 1 ? (row[marks[1] + 2] || '') : '';
      if (title) out.push({ title: title, body: body });
    }
    return out.slice(0, GUIDANCE_PER_MONTH);
  };
  rep.prev = items(/前回指摘事項/);
  rep.today = items(/本日指摘事項/);

  // 4．前月営業結果の標準比（"83.8%" または 0.838）
  const pctAfter = label => {
    for (let r = 0; r < v.length; r++) {
      const row = v[r].map(s);
      const i = row.findIndex(x => x === label);
      if (i < 0) continue;
      for (let j = i + 1; j < row.length; j++) if (row[j] !== '') {
        const raw = v[r][j];
        const n = typeof raw === 'number' ? (raw <= 3 ? raw * 100 : raw) : Number(String(raw).replace(/[%％\s]/g, ''));
        return Math.round(n * 10) / 10;
      }
    }
    return NaN;
  };
  rep.stdWeekday = pctAfter('平日標準比');
  rep.stdHoliday = pctAfter('土日標準比');

  // AMコメント（Claude方式の総評の参考）
  const a = v.findIndex(row => /AMコメント/.test(s(row[0])));
  if (a >= 0 && v[a + 1]) rep.amComment = s(v[a + 1][0]);
  return rep;
}

// AMRの「M月の指導内容」「M+1月の指導内容」欄へ書き込む
function writeGuidance_(sh, month, prevItems, todayItems) {
  const k = sh.getRange('K1:K60').getValues().map(r => String(r[0]));
  const heads = [];
  let summaryHead = k.length;
  for (let r = 0; r < k.length; r++) {
    if (/^\d+月の指導内容/.test(k[r].trim())) heads.push(r);
    if (k[r].indexOf('フランチャイジー様への報告') >= 0) { summaryHead = r; break; }
  }
  if (heads.length < 2) return '「◯月の指導内容」見出しが2つ見つからないため書き込めませんでした';

  const labels = [month + '月の指導内容', (month % 12 + 1) + '月の指導内容'];
  const lists = [prevItems, todayItems];
  const out = [];
  let carried = 0, rephrased = 0;

  // 前回指摘の実施策が空欄のとき：前月AMR（このファイルのコピー元）の同じタイトルの文を引き継ぎ、（要確認）を付ける
  //   1回目の実行 … 下段（前月の「M月の指導内容」）に前月の指導文が残っている
  //   再実行     … 上段に、前回の実行で引き継いだ（要確認）付きの文が入っている
  const norm = t => String(t).normalize('NFKC').replace(/\s/g, '');
  const findOld = (title, from, to, mustHaveMark) => {
    for (let r = from; r < to; r++) {
      const t = k[r].trim();
      if (t.indexOf('◆') !== 0) continue;
      const lines = t.split('\n');
      if (norm(lines[0].replace('◆', '')) !== norm(title)) continue;
      if (mustHaveMark && t.indexOf(NEEDS_REVIEW) < 0) continue;
      const body = lines.slice(1).join('\n').replace(NEEDS_REVIEW, '').trim();
      if (body) return body;
    }
    return '';
  };
  prevItems = prevItems.map(it => {
    if (it.body) return it;
    const body = findOld(it.title, heads[0] + 1, heads[1], true) || findOld(it.title, heads[1] + 1, summaryHead, false);
    carried++;
    return { title: it.title, body: (body || '臨店報告書に実施策の記載がありません。') + NEEDS_REVIEW };
  });
  lists[0] = prevItems;
  [0, 1].forEach(slot => {
    const h = heads[slot], end = slot === 0 ? heads[1] : summaryHead;
    // 既存の◆セルの位置を使う（なければ見出しの1行下・4行下）
    let cells = [];
    for (let r = h + 1; r < end; r++) if (k[r].trim().indexOf('◆') === 0) cells.push(r);
    [h + 1, h + 4].forEach(r => { if (cells.length < GUIDANCE_PER_MONTH && r < end && cells.indexOf(r) < 0) cells.push(r); });
    cells = cells.sort((a, b) => a - b).slice(0, GUIDANCE_PER_MONTH);
    sh.getRange('K' + (h + 1)).setValue(labels[slot]);
    cells.forEach((r, i) => {
      const it = lists[slot][i];
      let body = it ? it.body : '';
      if (body) { const b2 = businessize_(body); if (b2 !== body) { body = b2; rephrased++; } }
      sh.getRange('K' + (r + 1)).setValue(it ? '◆' + it.title + (body ? '\n' + body : '') : '');
    });
    out.push(labels[slot] + ' ' + lists[slot].length + '件');
  });
  return out.join('、') + (carried ? '（実施策が空欄の' + carried + '件は前月の文を引き継ぎ' + NEEDS_REVIEW + '）' : '') +
    (rephrased ? '（' + rephrased + '件をオーナー様向けの言い回しに自動変換）' : '');
}

// ---------- 指導内容の自動言い換え（店長様向けの臨店報告書 → オーナー様向けのAMR） ----------
// 機械的に直せる表現だけを置き換える。判断が必要なもの（「頑張って」など）は残し、⑥語調チェックで知らせる。
const ASK = 'いただきますようお願いいたします';
const REPHRASE_RULES = [
  [/お願いたします/g, 'お願いいたします'],                                  // 誤字
  [/[！!]+/g, '。'],                                                       // 感嘆符
  [/。(?=[。）\)])/g, ''],                                                  // 「。。」「。）」の重複を整理
  [/ないでください/g, 'ないようお願いいたします'],                            // 否定の依頼
  [/てあげてください/g, 'て' + ASK],                                        // 教えてあげてください → 教えていただきますよう…
  [/([てで])ください/g, '$1' + ASK],                                       // 進めてください → 進めていただきますよう…
  [/([ごお][^\s、。「」（）]{1,8}?)ください/g, '$1' + ASK],                  // ご確認ください → ご確認いただきますよう…
  [/てまいりましょう/g, 'て' + ASK],                                        // つなげてまいりましょう
  [/ていきましょう/g, 'て' + ASK],                                          // 進めていきましょう
  [/([しえけせてねめれげべ])ましょう/g, '$1て' + ASK],                        // 目指しましょう・揃えましょう（て形が確実な活用のみ）
  [/お願いします/g, 'お願いいたします'],
];

function businessize_(text) {
  let t = String(text || '');
  REPHRASE_RULES.forEach(([re, to]) => { t = t.replace(re, to); });
  return t;
}

// ============================================================
// ④ 値引表（値引実績CSV → 券種コード分類で集計）
// ============================================================
//  フォルダ内の「discounteffect_total_店名.csv」（Shift_JIS/UTF-8どちらも可）を店ごとに読み、
//  「値引き分類集計」スプレッドシートのコード分類表で分類して、AMRの値引表 M〜S列
//  （件数=値引組数 / 客数=値引客数 / 売上=売上貢献額 / 値引き額 / 値引率 / 客単価 / 組単価）へ書き込む。
//  値引不使用売上・店舗合計の行（数式）はそのまま。
function importDiscount_() {
  const cfg = cfgSheet_();
  const ss = SpreadsheetApp.getActive();
  const yymm = String(cfg.getRange(C.yymm).getDisplayValue()).trim();
  const folderId = String(cfg.getRange(C.folderId).getValue()).trim();
  let rules;
  try { rules = loadDiscountRules_(String(cfg.getRange(C.discountRuleId).getValue()).trim() || DEFAULTS.discountRuleId); }
  catch (e) { return '④ 値引き分類集計（コード分類表）を読めませんでした: ' + e.message; }

  // フォルダ内のCSVを店名ごとに（同じ店は新しいものを優先）
  const files = [];
  const it = DriveApp.getFolderById(folderId).getFiles();
  while (it.hasNext()) {
    const f = it.next(), n = f.getName();
    if (n.indexOf(DISCOUNT_FILE) !== 0 || !/\.csv$/i.test(n)) continue;
    files.push({ file: f, store: n.replace(/\.csv$/i, '').split('_').pop().trim(), t: f.getLastUpdated() });
  }
  files.sort((a, b) => b.t - a.t);

  const logs = [];
  getStores_().forEach(st => {
    const sh = ss.getSheetByName(st.sheet);
    if (!sh) return;
    const short = st.sheet.replace(/^\d+\s*/, '').replace(/AMR$/, '').trim();
    const cands = files.filter(x => x.store && (x.store.indexOf(short) >= 0 || short.indexOf(x.store) >= 0));
    if (!cands.length) { logs.push('・' + st.sheet + ' 値引実績CSVが見つかりません（ファイル名を ' + DISCOUNT_FILE + '_total_' + short + '.csv に）'); return; }
    // 対象月のデータを選ぶ（開始営業日の年月で判定）
    let rows = null, used = null;
    for (const c of cands) {
      const r = readCsv_(c.file);
      if (!yymm || csvYymm_(r) === yymm) { rows = r; used = c; break; }
    }
    if (!rows) { logs.push('・' + st.sheet + ' ' + yymm + '月分の値引実績CSVがありません（見つかったファイルは別の月です）'); return; }
    const sums = summarizeDiscount_(rows, rules);
    const written = writeDiscount_(sh, sums);
    logs.push('・' + st.sheet + ' ← ' + used.file.getName() + '：' + written);
  });
  return '④ 値引表の集計（' + yymm + '）\n' + logs.join('\n');
}

// コード分類表：2行目=分類名、3〜30行目=券種コード（列ごと）
function loadDiscountRules_(id) {
  const sh = SpreadsheetApp.openById(id).getSheetByName('コード分類表');
  if (!sh) throw new Error('「コード分類表」シートがありません');
  const v = sh.getRange(2, 1, 29, sh.getLastColumn()).getValues();
  const rules = [];
  v[0].forEach((name, j) => {
    name = String(name).trim();
    if (!name) return;
    const codes = v.slice(1).map(r => String(r[j]).trim()).filter(x => /^\d+$/.test(x));
    rules.push({ name: name, codes: codes });
  });
  return rules;
}

function readCsv_(file) {
  const blob = file.getBlob();
  let text = blob.getDataAsString('UTF-8');
  if (text.indexOf('券種コード') < 0) text = blob.getDataAsString('Shift_JIS');
  const rows = Utilities.parseCsv(text.replace(/^\uFEFF/, ''));
  const head = rows.shift().map(h => String(h).trim());
  return rows.filter(r => r.length >= head.length && String(r[0]).trim() !== '')
    .map(r => { const o = {}; head.forEach((h, i) => o[h] = r[i]); return o; });
}

function csvYymm_(rows) {
  const d = rows.length ? String(rows[0]['開始営業日'] || '') : '';
  const m = d.match(/(\d{4})[\/\-](\d{1,2})/);
  return m ? m[1].slice(2) + ('0' + m[2]).slice(-2) : '';
}

// 分類ごとに 件数(値引組数)・客数(値引客数)・売上(売上貢献額)・値引額 を合計（どの分類にもない券種は「その他」）
function summarizeDiscount_(rows, rules) {
  const n = x => Number(String(x).replace(/,/g, '')) || 0;
  const sums = {};
  rules.concat([{ name: 'その他', codes: [] }]).forEach(r => sums[r.name] = { count: 0, cust: 0, sales: 0, disc: 0 });
  rows.forEach(r => {
    const code = String(r['券種コード']).trim();
    const rule = rules.find(x => x.codes.indexOf(code) >= 0);
    const s = sums[rule ? rule.name : 'その他'];
    s.count += n(r['値引組数']); s.cust += n(r['値引客数']); s.sales += n(r['売上貢献額']); s.disc += n(r['値引額']);
  });
  return sums;
}

// AMRの【値引】表：L列の分類名で行を探し、M〜S列に書く（「SNS」↔「SNS販促」、「従食50％」↔「従食」も対応）
function writeDiscount_(sh, sums) {
  const L = sh.getRange('L40:L80').getValues().map(r => String(r[0]).trim());
  const top = L.indexOf('【値引】');
  if (top < 0) return '【値引】表が見つかりません';
  const names = Object.keys(sums);
  const done = [], unused = names.slice();
  for (let i = top + 1; i < L.length; i++) {
    const label = L[i];
    if (!label || /件数/.test(label)) continue;
    if (/値引不使用|店舗合計/.test(label)) break;
    const key = names.find(nm => label === nm) || names.find(nm => label.indexOf(nm) === 0 || nm.indexOf(label) === 0);
    if (!key) continue;
    const s = sums[key];
    sh.getRange(40 + i, 13, 1, 7).setValues([[
      s.count, s.cust, s.sales, s.disc,
      s.sales ? Math.round(s.disc / s.sales * 10000) / 10000 : 0,
      s.cust ? Math.round(s.sales / s.cust) : 0,
      s.count ? Math.round(s.sales / s.count) : 0]]);
    done.push(label);
    unused.splice(unused.indexOf(key), 1);
  }
  const lost = unused.filter(nm => sums[nm].count > 0);
  return done.length + '分類を書き込み' + (lost.length ? '（AMRの表に行がない分類: ' + lost.map(nm => nm + ' ' + sums[nm].count + '件').join('、') + '）' : '');
}

// ============================================================
// ⑤ コメント作成
// ============================================================
function generateComments_(overwrite) {
  const ss = SpreadsheetApp.getActive();
  const cfg = cfgSheet_();
  const mode = String(cfg.getRange(C.mode).getValue()).trim();
  const apiKey = PropertiesService.getScriptProperties().getProperty('ANTHROPIC_API_KEY');
  const trend = getTrend_();
  const yymm = String(cfg.getRange(C.yymm).getDisplayValue()).trim();
  const month = yymm ? Number(yymm.slice(2)) : '';
  const logs = [];

  getStores_().forEach(st => {
    const sh = ss.getSheetByName(st.sheet);
    if (!sh) return;
    const d = readMetrics_(sh, st, trend, month);
    if (!d) { logs.push('・' + st.sheet + ' 数値が読み取れませんでした'); return; }

    let c = null, how = 'ルール';
    if (mode === 'Claude' && apiKey) {
      try { const rep = loadReport_(st); d.amComment = rep ? rep.amComment : ''; } catch (e) { d.amComment = ''; }
      try { c = claudeComments_(d, apiKey, collectStyleExamples_(ss, st.sheet)); how = 'Claude'; }
      catch (e) { logs.push('  （' + st.sheet + ' Claude呼び出し失敗のためルール方式: ' + e.message + '）'); }
    }
    if (!c) c = ruleComments_(d);

    const wrote = [], warns = [];
    [['sales', d.cells.sales], ['cost', d.cells.cost], ['labor', d.cells.labor], ['summary', d.cells.summary]].forEach(([k, a1]) => {
      if (!a1) return;
      const cell = sh.getRange(a1);
      if (!overwrite && String(cell.getValue()).trim() !== '') return;
      cell.setValue(c[k]);
      wrote.push(a1);
      toneIssues_(c[k]).forEach(t => warns.push('  ⚠ ' + a1 + ' 語調: ' + t));
    });
    logs.push('・' + st.sheet + '（' + how + '）: ' + (wrote.length ? wrote.join(', ') + ' に書き込み' : '書き込みなし（記入済み）'));
    logs.push.apply(logs, warns);
  });
  return '⑤ コメント作成\n' + logs.join('\n');
}

// ---------- 数値の読み取り（ラベル検索で行ずれに対応） ----------
function readMetrics_(sh, st, trend, month) {
  const v = sh.getRange(1, 1, Math.min(sh.getLastRow(), 200), 40).getValues(); // A:AN
  const col = l => l.split('').reduce((a, ch) => a * 26 + ch.charCodeAt(0) - 64, 0) - 1;
  const at = (r, l) => (v[r] || [])[col(l)];
  const num = x => (typeof x === 'number' ? x : (x === '' || x == null ? NaN : Number(String(x).replace(/[,円％%]/g, ''))));
  const findRow = (l, label, from, to) => {
    for (let r = from || 0; r < Math.min(to || v.length, v.length); r++) if (String(at(r, l)).trim() === label) return r;
    return -1;
  };

  // 上段 A〜I（予算B / 実績D / 予算比F / 前年G / 前年比I）
  const top = label => { const r = findRow('A', label, 0, 60); return r < 0 ? null : { budget: num(at(r, 'B')), actual: num(at(r, 'D')), vsBudget: num(at(r, 'F')), ly: num(at(r, 'G')), yoy: num(at(r, 'I')) }; };
  const sales = top('売上高');
  if (!sales || isNaN(sales.actual)) return null;

  // 客数・客単価（A列「客数(人)」「値引後客単価」… C実績 / E前年 / F前年比）
  const rCust = findRow('A', '客数(人)', 50, 75), rUnit = findRow('A', '値引後客単価', 50, 75);
  const custYoy = num(at(rCust, 'F'));
  const unit = num(at(rUnit, 'C')), unitLy = num(at(rUnit, 'E'));

  // 貼付エリア（K列ラベル：M予算 N売上比 O実績 P売上比 Q予算比 R前年 S売上比 T前年比）
  const anchor = findRow('E', MGMT_TITLE, 50, 200);
  const pl = label => { const r = findRow('K', label, anchor, anchor + 70); return r < 0 ? null : { budget: num(at(r, 'M')), budgetRatio: num(at(r, 'N')), actual: num(at(r, 'O')), ratio: num(at(r, 'P')), vsBudget: num(at(r, 'Q')), ly: num(at(r, 'R')), lyRatio: num(at(r, 'S')), yoy: num(at(r, 'T')) }; };
  const storeSales = pl('店舗売上'), cost = pl('総原価'), labor = pl('人件費'), gross = pl('売上総利益'), op = pl('営業利益'), ord = pl('経常損益');

  // 販管費で予算超過が大きい科目（人件費以外）
  const rSga = findRow('K', '販・一般管理費計', anchor, anchor + 70), rOp = findRow('K', '営業利益', anchor, anchor + 70);
  const overs = [];
  const skip = ['人件費', '社員給与', '雑給与', '賞与', '賞与引当金繰入', 'その他給与', '法定福利費', '水道光熱費', 'その他経費計'];
  for (let r = rSga + 1; r > 0 && r < rOp; r++) {
    const name = String(at(r, 'K')).trim();
    if (!name || skip.indexOf(name) >= 0) continue;
    const diff = num(at(r, 'O')) - num(at(r, 'M'));
    if (diff >= 50000 && !overs.some(o => o.name === name)) overs.push({ name: name, diff: diff, vsBudget: num(at(r, 'Q')) });
  }
  overs.sort((a, b) => b.diff - a.diff);

  // フードコスト（値引前原価率・理論原価率）とロス
  const rFood = findRow('E', '値引前原価率', anchor, anchor + 70);
  const preDiscountRate = num(at(rFood + 1, 'E')), theoryRate = num(at(rFood + 1, 'F'));
  const rLoss = findRow('A', 'ロス', anchor, anchor + 70);
  const lossAmt = num(at(rLoss + 1, 'A')), lossRate = num(at(rLoss + 1, 'B'));

  // 原価率の予算差を「値引前原価率の差」と「値引の影響」に分解
  const budgetPre = cost.budget / storeSales.budget, actualPre = cost.actual / storeSales.actual;
  const costDiff = cost.ratio - cost.budgetRatio;
  const preDiff = actualPre - budgetPre;
  const discountEffect = costDiff - preDiff;

  // 時間帯別 売客前年比（L列【売客前年比】の3行下から 平日/土曜日/日曜日）
  const bands = [];
  for (let r = 0; r < v.length; r++) {
    if (String(at(r, 'L')).trim() !== '【売客前年比】') continue;
    for (let k = r + 1; k <= r + 6; k++) {
      const day = String(at(k, 'L')).trim();
      if (['平日', '土曜日', '日曜日'].indexOf(day) < 0) continue;
      const dayLabel = day.replace('曜日', '曜');
      [['M', 'N', 'ランチ'], ['O', 'P', '15～18時'], ['Q', 'R', 'ディナー']].forEach(([cc, sc, band]) => {
        const cust = num(at(k, cc)), sale = num(at(k, sc));
        if (cust > 0) bands.push({ label: dayLabel + (band === '15～18時' ? 'の' : '') + band, cust: cust, sales: sale });
      });
    }
    break;
  }

  // 曜日差・趨勢
  const dayDiff = num(at(6, 'AA'));         // AA7
  const trendNoDay = sales.yoy * 100 - (isNaN(dayDiff) ? 0 : dayDiff);

  // 指導内容（最新月の◆見出しと本文）
  const guidance = [];
  let rGuide = -1, rSummaryHead = -1;
  for (let r = 0; r < v.length; r++) {
    const t = String(at(r, 'K'));
    if (/^\d+月の指導内容/.test(t)) rGuide = r;
    if (t.indexOf('フランチャイジー様への報告') >= 0) { rSummaryHead = r; break; }
  }
  if (rGuide >= 0) for (let r = rGuide + 1; r < (rSummaryHead > 0 ? rSummaryHead : rGuide + 15); r++) {
    const t = String(at(r, 'K'));
    if (t.indexOf('◆') === 0) guidance.push({ title: t.split('\n')[0].replace('◆', '').trim(), body: t.split('\n').slice(1).join('') });
  }

  // 書き込み先セル（シートごとに行がずれるため、直前の数式（見出し文）の位置から決める）
  const kf = sh.getRange(1, col('K') + 1, Math.min(v.length, 60), 1).getFormulas().map(r => r[0]);
  const afterFormula = pats => { for (let r = 0; r < kf.length; r++) if (pats.some(pt => kf[r].indexOf(pt) >= 0)) return 'K' + (r + 2); return null; };
  const cells = {
    sales: afterFormula(['近隣趨勢', 'Z10&AA10']),   // 近隣趨勢の次の行（K8）
    cost: afterFormula(['Z17&AB17']),               // 【原価】見出しの次の行（K13）
    labor: afterFormula(['Z25&Z26']),               // 標準比見出しの次の行（K16）
    summary: null, summaryHasGreetingCell: false,
  };
  if (rSummaryHead >= 0) {
    const next = String(at(rSummaryHead + 1, 'K')).trim();
    if (next && next.length <= 20 && /お世話になっております/.test(next)) {
      cells.summary = 'K' + (rSummaryHead + 2 + 1); cells.summaryHasGreetingCell = true;
    } else cells.summary = 'K' + (rSummaryHead + 1 + 1);
  }

  return {
    store: st.sheet.replace(/^\d+\s*/, '').replace(/AMR$/, ''), month: month,
    sales: sales, storeSales: storeSales, custYoy: custYoy, unit: unit, unitDiff: unit - unitLy,
    dayDiff: dayDiff, trendNoDay: trendNoDay, fcYoy: trend.yoyFC, fcNoDay: trend.noDayFC, trend: trend,
    cost: cost, costDiff: costDiff, preDiff: preDiff, discountEffect: discountEffect,
    preDiscountRate: preDiscountRate, theoryRate: theoryRate, lossAmt: lossAmt, lossRate: lossRate,
    labor: labor, laborDiff: labor.ratio - labor.budgetRatio, stdWeekday: num(st.stdWeekday), stdHoliday: num(st.stdHoliday),
    gross: gross, op: op, ord: ord, overs: overs, bands: bands, guidance: guidance, cells: cells,
  };
}

// ---------- ルール方式 ----------
function ruleComments_(d) {
  const p = (x, n) => fmt_(x * 100, n === undefined ? 2 : n);   // 比率→％表記
  const yoy = d.sales.yoy * 100, vsB = d.sales.vsBudget * 100;
  const yoyWord = yoy >= 105 ? 'と大きく伸び' : yoy >= 100.5 ? 'と前年を上回り' : yoy >= 98 ? 'と前年並みでした' : 'と前年を下回り';

  // --- 売上高分析 ---
  let s = '売上は前年比' + p(d.sales.yoy) + '％' + yoyWord;
  s += (yoyWord.slice(-2) === 'した' ? '。客数は' : '、客数は') + p(d.custYoy) + '％';
  s += vsB >= 100 ? '、予算比' + p(d.sales.vsBudget) + '％と予算を達成しました。' : '、予算比は' + p(d.sales.vsBudget) + '％でした。';
  // 比較は同じ条件どうし（自店の曜日差抜き趨勢 vs FC既存店〔新店除く〕の曜日差抜き前年比）
  if (!isNaN(d.dayDiff) && typeof d.fcNoDay === 'number') {
    s += '曜日差を除いた趨勢は' + fmt_(d.trendNoDay, 2) + '％で、FC平均' + fmt_(d.fcNoDay, 1) + '％を' +
      (d.trendNoDay >= d.fcNoDay + 3 ? '大きく上回っています。' : d.trendNoDay >= d.fcNoDay ? '上回っています。' : '下回っています。');
  }
  if (!isNaN(d.unit)) s += '客単価は' + yen_(d.unit) + '円で、前年より' + yen_(Math.abs(d.unitDiff)) + '円' + (d.unitDiff >= 0 ? '上がりました。' : '下がりました。');
  if (d.bands.length >= 2) {
    const sorted = d.bands.slice().sort((a, b) => b.cust - a.cust);
    const best = sorted[0], worst = sorted[sorted.length - 1];
    if (best.cust >= 1 && worst.cust < 1) s += '時間帯別では' + best.label + 'が客数' + p(best.cust, 1) + '％と伸びた一方、' + worst.label + 'は' + p(worst.cust, 1) + '％と落ち込みが課題です。';
    else if (worst.cust < 1) s += '時間帯別では' + worst.label + 'が客数' + p(worst.cust, 1) + '％と最も落ち込んでおり、課題です。';
    else s += '時間帯別では' + best.label + 'が客数' + p(best.cust, 1) + '％と牽引しました。';
  }

  // --- 原価 ---
  let c = '値引後原価率は' + p(d.cost.ratio) + '％で、予算を' + p(Math.abs(d.costDiff)) + '％';
  if (d.costDiff > 0) {
    const cause = d.preDiff >= d.discountEffect ? '値引前原価率の上振れ' : '値引率の上振れ';
    c += '上回りました。' + cause + 'が主因で、';
  } else {
    c += '下回り、良好に推移しました。';
  }
  if (!isNaN(d.lossAmt)) c += (d.lossAmt >= 100000 ? 'ロスも' + yen_(d.lossAmt) + '円と10万円を超えています。' : 'ロスは' + yen_(d.lossAmt) + '円と10万円以内に収まっています。');
  else if (d.costDiff > 0) c = c.replace(/、$/, '。');

  // --- 人件費・利益 ---
  const lab = Math.abs(d.laborDiff * 100);
  const stdOver = (d.stdWeekday > 100) || (d.stdHoliday > 100);
  const stdTxt = '平日' + fmt_(d.stdWeekday, 1) + '％、休日' + fmt_(d.stdHoliday, 1) + '％';
  let l;
  // 100％を超えた方だけを「超過」として挙げる（例：平日101.4％が超過、休日は79.3％）
  const overParts = [], okParts = [];
  [['平日', d.stdWeekday], ['休日', d.stdHoliday]].forEach(([k, x]) => (x > 100 ? overParts : okParts).push(k + fmt_(x, 1) + '％'));
  const overTxt = overParts.length === 2 ? '標準比も平日' + fmt_(d.stdWeekday, 1) + '％、休日' + fmt_(d.stdHoliday, 1) + '％と超過しています。'
                                         : '標準比は' + overParts.join('') + 'が超過しています（' + okParts.join('') + '）。';
  if (d.laborDiff > 0 && !stdOver) l = '人件費は標準比' + stdTxt + 'と適正ですが、' + (vsB < 100 ? '売上未達で' : '') + '予算を' + fmt_(lab, 2) + '％上回りました。';
  else if (d.laborDiff > 0) l = '人件費は予算を' + fmt_(lab, 2) + '％上回り、' + overTxt;
  else if (stdOver) l = '人件費は予算を' + fmt_(lab, 2) + '％下回りましたが、' + overTxt.replace('標準比も', '標準比は');
  else l = '人件費は予算内に収まり、標準比も' + stdTxt + 'と適正です。';
  const opPct = d.op.vsBudget * 100;
  const opLoss = d.op.actual < 0;   // 営業赤字のときは「予算の-30％」ではなく金額で表現
  const opHead = opLoss ? '営業損益は' + yen_(Math.abs(d.op.actual)) + '円の赤字（予算は' + yen_(d.op.budget) + '円の利益）'
                        : '営業利益は予算の' + fmt_(opPct, 1) + '％';
  if (d.op.budget > 0) {
    if (opPct >= 100) l += opHead + 'と予算を達成しました。';
    else {
      const causes = [];
      if (d.gross.actual < d.gross.budget && vsB < 100) causes.push('売上未達による粗利減');
      else if (d.gross.actual < d.gross.budget) causes.push('粗利減');
      if (d.overs.length) causes.push(d.overs.slice(0, 2).map(o => o.name).join('・') + 'の超過');
      l += opHead + 'で、' + (causes.length ? causes.join('と') + 'が響きました。' : '予算に届きませんでした。');
    }
  }

  // --- 総評 ---
  const m = d.month ? d.month + '月は' : '当月は';
  let sum = '';
  sum += m + '売上が前年比' + p(d.sales.yoy) + '％、客数は' + p(d.custYoy) + '％で、予算比は' + p(d.sales.vsBudget) + '％でした。';
  if (d.op.budget > 0) sum += opHead + (opPct >= 100 ? 'と予算を上回る結果です。' : opLoss ? 'となりました。' : 'でした。');
  const good = [], bad = [];
  if (d.costDiff <= 0) good.push('原価は予算内'); else bad.push('値引後原価率が予算を' + p(d.costDiff) + '％上回った');
  if (!isNaN(d.lossAmt)) (d.lossAmt < 100000 ? good : bad).push(d.lossAmt < 100000 ? (good.length ? 'ロスも10万円以内' : 'ロスは10万円以内') : 'ロスが10万円を超えた');
  if (good.length) sum += good.join('、') + 'と、守りは固められています。';
  if (bad.length) sum += bad.join('ことや、') + '点は改善が必要です。';
  if (d.guidance.length) {
    sum += '\n課題は' + d.guidance.map(g => '「' + g.title + '」').join('') + 'です。指導内容のとおり、' +
      (d.month ? (d.month % 12 + 1) + '月も' : '') + '店舗全体で継続して取り組んでいただくようお願いいたします。';
  } else {
    sum += '\n引き続き、課題の改善に向けた取り組みをお願いいたします。';
  }
  const summary = d.cells.summaryHasGreetingCell ? sum : 'いつもお世話になっております。\n' + sum;

  return { sales: s, cost: c, labor: l, summary: summary };
}

// ---------- Claude方式 ----------
function collectStyleExamples_(ss, exceptSheet) {
  // 他店の既存コメントを文体見本として渡す（最大2店）
  const ex = [];
  getStores_().forEach(st => {
    if (ex.length >= 2 || st.sheet === exceptSheet) return;
    const sh = ss.getSheetByName(st.sheet);
    if (!sh) return;
    const k = sh.getRange('K1:K40').getValues().map(r => String(r[0])).filter(t => t.length > 40 && !/^(◆|【|売上予算比|値引前客単価|\s)/.test(t));
    if (k.length) ex.push(st.sheet + ':\n' + k.join('\n---\n'));
  });
  return ex.join('\n\n');
}

function claudeComments_(d, apiKey, examples) {
  const facts = JSON.stringify({
    店舗: d.store, 月: d.month,
    売上前年比: pct_(d.sales.yoy), 売上予算比: pct_(d.sales.vsBudget), 客数前年比: pct_(d.custYoy),
    曜日差: d.dayDiff, 曜日差抜き趨勢: round_(d.trendNoDay, 2), FC既存店前年比_新店除く: d.fcYoy, FC既存店曜日差抜き前年比_新店除く: d.fcNoDay,
    値引後客単価: Math.round(d.unit), 客単価前年差: Math.round(d.unitDiff),
    時間帯別客数売上前年比: d.bands.map(b => ({ 区分: b.label, 客数: pct_(b.cust), 売上: pct_(b.sales) })),
    値引後原価率: pct_(d.cost.ratio), 原価率予算差: pct_(d.costDiff), うち値引前原価率の差: pct_(d.preDiff), うち値引影響: pct_(d.discountEffect),
    値引前原価率: pct_(d.preDiscountRate), 理論原価率: pct_(d.theoryRate), ロス額: d.lossAmt, ロス率: pct_(d.lossRate),
    人件費売上比予算差: pct_(d.laborDiff), 標準比平日: d.stdWeekday, 標準比休日: d.stdHoliday,
    営業利益予算比: pct_(d.op.vsBudget), 粗利予算差額: Math.round(d.gross.actual - d.gross.budget),
    予算超過の販管費科目: d.overs.slice(0, 3).map(o => ({ 科目: o.name, 超過額: Math.round(o.diff) })),
    経常損益: Math.round(d.ord.actual), 今月の指導内容: d.guidance, 臨店報告書のAMコメント: d.amComment || '',
  });
  const prompt =
    'あなたは焼肉きんぐのエリアマネージャーです。フランチャイジー様（オーナー）向け月次AMR資料のコメントを作成してください。\n' +
    '# ルール\n' +
    '- 丁寧語（〜おります／〜お願いいたします）。事実はデータどおり。データから断定できない原因は書かない。\n' +
    '- 原価率の予算差は「値引前原価率の差」と「値引の影響」の大きい方を主因として書く。ロスは10万円が基準（超えたら高額、以下は良好）。\n' +
    '- 人件費は売上比の予算差（+は超過）と標準比（平日/休日、100%超は過剰）で評価。売上未達による比率超過は区別する。\n' +
    '- 営業利益の予算差は、粗利差（売上未達）と販管費の超過科目に分解する。\n' +
    '- 時間帯別は前年割れ・前年超えの帯を具体的な％で書き、課題の曜日・時間帯を特定する。趨勢の比較は「自店の曜日差抜き趨勢」と「FC既存店曜日差抜き前年比」で行う。\n' +
    '- 文字数: sales 190字以内、cost 60字前後、labor 70字前後、summary 250字前後で2段落（結果→課題→お願い事項）。\n' +
    '- summary は「いつもお世話になっております。」で始め、今月の指導内容と矛盾させない。NPSの数値は使わない。\n' +
    '- オーナー様向けのビジネス文書とする。「〜しましょう」「〜てまいりましょう」などの呼びかけ・勧誘、「〜してください」の命令形、「！」は使わず、「〜いただきますようお願い申し上げます」「〜をお願いいたします」で結ぶ。尊敬語と謙譲語を混ぜない（×健闘されております）。\n' +
    '- 5店舗で同じ文型にならないよう、良い点から入る／課題から入る／逆接で組み立てるなど構成を変える。\n' +
    '# 数値データ\n' + facts + '\n' +
    (examples ? '# 文体見本（他店の既存コメント。長さと言い回しを合わせる）\n' + examples + '\n' : '');

  const body = {
    model: 'claude-opus-5-5',
    max_tokens: 8000,
    output_config: {
      effort: 'low', // 応答を速くするため（Apps Scriptの通信タイムアウト対策）
      format: {
        type: 'json_schema',
        schema: {
          type: 'object',
          properties: { sales: { type: 'string' }, cost: { type: 'string' }, labor: { type: 'string' }, summary: { type: 'string' } },
          required: ['sales', 'cost', 'labor', 'summary'],
          additionalProperties: false,
        },
      },
    },
    fallbacks: 'default', // 安全判定で断られた場合はサーバー側で別モデルに自動切替
    messages: [{ role: 'user', content: prompt }],
  };
  const res = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
    method: 'post',
    contentType: 'application/json',
    headers: {
      'x-api-key': apiKey,
      'anthropic-version': '2026-10-21',
      'anthropic-beta': 'server-side-fallback-2026-07-01',
    },
    payload: JSON.stringify(body),
    muteHttpExceptions: true,
  });
  if (res.getResponseCode() !== 200) throw new Error('HTTP ' + res.getResponseCode() + ' ' + res.getContentText().slice(0, 200));
  const json = JSON.parse(res.getContentText());
  if (json.stop_reason === 'refusal') throw new Error('refusal');
  const text = (json.content || []).filter(b => b.type === 'text').map(b => b.text).join('');
  const out = JSON.parse(text);
  if (d.cells.summaryHasGreetingCell) out.summary = out.summary.replace(/^(いつも)?お世話になっております。\n?/, '');
  return out;
}

// ============================================================
// ⑥ 語調チェック（オーナー様向けのビジネス文書になっているか）
// ============================================================
// 呼びかけ・勧誘・命令・くだけた表現・敬語の混在を検出する（自動では直さず、場所と言い換え例を知らせる）
const TONE_RULES = [
  { re: /ましょう/, hint: '「〜しましょう」は呼びかけ → 「〜いただきますようお願い申し上げます」' },
  { re: /しよう|いこう|やろう|頑張ろう|がんばろう/, hint: '勧誘の口語 → 「〜をお願いいたします」' },
  { re: /(して|って|て|で)ください/, hint: '命令形 → 「〜いただきますようお願いいたします」' },
  { re: /頑張って|がんばって/, hint: '励ましの口語 → 「お取り組みいただきますよう」' },
  { re: /[！!]/, hint: '「！」はビジネス文書では使わない' },
  { re: /(よね|ですね|ますね|ね。|よ。)/, hint: '話し言葉の語尾 → 「です」「ます」で言い切る' },
  { re: /され(ており|ておりま)/, hint: '尊敬語と謙譲語の混在 → 「されています」' },
  { re: /お願いたします|お願い致しす|いたしまます/, hint: '誤字 → 「お願いいたします」' },
  { re: /お願いします/, hint: '「お願いします」→ よりていねいな「お願いいたします」' },
  { re: /(すごく|とても良かった|やばい|めっちゃ|ちゃんと|しっかりめ)/, hint: 'くだけた表現 → 「大変」「確実に」など' },
];

function toneIssues_(text) {
  const t = String(text || '');
  const out = [];
  TONE_RULES.forEach(r => {
    const m = t.match(r.re);
    if (m) {
      const i = m.index;
      out.push('…' + t.slice(Math.max(0, i - 12), i + m[0].length + 4).replace(/\n/g, ' ') + '…  ' + r.hint);
    }
  });
  return out;
}

// 各AMRシートのK列のコメント欄（売上・原価・人件費・総評。手直しやチャットで仕上げた文も対象）を点検する。
// 「◆」で始まる指導内容（臨店報告書からの転記）も、オーナー様向け資料に載るので点検する。
function checkTone_() {
  const ss = SpreadsheetApp.getActive();
  const logs = [];
  getStores_().forEach(st => {
    const sh = ss.getSheetByName(st.sheet);
    if (!sh) return;
    const vals = sh.getRange('K1:K60').getValues();
    vals.forEach((r, i) => {
      const t = String(r[0]);
      const isGuidance = /^◆/.test(t);   // 指導内容（臨店報告書からの転記）もオーナー様の目に触れるので対象
      if (!isGuidance && (t.length < 20 || /^(【|\s)/.test(t))) return;
      toneIssues_(t).forEach(x => logs.push('・' + st.sheet + ' K' + (i + 1) + (isGuidance ? '（指導内容）' : '') + ': ' + x));
    });
  });
  const note = logs.some(l => l.indexOf('（指導内容）') >= 0)
    ? '\n\n※（指導内容）は臨店報告書からの転記です。報告書側を直すと、来月以降の転記にも反映されます。' : '';
  return '⑥ 語調チェック\n' + (logs.length ? logs.join('\n') + note : '問題は見つかりませんでした（呼びかけ・命令形・口語・敬語の混在なし）。');
}

// ============================================================
// ユーティリティ
// ============================================================
function fmt_(x, digits) {
  if (x === '' || x == null || isNaN(x)) return '-';
  return String(Number(Number(x).toFixed(digits)));
}
function yen_(x) { return Math.round(x).toLocaleString('ja-JP'); }
function pct_(x) { return isNaN(x) ? null : round_(x * 100, 2); }
function round_(x, n) { return isNaN(x) ? null : Math.round(x * Math.pow(10, n)) / Math.pow(10, n); }

function findRowInCol_(values, colIdx, text) {
  for (let r = 0; r < values.length; r++) if (String(values[r][colIdx]).trim() === text) return r;
  return -1;
}
function findRowInSheet_(sh, colLetter, text, from, to) {
  const vals = sh.getRange(colLetter + from + ':' + colLetter + to).getValues();
  for (let i = 0; i < vals.length; i++) if (String(vals[i][0]).trim() === text) return from + i;
  return -1;
}
