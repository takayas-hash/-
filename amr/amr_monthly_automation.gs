/**
 * AMR（オーナー向け業績発表資料）月次自動化スクリプト
 *
 * できること
 *  ① 月間マネジメントシート（Driveフォルダの最新xls）を各店AMRシートの貼付エリアへ自動貼り付け
 *  ② 曜日差スプレッドシートから「曜日差」「近隣店舗の前年比」を取り込み、数式で自動反映
 *  ③ 数式の入っていないコメント欄（売上高分析 / 原価 / 人件費・利益 / 総評）を自動作成
 *     - ルール方式（APIキー不要・無料）
 *     - Claude方式（Script Properties に ANTHROPIC_API_KEY を登録した場合。失敗時はルール方式に自動切替）
 *
 * 初回のみ: メニュー「AMR自動化 → 0. 初期設定（設定シート作成・数式付け替え）」
 * 毎月:     メニュー「AMR自動化 → 月次一括更新（①→②→③）」
 *
 * 必要なサービス: Apps Scriptエディタ左の「サービス」から「Drive API」を追加（xls→スプレッドシート変換に使用）
 */

// ============================================================
// 定数
// ============================================================
const CFG_SHEET = 'AMR設定';
const DAYDIFF_SHEET = '_曜日差';   // 曜日差シートの当月分を値で保存する作業シート
const MGMT_TITLE = '月間マネジメントシート';

// 初期設定で書き込む既定値（今のAMR2610の内容から転記）
const DEFAULTS = {
  daydiffSpreadsheetId: '1sMU47rPKyaOK4HpFczWZXboncwTWq1SYzlIyYKp0ya8',
  folderId: '1-4Qb9bLUTo3tMmKrAp_v5cqGvi5-nBHg',
  stores: [
    // [AMRシート名, 店舗コード, 近隣店舗コード, 標準比平日, 標準比休日]
    ['2002 鴨田AMR',   '2002', '2118,2161,2071,2097,2236,2280', 98.9, 100.5],
    ['2036 春日井AMR', '2036', '2082,2180,2225,2339,2357',      107.8, 96.3],
    ['2293 羽根AMR',   '2293', '2118,2161,2071,2097,2236,2280', 95.5, 94.4],
    ['2329 犬山AMR',   '2329', '2082,2180,2083,2126',           105.1, 104.3],
    ['2365 江南AMR',   '2365', '2082,2337,2083,2126',           97.1, 95.1],
  ],
};

// 設定シートのセル位置
const C = {
  yymm: 'B3',
  daydiffId: 'B4',
  folderId: 'B5',
  mode: 'B6',
  lastImport: 'B7',
  trendBudget: 'B11', // B11:D11 既存店予算比 全体/直営/FC
  trendYoY: 'B12',    // B12:D12 既存店前年比 全体/直営/FC
  storeHeaderRow: 16,
  storeFirstRow: 17,
};

// ============================================================
// メニュー
// ============================================================
function onOpen() {
  SpreadsheetApp.getUi().createMenu('AMR自動化')
    .addItem('月次一括更新（①→②→③）', 'runMonthlyAll')
    .addSeparator()
    .addItem('① マネジメントシート取込（最新xls）', 'importManagementSheet')
    .addItem('② 曜日差・近隣趨勢を更新', 'refreshDayDiff')
    .addItem('③ コメント作成（空欄のみ）', 'generateCommentsBlankOnly')
    .addItem('③ コメント作成（上書き）', 'generateCommentsOverwrite')
    .addSeparator()
    .addItem('0. 初期設定（設定シート作成・数式付け替え）', 'setupAMR')
    .addItem('Claude APIキーを設定', 'setApiKey')
    .addToUi();
}

function runMonthlyAll() {
  const ui = SpreadsheetApp.getUi();
  const r = ui.alert('月次一括更新',
    '最新の月間マネジメントシートを貼り付け、曜日差を更新し、コメント欄（売上・原価・人件費・総評）を上書きで作成します。\n' +
    '※前月ファイルの場合は先にファイルをコピーしてから実行してください。続けますか？',
    ui.ButtonSet.OK_CANCEL);
  if (r !== ui.Button.OK) return;
  const log = [];
  log.push(importManagementSheet_(true));
  log.push(refreshDayDiff_());
  SpreadsheetApp.flush();
  log.push(generateComments_(true));
  ui.alert('完了', log.join('\n\n'), ui.ButtonSet.OK);
}

function importManagementSheet() { SpreadsheetApp.getUi().alert(importManagementSheet_(false)); }
function refreshDayDiff() { SpreadsheetApp.getUi().alert(refreshDayDiff_()); }
function generateCommentsBlankOnly() { SpreadsheetApp.getUi().alert(generateComments_(false)); }
function generateCommentsOverwrite() {
  const ui = SpreadsheetApp.getUi();
  if (ui.alert('確認', '全店のコメント欄を上書きします。よろしいですか？', ui.ButtonSet.OK_CANCEL) !== ui.Button.OK) return;
  ui.alert(generateComments_(true));
}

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
    cfg.getRange('A9').setValue('【きんぐ全体趨勢】（全店共通・毎月入力）').setFontWeight('bold');
    cfg.getRange('A10:D13').setValues([
      ['', '全体', '直営', 'FC'],
      ['既存店予算比(%)', 102.5, 102.1, 103.2],
      ['既存店前年比(%)', 102.3, 101.9, 103.1],
      ['(参考)曜日差シートの前年比(%)', '', '', ''],
    ]);
    cfg.getRange('B13:D13').setFormulas([[
      '=IFERROR(ROUND(VLOOKUP("業態",\'' + DAYDIFF_SHEET + '\'!$D:$H,5,0)*100,1),"")',
      '=IFERROR(ROUND(VLOOKUP("直営",\'' + DAYDIFF_SHEET + '\'!$D:$H,5,0)*100,1),"")',
      '=IFERROR(ROUND(VLOOKUP("FC",\'' + DAYDIFF_SHEET + '\'!$D:$H,5,0)*100,1),"")',
    ]]);
    cfg.getRange('A13:D13').setFontColor('#888888');
    cfg.getRange(C.storeHeaderRow, 1, 1, 5).setValues([[
      'AMRシート名', '店舗コード', '近隣店舗コード（カンマ区切り）', '標準比 平日(%)', '標準比 休日(%)']]).setFontWeight('bold').setBackground('#eeeeee');
    cfg.getRange(C.storeFirstRow, 1, DEFAULTS.stores.length, 5).setValues(DEFAULTS.stores);
    cfg.getRange(C.storeFirstRow, 2, DEFAULTS.stores.length, 2).setNumberFormat('@');
    cfg.getRange('G3').setValue('毎月の手入力は「全体趨勢」と「標準比」だけです。それ以外はメニューから自動更新されます。').setFontColor('#c00000');
    cfg.setColumnWidth(1, 230); cfg.setColumnWidth(3, 260);
  }
  if (!ss.getSheetByName(DAYDIFF_SHEET)) {
    const s = ss.insertSheet(DAYDIFF_SHEET);
    s.getRange('A1').setValue('（②曜日差更新で自動作成されます）');
    s.hideSheet();
  }

  // 各AMRシートの数式を付け替え
  const done = [];
  getStores_().forEach((st, i) => {
    const sh = ss.getSheetByName(st.sheet);
    if (!sh) return;
    const row = C.storeFirstRow + i;
    const cfgRef = "'" + CFG_SHEET + "'!";
    // 曜日差（%）… 曜日差シートE列
    sh.getRange('AA7').setFormula(
      '=IFERROR(ROUND(VLOOKUP(TO_TEXT(' + cfgRef + '$B$' + row + '),\'' + DAYDIFF_SHEET + '\'!$A:$H,6,0)*100,1),"")');
    // 曜日差抜き趨勢（旧数式は AH5-AA7 のまま利用）
    // 全体趨勢
    sh.getRange('K6').setFormula(
      '="【きんぐ全体趨勢】　既存店予算比 "&TEXT(' + cfgRef + '$B$11,"0.0")&"％  直営 "&TEXT(' + cfgRef + '$C$11,"0.0")&"％　FC "&TEXT(' + cfgRef + '$D$11,"0.0")' +
      '&"％　既存店前年比 "&TEXT(' + cfgRef + '$B$12,"0.0")&"％  直営 "&TEXT(' + cfgRef + '$C$12,"0.0")&"％　FC "&TEXT(' + cfgRef + '$D$12,"0.0")&"％"');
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
  SpreadsheetApp.getUi().alert('初期設定が完了しました。\n数式を付け替えたシート: ' + done.join('、') +
    '\n\n次に「② 曜日差・近隣趨勢を更新」を実行してください。');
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
  if (!s) return DEFAULTS.stores.map(r => ({ sheet: r[0], code: String(r[1]), neighbors: r[2], stdWeekday: r[3], stdHoliday: r[4] }));
  const last = s.getLastRow();
  if (last < C.storeFirstRow) return [];
  return s.getRange(C.storeFirstRow, 1, last - C.storeFirstRow + 1, 5).getValues()
    .filter(r => r[0] && r[1])
    .map(r => ({ sheet: String(r[0]), code: String(r[1]).replace(/^0+/, ''), neighbors: String(r[2]), stdWeekday: r[3], stdHoliday: r[4] }));
}

function getTrend_() {
  const s = cfgSheet_();
  const b = s.getRange('B11:D12').getValues();
  return { budgetAll: b[0][0], budgetDirect: b[0][1], budgetFC: b[0][2], yoyAll: b[1][0], yoyDirect: b[1][1], yoyFC: b[1][2] };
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
// ③ コメント作成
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
      try { c = claudeComments_(d, apiKey, collectStyleExamples_(ss, st.sheet)); how = 'Claude'; }
      catch (e) { logs.push('  （' + st.sheet + ' Claude呼び出し失敗のためルール方式: ' + e.message + '）'); }
    }
    if (!c) c = ruleComments_(d);

    const wrote = [];
    [['sales', d.cells.sales], ['cost', d.cells.cost], ['labor', d.cells.labor], ['summary', d.cells.summary]].forEach(([k, a1]) => {
      if (!a1) return;
      const cell = sh.getRange(a1);
      if (!overwrite && String(cell.getValue()).trim() !== '') return;
      cell.setValue(c[k]);
      wrote.push(a1);
    });
    logs.push('・' + st.sheet + '（' + how + '）: ' + (wrote.length ? wrote.join(', ') + ' に書き込み' : '書き込みなし（記入済み）'));
  });
  return '③ コメント作成\n' + logs.join('\n');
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
    dayDiff: dayDiff, trendNoDay: trendNoDay, fcYoy: trend.yoyFC, trend: trend,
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
  if (!isNaN(d.dayDiff) && d.fcYoy) {
    s += '曜日差を除いた趨勢は' + fmt_(d.trendNoDay, 2) + '％で、FC平均' + fmt_(d.fcYoy, 1) + '％を' +
      (d.trendNoDay >= d.fcYoy + 3 ? '大きく上回っています。' : d.trendNoDay >= d.fcYoy ? '上回っています。' : '下回っています。');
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
  if (d.laborDiff > 0 && !stdOver) l = '人件費は標準比' + stdTxt + 'と適正ですが、' + (vsB < 100 ? '売上未達で' : '') + '予算を' + fmt_(lab, 2) + '％上回りました。';
  else if (d.laborDiff > 0) l = '人件費は予算を' + fmt_(lab, 2) + '％上回り、標準比も' + stdTxt + 'と超過しています。';
  else if (stdOver) l = '人件費は予算を' + fmt_(lab, 2) + '％下回りましたが、標準比は' + stdTxt + 'と超過しています。';
  else l = '人件費は予算内に収まり、標準比も' + stdTxt + 'と適正です。';
  const opPct = d.op.vsBudget * 100;
  if (d.op.budget > 0) {
    if (opPct >= 100) l += '営業利益は予算の' + fmt_(opPct, 1) + '％と予算を達成しました。';
    else {
      const causes = [];
      if (d.gross.actual < d.gross.budget && vsB < 100) causes.push('売上未達による粗利減');
      else if (d.gross.actual < d.gross.budget) causes.push('粗利減');
      if (d.overs.length) causes.push(d.overs.slice(0, 2).map(o => o.name).join('・') + 'の超過');
      l += '営業利益は予算の' + fmt_(opPct, 1) + '％で、' + (causes.length ? causes.join('と') + 'が響きました。' : '予算に届きませんでした。');
    }
  }

  // --- 総評 ---
  const m = d.month ? d.month + '月は' : '当月は';
  let sum = '';
  sum += m + '売上が前年比' + p(d.sales.yoy) + '％、客数は' + p(d.custYoy) + '％で、予算比は' + p(d.sales.vsBudget) + '％でした。';
  if (d.op.budget > 0) sum += '営業利益は予算の' + fmt_(opPct, 1) + '％' + (opPct >= 100 ? 'と予算を上回る結果です。' : 'でした。');
  const good = [], bad = [];
  if (d.costDiff <= 0) good.push('原価は予算内'); else bad.push('値引後原価率が予算を' + p(d.costDiff) + '％上回った');
  if (!isNaN(d.lossAmt)) (d.lossAmt < 100000 ? good : bad).push(d.lossAmt < 100000 ? (good.length ? 'ロスも10万円以内' : 'ロスは10万円以内') : 'ロスが10万円を超えた');
  if (good.length) sum += good.join('、') + 'と、守りは固められています。';
  if (bad.length) sum += bad.join('ことや、') + '点は改善が必要です。';
  if (d.guidance.length) {
    sum += '\n課題は、' + d.guidance.map(g => g.title).join('と') + 'です。指導内容のとおり、' +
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
    曜日差: d.dayDiff, 曜日差抜き趨勢: round_(d.trendNoDay, 2), FC既存店前年比: d.fcYoy,
    値引後客単価: Math.round(d.unit), 客単価前年差: Math.round(d.unitDiff),
    時間帯別客数売上前年比: d.bands.map(b => ({ 区分: b.label, 客数: pct_(b.cust), 売上: pct_(b.sales) })),
    値引後原価率: pct_(d.cost.ratio), 原価率予算差: pct_(d.costDiff), うち値引前原価率の差: pct_(d.preDiff), うち値引影響: pct_(d.discountEffect),
    値引前原価率: pct_(d.preDiscountRate), 理論原価率: pct_(d.theoryRate), ロス額: d.lossAmt, ロス率: pct_(d.lossRate),
    人件費売上比予算差: pct_(d.laborDiff), 標準比平日: d.stdWeekday, 標準比休日: d.stdHoliday,
    営業利益予算比: pct_(d.op.vsBudget), 粗利予算差額: Math.round(d.gross.actual - d.gross.budget),
    予算超過の販管費科目: d.overs.slice(0, 3).map(o => ({ 科目: o.name, 超過額: Math.round(o.diff) })),
    経常損益: Math.round(d.ord.actual), 今月の指導内容: d.guidance,
  });
  const prompt =
    'あなたは焼肉きんぐのエリアマネージャーです。フランチャイジー様（オーナー）向け月次AMR資料のコメントを作成してください。\n' +
    '# ルール\n' +
    '- 丁寧語（〜おります／〜お願いいたします）。事実はデータどおり。データから断定できない原因は書かない。\n' +
    '- 原価率の予算差は「値引前原価率の差」と「値引の影響」の大きい方を主因として書く。ロスは10万円が基準（超えたら高額、以下は良好）。\n' +
    '- 人件費は売上比の予算差（+は超過）と標準比（平日/休日、100%超は過剰）で評価。売上未達による比率超過は区別する。\n' +
    '- 営業利益の予算差は、粗利差（売上未達）と販管費の超過科目に分解する。\n' +
    '- 時間帯別は前年割れ・前年超えの帯を具体的な％で書き、課題の曜日・時間帯を特定する。比較はFC既存店前年比。\n' +
    '- 文字数: sales 190字以内、cost 60字前後、labor 70字前後、summary 250字前後で2段落（結果→課題→お願い事項）。\n' +
    '- summary は「いつもお世話になっております。」で始め、今月の指導内容と矛盾させない。NPSの数値は使わない。\n' +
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
