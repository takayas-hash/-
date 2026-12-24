/**
 * 予算差異アナライザー（Apps Script ウェブアプリ）
 *
 * 「予算差異アナライザー」フォルダ（マイドライブ・共有ドライブどちらでも可）の下に、
 *   「共通」フォルダ                      … 時給データ・標準比マスタ（見込君）・店舗情報
 *   ブロックのフォルダ（例：西一ブロック）
 *     └ エリアのフォルダ（例：髙谷エリア） … 売上集計表・タイムカード・勤務スケジュールなど
 * を置く（ブロックを作らず、ルートの直下にエリアのフォルダを置いてもよい）。
 * ウェブアプリは「アクセスしているユーザー」として動くため、各自がドライブで見られるフォルダのデータだけが表示される。
 * ルートを全員に共有しなくてよいように、フォルダの一覧（ブロック・エリアのID）はスクリプト プロパティに覚えておき、
 * 各自は一覧のうち自分が開けるエリアだけを使う。一覧はルートを開ける人（管理者）がウェブアプリを開くたびに更新される。
 *
 * 初回だけ：プロジェクトの設定 → スクリプト プロパティ に
 *   ROOT_FOLDER_ID ＝ 「予算差異アナライザー」フォルダのID（URLの folders/ の後ろ）
 * を登録する。
 */
const COMMON_NAME = '共通';
const BLOCK_COMMON_RE = /共通$/;                  // ブロックのフォルダの中の「西一ブロック共通」など：ブロック全体のファイルを入れると、担当AMごとに各エリアへ振り分ける
const SKIP_NAMES = ['過去', '保管', 'old'];       // この名前のフォルダは読まない
const HISTORY_NAME = '履歴データ';                // エリアのフォルダの中に作る、採用・定着の履歴（月ごとの小さなJSON）
const MAX_FILES_PER_FOLDER = 100;               // 1つのフォルダで読む件数（更新日時の新しい順）。使わなくなった古いファイルは開いたときに「過去」へ移す
const FLYER_DIR_RE = /^チラシ/;                   // チラシの発注資料を入れるサブフォルダ（「チラシ」「チラシ発注」など）。100件の枠とは別に読む
const MAX_FLYER_FILES = 600, FLYER_DAYS = 430;   // チラシのフォルダで読む件数と期間（更新日時が新しい順・14か月）
const APP_VERSION = '07a6a60';                       // 版（build.py が書き込む。index.html と同じなら正しく貼り替えられている）
const TREE_KEY = 'folder_tree';                // フォルダの一覧（ブロック・エリア・共通のID）

function doGet() {
  // 最初の承認で一部の権限（ドライブなど）のチェックを外していたら、開いたときにもう一度承認画面を出す
  if (ScriptApp.requireAllScopes) ScriptApp.requireAllScopes(ScriptApp.AuthMode.FULL);
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('予算差異アナライザー')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT);
}

function rootFolder_() {
  const id = PropertiesService.getScriptProperties().getProperty('ROOT_FOLDER_ID');
  if (!id) throw new Error('スクリプト プロパティ ROOT_FOLDER_ID が未設定です（設定手順 SETUP.md を参照）');
  return DriveApp.getFolderById(id);
}

/**
 * ルートの下のフォルダの一覧。直下のフォルダのうち、中に（過去・履歴データ・チラシ以外の）フォルダがあるものはブロック、ないものはエリア
 */
function buildTree_(root) {
  // 「チラシ発注書入れ」などのチラシのフォルダはエリアの中の置き場所なので、ブロック・エリアの判定に数えない
  const skip = n => n === COMMON_NAME || n === HISTORY_NAME || SKIP_NAMES.indexOf(n) >= 0 || FLYER_DIR_RE.test(n);
  const tree = { common: null, areas: [], blocks: {}, at: new Date().toISOString() };
  const it = root.getFolders();
  while (it.hasNext()) {
    const f = it.next(), name = f.getName();
    if (name === COMMON_NAME) { tree.common = f.getId(); continue; }
    if (skip(name)) continue;
    const subs = []; const si = f.getFolders();
    while (si.hasNext()) { const g = si.next(), gn = g.getName(); if (skip(gn)) continue;
      if (BLOCK_COMMON_RE.test(gn)) { tree.blocks[name] = { common: g.getId(), commonName: gn }; continue; } // 「西一ブロック共通」：エリアではなく、ブロック全体のファイルの置き場所
      subs.push(g); }
    if (subs.length) subs.forEach(g => tree.areas.push({ id: g.getId(), name: g.getName(), block: name }));
    else tree.areas.push({ id: f.getId(), name: name, block: '' });
  }
  tree.areas.sort((x, y) => (x.block + '\u0000' + x.name).localeCompare(y.block + '\u0000' + y.name, 'ja'));
  return tree;
}
/** フォルダの一覧：ルートを開ける人はその場で作り直して覚える。開けない人は覚えてある一覧を使う */
function folderTree_() {
  const props = PropertiesService.getScriptProperties();
  try {
    const tree = buildTree_(rootFolder_());
    props.setProperty(TREE_KEY, JSON.stringify(tree));
    return tree;
  } catch (e) {
    const saved = props.getProperty(TREE_KEY);
    if (saved) return JSON.parse(saved);
    throw new Error('フォルダの一覧がまだありません。管理者（ルートのフォルダを開ける人）が一度ウェブアプリを開くか、エディタで refreshFolders を実行してください');
  }
}
/** エディタで実行：フォルダの一覧を作り直す（ブロック・エリアのフォルダを足したり名前を変えたりしたとき） */
function refreshFolders() {
  const t = buildTree_(rootFolder_());
  PropertiesService.getScriptProperties().setProperty(TREE_KEY, JSON.stringify(t));
  Logger.log('フォルダの一覧を更新しました：共通 ' + (t.common ? 'あり' : 'なし') + '、エリア ' + t.areas.length + '件\n' + t.areas.map(a => (a.block ? a.block + ' / ' : '') + a.name).join('\n')
    + '\nブロック共通：' + (Object.keys(t.blocks || {}).map(b => b + ' / ' + t.blocks[b].commonName).join('、') || 'なし'));
}
/** 診断用：この人がドライブ自体を使えるか（マイドライブを開けるか）。使えなければその理由 */
function driveOk_() { try { DriveApp.getRootFolder().getName(); return true; } catch (e) { return String(e && e.message || e); } }
const canOpen_ = id => { try { return DriveApp.getFolderById(id).getName() != null; } catch (e) { return false; } };

/** 画面の初期表示に使う：見られるエリアのフォルダ（ブロックつき）、共通フォルダ、店舗設定 */
function getConfig() {
  let tree, user = '';
  try { user = Session.getActiveUser().getEmail(); } catch (e) { /* 取得できなくても続ける */ }
  try { tree = folderTree_(); } catch (e) { return { areas: [], error: e.message, user: user, diag: { user: user, total: 0 }, stdSettings: getStdSettings_(), actions: getActions_(), version: APP_VERSION }; }
  const me = String(user).toLowerCase();
  const areas = [], errs = [];
  tree.areas.forEach(a => {
    let f; try { f = DriveApp.getFolderById(a.id); f.getName(); } catch (e) { errs.push(a.name + '：' + (e && e.message || e)); return; } // 開けないエリアは出さない（理由は診断用に控える）
    // 自分が直接「編集者」になっているエリア＝自分のエリア（最初に選ぶ）
    let mine = false;
    if (me) { try { mine = f.getEditors().some(u => String(u.getEmail()).toLowerCase() === me) || String(f.getOwner() && f.getOwner().getEmail()).toLowerCase() === me; } catch (e) { /* 取れないときは false */ } }
    areas.push({ id: a.id, name: a.name, block: a.block || '', mine: mine });
  });
  const common = tree.common && canOpen_(tree.common) ? tree.common : null;
  // FC_SHARE：閲覧者として開けるエリアでは、共有するFC企業の店だけを出す（マスタを読めなければ、そのエリアは出さない）
  const sc = areaScope_(areas);
  if (sc.failed) for (let i = areas.length - 1; i >= 0; i--) if (sc.limited.indexOf(areas[i].id) >= 0) areas.splice(i, 1);
  areas.forEach(a => { if (sc.limited.indexOf(a.id) >= 0) a.only = sc.share; });
  const pc = plCodes_(areas);
  if (pc.codes && sc.hide.length) pc.codes = pc.codes.filter(c => sc.hide.indexOf(c) < 0);
  return { areas: areas, common: common, user: user, plCodes: pc.codes, plAll: pc.all, plErr: pc.err, hide: sc.failed ? [] : sc.hide, fcShare: sc.fc, scopeErr: sc.err, diag: { user: user, total: tree.areas.length, names: areas.length ? [] : tree.areas.map(a => a.name), errs: areas.length ? [] : errs.slice(0, 3), drive: areas.length ? true : driveOk_() }, stdSettings: getStdSettings_(), actions: getActions_(), version: APP_VERSION, perfAreas: perfAreas_(), chatAreas: Object.keys(chatHooks_()) };
}

/**
 * 損益を見せてよい店の店舗コード：この人が開けるエリア（＝担当のエリア）の店。出来事表のマスタの「担当AM」でエリアの店を決める。
 * 損益のフォルダが会社全体に共有されていても、画面にはこの店だけを出す。
 * 損益のフォルダの持ち主・直接の編集者は全部見てよい（all: true。マスタを読めなくても消えない）。
 * それ以外の人でマスタを読めないときは codes: null（何も出さない。理由は err で画面に出す）
 */
function plCodes_(areas) {
  if (plFolderEditor_()) return { codes: null, all: true, err: '' };
  const cache = CacheService.getUserCache(), ck = 'plcodes_v2_' + areas.map(a => a.id).sort().join(',').slice(0, 200);
  const hit = cache.get(ck); if (hit) return JSON.parse(hit);
  const codes = [], errs = [];
  areas.forEach(a => { try { managerList_(String(a.name).replace(/エリア$/, '')).forEach(r => { if (codes.indexOf(r.code) < 0) codes.push(r.code); }); } catch (e) { errs.push(a.name + '：' + (e && e.message || e)); } });
  if (errs.length && !codes.length) return { codes: null, all: false, err: errs.slice(0, 3).join('／') };
  const out = { codes: codes, all: false, err: errs.slice(0, 3).join('／') }; if (!errs.length) cache.put(ck, JSON.stringify(out), 1800); return out;
}
/** 共有するFC企業：スクリプト プロパティ FC_SHARE（カンマ区切りの経営企業名。例：本久）。「株式会社」などはあってもなくてもよい */
function fcShare_() { return String(PropertiesService.getScriptProperties().getProperty('FC_SHARE') || '').split(/[,、]/).map(x => x.trim()).filter(Boolean); }
const CO_NZ = t => MGR_NZ(t).replace(/^(株式会社|有限会社|合同会社)|(株式会社|有限会社|合同会社)$/g, '');
/**
 * エリアごとに見せる店。FC_SHARE が空なら何もしない（今までどおり）。
 * 自分が編集者のエリアを1つ以上持つ人（AM）が、閲覧者として開けるエリアは「共有するFC企業の店だけ」にする：
 *   limited＝そのエリアのID、hide＝隠す店舗コード（そのエリアの、共有する企業以外の店。開店状態は問わない）
 * fc＝{ 企業名: { codes, areas } }（開けるエリアにある、共有する企業の店とエリア。画面の「○○（FC）」の選択肢に使う）
 * 店長など、編集者のエリアを持たない人は絞らない。マスタを読めないときは failed（閲覧者のエリアは出さない）
 */
function areaScope_(areas) {
  const share = fcShare_(), out = { share: share, limited: [], hide: [], fc: {}, err: '', failed: false };
  if (!share.length) return out;
  const hasMine = areas.some(a => a.mine);
  out.limited = hasMine ? areas.filter(a => !a.mine).map(a => a.id) : [];
  const cache = CacheService.getUserCache(), ck = 'scope_v1_' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, JSON.stringify([share, areas.map(a => [a.id, a.name, !!a.mine])])));
  const hit = cache.get(ck); if (hit) return Object.assign(out, JSON.parse(hit));
  const keys = share.map(CO_NZ);
  let rows; try { rows = masterStores_(); } catch (e) { out.failed = out.limited.length > 0; out.err = '共有するFC企業の店を決められませんでした（' + (e && e.message || e) + '）'; return out; }
  areas.forEach(a => {
    const am = String(a.name).replace(/エリア$/, ''), lim = out.limited.indexOf(a.id) >= 0;
    rows.filter(r => amIs_(r, am)).forEach(r => {
      const i = keys.indexOf(CO_NZ(r.co));
      if (i < 0) { if (lim && out.hide.indexOf(r.code) < 0) out.hide.push(r.code); return; }
      const f = (out.fc[share[i]] = out.fc[share[i]] || { codes: [], areas: [] });
      if (f.codes.indexOf(r.code) < 0) f.codes.push(r.code);
      if (f.areas.indexOf(a.id) < 0) f.areas.push(a.id);
    });
  });
  try { cache.put(ck, JSON.stringify({ hide: out.hide, fc: out.fc }), 1800); } catch (e) { /* 大きすぎ */ }
  return out;
}
/** この人が損益のフォルダ（どれか）の持ち主か、直接「編集者」に入っているか */
function plFolderEditor_() {
  let me = ''; try { me = String(Session.getActiveUser().getEmail() || '').toLowerCase(); } catch (e) { return false; }
  if (!me) return false;
  return plFolderIds_().some(id => { try { const f = DriveApp.getFolderById(id), o = f.getOwner();
    return (o && String(o.getEmail()).toLowerCase() === me) || f.getEditors().some(u => String(u.getEmail()).toLowerCase() === me); } catch (e) { return false; } });
}
/** エディタで実行：自分のアカウントで、損益に出す店（エリアごとの店の数）を確かめる */
function checkPlCodes() {
  Logger.log('共有するFC企業（FC_SHARE）：' + (fcShare_().join('・') || 'なし'));
  Logger.log('損益フォルダの持ち主・編集者：' + (plFolderEditor_() ? 'はい（全部の店を表示）' : 'いいえ（担当エリアの店だけ表示）'));
  folderTree_().areas.forEach(a => { const am = String(a.name).replace(/エリア$/, '');
    try { const l = managerList_(am), sh = fcShare_().map(CO_NZ), fc = l.filter(r => sh.indexOf(CO_NZ(r.co)) >= 0);
      Logger.log(a.name + '：' + l.length + '店 ' + l.map(r => r.code + r.store).join('・') + (sh.length ? '　共有するFC企業の店 ' + fc.length + '店' + (fc.length ? '（' + fc.map(r => r.code + r.store).join('・') + '）' : '') : '')); } catch (e) { Logger.log(a.name + '：エラー ' + (e && e.message || e)); } });
}
/** エリアのフォルダ（複数可）と共通フォルダのファイル一覧。新しい順 */
function listFiles(areaIds) {
  const tree = folderTree_();
  const folders = (areaIds || []).map(id => DriveApp.getFolderById(id));
  if (tree.common && canOpen_(tree.common)) folders.push(DriveApp.getFolderById(tree.common));
  const out = [];
  // 一番上の「共通」に置いた全店の売上集計表などは、ブロック共通と同じく、選んだエリアの担当AMの店ごとに画面側で振り分ける（店ごとのデータでないファイルはそのまま使う）
  let rootSplit = null;
  const rootBase = () => { if (!rootSplit) { const sp = areaSplit_(tree.areas); /* 全エリア分（画面は開いたエリアだけ分析に使い、ほかのエリアの分は読み取り結果として置く） */ rootSplit = { block: COMMON_NAME, split: sp.split, splitErr: sp.err }; } return rootSplit; };
  folders.forEach(folder => {
    const files = [];
    const it = folder.getFiles();
    while (it.hasNext()) {
      const f = it.next(), name = f.getName(), mime = f.getMimeType();
      if (/^~\$/.test(name)) continue; // Excelの一時ファイル
      if (!/\.(csv|txt|xlsx|xlsm|xls)$/i.test(name) && mime !== MimeType.GOOGLE_SHEETS) continue;
      files.push({ id: f.getId(), name: name, folder: folder.getName(), folderId: folder.getId(), common: folder.getId() === tree.common, updated: f.getLastUpdated().getTime(), size: f.getSize() });
    }
    files.sort((a, b) => b.updated - a.updated);
    files.slice(0, MAX_FILES_PER_FOLDER).forEach(x => out.push(x.common ? Object.assign(x, rootBase()) : x));
    flyerFiles_(folder, { folderId: folder.getId(), common: folder.getId() === tree.common }).forEach(x => out.push(x));
  });
  // ブロック共通のフォルダ（「西一ブロック共通」）：選んだエリアのブロックのもの。中のファイルは画面側で、担当AM（出来事表のマスタ）ごとに各エリアへ振り分ける
  blockFiles_(tree, areaIds || []).forEach(x => out.push(x));
  // 満卓率の共有スプレッドシート（毎週更新）。見られない人は飛ばす
  mantakuIds_().forEach(id => {
    try { const f = DriveApp.getFileById(id); out.push({ id: id, name: f.getName(), folder: '満卓率', folderId: id, common: true, updated: f.getLastUpdated().getTime(), size: f.getSize() }); } catch (e) { /* 見られない */ }
  });
  // 損益（部門別推移表）のフォルダ：新しい20ファイルまで（全店1ファイルでも店舗ごとのファイルでもよい。同じ店は実績が新しいものを使う）。見られない人は飛ばす
  plFolderIds_().forEach(id => {
    let folder; try { folder = DriveApp.getFolderById(id); folder.getName(); } catch (e) { return; }
    const files = [], it = folder.getFiles();
    while (it.hasNext()) {
      const f = it.next(), name = f.getName(), mime = f.getMimeType();
      if (/^~\$/.test(name) || (!/\.(xlsx|xlsm|xls)$/i.test(name) && mime !== MimeType.GOOGLE_SHEETS)) continue;
      files.push({ id: f.getId(), name: name, folder: folder.getName(), folderId: id, common: true, updated: f.getLastUpdated().getTime(), size: f.getSize() });
    }
    files.sort((a, b) => b.updated - a.updated).slice(0, 20).forEach(x => out.push(x));
  });
  // 元帳（経理の素データ。期のフォルダ「58期」の中に月のフォルダ「202611」。毎月8日ごろ増える）。見られない人は飛ばす
  try { ledgerFiles_().forEach(x => out.push(x)); } catch (e) { /* 見られない */ }
  return out;
}

/**
 * 元帳のファイル一覧（新しい月から LEDGER_MONTHS か月分。既定 6）。
 * スクリプト プロパティ：LEDGER_ROOT_ID＝「元帳」フォルダ（中の「58期」「59期」…のうち新しい2期を見る）、
 * LEDGER_FOLDER_ID＝期のフォルダ（カンマ区切りで複数可。元帳フォルダを開けない人はこちらを使う）、
 * LEDGER_NAMES＝読むファイル名（先頭の「11月」と拡張子を除いた名前。カンマ区切り。既定「焼肉店舗元帳」）
 * 一覧は30分覚えておく（毎回フォルダをたどると遅い）
 */
const LEDGER_ROOT_DEFAULT = '187ruRG53XrXo-HnY3I2jb4XXDe5ccb_E';
const LEDGER_FOLDER_DEFAULT = '1KCGJyFPaFx61Dl2VmpbgFSqm344rPld8'; // 58期
function ledgerFiles_() {
  const P = PropertiesService.getScriptProperties(), cache = CacheService.getUserCache(), ck = 'ledger_list_v1';
  const hit = cache.get(ck); if (hit) return JSON.parse(hit);
  const nfkc = x => String(x).normalize('NFKC');
  const names = String(P.getProperty('LEDGER_NAMES') || '焼肉店舗元帳').split(',').map(x => nfkc(x.trim())).filter(Boolean);
  const nMonths = Math.max(1, Math.min(24, Number(P.getProperty('LEDGER_MONTHS')) || 6));
  // 期のフォルダ：元帳フォルダから新しい2期。開けなければ決めてある期のフォルダ
  let periods = [];
  try {
    const it = DriveApp.getFolderById(P.getProperty('LEDGER_ROOT_ID') || LEDGER_ROOT_DEFAULT).getFolders(), ps = [];
    while (it.hasNext()) { const f = it.next(), m = nfkc(f.getName()).match(/(\d+)\s*期/); if (m) ps.push({ n: Number(m[1]), f: f }); }
    periods = ps.sort((a, b) => b.n - a.n).slice(0, 2).map(x => x.f);
  } catch (e) { /* 元帳フォルダは見られない */ }
  if (!periods.length) String(P.getProperty('LEDGER_FOLDER_ID') || LEDGER_FOLDER_DEFAULT).split(',').map(x => x.trim()).filter(Boolean)
    .forEach(id => { try { const f = DriveApp.getFolderById(id); f.getName(); periods.push(f); } catch (e) { /* 見られない */ } });
  // 月のフォルダ（「202611」「2026年11月」）
  const months = [];
  periods.forEach(pf => { const it = pf.getFolders(); while (it.hasNext()) { const f = it.next(), n = nfkc(f.getName()), m = n.match(/^(\d{4})(\d{2})$/) || n.match(/(\d{4})\s*年\s*(\d{1,2})\s*月/);
    if (m) months.push({ ym: m[1] + ('0' + m[2]).slice(-2), f: f }); } });
  months.sort((a, b) => a.ym < b.ym ? 1 : -1);
  const out = [], seen = {};
  months.forEach(mo => { if (seen[mo.ym] || Object.keys(seen).length >= nMonths) return; seen[mo.ym] = 1;
    const it = mo.f.getFiles();
    while (it.hasNext()) { const f = it.next(), name = f.getName(), base = nfkc(name).replace(/\.(xlsx|xlsm|xls)$/i, '').replace(/^\d{1,2}月/, '').trim();
      if (/^~\$/.test(name) || !/\.(xlsx|xlsm|xls)$/i.test(name) || names.indexOf(base) < 0) continue;
      out.push({ id: f.getId(), name: name, folder: '元帳/' + mo.f.getName(), folderId: mo.f.getId(), common: true, updated: f.getLastUpdated().getTime(), size: f.getSize() }); } });
  try { cache.put(ck, JSON.stringify(out), 1800); } catch (e) { /* 大きすぎ */ }
  return out;
}

/**
 * ブロック共通のフォルダのファイル。各ファイルに split＝{ エリアのフォルダID: [店舗コード] }（選んだエリアのうち、そのブロックのもの）をつける。
 * エリアの店＝出来事表のマスタの「担当AM」がエリア名（「金エリア」→金）と同じ店。マスタを読めないときは split: null と splitErr
 */
/** エリアごとの店舗コード（出来事表・店舗マスタの担当AM）：{ split: {エリアのID: [店舗コード]}, err } */
function areaSplit_(areas) {
  try { const rows = masterStores_(), split = {}; areas.forEach(a => { const am = String(a.name).replace(/エリア$/, ''); split[a.id] = rows.filter(r => amIs_(r, am)).map(r => r.code); }); return { split: split, err: '' }; }
  catch (e) { return { split: null, err: String(e && e.message || e) }; }
}
function blockFiles_(tree, areaIds) {
  const blocks = tree.blocks || {}, out = [];
  const want = {}; areaIds.forEach(id => { const a = tree.areas.find(x => x.id === id); if (a && a.block && blocks[a.block]) (want[a.block] = want[a.block] || []).push(a); });
  Object.keys(want).forEach(b => {
    let folder; try { folder = DriveApp.getFolderById(blocks[b].common); folder.getName(); } catch (e) { return; } // 見られない人は飛ばす
    const sp = areaSplit_(want[b]), split = sp.split, err = sp.err;
    const files = [], it = folder.getFiles();
    while (it.hasNext()) {
      const f = it.next(), name = f.getName(), mime = f.getMimeType();
      if (/^~\$/.test(name)) continue;
      if (!/\.(csv|txt|xlsx|xlsm|xls)$/i.test(name) && mime !== MimeType.GOOGLE_SHEETS) continue;
      files.push({ id: f.getId(), name: name, folder: folder.getName(), folderId: folder.getId(), common: false, block: b, split: split, splitErr: err, updated: f.getLastUpdated().getTime(), size: f.getSize() });
    }
    files.sort((x, y) => y.updated - x.updated).slice(0, MAX_FILES_PER_FOLDER).forEach(x => out.push(x));
    flyerFiles_(folder, { folderId: folder.getId(), common: false, block: b, split: split, splitErr: err }).forEach(x => out.push(x));
  });
  return out;
}
/**
 * エリア・ブロック共通のフォルダの中の「チラシ」サブフォルダ（その下のフォルダも1段まで）にある発注資料。
 * 店ごと・媒体ごとに1ファイルで数が多いので、売上集計表などの100件の枠とは別に読む。base は各ファイルに付ける情報（folderId・block など）
 */
function flyerFiles_(folder, base) {
  const out = [], lim = Date.now() - FLYER_DAYS * 864e5;
  const walk = (fo, depth) => {
    const it = fo.getFiles();
    while (it.hasNext()) { const f = it.next(), name = f.getName(), t = f.getLastUpdated().getTime();
      // CSV をドライブに入れると Google スプレッドシートに変換されることがあるので、それも読む
      if (/^~\$/.test(name) || t < lim || (!/\.(csv|txt|xlsx)$/i.test(name) && f.getMimeType() !== MimeType.GOOGLE_SHEETS)) continue;
      out.push(Object.assign({}, base, { id: f.getId(), name: name, folder: fo.getName(), updated: t, size: f.getSize(), flyer: true })); }
    if (depth < 1) { const sub = fo.getFolders(); while (sub.hasNext()) walk(sub.next(), depth + 1); }
  };
  try { const it = folder.getFolders(); while (it.hasNext()) { const fo = it.next(); if (FLYER_DIR_RE.test(fo.getName())) walk(fo, 0); } } catch (e) { /* 見られないフォルダは飛ばす */ }
  return out.sort((a, b) => b.updated - a.updated).slice(0, MAX_FLYER_FILES);
}
/** 満卓率の共有スプレッドシート。スクリプト プロパティ MANTAKU_ID（カンマ区切りで複数可）。未設定なら【焼肉事業部】満卓率共有 */
const MANTAKU_DEFAULT = '1mJU5889emL7vJp1T3obwQupWZzN2tewgGaNL85henmk';
function mantakuIds_() {
  const v = PropertiesService.getScriptProperties().getProperty('MANTAKU_ID');
  return String(v == null ? MANTAKU_DEFAULT : v).split(',').map(x => x.trim()).filter(Boolean);
}
/** 損益フォルダ。スクリプト プロパティ PL_FOLDER_ID（カンマ区切りで複数可）。未設定なら髙谷エリアの損益フォルダ */
const PL_FOLDER_DEFAULT = '1nO9ZuJcdIC7KSLES0pHB-Po8QmugOGqq';
function plFolderIds_() {
  const v = PropertiesService.getScriptProperties().getProperty('PL_FOLDER_ID');
  return String(v == null ? PL_FOLDER_DEFAULT : v).split(',').map(x => x.trim()).filter(Boolean);
}

/**
 * 使わなくなったファイル（同じ月・同じ種類で、新しいファイルがあるもの）を「エリア/過去/YYYY-MM/置き換え済み」へ移す。
 * ウェブアプリが読み込んだあとに呼ぶ。エリアの編集者のときだけ移せる（ほかの人はエラーになり、何もしない）。
 * 安全のため、そのエリアのフォルダの直下にあるファイルだけを移す
 */
function archiveFiles(areaId, ids) {
  const tree = folderTree_();
  if (!tree.areas.some(a => a.id === areaId)) throw new Error('エリアのフォルダではありません');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const area = DriveApp.getFolderById(areaId); let moved = 0;
    (ids || []).slice(0, 200).forEach(id => {
      let f; try { f = DriveApp.getFileById(id); } catch (e) { return; }
      const ps = f.getParents(); let inArea = false; while (ps.hasNext()) if (ps.next().getId() === areaId) inArea = true;
      if (!inArea) return; // すでに移した・別の場所のファイル
      const ym = Utilities.formatDate(f.getLastUpdated(), 'Asia/Tokyo', 'yyyy-MM');
      const get = (parent, name) => { const it = parent.getFoldersByName(name); return it.hasNext() ? it.next() : parent.createFolder(name); };
      f.moveTo(get(get(get(area, ARCHIVE_NAME), ym), '置き換え済み')); moved++;
    });
    // 開いたAMが持ち主の、古い「置き換え済み」をゴミ箱へ（毎月の自動整理では、持ち主でないと消せないため）。6時間に1回まで
    const cache = CacheService.getUserCache(), ck = 'clean_' + areaId;
    if (!cache.get(ck)) { try { cleanupReplaced_(area, false); } catch (e) { /* 消せなくても続ける */ } cache.put(ck, '1', 21600); }
    return moved;
  } finally { lock.releaseLock(); }
}

/** ファイルの中身（base64）。Googleスプレッドシートは .xlsx に変換して返す */
function getFile(id, gz) {
  // ドライブの「サービス エラー」は一時的なことが多いので、少し待って2回まで取り直す
  for (let t = 0; ; t++) { try { return getFile_(id, gz); } catch (e) { if (t >= 2) throw e; Utilities.sleep(1000 * (t + 1)); } }
}
/** gz＝true なら 1MB 以上のファイルを gzip 圧縮して返す（全店の CSV は 1/5〜1/10 になり、受け渡しが速くなる。画面側で戻す） */
function getFile_(id, gz) {
  const f = DriveApp.getFileById(id);
  let name = f.getName(), blob;
  if (f.getMimeType() === MimeType.GOOGLE_SHEETS) {
    const url = 'https://docs.google.com/spreadsheets/d/' + id + '/export?format=xlsx';
    blob = UrlFetchApp.fetch(url, { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() } }).getBlob();
    if (!/\.xlsx$/i.test(name)) name += '.xlsx';
  } else {
    blob = f.getBlob();
  }
  const bytes = blob.getBytes();
  // xlsx はもともと圧縮されているので、CSV・テキストだけ圧縮する
  if (gz && bytes.length >= 1e6 && /\.(csv|txt)$/i.test(name)) return { name: name, gz: true, b64: Utilities.base64Encode(Utilities.gzip(Utilities.newBlob(bytes)).getBytes()) };
  return { name: name, b64: Utilities.base64Encode(bytes) };
}

/* ===== 訪問資料の総評：手で直したアクションポイント（企業×月ごと。全員で共有） ===== */
function getActions_() {
  const all = PropertiesService.getScriptProperties().getProperties(), out = {};
  Object.keys(all).forEach(k => { if (k.indexOf('act_') === 0) { try { out[k.slice(4)] = JSON.parse(all[k]); } catch (e) { /* 壊れた値は無視 */ } } });
  return out;
}
/** key＝「企業名|月」。lines＝文の配列（null で自動の下書きに戻す） */
function saveAction(key, lines) {
  key = String(key || '');
  if (!key || key.length > 200) throw new Error('キーが不正です');
  const props = PropertiesService.getScriptProperties();
  if (!lines) { props.deleteProperty('act_' + key); return true; }
  const keep = (lines || []).map(t => String(t).slice(0, 400)).filter(t => t.trim()).slice(0, 10);
  props.setProperty('act_' + key, JSON.stringify({ lines: keep, by: Session.getActiveUser().getEmail() || '', at: new Date().toISOString() }));
  return true;
}

/* ===== 標準比の店舗設定（ランチ営業・T8台数など）。全員で共有する ===== */
function getStdSettings_() {
  const all = PropertiesService.getScriptProperties().getProperties(), out = {};
  Object.keys(all).forEach(k => { if (k.indexOf('std_') === 0) { try { out[k.slice(4)] = JSON.parse(all[k]); } catch (e) { /* 壊れた値は無視 */ } } });
  return out;
}
function saveStdSetting(code, v) {
  if (!/^[0-9A-Za-z]+$/.test(String(code))) throw new Error('店舗コードが不正です');
  const keep = {};
  ['tables', 't8', 'hoursWd', 'hoursHd'].forEach(k => { if (v[k] !== '' && v[k] != null && isFinite(+v[k])) keep[k] = +v[k]; });
  ['lunchWd', 'lunchHd', 'auto'].forEach(k => { keep[k] = !!v[k]; });
  keep.by = Session.getActiveUser().getEmail() || '';
  keep.at = new Date().toISOString();
  PropertiesService.getScriptProperties().setProperty('std_' + code, JSON.stringify(keep));
  return true;
}

/* ===== 採用・定着の履歴（タイムカード・時給データを月ごとにまとめたもの） ===== */
/** エリアの「履歴データ」フォルダにある JSON を返す（kind: tc＝タイムカード、wage＝時給データ、nps＝NPS） */
function getHistory(areaIds) {
  const out = { tc: [], wage: [], nps: [] };
  (areaIds || []).forEach(id => {
    // 「履歴データ」が2つ以上できてしまっていても、すべて読む
    const it = DriveApp.getFolderById(id).getFoldersByName(HISTORY_NAME);
    while (it.hasNext()) {
    const files = it.next().getFiles();
    while (files.hasNext()) {
      const f = files.next(), m = f.getName().match(/^(tc|wage|nps)_(\d{4}-\d{2})\.json$/);
      if (!m) continue;
      try { const x = JSON.parse(f.getBlob().getDataAsString('UTF-8')); x.area = id; out[m[1]].push(JSON.stringify(x)); } catch (e) { /* 壊れたファイルは無視 */ }
    }
    }
  });
  return out;
}
/** 履歴を保存（同じ月は上書き）。エリアのフォルダの編集権限がない人は保存できない（表示はできる） */
function saveHistory(areaId, kind, ym, json) {
  if (!/^(tc|wage|nps)$/.test(kind) || !/^\d{4}-\d{2}$/.test(ym)) throw new Error('保存する内容が不正です');
  // 同時に保存すると「履歴データ」が2つできることがあるので、1人ずつ順番に保存する
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const area = DriveApp.getFolderById(areaId);
    const it = area.getFoldersByName(HISTORY_NAME);
    const folder = it.hasNext() ? it.next() : area.createFolder(HISTORY_NAME);
    const name = kind + '_' + ym + '.json';
    // 同じ名前のファイルは、ほかの「履歴データ」にあるものも含めて上書き（なければ1つ目に作る）
    let done = false; const all = area.getFoldersByName(HISTORY_NAME);
    while (all.hasNext()) { const fo = all.next(), old = fo.getFilesByName(name); while (old.hasNext()) { old.next().setContent(json); done = true; } }
    if (!done) folder.createFile(name, json, MimeType.PLAIN_TEXT);
  } finally { lock.releaseLock(); }
  return true;
}

/* ===== 初期設定・確認（エディタで1回だけ実行する） ===== */
// 作るブロックとエリアのフォルダ名（必要に応じて書き換えてから setupFolders を実行）。
// '' に書いたエリアはブロックに入れず、ルートの直下（「共通」と同じ階層）に作る
//   西山エリア（東一）・陳エリア（西二）は、それぞれのブロックを作るまでルートの直下に置く。
//   ブロックを作るときは '東一ブロック': ['西山エリア'] のように移して setupFolders を実行すると、中身ごとブロックの下へ移る
const BLOCK_FOLDERS = {
  '西一ブロック': ['河野エリア', '金エリア', '松山エリア', '菅エリア', '名越エリア', '髙谷エリア'],
  '': ['西山エリア', '陳エリア'],
};

/**
 * ROOT_FOLDER_ID のフォルダの下に「共通」と、ブロック／エリアのフォルダを作る（すでにあるものは作らない）。
 * ルートの直下にあるエリアのフォルダは、同じ名前のエリアがブロックの下に指定されていれば、そのブロックへ移す（中身ごと）
 */
function setupFolders() {
  const root = rootFolder_();
  const get = (parent, name) => { const i = parent.getFoldersByName(name); if (i.hasNext()) { Logger.log('あり：' + name); return i.next(); } Logger.log('作成：' + name); return parent.createFolder(name); };
  get(root, COMMON_NAME);
  Object.keys(BLOCK_FOLDERS).forEach(block => {
    const parent = block ? get(root, block) : root;
    BLOCK_FOLDERS[block].forEach(area => {
      if (block) { const old = root.getFoldersByName(area); if (old.hasNext() && !parent.getFoldersByName(area).hasNext()) { old.next().moveTo(parent); Logger.log('移動：' + area + ' → ' + block); return; } }
      get(parent, area);
    });
  });
  refreshFolders();
  Logger.log('完了。エリアのフォルダはAMに「編集者」、ブロックのフォルダはブロック長に「閲覧者」で共有してください（ルートは共有しなくてよい）。「共通」は社内全員を閲覧者にしてよい（時給データは全社に配布済みの資料）。');
}

/** 設定の確認：フォルダが見えるか、各フォルダのファイル数、店舗設定の数をログに出す */
function checkSetup() {
  let root;
  try { root = rootFolder_(); } catch (e) { Logger.log('NG：' + e.message); return; }
  Logger.log('OK：ルートフォルダ「' + root.getName() + '」');
  refreshFolders();
  const cfg = getConfig();
  Logger.log('実行ユーザー：' + (cfg.user || '（取得できません）'));
  Logger.log('共通フォルダ：' + (cfg.common ? 'あり' : 'なし（「共通」という名前のフォルダを作ってください）'));
  if (!cfg.areas.length) Logger.log('NG：エリアのフォルダがありません');
  cfg.areas.forEach(a => {
    const files = listFiles([a.id]).filter(f => !f.common);
    Logger.log((a.block ? a.block + ' / ' : '') + 'エリア「' + a.name + '」：ファイル ' + files.length + '件' + (files.length ? '（' + files.slice(0, 5).map(f => f.name).join('、') + (files.length > 5 ? ' ほか' : '') + '）' : ''));
  });
  const common = cfg.common ? listFiles([]).filter(f => f.common) : [];
  Logger.log('共通のファイル：' + common.length + '件' + (common.length ? '（' + common.map(f => f.name).join('、') + '）' : ''));
  Logger.log('標準比の店舗設定：' + Object.keys(cfg.stdSettings).length + '店');
}

/** CHAT_WEBHOOK_URL（従来の1つだけの送り先）を使うエリア。スクリプト プロパティ PERF_AREAS（既定は髙谷エリア）。業績速報のページ自体は全エリアに出る */
function perfAreas_() { const v = PropertiesService.getScriptProperties().getProperty('PERF_AREAS'); return v ? v.split(/[,、\s]+/).filter(Boolean) : ['髙谷エリア']; }

/* ===== 業績速報を Google Chat へ：PDFをドライブに保存し、Chat には要約とリンクを送る ===== */
// Webhook のURLは鍵と同じ扱い。コードには書かず、スクリプト プロパティ CHAT_WEBHOOK_URL に入れる
// PDFの置き場所：スクリプト プロパティ PERF_FOLDER_ID（なければ「共通/業績速報」）。AMがファイルを置けるよう、編集者で共有しておく
const PERF_FOLDER_NAME = '業績速報';
function perfFolder_() {
  const id = PropertiesService.getScriptProperties().getProperty('PERF_FOLDER_ID');
  if (id) return DriveApp.getFolderById(id);
  const common = commonFolder_(), it = common.getFoldersByName(PERF_FOLDER_NAME);
  if (it.hasNext()) return it.next();
  try { return common.createFolder(PERF_FOLDER_NAME); } catch (e) { throw new Error('「共通/' + PERF_FOLDER_NAME + '」フォルダがなく、作る権限もありません。管理者が setupPerfFolder を実行してください'); }
}
/** 管理者がエディタで1回実行：「共通/業績速報」を作る（AMを編集者で共有してください） */
function setupPerfFolder() { const f = perfFolder_(); Logger.log('業績速報のフォルダ：' + f.getUrl() + '　AMを「編集者」で共有してください（PDFを保存するため）'); }
/** PDF（base64）を保存し、Webhook に要約とリンクを送る。戻り値はPDFのURL */
/**
 * エリアごとの Chat の送り先：{ エリア名: Webhook のURL }。画面にはエリア名だけ渡し、URLは渡さない
 *  - スクリプト プロパティ「CHAT_WEBHOOK_エリア名」（例：CHAT_WEBHOOK_名越エリア）
 *  - 従来の CHAT_WEBHOOK_URL は PERF_AREAS のエリア（既定は髙谷エリア）の送り先
 */
function chatHooks_() {
  const all = PropertiesService.getScriptProperties().getProperties(), out = {};
  if (all.CHAT_WEBHOOK_URL) perfAreas_().forEach(a => { out[a] = all.CHAT_WEBHOOK_URL; });
  Object.keys(all).forEach(k => { const m = k.match(/^CHAT_WEBHOOK_(.+)$/); if (m && m[1] !== 'URL' && all[k]) out[m[1].trim()] = all[k]; });
  return out;
}
/** 送るエリアのフォルダを、送る人が開けるか（同じ名前のフォルダがあるときだけ確かめる） */
function canUseArea_(area) {
  let tree; try { tree = folderTree_(); } catch (e) { return true; }
  const fs = tree.areas.filter(a => a.name === area);
  return !fs.length || fs.some(a => canOpen_(a.id));
}
function postPerfToChat(b64, fileName, text, area) {
  area = String(area || '').trim();
  const url = chatHooks_()[area];
  if (!url) throw new Error('「' + area + '」は Google Chat の送り先が登録されていません（スクリプト プロパティ CHAT_WEBHOOK_' + area + '。設定手順 SETUP.md の 3.7）');
  if (!canUseArea_(area)) throw new Error('「' + area + '」のフォルダを開く権限がないため送れません');
  if (!/^https:\/\/chat\.googleapis\.com\//.test(url)) throw new Error('CHAT_WEBHOOK_URL が Google Chat のURLではありません');
  fileName = String(fileName || '業績速報.pdf').replace(/[\\/:*?"<>|]/g, '_').slice(0, 120);
  const folder = perfFolder_();
  let file;
  try {
    const old = folder.getFilesByName(fileName); while (old.hasNext()) old.next().setTrashed(true); // 同じ日を送り直したら差し替え
    file = folder.createFile(Utilities.newBlob(Utilities.base64Decode(b64), 'application/pdf', fileName));
  } catch (e) {
    throw new Error('PDFを「共通/' + PERF_FOLDER_NAME + '」フォルダに保存できませんでした（このフォルダの編集者になっていません）。管理者に、このフォルダの「編集者」に追加してもらってください。詳しく：' + e.message);
  }
  const msg = { text: String(text || '').slice(0, 3500) + '\n<' + file.getUrl() + '|📄 ' + fileName + ' を開く>' };
  const res = UrlFetchApp.fetch(url, { method: 'post', contentType: 'application/json; charset=UTF-8', payload: JSON.stringify(msg), muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) throw new Error('Google Chat に送れませんでした（' + res.getResponseCode() + '）：' + res.getContentText().slice(0, 200));
  return file.getUrl();
}

/* ===== 自動コピー（NPS・時給データ）：元のフォルダの最新のファイルを「共通」へ。毎朝7時台（installAutoCopy） ===== */
/* ----- NPS：NPSのフォルダの最新の「月次サマリ」 ----- */
// NPSのフォルダ（毎月「261102_Monthly_焼肉」のような月のフォルダができ、前の月は「アーカイブ」へ移る）。
// 変えるときはスクリプト プロパティ NPS_SOURCE_ID に入れる
const NPS_SOURCE_DEFAULT = '12xXm7FyXTYbwpwNu-8PQpqczLdtkQUvk';
const NPS_PREFIX = 'NPS_';
/** 月のフォルダ（名前の先頭が6桁の日付）ごとの月次サマリ（新しい順。アーカイブの中も見る） */
function npsMonthFiles_(n) {
  const src = DriveApp.getFolderById(PropertiesService.getScriptProperties().getProperty('NPS_SOURCE_ID') || NPS_SOURCE_DEFAULT);
  const months = [];
  const scan = folder => { const it = folder.getFolders(); while (it.hasNext()) { const f = it.next(), m = f.getName().match(/^(\d{6})_/); if (m) months.push({ key: m[1], folder: f }); else if (/アーカイブ|archive/i.test(f.getName())) scan(f); } };
  scan(src);
  months.sort((a, b) => b.key.localeCompare(a.key));
  const out = [];
  for (const mo of months) {
    if (out.length >= (n || 1)) break;
    const it = mo.folder.getFiles(); let best = null;
    while (it.hasNext()) { const f = it.next(), name = f.getName(), mime = f.getMimeType();
      const sheet = /\.xlsx?$/i.test(name) || mime === MimeType.GOOGLE_SHEETS || mime === MimeType.MICROSOFT_EXCEL;
      if (!sheet) continue;
      if (!best || /サマリ/.test(name)) best = f; }
    if (best) out.push({ key: mo.key, folder: mo.folder.getName(), file: best });
  }
  return out;
}
function commonFolder_() { const t = folderTree_(); if (!t.common) throw new Error('「共通」フォルダがありません'); return DriveApp.getFolderById(t.common); }
/**
 * 一番上の「共通」に置いた全店の売上集計表などのうち、同じ月・同じ店の新しいファイルが「共通」にあって使わなくなったものを
 * 「共通/過去/YYYY-MM/置き換え済み」へ移す（画面が読み込んだあとに呼ぶ）。共通の編集者のときだけ移せる（ほかの人はエラーになり、何もしない）。
 * 安全のため、共通のフォルダの直下にあるファイルだけを移す。置き換え済みは REPLACED_KEEP_MONTHS か月たつとゴミ箱へ（6時間に1回まで）
 */
function archiveCommon(ids) {
  const tree = folderTree_();
  if (!tree.common) throw new Error('共通のフォルダがありません');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const common = DriveApp.getFolderById(tree.common); let moved = 0;
    const get = (parent, name) => { const it = parent.getFoldersByName(name); return it.hasNext() ? it.next() : parent.createFolder(name); };
    (ids || []).slice(0, 100).forEach(id => {
      let f; try { f = DriveApp.getFileById(id); } catch (e) { return; }
      const ps = f.getParents(); let inCommon = false; while (ps.hasNext()) if (ps.next().getId() === tree.common) inCommon = true;
      if (!inCommon) return; // すでに移した・別の場所のファイル
      const ym = Utilities.formatDate(f.getLastUpdated(), 'Asia/Tokyo', 'yyyy-MM');
      f.moveTo(get(get(get(common, ARCHIVE_NAME), ym), '置き換え済み')); moved++;
    });
    const cache = CacheService.getUserCache(), ck = 'clean_common';
    if (!cache.get(ck)) { try { cleanupReplaced_(common, false); } catch (e) { /* 消せなくても続ける */ } cache.put(ck, '1', 21600); }
    return moved;
  } finally { lock.releaseLock(); }
}
/** 「共通」にある前のコピー（名前が prefix で始まるもの）を「共通/過去」へ移す */
function moveOldNps_(common, keepIds) { return moveOldPrefix_(common, NPS_PREFIX, keepIds); }
function moveOldPrefix_(common, prefix, keepIds) {
  const it = common.getFiles(); let past = null, n = 0;
  while (it.hasNext()) { const f = it.next(); if (f.getName().indexOf(prefix) !== 0 || (keepIds || []).indexOf(f.getId()) >= 0) continue;
    if (!past) { const p = common.getFoldersByName(ARCHIVE_NAME); past = p.hasNext() ? p.next() : common.createFolder(ARCHIVE_NAME); }
    f.moveTo(past); n++; }
  return n;
}
/** 最新の月次サマリが新しくなっていたら「共通」へコピーする（同じものならなにもしない）。毎朝のトリガーからも呼ばれる */
function copyLatestNps() {
  const list = npsMonthFiles_(1);
  if (!list.length) { Logger.log('NPSのフォルダに月次サマリが見つかりません'); return; }
  copyToCommon_(list[0].file, NPS_PREFIX, 'nps_copied', 'NPS（' + list[0].folder + '）', slimNps_);
}
/**
 * NPSの月次サマリは全業態のシートがあって重い（15MBほど）。「共通」には焼肉のシートだけのスプレッドシートにして置く
 * （値だけにして、ほかのシートは消す）。読むシートを変えるときはスクリプト プロパティ NPS_SHEET。
 * スプレッドシートの権限がない・変換に失敗したときは、そのままコピーする（アプリ側でも焼肉のシートだけ読む）
 */
function slimNps_(src, name, common) {
  const sheet = PropertiesService.getScriptProperties().getProperty('NPS_SHEET') || '焼肉';
  const res = UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/' + src.getId() + '/copy?supportsAllDrives=true&fields=id', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
    payload: JSON.stringify({ name: name.replace(/\.xls[xm]?$/i, ''), mimeType: MimeType.GOOGLE_SHEETS, parents: [common.getId()] }) });
  if (res.getResponseCode() !== 200) throw new Error('スプレッドシートに変換できませんでした（' + res.getResponseCode() + '）');
  const id = JSON.parse(res.getContentText()).id;
  try {
    const ss = SpreadsheetApp.openById(id), keep = ss.getSheetByName(sheet);
    if (!keep) throw new Error('「' + sheet + '」のシートがありません');
    const rg = keep.getDataRange(); rg.copyTo(rg, { contentsOnly: true });
    ss.getSheets().forEach(sh => { if (sh.getSheetId() !== keep.getSheetId()) ss.deleteSheet(sh); });
    SpreadsheetApp.flush();
    return DriveApp.getFileById(id);
  } catch (e) { DriveApp.getFileById(id).setTrashed(true); throw e; }
}
/** src を「共通」へ prefix＋元の名前でコピー。同じもの（ID・更新日時が同じ）がコピー済みなら何もしない。前のコピーは「共通/過去」へ */
function copyToCommon_(src, prefix, propKey, label, slim) {
  const key = src.getId() + '@' + src.getLastUpdated().getTime();
  const props = PropertiesService.getScriptProperties(), common = commonFolder_();
  const name = prefix + src.getName();
  const exists = common.getFilesByName(name).hasNext() || common.getFilesByName(name.replace(/\.xls[xm]?$/i, '')).hasNext();
  if (props.getProperty(propKey) === key && exists) { Logger.log(label + 'は最新です'); return false; }
  let copy = null;
  if (slim) try { copy = slim(src, name, common); Logger.log(label + '：焼肉のシートだけにしました'); } catch (e) { Logger.log(label + '：軽くできなかったのでそのままコピーします（' + e.message + '）'); }
  if (!copy) copy = src.makeCopy(name, common);
  const moved = moveOldPrefix_(common, prefix, [copy.getId()]);
  props.setProperty(propKey, key);
  Logger.log(label + 'をコピーしました：' + src.getName() + ' → 共通/' + name + (moved ? '（前の ' + moved + '件を 共通/過去 へ）' : ''));
  return true;
}

/* ===== 時給データの自動コピー：時給のフォルダの最新のファイルを「共通」へ ===== */
// 時給データ（【店長資料】①有休残日数＆時給・所属・甲乙確認_2026.11≪発信用≫.xlsx など）が毎月入るフォルダ。変えるときは WAGE_SOURCE_ID
const WAGE_SOURCE_DEFAULT = '1Khr9RG-LIw0GVv1gLpy-_zYBFEZ8gx58';
const WAGE_PREFIX = 'WAGE_';
/** フォルダ直下の Excel／スプレッドシートのうち、名前の年月（2026.11 など）がいちばん新しいもの（なければ更新日時の新しいもの）。名前に「時給」があるものを優先 */
function latestWageFile_() {
  const src = DriveApp.getFolderById(PropertiesService.getScriptProperties().getProperty('WAGE_SOURCE_ID') || WAGE_SOURCE_DEFAULT);
  const it = src.getFiles(), list = [];
  while (it.hasNext()) { const f = it.next(), name = f.getName(), mime = f.getMimeType();
    if (!(/\.xls[xm]?$/i.test(name) || mime === MimeType.GOOGLE_SHEETS || mime === MimeType.MICROSOFT_EXCEL)) continue;
    const m = name.match(/(20\d{2})[.\-年\/_]\s*(\d{1,2})/);
    list.push({ f, wage: /時給/.test(name) ? 1 : 0, ym: m ? +m[1] * 12 + +m[2] : 0, up: f.getLastUpdated().getTime() }); }
  list.sort((a, b) => b.wage - a.wage || b.ym - a.ym || b.up - a.up);
  return list.length ? list[0].f : null;
}
/** 最新の時給データが新しくなっていたら「共通」へコピーする */
function copyLatestWage() {
  const f = latestWageFile_();
  if (!f) { Logger.log('時給のフォルダにファイルが見つかりません'); return; }
  copyToCommon_(f, WAGE_PREFIX, 'wage_copied', '時給データ');
}

/** 自動コピーをまとめて動かす（NPS・時給データ）。どちらかが失敗しても、もう片方は動かす */
function autoCopy_() {
  try { copyLatestNps(); } catch (e) { Logger.log('NPSのコピーに失敗：' + e.message); }
  try { copyLatestWage(); } catch (e) { Logger.log('時給データのコピーに失敗：' + e.message); }
}
/**
 * 過去のNPSをまとめて取り込む（最初に1回）：直近 n か月の月次サマリを「共通」へコピーする。
 * そのあとウェブアプリを「すべてのエリア」で1回開くと、各エリアの「履歴データ」に月ごとのNPSが積み上がる。
 * 最後に copyLatestNps を実行すると、最新の月以外は「共通/過去」へ片付く（読み込みが速くなる）
 */
function backfillNps() {
  const n = 6, list = npsMonthFiles_(n), common = commonFolder_();
  moveOldNps_(common, []);
  list.forEach(x => { const name = NPS_PREFIX + x.file.getName(); try { slimNps_(x.file, name, common); } catch (e) { x.file.makeCopy(name, common); } Logger.log('コピー：' + x.folder + ' の ' + x.file.getName()); });
  PropertiesService.getScriptProperties().deleteProperty('nps_copied');
  Logger.log(list.length + 'か月分を「共通」へコピーしました。ウェブアプリを「すべてのエリア」で1回開いてから、copyLatestNps を実行してください。');
}
/** 自動コピー（NPS・時給データ）を毎朝7時台に動かす（1回だけ実行）。止めるときは uninstallAutoCopy */
function installAutoCopy() {
  ScriptApp.getProjectTriggers().filter(t => ['npsCopy_', 'autoCopy_'].indexOf(t.getHandlerFunction()) >= 0).forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('autoCopy_').timeBased().everyDays(1).atHour(7).inTimezone('Asia/Tokyo').create();
  autoCopy_();
  Logger.log('毎朝7時台に、NPSの最新の月次サマリと最新の時給データを確認して、新しければ「共通」へコピーする設定をしました。');
}
function uninstallAutoCopy() {
  const ts = ScriptApp.getProjectTriggers().filter(t => ['npsCopy_', 'autoCopy_'].indexOf(t.getHandlerFunction()) >= 0);
  ts.forEach(t => ScriptApp.deleteTrigger(t));
  Logger.log('自動コピーを止めました（' + ts.length + '件）。');
}
// 以前の名前（NPSだけのとき）でも同じものが動くように
function installNpsCopy() { installAutoCopy(); }
function uninstallNpsCopy() { uninstallAutoCopy(); }
function npsCopy_() { autoCopy_(); }

/* ===== 月初の自動整理：古いファイルを各エリアの「過去」フォルダへ移す ===== */
const ARCHIVE_NAME = '過去';
/**
 * 各エリアのフォルダ直下で、最終更新が「前月1日より前」のファイルを「エリア/過去/YYYY-MM」へ移す。
 * 例：12月1日に実行 → 10月以前に更新されたファイルを移す（11月・12月に入れたものは残る）。
 * 「共通」「履歴データ」とフォルダの中のフォルダには触らない。
 * dryRun=true なら移さずに、移す予定のファイルを返す（ログにも出す）。お知らせのメールは送らない（結果は実行ログで確認）。
 */
function archiveOldFiles(dryRun) {
  const tree = buildTree_(rootFolder_()), now = new Date();
  PropertiesService.getScriptProperties().setProperty(TREE_KEY, JSON.stringify(tree)); // ついでに一覧も新しくする
  const limit = new Date(now.getFullYear(), now.getMonth() - 1, 1); // 前月1日
  const moved = [];
  tree.areas.forEach(a => {
    const area = DriveApp.getFolderById(a.id), name = (a.block ? a.block + '／' : '') + a.name;
    let archive = null;
    const files = area.getFiles();
    while (files.hasNext()) {
      const f = files.next(), up = f.getLastUpdated();
      if (up >= limit) continue;
      const ym = Utilities.formatDate(up, 'Asia/Tokyo', 'yyyy-MM');
      moved.push(name + '／' + f.getName() + '（' + Utilities.formatDate(up, 'Asia/Tokyo', 'yyyy/MM/dd') + '更新 → ' + ARCHIVE_NAME + '/' + ym + '）');
      if (dryRun) continue;
      if (!archive) { const a = area.getFoldersByName(ARCHIVE_NAME); archive = a.hasNext() ? a.next() : area.createFolder(ARCHIVE_NAME); }
      const m = archive.getFoldersByName(ym), dest = m.hasNext() ? m.next() : archive.createFolder(ym);
      f.moveTo(dest);
    }
  });
  Logger.log((dryRun ? '【移す予定】' : '【移しました】') + moved.length + '件\n' + moved.join('\n'));
  // 「置き換え済み」の片付け：3か月より前の月の分をゴミ箱へ（ゴミ箱から30日間は戻せる）
  let trashed = 0, kept = 0;
  tree.areas.forEach(a => { const r = cleanupReplaced_(DriveApp.getFolderById(a.id), dryRun); trashed += r.trashed; kept += r.kept; });
  Logger.log((dryRun ? '【ゴミ箱へ移す予定】' : '【ゴミ箱へ移しました】') + '「置き換え済み」の古いファイル ' + trashed + '件' + (kept ? '（持ち主でないため消せなかったもの ' + kept + '件。そのAMがウェブアプリを開いたときに消えます）' : ''));
  return moved;
}
/** 「置き換え済み」を残す月数（今月＋前の3か月。それより前の月はゴミ箱へ） */
const REPLACED_KEEP_MONTHS = 3;
/**
 * エリアの「過去/YYYY-MM/置き換え済み」のうち、今月から REPLACED_KEEP_MONTHS か月より前の月のファイルをゴミ箱へ移す。
 * 持ち主でないファイルはゴミ箱へ移せないので残す（kept に数える）。空になった「置き換え済み」フォルダも消す
 */
function cleanupReplaced_(area, dryRun) {
  const now = new Date(), cut = Utilities.formatDate(new Date(now.getFullYear(), now.getMonth() - REPLACED_KEEP_MONTHS, 1), 'Asia/Tokyo', 'yyyy-MM');
  let trashed = 0, kept = 0;
  const past = area.getFoldersByName(ARCHIVE_NAME);
  while (past.hasNext()) {
    const months = past.next().getFolders();
    while (months.hasNext()) {
      const mo = months.next(), ym = mo.getName();
      if (!/^\d{4}-\d{2}$/.test(ym) || ym >= cut) continue;
      const rs = mo.getFoldersByName('置き換え済み');
      while (rs.hasNext()) {
        const r = rs.next(), fs = r.getFiles(); let left = 0;
        while (fs.hasNext()) { const f = fs.next(); if (dryRun) { trashed++; continue; } try { f.setTrashed(true); trashed++; } catch (e) { kept++; left++; } }
        if (!dryRun && !left) { try { r.setTrashed(true); } catch (e) { /* 持ち主でないフォルダは残す */ } }
      }
    }
  }
  return { trashed, kept };
}
/** 移す予定のファイルを確認するだけ（移さない） */
function previewArchive() { return archiveOldFiles(true); }
/** 自動整理を毎月1日の朝5時に動かす（1回だけ実行）。すでにあれば作り直す */
function installMonthlyArchive() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'monthlyArchive_').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('monthlyArchive_').timeBased().onMonthDay(1).atHour(5).inTimezone('Asia/Tokyo').create();
  Logger.log('毎月1日の5時台に自動整理を動かす設定をしました。止めるときは uninstallMonthlyArchive を実行してください。');
}
function uninstallMonthlyArchive() {
  const ts = ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'monthlyArchive_');
  ts.forEach(t => ScriptApp.deleteTrigger(t));
  Logger.log('自動整理を止めました（' + ts.length + '件）。');
}
function monthlyArchive_() { archiveOldFiles(false); }

/** 今「共通」にあるNPSを、焼肉のシートだけのものに作り直す（1回だけ手で実行。次の月からは自動コピーで軽くなる） */
function slimNpsNow() {
  PropertiesService.getScriptProperties().deleteProperty('nps_copied');
  copyLatestNps();
}

/** 「共通/過去」にある前の月のNPS（名前の6桁＝月のフォルダの日付。261102 → 10月分）。焼肉だけのスプレッドシートを先に */
function listPastNps() {
  const p = commonFolder_().getFoldersByName(ARCHIVE_NAME); if (!p.hasNext()) return [];
  const it = p.next().getFiles(), out = [];
  while (it.hasNext()) {
    const f = it.next(), name = f.getName(), m = name.match(/^NPS_(\d{2})(\d{2})\d{2}/); if (!m) continue;
    let y = 2000 + +m[1], mo = +m[2] - 1; if (mo === 0) { y--; mo = 12; }
    out.push({ id: f.getId(), name: name, ym: y + '-' + ('0' + mo).slice(-2), slim: f.getMimeType() === MimeType.GOOGLE_SHEETS, updated: f.getLastUpdated().getTime() });
  }
  return out.sort((a, b) => (b.slim - a.slim) || (b.updated - a.updated));
}
/** 「共通/過去」の前の月のNPS（全業態の重いExcel）を、焼肉のシートだけのスプレッドシートに作り直す（1回だけ手で実行） */
function slimPastNps() {
  const p = commonFolder_().getFoldersByName(ARCHIVE_NAME); if (!p.hasNext()) { Logger.log('「共通/過去」がありません'); return; }
  const past = p.next(), it = past.getFiles(), list = [];
  while (it.hasNext()) { const f = it.next(); if (/^NPS_/.test(f.getName()) && f.getMimeType() !== MimeType.GOOGLE_SHEETS) list.push(f); }
  list.forEach(f => {
    try { slimNps_(f, f.getName(), past); } catch (e) { Logger.log('そのまま：' + f.getName() + '（' + e.message + '）'); return; }
    try { f.setTrashed(true); } catch (e) { /* 持ち主でないときは元のファイルを残す */ }
    Logger.log('焼肉のシートだけにしました：' + f.getName());
  });
  Logger.log(list.length ? '完了' : '作り直すNPSはありません');
}

/* ===== 出来事表（スプレッドシート。事業部の担当者が更新）：アプリは読むだけ。.xlsx にして返し、画面側で読む ===== */
// 変えるときはスクリプト プロパティ EVENTS_SHEET_ID
const EVENTS_SHEET_DEFAULT = '1kxibiYZ4kQ3lA0v3Ik6ZESkyuKON6lM4Q9NXk9-9ZSY';
function getEventsFile() { return getFile(PropertiesService.getScriptProperties().getProperty('EVENTS_SHEET_ID') || EVENTS_SHEET_DEFAULT); }

/* ===== 店長のメール送信先：出来事表の「マスタ」シート（担当AM・店長）→ 会社の Google ディレクトリで名前を検索 =====
   使うには Apps Script の「サービス」に People API を追加し、appsscript.json の oauthScopes に
   https://www.googleapis.com/auth/directory.readonly を足す（gas/SETUP.md「店長のメール送信先」） */
const MGR_NZ = t => String(t == null ? '' : t).normalize('NFKC').replace(/[\s　・･]/g, '').replace(/髙/g, '高');
/** 出来事表の「マスタ」シートの値。スプレッドシートの権限（spreadsheets）がないプロジェクトでも読めるよう、だめなら CSV の書き出しで読む（Drive の権限で足りる） */
const MASTER_GID_DEFAULT = '545504598';
const MASTER_MEMO_ = {};
function masterValues_(id) {
  if (MASTER_MEMO_[id]) return MASTER_MEMO_[id];
  return (MASTER_MEMO_[id] = masterValuesRead_(id));
}
function masterValuesRead_(id) {
  try { const sh = SpreadsheetApp.openById(id).getSheetByName('マスタ'); if (sh) return sh.getDataRange().getDisplayValues(); } catch (e) { /* CSV で読む */ }
  const gid = PropertiesService.getScriptProperties().getProperty('MASTER_GID') || MASTER_GID_DEFAULT;
  const res = UrlFetchApp.fetch('https://docs.google.com/spreadsheets/d/' + id + '/export?format=csv&gid=' + gid, { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) throw new Error('出来事表の「マスタ」シートを読めませんでした（' + res.getResponseCode() + '）');
  return Utilities.parseCsv(res.getContentText('UTF-8'));
}
/**
 * 出来事表のマスタの全行：[{ code, store, kind, am, amKey, amFull, manager, co, open }]（開店状態は問わない）
 * amKey＝担当AMの名字（最初の空白の前）、amFull＝空白を除いたフルネーム。どちらも MGR_NZ で比べやすくしたもの
 */
function masterStores_() {
  if (MASTER_MEMO_.stores) return MASTER_MEMO_.stores;
  // 共通フォルダの店舗マスタ（「20261211_マスタ.xlsx」など）がいちばん新しいので先に使う。なければ・読めなければ出来事表のマスタ
  try { const r = storeMaster_(); if (r && r.length) return (MASTER_MEMO_.stores = r); } catch (e) { MASTER_MEMO_.smErr = e && e.message || String(e); }
  return (MASTER_MEMO_.stores = eventsMasterStores_());
}
function eventsMasterStores_() {
  const id = PropertiesService.getScriptProperties().getProperty('EVENTS_SHEET_ID') || EVENTS_SHEET_DEFAULT;
  const v = masterValues_(id), h = v[0].map(x => String(x).replace(/^\[\d+\]\s*/, '').replace(/（表示）$/, '').trim());
  const col = n => h.indexOf(n), cCode = col('店舗コード'), cName = col('店舗名'), cKind = col('直営・FC'), cOpen = col('開店状態'), cAm = col('担当AM'), cMgr = col('店長'), cCo = col('経営企業名');
  if (cCode < 0 || cAm < 0 || cMgr < 0) throw new Error('マスタシートに「店舗コード・担当AM・店長」の列が見つかりません');
  return v.slice(1).filter(r => r[cCode]).map(r => { const am = String(r[cAm] || '').normalize('NFKC').trim();
    return { code: String(r[cCode]).trim(), store: cName >= 0 ? String(r[cName]).replace(/^焼肉きんぐ/, '').replace(/店$/, '') : '', kind: cKind >= 0 ? r[cKind] : '', am: r[cAm],
      amKey: MGR_NZ(am.split(/\s+/)[0]), amFull: MGR_NZ(am), manager: String(r[cMgr]).trim(), co: cCo >= 0 ? String(r[cCo] || '').trim() : '', open: cOpen < 0 ? '営業中' : String(r[cOpen]) }; });
}
/* ===== 店舗マスタ（共通フォルダの「YYYYMMDD_マスタ.xlsx」。事業部が配る最新の店舗一覧）=====
   1行目＝列番号、2行目＝見出し（CODE・略称・直FC・開店日（見出しは基準日）・M（開店からの月数）・（見出しなし：既／新）・AM・ブロック・店長名・経営企業名…）
   変えるときはスクリプト プロパティ STORE_MASTER_ID（ファイルのID）。空なら共通フォルダのいちばん新しい「…マスタ.xlsx」 */
const STORE_MASTER_RE = /^(\d{6,8}[_＿\s-]*)?(店舗)?マスタ[^/]*\.xls[xm]$/i;
const NEW_MONTHS = 18; // 既／新の列が空のとき：開店から18か月以内を新店とみなす
function storeMasterFile_() {
  const id = PropertiesService.getScriptProperties().getProperty('STORE_MASTER_ID');
  if (id) return DriveApp.getFileById(id);
  const t = folderTree_(); if (!t.common) return null;
  const it = DriveApp.getFolderById(t.common).getFiles(); let best = null, bk = '';
  while (it.hasNext()) { const f = it.next(), n = f.getName(); if (!STORE_MASTER_RE.test(n)) continue;
    const k = (n.match(/^\d{6,8}/) || ['0'])[0].padEnd(8, '0') + '_' + ('000000000000000' + f.getLastUpdated().getTime()).slice(-15);
    if (k > bk) { bk = k; best = f; } }
  return best;
}
/** xlsx の1枚目（「マスタ」があればそのシート）を2次元配列（文字列）で。Excel を開かずに中の XML を読む */
function xlsxValues_(blob, sheetName) {
  const files = Utilities.unzip(blob.setContentType('application/zip')), by = {};
  files.forEach(b => { by[b.getName()] = b; });
  const txt = n => by[n] ? by[n].getDataAsString('UTF-8') : '';
  const dec = t => t.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&#(\d+);/g, (_, d) => String.fromCharCode(+d)).replace(/&amp;/g, '&');
  const ss = []; txt('xl/sharedStrings.xml').replace(/<si>([\s\S]*?)<\/si>/g, (_, si) => { let v = ''; si.replace(/<t(?: [^>]*)?>([^<]*)<\/t>/g, (__, t) => { v += t; return ''; }); ss.push(dec(v)); return ''; });
  let path = 'xl/worksheets/sheet1.xml';
  const wbx = txt('xl/workbook.xml'), m = sheetName && wbx.match(new RegExp('<sheet [^>]*name="' + sheetName + '"[^>]*r:id="([^"]+)"'));
  if (m) { const r = txt('xl/_rels/workbook.xml.rels').match(new RegExp('Id="' + m[1] + '"[^>]*Target="([^"]+)"')) || txt('xl/_rels/workbook.xml.rels').match(new RegExp('Target="([^"]+)"[^>]*Id="' + m[1] + '"'));
    if (r) path = 'xl/' + r[1].replace(/^\/?xl\//, '').replace(/^\//, ''); }
  const col = a => { let n = 0; for (let i = 0; i < a.length; i++) n = n * 26 + a.charCodeAt(i) - 64; return n - 1; };
  const out = [];
  txt(path).replace(/<row [^>]*?r="(\d+)"[^>]*>([\s\S]*?)<\/row>/g, (_, rn, body) => {
    const row = [];
    body.replace(/<c r="([A-Z]+)\d+"([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g, (__, c, attr, inner) => {
      if (!inner) return ''; const t = (attr.match(/t="(\w+)"/) || [])[1], v = (inner.match(/<v>([^<]*)<\/v>/) || [])[1];
      row[col(c)] = t === 's' ? ss[+v] : t === 'inlineStr' ? dec((inner.match(/<t[^>]*>([^<]*)<\/t>/) || ['', ''])[1]) : v == null ? '' : dec(v);
      return ''; });
    out[+rn - 1] = row; return ''; });
  for (let i = 0; i < out.length; i++) if (!out[i]) out[i] = [];
  return out;
}
/** 店舗マスタの全行：[{ code, store, kind, am, amKey, amFull, manager, co, open, block, isNew }]。キャッシュ（6時間・ファイルが変われば読み直す） */
function storeMaster_() {
  const f = storeMasterFile_(); if (!f) return null;
  const cache = CacheService.getScriptCache(), ck = 'smaster_v1_' + f.getId() + '_' + f.getLastUpdated().getTime();
  const hit = cacheGetBig_(cache, ck);
  const pack = hit ? JSON.parse(hit) : storeMasterRead_(f);
  if (!hit) cachePutBig_(cache, ck, JSON.stringify(pack), 21600);
  return pack.map(x => { const am = String(x[3] || '').normalize('NFKC').trim();
    return { code: x[0], store: x[1], kind: x[2], am: x[3], amKey: MGR_NZ(am.split(/\s+/)[0]), amFull: MGR_NZ(am), manager: x[4], co: x[5], open: x[6] ? '営業中' : '開店前', block: x[7], isNew: !!x[8], src: f.getName() }; });
}
function storeMasterRead_(f) {
  const v = xlsxValues_(f.getBlob(), 'マスタ');
  let hr = -1; for (let i = 0; i < Math.min(v.length, 10); i++) if ((v[i] || []).some(x => String(x).trim() === 'CODE')) { hr = i; break; }
  if (hr < 0) throw new Error('店舗マスタ（' + f.getName() + '）に「CODE」の見出しがありません');
  const H = v[hr].map(x => String(x == null ? '' : x).trim()), col = n => H.indexOf(n);
  const cCode = col('CODE'), cShort = col('店舗名(業態名なし)'), cAbbr = col('略称'), cKind = col('直FC'), cM = col('M'), cAm = col('AM'), cBlk = col('ブロック'), cMgr = col('店長名'), cCo = col('経営企業名');
  if (cAm < 0 || cMgr < 0) throw new Error('店舗マスタ（' + f.getName() + '）に「AM・店長名」の列が見つかりません');
  // 開店日の列＝見出しが基準日（数字）で、Mの左。既／新の列＝見出しが空で、Mの右
  const cOpen = cM > 0 && /^\d{5}(\.\d+)?$/.test(H[cM - 1]) ? cM - 1 : -1, ref = cOpen >= 0 ? +H[cOpen] : null;
  let cNew = -1; for (let j = Math.max(0, cM); j < Math.min(H.length, cM + 4); j++) { const vs = v.slice(hr + 1, hr + 200).map(r => String((r || [])[j] || '').trim()); if (vs.some(x => x === '既') && vs.every(x => x === '' || x === '既' || x === '新')) { cNew = j; break; } }
  const g = (r, c) => c >= 0 && r[c] != null ? String(r[c]).trim() : '';
  const out = [];
  v.slice(hr + 1).forEach(r => {
    const code = g(r, cCode).replace(/\.0+$/, ''); if (!code || !/^\d+$/.test(code) || +code === 0) return;
    const od = cOpen >= 0 ? parseFloat(g(r, cOpen)) : NaN, flag = g(r, cNew), open = !isNaN(od) ? !(ref && od > ref) : flag !== '', mo = parseFloat(g(r, cM));
    const isNew = flag === '新' || (flag !== '既' && (isNaN(mo) || mo <= NEW_MONTHS));
    const co = g(r, cCo);
    out.push([String(+code), g(r, cShort) || g(r, cAbbr).replace(/^(焼肉)?きんぐ\s*/, ''), g(r, cKind) === '直' ? '直営' : g(r, cKind), g(r, cAm), g(r, cMgr), co === '0' ? '' : co, open ? 1 : 0, g(r, cBlk), isNew ? 1 : 0]);
  });
  return out;
}
/** CacheService は1件100KBまでなので、大きい値は分けて入れる */
function cachePutBig_(cache, key, s, sec) {
  const n = Math.ceil(s.length / 90000), o = {}; o[key] = String(n);
  for (let i = 0; i < n; i++) o[key + '_' + i] = s.slice(i * 90000, (i + 1) * 90000);
  try { cache.putAll(o, sec); } catch (e) { /* 入らなくても続ける */ }
}
function cacheGetBig_(cache, key) {
  const n = +cache.get(key); if (!n) return null;
  const ks = []; for (let i = 0; i < n; i++) ks.push(key + '_' + i);
  const got = cache.getAll(ks); let s = ''; for (const k of ks) { if (got[k] == null) return null; s += got[k]; }
  return s;
}
/** 新店の店舗コード（店舗マスタの「新」）。読めなければ空 */
function newStoreCodes_() { try { return masterStores_().filter(r => r.isNew).map(r => r.code); } catch (e) { return []; } }
/** 店舗マスタの読み取りを確かめる（手で実行） */
function checkStoreMaster() {
  const f = storeMasterFile_(); Logger.log('店舗マスタ：' + (f ? f.getName() : 'なし（出来事表のマスタを使います）'));
  const r = masterStores_(); Logger.log((r[0] && r[0].src ? '読んだ：' + r[0].src : '出来事表のマスタ' + (MASTER_MEMO_.smErr ? '（店舗マスタのエラー：' + MASTER_MEMO_.smErr + '）' : '')) + '　' + r.length + '店・営業中' + r.filter(x => x.open === '営業中').length + '店・新店' + r.filter(x => x.isNew).length + '店');
  folderTree_().areas.forEach(a => { const am = String(a.name).replace(/エリア$/, ''), l = r.filter(x => amIs_(x, am) && x.open === '営業中');
    Logger.log(a.name + '：' + l.length + '店' + (l.some(x => x.isNew) ? '（新店：' + l.filter(x => x.isNew).map(x => x.code + x.store).join('・') + '）' : '')); });
}
/** 担当AMが am（エリアのフォルダ名から「エリア」を除いたもの）と同じ店か。名字かフルネームが完全に同じときだけ（「菅」と「菅原」は別） */
const amIs_ = (r, am) => { const k = MGR_NZ(am); return !!k && (r.amKey === k || r.amFull === k); };
/** マスタシートから、担当AMが am の営業中の店：[{ code, store, kind, am, manager, co }] */
function managerList_(am) {
  return masterStores_().filter(r => amIs_(r, am) && r.open === '営業中')
    .map(r => ({ code: r.code, store: r.store, kind: r.kind, am: r.am, manager: r.manager, co: r.co }));
}
/** ディレクトリで名前を検索：{ email, how, cands: [[名前, メール]] }。名前が完全に一致する人が1人ならその人 */
function findInDirectory_(name) {
  if (typeof People === 'undefined') throw new Error('People API のサービスが追加されていません（gas/SETUP.md「店長のメール送信先」）');
  const target = MGR_NZ(name), parts = String(name).normalize('NFKC').trim().split(/[\s　]+/);
  const qs = [String(name).normalize('NFKC').trim(), parts.join(''), parts[0]].filter((q, i, a) => q && a.indexOf(q) === i);
  const seen = {}, cands = [];
  for (const q of qs) {
    const res = People.People.searchDirectoryPeople({ query: q, readMask: 'names,emailAddresses', sources: ['DIRECTORY_SOURCE_TYPE_DOMAIN_PROFILE', 'DIRECTORY_SOURCE_TYPE_DOMAIN_CONTACT'], pageSize: 20 });
    (res.people || []).forEach(p => { const em = ((p.emailAddresses || [])[0] || {}).value; if (!em || seen[em]) return; seen[em] = 1;
      const nm = (p.names || []).map(n => n.displayName || ((n.familyName || '') + (n.givenName || ''))); cands.push([nm[0] || '', em, nm]); });
    const hit = cands.filter(c => c[2].some(n => MGR_NZ(n) === target));
    if (hit.length === 1) return { email: hit[0][1], how: '名前が一致', cands: [] };
    if (hit.length > 1) return { email: '', how: '同じ名前が複数', cands: hit.map(c => [c[0], c[1]]) };
  }
  return { email: '', how: cands.length ? '一致なし（候補あり）' : '見つからない', cands: cands.slice(0, 5).map(c => [c[0], c[1]]) };
}
/** 画面・テスト用：エリア（「髙谷エリア」など）の店長とメール送信先。6時間とっておく */
function getManagerEmails(area) {
  const am = String(area || '').replace(/エリア$/, ''), cache = CacheService.getUserCache(), ck = 'mgr_v1_' + MGR_NZ(am);
  const hit = cache.get(ck); if (hit) return JSON.parse(hit);
  const out = managerList_(am).map(r => { if (!r.manager) return Object.assign(r, { email: '', how: '店長名なし', cands: [] });
    try { return Object.assign(r, findInDirectory_(r.manager)); } catch (e) { return Object.assign(r, { email: '', how: 'エラー：' + e.message, cands: [] }); } });
  if (!out.some(r => /^エラー/.test(r.how))) cache.put(ck, JSON.stringify(out), 21600);
  return out;
}
/** エディタで実行して確かめる：髙谷エリアの店長とメール送信先を「実行ログ」に出す（メールは送りません） */
function testManagerEmails() {
  const rows = getManagerEmails('髙谷エリア');
  Logger.log('髙谷エリア：' + rows.length + '店・メールが見つかった店長 ' + rows.filter(r => r.email).length + '人');
  rows.forEach(r => Logger.log([r.code, r.store, r.kind, r.manager, r.email || '－', r.how, r.cands.map(c => c.join(' ')).join('／')].join('　')));
}

/* ===== アンケートの回答（従業員別NPS用）：毎週更新される全店・全期間の CSV（king_Total_answers、80MB以上）を分けて読み、
   エリアごと・月ごとに必要な列だけの小さなファイル（履歴データ/npsans_2026-11.json）にする。元の CSV は読むだけ =====
   スクリプト プロパティ：NPSANS_FOLDER_ID＝CSV のあるフォルダ、NPSANS_AREAS＝作るエリア（カンマ区切り。既定 髙谷エリア）、NPSANS_MONTHS＝残す月数（既定 13） */
const NPSANS_FOLDER_DEFAULT = '1NRbxxZRSL5L4ak7gwXtxSpRGYNjXPpmj';
const NPSANS_CHUNK = 6 * 1024 * 1024; // 1回に読む大きさ（GAS は1回50MBまで）
/** いちばん新しい king_Total_answers（名前の先頭の日付「261207」、なければ更新日時で比べる） */
function npsAnsSource_() {
  const P = PropertiesService.getScriptProperties(), one = P.getProperty('NPSANS_FILE_ID');
  // 過去の週の CSV を取り込むとき：スクリプト プロパティ NPSANS_FILE_ID にそのファイルの ID を入れて buildNpsAnswers を実行（終わったら消す）
  if (one) { const f = DriveApp.getFileById(one); return { key: '', id: f.getId(), name: f.getName(), size: f.getSize(), updated: f.getLastUpdated().getTime() }; }
  const fo = DriveApp.getFolderById(P.getProperty('NPSANS_FOLDER_ID') || NPSANS_FOLDER_DEFAULT);
  let best = null; const it = fo.getFiles();
  while (it.hasNext()) { const f = it.next(), n = f.getName(); if (!/king_Total_answers.*\.csv$/i.test(n)) continue;
    const key = (n.match(/^(\d{6,8})/) || ['', ''])[1] + '_' + f.getLastUpdated().getTime();
    if (!best || key > best.key) best = { key: key, id: f.getId(), name: n, size: f.getSize(), updated: f.getLastUpdated().getTime() }; }
  if (!best) throw new Error('アンケートのフォルダに king_Total_answers の CSV がありません');
  return best;
}
/** 作るエリアと、そのエリアの店コード（出来事表のマスタの担当AM） */
function npsAnsTargets_() {
  const want = (PropertiesService.getScriptProperties().getProperty('NPSANS_AREAS') || '髙谷エリア').split(/[,、]/).map(s => MGR_NZ(s)).filter(Boolean);
  return folderTree_().areas.filter(a => want.indexOf(MGR_NZ(a.name)) >= 0).map(a => ({ id: a.id, name: a.name, codes: managerList_(String(a.name).replace(/エリア$/, '')).map(r => r.code) })).filter(a => a.codes.length);
}
/** CSV の1行（"" で囲まれた値・"" のエスケープに対応）を値の配列に */
function npsCsvSplit_(line) {
  const out = []; let i = 0, n = line.length;
  while (i <= n) {
    if (line.charAt(i) === '"') { let v = '', j = i + 1; for (;;) { const q = line.indexOf('"', j); if (q < 0) { v += line.slice(j); i = n + 1; break; } if (line.charAt(q + 1) === '"') { v += line.slice(j, q + 1); j = q + 2; continue; } v += line.slice(j, q); i = q + 1; break; }
      out.push(v); if (line.charAt(i) === ',') i++; else i = n + 1; }
    else { const c = line.indexOf(',', i); if (c < 0) { out.push(line.slice(i).replace(/\r$/, '')); break; } out.push(line.slice(i, c)); i = c + 1; if (i === n) { out.push(''); break; } }
  }
  return out;
}
/** 見出しから使う列を決める */
function npsAnsCols_(h) {
  const f = re => h.findIndex(x => re.test(x));
  const fac = ['入店された際の対応', 'お料理・ドリンクの提供', 'お料理・ドリンクの味', 'スタッフの接客', '店舗の衛生・環境'].map(k => h.findIndex(x => x.indexOf(k) === 0 && /要因/.test(x)));
  const ng = ['入店時にご不満', '提供についてご不満', 'お料理・ドリンクのご不満', 'スタッフの接客でご不満', '店内の環境で良くない'].map(k => h.findIndex(x => x.indexOf(k) === 0));
  return { t: h.indexOf('回答日時'), s: f(/推奨度/), d: f(/^ご来店は平日/), b: f(/来店された時間帯/), fac: fac, ng: ng, ok: f(/^スタッフの接客で良かった/), st: f(/^良かったスタッフ/), cm: f(/^その他、お気づき/) };
}
/** エディタで実行：アンケートの回答をエリアごとに分ける（毎週の自動処理と同じ。force＝変わっていなくても作り直す） */
function buildNpsAnswers() { return npsAnsLocked_(() => npsAnsBuild_(true)); }
function npsAnsContinue_() { return npsAnsLocked_(() => npsAnsBuild_(false, true), 'npsAnsContinue_'); }
function npsAnsWeekly_() { return npsAnsLocked_(() => npsAnsBuild_(false), 'npsAnsWeekly_'); }
function npsAnsBackfillNext_() { return npsAnsLocked_(() => npsAnsBuild_(true, false, true), 'npsAnsBackfillNext_'); }
/** 取り込みは同時に1つだけ（2つ動くと、片方が作ったものをもう片方が消したり上書きしたりする）。
    自動の続きが重なったときは1分半後にやり直し、手で実行したときは知らせて止める */
function npsAnsLocked_(fn, retry) {
  const l = LockService.getScriptLock();
  if (!l.tryLock(3000)) {
    if (retry) { ScriptApp.newTrigger(retry).timeBased().after(90 * 1000).create(); Logger.log('ほかの取り込みが動いているので、1分半後にやり直します'); }
    else Logger.log('アンケートの取り込みがまだ動いています。npsAnswersStatus で残りを確かめ、終わってから実行してください（途中で作り直すと、それまでの分が消えます）');
    return;
  }
  try { return fn(); } finally { l.releaseLock(); }
}
/** エディタで実行：アンケートの取り込みがどこまで進んだか */
function npsAnswersStatus() {
  const P = PropertiesService.getScriptProperties(), q = JSON.parse(P.getProperty('npsans_queue') || '[]'), w = P.getProperty('npsans_work');
  const names = q.map(id => { try { return DriveApp.getFileById(id).getName(); } catch (e) { return id; } });
  const tr = ScriptApp.getProjectTriggers().map(t => t.getHandlerFunction()).filter(h => /^npsAns(Continue|BackfillNext)_$/.test(h));
  let cur = ''; if (w) { try { const st = JSON.parse(DriveApp.getFileById(w).getBlob().getDataAsString('UTF-8')); const f = npsAnsFile_(st.srcId || ''); cur = f.name + ' を ' + Math.round(st.pos / f.size * 100) + '%'; } catch (e) { cur = '（読み途中）'; } }
  Logger.log(!q.length && !tr.length && !w ? '過去の CSV の取り込みは終わっています（動いている取り込みはありません）'
    : '残り ' + q.length + 'ファイル：' + names.join('・') + (cur ? '\n読み途中：' + cur : '') + (tr.length ? '\n次の実行の予約：' + tr.join('・') : '\n次の実行の予約：なし（止まっています。続けるには backfillNpsAnswers）'));
}
// 過去の週の CSV（アーカイブ：週ごとのフォルダに「261130_king_Total_answers.csv」）。スクリプト プロパティ NPSANS_ARCHIVE_ID で変更
const NPSANS_ARCHIVE_DEFAULT = '1O2uHRh6EW5LCFYGC7x55VB9wIGnFgM5z';
const NPSANS_START = /^"?[^,"]*"?,"?\d{4}\D\d{1,2}\D\d{1,2}\D+\d{1,2}:\d{2}/; // 1件の始まり（識別ID,回答日時,…）
/** エディタで1回実行：アーカイブにある過去の週の CSV を、NPSANS_BACKFILL_FROM（既定 2026-10-01）以降の分だけ古い順に取り込む。
    1ファイルずつ自動で続けて読む（1ファイル数分。全部終わるまで「実行数」に npsAnsBackfillNext_・npsAnsContinue_ が並ぶ） */
function backfillNpsAnswers() { return npsAnsLocked_(npsAnsBackfill_); }
function npsAnsBackfill_() {
  const P = PropertiesService.getScriptProperties(), from = P.getProperty('NPSANS_BACKFILL_FROM') || '2026-10-01', key = from.slice(2, 4) + from.slice(5, 7) + from.slice(8, 10);
  const files = [], walk = fo => { const fs = fo.getFiles(); while (fs.hasNext()) { const f = fs.next(), m = f.getName().match(/^(\d{6})_king_Total_answers.*\.csv$/i); if (m && m[1] >= key) files.push({ id: f.getId(), name: f.getName() }); }
    const ds = fo.getFolders(); while (ds.hasNext()) walk(ds.next()); };
  walk(DriveApp.getFolderById(P.getProperty('NPSANS_ARCHIVE_ID') || NPSANS_ARCHIVE_DEFAULT));
  walk(DriveApp.getFolderById(P.getProperty('NPSANS_FOLDER_ID') || NPSANS_FOLDER_DEFAULT)); // 最新の週（アーカイブに移る前）も
  const seen = {}, list = files.sort((a, b) => a.name < b.name ? -1 : 1).filter(f => !seen[f.name] && (seen[f.name] = 1));
  if (!list.length) { Logger.log('取り込む CSV がありません（' + from + ' 以降）'); return; }
  P.setProperty('npsans_queue', JSON.stringify(list.map(f => f.id))); P.setProperty('npsans_from', from);
  Logger.log(from + ' 以降の回答を、' + list.length + 'ファイルから取り込みます：\n' + list.map(f => f.name).join('\n'));
  return npsAnsBuild_(true, false, true);
}
/** エディタで1回実行：NPSANS_BACKFILL_FROM（既定 2026-10-01）の月から後の取り込み済みの回答をいったん消して、アーカイブと最新の CSV から作り直す */
function rebuildNpsAnswers() { return npsAnsLocked_(npsAnsRebuild_); }
function npsAnsRebuild_() {
  const P = PropertiesService.getScriptProperties(), from = P.getProperty('NPSANS_BACKFILL_FROM') || '2026-10-01', ym0 = from.slice(0, 7), gone = [];
  npsAnsTargets_().forEach(a => { const it = DriveApp.getFolderById(a.id).getFoldersByName(HISTORY_NAME); if (!it.hasNext()) return; const fs = it.next().getFiles();
    while (fs.hasNext()) { const f = fs.next(), mm = f.getName().match(/^npsans_(\d{4}-\d{2})\.json$/); if (mm && mm[1] >= ym0) { f.setTrashed(true); gone.push(a.name + ' ' + mm[1]); } } });
  const w = P.getProperty('npsans_work'); if (w) { try { DriveApp.getFileById(w).setTrashed(true); } catch (e) { /* 続ける */ } P.deleteProperty('npsans_work'); }
  P.deleteProperty('npsans_done');
  ScriptApp.getProjectTriggers().filter(t => /^npsAns(Continue|BackfillNext)_$/.test(t.getHandlerFunction())).forEach(t => ScriptApp.deleteTrigger(t));
  Logger.log('消した月：' + (gone.join('・') || 'なし'));
  return npsAnsBackfill_();
}
function npsAnsFile_(id) { const f = DriveApp.getFileById(id); return { id: f.getId(), name: f.getName(), size: f.getSize(), updated: f.getLastUpdated().getTime() }; }
function npsAnsBuild_(force, cont, backfill) {
  const t0 = Date.now(), P = PropertiesService.getScriptProperties();
  ScriptApp.getProjectTriggers().filter(t => ['npsAnsContinue_', 'npsAnsBackfillNext_'].indexOf(t.getHandlerFunction()) >= 0).forEach(t => ScriptApp.deleteTrigger(t));
  // 続きのとき：前回の状態（どのファイルの、どこまで読んだか）から
  let st0 = null; const wid = P.getProperty('npsans_work');
  if (cont && wid) { try { st0 = JSON.parse(DriveApp.getFileById(wid).getBlob().getDataAsString('UTF-8')); } catch (e) { st0 = null; } }
  if (cont && !st0) { Logger.log('続きの状態が見つからないので終わります（作り直しなどで消えたため）'); return; }
  if (st0 && st0.backfill) backfill = true;
  const queue = backfill ? JSON.parse(P.getProperty('npsans_queue') || '[]') : [];
  if (backfill && !queue.length) { Logger.log('過去の CSV の取り込みは終わっています'); return; }
  const src = st0 && st0.srcId ? npsAnsFile_(st0.srcId) : backfill ? npsAnsFile_(queue[0]) : npsAnsSource_(), sig = src.id + ':' + src.updated;
  if (!force && !cont && P.getProperty('npsans_done') === sig) { Logger.log('アンケートの CSV は前回から変わっていません：' + src.name); return; }
  const targets = npsAnsTargets_(); if (!targets.length) throw new Error('NPSANS_AREAS のエリアが見つからないか、出来事表のマスタに店がありません');
  const keepN = Number(P.getProperty('NPSANS_MONTHS') || 13), now = new Date(), minYm = Utilities.formatDate(new Date(now.getFullYear(), now.getMonth() - keepN + 1, 1), 'Asia/Tokyo', 'yyyy-MM');
  const codeArea = {}; targets.forEach((a, i) => a.codes.forEach(c => { codeArea[c] = i; }));
  const re = new RegExp('(?:^|,)\\s*"?\\s*(' + Object.keys(codeArea).join('|') + ')\\s*_');
  // 途中から続けるとき（6分の制限の前に区切って、1分後に続きを読む）
  let st = st0 && st0.sig === sig ? st0 : null;
  if (!st) st = { sig: sig, srcId: src.id, backfill: !!backfill, fromD: backfill ? (P.getProperty('npsans_from') || '') : '', pos: 0, carry: '', enc: '', cols: null, rows: targets.map(() => []), n: 0 };
  st.dx = st.dx || { rec: 0, loose: 0, looseEx: [], noDate: 0, dateEx: [], resync: 0, long: 0, days: {} };
  st.dx.lre = new RegExp('(^|[^0-9])(' + Object.keys(codeArea).join('|') + ')([^0-9]|$)'); // 診断用：店コードらしい数字があるのに拾えなかった回答を数える
  const token = ScriptApp.getOAuthToken(), url = 'https://www.googleapis.com/drive/v3/files/' + src.id + '?alt=media&supportsAllDrives=true';
  while (st.pos < src.size) {
    if (Date.now() - t0 > 270000) { // 4分半で区切る
      const json = JSON.stringify(st); let f = null; try { f = wid ? DriveApp.getFileById(wid) : null; } catch (e) { f = null; }
      if (f) f.setContent(json); else { f = DriveApp.createFile('npsans_work.json', json, MimeType.PLAIN_TEXT); P.setProperty('npsans_work', f.getId()); }
      ScriptApp.newTrigger('npsAnsContinue_').timeBased().after(60 * 1000).create();
      Logger.log('続きは1分後：' + Math.round(st.pos / src.size * 100) + '%'); return;
    }
    const end = Math.min(src.size, st.pos + NPSANS_CHUNK) - 1;
    const res = UrlFetchApp.fetch(url, { headers: { Authorization: 'Bearer ' + token, Range: 'bytes=' + st.pos + '-' + end }, muteHttpExceptions: true });
    if (res.getResponseCode() !== 206 && res.getResponseCode() !== 200) throw new Error('アンケートの CSV を読めませんでした（' + res.getResponseCode() + '）');
    const bytes = res.getContent(), len = bytes.length; let cut = len;
    if (end < src.size - 1) { let i = len - 1; while (i >= 0 && bytes[i] !== 10) i--; if (i < 0) throw new Error('CSV の1行が長すぎます'); cut = i + 1; }
    if (!st.enc) { const head = Utilities.newBlob(bytes.slice(0, Math.min(len, 4000))).getDataAsString('UTF-8'); st.enc = head.indexOf('回答日時') >= 0 ? 'UTF-8' : 'Shift_JIS'; }
    let text = res.getContentText(st.enc); if (cut < len) text = text.slice(0, text.lastIndexOf('\n') + 1);
    st.pos += cut;
    const lines = (st.carry + text).split('\n'); st.carry = lines.pop(); // 最後の行は次の分とつなげる
    let rec = null, odd = false, nl = 0;
    for (let i = 0; i < lines.length; i++) {
      const L = lines[i]; let q = 0, j = L.indexOf('"'); while (j >= 0) { q++; j = L.indexOf('"', j + 1); }
      // 引用符の数がずれていても、「識別ID,回答日時,…」で始まる行は新しい回答として区切り直す（前の回答を巻き込んで消さないように）
      if (rec != null && odd && NPSANS_START.test(L)) { st.dx.resync++; npsAnsTake_(st, rec, re, codeArea, minYm); rec = null; odd = false; nl = 0; }
      rec = rec == null ? L : rec + '\n' + L; nl++; if (q % 2) odd = !odd;
      if (!odd) { if (nl > 30) st.dx.long++; npsAnsTake_(st, rec, re, codeArea, minYm); rec = null; nl = 0; }
    }
    if (rec != null) st.carry = rec + '\n' + st.carry; // 改行を含む値の途中で区切れたときは、次の分とつなげる
  }
  if (st.carry.trim()) npsAnsTake_(st, st.carry, re, codeArea, minYm); // 改行で終わっていない最後の行
  st.carry = '';
  // エリアごと・月ごとに保存。CSV は直近1週間分だけなので、上書きせずに足していく：
  // 今回の CSV の期間（いちばん古い日〜新しい日）の回答だけ入れ替え、それ以外の日の回答は前のまま残す。残す月数より古いものは消す
  const allDays = st.rows.reduce((a, rs) => a.concat(rs.map(r => r.t.slice(0, 10))), []).sort(), dmin = allDays[0] || '', dmax = allDays[allDays.length - 1] || '';
  const written = [];
  targets.forEach((a, i) => {
    const byYm = {}; st.rows[i].forEach(r => { const ym = r.t.slice(0, 7); (byYm[ym] = byYm[ym] || []).push(r); });
    const area = DriveApp.getFolderById(a.id), it = area.getFoldersByName(HISTORY_NAME), fo = it.hasNext() ? it.next() : area.createFolder(HISTORY_NAME);
    const have = {}; const fs = fo.getFiles(); while (fs.hasNext()) { const f = fs.next(), mm = f.getName().match(/^npsans_(\d{4}-\d{2})\.json$/); if (!mm) continue; if (mm[1] < minYm) { try { f.setTrashed(true); } catch (e) { /* 続ける */ } } else have[mm[1]] = f; }
    Object.keys(byYm).sort().forEach(ym => {
      let old = { rows: [], srcs: [] }; if (have[ym]) { try { old = JSON.parse(have[ym].getBlob().getDataAsString('UTF-8')); } catch (e) { old = { rows: [], srcs: [] }; } }
      const keep = (old.rows || []).filter(r => { const d = r.t.slice(0, 10); return d < dmin || d > dmax; });
      const rows = keep.concat(byYm[ym]).sort((x, y) => x.t < y.t ? -1 : x.t > y.t ? 1 : 0);
      const srcs = (old.srcs || (old.src ? [old.src] : [])).filter(x => x !== src.name).concat([src.name]);
      const json = JSON.stringify({ ym: ym, area: a.id, src: src.name, srcs: srcs, built: new Date().toISOString(), codes: a.codes, from: rows.length ? rows[0].t.slice(0, 10) : '', to: rows.length ? rows[rows.length - 1].t.slice(0, 10) : '', rows: rows });
      if (have[ym]) have[ym].setContent(json); else fo.createFile('npsans_' + ym + '.json', json, MimeType.PLAIN_TEXT);
      written.push(a.name + ' ' + ym + '：今回' + byYm[ym].length + '件＋前から' + keep.length + '件＝' + rows.length + '件'); });
  });
  if (!backfill) P.setProperty('npsans_done', sig);
  { const w = P.getProperty('npsans_work'); if (w) { try { DriveApp.getFileById(w).setTrashed(true); } catch (e) { /* 続ける */ } P.deleteProperty('npsans_work'); } }
  if (backfill) { const q = JSON.parse(P.getProperty('npsans_queue') || '[]').filter(id => id !== src.id); P.setProperty('npsans_queue', JSON.stringify(q));
    if (q.length) { ScriptApp.newTrigger('npsAnsBackfillNext_').timeBased().after(60 * 1000).create(); written.push('→ 残り' + q.length + 'ファイル。1分後に次を読みます'); } else written.push('→ 過去の CSV の取り込みが終わりました'); }
  const dx = st.dx || {}, dd = Object.keys(dx.days || {}).sort((a, b) => { const p = x => x.split('/').map(Number); const [am, ad] = p(a), [bm, bd] = p(b); return am - bm || ad - bd; });
  const diag = '診断：CSV の回答 ' + (dx.rec || 0) + '件のうちエリアの店 ' + st.n + '件'
    + '\n　日ごと：' + dd.map(k => k + ' ' + dx.days[k]).join('・')
    + (dx.loose ? '\n　店コードの書き方が違って拾えなかった：' + dx.loose + '件（例：' + dx.looseEx.join(' ／ ') + '）' : '')
    + (dx.noDate ? '\n　回答日時が読めなかった：' + dx.noDate + '件（例：' + dx.dateEx.join(' ／ ') + '）' : '')
    + (dx.resync ? '\n　引用符のずれを区切り直した：' + dx.resync + '回' : '') + (dx.long ? '\n　30行を超える回答：' + dx.long + '件' : '');
  Logger.log('アンケートを分けました：' + src.name + '・' + st.n + '件・' + Math.round((Date.now() - t0) / 1000) + '秒\n' + diag + '\n' + (written.join('\n') || '（書き込んだ月なし）'));
}
/** CSV の1件：最初の1件は見出し。エリアの店の回答で、残す月のものだけ必要な列を取っておく */
function npsAnsTake_(st, r, re, codeArea, minYm) {
  if (!st.cols) { st.cols = npsAnsCols_(npsCsvSplit_(r.replace(/^\uFEFF/, '')).map(x => String(x).trim())); if (st.cols.t < 0 || st.cols.s < 0) throw new Error('CSV に「回答日時」「推奨度」の列がありません'); return; }
  const dx = st.dx; dx.rec++;
  const m = r.match(re);
  if (!m) { if (dx.lre && dx.lre.test(r)) { dx.loose++; if (dx.looseEx.length < 3) { const w = npsCsvSplit_(r); dx.looseEx.push(w.slice(0, 4).map(x => String(x).slice(0, 30)).join(' | ')); } } return; }
  const v = npsCsvSplit_(r), C = st.cols, tv = String(v[C.t] || '').trim(), tm = tv.match(/^(\d{4})\D(\d{1,2})\D(\d{1,2})\D+(\d{1,2}):(\d{2})/);
  if (!tm) { dx.noDate++; if (dx.dateEx.length < 3) dx.dateEx.push(tv.slice(0, 30) || '（空）'); return; }
  { const dk = tm[2] + '/' + tm[3]; dx.days[dk] = (dx.days[dk] || 0) + 1; }
  const ym = tm[1] + '-' + ('0' + tm[2]).slice(-2); if (ym < minYm) return;
  if (st.fromD && ym + '-' + ('0' + tm[3]).slice(-2) < st.fromD) return; // 過去分の取り込み：指定の日より前は入れない
  const g = k => (k >= 0 ? String(v[k] == null ? '' : v[k]).trim() : '');
  st.rows[codeArea[m[1]]].push({ c: m[1], t: ym + '-' + ('0' + tm[3]).slice(-2) + ' ' + ('0' + tm[4]).slice(-2) + ':' + tm[5], s: g(C.s), d: g(C.d), b: g(C.b), f: C.fac.map(g), ng: C.ng.map(g), ok: g(C.ok), st: g(C.st), cm: g(C.cm) });
  st.n++;
}
/** エディタで1回実行：毎週月曜の昼に、アンケートの回答を分ける（CSV が変わっていなければ何もしない） */
function setupNpsAnswersTrigger() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'npsAnsWeekly_').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('npsAnsWeekly_').timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(12).inTimezone('Asia/Tokyo').create();
  ScriptApp.newTrigger('npsAnsWeekly_').timeBased().onWeekDay(ScriptApp.WeekDay.TUESDAY).atHour(12).inTimezone('Asia/Tokyo').create();
  Logger.log('毎週 月曜・火曜の12時台に、アンケートの回答を分けます（月曜に CSV が更新されていなければ火曜に）');
}
/** 画面用：エリアの履歴データにある npsans_年月.json（yms の月だけ） */
function getNpsAnswers(areaIds, yms) {
  const want = {}; (yms || []).forEach(y => { if (/^\d{4}-\d{2}$/.test(y)) want['npsans_' + y + '.json'] = 1; });
  const out = [];
  (areaIds || []).forEach(id => { const it = DriveApp.getFolderById(id).getFoldersByName(HISTORY_NAME);
    while (it.hasNext()) { const fs = it.next().getFiles(); while (fs.hasNext()) { const f = fs.next(); if (want[f.getName()]) out.push(f.getBlob().getDataAsString('UTF-8')); } } });
  return out;
}

/* ===== 店長へのヒアリングメール：これからの日で、計画労働時間が「客数予測からの標準時間×予算標準比」を大きく超える日（平日5時間・土日祝10時間以上）の理由を聞く =====
   画面（AM がデータを読み込んだとき）が「履歴データ/laborplan.json」に超過日の一覧を保存し、毎週月曜にそれを使って直営店の店長へ送る。
   スクリプト プロパティ：LABOR_MAIL_LIVE＝1 で店長に送る（それまでは AM 自身にだけ送るテスト）、LABOR_MAIL_AREAS＝送るエリア（既定 髙谷エリア）、
   MGR_EMAIL_店舗コード＝店長のアドレスを手で決める（ディレクトリで見つからないとき） */
const LH_FILE = 'laborplan.json', LH_MAX_AGE_DAYS = 3;
/** 画面から：超過日の一覧を保存（エリアの編集者だけ） */
function saveLaborPlan(areaId, json) {
  const area = DriveApp.getFolderById(areaId), it = area.getFoldersByName(HISTORY_NAME), fo = it.hasNext() ? it.next() : area.createFolder(HISTORY_NAME);
  const old = fo.getFilesByName(LH_FILE); if (old.hasNext()) old.next().setContent(json); else fo.createFile(LH_FILE, json, MimeType.PLAIN_TEXT);
  return true;
}
function lhRead_(areaId) { const it = DriveApp.getFolderById(areaId).getFoldersByName(HISTORY_NAME); while (it.hasNext()) { const f = it.next().getFilesByName(LH_FILE); if (f.hasNext()) return JSON.parse(f.next().getBlob().getDataAsString('UTF-8')); } return null; }
const LH_WD = ['日', '月', '火', '水', '木', '金', '土'];
/** 1店分のメール本文 */
function lhBody_(mgr, amName, st, plan) {
  const md = d => +d.slice(5, 7) + '/' + +d.slice(8, 10), f1 = v => Number(v).toFixed(1);
  const lines = st.days.map(x => '・' + md(x.d) + '(' + LH_WD[x.w] + ')' + (x.type === 2 ? '［土日祝］' : '［平日］') + '　計画 ' + f1(x.planH) + 'h ／ 目安 ' + f1(x.target) + 'h（客数予測 ' + x.custFc + '人' + (x.mgrFc ? '' : '・見込み') + '）→ +' + f1(x.over) + 'h\n　　理由：');
  return (mgr ? String(mgr).split(/[\s　]/)[0] + 'さん\n\n' : '') + 'お疲れさまです。' + (amName ? String(amName).split(/[\s　]/)[0] + 'です。' : '') + '\n\n'
    + st.name + 'の勤務計画で、客数予測に対する標準時間×予算標準比（' + (st.br * 100).toFixed(1) + '%）を大きく超えている日があります。\n'
    + '日ごとに、超えている理由（団体予約・新人の教育・棚卸・設備工事など）を、このメールに返信で教えてください。\n特に理由がない日は、シフトの見直しをお願いします。\n\n'
    + lines.join('\n') + '\n\n'
    + '※ 目安＝客数予測からの標準時間×予算標準比。対象は平日+5時間以上、土日祝+10時間以上の日です。\n※ ' + String(plan.asOf || '').replace(/^(\d{4})-(\d{2})-(\d{2}).*/, (m, y, mo, d) => +mo + '/' + +d) + '時点の売上集計表・勤務計画から作成しています（予算差異アナライザー）。';
}
/** エディタで実行・毎週月曜の自動実行：ヒアリングメールを送る（LABOR_MAIL_LIVE が 1 でなければ、自分にだけ送るテスト） */
function sendLaborHearing() { return lhSend_(); }
function laborHearingWeekly_() { return lhSend_(); }
function lhSend_(areaIdOnly) {
  const P = PropertiesService.getScriptProperties(), live = P.getProperty('LABOR_MAIL_LIVE') === '1', me = Session.getEffectiveUser().getEmail();
  const want = (P.getProperty('LABOR_MAIL_AREAS') || '髙谷エリア').split(/[,、]/).map(s => MGR_NZ(s)).filter(Boolean);
  const areas = folderTree_().areas.filter(a => areaIdOnly ? a.id === areaIdOnly : want.indexOf(MGR_NZ(a.name)) >= 0);
  const today = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd'), log = [];
  areas.forEach(a => {
    const plan = lhRead_(a.id), age = plan ? (Date.now() - new Date(plan.savedAt).getTime()) / 864e5 : Infinity;
    if (!plan || age > LH_MAX_AGE_DAYS) {
      MailApp.sendEmail({ to: me, subject: '【ヒアリングメール】' + a.name + '：データが古いため送っていません', body: a.name + 'の勤務計画のデータが' + (plan ? Math.floor(age) + '日前' : 'まだ保存されていない') + 'ため、店長へのヒアリングメールを送っていません。\n予算差異アナライザーで「最新のデータを読み込む」を押してから、「人」タブの「店長へのヒアリング」の［今すぐ送る］を押してください。' });
      log.push(a.name + '：データが古いので送らず（' + me + ' に通知）'); return; }
    const mgrs = {}; managerList_(String(a.name).replace(/エリア$/, '')).forEach(r => { mgrs[r.code] = r; });
    let mails = {}; try { getManagerEmails(a.name).forEach(r => { mails[r.code] = r.email; }); } catch (e) { mails = {}; }
    (plan.stores || []).forEach(st => {
      const m = mgrs[st.code]; if (!m || !/^直営/.test(m.kind)) return;
      st = Object.assign({}, st, { days: st.days.filter(x => x.d >= today) }); if (!st.days.length) return;
      const to = P.getProperty('MGR_EMAIL_' + st.code) || mails[st.code] || '';
      const subject = '【勤務計画の確認】' + st.name + '：予算標準比を大きく超える日が' + st.days.length + '日あります（理由を教えてください）';
      const body = lhBody_(m.manager, m.am, st, plan);
      if (!live) { MailApp.sendEmail({ to: me, subject: '［テスト：本来の宛先 ' + m.manager + ' ' + (to || 'アドレス不明') + '］' + subject, body: body }); log.push(st.name + '：テスト送信（' + st.days.length + '日）'); }
      else if (to) { MailApp.sendEmail({ to: to, cc: me, subject: subject, body: body }); log.push(st.name + '：' + m.manager + ' に送信（' + st.days.length + '日）'); }
      else { MailApp.sendEmail({ to: me, subject: '【ヒアリングメール】' + st.name + '：店長のアドレスが不明で送れませんでした', body: 'スクリプト プロパティ MGR_EMAIL_' + st.code + ' に店長のアドレスを入れてください。\n\n---- 送る予定だった内容 ----\n' + body }); log.push(st.name + '：アドレス不明（' + me + ' に通知）'); }
    });
  });
  Logger.log((live ? '【本番】' : '【テスト：自分宛て】') + '\n' + (log.join('\n') || '送る日がありませんでした'));
  return log;
}
/** 画面から：いま保存した一覧で、そのエリアのヒアリングメールを送る */
function sendLaborHearingNow(areaId) { return lhSend_(areaId); }
/** エディタで1回実行：毎週月曜の9時台にヒアリングメールを送る */
function setupLaborHearingTrigger() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'laborHearingWeekly_').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('laborHearingWeekly_').timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(9).inTimezone('Asia/Tokyo').create();
  Logger.log('毎週月曜の9時台に、店長へのヒアリングメールを送ります（LABOR_MAIL_LIVE が 1 になるまでは自分宛てのテスト）');
}

/* ===== シフト（パターンシフト基本線）：月ごとのフォルダ「2026年11月パターンシフト基本線」に、店ごとの .xlsx「02375_焼肉きんぐ_名古屋上飯田.xlsx」。アプリは読むだけ ===== */
// 変えるときはスクリプト プロパティ SHIFT_FOLDER_ID
const SHIFT_FOLDER_DEFAULT = '13QKC4aPxy7yiRvmz4cBur4sK-Q9n2x_4';
/** 月のフォルダの一覧（新しい順）と、ym（'2026-11'。省略で最新）のフォルダにある店ごとのファイル */
function listShiftFiles(ym) {
  const root = DriveApp.getFolderById(PropertiesService.getScriptProperties().getProperty('SHIFT_FOLDER_ID') || SHIFT_FOLDER_DEFAULT);
  const months = [], it = root.getFolders();
  while (it.hasNext()) {
    const f = it.next(), m = f.getName().match(/(\d{4})\s*年\s*(\d{1,2})\s*月/);
    if (m) months.push({ ym: m[1] + '-' + ('0' + m[2]).slice(-2), name: f.getName(), id: f.getId() });
  }
  months.sort((a, b) => a.ym < b.ym ? 1 : a.ym > b.ym ? -1 : 0);
  const pick = months.filter(x => x.ym === ym)[0] || months[0];
  const files = [];
  const scan = folder => { const fi = folder.getFiles(); while (fi.hasNext()) { const f = fi.next(), name = f.getName(), m = name.match(/^(\d{3,6})_/);
    if (m && (/\.xlsx$/i.test(name) || f.getMimeType() === MimeType.GOOGLE_SHEETS)) files.push({ id: f.getId(), name: name, code: m[1], updated: f.getLastUpdated().getTime() }); } };
  if (pick) scan(DriveApp.getFolderById(pick.id)); else scan(root); // 月のフォルダがなければ直下のファイル
  return { ym: pick ? pick.ym : '', folder: pick ? pick.name : root.getName(), months: months.map(x => ({ ym: x.ym, name: x.name })), files: files };
}

/* ===== アプリ会員数（スプレッドシート「アプリ会員数57期～」。月ごとのシートに店ごとの獲得数・客数）：アプリは読むだけ ===== */
// 変えるときはスクリプト プロパティ MEMBER_SHEET_ID
const MEMBER_SHEET_DEFAULT = '1N-i-gFwICl-HAq1cwz9gQwdp9dpyOJBCdI2zkAux7Nk';
const memberId_ = () => PropertiesService.getScriptProperties().getProperty('MEMBER_SHEET_ID') || MEMBER_SHEET_DEFAULT;
/** 更新日時（変わっていなければ画面側は前に読んだ結果を使う） */
function getMemberInfo() { const f = DriveApp.getFileById(memberId_()); return { id: f.getId(), name: f.getName(), updated: f.getLastUpdated().getTime() }; }
function getMemberFile() { return getFile(memberId_()); }

/* ===== JustPass 受付データ実績（スプレッドシート。月ごとのシート「2026.11」に店ごと・受付方法ごとの受付数・CA数・CA率）：アプリは読むだけ ===== */
// 変えるときはスクリプト プロパティ JUSTPASS_SHEET_ID
const JUSTPASS_SHEET_DEFAULT = '1J1r6_U0Wzy4bCod04b5HBHJ-h1kovX6ZSuxiwbJac0U';
const justpassId_ = () => PropertiesService.getScriptProperties().getProperty('JUSTPASS_SHEET_ID') || JUSTPASS_SHEET_DEFAULT;
function getJustpassInfo() { const f = DriveApp.getFileById(justpassId_()); return { id: f.getId(), name: f.getName(), updated: f.getLastUpdated().getTime() }; }
function getJustpassFile() { return getFile(justpassId_()); }

/* ===== 曜日差（スプレッドシート「曜日差（2025.3～）」。月ごとのシート「2611」に店ごとの曜日差と曜日差込みの前年比）：アプリは読むだけ ===== */
// 変えるときはスクリプト プロパティ WEEKDAY_SHEET_ID
const WEEKDAY_SHEET_DEFAULT = '1sMU47rPKyaOK4HpFczWZXboncwTWq1SYzlIyYKp0ya8';
const weekdayId_ = () => PropertiesService.getScriptProperties().getProperty('WEEKDAY_SHEET_ID') || WEEKDAY_SHEET_DEFAULT;
function getWeekdayInfo() { const f = DriveApp.getFileById(weekdayId_()); return { id: f.getId(), name: f.getName(), updated: f.getLastUpdated().getTime() }; }
function getWeekdayFile() { return getFile(weekdayId_()); }

/* ===== 読み取り結果の共有（共有ドライブに置く）=====
 * 画面側で読み取った結果（使う項目だけ・gzip圧縮）を、元ファイルごとに1つ置く。ほかの人・ほかの端末は、元ファイルが変わっていなければこれを受け取るだけで済む
 * （iPhoneはウェブアプリの中の保存が閉じると消えるため、端末に保存しておく仕組みが効かない）
 * 置き場所：エリアのファイル＝エリア/履歴データ/読み取り結果、共通のファイル＝共通/読み取り結果
 * ファイル名：「<読み取り方の版>~<元ファイルID>~<元ファイルの更新日時>.json.gz」
 */
const PARSED_NAME = '読み取り結果';
// 読み取り結果の名前：版~元ファイルのID~更新日時（共通の全店ファイルをエリアごとに分けたものは ~エリアのID、目録は ~meta が付く）.json.gz
const PARSED_RE = /^([0-9a-f]{4,12})~([\w-]+)~(\d+)(?:~([\w-]+))?\.json\.gz$/;
const PKEY_RE = /^([0-9a-f]{4,12})~([\w-]+)~(\d+)(?:~([\w-]+))?$/;
/** 共通フォルダのID（毎回ルートをたどると遅いので、覚えてある一覧を使う） */
function commonId_() { const s = PropertiesService.getScriptProperties().getProperty(TREE_KEY); const t = s ? JSON.parse(s) : folderTree_(); return t.common; }
/** 置き場所のフォルダ（where＝エリアのフォルダID か 'common'）。create のときはなければ作る */
function parsedFolders_(where, create) {
  const out = [];
  const sub = (parent) => { const it = parent.getFoldersByName(PARSED_NAME); let n = 0; while (it.hasNext()) { out.push(it.next()); n++; } if (!n && create) out.push(parent.createFolder(PARSED_NAME)); };
  if (where === 'common') { const id = commonId_(); if (id) sub(DriveApp.getFolderById(id)); return out; }
  const area = DriveApp.getFolderById(where), it = area.getFoldersByName(HISTORY_NAME); let n = 0;
  while (it.hasNext()) { sub(it.next()); n++; }
  if (!n && create) sub(area.createFolder(HISTORY_NAME));
  return out;
}
/** keys（「版~ID~更新日時」）のうち、置いてあるものの中身（base64）。where の一覧（エリアのフォルダID・'common'）から探す */
function getParsed(wheres, keys) {
  // 名前で直接探す（共通の読み取り結果はエリアごとに分けたものが多く、フォルダを全部見ると遅い）
  const out = {}; let total = 0;
  (wheres || []).forEach(w => {
    let fs = []; try { fs = parsedFolders_(w, false); } catch (e) { return; }
    (keys || []).slice(0, 60).forEach(k => {
      if (out[k] || total > 30e6 || !PKEY_RE.test(String(k))) return;
      fs.some(fo => { const it = fo.getFilesByName(k + '.json.gz'); if (!it.hasNext()) return false;
        try { const b = Utilities.base64Encode(it.next().getBlob().getBytes()); out[k] = b; total += b.length; } catch (e) { /* 読めないものは飛ばす */ } return true; });
    });
  });
  return out;
}
/** 読み取り結果を置く（同じ元ファイルの古い結果は消す）。フォルダの編集権限がない人は置けない（読むことはできる） */
function putParsed(where, key, b64) { return putParsedMany(where, [{ key: key, b64: b64 }]); }
/** 読み取り結果をまとめて置く（items＝[{ key, b64 }]。共通の全店ファイルのエリアごとの結果を1回で置く）。同じ元ファイルで版・更新日時が違う古い結果は消す */
function putParsedMany(where, items) {
  if (where !== 'common' && !/^[\w-]+$/.test(String(where))) throw new Error('保存する内容が不正です');
  items = (items || []).slice(0, 100); let size = 0;
  const ms = items.map(x => { const m = String(x && x.key || '').match(PKEY_RE); if (!m) throw new Error('保存する内容が不正です'); size += String(x.b64 || '').length; return m; });
  if (size > 40e6) throw new Error('大きすぎます');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const fs = parsedFolders_(where, true), cur = {};
    ms.forEach(m => { cur[m[2]] = m[1] + '~' + m[3]; });
    fs.forEach(fo => { const it = fo.getFiles(); while (it.hasNext()) { const f = it.next(), x = f.getName().match(PARSED_RE);
      if (x && cur[x[2]] && cur[x[2]] !== x[1] + '~' + x[3]) { try { f.setTrashed(true); } catch (e) { /* 消せなくても続ける */ } } } });
    items.forEach(x => { const name = x.key + '.json.gz';
      if (!fs.some(fo => fo.getFilesByName(name).hasNext())) fs[0].createFile(Utilities.newBlob(Utilities.base64Decode(x.b64), 'application/gzip', name)); });
    // 6時間に1回：60日使われていない（作り直されていない）結果を消す
    const cache = CacheService.getScriptCache(), ck = 'pclean_' + where;
    if (!cache.get(ck)) { cache.put(ck, '1', 21600); const limit = Date.now() - 60 * 864e5;
      fs.forEach(fo => { const it = fo.getFiles(); while (it.hasNext()) { const f = it.next(); if (PARSED_RE.test(f.getName()) && f.getLastUpdated().getTime() < limit) { try { f.setTrashed(true); } catch (e) { /* 続ける */ } } } }); }
  } finally { lock.releaseLock(); }
  return true;
}
/** 出来事表の更新日時（変わっていなければ、置いてある読み取り結果を使う） */
/**
 * チラシの発注資料の部数を、出来事表「【販促内容】店舗」の店の欄（折込日の月）に書き足す。items＝[{ code, ym:'2026-12', text }]
 * 開いている人の権限で書く（出来事表の編集権限がない人は書けない）。すでに部数が書いてある欄・同じ文がある欄には書かない。もとの文は消さない
 */
function writeEventsFlyer(items) {
  if (!Array.isArray(items) || !items.length) return { written: [], skipped: [] };
  if (items.length > 300) throw new Error('一度に書ける件数を超えています');
  const id = PropertiesService.getScriptProperties().getProperty('EVENTS_SHEET_ID') || EVENTS_SHEET_DEFAULT;
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    let sh;
    try { sh = SpreadsheetApp.openById(id).getSheetByName('【販促内容】店舗'); } catch (e) { throw new Error('出来事表を開けませんでした（' + e.message + '）'); }
    if (!sh) throw new Error('出来事表に「【販促内容】店舗」のシートがありません');
    const v = sh.getDataRange().getDisplayValues(), nz = c => String(c == null ? '' : c).normalize('NFKC').trim().replace(/^0+(?=\d)/, '');
    let hr = -1, cols = {}, codeCol = 0;
    for (let i = 0; i < Math.min(v.length, 30) && hr < 0; i++) { const c = {};
      v[i].forEach((t, j) => { const m = String(t).normalize('NFKC').replace(/\s/g, '').match(/^(\d{4})年(\d{1,2})月$/); if (m) c[m[1] + '-' + ('0' + m[2]).slice(-2)] = j; });
      if (Object.keys(c).length >= 3) { hr = i; cols = c; } }
    if (hr < 0) throw new Error('出来事表「【販促内容】店舗」の月の見出し（「2026年 12月」）が見つかりません');
    for (let i = hr; i < Math.min(v.length, hr + 5); i++) { const j = v[i].findIndex(t => String(t).replace(/\s/g, '') === '店舗コード'); if (j >= 0) { codeCol = j; break; } }
    const rowOf = {}; for (let i = hr + 1; i < v.length; i++) { const c = nz(v[i][codeCol]); if (/^\d{3,}$/.test(c) && rowOf[c] == null) rowOf[c] = i; }
    const written = [], skipped = [];
    items.forEach(it => {
      const code = nz(it.code), text = String(it.text || '').slice(0, 500), r = rowOf[code], c = cols[it.ym];
      if (!text) return;
      if (r == null) { skipped.push({ code: it.code, ym: it.ym, why: '出来事表に店がない' }); return; }
      if (c == null) { skipped.push({ code: it.code, ym: it.ym, why: '出来事表にその月の列がない' }); return; }
      const cell = sh.getRange(r + 1, c + 1), cur = String(cell.getDisplayValue() || '');
      if (cur.indexOf(text) >= 0) { skipped.push({ code: it.code, ym: it.ym, why: 'すでに書いてある' }); return; }
      if (/\d[\d,]{2,}\s*部|\d\s*万\s*部/.test(cur.normalize('NFKC'))) { skipped.push({ code: it.code, ym: it.ym, why: 'すでに部数が書いてある' }); return; }
      const value = cur ? cur + '\n' + text : text;
      cell.setValue(value); written.push({ code: it.code, ym: it.ym, value: value });
    });
    SpreadsheetApp.flush();
    return { written: written, skipped: skipped };
  } catch (e) {
    console.warn('writeEventsFlyer', e && e.stack || e);
    const m = String(e && e.message || e);
    // 権限らしいエラーでも、本当の原因（アプリの承認・シートの保護など）が分かるように元の文も出す
    if (/permission|権限|access|protect|保護/i.test(m)) throw new Error('出来事表に書き込めませんでした。元のエラー：' + m + '（管理者が Apps Script で checkEventsWrite を実行すると原因が分かります）');
    throw e;
  } finally { lock.releaseLock(); }
}
/** 出来事表に書けるかの確認（Apps Script のエディタで実行して、ログを見る）。シートの保護・自分が編集できるか・アプリの承認を確かめる。出来事表には書き込まない */
function checkEventsWrite() {
  const id = PropertiesService.getScriptProperties().getProperty('EVENTS_SHEET_ID') || EVENTS_SHEET_DEFAULT;
  let me = ''; try { me = Session.getActiveUser().getEmail(); } catch (e) { /* 取れなくても続ける */ }
  console.log('実行した人：' + (me || '（取得できません）') + '／出来事表：' + id);
  try { const f = DriveApp.getFileById(id); console.log('ファイル：' + f.getName() + '／オーナー：' + (f.getOwner() ? f.getOwner().getEmail() : '共有ドライブ') + '／編集者に自分がいる：' + f.getEditors().some(u => u.getEmail() === me)); } catch (e) { console.log('ドライブで開けません：' + e.message); }
  let ss; try { ss = SpreadsheetApp.openById(id); } catch (e) { console.log('スプレッドシートを開けません：' + e.message); return; }
  const sh = ss.getSheetByName('【販促内容】店舗'); if (!sh) { console.log('「【販促内容】店舗」のシートがありません'); return; }
  const ps = sh.getProtections(SpreadsheetApp.ProtectionType.SHEET).concat(sh.getProtections(SpreadsheetApp.ProtectionType.RANGE));
  console.log('保護：' + (ps.length ? ps.map(p => (p.getRange ? p.getRange().getA1Notation() : 'シート全体') + (p.isWarningOnly() ? '（警告だけ）' : '') + '・自分が編集できる＝' + p.canEdit()).join('／') : 'なし'));
  try { console.log('ドライブ上の自分の権限：' + DriveApp.getFileById(id).getAccess(me)); } catch (e) { console.log('権限を確認できません：' + e.message); } // 出来事表には書き込まない（確認だけ）
}
function getEventsInfo() { const f = DriveApp.getFileById(PropertiesService.getScriptProperties().getProperty('EVENTS_SHEET_ID') || EVENTS_SHEET_DEFAULT); return { id: f.getId(), name: f.getName(), updated: f.getLastUpdated().getTime() }; }
