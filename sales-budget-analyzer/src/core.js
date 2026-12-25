/* ===== 分析コア（ブラウザ/Node共通） ===== */
const SHEET_CUR = '貼①【集計表】';
const SHEET_PREV = '貼①【集計表】 (前年)';
const DAYTYPES = ['平日', '休前日', '土曜', '日祝日'];
const WEEKDAYS = ['月', '火', '水', '木', '金', '土', '日'];
// 時間帯（オーダー時刻ベース）。0時は24として扱う
const BANDS = [
  { key: 'lunch', name: 'ランチ', label: '11–14時', hours: [9, 10, 11, 12, 13, 14] },
  { key: 'idle', name: 'アイドル', label: '15–16時', hours: [15, 16] },
  { key: 'early', name: 'ディナー前半', label: '17–18時', hours: [17, 18] },
  { key: 'peak', name: 'ディナーピーク', label: '19–20時', hours: [19, 20] },
  { key: 'late', name: 'ナイト', label: '21時以降', hours: [21, 22, 23, 24, 1, 2, 3, 4, 5, 6, 7, 8] },
];
const HOUR_TO_BAND = {};
BANDS.forEach((b, i) => b.hours.forEach(h => { HOUR_TO_BAND[h] = i; }));

function findSheet(wb, name) {
  if (wb.Sheets[name]) return wb.Sheets[name];
  const norm = s => s.replace(/[\s　]/g, '');
  const hit = wb.SheetNames.find(n => norm(n) === norm(name));
  return hit ? wb.Sheets[hit] : null;
}

function toDate(v) {
  if (v instanceof Date) return new Date(v.getFullYear(), v.getMonth(), v.getDate());
  if (typeof v === 'number') { // Excelシリアル
    const d = new Date(Math.round((v - 25569) * 86400000));
    return new Date(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate());
  }
  if (typeof v === 'string' && v) { const d = new Date(v); if (!isNaN(d)) return new Date(d.getFullYear(), d.getMonth(), d.getDate()); }
  return null;
}
const num = v => (typeof v === 'number' && isFinite(v)) ? v : (typeof v === 'string' && v.trim() !== '' && isFinite(+v) ? +v : 0);

/** 集計表シート → 日別レコード配列 */
function extractRows(XLSX, ws) {
  if (!ws) return [];
  const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null });
  let hr = aoa.findIndex(r => r && r.includes('店舗コード') && r.includes('営業日'));
  if (hr < 0) throw new Error('「店舗コード」「営業日」の見出し行が見つかりません');
  const H = aoa[hr];
  const col = name => H.indexOf(name);
  const need = { code: '店舗コード', name: '店舗名', date: '営業日', wd: '曜日', dt: '区分', weather: '天気', sales: '純売上高(合計)', cust: '客数(合計)', groups: '組数(合計)', kubun: '店舗区分', budget: '売上月次予算', custBudget: '客数月次予算', disc: '税抜値引(合計)', fc: 'FC区分', area: '営業部', cost: '原価', loss: '廃棄額', buy: '仕入高',
    salesFc: '売上日別予測', custFc: '客数日別予測', pSalesPos: '売上前年', pCustPos: '客数前年', staffAct: '社員労働時間(分)', paAct: 'P/A労働時間(分)', staffPlan: '社員労働時間日別予測(分)', paPlan: 'P/A労働時間日別予測(分)' };
  const C = {};
  for (const [k, n] of Object.entries(need)) C[k] = col(n);
  for (const k of ['code', 'date', 'sales', 'budget']) if (C[k] < 0) throw new Error(`列「${need[k]}」が見つかりません`);
  const hS = {}, hC = {};
  for (let h = 1; h <= 24; h++) {
    const hh = h === 24 ? 0 : h;
    hS[h] = col(`時間別売上${hh}時(オーダー時)`);
    hC[h] = col(`時間別客数${hh}時(オーダー時)`);
  }
  const out = [];
  for (let i = hr + 1; i < aoa.length; i++) {
    const r = aoa[i];
    if (!r || r[C.code] == null || r[C.code] === '') continue;
    const date = toDate(r[C.date]);
    if (!date) continue;
    const hourS = new Array(25).fill(0), hourC = new Array(25).fill(0);
    for (let h = 1; h <= 24; h++) { hourS[h] = hS[h] >= 0 ? num(r[hS[h]]) : 0; hourC[h] = hC[h] >= 0 ? num(r[hC[h]]) : 0; }
    let dt = C.dt >= 0 ? String(r[C.dt] || '') : '';
    let wd = C.wd >= 0 ? String(r[C.wd] || '') : '';
    if (!wd) wd = WEEKDAYS[(date.getDay() + 6) % 7];
    if (!DAYTYPES.includes(dt)) dt = wd === '土' ? '土曜' : wd === '日' ? '日祝日' : wd === '金' ? '休前日' : '平日';
    out.push({
      code: String(r[C.code]).trim(),
      name: String(r[C.name] || r[C.code]).replace(/^焼肉きんぐ/, ''),
      date, wd, dt,
      weather: C.weather >= 0 ? String(r[C.weather] || '') : '',
      sales: num(r[C.sales]), cust: num(r[C.cust]), groups: C.groups >= 0 ? num(r[C.groups]) : 0,
      budget: num(r[C.budget]), custBudget: C.custBudget >= 0 ? num(r[C.custBudget]) : 0,
      disc: C.disc >= 0 ? num(r[C.disc]) : 0,
      fc: C.fc >= 0 ? String(r[C.fc] || '') : '', kubun: C.kubun >= 0 ? String(r[C.kubun] || '').trim() : '',
      area: C.area >= 0 ? String(r[C.area] || '').trim() : '',
      cost: C.cost >= 0 ? num(r[C.cost]) : 0,
      loss: C.loss >= 0 ? num(r[C.loss]) : 0,
      buy: C.buy >= 0 ? num(r[C.buy]) : 0,
      // 店長の売上・客数予測（日別）と、労働時間の実績・計画（分。社員＋P/A）
      salesFc: C.salesFc >= 0 ? num(r[C.salesFc]) : 0, custFc: C.custFc >= 0 ? num(r[C.custFc]) : 0,
      // POSが出す前年（会社の業績資料と同じ前年：祝日・曜日をそろえた日の前年）。列がなければ null
      pSalesPos: C.pSalesPos >= 0 ? num(r[C.pSalesPos]) : null, pCustPos: C.pCustPos >= 0 ? num(r[C.pCustPos]) : null,
      staffAct: C.staffAct >= 0 ? num(r[C.staffAct]) : 0, minAct: (C.staffAct >= 0 ? num(r[C.staffAct]) : 0) + (C.paAct >= 0 ? num(r[C.paAct]) : 0),
      staffPlan: C.staffPlan >= 0 ? num(r[C.staffPlan]) : 0, minPlan: (C.staffPlan >= 0 ? num(r[C.staffPlan]) : 0) + (C.paPlan >= 0 ? num(r[C.paPlan]) : 0),
      hourS, hourC,
    });
  }
  return out;
}

/* ===== 追加データ（1時間ごと詳細・値引詳細） ===== */
function headerIndex(aoa, must, lim) {
  for (let i = 0; i < Math.min(aoa.length, lim || 10); i++) { const r = aoa[i]; if (r && must.every(m => r.includes(m))) return i; }
  return -1;
}
/* ===== 業績速報（日報）：日別・着地見込・累計。店ごとと、直営既存店・直営全店・FC全店・全体の合計 ===== */
/**
 * cur・prev：売上集計表の行（当年・前年）、stores：analyze の店（std・fc つき）、day：日報の日
 * 日別の前年は同じ曜日（364日前）、累計・着地の前年は同じ日付の範囲（ほかの分析と同じ）
 */
function perfReport(cur, prev, stores, day, opt) {
  opt = opt || {};
  const t = +day, y = day.getFullYear(), m = day.getMonth(), N = new Date(y, m + 1, 0).getDate();
  const dPrev = +new Date(y, m, day.getDate() - 364);
  const sameDay = (a, b) => a.getFullYear() === b.getFullYear() && a.getMonth() === b.getMonth() && a.getDate() === b.getDate();
  const H = v => v / 60;
  const base = s => {
    const rs = cur.filter(r => r.code === s.code && r.date.getMonth() === m);
    const d = rs.find(r => +r.date === t) || null;
    const cum = rs.filter(r => +r.date <= t);
    // 前年：売上集計表に POS の「売上前年」「客数前年」列があればそれ（会社の業績資料と同じ）。なければ前年のファイル（日別は同じ曜日、累計は同じ日付）
    const posOk = rs.length > 0 && rs.every(r => r.pSalesPos != null && r.pCustPos != null) && rs.some(r => r.pCustPos > 0);
    const pp = r => ({ sales: r.pSalesPos, cust: r.pCustPos });
    const ps = posOk ? rs.map(pp) : prev.filter(r => r.code === s.code);
    const pd = posOk ? (d && (d.pSalesPos > 0 || d.pCustPos > 0) ? pp(d) : null) : prev.find(r => r.code === s.code && +r.date === dPrev) || null;
    const pcum = posOk ? cum.map(pp) : ps.filter(r => r.date.getDate() <= day.getDate());
    const sd = s.std && s.std.days ? s.std.days[day.getDate() - 1] : null;
    const stdDays = s.std && s.std.days ? s.std.days.filter(x => x.date.getDate() <= day.getDate() && x.done && x.stdA) : [];
    const S = (a, k) => sum(a, r => r[k] || 0);
    const r0 = { code: s.code, name: s.name, fc: /^FC/i.test(s.fcKind || ''), kubun: (rs[0] || {}).kubun || '', company: s.company || '', isNew: s.isNew == null ? null : !!s.isNew };
    // 日別
    // 〜Base：予測・計画・前年・標準のある店の分だけ（合計の行で、ない店が混ざって比がおかしくならないように）
    r0.day = d ? { budget: d.budget, salesFc: d.salesFc, sales: d.sales, cust: d.cust, custFc: d.custFc, groups: d.groups, disc: d.disc, pSales: pd ? pd.sales : null, pCust: pd ? pd.cust : null,
      plan: d.minPlan ? H(d.minPlan) : 0, act: d.minAct ? H(d.minAct) : 0, std: sd && sd.stdA ? sd.stdA : 0, loss: d.loss,
      salesFcBase: d.salesFc ? d.sales : 0, custFcBase: d.custFc ? d.cust : 0, actPlanBase: d.minPlan ? H(d.minAct || 0) : 0, actStdBase: sd && sd.stdA ? H(d.minAct || 0) : 0,
      salesPBase: pd ? d.sales : 0, custPBase: pd ? d.cust : 0 } : null;
    // 累計（月初〜その日）
    r0.cum = { budget: S(cum, 'budget'), salesFc: S(cum, 'salesFc'), sales: S(cum, 'sales'), cust: S(cum, 'cust'), custFc: S(cum, 'custFc'), disc: S(cum, 'disc'), loss: S(cum, 'loss'),
      pSales: pcum.length ? S(pcum, 'sales') : null, pCust: pcum.length ? S(pcum, 'cust') : null, salesPBase: pcum.length ? S(cum, 'sales') : 0, custPBase: pcum.length ? S(cum, 'cust') : 0,
      custFcBase: sum(cum.filter(r => r.custFc), r => r.cust), custFcSum: S(cum.filter(r => r.custFc), 'custFc'),
      plan: H(S(cum, 'minPlan')), act: sum(stdDays, x => x.actH || 0), std: sum(stdDays, x => x.stdA || 0), planDone: sum(stdDays, x => x.planH || 0),
      wdAct: sum(stdDays.filter(x => x.type === 1), x => x.actH || 0), wdStd: sum(stdDays.filter(x => x.type === 1), x => x.stdA || 0),
      weAct: sum(stdDays.filter(x => x.type === 2), x => x.actH || 0), weStd: sum(stdDays.filter(x => x.type === 2), x => x.stdA || 0),
      budgetStd: s.std ? s.std.budgetRate : null };
    // 着地見込（月）：着地＝その日までの実績＋残りの日の見込み（ほかの画面と同じ着地見込み）。月の予測・予算・前年は月の合計
    const fcRest = s.fc ? sum(s.fc.days.filter(x => x.date.getDate() > day.getDate()), x => x.fc) : 0;
    const custRest = s.fc ? sum(s.fc.days.filter(x => x.date.getDate() > day.getDate()), x => x.custFc || 0) : 0;
    r0.land = { budget: S(rs, 'budget'), salesFc: S(rs, 'salesFc'), custFc: S(rs, 'custFc'), landing: r0.cum.sales + fcRest, landCust: r0.cum.cust + custRest,
      pSales: ps.length ? S(ps, 'sales') : null, pCust: ps.length ? S(ps, 'cust') : null, cumBudget: r0.cum.budget, cumSales: r0.cum.sales, cumP: r0.cum.pSales, cust: r0.cum.cust,
      landPBase: ps.length ? r0.cum.sales + fcRest : 0, custPBase: ps.length ? r0.cum.cust + custRest : 0, cumPBase: pcum.length ? r0.cum.sales : 0,
      landFcBase: S(rs, 'salesFc') ? r0.cum.sales + fcRest : 0, custFcBase: S(rs, 'custFc') ? r0.cum.cust + custRest : 0 };
    return r0;
  };
  const rows = stores.map(base).filter(r => r.day || r.cum.sales);
  const add = (list, k) => { const o = {}; list.forEach(r => { const x = r[k]; if (!x) return; Object.keys(x).forEach(f => { if (typeof x[f] === 'number') o[f] = (o[f] || 0) + x[f]; else if (x[f] == null && !(f in o)) o[f] = null; }); }); return o; };
  const group = (name, list) => list.length ? { name, total: true, n: list.length, day: add(list, 'day'), cum: { ...add(list, 'cum'), budgetStd: null }, land: add(list, 'land') } : null;
  // 既存店：店舗マスタの既／新があればそれ（新＝開店18か月以内）。なければ売上集計表の区分
  const isDir = r => !r.fc, kizon = r => r.isNew != null ? !r.isNew : /既存/.test(r.kubun);
  // FC版：経営企業が2社以上なら、企業ごとの合計も出す（FC全店の前）
  const cos = opt.byCompany ? [...new Set(rows.filter(r => r.fc && r.company).map(r => r.company))] : [];
  const coGroups = cos.length > 1 ? cos.map(c => group(c, rows.filter(r => r.fc && r.company === c))) : [];
  const groups = [group('直営既存店', rows.filter(r => isDir(r) && kizon(r))), group('直営全店', rows.filter(isDir)), group(opt.fcName || 'FC全店', rows.filter(r => r.fc)), group('エリア全体', rows)].filter(Boolean);
  // 同じ店の集まりになる合計は1つに（直営既存店＝直営全店、直営だけのときのエリア全体＝直営全店）
  for (let i = groups.length - 1; i > 0; i--) if (groups[i].n === groups[i - 1].n) groups.splice(groups[i].name === 'エリア全体' ? i : i - 1, 1);
  // 新店があり、直営とFCが混ざるときは「エリア既存店」も（既存前年比）
  if (rows.some(r => r.isNew) && rows.some(r => r.fc) && rows.some(isDir)) { const ex = group('エリア既存店', rows.filter(kizon)), i = groups.findIndex(g => g.name === 'エリア全体'); if (ex && i >= 0) groups.splice(i, 0, ex); }
  if (coGroups.length) groups.splice(groups.findIndex(g => g.name === 'FC全店'), 0, ...coGroups.filter(Boolean)); // 企業の合計は同じ店数でも消さない
  const fcRows = rows.filter(r => r.fc);
  if (cos.length > 1) fcRows.sort((a, b) => cos.indexOf(a.company) - cos.indexOf(b.company)); // 企業ごとに並べる
  return { day, days: N, rows: [...rows.filter(isDir), ...fcRows], groups };
}

/** 業績速報の店ごとのページ：月初〜月末の日別（まだ来ていない日は予算と店長の予測だけ） */
function perfStoreDays(cur, prev, s, day) {
  const y = day.getFullYear(), m = day.getMonth(), N = new Date(y, m + 1, 0).getDate(), out = [];
  for (let n = 1; n <= N; n++) {
    const dt = new Date(y, m, n), r = cur.find(x => x.code === s.code && +x.date === +dt) || null;
    const pd = r && r.pSalesPos != null && r.pCustPos != null ? (r.pSalesPos > 0 || r.pCustPos > 0 ? { sales: r.pSalesPos, cust: r.pCustPos } : null) : prev.find(x => x.code === s.code && +x.date === +new Date(y, m, n - 364)) || null;
    const sd = s.std && s.std.days ? s.std.days[n - 1] : null, done = n <= day.getDate() && r && r.sales > 0;
    out.push({ date: dt, wd: WEEKDAYS[(dt.getDay() + 6) % 7], dt: r ? r.dt : '', done, future: n > day.getDate(),
      budget: r ? r.budget : 0, salesFc: r ? r.salesFc : 0, sales: done ? r.sales : null, cust: done ? r.cust : null, custFc: r ? r.custFc : 0, groups: done ? r.groups : null, disc: done ? r.disc : null,
      pSales: pd ? pd.sales : null, pCust: pd ? pd.cust : null,
      plan: r && r.minPlan ? r.minPlan / 60 : null, act: done && r.minAct ? r.minAct / 60 : null, std: done && sd && sd.stdA ? sd.stdA : null, loss: done ? r.loss : null });
  }
  return out;
}

/* ===== NPS（お客様アンケート）：業態ごとのシート。見出し行に code・NPS・推奨・批判。後半は「先月差」 ===== */
// QSCs：Q平均・S平均・C平均・sp平均の4つ。[キー, 表示, 意味, 列の見出し, 内訳の列（Q_1・Q1_1、S1_1・S2_1、C_1、sp_1・s_8）]
const NPS_QSC = [['Q', 'Q', '品質', 'Q平均', /^Q\d*_\d+$/], ['S', 'S', 'サービス', 'S平均', /^S\d_\d+$/], ['C', 'C', 'クレンリネス', 'C平均', /^C_\d+$/], ['s', 's', 'スピード', 'sp平均', /^sp?_\d+$/]];
function npsHeader(aoa) {
  for (let i = 0; i < Math.min(aoa.length, 12); i++) { const r = (aoa[i] || []).map(x => String(x == null ? '' : x).trim()); if (r.includes('code') && r.includes('NPS') && r.includes('推奨') && r.includes('批判')) return i; }
  return -1;
}
/** NPSの月次サマリで読むシート（ほかの業態のシートは読まない） */
const NPS_SHEETS = ['焼肉'];
function isNpsBook(XLSX, wb) { return wb.SheetNames.some(n => wb.Sheets[n] && npsHeader(XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, raw: true, defval: null, sheetRows: 12 })) >= 0); }
function extractNps(XLSX, wb) {
  const out = { period: '', stores: {}, brands: {} };
  const pctv = v => typeof v === 'number' ? (Math.abs(v) <= 1.0001 ? v * 100 : v) : null; // 0.43 と 43 のどちらの書き方でも点に
  const numv = v => typeof v === 'number' ? v : null;
  wb.SheetNames.forEach(sn => {
    if (!wb.Sheets[sn]) return;
    const aoa = XLSX.utils.sheet_to_json(wb.Sheets[sn], { header: 1, raw: true, defval: null });
    const hr = npsHeader(aoa); if (hr < 0) return;
    const H = aoa[hr].map(x => String(x == null ? '' : x).trim()), G = (aoa[hr - 1] || []).map(x => x == null ? '' : String(x).trim());
    if (!out.period) { const pr = (aoa[0] || []).find(x => typeof x === 'string' && /\d+\/\d+/.test(x)); if (pr) out.period = pr.trim(); }
    // 「先月差」より右は先月との差
    let diffFrom = H.length; for (let r = 0; r < hr; r++) (aoa[r] || []).forEach((x, c) => { if (String(x || '').trim() === '先月差' && c < diffFrom) diffFrom = c; });
    const idx = (name, nth) => { let k = 0; for (let c = 0; c < H.length; c++) if (H[c] === name && (k++ === (nth || 0))) return c; return -1; };
    const idxIn = (name, cur) => { for (let c = cur ? 0 : diffFrom; c < (cur ? diffFrom : H.length); c++) if (H[c] === name) return c; return -1; };
    // 平均の行：見出しの上で、回答数の列に数値がある行
    const nCol = idx('回答数'); let avgRow = null; for (let r = 0; r < hr; r++) if (aoa[r] && typeof aoa[r][nCol] === 'number') avgRow = aoa[r];
    // 時間帯：最初の4つ＝土日祝、次の4つ＝平日（今月）。先月差の側も同じ順
    const bandCols = cur => { const cs = []; const names = ['ランチ', 'アイドル', 'ディナー', 'ALL']; for (let c = cur ? 0 : diffFrom; c < (cur ? diffFrom : H.length); c++) if (names.includes(H[c])) cs.push(c); return cs.slice(0, 8); };
    const bc = bandCols(true), bd = bandCols(false);
    const qsc = cur => NPS_QSC.map(([k, label, mean, head, re]) => {
      const tot = idxIn(head, cur), items = [];
      for (let c = cur ? 0 : diffFrom; c < (cur ? diffFrom : H.length); c++) if (re.test(H[c]) && G[c]) items.push({ c, label: G[c] });
      return { k, label, mean, tot, items };
    });
    const qc = qsc(true), qd = qsc(false);
    const rec = (r, isAvg) => {
      const g = c => c >= 0 ? r[c] : null;
      const bands = cs => cs.length >= 8 ? { hd: cs.slice(0, 4).map(c => pctv(g(c))), wd: cs.slice(4, 8).map(c => pctv(g(c))) } : null;
      return {
        n: numv(g(nCol)), nps: pctv(g(idx('NPS'))), crit: numv(g(idx('批判'))), neu: numv(g(idx('中立'))), pro: numv(g(idx('推奨'))),
        bands: bands(bc), bandsDiff: isAvg ? null : bands(bd),
        qsc: qc.map((q, i) => ({ k: q.k, label: q.label, mean: q.mean, v: numv(g(q.tot)), d: isAvg ? null : numv(g(qd[i].tot)),
          items: q.items.map(it => { const di = qd[i].items.find(x => x.label === it.label); return { label: it.label, v: numv(g(it.c)), d: isAvg || !di ? null : numv(g(di.c)) }; }).filter(x => x.v != null) })),
        repeat: numv(g(idx('リピート率'))),
      };
    };
    const ranked = aoa.slice(hr + 1).filter(r => r && typeof r[0] === 'number' && typeof r[idx('業態ランキング')] === 'number').length;
    if (avgRow) out.brands[sn] = rec(avgRow, true);
    const inSheet = [];
    aoa.slice(hr + 1).forEach(r => {
      if (!r || r[0] == null || !/^\d+$/.test(String(r[0]).trim())) return;
      const g = c => c >= 0 ? r[c] : null;
      const x = rec(r, false);
      Object.assign(x, { code: String(r[0]).trim(), name: String(g(idx('店舗名')) || ''), brand: sn, am: g(idx('AM')) || '', grade: g(idx('総合評価')), rank: numv(g(idx('業態ランキング'))), rankN: ranked, areaRank: numv(g(idx('エリアランキング'))) });
      if (x.nps != null) { out.stores[x.code] = x; inSheet.push(x); }
    });
    // 内訳の項目の業態平均（平均の行には内訳がないので、業態の全店を回答数で重み付けして出す）
    const B = out.brands[sn];
    if (B) B.qsc.forEach((q, i) => {
      const labels = [...new Set(inSheet.flatMap(x => x.qsc[i].items.map(it => it.label)))];
      q.items = labels.map(label => { let w = 0, t = 0; inSheet.forEach(x => { const it = x.qsc[i].items.find(y => y.label === label); if (it && it.v != null && x.n) { w += x.n; t += it.v * x.n; } }); return { label, v: w ? t / w : null }; }).filter(it => it.v != null);
    });
  });
  return out;
}
/**
 * NPSのファイルの年月。期間は「10/1（木）～10/31（土）」のように年がないので、基準の月（売上集計表の最新の月：年*12+月-1）から決める。
 * 基準の月より後になる月は前の年とみなす
 */
function npsYm(period, refK) {
  const m = String(period || '').match(/(\d{1,2})\s*\/\s*\d{1,2}/); if (!m || refK == null) return null;
  const mo = +m[1]; let y = Math.floor(refK / 12);
  if (y * 12 + mo - 1 > refK) y--; // NPSが売上集計表より先の月になることはないので、それより後なら前の年
  return `${y}-${String(mo).padStart(2, '0')}`;
}
/**
 * NPSの履歴に残す分（対象の店だけ）：NPS・回答数・推奨・批判・QSC4つ、と業態平均。
 * v3 からは画面に出す中身（時間帯別・QSCの内訳・順位）も x に残す（1店あたり1〜2KB）。過去の月を選んだときに同じ画面を出すため
 */
function npsSnapshot(data, codes, ym) {
  if (!data || !ym) return null;
  const recs = Object.values(data.stores).filter(x => !codes || codes.has(x.code)).map(x => ({ c: x.code, b: x.brand, nps: x.nps, n: x.n, pro: x.pro, crit: x.crit, q: Object.fromEntries(x.qsc.filter(q => q.v != null).map(q => [q.k, q.v])), v: 3, x }));
  const brands = {}; recs.forEach(r => { const a = data.brands[r.b]; if (a && !brands[r.b]) brands[r.b] = { nps: a.nps, q: Object.fromEntries(a.qsc.filter(q => q.v != null).map(q => [q.k, q.v])), x: a }; });
  return recs.length ? { ym, period: data.period || '', recs, brands, at: Date.now() } : null;
}
/** 履歴（エリアごと）から、その月のNPSを画面で使う形に戻す。古い履歴（v2）は QSC の内訳・時間帯別なし */
function npsFromHist(H, ym) {
  const snaps = Object.values((H || {}).nps || {}).filter(x => x && x.ym === ym); if (!snaps.length) return null;
  const qscOf = q => NPS_QSC.map(([k, label, mean]) => ({ k, label, mean, v: q && q[k] != null ? q[k] : null, d: null, items: [] }));
  const out = { period: '', ym, stores: {}, brands: {}, fromHist: true };
  snaps.forEach(sn => {
    if (!out.period && sn.period) out.period = sn.period;
    sn.recs.forEach(r => { if (out.stores[r.c]) return; out.stores[r.c] = r.x ? { ...r.x } : { code: r.c, name: '', brand: r.b, am: '', nps: r.nps, n: r.n, pro: r.pro, crit: r.crit, neu: null, bands: null, bandsDiff: null, qsc: qscOf(r.q), grade: null, rank: null, rankN: 0, areaRank: null }; });
    Object.entries(sn.brands || {}).forEach(([b, a]) => { if (!out.brands[b]) out.brands[b] = a.x ? { ...a.x } : { nps: a.nps, n: null, bands: null, qsc: qscOf(a.q) }; });
  });
  if (!out.period) { const [y, m] = ym.split('-').map(Number); out.period = `${m}/1～${m}/${new Date(y, m, 0).getDate()}`; }
  return out;
}
/**
 * 分析する月（k＝年*12+月-1）に使うNPS：その月のNPSがあればそれ、なければその月より前でいちばん新しい月（月の途中なら先月分）。
 * 読み込んだファイル（nps）と、履歴（H）の両方から探す。その月より後のNPSは使わない
 */
function npsPick(nps, H, k, refK) {
  const ymK = `${Math.floor(k / 12)}-${String(k % 12 + 1).padStart(2, '0')}`;
  if (nps && nps.data && !nps.data.ym && refK != null) nps.data.ym = npsYm(nps.data.period, refK);
  const fy = nps && nps.data ? nps.data.ym : null;
  const hy = [...new Set(Object.values((H || {}).nps || {}).map(x => x && x.ym).filter(Boolean))];
  const best = [...hy, ...(fy ? [fy] : [])].filter(y => y <= ymK).sort().pop();
  if (!best) return null;
  if (best === fy) return nps;
  const d = npsFromHist(H, best); return d ? { name: `NPSの履歴（${+best.slice(5)}月）`, data: d, hist: true } : null;
}
/**
 * NPS・QSCsのコメント：QSCsの4つを業態平均と比べ、差の大きい順に内訳の項目まで掘り下げる。先月より下がったものも
 * np：その店、avg：業態平均（内訳の項目の平均つき）
 */
function qscLines(np, avg) {
  if (!np) return [];
  const L = [], f1 = v => v.toFixed(1), sd = v => (v >= 0 ? '+' : '▲') + Math.abs(v).toFixed(1);
  const A = k => avg && avg.qsc.find(x => x.k === k);
  L.push({ t: `・NPS：${f1(np.nps)}${avg ? `（業態平均${f1(avg.nps)}・${sd(np.nps - avg.nps)}）` : ''}${np.grade ? `、評価${np.grade}` : ''}${np.rank ? `、業態内${np.rank}位／${np.rankN}店` : ''}。推奨${Math.round(np.pro * 100)}%・批判${Math.round(np.crit * 100)}%（回答${np.n}件）。`, d: false });
  const qs = np.qsc.filter(q => q.v != null).map(q => { const a = A(q.k); return { ...q, a: a && a.v != null ? a.v : null, gap: a && a.v != null ? q.v - a.v : null, ai: a ? a.items : [] }; });
  if (!qs.length) return L;
  L.push({ t: `・QSCs：${qs.map(q => `${q.label}（${q.mean}）${f1(q.v)}${q.gap != null ? `（平均${sd(q.gap)}）` : ''}`).join('、')}。`, d: false });
  // 業態平均より低い順に、内訳の項目で平均との差が大きいもの
  const low = qs.filter(q => q.gap != null && q.gap < -0.5).sort((a, b) => a.gap - b.gap);
  low.forEach((q, i) => {
    const its = q.items.map(it => { const a = q.ai.find(x => x.label === it.label); return { ...it, gap: a ? it.v - a.v : null }; }).filter(it => it.gap != null && it.gap < -0.5).sort((a, b) => a.gap - b.gap).slice(0, 3);
    if (its.length) L.push({ t: `・QSCsの内訳・${q.label} ${q.mean}：業態平均より${f1(-q.gap)}点低い。特に低い項目は ${its.map(it => `${it.label}${f1(it.v)}（平均${sd(it.gap)}${it.d != null ? `・先月${sd(it.d)}` : ''}）`).join('、')}。`, d: i >= 2 });
  });
  const hi = qs.filter(q => q.gap != null && q.gap >= 0.5).sort((a, b) => b.gap - a.gap);
  if (hi.length) L.push({ t: `・QSCsで業態平均より高い：${hi.map(q => `${q.label}（${q.mean}）${sd(q.gap)}`).join('、')}。`, d: true });
  // 先月より下がったもの（1点以上）と、その中で下がった項目
  const down = qs.filter(q => q.d != null && q.d <= -1).sort((a, b) => a.d - b.d);
  if (down.length) L.push({ t: `・QSCsの先月差：${down.map(q => { const its = q.items.filter(it => it.d != null && it.d <= -1).sort((a, b) => a.d - b.d).slice(0, 2); return `${q.label}（${q.mean}）${sd(q.d)}${its.length ? `（${its.map(it => `${it.label}${sd(it.d)}`).join('・')}）` : ''}`; }).join('、')}。`, d: false });
  return L;
}

/** 店のNPSの推移（古い順。最大 n か月）：[{ym, nps, n, q, avg, avgQ}] */
function npsSeries(H, code, n, maxYm) {
  const byYm = {};
  Object.values((H || {}).nps || {}).forEach(x => { if (maxYm && x.ym > maxYm) return; const r = x.recs.find(y => y.c === code); if (r) byYm[x.ym] = { ym: x.ym, nps: r.nps, n: r.n, q: r.q, avg: x.brands[r.b] ? x.brands[r.b].nps : null, avgQ: x.brands[r.b] ? x.brands[r.b].q : null }; });
  return Object.values(byYm).sort((a, b) => a.ym < b.ym ? -1 : 1).slice(-(n || 6));
}

/* ===== 満卓率（17:00〜21:00の1時間ごとに、各卓が使われていた時間（注文〜会計）の割合。1分＝1コマ）：「【58期11月】時間帯月平均」「時間帯週別」のシート ===== */
const MT_SHEET = /^【(\d+)期(\d+)月】時間帯(月平均|週別)$/;
function isMantakuBook(wb) { return wb.SheetNames.some(n => MT_SHEET.test(String(n).trim())); }
/** 期と月 → 'YYYY-MM'（期は7月始まり。58期＝2026年7月〜2027年6月） */
const mtYm = (ki, mo) => { const y = mo >= 7 ? 1968 + ki : 1969 + ki; return `${y}-${String(mo).padStart(2, '0')}`; };
/** 週の日付セル → 「10/31」「11/3・8」。日付型（Date・Excelの通し番号）でも文字でも */
function mtDateTxt(v) {
  if (v == null || v === '') return '';
  const md = d => `${d.getMonth() + 1}/${d.getDate()}`;
  if (v instanceof Date && !isNaN(v)) return md(new Date(v.getTime() + 12 * 36e5)); // 時差で前日にならないよう半日ずらす
  if (typeof v === 'number' && v > 20000) { const d = new Date(Math.round((v - 25569) * 864e5)); return `${d.getUTCMonth() + 1}/${d.getUTCDate()}`; }
  const t = String(v).trim(), d = new Date(t);
  if (t.length > 12 && !isNaN(d)) return md(d); // 「Sun Nov 01 2026 00:00:00 GMT+0900」のような文字
  return t;
}
function extractMantaku(XLSX, wb) {
  const out = { months: {} };
  const val = v => { if (v == null || v === '') return null; if (typeof v === 'number') return v > 1.5 ? v / 100 : v; const t = String(v).trim().replace(/,/g, ''); if (!t || /^[-－]$/.test(t)) return null; const x = parseFloat(t); return isNaN(x) ? null : /%$/.test(t) || x > 1.5 ? x / 100 : x; };
  // 非表示のシート（作成中の翌月分など。数字が確定していない）は使わない
  const hid = new Set(((wb.Workbook && wb.Workbook.Sheets) || []).map((x, i) => x && x.Hidden ? wb.SheetNames[i] : null).filter(Boolean));
  out.hidden = [];
  wb.SheetNames.forEach(sn => {
    const m = String(sn).trim().match(MT_SHEET); if (!m) return;
    if (hid.has(sn)) { out.hidden.push(String(sn).trim()); return; }
    const ym = mtYm(+m[1], +m[2]), M = (out.months[ym] = out.months[ym] || { ym, stores: {}, avg: null, weeks: [] });
    const aoa = XLSX.utils.sheet_to_json(wb.Sheets[sn], { header: 1, raw: true, defval: null });
    const hr = aoa.findIndex(r => r && r.some(v => String(v || '').trim() === '店舗コード')); if (hr < 1) return;
    const top = aoa[hr - 1] || [], H = aoa[hr].map(v => String(v == null ? '' : v).trim());
    const cCode = H.indexOf('店舗コード'), cName = H.indexOf('店舗名'), cFc = H.indexOf('FC'), cAm = H.indexOf('AM');
    // 見出しの上の行のラベル（「土日祝平均」「土」「日祝」「1W【土】」など）から、17時〜平均の5列のまとまりを探す
    const blocks = [];
    top.forEach((v, j) => { const t = String(v == null ? '' : v).trim(); if (!t || H[j] !== '17時') return; blocks.push({ label: t, col: j, date: mtDateTxt(top[j + 4]) }); });
    const five = (r, c) => [0, 1, 2, 3, 4].map(k => val(r[c + k]));
    const rows = aoa.slice(hr + 1).filter(r => r && r.some(v => v != null && v !== ''));
    if (m[3] === '月平均') {
      const kind = l => /土日祝/.test(l) ? 'all' : /日祝/.test(l) ? 'sun' : /土/.test(l) ? 'sat' : null;
      rows.forEach(r => {
        const code = String(r[cCode] == null ? '' : r[cCode]).trim(), name = String(r[cName] || '').trim();
        const rec = { name: name.replace(/店$/, ''), fc: cFc >= 0 ? String(r[cFc] || '').trim() : '', am: cAm >= 0 ? String(r[cAm] || '').trim() : '' };
        blocks.forEach(b => { const k = kind(b.label); if (k) rec[k] = five(r, b.col); });
        if (!code && /事業部平均/.test(name)) M.avg = rec; else if (/^\d+$/.test(code)) M.stores[code] = rec;
      });
    } else {
      blocks.forEach(b => { const w = b.label.match(/(\d+)\s*W/i); if (!w) return;
        const wk = { w: +w[1], kind: /日祝/.test(b.label) ? 'sun' : 'sat', label: b.label, date: b.date, avg: null, stores: {} };
        rows.forEach(r => { const code = String(r[cCode] == null ? '' : r[cCode]).trim(); const v = five(r, b.col); if (!code && /事業部平均/.test(String(r[cName] || ''))) wk.avg = v; else if (/^\d+$/.test(code)) wk.stores[code] = v; });
        M.weeks.push(wk); });
    }
  });
  const ks = Object.keys(out.months).filter(k => Object.keys(out.months[k].stores).length).sort();
  out.latest = ks[ks.length - 1] || null;
  const ss = wb.SheetNames.find(n => STAY_SHEET.test(String(n))); // 非表示のシートでも読める
  if (ss) out.stay = extractStay(XLSX, wb.Sheets[ss]);
  return out;
}
/* ===== 平均滞在時間（分）：満卓率共有の「平均滞在時間アーカイブ」（店舗コード・店舗名・直/FC・2026/10・2026/11…） ===== */
const STAY_SHEET = /平均滞在時間/;
function extractStay(XLSX, ws) {
  const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null });
  const hr = aoa.findIndex(r => r && r.some(v => String(v || '').trim() === '店舗コード')); if (hr < 0) return null;
  const H = aoa[hr], cCode = H.findIndex(v => String(v || '').trim() === '店舗コード'), cFc = H.findIndex(v => /直.*FC|FC.*直/.test(String(v || '')));
  const ymOf = v => { if (v == null || v === '') return null;
    if (v instanceof Date) return `${v.getFullYear()}-${String(v.getMonth() + 1).padStart(2, '0')}`;
    if (typeof v === 'number' && v > 20000) { const d = new Date(Math.round((v - 25569) * 864e5)); return `${d.getUTCFullYear()}-${String(d.getUTCMonth() + 1).padStart(2, '0')}`; } // Excelの日付
    const m = String(v).trim().match(/^(\d{4})[\/\-年.](\d{1,2})/); return m ? `${m[1]}-${m[2].padStart(2, '0')}` : null; };
  const cols = []; H.forEach((v, j) => { const ym = ymOf(v); if (ym) cols.push({ j, ym }); });
  const out = { months: {}, fc: {} };
  aoa.slice(hr + 1).forEach(r => { const code = String(r && r[cCode] != null ? r[cCode] : '').trim(); if (!/^\d+$/.test(code)) return;
    if (cFc >= 0) out.fc[code] = /FC/i.test(String(r[cFc] || '')) ? 'FC' : '直';
    cols.forEach(c => { const x = parseFloat(String(r[c.j] == null ? '' : r[c.j]).replace(/[^\d.]/g, '')); if (!isNaN(x) && x > 0) (out.months[c.ym] = out.months[c.ym] || {})[code] = x; }); });
  Object.values(out.months).forEach(M => { const v = Object.values(M); M._avg = v.reduce((t, x) => t + x, 0) / v.length; });
  return Object.keys(out.months).length ? out : null;
}
const prevYm = k => { const [y, m] = k.split('-').map(Number); const d = new Date(y, m - 2, 1); return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}`; };
/** 店の平均滞在時間：当月・前月・全店平均 */
function stayOf(D, code, ym) {
  const T = D && D.stay; if (!T || !T.months[ym] || T.months[ym][code] == null) return null;
  const v = T.months[ym][code], P = T.months[prevYm(ym)];
  return { v, prev: P && P[code] != null ? P[code] : null, avg: T.months[ym]._avg };
}
const MT_HOURS = ['17時', '18時', '19時', '20時'];
/** 表示する満卓率の月：分析している月のシートがまだ公開されていなければ、それより前で最新の月 */
function mtPick(D, ym) {
  if (!D) return ym;
  const ok = k => D.months[k] && Object.values(D.months[k].stores).some(x => x.all && x.all[4] != null);
  if (ok(ym)) return ym;
  return Object.keys(D.months).filter(k => k < ym && ok(k)).sort().pop() || ym;
}
/** 事業部目標：17:00〜21:00の4時間平均で85%以上（設計資料「満卓率導入の件」） */
const MT_GOAL = 0.85;
/**
 * 時間別パターン（設計資料の「時間別パターンから推察する」）。arr＝[17時台,18時台,19時台,20時台,平均]
 * A：全時間帯で目標未満／B：17時台のみ／C：20時台のみ。18・19時台だけ低いのは資料にない形なので参考として書く
 */
function mtPattern(arr) {
  if (!arr) return null;
  const lo = [0, 1, 2, 3].filter(i => arr[i] != null && arr[i] < MT_GOAL), has = [0, 1, 2, 3].filter(i => arr[i] != null);
  if (has.length < 4) return null;
  if (!lo.length) return { k: '達成', lb: '全時間帯で達成', t: '全時間帯で目標85%以上' };
  if (lo.length === 4) return { k: 'A', lb: '全時間帯が低い', t: '全時間帯で目標未満＝営業全体が円滑でない可能性' };
  const j = lo.join('');
  if (j === '0') return { k: 'B', lb: '17時が低い', t: '17時台のみ目標未満＝営業の立ち上がりに課題がある可能性' };
  if (j === '3') return { k: 'C', lb: '20時が低い', t: '20時台のみ目標未満＝後段の集客に課題がある可能性' };
  if (j === '03') return { k: 'B+C', lb: '17時・20時が低い', t: '17時台と20時台が目標未満＝立ち上がりと後段の集客の両方に課題がある可能性' };
  const hs = lo.map(i => MT_HOURS[i] + '台').join('・');
  if (!lo.includes(0) && !lo.includes(3)) return { k: '中盤', lb: `${hs.replace(/台/g, '')}が低い`, t: `${hs}が目標未満（参考：ピーク中盤に空き＝提供・会計・バッシングの遅れや案内の止まりの可能性）` };
  return { k: '一部', lb: `${hs.replace(/台/g, '')}が低い`, t: `${hs}が目標未満` };
}
/** 満卓率のコメント：土日祝のピーク（17〜21時）の4時間平均を目標85%・事業部平均・前月・前年同月と比べ、時間別パターン（A・B・C）と低い時間帯 */
function mantakuLines(D, code, ym, stores) {
  const M = D && D.months[ym]; if (!M) return [];
  const prevYm = k => { const [y, m] = k.split('-').map(Number); const d = new Date(y, m - 2, 1); return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}`; };
  const lyYm = k => `${+k.slice(0, 4) - 1}${k.slice(4)}`;
  const P = D.months[prevYm(ym)], Y = D.months[lyYm(ym)];
  const p1 = v => v == null ? '－' : (v * 100).toFixed(1) + '%', d1 = v => (v >= 0 ? '+' : '▲') + Math.abs(v * 100).toFixed(1) + 'pt';
  const out = [];
  if (code) {
    const s = M.stores[code]; if (!s || !s.all) return [];
    const a = M.avg && M.avg.all, p = P && P.stores[code] && P.stores[code].all, y = Y && Y.stores[code] && Y.stores[code].all;
    const cmp = [a && a[4] != null ? `事業部平均${p1(a[4])}・${d1(s.all[4] - a[4])}` : '', p && p[4] != null ? `前月${p1(p[4])}・${d1(s.all[4] - p[4])}` : '', y && y[4] != null ? `前年同月${p1(y[4])}・${d1(s.all[4] - y[4])}` : ''].filter(Boolean);
    let t = `・満卓率（土日祝17〜21時の4時間平均）：${p1(s.all[4])}・目標85%${s.all[4] >= MT_GOAL ? '達成' : `まで${Math.abs((s.all[4] - MT_GOAL) * 100).toFixed(1)}pt`}${cmp.length ? `（${cmp.join('／')}）` : ''}`;
    const pt = mtPattern(s.all); if (pt && pt.k !== '達成') t += `。${pt.t}`;
    [['土', s.sat], ['日祝', s.sun]].forEach(([k, arr]) => { const q = mtPattern(arr); if (q && pt && q.k !== pt.k && q.k !== '達成') t += `（${k}だけで見ると${[0, 1, 2, 3].filter(i => arr[i] < MT_GOAL).map(i => MT_HOURS[i] + '台').join('・') + 'が目標未満'}）`; });
    const cells = []; [['土', s.sat], ['日祝', s.sun]].forEach(([k, arr]) => (arr || []).slice(0, 4).forEach((v, i) => { if (v != null) cells.push({ n: `${k}${MT_HOURS[i]}`, v, a: M.avg && M.avg[k === '土' ? 'sat' : 'sun'] ? M.avg[k === '土' ? 'sat' : 'sun'][i] : null }); }));
    const lo = cells.filter(c => c.v < MT_GOAL).sort((x, y) => x.v - y.v).slice(0, 2), hi = cells.filter(c => c.v >= 0.95).sort((x, y) => y.v - x.v);
    if (lo.length) t += `。特に低い時間帯：${lo.map(c => `${c.n}台 ${p1(c.v)}${c.a != null ? `（事業部${p1(c.a)}）` : ''}`).join('、')}`;
    if (hi.length) t += `。ほぼ常に卓が使われている：${hi.slice(0, 2).map(c => `${c.n}台 ${p1(c.v)}`).join('、')}（ここは待ちが出やすく、案内・提供・会計の速さが客数を左右する）`;
    out.push({ t: t + '。', d: false });
    const sy = stayOf(D, code, ym);
    if (sy) { const f1 = v => v.toFixed(1) + '分', dm = v => (v >= 0 ? '+' : '▲') + Math.abs(v).toFixed(1) + '分', da = sy.v - sy.avg, mv = s.all[4];
      let u = `・平均滞在時間：${f1(sy.v)}（${sy.prev != null ? `前月${f1(sy.prev)}・${dm(sy.v - sy.prev)}／` : ''}全店平均${f1(sy.avg)}・${dm(da)}）`;
      if (mv >= MT_GOAL && da >= 2) u += '。卓は埋まっているが滞在が長め＝提供・会計・バッシングを速めれば、もう1回転の余地';
      else if (mv < MT_GOAL && da >= 2) u += '。滞在が長いのに満卓率が目標未満＝来店組数そのものが少ない（集客の課題）可能性';
      else if (mv < MT_GOAL && da <= -2) u += '。滞在が短めで満卓率も目標未満＝お客様が早く帰り、次の組で埋まっていない（案内・集客の課題）可能性';
      if (sy.prev != null && sy.v - sy.prev >= 2) u += `。前月より${(sy.v - sy.prev).toFixed(1)}分長くなっている（提供の遅れ・バッシング待ちがないか確認）`;
      out.push({ t: u + '。', d: false }); }
    const ws = M.weeks.filter(w => w.stores[code] && w.stores[code][4] != null).sort((x, y) => x.w - y.w || (x.kind === 'sat' ? -1 : 1));
    if (ws.length >= 2) out.push({ t: `　週別：${ws.map(w => `${w.w}W${w.kind === 'sat' ? '土' : '日祝'}${p1(w.stores[code][4])}`).join('、')}。`, d: true });
  } else if (stores && stores.length) {
    const xs = stores.map(x => ({ x, s: M.stores[x.code] })).filter(o => o.s && o.s.all && o.s.all[4] != null);
    if (!xs.length) return [];
    const av = xs.reduce((t, o) => t + o.s.all[4], 0) / xs.length, a = M.avg && M.avg.all ? M.avg.all[4] : null;
    xs.sort((p, q) => p.s.all[4] - q.s.all[4]);
    const ok = xs.filter(o => o.s.all[4] >= MT_GOAL).length, pc = {}; xs.forEach(o => { const q = mtPattern(o.s.all); if (q && /^(A|B|C|B\+C)$/.test(q.k)) (pc[q.k] = pc[q.k] || []).push(o.x.name); });
    const sys = xs.map(o => ({ o, y: stayOf(D, o.x.code, ym) })).filter(q => q.y);
    const stayT = sys.length ? (() => { const av2 = sys.reduce((t, q) => t + q.y.v, 0) / sys.length, A2 = sys[0].y.avg; sys.sort((p, q) => q.y.v - p.y.v);
      return `平均滞在時間は${sys.length}店平均${av2.toFixed(1)}分（全店平均${A2.toFixed(1)}分）、長い店：${sys.slice(0, 2).map(q => `${q.o.x.name}${q.y.v.toFixed(1)}分`).join('、')}。`; })() : '';
    const lowHi = xs.length > 1 ? `低い店：${xs.slice(0, 3).map(o => `${o.x.name}${p1(o.s.all[4])}`).join('、')}／高い店：${xs.slice(-2).reverse().map(o => `${o.x.name}${p1(o.s.all[4])}`).join('、')}。` : '';
    out.push({ t: `・満卓率（土日祝17〜21時の4時間平均、${xs.length}店の平均）：${p1(av)}${a != null ? `（事業部平均${p1(a)}・${d1(av - a)}）` : ''}。目標85%以上は${ok}／${xs.length}店。${lowHi}${Object.keys(pc).length ? `低い時間帯：${Object.entries(pc).map(([k, v]) => `${mtPattern(xs.find(o => o.x.name === v[0]).s.all).lb}＝${v.join('・')}`).join('／')}。` : ''}${stayT}`, d: false });
  }
  return out;
}

/* ===== 一番の課題と対策（下書き）：予算未達の店だけ。売上は満卓率（目標85%）・平均滞在時間・NPS（QSCs）から、人は標準比から ===== */
// NPSの項目ごとの対策（店でできる、店舗の状態の改善）
const QSC_ACT = {
  食器: '洗い場で食器の仕上がりを毎回確認', 店外: '店外・入口の清掃を16時・19時に実施', トイレ: 'トイレ点検を1時間ごとに実施', 床: 'ピーク後に床を拭き上げ',
  席: 'バッシングのときにテーブル・椅子・ロースターまで拭き上げ', 匂い: '排煙・換気を開店前に確認', 服装清潔感: '出勤時に身だしなみを確認',
  あいさつ: '入店・退店のあいさつを全員で', 入店時の声がけ: '入店時の声がけを案内担当が必ず行う', // 案内の順番はイーパークの自動案内で決まり、店では変えない。待ち時間・案内順はどちらも「目安の時間を伝えてキャンセルを防ぐ」
  待ち時間: '待ちのお客様にイーパークの呼び出し状況から目安の待ち時間をこまめに伝え、キャンセルを防ぐ', 案内順: '待ちのお客様にイーパークの呼び出し状況から目安の待ち時間をこまめに伝え、キャンセルを防ぐ',
  感じの良さ: '朝礼で接客の重点を共有', 笑顔いきいき: '朝礼で笑顔・声出しを確認', 気が利く: '空いた皿の回収と追加注文の声がけを徹底',
};
const QSC_HEAD = { Q: '品質', S: 'サービス', C: 'クレンリネス', s: '提供スピード' };
/** NPSの弱いところ：業態平均より低いQSCs（なければ先月から下がったもの）を最大2つ、それぞれ低い項目を2つまで */
function npsWeak(np, avg) {
  if (!np || !np.qsc) return [];
  const A = k => avg && avg.qsc ? avg.qsc.find(x => x.k === k) : null;
  // クレンリネス（C）は低くても対策にしない（売上につながりにくい）
  const qs = np.qsc.filter(q => q.v != null && q.k !== 'C').map(q => { const a = A(q.k); return { ...q, a: a && a.v != null ? a.v : null, ai: a ? a.items || [] : [] }; });
  const gapOf = q => q.a != null ? q.v - q.a : null;
  let pick = qs.filter(q => gapOf(q) != null && gapOf(q) < -0.5).sort((x, y) => gapOf(x) - gapOf(y));
  qs.filter(q => q.d != null && q.d <= -0.5 && !pick.includes(q)).sort((x, y) => x.d - y.d).forEach(q => pick.push(q));
  // どれも業態平均以上で、先月から下がってもいなければ、NPSの対策は出さない
  return pick.slice(0, 2).map(q => {
    // 店外は売上につながりにくいので対策にしない
    const its = (q.items || []).filter(it => it.v != null && it.label !== '店外').map(it => { const a = q.ai.find(x => x.label === it.label); return { ...it, gap: a && a.v != null ? it.v - a.v : null }; })
      .sort((x, y) => (x.gap ?? x.v - 100) - (y.gap ?? y.v - 100)).slice(0, 2);
    return { k: q.k, label: q.mean || QSC_HEAD[q.k], v: q.v, a: q.a, d: q.d, its };
  });
}
function npsActText(w) {
  const names = w.its.map(it => it.label);
  if (w.k === 's') return `${QSC_HEAD.s}（${names.map(n => n + 'の提供').join('・') || '全体'}）：ピーク前の仕込み量と配置を見直し、遅れが出たら声をかけてフォロー。`;
  if (w.k === 'Q') return `${QSC_HEAD.Q}（${names.join('・') || '全体'}）：ピーク前に盛り付け・温度・鮮度を責任者が確認。`;
  const acts = [...new Set(names.map(n => QSC_ACT[n]).filter(Boolean))];
  return `${QSC_HEAD[w.k] || w.label}（${names.join('・') || '全体'}）：${acts.length ? acts.join('。') : 'ピーク時に責任者が重点項目を確認'}。`;
}
/** 売上の一番の課題と対策。o＝{ D: 満卓率, ym, np: NPS（その店）, npAvg: 業態平均 } */
function salesActions(s, o) {
  if (!s || !(s.diff < 0)) return []; // 予算達成の店は出さない
  o = o || {};
  const L = [], push = t => L.push({ t, d: false }), p1 = v => (v * 100).toFixed(1) + '%', pt = v => Math.abs(v * 100).toFixed(1) + 'pt';
  const M = o.D && o.D.months ? o.D.months[o.ym] : null, m = M && M.stores[s.code];
  const sy = o.D ? stayOf(o.D, s.code, o.ym) : null, weak = npsWeak(o.np, o.npAvg);
  const tyOf = k => s.byType.find(t => t.key === k);
  const negSum = sum(s.byType.filter(t => t.diff < 0), t => t.diff);
  // 満卓率：土・日祝のうち、目標85%との差×日数がいちばん大きい方
  const cand = m ? [['土', '土曜', m.sat], ['日祝', '日祝日', m.sun]].map(([k, dt, arr]) => { const t = tyOf(dt); return arr && arr[4] != null && t && t.days ? { k, dt, arr, t, imp: (MT_GOAL - arr[4]) * t.days } : null; })
    .filter(x => x && x.arr[4] < MT_GOAL).sort((a, b) => b.imp - a.imp) : [];
  const stayTxt = () => { if (!sy) return null; const da = sy.v - sy.avg;
    const how = da <= -3 ? '平均より短い＝早く帰られている可能性（満足度・提供の問題）' : da >= 3 ? '平均より長いのに満卓率が低い＝来店組数そのものが少ない' : '平均並み＝空いている席の時間が長い（案内・バッシングの遅れか、来店が少ない）';
    return { da, t: `平均滞在時間${sy.v.toFixed(1)}分（${sy.prev != null ? `先月${sy.prev.toFixed(1)}分・` : ''}事業部平均${sy.avg.toFixed(1)}分）。滞在は${how}。` }; };
  const npsTxt = () => weak.length ? `店舗の状態（NPS ${o.np.nps.toFixed(1)}${o.npAvg ? `、業態平均${o.npAvg.nps.toFixed(1)}` : ''}）：${weak.map(w => `${QSC_HEAD[w.k] || w.label}${w.v.toFixed(1)}（${[w.a != null ? `平均${(w.v - w.a >= 0 ? '+' : '▲') + Math.abs(w.v - w.a).toFixed(1)}` : '', w.d != null && w.d <= -0.5 ? `先月▲${Math.abs(w.d).toFixed(1)}` : '', w.its.length ? `低い項目：${w.its.map(it => `${it.label}${it.v.toFixed(1)}`).join('・')}` : ''].filter(Boolean).join('、')}）`).join('、')}。` : null;
  const acts = [];
  if (cand.length) {
    const c = cand[0], v = c.arr[4], lo = [0, 1, 2, 3].filter(i => c.arr[i] != null && c.arr[i] < MT_GOAL), worst = [0, 1, 2, 3].filter(i => c.arr[i] != null).sort((a, b) => c.arr[a] - c.arr[b])[0];
    const share = negSum < 0 && c.t.diff < 0 ? c.t.diff / negSum : null;
    push(`【一番の課題】${c.k}の満卓率${p1(v)}（目標85%まで▲${pt(MT_GOAL - v)}）。${c.t.diff < 0 ? `${c.dt}は予算比${pct(c.t.rate)}・${sman(c.t.diff)}${share != null && share >= 0.3 ? `で未達額の${Math.round(share * 100)}%` : ''}` : `${c.dt}の売上は予算比${pct(c.t.rate)}だが、席はまだ空いている`}。`);
    push(`　時間帯別：${[0, 1, 2, 3].map(i => `${MT_HOURS[i]}${c.arr[i] != null ? p1(c.arr[i]) : '－'}`).join('・')}。${lo.length === 4 ? '全時間帯が目標割れで、営業全体が円滑でない' : `${lo.map(i => MT_HOURS[i]).join('・')}が目標割れ`}${lo.length === 4 && c.arr[worst] <= c.arr[4] - 0.08 ? `。特に${MT_HOURS[worst]}が低い` : ''}。`);
    const other = cand[1] || (() => { const k2 = c.k === '土' ? ['日祝', m.sun] : ['土', m.sat]; return k2[1] && k2[1][4] != null ? { k: k2[0], arr: k2[1] } : null; })();
    if (other) push(`　${other.k}は${p1(other.arr[4])}${other.arr[4] >= MT_GOAL ? '（目標達成）' : `（${[0, 1, 2, 3].filter(i => other.arr[i] != null && other.arr[i] < MT_GOAL).map(i => MT_HOURS[i]).join('・')}が目標割れ）`}。`);
    // 目標85%まで上げた場合の上積み（試算）：17〜21時の客数×(85%÷今の満卓率−1)
    const ti = DAYTYPES.indexOf(c.dt), g = s.grid && s.grid[ti];
    if (g && g[2].d) { const cpd = (g[2].cust + g[3].cust) / g[2].d, add = cpd * (MT_GOAL / v - 1), mon = add * c.t.days;
      if (add >= 1) push(`　目標85%まで上げた場合の上積み（試算）：${c.k}1日あたり客数約+${Math.round(add)}人、月で約+${Math.round(mon)}人・売上約+${man(mon * s.up)}${c.t.diff < 0 && mon * s.up >= -c.t.diff * 0.8 ? `（${c.dt}の未達額${sman(c.t.diff)}を取り戻せる規模）` : ''}。`); }
    const st = stayTxt(); if (st) push('　' + st.t);
    const nt = npsTxt(); if (nt) push('　' + nt);
    // 対策①：時間帯と滞在から
    if (lo.length === 4) acts.push(`空席の時間を減らす：${c.k}のピークはバッシング→セット→案内の担当を決め、空いた席を3分以内に案内。${lo.includes(3) && c.arr[3] <= c.arr[4] - 0.08 ? '20時以降は19時台の待ちのお客様を確実に案内。' : ''}`);
    else {
      const ps = [];
      if (lo.includes(0)) ps.push('17時：16時台までに仕込み・セット・人員配置を終え、17時台の案内を止めない');
      if (lo.includes(1) || lo.includes(2)) ps.push(`${[1, 2].filter(i => lo.includes(i)).map(i => MT_HOURS[i]).join('・')}：提供・会計・バッシングの遅れで案内が止まっていないか確認`);
      // 20時：店内のオペレーション（清掃・照明などクレンリネスは売上につながりにくいので対策にしない）
      if (lo.includes(3)) ps.push('20時：19時台からの提供・バッシング・案内の流れを途切れさせず、空いた席をすぐ案内に回す。19時台の待ちのお客様を確実に案内');
      acts.push(`満卓率の低い時間帯（${c.k}）：${ps.join('。')}。`);
    }
    if (st && st.da <= -3) acts.push('滞在が短い：追加注文の声がけと、品質・提供スピードで満足度を上げ、早く帰られるのを防ぐ。');
    const wUse = weak.slice(0, Math.max(0, 3 - acts.length)); wUse.forEach(w => acts.push(npsActText(w)));
    // 目標：85%との差の約3分の2を戻す
    const tg = Math.round((v + (MT_GOAL - v) * 2 / 3) * 100), tw = c.arr[worst] != null && c.arr[worst] < MT_GOAL ? Math.round((c.arr[worst] + (MT_GOAL - c.arr[worst]) * 2 / 3) * 100) : null;
    const goals = [`${c.k}の満卓率${tg}%${tw != null && lo.length < 4 || (tw != null && c.arr[worst] <= c.arr[4] - 0.08) ? `（${MT_HOURS[worst]}は${tw}%）` : ''}`];
    if (sy && Math.abs(sy.v - sy.avg) < 3) goals.push(`平均滞在は${Math.round(sy.v)}分前後を維持`);
    wUse.filter(w => w.a != null && w.v < w.a).forEach(w => goals.push(`${QSC_HEAD[w.k] || w.label}${Math.ceil(w.a * 10) / 10}以上`));
    if (o.np && o.npAvg && o.np.nps < o.npAvg.nps) goals.push('NPS +5pt');
    acts.splice(3); acts.push(`目標：${goals.join('、')}。`);
  } else {
    // 満卓率がない・達成している店：曜日区分の未達と、客数が最も減っている曜日区分×時間帯から
    const neg = s.byType.filter(t => t.budget > 0 && t.diff < 0).sort((a, b) => a.diff - b.diff)[0];
    let w = null; (s.grid || []).forEach((row, ti) => row.forEach((c, bi) => { if (c.custYoyDay == null || c.custDayDiff == null || c.same === false) return; const imp = c.custDayDiff * c.d; if (!w || imp < w.imp) w = { imp, ti, bi, c }; }));
    push(`【一番の課題】${neg ? `${neg.key}の未達（予算比${pct(neg.rate)}・${sman(neg.diff)}${negSum < 0 ? `、未達額の${Math.round(neg.diff / negSum * 100)}%` : ''}）` : `客数不足（予算比${pct(s.custRate)}）`}。${m && m.all && m.all[4] >= MT_GOAL ? `満卓率は${p1(m.all[4])}で目標達成。` : ''}`);
    if (w && w.imp < 0) push(`　客数が最も減っているのは${DAYTYPES[w.ti]}×${BANDS[w.bi].name}（1日あたり前年比${pct(w.c.custYoyDay)}・1日${sppl(w.c.custDayDiff)}）。`);
    const st = stayTxt(); if (st) push('　' + st.t);
    const nt = npsTxt(); if (nt) push('　' + nt);
    if (w && w.imp < 0) acts.push(`${DAYTYPES[w.ti]}の${BANDS[w.bi].name}：その時間帯の人員配置と提供・案内の流れを確認し、待ちや取りこぼしがないかを見る。`);
    const wUse = weak.slice(0, Math.max(0, 3 - acts.length)); wUse.forEach(x => acts.push(npsActText(x)));
    const goals = []; if (w && w.imp < 0) goals.push(`${DAYTYPES[w.ti]}×${BANDS[w.bi].name}の客数を1日${Math.max(1, Math.round(-w.c.custDayDiff * 2 / 3))}人戻す`);
    wUse.filter(x => x.a != null && x.v < x.a).forEach(x => goals.push(`${QSC_HEAD[x.k] || x.label}${Math.ceil(x.a * 10) / 10}以上`));
    acts.splice(3); if (goals.length) acts.push(`目標：${goals.join('、')}。`);
  }
  acts.forEach((t, i) => push(t.startsWith('目標：') ? `・${t}` : `・対策${'①②③'[i]}：${t}`));
  return L;
}
/**
 * 店舗の要約（「要約」モード）：売上・着地／要因（／値引）／【課題】／【対策】（2つまで）／【目標】。
 * コピーしてそのまま使えるように、店舗名は付けない（一括コピーのときだけ画面側で付ける）。
 * acts＝salesActions の結果（未達の店）。o は salesActions と同じ { D, ym, np, npAvg }。文字列の配列を返す
 */
function storeSummary(s, acts, o) {
  if (!s || !s.budget) return [];
  o = o || {};
  const out = [], fc = s.fc, ok = s.diff >= 0, first = t => String(t || '').split('。')[0];
  out.push(`売上${man(s.sales)}・予算比${pct(s.rate)}（${sman(s.diff)}）${ok ? 'で達成' : ''}${s.yoy ? `、前年比${pct(s.yoy)}${s.isNew ? '（新店）' : ''}` : ''}。`
    + (fc && fc.landing ? `着地見込み${man(fc.landing)}（月予算比${pct(fc.landRate)}・${sman(fc.landDiff)}）` : ''));
  const M = o.D && o.D.months ? o.D.months[o.ym] : null, m = M && M.stores ? M.stores[s.code] : null;
  if (ok) {
    // 達成の店：満卓率に伸びしろ（土・日祝で85%未満）があれば1行だけ
    const lo = m ? [['土', m.sat], ['日祝', m.sun]].filter(([, a]) => a && a[4] != null && a[4] < MT_GOAL).sort((x, y) => x[1][4] - y[1][4])[0] : null;
    if (lo) out.push(`ただし${lo[0]}の満卓率${(lo[1][4] * 100).toFixed(1)}%（目標85%まで▲${((MT_GOAL - lo[1][4]) * 100).toFixed(1)}pt）、席はまだ空いている。`);
    return out;
  }
  // 要因：客数と単価のどちらが大きいか
  if (s.custEff != null && s.upEff != null) {
    const main = s.custEff < 0 && s.custEff <= s.upEff ? '客数' : s.upEff < 0 ? '客単価' : '客数';
    out.push(`未達の主な要因は${main}：客数要因${sman(s.custEff)}、単価要因${sman(s.upEff)}${s.up ? `（客単価${yen(s.up)}${s.bUp ? `・予算${syen(s.up - s.bUp)}` : ''}）` : ''}。`);
  }
  const weak = npsWeak(o.np, o.npAvg);
  if (!(o.np && weak.length)) { const ds = discSimple(s); if (ds) out.push(ds.replace(/^・/, '')); }
  // 【課題】一番の課題の最初の文＋（満卓率なら）いちばん低い時間、（客数なら）いちばん減ったところ。NPSが低ければその1行
  const T = (acts || []).map(x => x.t), head = T.find(t => /^【一番の課題】/.test(t)), ks = [];
  if (head) {
    let t = first(head.replace(/^【一番の課題】/, ''));
    const hr = T.find(t => /^　時間帯別：/.test(t));
    if (hr) { const hs = [...hr.matchAll(/(\d+時)([\d.]+)%/g)].map(x => [x[1], +x[2]]).sort((a, b) => a[1] - b[1]); if (hs.length && hs[0][1] < 85) t += `、特に${hs[0][0]}${hs[0][1].toFixed(1)}%`; }
    const cw = T.find(t => /^　客数が最も減っているのは/.test(t));
    if (cw) t += '。' + cw.trim().replace(/。$/, '');
    ks.push(t + '。');
  }
  if (o.np && weak.length) ks.push(`NPS${o.np.nps.toFixed(1)}${o.npAvg && o.npAvg.nps != null ? `（業態平均${o.npAvg.nps.toFixed(1)}）` : ''}、${weak.map(w => QSC_HEAD[w.k] || w.label).join('と')}が低い。`);
  if (ks.length) out.push('【課題】', ...ks);
  // 【対策】2つまで（①平日のディナーピーク：…）と【目標】
  const ac = T.filter(t => /^・対策[①②]：/.test(t)).slice(0, 2).map(t => t.replace(/^・対策(.)：([^：。]{1,24})：/, (_, n, l) => { const mm = l.match(/^(.+)（(土|日祝|平日|休前日|土曜|日祝日)）$/); return `${n}${mm ? mm[2] + 'の' + mm[1] : l}：`; }).replace(/^・対策(.)：/, '$1'));
  if (ac.length) out.push('【対策】', ...ac);
  const g = T.find(t => /^・目標：/.test(t)); if (g) out.push('【目標】', g.replace(/^・目標：/, ''));
  return out;
}
/** エリアの要約：売上・着地、達成店数と未達の店、要因（名前は付けない） */
function areaSummary(a, stores) {
  if (!a || !a.budget) return [];
  const out = [], fc = a.fc, ng = stores.filter(x => x.budget && x.diff < 0).sort((x, y) => x.diff - y.diff);
  out.push(`売上${man(a.sales)}・予算比${pct(a.rate)}（${sman(a.diff)}）${yoyTxt(a) ? `、${yoyTxt(a)}` : ''}。` + (fc && fc.landing ? `着地見込み${man(fc.landing)}（月予算比${pct(fc.landRate)}・${sman(fc.landDiff)}）` : ''));
  out.push(`予算達成${stores.filter(x => x.budget && x.diff >= 0).length}店／${stores.filter(x => x.budget).length}店。` + (ng.length ? `未達：${ng.slice(0, 5).map(x => `${x.name}${sman(x.diff)}`).join('、')}${ng.length > 5 ? `ほか${ng.length - 5}店` : ''}。` : ''));
  if (a.diff < 0 && a.custEff != null) out.push(`未達の主な要因は${a.custEff <= a.upEff ? '客数' : '客単価'}：客数要因${sman(a.custEff)}（客数予算比${pct(a.custRate)}）、単価要因${sman(a.upEff)}。`);
  return out;
}
/** 要約を、要約モードだけのコメント行にする */
const summaryRows = L => L.map(t => ({ t, d: true, s: true, m: true }));
/* ===== 出来事表：今月と前年同月の出来事・期間限定メニュー・販促（EV＝サーバーの getEvents の結果） ===== */
/** 出来事表（.xlsx にしたもの）を読む：{ global: {年月: {見出し: 文}}, stores: {店: {年月: 文}}, storePromo, fairs: [[名前, 開始, 終了]], promos: [[名前, 開始, 終了, 種類]] } */
function extractEvents(XLSX, wb) {
  const NONE = /^(特に)?(なし|無し)$|^特記(事項)?なし$/, GL = ['全体出来事', 'テレビ/CM放映', '全体災害情報', '社会情勢'];
  // .xlsx にすると「/」がシート名から消える（【出来事表】競合/店舗 → 競合店舗）ので、「/」と空白を除いて比べる
  const nz = t => String(t).replace(/[\/／\s]/g, '');
  const sheet = n => { const k = wb.SheetNames.find(x => nz(x) === nz(n)); return k ? XLSX.utils.sheet_to_json(wb.Sheets[k], { header: 1, raw: true, defval: '' }) : null; };
  // 日付のセル（Date）は時差でずれないように昼にしてから年月日を取る
  const day = x => { if (x instanceof Date) { const d = new Date(x.getTime() + 12 * 3600e3); return [d.getFullYear(), d.getMonth() + 1, d.getDate()]; } const m = String(x).match(/(\d{4})[\/\-年](\d{1,2})[\/\-月](\d{1,2})/); return m ? [+m[1], +m[2], +m[3]] : null; };
  const ymOf = x => { if (x instanceof Date) { const d = day(x); return `${d[0]}-${String(d[1]).padStart(2, '0')}`; } const m = String(x).trim().match(/^(\d{4})年\s*(\d{1,2})月$/); return m ? `${m[1]}-${m[2].padStart(2, '0')}` : null; };
  const txt = x => x instanceof Date ? '' : String(x == null ? '' : x).trim();
  const layout = v => {
    let mRow = -1, hRow = -1;
    for (let r = 0; r < Math.min(v.length, 30); r++) { const row = v[r] || []; if (mRow < 0 && row.filter(x => ymOf(x)).length >= 3) mRow = r; if (txt(row[0]) === '店舗コード') { hRow = r; break; } }
    const cols = {}; if (mRow >= 0) v[mRow].forEach((x, c) => { const y = ymOf(x); if (y) cols[y] = c; });
    return { mRow, hRow, cols };
  };
  const storesOf = (v, L) => { const out = {}; if (L.hRow < 0) return out;
    for (let r = L.hRow + 1; r < v.length; r++) { const row = v[r] || [], code = String(row[0] == null ? '' : row[0]).trim(); if (!/^\d+$/.test(code)) continue;
      Object.entries(L.cols).forEach(([ym, c]) => { const t = txt(row[c]); if (t && !NONE.test(t)) (out[code] = out[code] || {})[ym] = t; }); }
    return out; };
  const out = { global: {}, stores: {}, storePromo: {}, fairs: [], promos: [] };
  const v = sheet('【出来事表】競合/店舗');
  if (v) { const L = layout(v), end = L.hRow < 0 ? L.mRow : L.hRow;
    for (let r = 0; r < end; r++) { const row = v[r] || [], lb = txt(row[2]); if (!GL.includes(lb)) continue;
      Object.entries(L.cols).forEach(([ym, c]) => { const t = txt(row[c]); if (t && !NONE.test(t)) (out.global[ym] = out.global[ym] || {})[lb] = t; }); }
    out.stores = storesOf(v, L); }
  const p = sheet('【販促内容】店舗'); if (p) out.storePromo = storesOf(p, layout(p));
  // 全体販促（【販促内容】店舗の上の行「全体販促①〜⑤」）：月の列の文から日付と販促名を読み取る（「販促期間」シートにないものを足す）
  const auto = [];
  if (p) { const L = layout(p), end = L.mRow < 0 ? 0 : L.mRow;
    for (let r = 0; r < end; r++) { const row = p[r] || []; if (!/全体販促/.test(txt(row[2]))) continue;
      Object.entries(L.cols).forEach(([ym, c]) => { const t = txt(row[c]); if (t && !NONE.test(t)) parsePromoCell(t, ym).forEach(x => auto.push(x)); }); } }
  const list = (n, k) => (sheet(n) || []).slice(1).map(r => { const a = day(r[1]), b = day(r[2]); return txt(r[0]) && a && b ? [txt(r[0]), a.join('/'), b.join('/'), ...(k > 3 ? [txt(r[3])] : [])] : null; }).filter(Boolean);
  out.fairs = list('期間限定メニュー期間', 3); out.promos = list('販促期間', 4);
  // 自動で読んだ販促は、「販促期間」シートに同じ開始日・似た名前のものがなければ足す（同じ販促が2つの月の列にあるときも1つに）
  const nzP = t => String(t).normalize('NFKC').replace(/[\s（）()【】]/g, '').replace(/投函|実施|配信/g, '');
  const near = (x, y) => +promoDate(x[1]) === +promoDate(y[1]) && (nzP(x[0]).includes(nzP(y[0]).slice(0, 3)) || nzP(y[0]).includes(nzP(x[0]).slice(0, 3)));
  auto.forEach(x => { if (!out.promos.some(y => near(x, y))) out.promos.push(x); });
  out.promos.sort((a, b) => promoDate(a[1]) - promoDate(b[1]));
  return out;
}
const promoDate = t => { const x = String(t).match(/(\d{4})\/(\d{1,2})\/(\d{1,2})/); return x ? new Date(+x[1], +x[2] - 1, +x[3]) : null; };
/** 販促の種類（「販促期間」シートと同じ分け方） */
function promoKind(n) {
  if (/チラシ|折込|折り込み/.test(n)) return 'チラシ';
  if (/CM|映画館|ウォーカー|テレビ|TV|ラジオ/i.test(n)) return 'CM・メディア';
  if (/SNS|広告|YouTube|ドラマ|インスタ|Instagram|TikTok|X\s/i.test(n)) return 'SNS・Web広告';
  if (/クーポン|割引|%|％|PayPay|リロ|U29|肉の日|再来店|優待/i.test(n)) return 'クーポン・割引';
  return 'アプリ・キャンペーン';
}
/**
 * 「【販促内容】店舗」の全体販促のセル（書き方がまちまち・箇条書き）から [販促名, 開始, 終了, 種類, '自動'] を読む。ym＝その列の年月（年を決めるのに使う）
 * 例：「11/2~12/25 PayPayクーポン」「SNS販促 7/1~7/31」「1月10日～3月2日 チラシ投函」「7/28~30肉の日」「肉の日クーポン実施9/29・9/30」「10/中旬～11/31 リロクラブ10％」「9/2~SNSキャンペーン」（終わりがないときは月末まで）
 */
function parsePromoCell(text, ym) {
  const [cy, cm] = ym.split('-').map(Number), out = [];
  const yearOf = m => { let best = cy, bd = 99; [cy - 1, cy, cy + 1].forEach(y => { const d = Math.abs((y * 12 + m) - (cy * 12 + cm)); if (d < bd) { bd = d; best = y; } }); return best; };
  const dayOf = t => t === '上旬' ? 5 : t === '中旬' ? 15 : t === '下旬' ? 25 : +t;
  const fmt = (y, m, d) => { const last = new Date(y, m, 0).getDate(); return `${y}/${String(m).padStart(2, '0')}/${String(Math.min(d, last)).padStart(2, '0')}`; };
  String(text).normalize('NFKC').split(/\n+/).map(x => x.trim()).filter(Boolean).forEach(line => {
    const D = '(\\d{1,2})\\s*[\\/月]\\s*(\\d{1,2}|上旬|中旬|下旬)日?';
    const re = new RegExp(D + '(?:\\s*[~〜～\\-ー]\\s*(?:(\\d{1,2})\\s*[\\/月]\\s*)?(\\d{1,2}|上旬|中旬|下旬)?日?)?' + '(?:\\s*[・,、]\\s*' + D + ')?');
    const m = line.match(re); if (!m) return;
    const m1 = +m[1], d1 = dayOf(m[2]); if (!(m1 >= 1 && m1 <= 12) || !(d1 >= 1)) return;
    let m2, d2;
    if (m[4]) { m2 = m[3] ? +m[3] : m1; d2 = dayOf(m[4]); }
    else if (m[5]) { m2 = +m[5]; d2 = dayOf(m[6]); }   // 「9/29・9/30」
    else if (/[~〜～\-ー]/.test(m[0])) { m2 = m1; d2 = 31; } // 「9/2~」：終わりがない → 月末まで
    else { m2 = m1; d2 = d1; }                       // 1日だけ
    const y1 = yearOf(m1), y2 = m2 < m1 ? y1 + 1 : y1;
    let name = line.replace(m[0], ' ').replace(/^[\s:：・\-]+|[\s:：・\-]+$/g, '').replace(/\s+/g, ' ').replace(/実施$/, '').trim();
    if (!name) return;
    out.push([name, fmt(y1, m1, d1), fmt(y2, m2, d2), promoKind(name), '自動']);
  });
  return out;
}
/**
 * 販促の効果：販促前（開始の前の14日）と販促中（開始〜終了、ただし分析した日まで）を比べる
 * rows＝売上集計表の日別（前の月も含める）、pays＝営業内訳詳細表（PayPay の行）。客数前年比・1日あたり客数・客単価・PayPay比率
 */
const isPayPromo = r => PAYPAY_RE.test(String(r[0]).normalize('NFKC'));
const isCmPromo = r => (r[3] || promoKind(r[0])) === 'CM・メディア' || /CM/i.test(String(r[0]).normalize('NFKC'));
/** 検証の終わり：CM・メディアは放送（掲載）の終わりから1か月後まで（効果があとから出るため）。それ以外は販促の終わり */
const promoMeasureEnd = r => { const e = promoDate(r[2]); return e && isCmPromo(r) ? new Date(e.getFullYear(), e.getMonth() + 1, e.getDate()) : e; };
function promoEffect(promo, rows, pays, lastDate, pRows) {
  const a = promoDate(promo[1]), e = promoDate(promo[2]), me = promoMeasureEnd(promo); if (!a || !e || a > lastDate) return null;
  const pay = isPayPromo(promo); if (!pay) pays = [];
  const b = me < lastDate ? me : lastDate, b0 = new Date(a.getTime() - 86400e3), a0 = new Date(a.getTime() - 14 * 86400e3);
  const payDays = new Set((pays || []).filter(p => p.pay && p.date).map(p => p.code + '|' + +p.date)), payAll = new Set((pays || []).filter(p => p.date).map(p => p.code + '|' + +p.date));
  // 前年：売上集計表の「客数前年」「売上前年」の列。なければ前年のファイルの364日前（同じ曜日）
  const pk = {}; (pRows || []).forEach(r => { if (r.date) pk[r.code + '|' + +r.date] = r; });
  const withP = r => { if (r.pCustPos > 0 || !pRows || !pRows.length) return r; const q = pk[r.code + '|' + (+r.date - 364 * 86400e3)] || pk[r.code + '|' + +new Date(r.date.getFullYear(), r.date.getMonth(), r.date.getDate() - 364)];
    return q ? { ...r, pCustPos: q.cust, pSalesPos: q.sales } : r; };
  const win = (x, y) => {
    const rs = rows.filter(r => r.date >= x && r.date <= y && r.sales > 0).map(withP), days = new Set(rs.map(r => +r.date)).size;
    if (!days) return null;
    const S = k => sum(rs, r => r[k] || 0), cust = S('cust'), sales = S('sales');
    const yr = rs.filter(r => r.pCustPos > 0), pc = sum(yr, r => r.pCustPos), ps = sum(yr.filter(r => r.pSalesPos > 0), r => r.pSalesPos);
    const pr = rs.filter(r => payAll.has(r.code + '|' + +r.date)), pg = sum(pr, r => r.groups || 0);
    const pp = sum((pays || []).filter(p => p.pay && p.date >= x && p.date <= y && pr.some(r => r.code === p.code && +r.date === +p.date)), p => p.count);
    return { from: x, to: y, days, custDay: cust / days, up: cust ? sales / cust : null, custYoy: pc ? sum(yr, r => r.cust) / pc : null,
      upYoy: pc && ps ? (sum(yr, r => r.sales) / sum(yr, r => r.cust)) / (ps / pc) : null, payShare: pr.length >= days * 0.6 && pg ? pp / pg : null, payDays: pr.length };
  };
  const before = win(a0, b0), during = win(a, b);
  if (!before || !during || before.days < 5) return null;
  return { name: promo[0], kind: promo[3] || promoKind(promo[0]), start: a, end: e, measureEnd: me, cm: isCmPromo(promo), pay, before, during, partial: me > lastDate, auto: promo[4] === '自動' };
}
/**
 * 出来事表の店舗販促の文から、チラシ（折込・ポスティング・CDDS）の配布部数を読む：{ count, joint（連名）, parts }
 * 例：「12/12 チラシ8330部」「ポスティング　12,960」「折込：30,600部、ランチ5%OFF」「3日チラシ20000」「CDDS 14,000部」「チラシ5万部」「ポ10570、SNS30000」
 * SNS の金額（SNS3万・SNS30000）・日付・組数・円は数えない
 */
function flyerCount(text) {
  let t = String(text || '').replace(/[\u2460-\u24ff\u3251-\u32bf\u2776-\u2793]/g, ' ').normalize('NFKC');
  if (!/チラシ|ﾁﾗｼ|ポ\s*\d|ポス|折込|折り込み|折ポ|CDDS|新聞|部|枚/i.test(t)) return null;
  // 日付・期間を消す（「10/3」「10月4日」「3日」「12/11~1/15」）
  t = t.replace(/\d{4}\/\d{1,2}\/\d{1,2}/g, ' ').replace(/\d{1,2}\s*[\/月]\s*\d{1,2}\s*日?/g, ' ').replace(/(^|[^\d,.])\d{1,2}\s*日/g, '$1 ');
  t = t.replace(/SNS\s*[:：]?\s*[\d,.]+\s*万?\s*円?/gi, ' ').replace(/\d[\d,]*\s*(円|千円|組|件|名|個|%|％|km|キロ)/gi, ' ');
  const parts = [], num = (a, man) => { const v = parseFloat(String(a).replace(/[,，]/g, (m, i, str) => /^\d{3}(\D|$)/.test(str.slice(i + 1)) ? '' : '.')) * (man ? 10000 : 1); return v; };
  t = t.replace(/(\d+(?:\.\d+)?)\s*千\s*部/g, (m, a) => ` ${Math.round(parseFloat(a) * 1000)}部`).replace(/(チラシ|ﾁﾗｼ)[^\d\n]{0,6}配布\s*(\d+(?:\.\d+)?)\s*万/g, (m, k, a) => ` ${Math.round(parseFloat(a) * 10000)}部`);
  t = t.replace(/(\d[\d,，.]*)\s*(万)?\s*(部|枚)/g, (m, a, man) => { const v = num(a, man); if (v >= 100 && v <= 300000) parts.push(Math.round(v)); return ' '; });
  t.replace(/(チラシ|ﾁﾗｼ|ポスティング|ポス|折込|折り込み|折ポ|新聞折込|CDDS|(?:^|[、,\s])ポ|(?:^|[、,\s])折)\s*[:：]?\s*(\d[\d,]{2,})(?![\d,]*\s*[\/~〜～])/gi, (m, k, a) => { const v = num(a); if (v >= 500 && v <= 300000) parts.push(Math.round(v)); return ''; });
  if (!parts.length) return null;
  // 「チラシ15330部 茨木市3780部 高槻市11550部」のように合計と内訳が両方あるときは合計だけ
  for (let i = 0; i < parts.length; i++) { const rest = parts.filter((_, j) => j !== i), sum = rest.reduce((x, y) => x + y, 0);
    if (rest.length >= 2 && Math.abs(sum - parts[i]) <= 1) { parts.splice(0, parts.length, parts[i]); break; } }
  return { count: parts.reduce((x, y) => x + y, 0), joint: /連名|連盟/.test(String(text)), parts };
}
/** 出来事表に店が書いたチラシの回収数（「チラシ回収トータル81組」「チラシ戻り 66組」「チラシ誘因 60件」「チラシ　33組」）。なければ null */
function flyerBack(text) {
  const t = String(text || '').normalize('NFKC'), m = t.match(/(?:チラシ|ﾁﾗｼ)[^\n\d]{0,12}?(?:\d+\s*千円\s*)?(\d+)\s*(組|件)/);
  return m ? +m[1] : null;
}
const ymAdd = (ym, d) => { const [y, m] = ym.split('-').map(Number), x = new Date(y, m - 1 + d, 1); return `${x.getFullYear()}-${String(x.getMonth() + 1).padStart(2, '0')}`; };
/**
 * 店のチラシの回収率：{ name, start, end, from, to, count（配布部数）, uses（回収数）, src（'pos'＝営業内訳詳細表の値引／'memo'＝出来事表の記載）, joint, missing }
 * 配布部数＝出来事表「【販促内容】店舗」の、全体チラシの開始月（なければ前の月）の欄。全体チラシがない月は、その月の欄に部数があれば店のチラシとして扱う
 * 回収数＝営業内訳詳細表の値引で名前に「チラシ」があるものの件数（開始日〜クーポン期限、ただし分析日まで）
 */
function flyerStat(EV, code, ym, pays, lastDate, orders) {
  if ((!EV && !(orders && orders.length)) || !lastDate) return null;
  EV = EV || {};
  const sp = (EV.storePromo || {})[code] || {}, [y, m] = ym.split('-').map(Number), m0 = new Date(y, m - 1, 1), m1 = new Date(y, m, 0);
  const isF = p => (p[3] || promoKind(p[0])) === 'チラシ';
  const ps = (EV.promos || []).filter(p => isF(p)).map(p => ({ name: p[0], start: promoDate(p[1]), end: promoDate(p[2]) || promoDate(p[1]) })).filter(p => p.start && p.start <= m1 && p.end >= m0 && p.start <= lastDate).sort((a, b) => b.start - a.start);
  let pr = ps[0] || null, f = null;
  let guess = false;
  // 発注資料があれば優先：全体チラシの開始日の前後3週間に折込日がある分。全体チラシがなければ、その月に折込日がある分（クーポン期限は折込日から35日とみなす）
  const od = (orders || []).filter(r => r.code === code && r.date), D = 864e5, ofF = xs => xs.length ? { count: xs.reduce((a, r) => a + r.count, 0), joint: xs.some(r => r.joint.length), parts: xs.map(r => r.count), order: xs } : null;
  if (pr) f = ofF(od.filter(r => Math.abs(r.date - pr.start) <= 21 * D));
  if (!f) { const xs = od.filter(r => r.date >= m0 && r.date <= m1 && r.date <= lastDate && !(pr && Math.abs(r.date - pr.start) <= 21 * D));
    if (xs.length && !pr) { f = ofF(xs); const st = xs[0].date; pr = { name: '', start: st, end: new Date(st.getFullYear(), st.getMonth(), st.getDate() + 35) }; guess = true; } }
  if (!f && pr) { const sy = `${pr.start.getFullYear()}-${String(pr.start.getMonth() + 1).padStart(2, '0')}`; f = flyerCount(sp[sy]) || flyerCount(sp[ymAdd(sy, -1)]); }
  if (!f) { f = flyerCount(sp[ym]); if (!f) return null; pr = { name: '', start: m0, end: m1 }; }
  const from = pr.start, mine = (pays || []).filter(r => r.code === code && r.date);
  let uses = 0, src = 'pos', missing = '', to = pr.end < lastDate ? pr.end : lastDate;
  if (mine.length) {
    mine.forEach(r => { if (!r.pay && r.cat === 'チラシ' && r.date >= from && r.date <= to) uses += r.count || 0; });
    const first = mine.reduce((a, r) => r.date < a ? r.date : a, mine[0].date);
    const lastP = mine.reduce((a, r) => r.date > a ? r.date : a, mine[0].date); if (lastP < to) to = lastP;
    if (first - from > 864e5 * 1.5) missing = `${from.getMonth() + 1}月`;
  } else {
    const sy = `${from.getFullYear()}-${String(from.getMonth() + 1).padStart(2, '0')}`; let v = null;
    for (let k = sy; k <= ymAdd(ym, 2) && v == null; k = ymAdd(k, 1)) v = flyerBack(sp[k]);
    if (v == null) return { name: pr.name, start: pr.start, end: pr.end, from, to, count: f.count, uses: null, src: '', joint: f.joint, order: f.order || null, guess };
    uses = v; src = 'memo';
  }
  return { name: pr.name, start: pr.start, end: pr.end, from, to, count: f.count, uses, src, joint: f.joint, missing, order: f.order || null, guess };
}
/** エリアのチラシ回収率（回収数がある店だけ合計） */
function flyerArea(stores) {
  const xs = stores.map(s => s.flyer).filter(f => f && f.count && f.uses != null); if (!xs.length) return null;
  const nm = [...new Set(xs.map(f => f.name))];
  return { name: nm.length === 1 ? nm[0] : '', start: xs[0].start, end: xs[0].end, from: xs.reduce((a, f) => f.from < a ? f.from : a, xs[0].from), to: xs.reduce((a, f) => f.to > a ? f.to : a, xs[0].to),
    count: xs.reduce((a, f) => a + f.count, 0), uses: xs.reduce((a, f) => a + f.uses, 0), joint: xs.some(f => f.joint), n: xs.length, memo: xs.filter(f => f.src === 'memo').length, missing: [...new Set(xs.map(f => f.missing).filter(Boolean))].join('・') };
}
/** チラシの回収率のコメント（店・エリア共通）。f＝{ name, start, end, from, to, count, uses, joint, months } */
function flyerLines(f, stores) {
  if (!f || !f.count) return [];
  const n = v => Math.round(v).toLocaleString('ja-JP'), md2 = d => `${d.getMonth() + 1}/${d.getDate()}`, rt = x => `${(x.uses / x.count * 100).toFixed(2)}%`;
  const head = `・チラシの回収率：${f.name ? `${f.name}（${md2(f.start)}〜クーポン期限${md2(f.end)}）` : `店のチラシ（${md2(f.from)}〜）`}　`;
  if (f.uses == null) return [{ t: `${head}配布${n(f.count)}部${f.order ? '（発注資料）' : ''}。回収数は営業内訳詳細表（値引の「チラシ」）を入れると出ます。`, d: false }];
  const L = [{ t: `${head}配布${n(f.count)}部${f.order ? '（発注資料）' : ''}${f.n > 1 ? `（${f.n}店）` : ''}、回収${n(f.uses)}件（${md2(f.from)}〜${md2(f.to)}${f.to < f.end ? '時点' : ''}）、回収率${rt(f)}。`, d: false }];
  if (f.src === 'memo' || f.memo) L.push({ t: `　※回収数は${f.memo && f.memo < f.n ? `${f.memo}店が` : ''}出来事表に書かれた数です（営業内訳詳細表がないため）。`, d: true });
  if (f.guess) L.push({ t: '　※全体チラシの期間が出来事表にないため、折込日から35日間をクーポンの期間として数えています。', d: true });
  if (f.joint) L.push({ t: '　※連名のチラシは部数を複数の店で分け合っているため、回収率が低めに出ることがあります。', d: true });
  if (f.missing) L.push({ t: `　※${f.missing}の営業内訳詳細表がないため、その期間の回収数は入っていません（前の月の営業内訳詳細表も入れると正確になります）。`, d: true });
  if (stores && stores.length > 1) { const xs = stores.filter(s => s.flyer && s.flyer.count && s.flyer.uses != null).sort((a, b) => b.flyer.uses / b.flyer.count - a.flyer.uses / a.flyer.count);
    if (xs.length >= 4) L.push({ t: `　回収率の高い店：${xs.slice(0, 3).map(s => `${s.name} ${rt(s.flyer)}`).join('、')}／低い店：${xs.slice(-2).reverse().map(s => `${s.name} ${rt(s.flyer)}`).join('、')}。`, d: false }); }
  return L;
}
/** 販促の効果のコメント。others＝同じ時期のほかの販促の名前（効果が混ざる） */
function promoEffectLines(ef, others) {
  if (!ef) return [];
  const B = ef.before, D = ef.during, n = v => Math.round(v).toLocaleString('ja-JP');
  const ptx = (x, y) => x != null && y != null ? `${pct(x)}→${pct(y)}（${pt(y - x)}）` : null;
  const parts = [];
  const cy = ptx(B.custYoy, D.custYoy); if (cy) parts.push(`客数前年比 ${cy}`);
  parts.push(`1日あたり客数 ${n(B.custDay)}→${n(D.custDay)}人`);
  if (B.up && D.up) parts.push(`客単価 ${n(B.up)}→${n(D.up)}円（${D.up - B.up >= 0 ? '+' : '▲'}${n(Math.abs(D.up - B.up))}円）`);
  if (ef.pay) { const py = ptx(B.payShare, D.payShare); if (py) parts.push(`PayPay比率 ${py}`); else if (D.payShare != null) parts.push(`PayPay比率（販促中）${pct(D.payShare)}`); }
  let v = '';
  if (B.custYoy != null && D.custYoy != null) { const d = D.custYoy - B.custYoy;
    v = d >= 0.02 ? '客数前年比が上がっており、来店増につながった可能性があります' : d <= -0.02 ? '客数前年比は下がっており、来店増は見られません' : '客数前年比はほぼ変わらず、来店増ははっきりしません';
    if (B.payShare != null && D.payShare != null && D.payShare - B.payShare >= 0.03 && d < 0.02) v += '（PayPayの利用は増えたので、来店したお客様の支払いが切り替わった可能性）'; }
  const md2 = d => `${d.getMonth() + 1}/${d.getDate()}`;
  if (D.days < 7) v = (v ? v + '。' : '') + `${ef.cm ? '検証期間' : '販促中'}のデータがまだ${D.days}日のため参考値です`;
  const per = ef.cm ? `${md2(ef.start)}〜${md2(ef.end)}放送、検証は${md2(ef.measureEnd)}まで${ef.partial ? `・今は${md2(D.to)}まで` : ''}` : `${md2(ef.start)}〜${md2(ef.end)}${ef.partial ? `、${md2(D.to)}まで` : ''}`;
  const L = [{ t: `・販促の効果：${ef.name}（${per}）　販促前${B.days}日→${ef.cm ? '放送中と放送後' : '販促中'}${D.days}日：${parts.join('、')}。${v ? v + '。' : ''}`, d: false }];
  if (others && others.length) L.push({ t: `　※同じ時期のほかの販促：${others.join('、')}（効果が混ざります）。比べ方：販促前＝開始前の14日${ef.cm ? '、CMは放送後1か月まで' : ''}、前年比は売上集計表の「客数前年」。`, d: true });
  return L;
}
/** その月に重なり、分析した日までに始まった全体販促（新しい順に最大 n 件） */
function promosInMonth(EV, ym, lastDate, n) {
  const [y, m] = ym.split('-').map(Number), s = new Date(y, m - 1, 1);
  return ((EV && EV.promos) || []).filter(r => { const a = promoDate(r[1]), b = promoMeasureEnd(r); return a && b && a <= lastDate && b >= s; })
    .sort((p, q) => promoDate(q[1]) - promoDate(p[1])).slice(0, n || 4);
}
/** PayPay を出す月か：出来事表の PayPay の販促の期間の月だけ（実施中にポイントが戻る施策で、集客も実施中だけ）。出来事表がなければ出す */
function payMonth(EV, ym) {
  if (!EV || !EV.promos) return true;
  const [y, m] = ym.split('-').map(Number), s = new Date(y, m - 1, 1), e = new Date(y, m, 0);
  return EV.promos.filter(isPayPromo).some(r => { const a = promoDate(r[1]), b = promoDate(r[2]); if (!a || !b) return false; return a <= e && b >= s; });
}
const evYm = (ym, d) => { const [y, m] = ym.split('-').map(Number), k = y * 12 + m - 1 + d; return `${Math.floor(k / 12)}-${String(k % 12 + 1).padStart(2, '0')}`; };
const evFlat = t => /^(特に)?(なし|無し)$|^特記(事項)?なし$/.test(String(t || '').trim()) ? '' : String(t || '').split(/\n+/).map(x => x.trim()).filter(Boolean).join('／');
const evShort = (t, n) => t.length > n ? t.slice(0, n) + '…' : t;
/** 長い文は、簡潔版は短く・詳細版は全部 */
function evRow(label, t, n) {
  const f = evFlat(t); if (!f) return [];
  return f.length > n ? [{ t: `・${label}：${evShort(f, n)}`, d: false, s: true }, { t: `・${label}：${f}`, d: true }] : [{ t: `・${label}：${f}`, d: false }];
}
function storeEventLines(EV, code, ym) {
  if (!EV || !ym) return [];
  const py = evYm(ym, -12), st = (EV.stores || {})[code] || {}, sp = (EV.storePromo || {})[code] || {};
  return [...evRow('今月の出来事', st[ym], 90), ...evRow('前年同月の出来事', st[py], 90), ...evRow('今月の店舗販促', sp[ym], 60), ...evRow('前年同月の店舗販促', sp[py], 60)];
}
/** その月に重なる期間（[名前, 開始, 終了, …]）。日付は「2025/07/24」 */
function evOverlap(list, ym) {
  const [y, m] = ym.split('-').map(Number), s = new Date(y, m - 1, 1), e = new Date(y, m, 0);
  const d = t => { const x = String(t).match(/(\d{4})\/(\d{1,2})\/(\d{1,2})/); return x ? new Date(+x[1], +x[2] - 1, +x[3]) : null; };
  const md = t => `${t.getMonth() + 1}/${t.getDate()}`;
  return (list || []).map(r => ({ r, a: d(r[1]), b: d(r[2]) })).filter(x => x.a && x.b && x.a <= e && x.b >= s).map(x => `${x.r[0]}（${md(x.a)}〜${md(x.b)}）`);
}
function areaEventLines(EV, ym) {
  if (!EV || !ym) return [];
  const py = evYm(ym, -12), L = [];
  const gl = k => { const g = (EV.global || {})[k] || {}; return [g['全体出来事'], evFlat(g['全体災害情報']) ? '災害：' + evFlat(g['全体災害情報']) : ''].filter(Boolean).map(evFlat).join('／'); };
  const sub = k => { const g = (EV.global || {})[k] || {}; return [g['テレビ/CM放映'] ? 'テレビ・CM：' + evFlat(g['テレビ/CM放映']) : '', g['社会情勢'] ? '社会情勢：' + evFlat(g['社会情勢']) : ''].filter(Boolean).join('／'); };
  [[ym, '今月'], [py, '前年同月']].forEach(([k, lb]) => { const t = gl(k), u = sub(k); if (t) L.push({ t: `・${lb}の全体出来事：${t}`, d: false }); if (u) L.push({ t: `　${u}`, d: true }); });
  const f0 = evOverlap(EV.fairs, ym), f1 = evOverlap(EV.fairs, py);
  if (f0.length || f1.length) L.push({ t: `・期間限定メニュー：今月 ${f0.join('、') || 'なし'}／前年同月 ${f1.join('、') || 'なし'}`, d: false });
  const p0 = evOverlap(EV.promos, ym), p1 = evOverlap(EV.promos, py);
  if (p0.length || p1.length) L.push({ t: `・販促：今月 ${p0.join('、') || 'なし'}／前年同月 ${p1.join('、') || 'なし'}`, d: false });
  return L;
}
/** 出来事の文から、その月の日付ごとの出来事（{日: [文]}）。「8/16台風」「8月13日…」「12/19～12/27…」の形 */
function eventDays(text, month) {
  const out = {}, add = (d, t) => { if (d >= 1 && d <= 31) (out[d] = out[d] || []).push(t); };
  String(text || '').split(/\n+|　+|\s{2,}|[、，,](?=\s*\d{1,2}\s*[\/月])/).map(x => x.trim()).filter(Boolean).forEach(seg => {
    const re = /(?<![\d\/])(\d{1,2})\s*[\/月]\s*(\d{1,2})日?(?:\s*[～~\-ー]\s*(?:(\d{1,2})\s*[\/月]\s*)?(\d{1,2})日?)?/g;
    let m, hit = false;
    while ((m = re.exec(seg))) {
      if (+m[1] !== month) continue;
      const a = +m[2], b = m[4] && (!m[3] || +m[3] === month) ? +m[4] : a;
      for (let d = a; d <= Math.min(b, a + 31); d++) add(d, seg);
      hit = true;
    }
    return hit;
  });
  return out;
}
/** 人の一番の課題と対策：標準比が予算標準比を超えている店だけ */
function laborActions(s) {
  const x = s.std; if (!x || x.missing || x.budgetRate == null || !x.cutStd) return [];
  const br = x.budgetRate, rate = x.cutRate; if (rate == null || rate <= br) return [];
  const L = [], push = t => L.push({ t, d: false });
  const over = x.cutHours - x.cutStd * br, bt = (x.byType || []).filter(b => b.cutStd > 0), top = [...bt].sort((a, b) => (b.cutHours - b.cutStd * br) - (a.cutHours - a.cutStd * br))[0];
  const fc = x.fcAcc, fr = top && fc ? (top.type === 1 ? fc.wd : fc.we) : null;
  const tr = s.tenure ? s.tenure.hires.length * TRAIN_H : 0, rateX = tr ? (x.cutHours - tr) / x.cutStd : null;
  const fd = v => `${v >= 1 ? '+' : '▲'}${Math.abs((v - 1) * 100).toFixed(1)}%`;
  push(`【一番の課題】標準比${p0(rate)}（予算標準比${p0(br)}を${hrs0(over * 60)}超過）。${top ? `${top.name}が${p0(top.cutRate)}で${bt.length === 2 ? `、${bt.find(b => b !== top).name}${p0(bt.find(b => b !== top).cutRate)}より高い` : '高い'}` : ''}。`);
  if (fr != null && fr <= 0.97) push(`　原因：${top.name}の実際の客数が店長の予測より${Math.abs((fr - 1) * 100).toFixed(1)}%少なく（客数予測差${fd(fr)}）、計画の労働時間が多めになっている。`);
  if (tr) push(`　新規採用のトレーニング${tr}hを除くと標準比${p0(rateX)}${rateX <= br ? '（予算標準比内。超過はトレーニングによるもの）' : ''}。`);
  const acts = [];
  if (fr != null && fr <= 0.97) acts.push(`予測の見直し：${top.name}の客数予測を直近の実績に合わせて約${Math.round((1 - fr) * 100)}%下げ、計画労働時間も合わせて減らす。`);
  const rem = x.remDays || 0, perDay = rem ? Math.max(0, x.over || over) / rem : null;
  acts.push(`当日の調整：${top ? top.name : ''}は客数が予測を下回ったら、アイドル・ナイトから早上がり${perDay ? `（目安：1日${perDay.toFixed(1)}h）` : ''}。`);
  if (tr && rateX > br) acts.push(`トレーニング：新人の練習は客数の少ない時間帯に寄せ、ピークの人数に数えない計画にする。`);
  acts.push(`目標：${top ? `${top.name}の` : ''}標準比${p0(br)}以下${x.over > 0 && rem ? `（残り${rem}日で${hrs0(x.over * 60)}削減）` : ''}。`);
  acts.forEach((t, i) => push(t.startsWith('目標：') ? `・${t}` : `・対策${'①②③'[i]}：${t}`));
  return L;
}

/* ===== 店舗情報（経営企業名・担当AM・ブロック）。見出しが「[10488] 経営企業名（表示）」のような形でも読む ===== */
function masterHeader(aoa) {
  for (let i = 0; i < Math.min(aoa.length, 10); i++) {
    const r = (aoa[i] || []).map(x => String(x == null ? '' : x));
    if ((r.some(x => x.includes('店舗コード')) || r.some(x => x.trim() === 'CODE')) && r.some(x => x.includes('経営企業名'))) return i;
  }
  return -1;
}
function isMasterSheet(XLSX, ws) { return masterHeader(XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null, sheetRows: 10 })) >= 0; }
function extractMaster(XLSX, ws) {
  const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, raw: false, defval: null });
  const hr = masterHeader(aoa); if (hr < 0) return [];
  const H = aoa[hr].map(x => String(x == null ? '' : x));
  if (H.some(x => x.trim() === 'CODE')) return extractStoreMaster(aoa, hr);
  const col = (inc, exc) => H.findIndex(x => x.includes(inc) && !(exc && exc.test(x)));
  const C = { code: col('店舗コード'), name: col('店舗名', /ふりがな|かな/), kind: col('直営・FC'), company: col('経営企業名'), am: col('担当AM'), block: col('ブロック'), lane: col('特急'), address: col('住所'), status: col('開店状態') };
  const v = (r, k) => C[k] >= 0 && r[C[k]] != null ? String(r[C[k]]).trim() : '';
  const out = [];
  for (let i = hr + 1; i < aoa.length; i++) {
    const r = aoa[i]; if (!r) continue;
    const code = v(r, 'code'); if (!code) continue;
    const company = v(r, 'company');
    out.push({ code, name: v(r, 'name'), kind: v(r, 'kind'), company: company === '0' ? '' : company, am: v(r, 'am'), block: v(r, 'block'), lane: v(r, 'lane'), address: v(r, 'address'), status: v(r, 'status') });
  }
  return out;
}
/**
 * 事業部の店舗マスタ（「20261211_マスタ.xlsx」：CODE・略称・直FC・開店日・M・既／新・AM・ブロック・経営企業名…）
 * isNew＝新店（既／新の列が「新」。空なら開店から18か月以内）。前年比は新店を除いた「既存前年比」も出す
 */
const NEW_MONTHS = 18;
function extractStoreMaster(aoa, hr) {
  const H = aoa[hr].map(x => String(x == null ? '' : x).trim()), col = n => H.indexOf(n);
  const C = { code: col('CODE'), short: col('店舗名(業態名なし)'), abbr: col('略称'), kind: col('直FC'), m: col('M'), am: col('AM'), block: col('ブロック'), company: col('経営企業名'), address: col('住所'), tables: col('卓数'), seats: col('席数'), hWd: H.findIndex(x => /^営業時間[(（]平日/.test(x)), hHd: H.findIndex(x => /^営業時間[(（]土日/.test(x)) };
  let cNew = -1;
  for (let j = Math.max(0, C.m); C.m >= 0 && j < Math.min(H.length, C.m + 4); j++) {
    const vs = aoa.slice(hr + 1, hr + 200).map(r => String((r || [])[j] == null ? '' : r[j]).trim());
    if (vs.some(x => x === '既') && vs.every(x => x === '' || x === '既' || x === '新')) { cNew = j; break; }
  }
  const v = (r, c) => c >= 0 && r[c] != null ? String(r[c]).trim() : '';
  const out = [];
  for (let i = hr + 1; i < aoa.length; i++) {
    const r = aoa[i]; if (!r) continue;
    const code = v(r, C.code).replace(/\.0+$/, '').replace(/,/g, ''); if (!/^\d+$/.test(code) || +code === 0) continue;
    const flag = v(r, cNew), mo = parseFloat(v(r, C.m).replace(/,/g, '')), company = v(r, C.company), kind = v(r, C.kind);
    out.push({ code: String(+code), name: v(r, C.short) || v(r, C.abbr).replace(/^(焼肉)?きんぐ\s*/, ''), kind: kind === '直' ? '直営' : kind, company: company === '0' ? '' : company, am: v(r, C.am), block: v(r, C.block), lane: '', address: v(r, C.address), status: flag ? '営業中' : '',
      isNew: flag === '新' || (flag !== '既' && (isNaN(mo) || mo <= NEW_MONTHS)), months: isNaN(mo) ? null : mo,
      tables: posNum(v(r, C.tables)), seats: posNum(v(r, C.seats)), mset: masterStd(v(r, C.tables), v(r, C.hWd), v(r, C.hHd)) });
  }
  return out;
}
const posNum = t => { const n = parseFloat(String(t || '').replace(/,/g, '')); return n > 0 ? n : null; };
/** 営業時間「11:00 - 23:00」「11:00 - 15:00　17:00 - 23:00」→ { hours: 時間数, lunch: 15時より前に開くか }。読めなければ null */
function parseHours(t) {
  const segs = [...String(t || '').normalize('NFKC').matchAll(/(\d{1,2}):(\d{2})\s*[-~〜～]\s*(\d{1,2}):(\d{2})/g)];
  if (!segs.length) return null;
  let hours = 0, first = null;
  segs.forEach(m => { const a = +m[1] + m[2] / 60; let b = +m[3] + m[4] / 60; if (b <= a) b += 24; hours += b - a; if (first == null || a < first) first = a; });
  return hours > 0 && hours <= 24 ? { hours: Math.round(hours * 2) / 2, lunch: first < 15 } : null;
}
/** 店舗マスタから標準比の店舗設定（卓数・営業時間・ランチ営業）。T8台数・自動案内はマスタにないので入れない */
function masterStd(tables, hWd, hHd) {
  const o = {}, t = posNum(tables), w = parseHours(hWd), h = parseHours(hHd);
  if (t && t < 100) o.tables = t; // 100以上は入力ミスとみなす（席数を入れたものなど）
  if (w) { o.hoursWd = w.hours; o.lunchWd = w.lunch; }
  if (h) { o.hoursHd = h.hours; o.lunchHd = h.lunch; }
  return Object.keys(o).length ? o : null;
}
/** 既存前年比：新店（店舗マスタの「新」）を除いた前年比。x に exYoy・exCustYoy・newN・newNames を付ける */
function setExYoy(x, ss) {
  const nw = ss.filter(s => s.isNew), ex = ss.filter(s => !s.isNew && s.pSales > 0);
  x.newN = nw.length; x.newNames = nw.map(s => String(s.name || '').replace(/^焼肉きんぐ/, ''));
  x.exYoy = nw.length && ex.length ? sum(ex, s => s.sales) / sum(ex, s => s.pSales) : null;
  const ec = ex.filter(s => s.pCust > 0);
  x.exCustYoy = nw.length && ec.length ? sum(ec, s => s.cust) / sum(ec, s => s.pCust) : null;
  x.exN = ex.length;
  return x;
}
/** 前年比の文言：新店があれば「既存前年比98.0%（新店込み105.0%）」、なければ「前年比98.0%」 */
const yoyTxt = (x, k) => { const y = k === 'cust' ? x.custYoy : x.yoy, e = k === 'cust' ? x.exCustYoy : x.exYoy, w = k === 'cust' ? '客数' : '';
  return x.newN && e != null ? `既存${w}前年比${pct(e)}（新店込み${pct(y)}）` : y ? `${w}前年比${pct(y)}` : ''; };
/** シートの種類を判定：summary（売上集計表）／hourly（1時間ごと詳細）／payment（値引・受取内訳） */
function sheetKind(XLSX, ws) {
  const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null, sheetRows: 30 });
  if (headerIndex(aoa, ['値引後売上高', '理論原価率', '原価率理論差']) >= 0) return 'inventory';
  if (headerIndex(aoa, ['従業員コード', '確定出勤', '労働時間']) >= 0) return 'timecard';
  if (headerIndex(aoa, ['従業員コード', '労働時間(W/S)']) >= 0) return 'schedule';
  if (headerIndex(aoa, ['社員番号', '時給'], 30) >= 0) return 'wage';
  if (headerIndex(aoa, ['店舗コード', '営業日', '純売上高(合計)']) >= 0) return 'summary';
  if (headerIndex(aoa, ['店舗コード', '時刻', '売上当年']) >= 0) return 'hourly';
  if (headerIndex(aoa, ['店舗コード', '受取内訳', '金額']) >= 0) return 'payment';
  if (headerIndex(aoa, ['店舗コード', '実施媒体', '配布部数']) >= 0) return 'flyerOrder';
  if (headerIndex(aoa, ['店舗コード', 'メニュー名', '予定原価', '販売数']) >= 0) return 'menu';
  if (headerIndex(aoa, ['店舗コード', 'メニュー名', '予定原価', '営業日別販売数']) >= 0) return 'menuDaily';
  if (headerIndex(aoa, ['店舗コード', '品目名', '実使用量(金額)', '理論使用量(金額)']) >= 0) return 'usage';
  return null;
}
/**
 * チラシの発注資料（「11008_2329_焼肉きんぐ犬山店_ポスティング.csv」：店舗コード・連名店舗コード1〜・実施媒体・新聞社・企画名・折込日・住所名・配布部数・クーポン）
 * 住所ごとの行を、店・媒体・折込日ごとにまとめる：{ code, name, media, paper, plan, date, count, areas, joint: [{code, name}], coupon }
 */
/** 配列の最大・最小（行が多いと Math.max(...) は「Maximum call stack size exceeded」になるので1つずつ見る）。空なら -Infinity／Infinity */
function maxOf(a) { let m = -Infinity; for (const v of a) if (v > m) m = v; return m; }
function minOf(a) { let m = Infinity; for (const v of a) if (v < m) m = v; return m; }
function extractFlyerOrder(XLSX, ws) {
  const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null });
  const hr = headerIndex(aoa, ['店舗コード', '実施媒体', '配布部数']); const H = aoa[hr].map(v => String(v == null ? '' : v).trim());
  const c = n => H.indexOf(n), jc = H.map((h, i) => /^連名店舗コード\d*$/.test(h) ? i : -1).filter(i => i >= 0);
  const C = { code: c('店舗コード'), name: c('店舗名'), media: c('実施媒体'), paper: c('新聞社'), plan: c('企画名'), date: c('折込日'), count: c('配布部数'), coupon: c('クーポン') };
  const g = {}, sv = (r, i) => i >= 0 && r[i] != null ? String(r[i]).trim() : '';
  for (let i = hr + 1; i < aoa.length; i++) {
    const r = aoa[i]; if (!r || r[C.code] == null || String(r[C.code]).trim() === '') continue;
    const code = String(r[C.code]).trim(), date = toDate(r[C.date]), n = num(r[C.count]); if (!date || !(n > 0)) continue;
    const media = sv(r, C.media) || 'チラシ', paper = sv(r, C.paper).replace(/^-$/, ''), plan = sv(r, C.plan), k = [code, media, paper, plan, +date].join('|');
    const x = g[k] || (g[k] = { code, name: sv(r, C.name), media, paper, plan, date, count: 0, areas: 0, joint: [], coupon: sv(r, C.coupon).replace(/^-$/, '') });
    x.count += n; x.areas++;
    jc.forEach(j => { const jcode = sv(r, j); if (jcode && !x.joint.some(y => y.code === jcode)) x.joint.push({ code: jcode, name: sv(r, j + 1) }); });
  }
  return Object.values(g).sort((a, b) => a.date - b.date || a.code.localeCompare(b.code));
}
/** 発注資料の行から、出来事表に書く文（「12/11 ポスティング 16,320部」） */
function flyerOrderText(rows) {
  return rows.map(r => `${r.date.getMonth() + 1}/${r.date.getDate()} ${r.media}${r.paper ? `（${r.paper}）` : ''} ${Math.round(r.count).toLocaleString('ja-JP')}部${r.joint.length ? `（連名：${r.joint.map(j => j.name || j.code).join('・')}）` : ''}`).join('、');
}
function extractHourly(XLSX, ws) {
  const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null });
  const hr = headerIndex(aoa, ['店舗コード', '時刻', '売上当年']); const H = aoa[hr];
  const c = n => H.indexOf(n);
  const C = { code: c('店舗コード'), date: c('営業指定開始日') >= 0 ? c('営業指定開始日') : c('営業日'), hour: c('時刻'), sales: c('売上当年'), disc: c('値引額'), cust: c('客数当年'), labor: c('労働時間') };
  const out = [];
  for (let i = hr + 1; i < aoa.length; i++) {
    const r = aoa[i]; if (!r || r[C.code] == null) continue;
    const date = toDate(r[C.date]); if (!date) continue;
    let h = num(r[C.hour]); if (h === 0) h = 24;
    out.push({ code: String(r[C.code]).trim(), date, hour: h, sales: num(r[C.sales]), disc: C.disc >= 0 ? num(r[C.disc]) : 0, cust: C.cust >= 0 ? num(r[C.cust]) : 0, labor: C.labor >= 0 ? num(r[C.labor]) : 0 });
  }
  return out;
}
/* ===== 原価管理表（店舗ごとのシート：棚卸・原価率理論差・13か月推移） ===== */
function isInventorySheet(XLSX, ws) {
  const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null, sheetRows: 10 });
  return headerIndex(aoa, ['値引後売上高', '理論原価率', '原価率理論差']) >= 0;
}
function extractInventory(XLSX, ws) {
  const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null });
  const hr = headerIndex(aoa, ['値引後売上高', '理論原価率', '原価率理論差']); if (hr < 0) return null;
  const H = aoa[hr].map(h => String(h || '').replace(/\s/g, '')), V = aoa[hr + 1] || [];
  const g = k => { const i = H.indexOf(k); return i >= 0 && typeof V[i] === 'number' ? V[i] : null; };
  if (g('値引後売上高') == null || !g('値引後売上高')) return null; // 空のテンプレート
  const label = k => aoa.find(r => r && r.some(v => String(v || '').trim() === k));
  const storeRow = label('店舗：'), monthRow = label('年月：');
  const valAfter = (row, k) => { if (!row) return null; const i = row.findIndex(v => String(v || '').trim() === k); return row.slice(i + 1).find(v => v != null && v !== ''); };
  const storeTxt = String(valAfter(storeRow, '店舗：') || '');
  const m = storeTxt.match(/^\s*0*(\d+)\s*(.*)$/);
  const month = toDate(valAfter(monthRow, '年月：'));
  // 大分類別の仕入・原価（「食材費」ブロック）
  const cats = [];
  const fi = aoa.findIndex(r => r && r.some(v => String(v || '').trim() === '食材費'));
  if (fi >= 0) {
    const names = aoa[fi + 1] || [];
    const rowOf = k => aoa.slice(fi + 1, fi + 8).find(r => r && r.some(v => String(v || '').trim() === k));
    const buyR = rowOf('仕入金額'), costR = rowOf('原価金額');
    names.forEach((n, j) => { if (n && typeof n === 'string' && !/^(食材費|仕入金額)$/.test(n)) { const b = buyR ? num(buyR[j]) : 0, c = costR ? num(costR[j]) : 0; if (b || c) cats.push({ cat: n.trim(), buy: b, cost: c }); } });
  }
  // 13か月の推移（「原価推移」ブロック）
  const trend = [];
  const ti = aoa.findIndex(r => r && r.some(v => String(v || '').trim() === '原価推移'));
  if (ti >= 0) {
    const months = aoa[ti + 1] || [];
    const rowOf = k => aoa.slice(ti + 1, ti + 9).find(r => r && r.some(v => String(v || '').trim() === k));
    const rT = rowOf('理論原価率'), rP = rowOf('値引前原価率'), rL = rowOf('値引前ロス率'), rG = rowOf('ロス込原価率理論差'), rI = rowOf('棚卸高');
    months.forEach((mv, j) => { const d = toDate(mv); if (d && rT && typeof rT[j] === 'number') trend.push({ date: d, theory: rT[j], pre: rP ? rP[j] : null, loss: rL ? rL[j] : null, gapExLoss: rG ? rG[j] : null, inv: rI ? rI[j] : null }); });
  }
  return {
    code: m ? m[1] : storeTxt.trim(), store: m ? m[2].replace(/^焼肉きんぐ/, '').trim() : '', date: month ? new Date(month.getFullYear(), month.getMonth() + 1, 0) : null,
    sales: g('値引後売上高'), preSales: g('値引前売上高'), open: g('前月棚卸高'), buy: g('当月仕入高'), close: g('当月棚卸高'), cost: g('原価'),
    realRate: g('実質原価率'), preRate: g('値引前原価率'), loss: g('ロス金額'), lossPre: g('値引前ロス率'), theory: g('理論原価率'),
    gap: g('原価率理論差'), gapAmt: g('原価理論差'), gapExLoss: g('ロス込原価率理論差'), lend: g('貸出食材費'), borrow: g('借入食材費'), cats, trend,
  };
}

/* ===== 損益（部門別推移表）：店舗ごとのシート。期の各月の「前年実績・予算・実績」 ===== */
const PL_ITEMS = { preSales: '値引前売上高', disc: '値引額', sales: '値引後売上高', cust: '来客数', cost: '売上原価', labor: '人件費計', staff: '社員人件費', wage: 'パートナー等給与', profit: '営業利益' };
const plTxt = v => String(v == null ? '' : v).trim();
/** "1,234" "△31.25" "44.2%" "-" → 数値（"-" は 0） */
function plNum(v) {
  if (typeof v === 'number') return v;
  let t = plTxt(v).replace(/,/g, ''); if (!t || t === '-' || t === '－') return 0;
  let neg = false; if (/^[△▲]/.test(t)) { neg = true; t = t.slice(1); }
  let x = parseFloat(t); if (isNaN(x)) return 0; if (/%$/.test(t)) x /= 100;
  return neg ? -x : x;
}
/**
 * シートの範囲（!ref）を中身から作り直す。会計システムから出したxlsxは、範囲の記録が「A1:A95」のように
 * A列だけになっていることがあり、そのままだとB列以降が読めないため
 */
function fixRefs(XLSX, wb) {
  wb.SheetNames.forEach(n => { const ws = wb.Sheets[n]; if (!ws) return;
    let R = -1, C = -1;
    const D = Array.isArray(ws['!data']) ? ws['!data'] : Array.isArray(ws) ? ws : null; // 密な形式（版により !data か、シートそのものが配列）
    if (D) D.forEach((row, r) => { if (!row) return; for (let c = row.length - 1; c >= 0; c--) if (row[c]) { R = Math.max(R, r); C = Math.max(C, c); break; } });
    else Object.keys(ws).forEach(k => { if (k[0] === '!') return; const a = XLSX.utils.decode_cell(k); if (a.r > R) R = a.r; if (a.c > C) C = a.c; });
    if (R < 0) return;
    const cur = ws['!ref'] ? XLSX.utils.decode_range(ws['!ref']) : null;
    if (!cur || cur.e.r < R || cur.e.c < C) ws['!ref'] = XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: Math.max(R, cur ? cur.e.r : 0), c: Math.max(C, cur ? cur.e.c : 0) } });
  });
  return wb;
}
function isPLSheet(XLSX, ws) {
  const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null, sheetRows: 8 });
  return aoa.some(r => r && r.some(v => plTxt(v) === '部門別推移表')) && aoa.some(r => r && r.some(v => plTxt(v) === '科目'));
}
function extractPL(XLSX, ws, sheetName) {
  const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null });
  const find = re => { for (const r of aoa.slice(0, 8)) for (const v of (r || [])) { const m = plTxt(v).match(re); if (m) return m; } return null; };
  const dm = find(/部門\s*[:：]\s*\[\s*0*(\d+)\s*\]\s*(.*)$/); if (!dm) return null;
  const om = find(/出力日\s*[:：]\s*(\d{4})\/(\d{1,2})\/(\d{1,2})/), pm = find(/第\s*(\d+)\s*期/);
  const hr = aoa.findIndex(r => r && r.some(v => plTxt(v) === '科目')); if (hr < 1) return null;
  const P = aoa[hr - 1] || [], H = aoa[hr], lc = H.findIndex(v => plTxt(v) === '科目');
  const rowOf = {}, items = []; aoa.slice(hr + 1).forEach(r => { if (!r) return; const raw = String(r[lc] == null ? '' : r[lc]), k = plTxt(raw); if (k && rowOf[k] == null) { rowOf[k] = r; items.push({ n: k, lv: Math.min(3, Math.floor((raw.match(/^[ 　]*/)[0].length) / 3)) }); } });
  const arr = col => col == null ? null : items.map(it => plNum(rowOf[it.n][col])); // 全科目（アプリの損益タブ用）
  const blocks = [];
  P.forEach((v, j) => {
    const m = plTxt(v).match(/^(\d{1,2})月$/); if (!m) return;
    // 列の並びは見出しの名前で探す（「予算・実績・前年実績」の順でも「前年実績・予算・実績」の順でもよい）。
    // まだ締まっていない月は「実績」の代わりに「見通し」がある。月の範囲は次の月の見出しまで
    let stop = j + 1; while (stop < Math.max(H.length, P.length) && !plTxt(P[stop])) stop++;
    const off = {}; for (let c = j; c < stop; c++) { const h = plTxt(H[c]); if (h === '前年実績' || h === '予算' || h === '実績' || h === '見通し') if (off[h] == null) off[h] = c; }
    if (off['予算'] == null || (off['実績'] == null && off['見通し'] == null)) return;
    const val = col => { const o = {}; for (const [k, lab] of Object.entries(PL_ITEMS)) o[k] = col == null || !rowOf[lab] ? null : plNum(rowOf[lab][col]); return o; };
    // 「見通し」がある月：実績が0でなく見通しと違えば締まった月（実績を使う）。実績が見通しと同じ（または0）ならまだ見通し
    const A = off['実績'] != null ? val(off['実績']) : null, F = off['見通し'] != null ? val(off['見通し']) : null;
    const closed = A && A.sales && (!F || Math.abs(A.sales - (F.sales || 0)) >= 1);
    blocks.push({ mo: +m[1], prev: val(off['前年実績']), budget: val(off['予算']), act: closed ? A : { sales: 0 }, fore: off['見通し'] != null ? val(off['見通し']) : null,
      all: { b: arr(off['予算']), p: arr(off['前年実績']), a: closed ? arr(off['実績']) : null, f: arr(off['見通し']) } });
  });
  if (!blocks.length) return null;
  // 年：実績のある最後の月を、出力日から決める（出力日が月の後なので、その月以前のいちばん近い年）
  let li = -1; blocks.forEach((b, i) => { if (b.act.sales) li = i; });
  const now = om ? new Date(+om[1], +om[2] - 1, +om[3]) : new Date();
  const base = li >= 0 ? li : 0, bm = blocks[base].mo, by = bm <= now.getMonth() + 1 ? now.getFullYear() : now.getFullYear() - 1;
  const months = {};
  blocks.forEach((b, i) => {
    const d = new Date(by, bm - 1 + (i - base), 1), key = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}`;
    if (d.getMonth() + 1 !== b.mo) return; // 月の並びが想定外
    months[key] = { prev: b.prev, budget: b.budget, act: b.act.sales ? b.act : null, fore: b.fore && b.fore.sales ? b.fore : null, all: b.all };
  });
  const keys = Object.keys(months).filter(k => months[k].act).sort();
  return { code: dm[1], name: plTxt(sheetName) && !/^(推移表|部門別推移表|sheet\d*)$/i.test(plTxt(sheetName)) ? plTxt(sheetName) : dm[2].replace(/^焼肉きんぐ|店$/g, ''), period: pm ? +pm[1] : null, lastAct: keys.length ? keys[keys.length - 1] : '', months, items };
}
/* ===== エリア損益（各店の部門別推移表を1つのExcelにまとめる） ===== */
// 足し算できない行（率・単価）は、合計した金額から計算し直す：[分子の科目, 分母の科目, 小数の桁（null＝整数）]
const PL_RATIO_ROWS = { '客単価': ['値引後売上高', '来客数', 0], '値引率': ['値引額', '値引後売上高', 3], '値引前原価率': ['売上原価', '値引前売上高', 3], 'ペイライン（社員時給）': ['社員人件費', '総時間', 1] };
const plRatioDef = name => PL_RATIO_ROWS[name] || ((m => m ? ['売上高（' + m[1] + '）', '来客数（' + m[1] + '）', 0] : null)(name.match(/^客単価（(.+)）$/)));
/** 1店のシートを {ym見出し, 列見出し, 何番目か} と科目で引ける形にする */
function plGrid(XLSX, ws) {
  const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null });
  const hr = aoa.findIndex(r => r && r.some(v => plTxt(v) === '科目')); if (hr < 1) return null;
  const P = aoa[hr - 1] || [], H = aoa[hr] || [], lc = H.findIndex(v => plTxt(v) === '科目');
  const cols = []; let blk = '', seen = {};
  for (let c = lc + 1; c < Math.max(P.length, H.length); c++) { const p = plTxt(P[c]); if (p) { blk = p; seen = {}; } const h = plTxt(H[c]); if (!h || !blk) continue; seen[h] = (seen[h] || 0) + 1; cols.push({ c, blk, h, n: seen[h], key: blk + '|' + h + '|' + seen[h] }); }
  const rows = {}; aoa.slice(hr + 1).forEach((r, i) => { const k = r ? plTxt(r[lc]) : ''; if (k && rows[k] == null) rows[k] = hr + 1 + i; });
  return { aoa, hr, lc, cols, rows };
}
const PL_AMT = ['予算', '実績', '前年実績', '見通し'];
/**
 * 各店のシート（items：[{name, code, ws}]）から、エリア合計のシートを作る。
 * 金額の列は足し算、構成比は合計した金額÷売上高（時間の行は総時間）、〇〇比は合計どうしの割り算、率・単価の行は合計した金額から計算し直す。
 */
function buildAreaPL(XLSX, items, label) {
  const G = items.map(x => ({ ...x, g: plGrid(XLSX, x.ws) })).filter(x => x.g);
  if (!G.length) return null;
  const T = G[0].g, out = T.aoa.slice(0, T.hr + 1).map(r => (r || []).slice());
  out.forEach(r => r.forEach((v, j) => { if (/^部門\s*[:：]/.test(plTxt(v))) r[j] = `部門: エリア合計（${label ? label + '・' : ''}${G.length}店：${G.map(x => x.name).join('・')}）`; }));
  const num = v => typeof v === 'number' && isFinite(v) ? v : (typeof v === 'string' && /^[-\d,.△▲]+$/.test(v.trim()) && v.trim() !== '-' ? plNum(v) : null);
  const names = T.aoa.slice(T.hr + 1).map(r => r ? plTxt(r[T.lc]) : '');
  const amtCols = T.cols.filter(x => PL_AMT.includes(x.h));
  // 金額：科目×列（同じ見出しの列は店ごとに見出しで探す）
  const val = {}; // name -> key -> number|null
  names.forEach(nm => { if (!nm) return; val[nm] = {};
    amtCols.forEach(col => { let s = null; G.forEach(x => { const ri = x.g.rows[nm]; if (ri == null) return; const cc = x.g.cols.find(y => y.key === col.key); if (!cc) return; const v = num(x.g.aoa[ri][cc.c]); if (v != null) s = (s || 0) + v; }); val[nm][col.key] = s; }); });
  // 率・単価の行は計算し直す
  names.forEach(nm => { const d = nm && plRatioDef(nm); if (!d || !val[d[0]] || !val[d[1]]) return;
    amtCols.forEach(col => { const a = val[d[0]][col.key], b = val[d[1]][col.key]; val[nm][col.key] = a != null && b ? (d[2] ? Math.round(a / b * Math.pow(10, d[2])) / Math.pow(10, d[2]) : Math.round(a / b)) : (a == null && b == null ? null : 0); }); });
  // 構成比の基準：直前の「売上高」か「総時間」の行
  const baseOf = {}; let base = null; names.forEach(nm => { if (nm === '売上高' || nm === '総時間') base = nm; if (nm) baseOf[nm] = base; });
  const r3 = v => Math.round(v * 1000) / 1000;
  T.aoa.slice(T.hr + 1).forEach((src, i) => {
    const row = (src || []).slice(0, T.lc + 1), nm = names[i]; out.push(row);
    if (!nm) return;
    T.cols.forEach(col => {
      const blkCols = T.cols.filter(y => y.blk === col.blk), tv = src ? src[col.c] : null;
      let v = null;
      if (PL_AMT.includes(col.h)) v = val[nm][col.key];
      else if (col.h === '構成比') {
        const left = blkCols.filter(y => y.c < col.c && PL_AMT.includes(y.h)).pop(), b = baseOf[nm];
        if (plTxt(tv) === '-' || !left || !b || plRatioDef(nm)) v = tv == null ? null : '-';
        else { const a = val[nm][left.key], d = val[b][left.key]; v = a != null && d ? r3(a / d) : 0; }
      } else if (/比$/.test(col.h)) {
        const h = col.h.replace(/比$/, ''), m = h.match(/^(.+)-(.+)$/);
        const first = lab => blkCols.find(y => y.h === lab);
        const nCol = m ? first(m[1]) : blkCols.filter(y => y.c < col.c && y.h === '実績').pop() || blkCols.find(y => PL_AMT.includes(y.h)), dCol = m ? first(m[2]) : first(h);
        const a = nCol ? val[nm][nCol.key] : null, d = dCol ? val[nm][dCol.key] : null;
        v = a != null && d ? r3(a / d) || 0 : (tv == null ? null : '-');
      } else v = tv;
      row[col.c] = v;
    });
  });
  const ws = XLSX.utils.aoa_to_sheet(out);
  // 表示形式：金額は桁区切り、率・比は％
  const pctRow = nm => nm && (/率$/.test(nm) && plRatioDef(nm));
  out.forEach((r, ri) => { if (ri <= T.hr) return; const nm = names[ri - T.hr - 1];
    T.cols.forEach(col => { const a = XLSX.utils.encode_cell({ r: ri, c: col.c }), cell = ws[a]; if (!cell || cell.t !== 'n') return;
      cell.z = col.h === '構成比' || /比$/.test(col.h) || pctRow(nm) ? '0.0%' : Number.isInteger(cell.v) ? '#,##0' : '#,##0.0'; }); });
  if (G[0].ws['!cols']) ws['!cols'] = G[0].ws['!cols'];
  if (G[0].ws['!merges']) ws['!merges'] = G[0].ws['!merges'].filter(m => m.s.r <= T.hr);
  return ws;
}
/* ===== 損益タブ：店舗またはエリア合計の損益（単月・累計） ===== */
/** 科目の良し悪しの向き：1＝多いほど良い（売上・利益）、-1＝少ないほど良い（費用）、0＝どちらでもない（棚卸・時間・人数） */
function plDir(n) {
  if (/棚卸|総時間|所定労働|応援時間|社員数|ペイライン|当期製品製造原価/.test(n)) return 0;
  if (/売上高|来客数|客単価|利益|営業外収益/.test(n) && !/戻り/.test(n)) return 1;
  if (/原価|値引|仕入|経費|人件費|給与|福利|教育|採用|消耗品|水道光熱|外注|旅費|通信|交際|寄付|衛生|償却|賃借|家賃|リース|保険|修繕|燃料|租税|運賃|包装|研究|販売促進|手数料|会費|図書|雑費|引当|貸倒|のれん|営業外費用|残業/.test(n)) return -1;
  return 1;
}
const PL_MAIN = ['値引前売上高', '値引額', '値引後売上高', '来客数', '客単価', '値引率', '値引前原価率', '売上原価', '売上総利益', '経費合計', '人件費計', '社員人件費', 'パートナー等給与', '消耗品費計', '水道光熱費計', 'その他経費計', '地代家賃', '減価償却費', '修繕費', '販売促進費', '営業利益', '経常利益', '総時間', '残業時間'];
/**
 * 損益の表のデータ。pls：店舗の損益（extractPL）、codes：対象店（複数ならエリア合計）、ym：月（'2026-11'）、cum：期首からの累計
 * 返す：{ items:[{n,lv}], B, A, P（科目→金額）, fore（見通しを使った店があるか）, closedN, n, months:[ym…], baseOf }
 */
function plView(pls, codes, ym, cum) {
  const use = pls.filter(p => codes.includes(p.code) && p.items && p.months[ym] && p.months[ym].all);
  if (!use.length) return null;
  const items = []; const seen = new Set(); [...use].sort((a, b) => b.items.length - a.items.length).forEach(p => p.items.forEach(it => { if (!seen.has(it.n)) { seen.add(it.n); items.push(it); } }));
  const months = Object.keys(use[0].months).sort(), ks = cum ? months.filter(k => k <= ym) : [ym];
  const B = {}, A = {}, P = {}, add = (T, n, v) => { if (v == null) return; T[n] = (T[n] || 0) + v; };
  let fore = false, closedN = 0; const missing = [];
  use.forEach(p => { let allClosed = true;
    // 実績も見通しもない月がある店は、予算・前年も含めて合計に入れない（比べられないため）
    if (ks.some(k => { const m = p.months[k]; return !m || !m.all || !(m.all.a || m.all.f); })) { missing.push(p.name); return; }
    ks.forEach(k => { const m = p.months[k]; if (!m || !m.all) return; const al = m.all, a = al.a || al.f; if (!al.a) allClosed = false; if (!al.a && al.f) fore = true;
      p.items.forEach((it, i) => { add(B, it.n, al.b && al.b[i]); add(P, it.n, al.p && al.p[i]); if (a) add(A, it.n, a[i]); }); });
    if (allClosed) closedN++; });
  // 率・単価の行は合計した金額から計算し直す
  [B, A, P].forEach(T => items.forEach(it => { const d = plRatioDef(it.n); if (!d) return; const a = T[d[0]], b = T[d[1]]; T[it.n] = a != null && b ? a / b : null; }));
  const baseOf = {}; let base = null; items.forEach(it => { if (it.n === '売上高' || it.n === '総時間') base = it.n; baseOf[it.n] = plRatioDef(it.n) || it.n === base ? null : base; });
  if (missing.length === use.length) return null;
  return { items, B, A, P, fore, closedN, n: use.length - missing.length, missing, months, ks, baseOf };
}
/* ===== 元帳（全店の勘定科目ごとの明細。1ファイル＝1か月） ===== */
function isLedgerSheet(XLSX, ws) {
  const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null, sheetRows: 5 });
  return headerIndex(aoa, ['部門コード', '勘定科目名', '借方金額', '貸方金額'], 5) >= 0;
}
/**
 * 元帳：{ ym, stores:{code:name}, accs:{code:name}, v:[取引先], rows:[[店コード, 科目コード, 日(YYYYMMDD), 取引先の番号, 摘要, 金額(借方−貸方), 備考]] }
 * 取引先名の後ろの番号（「㈱○○　27488」）は除く
 */
/** 同じ月の元帳が複数ファイル（業態別など）のとき1つにまとめる。list＝[{ym, stores, accs, v, rows}]。取引先の番号は付け直す */
function mergeLedgers(list) {
  if (list.length === 1) return list[0];
  const out = { ym: list[0].ym, stores: {}, accs: {}, v: [], rows: [] }, vi = new Map();
  list.forEach(L => { Object.assign(out.stores, L.stores); Object.assign(out.accs, L.accs);
    const map = L.v.map(n => { if (!vi.has(n)) { vi.set(n, out.v.length); out.v.push(n); } return vi.get(n); });
    L.rows.forEach(r => out.rows.push(r[3] == null || r[3] < 0 ? r : [r[0], r[1], r[2], map[r[3]], r[4], r[5], r[6]])); });
  return out;
}
function extractLedger(XLSX, ws) {
  const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null });
  const hr = headerIndex(aoa, ['部門コード', '勘定科目名', '借方金額', '貸方金額'], 5); if (hr < 0) return null;
  const H = aoa[hr].map(v => String(v == null ? '' : v).trim()), c = n => H.indexOf(n);
  const C = { code: c('部門コード'), store: c('部門名'), acc: c('勘定科目コード'), accN: c('勘定科目名'), date: c('取引年月日'), vend: c('取引先名'), memo: c('摘要'), dr: c('借方金額'), cr: c('貸方金額'), note: c('備考') };
  const t = v => String(v == null ? '' : v).trim(), stores = {}, accs = {}, vIdx = {}, v = [], rows = [], ymc = {};
  for (let i = hr + 1; i < aoa.length; i++) {
    const r = aoa[i]; if (!r || r[C.code] == null || r[C.code] === '') continue;
    const code = t(r[C.code]).replace(/^0+(?=\d)/, ''), ac = t(r[C.acc]) || t(r[C.accN]);
    if (!stores[code]) stores[code] = t(r[C.store]).replace(/^焼肉[\s　]*/, '').replace(/店$/, '');
    if (!accs[ac]) accs[ac] = t(r[C.accN]);
    let d = r[C.date]; d = d instanceof Date ? d.getFullYear() * 10000 + (d.getMonth() + 1) * 100 + d.getDate() : parseInt(t(d).replace(/[\/-]/g, ''), 10) || 0;
    if (d) { const k = Math.floor(d / 100); ymc[k] = (ymc[k] || 0) + 1; }
    const nk = x => x.normalize('NFKC'); // 半角カナ（ｼﾝﾌﾟﾛﾒﾝﾃ㈱）を読みやすく（シンプロメンテ(株)）
    const vn = nk(t(r[C.vend])).replace(/[\s　]+\d+$/, '');
    let vi = vIdx[vn]; if (vi == null) { vi = vIdx[vn] = v.length; v.push(vn); }
    const amt = plNum(r[C.dr]) - plNum(r[C.cr]);
    rows.push([code, ac, d, vi, nk(t(r[C.memo])), amt, C.note >= 0 ? nk(t(r[C.note])) : '']);
  }
  const top = Object.entries(ymc).sort((a, b) => b[1] - a[1])[0];
  if (!top || !rows.length) return null;
  const ym = `${String(top[0]).slice(0, 4)}-${String(top[0]).slice(4, 6)}`;
  return { ym, stores, accs, v, rows };
}
/** シート名（31文字まで・使えない記号を除く・重ならない） */
/**
 * エリア損益のExcel（読みやすい版）。ExcelJS で作る（色・太字・固定・列幅を付けられるため）。
 * 先頭に「サマリー」（単月・累計の予算差・前年差）、「店舗比較」、「月別推移」、「全科目」、続けて元の形式の「エリア合計（推移表）」と各店のシート。
 * o = { pls（extractPL の結果）, ym（'2026-11'）, label, area（buildAreaPL のシート。なくてもよい）, raws: [{ name, ws }]（SheetJS のシート）}
 */
function buildPLBook(ExcelJS, XLSX, o) {
  const pls = [...o.pls].filter(p => p.items).sort((a, b) => a.code.localeCompare(b.code)), codes = pls.map(p => p.code), ym = o.ym;
  const wb = new ExcelJS.Workbook(); wb.creator = '予算差異アナライザー';
  const one = plView(pls, codes, ym, false), cum = plView(pls, codes, ym, true);
  if (!one || !cum) return null;
  const per = pls.find(p => p.period), mTxt = k => `${Number(k.slice(5, 7))}月`, ymTxt = k => `${k.slice(0, 4)}年${Number(k.slice(5, 7))}月`;
  const C = { head: 'FF1F3A5F', headTx: 'FFFFFFFF', sub: 'FFE8EEF6', bold: 'FFF3F4F6', good: 'FF1D4ED8', bad: 'FFC0262D', line: 'FFD0D5DD', mute: 'FF6B7280' };
  const fill = c => ({ type: 'pattern', pattern: 'solid', fgColor: { argb: c } });
  const thin = { style: 'thin', color: { argb: C.line } }, box = { top: thin, left: thin, bottom: thin, right: thin };
  const isRate = n => /率/.test(n) && !!plRatioDef(n), isTime = n => /時間|ペイライン/.test(n);
  const BOLD = /^(値引後売上高|売上高|売上総利益|経費合計|人件費計|営業利益|経常利益)$/;
  const F = { amt: '#,##0;▲#,##0;0', rate: '0.0%', time: '#,##0.0', dAmt: '+#,##0;▲#,##0;0', dTime: '+#,##0.0;▲#,##0.0;0', dPt: '+0.0"pt";▲0.0"pt";0.0"pt"', ratio: '0.0%' };
  const fmtOf = n => isRate(n) ? F.rate : isTime(n) ? F.time : F.amt;
  const color = (n, d) => { const dir = plDir(n); if (!dir || d == null || !isFinite(d) || Math.abs(d) < 1e-9) return null; return d * dir > 0 ? C.good : C.bad; };
  const set = (cell, v, fmt, col) => { cell.value = v == null || (typeof v === 'number' && !isFinite(v)) ? null : v; if (fmt) cell.numFmt = fmt; if (col) cell.font = { ...(cell.font || {}), color: { argb: col } }; };
  const title = (ws, t, sub, cols) => {
    ws.getCell(1, 1).value = t; ws.getCell(1, 1).font = { bold: true, size: 14 };
    (Array.isArray(sub) ? sub : [sub]).filter(Boolean).forEach((x, i) => { const c = ws.getCell(2 + i, 1); c.value = x; c.font = { size: 9, color: { argb: C.mute } }; });
  };
  const headRow = (ws, r, from, labels, opt) => labels.forEach((t, i) => { const c = ws.getCell(r, from + i); c.value = t; c.font = { bold: true, color: { argb: (opt && opt.light) ? 'FF111827' : C.headTx } }; c.fill = fill((opt && opt.light) ? C.sub : C.head); c.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true }; c.border = box; });
  const label = o.label || 'エリア', nTxt = V => `${V.n}店合計${V.missing.length ? `（${V.missing.join('・')}は実績・見通しがないため除く）` : ''}`;
  const foreTxt = V => V.fore ? '締まっていない月・店は見通しで合算。' : '';
  const legend = '差の色：青＝予算・前年より良い、赤＝悪い（売上・利益は多いほど良い、費用は少ないほど良い）。構成比＝値引後売上高に対する割合（時間の行は総時間に対する割合）。';
  // ---------- 1. サマリー ----------
  const block = (V, n) => { const a = V.A[n], b = V.B[n], p = V.P[n], base = V.baseOf[n], rr = isRate(n);
    const dB = a != null && b != null ? a - b : null, dP = a != null && p != null ? a - p : null;
    return { b, a, cr: base && V.A[base] ? (a || 0) / V.A[base] : null, dB, rB: !rr && a != null && b ? a / b : null, p, dP, rP: !rr && a != null && p ? a / p : null }; };
  const writeBlock = (ws, r, c0, n, x) => {
    const dFmt = isRate(n) ? F.dPt : isTime(n) ? F.dTime : F.dAmt, dv = d => d == null ? null : isRate(n) ? d * 100 : d;
    set(ws.getCell(r, c0), x.b, fmtOf(n)); set(ws.getCell(r, c0 + 1), x.a, fmtOf(n)); set(ws.getCell(r, c0 + 2), x.cr, F.ratio, C.mute);
    set(ws.getCell(r, c0 + 3), dv(x.dB), dFmt, color(n, x.dB)); set(ws.getCell(r, c0 + 4), x.rB, F.ratio, color(n, x.dB));
    set(ws.getCell(r, c0 + 5), x.p, fmtOf(n)); set(ws.getCell(r, c0 + 6), dv(x.dP), dFmt, color(n, x.dP)); set(ws.getCell(r, c0 + 7), x.rP, F.ratio, color(n, x.dP)); };
  const COLS = ['予算', one.fore || cum.fore ? '実績／見通し' : '実績', '構成比', '予算差', '予算比', '前年実績', '前年差', '前年比'];
  const plSheet = (name, items, sub) => {
    const ws = wb.addWorksheet(name, { views: [{ state: 'frozen', xSplit: 1, ySplit: 6, showGridLines: false }], properties: { tabColor: { argb: C.head } } });
    title(ws, `${label}　損益${name === 'サマリー' ? 'サマリー' : '（全科目）'}${per ? `　第${per.period}期` : ''}`, sub);
    headRow(ws, 5, 1, ['']); ws.mergeCells(5, 2, 5, 9); headRow(ws, 5, 2, [`${ymTxt(ym)}（単月）`]); ws.mergeCells(5, 11, 5, 18); headRow(ws, 5, 11, [`${cum.ks.length > 1 ? `${mTxt(cum.ks[0])}〜${mTxt(ym)}` : mTxt(ym)} 累計`]);
    headRow(ws, 6, 1, ['科目']); headRow(ws, 6, 2, COLS, { light: true }); headRow(ws, 6, 11, COLS, { light: true });
    items.forEach((it, i) => { const r = 7 + i, n = it.n, c = ws.getCell(r, 1);
      c.value = n; c.alignment = { indent: Math.min(it.lv || 0, 4) };
      writeBlock(ws, r, 2, n, block(one, n)); writeBlock(ws, r, 11, n, block(cum, n));
      const row = ws.getRow(r); row.height = 16;
      for (let k = 1; k <= 18; k++) { if (k === 10) continue; const x = ws.getCell(r, k); x.border = { bottom: thin }; if (BOLD.test(n)) { x.font = { ...(x.font || {}), bold: true }; x.fill = fill(C.bold); } } });
    const W = [13, 13, 8, 12, 9, 13, 12, 9]; ws.getColumn(1).width = 24; ws.getColumn(10).width = 2; W.forEach((w, i) => { ws.getColumn(2 + i).width = w; ws.getColumn(11 + i).width = w; });
    ws.pageSetup = { orientation: 'landscape', paperSize: 9, fitToPage: true, fitToWidth: 1, fitToHeight: 0 };
    ws.pageSetup.printTitlesRow = '5:6';
    return ws; };
  const subs = [`${nTxt(cum)}。${foreTxt(cum)}損益の実績は${ymTxt(pls.reduce((m, p) => p.lastAct > m ? p.lastAct : m, ''))}まで。`, legend];
  const mainItems = one.items.filter(it => PL_MAIN.includes(it.n)).map(it => ({ n: it.n, lv: 0 }));
  plSheet('サマリー', mainItems, subs);
  // ---------- 2. 店舗比較 ----------
  {
    const ws = wb.addWorksheet('店舗比較', { views: [{ state: 'frozen', xSplit: 1, ySplit: 5, showGridLines: false }] });
    title(ws, `${label}　店舗比較${per ? `　第${per.period}期` : ''}`, [`上：${ymTxt(ym)}（単月）、下：${cum.ks.length > 1 ? `${mTxt(cum.ks[0])}〜${mTxt(ym)}` : mTxt(ym)} 累計。率は値引後売上高に対する割合、予算差は率の差（pt）。`, legend]);
    const H = ['店舗', '売上高', '予算比', '前年比', '原価率', '予算差', '人件費率', '予算差', 'パート給与率', '営業利益', '予算差', '営業利益率', '予算差'];
    let r = 5;
    [[false, `${ymTxt(ym)}（単月）`], [true, `${cum.ks.length > 1 ? `${mTxt(cum.ks[0])}〜${mTxt(ym)}` : mTxt(ym)} 累計`]].forEach(([cm, lab], bi) => {
      if (bi) { r += 2; const c = ws.getCell(r, 1); c.value = lab; c.font = { bold: true, size: 12 }; r++; headRow(ws, r, 1, H); }
      else { const c = ws.getCell(4, 1); c.value = lab; c.font = { bold: true, size: 12 }; headRow(ws, r, 1, H); }
      const rows = pls.map(p => ({ name: p.name, v: plView(pls, [p.code], ym, cm) })).filter(x => x.v && !x.v.missing.length).concat([{ name: `合計（${(cm ? cum : one).n}店）`, v: cm ? cum : one, tot: true }]);
      rows.forEach(({ name, v, tot }) => { r++; const A = v.A, B = v.B, P = v.P, R2 = (T, n) => T['売上高'] ? (T[n] || 0) / T['売上高'] : null;
        const c = ws.getCell(r, 1); c.value = name + (v.fore ? '（見通し）' : '');
        set(ws.getCell(r, 2), A['売上高'], F.amt);
        set(ws.getCell(r, 3), B['売上高'] ? (A['売上高'] || 0) / B['売上高'] : null, F.ratio, color('売上高', (A['売上高'] || 0) - (B['売上高'] || 0)));
        set(ws.getCell(r, 4), P['売上高'] ? (A['売上高'] || 0) / P['売上高'] : null, F.ratio, color('売上高', (A['売上高'] || 0) - (P['売上高'] || 0)));
        [['売上原価', 5], ['人件費計', 7]].forEach(([n, k]) => { const x = R2(A, n), y = R2(B, n), d = x != null && y != null ? x - y : null; set(ws.getCell(r, k), x, F.rate); set(ws.getCell(r, k + 1), d == null ? null : d * 100, F.dPt, color(n, d)); });
        set(ws.getCell(r, 9), R2(A, 'パートナー等給与'), F.rate);
        const dO = A['営業利益'] != null && B['営業利益'] != null ? A['営業利益'] - B['営業利益'] : null;
        set(ws.getCell(r, 10), A['営業利益'], F.amt, (A['営業利益'] || 0) < 0 ? C.bad : null); set(ws.getCell(r, 11), dO, F.dAmt, color('営業利益', dO));
        const x = R2(A, '営業利益'), y = R2(B, '営業利益'), d = x != null && y != null ? x - y : null; set(ws.getCell(r, 12), x, F.rate); set(ws.getCell(r, 13), d == null ? null : d * 100, F.dPt, color('営業利益', d));
        for (let k = 1; k <= 13; k++) { const z = ws.getCell(r, k); z.border = { bottom: thin }; if (tot) { z.font = { ...(z.font || {}), bold: true }; z.fill = fill(C.bold); } } });
    });
    ws.getColumn(1).width = 18; [2, 10, 11].forEach(k => { ws.getColumn(k).width = 14; }); for (let k = 3; k <= 13; k++) if (k < 10 || k > 11) ws.getColumn(k).width = 10;
    ws.pageSetup = { orientation: 'landscape', paperSize: 9, fitToPage: true, fitToWidth: 1, fitToHeight: 0 };
  }
  // ---------- 3. 月別推移 ----------
  {
    const ms = cum.ks.map(k => ({ k, v: plView(pls, codes, k, false) })).filter(x => x.v);
    const ws = wb.addWorksheet('月別推移', { views: [{ state: 'frozen', xSplit: 1, ySplit: 5, showGridLines: false }] });
    title(ws, `${label}　月別推移${per ? `　第${per.period}期` : ''}`, [`各月の実績（締まっていない月は見通し・斜体。数字の色はその月の予算との比較）と、${ms.length > 1 ? `${mTxt(ms[0].k)}〜${mTxt(ym)}` : mTxt(ym)}の累計。`, legend]);
    headRow(ws, 4, 1, ['科目', ...ms.map(x => mTxt(x.k)), '累計予算', '累計実績', '予算差', '予算比', '前年累計', '前年比']);
    headRow(ws, 5, 1, ['', ...ms.map(x => x.v.fore ? (x.v.closedN ? '一部見通し' : '見通し') : '実績'), '', '', '', '', '', ''], { light: true });
    mainItems.forEach((it, i) => { const r = 6 + i, n = it.n; ws.getCell(r, 1).value = n;
      ms.forEach((x, j) => { const c = ws.getCell(r, 2 + j); set(c, x.v.A[n], fmtOf(n), color(n, x.v.A[n] != null && x.v.B[n] != null ? x.v.A[n] - x.v.B[n] : null)); if (x.v.fore) c.font = { ...(c.font || {}), italic: true }; });
      const k0 = 2 + ms.length, X = block(cum, n), dFmt = isRate(n) ? F.dPt : isTime(n) ? F.dTime : F.dAmt;
      set(ws.getCell(r, k0), X.b, fmtOf(n)); set(ws.getCell(r, k0 + 1), X.a, fmtOf(n)); set(ws.getCell(r, k0 + 2), X.dB == null ? null : isRate(n) ? X.dB * 100 : X.dB, dFmt, color(n, X.dB));
      set(ws.getCell(r, k0 + 3), X.rB, F.ratio, color(n, X.dB)); set(ws.getCell(r, k0 + 4), X.p, fmtOf(n)); set(ws.getCell(r, k0 + 5), X.rP, F.ratio, color(n, X.dP));
      for (let k = 1; k <= k0 + 5; k++) { const z = ws.getCell(r, k); z.border = { bottom: thin }; if (BOLD.test(n)) { z.font = { ...(z.font || {}), bold: true }; z.fill = fill(C.bold); } } });
    ws.getColumn(1).width = 22; for (let k = 2; k <= 2 + ms.length + 5; k++) ws.getColumn(k).width = 13;
    ws.pageSetup = { orientation: 'landscape', paperSize: 9, fitToPage: true, fitToWidth: 1, fitToHeight: 0 };
  }
  // ---------- 4. 全科目 ----------
  plSheet('全科目', one.items.filter(it => [one.B, one.A, one.P, cum.B, cum.A, cum.P].some(T => T[it.n])), subs);
  // ---------- 5. 元の形式（エリア合計・各店） ----------
  const raws = (o.area ? [{ name: 'エリア合計（推移表）', ws: o.area }] : []).concat(o.raws || []), used = new Set(wb.worksheets.map(w => w.name));
  raws.forEach(x => copySheetToExcelJS(XLSX, wb, plSheetName(x.name, used), x.ws, C));
  return wb;
}
/** SheetJS のシートを ExcelJS のシートへ（値・表示形式・結合）。「科目」の見出しの下・右で固定し、列幅を付ける */
function copySheetToExcelJS(XLSX, wb, name, ws, C) {
  const ref = ws['!ref']; const out = wb.addWorksheet(name, { properties: { tabColor: { argb: 'FFB0B7C3' } } });
  if (!ref) return out;
  const rg = XLSX.utils.decode_range(ref), dense = ws['!data'] || (Array.isArray(ws) ? ws : null);
  const at = (r, c) => dense ? (dense[r] || [])[c] : ws[XLSX.utils.encode_cell({ r, c })];
  let hr = -1, hc = -1;
  for (let r = rg.s.r; r <= rg.e.r; r++) for (let c = rg.s.c; c <= rg.e.c; c++) { const x = at(r, c); if (!x || x.v == null || x.t === 'e' || x.t === 'z') continue;
    const cell = out.getCell(r + 1, c + 1); cell.value = x.v; if (x.z && x.z !== 'General' && typeof x.v === 'number') cell.numFmt = String(x.z);
    if (hr < 0 && r < 12 && typeof x.v === 'string' && x.v.trim() === '科目') { hr = r; hc = c; } }
  (ws['!merges'] || []).forEach(m => { try { out.mergeCells(m.s.r + 1, m.s.c + 1, m.e.r + 1, m.e.c + 1); } catch (e) { /* 重なり */ } });
  if (hr >= 0) {
    out.views = [{ state: 'frozen', xSplit: hc + 1, ySplit: hr + 1 }];
    for (let c = rg.s.c; c <= rg.e.c; c++) { out.getColumn(c + 1).width = c < hc ? 4 : c === hc ? 24 : 11;
      [hr - 1, hr].forEach(r => { if (r < 0) return; const z = out.getCell(r + 1, c + 1); if (z.value == null && r === hr - 1) return; z.font = { bold: true }; z.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: r === hr ? 'FFE8EEF6' : 'FFD6E0EE' } }; z.alignment = { horizontal: 'center' }; }); }
  }
  return out;
}
// ==MERGE-START== （ここから ==MERGE-END== までは、ページでは別の<script>に入れる。読めなくてもアプリ全体は止まらない）
/**
 * xlsx のシートを、書式ごと（中身のXMLをそのまま）1つのファイルにまとめる。部門別推移表を「そのまま」まとめる用。
 * parts = [{ buf（ArrayBuffer/Uint8Array）, sheet（元のシート名。省略で先頭）, name（まとめた後のシート名）}]
 * 書式（styles.xml）は2つめ以降のファイルが1つめと同じならそのまま、違えば足して番号を付け直す。文字列（sharedStrings）は1つにまとめる
 */
function mergeXlsxSheets(CFB, parts) {
  const dec = new TextDecoder('utf-8'), enc = new TextEncoder();
  const rd = (z, p) => { const f = CFB.find(z, p) || CFB.find(z, '/' + p); return f && f.content ? dec.decode(f.content instanceof Uint8Array ? f.content : new Uint8Array(f.content)) : null; };
  const attr = (s, a) => { const m = s.match(new RegExp('\\s' + a + '="([^"]*)"')); return m ? m[1] : null; };
  const xesc = s => String(s).replace(/\x26/g, '\x26amp;').replace(/\x3c/g, '\x26lt;').replace(/>/g, '\x26gt;').replace(/"/g, '\x26quot;');
  const list = (xml, tag, item) => { const m = xml.match(new RegExp('\x3c' + tag + '\\b[^>]*?(?:/>|>([\\s\\S]*?)\x3c/' + tag + '>)')); if (!m) return null;
    const body = m[1] || '', items = body.match(new RegExp('\x3c' + item + '\\b[^>]*?(?:/>|>[\\s\\S]*?\x3c/' + item + '>)', 'g')) || []; return { full: m[0], items }; };
  const pkgs = parts.map(p => {
    const z = CFB.read(p.buf instanceof Uint8Array ? p.buf : new Uint8Array(p.buf), { type: 'array' });
    const wbx = rd(z, 'xl/workbook.xml'), rels = rd(z, 'xl/_rels/workbook.xml.rels') || '';
    const sheets = (wbx.match(/\x3csheet\b[^>]*\/>/g) || []).map((s, i) => ({ i, name: attr(s, 'name').replace(/\x26amp;/g, '\x26'), rid: attr(s, 'r:id') }));
    const sh = p.sheet != null ? sheets.find(s => s.name === p.sheet) || sheets[0] : sheets[0];
    const rel = (rels.match(/\x3cRelationship\b[^>]*\/>/g) || []).find(r => attr(r, 'Id') === sh.rid);
    let target = attr(rel, 'Target').replace(/^\//, ''); if (!/^xl\//.test(target)) target = 'xl/' + target;
    const sstRel = (rels.match(/\x3cRelationship\b[^>]*\/>/g) || []).find(r => /sharedStrings$/.test(attr(r, 'Type') || ''));
    const stRel = (rels.match(/\x3cRelationship\b[^>]*\/>/g) || []).find(r => /\/styles$/.test(attr(r, 'Type') || ''));
    const fix = t => { t = t.replace(/^\//, ''); return /^xl\//.test(t) ? t : 'xl/' + t; };
    // シートの印刷範囲・印刷タイトル（そのシートの分だけ）
    const names = (wbx.match(/\x3cdefinedName\b[^>]*>[\s\S]*?\x3c\/definedName>/g) || []).filter(d => attr(d, 'localSheetId') === String(sh.i));
    return { z, p, sheetXml: rd(z, target), sst: sstRel ? rd(z, fix(attr(sstRel, 'Target'))) : null, styles: stRel ? rd(z, fix(attr(stRel, 'Target'))) : null, names, oldName: sh.name };
  });
  const base = pkgs[0], baseStyles = base.styles;
  // ---- 書式：違うファイルの分は足す ----
  let styles = baseStyles;
  const styleMap = pkgs.map((k, pi) => {
    if (!pi || !k.styles || k.styles === baseStyles) return null;
    const get = (xml, tag, item) => list(xml, tag, item) || { full: null, items: [] };
    const S0 = { fonts: get(styles, 'fonts', 'font'), fills: get(styles, 'fills', 'fill'), borders: get(styles, 'borders', 'border'), xfs: get(styles, 'cellXfs', 'xf'), dxfs: get(styles, 'dxfs', 'dxf'), nf: get(styles, 'numFmts', 'numFmt') };
    const S1 = { fonts: get(k.styles, 'fonts', 'font'), fills: get(k.styles, 'fills', 'fill'), borders: get(k.styles, 'borders', 'border'), xfs: get(k.styles, 'cellXfs', 'xf'), dxfs: get(k.styles, 'dxfs', 'dxf'), nf: get(k.styles, 'numFmts', 'numFmt') };
    const off = { font: S0.fonts.items.length, fill: S0.fills.items.length, border: S0.borders.items.length, xf: S0.xfs.items.length, dxf: S0.dxfs.items.length };
    // 表示形式：同じ書式は同じ番号、ない書式は新しい番号
    const nfCode = {}; S0.nf.items.forEach(n => { nfCode[attr(n, 'formatCode')] = Number(attr(n, 'numFmtId')); });
    let nextNf = Math.max(163, ...S0.nf.items.map(n => Number(attr(n, 'numFmtId')))) + 1; const nfMap = {}, nfAdd = [];
    S1.nf.items.forEach(n => { const code = attr(n, 'formatCode'), id = Number(attr(n, 'numFmtId')); if (nfCode[code] != null) nfMap[id] = nfCode[code]; else { nfMap[id] = nfCode[code] = nextNf++; nfAdd.push(`\x3cnumFmt numFmtId="${nfMap[id]}" formatCode="${code}"/>`); } });
    const xfAdd = S1.xfs.items.map(x => x.replace(/\s(fontId|fillId|borderId|numFmtId|xfId)="(\d+)"/g, (m, a, v) => { v = Number(v);
      if (a === 'fontId') v += off.font; else if (a === 'fillId') v += off.fill; else if (a === 'borderId') v += off.border; else if (a === 'numFmtId') v = nfMap[v] != null ? nfMap[v] : v; else if (a === 'xfId') v = 0; return ` ${a}="${v}"`; }));
    const put = (xml, tag, item, L, add) => { if (!add.length) return xml; const all = L.items.concat(add), inner = `\x3c${tag} count="${all.length}">${all.join('')}\x3c/${tag}>`;
      if (L.full) return xml.replace(L.full, inner);
      const after = { numFmts: /\x3cstyleSheet\b[^>]*>/, dxfs: /\x3c\/cellStyles>|\x3c\/cellXfs>/ }[tag]; return xml.replace(after, m => m + inner); };
    styles = put(styles, 'numFmts', 'numFmt', S0.nf, nfAdd);
    styles = put(styles, 'fonts', 'font', S0.fonts, S1.fonts.items);
    styles = put(styles, 'fills', 'fill', S0.fills, S1.fills.items);
    styles = put(styles, 'borders', 'border', S0.borders, S1.borders.items);
    styles = put(styles, 'cellXfs', 'xf', S0.xfs, xfAdd);
    styles = put(styles, 'dxfs', 'dxf', S0.dxfs, S1.dxfs.items);
    return off;
  });
  // ---- 文字列：1つにまとめる ----
  const sstItems = [], sstIdx = new Map();
  const sstMap = pkgs.map(k => { const L = k.sst ? (list(k.sst, 'sst', 'si') || { items: [] }).items : []; return L.map(si => { if (!sstIdx.has(si)) { sstIdx.set(si, sstItems.length); sstItems.push(si); } return sstIdx.get(si); }); });
  let sstCount = 0;
  // ---- シート ----
  const sheetsOut = pkgs.map((k, pi) => {
    const off = styleMap[pi], sm = sstMap[pi];
    let x = k.sheetXml;
    x = x.replace(/\x3cc\b([^>]*?)(\/>|>([\s\S]*?)\x3c\/c>)/g, (m, a, end, body) => {
      if (off) a = a.replace(/\ss="(\d+)"/, (q, v) => ` s="${Number(v) + off.xf}"`);
      if (body != null && /\st="s"/.test(a)) { sstCount++; body = body.replace(/\x3cv>(\d+)\x3c\/v>/, (q, v) => `\x3cv>${sm[Number(v)]}\x3c/v>`); }
      return body == null ? `\x3cc${a}/>` : `\x3cc${a}>${body}\x3c/c>`; });
    if (off) { x = x.replace(/\x3crow\b[^>]*>/g, r => r.replace(/\ss="(\d+)"/, (q, v) => ` s="${Number(v) + off.xf}"`)).replace(/\x3ccol\b[^>]*\/>/g, r => r.replace(/\sstyle="(\d+)"/, (q, v) => ` style="${Number(v) + off.xf}"`)).replace(/\sdxfId="(\d+)"/g, (q, v) => ` dxfId="${Number(v) + off.dxf}"`); }
    // 図形・コメント・プリンター設定など別ファイルへの参照は外す（表の中身と書式だけ）
    x = x.replace(/\x3c(drawing|legacyDrawing|legacyDrawingHF|picture|oleObjects|controls|tableParts)\b[\s\S]*?(\/>|\x3c\/\1>)/g, '').replace(/(\x3cpageSetup\b[^>]*?)\sr:id="[^"]*"/, '$1');
    x = x.replace(/\stabSelected="1"/g, ''); if (!pi) x = x.replace(/\x3csheetView\b/, '\x3csheetView tabSelected="1"');
    return x;
  });
  // ---- 組み立て ----
  const out = CFB.utils.cfb_new(), add = (p, s) => CFB.utils.cfb_add(out, p, typeof s === 'string' ? enc.encode(s) : s);
  // XMLのタグ（「<」で始まる文字）をスクリプトにそのまま書かない（Apps Script のページで読み込めなくなることがあるため \x3c と書く）
  const H = '\x3c?xml version="1.0" encoding="UTF-8" standalone="yes"?' + '>\n';
  const used = new Set(), sheetNames = parts.map((p, i) => { let n = String(p.name || pkgs[i].oldName).replace(/[\\/?*[\]:]/g, '').slice(0, 31) || 'Sheet'; let b = n, j = 2; while (used.has(n.toLowerCase())) n = (b.slice(0, 28) + '(' + j++ + ')'); used.add(n.toLowerCase()); return n; });
  sheetsOut.forEach((x, i) => add(`xl/worksheets/sheet${i + 1}.xml`, x));
  const sst = `${H}\x3csst xmlns="http:\/\/schemas.openxmlformats.org/spreadsheetml/2006/main" count="${sstCount}" uniqueCount="${sstItems.length}">${sstItems.join('')}\x3c/sst>`;
  add('xl/sharedStrings.xml', sst);
  if (styles) add('xl/styles.xml', styles);
  const theme = (base.z.FullPaths || []).find(p => /xl\/theme\/theme\d*\.xml$/.test(p)); const themeXml = theme ? rd(base.z, theme.replace(/^Root Entry\//, '').replace(/^\//, '')) : null;
  if (themeXml) add('xl/theme/theme1.xml', themeXml);
  const names = pkgs.flatMap((k, i) => k.names.map(d => d.replace(/\slocalSheetId="\d+"/, ` localSheetId="${i}"`).replace(new RegExp(`'?${k.oldName.replace(/[.*+?^${}()|[\]\\]/g, '\\$\x26')}'?!`, 'g'), `'${sheetNames[i].replace(/'/g, "''")}'!`)));
  add('xl/workbook.xml', `${H}\x3cworkbook xmlns="http:\/\/schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http:\/\/schemas.openxmlformats.org/officeDocument/2006/relationships">\x3cbookViews>\x3cworkbookView activeTab="0"/>\x3c/bookViews>\x3csheets>${sheetNames.map((n, i) => `\x3csheet name="${xesc(n)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('')}\x3c/sheets>${names.length ? `\x3cdefinedNames>${names.join('')}\x3c/definedNames>` : ''}\x3ccalcPr fullCalcOnLoad="1"/>\x3c/workbook>`);
  const n = sheetNames.length, R = 'http:\/\/schemas.openxmlformats.org/officeDocument/2006/relationships';
  add('xl/_rels/workbook.xml.rels', `${H}\x3cRelationships xmlns="http:\/\/schemas.openxmlformats.org/package/2006/relationships">${sheetNames.map((s, i) => `\x3cRelationship Id="rId${i + 1}" Type="${R}/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join('')}\x3cRelationship Id="rId${n + 1}" Type="${R}/sharedStrings" Target="sharedStrings.xml"/>${styles ? `\x3cRelationship Id="rId${n + 2}" Type="${R}/styles" Target="styles.xml"/>` : ''}${themeXml ? `\x3cRelationship Id="rId${n + 3}" Type="${R}/theme" Target="theme/theme1.xml"/>` : ''}\x3c/Relationships>`);
  add('_rels/.rels', `${H}\x3cRelationships xmlns="http:\/\/schemas.openxmlformats.org/package/2006/relationships">\x3cRelationship Id="rId1" Type="${R}/officeDocument" Target="xl/workbook.xml"/>\x3c/Relationships>`);
  const CT = 'application/vnd.openxmlformats-officedocument.spreadsheetml';
  add('[Content_Types].xml', `${H}\x3cTypes xmlns="http:\/\/schemas.openxmlformats.org/package/2006/content-types">\x3cDefault Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>\x3cDefault Extension="xml" ContentType="application/xml"/>\x3cOverride PartName="/xl/workbook.xml" ContentType="${CT}.sheet.main+xml"/>${sheetNames.map((s, i) => `\x3cOverride PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="${CT}.worksheet+xml"/>`).join('')}\x3cOverride PartName="/xl/sharedStrings.xml" ContentType="${CT}.sharedStrings+xml"/>${styles ? `\x3cOverride PartName="/xl/styles.xml" ContentType="${CT}.styles+xml"/>` : ''}${themeXml ? '\x3cOverride PartName="/xl/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>' : ''}\x3c/Types>`);
  return CFB.write(out, { fileType: 'zip', type: 'array', compression: true });
}
// ==MERGE-END==
function plSheetName(name, used) { let b = String(name || 'シート').replace(/[\\\/\?\*\[\]:]/g, '').slice(0, 28) || 'シート', n = b, i = 2; while (used.has(n)) n = `${b}(${i++})`; used.add(n); return n; }
/** 費用の差（＋＝予算より多い）。売上用の色分け（＋青・▲赤）にならないよう全角の＋／－ */
const cman = v => (v >= 0 ? '＋' : '－') + man(Math.abs(v)), cpt = v => (v >= 0 ? '＋' : '－') + Math.abs(v * 100).toFixed(2) + 'pt';
const plYm = d => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}`;
/**
 * 損益の予算と比べる（直営のみ：損益ファイルにある店だけ）
 * 確定月：損益の実績（なければ原価管理表）。月の途中：着地見込みから原価・雑給の見込みを出して予算と比べる
 */
function plCost(s, p, prevInvRow, full) {
  const mo = p && p.months[plYm(s.lastDate)]; if (!mo || !mo.budget || !mo.budget.sales) return null;
  const B = mo.budget, pr = mo.prev, out = { bSales: B.sales, bCost: B.cost, bRate: B.cost / B.sales, pRate: pr && pr.sales ? pr.cost / pr.sales : null, bWage: B.wage, prevWage: pr ? pr.wage : null, pSales: pr ? pr.sales : null };
  if (full) {
    if (mo.act) Object.assign(out, { mode: 'act', src: '損益', sales: mo.act.sales, cost: mo.act.cost, wage: mo.act.wage });
    else if (s.inv && s.inv.sales && s.inv.cost != null) Object.assign(out, { mode: 'act', src: '原価管理表', sales: s.inv.sales, cost: s.inv.cost });
    else return Object.assign(out, { mode: 'none' });
  } else if (s.fc && s.sales) {
    const landPre = s.fc.landing * ((s.preSales || s.sales) / s.sales);
    let preRate = null, how = '';
    if (s.costRate != null) {
      const tr = prevInvRow && prevInvRow.trend ? prevInvRow.trend.slice(-3).map(x => x.gapExLoss).filter(v => v != null) : [];
      const g3 = tr.length ? tr.reduce((a, b) => a + b, 0) / tr.length : null;
      preRate = s.costRate + (s.lossRate || 0) + (g3 || 0);
      how = `着地見込みの値引前売上×（理論原価率${s.lossRate != null ? '＋ロス率' : ''}${g3 != null ? '＋直近3か月のロス込理論差の平均' : ''}）`;
      out.g3 = g3;
    } else {
      // 理論原価率がないとき：損益の直近3か月の実績の値引前原価率
      const ks = Object.keys(p.months).filter(k => p.months[k].act && k < plYm(s.lastDate)).sort().slice(-3);
      const pre = ks.reduce((a, k) => a + p.months[k].act.preSales, 0), c = ks.reduce((a, k) => a + p.months[k].act.cost, 0);
      if (pre) { preRate = c / pre; how = `着地見込みの値引前売上×損益の直近${ks.length}か月の値引前原価率`; }
    }
    if (preRate == null) return Object.assign(out, { mode: 'none' });
    Object.assign(out, { mode: 'land', src: '見込み', sales: s.fc.landing, cost: landPre * preRate, how });
  } else return null;
  if (out.sales) { out.rate = out.cost / out.sales; out.diff = out.cost - out.bCost; out.salesEff = (out.sales - out.bSales) * out.bRate; out.rateEff = (out.rate - out.bRate) * out.sales; }
  return out;
}
function plSum(xs) {
  const T = k => xs.reduce((a, x) => a + (x[k] || 0), 0), o = { n: xs.length, mode: xs[0].mode, bSales: T('bSales'), bCost: T('bCost'), sales: T('sales'), cost: T('cost'), bWage: T('bWage') };
  o.bRate = o.bCost / o.bSales; const wp = xs.filter(x => x.pRate != null && x.pSales); if (wp.length === xs.length) o.pRate = wp.reduce((a, x) => a + x.pRate * x.pSales, 0) / T('pSales');
  if (o.sales) { o.rate = o.cost / o.sales; o.diff = o.cost - o.bCost; o.salesEff = (o.sales - o.bSales) * o.bRate; o.rateEff = (o.rate - o.bRate) * o.sales; }
  return o;
}
/** 原価の予算差（値引後原価率）のコメント */
function plCostLines(c, name) {
  if (!c) return [];
  if (c.mode === 'none') return [{ t: `・原価予算：予算の値引後原価率${pct(c.bRate)}・原価${man(c.bCost)}（実績は損益・原価管理表が入ると出ます）。`, d: true }];
  const lab = c.mode === 'land' ? '見込み' : '実績', diffTxt = cpt;
  let t = `・値引後原価率${c.mode === 'land' ? 'の見込み' : `（${c.src || '損益'}）`}：${lab}${pct(c.rate)}（予算${pct(c.bRate)}・${diffTxt(c.rate - c.bRate)}${c.pRate != null ? `／前年${pct(c.pRate)}` : ''}）。`;
  t += `原価${c.mode === 'land' ? 'の見込み' : ''}${man(c.cost)}は予算${man(c.bCost)}に対して${cman(c.diff)}（売上の差による分${cman(c.salesEff)}、原価率の差による分${cman(c.rateEff)}）`;
  if (c.rate - c.bRate >= 0.005) t += `。原価率が予算を${Math.abs((c.rate - c.bRate) * 100).toFixed(1)}pt上回る${c.mode === 'land' ? '見込み。残りの日の値引・盛り付け・ロスを確認' : '。値引・盛り付け・ロス・棚卸を確認'}`;
  const L = [{ t: t + '。', d: false }];
  if (c.how) L.push({ t: `　※見込み＝${c.how}。値引後の売上で割っています。`, d: true });
  return L;
}
/** 雑給（パートナー等給与）の予算差のコメント。land：着地見込みの雑給（時給×勤務時間） */
/** 雑給の予算差：金額と雑給率（売上比）。金額の差を「売上の差による分」と「雑給率の差による分」に分ける */
function wageVar(w, sales, bW, bS) {
  const rate = sales ? w / sales : null, bRate = bS ? bW / bS : null, o = { d: w - bW, rate, bRate };
  if (rate != null && bRate != null) { o.rd = rate - bRate; o.salesEff = (sales - bS) * bRate; o.rateEff = (rate - bRate) * sales; }
  return o;
}
function wageVarTxt(v, land) {
  let t = `雑給率${land ? 'の見込み' : ''}${pct(v.rate)}（予算${pct(v.bRate)}・${v.rd != null ? cpt(v.rd) : '－'}）。金額は予算に対して${cman(v.d)}`;
  if (v.rd != null) t += `（売上の差による分${cman(v.salesEff)}、雑給率の差による分${cman(v.rateEff)}）`;
  if (v.rd != null && v.rd >= 0.003) t += land ? `。雑給率が予算を上回る見込み。残りの日の勤務（人時）を売上見込みに合わせて調整` : '。雑給率が予算を上回った。売上に対して人時が多い日・時間帯を確認';
  else if (v.d > 0 && v.rd != null && v.rd < 0.003) t += '。金額は予算を超えるが、売上が予算を上回った分で、雑給率は予算内';
  return t;
}
/** 雑給（パートナー等給与）の予算差のコメント。landWage：着地見込みの雑給（時給×勤務時間） */
function plWageLines(c, landWage, landSales, full) {
  if (!c || !c.bWage) return [];
  const bR = c.bSales ? c.bWage / c.bSales : null;
  if (full) {
    if (c.wage == null) return [{ t: `・雑給の予算（損益のパートナー等給与）：${man(c.bWage)}${bR != null ? `（雑給率${pct(bR)}）` : ''}。実績は損益が入ると出ます。`, d: true }];
    return [{ t: `・雑給（損益のパートナー等給与）：実績${man(c.wage)}・予算${man(c.bWage)}。${wageVarTxt(wageVar(c.wage, c.sales, c.bWage, c.bSales), false)}${c.prevWage ? `。前年${man(c.prevWage)}` : ''}。`, d: false }];
  }
  if (landWage == null) return [{ t: `・雑給の予算（損益のパートナー等給与）：${man(c.bWage)}${bR != null ? `（雑給率${pct(bR)}）` : ''}。タイムカード表・勤務スケジュール表と時給データを入れると、着地見込みとの予算差が出ます。`, d: true }];
  return [{ t: `・雑給の予算差異見込み：着地見込み${man(landWage)}・予算${man(c.bWage)}。${wageVarTxt(wageVar(landWage, landSales, c.bWage, c.bSales), true)}。`, d: false },
    { t: '　※着地見込みは時給×勤務時間（実績＋勤務予定）。交通費・手当などは入らないため、損益の金額より少なめに出ます。', d: true }];
}

/* ===== メニュー別（原価・喫食量・皿数） ===== */
/** 中分類 → 区分：食べ放題フード／食べ放題ドリンク／単品／コース／対象外 */
function menuGroup(cat) {
  if (/^（Ｆ）|^\(F\)/.test(cat)) return /ドリンク|アルコール/.test(cat) ? 'fDrink' : 'fFood';
  if (/^（単）|^\(単\)/.test(cat)) return 'single';
  if (cat === 'コース') return 'course';
  return 'other';
}
function extractMenu(XLSX, ws) {
  const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null });
  const hr = headerIndex(aoa, ['店舗コード', 'メニュー名', '予定原価', '販売数']); const H = aoa[hr];
  const c = n => H.indexOf(n);
  const C = { period: c('営業日'), code: c('店舗コード'), cat: c('メニュー中分類名称'), name: c('メニュー名'), cost: c('予定原価'), qty: c('販売数'), sales: c('メニュー別売上'), g: c('かしょく重量(g)'), cust: c('総客数') };
  const out = [];
  for (let i = hr + 1; i < aoa.length; i++) {
    const r = aoa[i]; if (!r || r[C.code] == null) continue;
    // 営業日は「2026/10/01～2026/10/31」の期間表記。終了日を日付として使う
    const ds = String(r[C.period] || '').split(/[～~〜]/).map(x => toDate(x.trim())).filter(Boolean);
    const cat = String(r[C.cat] || '');
    out.push({ code: String(r[C.code]).trim(), date: ds[ds.length - 1] || null, from: ds[0] || null, cat, grp: menuGroup(cat), name: String(r[C.name] || ''),
      unitCost: num(r[C.cost]), qty: num(r[C.qty]), sales: C.sales >= 0 ? num(r[C.sales]) : 0, g: C.g >= 0 ? num(r[C.g]) : 0, cust: C.cust >= 0 ? num(r[C.cust]) : 0 });
  }
  return out;
}
/**
 * 日別販売実績表（メニューごとの日別の販売数）→ メニュー別と同じ形に月の途中まで合計する。
 * 客数・かしょく重量の列はないので、客数はあとで売上集計表から入れる（cust: 0）
 */
function extractMenuDaily(XLSX, ws) {
  const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null });
  const hr = headerIndex(aoa, ['店舗コード', 'メニュー名', '予定原価', '営業日別販売数']); const H = aoa[hr];
  const c = n => H.indexOf(n);
  const C = { date: c('営業日'), code: c('店舗コード'), cat: c('メニュー中分類名称'), name: c('メニュー名'), price: c('売価'), cost: c('予定原価'), qty: c('営業日別販売数') };
  const by = {};
  for (let i = hr + 1; i < aoa.length; i++) {
    const r = aoa[i]; if (!r || r[C.code] == null) continue;
    const date = toDate(r[C.date]); if (!date) continue;
    const code = String(r[C.code]).trim(), cat = String(r[C.cat] || ''), name = String(r[C.name] || ''), k = code + '\u0000' + cat + '\u0000' + name;
    const x = (by[k] = by[k] || { code, cat, grp: menuGroup(cat), name, unitCost: num(r[C.cost]), price: num(r[C.price]), qty: 0, sales: 0, g: 0, cust: 0, date, from: date, daily: true });
    const q = num(r[C.qty]); x.qty += q; x.sales += q * num(r[C.price]);
    if (date > x.date) x.date = date; if (date < x.from) x.from = date;
  }
  const rows = Object.values(by), last = rows.length ? new Date(maxOf(rows.map(r => +r.date))) : null, first = rows.length ? new Date(minOf(rows.map(r => +r.from))) : null;
  rows.forEach(r => { r.date = last; r.from = first; });
  return rows;
}
const courseType = n => String(n).replace(/[\s　]*[（(]?(大人|シニア|小学生|幼児)[）)]?[\s　]*$/, '').trim();
/** 店舗（または複数店）のメニュー行 → 1人あたり指標 */
function menuAgg(rows) {
  if (!rows.length) return null;
  const custBy = {}; rows.forEach(r => { custBy[r.code] = r.cust; });
  const cust = Object.values(custBy).reduce((a, b) => a + b, 0);
  if (!cust) return null;
  const pp = f => sum(rows, f) / cust;
  const food = rows.filter(r => r.grp === 'fFood'), drink = rows.filter(r => r.grp === 'fDrink');
  const meat = food.filter(r => /精肉/.test(r.cat));
  const cats = {};
  food.forEach(r => { const k = r.cat.replace(/^（Ｆ）/, ''); (cats[k] = cats[k] || { cat: k, qty: 0, g: 0, cost: 0 }); cats[k].qty += r.qty; cats[k].g += r.qty * r.g; cats[k].cost += r.qty * r.unitCost; });
  Object.values(cats).forEach(x => { x.qtyPP = x.qty / cust; x.gPP = x.g / cust; x.costPP = x.cost / cust; });
  const items = {};
  rows.filter(r => r.unitCost > 0).forEach(r => { (items[r.name] = items[r.name] || { name: r.name, cat: r.cat, qty: 0, cost: 0 }); items[r.name].qty += r.qty; items[r.name].cost += r.qty * r.unitCost; });
  Object.values(items).forEach(x => { x.costPP = x.cost / cust; x.qtyPP = x.qty / cust; });
  // コース構成：年齢区分（大人・シニア・小学生・幼児）を外したコースの種類ごとに合算
  const courses = {};
  rows.filter(r => r.grp === 'course' && !/飲み放題|ドリンク|アルコール/.test(r.name)).forEach(r => { const k = courseType(r.name); courses[k] = (courses[k] || 0) + r.qty; });
  const courseTotal = Object.values(courses).reduce((a, b) => a + b, 0);
  // 飲み放題比率＝注文数÷すべてのコースの注文数（大人・子どもを含む人数）。3つに分ける
  //   ソフトドリンク＝通常のソフトドリンク飲み放題、ランチソフト＝Ｌソフトドリンク飲み放題（ランチ限定）、アルコール＝生ビール飲み放題など
  //   ※Ｌソフトはランチコース以外（ランチ時間のきんぐコースなど）でも出るため、ランチコースの人数では割らない
  const dr = rows.filter(r => r.grp === 'course' && /飲み放題/.test(r.name));
  const isL = r => /^[\s　]*[ＬL]/.test(r.name);
  const soft = sum(dr.filter(r => /ソフト/.test(r.name) && !isL(r)), r => r.qty), lsoft = sum(dr.filter(r => /ソフト/.test(r.name) && isL(r)), r => r.qty), alc = sum(dr.filter(r => !/ソフト/.test(r.name)), r => r.qty);
  const dk = courseTotal && dr.length ? { soft, lsoft, alc, base: courseTotal,
    softRate: soft / courseTotal, lunchRate: lsoft / courseTotal, alcRate: alc / courseTotal, rate: (soft + lsoft + alc) / courseTotal } : null;
  return {
    cust, cost: sum(rows, r => r.qty * r.unitCost), costPP: pp(r => r.qty * r.unitCost), menuSales: sum(rows, r => r.sales),
    foodQty: sum(food, r => r.qty) / cust, foodG: sum(food, r => r.qty * r.g) / cust, foodCost: sum(food, r => r.qty * r.unitCost) / cust,
    meatQty: sum(meat, r => r.qty) / cust, meatG: sum(meat, r => r.qty * r.g) / cust, meatCost: sum(meat, r => r.qty * r.unitCost) / cust,
    drinkQty: sum(drink, r => r.qty) / cust,
    cats: Object.values(cats).sort((a, b) => b.cost - a.cost), items,
    drink: dk,
    courses: Object.entries(courses).map(([name, q]) => ({ name, q, share: courseTotal ? q / courseTotal : 0 })).sort((a, b) => b.q - a.q),
  };
}

function discCategory(name) {
  if (/従食/.test(name)) return '従業員食事';
  if (/ﾁﾗｼ|チラシ/.test(name)) return 'チラシ';
  if (/SNS/i.test(name)) return 'SNS';
  if (/優待|株主|オーナー/.test(name)) return '優待券';
  if (/アプリ|警|巡査/.test(name)) return 'アプリ会員';
  if (/個店/.test(name)) return '個店販促';
  return 'その他';
}
function extractPayments(XLSX, ws) {
  const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null });
  const hr = headerIndex(aoa, ['店舗コード', '受取内訳', '金額']); const H = aoa[hr];
  const c = n => H.indexOf(n);
  const C = { code: c('店舗コード'), date: c('営業日'), kind: c('受取内訳'), detail: c('内訳詳細'), count: c('件数'), amount: c('金額') };
  const out = [];
  for (let i = hr + 1; i < aoa.length; i++) {
    const r = aoa[i]; if (!r || r[C.code] == null) continue;
    const full = String(r[C.detail] || '不明');
    // PayPay（事業部の販促）：受取内訳（GCAT など）の内訳詳細が PayPay の行。件数＝PayPay で払った会計の数
    if (String(r[C.kind]) !== '値引') { if (PAYPAY_RE.test(full.normalize('NFKC'))) out.push({ code: String(r[C.code]).trim(), date: toDate(r[C.date]), pay: 'PayPay', name: 'PayPay', cat: 'PayPay', count: num(r[C.count]), amount: num(r[C.amount]) }); continue; }
    const name = full.split('_')[0].trim();
    out.push({ code: String(r[C.code]).trim(), date: toDate(r[C.date]), name, cat: discCategory(full), count: num(r[C.count]), amount: num(r[C.amount]) });
  }
  return out;
}

const PAYPAY_RE = /pay\s*pay|ペイペイ/i;
/**
 * PayPay の会計数：ps＝PayPay の行、rows＝同じ店・期間の売上集計表（組数＝会計数の目安）、pps・pRows＝前年
 * share＝PayPay の会計数÷組数。週ごと（月曜始まり）の推移も
 */
function payAgg(ps, rows, pps, pRows, lastDate) {
  const inM = r => r.date && r.date <= lastDate;
  const g = rows.filter(r => inM(r) && r.sales > 0), dates = new Set(g.map(r => +r.date));
  const use = ps.filter(p => !p.date || dates.has(+p.date) || inM(p));
  const count = sum(use, p => p.count), amount = sum(use, p => p.amount), groups = sum(g, r => r.groups || 0);
  const o = { count, amount, groups, avg: count ? amount / count : null, share: groups ? count / groups : null, days: dates.size };
  // 週ごと
  const wk = {}; const key = d => { const x = new Date(d); x.setDate(x.getDate() - (x.getDay() + 6) % 7); return +x; };
  g.forEach(r => { const k = key(r.date), w = (wk[k] = wk[k] || { k, from: r.date, to: r.date, count: 0, groups: 0, days: new Set() }); w.groups += r.groups || 0; w.days.add(+r.date); if (r.date > w.to) w.to = r.date; if (r.date < w.from) w.from = r.date; });
  use.forEach(p => { if (!p.date) return; const w = wk[key(p.date)]; if (w) w.count += p.count; });
  o.weeks = Object.values(wk).sort((a, b) => a.k - b.k).map(w => ({ from: w.from, to: w.to, days: w.days.size, count: w.count, groups: w.groups, share: w.groups ? w.count / w.groups : null }));
  if (pps && pps.length) {
    const day = lastDate.getDate(), pg = (pRows || []).filter(r => r.date && r.date.getDate() <= day && r.sales > 0);
    o.pCount = sum(pps.filter(p => !p.date || p.date.getDate() <= day), p => p.count); o.pGroups = sum(pg, r => r.groups || 0);
    o.pShare = o.pGroups ? o.pCount / o.pGroups : null; o.yoy = o.pCount ? count / o.pCount : null;
  }
  return o;
}
/** PayPay のコメント（店・まとまり共通） */
function payLines(x, stores) {
  const p = x.paypay; if (!p) return [];
  const n = v => Math.round(v).toLocaleString('ja-JP');
  const L = [{ t: `・PayPay：会計数${n(p.count)}件（会計の${pct(p.share)}${p.pShare != null ? `・前年${pct(p.pShare)}` : ''}）、金額${man(p.amount)}${p.avg ? `・1会計${yen(p.avg)}` : ''}${p.yoy != null ? `。会計数の前年比${pct(p.yoy)}（${p.count - p.pCount >= 0 ? '+' : '▲'}${n(Math.abs(p.count - p.pCount))}件）` : ''}。`, d: false }];
  const ws = (p.weeks || []).filter(w => w.days >= 3 && w.share != null);
  if (ws.length >= 2) L.push({ t: `　週ごとのPayPay比率：${ws.map(w => `${md(w.from)}〜${pct(w.share)}`).join('→')}。`, d: true });
  if (stores && stores.length > 1) {
    const xs = stores.filter(s => s.paypay && s.paypay.share != null).sort((a, b) => b.paypay.share - a.paypay.share);
    if (xs.length > 1) L.push({ t: `　PayPay比率の高い店：${xs.slice(0, 3).map(s => `${s.name}${pct(s.paypay.share)}`).join('、')}／低い店：${xs.slice(-2).reverse().map(s => `${s.name}${pct(s.paypay.share)}`).join('、')}。`, d: false });
  }
  return L;
}
/** 追加データを店舗分析に付け足す */
function discAgg(ps) {
  if (!ps.length) return null;
  const total = sum(ps, p => p.amount), count = sum(ps, p => p.count);
  const byCat = {}, byName = {};
  ps.forEach(p => {
    (byCat[p.cat] = byCat[p.cat] || { cat: p.cat, amount: 0, count: 0 }); byCat[p.cat].amount += p.amount; byCat[p.cat].count += p.count;
    (byName[p.name] = byName[p.name] || { name: p.name, cat: p.cat, amount: 0, count: 0 }); byName[p.name].amount += p.amount; byName[p.name].count += p.count;
  });
  return { total, count, cats: Object.values(byCat).sort((a, b) => b.amount - a.amount), items: Object.values(byName).sort((a, b) => b.amount - a.amount) };
}
/** 値引の前年比較：分類ごとの件数差・金額差・1人あたり値引差（税抜換算） */
function discCompare(s) {
  const c = s.discDetail, p = s.pDiscDetail;
  if (!c || !p || !s.cust || !s.pCust) return null;
  // 税込の値引額を、売上集計表の税抜値引に合わせて換算
  const kC = c.total ? s.disc / c.total : 1, kP = p.total ? s.pDisc / p.total : 1;
  const cats = [...new Set([...c.cats.map(x => x.cat), ...p.cats.map(x => x.cat)])].map(cat => {
    const a = c.cats.find(x => x.cat === cat) || { amount: 0, count: 0 }, b = p.cats.find(x => x.cat === cat) || { amount: 0, count: 0 };
    return { cat, count: a.count, pCount: b.count, dCount: a.count - b.count, amount: a.amount, pAmount: b.amount, dAmount: a.amount - b.amount,
      // 客単価への影響（値引が増えるとマイナス）
      upEff: -(a.amount * kC / s.cust - b.amount * kP / (s.pCustF || s.pCust)) };
  });
  const gp = s.groups ? s.cust / s.groups : null; // 1組あたり人数
  // 従業員食事は来店につながらないため誘客の件数から除く
  cats.forEach(x => { x.lure = x.cat !== '従業員食事'; });
  const lure = cats.filter(x => x.lure);
  const count = sum(lure, x => x.count), pCount = sum(lure, x => x.pCount);
  return { cats, count, pCount, dCount: count - pCount, gp };
}

function enrichStore(s, curRows, hourly, pays, lastDate, pPays) {
  // 値引内訳（当年・前年）
  const ps0 = pays.filter(p => p.code === s.code && (!p.date || p.date <= lastDate)), ps = ps0.filter(p => !p.pay);
  if (ps.length) s.discDetail = discAgg(ps);
  const pps0 = (pPays || []).filter(p => p.code === s.code && (!p.date || p.date.getDate() <= lastDate.getDate())), pps = pps0.filter(p => !p.pay);
  if (pps.length) s.pDiscDetail = discAgg(pps);
  // PayPay：営業内訳詳細表にこの店があるときだけ（PayPay の行がなければ0件）
  if (ps0.length && curRows.length) s.paypay = payAgg(ps0.filter(p => p.pay), curRows.filter(r => r.code === s.code), pps0.filter(p => p.pay), (s.__prevRows || []), lastDate);
  s.discCmp = discCompare(s);
  // 時間帯別の労働時間（人時売上）
  const hs = hourly.filter(h => h.code === s.code && h.date <= lastDate);
  if (hs.length && sum(hs, h => h.labor) > 0) {
    const dtOf = {}; curRows.filter(r => r.code === s.code).forEach(r => { dtOf[+r.date] = r.dt; });
    const g = DAYTYPES.map(() => BANDS.map(() => ({ sales: 0, labor: 0, disc: 0 })));
    hs.forEach(h => { const ti = DAYTYPES.indexOf(dtOf[+h.date]); const bi = HOUR_TO_BAND[h.hour]; if (ti < 0 || bi == null) return; g[ti][bi].sales += h.sales; g[ti][bi].labor += h.labor; g[ti][bi].disc += h.disc; });
    s.laborGrid = g;
    s.laborBand = BANDS.map((b, bi) => ({ sales: sum(g, r => r[bi].sales), labor: sum(g, r => r[bi].labor) }));
  }
}
const mhOf = c => c && c.labor > 0 ? c.sales / (c.labor / 60) : null;

const sum = (a, f) => a.reduce((s, x) => s + f(x), 0);
const isRain = w => /雨|雪/.test(w || '');

function bandTotals(days, key) { // key: 'hourS' | 'hourC'
  const t = new Array(BANDS.length).fill(0);
  for (const d of days) for (let h = 1; h <= 24; h++) { const b = HOUR_TO_BAND[h]; if (b != null) t[b] += d[key][h]; }
  return t;
}

const sppl = v => (v >= 0 ? '+' : '▲') + Math.abs(Math.round(v)).toLocaleString('ja-JP') + '人';
/** 客数の前年比：全体・曜日区分（1日あたり）・時間帯・いちばん落ちている曜日区分×時間帯。stores があれば店舗の比較も */
function custYoyLines(s, stores, lab) {
  if (!s.hasPrev || !s.pCust) return [];
  const out = [];
  const ty = s.byType.filter(t => t.custYoyDay != null && t.days);
  let t = `・${lab || '客数前年比'}：${pct(s.custYoy)}（${Math.round(s.cust).toLocaleString('ja-JP')}人・前年差${sppl(s.cust - s.pCust)}）`;
  if (ty.length) t += `。曜日区分（1日あたり）：${ty.map(x => `${x.key}${pct(x.custYoyDay)}`).join('、')}`;
  const bs = s.byBand.filter(b => b.custYoy != null && (b.pCust > s.pCust * 0.03 || b.cust > s.cust * 0.03));
  if (bs.length) t += `。時間帯：${bs.map(b => `${b.name}${pct(b.custYoy)}`).join('、')}`;
  out.push(t + '。');
  let w = null;
  s.grid.forEach((row, ti) => row.forEach((c, bi) => { if (c.custYoyDay == null || c.custDayDiff == null || c.same === false) return; const imp = c.custDayDiff * c.d; if (!w || imp < w.imp) w = { imp, ti, bi, c }; }));
  if (w && w.imp < 0) out.push(`　客数が前年から最も減っているのは「${DAYTYPES[w.ti]}×${BANDS[w.bi].name}」で、1日あたり前年比${pct(w.c.custYoyDay)}（1日${sppl(w.c.custDayDiff)}、月で約${sppl(w.imp)}）。`);
  // 簡略版（店舗）：全体と、いちばん減っている曜日区分×時間帯だけ
  out.simple = `・客数前年比：${pct(s.custYoy)}（${Math.round(s.cust).toLocaleString('ja-JP')}人・前年差${sppl(s.cust - s.pCust)}）。` + (w && w.imp < 0 ? `最も減っているのは「${DAYTYPES[w.ti]}×${BANDS[w.bi].name}」で、1日あたり前年比${pct(w.c.custYoyDay)}（1日${sppl(w.c.custDayDiff)}、月で約${sppl(w.imp)}）。` : '');
  if (stores && stores.length > 1) {
    const ws = stores.filter(x => x.custYoy != null).sort((x, y) => x.custYoy - y.custYoy);
    if (ws.length > 1) out.push(`　客数前年比の低い店：${ws.slice(0, 3).map(x => `${x.name}${pct(x.custYoy)}`).join('、')}／高い店：${ws.slice(-2).reverse().map(x => `${x.name}${pct(x.custYoy)}`).join('、')}。`);
  }
  return out;
}
/**
 * 店の日別の行を、日付ごとに1行へ足し合わせる（エリア・ブロックの「1日あたり」を、店×日ではなく日で見るため）。
 * 前年（POS の売上前年・客数前年）は、その日の全店にあるときだけ足す
 */
function aggDays(rows, code, name) {
  const by = new Map();
  rows.forEach(r => { const k = +r.date; let x = by.get(k);
    if (!x) { x = { code, name, date: r.date, wd: r.wd, dt: r.dt, weather: r.weather, sales: 0, cust: 0, groups: 0, budget: 0, custBudget: 0, disc: 0, cost: 0, loss: 0, buy: 0, pSalesPos: 0, pCustPos: 0, hourS: new Array(25).fill(0), hourC: new Array(25).fill(0), __n: 0, __pn: 0 }; by.set(k, x); }
    ['sales', 'cust', 'groups', 'budget', 'custBudget', 'disc', 'cost', 'loss', 'buy'].forEach(f => { x[f] += r[f] || 0; });
    x.__n++; if (r.pSalesPos != null && r.pCustPos != null) { x.pSalesPos += r.pSalesPos; x.pCustPos += r.pCustPos; x.__pn++; }
    for (let h = 1; h <= 24; h++) { x.hourS[h] += (r.hourS && r.hourS[h]) || 0; x.hourC[h] += (r.hourC && r.hourC[h]) || 0; } });
  return [...by.values()].map(x => { if (x.__pn !== x.__n) { x.pSalesPos = null; x.pCustPos = null; } delete x.__n; delete x.__pn; return x; }).sort((a, b) => a.date - b.date);
}
function analyzeStore(cur, prev, monthDays, prevAll) {
  const act = cur.filter(d => d.sales > 0 || d.budget > 0);
  const sales = sum(act, d => d.sales), budget = sum(act, d => d.budget);
  const cust = sum(act, d => d.cust), custBudget = sum(act, d => d.custBudget);
  // 前年：売上集計表に POS の「売上前年」「客数前年」列があればそれを使う（会社の業績資料と同じ）。なければ前年のファイルの同じ日付
  const pSalesF = sum(prev, d => d.sales), pCustF = sum(prev, d => d.cust);
  const hasPos = act.length > 0 && act.every(d => d.pSalesPos != null && d.pCustPos != null) && act.some(d => d.pCustPos > 0);
  const pSales = hasPos ? sum(act, d => d.pSalesPos) : pSalesF, pCust = hasPos ? sum(act, d => d.pCustPos) : pCustF;
  const up = cust ? sales / cust : 0;
  const bUp = custBudget ? budget / custBudget : 0;
  const pUp = pCust ? pSales / pCust : 0;
  const custEff = custBudget ? (cust - custBudget) * bUp : 0;
  const upEff = custBudget ? (up - bUp) * cust : 0;

  // 前年の区分別・時間帯構成比（予算を時間帯へ配分するため）
  const pShare = {};
  const allShare = (() => { const t = bandTotals(prev.length ? prev : act, 'hourS'); const s = t.reduce((a, b) => a + b, 0); return s ? t.map(x => x / s) : BANDS.map(() => 1 / BANDS.length); })();
  for (const dt of DAYTYPES) {
    const ds = prev.filter(d => d.dt === dt);
    const t = bandTotals(ds, 'hourS'); const s = t.reduce((a, b) => a + b, 0);
    pShare[dt] = s > 0 ? t.map(x => x / s) : allShare;
  }

  // 区分別
  const byType = DAYTYPES.map(dt => {
    const ds = act.filter(d => d.dt === dt), ps = hasPos ? ds.filter(d => d.pCustPos > 0) : prev.filter(d => d.dt === dt);
    const s = sum(ds, d => d.sales), b = sum(ds, d => d.budget), c = sum(ds, d => d.cust), cb = sum(ds, d => d.custBudget);
    const pss = hasPos ? sum(ps, d => d.pSalesPos) : sum(ps, d => d.sales), pc = hasPos ? sum(ps, d => d.pCustPos) : sum(ps, d => d.cust);
    const cAvg = ds.length ? c / ds.length : 0, pcAvg = ps.length ? pc / ps.length : 0;
    return { key: dt, days: ds.length, pDays: ps.length, sales: s, budget: b, diff: s - b, rate: b ? s / b : null,
      cust: c, custBudget: cb, avg: ds.length ? s / ds.length : 0, pAvg: ps.length ? pss / ps.length : 0, pSales: pss,
      // 客数：1日あたりで前年と比べる（曜日区分ごとの日数の違いを除く）
      pCust: pc, custAvg: cAvg, pCustAvg: pcAvg, custYoyDay: pcAvg ? cAvg / pcAvg : null, yoyDay: ps.length && pss && ds.length ? (s / ds.length) / (pss / ps.length) : null };
  });
  // 曜日別
  const byWd = WEEKDAYS.map(w => {
    const ds = act.filter(d => d.wd === w);
    const s = sum(ds, d => d.sales), b = sum(ds, d => d.budget), ps = hasPos ? ds.filter(d => d.pCustPos > 0) : prev.filter(d => d.wd === w), c = sum(ds, d => d.cust), pc = sum(ps, d => hasPos ? d.pCustPos : d.cust);
    const pS = sum(ps, d => hasPos ? d.pSalesPos : d.sales);
    return { key: w, days: ds.length, sales: s, budget: b, diff: s - b, rate: b ? s / b : null, cust: c, pDays: ps.length, pCust: pc, pSales: pS,
      custYoyDay: ds.length && ps.length && pc ? (c / ds.length) / (pc / ps.length) : null, yoyDay: ds.length && ps.length && pS ? (s / ds.length) / (pS / ps.length) : null };
  });

  // 時間帯別：予算を前年構成比で配分 → 区分×時間帯の予算差
  const grid = DAYTYPES.map(() => BANDS.map(() => ({ sales: 0, budget: 0, cust: 0, pSales: 0, pCust: 0 })));
  // open／pOpen：その時間帯に客がいた日数（営業の有無。平日はランチなし・前年の比べる日は土曜でランチあり、のような違いを見分ける）
  grid.forEach(r => r.forEach(c => { c.open = 0; c.pOpen = 0; }));
  const opens = (ti, d, key, k) => { const t = BANDS.map(() => 0); for (let h = 1; h <= 24; h++) t[HOUR_TO_BAND[h]] += ((d[key] && d[key][h]) || 0); t.forEach((v, b) => { if (v >= 5) grid[ti][b][k]++; }); }; // 5人以上来た日＝営業した日
  act.forEach(d => {
    const ti = DAYTYPES.indexOf(d.dt);
    for (let h = 1; h <= 24; h++) { const b = HOUR_TO_BAND[h]; grid[ti][b].sales += d.hourS[h]; grid[ti][b].cust += d.hourC[h]; }
    opens(ti, d, 'hourC', 'open');
    // 時間帯別売上の合計と純売上の差（端数）は構成比で按分しない。予算は構成比で配分
    pShare[d.dt].forEach((sh, b) => { grid[ti][b].budget += d.budget * sh; });
  });
  // 時間帯の前年：曜日区分別の表と同じ基準にそろえる
  //   POS の前年列があるとき（曜日区分別は同じ曜日＝364日前）→ 今年の各日の364日前の時間帯を、今年の日の区分に入れる
  //   ないとき（曜日区分別は前年ファイルの同じ日付・前年の区分）→ 前年ファイルの日をそのまま前年の区分に
  const gpd = DAYTYPES.map(() => 0), addP = (ti, d) => { for (let h = 1; h <= 24; h++) { grid[ti][HOUR_TO_BAND[h]].pSales += (d.hourS ? d.hourS[h] : 0) || 0; grid[ti][HOUR_TO_BAND[h]].pCust += (d.hourC ? d.hourC[h] : 0) || 0; } };
  const hasHour = d => d && d.hourS && d.hourS.some(v => v > 0);
  if (hasPos) {
    // POS の前年は祝日をそろえた日（例：祝日↔前年の同じ祝日）と比べていることがあるため、前後8日で客数が POS の前年と同じ日を探す。
    // 見つからなければ364日前、その前後1週。時間帯の形を使い、合計を POS の前年（売上・客数）にそろえる → 曜日区分別の表と合計が一致する
    const idx = {}; (prevAll || prev).forEach(d => { idx[(d.code0 || d.code) + '|' + (+d.date)] = d; });
    const at = (d, k) => idx[(d.code0 || d.code) + '|' + (+new Date(d.date.getFullYear(), d.date.getMonth(), d.date.getDate() - k))];
    act.forEach(d => { if (!(d.pCustPos > 0)) return;
      let p = null; for (let k = 364, j = 0; k >= 356 && k <= 372 && !p; j++, k = 364 + (j % 2 ? 1 : -1) * Math.ceil(j / 2)) { const x = at(d, k); if (hasHour(x) && x.cust === d.pCustPos) p = x; }
      if (!p) p = [364, 371, 357].map(k => at(d, k)).find(hasHour);
      if (!p) return;
      const ti = DAYTYPES.indexOf(d.dt), hc = (p.hourC || []).reduce((a, b) => a + (b || 0), 0), hs = p.hourS.reduce((a, b) => a + (b || 0), 0);
      const kc = hc ? d.pCustPos / hc : 0, ks = hs ? (d.pSalesPos || 0) / hs : 0;
      for (let h = 1; h <= 24; h++) { grid[ti][HOUR_TO_BAND[h]].pSales += ((p.hourS[h] || 0) * ks); grid[ti][HOUR_TO_BAND[h]].pCust += (((p.hourC && p.hourC[h]) || 0) * kc); }
      opens(ti, p, 'hourC', 'pOpen'); gpd[ti]++; });
  } else prev.forEach(d => { if (!hasHour(d)) return; const ti = DAYTYPES.indexOf(d.dt); addP(ti, d); opens(ti, d, 'hourC', 'pOpen'); gpd[ti]++; });
  // 前年比は曜日区分ごとの日数の違いを除くため1日あたりで比べる。今年も前年も1日1人未満の時間帯（営業していない時間帯）は出さない
  grid.forEach((row, ti) => row.forEach(c => { const d = byType[ti].days, pd = gpd[ti]; c.d = d; c.pd = pd;
    const tiny = d && pd && c.cust / d < 1 && c.pCust / pd < 1;
    // ふだん営業している時間帯か（今年・前年とも、その区分の8割以上の日で5人以上来ている）。平日・休前日のランチのように、
    // 一部の日だけ営業（前年の比べる日が土曜・祝日だった など）のセルは曜日区分の並びの差が大きいので、「いちばん落ちている」の候補にしない
    c.same = !d || !pd || (c.open / d >= 0.8 && c.pOpen / pd >= 0.8);
    // 今年その時間帯を営業していない（平日・休前日のランチなど：5人以上来た日が半分未満）なら、前年と比べない
    c.off = !!d && c.open / d < 0.5;
    c.yoyDay = !tiny && !c.off && c.pSales > 0 && d && pd ? (c.sales / d) / (c.pSales / pd) : null; c.dayDiff = !tiny && !c.off && d && pd ? c.sales / d - c.pSales / pd : null;
    c.custYoyDay = !tiny && !c.off && c.pCust > 0 && d && pd ? (c.cust / d) / (c.pCust / pd) : null; c.custDayDiff = !tiny && !c.off && d && pd ? c.cust / d - c.pCust / pd : null; }));
  const byBand = BANDS.map((bd, b) => {
    const s = sum(grid, r => r[b].sales), bu = sum(grid, r => r[b].budget), c = sum(grid, r => r[b].cust), p = sum(grid, r => r[b].pSales), pc = sum(grid, r => r[b].pCust);
    // 前年比は、今年営業している曜日区分だけで比べる（平日はランチをやっていないのに、前年の比べる日のランチが入って下がって見えないように）
    const on = r => !r[b].off, s2 = sum(grid, r => on(r) ? r[b].sales : 0), p2 = sum(grid, r => on(r) ? r[b].pSales : 0), c2 = sum(grid, r => on(r) ? r[b].cust : 0), pc2 = sum(grid, r => on(r) ? r[b].pCust : 0);
    return { key: bd.key, name: bd.name, label: bd.label, sales: s, budget: bu, diff: s - bu, rate: bu ? s / bu : null, cust: c, pSales: p2, yoy: p2 ? s2 / p2 : null, pDiff: s2 - p2,
      pCust: pc2, custYoy: pc2 ? c2 / pc2 : null, pCustDiff: c2 - pc2 };
  });

  // 天候
  const rain = act.filter(d => isRain(d.weather) && d.budget > 0), fine = act.filter(d => !isRain(d.weather) && d.weather && d.budget > 0);
  const rr = ds => { const b = sum(ds, d => d.budget); return b ? sum(ds, d => d.sales) / b : null; };
  const weather = { rainDays: rain.length, rainRate: rr(rain), fineDays: fine.length, fineRate: rr(fine), rainDiff: sum(rain, d => d.sales - d.budget) };

  // 日別（ワースト・ベスト）
  // 日別の前年（364日前）：月末は前年の翌日になるため、日付で絞る前の前年データ（同じ店の合計）を使う
  const pByDate = {}; (prevAll || prev).forEach(d => { const k = +d.date, x = pByDate[k] || (pByDate[k] = { sales: 0, cust: 0 }); x.sales += d.sales || 0; x.cust += d.cust || 0; });
  const p364 = d => pByDate[+new Date(d.date.getFullYear(), d.date.getMonth(), d.date.getDate() - 364)] || null;
  const daily = act.filter(d => d.budget > 0).map(d => { const p = hasPos ? (d.pCustPos > 0 || d.pSalesPos > 0 ? { sales: d.pSalesPos, cust: d.pCustPos } : null) : p364(d); return { date: d.date, wd: d.wd, dt: d.dt, weather: d.weather, sales: d.sales, budget: d.budget, diff: d.sales - d.budget, rate: d.sales / d.budget, cust: d.cust, custBudget: d.custBudget, loss: d.loss,
    // 前年は同じ曜日（364日前）
    pSales: p ? p.sales : null, pCust: p ? p.cust : null, yoy: p && p.sales ? d.sales / p.sales : null, custYoy: p && p.cust ? d.cust / p.cust : null }; })
    .sort((a, b) => a.date - b.date);
  const worst = [...daily].sort((a, b) => a.diff - b.diff).slice(0, 3).filter(d => d.diff < 0);
  const best = [...daily].sort((a, b) => b.diff - a.diff).slice(0, 3).filter(d => d.diff > 0);
  const closed = act.filter(d => d.sales === 0 && d.budget > 0);

  const disc = sum(act, d => d.disc), pDisc = sum(prev, d => d.disc);
  const cost = sum(act, d => d.cost), pCost = sum(prev, d => d.cost);
  // ロス（廃棄額）：突出日（1日平均の3倍以上かつ1万円以上）と曜日の偏り
  const loss = sum(act, d => d.loss), pLoss = sum(prev, d => d.loss), buy = sum(act, d => d.buy), pBuy = sum(prev, d => d.buy);
  const lossDays = act.filter(d => d.sales > 0);
  const avgLoss = lossDays.length ? loss / lossDays.length : 0;
  const lossSpikes = lossDays.filter(d => d.loss >= Math.max(avgLoss * 3, 10000)).sort((a, b) => b.loss - a.loss).slice(0, 3)
    .map(d => ({ date: d.date, wd: d.wd, loss: d.loss, rate: d.loss / d.sales }));
  const lossByWd = WEEKDAYS.map(w => ({ key: w, loss: sum(act.filter(d => d.wd === w), d => d.loss), days: act.filter(d => d.wd === w).length }));
  return {
    // 原価分析は社内の原価管理表に合わせて「値引前売上高（純売上高＋値引）」を基準にする
    // 原価・ロス・値引の前年は、前年のファイルの同じ日付（pSalesF）で
    preSales: sales + disc, pPreSales: pSalesF + pDisc, pSalesF, pCustF, posPrev: hasPos,
    buy, pBuy, buyRate: buy && sales ? buy / (sales + disc) : null, pBuyRate: pBuy && pSalesF ? pBuy / (pSalesF + pDisc) : null,
    loss, pLoss, lossRate: sales && act.some(d => d.loss) ? loss / (sales + disc) : null, pLossRate: pSalesF && prev.some(d => d.loss) ? pLoss / (pSalesF + pDisc) : null, lossSpikes, lossByWd, avgLoss,
    cost, pCost, costRate: cost && sales ? cost / (sales + disc) : null, pCostRate: pCost && pSalesF ? pCost / (pSalesF + pDisc) : null,
    groups: sum(act, d => d.groups), pGroups: sum(prev, d => d.groups),
    disc, pDisc, pDiscRate: pSalesF ? pDisc / pSalesF : null, // 値引率＝値引額÷値引後売上（損益と同じ）
    code: cur[0].code, name: cur[0].name, area: cur[0].area || '', fcKind: cur[0].fc || '',
    days: act.length, monthDays, sales, budget, diff: sales - budget, rate: budget ? sales / budget : null,
    cust, custBudget, custRate: custBudget ? cust / custBudget : null, up, bUp, pUp,
    custEff, upEff, pSales, pCust, yoy: pSales ? sales / pSales : null, custYoy: pCust ? cust / pCust : null,
    discRate: sales ? disc / sales : 0,
    byType, byWd, byBand, grid, weather, daily, worst, best, closed,
    hasPrev: prev.length > 0 || hasPos,
  };
}

/* ===== 勤怠（タイムカード・勤務スケジュール・時給） ===== */
const numc = v => typeof v === 'string' ? num(v.replace(/[,\s円]/g, '')) : num(v);
/** 時刻 → 0時からの分（"11:00"・"2026/11/1 11:00"・Date・Excelの時刻値） */
function toMin(v) {
  if (v == null || v === '') return null;
  if (v instanceof Date) return v.getHours() * 60 + v.getMinutes();
  if (typeof v === 'number') return Math.round((v % 1) * 1440);
  const m = String(v).match(/(\d{1,2}):(\d{2})\s*$/);
  return m ? +m[1] * 60 + +m[2] : null;
}
/** 勤務の区間（出勤〜退勤、分）。退勤が出勤以前なら翌日 */
function shiftSpan(a, b) { const s = toMin(a), e = toMin(b); if (s == null || e == null) return null; return { s, e: e <= s ? e + 1440 : e }; }
/** 深夜（22時〜翌5時）にかかる分 */
const nightOf = sp => sp ? Math.max(0, Math.min(sp.e, 29 * 60) - Math.max(sp.s, 22 * 60)) + Math.max(0, Math.min(sp.e, 5 * 60) - sp.s) : 0;
const MONTHS_EN = { Jan: 0, Feb: 1, Mar: 2, Apr: 3, May: 4, Jun: 5, Jul: 6, Aug: 7, Sep: 8, Oct: 9, Nov: 10, Dec: 11 };
/** タイムカード（確定労働実績）。日付は「01(日)」、年月は「月度」（Nov-26 など）から */
function extractTimecard(XLSX, ws) {
  const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null });
  const hr = headerIndex(aoa, ['従業員コード', '確定出勤', '労働時間']); const H = aoa[hr];
  const c = n => H.indexOf(n);
  const C = { ym: c('月度'), code: c('店舗コード'), store: c('店舗名'), kind: c('雇用形態名称'), emp: c('従業員コード'), name: c('従業員名'), day: c('日付'),
    wsIn: c('W/S出勤'), wsOut: c('W/S退勤'), wsType: c('W/S勤務'), type: c('勤務種別'), in: c('確定出勤'), out: c('確定退勤'), labor: c('労働時間'), brk: c('休憩時間'), ot: c('残業時間'), night: c('深夜時間') };
  const out = [];
  for (let i = hr + 1; i < aoa.length; i++) {
    const r = aoa[i]; if (!r || r[C.emp] == null || r[C.emp] === '') continue;
    let y = null, mo = null; const ymv = r[C.ym];
    if (ymv instanceof Date) { y = ymv.getFullYear(); mo = ymv.getMonth(); }
    else { const m = String(ymv || '').match(/([A-Za-z]{3})[-\s]?(\d{2,4})|(\d{4})[\/年-](\d{1,2})/); if (m) { if (m[1]) { mo = MONTHS_EN[m[1]]; y = +m[2] < 100 ? 2000 + +m[2] : +m[2]; } else { y = +m[3]; mo = +m[4] - 1; } } }
    const dv = r[C.day]; let date = null;
    if (dv instanceof Date) date = toDate(dv); else { const d = parseInt(String(dv || ''), 10); if (d && y != null) date = new Date(y, mo, d); }
    if (!date) continue;
    const done = r[C.out] != null && r[C.out] !== '' && num(r[C.labor]) > 0;
    out.push({ code: String(r[C.code]).trim(), store: String(r[C.store] || '').replace(/^焼肉きんぐ/, ''), emp: String(r[C.emp]).trim(), name: String(r[C.name] || '').trim(),
      staff: /社員/.test(String(r[C.kind] || '')), date, type: String(r[C.type] || ''), wsType: C.wsType >= 0 ? String(r[C.wsType] || '') : '', done,
      open: !done && r[C.in] != null && r[C.in] !== '', labor: done ? num(r[C.labor]) : 0, ot: done ? num(r[C.ot]) : 0, night: done ? num(r[C.night]) : 0,
      ws: shiftSpan(r[C.wsIn], r[C.wsOut]), at: done ? shiftSpan(r[C.in], r[C.out]) : null });
  }
  return out;
}
/* ===== 従業員別のNPS：アンケートの回答時刻に勤務していた人（タイムカードの確定出勤〜確定退勤）に、その回答を割り当てる ===== */
/** 名前の比べ方：全角・半角、カタカナ・ひらがな、空白の違いをそろえる */
const npsNameNz = t => String(t == null ? '' : t).normalize('NFKC').replace(/[\s\u3000・･.]/g, '').replace(/[\u30a1-\u30f6]/g, c => String.fromCharCode(c.charCodeAt(0) - 0x60)).replace(/髙/g, '高').replace(/[﨑]/g, '崎');
/** 名前が文に出てくるか。名字・名前だけのときは、すぐ後ろに漢字が続く場合（「海老」と「海老名」）は別の名前とみなす */
function npsHasName(t, k) { let i = t.indexOf(k); while (i >= 0) { const nx = t.charAt(i + k.length); if (!nx || !/[\u4e00-\u9fff々]/.test(nx)) return true; i = t.indexOf(k, i + 1); } return false; }
/** 回答の日時（'2026-11-22 23:25' など）→ { d: 'YYYY-MM-DD', m: その日の分 } */
function npsAnsTime(t) { const x = String(t || '').match(/(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})\D+(\d{1,2}):(\d{2})/); if (!x) return null; return { d: `${x[1]}-${x[2].padStart(2, '0')}-${x[3].padStart(2, '0')}`, m: +x[4] * 60 + +x[5] }; }
const npsDk = d => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
const npsPrevDk = k => { const [y, m, d] = k.split('-').map(Number); return npsDk(new Date(y, m - 1, d - 1)); };
/**
 * 1店の従業員別NPS。ans＝アンケートの回答 [{ c: 店コード, t: 日時, s: 推奨度0〜10, st: 良かったスタッフの名前 }]、tc＝タイムカードの行（at＝確定出勤〜確定退勤）
 * 回答の win 分前（既定90分）から回答時刻までに勤務していた人に割り当てる（食事のあとに回答するため）。
 * 店のNPSは、タイムカードのある日の回答で出す。寄与＝（推奨者−批判者）−回答数×店のNPS＝「店の平均より推奨者を何人多く生んだか」
 */
function npsStaff(ans, tc, code, opt) {
  const o = opt || {}, W = o.win != null ? o.win : 90;
  const sh = {}, emps = {};
  (tc || []).forEach(r => { if (r.code !== code || !r.at || !r.date) return; const k = npsDk(r.date instanceof Date ? r.date : new Date(r.date)); (sh[k] = sh[k] || []).push(r);
    const e = emps[r.emp] = emps[r.emp] || { emp: r.emp, name: r.name, staff: r.staff, days: new Set(), n: 0, pro: 0, det: 0, praise: 0, praiseTxt: [] }; e.days.add(k); });
  const A = (ans || []).filter(a => a.c === code && a.s !== '' && a.s != null && !isNaN(+a.s));
  const T = { n: 0, pro: 0, det: 0, uncovered: 0, staffTxt: 0, praised: 0 };
  A.forEach(a => {
    const tm = npsAnsTime(a.t); if (!tm) return;
    const pk = npsPrevDk(tm.d), today = sh[tm.d] || [], yday = sh[pk] || [];
    if (!today.length && !yday.length) { T.uncovered++; return; }
    const s = +a.s, pro = s >= 9, det = s <= 6;
    T.n++; if (pro) T.pro++; if (det) T.det++;
    const on = new Set();
    today.forEach(r => { if (r.at.s < tm.m && r.at.e > tm.m - W) on.add(r.emp); });
    yday.forEach(r => { const m = tm.m + 1440; if (r.at.s < m && r.at.e > m - W) on.add(r.emp); });
    on.forEach(id => { const e = emps[id]; e.n++; if (pro) e.pro++; if (det) e.det++; });
  });
  // 名指しでほめられた回数：「良かったスタッフ」の欄に、フルネーム・名字・名前（2文字以上で、店の中でほかの人と重ならないもの）が出てくるか
  const list = Object.values(emps), tok = {};
  list.forEach(e => { const parts = String(e.name).normalize('NFKC').trim().split(/[\s\u3000]+/).map(npsNameNz).filter(Boolean), full = npsNameNz(e.name);
    e.tok = [...new Set([full, ...(parts.length > 1 ? parts : [])])].filter(t => t.length >= 2); e.tok.forEach(t => { tok[t] = (tok[t] || 0) + 1; }); });
  list.forEach(e => { e.tok = e.tok.filter((t, i) => i === 0 && t === npsNameNz(e.name) ? true : tok[t] === 1); });
  A.forEach(a => { const raw = String(a.st || '').trim(); if (!raw || /^(なし|無し|特になし|いない|わからない|分からない|不明)$/.test(raw)) return; T.staffTxt++; const t = npsNameNz(raw); let hit = false;
    list.forEach(e => { if (e.tok.some(k => npsHasName(t, k))) { e.praise++; hit = true; if (e.praiseTxt.length < 5) e.praiseTxt.push(raw.slice(0, 60)); } }); if (hit) T.praised++; });
  const storeNps = T.n ? (T.pro - T.det) / T.n : null;
  const rows = list.map(e => { const nps = e.n ? (e.pro - e.det) / e.n : null;
    return { emp: e.emp, name: e.name, staff: e.staff, days: e.days.size, n: e.n, pro: e.pro, det: e.det, nps, diff: nps != null && storeNps != null ? nps - storeNps : null,
      contrib: storeNps != null ? (e.pro - e.det) - e.n * storeNps : null, praise: e.praise, praiseTxt: e.praiseTxt }; })
    .filter(r => r.days > 0).sort((a, b) => (b.contrib || 0) - (a.contrib || 0));
  return { code, win: W, n: T.n, pro: T.pro, det: T.det, nps: storeNps, uncovered: T.uncovered, staffTxt: T.staffTxt, praised: T.praised, rows };
}
/** 勤務スケジュール表（休憩を除いた予定の労働時間） */
function extractSchedule(XLSX, ws) {
  const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null });
  const hr = headerIndex(aoa, ['従業員コード', '労働時間(W/S)']); const H = aoa[hr];
  const c = n => H.indexOf(n);
  const C = { area: c('営業部名'), code: c('店舗コード'), store: c('店舗名'), emp: c('従業員コード'), cls: c('従業員区分'), name: c('従業員名'), date: c('営業日'), in: c('出勤時刻(W/S)'), out: c('退勤時刻(W/S)'), mins: c('労働時間(W/S)') };
  const out = [];
  for (let i = hr + 1; i < aoa.length; i++) {
    const r = aoa[i]; if (!r || r[C.emp] == null || r[C.emp] === '') continue;
    const date = toDate(typeof r[C.date] === 'string' ? r[C.date].replace(/-/g, '/') : r[C.date]); if (!date) continue;
    const mins = num(r[C.mins]); if (!mins) continue;
    out.push({ code: String(r[C.code]).trim(), store: String(r[C.store] || '').replace(/^焼肉きんぐ/, ''), area: C.area >= 0 ? String(r[C.area] || '').trim() : '', emp: String(r[C.emp]).trim(), name: String(r[C.name] || '').trim(),
      staff: String(r[C.cls]) === '0', date, mins, span: shiftSpan(r[C.in], r[C.out]) });
  }
  return out;
}
/** 時給データ（社員番号・時給・繁忙手当） */
function extractWage(XLSX, ws) {
  const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null });
  const hr = headerIndex(aoa, ['社員番号', '時給'], 30); const H = aoa[hr].map(h => String(h || '').trim());
  const c = n => H.indexOf(n);
  const C = { code: c('所属コード'), emp: c('社員番号'), name: c('氏名'), wage: c('時給'), busy: c('繁忙手当'), status: c('在籍区分'), hire: c('入社年月日'), leave: c('退職年月日') };
  // 何月分の資料か（上の行の「2026年10月分」など）。なければ空
  let ym = '';
  for (let i = 0; i < hr && !ym; i++) for (const v of aoa[i] || []) { const m = String(v || '').match(/(\d{4})年\s*(\d{1,2})月分/); if (m) { ym = `${m[1]}-${String(m[2]).padStart(2, '0')}`; break; } }
  const out = [];
  for (let i = hr + 1; i < aoa.length; i++) {
    const r = aoa[i]; if (!r || r[C.emp] == null || r[C.emp] === '') continue;
    const wage = numc(r[C.wage]); if (!wage) continue;
    const hire = C.hire >= 0 ? toDate(r[C.hire]) : null, leave = C.leave >= 0 ? toDate(r[C.leave]) : null;
    out.push({ emp: String(r[C.emp]).trim(), code: C.code >= 0 ? String(r[C.code] || '').trim() : '', name: String(r[C.name] || '').trim(), wage, busy: C.busy >= 0 ? numc(r[C.busy]) : 0,
      hire: hire ? +hire : null, leave: leave ? +leave : null, status: C.status >= 0 ? String(r[C.status] || '').trim() : '', ym });
  }
  return out;
}

// 残業アラートの基準（月の残業時間。利用者確認済み：45h注意・60h要対応）
// 割増：残業25%・深夜25%、残業かつ深夜は50%（足し合わせで50%になる）。繁忙手当はなし
const OT_WARN = 45 * 60, OT_LIMIT = 60 * 60;
const PREMIUM_OT = 0.25, PREMIUM_NIGHT = 0.25;
// 社員の1日の勤務時間の規定（会社の規定：勤務7時間以上・半休3時間半以上）。これに届かない日をアラートにする
const STAFF_MIN_FULL = 7 * 60, STAFF_MIN_HALF = 3.5 * 60;
const isHalfDay = r => /半/.test((r.type || '') + (r.wsType || ''));
/**
 * 社員の勤務時間が規定に届かない日（店舗ごと）。1日に2回に分けて打刻した日（中抜け）は合計で判定。
 * 実績：タイムカードの労働時間（確定日まで）。予定：確定日より後の勤務予定（勤務スケジュール表、なければタイムカードの勤務予定）。
 * 半休：タイムカードの勤務種別かW/S勤務に「半」が入っている日（例：半公休）
 */
function staffShortDays(act, pl, tcAll) {
  const half = new Set(tcAll.filter(r => r.staff && isHalfDay(r)).map(r => r.emp + '|' + +r.date));
  const open = new Set(tcAll.filter(r => r.open).map(r => r.emp + '|' + +r.date));
  const by = {}, add = (r, mins, plan) => { const k = r.emp + '|' + +r.date; const g = (by[k] = by[k] || { emp: r.emp, name: r.name, date: r.date, mins: 0, plan }); g.mins += mins; };
  act.filter(r => r.staff).forEach(r => add(r, r.labor, false));
  pl.filter(r => r.staff && r.mins > 0).forEach(r => add(r, r.mins, true));
  return Object.entries(by).filter(([k]) => !open.has(k)).map(([k, g]) => { const h = half.has(k), need = h ? STAFF_MIN_HALF : STAFF_MIN_FULL; return { ...g, half: h, need, lack: need - g.mins }; })
    .filter(g => g.mins > 0 && g.lack > 0).sort((a, b) => a.plan - b.plan || a.date - b.date || a.name.localeCompare(b.name));
}
/**
 * 当月の労働時間・雑給（パート）・残業の見込み
 * 確定日まで＝タイムカードの実績、それ以降＝勤務スケジュール（休憩を除いた予定時間）。
 * スケジュールがなければタイムカードの勤務予定から「拘束8時間以上は休憩1時間」で見込む。
 * 予定の合計が、同じ曜日区分の実績平均の半分に満たない日は「予定未作成」とみなして実績平均で補う。
 */
function analyzeLabor(tc, ws, wage, opt) {
  if (!tc.length && !ws.length) return null;
  const all = tc.concat(ws);
  const anyDate = all[0].date, y = anyDate.getFullYear(), mo = anyDate.getMonth();
  const N = new Date(y, mo + 1, 0).getDate();
  const dtOf = date => (opt.dtByDate && opt.dtByDate[+date]) || dtOfDate(date);
  // 確定日：実績のある人が、その日の予定人数の半分以上いる最後の日
  const planCnt = {}, doneCnt = {};
  (ws.length ? ws : tc.filter(r => r.ws)).forEach(r => { const d = r.date.getDate(); planCnt[d] = (planCnt[d] || 0) + 1; });
  tc.filter(r => r.done).forEach(r => { const d = r.date.getDate(); doneCnt[d] = (doneCnt[d] || 0) + 1; });
  let cut = 0;
  for (let d = 1; d <= N; d++) if ((doneCnt[d] || 0) > 0 && (doneCnt[d] || 0) >= (planCnt[d] || 0) * 0.5) cut = d;
  const wageOf = {}; wage.forEach(w => { wageOf[w.emp] = w; });
  // 予定：店舗×従業員×日
  const plan = {};
  if (ws.length) ws.forEach(r => { if (r.date.getDate() > cut) (plan[r.code] = plan[r.code] || []).push({ ...r, ot: Math.max(0, r.mins - 480), night: nightOf(r.span) }); });
  else tc.filter(r => r.ws && r.date.getDate() > cut).forEach(r => { const span = r.ws.e - r.ws.s, mins = span >= 480 ? span - 60 : span; (plan[r.code] = plan[r.code] || []).push({ ...r, mins, ot: Math.max(0, mins - 480), night: nightOf(r.ws) }); });
  const codes = [...new Set(all.map(r => r.code))].filter(c => !opt.pick || opt.pick.has(c));
  const stores = codes.map(code => {
    const act = tc.filter(r => r.code === code && r.done && r.date.getDate() <= cut);
    const pl = plan[code] || [];
    const name = (act[0] || pl[0] || all.find(r => r.code === code)).store;
    // パートの時給：時給データ。なければ店舗のパート平均
    const partW = [...new Set(act.concat(pl).filter(r => !r.staff).map(r => r.emp))].map(e => wageOf[e]).filter(Boolean).map(w => w.wage);
    const avgW = partW.length ? partW.reduce((a, b) => a + b, 0) / partW.length : null;
    const noWage = new Set();
    const cost = (r, mins) => { if (r.staff) return 0; const w = wageOf[r.emp]; if (!w) noWage.add(r.emp); const h = w ? w.wage : avgW || 0; return mins / 60 * h + (r.ot / 60) * h * PREMIUM_OT + (r.night / 60) * h * PREMIUM_NIGHT; };
    // 日別
    const days = [];
    for (let d = 1; d <= N; d++) {
      const date = new Date(y, mo, d), dt = dtOf(date);
      if (d <= cut) { const rs = act.filter(r => r.date.getDate() === d); days.push({ date, dt, done: true, mins: sum(rs, r => r.labor), staffMins: sum(rs.filter(r => r.staff), r => r.labor), cost: sum(rs, r => cost(r, r.labor)), ot: sum(rs, r => r.ot), night: sum(rs, r => r.night) }); }
      else { const rs = pl.filter(r => r.date.getDate() === d); days.push({ date, dt, done: false, mins: sum(rs, r => r.mins), staffMins: sum(rs.filter(r => r.staff), r => r.mins), cost: sum(rs, r => cost(r, r.mins)), ot: sum(rs, r => r.ot), night: sum(rs, r => r.night) }); }
    }
    // 予定未作成の日を補う（同じ曜日区分の実績平均の半分未満）
    const doneDays = days.filter(d => d.done && d.mins > 0);
    const avgBy = dt => { const ds = doneDays.filter(d => d.dt === dt); const use = ds.length ? ds : doneDays; return use.length ? { mins: sum(use, d => d.mins) / use.length, staffMins: sum(use, d => d.staffMins) / use.length, cost: sum(use, d => d.cost) / use.length } : null; };
    days.filter(d => !d.done).forEach(d => { const a = avgBy(d.dt); if (a && d.mins < a.mins * 0.5) { d.est = true; d.planMins = d.mins; d.mins = a.mins; d.staffMins = a.staffMins; d.cost = a.cost; } });
    const past = days.filter(d => d.done), fut = days.filter(d => !d.done);
    // 個人別（残業・雑給）
    const people = {};
    const add = (r, mins, isPlan) => { const p = (people[r.emp] = people[r.emp] || { emp: r.emp, name: r.name, staff: r.staff, mins: 0, planMins: 0, ot: 0, planOt: 0, night: 0, cost: 0, days: 0, planDays: 0 });
      if (isPlan) { p.planMins += mins; p.planOt += r.ot; p.planDays++; } else { p.mins += mins; p.ot += r.ot; p.days++; } p.night += r.night; p.cost += cost(r, mins); };
    act.forEach(r => add(r, r.labor, false)); pl.forEach(r => add(r, r.mins, true));
    const list = Object.values(people).map(p => ({ ...p, totalOt: p.ot + p.planOt, totalMins: p.mins + p.planMins, wage: wageOf[p.emp] ? wageOf[p.emp].wage : null }));
    const s = {
      code, name, cut, N, days, people: list,
      mins: sum(past, d => d.mins), staffMins: sum(past, d => d.staffMins), cost: sum(past, d => d.cost),
      planMins: sum(fut, d => d.mins), planStaffMins: sum(fut, d => d.staffMins), planCost: sum(fut, d => d.cost), estDays: fut.filter(d => d.est).length,
      avgWage: avgW, noWage: noWage.size, wageless: !avgW,
    };
    s.landMins = s.mins + s.planMins; s.landCost = s.cost + s.planCost;
    s.alerts = list.filter(p => p.totalOt >= OT_WARN).sort((a, b) => b.totalOt - a.totalOt);
    s.short = staffShortDays(act, pl, tc.filter(r => r.code === code));
    list.forEach(p => { p.short = s.short.filter(g => g.emp === p.emp); });
    return s;
  }).filter(s => s.landMins > 0).sort((a, b) => a.code.localeCompare(b.code));
  const T = k => sum(stores, s => s[k]);
  const wd = stores.filter(s => !s.wageless), TW = k => sum(wd, s => s[k]);
  const area = { mins: T('mins'), staffMins: T('staffMins'), planStaffMins: T('planStaffMins'), cost: TW('cost'), planMins: T('planMins'), planCost: TW('planCost'), landMins: T('landMins'), landCost: TW('landCost'), wageless: stores.length - wd.length, wagelessNames: stores.filter(s => s.wageless).map(s => s.name),
    estDays: Math.max(0, ...stores.map(s => s.estDays)), noWage: TW('noWage'), short: stores.flatMap(s => s.short.map(g => ({ ...g, store: s.name }))), alerts: stores.flatMap(s => s.alerts.map(p => ({ ...p, store: s.name }))).sort((a, b) => b.totalOt - a.totalOt), cut, N };
  return { stores, area, cut, N, y, mo, hasSchedule: ws.length > 0, hasTimecard: tc.length > 0, hasWage: wage.length > 0 };
}
const hrs = m => (Math.round(m / 60 * 10) / 10).toLocaleString('ja-JP') + 'h';
const hrs0 = m => Math.round(m / 60).toLocaleString('ja-JP') + 'h';
/** 人のコメント（店舗・全体共通）。f：売上の見込み（雑給率に使う） */
function laborLines(s, L, f, sales, ctx, opt) {
  opt = opt || {};
  const out = [], push = (t, d) => out.push({ t, d: !!d }), st = !!opt.store, sx = opt.std; // st：店舗コメント（簡易版は労働時間・標準比に絞る。雑給・残業は詳細版だけ）
  const cutTxt = L.cut ? `${L.mo + 1}/${L.cut}時点` : '実績なし';
  const land = L.cut < L.N;
  if (!L.cut) push(`【労働時間】勤務予定${hrs0(s.landMins)}（${L.mo + 1}月の勤務スケジュール。うち社員${hrs0((s.staffMins || 0) + (s.planStaffMins || 0))}）。`);
  else if (st) {
    // 店舗：実績と、予算標準比どおりだった場合の労働時間との差（実績の日の標準時間×予算標準比）。標準比があるときは実績も標準比と同じ時間（売上集計表の労働時間実績）で、差と標準比が合うように
    const tg = sx && !sx.missing && sx.budgetRate != null && sx.cutStd ? sx.cutStd * sx.budgetRate : null, dh = tg != null ? sx.cutHours - tg : null;
    push(`【労働時間】実績${hrs0(tg != null ? sx.cutHours * 60 : s.mins)}（うち社員${hrs0(s.staffMins)}）${tg != null ? `。予算標準比${p0(sx.budgetRate)}なら${hrs0(tg * 60)}で、実績との差${dh >= 0 ? '+' : '▲'}${hrs0(Math.abs(dh) * 60)}` : ''}${land ? `。着地見込み${hrs0(s.landMins)}（残り${L.N - L.cut}日の${L.fromSummary ? '計画' : '勤務予定'}${hrs0(s.planMins)}）` : ''}。`);
  }
  else push(`【労働時間】実績${hrs0(s.mins)}（${cutTxt}。うち社員${hrs0(s.staffMins)}）${land ? `、着地見込み${hrs0(s.landMins)}（残り${L.N - L.cut}日の${L.fromSummary ? '計画' : '勤務予定'}${hrs0(s.planMins)}）` : ''}。`);
  if (s.estDays) push(`　※残り${s.estDays}日は${L.fromSummary ? '計画の労働時間がない' : '勤務予定が未作成（予定が同じ曜日区分の実績平均の半分未満）の'}ため、実績平均で補っています。`);
  if (L.hasWage && s.wageless === true) push('・雑給：時給データにこの店舗のパートがいないため計算できません（時給データの店舗を確認してください）。', st);
  else if (L.hasWage) {
    const landSales = f ? f.landing : null;
    let t = !L.cut ? `・雑給（パート）：勤務予定どおりなら${man(s.landCost)}${landSales ? `。雑給率${pct(s.landCost / landSales)}（売上見込み比）` : ''}` : `・雑給（パート）：実績${man(s.cost)}${land ? `、着地見込み${man(s.landCost)}` : ''}`;
    if (sales && L.cut) t += `。雑給率${pct(s.cost / sales)}（実績）${landSales ? `／${pct(s.landCost / landSales)}（売上・雑給とも着地見込み）` : ''}`;
    push(t + `。割増は残業25%・深夜25%（重なる時間は50%）で計算${s.wageless ? `（時給データのない${s.wagelessNames.join('・')}を除く）` : ''}。`, st);
    if (s.noWage) push(`　時給データにない${s.noWage}名（新規入社など）は店舗のパート平均時給${s.avgWage ? yen(s.avgWage) : ''}で計算しています。`, true);
  }
  if (L.fromSummary) { push('　※労働時間は売上集計表の実績・計画（労働時間日別予測）から。タイムカード表・勤務スケジュール表を入れると、残業・雑給・個人別も出ます。', true); return out; }
  if (s.alerts && s.alerts.length) {
    const over = s.alerts.filter(p => p.totalOt >= OT_LIMIT);
    push(`・残業アラート（月の残業見込み${OT_WARN / 60}h以上）：${s.alerts.slice(0, 5).map(p => `${p.store ? p.store + '・' : ''}${p.name}${p.staff ? '（社員）' : ''}${hrs(p.totalOt)}（実績${hrs(p.ot)}＋予定${hrs(p.planOt)}）`).join('、')}${s.alerts.length > 5 ? ` ほか${s.alerts.length - 5}名` : ''}。${over.length ? `うち${over.length}名は${OT_LIMIT / 60}h以上の見込みで、勤務予定の見直しが必要。` : ''}`, st);
  } else push(`・残業アラート：月の残業見込みが${OT_WARN / 60}h以上の人はいません。`, st);
  if (s.short) out.push(...staffShortLines(s.short, L));
  return out;
}

/** 社員の勤務時間アラートのコメント（実績と予定を分けて、人ごとに日付と時間を並べる） */
function staffShortLines(list, L) {
  const out = [], rule = '勤務7時間・半休3時間半未満';
  if (!L.hasTimecard && !L.hasSchedule) return out;
  const md = d => `${d.getMonth() + 1}/${d.getDate()}(${'日月火水木金土'[d.getDay()]})`;
  const h = m => { m = Math.round(m); return `${Math.floor(m / 60)}時間${m % 60 ? (m % 60) + '分' : ''}`; };
  const grp = gs => { const by = {}; gs.forEach(g => { const k = (g.store || '') + '|' + g.emp; (by[k] = by[k] || []).push(g); });
    return Object.values(by).map(a => `${a[0].store ? a[0].store + '・' : ''}${a[0].name}（${a.map(g => `${md(g.date)} ${h(g.mins)}${g.half ? '・半休' : ''}`).join('、')}）`); };
  const act = list.filter(g => !g.plan), pl = list.filter(g => g.plan);
  if (!act.length && !pl.length) { out.push({ t: `・社員の勤務時間アラート（${rule}）：該当なし。`, d: true }); return out; }
  if (act.length) { const g = grp(act); out.push({ t: `・社員の勤務時間アラート（${rule}・実績）：${g.length}名・${act.length}日。${g.slice(0, 6).join('、')}${g.length > 6 ? ` ほか${g.length - 6}名` : ''}。勤怠の打刻漏れ・早上がりの理由を確認してください。`, d: false }); }
  if (pl.length) { const g = grp(pl); out.push({ t: `・社員の勤務予定が規定に届かない日（${rule}・予定）：${g.length}名・${pl.length}日。${g.slice(0, 6).join('、')}${g.length > 6 ? ` ほか${g.length - 6}名` : ''}。半休の予定なら問題ありません（半休はタイムカードの勤務種別に入るまで見分けられないため、ここでは勤務として判定）。`, d: false }); }
  return out;
}

/* ===== 標準比（標準比＆人件費 見込君のマスタ） ===== */
/** 標準比のブック：シート「マスタ」「予算標準比」があるもの */
function isStdBook(wb) { return !!(findSheet(wb, 'マスタ') && findSheet(wb, '予算標準比')); }
function extractStd(XLSX, wb) {
  const aoaOf = n => { const ws = findSheet(wb, n); return ws ? XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null }) : []; };
  const t = v => String(v == null ? '' : v).trim();
  // 卓数ごとの切片（ランチ無し日／ランチ有り日）
  const M = aoaOf('マスタ'), tables = [];
  M.forEach((r, i) => { const j = r ? r.findIndex(v => t(v) === '焼肉卓数') : -1; if (j < 0) return;
    for (let k = i + 1; k < M.length; k++) { const x = M[k]; if (!x || typeof x[j] !== 'number') break; tables.push({ tables: x[j], noL: num(x[j + 1]), L: num(x[j + 2]) }); } });
  // 予算標準比（店舗×月）
  const B = aoaOf('予算標準比'), budget = {};
  const bh = B.findIndex(r => r && r.some(v => t(v) === '店舗コード'));
  if (bh >= 0) { const H = B[bh], ci = H.findIndex(v => t(v) === '店舗コード');
    for (let k = bh + 1; k < B.length; k++) { const r = B[k]; if (!r || r[ci] == null || r[ci] === '') continue; const m = {};
      H.forEach((h, j) => { const mo = typeof h === 'number' ? h : parseInt(t(h), 10); if (mo >= 1 && mo <= 12 && typeof r[j] === 'number') m[mo] = r[j]; }); budget[t(r[ci])] = m; } }
  // 店舗情報（卓数）
  const S = aoaOf('店舗情報・予算標準比'), info = {};
  const sh = S.findIndex(r => r && r.some(v => t(v) === '店舗コード') && r.some(v => t(v) === '卓数'));
  if (sh >= 0) { const H = S[sh].map(t), ci = H.indexOf('店舗コード'), ti = H.indexOf('卓数'), ni = H.indexOf('店舗名'), fi = H.indexOf('フラグ'), vi = H.indexOf('変数');
    for (let k = sh + 1; k < S.length; k++) { const r = S[k]; if (!r || r[ci] == null || r[ci] === '') continue;
      const flag = fi >= 0 ? t(r[fi]) : '', per = vi >= 0 && typeof r[vi] === 'number' ? r[vi] : null;
      info[t(r[ci])] = { tables: num(r[ti]), name: ni >= 0 ? t(r[ni]).replace(/^焼肉きんぐ/, '') : '', flag, perCust: per }; } }
  // 祝日（カレンダーマスタの曜日が「祝」の日。会社の休日扱いの日を含む）
  const holidays = [];
  aoaOf('カレンダーマスタ').forEach(r => { if (!r) return; const j = r.findIndex(v => t(v) === '祝'); if (j > 0) { const d = toDate(r[j - 1]); if (d) holidays.push(+d); } });
  // 係数（原本シートの値。なければ既定値）
  const O = aoaOf('原本'), near = (label, dx) => { for (const r of O) { if (!r) continue; const j = r.findIndex(v => t(v) === label); if (j >= 0 && typeof r[j + dx] === 'number') return r[j + dx]; } return null; };
  const k = { perCust: near('変数', 1) ?? 0.33, roboNoL: near('L無し', 1) ?? 1.38, roboL: near('Lあり', 1) ?? 4.14, auto: near('自動案内係数', 1) ?? -0.007 };
  // レーン店（特急レーン）用のブック：店舗情報に「変数」（客数1人あたりの時間）があり、式は 切片＋客数×変数
  const lane = Object.values(info).some(x => x.perCust != null);
  return { kind: lane ? 'lane' : 'normal', tables, budget, info, holidays, k, date: Date.now() };
}
/** 通常店とレーン店の標準比マスタを1つにまとめる（どちらか片方だけでもよい） */
function combineStd(normal, lane) {
  if (!normal && !lane) return null;
  const base = normal || lane, info = {};
  Object.entries((normal || {}).info || {}).forEach(([c, x]) => { info[c] = { ...x, lane: false }; });
  Object.entries((lane || {}).info || {}).forEach(([c, x]) => { if (x.perCust != null && /特急|レーン/.test(x.flag || '')) info[c] = { ...(info[c] || {}), ...x, lane: true }; else if (!info[c]) info[c] = { ...x, lane: false }; });
  return {
    tables: normal ? normal.tables : [], laneTables: lane ? lane.tables : [],
    budget: { ...((lane || {}).budget || {}), ...((normal || {}).budget || {}) },
    info, holidays: [...new Set([...((normal || {}).holidays || []), ...((lane || {}).holidays || [])])], k: normal ? normal.k : base.k,
    hasNormal: !!normal, hasLane: !!lane,
  };
}
// 店舗設定の初期値（利用者の指定：自動案内あり・T8は2台）。店舗ごとに保存した設定があればそちらを使う
const STD_DEFAULT = { lunchWd: false, lunchHd: true, auto: true, t8: 2, hoursWd: 6, hoursHd: 12 };
const STD_KEYS = ['tables', 'hoursWd', 'hoursHd', 'lunchWd', 'lunchHd'];
const STD_LABEL = { tables: '卓数', hoursWd: '営業時間 平日', hoursHd: '営業時間 休日', lunchWd: '平日ランチ営業', lunchHd: '休日ランチ営業' };
const stdVal = (k, v) => typeof v === 'boolean' ? (v ? '○' : '×') : /^hours/.test(k) ? v + 'h' : String(v);
/** 1日の標準時間（見込君「原本」シートの式と同じ）。type：1＝平日、2＝土日祝 */
function stdHours(cust, type, st, tables, M, lane) {
  const rows = lane ? M.laneTables : M.tables; if (!rows || !rows.length || !tables) return null;
  const tk = Math.min(Math.max(Math.round(tables), rows[0].tables), rows[rows.length - 1].tables);
  const row = rows.find(r => r.tables === tk) || rows[0];
  const lunch = type === 1 ? st.lunchWd : st.lunchHd;
  const adj = type === 1 ? ((st.lunchWd ? st.hoursWd - 12 : st.hoursWd - 6) * 2) : (st.hoursHd - 12) * 2;
  // レーン店：切片＋客数×変数（ロボ控除・自動案内なし）
  if (lane) return (st.perCust || 0) * cust + (lunch ? row.L : row.noL) + adj;
  let h = M.k.perCust * cust + (lunch ? row.L : row.noL) + adj - (lunch ? M.k.roboL : M.k.roboNoL) * st.t8;
  // 自動案内（原本の式どおり、平日のランチ営業日は控除しない）
  if (st.auto && !(type === 1 && st.lunchWd)) h += cust * 0.9 * M.k.auto;
  return h;
}
/** 店舗の標準比：確定日までは実績（客数＝売上集計表、時間＝タイムカード）、以降は客数見込みと勤務予定 */
/**
 * 店舗の標準比（日別）
 * 客数：過ぎた日は実績、これからの日は店長の客数予測（なければ客数見込み）
 * 労働時間：過ぎた日は実績（売上集計表、なければタイムカード）、これからの日は計画（売上集計表の労働時間日別予測、なければ勤務スケジュール）
 * あわせて「計画標準比」＝計画労働時間÷店長の客数予測からの標準時間（過ぎた日も含め、計画がどうだったか）
 */
function analyzeStd(s, lab, L, std, settings, salesLast, rows) {
  if (!std) return null;
  rows = rows || [];
  const info = std.info[s.code] || {}, set = settings && settings[s.code];
  const lane = !!info.lane;
  // 店舗設定：保存した設定 ＞ 店舗マスタ（卓数・営業時間・ランチ営業）＞ 初期値。卓数は 保存 ＞ 店舗マスタ ＞ 標準比マスタ
  const ms = s.mset || null;
  const st = { ...STD_DEFAULT, ...(ms || {}), ...(set || {}) }, tables = (set && set.tables) || (ms && ms.tables) || info.tables;
  if (lane) st.perCust = info.perCust;
  if (!tables) return { missing: true };
  if (lane ? !(std.laneTables && std.laneTables.length) : !(std.tables && std.tables.length)) return { missing: true, need: lane ? 'lane' : 'normal' };
  const base = lab ? lab.days[0].date : rows.length ? rows[0].date : null; if (!base) return null;
  const y = base.getFullYear(), mo0 = base.getMonth(), N = new Date(y, mo0 + 1, 0).getDate();
  const hol = new Set(std.holidays);
  const typeOf = date => hol.has(+date) || date.getDay() === 0 || date.getDay() === 6 ? 2 : 1;
  const rowOf = {};
  rows.forEach(r => { const k = r.date.getDate(), o = (rowOf[k] = rowOf[k] || { cust: 0, custFc: 0, sales: 0, minAct: 0, minPlan: 0 }); o.cust += r.cust || 0; o.custFc += r.custFc || 0; o.sales += r.sales || 0; o.minAct += r.minAct || 0; o.minPlan += r.minPlan || 0; });
  const estCust = {}; if (s.fc) s.fc.days.forEach(d => { estCust[d.date.getDate()] = d.custFc; });
  const days = [];
  for (let n = 1; n <= N; n++) {
    const date = new Date(y, mo0, n), type = typeOf(date), row = rowOf[n] || {}, ld = lab ? lab.days[n - 1] : null;
    const sh = c => c != null ? stdHours(c, type, st, tables, std, lane) : null;
    const salesDone = n <= salesLast && row.sales > 0;
    const custAct = salesDone ? row.cust : null;
    const mgrFc = row.custFc > 0, custFc = mgrFc ? row.custFc : (estCust[n] ?? null);
    const actH = row.minAct > 0 ? row.minAct / 60 : (ld && ld.done ? ld.mins / 60 : null);
    const planFromSum = row.minPlan > 0, planH = planFromSum ? row.minPlan / 60 : (ld && !ld.done && ld.mins > 0 ? ld.mins / 60 : null);
    const done = salesDone && actH != null;
    const hours = done ? actH : (planH ?? 0);
    const cust = done ? custAct : custFc;
    const stdFc = sh(custFc), stdA = sh(custAct);
    days.push({ date, type, cust, custEst: !done, custFc, custAct, mgrFc, hours, planH, actH, planSrc: planFromSum ? 'plan' : planH != null ? 'sched' : null,
      done, est: !done && !planFromSum && !!(ld && ld.est), std: sh(cust), stdFc, stdA,
      rPlan: planH != null && stdFc ? planH / stdFc : null, rAct: done && stdA ? actH / stdA : null, noPlan: !done && !(hours > 0) });
  }
  // 着地：実績の日＋計画（予定）のある日。計画のない日は除く
  const ok = days.filter(d => d.std != null && (d.done || d.hours > 0));
  const past = ok.filter(d => d.done), all = ok;
  const H = ds => sum(ds, d => d.hours), SH = ds => sum(ds, d => d.std), C = ds => sum(ds, d => d.cust);
  const mo = mo0 + 1, br = (std.budget[s.code] || {})[mo] ?? null;
  const landStd = SH(all), landH = H(all);
  const r = {
    settings: st, custom: !!set, fromMaster: !set && !!ms, mset: ms, seats: s.seats || null, tables, lane, budgetRate: br, days,
    masterDiff: set && ms ? STD_KEYS.filter(k => ms[k] != null && set[k] != null && ms[k] !== set[k]).map(k => ({ k, set: set[k], master: ms[k] })) : [],
    cutStd: SH(past), cutHours: H(past), cutCust: C(past), cutRate: SH(past) ? H(past) / SH(past) : null,
    landStd, landHours: landH, landCust: C(all), landRate: landStd ? landH / landStd : null,
    remDays: days.filter(d => !d.done && d.hours > 0).length, noPlanDays: days.filter(d => d.noPlan).length, complete: ok.length === days.length,
  };
  // 計画標準比（店長の客数予測と計画労働時間で、月を通して）
  const pd = days.filter(d => d.planSrc === 'plan' && d.stdFc);
  r.planDays = pd.length; r.planHours = sum(pd, d => d.planH); r.planStd = sum(pd, d => d.stdFc); r.planRate = r.planStd ? r.planHours / r.planStd : null;
  r.mgrDays = days.filter(d => d.mgrFc).length;
  // 客数予測の当たり具合（過ぎた日）
  const acc = days.filter(d => d.done && d.mgrFc && d.custAct != null);
  const accR = ds => ds.length && sum(ds, d => d.custFc) ? sum(ds, d => d.custAct) / sum(ds, d => d.custFc) : null;
  r.fcAcc = acc.length ? { n: acc.length, ratio: accR(acc), wd: accR(acc.filter(d => d.type === 1)), we: accR(acc.filter(d => d.type === 2)) } : null;
  // 予算標準比を超える計画の日（これからの日）
  if (br != null) r.overDays = days.filter(d => !d.done && d.rPlan != null && d.rPlan > br).map(d => ({ date: d.date, rPlan: d.rPlan, overH: d.planH - d.stdFc * br })).sort((a, b) => b.overH - a.overH);
  // 予算標準比との差：目標時間＝標準時間×予算標準比
  // 実績（確定日まで）の時間差：実績の労働時間 − 実績の標準時間×予算標準比
  if (br != null && r.cutStd) r.cutOver = r.cutHours - r.cutStd * br;
  if (br != null) { r.target = landStd * br; r.over = landH - r.target; r.overCost = r.over > 0 && lab && lab.avgWage ? r.over * lab.avgWage : null; }
  // 週別（月曜始まり）
  const wk = {}; ok.forEach(d => { const w = Math.floor((d.date.getDate() - 1 + ((new Date(d.date.getFullYear(), d.date.getMonth(), 1).getDay() + 6) % 7)) / 7); (wk[w] = wk[w] || []).push(d); });
  // 平日・土日祝別（標準時間の区分と同じ：土日と祝日＝土日祝）
  r.byType = [[1, '平日'], [2, '土日祝']].map(([ty, name]) => {
    const ds = ok.filter(d => d.type === ty), dp = ds.filter(d => d.done), pp = days.filter(d => d.type === ty && d.planSrc === 'plan' && d.stdFc);
    return { type: ty, name, days: ds.length, doneDays: dp.length, cutStd: SH(dp), cutHours: H(dp), cutRate: SH(dp) ? H(dp) / SH(dp) : null,
      landStd: SH(ds), landHours: H(ds), landRate: SH(ds) ? H(ds) / SH(ds) : null, planStd: sum(pp, d => d.stdFc), planHours: sum(pp, d => d.planH), planRate: sum(pp, d => d.stdFc) ? sum(pp, d => d.planH) / sum(pp, d => d.stdFc) : null,
      cutCust: C(dp) };
  });
  r.weeks = Object.keys(wk).sort((a, b) => a - b).map(w => { const ds = wk[w]; return { from: ds[0].date, to: ds[ds.length - 1].date, n: ds.length, cust: C(ds), std: SH(ds), hours: H(ds), rate: SH(ds) ? H(ds) / SH(ds) : null, done: ds.every(d => d.done), mixed: ds.some(d => d.done) && ds.some(d => !d.done) }; });
  return r;
}
/**
 * 店長へのヒアリング：これからの日で、計画労働時間が「店長の客数予測からの標準時間×予算標準比」を大きく超える日（平日 wd 時間以上・土日祝 we 時間以上）
 * stores＝分析結果の店（s.std＝analyzeStd の結果）、today＝この日以降だけ。戻り値 [{ code, name, br, days: [{ d, w, type, custFc, mgrFc, planH, target, over }] }]
 */
function laborHearingList(stores, today, opt) {
  const o = opt || {}, wdH = o.wd != null ? o.wd : 5, weH = o.we != null ? o.we : 10, t0 = new Date(today.getFullYear(), today.getMonth(), today.getDate());
  const r1 = v => Math.round(v * 10) / 10, ymd = d => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
  return (stores || []).filter(s => s.std && s.std.days && s.std.budgetRate != null).map(s => { const br = s.std.budgetRate;
    const days = s.std.days.filter(d => !d.done && d.date >= t0 && d.planH != null && d.stdFc).map(d => ({ d, over: d.planH - d.stdFc * br })).filter(x => x.over >= (x.d.type === 2 ? weH : wdH))
      .map(({ d, over }) => ({ d: ymd(d.date), w: d.date.getDay(), type: d.type, custFc: Math.round(d.custFc || 0), mgrFc: !!d.mgrFc, planH: r1(d.planH), target: r1(d.stdFc * br), over: r1(over) }));
    return { code: s.code, name: s.name, br, days }; });
}
/** タイムカード・勤務スケジュールがないとき、売上集計表の労働時間（実績・日別予測）から労働時間の形を作る */
function laborFromSummary(rows, lastDate) {
  if (!rows.some(r => r.minAct > 0 || r.minPlan > 0)) return null;
  const y = rows[0].date.getFullYear(), mo = rows[0].date.getMonth(), N = new Date(y, mo + 1, 0).getDate();
  const cut = lastDate.getMonth() === mo && lastDate.getFullYear() === y ? Math.max(0, ...rows.filter(r => r.minAct > 0 && r.date <= lastDate).map(r => r.date.getDate())) : 0;
  const codes = [...new Set(rows.map(r => r.code))];
  const stores = codes.map(code => {
    const rs = rows.filter(r => r.code === code), name = rs[0].name;
    const days = [];
    for (let d = 1; d <= N; d++) {
      const date = new Date(y, mo, d), xs = rs.filter(r => r.date.getDate() === d), dt = xs[0] ? xs[0].dt : dtOfDate(date), done = d <= cut;
      days.push({ date, dt, done, mins: sum(xs, r => done ? r.minAct : r.minPlan), staffMins: sum(xs, r => done ? r.staffAct : r.staffPlan), cost: 0, ot: 0, night: 0 });
    }
    // 計画のない日（これから）は、同じ曜日区分の実績平均で補う
    const dd = days.filter(d => d.done && d.mins > 0);
    days.filter(d => !d.done && !d.mins).forEach(d => { const same = dd.filter(x => x.dt === d.dt), use = same.length ? same : dd; if (use.length) { d.est = true; d.mins = sum(use, x => x.mins) / use.length; d.staffMins = sum(use, x => x.staffMins) / use.length; } });
    const past = days.filter(d => d.done), fut = days.filter(d => !d.done);
    const o = { code, name, cut, N, days, people: [], mins: sum(past, d => d.mins), staffMins: sum(past, d => d.staffMins), cost: 0, planMins: sum(fut, d => d.mins), planStaffMins: sum(fut, d => d.staffMins), planCost: 0,
      estDays: fut.filter(d => d.est).length, avgWage: null, noWage: 0, wageless: false, alerts: [] };
    o.landMins = o.mins + o.planMins; o.landCost = 0;
    return o;
  }).filter(s => s.landMins > 0);
  const T = k => sum(stores, s => s[k] || 0);
  const area = { mins: T('mins'), staffMins: T('staffMins'), planStaffMins: T('planStaffMins'), cost: 0, planMins: T('planMins'), planCost: 0, landMins: T('landMins'), landCost: 0, estDays: Math.max(0, ...stores.map(s => s.estDays)), noWage: 0, wageless: 0, wagelessNames: [], alerts: [], cut, N };
  return { stores, area, cut, N, y, mo, hasSchedule: false, hasTimecard: false, hasWage: false, fromSummary: true };
}
const TRAIN_H = 17; // 新規採用1人あたりのトレーニング時間（固定）
const p0 = v => v == null ? '－' : (v * 100).toFixed(1) + '%';
function stdLines(x, ctx) {
  if (!x) return [];
  if (x.missing) return [{ t: x.need === 'lane' ? '・標準比：特急レーン店のため、レーン店用の標準比マスタを読み込むと計算します。' : x.need === 'normal' ? '・標準比：通常店用の標準比マスタを読み込むと計算します。' : '・標準比：卓数がわからないため計算できません（標準比マスタに店舗がないか、店舗設定で卓数を入れてください）。', d: false }];
  const out = [];
  let t;
  if (!x.cutHours) t = `・標準比${x.lane ? '（特急レーン店）' : ''}：勤務予定どおりなら${p0(x.landRate)}（客数見込み${Math.round(x.landCust).toLocaleString('ja-JP')}人×勤務予定${hrs0(x.landHours * 60)}、人時来客${x.landHours ? (x.landCust / x.landHours).toFixed(2) : '－'}）`;
  else { t = `・標準比${x.lane ? '（特急レーン店）' : ''}：実績${p0(x.cutRate)}`;
    if (x.remDays) t += `、着地見込み${p0(x.landRate)}（残り${x.remDays}日は${x.mgrDays ? '店長の客数予測×計画労働時間' : '客数見込み×勤務予定'}）`; }
  const hd = h => `${h >= 0 ? '+' : '▲'}${hrs0(Math.abs(h) * 60)}`;
  if (x.budgetRate != null) t += `。予算標準比${p0(x.budgetRate)}${x.cutOver != null ? `（時間にすると実績は${hd(x.cutOver)}${x.remDays && x.over != null ? `、着地見込みは${hd(x.over)}` : ''}）` : x.remDays && x.over != null ? `（時間にすると着地見込みは${hd(x.over)}）` : ''}`;
  out.push({ t: t + '。', d: false });
  if (x.byType) {
    const bt = x.byType.filter(b => b.days), fx = b => x.cutHours ? `${p0(b.cutRate)}${b.landRate != null && x.remDays ? `（着地${p0(b.landRate)}）` : ''}` : p0(b.landRate);
    if (bt.length === 2) {
      let u = `　平日・土日祝別：平日${fx(bt[0])}、土日祝${fx(bt[1])}`;
      const a = x.cutHours ? bt[0].cutRate : bt[0].landRate, b = x.cutHours ? bt[1].cutRate : bt[1].landRate;
      if (a != null && b != null && Math.abs(a - b) >= 0.05) u += `。${a > b ? '平日' : '土日祝'}の方が${Math.abs((a - b) * 100).toFixed(1)}pt高く、標準に対して人時が多い（${a > b ? '平日' : '土日祝'}のシフトが削減の候補）`;
      out.push({ t: u + '。', d: false });
    }
  }
  if (x.budgetRate != null && x.remDays) {
    if (x.over > 0) out.push({ t: `　予算標準比に収めるには、${x.cutHours ? '残り' : ''}${x.remDays}日で${hrs0(x.over * 60)}（1日${(x.over / x.remDays).toFixed(1)}h）の削減が必要${x.overCost ? `（雑給換算で約${man(x.overCost)}）` : ''}。`, d: false });
    else out.push({ t: `　勤務予定どおりなら予算標準比内（余裕${hrs0(-x.over * 60)}）。`, d: false });
  }
  // 店長の計画（客数予測と計画労働時間）
  if (x.planDays) {
    let t2 = `・計画標準比（店長の客数予測×計画労働時間、${x.planDays}日分）：${p0(x.planRate)}`;
    if (x.budgetRate != null && x.overDays) t2 += x.overDays.length ? `。これからの日で予算標準比${p0(x.budgetRate)}を超える計画が${x.overDays.length}日（${x.overDays.slice(0, 4).map(d => `${md(d.date)}(${WEEKDAYS[(d.date.getDay() + 6) % 7]})${p0(d.rPlan)}・+${d.overH.toFixed(1)}h`).join('、')}${x.overDays.length > 4 ? ' ほか' : ''}）` : '';
    out.push({ t: t2 + '。', d: false });
  }
  // 客数予測差＝実際の客数÷店長の客数予測−1（▲＝予測より少ない）
  const fd = v => v == null ? '－' : `${v >= 1 ? '+' : '▲'}${Math.abs((v - 1) * 100).toFixed(1)}%`;
  if (x.fcAcc) out.push({ t: `　客数予測差${fd(x.fcAcc.ratio)}（平日${fd(x.fcAcc.wd)}、土日祝${fd(x.fcAcc.we)}）。`, d: false });
  if (x.noPlanDays) out.push({ t: `　※計画の労働時間がない${x.noPlanDays}日は着地見込みに含めていません。`, d: true });
  const bad = x.weeks.filter(w => w.n >= 3 && w.rate != null && w.rate >= 1.05).sort((a, b) => b.rate - a.rate)[0];
  if (bad) out.push({ t: `　週別で最も高いのは${md(bad.from)}〜${md(bad.to)}の${p0(bad.rate)}${bad.done ? '' : '（見込みを含む）'}。`, d: true });
  if (x.fromMaster) { if (!x.lane) out.push({ t: `　※卓数・営業時間・ランチ営業は店舗マスタから自動で入れています。T8台数・自動案内は初期値（T8 ${x.settings.t8}台・自動案内${x.settings.auto ? 'あり' : 'なし'}）です。`, d: true }); }
  else if (!x.custom) out.push({ t: `　※店舗設定（ランチ営業・${x.lane ? '' : 'T8台数・'}営業時間${x.lane ? '' : '・自動案内'}）が初期値のままです。「人」タブの店舗詳細で確認してください。`, d: true });
  if (x.masterDiff && x.masterDiff.length) out.push({ t: `　※保存した店舗設定が店舗マスタと違います：${x.masterDiff.map(d => `${STD_LABEL[d.k]} 設定${stdVal(d.k, d.set)}・マスタ${stdVal(d.k, d.master)}`).join('、')}。営業時間が変わった場合は「人」タブの店舗詳細で直してください。`, d: true });
  return out;
}

/* ===== 採用・定着（タイムカード・時給データを月ごとに積み上げて分析） ===== */
const ymOf = d => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}`;
const ymIdx = ym => { const [y, m] = ym.split('-').map(Number); return y * 12 + m - 1; };
const ymTxt = ym => `${+ym.slice(0, 4)}年${+ym.slice(5)}月`;
/** タイムカード → 月の個人別まとめ（履歴として保存する小さな形） */
function tcSummary(tc) {
  if (!tc.length) return null;
  const ym = ymOf(tc[0].date), by = {};
  tc.filter(r => r.done).forEach(r => { const p = (by[r.emp] = by[r.emp] || { e: r.emp, n: r.name, c: r.code, s: r.staff ? 1 : 0, m: 0, d: 0, o: 0 }); p.m += r.labor; p.d++; p.o += r.ot; });
  // 確定日（その月の実績の最終日）
  const last = Math.max(0, ...tc.filter(r => r.done).map(r => r.date.getDate()));
  return { ym, last, days: new Date(tc[0].date.getFullYear(), tc[0].date.getMonth() + 1, 0).getDate(), recs: Object.values(by), at: Date.now() };
}
/** 時給データ → 月のスナップショット（対象店舗の人だけ） */
function wageSnapshot(wage, codes, fallbackYm) {
  if (!wage.length) return null;
  const ym = wage[0].ym || fallbackYm;
  const recs = wage.filter(w => !codes || codes.has(w.code)).map(w => ({ e: w.emp, c: w.code, n: w.name, h: w.hire, l: w.leave, st: w.status, w: w.wage }));
  return { ym, recs, at: Date.now() };
}
/** 履歴をまとめる（同じ月は新しいもので置き換え） */
function mergeHistory(H, add) {
  // キーは「年月」または「年月|エリア」（ウェブアプリではエリアごとに保存する）
  const out = { tc: { ...((H || {}).tc || {}) }, wage: { ...((H || {}).wage || {}) }, nps: { ...((H || {}).nps || {}) } };
  const key = x => x.ym + (x.area ? '|' + x.area : '');
  ((add || {}).tc || []).forEach(x => { if (x && x.ym) out.tc[key(x)] = x; });
  ((add || {}).wage || []).forEach(x => { if (x && x.ym) out.wage[key(x)] = x; });
  ((add || {}).nps || []).forEach(x => { if (x && x.ym) out.nps[key(x)] = x; });
  return out;
}
/** 年月ごとにまとめ直す（エリアごとの分をつなげる） */
function byMonth(obj) {
  const out = {};
  Object.values(obj || {}).forEach(x => { const o = (out[x.ym] = out[x.ym] || { ym: x.ym, recs: [], seen: new Set(), last: x.last, days: x.days }); if (x.last != null) o.last = Math.min(o.last ?? x.last, x.last); x.recs.forEach(r => { const k = r.e + '@' + r.c; if (!o.seen.has(k)) { o.seen.add(k); o.recs.push(r); } }); });
  return out;
}
const TENURE = [
  { key: 't0', label: '1か月未満', test: k => k === 0 },
  { key: 't1', label: '1か月〜半年', test: k => k >= 1 && k <= 5 },
  { key: 't2', label: '半年〜1年', test: k => k >= 6 && k <= 11 },
  { key: 't3', label: '1年以上', test: k => k >= 12 },
];
const RAMP = [[0, 0, '入社月'], [1, 1, '2か月目'], [2, 2, '3か月目'], [3, 3, '4か月目'], [4, 5, '5〜6か月目'], [6, 8, '7〜9か月目'], [9, 11, '10〜12か月目'], [12, 23, '2年目'], [24, 999, '3年目以降']];
const RISK_WARN = 0.7, RISK_HIGH = 0.5;
/**
 * 勤務期間別の労働時間・戦力化・退社リスク（パートのみ。社員は入社日がないため対象外）
 * H：履歴 {tc:{ym:{recs}}, wage:{ym:{recs}}}、cur：当月の勤怠分析（見込みに使う）
 */
function analyzeTenure(H0, cur, opt) {
  opt = opt || {};
  const H = { tc: byMonth(H0.tc), wage: byMonth(H0.wage) };
  const pick = opt.pick, months = Object.keys(H.tc || {}).sort();
  if (!months.length) return null;
  const curYm = cur ? `${cur.y}-${String(cur.mo + 1).padStart(2, '0')}` : months[months.length - 1];
  const useMonths = months.filter(m => m <= curYm);
  // 入社日・在籍：いちばん新しいスナップショットを優先
  const wMonths = Object.keys(H.wage || {}).sort();
  const info = {};
  wMonths.forEach(m => H.wage[m].recs.forEach(r => { info[r.e] = { ...(info[r.e] || {}), ...r, seen: m, first: (info[r.e] || {}).first || m }; }));
  const lastW = wMonths[wMonths.length - 1];
  // 個人ごとの月別時間（パート）
  const P = {};
  // 月の途中までしかない月（月末後に最終のタイムカードを入れていない月）は、確定日までの実績を月換算する
  const partial = {};
  useMonths.forEach(m => { const x = H.tc[m]; if (x.last && x.days && x.last < x.days) partial[m] = x.days / x.last; });
  useMonths.forEach(m => H.tc[m].recs.forEach(r => {
    if (r.s || (pick && !pick.has(r.c))) return;
    const p = (P[r.e] = P[r.e] || { emp: r.e, name: r.n, code: r.c, hrs: {}, days: {} });
    p.hrs[m] = (p.hrs[m] || 0) + r.m / 60 * (partial[m] || 1); p.days[m] = (p.days[m] || 0) + r.d * (partial[m] || 1); p.code = r.c; p.name = r.n;
  }));
  // 当月は見込み（実績の1日あたり＋予定のある日の1日あたりで月換算）
  const curRate = {};
  if (cur && curYm === months[months.length - 1]) cur.stores.forEach(st => {
    if (pick && !pick.has(st.code)) return;
    const covered = st.days.filter(d => !d.done && !d.est).length;
    st.people.filter(x => !x.staff).forEach(x => {
      const p = (P[x.emp] = P[x.emp] || { emp: x.emp, name: x.name, code: st.code, hrs: {}, days: {} });
      const span = cur.cut + covered;
      const monthEq = span ? (x.mins + x.planMins) / 60 / span * cur.N : 0;
      p.hrs[curYm] = monthEq; p.days[curYm] = span ? (x.days + x.planDays) / span * cur.N : 0; p.code = st.code;
      curRate[x.emp] = { act: cur.cut ? x.mins / 60 / cur.cut : 0, plan: covered ? x.planMins / 60 / covered : null, actDays: x.days, planDays: x.planDays, covered };
    });
  });
  // 入社日：時給資料の入社年月日。載っていない人（利用者確認：基本的に前月入社）は推定する
  //   タイムカードの履歴で前の月にいなかったことがわかれば、初めて出てきた月に入社。わからなければ「前月入社」（履歴にもっと前からいればその月）
  const hireOf = {};
  const curI = ymIdx(curYm);
  // 店舗のパートの3割以上が時給資料にいないときは、時給資料が違う（その店舗が載っていない）とみなして推定しない
  const miss = {}, tot = {};
  Object.values(P).forEach(p => { tot[p.code] = (tot[p.code] || 0) + 1; if (!(info[p.emp] && info[p.emp].h)) miss[p.code] = (miss[p.code] || 0) + 1; });
  const noWageStores = Object.keys(tot).filter(c => (miss[c] || 0) / tot[c] > 0.3);
  Object.values(P).forEach(p => {
    const i = info[p.emp];
    if (i && i.h) { hireOf[p.emp] = { h: i.h, est: false }; return; }
    if (noWageStores.includes(p.code)) return;
    const ms = Object.keys(p.hrs).filter(m => p.hrs[m] > 0).sort();
    if (!ms.length) return;
    const first = ymIdx(ms[0]), knownBefore = useMonths.some(m => ymIdx(m) === first - 1);
    const hi = knownBefore ? first : Math.min(first, curI - 1);
    hireOf[p.emp] = { h: +new Date(Math.floor(hi / 12), hi % 12, 1), est: true };
  });
  const tenureK = (emp, ym) => { const i = hireOf[emp]; if (!i) return null; const h = new Date(i.h); return ymIdx(ym) - (h.getFullYear() * 12 + h.getMonth()); };
  const band = k => k == null ? null : TENURE.findIndex(b => b.test(k));
  // 当月の勤務期間別
  const people = Object.values(P).map(p => ({ ...p, k: tenureK(p.emp, curYm), hire: hireOf[p.emp] ? hireOf[p.emp].h : null, hireEst: !!(hireOf[p.emp] && hireOf[p.emp].est), wage: info[p.emp] ? info[p.emp].w : null, cur: p.hrs[curYm] || 0 }));
  const working = people.filter(p => p.cur > 0);
  const bandStats = list => TENURE.map((b, i) => { const xs = list.filter(p => band(p.k) === i); const h = sum(xs, p => p.cur); return { key: b.key, label: b.label, n: xs.length, hours: h, avg: xs.length ? h / xs.length : null }; })
    .concat([(() => { const xs = list.filter(p => p.k == null); const h = sum(xs, p => p.cur); return { key: 'tx', label: '入社日不明', n: xs.length, hours: h, avg: xs.length ? h / xs.length : null }; })()]);
  const bands = bandStats(working);
  const total = sum(working, p => p.cur);
  bands.forEach(b => { b.share = total ? b.hours / total : null; });
  // 入社後の月数ごとの平均時間（全期間の積み上げ。当月は見込み）
  const ramp = RAMP.map(([a, b, label]) => ({ label, n: 0, h: 0 }));
  Object.values(P).forEach(p => Object.entries(p.hrs).forEach(([m, h]) => { const k = tenureK(p.emp, m); if (k == null || k < 0 || h <= 0) return; const i = RAMP.findIndex(([a, b]) => k >= a && k <= b); ramp[i].n++; ramp[i].h += h; }));
  ramp.forEach(r => { r.avg = r.n ? r.h / r.n : null; });
  // 新規採用（当月・前月入社）と退社
  const hires = people.filter(p => p.k != null && p.k <= 1).sort((a, b) => b.hire - a.hire);
  const leavers = [];
  const prevW = wMonths.filter(m => m < lastW).pop();
  if (prevW) H.wage[prevW].recs.forEach(r => { const inLast = H.wage[lastW].recs.some(x => x.e === r.e); if (!inLast && (!pick || pick.has(r.c))) leavers.push({ emp: r.e, name: r.n, code: r.c, hire: r.h, how: `時給データ（${ymTxt(lastW)}分）から外れた`, sure: true }); });
  Object.values(info).filter(i => (i.st === '退職' || i.l) && (!pick || pick.has(i.c))).forEach(i => { if (!leavers.some(x => x.emp === i.e)) leavers.push({ emp: i.e, name: i.n, code: i.c, hire: i.h, leave: i.l, how: '退職日あり', sure: true }); });
  // 勤務が2か月続けてない人（退社の可能性）
  if (useMonths.length >= 3) { const [m2, m1, m0] = useMonths.slice(-3); Object.values(P).forEach(p => { if ((p.hrs[m2] || 0) > 0 && !(p.hrs[m1] > 0) && !(p.hrs[m0] > 0) && !leavers.some(x => x.emp === p.emp)) leavers.push({ emp: p.emp, name: p.name, code: p.code, hire: info[p.emp] && info[p.emp].h, how: `${ymTxt(m1)}・${ymTxt(m0)}の勤務なし`, sure: false }); }); }
  // 当月に勤務している人は退社扱いにしない（異動・データの都合で時給データから外れた場合など）
  for (let i = leavers.length - 1; i >= 0; i--) if (P[leavers[i].emp] && (P[leavers[i].emp].hrs[curYm] || 0) > 0) leavers.splice(i, 1);
  leavers.forEach(l => { const p = P[l.emp]; l.k = l.hire ? tenureK(l.emp, curYm) : null; l.hrs = p ? p.hrs : {}; });
  // 退社した人の、辞める前の時間の変化（履歴があるときの裏付け）
  const pre = leavers.map(l => { const ms = Object.keys(l.hrs).filter(m => l.hrs[m] > 0).sort(); if (ms.length < 3) return null; const lastH = l.hrs[ms[ms.length - 1]], before = ms.slice(0, -1).map(m => l.hrs[m]); return lastH / avgOf(before); }).filter(v => v != null && isFinite(v));
  // 退社リスク：入社1年以内のパートで、当月の時間が前の月（最大3か月）の平均の70%以下／当月の予定が実績ペースの70%以下
  const risk = [];
  working.concat(people.filter(p => p.cur === 0 && Object.keys(p.hrs).length > 1)).forEach(p => {
    if (p.k == null || p.k > 11) return;
    const prevMs = useMonths.filter(m => m < curYm && (p.hrs[m] || 0) > 0 && tenureK(p.emp, m) > 0).slice(-3);
    const prevAvg = prevMs.length ? avgOf(prevMs.map(m => p.hrs[m])) : null;
    const r = curRate[p.emp];
    // ①前の月との比較 ②当月の中で、これからの予定がこれまでの実績より減っているか。低い方を使う
    const c = [];
    // 表示は月間の総労働時間で（当月見込み＝表の「見込」と同じ値）
    // 表示は月間の総労働時間と出勤日数で（今月の見込み＝表の「見込」と同じ値）
    const sg0 = (v, u) => `${v >= 0 ? '+' : '▲'}${Math.abs(Math.round(v))}${u}`;
    const curD = p.days[curYm] || 0;
    if (prevAvg) { const prevD = avgOf(prevMs.map(m => p.days[m] || 0));
      c.push({ ratio: p.cur / prevAvg, base: prevAvg, baseD: prevD, vs: `前${prevMs.length}か月平均` }); }
    if (r && r.plan != null && r.act > 0 && r.actDays >= 3 && r.covered >= 5) { const pace = r.act * cur.N, paceD = cur.cut ? r.actDays / cur.cut * cur.N : 0;
      c.push({ ratio: r.plan / r.act, base: pace, baseD: paceD, vs: 'これまでのペース' }); }
    const best = c.sort((a, b) => a.ratio - b.ratio)[0];
    const ratio = best ? best.ratio : null;
    let why = best ? `今月見込み${Math.round(p.cur)}h・${Math.round(curD)}日／${best.vs}${Math.round(best.base)}h・${Math.round(best.baseD)}日（${sg0(p.cur - best.base, 'h')}）` : '';
    // 減り方の分解：総労働時間＝出勤日数×1回あたりの時間
    //   日数の影響＝(今月の日数−比較の日数)×比較の1回あたり、1回あたりの影響＝(今月の1回あたり−比較の1回あたり)×今月の日数（合計は時間の差と一致）
    let kind = null;
    if (best && best.baseD > 0) {
      const bh = best.base / best.baseD, ch = curD > 0 ? p.cur / curD : 0;
      const effD = (curD - best.baseD) * bh, effL = (ch - bh) * curD, tot = effD + effL;
      if (tot < 0) {
        const shD = Math.min(0, effD) / Math.min(-0.01, Math.min(0, effD) + Math.min(0, effL));
        kind = curD === 0 ? 'none' : shD >= 0.7 ? 'days' : shD <= 0.3 ? 'len' : 'both';
        if (kind !== 'none') why += `。日数で${sg0(effD, 'h')}・1回あたり${bh.toFixed(1)}→${ch.toFixed(1)}hで${sg0(effL, 'h')}`;
      }
    }
    if (ratio != null && ratio <= RISK_WARN) risk.push({ ...p, ratio, why, kind, level: ratio <= RISK_HIGH ? 'high' : 'warn' });
  });
  risk.sort((a, b) => a.ratio - b.ratio);
  // 店舗別
  const byStore = {};
  working.forEach(p => { (byStore[p.code] = byStore[p.code] || []).push(p); });
  const stores = Object.entries(byStore).map(([code, xs]) => {
    const b = bandStats(xs), t = sum(xs, p => p.cur); b.forEach(x => { x.share = t ? x.hours / t : null; });
    return { code, n: xs.length, cohorts: cohortsOf(Object.values(P).filter(p => p.code === code)), estN: xs.filter(p => p.hireEst).length, bands: b, hires: hires.filter(h => h.code === code), leavers: leavers.filter(l => l.code === code), risk: risk.filter(r => r.code === code) };
  });
  const order = p => (risk.find(r => r.emp === p.emp) ? 0 : hires.some(h => h.emp === p.emp) ? 1 : 2);
  const peopleOf = code => people.filter(p => p.code === code && Object.values(p.hrs).some(h => h > 0)).sort((a, b) => order(a) - order(b) || (a.k ?? 999) - (b.k ?? 999));
  const partialMonths = Object.keys(partial).filter(m => m !== curYm);
  // 入社月ごとの推移（直近6か月の入社）：入社月を1か月目として、月ごとの平均時間と勤務している人数
  function cohortsOf(list) {
    const by = {};
    list.forEach(p => { const h = hireOf[p.emp]; if (!h) return; const d = new Date(h.h), ci = d.getFullYear() * 12 + d.getMonth(); if (ci < curI - 5 || ci > curI) return;
      (by[ci] = by[ci] || []).push(p); });
    return Object.keys(by).map(Number).sort((a, b) => b - a).map(ci => {
      const xs = by[ci], steps = [];
      for (let k = 0; ci + k <= curI; k++) {
        const ym = `${Math.floor((ci + k) / 12)}-${String((ci + k) % 12 + 1).padStart(2, '0')}`;
        if (!useMonths.includes(ym) && ym !== curYm) { steps.push({ k, ym, n: null, avg: null }); continue; }
        const ws = xs.filter(p => (p.hrs[ym] || 0) > 0);
        steps.push({ k, ym, n: ws.length, avg: ws.length ? sum(ws, p => p.hrs[ym]) / ws.length : null, proj: ym === curYm && !!Object.keys(curRate).length });
      }
      const pts = steps.filter(x => x.avg != null);
      let trend = null;
      if (pts.length >= 2) { const a = pts[pts.length - 2].avg, b = pts[pts.length - 1].avg; trend = b >= a * 1.1 ? 'up' : b <= a * 0.9 ? 'down' : 'flat'; }
      const nowN = steps.length && steps[steps.length - 1].n != null ? steps[steps.length - 1].n : null;
      return { ci, ym: `${Math.floor(ci / 12)}-${String(ci % 12 + 1).padStart(2, '0')}`, n: xs.length, est: xs.filter(p => hireOf[p.emp].est).length, steps, trend, nowN };
    });
  }
  const allPeople = Object.values(P);
  const cohorts = cohortsOf(allPeople);
  const estN = working.filter(p => p.hireEst).length;
  return { cohorts, cohortsOf, allPeople, noWageStores, estN, partialMonths, peopleOf, curYm, months: useMonths, wMonths, hasCur: !!Object.keys(curRate).length, bands, total, ramp, hires, leavers, risk, stores, preLeave: pre.length >= 3 ? { n: pre.length, ratio: avgOf(pre) } : null, n: working.length, noHire: working.filter(p => p.k == null).length };
}
function tenureLines(T, st, isArea) {
  const out = [], push = (t, d) => out.push({ t, d: !!d });
  const B = (st ? st.bands : T.bands), n = st ? st.n : T.n;
  if (!n) return [{ t: '当月に勤務したパートがいません。', d: false }];
  const b = i => B[i];
  const hh = v => v == null ? '－' : Math.round(v) + 'h';
  push(`【勤務期間別（パート${n}名、${ymTxt(T.curYm)}${T.hasCur ? '・見込みで月換算' : ''}）】${B.filter(x => x.n && x.key !== 'tx').map(x => `${x.label}${x.n}名・平均${hh(x.avg)}`).join('、')}${b(4).n ? `、入社日不明${b(4).n}名` : ''}。`);
  // 戦力化：1か月〜半年の平均が1年以上の何割か
  if (b(1).n >= 2 && b(3).n >= 2 && b(3).avg) {
    const r = b(1).avg / b(3).avg;
    push(`・戦力化：入社1か月〜半年の平均${hh(b(1).avg)}は、1年以上（${hh(b(3).avg)}）の${Math.round(r * 100)}%${r < 0.6 ? '。新しい人の時間が少なく、戦力化が進んでいない可能性' : r >= 0.9 ? '。新しい人も1年以上の人と同じくらい勤務できている' : ''}。`);
  }
  const known = b(0).hours + b(1).hours + b(2).hours + b(3).hours;
  if (known) push(`　入社1年未満の人が労働時間の${Math.round((b(0).hours + b(1).hours + b(2).hours) / known * 100)}%を担っています（入社日のわかる人のうち）。`, true);
  const estN = st ? st.estN : T.estN;
  const nw = st ? (T.noWageStores.includes(st.code) ? [st.code] : []) : T.noWageStores;
  if (nw.length) push(`　※${st ? 'この店舗' : `${nw.length}店舗`}はパートの多くが時給資料に載っていないため、入社日を推定していません（時給資料が違う可能性。入社日不明として表示）。`);
  if (estN) push(`　※時給資料に載っていない${estN}名は前月入社として推定しています（タイムカードの履歴で入社月がわかる人はその月）。次の月の時給資料を入れると正しい入社日に置き換わります。`, true);
  const hires = st ? st.hires : T.hires, leavers = st ? st.leavers : T.leavers, risk = st ? st.risk : T.risk;
  const cs = (st ? st.cohorts : T.cohorts).filter(c => c.steps.some(x => x.avg != null));
  if (cs.length) {
    const TR = { up: '順調に伸びている', flat: '横ばい', down: '減っている・注意' };
    push(`・入社月ごとの推移：${cs.slice(0, 4).map(c => `${+c.ym.slice(5)}月入社${c.n}名${c.est ? `（うち推定${c.est}）` : ''}：${c.steps.filter(x => x.avg != null).map(x => `${x.k + 1}か月目${Math.round(x.avg)}h${x.n < c.n ? `（${x.n}名）` : ''}`).join('→')}${c.trend ? `（${TR[c.trend]}）` : ''}`).join('、')}。`);
    push('　※1か月目は月の途中からの勤務を含むため少なめに出ます。当月は見込みで月換算。', true);
  }
  const nm = p => `${isArea && p.store ? p.store + '・' : ''}${p.name}`;
  if (hires.length) { const e = hires.filter(p => p.hireEst).length;
    push(`・新規採用（当月・前月入社）：${hires.length}名${e ? `（うち${e}名は時給資料に未掲載のため入社月を推定）` : ''}。${hires.slice(0, 6).map(p => `${nm(p)}${hh(p.cur)}`).join('、')}${hires.length > 6 ? ' ほか' : ''}。`); }
  if (leavers.length) push(`・退社：${leavers.filter(l => l.sure).length}名${leavers.some(l => !l.sure) ? `、退社の可能性${leavers.filter(l => !l.sure).length}名（2か月勤務なし）` : ''}（${leavers.slice(0, 6).map(l => `${nm(l)}${l.k != null ? `・入社${l.k}か月` : ''}`).join('、')}${leavers.length > 6 ? ' ほか' : ''}）。`);
  const KIND = { days: '日数が減少', len: '1回が短く', both: '日数・1回とも', none: '今月勤務なし' };
  if (risk.length) push(`・退社リスク注意（入社1年以内で、月間の労働時間が減る見込み）：${risk.slice(0, 6).map(p => `${nm(p)}（入社${p.k}か月、${Math.round(p.cur)}h・${Math.round(p.days[T.curYm] || 0)}日${p.kind ? '、' + KIND[p.kind] : ''}）`).join('、')}${risk.length > 6 ? ` ほか${risk.length - 6}名` : ''}。`);
  if (risk.length) { const kc = k => risk.filter(x => x.kind === k).length, parts = [];
    if (kc('days')) parts.push(`日数が減っている${kc('days')}名は本人の都合（掛け持ち・学業・家庭など）の可能性→面談で確認`);
    if (kc('len')) parts.push(`1回が短くなっている${kc('len')}名はシフトの組み方（短い時間の割り当て）を確認`);
    if (kc('both')) parts.push(`日数・1回とも減っている${kc('both')}名は本人の事情とシフトの両方を確認`);
    if (kc('none')) parts.push(`今月勤務のない${kc('none')}名は在籍・連絡状況を確認`);
    push(`　減り方：${parts.join('。')}。`); }
  else push('・退社リスク注意：入社1年以内で時間が大きく減っている人はいません。');
  if (T.preLeave && !st) push(`　参考：これまでに退社した${T.preLeave.n}名は、最後の月の時間がそれまでの平均の${Math.round(T.preLeave.ratio * 100)}%でした。`, true);
  if (T.partialMonths && T.partialMonths.length && !st) push(`　※${T.partialMonths.map(ymTxt).join('・')}は月の途中までのタイムカードしかないため、確定日までの実績を月換算しています（月末後に最終のタイムカードを入れると置き換わります）。`);
  if (T.months.length < 3 && !st) push(`　※履歴が${T.months.length}か月分のため、退社の判定・時間の推移は今後の積み上げで精度が上がります。`, true);
  return out;
}

/* ===== 当月の着地見込み ===== */
const dtOfDate = date => { const wd = WEEKDAYS[(date.getDay() + 6) % 7]; return wd === '土' ? '土曜' : wd === '日' ? '日祝日' : wd === '金' ? '休前日' : '平日'; };
/**
 * 残り日の予算 × ここまでの曜日区分別の予算比（売上0の日は除く）で月末の売上を見込む。
 * 曜日区分の実績が2日未満なら全体の予算比を使う。
 * 売上集計表に月末までの予算がない日は、ここまでの同じ曜日区分の平均日予算で補う（祝日は判別できない）。
 * rows：その店の当月の全行（月末までの予算行を含む）、prevRows：前年同月の全行
 */
function forecastStore(s, rows, prevRows, lastDate, monthEnd) {
  const n = monthEnd.getDate() - lastDate.getDate();
  if (n <= 0) return null;
  const done = s.daily.filter(d => d.sales > 0 && d.budget > 0);
  const rateOf = ds => { const b = sum(ds, d => d.budget); return b ? sum(ds, d => d.sales) / b : null; };
  const pace = rateOf(done);
  if (pace == null) return null;
  const typeRate = {}, avgBudget = {}, custRate = {}, avgCustB = {};
  const cDone = done.filter(d => d.custBudget > 0), cRateOf = ds => { const b = sum(ds, d => d.custBudget); return b ? sum(ds, d => d.cust) / b : null; };
  const cPace = cRateOf(cDone);
  DAYTYPES.forEach(dt => {
    const ds = done.filter(d => d.dt === dt);
    typeRate[dt] = ds.length >= 2 ? rateOf(ds) : pace;
    const cs = cDone.filter(d => d.dt === dt);
    custRate[dt] = cs.length >= 2 ? cRateOf(cs) : cPace;
    const cb = s.daily.filter(d => d.dt === dt && d.custBudget > 0);
    avgCustB[dt] = cb.length ? sum(cb, d => d.custBudget) / cb.length : 0;
    const bs = s.daily.filter(d => d.dt === dt);
    avgBudget[dt] = bs.length ? sum(bs, d => d.budget) / bs.length : (s.daily.length ? sum(s.daily, d => d.budget) / s.daily.length : 0);
  });
  const fut = {};
  rows.filter(r => r.date > lastDate).forEach(r => { const k = +r.date; (fut[k] = fut[k] || { budget: 0, custBudget: 0, salesFc: 0, custFc: 0, dt: r.dt }); fut[k].budget += r.budget; fut[k].custBudget += r.custBudget || 0; fut[k].salesFc += r.salesFc || 0; fut[k].custFc += r.custFc || 0; });
  const days = [];
  for (let d = lastDate.getDate() + 1; d <= monthEnd.getDate(); d++) {
    const date = new Date(lastDate.getFullYear(), lastDate.getMonth(), d);
    const f = fut[+date];
    const dt = f ? f.dt : dtOfDate(date);
    const budget = f ? f.budget : avgBudget[dt];
    const cb = f && f.custBudget ? f.custBudget : avgCustB[dt];
    // 客数の見込み：客数予算×ここまでの曜日区分別の客数予算比。客数予算がなければ売上見込み÷ここまでの客単価
    let custFc = cb && custRate[dt] != null ? cb * custRate[dt] : s.up ? budget * typeRate[dt] / s.up : 0;
    let fc = budget * typeRate[dt], mgr = false;
    // 店長の日別予測があればそれを使う
    if (f && f.salesFc > 0) { fc = f.salesFc; mgr = true; if (f.custFc > 0) custFc = f.custFc; else if (s.up) custFc = fc / s.up; }
    days.push({ date, dt, budget, est: !f, fc, custFc, mgr });
  }
  const remBudget = sum(days, d => d.budget), remFc = sum(days, d => d.fc);
  const monthBudget = s.budget + remBudget, landing = s.sales + remFc, need = monthBudget - s.sales;
  // 参考：前年の残り期間の実績 × ここまでの前年比
  const pRem = prevRows.filter(r => r.date.getDate() > lastDate.getDate() && r.date.getDate() <= monthEnd.getDate());
  const prevBased = s.yoy && pRem.length ? s.sales + sum(pRem, r => r.sales) * s.yoy : null;
  return {
    remDays: n, days, estDays: days.filter(d => d.est).length,
    remByType: DAYTYPES.map(dt => ({ key: dt, days: days.filter(d => d.dt === dt).length })).filter(x => x.days),
    mgrDays: days.filter(d => d.mgr).length,
    remBudget, remFc, monthBudget, landing, landDiff: landing - monthBudget, landRate: monthBudget ? landing / monthBudget : null,
    need, needPerDay: need / n, needRate: remBudget ? need / remBudget : null, pace, typeRate,
    doneSales: sum(done, d => d.sales), doneBudget: sum(done, d => d.budget), remCust: sum(days, d => d.custFc),
    prevBased, prevBasedRate: prevBased != null && monthBudget ? prevBased / monthBudget : null,
  };
}
/** 店舗の見込みを合計して全体の見込みにする */
function forecastSum(list, area) {
  const fs = list.filter(Boolean); if (!fs.length) return null;
  const f0 = fs[0];
  const remBudget = sum(fs, f => f.remBudget), remFc = sum(fs, f => f.remFc);
  const monthBudget = area.budget + remBudget, landing = area.sales + remFc, need = monthBudget - area.sales;
  const days = f0.days.map((d, i) => ({ date: d.date, dt: d.dt, est: fs.some(f => f.days[i] && f.days[i].est), mgr: fs.every(f => f.days[i] && f.days[i].mgr), budget: sum(fs, f => f.days[i] ? f.days[i].budget : 0), fc: sum(fs, f => f.days[i] ? f.days[i].fc : 0), custFc: sum(fs, f => f.days[i] ? f.days[i].custFc : 0) }));
  const pb = fs.every(f => f.prevBased != null) ? sum(fs, f => f.prevBased) : null;
  return {
    remDays: f0.remDays, days, estDays: Math.max(...fs.map(f => f.estDays)), remByType: f0.remByType, mgrDays: Math.min(...fs.map(f => f.mgrDays || 0)), mgrStores: fs.filter(f => f.mgrDays).length, nStores: fs.length,
    remBudget, remFc, monthBudget, landing, landDiff: landing - monthBudget, landRate: monthBudget ? landing / monthBudget : null,
    need, needPerDay: need / f0.remDays, needRate: remBudget ? need / remBudget : null, pace: sum(fs, f => f.doneSales) / sum(fs, f => f.doneBudget),
    prevBased: pb, prevBasedRate: pb != null && monthBudget ? pb / monthBudget : null,
  };
}

const SCOPE_NAME = { direct: '直営', fc: 'FC', all: '全店' };
const isDirect = r => /^直営/.test(r.fc || ''), isFcStore = r => /^FC/i.test(r.fc || '');
/** 店舗が対象条件に合うか（FC区分がないデータは直営/FCの区別なし） */
function matchStore(r, scope, area) {
  if (area && r.area !== area) return false;
  if (scope === 'all' || !r.fc) return true;
  return scope === 'direct' ? isDirect(r) : isFcStore(r);
}
function listAreas(rows) { return [...new Set(rows.map(r => r.area).filter(Boolean))].sort(); }
/** 営業部ごとの直営／FC／全店の店舗数 */
function scopeCounts(rows, area) {
  const cnt = sc => new Set(rows.filter(r => matchStore(r, sc, area)).map(r => r.code)).size;
  return { direct: cnt('direct'), fc: cnt('fc'), all: cnt('all'), hasFc: rows.some(r => r.fc) };
}

function analyze(curRows, prevRows, extra) {
  extra = extra || {};
  let tc = extra.tc || [], wsch = extra.ws || [], wage = extra.wage || [];
  let hourly = extra.hourly || [], pays = extra.pays || [], pPays = extra.pPays || [], menu = extra.menu || [], pMenu = extra.pMenu || [], inv = extra.inv || [];
  // 対象店舗の絞り込み：営業部、直営／FC／全店
  const scope = extra.scope || 'all', areaSel = extra.area || '';
  const hasFc = curRows.some(r => r.fc);
  const areas = listAreas(curRows);
  const pick = new Set(curRows.filter(r => matchStore(r, scope, areaSel)).map(r => r.code));
  if (!pick.size) throw new Error(`${areaSel ? areaSel + 'に' : ''}${SCOPE_NAME[scope]}の店舗がありません`);
  curRows = curRows.filter(r => pick.has(r.code));
  prevRows = prevRows.filter(r => pick.has(r.code));
  hourly = hourly.filter(r => pick.has(r.code));
  pays = pays.filter(r => pick.has(r.code));
  pPays = pPays.filter(r => pick.has(r.code));
  menu = menu.filter(r => pick.has(r.code));
  inv = inv.filter(r => pick.has(r.code));
  pMenu = pMenu.filter(r => pick.has(r.code));
  const multiArea = !areaSel && areas.length > 1;
  const areaPart = areaSel ? areaSel + '・' : multiArea ? '全営業部・' : '';
  const scopeName = hasFc ? SCOPE_NAME[scope] : '全店';
  const scopeLabel = `${areaPart}${scopeName}計`;
  const titleLabel = `${areaPart}${scopeName}`;
  if (!curRows.length) throw new Error('当月データがありません');
  // 実績のある最終日まで
  const lastDate = new Date(maxOf(curRows.filter(r => r.sales > 0).map(r => +r.date)));
  const firstDate = new Date(minOf(curRows.map(r => +r.date)));
  const cur = curRows.filter(r => r.date <= lastDate);
  const monthEnd = new Date(lastDate.getFullYear(), lastDate.getMonth() + 1, 0);
  const isFullMonth = lastDate.getDate() === monthEnd.getDate();
  // 前年は同じ日付範囲（月内の日）で比較
  const prev = prevRows.filter(r => r.date.getDate() <= lastDate.getDate());
  const fullBudget = {};
  curRows.forEach(r => { fullBudget[r.code] = (fullBudget[r.code] || 0) + r.budget; });

  const codes = [...new Set(cur.map(r => r.code))];
  const stores = codes.map(c => {
    const s = analyzeStore(cur.filter(r => r.code === c), prev.filter(r => r.code === c), monthEnd.getDate(), prevRows.filter(r => r.code === c));
    s.fullBudget = fullBudget[c] || 0;
    return s;
  }).filter(s => s.budget > 0 || s.sales > 0);
  // エリア合計
  const area = analyzeStore(cur.map(r => ({ ...r, code0: r.code, code: 'AREA', name: scopeLabel })), prev, monthEnd.getDate(), prevRows);
  area.fullBudget = Object.values(fullBudget).reduce((a, b) => a + b, 0);
  // 当月の着地見込み（月の途中のときだけ）
  stores.forEach(s => { s.fc = isFullMonth ? null : forecastStore(s, curRows.filter(r => r.code === s.code), prevRows.filter(r => r.code === s.code), lastDate, monthEnd); });
  area.fc = isFullMonth ? null : forecastSum(stores.map(s => s.fc), area);
  // 人：労働時間・雑給・残業
  let labor = null;
  const tcP = tc.filter(r => pick.has(r.code)), wsP = wsch.filter(r => pick.has(r.code));
  if (tcP.length || wsP.length) {
    const dtByDate = {}; curRows.forEach(r => { dtByDate[+r.date] = r.dt; });
    labor = analyzeLabor(tcP, wsP, wage, { pick, dtByDate });
    // 勤怠（タイムカード・勤務スケジュール）のない店（FCなど）は、売上集計表の労働時間（実績・計画）で補う
    if (labor) {
      const have = new Set(labor.stores.map(x => x.code)), rest = curRows.filter(r => !have.has(r.code));
      const ls = rest.length ? laborFromSummary(rest, lastDate) : null;
      if (ls && ls.stores.length) {
        // 時給がないので雑給は計算しない（雑給率などの合計からは除く）。労働時間は全体の合計に含める
        ls.stores.forEach(x => { x.fromSummary = true; x.wageless = true; x.wagelessNames = ['売上集計表の労働時間']; });
        labor.stores = labor.stores.concat(ls.stores); labor.summaryStores = ls.stores.length;
        const A = labor.area; ['mins', 'staffMins', 'planMins', 'landMins', 'planStaffMins'].forEach(k => { A[k] = (A[k] || 0) + sum(ls.stores, x => x[k] || 0); });
        A.wageless = (A.wageless || 0) + ls.stores.length; A.wagelessNames = (A.wagelessNames || []).concat(ls.stores.map(x => x.name));
      }
    }
  } else labor = laborFromSummary(curRows, lastDate); // タイムカードなどがなければ売上集計表の労働時間（実績・日別予測）
    const byDate = {};
  cur.forEach(r => { if (r.sales > 0 && r.budget > 0) (byDate[+r.date] = byDate[+r.date] || []).push(r); });
  // 共通の不振日：対象店の85%以上が予算比85%未満、かつ同じ曜日区分の月平均より15pt以上低い日
  const typeRate = {};
  DAYTYPES.forEach(dt => { const rs = cur.filter(r => r.dt === dt && r.sales > 0); const b = sum(rs, r => r.budget); typeRate[dt] = b ? sum(rs, r => r.sales) / b : 1; });
  const commonWeak = Object.entries(byDate).filter(([, rs]) => rs.length >= 3
      && rs.filter(r => r.sales / r.budget < 0.85).length / rs.length >= 0.85
      && sum(rs, r => r.sales) / sum(rs, r => r.budget) <= typeRate[rs[0].dt] - 0.15)
    .map(([k, rs]) => ({ date: new Date(+k), wd: rs[0].wd, dt: rs[0].dt, rate: sum(rs, r => r.sales) / sum(rs, r => r.budget) }));
  stores.forEach(s => { s.__prevRows = prev.filter(r => r.code === s.code); enrichStore(s, cur, hourly, pays, lastDate, pPays); delete s.__prevRows; });
  // エリア直営平均の人時売上（区分×時間帯）
  const withLabor = stores.filter(s => s.laborGrid);
  const areaLabor = withLabor.length ? DAYTYPES.map((_, ti) => BANDS.map((_, bi) => ({ sales: sum(withLabor, s => s.laborGrid[ti][bi].sales), labor: sum(withLabor, s => s.laborGrid[ti][bi].labor) }))) : null;
  if (pays.length) {
    area.code = 'AREA';
    enrichStore(area, [], [], pays.map(p => ({ ...p, code: 'AREA' })), lastDate, pPays.map(p => ({ ...p, code: 'AREA' })));
    // PayPay：営業内訳詳細表のある店だけで（組数もその店の分）
    const pc = new Set(stores.filter(s => s.paypay).map(s => s.code));
    if (pc.size) { area.paypay = payAgg(pays.filter(p => p.pay && pc.has(p.code)), cur.filter(r => pc.has(r.code)), pPays.filter(p => p.pay && pc.has(p.code)), prev.filter(r => pc.has(r.code)), lastDate); area.paypay.n = pc.size; }
  }
  area.laborStores = withLabor.length;
  // メニュー別：店舗ごとの1人あたり指標と、対象店平均（ベンチマーク）
  // 原価管理表（正式な原価率理論差）
  stores.forEach(s => { s.inv = inv.find(r => r.code === s.code) || null; });
  // 当月の在庫の動き：月初在庫＝前月の棚卸分析表の当月棚卸高。当月の棚卸がまだない（月の途中など）ときだけ
  const prevInv = (extra.prevInv || []).filter(r => pick.has(r.code));
  const stockOf = (x, open) => {
    if (open == null || x.inv || !(x.buy || x.cost)) return null;
    const use = x.cost || 0, loss = x.loss || 0, now = open + (x.buy || 0) - use - loss;
    const out = { open, buy: x.buy || 0, use, loss, now, delta: now - open };
    if (x.fc && x.sales) { // 月末までの見込み：着地売上（値引前）×理論原価率・ロス率
      const landPre = x.fc.landing * ((x.preSales || x.sales) / x.sales), rate = x.costRate || 0, lr = x.lossRate || 0;
      out.landPre = landPre; out.monthUse = landPre * rate; out.monthLoss = landPre * lr;
      out.remainBuy = out.monthUse + out.monthLoss - out.buy; out.remDays = x.fc.remDays;
    }
    return out;
  };
  stores.forEach(s => { const p = prevInv.find(r => r.code === s.code); s.stock = p ? stockOf(s, p.close) : null; });
  { const ws = stores.filter(s => s.stock); if (ws.length) { const T = k => sum(ws, s => s.stock[k] || 0); area.stock = { open: T('open'), buy: T('buy'), use: T('use'), loss: T('loss'), now: T('now'), delta: T('delta'), n: ws.length, remainBuy: ws.every(s => s.stock.remainBuy != null) ? T('remainBuy') : null, remDays: ws[0].stock.remDays }; } }
  // 損益の予算（直営のみ）：値引後原価率・原価予算差（確定月は実績、月の途中は見込み）
  const plRows = extra.pl || [];
  if (plRows.length) {
    // 値引率の予算（損益の値引額÷値引後売上の予算）
    stores.forEach(s => { const p = plRows.find(r => r.code === s.code), mo = p && p.months[plYm(lastDate)], B = mo && mo.budget; s.discBudget = B && B.sales && B.disc ? B.disc / B.sales : null; s.discBudgetAmt = B ? B.disc : null; s.discBudgetSales = B ? B.sales : null; });
    { const xs = stores.filter(s => s.discBudget != null); if (xs.length) { area.discBudget = sum(xs, s => s.discBudgetAmt) / sum(xs, s => s.discBudgetSales); area.discBudgetN = xs.length; area.discActN = sum(xs, s => s.disc) / sum(xs, s => s.sales); } }
    stores.forEach(s => { s.lastDate = lastDate; const p = plRows.find(r => r.code === s.code); s.plc = p ? plCost(s, p, prevInv.find(r => r.code === s.code), isFullMonth) : null; delete s.lastDate; });
    const wp = stores.filter(s => s.plc && s.plc.mode !== 'none' && s.plc.sales);
    if (wp.length) area.plc = plSum(wp.map(s => s.plc));
  }
  const withInv = stores.filter(s => s.inv);
  if (withInv.length) {
    const T = (f) => sum(withInv, s => f(s.inv));
    const pre = T(i => i.preSales), cost = T(i => i.cost), th = T(i => i.theory * i.preSales), loss = T(i => i.loss);
    area.inv = { preSales: pre, cost, preRate: cost / pre, theory: th / pre, gap: (cost - th) / pre, gapAmt: cost - th, lossPre: loss / pre, gapExLoss: (cost - th - loss) / pre, open: T(i => i.open), close: T(i => i.close), n: withInv.length };
    const catSum = {}; withInv.forEach(s => s.inv.cats.forEach(c => { catSum[c.cat] = (catSum[c.cat] || 0) + c.cost; }));
    area.inv.catRate = Object.fromEntries(Object.entries(catSum).map(([k, v]) => [k, v / pre]));
  }
  // 店舗情報（経営企業名・担当AM）を付ける
  const master = extra.master && extra.master.length ? Object.fromEntries(extra.master.map(m => [m.code, m])) : null;
  if (master) stores.forEach(s => { const m = master[s.code]; if (m) { s.company = m.company; s.am = m.am; s.block = m.block; s.isNew = !!m.isNew; s.openMonths = m.months == null ? null : m.months; s.mset = m.mset || null; s.seats = m.seats || null; } });
  setExYoy(area, stores);
  // 理論差（概算）＝仕入率−理論原価率
  const setGap = s => { s.gapRate = s.buyRate != null && s.costRate != null ? s.buyRate - s.costRate : null; s.pGapRate = s.pBuyRate != null && s.pCostRate != null ? s.pBuyRate - s.pCostRate : null; };
  stores.concat([area]).forEach(setGap);
  // 既存店だけの集計（新店を除く）：前年と比べる分析（曜日区分・時間帯・客数前年比・原価の前年差など）は、前年の実績が少ない新店を入れずに見る
  const exOf = ss => { const nw = ss.filter(s => s.isNew), ex = ss.filter(s => !s.isNew); if (!nw.length || !ex.length) return null;
    const cs = new Set(ex.map(s => s.code));
    const e = analyzeStore(cur.filter(r => cs.has(r.code)).map(r => ({ ...r, code0: r.code, code: 'EX', name: '既存店' })), prev.filter(r => cs.has(r.code)), monthEnd.getDate(), prevRows.filter(r => cs.has(r.code)));
    setGap(e); e.n = ex.length; e.newN = nw.length; e.newNames = nw.map(s => String(s.name || '').replace(/^焼肉きんぐ/, '')); e.codes = [...cs]; return e; };
  area.ex = exOf(stores);
  const withGap = stores.filter(s => s.gapRate != null);
  area.benchGapRate = withGap.length ? (sum(withGap, s => s.buy) - sum(withGap, s => s.cost)) / sum(withGap, s => s.preSales) : null;
  const withLoss = stores.filter(s => s.lossRate != null);
  area.benchLossRate = withLoss.length ? sum(withLoss, s => s.loss) / sum(withLoss, s => s.preSales) : null;
  // 日別販売実績表から作ったメニュー別には客数がないので、同じ店・同じ期間の売上集計表の客数を入れる
  [menu, pMenu].forEach((ms, j) => { if (!ms.some(r => r.daily)) return; const rows = j ? prev : cur;
    const end = new Date(maxOf(ms.map(r => +r.date))), from = new Date(minOf(ms.map(r => +r.from)));
    const custOf = {}; rows.forEach(r => { if (r.date >= from && r.date <= end) custOf[r.code] = (custOf[r.code] || 0) + (r.cust || 0); });
    ms.forEach(r => { if (r.daily && !r.cust) r.cust = custOf[r.code] || 0; }); });
  if (menu.length) {
    stores.forEach(s => { s.menu = menuAgg(menu.filter(r => r.code === s.code)); s.pMenuAgg = menuAgg(pMenu.filter(r => r.code === s.code)); });
    area.menu = menuAgg(menu); area.pMenuAgg = menuAgg(pMenu);
    const withMenu = stores.filter(s => s.menu && s.costRate != null);
    area.benchCostRate = withMenu.length ? sum(withMenu, s => s.cost) / sum(withMenu, s => s.preSales) : null;
    area.benchUp = withMenu.length ? sum(withMenu, s => s.preSales) / sum(withMenu, s => s.menu.cust) : null;
  }
  const ctx = { isFullMonth, lastDate, commonWeak, areaLabor, scopeLabel, multiArea, area, nStores: stores.length };
  // 店のまとまり（FC企業・直営全店）の集計：総評ページとコメントに使う
  const mkGroup = (name, ss, kind) => {
    const codes = new Set(ss.map(s => s.code));
    const c = analyzeStore(cur.filter(r => codes.has(r.code)).map(r => ({ ...r, code0: r.code, code: 'CO', name })), prev.filter(r => codes.has(r.code)), monthEnd.getDate(), prevRows.filter(r => codes.has(r.code)));
    c.name = name; c.kind = kind; c.stores = ss; c.codes = [...codes];
    c.ams = [...new Set(ss.map(s => s.am).filter(Boolean))];
    c.fullBudget = sum(ss, s => s.fullBudget || 0);
    c.fc = isFullMonth ? null : forecastSum(ss.map(s => s.fc), c);
    c.okN = ss.filter(s => s.diff >= 0).length;
    setExYoy(c, ss); c.ex = exOf(ss); setGap(c);
    { const pc = new Set(ss.filter(s => s.paypay).map(s => s.code)); if (pc.size) { c.paypay = payAgg(pays.filter(p => p.pay && pc.has(p.code)), cur.filter(r => pc.has(r.code)), pPays.filter(p => p.pay && pc.has(p.code)), prev.filter(r => pc.has(r.code)), lastDate); c.paypay.n = pc.size; } }
    c.gapRate = c.buyRate != null && c.costRate != null ? c.buyRate - c.costRate : null;
    const wi = ss.filter(s => s.inv);
    if (wi.length) { const T = f => sum(wi, s => f(s.inv)); const pre = T(i => i.preSales), cost = T(i => i.cost), th = T(i => i.theory * i.preSales); c.inv = { preRate: cost / pre, theory: th / pre, gap: (cost - th) / pre, lossPre: T(i => i.loss) / pre, gapExLoss: (cost - th - T(i => i.loss)) / pre, n: wi.length }; }
    c.lines = companyLines(c, isFullMonth);
    return c;
  };
  // FC企業ごとの集計（店舗情報があるときだけ）
  let companies = null;
  if (master) {
    const by = {};
    stores.filter(s => s.company && !/^直営/.test(s.fcKind)).forEach(s => { (by[s.company] = by[s.company] || []).push(s); });
    companies = Object.entries(by).map(([name, ss]) => mkGroup(name, ss, 'FC')).sort((a, b) => (a.rate || 0) - (b.rate || 0));
  }
  // 直営全店のまとまり（店舗情報がなくても、売上集計表の直営・FCの列で）
  const dss = stores.filter(s => !/^FC/i.test(s.fcKind || ''));
  const direct = dss.length ? mkGroup('直営', dss, '直営') : null;
  // ブロック（営業部が複数）のとき：営業部（エリア）ごとの集計。店舗別の表の小計と、エリアごとの推移・前年比に使う
  let areaGroups = null;
  if (multiArea) { const by = {}; stores.forEach(s => { const k = s.area || '（営業部なし）'; (by[k] = by[k] || []).push(s); });
    areaGroups = Object.entries(by).map(([name, ss]) => { const g = mkGroup(name, ss, 'エリア'); g.lines = null; { const wp = ss.filter(s => s.plc && s.plc.mode !== 'none' && s.plc.sales); g.plc = wp.length ? plSum(wp.map(s => s.plc)) : null; g.plcN = wp.length; } g.discBudget = (xs => xs.length ? sum(xs, s => s.discBudgetAmt) / sum(xs, s => s.discBudgetSales) : null)(ss.filter(s => s.discBudget != null)); return g; })
      .sort((a, b) => (a.rate || 0) - (b.rate || 0)); }

  stores.forEach(s => { s.lines = storeComment(s, ctx); s.costLines = costComment(s, ctx); });
  area.hasInv = withInv.length > 0;
  area.lines = areaComment(area, stores, ctx);
  if (labor) {
    // 売上の実績期間と勤怠の確定日が同じときだけ、実績の雑給率を出す
    const sameCut = labor.cut === lastDate.getDate() && labor.mo === lastDate.getMonth();
    const std = extra.std || null, cutTxt = `${labor.mo + 1}/${labor.cut}時点`;
    stores.forEach(s => {
      s.labor = labor.stores.find(x => x.code === s.code) || null;
      // 勤怠のない店（FCなど）は売上集計表の労働時間で（確定日もその店の実績まで）
      const LL = s.labor && s.labor.fromSummary ? { ...labor, fromSummary: true, hasWage: false, cut: s.labor.cut, N: s.labor.N } : labor;
      s.std = std && s.labor ? analyzeStd(s, s.labor, LL, std, extra.stdSettings, lastDate.getMonth() === labor.mo ? lastDate.getDate() : 0, curRows.filter(r => r.code === s.code)) : null;
      // 予測月（実績のない月）：客数・売上は見込み。雑給率は売上見込みで
      if (extra.planMode && s.std && s.std.days) s.std.days.forEach(d => { d.custEst = true; });
      s.laborLines = s.labor ? laborLines(s.labor, LL, extra.planMode ? { landing: s.sales } : s.fc, LL === labor && sameCut ? s.sales : null, ctx, { store: true, std: s.std }).concat(stdLines(s.std, { cutTxt: LL === labor ? cutTxt : `${LL.mo + 1}/${LL.cut}時点` })) : [{ t: '勤怠データにこの店舗がありません。', d: false }];
    });
    const a = labor.area, fs = stores.filter(s => s.labor);
    area.labor = a;
    const full = fs.length === stores.length && !a.wageless;
    area.laborLines = laborLines(a, labor, full ? (extra.planMode ? { landing: area.sales } : area.fc) : null, sameCut && full ? area.sales : null, ctx);
    // 標準比（対象店の合計）
    const ws = stores.filter(s => s.std && !s.std.missing);
    if (ws.length) {
      const T2 = k => sum(ws, s => s.std[k] || 0);
      const A = { cutRate: T2('cutStd') ? T2('cutHours') / T2('cutStd') : null, landRate: T2('landStd') ? T2('landHours') / T2('landStd') : null, n: ws.length };
      const wb = ws.filter(s => s.std.budgetRate != null);
      A.budgetRate = wb.length ? sum(wb, s => s.std.target) / sum(wb, s => s.std.landStd) : null;
      A.over = wb.length ? sum(wb, s => s.std.over) : null;
      A.cutOver = wb.some(s => s.std.cutOver != null) ? sum(wb, s => s.std.cutOver || 0) : null;
      A.planRate = T2('planStd') ? T2('planHours') / T2('planStd') : null; A.planDays = T2('planDays');
      A.overDays = sum(ws, s => (s.std.overDays || []).length);
      const acc = ws.filter(s => s.std.fcAcc); A.fcAcc = acc.length ? sum(acc, s => s.std.fcAcc.ratio * s.std.fcAcc.n) / sum(acc, s => s.std.fcAcc.n) : null;
      // 平日・土日祝別（対象店の合計）
      A.byType = [0, 1].map(i => { const xs = ws.filter(s => s.std.byType); const T3 = k => sum(xs, s => s.std.byType[i][k] || 0);
        return { name: i ? '土日祝' : '平日', cutRate: T3('cutStd') ? T3('cutHours') / T3('cutStd') : null, landRate: T3('landStd') ? T3('landHours') / T3('landStd') : null, planRate: T3('planStd') ? T3('planHours') / T3('planStd') : null }; });
      area.std = A;
      const rk = [...ws].sort((x, y) => (y.std.landRate - (y.std.budgetRate || 0)) - (x.std.landRate - (x.std.budgetRate || 0)));
      const btA = A.byType, cutA = !!labor.cut;
      const btTxt = `平日${p0(cutA ? btA[0].cutRate : btA[0].landRate)}・土日祝${p0(cutA ? btA[1].cutRate : btA[1].landRate)}${cutA && labor.cut < labor.N ? `（着地 平日${p0(btA[0].landRate)}・土日祝${p0(btA[1].landRate)}）` : ''}`;
      area.laborLines.push({ t: `・標準比：${labor.cut ? `実績${p0(A.cutRate)}（${cutTxt}）${labor.cut < labor.N ? `、着地見込み${p0(A.landRate)}` : ''}` : `勤務予定どおりなら${p0(A.landRate)}`}${A.budgetRate != null ? `（予算標準比${p0(A.budgetRate)}）` : ''}。${ws.length > 1 ? `予算標準比を最も上回る見込みの店：${rk.filter(s => s.std.budgetRate != null && s.std.over > 0).slice(0, 3).map(s => `${s.name}${p0(s.std.landRate)}（予算${p0(s.std.budgetRate)}、${hrs0(s.std.over * 60)}超過）`).join('、') || 'なし'}。` : ''}`, d: false });
      area.laborLines.push({ t: `・標準比（平日・土日祝別）：${btTxt}。`, d: false });
      if (A.planRate != null) area.laborLines.push({ t: `・計画標準比（店長の客数予測×計画労働時間）：${p0(A.planRate)}。これからの日で予算標準比を超える計画：${A.overDays}日（${ws.filter(s => (s.std.overDays || []).length).sort((a, b) => b.std.overDays.length - a.std.overDays.length).slice(0, 4).map(s => `${s.name}${s.std.overDays.length}日`).join('、') || 'なし'}）${A.fcAcc != null ? `。客数の実績は予測の${p0(A.fcAcc)}` : ''}。`, d: false });
      if (ws.some(s => !s.std.custom && !s.std.fromMaster)) area.laborLines.push({ t: `　※店舗設定が初期値のままの店：${ws.filter(s => !s.std.custom && !s.std.fromMaster).map(s => s.name).join('、')}。`, d: true });
      if (ws.some(s => s.std.masterDiff && s.std.masterDiff.length)) area.laborLines.push({ t: `　※保存した店舗設定が店舗マスタ（卓数・営業時間）と違う店：${ws.filter(s => s.std.masterDiff && s.std.masterDiff.length).map(s => s.name).join('、')}。`, d: true });
    } else if (std) area.laborLines.push({ t: '・標準比：標準比マスタに対象店の卓数がありません。', d: false });
    if (labor.hasWage && fs.length > 1) {
      const rate = s => s.labor.wageless ? null : s.fc ? s.labor.landCost / s.fc.landing : sameCut ? s.labor.cost / s.sales : null;
      const rk = fs.filter(s => rate(s) != null).sort((x, y) => rate(y) - rate(x));
      const fmt = xs => xs.map(s => `${s.name}${pct(rate(s))}`).join('、');
      if (rk.length >= 5) area.laborLines.push({ t: `・雑給率の高い店（${area.fc ? '着地見込み' : '実績'}）：${fmt(rk.slice(0, 3))}／低い店：${fmt(rk.slice(-2).reverse())}。`, d: false });
      else if (rk.length) area.laborLines.push({ t: `・店舗別の雑給率（${area.fc ? '着地見込み' : '実績'}、高い順）：${fmt(rk)}。`, d: false });
    }
    const est = fs.filter(s => s.labor.estDays).map(s => `${s.name}${s.labor.estDays}日`);
    if (est.length) area.laborLines.push({ t: `・${labor.fromSummary ? '計画の労働時間がない日' : '勤務予定の未作成'}：${est.join('、')}（実績平均で補っています）。`, d: true });
  }
  // 雑給の予算差（損益のパートナー等給与）
  if (plRows.length) {
    const okL = s => s.labor && !s.labor.wageless && labor && labor.hasWage;
    stores.forEach(s => { if (!s.plc) return; const w = plWageLines(s.plc, okL(s) ? s.labor.landCost : null, s.fc ? s.fc.landing : null, isFullMonth); if (w.length) s.laborLines = (s.laborLines || []).concat(w.map(x => ({ ...x, d: true }))); }); // 店舗の簡易版には雑給を出さない（詳細版だけ）
    const ws = stores.filter(s => s.plc && s.plc.bWage);
    if (ws.length) {
      const bW = sum(ws, s => s.plc.bWage), bS = sum(ws, s => s.plc.bSales), L = [];
      if (isFullMonth) {
        const wa = ws.filter(s => s.plc.wage != null);
        if (wa.length === ws.length) { const w = sum(wa, s => s.plc.wage), sl = sum(wa, s => s.plc.sales); const rd = s => s.plc.wage / s.plc.sales - s.plc.bWage / s.plc.bSales;
          L.push({ t: `・雑給（損益・直営${ws.length}店）：実績${man(w)}・予算${man(bW)}。${wageVarTxt(wageVar(w, sl, bW, bS), false)}。${ws.length > 1 ? `雑給率が予算を上回った店：${wa.filter(s => rd(s) > 0).sort((a, b) => rd(b) - rd(a)).slice(0, 3).map(s => `${s.name}${cpt(rd(s))}（${cman(s.plc.wage - s.plc.bWage)}）`).join('、') || 'なし'}。` : ''}`, d: false }); }
      } else {
        const wl = ws.filter(okL);
        if (wl.length) {
          const lw = sum(wl, s => s.labor.landCost), ls = sum(wl, s => s.fc ? s.fc.landing : 0), bW2 = sum(wl, s => s.plc.bWage), bS2 = sum(wl, s => s.plc.bSales);
          const miss = ws.filter(s => !okL(s)).map(s => s.name);
          const rd = s => s.fc && s.fc.landing ? s.labor.landCost / s.fc.landing - s.plc.bWage / s.plc.bSales : null;
          L.push({ t: `・雑給の予算差異見込み（直営${wl.length}店${miss.length ? `。勤怠・時給のない${miss.join('、')}は除く` : ''}）：着地見込み${man(lw)}・予算${man(bW2)}。${wageVarTxt(wageVar(lw, ls, bW2, bS2), true)}。${wl.length > 1 ? `雑給率が予算を上回る見込みの店：${wl.filter(s => rd(s) > 0).sort((a, b) => rd(b) - rd(a)).slice(0, 3).map(s => `${s.name}${cpt(rd(s))}（${cman(s.labor.landCost - s.plc.bWage)}）`).join('、') || 'なし'}。` : ''}`, d: false });
          L.push({ t: '　※着地見込みは時給×勤務時間。交通費・手当などは入らないため、損益の金額より少なめに出ます。', d: true });
        } else L.push({ t: `・雑給の予算（損益・直営${ws.length}店）：${man(bW)}（雑給率${pct(bW / bS)}）。`, d: true });
      }
      if (L.length) area.laborLines = (area.laborLines || []).concat(L);
    }
  }
  area.costLines = areaCostComment(area, stores, ctx);
  // 採用・定着（履歴があるとき）
  let tenure = null;
  if (extra.history && Object.keys(extra.history.tc || {}).length) {
    tenure = analyzeTenure(extra.history, labor, { pick });
    if (tenure) {
      const nameOf = c => (stores.find(s => s.code === c) || {}).name || c;
      ['hires', 'leavers', 'risk'].forEach(k => tenure[k].forEach(p => { p.store = nameOf(p.code); }));
      area.tenureLines = tenureLines(tenure, null, stores.length > 1);
      stores.forEach(s => { const st = tenure.stores.find(x => x.code === s.code); s.tenure = st || null; s.tenureLines = st ? tenureLines(tenure, st, false) : [{ t: '当月に勤務したパートの履歴がありません。', d: false }]; });
      // 人のコメント：新規採用（採用・定着と同じ当月・前月入社）のトレーニング時間（1人17h固定）を除いた労働時間・標準比
      stores.forEach(s => { const n = s.tenure ? s.tenure.hires.length : 0; if (!n || !s.laborLines || !s.labor) return;
        const tr = n * TRAIN_H, x = s.std && !s.std.missing && s.std.cutHours ? s.std : null;
        s.laborLines.push({ t: `・新規採用${n}名（当月・前月入社）：トレーニング${tr}h（1人${TRAIN_H}h）。トレーニングを除く労働時間${hrs0(((x ? x.cutHours : s.labor.mins / 60) - tr) * 60)}${x ? `、標準比${p0((x.cutHours - tr) / x.cutStd)}${x.budgetRate != null ? `（予算標準比${p0(x.budgetRate)}）` : ''}` : ''}。`, d: false }); });
    }
  }
  // 人の一番の課題と対策（標準比が予算標準比を超えている店だけ。トレーニング時間のため採用・定着のあと）
  if (labor) stores.forEach(s => { if (s.laborLines && s.std) s.laborLines = s.laborLines.concat(laborActions(s)); });
  return { companies, direct, areaGroups, hasMaster: !!master, tenure, labor, stores, area, firstDate, lastDate, isFullMonth, commonWeak, areaLabor, scopeLabel, titleLabel, multiArea, areas, hasHourly: hourly.length > 0,  hasPays: pays.length > 0 };
}

/* ===== コメント生成 ===== */
const man = v => { const m = v / 10000; return (Math.abs(m) >= 100 ? Math.round(m).toLocaleString('ja-JP') : (Math.round(m * 10) / 10).toLocaleString('ja-JP')) + '万円'; };
const sman = v => (v >= 0 ? '+' : '▲') + man(Math.abs(v));
const pct = v => v == null ? '－' : (v * 100).toFixed(1) + '%';
const yen = v => Math.round(v).toLocaleString('ja-JP') + '円';
const syen = v => (v >= 0 ? '+' : '▲') + Math.round(Math.abs(v)).toLocaleString('ja-JP') + '円';
const md = d => `${d.getMonth() + 1}/${d.getDate()}`;
/** 1万円未満は円で（▲0万円のように見えないように） */
const smanS = v => Math.abs(v) < 10000 ? syen(v) : sman(v);

/** コメント行の配列を返す。d:true は詳細版のみ */
function storeComment(s, ctx) {
  const L = [];
  L.d = t => L.push({ t, d: true });
  const P = L.push.bind(L);
  L.push = t => P(typeof t === 'string' ? { t, d: false } : t);
  const ok = s.diff >= 0;
  const period = ctx.isFullMonth ? '' : `（${md(ctx.lastDate)}時点）`;
  L.push(`【${ok ? '予算達成' : '予算未達'}】売上${man(s.sales)}／予算比${pct(s.rate)}（${sman(s.diff)}）${s.yoy ? `・前年比${pct(s.yoy)}${s.isNew ? `（新店${s.openMonths != null ? `・開店${s.openMonths}か月` : ''}。前年は開店前後で比べにくい）` : ''}` : ''}${period}`);
  for (const x of forecastLines(s.fc, ctx)) L.push(x);

  // 1) 客数・単価の分解
  const main = Math.abs(s.custEff) >= Math.abs(s.upEff) ? 'cust' : 'up';
  const custTxt = `客数${s.cust.toLocaleString('ja-JP')}人（予算比${pct(s.custRate)}）`;
  const upTxt = `客単価${yen(s.up)}（予算${syen(s.up - s.bUp)}）`;
  let lead;
  if (ok) lead = main === 'cust' ? '客数増が達成の主因' : '客単価の上振れが達成の主因';
  else lead = main === 'cust' ? (s.custEff < 0 ? '客数不足が未達の主因' : '単価減が未達の主因') : (s.upEff < 0 ? '客単価の下振れが未達の主因' : '客数不足が未達の主因');
  L.push(`・要因分解：客数要因${sman(s.custEff)}、単価要因${sman(s.upEff)}。${custTxt}、${upTxt}で、${lead}。`);
  if (s.bUp && s.pUp && Math.abs(s.bUp - s.pUp) / s.pUp >= 0.12)
    L.push(`　※予算の想定客単価${yen(s.bUp)}は前年実績${yen(s.pUp)}と${syen(s.bUp - s.pUp)}乖離しており、客数予算・売上予算の前提確認が必要。`);
  const upMatters = s.upEff < 0 || main === 'up';
  // 値引：簡略版は値引率と利用件数の前年差・予算差だけの1行。誘客差・値引率の内訳（分類・種類）は詳細版
  for (const t of unitPriceLines(s)) typeof t === 'object' ? L.d(t.t) : upMatters ? L.push(t) : L.d(t);
  for (const x of discRateLines(s, false)) L.d(x.t);
  for (const x of payLines(s)) L.push(x);
  { const ds = discSimple(s); if (ds) L.push({ t: ds, d: false, s: true }); }

  // 2) 曜日区分：前年があれば前年比（1日あたりの売上。予算は自動の按分なので前年を重視）、なければ予算比
  const tY = s.hasPrev ? s.byType.filter(t => t.days > 0 && t.yoyDay != null) : [];
  if (tY.length) {
    const dd = t => t.avg - t.pAvg, yTxt = t => `${t.key}（${t.days}日）${pct(t.yoyDay)}（1日${sman(dd(t))}）`;
    const lo = tY.filter(t => t.yoyDay < 1).sort((a, b) => a.yoyDay - b.yoyDay), hi = tY.filter(t => t.yoyDay >= 1).sort((a, b) => b.yoyDay - a.yoyDay);
    let line = `・曜日区分（売上前年比・1日あたり）：`;
    if (lo.length) { line += `${lo.slice(0, 2).map(yTxt).join('、')}が前年割れ`; if (hi.length) line += `。一方${hi.map(t => `${t.key}は${pct(t.yoyDay)}`).join('、')}と前年超え`; }
    else line += `${hi.slice(0, 2).map(yTxt).join('、')}が前年超えを牽引${hi.length > 2 ? `（${hi.slice(2).map(t => `${t.key}${pct(t.yoyDay)}`).join('、')}）` : ''}`;
    L.push(line + '。');
    const wy = s.byWd.filter(w => w.days && w.yoyDay != null).sort((a, b) => a.yoyDay - b.yoyDay);
    if (wy.length >= 3) L.d(`　曜日別（1日あたり売上前年比）では${wy[0].key}曜が最も低く${pct(wy[0].yoyDay)}、最も高いのは${wy[wy.length - 1].key}曜${pct(wy[wy.length - 1].yoyDay)}。`);
  }
  const types = tY.length ? [] : s.byType.filter(t => t.days > 0 && t.budget > 0);
  const neg = types.filter(t => t.diff < 0).sort((a, b) => a.diff - b.diff);
  const pos = types.filter(t => t.diff >= 0).sort((a, b) => b.diff - a.diff);
  const tTxt = t => `${t.key}（${t.days}日）${pct(t.rate)}・${sman(t.diff)}`;
  if (!ok && neg.length) {
    const share = s.diff < 0 ? neg[0].diff / sum(neg, t => t.diff) : 0;
    let line = `・曜日区分：${neg.slice(0, 2).map(tTxt).join('、')}が未達`;
    if (neg.length > 1 && share >= 0.5) line += `（${neg[0].key}で未達額の${Math.round(share * 100)}%）`;
    if (pos.length) line += `。一方${pos.map(t => `${t.key}は${pct(t.rate)}`).join('、')}と予算クリア`;
    L.push(line + '。');
  } else if (ok && pos.length) {
    let line = `・曜日区分：${pos.slice(0, 2).map(tTxt).join('、')}が牽引`;
    if (neg.length) line += `。${neg.map(t => `${t.key}は${pct(t.rate)}（${sman(t.diff)}）`).join('、')}と課題`;
    L.push(line + '。');
  }
  // 曜日（最も弱い曜日）
  const wds = tY.length ? [] : s.byWd.filter(w => w.budget > 0).sort((a, b) => (a.rate ?? 9) - (b.rate ?? 9));
  if (wds.length >= 3) L.d(`　曜日別では${wds[0].key}曜が最も低く${pct(wds[0].rate)}、最も高いのは${wds[wds.length - 1].key}曜${pct(wds[wds.length - 1].rate)}。`);

  // カレンダー差（前年比較）
  if (s.hasPrev) {
    const cal = types.filter(t => t.pDays !== t.days && t.pDays > 0).map(t => `${t.key}${t.days - t.pDays > 0 ? '+' : ''}${t.days - t.pDays}日`);
    if (cal.length) L.d(`　前年比の暦差：${cal.join('、')}（前年比を見る際は考慮）。`);
  }

  // 客数の前年比（曜日区分・時間帯は1日あたり）
  // 簡略版は全体＋いちばん減っているところの1行。曜日区分・時間帯の内訳は詳細版
  const cy = custYoyLines(s);
  for (const x of cy) L.d(x);
  if (cy.simple) L.push({ t: cy.simple, d: false, s: true });
  // 3) 時間帯：前年データがあれば前年比で見る（時間帯の予算は按分のため参考程度）
  const hasPY = s.hasPrev && s.byBand.some(b => b.pSales > 0);
  if (hasPY) {
    const bs = s.byBand.filter(b => b.pSales > s.pSales * 0.02 || b.sales > s.sales * 0.02);
    const neg = bs.filter(b => b.pDiff < 0).sort((a, b) => a.pDiff - b.pDiff), pos = bs.filter(b => b.pDiff >= 0).sort((a, b) => b.pDiff - a.pDiff);
    const t = b => `${b.name}(${b.label})${pct(b.yoy)}・${sman(b.pDiff)}`;
    let line = '・時間帯別（前年比）：' + (neg.length ? `${neg.slice(0, 2).map(t).join('、')}が前年割れ` : `全時間帯で前年超え（${pos.slice(0, 2).map(t).join('、')}）`);
    if (neg.length && pos.length) line += `。${pos[0].name}は${pct(pos[0].yoy)}と前年超え`;
    L.d(line + '。'); // 客数前年比と同じ見方なので詳細版だけ
    // 曜日区分×時間帯で前年から最も落ちているところ（1日あたりの差×日数＝月への影響が最大）
    let w = null;
    s.grid.forEach((row, ti) => row.forEach((c, bi) => { if (c.yoyDay == null || c.dayDiff == null || c.same === false) return; const imp = c.dayDiff * c.d; if (!w || imp < w.imp) w = { imp, ti, bi, c }; }));
    if (w && w.imp < 0 && Math.abs(w.imp) >= Math.abs(Math.min(0, s.sales - s.pSales)) * 0.2)
      L.d(`　前年から最も落ちているのは「${DAYTYPES[w.ti]}×${BANDS[w.bi].name}」で、1日あたり前年比${pct(w.c.yoyDay)}（1日${smanS(w.c.dayDiff)}）。`);
  }
  const bands = hasPY ? [] : s.byBand.filter(b => b.budget > s.budget * 0.02);
  const bNeg = bands.filter(b => b.diff < 0).sort((a, b) => a.diff - b.diff);
  const bPos = bands.filter(b => b.diff >= 0).sort((a, b) => b.diff - a.diff);
  const bTxt = b => `${b.name}(${b.label})${pct(b.rate)}・${sman(b.diff)}${b.yoy ? `／前年比${pct(b.yoy)}` : ''}`;
  if (bands.length) {
    let line = '・時間帯別（予算は前年の時間帯構成比で按分）：';
    if (!ok && bNeg.length) {
      line += `${bNeg.slice(0, 2).map(bTxt).join('、')}が未達`;
      if (bPos.length) line += `。${bPos[0].name}は${pct(bPos[0].rate)}と好調`;
    } else if (ok && bPos.length) {
      line += `${bPos.slice(0, 2).map(bTxt).join('、')}が上振れ`;
      if (bNeg.length) line += `。${bNeg[0].name}は${pct(bNeg[0].rate)}と弱含み`;
    } else {
      line += bands.map(b => `${b.name}${pct(b.rate)}`).join('、');
    }
    L.push(line + '。');
    // 区分×時間帯で最大の未達セル
    var worstCell = null;
    s.grid.forEach((row, ti) => row.forEach((c, bi) => { const d = c.sales - c.budget; if (c.budget > 0 && (!worstCell || d < worstCell.d)) worstCell = { d, ti, bi, r: c.sales / c.budget }; }));
    if (worstCell && worstCell.d < 0 && Math.abs(worstCell.d) >= Math.abs(s.diff) * 0.2)
      L.push(`　最大の未達ポイントは「${DAYTYPES[worstCell.ti]}×${BANDS[worstCell.bi].name}」で${pct(worstCell.r)}・${sman(worstCell.d)}。`);
  }



  // 5) 特異日
  const cw = (ctx.commonWeak || []).map(c => {
    const d = s.daily.find(x => +x.date === +c.date); return d ? { ...c, diff: d.diff, srate: d.rate } : null; }).filter(c => c && c.srate < 0.9);
  // 共通の不振日（他店も低調な日）はコメントには書かない。店舗固有の未達日を選ぶときに除くためだけに使う
  const cwSet = new Set(cw.map(c => +c.date));
  const worstOwn = s.worst.filter(d => !cwSet.has(+d.date) && d.sales > 0);
  if (!ok && worstOwn.length) L.d(`・未達が大きかった日（店舗固有）：${worstOwn.map(d => `${md(d.date)}(${d.wd})${pct(d.rate)}・${sman(d.diff)}`).join('、')}。`);
  if (ok && s.best.length) L.d(`・上振れが大きかった日：${s.best.map(d => `${md(d.date)}(${d.wd})${pct(d.rate)}・${sman(d.diff)}`).join('、')}。`);
  if (s.closed.length) {
    const cb = sum(s.closed, d => d.budget);
    L.push(`・売上0の日あり：${s.closed.map(d => md(d.date)).join('、')}（予算${man(cb)}が丸ごと未達計上。休業かデータ欠落か要確認。除くと予算比${pct(s.sales / (s.budget - cb))}）。`);
  }

  return L.filter(x => x && x.t);
}

const pct2 = v => v == null ? '－' : (v * 100).toFixed(2) + '%';
/** ロス（廃棄額）の考察 */
function lossLines(s, ctx) {
  if (s.lossRate == null) return [];
  const cmp = [];
  const b = ctx.area && ctx.area.benchLossRate;
  if (ctx.nStores > 1 && b != null) cmp.push(`対象店平均${pct2(b)}`);
  if (s.pLossRate != null) cmp.push(`前年${pct2(s.pLossRate)}`);
  let t = `・ロス：ロス額${man(s.loss)}・ロス率${pct2(s.lossRate)}${cmp.length ? `（${cmp.join('、')}）` : ''}`;
  if (s.lossSpikes.length) t += `。突出日は${s.lossSpikes.map(d => `${md(d.date)}(${d.wd})${man(d.loss)}（売上比${pct(d.rate)}）`).join('、')}で、月間ロスの${Math.round(sum(s.lossSpikes, d => d.loss) / s.loss * 100)}%`;
  // 曜日の偏り：1曜日に30%以上集中
  const top = [...s.lossByWd].sort((a, b) => b.loss - a.loss)[0];
  if (s.loss > 0 && top.loss / s.loss >= 0.3) t += `。曜日別では${top.key}曜に${Math.round(top.loss / s.loss * 100)}%が集中`;
  return [{ t: t + '。', d: false }];
}
const sg = (v, d = 1) => (v >= 0 ? '+' : '▲') + Math.abs(v).toFixed(d);
const pt = v => (v >= 0 ? '+' : '▲') + Math.abs(v * 100).toFixed(1) + 'pt';
/** 原価率・喫食量・皿数の考察（対象店平均・前年と比較） */
function costLines(s, ctx) {
  const m = s.menu, A = ctx.area && ctx.area.menu; if (!m || !A) return [];
  const out = [];
  const bench = ctx.nStores > 1;
  const bRate = ctx.area.benchCostRate, bUp = ctx.area.benchUp;
  if (s.costRate != null) {
    let t = `・原価：理論原価率${pct(s.costRate)}`;
    const cmp = [];
    if (bench && bRate != null) cmp.push(`対象店平均${pct(bRate)}・${pt(s.costRate - bRate)}`);
    if (s.pCostRate != null) cmp.push(`前年${pct(s.pCostRate)}・${pt(s.costRate - s.pCostRate)}`);
    if (cmp.length) t += `（${cmp.join('、')}）`;
    t += `。1人あたり原価${yen(m.costPP)}`;
    // 平均との差を「1人あたり原価（喫食）」と「客単価」に分解
    if (bench && bRate != null && bUp) {
      const up = s.preSales / m.cust, cppA = bRate * bUp;
      const effEat = (m.costPP - cppA) / bUp, effUp = m.costPP / up - m.costPP / bUp;
      if (Math.abs(s.costRate - bRate) >= 0.003) t += `。平均との差は、喫食（1人あたり原価）で${pt(effEat)}、客単価で${pt(effUp)}`;
    }
    // 前年差も同様に分解（売上集計表の前年の原価・客数から）
    if (s.pCostRate != null && s.pCust && s.cust && Math.abs(s.costRate - s.pCostRate) >= 0.003) {
      const cpp = s.cost / s.cust, pCpp = s.pCost / s.pCustF;
      const up = s.preSales / s.cust, pUp = s.pPreSales / s.pCustF;
      const effEat = (cpp - pCpp) / pUp, effUp = cpp / up - cpp / pUp;
      t += `。前年差は、1人あたり原価${syen(cpp - pCpp)}で${pt(effEat)}、値引前客単価${syen(up - pUp)}で${pt(effUp)}`;
    }
    out.push({ t: t + '。', d: false });
  }
  const P = s.pMenuAgg;
  const f = (v, d) => d ? v.toFixed(d) : Math.round(v).toLocaleString('ja-JP');
  const vs = (v, a, p, unit, d) => { const c = []; if (bench) c.push(`平均${f(a, d)}${unit}`); if (P) c.push(`前年${f(p, d)}${unit}`); return c.length ? `（${c.join('・')}）` : ''; };
  // 前年メニュー別があれば、1人あたり原価の前年差を「量（皿数）」と「原価単価（原価改定など）」に分解
  if (P) {
    let qtyEff = 0, priceEff = 0;
    Object.values(m.items).forEach(it => {
      const p = P.items[it.name];
      const uc = it.qty ? it.cost / it.qty : 0, puc = p && p.qty ? p.cost / p.qty : uc;
      qtyEff += (it.qtyPP - (p ? p.qtyPP : 0)) * puc; priceEff += it.qtyPP * (uc - puc);
    });
    Object.values(P.items).forEach(p => { if (!m.items[p.name]) qtyEff -= p.qtyPP * (p.qty ? p.cost / p.qty : 0); });
    out.push({ t: `　1人あたり原価の前年差${syen(m.costPP - P.costPP)}の内訳：量（皿数・杯数）で${syen(qtyEff)}、原価単価（原価改定など）で${syen(priceEff)}。`, d: false });
  }
  out.push({ t: `　食べ放題フード：1人${m.foodQty.toFixed(1)}皿${vs(m.foodQty, A.foodQty, P && P.foodQty, '皿', 1)}${m.foodG ? `・${Math.round(m.foodG).toLocaleString('ja-JP')}g${vs(m.foodG, A.foodG, P && P.foodG, 'g', 0)}` : ''}。うち精肉${m.meatQty.toFixed(2)}皿${m.meatG ? `・${Math.round(m.meatG)}g` : ''}${vs(m.meatQty, A.meatQty, P && P.meatQty, '皿', 2)}。ドリンク${m.drinkQty.toFixed(1)}杯/人。`, d: false });
  // 分類別：平均より1人あたり原価が高い分類
  if (bench) {
    const diffs = m.cats.map(c => { const a = A.cats.find(x => x.cat === c.cat); return a ? { ...c, dCost: c.costPP - a.costPP, dQty: c.qtyPP - a.qtyPP } : null; }).filter(Boolean)
      .filter(c => Math.abs(c.dCost) >= 5).sort((a, b) => b.dCost - a.dCost);
    const up = diffs.filter(c => c.dCost > 0).slice(0, 3), down = diffs.filter(c => c.dCost < 0).slice(-2).reverse();
    if (up.length || down.length) out.push({ t: `　平均との差（1人あたり原価）：${[...up, ...down].map(c => `${c.cat}${syen(c.dCost)}（${sg(c.dQty, 2)}皿）`).join('、')}。`, d: false });
    // 品目：平均より1人あたり原価が高い上位
    const items = Object.values(m.items).map(it => { const a = A.items[it.name]; return a ? { ...it, d: it.costPP - a.costPP } : null; }).filter(x => x && x.d >= 5).sort((a, b) => b.d - a.d).slice(0, 3);
    if (items.length) out.push({ t: `　平均より出数が多い品目：${items.map(it => `${it.name.replace(/^Ｆ/, '')}${syen(it.d)}/人`).join('、')}。`, d: true });
  }
  if (m.courses.length >= 2) {
    const avgOf = name => { const a = A.courses.find(c => c.name === name); return a ? a.share : 0; };
    const prevOf = name => { const p = P && P.courses.find(c => c.name === name); return p ? p.share : null; };
    const list = m.courses.filter(c => c.share >= 0.01).slice(0, 5).map(c => {
      const cmp = [bench ? `平均${pct(avgOf(c.name))}` : '', prevOf(c.name) != null ? `前年${pct(prevOf(c.name))}` : ''].filter(Boolean).join('・');
      return `${c.name}${pct(c.share)}${cmp ? `（${cmp}）` : ''}`;
    });
    out.push({ t: `　コース構成（年齢区分を合算）：${list.join('、')}。`, d: true });
  }
  if (m.drink) {
    const dcmp = (k) => [bench && A.drink ? `平均${pct(A.drink[k])}` : '', P && P.drink ? `前年${pct(P.drink[k])}` : ''].filter(Boolean).join('・');
    const part = (n, k, note) => m.drink[k] == null ? '' : `${n}${pct(m.drink[k])}${note}${dcmp(k) ? `（${dcmp(k)}）` : ''}`;
    out.push({ t: `・飲み放題比率（コースの人数あたり）：${[part('ソフトドリンク', 'softRate', ''), part('ランチソフト', 'lunchRate', ''), part('アルコール', 'alcRate', '')].filter(Boolean).join('、')}。`, d: false });
  }
  return out;
}

/** 客単価の前年差を「値引前単価」と「値引」に分解し、値引内訳を添える */
function unitPriceLines(s) {
  const out = [];
  if (s.hasPrev && s.pCustF && s.cust) {
    const preUp = (s.sales + s.disc) / s.cust, pPreUp = (s.pSalesF + s.pDisc) / s.pCustF;
    const dpc = s.disc / s.cust, pDpc = s.pDisc / s.pCustF;
    const discEff = -(dpc - pDpc), preEff = preUp - pPreUp;
    if (Math.abs(discEff) >= 15 || Math.abs(preEff) >= 30)
      out.push(`　客単価は前年比${syen(s.up - s.pSalesF / s.pCustF)}：値引前単価${syen(preEff)}、値引${discEff < 0 ? '増加' : '減少'}で${syen(discEff)}（値引率${pct(s.pDiscRate)}→${pct(s.discRate)}）。`);
  }
  const dd = s.discDetail;
  if (dd && dd.total > 0) {
    const cats = dd.cats.slice(0, 3).map(c => `${c.cat}${Math.round(c.amount / dd.total * 100)}%${c.cat === 'チラシ' ? `（利用${c.count}件）` : ''}`).join('、');
    const top = dd.items[0];
    out.push(`　値引内訳（税込${man(dd.total)}）：${cats}。最大は「${top.name}」${man(top.amount)}・${top.count}件。`);
  }
  return out.concat(discYoyLines(s));
}

/**
 * 値引率（値引額÷値引後売上）：前年・損益の予算と比べる。前年より上がった（または予算を超えた）ときは、
 * 値引詳細（受取内訳）から増えた値引の分類・種類を出す
 */
function discRateLines(s, isArea) {
  if (!s.sales) return [];
  const out = [], r = s.discRate, pr = s.hasPrev && s.pDiscRate != null ? s.pDiscRate : null;
  const b = isArea ? s.discBudget : s.discBudget, rb = isArea && s.discActN != null ? s.discActN : r;
  if (pr == null && b == null) return [];
  let t = `・値引率：${pct2(r)}`;
  const parts = [];
  if (pr != null) parts.push(`前年${pct2(pr)}・${pt2(r - pr)}`);
  if (b != null) parts.push(`予算${pct2(b)}・${cpt(rb - b)}${isArea && s.discBudgetN ? `（損益のある直営${s.discBudgetN}店）` : ''}`);
  t += `（${parts.join('／')}）`;
  const up = (pr != null && r - pr >= 0.001) || (b != null && rb - b >= 0.001);
  const d = s.discCmp;
  if (up && d) {
    const cats = d.cats.filter(c => c.dAmount > 0).sort((x, y) => y.dAmount - x.dAmount).slice(0, 3);
    if (cats.length) t += `。前年より増えた値引：${cats.map(c => `${c.cat}${sman(c.dAmount)}（${c.dCount >= 0 ? '+' : '▲'}${Math.abs(c.dCount).toLocaleString('ja-JP')}件）`).join('、')}`;
    const pi = s.pDiscDetail ? Object.fromEntries(s.pDiscDetail.items.map(x => [x.name, x])) : {};
    const items = s.discDetail.items.map(x => ({ ...x, d: x.amount - ((pi[x.name] || {}).amount || 0), pc: (pi[x.name] || {}).count || 0 })).filter(x => x.d > 0).sort((x, y) => y.d - x.d).slice(0, 3);
    if (items.length) t += `。種類では「${items.map(x => `${x.name}」${sman(x.d)}（${x.pc ? `${x.pc.toLocaleString('ja-JP')}→` : '新規・'}${x.count.toLocaleString('ja-JP')}件）`).join('、「')}`;
  } else if (up && s.discDetail) {
    const cats = s.discDetail.cats.slice(0, 3);
    t += `。値引の内訳（税込）：${cats.map(c => `${c.cat}${Math.round(c.amount / s.discDetail.total * 100)}%`).join('、')}（前年の値引詳細を入れると増えた値引が出ます）`;
  }
  out.push({ t: t + '。', d: !up });
  if (up && !s.discDetail) out.push({ t: '　※値引詳細（受取内訳）を入れると、どの値引が増えたか（クーポン・アプリなど）が出ます。', d: true });
  return out;
}
/** 値引の簡略版（店舗）：値引率と利用件数の、前年差・予算差だけ */
function discSimple(s) {
  if (!s.sales) return '';
  const r = s.discRate, pr = s.hasPrev && s.pDiscRate != null ? s.pDiscRate : null, b = s.discBudget, d = s.discCmp, ps = [];
  if (r != null && (pr != null || b != null)) ps.push(`値引率${pct2(r)}（${[pr != null ? `前年差${pt2(r - pr)}` : '', b != null ? `予算差${pt2(r - b)}` : ''].filter(Boolean).join('・')}）`);
  if (d) ps.push(`利用${d.count.toLocaleString('ja-JP')}件（前年差${d.dCount >= 0 ? '+' : '▲'}${Math.abs(d.dCount).toLocaleString('ja-JP')}件）`);
  return ps.length ? `・値引：${ps.join('、')}。` : '';
}
/** 値引の前年差（誘客の差と客単価への影響） */
function discYoyLines(s) {
  const d = s.discCmp; if (!d) return [];
  const out = [];
  const movers = [...d.cats].filter(c => c.lure && c.dCount !== 0).sort((a, b) => Math.abs(b.dCount) - Math.abs(a.dCount)).slice(0, 3)
    .map(c => `${c.cat}${c.dCount > 0 ? '+' : '▲'}${Math.abs(c.dCount).toLocaleString('ja-JP')}件`);
  let line = `・値引による誘客差：利用${d.count.toLocaleString('ja-JP')}件（前年${d.pCount.toLocaleString('ja-JP')}件、${d.dCount >= 0 ? '+' : '▲'}${Math.abs(d.dCount).toLocaleString('ja-JP')}件）`;
  if (movers.length) line += `。増減の大きい分類：${movers.join('、')}`;
  if (d.gp && d.dCount) line += `。1組${d.gp.toFixed(1)}人換算で客数${d.dCount > 0 ? '+' : '▲'}${Math.round(Math.abs(d.dCount) * d.gp).toLocaleString('ja-JP')}人相当（推計）`;
  out.push({ t: line + '。', d: false });
  const eff = [...d.cats].filter(c => Math.abs(c.upEff) >= 3).sort((a, b) => Math.abs(b.upEff) - Math.abs(a.upEff)).slice(0, 3);
  if (eff.length) out.push({ t: `　客単価への影響（1人あたり値引の前年差）：${eff.map(c => `${c.cat}${syen(c.upEff)}`).join('、')}。`, d: true });
  return out;
}

function areaComment(a, stores, ctx) {
  const L = [];
  const P = L.push.bind(L);
  L.push = t => P({ t, d: false });
  const okN = stores.filter(s => s.diff >= 0).length;
  const period = ctx.isFullMonth ? '' : `（${md(ctx.lastDate)}時点）`;
  L.push(`【${ctx.scopeLabel}】売上${man(a.sales)}／予算比${pct(a.rate)}（${sman(a.diff)}）${yoyTxt(a) ? `・${yoyTxt(a)}` : ''}${period}。予算達成${okN}店／${stores.length}店。`);
  if (a.newN && a.exYoy != null) P({ t: `　※新店${a.newN}店（${a.newNames.join('・')}）は前年の実績が少ないため、既存前年比から除いています（既存${a.exN}店${a.exCustYoy != null ? `・既存客数前年比${pct(a.exCustYoy)}` : ''}）。`, d: true });
  if (a.fc) {
    for (const x of forecastLines(a.fc, ctx)) if (!x.d) L.push(x.t);
    const fs = stores.filter(x => x.fc);
    const okF = fs.filter(x => x.fc.landDiff >= 0).length;
    L.push(`　着地で予算達成見込み${okF}店／${fs.length}店。`);
    // 挽回が必要な店：着地で未達見込み、残り期間に必要な予算比が高い順
    const hard = fs.filter(x => x.fc.landDiff < 0 && x.fc.need > 0).sort((x, y) => y.fc.needRate - x.fc.needRate).slice(0, 3);
    if (hard.length) L.push(`・挽回が必要な店（残り期間に必要な予算比が高い順）：${hard.map(x => `${x.name}（必要${pct(x.fc.needRate)}・1日${man(x.fc.needPerDay)}、着地見込み${sman(x.fc.landDiff)}）`).join('、')}。`);
  }
  L.push(`・要因分解：客数要因${sman(a.custEff)}（客数予算比${pct(a.custRate)}）、単価要因${sman(a.upEff)}（客単価${yen(a.up)}、予算${syen(a.up - a.bUp)}）。`);
  if (ctx.multiArea) {
    const by = {};
    stores.forEach(s => { const k = s.area || '（営業部なし）'; (by[k] = by[k] || { k, sales: 0, budget: 0, n: 0, ok: 0 }); by[k].sales += s.sales; by[k].budget += s.budget; by[k].n++; if (s.diff >= 0) by[k].ok++; });
    const list = Object.values(by).sort((x, y) => x.sales / x.budget - y.sales / y.budget);
    L.push(`・営業部別：${list.map(x => `${x.k}${pct(x.sales / x.budget)}（${sman(x.sales - x.budget)}、達成${x.ok}／${x.n}店）`).join('、')}。`);
  }
  const worst = [...stores].sort((x, y) => x.diff - y.diff).filter(s => s.diff < 0).slice(0, 3);
  const best = [...stores].sort((x, y) => y.diff - x.diff).filter(s => s.diff > 0).slice(0, 3);
  if (worst.length) L.push(`・未達額上位：${worst.map(s => `${s.name}${sman(s.diff)}（${pct(s.rate)}）`).join('、')}。`);
  if (best.length) L.push(`・達成額上位：${best.map(s => `${s.name}${sman(s.diff)}（${pct(s.rate)}）`).join('、')}。`);
  // 前年と比べる分析は既存店だけで（新店は前年の実績が少なく、前年比を押し上げて見せるため）
  const E = a.ex && a.ex.hasPrev ? a.ex : null, ay = E || a, exLab = E ? `既存店（新店${E.newN}店を除く）の` : '', exLab2 = E ? '・既存店' : '';
  // 曜日区分：前年があれば1日あたりの売上前年比（予算は自動の按分なので前年を重視）、なければ予算比
  const tY = ay.hasPrev ? ay.byType.filter(x => x.days && x.yoyDay != null).sort((x, y) => x.yoyDay - y.yoyDay) : [];
  if (tY.length) L.push(`・曜日区分（売上前年比・1日あたり${exLab2}）：${tY.map(x => `${x.key}${pct(x.yoyDay)}`).join('、')}。`);
  else { const t = a.byType.filter(x => x.budget > 0).sort((x, y) => x.diff - y.diff); if (t.length) L.push(`・曜日区分：${t.map(x => `${x.key}${pct(x.rate)}`).join('、')}。`); }
  for (const x of custYoyLines(ay, E ? stores.filter(s => !s.isNew) : stores, `${exLab}客数前年比`)) L.push(x);
  if (ay.hasPrev && ay.byBand.some(x => x.pSales > 0)) {
    const b = ay.byBand.filter(x => x.pSales > ay.pSales * 0.02).sort((x, y) => x.pDiff - y.pDiff);
    if (b.length) L.push(`・時間帯（前年比${exLab2}）：${b.map(x => `${x.name}${pct(x.yoy)}（${sman(x.pDiff)}）`).join('、')}。`);
  } else {
    const b = a.byBand.filter(x => x.budget > a.budget * 0.02).sort((x, y) => x.diff - y.diff);
    if (b.length) L.push(`・時間帯：${b.map(x => `${x.name}${pct(x.rate)}（${sman(x.diff)}）`).join('、')}。`);
  }
  for (const x of discRateLines(a, true)) L.push(x.t);
  { const xs = stores.filter(x => x.discBudget != null && x.sales).map(x => ({ x, d: x.discRate - x.discBudget })).sort((p, q) => q.d - p.d);
    const xp = stores.filter(x => x.hasPrev && x.pDiscRate != null).map(x => ({ x, d: x.discRate - x.pDiscRate })).sort((p, q) => q.d - p.d);
    const over = xs.filter(o => o.d >= 0.001), upP = xp.filter(o => o.d >= 0.001);
    if (stores.length > 1 && (over.length || upP.length)) L.push(`　${over.length ? `値引率が予算を上回る店：${over.slice(0, 3).map(o => `${o.x.name}${pct2(o.x.discRate)}（予算${pct2(o.x.discBudget)}・${cpt(o.d)}）`).join('、')}` : ''}${over.length && upP.length ? '。' : ''}${upP.length ? `前年より上がった店：${upP.slice(0, 3).map(o => `${o.x.name}${pt2(o.d)}`).join('、')}` : ''}。`); }
  if (a.discDetail) {
    const dd = a.discDetail;
    L.push(`・値引：税込${man(dd.total)}（値引率${pct(a.discRate)}${E && E.pDiscRate != null ? `、既存店${pct(E.discRate)}・前年${pct(E.pDiscRate)}` : a.pDiscRate != null ? `、前年${pct(a.pDiscRate)}` : ''}）。内訳は${dd.cats.slice(0, 4).map(c => `${c.cat}${Math.round(c.amount / dd.total * 100)}%`).join('、')}。`);
    for (const x of discYoyLines(a)) if (!x.d) L.push(x.t);
  }
  for (const x of payLines(a, stores)) (x.d ? P(x) : L.push(x.t));
  if (ctx.commonWeak.length) L.push(`・共通の不振日：${ctx.commonWeak.map(c => `${md(c.date)}(${c.wd}${c.dt === '日祝日' && c.wd !== '日' ? '・祝' : ''})${pct(c.rate)}`).join('、')}。対象店の大半が低調のため外部要因の確認を。`);
  return L;
}

/** 着地見込みのコメント（店舗・全体共通） */
function forecastLines(f, ctx) {
  if (!f) return [];
  const out = [];
  const rem = `残り${f.remDays}日（${f.remByType.map(x => `${x.key}${x.days}`).join('・')}）`;
  const how = f.mgrStores != null ? (f.mgrStores ? `${rem}は、店長の売上予測がある店（${f.mgrStores}／${f.nStores}店）はその予測、ない店は予算×ここまでの曜日区分別の予算比で見込んだ値` : `${rem}の予算を、ここまでの曜日区分別の予算比で見込んだ値`)
    : f.mgrDays >= f.remDays ? `${rem}は店長の売上予測で見込んだ値` : f.mgrDays ? `${rem}のうち${f.mgrDays}日は店長の売上予測、残りは予算×ここまでの曜日区分別の予算比で見込んだ値` : `${rem}の予算を、ここまでの曜日区分別の予算比で見込んだ値`;
  out.push({ t: `・着地見込み：${man(f.landing)}（月予算${man(f.monthBudget)}比${pct(f.landRate)}・${sman(f.landDiff)}）。${how}。`, d: false });
  if (f.need <= 0) out.push({ t: `　月予算はすでに達成済み（${sman(-f.need)}）。`, d: false });
  else {
    let t = `　予算達成には残り${f.remDays}日で${man(f.need)}、1日平均${man(f.needPerDay)}が必要（残り期間の予算比${pct(f.needRate)}。ここまでの予算比${pct(f.pace)}`;
    const gap = f.needRate - f.pace;
    if (gap >= 0.005) t += `から${pt(gap)}の上積みが必要`;
    else t += `を維持すれば届く水準`;
    out.push({ t: t + '）。', d: false });
  }
  if (f.estDays) out.push({ t: `　※売上集計表に${f.estDays}日分の予算がないため、その日の予算は同じ曜日区分の平均日予算で補っています（祝日は判別できません）。`, d: false });
  if (f.prevBased != null) out.push({ t: `　参考：前年の残り期間の実績×ここまでの前年比で見込むと${man(f.prevBased)}（予算比${pct(f.prevBasedRate)}）。`, d: true });
  return out;
}

/** 原価分析コメント（店舗） */
function costComment(s, ctx) {
  const L = [];
  const head = [];
  if (s.inv) head.push(`値引前原価率${pct2(s.inv.preRate)}`);
  if (s.costRate != null) head.push(`理論原価率${pct(s.costRate)}`);
  if (s.lossRate != null) head.push(`ロス率${pct2(s.lossRate)}`);
  if (s.inv) head.push(`ロス込原価率理論差${pt2(s.inv.gapExLoss)}`);
  else if (s.buyRate != null) head.push(`仕入率${pct(s.buyRate)}`);
  if (s.plc && s.plc.rate != null) head.unshift(`値引後原価率${s.plc.mode === 'land' ? '（見込み）' : ''}${pct(s.plc.rate)}（予算${pct(s.plc.bRate)}）`);
  if (!head.length && s.plc) return plCostLines(s.plc);
  if (!head.length) return [{ t: '原価のデータがありません（売上集計表の「原価」「仕入高」「廃棄額」列とメニュー別データを読み込むと表示されます）。', d: false }];
  L.push({ t: `【原価】${head.join('／')}`, d: false });
  for (const x of plCostLines(s.plc)) L.push(x);
  for (const x of costLines(s, ctx)) L.push(x);
  for (const x of lossLines(s, ctx)) L.push(x);
  for (const x of stockLines(s.stock, ctx)) L.push(x);
  for (const x of (s.inv ? invLines(s, ctx) : gapLines(s, ctx))) L.push(x);
  return L;
}
/** 当月の在庫の動き（月初在庫＝前月の棚卸）と、月末の在庫を月初と同じにするための残りの仕入の目安 */
function stockLines(st, ctx) {
  if (!st) return [];
  const d = ctx.lastDate ? `${ctx.lastDate.getMonth() + 1}/${ctx.lastDate.getDate()}` : '';
  const L = [{ t: `・在庫：月初在庫${man(st.open)}（前月の棚卸）＋当月の仕入${man(st.buy)}−理論の使用額${man(st.use)}−ロス${man(st.loss)}＝今の理論在庫${man(st.now)}${d ? `（${d}時点）` : ''}。`, d: false }];
  const rate = st.open ? st.delta / st.open : 0;
  if (st.delta > 0 && rate >= 0.1) L.push({ t: `　月初より${man(st.delta)}多い（${pct(rate)}増）。仕入が使用を上回っているので、発注量を確認（月末に在庫が多いまま締めると、その分は翌月の原価に回る）。`, d: false });
  else if (st.delta < 0 && rate <= -0.1) L.push({ t: `　月初より${man(-st.delta)}少ない（${pct(-rate)}減）。在庫を使っている状態。月末までに必要な分の仕入を確保。`, d: false });
  else L.push({ t: `　月初とほぼ同じ水準（${sman(st.delta)}）。`, d: true });
  if (st.remainBuy != null && st.remDays > 0) {
    if (st.remainBuy > 0) L.push({ t: `・残りの仕入の目安：月末の在庫を月初と同じ${man(st.open)}で締めるには、残り${st.remDays}日の仕入は${man(st.remainBuy)}まで（1日${man(st.remainBuy / st.remDays)}）。月の理論の使用額${man(st.monthUse)}＋ロス${man(st.monthLoss)}（着地見込みの売上から計算）。`, d: false });
    else L.push({ t: `・残りの仕入の目安：月の理論の使用額＋ロス（${man(st.monthUse + st.monthLoss)}）をすでに${man(-st.remainBuy)}上回る仕入。残り${st.remDays}日は在庫を使い、仕入を最小限に。`, d: false });
  }
  return L;
}
const shortItem = n => n.replace(/\s+/g, ' ').trim();
const unitTxt = (q, u) => `${(Math.round(q * 10) / 10).toLocaleString('ja-JP')}${u}`;
const pt2 = v => Math.abs(v) < 0.00005 ? '±0.00pt' : (v >= 0 ? '+' : '▲') + Math.abs(v * 100).toFixed(2) + 'pt';
const avgOf = a => a.length ? a.reduce((x, y) => x + y, 0) / a.length : null;
/** 原価管理表による原価率理論差（正式） */
function invLines(s, ctx) {
  const i = s.inv, A = ctx.area && ctx.area.inv;
  const out = [];
  const g3 = avgOf(i.trend.slice(-3).map(x => x.gapExLoss).filter(v => v != null));
  const g12 = avgOf(i.trend.slice(0, -1).map(x => x.gapExLoss).filter(v => v != null));
  const cmp = [g3 != null ? `直近3か月平均${pt2(g3)}` : '', ctx.nStores > 1 && A ? `対象店${pt2(A.gapExLoss)}` : ''].filter(Boolean).join('、');
  let t = `・原価率理論差：値引前原価率${pct2(i.preRate)}−理論原価率${pct2(i.theory)}＝${pt2(i.gap)}（${sman(i.gapAmt)}）。ロス率${pct2(i.lossPre)}を除いたロス込原価率理論差は${pt2(i.gapExLoss)}${cmp ? `（${cmp}）` : ''}`;
  if (i.gapExLoss <= -0.005) t += '。理論より使用が少ない（盛り付け不足・仕入や移動の計上漏れ・棚卸の過大計上などの可能性）';
  else if (i.gapExLoss >= 0.005) t += '。理論より使用が多い（盛り付け過多・未計上のロス・棚卸の過少計上などの可能性）';
  out.push({ t: t + '。', d: false });
  // 推移：前年同月から当月までの傾向
  if (i.trend.length >= 6 && g12 != null) {
    const neg = i.trend.filter(x => x.gapExLoss != null && x.gapExLoss <= -0.005).length, posN = i.trend.filter(x => x.gapExLoss != null && x.gapExLoss >= 0.005).length;
    let tr = `　推移：過去${i.trend.length - 1}か月平均${pt2(g12)}`;
    if (neg >= i.trend.length * 0.75) tr += `。${i.trend.length}か月中${neg}か月で▲0.5pt以下と、理論より少ない状態が続いており、単月の棚卸のぶれではなく恒常的な傾向`;
    else if (posN >= i.trend.length * 0.75) tr += `。${i.trend.length}か月中${posN}か月で+0.5pt以上と、理論より多い状態が続いている`;
    else if (Math.abs(i.gapExLoss - g12) >= 0.008) tr += `。今月は平時より${i.gapExLoss < g12 ? 'マイナス' : 'プラス'}に${Math.abs((i.gapExLoss - g12) * 100).toFixed(2)}pt振れている`;
    out.push({ t: tr + '。', d: false });
  }
  if (i.open && i.close) {
    const ch = (i.close - i.open) / i.open;
    out.push({ t: `　棚卸高${man(i.close)}（前月${man(i.open)}・${sman(i.close - i.open)}）${Math.abs(ch) >= 0.1 ? '。棚卸の増減が大きく、単月の理論差がぶれやすい月' : ''}。`, d: Math.abs(ch) < 0.1 });
  }
  if (A && A.catRate && ctx.nStores > 1 && i.preSales) {
    const diffs = i.cats.map(c => ({ cat: c.cat, r: c.cost / i.preSales, a: A.catRate[c.cat] })).filter(c => c.a != null && Math.abs(c.r - c.a) >= 0.003).sort((x, y) => (y.r - y.a) - (x.r - x.a));
    if (diffs.length) out.push({ t: `　大分類別の原価比（値引前売上比）で平均との差が大きい：${diffs.slice(0, 3).map(c => `${c.cat}${pct(c.r)}（平均${pct(c.a)}）`).join('、')}。`, d: true });
  }
  if ((i.lend || 0) !== 0 || (i.borrow || 0) !== 0) out.push({ t: `　店舗間の食材の貸し借り：貸出${man(Math.abs(i.lend || 0))}・借入${man(i.borrow || 0)}。`, d: true });
  return out;
}
/** 理論差（概算）：仕入率−理論原価率。ロスとそれ以外（在庫の増減・使用量の差など）に分ける */
function gapLines(s, ctx) {
  if (s.gapRate == null) return [];
  const cmp = [];
  const b = ctx.area && ctx.area.benchGapRate;
  if (ctx.nStores > 1 && b != null) cmp.push(`対象店平均${pt(b)}`);
  if (s.pGapRate != null) cmp.push(`前年${pt(s.pGapRate)}`);
  const lr = s.lossRate || 0, rest = s.gapRate - lr;
  return [{ t: `・理論差（概算）：仕入率${pct(s.buyRate)}−理論原価率${pct(s.costRate)}＝${pt(s.gapRate)}${cmp.length ? `（${cmp.join('、')}）` : ''}。うちロス${pt(lr)}、在庫の増減・使用量の差など${pt(rest)}。`, d: false }];
}
/** 原価分析コメント（全体） */
function areaCostComment(a, stores, ctx) {
  const L = [], E = a.ex && a.ex.hasPrev ? a.ex : null; // 前年との比較は既存店（新店を除く）で
  const P = L.push.bind(L);
  L.push = t => P({ t, d: false });
  if (a.plc) {
    const c = a.plc, ws = stores.filter(x => x.plc && x.plc.rate != null), lab = c.mode === 'land' ? '見込み' : '実績';
    const over = ws.filter(x => x.plc.rate - x.plc.bRate >= 0.003).sort((x, y) => (y.plc.rate - y.plc.bRate) - (x.plc.rate - x.plc.bRate));
    L.push(`・値引後原価率${c.mode === 'land' ? 'の見込み' : ''}（直営${c.n}店・損益の予算と比較）：${lab}${pct(c.rate)}（予算${pct(c.bRate)}・${cpt(c.rate - c.bRate)}${c.pRate != null ? `／前年${pct(c.pRate)}` : ''}）。原価${c.mode === 'land' ? 'の見込み' : ''}${man(c.cost)}は予算${man(c.bCost)}に対して${cman(c.diff)}（売上の差による分${cman(c.salesEff)}、原価率の差による分${cman(c.rateEff)}）。${ws.length > 1 ? `予算の原価率を上回る${c.mode === 'land' ? '見込みの' : ''}店：${over.slice(0, 3).map(x => `${x.name}${cpt(x.plc.rate - x.plc.bRate)}（${cman(x.plc.rateEff)}）`).join('、') || 'なし'}。` : ''}`);
  }
  if (a.stock) { const up = stores.filter(x => x.stock && x.stock.open && x.stock.delta / x.stock.open >= 0.1).sort((x, y) => y.stock.delta - x.stock.delta); L.push(`・在庫（${a.stock.n}店・月初在庫＝前月の棚卸）：月初${man(a.stock.open)}→今の理論在庫${man(a.stock.now)}（${sman(a.stock.delta)}）。${up.length ? `月初より10%以上増えている店：${up.slice(0, 3).map(x => `${x.name}${sman(x.stock.delta)}`).join('、')}。` : ''}${a.stock.remainBuy != null && a.stock.remDays > 0 ? `月末を月初の在庫で締める残りの仕入の目安は${man(Math.max(0, a.stock.remainBuy))}（残り${a.stock.remDays}日）。` : ''}`); }
  // ブロック長向け：営業部ごとの原価指標
  if (ctx.multiArea) {
    const by = {};
    stores.forEach(x => { const k = x.area || '（営業部なし）'; (by[k] = by[k] || []).push(x); });
    const parts = Object.entries(by).map(([k, xs]) => {
      const pre = sum(xs, x => x.preSales), f = [];
      if (xs.some(x => x.costRate != null)) f.push(`理論原価率${pct(sum(xs, x => x.cost) / pre)}`);
      if (xs.some(x => x.lossRate != null)) f.push(`ロス率${pct2(sum(xs, x => x.loss) / pre)}`);
      const wi = xs.filter(x => x.inv);
      if (wi.length) { const ip = sum(wi, x => x.inv.preSales); f.push(`ロス込理論差${pt2(sum(wi, x => x.inv.cost - x.inv.theory * x.inv.preSales - x.inv.loss) / ip)}${wi.length < xs.length ? `（原価管理表${wi.length}店）` : ''}`); }
      const wm = xs.filter(x => x.menu);
      if (wm.length) f.push(`フード${(sum(wm, x => x.menu.foodQty * x.menu.cust) / sum(wm, x => x.menu.cust)).toFixed(1)}皿/人`);
      return f.length ? `${k}（${xs.length}店）${f.join('・')}` : null;
    }).filter(Boolean);
    if (parts.length) L.push(`・営業部別：${parts.join('、')}。`);
  }
  if (a.lossRate != null) {
    const hi = stores.filter(x => x.lossRate != null).sort((x, y) => y.lossRate - x.lossRate).slice(0, 3);
    const wd = [...a.lossByWd].sort((x, y) => y.loss - x.loss).slice(0, 2);
    L.push(`・ロス：ロス額${man(a.loss)}・ロス率${pct2(a.lossRate)}${E && E.pLossRate != null && E.lossRate != null ? `（既存店${pct2(E.lossRate)}・前年${pct2(E.pLossRate)}）` : a.pLossRate != null ? `（前年${pct2(a.pLossRate)}）` : ''}。${stores.length > 1 ? `ロス率の高い店：${hi.map(x => `${x.name}${pct2(x.lossRate)}`).join('、')}。` : ''}曜日別の上位は${wd.map(x => `${x.key}曜${Math.round(x.loss / a.loss * 100)}%`).join('、')}。`);
  }
  if (a.menu) {
    const m = a.menu, P = a.pMenuAgg;
    const C = E && E.pCostRate != null && E.costRate != null ? E : a;
    const yoyTxt = C.pCostRate != null && C.pCustF ? `（${C === E ? `既存店${pct(E.costRate)}・` : ''}前年${pct(C.pCostRate)}・${pt(C.costRate - C.pCostRate)}。1人あたり原価${syen(C.cost / C.cust - C.pCost / C.pCustF)}、値引前客単価${syen(C.preSales / C.cust - C.pPreSales / C.pCustF)}）` : '';
    L.push(`・原価：理論原価率${pct(a.costRate)}${yoyTxt}。1人あたり食べ放題フード${m.foodQty.toFixed(1)}皿・${Math.round(m.foodG).toLocaleString('ja-JP')}g${P ? `（前年${P.foodQty.toFixed(1)}皿・${Math.round(P.foodG).toLocaleString('ja-JP')}g）` : ''}、精肉${m.meatQty.toFixed(2)}皿、原価${yen(m.costPP)}。`);
    const hi = stores.filter(x => x.costRate != null).sort((x, y) => y.costRate - x.costRate).slice(0, 3);
    if (stores.length > 1) L.push(`　理論原価率の高い店：${hi.map(x => `${x.name}${pct(x.costRate)}${x.menu ? `（${x.menu.foodQty.toFixed(1)}皿/人）` : ''}`).join('、')}。`);
  }
  if (a.inv) {
    const v = stores.filter(x => x.inv).sort((x, y) => x.inv.gapExLoss - y.inv.gapExLoss);
    L.push(`・原価率理論差（原価管理表）：値引前原価率${pct2(a.inv.preRate)}−理論原価率${pct2(a.inv.theory)}＝${pt2(a.inv.gap)}、ロス込${pt2(a.inv.gapExLoss)}。${v.length > 1 ? `ロス込理論差のマイナスが大きい店：${v.slice(0, 3).map(x => `${x.name}${pt2(x.inv.gapExLoss)}`).join('、')}／プラス寄りの店：${v.slice(-2).reverse().map(x => `${x.name}${pt2(x.inv.gapExLoss)}`).join('、')}。` : ''}`);
    const chronic = v.filter(x => x.inv.trend.length >= 6 && x.inv.trend.filter(t => t.gapExLoss != null && t.gapExLoss <= -0.005).length >= x.inv.trend.length * 0.75);
    if (chronic.length) L.push(`　1年を通して理論より少ない状態が続く店：${chronic.map(x => x.name).join('、')}（理論登録・盛り付け基準・棚卸方法の確認を）。`);
  } else if (a.gapRate != null) {
    const g = stores.filter(x => x.gapRate != null).sort((x, y) => y.gapRate - x.gapRate);
    L.push(`・理論差（概算＝仕入率−理論原価率）：${pt(a.gapRate)}${E && E.pGapRate != null && E.gapRate != null ? `（既存店${pt(E.gapRate)}・前年${pt(E.pGapRate)}）` : a.pGapRate != null ? `（前年${pt(a.pGapRate)}）` : ''}。${stores.length > 1 ? `差の大きい店：${g.slice(0, 3).map(x => `${x.name}${pt(x.gapRate)}（うちロス${pt(x.lossRate || 0)}）`).join('、')}。` : ''}`);
  }
  if (a.menu && a.menu.courses.length >= 2 && stores.length > 1) {
    const prem = stores.filter(x => x.menu).map(x => ({ x, p: sum(x.menu.courses.filter(c => /プレミアム/.test(c.name)), c => c.share) })).sort((u, v) => v.p - u.p);
    const drk = stores.filter(x => x.menu && x.menu.drink).sort((u, v) => v.menu.drink.alcRate - u.menu.drink.alcRate);
    if (a.menu.drink && drk.length > 1) L.push(`・飲み放題比率：ソフトドリンク${pct(a.menu.drink.softRate)}${a.menu.drink.lunchRate != null ? `・ランチソフト${pct(a.menu.drink.lunchRate)}` : ''}・アルコール${pct(a.menu.drink.alcRate)}（対象店計）。アルコールの高い店 ${drk.slice(0, 2).map(x => `${x.name}${pct(x.menu.drink.alcRate)}`).join('、')}／低い店 ${drk.slice(-2).reverse().map(x => `${x.name}${pct(x.menu.drink.alcRate)}`).join('、')}。`);
    if (prem.length && prem[0].p > 0) L.push(`・コース構成：プレミアム比率の高い店 ${prem.slice(0, 3).map(u => `${u.x.name}${pct(u.p)}`).join('、')}／低い店 ${prem.slice(-2).reverse().map(u => `${u.x.name}${pct(u.p)}`).join('、')}。`);
  }
  if (!L.length) L.push('原価のデータがありません。');
  return L;
}

/* ===== 前月の課題のその後（連続する2か月を比べる） ===== */
/** s0：前の月の店舗（または全体）、s1：次の月。前の月の課題ごとに、次の月の値と状況を返す */
function followUp(s0, s1) {
  if (!s0 || !s1) return [];
  const out = [];
  const add = (label, r0, r1, lowerBetter, unit) => { if (r0 == null || r1 == null || !isFinite(r0) || !isFinite(r1)) return;
    const d = Math.round((r1 - r0) * (lowerBetter ? -1 : 1) * (unit === 'loss' ? 10000 : 1000)) / (unit === 'loss' ? 10000 : 1000); // 表示の桁で丸めてから判定
    if (unit === 'loss' && Math.abs(d) < 0.0005) return; // ロス率は変化があるときだけ
    const th = unit === 'loss' ? 0.0005 : 0.02;
    const st = (unit === 'rate' || unit === 'yoy') && !lowerBetter && r1 >= 1 ? 'solved' : d >= th ? 'better' : d <= -th ? 'worse' : 'flat';
    out.push({ label, r0, r1, unit, lowerBetter, st }); };
  add('予算比', s0.rate, s1.rate, false, 'rate');
  // 未達だった曜日区分（未達額の大きい順に2つ）
  s0.byType.filter(t => t.budget > 0 && t.diff < 0).sort((a, b) => a.diff - b.diff).slice(0, 2).forEach(t => { const u = s1.byType.find(x => x.key === t.key); if (u && u.budget > 0) add(t.key, t.rate, u.rate, false, 'rate'); });
  if (s0.hasPrev && s1.hasPrev) {
    // 時間帯・曜日区分×時間帯は前年比で（時間帯の予算は按分のため）
    s0.byBand.filter(b => b.pSales > 0 && b.pDiff < 0).sort((a, b) => a.pDiff - b.pDiff).slice(0, 2).forEach(b => { const u = s1.byBand.find(x => x.key === b.key); if (u && u.yoy != null) add(`${b.name}（前年比）`, b.yoy, u.yoy, false, 'yoy'); });
    let w = null; s0.grid.forEach((row, ti) => row.forEach((c, bi) => { if (c.dayDiff == null || c.yoyDay == null || c.off || c.same === false) return; const imp = c.dayDiff * c.d; if (imp < 0 && (!w || imp < w.imp)) w = { imp, ti, bi }; }));
    if (w) { const c0 = s0.grid[w.ti][w.bi], c1 = s1.grid[w.ti][w.bi]; if (c1 && c1.yoyDay != null) add(`${DAYTYPES[w.ti]}×${BANDS[w.bi].name}（前年比）`, c0.yoyDay, c1.yoyDay, false, 'yoy'); }
  } else {
    s0.byBand.filter(b => b.budget > s0.budget * 0.02 && b.diff < 0).sort((a, b) => a.diff - b.diff).slice(0, 2).forEach(b => { const u = s1.byBand.find(x => x.key === b.key); if (u && u.budget > 0) add(b.name, b.rate, u.rate, false, 'rate'); });
    let w = null; s0.grid.forEach((row, ti) => row.forEach((c, bi) => { const d = c.sales - c.budget; if (c.budget > 0 && !c.off && d < 0 && (!w || d < w.d)) w = { d, ti, bi }; }));
    if (w) { const c0 = s0.grid[w.ti][w.bi], c1 = s1.grid[w.ti][w.bi]; if (c1 && c1.budget > 0) add(`${DAYTYPES[w.ti]}×${BANDS[w.bi].name}`, c0.sales / c0.budget, c1.sales / c1.budget, false, 'rate'); }
  }
  if (s0.custRate != null && s0.custRate < 1 && s0.custEff < 0) add('客数予算比', s0.custRate, s1.custRate, false, 'rate');
  if (s0.lossRate != null && s1.lossRate != null) add('ロス率', s0.lossRate, s1.lossRate, true, 'loss');
  // 同じ名前が重なったら最初のものだけ
  return out.filter((x, i) => out.findIndex(y => y.label === x.label) === i);
}
const FU_TXT = { solved: '解消（予算達成・前年超え）', better: '改善中', flat: '横ばい（課題が続いている）', worse: '悪化' };
/** 1行のコメント（状況ごとにまとめる）。L0・L1：月の呼び名（例「10月」「11月途中」） */
function followUpLine(items, L0, L1, viewingLater) {
  if (!items.length) return null;
  const f = (x, v) => x.unit === 'loss' ? pct2(v) : pct(v);
  const head = viewingLater ? `・${L0}の課題のその後（${L0}→${L1}）` : `・${L0}の課題の${L1}の状況（${L0}→${L1}）`;
  const parts = ['worse', 'flat', 'better', 'solved'].map(st => { const xs = items.filter(x => x.st === st); return xs.length ? `${FU_TXT[st]}：${xs.map(x => `${x.label} ${f(x, x.r0)}→${f(x, x.r1)}`).join('、')}` : null; }).filter(Boolean);
  return { t: `${head}：${parts.join('／')}。`, d: false };
}

/** FC企業のコメント：会社合計 → 着地 → 店舗ごと → 客数・単価 → 原価・ロス */
function companyLines(c, isFullMonth) {
  const L = [], n = c.stores.length;
  L.push({ t: `【${c.diff >= 0 ? '予算達成' : '予算未達'}】${c.name}（${c.kind || 'FC'}${n}店）売上${man(c.sales)}／予算比${pct(c.rate)}（${sman(c.diff)}）${yoyTxt(c) ? `・${yoyTxt(c)}` : ''}。予算達成${c.okN}店／${n}店。`, d: false });
  if (c.fc) L.push({ t: `・着地見込み：${man(c.fc.landing)}（月予算比${pct(c.fc.landRate)}・${sman(c.fc.landDiff)}）。${c.fc.need > 0 ? `達成には残り${c.fc.remDays}日で1日${man(c.fc.needPerDay)}（1店あたり${man(c.fc.needPerDay / n)}）が必要。` : '月予算は達成済み。'}`, d: false });
  if (n > 1) {
    const ng = c.stores.filter(s => s.diff < 0).sort((a, b) => a.diff - b.diff), ok = c.stores.filter(s => s.diff >= 0).sort((a, b) => b.diff - a.diff);
    const nm = s => s.name.replace(/^焼肉きんぐ/, '');
    if (ng.length) L.push({ t: `・店舗別の未達：${ng.slice(0, 4).map(s => `${nm(s)} ${sman(s.diff)}（${pct(s.rate)}）`).join('、')}${ng.length > 4 ? ` ほか${ng.length - 4}店` : ''}。`, d: false });
    if (ok.length) L.push({ t: `・店舗別の達成：${ok.slice(0, 4).map(s => `${nm(s)} ${sman(s.diff)}（${pct(s.rate)}）`).join('、')}${ok.length > 4 ? ` ほか${ok.length - 4}店` : ''}。`, d: false });
    const yo = c.stores.filter(s => s.yoy != null && !s.isNew);
    if (yo.length > 1) { const lo = [...yo].sort((a, b) => a.yoy - b.yoy)[0]; if (lo.yoy < 1) L.push({ t: `・店舗別の前年比：いちばん低いのは${nm(lo)}（前年比${pct(lo.yoy)}）。`, d: true }); }
  }
  L.push({ t: `・要因分解：客数要因${sman(c.custEff)}（客数予算比${pct(c.custRate)}${c.custYoy ? `・${yoyTxt(c, 'cust').replace('客数', '')}` : ''}）、単価要因${sman(c.upEff)}（客単価${Math.round(c.up).toLocaleString('ja-JP')}円）。`, d: false });
  // PayPay はオーナー資料（FC企業のコメント）には出さない（販促タブで見る）
  if (c.inv) L.push({ t: `・原価（原価管理表${c.inv.n}店）：原価率${pct(c.inv.preRate)}、理論原価率${pct(c.inv.theory)}、理論差${pt(c.inv.gap)}。`, d: false });
  else if (c.gapRate != null) L.push({ t: `・原価（概算）：仕入率${pct(c.buyRate)}、理論原価率${pct(c.costRate)}、理論差${pt(c.gapRate)}。`, d: false });
  if (c.lossRate != null) L.push({ t: `・ロス：廃棄率${pct(c.lossRate)}。`, d: true });
  return L;
}
/** detail：false＝簡潔版、true＝詳細版、'sum'＝要約（要約の行がなければ簡潔版）。d:true は詳細版だけ、s:true は簡潔版だけ、m:true は要約だけ */
function commentText(lines, detail) {
  if (detail === 'sum') { const m = lines.filter(l => l.m); if (m.length) return m.map(l => l.t).join('\n'); detail = false; }
  return lines.filter(l => !l.m && (detail ? !l.s : !l.d)).map(l => l.t).join('\n');
}

/* ===== シフト（パターンシフト基本線：店ごとの .xlsx「<店番号>_焼肉きんぐ_<店名>.xlsx」）=====
 * 「個人別週間」シート（1人1行・曜日ごとの勤務可能時間「17:00-21:30」）から、曜日×時間の出勤可能人数と登録人時を出す。
 * 必要人数は、各曜日シートの「必要人数（入力）」行（なければ「週間充足」の「必要人数」行）に数字が入っていたときだけ使う。
 */
const SH_DAYS = ['月', '火', '水', '木', '金', '土', '日', '祝'];
const SH_SLOTS = 60; // 30分ごと・0:00〜29:30（24時超えの「25:00」もそのまま）
const isShiftBook = wb => !!(wb && wb.SheetNames && wb.SheetNames.includes('個人別週間'));
const shTime = s => { const m = String(s == null ? '' : s).match(/(\d{1,2})\s*[:：]\s*(\d{2})/); return m ? +m[1] + +m[2] / 60 : null; };
function shRange(v) {
  const m = String(v == null ? '' : v).match(/(\d{1,2}\s*[:：]\s*\d{2})\s*[-－~〜～]\s*(\d{1,2}\s*[:：]\s*\d{2})/);
  if (!m) return null;
  const a = shTime(m[1]); let b = shTime(m[2]);
  if (b <= a) b += 24;
  return b > a ? [a, b] : null;
}
const shSlotTxt = s => `${Math.floor(s / 2)}:${s % 2 ? '30' : '00'}`;
const shKey = c => String(c == null ? '' : c).trim().replace(/^0+/, '');
function extractShift(XLSX, wb, fileName) {
  if (!isShiftBook(wb)) return null;
  const rows = n => wb.Sheets[n] ? XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, raw: false, defval: '' }) : [];
  const t = v => String(v == null ? '' : v).trim();
  const P = rows('個人別週間');
  const title = t((P[0] || [])[0]), tm = title.match(/^(.*?)[（(](\d{3,6})[）)]/), fm = String(fileName || '').match(/^(\d{3,6})_(?:[^_]*_)?(.+?)\.[a-z]+$/i);
  const h = P.findIndex(r => r.some(c => t(c) === '氏名') && r.some(c => /^月曜?$/.test(t(c))));
  if (h < 0) return null;
  const H = P[h].map(t), ci = re => H.findIndex(c => re.test(c));
  const cName = ci(/^氏名$/), cPos = ci(/^ポジ/), cSt = ci(/^状態$/), cNo = ci(/^No$/i), cId = ci(/^従業員(番号|コード)/);
  const dCols = SH_DAYS.map(d => ci(new RegExp(`^${d}(曜日?|日)?$`)));
  const people = [];
  for (let r = h + 1; r < P.length; r++) {
    const x = P[r] || [], nm = t(x[cName]);
    if (!nm || /^合計/.test(nm) || (cNo >= 0 && !t(x[cNo]))) continue;
    people.push({ id: cId >= 0 ? t(x[cId]) : '', name: nm, pos: cPos >= 0 ? t(x[cPos]) : '', st: cSt >= 0 ? t(x[cSt]) : '', raw: dCols.map(c => c >= 0 ? t(x[c]) : ''), days: dCols.map(c => c >= 0 ? shRange(x[c]) : null) });
  }
  // 在籍・提出・未提出（「週間充足」の3行目の文）。なければ人数から
  const W = rows('週間充足'), info = W.slice(0, 6).map(r => r.map(t).join(' ')).join(' ');
  const num = re => { const m = info.match(re); return m ? +m[1] : null; };
  const counts = { zai: num(/在籍\s*(\d+)\s*名/), sub: num(/(?:^|[^未])提出\s*(\d+)\s*名/), unsub: num(/未提出\s*(\d+)\s*名/), excl: num(/除外\s*(\d+)\s*名/) };
  const U = rows('未提出者一覧'), uh = U.findIndex(r => r.some(c => t(c) === '氏名')), unsub = [];
  if (uh >= 0) {
    const UH = U[uh].map(t), un = UH.indexOf('氏名'), up = UH.findIndex(c => /^ポジ/.test(c)), uk = UH.indexOf('区分'), u0 = UH.findIndex(c => /^No$/i.test(c));
    for (let r = uh + 1; r < U.length; r++) { const x = U[r] || [], nm = t(x[un]); if (!nm || /^合計/.test(nm) || (u0 >= 0 && !t(x[u0]))) continue; unsub.push({ name: nm, pos: up >= 0 ? t(x[up]) : '', kind: uk >= 0 ? t(x[uk]) : '' }); }
  }
  if (counts.unsub == null) counts.unsub = unsub.length + people.filter(p => !p.days.some(Boolean)).length;
  if (counts.sub == null) counts.sub = people.filter(p => p.days.some(Boolean)).length;
  if (counts.zai == null) counts.zai = counts.sub + counts.unsub;
  // 必要人数：時刻の並んだ行（「8:00」「8:30」…）で列と時刻を合わせて読む
  const need = {}; let hasNeed = false;
  const readNeed = (V, dayOf) => {
    const isT = c => /^\d{1,2}:\d{2}$/.test(t(c));
    const tr = V.findIndex(r => r.filter(isT).length >= 4); if (tr < 0) return;
    const tc = V[tr].map(c => isT(c) ? Math.round(shTime(c) * 2) : null);
    V.forEach(r => { const d = dayOf(r); if (d == null || d < 0) return;
      tc.forEach((s, c) => { if (s == null || s >= SH_SLOTS) return; const raw = t(r[c]); if (raw === '') return; const v = parseFloat(raw.replace(/[,，人名]/g, '')); if (!isFinite(v)) return; (need[d] = need[d] || {})[s] = v; hasNeed = true; }); });
  };
  SH_DAYS.slice(0, 7).forEach((d, j) => readNeed(rows(d + '曜'), r => r.slice(0, 8).some(c => /^必要人数/.test(t(c))) ? j : null));
  if (!hasNeed) readNeed(W, r => /^必要人数/.test(t(r[1])) ? SH_DAYS.indexOf(t(r[0]).replace(/曜日?$/, '')) : null);
  return { code: (tm && tm[2]) || (fm && fm[1]) || '', name: tm ? tm[1].replace(/^焼肉きんぐ\s*/, '').trim() : fm ? fm[2] : '', file: fileName || '', people, counts, unsub, need: hasNeed ? need : null };
}
/** ポジ：'' 全員／'H' ホール／'K' キッチン／'O' そのほか（兼務・店舗） */
const shPosOk = (p, pos) => !pos || (pos === 'O' ? p.pos !== 'H' && p.pos !== 'K' : p.pos === pos);
/** 曜日×30分の出勤可能人数（half[d][s]）と曜日ごとの登録人時（hrs[d]）、表示する時間の範囲（h0〜h1時） */
function shiftGrid(sh, pos) {
  const half = SH_DAYS.map(() => Array(SH_SLOTS).fill(0)), hrs = SH_DAYS.map(() => 0);
  sh.people.filter(p => shPosOk(p, pos)).forEach(p => p.days.forEach((r, d) => {
    if (!r) return; hrs[d] += r[1] - r[0];
    for (let s = Math.floor(r[0] * 2); s < Math.ceil(r[1] * 2) && s < SH_SLOTS; s++) half[d][s] += Math.max(0, Math.min(r[1], (s + 1) / 2) - Math.max(r[0], s / 2)) * 2;
  }));
  let s0 = SH_SLOTS, s1 = 0;
  sh.people.forEach(p => p.days.forEach(r => { if (r) { s0 = Math.min(s0, Math.floor(r[0] * 2)); s1 = Math.max(s1, Math.ceil(r[1] * 2)); } }));
  if (sh.need) Object.values(sh.need).forEach(o => Object.keys(o).forEach(s => { s0 = Math.min(s0, +s); s1 = Math.max(s1, +s + 1); }));
  if (s0 >= s1) { s0 = 16; s1 = 48; }
  const h0 = Math.floor(s0 / 2), h1 = Math.ceil(s1 / 2);
  // 1時間ごと：人数＝その1時間の平均、不足＝その1時間の30分2コマのうち少ない方（必要人数との差）
  const hour = SH_DAYS.map((_, d) => { const o = []; for (let hh = h0; hh < h1; hh++) { const a = half[d][hh * 2], b = half[d][hh * 2 + 1], n = sh.need && !pos && sh.need[d] ? [sh.need[d][hh * 2], sh.need[d][hh * 2 + 1]] : [null, null];
    const gaps = [n[0] != null ? a - n[0] : null, n[1] != null ? b - n[1] : null].filter(v => v != null);
    o.push({ h: hh, n: (a + b) / 2, need: n.some(v => v != null) ? Math.max(...n.filter(v => v != null)) : null, gap: gaps.length ? Math.min(...gaps) : null }); } return o; });
  return { half, hrs, week: hrs.slice(0, 7).reduce((x, y) => x + y, 0), h0, h1, hour };
}
/** 必要人数に足りない時間帯（続いている30分のコマをまとめる）。必要人数が入っていなければ null */
function shiftShort(sh) {
  if (!sh || !sh.need) return null;
  const g = shiftGrid(sh, ''), out = [];
  for (let d = 0; d < 7; d++) { let run = null; const nd = sh.need[d] || {};
    for (let s = 0; s <= SH_SLOTS; s++) { const n = s < SH_SLOTS ? nd[s] : null, v = n != null ? g.half[d][s] - n : null;
      if (v != null && v < -0.01) { if (!run) run = { d, s0: s, s1: s + 1, min: v, h: 0 }; else { run.s1 = s + 1; run.min = Math.min(run.min, v); } run.h += -v / 2; }
      else if (run) { out.push(run); run = null; } } }
  return out.map(r => ({ ...r, day: SH_DAYS[r.d], from: shSlotTxt(r.s0), to: shSlotTxt(r.s1), max: Math.ceil(-r.min - 1e-9) }));
}
/** 前月との比較：曜日別の人時の差、1時間ごとの平均人数の差、いなくなった人・新しく登録した人（従業員番号、なければ氏名で照合） */
function shiftDiff(sh, prev, pos) {
  if (!sh || !prev) return null;
  const a = shiftGrid(sh, pos || ''), b = shiftGrid(prev, pos || ''), h0 = Math.min(a.h0, b.h0), h1 = Math.max(a.h1, b.h1);
  const hour = SH_DAYS.map((_, d) => { const o = []; for (let hh = h0; hh < h1; hh++) { const n = (a.half[d][hh * 2] + a.half[d][hh * 2 + 1]) / 2, p = (b.half[d][hh * 2] + b.half[d][hh * 2 + 1]) / 2; o.push({ h: hh, n, p, diff: n - p }); } return o; });
  const key = p => p.id || p.name, act = x => x.people.filter(p => p.days.some(Boolean) && shPosOk(p, pos || ''));
  const ka = new Set(act(sh).map(key)), kb = new Set(act(prev).map(key));
  return { week: a.week - b.week, wCur: a.week, wPrev: b.week, hrs: a.hrs.map((v, d) => v - b.hrs[d]), hour, h0, h1,
    gone: act(prev).filter(p => !ka.has(key(p))), added: act(sh).filter(p => !kb.has(key(p))), unsub: (sh.counts.unsub || 0) - (prev.counts.unsub || 0) };
}
/** 月ごとの推移：[{ym, week, hall, kitchen, unsub, zai}] */
const shiftTrend = list => list.filter(x => x && x.sh).map(x => ({ ym: x.ym, week: shiftGrid(x.sh, '').week, hall: shiftGrid(x.sh, 'H').week, kitchen: shiftGrid(x.sh, 'K').week, unsub: x.sh.counts.unsub || 0, zai: x.sh.counts.zai || 0 }));
const shSgn = (v, u) => `${v >= 0 ? '+' : '▲'}${Math.abs(v) >= 10 ? Math.abs(Math.round(v)) : Math.abs(Math.round(v * 10) / 10)}${u || ''}`;
/** 前月比のコメント */
function shiftDiffLines(D, o) {
  if (!D) return [];
  const L = [], days = D.hrs.slice(0, 7).map((v, d) => ({ d: SH_DAYS[d], v })).filter(x => Math.abs(x.v) >= 0.5).sort((x, y) => x.v - y.v);
  const down = days.filter(x => x.v < 0);
  L.push({ t: `・前月比（${o && o.prevLabel ? o.prevLabel : '前月'}）：週の登録人時 ${shSgn(D.week, 'h')}（${Math.round(D.wPrev)}h→${Math.round(D.wCur)}h）${down.length ? `。減った曜日：${down.slice(0, 3).map(x => `${x.d}${shSgn(x.v, 'h')}`).join('・')}` : ''}` });
  const cells = []; D.hour.slice(0, 7).forEach((r, d) => r.forEach(c => { if (c.diff <= -1) cells.push({ d, ...c }); }));
  cells.sort((x, y) => x.diff - y.diff);
  if (cells.length) L.push({ t: `　人数が減った時間：${cells.slice(0, 3).map(c => `${SH_DAYS[c.d]}曜${c.h}時台${shSgn(c.diff, '人')}`).join('、')}${cells.length > 3 ? ` ほか${cells.length - 3}か所` : ''}`, d: true });
  if (D.gone.length) L.push({ t: `・前月にいて今月の登録がない人：${D.gone.length}名（${D.gone.slice(0, 8).map(p => `${p.name}${p.pos ? `・${p.pos}` : ''}`).join('、')}${D.gone.length > 8 ? ' ほか' : ''}）` });
  if (D.added.length) L.push({ t: `・新しく登録した人：${D.added.length}名（${D.added.slice(0, 8).map(p => `${p.name}${p.pos ? `・${p.pos}` : ''}`).join('、')}${D.added.length > 8 ? ' ほか' : ''}）`, d: !D.gone.length });
  return L;
}
const shH = v => `${v >= 100 ? Math.round(v) : Math.round(v * 10) / 10}h`;
/** 店舗のコメント（シフトタブ） */
function shiftLines(sh, o) {
  if (!sh) return [{ t: 'この店舗のシフト表（パターンシフト基本線）がありません。' }];
  const g = shiftGrid(sh, ''), gH = shiftGrid(sh, 'H'), gK = shiftGrid(sh, 'K'), L = [], c = sh.counts || {};
  const wd = g.hrs.slice(0, 7).map((v, d) => ({ d: SH_DAYS[d], v })), wk = wd.slice(0, 5).reduce((t, x) => t + x.v, 0) / 5, we = (wd[5].v + wd[6].v) / 2;
  L.push({ t: `・週の登録人時：${shH(g.week)}（ホール${shH(gH.week)}・キッチン${shH(gK.week)}）${o && o.label ? `　※${o.label}` : ''}` });
  L.push({ t: `・曜日別の登録人時：${wd.map(x => `${x.d}${Math.round(x.v)}`).join('・')}（平日平均${Math.round(wk)}h・土日平均${Math.round(we)}h）` });
  const mn = [...wd].sort((x, y) => x.v - y.v)[0];
  L.push({ t: `　最も少ない曜日：${mn.d}曜 ${shH(mn.v)}`, d: true });
  L.push({ t: `・提出状況：在籍${c.zai}名・提出${c.sub}名・未提出${c.unsub}名${sh.unsub && sh.unsub.length ? `（${sh.unsub.map(u => u.name).join('、')}）` : ''}` });
  if (o && o.prev) L.push(...shiftDiffLines(shiftDiff(sh, o.prev), o));
  const sh2 = shiftShort(sh);
  if (!sh2) L.push({ t: '・必要人数：シフト表の「必要人数（入力）」が空欄のため、不足は出していません（入力すると不足の時間帯が出ます）' });
  else if (!sh2.length) L.push({ t: '・必要人数との比較：不足する時間帯はありません' });
  else {
    const tot = sh2.reduce((t, r) => t + r.h, 0), top = [...sh2].sort((x, y) => y.h - x.h);
    L.push({ t: `・不足：${sh2.length}か所・計${shH(tot)}（${top.slice(0, 3).map(r => `${r.day}曜${r.from}〜${r.to}最大${r.max}名`).join('、')}${top.length > 3 ? ' ほか' : ''}）` });
    if (top.length > 3) L.push({ t: `　すべて：${sh2.map(r => `${r.day}${r.from}〜${r.to}（−${r.max}）`).join('、')}`, d: true });
  }
  return L;
}
/** エリアのコメント（シフトタブ） */
function shiftAreaLines(list, o) {
  const xs = list.filter(x => x.sh);
  if (!xs.length) return [{ t: 'シフト表（パターンシフト基本線）がまだ読めていません。' }];
  const L = [], gs = xs.map(x => ({ ...x, g: shiftGrid(x.sh, ''), short: shiftShort(x.sh) }));
  const avg = gs.reduce((t, x) => t + x.g.week, 0) / gs.length;
  L.push({ t: `・シフト表：${o && o.label ? `${o.label}・` : ''}${xs.length}／${list.length}店分` });
  L.push({ t: `・登録人時（1店・週の平均）：${Math.round(avg)}h` });
  const lo = [...gs].sort((x, y) => x.g.week - y.g.week).slice(0, 3);
  if (gs.length > 1) L.push({ t: `・登録人時が少ない店：${lo.map(x => `${x.name} ${Math.round(x.g.week)}h`).join('、')}` });
  const ds = xs.filter(x => x.prev).map(x => ({ name: x.name, D: shiftDiff(x.sh, x.prev) }));
  if (ds.length) { const dn = ds.filter(x => x.D.week <= -1).sort((x, y) => x.D.week - y.D.week);
    L.push({ t: `・前月比${o && o.prevLabel ? `（${o.prevLabel}）` : ''}：${dn.length ? `登録人時が減った店 ${dn.length}店（${dn.slice(0, 4).map(x => `${x.name}${shSgn(x.D.week, 'h')}`).join('、')}${dn.length > 4 ? ' ほか' : ''}）` : '登録人時が減った店はありません'}` });
    const gone = ds.reduce((t, x) => t + x.D.gone.length, 0); if (gone) L.push({ t: `　前月にいて今月の登録がない人：計${gone}名（${ds.filter(x => x.D.gone.length).map(x => `${x.name}${x.D.gone.length}名`).join('、')}）`, d: true }); }
  const un = gs.filter(x => (x.sh.counts.unsub || 0) > 0);
  L.push({ t: un.length ? `・未提出：計${un.reduce((t, x) => t + x.sh.counts.unsub, 0)}名（${un.map(x => `${x.name}${x.sh.counts.unsub}名`).join('、')}）` : '・未提出：なし' });
  const withNeed = gs.filter(x => x.short);
  if (withNeed.length) {
    const ng = withNeed.filter(x => x.short.length);
    L.push({ t: `・必要人数：入力あり${withNeed.length}店${ng.length ? `。不足あり：${ng.map(x => `${x.name}（${x.short.length}か所）`).join('、')}` : '。不足なし'}` });
  } else L.push({ t: '・必要人数：どの店も未入力のため、人数の多い少ないで見てください（各店のシフト表の黄色の行に入れると不足が出ます）', d: true });
  return L;
}

/* ===== JustPass（スプレッドシート「JustPass　受付データ実績」：月ごとのシート「2026.11」に店ごと・受付方法ごとの受付数・CA数・CA率）===== */
/** 月のシートの見出し（「店舗コード」と「受付数」がある行）で見分ける。アプリ会員数も同じ名前のシートなので中身で区別 */
function isJustpassBook(XLSX, wb) {
  const n = wb.SheetNames.find(x => memSheetYm(x) && wb.Sheets[x]); if (!n) return false;
  const v = XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, raw: true, defval: '', range: 0 }).slice(0, 8);
  return v.some(r => r.some(c => String(c).trim() === '店舗コード') && r.some(c => String(c).trim() === '受付数') && r.some(c => /^CA(数|率)$/.test(String(c).trim())));
}
/** → { months: { '2026-11': { code: { name, fc, ch: [[受付方法, 受付数, CA数]], tot: [受付数, CA数, CA率], app: アプリ予約比率 } } }, chans: [受付方法], latest }。店番号は先頭の0を取ったもの */
function extractJustpass(XLSX, wb) {
  const out = { months: {}, chans: [] };
  const num = v => { if (v == null || v === '') return null; if (typeof v === 'number') return v; const t = String(v).replace(/[,\s]/g, ''); if (!t || /^[-－]$/.test(t)) return null; const x = parseFloat(t); return isFinite(x) ? x : null; };
  const rate = v => { const x = num(v); if (x == null) return null; return /%/.test(String(v)) || x > 1.5 ? x / 100 : x; };
  wb.SheetNames.forEach(sn => {
    const ym = memSheetYm(sn); if (!ym || !wb.Sheets[sn]) return;
    const v = XLSX.utils.sheet_to_json(wb.Sheets[sn], { header: 1, raw: true, defval: '' });
    const h = v.findIndex(r => r.some(c => String(c).trim() === '店舗コード') && r.some(c => String(c).trim() === '受付数')); if (h < 1) return;
    const H = v[h].map(c => String(c).trim()), top = v[h - 1].map(c => String(c == null ? '' : c).trim());
    const cCode = H.indexOf('店舗コード'), cName = H.indexOf('店舗名'), cFc = H.findIndex(c => /^直\s*[\/／]\s*FC$/.test(c)), cApp = H.findIndex(c => /アプリ予約比率/.test(c));
    // 受付方法ごとの3列（受付数・CA数・CA率）。受付方法の名前は1行上（結合セルなので左端の列）
    const chs = []; H.forEach((c, j) => { if (c !== '受付数') return; let nm = ''; for (let k = j; k >= Math.max(0, j - 2) && !nm; k--) nm = top[k]; chs.push({ name: nm || `受付${chs.length + 1}`, j }); });
    const M = {};
    for (let r = h + 1; r < v.length; r++) {
      const code = String(v[r][cCode] == null ? '' : v[r][cCode]).trim().replace(/^0+/, ''); if (!/^\d+$/.test(code)) continue;
      const ch = [], rec = { name: cName >= 0 ? String(v[r][cName] || '').trim() : '', fc: cFc >= 0 ? String(v[r][cFc] || '').trim() : '', ch, tot: null, app: cApp >= 0 ? rate(v[r][cApp]) : null };
      chs.forEach(c => { const a = num(v[r][c.j]), x = num(v[r][c.j + 1]); if (/^合計$/.test(c.name)) rec.tot = [a, x, rate(v[r][c.j + 2]) != null ? rate(v[r][c.j + 2]) : a ? x / a : null]; else ch.push([c.name, a, x]); });
      if (!rec.tot) { const a = ch.reduce((t, x) => t + (x[1] || 0), 0), x = ch.reduce((t, y) => t + (y[2] || 0), 0); rec.tot = [a, x, a ? x / a : null]; }
      if (!rec.tot[0]) continue; // 受付のない月（先の月のシートなど）は入れない
      M[code] = rec;
      ch.forEach(x => { if (!out.chans.includes(x[0])) out.chans.push(x[0]); });
    }
    if (Object.keys(M).length) out.months[ym] = M;
  });
  const ks = Object.keys(out.months).sort(); out.latest = ks[ks.length - 1] || null;
  return out;
}
/** 店の直近n か月（ym まで）。{ ym, tot, ch, app } の配列（古い順） */
function jpSeries(J, code, ym, n) {
  if (!J) return [];
  const c = String(code).replace(/^0+/, '');
  return Object.keys(J.months).filter(k => !ym || k <= ym).sort().slice(-(n || 3)).map(k => ({ ym: k, ...(J.months[k][c] || {}) })).filter(x => x.tot);
}
/** 満卓率の分析に添える JustPass の文（直近3か月の受付数とキャンセル率の動き） */
function justpassLines(J, code, ym) {
  const xs = jpSeries(J, code, ym, 3); if (!xs.length) return [];
  const last = xs[xs.length - 1], first = xs[0], p1 = v => v == null ? '－' : (v * 100).toFixed(1) + '%', mm = k => `${+k.slice(5)}月`;
  const L = [`・受付・キャンセル：${mm(last.ym)} 受付 ${Math.round(last.tot[0]).toLocaleString('ja-JP')}組・キャンセル ${Math.round(last.tot[1] || 0).toLocaleString('ja-JP')}組（キャンセル率 ${p1(last.tot[2])}）${last.app != null ? `・アプリ予約比率 ${p1(last.app)}` : ''}`];
  if (xs.length >= 2) {
    const dA = last.tot[0] / first.tot[0] - 1, dC = last.tot[2] != null && first.tot[2] != null ? last.tot[2] - first.tot[2] : null;
    L.push(`・3か月の変化：${mm(first.ym)}→${mm(last.ym)} 受付数 ${dA >= 0 ? '+' : '▲'}${Math.abs(dA * 100).toFixed(1)}%${dC != null ? `・キャンセル率 ${dC >= 0 ? '+' : '▲'}${Math.abs(dC * 100).toFixed(1)}pt` : ''}`);
  }
  // キャンセルがいちばん多い受付方法（件数が少ないものは除く）
  const top = (last.ch || []).filter(x => x[1] >= 30 && x[2] != null).map(x => ({ n: x[0], r: x[2] / x[1], c: x[2] })).sort((a, b) => b.c - a.c)[0];
  if (top && last.tot[1]) L.push(`・キャンセル最多：「${top.n}」${Math.round(top.c)}組（キャンセル率 ${p1(top.r)}・全キャンセルの${Math.round(top.c / last.tot[1] * 100)}%）`);
  return L;
}

/* ===== アプリ会員数（スプレッドシート「アプリ会員数57期～」：月ごとのシート「2026.11」に店ごとの獲得数・累計会員数・客数・初回来店者）===== */
const memSheetYm = n => { const m = String(n).trim().match(/^(\d{4})\.(\d{1,2})$/); return m ? `${m[1]}-${m[2].padStart(2, '0')}` : null; };
/** → { months: { '2026-11': { code: [獲得数, 累計会員数, 客数, 初回来店者] } } }。店番号は先頭の0を取ったもの */
function extractMembers(XLSX, wb) {
  const out = { months: {} }, num = v => { const x = typeof v === 'number' ? v : parseFloat(String(v == null ? '' : v).replace(/[,\s]/g, '')); return isFinite(x) ? x : null; };
  wb.SheetNames.forEach(n => {
    const ym = memSheetYm(n); if (!ym || !wb.Sheets[n]) return;
    const v = XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, raw: true, defval: '' });
    const h = v.findIndex(r => r.some(c => String(c).trim() === '獲得数')); if (h < 0) return;
    const H = v[h].map(c => String(c).trim()), ci = t => H.indexOf(t);
    const cA = ci('獲得数'), cC = ci('累計店舗会員数'), cK = ci('客数'), cF = ci('初回来店者');
    let cCode = H.findIndex(c => /店舗(ｺｰﾄﾞ|コード)|^店番/.test(c)); if (cCode < 0) cCode = 0;
    const M = {};
    for (let r = h + 1; r < v.length; r++) {
      const code = String(v[r][cCode] == null ? '' : v[r][cCode]).trim().replace(/^0+/, '');
      if (!/^\d+$/.test(code)) continue;
      const a = num(v[r][cA]), k = cK >= 0 ? num(v[r][cK]) : null;
      if (a == null && k == null) continue;
      M[code] = [a, cC >= 0 ? num(v[r][cC]) : null, k, cF >= 0 ? num(v[r][cF]) : null];
    }
    if (Object.keys(M).length) out.months[ym] = M;
  });
  return out;
}
/** 店（codes の合計）の月ごとの系列：[{ym, acq, cum, cust, first, rate}]（rate＝獲得数÷客数）。maxYm までの直近 n か月 */
function memberSeries(D, codes, n, maxYm) {
  if (!D || !D.months) return [];
  const ks = codes.map(c => String(c).trim().replace(/^0+/, ''));
  return Object.keys(D.months).filter(ym => !maxYm || ym <= maxYm).sort().slice(-(n || 13)).map(ym => {
    let acq = 0, cum = 0, cust = 0, first = 0, hit = 0;
    ks.forEach(k => { const x = D.months[ym][k]; if (!x || (!x[0] && !x[2])) return; hit++; acq += x[0] || 0; cum += x[1] || 0; cust += x[2] || 0; first += x[3] || 0; });
    return hit ? { ym, acq, cum, cust, first, rate: cust ? acq / cust : null } : null;
  }).filter(Boolean);
}
/* ===== 曜日差（スプレッドシート「曜日差（2025.3～）」：月ごとのシート「2611」に店ごとの売上・客数の曜日差と曜日差込みの前年比）===== */
const wdSheetYm = n => { const m = String(n).trim().match(/^(\d{2})(\d{2})$/); return m && +m[2] >= 1 && +m[2] <= 12 ? `20${m[1]}-${m[2]}` : null; };
/** → { months: { '2026-11': { note: '休前日+1・休日▲1', s: { code: [曜日差, 曜日差込み前年比, 前年比] }, c: {…客数} } } } */
function extractWeekdayDiff(XLSX, wb) {
  const out = { months: {} }, num = v => { if (typeof v === 'number') return v; const t = String(v == null ? '' : v).replace(/[,\s]/g, ''); if (!t) return null; const x = parseFloat(t.replace('%', '').replace('▲', '-')); return isFinite(x) ? (/%/.test(t) ? x / 100 : x) : null; };
  const z2h = t => String(t).replace(/[０-９]/g, c => String.fromCharCode(c.charCodeAt(0) - 0xFEE0)).replace(/＋/g, '+');
  wb.SheetNames.forEach(n => {
    const ym = wdSheetYm(n); if (!ym || !wb.Sheets[n]) return;
    const v = XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, raw: true, defval: '' });
    const h = v.findIndex(r => r.some(c => String(c).trim() === '売上曜日差')); if (h < 0) return;
    const H = v[h].map(c => String(c).trim()), cs = H.indexOf('売上曜日差'), cc = H.indexOf('客数曜日差');
    const blk = c0 => { const M = {}; if (c0 < 0) return M; for (let r = h + 1; r < v.length; r++) { const code = String(v[r][c0 - 2] == null ? '' : v[r][c0 - 2]).trim().replace(/^0+/, ''); if (!/^\d+$/.test(code)) continue; const d = num(v[r][c0]), a = num(v[r][c0 + 1]), y = num(v[r][c0 + 2]); if (d == null || a == null) continue; M[code] = [d, a, y]; } return M; };
    const top = z2h(v.slice(0, h).map(r => r.join(' ')).join(' ')), days = top.match(/(平日|休前日|休日)\s*[+▲-]\s*\d+/g);
    out.months[ym] = { note: days ? [...new Set(days.map(x => x.replace(/\s/g, '')))].join('・') : '', s: blk(cs), c: blk(cc) };
  });
  return out;
}
const spc = v => `${v >= 0 ? '+' : '▲'}${Math.abs(v * 100).toFixed(1)}%`;
/** 店の曜日差：{ sDiff, sAdj, cDiff, cAdj, note }（シートにない店は null） */
function wdOf(W, ym, code) {
  const M = W && W.months && W.months[ym], k = String(code).trim().replace(/^0+/, '');
  if (!M || (!M.s[k] && !M.c[k])) return null;
  const s = M.s[k], c = M.c[k];
  return { sDiff: s ? s[0] : null, sAdj: s ? s[1] : null, cDiff: c ? c[0] : null, cAdj: c ? c[1] : null, note: M.note };
}
/** エリア（複数店）の曜日差：前年の売上・客数で重みづけした曜日差で、エリアの前年比を割る（概算） */
function wdArea(W, ym, stores, a) {
  const xs = stores.map(s => ({ s, w: wdOf(W, ym, s.code) })).filter(x => x.w);
  if (!xs.length || !a) return null;
  const avg = (key, wt) => { let t = 0, n = 0; xs.forEach(x => { const d = x.w[key], ww = wt(x.s); if (d != null && ww > 0) { t += d * ww; n += ww; } }); return n ? t / n : null; };
  const sD = avg('sDiff', s => s.yoy ? s.sales / s.yoy : 0), cD = avg('cDiff', s => s.pCust || 0);
  return { sDiff: sD, sAdj: sD != null && a.yoy ? a.yoy / (1 + sD) : null, cDiff: cD, cAdj: cD != null && a.custYoy ? a.custYoy / (1 + cD) : null, note: xs[0].w.note, n: xs.length };
}
/** コメントに入れる：客数前年比の行のすぐ下に1行、要約の「前年比」に（曜日差込み…）を添える */
function wdLines(lines, w) {
  if (!w || !lines) return lines;
  const t = `　曜日差込みの前年比：${w.sAdj != null ? `売上${pct(w.sAdj)}` : ''}${w.sAdj != null && w.cAdj != null ? '・' : ''}${w.cAdj != null ? `客数${pct(w.cAdj)}` : ''}（曜日差${w.sDiff != null ? `：売上${spc(w.sDiff)}` : ''}${w.cDiff != null ? `・客数${spc(w.cDiff)}` : ''}${w.note ? `／${w.note}` : w.sDiff === 0 ? '／曜日の数は前年と同じ' : ''}${w.n ? '・前年の売上・客数で重みづけした概算' : ''}${w.part ? '・月間の値' : ''}）`;
  const out = [];
  lines.forEach(l => {
    if (l.m && w.sAdj != null && /^売上/.test(l.t)) { out.push({ ...l, t: l.t.replace(/(、前年比[\d.]+%)/, `$1（曜日差込み${pct(w.sAdj)}）`) }); return; }
    out.push(l);
    if (!l.m && /^・客数前年比/.test(l.t)) out.push({ t, d: l.d, s: l.s });
  });
  return out;
}
if (typeof module !== 'undefined') module.exports = { isJustpassBook, extractJustpass, jpSeries, justpassLines, laborHearingList, npsStaff, npsAnsTime, npsNameNz, mergeXlsxSheets, buildPLBook, copySheetToExcelJS, mergeLedgers, isLedgerSheet, extractLedger, plView, plDir, PL_MAIN, buildAreaPL, plGrid, plSheetName, fixRefs, staffShortDays, staffShortLines, STAFF_MIN_FULL, STAFF_MIN_HALF, extractWeekdayDiff, wdSheetYm, wdOf, wdArea, wdLines, extractMembers, memberSeries, memSheetYm, SH_DAYS, isShiftBook, extractShift, shiftDiff, shiftTrend, shiftDiffLines, shiftGrid, shiftShort, shiftLines, shiftAreaLines, shKey, shRange, extractEvents, storeEventLines, areaEventLines, eventDays, evOverlap, storeSummary, areaSummary, summaryRows, NPS_SHEETS, npsFromHist, npsPick, salesActions, laborActions, npsWeak, mtDateTxt, mtPick, extractStay, stayOf, MT_GOAL, mtPattern, isMantakuBook, extractMantaku, mantakuLines, mtYm, extractPL, isPLSheet, plNum, plCost, perfStoreDays, perfReport, extractMenuDaily, qscLines, npsYm, npsSnapshot, npsSeries, isNpsBook, extractNps, NPS_QSC, isMasterSheet, extractMaster, extractStoreMaster, payAgg, payLines, parsePromoCell, promoEffect, promoEffectLines, flyerCount, flyerLines, flyerBack, flyerStat, flyerArea, extractFlyerOrder, flyerOrderText, promosInMonth, payMonth, promoMeasureEnd, parseHours, masterStd, setExYoy, yoyTxt, companyLines, followUp, followUpLine, tcSummary, wageSnapshot, mergeHistory, analyzeTenure, tenureLines, combineStd, isStdBook, extractStd, stdHours, analyzeStd, STD_DEFAULT, extractTimecard, extractSchedule, extractWage, analyzeLabor, forecastStore, forecastSum, pt2, extractInventory, isInventorySheet, extractMenu, menuAgg, scopeCounts, listAreas, sheetKind, extractHourly, extractPayments, commentText, SHEET_CUR, SHEET_PREV, findSheet, extractRows, analyze, DAYTYPES, BANDS };
