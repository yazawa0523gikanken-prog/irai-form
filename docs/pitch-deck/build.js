// 営業支援システム 追加導入 予算承認資料
const pptxgen = require("pptxgenjs");
const OUT = process.argv[2] || "deck.pptx";

// ---------- 前提（ここを書き換えれば全スライドの数字が変わる） ----------
// 単価はすべて税抜・1ライセンスあたり月額
const TOOLS = [
  { key: "tl", name: "トランスリード", sub: "顧客・案件・売上の記録先", unit: 6000, kari: false,
    users: [["調査部", 2], ["経理", 1]] },
  { key: "ms", name: "Microsoft 365", sub: "Teams・メール・ファイル共有", unit: 2098, kari: false,
    users: [["調査部", 2], ["経理", 1]] },
  { key: "cc", name: "Claude Code", sub: "転記・集計・読み取りの自動化", unit: 3100, kari: false, // Claude Team Standard 年払い 月20ドル×155円
    users: [["調査部", 1], ["経理", 1]] },
];
const TL_BASE_YEAR = 1020000; // トランスリード既存契約（税抜・年額）2026年11月〜
const SALES_USERS = 5;
const HOURLY = 1121; // 岐阜県最低賃金（2026年10月1日発効）
// 作業時間（月・時間）の仮置き：導入後1か月で実測して差し替える
const WORK = [
  { name: "売上データの取込・反映", who: "経理→矢澤", before: 6, after: 1 },
  { name: "レターパック発送・残数の転記", who: "経理→矢澤", before: 4, after: 1 },
  { name: "手書き依頼書の読み込み・入力", who: "調査・経理", before: 10, after: 3 },
  { name: "調査状況の確認・問い合わせ", who: "営業⇔調査", before: 8, after: 2 },
];
// ------------------------------------------------------------------------

const yen = (n) => n.toLocaleString("ja-JP") + "円";
TOOLS.forEach((t) => {
  t.n = t.users.reduce((a, u) => a + u[1], 0);
  t.month = t.unit * t.n;
  t.year = t.month * 12;
});
const TOTAL_M = TOOLS.reduce((a, t) => a + t.month, 0);
const TOTAL_Y = TOTAL_M * 12;
// 導入パターン（人ごと）
const PATTERNS = [
  { name: "3つすべて導入", who: "調査部1名・経理1名", n: 2, tools: ["tl", "ms", "cc"] },
  { name: "2つ導入", who: "調査部1名（Claude Codeなし）", n: 1, tools: ["tl", "ms"] },
];
PATTERNS.forEach((p) => {
  p.per = TOOLS.filter((t) => p.tools.includes(t.key)).reduce((a, t) => a + t.unit, 0);
  p.month = p.per * p.n;
  p.year = p.month * 12;
});
const PEOPLE = PATTERNS.reduce((a, p) => a + p.n, 0);
const TL = TOOLS[0];
const PER_USER_BEFORE = TL_BASE_YEAR / SALES_USERS;
const PER_USER_AFTER = Math.round((TL_BASE_YEAR + TL.year) / (SALES_USERS + TL.n));
const W_BEFORE = WORK.reduce((a, w) => a + w.before, 0);
const W_AFTER = WORK.reduce((a, w) => a + w.after, 0);
const W_SAVE = W_BEFORE - W_AFTER;
const SAVE_YEN = W_SAVE * HOURLY;
const COVER = Math.round((SAVE_YEN / TOTAL_M) * 100);

// ---------- デザイン ----------
const F = "Meiryo UI";
const INK = "222222", SUB = "5C5C5C", MUTE = "8C8C8C", RULE = "D9D9D9";
const GREEN = "1F4E3D", ORANGE = "E07A1F", TINT = "FDF1E6", GTINT = "EEF3F1";
const DOC = "営業支援システム 追加導入のお願い";
const L = 0.6, R = 12.73, CW = R - L;

const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE";
pres.title = DOC;
pres.theme = { headFontFace: F, bodyFontFace: F };

pres.defineSlideMaster({
  title: "BODY",
  background: { color: "FFFFFF" },
  objects: [
    { text: { text: DOC, options: { x: L, y: 7.0, w: 6, h: 0.3, fontFace: F, fontSize: 9, color: MUTE, margin: 0 } } },
  ],
  slideNumber: { x: 12.23, y: 7.0, w: 0.5, h: 0.3, fontFace: F, fontSize: 9, color: MUTE, align: "right" },
});

const T = (s, text, o) => s.addText(text, Object.assign({ fontFace: F, color: INK, margin: 0, isTextBox: true, valign: "top" }, o));
const line = (s, x, y, w, h, color = RULE, width = 0.75) =>
  s.addShape(pres.shapes.LINE, { x, y, w, h, line: { color, width } });
const rect = (s, x, y, w, h, fill) => s.addShape(pres.shapes.RECTANGLE, { x, y, w, h, fill: { color: fill }, line: { color: fill, width: 0 } });

function body(title, kicker) {
  const s = pres.addSlide({ masterName: "BODY" });
  if (kicker) T(s, kicker, { x: L, y: 0.42, w: 8, h: 0.3, fontSize: 11, color: GREEN, bold: true });
  T(s, title, { x: L, y: 0.72, w: CW, h: 0.75, fontSize: 26, bold: true, valign: "middle" });
  return s;
}
// 大きな数字＋小さなラベル
function stat(s, x, y, w, label, value, note, color = INK) {
  T(s, label, { x, y, w, h: 0.3, fontSize: 12, color: SUB });
  T(s, value, { x, y: y + 0.32, w, h: 0.8, fontSize: 36, bold: true, color, valign: "middle" });
  if (note) T(s, note, { x, y: y + 1.15, w, h: 0.5, fontSize: 11, color: MUTE });
}

// ===== 1. 表紙 =====
{
  const s = pres.addSlide();
  s.background = { color: GREEN };
  T(s, "予算承認のお願い", { x: 0.9, y: 0.8, w: 6, h: 0.35, fontSize: 13, color: "BFD3CB", bold: true });
  T(s, "営業支援システムの\n調査部・経理への追加導入", { x: 0.9, y: 2.3, w: 11, h: 1.8, fontSize: 40, bold: true, color: "FFFFFF", valign: "middle" });
  T(s, "トランスリード／Microsoft 365（Teams）／Claude Code", { x: 0.9, y: 4.3, w: 11, h: 0.45, fontSize: 18, color: "DCE7E2" });
  T(s, "2026.12　営業企画 矢澤", { x: 0.9, y: 6.4, w: 6, h: 0.35, fontSize: 13, color: "BFD3CB" });
  s.addNotes("本日は、営業部で先行して導入している営業支援システムを、調査部と経理にも広げるための予算承認をお願いしたく、お時間をいただきました。目的は、会社に顧客資産を残し、属人化と期日遅れをなくすことです。");
}

// ===== 2. 結論 =====
{
  const s = body(`月額${yen(TOTAL_M)}（年額${yen(TOTAL_Y)}）の追加導入をご承認ください`, "結論");
  const y = 1.95, w = CW / 3;
  stat(s, L, y, w - 0.4, "月額（税抜）", yen(TOTAL_M), "3つのツールの合計", ORANGE);
  line(s, L + w - 0.2, y, 0, 1.5);
  stat(s, L + w, y, w - 0.4, "年額（税抜）", yen(TOTAL_Y), "月額×12か月");
  line(s, L + 2 * w - 0.2, y, 0, 1.5);
  stat(s, L + 2 * w, y, w - 0.4, "対象", `${PEOPLE}名`, "調査部2名・経理1名");
  const pts = [
    ["01", "営業5名で効果が出た仕組みを、調査部・経理に広げる", "顧客情報と数字が会社に残り、可視化が進んだ。次は営業の先にある調査・経理の情報をつなぐ"],
    ["02", "矢澤経由の業務をなくし、売上データの2週間遅れを解消する", "経理・調査が直接トランスリードに入力できる状態にし、介在する人と待ち時間を減らす"],
    ["03", "3か月後に作業時間を実測し、継続可否を判断いただく", `試算では月${W_SAVE}時間（約${yen(SAVE_YEN)}）の削減。費用に見合うかを数字で報告する`],
  ];
  let py = 4.05;
  pts.forEach((p) => {
    line(s, L, py, CW, 0);
    T(s, p[0], { x: L, y: py + 0.15, w: 0.6, h: 0.5, fontSize: 18, bold: true, color: GREEN });
    T(s, p[1], { x: L + 0.7, y: py + 0.13, w: 11, h: 0.35, fontSize: 15, bold: true });
    T(s, p[2], { x: L + 0.7, y: py + 0.5, w: 11, h: 0.3, fontSize: 12, color: SUB });
    py += 0.92;
  });
  line(s, L, py, CW, 0);
  s.addNotes(`結論からお伝えします。調査部2名・経理1名へのシステム追加導入として、月額${yen(TOTAL_M)}、年額${yen(TOTAL_Y)}（いずれも税抜）の承認をお願いします。営業5名で効果が出た仕組みを広げ、矢澤を経由している業務をなくすことが目的です。3か月後に作業時間を実測し、費用に見合っているかを数字でご報告します。`);
}

// ===== 3. 目指す姿と3つの組織課題 =====
{
  const s = body("システム導入は目的ではなく、3つの組織課題を解決する手段です", "目指す姿");
  T(s, "会社に顧客資産が残り、全員が自分の業務に集中し、\n期日を守りながら、速く判断・行動・修正できる組織", {
    x: L, y: 1.7, w: CW, h: 0.9, fontSize: 18, bold: true, color: GREEN });
  const cols = [1.9, 4.9, 5.33];
  const hdr = ["組織課題", "いま起きていること", "仕組みで変えること"];
  const rows = [
    ["組織化", "情報が部署ごと・個人ごとに分かれ、営業と調査の情報が切れている", "顧客・案件・調査・売上を同じ場所に記録し、全員が同じ数字を見る"],
    ["属人化", "売上データ・レターパック管理が経理→矢澤を経由しないと反映されない", "経理・調査が直接入力・確認できる権限を持ち、矢澤を介さずに回る"],
    ["期日を守る", "情報待ち・確認待ちで動き出しが遅れ、期日ぎりぎりになる", "案件ごとに期日と担当がTeams・CRMに残り、遅れがすぐ見える"],
  ];
  let y = 2.95;
  let x = L;
  hdr.forEach((h, i) => { T(s, h, { x, y, w: cols[i] - 0.2, h: 0.35, fontSize: 12, color: MUTE, bold: true }); x += cols[i]; });
  y += 0.42;
  line(s, L, y, CW, 0, INK, 1.25);
  rows.forEach((r) => {
    x = L;
    r.forEach((c, i) => {
      T(s, c, { x, y: y + 0.18, w: cols[i] - 0.25, h: 0.85, fontSize: i === 0 ? 17 : 14, bold: i === 0, color: i === 0 ? GREEN : INK });
      x += cols[i];
    });
    y += 1.12;
    line(s, L, y, CW, 0);
  });
  s.addNotes("このシステム導入は目的ではなく手段です。目指すのは、会社に顧客資産が残り、全員が自分の仕事に集中でき、期日を守りながら速く動ける組織です。そのための課題が、組織化、属人化、期日を守ることの3つで、いずれも情報が分かれていることが根っこにあります。");
}

// ===== 4. 営業部での成果 =====
{
  const s = body("営業5名の導入で、顧客情報と数字が「会社の資産」に変わり始めました", "営業部での成果");
  const items = [
    ["集める", "取引先・活動・売上伝票を\nトランスリードに一元化", "約19万件", "取引先をCRMに集約"],
    ["見る", "営業の数字をALLリストと\nダッシュボードで可視化", "5名", "同じ基準で目標と実績を確認"],
    ["回す", "朝会・営業会議・月例会議で\n数字を根拠に打ち手を決める", "3つ", "数字を見る会議体を設定"],
  ];
  const w = CW / 3;
  items.forEach((it, i) => {
    const x = L + i * w;
    if (i > 0) line(s, x - 0.2, 1.85, 0, 3.0);
    T(s, it[0], { x, y: 1.85, w: w - 0.5, h: 0.45, fontSize: 20, bold: true, color: GREEN });
    T(s, it[1], { x, y: 2.4, w: w - 0.5, h: 0.8, fontSize: 14, color: INK });
    T(s, it[2], { x, y: 3.35, w: w - 0.5, h: 0.8, fontSize: 36, bold: true, valign: "middle" });
    T(s, it[3], { x, y: 4.2, w: w - 0.5, h: 0.35, fontSize: 11, color: MUTE });
  });
  rect(s, L, 5.25, CW, 1.3, GTINT);
  T(s, "根拠を持って説明し、打ち手を打つ「最初の一歩」は踏み出せた。\nただし、営業の先にある調査・経理の情報がつながっていないため、効果は営業部の中で止まっている。", {
    x: L + 0.35, y: 5.25, w: CW - 0.7, h: 1.3, fontSize: 15, color: INK, valign: "middle" });
  s.addNotes("営業部では5名がすでに導入しています。取引先約19万件をCRMに集め、ALLリストとダッシュボードで数字を見て、会議体で回す形ができました。特に数字の集約と蓄積によって可視化が大きく進み、根拠を持った説明や打ち手を打つ最初の一歩は踏み出せています。一方で、営業の先にある調査・経理の情報がつながっていないため、効果が営業部の中で止まっているのが現状です。");
}

// ===== 5. 情報の流れ（現状）=====
{
  const s = body("営業・調査・経理の情報が別々にあり、矢澤に集中しています", "現状の課題");
  // 3レーン
  const lanes = [
    { name: "営業", y: 1.9, nodes: ["商談・見積", "受注"], link: true },
    { name: "調査部", y: 3.25, nodes: ["調査・採取の予定", "調査結果・状況"], link: false },
    { name: "経理", y: 4.6, nodes: ["売上データ", "レターパック発送"], link: false },
  ];
  const crmX = 10.0, crmY = 1.9, crmH = 3.85;
  lanes.forEach((ln) => {
    T(s, ln.name, { x: L, y: ln.y, w: 1.3, h: 0.9, fontSize: 16, bold: true, color: GREEN, valign: "middle" });
    ln.nodes.forEach((n, j) => {
      const x = 2.0 + j * 2.35;
      s.addShape(pres.shapes.RECTANGLE, { x, y: ln.y + 0.1, w: 2.05, h: 0.7, fill: { color: "FFFFFF" }, line: { color: "BBBBBB", width: 0.75 } });
      T(s, n, { x, y: ln.y + 0.1, w: 2.05, h: 0.7, fontSize: 13, align: "center", valign: "middle" });
    });
    line(s, 2.0 + 2.05, ln.y + 0.45, 0.3, 0, "BBBBBB");
  });
  // 営業 → CRM 直結
  line(s, 6.4, 2.35, crmX - 6.4, 0, GREEN, 2);
  T(s, "直接入力", { x: 7.2, y: 2.0, w: 1.6, h: 0.3, fontSize: 11, color: GREEN });
  // 調査：つながっていない
  line(s, 6.4, 3.7, 1.0, 0, "BBBBBB", 1);
  T(s, "つながっていない", { x: 7.55, y: 3.5, w: 2.2, h: 0.4, fontSize: 13, bold: true, color: ORANGE, valign: "middle" });
  // 経理 → 矢澤 → CRM
  line(s, 6.4, 5.05, 0.9, 0, ORANGE, 2);
  s.addShape(pres.shapes.RECTANGLE, { x: 7.3, y: 4.7, w: 1.35, h: 0.7, fill: { color: TINT }, line: { color: ORANGE, width: 1 } });
  T(s, "矢澤", { x: 7.3, y: 4.7, w: 1.35, h: 0.7, fontSize: 14, bold: true, color: ORANGE, align: "center", valign: "middle" });
  line(s, 8.65, 5.05, crmX - 8.65, 0, ORANGE, 2);
  T(s, "2週間おき", { x: 8.75, y: 4.7, w: 1.2, h: 0.3, fontSize: 11, color: ORANGE });
  // CRM
  s.addShape(pres.shapes.RECTANGLE, { x: crmX, y: crmY, w: 2.73, h: crmH, fill: { color: GREEN }, line: { color: GREEN, width: 0 } });
  T(s, "トランスリード\n（営業のみ利用）", { x: crmX, y: crmY, w: 2.73, h: crmH, fontSize: 16, bold: true, color: "FFFFFF", align: "center", valign: "middle" });
  // 問題点
  const probs = [
    "営業活動と、その先の調査情報が別々にあり、顧客の全体像が見えない",
    "売上データの反映に最大2週間のタイムラグがあり、数字で即判断できない",
    "経理→矢澤→CRMと介在する人が多く、矢澤が不在だと止まる",
  ];
  let y = 5.95;
  probs.forEach((p, i) => {
    T(s, `${i + 1}．${p}`, { x: L, y, w: CW, h: 0.3, fontSize: 12.5, color: INK });
    y += 0.31;
  });
  s.addNotes("いまの情報の流れです。営業はトランスリードに直接入力していますが、調査部の情報はつながっていません。売上データとレターパックは、経理から矢澤を経由してCRMに入れており、売上データは2週間おきの反映です。介在する人が多く、矢澤が不在だと止まる、典型的な属人化の状態です。");
}

// ===== 6. 矢澤経由の業務と導入後 =====
{
  const s = body("矢澤経由の業務を、経理・調査が自分たちで完結できる形にします", "属人化の解消");
  const cols = [2.6, 3.0, 1.35, 1.45, 3.73];
  const hdr = ["業務", "現在の流れ", "介在", "反映まで", "導入後"];
  const rows = [
    ["売上データ", "経理が作成→矢澤が加工→CRMへ取込", "2名", "最大14日", "経理がCRMへ直接取込。月末を待たず数字が見える"],
    ["レターパック管理", "経理が記入表→矢澤が転記→CRMの残数更新", "2名", "数日〜", "経理が発送時にCRMへ入力。残数が即時に営業へ共有"],
    ["手書き依頼書", "手入力で転記・確認", "1〜2名", "当日〜", "Claude Codeで読み取り・転記。調査・経理が自分で改善"],
    ["調査の予定・結果", "営業が電話・口頭で確認", "2名", "都度", "調査部がCRM・Teamsに記録。営業が自分で確認"],
  ];
  let y = 1.75, x = L;
  hdr.forEach((h, i) => { T(s, h, { x, y, w: cols[i] - 0.15, h: 0.35, fontSize: 12, color: MUTE, bold: true }); x += cols[i]; });
  y += 0.42;
  line(s, L, y, CW, 0, INK, 1.25);
  rows.forEach((r) => {
    x = L;
    r.forEach((c, i) => {
      const o = { x, y: y + 0.15, w: cols[i] - 0.2, h: 0.85, fontSize: 13, color: INK, valign: "middle" };
      if (i === 0) Object.assign(o, { bold: true, fontSize: 14 });
      if (i === 3) Object.assign(o, { color: ORANGE, bold: true });
      if (i === 4) Object.assign(o, { color: GREEN });
      T(s, c, o);
      x += cols[i];
    });
    y += 1.05;
    line(s, L, y, CW, 0);
  });
  T(s, "ねらい：矢澤が「作業者」から外れ、仕組みの設計と改善に時間を使える。経理・調査は待たずに自分で動ける。", {
    x: L, y: 6.45, w: CW, h: 0.35, fontSize: 13, bold: true, color: GREEN });
  s.addNotes("具体的に、矢澤を経由している業務を一覧にしました。売上データは経理が作り、矢澤が加工してCRMに入れているため最大14日遅れます。レターパックも同じ流れです。導入後は経理が直接CRMに入力・取込できるようにし、手書き依頼書の読み込みはClaude Codeで自分たちで改善していけるようにします。矢澤は作業から外れ、仕組みの設計と改善に時間を使います。");
}

// ===== 7. 売上データの反映スピード（グラフ）=====
{
  const s = body("売上データの反映を「最大14日後」から「当日」に縮めます", "スピード");
  const x0 = 3.6, maxW = 6.0, maxD = 14;
  const bars = [
    { name: "現在", sub: "経理→矢澤→CRM（2週間おき）", d: 14, color: ORANGE, label: "最大14日" },
    { name: "導入後", sub: "経理がCRMへ直接取込", d: 0.35, color: GREEN, label: "当日" },
  ];
  // 目盛
  [0, 7, 14].forEach((d) => {
    const x = x0 + (d / maxD) * maxW;
    line(s, x, 1.95, 0, 2.6, RULE, 0.5);
    T(s, d + "日", { x: x - 0.4, y: 4.6, w: 0.8, h: 0.3, fontSize: 10, color: MUTE, align: "center" });
  });
  bars.forEach((b, i) => {
    const y = 2.1 + i * 1.2;
    T(s, b.name, { x: L, y, w: 2.8, h: 0.4, fontSize: 16, bold: true });
    T(s, b.sub, { x: L, y: y + 0.42, w: 2.9, h: 0.35, fontSize: 11, color: SUB });
    rect(s, x0, y + 0.1, (b.d / maxD) * maxW, 0.6, b.color);
    T(s, b.label, { x: x0 + (b.d / maxD) * maxW + 0.15, y: y + 0.1, w: 1.6, h: 0.6, fontSize: 16, bold: true, color: b.color, valign: "middle" });
  });
  // 右の要点
  line(s, 10.55, 1.95, 0, 2.9);
  stat(s, 10.8, 1.95, 2.0, "短縮", "▲14日", "数字を見て判断するまでの待ち", ORANGE);
  T(s, "変わること", { x: L, y: 5.2, w: 3, h: 0.3, fontSize: 12, color: MUTE, bold: true });
  const eff = ["月の途中で売上の着地が見え、打ち手を早く打てる", "営業会議・月例会議を最新の数字で行える", "顧客ごとの売上と営業活動を同じ画面で確認できる"];
  eff.forEach((e, i) => {
    const x = L + i * (CW / 3);
    line(s, x, 5.6, CW / 3 - 0.3, 0);
    T(s, e, { x, y: 5.72, w: CW / 3 - 0.3, h: 0.7, fontSize: 13 });
  });
  s.addNotes("売上データの反映スピードです。今は2週間おきの取込のため、最大で14日遅れて数字が見えます。導入後は経理が直接取り込むことで当日反映を目指します。月の途中で着地が見え、会議も最新の数字で行えるようになります。スピード感を持った判断・修正の前提になる部分です。");
}

// ===== 8. 3つのツールの役割 =====
{
  const s = body("3つのツールは役割を分け、それぞれ「会社に残す」ために使います", "導入するツール");
  const w = CW / 3;
  const info = [
    { t: TOOLS[0], role: "顧客・案件・売上の記録先", items: ["調査の予定・結果を顧客にひも付け", "売上データ・レターパックを直接入力", "担当が変わっても履歴が残る"], who: "調査部2名・経理1名" },
    { t: TOOLS[1], role: "社内の連絡・ファイルの置き場", items: ["Teamsで部署をまたいだ案件連絡", "会社のメールに統一しCRMに自動記録", "手順書・資料を会社のフォルダに保存"], who: "調査部2名・経理1名" },
    { t: TOOLS[2], role: "手作業を減らす道具", items: ["手書き依頼書の読み取り・転記", "売上データの加工・取込の自動化", "現場が自分で業務改善できる"], who: "調査部1名・経理1名" },
  ];
  info.forEach((c, i) => {
    const x = L + i * w;
    if (i > 0) line(s, x - 0.2, 1.85, 0, 4.6);
    T(s, c.t.name, { x, y: 1.85, w: w - 0.5, h: 0.5, fontSize: 22, bold: true, color: GREEN });
    T(s, c.role, { x, y: 2.4, w: w - 0.5, h: 0.35, fontSize: 14, bold: true, color: INK });
    let y = 3.0;
    c.items.forEach((it) => {
      line(s, x, y, w - 0.5, 0);
      T(s, it, { x, y: y + 0.1, w: w - 0.5, h: 0.45, fontSize: 13, color: INK, valign: "middle" });
      y += 0.6;
    });
    line(s, x, y, w - 0.5, 0);
    T(s, "対象", { x, y: 5.15, w: 1.0, h: 0.3, fontSize: 11, color: MUTE });
    T(s, c.who, { x, y: 5.45, w: w - 0.5, h: 0.35, fontSize: 14, bold: true });
    T(s, `月額 ${yen(c.t.month)}`, { x, y: 5.85, w: w - 0.5, h: 0.4, fontSize: 16, bold: true, color: ORANGE });
  });
  s.addNotes("導入する3つのツールの役割です。トランスリードは顧客・案件・売上の記録先、Microsoft 365は社内の連絡とファイルの置き場、Claude Codeは手作業を減らす道具です。どれも、情報を個人ではなく会社に残すために使います。Claude Codeは、調査・経理の担当者が自分たちで業務を改善するきっかけにしてほしいと考えています。");
}

// ===== 9. Teamsでの情報集約（LINE WORKSとの違い）=====
{
  const s = body("顧客の情報はトランスリード、社内の情報はTeamsに集めます", "Teamsでの情報集約");
  // 左：置き場の整理
  const lx = L, lw = 5.4;
  T(s, "情報の置き場を2つに分ける", { x: lx, y: 1.8, w: lw, h: 0.35, fontSize: 14, bold: true });
  const split = [
    ["トランスリード", "顧客にひも付く情報", "取引先・担当者／案件・見積／活動履歴・メール／売上・レターパック"],
    ["Teams", "顧客にひも付かない情報", "営業部の連携・案件の相談／部署間の依頼と期日／手順書・会議資料・社内ルール"],
  ];
  let y = 2.3;
  split.forEach((r, i) => {
    rect(s, lx, y, lw, 1.55, i === 0 ? GTINT : "F5F5F5");
    T(s, r[0], { x: lx + 0.25, y: y + 0.15, w: 2.5, h: 0.4, fontSize: 16, bold: true, color: GREEN });
    T(s, r[1], { x: lx + 2.6, y: y + 0.18, w: 2.6, h: 0.35, fontSize: 12, color: SUB });
    T(s, r[2].split("／").join("\n"), { x: lx + 0.25, y: y + 0.6, w: lw - 0.5, h: 0.9, fontSize: 12, color: INK });
    y += 1.75;
  });
  // 右：LINE WORKSとの違い
  const rx = 6.4, cw = [1.9, 2.15, 2.28];
  T(s, "LINE WORKSとの違い", { x: rx, y: 1.8, w: 6, h: 0.35, fontSize: 14, bold: true });
  const hdr = ["観点", "LINE WORKS", "Teams"];
  let x = rx; y = 2.3;
  hdr.forEach((h, i) => { T(s, h, { x, y, w: cw[i] - 0.1, h: 0.3, fontSize: 11, color: MUTE, bold: true }); x += cw[i]; });
  y += 0.36;
  line(s, rx, y, R - rx, 0, INK, 1.25);
  const comp = [
    ["CRMとの連携", "メールがCRMに残らない", "会社メールがCRMに自動記録"],
    ["話題の整理", "トークが流れて埋もれる", "案件・部署ごとのチャネル"],
    ["ファイル", "トーク内に散らばる", "会社のフォルダに一元保存"],
    ["Office連携", "別ツールで編集", "Excel・Wordを共同編集"],
    ["退職・異動時", "個人のトークに残りがち", "チームに残り引き継げる"],
  ];
  comp.forEach((r) => {
    x = rx;
    r.forEach((c, i) => {
      T(s, c, { x, y: y + 0.08, w: cw[i] - 0.12, h: 0.55, fontSize: 12, bold: i === 0, color: i === 2 ? GREEN : i === 1 ? SUB : INK, valign: "middle" });
      x += cw[i];
    });
    y += 0.68;
    line(s, rx, y, R - rx, 0);
  });
  s.addNotes("Teamsの位置づけです。顧客にひも付く情報はトランスリード、顧客にひも付かない社内の情報、たとえば部署間の依頼や期日、手順書や会議資料はTeamsに置く、と分けます。LINE WORKSとの一番の違いは、会社のメールがCRMに自動で記録されることと、話題を案件・部署ごとのチャネルで整理でき、ファイルも会社のフォルダに残ることです。人が変わっても情報が会社に残ります。");
}

// ===== 10. 費用の内訳（表）=====
{
  const s = body(`追加費用は月額${yen(TOTAL_M)}、年額${yen(TOTAL_Y)}です`, "費用の内訳");
  // 1名あたりの導入パターン別に表示（同じ人を重複して数えない）
  const cols = [2.5, 0.75, 1.45, 1.45, 1.35, 1.5, 1.5, 1.63];
  const hdr = ["導入パターン", "人数", "トランスリード", "Microsoft 365", "Claude Code", "1名あたり月額", "月額", "年額"];
  let y = 1.8, x = L;
  hdr.forEach((h, i) => { T(s, h, { x, y, w: cols[i] - 0.12, h: 0.35, fontSize: 11, color: MUTE, bold: true, align: i >= 1 ? "right" : "left" }); x += cols[i]; });
  y += 0.42;
  line(s, L, y, CW, 0, INK, 1.25);
  PATTERNS.forEach((p) => {
    const cells = [p.name, p.n + "名", ...TOOLS.map((t) => (p.tools.includes(t.key) ? yen(t.unit) : "－")), yen(p.per), yen(p.month), yen(p.year)];
    x = L;
    cells.forEach((c, i) => {
      T(s, c, { x, y: y + 0.08, w: cols[i] - 0.12, h: 0.42, fontSize: i === 0 ? 15 : 14, bold: i === 0 || i >= 5, color: i === 5 ? GREEN : INK, align: i >= 1 ? "right" : "left", valign: "middle" });
      x += cols[i];
    });
    T(s, p.who, { x: L, y: y + 0.5, w: cols[0], h: 0.3, fontSize: 11, color: SUB });
    y += 0.95;
    line(s, L, y, CW, 0);
  });
  line(s, L, y, CW, 0, INK, 1.25);
  x = L;
  const tot = ["合計", PEOPLE + "名", ...TOOLS.map((t) => yen(t.month)), "", yen(TOTAL_M), yen(TOTAL_Y)];
  tot.forEach((c, i) => {
    T(s, c, { x, y: y + 0.12, w: cols[i] - 0.12, h: 0.55, fontSize: i >= 6 ? 16 : 14, bold: true, color: i >= 6 ? ORANGE : INK, align: i >= 1 ? "right" : "left", valign: "middle" });
    x += cols[i];
  });
  T(s, "ツール別の月額", { x: L, y: y + 0.62, w: 3, h: 0.25, fontSize: 10, color: MUTE });
  const notes = [
    "金額はすべて税抜。消費税込みでは月額" + yen(Math.round(TOTAL_M * 1.1)) + "、年額" + yen(Math.round(TOTAL_Y * 1.1)) + "。",
    "トランスリードは追加1名あたり月6,000円。Microsoft 365はBusiness Standard（年間契約・1名月2,098円）。",
    "Claude CodeはClaude TeamプランのStandard（年払い・1名月20ドル、1ドル155円換算で3,100円）。ドル建てのため為替で変動。",
  ];
  let ny = y + 1.0;
  notes.forEach((n) => { T(s, n, { x: L, y: ny, w: CW, h: 0.28, fontSize: 11, color: SUB }); ny += 0.29; });
  s.addNotes(`費用の内訳です。対象は調査部2名・経理1名の3名です。調査部1名と経理1名の2名は3つのツールすべてを使い、1名あたり月${yen(PATTERNS[0].per)}です。調査部のもう1名はトランスリードとMicrosoft 365の2つで、月${yen(PATTERNS[1].per)}です。合計で月額${yen(TOTAL_M)}、年額${yen(TOTAL_Y)}です（税抜）。トランスリードの初期導入費用は既存契約で支払い済みのため、追加では発生しない想定です（要確認）。`);
}

// ===== 11. 費用の構成（グラフ）と既存投資の活用 =====
{
  const s = body("既に支払っている基盤の費用を、より多くの人で使う投資です", "費用の構成");
  const sorted = [...TOOLS].sort((a, b) => b.year - a.year);
  const x0 = 3.5, maxW = 4.2, max = sorted[0].year;
  T(s, "ツール別の年額（税抜）", { x: L, y: 1.75, w: 5, h: 0.3, fontSize: 12, color: MUTE, bold: true });
  sorted.forEach((t, i) => {
    const y = 2.2 + i * 1.05;
    T(s, t.name, { x: L, y: y + 0.02, w: 2.8, h: 0.4, fontSize: 15, bold: true });
    T(s, `${t.n}名 × 月${yen(t.unit)}${t.kari ? "" : ""}`, { x: L, y: y + 0.42, w: 2.85, h: 0.3, fontSize: 11, color: SUB });
    const bw = (t.year / max) * maxW;
    rect(s, x0, y + 0.1, bw, 0.5, i === 0 ? ORANGE : GREEN);
    T(s, yen(t.year), { x: x0 + bw + 0.15, y: y + 0.1, w: 1.6, h: 0.5, fontSize: 14, bold: true, valign: "middle" });
  });
  // 右：1人あたりの基盤コスト
  const rx = 9.5;
  line(s, rx - 0.3, 1.75, 0, 4.0);
  T(s, "トランスリード基盤の1人あたり年額", { x: rx, y: 1.75, w: 3.3, h: 0.3, fontSize: 12, color: MUTE, bold: true });
  stat(s, rx, 2.15, 3.2, `現在（営業${SALES_USERS}名）`, yen(PER_USER_BEFORE), `既存契約 年${yen(TL_BASE_YEAR)}を${SALES_USERS}名で割った額`);
  stat(s, rx, 3.95, 3.2, `導入後（${SALES_USERS + TL.n}名）`, yen(PER_USER_AFTER), "追加費用を含めて再計算", ORANGE);
  rect(s, L, 5.95, CW, 0.75, GTINT);
  T(s, `トランスリードは初期費用・会社契約（年${yen(TL_BASE_YEAR)}）を既に支払い済み。使う人が増えるほど、1人あたりの費用は下がり、投資効果は上がる。`, {
    x: L + 0.3, y: 5.95, w: CW - 0.6, h: 0.75, fontSize: 13, valign: "middle" });
  s.addNotes(`費用の構成です。一番大きいのはトランスリードです。大事なのは、トランスリードは初期費用と会社契約、年${yen(TL_BASE_YEAR)}をすでに支払っているという点です。今は営業5名で1人あたり年${yen(PER_USER_BEFORE)}ですが、調査・経理の3名が加わると、追加費用を含めても1人あたり年${yen(PER_USER_AFTER)}に下がります。使う人を増やすほど、既に払っている投資が生きてきます。`);
}

// ===== 12. 効果の試算 =====
{
  const s = body(`作業時間を月${W_SAVE}時間減らし、費用の${COVER}%を回収します`, "効果の試算");
  T(s, "対象業務の作業時間（月・時間）", { x: L, y: 1.75, w: 6, h: 0.3, fontSize: 12, color: MUTE, bold: true });
  const x0 = 4.3, maxW = 3.6, max = Math.max(...WORK.map((w) => w.before));
  WORK.forEach((w, i) => {
    const y = 2.15 + i * 0.9;
    T(s, w.name, { x: L, y, w: 3.6, h: 0.35, fontSize: 13, bold: true });
    T(s, w.who, { x: L, y: y + 0.35, w: 3.6, h: 0.3, fontSize: 10.5, color: SUB });
    rect(s, x0, y + 0.02, (w.before / max) * maxW, 0.3, "C9C9C9");
    T(s, w.before + "時間", { x: x0 + (w.before / max) * maxW + 0.1, y: y + 0.02, w: 1.0, h: 0.3, fontSize: 11, color: SUB, valign: "middle" });
    rect(s, x0, y + 0.38, (w.after / max) * maxW, 0.3, GREEN);
    T(s, w.after + "時間", { x: x0 + (w.after / max) * maxW + 0.1, y: y + 0.38, w: 1.0, h: 0.3, fontSize: 11, bold: true, color: GREEN, valign: "middle" });
  });
  rect(s, x0, 5.82, 0.25, 0.18, "C9C9C9");
  T(s, "現在", { x: x0 + 0.32, y: 5.78, w: 0.8, h: 0.26, fontSize: 10, color: SUB });
  rect(s, x0 + 1.2, 5.82, 0.25, 0.18, GREEN);
  T(s, "導入後", { x: x0 + 1.52, y: 5.78, w: 1, h: 0.26, fontSize: 10, color: SUB });
  // 右：要点
  const rx = 9.5;
  line(s, rx - 0.3, 1.75, 0, 4.4);
  stat(s, rx, 1.75, 3.2, "削減できる時間", `月${W_SAVE}時間`, `岐阜県最低賃金${yen(HOURLY)}で約${yen(SAVE_YEN)}／月`, ORANGE);
  stat(s, rx, 3.45, 3.2, "追加費用", yen(TOTAL_M), "月額（税抜）");
  T(s, `差額の月${yen(TOTAL_M - SAVE_YEN)}は、売上の当日反映と、矢澤が不在でも止まらない体制で補う`, { x: rx, y: 5.15, w: 3.2, h: 0.75, fontSize: 11, color: INK });
  T(s, `※作業時間は仮置き。時給は岐阜県最低賃金（2026年10月発効）で、社会保険料などの会社負担は含まない。導入前に1週間記録し、3か月後と比べて報告する。`, {
    x: L, y: 6.35, w: CW, h: 0.3, fontSize: 11, color: SUB });
  s.addNotes(`効果の試算です。売上データ、レターパック、手書き依頼書、調査状況の確認の4つの業務で、今は月${W_BEFORE}時間ほどかかっていると見ています。導入後は${W_AFTER}時間程度になり、月${W_SAVE}時間、岐阜県の最低賃金${yen(HOURLY)}で換算すると約${yen(SAVE_YEN)}の削減で、追加費用の月${yen(TOTAL_M)}の${COVER}%を回収できる計算です。最低賃金は社会保険料などの会社負担を含まないため、控えめな見積もりです。ただし、この時間はまだ仮置きです。導入前に1週間実際の時間を記録し、3か月後と比べてご報告します。お金に換算できない効果として、矢澤が不在でも業務が止まらないこと、引き継ぎがデータで済むことも大きいと考えています。`);
}

// ===== 13. 承認事項と進め方 =====
{
  const s = body("ご承認いただければ1月から導入し、3か月で効果を報告します", "承認事項と今後の進め方");
  const lw = 5.6;
  T(s, "承認いただきたいこと", { x: L, y: 1.75, w: lw, h: 0.3, fontSize: 12, color: MUTE, bold: true });
  const asks = [
    ["01", "トランスリード 追加3名", `月額${yen(TL.month)}／年額${yen(TL.year)}`, "調査部2名・経理1名。1名月6,000円"],
    ["02", "Microsoft 365 追加3名", `月額${yen(TOOLS[1].month)}／年額${yen(TOOLS[1].year)}`, "調査部2名・経理1名。Teams・会社メール"],
    ["03", "Claude Code 2名", `月額${yen(TOOLS[2].month)}／年額${yen(TOOLS[2].year)}`, "調査部1名・経理1名。業務の自動化"],
  ];
  let y = 2.15;
  asks.forEach((a) => {
    line(s, L, y, lw, 0);
    T(s, a[0], { x: L, y: y + 0.15, w: 0.55, h: 0.45, fontSize: 18, bold: true, color: GREEN });
    T(s, a[1], { x: L + 0.65, y: y + 0.12, w: lw - 0.7, h: 0.35, fontSize: 15, bold: true });
    T(s, a[2], { x: L + 0.65, y: y + 0.5, w: lw - 0.7, h: 0.3, fontSize: 13, bold: true, color: ORANGE });
    T(s, a[3], { x: L + 0.65, y: y + 0.82, w: lw - 0.7, h: 0.3, fontSize: 11, color: SUB });
    y += 1.25;
  });
  line(s, L, y, lw, 0);
  T(s, "合計", { x: L + 0.65, y: y + 0.15, w: 1.2, h: 0.4, fontSize: 15, bold: true });
  T(s, `${PEOPLE}名　月額${yen(TOTAL_M)}／年額${yen(TOTAL_Y)}`, { x: L + 1.6, y: y + 0.15, w: lw - 1.6, h: 0.4, fontSize: 15, bold: true, color: ORANGE });
  // 右：進め方
  const rx = 7.0, rw = R - rx;
  line(s, rx - 0.4, 1.75, 0, 4.9);
  T(s, "進め方", { x: rx, y: 1.75, w: rw, h: 0.3, fontSize: 12, color: MUTE, bold: true });
  const steps = [
    ["12月", "現状の作業時間を1週間記録", "導入前の基準値をとる"],
    ["1月", "アカウント発行・設定・説明会", "入力ルールを1枚にまとめて共有"],
    ["2月", "経理が売上・レターパックを直接入力", "矢澤経由をやめ、反映を当日に"],
    ["3月", "調査情報をCRM・Teamsへ記録", "手書き依頼書の読み取りを自分たちで改善"],
    ["4月", "効果を実測して報告", "作業時間・反映日数を比べ、継続を判断"],
  ];
  y = 2.15;
  steps.forEach((st) => {
    line(s, rx, y, rw, 0);
    T(s, st[0], { x: rx, y: y + 0.12, w: 0.9, h: 0.4, fontSize: 15, bold: true, color: GREEN });
    T(s, st[1], { x: rx + 1.0, y: y + 0.1, w: rw - 1.0, h: 0.35, fontSize: 14, bold: true });
    T(s, st[2], { x: rx + 1.0, y: y + 0.45, w: rw - 1.0, h: 0.3, fontSize: 11, color: SUB });
    y += 0.88;
  });
  line(s, rx, y, rw, 0);
  s.addNotes("承認いただきたいのは3点です。ご承認いただければ、12月中に現状の作業時間を記録し、1月にアカウント発行と説明会、2月に経理の直接入力、3月に調査情報の記録と依頼書読み取りの改善を進め、4月に効果を実測してご報告します。その数字をもとに、継続するかどうかをご判断ください。");
}

pres.writeFile({ fileName: OUT }).then(() => console.log("wrote", OUT, { TOTAL_M, TOTAL_Y, PER_USER_BEFORE, PER_USER_AFTER, W_SAVE, SAVE_YEN }));
