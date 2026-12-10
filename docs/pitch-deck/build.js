// 営業支援システム 追加導入 予算承認資料
const pptxgen = require("pptxgenjs");
const OUT = process.argv[2] || "deck.pptx";

// ---------- 前提（ここを書き換えれば全スライドの数字が変わる） ----------
// 単価はすべて税抜・1ライセンスあたり月額
const TOOLS = [
  { key: "tl", name: "トランスリード", unit: 6000, users: [["調査部", 2], ["経理", 1]] },
  { key: "ms", name: "Microsoft 365", unit: 2098, users: [["調査部", 2], ["経理", 1]] }, // Business Standard 年間契約
  { key: "cc", name: "Claude Code", unit: 3100, users: [["調査部", 1], ["経理", 1]] }, // Claude Team Standard 年払い 月20ドル×155円
  { key: "te", name: "Teams Essentials", unit: 599, users: [["技術部", 2]] }, // Teamsのみの最安プラン 年払い
];
// 導入パターン（人ごと・重複して数えない）
const PATTERNS = [
  { name: "3つ導入", who: "調査部1名・経理1名", n: 2, tools: ["tl", "ms", "cc"] },
  { name: "2つ導入", who: "調査部1名（Claude Codeなし）", n: 1, tools: ["tl", "ms"] },
  { name: "Teamsのみ", who: "技術部2名（Teams Essentials）", n: 2, tools: ["te"] },
];
const TL_BASE_YEAR = 1020000; // トランスリード既存契約（税抜・年額）2026年11月〜
const SALES_USERS = 5;
const HOURLY = 1121; // 岐阜県最低賃金（2026年10月1日発効）
// 作業時間（月・時間）は推測値。after の根拠を basis に書く
const WORK = [
  { name: "売上データの取込・反映", who: "経理→矢澤", before: 6, after: 1,
    basis: "加工と取込はClaudeへの依頼で済み、人は結果の確認のみ（週1回×15分）" },
  { name: "レターパック発送・残数の転記", who: "経理→矢澤", before: 4, after: 1,
    basis: "記入表からの転記をやめ、経理が発送分を流し込むだけ（週15分）" },
  { name: "手書き依頼書の読み込み・入力", who: "経理", before: 10, after: 3,
    basis: "読み取りと転記はClaude、人は確認と修正のみ。手入力の約3割の手間と推定" },
  { name: "調査状況の確認・問い合わせ", who: "営業⇔調査部", before: 8, after: 2,
    basis: "営業がCRMで自分で確認でき、問い合わせは例外だけになる（週30分）" },
];
// ------------------------------------------------------------------------

const yen = (n) => n.toLocaleString("ja-JP") + "円";
const tool = (k) => TOOLS.find((t) => t.key === k);
TOOLS.forEach((t) => {
  t.n = t.users.reduce((a, u) => a + u[1], 0);
  t.month = t.unit * t.n;
  t.year = t.month * 12;
});
PATTERNS.forEach((p) => {
  p.per = p.tools.reduce((a, k) => a + tool(k).unit, 0);
  p.month = p.per * p.n;
  p.year = p.month * 12;
});
const TOTAL_M = PATTERNS.reduce((a, p) => a + p.month, 0);
const TOTAL_Y = TOTAL_M * 12;
if (TOTAL_M !== TOOLS.reduce((a, t) => a + t.month, 0)) throw new Error("ツール別とパターン別の合計が一致しない");
const PEOPLE = PATTERNS.reduce((a, p) => a + p.n, 0);
const TL = tool("tl"), MS = tool("ms"), CC = tool("cc"), TE = tool("te");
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
const GREEN = "1F4E3D", ORANGE = "E07A1F", TINT = "FDF1E6", GTINT = "EEF3F1", LGREEN = "7FA696";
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
// 罫線つきの表（見出し＋行）
function headRow(s, x0, y, cols, hdr, alignFrom = 99, size = 12) {
  let x = x0;
  hdr.forEach((h, i) => { T(s, h, { x, y, w: cols[i] - 0.12, h: 0.35, fontSize: size, color: MUTE, bold: true, align: i >= alignFrom ? "right" : "left" }); x += cols[i]; });
}

// ===== 1. 表紙 =====
{
  const s = pres.addSlide();
  s.background = { color: GREEN };
  T(s, "予算承認のお願い", { x: 0.9, y: 0.8, w: 6, h: 0.35, fontSize: 13, color: "BFD3CB", bold: true });
  T(s, "営業支援システムの\n調査部・経理・技術部への追加導入", { x: 0.9, y: 2.3, w: 11.5, h: 1.8, fontSize: 40, bold: true, color: "FFFFFF", valign: "middle" });
  T(s, "トランスリード／Microsoft 365（Teams）／Claude Code", { x: 0.9, y: 4.3, w: 11, h: 0.45, fontSize: 18, color: "DCE7E2" });
  T(s, "2026.12　営業企画 矢澤", { x: 0.9, y: 6.4, w: 6, h: 0.35, fontSize: 13, color: "BFD3CB" });
  s.addNotes("本日は、営業部で先行して導入している営業支援システムを、調査部と経理、そして技術部にも広げるための予算承認をお願いしたく、お時間をいただきました。目的は、会社に顧客資産を残し、属人化と期日遅れをなくすことです。");
}

// ===== 2. 結論 =====
{
  const s = body(`月額${yen(TOTAL_M)}（年額${yen(TOTAL_Y)}）の追加導入をご承認ください`, "結論");
  const y = 1.95, w = CW / 3;
  stat(s, L, y, w - 0.4, "月額（税抜）", yen(TOTAL_M), "全ツールの合計", ORANGE);
  line(s, L + w - 0.2, y, 0, 1.5);
  stat(s, L + w, y, w - 0.4, "年額（税抜）", yen(TOTAL_Y), "月額×12か月");
  line(s, L + 2 * w - 0.2, y, 0, 1.5);
  stat(s, L + 2 * w, y, w - 0.4, "対象", `${PEOPLE}名`, "調査部2名・経理1名・技術部2名（Teamsのみ）");
  const pts = [
    ["01", "営業5名で効果が出た仕組みを、調査部・経理に広げる", "顧客情報と数字が会社に残り、可視化が進んだ。次は営業の先にある調査・経理の情報をつなぐ"],
    ["02", "矢澤経由の業務を経理に引き継ぎ、売上データの反映を早める", "経理が直接トランスリードに流し込める状態にし、介在する人とタイムラグを減らす"],
    ["03", `技術部2名にTeamsを入れ、急ぎの連絡と写真・データの共有を一本化する`, `LINE WORKSでは容量の制限で写真・データがほぼ送れない状態をなくす。1名月${yen(TE.unit)}`],
  ];
  let py = 4.05;
  pts.forEach((p) => {
    line(s, L, py, CW, 0);
    T(s, p[0], { x: L, y: py + 0.15, w: 0.6, h: 0.5, fontSize: 18, bold: true, color: GREEN });
    T(s, p[1], { x: L + 0.7, y: py + 0.13, w: 11.4, h: 0.35, fontSize: 15, bold: true });
    T(s, p[2], { x: L + 0.7, y: py + 0.5, w: 11.4, h: 0.3, fontSize: 12, color: SUB });
    py += 0.92;
  });
  line(s, L, py, CW, 0);
  s.addNotes(`結論からお伝えします。調査部2名・経理1名へのシステム追加導入と、技術部2名へのTeams導入として、月額${yen(TOTAL_M)}、年額${yen(TOTAL_Y)}（いずれも税抜）の承認をお願いします。営業5名で効果が出た仕組みを広げ、矢澤を経由している業務を経理に引き継ぐことが目的です。あわせて技術部にもTeamsを入れ、今LINE WORKSでは送れていない写真やデータのやり取りを含め、急ぎの連絡を一本化します。`);
}

// ===== 3. 目指す姿と3つの組織課題 =====
{
  const s = body("システム導入は目的ではなく、3つの組織課題を解決する手段です", "目指す姿");
  T(s, "会社に顧客資産が残り、全員が自分の業務に集中し、\n期日を守りながら、速く判断・行動・修正できる組織", {
    x: L, y: 1.6, w: CW, h: 0.85, fontSize: 18, bold: true, color: GREEN });
  const cols = [1.7, 4.8, 5.63];
  let y = 2.7;
  headRow(s, L, y, cols, ["組織課題", "いま起きていること", "仕組みで変えること"]);
  y += 0.42;
  line(s, L, y, CW, 0, INK, 1.25);
  const rows = [
    ["組織化", "調査の内容や顧客とのメールが調査部の中にあり、営業・経理からは見えない",
      "調査内容とメールがトランスリードに蓄積され、営業も経理も確認できる。顧客に対して行った業務が一か所にまとまる"],
    ["属人化", "売上データ・レターパックは経理→矢澤を経由しないと反映されない。営業部では矢澤の作業を代わりにできない",
      "矢澤から経理へ引き継ぐ。時間（タイムラグがなくなる）と精度（情報が新しい）が上がり、経理も顧客の動きが分かる"],
    ["期日を守る", "情報待ち・確認待ちで動き出しが遅れ、期日ぎりぎりになる",
      "案件ごとの期日と担当がTeams・トランスリードに残り、遅れがすぐ見える"],
  ];
  rows.forEach((r) => {
    let x = L;
    r.forEach((c, i) => {
      T(s, c, { x, y: y + 0.16, w: cols[i] - 0.25, h: 1.0, fontSize: i === 0 ? 17 : 13.5, bold: i === 0, color: i === 0 ? GREEN : INK });
      x += cols[i];
    });
    y += 1.22;
    line(s, L, y, CW, 0);
  });
  s.addNotes("このシステム導入は目的ではなく手段です。目指すのは、会社に顧客資産が残り、全員が自分の仕事に集中でき、期日を守りながら速く動ける組織です。組織化については、調査部の調査内容や顧客とのメールがトランスリードに貯まることで、営業も経理も同じものを確認でき、顧客に対して何をしたかが一か所にまとまります。属人化については、売上データとレターパックが矢澤を経由しないと反映されず、営業部の中でも代わりができない状態です。これを経理に引き継ぐことで、タイムラグがなくなり、情報も新しくなります。経理にとっても、顧客の動きが見えるようになるメリットがあります。");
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

// ===== 5. 営業の実際の声 =====
{
  const s = body("営業からは「探す・聞く」手間が減ったという声が出ています", "使っている営業の声");
  const lw = 6.9, rx = L + lw + 0.5, rw = R - rx;
  const tl = [
    ["名刺管理", "名刺管理が個人のものでなくなり、いつ接触したか、アプローチまでの時間がすぐ確認できる"],
    ["メール", "顧客とのメールを、自分のメールソフトで探さなくてよくなった"],
    ["顧客状況", "顧客の状況に圧倒的に早くたどり着ける。社内でも外出先でも確認できる"],
    ["営業数字", "年間・個人・月間の目標を一か所で管理でき、あちこちの資料を見に行かなくなった"],
    ["顧客単価", "顧客ごとの単価を、営業でも把握できるようになった"],
  ];
  const cl = [
    ["契約書まわり", "契約書の確認や作成が速くなった"],
    ["メールの下書き", "顧客へのメールの下書きをすぐに作れる"],
    ["企画書", "企画書のたたき台を短時間で作れる"],
    ["顧客情報", "誰が聞いても同じ正確な顧客情報を引き出せる。口頭やざっくりした共有ではなくなった"],
  ];
  const block = (x, w, head, list, rowH) => {
    T(s, head, { x, y: 1.75, w, h: 0.4, fontSize: 16, bold: true, color: GREEN });
    let y = 2.25;
    list.forEach((r) => {
      line(s, x, y, w, 0);
      T(s, r[0], { x, y: y + 0.12, w: 1.6, h: 0.4, fontSize: 13, bold: true });
      T(s, `「${r[1]}」`, { x: x + 1.65, y: y + 0.12, w: w - 1.65, h: rowH - 0.2, fontSize: 13, color: INK });
      y += rowH;
    });
    line(s, x, y, w, 0);
  };
  block(L, lw, "トランスリード", tl, 0.82);
  line(s, rx - 0.25, 1.75, 0, 4.85);
  block(rx, rw, "Claude", cl, 1.02);
  s.addNotes("実際に使っている営業の声をまとめました。トランスリードでは、名刺管理が個人のものでなくなり、いつ接触したかがすぐ分かること、顧客とのメールを自分のメールソフトで探さなくてよくなったこと、顧客の状況に社内でも外出先でもすぐにたどり着けること、目標を一か所で管理でき、あちこちの資料を見に行かなくなったこと、顧客ごとの単価を営業でも把握できるようになったことが挙がっています。Claudeでは、契約書まわりやメールの下書き、企画書の作成が速くなったことに加え、誰が聞いても同じ正確な顧客情報を引き出せるようになり、口頭やざっくりした共有がなくなりました。");
}

// ===== 6. 情報の流れ（現状）=====
{
  const s = body("営業・調査・経理の情報が別々にあり、矢澤に集中しています", "現状の課題");
  const lanes = [
    { name: "営業", y: 1.9, nodes: ["商談・見積", "受注"] },
    { name: "調査部", y: 3.25, nodes: ["調査・採取の予定", "調査結果・状況"] },
    { name: "経理", y: 4.6, nodes: ["売上データ", "レターパック発送"] },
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
  line(s, 6.4, 2.35, crmX - 6.4, 0, GREEN, 2);
  T(s, "直接入力", { x: 7.2, y: 2.0, w: 1.6, h: 0.3, fontSize: 11, color: GREEN });
  line(s, 6.4, 3.7, 1.0, 0, "BBBBBB", 1);
  T(s, "つながっていない", { x: 7.55, y: 3.5, w: 2.2, h: 0.4, fontSize: 13, bold: true, color: ORANGE, valign: "middle" });
  line(s, 6.4, 5.05, 0.9, 0, ORANGE, 2);
  s.addShape(pres.shapes.RECTANGLE, { x: 7.3, y: 4.7, w: 1.35, h: 0.7, fill: { color: TINT }, line: { color: ORANGE, width: 1 } });
  T(s, "矢澤", { x: 7.3, y: 4.7, w: 1.35, h: 0.7, fontSize: 14, bold: true, color: ORANGE, align: "center", valign: "middle" });
  line(s, 8.65, 5.05, crmX - 8.65, 0, ORANGE, 2);
  T(s, "月2回", { x: 8.85, y: 4.7, w: 1.0, h: 0.3, fontSize: 11, color: ORANGE });
  s.addShape(pres.shapes.RECTANGLE, { x: crmX, y: crmY, w: 2.73, h: crmH, fill: { color: GREEN }, line: { color: GREEN, width: 0 } });
  T(s, "トランスリード\n（営業のみ利用）", { x: crmX, y: crmY, w: 2.73, h: crmH, fontSize: 16, bold: true, color: "FFFFFF", align: "center", valign: "middle" });
  const probs = [
    "営業活動と、その先の調査情報が別々にあり、顧客の全体像が見えない",
    "売上データの取込は月2回で、数字が反映されるまでにタイムラグがある",
    "経理→矢澤→CRMと介在する人が多く、矢澤が不在だと止まる",
  ];
  let y = 5.95;
  probs.forEach((p, i) => {
    T(s, `${i + 1}．${p}`, { x: L, y, w: CW, h: 0.3, fontSize: 12.5, color: INK });
    y += 0.31;
  });
  s.addNotes("いまの情報の流れです。営業はトランスリードに直接入力していますが、調査部の情報はつながっていません。売上データとレターパックは、経理から矢澤を経由してCRMに入れており、売上データの取込は月2回です。介在する人が多く、矢澤が不在だと止まる、典型的な属人化の状態です。");
}

// ===== 7. 矢澤経由の業務と導入後 =====
{
  const s = body("矢澤経由の業務を、経理・調査が自分たちで完結できる形にします", "属人化の解消");
  const cols = [2.3, 3.6, 1.0, 1.3, 3.93];
  let y = 1.75;
  headRow(s, L, y, cols, ["業務", "現在の流れ", "介在", "反映まで", "導入後"]);
  y += 0.42;
  line(s, L, y, CW, 0, INK, 1.25);
  const rows = [
    ["売上データ", "経理が作成→矢澤が加工→CRMへ取込", "2名", "月2回", "経理が流し込む。月2回から毎週などに頻度を上げられる"],
    ["レターパック管理", "経理が記入表→矢澤が転記→CRMの残数更新", "2名", "数日〜", "経理が発送分を流し込む。残数がすぐ営業に共有される"],
    ["手書き依頼書", "経理が手入力で転記・確認", "1〜2名", "当日〜", "Claude Codeで読み取り・転記。今は利用上限で止まることがあり、それも解消"],
    ["調査の予定・結果", "管理はExcel。営業は社内で探すか、調査部に電話・口頭で聞くしかない", "2名", "都度", "調査部がCRM・Teamsに記録。営業・経理が自分で確認できる"],
  ];
  rows.forEach((r) => {
    let x = L;
    r.forEach((c, i) => {
      const o = { x, y: y + 0.12, w: cols[i] - 0.2, h: 0.85, fontSize: 13, color: INK, valign: "middle" };
      if (i === 0) Object.assign(o, { bold: true, fontSize: 14 });
      if (i === 3) Object.assign(o, { color: ORANGE, bold: true });
      if (i === 4) Object.assign(o, { color: GREEN });
      T(s, c, o);
      x += cols[i];
    });
    y += 1.05;
    line(s, L, y, CW, 0);
  });
  T(s, "ねらい：組織として管理する体制をつくり、仕組み化する。そのうえで、矢澤は作業から外れ、仕組みの設計と改善に時間を使う。", {
    x: L, y: 6.45, w: CW, h: 0.35, fontSize: 13, bold: true, color: GREEN });
  s.addNotes("矢澤を経由している業務を一覧にしました。売上データは経理が作り、矢澤が加工してCRMに入れており、取込は月2回です。導入後は経理が流し込むことで、毎週などに頻度を上げられます。レターパックも経理が発送分を流し込みます。手書き依頼書はClaude Codeで読み取り・転記しますが、今は利用上限で止まることがあり、専用の契約でそれも解消します。調査の予定と結果は今Excelで管理されており、営業は社内で探すか調査部に聞くしかありませんが、CRMとTeamsに記録することで自分で確認できるようになります。ねらいは、まず組織として管理する体制をつくり仕組み化すること、そのうえで矢澤は作業から外れ、仕組みの改善に時間を使うことです。");
}

// ===== 8. 売上データの取込頻度（グラフ）=====
{
  const s = body("売上データの取込頻度を上げ、数字のタイムラグを縮めます", "スピード");
  const x0 = 3.9, maxW = 5.2, maxD = 14;
  T(s, "数字が反映されるまでの最大日数", { x: L, y: 1.7, w: 6, h: 0.3, fontSize: 12, color: MUTE, bold: true });
  const bars = [
    { name: "現在", sub: "月2回（経理→矢澤→CRM）", d: 14, color: ORANGE, label: "約14日" },
    { name: "導入後の案", sub: "毎週（経理が流し込み）", d: 7, color: GREEN, label: "約7日" },
    { name: "将来", sub: "データが出せれば随時", d: 0.3, color: LGREEN, label: "当日も可能" },
  ];
  [0, 7, 14].forEach((d) => {
    const x = x0 + (d / maxD) * maxW;
    line(s, x, 2.1, 0, 2.85, RULE, 0.5);
    T(s, d + "日", { x: x - 0.4, y: 5.0, w: 0.8, h: 0.3, fontSize: 10, color: MUTE, align: "center" });
  });
  bars.forEach((b, i) => {
    const y = 2.2 + i * 0.92;
    T(s, b.name, { x: L, y, w: 3.0, h: 0.38, fontSize: 15, bold: true });
    T(s, b.sub, { x: L, y: y + 0.4, w: 3.2, h: 0.3, fontSize: 11, color: SUB });
    rect(s, x0, y + 0.1, (b.d / maxD) * maxW, 0.5, b.color);
    T(s, b.label, { x: x0 + (b.d / maxD) * maxW + 0.15, y: y + 0.1, w: 1.6, h: 0.5, fontSize: 15, bold: true, color: b.color === LGREEN ? GREEN : b.color, valign: "middle" });
  });
  line(s, 10.35, 1.75, 0, 3.4);
  T(s, "流し込みの手間", { x: 10.6, y: 1.75, w: 2.1, h: 0.3, fontSize: 12, color: SUB });
  T(s, "依頼1回", { x: 10.6, y: 2.1, w: 2.1, h: 0.7, fontSize: 30, bold: true, color: GREEN, valign: "middle" });
  T(s, "経理がデータを出せば、Claudeへの依頼で取込まで済む", { x: 10.6, y: 2.9, w: 2.1, h: 0.8, fontSize: 11, color: MUTE });
  T(s, "※過去の売上が後から変わることがあるため、月1回は当月を含む過去2か月分をまとめて流し込み直す。取込の頻度は経理と確認して決める。", {
    x: L, y: 5.35, w: CW, h: 0.3, fontSize: 11, color: SUB });
  T(s, "変わること", { x: L, y: 5.75, w: 3, h: 0.3, fontSize: 12, color: MUTE, bold: true });
  const eff = ["新しい売上をもとに、月の予測売上を立てられる", "経理のデータを流し込むたびに表記ゆれや重複を整え、データが正確になる", "顧客ごとの売上と営業活動を同じ画面で確認できる"];
  eff.forEach((e, i) => {
    const x = L + i * (CW / 3);
    line(s, x, 6.08, CW / 3 - 0.3, 0);
    T(s, e, { x, y: 6.16, w: CW / 3 - 0.3, h: 0.65, fontSize: 12.5 });
  });
  s.addNotes("売上データの取込頻度です。今は月2回のため、数字が反映されるまで最大で約2週間かかります。導入後は経理が流し込むことで、毎週などに頻度を上げられます。経理がデータを出せれば、取込はClaudeに依頼するだけなので、物理的には当日反映もできます。ただ、過去の売上が後から変わることもあるため、月1回は当月を含む過去2か月分をまとめて流し込み直す運用を考えています。頻度は経理と確認して決めます。新しい売上をもとに予測売上を立てられること、流し込みのたびに表記ゆれや重複を整えてデータが正確になることが、大きなメリットです。");
}

// ===== 9. 3つのツールの役割 =====
{
  const s = body("3つのツールは役割を分け、それぞれ「会社に残す」ために使います", "導入するツール");
  const w = CW / 3;
  const info = [
    { name: TL.name, role: "顧客・案件・売上の記録先", items: ["調査の予定・結果を顧客にひも付け", "売上データ・レターパックを流し込み入力", "担当が変わっても履歴が残る"],
      who: "調査部2名・経理1名", cost: `月額 ${yen(TL.month)}` },
    { name: MS.name, role: "社内の連絡・ファイルの置き場", items: ["Teamsで部署をまたいだ急ぎの連絡", "会社のメールに統一しCRMに自動記録", "手順書・資料を会社のフォルダに保存"],
      who: "調査部2名・経理1名", cost: `月額 ${yen(MS.month)}`, extra: `技術部2名はTeamsのみ（月額 ${yen(TE.month)}）` },
    { name: CC.name, role: "手作業を減らす道具", items: ["手書き依頼書の読み取り・転記", "売上データの加工・取込の自動化", "現場が自分で業務改善できる"],
      who: "調査部1名・経理1名", cost: `月額 ${yen(CC.month)}` },
  ];
  info.forEach((c, i) => {
    const x = L + i * w;
    if (i > 0) line(s, x - 0.2, 1.85, 0, 4.75);
    T(s, c.name, { x, y: 1.85, w: w - 0.5, h: 0.5, fontSize: 22, bold: true, color: GREEN });
    T(s, c.role, { x, y: 2.4, w: w - 0.5, h: 0.35, fontSize: 14, bold: true, color: INK });
    let y = 3.0;
    c.items.forEach((it) => {
      line(s, x, y, w - 0.5, 0);
      T(s, it, { x, y: y + 0.1, w: w - 0.5, h: 0.45, fontSize: 13, color: INK, valign: "middle" });
      y += 0.6;
    });
    line(s, x, y, w - 0.5, 0);
    T(s, "対象", { x, y: 5.1, w: 1.0, h: 0.3, fontSize: 11, color: MUTE });
    T(s, c.who, { x, y: 5.4, w: w - 0.5, h: 0.35, fontSize: 14, bold: true });
    T(s, c.cost, { x, y: 5.78, w: w - 0.5, h: 0.4, fontSize: 16, bold: true, color: ORANGE });
    if (c.extra) T(s, c.extra, { x, y: 6.22, w: w - 0.5, h: 0.3, fontSize: 11, color: SUB });
  });
  s.addNotes("導入する3つのツールの役割です。トランスリードは顧客・案件・売上の記録先で、売上データとレターパックは経理が流し込みます。Microsoft 365は社内の連絡とファイルの置き場で、技術部の2名はTeamsだけの安いプランで入れます。Claude Codeは手作業を減らす道具です。どれも、情報を個人ではなく会社に残すために使います。");
}

// ===== 10. Teams＋Outlookでの情報集約 =====
{
  const s = body("顧客の情報はトランスリード、社内の情報はTeamsに集めます", "Teamsでの情報集約");
  const lx = L, lw = 5.0;
  T(s, "情報の置き場を2つに分ける", { x: lx, y: 1.8, w: lw, h: 0.35, fontSize: 14, bold: true });
  const split = [
    ["トランスリード", "顧客にひも付く情報", "取引先・担当者／案件・見積／活動履歴・メール／売上・レターパック"],
    ["Teams", "顧客にひも付かない情報", "営業部・技術部の急ぎの連絡／部署間の依頼と期日／写真・データ・手順書・会議資料"],
  ];
  let y = 2.3;
  split.forEach((r, i) => {
    rect(s, lx, y, lw, 1.65, i === 0 ? GTINT : "F5F5F5");
    T(s, r[0], { x: lx + 0.25, y: y + 0.15, w: 2.3, h: 0.4, fontSize: 16, bold: true, color: GREEN });
    T(s, r[1], { x: lx + 2.4, y: y + 0.18, w: 2.5, h: 0.35, fontSize: 12, color: SUB });
    T(s, r[2].split("／").join("\n"), { x: lx + 0.25, y: y + 0.6, w: lw - 0.5, h: 1.0, fontSize: 12, color: INK });
    y += 1.85;
  });
  const rx = 6.0, cw = [1.55, 2.5, 2.68];
  T(s, "今の組み合わせとの違い", { x: rx, y: 1.8, w: 6, h: 0.35, fontSize: 14, bold: true });
  y = 2.25;
  headRow(s, rx, y, cw, ["観点", "LINE WORKS＋Thunderbird", "Teams＋Outlook"], 99, 11);
  y += 0.36;
  line(s, rx, y, R - rx, 0, INK, 1.25);
  const comp = [
    ["写真・データ", "容量の制限で、写真やデータはほぼ送れない", "写真・データも送れ、技術部との急ぎの連絡も一本化"],
    ["CRMとの連携", "Thunderbirdのメールは CRMに記録されない", "Outlookの会社メールが CRMに自動で記録される"],
    ["チャットとメール", "別々のツールで、別々に管理", "同じ会社アカウントでつながる"],
    ["話題の整理", "トークが流れて埋もれる", "案件・部署ごとのチャネルで整理"],
    ["ファイル", "トーク内や個人のパソコンに散らばる", "会社のフォルダに一元保存"],
    ["退職・異動時", "個人のトークやメールに残りがち", "会社のアカウントに残り引き継げる"],
  ];
  comp.forEach((r) => {
    let x = rx;
    r.forEach((c, i) => {
      T(s, c, { x, y: y + 0.06, w: cw[i] - 0.12, h: 0.55, fontSize: 11.5, bold: i === 0, color: i === 2 ? GREEN : i === 1 ? SUB : INK, valign: "middle" });
      x += cw[i];
    });
    y += 0.64;
    line(s, rx, y, R - rx, 0);
  });
  s.addNotes("Teamsの位置づけです。顧客にひも付く情報はトランスリード、顧客にひも付かない社内の情報はTeamsに置く、と分けます。今のLINE WORKSとThunderbirdの組み合わせとの一番の違いは2つです。1つは、LINE WORKSでは容量の制限で写真やデータがほぼ送れませんが、Teamsなら送れるので、技術部と営業部の急ぎの連絡も一本化できること。もう1つは、Outlookの会社メールがCRMに自動で記録されることです。人が変わっても情報が会社に残ります。");
}

// ===== 11. 費用の内訳（表）=====
{
  const s = body(`追加費用は月額${yen(TOTAL_M)}、年額${yen(TOTAL_Y)}です`, "費用の内訳");
  const cols = [2.45, 0.65, 1.3, 1.3, 1.2, 1.2, 1.3, 1.25, 1.48];
  let y = 1.8;
  headRow(s, L, y, cols, ["導入パターン", "人数", "トランスリード", "Microsoft 365", "Claude Code", "Teamsのみ", "1名あたり月額", "月額", "年額"], 1, 10.5);
  y += 0.42;
  line(s, L, y, CW, 0, INK, 1.25);
  PATTERNS.forEach((p) => {
    const cells = [p.name, p.n + "名", ...TOOLS.map((t) => (p.tools.includes(t.key) ? yen(t.unit) : "－")), yen(p.per), yen(p.month), yen(p.year)];
    let x = L;
    cells.forEach((c, i) => {
      T(s, c, { x, y: y + 0.08, w: cols[i] - 0.12, h: 0.42, fontSize: i === 0 ? 15 : 13, bold: i === 0 || i >= 6, color: i === 6 ? GREEN : INK, align: i >= 1 ? "right" : "left", valign: "middle" });
      x += cols[i];
    });
    T(s, p.who, { x: L, y: y + 0.5, w: cols[0] + 0.5, h: 0.3, fontSize: 11, color: SUB });
    y += 0.9;
    line(s, L, y, CW, 0);
  });
  line(s, L, y, CW, 0, INK, 1.25);
  let x = L;
  const tot = ["合計", PEOPLE + "名", ...TOOLS.map((t) => yen(t.month)), "", yen(TOTAL_M), yen(TOTAL_Y)];
  tot.forEach((c, i) => {
    T(s, c, { x, y: y + 0.12, w: cols[i] - 0.12, h: 0.55, fontSize: i >= 7 ? 15 : 13, bold: true, color: i >= 7 ? ORANGE : INK, align: i >= 1 ? "right" : "left", valign: "middle" });
    x += cols[i];
  });
  T(s, "ツール別の月額", { x: L, y: y + 0.62, w: 3, h: 0.25, fontSize: 10, color: MUTE });
  const notes = [
    "金額はすべて税抜。消費税込みでは月額" + yen(Math.round(TOTAL_M * 1.1)) + "、年額" + yen(Math.round(TOTAL_Y * 1.1)) + "。",
    `トランスリードは追加1名あたり月${yen(TL.unit)}。Microsoft 365はBusiness Standard（年間契約・1名月${yen(MS.unit)}）。`,
    `Claude CodeはClaude TeamプランのStandard（年払い・1名月20ドル、1ドル155円換算で${yen(CC.unit)}）。ドル建てのため為替で変動。`,
    `技術部はTeamsだけを使う最安プランのMicrosoft Teams Essentials（年払い・1名月${yen(TE.unit)}）。`,
  ];
  let ny = y + 0.95;
  notes.forEach((n) => { T(s, n, { x: L, y: ny, w: CW, h: 0.28, fontSize: 11, color: SUB }); ny += 0.29; });
  s.addNotes(`費用の内訳です。対象は5名です。調査部1名と経理1名の2名は3つのツールを使い、1名あたり月${yen(PATTERNS[0].per)}です。調査部のもう1名はトランスリードとMicrosoft 365の2つで、月${yen(PATTERNS[1].per)}です。技術部の2名はTeamsだけを使う一番安いプランで、1名月${yen(TE.unit)}です。合計で月額${yen(TOTAL_M)}、年額${yen(TOTAL_Y)}です（税抜）。トランスリードの初期導入費用は既存契約で支払い済みのため、追加では発生しない想定です（要確認）。`);
}

// ===== 12. 費用の構成（グラフ）と既存投資の活用 =====
{
  const s = body("既に支払っている基盤の費用を、より多くの人で使う投資です", "費用の構成");
  const sorted = [...TOOLS].sort((a, b) => b.year - a.year);
  const x0 = 3.5, maxW = 4.2, max = sorted[0].year;
  T(s, "ツール別の年額（税抜）", { x: L, y: 1.75, w: 5, h: 0.3, fontSize: 12, color: MUTE, bold: true });
  sorted.forEach((t, i) => {
    const y = 2.15 + i * 0.88;
    T(s, t.name, { x: L, y: y + 0.0, w: 2.8, h: 0.38, fontSize: 15, bold: true });
    T(s, `${t.n}名 × 月${yen(t.unit)}`, { x: L, y: y + 0.4, w: 2.85, h: 0.3, fontSize: 11, color: SUB });
    const bw = Math.max((t.year / max) * maxW, 0.05);
    rect(s, x0, y + 0.1, bw, 0.45, i === 0 ? ORANGE : GREEN);
    T(s, yen(t.year), { x: x0 + bw + 0.15, y: y + 0.1, w: 1.6, h: 0.45, fontSize: 14, bold: true, valign: "middle" });
  });
  const rx = 9.5;
  line(s, rx - 0.3, 1.75, 0, 3.95);
  T(s, "トランスリード基盤の1人あたり年額", { x: rx, y: 1.75, w: 3.3, h: 0.3, fontSize: 12, color: MUTE, bold: true });
  stat(s, rx, 2.15, 3.2, `現在（営業${SALES_USERS}名）`, yen(PER_USER_BEFORE), `既存契約 年${yen(TL_BASE_YEAR)}を${SALES_USERS}名で割った額`);
  stat(s, rx, 3.95, 3.2, `導入後（${SALES_USERS + TL.n}名）`, yen(PER_USER_AFTER), "追加費用を含めて再計算", ORANGE);
  rect(s, L, 5.95, CW, 0.75, GTINT);
  T(s, `トランスリードは初期費用・会社契約（年${yen(TL_BASE_YEAR)}）を既に支払い済み。使う人が増えるほど、1人あたりの費用は下がり、投資効果は上がる。`, {
    x: L + 0.3, y: 5.95, w: CW - 0.6, h: 0.75, fontSize: 13, valign: "middle" });
  s.addNotes(`費用の構成です。一番大きいのはトランスリードです。大事なのは、トランスリードは初期費用と会社契約、年${yen(TL_BASE_YEAR)}をすでに支払っているという点です。今は営業5名で1人あたり年${yen(PER_USER_BEFORE)}ですが、調査・経理の3名が加わると、追加費用を含めても1人あたり年${yen(PER_USER_AFTER)}に下がります。使う人を増やすほど、既に払っている投資が生きてきます。`);
}

// ===== 13. 効果の試算 =====
{
  const s = body(`作業時間を月${W_SAVE}時間減らし、費用の${COVER}%を回収します`, "効果の試算");
  const w3 = CW / 3, sy = 1.6;
  stat(s, L, sy, w3 - 0.4, "削減できる時間（推測）", `月${W_SAVE}時間`, `月${W_BEFORE}時間 → ${W_AFTER}時間`, ORANGE);
  line(s, L + w3 - 0.2, sy, 0, 1.55);
  stat(s, L + w3, sy, w3 - 0.4, "最低賃金で換算", `約${yen(SAVE_YEN)}`, `岐阜県最低賃金 時給${yen(HOURLY)}×${W_SAVE}時間`);
  line(s, L + 2 * w3 - 0.2, sy, 0, 1.55);
  stat(s, L + 2 * w3, sy, w3 - 0.4, "追加費用（月額）", yen(TOTAL_M), `差額${yen(TOTAL_M - SAVE_YEN)}は、取込頻度の向上と矢澤不在でも止まらない体制で補う`);
  // 業務ごとの比較と根拠
  const cols = [3.0, 3.4, 5.73];
  let y = 3.38;
  headRow(s, L, y, cols, ["業務", "作業時間（月）　現在／導入後", "導入後の時間の根拠（推測）"], 99, 11);
  y += 0.36;
  line(s, L, y, CW, 0, INK, 1.25);
  const x0 = L + cols[0], maxW = 2.2, max = Math.max(...WORK.map((w) => w.before));
  WORK.forEach((w) => {
    T(s, w.name, { x: L, y: y + 0.1, w: cols[0] - 0.1, h: 0.32, fontSize: 12.5, bold: true });
    T(s, w.who, { x: L, y: y + 0.38, w: cols[0] - 0.1, h: 0.25, fontSize: 10, color: SUB });
    rect(s, x0, y + 0.12, (w.before / max) * maxW, 0.2, "C9C9C9");
    T(s, w.before + "時間", { x: x0 + (w.before / max) * maxW + 0.08, y: y + 0.08, w: 0.9, h: 0.28, fontSize: 10, color: SUB, valign: "middle" });
    rect(s, x0, y + 0.4, (w.after / max) * maxW, 0.2, GREEN);
    T(s, w.after + "時間", { x: x0 + (w.after / max) * maxW + 0.08, y: y + 0.36, w: 0.9, h: 0.28, fontSize: 10, bold: true, color: GREEN, valign: "middle" });
    T(s, w.basis, { x: x0 + cols[1], y: y + 0.05, w: cols[2], h: 0.56, fontSize: 11.5, color: INK, valign: "middle" });
    y += 0.66;
    line(s, L, y, CW, 0);
  });
  T(s, "※作業時間は現在の業務からの推測値。時給は岐阜県最低賃金（2026年10月1日発効）で、社会保険料などの会社負担は含まないため、実際の人件費はこれより高い。", {
    x: L, y: 6.62, w: CW, h: 0.3, fontSize: 10.5, color: SUB });
  s.addNotes(`効果の試算です。売上データ、レターパック、手書き依頼書、調査状況の確認の4つの業務で、今は月${W_BEFORE}時間ほどかかっていると推測しています。導入後は、加工や転記をClaudeに任せて人は確認だけにすること、営業が調査状況を自分で確認できることから、${W_AFTER}時間程度になると見ています。月${W_SAVE}時間を岐阜県の最低賃金${yen(HOURLY)}で換算すると約${yen(SAVE_YEN)}で、追加費用の月${yen(TOTAL_M)}の${COVER}%にあたります。最低賃金は社会保険料などの会社負担を含まないため、控えめな見積もりです。お金に換算できない効果として、矢澤が不在でも業務が止まらないこと、引き継ぎがデータで済むことも大きいと考えています。`);
}

// ===== 14. 承認事項と進め方 =====
{
  const s = body("ご承認いただければ1月から導入し、3月までに定着させます", "承認事項と今後の進め方");
  const lw = 5.9;
  T(s, "承認いただきたいこと", { x: L, y: 1.7, w: lw, h: 0.3, fontSize: 12, color: MUTE, bold: true });
  const asks = [
    ["01", "トランスリード 追加3名", `月額${yen(TL.month)}／年額${yen(TL.year)}`, `調査部2名・経理1名。1名月${yen(TL.unit)}`],
    ["02", "Microsoft 365 追加3名", `月額${yen(MS.month)}／年額${yen(MS.year)}`, "調査部2名・経理1名。Teams・会社メール"],
    ["03", "Claude Code 2名", `月額${yen(CC.month)}／年額${yen(CC.year)}`, "調査部1名・経理1名。業務の自動化"],
    ["04", "Teams Essentials 2名", `月額${yen(TE.month)}／年額${yen(TE.year)}`, "技術部2名。Teamsのみの最安プラン"],
  ];
  let y = 2.05;
  asks.forEach((a) => {
    line(s, L, y, lw, 0);
    T(s, a[0], { x: L, y: y + 0.12, w: 0.55, h: 0.4, fontSize: 17, bold: true, color: GREEN });
    T(s, a[1], { x: L + 0.65, y: y + 0.08, w: 2.6, h: 0.35, fontSize: 14, bold: true });
    T(s, a[2], { x: L + 3.1, y: y + 0.08, w: lw - 3.1, h: 0.35, fontSize: 13, bold: true, color: ORANGE, align: "right" });
    T(s, a[3], { x: L + 0.65, y: y + 0.48, w: lw - 0.7, h: 0.3, fontSize: 11, color: SUB });
    y += 0.9;
  });
  line(s, L, y, lw, 0, INK, 1.25);
  T(s, `合計 ${PEOPLE}名`, { x: L + 0.65, y: y + 0.15, w: 2.4, h: 0.4, fontSize: 15, bold: true });
  T(s, `月額${yen(TOTAL_M)}／年額${yen(TOTAL_Y)}`, { x: L + 2.6, y: y + 0.15, w: lw - 2.6, h: 0.4, fontSize: 15, bold: true, color: ORANGE, align: "right" });
  const rx = 7.2, rw = R - rx;
  line(s, rx - 0.4, 1.7, 0, 4.9);
  T(s, "進め方", { x: rx, y: 1.7, w: rw, h: 0.3, fontSize: 12, color: MUTE, bold: true });
  const steps = [
    ["1月", "アカウント発行・設定・説明会", "技術部のTeamsも同時に開始。入力ルールを1枚にまとめて共有"],
    ["2月", "経理が売上・レターパックを流し込み", "矢澤経由をやめ、取込の頻度を経理と決める"],
    ["3月", "調査情報をCRM・Teamsへ記録", "手書き依頼書の読み取りを自分たちで改善"],
  ];
  y = 2.05;
  steps.forEach((st) => {
    line(s, rx, y, rw, 0);
    T(s, st[0], { x: rx, y: y + 0.15, w: 0.9, h: 0.4, fontSize: 16, bold: true, color: GREEN });
    T(s, st[1], { x: rx + 1.0, y: y + 0.12, w: rw - 1.0, h: 0.38, fontSize: 14, bold: true });
    T(s, st[2], { x: rx + 1.0, y: y + 0.55, w: rw - 1.0, h: 0.5, fontSize: 11.5, color: SUB });
    y += 1.2;
  });
  line(s, rx, y, rw, 0);
  s.addNotes("承認いただきたいのは4点です。ご承認いただければ、1月にアカウント発行と説明会を行い、技術部のTeamsも同時に始めます。2月に経理が売上データとレターパックの流し込みを始め、取込の頻度を経理と決めます。3月には調査情報の記録と、手書き依頼書の読み取りの改善まで進め、定着させます。");
}

pres.writeFile({ fileName: OUT }).then(() => console.log("wrote", OUT, { TOTAL_M, TOTAL_Y, PEOPLE, PER_USER_AFTER, W_SAVE, SAVE_YEN, COVER }));
