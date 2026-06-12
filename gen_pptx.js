const pptxgen = require("pptxgenjs");

const NAVY = "1F2A44";
const CORAL = "E8553F";
const TEAL = "0E7C7B";
const SAND = "F7F3EA";
const WHITE = "FFFFFF";
const TEXT = "2B2B2B";
const MUTED = "6B6B6B";
const AMBER = "C98A2D";
const BLUE = "2E6FA3";
const WRED = "9C3D2E";
const FONT = "Yu Gothic";

const pres = new pptxgen();
pres.layout = "LAYOUT_16x9";
pres.title = "沖縄市一番街 活性化企画案";

let pageNo = 0;
function contentSlide(title) {
  pageNo++;
  const s = pres.addSlide();
  s.background = { color: SAND };
  s.addShape(pres.shapes.RECTANGLE, { x: 0.5, y: 0.32, w: 0.16, h: 0.36, fill: { color: CORAL } });
  s.addText(title, { x: 0.78, y: 0.22, w: 8.2, h: 0.56, fontSize: 22, bold: true,
    color: NAVY, fontFace: FONT, margin: 0, valign: "middle" });
  s.addText(String(pageNo + 1), { x: 9.4, y: 5.25, w: 0.4, h: 0.3, fontSize: 9,
    color: MUTED, fontFace: FONT, align: "right", margin: 0 });
  return s;
}

function card(s, x, y, w, h, fill) {
  s.addShape(pres.shapes.RECTANGLE, { x, y, w, h, fill: { color: fill } });
}

function bullets(items, opts) {
  return items.map((t, i) => ({ text: t,
    options: { bullet: { code: "2022", indent: 10 }, breakLine: true, paraSpaceAfter: i === items.length - 1 ? 0 : 6 } }));
}

// ---------- 1. Title ----------
{
  const s = pres.addSlide();
  s.background = { color: NAVY };
  s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 0.22, h: 5.625, fill: { color: CORAL } });
  s.addText("沖縄市一番街 活性化企画案", { x: 0.8, y: 1.7, w: 8.6, h: 0.9, fontSize: 38,
    bold: true, color: WHITE, fontFace: FONT, margin: 0 });
  s.addText("「文化と挑戦の街」への再定義と、沖縄そばによる昼の賑わい創出", {
    x: 0.8, y: 2.65, w: 8.6, h: 0.5, fontSize: 16, color: "F0C9A8", fontFace: FONT, margin: 0 });
  s.addText("2026年6月11日", { x: 0.8, y: 4.5, w: 4, h: 0.4, fontSize: 13,
    color: "AAB4C8", fontFace: FONT, margin: 0 });
}

// ---------- 2. 一番街の現状 ----------
{
  const s = contentSlide("一番街の現状 ── 中部最大の商業地からシャッター通りへ");
  const stats = [
    ["1975年", "沖縄初のアーケード商店街として開業"],
    ["約300m", "アーケードが続く通り。中部最大の商業地として繁栄"],
    ["1990年代", "空き店舗が急増し「シャッター通り」と呼ばれる状態に"],
  ];
  stats.forEach(([big, small], i) => {
    const x = 0.5 + i * 3.1;
    card(s, x, 1.05, 2.9, 1.55, WHITE);
    s.addText(big, { x: x + 0.2, y: 1.2, w: 2.5, h: 0.55, fontSize: 26, bold: true,
      color: TEAL, fontFace: FONT, margin: 0 });
    s.addText(small, { x: x + 0.2, y: 1.78, w: 2.5, h: 0.72, fontSize: 11,
      color: TEXT, fontFace: FONT, margin: 0 });
  });
  s.addText("衰退の構造的要因", { x: 0.5, y: 2.9, w: 5, h: 0.4, fontSize: 15, bold: true,
    color: NAVY, fontFace: FONT, margin: 0 });
  const causes = [
    ["郊外大型商業施設の台頭", "イオンモール沖縄ライカム等に購買力が流出"],
    ["モータリゼーション", "本土復帰後に車社会化。「歩く買い物」が衰退"],
    ["基地縮小に伴う顧客減", "米軍関係の消費が段階的に減少"],
  ];
  causes.forEach(([t, d], i) => {
    const x = 0.5 + i * 3.1;
    card(s, x, 3.35, 2.9, 1.55, WHITE);
    s.addShape(pres.shapes.OVAL, { x: x + 0.2, y: 3.55, w: 0.42, h: 0.42, fill: { color: CORAL } });
    s.addText(String(i + 1), { x: x + 0.2, y: 3.55, w: 0.42, h: 0.42, fontSize: 16, bold: true,
      color: WHITE, fontFace: FONT, align: "center", valign: "middle", margin: 0 });
    s.addText(t, { x: x + 0.75, y: 3.55, w: 2.0, h: 0.65, fontSize: 12.5, bold: true,
      color: NAVY, fontFace: FONT, margin: 0, valign: "middle" });
    s.addText(d, { x: x + 0.2, y: 4.25, w: 2.5, h: 0.6, fontSize: 10.5,
      color: MUTED, fontFace: FONT, margin: 0 });
  });
}

// ---------- 3. データで見る現状 ----------
{
  const s = contentSlide("データで見る現状（2022年・琉球新報調査）");
  const stats = [
    ["764店舗", "中心市街地の店舗数", TEAL],
    ["121店舗", "空き店舗数（10年前比 約20%減）", TEAL],
    ["+5%", "営業店舗数の増加（10年前比）", BLUE],
    ["+21%", "倉庫・車庫化した店舗の増加", WRED],
  ];
  stats.forEach(([big, small, c], i) => {
    const x = 0.5 + i * 2.33;
    card(s, x, 1.15, 2.13, 1.9, WHITE);
    s.addText(big, { x: x + 0.15, y: 1.4, w: 1.85, h: 0.7, fontSize: 28, bold: true,
      color: c, fontFace: FONT, margin: 0 });
    s.addText(small, { x: x + 0.15, y: 2.15, w: 1.85, h: 0.75, fontSize: 10.5,
      color: TEXT, fontFace: FONT, margin: 0 });
  });
  card(s, 0.5, 3.5, 9.0, 1.4, NAVY);
  s.addText("ボトルネックは「出店したい人はいるのに、貸せる物件がない」こと", {
    x: 0.85, y: 3.7, w: 8.3, h: 0.5, fontSize: 16, bold: true, color: WHITE, fontFace: FONT, margin: 0 });
  s.addText("所有者不明・老朽化による修繕費負担・貸す意思なし、が貸し渋りの三大要因", {
    x: 0.85, y: 4.25, w: 8.3, h: 0.4, fontSize: 12, color: "CADCFC", fontFace: FONT, margin: 0 });
}

// ---------- 4. 課題の整理 ----------
{
  const s = contentSlide("課題の整理（優先度順）");
  const rows = [
    ["昼間の空白", "夜の飲食客と昼の空間が分断され、昼に「来る理由」がない"],
    ["物件の流動性", "需要はあるのに貸せない（所有者不明・老朽化・貸す意思なし）"],
    ["担い手の高齢化", "廃業=空き店舗化の連鎖。事業承継の仕組みがない"],
    ["定住人口の減少", "中心部の人口が郊外へ流出し、日常の買い物客が細る"],
  ];
  rows.forEach(([t, d], i) => {
    const y = 1.05 + i * 1.02;
    card(s, 0.5, y, 9.0, 0.88, WHITE);
    s.addShape(pres.shapes.OVAL, { x: 0.72, y: y + 0.21, w: 0.46, h: 0.46, fill: { color: i === 0 ? CORAL : NAVY } });
    s.addText(String(i + 1), { x: 0.72, y: y + 0.21, w: 0.46, h: 0.46, fontSize: 17, bold: true,
      color: WHITE, fontFace: FONT, align: "center", valign: "middle", margin: 0 });
    s.addText(t, { x: 1.4, y, w: 2.3, h: 0.88, fontSize: 14.5, bold: true,
      color: NAVY, fontFace: FONT, valign: "middle", margin: 0 });
    s.addText(d, { x: 3.8, y, w: 5.5, h: 0.88, fontSize: 12,
      color: TEXT, fontFace: FONT, valign: "middle", margin: 0 });
  });
}

// ---------- 5. SWOT ----------
{
  const s = contentSlide("SWOT分析");
  const quads = [
    ["強み（Strengths）", TEAL, 0.5, 1.0, ["沖縄初のアーケード商店街という歴史性", "チャンプルー文化・音楽の街ブランド", "夜の飲食需要（居酒屋・バーの集積）", "KSAの実績と人材流入・低賃料"]],
    ["弱み（Weaknesses）", WRED, 5.1, 1.0, ["昼間の人通りの少なさ・昼夜の断絶", "店主の高齢化と後継者不足", "空き店舗・貸し渋り（所有者不明・老朽化）", "中心市街地の定住人口減少"]],
    ["機会（Opportunities）", BLUE, 0.5, 3.0, ["沖縄アリーナ来場者の取り込み", "出店需要は増加傾向", "インバウンドの「ディープな沖縄」志向", "中心市街地活性化の行政支援"]],
    ["脅威（Threats）", AMBER, 5.1, 3.0, ["郊外大型商業施設への購買流出", "車社会の定着（通過される街）", "建物老朽化・相続問題の深刻化", "那覇・北谷など競合エリアへの観光集中"]],
  ];
  quads.forEach(([t, c, x, y, items]) => {
    card(s, x, y, 4.4, 1.85, WHITE);
    card(s, x, y, 4.4, 0.42, c);
    s.addText(t, { x: x + 0.18, y, w: 4.0, h: 0.42, fontSize: 13, bold: true,
      color: WHITE, fontFace: FONT, valign: "middle", margin: 0 });
    s.addText(bullets(items), { x: x + 0.18, y: y + 0.52, w: 4.05, h: 1.25, fontSize: 10.5,
      color: TEXT, fontFace: FONT, margin: 0, valign: "top" });
  });
}

// ---------- 6. クロスSWOT ----------
{
  const s = contentSlide("クロスSWOT ── 戦略の3つの軸");
  const rows = [
    ["強み × 機会", "夜の賑わいとスタートアップ人材を「昼」に引き込む。沖縄アリーナ来場者を試合前後に商店街へ回遊させる", TEAL],
    ["弱み × 機会", "高い出店需要を使って空き店舗・承継問題を解く（サブリース、継業マッチング）", BLUE],
    ["強み × 脅威", "郊外モールと同じ土俵（品揃え・利便性）では戦わず、「コザでしか体験できないこと」に特化する", CORAL],
  ];
  rows.forEach(([t, d, c], i) => {
    const y = 1.15 + i * 1.35;
    card(s, 0.5, y, 9.0, 1.15, WHITE);
    card(s, 0.5, y, 0.14, 1.15, c);
    s.addText(t, { x: 0.85, y, w: 2.1, h: 1.15, fontSize: 15, bold: true,
      color: NAVY, fontFace: FONT, valign: "middle", margin: 0 });
    s.addText(d, { x: 3.1, y: y + 0.12, w: 6.2, h: 0.91, fontSize: 12,
      color: TEXT, fontFace: FONT, valign: "middle", margin: 0 });
  });
}

// ---------- 7. ターゲットとポジショニング ----------
{
  const s = contentSlide("ターゲットとポジショニング（3C / STP / 4P）");
  card(s, 0.5, 1.05, 4.4, 3.85, WHITE);
  s.addText("狙う顧客", { x: 0.7, y: 1.2, w: 4.0, h: 0.4, fontSize: 14, bold: true,
    color: TEAL, fontFace: FONT, margin: 0 });
  s.addText(bullets([
    "2回目以降の沖縄リピーター観光客",
    "音楽・カルチャー好き",
    "起業家・ノマドワーカー（KSA経由）",
    "沖縄アリーナ来場者",
    "周辺住民（昼のランチ・日常使い）",
  ]), { x: 0.7, y: 1.65, w: 4.0, h: 2.0, fontSize: 12, color: TEXT, fontFace: FONT, margin: 0, valign: "top" });
  s.addText("競合の郊外モールが満たせない「体験」を求める層に絞る", {
    x: 0.7, y: 4.15, w: 4.0, h: 0.6, fontSize: 10.5, italic: true, color: MUTED, fontFace: FONT, margin: 0 });

  card(s, 5.1, 1.05, 4.4, 1.5, NAVY);
  s.addText("「買い物の街」から\n「文化と挑戦の街」へ", { x: 5.35, y: 1.2, w: 3.9, h: 1.2,
    fontSize: 17, bold: true, color: WHITE, fontFace: FONT, margin: 0, valign: "middle" });
  const fourP = [
    ["Product", "物販より体験と場"],
    ["Price", "初期費用ほぼゼロの出店"],
    ["Place", "全天候アーケード=屋根のある広場"],
    ["Promotion", "コザらしさ発信・アリーナ連携"],
  ];
  fourP.forEach(([t, d], i) => {
    const y = 2.75 + i * 0.57;
    card(s, 5.1, y, 4.4, 0.47, WHITE);
    s.addText(t, { x: 5.3, y, w: 1.3, h: 0.47, fontSize: 11.5, bold: true,
      color: CORAL, fontFace: FONT, valign: "middle", margin: 0 });
    s.addText(d, { x: 6.6, y, w: 2.8, h: 0.47, fontSize: 10.5,
      color: TEXT, fontFace: FONT, valign: "middle", margin: 0 });
  });
}

// ---------- 8. 活性化策ロードマップ ----------
{
  const s = contentSlide("活性化策ロードマップ（全体）");
  const cols = [
    ["短期（〜1年）", TEAL, [
      ["二毛作営業", "居酒屋の昼間スペースをランチ・カフェに"],
      ["アリーナ連携", "試合前マルシェ・セット券・シャトル動線"],
      ["週末チャレンジショップ", "空き店舗をサブリースし日替わり出店"],
    ]],
    ["中期（1〜3年）", BLUE, [
      ["空き店舗バンク+サブリース", "貸主リスクをまちづくり会社が引き受け"],
      ["継業マッチング", "廃業を「承継」に変える。KSAが受け皿"],
      ["昼間人口の創出", "コワーキング・サテライト教室に転用"],
    ]],
    ["長期（3年〜）", NAVY, [
      ["居住の回復", "2階以上・空き家を住居やゲストハウスに"],
      ["ブランド統合", "音楽×挑戦の物語を束ねた観光商品化"],
    ]],
  ];
  cols.forEach(([t, c, items], i) => {
    const x = 0.5 + i * 3.1;
    card(s, x, 1.05, 2.9, 0.5, c);
    s.addText(t, { x, y: 1.05, w: 2.9, h: 0.5, fontSize: 14, bold: true,
      color: WHITE, fontFace: FONT, align: "center", valign: "middle", margin: 0 });
    items.forEach(([it, d], j) => {
      const y = 1.7 + j * 1.1;
      card(s, x, y, 2.9, 0.98, WHITE);
      s.addText(it, { x: x + 0.16, y: y + 0.08, w: 2.6, h: 0.4, fontSize: 12, bold: true,
        color: NAVY, fontFace: FONT, margin: 0 });
      s.addText(d, { x: x + 0.16, y: y + 0.46, w: 2.6, h: 0.48, fontSize: 10,
        color: MUTED, fontFace: FONT, margin: 0 });
    });
  });
}

// ---------- 9. うるま市の先行事例 ----------
{
  const s = contentSlide("先行事例 ── うるま市「沖縄そばのまち」");
  const steps = [
    ["2025年6〜8月", "第1回沖縄そばスタンプラリー開催。店舗間交流が生まれる"],
    ["2026年5月1日", "市内16店舗で「うるま市沖縄そば連合会」発足"],
    ["2026年6月3日", "「沖縄そばのまち宣言」。メディア露出で一気に認知拡大"],
    ["今後", "10/17「沖縄そばの日」イベント、店主トレーディングカード作成"],
  ];
  steps.forEach(([t, d], i) => {
    const y = 1.05 + i * 0.82;
    s.addShape(pres.shapes.OVAL, { x: 0.62, y: y + 0.22, w: 0.3, h: 0.3, fill: { color: CORAL } });
    if (i < steps.length - 1) {
      s.addShape(pres.shapes.LINE, { x: 0.77, y: y + 0.52, w: 0, h: 0.55, line: { color: CORAL, width: 1.5 } });
    }
    s.addText(t, { x: 1.1, y, w: 1.95, h: 0.74, fontSize: 12.5, bold: true,
      color: NAVY, fontFace: FONT, valign: "middle", margin: 0 });
    s.addText(d, { x: 3.1, y, w: 6.3, h: 0.74, fontSize: 11.5,
      color: TEXT, fontFace: FONT, valign: "middle", margin: 0 });
  });
  card(s, 0.5, 4.45, 9.0, 0.85, WHITE);
  s.addText([
    { text: "学べる点: ", options: { bold: true, color: TEAL } },
    { text: "①横連携は低コストで始められる ②軽い企画（スタンプラリー）が組織化の入口になる ③「宣言」の広報効果。うるま市は専門店40店超で県内2位の集積", options: { color: TEXT } },
  ], { x: 0.75, y: 4.45, w: 8.55, h: 0.85, fontSize: 11, fontFace: FONT, valign: "middle", margin: 0 });
}

// ---------- 10. 沖縄市のそば資源 ----------
{
  const s = contentSlide("沖縄市の沖縄そば資源");
  const shops = [
    ["我部祖河食堂 コザ店", "昭和41年創業「元祖ソーキそば」の系譜を引く老舗"],
    ["根夢（安慶田）", "「三代目沖縄そば王」受賞店。ミックスそばが看板"],
    ["なーざと家（宮里）", "元祖ドカツオ出汁。濃厚かつおスープに固定ファン"],
    ["上原ぜんざい（諸見里）", "ぜんざい店ながらそばの評価も高い実力店"],
  ];
  shops.forEach(([t, d], i) => {
    const x = 0.5 + (i % 2) * 4.6;
    const y = 1.05 + Math.floor(i / 2) * 1.45;
    card(s, x, y, 4.4, 1.3, WHITE);
    card(s, x, y, 0.14, 1.3, TEAL);
    s.addText(t, { x: x + 0.32, y: y + 0.14, w: 3.9, h: 0.45, fontSize: 13.5, bold: true,
      color: NAVY, fontFace: FONT, margin: 0 });
    s.addText(d, { x: x + 0.32, y: y + 0.6, w: 3.9, h: 0.6, fontSize: 11,
      color: TEXT, fontFace: FONT, margin: 0 });
  });
  card(s, 0.5, 4.15, 9.0, 1.05, NAVY);
  s.addText([
    { text: "課題: ", options: { bold: true, color: "F0C9A8" } },
    { text: "店が市内に分散し「そばの街」としての面的な見せ方ができていない。一番街・中心市街地との結びつきも弱い。", options: { color: WHITE } },
  ], { x: 0.78, y: 4.15, w: 8.45, h: 1.05, fontSize: 12.5, fontFace: FONT, valign: "middle", margin: 0 });
}

// ---------- 11. なぜ「そば」が効くのか ----------
{
  const s = contentSlide("なぜ「沖縄そば」が一番街の課題に効くのか");
  s.addText("沖縄そばは本質的に「昼の食文化」。一番街最大の弱点である昼間の空白と、時間帯がぴったり噛み合う。", {
    x: 0.5, y: 0.95, w: 9.0, h: 0.45, fontSize: 13, color: TEXT, fontFace: FONT, margin: 0 });
  const rows = [
    ["昼間の空白", "ランチ需要の中心であるそばが、昼に「来る理由」を作る"],
    ["居酒屋の昼間スペース", "昼そばの間借り出店=「二毛作営業」の具体的な中身になる"],
    ["店主の高齢化", "屋号・レシピ・常連ごと引き継ぐ「継業」と相性が良い"],
    ["観光客のディープ志向", "国際通りにない「地元の味」として老舗そばを訴求できる"],
  ];
  rows.forEach(([t, d], i) => {
    const y = 1.55 + i * 0.78;
    card(s, 0.5, y, 3.4, 0.66, WHITE);
    s.addText(t, { x: 0.66, y, w: 3.1, h: 0.66, fontSize: 12, bold: true,
      color: WRED, fontFace: FONT, valign: "middle", margin: 0 });
    s.addText("→", { x: 4.0, y, w: 0.5, h: 0.66, fontSize: 16, bold: true,
      color: CORAL, fontFace: FONT, align: "center", valign: "middle", margin: 0 });
    card(s, 4.6, y, 4.9, 0.66, WHITE);
    s.addText(d, { x: 4.76, y, w: 4.6, h: 0.66, fontSize: 11,
      color: TEXT, fontFace: FONT, valign: "middle", margin: 0 });
  });
  card(s, 0.5, 4.75, 9.0, 0.6, TEAL);
  s.addText("さらに、夜の飲食街と接続した深夜の「〆そば」は、那覇ともうるまとも被らない一番街だけのポジション", {
    x: 0.78, y: 4.75, w: 8.45, h: 0.6, fontSize: 12, bold: true, color: WHITE,
    fontFace: FONT, valign: "middle", margin: 0 });
}

// ---------- 12. そば活性化策ロードマップ ----------
{
  const s = contentSlide("沖縄そば活性化策ロードマップ");
  const cols = [
    ["短期（半年〜1年）", TEAL, [
      ["「コザそば会」結成", "10〜15店でデジタルスタンプラリー。開発はKSAに委託"],
      ["昼そば二毛作", "居酒屋の昼間に老舗の2号店や若手が間借り出店"],
      ["そばの日（10/17）", "うるまと「中部そば週間」として相互送客"],
    ]],
    ["中期（1〜3年）", BLUE, [
      ["〆そばの名物化", "金土深夜に屋台・深夜営業店。夜文化と一体で発信"],
      ["そば継業バンク", "味と屋号ごと若手に承継。KSA人材が受け皿"],
      ["チャレンジそば店舗", "週替わり店主の共同そば店で独立前のテスト出店"],
    ]],
    ["長期（3年〜）", NAVY, [
      ["中部そば街道", "うるま市と広域連携し「そば巡りルート」を形成"],
      ["製麺・出汁の体験観光", "そば打ち体験・食べ比べをインバウンド商品に"],
    ]],
  ];
  cols.forEach(([t, c, items], i) => {
    const x = 0.5 + i * 3.1;
    card(s, x, 1.05, 2.9, 0.5, c);
    s.addText(t, { x, y: 1.05, w: 2.9, h: 0.5, fontSize: 13.5, bold: true,
      color: WHITE, fontFace: FONT, align: "center", valign: "middle", margin: 0 });
    items.forEach(([it, d], j) => {
      const y = 1.7 + j * 1.18;
      card(s, x, y, 2.9, 1.06, WHITE);
      s.addText(it, { x: x + 0.16, y: y + 0.08, w: 2.6, h: 0.4, fontSize: 12, bold: true,
        color: NAVY, fontFace: FONT, margin: 0 });
      s.addText(d, { x: x + 0.16, y: y + 0.46, w: 2.6, h: 0.56, fontSize: 10,
        color: MUTED, fontFace: FONT, margin: 0 });
    });
  });
}

// ---------- 13. KPIと留意点 ----------
{
  const s = contentSlide("成果指標（KPI）と留意点");
  card(s, 0.5, 1.05, 4.4, 4.15, WHITE);
  s.addText("KPI", { x: 0.7, y: 1.2, w: 4.0, h: 0.4, fontSize: 14, bold: true,
    color: TEAL, fontFace: FONT, margin: 0 });
  s.addText(bullets([
    "昼間（11〜15時）の歩行者通行量",
    "空き店舗数と「貸出可能」物件数",
    "新規出店数と3年生存率",
    "二毛作・チャレンジ店舗からの独立開業数",
    "継業成立件数",
    "スタンプラリー参加者数・周遊店舗数",
    "〆そば提供店の深夜売上",
    "アリーナイベント日の商店街売上",
  ]), { x: 0.7, y: 1.65, w: 4.0, h: 3.4, fontSize: 11, color: TEXT, fontFace: FONT, margin: 0, valign: "top" });

  card(s, 5.1, 1.05, 4.4, 1.95, WHITE);
  s.addText("二番煎じを避ける", { x: 5.3, y: 1.2, w: 4.0, h: 0.4, fontSize: 13, bold: true,
    color: CORAL, fontFace: FONT, margin: 0 });
  s.addText("うるま市は結成・宣言済みで先行。沖縄市は「〆そば×夜文化」と「起業・継業の仕組み」で差別化し、広域では連携する二段構えで臨む。", {
    x: 5.3, y: 1.62, w: 4.0, h: 1.3, fontSize: 11.5, color: TEXT, fontFace: FONT, margin: 0 });
  card(s, 5.1, 3.25, 4.4, 1.95, WHITE);
  s.addText("店主主導で進める", { x: 5.3, y: 3.4, w: 4.0, h: 0.4, fontSize: 13, bold: true,
    color: CORAL, fontFace: FONT, margin: 0 });
  s.addText("連合会づくりは行政主導より店主主導が長続きする（うるまも自然発生）。市・商工会議所は事務局・補助金・広報の後方支援に徹する。", {
    x: 5.3, y: 3.82, w: 4.0, h: 1.3, fontSize: 11.5, color: TEXT, fontFace: FONT, margin: 0 });
}

// ---------- 14. まとめ ----------
{
  const s = pres.addSlide();
  s.background = { color: NAVY };
  s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 0.22, h: 5.625, fill: { color: CORAL } });
  s.addText("まとめ", { x: 0.8, y: 0.55, w: 8.4, h: 0.6, fontSize: 28, bold: true,
    color: WHITE, fontFace: FONT, margin: 0 });
  const msgs = [
    ["昔に戻すのではなく、再定義する", "目指すのは物販商店街の復活ではなく「文化と挑戦の街」。夜の賑わいとKSAという動き出した流れを昼につなぎ直す"],
    ["沖縄そばで「昼」を埋める", "そばは昼の食文化。二毛作営業・コザそば会・〆そばで、一番街最大の弱点である昼間の空白を埋める"],
    ["うるまと競わず、中部で束ねる", "差別化（夜×そば、起業・継業）と広域連携（中部そば街道）の二段構えで、那覇に並ぶ「そばの中部圏」をつくる"],
  ];
  msgs.forEach(([t, d], i) => {
    const y = 1.5 + i * 1.25;
    s.addShape(pres.shapes.OVAL, { x: 0.85, y: y + 0.05, w: 0.45, h: 0.45, fill: { color: CORAL } });
    s.addText(String(i + 1), { x: 0.85, y: y + 0.05, w: 0.45, h: 0.45, fontSize: 17, bold: true,
      color: WHITE, fontFace: FONT, align: "center", valign: "middle", margin: 0 });
    s.addText(t, { x: 1.5, y, w: 8.0, h: 0.5, fontSize: 16, bold: true,
      color: WHITE, fontFace: FONT, margin: 0 });
    s.addText(d, { x: 1.5, y: y + 0.5, w: 8.0, h: 0.6, fontSize: 11.5,
      color: "AAB4C8", fontFace: FONT, margin: 0 });
  });
}

pres.writeFile({ fileName: __dirname + "/一番街活性化企画案.pptx" }).then(() => {
  console.log("OK: 一番街活性化企画案.pptx");
});
