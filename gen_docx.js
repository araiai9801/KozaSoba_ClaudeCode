const fs = require("fs");
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
        AlignmentType, LevelFormat, HeadingLevel, BorderStyle, WidthType,
        ShadingType, PageNumber, Footer, PageBreak } = require("docx");

const FONT = "Yu Gothic";
const CONTENT_W = 9026;

function h1(text) {
  return new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun(text)] });
}
function h2(text) {
  return new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun(text)] });
}
function h3(text) {
  return new Paragraph({ heading: HeadingLevel.HEADING_3, children: [new TextRun(text)] });
}
function p(text, opts = {}) {
  return new Paragraph({ spacing: { after: 120 }, children: [new TextRun({ text, ...opts })] });
}
function bullet(text) {
  return new Paragraph({ numbering: { reference: "bullets", level: 0 },
    spacing: { after: 60 }, children: [new TextRun(text)] });
}
function bullet2(text) {
  return new Paragraph({ numbering: { reference: "bullets", level: 1 },
    spacing: { after: 60 }, children: [new TextRun(text)] });
}
function numItem(ref, title, body) {
  return new Paragraph({ numbering: { reference: ref, level: 0 },
    spacing: { after: 100 },
    children: [new TextRun({ text: title, bold: true }), new TextRun(" — " + body)] });
}

const border = { style: BorderStyle.SINGLE, size: 1, color: "AAAAAA" };
const borders = { top: border, bottom: border, left: border, right: border };
const cellMargins = { top: 80, bottom: 80, left: 120, right: 120 };

function makeTable(headers, rows, widths) {
  return new Table({
    width: { size: CONTENT_W, type: WidthType.DXA },
    columnWidths: widths,
    rows: [
      new TableRow({
        tableHeader: true,
        children: headers.map((t, i) => new TableCell({
          borders, width: { size: widths[i], type: WidthType.DXA },
          shading: { fill: "D9E6F2", type: ShadingType.CLEAR }, margins: cellMargins,
          children: [new Paragraph({ children: [new TextRun({ text: t, bold: true })] })]
        }))
      }),
      ...rows.map(r => new TableRow({
        children: r.map((t, i) => new TableCell({
          borders, width: { size: widths[i], type: WidthType.DXA }, margins: cellMargins,
          children: [new Paragraph({ children: [new TextRun(t)] })]
        }))
      }))
    ]
  });
}

const W2 = [2700, 6326];

const doc = new Document({
  styles: {
    default: { document: { run: { font: FONT, size: 21 } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 32, bold: true, font: FONT, color: "1F4E79" },
        paragraph: { spacing: { before: 320, after: 200 }, outlineLevel: 0 } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 26, bold: true, font: FONT, color: "2E75B6" },
        paragraph: { spacing: { before: 240, after: 140 }, outlineLevel: 1 } },
      { id: "Heading3", name: "Heading 3", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 22, bold: true, font: FONT },
        paragraph: { spacing: { before: 180, after: 100 }, outlineLevel: 2 } },
    ]
  },
  numbering: {
    config: [
      { reference: "bullets", levels: [
        { level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 540, hanging: 270 } } } },
        { level: 1, format: LevelFormat.BULLET, text: "◦", alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 1000, hanging: 270 } } } },
      ] },
      { reference: "tanki", levels: [
        { level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 540, hanging: 360 } } } } ] },
      { reference: "sobatanki", levels: [
        { level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 540, hanging: 360 } } } } ] },
    ]
  },
  sections: [{
    properties: {
      page: { size: { width: 11906, height: 16838 },
        margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 } }
    },
    footers: {
      default: new Footer({ children: [new Paragraph({
        alignment: AlignmentType.CENTER,
        children: [new TextRun({ children: [PageNumber.CURRENT], size: 18 })] })] })
    },
    children: [
      new Paragraph({ spacing: { before: 2400, after: 200 }, alignment: AlignmentType.CENTER,
        children: [new TextRun({ text: "沖縄市一番街 活性化企画案", size: 56, bold: true, color: "1F4E79" })] }),
      new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 120 },
        children: [new TextRun({ text: "〜文化と挑戦の街への再定義と、沖縄そばによる昼の賑わい創出〜", size: 26 })] }),
      new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 600 },
        children: [new TextRun({ text: "2026年6月11日", size: 24 })] }),
      new Paragraph({ children: [new PageBreak()] }),

      h1("第1部 現状調査と課題整理"),
      h2("1. 一番街の現状"),
      bullet("1975年に沖縄初のアーケード商店街として開業した約300mの通り"),
      bullet("1960〜70年代前半は沖縄中部最大の商業地として繁栄"),
      bullet("1970年代後半から衰退、1990年代に「シャッター通り」化"),
      p("衰退の構造的要因:"),
      bullet2("郊外大型商業施設の台頭"),
      bullet2("本土復帰後のモータリゼーション"),
      bullet2("基地縮小に伴う顧客減"),
      h2("2. 直近のデータ（2022年・琉球新報調査）"),
      bullet("中心市街地764店舗のうち空き店舗は121店舗（10年前より約20%減）"),
      bullet("営業店舗数は10年前より約5%増 → 出店需要は高まっている"),
      bullet("倉庫・車庫化された店舗は57店舗（10年で約21%増）"),
      bullet("ボトルネックは「出店したい人はいるのに、貸せる物件がない」こと（所有者不明、老朽化・修繕費負担、貸す意思なし）"),
      h2("3. 既存の活性化の動き"),
      bullet("2022年「コザスタートアップ商店街（KSA）」始動。400名以上の起業家輩出、30社超のスタートアップ入居"),
      bullet("アーケード改修・防犯カメラ設置で環境改善"),
      bullet("ただし人流は金・土の夜の飲食（居酒屋・ミュージックバー）に集中し、日中（10〜15時）は人通りがまばら"),
      h2("4. 課題の整理（優先度順）"),
      makeTable(["課題", "本質"], [
        ["昼間の空白", "夜の飲食客と昼の空間が分断され、昼に「来る理由」がない"],
        ["物件の流動性", "需要はあるのに貸せない（所有者不明・老朽化・貸す意思なし）"],
        ["担い手の高齢化", "廃業=空き店舗化の連鎖。事業承継の仕組みがない"],
        ["定住人口の減少", "中心部の人口が郊外へ流出し、日常の買い物客が細る"],
      ], W2),
      new Paragraph({ children: [new PageBreak()] }),

      h1("第2部 マーケティング分析"),
      h2("1. SWOT分析"),
      h3("強み（Strengths）"),
      bullet("沖縄初のアーケード商店街という歴史性"),
      bullet("コザ独自のチャンプルー文化・音楽の街ブランド"),
      bullet("夜の飲食需要（居酒屋・バーの集積）"),
      bullet("コザスタートアップ商店街の実績と人材流入"),
      bullet("家賃が安く出店ハードルが低い"),
      h3("弱み（Weaknesses）"),
      bullet("昼間の人通りの少なさ・昼夜の客層断絶"),
      bullet("店主の高齢化と後継者不足"),
      bullet("空き店舗・貸し渋り（所有者不明、老朽化）"),
      bullet("中心市街地の定住人口減少"),
      bullet("鉄軌道がなく公共交通アクセスが弱い"),
      h3("機会（Opportunities）"),
      bullet("沖縄アリーナ来場者（スポーツ・興行客）"),
      bullet("出店需要は増加傾向（営業店舗数は微増）"),
      bullet("インバウンドの「ディープな沖縄」志向"),
      bullet("リモートワーク・ワーケーション需要"),
      bullet("市・県の中心市街地活性化支援策"),
      h3("脅威（Threats）"),
      bullet("郊外大型商業施設への購買流出"),
      bullet("車社会の定着（通過される街）"),
      bullet("建物老朽化・相続問題の深刻化"),
      bullet("那覇・北谷など競合エリアへの観光集中"),
      bullet("担い手不在による空洞化の加速"),
      h2("2. クロスSWOT（戦略の軸）"),
      bullet("強み×機会: 「夜の賑わい」と「スタートアップ人材」を昼に引き込む。沖縄アリーナ来場者を試合前後に商店街へ回遊させる"),
      bullet("弱み×機会: 高い出店需要を使って空き店舗・承継問題を解く（サブリース、継業マッチング）"),
      bullet("強み×脅威: 郊外モールと同じ土俵（品揃え・利便性）で戦わず、「コザでしか体験できないこと」に特化する"),
      h2("3. 3C分析"),
      bullet("顧客（Customer）: ①夜の飲食客（地元・米軍関係者）、②KSA関係の起業家・クリエイター、③「ディープな沖縄」を求める観光客、④アリーナ来場者、⑤周辺住民（高齢者含む）。現状①②しか取れていない"),
      bullet("競合（Competitor）: イオンモール沖縄ライカム等の郊外SC（利便性で勝てない）、那覇・国際通りや北谷アメリカンビレッジ（観光客の奪い合い）"),
      bullet("自社（Company）: 唯一無二の資産は「チャンプルー文化・音楽・戦後史」という物語性と、安い賃料・アーケードという空間。弱点は昼のコンテンツ不足と物件供給"),
      h2("4. STP"),
      bullet("ターゲット: 「モールでは満たされない体験を求める層」── 2回目以降の沖縄リピーター観光客、音楽・カルチャー好き、起業家・ノマドワーカー、アリーナ来場者"),
      bullet("ポジショニング: 「買い物の街」ではなく「文化と挑戦の街」。物販の復活ではなく、体験・滞在・創業の場として再定義する"),
      h2("5. 4P（体験経済向けに読み替え）"),
      makeTable(["要素", "方針"], [
        ["Product", "物販より「体験」（ライブ、食、歴史散策、ものづくり）と「場」（コワーキング、チャレンジショップ）"],
        ["Price", "低賃料を武器に、出店者には初期費用ゼロに近い仕組み（シェア店舗・週末出店）"],
        ["Place", "アーケード=雨天でも歩ける全天候型の強みを活かし、通り全体を「屋根のある広場」として運営"],
        ["Promotion", "SNS映えする「コザらしさ」（米軍文化×沖縄文化）の発信、アリーナ・観光協会との連携送客"],
      ], W2),
      new Paragraph({ children: [new PageBreak()] }),

      h1("第3部 活性化策（全体）"),
      h2("短期（1年以内・低コスト）"),
      numItem("tanki", "昼のすきま活用（二毛作営業）", "夜営業の居酒屋の昼間スペースを間借りランチ・昼カフェ・スイーツ店に貸す。空き店舗を増やさずに昼の灯りを増やせる即効策"),
      numItem("tanki", "アリーナ連携", "琉球ゴールデンキングスの試合日・イベント日に合わせた「試合前マルシェ」、シャトル動線とセット券"),
      numItem("tanki", "週末チャレンジショップ", "空き店舗1〜2軒を商店街振興組合がサブリースし、日替わり・週替わりで出店希望者に貸す"),
      h2("中期（1〜3年）"),
      numItem("tanki", "空き店舗バンク+サブリース事業", "市・商工会議所と連携し、所有者の「貸したくない理由」（修繕費・原状回復不安・相続）を個別に解消。改修費補助と組み合わせ、貸主リスクをまちづくり会社が引き受ける"),
      numItem("tanki", "継業マッチング", "高齢店主の廃業を「閉店」でなく「承継」に変える。技術や常連客ごと若手に引き継ぐ継業バンク。KSAの起業家ネットワークが引き受け手の供給源"),
      numItem("tanki", "昼間人口の創出", "空き店舗をコワーキング・サテライトオフィス・専門学校のサテライト教室に転用"),
      h2("長期（3年〜）"),
      numItem("tanki", "居住の回復", "商店街の2階以上や周辺の空き家を住居・ゲストハウスに転用し、「住む人がいる商店街」へ"),
      numItem("tanki", "「音楽と挑戦の街」ブランドの統合", "ゲート通り・ミュージックタウン・KSA・一番街の物語を一つに束ね、ナイトツアー〜昼の文化体験まで回遊できる観光商品にする"),
      new Paragraph({ children: [new PageBreak()] }),

      h1("第4部 沖縄そばを軸にした活性化策"),
      h2("1. 先行事例: うるま市の動き"),
      bullet("2026年5月1日、市内16店舗で「うるま市沖縄そば連合会」発足"),
      bullet("2026年6月3日、「沖縄そばのまち宣言」"),
      bullet("きっかけは2025年6〜8月の「第1回うるま市沖縄そばスタンプラリー」での店舗間交流"),
      bullet("今後: 10月17日「沖縄そばの日」イベント、店主トレーディングカード作成"),
      bullet("うるま市は40店舗以上の専門店があり、那覇市に次ぐ県内2番目の集積"),
      p("学べる点: ①個店の横連携は低コストで始められる、②スタンプラリーという軽い企画が組織化の入口になった、③「宣言」によるメディア露出効果"),
      h2("2. 沖縄市の沖縄そば資源"),
      makeTable(["店", "特徴"], [
        ["我部祖河食堂 コザ店", "昭和41年創業「元祖ソーキそば」の系譜を引く老舗"],
        ["根夢（安慶田）", "「三代目沖縄そば王」受賞店。ミックスそばが看板"],
        ["なーざと家（宮里）", "元祖ドカツオ出汁。濃厚かつおスープに固定ファン"],
        ["上原ぜんざい（諸見里）", "ぜんざい店ながらそばの評価も高い"],
      ], [3200, 5826]),
      p("課題: 店が市内に分散し「そばの街」としての面的な見せ方ができていない。一番街・中心市街地との結びつきが弱い。"),
      h2("3. なぜ「そば」が一番街の課題に効くのか"),
      p("沖縄そばは本質的に昼の食文化（ランチ需要中心）であり、一番街最大の弱点「昼間の空白」と時間帯がぴったり噛み合う。"),
      bullet("昼の空白 × そばのランチ需要 → 昼に「来る理由」を作れる唯一級のコンテンツ"),
      bullet("夜の居酒屋の昼間スペース × そば営業 → 「二毛作営業」の具体的中身になる"),
      bullet("店主の高齢化 × そばの継業 → 屋号・レシピ・常連ごと引き継ぐ継業と相性が良い"),
      bullet("観光客の「ディープな沖縄」志向 × 老舗そば → 国際通りにない「地元の味」"),
      p("さらに沖縄の「飲んだ後の〆」文化と接続した深夜の〆そばは、那覇ともうるまとも被らない一番街ならではのポジション。"),
      h2("4. そば活性化策"),
      h3("短期（半年〜1年）"),
      numItem("sobatanki", "「コザそば会」結成とスタンプラリー", "市内分散店+一番街周辺の食堂で10〜15店を束ね、デジタルスタンプラリーで回遊を可視化。開発はKSAのスタートアップに委託すれば地元エコシステムへの発注にもなる"),
      numItem("sobatanki", "一番街「昼そば二毛作」", "夜営業の居酒屋の昼間に、老舗そば店のセカンドブランドや独立希望の若手が間借り出店"),
      numItem("sobatanki", "沖縄そばの日（10/17）イベント", "うるまと同日開催で対立せず「中部そば週間」として相互送客。アリーナ試合日と重なれば「試合前そば」併催"),
      h3("中期（1〜3年）"),
      numItem("sobatanki", "「夜そば・〆そば」の名物化", "金土の深夜、アーケード内に〆そば屋台・深夜営業店を誘致。「コザの夜はバーで始まりそばで終わる」物語をゲート通りの夜文化と一体で発信"),
      numItem("sobatanki", "そば継業バンク", "高齢店主の廃業予定店を「味と屋号ごと」若手に承継。KSA人材や県外の飲食起業家が受け皿候補"),
      numItem("sobatanki", "チャレンジそば店舗", "一番街の空き店舗1軒を共同そば店（週替わり店主）にし、独立前の修行・テスト出店の場にする"),
      h3("長期（3年〜）"),
      numItem("sobatanki", "「中部そば街道」広域連携", "うるま市と競合せず連携。那覇に次ぐ集積のうるま+老舗を持つ沖縄市で中部圏として束ね、レンタカー観光客の「そば巡りルート」を作る。一番街はその拠点（案内所・食べ比べ・物販）を担う"),
      numItem("sobatanki", "製麺・出汁の体験観光", "そば打ち体験や食べ比べセットを一番街の空き店舗で常設化し、インバウンド向け「食文化体験」に育てる"),
      h2("5. 留意点"),
      bullet("うるま市は「結成済み・宣言済み」で先行。後追いの同型企画だけだと「二番煎じ」になるため、沖縄市は〆そば×夜文化と起業・継業の仕組みで差別化し、広域では連携する二段構えが現実的"),
      bullet("連合会づくりは行政主導より店主主導が長続きする（うるまも自然発生）。市や商工会議所は事務局・補助金・広報の後方支援に徹する"),
      new Paragraph({ children: [new PageBreak()] }),

      h1("第5部 成果指標（KPI）"),
      bullet("昼間（11〜15時）の一番街歩行者通行量"),
      bullet("空き店舗数と「貸出可能」物件数"),
      bullet("新規出店数と3年生存率"),
      bullet("二毛作営業・チャレンジ店舗の参加数、そこからの独立開業数"),
      bullet("継業成立件数"),
      bullet("スタンプラリー参加者数・周遊店舗数"),
      bullet("〆そば提供店の深夜売上"),
      bullet("アリーナイベント日の商店街売上"),

      h1("参考情報源"),
      bullet("琉球新報「コザの商店街、出店需要は高いけど…『貸し出せない』悩み」"),
      bullet("LIFULL HOME'S PRESS「沖縄市『コザスタートアップ商店街』」"),
      bullet("ITmedia「沖縄・コザの街のシャッターが少しずつ開き始めている理由」"),
      bullet("データのじかん「3年で沖縄コザの商店街をスタートアップの『ゆりかご』へ」"),
      bullet("Koza Startup Arcade 公式サイト（koza.rocks）"),
      bullet("コザウェブ（沖縄市観光ポータル）一番街・ゲート通り・沖縄そば特集"),
      bullet("中心市街地活性化協議会支援センター 沖縄市まちづくり事例"),
      bullet("沖縄タイムス「うるま市の16店が『沖縄そばのまち宣言』」"),
      bullet("RBC琉球放送「うるま市16店が連合会結成」"),
      bullet("我部祖河食堂 コザ店、沖縄そば情報ポータル『すば』ほか"),
    ]
  }]
});

Packer.toBuffer(doc).then(buffer => {
  fs.writeFileSync(__dirname + "/一番街活性化企画案.docx", buffer);
  console.log("OK: 一番街活性化企画案.docx");
});
