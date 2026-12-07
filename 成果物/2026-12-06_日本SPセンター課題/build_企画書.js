// v13: 見出し＝游ゴシック（太字）、本文＝游ゴシック Light。
// v12: ベージュの紙の質感・茶色の文字・ミントの差し色（Canva「ベージュ ビジネス 新商品プロモーション 企画書」を参考）
const pptxgen = require('pptxgenjs');
const path = require('path');
const pres = new pptxgen();
pres.defineLayout({ name: 'A4L', width: 11.69, height: 8.27 });
pres.layout = 'A4L';
const F = '游ゴシック Light', FS = '游ゴシック', FB = '游ゴシック';
pres.theme = { headFontFace: FS, bodyFontFace: F };
pres.title = '日立 ドラム式洗濯乾燥機 ビッグドラム BD-CX100P 販促企画書';

// 色：茶色の濃淡＋ミント
const NAVY = '6B4E33', BLUE = '8A5A2B', LBLUE = 'C2EDDB', MINT = 'C2EDDB', PALE = 'F7F2EA', GBG = 'E8DFD2';
const TXT = '3E3328', SUB = '5A4A3A', MUT = '6E5E50', BOR = 'CDBEAA', MID = 'D6CABB', INK = '4A2E14', CARD = '745F4A';
const IMG = n => path.join(__dirname, n);

pres.defineSlideMaster({ title: 'BASE', background: { path: IMG('img_paper.jpg') } });

const X = 0.75, W = 10.19;
const T = (s, text, o) => s.addText(text, Object.assign({ fontFace: (o && o.bold) ? FB : F, margin: 0, valign: 'top', isTextBox: true, color: TXT, fontSize: 12, lineSpacingMultiple: 1.5 }, o));
const RR = (s, x, y, w, h, color, r, line) => s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: r || 0.1, fill: { color }, line: line || { color, width: 0 } });
const RC = (s, x, y, w, h, color) => s.addShape(pres.shapes.RECTANGLE, { x, y, w, h, fill: { color }, line: { color, width: 0 } });
// 茶色の線で囲む枠
const BOX = (s, x, y, w, h) => s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.12, fill: { color: PALE }, line: { color: CARD, width: 1.25 } });

let pageNo = 0;
function pnum(s) { T(s, String(pageNo), { x: 10.3, y: 7.75, w: 0.64, h: 0.3, fontSize: 10, color: MUT, align: 'right', lineSpacingMultiple: 1 }); }
let curLabel = '';
const slide = (label) => { pageNo++; curLabel = label; const s = pres.addSlide({ masterName: 'BASE' }); pnum(s); return s; };
// 章の名前（01_市場 など）と、そのページで一番言いたいこと
function head(s, text) {
  T(s, curLabel, { x: X, y: 0.45, w: W, h: 0.55, fontSize: 22, color: INK, charSpacing: 1, lineSpacingMultiple: 1, valign: 'middle' });
  T(s, text, { x: X, y: 1.08, w: W, h: 0.6, fontFace: FS, fontSize: 19, bold: true, color: INK, charSpacing: 1, lineSpacingMultiple: 1.2, valign: 'middle' });
}
// 注釈と出所
function foot(s, note, source) {
  if (!note && !source) return;
  const runs = [];
  if (note) runs.push({ text: '注：' + note, options: { breakLine: !!source } });
  if (source) runs.push({ text: '出所：' + source });
  T(s, runs, { x: X, y: 6.9, w: 9.5, h: 0.85, fontSize: 9, color: MUT, lineSpacingMultiple: 1.35, valign: 'bottom' });
}
const P = (s, text, y, h, o) => T(s, text, Object.assign({ x: X, y, w: W, h, color: SUB }, o || {}));
const B = (t, c) => ({ text: t, options: { bold: true, fontFace: FB, color: c || BLUE } });

const NB = { type: 'none' }, BB = { type: 'solid', pt: 0.75, color: BOR }, LB = { type: 'solid', pt: 1, color: CARD };
function table(s, rows, o) {
  const tw = (o.table && o.table.w) || W;
  if (o.table && o.table.colW) { const sum = o.table.colW.reduce((p, q) => p + q, 0); o.table.colW = o.table.colW.map(v => v * tw / sum); }
  const hl = o.highlightCol;
  const data = rows.map((r, ri) => r.map((c, ci) => {
    const cell = typeof c === 'string' ? { text: c } : c;
    const base = { fontFace: F, fontSize: 11.5, color: TXT, bold: false, valign: 'middle', margin: [4, 10, 4, 10], lineSpacingMultiple: 1.3 };
    if (o.label) {
      if (ri === 0) Object.assign(base, { bold: true, color: MUT, fontSize: 10.5, border: [NB, NB, LB, NB] });
      else if (ci === 0) Object.assign(base, { bold: true, color: 'FFFFFF', fill: { color: CARD }, border: [NB, NB, { type: 'solid', pt: 1, color: 'FFFFFF' }, NB] });
      else Object.assign(base, { fill: { color: PALE }, border: [NB, NB, BB, NB] });
    } else {
      if (ri === 0) Object.assign(base, { bold: true, color: 'FFFFFF', fontSize: 11, fill: { color: CARD }, border: [NB, NB, NB, NB] });
      else Object.assign(base, { fill: { color: hl === ci ? 'E3F4EC' : PALE }, border: [NB, NB, BB, NB] });
      if (ri > 0 && ci === 0 && o.boldFirstCol) { base.bold = true; base.color = INK; }
    }
    cell.options = Object.assign(base, cell.options || {});
    if (cell.options.bold) cell.options.fontFace = FB;
    return cell;
  }));
  s.addTable(data, Object.assign({ x: X, w: tw }, o.table));
}
function stat(s, x, y, w, num, unit, label, o) {
  T(s, [{ text: num, options: { fontFace: FS, fontSize: (o && o.size) || 32, bold: true, color: INK } }, { text: unit, options: { fontFace: FB, fontSize: 13, bold: true, color: INK } }],
    { x, y, w, h: 0.75, valign: 'bottom', lineSpacingMultiple: 1 });
  T(s, label, { x, y: y + 0.8, w, h: 0.55, fontSize: 10, color: SUB, lineSpacingMultiple: 1.35 });
}
// 1 表紙
pageNo++;
let s = pres.addSlide({ masterName: 'BASE' });
s.addImage({ path: IMG('photo_cover.jpg'), x: 4.35, y: 1.15, w: 7.34, h: 4.89 });
T(s, '写真：BD-CX100P の設置イメージ（日立グローバルライフソリューションズ ニュースリリース、2026年4月15日）', { x: 4.35, y: 6.12, w: 7.0, h: 0.3, fontSize: 9, color: MUT, lineSpacingMultiple: 1 });
T(s, 'ドラム式\n洗濯乾燥機\n販促企画書', { x: X, y: 2.5, w: 3.5, h: 2.6, fontFace: FS, fontSize: 32, bold: true, color: INK, lineSpacingMultiple: 1.3, charSpacing: 1 });
s.addShape(pres.shapes.LINE, { x: X, y: 5.35, w: 3.2, h: 0, line: { color: CARD, width: 1, dashType: 'sysDot' } });
T(s, '商品：日立 ビッグドラム BD-CX100P\n内容：マーケティング＆コピー企画', { x: X, y: 5.5, w: 3.5, h: 0.8, fontSize: 11, color: SUB, lineSpacingMultiple: 1.6 });

// 2 目次
s = slide('');
T(s, '目次', { x: X, y: 3.6, w: 2.4, h: 0.8, fontFace: FS, fontSize: 30, bold: true, color: INK, valign: 'middle' });
s.addShape(pres.shapes.LINE, { x: 3.55, y: 1.0, w: 0, h: 6.2, line: { color: CARD, width: 1, dashType: 'sysDot' } });
const toc = [['01_企画概要', '3'], ['02_商品', '4〜5'], ['03_市場', '6〜7'], ['04_競合', '8'], ['05_ターゲット', '9〜11'], ['06_ツールと媒体', '12〜13'], ['07_キャッチコピー', '14〜17'], ['08_効果の確かめ方', '18'], ['09_出所', '19']];
toc.forEach((t, i) => {
  T(s, t[0], { x: 4.1, y: 1.45 + i * 0.6, w: 4.5, h: 0.45, fontSize: 15, color: INK, valign: 'middle', lineSpacingMultiple: 1 });
  T(s, t[1], { x: 8.7, y: 1.45 + i * 0.6, w: 1.5, h: 0.45, fontSize: 12, color: MUT, valign: 'middle', align: 'right', lineSpacingMultiple: 1 });
});

// 2 企画概要
s = slide('01_企画概要');
head(s, '共働きの2人に、置けるドラム式を届ける');
table(s, [['項目', '企画の内容', 'ページ'],
  ['商品', '日立 ビッグドラム BD-CX100P。奥行645mm、洗濯10kg・乾燥5.5kg', '4〜5'],
  ['市場', '洗濯乾燥機の普及率40.8%。ドラム式の出荷は103.8万台で過去最高', '6〜7'],
  ['競合', '同じ大きさの新製品3機種の中で、容量が最も大きく価格が最も安い', '8'],
  ['ターゲット', '置き場所に限りのある住まいの、共働きの2人暮らし', '9〜11'],
  ['ツールと媒体', '縦動画で知ってもらい、公式サイトと売場で置けるかを確かめてもらう', '12〜13'],
  ['キャッチコピー', '模様替えしたら、タオルがふんわりした。', '14〜17'],
  ['効果', '動画、認知度、寸法チェック、投稿の4つの数字で確かめる', '18']],
  { label: true, table: { y: 1.95, colW: [2.1, 7.0, 1.1], rowH: 0.56 } });
foot(s, '数字と事実には各ページの下に出所を書き、一覧を19ページにまとめた。元の資料を確認できなかった数字や、調べても見つからなかった内容は、そのことを書いている。', null);

// 3 商品
s = slide('02_商品');
head(s, '奥行64.5cmで10kg入るドラム式');
[['645', 'mm', '奥行。同社13kgモデルより75mm薄い'], ['10', 'kg', '洗濯容量。乾燥は5.5kg'], ['145', '分', '洗濯から乾燥までの時間（約）'], ['39', 'dB', '低騒音コースの乾燥時の運転音']]
  .forEach((d, i) => { const x = X + (i % 2) * 2.25, y = 1.95 + Math.floor(i / 2) * 1.75; RR(s, x, y, 2.1, 1.6, PALE, 0.08); stat(s, x + 0.2, y + 0.1, 1.8, d[0], d[1], d[2]); });
table(s, [['項目', '内容'],
  ['商品', '日立「ビッグドラム」BD-CX100P'],
  ['発売', '2026年6月中旬（オープン価格）'],
  ['外形寸法', '幅638×奥行645×高さ1,039mm'],
  ['ドラム', '直径535mm（同社13kgと同じ）'],
  ['乾燥方式', '風アイロン（低温ヒート式）'],
  ['主な機能', '洗剤の自動投入、「らくメンテ」'],
  ['価格の目安', '187,250円（価格.com最安）']],
  { boldFirstCol: true, table: { x: 5.55, y: 1.95, w: 5.39, colW: [1.35, 4.04], rowH: 0.43 } });
P(s, '選んだ理由は2つある。1つ目は、現在販売中で、数万円以上する長く使う家電であること。2つ目は、ドラム式でありながら置き場所を考えた大きさという、他社と比べやすい特長があることである。', 5.75, 0.95);
foot(s, '本体幅は600mm。左開き（L）と右開き（R）がある。価格は左開きの2026年12月7日時点。容量・時間・運転音はメーカーの公表値。', '日立グローバルライフソリューションズ ニュースリリース（2026年4月15日）／価格.com');

// 4 ベネフィット
s = slide('02_商品');
head(s, '良さは「なじむ見た目」と「干さずに乾く」こと');
table(s, [['商品の特長', '使う人にとっての良さ'],
  ['シームレスな形状とマットな質感のデザイン', { text: '家具のように部屋になじみ、置いた場所が生活感で目立たない', options: { bold: true, color: NAVY } }],
  ['洗濯から乾燥まで1台で行う', { text: '干す・取り込む手間がなくなり、天気も気にしなくてよい', options: { bold: true, color: NAVY } }],
  ['奥行645mm（同社13kgモデルより75mm薄い）', 'これまでドラム式をあきらめていた家でも、置ける可能性が広がる'],
  ['洗濯10kg・乾燥5.5kg', '2人分の洗濯物をまとめて洗って乾かせる'],
  ['液体洗剤・柔軟剤の自動投入', '毎回洗剤を量って入れなくてよい'],
  ['乾燥フィルターがない「らくメンテ」', '乾燥のたびのフィルター掃除がいらない'],
  ['低騒音コース（乾燥時39dB）', '仕事から帰った夜にも回しやすい']],
  { boldFirstCol: true, highlightCol: 1, table: { y: 1.95, colW: [4.4, 5.79], rowH: 0.48 } });
P(s, 'コピーでは、上の2行を組み合わせて伝える。見た目は、日立がこの製品で新しくした「空間に調和するデザイン」。機能は、洗濯で面倒なことの1位「干す・取り込む」（7ページ）をなくすこと。奥行の薄さは、置けるかどうかの不安に答える根拠として添える。', 5.95, 0.95);
foot(s, null, '日立グローバルライフソリューションズ ニュースリリース（2026年4月15日）の仕様表');

// 5 市場
s = slide('03_市場');
head(s, 'ドラム式の出荷は6年連続で過去最高');
s.addChart(pres.charts.BAR, [{ name: '普及率', labels: ['2025年3月末', '2026年3月末'], values: [38.8, 40.8] }], {
  x: X - 0.1, y: 1.95, w: 4.9, h: 3.1, barDir: 'col', chartColors: [MID, NAVY], barGapWidthPct: 80,
  showValue: true, dataLabelPosition: 'outEnd', dataLabelFontSize: 12, dataLabelColor: TXT, dataLabelFontFace: F, dataLabelFormatCode: '0.0"%"',
  catAxisLabelFontSize: 11, catAxisLabelColor: TXT, catAxisLabelFontFace: F, valAxisHidden: true, valGridLine: { style: 'none' }, catGridLine: { style: 'none' },
  valAxisMinVal: 0, valAxisMaxVal: 50, showLegend: false, showTitle: true, title: '洗濯乾燥機の普及率（二人以上の世帯）', titleFontSize: 11, titleColor: SUB, titleFontFace: F });
RR(s, 5.75, 1.95, 2.5, 1.55, PALE, 0.08); stat(s, 5.95, 2.0, 2.2, '103.8', '万台', 'ドラム式の国内出荷（2025年度）');
RR(s, 8.44, 1.95, 2.5, 1.55, PALE, 0.08); stat(s, 8.64, 2.0, 2.2, '433', '万台', '洗濯機全体の国内出荷（2025年度）');
T(s, 'ドラム式は前年度比4.3%増で、年度として初めて100万台を超え、6年連続で過去最高を更新した。洗濯機全体の約4台に1台にあたる。', { x: 5.75, y: 3.7, w: 5.19, h: 1.3, color: SUB });
P(s, '半分以上の世帯はまだ乾燥機能のついた洗濯機を持っていない一方で、ドラム式の出荷は増え続けている。伸びている市場で、まだ持っていない世帯が多い商品だといえる。', 5.35, 0.95);
foot(s, '普及率は「洗濯機一体型の衣類乾燥機」の数字で、縦型の洗濯乾燥機も含む。「約4台に1台」は433万台に対する割合を計算した。',
  '内閣府「消費動向調査」令和8年3月実施分 第3表（元の資料で確認）／日本電機工業会の発表を報じた電波新聞デジタル（2026年4月20日）');

// 6 不満
s = slide('03_市場');
head(s, '洗濯で面倒なことの1位は「干す」');
s.addChart(pres.charts.BAR, [{ name: '割合', labels: ['干す・取り込むが面倒', '天気が気になる', '部屋干しは邪魔'], values: [63, 46, 31] }], {
  x: X - 0.1, y: 1.9, w: 5.5, h: 2.6, barDir: 'bar', catAxisOrientation: 'maxMin', chartColors: [NAVY, MID, MID], barGapWidthPct: 55,
  showValue: true, dataLabelPosition: 'outEnd', dataLabelFontSize: 12, dataLabelColor: TXT, dataLabelFontFace: F, dataLabelFormatCode: '0"%"',
  catAxisLabelFontSize: 11, catAxisLabelColor: TXT, catAxisLabelFontFace: F, catAxisLineShow: false, valAxisHidden: true,
  valGridLine: { style: 'none' }, catGridLine: { style: 'none' }, valAxisMinVal: 0, valAxisMaxVal: 80, showLegend: false });
T(s, [B('買わない理由'), { text: '同じ調査では、ドラム式を買わない理由として価格、乾燥機能はいらないという考え、洗浄力への不安が挙がっている。日立も、これまでのドラム式は「サイズの制約から購入を見送られるケースもありました」と説明している。', options: { breakLine: true } },
  { text: ' ', options: { fontSize: 6, breakLine: true } }, B('使っている人'), { text: 'ドラム式の利用者100人の91.0%が満足と答え、選んだ理由の1位は「乾燥機能が優れている」（43.0%）だった。' }],
  { x: 6.6, y: 1.95, w: 4.34, h: 3.4, color: TXT, lineSpacingMultiple: 1.45 });
RR(s, X, 5.25, W, 1.35, PALE, 0.08);
T(s, [B('認知度について', NAVY), { text: '「置きやすい大きさのドラム式がある」ことがどれくらい知られているかを測った公開の調査は、見つからなかった。そこでこの企画では、動画の視聴後アンケートで「置ける大きさのドラム式があると知っていたか」を聞き、認知度を測る。' }],
  { x: X + 0.25, y: 5.38, w: W - 0.5, h: 1.15, lineSpacingMultiple: 1.45 });
foot(s, '面倒なことの割合はパナソニックの調査（2025年2月、640人）。電波新聞の記事から引用し、元の資料は見つからなかった。',
  '電波新聞デジタル（2025年7月8日）／日立 ニュースリリース（2026年4月15日）／NEXER・テイユー調査（2026年5〜6月、ドラム式利用者100人）');

// 7 競合
s = slide('04_競合');
head(s, '同じ大きさの3機種で、容量が最も大きい');
table(s, [['項目', '日立 BD-CX100P', 'シャープ ES-8L2', 'パナソニック NA-SX80PCL'],
  ['発売', '2026年6月中旬', '2026年11月19日', '2026年12月1日'],
  ['洗濯／乾燥容量', { text: '10kg／5.5kg', options: { bold: true, color: NAVY } }, '8kg／4kg', '8kg／4kg'],
  ['奥行', '645mm', '600mm', '650mm'],
  ['乾燥方式', '低温ヒート式', 'ヒートポンプ式', 'ヒートポンプ式'],
  ['価格.com最安', { text: '187,250円', options: { bold: true, color: NAVY } }, '257,330円', '212,850円']],
  { boldFirstCol: true, highlightCol: 1, table: { y: 1.95, colW: [2.0, 2.7, 2.6, 2.9], rowH: 0.52 } });
RR(s, X, 5.25, 4.97, 1.45, PALE, 0.08);
T(s, [B('強いところ', NAVY), { text: '洗濯・乾燥とも最も多く入り、価格も最も安い。2人分の洗濯物をまとめて乾かしたい人に向く。' }], { x: X + 0.2, y: 5.37, w: 4.57, h: 1.25, lineSpacingMultiple: 1.45 });
RR(s, X + 5.22, 5.25, 4.97, 1.45, GBG, 0.08);
T(s, [B('弱いところ', SUB), { text: 'ヒーターを使う乾燥方式のため、ヒートポンプ式より電気代がかかる可能性がある。奥行はシャープより45mm大きい。' }], { x: X + 5.42, y: 5.37, w: 4.57, h: 1.25, lineSpacingMultiple: 1.45 });
foot(s, 'メーカー別シェアの公開データは見つからなかったため、同じ大きさの新製品で比べた。価格は2026年12月7日時点、発売日は価格.comの表示。',
  '日立 ニュースリリース（2026年4月15日）／シャープ ES-8L2 仕様ページ／パナソニック NA-SX80PCL 商品ページ／価格.com');

// 8 仮説の修正
s = slide('05_ターゲット');
head(s, '調べた結果で、最初の仮説を直した');
RR(s, X, 1.95, 4.45, 3.2, GBG, 0.08);
T(s, '最初の仮説', { x: X + 0.3, y: 2.12, w: 3.85, h: 0.4, fontSize: 14, bold: true, color: SUB });
T(s, [B('ターゲット', SUB), { text: '洗濯物が多い、持ち家の子育て家族。', options: { breakLine: true } }, { text: ' ', options: { fontSize: 6, breakLine: true } },
  B('伝えること', SUB), { text: 'ドラム式が広まらないのは価格のせいなので、お得さを伝える。' }], { x: X + 0.3, y: 2.65, w: 3.85, h: 2.3, color: SUB });
s.addShape(pres.shapes.CHEVRON, { x: 5.42, y: 3.15, w: 0.6, h: 0.8, fill: { color: LBLUE }, line: { color: LBLUE, width: 0 } });
RR(s, 6.49, 1.95, 4.45, 3.2, NAVY, 0.08);
T(s, '修正後', { x: 6.79, y: 2.12, w: 3.85, h: 0.4, fontSize: 14, bold: true, color: 'FFFFFF' });
T(s, [B('ターゲット', LBLUE), { text: '置き場所に限りのある住まいの、共働きの2人暮らし（20〜30代）。', options: { breakLine: true } }, { text: ' ', options: { fontSize: 6, breakLine: true } },
  B('伝えること', LBLUE), { text: '部屋になじむ見た目と、干さずに乾かす確かな機能の両方。' }], { x: 6.79, y: 2.65, w: 3.85, h: 2.3, color: 'FFFFFF' });
P(s, '直した理由は2つある。1つ目は、価格だけでなく大きさが理由で購入を見送る人がいるとメーカーが説明しており、ドラム式を置けないと思っている人がいると考えたこと。2つ目は、共働き世帯が1,333万世帯（2025年）と専業主婦世帯（476万世帯）の約2.8倍あり、「干す・取り込むが面倒」（63%）という不満が大きいことである。', 5.4, 1.45);
foot(s, '約2.8倍は1,333万÷476万で計算した。', '日立 ニュースリリース（2026年4月15日）／労働政策研究・研修機構「専業主婦世帯と共働き世帯」（総務省「労働力調査（詳細集計）」）／電波新聞デジタル（2025年7月8日）');

// 9 ターゲット
s = slide('05_ターゲット');
head(s, 'ターゲットは、共働きの2人暮らし');
table(s, [['項目', 'ターゲットの姿'],
  ['暮らし', '共働きの夫婦またはカップルの2人暮らし（20〜30代）'],
  ['住まい', '賃貸マンションなど、洗濯機置き場の広さに限りがある'],
  ['平日', '2人とも帰りが遅く、洗濯は夜か休日にまとめている'],
  ['今の洗濯', '縦型洗濯機で洗い、部屋干しか、休日にベランダで干している'],
  ['情報を得る場所', 'Instagram、TikTok、YouTube、価格比較サイト、家電量販店']],
  { label: true, table: { y: 1.95, colW: [2.3, 7.89], rowH: 0.58 } });
P(s, 'この姿は6〜9ページの事実をもとにした仮説である。共働き世帯の数（1,333万世帯）は事実だが、そのうち賃貸で置き場所に悩む2人暮らしが何世帯あるかの公開データは見つからなかった。参考に、ドラム式の利用者800人の調査では、33.8%が18〜23時ごろに使っており、30代では40.0%だった。', 5.65, 1.3);
foot(s, null, '労働政策研究・研修機構「専業主婦世帯と共働き世帯」／パナソニック調査（2026年6月実施・8月20日発表、ヒートポンプ式ドラムの利用者800人）');

// 10 価値と場面
s = slide('05_ターゲット');
head(s, '伝える価値は1文、見せる場面は1つ');
BOX(s, X, 1.95, W, 1.65);
T(s, '商品の価値', { x: X + 0.35, y: 2.1, w: 3, h: 0.35, fontSize: 11, bold: true, color: BLUE });
T(s, '置き場所も部屋の見た目もあきらめずに、干す時間をなくせるドラム式洗濯乾燥機。', { x: X + 0.35, y: 2.5, w: W - 0.7, h: 0.95, fontFace: FS, fontSize: 17, bold: true, color: INK, lineSpacingMultiple: 1.4 });
BOX(s, X, 3.8, W, 1.65);
T(s, '良さを感じる場面', { x: X + 0.35, y: 3.95, w: 3, h: 0.35, fontSize: 11, bold: true, color: BLUE });
T(s, '家具と並べて置いても、部屋になじむ。夜に回して寝れば、朝には乾いた服をそのまま着られる。', { x: X + 0.35, y: 4.35, w: W - 0.7, h: 0.95, fontFace: FS, fontSize: 17, bold: true, color: INK, lineSpacingMultiple: 1.4 });
P(s, '人を動かすには価値を伝えるだけでなく、場面を見せる必要があるため、価値を1文にし、それを感じる場面を決めた。この2つを、コピーと動画、売場のPOPに共通して使う。見た目は日立の発表した新デザイン（シームレスな形状とマットな質感）、夜に回すことは低騒音コース（乾燥時39dB）と洗濯〜乾燥 約145分という仕様で裏づけられる。', 5.7, 1.1, { color: TXT });
foot(s, null, '日立 ニュースリリース（2026年4月15日）の仕様表');

// 11 媒体（購入までの流れ）
s = slide('06_ツールと媒体');
head(s, 'SNSで知り、公式サイトと売場で確かめる');
const st = [['知る', 'Instagram・TikTok（メイン）', '夜に回して朝に着る様子を15秒の縦動画で見せる'],
  ['確かめる', '日立の公式サイト', '置き場の寸法を入れると、置けるかがわかるページ'],
  ['比べる', '価格比較サイト', '電気代、乾燥時間、お手入れを質問と答えで示す'],
  ['実物を見る', '家電量販店', '置き場を実物大で再現した台に置き、POPをつける'],
  ['買う', '店頭・ネット', '設置できるかを店頭で確かめてから注文できる'],
  ['広める', 'Instagram・X', '「#干さない夜」で、置いた様子を投稿してもらう']];
const ramp = ['DDF3E9', 'C2EDDB', 'D6CABB', 'B49E86', '8E7660', CARD];
st.forEach((d, i) => {
  const w = 1.72, x = X + i * (w - 0.034);
  s.addShape(pres.shapes.CHEVRON, { x, y: 1.95, w, h: 0.62, fill: { color: ramp[i] }, line: { color: 'FFFFFF', width: 1.5 } });
  T(s, d[0], { x: x + 0.2, y: 1.95, w: w - 0.4, h: 0.62, fontSize: 12, bold: true, align: 'center', valign: 'middle', color: i < 3 ? NAVY : 'FFFFFF', lineSpacingMultiple: 1 });
  T(s, d[1], { x: x + 0.08, y: 2.8, w: w - 0.2, h: 0.65, fontSize: 11, bold: true, color: NAVY, lineSpacingMultiple: 1.3 });
  T(s, d[2], { x: x + 0.08, y: 3.5, w: w - 0.2, h: 1.6, fontSize: 10.5, color: SUB, lineSpacingMultiple: 1.45 });
});
P(s, '高い商品は1つの情報だけでは買われないため、購入までの流れに合わせて媒体を組み合わせた。ターゲットは平日の夜に家にいる時間が長いため、最初の接点はスマートフォンの縦動画にする。置けるかどうかの不安は、公式サイトと売場の両方で確かめられるようにする。', 5.2, 1.2);
foot(s, null, null);

// 12 売場
s = slide('06_ツールと媒体');
head(s, '売場では、置けるかの不安に答える');
table(s, [['売場で使うツール', '内容'],
  ['展示台', '洗濯機置き場を実物大で再現し、BD-CX100Pを置く'],
  ['POP', '動画と同じコピーと、本体幅60cm・奥行64.5cmを入れる'],
  ['メジャーつきチラシ', '家の洗濯機置き場を測れる紙メジャーをつけて持ち帰れるようにする'],
  ['店員さん向けシート', 'よく聞かれる質問への答えを1枚にまとめる']],
  { label: true, table: { y: 1.95, colW: [2.6, 7.59], rowH: 0.58 } });
P(s, '店員さん向けシートでは、「うちの洗濯機置き場に置けるか」「電気代はどのくらいか」「乾燥にどのくらい時間がかかるか」「お手入れは何をすればよいか」に答えられるようにする。答えは日立の公式の仕様と設置条件をもとに作り、多くのメーカーを担当する店員さんでも専門用語なしで説明できるようにする。', 5.0, 1.3);
P(s, '縦動画をメインにしたのは、ターゲットが情報を得る場所がSNSであり、置けるかどうかは家で洗濯機置き場を見ながら考えるものだからである。', 6.3, 0.75);

// 13 コピー
s = slide('07_キャッチコピー');
s.addImage({ path: IMG('photo_copy.jpg'), x: 6.3, y: 1.35, w: 4.9, h: 3.26 });
T(s, '写真：BD-CX100P の設置イメージ（日立 ニュースリリース、2026年4月15日）', { x: 6.3, y: 4.68, w: 4.9, h: 0.3, fontSize: 9, color: MUT, lineSpacingMultiple: 1 });
T(s, curLabel, { x: X, y: 0.45, w: 5.5, h: 0.55, fontSize: 22, color: INK, charSpacing: 1, lineSpacingMultiple: 1, valign: 'middle' });
T(s, '模様替えしたら、\nタオルが\nふんわりした。', { x: X, y: 1.35, w: 5.6, h: 3.1, fontFace: FS, fontSize: 32, bold: true, color: INK, lineSpacingMultiple: 1.35, charSpacing: 1 });
T(s, [B('サブコピー', INK), { text: '継ぎ目の少ない形と、マットな質感。さまざまな部屋に、家具のようになじむ。中は、直径535mmの大きなドラムと、天日干しよりふんわり、シワを抑えて乾かす「風アイロン」。奥行64.5cmで、洗濯10kg・乾燥5.5kg。日立「ビッグドラム」BD-CX100P。', options: { breakLine: true } },
  B('動画の最後に出す言葉', INK), { text: 'うちの洗濯機置き場、測ってみよう。' }], { x: X, y: 4.6, w: 5.4, h: 1.6, fontSize: 11, lineSpacingMultiple: 1.55 });
T(s, '商品の名前も機能も言わず、置いたあとに起きることだけを書いた。「模様替え」で家具のように部屋を変える見た目を、「タオルがふんわり」で乾燥の仕上がりを、遠回しに伝える。最後に「測ってみよう」と次の行動を示し、公式サイトの寸法チェックにつなげる。', { x: X, y: 6.25, w: 5.4, h: 1.3, fontSize: 10.5, color: SUB, lineSpacingMultiple: 1.5 });

// 14 5基準
s = slide('07_キャッチコピー');
head(s, '5つの基準で、コピーを確かめた');
table(s, [['基準', '確認したこと'],
  ['ひきつける', '模様替えとタオルという、ふつうはつながらない2つをつなげて「なぜ？」と思わせ、目を止める。'],
  ['読める', '1文・18文字。言葉を減らし、デザインと同じくシンプルにした。'],
  ['わかる', 'コピーではあえて答えを言わない。答え（洗濯乾燥機）は、サブコピーと写真ですぐに示す。'],
  ['説得する', '「模様替え」は日立の新デザイン、「ふんわり」は風アイロンの比較（天日干しよりふんわり）で裏づける。'],
  ['探せる', '人によって最初に見せるページを分ける（17ページ）。']],
  { label: true, table: { y: 1.95, colW: [1.9, 8.29], rowH: 0.62 } });
P(s, '前の案は「干す時間が、なくなる。ドラム式なのに、このサイズ。」だった。機能とサイズは伝わるが、置いたときの部屋の姿やデザインの良さが伝わらない。そこで商品を直接説明せず、置いたあとの変化（模様替え・ふんわりしたタオル）だけで見た目と乾燥を1文にした。「ふんわり」は、日立が風アイロンの仕上がりを「天日干しよりふんわり」と示していることにもとづく。', 5.85, 1.1);

// 15 絵コンテ
s = slide('07_キャッチコピー');
head(s, '動画は15秒で、なじむ部屋から朝の服まで');
const sb = [['0〜3秒', '模様替え、\nしました。', '木の家具と観葉植物の並ぶ部屋。よく見ると、その1つが洗濯機'],
  ['3〜7秒', '中は、\nビッグドラム。', '扉を開け、大きなドラムに2人分の洗濯物を入れる'],
  ['7〜11秒', '夜に回して、', 'ボタンを押して寝室へ。静かな夜の部屋（乾燥時39dB）'],
  ['11〜15秒', '模様替え\nしたら、\nタオルが\nふんわりした。', '朝、ふんわり乾いたタオルとシャツを取り出す']];
sb.forEach((d, i) => {
  const cx = X + i * 2.6, fw = 1.5, fh = 2.67, fx = cx + (2.45 - fw) / 2;
  RR(s, fx, 1.95, fw, fh, i === 3 ? INK : CARD, 0.12);
  T(s, d[1], { x: fx + 0.08, y: 1.95, w: fw - 0.16, h: fh, fontFace: FS, fontSize: 12, bold: true, color: 'FFFFFF', align: 'center', valign: 'middle', lineSpacingMultiple: 1.35 });
  T(s, d[0], { x: cx, y: 4.75, w: 2.45, h: 0.35, fontSize: 11, bold: true, color: BLUE, align: 'center' });
  T(s, d[2], { x: cx + 0.05, y: 5.1, w: 2.35, h: 0.9, fontSize: 10.5, color: SUB, align: 'center', lineSpacingMultiple: 1.4 });
});
P(s, '縦長の枠はスマートフォンの画面で、中の文字は画面に出す言葉。売場のPOPには0〜3秒の「部屋になじむ」場面の写真を使い、動画を見た人が売場で気づけるようにする。', 6.15, 0.8);

// 16 探せる
s = slide('07_キャッチコピー');
head(s, '悩みごとに、入口のページを分ける');
table(s, [['見込み客の気持ち', '最初に見せるページ'],
  ['置けるかどうか不安', '洗濯機置き場の寸法を入れて確かめるページ'],
  ['電気代が気になる', '洗濯〜乾燥の消費電力量（約1,590Wh）と、使い方の目安のページ'],
  ['お手入れが面倒そう', '乾燥フィルターのない「らくメンテ」の説明ページ'],
  ['夜に回したい', '低騒音コース（乾燥時39dB）の説明ページ'],
  ['他の機種と比べたい', '同じ大きさの機種との違い（容量・奥行）のページ']],
  { label: true, table: { y: 1.95, colW: [2.9, 7.29], rowH: 0.58 } });
P(s, '検索で入ってくる人には、「ドラム式 狭い」「ドラム式 置けない」「ドラム式 夜 静か」などの言葉に合わせて上のページを用意する。AIの検索にも読み取られやすいよう、数字と条件を文章で書いておく。', 5.75, 1.0);
foot(s, null, '日立 ニュースリリース（2026年4月15日）の仕様表');

// 17 効果
s = slide('08_効果の確かめ方');
head(s, '効果は、4つの数字で確かめる');
table(s, [['確かめること', '見る数字', '次の改善'],
  ['動画が見られたか', '動画の視聴完了率と保存数', '最初の3秒の場面と言葉を差しかえる'],
  ['置けるドラム式が知られたか', '視聴後アンケートでの認知度', '「なじむ」部屋の見せ方を変える'],
  ['置けるかを確かめたか', '公式サイトの寸法チェックの利用数', '入口のページと案内の場所を直す'],
  ['使った人が広めたか', '「#干さない夜」の投稿数', '投稿された使い方を次の動画に使う']],
  { label: true, table: { y: 1.95, colW: [3.0, 3.5, 3.69], rowH: 0.62 } });
P(s, '認知度は公開された調査が見つからなかったため、この企画で自分たちで測る。4つの数字は、12ページの「知る・確かめる・広める」の段階に対応している。', 5.3, 1.0);

// 18 出典
s = slide('09_出所');
head(s, '出所は、次の10件である');
const list = [
  '日立グローバルライフソリューションズ ニュースリリース「コンパクトサイズのドラム式洗濯乾燥機『ビッグドラム』を発売」（2026年4月15日）　hitachi.com/ja-jp/press/articles/2026/04/0415a/',
  '内閣府「消費動向調査」令和8年3月実施分 本文 第3表（主要耐久消費財の普及率）　esri.cao.go.jp/jp/stat/shouhi/honbun202603.pdf',
  '電波新聞デジタル「白物家電、25年度出荷額2.6兆円」（2026年4月20日、日本電機工業会の発表）　dempa-digital.com/?p=713559',
  '電波新聞デジタル「洗濯機 ドラム式の需要が高まる」（2025年7月8日、パナソニックの調査を引用）　dempa-digital.com/?p=673848',
  'NEXER・テイユー ドラム式洗濯機の利用者調査（2026年7月2日発表、100人）　prtimes.jp/main/html/rd/p/000002861.000044800.html',
  'パナソニック ドラム式の乾燥に関する調査（2026年8月20日発表、利用者800人）　panasonic.jp/topics/2026/08/000001231.html',
  '労働政策研究・研修機構「専業主婦世帯と共働き世帯」（総務省「労働力調査（詳細集計）」）　jil.go.jp/kokunai/statistics/timeseries/html/g0212.html',
  'シャープ ES-8L2 仕様ページ　jp.sharp/sentaku/products/es8l2/spec/',
  'パナソニック NA-SX80PCL 商品ページ　panasonic.jp/wash/products/NA-SX80PCL.html',
  '価格.com BD-CX100P・ES-8L2・NA-SX80PCL の最安価格と発売日（2026年12月7日閲覧）　kakaku.com',
];
T(s, list.map((t, i) => ({ text: `${i + 1}．${t}`, options: { breakLine: i < list.length - 1 } })), { x: X, y: 1.95, w: W, h: 5.0, fontSize: 10.5, lineSpacingMultiple: 1.5 });
foot(s, '価格と仕様は各ページの掲載時点のもの。閲覧日は2026年12月7日。', null);

pres.writeFile({ fileName: process.argv[2] }).then(f => console.log('wrote', f));
