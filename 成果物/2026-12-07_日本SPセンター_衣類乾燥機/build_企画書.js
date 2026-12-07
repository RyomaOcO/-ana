// v13: 見出し＝游ゴシック（太字）、本文＝游ゴシック Light。
// v12: ベージュの紙の質感・茶色の文字・ミントの差し色（Canva「ベージュ ビジネス 新商品プロモーション 企画書」を参考）
const pptxgen = require('pptxgenjs');
const path = require('path');
const pres = new pptxgen();
pres.defineLayout({ name: 'A4L', width: 11.69, height: 8.27 });
pres.layout = 'A4L';
const F = '游ゴシック Light', FS = '游ゴシック', FB = '游ゴシック';
pres.theme = { headFontFace: FS, bodyFontFace: F };
pres.title = '日立 衣類乾燥機 DE-N60HV 販促企画書';

// 色：茶色の濃淡＋ミント
const NAVY = '6B4E33', BLUE = '8A5A2B', LBLUE = 'C2EDDB', MINT = 'C2EDDB', PALE = 'F7F2EA', GBG = 'E8DFD2';
const TXT = '3E3328', SUB = TXT, MUT = '6E5E50', BOR = 'CDBEAA', MID = 'D6CABB', INK = '4A2E14', CARD = '745F4A';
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
// 章の名前（① 市場 など）と、そのページで一番言いたいこと
function head(s, text) {
  T(s, curLabel, { x: X, y: 0.42, w: W, h: 0.4, fontSize: 15, color: MUT, charSpacing: 1, lineSpacingMultiple: 1, valign: 'middle' });
  T(s, text, { x: X, y: 0.88, w: W, h: 0.75, fontFace: FS, fontSize: 26, bold: true, color: INK, charSpacing: 1, lineSpacingMultiple: 1.1, valign: 'middle' });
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
const B = (t, c) => ({ text: t, options: { bold: true, fontFace: FB, color: c || INK } });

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
RR(s, 4.6, 1.15, 6.6, 4.89, PALE, 0.12);
s.addImage({ path: IMG('dry_model.png'), x: 6.15, y: 1.6, w: 3.5, h: 3.55 });
T(s, '写真：DE-N60HV（日立 商品ページ）', { x: 4.6, y: 6.12, w: 6.6, h: 0.3, fontSize: 9, color: MUT, lineSpacingMultiple: 1 });
T(s, '衣類乾燥機\n販促企画書', { x: X, y: 2.6, w: 3.6, h: 1.9, fontFace: FS, fontSize: 34, bold: true, color: INK, lineSpacingMultiple: 1.3, charSpacing: 1 });
s.addShape(pres.shapes.LINE, { x: X, y: 5.35, w: 3.2, h: 0, line: { color: CARD, width: 1, dashType: 'sysDot' } });
T(s, '商品：日立 衣類乾燥機 DE-N60HV\n内容：マーケティング＆コピー企画', { x: X, y: 5.5, w: 3.6, h: 0.8, fontSize: 11, color: SUB, lineSpacingMultiple: 1.6 });

// 2 目次
s = slide('');
T(s, '目次', { x: X, y: 3.6, w: 2.4, h: 0.8, fontFace: FS, fontSize: 30, bold: true, color: INK, valign: 'middle' });
s.addShape(pres.shapes.LINE, { x: 3.55, y: 1.0, w: 0, h: 6.2, line: { color: CARD, width: 1, dashType: 'sysDot' } });
const toc = [['① 企画概要', '3'], ['② 商品', '4〜5'], ['③ 市場', '6〜7'], ['④ 競合', '8'], ['⑤ ターゲット', '9〜11'], ['⑥ ツールと媒体', '12〜13'], ['⑦ キャッチコピー', '14〜15'], ['⑧ 出所', '16']];
toc.forEach((t, i) => {
  T(s, t[0], { x: 4.1, y: 1.45 + i * 0.6, w: 4.5, h: 0.45, fontSize: 15, color: INK, valign: 'middle', lineSpacingMultiple: 1 });
  T(s, t[1], { x: 8.7, y: 1.45 + i * 0.6, w: 1.5, h: 0.45, fontSize: 12, color: MUT, valign: 'middle', align: 'right', lineSpacingMultiple: 1 });
});

// 3 企画概要
s = slide('① 企画概要');
head(s, '今の洗濯機の上で、干す手間をなくす');
table(s, [['項目', '企画の内容', 'ページ'],
  ['商品', '日立 衣類乾燥機 DE-N60HV。乾燥容量6kg、ヒーターと風の2way乾燥', '4〜5'],
  ['市場', '衣類乾燥機の出荷は2012年から2023年で約1.9倍。洗濯乾燥機の普及率は40.8%', '6〜7'],
  ['競合', '同じ6kgの3機種の中で、熱を使わない「風乾燥」も選べる', '8'],
  ['ターゲット', '縦型洗濯機を使う、共働きの2人暮らし', '9〜11'],
  ['ツールと媒体', '縦動画で知ってもらい、売場で洗濯機の上に置いた姿を見せる', '12〜13'],
  ['キャッチコピー', '洗濯機の上が、ベランダになる。', '14〜15']],
  { label: true, table: { y: 1.95, colW: [2.1, 7.0, 1.1], rowH: 0.56 } });
foot(s, '数字と事実には各ページの下に出所を書き、一覧を16ページにまとめた。元の資料を確認できなかった数字や、調べても見つからなかった内容は、そのことを書いている。', null);

// 4 商品
s = slide('② 商品');
head(s, '洗濯機の上に置ける、6kgの乾燥機');
[['6', 'kg', '乾燥容量（毛布は3kgまで）'], ['516', 'mm', '奥行。高さは670mm'], ['200', '分', '6kgを標準コースで乾かす時間（約）'], ['2', 'way', 'ヒーター乾燥と風乾燥を選べる']]
  .forEach((d, i) => { const x = X + (i % 2) * 2.25, y = 1.95 + Math.floor(i / 2) * 1.75; RR(s, x, y, 2.1, 1.6, PALE, 0.08); stat(s, x + 0.2, y + 0.1, 1.8, d[0], d[1], d[2]); });
table(s, [['項目', '内容'],
  ['商品', '日立 衣類乾燥機 DE-N60HV'],
  ['発売', '2022年10月（オープン価格）'],
  ['外形寸法', '幅630×奥行516×高さ670mm'],
  ['乾燥方式', '除湿形。ヒーターと風の2way'],
  ['設置', '洗濯機の上、床置き、壁掛け'],
  ['価格の目安', '59,800円（価格.com最安）']],
  { boldFirstCol: true, table: { x: 5.55, y: 1.95, w: 5.39, colW: [1.35, 4.04], rowH: 0.5 } });
P(s, '選んだ理由は2つある。1つ目は、価格.comの衣類乾燥機の売れ筋で2位（243製品中）と、よく選ばれている定番の機種であること。2つ目は、ドラム式洗濯乾燥機（BD-CX100P、187,250円）の約3分の1の価格で、干す手間をなくせることである。', 5.75, 1.0);
foot(s, '洗濯機の上に置くには別売りのスタンドを使う。価格・売れ筋順位・発売時期は2026年12月7日の価格.comの表示。約3分の1は59,800÷187,250で計算した。', '日立 DE-N60HV 商品ページ・取扱説明書／価格.com');

// 5 良さ
s = slide('② 商品');
head(s, '良さは「場所をとらない」と「干さずに乾く」');
table(s, [['商品の特長', '使う人にとっての良さ'],
  ['洗濯機の背面に取り付ける専用スタンドで、上に置ける', '床を使わずに置け、今の洗濯機を買い替えなくてよい'],
  ['洗濯機で脱水した6kgの衣類を乾かす', '干す・取り込む手間がなくなり、天気も気にしなくてよい'],
  ['ヒーターを使わない「風乾燥」と「低温乾燥」のコース', '縮みやすい靴下や、熱に弱いキャミソールも乾かせる'],
  ['取り出すまで約5分ごとに送風する「ふんわりガード」', '朝まで取り出せなくても、シワを防いでふんわり保つ（2時間）'],
  ['「除菌（75℃）」コース', '衣類を約75℃に保ち、付いた菌を99%減らす'],
  ['掃除機で吸い取れるフィルター、待機時消費電力ゼロ', 'お手入れが簡単で、使わないときに電気を使わない']],
  { boldFirstCol: true, highlightCol: 1, table: { y: 1.95, colW: [4.6, 5.59], rowH: 0.52 } });
P(s, 'コピーでは、上の2行を組み合わせて伝える。置き場所は、洗濯機の上という使われていない空間を使うこと。機能は、洗濯で面倒なことの1位「干す・取り込む」（7ページ）をなくすこと。', 5.85, 0.95);
foot(s, '風乾燥は化繊混紡1kg以下、低温乾燥は4kg以下。除菌は北里環境科学センターの試験（洗濯物に付着させた菌の減少率）。', '日立 DE-N60HV 商品ページ・取扱説明書');

// 6 市場
s = slide('③ 市場');
head(s, '衣類乾燥機の出荷は、11年で約1.9倍');
s.addChart(pres.charts.BAR, [{ name: '出荷台数', labels: ['2012年', '2023年'], values: [135, 255] }], {
  x: X - 0.1, y: 1.95, w: 4.9, h: 3.1, barDir: 'col', chartColors: [MID, NAVY], barGapWidthPct: 80,
  showValue: true, dataLabelPosition: 'outEnd', dataLabelFontSize: 12, dataLabelColor: TXT, dataLabelFontFace: F, dataLabelFormatCode: '0"万台"',
  catAxisLabelFontSize: 11, catAxisLabelColor: TXT, catAxisLabelFontFace: F, valAxisHidden: true, valGridLine: { style: 'none' }, catGridLine: { style: 'none' },
  valAxisMinVal: 0, valAxisMaxVal: 300, showLegend: false, showTitle: true, title: '衣類乾燥機の出荷台数', titleFontSize: 11, titleColor: SUB, titleFontFace: F });
RR(s, 5.75, 1.95, 2.5, 1.55, PALE, 0.08); stat(s, 5.95, 2.0, 2.2, '135', '万台', '電気式（2023年、2012年の120%）');
RR(s, 8.44, 1.95, 2.5, 1.55, PALE, 0.08); stat(s, 8.64, 2.0, 2.2, '120', '万台', 'ガス式（2023年、2012年の545%）');
T(s, '伸びの中心はガス式だが、ガス式は設置にガスの接続と排湿の準備が必要になる。電気式はコンセントがあれば使える。', { x: 5.75, y: 3.7, w: 5.19, h: 1.3, color: SUB });
P(s, '一方で、洗濯乾燥機（乾燥機能のついた洗濯機）の普及率は40.8%で、半分以上の世帯の洗濯機には乾燥機能がない。乾燥機を足す余地のある世帯は多い。', 5.35, 0.95);
foot(s, '出荷台数はBCN+Rの記事の数字をそのまま引用した。集計の範囲と元の統計は、記事には書かれていない。普及率は二人以上の世帯（2026年3月末）。',
  'BCN+R（2026年10月1日）／内閣府「消費動向調査」令和8年3月実施分 第3表／リンナイ 乾太くん 設置時の注意点');

// 7 不満
s = slide('③ 市場');
head(s, '洗濯で面倒なことの1位は「干す」');
s.addChart(pres.charts.BAR, [{ name: '割合', labels: ['干す・取り込むが面倒', '天気が気になる', '部屋干しは邪魔'], values: [63, 46, 31] }], {
  x: X - 0.1, y: 1.9, w: 5.5, h: 2.6, barDir: 'bar', catAxisOrientation: 'maxMin', chartColors: [NAVY, MID, MID], barGapWidthPct: 55,
  showValue: true, dataLabelPosition: 'outEnd', dataLabelFontSize: 12, dataLabelColor: TXT, dataLabelFontFace: F, dataLabelFormatCode: '0"%"',
  catAxisLabelFontSize: 11, catAxisLabelColor: TXT, catAxisLabelFontFace: F, catAxisLineShow: false, valAxisHidden: true,
  valGridLine: { style: 'none' }, catGridLine: { style: 'none' }, valAxisMinVal: 0, valAxisMaxVal: 80, showLegend: false });
T(s, [B('ドラム式を買わない理由'), { text: '同じ調査では、価格が理由に挙がっている。ドラム式洗濯乾燥機は20万円近くするが、DE-N60HVは約6万円で、今の洗濯機に乾燥を足せる。' }],
  { x: 6.6, y: 1.95, w: 4.34, h: 2.6, color: TXT, lineSpacingMultiple: 1.5 });
RR(s, X, 5.0, W, 1.6, PALE, 0.08);
T(s, [B('認知度について'), { text: '「洗濯機の上に乾燥機を置ける」ことがどれくらい知られているかを測った公開の調査は、見つからなかった。そこでこの企画では、動画の視聴後アンケートで「洗濯機の上に置ける乾燥機があると知っていたか」を聞き、認知度を測る。' }],
  { x: X + 0.25, y: 5.13, w: W - 0.5, h: 1.4, lineSpacingMultiple: 1.5 });
foot(s, '割合はパナソニックの調査（2025年2月、640人）。電波新聞の記事から引用し、元の資料は見つからなかった。価格は2026年12月7日の価格.com。',
  '電波新聞デジタル（2025年7月8日）／価格.com');

// 8 競合
s = slide('④ 競合');
head(s, '同じ6kgで、熱を使わない乾燥も選べる');
table(s, [['項目', '日立 DE-N60HV', 'パナソニック NH-D603', 'リンナイ 乾太くん RDT-63'],
  ['方式', '電気（ヒーター＋風）', '電気（ヒーター）', 'ガス'],
  ['幅×奥行×高さ', '630×516×670mm', '634×499×680mm', '653×594×671mm'],
  ['6kgの乾燥時間', '約200分', '公式ページで確認できず', '約1時間'],
  ['熱を使わない乾燥', '風乾燥コースあり', '仕様のコースになし', '公式ページで確認できず'],
  ['価格', '59,800円', '51,700円', '211,200円（希望小売）']],
  { boldFirstCol: true, highlightCol: 1, table: { y: 1.95, colW: [2.0, 2.75, 2.65, 2.79], rowH: 0.52 } });
RR(s, X, 5.35, 4.97, 1.4, PALE, 0.08);
T(s, [B('強いところ'), { text: 'ヒーターと風を選べるので、熱に弱い服も乾かせる。ガス式の約3分の1以下の価格で、工事なしで置ける。' }], { x: X + 0.2, y: 5.45, w: 4.57, h: 1.25, lineSpacingMultiple: 1.45 });
RR(s, X + 5.22, 5.35, 4.97, 1.4, GBG, 0.08);
T(s, [B('弱いところ'), { text: 'ガス式より乾燥に時間がかかる。価格はパナソニックより8,100円高い。夜に回して朝に取り出す使い方で、時間の差を目立たなくする。' }], { x: X + 5.42, y: 5.45, w: 4.57, h: 1.25, lineSpacingMultiple: 1.45 });
foot(s, '価格は日立とパナソニックが2026年12月7日の価格.com最安、リンナイはメーカーの希望小売価格（税込）。乾太くんの時間は公式の「6kgの衣類を1時間で乾燥」による。',
  '日立 DE-N60HV 取扱説明書／パナソニック NH-D603 仕様ページ／リンナイ 乾太くん デラックスタイプ ラインアップ・特長／価格.com');

// 9 仮説の修正
s = slide('⑤ ターゲット');
head(s, '調べた結果で、最初の仮説を直した');
RR(s, X, 1.95, 4.45, 3.2, GBG, 0.08);
T(s, '最初の仮説', { x: X + 0.3, y: 2.12, w: 3.85, h: 0.4, fontSize: 14, bold: true, color: INK });
T(s, [B('ターゲット'), { text: '洗濯物の多い、子育て家族。', options: { breakLine: true } }, { text: ' ', options: { fontSize: 6, breakLine: true } },
  B('伝えること'), { text: '6kgの大容量で、まとめて速く乾かせること。' }], { x: X + 0.3, y: 2.65, w: 3.85, h: 2.3, color: SUB });
s.addShape(pres.shapes.CHEVRON, { x: 5.42, y: 3.15, w: 0.6, h: 0.8, fill: { color: LBLUE }, line: { color: LBLUE, width: 0 } });
RR(s, 6.49, 1.95, 4.45, 3.2, NAVY, 0.08);
T(s, '修正後', { x: 6.79, y: 2.12, w: 3.85, h: 0.4, fontSize: 14, bold: true, color: 'FFFFFF' });
T(s, [B('ターゲット', 'FFFFFF'), { text: '縦型洗濯機を使う、共働きの2人暮らし（20〜30代）。', options: { breakLine: true } }, { text: ' ', options: { fontSize: 6, breakLine: true } },
  B('伝えること', 'FFFFFF'), { text: '今の洗濯機はそのままに、上の空間で干す手間をなくせること。' }], { x: 6.79, y: 2.65, w: 3.85, h: 2.3, color: 'FFFFFF' });
P(s, '直した理由は2つある。1つ目は、速さではガス式にかなわない（約200分と約1時間）ため、速さを売りにすると比べられて負けること。2つ目は、共働き世帯が1,333万世帯と専業主婦世帯（476万世帯）の約2.8倍あり、「干す・取り込むが面倒」（63%）という不満が大きい一方、ドラム式は価格で見送られていることである。', 5.4, 1.45);
foot(s, '約2.8倍は1,333万÷476万で計算した（2025年）。', '日立 DE-N60HV 取扱説明書／リンナイ 乾太くん 特長／労働政策研究・研修機構「専業主婦世帯と共働き世帯」（総務省「労働力調査（詳細集計）」）／電波新聞デジタル（2025年7月8日）');

// 10 ターゲット
s = slide('⑤ ターゲット');
head(s, 'ターゲットは、縦型洗濯機の共働き2人');
table(s, [['項目', 'ターゲットの姿'],
  ['暮らし', '共働きの夫婦またはカップルの2人暮らし（20〜30代）'],
  ['住まい', '賃貸マンションなど、ガスの工事や大きな買い替えがしにくい'],
  ['平日', '2人とも帰りが遅く、洗濯は夜か休日にまとめている'],
  ['今の洗濯', '縦型洗濯機で洗い、部屋干しか、休日にベランダで干している'],
  ['情報を得る場所', 'Instagram、TikTok、YouTube、価格比較サイト、家電量販店']],
  { label: true, table: { y: 1.95, colW: [2.3, 7.89], rowH: 0.58 } });
P(s, 'この姿は6〜9ページの事実をもとにした仮説である。共働き世帯の数（1,333万世帯）は事実だが、そのうち縦型洗濯機を使う賃貸の2人暮らしが何世帯あるかの公開データは見つからなかった。', 5.65, 1.1);
foot(s, null, '労働政策研究・研修機構「専業主婦世帯と共働き世帯」');

// 11 価値と場面
s = slide('⑤ ターゲット');
head(s, '伝える価値は1文、見せる場面は1つ');
BOX(s, X, 1.95, W, 1.65);
T(s, '商品の価値', { x: X + 0.35, y: 2.1, w: 3, h: 0.35, fontSize: 11, bold: true, color: INK });
T(s, '今の洗濯機はそのままに、上に置くだけで干す手間をなくせる衣類乾燥機。', { x: X + 0.35, y: 2.5, w: W - 0.7, h: 0.95, fontFace: FS, fontSize: 18, bold: true, color: INK, lineSpacingMultiple: 1.4 });
BOX(s, X, 3.8, W, 1.65);
T(s, '良さを感じる場面', { x: X + 0.35, y: 3.95, w: 3, h: 0.35, fontSize: 11, bold: true, color: INK });
T(s, '夜、洗い終わった服を、すぐ上の乾燥機へ移して寝る。朝には、ふんわり乾いている。', { x: X + 0.35, y: 4.35, w: W - 0.7, h: 0.95, fontFace: FS, fontSize: 18, bold: true, color: INK, lineSpacingMultiple: 1.4 });
P(s, '人を動かすには価値を伝えるだけでなく、場面を見せる必要があるため、価値を1文にし、それを感じる場面を決めた。この2つを、コピーと動画、売場のPOPに共通して使う。夜に回して朝に取り出す使い方は、6kgで約200分という乾燥時間と、取り出すまでシワを防ぐ「ふんわりガード」で裏づけられる。', 5.7, 1.1, { color: TXT });
foot(s, null, '日立 DE-N60HV 商品ページ・取扱説明書');

// 12 媒体
s = slide('⑥ ツールと媒体');
head(s, 'SNSで知り、売場で上に置いた姿を見る');
const st = [['知る', 'Instagram・TikTok（メイン）', '洗濯機の上の乾燥機から、朝に服を取り出す様子を15秒の縦動画で見せる'],
  ['確かめる', '日立の公式サイト', '今の洗濯機に合うスタンドがわかるページ'],
  ['比べる', '価格比較サイト', '電気代、乾燥時間、ガス式との違いを質問と答えで示す'],
  ['実物を見る', '家電量販店', '縦型洗濯機の上に載せた展示にPOPをつける'],
  ['買う', '店頭・ネット', 'スタンドと乾燥機をまとめて注文できる'],
  ['広める', 'Instagram・X', '置いた様子を「#洗濯機の上」で投稿してもらう']];
const ramp = ['DDF3E9', 'C2EDDB', 'D6CABB', 'B49E86', '8E7660', CARD];
st.forEach((d, i) => {
  const w = 1.72, x = X + i * (w - 0.034);
  s.addShape(pres.shapes.CHEVRON, { x, y: 1.95, w, h: 0.62, fill: { color: ramp[i] }, line: { color: 'FFFFFF', width: 1.5 } });
  T(s, d[0], { x: x + 0.2, y: 1.95, w: w - 0.4, h: 0.62, fontSize: 12, bold: true, align: 'center', valign: 'middle', color: i < 3 ? INK : 'FFFFFF', lineSpacingMultiple: 1 });
  T(s, d[1], { x: x + 0.08, y: 2.8, w: w - 0.2, h: 0.65, fontSize: 11.5, bold: true, color: INK, lineSpacingMultiple: 1.3 });
  T(s, d[2], { x: x + 0.08, y: 3.5, w: w - 0.2, h: 1.7, fontSize: 11, color: SUB, lineSpacingMultiple: 1.45 });
});
P(s, '購入までの流れに合わせて媒体を組み合わせた。ターゲットは平日の夜に家にいる時間が長いため、最初の接点はスマートフォンの縦動画にする。「洗濯機の上に置ける」ことは言葉より見たほうが伝わるため、動画と売場の両方で置いた姿を見せる。', 5.35, 1.2);
foot(s, null, null);

// 13 売場
s = slide('⑥ ツールと媒体');
head(s, '売場では、置いた姿を実物で見せる');
table(s, [['売場で使うツール', '内容'],
  ['展示台', '縦型洗濯機の上に、専用スタンドでDE-N60HVを載せて置く'],
  ['POP', '動画と同じコピーと、6kg・約200分・風乾燥を入れる'],
  ['スタンドの選び方シート', '洗濯機の背面に付けるもの、床に置くもの、壁掛けの違いを1枚にする'],
  ['店員さん向けシート', 'よく聞かれる質問への答えを1枚にまとめる']],
  { label: true, table: { y: 1.95, colW: [2.8, 7.39], rowH: 0.6 } });
P(s, '店員さん向けシートでは、「うちの洗濯機の上に置けるか」「電気代はどのくらいか」「ガス式と何が違うか」「お手入れは何をすればよいか」に答えられるようにする。答えは日立の公式の仕様と設置条件をもとに作り、多くのメーカーを担当する店員さんでも専門用語なしで説明できるようにする。', 5.25, 1.5);

// 14 コピー
s = slide('⑦ キャッチコピー');
RR(s, 6.3, 1.35, 4.64, 3.26, PALE, 0.1);
s.addImage({ path: IMG('dry_model.png'), x: 7.45, y: 1.55, w: 2.85, h: 2.89 });
T(s, '写真：DE-N60HV（日立 商品ページ）', { x: 6.3, y: 4.68, w: 4.64, h: 0.3, fontSize: 9, color: MUT, lineSpacingMultiple: 1 });
T(s, curLabel, { x: X, y: 0.42, w: 5.5, h: 0.4, fontSize: 15, color: MUT, charSpacing: 1, lineSpacingMultiple: 1, valign: 'middle' });
T(s, '洗濯機の上が、\nベランダになる。', { x: X, y: 1.35, w: 5.6, h: 2.6, fontFace: FS, fontSize: 34, bold: true, color: INK, lineSpacingMultiple: 1.35, charSpacing: 1 });
T(s, [B('サブコピー', INK), { text: '今の洗濯機は、そのまま。専用スタンドで上に置く、日立の衣類乾燥機。ふだんの服はヒーターで、熱に弱い服は風で乾かす。取り出すまで送風してシワを防ぐ「ふんわりガード」つき。DE-N60HV。', options: { breakLine: true } },
  B('動画の最後に出す言葉', INK), { text: 'うちの洗濯機の上、測ってみよう。' }], { x: X, y: 4.2, w: 5.4, h: 1.9, fontSize: 12, lineSpacingMultiple: 1.55 });

// 15 コピーの理由
s = slide('⑦ キャッチコピー');
head(s, 'このコピーにした理由');
table(s, [['言葉', '伝えること', '裏づけ'],
  ['洗濯機の上', '置き場所。今の洗濯機の上の、使われていない空間に置ける', '洗濯機の背面に取り付ける専用スタンド（DES-P32）がある'],
  ['ベランダになる', '干す場所の代わり。干す・取り込む手間がなくなる', '6kgを約200分で乾かす。洗濯で面倒なことの1位は「干す・取り込む」（63%）']],
  { boldFirstCol: true, table: { y: 1.95, colW: [2.0, 4.0, 4.19], rowH: [0.45, 0.8, 0.8] } });
T(s, [B('ターゲットの言葉から選んだ'), { text: 'ターゲットは、縦型洗濯機で洗い、部屋干しか休日にベランダで干している（10ページ）。「ベランダ」は、その人がふだんの洗濯で使っている場所の名前なので、自分のことだと気づいてもらえる。', options: { breakLine: true } },
  { text: ' ', options: { fontSize: 6, breakLine: true } },
  B('速さは言わなかった'), { text: '乾燥の速さでは、ガス式の乾太くん（約1時間）にかなわない（8ページ）。速さを言うと比べられて負けるため、時間ではなく「場所が変わる」ことを伝えた。', options: { breakLine: true } },
  { text: ' ', options: { fontSize: 6, breakLine: true } },
  B('答えはあえて言わない'), { text: '商品の名前も機能も言わず、「洗濯機の上が、なぜベランダに？」と思わせて目を止める。答え（洗濯機の上に置ける乾燥機）は、サブコピーと写真ですぐに示す。最後に「うちの洗濯機の上、測ってみよう」と次の行動を示し、スタンドの選び方につなげる。' }],
  { x: X, y: 4.35, w: W, h: 2.5, lineSpacingMultiple: 1.5 });
foot(s, null, '日立 DE-N60HV 取扱説明書（別売り部品、乾燥時間の目安）／リンナイ 乾太くん 特長／電波新聞デジタル（2025年7月8日）');

// 15 出所
s = slide('⑧ 出所');
head(s, '出所は、次の10件である');
const list = [
  '日立 衣類乾燥機 DE-N60HV 商品ページ　kadenova.global/ja-jp/hitachi/wash/lineup/de-n60hv/',
  '日立 衣類乾燥機 DE-N60HV・DE-N50HV 取扱説明書（仕様、乾燥時間の目安、別売り部品）　kadenfan.hitachi.co.jp/support/wash/item/docs/de-n60hv_a1.pdf',
  'パナソニック 衣類乾燥機 NH-D603 仕様ページ　panasonic.jp/wash/p-db/NH-D603_spec.html',
  'リンナイ ガス衣類乾燥機 乾太くん デラックスタイプ ラインアップ・特長・設置時の注意点　rinnai.jp/products/laundry_dryer/',
  'BCN+R「乾燥時間を約45％短縮したパナソニックの屋外排気式電気衣類乾燥機『ソレイル』」（2026年10月1日）　bcnretail.com/news/detail/20261001_665104.html',
  '内閣府「消費動向調査」令和8年3月実施分 本文 第3表（主要耐久消費財の普及率）　esri.cao.go.jp/jp/stat/shouhi/honbun202603.pdf',
  '電波新聞デジタル「洗濯機 ドラム式の需要が高まる」（2025年7月8日、パナソニックの調査を引用）　dempa-digital.com/?p=673848',
  '労働政策研究・研修機構「専業主婦世帯と共働き世帯」（総務省「労働力調査（詳細集計）」）　jil.go.jp/kokunai/statistics/timeseries/html/g0212.html',
  '日立グローバルライフソリューションズ ニュースリリース（BD-CX100P、2026年4月15日）　hitachi.com/ja-jp/press/articles/2026/04/0415a/',
  '価格.com DE-N60HV・NH-D603・BD-CX100P の最安価格、発売時期、売れ筋順位（2026年12月7日閲覧）　kakaku.com',
];
T(s, list.map((t, i) => ({ text: `${i + 1}．${t}`, options: { breakLine: i < list.length - 1 } })), { x: X, y: 1.95, w: W, h: 5.0, fontSize: 10.5, lineSpacingMultiple: 1.5 });
foot(s, '価格と仕様は各ページの掲載時点のもの。閲覧日は2026年12月7日。', null);

pres.writeFile({ fileName: process.argv[2] }).then(f => console.log('wrote', f));
