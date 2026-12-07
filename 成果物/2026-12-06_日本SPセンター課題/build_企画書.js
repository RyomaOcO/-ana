// v7: カラフルな幾何学模様（三角形のモザイク）の企画書デザイン
const pptxgen = require('pptxgenjs');
const pres = new pptxgen();
pres.defineLayout({ name: 'A4L', width: 11.69, height: 8.27 });
pres.layout = 'A4L';
const F = 'Noto Sans JP';
pres.theme = { headFontFace: F, bodyFontFace: F };
pres.title = 'パナソニック NP-TSP2 販促企画書';

const RED = 'E9505A', PUR = '5E3C99', TEAL = '12A3C3', LIME = 'A6C536', ORG = 'F0962E';
const PINK_T = 'FDE6E8', LIME_T = 'F5F9DD', CYAN_T = 'E2F6FA', LAV_T = 'EEEAF8', PEACH_T = 'FDE7D8';
const TINTS = [PINK_T, LIME_T, CYAN_T, LAV_T, PEACH_T];
const LABELS = [RED, '7E9A1C', '0E86A2', PUR, 'C46A12'];
const TXT = '222222', SUB = '444444', MUT = '6B6B6B', BOR = 'BDBDBD', BG = 'F3F3F3', MID = 'C9C9CF';
const ACC = RED;

pres.defineSlideMaster({ title: 'BASE', background: { color: 'FFFFFF' },
  slideNumber: { x: 5.55, y: 7.85, w: 0.6, h: 0.3, fontFace: F, fontSize: 10, color: MUT, align: 'center' } });

const X = 1.0, W = 9.7;
const T = (s, text, o) => s.addText(text, Object.assign({ fontFace: F, margin: 0, valign: 'top', isTextBox: true, color: TXT, fontSize: 12, lineSpacingMultiple: 1.5 }, o));

// 三角形のモザイク（角に置く模様）
let seed = 7; const rnd = () => (seed = (seed * 9301 + 49297) % 233280) / 233280;
const PAL = [RED, PUR, TEAL, LIME, RED, TEAL];
function tri(s, x, y, c, kind) { // kind: 0 右下が直角でない… pptx RIGHT_TRIANGLE の向き
  const o = { x, y, w: c.w, h: c.h, fill: { color: PAL[Math.floor(rnd() * PAL.length)] }, line: { color: 'FFFFFF', width: 2.5 } };
  if (kind === 1) o.flipV = true;
  if (kind === 2) { o.flipH = true; }
  if (kind === 3) { o.flipH = true; o.flipV = true; }
  s.addShape(pres.shapes.RIGHT_TRIANGLE, o);
}
function corner(s, where, n, cell) {
  const c = { w: cell, h: cell };
  for (let r = 0; r < n; r++) for (let k = 0; k < n - r; k++) {
    const last = r + k === n - 1;
    let x, y;
    if (where === 'tl') { x = k * cell; y = r * cell;
      tri(s, x, y, c, 1);                       // 角に近い側
      if (!last) tri(s, x, y, c, 2);
    } else { x = 11.69 - (k + 1) * cell; y = 8.27 - (r + 1) * cell;
      tri(s, x, y, c, 2);
      if (!last) tri(s, x, y, c, 1);
    }
  }
}
const slide = () => { const s = pres.addSlide({ masterName: 'BASE' }); corner(s, 'tl', 3, 0.3); corner(s, 'br', 4, 0.3); return s; };
function head(s, text, size) {
  T(s, text, { x: X, y: 0.6, w: W, h: 0.65, fontSize: size || 20, bold: true, charSpacing: 1, lineSpacingMultiple: 1.4, valign: 'middle' });
  s.addShape(pres.shapes.RECTANGLE, { x: X, y: 1.3, w: 5.2, h: 0.05, fill: { color: RED }, line: { color: RED, width: 0 } });
}
function src(s, text) { T(s, text, { x: X, y: 7.3, w: 8.6, h: 0.5, fontSize: 9.5, color: MUT, lineSpacingMultiple: 1.35, valign: 'bottom' }); }
const NB = { type: 'none' }, BB = { type: 'solid', pt: 0.75, color: BOR };
function table(s, rows, o) {
  const tw = (o.table && o.table.w) || W;
  if (o.table && o.table.colW) { const sum = o.table.colW.reduce((p, q) => p + q, 0); o.table.colW = o.table.colW.map(v => v * tw / sum); }
  const data = rows.map((r, ri) => r.map((c, ci) => {
    const cell = typeof c === 'string' ? { text: c } : c;
    const base = { fontFace: F, fontSize: 12, color: TXT, bold: ri === 0, valign: 'middle', margin: [4, 10, 4, 10], lineSpacingMultiple: 1.3 };
    if (o.pastel) {
      Object.assign(base, { fill: { color: ri === 0 ? 'FFFFFF' : TINTS[(ri - 1) % TINTS.length] }, border: [{ type: 'solid', pt: 3, color: 'FFFFFF' }, NB, { type: 'solid', pt: 3, color: 'FFFFFF' }, NB] });
      if (ri === 0) base.color = SUB;
      if (ri > 0 && ci === 0) { base.bold = true; base.color = LABELS[(ri - 1) % LABELS.length]; }
    } else {
      Object.assign(base, { fill: { color: ri === 0 ? TINTS[ci % 2] : 'FFFFFF' }, border: [NB, ci < r.length - 1 ? BB : NB, BB, NB] });
      if (ri > 0 && ci === 0 && o.boldFirstCol) { base.bold = true; base.color = RED; }
    }
    cell.options = Object.assign(base, cell.options || {});
    return cell;
  }));
  s.addTable(data, Object.assign({ x: X, w: tw }, o.table));
}
function card(s, x, y, w, h, shadow, title, body) {
  s.addShape(pres.shapes.RECTANGLE, { x: x + 0.1, y: y + 0.1, w, h, fill: { color: shadow }, line: { color: shadow, width: 0 } });
  s.addShape(pres.shapes.RECTANGLE, { x, y, w, h, fill: { color: 'FFFFFF' }, line: { color: TXT, width: 1.25 } });
  T(s, title, { x: x + 0.3, y: y + 0.25, w: w - 0.6, h: 0.45, fontSize: 15, bold: true, align: 'center' });
  T(s, body, { x: x + 0.35, y: y + 0.85, w: w - 0.7, h: h - 1.0 });
}

pres.title = '日立 ドラム式洗濯乾燥機 ビッグドラム BD-CX100P 販促企画書';
const bar4 = (s, y) => [RED, PUR, TEAL, LIME].forEach((c, i) => s.addShape(pres.shapes.RECTANGLE, { x: 2.85 + i * 1.5, y, w: 1.5, h: 0.05, fill: { color: c }, line: { color: c, width: 0 } }));
const P = (s, text, y, h, o) => T(s, text, Object.assign({ x: X, y, w: W, h, color: SUB }, o || {}));
const B = (t, c) => ({ text: t, options: { bold: true, color: c || RED } });

// 1 表紙
let s = pres.addSlide({ masterName: 'BASE' });
corner(s, 'tl', 6, 0.55); corner(s, 'br', 6, 0.55);
T(s, '日本SPセンター エントリー課題　マーケティング＆コピー企画', { x: 2.35, y: 2.75, w: 7.0, h: 0.45, fontSize: 14, color: SUB, align: 'center', charSpacing: 1 });
bar4(s, 3.3);
T(s, '日立 ドラム式洗濯乾燥機\nビッグドラム BD-CX100P 販促企画書', { x: 1.35, y: 3.55, w: 9.0, h: 1.6, fontSize: 28, bold: true, align: 'center', charSpacing: 2, lineSpacingMultiple: 1.35 });

// 2 企画の進め方
s = slide();
head(s, '課題の1〜4の手順どおりに、企画を組み立てた');
table(s, [['課題の項目', 'このページでやったこと', 'ページ'],
  ['1　対象商品', '商品を選び、特長を使う人にとっての良さに言いかえた', '3〜4'],
  ['2　市場', '普及率、出荷台数、使う人の不満、認知度を調べた', '5〜6'],
  ['2　競合', '同じ大きさの新製品と、容量・奥行・乾燥方式・価格を比べた', '7'],
  ['2　ターゲット', '最初の仮説を調べた事実で修正し、ターゲットとニーズを決めた', '8〜10'],
  ['3　ツールと媒体', '購入までの行動に合わせて、媒体の組み合わせを決めた', '11〜12'],
  ['4　キャッチコピー', 'コピー、5つの基準での確認、ビジュアル、探せる工夫をまとめた', '13〜16']],
  { pastel: true, table: { y: 1.65, colW: [2.5, 6.6, 1.2], rowH: 0.6 } });
P(s, '数字と事実には各ページの下に出典を書き、一覧を最後のページにまとめた。メーカーや国の元の資料で確かめた数字を使い、元の資料を確認できなかった数字や、調べても見つからなかった内容は、そのことを書いている。', 6.1, 1.0);

// 3 商品
s = slide();
head(s, 'BD-CX100Pは、奥行64.5cmに10kgが入るドラム式である');
table(s, [['項目', '内容'],
  ['商品', '日立「ビッグドラム」BD-CX100P（左開きL／右開きR）'],
  ['発売', '2026年6月中旬（オープン価格）'],
  ['容量', '洗濯10kg・乾燥5.5kg'],
  ['外形寸法', '幅638（本体幅600）×奥行645×高さ1,039mm'],
  ['ドラム', '直径535mm（同社13kgモデルと同じ大きさ）'],
  ['乾燥方式', '風アイロン（低温ヒート式）'],
  ['主な機能', '液体洗剤・柔軟剤の自動投入、乾燥フィルターのない「らくメンテ」、低騒音コース（乾燥時39dB）'],
  ['価格の目安', '価格.com最安 187,250円（左開き、2026年12月7日時点）']],
  { boldFirstCol: true, table: { y: 1.65, colW: [1.8, 7.9], rowH: 0.48 } });
P(s, '選んだ理由は2つある。1つ目は、課題の条件（数万円以上の耐久消費財で、現在販売中）を満たすこと。2つ目は、ドラム式でありながら置き場所を考えた大きさという、他社と比べやすい特長があることである。', 6.25, 0.95);
src(s, '出典：日立グローバルライフソリューションズ ニュースリリース（2026年4月15日）／価格.com（2026年12月7日閲覧）。');

// 4 ベネフィット
s = slide();
head(s, '特長を言いかえると、「干す手間がなくなる」が中心になる');
table(s, [['商品の特長', '使う人にとっての良さ'],
  ['洗濯から乾燥まで1台で行う（洗濯〜乾燥 約145分）', '干す・取り込む手間がなくなり、天気も気にしなくてよい'],
  ['奥行645mm（同社13kgモデルより75mm薄い）', 'これまでドラム式をあきらめていた家でも、置ける可能性が広がる'],
  ['洗濯10kg・乾燥5.5kg', '2人分の洗濯物をまとめて洗って乾かせる'],
  ['液体洗剤・柔軟剤の自動投入', '毎回洗剤を量って入れなくてよい'],
  ['乾燥フィルターがない「らくメンテ」', '乾燥のたびのフィルター掃除がいらない'],
  ['低騒音コース（乾燥時39dB）', '仕事から帰った夜にも回しやすい']],
  { boldFirstCol: true, table: { y: 1.65, colW: [4.6, 5.1], rowH: 0.58 } });
P(s, '中心にするのは1行目の「干す手間がなくなる」である。次のページで示すとおり、洗濯で面倒なことの1位が「干す・取り込む」だからである。2行目の「置ける」は、ドラム式を買わなかった理由に答える特長として、その次に伝える。', 5.95, 1.1);
src(s, '出典：日立グローバルライフソリューションズ ニュースリリース（2026年4月15日）の仕様表。容量や時間は日本電機工業会の自主基準による値。');

// 5 市場（普及率・出荷）
s = slide();
head(s, '洗濯乾燥機の普及率は40.8%で、ドラム式の出荷は伸びている');
s.addChart(pres.charts.BAR, [{ name: '普及率', labels: ['2025年3月末', '2026年3月末'], values: [38.8, 40.8] }], {
  x: X - 0.1, y: 1.65, w: 4.6, h: 2.6, barDir: 'col', chartColors: [MID, RED], barGapWidthPct: 80,
  showValue: true, dataLabelPosition: 'outEnd', dataLabelFontSize: 12, dataLabelColor: TXT, dataLabelFontFace: F, dataLabelFormatCode: '0.0"%"',
  catAxisLabelFontSize: 11, catAxisLabelColor: TXT, catAxisLabelFontFace: F, valAxisHidden: true, valGridLine: { style: 'none' }, catGridLine: { style: 'none' },
  valAxisMinVal: 0, valAxisMaxVal: 50, showLegend: false, showTitle: true, title: '洗濯乾燥機の普及率（二人以上の世帯）', titleFontSize: 11, titleColor: SUB, titleFontFace: F });
table(s, [['国内出荷（2025年度）', '台数'], ['洗濯機全体', '433万台（前年度比6.3%増）'], ['うちドラム式洗濯乾燥機', { text: '103.8万台（同4.3%増）', options: { bold: true, color: RED } }]],
  { table: { x: 5.9, y: 1.75, w: 4.8, colW: [2.3, 2.5], rowH: 0.55 } });
T(s, 'ドラム式は年度として初めて100万台を超え、6年連続で過去最高を更新した。洗濯機全体の約4台に1台にあたる（433万台に対する割合を計算）。', { x: 5.9, y: 3.6, w: 4.8, h: 1.2, color: SUB });
P(s, '普及率は「洗濯機一体型の衣類乾燥機」の数字で、縦型の洗濯乾燥機も含む。半分以上の世帯はまだ乾燥機能のついた洗濯機を持っていない一方で、ドラム式の出荷は増え続けている。伸びている市場で、まだ持っていない世帯が多い商品だといえる。', 5.0, 1.3);
src(s, '出典：内閣府「消費動向調査」令和8年3月実施分 第3表（元の資料で確認）／日本電機工業会の発表を報じた電波新聞デジタル（2026年4月20日）。');

// 6 不満・見送り・認知度
s = slide();
head(s, '洗濯で面倒なことの1位は「干す・取り込む」である');
s.addChart(pres.charts.BAR, [{ name: '割合', labels: ['干す・取り込むが面倒', '天気が気になる', '部屋干しは邪魔'], values: [63, 46, 31] }], {
  x: X - 0.1, y: 1.6, w: 5.4, h: 2.5, barDir: 'bar', catAxisOrientation: 'maxMin', chartColors: [RED, MID, MID], barGapWidthPct: 55,
  showValue: true, dataLabelPosition: 'outEnd', dataLabelFontSize: 12, dataLabelColor: TXT, dataLabelFontFace: F, dataLabelFormatCode: '0"%"',
  catAxisLabelFontSize: 11, catAxisLabelColor: TXT, catAxisLabelFontFace: F, catAxisLineShow: false, valAxisHidden: true,
  valGridLine: { style: 'none' }, catGridLine: { style: 'none' }, valAxisMinVal: 0, valAxisMaxVal: 80, showLegend: false });
T(s, 'パナソニックの調査（2025年2月、640人）。電波新聞の記事から引用し、元の資料は見つからなかった。', { x: X, y: 4.1, w: 5.3, h: 0.5, fontSize: 10, color: MUT, lineSpacingMultiple: 1.3 });
T(s, [B('買わない理由'), { text: '同じ調査では、ドラム式を買わない理由として価格、乾燥機能はいらないという考え、洗浄力への不安が挙がっている。日立も、これまでのドラム式は「サイズの制約から購入を見送られるケースもありました」と説明している。', options: { breakLine: true } },
  { text: ' ', options: { fontSize: 6, breakLine: true } }, B('使っている人'), { text: 'ドラム式の利用者100人の91.0%が満足と答え、選んだ理由の1位は「乾燥機能が優れている」（43.0%）だった。' }],
  { x: 6.6, y: 1.65, w: 4.1, h: 3.4, color: TXT, lineSpacingMultiple: 1.45 });
s.addShape(pres.shapes.RECTANGLE, { x: X, y: 5.25, w: W - 0.4, h: 1.45, fill: { color: LAV_T }, line: { color: LAV_T } });
T(s, [B('認知度について', PUR), { text: '「ドラム式の乾燥の良さ」や「置きやすい大きさのドラム式がある」ことがどれくらい知られているかを測った公開の調査は、見つからなかった。そこでこの企画では、動画の視聴後アンケートで「置ける大きさのドラム式があると知っていたか」を聞き、認知度を測る。' }],
  { x: X + 0.25, y: 5.35, w: W - 0.9, h: 1.3, lineSpacingMultiple: 1.45 });
src(s, '出典：電波新聞デジタル（2025年7月8日）／日立 ニュースリリース（2026年4月15日）／NEXER・テイユー調査（2026年5〜6月、ドラム式利用者100人）。');

// 7 競合
s = slide();
head(s, '同じ大きさの新製品3機種では、BD-CX100Pの容量が最も大きい');
table(s, [['項目', '日立 BD-CX100P', 'シャープ ES-8L2', 'パナソニック NA-SX80PCL'],
  ['発売', '2026年6月中旬', '2026年11月19日', '2026年12月1日'],
  ['洗濯／乾燥容量', { text: '10kg／5.5kg', options: { bold: true, color: RED } }, '8kg／4kg', '8kg／4kg'],
  ['奥行', '645mm', '600mm', '650mm'],
  ['乾燥方式', '低温ヒート式', 'ヒートポンプ式', 'ヒートポンプ式'],
  ['価格.com最安', { text: '187,250円', options: { bold: true, color: RED } }, '257,330円', '212,850円']],
  { boldFirstCol: true, table: { y: 1.65, colW: [2.0, 2.6, 2.5, 2.6], rowH: 0.55 } });
T(s, [B('強いところ'), { text: '比べた3機種の中で、洗濯・乾燥とも最も多く入り、価格も最も安い。2人分の洗濯物をまとめて乾かしたい人に向く。' }], { x: X, y: 5.15, w: 4.65, h: 1.6, lineSpacingMultiple: 1.45 });
T(s, [B('弱いところ', PUR), { text: '乾燥はヒーターを使う方式で、ヒートポンプ式の2機種より電気代がかかる可能性がある。奥行はシャープより45mm大きい。電気代の疑問には売場の説明シートで答える。' }], { x: 6.0, y: 5.15, w: 4.7, h: 1.6, lineSpacingMultiple: 1.45 });
src(s, '出典：日立 ニュースリリース（2026年4月15日）／シャープ ES-8L2 仕様ページ／パナソニック NA-SX80PCL 商品ページ／価格.com（2026年12月7日閲覧、発売日は価格.comの表示）。メーカー別シェアの公開データは見つからなかったため、同じ大きさの新製品で比べた。');

// 8 仮説の修正
s = slide();
head(s, '調べた結果から、ターゲットと伝えることを修正した');
card(s, X, 1.7, 4.55, 3.55, LIME, '最初の仮説', [
  B('ターゲット', '7E9A1C'), { text: '洗濯物が多い、持ち家の子育て家族。', options: { breakLine: true } },
  { text: ' ', options: { fontSize: 6, breakLine: true } },
  B('伝えること', '7E9A1C'), { text: 'ドラム式が広まらないのは価格のせいなので、お得さを伝える。' }]);
card(s, X + 5.05, 1.7, 4.55, 3.55, ORG, '修正後', [
  B('ターゲット', 'C46A12'), { text: '置き場所に限りのある住まいの、共働きの2人暮らし（20〜30代）。', options: { breakLine: true } },
  { text: ' ', options: { fontSize: 6, breakLine: true } },
  B('伝えること', 'C46A12'), { text: '「干す時間がなくなる」ことと、「この大きさなら置ける」こと。' }]);
P(s, '修正した理由は2つある。1つ目は、価格だけでなく大きさが理由で購入を見送る人がいるとメーカーが説明しており、ドラム式を置けないと思っている人がいると考えたこと。2つ目は、共働き世帯が1,333万世帯（2025年）と専業主婦世帯（476万世帯）の約2.8倍あり、「干す・取り込むが面倒」（63%）という不満が大きいことである。', 5.55, 1.5);
src(s, '出典：日立 ニュースリリース（2026年4月15日）／労働政策研究・研修機構「専業主婦世帯と共働き世帯」（総務省「労働力調査（詳細集計）」）／電波新聞デジタル（2025年7月8日）。');

// 9 ターゲット像
s = slide();
head(s, 'ターゲットは、置き場所に限りのある家の共働き2人暮らしである');
table(s, [['項目', 'ターゲットの姿'],
  ['暮らし', '共働きの夫婦またはカップルの2人暮らし（20〜30代）'],
  ['住まい', '賃貸マンションなど、洗濯機置き場の広さに限りがある'],
  ['平日', '2人とも帰りが遅く、洗濯は夜か休日にまとめてしている'],
  ['今の洗濯', '縦型洗濯機で洗い、部屋干しか、休日にベランダで干している'],
  ['情報を得る場所', 'Instagram、TikTok、YouTube、価格比較サイト、家電量販店']],
  { boldFirstCol: true, table: { y: 1.65, colW: [2.2, 7.5], rowH: 0.56 } });
P(s, 'この姿は5〜8ページの事実をもとにした仮説である。共働き世帯の数（1,333万世帯）は事実だが、そのうち賃貸で置き場所に悩む2人暮らしが何世帯あるかの公開データは見つからなかった。参考に、ドラム式の利用者800人の調査では、33.8%が18〜23時ごろに使っており、30代では40.0%だった。', 5.25, 1.45);
src(s, '出典：労働政策研究・研修機構「専業主婦世帯と共働き世帯」／パナソニック調査（2026年6月実施・8月20日発表、ヒートポンプ式ドラムの利用者800人）。');

// 10 企画の中心（商品価値とシーン）
s = slide();
head(s, 'この企画で伝える商品の価値と、良さを感じる場面を決めた');
s.addShape(pres.shapes.RECTANGLE, { x: X, y: 1.7, w: W - 0.4, h: 1.5, fill: { color: PINK_T }, line: { color: PINK_T } });
T(s, [B('商品の価値'), { text: '干す時間をなくしたい共働きの2人が、置き場所をあきらめずに使えるドラム式洗濯乾燥機。' }], { x: X + 0.3, y: 1.85, w: W - 1.0, h: 1.2, fontSize: 14, lineSpacingMultiple: 1.5 });
s.addShape(pres.shapes.RECTANGLE, { x: X, y: 3.45, w: W - 0.4, h: 1.5, fill: { color: CYAN_T }, line: { color: CYAN_T } });
T(s, [B('良さを感じる場面', '0E86A2'), { text: '平日の夜、帰ってから洗濯機を回して寝る。朝には乾いた服をそのまま取り出して着る。ベランダに出ることも、部屋に洗濯物が下がることもない。' }], { x: X + 0.3, y: 3.6, w: W - 1.0, h: 1.2, fontSize: 14, lineSpacingMultiple: 1.5 });
P(s, 'ガイドの「説得する」にならい、商品の価値を一文にし、それを感じる場面を決めた。この2つを、コピーと動画、売場のPOPに共通して使う。夜に回すことは、低騒音コース（乾燥時39dB）と洗濯〜乾燥 約145分という仕様で裏づけられる。', 5.2, 1.4);
src(s, '出典：日立 ニュースリリース（2026年4月15日）の仕様表。');

// 11 媒体
s = slide();
head(s, 'SNSで知ってもらい、公式サイトと売場で確かめてもらう');
table(s, [['段階', '媒体', 'やること'],
  ['知る', 'Instagram・TikTok（メイン）', '夜に回して朝に着る様子を15秒の縦動画で見せる'],
  ['確かめる', '日立の公式サイト', '洗濯機置き場の寸法を入れると、置けるかがわかるページを作る'],
  ['比べる', '価格比較サイト・よくある質問', '電気代、乾燥の時間、お手入れを質問と答えの形で示す'],
  ['実物を見る', '家電量販店', '洗濯機置き場を実物大で再現した台に置き、POPをつける'],
  ['買う', '店頭・ネット', '設置できるかを店頭で確かめてから注文できるようにする'],
  ['広める', 'Instagram・X', '「#干さない夜」で、置いた様子を投稿してもらう']],
  { pastel: true, table: { y: 1.65, colW: [1.5, 3.0, 5.2], rowH: 0.6 } });
P(s, '高い商品は1つの情報だけでは買われないため、ガイドの購入までの流れに合わせて媒体を組み合わせた。ターゲットは平日の夜に家にいる時間が長いため、最初の接点はスマートフォンの動画にする。置けるかどうかの不安は、公式サイトと売場の両方で確かめられるようにする。', 6.0, 1.2);

// 12 メインツールと売場
s = slide();
head(s, 'メインツールは縦動画で、売場では設置と電気代の疑問に答える');
table(s, [['売場で使うツール', '内容'],
  ['展示台', '洗濯機置き場を実物大で再現し、BD-CX100Pを置く'],
  ['POP', '動画と同じコピーと、本体幅60cm・奥行64.5cmを入れる'],
  ['メジャーつきチラシ', '家の洗濯機置き場を測れる紙メジャーをつけて持ち帰れるようにする'],
  ['店員さん向けシート', 'よく聞かれる質問への答えを1枚にまとめる']],
  { boldFirstCol: true, table: { y: 1.65, colW: [2.6, 7.1], rowH: 0.56 } });
P(s, '店員さん向けシートでは、「うちの洗濯機置き場に置けるか」「電気代はどのくらいか」「乾燥にどのくらい時間がかかるか」「お手入れは何をすればよいか」に答えられるようにする。答えは日立の公式の仕様と設置条件をもとに作る。ガイドにあるとおり、多くのメーカーを担当する店員さんでも専門用語なしで説明できるようにする。', 4.75, 1.5);
P(s, '縦動画をメインにしたのは、ターゲットが情報を得る場所がSNSであり、置けるかどうかは家で洗濯機置き場を見ながら考えるものだからである。', 6.35, 0.8);

// 13 コピー
s = slide();
T(s, '干す時間が、なくなる。\nドラム式なのに、このサイズ。', { x: X, y: 1.0, w: W, h: 1.7, fontSize: 32, bold: true, color: RED, align: 'center', charSpacing: 1, lineSpacingMultiple: 1.3, valign: 'middle' });
bar4(s, 2.85);
T(s, 'メインコピー。Instagram・TikTokの縦動画で使い、売場のPOPにも同じ言葉を入れる。', { x: X, y: 3.05, w: W, h: 0.45, color: SUB, align: 'center' });
table(s, [['種類', '言葉'],
  ['サブコピー', '夜に回して、朝には乾いている。本体幅60cm・奥行64.5cmで、洗濯10kg・乾燥5.5kg。日立のドラム式洗濯乾燥機「ビッグドラム」BD-CX100P。'],
  ['動画の最後に出す言葉', 'うちの洗濯機置き場、測ってみよう。']],
  { boldFirstCol: true, table: { y: 3.8, colW: [2.6, 7.1], rowH: [0.5, 0.95, 0.55] } });
P(s, '1行目で生活がどう変わるかを伝え、2行目で「ドラム式は大きくて置けない」という思い込みに答える。最後に「測ってみよう」と次の行動を示し、公式サイトの寸法チェックにつなげる。', 6.05, 1.0);

// 14 5基準
s = slide();
head(s, 'ガイドの5つの品質基準で、コピーを確認した');
table(s, [['基準', '確認したこと'],
  ['ひきつける', '「干す時間が、なくなる」と、商品で生活がどう変わるかを最初に言い切っている。'],
  ['読める', '2行で、1行12文字以内。白地に濃い文字で、スマートフォンの縦画面でも売場の通路からでも読める。'],
  ['わかる', '「ドラム式」と商品の種類をそのまま書き、セールスポイントの「サイズ」を外していない。'],
  ['説得する', '不満の1位「干す・取り込むが面倒」（63%）に答え、夜に回して朝に着る場面を動画で見せる。'],
  ['探せる', '人によって最初に見せるページを分ける（16ページ）。']],
  { pastel: true, table: { y: 1.65, colW: [1.8, 7.9], rowH: 0.66 } });
P(s, '最初の案は「コンパクトで高性能な、最新のドラム式洗濯乾燥機」だった。ガイドの悪い例と同じく、どこでも見る言葉で、生活がどう変わるかが伝わらない。そこで、変わることを先に言い、サイズの特長を2行目に回した。', 5.85, 1.2);

// 15 ビジュアル
s = slide();
head(s, '動画は15秒で、干す夜から乾いた朝までを順に見せる');
table(s, [['時間', '画面', '画面に出す文字'],
  ['0〜3秒', '夜、疲れて帰った2人が、部屋に下がった洗濯物を見る', '今日も干すの？'],
  ['3〜7秒', '洗濯機置き場にメジャーを当て、BD-CX100Pがちょうど収まる', 'ドラム式なのに、このサイズ。'],
  ['7〜11秒', 'ボタンを押して寝室へ。静かな夜の部屋', '夜に回して、'],
  ['11〜15秒', '朝、乾いたシャツを取り出してそのまま着る', '干す時間が、なくなる。']],
  { pastel: true, table: { y: 1.65, colW: [1.5, 4.9, 3.3], rowH: 0.72 } });
P(s, '売場のPOPには、3〜7秒の「ちょうど収まる」場面の写真を使う。動画と売場で同じ絵と言葉を見せることで、動画を見た人が売場で気づけるようにする。', 5.5, 1.0);

// 16 探せる
s = slide();
head(s, '人によって知りたいことが違うので、最初に見せるページを分ける');
table(s, [['見込み客の気持ち', '最初に見せるページ'],
  ['置けるかどうか不安', '洗濯機置き場の寸法を入れて確かめるページ'],
  ['電気代が気になる', '洗濯〜乾燥の消費電力量（約1,590Wh）と、使い方の目安のページ'],
  ['お手入れが面倒そう', '乾燥フィルターのない「らくメンテ」の説明ページ'],
  ['夜に回したい', '低騒音コース（乾燥時39dB）の説明ページ'],
  ['他の機種と比べたい', '同じ大きさの機種との違い（容量・奥行）のページ']],
  { pastel: true, table: { y: 1.65, colW: [3.0, 6.7], rowH: 0.6 } });
P(s, '検索で入ってくる人には、「ドラム式 狭い」「ドラム式 置けない」「ドラム式 夜 静か」などの言葉に合わせて上のページを用意する。AIの検索にも読み取られやすいよう、数字と条件を文章で書いておく。', 5.65, 1.1);
src(s, '出典：日立 ニュースリリース（2026年4月15日）の仕様表。');

// 17 まとめ
s = slide();
head(s, '干す時間をなくしたい共働きの2人に、置けるドラム式を届ける');
table(s, [['項目', '内容'],
  ['商品', '日立 ビッグドラム BD-CX100P。奥行645mm、洗濯10kg・乾燥5.5kg'],
  ['市場', '洗濯乾燥機の普及率は40.8%。ドラム式の出荷は103.8万台で6年連続の過去最高'],
  ['競合', '同じ大きさの新製品3機種の中で、容量が最も大きく価格が最も安い'],
  ['ターゲット', '置き場所に限りのある住まいの、共働きの2人暮らし'],
  ['ツールと媒体', '縦動画で知ってもらい、公式サイトと売場で置けるかを確かめてもらう'],
  ['コピー', '干す時間が、なくなる。ドラム式なのに、このサイズ。']],
  { pastel: true, table: { y: 1.65, colW: [2.2, 7.5], rowH: 0.56 } });
s.addShape(pres.shapes.RECTANGLE, { x: X, y: 5.85, w: W - 0.6, h: 0.95, fill: { color: CYAN_T }, line: { color: CYAN_T } });
T(s, '効果は、動画の視聴完了率と保存数、公式サイトの寸法チェックの利用数、視聴後アンケートでの認知度、「#干さない夜」の投稿数で確かめ、次の改善につなげる。', { x: X + 0.3, y: 5.95, w: W - 1.2, h: 0.75, valign: 'middle' });

// 18 出典
s = slide();
head(s, '数字と事実の出典は、次の10件である');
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
T(s, list.map((t, i) => ({ text: `${i + 1}．${t}`, options: { breakLine: i < list.length - 1 } })), { x: X, y: 1.65, w: W - 0.4, h: 5.3, fontSize: 10.5, lineSpacingMultiple: 1.5 });
T(s, '価格と仕様は各ページの掲載時点のもの。閲覧日は2026年12月7日。', { x: X, y: 7.0, w: W, h: 0.35, fontSize: 10, color: MUT });

pres.writeFile({ fileName: process.argv[2] }).then(f => console.log('wrote', f));
