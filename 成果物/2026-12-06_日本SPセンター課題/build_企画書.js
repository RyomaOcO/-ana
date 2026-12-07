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

// 1 表紙
let s = pres.addSlide({ masterName: 'BASE' });
corner(s, 'tl', 6, 0.55); corner(s, 'br', 6, 0.55);
T(s, '日本SPセンター エントリー課題　マーケティング＆コピー企画', { x: 2.35, y: 2.75, w: 7.0, h: 0.45, fontSize: 14, color: SUB, align: 'center', charSpacing: 1 });
[RED, PUR, TEAL, LIME].forEach((c, i) => s.addShape(pres.shapes.RECTANGLE, { x: 2.85 + i * 1.5, y: 3.3, w: 1.5, h: 0.05, fill: { color: c }, line: { color: c, width: 0 } }));
T(s, 'パナソニック 卓上食洗機 NP-TSP2\n販促企画書', { x: 1.85, y: 3.55, w: 8.0, h: 1.6, fontSize: 30, bold: true, align: 'center', charSpacing: 2, lineSpacingMultiple: 1.35 });
T(s, '氏名：【要記入】', { x: 2.35, y: 5.3, w: 7.0, h: 0.4, fontSize: 13, color: SUB, align: 'center' });

// 2 応募者情報
s = slide();
head(s, '応募者情報は次のとおりである');
table(s, [['項目', '内容'], ['氏名', '【要記入】（ふりがな：【要記入】）'], ['電話番号', '【要記入】'], ['メールアドレス', '【要記入】'], ['応募のきっかけ', '【要記入】'], ['希望勤務地', '【要記入】（東京／大阪）']],
  { boldFirstCol: true, table: { y: 1.7, colW: [2.4, 7.89], rowH: 0.62 } });

// 3 企画の進め方
s = slide();
head(s, '課題の手順どおり、6つの段階で企画を進めた');
table(s, [['段階', 'やったこと', 'ページ'],
  ['1　商品を選ぶ', '課題の条件に合う商品を選び、特長を使う人にとっての良さに言いかえた。', '4〜5'],
  ['2　市場を調べる', '普及率、関心の高さ、食洗機を持たない理由を調べた。', '6〜7'],
  ['3　競合と比べる', '近い価格の食洗機と、価格・奥行・給水方式を比べた。', '8'],
  ['4　ターゲットを決める', '最初の仮説を調査の結果で修正し、ターゲットを決めた。', '9〜10'],
  ['5　ツールと媒体を選ぶ', 'ターゲットの行動に合わせて、媒体の組み合わせと順番を決めた。', '11〜12'],
  ['6　コピーを作る', 'メインコピーを作り、5つの基準で確認し、ビジュアル案をまとめた。', '13〜15']],
  { pastel: true, table: { y: 1.65, colW: [2.9, 6.29, 1.1], rowH: 0.62 } });
T(s, '数字と事実には各ページの下に出典を書き、一覧を最後のページにまとめた。調査で確かめきれていない内容は「仮説」と書いている。', { x: X, y: 6.3, w: W, h: 0.8, color: SUB });

// 4 商品
s = slide();
head(s, 'NP-TSP2は、奥行約29cmで工事のいらない食洗機である');
// キッチンを上から見た図（説明用の図）
s.addShape(pres.shapes.RECTANGLE, { x: X, y: 1.75, w: 4.6, h: 4.3, fill: { color: CYAN_T }, line: { color: CYAN_T } });
T(s, 'キッチンを上から見た図', { x: X + 0.25, y: 1.9, w: 4.1, h: 0.35, fontSize: 10.5, color: SUB });
s.addShape(pres.shapes.RECTANGLE, { x: X + 0.25, y: 2.45, w: 4.1, h: 3.0, fill: { color: 'FFFFFF' }, line: { color: MID, width: 1 } });
T(s, '壁側', { x: X + 0.25, y: 2.1, w: 1, h: 0.3, fontSize: 10.5, color: SUB, valign: 'bottom' });
s.addShape(pres.shapes.RECTANGLE, { x: X + 2.3, y: 2.8, w: 1.8, h: 2.1, fill: { color: 'E6E6E6' }, line: { color: MID, width: 1 } });
T(s, 'シンク', { x: X + 2.3, y: 2.8, w: 1.8, h: 2.1, fontSize: 12, color: SUB, align: 'center', valign: 'middle' });
s.addShape(pres.shapes.RECTANGLE, { x: X + 0.55, y: 2.45, w: 1.45, h: 1.3, fill: { color: TEAL }, line: { color: TEAL } });
T(s, 'NP-TSP2', { x: X + 0.55, y: 2.45, w: 1.45, h: 1.3, fontSize: 12, bold: true, color: 'FFFFFF', align: 'center', valign: 'middle' });
T(s, '奥行 約29cm', { x: X + 0.55, y: 3.85, w: 1.7, h: 0.35, fontSize: 12, bold: true, color: '0E86A2' });
T(s, '調理台の手前側', { x: X + 0.25, y: 5.5, w: 4.1, h: 0.35, fontSize: 10.5, color: SUB, align: 'center' });
table(s, [['項目', '内容'], ['奥行', { text: '約29cm', options: { bold: true, color: RED } }], ['給水', 'タンクに水を入れる方式で、給水工事はいらない'], ['洗える量', '2人分の食器と、フライパンや鍋'], ['洗う時間', 'スピーディコースで約26分'], ['発売', '2026年9月中旬'], ['価格', 'オープン価格（実売予想 約69,300円）']],
  { boldFirstCol: true, table: { x: 5.85, y: 1.75, w: 4.85, colW: [1.25, 3.6], rowH: 0.55 } });
T(s, 'この商品を選んだのは、課題の条件（数万円以上の耐久消費財で、現在販売中）を満たし、他の機種と比べやすい「奥行の短さ」という特長があるためである。食洗機の普及率はまだ4割に届いておらず、伸びる余地もある。', { x: X, y: 6.25, w: W, h: 1.0, color: SUB });
src(s, '出典：パナソニック プレスリリース（2026年8月5日）／GetNavi web（実売予想価格）。フライパンは全長45cm以下・直径26cm以下などの条件がある。');

// 5 ベネフィット
s = slide();
head(s, '使う人にとって最も大きな良さは「置ける」ことである');
table(s, [['商品の特長', '使う人にとっての良さ'],
  ['奥行 約29cm', 'シンクの横の、狭いすき間にも置ける'],
  ['タンク式で、給水工事がいらない', '工事ができない賃貸でも使え、引っ越しのときも持っていける'],
  ['2人分の食器とフライパンを一度に洗える', '夕食の片づけが1回で終わる'],
  ['スピーディコースで約26分', '夕食を食べているあいだに洗い終わる'],
  ['定額サービス（月1,980円、最長48カ月）', '最初に7万円近くを払わなくても使い始められる']],
  { boldFirstCol: true, table: { y: 1.7, colW: [4.2, 6.09], rowH: 0.62 } });
T(s, 'この企画では、5つの良さのうち「置ける」を中心にする。次のページ以降で示すとおり、食洗機を使っていない理由で最も多いのが「置く場所がない」であり、この理由に直接こたえられる特長だからである。', { x: X, y: 5.75, w: W, h: 1.1, color: SUB });
src(s, '出典：パナソニック プレスリリース（2026年8月5日）／パナソニック 定額利用サービス NP-TSP2 ページ。');

// 6 普及率
s = slide();
head(s, '食洗機の普及率は36.7%で、関心のある人の割合より低い');
s.addChart(pres.charts.BAR, [{ name: '割合', labels: ['食洗機の導入に魅力を感じる人', '食洗機を持っている世帯'], values: [51.1, 36.7] }], {
  x: X - 0.1, y: 1.7, w: 5.9, h: 2.9, barDir: 'bar', catAxisOrientation: 'maxMin', chartColors: [MID, RED], barGapWidthPct: 60,
  showValue: true, dataLabelPosition: 'outEnd', dataLabelFontSize: 12, dataLabelColor: TXT, dataLabelFontFace: F, dataLabelFormatCode: '0.0"%"',
  catAxisLabelFontSize: 12, catAxisLabelColor: TXT, catAxisLabelFontFace: F, catAxisLineShow: false, valAxisHidden: true,
  valGridLine: { style: 'none' }, catGridLine: { style: 'none' }, valAxisMinVal: 0, valAxisMaxVal: 65, showLegend: false });
T(s, '食洗機を持っている世帯は36.7%（二人以上の世帯、2025年3月）である。一方で、食洗機の導入に「魅力を感じる」と答えた人は51.1%いる。関心はあるのに持っていない人が一定数いることになる。', { x: 7.0, y: 1.8, w: 3.7, h: 2.9, color: TXT });
T(s, '共働きの世帯は約1,300万世帯（2024年）で、専業主婦の世帯（約508万世帯）の約2.6倍あり、今も増えている。家事の時間を減らしたい世帯は今後も多いと考えられる。そこで次のページでは、関心があっても持たない理由を調べた。', { x: X, y: 5.0, w: W, h: 1.3, color: SUB });
src(s, '出典：内閣府「消費動向調査」（2025年3月）を PRESIDENT Online の記事から引用／小学館 DIME 掲載調査／労働政策研究・研修機構（総務省「労働力調査」）。');

// 7 持たない理由
s = slide();
head(s, '食洗機を持たない理由で最も多いのは、置く場所がないことである');
s.addChart(pres.charts.BAR, [{ name: '理由', labels: ['キッチンに置くスペースがない', '電気代・水道代がかかりそう', '設置に手間がかかりそう'], values: [53.6, 27.0, 20.5] }], {
  x: X - 0.1, y: 1.7, w: 5.9, h: 3.0, barDir: 'bar', catAxisOrientation: 'maxMin', chartColors: [RED, MID, MID], barGapWidthPct: 55,
  showValue: true, dataLabelPosition: 'outEnd', dataLabelFontSize: 12, dataLabelColor: TXT, dataLabelFontFace: F, dataLabelFormatCode: '0.0"%"',
  catAxisLabelFontSize: 12, catAxisLabelColor: TXT, catAxisLabelFontFace: F, catAxisLineShow: false, valAxisHidden: true,
  valGridLine: { style: 'none' }, catGridLine: { style: 'none' }, valAxisMinVal: 0, valAxisMaxVal: 65, showLegend: false });
T(s, '食洗機を使っていない人に理由を聞いた調査（複数回答）。', { x: X, y: 4.7, w: 6, h: 0.35, fontSize: 10.5, color: SUB });
T(s, 'パナソニックが2026年11月に行った調査でも、食洗機を入れない理由で最も多いのは「設置スペースがない」（4割以上）だった。2つの調査で、費用よりも置き場所が大きな理由になっている。', { x: 7.0, y: 1.8, w: 3.7, h: 3.0 });
T(s, 'ただし、「置けない」が実際に寸法を測ったうえでの答えかどうかは、調査からはわからない。「食洗機は大きい」という印象だけで判断している人がいる、というのがこの企画の仮説である。なお同じ調査では、共働き世帯は食器の手洗いに1日平均約15分、夫婦2人だけの世帯でも1日約12分（年に約73時間）かけている。', { x: X, y: 5.25, w: W, h: 1.6, color: SUB });
src(s, '出典：小学館 DIME 掲載調査／パナソニック「いい夫婦の日」調査（2026年11月、共働きで食器を手洗いしている20〜50代800名）。');

// 8 競合
s = slide();
head(s, '近い価格の競合と比べると、NP-TSP2は奥行が約6cm短い');
table(s, [['項目', 'パナソニック NP-TSP2', 'シロカ SS-MA351'],
  ['価格（税込）', '約69,300円（実売予想）', '約69,800円'],
  ['奥行', { text: '約29cm', options: { bold: true, color: ACC } }, '約35cm'],
  ['給水', 'タンク式（工事不要）', 'バケツからの自動給水、または分岐水栓'],
  ['洗える量', '2人分の食器とフライパン', '36点（4〜5人分）'],
  ['発売', '2026年9月', '2022年']],
  { boldFirstCol: true, table: { y: 1.7, colW: [2.2, 4.045, 4.045], rowH: 0.6 } });
T(s, '価格はほぼ同じだが、NP-TSP2は奥行が約6cm短く、給水工事もいらない。「置く場所がない」という理由にこたえやすいのはNP-TSP2である。一方で、洗える量は2人分が中心で、4人以上の家族には小さい。そのため、この企画ではターゲットを2人暮らしに絞る。', { x: X, y: 5.6, w: W, h: 1.5, color: SUB });
src(s, '出典：パナソニック プレスリリース・GetNavi web（NP-TSP2）／価格.com・GetNavi web（SS-MA351）。価格は各記事の掲載時点。');

// 9 仮説の修正
s = slide();
head(s, '調査の結果から、伝えることとターゲットを修正した');
card(s, X, 1.75, 4.55, 3.55, LIME, '最初の仮説', [
  { text: '伝えること', options: { bold: true, color: '7E9A1C', breakLine: true } },
  { text: '値段が高いことが壁なので、安さや定額サービスを伝える。', options: { breakLine: true } },
  { text: ' ', options: { fontSize: 6, breakLine: true } },
  { text: 'ターゲット', options: { bold: true, color: '7E9A1C', breakLine: true } },
  { text: '洗い物が多い、子育て中の家族。' }]);
card(s, X + 5.05, 1.75, 4.55, 3.55, ORG, '修正後', [
  { text: '伝えること', options: { bold: true, color: 'C46A12', breakLine: true } },
  { text: '「置ける」ことを伝える。持たない理由の1位は「置く場所がない」（53.6%）で、費用の理由より多いため。', options: { breakLine: true } },
  { text: ' ', options: { fontSize: 6, breakLine: true } },
  { text: 'ターゲット', options: { bold: true, color: 'C46A12', breakLine: true } },
  { text: 'キッチンが狭い賃貸に住む、共働きの2人暮らし（20〜30代）。NP-TSP2は2人分の設計で、夫婦2人でも手洗いに年約73時間かかっているため。' }]);
T(s, '賃貸に絞ったのは、タンク式は給水工事がいらないため、工事ができない賃貸の人ほど利点が大きいからである。持ち家で工事ができる家には、ビルトイン型や大きめの機種という選択肢がある。', { x: X, y: 5.65, w: W, h: 1.2, color: SUB });
src(s, '出典：小学館 DIME 掲載調査／パナソニック「いい夫婦の日」調査（2026年11月）／パナソニック プレスリリース（2026年8月5日）。');

// 10 ターゲット像
s = slide();
head(s, 'ターゲットは、キッチンが狭い賃貸の共働き2人暮らしである');
table(s, [['項目', 'ターゲットの姿'],
  ['暮らし', '共働きの夫婦またはカップルで、2人暮らし（20〜30代）'],
  ['住まい', '賃貸のマンションやアパート。キッチンの作業台が狭い'],
  ['平日', '2人とも帰りが遅く、夕食後の片づけが毎日の負担になっている'],
  ['情報を得る場所', 'Instagram、TikTok、YouTube、比較サイト、家電量販店']],
  { boldFirstCol: true, table: { y: 1.7, colW: [2.4, 7.89], rowH: 0.6 } });
T(s, '平日に夫婦で一緒に過ごす時間は、66.1%が1時間未満である。手洗いに年約73時間かかっていることとあわせると、食洗機で片づけを減らしたい理由の先には「2人で過ごす時間を増やしたい」という気持ちがあると考えた。ただしこの気持ちの部分は仮説であり、共働き世帯への聞き取りと売場での観察で確かめる。', { x: X, y: 4.95, w: W, h: 1.7, color: SUB });
src(s, '出典：パナソニック「いい夫婦の日」調査（2026年11月）。ターゲットの姿は6〜9ページの事実をもとにした仮説。');

// 11 媒体
s = slide();
head(s, 'SNSで気づいてもらい、公式サイトと売場で確かめてもらう');
table(s, [['段階', '媒体', 'やること'],
  ['気づく', { text: 'Instagram・TikTok（メイン）', options: { bold: true } }, 'シンクの横を測る縦動画で、29cmあれば置けることを知ってもらう'],
  ['確かめる', '公式サイト', '寸法を入れると置けるかどうかがわかるページを作る'],
  ['比べる', '比較サイト・よくある質問', '電気代・水道代や給水の手間を、質問と答えの形で示す'],
  ['実物を見る', '家電量販店', 'シンク横を実物大で再現した台に置き、POPをつける'],
  ['買う', '店頭・ネット・定額サービス', '月1,980円の定額サービスも案内し、費用の不安を減らす'],
  ['広める', 'Instagram・X', '「#うちの29cm」で、置いた写真を投稿してもらう']],
  { pastel: true, table: { y: 1.65, colW: [1.5, 3.0, 5.79], rowH: 0.6 } });
T(s, '「うちには置けない」と思っている人は、食洗機の売場に足を運ばない。そのため最初の接点は、家でスマートフォンを見ている時間にする。そこで寸法を測ってもらい、公式サイトや売場、購入へつなげる。', { x: X, y: 6.35, w: W, h: 1.0, color: SUB });

// 12 メインツール
s = slide();
head(s, 'メインツールは、家でキッチンを測ってもらう縦動画である');
T(s, '縦動画をメインにした理由は2つある。1つ目は、キッチンの寸法は家でしか測れないことである。動画を見たその場でメジャーを当ててもらえる。2つ目は、ネットの利用時間が長いことである。平日にネットを使う時間は181.8分で、テレビ（リアルタイム）の154.7分より長い（全年代の平均）。', { x: X, y: 1.7, w: W, h: 1.6 });
table(s, [['売場で使うツール', '内容'],
  ['展示台', 'シンクの横を実物大で再現した台にNP-TSP2を置く'],
  ['POP', '29cmがわかるメジャーの形にし、動画と同じコピーを入れる'],
  ['チラシ', '29cmの紙メジャーをつけて、家に持ち帰れるようにする'],
  ['店員さん向けシート', 'よく聞かれる質問への答えを1枚にまとめる']],
  { boldFirstCol: true, table: { y: 3.5, colW: [2.6, 7.69], rowH: 0.55 } });
T(s, '店員さん向けシートでは、「うちのキッチンに置けるか」「毎回水を入れるのは面倒ではないか」「電気代と水道代はどのくらいか」「引っ越すときはどうするか」の4つに答えられるようにする。答えはすべて公式の情報をもとに作り、多くのメーカーを担当する店員さんでも専門用語なしで説明できるようにする。', { x: X, y: 6.4, w: W, h: 1.05, color: SUB, fontSize: 11.5, lineSpacingMultiple: 1.45 });
src(s, '出典：総務省「令和6年度 情報通信メディアの利用時間と情報行動に関する調査」。');

// 13 コピー
s = slide();
T(s, 'シンクの横に、29cmありますか？', { x: X, y: 1.35, w: W, h: 1.1, fontSize: 38, bold: true, color: RED, align: 'center', charSpacing: 1, lineSpacingMultiple: 1.3, valign: 'middle' });
[RED, PUR, TEAL, LIME].forEach((c, i) => s.addShape(pres.shapes.RECTANGLE, { x: 2.85 + i * 1.5, y: 2.6, w: 1.5, h: 0.05, fill: { color: c }, line: { color: c, width: 0 } }));
T(s, 'メインコピー。Instagram・TikTokの縦動画で使い、売場のPOPにも同じ言葉を入れる。', { x: X, y: 2.85, w: W, h: 0.45, color: SUB, align: 'center' });
table(s, [['種類', '言葉'],
  ['サブコピー', '「うちには置けない」は、測ってから決めよう。奥行約29cm、給水工事なし。パナソニックの卓上食洗機 NP-TSP2。'],
  ['動画の最後に出す言葉', '手洗いの年73時間を、2人の時間に。']],
  { boldFirstCol: true, table: { y: 3.8, colW: [2.6, 7.69], rowH: [0.55, 0.9, 0.6] } });
T(s, '商品の良さを言い切るのではなく、見た人に自分の家のキッチンを測ってもらうことを目的にしたコピーである。29cmという数字を入れることで、測るという行動に移しやすくした。', { x: X, y: 6.0, w: W, h: 1.0, color: SUB });

// 14 5基準
s = slide();
head(s, 'このコピーは、ガイドの5つの基準をすべて満たしている');
table(s, [['基準', '確認したこと'],
  ['ひきつける', '質問の形にして、見た人に自分の家のキッチンを思い浮かべてもらう。'],
  ['読める', '2行で、1行10文字ほど。スマートフォンの縦画面でも、売場の通路からでも読める。'],
  ['わかる', '「シンクの横」で、キッチンに置く家電の話だとわかる。いちばんの特長である奥行の短さを数字で示した。'],
  ['説得する', '持たない理由の1位「置く場所がない」に、そのままこたえている。数字があるので、実際に測って確かめられる。'],
  ['探せる', '「食洗機 奥行 29cm」「食洗機 置き場所 狭い」で検索した人が、公式サイトの質問ページで同じ言葉に出会えるようにする。']],
  { pastel: true, table: { y: 1.65, colW: [1.8, 8.49], rowH: 0.68 } });
T(s, '最初の案は「コンパクトで高性能な、最新の卓上食洗機」だった。しかしこの言葉では、自分の家に置けるかどうかがわからない。そこで、答えを言い切る形から、見た人が自分で測りたくなる問いかけの形に変えた。', { x: X, y: 6.0, w: W, h: 1.1, color: SUB });

// 15 ビジュアル
s = slide();
head(s, '動画は15秒で、測る場面から2人の時間までを順に見せる');
table(s, [['時間', '画面', '画面に出す文字'],
  ['0〜3秒', '狭いキッチンのシンクの横を映す', 'うちに食洗機は無理'],
  ['3〜7秒', 'シンクの横にメジャーを当てる手元を映す', 'シンクの横に、29cmありますか？'],
  ['7〜11秒', 'すき間にNP-TSP2がちょうど入る様子を映す', '奥行約29cm、給水工事なし'],
  ['11〜15秒', '夜、ソファで話す2人を映す。シンクには洗い物がない', '手洗いの年73時間を、2人の時間に。']],
  { pastel: true, table: { y: 1.65, colW: [1.6, 4.6, 4.09], rowH: 0.72 } });
T(s, '売場のPOPには、7〜11秒の「すき間にちょうど入る」場面の写真を使う。動画と売場で同じ絵と言葉を見せることで、動画を見た人が売場で気づけるようにする。', { x: X, y: 5.5, w: W, h: 1.1, color: SUB });

// 16 まとめ
s = slide();
head(s, '置き場所の不安にこたえて、食洗機を持たない人に届ける');
table(s, [['項目', '内容'],
  ['商品', 'パナソニック NP-TSP2。奥行約29cm、給水工事なしの卓上食洗機'],
  ['市場', '普及率は36.7%。持たない理由の1位は「置く場所がない」（53.6%）'],
  ['競合', '近い価格のシロカ SS-MA351 より奥行が約6cm短く、工事もいらない'],
  ['ターゲット', 'キッチンが狭い賃貸に住む、共働きの2人暮らし'],
  ['ツールと媒体', '縦動画で測ってもらい、公式サイトと売場で確かめてもらう'],
  ['コピー', 'シンクの横に、29cmありますか？']],
  { pastel: true, table: { y: 1.65, colW: [2.2, 8.09], rowH: 0.58 } });
s.addShape(pres.shapes.RECTANGLE, { x: X, y: 5.95, w: W - 0.6, h: 0.95, fill: { color: CYAN_T }, line: { color: CYAN_T } });
T(s, '効果は、動画の視聴完了率と保存数、公式サイトの寸法チェックの利用数、「#うちの29cm」の投稿数で確かめ、次の改善につなげる。', { x: X + 0.3, y: 6.1, w: W - 1.2, h: 0.7, color: TXT, valign: 'middle' });

// 17 出典
s = slide();
head(s, '数字と事実の出典は、次の10件である');
const list = [
  'パナソニック プレスリリース（2026年8月5日）NP-TSP2 発売　prtimes.jp/main/html/rd/p/000006815.000003442.html',
  'GetNavi web NP-TSP2 紹介記事（実売予想価格）　getnavi.jp/appliances/1111188/',
  'パナソニック 定額利用サービス NP-TSP2　panasonic.jp/subscription/products/dish/tsp2.html',
  'パナソニック「いい夫婦の日」調査（2026年11月）　panasonic.jp/topics/2026/11/000001263.html',
  'PRESIDENT Online（内閣府「消費動向調査」2025年3月の普及率を引用）　president.jp/articles/-/92954',
  '小学館 DIME 食洗機に関する調査記事　dime.jp/genre/1952713/',
  '労働政策研究・研修機構「専業主婦世帯と共働き世帯」　jil.go.jp/kokunai/statistics/timeseries/html/g0212.html',
  '総務省「令和6年度 情報通信メディアの利用時間と情報行動に関する調査」　soumu.go.jp/menu_news/s-news/01iicp01_02000125.html',
  '価格.com シロカ SS-MA351　review.kakaku.com/review/K0001434239/',
  'GetNavi web シロカ 自動給水式食洗機 発売記事　getnavi.jp/homeappliances/724376',
];
T(s, list.map((t, i) => ({ text: `${i + 1}．${t}`, options: { breakLine: i < list.length - 1 } })), { x: X, y: 1.65, w: W - 0.4, h: 5.2, fontSize: 11, lineSpacingMultiple: 1.6 });
T(s, '価格と仕様は各記事の掲載時点のもの。閲覧日は2026年12月。', { x: X, y: 7.0, w: W, h: 0.4, fontSize: 10.5, color: MUT });

pres.writeFile({ fileName: process.argv[2] }).then(f => console.log('wrote', f));
