const fs = require('fs');
const path = require('path');
const {
  Document, Packer, Paragraph, TextRun, ImageRun, Table, TableRow, TableCell,
  WidthType, BorderStyle, ShadingType, AlignmentType, VerticalAlign, Header, Footer,
  PageNumber, PageBreak, HorizontalPositionRelativeFrom, VerticalPositionRelativeFrom, TextWrappingType, TableLayoutType, HeightRule, ExternalHyperlink,
} = require('docx');

const IMG = path.join(__dirname, 'img');
const img = (f) => fs.readFileSync(path.join(IMG, f));

// Brand palette (taken from the Shurfat logo brown + the report's copper accent)
const BROWN = '552E1B';
const COPPER = 'B5562B';
const SAND = 'F6EFE7';
const SAND2 = 'EADCCB';
const INK = '2E211A';
const MUTED = '7A6A5F';
const WHITE = 'FFFFFF';
const FONT = 'Tajawal';

const PAGE_W = 11906, PAGE_H = 16838, MARGIN = 1020; // A4, ~18 mm margins
const CW = PAGE_W - 2 * MARGIN; // content width in DXA
const PX = (dxa) => Math.round(dxa / 15); // DXA -> px (96 dpi)

const none = { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' };
const noBorders = { top: none, bottom: none, left: none, right: none, insideHorizontal: none, insideVertical: none };
const cellNoBorders = { top: none, bottom: none, left: none, right: none };

// ---------- text helpers ----------
const AR = 'thmanyah serif display Med';
// Arabic text -> Thmanyah Sans; Latin letters & digits -> Tajawal (separate LTR runs)
const LATIN = /([A-Za-z0-9@._:\/+%-]+(?:[ ][A-Za-z0-9@._:\/+%-]+)*)/;
function run(text, o = {}) {
  const base = { size: o.size || 21, bold: !!o.bold, color: o.color || INK };
  const parts = text.split(LATIN).filter((x) => x !== '');
  const runs = parts.map((t) => /[A-Za-z0-9]/.test(t) && LATIN.test(t) && t.match(LATIN)[0] === t
    ? new TextRun({ ...base, text: t, font: { ascii: FONT, hAnsi: FONT, cs: FONT, eastAsia: FONT } })
    : new TextRun({ ...base, bold: false, text: t, rightToLeft: true, font: { ascii: AR, hAnsi: AR, cs: AR, eastAsia: AR } }));
  return runs;
}
function p(children, o = {}) {
  if (typeof children === 'string') children = [run(children, o)];
  children = children.flat();
  return new Paragraph({
    bidirectional: true,
    alignment: o.align || AlignmentType.START,
    spacing: { before: o.before ?? 0, after: o.after ?? 120, line: o.line ?? 300 },
    keepNext: !!o.keepNext,
    pageBreakBefore: !!o.pageBreakBefore,
    keepLines: true,
    border: o.border,
    indent: o.indent,
    children,
  });
}
const spacer = (after = 120) => new Paragraph({ spacing: { before: 0, after, line: 200 }, children: [] });

function picture(file, wPx, hPx, type = 'jpg') {
  return new ImageRun({ type, data: img(file), transformation: { width: wPx, height: hPx } });
}
function figure(file, wPx, hPx, type = 'jpg', align = AlignmentType.CENTER) {
  return new Paragraph({ alignment: align, spacing: { before: 0, after: 80 }, keepNext: true, children: [picture(file, wPx, hPx, type)] });
}
function caption(text) {
  return p([run(text, { size: 17, color: MUTED })], { align: AlignmentType.START, after: 200, line: 260 });
}

function cell(children, o = {}) {
  return new TableCell({
    width: { size: o.w, type: WidthType.DXA },
    borders: o.borders || cellNoBorders,
    shading: o.fill ? { fill: o.fill, type: ShadingType.CLEAR, color: 'auto' } : undefined,
    margins: o.margins || { top: 0, bottom: 0, left: 0, right: 0 },
    verticalAlign: o.v || VerticalAlign.TOP,
    columnSpan: o.span,
    children,
  });
}
function table(rows, widths, o = {}) {
  return new Table({
    width: { size: widths.reduce((a, b) => a + b, 0), type: WidthType.DXA },
    columnWidths: widths,
    layout: TableLayoutType.FIXED,
    visuallyRightToLeft: true,
    borders: o.borders || noBorders,
    rows,
  });
}

// ---------- reusable blocks ----------
function sectionHead(num, title, sub, brk = true) {
  return [
    p([run(num, { size: 52, bold: true, color: COPPER }), run('   ' + title, { size: 34, bold: true, color: BROWN })],
      { align: AlignmentType.START, before: 120, after: 40, line: 360, keepNext: true, pageBreakBefore: brk }),
    p([run(sub, { size: 20, color: MUTED })], {
      align: AlignmentType.START, after: 220, keepNext: true,
      border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: SAND2, space: 8 } },
    }),
  ];
}

function callout(title, body) {
  const thick = { style: BorderStyle.SINGLE, size: 36, color: COPPER };
  return table([
    new TableRow({ children: [cell([
      p([run(title, { size: 24, bold: true, color: BROWN })], { align: AlignmentType.START, after: 80, keepNext: true }),
      p([run(body, { size: 20 })], { after: 0 }),
    ], { w: CW, fill: SAND, borders: { top: none, bottom: none, left: none, right: thick },
      margins: { top: 200, bottom: 200, left: 280, right: 280 } })] }),
  ], [CW]);
}

// 2x2 photo grid with title + description under each photo
function photoGrid(items) {
  const gap = 300;
  const colW = (CW - gap) / 2;
  const wPx = PX(colW), hPx = Math.round(wPx * 3 / 4);
  const tile = (it) => cell([
    new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 100 }, children: [picture(it.f, wPx, hPx)] }),
    p([run(it.t, { size: 22, bold: true, color: BROWN })], { align: AlignmentType.START, after: 30 }),
    p([run(it.d, { size: 18, color: MUTED })], { align: AlignmentType.START, after: 0, line: 260 }),
  ], { w: colW, margins: { top: 0, bottom: 260, left: 0, right: 0 } });
  const gapCell = () => cell([new Paragraph({ children: [] })], { w: gap });
  const rows = [];
  for (let i = 0; i < items.length; i += 2) {
    rows.push(new TableRow({ cantSplit: true, children: [tile(items[i]), gapCell(), tile(items[i + 1])] }));
  }
  return table(rows, [colW, gap, colW]);
}


// full-page sand texture, anchored behind text (placed in every header)
const bgPara = () => new Paragraph({ spacing: { after: 0, line: 20 }, children: [new ImageRun({
  type: 'jpg', data: img('texture.jpg'), transformation: { width: 794, height: 1123 },
  floating: {
    horizontalPosition: { relative: HorizontalPositionRelativeFrom.PAGE, offset: 0 },
    verticalPosition: { relative: VerticalPositionRelativeFrom.PAGE, offset: 0 },
    behindDocument: true, allowOverlap: true, wrap: { type: TextWrappingType.NONE },
  },
})] });
// ---------- header / footer ----------
const header = new Header({ children: [
  bgPara(),
  table([new TableRow({ children: [
    cell([new Paragraph({ bidirectional: true, alignment: AlignmentType.START, children: [picture('logo.png', 78, 49, 'png')] })],
      { w: CW / 2, v: VerticalAlign.CENTER }),
    cell([p([run('مشروع شرفات البساتين', { size: 17, bold: true, color: BROWN })], { align: AlignmentType.END, after: 0 }),
          p([run('التقرير الدوري رقم (5) — ديسمبر 2026', { size: 16, color: COPPER })], { align: AlignmentType.END, after: 0 })],
      { w: CW / 2, v: VerticalAlign.CENTER }),
  ] })], [CW / 2, CW / 2], { borders: { ...noBorders, bottom: { style: BorderStyle.SINGLE, size: 6, color: SAND2 } } }),
  spacer(60),
] });

const footer = new Footer({ children: [
  table([new TableRow({ children: [
    cell([p([run('شرفات التطوير العقاري', { size: 16, bold: true, color: BROWN }), run('  |  تحديثات شرفات البساتين', { size: 16, color: MUTED })],
      { align: AlignmentType.START, before: 100, after: 0 })], { w: CW * 0.7 }),
    cell([new Paragraph({ bidirectional: true, alignment: AlignmentType.END, spacing: { before: 100, after: 0 },
      children: [new TextRun({ children: [PageNumber.CURRENT], font: FONT, size: 18, bold: true, color: COPPER })] })], { w: CW * 0.3 }),
  ] })], [CW * 0.7, CW * 0.3], { borders: { ...noBorders, top: { style: BorderStyle.SINGLE, size: 6, color: SAND2 } } }),
] });

// ---------- page 1: cover ----------
const coverBand = table([
  new TableRow({ children: [cell([
    new Paragraph({ bidirectional: true, alignment: AlignmentType.START, spacing: { after: 260 }, children: [picture('logo_white.png', 150, 94, 'png')] }),
    p([run('  التقرير الدوري رقم (5)  ', { size: 20, bold: true, color: WHITE })], { align: AlignmentType.START, after: 120 }),
    p([run('مشروع شرفات البساتين', { size: 60, bold: true, color: WHITE })], { align: AlignmentType.START, after: 60, line: 400 }),
    p([run('تحديث الأعمال الميدانية — ديسمبر 2026', { size: 24, color: 'E9C9AE' })], { align: AlignmentType.START, after: 0 }),
  ], { w: CW, fill: BROWN, margins: { top: 380, bottom: 400, left: 440, right: 440 } })] }),
  new TableRow({ height: { value: 90, rule: HeightRule.EXACT }, children: [cell([new Paragraph({ children: [] })], { w: CW, fill: COPPER })] }),
], [CW]);

// make the report-number label read as a copper pill


const heroW = PX(CW), heroH = Math.round(heroW * 9 / 16);

const kpi = (n, label) => cell([
  p([run(n, { size: 44, bold: true, color: COPPER })], { align: AlignmentType.CENTER, after: 20, line: 360 }),
  p([run(label, { size: 18, color: MUTED })], { align: AlignmentType.CENTER, after: 0 }),
], { w: CW / 3, fill: SAND, v: VerticalAlign.CENTER, margins: { top: 200, bottom: 200, left: 100, right: 100 },
  borders: { ...cellNoBorders, left: { style: BorderStyle.SINGLE, size: 12, color: WHITE } } });

const kpis = table([new TableRow({ children: [
  kpi('272', 'خازوقًا منفذًا'), kpi('800 ملم', 'قطر الخازوق التصميمي'), kpi('15 مترًا', 'عمق التنفيذ الوارد بالتقرير'),
] })], [CW / 3, CW / 3, CW / 3]);

const page1 = [
  coverBand,
  spacer(200),
  p([run('من عمق الأرض، تتضح خطوات البناء', { size: 36, bold: true, color: BROWN })], { align: AlignmentType.START, after: 140, line: 380 }),
  p([run('عملاءنا الكرام،', { size: 22, bold: true, color: COPPER })], { align: AlignmentType.START, after: 60 }),
  p([run('نقدّر ثقتكم بشرفات، ويسعدنا إطلاعكم على آخر مستجدات مشروع شرفات البساتين، من خلال عرض الأعمال المنفذة بالصور والمخططات. كما نركز في هذا التقرير على تقدم أعمال الخوازيق المتداخلة، ونوضح دورها في تجهيز نطاق الإنشاء والمراحل التي تليها، لتبقى صورة العمل أمامكم واضحة.', { size: 21 })], { after: 240 }),
  figure('hero_wide.jpg', heroW, Math.round(heroW / 2.35)),
  caption('من الموقع: تنسيق أعمال الرفع وضخ الخرسانة وصب الخوازيق، كما توثّقها صور التقرير الفني.'),
  kpis,
  spacer(200),
  ...sectionHead('01', 'أين وصل العمل؟', 'ملخص ما تم تنفيذه حتى تاريخ التقرير.', false),
  p('يشير التقرير إلى تنفيذ الخوازيق المتداخلة، والعمل على تكسير رؤوسها حتى منسوب القطع التصميمي تمهيدًا لتنفيذ كمرة الربط. وتستمر مراجعة الاختبارات والملاحظات الفنية قبل اعتماد الانتقال إلى المراحل التالية.'),
  p('بدأت أعمال تفكيك محطة البنزين تمهيدًا لهدمها، قبل استكمال أعمال الحفر على كامل أرض المشروع.', { after: 0 }),
];

// ---------- page 2: 01 + 02 ----------
const planW = PX(CW), planH = Math.round(planW * 772 / 1627);
const secW = PX(CW * 0.66), secH = Math.round(secW * 866 / 1187);
const page2 = [
  ...sectionHead('02', 'الهندسة وراء المرحلة', 'المخططات تشرح كيف يتحول نطاق الموقع إلى منظومة تدعيم مترابطة.'),
  p('الخوازيق المتداخلة عناصر خرسانية تُنفذ متقاطعة لتشكّل جدارًا محيطًا بنطاق الإنشاء. ويساعد هذا الجدار، مع التدعيم المناسب، على مقاومة ضغط التربة وتقليل نفاذ المياه أثناء أعمال الحفر والمنشآت تحت الأرض.', { after: 220 }),
  figure('plan.png', planW, planH, 'png'),
  caption('01 — مخطط توزيع الخوازيق وترقيمها حول حدود الموقع، كما ورد في التقرير الفني.'),
];
const page2b = [
  figure('section.png', secW, secH, 'png'),
  caption('02 — مقطع هندسي يوضح الخازوق وتسليحه وكمرة الربط ومناسيبها.'),
];

// ---------- page 3: 03 ----------
const page3 = [
  ...sectionHead('03', 'قدرة تنفيذية تظهر في الموقع', 'معدات متخصصة، وتجهيز للتسليح، وتنسيق بين الحفر والرفع والصب.'),
  p('تُظهر الصور جوانب من تجهيز الموقع وتسلسل أعماله: الحفر بالمعدة المتخصصة، ومناولة العناصر بالرافعة، وتجهيز أقفاص التسليح. هذه التفاصيل تشرح حجم العمل الذي يسبق ظهور المبنى فوق الأرض.', { after: 260 }),
  photoGrid([
    { f: 'g1.jpg', t: 'الحفر بالمعدات المتخصصة', d: 'حفّارة خوازيق هيدروليكية مستخدمة في أعمال الحفر العميق.' },
    { f: 'g2.jpg', t: 'تنسيق المعدات في الموقع', d: 'رافعة ومعدات حفر ومركبات خدمة ضمن نطاق تنفيذ الخوازيق.' },
    { f: 'g3.jpg', t: 'تجهيز أقفاص التسليح', d: 'إعداد حديد التسليح قبل إدخاله في الحفر وصب الخرسانة.' },
    { f: 'g4.jpg', t: 'تشكيل حديد التسليح', d: 'معدات وطاقم عمل لتجهيز التسليح وفق متطلبات مرحلة الخوازيق.' },
  ]),
  callout('العمل سلسلة مترابطة', 'تحديد موضع الخازوق وحفره، ثم إنزال التسليح وصب الخرسانة، خطوات تتطلب تنسيقًا بين الفرق والمعدات. ويُسهم التوثيق الميداني في متابعة هذه الخطوات وربطها بمواقع التنفيذ.'),
  p([run('الصور من المرفق الفني للمشروع، وتعرض أعمالًا خلال المرحلة.', { size: 17, color: MUTED })], { align: AlignmentType.START, before: 100 }),
];

// ---------- page 4: 04 ----------
const page4 = [
  ...sectionHead('04', 'تفاصيل تُتابَع، وثقة تُبنى بالدليل', 'من الخرسانة الطازجة إلى العينات والاختبارات، لكل خطوة ما يوثّقها.'),
  p('يُبيّن التقرير الفني متابعة درجة حرارة الخرسانة واختبار الهبوط وأخذ عينات لاختبارات المقاومة. كما توثّق الصور أعمال الصب والعينات؛ وتُراجع نتائجها ضمن إجراءات التحقق الفني للمرحلة.', { after: 260 }),
  photoGrid([
    { f: 'q1.jpg', t: 'متابعة درجة حرارة الخرسانة', d: 'قياس ميداني للخرسانة الطازجة أثناء أعمال المرحلة.' },
    { f: 'q2.jpg', t: 'صب الخوازيق المسلحة', d: 'جانب من أعمال الصب في الموقع باستخدام مضخة الخرسانة.' },
    { f: 'q3.jpg', t: 'اختبار قابلية التشغيل', d: 'أدوات اختبار الهبوط المستخدم لفحص قوام الخرسانة الطازجة.' },
    { f: 'q4.jpg', t: 'توثيق عينات الخرسانة', d: 'عينات أسطوانية معدّة لاختبارات مقاومة الخرسانة.' },
  ]),
  callout('ماذا تعني هذه المتابعة للعميل؟', 'تعني أن تقدم العمل يُقرأ إلى جانب التحقق من متطلباته الفنية. وقد سجّل التقرير ملاحظات تنفيذية واختبارات تستلزم استكمال المراجعة والمعالجة.'),
];

// ---------- page 5: 05 timeline ----------
const STATUS_W = 2500, GAP_W = 240, BODY_W = CW - STATUS_W - GAP_W;
const step = (status, fill, color, title, body) => new TableRow({ cantSplit: true, children: [
  cell([p([run(status, { size: 19, bold: true, color })], { align: AlignmentType.CENTER, after: 0 })],
    { w: STATUS_W, fill, v: VerticalAlign.CENTER, margins: { top: 160, bottom: 160, left: 120, right: 120 } }),
  cell([new Paragraph({ children: [] })], { w: GAP_W }),
  cell([
    p([run(title, { size: 23, bold: true, color: BROWN })], { align: AlignmentType.START, after: 40 }),
    p([run(body, { size: 19, color: INK })], { align: AlignmentType.START, after: 0, line: 270 }),
  ], { w: BODY_W, v: VerticalAlign.CENTER, margins: { top: 160, bottom: 160, left: 120, right: 0 },
    borders: { ...cellNoBorders, bottom: { style: BorderStyle.SINGLE, size: 4, color: SAND2 } } }),
] });
const timeline = table([
  step('تم التنفيذ وفق التقرير', BROWN, WHITE, 'الخوازيق المتداخلة', 'تنفيذ 272 خازوقًا لتشكيل الجدار المحيط بنطاق الإنشاء.'),
  step('جارٍ عند إعداد التقرير', COPPER, WHITE, 'تهيئة رؤوس الخوازيق', 'تكسير الرؤوس حتى منسوب القطع التصميمي، تجهيزًا لأعمال كمرة الربط.'),
  step('المرحلة التالية', SAND2, BROWN, 'كمرة الربط والتدعيم', 'ربط الرؤوس واستكمال نظام تدعيم جوانب الحفر وفق التسلسل الفني المعتمد.'),
  step('مراحل لاحقة', SAND, MUTED, 'نزح المياه والأعمال تحت الأرض', 'تجهيز نطاق الإنشاء لأعمال التأسيس والمنشآت تحت الأرض، بحسب جاهزية التدعيم وحالة الموقع.'),
], [STATUS_W, GAP_W, BODY_W]);

const page5 = [
  ...sectionHead('05', 'مسار واضح للخطوات القادمة', 'نوضح المنجز والعمل الجاري وما يليه، دون اختزال مراحل المشروع.'),
  timeline,
  spacer(360),
  figure('site.jpg', heroW, heroH),
  caption('مشهد ميداني لأعمال الحفر والرفع ومناولة المواد في نطاق المشروع.'),
];

// ---------- page 6: site photos ----------
const pairGap = 300, pairW = (CW - pairGap) / 2;
const pW = PX(pairW), pH = Math.round(pW * 4 / 3 * 0.82);
const stW = PX(CW), stH = Math.round(stW / 2.2);
const pairCell = (f, t) => cell([
  new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 80 }, children: [picture(f, pW, Math.round(pW * 4 / 3))] }),
  p([run(t, { size: 17, color: MUTED })], { align: AlignmentType.START, after: 0 }),
], { w: pairW });
const page6 = [
  ...sectionHead('06', 'من الموقع: تفكيك المحطة وتجهيز الأرض', 'صور إضافية من التقرير السابق، توثّق أعمال الموقع وتفكيك محطة البنزين.'),
  table([new TableRow({ cantSplit: true, children: [
    pairCell('p1.jpg', 'أعمال الخوازيق وتجهيز نطاق الإنشاء.'),
    cell([new Paragraph({ children: [] })], { w: pairGap }),
    pairCell('p2.jpg', 'متابعة ميدانية أثناء أعمال صب الخرسانة.'),
  ] })], [pairW, pairGap, pairW]),
  spacer(240),
  figure('station.jpg', stW, stH),
  p([run('بدء تفكيك محطة البنزين تمهيدًا لهدمها قبل استكمال الحفر على كامل الأرض.', { size: 17, color: MUTED })], { align: AlignmentType.START, after: 20 }),
  p([run('تُظهر الصورة أعمال التفكيك؛ ولا تعني اكتمال هدم المحطة.', { size: 17, bold: true, color: COPPER })], { align: AlignmentType.START, after: 200 }),
];

// ---------- page 7: back cover (full brown page) ----------
const LIGHT = 'E9C9AE';
const brownBg = () => new Paragraph({ spacing: { after: 0, line: 20 }, children: [new ImageRun({
  type: 'png', data: img('brown.png'), transformation: { width: 794, height: 1123 },
  floating: {
    horizontalPosition: { relative: HorizontalPositionRelativeFrom.PAGE, offset: 0 },
    verticalPosition: { relative: VerticalPositionRelativeFrom.PAGE, offset: 0 },
    behindDocument: true, allowOverlap: true, wrap: { type: TextWrappingType.NONE },
  },
})] });
const C = AlignmentType.CENTER;
const cp = (t, o) => p([run(t, o)], { align: C, after: o.after ?? 0, before: o.before ?? 0, line: o.line ?? 300 });
const divider = (before, after) => new Paragraph({ alignment: C, spacing: { before, after }, children: [
  new TextRun({ text: '━━━━', font: FONT, size: 20, color: COPPER })] });

const colW = (CW - 400) / 2;
const vline = { style: BorderStyle.SINGLE, size: 6, color: '8A5A40' };
const backInfo = table([new TableRow({ cantSplit: true, children: [
  cell([
    cp('خدمة العملاء', { size: 20, color: LIGHT, after: 80 }),
    cp('920026466', { size: 44, bold: true, color: WHITE, line: 440, after: 60 }),
    cp('اختر الرقم 2 لخدمة العملاء', { size: 19, color: LIGHT }),
  ], { w: colW }),
  cell([new Paragraph({ children: [] })], { w: 400, borders: { ...cellNoBorders, left: vline } }),
  cell([
    cp('البريد الإلكتروني', { size: 20, color: LIGHT, after: 80 }),
    new Paragraph({ alignment: C, spacing: { after: 60, line: 440 }, children: [
      new ExternalHyperlink({ link: 'mailto:info@shurfat.com', children: [
        new TextRun({ text: 'info@shurfat.com', font: FONT, size: 36, bold: true, color: WHITE })] })] }),
  ], { w: colW }),
] })], [colW, 400, colW]);

const backCover = [
  new Paragraph({ alignment: C, spacing: { before: 1100, after: 0 }, children: [picture('logo_white.png', 210, 132, 'png')] }),
  divider(640, 600),
  cp('نبقى قريبين من مشروعكم', { size: 52, color: WHITE, line: 520, after: 240 }),
  cp('امتدادًا لتحديثاتنا السابقة عن إخلاء الموقع والحفر والتدعيم، نواصل مشاركة ما يُنجز في البساتين وشرح ما يليه. نؤمن بأن وضوح المعلومة والتوثيق والمتابعة المستمرة أساس العلاقة التي تجمعنا بكم.', { size: 24, color: LIGHT, line: 420 }),
  divider(700, 640),
  cp('للتواصل المباشر', { size: 24, color: 'E39A6C', after: 160 }),
  cp('رئيس مجلس الإدارة', { size: 24, color: LIGHT, after: 40 }),
  cp('محمد بن ناصر المالكي', { size: 48, color: WHITE, line: 520, after: 160 }),
  cp('0531200151', { size: 60, bold: true, color: WHITE, line: 560, after: 60 }),
  cp('اتصال فقط، من الساعة 4 إلى 8 مساءً', { size: 22, color: LIGHT }),
  divider(700, 700),
  backInfo,
  cp('مصدر بيانات التحديث وصوره ومخططاته: التقرير الفني رقم (4) لمشروع شرفات البساتين، المؤرخ 9 ديسمبر 2026. إصدار تقرير العملاء: 11 ديسمبر 2026.', { size: 16, color: 'B89A86', before: 1300, line: 260 }),
];

const doc = new Document({
  creator: 'شرفات التطوير العقاري',
  title: 'شرفات البساتين — التقرير الدوري (5) — ديسمبر 2026',
  styles: { default: { document: { run: { font: { ascii: FONT, hAnsi: FONT, cs: AR, eastAsia: AR }, size: 21, color: INK } } } },
  sections: [{
    properties: {
      titlePage: true,
      page: { size: { width: PAGE_W, height: PAGE_H }, margin: { top: 1250, bottom: 1000, left: MARGIN, right: MARGIN, header: 500, footer: 450 } },
    },
    headers: { default: header, first: new Header({ children: [bgPara()] }) },
    footers: { default: footer, first: new Footer({ children: [new Paragraph({ children: [] })] }) },
    children: [...page1, ...page2, ...page2b, ...page3, ...page4, ...page5, ...page6],
  }, {
    properties: { page: { size: { width: PAGE_W, height: PAGE_H }, margin: { top: 900, bottom: 600, left: MARGIN + 400, right: MARGIN + 400, header: 0, footer: 0 } } },
    headers: { default: new Header({ children: [brownBg()] }) },
    footers: { default: new Footer({ children: [new Paragraph({ children: [] })] }) },
    children: backCover,
  }],
});

Packer.toBuffer(doc).then((b) => {
  fs.writeFileSync(process.argv[2], b);
  console.log('written', process.argv[2]);
});
