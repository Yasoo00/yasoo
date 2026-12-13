"""Build Illustrator-editable SVG pages: vector art from the outlined SVGs,
with every text line re-inserted as live <text> using the report's source strings."""
import re, sys, os, unicodedata
from collections import Counter
from xml.sax.saxutils import escape
import pymupdf

PDF, MAKEJS, SVGDIR, OUTDIR = sys.argv[1:5]
os.makedirs(OUTDIR, exist_ok=True)

# ---------- source strings ----------
js = open(MAKEJS, encoding='utf-8').read()
src = set()
for m in re.finditer(r"'([^'\n]+)'", js):
    s = m.group(1)
    if re.search(r'[؀-ۿ]', s) or re.fullmatch(r'[\w@.\s]+', s) and re.search(r'\d{3,}|@', s):
        src.add(s.strip())
src = sorted(src, key=len, reverse=True)
CENTER = set(re.findall(r"cp\('([^']+)'", js)) | set(re.findall(r"kpi\('([^']+)', '([^']+)'\)", js) and
         [x for pair in re.findall(r"kpi\('([^']+)', '([^']+)'\)", js) for x in pair]) | \
         set(re.findall(r"step\('([^']+)'", js))
LEFT = {'مشروع شرفات البساتين', 'التقرير الدوري رقم (5) — ديسمبر 2026'}  # header, visually left

def norm(s):
    s = unicodedata.normalize('NFKC', s)
    return [c for c in s if ('ء' <= c <= 'ي') or c.isascii() and c.isalnum()]

# index: for each source string, token list with letter counters
index = []
for s in src:
    toks = s.split(' ')
    index.append((s, toks, [Counter(norm(t)) for t in toks], [len(norm(t)) for t in toks]))

def find_sub(letters):
    target = Counter(letters); n = len(letters)
    if n == 0: return None
    for s, toks, cnts, lens in index:
        if sum(lens) == n and sum(cnts, Counter()) == target:
            return s
    for s, toks, cnts, lens in index:
        for i in range(len(toks)):
            tot = 0; c = Counter()
            for j in range(i, len(toks)):
                tot += lens[j]
                if tot > n: break
                c += cnts[j]
                if tot == n and c == target:
                    return ' '.join(toks[i:j + 1]).strip()
    return None

def find_fuzzy(letters, slack=3):
    target = Counter(letters); n = len(letters)
    if n < 4: return None
    best = None
    for s, toks, cnts, lens in index:
        for i in range(len(toks)):
            tot = 0; c = Counter()
            for j in range(i, len(toks)):
                tot += lens[j]
                if tot > n + slack: break
                c += cnts[j]
                if tot >= n and not (target - c):
                    extra = tot - n
                    if best is None or extra < best[0]:
                        best = (extra, ' '.join(toks[i:j + 1]).strip())
                    break
    return best[1] if best else None

LATIN = re.compile(r'([A-Za-z0-9@._:/+%-]+(?:[ ][A-Za-z0-9@._:/+%-]+)*)')
def is_ar_font(f): return 'thmanyah' in f.lower()

def font_attrs(span):
    f = span['font']
    if is_ar_font(f):
        return "font-family=\"'thmanyahserifdisplay-Medium', 'thmanyah serif display'\" font-weight=\"500\""
    if 'Bold' in f:
        return "font-family=\"'Tajawal-Bold', 'Tajawal'\" font-weight=\"700\""
    if 'Tajawal' in f:
        return "font-family=\"'Tajawal-Regular', 'Tajawal'\" font-weight=\"400\""
    return "font-family=\"'Tajawal-Regular', 'Tajawal'\" font-weight=\"400\""

def style(span):
    c = span['color']
    return f'{font_attrs(span)} font-size="{span["size"]:.2f}" fill="#{c:06X}"'

doc = pymupdf.open(PDF)
report = []
for pno in range(len(doc)):
    page = doc[pno]
    svg = open(os.path.join(SVGDIR, f'صفحة_{pno + 1}.svg'), encoding='utf-8').read()
    # strip outlined glyphs (keep images & shapes)
    svg = re.sub(r'<use xlink:href="#glyph-[^"]*"[^>]*/>', '', svg)
    texts = []
    allspans = [sp for b in page.get_text('dict')['blocks'] for l in b.get('lines', []) for sp in l['spans'] if sp['text'].strip()]
    # cluster spans into visual lines: same baseline (+-2.5pt) and horizontally contiguous
    def short(sp): return len(norm(sp['text'])) <= 2 and is_ar_font(sp['font'])
    allspans.sort(key=lambda s: (round(s['origin'][1]), s['bbox'][0]))
    rows = []
    for sp in [x for x in allspans if not short(x)]:
        y = sp['origin'][1]
        row = next((r for r in rows if abs(r['y'] - y) <= 2.5 and abs(r['size'] - sp['size']) < 12), None)
        if row is None:
            row = {'y': y, 'size': sp['size'], 'spans': []}; rows.append(row)
        row['spans'].append(sp)
    for sp in [x for x in allspans if short(x)]:
        cy = (sp['bbox'][1] + sp['bbox'][3]) / 2; cx = (sp['bbox'][0] + sp['bbox'][2]) / 2
        best = None
        for r in rows:
            top = min(t['bbox'][1] for t in r['spans']) - 3; bot = max(t['bbox'][3] for t in r['spans']) + 3
            left = min(t['bbox'][0] for t in r['spans']) - 15; right = max(t['bbox'][2] for t in r['spans']) + 15
            if top <= cy <= bot and left <= cx <= right:
                d = abs(r['y'] - sp['origin'][1])
                if best is None or d < best[0]: best = (d, r)
        if best: best[1]['spans'].append(sp)
        else: rows.append({'y': sp['origin'][1], 'size': sp['size'], 'spans': [sp]})
    lines = []
    for r in rows:
        ss = sorted(r['spans'], key=lambda s: s['bbox'][0])
        cur = [ss[0]]
        for sp in ss[1:]:
            gap = sp['bbox'][0] - max(t['bbox'][2] for t in cur)
            if gap > 1.6 * max(sp['size'], cur[-1]['size']):
                lines.append(cur); cur = [sp]
            else:
                cur.append(sp)
        lines.append(cur)
    for spans in lines:
        if True:
            x0 = min(s['bbox'][0] for s in spans); x1 = max(s['bbox'][2] for s in spans)
            big = max(t['size'] for t in spans)
            base = max(s['origin'][1] for s in spans if s['size'] == big)
            raw = ''.join(s['text'] for s in sorted(spans, key=lambda s: -s['bbox'][2]))
            if set(raw.strip()) <= set('━'):
                texts.append(f'<text x="{(x0+x1)/2:.2f}" y="{base:.2f}" text-anchor="middle" {style(spans[0])}>{raw.strip()}</text>')
                continue
            letters = norm(raw)
            styled_parts = None
            if all(c.isascii() for c in letters):
                line = ''.join(sp['text'] for sp in sorted(spans, key=lambda s: s['bbox'][0])).strip()
            else:
                line = find_sub(letters) or find_fuzzy(letters)
            if line is None:
                # fallback: group spans by script, right-to-left visual order == logical order
                groups = []
                for s in sorted(spans, key=lambda s: -s['bbox'][2]):
                    k = (s['font'], round(s['size'], 1), s['color'])
                    if groups and groups[-1][0] == k: groups[-1][1].append(s)
                    else: groups.append([k, [s]])
                parts = []
                for k, ss in groups:
                    t = ''.join(s['text'] for s in sorted(ss, key=lambda s: s['bbox'][0])) if not is_ar_font(k[0]) else None
                    if is_ar_font(k[0]):
                        g = norm(''.join(s['text'] for s in ss)); t = find_sub(g) or find_fuzzy(g) or ''.join(s['text'] for s in ss)
                    parts.append((t.strip(), ss[0]))
                parts = [p for p in parts if p[0]]
                line = ' '.join(p[0] for p in parts)
                styled_parts = parts
                report.append(f'p{pno+1} fallback: {line}')
            ar_span = next((s for s in spans if is_ar_font(s['font'])), spans[0])
            la_span = next((s for s in spans if not is_ar_font(s['font'])), ar_span)
            has_ar = bool(re.search(r'[؀-ۿ]', line))
            # anchor
            full_src = next((s for s in src if line in s), line)
            if full_src in CENTER or line in CENTER:
                anchor, x = 'middle', (x0 + x1) / 2
            elif full_src in LEFT or (not has_ar and x1 < 120):
                anchor, x = ('end' if has_ar else 'start'), x0
            else:
                anchor, x = ('start' if has_ar else 'end'), x1
            direction = 'rtl' if has_ar else 'ltr'
            segs = [s for s in LATIN.split(line) if s]
            if styled_parts and len(styled_parts) > 1:
                attrs = style(styled_parts[0][1])
                body = ' '.join(f'<tspan {style(sp)}>{escape(t)}</tspan>' for t, sp in styled_parts)
            elif len(segs) == 1:
                sp = la_span if LATIN.fullmatch(line) else ar_span
                body = escape(line); attrs = style(sp)
            else:
                attrs = style(ar_span)
                body = ''.join(
                    f'<tspan {style(la_span)}>{escape(s)}</tspan>' if LATIN.fullmatch(s) else escape(s)
                    for s in segs)
            texts.append(f'<text x="{x:.2f}" y="{base:.2f}" text-anchor="{anchor}" direction="{direction}" '
                         f'unicode-bidi="embed" xml:space="preserve" {attrs}>{body}</text>')
    layer = '<g id="text-layer">\n' + '\n'.join(texts) + '\n</g>\n'
    svg = svg.replace('</svg>', layer + '</svg>')
    open(os.path.join(OUTDIR, f'صفحة_{pno + 1}.svg'), 'w', encoding='utf-8').write(svg)
    report.append(f'page {pno+1}: {len(texts)} text lines')
print('\n'.join(report))
