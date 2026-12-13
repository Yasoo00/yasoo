import re, sys, os
src, out_svg, out_html = sys.argv[1], sys.argv[2], sys.argv[3]
W, H, GAP = 595.303937, 841.889764, 60
pages = []
for n in range(1, 8):
    s = open(os.path.join(src, f'صفحة_{n}.svg'), encoding='utf-8').read()
    s = re.sub(r'^<\?xml[^>]*>\s*', '', s)
    pre = f'p{n}-'
    s = re.sub(r'\bid="([^"]+)"', lambda m: f'id="{pre}{m.group(1)}"', s)
    s = re.sub(r'href="#([^"]+)"', lambda m: f'href="#{pre}{m.group(1)}"', s)
    s = re.sub(r'url\(#([^)]+)\)', lambda m: f'url(#{pre}{m.group(1)})', s)
    inner = re.sub(r'^<svg[^>]*>', '', s.strip()); inner = re.sub(r'</svg>\s*$', '', inner)
    pages.append((s.strip(), inner))
# single SVG: pages side by side, page 1 on the right (RTL reading order)
total_w = 7 * W + 6 * GAP
parts = [f'<?xml version="1.0" encoding="UTF-8"?>\n<svg xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink" width="{total_w}" height="{H}" viewBox="0 0 {total_w} {H}">']
for i, (_, inner) in enumerate(pages):
    x = (6 - i) * (W + GAP)
    parts.append(f'<g id="page-{i+1}" transform="translate({x} 0)">{inner}</g>')
parts.append('</svg>')
open(out_svg, 'w', encoding='utf-8').write('\n'.join(parts))
# HTML for printing a 7-page vector PDF
html = ['<!DOCTYPE html><html><head><meta charset="utf-8"><style>@page{size:A4;margin:0}html,body{margin:0;padding:0}.pg{width:210mm;height:297mm;page-break-after:always;overflow:hidden}.pg:last-child{page-break-after:auto}.pg svg{width:210mm;height:297mm;display:block}</style></head><body>']
for full, _ in pages:
    html.append(f'<div class="pg">{full}</div>')
html.append('</body></html>')
open(out_html, 'w', encoding='utf-8').write(''.join(html))
