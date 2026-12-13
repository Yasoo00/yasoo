# مصدر تقرير شرفات البساتين — التقرير الدوري (5)

- `make.js` — يبني ملف Word (`node make.js out.docx`) باستخدام مكتبة docx. الصور في `img/`.
- تحويل PDF: `soffice --headless --convert-to pdf out.docx` (يجب تثبيت خطي thmanyah serif display Medium و Tajawal).
- `editable.py` + `combine.py` — تحويل الـ PDF إلى SVG بنص حي قابل للتعديل في Illustrator:
  1. `pdftocairo -svg` لكل صفحة إلى مجلد (صفحة_1.svg ... صفحة_7.svg)
  2. `python3 editable.py out.pdf make.js <مجلد_svg> <مجلد_الناتج>`
  3. `python3 combine.py <مجلد_الناتج> all.svg all.html`

ملاحظات: العربي بخط ثمانية (thmanyah serif display Med)، الإنجليزي والأرقام بخط Tajawal.
خط ثمانية غير مرفق هنا بسبب رخصته — يُثبَّت من الموقع الرسمي.
