#!/usr/bin/env python3
"""31 Dec 2026 (OF-60): the files of many.live.mjs, made up here (python-docx, openpyxl, python-pptx, Pillow). Usage: make-files.py <folder>"""
import io, sys
from pathlib import Path
import docx, openpyxl, pptx
from docx.shared import Cm
from openpyxl.drawing.image import Image as XImage
from PIL import Image, ImageDraw
from pptx.util import Cm as PCm

out = Path(sys.argv[1]); out.mkdir(parents=True, exist_ok=True)

def picture(colour):
    im = Image.new('RGB', (420, 260), colour); d = ImageDraw.Draw(im)
    for i in range(0, 420, 14): d.line((i, 0, 420 - i, 260), fill=(i % 255, 90, 200), width=3)
    b = io.BytesIO(); im.save(b, 'PNG'); b.seek(0); return b

# A very long document: 6,000 paragraphs, about 250 pages.
d = docx.Document()
for i in range(6000):
    if i % 40 == 0: d.add_heading(f'Chapter {i // 40 + 1}', 1)
    else: d.add_paragraph(f'Paragraph {i}. The goods were checked, counted and packed for the customer on the agreed day, and the list was signed by both.')
d.save(out / 'long.docx')

# Tables and pictures between text.
d = docx.Document(); d.add_heading('Offer with pictures', 0); d.add_paragraph('Opening words.')
d.add_picture(picture('white'), width=Cm(7)); d.add_paragraph('Under the first picture.')
t = d.add_table(rows=5, cols=4); t.style = 'Table Grid'
for r in range(5):
    for c in range(4): t.cell(r, c).text = f'R{r + 1}C{c + 1}'
d.add_paragraph('Between table and picture.'); d.add_picture(picture('yellow'), width=Cm(9))
t = d.add_table(rows=3, cols=2); t.style = 'Table Grid'
for r in range(3):
    for c in range(2): t.cell(r, c).text = f'S{r + 1}{c + 1}'
d.add_paragraph('Closing words.')
d.save(out / 'mixed.docx')

# A very long sheet: 20,000 rows of 8 columns with a formula in each row.
w = openpyxl.Workbook(); s = w.active; s.title = 'Sales'
s.append(['No', 'Customer', 'City', 'Pieces', 'Price', 'Total', 'Note', 'Paid'])
for i in range(2, 20002): s.append([i - 1, f'Customer {i % 731}', ['London', 'Dubai', 'Mumbai', 'Paris'][i % 4], i % 17 + 1, round(i % 97 * 1.25, 2), f'=D{i}*E{i}', f'note {i}', 'yes' if i % 3 else 'no'])
w.save(out / 'long.xlsx')

# A small table with a sum, a second sheet, a picture.
w = openpyxl.Workbook(); s = w.active; s.title = 'Stock'
s.append(['Item', 'Pieces', 'Price', 'Value'])
for i in range(2, 12): s.append([f'Item {12 - i}', i, 10, f'=B{i}*C{i}'])
s['A12'] = 'Sum'; s['D12'] = '=SUM(D2:D11)'; s.add_image(XImage(picture('white')), 'G2')
w.create_sheet('Second').append(['Of Stock', "=Stock!D12"])
w.save(out / 'mixed.xlsx')

# Slides with a title, text, a table and pictures; and a long talk of 80 slides.
def talk(n, name):
    p = pptx.Presentation(); p.slide_width, p.slide_height = PCm(33.867), PCm(19.05)
    for i in range(n):
        s = p.slides.add_slide(p.slide_layouts[5]); s.shapes.title.text = f'Slide {i + 1}'
        b = s.shapes.add_textbox(PCm(2), PCm(5), PCm(12), PCm(3)); b.text_frame.text = f'Text of slide {i + 1}'
        if i % 2 == 0: s.shapes.add_picture(picture('white'), PCm(20), PCm(5), width=PCm(9))
        else:
            t = s.shapes.add_table(3, 3, PCm(18), PCm(6), PCm(13), PCm(5)).table
            for r in range(3):
                for c in range(3): t.cell(r, c).text = f'T{r + 1}{c + 1}'
    p.save(out / name)
talk(4, 'mixed.pptx'); talk(80, 'long.pptx')
