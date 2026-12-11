"""Fixture generator for the M0 POC (python-docx). Usage: make_fixtures.py <outdir>
fixture.docx: 30 paragraphs; paragraph 5 is one sentence split over 4 differently formatted runs.
big.docx: ~1500 paragraphs of 5 runs each (about 100 pages)."""
import sys, os
from docx import Document
from docx.shared import RGBColor, Pt

out = sys.argv[1]

def split_runs(p, parts):
    fmt = [dict(bold=True), dict(italic=True), dict(color=RGBColor(200, 0, 0)), dict(size=Pt(14)), {}]
    for i, t in enumerate(parts):
        r = p.add_run(t)
        f = fmt[i % len(fmt)]
        r.bold = f.get('bold'); r.italic = f.get('italic')
        if 'color' in f: r.font.color.rgb = f['color']
        if 'size' in f: r.font.size = f['size']

d = Document()
d.add_heading('Fixture', 1)
for i in range(1, 31):
    if i == 5:
        split_runs(d.add_paragraph(), ['The quick ', 'brown fox ', 'jumps over ', 'the lazy ', 'dog today.'])
    elif i == 9:
        d.add_paragraph('Name\tValue\tNote')
    else:
        d.add_paragraph(f'Paragraph number {i} has its own distinct words alpha{i} beta{i} gamma{i}.')
t = d.add_table(rows=2, cols=2)
for r in range(2):
    for c in range(2):
        t.cell(r, c).text = f'cell {r}{c}'
d.add_paragraph('Last paragraph after the table.')
d.save(os.path.join(out, 'fixture.docx'))

b = Document()
for i in range(1500):
    p = b.add_paragraph()
    words = ' '.join(f'word{i}x{k}' for k in range(24))
    cuts = [0, 40, 90, 140, 200, len(words)]
    split_runs(p, [words[cuts[k]:cuts[k + 1]] for k in range(5)])
b.save(os.path.join(out, 'big.docx'))

# special.docx: one of each shape the refusal tests need (paragraph indexes are asserted in the tests by content).
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
s = Document()
s.add_paragraph('Intro paragraph with some words.')
host = s.add_paragraph('Textbox host paragraph. ')
host._p.append(parse_xml(
    '<w:r %s xmlns:v="urn:schemas-microsoft-com:vml"><w:pict><v:shape><v:textbox><w:txbxContent>'
    '<w:p><w:r><w:t>inner box text</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict></w:r>' % nsdecls('w')))
s.add_paragraph().add_run().add_tab()          # tabs-only paragraph
s.add_paragraph('Name\tValue\tNote')           # tabs between words
t = s.add_table(rows=1, cols=2)
t.cell(0, 0).text = 'only paragraph in this cell'
t.cell(0, 1).text = 'first paragraph of two'
t.cell(0, 1).add_paragraph('second paragraph of two')
s.add_paragraph('Paragraph before the section break.')
s.add_section()                                # puts a <w:sectPr> into a new (empty) paragraph
s.add_paragraph('Last paragraph, new section.')
s.save(os.path.join(out, 'special.docx'))
