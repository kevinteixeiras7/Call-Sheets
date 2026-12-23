"""Turn the Seventy7 London call sheet template into a tokenised template.

usage: make-template.py "S7_Call_Sheet_LDN_Template.docx" public/assets/call-sheet-template.docx

Highlighted placeholder text becomes {{tokens}}; table rows that repeat
(crew, talent, client contacts, schedule) keep one template row whose
cells hold {{crew.label}} style tokens. The black "Client Logo to go here"
picture in the header becomes an empty picture named ClientLogo. The
browser fills all of these in (public/docx.js).
"""
import copy, struct, sys, zipfile, zlib
from lxml import etree

SRC, OUT = sys.argv[1], sys.argv[2]
W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'
R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
NS = {'w': W, 'wp': WP, 'a': A}
q = lambda t: '{%s}%s' % (W, t)

z = zipfile.ZipFile(SRC)
doc = etree.fromstring(z.read('word/document.xml'))
body = doc.find('w:body', NS)


def text_of(el):
    return ''.join(el.xpath('.//w:t/text()', namespaces=NS))


def set_runs(p, parts, model=None):
    """Replace a paragraph's text runs. parts: [(text, superscript)].

    Formatting comes from the first highlighted run (or the first run),
    minus the highlight. Runs holding breaks or pictures are kept.
    """
    runs = [r for r in p.iter(q('r')) if r.find('w:t', NS) is not None]
    hl = [r for r in runs if r.find('w:rPr/w:highlight', NS) is not None]
    model = model if model is not None else (hl or runs)[0]
    rpr = model.find('w:rPr', NS)
    rpr = copy.deepcopy(rpr) if rpr is not None else etree.Element(q('rPr'))
    for tag in ('highlight', 'vertAlign'):
        for e in rpr.findall('w:' + tag, NS):
            rpr.remove(e)
    for r in runs:
        r.getparent().remove(r)
    for tag in ('proofErr', 'bookmarkStart', 'bookmarkEnd'):
        for e in p.findall('w:' + tag, NS):
            p.remove(e)
    for text, sup in parts:
        r = etree.SubElement(p, q('r'))
        props = copy.deepcopy(rpr)
        if sup:
            raised = etree.Element(q('vertAlign'))
            raised.set(q('val'), 'superscript')
            lang = props.find('w:lang', NS)
            props.append(raised) if lang is None else lang.addprevious(raised)
        r.append(props)
        t = etree.SubElement(r, q('t'))
        t.text = text
        t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')


set_para = lambda p, text, model=None: set_runs(p, [(text, False)], model)


def keep_next(p):
    """Keep a paragraph on the same page as the one after it."""
    ppr = p.find('w:pPr', NS)
    if ppr is None:
        ppr = etree.Element(q('pPr'))
        p.insert(0, ppr)
    if ppr.find('w:keepNext', NS) is None:
        style = ppr.find('w:pStyle', NS)
        ppr.insert(0 if style is None else 1, etree.Element(q('keepNext')))


paras = list(body.iter(q('p')))


def one(start, exact=False):
    found = [p for p in paras if (text_of(p).strip() == start if exact else text_of(p).strip().startswith(start))]
    assert found, start
    return found[0]


tables = body.findall('.//w:tbl', NS)


def table_with(text):
    for tbl in tables:
        if text in text_of(tbl):
            return tbl
    raise KeyError(text)


def value_cell(tbl, label):
    """The first paragraph of the value cell on the row with this label."""
    for tr in tbl.findall('w:tr', NS):
        cells = tr.findall('w:tc', NS)
        if text_of(cells[0]).strip() == label:
            return cells[1].find('w:p', NS)
    raise KeyError(label)


# Shoot details
set_para(one('Shoot brief/title'), '{{title}}')
shoot = table_with('Location')
set_runs(value_cell(shoot, 'Date'), [('{{dateDay}}', False), ('{{dateOrdinal}}', True), (' {{dateMonthYear}}', False)])
for label, token in [('Location', 'location'), ('Studio', 'studio'), ('Contact', 'contact')]:
    set_para(value_cell(shoot, label), '{{%s}}' % token)

# Call times
calls = next(t for t in tables if [text_of(tr.find('w:tc', NS)).strip() for tr in t.findall('w:tr', NS)] == ['Crew', 'Talent', 'Client'])
for label, token in [('Crew', 'callCrew'), ('Talent', 'callTalent'), ('Client', 'callClient')]:
    set_para(value_cell(calls, label), '{{%s}}' % token)
set_para(calls.findall('w:tr', NS)[2].find('w:tc', NS).find('w:p', NS), '{{callClientLabel}}')

set_para(one('CLIENT:', exact=True), '{{clientHeading}}')

# Shoot notes
notes = table_with('Catering')
set_para(value_cell(notes, 'Catering'), '{{catering}}')
set_para(value_cell(notes, 'Wrap'), '{{wrap}}')
set_para(one('Nearest Police'), 'Nearest Police: {{police}}')


def make_repeat(tbl, template_tr, cells):
    """Keep one row; cells is a list per column of tokens per paragraph."""
    for tr in tbl.findall('w:tr', NS):
        if tr is not template_tr:
            tbl.remove(tr)
    for tc, tokens in zip(template_tr.findall('w:tc', NS), cells):
        col = tc.findall('w:p', NS)
        while len(col) < len(tokens):
            extra = copy.deepcopy(col[-1])
            col[-1].addnext(extra)
            col.append(extra)
        model = next(r for r in col[0].iter(q('r')) if r.find('w:t', NS) is not None)
        for p, token in zip(col, tokens):
            has_text = any(r.find('w:t', NS) is not None for r in p.iter(q('r')))
            set_para(p, token, None if has_text else model)
        for p in col[len(tokens):]:
            tc.remove(p)


def row_with(tbl, text):
    return next(tr for tr in tbl.findall('w:tr', NS) if text in text_of(tr))


crew = table_with('Photographer')
make_repeat(crew, row_with(crew, 'Production'), [['{{crew.label}}'], ['{{crew.name}}', '{{crew.detail}}']])
talent = table_with('Agency')
make_repeat(talent, row_with(talent, 'Agency'), [['{{talent.label}}', '{{talent.detail}}'], ['{{talent.name}}']])
client = table_with('Role')
make_repeat(client, row_with(client, 'Role'), [['{{client.label}}'], ['{{client.name}}', '{{client.detail}}']])
sched = table_with('Studio open')
make_repeat(sched, row_with(sched, 'Lunch'), [['{{schedule.time}}'], ['{{schedule.activity}}']])

# Sheets are longer or shorter than the template, so stop headings and the
# schedule from being split across two pages.
for start in ('CREW:', 'TALENT:', '{{clientHeading}}', 'POINT OF CONTACT:', 'For any questions or issues', 'SHOOT DAY SCHEDULE', 'SHOOT NOTES'):
    keep_next(one(start))
for p in sched.iter(q('p')):
    keep_next(p)

left = [text_of(r) for r in doc.iter(q('r')) if r.find('w:rPr/w:highlight', NS) is not None and text_of(r).strip()]
assert not left, 'highlighted text without a token: %r' % left

# The client logo is the right-hand picture in the header.
header = etree.fromstring(z.read('word/header1.xml'))
rels = etree.fromstring(z.read('word/_rels/header1.xml.rels'))
anchor = max(header.iter('{%s}anchor' % WP), key=lambda a: int(a.find('wp:positionH/wp:posOffset', NS).text))
anchor.find('wp:docPr', NS).set('name', 'ClientLogo')
rel_id = anchor.find('.//a:blip', NS).get('{%s}embed' % R)
rel = next(r for r in rels if r.get('Id') == rel_id)
placeholder = 'word/' + rel.get('Target')
rel.set('Target', 'media/client-logo.png')


def chunk(kind, data):
    return struct.pack('>I', len(data)) + kind + data + struct.pack('>I', zlib.crc32(kind + data))


blank = b'\x89PNG\r\n\x1a\n' + chunk(b'IHDR', struct.pack('>IIBBBBB', 1, 1, 8, 6, 0, 0, 0)) + chunk(b'IDAT', zlib.compress(bytes(5))) + chunk(b'IEND', b'')

xml = lambda el: etree.tostring(el, xml_declaration=True, encoding='UTF-8', standalone=True)
changed = {'word/document.xml': xml(doc), 'word/header1.xml': xml(header), 'word/_rels/header1.xml.rels': xml(rels)}
with zipfile.ZipFile(OUT, 'w', zipfile.ZIP_DEFLATED) as out:
    for item in z.infolist():
        if item.filename != placeholder:
            out.writestr(item, changed.get(item.filename, z.read(item.filename)))
    out.writestr('word/media/client-logo.png', blank)
print('ok', OUT)
