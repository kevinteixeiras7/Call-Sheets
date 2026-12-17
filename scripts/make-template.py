"""Turn the Seventy7 call sheet template into a tokenised template.

Highlighted placeholder text becomes {{tokens}}; table rows that repeat
(crew, talent, client contacts, schedule) keep one template row whose
cells hold {{crew.label}} style tokens. The browser fills these in.
"""
import copy, sys, zipfile, shutil
from lxml import etree

SRC, OUT = sys.argv[1], sys.argv[2]
W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
NS = {'w': W}
q = lambda t: '{%s}%s' % (W, t)

z = zipfile.ZipFile(SRC)
doc = etree.fromstring(z.read('word/document.xml'))
body = doc.find('w:body', NS)


def ptext(p):
    return ''.join(p.xpath('.//w:t/text()', namespaces=NS))


def set_para(p, text, keep_prefix=None):
    """Replace a paragraph's runs with one run holding text.

    Keeps the formatting of the first highlighted run (or first run),
    minus the highlight. keep_prefix keeps leading non-highlighted runs.
    """
    runs = p.findall('w:r', NS) + p.findall('w:hyperlink/w:r', NS)
    runs = [r for r in p.iter(q('r'))]
    hl = [r for r in runs if r.find('w:rPr/w:highlight', NS) is not None]
    model = hl[0] if hl else runs[0]
    rpr = model.find('w:rPr', NS)
    rpr = copy.deepcopy(rpr) if rpr is not None else etree.Element(q('rPr'))
    for h in rpr.findall('w:highlight', NS):
        rpr.remove(h)
    for v in rpr.findall('w:vertAlign', NS):
        rpr.remove(v)
    kept = []
    if keep_prefix:
        for r in runs:
            if r.find('w:rPr/w:highlight', NS) is not None:
                break
            kept.append(r)
    for r in runs:
        if r not in kept:
            r.getparent().remove(r)
    for tag in ('proofErr', 'bookmarkStart', 'bookmarkEnd'):
        for e in p.findall('w:' + tag, NS):
            p.remove(e)
    r = etree.SubElement(p, q('r'))
    r.append(rpr)
    t = etree.SubElement(r, q('t'))
    t.text = text
    t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
    return r


paras = list(body.iter(q('p')))
by_text = lambda s: [p for p in paras if ptext(p).strip().startswith(s)]


def one(s):
    found = by_text(s)
    assert found, s
    return found[0]

set_para(one('SHOOT BRIEF'), '{{title}}')
set_para(one('18'), '{{date}}')
set_para(one('Seventy7, Unit 16'), '{{location}}')
set_para(one('Studio 6, Set 2'), '{{studio}}')
set_para(one('Producer cell'), '{{contact}}')
calls = [p for p in paras if ptext(p).strip() == '9.00 am' and p.find('.//w:highlight', NS) is not None]
assert len(calls) == 3, len(calls)
for p, tok in zip(calls, ['callCrew', 'callTalent', 'callClient']):
    set_para(p, '{{%s}}' % tok)
set_para(one('CLIENT NAME'), '{{clientHeading}}')
set_para(one('Lunches for'), '{{catering}}')
police = one('Nearest Police')
r = police.findall('.//w:r', NS)[-1]
t = r.find('w:t', NS)
t.text = 'Nearest Police: {{police}}'
for extra in police.findall('.//w:r', NS)[:-1]:
    if extra.find('w:t', NS) is not None:
        extra.getparent().remove(extra)

tables = body.findall('.//w:tbl', NS)


def table_with(text):
    for tbl in tables:
        if text in ''.join(tbl.xpath('.//w:t/text()', namespaces=NS)):
            return tbl
    raise KeyError(text)


def cell_paras(tr):
    return [tc.findall('w:p', NS) for tc in tr.findall('w:tc', NS)]


def make_repeat(tbl, template_tr, cells):
    """cells: list per column of list of tokens per paragraph (None = drop para)."""
    for tr in tbl.findall('w:tr', NS):
        if tr is not template_tr:
            tbl.remove(tr)
    for col, tokens in zip(cell_paras(template_tr), cells):
        for p, tok in zip(col, tokens):
            if tok is None:
                p.getparent().remove(p)
            else:
                if not p.findall('.//w:r', NS):
                    etree.SubElement(p, q('r'))
                set_para(p, tok)
        for p in col[len(tokens):]:
            p.getparent().remove(p)

# Crew: the Production row has name + contact paragraphs.
crew = table_with('Photographer')
prod = [tr for tr in crew.findall('w:tr', NS) if ''.join(tr.xpath('.//w:t/text()', namespaces=NS)).startswith('Production')][0]
make_repeat(crew, prod, [['{{crew.label}}'], ['{{crew.name}}', '{{crew.detail}}']])

talent = table_with('Model name')
row = [tr for tr in talent.findall('w:tr', NS) if 'Model name' in ''.join(tr.xpath('.//w:t/text()', namespaces=NS))][0]
make_repeat(talent, row, [['{{talent.label}}', '{{talent.detail}}'], ['{{talent.name}}']])

client = table_with('Job Title')
row = client.findall('w:tr', NS)[0]
make_repeat(client, row, [['{{client.label}}'], ['{{client.name}}', '{{client.detail}}']])

sched = table_with('Studio open')
row = [tr for tr in sched.findall('w:tr', NS) if 'Lunch' in ''.join(tr.xpath('.//w:t/text()', namespaces=NS))][0]
make_repeat(sched, row, [['{{schedule.time}}'], ['{{schedule.activity}}']])

# Wrap line becomes editable
for t in doc.iter(q('t')):
    if t.text and t.text.startswith('Shooting finished between'):
        t.text = '{{wrap}}'

xml = etree.tostring(doc, xml_declaration=True, encoding='UTF-8', standalone=True)
with zipfile.ZipFile(SRC) as zin, zipfile.ZipFile(OUT, 'w', zipfile.ZIP_DEFLATED) as zout:
    for item in zin.infolist():
        data = xml if item.filename == 'word/document.xml' else zin.read(item.filename)
        zout.writestr(item, data)
print('ok', OUT)
