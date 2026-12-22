import re, copy, difflib, unicodedata
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from lxml import etree

SKIP = (qn("w:del"), qn("w:moveFrom"))
_id = [900000]

def own_runs(p):
    for r in p.iter(qn("w:r")):
        a = r.getparent()
        while a.tag != qn("w:p"):
            a = a.getparent()
        if a is p and r.getparent().tag not in SKIP:
            yield r

def rtext(r):
    out = ""
    for x in r:
        if x.tag == qn("w:t"): out += x.text or ""
        elif x.tag in (qn("w:br"), qn("w:cr")): out += "\n"
        elif x.tag == qn("w:tab"): out += "\t"
    return out

def paragraph_text(p):
    return "".join(rtext(r) for r in own_runs(p))

def new_run(like, child):
    r = OxmlElement("w:r")
    rpr = like.find(qn("w:rPr"))
    if rpr is not None: r.append(copy.deepcopy(rpr))
    r.append(child)
    return r

def node(tag, text):
    t = OxmlElement(tag)
    t.text = text
    t.set(qn("xml:space"), "preserve")
    return t

def normalize(p):
    # one content element per run, so runs can be split safely
    for r in list(own_runs(p)):
        kids = [k for k in r if k.tag != qn("w:rPr")]
        for k in kids[1:][::-1]:
            r.addnext(new_run(r, k))

def split(p, pos):
    at = 0
    for r in list(own_runs(p)):
        s = rtext(r)
        if at < pos < at + len(s):
            t = r.find(qn("w:t"))
            r.addnext(new_run(r, node("w:t", s[pos - at:])))
            t.text = s[:pos - at]
            t.set(qn("xml:space"), "preserve")
            return
        at += len(s)

def mark(tag):
    m = OxmlElement(tag)
    _id[0] += 1
    m.set(qn("w:id"), str(_id[0]))
    m.set(qn("w:author"), "المدقق الآلي")
    return m

def tokens(s):
    return re.findall(r"\s|[.,،؛:؟?!\"«»()\[\]\-]|[^\s.,،؛:؟?!\"«»()\[\]\-]+", s)

def apply(p, new):
    old = paragraph_text(p)
    lead = len(old) - len(old.lstrip())
    a, b = tokens(old.strip()), tokens(new)
    normalize(p)
    ops = difflib.SequenceMatcher(None, a, b, autojunk=False).get_opcodes()
    fmt = []
    for r in own_runs(p):
        pr = r.find(qn("w:rPr"))
        fmt += [b"" if pr is None else etree.tostring(pr)] * len(rtext(r))
    edits, expected = [], ""
    for tag, i1, i2, j1, j2 in ops:
        gone, add = "".join(a[i1:i2]), "".join(b[j1:j2])
        bare = lambda s: re.sub("[\u064b-\u0652\u0670]", "", unicodedata.normalize("NFC", s))
        same = bare(gone) == bare(add)  # ignore diacritics-only edits
        if tag == "equal" or same or any(c in gone + add for c in "\n\t"):
            expected += gone
            continue
        expected += add
        start = lead + len("".join(a[:i1]))
        if len(set(fmt[start:start + len(gone)])) > 1:
            for t2, a1, a2, b1, b2 in difflib.SequenceMatcher(None, gone, add, autojunk=False).get_opcodes():
                if t2 != "equal":
                    edits.append((start + a1, gone[a1:a2], add[b1:b2]))
        else:
            edits.append((start, gone, add))
    for start, gone, add in edits[::-1]:
        end = start + len(gone)
        split(p, start)
        split(p, end)
        at, inside, before, after = 0, [], None, None
        for r in own_runs(p):
            n = len(rtext(r))
            if n:
                if at >= start and at + n <= end: inside.append(r)
                elif at + n <= start: before = r
                elif at >= end and after is None: after = r
            at += n
        anchor = inside[-1] if inside else before if before is not None else after
        if anchor is None:
            continue
        if add:
            ins = mark("w:ins")
            ins.append(new_run(inside[0] if inside else anchor, node("w:t", add)))
            if inside or before is not None: anchor.addnext(ins)
            else: anchor.addprevious(ins)
        for r in inside:
            t = r.find(qn("w:t"))
            r.replace(t, node("w:delText", t.text))
            d = mark("w:del")
            r.addprevious(d)
            d.append(r)
    return expected
