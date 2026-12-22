# Structure tests against a FAKE Ollama server (no model involved).
import base64, io, json, os, shutil, subprocess, sys, threading
from http.server import BaseHTTPRequestHandler, HTTPServer
from pathlib import Path
from lxml import etree
from docx import Document
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.part import Part
from docx.opc.packuri import PackURI
from docx.oxml import parse_xml
from docx.oxml.ns import qn, nsdecls
from docx.shared import Pt, RGBColor

FIX = {"الى": "إلى", "المدرسه": "المدرسة", "هاذا": "هذا", "1999": "2000"}
calls, limit = [], [10**9]
class H(BaseHTTPRequestHandler):
    def log_message(self, *a): pass
    def do_POST(self):
        text = json.loads(self.rfile.read(int(self.headers["Content-Length"])))["messages"][1]["content"]
        if len(calls) >= limit[0]: self.send_response(500); self.end_headers(); return
        calls.append(len(text))
        for a, b in FIX.items(): text = text.replace(a, b)
        short = "ناقص" in text
        body = json.dumps({"message": {"content": text}, "done": True, "done_reason": "length" if short else "stop"})
        self.send_response(200); self.end_headers(); self.wfile.write(body.encode())
server = HTTPServer(("127.0.0.1", 0), H); threading.Thread(target=server.serve_forever, daemon=True).start()
env = dict(os.environ, OLLAMA_URL=f"http://127.0.0.1:{server.server_port}", FAST="1", PYTHONUTF8="1")
here = Path(__file__).parent; work = here / "output"; shutil.rmtree(work, ignore_errors=True); work.mkdir()

d = Document()
p = d.add_paragraph(); r = p.add_run("ذهبت الى "); r.bold = True
r = p.add_run("المدرسه اليوم"); r.font.size = Pt(18); r.font.color.rgb = RGBColor(200, 0, 0)
d.add_table(1, 1).cell(0, 0).text = "هاذا جدول"
d.add_paragraph("هاذا بند مرقم", style="List Number")
d.add_paragraph("هاذا نص طويل جداً. " * 400)
d.add_paragraph("نص سليم لا يتغير.")
d.add_paragraph("متجاوز صدر هاذا الكتاب عام 1999.")
d.add_paragraph("متجاوز هاذا رد ناقص")
d.element.body.insert(0, parse_xml(f'<w:p {nsdecls("w")}><w:ins w:id="1" w:author="x"><w:r><w:t>متجاوز هاذا تعقب سابق</w:t></w:r></w:ins></w:p>'))
for kind, tag in (("footnotes", "footnote"), ("endnotes", "endnote")):
    xml = f'<w:{kind} {nsdecls("w")}><w:{tag} w:id="1"><w:p><w:r><w:rPr><w:i/></w:rPr><w:t>هاذا في الحاشيه</w:t></w:r></w:p></w:{tag}></w:{kind}>'
    part = Part(PackURI(f"/word/{kind}.xml"), f"application/vnd.openxmlformats-officedocument.wordprocessingml.{kind}+xml", xml.encode(), d.part.package)
    d.part.relate_to(part, getattr(RT, kind.upper()))
    d.paragraphs[1].add_run()._r.append(parse_xml(f'<w:{tag}Reference {nsdecls("w")} w:id="1"/>'))
def parts(p, *runs):
    for text, attr in runs: setattr(p.add_run(text), attr, True)
parts(d.add_paragraph(), ("ه", "bold"), ("اذا ", "italic"), ("المدر", "underline"), ("سه", "bold"))
png = base64.b64decode("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==")
p = d.add_paragraph("هاذا مع صورة "); p.add_run().add_picture(io.BytesIO(png), width=Pt(20))
rid = d.part.relate_to("https://example.com/", RT.HYPERLINK, is_external=True)
p = d.add_paragraph("رابط: ")
p._p.append(parse_xml(f'<w:hyperlink {nsdecls("w", "r")} r:id="{rid}"><w:r><w:t>الى الموقع</w:t></w:r></w:hyperlink>'))
def raw(inner): d.element.body.insert(len(d.element.body) - 1, parse_xml(f'<w:p {nsdecls("w")}>{inner}</w:p>'))
fc = lambda kind: f'<w:r><w:fldChar w:fldCharType="{kind}"/></w:r>'
txt = lambda t: f'<w:r><w:t>{t}</w:t></w:r>'
raw(fc("begin") + '<w:r><w:instrText> TOC </w:instrText></w:r>' + fc("separate") + txt("متجاوز هاذا فهرس 1"))
raw(txt("متجاوز هاذا فهرس 2"))
raw(txt("متجاوز هاذا فهرس 3") + fc("end"))
raw('<w:pPr><w:pStyle w:val="TOC1"/></w:pPr>' + txt("متجاوز هاذا بند فهرس"))
raw('<w:fldSimple w:instr=" DATE ">' + txt("متجاوز هاذا حقل") + '</w:fldSimple>')
src = work / "sample.docx"; d.save(src); original = src.read_bytes()

def run():
    return subprocess.run([sys.executable, here.parent / "proofread.py", src], env=env, capture_output=True, text=True, encoding="utf-8")
def roots(f):
    d = Document(f)
    out = [d.element.body]
    for part in d.part.package.iter_parts():
        if str(part.partname) in ("/word/footnotes.xml", "/word/endnotes.xml"): out.append(parse_xml(part.blob))
    return out
def chars(f, mode):
    res = []
    for root in roots(f):
        for x in root.iter(qn("w:t"), qn("w:delText")):
            run = x.getparent(); parent = run.getparent()
            mine = parent.get(qn("w:author")) == "المدقق الآلي"
            if mine and parent.tag == qn("w:ins" if mode == "reject" else "w:del"): continue
            pr = run.find(qn("w:rPr"))
            fmt = "" if pr is None else "".join(etree.tostring(c).decode() for c in pr)
            res += [(c, fmt) for c in x.text or ""]
    return res

results = []
def check(name, ok): results.append(f"{'PASS' if ok else 'FAIL'}  {name}")
limit[0] = 3; first = run(); saved = len(calls)
check("interrupted run stops and writes no output", first.returncode == 1 and not list(work.glob("*مصحح*")))
check("progress file kept", len(list(work.glob("*.progress.json"))) == 1)
limit[0] = 10**9; second = run()
check("resumes without redoing finished paragraphs", "Resuming" in second.stdout and second.returncode == 0)
out = work / "sample_مصحح.docx"
check("original file untouched", src.read_bytes() == original)
check("reject all = original text and run formatting", chars(out, "reject") == chars(src, "reject"))
expected = "".join(c for c, _ in chars(src, "reject"))
got = "".join(c for c, _ in chars(out, "accept"))
for a, b in [("الى", "إلى"), ("المدرسه", "المدرسة")]: expected = expected.replace(a, b)
check("accept all has corrections", "ذهبت إلى المدرسة" in got and "هذا جدول" in got)
check("footnote and endnote corrected", got.count("هذا في الحاشيه") == 2)
check("long paragraph split, nothing lost", got.count("هذا نص طويل جداً. ") == 400 and max(calls) <= 1500)
def texts(f, mode):
    res = []
    for root in roots(f):
        for p in root.iter(qn("w:p")):
            s = ""
            for x in p.iter(qn("w:t"), qn("w:delText")):
                par = x.getparent().getparent()
                if not (par.get(qn("w:author")) == "المدقق الآلي" and par.tag == qn("w:ins" if mode == "reject" else "w:del")): s += x.text or ""
            res.append(s)
    return res
def fixed(t):
    if "متجاوز" in t: return t
    for a, b in FIX.items(): t = t.replace(a, b)
    return t
check("accept all: every paragraph exactly as expected", texts(out, "accept") == [fixed(t) for t in texts(src, "reject")])
def formats(mode, f):
    return [(c, m) for c, m in chars(f, mode)]
split = lambda f, mode: [(c, m.split("}")[-1]) for c, m in chars(f, mode)]
def find(seq, word):
    i = "".join(c for c, _ in seq).index(word); return [m for _, m in seq[i:i + len(word)]]
a, o = split(out, "accept"), split(src, "reject")
i = "".join(c for c, _ in o).index("هاذا المدرسه"); j = "".join(c for c, _ in a).index("هذا المدرسة")
check("split word keeps each letter's formatting", [m for _, m in a[j:j+3]] == [o[i][1], o[i+2][1], o[i+3][1]]
      and [m for _, m in a[j+4:j+11]] == [m for _, m in o[i+5:i+12]])
def count(f, tag): return sum(len(list(r.iter(qn(tag)))) for r in roots(f))
for tag, name in [("w:drawing", "images"), ("w:hyperlink", "hyperlinks"), ("w:fldChar", "field marks"), ("w:instrText", "field codes"),
                  ("w:fldSimple", "simple fields"), ("w:footnoteReference", "footnote refs"), ("w:endnoteReference", "endnote refs")]:
    check(f"{name} preserved", count(out, tag) == count(src, tag) > 0)
media = lambda f: [p.blob for p in Document(f).part.package.iter_parts() if "/media/" in str(p.partname)]
check("image data identical", media(out) == media(src) != [])
check("hyperlink target and corrected link text", "https://example.com/" in [r.target_ref for r in Document(out).part.rels.values() if r.is_external] and "إلى الموقع" in got)
check("progress kept while a reply is incomplete", len(list(work.glob("*.progress.json"))) == 1)
check("number change not applied", "1999" in got and "2000" not in got)
check("incomplete reply not applied", "هاذا رد ناقص" in got and "رد ناقص: 1" in Document(work / "sample_تدقيق.docx").paragraphs[0].text)
check("existing tracked paragraph untouched", "هاذا تعقب سابق" in got)
before = out.read_bytes(); run()
check("second run does not overwrite", out.read_bytes() == before and (work / "sample_مصحح_2.docx").exists())
report = "\n".join(results) + f"\ncalls before interruption: {saved}, total: {len(calls)}\n"
(here / "structure_results.txt").write_text(report, encoding="utf-8"); print(report)
