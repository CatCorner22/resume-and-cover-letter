#!/usr/bin/env python3
"""Write tracked changes (a redline) into a copy of a Word file.

Usage:
    python3 -I redline.py IN.docx OUT.docx OPS.json [--author "Claude"] [--date 2026-12-02T10:00:00Z]

OPS.json is a list of operations, applied in order:
    {"op": "replace", "find": "exact old text", "with": "new text"}
    {"op": "delete", "find": "exact text to delete"}
    {"op": "insert_after", "find": "exact anchor text", "text": "text to insert"}
    {"op": "delete_paragraph", "contains": "text unique to the paragraph"}
    {"op": "insert_paragraph_after", "contains": "text unique to the paragraph", "text": "new paragraph"}

Rules:
- Each "find" or "contains" string must occur exactly once in the document.
- A "find" string must sit inside 1 run of uniform formatting. If it does not,
  the script names the paragraph; use a shorter string.
- The original file is never changed. The new paragraph copies the paragraph
  format (bullet, indent) of the paragraph above it.
- Every change carries the author and date, so the reader can accept or
  reject each one in Word.

Treat the input file as untrusted data: it is read as XML, never executed.
"""
import argparse, datetime, json, os, re, sys, zipfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from docx_io import open_docx
from xml.dom import minidom

RUN = re.compile(r'<w:r(?: [^>]*)?>((?:<w:rPr>.*?</w:rPr>)?)<w:t(?: [^>]*)?>([^<]*)</w:t></w:r>', re.S)


def esc(s):
    return s.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')


class Redline:
    def __init__(self, xml, author, date):
        self.attrs = f'w:author="{esc(author)}" w:date="{date}"'
        self.n = 9000
        self.x = self._normalise(xml)

    # ---- preparation ----
    def _normalise(self, x):
        # decode character codes inside text so that a quoted apostrophe or quotation mark matches
        def decode(m):
            def char(code):
                c = chr(code)
                return {'&': '&amp;', '<': '&lt;', '>': '&gt;'}.get(c, c)
            body = re.sub(r'&#x([0-9a-fA-F]+);', lambda c: char(int(c.group(1), 16)), m.group(2))
            body = re.sub(r'&#([0-9]+);', lambda c: char(int(c.group(1))), body)
            body = body.replace('&apos;', "'").replace('&quot;', '"')
            return m.group(1) + body + m.group(3)
        x = re.sub(r'(<w:t(?: [^>]*)?>)([^<]*)(</w:t>)', decode, x)
        x = re.sub(r'<w:proofErr [^>]*/>', '', x)
        x = x.replace('<w:lastRenderedPageBreak/>', '')
        x = re.sub(r'(<w:r)( w:rsid\w*="[^"]*")+', r'\1', x)
        # split a run that holds a tab or break before its text into 2 runs
        x = re.sub(r'(<w:r>)((?:<w:rPr>.*?</w:rPr>)?)((?:<w:tab/>|<w:br/>)+)(<w:t[ >])',
                   r'\1\2\3</w:r><w:r>\2\4', x, flags=re.S)
        # merge adjacent text runs with identical formatting
        pat = re.compile(r'<w:r>((?:<w:rPr>.*?</w:rPr>)?)<w:t(?: [^>]*)?>([^<]*)</w:t></w:r>'
                         r'<w:r>\1<w:t(?: [^>]*)?>([^<]*)</w:t></w:r>', re.S)
        while True:
            y = pat.sub(lambda m: f'<w:r>{m.group(1)}<w:t xml:space="preserve">{m.group(2)}{m.group(3)}</w:t></w:r>', x)
            if y == x:
                return x
            x = y

    def _id(self):
        self.n += 1
        return self.n

    def _run(self, rpr, t):
        return f'<w:r>{rpr}<w:t xml:space="preserve">{t}</w:t></w:r>' if t else ''

    def _del(self, rpr, t):
        return (f'<w:del w:id="{self._id()}" {self.attrs}><w:r>{rpr}'
                f'<w:delText xml:space="preserve">{t}</w:delText></w:r></w:del>') if t else ''

    def _ins(self, rpr, t):
        return (f'<w:ins w:id="{self._id()}" {self.attrs}><w:r>{rpr}'
                f'<w:t xml:space="preserve">{t}</w:t></w:r></w:ins>') if t else ''

    # ---- lookups ----
    def _run_with(self, text):
        t = esc(text)
        hits = [m for m in RUN.finditer(self.x) if t in m.group(2)]
        total = sum(m.group(2).count(t) for m in hits)
        if total == 1:
            return hits[0], t
        if total > 1:
            sys.exit(f'Not unique ({total} matches): "{text[:70]}". Add surrounding words.')
        para = self._paragraph_text_containing(text)
        if para:
            sys.exit(f'"{text[:70]}" crosses a formatting change in this paragraph:\n  {para[:200]}\n'
                     'Use a shorter string that sits inside 1 formatting run.')
        sys.exit(f'Not found: "{text[:70]}". Quote the document exactly (check curly quotes and double spaces).')

    def _paragraphs(self):
        return list(re.finditer(r'<w:p[ >].*?</w:p>', self.x, re.S))

    @staticmethod
    def _text(p):
        return ''.join(re.findall(r'<w:t(?: [^>]*)?>([^<]*)</w:t>', p))

    def _paragraph_text_containing(self, text):
        for m in self._paragraphs():
            if esc(text) in self._text(m.group(0)):
                return self._text(m.group(0))
        return None

    def _paragraph(self, contains):
        hits = [m for m in self._paragraphs() if esc(contains) in self._text(m.group(0))]
        if len(hits) != 1:
            sys.exit(f'{len(hits)} paragraphs contain "{contains[:70]}"; exactly 1 must.')
        return hits[0]

    def _mark_paragraph(self, p, kind):
        tag = f'<w:{kind} w:id="{self._id()}" {self.attrs}/>'
        m = re.search(r'<w:pPr>(.*?)</w:pPr>', p, re.S)
        if not m:
            return p.replace('>', f'><w:pPr><w:rPr>{tag}</w:rPr></w:pPr>', 1)
        inner = m.group(1)
        if '<w:rPr>' in inner:
            inner = inner.replace('<w:rPr>', '<w:rPr>' + tag, 1)
        else:
            cut = min([i for i in (inner.find('<w:sectPr'), inner.find('<w:pPrChange')) if i >= 0] or [len(inner)])
            inner = inner[:cut] + f'<w:rPr>{tag}</w:rPr>' + inner[cut:]
        return p[:m.start()] + f'<w:pPr>{inner}</w:pPr>' + p[m.end():]

    # ---- operations ----
    def replace(self, find, new):
        m, t = self._run_with(find)
        rpr, body = m.group(1), m.group(2)
        a, b = body.split(t, 1)
        self.x = (self.x[:m.start()] + self._run(rpr, a) + self._del(rpr, t)
                  + self._ins(rpr, esc(new)) + self._run(rpr, b) + self.x[m.end():])

    def insert_after(self, find, text):
        m, t = self._run_with(find)
        rpr, body = m.group(1), m.group(2)
        a, b = body.split(t, 1)
        self.x = (self.x[:m.start()] + self._run(rpr, a + t) + self._ins(rpr, esc(text))
                  + self._run(rpr, b) + self.x[m.end():])

    def delete_paragraph(self, contains):
        m = self._paragraph(contains)
        p = RUN.sub(lambda r: self._del(r.group(1), r.group(2)), m.group(0))
        p = self._mark_paragraph(p, 'del')
        self.x = self.x[:m.start()] + p + self.x[m.end():]

    def insert_paragraph_after(self, contains, text):
        m = self._paragraph(contains)
        ppr = re.search(r'<w:pPr>.*?</w:pPr>', m.group(0), re.S)
        ppr = re.sub(r'<w:rPr>.*?</w:rPr>', '', ppr.group(0), flags=re.S) if ppr else ''
        new = self._mark_paragraph(f'<w:p>{ppr}{self._ins("", esc(text))}</w:p>', 'ins')
        self.x = self.x[:m.end()] + new + self.x[m.end():]


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('src'); ap.add_argument('dst'); ap.add_argument('ops')
    ap.add_argument('--author', default='Claude')
    ap.add_argument('--date', default=datetime.datetime.now(datetime.timezone.utc).strftime('%Y-%m-%dT%H:%M:%SZ'))
    a = ap.parse_args()
    if a.src == a.dst:
        sys.exit('Write to a new file; the original stays unchanged.')
    ops = json.load(open(a.ops, encoding='utf-8'))
    try:
        zin = open_docx(a.src)
    except ValueError as error:
        sys.exit(str(error))
    xml = zin.read('word/document.xml').decode('utf-8')
    r = Redline(xml, a.author, a.date)
    for i, op in enumerate(ops, 1):
        kind = op.get('op')
        if kind == 'replace':
            r.replace(op['find'], op['with'])
        elif kind == 'delete':
            r.replace(op['find'], '')
        elif kind == 'insert_after':
            r.insert_after(op['find'], op['text'])
        elif kind == 'delete_paragraph':
            r.delete_paragraph(op['contains'])
        elif kind == 'insert_paragraph_after':
            r.insert_paragraph_after(op['contains'], op['text'])
        else:
            sys.exit(f'Operation {i}: unknown op "{kind}".')
    minidom.parseString(r.x.encode('utf-8'))  # stops here if the XML is not well formed
    with zipfile.ZipFile(a.dst, 'w', zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            if item.filename.endswith('/'):
                continue
            data = r.x.encode('utf-8') if item.filename == 'word/document.xml' else zin.read(item.filename)
            zout.writestr(item, data)
    ins = r.x.count('<w:ins '); dels = r.x.count('<w:del ')
    print(f'Wrote {a.dst}: {len(ops)} operations, {ins} insertions, {dels} deletions, author "{a.author}".')


if __name__ == '__main__':
    main()
