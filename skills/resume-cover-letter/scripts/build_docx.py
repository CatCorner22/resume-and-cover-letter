#!/usr/bin/env python3
"""Build a parse-safe 1-column Word file (.docx) from a JSON spec using Python's standard library.

Usage:
    python3 -I build_docx.py spec.json out.docx [--emit-md out.md] [--emit-txt out.txt]

Accepts the exact JSON spec format of build_docx.js:
  page ("letter" | "a4"), margin_inches, federal, font, size_pt, title, author, blocks.
Rejects any unknown field or empty text block with exit code 2 so no text drops silently.
Needs no Node runtime and no third-party package.
"""
import argparse
from datetime import datetime, timezone
import html
import json
import os
import sys
import zipfile

COMMON = ('type', 'after', 'keep_next')
TEXT = ('text', 'runs')
FIELDS = {
    'name': TEXT,
    'line': (*TEXT, 'bold'),
    'heading': TEXT,
    'paragraph': TEXT,
    'bullet': TEXT,
    'role': ('title', 'dates', 'org', 'employer', 'company', 'location', 'hours', 'series_grade'),
    'spacer': (),
}
SPEC_FIELDS = ('page', 'margin_inches', 'federal', 'font', 'size_pt', 'title', 'author', 'blocks')
RUN_FIELDS = ('text', 'bold', 'italic', 'size_pt')


def esc(value):
    return html.escape(str(value or ''), quote=True)


def validate_spec(spec):
    if not isinstance(spec, dict):
        return ['spec: top-level JSON value must be an object']
    problems = []
    for key in spec:
        if key not in SPEC_FIELDS:
            problems.append(f'spec: unknown field "{key}"')
    blocks = spec.get('blocks') or []
    if not isinstance(blocks, list):
        problems.append('spec: "blocks" must be a list')
        return problems
    for idx, block in enumerate(blocks, 1):
        if not isinstance(block, dict):
            problems.append(f'block {idx}: block must be an object')
            continue
        btype = block.get('type')
        allowed = FIELDS.get(btype)
        if allowed is None:
            problems.append(f'block {idx}: unknown block type "{btype}"')
            continue
        for key in block:
            if key not in COMMON and key not in allowed:
                allow_str = ', '.join(allowed) if allowed else 'none'
                problems.append(f'block {idx} ({btype}): unknown field "{key}"; allowed: {allow_str}')
        for run in block.get('runs') or []:
            if not isinstance(run, dict):
                problems.append(f'block {idx} ({btype}): run must be an object')
                continue
            for key in run:
                if key not in RUN_FIELDS:
                    problems.append(f'block {idx} ({btype}): unknown run field "{key}"')
        if btype == 'role' and not block.get('title'):
            problems.append(f'block {idx} (role): "title" is missing')
        if btype == 'role' and sum(1 for k in ('org', 'employer', 'company') if block.get(k)) > 1:
            problems.append(f'block {idx} (role): give the employer once, as "org"')
        if all(k in allowed for k in TEXT) and not block.get('text') and not (block.get('runs') or []):
            problems.append(f'block {idx} ({btype}): no text')
    return problems


def run_xml(text_val, font, sz_half_pt, bold=False, italic=False):
    rpr = [
        f'<w:rFonts w:ascii="{esc(font)}" w:hAnsi="{esc(font)}" w:cs="{esc(font)}" w:eastAsia="{esc(font)}"/>',
        f'<w:sz w:val="{sz_half_pt}"/><w:szCs w:val="{sz_half_pt}"/>',
    ]
    if bold:
        rpr.append('<w:b/><w:bCs/>')
    if italic:
        rpr.append('<w:i/><w:iCs/>')
    t_str = str(text_val or '')
    space = ' xml:space="preserve"' if (t_str.startswith(' ') or t_str.endswith(' ') or '  ' in t_str) else ''
    return f'<w:r><w:rPr>{"".join(rpr)}</w:rPr><w:t{space}>{esc(t_str)}</w:t></w:r>'


def runs_of(block, font, default_sz, base_bold=False, base_sz=None):
    items = block.get('runs') or [{'text': block.get('text') or ''}]
    out = []
    for item in items:
        sz = round(item['size_pt'] * 2) if item.get('size_pt') else (base_sz if base_sz is not None else default_sz)
        bold = bool(item['bold']) if 'bold' in item else bool(base_bold)
        italic = bool(item.get('italic'))
        out.append(run_xml(item.get('text', ''), font, sz, bold=bold, italic=italic))
    return ''.join(out)


def para_xml(runs_str, before_pt=0, after_pt=6, keep_next=False, bullet=False):
    ppr = []
    if bullet:
        ppr.append('<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>')
    if keep_next:
        ppr.append('<w:keepNext/>')
    before_tw = round(before_pt * 20)
    after_tw = round(after_pt * 20)
    ppr.append(f'<w:spacing w:before="{before_tw}" w:after="{after_tw}" w:line="252" w:lineRule="auto"/>')
    return f'<w:p><w:pPr>{"".join(ppr)}</w:pPr>{runs_str}</w:p>'


def plain_runs_text(block, md=False):
    if block.get('runs'):
        parts = []
        for item in block['runs']:
            txt = str(item.get('text') or '')
            if md and txt:
                if item.get('bold'):
                    txt = f'**{txt}**'
                if item.get('italic'):
                    txt = f'*{txt}*'
            parts.append(txt)
        return ''.join(parts)
    return str(block.get('text') or '')


def render_text_views(spec):
    md_lines, txt_lines = [], []
    for block in spec.get('blocks') or []:
        btype = block['type']
        if btype == 'name':
            val = plain_runs_text(block)
            md_lines.append(f'# {val}')
            txt_lines.append(val)
        elif btype == 'line':
            val = plain_runs_text(block, md=True)
            md_lines.append(val)
            txt_lines.append(plain_runs_text(block))
        elif btype == 'heading':
            val = plain_runs_text(block)
            md_lines.append(f'\n## {val}')
            txt_lines.append(f'\n{val}')
        elif btype == 'paragraph':
            md_lines.append(plain_runs_text(block, md=True))
            txt_lines.append(plain_runs_text(block))
        elif btype == 'bullet':
            md_lines.append(f'- {plain_runs_text(block, md=True)}')
            txt_lines.append(f'- {plain_runs_text(block)}')
        elif btype == 'role':
            head_md = f'**{block["title"]}**' + (f' | {block["dates"]}' if block.get('dates') else '')
            head_txt = block['title'] + (f' | {block["dates"]}' if block.get('dates') else '')
            md_lines.append(head_md)
            txt_lines.append(head_txt)
            org = block.get('org') or block.get('employer') or block.get('company')
            sec = ', '.join(x for x in (org, block.get('location'), block.get('hours'), block.get('series_grade')) if x)
            if sec:
                md_lines.append(sec)
                txt_lines.append(sec)
        elif btype == 'spacer':
            md_lines.append('')
            txt_lines.append('')
    return '\n'.join(md_lines).strip() + '\n', '\n'.join(txt_lines).strip() + '\n'


def build_docx_bytes(spec):
    font = spec.get('font') or 'Calibri'
    sz = round((spec.get('size_pt') or 11) * 2)
    if sz < 20:
        print('Warning: body text below 10 point is hard to read.', file=sys.stderr)
    margin_in = 1 if spec.get('margin_inches') is None else spec['margin_inches']
    margin = round(margin_in * 1440)
    floor_tw = 720 if spec.get('federal') else 1080
    if margin < floor_tw:
        floor_label = '0.5' if spec.get('federal') else '0.75'
        print(f'Warning: margins below {floor_label} inch. Cut words instead.', file=sys.stderr)
    width, height = (11906, 16838) if spec.get('page') == 'a4' else (12240, 15840)

    paragraphs = []
    for block in spec.get('blocks') or []:
        btype = block['type']
        after = block.get('after')
        keep_next = bool(block.get('keep_next'))
        if btype == 'name':
            paragraphs.append(para_xml(runs_of(block, font, sz, base_bold=True, base_sz=sz + 6),
                                       after_pt=2 if after is None else after))
        elif btype == 'line':
            paragraphs.append(para_xml(runs_of(block, font, sz, base_bold=bool(block.get('bold'))),
                                       after_pt=4 if after is None else after, keep_next=keep_next))
        elif btype == 'heading':
            paragraphs.append(para_xml(runs_of(block, font, sz, base_bold=True, base_sz=sz + 2),
                                       before_pt=9, after_pt=3 if after is None else after, keep_next=True))
        elif btype == 'paragraph':
            paragraphs.append(para_xml(runs_of(block, font, sz),
                                       after_pt=8 if after is None else after, keep_next=keep_next))
        elif btype == 'bullet':
            paragraphs.append(para_xml(runs_of(block, font, sz),
                                       after_pt=2 if after is None else after, keep_next=keep_next, bullet=True))
        elif btype == 'role':
            r_xml = run_xml(block['title'], font, sz, bold=True)
            if block.get('dates'):
                r_xml += run_xml(' | ' + block['dates'], font, sz)
            org = block.get('org') or block.get('employer') or block.get('company')
            secondary = ', '.join(x for x in (org, block.get('location'), block.get('hours'), block.get('series_grade'))
                                  if x)
            paragraphs.append(para_xml(r_xml, before_pt=6,
                                       after_pt=0 if secondary else (2 if after is None else after), keep_next=True))
            if secondary:
                paragraphs.append(para_xml(run_xml(secondary, font, sz),
                                           after_pt=2 if after is None else after, keep_next=True))
        elif btype == 'spacer':
            paragraphs.append(para_xml(run_xml('', font, sz), after_pt=6 if after is None else after))

    sect_pr = (f'<w:sectPr><w:pgSz w:w="{width}" w:h="{height}"/>'
               f'<w:pgMar w:top="{margin}" w:right="{margin}" w:bottom="{margin}" w:left="{margin}" '
               f'w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>')
    document_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        f'<w:body>{"".join(paragraphs)}{sect_pr}</w:body></w:document>'
    )
    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        '<w:docDefaults><w:rPrDefault><w:rPr>'
        f'<w:rFonts w:ascii="{esc(font)}" w:hAnsi="{esc(font)}" w:cs="{esc(font)}" w:eastAsia="{esc(font)}"/>'
        f'<w:sz w:val="{sz}"/><w:szCs w:val="{sz}"/>'
        '</w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults>'
        '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'
        '</w:styles>'
    )
    numbering_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        '<w:abstractNum w:abstractNumId="0">'
        '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/>'
        '<w:lvlJc w:val="left"/><w:pPr><w:ind w:left="360" w:hanging="240"/></w:pPr>'
        f'<w:rPr><w:rFonts w:ascii="{esc(font)}" w:hAnsi="{esc(font)}" w:cs="{esc(font)}" w:eastAsia="{esc(font)}"/>'
        f'<w:sz w:val="{sz}"/><w:szCs w:val="{sz}"/></w:rPr></w:lvl></w:abstractNum>'
        '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>'
    )
    now_iso = datetime.now(timezone.utc).strftime('%Y-%m-%dT%H:%M:%SZ')
    author = esc(spec.get('author') or '')
    title = esc(spec.get('title') or '')
    core_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
        'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" '
        'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
        f'<dc:title>{title}</dc:title><dc:creator>{author}</dc:creator>'
        f'<cp:lastModifiedBy>{author}</cp:lastModifiedBy><cp:revision>1</cp:revision>'
        f'<dcterms:created xsi:type="dcterms:W3CDTF">{now_iso}</dcterms:created>'
        f'<dcterms:modified xsi:type="dcterms:W3CDTF">{now_iso}</dcterms:modified>'
        '</cp:coreProperties>'
    )
    app_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"/>'
    )
    rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>'
        '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>'
        '</Relationships>'
    )
    doc_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>'
        '</Relationships>'
    )
    content_types_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
        '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>'
        '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
        '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>'
        '</Types>'
    )

    import io
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, 'w', zipfile.ZIP_DEFLATED) as zf:
        zf.writestr('[Content_Types].xml', content_types_xml)
        zf.writestr('_rels/.rels', rels_xml)
        zf.writestr('docProps/core.xml', core_xml)
        zf.writestr('docProps/app.xml', app_xml)
        zf.writestr('word/document.xml', document_xml)
        zf.writestr('word/_rels/document.xml.rels', doc_rels_xml)
        zf.writestr('word/styles.xml', styles_xml)
        zf.writestr('word/numbering.xml', numbering_xml)
    return buf.getvalue(), len(paragraphs)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('spec')
    ap.add_argument('out')
    ap.add_argument('--emit-md', help='write a clean Markdown view of the same spec')
    ap.add_argument('--emit-txt', help='write a plain-text parser preview of the same spec')
    args = ap.parse_args()
    try:
        with open(args.spec, encoding='utf-8') as handle:
            spec = json.load(handle)
    except Exception as error:
        print(f'Could not read spec: {error}', file=sys.stderr)
        return 2

    problems = validate_spec(spec)
    if problems:
        print('The spec has problems; nothing was built:\n  ' + '\n  '.join(problems), file=sys.stderr)
        return 2

    data, para_count = build_docx_bytes(spec)
    os.makedirs(os.path.dirname(os.path.abspath(args.out)), exist_ok=True)
    with open(args.out, 'wb') as handle:
        handle.write(data)
    md_text, txt_text = render_text_views(spec)
    if args.emit_md:
        with open(args.emit_md, 'w', encoding='utf-8') as handle:
            handle.write(md_text)
    if args.emit_txt:
        with open(args.emit_txt, 'w', encoding='utf-8') as handle:
            handle.write(txt_text)
    print(f'Wrote {args.out} ({len(data)} bytes, {para_count} paragraphs; stdlib OOXML builder).')
    return 0


if __name__ == '__main__':
    sys.exit(main())
