#!/usr/bin/env python3
"""Read a PDF back the way a parser does, and compare it with its Word source.

Usage:
    python3 -I check_pdf.py FILE [--docx SOURCE.docx] [--name "APPLICANT"] [--employer NAME] [--images DIR]
        [--no-contact] [--max-pages N] [--max-mb 2.5] [--federal] [--country US] [--count-confirmed]
        [--save-pdf PATH]

FILE is the exact PDF to upload, or a .docx to convert for inspection. A PDF without --docx skips
the comparisons with the source text. A PDF made here from a .docx is LibreOffice's PDF, not Word's:
pass the exact PDF to upload when the employer gets a PDF.

Checks:
- the text read back: private-use and ligature characters, merged words, words the PDF lost, and
  words that appear only in the PDF (3 or more fail; 1 or 2 need a decision). The words of the
  Word file's headers, footers, and notes count as words of the Word file; check_ats.py reports
  header and footer text;
- the order of the short lines (headings and role lines) in the PDF text against the Word file;
- text a parser reads and a reader cannot see: a word with no dark pixel in its box (white,
  invisible, or covered text), a word off the page, and type below 4 points;
- the name and the contact details at the top (--no-contact: a recruiter told the applicant to
  remove contact details, so their absence is not a failure);
- every font embedded; the fonts of the PDF against the fonts the Word file names. When this
  machine converted the .docx and drew it in another font, the page count and the page images are
  an estimate: a CHECK, or NOT RUN with --federal unless --count-confirmed is given;
- the PDF itself: page count against --max-pages, file size against --max-mb (a PDF given, not one
  made here), encryption, JavaScript, embedded files (a FAIL with --federal: OPM does not accept
  PDF portfolio files), page size, and the Author and Title properties (a Title that shows a file
  name, or that names something other than the employer);
- with --images, a 110 dpi PNG of every page.
--save-pdf PATH keeps the PDF that was made here from the .docx, so that the file checked can be
the file sent.

Exit code: 0 when every check passes or needs a human decision, 1 when any FAIL or
NOT RUN finding appears.
"""
import argparse, collections, glob, html, os, re, shutil, subprocess, sys, tempfile


LETTERS = re.compile(r'[^\W\d_]+', re.UNICODE)
EMAIL = re.compile(r'[\w.+-]+@[\w-]+(?:\.[\w-]+)+')
PHONE = re.compile(r'(?<!\w)\+?(?:\d[\s().-]*){9,}\d(?!\w)')
PRIVATE = re.compile('[-�]')
LIGATURES = re.compile('[ﬀ-ﬆ]')
IMAGE_DPI = 110
INK_DPI = 144
INK_LIMIT = 231          # a gray level above this is paler than relative luminance 0.8, the .docx rule
TINY_POINTS = 4
SHORT_LINE_WORDS = 14
NO_SOURCE = 'text comparison did not run because no source .docx was given.'


def words(text):
    return [m.group(0).lower() for m in LETTERS.finditer(text)]


def flat(text):
    """Lower-case words and numbers with 1 space between them, and a space at each end."""
    return ' ' + ' '.join(re.findall(r'[^\W_]+', text.lower())) + ' '


def font_rows(fonts_out):
    lines = fonts_out.splitlines()
    header = next((line for line in lines if re.search(r'\bname\b', line) and
                   re.search(r'\bemb\b', line) and re.search(r'\bsub\b', line)), None)
    if not header:
        return None
    emb_start, sub_start = header.index('emb'), header.index('sub')
    name_end = header.index('type') if 'type' in header else 0
    rows = []
    for line in lines[lines.index(header) + 1:]:
        if not line.strip() or set(line.strip()) <= {'-'}:
            continue
        embedded = line[emb_start:sub_start].strip() if len(line) >= sub_start else ''
        if embedded not in ('yes', 'no'):
            fields = line.split()
            matches = [i for i in range(len(fields) - 2) if fields[i:i + 3] in
                       (['yes', 'yes', 'yes'], ['yes', 'yes', 'no'], ['yes', 'no', 'yes'],
                        ['yes', 'no', 'no'], ['no', 'yes', 'yes'], ['no', 'yes', 'no'],
                        ['no', 'no', 'yes'], ['no', 'no', 'no'])]
            if not matches:
                continue
            embedded = fields[matches[-1]]
            name = fields[0]
        else:
            name = line[:name_end].strip() if name_end else line.split()[0]
        if name:
            rows.append((name, embedded))
    return rows


def out_of_order(docx_text, pdf_text):
    """The short lines of the Word file that the PDF text holds in another order."""
    page = flat(pdf_text)
    lines = docx_text.split('\n')
    counts = collections.Counter(flat(line) for line in lines)
    placed = []
    for line in lines:
        key = flat(line)
        if len(key) < 8 or len(line.split()) > SHORT_LINE_WORDS or counts[key] > 1:
            continue
        at = page.find(key)
        if at < 0 or page.find(key, at + 1) >= 0:
            continue                 # lost (reported as a lost word) or repeated in the PDF
        placed.append((at, line.strip()))
    # the longest run of lines that keep their order; each other line is out of order
    best = [1] * len(placed)
    back = [-1] * len(placed)
    for i in range(len(placed)):
        for j in range(i):
            if placed[j][0] < placed[i][0] and best[j] + 1 > best[i]:
                best[i], back[i] = best[j] + 1, j
    keep, i = set(), max(range(len(placed)), key=lambda k: best[k]) if placed else -1
    while i >= 0:
        keep.add(i)
        i = back[i]
    return [text for k, (_, text) in enumerate(placed) if k not in keep]


def analyze(pdf_text, docx_text, fonts_out, name=None, no_contact=False, margin_text=''):
    """Return findings as (level, message) pairs without running external tools. margin_text is the text of the
    Word file's headers, footers, and notes: the PDF holds it too, so its words are not words that only the PDF holds."""
    findings = []
    private = list(PRIVATE.finditer(pdf_text))
    if private:
        line = next((line for line in pdf_text.splitlines() if PRIVATE.search(line)), '')
        findings.append(('FAIL', f'{len(private)} private-use or replacement characters; example line: '
                         f'{line[:180]!r} (a parser reads these as no letter; symbol-font bullets cause this).'))
    ligatures = list(LIGATURES.finditer(pdf_text))
    if ligatures:
        line = next((line for line in pdf_text.splitlines() if LIGATURES.search(line)), '')
        findings.append(('FAIL', f'{len(ligatures)} ligature characters; example line: {line[:180]!r} '
                         '(a parser might not match "fi" in a search).'))

    pdf_words = words(pdf_text)
    # A hyphenated word that breaks at the end of a line ("contract-" / "administration") comes back
    # from pdftotext joined and without its hyphen. That is a line break, not a merged word.
    wrapped = {}
    if docx_text:
        for m in re.finditer(r'(?=(?<![^\W\d_])([^\W\d_]+)-([^\W\d_]+))', docx_text):
            wrapped[(m.group(1) + m.group(2)).lower()] = (m.group(1).lower(), m.group(2).lower())
    if docx_text is None:
        findings.append(('CHECK', NO_SOURCE))
    else:
        source_words = words(docx_text)
        source_set, pdf_set = set(source_words), set(pdf_words)
        adjacent = {source_words[i] + source_words[i + 1] for i in range(len(source_words) - 1)}
        merged = sorted({token for token in pdf_words if len(token) >= 6 and token not in source_set
                         and token in adjacent and token not in wrapped})
        for token in pdf_words:
            if token in wrapped and token not in source_set:
                pdf_set.update(wrapped[token])
        # a word that the PDF's own layout split at a line-end hyphen ("depart-" / "ment") is 1 word
        rejoined = set(words(re.sub(r'(?<=[^\W\d_])-[ \t]*\n\s*(?=[^\W\d_])', '', pdf_text)))
        pdf_set |= rejoined
        if merged:
            findings.append(('FAIL', f'merged words: {", ".join(merged[:10])}.'))
        distinct = {word for word in source_set if len(word) >= 4}
        lost = sorted(distinct - pdf_set)
        ratio = len(lost) / len(distinct) if distinct else 0
        if ratio > 0.02:
            findings.append(('FAIL', f'{len(lost)} of {len(distinct)} distinct source words are missing '
                             f'({ratio:.1%}): {", ".join(lost[:10])}.'))
        elif ratio >= 0.01:
            findings.append(('CHECK', f'{len(lost)} of {len(distinct)} distinct source words are missing '
                             f'({ratio:.1%}): {", ".join(lost[:10])}.'))
        # words that only the PDF holds: a hidden or added line reaches the parser and not the Word file
        outside_body = set(words(margin_text))
        only = sorted(word for word in rejoined if len(word) >= 4 and word not in source_set
                      and word not in wrapped and word not in merged and word not in outside_body)
        if only:
            findings.append(('FAIL' if len(only) >= 3 else 'CHECK',
                             f'{len(only)} words appear only in the PDF, not in the Word file: '
                             f'{", ".join(only[:10])}. A parser reads them. A hidden or added line is the usual '
                             'cause; 1 or 2 such words can come from the way the PDF breaks a word.'))
        moved = out_of_order(docx_text, pdf_text) if docx_text else []
        if moved:
            findings.append(('FAIL', f'{len(moved)} short lines are out of order in the PDF text; the first is '
                             f'"{moved[0][:80]}". A parser reads the PDF in this order (columns, text boxes, and '
                             'tables cause this).'))

    lines = [line.strip() for line in pdf_text.splitlines() if line.strip()]
    contact = '\n'.join(lines[:15])
    if no_contact:
        findings.append(('CHECK', 'contact details not checked: the applicant reports a recruiter\'s instruction '
                         'to remove them (--no-contact). Confirm that the documents carry none.'))
    else:
        if not EMAIL.search(contact):
            findings.append(('FAIL', 'no email address appears in the first 15 non-empty PDF lines. If a recruiter '
                             'told the applicant to remove contact details, run again with --no-contact.'))
        if not PHONE.search(contact):
            findings.append(('FAIL', 'no telephone number with at least 10 digits appears in the first 15 '
                             'non-empty PDF lines. If a recruiter told the applicant to remove contact details, '
                             'run again with --no-contact.'))
    if name and not any(name.casefold() in line.casefold() for line in lines[:5]):
        findings.append(('FAIL', f'name "{name}" does not appear in the first 5 non-empty PDF lines.'))

    rows = font_rows(fonts_out)
    if rows is None:
        findings.append(('NOT RUN', 'could not read font embedding rows from pdffonts output.'))
    else:
        for font, embedded in rows:
            if embedded == 'no':
                findings.append(('FAIL', f'font "{font}" is not embedded.'))
    return findings


def command(args):
    try:
        return subprocess.run(args, capture_output=True, text=True, timeout=120)
    except (OSError, subprocess.TimeoutExpired) as error:
        return error


def failed(result):
    return isinstance(result, Exception) or bool(result.returncode)


def font_findings(fonts_out, docx_path, converted_here, federal=False, count_confirmed=False):
    """Compare the fonts the PDF is drawn in with the fonts the Word file names."""
    rows = font_rows(fonts_out) or []
    if not docx_path or not rows:
        return []
    try:
        sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
        from check_format import Doc
        named = sorted({d['font'].replace(' (Word default)', '') for p in Doc(docx_path).paras
                        for t, d in p['runs'] if t.strip() and not d['font'].startswith('theme ')})
    except Exception:
        return []
    key = lambda text: re.sub(r'[^a-z]', '', text.lower())
    whole = sorted({re.sub(r'^[A-Z]{6}\+', '', font) for font, _ in rows})      # "OpenSans-Light", "Calibri-Bold"
    drawn = sorted({re.split(r'[-,]', font)[0] for font in whole})              # for the message: "OpenSans"
    absent = [font for font in named if key(font) and not any(key(font) in key(w) for w in whole)]
    if not absent:
        return []
    if not converted_here:
        return [('CHECK', f'the PDF is drawn in {", ".join(drawn)}; the Word file names {", ".join(absent)}. '
                          'Confirm that the PDF was exported as intended.')]
    text = (f'the page count and the page images are an estimate: this machine drew the file in '
            f'{", ".join(drawn)}, not {", ".join(absent)} (the font the Word file names), so Word might break '
            'lines and pages elsewhere. Pass the exact PDF to upload, or count the pages in Word and pass '
            '--pages-confirmed NAME=N to the gate. To send the PDF that this machine made, keep it with the gate\'s '
            '--emit-pdf DIR and pass that file as the exact PDF; its page count is then the count of the file sent.')
    if federal and not count_confirmed:
        return [('NOT RUN', text + ' A federal resume over 2 pages makes the applicant ineligible, so the '
                                   'estimate blocks.')]
    return [('CHECK', text)]


def read_pgm(path):
    with open(path, 'rb') as handle:
        data = handle.read()
    m = re.match(rb'P5\s+(\d+)\s+(\d+)\s+(\d+)\s', data)
    return int(m.group(1)), int(m.group(2)), data[m.end():]


def ink_findings(path):
    """Words that a parser reads and a reader cannot see: no dark pixel in the word's box, a box off
    the page, or type below 4 points."""
    if not shutil.which('pdftoppm'):
        return [('NOT RUN', 'pdftoppm is not installed; the visible-text check did not run.')]
    boxes = command(['pdftotext', '-bbox', path, '-'])
    if failed(boxes):
        return [('NOT RUN', 'pdftotext -bbox failed; the visible-text check did not run.')]
    pages = re.findall(r'<page width="([\d.]+)" height="([\d.]+)">(.*?)</page>', boxes.stdout, re.S)
    unseen, off_page, tiny = [], [], []
    with tempfile.TemporaryDirectory() as directory:
        drawn = command(['pdftoppm', '-gray', '-r', str(INK_DPI), path, os.path.join(directory, 'p')])
        images = sorted(glob.glob(os.path.join(directory, 'p*.pgm')),
                        key=lambda f: int(re.search(r'(\d+)\.pgm$', f).group(1)))
        if failed(drawn) or len(images) != len(pages):
            return [('NOT RUN', 'pdftoppm could not draw the pages; the visible-text check did not run.')]
        for (page_w, page_h, body), image in zip(pages, images):
            try:
                width, height, pixels = read_pgm(image)
            except (OSError, AttributeError):
                return [('NOT RUN', 'a page image could not be read; the visible-text check did not run.')]
            page_w, page_h = float(page_w), float(page_h)
            sx, sy = width / page_w, height / page_h
            for m in re.finditer(r'<word xMin="([\d.-]+)" yMin="([\d.-]+)" xMax="([\d.-]+)" yMax="([\d.-]+)">'
                                 r'(.*?)</word>', body):
                x0, y0, x1, y1 = (float(v) for v in m.groups()[:4])
                word = html.unescape(m.group(5))
                if len(re.findall(r'[^\W_]', word)) < 2:
                    continue
                if x1 <= 0 or y1 <= 0 or x0 >= page_w or y0 >= page_h:
                    off_page.append(word)
                    continue
                if y1 - y0 < TINY_POINTS and len(word) >= 3:
                    tiny.append(word)
                # sample the middle half of the box's height: a letter always has ink there, and the
                # band keeps clear of the line above and the line below
                band = (y1 - y0) * 0.25
                xa, xb = max(0, int(x0 * sx)), min(width, int(x1 * sx) + 1)
                ya, yb = max(0, int((y0 + band) * sy)), min(height, int((y1 - band) * sy) + 1)
                if xa >= xb or ya >= yb:
                    continue
                if min(min(pixels[y * width + xa:y * width + xb]) for y in range(ya, yb)) > INK_LIMIT:
                    unseen.append(word)
    findings = []
    if unseen:
        findings.append(('FAIL', f'{len(unseen)} words that a parser reads and a reader cannot see (white, '
                         f'invisible, or covered text): {", ".join(unseen[:10])}.'))
    if off_page:
        findings.append(('FAIL', f'{len(off_page)} words lie off the page, where a parser reads them and a reader '
                         f'does not: {", ".join(off_page[:10])}.'))
    if tiny:
        findings.append(('FAIL', f'{len(tiny)} words are set below {TINY_POINTS} points: {", ".join(tiny[:10])}.'))
    return findings


TITLE_WORDS = {'resume', 'résumé', 'cover', 'letter', 'cv', 'curriculum', 'vitae', 'draft', 'final', 'application',
               'for', 'the', 'of', 'and', 'to', 'at', 'a', 'an', 'version', 'copy', 'updated', 'new'}


def title_findings(title, name, employer):
    """A Title property that shows a file name, or that names something other than the employer."""
    if not title:
        return []
    if re.match(r'(?i)microsoft word\s*-', title) or re.search(r'(?i)\.(?:docx?|pdf|rtf|odt)$', title.strip()):
        return [('CHECK', f'the PDF\'s Title property shows "{title}", which is a file name. A reader sees the title '
                          'in the window that shows the PDF. Set it to your name and the document type, or clear it.')]
    if not employer or employer.lower() in title.lower():
        return []
    skip = TITLE_WORDS | {word.lower() for word in re.findall(r'[^\W\d_]+', name or '')}
    others = [word for word in re.findall(r'\b[A-Z][\w&.-]+', title) if word.lower().strip('.-') not in skip]
    if not others:
        return []
    return [('CHECK', f'the PDF\'s Title property shows "{title}". It names {", ".join(others)} and does not name '
                      f'{employer}. Confirm that the title was not kept from another application.')]


def pdf_facts(path, args, converted_here):
    """The PDF's own page count, size, and properties."""
    if not shutil.which('pdfinfo'):
        return [('NOT RUN', 'pdfinfo is not installed; the page count and the properties of the PDF were not read.')]
    info = command(['pdfinfo', path])
    if failed(info):
        return [('NOT RUN', 'pdfinfo failed; the page count and the properties of the PDF were not read.')]
    fields = {k.strip(): v.strip() for k, v in (line.split(':', 1) for line in info.stdout.splitlines()
                                                 if ':' in line)}
    findings = []
    label = 'the PDF made here from the Word file' if converted_here else os.path.basename(path)
    pages = int(fields.get('Pages', '0') or 0)
    findings.append(('INFO', f'{pages} page{"" if pages == 1 else "s"} in {label}.'))
    if args.max_pages and pages > args.max_pages:
        findings.append(('FAIL', f'{pages} pages in {label}; the limit is {args.max_pages} pages. The count of the '
                                 'file that gets uploaded governs.'))
    if fields.get('Encrypted', 'no').lower().startswith('yes'):
        findings.append(('FAIL', 'the PDF is encrypted; a parser might not read it. Save it without a password '
                                 'and without restrictions.'))
    if fields.get('JavaScript', 'no').lower().startswith('yes'):
        findings.append(('FAIL', 'the PDF holds JavaScript. Export it again as a plain PDF.'))
    if args.country.upper() == 'US' and 'a4' in fields.get('Page size', '').lower():
        findings.append(('CHECK', 'the PDF is on A4 paper. A United States employer prints on US Letter.'))
    if not converted_here:
        megabytes = os.path.getsize(path) / 1048576
        if megabytes > args.max_mb:
            findings.append(('FAIL', f'the PDF is {megabytes:.2f} MB; the limit is {args.max_mb:g} MB (OPM caps a '
                                     'federal resume at 5 MB; Greenhouse cannot parse a resume above 2.5 MB).'))
        author, title = fields.get('Author', ''), fields.get('Title', '')
        shown = '; '.join(f'{k} "{fields[k]}"' for k in ('Title', 'Author', 'Creator', 'Producer') if fields.get(k))
        if shown:
            findings.append(('INFO', f'PDF properties: {shown}.'))
        try:
            sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
            from check_format import BAD_AUTHORS
        except Exception:
            BAD_AUTHORS = set()
        if author and (author.lower() in BAD_AUTHORS or 'docx' in author.lower()):
            findings.append(('CHECK', f'the PDF\'s Author property shows "{author}". Set it to your name or clear it.'))
        elif author and args.name and args.name.lower() not in author.lower() and author.lower() not in args.name.lower():
            findings.append(('CHECK', f'the PDF\'s Author property shows "{author}", not "{args.name}".'))
        findings.extend(title_findings(title, args.name, args.employer))
    if shutil.which('pdfdetach'):
        listed = command(['pdfdetach', '-list', path])
        m = None if failed(listed) else re.search(r'(\d+)\s+embedded files?', listed.stdout)
        count = int(m.group(1)) if m else 0
        if count:
            findings.append(('FAIL' if args.federal else 'CHECK',
                             f'the PDF holds {count} embedded file{"" if count == 1 else "s"}. OPM does not accept '
                             'PDF portfolio files; send 1 plain PDF.'))
    elif args.federal:
        findings.append(('NOT RUN', 'pdfdetach is not installed; embedded files in the PDF were not counted.'))
    return findings


def inspect_pdf(path, docx_text, args, docx_path=None, converted_here=False, margin_text=''):
    findings = []
    if not os.path.isfile(path) or not shutil.which('pdftotext') or not shutil.which('pdffonts'):
        return findings
    text_result = command(['pdftotext', path, '-'])
    fonts_result = command(['pdffonts', path])
    for label, result in (('pdftotext', text_result), ('pdffonts', fonts_result)):
        if failed(result):
            reason = type(result).__name__ if isinstance(result, Exception) else result.stderr.strip()
            findings.append(('NOT RUN', f'{label} failed: {reason or "no output"}.'))
    if not failed(text_result) and not failed(fonts_result):
        read_back = analyze(text_result.stdout, docx_text, fonts_result.stdout, args.name, args.no_contact, margin_text)
        if docx_path and docx_text is None:      # the source was given and could not be read: NOT RUN says so
            read_back = [f for f in read_back if f != ('CHECK', NO_SOURCE)]
        findings.extend(read_back)
        findings.extend(font_findings(fonts_result.stdout, docx_path, converted_here, args.federal,
                                      args.count_confirmed))
        findings.extend(ink_findings(path))
    findings.extend(pdf_facts(path, args, converted_here))
    if args.images:
        pdftoppm = shutil.which('pdftoppm')
        if not pdftoppm:
            findings.append(('NOT RUN', 'pdftoppm is not installed; page images could not be created.'))
        else:
            os.makedirs(args.images, exist_ok=True)
            prefix = os.path.join(args.images, os.path.splitext(os.path.basename(path))[0] + '-page')
            try:
                for stale_image in glob.glob(prefix + '*.png'):
                    os.remove(stale_image)
            except OSError as error:
                findings.append(('NOT RUN', f'could not remove stale page image "{stale_image}": {error}.'))
                return findings
            result = command([pdftoppm, '-r', str(IMAGE_DPI), '-png', path, prefix])
            files = sorted(glob.glob(prefix + '*.png'))
            if failed(result) or not files:
                reason = type(result).__name__ if isinstance(result, Exception) else (
                    result.stderr.strip() or 'no PNG files were created')
                findings.append(('NOT RUN', f'pdftoppm failed: {reason}.'))
            else:
                print('Page images: ' + ', '.join(files))
    return findings


def read_source(docx_path, findings):
    """Return (body text, text of headers, footers, and notes), or (None, '') when the file cannot be read."""
    try:
        sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
        from check_consistency import read_doc
        from docx_io import open_docx
        body = '\n'.join(read_doc(docx_path)[0])
        archive, outside = open_docx(docx_path), []
        for part in archive.namelist():
            if re.fullmatch(r'word/(?:header\d*|footer\d*|footnotes|endnotes)\.xml', part):
                xml = archive.read(part).decode('utf-8', 'replace')
                outside.append(html.unescape(' '.join(re.findall(r'<w:t(?: [^>]*)?>([^<]*)</w:t>', xml))))
        return body, '\n'.join(outside)
    except Exception as error:
        findings.append(('NOT RUN', f'could not read the source .docx: {str(error).rstrip(".")}.'))
        return None, ''


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('file')
    ap.add_argument('--docx', help='source .docx for a supplied PDF')
    ap.add_argument('--name', help='applicant name expected near the top of the PDF')
    ap.add_argument('--employer', help='the target employer, to check the PDF\'s Title property')
    ap.add_argument('--images', help=f'write {IMAGE_DPI} dpi page PNGs to this directory')
    ap.add_argument('--no-contact', action='store_true',
                    help='a recruiter told the applicant to remove contact details')
    ap.add_argument('--max-pages', type=int, help='the page limit for the PDF that gets uploaded')
    ap.add_argument('--max-mb', type=float, default=2.5, help='the size limit for a PDF given (not one made here)')
    ap.add_argument('--federal', action='store_true', help='a federal application: embedded files fail, and an '
                                                           'estimated page count blocks')
    ap.add_argument('--country', default='US', help='the employer\'s country; US expects US Letter paper')
    ap.add_argument('--count-confirmed', action='store_true',
                    help='a person counted the pages in Word, so an estimated count does not block')
    ap.add_argument('--save-pdf', metavar='PATH', help='keep the PDF made here from the .docx')
    args = ap.parse_args()
    findings = []
    path = args.file

    if path.lower().endswith('.docx'):
        source = path
        if args.docx and os.path.abspath(args.docx) != os.path.abspath(path):
            findings.append(('NOT RUN', 'a .docx input is the source document; do not also pass a different --docx.'))
        soffice = shutil.which('soffice')
        if not soffice:
            findings.append(('NOT RUN', 'soffice is not installed; cannot convert the .docx to PDF.'))
        else:
            try:
                with tempfile.TemporaryDirectory() as directory:
                    result = command([soffice, '--headless', '--convert-to', 'pdf', '--outdir', directory, source])
                    converted = os.path.join(directory, os.path.splitext(os.path.basename(source))[0] + '.pdf')
                    if failed(result) or not os.path.isfile(converted):
                        reason = type(result).__name__ if isinstance(result, Exception) else (
                            result.stderr.strip() or result.stdout.strip() or 'conversion produced no PDF')
                        findings.append(('NOT RUN', f'soffice PDF conversion failed: {reason}.'))
                    else:
                        docx_text, margin_text = read_source(source, findings)
                        findings.extend(inspect_pdf(converted, docx_text, args, source, converted_here=True,
                                                    margin_text=margin_text))
                        if args.save_pdf:
                            os.makedirs(os.path.dirname(os.path.abspath(args.save_pdf)), exist_ok=True)
                            shutil.copyfile(converted, args.save_pdf)
                            print(f'PDF saved: {args.save_pdf}')
            except (OSError, subprocess.TimeoutExpired) as error:
                findings.append(('NOT RUN', f'soffice PDF conversion failed: {type(error).__name__}.'))
    else:
        if not path.lower().endswith('.pdf'):
            findings.append(('NOT RUN', 'FILE must be a .pdf or .docx.'))
        docx_text, margin_text = read_source(args.docx, findings) if args.docx else (None, '')
        if os.path.isfile(path):
            findings.extend(inspect_pdf(path, docx_text, args, args.docx, converted_here=False,
                                        margin_text=margin_text))
        elif path.lower().endswith('.pdf'):
            findings.append(('NOT RUN', f'PDF file "{path}" does not exist or cannot be read.'))

    if not shutil.which('pdftotext'):
        findings.append(('NOT RUN', 'pdftotext is not installed.'))
    if not shutil.which('pdffonts'):
        findings.append(('NOT RUN', 'pdffonts is not installed.'))
    return report(findings)


def report(findings):
    for level, message in findings:
        print(f'[{level}] {message}')
    if not any(level in ('FAIL', 'NOT RUN', 'CHECK') for level, _ in findings):
        print('[PASS] PDF read-back checks passed.')
    return 1 if any(level in ('FAIL', 'NOT RUN') for level, _ in findings) else 0


if __name__ == '__main__':
    sys.exit(main())
