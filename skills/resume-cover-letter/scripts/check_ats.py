#!/usr/bin/env python3
"""Check a resume or cover letter (.docx) for the features that break applicant tracking systems.

Usage:
    python3 -I check_ats.py FILE.docx [--max-pages N] [--max-mb 2.5] [--no-contact] [--linearise]

Checks:
- text in a header or footer (contact details there are often lost)
- tables, text boxes, drawings, images, and multi-column sections
- embedded fonts (they inflate the file)
- file size against a ceiling (Greenhouse cannot parse a resume above 2.5 MB)
- an email address in the body of the page
- word count, paragraph count, and, if LibreOffice and pdfinfo are installed, the page count

When multi-column structure is detected the check fails (hard gate) and prints an advisory
message that a single-column rebuild is safer for ATS systems.

--linearise (optional diagnostic): if a multi-column layout is present, emit a simple
X-projection linearised reading-order preview (advisory only; does not change the gate).

Exit code: 0 when every check passes, 1 when any check fails.
"""
import argparse, html, os, re, shutil, subprocess, sys, tempfile, zipfile
from typing import List, Tuple

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from docx_io import open_docx
try:
    from layout_diagnostic import diagnose_pdf
except ImportError:
    diagnose_pdf = None



def text(xml):
    return html.unescape(' '.join(''.join(re.findall(r'<w:t(?: [^>]*)?>([^<]*)</w:t>', p))
                    for p in re.findall(r'<w:p[ >].*?</w:p>', xml, re.S)))


def pages(path):
    soffice = shutil.which('soffice') or shutil.which('libreoffice')
    if not soffice or not shutil.which('pdfinfo'):
        return None
    with tempfile.TemporaryDirectory() as d:
        try:
            subprocess.run([soffice, '--headless', '--convert-to', 'pdf', '--outdir', d, path],
                           capture_output=True, timeout=120)
            pdf = os.path.join(d, os.path.splitext(os.path.basename(path))[0] + '.pdf')
            out = subprocess.run(['pdfinfo', pdf], capture_output=True, text=True, timeout=30).stdout
            m = re.search(r'Pages:\s+(\d+)', out)
            return int(m.group(1)) if m else None
        except Exception:
            return None


def simple_x_projection_linearise(paragraphs: List[str]) -> List[str]:
    """Very lightweight advisory linearisation: group by rough x-position if detectable.
    For plain DOCX text this is a no-op placeholder that still demonstrates the hook.
    Real X-projection requires PDF coordinates; this version simply returns the
    original order with a note when multi-column was flagged.
    """
    # Placeholder: in a full implementation this would use PDF word boxes.
    # For the DOCX-only path we surface the flag and keep original order.
    return paragraphs


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('file')
    ap.add_argument('--max-pages', type=int)
    ap.add_argument('--pages-confirmed', type=int, help='a page count that a person read in Word')
    ap.add_argument('--max-mb', type=float, default=2.5)
    ap.add_argument('--no-contact', action='store_true',
                    help='a recruiter told the applicant to remove contact details; skip the email check')
    ap.add_argument('--linearise', action='store_true',
                    help='advisory only: print a linearised reading-order note when multi-column is detected')
    a = ap.parse_args()

    try:
        z = open_docx(a.file)
    except Exception as e:
        print(f'[NOT RUN] Cannot open DOCX: {e}')
        return 1

    names = z.namelist()
    body = z.read('word/document.xml').decode('utf-8')
    results = []

    def check(ok, label, detail=''):
        results.append(ok)
        print(f'[{"PASS" if ok else "FAIL"}] {label}{": " + detail if detail else ""}')

    hf = [n for n in names if re.match(r'word/(header|footer)\d*\.xml$', n)]
    hf_text = ' '.join(text(z.read(n).decode('utf-8')) for n in hf).strip()
    check(not hf_text, 'No text in a header or footer', hf_text[:80] if hf_text else '')
    check('<w:tbl>' not in body and '<w:tbl ' not in body, 'No tables')
    check('<w:txbxContent' not in body, 'No text boxes')
    check('<w:drawing' not in body and '<w:pict' not in body, 'No images or drawings')

    cols = [int(n) for n in re.findall(r'<w:cols [^>]*w:num="(\d+)"', body)]
    multi_col = cols and max(cols) > 1
    check(not multi_col, 'One column', f'{max(cols)} columns' if multi_col else '')
    if multi_col:
        print('[ADVISORY] Multi-column layout detected. Greenhouse Recruiting lists a columned layout among '
              'the formatting issues that can make a resume parse fail (help article "Unsuccessful resume parse", '
              'updated 2026-11-30). That article does not say columns are the most common cause. '
              'Rebuild as a single top-to-bottom column.')
        if a.linearise:
            print('[LINEARISE] Advisory diagnostic requested.')
            # Prefer PDF-based X-projection if a sibling PDF exists or can be rendered
            pdf_path = a.file.rsplit('.', 1)[0] + '.pdf'
            diag = None
            if diagnose_pdf and os.path.exists(pdf_path):
                diag = diagnose_pdf(pdf_path)
            if diag:
                print(f'[LINEARISE] X-projection columns: {diag["column_count"]}')
                print(f'[LINEARISE] {diag["advisory"]}')
                print('[LINEARISE] Geometric ranking preview:')
                for i, t in enumerate(diag["ordered_preview"], 1):
                    print(f'  {i:2d}. {t}')
            else:
                paras = re.findall(r'<w:p[ >].*?</w:p>', body, re.S)
                texts = [text(p) for p in paras if text(p).strip()]
                print('[LINEARISE] (PDF coordinates unavailable; showing DOCX paragraph order)')
                for i, t in enumerate(texts[:15], 1):
                    print(f'  {i:2d}. {t[:90]}')

    fonts = [n for n in names if n.startswith('word/fonts/')]
    check(not fonts, 'No embedded fonts', f'{len(fonts)} font files' if fonts else '')
    mb = os.path.getsize(a.file) / 1048576
    check(mb <= a.max_mb, f'File size under {a.max_mb} MB', f'{mb:.2f} MB')
    words = text(body)
    has_email = bool(re.search(r'[\w.+-]+@[\w-]+\.[\w.]+', words))
    if a.no_contact:
        print('[INFO] Contact details not checked: a recruiter told the applicant to remove them (--no-contact).')
    else:
        check(has_email, 'An email address in the body of the page',
              '' if has_email else 'none found: add contact details, or run again with --no-contact if a recruiter '
                                   'told the applicant to remove them')
    n = pages(a.file)
    if a.pages_confirmed:
        print(f'[INFO] Attestation: a person counted {a.pages_confirmed} pages (--pages-confirmed). '
              'The machine does not use that number, and the attestation does not clear a missing count.')
    print(f'[INFO] {len(words.split())} words; {len(re.findall(r"<w:p[ >]", body))} paragraphs; '
          f'{str(n) + " (rendered)" if n else "unknown"} pages')
    if a.max_pages and n:
        check(n <= a.max_pages, f'No more than {a.max_pages} pages', f'{n} pages')
    elif not n:
        results.append(False)
        print('[NOT RUN] Page count: this machine could not render the file (needs LibreOffice and pdfinfo). '
              'A --pages-confirmed number is recorded and does not clear this NOT RUN.')
    if re.search(r'<w:(ins|del) ', body):
        print('[INFO] The file holds tracked changes. Accept or reject them before sending.')
    return 0 if all(results) else 1


if __name__ == '__main__':
    sys.exit(main())
