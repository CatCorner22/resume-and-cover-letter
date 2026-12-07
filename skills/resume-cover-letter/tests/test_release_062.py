"""Regression tests for release 0.6.2: the functions brought over from the 0.5.3 branch (U.S. personal-data
screen, portal-autofill hand line, automated-decision notice) and the edits of the 2026-12-06 plan (P1 to P24)."""
import json, os, re, shutil, subprocess, sys, zipfile

import pytest

HERE = os.path.dirname(os.path.abspath(__file__))
SCRIPTS = os.path.join(HERE, '..', 'scripts')
SKILL = os.path.join(HERE, '..')
sys.path.insert(0, SCRIPTS)

PDF_TOOLS = all(shutil.which(t) for t in ('soffice', 'pdftotext', 'pdffonts', 'pdftoppm', 'pdfinfo'))
needs_pdf = pytest.mark.skipif(not PDF_TOOLS, reason='needs LibreOffice and the poppler tools')

NAME = [{'type': 'name', 'text': 'Jordan Avery'}]
CONTACT = [{'type': 'line', 'text': 'Dayton, OH | 937-555-0142 | jordan.avery@example.com'}]
NUM = ('05/2019 – 08/2022', '06/2015 – 04/2019')
WORDS = ('May 2019 – August 2022', 'June 2015 – April 2019')


def run(script, *args):
    result = subprocess.run([sys.executable, '-I', os.path.join(SCRIPTS, script), *map(str, args)],
                            capture_output=True, text=True)
    return result.returncode, result.stdout + result.stderr


def build(tmp_path, name, blocks, **spec):
    data = {'page': 'letter', 'margin_inches': 1, 'font': 'Calibri', 'size_pt': 11, 'title': 'Resume: Jordan Avery',
            'author': 'Jordan Avery', 'blocks': blocks}
    data.update(spec)
    spec_path, out = tmp_path / f'{name}.json', tmp_path / f'{name}.docx'
    spec_path.write_text(json.dumps(data, ensure_ascii=False), encoding='utf-8')
    done = subprocess.run(['node', os.path.join(SCRIPTS, 'build_docx.js'), str(spec_path), str(out)],
                          capture_output=True, text=True)
    assert done.returncode == 0, done.stderr
    return str(out)


def resume(dates=WORDS, hours='40 hours per week', extra=None, contact=True, hours2=None):
    blocks = NAME + (CONTACT if contact else []) + [
        {'type': 'heading', 'text': 'Experience'},
        {'type': 'role', 'title': 'Contract Specialist', 'dates': dates[0], 'org': 'Department of Energy',
         'location': 'Dayton, OH', **({'hours': hours} if hours else {}), 'series_grade': 'GS-1102-12'},
        {'type': 'bullet', 'text': 'Awarded 42 contracts in fiscal year 2021.'},
        {'type': 'role', 'title': 'Purchasing Agent', 'dates': dates[1], 'org': 'Montgomery County',
         'location': 'Dayton, OH', **({'hours': hours2 if hours2 is not None else hours} if (hours2 or hours) and hours2 != '' else {})},
        {'type': 'bullet', 'text': 'Bought goods for 14 departments.'},
    ]
    blocks += extra or []
    blocks += [{'type': 'heading', 'text': 'Education'},
               {'type': 'paragraph', 'text': 'Bachelor of Science, Wright State University, completed 05/2014, GPA 3.6'}]
    return blocks


def to_pdf(tmp_path, docx):
    subprocess.run(['soffice', '--headless', '--convert-to', 'pdf', '--outdir', str(tmp_path), docx],
                   capture_output=True, timeout=180)
    return os.path.splitext(docx)[0] + '.pdf'


def gate(*args):
    return run('gate.py', '--employer', 'Acme', '--name', 'Jordan Avery', '--today', '2026-12-06', *args)


# ---------------------------------------------------------------- functions brought over from 0.5.3
PERSONAL_BAD = NAME + CONTACT + [{'type': 'heading', 'text': 'Experience'},
                                 {'type': 'paragraph', 'text': 'Date of birth: 01/02/1970'},
                                 {'type': 'paragraph', 'text': 'SSN 123-45-6789'},
                                 {'type': 'paragraph', 'text': 'Marital status: Married'},
                                 {'type': 'paragraph', 'text': 'References available upon request'}]
PERSONAL_CLEAN = NAME + CONTACT + [{'type': 'heading', 'text': 'Experience'}] + [
    {'type': 'paragraph', 'text': t} for t in (
        'Married data sources.', 'Born Free Foundation.', 'The average age of cases fell.', 'Sexton LLP.',
        'Represented clients in Social Security disability appeals.', 'Taught comparative religion.',
        'Advised on nationality law.', 'Processed SSN inquiries.', 'Reviewed passport applications.')]


def test_personal_data_screen_flags_us_items(tmp_path):
    _, out = run('check_format.py', build(tmp_path, 'bad', PERSONAL_BAD), '--no-render')
    assert 'Social Security number pattern' in out, out
    assert 'date of birth: Leave this off for a U.S. employer' in out, out
    assert 'marital status: Leave this off for a U.S. employer' in out, out
    assert 'references available on request: Leave this line off' in out, out


def test_personal_data_screen_ignores_ordinary_words(tmp_path):
    _, out = run('check_format.py', build(tmp_path, 'clean', PERSONAL_CLEAN), '--no-render')
    assert 'Social Security number pattern' not in out and 'Leave this off for a U.S. employer' not in out, out


def test_personal_data_screen_skips_other_countries(tmp_path):
    _, out = run('check_format.py', build(tmp_path, 'bad', PERSONAL_BAD), '--no-render', '--country', 'GB')
    assert 'Social Security number pattern' not in out, out
    assert out.count('Personal-data screen skipped') == 1, out


def test_gate_hand_list_has_autofill_and_federal_essay_lines(tmp_path):
    docx = build(tmp_path, 'r', resume(NUM))
    _, plain = gate('--resume', docx, '--resume-max-pages', 2, '--images-dir', tmp_path / 'img')
    _, federal = gate('--resume', docx, '--resume-max-pages', 2, '--federal', '--images-dir', tmp_path / 'img')
    assert 'Portal autofill checked' in plain, plain
    assert 'Federal essay answers' not in plain and 'Federal essay answers' in federal, federal


# ---------------------------------------------------------------- Batch 1: federal mode
@pytest.mark.parametrize('wording', ['40 hours per week', '40 hours a week', '40 hours/week', '40 hrs/week',
                                     '40 hrs per week', '40 hours weekly', 'Hours per week: 40',
                                     '20–30 hours per week'])
def test_p4_hours_wordings_pass(tmp_path, wording):
    _, out = run('check_federal.py', build(tmp_path, 'r', resume(NUM, wording)))
    assert 'hours' not in ' '.join(line for line in out.splitlines() if line.startswith('[FAIL]')), out


def test_p4_role_without_hours_is_named(tmp_path):
    code, out = run('check_federal.py', build(tmp_path, 'r', resume(NUM, '40 hours per week', hours2='')))
    fails = [line for line in out.splitlines() if line.startswith('[FAIL]')]
    assert code == 1 and len(fails) == 1 and 'Purchasing Agent' in fails[0] and 'Contract Specialist' not in fails[0], out


def test_p4_two_statements_in_one_role_do_not_cover_another(tmp_path):
    extra_hours = resume(NUM, '40 hours per week; earlier 20 hours per week', hours2='')
    _, out = run('check_federal.py', build(tmp_path, 'r', extra_hours))
    assert any(line.startswith('[FAIL]') and 'Purchasing Agent' in line for line in out.splitlines()), out


def test_p2_year_range_in_a_bullet_is_not_a_role(tmp_path):
    for n, text in enumerate(('Grew the number of small-business awards each year from 2019 to 2021.',
                              'Led audits from 2019 to 2021.')):
        code, out = run('check_federal.py', build(tmp_path, f'r{n}', resume(NUM, extra=[{'type': 'bullet', 'text': text}])))
        assert code == 0 and '[FAIL]' not in out, out


def test_p2_role_line_with_a_year_alone_fails(tmp_path):
    code, out = run('check_federal.py', build(tmp_path, 'r', resume(('2019 – 2022', NUM[1]))))
    assert code == 1 and 'year with no month' in out, out


def test_p3_arithmetic_reads_numeric_month_and_year(tmp_path):
    years = [{'type': 'paragraph', 'text': 'I have 20 years of experience in procurement.'}]
    docx = build(tmp_path, 'r', resume(('05/2019 – 08/2018', NUM[1]), extra=years))
    _, out = run('check_arithmetic.py', docx, '--today', '2026-12-06')
    assert 'a role ends before it starts' in out, out
    assert '"20 years of"' in out and '[FAIL]' in out, out


def test_p5_federal_margin_floor(tmp_path):
    half = build(tmp_path, 'half', resume(NUM), margin_inches=0.5, federal=True)
    small = build(tmp_path, 'small', resume(NUM), margin_inches=0.4, federal=True)
    _, out_default = run('check_format.py', half, '--no-render')
    _, out_federal = run('check_format.py', half, '--no-render', '--min-margin', 0.5)
    _, out_small = run('check_format.py', small, '--no-render', '--min-margin', 0.5)
    assert 'margin below 0.75 inch' in out_default, out_default
    assert 'margin below' not in out_federal, out_federal
    assert 'margin below 0.5 inch' in out_small, out_small


@needs_pdf
def test_p6_gate_counts_pages_in_the_upload_pdf(tmp_path):
    stuff = [{'type': 'heading', 'text': 'Skills'}] + [
        {'type': 'bullet', 'text': f'Awarded contract number {i} in fiscal year 2021.'} for i in range(1, 151)]
    base = build(tmp_path, 'base', resume())
    long_pdf = to_pdf(tmp_path, build(tmp_path, 'long', resume(extra=stuff)))
    record = tmp_path / 'record.txt'
    record.write_text('Contract Specialist, May 2019 to August 2022.\n', encoding='utf-8')
    code, out = gate('--resume', base, '--resume-pdf', long_pdf, '--resume-max-pages', 2, '--records', record,
                     '--images-dir', tmp_path / 'img')
    assert code == 1 and 'VERDICT: NOT READY' in out, out
    assert re.search(r'\[FAIL\].*pages.*limit', out), out


def test_p7_announcement_limit(tmp_path):
    docx = build(tmp_path, 'r', resume(NUM))
    _, strict = gate('--resume', docx, '--resume-max-pages', 4, '--federal', '--images-dir', tmp_path / 'img')
    _, stated = gate('--resume', docx, '--resume-max-pages', 4, '--federal', '--announcement-limit', 4,
                     '--images-dir', tmp_path / 'img')
    assert 'OPM limits a federal resume to 2 pages' in strict, strict
    assert 'OPM limits a federal resume to 2 pages' not in stated and 'announcement states' in stated, stated


# ---------------------------------------------------------------- Batch 2: the PDF
def fonts(embedded='yes'):
    header = f"{'name':<36}{'type':<18}{'encoding':<17}{'emb':<4}{'sub':<4}{'uni':<4}object ID"
    row = f"{'ABCDEF+Arial':<36}{'TrueType':<18}{'WinAnsi':<17}{embedded:<4}{'yes':<4}{'yes':<4}12  0"
    return header + '\n' + '-' * len(header) + '\n' + row


TOP = 'Jordan Avery\njordan.avery@example.com\n937-555-0142\n'


def test_p8_words_only_in_the_pdf_fail():
    from check_pdf import analyze
    source = TOP + 'Awarded contracts for the department.'
    hidden = source + '\nkubernetes terraform blockchain quantum'
    levels = lambda found: [m for lv, m in found if lv == 'FAIL' and 'only in the PDF' in m]
    assert levels(analyze(hidden, source, fonts(), 'Jordan Avery')), 'added words must fail'
    assert not levels(analyze(source, source, fonts(), 'Jordan Avery'))
    wrapped = TOP + 'Awarded contracts for the depart-\nment.'
    assert not [m for lv, m in analyze(wrapped, source, fonts(), 'Jordan Avery') if 'only in the PDF' in m]


def test_p11_reading_order():
    from check_pdf import analyze
    source = TOP + 'Experience\nContract Specialist 05/2019 08/2022\nAwarded 42 contracts.\nEducation\nBachelor of Science'
    swapped = TOP + 'Education\nBachelor of Science\nExperience\nContract Specialist 05/2019 08/2022\nAwarded 42 contracts.'
    out_of_order = lambda found: [m for lv, m in found if lv == 'FAIL' and 'out of order' in m]
    assert out_of_order(analyze(swapped, source, fonts(), 'Jordan Avery'))
    assert not out_of_order(analyze(source, source, fonts(), 'Jordan Avery'))


WHITE = '<w:p><w:r><w:rPr><w:color w:val="FFFFFF"/></w:rPr><w:t>blockchain kubernetes hiddenword</w:t></w:r></w:p>'
PALE_AND_TINY = ('<w:p><w:r><w:rPr><w:color w:val="F2F2F2"/></w:rPr><w:t>paleword faintprint</w:t></w:r></w:p>'
                 '<w:p><w:r><w:rPr><w:sz w:val="4"/></w:rPr><w:t>tinyword smallprint</w:t></w:r></w:p>')


def add_paragraphs(src, dst, xml_snippet):
    """Copy a .docx and add raw paragraphs at the end of its body."""
    zin = zipfile.ZipFile(src)
    with zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == 'word/document.xml':
                xml = data.decode('utf-8')
                at = xml.rfind('<w:sectPr')
                data = (xml[:at] + xml_snippet + xml[at:]).encode('utf-8')
            zout.writestr(item, data)


def raw_pdf(path, stream):
    """Write a 1-page PDF whose page content is the given drawing commands."""
    objects = [b'<< /Type /Catalog /Pages 2 0 R >>', b'<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
               b'<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R '
               b'/Resources << /Font << /F1 5 0 R >> >> >>',
               b'<< /Length %d >>\nstream\n' % len(stream) + stream + b'\nendstream',
               b'<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>']
    out, offsets = b'%PDF-1.4\n', []
    for number, body in enumerate(objects, 1):
        offsets.append(len(out))
        out += b'%d 0 obj\n' % number + body + b'\nendobj\n'
    xref = len(out)
    out += b'xref\n0 %d\n' % (len(objects) + 1) + b'0000000000 65535 f \n'
    out += b''.join(b'%010d 00000 n \n' % offset for offset in offsets)
    out += b'trailer\n<< /Size %d /Root 1 0 R >>\nstartxref\n%d\n%%%%EOF\n' % (len(objects) + 1, xref)
    with open(path, 'wb') as handle:
        handle.write(out)


@needs_pdf
def test_p9_ink_test_finds_white_text_in_a_pdf_given_alone(tmp_path):
    clean = build(tmp_path, 'clean', resume())
    white = str(tmp_path / 'white.docx')
    add_paragraphs(clean, white, WHITE)
    code, out = run('check_pdf.py', to_pdf(tmp_path, white), '--name', 'Jordan Avery')
    assert code == 1 and 'cannot see' in out and 'hiddenword' in out, out
    _, out_clean = run('check_pdf.py', to_pdf(tmp_path, clean), '--name', 'Jordan Avery')
    assert 'cannot see' not in out_clean, out_clean


@needs_pdf
def test_p9_ink_test_finds_pale_and_tiny_text(tmp_path):
    doc = str(tmp_path / 'pale.docx')
    add_paragraphs(build(tmp_path, 'clean', resume()), doc, PALE_AND_TINY)
    _, out = run('check_pdf.py', to_pdf(tmp_path, doc), '--name', 'Jordan Avery')
    assert 'cannot see' in out and 'paleword' in out, out
    assert 'below 4 points' in out and 'tinyword' in out, out


@needs_pdf
def test_p9_ink_test_finds_invisible_covered_and_off_page_text(tmp_path):
    from check_pdf import ink_findings
    hidden = tmp_path / 'hidden.pdf'
    raw_pdf(hidden, b'BT /F1 12 Tf 72 720 Td (Plainly shown words) Tj ET\n'
                    b'BT /F1 12 Tf 3 Tr 72 700 Td (ghostword unseenmode) Tj ET\n'
                    b'BT /F1 12 Tf 0 Tr 72 680 Td (coveredword beneath) Tj ET\n'
                    b'1 1 1 rg 60 672 300 22 re f\n'
                    b'0 0 0 rg BT /F1 12 Tf 72 640 Td (Another shown line) Tj ET\n')
    found = ' '.join(message for _, message in ink_findings(str(hidden)))
    assert 'ghostword' in found and 'coveredword' in found, found
    assert 'Plainly' not in found and 'Another' not in found, found
    outside = tmp_path / 'outside.pdf'
    raw_pdf(outside, b'BT /F1 12 Tf 72 720 Td (Plainly shown words) Tj ET\n'
                     b'BT /F1 12 Tf 700 400 Td (offpageword outside) Tj ET\n')
    boxes = subprocess.run(['pdftotext', '-bbox', str(outside), '-'], capture_output=True, text=True).stdout
    if 'offpageword' in boxes:      # this poppler reports text beyond the page edge
        assert 'off the page' in ' '.join(message for _, message in ink_findings(str(outside)))


@needs_pdf
def test_p10_pdf_facts_and_p6_page_limit(tmp_path):
    pdf = to_pdf(tmp_path, build(tmp_path, 'r', resume()))
    _, out = run('check_pdf.py', pdf, '--name', 'Someone Else', '--max-pages', 1)
    assert 'Author' in out and '[CHECK]' in out, out
    assert re.search(r'\[INFO\].*1 page', out), out
    code, out_embedded = run('check_pdf.py', pdf, '--name', 'Jordan Avery', '--federal')
    assert 'embedded file' not in out_embedded, out_embedded


@needs_pdf
def test_p12_substitute_font_marks_the_count_as_an_estimate(tmp_path):
    match = subprocess.run(['fc-match', 'Calibri'], capture_output=True, text=True).stdout
    if 'calibri' in match.lower():
        pytest.skip('Calibri is installed here, so no substitution happens')
    docx = build(tmp_path, 'r', resume())
    _, plain = run('check_pdf.py', docx, '--name', 'Jordan Avery')
    code, federal = run('check_pdf.py', docx, '--name', 'Jordan Avery', '--federal')
    assert '[CHECK]' in plain and 'estimate' in plain and 'Calibri' in plain, plain
    assert code == 1 and re.search(r'\[NOT RUN\].*estimate', federal), federal
    _, confirmed = run('check_pdf.py', docx, '--name', 'Jordan Avery', '--federal', '--count-confirmed')
    assert not re.search(r'\[NOT RUN\].*estimate', confirmed), confirmed


@needs_pdf
def test_p12_gate_emits_the_pdf_it_checked(tmp_path):
    docx = build(tmp_path, 'r', resume())
    _, out = gate('--resume', docx, '--resume-max-pages', 2, '--emit-pdf', tmp_path / 'out',
                  '--images-dir', tmp_path / 'img')
    assert os.path.isfile(tmp_path / 'out' / 'r.pdf') and 'PDF checked' in out, out


# ---------------------------------------------------------------- Batch 4: gate defects
LETTER = NAME + CONTACT + [
    {'type': 'paragraph', 'text': 'Dear Hiring Manager,'},
    {'type': 'paragraph', 'text': 'My last supervisor was a micromanager, and the department was a mess when I arrived.'},
    {'type': 'paragraph', 'text': 'I wrote 40 standard operating procedures for the purchasing office in 2021.'},
    {'type': 'paragraph', 'text': 'The office adopted them in 2022. I wrote 40 standard operating procedures for the '
                                  'purchasing office and trained 13 staff.'},
    {'type': 'paragraph', 'text': 'Sincerely,'}, {'type': 'paragraph', 'text': 'Jordan Avery'}]


def test_p18_gate_reads_every_language_finding(tmp_path):
    docx = build(tmp_path, 'Jordan Avery Letter', LETTER)
    _, direct = run('check_language.py', docx)
    hits = int(re.search(r'(\d+) hits:', direct).group(1))
    _, out = gate('--letter', docx, '--letter-max-pages', 1, '--images-dir', tmp_path / 'img')
    counted = int(re.search(r'5\. Language \(letter\): RAN \((\d+) CHECK', out).group(1))
    assert '[repeat]' in direct and '[tone' in direct and counted == hits, (hits, out)


def test_p19_no_contact_route(tmp_path):
    docx = build(tmp_path, 'r', resume(contact=False))
    _, blocked = gate('--resume', docx, '--resume-max-pages', 2, '--images-dir', tmp_path / 'img')
    _, routed = gate('--resume', docx, '--resume-max-pages', 2, '--no-contact', '--images-dir', tmp_path / 'img')
    contact_block = lambda out: [line for line in out.splitlines() if re.match(r'\s+B\d+\.', line)
                                 and re.search(r'email|telephone', line)]
    assert contact_block(blocked), blocked
    assert not contact_block(routed), routed


def test_p20_unreadable_profile_is_a_plain_not_run(tmp_path):
    letter, res = build(tmp_path, 'letter', LETTER), build(tmp_path, 'r', resume())
    bad = tmp_path / 'profile.pdf'
    bad.write_bytes(b'%PDF-1.4')
    _, out = run('check_consistency.py', letter, res, '--profile', bad)
    assert 'Traceback' not in out and '[NOT RUN] could not read the LinkedIn profile' in out, out


# ---------------------------------------------------------------- Batch 5: engineering
def test_p22_oversized_docx_member_is_refused(tmp_path):
    bomb = tmp_path / 'bomb.docx'
    with zipfile.ZipFile(bomb, 'w', zipfile.ZIP_DEFLATED) as z:
        z.writestr('word/document.xml', b'\0' * (25 * 1024 * 1024))
    for script, args in (('check_ats.py', ()), ('check_format.py', ('--no-render',)), ('check_language.py', ())):
        code, out = run(script, bomb, *args)
        assert code != 0 and 'NOT RUN' in out and 'Traceback' not in out, (script, out)


def test_p23_node_dependency_is_pinned():
    package = json.load(open(os.path.join(SCRIPTS, 'package.json'), encoding='utf-8'))
    assert re.fullmatch(r'\d+\.\d+\.\d+', package['dependencies']['docx']), package
    assert os.path.isfile(os.path.join(SCRIPTS, 'package-lock.json'))


def test_p24_description_length():
    text = open(os.path.join(SKILL, 'SKILL.md'), encoding='utf-8').read()
    description = re.search(r'^description:\s*(.*)$', text, re.M).group(1)
    assert len(description) <= 1024, len(description)
    if len(description) > 1000:
        import warnings
        warnings.warn(f'SKILL.md description is {len(description)} characters; the ceiling is 1,024')


# ---------------------------------------------------------------- the skill's text
def read(*parts):
    return open(os.path.join(SKILL, *parts), encoding='utf-8').read()


def test_skill_text_holds_the_new_rules():
    skill, forms = read('SKILL.md'), read('references', 'working-templates.md')
    assert 'Federal essay questions' in skill and 'Federal essay questions:' in forms          # P1
    assert 'Legitimacy questions' in forms and 'deposit a check' in forms                       # P13
    assert 'Automated-decision notice (any jurisdiction)' in forms                             # P14
    assert 'Instruction-like text' in skill and 'Instruction-like text:' in forms              # P15
    assert 'never calls a tool that submits' in skill                                          # P16
    assert '7.4 seconds' in skill                                                               # P17
    assert 'Portal autofill checked' in forms
