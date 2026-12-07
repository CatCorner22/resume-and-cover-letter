"""Regression tests for release 0.6.3: the defects that the review of 0.6.2 found (R1 to R16), and the fixtures
that the 0.6.2 tests lacked (an encrypted PDF, an embedded file, a table read out of order)."""
import os, re, shutil, subprocess, sys, zipfile

import pytest

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from test_release_062 import (run, build, resume, to_pdf, gate, add_paragraphs, needs_pdf, fonts, NAME, CONTACT, NUM,
                              SCRIPTS, SKILL)

needs_qpdf = pytest.mark.skipif(not shutil.which('qpdf'), reason='needs qpdf to make the PDF fixture')


def federal(tmp_path, *lines):
    path = tmp_path / 'resume.txt'
    path.write_text('\n'.join(lines) + '\n', encoding='utf-8')
    return run('check_federal.py', path)


def fails(out):
    return [line for line in out.splitlines() if line.startswith('[FAIL]')]


# ---------------------------------------------------------------- R1 to R5: check_federal.py
def test_r1_role_line_that_ends_in_an_abbreviation_is_read(tmp_path):
    code, out = federal(tmp_path, 'Jordan Avery', 'Experience', 'Contract Specialist, Department of Energy',
                        '2019 – 2021, Washington, D.C.', '40 hours per week', '- Awarded 42 contracts.')
    assert code == 1 and 'year with no month' in out, out


def test_r1_role_line_longer_than_14_words_is_read(tmp_path):
    code, out = federal(tmp_path, 'Jordan Avery', 'Experience',
                        'Senior Contract Specialist and Contracting Officer Representative, Office of Acquisition '
                        'Management, Department of Energy, Washington DC | 2019 – 2021', '- Awarded 42 contracts.')
    assert code == 1 and 'year with no month' in out and 'no hours for' in out, out


def test_r2_no_role_line_is_a_check_that_did_not_run(tmp_path):
    code, out = federal(tmp_path, 'Jordan Avery', 'Experience', 'Contract Specialist, Department of Energy',
                        'I worked there from 2019 to 2021.', '- Awarded 42 contracts.')
    assert code == 1 and '[NOT RUN]' in out and 'no role line' in out, out
    assert re.search(r'\[CHECK\].*inside a bullet or a sentence', out), out


def test_r2_a_range_in_a_bullet_or_a_sentence_is_reported_once(tmp_path):
    docx = build(tmp_path, 'r', resume(NUM, extra=[{'type': 'bullet', 'text': 'Led audits from 2019 to 2021.'},
                                                   {'type': 'bullet', 'text': 'Ran training from 2016 to 2018.'}]))
    code, out = run('check_federal.py', docx)
    assert code == 0 and not fails(out), out
    assert len(re.findall(r'inside a bullet or a sentence', out)) == 1 and '2 date ranges' in out, out


@pytest.mark.parametrize('dates, form', [(('05/01/2019 – 08/31/2022', '06/01/2015 – 04/30/2019'), 'full dates'),
                                         (('05/19 – 08/22', '06/15 – 04/19'), '2-digit years'),
                                         (('05/2019 through 08/2022', '06/2015 until 04/2019'), 'through, until'),
                                         (('05/2019 – Now', '06/2015 – 04/2019'), 'Now')])
def test_r2_more_date_forms_count_as_role_lines(tmp_path, dates, form):
    code, out = federal(tmp_path, 'Jordan Avery', 'Experience', f'Contract Specialist, Department of Energy | {dates[0]}',
                        '- Awarded 42 contracts.', f'Purchasing Agent, Montgomery County | {dates[1]}',
                        '- Bought goods for 14 departments.')
    assert code == 1 and '0 hours-per-week statements for 2 roles' in out, (form, out)
    assert 'year with no month' not in out, (form, out)


def test_r2_year_alone_after_through_fails(tmp_path):
    code, out = federal(tmp_path, 'Jordan Avery', 'Experience', 'Contract Specialist | 2019 through 2021',
                        '40 hours per week')
    assert code == 1 and 'year with no month' in out, out


def test_r3_dates_above_the_title_keep_each_role_its_own_hours(tmp_path):
    code, out = federal(tmp_path, 'Jordan Avery', 'Experience', '05/2019 – 08/2022',
                        'Contract Specialist, Department of Energy', '40 hours per week', '06/2015 – 04/2019',
                        'Purchasing Agent, Montgomery County', '- Bought goods for 14 departments.')
    assert code == 1 and len(fails(out)) == 1, out
    assert 'Purchasing Agent' in fails(out)[0] and 'Contract Specialist' not in fails(out)[0], out
    assert 'Experience (' not in fails(out)[0], out


def test_r3_title_above_the_dates_with_hours_on_the_title_line(tmp_path):
    code, out = federal(tmp_path, 'Jordan Avery', 'Experience', 'Contract Specialist, 40 hours per week',
                        '05/2019 – 08/2022', 'Department of Energy', '- Awarded 42 contracts.',
                        'Purchasing Agent, 40 hours per week', '06/2015 – 04/2019', '- Bought goods.')
    assert code == 0 and not fails(out), out


@pytest.mark.parametrize('wording', ['40+ hours per week', 'Hours/week: 40', 'Hours: 40 per week', 'Hrs/wk: 40',
                                     '40-hour week', '40 hour work week', 'Weekly hours: 40', '37.5 hours per week'])
def test_r4_more_hours_wordings_pass(tmp_path, wording):
    _, out = run('check_federal.py', build(tmp_path, 'r', resume(NUM, wording)))
    assert not [line for line in fails(out) if 'hours' in line], out


@pytest.mark.parametrize('wording', ['Saved 40 hours per month', 'Open 24 hours, 7 days a week', 'Full-time'])
def test_r4_other_phrases_are_not_hours_per_week(tmp_path, wording):
    _, out = run('check_federal.py', build(tmp_path, 'r', resume(NUM, wording)))
    assert [line for line in fails(out) if 'no hours for' in line], out


def test_r5_a_month_in_digits_is_not_called_a_month_in_words(tmp_path):
    code, out = federal(tmp_path, 'Jordan Avery', 'Experience', 'Contract Specialist | 5/2019 – 8/2022',
                        '40 hours per week')
    assert code == 0 and 'month in words' not in out and 'another number form' in out, out


def test_r17_a_range_under_certifications_is_not_a_role(tmp_path):
    code, out = federal(tmp_path, 'Jordan Avery', 'Experience',
                        'Contract Specialist | 05/2019 – 08/2022 | 40 hours per week', '- Awarded 42 contracts.',
                        'Certifications', 'Certified Federal Contracts Manager, 2019 – 2024',
                        'Education', 'Wright State University, completed 05/2014, GPA 3.6')
    assert code == 0 and not fails(out), out
    assert re.search(r'\[CHECK\] 1 date ranges sit under a heading such as Certifications', out), out


def test_r17_a_role_under_a_heading_after_education_is_still_read(tmp_path):
    code, out = federal(tmp_path, 'Jordan Avery', 'Experience',
                        'Contract Specialist | 05/2019 – 08/2022 | 40 hours per week', '- Awarded 42 contracts.',
                        'Education', 'Wright State University, completed 05/2014, GPA 3.6',
                        'Military Service', 'Supply Sergeant, United States Army | 2008 – 2012')
    assert code == 1 and 'year with no month' in out and 'Supply Sergeant' in out, out


# ---------------------------------------------------------------- R6, R7, R16: gate.py
@needs_pdf
def test_r6_pdf_confirmed_does_not_lift_the_federal_page_count_block(tmp_path):
    if 'calibri' in subprocess.run(['fc-match', 'Calibri'], capture_output=True, text=True).stdout.lower():
        pytest.skip('Calibri is installed here, so no substitution happens')
    docx = build(tmp_path, 'r', resume(NUM), federal=True)
    _, out = gate('--resume', docx, '--resume-max-pages', 2, '--federal', '--pdf-confirmed', 'Pat Reader',
                  '--images-dir', tmp_path / 'img')
    assert re.search(r'B\d+\. \[NOT RUN\] 7\. PDF read-back \(resume\): r\.docx: the page count .* an estimate', out), out


@needs_pdf
def test_r7_a_pdf_made_under_not_ready_is_not_offered_for_sending(tmp_path):
    docx = build(tmp_path, 'r', resume(('2019 – 2022', NUM[1])), federal=True)
    code, out = gate('--resume', docx, '--resume-max-pages', 2, '--federal', '--emit-pdf', tmp_path / 'out',
                     '--images-dir', tmp_path / 'img')
    assert code == 1 and 'VERDICT: NOT READY' in out, out
    assert 'send this file' not in out and 'Do not send it' in out, out


def test_r16_announcement_limit_without_federal_is_reported(tmp_path):
    docx = build(tmp_path, 'r', resume(NUM))
    _, out = gate('--resume', docx, '--resume-max-pages', 2, '--announcement-limit', 5, '--images-dir', tmp_path / 'img')
    assert '--announcement-limit has no effect without --federal' in out, out


# ---------------------------------------------------------------- R8, R9, R10, R15: check_pdf.py
def test_r8_font_names_match_on_the_whole_name(tmp_path):
    from check_pdf import font_findings
    light = build(tmp_path, 'light', resume(NUM), font='Open Sans Light')
    row = fonts().replace('ABCDEF+Arial        ', 'ABCDEF+OpenSans-Light')
    assert 'OpenSans-Light' in row
    assert font_findings(row, light, False) == []
    assert font_findings(fonts(), light, False), 'a PDF drawn in Arial does not hold Open Sans Light'


HEADER = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:hdr xmlns:w="http://schemas.openxmlformats.org/'
          'wordprocessingml/2006/main"><w:p><w:r><w:t>Confidential applicant packet prepared Thursday</w:t></w:r></w:p>'
          '</w:hdr>')
REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'


def with_header(src, dst):
    zin = zipfile.ZipFile(src)
    with zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename).decode('utf-8') if item.filename.endswith(('.xml', '.rels')) else None
            if item.filename == 'word/document.xml':
                if 'xmlns:r=' not in data[:3000]:
                    data = data.replace('<w:document ', f'<w:document xmlns:r="{REL}" ', 1)
                data = re.sub(r'<w:sectPr([^>]*)>', r'<w:sectPr\1><w:headerReference w:type="default" r:id="rIdH1"/>',
                              data, count=1)
            elif item.filename == '[Content_Types].xml':
                data = data.replace('</Types>', '<Override PartName="/word/header1.xml" ContentType="application/vnd.'
                                    'openxmlformats-officedocument.wordprocessingml.header+xml"/></Types>')
            elif item.filename == 'word/_rels/document.xml.rels':
                data = data.replace('</Relationships>', f'<Relationship Id="rIdH1" Type="{REL}/header" '
                                    'Target="header1.xml"/></Relationships>')
            zout.writestr(item, zin.read(item.filename) if data is None else data.encode('utf-8'))
        zout.writestr('word/header1.xml', HEADER)
    return dst


@needs_pdf
def test_r9_header_text_is_not_reported_as_a_hidden_line(tmp_path):
    docx = with_header(build(tmp_path, 'r', resume(NUM)), str(tmp_path / 'header.docx'))
    _, out = run('check_pdf.py', docx, '--name', 'Jordan Avery')
    assert 'only in the PDF' not in out, out
    _, ats = run('check_ats.py', docx)
    assert re.search(r'\[FAIL\] No text in a header or footer', ats), ats


def title_findings(monkeypatch, tmp_path, title, author='Jordan Avery'):
    import check_pdf
    info = f'Title:          {title}\nAuthor:         {author}\nPages:          1\nEncrypted:      no\n' \
           'Page size:      612 x 792 pts (letter)\n'

    class Done:
        returncode, stdout, stderr = 0, info, ''
    monkeypatch.setattr(check_pdf, 'command', lambda args: Done())
    monkeypatch.setattr(check_pdf.shutil, 'which', lambda tool: '/usr/bin/' + tool)
    pdf = tmp_path / 'x.pdf'
    pdf.write_bytes(b'%PDF-1.4\n')

    class Args:
        max_pages, country, max_mb, name, employer, federal = None, 'US', 2.5, 'Jordan Avery', 'Acme', False
    return [m for lv, m in check_pdf.pdf_facts(str(pdf), Args, False) if lv == 'CHECK' and 'Title' in m]


def test_r10_title_property(monkeypatch, tmp_path):
    word = title_findings(monkeypatch, tmp_path, 'Microsoft Word - Resume.docx')
    assert len(word) == 1 and 'file name' in word[0] and 'Microsoft' not in word[0].split('shows')[1].split('"')[2], word
    assert title_findings(monkeypatch, tmp_path, 'JORDAN AVERY RESUME') == []
    assert title_findings(monkeypatch, tmp_path, 'Resume: Jordan Avery') == []
    assert title_findings(monkeypatch, tmp_path, 'Jordan Avery Resume for Acme') == []
    other = title_findings(monkeypatch, tmp_path, 'Jordan Avery Resume - Initech')
    assert len(other) == 1 and 'Initech' in other[0] and 'does not name Acme' in other[0], other
    assert 'names the wrong employer' not in other[0], other


@needs_pdf
def test_r15_unreadable_source_gives_1_not_run_and_no_word_list(tmp_path):
    pdf = to_pdf(tmp_path, build(tmp_path, 'r', resume(NUM)))
    bad = tmp_path / 'bad.docx'
    bad.write_bytes(b'not a zip archive')
    code, out = run('check_pdf.py', pdf, '--docx', bad, '--name', 'Jordan Avery')
    assert code == 1 and '[NOT RUN] could not read the source .docx' in out, out
    assert 'only in the PDF' not in out and 'no source .docx was given' not in out, out


# ---------------------------------------------------------------- R11, R12: check_format.py
def test_r11_federal_margin_floor_covers_the_resume_only(tmp_path):
    res = build(tmp_path, 'resume', resume(NUM), margin_inches=0.5, federal=True)
    letter = build(tmp_path, 'letter', NAME + CONTACT + [{'type': 'paragraph', 'text': 'Dear Hiring Manager,'}],
                   margin_inches=0.6)
    _, out = run('check_format.py', letter, res, '--no-render', '--margin-floor', 'resume.docx=0.5')
    assert re.search(r'letter\.docx: margin below 0\.75 inch', out), out
    assert not re.search(r'resume\.docx: margin below', out), out
    _, gated = gate('--letter', letter, '--resume', res, '--letter-max-pages', 1, '--resume-max-pages', 2, '--federal',
                    '--images-dir', tmp_path / 'img')
    assert re.search(r'letter\.docx: margin below 0\.75 inch', gated), gated
    assert not re.search(r'resume\.docx: margin below', gated), gated


def test_r12_age_label(tmp_path):
    clean = NAME + CONTACT + [{'type': 'heading', 'text': 'Experience'}] + [
        {'type': 'paragraph', 'text': t} for t in ('Taught students age 5 to 12 in an after-school program.',
                                                    'Managed a youth league (age 6-12).',
                                                    'Cut the average age 34 days of open receivables.')]
    _, out = run('check_format.py', build(tmp_path, 'clean', clean), '--no-render')
    assert 'age: Leave this off' not in out, out
    for n, text in enumerate(('Age: 45', 'Age 45', 'Dayton, OH | Age 45')):
        flagged = NAME + CONTACT + [{'type': 'paragraph', 'text': text}]
        _, out = run('check_format.py', build(tmp_path, f'flag{n}', flagged), '--no-render')
        assert 'age: Leave this off' in out, (text, out)


# ---------------------------------------------------------------- R13: check_consistency.roles, check_arithmetic.py
@pytest.mark.parametrize('dates', ['05/01/2019 – 08/31/2022', 'May 2019 – 08/2022', '05/2019 – August 2022'])
def test_r13_years_claim_is_checked_against_full_and_mixed_dates(tmp_path, dates):
    path = tmp_path / 'r.txt'
    path.write_text('Jordan Avery\nI have 20 years of experience in procurement.\nExperience\n'
                    f'Contract Specialist, Department of Energy | {dates}\n- Awarded 42 contracts.\n', encoding='utf-8')
    code, out = run('check_arithmetic.py', path, '--today', '2026-12-06')
    assert code == 1 and '[FAIL] "20 years of"' in out and '3 years and 4 months' in out, out


def test_r13_years_claim_with_no_dated_role_is_reported(tmp_path):
    path = tmp_path / 'r.txt'
    path.write_text('Jordan Avery\nI have 20 years of experience in procurement.\nExperience\n'
                    'Contract Specialist, Department of Energy | 2019 – 2022\n', encoding='utf-8')
    code, out = run('check_arithmetic.py', path, '--today', '2026-12-06')
    assert code == 1 and re.search(r'\[CHECK\] "20 years of": .*no role with a month and a year', out), out


# ---------------------------------------------------------------- R14: references/drafting-rules.md
def test_r14_rules_file_counts_match_its_health_line():
    text = open(os.path.join(SKILL, 'references', 'drafting-rules.md'), encoding='utf-8').read()
    health = re.search(r'_(\d+) sections, (\d+) sources, (\d+) index terms\.', text)
    assert health, 'no health line'
    block = lambda name: text.split(f'<!-- {name}:start -->')[1].split(f'<!-- {name}:end -->')[0]
    sections = len(re.findall(r'(?m)^#{1,6} \[\d\d(?:\.\d\d)?\] ', text))      # every heading with an ID
    sources = len(re.findall(r'(?m)^- \[S\d+\] ', block('authorities')))
    terms = len(re.findall(r'(?m)^- \*\*', block('index')))
    assert (sections, sources, terms) == tuple(int(x) for x in health.groups()), (sections, sources, terms, health.group(0))
    declared = {t.strip() for line in re.findall(r'<!-- index: (.*?) -->', text) for t in re.split(r'[|;]', line)}
    listed = set(re.findall(r'(?m)^- \*\*(.+?)\*\*', block('index')))
    assert listed <= declared, sorted(listed - declared)


# ---------------------------------------------------------------- fixtures that the 0.6.2 tests lacked
@needs_pdf
@needs_qpdf
def test_pdf_encrypted_and_embedded_file(tmp_path):
    docx = build(tmp_path, 'r', resume(NUM))
    pdf = to_pdf(tmp_path, docx)
    locked, attached, note = str(tmp_path / 'locked.pdf'), str(tmp_path / 'attached.pdf'), tmp_path / 'note.txt'
    note.write_text('attachment')
    subprocess.run(['qpdf', pdf, '--encrypt', '', 'owner', '256', '--', locked], check=True, capture_output=True)
    subprocess.run(['qpdf', pdf, '--add-attachment', str(note), '--', attached], check=True, capture_output=True)
    code, out = run('check_pdf.py', locked, '--docx', docx, '--name', 'Jordan Avery')
    assert code == 1 and '[FAIL] the PDF is encrypted' in out, out
    code, out = run('check_pdf.py', attached, '--docx', docx, '--name', 'Jordan Avery')
    assert re.search(r'\[CHECK\] the PDF holds 1 embedded file', out), out
    code, out = run('check_pdf.py', attached, '--docx', docx, '--name', 'Jordan Avery', '--federal')
    assert code == 1 and re.search(r'\[FAIL\] the PDF holds 1 embedded file', out), out


def cell(text):
    return ('<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr><w:p><w:r><w:t xml:space="preserve">'
            f'{text}</w:t></w:r></w:p></w:tc>')


@needs_pdf
def test_table_read_out_of_order_fails_and_columns_fail_parse_safety(tmp_path):
    base = build(tmp_path, 'r', resume(NUM))
    rows = [('Dates column alpha 2019', 'Buyer Alpha Corporation'), ('Dates column bravo 2017', 'Clerk Bravo Company'),
            ('Dates column charlie 2015', 'Intern Charlie Group')]
    table = ('<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/>'
             '<w:gridCol w:w="4500"/></w:tblGrid>' + ''.join(f'<w:tr>{cell(a)}{cell(b)}</w:tr>' for a, b in rows) +
             '</w:tbl>')
    tabled = str(tmp_path / 'table.docx')
    add_paragraphs(base, tabled, table)
    text = subprocess.run(['pdftotext', to_pdf(tmp_path, tabled), '-'], capture_output=True, text=True).stdout
    code, out = run('check_pdf.py', tabled, '--name', 'Jordan Avery')
    if text.index('bravo 2017') < text.index('Alpha Corporation'):          # this poppler reads the table by column
        assert code == 1 and re.search(r'\[FAIL\].*short lines are out of order', out), out
    else:
        assert 'out of order' not in out, out
    columns = str(tmp_path / 'columns.docx')
    zin = zipfile.ZipFile(base)
    with zipfile.ZipFile(columns, 'w', zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == 'word/document.xml':
                data = re.sub(r'<w:sectPr([^>]*)>', r'<w:sectPr\1><w:cols w:num="2" w:space="720"/>',
                              data.decode('utf-8'), count=1).encode('utf-8')
            zout.writestr(item, data)
    _, ats = run('check_ats.py', columns)
    assert re.search(r'\[FAIL\] One column', ats), ats
