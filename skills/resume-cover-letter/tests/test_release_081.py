"""Field gates for posting terms. A hit counts once, on one line, and never as a score."""
import json
import os
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
SCRIPTS = os.path.join(HERE, '..', 'scripts')


def run(script, *args):
    proc = subprocess.run([sys.executable, '-I', os.path.join(SCRIPTS, script), *map(str, args)],
                          capture_output=True, text=True)
    return proc.returncode, proc.stdout + proc.stderr


def build(tmp_path, spec):
    spec_path = tmp_path / 'resume.json'
    out_path = tmp_path / 'resume.docx'
    spec_path.write_text(json.dumps(spec), encoding='utf-8')
    code, out = run('build_docx.py', spec_path, out_path)
    assert code == 0, out
    return str(out_path)


def base_spec(blocks):
    return {
        'font': 'Calibri', 'size_pt': 11, 'title': 'Resume: Dana Whitfield', 'author': 'Dana Whitfield',
        'blocks': [
            {'type': 'name', 'text': 'Dana Whitfield'},
            {'type': 'line', 'text': 'Tulsa, OK | 918-555-0142 | dana.whitfield@example.com'},
            *blocks,
        ],
    }


def test_counted_hit_names_the_line_and_ignores_a_repeat(tmp_path):
    posting = tmp_path / 'posting.txt'
    posting.write_text('Required\naccount reconciliation\n', encoding='utf-8')
    terms = tmp_path / 'terms.txt'
    terms.write_text('account reconciliation\n', encoding='utf-8')
    resume = build(tmp_path, base_spec([
        {'type': 'heading', 'text': 'Experience'},
        {'type': 'role', 'title': 'Accountant', 'dates': '2020 – 2024', 'org': 'North Bank'},
        {'type': 'bullet', 'text': 'Owned account reconciliation for the operating accounts.'},
        {'type': 'bullet', 'text': 'Owned account reconciliation again the next year.'},
    ]))
    code, out = run('check_terms.py', '--posting', posting, '--resume', resume, '--terms', terms)
    assert code == 0 and '%' not in out, out
    assert 'Terms on the resume (1): account reconciliation [bullet]' in out, out


def test_split_words_education_employer_and_denial_do_not_count(tmp_path):
    posting = tmp_path / 'posting.txt'
    posting.write_text('Required\nbank reconciliation\nSnowflake\nCPA\nOracle\n', encoding='utf-8')
    terms = tmp_path / 'terms.txt'
    terms.write_text('bank reconciliation\nSnowflake\nCPA\nOracle\n', encoding='utf-8')
    resume = build(tmp_path, base_spec([
        {'type': 'heading', 'text': 'Summary'},
        {'type': 'paragraph', 'text': 'A careful accountant.'},
        {'type': 'heading', 'text': 'Experience'},
        {'type': 'role', 'title': 'Accountant', 'dates': '2020 – 2024', 'org': 'Oracle Consulting'},
        {'type': 'bullet', 'text': 'Closed the bank accounts each night.'},
        {'type': 'bullet', 'text': 'Did not use Snowflake.'},
        {'type': 'heading', 'text': 'Education'},
        {'type': 'paragraph', 'text': 'CPA, State University, 2014'},
        {'type': 'heading', 'text': 'Skills'},
        {'type': 'paragraph', 'text': 'reconciliation, Excel'},
    ]))
    code, out = run('check_terms.py', '--posting', posting, '--resume', resume, '--terms', terms)
    assert code == 0 and '%' not in out, out
    assert 'Terms on the resume (' not in out, out
    assert 'bank reconciliation' in out and 'Terms in neither (1): bank reconciliation' in out, out
    assert 'Snowflake (denied on that line)' in out, out
    assert 'CPA (education line)' in out, out
    assert 'Oracle (employer line)' in out, out
