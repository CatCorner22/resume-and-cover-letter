#!/usr/bin/env python3
"""Read an employment offer or audit a position description (PD) for scope and level.

Usage:
    python3 -I check_offer_pd.py --offer OFFER_FILE
    python3 -I check_offer_pd.py --pd-audit PD_FILE

Offer mode (--offer) inventories economic terms and restrictive clauses so the applicant can set
optimal, target, and minimum negotiation numbers (drafting-rules §79.05) and flag legal clauses
for review with counsel. It gives factual observations, never legal advice.

Position-description mode (--pd-audit) evaluates an executive or senior position description across
5 compensable scope factors (Segal / Sibson MR15+ / Unclassified Executive and NASH multi-campus
governance rubrics), checks the 5 x 20% strategic duty-block structure, and flags tactical verb
openings that depress grade classification.

Exit code: 0 on completion, 2 on usage or read error.
"""
import argparse
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from check_consistency import read_doc

OFFER_CLAUSES = [
    ('Base compensation', re.compile(r'\b(?:base\s+salary|annual\s+salary|hourly\s+rate|\$[\d,]+)\b', re.I),
     'Confirm exact amount, pay interval, and exempt or non-exempt status.'),
    ('Bonus or variable pay', re.compile(r'\b(?:bonus|incentive|commission|target\s+award)\b', re.I),
     'Check whether the bonus is discretionary, formula-based, or prorated in year 1.'),
    ('Equity or long-term incentive', re.compile(r'\b(?:equity|stock\s+options?|rsu|restricted\s+stock|vesting)\b', re.I),
     'Check grant units vs dollar value, cliff, vesting schedule, and change-in-control acceleration.'),
    ('Sign-on or relocation repayment (clawback)',
     re.compile(r'\b(?:repay\w*|clawback|pro[- ]rata\s+return|sign[- ]on|relocation\s+allowance)\b', re.I),
     'Check whether repayment triggers on termination without cause or only on voluntary resignation.'),
    ('Severance and termination notice', re.compile(r'\b(?:severance|at[- ]will|notice\s+of\s+termination|good\s+reason)\b', re.I),
     'Check whether termination without cause or for good reason carries severance and benefits continuation.'),
    ('Intellectual property and prior inventions',
     re.compile(r'\b(?:intellectual\s+property|inventions?|work\s+made\s+for\s+hire|prior\s+inventions?)\b', re.I),
     'Check whether an exhibit lists prior work, open-source projects, and off-duty creations.'),
    ('Non-compete or non-solicitation',
     re.compile(r'\b(?:non[- ]compet\w*|non[- ]solicit\w*|restrictive\s+covenant)\b', re.I),
     'Record duration, geographic scope, and competitor definition; verify enforceability with counsel.'),
    ('Arbitration, venue, and fee shifting',
     re.compile(r'\b(?:arbitration|governing\s+law|venue|jury\s+trial|attorneys?\'?\s+fees)\b', re.I),
     'Record governing state law, forum, and whether arbitration is mandatory.'),
]

PD_FACTORS = [
    ('Enterprise or systemwide scope', ('enterprise-wide', 'systemwide', 'institution-wide', 'organization-wide')),
    ('Principal advisory autonomy', ('autonomy', 'principal strategic advisor', 'reports directly to the chief',
                                     'executive proxy')),
    ('Greenfield build complexity', ('from the ground up', 'foundational', 'first-generation', 'establish and lead')),
    ('Multi-unit or multi-campus governance (NASH systemness)',
     ('inter-institutional', 'multi-campus', 'statewide', 'across all operating units', 'systemness')),
    ('Terminal credential or seniority barrier',
     ('juris doctor', 'j.d.', 'state law license', 'law license', 'lean six sigma green belt',
      'm.d.', 'ph.d.', 'cpa', '15+ years', '15 years')),
]

TACTICAL_OPENINGS = [
    (re.compile(r'\bmanage\s+daily\s+operations\b', re.I),
     'Direct enterprise policy, operating standards, and resource allocation across the unit'),
    (re.compile(r'\bassist\s+the\s+(treasurer|controller|cfo|general\s+counsel|vice\s+president|director)\b', re.I),
     'Advise and represent the executive officer with delegated authority across assigned portfolios'),
    (re.compile(r'\bprovide\s+(?:leadership\s+)?support\s+to\s+(?:campuses|departments|units)\b', re.I),
     'Set and enforce cross-unit governance standards across campuses, departments, and operating units'),
    (re.compile(r'\bcreate\s+and\s+deliver\s+training\b', re.I),
     'Set institutional capability and compliance standards across operating units'),
]


def read_text(path):
    if path.lower().endswith('.docx'):
        return '\n'.join(read_doc(path)[0])
    with open(path, encoding='utf-8') as handle:
        return handle.read()


def run_offer(text):
    print('OFFER READING SHEET (factual inventory for §79.05 negotiation prep; not legal advice)')
    present, absent = [], []
    for label, pattern, note in OFFER_CLAUSES:
        m = pattern.search(text)
        if m:
            line = next((ln.strip() for ln in text.splitlines() if pattern.search(ln)), m.group(0))
            present.append((label, line[:180], note))
        else:
            absent.append((label, note))
    for label, snippet, note in present:
        print(f'[CHECK] Present — {label}: "{snippet}" -> {note}')
    for label, note in absent:
        print(f'[CHECK] Not stated in this document — {label}: ask whether a separate plan or agreement covers it ({note})')
    return 0


def run_pd(text):
    low = text.casefold()
    print('POSITION DESCRIPTION (PD) SCOPE AUDIT (Segal / Sibson MR15+ & NASH Rubric)')
    met = 0
    for label, terms in PD_FACTORS:
        found = [t for t in terms if t in low]
        if found:
            met += 1
            print(f'[PASS] {label}: matched ({", ".join(found)})')
        else:
            print(f'[CHECK] {label}: absent; add verifiable scope facts if true for this role')

    pct_blocks = [int(x) for x in re.findall(r'\b(\d{1,3})\s*%', text)]
    if pct_blocks:
        total_pct = sum(pct_blocks)
        if pct_blocks == [20, 20, 20, 20, 20]:
            print('[PASS] Strategic duty allocation: 5 equal 20% strategic blocks totaling 100%.')
        elif total_pct == 100:
            print(f'[CHECK] Duty weight percentages total 100% ({pct_blocks}), not 5 equal 20% strategic blocks; '
                  'confirm whether 5 equal 20% strategic pillars better reflect executive scope.')
        else:
            print(f'[CHECK] Duty weight percentages found ({pct_blocks}) sum to {total_pct}%, not 100%.')
    else:
        print('[CHECK] Duty weight allocation: no percentage duty blocks stated; Segal / Sibson executive PDs '
              'customarily group duties into 5 equal 20% strategic pillars (100% total).')

    for pattern, plain_swap in TACTICAL_OPENINGS:
        m = pattern.search(text)
        if m:
            print(f'[CHECK] Tactical wording "{m.group(0)}" lowers classification; plain executive form: "{plain_swap}".')

    band = 'MR15+ / Unclassified Executive ($200,000+)' if met >= 4 else 'Needs Executive Scope Elevation'
    print(f'[INFO] Compensable factors present: {met} of {len(PD_FACTORS)} ({band}).')
    return 0


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('--offer', help='offer letter or employment contract (.md, .txt, or .docx)')
    ap.add_argument('--pd-audit', help='position description draft (.md, .txt, or .docx)')
    args = ap.parse_args()
    if bool(args.offer) == bool(args.pd_audit):
        ap.error('give either --offer FILE or --pd-audit FILE')
    try:
        target = args.offer or args.pd_audit
        text = read_text(target)
    except Exception as error:
        print(f'[NOT RUN] could not read file: {error}')
        return 2
    return run_offer(text) if args.offer else run_pd(text)


if __name__ == '__main__':
    sys.exit(main())
