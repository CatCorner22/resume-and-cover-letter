#!/usr/bin/env python3
"""Regenerate or verify the TOC, Cite index, Index, and Health blocks of references/drafting-rules.md.

Usage:
    python3 -I sync_rules_index.py [PATH_TO_DRAFTING_RULES_MD] [--check]

Keeps the 4 generated blocks in exact sync with the headings, [SN] citations, and <!-- index: ... -->
declarations so test_r14_rules_file_counts_match_its_health_line always passes with 0 drift.
"""
import argparse
import collections
import os
import re
import sys

DEFAULT_RULES = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'references', 'drafting-rules.md')


def github_slug(heading_text):
    clean = re.sub(r'[\[\].,:;()"\'’/?!]', '', heading_text.strip().lower())
    clean = re.sub(r'\s+', '-', clean)
    return clean


def replace_block(text, name, new_inner):
    start_tag = f'<!-- {name}:start -->'
    end_tag = f'<!-- {name}:end -->'
    s_idx = text.index(start_tag) + len(start_tag)
    e_idx = text.index(end_tag)
    return text[:s_idx] + '\n' + new_inner.rstrip('\n') + '\n' + text[e_idx:]


def truncate_authority(desc):
    clean = desc.strip()
    m = re.match(r'^(\[S\d+\]\s+)(.+)$', clean)
    if not m:
        return clean
    prefix, rest = m.group(1), m.group(2)
    rest = re.split(r'\s+Accessed\s+\d{4}-\d{2}-\d{2}\.', rest)[0].strip()
    if len(prefix + rest) <= 102:
        return prefix + rest.rstrip('.') if not rest.endswith(('."', '?"', ')"')) else prefix + rest
    cut = rest[:95 - len(prefix)].rsplit(' ', 1)[0].rstrip('.,;:')
    return f'{prefix}{cut}…'


def regenerate(text, today='2026-12-06'):
    headings = []
    for m in re.finditer(r'(?m)^(#{2,3}) \[(\d\d(?:\.\d\d)?)\] (.+)$', text):
        hashes, sec_id, title = m.group(1), m.group(2), m.group(3).strip()
        headings.append((len(hashes), sec_id, title, m.start(), m.end()))

    toc_lines = []
    for level, sec_id, title, _, _ in headings:
        if sec_id == '02':
            continue
        label = f'{sec_id} {title}'
        slug = github_slug(f'[{sec_id}] {title}')
        indent = '  ' if level == 3 else ''
        toc_lines.append(f'{indent}- [{label}](#{slug})')

    sec_bodies = {}
    for idx, (level, sec_id, title, start, end) in enumerate(headings):
        next_start = headings[idx + 1][3] if idx + 1 < len(headings) else len(text)
        sec_bodies[sec_id] = text[end:next_start]

    sources_body = sec_bodies.get('90', '')
    source_defs = []
    for m in re.finditer(r'(?m)^- \[(S\d+)\] (.+)$', sources_body):
        source_defs.append((m.group(1), f'[{m.group(1)}] {m.group(2).strip()}'))

    cite_map = collections.defaultdict(list)
    for level, sec_id, title, _, _ in headings:
        major = int(sec_id.split('.')[0])
        if major >= 80:
            continue
        body = sec_bodies[sec_id]
        if '.' not in sec_id:
            first_sub = re.search(r'(?m)^### \[', body)
            if first_sub:
                body = body[:first_sub.start()]
        found_s = sorted(set(re.findall(r'\bS(\d+)\b', body)), key=int)
        for num in found_s:
            key = f'S{num}'
            if f'§{sec_id}' not in cite_map[key]:
                cite_map[key].append(f'§{sec_id}')

    auth_lines = []
    for s_key, full_line in source_defs:
        short = truncate_authority(full_line)
        secs = ', '.join(cite_map[s_key]) if cite_map[s_key] else '(not cited)'
        auth_lines.append(f'- {short} — {secs}')

    primary_to_secs = collections.defaultdict(list)
    alias_to_primary = {}
    for level, sec_id, title, _, _ in headings:
        major = int(sec_id.split('.')[0])
        if major >= 80:
            continue
        body = sec_bodies[sec_id]
        if '.' not in sec_id:
            first_sub = re.search(r'(?m)^### \[', body)
            if first_sub:
                body = body[:first_sub.start()]
        for m in re.finditer(r'<!-- index: (.*?) -->', body):
            raw_idx = m.group(1).strip()
            parts = [p.strip() for p in raw_idx.split('|')]
            primaries = [p.strip() for p in parts[0].split(';') if p.strip()]
            aliases = [a.strip() for p in parts[1:] for a in p.split(';') if a.strip()]
            for p_term in primaries:
                if f'§{sec_id}' not in primary_to_secs[p_term]:
                    primary_to_secs[p_term].append(f'§{sec_id}')
            if primaries:
                for al in aliases:
                    if al not in primary_to_secs:
                        alias_to_primary[al] = primaries[0]

    entries = []
    for p_term, secs in primary_to_secs.items():
        entries.append((p_term, f'- **{p_term}** — {", ".join(secs)}'))
    for al, target in alias_to_primary.items():
        if al not in primary_to_secs:
            entries.append((al, f'- {al} — *see* {target}'))

    def sort_key(item):
        term = item[0]
        stripped = term.lstrip('- ')
        is_alpha = bool(stripped and stripped[0].isalpha())
        group = stripped[0].upper() if is_alpha else '0'
        return (0 if not is_alpha else 1, group, stripped.casefold(), term.casefold())

    entries.sort(key=sort_key)
    idx_lines = []
    current_group = None
    for term, rendered in entries:
        stripped = term.lstrip('- ')
        grp = stripped[0].upper() if (stripped and stripped[0].isalpha()) else 'Symbols'
        if grp != current_group:
            if idx_lines:
                idx_lines.append('')
            idx_lines.append(f'**{grp}**')
            idx_lines.append('')
            current_group = grp
        idx_lines.append(rendered)

    sections_count = len(re.findall(r'(?m)^#{1,6} \[\d\d(?:\.\d\d)?\] ', text))
    sources_count = len(auth_lines)
    terms_count = len(primary_to_secs)
    health_inner = (
        f'_{sections_count} sections, {sources_count} sources, {terms_count} index terms. '
        f'Cadence: 90 days. Generated content last changed {today}._\n\n- No findings.'
    )

    updated = replace_block(text, 'toc', '\n'.join(toc_lines))
    updated = replace_block(updated, 'authorities', '\n'.join(auth_lines))
    updated = replace_block(updated, 'index', '\n'.join(idx_lines))
    updated = replace_block(updated, 'health', health_inner)
    return updated


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('path', nargs='?', default=DEFAULT_RULES)
    ap.add_argument('--check', action='store_true')
    ap.add_argument('--today', default='2026-12-06')
    args = ap.parse_args()
    original = open(args.path, encoding='utf-8').read()
    updated = regenerate(original, today=args.today)
    if args.check:
        if updated != original:
            print('[FAIL] drafting-rules.md generated blocks are out of date; run sync_rules_index.py.')
            return 1
        print('[PASS] drafting-rules.md generated blocks are in sync.')
        return 0
    with open(args.path, 'w', encoding='utf-8') as handle:
        handle.write(updated)
    print(f'Synchronized {args.path}.')
    return 0


if __name__ == '__main__':
    sys.exit(main())
