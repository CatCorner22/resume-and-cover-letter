# Term map method

A term map groups a posting's wording into concepts. For each concept it lists the posting's exact words, the applicant's own words for the same work, the field's standard words, and the words that look equivalent but claim more. It tells the drafter which wording is true for the applicant; it never decides whether the applicant did the work.

A finished term map: `examples/example-term-map.md` (28 concepts for a university chief financial officer posting).

## Contents

1. When to build one
2. Steps
3. Section layout
4. Usage rules
5. Checks before use

## 1. When to build one

- The applicant asks for synonyms, equivalent wording, or "how the posting says it".
- The posting comes from a field or an employer type that is new to the applicant (drafting-rules §50.01).
- The posting uses an employer's own name for a common unit, for example "Employment Services" for human resources.

For a quick application, a short table of 10 to 15 concepts in the requirement map is enough. Build the full file for a posting the applicant cares about.

## 2. Steps

1. **Fetch the posting at least 2 times.** A fetch tool returns a summary, not the page. Ask each fetch to quote the exact sentences that hold the key terms. Record a term as "exact" only when 2 readings agree word for word.
2. **Record what the posting does not say.** A list of common terms that the posting never uses (for example "risk management", "shared governance") stops a drafter from mirroring words that are not there.
3. **Group the terms into concepts.** 1 concept is 1 kind of work or 1 qualification. Use ID ranges: 10 usage rules; 20 the role and its setting; 30 finance or the core function; 40 the units that report to the role; 50 leadership and personal attributes; 60 qualifications.
4. **Search the applicant's records for each concept.** Quote the applicant's own wording and name the record. Write "None found" when the records hold nothing; that means only that the records are silent.
5. **Add the field's wording from a source.** Use a professional association, a standards body, a regulator, or the employer's own website. Cite each.
6. **Write the Exceptions line.** Name each near-synonym that claims a larger role, a wider scope, or a different function.
7. **Leave the group open.** Write `Open. Group: not assigned.` The applicant assigns done, similar, or never done.
8. **Regenerate and check.** If the living-reference skill is available, use its format and run its refresh script. Run `scripts/check_language.py` on the file.

## 3. Section layout

```markdown
### [40.01] Purchasing and procurement name 1 office at this employer

<!-- index: procurement | purchasing; strategic sourcing; contract management -->

- **Rule.** Treat "Purchasing" and "procurement" as 1 function at [Employer]: [plain description]. [S1; S12]
- **Elements.** Posting: "[exact term]", [where it appears]. Employer's website: "[term]" [S12]. Field: [standard term and source] [S11]. Applicant's records: "[the applicant's words]" [S2].
- **Exceptions.** Narrower or larger terms that do not name the same thing: [term]; [term].
- **Examples.** Drafter's alternatives: [term]; [term]. The applicant checks each against the records before use.
- **Open.** Group: not assigned.
- Last verified: YYYY-MM-DD
```

## 4. Usage rules

- **Exact term only for done work.** Use a posting's exact term only for a concept the applicant sorted into the done group, and use each term 1 time in the letter. (drafting-rules §40.04)
- **A near match is not a cover.** Do not treat a cosine, a stemmer, or a field weight as permission to swap a word. The words of one requirement stay on one line. A cousin product stays on the Exceptions line. (drafting-rules §20.10)
- **Similar group.** Use the applicant's own wording and state the exact level: "supplied data for the cash forecast", not "forecast cash".
- **Never-done group.** State adjacent experience in 1 short clause, state a learning path that is under way, or say nothing. (drafting-rules §50.03)
- **A near-synonym that claims more is a different concept.** "Office of 12" is not "12 direct reports". "Supplier diversity" is not "equal opportunity and affirmative action". "Reviewed a part of the financial statements" is not "prepared the financial statements".
- **Show an attribute by a fact.** Integrity, collaboration, and initiative go into a letter as an event, never as an adjective.

## 5. Checks before use

- Every "exact" term traces to 2 readings of the posting.
- Every "Applicant's records" line names its record.
- No section assigns a group on the applicant's behalf.
- The language checker reports no hit outside a quotation.
