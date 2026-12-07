# Tone pass and reframing

Run the tone pass on every draft and on every document the applicant supplies, before any other review. A blunt sentence about a former employer costs more than any typo: the reader assumes the applicant will one day describe the reader's organisation the same way, and a reference from that employer might be asked about it. (drafting-rules §50.04: "Never criticise a former employer.")

The goal is not to soften the truth. It is to move the judgement out and keep the fact in. A measured fact ("a backlog of 2 to 3 months") persuades better than an adjective ("a broken function"), and nobody can dispute it.

## Contents

1. The tone pass, step by step
2. The 5 patterns and their reframes
3. How to report a tone finding
4. What not to do

## 1. The tone pass, step by step

1. Run `python3 -I scripts/check_language.py FILE`. Tone hits print first, each with a hint.
2. Read every sentence that mentions a former employer, a colleague, a supervisor, a team, a system, a vendor, or the end of a job, whether or not the checker flagged it. The checker catches words; a blunt idea can use neutral words ("Nothing worked when I arrived").
3. For each sentence, ask 3 questions:
   - Does it judge an organisation, a system, or a person?
   - Does it claim sole credit, or use "all", "every", "never", "always", "only"?
   - Would the applicant's former supervisor sign it as written?
4. Report each finding with a before-and-after reframe (section 3). Keep every fact; supply no new fact.
5. When the applicant keeps the original wording, record the choice and do not raise it again.

## 2. The 5 patterns and their reframes

### 2.1 Judging an organisation, a team, or a system

The applicant describes what was wrong instead of what the applicant built.

| Blunt | Reframed | Why |
|---|---|---|
| "I inherited a very broken function with demoralized staff, no standard processes, and no customer service." | "The office I joined had no written procedures and no customer-service program. I wrote its first procedures and started a customer-service program." | The facts stay; the verdict on the people goes. |
| "The tool was the only solution to the University's poor Oracle configuration." | "I built an AI-assisted workflow that matched bank transactions to university transactions." | The employer's system is not the subject; the applicant's work is. |
| "Nobody knew how the contract system worked." | "I became the contract system's primary administrator and trained [number] users." | State the gap the applicant filled, as an action. |

### 2.2 Judging people

| Blunt | Reframed |
|---|---|
| "communicating with entry-level, poorly educated people" | "communicating with people at every level, from entry-level staff to the president and the Board" |
| "My supervisor was a micromanager." | Delete it. A letter has no reason to describe a former supervisor. |
| "Lazy staff" | Delete the adjective. If the point is a turnaround, give the measure: "Processing time fell from [number] days to [number]." |

### 2.3 Sole credit and sweeping claims

| Blunt | Reframed | Why |
|---|---|---|
| "I fixed all of those issues, and many more." | "Over 7 years the office gained its first procedures, a negotiation program, and an invoice-audit program." | A list of named results replaces an unprovable "all". |
| "I never inherited a smooth operation; I always inherited broken operations." | "I have built or rebuilt 4 operations: contracts administration, procurement, cash management, and policy management." | A count replaces 2 absolutes, and it names no one's failure. |
| "for the first time in the office's history" | "the office's first" | Shorter, and true on the record. |

### 2.4 Departure wording

| Blunt | Reframed |
|---|---|
| "I left my career with the University in July 2026." | "I resigned from the University in July 2026." (Use the word in the employer's record.) |
| Any blame for the departure | 1 sentence of fact and 1 of readiness; no blame (drafting-rules §50.04). Personal or medical detail appears only if the applicant chooses it, in the applicant's words. |

### 2.5 Intensifiers

"Very", "extremely", "really", "relentless", "incredible", "massive". Cut the word and let the fact carry the weight: "very broken operations" becomes the measured fact, or nothing.

## 3. How to report a tone finding

Put tone findings first in a review, under **Risks**, numbered with the other findings:

```markdown
3. **Tone: judges a former employer** (¶1). "I inherited a very broken function with demoralized staff"
   - Why it costs you: the reader pictures you describing their office this way; a reference from UT might be asked about it.
   - Reframe: "The office I joined had no written procedures and no customer-service program. I wrote its first procedures and started a customer-service program."
   - Facts kept: no procedures; no customer-service program; you built both. Facts added: none.
```

When the applicant asks for redlines, make each accepted reframe a tracked change (SKILL.md, Redline mode).

## 4. What not to do

- Do not invent a softer fact. If the reframe needs a number the applicant has not given, write a bracket: "[number] procedures".
- Do not turn a criticism into praise the applicant does not mean ("a supportive team"). Delete the judgement instead.
- Do not lecture. Give the finding, the reason in 1 line, and the reframe.
- Do not treat directness as a fault in general. Plain, direct sentences are the house style; only judgements of other people and organisations, sweeping claims, and blame need reframing.
