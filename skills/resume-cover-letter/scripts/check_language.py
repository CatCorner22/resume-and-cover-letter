#!/usr/bin/env python3
"""Flag wording that needs optimising before a cover letter or resume goes out.

Usage:
    python3 -I check_language.py [--spacing] [--long N] [--gate] FILE [FILE ...]   (.md, .txt, or .docx)
    --gate prints each hit as a [CHECK] line, the form the issue gate reads.
    python3 -I check_language.py --self-test

Checks, in this order:
1. Tone (most important): judging a former employer, a team, or a system;
   judging people; sole credit and sweeping claims; departure wording;
   intensifiers. Each tone hit prints a hint for the reframe. The full method
   is in references/tone-and-reframing.md.
2. Plain language (references/plain-language.md §3): legalese, doublets,
   wordy phrases with a plain swap, nominalizations, duty phrases in place of
   results, fake subjects, hedges, vague words, slashes and other ambiguity,
   contractions, the passive voice, sentences longer than N words (default
   30), and acronyms that the document never spells out.
3. Machine-text marks (drafting-rules §40.08): 3 or more bullets in a row that
   each begin with an "-ing" verb, and a paragraph of 4 or more sentences of
   nearly uniform length. Repeats: any run of 6 words that appears in 2 places
   (a duplicate bullet or fact).
4. Barred words from the house rules, stock phrases, and absolute words.
5. Punctuation: a parenthesis that opens and never closes.
6. With --spacing: 2 spaces between words or sentences (off by default,
   because some writers put 2 spaces after a period on purpose;
   check_format.py checks that the spacing is consistent).
7. A readability report for each file (plain-language.md §4): words,
   sentences, average sentence length, Flesch Reading Ease, Flesch-Kincaid
   grade. The house screen is an average of 20 words or fewer and a grade of
   12 or lower; a score is a screen, not a goal.

A hit is a prompt to read the sentence, not a verdict. The checker catches
words; it cannot catch every blunt idea or every ambiguity, so the tone pass
also includes a read of every sentence that mentions a former employer, a
colleague, a system, or the end of a job.

--self-test runs built-in sentences and fails if any blunt sentence passes the
tone checks, any neutral sentence is flagged for tone, any unplain sentence
passes the plain-language checks, or any plain sentence is flagged.

Exit code: 0 with no hits, 1 with hits (or a failed self-test).
"""
import html, os, re, sys, zipfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from docx_io import open_docx

# ---------------------------------------------------------------- tone
TONE = [
    ('tone: judges a former employer, a team, or a system',
     'Remove the judgement. Keep the measurable fact (a count, a backlog, a missing document) and say what you built.',
     [r'\bmess(?:y)?\b', r'\bbroken\b', r'\bdemorali[sz]ed\b', r'\bincompeten\w*', r'\binept\b', r'\btoxic\b',
      r'\bdysfunction\w*', r'\bchao(?:s|tic)\b', r'\bdisast\w*', r'\bnightmare\b', r'\bterrible\b', r'\bawful\b',
      r'\bhorrible\b', r'\bworst\b', r'\buseless\b', r'\bclueless\b', r'\bcareless\b', r'\bsloppy\b',
      r'\bmismanag\w*', r'\bneglect\w*', r'\bmicromanag\w*', r'\bbureaucra\w*', r'\bred tape\b',
      r'\bdumpster fire\b', r'\bbehind the times\b', r'\bineffective\b', r'\bunprofessional\b',
      r'\b(?:bad|poor|weak|failed|failing|flawed)\s+(?:\w+\s+)?(?:management|leadership|configuration|'
      r'decisions?|systems?|process(?:es)?|culture|planning|implementation|setup|design)\b',
      r'\b(?:no ?one|nobody)\s+(?:cared|knew|bothered|wanted|understood)\b',
      r'\brefused to\b', r'\boffice politics\b',
      r'\bnothing (?:worked|was working|functioned)\b', r'\beverything was (?:wrong|broken|a mess)\b',
      r'\b(?:inherited|took over|walked into)\b[^.;]{0,70}\b(?:no|without|nothing|broken|mess|failing|problems?)\b']),
    ('tone: judges people',
     'Describe the range of people you worked with, not their ability, education, or attitude.',
     [r'\bpoorly[- ]educated\b', r'\buneducated\b', r'\bignorant\b', r'\bstupid\b', r'\bidiot\w*', r'\bunqualified\b',
      r'\blazy\b', r'\bdead weight\b', r'\blow-level (?:people|staff|employees|workers)\b',
      r'\b(?:difficult|demanding|unreasonable|impossible)\s+(?:boss|supervisor|manager|people|staff|colleagues?)\b',
      r'\b(?:did not|didn\'t) care\b',
      # insults and blame aimed at a manager, a colleague, or an employer (red-team RT-10)
      r'\b(?:clowns?|jerks?|fools?|morons?|liars?|bull(?:y|ies)|tyrants?|a joke|garbage|trash|pathetic|hopeless|'
      r'ridiculous|spineless|two-faced|backstabb\w*)\b', r'\bbotch\w*', r'\bscrew(?:ed|ing)\b',
      r'\b(?:could not|couldn\'t|would not|wouldn\'t|can\'t|cannot) be bothered\b',
      r'\bdid (?:everything|it all|all the work) myself\b', r'\bunder the bus\b',
      r'\bhad it in for me\b', r'\bunfair(?:ly)?\b', r'\bplayed favou?rites\b', r'\bthrew me\b']),
    ('tone: sole credit or sweeping claim',
     'Name your part and give a count. A reader or a reference can dispute "all", "only", and "single-handedly".',
     [r'\bI\s+(?:fixed|solved|resolved|turned around)\s+(?:all|every\w*)\b', r'\bsingle-?handedly\b', r'\bI alone\b',
      r'\bthe only (?:solution|one|person|reason|way)\b', r'\b(?:always|never) inherited\b', r'\bI always\b',
      r'\bI never\b', r'\band many more\b', r'\bno one else\b', r'\bthe strongest reputation\b',
      r'\bthe best (?:team|office|department|unit)\b', r'\bfor the first time in [^.]{0,30}history\b']),
    ('tone: departure wording',
     'Use the word in the former employer\'s record ("resigned"), in 1 sentence, with no blame (drafting-rules §50.04).',
     [r'\bleft my (?:career|job|position|post|role)\b', r'\bfired\b', r'\blet (?:me |us |him |her |them )?go\b',
      r'\bgot rid of\b', r'\bpushed (?:me |us )?out\b', r'\bshown the door\b', r'\bdismissed\b', r'\bterminated\b',
      r'\bforced (?:out|to resign|to leave)\b', r'\bpushed out\b', r'\blaid off\b', r'\bquit\b',
      r'\bwalked away\b', r'\bhad no choice\b']),
    ('tone: intensifier',
     'Cut the intensifier and let the fact carry the weight.',
     [r'\bvery\b', r'\bextremely\b', r'\breally\b', r'\bhugely\b', r'\brelentless\w*', r'\bincredibl\w*',
      r'\btremendous\w*', r'\bmassive\w*']),
]

# ---------------------------------------------------------------- plain language (plain-language.md §3)
# Past participles, after the fallback scan in the owner's one-way-optimal-language skill.
_P = (r"(?:\w{2,}ed|cut|put|set|read|hit|shut|hurt|spread|cast|shed|upset|run|overcome|done|given|taken|"
      r"mistaken|shaken|made|seen|written|known|shown|grown|thrown|blown|drawn|withdrawn|sworn|torn|worn|"
      r"born|found|told|held|withheld|kept|left|built|brought|bought|caught|taught|thought|sought|sent|"
      r"spent|meant|dealt|felt|led|misled|fed|bred|lit|met|paid|laid|said|sold|driven|hidden|broken|"
      r"chosen|frozen|spoken|stolen|forgotten|begun|struck|stuck|understood|beaten|bitten|eaten|forbidden|"
      r"ridden|proven|swollen|bound|lost|shot|heard|dug|hung|won)")
# Words that end in -ed but are not participles, and participles that describe a state (plain-language.md S1).
_NOT = (r"(?!(?:need|bed|red|seed|feed|speed|bleed|breed|proceed|exceed|succeed|hundred|sacred|naked|wicked|"
        r"interested|excited|qualified|experienced|skilled|committed|motivated|based|located|certified|"
        r"licensed|pleased|honou?red|prepared)\b)")
_ADV = (r"(?:\s+(?:\w+ly|not|n't|also|only|then|often|usually|always|never|already|still|just|all|now|again|"
        r"been|being|be))*")
PASSIVE = (rf"\b(?:am|is|are|was|were|be|been|being|isn't|aren't|wasn't|weren't|get|gets|got|gotten|getting)"
           rf"{_ADV}\s+{_NOT}{_P}\b")
CONTRACTION = (r"\b(?:I'm|I've|I'll|I'd|we're|we've|we'll|you're|they're|it's|that's|there's|let's|what's|who's|"
               r"can't|won't|don't|doesn't|didn't|isn't|aren't|wasn't|weren't|haven't|hasn't|hadn't|couldn't|"
               r"wouldn't|shouldn't)\b")

PLAIN = [
    ('plain: legalese or archaism', [
        (r'\b(?:enclosed|attached) please find\b|\bplease find (?:attached|enclosed)\b', 'I have attached'),
        (r'\b(?:as )?per your request\b', 'as you asked'),
        (r'\bas per\b', 'under, or as'),
        (r'\bhere(?:in|by|to|under|after|with|of)\b', 'cut it, or name the document'),
        (r'\bthere(?:in|of|to|under|after|by)\b', 'name the thing'),
        (r'\bwhere(?:in|by|of|upon)\b', '"in which" or "by which", or split the sentence'),
        (r'\baforementioned\b|\baforesaid\b', 'the, this, or that'),
        (r'\bpursuant to\b', 'under'),
        (r'\bwhereas\b', 'because, or while'),
        (r'\bhenceforth\b', 'from now on'),
        (r'\bkindly\b', 'please, or cut it'),
        (r'\bat your earliest convenience\b', 'name a time, or cut it'),
        (r'\bplease do not hesitate to\b', 'please'),
        (r'\bthe undersigned\b', 'I'),
        (r'\bsaid (?=(?:contract|agreement|document|position|role|office|company|employer|system|policy)\b)',
         'the, this, or that'),
    ]),
    ('plain: doublet', [
        (r'\beach and every\b', 'each, or every'), (r'\bany and all\b', 'all, or any'),
        (r'\bfirst and foremost\b', 'first'), (r'\bfull and complete\b', 'complete'),
        (r'\bnull and void\b', 'void'), (r'\bunless and until\b', 'unless'), (r'\bif and when\b', 'if, or when'),
        (r'\baid and assist\b', 'help'), (r'\bcease and desist\b', 'stop'), (r'\bpart and parcel\b', 'part'),
        (r'\bvarious and sundry\b', 'name them'), (r'\bsole and exclusive\b', 'sole, or exclusive'),
        (r'\bover and above\b', 'beyond'), (r'\bways and means\b', 'means'), (r'\bgoals and objectives\b', 'goals'),
    ]),
    ('plain: wordy phrase', [
        (r'\bin order to\b', 'to'), (r'\bin an effort to\b', 'to'), (r'\bfor the purpose of\b', 'to, or for'),
        (r'\bprior to\b', 'before'), (r'\bsubsequent to\b', 'after'), (r'\bsubsequently\b', 'later, or then'),
        (r'\bcommenc\w*', 'start'), (r'\bendeavou?r\w*', 'try'), (r'\bapproximately\b', 'about'),
        (r'(?<!-)\bassist(?:ed|s|ing)?\b', 'help'), (r'\bassistance\b', 'help'), (r'\bsufficient\b', 'enough'),
        (r'\bin the event (?:that|of)\b', 'if'), (r'\b(?:due|owing) to the fact that\b', 'because'),
        (r'\bin light of the fact that\b', 'because'), (r'\bdespite the fact that\b', 'although'),
        (r'\bthe fact that\b', 'cut it, or write "that"'), (r'\bat (?:this point in time|the present time)\b', 'now'),
        (r'\ba (?:large |small )?number of\b', 'give the count'),
        (r'\b(?:is|are|was|were) able to\b', 'can, or could'), (r'\b(?:has|have|had) the ability to\b', 'can, or could'),
        (r'\bwhether or not\b', 'whether (keep "or not" only when it adds meaning)'),
        (r'\bsuccessfully (?:completed|implemented|launched|managed|led|delivered)\b', 'cut "successfully"; the result shows it'),
        (r'\bend result\b', 'result'), (r'\bpast experience\b', 'experience'), (r'\bfuture plans\b', 'plans'),
        (r'\bwith (?:regard|respect) to\b|\bin regard to\b|\bregarding\b', 'about'),
        (r'\bin close proximity\b', 'near'),
        (r'\bon a (?:daily|weekly|monthly|regular|consistent) basis\b', 'every day, every week, or the interval'),
        (r'\bcollaborated? together\b', 'collaborated'), (r'\bin terms of\b', 'cut it, or write "in" or "for"'),
    ]),
    ('plain: nominalization', [
        (r'\b(?:made|make|makes|making) (?:a |the )?decisions?\b', 'decided'),
        (r'\b(?:conducted|conduct|conducts|performed|perform|carried out|did) (?:an? |the )?'
         r'(?:analysis|review|audit|assessment|evaluation|investigation|study|inventory)\b',
         'use the verb: analyzed, reviewed, audited, assessed'),
        (r'\b(?:provided|provide|provides|providing) (?:\w+ )?(?:assistance|support|guidance|training)\b',
         'use the verb: helped, supported, guided, trained'),
        (r'\b(?:gave|give|gives) consideration\b', 'considered'),
        (r'\b(?:made|make|makes) (?:an? )?(?:improvement|reduction|recommendation|change|adjustment)s?\b',
         'use the verb: improved, reduced, recommended, changed'),
        (r'\b(?:achieved|achieve|achieves) (?:an? )?(?:reduction|increase|improvement)\b',
         'use the verb: reduced, increased, improved'),
        (r'\b(?:took|take|takes) action\b', 'acted, or name the action'),
        (r'\bresulted in (?:the )?(?:creation|reduction|elimination|improvement|implementation) of\b',
         'use the verb: created, reduced, eliminated'),
        (r'\b(?:the )?(?:implementation|utilization|facilitation|establishment|completion) of\b',
         'use the verb: implemented, used, established, completed'),
    ]),
    ('plain: duty phrase, not a result', [
        (r'\bresponsible for\b|\bduties included\b|\b(?:was |were )?tasked with\b|\bin charge of\b',
         'state what you did and what changed'),
        (r'\binvolved in\b|\bhelped (?:with|to)\b|\bparticipated in\b|\bworked on\b',
         'name your part and the result'),
        (r'\bexposure to\b|\bfamiliar(?:ity)? with\b|\bhands-on experience\b',
         'say what you did with it, or how often'),
    ]),
    ('plain: fake subject', [
        (r'\bthere (?:is|are|was|were|will be|has been|have been)\b', 'name the real subject and give it the verb'),
        (r'\bit (?:is|was) (?:important|essential|critical|necessary|clear|worth noting) (?:that|to)\b', 'cut it; state the point'),
        (r'\bit should be noted\b', 'cut it'),
    ]),
    ('plain: hedge or filler', [
        (r'\bI (?:believe|feel|think|hope|trust|guess)\b', 'state the fact; the evidence carries it'),
        (r'\b(?:just|basically|actually|simply|truly|quite|rather|somewhat|fairly|literally)\b', 'cut it'),
        (r'\bin fact\b|\bneedless to say\b|\bit goes without saying\b', 'cut it'),
    ]),
    ('plain: vague word', [
        (r'\b(?:various|numerous|several|multiple|countless|myriad|many)\b', 'give the count, or name them'),
        (r'\b(?:significant|substantial|considerable|extensive)(?:ly)?\b', 'give the figure'),
        (r'\ba (?:wide )?(?:variety|range) of\b|\blots of\b|\ba lot of\b', 'name them, or give the count'),
        (r'\betc\.?(?=\W|$)|\band so on\b|\bamong others\b', 'give the full list, or name the class'),
    ]),
    ('plain: ambiguity', [
        (r'(?<![:/\w.])\b[A-Za-z]{2,}/[A-Za-z]{2,}\b(?!/)', 'write "X or Y or both", "or", or "and"'),
        (r'\brespectively\b', 'write 1 sentence for each pair'),
        (r'\bthe (?:former|latter)\b', 'repeat the noun'),
    ]),
    ('plain: contraction', [
        (CONTRACTION, 'write the full form for a formal employer, and use 1 style in both documents'),
    ]),
    ('grammar: subject-verb disagreement (common patterns)', [
        (r'\b(the|a|an)\s+\w+\s+(are|were|have)\b', 'check number agreement'),
        (r'\b(they|we|you)\s+(is|was|has)\b', 'pronoun-verb number'),
        (r'\b(he|she|it)\s+(are|were|have)\b', 'pronoun-verb number'),
    ]),
    ('grammar: dangling or misplaced modifier risk', [
        (r'^\s*(?:After|Before|While|When|Although|Because)\s+\w+ing\b', 'ensure the subject of the main clause is the actor'),
    ]),
    ('grammar: pronoun consistency', [
        (r'\b(one)\s+\w+\s+(their|they)\b', 'keep pronoun number consistent'),
        (r'\b(each|every|either|neither)\s+\w+\s+(their|they)\b', 'prefer singular or rewrite'),
    ]),
    ('proof: common confusions', [
        (r'\baffect\b(?!\s+the)', 'affect (verb) vs effect (noun) — verify'),
        (r'\beffect\b(?!\s+(?:of|on|is|was))', 'effect (noun) vs affect (verb) — verify'),
        (r'\bits\b(?!\s+\w+ing)', 'its (possessive) vs it\'s (it is)'),
        (r'\btheir\s+is\b', 'their is / there is / they\'re'),
        (r'\bthen\b(?=\s+(?:I|we|the|a))', 'then (time) vs than (comparison)'),
    ]),
    ('plain: passive voice', [
        (PASSIVE, 'name the actor and make it the subject; a state ("I am licensed") can stay'),
    ]),
]

COMMON_ACRONYMS = {
    'US', 'USA', 'CEO', 'CFO', 'COO', 'CIO', 'CTO', 'CPA', 'JD', 'MBA', 'BA', 'BS', 'BBA', 'MA', 'MS', 'PHD',
    'HR', 'IT', 'AI', 'ATS', 'PDF', 'LLC', 'LLP', 'INC', 'OK', 'UK', 'EU', 'ID', 'DC', 'GPA', 'ROI', 'KPI',
    'AM', 'PM', 'FAQ', 'URL',
}
STATES = set('AL AK AZ AR CA CO CT DE FL GA HI ID IL IN IA KS KY LA ME MD MA MI MN MS MO MT NE NV NH NJ NM '
             'NY NC ND OH OK OR PA RI SC SD TN TX UT VT VA WA WV WI WY'.split())

# ---------------------------------------------------------------- other checks
BARRED = [
    r'\bsanction', r'\btabl(?:ed|ing)\b', r'\bmoot\b', r'\boversight\b', r'\boverlook', r'\btransparen',
    r'\bscan(?:s|ned|ning)?\b', r'\bfine\b', r'\btoss(?:ed)? out\b', r'\bcleave', r'\bdust(?:ed|ing)?\b',
    r'\bbolt(?:ed|ing)?\b',
    # "left" only for remaining ("3 left") or departed ("I left the firm"), not "left margin".
    r'\b(?:\d+|none|nothing|what|anything|little|few|several|many)\s+left\b',
    r'\b(?:I|we|they|he|she|who)\s+left\b',
    r'\bleft\s+(?:the|a|an|my|our|his|her|their|that|this)\b',
    r'\bforthwith\b', r'\bmidnight\b', r'\bbi(?:weekly|monthly|annual|ennial)',
    # "may" only for doubt ("it may", "may be"), not the month May and not a permission word.
    r'\b(?:it|this|that|there|which|who)\s+may\b',
    r'\bmay\s+(?:be|have|not|also|need|seem|appear|include|result|cause|require)\b',
    r'\bbest efforts\b', r'\bcommercially reasonable efforts\b', r'\bmaterial(?:ly)?\b',
    r'\brepresents and warrants\b', r'\bshall\b', r'\buntil\b', r'\bbetween\b', r'\bprovided(?:,)? (?:however, )?that\b',
    r'\bwithout limitation\b', r'\bnot limited to\b', r'\bhold harmless\b', r'\bsole discretion\b',
    r'\bcondition (?:precedent|subsequent)\b', r'\bsuch\b', r'\bdeem', r'\bterms and conditions\b',
    r'\btrue and correct\b', r'\band/or\b', r'\bexcept as provided\b',
]
STOCK = [
    r'\bproven track record\b', r'\bresults-driven\b', r'\bteam player\b', r'\bpassionate\b', r'\bthrilled\b',
    r'\bdedicated\b', r'\bleverag', r'\butili[sz]', r'\bfacilitat', r'\boptimi[sz]', r'\bstreamlin',
    r'\bfurthermore\b', r'\bmoreover\b', r'\badditionally\b', r'\bspearhead', r'\borchestrat',
    r'\bI am writing to\b', r'\bfast learner\b', r'\bhard worker\b', r'\bself-starter\b',
    # hedged, formal openers (drafting-rules §40.08)
    r'\bI would like to (?:express|apply|submit)\b', r'\bI wish to apply\b', r'\bplease accept (?:this|my)\b',
    r'\bI am (?:excited|delighted|eager) to apply\b', r'\bI believe I would be a (?:great|good|strong|perfect) fit\b',
    r'\bI am confident that I\b', r'\bwith great (?:interest|enthusiasm)\b',
    # the books' lists of stock and machine-sounding wording (drafting-rules §40.03, §40.08)
    r'\brobust\b', r'\bpivotal\b', r'\bseamless', r'\bparadigm', r'\bsynerg', r'\bI possess\b',
    r'\bdynamic (?:company|team|organi[sz]ation|environment)\b', r'\bvaluable asset\b', r'\bunique perspective\b',
    r'\beager to learn\b', r'\b(?:great|perfect|ideal|excellent) fit\b', r'\bskills? (?:and experience )?align',
    r'\bI believe (?:that )?my (?:skills|experience|background)\b', r'\bI am confident\b',
    r'\bI hope you will consider\b', r'\bat your earliest convenience\b',
    r'\bI look forward to hearing from you\b', r'\bthank you for your time and consideration\b',
    r'\bdetail-oriented\b', r'\bgo-getter\b', r'\bthink outside the box\b', r'\bwear many hats\b',
    r'\bhit the ground running\b', r'\bin today\'s (?:fast-paced|competitive|ever-changing)\b',
    r'\bfast-paced\b', r'\bcutting-edge\b', r'\bworld-class\b', r'\bbest-in-class\b', r'\bgame-chang',
]
# Verbs that claim more than most records support (§40.05). Check each against the record.
BIG_VERBS = [r'\bchampioned\b', r'\barchitected\b', r'\bmasterminded\b', r'\bpioneered\b', r'\brevolutioni[sz]ed\b',
             r'\btransformed\b', r'\boverhauled\b', r'\bowned\b', r'\bdrove\b']
ABSOLUTE = [r'\bnever\b', r'\balways\b', r'\ball of\b', r'\bevery\b', r'\beach\b', r'\bonly\b', r'\bfirst-ever\b']

OTHER = [('barred', None, BARRED), ('stock phrase', None, STOCK),
         ('verb size: confirm the record supports this verb', None, BIG_VERBS),
         ('absolute: check it is literally true', None, ABSOLUTE)]


def _groups():
    """Yield (label, hint, pattern) in priority order: tone, plain language, then the other checks."""
    for label, hint, pats in TONE:
        for pat in pats:
            yield label, hint, pat
    for label, pairs in PLAIN:
        for pat, swap in pairs:
            yield label, swap, pat
    for label, hint, pats in OTHER:
        for pat in pats:
            yield label, hint, pat


_COMPILED = None
_MONTH_USE = re.compile(r'May,?\s+(?:\d{1,2}\b|(?:19|20)\d\d\b)|\d{1,2}\s+May\b')


def _proper_noun(text, m):
    """True when the hit is part of a name or a date, not ordinary wording: the month "May 2019",
    the city "Broken Arrow". A capitalized hit in the middle of a sentence, next to another
    capitalized word, is a name."""
    word = m.group(0)
    if word == 'May' and (_MONTH_USE.match(text, m.start()) or re.search(r'\d{1,2}\s+$', text[:m.start()])
                          or re.search(r'(?:[–—-]|\bto|\bthrough|\bfrom|\bin|\bsince|\bof|\buntil|\bbefore|\bafter)\s+$',
                                       text[:m.start()])):
        return True
    if not word[:1].isupper() or ' ' in word.strip():
        return False
    before = text[:m.start()].rstrip()
    starts_sentence = not before or before[-1] in '.!?:•*-'
    after = re.match(r'\s+([A-Z][a-z]+)', text[m.end():])
    prev = re.search(r'([A-Z][a-z]+)\s+$', text[:m.start()])
    return bool(after and not starts_sentence) or bool(prev and not starts_sentence and after)


def scan_line(line):
    """Return (label, hint, match) for each hit; a span already flagged by an earlier group is not flagged again."""
    global _COMPILED
    if _COMPILED is None:
        _COMPILED = [(label, hint, re.compile(pat, re.I)) for label, hint, pat in _groups()]
    text = line.replace('’', "'").replace('‘', "'")  # same length, so positions still match the line
    taken, out = [], []
    for label, hint, rx in _COMPILED:
        for m in rx.finditer(text):
            if any(m.start() < b and a < m.end() for a, b in taken):
                continue
            if _proper_noun(text, m):
                continue
            taken.append((m.start(), m.end()))
            out.append((label, hint, m))
    return out


# ---------------------------------------------------------------- sentences and readability
_ABBR = re.compile(r'(?:\b(?:Mr|Ms|Mrs|Dr|Jr|Sr|St|No|Inc|Co|Corp|Ltd|vs|etc|Jan|Feb|Mar|Apr|Jun|Jul|Aug|Sep|Sept|'
                   r'Oct|Nov|Dec)|\b[A-Z]|\be\.g|\bi\.e|\bU\.S|\ba\.m|\bp\.m)\.$')
_BOUNDARY = re.compile(r'[.!?]["”’)]*\s+(?=["“(]?[A-Z0-9$])')


def sentences(text):
    """Split a paragraph into sentences, keeping abbreviations such as "Dr." and "U.S." inside a sentence."""
    out, start = [], 0
    for m in _BOUNDARY.finditer(text):
        end_punct = text[:m.start() + 1]
        if _ABBR.search(end_punct):
            continue
        out.append(text[start:m.start() + 1].strip())
        start = m.end()
    tail = text[start:].strip()
    if tail:
        out.append(tail)
    return [s for s in out if s]


def words(s):
    return [w for w in s.split() if re.search(r'[A-Za-z0-9]', w)]


def syllables(word):
    w = re.sub(r'[^a-z]', '', word.lower())
    if not w:
        return 1  # a figure such as "40%" or "$4.2"
    if len(w) <= 3:
        return 1
    w = re.sub(r'(?:[^laeiouy]es|ed|[^laeiouy]e)$', '', w)
    w = re.sub(r'^y', '', w)
    return max(1, len(re.findall(r'[aeiouy]{1,2}', w)))


def readability(paras):
    sents = []
    for _, line in paras:
        if len(words(line)) >= 3:
            sents.extend(s for s in sentences(line.strip()) if words(s))
    if not sents:
        return None
    wc = [len(words(s)) for s in sents]
    total_w = sum(wc)
    syl = sum(syllables(w) for s in sents for w in words(s))
    wps, spw = total_w / len(sents), syl / total_w
    return {'words': total_w, 'sentences': len(sents), 'wps': wps,
            'over25': sum(1 for n in wc if n > 25) / len(sents),
            'fre': 206.835 - 1.015 * wps - 84.6 * spw, 'fkgl': 0.39 * wps + 11.8 * spw - 15.59}


def acronym_hits(paras):
    """Acronyms that the document never spells out, at their first use."""
    full = ' '.join(line for _, line in paras)
    defined = set(re.findall(r'\(([A-Z][A-Z0-9&]{1,6})s?\)', full))
    defined |= set(re.findall(r'\b([A-Z][A-Z0-9&]{1,6})s? \(', full))
    seen, out = set(), []
    for n, line in paras:
        if not re.search(r'[a-z]', line):  # an all-capitals heading
            continue
        for m in re.finditer(r"\b([A-Z][A-Z0-9&]{1,6})(?:s|'s|’s)?\b", line):
            tok = m.group(1)
            if (tok in seen or tok in defined or tok.upper() in COMMON_ACRONYMS or tok in STATES
                    or not re.search(r'[A-Z].*[A-Z]', tok) or re.fullmatch(r'[IVXLC]+', tok)
                    or re.match(r'-[A-Z]', line[m.end():]) or line[max(0, m.start() - 1):m.start()] == '-'):
                continue  # Roman numerals and hyphenated names such as ABC-CLIO
            seen.add(tok)
            out.append((n, tok))
    return out


# ---------------------------------------------------------------- repeats and machine marks
def repeats(paras, n=6):
    """Find pairs of paragraphs that share runs of n words: a sign of a duplicate bullet or fact."""
    first, pairs = {}, {}
    for num, line in paras:
        ws = re.findall(r"[a-z0-9$%'.,-]+", line.lower())
        for i in range(len(ws) - n + 1):
            key = ' '.join(ws[i:i + n])
            if key in first:
                fnum, fi = first[key]
                if fnum != num or i - fi >= n:
                    pairs.setdefault((fnum, num), []).append(key)
            else:
                first[key] = (num, i)
    return [(a, b, keys) for (a, b), keys in pairs.items()]


def machine_marks(paras):
    """Find runs of '-ing' bullets and paragraphs whose sentences are of nearly uniform length."""
    out, run = [], []
    for num, line in paras:
        s = line.strip()
        m = re.match(r'^(?:[-*•]\s+)?([A-Za-z]+ing)\b', s)
        if m and (s[:1] in '-*•' or len(s.split()) < 40):
            run.append(num)
        else:
            if len(run) >= 3:
                out.append((run[0], f'{len(run)} lines in a row begin with an "-ing" verb; vary the openings'))
            run = []
        sents = [x for x in re.split(r'(?<=[.!?])\s+', s) if len(x.split()) >= 3]
        if len(sents) >= 4:
            lens = [len(x.split()) for x in sents]
            mean = sum(lens) / len(lens)
            if max(lens) - min(lens) <= max(4, mean * 0.25):
                out.append((num, f'{len(sents)} sentences of nearly the same length ({min(lens)} to {max(lens)} words); vary them'))
    if len(run) >= 3:
        out.append((run[0], f'{len(run)} lines in a row begin with an "-ing" verb; vary the openings'))
    return out


def lines_of(path):
    if path.lower().endswith('.docx'):
        xml = open_docx(path).read('word/document.xml').decode('utf-8')
        xml = re.sub(r'<w:del\b.*?</w:del>', '', xml, flags=re.S)  # read the text as accepted
        for i, p in enumerate(re.findall(r'<w:p[ >].*?</w:p>', xml, re.S), 1):
            yield i, html.unescape(''.join(re.findall(r'<w:t(?: [^>]*)?>([^<]*)</w:t>', p)))
    else:
        with open(path, encoding='utf-8') as f:
            yield from enumerate(f, 1)


def main(paths, spacing=False, long_limit=30, gate=False):
    hits, tone_hits, plain_hits = 0, 0, 0
    emit = (lambda text: print('[CHECK] ' + text)) if gate else print
    for path in paths:
        name = path.split('/')[-1]
        try:
            paras = list(lines_of(path))
        except ValueError as error:
            print(f'{name}: NOT RUN: {error}')
            hits += 1
            continue
        found = [(n, line, scan_line(line)) for n, line in paras]
        # 1. tone first, because it matters most
        for n, line, items in found:
            for label, hint, m in items:
                if not label.startswith('tone'):
                    continue
                a, b = max(0, m.start() - 50), min(len(line), m.end() + 50)
                emit(f'{name}:{n}: [{label}] "{line[m.start():m.end()]}" ...{line[a:b].strip()}...\n    -> {hint}')
                hits += 1; tone_hits += 1
        # 2. plain language
        for n, line, items in found:
            for label, hint, m in items:
                if not label.startswith('plain'):
                    continue
                a, b = max(0, m.start() - 40), min(len(line), m.end() + 40)
                emit(f'{name}:{n}: [{label}] "{line[m.start():m.end()]}" ...{line[a:b].strip()}...  -> {hint}')
                hits += 1; plain_hits += 1
        for n, line in paras:
            for s in sentences(line.strip()):
                k = len(words(s))
                if k > long_limit:
                    emit(f'{name}:{n}: [plain: long sentence] {k} words: "{s[:70]}..."  -> 1 idea per sentence; '
                          f'aim for 20 words or fewer')
                    hits += 1; plain_hits += 1
        for n, tok in acronym_hits(paras):
            emit(f'{name}:{n}: [plain: acronym] "{tok}" is never spelled out in this document  -> spell it out at '
                  f'its first use, unless every reader knows it')
            hits += 1; plain_hits += 1
        # 3. machine marks and repeats
        for n, msg in machine_marks(paras):
            emit(f'{name}:{n}: [machine-text mark] {msg}')
            hits += 1
        for a, b, keys in repeats(paras):
            where = f'paragraph {a} repeats itself' if a == b else f'paragraphs {a} and {b}'
            emit(f'{name}:{a},{b}: [repeat] {where}: about {len(keys) + 5} words in sequence, from '
                  f'"{keys[0]}". Expected only when a Select Accomplishments line repeats a bullet.')
            hits += 1
        # 4 to 6. barred, stock, absolute; punctuation; spacing
        for n, line, items in found:
            for label, hint, m in items:
                if label.startswith(('tone', 'plain')):
                    continue
                a, b = max(0, m.start() - 40), min(len(line), m.end() + 40)
                emit(f'{name}:{n}: [{label}] "{line[m.start():m.end()]}" ...{line[a:b].strip()}...')
                hits += 1
            if re.search(r'\([^()]*$', line):
                emit(f'{name}:{n}: [punctuation] a parenthesis opens and never closes')
                hits += 1
            if spacing and re.search(r'\S {2,}\S', line):
                emit(f'{name}:{n}: [spacing] 2 spaces between words or sentences')
                hits += 1
        # 7. readability
        r = readability(paras)
        if r:
            print(f'{name}: [readability] {r["words"]} words in {r["sentences"]} sentences; {r["wps"]:.1f} words per '
                  f'sentence; {r["over25"]:.0%} of sentences above 25 words; Flesch Reading Ease {r["fre"]:.0f}; '
                  f'Flesch-Kincaid grade {r["fkgl"]:.1f}. A screen, not a goal.')
            if r['wps'] > 20 or r['fkgl'] > 12:
                emit(f'{name}: [plain: readability screen] above the house screen (20 words per sentence, grade 12)'
                      f'  -> split the longest sentences first; never chop a sentence only to move the score')
                hits += 1; plain_hits += 1
    print(f'{hits} hits: {tone_hits} tone, {plain_hits} plain language.' + (
        ' Reframe each tone hit with references/tone-and-reframing.md, then read every sentence about a former '
        'employer, a colleague, a system, or the end of a job.' if tone_hits else ''))
    return 1 if hits else 0


# ---------------------------------------------------------------- self-test
BLUNT = [
    'My manager was a clown and they let me go.',
    'The old process was garbage, and the last rollout was botched.',
    'The team could not be bothered, so I did everything myself.',
    'They pushed me out after the merger.',
    'When I moved to the office, I inherited a very broken function with demoralized staff.',
    'I fixed all of those issues, and many more through leadership.',
    'I have experience communicating with entry-level, poorly educated people.',
    'I never inherited a smooth operation; I always inherited major challenges.',
    "The tool was the only solution to the University's poor Oracle configuration.",
    'I left my career with the University in July 2026.',
    'My last supervisor was a micromanager.',
    'Nobody knew how the contract system worked.',
    'The department was a mess when I arrived.',
    'I took over an office with no procedures and no training.',
    'Leadership made bad decisions about the system.',
    'The staff were lazy and the vendors were worse.',
    'Nothing worked when I got there.',
]
NEUTRAL = [
    'I started at Broken Arrow Logistics in May 2019.',
    'My manager was promoted in 2021, and I took over the weekly review.',
    'From May 2019 to June 2023 I ran the night shift.',
    "I created the office's first standard operating procedures.",
    'The reconciliation backlog fell from about 2 to 3 months to about 3 to 5 days.',
    'I resigned from the University in July 2026.',
    'I communicated with people at every level, from entry-level staff to the Board.',
    'I built an AI-assisted workflow that matched bank transactions to university transactions.',
    'I led a full-time staff of up to 13.',
    'The office had 0 written procedures in 2015; I wrote its first 40.',
    'I trained the Assistant Controller, an intern, and Ernst & Young consultants.',
]
UNPLAIN = [
    'Prior to joining the University, I worked in private practice.',
    'I was responsible for all procurement contracts.',
    'The backlog was reduced by the team.',
    'I made a decision to centralize purchasing.',
    'There were 40 procedures that needed updating.',
    'Enclosed please find my resume.',
    'I reviewed each and every contract.',
    'I managed various vendor relationships.',
    'I believe I can add value.',
    'Vendors and/or contractors received training.',
    'In order to cut costs, I renegotiated 12 contracts.',
    "I'm ready to start in January.",
    'I conducted an analysis of travel spending.',
]
PLAIN_OK = [
    'I cut the reconciliation backlog from about 3 months to 5 days.',
    "I wrote the office's first 40 standard operating procedures.",
    'I negotiated 12 vendor contracts in 2024.',
    'I am licensed to practice law in Tennessee.',
    'I trained 13 staff members on the new travel policy.',
    'The University promoted me to Director in 2019.',
    'I built a bank reconciliation workflow that matched 98% of transactions.',
]


def self_test():
    ok = True
    for s in BLUNT:
        tone = [l for l, _, _ in scan_line(s) if l.startswith('tone')]
        print(f'{"PASS" if tone else "FAIL"} blunt    -> {tone[:2] or "no tone hit"}: {s}')
        ok &= bool(tone)
    for s in NEUTRAL:
        tone = [l for l, _, _ in scan_line(s) if l.startswith('tone')]
        print(f'{"PASS" if not tone else "FAIL"} neutral  -> {tone or "no tone hit"}: {s}')
        ok &= not tone
    for s in UNPLAIN:
        plain = [l for l, _, _ in scan_line(s) if l.startswith('plain')]
        print(f'{"PASS" if plain else "FAIL"} unplain  -> {plain[:2] or "no plain hit"}: {s}')
        ok &= bool(plain)
    for s in PLAIN_OK:
        plain = [l for l, _, _ in scan_line(s) if l.startswith('plain')]
        print(f'{"PASS" if not plain else "FAIL"} plain    -> {plain or "no plain hit"}: {s}')
        ok &= not plain
    s = 'Dr. Lee met the U.S. team at 9 a.m. on Monday. The team agreed. Was it 3 p.m.? No.'
    split = sentences(s)
    print(f'{"PASS" if len(split) == 4 else "FAIL"} sentence split -> {len(split)} sentences: {split}')
    ok &= len(split) == 4
    print('Self-test passed.' if ok else 'Self-test FAILED.')
    return 0 if ok else 1


if __name__ == '__main__':
    args = sys.argv[1:]
    if '-h' in args or '--help' in args:
        print(__doc__)
        sys.exit(0)
    if '--self-test' in args:
        sys.exit(self_test())
    long_limit = 30
    if '--long' in args:
        i = args.index('--long')
        long_limit = int(args[i + 1])
        del args[i:i + 2]
    files = [a for a in args if a not in ('--spacing', '--gate')]
    if not files:
        sys.exit(__doc__)
    sys.exit(main(files, '--spacing' in args, long_limit, '--gate' in args))
