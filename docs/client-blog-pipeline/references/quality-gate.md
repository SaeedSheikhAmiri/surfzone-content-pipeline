# The quality gate

## Contents

- Two layers, and why the split matters
- Mechanical checks
- Editorial review
- The verification budget
- Calibration failures found in practice
- Reading the QA report

---

## Two layers, and why the split matters

A model is a poor judge of its own output. Ask whether an article was cut off and
it will usually say no. Ask whether it invented a figure and it will often miss it.

So split the checking by what each layer is good at.

**Mechanical** — anything decidable by code. Length, structure, presence of
required elements, forbidden patterns, link integrity. A regex is never uncertain.

**Editorial** — anything needing judgement. Is this specific enough to be worth
publishing? Is the claim true? Does it read like a person wrote it?

Run mechanical first; it is free and instant. Combine both result sets before
deciding.

---

## Mechanical checks

Blocking:

- word count below about 75% of target (short, or truncated)
- code fences, ASCII diagrams, Markdown tables — they render badly in most editors
- an unfinished trailing sentence
- a required internal link missing
- a link that was not on the approved list (models invent links to the homepage)
- the contact number missing from the close
- fewer than three H2 sections
- no FAQ section
- more than ten verification markers
- markers wrapped in backticks, which renders them as code

Advisory:

- H2s that are not phrased as questions
- more than six verification markers
- vague addressing used repeatedly in body text

Two details worth copying:

**Match headings loosely.** Checking for `## FAQ` fails when the model writes
`### FAQ`. Use `#+\s*(FAQ|Frequently asked)`. A false blocking check costs two
wasted rewrite rounds.

**Exempt headings from prose rules.** A rule banning vague address language will
fire on a perfectly good heading like "Next Steps for Your Property". Strip lines
beginning with `#` before applying prose checks, and make the rule advisory rather
than blocking. Left as blocking, this single rule rejected an article that scored
98.

---

## Editorial review

A separate model call with a fresh eye and no attachment to the draft. Ask for JSON:
a score out of 100, a list of issues each marked blocking or advisory, and one
sentence on what the draft does well.

Judge on five things:

1. **Expertise** — does it contain specifics a practitioner would know, or is it
   the same advice found on a hundred other sites?
2. **Local grounding** — real places, building types, eras, regulations?
3. **Accuracy risk** — both directions. Claims stated as fact without a marker,
   *and* markers on things that never needed one.
4. **Reads as human** — varied sentence length, no filler opening, no stacked
   parallel lists, ends on a next step rather than a summary.
5. **Usefulness** — would the reader act, or close the tab?

Pass threshold of 80 works. Rewrite anything below it or with any blocking issue,
then re-check. Two rounds maximum; past that, escalate to a person rather than
looping.

**Keep the best round, not the last.** A rewrite can score lower than the draft it
replaced. Track the highest-scoring version and return that.

---

## The verification budget

Every claim the client's expert must confirm gets `[VERIFY: what needs confirming]`
inline. Cap it at six per article.

### What gets marked

Code requirements and their values. Prices and fees. Turnaround times. Legal
standards, statutes, named cases, regulations. Inspection intervals presented as a
requirement. Statistics, percentages, and material properties used in a calculation.

### What does not

Construction eras in an illustrative example — "a 1910 triple-decker" is
description, not a claim. Place and building-type names. Qualitative words. Counts
in the author's own lists. Universal physical constants. The client's own published
phone number and URLs.

### Why the cap changes the writing

Without a cap, one draft carried twenty-five markers — including the decades in
every example. The reviewer would have had to check twenty-five things, and the
promised half hour becomes two.

Tell the model explicitly: if more than six statements need a marker, the article
leans too hard on figures it cannot stand behind — cut those claims and write around
them. The result is a cleaner article that happens to need less checking. The cap is
a writing instruction disguised as a formatting rule.

### Never invent the client's own numbers

A draft once offered "$800 to $1,800" and "48 to 72 hours" for the client's
services, both behind markers. The markers were correct and the numbers were still
wrong to include. A stranger publishing a price list for someone's business reads
badly even when flagged. Ban it outright: write "cost varies with size and
complexity" instead.

---

## Calibration failures found in practice

Each of these was found by reading an actual article. None would have been caught
by reasoning about the design.

**The critic contradicting itself.** Round one advised adding specific code
values — "30 psf in Boston, 40 to 50 in Central Massachusetts". A later run then
flagged those same figures as inaccurate and unmarked. The critic had pushed the
writer into exactly the unverifiable claim it was meant to catch.

Fix: forbid the critic from ever suggesting a specific code value, load figure or
statutory citation be added. Only the client's expert can supply those.

**Rewrites scoring lower.** 82 on the first round, 78 on the second. Without
tracking the best version, the worse one ships.

**A real technical error the gate caught.** A draft conflated collar ties with
rafter ties — two members, two different jobs. Two rewrite rounds could not fix it
because writer and critic share the same blind spots. The system escalated to a
person. This is the strongest argument for keeping a human gate: not that the AI is
unreliable in general, but that a wrong technical claim published under a licensed
professional's name is a liability nobody wants to own.

**A claim the critic missed.** A draft asserted that lenders typically pause
underwriting and require an engineer's letter — a real claim about banking
practice, unmarked, and the critic did not flag it. The gate raises the floor; it
does not remove the need for expert sign-off.

**Formatting leaks.** LaTeX notation like `$C_s$` renders as raw text in most site
editors. Models also leave notes to themselves in the draft. Ban both explicitly.

**Invented figures for the client's own services.** A flag is not enough. One draft
carried "$800 to $1,800" and "48 to 72 hours" for the client's services, both behind
markers, and the markers were correct — the numbers were still wrong to include.
A stranger publishing a price list for someone's business reads badly however it is
labelled, and if the reviewer strips the marker and keeps the number, a fabricated
price goes live under their name.

Ban it outright in the prompt rather than relying on the marker: no fee range, no
report turnaround, no response time, not even flagged. Give the model the way out
in the same breath — "the fee depends on the size and complexity of the building,
and is quoted before the visit" reads better than a marked-up guess anyway.

**Claims the critic misses.** One draft asserted that lenders typically pause
underwriting and require an engineer's letter. A real claim about banking practice,
unmarked, and the critic did not flag it. The gate raises the floor; expert sign-off
is still what catches the rest.

---

## Reading the QA report

Log every round: timestamp, week, round number, score, pass or fail, the issues,
and the strengths sentence. This is the calibration data.

Watch for:

**Everything passing first time** — the threshold is too low, or the critic is
being agreeable. Check whether it ever produces a blocking issue.

**Everything failing** — usually one over-strict mechanical rule. Look for the same
issue text repeating across weeks.

**Wide score variance on similar drafts** — the critic is noisy. Tighten the rubric
before trusting the threshold.

**The strengths sentence** is the most useful field for judging whether the content
is actually good. "Impressive local grounding across architectural eras, and genuine
structural concepts explained clearly for owners" tells you more than the number
does.
