---
name: client-blog-pipeline
description: Build a managed blog-content pipeline for a client — competitor and gap analysis, twelve weeks of SEO-mapped topics, a Google Sheets and Apps Script engine that drafts articles, reviews its own work, and hands finished posts to the client for approval and publishing. Use this whenever the user is setting up recurring blog or SEO content for a client or their own business, pitching content-as-a-service, automating article writing, building an editorial review workflow, or asking how to publish automatically to a CMS like Squarespace, Webflow, Wix or WordPress — even if they only describe the goal ("I want to write their blog for them", "automate SEO articles", "a system that writes and publishes posts") and never say pipeline or automation.
---

# Client blog content pipeline

A repeatable way to build and sell recurring blog content as a managed service.

The system drafts articles, checks its own work against mechanical and editorial
rules, and hands each finished post to the client to approve and publish. The
operator's time drops to a few minutes a month, and no unverified technical claim
reaches the public.

## Where the work actually is

Most of the effort is not the automation. It is:

1. Working out whether the client already publishes, which changes everything
2. Choosing topics that do not repeat what they have, and that competitors missed
3. Calibrating the quality gate so it catches real errors without blocking good work
4. Deciding which human checkpoints to keep

Build in that order. The code is the easy part and is already written — see
`assets/`.

---

## Phase 1 — Research before proposing anything

### Read the client's existing blog first

This single check decides the entire pitch.

**If they publish nothing or rarely** — the pitch is "you have no content engine,
here is one."

**If they publish regularly** — the pitch is quality and consistency, not
gap-filling. Saying "you need a blog" to someone who posts weekly ends the
conversation. Read the last ten posts, note the cadence, note who signs them.
A change of byline often means they already hired someone.

### Map the competitors

Fetch each competitor's site and check what they actually do, not what they claim.
Often nobody in the local market publishes anything. That is a sales point: the
client is already ahead and only needs to stay there.

Record for each competitor: does a blog exist, when was the last post, what does
it cover, what CMS.

### Establish the CMS ceiling early

How the client publishes determines what can be automated. Read
`references/cms-ceilings.md` before promising anything. The short version: most
hosted site builders have no public API for creating posts, so the last step stays
manual no matter how good the rest is. Say so up front — discovering it later
looks like a failure rather than a known constraint.

### Build the topic set from gaps

List every topic already published. Choose topics that:

- do not overlap those posts
- competitors have not covered
- match a service page or portfolio category with no supporting content
- have local specificity (a building type, a neighbourhood, a regulation)

That last one matters most. Generic topics produce generic articles. Topics tied
to a real place and a real problem produce articles only this client could publish.

Twelve topics is a good first block: a quarter of weekly posts, enough to show a
plan without over-committing.

For each topic prepare: working title, primary keyword, reader, word target, SEO
title, meta description, slug, schema type, and three to five internal links with
exact anchor text and destination URL. The internal links are worth the effort —
they are the part most content services skip, and they lift the client's older
posts as well as the new ones.

---

## Phase 2 — Architecture

Read `references/architecture.md` for the full design and the reasoning behind it.

The shape:

**Two workbooks.** The client gets one holding only their own work — the article
link, its status, their notes. The operator keeps a second holding topics, SEO
fields, the link map, QA reports, the audit log and version history. An editor on
a spreadsheet can open Apps Script and read the API key, and can unhide any sheet,
so separation has to be physical rather than cosmetic.

**Drafts live in Google Docs, not spreadsheet cells.** A 1,300-word article in one
cell is unreadable. The sheet holds a link.

**The client workbook is polled, not watched.** A trigger only sees its own
spreadsheet, so the engine checks the client side every five minutes. Say "about
ten minutes" in the onboarding so the wait feels expected.

**Three tabs for the client, maximum.** Start here, Articles, Notes. Every extra
tab is a thing to explain and a thing to get wrong.

`assets/build_workbooks.py` builds both workbooks with formatting, dropdowns,
conditional formatting and live character counts. `assets/engine-code.gs` is the
complete engine. Adapt the topic and link tables at the top of the builder; the
rest is client-agnostic.

---

## Phase 3 — The quality gate

This is what makes the service defensible. Read `references/quality-gate.md` for
the calibration detail and the failure modes discovered in practice.

Two layers, and the split matters:

**Mechanical checks — code, not judgement.** Truncation, missing internal links,
invented links, banned formatting, word count, missing FAQ, marker budget. Models
are poor at spotting these in their own output. A regex never is.

**Editorial review — a second model pass with no attachment to the draft.** It
scores the article and lists concrete defects: unverified claims, generic content,
robotic phrasing, factual errors.

The editorial layer earns its cost. On a real project it caught a draft that
confused collar ties with rafter ties — two different members with two different
jobs. Published under a licensed engineer's name that would have been damaging.
Two rewrite rounds could not fix it, so the system escalated to a human. That is
the system working, not failing.

### The verification budget

Any claim the client's expert must confirm gets a `[VERIFY: ...]` marker. Cap the
markers at six per article.

The cap is the important part. Without it a model marks twenty-five things,
including construction eras in examples, and the reviewer's half hour becomes two.
With a cap the model prefers to write around a figure it cannot stand behind. That
is the better article anyway.

Never let a model invent a price or a turnaround for the client's own services,
even behind a marker. A stranger quoting fees for their business reads badly.

---

## Phase 4 — Who does what

Aim for this division:

| Step | Who |
|---|---|
| Topic research, briefs, SEO fields, link map | Operator, once |
| Drafting, self-review, rewriting | System |
| Reading and approving | Client |
| Expert sign-off on technical claims | Client's expert |
| Publishing to the CMS | Client |
| Fixing a draft the gate rejected | Operator, occasionally |

The operator should not be in the weekly loop. If they are, the service does not
scale and the margin is capped by their time.

Two human gates stay deliberately:

- an article the gate could not clear after two rewrites
- a note the system failed to apply three times

Automating these away removes the thing the client is paying for. Frame them as
the product: automated up to the point where it stops being safe, and a person
looks at the rest.

---

## Phase 5 — Testing and delivery

Test on a free model tier. Decide separately whether to deliver on one.

Structural testing — triggers, permissions, sync, the review loop — does not need a
strong model. Prove the plumbing cheaply.

A free tier can be good enough to deliver on. Scores of 88 to 95 against the rubric
are achievable, and the articles carry real local and technical specificity. What a
free tier costs instead is reliability: a daily quota that runs out mid-batch, and
occasional capacity errors. Design for both — see the pause-and-resume pattern in
`references/architecture.md` — and it is a reasonable choice for a pilot.

If the cheap model is the delivery model, turn the test-mode stamp off. A banner
reading "not for delivery" at the top of every article is the single most damaging
thing that can reach a client, and it is easy to forget because it is invisible in
the spreadsheet. Make it an explicit setting rather than something inferred from
which provider is selected.

Never show free-tier output as a final sample before the client has committed. If a
sample must go out, label it as one and say which parts are placeholders.

---

## Ordering the build

1. Read the client's blog and competitors. Decide the pitch.
2. Choose twelve topics against the gaps. Write briefs, SEO fields, link map.
3. Build both workbooks from `assets/build_workbooks.py`.
4. Install `assets/engine-code.gs` on the engine workbook. Set script properties.
5. Run `installTriggers`, then check the client link.
6. Generate a batch on the cheap tier. Read one article end to end.
7. Tune the prompts against what you find. Expect two or three rounds.
8. Regenerate everything once the prompts are final, then share the client workbook.

Step 8 matters more than it looks. Prompt fixes do not reach articles that were
already written, and editing a dozen finished documents by hand is slower and less
reliable than regenerating them. Keep the client's email out of the notification
setting until the batch you actually intend to deliver has been generated and read.

Step 6 is not optional. Every calibration problem in `references/quality-gate.md`
was found by reading an actual article, not by reasoning about the design.

---

## Making first contact

Lead with something useful and free. Broken images, a stale copyright year, a dead
link — anything that shows the site was actually looked at. Then note what the
competitor scan found. Then offer the gap analysis.

Sending a finished article as the first message can read as presumptuous. Ask first,
send second. If they say send it, they read it properly.

`references/architecture.md` closes with the onboarding text to give the client's
reviewer — four steps, written for someone who has never seen the system.
