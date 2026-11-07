# Architecture

## Contents

- Why two workbooks
- Workbook layouts
- How the two sides stay in sync
- Drafts as documents
- Working inside the six-minute limit
- Failure handling
- Onboarding text for the client's reviewer

---

## Why two workbooks

A single spreadsheet shared with the client cannot be made private in the parts
that matter. Anyone with Editor access can open Extensions ▸ Apps Script and read
the API key out of Script Properties, and can unhide any sheet from View ▸ Hidden
sheets. Protection ranges stop editing, not looking.

So the split is physical:

**Client workbook** — Start here, Articles, Notes. Nothing else. No script, no
key, no QA scores, no audit trail.

**Engine workbook** — Control, Topics, SEO Fields, Internal Links, plus QA Report,
Audit Log, Version History and Site Audit created on first use. The script lives
here and is never shared.

There is a second benefit beyond security. The client sees three tabs instead of
nine. Fewer things to explain, fewer things to break, and the QA scores stay out
of sight — a client reading "82 out of 100" on an article about to be published
draws conclusions you did not intend.

---

## Workbook layouts

### Client — Articles tab

| Col | Field | Who fills it |
|---|---|---|
| B | Week | engine |
| C | Publish date | engine |
| D | Article title | engine |
| E | Read it (hyperlink to the Doc) | engine |
| F | Status | **client** |
| G | Engineer approved | **client** |
| H | Notes waiting | formula |

Status values are written in plain words, not internal states:
`Not ready yet` · `Ready to read` · `Changes requested` · `Approved` · `Published`

Only two columns are the client's. Tint them and say so.

### Client — Notes tab

Week · Date · Your name · What should change · Status (Open/Done) · What we did

Setting Status to `Open` is what triggers a rewrite. Tell the reviewer to write the
note first and set the status second — the engine ignores an open note with an
empty comment and picks it up on a later sweep, but the order avoids confusion.

### Engine — Topics tab

Week · Publish date · Working title · Primary keyword · Reader · Word target ·
Engine status · Draft doc · Last score

Engine statuses are the real ones: `Brief only`, `Draft ready`, `In review`,
`Changes requested`, `Approved`, `Published`. A mapping table translates them both
ways.

### Engine — Control tab

Client sheet ID, client sheet name, site URL, phone, author byline. The script
reads these rather than hard-coding them, which is what makes the engine reusable
for the next client.

---

## How the two sides stay in sync

An installable trigger only fires for its own spreadsheet. Since the script lives
on the engine workbook, it cannot react to an edit on the client side. So it polls.

`syncFromClient` runs every five minutes and does two things:

1. Reads status and sign-off changes. Only `Changes requested`, `Approved` and
   `Published` mean anything coming from the client — the rest are engine-owned.
2. Reads open notes and applies them.

Approval is guarded: if `Status` is set to Approved while `Engineer approved` is
still No, the engine reverts it to `Ready to read` and emails the reviewer. This
guard is the point of the whole governance layer, so it should be visible and
deliberate rather than silent.

Tell the reviewer to expect about ten minutes. A five-minute poll plus a model call
means a rewrite lands in six or seven, and an expectation set slightly long stops
them writing the note twice.

---

## Drafts as documents

Each draft is a Google Doc in a folder beside the engine workbook. The Topics tab
holds the URL; the client's Articles tab holds a `HYPERLINK` formula reading
"Open the article".

Rendering matters. Convert Markdown to real Doc structure — headings as headings,
lists as lists, `[text](url)` as a real link, `**bold**` as bold with the asterisks
removed. A Doc full of hashes, brackets and asterisks looks unfinished, and the
client is judging the service by it.

Use one renderer everywhere. The publish package is easy to overlook: it is built
separately, and if it has its own simpler rendering the client ends up pasting raw
Markdown into their site after seeing a clean draft.

The same Doc is updated in place on each revision, so the link in the client sheet
never changes and their browser history keeps working.

**Store the canonical URL, not whatever `getUrl()` returns.** Apps Script hands back
two shapes depending on how the Doc was made — `/document/d/<id>/edit` and
`/open?id=<id>`. Code that only matches the first will decide, silently, that a draft
does not exist. That failure is invisible: the quality check reports "no draft yet",
the audit reports nothing to flag, and the cleanup routine reports zero items — all
while a perfectly good article sits in the folder. Build the URL from `doc.getId()`
and match both shapes when reading.

**Never rebuild formatted text by deleting and re-inserting it.** Converting
`[label](url)` into a real link by deleting the run and inserting the label back
loses every attribute the text had — heading level, bold, list membership. Delete
only the brackets and the url, from the right so earlier offsets stay valid, and
leave the label characters untouched. The same applies to `**bold**`.

This is worth getting right first time. A cleanup pass over a dozen documents that
strips their headings is not undoable in bulk, and regenerating is the only real
recovery.

`writeDraft_` also sets link sharing, because the client needs to open it. The
publish package Doc needs the same treatment — it is easy to forget and produces a
"Request access" screen at the worst moment.

---

## Working inside the six-minute limit

Apps Script kills any execution at six minutes. One article costs three or four
model calls once the quality gate is on, so a batch of three cannot finish in one
run.

The pattern that works:

```
budget = 4.5 minutes
for each queued item:
    if over budget: leave it and mark remaining
    do the work, save immediately
if anything remains:
    schedule a one-off trigger for one minute out
```

The continuation handler deletes its own trigger first so they cannot accumulate.

The same pattern covers the full-sweep review, which can run for far longer than a
single execution allows.

**Save before reviewing.** Generate, write the Doc, set status, and only then run
the quality gate. If the gate fails — quota, permission, a parse error — the
writing survives instead of vanishing along with the API calls that produced it.
This was learned the hard way when a permission error discarded three completed
articles and their reviews.

---

## Failure handling

**Dead model names.** When a provider retires a model it usually names the
replacement in the 404 body. Parse it, store it, retry once. The pipeline then
survives a model retirement without anyone noticing.

**Rate limit versus exhausted quota.** Both return 429. A per-minute limit clears
on its own and deserves a backoff retry; a daily quota does not, and retrying just
burns another request. Distinguish them by looking for "quota" or "billing" in the
body, and make the error message say when the quota resets.

**Truncation.** Check `finishReason`. A response cut off at the token ceiling looks
like a normal response otherwise, and half an article will be saved silently. Raise
the ceiling generously — reasoning models spend part of the same budget on
thinking, so output length is unpredictable.

**Repeated failures.** After three attempts on the same item, park it: stop
retrying, mark it in the client's Notes tab as needing a person, and email the
operator once. Silent infinite retry is worse than visible failure.

**Silent total failure is the real danger.** If a whole run produces nothing, the
operator must be emailed. Otherwise the first sign of trouble is the client asking
why nothing arrived.

---

## Onboarding text for the client's reviewer

Short enough to be read. Four steps, plain words, no internal vocabulary.

```
Your job, in one minute

Every Thursday, one article is ready for you.
Read it, say what should change, approve it. About half an hour.


1 — Read it
Articles tab, then click "Open the article".


2 — Say what should change
Notes tab, add a row, write your note, set Status to Open.
We rewrite it within about ten minutes.

Do not use the comment button. We cannot see comments.
The Notes tab is the only place we look.


3 — Approve
Articles tab, that week's row:
Engineer approved → Yes
Status → Approved

Do not approve while [VERIFY: ...] is still in the text.
That means we left a number blank because we could not confirm it.
Ask the engineer, then put the real answer in a note.


4 — Put it on the site
Once you approve it, we email you a document with everything you need.
Paste the article into a new post, fill in the fields listed at the
top of that document, add the few links it lists, and publish. About five minutes.

Then come back and set Status to Published.

Stuck? Reply to any of our emails.
```

Notes on the wording:

**Google Docs comments cannot be read** by Apps Script without the Drive advanced
service, and commenting is the most natural thing a user will reach for. Say so
plainly and give the reason, or they will comment, get no response, and conclude
the system is broken.

**Avoid the word "comment"** elsewhere in the onboarding — "write your note", not
"write your comment" — so nothing steers them toward that button.

**One feedback channel, not two.** Letting them edit the Doc directly and leave
notes creates a conflict: a rewrite regenerates the whole article and can discard
their manual edits. One channel is simpler to explain and safer.

**Explain the guard where it bites**, not in advance. "It will bounce back" only
means something once it has bounced.
