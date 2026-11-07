# SurfZone Engineering — Content Pipeline

A managed blog-content pipeline for a structural-engineering firm in Boston, MA.
Built on **Google Apps Script + Google Sheets + Gemini API**. The client reviews in
their own workbook; the logic, prompts and API keys live in a private engine
workbook they never open.

> Confidential client work. This repository is private.

## What it does

1. Plans a **12-week SEO topic calendar** mapped to keywords and competitor gaps.
2. Drafts the next batch of articles with AI (`draftNextBatch`).
3. Runs every draft through a **quality gate**:
   - an independent AI review scores the draft — it must reach **80/100**;
   - at most **6 `[VERIFY: …]` markers** may remain (claims an engineer must confirm);
   - a failing draft is rewritten, and the best-scoring round is kept.
4. Moves passing articles to the client workbook.
   Status flow: *Brief only → Draft ready → In review → Approved → Published*.
5. Syncs the client's approvals and notes back to the engine every 5 minutes
   (`syncFromClient`).
6. The client publishes in Squarespace by hand — Squarespace has no content API,
   so this is deliberately the only manual step.

## Layout

| Path | Purpose |
|---|---|
| `engine/SurfZone-ENGINE-Code.gs` | Current engine: topics, SEO fields, link map, QA, audit log, scheduling |
| `pipeline/` | Earlier one-file versions, kept for history (v3 → v5 → Final → Complete) |
| `workbooks/SurfZone-Pipeline-ENGINE.xlsx` | Private engine workbook template (topics, QA, links, audit) |
| `workbooks/SurfZone-Content-Review-CLIENT.xlsx` | Client workbook: Start Here, Articles, Notes |
| `docs/راهنمای-کارمند.md` | Weekly one-page guide for the client's editor (Persian) |
| `docs/SurfZone-Employee-Guide-FA.pdf` | Same guide as a printable PDF |
| `docs/client-blog-pipeline/` | Skill bundle: architecture, quality-gate and CMS-ceiling notes, workbook builder, engine code |

## Two workbooks, on purpose

An editor on a spreadsheet can open Apps Script and read an API key, and can unhide
any sheet. So the client gets a workbook that holds only the article, its status and
their notes; the engine holds topics, prompts, API keys (in Script Properties),
QA reports, link map and audit log.

## Setup

1. Copy `workbooks/SurfZone-Pipeline-ENGINE.xlsx` to the engine Drive account.
2. Extensions ▸ Apps Script — paste `engine/SurfZone-ENGINE-Code.gs`, save.
3. Set `GEMINI_API_KEY` in **Project Settings ▸ Script Properties** (never in code).
4. Run `setup()` once; it creates the client workbook and installs the triggers.
5. Share only the client workbook with the client.

## Status

- Built, tested and delivered around **September 2026**.
- 3-month free pilot: 12 articles, one per week, then a review.
- A sample week-2 article (~1,300 words) was delivered as a PDF and approved.
- Publishing stays manual because the CMS has no content API.

## Notes

- No API keys, tokens or client content are committed here.
- Client names and contacts are intentionally left out of this repository.
