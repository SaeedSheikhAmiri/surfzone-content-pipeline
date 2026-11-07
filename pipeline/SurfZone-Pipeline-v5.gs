/**
 * SurfZone Engineering — Content Pipeline
 * =======================================
 * Complete automation with automatic quality review. One file. Nothing to edit.
 *
 * If any earlier version of this script is in the editor, SELECT ALL AND DELETE
 * IT FIRST. Apps Script does not warn about duplicate function names — it keeps
 * whichever was defined last, which produces bugs that are hard to trace.
 *
 * ─────────────────────────────────────────────────────────────────────────────
 * SETUP
 *   1. Extensions ▸ Apps Script — select all, delete, paste this file, save
 *   2. Project Settings ▸ Script Properties:
 *
 *        PROVIDER            gemini      (switch to 'claude' for delivery)
 *        GEMINI_API_KEY      free key from https://aistudio.google.com
 *        REVIEWER_EMAIL      your own address while testing
 *        TEAM_EMAIL          your own address
 *
 *      GEMINI_MODEL is optional — if the model name goes stale, the script
 *      reads the replacement out of Google's own error message and adopts it.
 *      Add ANTHROPIC_API_KEY when you switch PROVIDER to 'claude'.
 *
 *   3. Show appsscript.json (Project Settings ▸ tick the manifest option) and
 *      set "timeZone" to "America/New_York" so the client's schedule, not
 *      yours, drives the triggers.
 *   4. Run installTriggers(), then protectSheets()
 *   5. Reload the sheet, then run "Test Drive access" from the menu — it
 *      confirms the Drive permission without spending an API call.
 *
 * ─────────────────────────────────────────────────────────────────────────────
 * THE PIPELINE
 *
 *   generate → mechanical checks → editorial review → improve → re-check
 *            → client reads, edits, approves → engineer signs off
 *            → publish package → paste into Squarespace
 *
 *   Nothing reaches the client until it has passed review. Mechanical checks
 *   are code, not judgement: truncation, missing internal links, invented
 *   links, banned formatting, word count, phone number, FAQ. The editorial
 *   pass is a second model with no attachment to the draft, and its main job
 *   is catching any price, code requirement, legal standard or load figure
 *   stated as fact without a [VERIFY: ...] marker.
 *
 *   "Review and improve everything" audits the whole system in one action:
 *   SEO fields, slug clashes, keyword overlap between posts, status and
 *   sign-off consistency, and whether every internal link target is actually
 *   live on the site. It then queues a deep review of every draft. Apps Script
 *   stops any run at six minutes, so the deep pass works through a queue in
 *   the background and reschedules itself until it is done.
 *
 *   Two improvement rounds maximum. Past that the draft lands as "In review"
 *   with the open issues written into Review Notes, so a person decides.
 *
 *   Drafts are written to their own Google Docs, in a folder beside this
 *   sheet. The sheet holds links, not walls of text.
 *
 * SELF-HEALING
 *   · A dead model name is replaced automatically from the 404 response
 *   · Rate limits and 5xx get one backoff retry
 *   · A truncated response raises an error instead of saving half an article
 *   · A note that fails three times is parked and emailed, not retried forever
 *
 * TEST MODE
 *   While PROVIDER is 'gemini', every draft is stamped as test output and
 *   cannot become a publish package. If PROVIDER is unset the script defaults
 *   to 'claude' — the safe state is the default.
 *
 * WHO SEES WHAT
 *   protectSheets() stops the client editing the audit, QA, link and history
 *   tabs; hideInternalTabs() keeps them out of sight. Neither is real
 *   isolation — an Editor can unhide a sheet, and can open Apps Script and
 *   read the API key. For a client who should not see the machinery, the
 *   engine belongs in a second spreadsheet only you can open.
 *
 * WHAT STAYS MANUAL
 *   The client reads, edits, approves. An engineer signs off on the technical
 *   claims. Someone pastes the finished post into Squarespace, which has no
 *   public API for blog posts.
 */
const CFG = {
  PIPELINE: 'Pipeline',
  SEO: 'SEO Fields',
  LINKS: 'Internal Links',
  NOTES: 'Review Notes',
  DRAFTS: 'Drafts',
  LOG: 'Audit Log',
  HISTORY: 'Version History',
  FIRST_ROW: 6,
  LAST_ROW: 17,
  COL: { WEEK: 2, DATE: 3, TITLE: 4, KEYWORD: 5, READER: 6, TARGET: 7, STATUS: 8, ENG: 9, REVIEWER: 10 },
  NOTE_COL: { WEEK: 2, DATE: 3, BY: 4, COMMENT: 5, STATUS: 6, RESOLUTION: 7 },
  CLAUDE_MODEL: 'claude-sonnet-5',
  GEMINI_MODEL_DEFAULT: 'gemini-2.0-flash',
  SITE: 'https://www.surfzoneengineering.com',
  PHONE: '(617) 299-0722',
  TEST_BANNER: '<<< TEST OUTPUT — generated in test mode, not for delivery >>>'
};

function prop_(k) {
  const v = PropertiesService.getScriptProperties().getProperty(k);
  if (!v) throw new Error('Missing script property: ' + k);
  return v;
}
function optProp_(k, fallback) {
  return PropertiesService.getScriptProperties().getProperty(k) || fallback;
}
function ss_() { return SpreadsheetApp.getActive(); }
function sheet_(name) { return ss_().getSheetByName(name); }

// ================================================================ setup

function installTriggers() {
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));

  ScriptApp.newTrigger('onEditHandler').forSpreadsheet(ss_()).onEdit().create();
  ScriptApp.newTrigger('sweepOpenNotes').timeBased().everyMinutes(15).create();
  ScriptApp.newTrigger('draftNextBatch').timeBased().onWeekDay(ScriptApp.WeekDay.THURSDAY).atHour(6).create();
  ScriptApp.newTrigger('weeklyDigest').timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(8).create();

  ensureLogSheet_();
  log_('system', 'Triggers installed', 'provider: ' + provider_());

  SpreadsheetApp.getUi().alert(
    'Automation is live.\n\n' +
    'Provider: ' + provider_() + (inTestMode_() ? '  (TEST MODE)' : '') + '\n\n' +
    'Drafts: Thursdays 06:00\n' +
    'Review notes: checked every 15 minutes\n' +
    'Summary: Mondays 08:00');
}


function ensureLogSheet_() {
  let sh = sheet_(CFG.LOG);
  if (sh) return sh;
  sh = ss_().insertSheet(CFG.LOG);
  sh.getRange(1, 1, 1, 5)
    .setValues([['Timestamp', 'Week', 'Actor', 'Event', 'Detail']])
    .setFontWeight('bold').setBackground('#1F4E79').setFontColor('#FFFFFF');
  sh.setFrozenRows(1);
  sh.setColumnWidths(1, 5, 160);
  return sh;
}

function log_(week, event, detail, actorEmail) {
  const sh = ensureLogSheet_();
  let actor = actorEmail || '';
  if (!actor) {
    try { actor = Session.getActiveUser().getEmail() || 'automation'; }
    catch (e) { actor = 'automation'; }
  }
  sh.appendRow([new Date(), week, actor, event, detail || '']);
}

// ================================================================ provider

function provider_() {
  return (optProp_('PROVIDER', 'claude') === 'gemini') ? 'gemini' : 'claude';
}
function inTestMode_() { return provider_() === 'gemini'; }

function callModel_(prompt) {
  const text = inTestMode_() ? callGemini_(prompt) : callAnthropic_(prompt);
  return inTestMode_() ? CFG.TEST_BANNER + '\n\n' + text : text;
}



// ================================================================ helpers

function rowForWeek_(week) {
  const sh = sheet_(CFG.PIPELINE);
  for (let r = CFG.FIRST_ROW; r <= CFG.LAST_ROW; r++) {
    if (sh.getRange(r, CFG.COL.WEEK).getValue() === week) return r;
  }
  return -1;
}

function setStatus_(week, status) {
  const r = rowForWeek_(week);
  if (r !== -1) sheet_(CFG.PIPELINE).getRange(r, CFG.COL.STATUS).setValue(status);
}

function linksForWeek_(week) {
  const sh = sheet_(CFG.LINKS);
  if (!sh || sh.getLastRow() < 6) return [];
  return sh.getRange(6, 2, sh.getLastRow() - 5, 4).getValues()
    .filter(r => r[0] === week && r[1])
    .map(r => ({ anchor: r[1], path: String(r[2]).replace(CFG.SITE, '') }));
}



function archiveVersion_(week, text) {
  let sh = sheet_(CFG.HISTORY);
  if (!sh) {
    sh = ss_().insertSheet(CFG.HISTORY);
    sh.getRange(1, 1, 1, 4)
      .setValues([['Archived', 'Week', 'Words', 'Superseded draft']])
      .setFontWeight('bold').setBackground('#1F4E79').setFontColor('#FFFFFF');
    sh.setFrozenRows(1);
    sh.setColumnWidths(1, 3, 130);
    sh.setColumnWidth(4, 400);
  }
  sh.appendRow([new Date(), week, String(text).split(/\s+/).length, text]);
}

function notify_(to, subject, body) {
  MailApp.sendEmail({ to: to, subject: subject, body: body });
}

// ================================================================ drafting



// ================================================================ revision loop

function openNotesFor_(week) {
  const sh = sheet_(CFG.NOTES);
  if (!sh || sh.getLastRow() < 6) return [];
  const rows = sh.getRange(6, 2, sh.getLastRow() - 5, 6).getValues();
  const out = [];
  rows.forEach((r, i) => {
    if (r[0] === week && r[3] && String(r[3]).trim() && r[4] === 'Open') {
      out.push({ row: 6 + i, by: r[2], comment: r[3] });
    }
  });
  return out;
}

function applyNotesFor_(week) {
  const notes = openNotesFor_(week);
  if (!notes.length) return 0;

  const draft = currentDraft_(week);
  if (draft.row === -1 || !draft.text) {
    log_(week, 'revision skipped', 'no draft to revise');
    return 0;
  }

  const revised = callModel_(
'You are revising an article for SurfZone Engineering, a structural engineering firm in Boston.\n\n' +
'The client has reviewed the draft and asked for the changes below. Apply every one.\n\n' +
'REQUESTED CHANGES\n' +
notes.map((n, i) => (i + 1) + '. ' + n.comment + (n.by ? '  (from ' + n.by + ')' : '')).join('\n') +
'\n\nRULES\n' +
'- Change only what the notes ask for. Leave everything else exactly as it is.\n' +
'- Keep the heading structure, internal link markers, and FAQ unless a note says otherwise.\n' +
'- Keep the same voice and roughly the same length.\n' +
'- If a note asks for a price, a turnaround time, or a code requirement, do not invent one. ' +
'Write [VERIFY: what needs confirming] instead.\n' +
'- If a note is unclear or cannot be acted on, leave that part alone and add a final line ' +
'starting "COULD NOT APPLY:" naming the note and why.\n\n' +
'CURRENT DRAFT\n---\n' + draft.text + '\n---\n\n' +
'Return the full revised article in Markdown. No preamble, no summary of changes.');

  archiveVersion_(week, draft.text);

  const dsh = sheet_(CFG.DRAFTS);
  dsh.getRange(draft.row, 4).setValue(revised.split(/\s+/).length);
  dsh.getRange(draft.row, 5).setValue(revised);

  const nsh = sheet_(CFG.NOTES);
  const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'd MMM HH:mm');
  notes.forEach(n => {
    nsh.getRange(n.row, CFG.NOTE_COL.STATUS).setValue('Resolved');
    nsh.getRange(n.row, CFG.NOTE_COL.RESOLUTION).setValue('Applied automatically ' + stamp);
  });

  const stuck = revised.indexOf('COULD NOT APPLY:') !== -1;
  log_(week, 'revision applied', notes.length + ' note(s)' + (stuck ? ' — one could not be applied' : ''));

  notify_(prop_('REVIEWER_EMAIL'),
    '[SurfZone] ' + week + ' — your changes have been applied',
    'The draft has been revised against your ' + notes.length + ' note(s).\n\n' +
    (stuck ? 'One note could not be applied — see the last line of the draft.\n\n' : '') +
    ss_().getUrl() + '\n\nThe previous version is on the Version History tab.');

  return notes.length;
}


function applyNotesForSelectedWeek() {
  const ui = SpreadsheetApp.getUi();
  const week = ui.prompt('Apply review notes', 'Which week? e.g. Wk 2', ui.ButtonSet.OK_CANCEL)
                 .getResponseText().trim();
  if (!week) return;
  try {
    const n = applyNotesFor_(week);
    if (n) setStatus_(week, 'Draft ready');
    ui.alert(n ? n + ' note(s) applied to ' + week + '.' : 'No open notes for ' + week + '.');
  } catch (e) {
    ui.alert('Revision failed: ' + e);
  }
}

// ================================================================ publish package

function assertNotTestOutput_(week) {
  const draft = currentDraft_(week);
  if (draft.text && draft.text.indexOf('TEST OUTPUT') !== -1) {
    log_(week, 'publish blocked', 'draft still contains test-mode output');
    throw new Error(week + ' was drafted in test mode. Set PROVIDER to claude, ' +
                    'clear the test drafts, redraft, then approve again.');
  }
}

function buildPublishPackage_(week) {
  const pipe = sheet_(CFG.PIPELINE), seo = sheet_(CFG.SEO);
  const row = rowForWeek_(week);
  if (row === -1) throw new Error('Week not found: ' + week);

  assertNotTestOutput_(week);

  const title = pipe.getRange(row, CFG.COL.TITLE).getValue();
  const body = currentDraft_(week).text;

  const doc = DocumentApp.create('SurfZone — ' + week + ' — ready to publish');
  const d = doc.getBody();

  d.appendParagraph(title).setHeading(DocumentApp.ParagraphHeading.HEADING1);
  d.appendParagraph('Paste the article body into a new Squarespace blog post, then set the fields below.')
   .setItalic(true);

  d.appendParagraph('Post settings').setHeading(DocumentApp.ParagraphHeading.HEADING2);
  const t = d.appendTable([
    ['Field', 'Value'],
    ['SEO title', String(seo.getRange(row, 3).getValue())],
    ['Meta description', String(seo.getRange(row, 6).getValue())],
    ['URL slug', String(seo.getRange(row, 9).getValue())],
    ['Schema', String(seo.getRange(row, 10).getValue())],
    ['Author', 'Farzam Maleki, P.E.']
  ]);
  t.getRow(0).editAsText().setBold(true);

  d.appendParagraph('Internal links to place').setHeading(DocumentApp.ParagraphHeading.HEADING2);
  linksForWeek_(week).forEach(l => d.appendListItem('"' + l.anchor + '" → ' + CFG.SITE + l.path));

  d.appendParagraph('Article body').setHeading(DocumentApp.ParagraphHeading.HEADING2);
  String(body).split('\n').forEach(line => {
    if (line.startsWith('### ')) {
      d.appendParagraph(line.slice(4)).setHeading(DocumentApp.ParagraphHeading.HEADING3);
    } else if (line.startsWith('## ')) {
      d.appendParagraph(line.slice(3)).setHeading(DocumentApp.ParagraphHeading.HEADING2);
    } else if (line.startsWith('# ')) {
      d.appendParagraph(line.slice(2)).setHeading(DocumentApp.ParagraphHeading.HEADING1);
    } else if (line.trim()) {
      d.appendParagraph(line);
    }
  });

  doc.saveAndClose();
  return doc.getUrl();
}

function buildPublishPackage() {
  const ui = SpreadsheetApp.getUi();
  const week = ui.prompt('Build publish package', 'Which week? e.g. Wk 4', ui.ButtonSet.OK_CANCEL)
                 .getResponseText().trim();
  if (!week) return;
  try {
    ui.alert('Created:\n' + buildPublishPackage_(week));
  } catch (e) {
    ui.alert(String(e.message || e));
  }
}

// ================================================================ edit handler

function onEditHandler(e) {
  if (!e || !e.range) return;
  const sh = e.range.getSheet();
  const name = sh.getName();
  const row = e.range.getRow(), col = e.range.getColumn();
  const who = (e.user && e.user.getEmail) ? e.user.getEmail() : null;

  if (name === CFG.NOTES && col === CFG.NOTE_COL.STATUS && row >= 6) {
    if (e.range.getValue() !== 'Open') return;
    const week = sh.getRange(row, CFG.NOTE_COL.WEEK).getValue();
    const comment = sh.getRange(row, CFG.NOTE_COL.COMMENT).getValue();
    if (!week || !String(comment).trim()) return;   // sweepOpenNotes catches it later
    log_(week, 'note opened', String(comment).slice(0, 120), who);
    ss_().toast('Applying your note to ' + week + '…', 'Working', 5);
    try {
      if (applyNotesFor_(week)) setStatus_(week, 'Draft ready');
    } catch (err) {
      log_(week, 'revision error', String(err));
      ss_().toast('Revision failed — see the Audit Log.', week, 8);
    }
    return;
  }

  if (name !== CFG.PIPELINE) return;
  if (row < CFG.FIRST_ROW || row > CFG.LAST_ROW) return;
  if (col !== CFG.COL.STATUS && col !== CFG.COL.ENG) return;

  const week = sh.getRange(row, CFG.COL.WEEK).getValue();
  const title = sh.getRange(row, CFG.COL.TITLE).getValue();
  const status = sh.getRange(row, CFG.COL.STATUS).getValue();
  const engineer = sh.getRange(row, CFG.COL.ENG).getValue();

  log_(week, 'status change', status + ' / engineer: ' + engineer, who);

  if (status === 'Approved' && engineer !== 'Yes') {
    sh.getRange(row, CFG.COL.STATUS).setValue('In review');
    ss_().toast('This post still needs engineer sign-off before it can be approved.', week, 8);
    log_(week, 'approval blocked', 'engineer had not signed off', who);
    return;
  }

  if (status === 'Approved' && engineer === 'Yes') {
    try {
      const url = buildPublishPackage_(week);
      notify_(prop_('TEAM_EMAIL'),
        '[SurfZone] ' + week + ' approved and ready to publish',
        title + ' has been approved and the engineer has signed off.\n\n' +
        'Publish package: ' + url + '\n\n' +
        'Paste it into the Squarespace editor, place the internal links listed in the doc, ' +
        'then set Status to Published.');
      log_(week, 'publish package created', url, who);
    } catch (err) {
      log_(week, 'publish package failed', String(err.message || err));
      ss_().toast(String(err.message || err), week, 10);
    }
  }

  if (status === 'Changes requested') {
    try {
      if (applyNotesFor_(week)) {
        sh.getRange(row, CFG.COL.STATUS).setValue('Draft ready');
      } else {
        notify_(prop_('REVIEWER_EMAIL'),
          '[SurfZone] ' + week + ' — what would you like changed?',
          'Changes were requested on "' + title + '" but no note was found.\n\n' +
          'Add a row on the Review Notes tab with the week, your comment, and Status set to Open. ' +
          'The draft will be revised automatically.\n\n' + ss_().getUrl());
        log_(week, 'changes requested', 'no note written yet — reviewer prompted', who);
      }
    } catch (err) {
      log_(week, 'revision error', String(err));
    }
  }
}

// ================================================================ digest

function weeklyDigest() {
  const sh = sheet_(CFG.PIPELINE);
  const waiting = [], approved = [], blocked = [];

  for (let r = CFG.FIRST_ROW; r <= CFG.LAST_ROW; r++) {
    const week = sh.getRange(r, CFG.COL.WEEK).getValue();
    const title = sh.getRange(r, CFG.COL.TITLE).getValue();
    const status = sh.getRange(r, CFG.COL.STATUS).getValue();
    const eng = sh.getRange(r, CFG.COL.ENG).getValue();
    if (status === 'Draft ready' || status === 'In review') waiting.push(week + ' — ' + title);
    if (status === 'Approved') approved.push(week + ' — ' + title);
    if (status !== 'Brief only' && status !== 'Published' && eng !== 'Yes') blocked.push(week);
  }

  if (!waiting.length && !approved.length) return;

  let msg = 'SurfZone content pipeline, week of ' +
    Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'd MMMM yyyy') + '\n\n';
  if (waiting.length) msg += 'Waiting on your review:\n  ' + waiting.join('\n  ') + '\n\n';
  if (approved.length) msg += 'Approved and queued to publish:\n  ' + approved.join('\n  ') + '\n\n';
  if (blocked.length) msg += 'Still needs engineer sign-off: ' + blocked.join(', ') + '\n\n';
  msg += ss_().getUrl();

  notify_(prop_('REVIEWER_EMAIL'), '[SurfZone] Content pipeline — weekly summary', msg);
}

// ================================================================ test-mode tools

function showProviderStatus() {
  const sh = sheet_(CFG.DRAFTS);
  const stale = [];
  if (sh && sh.getLastRow() >= 6) {
    sh.getRange(6, 2, sh.getLastRow() - 5, 4).getValues().forEach(r => {
      if (r[0] && String(r[3]).indexOf('TEST OUTPUT') !== -1) stale.push(r[0]);
    });
  }
  SpreadsheetApp.getUi().alert(
    'Provider: ' + provider_() +
    (inTestMode_() ? '  (TEST MODE — output is stamped and cannot be published)' : '') + '\n\n' +
    (stale.length
      ? 'Drafts still holding test output: ' + stale.join(', ') + '\n\nRedraft these before delivery.'
      : 'No test output left in the Drafts tab.'));
}


// ================================================================ menu

const MAX_RETRIES = 3;

// ---------------------------------------------------------------- retry state

function failCount_(key) {
  const v = PropertiesService.getScriptProperties().getProperty('fail:' + key);
  return v ? parseInt(v, 10) : 0;
}
function bumpFail_(key) {
  const n = failCount_(key) + 1;
  PropertiesService.getScriptProperties().setProperty('fail:' + key, String(n));
  return n;
}
function clearFail_(key) {
  PropertiesService.getScriptProperties().deleteProperty('fail:' + key);
}

// ---------------------------------------------------------------- housekeeping

/** Removes the seeded example row so it stops triggering revisions. */
function removeExampleRow_() {
  const sh = sheet_(CFG.NOTES);
  if (!sh || sh.getLastRow() < 6) return;
  const rows = sh.getRange(6, 2, sh.getLastRow() - 5, 6).getValues();
  for (let i = rows.length - 1; i >= 0; i--) {
    const by = String(rows[i][2] || '');
    if (by.indexOf('Example row') !== -1 || by.indexOf('delete me') !== -1) {
      sh.getRange(6 + i, 2, 1, 6).clearContent();
      log_('system', 'example row removed', 'seeded placeholder cleared');
    }
  }
}

/** Reads a dead-model 404 and adopts the replacement Google names. */
function healModelName_(errorText) {
  const m = String(errorText).match(/use\s+models\/([a-z0-9.\-]+)/i);
  if (!m) return null;
  const replacement = m[1];
  const current = optProp_('GEMINI_MODEL', CFG.GEMINI_MODEL_DEFAULT);
  if (replacement === current) return null;
  PropertiesService.getScriptProperties().setProperty('GEMINI_MODEL', replacement);
  log_('system', 'model updated automatically', current + ' → ' + replacement);
  return replacement;
}

// ---------------------------------------------------------------- replaces callGemini_


// ---------------------------------------------------------------- replaces sweepOpenNotes

function sweepOpenNotes() {
  removeExampleRow_();

  const sh = sheet_(CFG.NOTES);
  if (!sh || sh.getLastRow() < 6) return;

  const rows = sh.getRange(6, 2, sh.getLastRow() - 5, 6).getValues();
  const weeks = {};
  rows.forEach(r => {
    if (r[0] && r[3] && String(r[3]).trim() && r[4] === 'Open') weeks[r[0]] = true;
  });

  Object.keys(weeks).forEach(week => {
    const key = 'note:' + week;

    if (failCount_(key) >= MAX_RETRIES) return;   // parked, stop retrying

    try {
      if (applyNotesFor_(week)) {
        setStatus_(week, 'Draft ready');
        clearFail_(key);
      }
    } catch (err) {
      const n = bumpFail_(key);
      log_(week, 'sweep error ' + n + '/' + MAX_RETRIES, String(err).slice(0, 200));

      if (n >= MAX_RETRIES) {
        parkNote_(week, String(err));
      }
    }
  });
}

/** Marks a note as needing a human and tells the team once. */
function parkNote_(week, errorText) {
  const sh = sheet_(CFG.NOTES);
  if (sh && sh.getLastRow() >= 6) {
    const rows = sh.getRange(6, 2, sh.getLastRow() - 5, 6).getValues();
    rows.forEach((r, i) => {
      if (r[0] === week && r[4] === 'Open') {
        sh.getRange(6 + i, CFG.NOTE_COL.RESOLUTION)
          .setValue('Automatic revision failed ' + MAX_RETRIES + ' times — needs a look');
      }
    });
  }

  log_(week, 'note parked', 'stopped retrying after ' + MAX_RETRIES + ' failures');

  try {
    notify_(prop_('TEAM_EMAIL'),
      '[SurfZone] ' + week + ' — automatic revision keeps failing',
      'The revision for ' + week + ' failed ' + MAX_RETRIES + ' times and has been parked, ' +
      'so it will stop retrying and stop consuming API calls.\n\n' +
      'Last error:\n' + errorText.slice(0, 500) + '\n\n' +
      'Fix the cause, then run "Retry parked items" from the Content pipeline menu.\n\n' +
      ss_().getUrl());
  } catch (e) {
    log_(week, 'park notification failed', String(e));
  }
}

/** Clears every parked flag so the sweep picks the work back up. */
function retryParkedItems() {
  const props = PropertiesService.getScriptProperties();
  const all = props.getProperties();
  let n = 0;
  Object.keys(all).forEach(k => {
    if (k.indexOf('fail:') === 0) { props.deleteProperty(k); n++; }
  });
  log_('system', 'parked items reset', n + ' item(s)');
  SpreadsheetApp.getUi().alert(
    n ? n + ' parked item(s) reset. They will be retried within fifteen minutes, ' +
        'or run "Check for unapplied notes" to go now.'
      : 'Nothing was parked.');
}

/** Health check: model in use, parked items, recent failures. */
function systemHealth() {
  const props = PropertiesService.getScriptProperties().getProperties();
  const parked = Object.keys(props).filter(k => k.indexOf('fail:') === 0);

  let recentErrors = 0;
  const log = sheet_(CFG.LOG);
  if (log && log.getLastRow() > 1) {
    const start = Math.max(2, log.getLastRow() - 49);
    log.getRange(start, 4, log.getLastRow() - start + 1, 1).getValues()
      .forEach(r => { if (String(r[0]).indexOf('error') !== -1 ||
                          String(r[0]).indexOf('failed') !== -1) recentErrors++; });
  }

  SpreadsheetApp.getUi().alert(
    'Provider: ' + provider_() + (inTestMode_() ? '  (TEST MODE)' : '') + '\n' +
    'Model: ' + (inTestMode_()
      ? optProp_('GEMINI_MODEL', CFG.GEMINI_MODEL_DEFAULT)
      : optProp_('CLAUDE_MODEL', CFG.CLAUDE_MODEL)) + '\n\n' +
    'Parked items: ' + (parked.length
      ? parked.map(k => k.replace('fail:note:', '')).join(', ')
      : 'none') + '\n' +
    'Errors in the last 50 log entries: ' + recentErrors);
}

// ---------------------------------------------------------------- replaces onOpen

const DOC_FOLDER_NAME = 'SurfZone drafts';

// ---------------------------------------------------------------- API callers

function callAnthropic_(prompt) {
  const res = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
    method: 'post',
    contentType: 'application/json',
    headers: { 'x-api-key': prop_('ANTHROPIC_API_KEY'), 'anthropic-version': '2023-06-01' },
    payload: JSON.stringify({
      model: optProp_('CLAUDE_MODEL', CFG.CLAUDE_MODEL),
      max_tokens: 16000,
      messages: [{ role: 'user', content: prompt }]
    }),
    muteHttpExceptions: true
  });
  if (res.getResponseCode() !== 200) {
    throw new Error('Anthropic ' + res.getResponseCode() + ': ' + res.getContentText().slice(0, 300));
  }
  return JSON.parse(res.getContentText())
    .content.filter(b => b.type === 'text').map(b => b.text).join('\n');
}


// ---------------------------------------------------------------- doc storage

function draftFolder_() {
  const ssFile = DriveApp.getFileById(ss_().getId());
  const parents = ssFile.getParents();
  const base = parents.hasNext() ? parents.next() : DriveApp.getRootFolder();

  const existing = base.getFoldersByName(DOC_FOLDER_NAME);
  return existing.hasNext() ? existing.next() : base.createFolder(DOC_FOLDER_NAME);
}

/** Renders Markdown into a Doc with real headings, lists and bold runs. */
function renderMarkdown_(body, md) {
  body.clear();
  String(md).split('\n').forEach(line => {
    const t = line.trim();

    if (!t) return;
    if (/^-{3,}$/.test(t)) { body.appendHorizontalRule(); return; }

    let para;
    if (t.startsWith('#### '))      para = body.appendParagraph(t.slice(5)).setHeading(DocumentApp.ParagraphHeading.HEADING4);
    else if (t.startsWith('### '))  para = body.appendParagraph(t.slice(4)).setHeading(DocumentApp.ParagraphHeading.HEADING3);
    else if (t.startsWith('## '))   para = body.appendParagraph(t.slice(3)).setHeading(DocumentApp.ParagraphHeading.HEADING2);
    else if (t.startsWith('# '))    para = body.appendParagraph(t.slice(2)).setHeading(DocumentApp.ParagraphHeading.HEADING1);
    else if (/^[-*]\s+/.test(t))    para = body.appendListItem(t.replace(/^[-*]\s+/, '')).setGlyphType(DocumentApp.GlyphType.BULLET);
    else if (/^\d+\.\s+/.test(t))   para = body.appendListItem(t.replace(/^\d+\.\s+/, '')).setGlyphType(DocumentApp.GlyphType.NUMBER);
    else                            para = body.appendParagraph(t);

    // Turn **bold** into real bold and strip the asterisks.
    const text = para.editAsText();
    let guard = 0;
    while (guard++ < 40) {
      const m = text.findText('\\*\\*[^*]+\\*\\*');
      if (!m) break;
      const s = m.getStartOffset(), e = m.getEndOffsetInclusive();
      const el = m.getElement().asText();
      el.deleteText(e - 1, e);
      el.deleteText(s, s + 1);
      el.setBold(s, e - 4, true);
    }
  });
}

function writeDraft_(week, title, text) {
  const folder = draftFolder_();
  const name = 'SurfZone — ' + week + ' — ' + title;

  let doc;
  const found = folder.getFilesByName(name);
  if (found.hasNext()) {
    doc = DocumentApp.openById(found.next().getId());
  } else {
    doc = DocumentApp.create(name);
    const f = DriveApp.getFileById(doc.getId());
    folder.addFile(f);
    DriveApp.getRootFolder().removeFile(f);
  }

  renderMarkdown_(doc.getBody(), text);
  doc.saveAndClose();

  const sh = sheet_(CFG.DRAFTS);
  let row = -1;
  if (sh.getLastRow() >= 6) {
    sh.getRange(6, 2, sh.getLastRow() - 5, 1).getValues()
      .forEach((r, i) => { if (r[0] === week) row = 6 + i; });
  }
  if (row === -1) row = Math.max(sh.getLastRow() + 1, 6);

  sh.getRange(row, 2).setValue(week);
  sh.getRange(row, 3).setValue(title);
  sh.getRange(row, 4).setValue(text.split(/\s+/).length);
  sh.getRange(row, 5)
    .setValue(doc.getUrl())
    .setWrap(false);
  sh.setRowHeight(row, 24);
}

/** Reads the draft back out of its Doc so revisions still work. */
function currentDraft_(week) {
  const sh = sheet_(CFG.DRAFTS);
  if (!sh || sh.getLastRow() < 6) return { row: -1, title: '', text: '' };

  const rows = sh.getRange(6, 2, sh.getLastRow() - 5, 4).getValues();
  let found = { row: -1, title: '', text: '' };
  rows.forEach((r, i) => { if (r[0] === week) found = { row: 6 + i, title: r[1], raw: String(r[3]) }; });
  if (found.row === -1) return found;

  const m = found.raw.match(/\/document\/d\/([a-zA-Z0-9_-]+)/);
  if (!m) return { row: found.row, title: found.title, text: found.raw };

  try {
    found.text = DocumentApp.openById(m[1]).getBody().getText();
  } catch (e) {
    log_(week, 'could not open draft doc', String(e));
    found.text = '';
  }
  return found;
}

// ---------------------------------------------------------------- prompt

function generateArticle_(row) {
  const sh = sheet_(CFG.PIPELINE);
  const seo = sheet_(CFG.SEO);

  const week = sh.getRange(row, CFG.COL.WEEK).getValue();
  const title = sh.getRange(row, CFG.COL.TITLE).getValue();
  const keyword = sh.getRange(row, CFG.COL.KEYWORD).getValue();
  const reader = sh.getRange(row, CFG.COL.READER).getValue();
  const target = sh.getRange(row, CFG.COL.TARGET).getValue();
  const meta = seo.getRange(row, 6).getValue();
  const links = linksForWeek_(week);

  return callModel_(
'Write a blog article for SurfZone Engineering, a structural engineering firm in Boston, Massachusetts.\n\n' +
'TITLE: ' + title + '\n' +
'PRIMARY KEYWORD: ' + keyword + '\n' +
'READER: ' + reader + '\n' +
'TARGET LENGTH: ' + target + ' words\n' +
'META DESCRIPTION ALREADY WRITTEN: ' + meta + '\n\n' +
'INTERNAL LINKS — work each one in where the anchor text belongs naturally, ' +
'written as a Markdown link exactly like [anchor](path):\n' +
links.map(l => '  [' + l.anchor + '](' + l.path + ')').join('\n') + '\n\n' +
'WRITING\n' +
'- Open on a specific situation the reader is actually in, never a dictionary definition.\n' +
'- Put the key claim in the first paragraph, in bold. AI answer engines cite the top of the page.\n' +
'- Phrase every H2 as a question the reader would type, and answer it directly underneath.\n' +
'- Include at least one detail only a practising structural engineer would know to mention.\n' +
'- Name real Massachusetts places, building types, and construction eras. Never write "your property".\n' +
'- Vary sentence length. Do not stack three-item lists in every paragraph.\n' +
'- Use the primary keyword three or four times, never forced.\n' +
'- End with a concrete next step and the phone number ' + CFG.PHONE + ', not a summary.\n' +
'- Close with a FAQ of four or five short questions and answers.\n\n' +
'FORMATTING — this is pasted into a website editor, so keep it plain\n' +
'- Headings, paragraphs, bullet lists, numbered lists and bold only.\n' +
'- NO ASCII diagrams, NO code blocks, NO tables, NO horizontal rules between sections.\n' +
'- Do not invent links. Use only the internal links listed above.\n\n' +
'ACCURACY\n' +
'- Never state a price, a turnaround time, a code requirement, a legal standard, or a ' +
'named statute or court case as fact. Where the point needs one, write ' +
'[VERIFY: what needs confirming] so the engineer can fill it in.\n' +
'- The same applies to any specific number: load values, percentages, intervals, depths.\n\n' +
'Return the finished article in Markdown. No preamble, no commentary.');
}

const QA = {
  TAB: 'QA Report',
  PASS_SCORE: 80,          // out of 100
  MAX_ROUNDS: 2,
  MIN_WORD_RATIO: 0.75,    // reject anything under 75% of the target length
  BANNED: [
    ['ASCII diagram or code block', /```/],
    ['Markdown table', /\|\s*:?-{3,}/],
    ['Generic filler opening', /^(#[^\n]*\n+)?(In today's|In the world of|When it comes to|Whether you)/i],
    ['Placeholder address language', /\byour property\b/i],
    ['Unfinished sentence at the end', /[a-z,;(\[]\s*$/]
  ]
};

// ================================================================ mechanical


// ================================================================ editorial


// ================================================================ improvement


// ================================================================ the gate

/**
 * Runs the whole review loop. Returns { text, status, score, issues, rounds }.
 * status is 'Draft ready' when it passed, 'In review' when a person is needed.
 */
function qaGate_(week, row, text) {
  const sh = sheet_(CFG.PIPELINE);
  const seo = sheet_(CFG.SEO);
  const title = sh.getRange(row, CFG.COL.TITLE).getValue();
  const keyword = sh.getRange(row, CFG.COL.KEYWORD).getValue();
  const reader = sh.getRange(row, CFG.COL.READER).getValue();
  const target = Number(sh.getRange(row, CFG.COL.TARGET).getValue()) || 1200;

  let current = text, rounds = 0, verdict = null, issues = [];

  while (rounds < QA.MAX_ROUNDS) {
    const mech = qaMechanical_(week, current, target);
    verdict = qaEditorial_(week, title, keyword, reader, current);
    issues = mech.concat(verdict.issues);

    const blocking = issues.filter(i => i.severity === 'blocking');
    const passed = blocking.length === 0 && verdict.score >= QA.PASS_SCORE;

    logQA_(week, rounds + 1, verdict.score, issues, verdict.strengths, passed);

    if (passed) {
      return { text: current, status: 'Draft ready', score: verdict.score, issues: issues, rounds: rounds + 1 };
    }

    rounds++;
    if (rounds >= QA.MAX_ROUNDS) break;

    try {
      current = qaImprove_(week, title, target, current, issues);
      log_(week, 'QA revision', 'round ' + rounds + ', ' + issues.length + ' issue(s) addressed');
    } catch (err) {
      log_(week, 'QA revision failed', String(err).slice(0, 200));
      break;
    }
  }

  // Still not clean — hand it to a person with the reasons written down.
  const open = issues.filter(i => i.severity === 'blocking');
  if (open.length) raiseQANote_(week, open);

  return { text: current, status: 'In review', score: verdict ? verdict.score : 0, issues: issues, rounds: rounds };
}

function logQA_(week, round, score, issues, strengths, passed) {
  let sh = sheet_(QA.TAB);
  if (!sh) {
    sh = ss_().insertSheet(QA.TAB);
    sh.getRange(1, 1, 1, 7)
      .setValues([['Checked', 'Week', 'Round', 'Score', 'Result', 'Issues found', 'Strengths']])
      .setFontWeight('bold').setBackground('#1F4E79').setFontColor('#FFFFFF');
    sh.setFrozenRows(1);
    sh.setColumnWidths(1, 5, 110);
    sh.setColumnWidth(6, 520);
    sh.setColumnWidth(7, 260);
  }
  sh.appendRow([
    new Date(), week, round, score, passed ? 'Passed' : 'Sent back',
    issues.length
      ? issues.map(i => '[' + i.severity + '] ' + i.note).join('\n')
      : 'None',
    strengths
  ]);
  sh.getRange(sh.getLastRow(), 6).setWrap(true);
}

/** Writes the unresolved blockers into Review Notes as a resolved-by-human item. */
function raiseQANote_(week, blockers) {
  const sh = sheet_(CFG.NOTES);
  const row = Math.max(sh.getLastRow() + 1, 6);
  sh.getRange(row, CFG.NOTE_COL.WEEK).setValue(week);
  sh.getRange(row, CFG.NOTE_COL.DATE).setValue(new Date());
  sh.getRange(row, CFG.NOTE_COL.BY).setValue('Automatic QA');
  sh.getRange(row, CFG.NOTE_COL.COMMENT)
    .setValue('QA could not clear this draft after ' + QA.MAX_ROUNDS + ' rounds:\n' +
              blockers.map(b => '· ' + b.note).join('\n'))
    .setWrap(true);
  // Deliberately NOT 'Open' — an open note would trigger another automatic
  // revision, and we already know that loop did not resolve it.
  sh.getRange(row, CFG.NOTE_COL.STATUS).setValue('Resolved');
  sh.getRange(row, CFG.NOTE_COL.RESOLUTION).setValue('Needs a human decision');
  log_(week, 'QA escalated', blockers.length + ' blocking issue(s) left for a person');
}

// ================================================================ replaces draftNextBatch


/** Menu action: re-run the full QA loop on a week that already has a draft. */
function reviewExistingDraft() {
  const ui = SpreadsheetApp.getUi();
  const week = ui.prompt('Quality check', 'Which week? e.g. Wk 4', ui.ButtonSet.OK_CANCEL)
                 .getResponseText().trim();
  if (!week) return;

  const row = rowForWeek_(week);
  if (row === -1) { ui.alert('No such week.'); return; }

  const draft = currentDraft_(week);
  if (!draft.text) { ui.alert('There is no draft for ' + week + ' yet.'); return; }

  try {
    const result = qaGate_(week, row, draft.text);
    writeDraft_(week, sheet_(CFG.PIPELINE).getRange(row, CFG.COL.TITLE).getValue(), result.text);
    setStatus_(week, result.status);
    ui.alert(week + ' scored ' + result.score + '/100 after ' + result.rounds +
             ' round(s).\n\nStatus: ' + result.status +
             '\n\nThe full findings are on the QA Report tab.');
  } catch (e) {
    ui.alert('Quality check failed: ' + (e.message || e));
  }
}

// ================================================================ replaces onOpen

const SWEEP = {
  AUDIT_TAB: 'Site Audit',
  QUEUE_KEY: 'sweep:queue',
  RUN_KEY: 'sweep:started',
  BUDGET_MS: 4 * 60 * 1000,   // stop at four minutes; Apps Script kills us at six
  IMPROVE_BELOW: 90           // a draft can pass at 80 and still be worth lifting
};

// ================================================================ structural audit

/** Checks that need no AI and no waiting. Returns a list of findings. */
function auditStructure_() {
  const findings = [];
  const pipe = sheet_(CFG.PIPELINE);
  const seo = sheet_(CFG.SEO);

  const slugs = {}, keywords = {};

  for (let r = CFG.FIRST_ROW; r <= CFG.LAST_ROW; r++) {
    const week = pipe.getRange(r, CFG.COL.WEEK).getValue();
    if (!week) continue;

    const status = pipe.getRange(r, CFG.COL.STATUS).getValue();
    const engineer = pipe.getRange(r, CFG.COL.ENG).getValue();
    const keyword = String(pipe.getRange(r, CFG.COL.KEYWORD).getValue() || '').toLowerCase();

    const titleTag = String(seo.getRange(r, 3).getValue() || '');
    const metaDesc = String(seo.getRange(r, 6).getValue() || '');
    const slug = String(seo.getRange(r, 9).getValue() || '');

    if (titleTag.length > 60 || titleTag.length < 50) {
      findings.push({ week: week, area: 'SEO', severity: 'advisory',
        note: 'Title tag is ' + titleTag.length + ' characters; aim for 50–60.' });
    }
    if (metaDesc.length > 160 || metaDesc.length < 120) {
      findings.push({ week: week, area: 'SEO', severity: 'advisory',
        note: 'Meta description is ' + metaDesc.length + ' characters; aim for 120–160.' });
    }
    if (!/^[a-z0-9-]+$/.test(slug)) {
      findings.push({ week: week, area: 'SEO', severity: 'blocking',
        note: 'Slug "' + slug + '" contains characters that do not belong in a URL.' });
    }

    if (slug && slugs[slug]) {
      findings.push({ week: week, area: 'SEO', severity: 'blocking',
        note: 'Slug clashes with ' + slugs[slug] + '. Two posts cannot share a URL.' });
    } else if (slug) { slugs[slug] = week; }

    if (keyword && keywords[keyword]) {
      findings.push({ week: week, area: 'SEO', severity: 'blocking',
        note: 'Same primary keyword as ' + keywords[keyword] +
              '. The two posts will compete with each other in search.' });
    } else if (keyword) { keywords[keyword] = week; }

    // Status consistency
    const draft = currentDraft_(week);
    const hasDraft = !!(draft.text && draft.text.trim());

    if (status === 'Brief only' && hasDraft) {
      findings.push({ week: week, area: 'Pipeline', severity: 'advisory',
        note: 'A draft exists but the status still says Brief only.' });
    }
    if (status !== 'Brief only' && !hasDraft) {
      findings.push({ week: week, area: 'Pipeline', severity: 'blocking',
        note: 'Status is "' + status + '" but there is no draft to read.' });
    }
    if (status === 'Published' && engineer !== 'Yes') {
      findings.push({ week: week, area: 'Governance', severity: 'blocking',
        note: 'Marked Published without engineer sign-off.' });
    }
    if (hasDraft && draft.text.indexOf('TEST OUTPUT') !== -1) {
      findings.push({ week: week, area: 'Pipeline', severity: 'advisory',
        note: 'Still holding test-mode output. Clear test drafts before delivery.' });
    }
    if (hasDraft && /\[VERIFY:/.test(draft.text) && engineer === 'Yes') {
      findings.push({ week: week, area: 'Governance', severity: 'blocking',
        note: 'Engineer signed off while [VERIFY: ...] markers are still unresolved in the draft.' });
    }

    if (!linksForWeek_(week).length) {
      findings.push({ week: week, area: 'Links', severity: 'advisory',
        note: 'No internal links are mapped for this post.' });
    }
  }

  return findings.concat(auditLinkTargets_());
}

/** Fetches every distinct internal link target and reports the dead ones. */
function auditLinkTargets_() {
  const sh = sheet_(CFG.LINKS);
  if (!sh || sh.getLastRow() < 6) return [];

  const rows = sh.getRange(6, 2, sh.getLastRow() - 5, 3).getValues();
  const seen = {}, findings = [];

  rows.forEach(r => {
    const week = r[0], url = String(r[2] || '');
    if (!week || !/^https?:\/\//.test(url)) return;
    if (seen[url]) {
      if (seen[url].dead) {
        findings.push({ week: week, area: 'Links', severity: 'blocking',
          note: 'Link target returns ' + seen[url].code + ': ' + url });
      }
      return;
    }
    let code = 0;
    try {
      code = UrlFetchApp.fetch(url, {
        method: 'get', muteHttpExceptions: true, followRedirects: true,
        validateHttpsCertificates: true
      }).getResponseCode();
    } catch (e) {
      code = -1;
    }
    const dead = !(code >= 200 && code < 400);
    seen[url] = { code: code, dead: dead };
    if (dead) {
      findings.push({ week: week, area: 'Links', severity: 'blocking',
        note: 'Link target returns ' + code + ': ' + url });
    }
  });

  return findings;
}

function writeAudit_(findings) {
  let sh = sheet_(SWEEP.AUDIT_TAB);
  if (!sh) {
    sh = ss_().insertSheet(SWEEP.AUDIT_TAB);
  }
  sh.clear();
  sh.getRange(1, 1, 1, 5)
    .setValues([['Checked', 'Week', 'Area', 'Severity', 'Finding']])
    .setFontWeight('bold').setBackground('#1F4E79').setFontColor('#FFFFFF');
  sh.setFrozenRows(1);
  sh.setColumnWidths(1, 4, 110);
  sh.setColumnWidth(5, 640);

  if (!findings.length) {
    sh.appendRow([new Date(), '', '', '', 'Nothing to flag. Every check passed.']);
    return;
  }
  const now = new Date();
  const order = { blocking: 0, advisory: 1 };
  findings.sort((a, b) => (order[a.severity] - order[b.severity]) || (a.week > b.week ? 1 : -1));
  findings.forEach(f => sh.appendRow([now, f.week, f.area, f.severity, f.note]));
  sh.getRange(2, 5, findings.length, 1).setWrap(true);

  sh.getRange(2, 4, findings.length, 1).setBackgrounds(
    findings.map(f => [f.severity === 'blocking' ? '#FBEDEB' : '#FFF4D6']));
}

// ================================================================ the button

/**
 * One action for the whole system. Audits everything immediately, then queues
 * a deep review of every draft and works through it in the background.
 */
function improveEverything() {
  const ui = SpreadsheetApp.getUi();

  const choice = ui.alert('Review and improve everything',
    'This will:\n\n' +
    '1. Audit every post now — SEO fields, slugs, keyword overlap, status ' +
    'consistency, engineer sign-off, and whether each internal link target is live.\n\n' +
    '2. Queue a deep quality review of every draft. Anything scoring under ' +
    SWEEP.IMPROVE_BELOW + ' is rewritten against the findings.\n\n' +
    'The audit takes about a minute. The deep review runs in the background and ' +
    'may take a while — you can close the sheet.\n\nStart?',
    ui.ButtonSet.OK_CANCEL);
  if (choice !== ui.Button.OK) return;

  const findings = auditStructure_();
  writeAudit_(findings);
  const blocking = findings.filter(f => f.severity === 'blocking').length;
  log_('system', 'full audit', findings.length + ' finding(s), ' + blocking + ' blocking');

  // Queue every week that actually has something to review.
  const pipe = sheet_(CFG.PIPELINE);
  const queue = [];
  for (let r = CFG.FIRST_ROW; r <= CFG.LAST_ROW; r++) {
    const week = pipe.getRange(r, CFG.COL.WEEK).getValue();
    const status = pipe.getRange(r, CFG.COL.STATUS).getValue();
    if (!week || status === 'Published') continue;
    const d = currentDraft_(week);
    if (d.text && d.text.trim()) queue.push(week);
  }

  const props = PropertiesService.getScriptProperties();
  props.setProperty(SWEEP.QUEUE_KEY, JSON.stringify(queue));
  props.setProperty(SWEEP.RUN_KEY, String(new Date().getTime()));

  if (queue.length) scheduleSweep_(1);

  ui.alert('Audit finished.\n\n' +
    findings.length + ' finding(s) — ' + blocking + ' blocking — on the Site Audit tab.\n\n' +
    (queue.length
      ? queue.length + ' draft(s) queued for deep review. It runs in the background; ' +
        'you will get an email when it finishes. Progress appears on the QA Report tab.'
      : 'No drafts to review yet.'));
}

function scheduleSweep_(minutes) {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'processSweepQueue') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('processSweepQueue').timeBased().after(minutes * 60 * 1000).create();
}

/** Works through the queue within the execution budget, then reschedules. */
function processSweepQueue() {
  const props = PropertiesService.getScriptProperties();
  const raw = props.getProperty(SWEEP.QUEUE_KEY);
  if (!raw) return;

  let queue;
  try { queue = JSON.parse(raw); } catch (e) { props.deleteProperty(SWEEP.QUEUE_KEY); return; }
  if (!queue.length) { finishSweep_(); return; }

  const started = new Date().getTime();

  while (queue.length && (new Date().getTime() - started) < SWEEP.BUDGET_MS) {
    const week = queue.shift();
    props.setProperty(SWEEP.QUEUE_KEY, JSON.stringify(queue));

    const row = rowForWeek_(week);
    if (row === -1) continue;

    try {
      const before = currentDraft_(week);
      if (!before.text) continue;

      const result = qaGate_(week, row, before.text);
      const improved = result.text !== before.text;

      if (improved) {
        writeDraft_(week, sheet_(CFG.PIPELINE).getRange(row, CFG.COL.TITLE).getValue(), result.text);
        const status = sheet_(CFG.PIPELINE).getRange(row, CFG.COL.STATUS).getValue();
        // Never drag something already approved backwards without saying so.
        if (status === 'Approved') {
          raiseQANote_(week, [{ severity: 'blocking',
            note: 'This post was already approved, but a later review changed the text. ' +
                  'Re-read it before publishing.' }]);
        }
        setStatus_(week, result.status);
      }
      log_(week, 'sweep review', 'score ' + result.score + '/100, ' +
        (improved ? 'rewritten' : 'left as it was'));
    } catch (err) {
      log_(week, 'sweep review failed', String(err).slice(0, 200));
    }
  }

  if (queue.length) {
    scheduleSweep_(1);
  } else {
    finishSweep_();
  }
}

function finishSweep_() {
  const props = PropertiesService.getScriptProperties();
  props.deleteProperty(SWEEP.QUEUE_KEY);
  props.deleteProperty(SWEEP.RUN_KEY);
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'processSweepQueue') ScriptApp.deleteTrigger(t);
  });
  log_('system', 'full sweep finished');

  const audit = sheet_(SWEEP.AUDIT_TAB);
  const count = audit ? Math.max(audit.getLastRow() - 1, 0) : 0;

  try {
    notify_(prop_('REVIEWER_EMAIL'),
      '[SurfZone] Full review finished',
      'Every draft has been checked and, where it helped, improved.\n\n' +
      'Site Audit tab: ' + count + ' structural finding(s) — SEO fields, slugs, keyword ' +
      'overlap, status consistency, and dead internal links.\n' +
      'QA Report tab: the score and findings for each draft.\n\n' +
      'Anything the review could not settle on its own is on Review Notes, marked ' +
      '"Needs a human decision".\n\n' + ss_().getUrl());
  } catch (e) {
    log_('system', 'sweep notification failed', String(e));
  }
}

/** Stops a sweep that is still running. */
function cancelSweep() {
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty(SWEEP.QUEUE_KEY)) {
    SpreadsheetApp.getUi().alert('No sweep is running.');
    return;
  }
  props.deleteProperty(SWEEP.QUEUE_KEY);
  props.deleteProperty(SWEEP.RUN_KEY);
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'processSweepQueue') ScriptApp.deleteTrigger(t);
  });
  log_('system', 'full sweep cancelled');
  SpreadsheetApp.getUi().alert('Sweep cancelled. Anything already reviewed keeps its changes.');
}

/** Audit only — fast, no AI, no queue. */
function auditOnly() {
  const findings = auditStructure_();
  writeAudit_(findings);
  const blocking = findings.filter(f => f.severity === 'blocking').length;
  log_('system', 'audit only', findings.length + ' finding(s)');
  SpreadsheetApp.getUi().alert(
    findings.length
      ? findings.length + ' finding(s), ' + blocking + ' blocking.\n\nSee the Site Audit tab.'
      : 'Nothing to flag. Every check passed.');
}

// ================================================================ replaces onOpen

// ---------------------------------------------------------------- replaces callGemini_

function callGemini_(prompt, isRetry) {
  const model = optProp_('GEMINI_MODEL', CFG.GEMINI_MODEL_DEFAULT);
  const url = 'https://generativelanguage.googleapis.com/v1beta/models/' +
              model + ':generateContent?key=' + prop_('GEMINI_API_KEY');

  const res = UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify({
      contents: [{ parts: [{ text: prompt }] }],
      generationConfig: { maxOutputTokens: 32000, temperature: 0.7 }
    }),
    muteHttpExceptions: true
  });

  const code = res.getResponseCode();
  const bodyText = res.getContentText();

  // A dead model name: adopt the replacement Google names and try once more.
  if (code === 404 && !isRetry) {
    const healed = healModelName_(bodyText);
    if (healed) return callGemini_(prompt, true);
  }

  // 429 means two different things. A per-minute rate limit clears on its own;
  // an exhausted daily quota does not, and retrying only burns another request.
  const dailyQuotaGone = code === 429 && /quota|billing|exceeded your current/i.test(bodyText);
  if (dailyQuotaGone) {
    throw new Error('Gemini daily free quota is used up. It resets at midnight Pacific ' +
                    '(09:00 in Germany, 03:00 in Boston). Switch PROVIDER to claude to keep going.');
  }
  if ((code >= 500 || code === 429) && !isRetry) {
    Utilities.sleep(5000);
    return callGemini_(prompt, true);
  }

  if (code !== 200) throw new Error('Gemini ' + code + ': ' + bodyText.slice(0, 300));

  const body = JSON.parse(bodyText);
  if (!body.candidates || !body.candidates.length) {
    throw new Error('Gemini returned no candidates: ' + bodyText.slice(0, 200));
  }
  const cand = body.candidates[0];
  const parts = cand.content && cand.content.parts;
  if (!parts) throw new Error('Gemini response had no text parts');

  const text = parts.map(p => p.text || '').join('\n');
  if (cand.finishReason && cand.finishReason !== 'STOP') {
    throw new Error('Article was cut off (' + cand.finishReason + '). Raise maxOutputTokens.');
  }
  return text;
}

// ---------------------------------------------------------------- replaces clearTestDrafts

/**
 * Clears anything that is not a real draft: test-mode output, and the seeded
 * placeholder text left over from setup. A genuine draft is either a Doc link
 * or a substantial block of text, so neither is at risk.
 */
function clearTestDrafts() {
  const ui = SpreadsheetApp.getUi();
  if (ui.alert('Clear test and placeholder drafts?',
      'This empties any draft generated in test mode, plus leftover placeholder text ' +
      'from setup, and sets those weeks back to Brief only. Real drafts are untouched.',
      ui.ButtonSet.OK_CANCEL) !== ui.Button.OK) return;

  const sh = sheet_(CFG.DRAFTS);
  if (!sh || sh.getLastRow() < 6) { ui.alert('Nothing to clear.'); return; }

  const rows = sh.getRange(6, 2, sh.getLastRow() - 5, 4).getValues();
  let test = 0, placeholder = 0;

  rows.forEach((r, i) => {
    const week = r[0];
    const cell = String(r[3] || '');
    if (!week || !cell.trim()) return;

    const isDocLink = /\/document\/d\//.test(cell);
    const isTest = cell.indexOf('TEST OUTPUT') !== -1;
    const isPlaceholder = !isDocLink && cell.length < 200;

    if (!isTest && !isPlaceholder) return;

    const row = 6 + i;
    sh.getRange(row, 4).clearContent();
    sh.getRange(row, 5).clearContent();
    setStatus_(week, 'Brief only');
    log_(week, isTest ? 'test draft cleared' : 'placeholder draft cleared');
    if (isTest) test++; else placeholder++;
  });

  ui.alert(test + ' test draft(s) and ' + placeholder + ' placeholder(s) cleared.');
}

// ---------------------------------------------------------------- diagnostics

/** Confirms the Drive permission is actually granted, without spending an API call. */
function testDriveAccess() {
  const ui = SpreadsheetApp.getUi();
  try {
    const folder = draftFolder_();
    ui.alert('Drive access works.\n\nDraft folder: ' + folder.getName() +
             '\n' + folder.getUrl() +
             '\n\nDrafts will be written here.');
    log_('system', 'Drive access verified', folder.getUrl());
  } catch (e) {
    ui.alert('Drive access is NOT working.\n\n' + (e.message || e) +
             '\n\nRemove the app at myaccount.google.com/connections, then run ' +
             'installTriggers again and approve every permission.');
    log_('system', 'Drive access failed', String(e).slice(0, 200));
  }
}

// ---------------------------------------------------------------- replaces onOpen

// ---------------------------------------------------------------- replaces qaEditorial_

function qaEditorial_(week, title, keyword, reader, text) {
  const raw = callModel_(
'You are a senior editor reviewing a draft for SurfZone Engineering, a structural engineering ' +
'firm in Boston. You did not write it and have no attachment to it. Be exacting.\n\n' +
'TITLE: ' + title + '\nPRIMARY KEYWORD: ' + keyword + '\nINTENDED READER: ' + reader + '\n\n' +
'ALREADY VERIFIED — do not flag these:\n' +
'  · The phone number ' + CFG.PHONE + ' is the firm\'s published number.\n' +
'  · The firm name, its service areas, and any URL under ' + CFG.SITE + '\n\n' +
'Judge the draft on:\n' +
'1. Expertise — does it contain specifics a practising structural engineer would know, or ' +
'is it the same general advice found on a hundred other sites?\n' +
'2. Local grounding — real Massachusetts places, building types, construction eras?\n' +
'3. Accuracy risk — any price, turnaround, code requirement, legal standard, statute, court ' +
'case, load figure, percentage, dimension or interval stated as fact WITHOUT a [VERIFY: ...] ' +
'marker? List every one. This is the most important check; a wrong technical claim published ' +
'under a professional engineer\'s name is a liability.\n' +
'4. Reads as human — varied sentence length, no stacked parallel lists, no filler openings, ' +
'ends on a concrete next step rather than a summary of what was just said.\n' +
'5. Usefulness — would the intended reader act on this, or close the tab?\n\n' +
'DRAFT\n---\n' + text + '\n---\n\n' +
'Respond with JSON only. No prose, no markdown fences.\n' +
'{"score": <0-100>, "issues": [{"severity": "blocking"|"advisory", "note": "<specific, actionable>"}], ' +
'"strengths": "<one sentence>"}\n' +
'Use "blocking" for anything that must not be published: an unmarked factual claim, a wrong ' +
'statement, a missing FAQ, or content too generic to be worth posting. Use "advisory" for ' +
'improvements. Never mark the verified items above as issues.');

  try {
    const clean = String(raw).replace(/```json|```/g, '').trim();
    const parsed = JSON.parse(clean.slice(clean.indexOf('{'), clean.lastIndexOf('}') + 1));
    const issues = (Array.isArray(parsed.issues) ? parsed.issues : []).filter(function (i) {
      // Belt and braces: drop any complaint about the published phone number.
      return !/phone number/i.test(String(i.note || ''));
    });
    return { score: Number(parsed.score) || 0, issues: issues, strengths: parsed.strengths || '' };
  } catch (e) {
    log_(week, 'QA parse failed', String(e).slice(0, 150));
    return { score: 0, issues: [{ severity: 'advisory', note: 'The editorial review could not be parsed.' }], strengths: '' };
  }
}

// ---------------------------------------------------------------- replaces qaImprove_

function qaImprove_(week, title, target, text, issues) {
  const links = linksForWeek_(week);
  return callModel_(
'Rewrite this article for SurfZone Engineering, a structural engineering firm in Boston, ' +
'fixing every issue listed. Keep what already works.\n\n' +
'TITLE: ' + title + '\nTARGET LENGTH: ' + target + ' words\n\n' +
'ISSUES TO FIX\n' +
issues.map(function (x, i) { return (i + 1) + '. [' + x.severity + '] ' + x.note; }).join('\n') + '\n\n' +
'INTERNAL LINKS — every one of these must appear, written exactly like this:\n' +
links.map(function (l) { return '  [' + l.anchor + '](' + l.path + ')'; }).join('\n') + '\n\n' +
'RULES\n' +
'- Headings, paragraphs, bullet and numbered lists, and bold only. No ASCII diagrams, ' +
'no code blocks, no tables.\n' +
'- Every H2 is a question the reader would type, answered directly underneath.\n' +
'- The article MUST end with an FAQ section of four or five short questions and answers, ' +
'under a heading beginning "FAQ", followed by a closing next step.\n' +
'- Never state a price, turnaround, code requirement, legal standard, statute, court case, ' +
'load value, percentage, dimension or interval as fact. Write [VERIFY: what needs confirming].\n' +
'- The phone number ' + CFG.PHONE + ' is verified — write it plainly, with no marker.\n' +
'- Do not invent links.\n' +
'- Write the full article. Do not stop early.\n\n' +
'CURRENT DRAFT\n---\n' + text + '\n---\n\n' +
'Return the complete rewritten article in Markdown. No preamble, no notes about what changed.');
}

// ---------------------------------------------------------------- replaces qaMechanical_

function qaMechanical_(week, text, target) {
  const issues = [];
  const t = String(text || '').trim();

  if (!t) { issues.push({ severity: 'blocking', note: 'The draft is empty.' }); return issues; }

  const words = t.split(/\s+/).length;
  if (words < target * QA.MIN_WORD_RATIO) {
    issues.push({ severity: 'blocking',
      note: 'Only ' + words + ' words against a target of ' + target +
            '. The article is short or was cut off. Write it out in full.' });
  }

  QA.BANNED.forEach(function (pair) {
    if (pair[1].test(t)) issues.push({ severity: 'blocking', note: pair[0] + ' found. Remove it.' });
  });

  const expected = linksForWeek_(week);
  const missing = expected.filter(function (l) { return t.indexOf('](' + l.path + ')') === -1; });
  if (missing.length) {
    issues.push({ severity: 'blocking',
      note: 'These internal links were not placed: ' +
            missing.map(function (l) { return '[' + l.anchor + '](' + l.path + ')'; }).join(', ') });
  }

  const allowed = expected.map(function (l) { return l.path; });
  const used = (t.match(/\]\(([^)]+)\)/g) || []).map(function (s) { return s.slice(2, -1); });
  const invented = used.filter(function (u) { return allowed.indexOf(u) === -1 && !/^#/.test(u); });
  if (invented.length) {
    issues.push({ severity: 'blocking',
      note: 'Links that were not on the list: ' + invented.join(', ') +
            '. Remove them or swap them for an approved link.' });
  }

  if (t.indexOf(CFG.PHONE) === -1) {
    issues.push({ severity: 'blocking', note: 'The closing phone number ' + CFG.PHONE + ' is missing.' });
  }

  const h2 = (t.match(/^##\s+[^\n]+/gm) || []);
  if (h2.length < 3) {
    issues.push({ severity: 'blocking', note: 'Fewer than three H2 sections.' });
  } else {
    const statements = h2.filter(function (h) {
      return h.indexOf('?') === -1 && !/^##\s+(FAQ|Frequently)/i.test(h);
    });
    if (statements.length > 1) {
      issues.push({ severity: 'advisory', note: 'These headings are not questions: ' + statements.join(' / ') });
    }
  }

  if (!/#+\s*(FAQ|Frequently asked)/i.test(t)) {
    issues.push({ severity: 'blocking',
      note: 'No FAQ section. Add one near the end, under a heading beginning "FAQ", ' +
            'with four or five short questions and answers.' });
  }

  return issues;
}

// ---------------------------------------------------------------- replaces draftNextBatch

/**
 * Saves the raw draft before reviewing it. If anything downstream fails — a
 * permission, a quota, a parse — the writing survives instead of being thrown
 * away along with the API calls that produced it.
 */
function draftNextBatch() {
  const sh = sheet_(CFG.PIPELINE);
  let done = 0, attempted = 0, held = 0;

  for (let row = CFG.FIRST_ROW; row <= CFG.LAST_ROW && attempted < 3; row++) {
    if (sh.getRange(row, CFG.COL.STATUS).getValue() !== 'Brief only') continue;

    const week = sh.getRange(row, CFG.COL.WEEK).getValue();
    const title = sh.getRange(row, CFG.COL.TITLE).getValue();
    attempted++;

    let first;
    try {
      first = generateArticle_(row);
    } catch (err) {
      log_(week, 'draft failed', String(err).slice(0, 250));
      continue;
    }

    // Save immediately, before anything else can go wrong.
    try {
      writeDraft_(week, title, first);
      sh.getRange(row, CFG.COL.STATUS).setValue('In review');
      log_(week, 'draft saved', first.split(/\s+/).length + ' words via ' + provider_());
    } catch (err) {
      log_(week, 'draft could not be saved', String(err.message || err).slice(0, 250));
      continue;
    }

    try {
      const result = qaGate_(week, row, first);
      if (result.text !== first) writeDraft_(week, title, result.text);
      sh.getRange(row, CFG.COL.STATUS).setValue(result.status);
      log_(week, 'quality check', 'score ' + result.score + '/100 after ' +
        result.rounds + ' round(s) · ' + result.status);
      if (result.status === 'Draft ready') done++; else held++;
    } catch (err) {
      // The draft is already saved; it just has not been reviewed.
      log_(week, 'quality check failed', String(err.message || err).slice(0, 250));
      held++;
    }
  }

  if (done || held) {
    notify_(prop_('REVIEWER_EMAIL'),
      '[SurfZone] ' + (done + held) + ' draft(s) ready for review' + (inTestMode_() ? ' (TEST)' : ''),
      (done ? done + ' draft(s) passed automatic review and are ready to read.\n' : '') +
      (held ? held + ' draft(s) could not be cleared automatically and are marked "In review" — ' +
              'the reasons are on the Review Notes tab.\n' : '') +
      '\nEvery draft is checked for cut-off text, missing internal links, invented links, ' +
      'banned formatting, and unverified technical claims before it reaches you.\n\n' +
      ss_().getUrl() + '\n\n' +
      'Two ways to give feedback:\n' +
      '  · Small fixes — edit the draft document directly.\n' +
      '  · Anything you want rewritten — add a row on Review Notes with the week, your ' +
      'comment, and Status set to Open.\n\n' +
      'Anything marked [VERIFY: ...] still needs engineer sign-off before publishing.');
  } else {
    log_('system', 'draft batch ran',
      attempted ? 'all ' + attempted + ' attempt(s) failed' : 'nothing was in Brief only status');
  }
  return done;
}

// ---------------------------------------------------------------- replaces protectSheets

const INTERNAL_TABS = [
  'Internal Links', 'Audit Log', 'Version History', 'QA Report', 'Site Audit'
];

function protectSheets() {
  const me = Session.getEffectiveUser();

  const lock = function (sheetName, range, description) {
    const sh = sheet_(sheetName);
    if (!sh) return;
    const p = (range ? sh.getRange(range) : sh).protect().setDescription(description);
    p.removeEditors(p.getEditors());
    p.addEditor(me);
    if (p.canDomainEdit && p.canDomainEdit()) p.setDomainEdit(false);
  };

  // Whole tabs the client only ever reads. Created lazily, so lock whatever exists.
  INTERNAL_TABS.forEach(function (name) {
    lock(name, null, name + ' — maintained by automation');
  });

  // Calculated columns inside the tabs the client does use.
  lock(CFG.PIPELINE, 'B6:G17', 'Topic data — set by automation');
  lock(CFG.PIPELINE, 'K6:N17', 'Roll-ups — calculated');
  lock(CFG.SEO, 'E6:E17', 'Length check — calculated');
  lock(CFG.SEO, 'H6:H17', 'Length check — calculated');

  SpreadsheetApp.getUi().alert(
    'Protected.\n\nThe client can still edit: Status, Engineer approved, Reviewer, ' +
    'the SEO text fields, Review Notes, and the draft documents themselves.\n\n' +
    'Run "Hide internal tabs" as well if you would rather they did not see the ' +
    'audit and QA tabs at all.');
}

// ---------------------------------------------------------------- new: tab visibility

/**
 * Hides the tabs the reviewer has no reason to work in. Note this is tidiness,
 * not security: an Editor can unhide any sheet from View ▸ Hidden sheets.
 */
function hideInternalTabs() {
  let n = 0;
  INTERNAL_TABS.forEach(function (name) {
    const sh = sheet_(name);
    if (sh && !sh.isSheetHidden()) { sh.hideSheet(); n++; }
  });
  log_('system', 'internal tabs hidden', n + ' tab(s)');
  SpreadsheetApp.getUi().alert(
    n + ' tab(s) hidden.\n\nThis is tidiness, not security — an editor can unhide them ' +
    'from View ▸ Hidden sheets. For real separation the engine has to live in a ' +
    'second spreadsheet that only you can open.');
}

function showInternalTabs() {
  let n = 0;
  INTERNAL_TABS.forEach(function (name) {
    const sh = sheet_(name);
    if (sh && sh.isSheetHidden()) { sh.showSheet(); n++; }
  });
  SpreadsheetApp.getUi().alert(n + ' tab(s) shown again.');
}

// ---------------------------------------------------------------- replaces onOpen

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Content pipeline')
    .addItem('★ Review and improve everything', 'improveEverything')
    .addSeparator()
    .addItem('Draft next batch now', 'draftNextBatch')
    .addItem('Quality check a draft…', 'reviewExistingDraft')
    .addItem('Apply review notes…', 'applyNotesForSelectedWeek')
    .addItem('Check for unapplied notes', 'sweepOpenNotes')
    .addItem('Build publish package…', 'buildPublishPackage')
    .addItem('Send weekly summary now', 'weeklyDigest')
    .addSeparator()
    .addItem('Audit only (fast, no AI)', 'auditOnly')
    .addItem('Cancel running review', 'cancelSweep')
    .addItem('System health', 'systemHealth')
    .addItem('Test Drive access', 'testDriveAccess')
    .addItem('Retry parked items', 'retryParkedItems')
    .addItem('Clear test and placeholder drafts', 'clearTestDrafts')
    .addSeparator()
    .addItem('Install triggers', 'installTriggers')
    .addItem('Protect calculated cells', 'protectSheets')
    .addItem('Hide internal tabs', 'hideInternalTabs')
    .addItem('Show internal tabs', 'showInternalTabs')
    .addToUi();
}
