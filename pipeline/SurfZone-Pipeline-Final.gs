/**
 * SurfZone Engineering — Content Pipeline
 * =======================================
 * Complete automation, self-healing. One file. Nothing to edit.
 *
 * If any earlier version of this script is in the editor, DELETE ALL OF IT
 * FIRST. Apps Script does not warn about duplicate function names — it keeps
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
 *      GEMINI_MODEL is optional — if the model name is stale, the script reads
 *      the replacement out of Google's own error message and adopts it.
 *      Add ANTHROPIC_API_KEY later, when you switch to delivery.
 *
 *   3. Run installTriggers(), then protectSheets()
 *   4. Reload the sheet and use the "Content pipeline" menu
 *
 * ─────────────────────────────────────────────────────────────────────────────
 * SELF-HEALING
 *   · A dead model name is replaced automatically from the 404 response
 *   · Rate limits and 5xx get one backoff retry
 *   · A note that fails three times is parked and emailed, not retried forever
 *   · The seeded example row deletes itself on the first sweep
 *
 * TEST MODE
 *   While PROVIDER is 'gemini', every draft is stamped as test output and
 *   cannot become a publish package. If PROVIDER is unset, the script defaults
 *   to 'claude' — the safe state is the default.
 *
 * WHAT STAYS MANUAL
 *   The client reads, edits, approves. Someone pastes the finished post into
 *   Squarespace, which has no public API for blog posts.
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

function protectSheets() {
  const me = Session.getEffectiveUser();

  const lock = (sheetName, range, description) => {
    const sh = sheet_(sheetName);
    if (!sh) return;
    const p = (range ? sh.getRange(range) : sh).protect().setDescription(description);
    p.removeEditors(p.getEditors());
    p.addEditor(me);
    if (p.canDomainEdit && p.canDomainEdit()) p.setDomainEdit(false);
  };

  lock(CFG.LINKS, null, 'Link map — managed by automation');
  lock(CFG.LOG, null, 'Audit log — must not be edited');
  lock(CFG.HISTORY, null, 'Version history — must not be edited');
  lock(CFG.PIPELINE, 'B6:G17', 'Topic data — set by automation');
  lock(CFG.PIPELINE, 'K6:N17', 'Roll-ups — calculated');
  lock(CFG.SEO, 'E6:E17', 'Length check — calculated');
  lock(CFG.SEO, 'H6:H17', 'Length check — calculated');

  SpreadsheetApp.getUi().alert(
    'Protected.\n\nThe client can still edit: Status, Engineer approved, Reviewer, ' +
    'the SEO text fields, Review Notes, and the draft text itself.');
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

function callAnthropic_(prompt) {
  const res = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
    method: 'post',
    contentType: 'application/json',
    headers: { 'x-api-key': prop_('ANTHROPIC_API_KEY'), 'anthropic-version': '2023-06-01' },
    payload: JSON.stringify({
      model: optProp_('CLAUDE_MODEL', CFG.CLAUDE_MODEL),
      max_tokens: 4000,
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

function currentDraft_(week) {
  const sh = sheet_(CFG.DRAFTS);
  if (!sh || sh.getLastRow() < 6) return { row: -1, title: '', text: '' };
  const rows = sh.getRange(6, 2, sh.getLastRow() - 5, 4).getValues();
  let found = { row: -1, title: '', text: '' };
  rows.forEach((r, i) => {
    if (r[0] === week) found = { row: 6 + i, title: r[1], text: String(r[3]) };
  });
  return found;
}

function writeDraft_(week, title, text) {
  const sh = sheet_(CFG.DRAFTS);
  let row = currentDraft_(week).row;
  if (row === -1) row = Math.max(sh.getLastRow() + 1, 6);
  sh.getRange(row, 2).setValue(week);
  sh.getRange(row, 3).setValue(title);
  sh.getRange(row, 4).setValue(text.split(/\s+/).length);
  sh.getRange(row, 5).setValue(text).setWrap(false);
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

function draftNextBatch() {
  const sh = sheet_(CFG.PIPELINE);
  let done = 0;

  for (let row = CFG.FIRST_ROW; row <= CFG.LAST_ROW && done < 3; row++) {
    if (sh.getRange(row, CFG.COL.STATUS).getValue() !== 'Brief only') continue;
    const week = sh.getRange(row, CFG.COL.WEEK).getValue();
    try {
      const text = generateArticle_(row);
      writeDraft_(week, sh.getRange(row, CFG.COL.TITLE).getValue(), text);
      sh.getRange(row, CFG.COL.STATUS).setValue('Draft ready');
      log_(week, 'draft generated', text.split(/\s+/).length + ' words via ' + provider_());
      done++;
    } catch (err) {
      log_(week, 'draft failed', String(err));
    }
  }

  if (done) {
    notify_(prop_('REVIEWER_EMAIL'),
      '[SurfZone] ' + done + ' new draft(s) ready for review' + (inTestMode_() ? ' (TEST)' : ''),
      'New drafts are in the pipeline sheet.\n\n' + ss_().getUrl() + '\n\n' +
      'Open the Drafts tab and read through. Two ways to give feedback:\n\n' +
      '  · Small fixes — edit the draft text directly.\n' +
      '  · Anything you want rewritten — add a row on the Review Notes tab with the week, ' +
      'your comment, and Status set to Open. The draft is revised automatically.\n\n' +
      'When you are happy, set Status to Approved on the Pipeline tab. ' +
      'Technical claims still need engineer sign-off first.');
  } else {
    log_('system', 'draft batch ran', 'nothing was in Brief only status');
  }
  return done;
}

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
'INTERNAL LINKS — place each marker where the anchor text naturally belongs:\n' +
links.map(l => '  [INTERNAL LINK: ' + l.path + ' "' + l.anchor + '"]').join('\n') + '\n\n' +
'REQUIREMENTS\n' +
'- Open on a specific situation the reader is actually in, never a dictionary definition.\n' +
'- Put the key claim in the first paragraph, in bold. AI answer engines cite the top of the page.\n' +
'- Phrase every H2 as a question the reader would type, and answer it directly underneath.\n' +
'- Include at least one detail only a practising structural engineer would know to mention.\n' +
'- Name real Massachusetts places, building types, and construction eras. Never write "your property".\n' +
'- Vary sentence length. Do not stack three-item lists in every paragraph.\n' +
'- Use the primary keyword three or four times, never forced.\n' +
'- End with a concrete next step and the phone number ' + CFG.PHONE + ', not a summary.\n' +
'- Close with a FAQ of four or five short questions and answers.\n' +
'- Never state a price, a turnaround time, or a code requirement as fact. Where the point needs one, ' +
'write [VERIFY: what needs confirming] so the engineer can fill it in.\n\n' +
'Return the article in Markdown. No preamble, no commentary.');
}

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

function clearTestDrafts() {
  const ui = SpreadsheetApp.getUi();
  if (ui.alert('Clear test drafts?',
      'This empties any draft generated in test mode and sets those weeks back to Brief only.',
      ui.ButtonSet.OK_CANCEL) !== ui.Button.OK) return;

  const sh = sheet_(CFG.DRAFTS);
  if (!sh || sh.getLastRow() < 6) { ui.alert('Nothing to clear.'); return; }
  const rows = sh.getRange(6, 2, sh.getLastRow() - 5, 4).getValues();
  let n = 0;
  rows.forEach((r, i) => {
    if (r[0] && String(r[3]).indexOf('TEST OUTPUT') !== -1) {
      const row = 6 + i;
      sh.getRange(row, 4).clearContent();
      sh.getRange(row, 5).clearContent();
      setStatus_(r[0], 'Brief only');
      log_(r[0], 'test draft cleared');
      n++;
    }
  });
  ui.alert(n + ' test draft(s) cleared.');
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

function callGemini_(prompt, isRetry) {
  const model = optProp_('GEMINI_MODEL', CFG.GEMINI_MODEL_DEFAULT);
  const url = 'https://generativelanguage.googleapis.com/v1beta/models/' +
              model + ':generateContent?key=' + prop_('GEMINI_API_KEY');

  const res = UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify({
      contents: [{ parts: [{ text: prompt }] }],
      generationConfig: { maxOutputTokens: 4000, temperature: 0.7 }
    }),
    muteHttpExceptions: true
  });

  const code = res.getResponseCode();
  const bodyText = res.getContentText();

  // Dead model: adopt the name Google suggests and try once more.
  if (code === 404 && !isRetry) {
    const healed = healModelName_(bodyText);
    if (healed) return callGemini_(prompt, true);
  }

  // Rate limited or transient: one backoff attempt.
  if ((code === 429 || code >= 500) && !isRetry) {
    Utilities.sleep(5000);
    return callGemini_(prompt, true);
  }

  if (code !== 200) {
    throw new Error('Gemini ' + code + ': ' + bodyText.slice(0, 300));
  }

  const body = JSON.parse(bodyText);
  if (!body.candidates || !body.candidates.length) {
    throw new Error('Gemini returned no candidates: ' + bodyText.slice(0, 200));
  }
  const parts = body.candidates[0].content && body.candidates[0].content.parts;
  if (!parts) throw new Error('Gemini response had no text parts');
  return parts.map(p => p.text || '').join('\n');
}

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

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Content pipeline')
    .addItem('Draft next batch now', 'draftNextBatch')
    .addItem('Apply review notes…', 'applyNotesForSelectedWeek')
    .addItem('Check for unapplied notes', 'sweepOpenNotes')
    .addItem('Build publish package…', 'buildPublishPackage')
    .addItem('Send weekly summary now', 'weeklyDigest')
    .addSeparator()
    .addItem('System health', 'systemHealth')
    .addItem('Retry parked items', 'retryParkedItems')
    .addItem('Clear test drafts', 'clearTestDrafts')
    .addSeparator()
    .addItem('Install triggers', 'installTriggers')
    .addItem('Protect calculated cells', 'protectSheets')
    .addToUi();
}
