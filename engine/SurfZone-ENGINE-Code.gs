/**
 * SurfZone Engineering — Pipeline Engine
 * ======================================
 * This script lives on the ENGINE workbook. The client never opens it.
 *
 * ─────────────────────────────────────────────────────────────────────────────
 * TWO WORKBOOKS, ON PURPOSE
 *   An editor on a spreadsheet can open Apps Script and read the API key, and
 *   can unhide any sheet. So the client gets their own workbook holding only
 *   what they work on — the article, its status, their notes — and this one
 *   holds the topics, SEO fields, link map, QA reports, audit log and history.
 *
 *   The engine writes drafts and statuses out to the client workbook and reads
 *   their decisions back. Because a trigger can only watch its own workbook,
 *   the client side is polled every five minutes rather than reacting instantly.
 *
 * ─────────────────────────────────────────────────────────────────────────────
 * SETUP
 *   1. Create both workbooks in YOUR Drive from the two .xlsx files.
 *   2. On the ENGINE workbook: Extensions ▸ Apps Script, paste this file, save.
 *   3. Control tab: paste the client workbook's ID (from its URL, between
 *      /d/ and /edit) into the "Client sheet ID" cell.
 *   4. Project Settings ▸ Script Properties:
 *
 *        PROVIDER            gemini      (switch to 'claude' for delivery)
 *        GEMINI_API_KEY      free key from https://aistudio.google.com
 *        ANTHROPIC_API_KEY   for delivery
 *        REVIEWER_EMAIL      the SurfZone contact
 *        TEAM_EMAIL          you
 *
 *   5. Run installTriggers(), then "Check client link" from the menu.
 *   6. Share the CLIENT workbook with the contact as Editor. Never share this one.
 *
 * WHAT STAYS MANUAL
 *   The client reads, edits, approves. An engineer signs off on the technical
 *   claims. Someone pastes the finished post into Squarespace, which has no
 *   public API for blog posts.
 */

const CFG = {
  // engine tabs
  CONTROL: 'Control',
  TOPICS: 'Topics',
  SEO: 'SEO Fields',
  LINKS: 'Internal Links',
  LOG: 'Audit Log',
  HISTORY: 'Version History',
  QA_TAB: 'QA Report',
  AUDIT_TAB: 'Site Audit',
  // client tabs
  C_ARTICLES: 'Articles',
  C_NOTES: 'Notes',

  FIRST_ROW: 6,
  LAST_ROW: 17,

  // Topics: B week, C date, D title, E keyword, F reader, G target, H status, I doc, J score
  T: { WEEK: 2, DATE: 3, TITLE: 4, KEYWORD: 5, READER: 6, TARGET: 7, STATUS: 8, DOC: 9, SCORE: 10 },
  // Articles: B week, C date, D title, E link, F status, G engineer, H notes open
  A: { WEEK: 2, DATE: 3, TITLE: 4, LINK: 5, STATUS: 6, ENG: 7, NOTES: 8 },
  // Notes: B week, C date, D name, E comment, F status, G resolution
  N: { WEEK: 2, DATE: 3, BY: 4, COMMENT: 5, STATUS: 6, RESOLUTION: 7 },

  CLAUDE_MODEL: 'claude-sonnet-5',
  GEMINI_MODEL_DEFAULT: 'gemini-2.0-flash',
  TEST_BANNER: '<<< TEST OUTPUT — generated in test mode, not for delivery >>>'
};

/** Engine status ➝ the plain words the client sees. */
const TO_CLIENT = {
  'Brief only': 'Not ready yet',
  'In review': 'Not ready yet',
  'Draft ready': 'Ready to read',
  'Changes requested': 'Changes requested',
  'Approved': 'Approved',
  'Published': 'Published'
};
/** and back again */
const FROM_CLIENT = {
  'Changes requested': 'Changes requested',
  'Approved': 'Approved',
  'Published': 'Published'
};

const QA = {
  PASS_SCORE: 80,
  MAX_ROUNDS: 2,
  MIN_WORD_RATIO: 0.75,
  BANNED: [
    ['ASCII diagram or code block', /```/],
    ['Markdown table', /\|\s*:?-{3,}/],
    ['Generic filler opening', /^(#[^\n]*\n+)?(In today's|In the world of|When it comes to|Whether you)/i],
    ['Unfinished sentence at the end', /[a-z,;(\[]\s*$/]
  ]
};

const SWEEP = {
  QUEUE_KEY: 'sweep:queue',
  BUDGET_MS: 4 * 60 * 1000,
  IMPROVE_BELOW: 90
};

const MAX_RETRIES = 3;
const DOC_FOLDER_NAME = 'SurfZone drafts';

// ================================================================ workbooks

function ss_() { return SpreadsheetApp.getActive(); }
function sheet_(name) { return ss_().getSheetByName(name); }

function control_(label) {
  const sh = sheet_(CFG.CONTROL);
  for (let r = 6; r <= 12; r++) {
    if (String(sh.getRange(r, 2).getValue()).trim() === label) {
      return String(sh.getRange(r, 3).getValue()).trim();
    }
  }
  return '';
}

function SITE() { return control_('Site') || 'https://www.surfzoneengineering.com'; }
function PHONE() { return control_('Phone') || '(617) 299-0722'; }
function BYLINE() { return control_('Author byline') || 'Farzam Maleki, P.E.'; }

/** The client workbook, opened by the ID pasted on the Control tab. */
function client_() {
  const id = control_('Client sheet ID');
  if (!id || id.indexOf('paste') === 0) {
    throw new Error('No client sheet ID on the Control tab. Paste it from the client ' +
                    'workbook URL, between /d/ and /edit.');
  }
  return SpreadsheetApp.openById(id);
}
function cSheet_(name) { return client_().getSheetByName(name); }

// ================================================================ logging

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

// ================================================================ row lookup

function topicRow_(week) {
  const sh = sheet_(CFG.TOPICS);
  for (let r = CFG.FIRST_ROW; r <= CFG.LAST_ROW; r++) {
    if (sh.getRange(r, CFG.T.WEEK).getValue() === week) return r;
  }
  return -1;
}

function articleRow_(week) {
  const sh = cSheet_(CFG.C_ARTICLES);
  for (let r = CFG.FIRST_ROW; r <= CFG.LAST_ROW; r++) {
    if (sh.getRange(r, CFG.A.WEEK).getValue() === week) return r;
  }
  return -1;
}

/** Sets the engine status and mirrors the plain-English version to the client. */
function setStatus_(week, status) {
  const r = topicRow_(week);
  if (r === -1) return;
  sheet_(CFG.TOPICS).getRange(r, CFG.T.STATUS).setValue(status);
  try {
    const cr = articleRow_(week);
    if (cr !== -1) {
      cSheet_(CFG.C_ARTICLES).getRange(cr, CFG.A.STATUS)
        .setValue(TO_CLIENT[status] || 'Not ready yet');
    }
  } catch (e) {
    log_(week, 'could not mirror status', String(e).slice(0, 150));
  }
}

function linksForWeek_(week) {
  const sh = sheet_(CFG.LINKS);
  if (!sh || sh.getLastRow() < 6) return [];
  const site = SITE();
  return sh.getRange(6, 2, sh.getLastRow() - 5, 3).getValues()
    .filter(function (r) { return r[0] === week && r[1]; })
    .map(function (r) { return { anchor: r[1], path: String(r[2]).replace(site, '') }; });
}

// ================================================================ drafts

function currentDraft_(week) {
  const r = topicRow_(week);
  if (r === -1) return { row: -1, title: '', text: '' };
  const sh = sheet_(CFG.TOPICS);
  const title = sh.getRange(r, CFG.T.TITLE).getValue();
  const url = String(sh.getRange(r, CFG.T.DOC).getValue() || '');
  // Apps Script hands back two shapes for a Doc URL depending on how it was
  // created: .../document/d/<id>/edit and .../open?id=<id>. Accept both.
  const m = url.match(/\/document\/d\/([a-zA-Z0-9_-]{20,})/) ||
            url.match(/[?&]id=([a-zA-Z0-9_-]{20,})/);
  if (!m) return { row: r, title: title, text: '' };
  try {
    // Read it back as Markdown, not flat text. The quality checks look for ## and
    // ](path); once the Doc is rendered those are real headings and real links, so
    // plain text would make every re-check report a perfectly good article as broken.
    return { row: r, title: title, text: docToMarkdown_(DocumentApp.openById(m[1])) };
  } catch (e) {
    log_(week, 'could not open draft doc', String(e).slice(0, 150));
    return { row: r, title: title, text: '' };
  }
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

  // The client only ever needs to read it.
  try {
    DriveApp.getFileById(doc.getId())
      .setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.EDIT);
  } catch (e) {
    log_(week, 'could not set doc sharing', String(e).slice(0, 150));
  }

  // Store the canonical /document/d/<id>/edit form rather than whatever shape
  // getUrl() happens to return.
  const canonical = 'https://docs.google.com/document/d/' + doc.getId() + '/edit';

  const r = topicRow_(week);
  if (r !== -1) sheet_(CFG.TOPICS).getRange(r, CFG.T.DOC).setValue(canonical);

  try {
    const cr = articleRow_(week);
    if (cr !== -1) {
      cSheet_(CFG.C_ARTICLES).getRange(cr, CFG.A.LINK)
        .setFormula('=HYPERLINK("' + canonical + '","Open the article")');
    }
  } catch (e) {
    log_(week, 'could not publish link to client', String(e).slice(0, 150));
  }
  return canonical;
}

/** One-off repair: rewrites any stored draft link into the canonical form. */
function normaliseDraftLinks() {
  const t = sheet_(CFG.TOPICS);
  let fixed = 0;
  for (let r = CFG.FIRST_ROW; r <= CFG.LAST_ROW; r++) {
    const url = String(t.getRange(r, CFG.T.DOC).getValue() || '');
    if (!url || url.indexOf('/document/d/') !== -1) continue;
    const m = url.match(/[?&]id=([a-zA-Z0-9_-]{20,})/);
    if (!m) continue;
    const canonical = 'https://docs.google.com/document/d/' + m[1] + '/edit';
    t.getRange(r, CFG.T.DOC).setValue(canonical);
    const week = t.getRange(r, CFG.T.WEEK).getValue();
    try {
      const cr = articleRow_(week);
      if (cr !== -1) {
        cSheet_(CFG.C_ARTICLES).getRange(cr, CFG.A.LINK)
          .setFormula('=HYPERLINK("' + canonical + '","Open the article")');
      }
    } catch (e) {}
    fixed++;
  }
  log_('system', 'draft links normalised', fixed + ' link(s)');
  SpreadsheetApp.getUi().alert(fixed + ' draft link(s) rewritten into the standard form.');
}

// ================================================================ client sync

/** Reads the client's decisions and notes. Runs every five minutes. */
function syncFromClient() {
  let arts, notes;
  try {
    arts = cSheet_(CFG.C_ARTICLES);
    notes = cSheet_(CFG.C_NOTES);
  } catch (e) {
    log_('system', 'client sheet unreachable', String(e).slice(0, 200));
    return;
  }

  const topics = sheet_(CFG.TOPICS);

  // 1. status and sign-off changes
  for (let r = CFG.FIRST_ROW; r <= CFG.LAST_ROW; r++) {
    const week = arts.getRange(r, CFG.A.WEEK).getValue();
    if (!week) continue;

    const clientStatus = String(arts.getRange(r, CFG.A.STATUS).getValue() || '');
    const engineer = String(arts.getRange(r, CFG.A.ENG).getValue() || '');
    const mapped = FROM_CLIENT[clientStatus];
    if (!mapped) continue;                       // nothing the client can act on

    const tr = topicRow_(week);
    if (tr === -1) continue;
    const engineStatus = String(topics.getRange(tr, CFG.T.STATUS).getValue() || '');
    if (engineStatus === mapped) continue;       // already handled

    if (mapped === 'Approved' && engineer !== 'Yes') {
      arts.getRange(r, CFG.A.STATUS).setValue('Ready to read');
      log_(week, 'approval blocked', 'engineer had not signed off');
      try {
        notify_(prop_('REVIEWER_EMAIL'),
          '[SurfZone] ' + week + ' — engineer sign-off still needed',
          'The article was marked Approved, but "Engineer approved" is still No.\n\n' +
          'Set that to Yes once the engineer has checked the technical claims, then ' +
          'mark it Approved again.\n\n' + client_().getUrl());
      } catch (e) {}
      continue;
    }

    topics.getRange(tr, CFG.T.STATUS).setValue(mapped);
    log_(week, 'client set status', mapped + ' / engineer: ' + engineer);

    if (mapped === 'Approved') {
      try {
        const url = buildPublishPackage_(week);
        notify_(prop_('REVIEWER_EMAIL'),
          '[SurfZone] ' + week + ' is ready to publish',
          'Nice work — this one is approved and signed off.\n\n' +
          topics.getRange(tr, CFG.T.TITLE).getValue() + '\n\n' +
          'Everything you need is in this document:\n' + url + '\n\n' +
          'To publish it:\n\n' +
          '  1. In Squarespace, start a new blog post.\n' +
          '  2. Copy the article body from the document and paste it in.\n' +
          '  3. Open the post settings and fill in the SEO title, the meta description\n' +
          '     and the URL slug. They are listed at the top of the document.\n' +
          '  4. The document also lists a few phrases that should be links. Find each\n' +
          '     phrase in the post and link it to the address shown next to it.\n' +
          '  5. Publish, then come back to the sheet and set Status to Published.\n\n' +
          'It usually takes about five minutes. If anything looks off, just reply to this email.',
          true);
        try {
          notify_(prop_('TEAM_EMAIL'), '[SurfZone] ' + week + ' sent to the client to publish',
            topics.getRange(tr, CFG.T.TITLE).getValue() + '\n\n' + url);
        } catch (e) {}
        log_(week, 'publish package sent to client', url);
      } catch (err) {
        log_(week, 'publish package failed', String(err.message || err).slice(0, 200));
        try {
          notify_(prop_('TEAM_EMAIL'), '[SurfZone] ' + week + ' — publish package failed',
            String(err.message || err) + '\n\n' + ss_().getUrl());
        } catch (e) {}
      }
    }
  }

  // 2. open notes
  if (notes.getLastRow() >= 6) {
    const rows = notes.getRange(6, 2, notes.getLastRow() - 5, 6).getValues();
    const weeks = {};
    rows.forEach(function (n) {
      if (n[0] && n[3] && String(n[3]).trim() && n[4] === 'Open') weeks[n[0]] = true;
    });
    Object.keys(weeks).forEach(function (week) {
      const key = 'note:' + week;
      if (failCount_(key) >= MAX_RETRIES) return;
      try {
        if (applyNotesFor_(week)) { setStatus_(week, 'Draft ready'); clearFail_(key); }
      } catch (err) {
        const n = bumpFail_(key);
        log_(week, 'note apply failed ' + n + '/' + MAX_RETRIES, String(err).slice(0, 200));
        if (n >= MAX_RETRIES) parkNote_(week, String(err));
      }
    });
  }
}

/** Pushes titles, dates and current statuses out to the client workbook. */
function pushToClient() {
  const topics = sheet_(CFG.TOPICS);
  const arts = cSheet_(CFG.C_ARTICLES);
  let n = 0;
  for (let r = CFG.FIRST_ROW; r <= CFG.LAST_ROW; r++) {
    const week = topics.getRange(r, CFG.T.WEEK).getValue();
    if (!week) continue;
    const cr = articleRow_(week);
    if (cr === -1) continue;
    arts.getRange(cr, CFG.A.DATE).setValue(topics.getRange(r, CFG.T.DATE).getValue());
    arts.getRange(cr, CFG.A.TITLE).setValue(topics.getRange(r, CFG.T.TITLE).getValue());
    const st = String(topics.getRange(r, CFG.T.STATUS).getValue() || 'Brief only');
    arts.getRange(cr, CFG.A.STATUS).setValue(TO_CLIENT[st] || 'Not ready yet');
    const doc = String(topics.getRange(r, CFG.T.DOC).getValue() || '');
    if (doc) arts.getRange(cr, CFG.A.LINK).setFormula('=HYPERLINK("' + doc + '","Open the article")');
    n++;
  }
  log_('system', 'pushed to client', n + ' row(s)');
  return n;
}

function checkClientLink() {
  const ui = SpreadsheetApp.getUi();
  try {
    const c = client_();
    const arts = c.getSheetByName(CFG.C_ARTICLES);
    const notes = c.getSheetByName(CFG.C_NOTES);
    if (!arts || !notes) throw new Error('The client workbook is missing an Articles or Notes tab.');
    const n = pushToClient();
    ui.alert('Connected.\n\nClient workbook: ' + c.getName() +
             '\n' + c.getUrl() + '\n\n' + n + ' row(s) synced.');
  } catch (e) {
    ui.alert('Not connected.\n\n' + (e.message || e));
  }
}

function parkNote_(week, errorText) {
  try {
    const notes = cSheet_(CFG.C_NOTES);
    const rows = notes.getRange(6, 2, Math.max(notes.getLastRow() - 5, 1), 6).getValues();
    rows.forEach(function (n, i) {
      if (n[0] === week && n[4] === 'Open') {
        notes.getRange(6 + i, CFG.N.RESOLUTION)
          .setValue('We could not do this automatically — a person is looking at it.');
      }
    });
  } catch (e) {}
  log_(week, 'note parked', 'stopped retrying after ' + MAX_RETRIES + ' failures');
  try {
    notify_(prop_('TEAM_EMAIL'),
      '[SurfZone] ' + week + ' — automatic revision keeps failing',
      'Three attempts failed, so it has been parked.\n\nLast error:\n' +
      errorText.slice(0, 500) + '\n\n' + ss_().getUrl());
  } catch (e) {}
}

function retryParkedItems() {
  const props = PropertiesService.getScriptProperties();
  const all = props.getProperties();
  let n = 0;
  Object.keys(all).forEach(function (k) {
    if (k.indexOf('fail:') === 0) { props.deleteProperty(k); n++; }
  });
  log_('system', 'parked items reset', n + ' item(s)');
  SpreadsheetApp.getUi().alert(n ? n + ' parked item(s) reset.' : 'Nothing was parked.');
}

// ================================================================ carried helpers

function prop_(k) {
  const v = PropertiesService.getScriptProperties().getProperty(k);
  if (!v) throw new Error('Missing script property: ' + k);
  return v;
}

function optProp_(k, fallback) {
  return PropertiesService.getScriptProperties().getProperty(k) || fallback;
}

function provider_() {
  return (optProp_('PROVIDER', 'claude') === 'gemini') ? 'gemini' : 'claude';
}

function inTestMode_() { return provider_() === 'gemini'; }

function callModel_(prompt) {
  const text = inTestMode_() ? callGemini_(prompt) : callAnthropic_(prompt);
  // The banner exists to stop trial output reaching a client by accident. Once
  // the cheap model IS the delivery model it only gets in the way, so it is now
  // opt-in: set STAMP_TEST_OUTPUT to 'yes' while experimenting.
  const stamping = optProp_('STAMP_TEST_OUTPUT', 'no') === 'yes';
  return (inTestMode_() && stamping) ? CFG.TEST_BANNER + '\n\n' + text : text;
}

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
    throw new Error('QUOTA_EXHAUSTED: the free daily quota is used up.');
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

function notify_(to, subject, body, replyToTeam) {
  const opts = { to: to, subject: subject, body: body };
  if (replyToTeam) {
    try { opts.replyTo = prop_('TEAM_EMAIL'); } catch (e) {}
  }
  MailApp.sendEmail(opts);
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

/** Renders Markdown into a Doc with real headings, lists and bold runs. */
/**
 * Turns [label](url) into a real link.
 *
 * The label characters are never deleted — only the surrounding brackets and
 * the url are removed — so whatever bold, size or heading the label already
 * carried survives. Deleting and re-inserting the text loses all of that.
 */
function linkifyParagraph_(para, site) {
  const text = para.editAsText();
  let guard = 0;
  while (guard++ < 40) {
    const m = text.findText('\\[[^\\]]+\\]\\([^)]+\\)');
    if (!m) break;
    const el = m.getElement().asText();
    const s0 = m.getStartOffset(), e0 = m.getEndOffsetInclusive();
    const whole = el.getText().substring(s0, e0 + 1);
    const parts = whole.match(/^\[([^\]]+)\]\(([^)]+)\)$/);
    if (!parts) break;

    const label = parts[1];
    let url = parts[2];
    if (url.charAt(0) === '/') url = site + url;
    if (url.indexOf('http') !== 0) { break; }

    // Work from the right so the earlier offsets stay valid, and never touch
    // the label itself.
    el.deleteText(s0 + 1 + label.length, e0);   // "](url)"
    el.deleteText(s0, s0);                      // "["
    el.setLinkUrl(s0, s0 + label.length - 1, url);
  }
}

function renderMarkdown_(body, md) {
  const site = SITE();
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

    linkifyParagraph_(para, site);

    boldifyParagraph_(para);
  });
}

/** Turns **bold** into real bold and removes the asterisks. */
function boldifyParagraph_(para) {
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
}

function draftFolder_() {
  const ssFile = DriveApp.getFileById(ss_().getId());
  const parents = ssFile.getParents();
  const base = parents.hasNext() ? parents.next() : DriveApp.getRootFolder();

  const existing = base.getFoldersByName(DOC_FOLDER_NAME);
  return existing.hasNext() ? existing.next() : base.createFolder(DOC_FOLDER_NAME);
}

function qaEditorial_(week, title, keyword, reader, text) {
  const raw = callModel_(
'You are a senior editor reviewing a draft for SurfZone Engineering, a structural engineering ' +
'firm in Boston. You did not write it and have no attachment to it. Be exacting.\n\n' +
'TITLE: ' + title + '\nPRIMARY KEYWORD: ' + keyword + '\nINTENDED READER: ' + reader + '\n\n' +
'ALREADY VERIFIED — do not flag these:\n' +
'  · The phone number ' + PHONE() + ' is the firm\'s published number.\n' +
'  · The firm name, its service areas, and any URL under ' + SITE() + '\n\n' +
'Judge the draft on:\n' +
'1. Expertise — does it contain specifics a practising structural engineer would know, or ' +
'is it the same general advice found on a hundred other sites?\n' +
'2. Local grounding — real Massachusetts places, building types, construction eras?\n' +
'3. Accuracy risk — this cuts both ways.\n' +
'   (a) Anything an engineer must check, stated as fact with NO [VERIFY: ...] marker: code ' +
'values, prices, turnarounds, legal standards, statistics, material properties. List every one. ' +
'A wrong technical claim published under a professional engineer\'s name is a liability.\n' +
'   (b) Markers on things that never needed one — construction eras in examples, place names, ' +
'qualitative words, counts in the author\'s own lists, and universal physical constants such as ' +
'the density of water or ice. List these too; they make the article unreadable and waste the ' +
'reviewer\'s time. More than six markers in total is itself a problem: say so and name the ones ' +
'to drop.\n' +
'   (c) NEVER suggest adding a specific code value, load figure, statutory citation or named ' +
'regulation. Only the engineer can supply those. Asking for them pushes the writer into exactly ' +
'the unverifiable claims you are meant to be catching.\n' +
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
'- Mark only what an engineer must check — code values, prices, turnarounds, legal ' +
'standards, statistics, material properties — with a plain [VERIFY: ...] after the claim. ' +
'Never wrap the marker in backticks.\n' +
'- Do NOT mark construction eras in examples, place names, qualitative words, counts in ' +
'your own lists, or the phone number ' + PHONE() + '.\n' +
'- At most six markers in the whole article. Beyond that, cut the claim instead of flagging it.\n' +
'- Do not invent links.\n' +
'- Write the full article. Do not stop early.\n\n' +
'CURRENT DRAFT\n---\n' + text + '\n---\n\n' +
'Return the complete rewritten article in Markdown. No preamble, no notes about what changed.');
}

function logQA_(week, round, score, issues, strengths, passed) {
  let sh = sheet_(CFG.QA_TAB);
  if (!sh) {
    sh = ss_().insertSheet(CFG.QA_TAB);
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

// ================================================================ generation

function generateArticle_(row) {
  const t = sheet_(CFG.TOPICS), seo = sheet_(CFG.SEO);
  const week = t.getRange(row, CFG.T.WEEK).getValue();
  const title = t.getRange(row, CFG.T.TITLE).getValue();
  const keyword = t.getRange(row, CFG.T.KEYWORD).getValue();
  const reader = t.getRange(row, CFG.T.READER).getValue();
  const target = t.getRange(row, CFG.T.TARGET).getValue();
  const meta = seo.getRange(row, 6).getValue();
  const links = linksForWeek_(week);

  return callModel_(
'Write a blog article for SurfZone Engineering, a structural engineering firm in Boston, Massachusetts.\n\n' +
'TITLE: ' + title + '\nPRIMARY KEYWORD: ' + keyword + '\nREADER: ' + reader + '\n' +
'TARGET LENGTH: ' + target + ' words\nMETA DESCRIPTION ALREADY WRITTEN: ' + meta + '\n\n' +
'INTERNAL LINKS — work each one in where the anchor text belongs naturally, ' +
'written as a Markdown link exactly like [anchor](path):\n' +
links.map(function (l) { return '  [' + l.anchor + '](' + l.path + ')'; }).join('\n') + '\n\n' +
'WRITING\n' +
'- Open on a specific situation the reader is actually in, never a dictionary definition.\n' +
'- Put the key claim in the first paragraph, in bold. AI answer engines cite the top of the page.\n' +
'- Phrase every H2 as a question the reader would type, and answer it directly underneath.\n' +
'- Include at least one detail only a practising structural engineer would know to mention.\n' +
'- Name real Massachusetts places, building types, and construction eras. Never write "your property".\n' +
'- Vary sentence length. Do not stack three-item lists in every paragraph.\n' +
'- Use the primary keyword three or four times, never forced.\n' +
'- The article MUST end with an FAQ section of four or five short questions and answers, ' +
'under a heading beginning "FAQ", then a closing next step with the phone number ' + PHONE() + '.\n\n' +
'FORMATTING — this is pasted into a website editor, so keep it plain\n' +
'- Headings, paragraphs, bullet lists, numbered lists and bold only.\n' +
'- NO ASCII diagrams, NO code blocks, NO tables, NO horizontal rules between sections.\n' +
'- NO LaTeX or maths notation. Write coefficients in words, not $C_s$.\n' +
'- Do not leave notes to yourself in the article. Every line is for the reader.\n' +
'- Do not invent links. Use only the internal links listed above.\n\n' +
'ACCURACY — read this carefully\n' +
'Some statements have to be checked by the engineer before they can be published. Mark\n' +
'those, and only those, by writing [VERIFY: what needs confirming] straight after the claim.\n' +
'Write the marker as plain text. Never wrap it in backticks or code formatting.\n\n' +
'MARK these:\n' +
'  · code requirements and the values in them — design loads, psf figures, thresholds\n' +
'  · prices, fees, turnaround times\n' +
'  · legal standards, statutes, named court cases, regulations\n' +
'  · inspection or recertification intervals presented as a requirement\n' +
'  · statistics, percentages, and material property values used in a calculation\n\n' +
'DO NOT mark these — they are ordinary writing, not claims:\n' +
'  · construction eras and decades in an illustrative example (a 1910 triple-decker)\n' +
'  · neighbourhood, town, and building-type names\n' +
'  · qualitative description (heavy, wet, dense, older)\n' +
'  · counts in your own lists (four warning signs)\n' +
'  · general physical mechanisms every engineer knows\n' +
'  · the firm phone number ' + PHONE() + ', which is verified\n\n' +
'NEVER invent a figure for SurfZone\'s own services — no fee range, no report turnaround, no\n' +
'response time, not even behind a marker. A stranger publishing a price list for someone\'s\n' +
'business reads badly however it is flagged. Write around it instead: "the fee depends on the\n' +
'size and complexity of the building, and is quoted before the visit".\n\n' +
'BUDGET: at most six markers in the whole article. If more than six statements would need\n' +
'one, that means the article leans too hard on figures you cannot stand behind. Cut those\n' +
'claims and write around them instead. A reader would rather have a clean, confident\n' +
'article than a page peppered with brackets.\n\n' +
'Return the finished article in Markdown. No preamble, no commentary.');
}


// ================================================================ quality gate

function qaMechanical_(week, text, target) {
  const issues = [];
  const t = String(text || '').trim();
  const phone = PHONE();

  if (!t) { issues.push({ severity: 'blocking', note: 'The draft is empty.' }); return issues; }

  const words = t.split(/\s+/).length;
  if (words < target * QA.MIN_WORD_RATIO) {
    issues.push({ severity: 'blocking',
      note: 'Only ' + words + ' words against a target of ' + target +
            '. The article is short or was cut off. Write it out in full.' });
  }

  QA.BANNED.forEach(function (p) {
    if (p[1].test(t)) issues.push({ severity: 'blocking', note: p[0] + ' found. Remove it.' });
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
      note: 'Links that were not on the list: ' + invented.join(', ') + '. Remove them.' });
  }

  if (t.indexOf(phone) === -1) {
    issues.push({ severity: 'blocking', note: 'The closing phone number ' + phone + ' is missing.' });
  }

  // Vague addressing is a style problem, not a publishing blocker, and it is fine
  // in a heading such as "Next Steps for Your Property".
  const vague = (t.split('\n')
    .filter(function (l) { return l.trim() && l.trim().charAt(0) !== '#'; })
    .join('\n')
    .match(/\byour property\b/gi) || []).length;
  if (vague > 1) {
    issues.push({ severity: 'advisory',
      note: '"your property" appears ' + vague + ' times in the body. Name the building type ' +
            'instead — a triple-decker, a fieldstone foundation, a mid-century Cape.' });
  }

  // A page full of brackets is unreadable and pushes the checking work onto the client.
  const markers = (t.match(/\[VERIFY:/g) || []).length;
  if (markers > 10) {
    issues.push({ severity: 'blocking',
      note: markers + ' [VERIFY: ...] markers. Keep at most six, on code values, prices, ' +
            'turnarounds, legal standards and statistics only. Cut the weaker claims rather ' +
            'than flagging them.' });
  } else if (markers > 6) {
    issues.push({ severity: 'advisory',
      note: markers + ' [VERIFY: ...] markers; six is the ceiling. Drop the ones on eras, ' +
            'place names and qualitative wording.' });
  }
  if (/`\[VERIFY:/.test(t) || /\[VERIFY:[^\]]*\]`/.test(t)) {
    issues.push({ severity: 'blocking',
      note: 'VERIFY markers are wrapped in backticks, which renders them as code. Write them as plain text.' });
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
      note: 'No FAQ section. Add one near the end under a heading beginning "FAQ", ' +
            'with four or five short questions and answers.' });
  }
  return issues;
}

function qaGate_(week, row, text) {
  const t = sheet_(CFG.TOPICS);
  const title = t.getRange(row, CFG.T.TITLE).getValue();
  const keyword = t.getRange(row, CFG.T.KEYWORD).getValue();
  const reader = t.getRange(row, CFG.T.READER).getValue();
  const target = Number(t.getRange(row, CFG.T.TARGET).getValue()) || 1200;

  let current = text, rounds = 0, verdict = null, issues = [];
  // A rewrite can come back worse. Keep whichever version scored highest.
  let best = { text: text, score: -1, issues: [] };

  while (rounds < QA.MAX_ROUNDS) {
    const mech = qaMechanical_(week, current, target);
    verdict = qaEditorial_(week, title, keyword, reader, current);
    issues = mech.concat(verdict.issues);

    const blocking = issues.filter(function (i) { return i.severity === 'blocking'; });
    const passed = blocking.length === 0 && verdict.score >= QA.PASS_SCORE;
    logQA_(week, rounds + 1, verdict.score, issues, verdict.strengths, passed);

    if (verdict.score > best.score) {
      best = { text: current, score: verdict.score, issues: issues };
    }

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

  // Hand back the strongest version we produced, not simply the last one.
  const keep = (best.score >= 0 && best.text !== current)
    ? best
    : { text: current, score: verdict ? verdict.score : 0, issues: issues };
  if (keep.text !== current) {
    log_(week, 'kept earlier version', 'round scored ' + keep.score + ', latest scored ' +
      (verdict ? verdict.score : 0));
  }

  const open = keep.issues.filter(function (i) { return i.severity === 'blocking'; });
  if (open.length) {
    log_(week, 'QA escalated', open.map(function (o) { return o.note; }).join(' | ').slice(0, 300));
  }
  return { text: keep.text, status: 'In review', score: keep.score,
           issues: keep.issues, rounds: rounds };
}

function reviewExistingDraft() {
  const ui = SpreadsheetApp.getUi();
  const week = ui.prompt('Quality check', 'Which week? e.g. Wk 4', ui.ButtonSet.OK_CANCEL)
                 .getResponseText().trim();
  if (!week) return;
  const row = topicRow_(week);
  if (row === -1) { ui.alert('No such week.'); return; }
  const draft = currentDraft_(week);
  if (!draft.text) { ui.alert('There is no draft for ' + week + ' yet.'); return; }
  try {
    const result = qaGate_(week, row, draft.text);
    writeDraft_(week, sheet_(CFG.TOPICS).getRange(row, CFG.T.TITLE).getValue(), result.text);
    sheet_(CFG.TOPICS).getRange(row, CFG.T.SCORE).setValue(result.score);
    setStatus_(week, result.status);
    ui.alert(week + ' scored ' + result.score + '/100 after ' + result.rounds +
             ' round(s).\n\nStatus: ' + result.status + '\n\nSee the QA Report tab.');
  } catch (e) {
    ui.alert('Quality check failed: ' + (e.message || e));
  }
}

// ================================================================ notes

function openNotesFor_(week) {
  const sh = cSheet_(CFG.C_NOTES);
  if (!sh || sh.getLastRow() < 6) return [];
  const rows = sh.getRange(6, 2, sh.getLastRow() - 5, 6).getValues();
  const out = [];
  rows.forEach(function (r, i) {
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
  if (draft.row === -1 || !draft.text) { log_(week, 'revision skipped', 'no draft'); return 0; }

  const row = topicRow_(week);
  const target = Number(sheet_(CFG.TOPICS).getRange(row, CFG.T.TARGET).getValue()) || 1200;
  const revised = qaImprove_(week, draft.title, target, draft.text,
    notes.map(function (n) {
      return { severity: 'blocking', note: n.comment + (n.by ? '  (from ' + n.by + ')' : '') };
    }));

  archiveVersion_(week, draft.text);
  writeDraft_(week, draft.title, revised);

  const nsh = cSheet_(CFG.C_NOTES);
  const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'd MMM HH:mm');
  notes.forEach(function (n) {
    nsh.getRange(n.row, CFG.N.STATUS).setValue('Done');
    nsh.getRange(n.row, CFG.N.RESOLUTION).setValue('Rewritten ' + stamp);
  });

  log_(week, 'revision applied', notes.length + ' note(s)');
  notify_(prop_('REVIEWER_EMAIL'),
    '[SurfZone] ' + week + ' — your changes are in',
    'The article has been rewritten with your ' + notes.length + ' note(s) and is ready ' +
    'for another look.\n\n' + client_().getUrl());
  return notes.length;
}

function applyNotesForSelectedWeek() {
  const ui = SpreadsheetApp.getUi();
  const week = ui.prompt('Apply notes', 'Which week? e.g. Wk 2', ui.ButtonSet.OK_CANCEL)
                 .getResponseText().trim();
  if (!week) return;
  try {
    const n = applyNotesFor_(week);
    if (n) setStatus_(week, 'Draft ready');
    ui.alert(n ? n + ' note(s) applied to ' + week + '.' : 'No open notes for ' + week + '.');
  } catch (e) { ui.alert('Failed: ' + (e.message || e)); }
}

// ================================================================ publish package

function assertNotTestOutput_(week) {
  const d = currentDraft_(week);
  if (d.text && d.text.indexOf('TEST OUTPUT') !== -1) {
    throw new Error(week + ' was drafted in test mode. Switch PROVIDER to claude and redraft.');
  }
}

function buildPublishPackage_(week) {
  const t = sheet_(CFG.TOPICS), seo = sheet_(CFG.SEO);
  const row = topicRow_(week);
  if (row === -1) throw new Error('Week not found: ' + week);
  assertNotTestOutput_(week);

  const title = t.getRange(row, CFG.T.TITLE).getValue();
  const body = currentDraft_(week).text;
  const site = SITE();

  const doc = DocumentApp.create('SurfZone — ' + week + ' — ready to publish');
  const d = doc.getBody();

  d.appendParagraph(title).setHeading(DocumentApp.ParagraphHeading.HEADING1);
  d.appendParagraph('Paste the article body into a new Squarespace blog post, then set the fields below.')
   .setItalic(true);

  d.appendParagraph('Post settings').setHeading(DocumentApp.ParagraphHeading.HEADING2);
  const tbl = d.appendTable([
    ['Field', 'Value'],
    ['SEO title', String(seo.getRange(row, 3).getValue())],
    ['Meta description', String(seo.getRange(row, 6).getValue())],
    ['URL slug', String(seo.getRange(row, 9).getValue())],
    ['Schema', String(seo.getRange(row, 10).getValue())],
    ['Author', BYLINE()]
  ]);
  tbl.getRow(0).editAsText().setBold(true);

  d.appendParagraph('Internal links to place').setHeading(DocumentApp.ParagraphHeading.HEADING2);
  linksForWeek_(week).forEach(function (l) {
    d.appendListItem('"' + l.anchor + '" → ' + site + l.path);
  });

  d.appendParagraph('Article body').setHeading(DocumentApp.ParagraphHeading.HEADING2);

  // Same renderer the draft uses, so headings, bold and links come out the same
  // way here as the client already saw them.
  String(body).split('\n').forEach(function (line) {
    const txt = line.trim();
    if (!txt) return;

    let para;
    if (txt.indexOf('#### ') === 0)      para = d.appendParagraph(txt.slice(5)).setHeading(DocumentApp.ParagraphHeading.HEADING4);
    else if (txt.indexOf('### ') === 0)  para = d.appendParagraph(txt.slice(4)).setHeading(DocumentApp.ParagraphHeading.HEADING3);
    else if (txt.indexOf('## ') === 0)   para = d.appendParagraph(txt.slice(3)).setHeading(DocumentApp.ParagraphHeading.HEADING2);
    else if (txt.indexOf('# ') === 0)    para = d.appendParagraph(txt.slice(2)).setHeading(DocumentApp.ParagraphHeading.HEADING1);
    else if (/^[-*]\s+/.test(txt))       para = d.appendListItem(txt.replace(/^[-*]\s+/, '')).setGlyphType(DocumentApp.GlyphType.BULLET);
    else if (/^\d+\.\s+/.test(txt))      para = d.appendListItem(txt.replace(/^\d+\.\s+/, '')).setGlyphType(DocumentApp.GlyphType.NUMBER);
    else                                 para = d.appendParagraph(txt);

    linkifyParagraph_(para, site);
    boldifyParagraph_(para);
  });

  doc.saveAndClose();

  // The client has to open this to publish, so give them access to it.
  try {
    DriveApp.getFileById(doc.getId())
      .setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (e) {
    log_(week, 'could not share publish package', String(e).slice(0, 150));
  }
  return doc.getUrl();
}

function buildPublishPackage() {
  const ui = SpreadsheetApp.getUi();
  const week = ui.prompt('Publish package', 'Which week? e.g. Wk 4', ui.ButtonSet.OK_CANCEL)
                 .getResponseText().trim();
  if (!week) return;
  try { ui.alert('Created:\n' + buildPublishPackage_(week)); }
  catch (e) { ui.alert(String(e.message || e)); }
}

// ================================================================ audit

function auditStructure_() {
  const findings = [];
  const t = sheet_(CFG.TOPICS), seo = sheet_(CFG.SEO);
  const slugs = {}, keywords = {};

  for (let r = CFG.FIRST_ROW; r <= CFG.LAST_ROW; r++) {
    const week = t.getRange(r, CFG.T.WEEK).getValue();
    if (!week) continue;
    const status = t.getRange(r, CFG.T.STATUS).getValue();
    const keyword = String(t.getRange(r, CFG.T.KEYWORD).getValue() || '').toLowerCase();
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
        note: 'Slug clashes with ' + slugs[slug] + '.' });
    } else if (slug) slugs[slug] = week;
    if (keyword && keywords[keyword]) {
      findings.push({ week: week, area: 'SEO', severity: 'blocking',
        note: 'Same primary keyword as ' + keywords[keyword] + '; the two posts will compete.' });
    } else if (keyword) keywords[keyword] = week;

    const draft = currentDraft_(week);
    const hasDraft = !!(draft.text && draft.text.trim());
    if (status === 'Brief only' && hasDraft) {
      findings.push({ week: week, area: 'Pipeline', severity: 'advisory',
        note: 'A draft exists but the status still says Brief only.' });
    }
    if (status !== 'Brief only' && !hasDraft) {
      findings.push({ week: week, area: 'Pipeline', severity: 'blocking',
        note: 'Status is "' + status + '" but there is no draft.' });
    }
    if (hasDraft && draft.text.indexOf('TEST OUTPUT') !== -1) {
      findings.push({ week: week, area: 'Pipeline', severity: 'advisory',
        note: 'Still holding test-mode output.' });
    }
    if (!linksForWeek_(week).length) {
      findings.push({ week: week, area: 'Links', severity: 'advisory',
        note: 'No internal links are mapped for this post.' });
    }
  }

  // client-side consistency
  try {
    const arts = cSheet_(CFG.C_ARTICLES);
    for (let r = CFG.FIRST_ROW; r <= CFG.LAST_ROW; r++) {
      const week = arts.getRange(r, CFG.A.WEEK).getValue();
      if (!week) continue;
      const cs = String(arts.getRange(r, CFG.A.STATUS).getValue() || '');
      const eng = String(arts.getRange(r, CFG.A.ENG).getValue() || '');
      if (cs === 'Published' && eng !== 'Yes') {
        findings.push({ week: week, area: 'Governance', severity: 'blocking',
          note: 'Marked Published on the client sheet without engineer sign-off.' });
      }
      const d = currentDraft_(week);
      if (eng === 'Yes' && d.text && /\[VERIFY:/.test(d.text)) {
        findings.push({ week: week, area: 'Governance', severity: 'blocking',
          note: 'Engineer signed off while [VERIFY: ...] markers are still unresolved.' });
      }
    }
  } catch (e) {
    findings.push({ week: '', area: 'Link', severity: 'blocking',
      note: 'Could not reach the client workbook: ' + String(e).slice(0, 120) });
  }

  return findings.concat(auditLinkTargets_());
}

function writeAudit_(findings) {
  let sh = sheet_(CFG.AUDIT_TAB);
  if (!sh) sh = ss_().insertSheet(CFG.AUDIT_TAB);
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
  const now = new Date(), order = { blocking: 0, advisory: 1 };
  findings.sort(function (a, b) {
    return (order[a.severity] - order[b.severity]) || (a.week > b.week ? 1 : -1);
  });
  findings.forEach(function (f) { sh.appendRow([now, f.week, f.area, f.severity, f.note]); });
  sh.getRange(2, 5, findings.length, 1).setWrap(true);
  sh.getRange(2, 4, findings.length, 1).setBackgrounds(findings.map(function (f) {
    return [f.severity === 'blocking' ? '#FBEDEB' : '#FFF4D6'];
  }));
}

function auditOnly() {
  const findings = auditStructure_();
  writeAudit_(findings);
  const blocking = findings.filter(function (f) { return f.severity === 'blocking'; }).length;
  log_('system', 'audit only', findings.length + ' finding(s)');
  SpreadsheetApp.getUi().alert(findings.length
    ? findings.length + ' finding(s), ' + blocking + ' blocking.\n\nSee the Site Audit tab.'
    : 'Nothing to flag. Every check passed.');
}

// ================================================================ full sweep

function improveEverything() {
  const ui = SpreadsheetApp.getUi();
  if (ui.alert('Review and improve everything',
      'Audits every post now — SEO fields, slugs, keyword overlap, status consistency, ' +
      'engineer sign-off, and whether every internal link target is live.\n\n' +
      'Then queues a deep quality review of every draft. Anything under ' +
      SWEEP.IMPROVE_BELOW + ' is rewritten.\n\nStart?',
      ui.ButtonSet.OK_CANCEL) !== ui.Button.OK) return;

  const findings = auditStructure_();
  writeAudit_(findings);
  const blocking = findings.filter(function (f) { return f.severity === 'blocking'; }).length;
  log_('system', 'full audit', findings.length + ' finding(s), ' + blocking + ' blocking');

  const t = sheet_(CFG.TOPICS), queue = [];
  for (let r = CFG.FIRST_ROW; r <= CFG.LAST_ROW; r++) {
    const week = t.getRange(r, CFG.T.WEEK).getValue();
    const status = t.getRange(r, CFG.T.STATUS).getValue();
    if (!week || status === 'Published') continue;
    const d = currentDraft_(week);
    if (d.text && d.text.trim()) queue.push(week);
  }
  PropertiesService.getScriptProperties().setProperty(SWEEP.QUEUE_KEY, JSON.stringify(queue));
  if (queue.length) scheduleSweep_(1);

  ui.alert('Audit finished.\n\n' + findings.length + ' finding(s) — ' + blocking +
    ' blocking — on the Site Audit tab.\n\n' +
    (queue.length ? queue.length + ' draft(s) queued for deep review. It runs in the ' +
                    'background; you will get an email when it finishes.'
                  : 'No drafts to review yet.'));
}

function scheduleSweep_(minutes) {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'processSweepQueue') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('processSweepQueue').timeBased().after(minutes * 60 * 1000).create();
}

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
    const row = topicRow_(week);
    if (row === -1) continue;
    try {
      const before = currentDraft_(week);
      if (!before.text) continue;
      const result = qaGate_(week, row, before.text);
      if (result.text !== before.text) {
        writeDraft_(week, before.title, result.text);
        sheet_(CFG.TOPICS).getRange(row, CFG.T.SCORE).setValue(result.score);
        const clientStatus = String(sheet_(CFG.TOPICS).getRange(row, CFG.T.STATUS).getValue() || '');
        if (clientStatus === 'Approved') {
          try {
            const nsh = cSheet_(CFG.C_NOTES);
            const r = Math.max(nsh.getLastRow() + 1, 6);
            nsh.getRange(r, CFG.N.WEEK).setValue(week);
            nsh.getRange(r, CFG.N.DATE).setValue(new Date());
            nsh.getRange(r, CFG.N.BY).setValue('Automatic review');
            nsh.getRange(r, CFG.N.COMMENT).setValue(
              'This article was already approved, but a later review changed the text. ' +
              'Please read it again before it goes live.').setWrap(true);
            nsh.getRange(r, CFG.N.STATUS).setValue('Done');
          } catch (e) {}
        }
        setStatus_(week, result.status);
      }
      log_(week, 'sweep review', 'score ' + result.score + '/100, ' +
        (result.text !== before.text ? 'rewritten' : 'left as it was'));
    } catch (err) {
      log_(week, 'sweep review failed', String(err).slice(0, 200));
    }
  }
  if (queue.length) scheduleSweep_(1); else finishSweep_();
}

function finishSweep_() {
  const props = PropertiesService.getScriptProperties();
  props.deleteProperty(SWEEP.QUEUE_KEY);
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'processSweepQueue') ScriptApp.deleteTrigger(t);
  });
  log_('system', 'full sweep finished');
  try {
    notify_(prop_('TEAM_EMAIL'), '[SurfZone] Full review finished',
      'Every draft has been checked and, where it helped, improved.\n\n' +
      'Site Audit tab: structural findings.\nQA Report tab: score and findings per draft.\n\n' +
      ss_().getUrl());
  } catch (e) {}
}

function cancelSweep() {
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty(SWEEP.QUEUE_KEY)) {
    SpreadsheetApp.getUi().alert('No sweep is running.'); return;
  }
  props.deleteProperty(SWEEP.QUEUE_KEY);
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'processSweepQueue') ScriptApp.deleteTrigger(t);
  });
  SpreadsheetApp.getUi().alert('Sweep cancelled. Anything already reviewed keeps its changes.');
}

// ================================================================ digest

function weeklyDigest() {
  const t = sheet_(CFG.TOPICS);
  const waiting = [], approved = [], blocked = [];
  let arts = null;
  try { arts = cSheet_(CFG.C_ARTICLES); } catch (e) {}

  for (let r = CFG.FIRST_ROW; r <= CFG.LAST_ROW; r++) {
    const week = t.getRange(r, CFG.T.WEEK).getValue();
    if (!week) continue;
    const title = t.getRange(r, CFG.T.TITLE).getValue();
    const status = t.getRange(r, CFG.T.STATUS).getValue();
    if (status === 'Draft ready') waiting.push(week + ' — ' + title);
    if (status === 'Approved') approved.push(week + ' — ' + title);   // approved, not yet live
    if (arts) {
      const cr = articleRow_(week);
      if (cr !== -1 && status === 'Draft ready' &&
          String(arts.getRange(cr, CFG.A.ENG).getValue()) !== 'Yes') blocked.push(week);
    }
  }
  if (!waiting.length && !approved.length) return;

  let msg = 'Hello,\n\nHere is where the blog stands this week.\n\n';
  if (waiting.length) msg += 'Waiting for you to read:\n  ' + waiting.join('\n  ') + '\n\n';
  if (approved.length) {
    msg += 'Approved and waiting to go on the site:\n  ' + approved.join('\n  ') + '\n' +
           '  (the publish document for each was emailed to you when it was approved)\n\n';
  }
  if (blocked.length) msg += 'Still needs the engineer to sign off: ' + blocked.join(', ') + '\n\n';
  try { msg += client_().getUrl(); } catch (e) {}

  notify_(prop_('REVIEWER_EMAIL'), '[SurfZone] Your weekly content summary', msg);
}

// ================================================================ diagnostics

function testDriveAccess() {
  const ui = SpreadsheetApp.getUi();
  try {
    const f = draftFolder_();
    ui.alert('Drive access works.\n\nDraft folder: ' + f.getName() + '\n' + f.getUrl());
    log_('system', 'Drive access verified', f.getUrl());
  } catch (e) {
    ui.alert('Drive access is NOT working.\n\n' + (e.message || e) +
             '\n\nRemove the app at myaccount.google.com/connections, then run ' +
             'installTriggers again and approve every permission.');
  }
}

function systemHealth() {
  const props = PropertiesService.getScriptProperties().getProperties();
  const parked = Object.keys(props).filter(function (k) { return k.indexOf('fail:') === 0; });
  let clientName = 'not connected';
  try { clientName = client_().getName(); } catch (e) { clientName = String(e.message || e).slice(0, 60); }

  SpreadsheetApp.getUi().alert(
    'Provider: ' + provider_() + (inTestMode_() ? '  (TEST MODE)' : '') + '\n' +
    'Model: ' + (inTestMode_() ? optProp_('GEMINI_MODEL', CFG.GEMINI_MODEL_DEFAULT)
                               : optProp_('CLAUDE_MODEL', CFG.CLAUDE_MODEL)) + '\n\n' +
    'Client workbook: ' + clientName + '\n' +
    (quotaBlocked_()
      ? 'PAUSED on quota until ' + Utilities.formatDate(new Date(quotaBlockedUntil_()),
          Session.getScriptTimeZone(), 'EEE d MMM HH:mm') + '\n'
      : '') +
    'Drafting queued: ' + (ScriptApp.getProjectTriggers().filter(function (t) {
      return t.getHandlerFunction() === 'continueDrafting'; }).length ? 'yes' : 'no') + '\n' +
    'Held drafts escalated: ' + (Object.keys(props).filter(function (k) {
      return k.indexOf('held:') === 0 && parseInt(props[k], 10) >= 3; }).length || 'none') + '\n' +
    'Parked items: ' + (parked.length
      ? parked.map(function (k) { return k.replace('fail:note:', ''); }).join(', ') : 'none'));
}

function clearTestDrafts() {
  const ui = SpreadsheetApp.getUi();
  if (ui.alert('Clear test drafts?',
      'Empties any draft generated in test mode and sets those weeks back to Brief only.',
      ui.ButtonSet.OK_CANCEL) !== ui.Button.OK) return;

  const t = sheet_(CFG.TOPICS);
  let n = 0;
  for (let r = CFG.FIRST_ROW; r <= CFG.LAST_ROW; r++) {
    const week = t.getRange(r, CFG.T.WEEK).getValue();
    if (!week) continue;
    const d = currentDraft_(week);
    if (!d.text || d.text.indexOf('TEST OUTPUT') === -1) continue;
    t.getRange(r, CFG.T.DOC).clearContent();
    t.getRange(r, CFG.T.SCORE).clearContent();
    setStatus_(week, 'Brief only');
    try {
      const cr = articleRow_(week);
      if (cr !== -1) cSheet_(CFG.C_ARTICLES).getRange(cr, CFG.A.LINK).clearContent();
    } catch (e) {}
    log_(week, 'test draft cleared');
    n++;
  }
  ui.alert(n + ' test draft(s) cleared.');
}

// ================================================================ setup

function installTriggers() {
  ScriptApp.getProjectTriggers().forEach(function (t) { ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('syncFromClient').timeBased().everyMinutes(5).create();
  ScriptApp.newTrigger('draftNextBatch').timeBased().onWeekDay(ScriptApp.WeekDay.THURSDAY).atHour(6).create();
  ScriptApp.newTrigger('weeklyDigest').timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(8).create();
  ScriptApp.newTrigger('retryHeldDrafts').timeBased().everyDays(1).atHour(7).create();
  ensureLogSheet_();
  log_('system', 'Triggers installed', 'provider: ' + provider_());
  SpreadsheetApp.getUi().alert(
    'Automation is live.\n\nProvider: ' + provider_() + (inTestMode_() ? '  (TEST MODE)' : '') +
    '\n\nDrafts: Thursdays 06:00\nClient sheet: checked every 5 minutes\nSummary: Mondays 08:00');
}

// ================================================================ drafting

/**
 * Apps Script stops any run at six minutes. One article now costs three or four
 * model calls, so a batch cannot be done in a single execution. This works to a
 * time budget, saves as it goes, and books itself back in if there is more left.
 */
const DRAFT = { BUDGET_MS: 4.5 * 60 * 1000, PER_RUN: 3 };

function draftBatch_() {
  const t = sheet_(CFG.TOPICS);
  const started = new Date().getTime();
  let done = 0, held = 0, produced = 0, remaining = 0, outOfQuota = false;

  for (let row = CFG.FIRST_ROW; row <= CFG.LAST_ROW; row++) {
    if (t.getRange(row, CFG.T.STATUS).getValue() !== 'Brief only') continue;

    if (outOfQuota || produced >= DRAFT.PER_RUN ||
        (new Date().getTime() - started) > DRAFT.BUDGET_MS) {
      remaining++;
      continue;
    }

    const week = t.getRange(row, CFG.T.WEEK).getValue();
    const title = t.getRange(row, CFG.T.TITLE).getValue();

    let first;
    try {
      first = generateArticle_(row);
    } catch (err) {
      if (String(err).indexOf('QUOTA_EXHAUSTED') !== -1) {
        outOfQuota = true;
        remaining++;
        continue;                         // leave this week untouched for the resume
      }
      log_(week, 'draft failed', String(err).slice(0, 250));
      produced++;
      continue;
    }

    try {
      writeDraft_(week, title, first);
      setStatus_(week, 'In review');
      log_(week, 'draft saved', first.split(/\s+/).length + ' words via ' + provider_());
    } catch (err) {
      log_(week, 'draft could not be saved', String(err.message || err).slice(0, 250));
      produced++; continue;
    }
    produced++;

    // Only review if there is room left in the budget; otherwise leave it for
    // the next run rather than losing the work to a timeout.
    if ((new Date().getTime() - started) > DRAFT.BUDGET_MS) {
      log_(week, 'quality check deferred', 'out of time this run');
      held++;
      continue;
    }

    try {
      const result = qaGate_(week, row, first);
      if (result.text !== first) writeDraft_(week, title, result.text);
      t.getRange(row, CFG.T.SCORE).setValue(result.score);
      setStatus_(week, result.status);
      log_(week, 'quality check', 'score ' + result.score + '/100 after ' +
        result.rounds + ' round(s) · ' + result.status);
      if (result.status === 'Draft ready') done++; else held++;
    } catch (err) {
      log_(week, 'quality check failed', String(err.message || err).slice(0, 250));
      held++;
    }
  }
  return { done: done, held: held, produced: produced,
           remaining: remaining, outOfQuota: outOfQuota };
}

function announceBatch_(r) {
  if (r.done) {
    notify_(prop_('REVIEWER_EMAIL'),
      '[SurfZone] ' + r.done + ' article(s) ready to read' + (inTestMode_() ? ' (TEST)' : ''),
      'Hello,\n\n' + r.done + ' new article(s) are ready for you.\n\n' +
      client_().getUrl() + '\n\n' +
      'Open the Articles tab, click "Open the article", and read it.\n\n' +
      '  · If something is wrong and you know the fix, type it straight into the document.\n' +
      '  · If you would rather we rewrote a part, add a row on the Notes tab and set it to Open.\n\n' +
      'When you are happy, set Engineer approved to Yes and Status to Approved.\n\n' +
      'Anything marked [VERIFY: ...] still needs the engineer to fill it in.');
  }
  if (r.held) {
    notify_(prop_('TEAM_EMAIL'), '[SurfZone] ' + r.held + ' draft(s) held back',
      r.held + ' draft(s) did not clear the quality check and were not announced to the ' +
      'client.\n\nSee the QA Report tab.\n\n' + ss_().getUrl());
  }
}

function scheduleDrafting_(minutes) {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'continueDrafting') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('continueDrafting').timeBased().after(minutes * 60 * 1000).create();
}

/** Menu action and Thursday trigger. */
function draftNextBatch() {
  if (quotaBlocked_()) {
    log_('system', 'run skipped', 'still paused on quota');
    return 0;
  }
  const r = draftBatch_();
  announceBatch_(r);

  if (r.outOfQuota) {
    blockOnQuota_();                      // books its own resume
  } else if (r.remaining) {
    clearQuotaBlock_();
    scheduleDrafting_(1);
    log_('system', 'drafting continues', r.remaining + ' week(s) still queued');
  } else if (!r.done && !r.held) {
    log_('system', 'draft batch ran', 'nothing was in Brief only status');
  }
  return r.done;
}

/** Picks up where the previous run ran out of time. */
function continueDrafting() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'continueDrafting') ScriptApp.deleteTrigger(t);
  });

  // Woken early, or the quota has not actually come back yet.
  if (quotaBlocked_()) {
    ScriptApp.newTrigger('continueDrafting').timeBased()
      .at(new Date(quotaBlockedUntil_())).create();
    return;
  }
  clearQuotaBlock_();

  const r = draftBatch_();
  announceBatch_(r);

  if (r.outOfQuota) {
    blockOnQuota_();
  } else if (r.remaining) {
    scheduleDrafting_(1);
  } else {
    log_('system', 'drafting finished', 'nothing left in Brief only status');
    try {
      notify_(prop_('TEAM_EMAIL'), '[SurfZone] Drafting finished',
        'Every queued article has been written and reviewed.\n\n' + ss_().getUrl());
    } catch (e) {}
  }
}

/** Stops an in-progress drafting run. */
function stopDrafting() {
  let n = 0;
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'continueDrafting') { ScriptApp.deleteTrigger(t); n++; }
  });
  SpreadsheetApp.getUi().alert(n ? 'Drafting stopped. Anything already written is kept.'
                                 : 'No drafting run is queued.');
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Pipeline engine')
    .addItem('\u2605 Review and improve everything', 'improveEverything')
    .addSeparator()
    .addItem('Draft next batch now', 'draftNextBatch')
    .addItem('Quality check a draft\u2026', 'reviewExistingDraft')
    .addItem('Retry held drafts now', 'retryHeldNow')
    .addItem('Apply client notes\u2026', 'applyNotesForSelectedWeek')
    .addItem('Sync with client sheet now', 'syncFromClient')
    .addItem('Build publish package\u2026', 'buildPublishPackage')
    .addItem('Send weekly summary now', 'weeklyDigest')
    .addSeparator()
    .addItem('Audit only (fast, no AI)', 'auditOnly')
    .addItem('Stop drafting', 'stopDrafting')
    .addItem('Cancel running review', 'cancelSweep')
    .addItem('System health', 'systemHealth')
    .addItem('Quota status', 'quotaStatus')
    .addItem('Check client link', 'checkClientLink')
    .addItem('Test Drive access', 'testDriveAccess')
    .addItem('Repair draft links', 'normaliseDraftLinks')
    .addItem('Clean up existing drafts', 'cleanExistingDrafts')
    .addItem('Retry parked items', 'retryParkedItems')
    .addItem('Reset held counters', 'resetHeldCounters')
    .addItem('Clear test drafts', 'clearTestDrafts')
    .addSeparator()
    .addItem('Install triggers', 'installTriggers')
    .addToUi();
}

// ================================================================ quota pause

/**
 * The free tier resets at midnight Pacific. Rather than failing the week, the
 * pipeline parks itself, works out when the quota comes back, and books a run
 * for just after that. Nobody has to remember to restart it.
 */
const QUOTA_KEY = 'quota:blockedUntil';

/** Next 00:15 Pacific, as epoch milliseconds. */
function nextQuotaReset_() {
  const now = new Date();
  // Pacific is UTC-8, or UTC-7 in summer. Work in UTC and let Date handle the rest.
  const pacificOffsetHours = isPacificDst_(now) ? 7 : 8;
  const reset = new Date(now.getTime());
  reset.setUTCHours(pacificOffsetHours, 15, 0, 0);      // 00:15 Pacific in UTC
  if (reset.getTime() <= now.getTime()) {
    reset.setTime(reset.getTime() + 24 * 60 * 60 * 1000);
  }
  return reset.getTime();
}

/** US DST: second Sunday in March to first Sunday in November. */
function isPacificDst_(d) {
  const y = d.getUTCFullYear();
  const march = new Date(Date.UTC(y, 2, 1));
  const secondSunMarch = 1 + ((7 - march.getUTCDay()) % 7) + 7;
  const nov = new Date(Date.UTC(y, 10, 1));
  const firstSunNov = 1 + ((7 - nov.getUTCDay()) % 7);
  const start = Date.UTC(y, 2, secondSunMarch, 10);      // 02:00 PT
  const end = Date.UTC(y, 10, firstSunNov, 9);
  const t = d.getTime();
  return t >= start && t < end;
}

function quotaBlockedUntil_() {
  const v = PropertiesService.getScriptProperties().getProperty(QUOTA_KEY);
  return v ? parseInt(v, 10) : 0;
}

function quotaBlocked_() {
  return new Date().getTime() < quotaBlockedUntil_();
}

function clearQuotaBlock_() {
  PropertiesService.getScriptProperties().deleteProperty(QUOTA_KEY);
}

/** Parks the pipeline and books the resume. Returns the reset time. */
function blockOnQuota_() {
  const until = nextQuotaReset_();
  PropertiesService.getScriptProperties().setProperty(QUOTA_KEY, String(until));

  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'continueDrafting') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('continueDrafting').timeBased().at(new Date(until)).create();

  const when = Utilities.formatDate(new Date(until), Session.getScriptTimeZone(),
    'EEEE d MMMM, HH:mm');
  log_('system', 'paused on quota', 'resuming ' + when);

  try {
    notify_(prop_('TEAM_EMAIL'), '[SurfZone] Paused until the free quota resets',
      'The free model quota is used up, so drafting has paused.\n\n' +
      'It will resume on its own at ' + when + ' and carry on from where it stopped.\n' +
      'Anything already written has been saved.\n\n' +
      'No action needed. To finish sooner, switch PROVIDER to claude.\n\n' + ss_().getUrl());
  } catch (e) {}

  return until;
}

/** Menu action: shows the pause state and lets you clear it by hand. */
function quotaStatus() {
  const ui = SpreadsheetApp.getUi();
  const until = quotaBlockedUntil_();
  if (!quotaBlocked_()) {
    ui.alert('Not paused. The pipeline is free to run.');
    return;
  }
  const when = Utilities.formatDate(new Date(until), Session.getScriptTimeZone(),
    'EEEE d MMMM, HH:mm');
  if (ui.alert('Paused on quota',
      'Drafting is paused until ' + when + ', when the free quota resets.\n\n' +
      'It will resume on its own. Clear the pause now and try anyway?',
      ui.ButtonSet.YES_NO) === ui.Button.YES) {
    clearQuotaBlock_();
    ui.alert('Pause cleared.');
  }
}

/**
 * Strips the test-mode banner from every draft already written, and converts
 * any leftover Markdown links into real links. Safe to run more than once.
 */
function cleanExistingDrafts() {
  const ui = SpreadsheetApp.getUi();
  if (ui.alert('Clean up existing drafts?',
      'Removes the test-mode banner and turns Markdown links into real links, ' +
      'in every draft that has one. Nothing else is touched.',
      ui.ButtonSet.OK_CANCEL) !== ui.Button.OK) return;

  const t = sheet_(CFG.TOPICS);
  const site = SITE();
  let banners = 0, links = 0, seen = 0;

  for (let r = CFG.FIRST_ROW; r <= CFG.LAST_ROW; r++) {
    const week = t.getRange(r, CFG.T.WEEK).getValue();
    const url = String(t.getRange(r, CFG.T.DOC).getValue() || '');
    if (!week || !url) continue;

    const m = url.match(/\/document\/d\/([a-zA-Z0-9_-]{20,})/) ||
              url.match(/[?&]id=([a-zA-Z0-9_-]{20,})/);
    if (!m) continue;

    let doc;
    try { doc = DocumentApp.openById(m[1]); }
    catch (e) { log_(week, 'cleanup skipped', String(e).slice(0, 120)); continue; }

    const body = doc.getBody();
    seen++;
    let touched = false;

    // The banner sits in its own paragraph near the top.
    for (let i = 0; i < Math.min(body.getNumChildren(), 4); i++) {
      const child = body.getChild(i);
      if (child.getType() !== DocumentApp.ElementType.PARAGRAPH) continue;
      if (child.asParagraph().getText().indexOf('TEST OUTPUT') === -1) continue;
      if (body.getNumChildren() > 1) { body.removeChild(child); }
      else { child.asParagraph().setText(''); }
      banners++; touched = true;
      break;
    }

    const paras = body.getParagraphs();
    for (let p = 0; p < paras.length; p++) {
      if (!/\[[^\]]+\]\([^)]+\)/.test(paras[p].getText())) continue;
      linkifyParagraph_(paras[p], site);
      links++; touched = true;
    }
    const items = body.getListItems();
    for (let q = 0; q < items.length; q++) {
      if (!/\[[^\]]+\]\([^)]+\)/.test(items[q].getText())) continue;
      linkifyParagraph_(items[q], site);
      links++; touched = true;
    }

    doc.saveAndClose();
    if (touched) log_(week, 'draft cleaned', 'banner and link pass');
  }

  log_('system', 'drafts cleaned',
    seen + ' doc(s), ' + banners + ' banner(s), ' + links + ' paragraph(s) linkified');
  ui.alert('Checked ' + seen + ' draft(s).\n\n' +
           banners + ' test banner(s) removed.\n' +
           links + ' paragraph(s) had Markdown links converted.');
}

// ================================================================ doc → markdown

/** Rebuilds the inline markup of one text element: links and bold. */
function textToMarkdown_(textEl, site) {
  const raw = textEl.getText();
  if (!raw) return '';

  let idx = [];
  try { idx = textEl.getTextAttributeIndices(); } catch (e) { idx = []; }
  if (!idx.length || idx[0] !== 0) idx = [0].concat(idx);

  let out = '';
  for (let i = 0; i < idx.length; i++) {
    const start = idx[i];
    const end = (i + 1 < idx.length) ? idx[i + 1] - 1 : raw.length - 1;
    if (end < start) continue;

    const chunk = raw.substring(start, end + 1);
    let url = null, bold = false;
    try { url = textEl.getLinkUrl(start); } catch (e) {}
    try { bold = textEl.isBold(start); } catch (e) {}

    if (url) {
      const path = (url.indexOf(site) === 0) ? url.substring(site.length) : url;
      out += '[' + chunk + '](' + path + ')';
    } else if (bold) {
      out += '**' + chunk + '**';
    } else {
      out += chunk;
    }
  }
  return out;
}

/** Turns a rendered Doc back into the Markdown it was built from. */
function docToMarkdown_(doc) {
  const site = SITE();
  const body = doc.getBody();
  const lines = [];
  const H = DocumentApp.ParagraphHeading;

  for (let i = 0; i < body.getNumChildren(); i++) {
    const child = body.getChild(i);
    const type = child.getType();

    if (type === DocumentApp.ElementType.PARAGRAPH) {
      const para = child.asParagraph();
      const md = textToMarkdown_(para.editAsText(), site);
      if (!md.trim()) { lines.push(''); continue; }

      const h = para.getHeading();
      let prefix = '';
      if (h === H.HEADING1) prefix = '# ';
      else if (h === H.HEADING2) prefix = '## ';
      else if (h === H.HEADING3) prefix = '### ';
      else if (h === H.HEADING4) prefix = '#### ';
      lines.push(prefix + md);

    } else if (type === DocumentApp.ElementType.LIST_ITEM) {
      const item = child.asListItem();
      const md = textToMarkdown_(item.editAsText(), site);
      if (md.trim()) lines.push('- ' + md);
    }
  }
  return lines.join('\n');
}

// ================================================================ retry held drafts

/**
 * An article the gate could not clear sits at "In review" and nothing picks it
 * up again — the weekly run only looks at "Brief only". This closes that gap:
 * once a day it retries whatever is held, up to a limit, and when it gives up
 * it says so plainly instead of leaving the week silently empty.
 */
const RETRY = {
  MAX: 3,                       // attempts per article before a person is asked
  BUDGET_MS: 4.5 * 60 * 1000
};

function heldAttempts_(week) {
  const v = PropertiesService.getScriptProperties().getProperty('held:' + week);
  return v ? parseInt(v, 10) : 0;
}
function bumpHeld_(week) {
  const n = heldAttempts_(week) + 1;
  PropertiesService.getScriptProperties().setProperty('held:' + week, String(n));
  return n;
}
function clearHeld_(week) {
  PropertiesService.getScriptProperties().deleteProperty('held:' + week);
}

/** Daily sweep over everything stuck at "In review". */
function retryHeldDrafts() {
  if (quotaBlocked_()) { log_('system', 'retry skipped', 'paused on quota'); return; }

  const t = sheet_(CFG.TOPICS);
  const started = new Date().getTime();
  const cleared = [], stuck = [];
  let outOfQuota = false;

  for (let r = CFG.FIRST_ROW; r <= CFG.LAST_ROW; r++) {
    if (t.getRange(r, CFG.T.STATUS).getValue() !== 'In review') continue;
    if (outOfQuota || (new Date().getTime() - started) > RETRY.BUDGET_MS) break;

    const week = t.getRange(r, CFG.T.WEEK).getValue();
    if (heldAttempts_(week) >= RETRY.MAX) continue;      // already escalated

    const draft = currentDraft_(week);
    if (!draft.text) continue;

    try {
      const result = qaGate_(week, r, draft.text);
      if (result.text !== draft.text) writeDraft_(week, draft.title, result.text);
      t.getRange(r, CFG.T.SCORE).setValue(result.score);
      setStatus_(week, result.status);

      if (result.status === 'Draft ready') {
        clearHeld_(week);
        cleared.push(week + ' — ' + draft.title + ' (' + result.score + ')');
        log_(week, 'retry cleared', 'score ' + result.score);
      } else {
        const n = bumpHeld_(week);
        log_(week, 'retry failed', 'attempt ' + n + ' of ' + RETRY.MAX);
        if (n >= RETRY.MAX) {
          stuck.push({
            week: week,
            title: draft.title,
            issues: result.issues.filter(function (i) { return i.severity === 'blocking'; })
          });
        }
      }
    } catch (err) {
      if (String(err).indexOf('QUOTA_EXHAUSTED') !== -1) { outOfQuota = true; break; }
      log_(week, 'retry error', String(err).slice(0, 200));
    }
  }

  if (outOfQuota) { blockOnQuota_(); return; }

  if (cleared.length) {
    notify_(prop_('REVIEWER_EMAIL'),
      '[SurfZone] ' + cleared.length + ' more article(s) ready to read',
      'Hello,\n\n' + cleared.length + ' more article(s) are ready for you.\n\n' +
      client_().getUrl() + '\n\nSame as before: read it, note anything you want changed, ' +
      'and approve when you are happy.');
    log_('system', 'retry sweep', cleared.length + ' cleared');
  }

  if (stuck.length) {
    let msg = 'These drafts have now failed ' + RETRY.MAX + ' automatic attempts and will ' +
      'not be retried again. They need a decision from you.\n\n';
    stuck.forEach(function (s) {
      msg += s.week + ' — ' + s.title + '\n';
      s.issues.forEach(function (i) { msg += '   · ' + i.note + '\n'; });
      msg += '\n';
    });
    msg += 'Either fix the draft by hand, or set that week back to "Brief only" on the ' +
           'Topics tab to have it written again from scratch.\n\n' + ss_().getUrl();
    notify_(prop_('TEAM_EMAIL'), '[SurfZone] ' + stuck.length + ' draft(s) need you', msg);
    log_('system', 'retry escalated', stuck.length + ' draft(s) handed to a person');
  }
}

/** Menu action: run the sweep now. */
function retryHeldNow() {
  retryHeldDrafts();
  SpreadsheetApp.getUi().alert(
    'Retry sweep finished.\n\nSee the Audit Log for what happened, and the QA Report ' +
    'for the findings on anything still held.');
}

/** Clears the attempt counters so everything held is tried again. */
function resetHeldCounters() {
  const props = PropertiesService.getScriptProperties();
  const all = props.getProperties();
  let n = 0;
  Object.keys(all).forEach(function (k) {
    if (k.indexOf('held:') === 0) { props.deleteProperty(k); n++; }
  });
  log_('system', 'held counters reset', n + ' week(s)');
  SpreadsheetApp.getUi().alert(n ? n + ' week(s) will be retried on the next sweep.'
                                : 'Nothing was escalated.');
}
