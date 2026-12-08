/**
 * Placement Tracker — Gmail watcher (Google Apps Script).
 *
 * Runs inside your college Google account every minute:
 *   1. Finds new inbox mails.
 *   2. Checks the mail body and any .xlsx / .csv attachment for your NeoID (shortlists).
 *   3. Asks Gemini or Claude to extract company details (stipend, PPO CTC, location, criteria, where to apply).
 *   4. Decides eligibility against your profile below.
 *   5. Commits docs/data.json to GitHub, which GitHub Pages serves to the website.
 *
 * Setup: see README.md. Script Properties: GITHUB_TOKEN plus GEMINI_API_KEY (free) or ANTHROPIC_API_KEY.
 */

// ---------- Your profile ----------
const PROFILE = {
  neoId: 'L2A6Y1V3',
  branch: 'CSE',
  degree: 'B.Tech',
  cgpa: 8.4,
  tenth: 93,
  twelfth: 72,
  currentArrears: 0,
  historyOfArrears: 0,
};

// ---------- Settings ----------
const REPO = 'vinitpatil519/placement';
const BRANCH = 'main';
const DATA_PATH = 'docs/data.json';
const DEFAULT_MODEL = 'claude-opus-5-5';
const DEFAULT_GEMINI_MODEL = 'gemini-flash-lite-latest'; // fast enough for Apps Script's 60 s fetch limit
const BACKFILL_DAYS = 30;          // first run looks this far back
const LIVE_WINDOW_DAYS = 2;        // later runs only look at recent mail
const MAX_LLM_MAILS_PER_RUN = 6;   // keeps each run well under the 6-minute limit
const MAX_RUN_MS = 4.5 * 60 * 1000;
const PROCESSED_KEY = 'PROCESSED_IDS';
const MAX_PROCESSED_IDS = 4000;

const PLACEMENT_WORDS = /placement|intern|hiring|recruit|shortlist|short-list|short listed|ctc|stipend|eligib|drive|ppo|neopat|offer|registration|register|apply|selected|interview|assessment|online test|\bOA\b|campus|company|job|role|package|lpa/i;
const SPREADSHEET_EXT = /\.(xlsx|xlsm|csv)$/i;

// ============================================================
// Entry points
// ============================================================

/** Run once by hand after setting Script Properties. Installs the 1-minute trigger. */
function setup() {
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('GITHUB_TOKEN')) throw new Error('Missing Script Property: GITHUB_TOKEN');
  if (!props.getProperty('GEMINI_API_KEY') && !props.getProperty('ANTHROPIC_API_KEY')) {
    throw new Error('Set GEMINI_API_KEY (free) or ANTHROPIC_API_KEY in Script Properties');
  }
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'checkInbox')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('checkInbox').timeBased().everyMinutes(1).create();
  readData_(); // fails fast if the GitHub token is wrong
  Logger.log('Trigger installed. Running first check now...');
  checkInbox();
}

/** Called by the trigger every minute. */
function checkInbox() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return; // previous run still busy
  try {
    run_();
  } finally {
    lock.releaseLock();
  }
}

/** Wipes processed-mail memory so the next run re-reads the last BACKFILL_DAYS. */
function resetAndRescan() {
  const props = PropertiesService.getScriptProperties();
  props.deleteProperty(PROCESSED_KEY);
  props.deleteProperty('BACKFILL_DONE');
}

// ============================================================
// Main loop
// ============================================================

function run_() {
  const started = Date.now();
  const props = PropertiesService.getScriptProperties();
  const processed = new Set(JSON.parse(props.getProperty(PROCESSED_KEY) || '[]'));
  const backfillDone = props.getProperty('BACKFILL_DONE') === '1';
  const days = backfillDone ? LIVE_WINDOW_DAYS : BACKFILL_DAYS;

  const threads = GmailApp.search('in:inbox newer_than:' + days + 'd', 0, backfillDone ? 50 : 300);
  const messages = [];
  GmailApp.getMessagesForThreads(threads).forEach(list => list.forEach(m => {
    if (!processed.has(m.getId())) messages.push(m);
  }));
  messages.sort((a, b) => a.getDate() - b.getDate()); // oldest first, so later mails update earlier ones

  let data = null, sha = null, changed = false, llmCalls = 0, pending = 0;

  for (const msg of messages) {
    if (Date.now() - started > MAX_RUN_MS) { pending++; continue; }
    const id = msg.getId();
    const subject = msg.getSubject() || '';
    const body = msg.getPlainBody() || '';
    const attachments = msg.getAttachments({ includeInlineImages: false });

    const shortlistHits = findNeoId_(body, attachments);
    const looksRelevant = shortlistHits.length > 0 || PLACEMENT_WORDS.test(subject + '\n' + body.slice(0, 4000)) ||
      attachments.some(a => SPREADSHEET_EXT.test(a.getName()));
    if (!looksRelevant) { processed.add(id); continue; }

    if (llmCalls >= MAX_LLM_MAILS_PER_RUN) { pending++; continue; }
    llmCalls++;

    let info;
    try {
      info = extractDetails_(msg, subject, body, attachments);
    } catch (e) {
      Logger.log('Claude extraction failed for "' + subject + '": ' + e);
      // Retry on the next runs, but give up after 3 failures so one bad mail cannot burn API credit forever.
      const failures = JSON.parse(props.getProperty('FAILURES') || '{}');
      failures[id] = (failures[id] || 0) + 1;
      const giveUp = failures[id] >= 3;
      if (giveUp) delete failures[id];
      props.setProperty('FAILURES', JSON.stringify(failures));
      if (!giveUp) continue;
      info = { kind: 'not_placement', companies: [] }; // still record a NeoID match, using the subject as name
    }

    if (!data) { const r = readData_(); data = r.data; sha = r.sha; }
    if (mergeMail_(data, msg, info, shortlistHits)) changed = true;
    processed.add(id);
  }

  if (changed) {
    data.updated_at = new Date().toISOString();
    writeData_(data, sha);
  }

  if (!backfillDone && pending === 0) props.setProperty('BACKFILL_DONE', '1');
  const ids = Array.from(processed);
  props.setProperty(PROCESSED_KEY, JSON.stringify(ids.slice(-MAX_PROCESSED_IDS)));
  Logger.log('Checked ' + messages.length + ' new mails, ' + llmCalls + ' sent to Claude, ' + pending + ' left for next run.');
}

// ============================================================
// NeoID search (mail body + spreadsheet attachments)
// ============================================================

function neoIdRegex_() {
  return new RegExp('(?<![A-Za-z0-9])' + PROFILE.neoId + '(?![A-Za-z0-9])', 'i');
}

/** Returns a list of human-readable places where the NeoID was found. */
function findNeoId_(body, attachments) {
  const hits = [];
  const re = neoIdRegex_();
  if (re.test(body)) hits.push('mail body');
  attachments.forEach(a => {
    const name = a.getName();
    try {
      if (/\.csv$/i.test(name)) {
        if (re.test(a.getDataAsString())) hits.push(name);
      } else if (/\.(xlsx|xlsm)$/i.test(name)) {
        const where = searchXlsx_(a.copyBlob(), re);
        if (where) hits.push(name + ' (' + where + ')');
      }
    } catch (e) {
      Logger.log('Could not read attachment ' + name + ': ' + e);
    }
  });
  return hits;
}

/**
 * An .xlsx file is a zip of XML files. Text cells live in xl/sharedStrings.xml
 * (referenced by index from each sheet) or inline in xl/worksheets/sheetN.xml.
 * Returns "Sheet name" of the first match, or null.
 */
function searchXlsx_(blob, re) {
  blob.setContentType('application/zip');
  const files = {};
  Utilities.unzip(blob).forEach(f => { files[f.getName()] = f.getDataAsString('UTF-8'); });
  return searchXlsxFiles_(files, re);
}

/** Pure function over the unzipped XML strings, so it can be unit-tested outside Apps Script. */
function searchXlsxFiles_(files, re) {
  const xmlText = s => s.replace(/<[^>]+>/g, '').replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>');
  const shared = [];
  const sst = files['xl/sharedStrings.xml'];
  if (sst) {
    const items = sst.match(/<si>[\s\S]*?<\/si>/g) || [];
    items.forEach(si => shared.push(xmlText((si.match(/<t[^>]*>[\s\S]*?<\/t>/g) || []).join(''))));
  }
  // Map sheet file -> visible sheet name.
  const names = {};
  const wb = files['xl/workbook.xml'] || '';
  const rels = files['xl/_rels/workbook.xml.rels'] || '';
  const relTarget = {};
  (rels.match(/<Relationship\b[^>]*>/g) || []).forEach(r => {
    const id = (r.match(/\bId="([^"]+)"/) || [])[1];
    const target = (r.match(/\bTarget="([^"]+)"/) || [])[1];
    if (id && target) relTarget[id] = target.replace(/^\/?(xl\/)?/, 'xl/');
  });
  (wb.match(/<sheet\b[^>]*>/g) || []).forEach(s => {
    const name = (s.match(/\bname="([^"]+)"/) || [])[1];
    const rid = (s.match(/\br:id="([^"]+)"/) || [])[1];
    if (rid && relTarget[rid]) names[relTarget[rid]] = name;
  });

  const sheetFiles = Object.keys(files).filter(n => /^xl\/worksheets\/[^/]+\.xml$/.test(n)).sort();
  for (const path of sheetFiles) {
    const cells = files[path].match(/<c\b[^>]*>[\s\S]*?<\/c>/g) || [];
    for (const c of cells) {
      const type = (c.match(/^<c\b[^>]*\bt="([^"]+)"/) || [])[1] || '';
      let value = '';
      if (type === 's') {
        const v = (c.match(/<v>(\d+)<\/v>/) || [])[1];
        value = v !== undefined ? (shared[Number(v)] || '') : '';
      } else if (type === 'inlineStr') {
        value = xmlText((c.match(/<t[^>]*>[\s\S]*?<\/t>/g) || []).join(''));
      } else {
        value = xmlText((c.match(/<v>([\s\S]*?)<\/v>/) || [])[1] || '');
      }
      if (re.test(value)) {
        const ref = (c.match(/\br="([^"]+)"/) || [])[1] || '';
        return (names[path] || path.split('/').pop()) + (ref ? ' cell ' + ref : '');
      }
    }
  }
  // Fallback for unusual generators (namespace-prefixed tags etc.): plain text search over every XML part.
  for (const name of Object.keys(files)) {
    if (/\.xml$/.test(name) && re.test(files[name].replace(/<[^>]+>/g, ' '))) return 'found in ' + name.split('/').pop();
  }
  return null;
}

// ============================================================
// Claude extraction
// ============================================================

const NUM_OR_NULL = { type: ['number', 'null'] };
const STR_OR_NULL = { type: ['string', 'null'] };

const EXTRACTION_SCHEMA = {
  type: 'object',
  additionalProperties: false,
  required: ['kind', 'companies'],
  properties: {
    kind: {
      type: 'string',
      enum: ['new_opportunity', 'shortlist', 'update', 'not_placement'],
      description: 'new_opportunity = a company opening registrations; shortlist = list of students selected/shortlisted for a round; update = deadline change, schedule, venue, result etc. for a known company; not_placement = anything else.',
    },
    companies: {
      type: 'array',
      items: {
        type: 'object',
        additionalProperties: false,
        required: ['company', 'role', 'stipend', 'ppo_ctc', 'location', 'apply_via', 'apply_link', 'deadline',
          'min_cgpa', 'min_10th', 'min_12th', 'arrears_allowed', 'branches', 'other_criteria', 'round'],
        properties: {
          company: { type: 'string' },
          role: STR_OR_NULL,
          stipend: Object.assign({ description: 'As written, e.g. "INR 50,000/month"' }, STR_OR_NULL),
          ppo_ctc: Object.assign({ description: 'Full-time / PPO CTC as written, e.g. "12 LPA"' }, STR_OR_NULL),
          location: STR_OR_NULL,
          apply_via: { type: 'string', enum: ['NeoPAT only', 'Company careers page only', 'NeoPAT + company careers page', 'Other / see mail', 'Not mentioned'] },
          apply_link: Object.assign({ description: 'Company career page or form URL if given' }, STR_OR_NULL),
          deadline: Object.assign({ description: 'Registration deadline as written, with date and time' }, STR_OR_NULL),
          min_cgpa: Object.assign({ description: 'Minimum CGPA on a 10-point scale' }, NUM_OR_NULL),
          min_10th: Object.assign({ description: 'Minimum 10th percentage. If given as CGPA, multiply by 9.5' }, NUM_OR_NULL),
          min_12th: Object.assign({ description: 'Minimum 12th / diploma percentage' }, NUM_OR_NULL),
          arrears_allowed: Object.assign({ description: 'Max standing arrears allowed (0 = none allowed); null if not mentioned' }, NUM_OR_NULL),
          branches: { type: 'array', items: { type: 'string' }, description: 'Eligible branches/programmes exactly as listed; empty if not mentioned' },
          other_criteria: Object.assign({ description: 'Any other condition (batch, gender, gap years, history of arrears, etc.)' }, STR_OR_NULL),
          round: Object.assign({ description: 'For shortlists/updates: the round or stage, e.g. "Online test", "Technical interview"' }, STR_OR_NULL),
        },
      },
    },
  },
};

const SYSTEM_PROMPT =
  'You read placement / internship emails sent to a VIT (Vellore Institute of Technology) B.Tech student ' +
  'and extract structured facts. Use only information present in the email and its attachments; use null when a ' +
  'value is not stated. Never guess numbers. Keep money values as written (currency and unit). ' +
  'If one mail covers several companies, return one entry per company. For "not_placement" mails return an empty companies list.';

/** Uses Gemini (free tier) when GEMINI_API_KEY is set, otherwise Claude. */
function extractDetails_(msg, subject, body, attachments) {
  if (PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY')) {
    return extractWithGemini_(msg, subject, body, attachments);
  }
  return extractWithClaude_(msg, subject, body, attachments);
}

function mailText_(msg, subject, body, attachments) {
  const MAX_BODY = 60000;
  const attachmentNames = attachments.map(a => a.getName()).join(', ') || 'none';
  return 'From: ' + msg.getFrom() + '\nDate: ' + msg.getDate() + '\nSubject: ' + subject +
    '\nAttachments: ' + attachmentNames +
    (body.length > MAX_BODY ? '\n(Note: body was longer than ' + MAX_BODY + ' characters and is cut off.)' : '') +
    '\n\n' + body.slice(0, MAX_BODY);
}

function pdfAttachments_(attachments) {
  return attachments.filter(a => a.getContentType() === 'application/pdf' && a.getSize() < 8 * 1024 * 1024).slice(0, 3);
}

function extractWithGemini_(msg, subject, body, attachments) {
  const props = PropertiesService.getScriptProperties();
  const key = props.getProperty('GEMINI_API_KEY');
  const model = props.getProperty('GEMINI_MODEL') || DEFAULT_GEMINI_MODEL;

  const parts = pdfAttachments_(attachments).map(a => ({
    inlineData: { mimeType: 'application/pdf', data: Utilities.base64Encode(a.getBytes()) },
  }));
  parts.push({
    text: 'Return only JSON that matches this JSON Schema (every listed property must be present; use null when unknown):\n' +
      JSON.stringify(EXTRACTION_SCHEMA) + '\n\n--- EMAIL ---\n' + mailText_(msg, subject, body, attachments),
  });

  const res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + model + ':generateContent', {
    method: 'post',
    contentType: 'application/json',
    muteHttpExceptions: true,
    headers: { 'x-goog-api-key': key },
    payload: JSON.stringify({
      systemInstruction: { parts: [{ text: SYSTEM_PROMPT }] },
      contents: [{ role: 'user', parts: parts }],
      generationConfig: { responseMimeType: 'application/json', temperature: 0 },
    }),
  });
  const code = res.getResponseCode();
  if (code !== 200) throw new Error('Gemini API HTTP ' + code + ': ' + res.getContentText().slice(0, 500));
  const json = JSON.parse(res.getContentText());
  const cand = (json.candidates || [])[0];
  if (!cand || !cand.content) throw new Error('Gemini returned no answer: ' + res.getContentText().slice(0, 300));
  const text = cand.content.parts.map(p => p.text || '').join('');
  return cleanExtraction_(JSON.parse(text));
}

/** Gemini output is not schema-enforced, so fill in missing fields and fix types. */
function cleanExtraction_(raw) {
  const kinds = ['new_opportunity', 'shortlist', 'update', 'not_placement'];
  const num = v => (v === null || v === undefined || v === '' || isNaN(Number(v))) ? null : Number(v);
  const str = v => (v === null || v === undefined || v === '') ? null : String(v);
  const out = { kind: kinds.indexOf(raw && raw.kind) >= 0 ? raw.kind : 'not_placement', companies: [] };
  ((raw && raw.companies) || []).forEach(c => {
    if (!c || !c.company) return;
    out.companies.push({
      company: String(c.company), role: str(c.role), stipend: str(c.stipend), ppo_ctc: str(c.ppo_ctc),
      location: str(c.location), apply_via: str(c.apply_via) || 'Not mentioned', apply_link: str(c.apply_link),
      deadline: str(c.deadline), min_cgpa: num(c.min_cgpa), min_10th: num(c.min_10th), min_12th: num(c.min_12th),
      arrears_allowed: num(c.arrears_allowed), branches: Array.isArray(c.branches) ? c.branches.map(String) : [],
      other_criteria: str(c.other_criteria), round: str(c.round),
    });
  });
  return out;
}

function extractWithClaude_(msg, subject, body, attachments) {
  const key = PropertiesService.getScriptProperties().getProperty('ANTHROPIC_API_KEY');
  const model = PropertiesService.getScriptProperties().getProperty('MODEL') || DEFAULT_MODEL;

  const content = [];
  // PDFs (JDs / eligibility notices) are sent as documents so criteria inside them are read too.
  attachments.filter(a => a.getContentType() === 'application/pdf' && a.getSize() < 8 * 1024 * 1024)
    .slice(0, 3)
    .forEach(a => content.push({
      type: 'document',
      source: { type: 'base64', media_type: 'application/pdf', data: Utilities.base64Encode(a.getBytes()) },
    }));

  const MAX_BODY = 60000;
  const attachmentNames = attachments.map(a => a.getName()).join(', ') || 'none';
  content.push({
    type: 'text',
    text: 'From: ' + msg.getFrom() + '\nDate: ' + msg.getDate() + '\nSubject: ' + subject +
      '\nAttachments: ' + attachmentNames +
      (body.length > MAX_BODY ? '\n(Note: body was longer than ' + MAX_BODY + ' characters and is cut off.)' : '') +
      '\n\n' + body.slice(0, MAX_BODY),
  });

  const res = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
    method: 'post',
    contentType: 'application/json',
    muteHttpExceptions: true,
    headers: {
      'x-api-key': key,
      'anthropic-version': '2026-10-21',
      'anthropic-beta': 'server-side-fallback-2026-07-01',
    },
    payload: JSON.stringify({
      model: model,
      max_tokens: 16000,
      fallbacks: 'default',
      system: SYSTEM_PROMPT,
      output_config: { effort: 'low', format: { type: 'json_schema', schema: EXTRACTION_SCHEMA } },
      messages: [{ role: 'user', content: content }],
    }),
  });

  const code = res.getResponseCode();
  if (code !== 200) throw new Error('Claude API HTTP ' + code + ': ' + res.getContentText().slice(0, 500));
  const json = JSON.parse(res.getContentText());
  if (json.stop_reason === 'refusal') throw new Error('Claude declined this mail');
  if (json.stop_reason === 'max_tokens') throw new Error('Claude output was cut off (max_tokens)');
  const text = (json.content || []).filter(b => b.type === 'text').map(b => b.text).join('');
  return JSON.parse(text);
}

// ============================================================
// Eligibility
// ============================================================

/**
 * Returns { status: 'yes' | 'no' | 'check', reasons: [...] }.
 * 'check' = criteria not stated or not machine-checkable, so read the mail.
 */
function checkEligibility_(c) {
  const fails = [], unknown = [];
  if (c.min_cgpa != null && PROFILE.cgpa < c.min_cgpa) fails.push('CGPA ' + PROFILE.cgpa + ' < ' + c.min_cgpa);
  if (c.min_10th != null && PROFILE.tenth < c.min_10th) fails.push('10th ' + PROFILE.tenth + '% < ' + c.min_10th + '%');
  if (c.min_12th != null && PROFILE.twelfth < c.min_12th) fails.push('12th ' + PROFILE.twelfth + '% < ' + c.min_12th + '%');
  if (c.arrears_allowed != null && PROFILE.currentArrears > c.arrears_allowed) fails.push('Arrears not allowed');

  const branches = c.branches || [];
  if (branches.length) {
    const ok = branches.some(b => /\bCSE\b|computer science|\bCS\b|all (branches|b\.?tech|programmes|programs)|scope|circuit/i.test(b));
    if (!ok) fails.push('Branch not listed (' + branches.join(', ') + ')');
  }

  if (c.min_cgpa == null && c.min_10th == null && c.min_12th == null && !branches.length) unknown.push('No criteria found in mail');
  if (c.other_criteria) unknown.push(c.other_criteria);

  if (fails.length) return { status: 'no', reasons: fails.concat(unknown) };
  if (c.min_cgpa == null && c.min_10th == null && c.min_12th == null && !branches.length) return { status: 'check', reasons: unknown };
  return { status: 'yes', reasons: unknown };
}

// ============================================================
// Merging into data.json
// ============================================================

function normalize_(s) {
  return (s || '').toLowerCase()
    .replace(/\b(private|pvt|limited|ltd|inc|llp|technologies|technology|solutions|india|corporation|corp)\b\.?/g, '')
    .replace(/[^a-z0-9]/g, '');
}

function mergeMail_(data, msg, info, shortlistHits) {
  let changed = false;
  const mailLink = 'https://mail.google.com/mail/#all/' + msg.getThread().getId();
  const received = msg.getDate().toISOString();
  const companies = info.companies || [];

  if (info.kind === 'new_opportunity' || info.kind === 'update') {
    companies.forEach(c => {
      const key = normalize_(c.company) + '|' + normalize_(c.role);
      let row = data.opportunities.find(o => o.key === key) ||
        data.opportunities.find(o => normalize_(o.company) === normalize_(c.company) && (!c.role || !o.role));
      if (!row) {
        if (info.kind === 'update') return; // updates for companies we never saw are skipped
        row = { key: key, first_seen: received };
        data.opportunities.push(row);
      }
      // Newer non-null values overwrite older ones (deadline extensions etc.).
      ['company', 'role', 'stipend', 'ppo_ctc', 'location', 'apply_link', 'deadline', 'min_cgpa', 'min_10th',
        'min_12th', 'arrears_allowed', 'other_criteria'].forEach(f => { if (c[f] != null && c[f] !== '') row[f] = c[f]; });
      if (c.apply_via && c.apply_via !== 'Not mentioned') row.apply_via = c.apply_via;
      if (c.branches && c.branches.length) row.branches = c.branches;
      const elig = checkEligibility_(row);
      row.eligible = elig.status;
      row.reasons = elig.reasons;
      row.updated = received;
      row.mail_link = mailLink;
      changed = true;
    });
  }

  if (shortlistHits.length) {
    const names = companies.length ? companies.map(c => c.company) : [msg.getSubject() || 'Unknown company'];
    names.forEach((name, i) => {
      const round = companies[i] ? companies[i].round : null;
      const exists = data.shortlists.some(s => s.mail_link === mailLink && normalize_(s.company) === normalize_(name));
      if (exists) return;
      data.shortlists.push({
        company: name,
        round: round,
        found_in: shortlistHits.join(', '),
        subject: msg.getSubject(),
        received: received,
        mail_link: mailLink,
      });
      data.opportunities.filter(o => normalize_(o.company) === normalize_(name))
        .forEach(o => { o.shortlisted = round || 'Yes'; });
      changed = true;
    });
  }
  return changed;
}

// ============================================================
// GitHub storage
// ============================================================

function githubRequest_(method, payload) {
  const token = PropertiesService.getScriptProperties().getProperty('GITHUB_TOKEN');
  const url = 'https://api.github.com/repos/' + REPO + '/contents/' + DATA_PATH + (method === 'get' ? '?ref=' + BRANCH : '');
  const options = {
    method: method,
    muteHttpExceptions: true,
    headers: { Authorization: 'Bearer ' + token, Accept: 'application/vnd.github+json', 'X-GitHub-Api-Version': '2022-11-28' },
  };
  if (payload) { options.contentType = 'application/json'; options.payload = JSON.stringify(payload); }
  return UrlFetchApp.fetch(url, options);
}

function readData_() {
  const res = githubRequest_('get');
  if (res.getResponseCode() === 404) return { data: { updated_at: null, opportunities: [], shortlists: [] }, sha: null };
  if (res.getResponseCode() !== 200) throw new Error('GitHub read failed ' + res.getResponseCode() + ': ' + res.getContentText().slice(0, 300));
  const file = JSON.parse(res.getContentText());
  const text = Utilities.newBlob(Utilities.base64Decode(file.content.replace(/\n/g, ''))).getDataAsString('UTF-8');
  const data = JSON.parse(text);
  data.opportunities = data.opportunities || [];
  data.shortlists = data.shortlists || [];
  return { data: data, sha: file.sha };
}

function writeData_(data, sha) {
  const content = Utilities.base64Encode(JSON.stringify(data, null, 1), Utilities.Charset.UTF_8);
  const payload = { message: 'Update placement data', content: content, branch: BRANCH };
  if (sha) payload.sha = sha;
  const res = githubRequest_('put', payload);
  if (res.getResponseCode() === 409 || res.getResponseCode() === 422) {
    payload.sha = readData_().sha; // file changed underneath us; retry once on the latest version
    const retry = githubRequest_('put', payload);
    if (retry.getResponseCode() >= 300) throw new Error('GitHub write failed ' + retry.getResponseCode() + ': ' + retry.getContentText().slice(0, 300));
    return;
  }
  if (res.getResponseCode() >= 300) throw new Error('GitHub write failed ' + res.getResponseCode() + ': ' + res.getContentText().slice(0, 300));
}
