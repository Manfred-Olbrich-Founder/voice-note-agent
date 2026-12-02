/**
 * Thought & Task Agent — v1
 * Telegram (text or voice) → Claude → notes in Google Docs + tasks in ClickUp,
 * plus a chat you can ask "what's happening?" at any time.
 *
 * Script Properties (Project Settings → Script Properties):
 *   TELEGRAM_TOKEN           from @BotFather
 *   TELEGRAM_CHAT_ID         your chat ID (the bot tells you on your first message)
 *   ANTHROPIC_API_KEY        from console.anthropic.com (Claude files your messages and answers questions)
 *   CLAUDE_MODEL             optional; defaults to DEFAULT_CLAUDE_MODEL below
 *   GEMINI_API_KEY           from Google AI Studio (only used to transcribe voice notes)
 *   GEMINI_MODEL             optional; defaults to DEFAULT_MODEL below
 *   CLICKUP_TOKEN            ClickUp personal API token (starts pk_)
 *   CLICKUP_TEAM_ID          workspace ID (set automatically by listClickUpLocations if you have one workspace)
 *   CLICKUP_DEFAULT_LIST_ID  list for tasks whose project has no list of its own (e.g. "Inbox")
 *   DRIVE_FOLDER_ID          Drive folder for the notes docs and the index sheet
 *   WEBAPP_URL               web app URL after deploying
 *   SHEET_ID, WEBHOOK_SECRET set automatically by setup()
 */

const TZ = 'Europe/London';
const DEFAULT_MODEL = 'gemini-2.5-flash';   // Gemini only transcribes voice notes (Claude can't take audio)
// Claude files every message and writes the chat answers. CLAUDE_MODEL (Script Property) overrides the default.
const DEFAULT_CLAUDE_MODEL = 'claude-opus-5-5';
const CLAUDE_EFFORT = 'medium';      // 'low' | 'medium' | 'high' — higher = more careful thinking, but slower
const CLAUDE_MAX_TOKENS = 16000;
const PROPS = PropertiesService.getScriptProperties();
const PRIORITY = { urgent: 1, high: 2, normal: 3, low: 4 };

const HELP_TEXT =
  'Send me a text or a voice note.\n\n' +
  '• Thoughts and ideas → saved to your project notes in Google Drive\n' +
  '• Tasks → added to ClickUp, with start and due dates if you mention them\n' +
  '• Questions ("what\'s due this week?", "where am I with the album?") → I answer from your tasks and notes\n\n' +
  'Commands: /projects lists your projects. Edit them in the Projects tab of the "Agent – Index" sheet.';

// ───────────────────────── One-off setup functions (run from the editor) ─────────────────────────

/** Creates the index sheet (Projects, Notes, Chat) in your Drive folder and a webhook secret. */
function setup() {
  const folder = DriveApp.getFolderById(prop_('DRIVE_FOLDER_ID'));
  let ss;
  const existing = PROPS.getProperty('SHEET_ID');
  if (existing) {
    ss = SpreadsheetApp.openById(existing);
  } else {
    ss = SpreadsheetApp.create('Agent – Index');
    DriveApp.getFileById(ss.getId()).moveTo(folder);
    PROPS.setProperty('SHEET_ID', ss.getId());
  }
  ensureSheet_(ss, 'Projects', ['Project', 'Description', 'ClickUp List ID', 'Notes Doc / Folder ID', 'Active', 'One doc per note'], [
    ['General', 'Anything that does not clearly belong to another project', '', '', true, false],
    ['Family album', 'Photo and messages album for a family birthday', '', '', true, false],
    ['Tutoring', 'Lessons, students, parents and admin', '', '', true, false],
    ['Agents build', 'Building my AI agents and automations', '', '', true, false],
    ['Recipes', 'Recipes and cooking notes', '', '', true, true]
  ]);
  ensureSheet_(ss, 'Notes', ['Timestamp', 'Project', 'Summary', 'Text', 'Doc'], []);
  ensureSheet_(ss, 'Chat', ['Timestamp', 'Role', 'Text'], []);
  const def = ss.getSheetByName('Sheet1');
  if (def && ss.getSheets().length > 1) ss.deleteSheet(def);
  if (!PROPS.getProperty('WEBHOOK_SECRET')) {
    PROPS.setProperty('WEBHOOK_SECRET', Utilities.getUuid().replace(/-/g, ''));
  }
  console.log('Index sheet ready: ' + ss.getUrl());
}

/** Logs your ClickUp workspaces, spaces, folders and lists with their IDs. */
function listClickUpLocations() {
  const teams = clickup_('get', '/team').teams || [];
  if (teams.length === 1) PROPS.setProperty('CLICKUP_TEAM_ID', String(teams[0].id));
  teams.forEach(function (t) {
    console.log('WORKSPACE ' + t.name + '   id=' + t.id);
    (clickup_('get', '/team/' + t.id + '/space?archived=false').spaces || []).forEach(function (s) {
      console.log('  SPACE ' + s.name);
      (clickup_('get', '/space/' + s.id + '/list?archived=false').lists || []).forEach(function (l) {
        console.log('    LIST ' + l.name + '   id=' + l.id);
      });
      (clickup_('get', '/space/' + s.id + '/folder?archived=false').folders || []).forEach(function (f) {
        console.log('    FOLDER ' + f.name);
        (f.lists || []).forEach(function (l) {
          console.log('      LIST ' + l.name + '   id=' + l.id);
        });
      });
    });
  });
}

/** Points your Telegram bot at the deployed web app. Run after every NEW deployment URL. */
function setWebhook() {
  const url = prop_('WEBAPP_URL') + '?secret=' + prop_('WEBHOOK_SECRET');
  console.log(JSON.stringify(tg_('setWebhook', { url: url, drop_pending_updates: true, allowed_updates: ['message'] })));
}

function webhookInfo() {
  console.log(JSON.stringify(tg_('getWebhookInfo', {})));
}

/** Checks your Claude API key and model. */
function testClaude() {
  Logger.log(callClaude_('Reply with JSON {"ok":"yes"}', 'ping', { type: 'OBJECT', properties: { ok: { type: 'STRING' } }, required: ['ok'] }));
}

/** Test without Telegram: edit the text, run it, and the reply arrives in your Telegram chat. */
function testMessage() {
  handleMessage_({
    chat: { id: prop_('TELEGRAM_CHAT_ID') },
    text: "Family album: send the invitations by Friday, and remind everyone on 14 November. Idea: open with the wedding photo."
  });
}

// ───────────────────────── Telegram entry points ─────────────────────────

function doPost(e) {
  try {
    if (!e || !e.parameter || e.parameter.secret !== PROPS.getProperty('WEBHOOK_SECRET')) return ok_();
    const update = JSON.parse(e.postData.contents);
    if (isDuplicate_(update.update_id)) return ok_();
    if (update.message) handleMessage_(update.message);
  } catch (err) {
    console.error(err && err.stack ? err.stack : err);
  }
  return ok_();
}

/** Fallback only: if the webhook misbehaves, run deleteWebhook and put this on a 1-minute trigger. */
function pollTelegram() {
  const offset = Number(PROPS.getProperty('TG_OFFSET') || 0);
  const res = tg_('getUpdates', { offset: offset, timeout: 0, allowed_updates: ['message'] });
  (res.result || []).forEach(function (u) {
    PROPS.setProperty('TG_OFFSET', String(u.update_id + 1));
    if (!isDuplicate_(u.update_id) && u.message) handleMessage_(u.message);
  });
}

function deleteWebhook() {
  console.log(JSON.stringify(tg_('deleteWebhook', {})));
}

// ───────────────────────── Core logic ─────────────────────────

function handleMessage_(msg) {
  const chatId = String(msg.chat.id);
  const allowed = PROPS.getProperty('TELEGRAM_CHAT_ID');
  if (!allowed) {
    send_(chatId, 'Hello! Your chat ID is ' + chatId + '. Add it as TELEGRAM_CHAT_ID in Script Properties, then message me again.');
    return;
  }
  if (chatId !== String(allowed)) return; // ignore anyone else

  try {
    const text = String(msg.text || msg.caption || '').trim();
    if (text === '/start' || text === '/help') { send_(chatId, HELP_TEXT); return; }
    if (text === '/projects') { send_(chatId, projectsText_()); return; }

    let audio = null;
    const media = msg.voice || msg.audio;
    if (media) audio = { mime: media.mime_type || 'audio/ogg', data: downloadTelegramFile_(media.file_id) };
    if (!text && !audio) { send_(chatId, 'For now I can only handle text and voice notes.'); return; }

    tg_('sendChatAction', { chat_id: chatId, action: 'typing' });
    const projects = getProjects_();
    const history = recentChatText_(8);
    const a = analyse_(text, audio, projects, history);
    logChat_('user', a.transcript || text);

    const lines = [];
    (a.notes || []).forEach(function (n) {
      try { lines.push(saveNote_(n, projects)); }
      catch (err) { lines.push('⚠️ Could not save note "' + n.summary + '": ' + err.message); }
    });
    (a.tasks || []).forEach(function (t) {
      try { lines.push(createTask_(t, projects)); }
      catch (err) { lines.push('⚠️ Could not create task "' + t.name + '": ' + err.message); }
    });

    let reply = '';
    if (a.question) reply = answer_(a.question, history, projects);
    else if (!lines.length) reply = a.reply || 'Got it. Nothing to file there.';

    const out = [reply, lines.join('\n')].filter(Boolean).join('\n\n');
    send_(chatId, out);
    logChat_('assistant', out);
  } catch (err) {
    console.error(err && err.stack ? err.stack : err);
    send_(chatId, '⚠️ Something went wrong: ' + (err && err.message ? err.message : err));
  }
}

const ANALYSIS_SCHEMA = {
  type: 'OBJECT',
  properties: {
    transcript: { type: 'STRING' },
    tasks: {
      type: 'ARRAY',
      items: {
        type: 'OBJECT',
        properties: {
          name: { type: 'STRING' },
          description: { type: 'STRING' },
          project: { type: 'STRING' },
          start_date: { type: 'STRING' },
          due_date: { type: 'STRING' },
          priority: { type: 'STRING' }
        },
        required: ['name', 'project', 'start_date', 'due_date', 'priority', 'description']
      }
    },
    notes: {
      type: 'ARRAY',
      items: {
        type: 'OBJECT',
        properties: {
          project: { type: 'STRING' },
          summary: { type: 'STRING' },
          text: { type: 'STRING' }
        },
        required: ['project', 'summary', 'text']
      }
    },
    question: { type: 'STRING' },
    reply: { type: 'STRING' }
  },
  required: ['transcript', 'tasks', 'notes', 'question', 'reply']
};

function analyse_(text, audio, projects, history) {
  const today = Utilities.formatDate(new Date(), TZ, 'EEEE d MMMM yyyy, HH:mm');
  const sys = [
    "You are Manfred's capture assistant. Today is " + today + ' (UK time).',
    'He sends you text or voice notes, often spoken on the go. Work out what is in the message:',
    '1. transcript: a clean transcript of what he said (for text, repeat it).',
    '2. tasks: concrete actions he intends to do or wants to be reminded of. name = short imperative phrase.',
    '   description = any useful detail he gave, else empty.',
    '   project = exactly one of the project names listed, or "General" if none clearly fits.',
    '   start_date / due_date = "YYYY-MM-DD", or "YYYY-MM-DD HH:mm" if he gave a time. Resolve relative dates',
    '   ("Friday", "next week", "mid-November" = the 15th) from today. "by X" is a due date. If he gave no date, use "" - never guess.',
    '   priority = urgent, high, normal or low only if he implied it, else "".',
    '3. notes: thoughts, ideas, reflections or information worth keeping that are not tasks. One note per project.',
    '   Tidy the wording but keep his meaning and voice. Never add things he did not say. summary = one short line.',
    '   For self-contained items such as recipes, keep every detail (quantities, steps, temperatures) - never shorten them -',
    '   and make the summary the item\'s name, e.g. "Turkey meatballs".',
    '4. question: if he asks anything at all or wants a conversation - about his tasks, notes or projects, or any general',
    '   topic, advice, brainstorming or small talk - restate what he wants clearly; else "".',
    '5. reply: leave "" (the chat answer is written separately).',
    'A question is not a task. When he is chatting or thinking something through with you, do not also save it as a note',
    'unless he asks you to note, save or remember it. Use the recent conversation to resolve references like "that" or "the album".'
  ].join('\n');

  const intro =
    'PROJECTS:\n' + projects.map(function (p) { return '- ' + p.name + (p.description ? ': ' + p.description : ''); }).join('\n') +
    '\n\nRECENT CONVERSATION:\n' + (history || '(none)') +
    '\n\nNEW MESSAGE' + (audio ? ' (voice note attached)' : '') + ':\n' + (text || '');

  // Claude can't listen to audio, so Gemini transcribes the voice note first and Claude does the rest.
  let message = intro;
  if (audio) message += '\n\nVOICE NOTE (transcribed):\n' + transcribe_(audio);
  return callClaude_(sys, message, ANALYSIS_SCHEMA);
}

function answer_(question, history, projects) {
  const today = Utilities.formatDate(new Date(), TZ, 'EEEE d MMMM yyyy, HH:mm');
  const sys =
    "You are Manfred's personal assistant, chatting with him on Telegram. Today is " + today + ' (UK time). ' +
    'You are a knowledgeable, plain-spoken companion: answer general questions, give advice, brainstorm and chat naturally. ' +
    'When the question is about his own tasks, notes or projects, answer from the context below, mention dates and flag anything overdue; ' +
    'if that information is not in the context, say so rather than guessing. For anything else, ignore the context and answer from your own knowledge. ' +
    'Keep replies short enough to read on a phone unless he asks for more. Plain text only, no markdown.';
  const prompt =
    'PROJECTS:\n' + projects.map(function (p) { return '- ' + p.name; }).join('\n') +
    '\n\nOPEN TASKS:\n' + openTasksText_() +
    '\n\nRECENT NOTES (oldest first):\n' + recentNotesText_(80) +
    '\n\nRECENT CONVERSATION:\n' + (history || '(none)') +
    '\n\nQUESTION: ' + question;
  return callClaude_(sys, prompt, null);
}

// ───────────────────────── Claude (filing and chat answers) ─────────────────────────

/**
 * Calls the Claude Messages API and returns the parsed JSON object (or plain text when there is no schema).
 * `content` is a string, or an array of Claude content blocks (text / document / image).
 * `schema` is a JSON Schema; Claude's structured outputs guarantee the reply matches it.
 */
function callClaude_(systemText, content, schema) {
  const key = PROPS.getProperty('ANTHROPIC_API_KEY');
  if (!key) throw new Error('ANTHROPIC_API_KEY is missing: Project Settings → Script properties.');
  const url = 'https://api.anthropic.com/v1/messages';
  const output = { effort: CLAUDE_EFFORT };
  if (schema) output.format = { type: 'json_schema', schema: toJsonSchema_(schema) };
  const payload = {
    model: PROPS.getProperty('CLAUDE_MODEL') || DEFAULT_CLAUDE_MODEL,
    max_tokens: CLAUDE_MAX_TOKENS,
    system: systemText,
    messages: [{ role: 'user', content: content }],
    output_config: output,
    fallbacks: 'default',          // if Claude's safety filter wrongly declines, the API retries on a suitable model
  };
  for (let attempt = 1; attempt <= 3; attempt++) {
    const res = UrlFetchApp.fetch(url, {
      method: 'post', contentType: 'application/json',
      headers: {
        'x-api-key': key,
        'anthropic-version': '2026-10-21',
        'anthropic-beta': 'server-side-fallback-2026-07-01',
      },
      payload: JSON.stringify(payload), muteHttpExceptions: true,
    });
    const code = res.getResponseCode(), body = res.getContentText();
    if (code === 200) {
      const msg = JSON.parse(body);
      if (msg.stop_reason === 'refusal') throw new Error('Claude declined this request: ' + body.slice(0, 500));
      if (msg.stop_reason === 'max_tokens') throw new Error('Claude ran out of space (raise CLAUDE_MAX_TOKENS).');
      const text = (msg.content || []).filter(b => b.type === 'text').map(b => b.text).join('');   // skips thinking blocks
      if (!text) throw new Error('Claude gave no content: ' + body.slice(0, 500));
      return schema ? JSON.parse(text) : text;
    }
    // 429 = rate limited, 529 = overloaded, other 5xx = temporary server error → wait and retry
    if ((code === 429 || code >= 500) && attempt < 3) { Utilities.sleep(15000 * attempt); continue; }
    throw new Error('Claude API error ' + code + ': ' + body.slice(0, 800));
  }
}

/** Turns the schemas written in this script ({type: 'OBJECT', …}) into standard JSON Schema for Claude. */
function toJsonSchema_(s) {
  if (!s || typeof s !== 'object') return s;
  const out = {};
  Object.keys(s).forEach(k => {
    if (k === 'type') out.type = String(s.type).toLowerCase();
    else if (k === 'properties') { out.properties = {}; Object.keys(s.properties).forEach(p => { out.properties[p] = toJsonSchema_(s.properties[p]); }); }
    else if (k === 'items') out.items = toJsonSchema_(s.items);
    else out[k] = s[k];
  });
  if (out.type === 'object') out.additionalProperties = false;
  return out;
}

// ───────────────────────── Notes (Google Docs + index sheet) ─────────────────────────

function saveNote_(note, projects) {
  const p = matchProject_(note.project, projects);
  const summary = String(note.summary || 'Untitled').replace(/[\r\n]+/g, ' ').trim();
  const stamp = Utilities.formatDate(new Date(), TZ, 'EEE d MMM yyyy, HH:mm');
  const doc = p.separate ? separateNoteDoc_(summary, p) : runningDoc_(p);
  const url = doc.getUrl();
  const body = doc.getBody();
  if (p.separate) {
    const saved = body.appendParagraph('Saved ' + stamp);
    if (saved) { saved.setHeading(DocumentApp.ParagraphHeading.NORMAL); saved.setItalic(true); }
  } else {
    const heading = body.appendParagraph(stamp + ' — ' + summary);
    if (heading) heading.setHeading(DocumentApp.ParagraphHeading.HEADING3);
  }
  // Multi-line text (recipes, lists) must go in one paragraph per line, or Docs returns null.
  String(note.text || '').split(/\r?\n/).forEach(function (line) {
    if (!line.trim()) return;
    const para = body.appendParagraph(line);
    if (para) { para.setHeading(DocumentApp.ParagraphHeading.NORMAL); para.setItalic(false); }
  });
  doc.saveAndClose();
  sheet_('Notes').appendRow([new Date(), p.name, summary, note.text, url]);
  return (p.separate ? '📄 New doc → ' : '📝 Note → ') + p.name + ': ' + summary;
}

/** One running doc per project; its ID lives in column D of the Projects tab. */
function runningDoc_(p) {
  if (p.docId) {
    try { return DocumentApp.openById(p.docId); } catch (e) { /* fall through and recreate */ }
  }
  const doc = DocumentApp.create('Notes – ' + p.name);
  DriveApp.getFileById(doc.getId()).moveTo(DriveApp.getFolderById(prop_('DRIVE_FOLDER_ID')));
  setTitle_(doc, 'Notes – ' + p.name);
  p.docId = doc.getId();
  if (p.row) sheet_('Projects').getRange(p.row, 4).setValue(p.docId);
  return doc;
}

/** Writes the title into a new doc's first paragraph. Paragraph.setText() returns nothing, so no chaining. */
function setTitle_(doc, title) {
  const first = doc.getBody().getParagraphs()[0];
  first.setText(title);
  first.setHeading(DocumentApp.ParagraphHeading.TITLE);
}

/** One doc per note, inside a subfolder named after the project; the folder ID lives in column D. */
function separateNoteDoc_(title, p) {
  let folder = null;
  if (p.docId) {
    try { folder = DriveApp.getFolderById(p.docId); } catch (e) { folder = null; }
  }
  if (!folder) {
    folder = DriveApp.getFolderById(prop_('DRIVE_FOLDER_ID')).createFolder(p.name);
    p.docId = folder.getId();
    if (p.row) sheet_('Projects').getRange(p.row, 4).setValue(p.docId);
  }
  const doc = DocumentApp.create(title.slice(0, 100));
  DriveApp.getFileById(doc.getId()).moveTo(folder);
  setTitle_(doc, title);
  return doc;
}

function recentNotesText_(n) {
  const sh = sheet_('Notes');
  const last = sh.getLastRow();
  if (last < 2) return '(no notes yet)';
  const start = Math.max(2, last - n + 1);
  return sh.getRange(start, 1, last - start + 1, 4).getValues().map(function (r) {
    return '- ' + Utilities.formatDate(new Date(r[0]), TZ, 'd MMM yyyy') + ' [' + r[1] + '] ' + r[2] + ': ' + String(r[3]).slice(0, 500);
  }).join('\n');
}

// ───────────────────────── Tasks (ClickUp) ─────────────────────────

function createTask_(t, projects) {
  const p = matchProject_(t.project, projects);
  const listId = p.listId || prop_('CLICKUP_DEFAULT_LIST_ID');
  const body = { name: t.name, description: t.description || '' };
  const start = parseDate_(t.start_date);
  const due = parseDate_(t.due_date);
  if (start) { body.start_date = start.ms; body.start_date_time = start.hasTime; }
  if (due) { body.due_date = due.ms; body.due_date_time = due.hasTime; }
  const pr = PRIORITY[String(t.priority || '').toLowerCase()];
  if (pr) body.priority = pr;
  clickup_('post', '/list/' + listId + '/task', body);
  let line = '✅ Task → ' + p.name + ': ' + t.name;
  if (start) line += ' · start ' + fmtMs_(start.ms);
  if (due) line += ' · due ' + fmtMs_(due.ms);
  return line;
}

function openTasksText_() {
  const team = PROPS.getProperty('CLICKUP_TEAM_ID');
  if (!team) return '(ClickUp workspace not configured)';
  const tasks = clickup_('get', '/team/' + team + '/task?include_closed=false&subtasks=true&order_by=due_date').tasks || [];
  if (!tasks.length) return '(no open tasks)';
  return tasks.slice(0, 100).map(function (t) {
    return '- ' + t.name +
      ' [' + (t.list ? t.list.name : '') + (t.status ? ', ' + t.status.status : '') + ']' +
      (t.start_date ? ' start ' + fmtMs_(t.start_date) : '') +
      (t.due_date ? ' due ' + fmtMs_(t.due_date) : '');
  }).join('\n');
}

function clickup_(method, path, body) {
  const opts = { method: method, headers: { Authorization: prop_('CLICKUP_TOKEN') }, muteHttpExceptions: true };
  if (body) { opts.contentType = 'application/json'; opts.payload = JSON.stringify(body); }
  const res = UrlFetchApp.fetch('https://api.clickup.com/api/v2' + path, opts);
  if (res.getResponseCode() >= 300) throw new Error('ClickUp ' + res.getResponseCode() + ': ' + res.getContentText().slice(0, 300));
  return JSON.parse(res.getContentText());
}

// ───────────────────────── Projects ─────────────────────────

function getProjects_() {
  const sh = sheet_('Projects');
  const last = sh.getLastRow();
  const rows = last < 2 ? [] : sh.getRange(2, 1, last - 1, 6).getValues();
  const projects = rows.map(function (r, i) {
    return {
      row: i + 2,
      name: String(r[0]).trim(),
      description: String(r[1]).trim(),
      listId: String(r[2]).trim(),
      docId: String(r[3]).trim(),
      active: r[4] === true || String(r[4]).toUpperCase() === 'TRUE',
      separate: r[5] === true || String(r[5]).toUpperCase() === 'TRUE'
    };
  }).filter(function (p) { return p.name && p.active; });
  if (!projects.some(function (p) { return p.name.toLowerCase() === 'general'; })) {
    projects.push({ row: 0, name: 'General', description: '', listId: '', docId: '', active: true, separate: false });
  }
  return projects;
}

function matchProject_(name, projects) {
  const n = String(name || '').trim().toLowerCase();
  return projects.find(function (p) { return p.name.toLowerCase() === n; }) ||
    projects.find(function (p) { return p.name.toLowerCase() === 'general'; }) ||
    projects[0];
}

function projectsText_() {
  return 'Active projects:\n' + getProjects_().map(function (p) {
    return '• ' + p.name + (p.listId ? '' : ' (tasks go to your default list)');
  }).join('\n');
}

// ───────────────────────── Gemini (voice-note transcription only) ─────────────────────────

/** Voice note → plain-text transcript (Gemini; Claude can't take audio). */
function transcribe_(audio) {
  return gemini_('Transcribe this voice note word for word. Return only the transcript, with no commentary.',
    [{ role: 'user', parts: [{ inline_data: { mime_type: audio.mime, data: audio.data } }] }]);
}

function gemini_(systemText, contents, schema) {
  const model = PROPS.getProperty('GEMINI_MODEL') || DEFAULT_MODEL;
  const body = {
    systemInstruction: { parts: [{ text: systemText }] },
    contents: contents,
    generationConfig: { temperature: 0.2 }
  };
  if (schema) {
    body.generationConfig.responseMimeType = 'application/json';
    body.generationConfig.responseSchema = schema;
  }
  const res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + model + ':generateContent', {
    method: 'post',
    contentType: 'application/json',
    headers: { 'x-goog-api-key': prop_('GEMINI_API_KEY') },
    payload: JSON.stringify(body),
    muteHttpExceptions: true
  });
  if (res.getResponseCode() !== 200) throw new Error('Gemini ' + res.getResponseCode() + ': ' + res.getContentText().slice(0, 300));
  const data = JSON.parse(res.getContentText());
  const cand = data.candidates && data.candidates[0];
  const parts = (cand && cand.content && cand.content.parts) || [];
  const out = parts.map(function (p) { return p.text || ''; }).join('');
  if (!out) throw new Error('Gemini returned no text');
  return schema ? JSON.parse(out) : out;
}

// ───────────────────────── Telegram helpers ─────────────────────────

function tg_(method, payload) {
  const res = UrlFetchApp.fetch('https://api.telegram.org/bot' + prop_('TELEGRAM_TOKEN') + '/' + method, {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(payload || {}),
    muteHttpExceptions: true
  });
  return JSON.parse(res.getContentText());
}

function send_(chatId, text) {
  text = String(text || '');
  for (let i = 0; i < text.length; i += 4000) {
    tg_('sendMessage', { chat_id: chatId, text: text.slice(i, i + 4000) });
  }
}

function downloadTelegramFile_(fileId) {
  const info = tg_('getFile', { file_id: fileId });
  if (!info.ok) throw new Error('Could not fetch the voice note from Telegram');
  const res = UrlFetchApp.fetch('https://api.telegram.org/file/bot' + prop_('TELEGRAM_TOKEN') + '/' + info.result.file_path);
  return Utilities.base64Encode(res.getContent());
}

/** Telegram may resend the same update; process each one only once. */
function isDuplicate_(updateId) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const cache = CacheService.getScriptCache();
    const key = 'upd_' + updateId;
    if (cache.get(key)) return true;
    cache.put(key, '1', 21600);
    return false;
  } finally {
    lock.releaseLock();
  }
}

// ───────────────────────── Utilities ─────────────────────────

let SS_ = null;
function sheet_(name) {
  if (!SS_) SS_ = SpreadsheetApp.openById(prop_('SHEET_ID'));
  return SS_.getSheetByName(name);
}

function logChat_(role, text) {
  sheet_('Chat').appendRow([new Date(), role, String(text || '').slice(0, 5000)]);
}

function recentChatText_(n) {
  const sh = sheet_('Chat');
  const last = sh.getLastRow();
  if (last < 2) return '';
  const start = Math.max(2, last - n + 1);
  return sh.getRange(start, 2, last - start + 1, 2).getValues().map(function (r) {
    return (r[0] === 'user' ? 'Manfred: ' : 'Assistant: ') + String(r[1]).slice(0, 800);
  }).join('\n');
}

function ensureSheet_(ss, name, headers, rows) {
  let sh = ss.getSheetByName(name);
  if (sh) return sh;
  sh = ss.insertSheet(name);
  sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
  sh.setFrozenRows(1);
  if (rows.length) sh.getRange(2, 1, rows.length, headers.length).setValues(rows);
  return sh;
}

/** "2026-11-14" or "2026-11-14 15:30" → { ms, hasTime } in UK time; anything else → null. */
function parseDate_(s) {
  const m = String(s || '').trim().match(/^(\d{4}-\d{2}-\d{2})(?:[ T](\d{2}:\d{2}))?$/);
  if (!m) return null;
  const d = Utilities.parseDate(m[1] + ' ' + (m[2] || '09:00'), TZ, 'yyyy-MM-dd HH:mm');
  return { ms: d.getTime(), hasTime: !!m[2] };
}

function fmtMs_(ms) {
  return Utilities.formatDate(new Date(Number(ms)), TZ, 'EEE d MMM');
}

function prop_(name, required) {
  const v = PROPS.getProperty(name);
  if (required !== false && !v) throw new Error('Missing Script Property: ' + name);
  return v;
}

function ok_() {
  return ContentService.createTextOutput('ok');
}
