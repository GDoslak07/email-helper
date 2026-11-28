/* Email Helper — Outlook side panel.
 * Reads the open email, drafts a reply, pulls out to-dos, remembers contacts.
 * Never sends anything: "Reply with this" only opens Outlook's normal reply window.
 */
'use strict';

const DEFAULT_MODEL = 'claude-sonnet-5-5';
const MAX_BODY_CHARS = 12000;   // long threads get trimmed before sending to the AI
const MAX_CACHE = 80;           // remembered drafts
const MAX_HISTORY = 15;         // remembered past emails per contact

/* ---------------- storage (on this computer only) ---------------- */
const store = {
  get(key, fallback) {
    try { const v = localStorage.getItem('eh_' + key); return v === null ? fallback : JSON.parse(v); }
    catch (e) { return fallback; }
  },
  set(key, value) {
    try { localStorage.setItem('eh_' + key, JSON.stringify(value)); }
    catch (e) { showStatus('Could not save (storage full?). Try "Remove finished tasks".', true); }
  }
};

function getSettings() {
  return Object.assign({
    apiKey: '', model: DEFAULT_MODEL, autoDraft: true,
    name: '', role: '', style: '', signature: '', knowledge: ''
  }, store.get('settings', {}));
}
function saveSettings(s) { store.set('settings', s); }

function getCache() { return store.get('cache', {}); }
function saveCacheEntry(id, entry) {
  const cache = getCache();
  cache[id] = Object.assign(cache[id] || {}, entry, { updated: Date.now() });
  const ids = Object.keys(cache);
  if (ids.length > MAX_CACHE) {
    ids.sort((a, b) => cache[a].updated - cache[b].updated)
       .slice(0, ids.length - MAX_CACHE).forEach(k => delete cache[k]);
  }
  store.set('cache', cache);
  return cache[id];
}

function getContacts() { return store.get('contacts', {}); }
function getContact(email) {
  return Object.assign({ name: '', notes: '', history: [] }, getContacts()[email] || {});
}
function saveContact(email, c) {
  if (!email) return;
  const all = getContacts();
  c.history = (c.history || []).slice(-MAX_HISTORY);
  all[email] = c;
  store.set('contacts', all);
}

function getTodos() { return store.get('todos', []); }
function saveTodos(t) { store.set('todos', t); renderTodoBadge(); }

/* ---------------- helpers ---------------- */
const $ = id => document.getElementById(id);
const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g,
  c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const todayISO = () => {
  const d = new Date(); d.setMinutes(d.getMinutes() - d.getTimezoneOffset());
  return d.toISOString().slice(0, 10);
};
const uid = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 7);
const firstName = s => (getSettings().name || '').split(' ')[0] || s;

let current = null;   // the email being viewed
let isDemo = false;
let busy = false;

/* ---------------- talking to the AI ---------------- */
/* All AI requests go through the family's n8n server (address in config.js).
 * The AI key lives in n8n, never on this computer; the access code keeps strangers out. */
async function askAI(system, userText, maxTokens) {
  const s = getSettings();
  const server = (window.EH_CONFIG && window.EH_CONFIG.server) || '';
  if (!server || server.indexOf('PASTE') >= 0) throw new Error('This copy of Email Helper is not connected to a server yet.');
  if (!s.apiKey) throw new Error('Type the access code in ⚙️ Settings first.');
  let res;
  try {
    res = await fetch(server, {
      method: 'POST',
      headers: { 'content-type': 'application/json' },
      body: JSON.stringify({
        accessCode: s.apiKey.trim(),
        model: s.model || DEFAULT_MODEL,
        max_tokens: maxTokens || 1500,
        system: system,
        messages: [{ role: 'user', content: userText }]
      })
    });
  } catch (e) {
    throw new Error('Could not reach the Email Helper server. Check the internet connection and try again.');
  }
  let data = {};
  try { data = await res.json(); } catch (e) { /* ignore */ }
  if (Array.isArray(data)) data = data[0] || {};
  if (res.status === 401 || res.status === 403 || data.error === 'bad_code') {
    throw new Error('The access code was not accepted. Check it in ⚙️ Settings.');
  }
  if (!res.ok || data.type === 'error' || data.error) {
    const msg = (data.error && data.error.message) || data.message || ('Server error ' + res.status);
    throw new Error('The AI had a problem: ' + msg);
  }
  return (data.content || []).filter(b => b.type === 'text').map(b => b.text).join('').trim();
}

function systemPrompt(email) {
  const s = getSettings();
  const me = s.name || 'the user';
  const c = email && email.from ? getContact(email.from.email) : null;
  const lines = [
    `You are a personal email assistant for ${me}${s.role ? ' (' + s.role + ')' : ''}.`,
    `You draft replies that ${me} reads and edits before sending. Write as ${me}, in first person, in their voice.`,
    `Today's date is ${new Date().toDateString()}.`,
    '',
    'Rules:',
    '- Never invent facts, prices, dates, promises or commitments that are not in the email or the notes below.',
    `- If the reply needs information only ${me} knows, put a short placeholder in [square brackets], e.g. [confirm time].`,
    '- Match the length and tone of the incoming email. Plain text only, no markdown, no subject line.',
  ];
  if (s.style) lines.push('', `How ${me} likes to write: ${s.style}`);
  if (s.signature) lines.push('', `End every reply with this signature exactly:\n${s.signature}`);
  if (s.knowledge) lines.push('', `Background ${me} wants you to know:\n${s.knowledge}`);
  if (c && (c.notes || c.history.length)) {
    lines.push('', `About the sender, ${email.from.name || email.from.email} <${email.from.email}>:`);
    if (c.notes) lines.push(c.notes);
    if (c.history.length) {
      lines.push('Earlier emails with this person (oldest first):');
      c.history.forEach(h => lines.push(`- ${h.date}: "${h.subject}" — ${h.summary}${h.replied ? ' (replied)' : ''}`));
    }
  }
  return lines.join('\n');
}

function emailBlock(e) {
  const s = getSettings();
  const fromMe = e.fromMe ? `\n(NOTE: this email was sent BY ${s.name || 'the user'}, not to them.)` : '';
  return [
    '<email>',
    `From: ${e.from ? `${e.from.name} <${e.from.email}>` : 'unknown'}`,
    `To: ${e.to.join(', ')}`,
    e.cc.length ? `Cc: ${e.cc.join(', ')}` : '',
    `Date: ${e.date}`,
    `Subject: ${e.subject}`,
    '',
    e.body,
    '</email>' + fromMe
  ].filter(x => x !== '').join('\n');
}

function parseJSON(text) {
  const a = text.indexOf('{'), b = text.lastIndexOf('}');
  if (a < 0 || b < a) throw new Error('The AI gave an unexpected answer. Try ↻ New draft.');
  return JSON.parse(text.slice(a, b + 1));
}

/* ---------------- reading the open email ---------------- */
function getBody(item) {
  return new Promise(resolve => {
    try {
      item.body.getAsync(Office.CoercionType.Text, r =>
        resolve(r.status === Office.AsyncResultStatus.Succeeded ? r.value : ''));
    } catch (e) { resolve(''); }
  });
}

function addr(a) { return a ? (a.displayName ? `${a.displayName} <${a.emailAddress}>` : a.emailAddress) : ''; }

async function loadCurrentItem() {
  const item = Office.context.mailbox && Office.context.mailbox.item;
  if (!item || item.itemType !== Office.MailboxEnums.ItemType.Message) { current = null; renderEmail(); return; }
  const body = (await getBody(item)).replace(/\n{3,}/g, '\n\n').trim();
  const myEmail = ((Office.context.mailbox.userProfile || {}).emailAddress || '').toLowerCase();
  const from = item.from ? { name: item.from.displayName || '', email: (item.from.emailAddress || '').toLowerCase() } : null;
  current = {
    id: item.itemId,
    subject: item.subject || '(no subject)',
    from: from,
    fromMe: !!(from && myEmail && from.email === myEmail),
    to: (item.to || []).map(addr),
    cc: (item.cc || []).map(addr),
    date: item.dateTimeCreated ? new Date(item.dateTimeCreated).toLocaleString() : '',
    body: body.length > MAX_BODY_CHARS ? body.slice(0, MAX_BODY_CHARS) + '\n[…email trimmed…]' : body
  };
  renderEmail();
}

/* ---------------- main actions ---------------- */
async function analyze(force) {
  if (!current || busy) return;
  const s = getSettings();
  if (!s.apiKey) { $('noKey').classList.remove('hidden'); return; }
  const email = current;
  const me = firstName('the user');
  setBusy(true, 'Reading the email and writing a reply…');
  try {
    const prompt = `${emailBlock(email)}

Do three things and answer with ONLY a JSON object in exactly this shape:
{"summary": "...", "needs_reply": true, "reply": "...", "todos": [{"task": "...", "due": ""}], "contact_facts": ["..."]}

- summary: one short plain sentence: what this email is about and what (if anything) the sender wants from ${me}.
- needs_reply: false for newsletters, receipts, automatic notifications, or emails ${me} sent.
- reply: the full reply text ${me} could send (plain text, ends with the signature). If needs_reply is false, use an empty string.
- todos: only real actions ${me} has to take (do, send, pay, call, attend, decide). Short and specific, starting with a verb. "due" is YYYY-MM-DD if a date is given or implied (work out words like "Friday" from today's date), otherwise "". Empty list if none.
- contact_facts: up to 3 lasting facts about the SENDER worth remembering for future emails (who they are, company, relationship, preferences). Leave out anything already in the notes. Empty list if none.`;
    const raw = await askAI(systemPrompt(email), prompt, 2500);
    const data = parseJSON(raw);
    if (!current || current.id !== email.id) return; // he moved on to another email

    saveCacheEntry(email.id, {
      summary: data.summary || '',
      needsReply: data.needs_reply !== false,
      draft: data.reply || '',
      chat: force ? [] : ((getCache()[email.id] || {}).chat || [])
    });
    addTodosFromEmail(email, data.todos || []);
    rememberContact(email, data.summary || '', data.contact_facts || []);
    renderEmail();
    const n = (data.todos || []).length;
    showStatus(n ? `Added ${n} task${n > 1 ? 's' : ''} to your to-do list.` : '', false, 4000);
  } catch (e) {
    showStatus(e.message, true);
  } finally {
    setBusy(false);
  }
}

async function chat(instruction) {
  instruction = (instruction || '').trim();
  if (!current || !instruction || busy) return;
  const email = current;
  const entry = getCache()[email.id] || { chat: [] };
  const draft = $('draft').value;
  const log = (entry.chat || []).concat([{ who: 'you', text: instruction }]);
  saveCacheEntry(email.id, { chat: log, draft: draft });
  renderChat();
  $('chatInput').value = '';
  setBusy(true, 'Thinking…');
  try {
    const recent = log.slice(-7, -1).map(m => `${m.who === 'you' ? 'User' : 'Assistant'}: ${m.text}`).join('\n');
    const prompt = `${emailBlock(email)}

Current draft reply:
"""
${draft || '(no draft yet)'}
"""
${recent ? '\nEarlier in this chat:\n' + recent + '\n' : ''}
The user says: ${instruction}

If this asks you to write, change or rewrite the reply, answer with "REPLY:" on the first line and then the complete new reply text, nothing else.
If it is a question, answer with "ANSWER:" and then a short, plain answer.`;
    const raw = await askAI(systemPrompt(email), prompt, 2000);
    if (!current || current.id !== email.id) return;
    let note;
    const m = raw.match(/^\s*REPLY:\s*([\s\S]*)$/i);
    if (m) {
      const newDraft = m[1].trim();
      saveCacheEntry(email.id, { draft: newDraft });
      $('draft').value = newDraft;
      note = 'Done — I updated the reply above.';
    } else {
      note = raw.replace(/^\s*ANSWER:\s*/i, '').trim();
    }
    const after = getCache()[email.id];
    saveCacheEntry(email.id, { chat: (after.chat || []).concat([{ who: 'ai', text: note }]) });
    renderChat();
  } catch (e) {
    showStatus(e.message, true);
  } finally {
    setBusy(false);
  }
}

function textToHtml(text) {
  return text.trim().split(/\n{2,}/)
    .map(p => '<p style="margin:0 0 12px 0">' + esc(p).replace(/\n/g, '<br>') + '</p>').join('');
}

function insertReply(all) {
  const text = $('draft').value.trim();
  if (!text) { showStatus('The reply is empty.', true); return; }
  if (isDemo) { copyText(text); showStatus('Preview mode: copied the reply instead.', false, 3000); return; }
  const item = Office.context.mailbox.item;
  const html = textToHtml(text);
  if (all) item.displayReplyAllForm(html); else item.displayReplyForm(html);
  // remember that he replied
  if (current && current.from) {
    const c = getContact(current.from.email);
    const h = c.history.find(x => x.id === current.id);
    if (h) { h.replied = true; saveContact(current.from.email, c); }
  }
  showStatus('Opened the reply window. Check it over, then press Send.', false, 5000);
}

function copyText(text) {
  if (navigator.clipboard && navigator.clipboard.writeText) {
    navigator.clipboard.writeText(text).catch(() => fallbackCopy(text));
  } else fallbackCopy(text);
}
function fallbackCopy(text) {
  const t = document.createElement('textarea'); t.value = text; document.body.appendChild(t);
  t.select(); try { document.execCommand('copy'); } catch (e) { /* ignore */ }
  t.remove();
}

/* ---------------- contacts ---------------- */
function rememberContact(email, summary, facts) {
  if (!email.from || !email.from.email || email.fromMe) return;
  const c = getContact(email.from.email);
  c.name = email.from.name || c.name;
  const existing = (c.notes || '').toLowerCase();
  const newFacts = facts.filter(f => f && !existing.includes(String(f).toLowerCase().slice(0, 25)));
  if (newFacts.length) c.notes = ((c.notes ? c.notes.trim() + '\n' : '') + newFacts.map(f => '• ' + f).join('\n'));
  c.history = c.history.filter(h => h.id !== email.id);
  c.history.push({ id: email.id, date: todayISO(), subject: email.subject, summary: summary });
  saveContact(email.from.email, c);
}

/* ---------------- to-dos ---------------- */
function addTodosFromEmail(email, list) {
  const todos = getTodos();
  list.forEach(t => {
    const task = (t.task || '').trim();
    if (!task) return;
    const dup = todos.some(x => x.itemId === email.id && x.task.toLowerCase() === task.toLowerCase());
    if (dup) return;
    todos.push({
      id: uid(), task: task, due: /^\d{4}-\d{2}-\d{2}$/.test(t.due || '') ? t.due : '',
      done: false, itemId: email.id, subject: email.subject,
      from: email.from ? (email.from.name || email.from.email) : '', created: Date.now()
    });
  });
  saveTodos(todos);
  renderTodos();
}

function renderTodoBadge() {
  const open = getTodos().filter(t => !t.done).length;
  const b = $('todoBadge');
  b.textContent = open;
  b.classList.toggle('hidden', open === 0);
}

function renderTodos() {
  const today = todayISO();
  const todos = getTodos().slice().sort((a, b) => {
    if (a.done !== b.done) return a.done ? 1 : -1;
    if ((a.due || '9') !== (b.due || '9')) return (a.due || '9999') < (b.due || '9999') ? -1 : 1;
    return a.created - b.created;
  });
  const list = $('todoList');
  if (!todos.length) { list.innerHTML = '<div class="empty">Nothing to do. 🎉</div>'; renderTodoBadge(); return; }
  list.innerHTML = todos.map(t => {
    let due = '';
    if (t.due) {
      const cls = !t.done && t.due < today ? 'over' : (t.due === today ? 'today' : '');
      const label = t.due === today ? 'Today' : new Date(t.due + 'T12:00').toLocaleDateString(undefined, { weekday: 'short', month: 'short', day: 'numeric' });
      due = `<span class="due ${cls}">${!t.done && t.due < today ? 'Overdue · ' : ''}${esc(label)}</span>`;
    }
    const src = t.itemId ? `<span class="src" data-open="${esc(t.itemId)}">${esc(t.from ? t.from + ': ' : '')}${esc(t.subject)}</span>` : '';
    return `<div class="todo ${t.done ? 'done' : ''}" data-id="${t.id}">
      <input type="checkbox" ${t.done ? 'checked' : ''} aria-label="Done">
      <div class="body"><div class="task">${esc(t.task)}</div><div class="meta">${due}${src}</div></div>
      <button class="del" title="Delete" aria-label="Delete">×</button></div>`;
  }).join('');
  renderTodoBadge();
}

/* ---------------- rendering ---------------- */
function renderEmail() {
  const s = getSettings();
  $('noKey').classList.toggle('hidden', !!s.apiKey);
  if (!current) {
    $('emailArea').classList.add('hidden'); $('noEmail').classList.remove('hidden'); return;
  }
  $('noEmail').classList.add('hidden'); $('emailArea').classList.remove('hidden');
  $('emSubject').textContent = current.subject;
  $('emFrom').textContent = current.from ? `From ${current.from.name || current.from.email}${current.from.name ? ' · ' + current.from.email : ''}` : '';

  const entry = getCache()[current.id];
  $('emSummary').textContent = entry && entry.summary ? '📝 ' + entry.summary + (entry.needsReply === false ? ' (No reply needed.)' : '') : '';
  $('emSummary').classList.toggle('hidden', !(entry && entry.summary));
  $('draft').value = entry ? (entry.draft || '') : '';

  const hasContact = current.from && current.from.email && !current.fromMe;
  $('contactBox').classList.toggle('hidden', !hasContact);
  if (hasContact) {
    const c = getContact(current.from.email);
    $('contactName').textContent = current.from.name || current.from.email;
    $('contactNotes').value = c.notes || '';
    const past = c.history.filter(h => h.id !== current.id).slice(-5).reverse();
    $('contactHistory').innerHTML = past.length
      ? '<b>Recent emails:</b>' + past.map(h => `<div>${esc(h.date)} · ${esc(h.subject)}${h.replied ? ' ✓' : ''}<br>${esc(h.summary)}</div>`).join('')
      : '';
  }
  renderChat();

  if (!entry && s.apiKey && s.autoDraft) analyze(false);
}

function renderChat() {
  const entry = current ? getCache()[current.id] : null;
  const log = (entry && entry.chat) || [];
  $('chatLog').innerHTML = log.map(m => `<div class="msg ${m.who === 'you' ? 'you' : 'ai'}">${esc(m.text)}</div>`).join('');
}

let statusTimer = null;
function showStatus(text, isError, hideAfter) {
  const el = $('status');
  clearTimeout(statusTimer);
  if (!text) { el.classList.add('hidden'); return; }
  el.innerHTML = esc(text);
  el.classList.toggle('error', !!isError);
  el.classList.remove('hidden');
  if (hideAfter) statusTimer = setTimeout(() => el.classList.add('hidden'), hideAfter);
}

function setBusy(on, text) {
  busy = on;
  ['btnReply', 'btnReplyAll', 'btnRegen', 'btnSend'].forEach(id => { $(id).disabled = on; });
  document.querySelectorAll('.chip').forEach(c => { c.disabled = on; });
  if (on) {
    clearTimeout(statusTimer);
    const el = $('status');
    el.classList.remove('error', 'hidden');
    el.innerHTML = '<span class="spinner"></span>' + esc(text || 'Working…');
  } else if (!$('status').classList.contains('error')) {
    $('status').classList.add('hidden');
  }
}

/* ---------------- settings ---------------- */
const SETTING_FIELDS = { setKey: 'apiKey', setModel: 'model', setName: 'name', setRole: 'role', setStyle: 'style', setSig: 'signature', setKnow: 'knowledge' };
let savedTimer = null;
function loadSettingsForm() {
  const s = getSettings();
  Object.keys(SETTING_FIELDS).forEach(id => { $(id).value = s[SETTING_FIELDS[id]] || ''; });
  if (!$('setModel').value) $('setModel').value = DEFAULT_MODEL;
  $('setAuto').checked = s.autoDraft !== false;
}
function onSettingChange() {
  const s = getSettings();
  Object.keys(SETTING_FIELDS).forEach(id => { s[SETTING_FIELDS[id]] = $(id).value; });
  s.autoDraft = $('setAuto').checked;
  saveSettings(s);
  $('noKey').classList.toggle('hidden', !!s.apiKey);
  const n = $('savedNote'); n.classList.add('show');
  clearTimeout(savedTimer); savedTimer = setTimeout(() => n.classList.remove('show'), 1200);
}

/* ---------------- wiring ---------------- */
function showView(name) {
  document.querySelectorAll('.tab').forEach(t => t.classList.toggle('active', t.dataset.view === name));
  ['reply', 'todo', 'settings'].forEach(v => $('view-' + v).classList.toggle('hidden', v !== name));
  if (name === 'todo') renderTodos();
}

function wireUp() {
  document.querySelectorAll('.tab').forEach(t => t.addEventListener('click', () => showView(t.dataset.view)));

  $('btnReply').onclick = () => insertReply(false);
  $('btnReplyAll').onclick = () => insertReply(true);
  $('btnCopy').onclick = () => { copyText($('draft').value); showStatus('Copied.', false, 1500); };
  $('btnRegen').onclick = () => analyze(true);
  $('btnSend').onclick = () => chat($('chatInput').value);
  $('chatInput').addEventListener('keydown', e => {
    if (e.key === 'Enter' && !e.shiftKey) { e.preventDefault(); chat($('chatInput').value); }
  });
  document.querySelectorAll('.chip').forEach(c => { c.onclick = () => chat(c.textContent); });
  $('draft').addEventListener('input', () => { if (current) saveCacheEntry(current.id, { draft: $('draft').value }); });
  $('contactNotes').addEventListener('input', () => {
    if (!current || !current.from) return;
    const c = getContact(current.from.email);
    c.notes = $('contactNotes').value; c.name = current.from.name || c.name;
    saveContact(current.from.email, c);
  });

  // to-do list
  $('btnAddTodo').onclick = () => {
    const task = $('newTodo').value.trim();
    if (!task) return;
    const todos = getTodos();
    todos.push({ id: uid(), task: task, due: $('newDue').value || '', done: false, itemId: '', subject: '', from: '', created: Date.now() });
    saveTodos(todos); $('newTodo').value = ''; $('newDue').value = ''; renderTodos();
  };
  $('newTodo').addEventListener('keydown', e => { if (e.key === 'Enter') $('btnAddTodo').click(); });
  $('todoList').addEventListener('click', e => {
    const row = e.target.closest('.todo'); if (!row) return;
    const todos = getTodos(); const t = todos.find(x => x.id === row.dataset.id); if (!t) return;
    if (e.target.matches('input[type=checkbox]')) { t.done = e.target.checked; saveTodos(todos); renderTodos(); }
    else if (e.target.matches('.del')) { saveTodos(todos.filter(x => x.id !== t.id)); renderTodos(); }
    else if (e.target.dataset.open && !isDemo) {
      try { Office.context.mailbox.displayMessageForm(e.target.dataset.open); }
      catch (err) { showStatus('Could not open that email (it may have been moved or deleted).', true, 4000); }
    }
  });
  $('btnClearDone').onclick = () => { saveTodos(getTodos().filter(t => !t.done)); renderTodos(); };

  // settings
  Object.keys(SETTING_FIELDS).forEach(id => $(id).addEventListener('input', onSettingChange));
  $('setModel').addEventListener('change', onSettingChange);
  $('setAuto').addEventListener('change', onSettingChange);

  // backup (the API key is left out on purpose)
  $('btnExport').onclick = () => {
    const s = getSettings(); delete s.apiKey;
    $('backupBox').classList.remove('hidden');
    $('backupBox').value = JSON.stringify({ settings: s, contacts: getContacts(), todos: getTodos() });
    $('backupBox').select();
    showStatus('Copy this text and keep it somewhere safe (it does not include the AI key).', false, 5000);
  };
  $('btnImport').onclick = () => {
    const box = $('backupBox');
    if (box.classList.contains('hidden') || !box.value.trim()) {
      box.classList.remove('hidden'); box.value = ''; box.focus();
      showStatus('Paste the backup text into the box, then press Restore again.', false, 5000);
      return;
    }
    try {
      const data = JSON.parse(box.value);
      const key = getSettings().apiKey;
      if (data.settings) saveSettings(Object.assign({}, data.settings, { apiKey: key }));
      if (data.contacts) store.set('contacts', data.contacts);
      if (data.todos) saveTodos(data.todos);
      loadSettingsForm(); renderTodos(); renderEmail();
      box.value = ''; box.classList.add('hidden');
      showStatus('Backup restored.', false, 3000);
    } catch (e) { showStatus('That backup text is not valid.', true, 4000); }
  };
}

/* ---------------- preview outside Outlook ---------------- */
function startDemo() {
  isDemo = true;
  $('demoNote').classList.remove('hidden');
  current = {
    id: 'demo-1', subject: 'Quote for the kitchen remodel', fromMe: false,
    from: { name: 'Sarah Lee', email: 'sarah.lee@example.com' },
    to: ['You <you@example.com>'], cc: [], date: new Date().toLocaleString(),
    body: "Hi,\n\nThanks for coming by on Tuesday. Could you send me the written quote for the kitchen sink and dishwasher hookup by Friday? Also, are you free the week of December 8th to start?\n\nThanks,\nSarah"
  };
  renderEmail();
}

/* ---------------- start ---------------- */
function start(info) {
  wireUp();
  loadSettingsForm();
  renderTodoBadge();
  const inOutlook = info && info.host === Office.HostType.Outlook && Office.context.mailbox;
  if (!inOutlook) { startDemo(); return; }
  try {
    // Fires when he clicks a different email while the panel is pinned.
    Office.context.mailbox.addHandlerAsync(Office.EventType.ItemChanged, () => {
      $('chatInput').value = ''; showStatus('');
      loadCurrentItem();
    });
  } catch (e) { /* older Outlook: panel just reloads per email */ }
  loadCurrentItem();
}

if (window.Office && Office.onReady) Office.onReady(start);
else document.addEventListener('DOMContentLoaded', () => start(null));
