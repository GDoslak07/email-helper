/* Email Helper — Outlook side panel, connected to GDI through n8n.
 * Never sends anything: on Mac/PC "Reply with this" opens Outlook's normal reply window;
 * on iPhone the reply is filled in by launchevent.js when he taps Reply (or he can Copy).
 */
'use strict';

const CFG = window.EH_CONFIG || {};
const CACHE_HOURS = 24;

/* ---------------- small helpers ---------------- */
const $ = id => document.getElementById(id);
const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g,
  c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const todayISO = () => {
  const d = new Date(); d.setMinutes(d.getMinutes() - d.getTimezoneOffset());
  return d.toISOString().slice(0, 10);
};
const ls = {
  get(k, d) { try { const v = localStorage.getItem('eh2_' + k); return v === null ? d : JSON.parse(v); } catch (e) { return d; } },
  set(k, v) { try { localStorage.setItem('eh2_' + k, JSON.stringify(v)); } catch (e) { /* storage may be unavailable */ } }
};

let inOutlook = false;
let isMobile = false;
let current = null;   // the email being viewed
let result = null;    // what GDI sent back for it
let busy = false;

/* ---------------- settings (code is stored in roaming settings so the iPhone gets it too) ---------------- */
function getCode() {
  let c = '';
  try { if (inOutlook) c = Office.context.roamingSettings.get('eh_code') || ''; } catch (e) { /* ignore */ }
  return c || ls.get('code', '');
}
function saveCode(code) {
  ls.set('code', code);
  return new Promise(resolve => {
    if (!inOutlook) return resolve(true);
    try {
      Office.context.roamingSettings.set('eh_code', code);
      Office.context.roamingSettings.saveAsync(r => resolve(r.status === Office.AsyncResultStatus.Succeeded));
    } catch (e) { resolve(false); }
  });
}
const autoDraft = () => ls.get('auto', true);

/* ---------------- brand (each person's logo, from GDI) ---------------- */
function applyBrand(b) {
  if (b && typeof b === 'object') ls.set('brand', b); else b = ls.get('brand', null);
  if (!b) return;
  const img = $('brandLogo');
  if (b.logo && img.getAttribute('src') !== b.logo) {
    img.onload = () => { img.classList.remove('hidden'); $('brandName').classList.add('hidden'); };
    img.onerror = () => { img.classList.add('hidden'); $('brandName').classList.remove('hidden'); };
    img.alt = b.name || '';
    img.src = b.logo;
  }
  $('brandName').textContent = b.name || 'Growth Driven Inbox AI';
  $('brandTagline').textContent = b.tagline || '';
  $('brandTagline').classList.toggle('hidden', !b.tagline);
  // Full (custom build) clients get their own colors; Base clients get the Growth Driven look.
  const root = document.documentElement.style;
  if (b.primary) {
    root.setProperty('--primary', b.primary);
    root.setProperty('--grad', 'linear-gradient(135deg, ' + b.primary + ', ' + (b.primary2 || b.primary) + ')');
  }
  if (b.bg) root.setProperty('--bg', b.bg);
  document.body.classList.toggle('tier-base', b.tier !== 'full');
  $('poweredBy').classList.toggle('hidden', b.tier !== 'full');
}
const initials = s => String(s || '?').replace(/[<"@].*$/, '').replace(/\(.*?\)/g, '').replace(/[^A-Za-z\s'-]/g, ' ').trim().split(/\s+/).filter(Boolean).slice(0, 2).map(w => w[0]).join('').toUpperCase() || '?';

/* ---------------- talking to GDI ---------------- */
async function api(action, payload) {
  const code = getCode();
  if (!code) throw new Error('Type your Email Helper code in ⚙️ Settings first.');
  let res;
  try {
    res = await fetch(CFG.server, {
      method: 'POST',
      headers: { 'content-type': 'application/json' },
      body: JSON.stringify(Object.assign({ code, action }, payload || {}))
    });
  } catch (e) {
    throw new Error("Couldn't reach Email Helper. Check the internet connection and try again.");
  }
  let data = null;
  try { data = await res.json(); } catch (e) { /* ignore */ }
  if (res.status === 401 || (data && data.error === 'bad_code')) throw new Error('Your Email Helper code was not accepted. Check it in ⚙️ Settings.');
  if (!res.ok || !data) throw new Error('Email Helper had a problem (' + res.status + '). Try again in a minute.');
  if (data.ok === false) throw new Error(data.error || 'Something went wrong. Try again.');
  if (data.brand) applyBrand(data.brand);
  return data;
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
function restId(itemId) {
  if (!itemId) return '';
  if (isMobile) return itemId; // already a REST id on iPhone/Android
  try { return Office.context.mailbox.convertToRestId(itemId, Office.MailboxEnums.RestVersion.v2_0); }
  catch (e) { return itemId; }
}

async function loadCurrentItem() {
  const item = Office.context.mailbox && Office.context.mailbox.item;
  result = null;
  if (!item || item.itemType !== Office.MailboxEnums.ItemType.Message) { current = null; render(); return; }
  const body = (await getBody(item)).replace(/\n{3,}/g, '\n\n').trim();
  current = {
    key: item.itemId,
    rest_id: restId(item.itemId),
    conversation_id: item.conversationId || '',
    subject: item.subject || '(no subject)',
    from_name: item.from ? (item.from.displayName || '') : '',
    sender_email: item.from ? (item.from.emailAddress || '').toLowerCase() : '',
    received_at: item.dateTimeCreated ? new Date(item.dateTimeCreated).toISOString() : '',
    body: body.slice(0, 9000)
  };
  openEmail(false);
}

function emailPayload() {
  const c = current || {};
  return { rest_id: c.rest_id, conversation_id: c.conversation_id, subject: c.subject, from_name: c.from_name,
           sender_email: c.sender_email, received_at: c.received_at, body: c.body };
}

/* ---------------- cache (so switching back to an email is instant) ---------------- */
function cacheGet(key) {
  const all = ls.get('cache', {});
  const e = all[key];
  return e && Date.now() - e.t < CACHE_HOURS * 3600e3 ? e : null;
}
function cachePut(key, patch) {
  const all = ls.get('cache', {});
  all[key] = Object.assign(all[key] || {}, patch, { t: Date.now() });
  const keys = Object.keys(all);
  if (keys.length > 60) keys.sort((a, b) => all[a].t - all[b].t).slice(0, keys.length - 60).forEach(k => delete all[k]);
  ls.set('cache', all);
}

/* ---------------- main actions ---------------- */
async function openEmail(force) {
  if (!current) return render();
  const key = current.key;
  const cached = !force && cacheGet(key);
  if (cached && cached.result) { result = cached.result; render(); return; }
  if (!getCode()) { render(); return; }
  if (!force && !autoDraft()) { render(); showManualStart(); return; }
  result = null;
  render();
  setLoading(true, force ? 'Writing a fresh reply…' : 'Reading the email and writing a reply in your style…');
  try {
    const data = await api('open', Object.assign(emailPayload(), { force: !!force }));
    if (!current || current.key !== key) return; // moved on to another email
    result = data;
    cachePut(key, { result: data, chat: force ? [] : ((cacheGet(key) || {}).chat || []) });
    render();
    if (data.error && !data.draft) showStatus(data.error, true);
  } catch (e) {
    if (current && current.key === key) showStatus(e.message, true);
  } finally {
    setLoading(false);
  }
}

function showManualStart() {
  $('loadingCard').classList.add('hidden');
  showStatus('Press ↻ New draft to write a reply for this email.', false, 6000);
}

async function chat(chatAction, instruction, label) {
  if (!current || busy) return;
  instruction = (instruction || '').trim();
  if (chatAction === 'custom' && !instruction) return;
  const key = current.key;
  const draft = $('draft').value;
  const entry = cacheGet(key) || {};
  const log = (entry.chat || []).concat([{ who: 'you', text: label || instruction }]);
  cachePut(key, { chat: log });
  renderChat();
  $('chatInput').value = '';
  setBusy(true, 'Rewriting…');
  try {
    const data = await api('chat', {
      email_id: result && result.email_id ? result.email_id : null,
      current_draft: draft, chat_action: chatAction, instruction,
      conversation_id: current.conversation_id, subject: current.subject
    });
    if (!current || current.key !== key) return;
    $('draft').value = data.draft;
    if (result) result.draft = data.draft;
    const after = cacheGet(key) || {};
    cachePut(key, { result, chat: (after.chat || []).concat([{ who: 'ai', text: 'Done — I updated the reply above.' }]) });
    renderChat();
  } catch (e) {
    showStatus(e.message, true);
  } finally {
    setBusy(false);
  }
}

let saveTimer = null;
function onDraftEdited() {
  if (!current) return;
  if (result) { result.draft = $('draft').value; cachePut(current.key, { result }); }
  clearTimeout(saveTimer);
  const payload = { draft: $('draft').value, conversation_id: current.conversation_id, subject: current.subject };
  saveTimer = setTimeout(() => api('save_draft', payload).catch(() => {}), 1500);
}

function textToHtml(text) {
  return text.trim().split(/\n{2,}/)
    .map(p => '<p style="margin:0 0 12px 0">' + esc(p).replace(/\n/g, '<br>') + '</p>').join('');
}

function insertReply(all) {
  const text = $('draft').value.trim();
  if (!text) { showStatus('The reply is empty.', true, 3000); return; }
  if (!inOutlook) { copyText(text); showStatus('Preview mode: copied the reply instead.', false, 3000); return; }
  const item = Office.context.mailbox.item;
  const html = textToHtml(text);
  try {
    if (all) item.displayReplyAllForm(html); else item.displayReplyForm(html);
    showStatus('Opened the reply window. Check it over, then press Send.', false, 5000);
  } catch (e) {
    copyText(text);
    showStatus("Outlook wouldn't open the reply window, so the reply was copied. Tap Reply and paste it.", true, 7000);
  }
}

function copyText(text) {
  if (navigator.clipboard && navigator.clipboard.writeText) {
    navigator.clipboard.writeText(text).catch(() => fallbackCopy(text));
  } else fallbackCopy(text);
}
function fallbackCopy(text) {
  const t = document.createElement('textarea'); t.value = text; t.setAttribute('readonly', '');
  t.style.position = 'fixed'; t.style.top = '-1000px'; document.body.appendChild(t);
  t.select(); t.setSelectionRange(0, text.length);
  try { document.execCommand('copy'); } catch (e) { /* ignore */ }
  t.remove();
}

/* ---------------- to-dos (GDI Action Center) ---------------- */
let todos = [];
let recentlyDone = {};

async function loadTodos() {
  try {
    const data = await api('todos');
    todos = data.tasks || [];
    renderTodos();
  } catch (e) {
    $('todoList').innerHTML = '<div class="empty">' + esc(e.message) + '</div>';
  }
}

async function setDone(id, done) {
  try {
    await api('todo_done', { task_id: id, undo: !done });
    if (done) recentlyDone[id] = todos.find(t => t.id === id) || recentlyDone[id];
    else delete recentlyDone[id];
    await loadTodos();
    if (result && result.tasks) result.tasks.forEach(t => { if (t.id === id) t.done = done; });
    renderEmailTasks();
  } catch (e) {
    showStatus(e.message, true, 4000, 'todoStatus');
  }
}

function dueLabel(due) {
  if (!due) return '';
  const t = todayISO();
  const cls = due < t ? 'red' : (due === t ? 'amber' : 'grey');
  const label = due === t ? 'Due today' : 'Due ' + new Date(due + 'T12:00').toLocaleDateString(undefined, { month: 'short', day: 'numeric' });
  return `<span class="tag ${cls}">${due < t ? 'Overdue · ' : ''}${esc(label)}</span>`;
}

const TYPE_LABEL = { reply: 'Reply', follow_up: 'Follow-up', quote_request: 'Quote', waiting_on: 'Waiting on', deadline: 'Deadline', meeting: 'Meeting', todo: 'To-do' };

function renderTodos() {
  const badge = $('todoBadge');
  badge.textContent = todos.length;
  badge.classList.toggle('hidden', todos.length === 0);
  const t = todayISO();
  const wk = new Date(); wk.setDate(wk.getDate() + 7);
  const week = wk.toISOString().slice(0, 10);
  const groups = [
    ['Overdue', x => x.due && x.due < t],
    ['Today', x => x.due === t],
    ['This week', x => x.due && x.due > t && x.due <= week],
    ['Later', x => x.due && x.due > week],
    ['No date', x => !x.due]
  ];
  const row = (x, done) => {
    const canOpen = !isMobile && inOutlook && x.message_id;
    const tags = (done ? '' : dueLabel(x.due)) + (x.type ? `<span class="tag">${esc(TYPE_LABEL[x.type] || x.type)}</span>` : '') +
      (x.who ? `<span class="tag grey">${esc(x.who)}</span>` : '');
    return `<div class="todo ${done ? 'done' : ''}" data-id="${esc(x.id)}">
      <div class="task">${esc(x.title)}</div>
      ${tags ? `<div class="tags">${tags}</div>` : ''}
      ${x.subject ? `<div class="src">Source: ${esc(x.subject)}</div>` : ''}
      <div class="row wrap">
        ${done ? '<button class="btn-soft" data-act="undo">Undo</button>'
               : '<button class="btn-blue" data-act="done">✓ Confirm completed</button>'}
        ${canOpen && !done ? `<button class="btn-soft" data-act="open" data-open="${esc(x.message_id)}">Open conversation</button>` : ''}
      </div></div>`;
  };
  let html = '';
  groups.forEach(([name, test]) => {
    const items = todos.filter(test);
    if (items.length) html += `<div class="grp">${name}</div>` + items.map(x => row(x, false)).join('');
  });
  const doneList = Object.values(recentlyDone).filter(Boolean);
  if (doneList.length) html += '<div class="grp">Just finished</div>' + doneList.map(x => row(x, true)).join('');
  $('todoList').innerHTML = html || '<div class="empty">Nothing to do. 🎉</div>';
}

/* ---------------- rendering ---------------- */
function render() {
  const hasCode = !!getCode();
  $('noCode').classList.toggle('hidden', hasCode);
  if (!current) { $('emailArea').classList.add('hidden'); $('noEmail').classList.remove('hidden'); return; }
  $('noEmail').classList.add('hidden');
  $('emailArea').classList.remove('hidden');

  const r = result;
  const mode = r ? r.mode : '';
  $('avatar').textContent = initials(current.from_name || current.sender_email);
  $('heroWho').textContent = current.from_name || current.sender_email || 'Unknown sender';
  $('heroSubj').textContent = current.subject || '';
  const cat = r && r.category ? r.category : '';
  $('heroTag').textContent = cat;
  $('heroTag').classList.toggle('hidden', !cat);
  $('modeTag').textContent = mode === 'gdi' ? '● GDI' : (mode === 'basic' ? 'Basic mode' : '');
  $('modeTag').className = 'tag ' + (mode === 'gdi' ? 'green' : 'amber') + (mode ? '' : ' hidden');
  $('basicNote').classList.toggle('hidden', mode !== 'basic');

  const summary = (r && r.summary) || [];
  const next = (r && r.next_step) || '';
  $('summaryCard').classList.toggle('hidden', !summary.length && !next);
  $('summaryList').innerHTML = summary.map(s => '<li>' + esc(s) + '</li>').join('');
  $('nextWrap').classList.toggle('hidden', !next);
  $('nextStep').textContent = next;

  // Drop heading lines like "ABOUT THE RECIPIENT (x@y.com):" that GDI uses for the AI.
  const contact = ((r && r.contact) || []).filter(l => !/:\s*$/.test(l) && l !== l.toUpperCase());
  $('contactCard').classList.toggle('hidden', !contact.length);
  $('contactList').innerHTML = contact.map(s => '<li>' + esc(s) + '</li>').join('');

  renderEmailTasks();
  $('draftCard').classList.toggle('hidden', !r && busy);
  $('noReplyNote').classList.toggle('hidden', !(r && r.needs_reply === false && r.draft));
  $('draft').value = r && r.draft ? r.draft : '';
  renderChat();

  // iPhone/Android: Outlook doesn't let a panel open the reply window, so the main button copies instead.
  $('btnReplyText').textContent = isMobile ? 'Copy reply' : 'Reply with this';
  $('btnReplyAll').classList.toggle('hidden', isMobile);
  $('btnCopy').classList.toggle('hidden', isMobile);
  $('replyHint').textContent = isMobile
    ? "Tap Done, then Reply — your reply fills in by itself. If it doesn't, tap Copy reply and paste it."
    : 'Nothing is sent until you press Send in Outlook.';
}

function renderEmailTasks() {
  const tasks = (result && result.tasks) || [];
  $('tasksCard').classList.toggle('hidden', !tasks.length);
  $('emailTasks').innerHTML = tasks.map(t => `<div class="etask ${t.done ? 'done' : ''}" data-id="${esc(t.id)}">
    <span class="t">${esc(t.title)} ${t.due && !t.done ? dueLabel(t.due) : ''}</span>
    <button class="btn-soft" data-act="${t.done ? 'undo' : 'done'}">${t.done ? 'Undo' : '✓ Done'}</button></div>`).join('');
}

function renderChat() {
  const entry = current ? cacheGet(current.key) : null;
  const log = (entry && entry.chat) || [];
  $('chatLog').innerHTML = log.map(m => `<div class="msg ${m.who === 'you' ? 'you' : 'ai'}">${esc(m.text)}</div>`).join('');
}

let statusTimer = null;
function showStatus(text, isError, hideAfter, elId) {
  const el = $(elId || 'status');
  clearTimeout(statusTimer);
  if (!text) { el.classList.add('hidden'); return; }
  el.textContent = text;
  el.classList.toggle('error', !!isError);
  el.classList.remove('hidden');
  if (hideAfter) statusTimer = setTimeout(() => el.classList.add('hidden'), hideAfter);
}

function setLoading(on, text) {
  busy = on;
  $('draftCard').classList.toggle('hidden', on && !(result && result.draft));
  $('loadingCard').classList.toggle('hidden', !on);
  if (text) $('loadingText').textContent = text;
  ['btnReply', 'btnReplyAll', 'btnRegen', 'btnSend', 'btnCopy'].forEach(id => { $(id).disabled = on; });
  document.querySelectorAll('.chip').forEach(c => { c.disabled = on; });
  $('draft').disabled = on;
  if (on) $('status').classList.add('hidden');
}

function setBusy(on, text) {
  busy = on;
  ['btnReply', 'btnReplyAll', 'btnRegen', 'btnSend'].forEach(id => { $(id).disabled = on; });
  document.querySelectorAll('.chip').forEach(c => { c.disabled = on; });
  const el = $('status');
  if (on) {
    clearTimeout(statusTimer);
    el.classList.remove('error', 'hidden');
    el.innerHTML = '<span class="spinner"></span>' + esc(text || 'Working…');
  } else if (!el.classList.contains('error')) {
    el.classList.add('hidden');
  }
}

/* ---------------- wiring ---------------- */
function showView(name) {
  document.querySelectorAll('.tab').forEach(t => t.classList.toggle('active', t.dataset.view === name));
  ['reply', 'todo', 'settings'].forEach(v => $('view-' + v).classList.toggle('hidden', v !== name));
  if (name === 'todo') loadTodos();
}

function wireUp() {
  document.querySelectorAll('.tab').forEach(t => t.addEventListener('click', () => showView(t.dataset.view)));

  $('btnReply').onclick = () => {
    if (isMobile) { copyText($('draft').value); onDraftEdited(); showStatus('Copied. Tap Done, then Reply.', false, 3000); }
    else insertReply(false);
  };
  $('btnReplyAll').onclick = () => insertReply(true);
  $('btnCopy').onclick = () => {
    copyText($('draft').value);
    onDraftEdited();
    showStatus(isMobile ? 'Copied. Tap Done, then Reply.' : 'Copied.', false, 2500);
  };
  $('btnRegen').onclick = () => openEmail(true);
  $('btnSend').onclick = () => chat('custom', $('chatInput').value);
  $('chatInput').addEventListener('keydown', e => {
    if (e.key === 'Enter' && !e.shiftKey) { e.preventDefault(); chat('custom', $('chatInput').value); }
  });
  document.querySelectorAll('.chip').forEach(c => { c.onclick = () => chat(c.dataset.act, '', c.textContent); });
  $('draft').addEventListener('input', onDraftEdited);

  $('emailTasks').addEventListener('click', e => {
    const btn = e.target.closest('button[data-act]'); const row = e.target.closest('.etask');
    if (btn && row) setDone(row.dataset.id, btn.dataset.act === 'done');
  });

  // To-do tab
  $('btnAddTodo').onclick = async () => {
    const title = $('newTodo').value.trim();
    if (!title) return;
    try {
      await api('todo_add', { title, due: $('newDue').value || '' });
      $('newTodo').value = ''; $('newDue').value = '';
      loadTodos();
    } catch (e) { showStatus(e.message, true, 4000, 'todoStatus'); }
  };
  $('newTodo').addEventListener('keydown', e => { if (e.key === 'Enter') $('btnAddTodo').click(); });
  $('todoList').addEventListener('click', e => {
    const row = e.target.closest('.todo'); if (!row) return;
    const btn = e.target.closest('button[data-act]'); if (!btn) return;
    if (btn.dataset.act === 'done' || btn.dataset.act === 'undo') { btn.disabled = true; setDone(row.dataset.id, btn.dataset.act === 'done'); return; }
    const open = btn.dataset.open;
    if (open && inOutlook && !isMobile) {
      try {
        const ews = Office.context.mailbox.convertToEwsId(open, Office.MailboxEnums.RestVersion.v2_0);
        Office.context.mailbox.displayMessageForm(ews);
      } catch (err) { showStatus("Couldn't open that email (it may have been moved).", true, 4000, 'todoStatus'); }
    }
  });

  // Settings
  $('setCode').value = getCode();
  $('setAuto').checked = autoDraft();
  $('setAuto').addEventListener('change', () => ls.set('auto', $('setAuto').checked));
  $('btnSaveCode').onclick = async () => {
    const code = $('setCode').value.trim();
    $('codeState').textContent = 'Checking…';
    const ok = await saveCode(code);
    try {
      await api('todos');
      $('codeState').textContent = ok ? 'Saved ✓' : 'Saved on this device ✓';
      render(); loadTodos();
      if (current && !result) openEmail(false);
    } catch (e) {
      $('codeState').textContent = e.message;
    }
  };
  $('versionLine').textContent = 'Version ' + (CFG.version || '');
}

/* ---------------- preview outside Outlook ---------------- */
function startDemo() {
  $('demoNote').classList.remove('hidden');
  current = {
    key: 'demo-1', rest_id: '', conversation_id: 'demo-conv', subject: 'Christmas at our place?',
    from_name: 'Uncle Ray', sender_email: 'ray@example.com', received_at: new Date().toISOString(),
    body: "Hey Tom,\n\nAuntie wants to know if you all are coming for Christmas this year. We're doing the imu on the 24th, so come early if you want to help. Let me know how many so she can plan food.\n\nRay"
  };
  render();
  openEmail(false);
}

/* ---------------- start ---------------- */
function start(info) {
  inOutlook = !!(info && window.Office && info.host === Office.HostType.Outlook && Office.context && Office.context.mailbox);
  if (inOutlook) {
    try { isMobile = /ios|android/i.test(String(Office.context.diagnostics.platform)); } catch (e) { isMobile = false; }
  }
  wireUp();
  applyBrand(null);
  if (getCode()) loadTodos();
  if (!inOutlook) { startDemo(); return; }
  try {
    Office.context.mailbox.addHandlerAsync(Office.EventType.ItemChanged, () => {
      $('chatInput').value = ''; showStatus('');
      loadCurrentItem();
    });
  } catch (e) { /* not supported here (e.g. iPhone): the panel reopens per email */ }
  loadCurrentItem();
}

if (window.Office && Office.onReady) Office.onReady(start);
else document.addEventListener('DOMContentLoaded', () => start(null));
