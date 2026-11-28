/* Email Helper — iPhone auto-fill.
 * Outlook on iPhone runs this by itself when a reply is started (OnNewMessageCompose).
 * If the panel wrote a reply for this conversation in the last 2 hours, it is put into the
 * reply. Nothing is ever sent. If anything goes wrong it quietly does nothing, and the
 * "Copy reply" button in the panel still works.
 */
/* global Office */
var EH_SERVER = 'https://graydoslak.app.n8n.cloud/webhook/outlook-panel';

function ehEscape(s) {
  return String(s).replace(/[&<>"']/g, function (c) {
    return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
  });
}

function ehToHtml(text) {
  return String(text).trim().split(/\n{2,}/).map(function (p) {
    return '<p style="margin:0 0 12px 0">' + ehEscape(p).replace(/\n/g, '<br>') + '</p>';
  }).join('');
}

function onNewMessageComposeHandler(event) {
  var finished = false;
  function done() { if (finished) return; finished = true; try { event.completed(); } catch (e) { /* ignore */ } }
  // Never hold up the compose window for long.
  var guard = setTimeout(done, 20000);

  try {
    var item = Office.context.mailbox.item;
    var code = '';
    try { code = Office.context.roamingSettings.get('eh_code') || ''; } catch (e) { code = ''; }
    if (!code) { clearTimeout(guard); return done(); }

    var getType = new Promise(function (resolve) {
      try {
        item.getComposeTypeAsync(function (r) {
          resolve(r.status === Office.AsyncResultStatus.Succeeded && r.value ? String(r.value.composeType || '') : '');
        });
      } catch (e) { resolve(''); }
    });
    var getSubject = new Promise(function (resolve) {
      try {
        item.subject.getAsync(function (r) { resolve(r.status === Office.AsyncResultStatus.Succeeded ? r.value : ''); });
      } catch (e) { resolve(''); }
    });

    Promise.all([getType, getSubject]).then(function (v) {
      var type = v[0].toLowerCase();
      var subject = v[1] || '';
      // Only replies. A brand-new email or a forward is left alone.
      if (type && type !== 'reply' && type !== 'replyall') { clearTimeout(guard); return done(); }
      if (!type && !/^\s*(re|aw)\s*:/i.test(subject)) { clearTimeout(guard); return done(); }

      return fetch(EH_SERVER, {
        method: 'POST',
        headers: { 'content-type': 'application/json' },
        body: JSON.stringify({ code: code, action: 'autofill', conversation_id: item.conversationId || '', subject: subject })
      }).then(function (r) { return r.json(); }).then(function (d) {
        if (!d || !d.draft) { clearTimeout(guard); return done(); }
        item.body.setSignatureAsync(ehToHtml(d.draft), { coercionType: Office.CoercionType.Html }, function () {
          clearTimeout(guard); done();
        });
      });
    }).catch(function () { clearTimeout(guard); done(); });
  } catch (e) {
    clearTimeout(guard); done();
  }
}

// Make the handler findable by every Outlook version.
if (typeof Office !== 'undefined') {
  try { Office.onReady(); } catch (e) { /* ignore */ }
  try { if (Office.actions && Office.actions.associate) Office.actions.associate('onNewMessageComposeHandler', onNewMessageComposeHandler); } catch (e) { /* ignore */ }
}
if (typeof window !== 'undefined') window.onNewMessageComposeHandler = onNewMessageComposeHandler;
