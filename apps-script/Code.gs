/**
 * Outreach — Spatial Command (Public BYO-Workspace Bridge)
 * Works for ANY Gmail account — 100% private (runs inside YOUR own Google account).
 *
 * 2-MINUTE SETUP:
 * 1. Open https://script.google.com -> New project -> paste this file (or generate a pre-filled copy
 *    from the app's Connect tab).
 * 2. Set API_SECRET below to any private passphrase.
 * 3. (Optional) Paste your Leads Google Doc ID in DOC_ID, and your Twilio / Telegram alert keys below.
 * 4. Click Deploy -> New deployment -> Web app (Execute as: Me, Who has access: Anyone).
 * 5. Copy the Web App URL + API_SECRET into the app's Connect tab -> Connect & Sync Live.
 * 6. (Optional — 24/7 Instant Phone Call Alerts even when laptop is off):
 *    Left menu -> Triggers (clock icon) -> Add Trigger:
 *    - Function: checkMeetingsAndAlert
 *    - Event source: Time-driven -> Minutes timer -> Every 5 minutes -> Save.
 */

const API_SECRET = 'CHANGE_THIS_TO_YOUR_SECRET_TOKEN';
const DOC_ID = '';                // Optional: Google Doc ID containing your numbered leads
const BASELINE_LEAD_COUNT = 0;    // Set to e.g. 200 if you only want to track leads added after #200
const DRAFT_DAYS_LOOKBACK = 30;   // Only include Gmail drafts created/updated within the last N days

// --- #1 DIRECT SIM / MOBILE PHONE CALL via Twilio (Optional — rings your phone with no internet/app needed) ---
const TWILIO_SID = '';            // e.g. 'ACxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxx'
const TWILIO_TOKEN = '';          // Your Twilio Auth Token
const TWILIO_FROM = '';           // Your Twilio From / Trial Number (e.g. '+1XXXXXXXXXX')
const TWILIO_TO = '';             // Your Mobile Number with country code (e.g. '+8801XXXXXXXXX' or '+1...')

// --- Optional Free Backup Channels ---
const TELEGRAM_CALL_USER = '';    // Free Telegram Voice Call via @CallMeBot_txtbot (e.g. '@username')
const WHATSAPP_PHONE = '';        // Free CallMeBot WhatsApp text (digits with country code, no +)
const CALLMEBOT_API_KEY = '';     // API key from CallMeBot WhatsApp bot
const NTFY_TOPIC = '';            // Free urgent mobile push alarm topic (ntfy.sh)

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function isAuthorized(token) {
  if (!API_SECRET || API_SECRET === 'CHANGE_THIS_TO_YOUR_SECRET_TOKEN') return false;
  return Boolean(token && token === API_SECRET);
}

function getDraftCutoffMs() {
  const days = Math.max(1, Number(DRAFT_DAYS_LOOKBACK) || 30);
  return Date.now() - days * 24 * 60 * 60 * 1000;
}

function extractLeadName(subject, fallbackEmail) {
  if (!subject) return fallbackEmail || 'Lead';
  return subject
    .trim()
    .replace(/^Re:\s*/i, '')
    .replace(/^Fwd:\s*/i, '')
    .trim() || fallbackEmail || 'Lead';
}

function getLeadDrafts() {
  const allDrafts = GmailApp.getDrafts();
  const cutoffMs = getDraftCutoffMs();
  const leadDrafts = [];

  for (let i = 0; i < allDrafts.length; i++) {
    const draft = allDrafts[i];
    const msg = draft.getMessage();
    const to = (msg.getTo() || '').trim();
    const msgDate = msg.getDate();
    if (!to || !msgDate || msgDate.getTime() < cutoffMs) continue;

    const subject = (msg.getSubject() || '').trim();
    const snippet = leadDrafts.length < 40
      ? (msg.getPlainBody() || '').trim().slice(0, 260)
      : '';

    leadDrafts.push({
      draftId: draft.getId(),
      to: to,
      subject: subject || '(No subject)',
      business: extractLeadName(subject, to),
      snippet: snippet,
      date: Utilities.formatDate(msgDate, Session.getScriptTimeZone(), 'MMM d, h:mm a')
    });
  }
  return leadDrafts;
}

function parseDocLeads(forceRefresh) {
  const result = { docTotalLeads: BASELINE_LEAD_COUNT, newLeadsCount: 0, newLeads: [], allDocEmails: {} };
  if (!DOC_ID || !DOC_ID.trim()) return result;

  const cache = CacheService.getScriptCache();
  if (!forceRefresh) {
    const cached = cache.get('doc_leads_public_v1');
    if (cached) {
      try { return JSON.parse(cached); } catch (e) {}
    }
  }

  try {
    const bodyText = DocumentApp.openById(DOC_ID.trim()).getBody().getText() || '';
    const emailMatches = bodyText.match(/[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}/g) || [];
    for (let i = 0; i < emailMatches.length; i++) {
      result.allDocEmails[emailMatches[i].toLowerCase()] = true;
    }

    const lines = bodyText.split(/\r?\n/);
    let maxNum = BASELINE_LEAD_COUNT;
    const newLeadEntries = [];
    for (let i = 0; i < lines.length; i++) {
      const line = lines[i].trim();
      const match = line.match(/^#?(\d{1,4})[.)\s-]+(.+)$/);
      if (match) {
        const num = parseInt(match[1], 10);
        if (num > maxNum && num < 5000) maxNum = num;
        if (num > BASELINE_LEAD_COUNT && num < 5000) {
          newLeadEntries.push({ number: num, summary: match[2].trim().slice(0, 140) });
        }
      }
    }
    result.docTotalLeads = maxNum;
    result.newLeadsCount = Math.max(0, maxNum - BASELINE_LEAD_COUNT);
    result.newLeads = newLeadEntries.slice(-20);
    try { cache.put('doc_leads_public_v1', JSON.stringify(result), 120); } catch (e) {}
  } catch (err) {
    result.docError = String(err);
  }
  return result;
}

function getRecentLeadReplies(allDocEmails, myEmail) {
  const replies = [];
  const tz = Session.getScriptTimeZone();
  const threads = GmailApp.search('in:inbox -from:me newer_than:14d', 0, 35);
  const myLower = (myEmail || '').toLowerCase();

  for (let i = 0; i < threads.length; i++) {
    const thread = threads[i];
    const messages = thread.getMessages();
    const lastMsg = messages[messages.length - 1];
    const fromRaw = (lastMsg.getFrom() || '').toLowerCase();
    if (/mailer-daemon|postmaster|noreply|no-reply|notifications@|donotreply/i.test(fromRaw)) continue;
    if (myLower && fromRaw.indexOf(myLower) !== -1) continue;

    const emailMatch = fromRaw.match(/[a-z0-9._%+-]+@[a-z0-9.-]+\.[a-z]{2,}/);
    const senderEmail = emailMatch ? emailMatch[0] : '';
    const subject = (lastMsg.getSubject() || '').trim();

    // Match if sender is in Leads Doc OR if this is a reply to a thread you previously emailed
    const repliedToMe = messages.length > 1 && messages.some(function(m) {
      return myLower && (m.getFrom() || '').toLowerCase().indexOf(myLower) !== -1;
    });
    const isOutreachReply = Boolean((senderEmail && allDocEmails[senderEmail]) || repliedToMe);
    if (!isOutreachReply) continue;

    const plainBody = (lastMsg.getPlainBody() || '').replace(/\s+/g, ' ').trim();
    const snippet = plainBody.slice(0, 220);
    const lowerBody = snippet.toLowerCase();

    // Skip obvious automated ticketing / out-of-office auto-responders
    if (/automated response|automatic reply|out of office|ticket has been created|received your request/i.test(lowerBody)) {
      continue;
    }

    let category = 'Handled Reply';
    if (/\b(no|not interested|unsubscribe|stop emailing|remove me)\b/i.test(lowerBody) && plainBody.length < 180) {
      category = 'Opt-out';
    } else if (/\b(call|meeting|zoom|google meet|calendly|schedule|book|15[- ]?min|available|tuesday|wednesday|thursday|friday|monday|tomorrow|time works|now|today)\b/i.test(lowerBody)) {
      category = 'Meeting';
    }

    replies.push({
      id: 'reply-' + lastMsg.getId(),
      msgId: lastMsg.getId(),
      date: Utilities.formatDate(lastMsg.getDate(), tz, 'MMM d, h:mm a'),
      category: category,
      sender: lastMsg.getFrom(),
      title: subject || ('Reply from ' + senderEmail),
      body: snippet || '(Empty message body)',
      unread: thread.isUnread(),
      threadUrl: 'https://mail.google.com/mail/u/0/#inbox/' + thread.getId()
    });
  }
  return replies;
}

function getBounceAlerts() {
  const tz = Session.getScriptTimeZone();
  const threads = GmailApp.search('(from:mailer-daemon OR subject:"Delivery Status Notification") newer_than:14d', 0, 20);
  return threads.map(function(t) {
    const msg = t.getMessages()[t.getMessages().length - 1];
    const body = (msg.getPlainBody() || '').replace(/\s+/g, ' ').trim();
    const failedEmail = (body.match(/[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}/) || ['Unknown'])[0];
    return {
      id: 'bounce-' + msg.getId(),
      date: Utilities.formatDate(msg.getDate(), tz, 'MMM d, h:mm a'),
      category: 'Bounce',
      sender: 'Mail Delivery',
      title: 'Bounced: ' + failedEmail,
      body: body.slice(0, 180),
      unread: t.isUnread(),
      threadUrl: 'https://mail.google.com/mail/u/0/#inbox/' + t.getId()
    };
  });
}

function getGeminiBriefs() {
  const tz = Session.getScriptTimeZone();
  const threads = GmailApp.search('(label:Gemini-Brief OR subject:"[Gemini Brief]") newer_than:14d', 0, 15);
  return threads.map(function(t) {
    const msg = t.getMessages()[t.getMessages().length - 1];
    return {
      id: 'gbrief-' + msg.getId(),
      date: Utilities.formatDate(msg.getDate(), tz, 'MMM d, h:mm a'),
      category: 'Gemini Brief',
      sender: 'Gemini',
      title: (msg.getSubject() || 'Brief').replace(/^\[Gemini Brief\]\s*/i, ''),
      body: (msg.getPlainBody() || '').replace(/\s+/g, ' ').trim().slice(0, 220),
      unread: t.isUnread(),
      threadUrl: 'https://mail.google.com/mail/u/0/#inbox/' + t.getId()
    };
  });
}

function countFollowUpsDue() {
  const threads = GmailApp.search('in:sent older_than:4d newer_than:14d', 0, 100);
  let due = 0;
  for (let i = 0; i < threads.length; i++) {
    if (threads[i].getMessageCount() === 1) due++;
  }
  return due;
}

function getAlertBadgeLabel() {
  if (TWILIO_SID && TWILIO_TOKEN && TWILIO_FROM && TWILIO_TO) {
    const digits = TWILIO_TO.replace(/\D/g, '');
    return 'Call · …' + (digits.slice(-4) || 'SIM');
  }
  if (TELEGRAM_CALL_USER && TELEGRAM_CALL_USER.trim()) return 'TG Call Armed';
  if (WHATSAPP_PHONE && CALLMEBOT_API_KEY) return 'WA Alert Armed';
  if (NTFY_TOPIC) return 'Push Armed';
  return '';
}

/* ---- Instant Phone Call / WhatsApp / Push Alert Dispatcher ---- */
function dispatchUrgentAlert(title, message) {
  const results = [];

  // 1. DIRECT GSM / SIM Phone Call via Twilio
  if (TWILIO_SID && TWILIO_TOKEN && TWILIO_FROM && TWILIO_TO) {
    try {
      const spoken = 'Urgent outreach alert. ' + title + '. Please check your Gmail now.';
      const twiml = '<Response><Say voice="Polly.Joanna" language="en-US">' + spoken.replace(/[<>&]/g, '') + '</Say></Response>';
      const resp = UrlFetchApp.fetch('https://api.twilio.com/2010-04-01/Accounts/' + TWILIO_SID.trim() + '/Calls.json', {
        method: 'post',
        headers: { 'Authorization': 'Basic ' + Utilities.base64Encode(TWILIO_SID.trim() + ':' + TWILIO_TOKEN.trim()) },
        payload: { To: TWILIO_TO.trim(), From: TWILIO_FROM.trim(), Twiml: twiml },
        muteHttpExceptions: true
      });
      const codeHttp = resp.getResponseCode();
      if (codeHttp >= 200 && codeHttp < 300) {
        results.push('direct_phone_call:ringing');
      } else {
        let detail = 'http_' + codeHttp;
        try {
          const parsed = JSON.parse(resp.getContentText());
          if (parsed && parsed.message) detail = parsed.message.slice(0, 90);
        } catch (parseErr) {}
        results.push('direct_phone_call:err (' + detail + ')');
      }
    } catch (e) { results.push('direct_phone_call:err'); }
  }

  // 2. FREE Telegram Voice Call via CallMeBot
  if (TELEGRAM_CALL_USER && TELEGRAM_CALL_USER.trim()) {
    try {
      const userClean = TELEGRAM_CALL_USER.trim().replace(/\s+/g, '');
      const spokenText = (title + '. ' + message)
        .replace(/[^\w\s.,!?@:'-]/g, ' ')
        .replace(/\s+/g, ' ')
        .trim()
        .slice(0, 235);
      const url = 'https://api.callmebot.com/start.php?user=' + encodeURIComponent(userClean) +
        '&text=' + encodeURIComponent(spokenText) +
        '&lang=en-US-Standard-B&rpt=2&cc=yes';
      const resp = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
      const code = resp.getResponseCode();
      results.push(code >= 200 && code < 300 ? 'telegram_call:ok' : 'telegram_call:http_' + code);
    } catch (e) { results.push('telegram_call:err'); }
  }

  // 3. WhatsApp Message Alert via CallMeBot
  if (WHATSAPP_PHONE && CALLMEBOT_API_KEY) {
    try {
      const text = encodeURIComponent('🔔 ' + title + '\n' + message);
      const url = 'https://api.callmebot.com/whatsapp.php?phone=' + encodeURIComponent(WHATSAPP_PHONE) +
        '&text=' + text + '&apikey=' + encodeURIComponent(CALLMEBOT_API_KEY);
      UrlFetchApp.fetch(url, { muteHttpExceptions: true });
      results.push('whatsapp:ok');
    } catch (e) { results.push('whatsapp:err'); }
  }

  // 4. Max-Priority Mobile Push Alarm via ntfy.sh
  if (NTFY_TOPIC) {
    try {
      UrlFetchApp.fetch('https://ntfy.sh/' + encodeURIComponent(NTFY_TOPIC), {
        method: 'post',
        payload: message,
        headers: { 'Title': title, 'Priority': 'urgent', 'Tags': 'telephone_receiver,rotating_light' },
        muteHttpExceptions: true
      });
      results.push('ntfy:ok');
    } catch (e) { results.push('ntfy:err'); }
  }

  return results;
}

/**
 * Set a 5-minute Time-driven Trigger on this function in Apps Script!
 * Runs 24/7 even when your laptop is off and alerts your phone immediately on new Meeting replies.
 */
function checkMeetingsAndAlert() {
  const props = PropertiesService.getScriptProperties();
  const alertedRaw = props.getProperty('ALERTED_MEETING_IDS') || '[]';
  let alerted = [];
  try { alerted = JSON.parse(alertedRaw); } catch (e) {}
  const alertedSet = {};
  alerted.forEach(function(id) { alertedSet[id] = true; });

  const myEmail = Session.getActiveUser().getEmail() || '';
  const docInfo = parseDocLeads(false);
  const replies = getRecentLeadReplies(docInfo.allDocEmails, myEmail);
  let changed = false;

  for (let i = 0; i < replies.length; i++) {
    const r = replies[i];
    if (r.category === 'Meeting' && !alertedSet[r.msgId]) {
      dispatchUrgentAlert('Client Meeting Request: ' + r.title, r.sender + ' — ' + r.body);
      alerted.push(r.msgId);
      alertedSet[r.msgId] = true;
      changed = true;
    }
  }

  if (changed) {
    props.setProperty('ALERTED_MEETING_IDS', JSON.stringify(alerted.slice(-100)));
  }
}

function doGet(e) {
  try {
    const token = (e && e.parameter && e.parameter.token) ? e.parameter.token : '';
    if (!isAuthorized(token)) {
      return jsonResponse({ error: 'Unauthorized: check API_SECRET in Code.gs and Connect settings.' });
    }

    const myEmail = Session.getActiveUser().getEmail() || '';
    const force = Boolean(e && e.parameter && e.parameter.force === '1');
    const drafts = getLeadDrafts();
    const sentThreads = GmailApp.search('in:sent newer_than:30d', 0, 250);
    const docInfo = parseDocLeads(force);
    const replyBriefs = getRecentLeadReplies(docInfo.allDocEmails, myEmail);
    const bounces = getBounceAlerts();
    const geminiBriefs = getGeminiBriefs();
    const followUpsDue = countFollowUpsDue();
    const alertLabel = getAlertBadgeLabel();

    const briefs = [].concat(replyBriefs, geminiBriefs, bounces);
    if (docInfo.newLeadsCount > 0) {
      const previewList = docInfo.newLeads
        .slice(-5)
        .map(function(item) { return '#' + item.number + ' ' + item.summary; })
        .join(' · ');
      briefs.unshift({
        id: 'newleads-' + docInfo.docTotalLeads,
        date: Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'MMM d, h:mm a'),
        category: 'New Leads',
        sender: 'Google Doc',
        title: docInfo.newLeadsCount + ' New Lead(s) Added',
        body: previewList || ('Doc now has ' + docInfo.docTotalLeads + ' leads total.'),
        unread: true
      });
    }

    return jsonResponse({
      ok: true,
      accountEmail: myEmail,
      totalDrafts: drafts.length,
      totalSent: sentThreads.length,
      docTotalLeads: docInfo.docTotalLeads,
      newLeadsCount: docInfo.newLeadsCount,
      bouncesCount: bounces.length,
      followUpsDue: followUpsDue,
      alertsConfigured: Boolean(alertLabel),
      alertLabel: alertLabel,
      drafts: drafts,
      briefs: briefs,
      syncedAt: new Date().toISOString()
    });
  } catch (err) {
    return jsonResponse({ error: String(err) });
  }
}

function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const payload = JSON.parse(raw);

    if (!isAuthorized(payload.token)) {
      return jsonResponse({ error: 'Unauthorized: check API_SECRET in Code.gs and Connect settings.' });
    }

    if (payload.action === 'testAlert') {
      const channels = dispatchUrgentAlert(
        'Test Meeting Alert from Outreach',
        'Test successful. Whenever a client replies asking for a meeting, your phone will ring right away.'
      );
      return jsonResponse({
        ok: true,
        channels: channels,
        message: channels.length
          ? 'Alert dispatched via: ' + channels.join(', ')
          : 'No alert channel configured yet in Code.gs (add Twilio or Telegram keys first).'
      });
    }

    if (payload.action === 'createDrafts') {
      const items = Array.isArray(payload.drafts) ? payload.drafts.slice(0, 25) : [];
      const created = [];
      for (let i = 0; i < items.length; i++) {
        const it = items[i];
        if (!it || !it.to || !it.subject || !it.body) continue;
        try {
          const d = GmailApp.createDraft(String(it.to).trim(), String(it.subject).trim(), String(it.body).trim());
          created.push({ draftId: d.getId(), to: String(it.to).trim() });
        } catch (ce) {}
      }
      return jsonResponse({ ok: true, createdCount: created.length, created: created });
    }

    if (payload.action !== 'sendBatch') {
      return jsonResponse({ error: 'Unsupported action: ' + payload.action });
    }

    const targetIds = {};
    const targetEmails = {};
    (payload.draftIds || []).forEach(function(id) { if (id) targetIds[id] = true; });
    (payload.emails || []).forEach(function(em) { if (em) targetEmails[String(em).toLowerCase().trim()] = true; });
    const hasExplicitTargets = Object.keys(targetIds).length > 0 || Object.keys(targetEmails).length > 0;
    const countLimit = (!hasExplicitTargets && payload.count) ? parseInt(payload.count, 10) : 0;

    const cutoffMs = getDraftCutoffMs();
    const allDrafts = GmailApp.getDrafts();
    const sentEmails = [];
    const failedEmails = [];
    let remainingLeadDrafts = 0;

    for (let i = 0; i < allDrafts.length; i++) {
      const draft = allDrafts[i];
      const msg = draft.getMessage();
      const msgDate = msg.getDate();
      const to = (msg.getTo() || '').trim();
      if (!to || !msgDate || msgDate.getTime() < cutoffMs) continue;

      const draftId = draft.getId();
      const matched = hasExplicitTargets
        ? Boolean(targetIds[draftId] || targetEmails[to.toLowerCase()])
        : (sentEmails.length < countLimit);

      if (matched) {
        try {
          draft.send();
          sentEmails.push(to);
        } catch (sendErr) {
          failedEmails.push({ email: to, error: String(sendErr) });
          remainingLeadDrafts++;
        }
      } else {
        remainingLeadDrafts++;
      }
    }

    return jsonResponse({
      ok: true,
      sentCount: sentEmails.length,
      sentEmails: sentEmails,
      failedEmails: failedEmails,
      remainingDrafts: remainingLeadDrafts
    });
  } catch (err) {
    return jsonResponse({ error: String(err) });
  }
}
