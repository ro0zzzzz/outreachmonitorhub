/**
 * Outreach — Fast, Quota-Safe Real-Time Gmail, Doc, Bounce, Brief & Instant Phone Call Alert Bridge
 *
 * SETUP (2 Minutes):
 * 1. Open https://script.google.com under rahanul052@gmail.com -> paste this file into Code.gs.
 * 2. Set API_SECRET below to your private passphrase (same token as Connect tab).
 * 3. Click Deploy -> Manage deployments -> Edit (pencil icon) -> Version: New version -> Deploy.
 *    (Or New deployment -> Web app -> Execute as: Me, Who has access: Anyone).
 * 4. OPTIONAL 24/7 INSTANT CALLS EVEN WHEN LAPTOP IS OFF:
 *    In Apps Script left menu -> Triggers (clock icon) -> Add Trigger:
 *    - Function: checkMeetingsAndAlert
 *    - Event source: Time-driven -> Minutes timer -> Every 15 minutes -> Save.
 */

const API_SECRET = 'CHANGE_THIS_TO_YOUR_SECRET_TOKEN';
const DOC_ID = '1LYxdLrOM8QylD29Z-Is7TTRINHBtzd2daz0OqTVd0G8';
const BASELINE_LEAD_COUNT = 200;
const DRAFT_CUTOFF_MS = new Date('2026-12-18T00:00:00Z').getTime();

// Cache durations (seconds) — protects your 20,000/day GmailApp free quota
const SYNC_CACHE_KEY = 'sync_payload_v3';
const SYNC_CACHE_TTL_SEC = 300;   // 5 minutes for full sync response
const DOC_CACHE_KEY = 'doc_leads_v3';
const DOC_CACHE_TTL_SEC = 600;    // 10 minutes for Google Doc lead parsing

// --- #1 DIRECT SIM / MOBILE PHONE CALL via Twilio (Calls +8801871554448 directly, no internet/app needed) ---
const TWILIO_SID = '';            // e.g. 'ACxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxx'
const TWILIO_TOKEN = '';          // Your Twilio Auth Token
const TWILIO_FROM = '';           // Your Twilio From Number (e.g. '+1XXXXXXXXXX')
const TWILIO_TO = '+8801871554448'; // Your BD mobile number (pre-filled)

// --- Optional Backup Channels (leave blank if you only want direct SIM calls) ---
const TELEGRAM_CALL_USER = '';
const WHATSAPP_PHONE = '';
const CALLMEBOT_API_KEY = '';
const NTFY_TOPIC = '';

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function isAuthorized(token) {
  if (!API_SECRET || API_SECRET === 'CHANGE_THIS_TO_YOUR_SECRET_TOKEN') return false;
  return Boolean(token && token === API_SECRET);
}

function extractBusinessFromSubject(subject, fallbackEmail) {
  if (!subject) return fallbackEmail || 'Lead';
  return subject
    .trim()
    .replace(/^Re:\s*/i, '')
    .replace(/^Reels for\s+/i, '')
    .replace(/^A video idea for\s+/i, '')
    .replace(/^A reel idea for\s+/i, '')
    .replace(/\s+on video$/i, '')
    .trim() || fallbackEmail || 'Lead';
}

function getLeadDrafts() {
  const allDrafts = GmailApp.getDrafts();
  const leadDrafts = [];

  for (let i = 0; i < allDrafts.length; i++) {
    const draft = allDrafts[i];
    const msg = draft.getMessage();
    const msgDate = msg.getDate();
    if (!msgDate || msgDate.getTime() < DRAFT_CUTOFF_MS) continue;

    const to = (msg.getTo() || '').trim();
    if (!to) continue;

    const subject = (msg.getSubject() || '').trim();
    // Only fetch plain body snippets for the top 20 drafts to minimize GmailApp RPCs & keep cache small
    const snippet = leadDrafts.length < 20
      ? (msg.getPlainBody() || '').replace(/\s+/g, ' ').trim().slice(0, 140)
      : '';

    leadDrafts.push({
      draftId: draft.getId(),
      to: to,
      subject: subject,
      business: extractBusinessFromSubject(subject, to),
      snippet: snippet,
      date: Utilities.formatDate(msgDate, 'Asia/Dhaka', 'MMM d, h:mm a')
    });
  }
  return leadDrafts;
}

function parseDocLeads(forceRefresh) {
  const cache = CacheService.getScriptCache();
  if (!forceRefresh) {
    const cached = cache.get(DOC_CACHE_KEY);
    if (cached) {
      try { return JSON.parse(cached); } catch (e) {}
    }
  }

  const result = { docTotalLeads: BASELINE_LEAD_COUNT, newLeadsCount: 0, newLeads: [], allDocEmails: {} };
  try {
    const bodyText = DocumentApp.openById(DOC_ID).getBody().getText() || '';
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
    try { cache.put(DOC_CACHE_KEY, JSON.stringify(result), DOC_CACHE_TTL_SEC); } catch (e) {}
  } catch (err) {
    result.docError = String(err);
  }
  return result;
}

function getRecentLeadReplies(allDocEmails, maxThreads, lookbackDays) {
  const replies = [];
  const limit = maxThreads || 20;
  const days = lookbackDays || 14;
  const threads = GmailApp.search('in:inbox -from:me newer_than:' + days + 'd', 0, limit);

  for (let i = 0; i < threads.length; i++) {
    const thread = threads[i];
    const messages = thread.getMessages();
    const lastMsg = messages[messages.length - 1];
    const fromRaw = (lastMsg.getFrom() || '').toLowerCase();
    if (/mailer-daemon|postmaster/i.test(fromRaw)) continue;

    const emailMatch = fromRaw.match(/[a-z0-9._%+-]+@[a-z0-9.-]+\.[a-z]{2,}/);
    const senderEmail = emailMatch ? emailMatch[0] : '';
    const subject = (lastMsg.getSubject() || '').trim();

    const isOutreachReply = Boolean(
      (senderEmail && allDocEmails[senderEmail]) ||
      /reels for|on video|video idea for|reel idea for/i.test(subject)
    );
    if (!isOutreachReply) continue;

    const plainBody = (lastMsg.getPlainBody() || '').replace(/\s+/g, ' ').trim();
    const snippet = plainBody.slice(0, 220);
    const lowerBody = snippet.toLowerCase();

    let category = 'Handled Reply';
    if (/\b(no|not interested|unsubscribe|stop emailing|remove me)\b/i.test(lowerBody) && plainBody.length < 180) {
      category = 'Opt-out';
    } else if (/\b(call|meeting|zoom|google meet|calendly|schedule|book|15[- ]?min|available|tuesday|wednesday|thursday|friday|monday|tomorrow|time works|now|today)\b/i.test(lowerBody)) {
      category = 'Meeting';
    }

    replies.push({
      id: 'reply-' + lastMsg.getId(),
      msgId: lastMsg.getId(),
      date: Utilities.formatDate(lastMsg.getDate(), 'Asia/Dhaka', 'MMM d, h:mm a') + ' BDT',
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
  const threads = GmailApp.search('(from:mailer-daemon OR subject:"Delivery Status Notification") newer_than:14d', 0, 15);
  return threads.map(function(t) {
    const msgs = t.getMessages();
    const msg = msgs[msgs.length - 1];
    const body = (msg.getPlainBody() || '').replace(/\s+/g, ' ').trim();
    const failedEmail = (body.match(/[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}/) || ['Unknown'])[0];
    return {
      id: 'bounce-' + msg.getId(),
      date: Utilities.formatDate(msg.getDate(), 'Asia/Dhaka', 'MMM d, h:mm a') + ' BDT',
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
  const threads = GmailApp.search('(label:Gemini-Brief OR subject:"[Gemini Brief]") newer_than:14d', 0, 10);
  return threads.map(function(t) {
    const msgs = t.getMessages();
    const msg = msgs[msgs.length - 1];
    return {
      id: 'gbrief-' + msg.getId(),
      date: Utilities.formatDate(msg.getDate(), 'Asia/Dhaka', 'MMM d, h:mm a') + ' BDT',
      category: 'Gemini Brief',
      sender: 'Gemini',
      title: (msg.getSubject() || 'Gemini Brief').replace(/^\[Gemini Brief\]\s*/i, ''),
      body: (msg.getPlainBody() || '').replace(/\s+/g, ' ').trim().slice(0, 220),
      unread: t.isUnread(),
      threadUrl: 'https://mail.google.com/mail/u/0/#inbox/' + t.getId()
    };
  });
}

function countFollowUpsDue() {
  const threads = GmailApp.search(
    'in:sent ("Reels for" OR "on video" OR "video idea for" OR "reel idea for") older_than:4d newer_than:14d',
    0,
    80
  );
  let due = 0;
  for (let i = 0; i < threads.length; i++) {
    if (threads[i].getMessageCount() === 1) due++;
  }
  return due;
}

/* ---- Instant Phone Call / WhatsApp / Push Alert Dispatcher ---- */
function dispatchUrgentAlert(title, message) {
  const results = [];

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

  if (WHATSAPP_PHONE && CALLMEBOT_API_KEY) {
    try {
      const text = encodeURIComponent('🔔 ' + title + '\n' + message);
      const url = 'https://api.callmebot.com/whatsapp.php?phone=' + encodeURIComponent(WHATSAPP_PHONE) +
        '&text=' + text + '&apikey=' + encodeURIComponent(CALLMEBOT_API_KEY);
      UrlFetchApp.fetch(url, { muteHttpExceptions: true });
      results.push('whatsapp:ok');
    } catch (e) { results.push('whatsapp:err'); }
  }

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

  return results;
}

/**
 * Set a 15-minute Time-driven Trigger on this function in Apps Script (keeps daily Gmail quota tiny).
 */
function checkMeetingsAndAlert() {
  const props = PropertiesService.getScriptProperties();
  const alertedRaw = props.getProperty('ALERTED_MEETING_IDS') || '[]';
  let alerted = [];
  try { alerted = JSON.parse(alertedRaw); } catch (e) {}
  const alertedSet = {};
  alerted.forEach(function(id) { alertedSet[id] = true; });

  const docInfo = parseDocLeads(false);
  const replies = getRecentLeadReplies(docInfo.allDocEmails, 15, 3);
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

    const force = Boolean(e && e.parameter && e.parameter.force === '1');
    const cache = CacheService.getScriptCache();

    // Serve cached sync payload for 5 minutes unless force=1 (saves ~95% of GmailApp quota)
    if (!force) {
      const cachedSync = cache.get(SYNC_CACHE_KEY);
      if (cachedSync) {
        return ContentService
          .createTextOutput(cachedSync)
          .setMimeType(ContentService.MimeType.JSON);
      }
    }

    const drafts = getLeadDrafts();
    const sentThreads = GmailApp.search('in:sent', 0, 250);
    const docInfo = parseDocLeads(force);
    const replyBriefs = getRecentLeadReplies(docInfo.allDocEmails, 20, 14);
    const bounces = getBounceAlerts();
    const geminiBriefs = getGeminiBriefs();
    const followUpsDue = countFollowUpsDue();

    const briefs = [].concat(replyBriefs, geminiBriefs, bounces);
    if (docInfo.newLeadsCount > 0) {
      const previewList = docInfo.newLeads
        .slice(-5)
        .map(function(item) { return '#' + item.number + ' ' + item.summary; })
        .join(' · ');
      briefs.unshift({
        id: 'newleads-' + docInfo.docTotalLeads,
        date: Utilities.formatDate(new Date(), 'Asia/Dhaka', 'MMM d, h:mm a') + ' BDT',
        category: 'New Leads',
        sender: 'Google Doc',
        title: docInfo.newLeadsCount + ' New Lead(s) Added After #200',
        body: previewList || ('Doc now has ' + docInfo.docTotalLeads + ' leads total.'),
        unread: true
      });
    }

    const payloadObj = {
      ok: true,
      totalDrafts: drafts.length,
      totalSent: sentThreads.length,
      docTotalLeads: docInfo.docTotalLeads,
      newLeadsCount: docInfo.newLeadsCount,
      bouncesCount: bounces.length,
      followUpsDue: followUpsDue,
      alertsConfigured: Boolean(
        (TELEGRAM_CALL_USER && TELEGRAM_CALL_USER.trim()) ||
        (WHATSAPP_PHONE && CALLMEBOT_API_KEY) ||
        NTFY_TOPIC ||
        (TWILIO_SID && TWILIO_TO)
      ),
      drafts: drafts,
      briefs: briefs,
      syncedAt: new Date().toISOString()
    };

    const payloadJson = JSON.stringify(payloadObj);
    // CacheService max value size is 100 KB; cache safely when under 95 KB
    if (payloadJson.length < 95000) {
      try { cache.put(SYNC_CACHE_KEY, payloadJson, SYNC_CACHE_TTL_SEC); } catch (cacheErr) {}
    }

    return ContentService
      .createTextOutput(payloadJson)
      .setMimeType(ContentService.MimeType.JSON);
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
          ? 'Call/Alert dispatched via: ' + channels.join(', ')
          : 'Add TWILIO_SID, TWILIO_TOKEN & TWILIO_FROM in Code.gs to ring +8801871554448 directly.'
      });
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

    const allDrafts = GmailApp.getDrafts();
    const sentEmails = [];
    const failedEmails = [];
    let remainingLeadDrafts = 0;

    for (let i = 0; i < allDrafts.length; i++) {
      const draft = allDrafts[i];
      const msg = draft.getMessage();
      const msgDate = msg.getDate();
      const to = (msg.getTo() || '').trim();
      if (!to || !msgDate || msgDate.getTime() < DRAFT_CUTOFF_MS) continue;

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

    // Clear cached sync payload so next refresh shows updated counts immediately
    try { CacheService.getScriptCache().remove(SYNC_CACHE_KEY); } catch (e) {}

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
