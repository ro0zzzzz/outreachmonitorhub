/**
 * Outreach — Fast Real-Time Gmail & Google Doc Bridge
 * Deploy as a Google Apps Script Web App under rahanul052@gmail.com:
 *   1. Open https://script.google.com -> New project -> paste this file as Code.gs
 *   2. Replace API_SECRET below with your own strong secret string
 *   3. Click Deploy -> New deployment -> Web app
 *      - Execute as: Me (rahanul052@gmail.com)
 *      - Who has access: Anyone
 *   4. Authorize Gmail + Google Docs permissions, copy the Web App URL,
 *      and paste both URL & API_SECRET into Outreach -> Connect.
 */

const API_SECRET = 'CHANGE_THIS_TO_YOUR_SECRET_TOKEN';
const DOC_ID = '1LYxdLrOM8QylD29Z-Is7TTRINHBtzd2daz0OqTVd0G8';
const BASELINE_LEAD_COUNT = 200;
const DRAFT_CUTOFF_MS = new Date('2026-12-18T00:00:00Z').getTime();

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
    .replace(/\s+on video$/i, '')
    .trim() || fallbackEmail || 'Lead';
}

function getLeadDrafts() {
  const allDrafts = GmailApp.getDrafts();
  const leadDrafts = [];

  for (let i = 0; i < allDrafts.length; i++) {
    const draft = allDrafts[i];
    const msg = draft.getMessage();
    const to = (msg.getTo() || '').trim();
    const msgDate = msg.getDate();

    // Skip the 23 older non-lead/blank drafts created before Dec 18, 2026
    if (!to || !msgDate || msgDate.getTime() < DRAFT_CUTOFF_MS) continue;

    const subject = (msg.getSubject() || '').trim();
    // Only extract plain body preview for first 40 drafts to keep sync ultra-fast
    const snippet = leadDrafts.length < 40
      ? (msg.getPlainBody() || '').trim().slice(0, 260)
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
    const cached = cache.get('doc_leads_v1');
    if (cached) {
      try { return JSON.parse(cached); } catch (e) {}
    }
  }

  const result = {
    docTotalLeads: BASELINE_LEAD_COUNT,
    newLeadsCount: 0,
    newLeads: [],
    allDocEmails: {}
  };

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

    try { cache.put('doc_leads_v1', JSON.stringify(result), 120); } catch (e) {}
  } catch (err) {
    result.docError = String(err);
  }

  return result;
}

function getRecentLeadReplies(allDocEmails) {
  const replies = [];
  const threads = GmailApp.search('in:inbox -from:me newer_than:14d', 0, 35);

  for (let i = 0; i < threads.length; i++) {
    const thread = threads[i];
    const messages = thread.getMessages();
    const lastMsg = messages[messages.length - 1];
    const fromRaw = (lastMsg.getFrom() || '').toLowerCase();
    const emailMatch = fromRaw.match(/[a-z0-9._%+-]+@[a-z0-9.-]+\.[a-z]{2,}/);
    const senderEmail = emailMatch ? emailMatch[0] : '';
    const subject = (lastMsg.getSubject() || '').trim();

    const isOutreachReply = Boolean(
      (senderEmail && allDocEmails[senderEmail]) ||
      /reels for|on video|video idea for/i.test(subject)
    );
    if (!isOutreachReply) continue;

    const plainBody = (lastMsg.getPlainBody() || '').replace(/\s+/g, ' ').trim();
    const snippet = plainBody.slice(0, 220);
    const lowerBody = snippet.toLowerCase();

    let category = 'Handled Reply';
    if (/\b(no|not interested|unsubscribe|stop emailing|remove me)\b/i.test(lowerBody) && plainBody.length < 180) {
      category = 'Opt-out';
    } else if (/\b(call|meeting|zoom|google meet|calendly|schedule|book|15[- ]?min|available|tuesday|wednesday|thursday|friday|monday|tomorrow|time works)\b/i.test(lowerBody)) {
      category = 'Meeting';
    }

    replies.push({
      id: 'reply-' + lastMsg.getId(),
      date: Utilities.formatDate(lastMsg.getDate(), 'Asia/Dhaka', 'MMM d, h:mm a') + ' BDT',
      category: category,
      sender: lastMsg.getFrom(),
      title: subject || ('Reply from ' + senderEmail),
      body: snippet || '(Empty message body)',
      unread: thread.isUnread()
    });
  }

  return replies;
}

function doGet(e) {
  try {
    const token = (e && e.parameter && e.parameter.token) ? e.parameter.token : '';
    if (!isAuthorized(token)) {
      return jsonResponse({ error: 'Unauthorized: check API_SECRET in Code.gs and Connect settings.' });
    }

    const force = Boolean(e && e.parameter && e.parameter.force === '1');
    const drafts = getLeadDrafts();
    const sentThreads = GmailApp.search('in:sent', 0, 250);
    const docInfo = parseDocLeads(force);
    const replyBriefs = getRecentLeadReplies(docInfo.allDocEmails);

    const briefs = replyBriefs.slice();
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

    return jsonResponse({
      ok: true,
      totalDrafts: drafts.length,
      totalSent: sentThreads.length,
      docTotalLeads: docInfo.docTotalLeads,
      newLeadsCount: docInfo.newLeadsCount,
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
