/**
 * Anyana Tanza Lead Capture, Gmail Inquiry Sync & Email Automation Backend
 * - Saves Landing Page leads & synced Agent Emails to Google Sheets ('Real Estate Agent')
 * - Sends warm Taglish auto-reply to client (if email is provided)
 * - Sends instant lead summary notification to Inner SPARC Realty team
 * - Supports targeted follow-up emails, inquiry listing, and status updates
 * - Deploy as Web App: Execute as Me | Who has access: Anyone (or restricted per your setup)
 */

const SHEET_NAME = 'Real Estate Agent';
const SPREADSHEET_ID = '1_C-KCgTgS-oH-EIHotJB18ZGyL78mof9OEnkHlL_2sw';
const TIME_ZONE = 'Asia/Manila';

// Gmail query for Agent Email inquiries (adjust label/query as needed)
const AGENT_EMAIL_QUERY = 'in:inbox newer_than:30d -subject:"NEW LEAD [" -subject:"Your Anyana Tanza Discovery Request" -subject:"Maraming salamat sa iyong inquiry"';

const CONFIG = {
  COMPANY_NAME: 'Inner SPARC Realty Corp.',
  ADVISOR_NAME: 'Daisy Jane Canilang',
  PROJECT_NAME: 'Anyana Tanza',
  SENDER_DISPLAY_NAME: 'Anyana Tanza | Inner SPARC Realty',
  TEAM_NOTIFICATION_EMAILS: 'canilangdaisyjane@gmail.com',
  REPLY_TO_EMAIL: 'canilangdaisyjane@gmail.com',
  CONTACT_PHONE: '0945 608 5504',
  FACEBOOK_PAGE: 'https://www.facebook.com/',
  LANDING_PAGE_URL: 'https://anyana-tanza.vercel.app/'
};

const MODEL_TCP_MAP = {
  'Sydney - 3 Bedroom · 76 sqm': 6650000,
  'Tokyo - 4 Bedroom · 107 sqm': 7400000,
  'New York - 4 Bedroom · 130 sqm': 9600000,
  'Paris - 4 Bedroom · 187 sqm': 14500000
};

const HEADERS = [
  'Lead ID', 'Full Name', 'Email', 'Contact Number', 'Property Interest',
  'Status/Pipeline Stage', 'TCP', 'Notes', 'Date Added'
];

function getSpreadsheet_() {
  if (!SPREADSHEET_ID) throw new Error('SPREADSHEET_ID is not configured.');
  return SpreadsheetApp.openById(SPREADSHEET_ID);
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  try {
    const action = e && e.parameter && e.parameter.action ? String(e.parameter.action) : '';
    if (action === 'getInquiries') {
      const syncFirst = !(e.parameter.sync === 'false');
      const syncResult = syncFirst ? syncAgentEmails() : { imported: 0 };
      const inquiries = getAllInquiries_();
      return jsonResponse_({
        ok: true,
        sync: syncResult,
        inquiries: inquiries,
        remainingEmailQuota: MailApp.getRemainingDailyQuota()
      });
    }

    return jsonResponse_({
      ok: true,
      service: 'Anyana Tanza Lead & Email Automation Backend',
      remainingEmailQuota: MailApp.getRemainingDailyQuota()
    });
  } catch (err) {
    return jsonResponse_({
      ok: false,
      message: err && err.message ? err.message : 'Unable to load inquiries.'
    });
  }
}

function doPost(e) {
  try {
    const raw = e && e.postData && e.postData.contents ? e.postData.contents : '{}';
    const payload = JSON.parse(raw);

    let result;
    if (payload.action === 'sendFollowUp') {
      const expected = PropertiesService.getScriptProperties().getProperty('FOLLOWUP_TOKEN');
      if (!expected || String(payload.token || '') !== expected) {
        return jsonResponse_({ success: false, message: 'Not authorized.' });
      }
      result = sendFollowUpByLeadId(payload.leadId, payload);
    } else if (payload.action === 'updateStatus') {
      result = updateInquiryStatus_(payload.leadId, payload.status);
    } else if (payload.action === 'syncEmails') {
      const syncRes = syncAgentEmails();
      result = { success: true, sync: syncRes, inquiries: getAllInquiries_() };
    } else if (payload.action === 'getInquiries') {
      const syncRes = payload.sync === false ? { imported: 0 } : syncAgentEmails();
      result = { success: true, sync: syncRes, inquiries: getAllInquiries_() };
    } else {
      result = saveLead(payload);
    }

    return jsonResponse_(result);
  } catch (err) {
    return jsonResponse_({
      success: false,
      message: err && err.message ? err.message : 'Unable to process the request.'
    });
  }
}

function resolveTcp_(formData, homeModel) {
  const supplied = formData && formData.tcp !== undefined && formData.tcp !== null
    ? String(formData.tcp).trim() : '';
  if (supplied) {
    const parsed = Number(supplied.replace(/[^0-9.]/g, ''));
    if (Number.isFinite(parsed) && parsed > 0) return parsed;
  }
  return MODEL_TCP_MAP[homeModel] || 0;
}

function generateLeadId_() {
  const stamp = Utilities.formatDate(new Date(), TIME_ZONE, 'yyyyMMdd-HHmmss');
  const suffix = Math.floor(100 + Math.random() * 900);
  return 'ANY-' + stamp + '-' + suffix;
}

function safeCell_(value) {
  const text = String(value == null ? '' : value).trim();
  return /^[=+@-]/.test(text) ? "'" + text : text;
}

function escapeHtml_(str) {
  return String(str == null ? '' : str)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function formatPhp_(amount) {
  const num = Number(amount || 0);
  if (!num) return 'For Computation';
  return 'PHP ' + num.toLocaleString('en-PH');
}

function ensureSheet_() {
  const ss = getSpreadsheet_();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function parseLeadNotes_(notesText) {
  const text = String(notesText || '');
  const optionMatch = text.match(/Preferred Option:\s*([^|]+)/i);
  const financingMatch = text.match(/Financing:\s*([^|]+)/i);
  return {
    preferredOption: optionMatch ? optionMatch[1].trim() : 'Private Site Tour / Live Video Walkthrough',
    financingPath: financingMatch ? financingMatch[1].trim() : 'Pag-IBIG, Bank & In-House'
  };
}

function extractSource_(notesText, leadId) {
  const text = String(notesText || '');
  if (/Source:\s*Agent Email/i.test(text) || String(leadId || '').indexOf('GMAIL-') === 0) {
    return 'Agent Email';
  }
  return 'Landing Page';
}

function normalizeStatus_(rawStatus) {
  const s = String(rawStatus || '').trim().toLowerCase();
  if (s.indexOf('complet') !== -1 || s.indexOf('closed') !== -1 || s.indexOf('done') !== -1) {
    return 'Completed';
  }
  if (s.indexOf('repli') !== -1 || s.indexOf('contacted') !== -1 || s.indexOf('follow-up') !== -1) {
    return 'Replied';
  }
  return 'New';
}

function getAllInquiries_() {
  const sheet = ensureSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const rows = sheet.getRange(2, 1, lastRow - 1, HEADERS.length).getValues();
  const list = rows.map(function (r, idx) {
    const leadId = String(r[0] || '').trim();
    const fullName = String(r[1] || '').trim();
    const email = String(r[2] || '').trim();
    const phone = String(r[3] || '').trim();
    const propertyInterest = String(r[4] || '').trim();
    const rawStatus = String(r[5] || 'New').trim();
    const tcp = Number(r[6] || 0);
    const notes = String(r[7] || '').trim();
    const dateAdded = r[8] instanceof Date
      ? Utilities.formatDate(r[8], TIME_ZONE, 'yyyy-MM-dd HH:mm:ss')
      : String(r[8] || '').trim();

    return {
      rowIndex: idx + 2,
      leadId: leadId,
      source: extractSource_(notes, leadId),
      fullName: fullName,
      email: email,
      phone: phone,
      propertyInterest: propertyInterest,
      status: normalizeStatus_(rawStatus),
      rawStatus: rawStatus,
      tcp: tcp,
      notes: notes,
      dateAdded: dateAdded
    };
  });

  // Latest first
  return list.reverse();
}

function updateInquiryStatus_(leadId, newStatus) {
  const targetId = String(leadId || '').trim();
  const allowed = { New: 'New', Replied: 'Replied', Completed: 'Completed' };
  const cleanStatus = allowed[String(newStatus || '').trim()];

  if (!targetId) return { success: false, message: 'Lead ID is required.' };
  if (!cleanStatus) return { success: false, message: 'Invalid status. Use New, Replied, or Completed.' };

  const lock = LockService.getScriptLock();
  let locked = false;
  try {
    locked = lock.tryLock(10000);
    if (!locked) return { success: false, message: 'Service busy. Try again.' };

    const sheet = ensureSheet_();
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return { success: false, message: 'No rows found.' };

    const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (let i = 0; i < ids.length; i++) {
      if (String(ids[i][0] || '').trim() === targetId) {
        const rowNum = i + 2;
        sheet.getRange(rowNum, 6).setValue(cleanStatus);
        return { success: true, leadId: targetId, status: cleanStatus };
      }
    }
    return { success: false, message: 'Lead ID not found: ' + targetId };
  } finally {
    if (locked) lock.releaseLock();
  }
}

/**
 * Syncs incoming Agent Email inquiries from Gmail into 'Real Estate Agent'.
 * Safe to run via time-driven trigger (e.g., every 10-15 mins) or on dashboard load.
 */
function syncAgentEmails() {
  const lock = LockService.getScriptLock();
  let locked = false;
  try {
    locked = lock.tryLock(10000);
    if (!locked) return { imported: 0, skipped: 0, message: 'Lock busy' };

    const sheet = ensureSheet_();
    const existingIds = new Set();
    const lastRow = sheet.getLastRow();
    if (lastRow >= 2) {
      const idVals = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
      for (let i = 0; i < idVals.length; i++) {
        const val = String(idVals[i][0] || '').trim();
        if (val) existingIds.add(val);
      }
    }

    const threads = GmailApp.search(AGENT_EMAIL_QUERY, 0, 25);
    let imported = 0;
    let skipped = 0;

    for (let t = 0; t < threads.length; t++) {
      const messages = threads[t].getMessages();
      for (let m = 0; m < messages.length; m++) {
        const msg = messages[m];
        if (msg.isDraft()) continue;

        const msgId = msg.getId();
        const leadId = 'GMAIL-' + msgId;
        if (existingIds.has(leadId)) {
          skipped++;
          continue;
        }

        const fromRaw = String(msg.getFrom() || '').trim();
        // Skip self-sent team alerts if any
        if (fromRaw.toLowerCase().indexOf(CONFIG.TEAM_NOTIFICATION_EMAILS.toLowerCase()) !== -1) {
          skipped++;
          continue;
        }

        const emailMatch = fromRaw.match(/<([^>]+)>/);
        const senderEmail = emailMatch ? emailMatch[1].trim() : fromRaw.replace(/"/g, '').trim();
        const senderName = fromRaw.replace(/<[^>]+>/, '').replace(/"/g, '').trim() || senderEmail || 'Email Sender';

        const subject = String(msg.getSubject() || '(No Subject)').trim();
        const plainBody = String(msg.getPlainBody() || '').replace(/\s+/g, ' ').trim();
        const preview = plainBody.slice(0, 600);

        // Optional phone number extraction if present in email body
        const phoneMatch = plainBody.match(/(?:\+63|0)9\d{2}[\s-]?\d{3}[\s-]?\d{4}/);
        const phone = phoneMatch ? phoneMatch[0].trim() : '';

        const receivedDate = Utilities.formatDate(msg.getDate(), TIME_ZONE, 'yyyy-MM-dd HH:mm:ss');
        const notes = [
          'Source: Agent Email',
          'Subject: ' + subject,
          preview ? 'Message: ' + preview : ''
        ].filter(Boolean).join(' | ').slice(0, 2500);

        sheet.appendRow([
          leadId,
          safeCell_(senderName),
          safeCell_(senderEmail),
          safeCell_(phone),
          safeCell_(CONFIG.PROJECT_NAME + ' (Email Inquiry)'),
          'New',
          0,
          safeCell_(notes),
          receivedDate
        ]);

        existingIds.add(leadId);
        imported++;
      }
    }

    return { imported: imported, skipped: skipped };
  } finally {
    if (locked) lock.releaseLock();
  }
}

function saveLead(formData, options) {
  const opts = options || {};
  const lock = LockService.getScriptLock();
  let locked = false;
  try {
    locked = lock.tryLock(10000);
    if (!locked) {
      return { success: false, message: 'The inquiry service is busy. Please try again in a moment.' };
    }

    const data = formData || {};
    if (String(data.website_url || '').trim()) {
      return { success: true, leadId: '', emailSent: false, message: 'Thank you. Your request has been received.' };
    }

    const fullName = String(data.fullName || '').trim();
    const email = String(data.email || '').trim();
    const phone = String(data.phone || '').trim();
    const propertyInterest = String(data.propertyInterest || 'Anyana Tanza - Antel Land Township').trim();
    const homeModel = String(data.model || 'Tokyo - 4 Bedroom · 107 sqm').trim();
    const preferredOption = String(data.tourType || 'In-Person Site Tour').trim();
    const financingPath = String(data.financing || 'Pag-IBIG, Bank & In-House').trim();
    const rawNotes = String(data.notes || '').trim();

    if (!fullName || (!phone && !email)) {
      return { success: false, message: 'Please provide your name and at least one contact method.' };
    }
    if (fullName.length > 120 || email.length > 160 || phone.length > 50 || homeModel.length > 160) {
      return { success: false, message: 'One or more fields are too long. Please review your details.' };
    }
    if (email && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
      return { success: false, message: 'Please enter a valid email address.' };
    }

    const sheet = ensureSheet_();
    const leadId = generateLeadId_();
    const dateAdded = Utilities.formatDate(new Date(), TIME_ZONE, 'yyyy-MM-dd HH:mm:ss');
    const readableTimestamp = Utilities.formatDate(new Date(), TIME_ZONE, 'MMMM dd, yyyy hh:mm a');
    const tcpValue = resolveTcp_(data, homeModel);

    const formattedNotes = [
      'Source: Landing Page',
      'Property: ' + propertyInterest,
      'Preferred Option: ' + preferredOption,
      'Financing: ' + financingPath,
      rawNotes ? 'Notes / Preferred Date: ' + rawNotes.slice(0, 1500) : ''
    ].filter(Boolean).join(' | ').slice(0, 2500);

    sheet.appendRow([
      leadId,
      safeCell_(fullName),
      safeCell_(email),
      safeCell_(phone),
      safeCell_(homeModel),
      'New',
      tcpValue,
      safeCell_(formattedNotes),
      dateAdded
    ]);

    const leadSummary = {
      leadId: leadId,
      timestamp: readableTimestamp,
      fullName: fullName,
      email: email,
      phone: phone,
      propertyInterest: propertyInterest,
      homeModel: homeModel,
      preferredOption: preferredOption,
      financingPath: financingPath,
      notes: rawNotes || 'None specified',
      estimatedTcp: formatPhp_(tcpValue)
    };

    let emailSent = false;
    try {
      sendTeamNotificationEmail_(leadSummary);
      const cache = CacheService.getScriptCache();
      const cacheKey = email ? 'autoreply_' + Utilities.base64EncodeWebSafe(email.toLowerCase()).slice(0, 200) : '';
      if (email && !cache.get(cacheKey)) {
        sendClientAutoReplyEmail_(leadSummary);
        cache.put(cacheKey, '1', 1800);
      }
      emailSent = true;
    } catch (mailErr) {
      emailSent = false;
      console.error('Email notification error for ' + leadId + ': ' + mailErr);
      if (opts.throwOnMailError) {
        throw mailErr;
      }
    }

    return {
      success: true,
      leadId: leadId,
      emailSent: emailSent,
      message: email && emailSent
        ? 'Salamat! Your inquiry has been received. We also sent a confirmation copy to ' + email + '.'
        : 'Salamat! Your inquiry has been received. Our team will reach out to you shortly.'
    };
  } catch (err) {
    console.error('saveLead failed: ' + (err && err.stack ? err.stack : err));
    if (opts.throwOnMailError) {
      throw err;
    }
    return {
      success: false,
      message: 'We could not save your inquiry right now. Please try again or contact the sales representative directly.'
    };
  } finally {
    if (locked) lock.releaseLock();
  }
}

function sendFollowUpByLeadId(leadId, overrides) {
  const targetId = String(leadId || '').trim();
  if (!targetId) {
    return { success: false, message: 'Lead ID is required.' };
  }

  const lock = LockService.getScriptLock();
  let locked = false;
  try {
    locked = lock.tryLock(10000);
    if (!locked) {
      return { success: false, message: 'The CRM service is busy. Please try again in a moment.' };
    }

    const sheet = ensureSheet_();
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) {
      return { success: false, message: 'No leads found in ' + SHEET_NAME + '.' };
    }

    const rows = sheet.getRange(2, 1, lastRow - 1, HEADERS.length).getValues();
    let matchedRowIndex = -1;
    let rowData = null;

    for (let i = 0; i < rows.length; i++) {
      if (String(rows[i][0] || '').trim() === targetId) {
        matchedRowIndex = i + 2;
        rowData = rows[i];
        break;
      }
    }

    if (matchedRowIndex === -1) {
      return { success: false, message: 'Lead ID not found: ' + targetId };
    }

    const fullName = String(rowData[1] || '').trim();
    const email = String(rowData[2] || '').trim();
    const homeModel = String(rowData[4] || '').trim();
    const currentNotes = String(rowData[7] || '').trim();

    if (!email || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
      return {
        success: false,
        leadId: targetId,
        message: 'Lead ' + targetId + ' (' + fullName + ') does not have a valid email address.'
      };
    }

    const parsed = parseLeadNotes_(currentNotes);
    const extra = overrides || {};

    const emailResult = sendConsultativeFollowUpEmail({
      fullName: fullName,
      email: email,
      homeModel: extra.homeModel || homeModel,
      preferredOption: extra.preferredOption || parsed.preferredOption,
      financingPath: extra.financingPath || parsed.financingPath
    });

    const sentStamp = Utilities.formatDate(new Date(), TIME_ZONE, 'yyyy-MM-dd HH:mm');
    const updatedStatus = extra.newStatus || 'Replied';
    const followUpLog = '[Follow-up email sent: ' + sentStamp + ']';
    const updatedNotes = currentNotes ? currentNotes + ' | ' + followUpLog : followUpLog;

    sheet.getRange(matchedRowIndex, 6).setValue(safeCell_(updatedStatus));
    sheet.getRange(matchedRowIndex, 8).setValue(safeCell_(updatedNotes.slice(0, 2500)));

    return {
      success: true,
      leadId: targetId,
      row: matchedRowIndex,
      sentTo: emailResult.sentTo,
      subject: emailResult.subject,
      status: updatedStatus,
      message: 'Consultative follow-up email sent to ' + fullName + ' (' + email + ').'
    };
  } catch (err) {
    console.error('sendFollowUpByLeadId failed: ' + (err && err.stack ? err.stack : err));
    return {
      success: false,
      leadId: targetId,
      message: err && err.message ? err.message : 'Failed to send follow-up email.'
    };
  } finally {
    if (locked) lock.releaseLock();
  }
}

function sendClientAutoReplyEmail_(lead) {
  const firstName = lead.fullName.split(/\s+/)[0] || lead.fullName;
  const subject = 'Maraming salamat sa iyong inquiry, ' + firstName + '! (' + CONFIG.PROJECT_NAME + ')';

  const plainBody = [
    'Hi ' + lead.fullName + ',',
    '',
    'Maraming salamat sa pag-reach out sa amin! Natanggap na namin ang iyong inquiry para sa ' + lead.propertyInterest + ' (Ref: ' + lead.leadId + ').',
    '',
    'Narito ang summary ng mga detalyeng isinumite mo:',
    '- Property Interest: ' + lead.propertyInterest,
    '- Home Model: ' + lead.homeModel,
    '- Contact Number: ' + (lead.phone || 'Not provided'),
    '- Preferred Option: ' + lead.preferredOption,
    '- Financing Path: ' + lead.financingPath,
    '- Preferred Date / Notes: ' + lead.notes,
    '',
    'Ano ang susunod na mangyayari?',
    '1. Ire-review ng aming Property Specialist ang napili mong home model at financing path.',
    '2. Makikipag-ugnayan kami sa iyo within 24 hours via call, SMS, Viber/WhatsApp, o email para ibigay ang clear sample computation at i-confirm ang schedule ng iyong site tour o live video walkthrough.',
    '',
    'Walang pressure at 100% free ang consultation na ito. Kung may gusto ka pang idagdag o itanong, mag-reply ka lang directly sa email na ito.',
    '',
    'Looking forward to helping you find the right home for your family!',
    '',
    'Warm regards,',
    CONFIG.ADVISOR_NAME,
    'Real Estate Advisor | ' + CONFIG.COMPANY_NAME,
    'Mobile / Viber / WhatsApp: ' + CONFIG.CONTACT_PHONE,
    'Website: ' + CONFIG.LANDING_PAGE_URL
  ].join('\n');

  const htmlBody = `
    <div style="font-family: 'Segoe UI', Arial, sans-serif; background-color: #F6F5F0; padding: 24px 12px; color: #3A3A38;">
      <div style="max-width: 600px; margin: 0 auto; background-color: #FFFFFF; border: 1px solid #E8E6DD; border-radius: 16px; overflow: hidden;">
        <div style="background-color: #6B7A34; padding: 24px 28px; color: #FFFFFF;">
          <div style="font-size: 12px; letter-spacing: 0.08em; text-transform: uppercase; opacity: 0.85;">${escapeHtml_(CONFIG.COMPANY_NAME)}</div>
          <h1 style="margin: 6px 0 0; font-size: 22px; font-weight: 600;">Maraming salamat sa iyong inquiry, ${escapeHtml_(firstName)}!</h1>
          <div style="margin-top: 6px; font-size: 12px; opacity: 0.9;">Reference ID: <strong>${escapeHtml_(lead.leadId)}</strong></div>
        </div>

        <div style="padding: 26px 28px; font-size: 14px; line-height: 1.65;">
          <p style="margin-top: 0;">Hi <strong>${escapeHtml_(lead.fullName)}</strong>,</p>
          <p>Natanggap na namin ang iyong request para sa <strong>${escapeHtml_(lead.propertyInterest)}</strong>. Narito ang kopya ng mga detalyeng isinumite mo:</p>

          <table style="width: 100%; border-collapse: collapse; background-color: #FAF9F5; border: 1px solid #E8E6DD; border-radius: 12px; margin: 18px 0; font-size: 13px;">
            <tr>
              <td style="padding: 10px 14px; border-bottom: 1px solid #E8E6DD; color: #706F6A; width: 40%;">Property Interest</td>
              <td style="padding: 10px 14px; border-bottom: 1px solid #E8E6DD; font-weight: 600;">${escapeHtml_(lead.propertyInterest)}</td>
            </tr>
            <tr>
              <td style="padding: 10px 14px; border-bottom: 1px solid #E8E6DD; color: #706F6A;">Home Model</td>
              <td style="padding: 10px 14px; border-bottom: 1px solid #E8E6DD; font-weight: 600;">${escapeHtml_(lead.homeModel)}</td>
            </tr>
            <tr>
              <td style="padding: 10px 14px; border-bottom: 1px solid #E8E6DD; color: #706F6A;">Contact Number</td>
              <td style="padding: 10px 14px; border-bottom: 1px solid #E8E6DD; font-weight: 600;">${escapeHtml_(lead.phone || 'Not provided')}</td>
            </tr>
            <tr>
              <td style="padding: 10px 14px; border-bottom: 1px solid #E8E6DD; color: #706F6A;">Preferred Option</td>
              <td style="padding: 10px 14px; border-bottom: 1px solid #E8E6DD; font-weight: 600;">${escapeHtml_(lead.preferredOption)}</td>
            </tr>
            <tr>
              <td style="padding: 10px 14px; border-bottom: 1px solid #E8E6DD; color: #706F6A;">Financing Path</td>
              <td style="padding: 10px 14px; border-bottom: 1px solid #E8E6DD; font-weight: 600;">${escapeHtml_(lead.financingPath)}</td>
            </tr>
            <tr>
              <td style="padding: 10px 14px; color: #706F6A;">Preferred Date / Notes</td>
              <td style="padding: 10px 14px; font-weight: 600;">${escapeHtml_(lead.notes)}</td>
            </tr>
          </table>

          <div style="background-color: #F6F5F0; border-left: 4px solid #97A848; padding: 14px 16px; border-radius: 8px; margin: 18px 0;">
            <div style="font-weight: 700; color: #6B7A34; margin-bottom: 6px;">Ano ang susunod na hakbang?</div>
            <ol style="margin: 0; padding-left: 18px; font-size: 13px;">
              <li>Ire-review namin ang napili mong model at preferred financing option.</li>
              <li>Makikipag-ugnayan kami sa iyo <strong>within 24 hours</strong> para ipadala ang updated sample computation at i-coordinate ang iyong private site tour o live video walkthrough.</li>
            </ol>
          </div>

          <p>Walang hard-selling at 100% libre ang consultation na ito. Kung may karagdagang tanong ka, mag-reply ka lang sa email na ito.</p>

          <p style="margin-bottom: 4px;">Warm regards,</p>
          <p style="margin-top: 0;">
            <strong>${escapeHtml_(CONFIG.ADVISOR_NAME)}</strong><br />
            <span style="color: #706F6A; font-size: 13px;">Real Estate Advisor · ${escapeHtml_(CONFIG.COMPANY_NAME)}</span><br />
            <span style="color: #706F6A; font-size: 13px;">Mobile / Viber / WhatsApp: ${escapeHtml_(CONFIG.CONTACT_PHONE)}</span>
          </p>
        </div>

        <div style="background-color: #FAF9F5; border-top: 1px solid #E8E6DD; padding: 14px 28px; font-size: 11px; color: #706F6A;">
          Sent via ${escapeHtml_(CONFIG.PROJECT_NAME)} Official Inquiry Desk · <a href="${escapeHtml_(CONFIG.LANDING_PAGE_URL)}" style="color: #007A87; text-decoration: none;">Visit Project Page</a>
        </div>
      </div>
    </div>
  `;

  MailApp.sendEmail({
    to: lead.email,
    subject: subject,
    body: plainBody,
    htmlBody: htmlBody,
    name: CONFIG.SENDER_DISPLAY_NAME,
    replyTo: CONFIG.REPLY_TO_EMAIL
  });
}

function sendConsultativeFollowUpEmail(lead) {
  if (!lead || !lead.email) {
    throw new Error('Client email is required to send follow-up.');
  }

  const firstName = String(lead.fullName || 'Client').trim().split(/\s+/)[0];
  const modelText = lead.homeModel || 'Anyana Tanza Home Model';
  const optionText = lead.preferredOption || 'Private Site Tour / Live Video Walkthrough';
  const financingText = lead.financingPath || 'Pag-IBIG, Bank o In-House Financing';

  const subject = 'Anyana Tanza details at sample computation para sa iyo, ' + firstName;

  const plainBody = [
    'Hi ' + firstName + ',',
    '',
    'Maraming salamat ulit sa pag-reach out tungkol sa ' + CONFIG.PROJECT_NAME + ' (Antel Land Township along Antero Soriano Highway, Brgy. Sanja Mayor, Tanza, Cavite). Alam ko na malaking hakbang ang pagpili ng tamang bahay at komunidad para sa pamilya, kaya gusto kong maging malinaw, maayos, at walang pressure ang pag-usap natin.',
    '',
    'Batay sa interest mo sa ' + modelText + ', narito ang mabilis na gabay na pwede nating pag-usapan:',
    '- Community & Location: Nasa Tanza, Cavite na may access sa The ShopGrounds, clubhouse, parks, at mas madaling biyahe papuntang SM City Tanza, General Trias-Tanza Bypass Road, at CAVITEX/CALAX corridor.',
    '- Financing Path (' + financingText + '): Pwede nating i-compare ang Pag-IBIG, Bank, o In-House financing depende sa komportableng monthly budget at target timeline mo.',
    '- Walkthrough (' + optionText + '): Pwede tayong mag-schedule ng private in-person site tour o live video walkthrough kung nasa abroad o malayo ka man.',
    '',
    'Kung gusto mo, pwede kitang padalhan ng malinaw na sample computation at ilang available schedule options ngayong linggo para makita mo kung akma ito sa plano mo. Walang pilitan at walang rush.',
    '',
    'Kailan ka pinaka-komportable mag-check ng computation o mag-schedule ng quick chat? Pwede kang mag-reply dito o mag-message sa ' + CONFIG.CONTACT_PHONE + '.',
    '',
    'Warm regards,',
    CONFIG.ADVISOR_NAME,
    'Real Estate Advisor · ' + CONFIG.COMPANY_NAME,
    'Mobile / Viber / WhatsApp: ' + CONFIG.CONTACT_PHONE,
    'Page: ' + CONFIG.LANDING_PAGE_URL
  ].join('\n');

  const htmlBody = `
    <div style="font-family: 'Segoe UI', Arial, sans-serif; background-color: #F6F5F0; padding: 24px 12px; color: #3A3A38;">
      <div style="max-width: 600px; margin: 0 auto; background-color: #FFFFFF; border: 1px solid #E8E6DD; border-radius: 16px; overflow: hidden;">
        <div style="background-color: #6B7A34; padding: 22px 26px; color: #FFFFFF;">
          <div style="font-size: 11px; letter-spacing: 0.08em; text-transform: uppercase; opacity: 0.85;">${escapeHtml_(CONFIG.COMPANY_NAME)}</div>
          <h2 style="margin: 6px 0 0; font-size: 20px; font-weight: 600;">Anyana Tanza details para sa iyo, ${escapeHtml_(firstName)}</h2>
        </div>

        <div style="padding: 24px 26px; font-size: 14px; line-height: 1.65;">
          <p style="margin-top: 0;">Hi <strong>${escapeHtml_(firstName)}</strong>,</p>
          <p>Maraming salamat ulit sa pag-reach out tungkol sa <strong>${escapeHtml_(CONFIG.PROJECT_NAME)}</strong> (Antel Land Township along Antero Soriano Highway, Brgy. Sanja Mayor, Tanza, Cavite). Alam ko na malaking hakbang ang pagpili ng tamang bahay at komunidad para sa pamilya, kaya gusto kong maging malinaw, maayos, at walang pressure ang pag-usap natin.</p>

          <p>Batay sa interest mo sa <strong>${escapeHtml_(modelText)}</strong>, narito ang mabilis na gabay na pwede nating pag-usapan:</p>
          <ul style="padding-left: 18px; margin: 12px 0 18px;">
            <li style="margin-bottom: 8px;"><strong>Community &amp; Location:</strong> Nasa Tanza, Cavite na may access sa The ShopGrounds, clubhouse, parks, at mas madaling biyahe papuntang SM City Tanza, General Trias-Tanza Bypass Road, at CAVITEX/CALAX corridor.</li>
            <li style="margin-bottom: 8px;"><strong>Financing (${escapeHtml_(financingText)}):</strong> Pwede nating i-compare ang Pag-IBIG, Bank, o In-House financing depende sa komportableng monthly budget at target timeline mo.</li>
            <li><strong>Walkthrough (${escapeHtml_(optionText)}):</strong> Pwede tayong mag-schedule ng private in-person site tour o live video walkthrough kung nasa abroad o malayo ka man.</li>
          </ul>

          <p>Kung gusto mo, pwede kitang padalhan ng malinaw na <strong>sample computation</strong> at ilang available schedule options ngayong linggo para makita mo kung akma ito sa plano mo. Walang pilitan at walang rush.</p>

          <p>Kailan ka pinaka-komportable mag-check ng computation o mag-schedule ng quick chat? Pwede kang mag-reply dito o mag-message sa <strong>${escapeHtml_(CONFIG.CONTACT_PHONE)}</strong>.</p>

          <p style="margin-bottom: 4px;">Warm regards,</p>
          <p style="margin-top: 0;">
            <strong>${escapeHtml_(CONFIG.ADVISOR_NAME)}</strong><br />
            <span style="color: #706F6A; font-size: 13px;">Real Estate Advisor · ${escapeHtml_(CONFIG.COMPANY_NAME)}</span><br />
            <span style="color: #706F6A; font-size: 13px;">Mobile / Viber / WhatsApp: ${escapeHtml_(CONFIG.CONTACT_PHONE)}</span><br />
            <span style="font-size: 13px;"><a href="${escapeHtml_(CONFIG.LANDING_PAGE_URL)}" style="color: #007A87; text-decoration: none;">${escapeHtml_(CONFIG.LANDING_PAGE_URL)}</a></span>
          </p>
        </div>
      </div>
    </div>
  `;

  MailApp.sendEmail({
    to: lead.email,
    subject: subject,
    body: plainBody,
    htmlBody: htmlBody,
    name: CONFIG.SENDER_DISPLAY_NAME,
    replyTo: CONFIG.REPLY_TO_EMAIL
  });

  return { success: true, sentTo: lead.email, subject: subject };
}

function sendTeamNotificationEmail_(lead) {
  const subject = 'NEW LEAD [' + lead.leadId + ']: ' + lead.fullName + ' — ' + lead.homeModel;
  const sheetUrl = 'https://docs.google.com/spreadsheets/d/' + SPREADSHEET_ID + '/edit';

  const plainBody = [
    'NEW INQUIRY RECEIVED (' + CONFIG.PROJECT_NAME + ')',
    'Lead ID: ' + lead.leadId,
    'Date & Time: ' + lead.timestamp,
    '',
    'CUSTOMER DETAILS:',
    '- Full Name: ' + lead.fullName,
    '- Email Address: ' + (lead.email || 'Not provided'),
    '- Contact Number: ' + (lead.phone || 'Not provided'),
    '- Property Interest: ' + lead.propertyInterest,
    '- Home Model: ' + lead.homeModel,
    '- Indicative TCP: ' + lead.estimatedTcp,
    '- Preferred Option: ' + lead.preferredOption,
    '- Financing Path: ' + lead.financingPath,
    '- Notes / Preferred Date: ' + lead.notes,
    '',
    'CRM Tracker Link: ' + sheetUrl,
    'Action Needed: Follow up within 15–30 minutes while inquiry intent is fresh.'
  ].join('\n');

  const htmlBody = `
    <div style="font-family: 'Segoe UI', Arial, sans-serif; background-color: #F6F5F0; padding: 20px 12px; color: #3A3A38;">
      <div style="max-width: 600px; margin: 0 auto; background-color: #FFFFFF; border: 1px solid #E8E6DD; border-radius: 14px; overflow: hidden;">
        <div style="background-color: #007A87; padding: 18px 24px; color: #FFFFFF;">
          <div style="font-size: 11px; text-transform: uppercase; letter-spacing: 0.08em; opacity: 0.85;">Inner SPARC Realty CRM Alert</div>
          <h2 style="margin: 4px 0 0; font-size: 19px;">New Landing Page Inquiry: ${escapeHtml_(lead.fullName)}</h2>
          <div style="font-size: 12px; margin-top: 4px; opacity: 0.9;">${escapeHtml_(lead.timestamp)} · ID: <strong>${escapeHtml_(lead.leadId)}</strong></div>
        </div>

        <div style="padding: 22px 24px; font-size: 13px;">
          <table style="width: 100%; border-collapse: collapse; border: 1px solid #E8E6DD;">
            <tr>
              <td style="padding: 9px 12px; background-color: #FAF9F5; border-bottom: 1px solid #E8E6DD; color: #706F6A; width: 38%;">Full Name</td>
              <td style="padding: 9px 12px; border-bottom: 1px solid #E8E6DD; font-weight: 700;">${escapeHtml_(lead.fullName)}</td>
            </tr>
            <tr>
              <td style="padding: 9px 12px; background-color: #FAF9F5; border-bottom: 1px solid #E8E6DD; color: #706F6A;">Contact Number</td>
              <td style="padding: 9px 12px; border-bottom: 1px solid #E8E6DD; font-weight: 700;">${escapeHtml_(lead.phone || 'Not provided')}</td>
            </tr>
            <tr>
              <td style="padding: 9px 12px; background-color: #FAF9F5; border-bottom: 1px solid #E8E6DD; color: #706F6A;">Email Address</td>
              <td style="padding: 9px 12px; border-bottom: 1px solid #E8E6DD; font-weight: 600;">${escapeHtml_(lead.email || 'Not provided')}</td>
            </tr>
            <tr>
              <td style="padding: 9px 12px; background-color: #FAF9F5; border-bottom: 1px solid #E8E6DD; color: #706F6A;">Property Interest</td>
              <td style="padding: 9px 12px; border-bottom: 1px solid #E8E6DD; font-weight: 600;">${escapeHtml_(lead.propertyInterest)}</td>
            </tr>
            <tr>
              <td style="padding: 9px 12px; background-color: #FAF9F5; border-bottom: 1px solid #E8E6DD; color: #706F6A;">Home Model</td>
              <td style="padding: 9px 12px; border-bottom: 1px solid #E8E6DD; font-weight: 700; color: #6B7A34;">${escapeHtml_(lead.homeModel)} (${escapeHtml_(lead.estimatedTcp)})</td>
            </tr>
            <tr>
              <td style="padding: 9px 12px; background-color: #FAF9F5; border-bottom: 1px solid #E8E6DD; color: #706F6A;">Preferred Option</td>
              <td style="padding: 9px 12px; border-bottom: 1px solid #E8E6DD; font-weight: 600;">${escapeHtml_(lead.preferredOption)}</td>
            </tr>
            <tr>
              <td style="padding: 9px 12px; background-color: #FAF9F5; border-bottom: 1px solid #E8E6DD; color: #706F6A;">Financing Path</td>
              <td style="padding: 9px 12px; border-bottom: 1px solid #E8E6DD; font-weight: 600;">${escapeHtml_(lead.financingPath)}</td>
            </tr>
            <tr>
              <td style="padding: 9px 12px; background-color: #FAF9F5; color: #706F6A;">Notes / Preferred Date</td>
              <td style="padding: 9px 12px; font-weight: 600;">${escapeHtml_(lead.notes)}</td>
            </tr>
          </table>

          <div style="margin-top: 18px; text-align: center;">
            <a href="${escapeHtml_(sheetUrl)}" style="display: inline-block; background-color: #6B7A34; color: #FFFFFF; text-decoration: none; font-weight: 600; padding: 10px 20px; border-radius: 999px; font-size: 13px;">
              Open Lead in Google Sheets CRM
            </a>
          </div>
        </div>
      </div>
    </div>
  `;

  const mailOptions = {
    to: CONFIG.TEAM_NOTIFICATION_EMAILS,
    subject: subject,
    body: plainBody,
    htmlBody: htmlBody,
    name: 'Anyana Lead Alert System'
  };
  if (lead.email) {
    mailOptions.replyTo = lead.email;
  }

  MailApp.sendEmail(mailOptions);
}

function setupLeadSheet() {
  const sheet = ensureSheet_();
  const quota = MailApp.getRemainingDailyQuota();
  return 'Ready: ' + sheet.getName() + ' (' + sheet.getLastRow() + ' rows) | Email quota: ' + quota;
}

function testEmailAutomation() {
  return saveLead({
    fullName: 'Juan Dela Cruz (Test)',
    email: CONFIG.TEAM_NOTIFICATION_EMAILS.split(',')[0].trim(),
    phone: '0917 123 4567',
    propertyInterest: 'Anyana Tanza - Antel Land Township',
    model: 'Tokyo - 4 Bedroom · 107 sqm',
    tourType: 'In-Person Site Tour',
    financing: 'Bank Financing',
    notes: 'Saturday morning site tripping test'
  }, { throwOnMailError: true });
}