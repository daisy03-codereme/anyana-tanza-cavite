const SPREADSHEET_ID = '1_C-KCgTgS-oH-EIHotJB18ZGyL78mof9OEnkHlL_2sw';
const INQUIRIES_SHEET = 'Inquiries';
const SETTINGS_SHEET = 'Settings';
const TIMEZONE = 'Asia/Manila';

const DEFAULT_SETTINGS = {
  'Available Days': 'Mon,Tue,Wed,Thu,Fri,Sat,Sun',
  'Time Slots': '09:30,11:30,14:00,16:00',
  'Agent Email': 'canilangdaisyjane@gmail.com',
  'Meetup Google Maps Pin': 'https://www.google.com/maps/search/?api=1&query=Anyana+Tanza+Cavite',
  'Brochure Link': 'https://anyana-tanza.vercel.app/#home-collection',
  'Viber/WhatsApp Link': 'https://wa.me/639456085504',
  'Slot Duration Minutes': '90',
  'Blocked Dates': ''
};

const INQUIRY_HEADERS = [
  'ID',
  'Timestamp',
  'Name',
  'Email',
  'Phone/Viber',
  'Property Interest',
  'Message',
  'Status',
  'Booking Date/Time',
  'Calendar Event ID',
  '24h Reminder Sent',
  '2h Reminder Sent',
  'FollowUp Sent'
];

function jsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function getSs_() {
  return SPREADSHEET_ID
    ? SpreadsheetApp.openById(SPREADSHEET_ID)
    : SpreadsheetApp.getActiveSpreadsheet();
}

function ensureSheets_() {
  const ss = getSs_();

  let inquiries = ss.getSheetByName(INQUIRIES_SHEET);
  if (!inquiries) {
    inquiries = ss.insertSheet(INQUIRIES_SHEET);
  }
  if (inquiries.getLastRow() === 0) {
    inquiries.appendRow(INQUIRY_HEADERS);
    inquiries.setFrozenRows(1);
  }

  let settingsSheet = ss.getSheetByName(SETTINGS_SHEET);
  if (!settingsSheet) {
    settingsSheet = ss.insertSheet(SETTINGS_SHEET);
  }
  if (settingsSheet.getLastRow() === 0) {
    settingsSheet.appendRow(['Setting Key', 'Setting Value', 'Updated At']);
    settingsSheet.setFrozenRows(1);
    const nowStr = Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM-dd HH:mm:ss');
    Object.keys(DEFAULT_SETTINGS).forEach(function (key) {
      settingsSheet.appendRow([key, DEFAULT_SETTINGS[key], nowStr]);
    });
  } else {
    // Backfill any missing keys without overwriting existing values
    const existing = settingsSheet.getRange(2, 1, Math.max(settingsSheet.getLastRow() - 1, 1), 1)
      .getValues()
      .flat()
      .map(function (v) { return String(v || '').trim(); });
    const nowStr = Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM-dd HH:mm:ss');
    Object.keys(DEFAULT_SETTINGS).forEach(function (key) {
      if (existing.indexOf(key) === -1) {
        settingsSheet.appendRow([key, DEFAULT_SETTINGS[key], nowStr]);
      }
    });
  }

  return { ss: ss, inquiries: inquiries, settingsSheet: settingsSheet };
}

function getSettingsMap_() {
  ensureSheets_();
  const ss = getSs_();
  const sheet = ss.getSheetByName(SETTINGS_SHEET);
  const map = Object.assign({}, DEFAULT_SETTINGS);
  const lastRow = sheet.getLastRow();
  if (lastRow >= 2) {
    const rows = sheet.getRange(2, 1, lastRow - 1, 2).getValues();
    rows.forEach(function (r) {
      const k = String(r[0] || '').trim();
      if (k) {
        map[k] = String(r[1] !== undefined ? r[1] : '').trim();
      }
    });
  }
  return map;
}

function isAuthorizedAgent_(settings) {
  const activeEmail = String(Session.getActiveUser().getEmail() || '').trim().toLowerCase();
  const effectiveEmail = String(Session.getEffectiveUser().getEmail() || '').trim().toLowerCase();
  const configuredAgent = String((settings && settings['Agent Email']) || '').trim().toLowerCase();

  if (!activeEmail) return false;
  const allowed = [configuredAgent, effectiveEmail].filter(Boolean);
  return allowed.indexOf(activeEmail) !== -1;
}

function doGet(e) {
  const params = (e && e.parameter) ? e.parameter : {};
  const mode = String(params.mode || params.action || '').trim().toLowerCase();

  if (mode === 'slots') {
    const tourType = String(params.tourType || 'In-Person Site Tour').trim();
    const slotsData = getAvailableSlots_(tourType);
    return jsonOut_({
      success: true,
      tourType: tourType,
      days: slotsData.days
    });
  }

  const settings = getSettingsMap_();
  if (!isAuthorizedAgent_(settings)) {
    const activeEmail = Session.getActiveUser().getEmail() || 'Unknown / Unauthenticated';
    return HtmlService.createHtmlOutput(
      '<div style="font-family:sans-serif;max-width:520px;margin:60px auto;padding:28px;border:1px solid #deded9;border-radius:12px;background:#faf9f5;color:#191713;">' +
      '<h2 style="margin:0 0 10px;font-size:20px;">Access Restricted — Anyana Agent Portal</h2>' +
      '<p style="margin:0 0 12px;font-size:14px;color:#63625d;line-height:1.5;">This portal is restricted to the authorized real estate advisor account.</p>' +
      '<p style="margin:0;font-size:12px;color:#74736f;">Signed-in account: <strong>' + escapeHtml_(activeEmail) + '</strong></p>' +
      '</div>'
    )
      .setTitle('Access Restricted · Anyana Agent Portal')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  return HtmlService.createHtmlOutputFromFile('Portal')
    .setTitle('Anyana Tanza · Agent Portal & Booking CRM')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function doPost(e) {
  try {
    let payload = {};
    if (e && e.postData && e.postData.contents) {
      const raw = String(e.postData.contents).trim();
      if (raw.startsWith('{')) {
        payload = JSON.parse(raw);
      } else if (e.parameter && e.parameter.payload) {
        payload = JSON.parse(e.parameter.payload);
      }
    } else if (e && e.parameter) {
      payload = e.parameter;
    }

    const action = String(payload.action || 'new_inquiry').trim();

    if (action === 'new_inquiry') {
      return jsonOut_(handleNewInquiry_(payload));
    }
    if (action === 'book_slot') {
      return jsonOut_(handleBookSlot_(payload));
    }

    // Authenticated Portal actions
    const settings = getSettingsMap_();
    if (!isAuthorizedAgent_(settings)) {
      return jsonOut_({ success: false, message: 'Unauthorized portal request.' });
    }

    if (action === 'getPortalData') {
      return jsonOut_(getPortalData_());
    }
    if (action === 'sendReply') {
      return jsonOut_(handlePortalReply_(payload));
    }
    if (action === 'updateStatus') {
      return jsonOut_(handleUpdateStatus_(payload));
    }
    if (action === 'saveSettings') {
      return jsonOut_(handleSaveSettings_(payload));
    }

    return jsonOut_({ success: false, message: 'Unknown action: ' + action });
  } catch (err) {
    return jsonOut_({
      success: false,
      message: 'Server error: ' + err.message
    });
  }
}

function generateInquiryId_() {
  const stamp = Utilities.formatDate(new Date(), TIMEZONE, 'yyyyMMdd-HHmmss');
  const rand = Math.floor(100 + Math.random() * 900);
  return 'ANY-' + stamp + '-' + rand;
}

function formatPhone_(raw) {
  const cleaned = String(raw || '').trim();
  if (!cleaned) return '';
  return "'" + cleaned;
}

function escapeHtml_(str) {
  return String(str || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function wrapBrandedEmail_(title, preheader, bodyHtml, settings) {
  const mapsPin = escapeHtml_(settings['Meetup Google Maps Pin'] || DEFAULT_SETTINGS['Meetup Google Maps Pin']);
  const brochure = escapeHtml_(settings['Brochure Link'] || DEFAULT_SETTINGS['Brochure Link']);
  const viberLink = escapeHtml_(settings['Viber/WhatsApp Link'] || DEFAULT_SETTINGS['Viber/WhatsApp Link']);

  return (
    '<div style="background:#f4f4f1;padding:28px 14px;font-family:\'DM Sans\',Arial,sans-serif;color:#191713;">' +
      '<div style="max-width:580px;margin:0 auto;background:#faf9f5;border:1px solid #deded9;border-radius:16px;overflow:hidden;">' +
        '<div style="background:#191713;color:#faf9f5;padding:20px 24px;">' +
          '<div style="font-size:11px;letter-spacing:0.12em;text-transform:uppercase;color:#97A848;font-weight:700;">Anyana Tanza · Inner SPARC Realty Corp.</div>' +
          '<h1 style="margin:6px 0 0;font-size:22px;font-weight:600;line-height:1.25;">' + escapeHtml_(title) + '</h1>' +
        '</div>' +
        '<div style="padding:24px;font-size:14px;line-height:1.6;color:#3a3a38;">' +
          bodyHtml +
          '<div style="margin-top:22px;padding-top:16px;border-top:1px solid #deded9;font-size:12px;color:#74736f;">' +
            '<p style="margin:0 0 8px;">Helpful links: ' +
              '<a href="' + brochure + '" style="color:#007A87;text-decoration:underline;">Home Models &amp; Specs</a> · ' +
              '<a href="' + mapsPin + '" style="color:#007A87;text-decoration:underline;">Anyana Tanza Map</a> · ' +
              '<a href="' + viberLink + '" style="color:#007A87;text-decoration:underline;">Viber / WhatsApp</a>' +
            '</p>' +
            '<p style="margin:0;">Anyana by Antel Land · Antero Soriano Hwy, Brgy. Sanja Mayor, Tanza, Cavite</p>' +
          '</div>' +
        '</div>' +
      '</div>' +
    '</div>'
  );
}

function handleNewInquiry_(payload) {
  const lock = LockService.getScriptLock();
  let acquired = false;
  try {
    acquired = lock.tryLock(10000);
    if (!acquired) {
      return { success: false, message: 'System is busy processing another inquiry. Please try again.' };
    }

    // Honeypot check
    if (String(payload.website_url || '').trim() !== '') {
      return { success: true, inquiryId: 'FILTERED', message: 'Inquiry received.' };
    }

    const name = String(payload.fullName || payload.name || '').trim();
    const email = String(payload.email || '').trim();
    const phone = String(payload.phone || '').trim();
    const propertyInterest = String(payload.model || payload.propertyInterest || 'Tokyo - 4 Bedroom · 107 sqm').trim();
    const message = String(payload.message || payload.notes || '').trim();

    if (!name || (!phone && !email)) {
      return { success: false, message: 'Please enter your full name and at least a mobile/Viber number or email.' };
    }

    const { inquiries } = ensureSheets_();
    const settings = getSettingsMap_();
    const id = generateInquiryId_();
    const timestamp = Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM-dd HH:mm:ss');

    inquiries.appendRow([
      id,
      timestamp,
      name,
      email,
      formatPhone_(phone),
      propertyInterest,
      message,
      'New Inquiry',
      '',
      '',
      false,
      false,
      false
    ]);

    // Automation 1: Instant Inquiry Reply to Client
    if (email) {
      const bookingUrl = String(settings['Brochure Link'] || DEFAULT_SETTINGS['Brochure Link']) + '#get-started';
      const bodyHtml =
        '<p>Hi <strong>' + escapeHtml_(name) + '</strong>,</p>' +
        '<p>Salamat sa pag-message tungkol sa <strong>Anyana by Antel Land</strong> sa Tanza, Cavite. Natanggap na namin ang iyong inquiry at handa kaming tulungan ka sa sample computation at viewing schedule.</p>' +
        '<div style="background:#eeeee9;border:1px solid #deded9;border-radius:10px;padding:14px 16px;margin:16px 0;font-size:13px;">' +
          '<div><strong>Reference ID:</strong> ' + escapeHtml_(id) + '</div>' +
          '<div><strong>Property Interest:</strong> ' + escapeHtml_(propertyInterest) + '</div>' +
          '<div><strong>Contact:</strong> ' + escapeHtml_(phone || 'N/A') + '</div>' +
          (message ? '<div style="margin-top:6px;"><strong>Message:</strong> ' + escapeHtml_(message) + '</div>' : '') +
        '</div>' +
        '<p>Kung hindi mo pa napili ang schedule mo, pwede ka mag-book ng site tripping o Zoom presentation dito: <a href="' + escapeHtml_(bookingUrl) + '" style="color:#007A87;font-weight:600;">Choose Viewing Schedule</a>.</p>';

      try {
        MailApp.sendEmail({
          to: email,
          subject: 'Anyana Tanza Inquiry Received (' + id + ') — ' + propertyInterest,
          htmlBody: wrapBrandedEmail_('Inquiry Received', 'Your Anyana Tanza inquiry details', bodyHtml, settings)
        });
      } catch (e1) {
        console.warn('Client inquiry email failed:', e1.message);
      }
    }

    // Agent Notification
    const agentEmail = settings['Agent Email'] || Session.getEffectiveUser().getEmail();
    if (agentEmail) {
      try {
        MailApp.sendEmail({
          to: agentEmail,
          subject: '[New Lead] ' + name + ' — ' + propertyInterest + ' (' + id + ')',
          body: [
            'New Inquiry Captured',
            'ID: ' + id,
            'Timestamp (PHT): ' + timestamp,
            'Name: ' + name,
            'Email: ' + (email || 'N/A'),
            'Phone/Viber: ' + (phone || 'N/A'),
            'Property Interest: ' + propertyInterest,
            'Message: ' + (message || '(None)')
          ].join('\n')
        });
      } catch (e2) {
        console.warn('Agent alert email failed:', e2.message);
      }
    }

    return {
      success: true,
      inquiryId: id,
      message: 'Salamat! Your inquiry has been saved. Pick a viewing slot below to lock in your schedule.'
    };
  } finally {
    if (acquired) lock.releaseLock();
  }
}

function getAvailableSlots_(tourType) {
  const settings = getSettingsMap_();
  const allowedDaysRaw = String(settings['Available Days'] || DEFAULT_SETTINGS['Available Days'])
    .split(',')
    .map(function (d) { return d.trim().slice(0, 3).toLowerCase(); })
    .filter(Boolean);

  const timeSlots = String(settings['Time Slots'] || DEFAULT_SETTINGS['Time Slots'])
    .split(',')
    .map(function (t) { return t.trim(); })
    .filter(function (t) { return /^\d{1,2}:\d{2}$/.test(t); });

  const blockedDates = String(settings['Blocked Dates'] || '')
    .split(',')
    .map(function (d) { return d.trim(); })
    .filter(Boolean);

  const durationMins = Math.max(30, parseInt(settings['Slot Duration Minutes'] || '90', 10) || 90);

  // Collect booked slot keys from Inquiries sheet & Google Calendar
  const { inquiries } = ensureSheets_();
  const bookedKeys = {};
  const lastRow = inquiries.getLastRow();
  if (lastRow >= 2) {
    const rows = inquiries.getRange(2, 1, lastRow - 1, 9).getValues();
    rows.forEach(function (r) {
      const status = String(r[7] || '').trim().toLowerCase();
      const bookingStr = String(r[8] || '').trim();
      if (bookingStr && status !== 'cancelled') {
        bookedKeys[bookingStr] = true;
      }
    });
  }

  const now = new Date();
  const windowStart = new Date(now.getTime());
  const windowEnd = new Date(now.getTime() + 14 * 24 * 60 * 60 * 1000);
  const cal = CalendarApp.getDefaultCalendar();
  const existingEvents = cal.getEvents(windowStart, windowEnd);

  const daysOut = [];
  for (let offset = 0; offset < 14; offset++) {
    const candidate = new Date(now.getTime() + offset * 24 * 60 * 60 * 1000);
    const dayNameShort = Utilities.formatDate(candidate, TIMEZONE, 'EEE').toLowerCase();
    const dateIso = Utilities.formatDate(candidate, TIMEZONE, 'yyyy-MM-dd');
    const dateLabel = Utilities.formatDate(candidate, TIMEZONE, 'EEE, MMM d');

    if (allowedDaysRaw.indexOf(dayNameShort) === -1) continue;
    if (blockedDates.indexOf(dateIso) !== -1) continue;

    const openSlots = [];
    timeSlots.forEach(function (hm) {
      const parts = hm.split(':');
      const hh = ('0' + parseInt(parts[0], 10)).slice(-2);
      const mm = ('0' + parseInt(parts[1], 10)).slice(-2);
      const slotLabel = dateIso + ' ' + hh + ':' + mm;

      // Parse slot start in Asia/Manila
      const slotStart = parseManilaDateTime_(dateIso, hh + ':' + mm);
      if (!slotStart) return;
      const slotEnd = new Date(slotStart.getTime() + durationMins * 60000);

      // Skip past slots or slots less than 2 hours from now
      if (slotStart.getTime() < now.getTime() + 2 * 3600000) return;
      if (bookedKeys[slotLabel]) return;

      // Check calendar overlap
      const overlaps = existingEvents.some(function (ev) {
        if (ev.isAllDayEvent()) return false;
        const evStart = ev.getStartTime().getTime();
        const evEnd = ev.getEndTime().getTime();
        return slotStart.getTime() < evEnd && slotEnd.getTime() > evStart;
      });
      if (overlaps) return;

      openSlots.push({
        value: slotLabel,
        time: hh + ':' + mm,
        displayTime: format12Hour_(hh, mm),
        tourType: tourType
      });
    });

    if (openSlots.length > 0) {
      daysOut.push({
        date: dateIso,
        label: dateLabel,
        slots: openSlots
      });
    }
  }

  return { days: daysOut };
}

function format12Hour_(hhStr, mmStr) {
  let h = parseInt(hhStr, 10);
  const ampm = h >= 12 ? 'PM' : 'AM';
  h = h % 12;
  if (h === 0) h = 12;
  return h + ':' + mmStr + ' ' + ampm;
}

function parseManilaDateTime_(dateStr, timeStr) {
  // dateStr: yyyy-MM-dd, timeStr: HH:mm or HH:mm:ss
  const m = String(dateStr || '').trim().match(/^(\d{4})-(\d{2})-(\d{2})$/);
  const t = String(timeStr || '').trim().match(/^(\d{1,2}):(\d{2})(?::(\d{2}))?$/);
  if (!m || !t) return null;
  const year = parseInt(m[1], 10);
  const month = parseInt(m[2], 10);
  const day = parseInt(m[3], 10);
  const hour = parseInt(t[1], 10);
  const min = parseInt(t[2], 10);
  const sec = t[3] ? parseInt(t[3], 10) : 0;

  // Build ISO string with +08:00 offset so Date parses accurately in Asia/Manila
  const iso =
    year + '-' +
    ('0' + month).slice(-2) + '-' +
    ('0' + day).slice(-2) + 'T' +
    ('0' + hour).slice(-2) + ':' +
    ('0' + min).slice(-2) + ':' +
    ('0' + sec).slice(-2) + '+08:00';
  const dt = new Date(iso);
  return isNaN(dt.getTime()) ? null : dt;
}

function handleBookSlot_(payload) {
  const lock = LockService.getScriptLock();
  let acquired = false;
  try {
    acquired = lock.tryLock(10000);
    if (!acquired) {
      return { success: false, message: 'Booking system is busy. Please try again.' };
    }

    const inquiryId = String(payload.inquiryId || '').trim();
    const slotValue = String(payload.bookingDateTime || payload.slot || '').trim();
    const tourType = String(payload.tourType || 'In-Person Site Tour').trim();
    let name = String(payload.fullName || payload.name || '').trim();
    let email = String(payload.email || '').trim();
    let phone = String(payload.phone || '').trim();
    let propertyInterest = String(payload.model || payload.propertyInterest || 'Tokyo - 4 Bedroom · 107 sqm').trim();

    if (!slotValue) {
      return { success: false, message: 'Please select a viewing date and time slot.' };
    }

    const parts = slotValue.split(/\s+/);
    const startDt = parseManilaDateTime_(parts[0], parts[1] || '10:00');
    if (!startDt) {
      return { success: false, message: 'Invalid booking date/time format.' };
    }

    const settings = getSettingsMap_();
    const durationMins = Math.max(30, parseInt(settings['Slot Duration Minutes'] || '90', 10) || 90);
    const endDt = new Date(startDt.getTime() + durationMins * 60000);

    const { inquiries } = ensureSheets_();
    let targetRow = -1;
    const lastRow = inquiries.getLastRow();

    if (lastRow >= 2 && inquiryId) {
      const ids = inquiries.getRange(2, 1, lastRow - 1, 1).getValues();
      for (let i = 0; i < ids.length; i++) {
        if (String(ids[i][0] || '').trim() === inquiryId) {
          targetRow = i + 2;
          const rowVals = inquiries.getRange(targetRow, 1, 1, INQUIRY_HEADERS.length).getValues()[0];
          if (!name) name = String(rowVals[2] || '').trim();
          if (!email) email = String(rowVals[3] || '').trim();
          if (!phone) phone = String(rowVals[4] || '').replace(/^'/, '').trim();
          if (!payload.model && !payload.propertyInterest && rowVals[5]) {
            propertyInterest = String(rowVals[5] || '').trim();
          }
          break;
        }
      }
    }

    if (!name || (!phone && !email)) {
      return { success: false, message: 'Missing client name or contact details for booking.' };
    }

    // Create Google Calendar event
    const mapsPin = settings['Meetup Google Maps Pin'] || DEFAULT_SETTINGS['Meetup Google Maps Pin'];
    const calOptions = {
      description: [
        'Anyana Tanza Viewing (' + tourType + ')',
        'Client: ' + name,
        'Contact: ' + (phone || 'N/A') + (email ? ' | ' + email : ''),
        'Property Interest: ' + propertyInterest,
        'Location Pin: ' + mapsPin
      ].join('\n'),
      location: tourType.toLowerCase().indexOf('zoom') !== -1 || tourType.toLowerCase().indexOf('video') !== -1
        ? 'Zoom Consultation (Link / Invite Sent)'
        : 'Anyana by Antel Land, Antero Soriano Hwy, Tanza, Cavite'
    };
    if (email) {
      calOptions.guests = email;
      calOptions.sendInvites = true;
    }

    const event = CalendarApp.getDefaultCalendar().createEvent(
      'Anyana Viewing: ' + name + ' (' + propertyInterest + ')',
      startDt,
      endDt,
      calOptions
    );
    const eventId = event.getId();

    const finalId = inquiryId || generateInquiryId_();
    const formattedSlot = Utilities.formatDate(startDt, TIMEZONE, 'yyyy-MM-dd HH:mm');

    if (targetRow !== -1) {
      inquiries.getRange(targetRow, 8).setValue('Booked');
      inquiries.getRange(targetRow, 9).setValue(formattedSlot);
      inquiries.getRange(targetRow, 10).setValue(eventId);
    } else {
      const ts = Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM-dd HH:mm:ss');
      inquiries.appendRow([
        finalId,
        ts,
        name,
        email,
        formatPhone_(phone),
        propertyInterest,
        'Booked via Instant Scheduler (' + tourType + ')',
        'Booked',
        formattedSlot,
        eventId,
        false,
        false,
        false
      ]);
    }

    // Automation 2: Instant Booking Confirmation Email
    if (email) {
      const niceDateTime = Utilities.formatDate(startDt, TIMEZONE, 'EEEE, MMMM d, yyyy · h:mm a') + ' (PHT)';
      const bodyHtml =
        '<p>Hi <strong>' + escapeHtml_(name) + '</strong>,</p>' +
        '<p>Naka-lock in na ang iyong <strong>Anyana Tanza</strong> viewing schedule! Naka-send na rin kami ng Google Calendar invite sa email na ito.</p>' +
        '<div style="background:#eeeee9;border:1px solid #deded9;border-radius:10px;padding:14px 16px;margin:16px 0;font-size:13px;">' +
          '<div><strong>Schedule:</strong> ' + escapeHtml_(niceDateTime) + '</div>' +
          '<div><strong>Format:</strong> ' + escapeHtml_(tourType) + '</div>' +
          '<div><strong>Model of Interest:</strong> ' + escapeHtml_(propertyInterest) + '</div>' +
          '<div><strong>Map / Meetup Pin:</strong> <a href="' + escapeHtml_(mapsPin) + '" style="color:#007A87;">Open Anyana Tanza on Google Maps</a></div>' +
        '</div>' +
        '<p>Kung kailangan i-adjust ang oras o petsa, reply lang sa email na ito o mag-message sa Viber/WhatsApp.</p>';

      try {
        MailApp.sendEmail({
          to: email,
          subject: 'Confirmed: Anyana Tanza Viewing on ' + Utilities.formatDate(startDt, TIMEZONE, 'MMM d, h:mm a'),
          htmlBody: wrapBrandedEmail_('Viewing Schedule Confirmed', 'Your Anyana Tanza appointment', bodyHtml, settings)
        });
      } catch (e1) {
        console.warn('Booking confirmation email failed:', e1.message);
      }
    }

    // Agent Notification
    const agentEmail = settings['Agent Email'] || Session.getEffectiveUser().getEmail();
    if (agentEmail) {
      try {
        MailApp.sendEmail({
          to: agentEmail,
          subject: '[Booked Viewing] ' + name + ' — ' + formattedSlot + ' (' + finalId + ')',
          body: [
            'New Viewing Slot Booked',
            'ID: ' + finalId,
            'Client: ' + name,
            'Email: ' + (email || 'N/A'),
            'Phone/Viber: ' + (phone || 'N/A'),
            'Schedule (PHT): ' + formattedSlot,
            'Tour Type: ' + tourType,
            'Property: ' + propertyInterest
          ].join('\n')
        });
      } catch (e2) {
        console.warn('Agent booking notification failed:', e2.message);
      }
    }

    return {
      success: true,
      inquiryId: finalId,
      bookingDateTime: formattedSlot,
      message: 'Confirmed! Your viewing slot is booked and a calendar invite has been sent.'
    };
  } finally {
    if (acquired) lock.releaseLock();
  }
}

function runAutomations() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return;

  try {
    const { inquiries } = ensureSheets_();
    const settings = getSettingsMap_();
    const lastRow = inquiries.getLastRow();
    if (lastRow < 2) return;

    const now = new Date();
    const rows = inquiries.getRange(2, 1, lastRow - 1, INQUIRY_HEADERS.length).getValues();
    const mapsPin = settings['Meetup Google Maps Pin'] || DEFAULT_SETTINGS['Meetup Google Maps Pin'];
    const viberLink = settings['Viber/WhatsApp Link'] || DEFAULT_SETTINGS['Viber/WhatsApp Link'];
    const bookingUrl = String(settings['Brochure Link'] || DEFAULT_SETTINGS['Brochure Link']) + '#get-started';

    for (let i = 0; i < rows.length; i++) {
      const rowNum = i + 2;
      const r = rows[i];
      const id = String(r[0] || '').trim();
      const tsRaw = String(r[1] || '').trim();
      const name = String(r[2] || '').trim() || 'Valued Client';
      const email = String(r[3] || '').trim();
      const phone = String(r[4] || '').replace(/^'/, '').trim();
      const property = String(r[5] || 'Anyana Tanza').trim();
      const status = String(r[7] || '').trim();
      const bookingStr = String(r[8] || '').trim();
      const rem24Sent = Boolean(r[10]);
      const rem2Sent = Boolean(r[11]);
      const followUpSent = Boolean(r[12]);

      if (!email) continue;

      // 1. 24-Hour & 2-Hour Reminders for Booked Viewings
      if (bookingStr && status.toLowerCase() !== 'cancelled' && status.toLowerCase() !== 'completed') {
        const parts = bookingStr.split(/\s+/);
        const apptDt = parseManilaDateTime_(parts[0], parts[1] || '09:00');
        if (apptDt) {
          const hoursUntil = (apptDt.getTime() - now.getTime()) / 3600000;

          // 24-Hour Reminder (between 20h and 25h before viewing)
          if (!rem24Sent && hoursUntil > 2 && hoursUntil <= 25) {
            const body24 =
              '<p>Hi <strong>' + escapeHtml_(name) + '</strong>,</p>' +
              '<p>Friendly reminder lang po na naka-schedule ang iyong <strong>Anyana Tanza</strong> viewing bukas / sa loob ng 24 oras:</p>' +
              '<div style="background:#eeeee9;border:1px solid #deded9;border-radius:10px;padding:12px 16px;margin:14px 0;font-size:13px;">' +
                '<div><strong>Schedule:</strong> ' + escapeHtml_(bookingStr) + ' PHT</div>' +
                '<div><strong>Property Interest:</strong> ' + escapeHtml_(property) + '</div>' +
                '<div><strong>Location Pin:</strong> <a href="' + escapeHtml_(mapsPin) + '" style="color:#007A87;">Google Maps Pin</a></div>' +
              '</div>' +
              '<p>Kung may kailangan i-adjust, mag-message lang dito o sa Viber/WhatsApp.</p>';

            MailApp.sendEmail({
              to: email,
              subject: '24-Hour Reminder: Your Anyana Tanza Viewing (' + bookingStr + ')',
              htmlBody: wrapBrandedEmail_('24-Hour Viewing Reminder', 'Upcoming Anyana Tanza appointment', body24, settings)
            });
            inquiries.getRange(rowNum, 11).setValue(true);
          }

          // 2-Hour Final Reminder (between 0.5h and 2.5h before viewing)
          if (!rem2Sent && hoursUntil > 0.25 && hoursUntil <= 2.5) {
            const body2 =
              '<p>Hi <strong>' + escapeHtml_(name) + '</strong>,</p>' +
              '<p>Malapit na ang iyong <strong>Anyana Tanza</strong> schedule sa loob ng ~2 oras (<strong>' + escapeHtml_(bookingStr) + ' PHT</strong>).</p>' +
              '<div style="background:#eeeee9;border:1px solid #deded9;border-radius:10px;padding:12px 16px;margin:14px 0;font-size:13px;">' +
                '<div><strong>Meetup / Pin:</strong> <a href="' + escapeHtml_(mapsPin) + '" style="color:#007A87;">Antero Soriano Hwy, Brgy. Sanja Mayor, Tanza, Cavite</a></div>' +
                '<div><strong>Direct Viber / WhatsApp:</strong> <a href="' + escapeHtml_(viberLink) + '" style="color:#007A87;">Message Advisor</a>' + (phone ? ' (' + escapeHtml_(phone) + ')' : '') + '</div>' +
              '</div>' +
              '<p>See you soon po! Ready kami sumagot sa computations at layout questions ninyo.</p>';

            MailApp.sendEmail({
              to: email,
              subject: 'Starting Soon (~2 Hrs): Anyana Tanza Viewing at ' + bookingStr,
              htmlBody: wrapBrandedEmail_('2-Hour Final Reminder', 'Meetup details for your viewing', body2, settings)
            });
            inquiries.getRange(rowNum, 12).setValue(true);
          }
        }
      }

      // 2. 24-Hour No-Booking Follow-Up
      if (!followUpSent && !bookingStr && status.toLowerCase() === 'new inquiry' && tsRaw) {
        const tsParts = tsRaw.split(/\s+/);
        const createdDt = parseManilaDateTime_(tsParts[0], tsParts[1] || '00:00');
        if (createdDt) {
          const hoursSinceInquiry = (now.getTime() - createdDt.getTime()) / 3600000;
          if (hoursSinceInquiry >= 24) {
            const bodyFollow =
              '<p>Hi <strong>' + escapeHtml_(name) + '</strong>,</p>' +
              '<p>Kumusta po? Naisip ko lang mag-follow up sa inquiry mo kahapon tungkol sa <strong>' + escapeHtml_(property) + '</strong> sa Anyana Tanza.</p>' +
              '<p>Kung gusto mong i-review muna ang sample computation o mag-book ng convenient tripping / Zoom slot, pwede ka pumili ng oras dito: <a href="' + escapeHtml_(bookingUrl) + '" style="color:#007A87;font-weight:600;">Book a Viewing or Computation Call</a>.</p>' +
              '<p>Walang pressure po — nandito lang kami para tulungan kang mag-compare ng options.</p>';

            MailApp.sendEmail({
              to: email,
              subject: 'Checking in on your Anyana Tanza inquiry (' + id + ')',
              htmlBody: wrapBrandedEmail_('Friendly Follow-Up', 'Anyana Tanza options & viewing slots', bodyFollow, settings)
            });
            inquiries.getRange(rowNum, 13).setValue(true);
            inquiries.getRange(rowNum, 8).setValue('Follow-Up Needed');
          }
        }
      }
    }
  } finally {
    lock.releaseLock();
  }
}

// --- Agent Portal Backend Functions ---

function getPortalData_() {
  const { inquiries } = ensureSheets_();
  const settings = getSettingsMap_();
  const lastRow = inquiries.getLastRow();
  const leads = [];

  if (lastRow >= 2) {
    const rows = inquiries.getRange(2, 1, lastRow - 1, INQUIRY_HEADERS.length).getValues();
    rows.forEach(function (r, idx) {
      leads.push({
        rowNumber: idx + 2,
        id: String(r[0] || ''),
        timestamp: String(r[1] || ''),
        name: String(r[2] || ''),
        email: String(r[3] || ''),
        phone: String(r[4] || '').replace(/^'/, ''),
        propertyInterest: String(r[5] || ''),
        message: String(r[6] || ''),
        status: String(r[7] || 'New Inquiry'),
        bookingDateTime: String(r[8] || ''),
        calendarEventId: String(r[9] || ''),
        rem24Sent: Boolean(r[10]),
        rem2Sent: Boolean(r[11]),
        followUpSent: Boolean(r[12])
      });
    });
  }

  // Also fetch recent inquiry-like threads from Gmail inbox
  const emailThreads = [];
  try {
    const threads = GmailApp.search('in:inbox (anyana OR tanza OR computation OR tripping OR inquiry)', 0, 20);
    threads.forEach(function (th) {
      const msgs = th.getMessages();
      const lastMsg = msgs[msgs.length - 1];
      emailThreads.push({
        subject: th.getFirstMessageSubject() || '(No Subject)',
        from: lastMsg ? lastMsg.getFrom() : '',
        date: lastMsg ? Utilities.formatDate(lastMsg.getDate(), TIMEZONE, 'yyyy-MM-dd HH:mm') : '',
        snippet: lastMsg ? String(lastMsg.getPlainBody() || '').trim().slice(0, 180) : '',
        unread: th.isUnread()
      });
    });
  } catch (gmailErr) {
    console.warn('Gmail thread fetch warning:', gmailErr.message);
  }

  leads.reverse();

  return {
    success: true,
    leads: leads,
    emailThreads: emailThreads,
    settings: settings
  };
}

function handlePortalReply_(payload) {
  const to = String(payload.to || '').trim();
  const subject = String(payload.subject || '').trim();
  const body = String(payload.body || '').trim();
  const inquiryId = String(payload.inquiryId || '').trim();

  if (!to || !subject || !body) {
    return { success: false, message: 'Recipient, subject, and message body are required.' };
  }

  const settings = getSettingsMap_();
  const paragraphs = body.split(/\n+/).map(function (line) {
    return '<p>' + escapeHtml_(line) + '</p>';
  }).join('');

  GmailApp.sendEmail(to, subject, body, {
    htmlBody: wrapBrandedEmail_(subject, 'Message from Inner SPARC Realty Corp.', paragraphs, settings)
  });

  // Append reply log to Notes/Message in Inquiries sheet if inquiryId matches
  if (inquiryId) {
    const { inquiries } = ensureSheets_();
    const lastRow = inquiries.getLastRow();
    if (lastRow >= 2) {
      const ids = inquiries.getRange(2, 1, lastRow - 1, 1).getValues();
      for (let i = 0; i < ids.length; i++) {
        if (String(ids[i][0] || '').trim() === inquiryId) {
          const rowNum = i + 2;
          const prevMsg = String(inquiries.getRange(rowNum, 7).getValue() || '');
          const stamp = Utilities.formatDate(new Date(), TIMEZONE, 'MM/dd HH:mm');
          const updatedMsg = prevMsg + (prevMsg ? ' || ' : '') + '[Email Sent ' + stamp + ': ' + body.slice(0, 120) + ']';
          inquiries.getRange(rowNum, 7).setValue(updatedMsg);
          break;
        }
      }
    }
  }

  return { success: true, message: 'Email sent via Gmail to ' + to };
}

function handleUpdateStatus_(payload) {
  const inquiryId = String(payload.inquiryId || '').trim();
  const status = String(payload.status || '').trim();
  if (!inquiryId || !status) {
    return { success: false, message: 'Inquiry ID and status are required.' };
  }

  const { inquiries } = ensureSheets_();
  const lastRow = inquiries.getLastRow();
  if (lastRow < 2) return { success: false, message: 'Inquiry not found.' };

  const ids = inquiries.getRange(2, 1, lastRow - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0] || '').trim() === inquiryId) {
      inquiries.getRange(i + 2, 8).setValue(status);
      return { success: true, message: 'Status updated to ' + status };
    }
  }

  return { success: false, message: 'Inquiry ID not found.' };
}

function handleSaveSettings_(payload) {
  const incoming = payload.settings || {};
  const { settingsSheet } = ensureSheets_();
  const nowStr = Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM-dd HH:mm:ss');
  const keys = Object.keys(DEFAULT_SETTINGS);

  const lastRow = settingsSheet.getLastRow();
  const existingMap = {};
  if (lastRow >= 2) {
    const vals = settingsSheet.getRange(2, 1, lastRow - 1, 1).getValues();
    vals.forEach(function (v, idx) {
      const k = String(v[0] || '').trim();
      if (k) existingMap[k] = idx + 2;
    });
  }

  keys.forEach(function (k) {
    if (incoming[k] !== undefined) {
      const valStr = String(incoming[k]).trim();
      if (existingMap[k]) {
        settingsSheet.getRange(existingMap[k], 2).setValue(valStr);
        settingsSheet.getRange(existingMap[k], 3).setValue(nowStr);
      } else {
        settingsSheet.appendRow([k, valStr, nowStr]);
      }
    }
  });

  return { success: true, message: 'Availability & portal settings saved.' };
}
