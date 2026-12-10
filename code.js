const SPREADSHEET_ID = '1_C-KCgTgS-oH-EIHotJB18ZGyL78mof9OEnkHlL_2sw';
const INQUIRIES_SHEET = 'Inquiries';
const SETTINGS_SHEET = 'Settings';
const TIMEZONE = 'Asia/Manila';
const SENDER_NAME = 'Daisy Jane Canilang · Inner SPARC Realty';

const DEFAULT_SETTINGS = {
  'Available Days': 'Mon,Tue,Wed,Thu,Fri,Sat,Sun',
  'Time Slots': '09:30,11:30,14:00,16:00',
  'Agent Email': 'canilang.innersparc@gmail.com',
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

function ensureSheets_(ssOpt) {
  const ss = ssOpt || getSs_();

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
    const nowStr = Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM-dd HH:mm:ss');
    const initialRows = [['Setting Key', 'Setting Value', 'Updated At']];
    Object.keys(DEFAULT_SETTINGS).forEach(function (key) {
      initialRows.push([key, DEFAULT_SETTINGS[key], nowStr]);
    });
    settingsSheet.getRange(1, 1, initialRows.length, 3).setValues(initialRows);
    settingsSheet.setFrozenRows(1);
  }

  return { ss: ss, inquiries: inquiries, settingsSheet: settingsSheet };
}

function getSettingsMap_(ssOpt) {
  const { settingsSheet } = ensureSheets_(ssOpt);
  const map = Object.assign({}, DEFAULT_SETTINGS);
  const lastRow = settingsSheet.getLastRow();
  if (lastRow >= 2) {
    const rows = settingsSheet.getRange(2, 1, lastRow - 1, 2).getValues();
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
      '<div style="font-family:\'Plus Jakarta Sans\',sans-serif;max-width:520px;margin:60px auto;padding:28px;border:1px solid #deded9;border-radius:16px;background:#faf9f5;color:#191713;">' +
      '<h2 style="margin:0 0 10px;font-size:22px;font-family:Georgia,serif;">Access Restricted — Anyana Agent Portal</h2>' +
      '<p style="margin:0 0 12px;font-size:14px;color:#63625d;line-height:1.6;">This portal is restricted to the authorized real estate advisor account.</p>' +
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

// Public google.script.run wrappers for Portal.html
function getPortalData() {
  return getPortalData_();
}

function saveSettingsFromPortal(settingsObj) {
  return handleSaveSettings_({ settings: settingsObj });
}

function sendPortalReply(payload) {
  return handlePortalReply_(payload);
}

function updateLeadStatus(payload) {
  return handleUpdateStatus_(payload);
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

/**
 * Sends multipart plain-text + HTML email via GmailApp (with MailApp fallback)
 * so emails land in Primary Inbox instead of Spam.
 */
function sendCleanEmail_(to, subject, plainTextBody, htmlBody, settings) {
  const replyTo = String((settings && settings['Agent Email']) || DEFAULT_SETTINGS['Agent Email']).trim();
  const options = {
    htmlBody: htmlBody,
    name: SENDER_NAME,
    replyTo: replyTo
  };
  try {
    GmailApp.sendEmail(to, subject, plainTextBody, options);
  } catch (gmailErr) {
    console.warn('GmailApp fallback to MailApp:', gmailErr.message);
    MailApp.sendEmail({
      to: to,
      subject: subject,
      body: plainTextBody,
      htmlBody: htmlBody,
      name: SENDER_NAME,
      replyTo: replyTo
    });
  }
}

function wrapBrandedEmail_(title, bodyHtml, settings) {
  const mapsPin = escapeHtml_(settings['Meetup Google Maps Pin'] || DEFAULT_SETTINGS['Meetup Google Maps Pin']);
  const brochure = escapeHtml_(settings['Brochure Link'] || DEFAULT_SETTINGS['Brochure Link']);
  const viberLink = escapeHtml_(settings['Viber/WhatsApp Link'] || DEFAULT_SETTINGS['Viber/WhatsApp Link']);

  return (
    '<div style="background:#f4f4f1;padding:28px 14px;font-family:\'Plus Jakarta Sans\',\'DM Sans\',Arial,sans-serif;color:#191713;">' +
      '<div style="max-width:600px;margin:0 auto;background:#faf9f5;border:1px solid #deded9;border-radius:14px;overflow:hidden;">' +
        '<div style="background:#191713;color:#faf9f5;padding:22px 26px;">' +
          '<div style="font-size:11px;letter-spacing:0.14em;text-transform:uppercase;color:#94A43A;font-weight:700;">Anyana Tanza · Inner SPARC Realty Corp.</div>' +
          '<h1 style="margin:6px 0 0;font-family:\'Playfair Display\',Georgia,serif;font-size:24px;font-weight:500;line-height:1.25;color:#faf9f5;">' + escapeHtml_(title) + '</h1>' +
        '</div>' +
        '<div style="padding:26px;font-size:15px;line-height:1.7;color:#3a3a38;">' +
          bodyHtml +
          '<div style="margin-top:22px;padding-top:16px;border-top:1px solid #deded9;font-size:12.5px;color:#74736f;line-height:1.6;">' +
            '<p style="margin:0 0 6px;">' +
              '<a href="' + brochure + '" style="color:#596C55;font-weight:600;text-decoration:underline;">Models &amp; Floor Plans</a> · ' +
              '<a href="' + mapsPin + '" style="color:#596C55;font-weight:600;text-decoration:underline;">Google Maps Pin</a> · ' +
              '<a href="' + viberLink + '" style="color:#596C55;font-weight:600;text-decoration:underline;">Viber / WhatsApp</a>' +
            '</p>' +
            '<p style="margin:0;">Daisy Jane Canilang · Inner SPARC Realty Corp.<br/>Anyana by Antel Land, Antero Soriano Hwy, Brgy. Sanja Mayor, Tanza, Cavite</p>' +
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
    acquired = lock.tryLock(8000);
    if (!acquired) {
      return { success: false, message: 'System is busy processing another inquiry. Please try again.' };
    }

    if (String(payload.website_url || '').trim() !== '') {
      return { success: true, inquiryId: 'FILTERED', message: 'Inquiry received.' };
    }

    const name = String(payload.fullName || payload.name || '').trim();
    const email = String(payload.email || '').trim();
    const phone = String(payload.phone || '').trim();
    const propertyInterest = String(payload.model || payload.propertyInterest || 'Tokyo - 4 Bedroom · 107 sqm').trim();
    const tourType = String(payload.tourType || 'In-Person Site Tour').trim();
    const message = String(payload.message || payload.notes || '').trim();

    if (!name || (!phone && !email)) {
      return { success: false, message: 'Please enter your full name and at least a mobile/Viber number or email.' };
    }

    const ss = getSs_();
    const { inquiries } = ensureSheets_(ss);
    const settings = getSettingsMap_(ss);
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

    if (email) {
      const bookingUrl = String(settings['Brochure Link'] || DEFAULT_SETTINGS['Brochure Link']).replace(/#.*$/, '') + '#get-started';
      const plainText = [
        'Hi ' + name + ',',
        '',
        'Salamat sa pag-inquire sa Anyana by Antel Land sa Tanza, Cavite.',
        'Natanggap na namin ang request mo para sa ' + propertyInterest + ' (Ref: ' + id + ').',
        '',
        'What sets Anyana apart:',
        '- 200-hectare master-planned township with resort pools and green parks',
        '- Elevated, flood-free community with 24/7 gated security',
        '- ~5-8 mins to SM City Tanza, ~25 mins to CAVITEX & CALAX',
        '',
        'Kung gusto mong makita ang actual layout at sample Pag-IBIG / Bank computation, pwede kang pumili ng Site Tripping o Zoom schedule dito:',
        bookingUrl,
        '',
        'Reply lang sa email na ito kung may tanong ka.',
        '',
        'Daisy Jane Canilang',
        'Inner SPARC Realty Corp.'
      ].join('\n');

      const bodyHtml =
        '<p>Hi <strong>' + escapeHtml_(name) + '</strong>,</p>' +
        '<p>Salamat sa pag-inquire sa <strong>Anyana by Antel Land</strong>—kung saan may totoong breathing room, tree-lined parks, at resort-style pools ang pamilya mo.</p>' +
        '<div style="background:#eeeee9;border:1px solid #deded9;border-radius:10px;padding:14px 16px;margin:16px 0;font-size:13.5px;">' +
          '<div><strong>Reference ID:</strong> ' + escapeHtml_(id) + '</div>' +
          '<div><strong>Model of Interest:</strong> ' + escapeHtml_(propertyInterest) + '</div>' +
          '<div><strong>Contact:</strong> ' + escapeHtml_(phone || 'N/A') + '</div>' +
          (message ? '<div style="margin-top:6px;"><strong>Notes:</strong> ' + escapeHtml_(message) + '</div>' : '') +
        '</div>' +
        '<p><strong>Next step (zero pressure):</strong> Gusto mo bang i-review ang actual layout at sample Pag-IBIG / Bank computation? Pumili ng open Site Tripping o Zoom slot dito:</p>' +
        '<p style="margin:16px 0;"><a href="' + escapeHtml_(bookingUrl) + '" style="display:inline-block;background:#596C55;color:#ffffff;text-decoration:none;font-weight:600;font-size:13px;padding:11px 20px;border-radius:999px;">Choose Viewing Schedule</a></p>';

      try {
        sendCleanEmail_(
          email,
          'Your Anyana Tanza details for ' + propertyInterest + ' (' + id + ')',
          plainText,
          wrapBrandedEmail_('Your Anyana Tanza Inquiry', bodyHtml, settings),
          settings
        );
      } catch (e1) {
        console.warn('Client inquiry email failed:', e1.message);
      }
    }

    const agentEmail = settings['Agent Email'] || Session.getEffectiveUser().getEmail();
    if (agentEmail) {
      try {
        MailApp.sendEmail({
          to: agentEmail,
          subject: 'New Anyana Lead: ' + name + ' (' + propertyInterest + ')',
          body: [
            'New Inquiry Captured',
            'ID: ' + id,
            'Timestamp (PHT): ' + timestamp,
            'Name: ' + name,
            'Email: ' + (email || 'N/A'),
            'Phone/Viber: ' + (phone || 'N/A'),
            'Property Interest: ' + propertyInterest,
            'Tour Preference: ' + tourType,
            'Message: ' + (message || '(None)')
          ].join('\n')
        });
      } catch (e2) {
        console.warn('Agent alert email failed:', e2.message);
      }
    }

    const slotsData = getAvailableSlots_(tourType, ss, settings, inquiries);

    return {
      success: true,
      inquiryId: id,
      days: slotsData.days,
      message: 'Salamat! Your inquiry has been saved. Pick a viewing slot below to lock in your schedule.'
    };
  } finally {
    if (acquired) lock.releaseLock();
  }
}

function getAvailableSlots_(tourType, ssOpt, settingsOpt, inquiriesOpt) {
  const ss = ssOpt || getSs_();
  const inquiries = inquiriesOpt || ensureSheets_(ss).inquiries;
  const settings = settingsOpt || getSettingsMap_(ss);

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

  const bookedKeys = {};
  const lastRow = inquiries.getLastRow();
  if (lastRow >= 2) {
    const rows = inquiries.getRange(2, 8, lastRow - 1, 2).getValues();
    rows.forEach(function (r) {
      const status = String(r[0] || '').trim().toLowerCase();
      const bookingStr = String(r[1] || '').trim();
      if (bookingStr && status !== 'cancelled') {
        bookedKeys[bookingStr] = true;
      }
    });
  }

  const now = new Date();
  const windowStart = new Date(now.getTime());
  const windowEnd = new Date(now.getTime() + 14 * 24 * 60 * 60 * 1000);
  let existingEvents = [];
  try {
    existingEvents = CalendarApp.getDefaultCalendar().getEvents(windowStart, windowEnd);
  } catch (calErr) {
    console.warn('Calendar read skipped:', calErr.message);
  }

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

      const slotStart = parseManilaDateTime_(dateIso, hh + ':' + mm);
      if (!slotStart) return;
      const slotEnd = new Date(slotStart.getTime() + durationMins * 60000);

      if (slotStart.getTime() < now.getTime() + 2 * 3600000) return;
      if (bookedKeys[slotLabel]) return;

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
  const m = String(dateStr || '').trim().match(/^(\d{4})-(\d{2})-(\d{2})$/);
  const t = String(timeStr || '').trim().match(/^(\d{1,2}):(\d{2})(?::(\d{2}))?$/);
  if (!m || !t) return null;
  const iso =
    m[1] + '-' + m[2] + '-' + m[3] + 'T' +
    ('0' + parseInt(t[1], 10)).slice(-2) + ':' +
    ('0' + parseInt(t[2], 10)).slice(-2) + ':' +
    ('0' + (t[3] ? parseInt(t[3], 10) : 0)).slice(-2) + '+08:00';
  const dt = new Date(iso);
  return isNaN(dt.getTime()) ? null : dt;
}

function handleBookSlot_(payload) {
  const lock = LockService.getScriptLock();
  let acquired = false;
  try {
    acquired = lock.tryLock(8000);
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

    const ss = getSs_();
    const settings = getSettingsMap_(ss);
    const durationMins = Math.max(30, parseInt(settings['Slot Duration Minutes'] || '90', 10) || 90);
    const endDt = new Date(startDt.getTime() + durationMins * 60000);

    const { inquiries } = ensureSheets_(ss);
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
      inquiries.getRange(targetRow, 8, 1, 3).setValues([['Booked', formattedSlot, eventId]]);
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

    if (email) {
      const niceDateTime = Utilities.formatDate(startDt, TIMEZONE, 'EEEE, MMMM d, yyyy · h:mm a') + ' (PHT)';
      const plainText = [
        'Hi ' + name + ',',
        '',
        'Confirmed na ang iyong Anyana Tanza viewing schedule. Nag-send na rin kami ng Google Calendar invite.',
        '',
        'Schedule: ' + niceDateTime,
        'Format: ' + tourType,
        'Model of Interest: ' + propertyInterest,
        'Map Pin: ' + mapsPin,
        '',
        'Ipapakita namin ang actual floor layout, parks, Clubhouse amenities, at side-by-side Pag-IBIG / Bank monthly computation.',
        'Reply lang sa email na ito kung kailangan i-adjust ang oras.',
        '',
        'Daisy Jane Canilang',
        'Inner SPARC Realty Corp.'
      ].join('\n');

      const bodyHtml =
        '<p>Hi <strong>' + escapeHtml_(name) + '</strong>,</p>' +
        '<p>Confirmed na ang <strong>Anyana Tanza</strong> tour mo at naka-send na rin ang Google Calendar invite.</p>' +
        '<div style="background:#eeeee9;border:1px solid #deded9;border-radius:10px;padding:14px 16px;margin:16px 0;font-size:13.5px;">' +
          '<div><strong>Schedule:</strong> ' + escapeHtml_(niceDateTime) + '</div>' +
          '<div><strong>Format:</strong> ' + escapeHtml_(tourType) + '</div>' +
          '<div><strong>Model of Interest:</strong> ' + escapeHtml_(propertyInterest) + '</div>' +
          '<div><strong>Meetup / Map Pin:</strong> <a href="' + escapeHtml_(mapsPin) + '" style="color:#596C55;font-weight:600;">Open Anyana Tanza on Google Maps</a></div>' +
        '</div>' +
        '<p>Ipapakita namin ang actual floor layout, elevated streetscapes &amp; parks, Clubhouse amenities, at side-by-side Pag-IBIG / Bank computation—walang hard selling.</p>' +
        '<p>Reply lang sa email na ito kung kailangan i-adjust ang oras.</p>';

      try {
        sendCleanEmail_(
          email,
          'Confirmed: Anyana Tanza Tour on ' + Utilities.formatDate(startDt, TIMEZONE, 'MMM d, h:mm a'),
          plainText,
          wrapBrandedEmail_('Your Anyana Tour Is Confirmed', bodyHtml, settings),
          settings
        );
      } catch (e1) {
        console.warn('Booking confirmation email failed:', e1.message);
      }
    }

    const agentEmail = settings['Agent Email'] || Session.getEffectiveUser().getEmail();
    if (agentEmail) {
      try {
        MailApp.sendEmail({
          to: agentEmail,
          subject: 'Booked Anyana Viewing: ' + name + ' (' + formattedSlot + ')',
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
  if (!lock.tryLock(8000)) return;

  try {
    const ss = getSs_();
    const { inquiries } = ensureSheets_(ss);
    const settings = getSettingsMap_(ss);
    const lastRow = inquiries.getLastRow();
    if (lastRow < 2) return;

    const now = new Date();
    const rows = inquiries.getRange(2, 1, lastRow - 1, INQUIRY_HEADERS.length).getValues();
    const mapsPin = settings['Meetup Google Maps Pin'] || DEFAULT_SETTINGS['Meetup Google Maps Pin'];
    const viberLink = settings['Viber/WhatsApp Link'] || DEFAULT_SETTINGS['Viber/WhatsApp Link'];
    const bookingUrl = String(settings['Brochure Link'] || DEFAULT_SETTINGS['Brochure Link']).replace(/#.*$/, '') + '#get-started';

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

      if (bookingStr && status.toLowerCase() !== 'cancelled' && status.toLowerCase() !== 'completed') {
        const parts = bookingStr.split(/\s+/);
        const apptDt = parseManilaDateTime_(parts[0], parts[1] || '09:00');
        if (apptDt) {
          const hoursUntil = (apptDt.getTime() - now.getTime()) / 3600000;

          if (!rem24Sent && hoursUntil > 2 && hoursUntil <= 25) {
            const plain24 = [
              'Hi ' + name + ',',
              '',
              'Friendly reminder na naka-schedule ang Anyana Tanza viewing mo bukas (' + bookingStr + ' PHT) para sa ' + property + '.',
              'Google Maps Pin: ' + mapsPin,
              '',
              'Reply lang kung may kailangan i-adjust na oras.',
              '',
              'Daisy Jane Canilang · Inner SPARC Realty Corp.'
            ].join('\n');

            const body24 =
              '<p>Hi <strong>' + escapeHtml_(name) + '</strong>,</p>' +
              '<p>Quick reminder—naka-schedule ang iyong <strong>Anyana Tanza</strong> tour within 24 hours:</p>' +
              '<div style="background:#eeeee9;border:1px solid #deded9;border-radius:10px;padding:14px 16px;margin:14px 0;font-size:13.5px;">' +
                '<div><strong>Schedule:</strong> ' + escapeHtml_(bookingStr) + ' PHT</div>' +
                '<div><strong>Model Focus:</strong> ' + escapeHtml_(property) + '</div>' +
                '<div><strong>Google Maps Pin:</strong> <a href="' + escapeHtml_(mapsPin) + '" style="color:#596C55;font-weight:600;">Get Directions</a></div>' +
              '</div>' +
              '<p>Ready na ang printed floor plans at Pag-IBIG / Bank sample computations para ma-compare mo agad bukas. Reply lang kung kailangan i-adjust ang oras.</p>';

            sendCleanEmail_(
              email,
              'Reminder: Your Anyana Tanza Viewing (' + bookingStr + ')',
              plain24,
              wrapBrandedEmail_('24-Hour Viewing Reminder', body24, settings),
              settings
            );
            inquiries.getRange(rowNum, 11).setValue(true);
          }

          if (!rem2Sent && hoursUntil > 0.25 && hoursUntil <= 2.5) {
            const plain2 = [
              'Hi ' + name + ',',
              '',
              'See you in ~2 hours para sa iyong Anyana Tanza schedule (' + bookingStr + ' PHT).',
              'Meetup Pin: ' + mapsPin,
              'Viber / WhatsApp: ' + viberLink,
              '',
              'Message lang pag papunta ka na para ma-assist ka namin sa gate.',
              '',
              'Daisy Jane Canilang · Inner SPARC Realty Corp.'
            ].join('\n');

            const body2 =
              '<p>Hi <strong>' + escapeHtml_(name) + '</strong>,</p>' +
              '<p>See you in ~2 hours para sa iyong <strong>Anyana Tanza</strong> schedule (<strong>' + escapeHtml_(bookingStr) + ' PHT</strong>).</p>' +
              '<div style="background:#eeeee9;border:1px solid #deded9;border-radius:10px;padding:14px 16px;margin:14px 0;font-size:13.5px;">' +
                '<div><strong>Meetup Pin:</strong> <a href="' + escapeHtml_(mapsPin) + '" style="color:#596C55;font-weight:600;">Antero Soriano Hwy, Brgy. Sanja Mayor, Tanza, Cavite</a></div>' +
                '<div><strong>Direct Viber / WhatsApp:</strong> <a href="' + escapeHtml_(viberLink) + '" style="color:#596C55;font-weight:600;">Message Advisor</a>' + (phone ? ' (' + escapeHtml_(phone) + ')' : '') + '</div>' +
              '</div>' +
              '<p>I-message lang kami pag papunta ka na para ma-assist ka agad sa gate.</p>';

            sendCleanEmail_(
              email,
              'In 2 Hours: Anyana Tanza Viewing at ' + bookingStr,
              plain2,
              wrapBrandedEmail_('2-Hour Final Reminder', body2, settings),
              settings
            );
            inquiries.getRange(rowNum, 12).setValue(true);
          }
        }
      }

      if (!followUpSent && !bookingStr && status.toLowerCase() === 'new inquiry' && tsRaw) {
        const tsParts = tsRaw.split(/\s+/);
        const createdDt = parseManilaDateTime_(tsParts[0], tsParts[1] || '00:00');
        if (createdDt) {
          const hoursSinceInquiry = (now.getTime() - createdDt.getTime()) / 3600000;
          if (hoursSinceInquiry >= 24) {
            const plainFollow = [
              'Hi ' + name + ',',
              '',
              'Kumusta? Quick follow-up lang sa inquiry mo kahapon tungkol sa ' + property + ' sa Anyana Tanza.',
              'Kung gusto mong mag-review ng sample Pag-IBIG / Bank computation o mag-schedule ng 15-min Zoom / site tripping, pwede kang pumili ng slot dito:',
              bookingUrl,
              '',
              'Walang pressure—reply lang anytime kung may tanong ka.',
              '',
              'Daisy Jane Canilang · Inner SPARC Realty Corp.'
            ].join('\n');

            const bodyFollow =
              '<p>Hi <strong>' + escapeHtml_(name) + '</strong>,</p>' +
              '<p>Quick check-in lang—nakita ko ang inquiry mo kahapon tungkol sa <strong>' + escapeHtml_(property) + '</strong> sa Anyana Tanza.</p>' +
              '<p>Kung gusto mong makita kung bakit lumilipat ang mga pamilya sa 200-hectare township na ito (wide tree-lined roads, resort pools, 24/7 security, at 25 mins lang sa CAVITEX), pwede tayong mag-quick 15-min Zoom review o site tripping anytime this week.</p>' +
              '<p style="margin:16px 0;"><a href="' + escapeHtml_(bookingUrl) + '" style="display:inline-block;background:#596C55;color:#ffffff;text-decoration:none;font-weight:600;font-size:13px;padding:11px 20px;border-radius:999px;">Pick a Viewing or Zoom Slot</a></p>' +
              '<p>Walang pressure—reply lang anytime kung may tanong ka.</p>';

            sendCleanEmail_(
              email,
              'Following up on your Anyana Tanza inquiry (' + property + ')',
              plainFollow,
              wrapBrandedEmail_('Quick Check-In on Your Inquiry', bodyFollow, settings),
              settings
            );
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

function getPortalData_() {
  const ss = getSs_();
  const { inquiries } = ensureSheets_(ss);
  const settings = getSettingsMap_(ss);
  const lastRow = inquiries.getLastRow();
  const leads = [];
  const stats = { total: 0, newInquiries: 0, booked: 0, followUpNeeded: 0, completed: 0 };

  if (lastRow >= 2) {
    const rows = inquiries.getRange(2, 1, lastRow - 1, INQUIRY_HEADERS.length).getValues();
    rows.forEach(function (r, idx) {
      const status = String(r[7] || 'New Inquiry');
      const stLower = status.toLowerCase();
      stats.total++;
      if (stLower === 'new inquiry') stats.newInquiries++;
      else if (stLower === 'booked') stats.booked++;
      else if (stLower === 'follow-up needed') stats.followUpNeeded++;
      else if (stLower === 'completed') stats.completed++;

      leads.push({
        rowNumber: idx + 2,
        id: String(r[0] || ''),
        timestamp: String(r[1] || ''),
        name: String(r[2] || ''),
        email: String(r[3] || ''),
        phone: String(r[4] || '').replace(/^'/, ''),
        propertyInterest: String(r[5] || ''),
        message: String(r[6] || ''),
        status: status,
        bookingDateTime: String(r[8] || ''),
        calendarEventId: String(r[9] || ''),
        rem24Sent: Boolean(r[10]),
        rem2Sent: Boolean(r[11]),
        followUpSent: Boolean(r[12])
      });
    });
  }

  const emailThreads = [];
  try {
    const threads = GmailApp.search('in:inbox (anyana OR tanza OR computation OR tripping OR inquiry)', 0, 15);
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
    stats: stats,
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

  const ss = getSs_();
  const settings = getSettingsMap_(ss);
  const paragraphs = body.split(/\n+/).map(function (line) {
    return '<p>' + escapeHtml_(line) + '</p>';
  }).join('');

  sendCleanEmail_(
    to,
    subject,
    body,
    wrapBrandedEmail_(subject, paragraphs, settings),
    settings
  );

  if (inquiryId) {
    const { inquiries } = ensureSheets_(ss);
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
  const rows = lastRow >= 2 ? settingsSheet.getRange(2, 1, lastRow - 1, 3).getValues() : [];
  const existingIdx = {};
  rows.forEach(function (r, idx) {
    const k = String(r[0] || '').trim();
    if (k) existingIdx[k] = idx;
  });

  keys.forEach(function (k) {
    if (incoming[k] !== undefined) {
      const valStr = String(incoming[k]).trim();
      if (existingIdx[k] !== undefined) {
        rows[existingIdx[k]][1] = valStr;
        rows[existingIdx[k]][2] = nowStr;
      } else {
        rows.push([k, valStr, nowStr]);
      }
    }
  });

  if (rows.length > 0) {
    settingsSheet.getRange(2, 1, rows.length, 3).setValues(rows);
  }

  return { success: true, message: 'Availability & portal settings saved.' };
}