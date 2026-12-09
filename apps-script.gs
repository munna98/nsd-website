/**
 * NSD Associates — Google Apps Script Backend
 * -------------------------------------------
 * Handles:
 *  1. Lead capture (Enquiry & Brochure forms) -> saves to "Leads" sheet + sends email alerts
 *  2. Analytics events (visits, WhatsApp taps, email/phone copies, downloads) -> saves to "Events" sheet
 *  3. Authenticated Admin Dashboard API (doGet) + lead status/notes updates for admin.html
 *
 * Setup:
 *  1. Open Google Sheets -> Extensions -> Apps Script.
 *  2. Paste this entire file and replace ADMIN_KEY below with a strong secret passcode.
 *  3. Deploy -> New deployment -> Web app -> Execute as: Me -> Who has access: Anyone.
 *  4. Paste the Web App URL into CONFIG.FORM_ENDPOINT in index.html (and in admin.html).
 */

const NOTIFY_EMAIL = 'info@nsdassociates.com, adbluemfg@gmail.com';
const ADMIN_KEY = 'CHANGE_THIS_TO_A_STRONG_PASSCODE';
const AUTO_REPLY_VISITOR = true;

function getOrCreateSheet_(name, headers) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
  }
  if (sh.getLastRow() === 0 && headers && headers.length) {
    sh.appendRow(headers);
    sh.getRange(1, 1, 1, headers.length).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

const LEAD_HEADERS = [
  'ID', 'Timestamp', 'Type', 'Name', 'Phone', 'Email',
  'Location / Country', 'Capacity', 'Message', 'Status',
  'Notes', 'Language', 'Timezone'
];

const EVENT_HEADERS = [
  'Timestamp', 'Event', 'Detail', 'Language', 'Country', 'Timezone', 'Locale'
];

function jsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function isAuthorized_(key) {
  return ADMIN_KEY && ADMIN_KEY !== 'CHANGE_THIS_TO_A_STRONG_PASSCODE' && key === ADMIN_KEY;
}

function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const data = JSON.parse(raw);

    // 1. Admin update lead (status / notes)
    if (data.action === 'update_lead') {
      if (!isAuthorized_(data.key)) {
        return jsonOut_({ ok: false, error: 'Unauthorized' });
      }
      return jsonOut_(updateLeadRow_(data.id, data.status, data.notes));
    }

    // 2. Analytics event
    if (data.action === 'event' || (data.t && !data.type)) {
      const evSheet = getOrCreateSheet_('Events', EVENT_HEADERS);
      evSheet.appendRow([
        new Date(data.ts || Date.now()).toISOString(),
        data.t || '',
        data.d || '',
        data.lang || '',
        data.country || '',
        data.tz || '',
        data.locale || ''
      ]);
      return jsonOut_({ ok: true });
    }

    // 3. Lead submission (enquiry or brochure)
    const leadSheet = getOrCreateSheet_('Leads', LEAD_HEADERS);
    const id = Utilities.getUuid().slice(0, 8).toUpperCase();
    const tsIso = new Date(data.ts || Date.now()).toISOString();
    const loc = data.location || data.country || '';

    leadSheet.appendRow([
      id,
      tsIso,
      data.type || 'enquiry',
      data.name || '',
      data.phone || '',
      data.email || '',
      loc,
      data.capacity || '',
      data.message || '',
      'New',
      '',
      data.lang || 'en',
      data.tz || ''
    ]);

    sendLeadNotification_(id, data, loc, tsIso);
    return jsonOut_({ ok: true, id: id });
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err) });
  }
}

function doGet(e) {
  try {
    const p = (e && e.parameter) ? e.parameter : {};
    if (!isAuthorized_(p.key)) {
      return jsonOut_({ ok: false, error: 'Invalid or missing admin passcode (or ADMIN_KEY not customized yet).' });
    }

    // Optional GET-based lead update for maximum browser compatibility
    if (p.action === 'update') {
      return jsonOut_(updateLeadRow_(p.id, p.status, p.notes));
    }

    const leadSheet = getOrCreateSheet_('Leads', LEAD_HEADERS);
    const evSheet = getOrCreateSheet_('Events', EVENT_HEADERS);

    const leads = readRows_(leadSheet, 500).map(function (r) {
      return {
        id: r[0],
        ts: r[1],
        type: r[2],
        name: r[3],
        phone: r[4],
        email: r[5],
        location: r[6],
        capacity: r[7],
        message: r[8],
        status: r[9] || 'New',
        notes: r[10] || '',
        lang: r[11] || 'en',
        tz: r[12] || ''
      };
    });

    const events = readRows_(evSheet, 3000).map(function (r) {
      return {
        ts: r[0],
        t: r[1],
        d: r[2],
        lang: r[3],
        country: r[4],
        tz: r[5],
        locale: r[6]
      };
    });

    return jsonOut_({
      ok: true,
      generatedAt: new Date().toISOString(),
      leads: leads,
      events: events
    });
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err) });
  }
}

function readRows_(sheet, limit) {
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow <= 1 || lastCol === 0) return [];
  const count = Math.min(lastRow - 1, limit);
  const startRow = lastRow - count + 1;
  const rows = sheet.getRange(startRow, 1, count, lastCol).getValues();
  rows.reverse(); // newest first
  return rows;
}

function updateLeadRow_(id, status, notes) {
  if (!id) return { ok: false, error: 'Missing lead ID' };
  const sheet = getOrCreateSheet_('Leads', LEAD_HEADERS);
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return { ok: false, error: 'No leads found' };

  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === String(id)) {
      const row = i + 2;
      if (status !== undefined && status !== null && status !== '') {
        sheet.getRange(row, 10).setValue(status);
      }
      if (notes !== undefined && notes !== null) {
        sheet.getRange(row, 11).setValue(notes);
      }
      return { ok: true, id: id };
    }
  }
  return { ok: false, error: 'Lead ID not found' };
}

function sendLeadNotification_(id, data, loc, tsIso) {
  const isBrochure = data.type === 'brochure';
  const subject = isBrochure
    ? `[NSD Website] Brochure Download: ${data.name || 'Visitor'} (${loc || 'Unknown'})`
    : `[NSD Website] New Quotation Enquiry: ${data.name || 'Visitor'} (${data.capacity || 'Capacity N/A'})`;

  const body = [
    `Lead ID: ${id}`,
    `Type: ${isBrochure ? 'Brochure Request' : 'Plant Quotation Enquiry'}`,
    `Time: ${tsIso}`,
    '',
    `Name: ${data.name || '-'}`,
    `Phone: ${data.phone || '-'}`,
    `Email: ${data.email || '-'}`,
    `Location / Country: ${loc || '-'}`,
    `Target Capacity: ${data.capacity || '-'}`,
    `Message: ${data.message || '-'}`,
    '',
    `Language: ${data.lang || 'en'} | Timezone: ${data.tz || '-'}`
  ].join('\n');

  const opts = {};
  if (data.email && String(data.email).indexOf('@') > -1) {
    opts.replyTo = String(data.email).trim();
  }
  MailApp.sendEmail(NOTIFY_EMAIL, subject, body, opts);

  if (AUTO_REPLY_VISITOR && !isBrochure && data.email && String(data.email).indexOf('@') > -1) {
    const replySub = 'We received your AdBlue/DEF Plant enquiry — NSD Associates';
    const replyBody = [
      `Dear ${data.name || 'Sir/Madam'},`,
      '',
      'Thank you for contacting NSD Associates regarding an AdBlue / DEF manufacturing plant.',
      `Reference ID: ${id}`,
      data.capacity ? `Requested Capacity: ${data.capacity}` : '',
      loc ? `Project Location: ${loc}` : '',
      '',
      'Our engineering team will review your requirements and get back to you shortly by phone, WhatsApp, or email.',
      'For urgent enquiries, you can reach us directly on WhatsApp/Phone: +91 999 5986 999.',
      '',
      'Best regards,',
      'NSD Associates',
      'Kavanur, Malappuram, Kerala 673639, India',
      'info@nsdassociates.com | +91 999 5986 999'
    ].filter(Boolean).join('\n');

    try {
      MailApp.sendEmail(String(data.email).trim(), replySub, replyBody);
    } catch (ignore) {}
  }
}
