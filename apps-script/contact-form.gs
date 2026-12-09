/**
 * Atrelo Efficiency — contact form backend (Google Apps Script web app).
 *
 * Bound to the "Leads Atrelo" Google Sheet in admin@atreloefficiency.com.
 * For each submission from atreloefficiency.com it:
 *   1. saves a row in the "Leads" sheet,
 *   2. emails the lead to admin@ (reply goes straight to the client),
 *   3. sends the client an automatic confirmation from admin@.
 *
 * Deploy: Deploy > New deployment > Web app
 *   Execute as: Me (admin@atreloefficiency.com)   Who has access: Anyone
 * The /exec URL goes in FORM_ENDPOINT in index.html.
 * This file is the source of truth; paste it into the Apps Script editor after changes
 * and use Deploy > Manage deployments > Edit > New version (the URL stays the same).
 */

const NOTIFY_TO = 'admin@atreloefficiency.com';
const SHEET_NAME = 'Leads';
const WHATSAPP_URL = 'https://wa.me/17879234248';
const HEADERS = ['Fecha', 'Nombre', 'Empresa', 'Email', 'Teléfono', 'Servicio', 'Tamaño del equipo', 'Mensaje', 'Página', 'Nota'];

function doPost(e) {
  const p = (e && e.parameter) || {};
  try {
    // Honeypot: a hidden field real visitors never see. Browser autofill can still fill it,
    // so a filled honeypot never drops the lead: it is saved and emailed, flagged as possible spam.
    const suspicious = Boolean(p._honey || p.hp_check);

    const lead = {
      name: clean_(p.name, 120),
      company: clean_(p.company, 160),
      email: clean_(p.email, 200).toLowerCase(),
      phone: clean_(p.phone, 40),
      service: clean_(p.service, 80),
      teamSize: clean_(p.team_size, 60),
      message: clean_(p.message, 5000),
      page: clean_(p.page, 300)
    };
    lead.suspicious = suspicious;
    if (!lead.name || !lead.message || !/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(lead.email)) {
      console.warn('Rejected: invalid fields', JSON.stringify({ name: !!lead.name, email: lead.email, message: !!lead.message }));
      return json_({ ok: false, error: 'invalid' });
    }
    if (isRateLimited_(lead.email)) {
      console.warn('Rejected: rate limited', lead.email);
      return json_({ ok: false, error: 'rate_limited' });
    }

    saveLead_(lead);
    notifyAdmin_(lead);
    // No auto-reply for likely bots, so the address of a stranger is never mailed by a spam bot.
    if (!suspicious) autoReply_(lead);
    console.log('Lead processed', lead.email, suspicious ? '(possible spam)' : '');
    return json_({ ok: true });
  } catch (err) {
    console.error(err);
    return json_({ ok: false, error: 'server' });
  }
}

function doGet() {
  return json_({ ok: true, service: 'Atrelo contact form' });
}

function saveLead_(lead) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(SHEET_NAME);
    if (!sheet) sheet = ss.insertSheet(SHEET_NAME);
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(HEADERS);
      sheet.setFrozenRows(1);
    }
    // Keeps the header row current when columns are added later.
    sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold');
    // Leading apostrophe stops a value like "=HYPERLINK(...)" from running as a formula.
    const safe = v => (/^[=+\-@]/.test(v) ? "'" + v : v);
    sheet.appendRow([new Date(), lead.name, lead.company, lead.email, lead.phone, lead.service,
      lead.teamSize, lead.message, lead.page, lead.suspicious ? 'Posible spam (campo oculto lleno)' : ''].map(v => (typeof v === 'string' ? safe(v) : v)));
  } finally {
    lock.releaseLock();
  }
}

function notifyAdmin_(lead) {
  const rows = [
    ['Nombre', lead.name], ['Empresa', lead.company], ['Email', lead.email],
    ['Teléfono', lead.phone], ['Servicio', lead.service], ['Tamaño del equipo', lead.teamSize],
    ['Mensaje', lead.message]
  ];
  const plain = rows.map(r => r[0] + ': ' + (r[1] || '—')).join('\n') +
    '\n\nResponde a este correo para contestarle directo al cliente.';
  const html =
    '<div style="font-family:Arial,sans-serif;font-size:14px;color:#1a1a2e">' +
    '<h2 style="margin:0 0 12px;color:#4b3fd1">Nuevo lead desde atreloefficiency.com</h2>' +
    '<table cellpadding="8" style="border-collapse:collapse">' +
    rows.map(r =>
      '<tr><td style="border-bottom:1px solid #eee;font-weight:bold;vertical-align:top">' + r[0] + '</td>' +
      '<td style="border-bottom:1px solid #eee;white-space:pre-wrap">' + (esc_(r[1]) || '—') + '</td></tr>'
    ).join('') +
    '</table>' +
    '<p style="color:#666">Responde a este correo para contestarle directo al cliente. ' +
    'Queda guardado en el Sheet "Leads Atrelo".</p></div>';

  MailApp.sendEmail({
    to: NOTIFY_TO,
    subject: (lead.suspicious ? '[Posible spam] ' : '') +
      'Nuevo lead: ' + lead.name + (lead.service ? ' — ' + lead.service : ''),
    body: plain,
    htmlBody: html,
    replyTo: lead.email,
    name: 'Web Atrelo Efficiency'
  });
}

function autoReply_(lead) {
  const first = esc_(lead.name.split(/\s+/)[0]);
  const plain =
    'Hola ' + lead.name.split(/\s+/)[0] + ',\n\n' +
    'Gracias por escribirnos. Recibimos tu mensaje y te contactaremos en un día laborable ' +
    'para coordinar tu consulta gratis.\n' +
    'Si es urgente, escríbenos por WhatsApp: ' + WHATSAPP_URL + '\n\n' +
    '—\n\nHi ' + lead.name.split(/\s+/)[0] + ',\n\n' +
    'Thanks for reaching out. We received your message and will get back to you within one ' +
    'business day to schedule your free consultation.\n' +
    'Need something sooner? Message us on WhatsApp: ' + WHATSAPP_URL + '\n\n' +
    'Jesiel N. Jiménez\nAtrelo Efficiency · Puerto Rico\nhttps://atreloefficiency.com';
  const html =
    '<div style="font-family:Arial,sans-serif;font-size:15px;line-height:1.6;color:#1a1a2e;max-width:560px">' +
    '<p>Hola ' + first + ',</p>' +
    '<p>Gracias por escribirnos. Recibimos tu mensaje y te contactaremos en <strong>un día laborable</strong> ' +
    'para coordinar tu consulta gratis.</p>' +
    '<p>Si es urgente, escríbenos por <a href="' + WHATSAPP_URL + '">WhatsApp</a>.</p>' +
    '<hr style="border:none;border-top:1px solid #eee;margin:20px 0">' +
    '<p>Hi ' + first + ',</p>' +
    '<p>Thanks for reaching out. We received your message and will get back to you within ' +
    '<strong>one business day</strong> to schedule your free consultation.</p>' +
    '<p>Need something sooner? Message us on <a href="' + WHATSAPP_URL + '">WhatsApp</a>.</p>' +
    '<p style="margin-top:24px">Jesiel N. Jiménez<br>' +
    '<strong>Atrelo Efficiency</strong> · Puerto Rico<br>' +
    '<a href="https://atreloefficiency.com">atreloefficiency.com</a></p></div>';

  MailApp.sendEmail({
    to: lead.email,
    subject: 'Recibimos tu mensaje / We received your message — Atrelo Efficiency',
    body: plain,
    htmlBody: html,
    replyTo: NOTIFY_TO,
    name: 'Atrelo Efficiency'
  });
}

// At most 3 submissions per email address every 10 minutes, and 40 per hour overall.
function isRateLimited_(email) {
  const cache = CacheService.getScriptCache();
  const bump = (key, ttl) => {
    const n = Number(cache.get(key) || 0) + 1;
    cache.put(key, String(n), ttl);
    return n;
  };
  return bump('e:' + email, 600) > 3 || bump('global', 3600) > 40;
}

function clean_(v, max) {
  return String(v == null ? '' : v).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '').trim().slice(0, max);
}

function esc_(s) {
  return String(s || '').replace(/[&<>"']/g, c =>
    ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c]);
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
