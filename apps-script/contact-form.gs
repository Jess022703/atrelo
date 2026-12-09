/**
 * Atrelo Efficiency — contact form backend (Google Apps Script web app).
 *
 * Bound to the "Leads Atrelo" Google Sheet in admin@atreloefficiency.com.
 * For each submission from atreloefficiency.com it:
 *   1. researches the lead (company domain, phone, quick search links) and estimates a price,
 *   2. saves everything as a row in the "Leads" sheet,
 *   3. sends the client a branded confirmation from admin@ (Spanish + English),
 *   4. emails admin@ a quote-request card (Reply goes straight to the client).
 *
 * Deploy: Deploy > New deployment > Web app
 *   Execute as: Me (admin@atreloefficiency.com)   Who has access: Anyone
 * The /exec URL goes in FORM_ENDPOINT in index.html.
 * This file is the source of truth; paste it into the Apps Script editor after changes
 * and use Deploy > Manage deployments > Edit > New version (the URL stays the same).
 * If a change needs a new permission, run authorize() once from the editor first.
 */

const NOTIFY_TO = 'admin@atreloefficiency.com';
const SHEET_NAME = 'Leads';
const SITE_URL = 'https://atreloefficiency.com';
const LOGO_URL = 'https://atreloefficiency.com/favicon-192x192.png';
const WHATSAPP_URL = 'https://wa.me/17879234248';
const BRAND = { dark: '#0b0a1c', purple: '#6a52f0', blue: '#3f6dff', text: '#1a1a2e', muted: '#6b7090', line: '#ececf3', soft: '#f5f4fe' };
const HEADERS = ['Fecha', 'Nombre', 'Empresa', 'Email', 'Teléfono', 'Servicio', 'Tamaño del equipo', 'Mensaje',
  'Página', 'Nota', 'Estimado', 'Sitio web', 'Ubicación del teléfono'];

// Starting prices from the price list (Lista de precios Atrelo). Setup prices scale with team size.
const PRICING = {
  'Website': { es: 'Página web', setup: 500, extra: 'Con automatizaciones desde $1,200 · hosting $40/mes' },
  'WhatsApp AI Chatbot': { es: 'Chatbot de WhatsApp con IA', setup: 800, monthly: 120 },
  'AI Automation': { es: 'Automatización con IA', setup: 450, extra: 'Paquete de 3–5 automatizaciones desde $1,500' },
  'Atrelo CRM': { es: 'Atrelo CRM', setup: 300, monthly: 79, extra: 'Planes $79 / $149 / $249 al mes; la instalación es pago único' },
  'Custom Software Development': { es: 'Software a la medida', range: [2500, 20000],
    extra: 'Herramienta $2.5k–4k · sistema 3–5 módulos $5k–10k · completo $10k–20k · app móvil +$4k–8k' },
  'Not sure yet': { es: 'Aún no sabe' }
};
const SIZE_MULTIPLIER = {
  '1–5 employees': { es: 'Micro (1–5 empleados)', x: 1 },
  '6–25 employees': { es: 'Pyme (6–25 empleados)', x: 1.5 },
  '26–100 employees': { es: 'Mediana (26–100 empleados)', x: 2.5 },
  '100+ / Corporate': { es: 'Corporativo (100+)', x: null },
  'Government': { es: 'Gobierno', x: null }
};
const FREE_EMAIL = /^(gmail|googlemail|hotmail|outlook|live|msn|yahoo|ymail|icloud|me|mac|aol|proton|protonmail|pm|gmx|zoho|mail|yandex|hey)\./i;

function doPost(e) {
  const p = (e && e.parameter) || {};
  try {
    // Honeypot: a hidden field real visitors never see. A filled one only flags the lead, never drops it.
    const suspicious = Boolean(p._honey || p.hp_check);
    const lead = {
      name: clean_(p.name, 120),
      company: clean_(p.company, 160),
      email: clean_(p.email, 200).toLowerCase(),
      phone: clean_(p.phone, 40),
      service: clean_(p.service, 80),
      teamSize: clean_(p.team_size, 60),
      message: clean_(p.message, 5000),
      page: clean_(p.page, 300),
      suspicious: suspicious,
      date: new Date()
    };
    if (!lead.name || !lead.message || !/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(lead.email)) {
      console.warn('Rejected: invalid fields', JSON.stringify({ name: !!lead.name, email: lead.email, message: !!lead.message }));
      return json_({ ok: false, error: 'invalid' });
    }
    if (isRateLimited_(lead.email)) {
      console.warn('Rejected: rate limited', lead.email);
      return json_({ ok: false, error: 'rate_limited' });
    }

    lead.estimate = estimate_(lead);
    lead.research = research_(lead);
    saveLead_(lead);
    // No auto-reply for likely bots, so a spam bot can never make us mail a stranger.
    if (!suspicious) autoReply_(lead);
    notifyAdmin_(lead);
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

// Run once from the editor whenever a new permission is needed (it asks for authorization).
function authorize() {
  SpreadsheetApp.getActiveSpreadsheet().getName();
  MailApp.getRemainingDailyQuota();
}

/* ─────────────── Price estimate (internal, never shown to the client) ─────────────── */

function estimate_(lead) {
  const svc = PRICING[lead.service];
  const size = SIZE_MULTIPLIER[lead.teamSize];
  if (!svc || (!svc.setup && !svc.range)) {
    return { summary: 'Sin estimado: definir el servicio en la llamada', lines: [] };
  }
  const lines = [];
  let summary;
  if (svc.range) {
    summary = 'Cotización por proyecto: ' + money_(svc.range[0]) + '–' + money_(svc.range[1]);
    lines.push('No dar precio final: ofrecer llamada o reunión gratis para cotizar.');
  } else if (!size || size.x === null) {
    summary = 'Cotización personalizada (desde ' + money_(svc.setup * 4) + ')';
    lines.push('Corporativo o gobierno: base ' + money_(svc.setup) + ' × 4 como punto de partida.');
  } else {
    summary = 'Desde ' + money_(svc.setup * size.x) + (svc.monthly ? ' + ' + money_(svc.monthly) + '/mes' : '');
    lines.push('Base ' + money_(svc.setup) + (size.x !== 1 ? ' × ' + size.x + ' (' + size.es + ')' : ' (' + size.es + ')') + '.');
  }
  if (svc.extra) lines.push(svc.extra + '.');
  lines.push('Pago: 50% al comenzar y 50% al entregar (más de $5,000: 40/30/30).');
  return { summary: summary, lines: lines };
}

/* ─────────────── Lead research ─────────────── */

function research_(lead) {
  // A business email (not Gmail, Hotmail...) points to the company's own domain, so its website is a click away.
  // The site is linked, not fetched: fetching needs the "external service" permission, which this account won't grant.
  const r = { domain: '', website: '', phone: null, links: [] };
  const domain = lead.email.split('@')[1] || '';
  if (domain && !FREE_EMAIL.test(domain) && domain !== 'atreloefficiency.com') {
    r.domain = domain;
    r.website = 'https://' + domain;
  }

  r.phone = phoneInfo_(lead.phone);

  const who = '"' + lead.name + '"' + (lead.company ? ' ' + lead.company : (r.domain ? ' ' + r.domain : ''));
  r.links.push(['Buscar en Google', 'https://www.google.com/search?q=' + encodeURIComponent(who)]);
  r.links.push(['Buscar en LinkedIn', 'https://www.linkedin.com/search/results/all/?keywords=' +
    encodeURIComponent(lead.name + (lead.company ? ' ' + lead.company : ''))]);
  if (lead.company) {
    r.links.push(['Empresa en Google Maps', 'https://www.google.com/maps/search/' +
      encodeURIComponent(lead.company + ' Puerto Rico')]);
  }
  return r;
}

function phoneInfo_(raw) {
  let d = String(raw || '').replace(/\D/g, '');
  if (d.length === 10) d = '1' + d;
  if (d.length !== 11 || d[0] !== '1') return raw ? { display: raw, wa: '', tel: '', region: 'Formato no reconocido' } : null;
  const area = d.slice(1, 4);
  const region = (area === '787' || area === '939') ? 'Puerto Rico' : 'EE. UU. / Canadá (área ' + area + ')';
  return {
    display: '+1 (' + area + ') ' + d.slice(4, 7) + '-' + d.slice(7),
    wa: 'https://wa.me/' + d,
    tel: 'tel:+' + d,
    region: region
  };
}

/* ─────────────── Sheet ─────────────── */

function saveLead_(lead) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(SHEET_NAME);
    if (!sheet) sheet = ss.insertSheet(SHEET_NAME);
    if (sheet.getLastRow() === 0) sheet.setFrozenRows(1);
    // Keeps the header row current when columns are added later.
    sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold');
    const r = lead.research;
    const row = [lead.date, lead.name, lead.company, lead.email, r.phone ? r.phone.display : '', lead.service,
      lead.teamSize, lead.message, lead.page, lead.suspicious ? 'Posible spam (campo oculto lleno)' : '',
      lead.estimate.summary, r.website,
      r.phone ? r.phone.region : ''];
    // Leading apostrophe stops a value like "=HYPERLINK(...)" from running as a formula.
    sheet.appendRow(row.map(v => (typeof v === 'string' && /^[=+\-@]/.test(v) ? "'" + v : v)));
  } finally {
    lock.releaseLock();
  }
}

/* ─────────────── Email to admin@: quote request card ─────────────── */

function notifyAdmin_(lead) {
  const r = lead.research;
  const svcEs = (PRICING[lead.service] || {}).es || lead.service || '—';
  const sizeEs = (SIZE_MULTIPLIER[lead.teamSize] || {}).es || lead.teamSize || '—';
  const sheetUrl = SpreadsheetApp.getActiveSpreadsheet().getUrl();
  const replySubject = 'Re: tu solicitud a Atrelo Efficiency — ' + svcEs;

  const actions = [button_('Responder por email', 'mailto:' + lead.email + '?subject=' + encodeURIComponent(replySubject), BRAND.purple)];
  if (r.phone && r.phone.wa) {
    actions.push(button_('WhatsApp', r.phone.wa, '#1fa855'));
    actions.push(button_('Llamar', r.phone.tel, BRAND.dark));
  }

  const research = [];
  if (r.domain) {
    research.push(['Email de empresa', esc_(r.domain)]);
    research.push(['Su página web', link_(r.website, r.domain) + ' (revisa si existe y qué ofrecen)']);
  } else {
    research.push(['Email', 'Correo personal (' + esc_(lead.email.split('@')[1]) + '): no hay web de empresa que revisar.']);
  }
  if (r.phone) research.push(['Teléfono', esc_(r.phone.display) + ' · ' + esc_(r.phone.region)]);
  research.push(['Buscar', r.links.map(l => link_(l[1], l[0])).join(' &nbsp;·&nbsp; ')]);

  const body =
    (lead.suspicious ? notice_('Posible spam: el campo oculto anti-bots llegó lleno. Revísalo antes de responder.') : '') +
    '<p style="margin:0 0 4px;font-size:13px;color:' + BRAND.muted + ';text-transform:uppercase;letter-spacing:.08em">Nueva solicitud de cotización</p>' +
    '<h1 style="margin:0 0 4px;font-size:24px;color:' + BRAND.text + '">' + esc_(lead.name) + '</h1>' +
    '<p style="margin:0 0 20px;font-size:15px;color:' + BRAND.muted + '">' +
    esc_(lead.company || 'Sin empresa indicada') + ' · ' + esc_(svcEs) + ' · ' + esc_(sizeEs) + '</p>' +
    '<div style="margin:0 0 24px">' + actions.join(' ') + '</div>' +
    section_('Datos de contacto', table_([
      ['Nombre', esc_(lead.name)],
      ['Empresa', esc_(lead.company) || '—'],
      ['Email', link_('mailto:' + lead.email, lead.email)],
      ['Teléfono', r.phone ? esc_(r.phone.display) : '—'],
      ['Servicio', esc_(svcEs)],
      ['Tamaño', esc_(sizeEs)],
      ['Recibido', esc_(fechaEs_(lead.date))]
    ])) +
    section_('Mensaje', '<div style="font-size:15px;line-height:1.6;color:' + BRAND.text + ';white-space:pre-wrap;background:' +
      BRAND.soft + ';border-radius:10px;padding:14px 16px">' + esc_(lead.message) + '</div>') +
    section_('Estimado orientativo (uso interno)',
      '<p style="margin:0 0 8px;font-size:20px;font-weight:bold;color:' + BRAND.purple + '">' + esc_(lead.estimate.summary) + '</p>' +
      lead.estimate.lines.map(l => '<p style="margin:0 0 4px;font-size:13px;color:' + BRAND.muted + '">' + esc_(l) + '</p>').join('') +
      '<p style="margin:8px 0 0;font-size:12px;color:' + BRAND.muted + '">No ofrecer descuentos ni fechas de entrega sin aprobación.</p>') +
    section_('Investigación rápida', table_(research)) +
    '<p style="margin:24px 0 0;font-size:13px;color:' + BRAND.muted + '">Responder a este correo le escribe directo a ' +
    esc_(lead.email) + '. Guardado en ' + link_(sheetUrl, 'Leads Atrelo') + '.</p>';

  const plain = [
    'Nueva solicitud de cotización' + (lead.suspicious ? ' (POSIBLE SPAM)' : ''),
    '', 'Nombre: ' + lead.name, 'Empresa: ' + (lead.company || '—'), 'Email: ' + lead.email,
    'Teléfono: ' + (r.phone ? r.phone.display + ' (' + r.phone.region + ')' : '—'),
    'Servicio: ' + svcEs, 'Tamaño: ' + sizeEs, '', 'Mensaje:', lead.message, '',
    'Estimado (interno): ' + lead.estimate.summary,
    r.website ? 'Web: ' + r.website : '',
    '', 'Leads: ' + sheetUrl
  ].join('\n');

  MailApp.sendEmail({
    to: NOTIFY_TO,
    subject: (lead.suspicious ? '[Posible spam] ' : '') + 'Cotización: ' + svcEs + ' — ' + lead.name +
      (lead.company ? ' (' + lead.company + ')' : ''),
    body: plain,
    htmlBody: layout_(body, 'Panel de leads · atreloefficiency.com'),
    replyTo: lead.email,
    name: 'Atrelo Leads'
  });
}

/* ─────────────── Auto-reply to the client ─────────────── */

function autoReply_(lead) {
  const first = lead.name.split(/\s+/)[0];
  const svc = PRICING[lead.service] || {};
  const size = SIZE_MULTIPLIER[lead.teamSize] || {};
  const summary = table_([
    ['Servicio / Service', esc_(svc.es ? svc.es + ' · ' + lead.service : lead.service || '—')],
    ['Tamaño / Team size', esc_(size.es ? size.es : lead.teamSize || '—')],
    ['Empresa / Company', esc_(lead.company) || '—']
  ]);
  const steps = (items) => '<table role="presentation" cellpadding="0" cellspacing="0" style="width:100%">' +
    items.map((s, i) =>
      '<tr><td style="width:34px;vertical-align:top;padding:0 0 12px">' +
      '<div style="width:26px;height:26px;border-radius:13px;background:' + BRAND.purple +
      ';color:#fff;font-size:13px;font-weight:bold;text-align:center;line-height:26px">' + (i + 1) + '</div></td>' +
      '<td style="vertical-align:top;padding:3px 0 12px;font-size:15px;line-height:1.5;color:' + BRAND.text + '">' + s + '</td></tr>'
    ).join('') + '</table>';

  const body =
    '<h1 style="margin:0 0 12px;font-size:24px;color:' + BRAND.text + '">¡Gracias, ' + esc_(first) + '!</h1>' +
    '<p style="margin:0 0 20px;font-size:15px;line-height:1.6;color:' + BRAND.text + '">' +
    'Recibimos tu solicitud. Jesiel la revisará personalmente y te contactará en <strong>un día laborable</strong> ' +
    'para coordinar tu consulta gratis de 30 minutos.</p>' +
    section_('Tu solicitud / Your request', summary) +
    section_('Próximos pasos', steps([
      'Revisamos tu mensaje y las necesidades de tu negocio.',
      'Te contactamos por email o WhatsApp para coordinar una llamada.',
      'En la consulta gratis te damos un plan claro y una cotización.'
    ])) +
    '<div style="margin:4px 0 28px">' + button_('Escríbenos por WhatsApp', WHATSAPP_URL, '#1fa855') + ' ' +
    button_('Visita nuestra web', SITE_URL, BRAND.purple) + '</div>' +
    '<div style="border-top:1px solid ' + BRAND.line + ';padding-top:22px">' +
    '<p style="margin:0 0 8px;font-size:13px;color:' + BRAND.muted + ';text-transform:uppercase;letter-spacing:.08em">English</p>' +
    '<p style="margin:0;font-size:14px;line-height:1.6;color:' + BRAND.muted + '">Hi ' + esc_(first) +
    ', thanks for reaching out. We received your request and will contact you within one business day to schedule ' +
    'your free 30-minute consultation. Need something sooner? ' + link_(WHATSAPP_URL, 'Message us on WhatsApp') + '.</p></div>' +
    '<p style="margin:28px 0 0;font-size:15px;line-height:1.5;color:' + BRAND.text + '">Saludos,<br>' +
    '<strong>Jesiel N. Jiménez</strong><br><span style="color:' + BRAND.muted + '">Fundador · Atrelo Efficiency</span></p>';

  const plain =
    'Hola ' + first + ',\n\nRecibimos tu solicitud. Jesiel la revisará personalmente y te contactará en un día laborable ' +
    'para coordinar tu consulta gratis de 30 minutos.\n\nServicio: ' + (svc.es || lead.service || '—') +
    '\nTamaño: ' + (size.es || lead.teamSize || '—') + '\n\nWhatsApp: ' + WHATSAPP_URL + '\n\n—\n\nHi ' + first +
    ', thanks for reaching out. We will contact you within one business day to schedule your free consultation.\n\n' +
    'Jesiel N. Jiménez\nFundador · Atrelo Efficiency\n' + SITE_URL;

  MailApp.sendEmail({
    to: lead.email,
    subject: 'Recibimos tu solicitud — Atrelo Efficiency',
    body: plain,
    htmlBody: layout_(body, 'Software, automatización con IA y CRM para negocios en Puerto Rico'),
    replyTo: NOTIFY_TO,
    name: 'Atrelo Efficiency'
  });
}

/* ─────────────── Email building blocks (table layout, inline styles for all mail apps) ─────────────── */

function layout_(inner, footerLine) {
  return '<!DOCTYPE html><html><body style="margin:0;padding:0;background:#f1f0f7">' +
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="background:#f1f0f7;padding:28px 12px">' +
    '<tr><td align="center">' +
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="max-width:600px;background:#ffffff;' +
    'border-radius:16px;overflow:hidden;font-family:Helvetica,Arial,sans-serif">' +
    '<tr><td style="background:' + BRAND.dark + ';background-image:linear-gradient(95deg,' + BRAND.blue + ',' + BRAND.purple +
    ' 55%,#a14ee6);padding:22px 28px">' +
    '<table role="presentation" cellpadding="0" cellspacing="0"><tr>' +
    '<td style="padding-right:12px"><img src="' + LOGO_URL + '" width="36" height="36" alt="" style="display:block;border-radius:8px"></td>' +
    '<td style="font-size:18px;font-weight:bold;color:#ffffff">Atrelo Efficiency</td></tr></table></td></tr>' +
    '<tr><td style="padding:30px 28px 32px">' + inner + '</td></tr>' +
    '<tr><td style="background:#fafafe;border-top:1px solid ' + BRAND.line + ';padding:18px 28px;font-size:12px;line-height:1.6;color:' +
    BRAND.muted + '">' + esc_(footerLine) + '<br>' + link_(SITE_URL, 'atreloefficiency.com') + ' · ' +
    link_('mailto:' + NOTIFY_TO, NOTIFY_TO) + ' · (787) 923-4248</td></tr>' +
    '</table></td></tr></table></body></html>';
}

function section_(title, html) {
  return '<p style="margin:0 0 10px;font-size:12px;font-weight:bold;color:' + BRAND.purple +
    ';text-transform:uppercase;letter-spacing:.1em">' + esc_(title) + '</p><div style="margin:0 0 26px">' + html + '</div>';
}

function table_(rows) {
  return '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="border-collapse:collapse">' +
    rows.map(r =>
      '<tr><td style="width:150px;padding:9px 12px 9px 0;border-bottom:1px solid ' + BRAND.line +
      ';font-size:13px;color:' + BRAND.muted + ';vertical-align:top">' + esc_(r[0]) + '</td>' +
      '<td style="padding:9px 0;border-bottom:1px solid ' + BRAND.line + ';font-size:14px;color:' + BRAND.text +
      ';vertical-align:top">' + r[1] + '</td></tr>'
    ).join('') + '</table>';
}

function button_(label, href, color) {
  return '<a href="' + esc_(href) + '" style="display:inline-block;margin:0 6px 8px 0;padding:11px 18px;border-radius:10px;background:' +
    color + ';color:#ffffff;font-size:14px;font-weight:bold;text-decoration:none">' + esc_(label) + '</a>';
}

function notice_(text) {
  return '<div style="margin:0 0 20px;padding:12px 16px;border-radius:10px;background:#fff4e5;color:#8a4b00;font-size:14px">' +
    esc_(text) + '</div>';
}

function link_(href, label) {
  return '<a href="' + esc_(href) + '" style="color:' + BRAND.purple + ';text-decoration:none">' + esc_(label) + '</a>';
}

/* ─────────────── Helpers ─────────────── */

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

function fechaEs_(d) {
  const meses = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre'];
  const tz = 'America/Puerto_Rico';
  const n = k => Number(Utilities.formatDate(d, tz, k));
  return n('d') + ' de ' + meses[n('M') - 1] + ' de ' + n('yyyy') + ', ' + Utilities.formatDate(d, tz, 'h:mm a');
}

function money_(n) {
  return '$' + Math.round(n).toLocaleString('en-US');
}

function clean_(v, max) {
  return String(v == null ? '' : v).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '').trim().slice(0, max);
}

function esc_(s) {
  return String(s == null ? '' : s).replace(/[&<>"']/g, c =>
    ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c]);
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
