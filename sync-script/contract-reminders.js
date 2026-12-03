// Contract reminders: rent payments due soon and contracts expiring in a month.
// Runs once a day from .github/workflows/contract-reminders.yml.
//  * Rent: RENT_LEAD_DAYS (default 7) days before each rent payment date, an email with the contract's
//    full details and the payment schedule, plus a calendar invite on the payment date.
//  * Expiry: EXPIRY_LEAD_DAYS (default 30) days before the end date, an email with the contract's full
//    details, plus a calendar invite on the expiry date.
// Payment dates come from the contract's Start date stepped by its Payment method (month 1, quarter 3,
// semi-annual 6, year 12), the same rule as the dashboard's Contracts tab. The amount per payment is the
// workbook's "Total Value excluding VAT".
// Contract data is read from the published dashboard (index.html, refreshed by the sync every few minutes),
// so the columns match what the Contracts tab shows. Reminders already sent are remembered in
// contract-reminders.json on the data branch, so nobody gets the same reminder twice.
// Calendar: the event is created in the sender's calendar with the team as attendees (needs the Graph
// Calendars.ReadWrite application permission). Without that permission the email carries the invite as an
// .ics attachment instead, which Outlook shows with "Add to calendar" / Accept.
const fs = require('fs');
const path = require('path');

const TENANT_ID = process.env.AZURE_TENANT_ID;
const CLIENT_ID = process.env.AZURE_CLIENT_ID;
const CLIENT_SECRET = process.env.AZURE_CLIENT_SECRET;
const USER_UPN = process.env.GRAPH_USER_UPN || 'mohi.mohsen@karmsolar.com';
const INDEX_HTML_PATH = process.env.INDEX_HTML_PATH || path.join(__dirname, '..', 'index.html');
const STATE_PATH = process.env.REMINDER_STATE_PATH || path.join(__dirname, '..', 'data-branch', 'contract-reminders.json');
const NOTIFY = (process.env.CONTRACT_NOTIFY_EMAILS || 'hussien.magdy@karmsolar.com,mostafa.abuelmagd@karmsolar.com,mohi.mohsen@karmsolar.com')
  .split(',').map(s => s.trim()).filter(s => /^[^\s@<>"']+@karmsolar\.com$/i.test(s));
const RENT_LEAD_DAYS = +(process.env.RENT_LEAD_DAYS || 7);
const EXPIRY_LEAD_DAYS = +(process.env.EXPIRY_LEAD_DAYS || 30);
const DRY_RUN = /^(1|true|yes)$/i.test(process.env.DRY_RUN || '');
// TEST: send one sample of each reminder (the next rent payment and the next expiry, however far away), marked [TEST]; nothing is remembered as sent.
const TEST = /^(1|true|yes)$/i.test(process.env.TEST_SEND || '');
const DASHBOARD_URL = 'https://facilityadmin-hub.github.io/karmsolar-fm-dashboard/';
const DAY = 864e5;

const esc = s => String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const txt = v => String(v == null ? '' : v).replace(/\s+/g, ' ').trim();
const num = v => { if (typeof v === 'number') return isFinite(v) ? v : 0; const x = parseFloat(String(v || '').replace(/,/g, '')); return isFinite(x) ? x : 0; };
const money = v => num(v) ? 'EGP ' + Math.round(num(v)).toLocaleString('en-US') : '—';
// Dates in the workbook are Cairo midnights; shift a few hours so the calendar day is right.
function day(v) { if (!v) return null; const t = Date.parse(v); if (!isFinite(t)) return null; const d = new Date(t + 3 * 3600e3); return new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate())); }
const fmt = d => d ? d.toLocaleDateString('en-GB', { weekday: 'short', day: 'numeric', month: 'long', year: 'numeric', timeZone: 'UTC' }) : '—';
const iso = d => d.toISOString().slice(0, 10);
function addMonths(d, n) { const y = d.getUTCFullYear(), m = d.getUTCMonth() + n, dd = d.getUTCDate(); const last = new Date(Date.UTC(y, m + 1, 0)).getUTCDate(); return new Date(Date.UTC(y, m, Math.min(dd, last))); }
function monthsOf(p) { const s = txt(p).toLowerCase(); if (/quarter|ربع/.test(s)) return 3; if (/semi|half|6\s*month/.test(s)) return 6; if (/year|annual|سن/.test(s)) return 12; return 1; }
const perText = n => ({ 1: 'every month', 3: 'every quarter (3 months)', 6: 'every 6 months', 12: 'every year' }[n]);

function readContracts() {
  const html = fs.readFileSync(INDEX_HTML_PATH, 'utf8');
  const a = html.indexOf('const EMBEDDED = '); if (a < 0) throw new Error('EMBEDDED data not found in index.html');
  const b = html.indexOf(';\n', a); const E = JSON.parse(html.slice(a + 17, b));
  const c = E.contracts; if (!c || !Array.isArray(c.rows)) throw new Error('No contracts in the dashboard data');
  const H = c.headers.map(txt); const col = re => H.findIndex(h => re.test(h));
  const ix = { name: col(/^contract$/i), desc: col(/^description/i), start: col(/^start/i), end: col(/^end/i), value: col(/excl/i), method: col(/payment method/i), period: col(/period/i), renew: col(/renew/i), sub: col(/subsidiar/i), loc: col(/^location/i), poc: col(/poc/i), maint: col(/mainten/i), ins: col(/insurance/i) };
  return { H, ix, rows: c.rows.filter(r => txt(r[ix.name])) };
}

function contractTable(c, H, ix, extra) {
  const rows = [];
  (extra || []).forEach(([k, v]) => rows.push([k, v, true]));
  H.forEach((h, i) => { if (!h) return; let v = c[i];
    if (i === ix.start || i === ix.end) v = fmt(day(v)); else if ([ix.value, ix.maint, ix.ins].includes(i)) v = money(v); else v = txt(v) || '—';
    rows.push([h, v, false]); });
  return '<table cellpadding="7" cellspacing="0" style="border-collapse:collapse;font-family:Segoe UI,Arial,sans-serif;font-size:14px;min-width:420px">' +
    rows.map(([k, v, hi]) => `<tr style="${hi ? 'background:#FFF4DC' : ''}"><td style="border:1px solid #ddd;font-weight:600;color:#333;width:220px">${esc(k)}</td><td style="border:1px solid #ddd">${esc(v)}</td></tr>`).join('') + '</table>';
}

function icsFor(uid, dateObj, summary, description) {
  const d = iso(dateObj).replace(/-/g, ''), d2 = iso(new Date(dateObj.getTime() + DAY)).replace(/-/g, '');
  const stamp = new Date().toISOString().replace(/[-:]/g, '').replace(/\.\d+Z$/, 'Z');
  const fold = s => s.replace(/\\/g, '\\\\').replace(/;/g, '\\;').replace(/,/g, '\\,').replace(/\r?\n/g, '\\n');
  return ['BEGIN:VCALENDAR', 'VERSION:2.0', 'PRODID:-//KarmSolar FM Dashboard//Contract reminders//EN', 'METHOD:REQUEST', 'BEGIN:VEVENT',
    'UID:' + uid + '@karmsolar-fm-dashboard', 'DTSTAMP:' + stamp, 'DTSTART;VALUE=DATE:' + d, 'DTEND;VALUE=DATE:' + d2,
    'SUMMARY:' + fold(summary), 'DESCRIPTION:' + fold(description), 'ORGANIZER;CN=FM Dashboard:mailto:' + USER_UPN,
    ...NOTIFY.map(e => 'ATTENDEE;ROLE=REQ-PARTICIPANT;PARTSTAT=NEEDS-ACTION;RSVP=TRUE:mailto:' + e),
    'TRANSP:TRANSPARENT', 'BEGIN:VALARM', 'ACTION:DISPLAY', 'DESCRIPTION:' + fold(summary), 'TRIGGER:-PT15H', 'END:VALARM', 'END:VEVENT', 'END:VCALENDAR'].join('\r\n');
}

async function getToken() {
  const res = await fetch(`https://login.microsoftonline.com/${TENANT_ID}/oauth2/v2.0/token`, { method: 'POST', headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
    body: new URLSearchParams({ client_id: CLIENT_ID, client_secret: CLIENT_SECRET, scope: 'https://graph.microsoft.com/.default', grant_type: 'client_credentials' }) });
  if (!res.ok) throw new Error(`Token request failed: ${res.status} ${await res.text()}`);
  return (await res.json()).access_token;
}
let CAL_OK = null;   // null = not tried yet; false = no calendar permission, use .ics attachments
async function createEvent(token, dateObj, subject, html, remindDays) {
  if (CAL_OK === false) return false;
  const res = await fetch(`https://graph.microsoft.com/v1.0/users/${encodeURIComponent(USER_UPN)}/events`, { method: 'POST', headers: { Authorization: `Bearer ${token}`, 'Content-Type': 'application/json' },
    body: JSON.stringify({ subject, isAllDay: true, showAs: 'free', start: { dateTime: iso(dateObj) + 'T00:00:00', timeZone: 'Egypt Standard Time' }, end: { dateTime: iso(new Date(dateObj.getTime() + DAY)) + 'T00:00:00', timeZone: 'Egypt Standard Time' },
      body: { contentType: 'HTML', content: html }, isReminderOn: true, reminderMinutesBeforeStart: Math.min(remindDays, 14) * 1440,
      attendees: NOTIFY.map(address => ({ emailAddress: { address }, type: 'required' })) }) });
  if (res.ok) { CAL_OK = true; return true; }
  const t = await res.text();
  if (res.status === 403 || res.status === 401) { CAL_OK = false; console.log('No calendar permission (Calendars.ReadWrite) — sending the invite as an .ics attachment instead.'); return false; }
  console.log('Calendar event failed:', res.status, t.slice(0, 300)); return false;
}
async function sendMail(token, subject, html, ics, icsName) {
  const message = { subject, body: { contentType: 'HTML', content: html }, toRecipients: NOTIFY.map(address => ({ emailAddress: { address } })) };
  if (ics) message.attachments = [{ '@odata.type': '#microsoft.graph.fileAttachment', name: icsName, contentType: 'text/calendar; method=REQUEST', contentBytes: Buffer.from(ics, 'utf8').toString('base64') }];
  const res = await fetch(`https://graph.microsoft.com/v1.0/users/${encodeURIComponent(USER_UPN)}/sendMail`, { method: 'POST', headers: { Authorization: `Bearer ${token}`, 'Content-Type': 'application/json' }, body: JSON.stringify({ message, saveToSentItems: true }) });
  if (!res.ok) throw new Error(`sendMail failed: ${res.status} ${(await res.text()).slice(0, 300)}`);
}

/* what is due: rent payments within RENT_LEAD_DAYS, expiries within EXPIRY_LEAD_DAYS */
function plan(today, wide) {
  const { H, ix, rows } = readContracts(); const out = [];
  rows.forEach(c => {
    const name = txt(c[ix.name]), desc = txt(c[ix.desc]), start = day(c[ix.start]), end = day(c[ix.end]);
    const n = monthsOf(c[ix.method]), amount = num(c[ix.value]); const id = [name, desc, txt(c[ix.sub]), txt(c[ix.loc]), start ? iso(start) : '', amount].join('|').toLowerCase();   /* tells similar rows apart (e.g. several printer leases) */
    if (end && end < today) return;                         // expired: nothing to remind
    if (start && amount) {
      const dues = []; for (let k = 0, d = start; k < 600 && (!end || d <= end); k++, d = addMonths(start, k * n)) dues.push(d);
      dues.forEach((d, k) => { const left = Math.round((d - today) / DAY); if (left < 0 || (!wide && left > RENT_LEAD_DAYS)) return;
        out.push({ kind: 'rent', key: 'rent|' + id + '|' + iso(d), c, H, ix, name, desc, date: d, left, n, amount, next: dues.slice(k + 1, k + 4), end }); });
    }
    if (end) { const left = Math.round((end - today) / DAY); if (left >= 0 && (wide || left <= EXPIRY_LEAD_DAYS)) out.push({ kind: 'expiry', key: 'expiry|' + id + '|' + iso(end), c, H, ix, name, desc, date: end, left, n, amount, end }); }
  });
  return out;
}

const short = s => s.length > 70 ? s.slice(0, 69) + '…' : s;
function compose(x) {
  const label = x.name + (x.desc ? ' — ' + x.desc : '');
  const inDays = x.left === 0 ? 'today' : 'in ' + x.left + ' day' + (x.left === 1 ? '' : 's');
  if (x.kind === 'rent') {
    const subject = `Rent due ${fmt(x.date)}: ${short(label)} — ${money(x.amount)} (${txt(x.c[x.ix.method]) || 'month'})`;
    const extra = [['Rent payment due', fmt(x.date) + ' (' + inDays + ')'], ['Amount to pay (excl. VAT)', money(x.amount)], ['Paid', perText(x.n)], ['Rent per month', money(x.amount / x.n)],
      ['Next payments after this', x.next.length ? x.next.map(fmt).join(' · ') : 'none before the contract ends'], ['Contract ends', fmt(x.end)]];
    const html = `<div style="font-family:Segoe UI,Arial,sans-serif;font-size:14px;color:#222"><p>Rent for <b>${esc(label)}</b> is due <b>${esc(fmt(x.date))}</b> (${esc(inDays)}).</p>
      <p>Amount: <b>${esc(money(x.amount))}</b> excluding VAT, paid ${esc(perText(x.n))}.</p>${contractTable(x.c, x.H, x.ix, extra)}
      <p style="color:#666;font-size:12px;margin-top:16px">Sent automatically by the KarmSolar FM dashboard from the workbook's contracts sheet. Payment dates follow the contract start date and its payment method. <a href="${DASHBOARD_URL}">Open the dashboard</a></p></div>`;
    return { subject, html, cal: `Rent due: ${x.name} — ${money(x.amount)}`, calText: `${label}\nAmount: ${money(x.amount)} excl. VAT, paid ${perText(x.n)}\nContract ends: ${fmt(x.end)}`, remind: RENT_LEAD_DAYS };
  }
  const subject = `Contract expires ${fmt(x.date)}: ${short(label)} (${inDays})`;
  const extra = [['Contract expires', fmt(x.date) + ' (' + inDays + ')'], ['Automatic renewal', txt(x.c[x.ix.renew]) || '—'], ['Payment', x.amount ? money(x.amount) + ' ' + perText(x.n) + ' (' + money(x.amount / x.n) + ' a month)' : '—']];
  const html = `<div style="font-family:Segoe UI,Arial,sans-serif;font-size:14px;color:#222"><p>The contract <b>${esc(label)}</b> expires on <b>${esc(fmt(x.date))}</b> (${esc(inDays)}). Please decide on renewal or termination.</p>
    ${contractTable(x.c, x.H, x.ix, extra)}<p style="color:#666;font-size:12px;margin-top:16px">Sent automatically by the KarmSolar FM dashboard from the workbook's contracts sheet. <a href="${DASHBOARD_URL}">Open the dashboard</a></p></div>`;
  return { subject, html, cal: `Contract expires: ${x.name}`, calText: `${label}\nExpires: ${fmt(x.date)}\nAutomatic renewal: ${txt(x.c[x.ix.renew]) || '—'}`, remind: EXPIRY_LEAD_DAYS };
}

async function main() {
  const now = new Date(Date.now() + 2 * 3600e3); const today = new Date(Date.UTC(now.getUTCFullYear(), now.getUTCMonth(), now.getUTCDate()));
  let state = { sent: {} }; try { state = JSON.parse(fs.readFileSync(STATE_PATH, 'utf8')); state.sent = state.sent || {}; } catch (e) {}
  let todo = plan(today).filter(x => !state.sent[x.key]);
  if (TEST) { const w = plan(today, true).sort((a, b) => a.date - b.date); todo = ['rent', 'expiry'].map(k => w.find(x => x.kind === k)).filter(Boolean); console.log('TEST: sending one sample of each reminder, marked [TEST].'); }
  console.log(`Today ${iso(today)}: ${todo.length} reminder(s) to send (${todo.filter(x => x.kind === 'rent').length} rent, ${todo.filter(x => x.kind === 'expiry').length} expiry). Recipients: ${NOTIFY.join(', ')}`);
  if (!todo.length) return;
  if (DRY_RUN) { todo.forEach(x => { const m = compose(x); console.log('-', m.subject); }); return; }
  const token = await getToken(); let sent = 0;
  for (const x of todo) {
    const m = compose(x); if (TEST) m.subject = '[TEST] ' + m.subject;
    try {
      const onCal = await createEvent(token, x.date, m.cal, m.html, m.remind);
      await sendMail(token, m.subject, m.html + (onCal ? '<p style="color:#666;font-size:12px">A calendar invite for this date was sent separately.</p>' : ''), onCal ? null : icsFor(x.key.replace(/[^a-z0-9]+/gi, '-'), x.date, m.cal, m.calText), (x.kind === 'rent' ? 'rent-due-' : 'contract-expiry-') + iso(x.date) + '.ics');
      if (!TEST) state.sent[x.key] = new Date().toISOString(); sent++; console.log('Sent:', m.subject);
    } catch (e) { console.log('Failed:', m.subject, '-', e.message); }
  }
  // forget reminders older than 2 years so the file stays small
  const cut = Date.now() - 730 * DAY; Object.keys(state.sent).forEach(k => { if (Date.parse(state.sent[k]) < cut) delete state.sent[k]; });
  state.updated = new Date().toISOString(); fs.mkdirSync(path.dirname(STATE_PATH), { recursive: true }); fs.writeFileSync(STATE_PATH, JSON.stringify(state, null, 1));
  console.log(`Done: ${sent} of ${todo.length} sent.`);
}

if (require.main === module) main().catch(e => { console.error(e); process.exit(1); });
module.exports = { plan, compose, icsFor, monthsOf, addMonths, day };
