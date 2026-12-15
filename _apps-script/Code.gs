/**
 * TDZ Digital website contact form -> Google Sheet + email.
 *
 * Lives in the Apps Script project attached to the "TDZ Digital — Website leads" sheet
 * (Extensions > Apps Script). Deployed as a web app: Execute as "Me", access "Anyone".
 * The site's form (index.html, FORM_URL) posts JSON here as text/plain, which browsers
 * send without a CORS preflight.
 *
 * This folder starts with "_" so GitHub Pages (Jekyll) does not publish it.
 */

const NOTIFY_EMAIL = 'thomasdzik@tdzdigital.com';
const MAX = { name: 200, reach: 200, need: 3000, page: 200 };

function doPost(e) {
  try {
    const data = JSON.parse((e && e.postData && e.postData.contents) || '{}');

    // Honeypot: real visitors never see or fill the "website" field; bots do.
    if (data.website) return reply({ ok: true });

    const name = clean(data.name, MAX.name);
    const reach = clean(data.reach, MAX.reach);
    const need = clean(data.need, MAX.need);
    const page = clean(data.page, MAX.page);
    if (!name || !reach || !need) return reply({ ok: false, error: 'missing fields' });

    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
    if (sheet.getLastRow() === 0) sheet.appendRow(['When', 'Name', 'Email or phone', 'What they need', 'Page']);
    sheet.appendRow([new Date(), safe(name), safe(reach), safe(need), safe(page)]);

    const mail = {
      to: NOTIFY_EMAIL,
      subject: 'New website lead: ' + name,
      body: 'Name: ' + name + '\nReach them at: ' + reach + '\n\nWhat they need:\n' + need +
            '\n\nSheet: ' + SpreadsheetApp.getActiveSpreadsheet().getUrl()
    };
    if (/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(reach)) mail.replyTo = reach;
    MailApp.sendEmail(mail);

    return reply({ ok: true });
  } catch (err) {
    console.error(err);
    return reply({ ok: false, error: 'server error' });
  }
}

// Lets you open the web app URL in a browser to check it's deployed.
function doGet() {
  return reply({ ok: true, service: 'tdz-leads' });
}

function clean(v, max) {
  return String(v == null ? '' : v).trim().slice(0, max);
}

// Stop a submitted value from running as a spreadsheet formula.
function safe(v) {
  return /^[=+\-@]/.test(v) ? "'" + v : v;
}

function reply(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
