/**
 * Fashion With Vibe - order receiver (Google Apps Script)
 *
 * Every order placed on the website is added as a new row in the "Orders"
 * sheet of the Google Sheet this script is attached to, and (optionally)
 * emailed to you.
 *
 * Setup:
 *  1. Create a Google Sheet. Menu: Extensions > Apps Script.
 *  2. Paste this whole file, put your email in NOTIFY_EMAIL, click Save.
 *  3. Deploy > New deployment > type "Web app".
 *       Execute as: Me
 *       Who has access: Anyone
 *  4. Copy the Web app URL (ends with /exec).
 *  5. On the website: Admin > Payments > Receive orders >
 *     paste it in "Order webhook URL".
 */

const NOTIFY_EMAIL = '';          // e.g. 'you@gmail.com' - leave empty for no email
const SHEET_NAME = 'Orders';
const HEADERS = ['Time', 'Order ID', 'Name', 'Phone', 'Email', 'Division', 'District',
  'Area', 'House / Road', 'Label', 'Items', 'Delivery (BDT)', 'Total (BDT)',
  'Payment', 'Sender number', 'TrxID', 'Status'];

// Stops a cell from being run as a formula (=, +, -, @) and caps its length.
function clean(v) {
  let s = String(v === undefined || v === null ? '' : v).slice(0, 500);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}

function doPost(e) {
  try {
    const d = JSON.parse(e.postData.contents);
    if (!d || !d.id || !d.phone) return ContentService.createTextOutput('ignored');

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
    if (sh.getLastRow() === 0) {
      sh.appendRow(HEADERS);
      sh.setFrozenRows(1);
    }

    sh.appendRow([
      new Date(), clean(d.id), clean(d.name), clean(d.phone), clean(d.email),
      clean(d.division), clean(d.district), clean(d.area), clean(d.house),
      clean(d.label), clean(d.items), Number(d.fee) || 0, Number(d.total) || 0,
      clean(d.payment), clean(d.from), clean(d.trx), 'New'
    ]);

    if (NOTIFY_EMAIL) {
      MailApp.sendEmail(
        NOTIFY_EMAIL,
        'New order ' + d.id + ' - BDT ' + (Number(d.total) || 0),
        'Name: ' + d.name + '\nPhone: ' + d.phone +
        '\nAddress: ' + [d.house, d.area, d.district, d.division].join(', ') +
        '\nItems: ' + d.items +
        '\nDelivery: ' + d.fee + '\nTotal: ' + d.total +
        '\nPayment: ' + d.payment + (d.trx ? ' | TrxID ' + d.trx + ' from ' + d.from : '')
      );
    }
    return ContentService.createTextOutput('ok');
  } catch (err) {
    return ContentService.createTextOutput('error');
  }
}

// Opening the web-app link in a browser just says it is running.
function doGet() {
  return ContentService.createTextOutput('Order receiver is running.');
}
