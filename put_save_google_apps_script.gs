/**
 * "Put save" receiver for the Accelerometer + GPS recorder.
 * Saves each recording sent from the recorder as a CSV, plus a PDF report, in your
 * Google Drive and returns links to them. Optionally emails that link to the person who saved it.
 *
 * Setup (once):
 *  1. Go to https://script.google.com > New project. Delete the sample code and paste this file.
 *  2. Click Deploy > New deployment > type "Web app".
 *       Execute as: Me
 *       Who has access: Anyone
 *  3. Click Deploy, allow the permissions it asks for, and copy the Web app URL
 *     (it ends in /exec). Put that URL in the recorder's index.html as SEND_URL.
 *
 * Updating this script later: Deploy > Manage deployments > edit (pencil) >
 * Version: New version > Deploy. The /exec URL stays the same.
 */

const FOLDER_NAME = 'InspeksiJalanTambang recordings'; // main folder in your Drive
const TIME_ZONE = 'Asia/Makassar';                     // WITA, for the daily sub-folders
const SHARE_WITH_LINK = true;   // true: anyone with the link can VIEW the file (so the link works for the sender)
const SEND_EMAIL = true;        // true: email the link when the sender typed an email address
const MAX_CHARS = 40 * 1000 * 1000;

function doPost(e) {
  try {
    const b = JSON.parse(e.postData.contents);
    const csv = String(b.csv || '');
    if (csv.indexOf('# Accelerometer recording') !== 0) throw new Error('This is not a recorder file.');
    if (csv.length > MAX_CHARS) throw new Error('The recording is too large.');

    const root = folder_(DriveApp.getRootFolder(), FOLDER_NAME);
    const day = folder_(root, Utilities.formatDate(new Date(), TIME_ZONE, 'yyyy-MM-dd'));
    const by = clean_(b.by, 60);
    let name = clean_(b.filename, 120).replace(/[^\w.\-]+/g, '-') || 'recording.csv';
    if (by) name = name.replace(/\.csv$/, '') + '_' + by.replace(/[^\w.\-]+/g, '-') + '.csv';
    if (!/\.csv$/.test(name)) name += '.csv';

    const file = day.createFile(Utilities.newBlob(csv, 'text/csv', name));
    file.setDescription([
      'Saved by: ' + by,
      'Equipment: ' + clean_(b.eq, 80),
      'Measurement point: ' + clean_(b.pt, 80),
      'Notes: ' + clean_(b.nt, 300),
      'Recorded: ' + clean_(b.start, 40),
      '',
      clean_(b.summary, 2500),
    ].join('\n'));
    if (SHARE_WITH_LINK) {
      try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (err) {}
    }
    const url = file.getUrl();

    // PDF report (made from the report page the recorder sends)
    let pdf = null, pdfUrl = null;
    if (b.reportHtml && String(b.reportHtml).length < 15 * 1000 * 1000) {
      try {
        pdf = Utilities.newBlob(String(b.reportHtml), 'text/html', 'report.html').getAs('application/pdf').setName(name.replace(/\.csv$/, '') + '_report.pdf');
        const pf = day.createFile(pdf);
        if (SHARE_WITH_LINK) { try { pf.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (err) {} }
        pdfUrl = pf.getUrl();
      } catch (err) { pdf = null; }
    }

    let emailed = false;
    const email = clean_(b.email, 120);
    if (SEND_EMAIL && /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) {
      const opts = pdf ? { attachments: [pdf] } : {};
      MailApp.sendEmail(email, 'Road recording saved: ' + name,
        'Hello ' + (by || '') + ',\n\nYour road recording was saved to Google Drive.\n' +
        (pdfUrl ? 'PDF report: ' + pdfUrl + '\n' : '') + 'Data (CSV): ' + url +
        '\n\n' + clean_(b.summary, 2500) + '\n\nSent by the Accelerometer + GPS recorder.', opts);
      emailed = true;
    }
    return json_({ ok: true, url: url, pdfUrl: pdfUrl, name: name, emailed: emailed });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

// Opening the URL in a browser shows this, to check the deployment works.
function doGet() { return json_({ ok: true, service: 'Road recorder Put save' }); }

function folder_(parent, name) {
  const it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}
function clean_(v, n) { return String(v == null ? '' : v).replace(/[\u0000-\u0008\u000b-\u001f]/g, '').slice(0, n).trim(); }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
