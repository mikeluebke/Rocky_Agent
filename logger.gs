/**
 * Rocky -> Google Sheet logger.
 * Paste into Extensions > Apps Script of the "Rocky Log" Google Sheet,
 * set SECRET below, then Deploy > New deployment > Web app
 * (Execute as: Me, Who has access: Anyone). Put the /exec URL and the
 * same secret into the Rocky app's Settings.
 */
// Optional: set a secret here and the same one in the Rocky app's Settings.
// Left empty, the long, unguessable /exec URL is the only key.
const SECRET = '';

const TABS = {
  transcript: ['Time', 'Session', 'Speaker', 'Text'],
  note: ['Time', 'Session', 'Category', 'Note', 'Status']
};

function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return out('bad json'); }
  if (!d || (SECRET && d.secret !== SECRET)) return out('forbidden');

  const type = d.type === 'note' ? 'note' : 'transcript';
  const name = type === 'note' ? 'Notes' : 'Transcript';
  const ss = SpreadsheetApp.openById('1nfcpqogoIRN_wkpLSoMdp-wcVpfHjlfs2tjbG3OKBxE');
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(TABS[type]);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, TABS[type].length).setFontWeight('bold');
  }
  const text = String(d.text || '').slice(0, 5000);
  const row = type === 'note'
    ? [new Date(), d.session || '', d.category || '', text, 'new']
    : [new Date(), d.session || '', d.speaker || '', text];
  sh.appendRow(row);
  return out('ok');
}

function doGet() { return out('Rocky logger is running.'); }

function out(s) { return ContentService.createTextOutput(s).setMimeType(ContentService.MimeType.TEXT); }
