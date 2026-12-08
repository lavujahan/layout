/**
 * 3D Site Map – Client Details form: Google Apps Script backend.
 * Saves each submission as a row in a Google Sheet and each uploaded file in Google Drive,
 * with the file links written into the sheet.
 *
 * SETUP (one time)
 * 1. Create a Google Sheet, e.g. "3D Site Map – Client Submissions".
 * 2. In that sheet: Extensions → Apps Script. Delete the sample code, paste this file, Save.
 * 3. Optional: put a Drive folder ID in CONFIG.ROOT_FOLDER_ID (the part after /folders/ in the
 *    folder's address). Left empty, a folder "3D Site Map – Client Uploads" is made in My Drive.
 * 4. Choose the function `setup` in the toolbar, press Run, and allow the permissions it asks for.
 * 5. Deploy → New deployment → Select type: Web app.
 *    Execute as: Me.   Who has access: Anyone.   Deploy.
 * 6. Copy the Web app URL (it ends in /exec) into SCRIPT_URL at the top of the script in index.html.
 *
 * After you change this code: Deploy → Manage deployments → pencil icon → Version: New version →
 * Deploy. The URL stays the same.
 */

const CONFIG = {
  SHEET_ID: '',        // leave empty when this script is opened from the sheet (Extensions → Apps Script)
  ROOT_FOLDER_ID: '',  // Drive folder for uploads; empty = create "3D Site Map – Client Uploads"
  NOTIFY_EMAIL: '',    // optional: an email address to tell when a client finishes sending
  MAX_FILE_MB: 35,     // per file; keep the same as MAX_FILE_MB in index.html
  MAX_FILES: 150,      // per submission
  UPLOAD_HOURS: 48     // files can be added to a submission for this long after it starts
};

const SUB_SHEET = 'Submissions';
const FILE_SHEET = 'Files';
const FILE_HEADS = ['Uploaded at', 'Submission ID', 'Project name', 'Category', 'File name', 'Size (KB)', 'Link'];

// [key sent by the form, column title]. The order here is the column order in the Submissions sheet.
// Add a pair to collect a new field: its column is added to the sheet automatically.
const FIELDS = [
  ['submittedAt', 'Submitted at'],
  ['id', 'Submission ID'],
  ['status', 'Status'],
  ['projectName', 'Project name'],
  ['projectNameLocal', 'Project name (2nd language)'],
  ['company', 'Company / promoter'],
  ['brandColours', 'Brand colours'],
  ['whatsapp', 'WhatsApp for enquiries'],
  ['salesPhones', 'Sales phone(s)'],
  ['email', 'Email'],
  ['website', 'Website'],
  ['officeAddress', 'Office address'],
  ['officeMap', 'Office Google Maps link'],
  ['facebook', 'Facebook'],
  ['instagram', 'Instagram'],
  ['youtube', 'YouTube'],
  ['contactName', 'Contact person'],
  ['contactPhone', 'Contact phone'],
  ['approvalNo', 'DTCP / LPA approval no.'],
  ['approvalDate', 'Approval date'],
  ['rera', 'RERA no.'],
  ['surveyNos', 'Survey no(s).'],
  ['village', 'Village'],
  ['taluk', 'Taluk'],
  ['district', 'District'],
  ['loanBanks', 'Loan-approved banks'],
  ['mainRoad', 'Main road the site faces'],
  ['entranceMap', 'Entrance Google Maps link'],
  ['cornerNW', 'North-West corner (lat, long)'],
  ['cornerNE', 'North-East corner (lat, long)'],
  ['cornerSW', 'South-West corner (lat, long)'],
  ['cornerSE', 'South-East corner (lat, long)'],
  ['landmarks', 'Nearby places'],
  ['amenities', 'Amenities'],
  ['offers', 'Offers / payment plans'],
  ['largeFilesLink', 'Link to large files'],
  ['notes', 'Notes'],
  ['folder', 'Drive folder'],
  ['filesCount', 'Files received']
];

// Upload categories: key sent by the form → column title. Each column lists that category's Drive links.
const FILE_CATS = {
  logo: 'Logo',
  plan: 'Approved layout plan',
  cad: 'AutoCAD (DWG / DXF)',
  areaStatement: 'Area statement',
  planRoads: 'Plan: north & road widths',
  planCommon: 'Plan: common use sites',
  planEntrance: 'Plan: entrance / arch',
  setback: 'Setback & corner splay page',
  plotSheet: 'Plot details Excel',
  amenitiesFile: 'Amenities list file',
  photos: 'Site photos',
  drone: 'Drone photos / video',
  brochure: 'Brochure',
  offersFile: 'Offers file'
};

/* ---------- entry points ---------- */

function setup() {
  sheet_(SUB_SHEET, subHeads_());
  sheet_(FILE_SHEET, FILE_HEADS);
  const f = rootFolder_();
  Logger.log('Ready. Uploads go to: ' + f.getUrl());
}

function doGet() {
  return json_({ ok: true, service: '3D Site Map client form' });
}

function doPost(e) {
  try {
    const req = JSON.parse(e.postData.contents);
    let out;
    if (req.action === 'start') out = start_(req.data || {});
    else if (req.action === 'upload') out = upload_(req);
    else if (req.action === 'finish') out = finish_(req);
    else throw new Error('Unknown action.');
    return json_(Object.assign({ ok: true }, out));
  } catch (err) {
    return json_({ ok: false, error: String((err && err.message) || err) });
  }
}

/* ---------- actions ---------- */

function start_(data) {
  const name = clean_(data.projectName, 200);
  if (!name) throw new Error('Project name is required.');
  if (!clean_(data.contactPhone, 60)) throw new Error('Contact phone is required.');

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sh = sheet_(SUB_SHEET, subHeads_());
    const map = colMap_(sh);
    const tz = Session.getScriptTimeZone();
    const id = 'S' + Utilities.formatDate(new Date(), tz, 'yyMMdd') + '-' +
      Utilities.getUuid().replace(/-/g, '').slice(0, 6).toUpperCase();
    const folder = rootFolder_().createFolder(fileSafe_(name) + ' – ' + id);

    const row = new Array(sh.getLastColumn()).fill('');
    FIELDS.forEach(function (f) { if (map[f[1]]) row[map[f[1]] - 1] = safe_(data[f[0]]); });
    row[map['Submitted at'] - 1] = new Date();
    row[map['Submission ID'] - 1] = id;
    row[map['Status'] - 1] = 'Receiving files';
    row[map['Drive folder'] - 1] = folder.getUrl();
    row[map['Files received'] - 1] = 0;
    sh.appendRow(row);

    PropertiesService.getScriptProperties()
      .setProperty('F_' + id, JSON.stringify({ folder: folder.getId(), at: Date.now(), n: 0 }));
    return { id: id };
  } finally {
    lock.releaseLock();
  }
}

function upload_(req) {
  const id = checkId_(req.id);
  const cat = String(req.category || '');
  if (!FILE_CATS[cat]) throw new Error('Unknown file type.');

  const props = PropertiesService.getScriptProperties();
  const info = JSON.parse(props.getProperty('F_' + id) || 'null');
  if (!info) throw new Error('Submission not found.');
  if (Date.now() - info.at > CONFIG.UPLOAD_HOURS * 3600 * 1000) throw new Error('This submission is closed. Please fill the form again.');
  if (info.n >= CONFIG.MAX_FILES) throw new Error('Too many files in one submission.');

  const bytes = Utilities.base64Decode(String(req.data || ''));
  if (!bytes.length) throw new Error('The file is empty.');
  if (bytes.length > CONFIG.MAX_FILE_MB * 1024 * 1024) throw new Error('The file is larger than ' + CONFIG.MAX_FILE_MB + ' MB.');

  const original = clean_(req.name, 180) || 'file';
  const blob = Utilities.newBlob(bytes, String(req.mimeType || 'application/octet-stream'),
    fileSafe_(FILE_CATS[cat] + ' – ' + original));
  const file = DriveApp.getFolderById(info.folder).createFile(blob);
  const url = file.getUrl();

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    info.n++;
    props.setProperty('F_' + id, JSON.stringify(info));
    const sh = sheet_(SUB_SHEET, subHeads_());
    const map = colMap_(sh);
    const r = findRow_(sh, map, id);
    let project = '';
    if (r) {
      project = sh.getRange(r, map['Project name']).getDisplayValue();
      const cell = sh.getRange(r, map[FILE_CATS[cat]]);
      const cur = cell.getDisplayValue();
      cell.setValue(cur ? cur + '\n' + url : url);
      sh.getRange(r, map['Files received']).setValue(info.n);
    }
    sheet_(FILE_SHEET, FILE_HEADS).appendRow([
      new Date(), id, project, FILE_CATS[cat], safe_(original), Math.round(bytes.length / 1024), url
    ]);
  } finally {
    lock.releaseLock();
  }
  return { url: url };
}

function finish_(req) {
  const id = checkId_(req.id);
  const failed = Math.max(0, Number(req.failed) || 0);
  const sh = sheet_(SUB_SHEET, subHeads_());
  const map = colMap_(sh);
  const r = findRow_(sh, map, id);
  if (!r) throw new Error('Submission not found.');
  sh.getRange(r, map['Status']).setValue(failed ? 'Received – ' + failed + ' file(s) failed' : 'Received');

  if (CONFIG.NOTIFY_EMAIL) {
    const get = function (t) { return sh.getRange(r, map[t]).getDisplayValue(); };
    MailApp.sendEmail(CONFIG.NOTIFY_EMAIL,
      'New client details: ' + get('Project name'),
      'Project: ' + get('Project name') + '\n' +
      'Company: ' + get('Company / promoter') + '\n' +
      'Contact: ' + get('Contact person') + ', ' + get('Contact phone') + '\n' +
      'Files received: ' + get('Files received') + (failed ? ' (' + failed + ' failed)' : '') + '\n\n' +
      'Sheet: ' + book_().getUrl() + '\n' +
      'Files: ' + get('Drive folder'));
  }
  return {};
}

/* ---------- helpers ---------- */

function book_() {
  return CONFIG.SHEET_ID ? SpreadsheetApp.openById(CONFIG.SHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
}

function subHeads_() {
  return FIELDS.map(function (f) { return f[1]; })
    .concat(Object.keys(FILE_CATS).map(function (k) { return FILE_CATS[k]; }));
}

// Returns the sheet, creating it and adding any missing column titles.
function sheet_(name, heads) {
  const ss = book_();
  let sh = ss.getSheetByName(name) || ss.insertSheet(name);
  const last = sh.getLastColumn();
  const have = last ? sh.getRange(1, 1, 1, last).getValues()[0].map(String) : [];
  const missing = heads.filter(function (h) { return have.indexOf(h) < 0; });
  if (missing.length) {
    sh.getRange(1, have.length + 1, 1, missing.length).setValues([missing]);
    sh.getRange(1, 1, 1, have.length + missing.length)
      .setFontWeight('bold').setBackground('#bfe3ee').setWrap(true);
    sh.setFrozenRows(1);
  }
  return sh;
}

function colMap_(sh) {
  const m = {};
  sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].forEach(function (h, i) { m[h] = i + 1; });
  return m;
}

function findRow_(sh, map, id) {
  if (sh.getLastRow() < 2) return 0;
  const hit = sh.getRange(2, map['Submission ID'], sh.getLastRow() - 1, 1)
    .createTextFinder(id).matchEntireCell(true).findNext();
  return hit ? hit.getRow() : 0;
}

function rootFolder_() {
  if (CONFIG.ROOT_FOLDER_ID) return DriveApp.getFolderById(CONFIG.ROOT_FOLDER_ID);
  const props = PropertiesService.getScriptProperties();
  const saved = props.getProperty('ROOT_FOLDER_ID');
  if (saved) return DriveApp.getFolderById(saved);
  const f = DriveApp.createFolder('3D Site Map – Client Uploads');
  props.setProperty('ROOT_FOLDER_ID', f.getId());
  return f;
}

function checkId_(v) {
  const id = String(v || '');
  if (!/^S\d{6}-[0-9A-F]{6}$/.test(id)) throw new Error('Bad submission ID.');
  return id;
}

function clean_(v, max) {
  return String(v == null ? '' : v).trim().slice(0, max || 5000);
}

// Text for a cell: stops values such as "=..." or "+91 ..." being read as formulas.
function safe_(v) {
  const s = clean_(v, 5000);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function fileSafe_(s) {
  return String(s).replace(/[\\\/:*?"<>|\u0000-\u001f]/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 200);
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
