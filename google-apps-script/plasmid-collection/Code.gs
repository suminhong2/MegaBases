////////////////////////////////////////////////////////////////////////////
//                   Settings - CHANGE THESE FOR YOUR LAB                 //
////////////////////////////////////////////////////////////////////////////
const CONFIG = {
  plasmidsSheet: 'Plasmids',
  menuName: '🧫 Plasmid collection 🧫',
  labName: 'Wontakal',

  // The add form suggests the next name, prefix + number: pREC1, pREC2... (you can type any
  // other name instead). These win over the cells on the Plasmids sheet; leave '' to use the cells.
  plasmidPrefix: 'pREC',
  firstPlasmidNumber: 1,

  // Cells at the top of the Plasmids sheet (edit if you move things around)
  prefixCell: 'B2',       // plasmid prefix, e.g. pREC
  nextNumberCell: 'D2',   // next free plasmid number
  dateCell: 'F2',         // last edited date
  versionCell: 'H2',      // version number, incremented on every edit
  headerRow: 4,           // column names; plasmids start on the row below

  // Open the backup folder in Drive and copy the id from the URL
  // (drive.google.com/drive/folders/THIS_PART_IS_THE_ID)
  backupsFolderId: 'PASTE_YOUR_DRIVE_FOLDER_ID_HERE',
  // Weekly backup day and hour (24 h clock, the script's time zone)
  backupWeekday: 'SUNDAY',
  backupHour: 2,

  // Drive folder for plasmid maps and sequencing files uploaded from the forms.
  // Leave '' and a "Plasmid files" folder is made next to this spreadsheet.
  plasmidFilesFolderId: '',

  // Link to your lab's ORDER sheet (the separate ordering Google Sheet). Paste its whole
  // address from the browser bar. Used by "Order a plasmid".
  orderSheetUrl: 'PASTE_YOUR_ORDER_SHEET_URL_HERE',
  // Who gets an email when an order is requested from this sheet, e.g. ['manager@university.edu'].
  // Easier: use the menu item "Set who gets order emails". When nobody is set here or there,
  // the email goes to the people who place orders, listed in the order sheet's Settings tab.
  orderNotifyEmails: [],

  // Choices offered in the forms and the sheet's dropdowns (other values can still be typed)
  resistances: ['Ampicillin', 'Kanamycin', 'Chloramphenicol', 'Spectinomycin', 'Tetracycline', 'Gentamicin', 'Zeocin'],

  lockTimeoutMs: 10000,
};

// Columns of the Plasmids sheet, in order, as agreed at the lab meeting (Seq file last).
// The script finds columns by these names. You can add your own columns; an "Order" column,
// if you add one, gets a link to the order each time a plasmid is sent to the order sheet.
const PLASMID_HEADERS = [
  'Name', 'Created by', 'Backbone', 'Abx resistance', 'Frozen box', 'Description',
  'Plasmid file', 'Seq file',
];
const FILE_COLUMNS = ['Plasmid file', 'Seq file'];

////////////////////////////////////////////////////////////////////////////
//                                Utilities                               //
////////////////////////////////////////////////////////////////////////////
const DATE_FORMAT = 'yyyy-mm-dd';

function getDateIsoFormat() {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

function getSheetOrFail(name) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sheet) throw new Error('Could not find a sheet called "' + name + '". Run "Set up a blank plasmid sheet" from the menu.');
  return sheet;
}

function getPlasmids() { return getSheetOrFail(CONFIG.plasmidsSheet); }

function withLock(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(CONFIG.lockTimeoutMs); // milliseconds; throws if someone else holds it too long
  try {
    const result = fn();
    SpreadsheetApp.flush();
    return result;
  } finally {
    lock.releaseLock();
  }
}

function isEmail(e) { return /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(e); }

function columnLetter(n) {
  let s = '';
  for (; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + (n - 1) % 26) + s;
  return s;
}

function hyperlinkFormula(url, label) {
  return '=HYPERLINK("' + String(url).replace(/"/g, '""') + '","' + String(label).replace(/"/g, '""') + '")';
}

function addgeneUrl(id) {
  const n = String(id || '').replace(/[^0-9]/g, '');
  return n ? 'https://www.addgene.org/' + n + '/' : '';
}

// Column number (1 = A) of each column name on the Plasmids sheet, read from the header row
function getColumns(sheet) {
  const headers = sheet.getRange(CONFIG.headerRow, 1, 1, Math.max(sheet.getLastColumn(), PLASMID_HEADERS.length))
    .getDisplayValues()[0].map(h => h.trim());
  const col = {};
  headers.forEach((h, i) => { if (h && !col[h]) col[h] = i + 1; });
  const missing = PLASMID_HEADERS.filter(h => !col[h]);
  if (missing.length) throw new Error('The Plasmids sheet is missing these columns: ' + missing.join(', ') + '. Run "Format the sheet" from the menu.');
  col.count = headers.length;
  return col;
}

// Every plasmid on the sheet: { row, values: { column name: value } }
function readPlasmids(sheet) {
  const col = getColumns(sheet);
  const n = sheet.getLastRow() - CONFIG.headerRow;
  if (n < 1) return [];
  const values = sheet.getRange(CONFIG.headerRow + 1, 1, n, col.count).getDisplayValues();
  const out = [];
  values.forEach((r, i) => {
    if (!r[col['Name'] - 1].trim()) return;
    const v = {};
    PLASMID_HEADERS.forEach(h => { v[h] = r[col[h] - 1]; });
    out.push({ row: CONFIG.headerRow + 1 + i, values: v });
  });
  return out;
}

// [prefix, next number]
function getNumbering() {
  const sheet = getPlasmids();
  const prefix = String(CONFIG.plasmidPrefix || sheet.getRange(CONFIG.prefixCell).getValue()).trim();
  const next = parseInt(sheet.getRange(CONFIG.nextNumberCell).getValue(), 10);
  if (!prefix) throw new Error('Fill in the plasmid prefix (cell ' + CONFIG.prefixCell + ' on the Plasmids sheet).');
  return [prefix, next > 0 ? next : CONFIG.firstPlasmidNumber];
}

function bumpDateAndVersion(sheet) {
  sheet.getRange(CONFIG.dateCell).setValue(getDateIsoFormat());
  const v = sheet.getRange(CONFIG.versionCell);
  v.setValue((parseInt(v.getValue(), 10) || 0) + 1);
}

////////////////////////////////////////////////////////////////////////////
//     Files: plasmid maps and sequencing results, kept in Google Drive   //
////////////////////////////////////////////////////////////////////////////
// A file column can hold several links (e.g. two sequencing reads). They are stored as
// clickable text, one per line, so the cell stays readable.

function getFilesFolder() {
  if (CONFIG.plasmidFilesFolderId) return DriveApp.getFolderById(CONFIG.plasmidFilesFolderId);
  const ss = DriveApp.getFileById(SpreadsheetApp.getActiveSpreadsheet().getId());
  const parents = ss.getParents();
  const parent = parents.hasNext() ? parents.next() : DriveApp.getRootFolder();
  const found = parent.getFoldersByName('Plasmid files');
  return found.hasNext() ? found.next() : parent.createFolder('Plasmid files');
}

// Links already in a cell: [{ label, url }]
function readLinks(cell) {
  const rich = cell.getRichTextValue();
  const out = [];
  if (rich) {
    rich.getRuns().forEach(run => {
      const url = run.getLinkUrl();
      const label = run.getText().trim();
      if (url && label) out.push({ label: label, url: url });
    });
  }
  // A HYPERLINK formula or a plain pasted URL
  const formula = cell.getFormula();
  const m = formula.match(/^=HYPERLINK\("([^"]+)"\s*[,;]\s*"([^"]*)"\)$/i);
  if (!out.length && m) out.push({ label: m[2] || 'link', url: m[1] });
  const text = cell.getDisplayValue().trim();
  if (!out.length && /^https?:\/\//.test(text)) out.push({ label: 'link', url: text });
  return out;
}

// Writes the links as clickable text, one per line
function writeLinks(cell, links) {
  if (!links.length) { cell.clearContent(); return; }
  const text = links.map(l => l.label).join('\n');
  const builder = SpreadsheetApp.newRichTextValue().setText(text);
  let start = 0;
  links.forEach(l => {
    builder.setLinkUrl(start, start + l.label.length, l.url);
    start += l.label.length + 1;
  });
  cell.setRichTextValue(builder.build());
}

// A Drive link pasted in the form: label it with the file's name when we can read it
function linkFromUrl(url) {
  url = String(url || '').trim();
  if (!url) return null;
  if (!/^https?:\/\//.test(url)) throw new Error('"' + url + '" is not a link. Paste the whole address, starting with https://');
  const m = url.match(/\/d\/([A-Za-z0-9_-]{20,})/) || url.match(/[?&]id=([A-Za-z0-9_-]{20,})/);
  let label = url.replace(/^https?:\/\//, '').split(/[/?#]/)[0];   // e.g. benchling.com
  if (m) {
    try { label = DriveApp.getFileById(m[1]).getName(); } catch (e) { label = 'Drive file'; }
  }
  return { label: label, url: url };
}

// A file picked in the form ({ name, mimeType, data: base64 }): saved to the files folder
function linkFromUpload(file, plasmidId) {
  if (!file || !file.data) return null;
  const blob = Utilities.newBlob(Utilities.base64Decode(file.data), file.mimeType || 'application/octet-stream',
                                 plasmidId + '_' + file.name);
  const saved = getFilesFolder().createFile(blob);
  return { label: saved.getName(), url: saved.getUrl() };
}

// Collects the links for one file column from the form: a pasted link and/or uploaded files
function collectLinks(data, key, plasmidId) {
  const links = [];
  const pasted = linkFromUrl(data[key + 'Url']);
  if (pasted) links.push(pasted);
  (data[key + 'Uploads'] || []).forEach(f => { const l = linkFromUpload(f, plasmidId); if (l) links.push(l); });
  return links;
}

////////////////////////////////////////////////////////////////////////////
//                     1. Add a plasmid to the collection                 //
////////////////////////////////////////////////////////////////////////////
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

// Menu items run through this, so a problem shows as a message saying what to fix
// instead of Google's "Script ... experienced an error".
function fromMenu(fn) {
  try {
    fn();
  } catch (e) {
    let msg = e.message || String(e);
    const file = msg.match(/No HTML file named (\w+)/i);
    if (file) {
      msg = 'The Apps Script project has no HTML file called "' + file[1] + '". In Extensions > Apps Script, ' +
            'add it with + > HTML, name it exactly ' + file[1] + ' (no .html), paste its contents and save. ' +
            'This script needs AddPlasmid, AddFiles, OrderPlasmid and Styles.';
    }
    SpreadsheetApp.getUi().alert('Something needs fixing', msg, SpreadsheetApp.getUi().ButtonSet.OK);
  }
}

// The Plasmids sheet, made (with its column names) the first time it is needed
function ensurePlasmidSheet() {
  if (!SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.plasmidsSheet)) setupPlasmidSheet();
  return getPlasmids();
}

function startAddPlasmid() { fromMenu(showAddPlasmid); }

function showAddPlasmid() {
  ensurePlasmidSheet();
  const template = HtmlService.createTemplateFromFile('AddPlasmid');
  const [prefix, next] = getNumbering();
  template.config = JSON.stringify({ resistances: CONFIG.resistances, next: prefix + next });
  SpreadsheetApp.getUi().showModalDialog(template.evaluate().setWidth(760).setHeight(720), 'Add a plasmid');
}

// Called by the AddPlasmid form
function addPlasmid(data) {
  const name = String(data.name || '').trim();
  const author = String(data.author || '').trim();
  if (!name) throw new Error('Give the plasmid a name.');
  if (!author) throw new Error('Fill in Created by.');
  const sheet = getPlasmids();

  const saved = withLock(() => {
    const plasmids = readPlasmids(sheet);
    const sameName = plasmids.find(p => p.values['Name'].trim().toLowerCase() === name.toLowerCase());
    if (sameName) throw new Error(name + ' is already in the collection (row ' + sameName.row + '). Choose another name.');
    const col = getColumns(sheet);
    const v = {
      'Name': name, 'Created by': author, 'Backbone': String(data.backbone || '').trim(),
      'Abx resistance': String(data.resistance || '').trim(), 'Frozen box': String(data.box || '').trim(),
      'Description': String(data.description || '').trim(), 'Plasmid file': '', 'Seq file': '',
    };
    const r = sheet.getLastRow() + 1;
    if (r > sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(), 1);
    const row = new Array(col.count).fill('');
    PLASMID_HEADERS.forEach(h => { row[col[h] - 1] = v[h]; });
    sheet.getRange(r, 1, 1, col.count).setValues([row]);
    // A name in the numbered series (e.g. pREC12) moves the next suggestion past it
    const [prefix, next] = getNumbering();
    const m = name.match(new RegExp('^' + prefix.replace(/[^A-Za-z0-9]/g, '\\$&') + '(\\d+)$', 'i'));
    if (m && Number(m[1]) >= next) sheet.getRange(CONFIG.nextNumberCell).setValue(Number(m[1]) + 1);
    bumpDateAndVersion(sheet);
    return { id: name, row: r, col: col };
  });

  // Files are saved outside the lock: uploads can take a few seconds
  const notes = [];
  FILE_COLUMNS.forEach((h, i) => {
    const key = i === 0 ? 'plasmidFile' : 'seqFile';
    try {
      const links = collectLinks(data, key, saved.id);
      if (links.length) writeLinks(sheet.getRange(saved.row, saved.col[h]), links);
    } catch (e) {
      notes.push(h + ' was not saved: ' + e.message);
    }
  });

  const msg = 'Added ' + name + '.' + (notes.length ? ' ' + notes.join(' ') : '');
  SpreadsheetApp.getActive().toast(msg, 'Plasmid added', 10);
  sheet.activate();
  sheet.setActiveRange(sheet.getRange(saved.row, 1));
  return msg;
}

////////////////////////////////////////////////////////////////////////////
//      2. Add a plasmid map or sequencing file to the selected plasmid   //
////////////////////////////////////////////////////////////////////////////
// Sequencing usually comes back after the plasmid is frozen, so files can be added later.
// New links are added to the ones already in the cell, never replace them.

function selectedPlasmid() {
  const sheet = SpreadsheetApp.getActiveSheet();
  if (sheet.getName() !== CONFIG.plasmidsSheet || sheet.getActiveCell().getRow() <= CONFIG.headerRow) return null;
  const r = sheet.getActiveCell().getRow();
  return readPlasmids(sheet).find(p => p.row === r) || null;
}

function startAddFiles() { fromMenu(showAddFiles); }

function showAddFiles() {
  const p = selectedPlasmid();
  if (!p) {
    SpreadsheetApp.getUi().alert('Select a plasmid row on the "' + CONFIG.plasmidsSheet + '" sheet first.');
    return;
  }
  const template = HtmlService.createTemplateFromFile('AddFiles');
  template.config = JSON.stringify({ row: p.row, id: p.values['Name'], name: p.values['Name'] });
  SpreadsheetApp.getUi().showModalDialog(template.evaluate().setWidth(620).setHeight(520), 'Add files to ' + p.values['Name']);
}

// Called by the AddFiles form
function addFiles(data) {
  const sheet = getPlasmids();
  const p = readPlasmids(sheet).find(x => x.row === Number(data.row));
  if (!p || p.values['Name'] !== data.id) throw new Error('That plasmid moved (the sheet was sorted?). Close this, select it again and retry.');
  const col = getColumns(sheet);
  const added = [];
  FILE_COLUMNS.forEach((h, i) => {
    const key = i === 0 ? 'plasmidFile' : 'seqFile';
    const links = collectLinks(data, key, p.values['Name']);
    if (!links.length) return;
    withLock(() => {
      const cell = sheet.getRange(p.row, col[h]);
      writeLinks(cell, readLinks(cell).concat(links));
      bumpDateAndVersion(sheet);
    });
    added.push(links.length + ' ' + (i === 0 ? 'plasmid file' : 'sequencing file') + (links.length > 1 ? 's' : ''));
  });
  if (!added.length) throw new Error('Paste a link or choose a file first.');
  const msg = 'Added ' + added.join(' and ') + ' to ' + p.values['Name'] + '.';
  SpreadsheetApp.getActive().toast(msg, 'Files added', 8);
  return msg;
}

////////////////////////////////////////////////////////////////////////////
//   3. Ordering: sends a plasmid to the ORDER sheet (Type "Plasmid")     //
////////////////////////////////////////////////////////////////////////////
// The order sheet is a separate spreadsheet (CONFIG.orderSheetUrl) with an "Orders" tab
// (column names in row 2) and a "Settings" tab (grants in A, people who order in E-F).
const ORDER_SHEET = { orders: 'Orders', settings: 'Settings', headerRow: 2, idPrefix: 'ORD-' };

function orderSheetUrl() {
  const url = String(CONFIG.orderSheetUrl || '').trim();
  return !url || /PASTE_YOUR/.test(url) ? '' : url;
}

function getOrderBook() {
  const url = orderSheetUrl();
  if (!url) throw new Error('The order sheet is not connected yet. In Code.gs, paste its address into orderSheetUrl (near the top), save and try again.');
  try {
    return /^https?:/.test(url) ? SpreadsheetApp.openByUrl(url) : SpreadsheetApp.openById(url);
  } catch (e) {
    throw new Error('Could not open the order sheet. Check the address in orderSheetUrl and that you can edit that sheet. (' + e.message + ')');
  }
}

// Grants for the form's dropdown, read from the order sheet's Settings tab
function getOrderFormInfo() {
  const book = getOrderBook();
  const settings = book.getSheetByName(ORDER_SHEET.settings);
  const grants = [];
  if (settings && settings.getLastRow() > 2) {
    settings.getRange(3, 1, settings.getLastRow() - 2, 1).getDisplayValues()
      .forEach(r => { if (r[0].trim()) grants.push(r[0].trim()); });
  }
  return { grants: grants, email: Session.getActiveUser().getEmail() || '' };
}

// Opens the order form, filled in from the selected plasmid row (if any)
function startOrderPlasmid() { fromMenu(showOrderPlasmid); }

function showOrderPlasmid() {
  const p = selectedPlasmid();
  let prefill = { row: '', id: '', name: '', vendor: 'Addgene', catalog: '', link: '' };
  if (p) {
    // "Addgene #19359" written in the description fills in the Addgene number
    const text = p.values['Description'];
    const addgene = (text.match(/addgene\D{0,3}(\d+)/i) || [])[1] || '';
    prefill = {
      row: p.row, id: p.values['Name'], name: p.values['Name'],
      vendor: addgene || /addgene/i.test(text) ? 'Addgene' : 'Other lab',
      catalog: addgene, link: addgeneUrl(addgene),
    };
  }
  const template = HtmlService.createTemplateFromFile('OrderPlasmid');
  template.prefill = JSON.stringify(prefill);
  SpreadsheetApp.getUi().showModalDialog(template.evaluate().setWidth(660).setHeight(620), 'Ask for a plasmid to be ordered');
}

// Called by the OrderPlasmid form. Adds a "Requested" row to the order sheet and emails the orderers.
function submitPlasmidOrder(data) {
  const plasmid = String(data.plasmid || '').trim();
  const requester = String(data.requester || '').trim();
  const email = String(data.email || '').trim();
  if (!plasmid) throw new Error('Type the plasmid name.');
  if (!requester) throw new Error('Type your name.');
  if (!isEmail(email)) throw new Error('Type your email, so you hear back when it is ordered.');
  const vendor = String(data.vendor || 'Addgene').trim();
  const catalog = String(data.catalog || '').trim();
  const link = String(data.link || '').trim() || (vendor === 'Addgene' ? addgeneUrl(catalog) : '');

  const book = getOrderBook();
  const orders = book.getSheetByName(ORDER_SHEET.orders);
  if (!orders) throw new Error('The order sheet has no "' + ORDER_SHEET.orders + '" tab. Run its setup first.');
  const headers = orders.getRange(ORDER_SHEET.headerRow, 1, 1, orders.getLastColumn()).getDisplayValues()[0];
  const col = n => headers.indexOf(n) + 1;   // 0 when the column is missing
  if (!col('Order ID') || !col('Item')) throw new Error('The order sheet\'s column names are not as expected. Run "Format the sheets" there.');

  const sheet = getPlasmids();
  const sheetUrl = SpreadsheetApp.getActiveSpreadsheet().getUrl() + '#gid=' + sheet.getSheetId();
  const row = Number(data.row) || 0;
  const values = {
    'Request date': new Date(), 'Requested by': requester, 'Requester email': email,
    'Item': 'Plasmid ' + plasmid + (vendor === 'Addgene' && catalog ? ' (Addgene #' + catalog.replace(/[^0-9]/g, '') + ')' : ''),
    'Vendor': vendor, 'Catalog #': catalog, 'Link': link,
    'Quantity': Number(data.quantity) || 1,
    'Unit price': data.price === '' || data.price == null ? '' : Number(data.price),
    'Grant': String(data.grant || ''), 'Notes': String(data.notes || '').trim(),
    'Status': 'Requested', 'Type': 'Plasmid',
  };

  const lock = LockService.getScriptLock();
  lock.waitLock(CONFIG.lockTimeoutMs);
  let id;
  try {
    const n = orders.getLastRow() - ORDER_SHEET.headerRow;
    let max = 0;
    if (n > 0) {
      orders.getRange(ORDER_SHEET.headerRow + 1, col('Order ID'), n, 1).getDisplayValues().forEach(r => {
        const m = r[0].trim().match(/^ORD-(\d+)$/);
        if (m) max = Math.max(max, parseInt(m[1], 10));
      });
    }
    id = ORDER_SHEET.idPrefix + String(max + 1).padStart(4, '0');
    values['Order ID'] = id;
    const r = orders.getLastRow() + 1;
    if (r > orders.getMaxRows()) orders.insertRowsAfter(orders.getMaxRows(), 1);
    Object.keys(values).forEach(k => { if (col(k)) orders.getRange(r, col(k)).setValue(values[k]); });
    if (col('Request date')) orders.getRange(r, col('Request date')).setNumberFormat('yyyy-mm-dd');
    if (col('Total') && col('Quantity') && col('Unit price')) {
      const q = columnLetter(col('Quantity')) + r, p = columnLetter(col('Unit price')) + r;
      orders.getRange(r, col('Total')).setFormula('=IF(OR(' + q + '="",' + p + '=""),"",' + q + '*' + p + ')');
    }
    // Link back to the plasmid collection (to the plasmid's row when ordered from one)
    if (col('Linked to')) orders.getRange(r, col('Linked to')).setFormula(
      hyperlinkFormula(sheetUrl + (row ? '&range=A' + row : ''), 'Plasmid ' + (data.id || plasmid)));
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }

  // Order column on the Plasmids sheet, if you added one: clickable order number
  const orderCol = sheet.getRange(CONFIG.headerRow, 1, 1, Math.max(sheet.getLastColumn(), 1))
    .getDisplayValues()[0].map(h => h.trim()).indexOf('Order') + 1;
  if (row && data.id && orderCol) {
    const p = readPlasmids(sheet).find(x => x.row === row && x.values['Name'] === data.id);
    if (p) sheet.getRange(row, orderCol).setFormula(
      hyperlinkFormula(book.getUrl() + '#gid=' + orders.getSheetId(), id + ' requested ' + getDateIsoFormat()));
  }

  const mail = emailOrderers(book, orders, values);
  const msg = id + ' sent to the order sheet. ' + mail;
  SpreadsheetApp.getActive().toast(msg, 'Plasmid order requested', 8);
  return msg;
}

// Addresses from Code.gs plus any set with the menu item "Set who gets order emails"
function getOrderNotifyEmails() {
  const saved = PropertiesService.getDocumentProperties().getProperty('orderNotifyEmails') || '';
  return (CONFIG.orderNotifyEmails || []).concat(saved.split(','))
    .map(e => String(e).trim()).filter(e => isEmail(e))
    .filter((e, i, arr) => arr.indexOf(e) === i);
}

// Menu item: type the addresses that get an email for each order request
function setOrderNotifyEmails() {
  const ui = SpreadsheetApp.getUi();
  const props = PropertiesService.getDocumentProperties();
  const current = props.getProperty('orderNotifyEmails') || '';
  const res = ui.prompt('Who gets order emails?',
    'Email addresses, separated by commas. Leave empty to email the people who place orders ' +
    '(the order sheet\'s Settings tab) instead.\nNow: ' + (current || 'the order sheet\'s orderers'),
    ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return;
  const list = res.getResponseText().split(',').map(e => e.trim()).filter(e => e !== '');
  const bad = list.filter(e => !isEmail(e));
  if (bad.length) {
    ui.alert('These don\'t look like email addresses: ' + bad.join(', ') + '. Nothing was changed.');
    return;
  }
  props.setProperty('orderNotifyEmails', list.join(','));
  SpreadsheetApp.getActive().toast(list.length ? 'Order emails go to: ' + list.join(', ')
    : 'Order emails go to the people listed in the order sheet\'s Settings tab.');
}

function emailOrderers(book, orders, v) {
  const settings = book.getSheetByName(ORDER_SHEET.settings);
  // The people chosen with "Set who gets order emails"; otherwise the order sheet's orderers
  const to = getOrderNotifyEmails();
  if (!to.length && settings && settings.getLastRow() > 2) {
    settings.getRange(3, 6, settings.getLastRow() - 2, 1).getDisplayValues()
      .forEach(r => { if (isEmail(r[0].trim())) to.push(r[0].trim()); });
  }
  if (!to.length) return 'No email sent: choose who gets order emails (menu: Set who gets order emails).';
  try {
    MailApp.sendEmail({
      to: to.join(','),
      replyTo: v['Requester email'],
      subject: 'Order request ' + v['Order ID'] + ': ' + v['Item'] + ' (' + v['Requested by'] + ')',
      body: v['Requested by'] + ' asked for a plasmid to be ordered.\n\n' +
        'Plasmid: ' + v['Item'] + '\nFrom: ' + v['Vendor'] + (v['Link'] ? '\nOrder page: ' + v['Link'] : '') +
        '\nGrant: ' + (v['Grant'] || '-') + (v['Notes'] ? '\nNotes: ' + v['Notes'] : '') +
        '\n\nOrder sheet: ' + book.getUrl() + '#gid=' + orders.getSheetId(),
    });
    return 'Email sent to ' + to.join(', ') + '.';
  } catch (e) {
    console.log('Order email failed: ' + e);
    return 'The order was saved, but the email failed: ' + e.message;
  }
}

////////////////////////////////////////////////////////////////////////////
//                 Sorting, last line and backups                         //
////////////////////////////////////////////////////////////////////////////
function goToLastLine() {
  const sheet = SpreadsheetApp.getActiveSheet();
  SpreadsheetApp.setActiveRange(sheet.getRange(Math.max(1, sheet.getLastRow()), 1));
}

// Sorts by name, with numbers in order (pREC2 before pREC10)
function sortByName() {
  const sheet = getPlasmids();
  const col = getColumns(sheet);
  const n = sheet.getLastRow() - CONFIG.headerRow;
  if (n < 2) return;
  withLock(() => {
    // Sort on two temporary helper columns (letters, then the number at the end), then clear them
    const helper = col.count + 1;
    const need = helper + 1 - sheet.getMaxColumns();
    if (need > 0) sheet.insertColumnsAfter(sheet.getMaxColumns(), need);
    const names = sheet.getRange(CONFIG.headerRow + 1, col['Name'], n, 1).getDisplayValues();
    sheet.getRange(CONFIG.headerRow + 1, helper, n, 2).setValues(names.map(r => {
      const name = r[0].trim();
      const m = name.match(/^(.*?)(\d+)$/);
      return m ? [m[1].toLowerCase() || ' ', Number(m[2])] : [name.toLowerCase() || '~', 0];
    }));
    sheet.getRange(CONFIG.headerRow + 1, 1, n, helper + 1)
      .sort([{ column: helper, ascending: true }, { column: helper + 1, ascending: true }]);
    sheet.getRange(CONFIG.headerRow + 1, helper, n, 2).clearContent();
  });
  sheet.activate();
  sheet.setActiveRange(sheet.getRange(CONFIG.headerRow + 1, 1));
  SpreadsheetApp.getActive().toast('Sorted by name');
}

// Copies the whole spreadsheet into the backup folder
function createBackup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const version = parseInt(getPlasmids().getRange(CONFIG.versionCell).getValue(), 10) || 0;
  const saveName = ss.getName() + '_backup_' + getDateIsoFormat() + '_v' + version;
  DriveApp.getFileById(ss.getId()).makeCopy(saveName, DriveApp.getFolderById(CONFIG.backupsFolderId));
  return saveName;
}

function createBackupFromMenu() {
  SpreadsheetApp.getActive().toast('Backup saved as ' + createBackup());
}

// Backs up once a week (CONFIG.backupWeekday, CONFIG.backupHour). Replaces any earlier
// backup trigger, including a daily one, so running it again never makes duplicates.
function setupWeeklyBackupTrigger() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'createBackup')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('createBackup').timeBased()
    .onWeekDay(ScriptApp.WeekDay[CONFIG.backupWeekday]).atHour(CONFIG.backupHour).create();
}

// Menu version: checks the backup folder first and says when the backups will run
function setupWeeklyBackupFromMenu() {
  try {
    DriveApp.getFolderById(CONFIG.backupsFolderId);
  } catch (e) {
    SpreadsheetApp.getUi().alert('Set backupsFolderId at the top of Code.gs to a Drive folder you can edit, save, and try again.');
    return;
  }
  setupWeeklyBackupTrigger();
  const day = CONFIG.backupWeekday.charAt(0) + CONFIG.backupWeekday.slice(1).toLowerCase();
  SpreadsheetApp.getActive().toast('A backup will be saved every ' + day + ' around ' + CONFIG.backupHour + ':00.', 'Weekly backups on', 8);
}

////////////////////////////////////////////////////////////////////////////
//  One-time setup and the look of the sheet. Formatting never changes    //
//  data, so it is safe to run again at any time.                         //
////////////////////////////////////////////////////////////////////////////
const THEME = {
  header: '#2c5f6e',
  headerText: '#ffffff',
  settings: '#eef4f5',
  settingsText: '#3b4d52',
  valueBorder: '#9fbcc3',
  stripe: '#f5f9fa',
  grid: '#dde6e8',
};
const COLUMN_WIDTHS = {
  'Name': 160, 'Created by': 120, 'Backbone': 130, 'Abx resistance': 120, 'Frozen box': 120,
  'Description': 340, 'Plasmid file': 220, 'Seq file': 240,
};
const LEFT_ALIGNED = ['Name', 'Created by', 'Backbone', 'Description', 'Plasmid file', 'Seq file'];

function setupPlasmidSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(CONFIG.plasmidsSheet);
  if (!s) {
    s = ss.insertSheet(CONFIG.plasmidsSheet, 0);
    s.getRange('A1').setValue(CONFIG.labName + ' lab plasmid collection');
    s.getRange('A2:H2').setValues([['Plasmid prefix', CONFIG.plasmidPrefix || 'pABC', 'Next number', CONFIG.firstPlasmidNumber,
                                    'Last edited', getDateIsoFormat(), 'Version', 1]]);
    s.getRange(CONFIG.headerRow, 1, 1, PLASMID_HEADERS.length).setValues([PLASMID_HEADERS]);
  }
  formatSheet();
  SpreadsheetApp.getActive().toast('The Plasmids sheet is ready. Check the plasmid prefix and next number at the top.');
}

function formatSheet() {
  const s = getPlasmids();
  const header = CONFIG.headerRow;
  // Put back the column names if the row is empty, and add any missing ones at the end.
  // A sheet with no plasmids yet just gets the current column names (e.g. one made by an
  // earlier version of this script).
  const current = s.getRange(header, 1, 1, Math.max(s.getLastColumn(), 1)).getDisplayValues()[0].map(h => h.trim());
  const empty = s.getLastRow() <= header;
  if (empty && current.join('|') !== PLASMID_HEADERS.join('|')) {
    if (s.getFilter()) s.getFilter().remove();
    s.getRange(header, 1, 1, Math.max(current.length, PLASMID_HEADERS.length)).clearContent().clearDataValidations();
    s.getRange(header + 1, 1, Math.max(s.getMaxRows() - header, 1), Math.max(current.length, PLASMID_HEADERS.length)).clearDataValidations();
    s.getRange(header, 1, 1, PLASMID_HEADERS.length).setValues([PLASMID_HEADERS]);
  } else if (current.every(h => !h)) {
    s.getRange(header, 1, 1, PLASMID_HEADERS.length).setValues([PLASMID_HEADERS]);
  } else {
    const missing = PLASMID_HEADERS.filter(h => current.indexOf(h) === -1);
    if (missing.length) {
      let last = current.length;
      while (last > 0 && !current[last - 1]) last--;
      if (last + missing.length > s.getMaxColumns()) s.insertColumnsAfter(s.getMaxColumns(), last + missing.length - s.getMaxColumns());
      s.getRange(header, last + 1, 1, missing.length).setValues([missing]);
    }
  }
  const col = getColumns(s);
  const nCols = Math.max(col.count, PLASMID_HEADERS.length);

  const top = s.getRange(1, 1, header - 1, nCols);
  top.clearFormat();
  top.setBackground(THEME.settings).setFontColor(THEME.settingsText).setFontFamily('Arial').setFontSize(10)
    .setVerticalAlignment('middle');
  s.getRange('A1').setFontSize(13).setFontWeight('bold');
  [CONFIG.prefixCell, CONFIG.nextNumberCell, CONFIG.dateCell, CONFIG.versionCell].forEach(a1 => s.getRange(a1)
    .setBackground('#ffffff').setFontColor('#000000').setFontWeight('bold').setHorizontalAlignment('center')
    .setBorder(true, true, true, true, null, null, THEME.valueBorder, SpreadsheetApp.BorderStyle.SOLID));

  const rows = Math.max(s.getMaxRows() - header, 1);
  const table = s.getRange(header, 1, rows + 1, nCols);
  s.getBandings().forEach(b => b.remove());
  // clearFormat would also drop the clickable file links, so only reset the look
  table.setBackground(null).setFontWeight('normal');
  table.setFontFamily('Arial').setFontSize(10).setVerticalAlignment('middle').setWrap(true);
  table.applyRowBanding(SpreadsheetApp.BandingTheme.LIGHT_GREY, true, false)
    .setHeaderRowColor(THEME.header).setFirstRowColor('#ffffff').setSecondRowColor(THEME.stripe);
  s.getRange(header, 1, 1, nCols).setFontColor(THEME.headerText).setFontWeight('bold').setHorizontalAlignment('center');
  s.setRowHeight(header, 40);
  const body = s.getRange(header + 1, 1, rows, nCols);
  body.setHorizontalAlignment('center')
    .setBorder(null, null, true, null, null, true, THEME.grid, SpreadsheetApp.BorderStyle.SOLID);
  LEFT_ALIGNED.forEach(h => s.getRange(header + 1, col[h], rows, 1).setHorizontalAlignment('left'));
  s.getRange(header + 1, col['Name'], rows, 1).setFontWeight('bold');
  s.getRange(header + 1, col['Abx resistance'], rows, 1)
    .setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(CONFIG.resistances, true).setAllowInvalid(true).build());
  const filter = s.getFilter();
  if (filter && filter.getRange().getLastColumn() < nCols) filter.remove();
  if (!s.getFilter()) table.createFilter();
  s.setFrozenRows(header);
  s.setFrozenColumns(1);
  PLASMID_HEADERS.forEach(h => s.setColumnWidth(col[h], COLUMN_WIDTHS[h] || 120));
}

////////////////////////////////////////////////////////////////////////////
//                                 Menu                                   //
////////////////////////////////////////////////////////////////////////////
function onOpen() {
  SpreadsheetApp.getUi().createMenu(CONFIG.menuName)
    .addItem('Add a plasmid', 'startAddPlasmid')
    .addItem('Add a plasmid map or sequencing file to the selected plasmid', 'startAddFiles')
    .addItem('Order a plasmid (Addgene / other labs)', 'startOrderPlasmid')
    .addItem('Set who gets order emails', 'setOrderNotifyEmails')
    .addSeparator()
    .addItem('Go to the last line', 'goToLastLine')
    .addItem('Sort by name', 'sortByName')
    .addSeparator()
    .addItem('Create a backup now', 'createBackupFromMenu')
    .addItem('Turn on weekly backups', 'setupWeeklyBackupFromMenu')
    .addItem('Set up a blank plasmid sheet', 'setupPlasmidSheet')
    .addItem('Format the sheet', 'formatSheet')
    .addToUi();
}
