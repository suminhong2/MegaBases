////////////////////////////////////////////////////////////////////////////
//                   Settings - CHANGE THESE FOR YOUR LAB                 //
////////////////////////////////////////////////////////////////////////////
const CONFIG = {
  oligosSheet: 'Oligos',
  menuName: '🧬 Oligo collection 🧬',
  labName: 'Wontakal',

  // Oligo names: o + the first and last initials of whoever made it + the next number for those
  // initials (Sumin Hong -> oSH1, oSH2...). Oligos made for the lab itself are named with this
  // prefix instead: oREC1, oREC2... This wins over the cell on the Oligos sheet; leave '' to use it.
  oligoPrefix: 'oREC',

  // Cells at the top of the Oligos sheet (edit if you move things around)
  prefixCell: 'B2',       // lab oligo prefix, e.g. oREC
  dateCell: 'F2',         // last edited date
  versionCell: 'H2',      // version number, incremented on every edit
  headerRow: 4,           // column names; oligos start on the row below

  // Open the backup folder in Drive and copy the id from the URL
  backupsFolderId: 'PASTE_YOUR_DRIVE_FOLDER_ID_HERE',

  // Link to your lab's ORDER sheet (the separate ordering Google Sheet). Paste its whole
  // address from the browser bar. Used when you ask for oligos to be ordered.
  orderSheetUrl: 'PASTE_YOUR_ORDER_SHEET_URL_HERE',
  // Who gets an email when an order is requested from this sheet, e.g. ['manager@university.edu'].
  // Easier: use the menu item "Set who gets order emails". When nobody is set here or there,
  // the email goes to the people who place orders, listed in the order sheet's Settings tab.
  orderNotifyEmails: [],
  defaultVendor: 'IDT',
  scales: ['25 nmol', '100 nmol', '250 nmol', '1 µmol'],
  purifications: ['Standard desalting', 'HPLC', 'PAGE'],

  // Melting temperature conditions
  tmOligoNanomolar: 250,  // oligo concentration, nM
  tmSodiumMillimolar: 50, // Na+ / K+, mM

  lockTimeoutMs: 10000,
};

// Columns of the Oligos sheet, as in the lab primer list, plus Order (a link to the order
// request) and who made it. The script finds columns by these names. Length is filled in by the script.
const OLIGO_HEADERS = [
  'Name', 'Created by', 'Gene / target', 'Purpose', 'Description', "Sequence (5'→3')", 'Length', 'Product size', 'Order',
];
const SEQ = "Sequence (5'→3')";
// Columns an earlier version of this script made. "Format the sheet" deletes them (it asks first
// when they hold anything). Columns you added yourself are left alone.
const OLD_COLUMNS = ['Oligo #', 'GC %', 'Tm (°C)', 'Designed by', 'Record date', 'Modifications', 'Scale',
                     'Purification', 'Vendor', 'Box location', 'Concentration (µM)', 'Notes'];

////////////////////////////////////////////////////////////////////////////
//                                Utilities                               //
////////////////////////////////////////////////////////////////////////////
function getDateIsoFormat() {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

function getSheetOrFail(name) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sheet) throw new Error('Could not find a sheet called "' + name + '". Run "Set up a blank oligo sheet" from the menu.');
  return sheet;
}

function getOligos() { return getSheetOrFail(CONFIG.oligosSheet); }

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

// Column number (1 = A) of each column name on the Oligos sheet, read from the header row
function getColumns(sheet) {
  const headers = sheet.getRange(CONFIG.headerRow, 1, 1, Math.max(sheet.getLastColumn(), OLIGO_HEADERS.length))
    .getDisplayValues()[0].map(h => h.trim());
  const col = {};
  headers.forEach((h, i) => { if (h && !col[h]) col[h] = i + 1; });
  const missing = OLIGO_HEADERS.filter(h => !col[h]);
  if (missing.length) throw new Error('The Oligos sheet is missing these columns: ' + missing.join(', ') + '. Run "Format the sheet" from the menu.');
  col.count = headers.length;
  return col;
}

// Every oligo on the sheet: { row, values: { column name: value } }
function readOligos(sheet) {
  const col = getColumns(sheet);
  const n = sheet.getLastRow() - CONFIG.headerRow;
  if (n < 1) return [];
  const values = sheet.getRange(CONFIG.headerRow + 1, 1, n, col.count).getDisplayValues();
  const out = [];
  values.forEach((r, i) => {
    if (!r[col['Name'] - 1].trim() && !r[col[SEQ] - 1].trim()) return;
    const v = {};
    OLIGO_HEADERS.forEach(h => { v[h] = r[col[h] - 1]; });
    out.push({ row: CONFIG.headerRow + 1 + i, values: v });
  });
  return out;
}

// The lab oligo prefix, e.g. oREC
function labPrefix() {
  const prefix = String(CONFIG.oligoPrefix || getOligos().getRange(CONFIG.prefixCell).getValue()).trim();
  if (!prefix) throw new Error('Fill in the lab oligo prefix (cell ' + CONFIG.prefixCell + ' on the Oligos sheet).');
  return prefix;
}

// "Sumin Hong" -> "SH": first letter of the first and of the last name
function initialsOf(fullName) {
  const words = String(fullName || '').trim().split(/\s+/).filter(w => /[A-Za-z]/.test(w));
  if (words.length < 2) return '';
  const letter = w => (w.match(/[A-Za-z]/) || [''])[0];
  return (letter(words[0]) + letter(words[words.length - 1])).toUpperCase();
}

// The prefix new oligos get: oREC for lab oligos, otherwise o + initials (typed, or from the name)
function prefixFor(data) {
  if (data.lab === true || data.lab === 'on' || data.lab === 'true') return labPrefix();
  const initials = String(data.initials || initialsOf(data.author)).trim().toUpperCase();
  if (!/^[A-Z]{1,4}$/.test(initials)) throw new Error('Type your first and last name (or your initials, letters only) in Created by.');
  return 'o' + initials;
}

// Who uses each set of initials, from the names and Created by on the sheet: { SH: ['Sumin Hong'] }.
// The lab prefix counts as the lab's.
function initialsOwners() {
  const owners = {};
  const lab = labPrefix().replace(/^o/, '').toUpperCase();
  owners[lab] = [CONFIG.labName + ' lab (lab oligos)'];
  readOligos(getOligos()).forEach(o => {
    const m = o.values['Name'].trim().match(/^o([A-Za-z]{1,5})\d+$/);
    const who = o.values['Created by'].trim();
    if (!m || !who) return;
    const k = m[1].toUpperCase();
    if (k === lab) return;
    owners[k] = owners[k] || [];
    if (!owners[k].some(n => n.toLowerCase() === who.toLowerCase())) owners[k].push(who);
  });
  return owners;
}

// Names already in the series: o + 1-5 letters + number (oSH12, oREC3)
const SERIES_NAME = /^o[A-Za-z]{1,5}\d+$/;

function bumpDateAndVersion(sheet) {
  sheet.getRange(CONFIG.dateCell).setValue(getDateIsoFormat());
  const v = sheet.getRange(CONFIG.versionCell);
  v.setValue((parseInt(v.getValue(), 10) || 0) + 1);
}

////////////////////////////////////////////////////////////////////////////
//          Sequences: clean up, reverse complement, length, GC, Tm       //
////////////////////////////////////////////////////////////////////////////
const IUPAC = 'ACGTURYSWKMBDHVN';
const COMPLEMENT = { A: 'T', C: 'G', G: 'C', T: 'A', U: 'A', R: 'Y', Y: 'R', S: 'S', W: 'W',
                     K: 'M', M: 'K', B: 'V', D: 'H', H: 'D', V: 'B', N: 'N' };

// "5'- atg cgt -3'" -> "ATGCGT". Returns '' when there is anything other than IUPAC letters.
function cleanSequence(text) {
  const s = String(text || '').toUpperCase()
    .replace(/^\s*5['′’]?\s*-?/, '').replace(/-?\s*3['′’]?\s*$/, '')
    .replace(/[\s\d-]/g, '');
  if (!s) return '';
  return new RegExp('^[' + IUPAC + ']+$').test(s) ? s : '';
}

function reverseComplement(seq) {
  return seq.split('').reverse().map(b => COMPLEMENT[b] || 'N').join('');
}

function gcPercent(seq) {
  const gc = (seq.match(/[GCS]/g) || []).length;
  return Math.round(gc / seq.length * 1000) / 10;
}

// Nearest-neighbor Tm (SantaLucia 1998), with salt correction. Only for plain A/C/G/T.
// Gives the same value as Primer3 / Primer-BLAST at these conditions. IDT OligoAnalyzer
// uses a different salt correction and usually reads 1-3 °C higher.
const NN = {  // [ΔH kcal/mol, ΔS cal/K·mol]
  AA: [-7.9, -22.2], TT: [-7.9, -22.2], AT: [-7.2, -20.4], TA: [-7.2, -21.3],
  CA: [-8.5, -22.7], TG: [-8.5, -22.7], GT: [-8.4, -22.4], AC: [-8.4, -22.4],
  CT: [-7.8, -21.0], AG: [-7.8, -21.0], GA: [-8.2, -22.2], TC: [-8.2, -22.2],
  CG: [-10.6, -27.2], GC: [-9.8, -24.4], GG: [-8.0, -19.9], CC: [-8.0, -19.9],
};
function meltingTemp(seq) {
  seq = seq.replace(/U/g, 'T');
  if (seq.length < 8 || !/^[ACGT]+$/.test(seq)) return '';
  let dH = 0, dS = 0;
  [seq[0], seq[seq.length - 1]].forEach(b => {
    if (b === 'G' || b === 'C') { dH += 0.1; dS += -2.8; } else { dH += 2.3; dS += 4.1; }
  });
  for (let i = 0; i < seq.length - 1; i++) {
    const p = NN[seq.substr(i, 2)];
    dH += p[0]; dS += p[1];
  }
  const selfComp = seq === reverseComplement(seq);
  if (selfComp) dS += -1.4;
  dS += 0.368 * (seq.length - 1) * Math.log(CONFIG.tmSodiumMillimolar / 1000);
  const ct = CONFIG.tmOligoNanomolar * 1e-9;
  const tm = dH * 1000 / (dS + 1.987 * Math.log(selfComp ? ct : ct / 4)) - 273.15;
  return Math.round(tm * 10) / 10;
}

// [length, GC %, Tm] for a sequence cell
function sequenceStats(text) {
  const seq = cleanSequence(text);
  if (!seq) return ['', '', ''];
  return [seq.length, gcPercent(seq), meltingTemp(seq)];
}

// Oligos whose sequence is the same as seq, or its reverse complement
function findSameSequence(oligos, seq) {
  const rc = reverseComplement(seq);
  return oligos.filter(o => {
    const s = cleanSequence(o.values[SEQ]);
    return s && (s === seq || s === rc);
  }).map(o => ({ id: o.values['Name'], name: '', reverse: cleanSequence(o.values[SEQ]) !== seq }));
}

////////////////////////////////////////////////////////////////////////////
//      1. Add oligos: one or many, pasted as "name <tab> sequence"       //
////////////////////////////////////////////////////////////////////////////
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function startAddOligos() {
  const template = HtmlService.createTemplateFromFile('AddOligos');
  template.config = JSON.stringify({ scales: CONFIG.scales, purifications: CONFIG.purifications,
                                     vendor: CONFIG.defaultVendor, orderSheet: !!orderSheetUrl(),
                                     labPrefix: labPrefix(), owners: initialsOwners() });
  SpreadsheetApp.getUi().showModalDialog(template.evaluate().setWidth(760).setHeight(720), 'Add oligos');
}

// Looks like a DNA sequence (8+ bases, spaces allowed), not a word like "genotyping"
function looksLikeSequence(text) {
  const t = String(text || '').trim();
  return /^(5['′’]?-?)?[ACGTUN\s]+(-?3['′’]?)?$/i.test(t) && cleanSequence(t).length >= 8;
}

// One line per oligo: "name<tab>sequence", "name, sequence", "name sequence" or just "sequence".
// Rows copied from the lab primer list also work: name, gene / target, purpose, description,
// sequence, length (tab-separated, as Excel and Sheets copy them; the length is worked out again).
// A header row (with the word "sequence" in it) is skipped.
// Returns [{ name, sequence, error, target, purpose, description }]
function parseOligoLines(text) {
  return String(text || '').split(/\r?\n/).filter(l => l.trim()).map(line => {
    if (/\t/.test(line)) {
      const parts = line.split('\t').map(p => p.trim());
      const k = parts.findIndex((p, i) => i > 0 && looksLikeSequence(p));
      if (k > 1) {
        const sequence = cleanSequence(parts[k]);
        return { name: parts[0], target: parts[1] || '', purpose: k > 2 ? parts[2] : '',
                 description: k > 3 ? parts.slice(3, k).filter(p => p).join('; ') : '',
                 sequence: sequence, error: '' };
      }
      if (k === -1 && /sequence/i.test(line) && !parts.some(looksLikeSequence)) return null;
    }
    line = line.trim();
    let name = '', raw = line;
    if (/[\t,;]/.test(line)) {
      const parts = line.split(/\t|,|;/).map(p => p.trim()).filter(p => p);
      if (parts.length >= 2) { name = parts[0]; raw = parts[1]; } else raw = parts[0] || '';
    } else {
      // "unc-54_F ATGTC..." has a name first; "ATGTC TGCCA..." is a sequence with spaces
      const m = line.match(/^(\S+)\s+(.+)$/);
      if (m && !/^[ACGTUN]+$/i.test(m[1]) && cleanSequence(m[2])) { name = m[1]; raw = m[2]; }
    }
    const sequence = cleanSequence(raw);
    return { name: name, sequence: sequence, target: '', purpose: '', description: '',
             error: sequence ? '' : 'Not a DNA sequence: "' + raw + '" (use A C G T, or IUPAC letters like N, R, Y)' };
  }).filter(l => l);
}

// Names for the pasted lines. A name already in the series (e.g. oSH12, from an old list) is kept;
// every other line gets prefix + the next free number for that prefix (oSH13, oSH14...).
// Returns [{ name, label }]: label is a name typed on the line that was not used as the name,
// so it can be kept in the description.
function nameLines(lines, existing, prefix) {
  const taken = {};
  existing.forEach(n => { taken[String(n).trim().toUpperCase()] = true; });
  const re = new RegExp('^' + prefix.replace(/[^A-Za-z0-9]/g, '\\$&') + '(\\d+)$', 'i');
  let next = 1;
  existing.concat(lines.map(l => l.name || '')).forEach(n => {
    const m = String(n).trim().match(re);
    if (m) next = Math.max(next, Number(m[1]) + 1);
  });
  return lines.map(l => {
    const typed = String(l.name || '').trim();
    if (typed && SERIES_NAME.test(typed)) return { name: typed, label: '' };
    while (taken[(prefix + next).toUpperCase()]) next++;
    const name = prefix + next++;
    taken[name.toUpperCase()] = true;
    return { name: name, label: typed };
  });
}

function withLabel(label, description) {
  return [label, description].filter(x => x).join('; ');
}

// Called by the form's Preview: what would be added, and which ones are already in the sheet
function previewOligos(data) {
  const lines = parseOligoLines(data.lines);
  const oligos = readOligos(getOligos());
  const prefix = prefixFor(data);
  const named = nameLines(lines.filter(l => !l.error), oligos.map(o => o.values['Name']), prefix);
  let k = 0;
  return lines.map(l => {
    const out = { name: l.name, sequence: l.sequence, error: l.error, id: '', length: '', gc: '', tm: '', same: [],
                  target: l.target, purpose: l.purpose, description: l.description };
    if (l.error) return out;
    const stats = sequenceStats(l.sequence);
    const nm = named[k++];
    out.id = nm.name;
    out.name = '';
    out.description = withLabel(nm.label, out.description);
    out.length = stats[0]; out.gc = stats[1]; out.tm = stats[2];
    out.same = findSameSequence(oligos, l.sequence);
    if (oligos.some(o => o.values['Name'].trim().toUpperCase() === out.id.toUpperCase())) {
      out.same.push({ id: out.id, name: 'same name already in the sheet' });
    }
    lines.forEach(o => { if (o !== l && o.sequence && (o.sequence === l.sequence || o.sequence === reverseComplement(l.sequence))) out.same.push({ id: 'another line', name: o.name }); });
    return out;
  });
}

// Called by the form. Adds the oligos, then (if asked) sends them to the order sheet.
function addOligos(data) {
  const lines = parseOligoLines(data.lines);
  if (!lines.length) throw new Error('Paste at least one sequence.');
  const bad = lines.filter(l => l.error);
  if (bad.length) throw new Error(bad.map(l => l.error).join('\n'));
  const author = String(data.author || '').trim();
  if (!author) throw new Error('Fill in Created by.');
  const order = data.order === true || data.order === 'on' || data.order === 'true';
  if (order) checkOrderFields(data);
  const prefix = prefixFor(data);
  const lab = data.lab === true || data.lab === 'on' || data.lab === 'true';
  if (!lab && !data.confirmInitials) {
    const others = (initialsOwners()[prefix.slice(1).toUpperCase()] || []).filter(n => n.toLowerCase() !== author.toLowerCase());
    if (others.length) throw new Error(prefix + ' is already used by ' + others.join(', ') +
      '. Change your initials, or tick "They are mine" if you are the same person.');
  }

  const sheet = getOligos();
  const added = withLock(() => {
    const oligos = readOligos(sheet);
    if (!data.allowSame) {
      const same = [];
      lines.forEach(l => findSameSequence(oligos, l.sequence).forEach(s =>
        same.push((l.name || l.sequence.slice(0, 12) + '...') + ' is the same as ' + s.id +
                  (s.reverse ? ' (reverse complement)' : ''))));
      if (same.length) throw new Error('Already in the collection:\n' + same.join('\n') + '\nTick "Add them anyway" to add them again.');
    }
    const existing = oligos.map(o => o.values['Name'].trim().toUpperCase());
    const named = nameLines(lines, existing, prefix);
    const names = named.map(x => x.name);
    const clash = names.filter((n, i) => existing.indexOf(n.toUpperCase()) !== -1 ||
      names.findIndex(x => x.toUpperCase() === n.toUpperCase()) !== i);
    if (clash.length) throw new Error('These names are already used: ' + clash.join(', ') + '. Give each oligo its own name.');
    const col = getColumns(sheet);
    const first = sheet.getLastRow() + 1;
    const rows = lines.map((l, i) => {
      const v = {
        'Name': names[i], 'Created by': author,
        // A value pasted on the line wins over the one typed in the form
        'Gene / target': l.target || String(data.target || '').trim(),
        'Purpose': l.purpose || String(data.purpose || '').trim(),
        'Description': withLabel(named[i].label, l.description || String(data.description || '').trim()),
        [SEQ]: l.sequence, 'Length': l.sequence.length, 'Product size': String(data.product || '').trim(), 'Order': '',
      };
      const row = new Array(col.count).fill('');
      OLIGO_HEADERS.forEach(h => { row[col[h] - 1] = v[h]; });
      return { id: names[i], name: '', sequence: l.sequence, length: l.sequence.length, row: first + i, values: row };
    });
    const need = first + rows.length - 1 - sheet.getMaxRows();
    if (need > 0) sheet.insertRowsAfter(sheet.getMaxRows(), need);
    sheet.getRange(first, 1, rows.length, col.count).setValues(rows.map(r => r.values));
    bumpDateAndVersion(sheet);
    return rows;
  });

  let msg = 'Added ' + added.map(a => a.id).join(', ') + '.';
  if (order) msg += ' ' + sendToOrderSheet(added, data);
  SpreadsheetApp.getActive().toast(msg, 'Oligos added', 10);
  return msg;
}

////////////////////////////////////////////////////////////////////////////
//          2. Find an oligo: by name, gene, or part of a sequence        //
////////////////////////////////////////////////////////////////////////////
function startFindOligo() {
  const html = HtmlService.createTemplateFromFile('FindOligo').evaluate().setWidth(760).setHeight(560);
  SpreadsheetApp.getUi().showModelessDialog(html, 'Find an oligo');
}

// A sequence query (6+ bases) also matches the reverse complement, e.g. to find a primer
// that binds the other strand. Anything else matches name, gene, purpose and description.
function findOligos(query) {
  const q = String(query || '').trim();
  if (!q) return [];
  const seq = cleanSequence(q);
  const isSeq = seq.length >= 6 && /^[ACGTUN]+$/.test(seq);
  const rc = isSeq ? reverseComplement(seq) : '';
  const words = q.toLowerCase().split(/\s+/);
  const found = [];
  readOligos(getOligos()).forEach(o => {
    const v = o.values;
    let match = '';
    if (isSeq) {
      const s = cleanSequence(v[SEQ]);
      if (s.indexOf(seq) !== -1) match = s === seq ? 'same sequence' : 'contains it';
      else if (s.indexOf(rc) !== -1) match = s === rc ? 'reverse complement' : 'contains the reverse complement';
      else if (s && seq.indexOf(s) !== -1) match = 'binds inside it';
      else if (s && rc.indexOf(s) !== -1) match = 'binds inside it (other strand)';
    }
    if (!match) {
      const text = [v['Name'], v['Created by'], v['Gene / target'], v['Purpose'], v['Description']].join(' ').toLowerCase();
      if (words.every(w => text.indexOf(w) !== -1)) match = 'name / gene';
    }
    if (match) found.push({ row: o.row, id: v['Name'], name: v['Purpose'], sequence: v[SEQ],
                            tm: meltingTemp(cleanSequence(v[SEQ])), target: v['Gene / target'], match: match });
  });
  return found.slice(0, 200);
}

// Selects a row on the Oligos sheet (the Find dialog's "Go to" button)
function goToRow(row) {
  const sheet = getOligos();
  sheet.activate();
  sheet.setActiveRange(sheet.getRange(row, 1, 1, OLIGO_HEADERS.length));
}

////////////////////////////////////////////////////////////////////////////
//   3. Ordering: sends oligos to the ORDER sheet (Type "Oligo")          //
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

function checkOrderFields(data) {
  if (!String(data.requester || '').trim()) throw new Error('Type your name for the order.');
  if (!isEmail(String(data.email || '').trim())) throw new Error('Type your email, so you hear back when it is ordered.');
}

// Menu item: order the oligos on the selected rows again (e.g. one ran out)
function startOrderSelected() {
  const sheet = SpreadsheetApp.getActiveSheet();
  if (sheet.getName() !== CONFIG.oligosSheet) {
    SpreadsheetApp.getUi().alert('Select the oligo rows on the "' + CONFIG.oligosSheet + '" sheet first.');
    return;
  }
  const rows = {};
  sheet.getActiveRangeList().getRanges().forEach(r => {
    for (let i = r.getRow(); i <= r.getLastRow(); i++) if (i > CONFIG.headerRow) rows[i] = true;
  });
  const picked = readOligos(sheet).filter(o => rows[o.row]).map(o => ({
    row: o.row, id: o.values['Name'], name: '', sequence: cleanSequence(o.values[SEQ]),
  }));
  if (!picked.length) {
    SpreadsheetApp.getUi().alert('Select one or more oligo rows first.');
    return;
  }
  const template = HtmlService.createTemplateFromFile('OrderOligos');
  template.config = JSON.stringify({ oligos: picked, scales: CONFIG.scales, purifications: CONFIG.purifications,
                                     vendor: CONFIG.defaultVendor });
  SpreadsheetApp.getUi().showModalDialog(template.evaluate().setWidth(680).setHeight(620),
    'Ask for ' + picked.length + ' oligo' + (picked.length > 1 ? 's' : '') + ' to be ordered');
}

// Called by the OrderOligos form
function orderSelectedOligos(data) {
  checkOrderFields(data);
  const wanted = (data.rows || []).map(Number);
  const picked = readOligos(getOligos()).filter(o => wanted.indexOf(o.row) !== -1).map(o => ({
    id: o.values['Name'], name: '', sequence: cleanSequence(o.values[SEQ]),
    length: cleanSequence(o.values[SEQ]).length, row: o.row,
  }));
  if (!picked.length) throw new Error('Those oligos are no longer on the sheet.');
  const msg = sendToOrderSheet(picked, data);
  SpreadsheetApp.getActive().toast(msg, 'Order requested', 10);
  return msg;
}

// One "Requested" row per oligo in the order sheet, one email to the orderers with every sequence,
// and an order link back in the Order column of the Oligos sheet.
function sendToOrderSheet(oligos, data) {
  checkOrderFields(data);
  const book = getOrderBook();
  const orders = book.getSheetByName(ORDER_SHEET.orders);
  if (!orders) throw new Error('The order sheet has no "' + ORDER_SHEET.orders + '" tab. Run its setup first.');
  const headers = orders.getRange(ORDER_SHEET.headerRow, 1, 1, orders.getLastColumn()).getDisplayValues()[0];
  const col = n => headers.indexOf(n) + 1;   // 0 when the column is missing
  if (!col('Order ID') || !col('Item')) throw new Error('The order sheet\'s column names are not as expected. Run "Format the sheets" there.');

  const oligoSheet = getOligos();
  const sheetUrl = SpreadsheetApp.getActiveSpreadsheet().getUrl() + '#gid=' + oligoSheet.getSheetId();
  const scale = String(data.scale || '');
  const purification = String(data.purification || '');
  const vendor = String(data.vendor || CONFIG.defaultVendor).trim();
  const common = {
    'Request date': new Date(), 'Requested by': String(data.requester).trim(), 'Requester email': String(data.email).trim(),
    'Vendor': vendor, 'Quantity': 1, 'Unit price': data.price === '' || data.price == null ? '' : Number(data.price),
    'Grant': String(data.grant || ''), 'Status': 'Requested', 'Type': 'Oligo',
  };

  const lock = LockService.getScriptLock();
  lock.waitLock(CONFIG.lockTimeoutMs);
  const ids = [];
  try {
    const n = orders.getLastRow() - ORDER_SHEET.headerRow;
    let max = 0;
    if (n > 0) {
      orders.getRange(ORDER_SHEET.headerRow + 1, col('Order ID'), n, 1).getDisplayValues().forEach(r => {
        const m = r[0].trim().match(/^ORD-(\d+)$/);
        if (m) max = Math.max(max, parseInt(m[1], 10));
      });
    }
    const first = orders.getLastRow() + 1;
    const need = first + oligos.length - 1 - orders.getMaxRows();
    if (need > 0) orders.insertRowsAfter(orders.getMaxRows(), need);
    oligos.forEach((o, i) => {
      const r = first + i;
      const id = ORDER_SHEET.idPrefix + String(max + 1 + i).padStart(4, '0');
      ids.push(id);
      const values = Object.assign({}, common, {
        'Order ID': id,
        'Item': 'Oligo ' + o.id + (o.name ? ' ' + o.name : '') + ' (' + o.length + ' nt' + (scale ? ', ' + scale : '') +
                (purification && !/desalt/i.test(purification) ? ', ' + purification : '') + ')',
        'Catalog #': o.id,
        'Notes': o.sequence + (data.notes ? ' | ' + String(data.notes).trim() : ''),
      });
      Object.keys(values).forEach(k => { if (col(k)) orders.getRange(r, col(k)).setValue(values[k]); });
      if (col('Request date')) orders.getRange(r, col('Request date')).setNumberFormat('yyyy-mm-dd');
      if (col('Total') && col('Quantity') && col('Unit price')) {
        const q = columnLetter(col('Quantity')) + r, p = columnLetter(col('Unit price')) + r;
        orders.getRange(r, col('Total')).setFormula('=IF(OR(' + q + '="",' + p + '=""),"",' + q + '*' + p + ')');
      }
      // Link back to the oligo's row in this sheet
      if (col('Linked to')) orders.getRange(r, col('Linked to'))
        .setFormula(hyperlinkFormula(sheetUrl + '&range=A' + o.row, 'Oligo ' + o.id));
    });
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }

  // Order column on the Oligos sheet: clickable order number
  const oc = getColumns(oligoSheet);
  const ordersUrl = book.getUrl() + '#gid=' + orders.getSheetId();
  oligos.forEach((o, i) => {
    oligoSheet.getRange(o.row, oc['Order']).setFormula(hyperlinkFormula(ordersUrl, ids[i] + ' requested ' + getDateIsoFormat()));
  });

  const mail = emailOrderers(book, orders, oligos, ids, common, scale, purification, String(data.notes || '').trim());
  return (ids.length > 1 ? ids[0] + ' to ' + ids[ids.length - 1] : ids[0]) + ' sent to the order sheet. ' + mail;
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

function emailOrderers(book, orders, oligos, ids, v, scale, purification, notes) {
  const settings = book.getSheetByName(ORDER_SHEET.settings);
  // The people chosen with "Set who gets order emails"; otherwise the order sheet's orderers
  const to = getOrderNotifyEmails();
  if (!to.length && settings && settings.getLastRow() > 2) {
    settings.getRange(3, 6, settings.getLastRow() - 2, 1).getDisplayValues()
      .forEach(r => { if (isEmail(r[0].trim())) to.push(r[0].trim()); });
  }
  if (!to.length) return 'No email sent: choose who gets order emails (menu: Set who gets order emails).';
  // Name <tab> sequence: pastes straight into IDT's bulk input
  const list = oligos.map(o => o.id + (o.name ? '_' + o.name : '') + '\t' + o.sequence).join('\n');
  try {
    MailApp.sendEmail({
      to: to.join(','),
      replyTo: v['Requester email'],
      subject: 'Oligo order ' + ids[0] + (ids.length > 1 ? ' to ' + ids[ids.length - 1] : '') + ': ' +
               oligos.length + ' oligo' + (oligos.length > 1 ? 's' : '') + ' (' + v['Requested by'] + ')',
      body: v['Requested by'] + ' asked for ' + oligos.length + ' oligo' + (oligos.length > 1 ? 's' : '') + ' to be ordered.\n\n' +
        'Vendor: ' + v['Vendor'] + '\nScale: ' + (scale || '-') + '\nPurification: ' + (purification || '-') +
        '\nGrant: ' + (v['Grant'] || '-') + (notes ? '\nNotes: ' + notes : '') +
        '\n\nName and sequence (5\'→3\'), ready to paste into the vendor\'s bulk input:\n\n' + list +
        '\n\nOrder sheet: ' + book.getUrl() + '#gid=' + orders.getSheetId(),
    });
    return 'Email sent to ' + to.join(', ') + '.';
  } catch (e) {
    console.log('Order email failed: ' + e);
    return 'The order was saved, but the email failed: ' + e.message;
  }
}

////////////////////////////////////////////////////////////////////////////
//         Fill in Length / GC % / Tm for oligos pasted in by hand         //
////////////////////////////////////////////////////////////////////////////
// Use after pasting your old oligo list into the sheet. Also names rows that have no name.
function fillInMissing() {
  const sheet = getOligos();
  const result = withLock(() => {
    const col = getColumns(sheet);
    const n = sheet.getLastRow() - CONFIG.headerRow;
    if (n < 1) return { stats: 0, numbered: [], bad: [] };
    const values = sheet.getRange(CONFIG.headerRow + 1, 1, n, col.count).getValues();
    const unnamed = values.map((r, i) => (String(r[col[SEQ] - 1]).trim() && !String(r[col['Name'] - 1]).trim()) ? i : -1)
      .filter(i => i !== -1);
    // Each unnamed oligo is named after its Created by (or as a lab oligo when that is empty)
    const newNames = [];
    unnamed.forEach(i => {
      const who = String(values[i][col['Created by'] - 1]).trim();
      const prefix = initialsOf(who) ? 'o' + initialsOf(who) : labPrefix();
      const name = nameLines([{ name: '' }], values.map(r => String(r[col['Name'] - 1])), prefix)[0].name;
      values[i][col['Name'] - 1] = name;
      newNames.push(name);
    });
    const bad = [];
    let stats = 0;
    values.forEach((r, i) => {
      const raw = String(r[col[SEQ] - 1]).trim();
      if (!raw) return;
      const seq = cleanSequence(raw);
      if (!seq) { bad.push(CONFIG.headerRow + 1 + i); return; }
      r[col[SEQ] - 1] = seq;
      r[col['Length'] - 1] = seq.length;
      stats++;
    });
    // Only write the columns this changes, so formulas elsewhere (Order links) are kept
    ['Name', SEQ, 'Length'].forEach(h => {
      sheet.getRange(CONFIG.headerRow + 1, col[h], n, 1).setValues(values.map(r => [r[col[h] - 1]]));
    });
    bumpDateAndVersion(sheet);
    return { stats: stats, numbered: newNames, bad: bad };
  });
  let msg = 'Updated the length of ' + result.stats + ' oligos.';
  if (result.numbered.length) msg += ' Named ' + result.numbered.length + ' that had no name (' + result.numbered[0] +
    (result.numbered.length > 1 ? ' to ' + result.numbered[result.numbered.length - 1] : '') + ').';
  if (result.bad.length) msg += ' Rows with something other than a DNA sequence: ' + result.bad.join(', ') + '.';
  SpreadsheetApp.getActive().toast(msg, 'Done', 10);
}

// Menu item: shows the reverse complement of the selected oligo
function showReverseComplement() {
  const sheet = SpreadsheetApp.getActiveSheet();
  const ui = SpreadsheetApp.getUi();
  if (sheet.getName() !== CONFIG.oligosSheet || sheet.getActiveCell().getRow() <= CONFIG.headerRow) {
    ui.alert('Select an oligo row on the "' + CONFIG.oligosSheet + '" sheet first.');
    return;
  }
  const col = getColumns(sheet);
  const r = sheet.getActiveCell().getRow();
  const seq = cleanSequence(sheet.getRange(r, col[SEQ]).getDisplayValue());
  if (!seq) { ui.alert('That row has no DNA sequence.'); return; }
  ui.alert(sheet.getRange(r, col['Name']).getDisplayValue() + ' reverse complement (5\'→3\')',
           reverseComplement(seq), ui.ButtonSet.OK);
}

////////////////////////////////////////////////////////////////////////////
//                 Sorting, last line and backups                         //
////////////////////////////////////////////////////////////////////////////
function goToLastLine() {
  const sheet = SpreadsheetApp.getActiveSheet();
  SpreadsheetApp.setActiveRange(sheet.getRange(Math.max(1, sheet.getLastRow()), 1));
}

// Sorts by name, with numbers in order (oREC2 before oREC10)
function sortByName() {
  const sheet = getOligos();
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

// Menu "Turn on weekly backups" (or run setupWeeklyBackupTrigger once from the editor).
function createBackup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const version = parseInt(getOligos().getRange(CONFIG.versionCell).getValue(), 10) || 0;
  const saveName = ss.getName() + '_backup_' + getDateIsoFormat() + '_v' + version;
  DriveApp.getFileById(ss.getId()).makeCopy(saveName, DriveApp.getFolderById(CONFIG.backupsFolderId));
  return saveName;
}

function createBackupFromMenu() {
  SpreadsheetApp.getActive().toast('Backup saved as ' + createBackup());
}

// Backs up once a week, Sunday around 2 AM (the script's time zone). Replaces any earlier
// backup trigger, including the old daily one, so running it again never makes duplicates.
function setupWeeklyBackupTrigger() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'createBackup')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('createBackup').timeBased().onWeekDay(ScriptApp.WeekDay.SUNDAY).atHour(2).create();
}

function setupWeeklyBackupFromMenu() {
  try {
    DriveApp.getFolderById(CONFIG.backupsFolderId);
  } catch (e) {
    SpreadsheetApp.getUi().alert('Set backupsFolderId at the top of Code.gs to a Drive folder you can edit, save, and try again.');
    return;
  }
  setupWeeklyBackupTrigger();
  SpreadsheetApp.getActive().toast('A backup will be saved every Sunday around 2 AM.', 'Weekly backups on', 8);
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
  'Name': 110, 'Created by': 130, 'Product size': 130, 'Gene / target': 130, 'Purpose': 200, 'Description': 280, [SEQ]: 340, 'Length': 65, 'Order': 170,
};
const LEFT_ALIGNED = ['Name', 'Gene / target', 'Purpose', 'Description', SEQ];

function setupOligoSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(CONFIG.oligosSheet);
  if (!s) {
    s = ss.insertSheet(CONFIG.oligosSheet, 0);
    s.getRange('A1').setValue(CONFIG.labName + ' lab oligo collection');
    s.getRange('A2:H2').setValues([['Lab oligos', CONFIG.oligoPrefix || 'oABC', '', '',
                                    'Last edited', getDateIsoFormat(), 'Version', 1]]);
    s.getRange(CONFIG.headerRow, 1, 1, OLIGO_HEADERS.length).setValues([OLIGO_HEADERS]);
  }
  formatSheet();
  SpreadsheetApp.getActive().toast('The Oligos sheet is ready. Check the lab oligo prefix at the top.');
}

// Adds missing columns (e.g. Description, new in this version) and moves the columns into the
// OLIGO_HEADERS order. Whole columns move, so every oligo keeps its own values and links.
// Your own extra columns end up after the standard ones.
// Old columns that still hold something: [column name]
function oldColumnsInUse(s) {
  const header = CONFIG.headerRow;
  const n = s.getLastRow() - header;
  if (n < 1) return [];
  const headers = s.getRange(header, 1, 1, Math.max(s.getLastColumn(), 1)).getDisplayValues()[0].map(h => h.trim());
  return OLD_COLUMNS.filter(h => headers.indexOf(h) !== -1 &&
    s.getRange(header + 1, headers.indexOf(h) + 1, n, 1).getDisplayValues().some(r => r[0].trim()));
}

function arrangeColumns(s) {
  const header = CONFIG.headerRow;
  const read = () => s.getRange(header, 1, 1, Math.max(s.getLastColumn(), 1)).getDisplayValues()[0].map(h => h.trim());
  let headers = read();
  // Columns of the earlier version: an oligo with no name keeps its old oligo # as its name,
  // then the old columns are deleted (formatSheet asks first when they hold anything)
  const old = OLD_COLUMNS.map(h => ({ h: h, c: headers.indexOf(h) + 1 })).filter(x => x.c > 0);
  if (old.length) {
    const n = s.getLastRow() - header;
    const cName = headers.indexOf('Name') + 1, cId = headers.indexOf('Oligo #') + 1;
    if (cName && cId && n > 0) {
      const names = s.getRange(header + 1, cName, n, 1).getValues();
      const ids = s.getRange(header + 1, cId, n, 1).getDisplayValues();
      s.getRange(header + 1, cName, n, 1).setValues(names.map((r, i) => [String(r[0]).trim() ? r[0] : ids[i][0]]));
    }
    if (s.getFilter()) s.getFilter().remove();
    s.setFrozenColumns(0);
    // Deleting columns also shifts the prefix / next number cells above the table: keep those in place
    const top = s.getRange(1, 1, header - 1, s.getMaxColumns());
    const topValues = top.getValues();
    old.map(x => x.c).sort((a, b) => b - a).forEach(c => s.deleteColumn(c));
    const width = s.getMaxColumns();
    s.getRange(1, 1, header - 1, width).clearContent().setValues(topValues.map(r => r.slice(0, width)));
    headers = read();
  }
  let last = headers.length;
  while (last > 0 && !headers[last - 1]) last--;
  const missing = OLIGO_HEADERS.filter(h => headers.indexOf(h) === -1);
  if (missing.length) {
    if (last + missing.length > s.getMaxColumns()) s.insertColumnsAfter(s.getMaxColumns(), last + missing.length - s.getMaxColumns());
    s.getRange(header, last + 1, 1, missing.length).setValues([missing]);
    headers = read();
  }
  if (OLIGO_HEADERS.every((h, i) => headers[i] === h)) return;
  // Moving columns works best without a filter or frozen columns; formatSheet puts both back
  if (s.getFilter()) s.getFilter().remove();
  s.setFrozenColumns(0);
  // Whole columns move, including the prefix / next number cells above the table: keep those in place
  const top = s.getRange(1, 1, header - 1, s.getMaxColumns());
  const topValues = top.getValues();
  OLIGO_HEADERS.forEach((h, i) => {
    const at = headers.indexOf(h) + 1;
    if (at !== i + 1) {
      s.moveColumns(s.getRange(1, at, s.getMaxRows(), 1), i + 1);
      headers = read();
    }
  });
  top.clearContent().setValues(topValues);
}

function formatSheet() {
  const s = getOligos();
  const header = CONFIG.headerRow;
  // Put back any missing column names (keeps extra columns you added at the end)
  const current = s.getRange(header, 1, 1, OLIGO_HEADERS.length).getDisplayValues()[0];
  if (current.every(h => !h.trim())) s.getRange(header, 1, 1, OLIGO_HEADERS.length).setValues([OLIGO_HEADERS]);
  const used = oldColumnsInUse(s);
  if (used.length) {
    const ui = SpreadsheetApp.getUi();
    const ok = ui.alert('Delete the old columns?',
      'These columns will be deleted with everything in them: ' + used.join(', ') +
      '.\n\nOligos without a name get their Oligo # as their name. To keep a copy first, choose No, ' +
      'run "Create a backup now", then "Format the sheet" again.', ui.ButtonSet.YES_NO);
    if (ok !== ui.Button.YES) {
      SpreadsheetApp.getActive().toast('Nothing was changed.');
      return;
    }
  }
  withLock(() => arrangeColumns(s));
  const nCols = Math.max(s.getLastColumn(), OLIGO_HEADERS.length);
  const col = getColumns(s);

  const top = s.getRange(1, 1, header - 1, nCols);
  top.clearFormat();
  top.setBackground(THEME.settings).setFontColor(THEME.settingsText).setFontFamily('Arial').setFontSize(10)
    .setVerticalAlignment('middle');
  s.getRange('A1').setFontSize(13).setFontWeight('bold');
  // Row 2: lab prefix, how names are made, last edited, version
  s.getRange('A2').setValue('Lab oligos');
  s.getRange('C2:D2').setValues([['Personal oligos', 'o + first & last initials + #  (oSH1, oSH2...)']]);
  [CONFIG.prefixCell, CONFIG.dateCell, CONFIG.versionCell].forEach(a1 => s.getRange(a1)
    .setBackground('#ffffff').setFontColor('#000000').setFontWeight('bold').setHorizontalAlignment('center')
    .setBorder(true, true, true, true, null, null, THEME.valueBorder, SpreadsheetApp.BorderStyle.SOLID));

  const rows = Math.max(s.getMaxRows() - header, 1);
  const table = s.getRange(header, 1, rows + 1, nCols);
  s.getBandings().forEach(b => b.remove());
  table.clearFormat();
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
  // Sequences in a fixed-width font, so they line up and are easy to read
  s.getRange(header + 1, col[SEQ], rows, 1).setFontFamily('Roboto Mono');
  table.clearDataValidations();
  const filter = s.getFilter();
  if (filter && filter.getRange().getLastColumn() < nCols) filter.remove();
  if (!s.getFilter()) table.createFilter();
  s.setFrozenRows(header);
  s.setFrozenColumns(1);
  OLIGO_HEADERS.forEach(h => s.setColumnWidth(col[h], COLUMN_WIDTHS[h] || 120));
}

////////////////////////////////////////////////////////////////////////////
//                                 Menu                                   //
////////////////////////////////////////////////////////////////////////////
function onOpen() {
  SpreadsheetApp.getUi().createMenu(CONFIG.menuName)
    .addItem('Add oligos', 'startAddOligos')
    .addItem('Find an oligo (name, gene or sequence)', 'startFindOligo')
    .addItem('Order the selected oligos', 'startOrderSelected')
    .addItem('Set who gets order emails', 'setOrderNotifyEmails')
    .addItem('Reverse complement of the selected oligo', 'showReverseComplement')
    .addSeparator()
    .addItem('Go to the last line', 'goToLastLine')
    .addItem('Sort by name', 'sortByName')
    .addSeparator()
    .addItem('Fill in length and names (after pasting oligos in)', 'fillInMissing')
    .addItem('Create a backup now', 'createBackupFromMenu')
    .addItem('Turn on weekly backups', 'setupWeeklyBackupFromMenu')
    .addItem('Set up a blank oligo sheet', 'setupOligoSheet')
    .addItem('Format the sheet', 'formatSheet')
    .addToUi();
}
