/**
 * IP Functions for Google Sheets
 *
 * Written by Jason Emery, August 2013.
 *
 * History
 *   8/18/2016  New onOpen menu
 *   1/15/2022  substr() replaced with substring()/slice()
 *   6/25/2022  Misc updates and fixes
 *   12/18/2026 Rewritten for the V8 runtime (Rhino is retired):
 *              - all math done on 32-bit integers instead of string juggling
 *              - every custom function accepts a range, e.g. =IPNETWORK(A2:A100)
 *              - autocomplete help for every function (@customfunction)
 *              - real errors (#ERROR! with a message) instead of text results
 *              - UiApp help dialog replaced with HtmlService
 *              - fixed IPBIN2DD padding, SUBNETFILL across a row, IPSORT
 *                dropping the /mask, TOLOWER blanking zeros and formulas,
 *                IPADD(ip, 0), IPHOSTS for /31 and /32
 *              - no more changes to String/Array prototypes
 *   12/18/2026 Published as the ip-functions Editor add-on (Extensions menu).
 *              Messages are shown as notes (toasts) instead of pop-ups, so the
 *              add-on needs only the spreadsheets.currentonly permission.
 *   12/21/2026 Marketplace review fixes: Subnet Fill and IP Fill set up an
 *              example in the sheet (value, cell note and selection) when the
 *              selected cell is empty or not a subnet, instead of only showing
 *              a note; new "Insert example sheet" menu item; Help points to the
 *              example sheet and the step-by-step help page.
 *   12/22/2026 Menu item "Help" renamed "How to use ip-functions": Google adds its
 *              own Help item to every add-on menu.
 *
 * @OnlyCurrentDoc
 */

const HELP_URL = 'https://jemery27.github.io/ip-functions/sheets.html';

/** Largest number of addresses IPFILL will list (a /16). */
const MAX_FILL = 65536;

/* ------------------------------------------------------------------ */
/* Menu                                                                */
/* ------------------------------------------------------------------ */

function onOpen(e) {
  // Add-on menus live under Extensions → ip-functions. Building the menu needs no
  // authorization, so this works before the add-on is enabled in a file.
  SpreadsheetApp.getUi()
    .createAddonMenu()
    .addItem('Subnet Fill', 'SUBNETFILL')
    .addItem('IP Fill (list addresses below)', 'IPFILL_UTIL')
    .addItem('IP Sort', 'IPSORT')
    .addSeparator()
    .addItem('To Lower', 'TOLOWER')
    .addItem('Remove Formulas', 'REMOVE_FORMULAS')
    .addSeparator()
    .addItem('Insert example sheet', 'INSERT_EXAMPLES')
    .addItem('How to use ip-functions', 'OPEN_HELP')
    .addToUi();
}

function onInstall(e) {
  onOpen(e);
}

function OPEN_HELP() {
  note_('To see every function and tool working, choose Extensions > ip-functions > ' +
    'Insert example sheet. Step-by-step help: ' + HELP_URL, 'How to use ip-functions', 30);
}

/* ------------------------------------------------------------------ */
/* Core helpers (names ending in _ are hidden from the sheet)          */
/* ------------------------------------------------------------------ */

const IP_RE_ = /^(\d{1,3})\.(\d{1,3})\.(\d{1,3})\.(\d{1,3})(?:\/(\d{1,2}))?$/;

/** Parses "a.b.c.d" or "a.b.c.d/len" into {ip, len, hasMask}. Throws if invalid. */
function parse_(value) {
  if (value === null || value === undefined || value === '') {
    throw new Error('No IP address given');
  }
  const text = String(value).trim();
  const m = IP_RE_.exec(text);
  if (!m) throw new Error('Invalid IP: ' + text);
  const octets = [m[1], m[2], m[3], m[4]];
  let ip = 0;
  for (const o of octets) {
    if (o.length > 1 && o[0] === '0') throw new Error('Invalid IP (leading zero): ' + text);
    const n = Number(o);
    if (n > 255) throw new Error('Invalid IP (octet over 255): ' + text);
    ip = ip * 256 + n;
  }
  const hasMask = m[5] !== undefined;
  const len = hasMask ? Number(m[5]) : 32;
  if (len > 32 || (hasMask && m[5].length > 1 && m[5][0] === '0')) {
    throw new Error('Invalid mask: ' + text);
  }
  return { ip: ip, len: len, hasMask: hasMask };
}

function mask_(len) {
  return len === 0 ? 0 : (0xffffffff << (32 - len)) >>> 0;
}

function network_(ip, len) {
  return (ip & mask_(len)) >>> 0;
}

function broadcast_(ip, len) {
  return (network_(ip, len) | (~mask_(len) >>> 0)) >>> 0;
}

function dotted_(n) {
  if (!Number.isInteger(n) || n < 0 || n > 0xffffffff) {
    throw new Error('Address out of range (0 to 4294967295): ' + n);
  }
  return [n >>> 24, (n >>> 16) & 255, (n >>> 8) & 255, n & 255].join('.');
}

function isBlank_(v) {
  return v === '' || v === null || v === undefined;
}

/**
 * Runs fn on single values, or cell by cell when an argument is a range.
 * A single bad value throws (the cell shows #ERROR! with the message);
 * inside a range the bad cell shows the message as text so the rest still works.
 */
function each_(fn, a, b) {
  const aArr = Array.isArray(a);
  const bArr = Array.isArray(b);
  if (!aArr && !bArr) return fn(a, b);
  const shape = aArr ? a : b;
  return shape.map(function (row, r) {
    return row.map(function (_, c) {
      const av = aArr ? (a[r] || [])[c] : a;
      const bv = bArr ? (b[r] || [])[c] : b;
      if (isBlank_(av)) return '';
      try {
        return fn(av, bv);
      } catch (err) {
        return 'ERROR: ' + err.message;
      }
    });
  });
}

/* ------------------------------------------------------------------ */
/* Custom functions                                                    */
/* ------------------------------------------------------------------ */

/**
 * The network address of a subnet.
 * @param {string} ip An address with mask, e.g. "10.1.2.77/24", or a range.
 * @return The network address, e.g. "10.1.2.0".
 * @customfunction
 */
function IPNETWORK(ip) {
  return each_(function (v) {
    const p = parse_(v);
    return dotted_(network_(p.ip, p.len));
  }, ip);
}

/**
 * The broadcast (last) address of a subnet.
 * @param {string} ip An address with mask, e.g. "10.1.2.0/24", or a range.
 * @return The broadcast address, e.g. "10.1.2.255".
 * @customfunction
 */
function IPBROADCAST(ip) {
  return each_(function (v) {
    const p = parse_(v);
    return dotted_(broadcast_(p.ip, p.len));
  }, ip);
}

/**
 * The next subnet of the same size.
 * @param {string} ip A subnet with mask, e.g. "10.1.2.0/24", or a range.
 * @return The next subnet, e.g. "10.1.3.0/24".
 * @customfunction
 */
function IPNEXTNET(ip) {
  return each_(function (v) {
    const p = parse_(v);
    if (!p.hasMask) throw new Error('Needs a /mask: ' + v);
    const next = broadcast_(p.ip, p.len) + 1;
    if (next > 0xffffffff) throw new Error('No subnet after ' + v);
    return dotted_(next) + '/' + p.len;
  }, ip);
}

/**
 * TRUE if the first address or subnet lies inside the second subnet.
 * @param {string} ip1 The address or subnet to test, e.g. "5.6.7.9", or a range.
 * @param {string} ip2 The containing subnet, e.g. "5.6.7.0/28", or a range.
 * @return TRUE or FALSE.
 * @customfunction
 */
function IPISIN(ip1, ip2) {
  return each_(function (a, b) {
    const p1 = parse_(a);
    const p2 = parse_(b);
    if (p1.len < p2.len) return false;
    return network_(p1.ip, p2.len) === network_(p2.ip, p2.len);
  }, ip1, ip2);
}

/**
 * The mask length of an address. An address with no mask counts as /32.
 * @param {string} ip An address, e.g. "10.1.2.0/24", or a range.
 * @return The mask length, e.g. 24.
 * @customfunction
 */
function IPMASKLEN(ip) {
  return each_(function (v) {
    return parse_(v).len;
  }, ip);
}

/**
 * The dotted-decimal subnet mask.
 * @param {string} ip A subnet, e.g. "10.1.2.0/24", or a range.
 * @return The mask, e.g. "255.255.255.0".
 * @customfunction
 */
function IPMASK(ip) {
  return each_(function (v) {
    return dotted_(mask_(parse_(v).len));
  }, ip);
}

/**
 * The wildcard (inverse) mask, as used in ACLs.
 * @param {string} ip A subnet, e.g. "10.1.2.0/24", or a range.
 * @return The wildcard mask, e.g. "0.0.0.255".
 * @customfunction
 */
function IPMASKWILD(ip) {
  return each_(function (v) {
    return dotted_(~mask_(parse_(v).len) >>> 0);
  }, ip);
}

/**
 * The number of usable host addresses in a subnet. Network and broadcast
 * addresses are not counted, except that a /31 has 2 and a /32 has 1.
 * @param {string} ip A subnet, e.g. "10.1.2.0/24", or a range.
 * @return The host count, e.g. 254.
 * @customfunction
 */
function IPHOSTS(ip) {
  return each_(function (v) {
    const len = parse_(v).len;
    if (len === 32) return 1;
    if (len === 31) return 2;
    return Math.pow(2, 32 - len) - 2;
  }, ip);
}

/**
 * Adds a number to an address. Use a negative number to subtract.
 * @param {string} ip An address, e.g. "10.1.2.0/24", or a range.
 * @param {number} x How much to add. Leave it out to add 1.
 * @return The new address without a mask, e.g. "10.1.2.2".
 * @customfunction
 */
function IPADD(ip, x) {
  return each_(function (v, n) {
    const add = isBlank_(n) ? 1 : Number(n);
    if (!Number.isInteger(add)) throw new Error('Not a whole number: ' + n);
    return dotted_(parse_(v).ip + add);
  }, ip, x);
}

/**
 * One octet of an address, or all four across a row if octet is left out.
 * @param {string} ip An address, e.g. "5.6.7.0/27", or a range.
 * @param {number} octet 1 to 4. Leave it out to get all four.
 * @return The octet as a number, e.g. 7 for octet 3.
 * @customfunction
 */
function IPOCTET(ip, octet) {
  if (!Array.isArray(ip) && !Array.isArray(octet) && isBlank_(octet)) {
    const n = parse_(ip).ip;
    return [[n >>> 24, (n >>> 16) & 255, (n >>> 8) & 255, n & 255]];
  }
  return each_(function (v, o) {
    const k = Number(o);
    if (![1, 2, 3, 4].includes(k)) throw new Error('Octet must be 1 to 4');
    const n = parse_(v).ip;
    return (n >>> (8 * (4 - k))) & 255;
  }, ip, octet);
}

/**
 * The address part of CIDR notation, without the mask.
 * @param {string} ip An address, e.g. "10.1.2.77/24", or a range.
 * @return The address, e.g. "10.1.2.77".
 * @customfunction
 */
function IPADDR(ip) {
  return each_(function (v) {
    return dotted_(parse_(v).ip);
  }, ip);
}

/**
 * TRUE if the value is a valid address, with or without a /mask.
 * @param {string} ip The value to check, or a range.
 * @return TRUE or FALSE.
 * @customfunction
 */
function IPVALID(ip) {
  const check = function (v) {
    try {
      parse_(v);
      return true;
    } catch (err) {
      return false;
    }
  };
  if (!Array.isArray(ip)) return check(ip);
  return ip.map(function (row) {
    return row.map(function (v) {
      return isBlank_(v) ? '' : check(v);
    });
  });
}

/**
 * Lists every address from the given one to the end of its subnet, down a column.
 * Works up to a /16 (65,536 addresses).
 * @param {string} ip A subnet, e.g. "5.6.7.0/28".
 * @return One address per row.
 * @customfunction
 */
function IPFILL(ip) {
  if (Array.isArray(ip)) ip = ip[0][0];
  const p = parse_(ip);
  const last = broadcast_(p.ip, p.len);
  const count = last - p.ip + 1;
  if (count > MAX_FILL) {
    throw new Error('Too many addresses (' + count + '). IPFILL works up to a /16.');
  }
  const out = [];
  for (let n = p.ip; n <= last; n++) out.push([dotted_(n)]);
  return out;
}

/**
 * Converts a whole number to a dotted-decimal address.
 * @param {number} ip A number from 0 to 4294967295, or a range.
 * @return The address, e.g. "5.6.7.0".
 * @customfunction
 */
function IPDEC2DD(ip) {
  return each_(function (v) {
    return dotted_(Number(v));
  }, ip);
}

/**
 * Converts an address to 8 hex digits. Any /mask is ignored.
 * @param {string} ip An address, e.g. "5.6.7.0", or a range.
 * @return Hex text, e.g. "05060700".
 * @customfunction
 */
function IPDD2HEX(ip) {
  return each_(function (v) {
    return ('00000000' + parse_(v).ip.toString(16)).slice(-8);
  }, ip);
}

/**
 * Converts an address to 32 binary digits. Any /mask is ignored.
 * @param {string} ip An address, e.g. "5.6.7.0", or a range.
 * @return Binary text, 32 characters long.
 * @customfunction
 */
function IPDD2BIN(ip) {
  return each_(function (v) {
    return ('0'.repeat(32) + parse_(v).ip.toString(2)).slice(-32);
  }, ip);
}

/**
 * Converts an address to a whole number. Any /mask is ignored.
 * @param {string} ip An address, e.g. "5.6.7.0", or a range.
 * @return The number, e.g. 84281088.
 * @customfunction
 */
function IPDD2DEC(ip) {
  return each_(function (v) {
    return parse_(v).ip;
  }, ip);
}

/**
 * Converts binary digits to a dotted-decimal address. Short values are padded
 * with zeros on the left; only the last 32 digits of long values are used.
 * @param {string} ip Binary text, or a range.
 * @return The address, e.g. "5.6.7.0".
 * @customfunction
 */
function IPBIN2DD(ip) {
  return each_(function (v) {
    let bits = String(v).trim();
    if (!/^[01]+$/.test(bits)) throw new Error('Not binary: ' + bits);
    bits = ('0'.repeat(32) + bits).slice(-32);
    return dotted_(parseInt(bits, 2));
  }, ip);
}

/* ------------------------------------------------------------------ */
/* Menu actions                                                        */
/* ------------------------------------------------------------------ */

/**
 * Shows a short note in the corner of the sheet. Notes (toasts) need no extra
 * permission, unlike pop-up alerts and dialogs.
 */
function note_(message, title, seconds) {
  SpreadsheetApp.getActive().toast(message, title || 'ip-functions', seconds || 10);
}

function alert_(message) {
  note_(message);
}

const MENU_ = 'Extensions > ip-functions > ';
const FILL_COUNT_ = 8;
const SUBNET_NOTE_ = 'ip-functions Subnet Fill: replace this example with your first subnet ' +
  '(address/mask, e.g. 192.168.10.0/24). Keep this cell and the cells below it selected ' +
  '(one cell per subnet), then choose ' + MENU_ + 'Subnet Fill.';
const IPFILL_NOTE_ = 'ip-functions IP Fill: replace this example with your subnet ' +
  '(address/mask, e.g. 192.168.1.0/28). Select only this cell, then choose ' + MENU_ +
  'IP Fill. Its addresses are listed in the cells below.';

/** Removes a cell note that one of the tools added, leaving the user's own notes alone. */
function clearOurNote_(cell, text) {
  if (cell.getNote() === text) cell.clearNote();
}

/**
 * Fills the selected column (or row) with consecutive subnets, starting from
 * the subnet in the first cell. When the first cell is empty, it sets up an
 * example (subnet, cell note and selection) for the user to change.
 */
function SUBNETFILL() {
  const range = SpreadsheetApp.getActiveRange();
  const sheet = range.getSheet();
  const first = range.getCell(1, 1);
  const value = String(first.getDisplayValue()).trim();
  const single = range.getNumRows() === 1 && range.getNumColumns() === 1;
  const fillRange = single
    ? range.offset(0, 0, Math.min(FILL_COUNT_, sheet.getMaxRows() - range.getRow() + 1), 1)
    : range;
  const where = fillRange.getA1Notation();

  if (value === '') {
    first.setValue('10.0.0.0/24').setNote(SUBNET_NOTE_);
    fillRange.activate();
    note_('An example subnet is now in ' + first.getA1Notation() + ' and ' + where +
      ' is selected. Change the example to your first subnet (address/mask, e.g. ' +
      '192.168.10.0/24), then choose Subnet Fill again to fill the selected cells.', 'Subnet Fill', 30);
    return;
  }
  let p = null;
  try { p = parse_(value); } catch (err) { /* reported below */ }
  if (!p || !p.hasMask) {
    first.activate();
    note_(first.getA1Notation() + ' holds "' + value + '", but Subnet Fill starts from a subnet ' +
      'with a /mask, such as 10.1.0.0/24. Change it and choose Subnet Fill again, or select an ' +
      'empty cell and choose Subnet Fill to get an example.', 'Subnet Fill', 30);
    return;
  }
  if (single) {
    fillRange.activate();
    note_(where + ' is selected: ' + fillRange.getNumRows() + ' subnets starting with ' + value +
      '. Choose Subnet Fill again to fill them, or change the selection first to fill more ' +
      'or fewer cells. Cells in the selection are overwritten.', 'Subnet Fill', 30);
    return;
  }
  const count = range.getNumRows() > 1 ? range.getNumRows() : range.getNumColumns();
  let current = value;
  const list = [current];
  try {
    for (let i = 1; i < count; i++) {
      current = IPNEXTNET(current);
      list.push(current);
    }
  } catch (err) {
    note_('Subnet Fill stopped: ' + err.message + ' Nothing was changed.', 'Subnet Fill', 20);
    return;
  }
  if (range.getNumRows() > 1) {
    range.offset(0, 0, count, 1).setValues(list.map(function (s) { return [s]; }));
  } else {
    range.offset(0, 0, 1, count).setValues([list]);
  }
  clearOurNote_(first, SUBNET_NOTE_);
}

/**
 * Lists every address from the selected cell's address to the end of its
 * subnet, in the cells below it. When the cell is empty, it sets up an example
 * subnet and cell note for the user to change.
 */
function IPFILL_UTIL() {
  const range = SpreadsheetApp.getActiveRange();
  const cell = range.getCell(1, 1);
  const A1 = cell.getA1Notation();
  if (range.getNumRows() !== 1 || range.getNumColumns() !== 1) {
    cell.activate();
    note_('IP Fill works from one cell, so only ' + A1 + ' is selected now. If it holds your ' +
      'subnet, choose IP Fill again; if it is empty, IP Fill puts an example there first.', 'IP Fill', 30);
    return;
  }
  const value = String(cell.getDisplayValue()).trim();
  if (value === '') {
    cell.setValue('10.0.0.0/29').setNote(IPFILL_NOTE_);
    note_('An example subnet is now in ' + A1 + '. Change it to your subnet (address/mask, ' +
      'e.g. 192.168.1.0/28), then choose IP Fill again to list its addresses below it.', 'IP Fill', 30);
    return;
  }
  let list;
  try {
    if (!parse_(value).hasMask) throw new Error('it needs a /mask');
    list = IPFILL(value).slice(1);
  } catch (err) {
    note_(A1 + ' holds "' + value + '", but IP Fill needs a subnet with a /mask such as ' +
      '10.1.2.0/28 (' + err.message + '). Change it and choose IP Fill again.', 'IP Fill', 30);
    return;
  }
  if (list.length === 0) return;
  const target = range.offset(1, 0, list.length, 1);
  const used = target.getValues().some(function (r) { return !isBlank_(r[0]); });
  if (used) {
    target.activate();
    note_('IP Fill needs the ' + list.length + ' selected cells below ' + A1 +
      ' to be empty. Clear them and choose IP Fill again on ' + A1 + '; nothing was changed.', 'IP Fill', 30);
    return;
  }
  target.setValues(list);
  clearOurNote_(cell, IPFILL_NOTE_);
}

/**
 * Sorts the selected rows by the IP address or subnet in their first column.
 * Masks are kept; blank cells go to the end.
 */
function IPSORT() {
  const range = SpreadsheetApp.getActiveRange();
  const rows = range.getValues();
  const keyed = [];
  const bad = [];
  rows.forEach(function (row, i) {
    const v = row[0];
    if (isBlank_(v)) {
      keyed.push({ row: row, ip: Infinity, len: 0, i: i });
      return;
    }
    try {
      const p = parse_(v);
      keyed.push({ row: row, ip: p.ip, len: p.len, i: i });
    } catch (err) {
      bad.push(String(v));
    }
  });
  if (keyed.every(function (k) { return k.ip === Infinity; }) && bad.length === 0) {
    note_('Select the rows to sort. The first column of the selection must hold IP addresses or ' +
      'subnets such as 10.0.0.1 or 10.1.0.0/24; whole rows move together.', 'IP Sort', 30);
    return;
  }
  if (bad.length) {
    alert_('IP Sort: these are not valid IP addresses, nothing was changed: ' + bad.slice(0, 10).join(', '));
    return;
  }
  keyed.sort(function (a, b) {
    return a.ip - b.ip || a.len - b.len || a.i - b.i;
  });
  range.setValues(keyed.map(function (k) { return k.row; }));
}

/** Lower-cases the text in the selected cells. Numbers, dates and formulas are left alone. */
function TOLOWER() {
  const range = SpreadsheetApp.getActiveRange();
  const values = range.getValues();
  const formulas = range.getFormulas();
  const hasFormulas = formulas.some(function (r) { return r.some(function (f) { return f !== ''; }); });
  const edits = [];
  for (let r = 0; r < values.length; r++) {
    for (let c = 0; c < values[r].length; c++) {
      const v = values[r][c];
      if (formulas[r][c] === '' && typeof v === 'string' && v !== v.toLowerCase()) {
        values[r][c] = v.toLowerCase();
        edits.push([r, c]);
      }
    }
  }
  if (edits.length === 0) {
    SpreadsheetApp.getActive().toast('Nothing to change.');
  } else if (!hasFormulas) {
    range.setValues(values); // one write; nothing to protect
  } else {
    edits.forEach(function (e) {
      range.getCell(e[0] + 1, e[1] + 1).setValue(values[e[0]][e[1]]);
    });
  }
}

/** Replaces formulas in the selection with their current values. */
function REMOVE_FORMULAS() {
  const range = SpreadsheetApp.getActiveRange();
  range.copyTo(range, { contentsOnly: true });
}

/**
 * Adds a sheet that demonstrates every function and menu tool, with
 * instructions in the sheet itself.
 */
function INSERT_EXAMPLES() {
  const ss = SpreadsheetApp.getActive();
  let name = 'ip-functions examples';
  for (let n = 2; ss.getSheetByName(name); n++) name = 'ip-functions examples ' + n;
  const sh = ss.insertSheet(name);
  const W = 7;
  const rows = [];
  const bold = [];
  const add = function (cells, isBold) {
    const row = cells.slice();
    while (row.length < W) row.push('');
    rows.push(row);
    if (isBold) bold.push(rows.length);
    return rows.length;
  };
  const show = function (f) { return "'" + f; }; // formula shown as text

  add(['ip-functions examples'], true);
  add(['Type your own subnets in column A (address/mask, e.g. 192.168.1.0/24). Columns B to G update automatically.']);
  add([]);
  add(['Subnet', 'Network', 'Broadcast', 'Mask', 'Usable hosts', 'Next subnet', 'Inside 10.0.0.0/8?'], true);
  ['10.1.2.0/24', '192.168.10.77/26', '172.16.0.0/22', '10.200.0.1/30'].forEach(function (s) {
    const r = rows.length + 1;
    add([s, '=IPNETWORK(A' + r + ')', '=IPBROADCAST(A' + r + ')', '=IPMASK(A' + r + ')',
      '=IPHOSTS(A' + r + ')', '=IPNEXTNET(A' + r + ')', '=IPISIN(A' + r + ',"10.0.0.0/8")']);
  });
  add([]);
  add(['More functions', 'Result', 'Formula used'], true);
  [
    ['Add to an address', '=IPADD("10.1.2.250",10)'],
    ['One octet', '=IPOCTET("10.1.2.3",3)'],
    ['Mask length', '=IPMASKLEN("10.1.2.0/27")'],
    ['Wildcard mask', '=IPMASKWILD("10.1.2.0/27")'],
    ['Address without mask', '=IPADDR("10.1.2.3/24")'],
    ['Is it valid?', '=IPVALID("10.1.2.300")'],
    ['To a number', '=IPDD2DEC("10.1.2.3")'],
    ['From a number', '=IPDEC2DD(167838211)'],
    ['To hex', '=IPDD2HEX("10.1.2.3")'],
    ['To binary', '=IPDD2BIN("10.1.2.3")'],
    ['From binary', '=IPBIN2DD("00001010000000010000001000000011")'],
    ['List a subnet (spills down)', '=IPFILL("10.9.9.0/30")']
  ].forEach(function (x) { add([x[0], x[1], show(x[1])]); });
  add([]);
  add([]);
  add([]);
  add([]);
  const t = add(['Menu tools: try each one on the cells below'], true);
  const d = t + 5; // first demo row
  add(['1. Subnet Fill: select A' + d + ':A' + (d + 7) + ', then choose ' + MENU_ + 'Subnet Fill.']);
  add(['2. IP Fill: select C' + d + ', then choose ' + MENU_ + 'IP Fill (list addresses below).']);
  add(['3. IP Sort: select E' + d + ':E' + (d + 5) + ', then choose ' + MENU_ + 'IP Sort.']);
  add(['Subnet Fill', '', 'IP Fill', '', 'IP Sort'], true);
  const sortMe = ['10.0.0.20', '192.168.1.1', '10.0.0.3', '172.16.5.4', '10.0.0.100', '10.0.0.9'];
  sortMe.forEach(function (ip, i) {
    add([i === 0 ? '10.50.0.0/24' : '', '', i === 0 ? '10.60.0.0/29' : '', '', ip]);
  });
  add([]);
  add([]);
  add(['Help: ' + HELP_URL]);
  // The IPFILL example spills 4 rows down column B, so the spare rows above stay empty.

  sh.getRange(1, 1, rows.length, W).setValues(rows);
  bold.forEach(function (r) { sh.getRange(r, 1, 1, W).setFontWeight('bold'); });
  sh.getRange(1, 1).setFontSize(14);
  sh.getRange(t + 4, 1, 1, W).setBackground('#e0f2f1');
  sh.getRange(4, 1, 1, W).setBackground('#e0f2f1');
  sh.setColumnWidth(1, 200);
  sh.setColumnWidths(2, W - 1, 140);
  sh.activate();
  sh.getRange('A5').activate();
  note_('Added the sheet "' + name + '". Change the subnets in column A, or follow the steps ' +
    'under "Menu tools" to try Subnet Fill, IP Fill and IP Sort.', 'ip-functions', 20);
}
