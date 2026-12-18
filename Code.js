// ═══════════════════════════════════════════════════════════════════════════
//  SCOT SHEET — Google Apps Script Backend  |  Code.gs
//
// Use the existing SCOT deployment and staff roles. Tally data is read-only.

const SPREADSHEET_URL = 'https://docs.google.com/spreadsheets/d/1X9OjpZWjI9Yo2Jy83Hd10Yh_HT_Xlm4RvTmTfmQBByQ/edit';
const LOGO_URL        = '';   // Optional: direct URL to your logo image

// ─── ENTRY POINT ────────────────────────────────────────────────────────────
// ?sso=<token> is handed over by the Central Hub. Apps Script serves the page
// inside a sandboxed iframe, so the browser cannot see the query string:
// we inject the token into the HTML here instead.
function doGet(e) {
  const sso = (e && e.parameter && e.parameter.sso) ? String(e.parameter.sso) : '';
  const out = HtmlService.createHtmlOutputFromFile('Index');
  const safe = JSON.stringify(sso).replace(/</g, '\\u003c');
  out.setContent(out.getContent().replace('__SSO_TOKEN__', () => safe));
  return out
    .setTitle('SCOT Sheet')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ─── INTERNAL HELPERS ───────────────────────────────────────────────────────
function _getSpreadsheet() {
  if (SPREADSHEET_URL !== 'PASTE_YOUR_GOOGLE_SHEET_URL_HERE') {
    return SpreadsheetApp.openByUrl(SPREADSHEET_URL);
  }
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) return active;
  throw new Error('Set SPREADSHEET_URL in Code.gs and redeploy.');
}

function _sheetToRows(ss, sheetName) {
  const sh = ss.getSheetByName(sheetName);
  if (!sh || sh.getLastRow() < 1) return [];
  const tz = Session.getScriptTimeZone();
  return sh.getDataRange().getValues().map(row =>
    row.map(v => {
      if (v instanceof Date) return Utilities.formatDate(v, tz, 'dd/MM/yyyy');
      return (v !== null && v !== undefined) ? v.toString().trim() : '';
    })
  );
}

function _normaliseKey(s) {
  return (s || '').toString().trim().toUpperCase()
    .replace(/[\s\-\/\.]+/g, '_').replace(/[^A-Z0-9_]/g, '');
}

// ─── ROLE SYSTEM ─────────────────────────────────────────────────────────────
//
//  Single sheet: USER_ROLES
//  Columns: EMAIL | NAME | ROLE | CAN_VIEW_MAIN | CAN_VIEW_CALLING |
//                                 CAN_EDIT_CLIENTS | CAN_LOG_CALLS |
//                                 CAN_APPLY_DATE_FILTER
//
//  Each user gets their own row with their individual YES/NO permissions.
//  To add a user: add a new row with their Google account email.
//  Unknown users (not in the sheet) default to the most restricted access.
// ─────────────────────────────────────────────────────────────────────────────

const _DEFAULT_PERMISSIONS = {
  canViewMain:        false,
  canViewCalling:     false,
  canEditClients:     false,
  canLogCalls:        false,
  canApplyDateFilter: false,
};

function _yesNo(v) {
  return (v || '').toString().trim().toUpperCase() === 'YES';
}

function _getUserPermissions() {
  try {
    const ss    = _getSpreadsheet();
    const email = Session.getActiveUser().getEmail().toLowerCase().trim();

    const sh = ss.getSheetByName('USER_ROLES');
    if (!sh || sh.getLastRow() < 2) {
      return { role: 'STAFF', email, name: '', ..._DEFAULT_PERMISSIONS };
    }

    const data     = sh.getDataRange().getValues();
    const hdr      = data[0].map(_normaliseKey);
    const emailCol = hdr.indexOf('EMAIL');
    const nameCol  = hdr.indexOf('NAME');
    const roleCol  = hdr.indexOf('ROLE');

    if (emailCol === -1) {
      return { role: 'STAFF', email, name: '', ..._DEFAULT_PERMISSIONS };
    }

    // Find this user's row
    for (let i = 1; i < data.length; i++) {
      const rowEmail = (data[i][emailCol] || '').toString().toLowerCase().trim();
      if (!email || rowEmail !== email) continue;

      const role = roleCol >= 0 ? (data[i][roleCol] || 'STAFF').toString().trim().toUpperCase() : 'STAFF';
      const name = nameCol >= 0 ? (data[i][nameCol] || '').toString().trim() : '';

      return {
        role, email, name,
        canViewMain:        _yesNo(data[i][hdr.indexOf('CAN_VIEW_MAIN')]),
        canViewCalling:     _yesNo(data[i][hdr.indexOf('CAN_VIEW_CALLING')]),
        canEditClients:     _yesNo(data[i][hdr.indexOf('CAN_EDIT_CLIENTS')]),
        canLogCalls:        _yesNo(data[i][hdr.indexOf('CAN_LOG_CALLS')]),
        canApplyDateFilter: _yesNo(data[i][hdr.indexOf('CAN_APPLY_DATE_FILTER')]),
      };
    }

    // Email not found in sheet → restricted default
    return { role: 'STAFF', email, name: '', ..._DEFAULT_PERMISSIONS };
  } catch (e) {
    return { role: 'STAFF', email: '', name: '', ..._DEFAULT_PERMISSIONS };
  }
}


// ═══════════════════════════════════════════════════════════════════════════
//  CENTRAL HUB AUTH  (SSO + standalone login)
//  Reads the Hub's AUTH_* sheets (read, plus marking SSO tokens as used).
//  Identity ALWAYS comes from the server-side session, never from the client.
// ═══════════════════════════════════════════════════════════════════════════
const AUTH_SS_ID     = '1i6HBTqGBdfNYPJUTQdYXxwOYnpq-9rNzzTR-bSHo2Kk'; // Hub spreadsheet
const SCOT_SYSTEM_ID = 'SCOT';          // SYSTEM_ID of this app in the Hub's AUTH_SYSTEMS
const SESSION_SECS   = 21600;           // 6 h (CacheService maximum)
const SSO_MAX_AGE_MS = 60000;           // token must be used within 60 s

// ── WHAT EACH HUB ROLE CAN DO IN THIS APP ───────────────────────────────────
// Key = ROLE_CODE in the Hub's AUTH_ROLES sheet (for SYSTEM_ID = SCOT).
// Change the true/false values here to change what a role sees.
const SCOT_ROLE_PERMS = {
  ADMIN:   { canViewMain:true,  canViewCalling:true,  canEditClients:true,  canLogCalls:true,  canApplyDateFilter:true  }, // everything
  MANAGER: { canViewMain:true,  canViewCalling:true,  canEditClients:false, canLogCalls:true,  canApplyDateFilter:true  },
  CALLER:  { canViewMain:false, canViewCalling:true,  canEditClients:false, canLogCalls:true,  canApplyDateFilter:false }, // calling dashboard only
  VIEWER:  { canViewMain:true,  canViewCalling:true,  canEditClients:false, canLogCalls:false, canApplyDateFilter:false }, // read-only
};

function _s(v)  { return String(v == null ? '' : v).trim(); }
function _lc(v) { return _s(v).toLowerCase(); }
function _isTrue(v) { if (v === true) return true; const t = _lc(v); return t === 'true' || t === 'yes' || t === '1' || t === 'y'; }

function _authRows(name) {
  const sh = SpreadsheetApp.openById(AUTH_SS_ID).getSheetByName(name);
  if (!sh || sh.getLastRow() < 2) return [];
  const d = sh.getDataRange().getValues();
  const h = d.shift().map(_s);
  return d.filter(r => r.some(c => c !== '' && c != null))
          .map(r => { const o = {}; h.forEach((k, i) => o[k] = r[i]); return o; });
}

function _activeNow(from, to) {
  const now = new Date();
  if (from instanceof Date && now < from) return false;
  if (to instanceof Date) { const t = new Date(to); t.setHours(23,59,59,999); if (now > t) return false; }
  return true;
}

// Resolve hub user + their role for this system -> {ok, error, user, roleCode, roleName, perms}
function _resolveScotUser(email, user) {
  user = user || _authRows('AUTH_USERS').find(u => _lc(u['EMAIL']) === email);
  if (!user) return { ok:false, error:'Your email is not registered in the Hub.' };
  if (_lc(user['STATUS']) !== 'active') return { ok:false, error:'Your account is ' + (_s(user['STATUS']) || 'inactive') + '.' };

  const isSuper = _isTrue(user['IS_SUPER_ADMIN']);
  let roleCode = '', roleName = '';

  const acc = _authRows('AUTH_USER_ACCESS').find(r =>
    _lc(r['EMAIL']) === email && _s(r['SYSTEM_ID']) === SCOT_SYSTEM_ID &&
    _lc(r['STATUS']) === 'active' && _activeNow(r['VALID_FROM'], r['VALID_TO']));
  if (acc) {
    const role = _authRows('AUTH_ROLES').find(r => _s(r['ROLE_ID']) === _s(acc['ROLE_ID']) && _lc(r['STATUS']) !== 'inactive');
    if (role) {
      roleCode = _s(role['ROLE_CODE']).toUpperCase();
      roleName = _s(role['ROLE_NAME']) || roleCode;
      if (_isTrue(role['IS_SYSTEM_ADMIN'])) roleCode = 'ADMIN';
    }
  }
  if (!roleCode && isSuper) { roleCode = 'ADMIN'; roleName = 'Super Admin'; }
  if (isSuper) { roleCode = 'ADMIN'; if (!roleName) roleName = 'Super Admin'; }
  if (!roleCode) return { ok:false, error:'You do not have access to SCOT Sheet.' };

  const perms = SCOT_ROLE_PERMS[roleCode];
  if (!perms) return { ok:false, error:'Role "' + roleCode + '" is not configured for SCOT Sheet.' };
  return { ok:true, user, roleCode, roleName, perms: Object.assign({}, perms) };
}

function _newSession(email, r, source) {
  const key = Utilities.getUuid() + Utilities.getUuid().replace(/-/g, '');
  const name = _s(r.user['FULL_NAME']) || email;
  const rec = { email, name, role: r.roleCode, roleName: r.roleName, perms: r.perms, source };
  CacheService.getScriptCache().put('scot_sess_' + key, JSON.stringify(rec), SESSION_SECS);
  return { success:true, session: Object.assign({ key }, rec) };
}

/** Returns the caller's permissions from the server-side session or throws SESSION_EXPIRED. */
function _perms(key) {
  const raw = key ? CacheService.getScriptCache().get('scot_sess_' + String(key)) : null;
  if (!raw) throw new Error('SESSION_EXPIRED');
  const rec = JSON.parse(raw);
  return Object.assign({ role: rec.role, email: rec.email, name: rec.name }, rec.perms);
}

/** Hub SSO: single-use, <=60 s token from AUTH_SSO_TOKENS. */
function consumeSSOToken(arg) {
  const lock = LockService.getScriptLock();
  try {
    const token = _s(arg && arg.token);
    if (!token) return { success:false, error:'Missing sign-in token.' };
    lock.waitLock(10000);
    const sh = SpreadsheetApp.openById(AUTH_SS_ID).getSheetByName('AUTH_SSO_TOKENS');
    if (!sh || sh.getLastRow() < 2) return { success:false, error:'Sign-in token not found.' };
    const d = sh.getDataRange().getValues();
    const h = d[0].map(_s);
    const c = n => h.indexOf(n);
    let row = -1;
    for (let i = 1; i < d.length; i++) if (_s(d[i][c('TOKEN')]) === token) { row = i; break; }
    if (row < 0) return { success:false, error:'Sign-in token is invalid.' };
    const rec = d[row];
    if (_isTrue(rec[c('USED')])) return { success:false, error:'Sign-in token was already used.' };
    sh.getRange(row + 1, c('USED') + 1).setValue(true);      // single use, burn it first
    SpreadsheetApp.flush();
    const exp = rec[c('EXPIRES_AT')], created = rec[c('CREATED_AT')];
    if (!(exp instanceof Date) || exp.getTime() < Date.now()) return { success:false, error:'Sign-in token has expired. Open the app from the Hub again.' };
    if (created instanceof Date && exp.getTime() - created.getTime() > SSO_MAX_AGE_MS + 1000) return { success:false, error:'Sign-in token is invalid.' };
    if (_s(rec[c('SYSTEM_ID')]) !== SCOT_SYSTEM_ID) return { success:false, error:'Sign-in token was issued for a different system.' };
    const email = _lc(rec[c('EMAIL')]);
    const r = _resolveScotUser(email);
    if (!r.ok) return { success:false, error:r.error };
    return _newSession(email, r, 'hub');
  } catch (e) {
    return { success:false, error:'Hub sign-in failed: ' + e.message };
  } finally { try { lock.releaseLock(); } catch (x) {} }
}

/** Standalone login against the Hub's AUTH_USERS (EMAIL + PASSWORD). */
function loginWithPassword(arg) {
  try {
    const email = _lc(arg && arg.email), pw = _s(arg && arg.password);
    if (!email || !pw) return { success:false, error:'Enter your email and password.' };
    const cache = CacheService.getScriptCache(), fk = 'scot_fail_' + email;
    if (Number(cache.get(fk) || 0) >= 5) return { success:false, error:'Too many attempts. Try again in 15 minutes.' };
    const user = _authRows('AUTH_USERS').find(u => _lc(u['EMAIL']) === email);
    if (!user || _s(user['PASSWORD']) === '' || _s(user['PASSWORD']) !== pw) {
      cache.put(fk, String(Number(cache.get(fk) || 0) + 1), 900);
      return { success:false, error:'Incorrect email or password.' };
    }
    cache.remove(fk);
    const r = _resolveScotUser(email, user);
    if (!r.ok) return { success:false, error:r.error };
    return _newSession(email, r, 'standalone');
  } catch (e) { return { success:false, error:e.message }; }
}

function endSession(key) {
  try { if (key) CacheService.getScriptCache().remove('scot_sess_' + String(key)); } catch (e) {}
  return { success:true };
}

// ─── READ DATA (now includes permissions + historical orders) ─────────────────
function getAllData(sessionKey) {
 try {
  const perms = _perms(sessionKey);
  if (!perms.canViewMain && !perms.canViewCalling) throw Error('Dashboard access required.');
  const tally = SpreadsheetApp.openById('1VXdArjWW0vmalRnWLPvy-C9yqbYHUv0lylBGx2gG2c8');
  const customers = readPilotRows_(tally,'Customers',['Customer Name (#10)','Customer Number (#11)','Contact Person','Payment Terms / Credit Period (#18)','Notes']);
  const orders = readPilotRows_(tally,'Sales Orders',['Customer Name (#10)','SKU (#2)','Product Name (#1)','Order Date','SO Number (#26)','SO Pending (#7)','Status']);
  const sales = readPilotRows_(tally,'Sales',['Customer Name (#10)','SKU (#2)','Product Name (#1)','Invoice Date (#24) / Date Out (#17)','Invoice Number (#23)','SO Number (#26)','Qty','UOM (#3)','Outward Price (#15)','Invoice Amount (#25)','Transportation Terms (#20)']);

  const today = Utilities.formatDate(new Date(),'Asia/Kolkata','yyyy-MM-dd');
  const cards = buildPilot_(customers,orders,sales,[],today);
  const known = new Set(customers.map(r=>cleanKey_(r[0])));
  for(const c of cards) if(!known.has(cleanKey_(c.name))) customers.push([c.name,c.phone,c.contact,'','']);
  const bills = new Map(), transports = new Map();
  for(const row of sales){
    const [name,,,date,invoice] = row;
    if(!name || !invoice || !date) continue;
    bills.set(JSON.stringify([cleanKey_(name),date,invoice]),[date,name,row[9]]);
    if(row[10]) transports.set(cleanKey_(name),row[10]);
  }
  return {success:true,perms:{...perms,canEditClients:false},cards,
    clients:[['PARTY NAME','CONTACT NUMBER','CONTACT PERSON','PAYMENT TERMS','REMARKS','TRANSPORTATION TERMS'],...customers.map(r=>[...r,transports.get(cleanKey_(r[0]))||''])],
    historical:[['DATE','CUSTOMER_NAME','INVOICE_VALUE'],...bills.values()],orders:[],items:[]};
 } catch(e){return {success:false,error:e.message};}
}
function getCallLogs(sessionKey) {
  try {
    const p = _perms(sessionKey); if (!p.canViewCalling && !p.canViewMain) throw Error("Dashboard access required.");
    const ss = _getSpreadsheet();
    const sh = ss.getSheetByName('CALL_LOG');
    if (!sh || sh.getLastRow() <= 1) return { success: true, logs: [] };
    const logs = sh.getDataRange().getValues().slice(1)
      .map(r => ({
        id:            (r[0] || '').toString(),
        timestamp:     (r[1] || '').toString(),
        companyName:   (r[2] || '').toString(),
        contactPerson: (r[3] || '').toString(),
        mobileNo:      (r[4] || '').toString(),
        outcome:       (r[5] || '').toString(),
        followUpDate:  r[6] ? r[6].toString() : null,
        otherNote:     r[7] ? r[7].toString() : null,
        remarks:       (r[8] || '').toString()
      }))
      .filter(l => l.companyName && l.outcome)
      .reverse();
    return { success: true, logs };
  } catch (e) { return { success: false, error: e.message }; }
}

// ─── WRITE: CALL LOG (permission checked server-side) ────────────────────────
function saveCallLog(entry, sessionKey) {
  try {
    const perms = _perms(sessionKey);
    if (!perms.canLogCalls) {
      return { success: false, error: 'You do not have permission to log calls.' };
    }
    const ss = _getSpreadsheet();
    let sh = ss.getSheetByName('CALL_LOG');
    if (!sh) {
      sh = ss.insertSheet('CALL_LOG');
      const hdr = ['ID','Timestamp','Company Name','Contact Person','Mobile No.',
                   'Outcome','Follow-Up Date','Other Note','Remarks'];
      sh.appendRow(hdr);
      sh.getRange(1,1,1,hdr.length).setFontWeight('bold')
        .setBackground('#0d1627').setFontColor('#c9a84c');
      sh.setFrozenRows(1);
    }
    sh.appendRow([
      entry.id            || Utilities.getUuid(),
      entry.timestamp     || new Date().toISOString(),
      entry.companyName   || '',
      entry.contactPerson || '',
      entry.mobileNo      || '',
      entry.outcome       || '',
      entry.followUpDate  || '',
      entry.otherNote     || '',
      entry.remarks       || ''
    ]);
    return { success: true };
  } catch (e) { return { success: false, error: e.message }; }
}

// ─── WRITE: EDIT CLIENT ROW (permission checked server-side) ─────────────────
function setupRoleSheets() {
  const ss = _getSpreadsheet();

  let sh = ss.getSheetByName('USER_ROLES');
  if (sh) {
    Logger.log('ℹ USER_ROLES already exists — skipped. Edit it directly in the sheet.');
    return;
  }

  sh = ss.insertSheet('USER_ROLES');

  // ── HEADERS ──
  const headers = [
    'EMAIL',
    'NAME',
    'ROLE',
    'CAN_VIEW_MAIN',
    'CAN_VIEW_CALLING',
    'CAN_EDIT_CLIENTS',
    'CAN_LOG_CALLS',
    'CAN_APPLY_DATE_FILTER',
  ];
  sh.appendRow(headers);

  // Style header row
  const hdrRange = sh.getRange(1, 1, 1, headers.length);
  hdrRange.setFontWeight('bold')
          .setBackground('#1a237e')
          .setFontColor('#ffffff')
          .setFontSize(11)
          .setHorizontalAlignment('center');

  // Add hover notes on each permission column
  sh.getRange(1,4).setNote('YES = can see the Main Dashboard (client list, order data, calling dates)');
  sh.getRange(1,5).setNote('YES = can see the Calling Dashboard');
  sh.getRange(1,6).setNote('YES = can use the Edit button to modify client details');
  sh.getRange(1,7).setNote('YES = can log call outcomes via the Log Call button');
  sh.getRange(1,8).setNote('YES = can change the date filter on the Main Dashboard');

  // ── DEFAULT ROWS ──
  const owner = Session.getEffectiveUser().getEmail();

  //                   EMAIL                        NAME               ROLE      MAIN  CALL  EDIT  LOG   DATE
  sh.appendRow([owner,                         'Owner / Admin',   'ADMIN',   'YES','YES','YES','YES','YES']);
  sh.appendRow(['manager@yourdomain.com',  'Sales Manager',   'MANAGER', 'YES','YES','NO', 'YES','YES']);
  sh.appendRow(['staff1@yourdomain.com',   'Sales Staff 1',   'STAFF',   'NO', 'YES','NO', 'YES','NO' ]);
  sh.appendRow(['staff2@yourdomain.com',   'Sales Staff 2',   'STAFF',   'NO', 'YES','NO', 'YES','NO' ]);

  // ── ROW COLOURS ──
  sh.getRange(2, 1, 1, headers.length).setBackground('#e8f5e9'); // ADMIN   — green
  sh.getRange(3, 1, 1, headers.length).setBackground('#e3f2fd'); // MANAGER — blue
  sh.getRange(4, 1, 1, headers.length).setBackground('#fff9c4'); // STAFF 1 — yellow
  sh.getRange(5, 1, 1, headers.length).setBackground('#fff9c4'); // STAFF 2 — yellow

  // ── DROPDOWNS ──
  const roleRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['ADMIN','MANAGER','STAFF'], true).build();
  sh.getRange(2, 3, 100, 1).setDataValidation(roleRule);          // ROLE column

  const ynRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['YES','NO'], true).build();
  sh.getRange(2, 4, 100, 5).setDataValidation(ynRule);            // all 5 permission columns

  // ── COLUMN WIDTHS ──
  sh.setColumnWidth(1, 250); // EMAIL
  sh.setColumnWidth(2, 180); // NAME
  sh.setColumnWidth(3, 110); // ROLE
  sh.setColumnWidths(4, 5, 155); // permission columns

  sh.setFrozenRows(1);

  Logger.log('✅ USER_ROLES sheet created with ' + (sh.getLastRow()-1) + ' example users.');
  Logger.log('👉 Replace the placeholder emails with your actual staff Google account emails.');
}
const DAY_MS = 86400000;
const cleanKey_ = x => String(x || '').trim().toLowerCase();
const isoDay_ = d => new Date(d * DAY_MS).toISOString().slice(0,10);
const day_ = iso => Date.parse(iso + 'T00:00:00Z') / DAY_MS;

function readPilotRows_(book, name, fields) {
  const rows = book.getSheetByName(name).getDataRange().getValues();
  const headers = rows.shift().map(String);
  const indexes = fields.map(f=>headers.indexOf(f));
  if (indexes.includes(-1)) throw Error(name + ' is missing column ' + fields[indexes.indexOf(-1)]);
  const zone = book.getSpreadsheetTimeZone();
  return rows.map(row=>indexes.map(i=>row[i] instanceof Date ? Utilities.formatDate(row[i],zone,'yyyy-MM-dd') : String(row[i]).trim()));
}
function buildPilot_(customers,orders,sales,events,today) {
  const parties = new Map(), items = new Map();
  customers.forEach(([name,phone,contact])=>parties.set(cleanKey_(name),{name,phone,contact}));
  function itemFor(name,sku,product) {
    const key = JSON.stringify([cleanKey_(name),cleanKey_(sku || product)]);
    if (!items.has(key)) items.set(key,{key,name,product:product||sku,orderDates:new Map(),invoices:new Map(),purchases:new Map(),pending:false});
    return items.get(key);
  }
  const validDate = d => /^\d{4}-\d{2}-\d{2}$/.test(d) && Number.isFinite(day_(d)) && d<=today;
  const orderKey = (ref,date) => date.slice(0,4)-(Number(date.slice(5,7))<4?1:0)+'/'+cleanKey_(ref);
  for (const [name,sku,product,date,ref,pending,status] of orders) {
    if (!name || !(sku||product) || !ref || !validDate(date) || /cancel/i.test(status)) continue;
    const item = itemFor(name,sku,product);
    item.orderDates.set(orderKey(ref,date),date);
    if (Number(pending.replace(/,/g,''))>0 && !/completed|closed/i.test(status)) item.pending=true;
  }
  for (const [name,sku,product,date,invoice,so,qty,unit,rate] of sales) {
    if (!name || !(sku||product) || !invoice || !validDate(date) || Number(qty.replace(/,/g,''))<=0) continue;
    const item = itemFor(name,sku,product);
    const ref = so && so!=='0' && so!=='-' ? orderKey(so,date) : '';
    const previousFY = ref && (Number(ref.split('/')[0])-1)+ref.slice(ref.indexOf('/'));
    const linked = ref && (item.orderDates.has(ref) || (item.orderDates.has(previousFY) && !item.orderDates.has(ref)));
    const id = ref || JSON.stringify([date,invoice]);
    if (!linked && (!item.invoices.has(id) || date<item.invoices.get(id))) item.invoices.set(id,date);
    const billKey = JSON.stringify([date,invoice]);
    if (!item.purchases.has(billKey)) item.purchases.set(billKey,{date,invoice,lines:[]});
    item.purchases.get(billKey).lines.push({qty,unit,rate});
  }
  const latest = new Map();
  events.forEach(e=>latest.set(e[1],e));
  const cards = new Map();
  for (const item of items.values()) {
    const dates = [...new Set([...item.orderDates.values(),...item.invoices.values()])].sort();
    const last = dates[dates.length-1];
    const gaps = dates.slice(1).map((d,i)=>day_(d)-day_(dates[i])).sort((a,b)=>a-b);
    const mid = Math.floor(gaps.length/2);
    const cycle = gaps.length ? Math.round((gaps[mid]+gaps[Math.floor((gaps.length-1)/2)])/2) : null;
    const expected = cycle ? isoDay_(day_(last)+cycle) : '';
    const token = JSON.stringify([item.key,last]);
    const ev = latest.get(token);
    const due = ev ? (ev[2]==='FOLLOW_UP'?ev[3]:'') : expected && isoDay_(day_(expected)-2);
    const key = cleanKey_(item.name);
    if (!cards.has(key)) cards.set(key,{...(parties.get(key)||{name:item.name,phone:'',contact:''}),items:[]});
    cards.get(key).items.push({token,product:item.product,expected,due:item.pending?'':due,pending:item.pending,
      status:item.pending?'Pending order':ev?.[2]==='SENT'?'Messaged':ev?.[2]==='FOLLOW_UP'?'Requested follow-up':!cycle?'One purchase':gaps.length===1?'Tentative estimate':'Estimated',
      history:[...item.purchases.values()].sort((a,b)=>b.date.localeCompare(a.date)||b.invoice.localeCompare(a.invoice)).slice(0,3)});
  }
  return [...cards.values()];
}
