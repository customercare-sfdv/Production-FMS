// ═══════════════════════════════════════════════════════════════════
//  PFMS — Production Flow Management System  ·  Code.gs
//  Sadbhavna Fashion + Daduvaani Fashion
//
//  Two files in this Apps Script project:
//    1. Code.gs   ← this file
//    2. Index.html
//
//  ── First-time setup ──────────────────────────────────────────────
//    1. Create a new Google Sheet and open the bound Apps Script editor
//    2. Paste this file as Code.gs and Index.html as Index
//    3. Run setup() once from the editor — it will:
//         · create the 5 working sheets with headers
//         · generate an HMAC secret in Script Properties
//         · create the first manager (username: admin) and log the
//           temporary 6-digit PIN to the editor's execution log
//    4. Deploy → New deployment → Web app → Execute as: Me, Access: Anyone
//    5. Open the web app, log in as admin / <temp PIN>, change PIN on
//       first login, then add the 6–8 doers from the Users screen
// ═══════════════════════════════════════════════════════════════════

var SHEET = {
  TEMPLATES:       'TEMPLATES',
  TEMPLATE_STAGES: 'TEMPLATE_STAGES',
  QUALS:           'QUALS',
  QUAL_STAGES:     'QUAL_STAGES',
  DOERS:           'DOERS'
};

var HEADERS = {
  TEMPLATES:       ['template_id','template_name','concept','is_active'],
  TEMPLATE_STAGES: ['template_id','sequence_number','stage_name','default_tat_days'],
  QUALS:           ['qual_id','firm','template_id','total_pcs','promised_completion_date',
                    'status','hold_started_at','total_hold_seconds','hold_reason',
                    'created_at','completed_at','created_by'],
  QUAL_STAGES:     ['qual_stage_id','qual_id','sequence_number','stage_name','doer',
                    'tat_days','accepted_pcs','gr_pcs','gr_pending','lost_pcs','loss_reason',
                    'status','started_at','completed_at','hold_seconds_at_start'],
  DOERS:           ['doer_id','name','username','pin_hash','pin_salt','role','is_active',
                    'must_change_pin','created_at','last_login']
};

var SESSION_TTL_MS = 30 * 24 * 60 * 60 * 1000;   // 30 days
var SECRET_PROP    = 'PFMS_HMAC_SECRET';

// ═══════════════════════════════════════════════════════════════════
//  WEB APP ENTRY
// ═══════════════════════════════════════════════════════════════════
function doGet() {
  return HtmlService
    .createHtmlOutputFromFile('Index')
    .setTitle('PFMS — Production Flow')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width,initial-scale=1');
}

// ═══════════════════════════════════════════════════════════════════
//  SETUP — run once from the editor
// ═══════════════════════════════════════════════════════════════════
function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('Bind this script to a Google Sheet first (Extensions → Apps Script from a Sheet).');

  Object.keys(SHEET).forEach(function (k) {
    var name = SHEET[k];
    var sh = ss.getSheetByName(name) || ss.insertSheet(name);
    var hdr = HEADERS[k];
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, hdr.length).setValues([hdr]).setFontWeight('bold');
      sh.setFrozenRows(1);
    }
  });

  // Drop the auto-created "Sheet1" if it's still empty
  var sh1 = ss.getSheetByName('Sheet1');
  if (sh1 && sh1.getLastRow() <= 1 && sh1.getLastColumn() <= 1 && ss.getSheets().length > 1) {
    ss.deleteSheet(sh1);
  }

  // HMAC secret
  var props = PropertiesService.getScriptProperties();
  if (!props.getProperty(SECRET_PROP)) {
    props.setProperty(SECRET_PROP, Utilities.getUuid() + ':' + Utilities.getUuid());
  }

  // Seed first manager (admin) if DOERS is empty
  var doers = _sh(SHEET.DOERS);
  if (doers.getLastRow() < 2) {
    var tempPin = _generateTempPin();
    var salt    = _genSalt();
    _appendRow(SHEET.DOERS, {
      doer_id:         'D-' + Utilities.getUuid().slice(0, 8),
      name:            'Administrator',
      username:        'admin',
      pin_hash:        _hashPin(tempPin, salt),
      pin_salt:        salt,
      role:            'MANAGER',
      is_active:       true,
      must_change_pin: true,
      created_at:      _nowIso(),
      last_login:      ''
    });
    Logger.log('────────────────────────────────────────────');
    Logger.log(' PFMS setup complete.');
    Logger.log(' First manager → username: admin');
    Logger.log(' Temporary PIN: ' + tempPin);
    Logger.log(' Change this PIN on first login.');
    Logger.log('────────────────────────────────────────────');
  } else {
    Logger.log('PFMS setup complete. DOERS sheet already populated — no admin user created.');
  }
  return 'setup ok';
}

// ═══════════════════════════════════════════════════════════════════
//  LOW-LEVEL SHEET HELPERS
// ═══════════════════════════════════════════════════════════════════
function _ss() { return SpreadsheetApp.getActiveSpreadsheet(); }

function _sh(name) {
  var s = _ss().getSheetByName(name);
  if (!s) throw new Error('Sheet "' + name + '" missing — run setup() once from the editor.');
  return s;
}

// Read whole sheet as array of objects keyed by header.
function _readAll(name) {
  var sh = _sh(name);
  var last = sh.getLastRow();
  if (last < 2) return [];
  var hdr = HEADERS[_invName(name)];
  var values = sh.getRange(2, 1, last - 1, hdr.length).getValues();
  return values.map(function (r) {
    var o = {};
    for (var i = 0; i < hdr.length; i++) o[hdr[i]] = r[i];
    return o;
  });
}

function _invName(sheetName) {
  for (var k in SHEET) if (SHEET[k] === sheetName) return k;
  throw new Error('Unknown sheet name: ' + sheetName);
}

function _appendRow(name, obj) {
  var sh = _sh(name);
  var hdr = HEADERS[_invName(name)];
  var row = hdr.map(function (h) { return obj.hasOwnProperty(h) ? obj[h] : ''; });
  sh.appendRow(row);
}

// Update a single row located by (keyCol, keyVal). Patch is a partial object.
function _updateRow(name, keyCol, keyVal, patch) {
  var sh = _sh(name);
  var hdr = HEADERS[_invName(name)];
  var idx = hdr.indexOf(keyCol);
  if (idx === -1) throw new Error('No column "' + keyCol + '" in ' + name);
  var last = sh.getLastRow();
  if (last < 2) return false;
  var rng = sh.getRange(2, 1, last - 1, hdr.length);
  var values = rng.getValues();
  for (var i = 0; i < values.length; i++) {
    if (String(values[i][idx]) === String(keyVal)) {
      for (var k in patch) {
        var ci = hdr.indexOf(k);
        if (ci !== -1) values[i][ci] = patch[k];
      }
      rng.setValues(values);
      return true;
    }
  }
  return false;
}

function _findOne(name, keyCol, keyVal) {
  var rows = _readAll(name);
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i][keyCol]) === String(keyVal)) return rows[i];
  }
  return null;
}

function _findAll(name, keyCol, keyVal) {
  var rows = _readAll(name);
  var k = String(keyVal);
  return rows.filter(function (r) { return String(r[keyCol]) === k; });
}

// ═══════════════════════════════════════════════════════════════════
//  TIME, ID, AND VALIDATION UTILS
// ═══════════════════════════════════════════════════════════════════
function _now()    { return new Date(); }
function _nowIso() { return _now().toISOString(); }
function _iso(d)   { return d instanceof Date ? d.toISOString() : (d || ''); }
function _parseIso(s) {
  if (!s) return null;
  if (s instanceof Date) return s;
  var d = new Date(s);
  return isNaN(d.getTime()) ? null : d;
}
function _uid(prefix) { return (prefix || '') + Utilities.getUuid().slice(0, 8); }
function _num(v) { var n = parseFloat(v); return isNaN(n) ? 0 : n; }
function _bool(v) { return v === true || v === 'TRUE' || v === 'true' || v === 1 || v === '1'; }
function _str(v) { return v === null || v === undefined ? '' : String(v); }
function _required(v, label) { if (v === null || v === undefined || v === '') throw new Error('Missing: ' + label); return v; }

function _generateTempPin() {
  // 6-digit numeric, not starting with 0
  return String(Math.floor(100000 + Math.random() * 900000));
}

// ═══════════════════════════════════════════════════════════════════
//  AUTH — PIN hashing + HMAC-signed session tokens
// ═══════════════════════════════════════════════════════════════════
function _genSalt() { return Utilities.getUuid().replace(/-/g, '').slice(0, 16); }

function _hashPin(pin, salt) {
  if (!pin && pin !== 0) throw new Error('PIN required');
  var raw = String(salt) + ':' + String(pin);
  // SHA-256 with 5000 light iterations — adequate for v1; PIN is short and second factor is the auth flow itself
  var h = raw;
  for (var i = 0; i < 5000; i++) {
    var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, h);
    h = Utilities.base64Encode(bytes);
  }
  return h;
}

function _secret() {
  var s = PropertiesService.getScriptProperties().getProperty(SECRET_PROP);
  if (!s) throw new Error('App not initialised. Run setup() from the editor.');
  return s;
}

function _signToken(username, issuedAtMs) {
  var payload = username + '|' + issuedAtMs;
  var sig = Utilities.computeHmacSha256Signature(payload, _secret());
  var sigB64 = Utilities.base64EncodeWebSafe(sig);
  return Utilities.base64EncodeWebSafe(payload) + '.' + sigB64;
}

function _verifyToken(token) {
  if (!token) return null;
  var parts = String(token).split('.');
  if (parts.length !== 2) return null;
  var payload;
  try { payload = Utilities.newBlob(Utilities.base64DecodeWebSafe(parts[0])).getDataAsString(); }
  catch (e) { return null; }
  var fields = payload.split('|');
  if (fields.length !== 2) return null;
  var username = fields[0];
  var issuedAt = parseInt(fields[1], 10);
  if (!issuedAt || (Date.now() - issuedAt) > SESSION_TTL_MS) return null;
  var expectedSig = Utilities.base64EncodeWebSafe(
    Utilities.computeHmacSha256Signature(payload, _secret()));
  if (expectedSig !== parts[1]) return null;
  var user = _findOne(SHEET.DOERS, 'username', username);
  if (!user || !_bool(user.is_active)) return null;
  return user;
}

function _requireUser(token) {
  var u = _verifyToken(token);
  if (!u) throw new Error('Session expired. Please log in again.');
  return u;
}

function _requireManager(token) {
  var u = _requireUser(token);
  if (String(u.role).toUpperCase() !== 'MANAGER') throw new Error('Manager access required.');
  return u;
}

// ═══════════════════════════════════════════════════════════════════
//  PUBLIC API — AUTH
// ═══════════════════════════════════════════════════════════════════
function login(username, pin) {
  username = String(username || '').trim().toLowerCase();
  if (!username || !pin) throw new Error('Username and PIN are required.');
  var u = _findOne(SHEET.DOERS, 'username', username);
  if (!u || !_bool(u.is_active)) throw new Error('Unknown user or account disabled.');
  var hashed = _hashPin(pin, u.pin_salt);
  if (hashed !== u.pin_hash) throw new Error('Incorrect PIN.');

  _updateRow(SHEET.DOERS, 'doer_id', u.doer_id, { last_login: _nowIso() });

  var token = _signToken(u.username, Date.now());
  return {
    token: token,
    user: _publicUser(u),
    mustChangePin: _bool(u.must_change_pin)
  };
}

function changePin(token, oldPin, newPin) {
  var u = _requireUser(token);
  if (!newPin || String(newPin).length < 4 || String(newPin).length > 6 || !/^\d+$/.test(String(newPin))) {
    throw new Error('PIN must be 4–6 digits.');
  }
  if (_hashPin(oldPin, u.pin_salt) !== u.pin_hash) throw new Error('Current PIN is incorrect.');
  var salt = _genSalt();
  _updateRow(SHEET.DOERS, 'doer_id', u.doer_id, {
    pin_hash: _hashPin(newPin, salt),
    pin_salt: salt,
    must_change_pin: false
  });
  return 'ok';
}

function getMe(token) {
  var u = _requireUser(token);
  return { user: _publicUser(u), mustChangePin: _bool(u.must_change_pin) };
}

function _publicUser(u) {
  return {
    doer_id:  u.doer_id,
    name:     u.name,
    username: u.username,
    role:     u.role
  };
}

// ═══════════════════════════════════════════════════════════════════
//  PUBLIC API — USERS / DOERS  (manager only)
// ═══════════════════════════════════════════════════════════════════
function listDoers(token) {
  _requireUser(token);
  return _readAll(SHEET.DOERS).map(function (d) {
    return {
      doer_id:   d.doer_id,
      name:      d.name,
      username:  d.username,
      role:      d.role,
      is_active: _bool(d.is_active),
      must_change_pin: _bool(d.must_change_pin),
      last_login: _str(d.last_login)
    };
  });
}

function createDoer(token, payload) {
  _requireManager(token);
  var name = _required(payload.name, 'name');
  var username = String(_required(payload.username, 'username')).trim().toLowerCase();
  if (!/^[a-z0-9_]+$/.test(username)) throw new Error('Username must be lowercase letters, digits, or underscore.');
  if (_findOne(SHEET.DOERS, 'username', username)) throw new Error('Username already in use.');
  var role = String(payload.role || 'DOER').toUpperCase();
  if (role !== 'MANAGER' && role !== 'DOER') throw new Error('Role must be MANAGER or DOER.');
  var tempPin = payload.tempPin && /^\d{4,6}$/.test(String(payload.tempPin))
    ? String(payload.tempPin)
    : _generateTempPin();
  var salt = _genSalt();
  var doer = {
    doer_id:         _uid('D-'),
    name:            String(name).trim(),
    username:        username,
    pin_hash:        _hashPin(tempPin, salt),
    pin_salt:        salt,
    role:            role,
    is_active:       true,
    must_change_pin: true,
    created_at:      _nowIso(),
    last_login:      ''
  };
  _appendRow(SHEET.DOERS, doer);
  return { doer_id: doer.doer_id, tempPin: tempPin };
}

function updateDoer(token, payload) {
  _requireManager(token);
  var id = _required(payload.doer_id, 'doer_id');
  var patch = {};
  if (payload.hasOwnProperty('name'))      patch.name = String(payload.name).trim();
  if (payload.hasOwnProperty('role')) {
    var r = String(payload.role).toUpperCase();
    if (r !== 'MANAGER' && r !== 'DOER') throw new Error('Role must be MANAGER or DOER.');
    patch.role = r;
  }
  if (payload.hasOwnProperty('is_active')) patch.is_active = _bool(payload.is_active);
  if (!Object.keys(patch).length) throw new Error('Nothing to update.');
  if (!_updateRow(SHEET.DOERS, 'doer_id', id, patch)) throw new Error('Doer not found.');
  return 'ok';
}

function resetDoerPin(token, doerId, tempPin) {
  _requireManager(token);
  var d = _findOne(SHEET.DOERS, 'doer_id', doerId);
  if (!d) throw new Error('Doer not found.');
  var pin = tempPin && /^\d{4,6}$/.test(String(tempPin)) ? String(tempPin) : _generateTempPin();
  var salt = _genSalt();
  _updateRow(SHEET.DOERS, 'doer_id', doerId, {
    pin_hash: _hashPin(pin, salt),
    pin_salt: salt,
    must_change_pin: true
  });
  return { tempPin: pin };
}

// ═══════════════════════════════════════════════════════════════════
//  PUBLIC API — TEMPLATES  (manager only for writes)
// ═══════════════════════════════════════════════════════════════════
function listTemplates(token) {
  _requireUser(token);
  var tpls = _readAll(SHEET.TEMPLATES);
  var stages = _readAll(SHEET.TEMPLATE_STAGES);
  return tpls.map(function (t) {
    var stageList = stages
      .filter(function (s) { return String(s.template_id) === String(t.template_id); })
      .sort(function (a, b) { return _num(a.sequence_number) - _num(b.sequence_number); })
      .map(function (s) {
        return {
          sequence_number: _num(s.sequence_number),
          stage_name:      _str(s.stage_name),
          default_tat_days: _num(s.default_tat_days)
        };
      });
    return {
      template_id:   t.template_id,
      template_name: t.template_name,
      concept:       t.concept,
      is_active:     _bool(t.is_active),
      stages:        stageList
    };
  });
}

function getTemplate(token, templateId) {
  _requireUser(token);
  var t = _findOne(SHEET.TEMPLATES, 'template_id', templateId);
  if (!t) throw new Error('Template not found.');
  var stages = _findAll(SHEET.TEMPLATE_STAGES, 'template_id', templateId)
    .sort(function (a, b) { return _num(a.sequence_number) - _num(b.sequence_number); })
    .map(function (s) {
      return {
        sequence_number:  _num(s.sequence_number),
        stage_name:       _str(s.stage_name),
        default_tat_days: _num(s.default_tat_days)
      };
    });
  return {
    template_id:   t.template_id,
    template_name: t.template_name,
    concept:       t.concept,
    is_active:     _bool(t.is_active),
    stages:        stages
  };
}

function saveTemplate(token, payload) {
  _requireManager(token);
  var id = payload.template_id;
  var name = _required(payload.template_name, 'template_name');
  var concept = _str(payload.concept);
  var isActive = payload.hasOwnProperty('is_active') ? _bool(payload.is_active) : true;
  var stages = Array.isArray(payload.stages) ? payload.stages : [];

  var isNew = !id;
  if (isNew) {
    id = _uid('T-');
    _appendRow(SHEET.TEMPLATES, {
      template_id: id, template_name: name, concept: concept, is_active: isActive
    });
  } else {
    if (!_findOne(SHEET.TEMPLATES, 'template_id', id)) throw new Error('Template not found.');
    _updateRow(SHEET.TEMPLATES, 'template_id', id, {
      template_name: name, concept: concept, is_active: isActive
    });
    // wipe existing stages for this template
    _deleteRowsWhere(SHEET.TEMPLATE_STAGES, 'template_id', id);
  }
  // re-insert stages in order with sequence_number 1..n
  var seq = 1;
  stages.forEach(function (s) {
    var stageName = _str(s.stage_name).trim();
    if (!stageName) return;
    _appendRow(SHEET.TEMPLATE_STAGES, {
      template_id:      id,
      sequence_number:  seq++,
      stage_name:       stageName,
      default_tat_days: _num(s.default_tat_days)
    });
  });
  return { template_id: id };
}

function setTemplateActive(token, templateId, isActive) {
  _requireManager(token);
  if (!_updateRow(SHEET.TEMPLATES, 'template_id', templateId, { is_active: _bool(isActive) }))
    throw new Error('Template not found.');
  return 'ok';
}

function _deleteRowsWhere(name, col, val) {
  var sh = _sh(name);
  var hdr = HEADERS[_invName(name)];
  var idx = hdr.indexOf(col);
  if (idx === -1) return;
  var last = sh.getLastRow();
  if (last < 2) return;
  var values = sh.getRange(2, 1, last - 1, hdr.length).getValues();
  var key = String(val);
  for (var i = values.length - 1; i >= 0; i--) {
    if (String(values[i][idx]) === key) sh.deleteRow(i + 2);
  }
}

// ═══════════════════════════════════════════════════════════════════
//  PUBLIC API — QUALS  (creation, hold/resume, cancel, complete)
// ═══════════════════════════════════════════════════════════════════
function createQual(token, payload) {
  _requireManager(token);
  var qualId = String(_required(payload.qual_id, 'qual_id')).trim();
  if (_findOne(SHEET.QUALS, 'qual_id', qualId)) throw new Error('Qual ' + qualId + ' already exists.');
  var firm = String(_required(payload.firm, 'firm')).toUpperCase();
  if (firm !== 'SF' && firm !== 'DV') throw new Error('Firm must be SF or DV.');
  var templateId = _required(payload.template_id, 'template_id');
  var totalPcs = _num(_required(payload.total_pcs, 'total_pcs'));
  if (totalPcs <= 0) throw new Error('Total pcs must be > 0.');
  var promisedDate = _str(_required(payload.promised_completion_date, 'promised_completion_date'));
  var stages = Array.isArray(payload.stages) ? payload.stages : [];
  if (!stages.length) throw new Error('At least one stage is required.');

  // Persist Qual header
  var now = _nowIso();
  _appendRow(SHEET.QUALS, {
    qual_id: qualId,
    firm: firm,
    template_id: templateId,
    total_pcs: totalPcs,
    promised_completion_date: promisedDate,
    status: 'ACTIVE',
    hold_started_at: '',
    total_hold_seconds: 0,
    hold_reason: '',
    created_at: now,
    completed_at: '',
    created_by: _requireUser(token).username
  });

  // Clone stages — renumber sequence 1..n, set first ACTIVE, rest PENDING
  stages.forEach(function (s, i) {
    var seq = i + 1;
    var isFirst = (i === 0);
    _appendRow(SHEET.QUAL_STAGES, {
      qual_stage_id:    _uid('QS-'),
      qual_id:          qualId,
      sequence_number:  seq,
      stage_name:       _str(s.stage_name).trim() || ('Stage ' + seq),
      doer:             _str(s.doer).trim(),
      tat_days:         _num(s.tat_days),
      accepted_pcs:     0,
      gr_pcs:           0,
      gr_pending:       0,
      lost_pcs:         0,
      loss_reason:      '',
      status:           isFirst ? 'ACTIVE' : 'PENDING',
      started_at:       isFirst ? now : '',
      completed_at:     '',
      hold_seconds_at_start: 0
    });
  });

  return { qual_id: qualId };
}

function setQualHold(token, qualId, isOnHold, reason) {
  _requireManager(token);
  var q = _findOne(SHEET.QUALS, 'qual_id', qualId);
  if (!q) throw new Error('Qual not found.');
  if (q.status === 'COMPLETED' || q.status === 'CANCELLED')
    throw new Error('Cannot change hold state of a ' + q.status + ' Qual.');

  if (_bool(isOnHold)) {
    if (q.status === 'ON_HOLD') return 'already on hold';
    _updateRow(SHEET.QUALS, 'qual_id', qualId, {
      status: 'ON_HOLD',
      hold_started_at: _nowIso(),
      hold_reason: _str(reason)
    });
  } else {
    if (q.status !== 'ON_HOLD') return 'not on hold';
    // Accumulate elapsed hold seconds
    var holdStart = _parseIso(q.hold_started_at);
    var elapsed = holdStart ? Math.floor((Date.now() - holdStart.getTime()) / 1000) : 0;
    var newTotal = _num(q.total_hold_seconds) + elapsed;
    _updateRow(SHEET.QUALS, 'qual_id', qualId, {
      status: 'ACTIVE',
      hold_started_at: '',
      total_hold_seconds: newTotal,
      hold_reason: ''
    });
  }
  return 'ok';
}

function cancelQual(token, qualId) {
  _requireManager(token);
  if (!_updateRow(SHEET.QUALS, 'qual_id', qualId, { status: 'CANCELLED', completed_at: _nowIso() }))
    throw new Error('Qual not found.');
  return 'ok';
}

function completeQualManually(token, qualId) {
  _requireManager(token);
  if (!_updateRow(SHEET.QUALS, 'qual_id', qualId, { status: 'COMPLETED', completed_at: _nowIso() }))
    throw new Error('Qual not found.');
  return 'ok';
}

// ═══════════════════════════════════════════════════════════════════
//  PUBLIC API — STAGE EDITS  (manager edits doer/TAT on a stage)
// ═══════════════════════════════════════════════════════════════════
function editStageDoer(token, qualStageId, doer) {
  _requireManager(token);
  if (!_updateRow(SHEET.QUAL_STAGES, 'qual_stage_id', qualStageId, { doer: _str(doer).trim() }))
    throw new Error('Stage not found.');
  return 'ok';
}

function editStageTat(token, qualStageId, tatDays) {
  _requireManager(token);
  var n = _num(tatDays);
  if (n < 0) throw new Error('TAT cannot be negative.');
  if (!_updateRow(SHEET.QUAL_STAGES, 'qual_stage_id', qualStageId, { tat_days: n }))
    throw new Error('Stage not found.');
  return 'ok';
}

// ═══════════════════════════════════════════════════════════════════
//  PUBLIC API — RECEIVE EVENT  (doer logs accepted / GR / lost)
//
//  Inputs:
//    qualStageId         — which stage
//    acceptedFirstTime   — pcs received fresh (first-time receipt)
//    acceptedFromGr      — pcs returning good from a previous GR (decrements gr_pending)
//    grPcs               — pcs sent back for redo (increments gr_pcs + gr_pending)
//    lostPcs, lossReason — optional write-offs
// ═══════════════════════════════════════════════════════════════════
function logReceive(token, qualStageId, acceptedFirstTime, acceptedFromGr, grPcs, lostPcs, lossReason) {
  _requireUser(token);
  var st = _findOne(SHEET.QUAL_STAGES, 'qual_stage_id', qualStageId);
  if (!st) throw new Error('Stage not found.');
  if (st.status !== 'ACTIVE') throw new Error('Stage is ' + st.status + ' — cannot log receive.');
  var q = _findOne(SHEET.QUALS, 'qual_id', st.qual_id);
  if (!q) throw new Error('Qual not found.');
  if (q.status === 'ON_HOLD') throw new Error('Qual is ON HOLD — resume it before logging.');
  if (q.status === 'CANCELLED' || q.status === 'COMPLETED')
    throw new Error('Qual is ' + q.status + '.');

  var aFt   = Math.max(0, Math.floor(_num(acceptedFirstTime)));
  var aFGr  = Math.max(0, Math.floor(_num(acceptedFromGr)));
  var gr    = Math.max(0, Math.floor(_num(grPcs)));
  var lost  = Math.max(0, Math.floor(_num(lostPcs)));
  if (aFt + aFGr + gr + lost === 0) throw new Error('Enter at least one quantity.');

  var prevAccepted  = _num(st.accepted_pcs);
  var prevGrTotal   = _num(st.gr_pcs);
  var prevGrPend    = _num(st.gr_pending);
  var prevLost      = _num(st.lost_pcs);
  var totalPcs      = _num(q.total_pcs);

  if (aFGr > prevGrPend) throw new Error('Returning from GR (' + aFGr + ') exceeds pending GR (' + prevGrPend + ').');

  var newAccepted = prevAccepted + aFt + aFGr;
  var newGrTotal  = prevGrTotal  + gr;
  var newGrPend   = prevGrPend   - aFGr + gr;
  var newLost     = prevLost     + lost;

  if (newAccepted + newLost > totalPcs)
    throw new Error('Accepted + Lost (' + (newAccepted + newLost) + ') exceeds total pcs (' + totalPcs + ').');

  var patch = {
    accepted_pcs: newAccepted,
    gr_pcs:       newGrTotal,
    gr_pending:   newGrPend,
    lost_pcs:     newLost
  };
  if (lossReason && _str(lossReason).trim())
    patch.loss_reason = (_str(st.loss_reason) ? _str(st.loss_reason) + ' | ' : '') + _str(lossReason).trim();

  // Auto-DONE? requires gr_pending = 0 AND accepted+lost = total
  var nowIso = _nowIso();
  if (newGrPend === 0 && (newAccepted + newLost) === totalPcs) {
    patch.status = 'DONE';
    patch.completed_at = nowIso;
  }
  _updateRow(SHEET.QUAL_STAGES, 'qual_stage_id', qualStageId, patch);

  // If stage closed, activate next pending stage
  if (patch.status === 'DONE') {
    _activateNextStage(q.qual_id);
  }

  return { status: patch.status || st.status, accepted: newAccepted, gr_pending: newGrPend, lost: newLost };
}

function _activateNextStage(qualId) {
  var allStages = _findAll(SHEET.QUAL_STAGES, 'qual_id', qualId)
    .sort(function (a, b) { return _num(a.sequence_number) - _num(b.sequence_number); });

  var anyActive  = allStages.some(function (s) { return s.status === 'ACTIVE'; });
  var nextPend   = allStages.filter(function (s) { return s.status === 'PENDING'; })[0];

  if (!anyActive && nextPend) {
    var q = _findOne(SHEET.QUALS, 'qual_id', qualId);
    var holdSecsAtStart = _num(q.total_hold_seconds);   // current hold time on Qual at moment of activation
    _updateRow(SHEET.QUAL_STAGES, 'qual_stage_id', nextPend.qual_stage_id, {
      status: 'ACTIVE',
      started_at: _nowIso(),
      hold_seconds_at_start: holdSecsAtStart
    });
  } else if (!anyActive && !nextPend) {
    // All stages DONE — mark Qual COMPLETED
    var allDone = allStages.every(function (s) { return s.status === 'DONE'; });
    if (allDone) {
      _updateRow(SHEET.QUALS, 'qual_id', qualId, { status: 'COMPLETED', completed_at: _nowIso() });
    }
  }
}

// ═══════════════════════════════════════════════════════════════════
//  EFFECTIVE-ELAPSED + TAT COLOUR — server-side helpers
//
//  Effective elapsed seconds for a stage:
//    base = (end - started_at)   where end = completed_at or now
//    minus (current hold seconds on Qual since stage started)
//
//  Since we snapshot total_hold_seconds_at_start when the stage activates,
//  the hold attributable to this stage's active window is:
//      qual.total_hold_seconds - stage.hold_seconds_at_start
//                              + (ongoing hold delta if currently on hold)
// ═══════════════════════════════════════════════════════════════════
function _effectiveElapsedSec(stage, qual, nowMs) {
  var startedAt = _parseIso(stage.started_at);
  if (!startedAt) return 0;
  var endMs = stage.completed_at ? _parseIso(stage.completed_at).getTime() : nowMs;
  var grossSec = Math.max(0, Math.floor((endMs - startedAt.getTime()) / 1000));

  var holdSinceStart = Math.max(0, _num(qual.total_hold_seconds) - _num(stage.hold_seconds_at_start));
  if (qual.status === 'ON_HOLD' && qual.hold_started_at) {
    // For an ACTIVE stage, also subtract the ongoing open hold window
    if (!stage.completed_at) {
      var openStart = _parseIso(qual.hold_started_at);
      if (openStart) holdSinceStart += Math.max(0, Math.floor((nowMs - openStart.getTime()) / 1000));
    }
  }
  return Math.max(0, grossSec - holdSinceStart);
}

function _tatColour(effSec, tatDays) {
  var tatSec = _num(tatDays) * 86400;
  if (tatSec <= 0) return 'green';
  var pct = effSec / tatSec;
  if (pct > 1)   return 'red';
  if (pct > 0.8) return 'orange';
  return 'green';
}

function _completionFlag(effSec, tatDays) {
  var tatSec = _num(tatDays) * 86400;
  if (tatSec <= 0) return 'on_time';
  if (effSec > tatSec) return 'delayed';
  if (effSec < tatSec * 0.8) return 'before_time';
  return 'on_time';
}

// ═══════════════════════════════════════════════════════════════════
//  PUBLIC API — DOER DASHBOARD
//  Returns only ACTIVE stages assigned to the calling user, where the
//  parent Qual is not ON_HOLD. Sorted red → orange → green by elapsed.
// ═══════════════════════════════════════════════════════════════════
function getDoerTasks(token) {
  var u = _requireUser(token);
  var stages = _readAll(SHEET.QUAL_STAGES);
  var quals = _readAll(SHEET.QUALS);
  var qById = {};
  quals.forEach(function (q) { qById[q.qual_id] = q; });
  var nowMs = Date.now();

  var tpls = _readAll(SHEET.TEMPLATES);
  var tplName = {};
  tpls.forEach(function (t) { tplName[t.template_id] = t.template_name; });

  var rows = stages
    .filter(function (s) {
      if (s.status !== 'ACTIVE') return false;
      if (_str(s.doer) !== u.name && _str(s.doer) !== u.username) return false;
      var q = qById[s.qual_id];
      if (!q || q.status !== 'ACTIVE') return false;   // skips ON_HOLD/COMPLETED/CANCELLED
      return true;
    })
    .map(function (s) {
      var q = qById[s.qual_id];
      var effSec = _effectiveElapsedSec(s, q, nowMs);
      return {
        qual_stage_id: s.qual_stage_id,
        qual_id:       s.qual_id,
        firm:          q.firm,
        template_name: tplName[q.template_id] || '',
        stage_name:    s.stage_name,
        total_pcs:     _num(q.total_pcs),
        accepted_pcs:  _num(s.accepted_pcs),
        gr_pending:    _num(s.gr_pending),
        lost_pcs:      _num(s.lost_pcs),
        tat_days:      _num(s.tat_days),
        elapsed_days:  Math.round(effSec / 86400 * 10) / 10,
        colour:        _tatColour(effSec, _num(s.tat_days)),
        promised_date: _str(q.promised_completion_date)
      };
    });

  var rank = { red: 0, orange: 1, green: 2 };
  rows.sort(function (a, b) {
    if (rank[a.colour] !== rank[b.colour]) return rank[a.colour] - rank[b.colour];
    return b.elapsed_days - a.elapsed_days;
  });
  return rows;
}

// ═══════════════════════════════════════════════════════════════════
//  PUBLIC API — MANAGER DASHBOARD
//  Single payload with the 4 sections the manager screen needs.
// ═══════════════════════════════════════════════════════════════════
function getManagerDashboard(token) {
  _requireUser(token);
  var quals     = _readAll(SHEET.QUALS);
  var stages    = _readAll(SHEET.QUAL_STAGES);
  var tpls      = _readAll(SHEET.TEMPLATES);
  var tplName   = {};
  tpls.forEach(function (t) { tplName[t.template_id] = t.template_name; });
  var nowMs = Date.now();

  var stagesByQual = {};
  stages.forEach(function (s) {
    (stagesByQual[s.qual_id] = stagesByQual[s.qual_id] || []).push(s);
  });

  var reds = [];
  var nearing = [];
  var onHold = [];
  var allActive = [];

  quals.forEach(function (q) {
    var qStages = (stagesByQual[q.qual_id] || []).slice()
      .sort(function (a, b) { return _num(a.sequence_number) - _num(b.sequence_number); });
    var current = qStages.filter(function (s) { return s.status === 'ACTIVE'; })[0]
               || qStages.filter(function (s) { return s.status === 'PENDING'; })[0]
               || qStages[qStages.length - 1];
    var doneCount   = qStages.filter(function (s) { return s.status === 'DONE'; }).length;
    var totalStages = qStages.length;

    var row = {
      qual_id: q.qual_id,
      firm: q.firm,
      template_id: q.template_id,
      template_name: tplName[q.template_id] || '',
      total_pcs: _num(q.total_pcs),
      promised_date: _str(q.promised_completion_date),
      status: q.status,
      hold_reason: _str(q.hold_reason),
      hold_started_at: _str(q.hold_started_at),
      current_stage_name: current ? current.stage_name : '',
      current_doer:       current ? current.doer : '',
      done_count: doneCount,
      total_stages: totalStages
    };

    if (q.status === 'ON_HOLD') {
      onHold.push(row);
    } else if (q.status === 'ACTIVE') {
      allActive.push(row);
      // Reds: every ACTIVE stage past TAT
      qStages.forEach(function (s) {
        if (s.status !== 'ACTIVE') return;
        var effSec = _effectiveElapsedSec(s, q, nowMs);
        var tatSec = _num(s.tat_days) * 86400;
        if (tatSec > 0 && effSec > tatSec) {
          reds.push({
            qual_stage_id: s.qual_stage_id,
            qual_id: q.qual_id,
            firm: q.firm,
            stage_name: s.stage_name,
            doer: _str(s.doer),
            total_pcs: _num(q.total_pcs),
            accepted_pcs: _num(s.accepted_pcs),
            gr_pending: _num(s.gr_pending),
            tat_days: _num(s.tat_days),
            elapsed_days: Math.round(effSec / 86400 * 10) / 10,
            overdue_days: Math.round((effSec - tatSec) / 86400 * 10) / 10
          });
        }
      });
      // Nearing promised date (next 5 days)
      var p = _parseIso(q.promised_completion_date);
      if (p) {
        var deltaDays = (p.getTime() - nowMs) / 86400000;
        if (deltaDays <= 5) {
          row.promised_in_days = Math.round(deltaDays * 10) / 10;
          nearing.push(row);
        }
      }
    }
  });

  reds.sort(function (a, b) { return b.overdue_days - a.overdue_days; });
  nearing.sort(function (a, b) { return _num(a.promised_in_days) - _num(b.promised_in_days); });

  return {
    reds: reds,
    nearing: nearing,
    on_hold: onHold,
    all_active: allActive
  };
}

// ═══════════════════════════════════════════════════════════════════
//  PUBLIC API — QUAL DETAIL  (full stage timeline for one Qual)
// ═══════════════════════════════════════════════════════════════════
function getQualDetail(token, qualId) {
  _requireUser(token);
  var q = _findOne(SHEET.QUALS, 'qual_id', qualId);
  if (!q) throw new Error('Qual not found.');
  var stages = _findAll(SHEET.QUAL_STAGES, 'qual_id', qualId)
    .sort(function (a, b) { return _num(a.sequence_number) - _num(b.sequence_number); });
  var tpl = _findOne(SHEET.TEMPLATES, 'template_id', q.template_id);
  var nowMs = Date.now();

  var stageRows = stages.map(function (s) {
    var effSec = _effectiveElapsedSec(s, q, nowMs);
    var colour;
    if (s.status === 'DONE') colour = _completionFlag(effSec, s.tat_days);
    else if (s.status === 'ACTIVE') colour = q.status === 'ON_HOLD' ? 'on_hold' : _tatColour(effSec, s.tat_days);
    else colour = 'pending';
    return {
      qual_stage_id: s.qual_stage_id,
      sequence_number: _num(s.sequence_number),
      stage_name: _str(s.stage_name),
      doer: _str(s.doer),
      tat_days: _num(s.tat_days),
      status: s.status,
      accepted_pcs: _num(s.accepted_pcs),
      gr_pcs: _num(s.gr_pcs),
      gr_pending: _num(s.gr_pending),
      lost_pcs: _num(s.lost_pcs),
      loss_reason: _str(s.loss_reason),
      started_at: _str(s.started_at),
      completed_at: _str(s.completed_at),
      elapsed_days: Math.round(effSec / 86400 * 10) / 10,
      colour: colour
    };
  });

  return {
    qual: {
      qual_id: q.qual_id,
      firm: q.firm,
      template_id: q.template_id,
      template_name: tpl ? tpl.template_name : '',
      total_pcs: _num(q.total_pcs),
      promised_completion_date: _str(q.promised_completion_date),
      status: q.status,
      hold_reason: _str(q.hold_reason),
      hold_started_at: _str(q.hold_started_at),
      total_hold_seconds: _num(q.total_hold_seconds),
      created_at: _str(q.created_at),
      completed_at: _str(q.completed_at),
      created_by: _str(q.created_by)
    },
    stages: stageRows
  };
}

// ═══════════════════════════════════════════════════════════════════
//  PUBLIC API — REPORTS  (two scores per doer)
//
//  A task = one stage of one Qual.
//  In-period: task's effective TAT deadline (started_at + tat_days +
//  hold time on the parent Qual) falls within the selected window.
// ═══════════════════════════════════════════════════════════════════
function getReports(token, periodDays) {
  _requireUser(token);
  var days = parseInt(periodDays, 10) || 7;
  var nowMs  = Date.now();
  var startMs = nowMs - days * 86400000;

  var stages = _readAll(SHEET.QUAL_STAGES);
  var quals  = _readAll(SHEET.QUALS);
  var qById  = {};
  quals.forEach(function (q) { qById[q.qual_id] = q; });

  // Build doer name set (from DOERS sheet so we can show zero-task doers too)
  var doers = _readAll(SHEET.DOERS).filter(function (d) { return _bool(d.is_active); });
  var doerNames = {};
  doers.forEach(function (d) {
    var key = _str(d.name);
    doerNames[key] = { name: key, total: 0, completed: 0, not_done: 0, late_completed: 0, tasks: [] };
  });

  stages.forEach(function (s) {
    var q = qById[s.qual_id];
    if (!q) return;
    if (s.status === 'PENDING') return;          // never started — not a task yet
    if (q.status === 'CANCELLED') return;

    var startedAt = _parseIso(s.started_at);
    if (!startedAt) return;
    var tatMs = _num(s.tat_days) * 86400000;
    var holdMs = Math.max(0, _num(q.total_hold_seconds) - _num(s.hold_seconds_at_start)) * 1000;
    // ongoing hold for active stages
    if (q.status === 'ON_HOLD' && q.hold_started_at && s.status === 'ACTIVE') {
      var openStart = _parseIso(q.hold_started_at);
      if (openStart) holdMs += Math.max(0, nowMs - openStart.getTime());
    }
    var deadlineMs = startedAt.getTime() + tatMs + holdMs;
    if (deadlineMs < startMs || deadlineMs > nowMs) return;   // not in period

    var doerKey = _str(s.doer);
    if (!doerNames[doerKey]) {
      doerNames[doerKey] = { name: doerKey || '(unassigned)', total: 0, completed: 0, not_done: 0, late_completed: 0, tasks: [] };
    }
    var bucket = doerNames[doerKey];
    bucket.total++;

    if (s.status === 'DONE') {
      bucket.completed++;
      var completedAt = _parseIso(s.completed_at);
      var effSec = _effectiveElapsedSec(s, q, nowMs);
      var late = completedAt && effSec > _num(s.tat_days) * 86400;
      if (late) bucket.late_completed++;
      bucket.tasks.push({
        qual_id: s.qual_id, stage_name: s.stage_name, status: s.status,
        deadline: new Date(deadlineMs).toISOString(),
        completed_at: _str(s.completed_at), late: !!late
      });
    } else if (s.status === 'ACTIVE') {
      // overdue past deadline → counts toward Not Done
      if (deadlineMs < nowMs) bucket.not_done++;
      bucket.tasks.push({
        qual_id: s.qual_id, stage_name: s.stage_name, status: s.status,
        deadline: new Date(deadlineMs).toISOString(),
        completed_at: '', late: false,
        overdue: deadlineMs < nowMs
      });
    }
  });

  var rows = Object.keys(doerNames).map(function (k) {
    var b = doerNames[k];
    return {
      name: b.name,
      total: b.total,
      completed: b.completed,
      not_done: b.not_done,
      late_completed: b.late_completed,
      not_done_pct:         b.total ? Math.round(b.not_done / b.total * 1000) / 10 : 0,
      not_done_on_time_pct: b.completed ? Math.round(b.late_completed / b.completed * 1000) / 10 : 0,
      tasks: b.tasks
    };
  });
  // Sort: highest "not done %" first, then by name
  rows.sort(function (a, b) {
    if (b.not_done_pct !== a.not_done_pct) return b.not_done_pct - a.not_done_pct;
    return String(a.name).localeCompare(String(b.name));
  });
  return { period_days: days, rows: rows };
}

// ═══════════════════════════════════════════════════════════════════
//  PUBLIC API — DOER LIST FOR DROPDOWNS
//  Active doers only — used by New Qual / stage edit dropdowns.
// ═══════════════════════════════════════════════════════════════════
function getActiveDoers(token) {
  _requireUser(token);
  return _readAll(SHEET.DOERS)
    .filter(function (d) { return _bool(d.is_active); })
    .map(function (d) { return { doer_id: d.doer_id, name: d.name, username: d.username, role: d.role }; });
}
