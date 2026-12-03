/**
 * District Jerseys – Google Sheet backend.
 *
 * Paste this whole file into Extensions > Apps Script of the "District Jerseys"
 * Google Sheet, then follow SETUP.md in the same folder.
 *
 *   GET                      -> public entries (no PINs or payment details) + public settings
 *   GET ?design=A:basketball -> the uploaded jersey design image for a cluster and kit
 *   POST {action, ...}       -> create | update | verify | uploadProof (players, with PIN)
 *                               login | list | delete | setPaid | proofData |
 *                               changePassword (team admins and super admin)
 *                               setAdminPassword | saveSettings | uploadDesign |
 *                               removeDesign (super admin only)
 *
 * Several people can submit at the same time: every write takes a script lock.
 * Admin passwords are stored only as salted hashes. The super admin password is
 * the Script Property SUPER_ADMIN_PASSWORD that you set yourself (see SETUP.md).
 */

const SHEET_ID = '1ng3lKTEPods5Psy8mvVZZrhvGKCvngcmuO9GIVESpHs';
const SHEET_NAME = 'Orders';
const CLUSTERS = ['A', 'B', 'C', 'D'];
const CLUSTER_NAME = { A: 'Cluster A', B: 'Cluster B', C: 'Cluster C', D: 'Cluster D' };
const STYLES = ['basketball', 'volleyball', 'volleyball_men'];
const DEFAULT_PRICES = { upper: 40, full: 70, full_pockets: 80 };
const FILE_FOLDER_NAME = 'District Jerseys – files';
const FILE_TYPES = { 'image/jpeg': 'jpg', 'image/png': 'png', 'image/webp': 'webp', 'image/heic': 'heic', 'image/heif': 'heif', 'application/pdf': 'pdf' };
const MAX_FILE_BYTES = 8 * 1024 * 1024;

const FIELDS = [
  'id', 'cluster', 'fullName', 'sex', 'kitStyle', 'items', 'sleeves', 'jerseyName', 'jerseyNumber',
  'pockets', 'upperSize', 'shortsSize', 'notes', 'createdAt', 'updatedAt', 'pinHash',
  'paid', 'paidBy', 'payComment', 'proofId', 'proofAt'
];
const SIZES = ['', 'XS', 'S', 'M', 'L', 'XL', '2XL', '3XL', '4XL'];
const ENUMS = {
  cluster: CLUSTERS,
  sex: ['Male', 'Female'],
  kitStyle: STYLES,
  items: ['upper', 'full'],
  sleeves: ['with', 'without'],
  pockets: ['', 'with', 'without'],
  upperSize: SIZES,
  shortsSize: SIZES
};

// ---------- storage ----------
function sheet_() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, sh.getMaxRows(), FIELDS.length).setNumberFormat('@');
  }
  const head = sh.getRange(1, 1, 1, FIELDS.length).getDisplayValues()[0];
  if (head.join('|') !== FIELDS.join('|')) {
    sh.getRange(1, 1, 1, FIELDS.length).setNumberFormat('@').setValues([FIELDS]).setFontWeight('bold');
  }
  return sh;
}

function rows_() {
  const sh = sheet_();
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, FIELDS.length).getDisplayValues().map((r, i) => {
    const o = { _row: i + 2 };
    FIELDS.forEach((f, j) => (o[f] = r[j] == null ? '' : String(r[j])));
    return o;
  }).filter(o => o.id);
}

function safe_(v) {
  const s = String(v == null ? '' : v);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function writeRow_(sh, row, obj) {
  const range = sh.getRange(row, 1, 1, FIELDS.length);
  range.setNumberFormat('@');
  range.setValues([FIELDS.map(f => safe_(obj[f]))]);
}

function props_() { return PropertiesService.getScriptProperties(); }

function settings_() {
  let s = {};
  try { s = JSON.parse(props_().getProperty('SETTINGS') || '{}') || {}; } catch (e) { s = {}; }
  s.prices = Object.assign({}, DEFAULT_PRICES, s.prices || {});
  s.designs = s.designs || {};
  s.deadline = s.deadline || '';
  return s;
}
function saveSettings_(s) { props_().setProperty('SETTINGS', JSON.stringify(s)); }

function closed_() {
  const d = settings_().deadline;
  return !!d && new Date() > new Date(d);
}

function folder_() {
  const id = props_().getProperty('FILE_FOLDER_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const f = DriveApp.createFolder(FILE_FOLDER_NAME);
  props_().setProperty('FILE_FOLDER_ID', f.getId());
  return f;
}

// Run once from the editor (select it, click Run) to grant Google Drive access.
function authorizeDrive() { folder_(); }

// ---------- security ----------
function hash_(s) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(s), Utilities.Charset.UTF_8));
}
const pinHash_ = pin => hash_('district-jersey-pin:' + pin);
const adminHash_ = (c, pw) => hash_('district-jersey-admin:' + c + ':' + pw);

// Returns {super: true} | {cluster: 'A'} | null
function auth_(a) {
  a = a || {};
  const pw = String(a.password || '');
  if (!pw) return null;
  if (a.role === 'super') {
    const real = props_().getProperty('SUPER_ADMIN_PASSWORD');
    return real && pw === real ? { super: true } : null;
  }
  if (a.role === 'team' && CLUSTERS.indexOf(a.cluster) >= 0) {
    const h = props_().getProperty('ADMIN_HASH_' + a.cluster);
    return h && h === adminHash_(a.cluster, pw) ? { cluster: a.cluster } : null;
  }
  return null;
}
const canManage_ = (who, cluster) => !!who && (who.super || who.cluster === cluster);

// ---------- shaping ----------
function clean_(e) {
  e = e || {};
  const str = (v, max) => String(v == null ? '' : v).replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, max);
  const c = {
    cluster: str(e.cluster, 1).toUpperCase(),
    fullName: str(e.fullName, 60),
    sex: str(e.sex, 10),
    kitStyle: str(e.kitStyle, 20),
    items: str(e.items, 10),
    sleeves: str(e.sleeves, 10),
    jerseyName: str(e.jerseyName, 14).toUpperCase(),
    jerseyNumber: str(e.jerseyNumber, 2),
    pockets: str(e.pockets, 10),
    upperSize: str(e.upperSize, 4),
    shortsSize: str(e.shortsSize, 4),
    notes: str(e.notes, 200)
  };
  if (!c.fullName) return null;
  for (const k in ENUMS) if (ENUMS[k].indexOf(c[k]) < 0) return null;
  if (!c.jerseyName || !/^\d{1,2}$/.test(c.jerseyNumber) || !c.upperSize) return null;
  if (c.items === 'full' && (!c.shortsSize || !c.pockets)) return null;
  if (c.items === 'upper') { c.shortsSize = ''; c.pockets = ''; }
  return c;
}

function publicEntry_(o) {
  return {
    id: o.id, cluster: o.cluster, fullName: o.fullName, sex: o.sex, kitStyle: o.kitStyle, items: o.items,
    sleeves: o.sleeves, jerseyName: o.jerseyName, jerseyNumber: o.jerseyNumber, pockets: o.pockets,
    upperSize: o.upperSize, shortsSize: o.shortsSize, notes: o.notes, createdAt: o.createdAt, updatedAt: o.updatedAt,
    paid: o.paid ? 'yes' : '', hasProof: !!o.proofId
  };
}

function adminEntry_(o) {
  const c = {};
  FIELDS.forEach(f => { if (f !== 'pinHash' && f !== 'proofId') c[f] = o[f] || ''; });
  c.hasProof = !!o.proofId;
  c.hasPin = !!o.pinHash;
  return c;
}

function publicSettings_() {
  const s = settings_(), designs = {};
  CLUSTERS.forEach(c => {
    designs[c] = {};
    STYLES.forEach(k => { const d = (s.designs[c] || {})[k]; if (d && d.id) designs[c][k] = d.at || '1'; });
  });
  const adminsSet = {};
  CLUSTERS.forEach(c => { adminsSet[c] = !!props_().getProperty('ADMIN_HASH_' + c); });
  return { deadline: s.deadline, prices: s.prices, designs: designs, adminsSet: adminsSet };
}

function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
const fail_ = (code, message) => out_({ ok: false, error: code, message: message || '' });

function decodeFile_(req) {
  const mime = String(req.mimeType || '').toLowerCase();
  const ext = FILE_TYPES[mime];
  if (!ext || !req.data) return { error: 'bad_file' };
  let bytes;
  try { bytes = Utilities.base64Decode(String(req.data)); } catch (e) { return { error: 'bad_file' }; }
  if (!bytes.length || bytes.length > MAX_FILE_BYTES) return { error: 'too_large' };
  return { bytes: bytes, mime: mime, ext: ext };
}

function fileData_(id) {
  const blob = DriveApp.getFileById(id).getBlob();
  return { mime: blob.getContentType(), data: Utilities.base64Encode(blob.getBytes()) };
}

// ---------- web endpoints ----------
function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.design) {
    const parts = String(p.design).split(':');
    const d = (settings_().designs[parts[0]] || {})[parts[1]];
    if (!d || !d.id) return fail_('not_found');
    try { return out_(Object.assign({ ok: true }, fileData_(d.id))); } catch (err) { return fail_('not_found'); }
  }
  return out_({ ok: true, entries: rows_().map(publicEntry_), settings: publicSettings_() });
}

function doPost(e) {
  let req;
  try { req = JSON.parse(e.postData.contents); } catch (err) { return fail_('invalid'); }
  const action = String(req.action || '');
  const who = auth_(req.auth);

  // ----- reads and checks (no lock needed) -----
  if (action === 'login') {
    if (!who) {
      const a = req.auth || {};
      if (a.role === 'team' && CLUSTERS.indexOf(a.cluster) >= 0 && !props_().getProperty('ADMIN_HASH_' + a.cluster)) return fail_('not_set');
      if (a.role === 'super' && !props_().getProperty('SUPER_ADMIN_PASSWORD')) return fail_('not_set');
      return fail_('bad_login');
    }
    return out_({ ok: true, role: who.super ? 'super' : 'team', cluster: who.cluster || '' });
  }

  if (action === 'list') {
    if (!who) return fail_('bad_login');
    const list = rows_().filter(r => who.super || r.cluster === who.cluster).map(adminEntry_);
    return out_({ ok: true, entries: list, settings: publicSettings_() });
  }

  if (action === 'verify') {
    const r = rows_().find(x => x.id === req.id);
    if (!r) return fail_('not_found');
    if (!r.pinHash || r.pinHash !== pinHash_(String(req.pin || ''))) return fail_('bad_pin');
    return out_({ ok: true });
  }

  if (action === 'proofData') {
    const r = rows_().find(x => x.id === req.id);
    if (!r || !r.proofId) return fail_('not_found');
    if (!canManage_(who, r.cluster)) return fail_('bad_login');
    try { return out_(Object.assign({ ok: true }, fileData_(r.proofId))); } catch (err) { return fail_('not_found'); }
  }

  // ----- file uploads: save to Drive first, then lock to update the row/settings -----
  if (action === 'uploadProof') {
    const r0 = rows_().find(x => x.id === req.id);
    if (!r0) return fail_('not_found');
    const pinOk = !!r0.pinHash && r0.pinHash === pinHash_(String(req.pin || ''));
    if (!pinOk && !canManage_(who, r0.cluster)) return fail_('bad_pin');
    const f = decodeFile_(req);
    if (f.error) return fail_(f.error);
    const stamp = Utilities.formatDate(new Date(), 'Asia/Dubai', 'yyyy-MM-dd HHmm');
    let file;
    try {
      file = folder_().createFile(Utilities.newBlob(f.bytes, f.mime,
        `Proof - ${CLUSTER_NAME[r0.cluster] || r0.cluster} - ${r0.jerseyName} #${r0.jerseyNumber} - ${r0.fullName} - ${stamp}.${f.ext}`.replace(/[\/\\]/g, ' ')));
    } catch (err) { return fail_('drive', String(err)); }
    return locked_(() => {
      const r = rows_().find(x => x.id === req.id);
      if (!r) return fail_('not_found');
      if (r.proofId) { try { DriveApp.getFileById(r.proofId).setTrashed(true); } catch (err) {} }
      const now = new Date().toISOString();
      writeRow_(sheet_(), r._row, Object.assign({}, r, { proofId: file.getId(), proofAt: now, paid: r.paid || now, paidBy: 'transfer' }));
      return out_({ ok: true, entries: rows_().map(publicEntry_) });
    });
  }

  if (action === 'uploadDesign') {
    if (!who || !who.super) return fail_('bad_login');
    if (CLUSTERS.indexOf(req.cluster) < 0 || STYLES.indexOf(req.kitStyle) < 0) return fail_('invalid');
    const f = decodeFile_(req);
    if (f.error) return fail_(f.error);
    if (f.ext === 'pdf') return fail_('bad_file');
    let file;
    try {
      file = folder_().createFile(Utilities.newBlob(f.bytes, f.mime, `Design - ${CLUSTER_NAME[req.cluster]} - ${req.kitStyle}.${f.ext}`));
    } catch (err) { return fail_('drive', String(err)); }
    return locked_(() => {
      const s = settings_();
      s.designs[req.cluster] = s.designs[req.cluster] || {};
      const old = s.designs[req.cluster][req.kitStyle];
      if (old && old.id) { try { DriveApp.getFileById(old.id).setTrashed(true); } catch (err) {} }
      s.designs[req.cluster][req.kitStyle] = { id: file.getId(), at: new Date().toISOString() };
      saveSettings_(s);
      return out_({ ok: true, settings: publicSettings_() });
    });
  }

  // ----- writes -----
  return locked_(() => {
    const sh = sheet_();
    const now = new Date().toISOString();

    if (action === 'create') {
      const c = clean_(req.entry);
      if (!c) return fail_('invalid');
      const admin = canManage_(who, c.cluster);
      if (closed_() && !admin) return fail_('closed');
      const pin = String(req.pin || '');
      if (pin && !/^\d{4,6}$/.test(pin)) return fail_('invalid');
      if (!admin && !pin) return fail_('invalid');
      const id = Utilities.getUuid();
      writeRow_(sh, sh.getLastRow() + 1, Object.assign({ id: id, createdAt: now, updatedAt: now, pinHash: pin ? pinHash_(pin) : '' }, c));
      return out_({ ok: true, id: id, entries: rows_().map(publicEntry_) });
    }

    if (action === 'update') {
      const r = rows_().find(x => x.id === req.id);
      if (!r) return fail_('not_found');
      const c = clean_(req.entry);
      if (!c) return fail_('invalid');
      const admin = canManage_(who, r.cluster);
      if (!admin) {
        if (closed_()) return fail_('closed');
        if (!r.pinHash || r.pinHash !== pinHash_(String(req.pin || ''))) return fail_('bad_pin');
        c.cluster = r.cluster;                       // only admins move entries between clusters
      }
      const row = Object.assign({}, r, c, { updatedAt: now });
      if (admin && /^\d{4,6}$/.test(String(req.newPin || ''))) row.pinHash = pinHash_(String(req.newPin));
      writeRow_(sh, r._row, row);
      return out_({ ok: true, entries: rows_().map(publicEntry_) });
    }

    if (action === 'delete') {
      const r = rows_().find(x => x.id === req.id);
      if (!r) return fail_('not_found');
      if (!canManage_(who, r.cluster)) return fail_('bad_login');
      sh.deleteRow(r._row);
      return out_({ ok: true });
    }

    if (action === 'setPaid') {
      const r = rows_().find(x => x.id === req.id);
      if (!r) return fail_('not_found');
      if (!canManage_(who, r.cluster)) return fail_('bad_login');
      const by = ['cash', 'transfer'].indexOf(req.paidBy) >= 0 ? req.paidBy : '';
      const upd = { paid: req.paid ? (r.paid || now) : '', paidBy: req.paid ? (by || r.paidBy) : '' };
      if (req.comment !== undefined) upd.payComment = String(req.comment || '').replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, 200);
      writeRow_(sh, r._row, Object.assign({}, r, upd));
      return out_({ ok: true });
    }

    if (action === 'changePassword') {
      if (!who || who.super) return fail_('bad_login');
      const np = String(req.newPassword || '');
      if (np.length < 4 || np.length > 40) return fail_('invalid');
      props_().setProperty('ADMIN_HASH_' + who.cluster, adminHash_(who.cluster, np));
      return out_({ ok: true });
    }

    if (action === 'setAdminPassword') {
      if (!who || !who.super) return fail_('bad_login');
      const np = String(req.newPassword || '');
      if (CLUSTERS.indexOf(req.cluster) < 0 || np.length < 4 || np.length > 40) return fail_('invalid');
      props_().setProperty('ADMIN_HASH_' + req.cluster, adminHash_(req.cluster, np));
      return out_({ ok: true, settings: publicSettings_() });
    }

    if (action === 'saveSettings') {
      if (!who || !who.super) return fail_('bad_login');
      const s = settings_();
      if (req.deadline !== undefined) {
        if (req.deadline === '') s.deadline = '';
        else {
          const d = new Date(String(req.deadline));
          if (isNaN(d.getTime())) return fail_('invalid');
          s.deadline = d.toISOString();
        }
      }
      if (req.prices) {
        ['upper', 'full', 'full_pockets'].forEach(k => {
          const n = Number(req.prices[k]);
          if (isFinite(n) && n >= 0 && n <= 10000) s.prices[k] = Math.round(n * 100) / 100;
        });
      }
      saveSettings_(s);
      return out_({ ok: true, settings: publicSettings_() });
    }

    if (action === 'removeDesign') {
      if (!who || !who.super) return fail_('bad_login');
      const s = settings_();
      const d = (s.designs[req.cluster] || {})[req.kitStyle];
      if (d && d.id) { try { DriveApp.getFileById(d.id).setTrashed(true); } catch (err) {} }
      if (s.designs[req.cluster]) delete s.designs[req.cluster][req.kitStyle];
      saveSettings_(s);
      return out_({ ok: true, settings: publicSettings_() });
    }

    return fail_('invalid');
  });
}

function locked_(fn) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return fail_('busy');
  try { return fn(); } finally { lock.releaseLock(); }
}
