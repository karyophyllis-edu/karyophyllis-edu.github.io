/**
 * BIO Flashcards — backend (Google Apps Script) v1.1 · πιλοτική έκδοση
 * -------------------------------------------------------------------
 * Αλλαγές από τη v1.0:
 *  - Τρεις λειτουργίες ανάγνωσης:
 *      · δημόσια  (χωρίς κωδικό): μόνο εγκεκριμένες + ενεργές κάρτες με «δείγμα = ναι».
 *        Αν δεν υπάρχει στήλη «δείγμα» στο φύλλο Cards, η δημόσια λειτουργία δεν δίνει καμία κάρτα.
 *      · πιλότου  (?code=ΚΩΔΙΚΟΣ): όλες οι εγκεκριμένες + ενεργές κάρτες.
 *      · πρόχειρα (?draft=1&key=ΚΛΕΙΔΙ): όπως στη v1.0 (εγκεκριμένες και πρόχειρες, ενεργές).
 *  - doPost: αναφορές μαθητών για κάρτες → φύλλο «Feedback» (μόνο με έγκυρο κωδικό πιλότου).
 *
 * Εγκατάσταση (μία φορά):
 *  1. Αντικαταστήστε όλο τον κώδικα του project με αυτό το αρχείο και αποθηκεύστε.
 *  2. Τρέξτε setupPilotCode() → ο κωδικός πιλότου εμφανίζεται στο Execution log.
 *  3. Deploy → Manage deployments → (μολύβι) → Version: New version → Deploy.
 *     Το URL του web app μένει ίδιο.
 *  4. Τρέξτε testEndpoints() για έλεγχο.
 */

const CONFIG = {
  VERSION: 'gas_v1.1',
  SPREADSHEET_ID: '1qZhqeZJimWgX4Ub-c4xPMmmjWfmLgpr_ATYzy9DvQ2Y',
  SHEET_CARDS: 'Cards',
  SHEET_FEEDBACK: 'Feedback',
  CACHE_SECONDS: 600,       // 10 λεπτά
  CACHE_CHUNK: 40000,       // χαρακτήρες ανά τμήμα cache (όριο CacheService: 100KB/τιμή)
  FEEDBACK_MAX_CHARS: 1000,
  FEEDBACK_MAX_PER_HOUR: 120
};

const CACHE_KEYS = { public: 'cards_v11_public', pilot: 'cards_v11_pilot' };

/** Κλειδί JSON → όνομα επικεφαλίδας στο φύλλο «Cards». Η θέση της στήλης δεν έχει σημασία. */
const COLUMNS = {
  id: 'id',
  grade: 'τάξη',
  chapter: 'κεφάλαιο',
  section: 'ενότητα',
  type: 'τύπος',
  q: 'ερώτηση',
  a: 'απάντηση',
  img: 'εικόνα_url',
  page: 'σελίδα_βιβλίου',
  tags: 'ετικέτες',
  active: 'ενεργή',
  source: 'πηγή',
  status: 'κατάσταση',
  sample: 'δείγμα'           // προαιρετική στήλη (δημόσια έκδοση)
};
const REQUIRED = ['id', 'grade', 'chapter', 'type', 'q', 'a', 'active', 'status'];

const TYPE_MAP = {
  'ορισμος': 'ορισμός',
  'β_θεμα': 'Β_θέμα',
  'β θεμα': 'Β_θέμα',
  'b_θεμα': 'Β_θέμα',
  'b θεμα': 'Β_θέμα',
  'εικονα': 'εικόνα'
};

const STATUS_APPROVED = 'εγκεκριμενο';
const STATUS_DRAFT = 'προχειρο';
const YES = 'ναι';

const FEEDBACK_CATS = ['Λάθος στο περιεχόμενο', 'Τυπογραφικό', 'Δεν καταλαβαίνω την απάντηση', 'Άλλο'];
const FEEDBACK_HEADER = ['χρόνος', 'card_id', 'κατηγορία', 'σχόλιο', 'έκδοση_εφαρμογής', 'κατάσταση'];

// ------------------------------------------------------------
//  Web app: ανάγνωση καρτών
// ------------------------------------------------------------

function doGet(e) {
  const p = (e && e.parameter) || {};
  try {
    let mode = 'public';

    if (p.draft === '1') {
      const key = prop_('DRAFT_KEY');
      if (!key) return json_({ ok: false, error: 'Δεν έχει οριστεί DRAFT_KEY. Τρέξτε τη setupDraftKey() στον editor.' });
      if (String(p.key || '') !== key) return json_({ ok: false, error: 'Μη έγκυρο κλειδί πρόχειρων.' });
      mode = 'draft';
    } else if (p.code != null && String(p.code).trim() !== '') {
      if (!pilotCodeOk_(p.code)) return json_({ ok: false, error: 'Μη έγκυρος κωδικός πρόσβασης.', errorCode: 'bad_code' });
      mode = 'pilot';
    }

    if (mode !== 'draft' && p.nocache !== '1') {
      const cached = cacheGet_(CACHE_KEYS[mode]);
      if (cached) return text_(cached);
    }

    const out = JSON.stringify(buildPayload_(mode));
    if (mode !== 'draft') cachePut_(CACHE_KEYS[mode], out);
    return text_(out);

  } catch (err) {
    return json_({ ok: false, error: String((err && err.message) || err) });
  }
}

/** mode: 'public' | 'pilot' | 'draft' */
function buildPayload_(mode) {
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  const sh = ss.getSheetByName(CONFIG.SHEET_CARDS);
  if (!sh) throw new Error('Δεν βρέθηκε το φύλλο «' + CONFIG.SHEET_CARDS + '».');

  // getDisplayValues: όλα ως κείμενο, όπως φαίνονται στο Sheet (π.χ. σελίδα «60-61», «140, 142»).
  const values = sh.getDataRange().getDisplayValues();
  if (!values.length) throw new Error('Το φύλλο «' + CONFIG.SHEET_CARDS + '» είναι κενό.');

  const head = values[0].map(norm_);
  const col = {};
  Object.keys(COLUMNS).forEach(function (k) {
    const i = head.indexOf(norm_(COLUMNS[k]));
    if (i >= 0) col[k] = i;
  });
  const missing = REQUIRED.filter(function (k) { return col[k] == null; });
  if (missing.length) {
    throw new Error('Λείπουν στήλες από το φύλλο «' + CONFIG.SHEET_CARDS + '»: ' +
      missing.map(function (k) { return COLUMNS[k]; }).join(', '));
  }

  const get = function (row, k) { return col[k] == null ? '' : String(row[col[k]] == null ? '' : row[col[k]]).trim(); };
  const cards = [];
  const seen = {};
  const warnings = [];

  for (let r = 1; r < values.length; r++) {
    const row = values[r];
    const id = get(row, 'id');
    if (!id) continue;

    if (norm_(get(row, 'active')) !== YES) continue;
    const st = norm_(get(row, 'status'));
    const approved = st === STATUS_APPROVED;
    if (mode === 'draft') {
      if (!approved && st !== STATUS_DRAFT) continue;
    } else if (!approved) {
      continue;
    }
    if (mode === 'public' && norm_(get(row, 'sample')) !== YES) continue;

    if (seen[id]) { warnings.push('Διπλό id «' + id + '» (γραμμή ' + (r + 1) + '): αγνοήθηκε.'); continue; }
    seen[id] = true;

    const rawType = get(row, 'type');
    const type = TYPE_MAP[norm_(rawType)] || rawType;
    if (!TYPE_MAP[norm_(rawType)]) warnings.push(id + ': άγνωστος τύπος «' + rawType + '».');

    cards.push({
      id: id,
      grade: get(row, 'grade'),
      chapter: get(row, 'chapter'),
      section: get(row, 'section'),
      type: type,
      q: get(row, 'q'),
      a: get(row, 'a'),
      img: get(row, 'img'),
      page: get(row, 'page'),
      tags: get(row, 'tags').split(',').map(function (t) { return t.trim(); }).filter(String),
      source: get(row, 'source'),
      status: approved ? 'εγκεκριμένο' : 'πρόχειρο'
    });
  }

  const payload = {
    ok: true,
    version: CONFIG.VERSION,
    generated: new Date().toISOString(),
    access: mode,
    draft: mode === 'draft',
    count: cards.length,
    cards: cards
  };
  if (mode === 'draft') payload.warnings = warnings;
  return payload;
}

// ------------------------------------------------------------
//  Web app: αναφορές μαθητών
// ------------------------------------------------------------

function doPost(e) {
  try {
    let body;
    try { body = JSON.parse((e && e.postData && e.postData.contents) || '{}'); }
    catch (x) { return json_({ ok: false, error: 'Μη έγκυρο αίτημα.' }); }

    if (body.action !== 'feedback') return json_({ ok: false, error: 'Άγνωστη ενέργεια.' });
    if (!pilotCodeOk_(body.code)) return json_({ ok: false, error: 'Μη έγκυρος κωδικός πρόσβασης.', errorCode: 'bad_code' });

    const id = String(body.id || '').trim();
    if (!/^G_[A-ZΑ-Ω0-9]{1,4}_(DEF|B|IMG)_\d{1,3}$/.test(id)) return json_({ ok: false, error: 'Μη έγκυρη κάρτα.' });

    const cat = FEEDBACK_CATS.indexOf(String(body.cat || '')) >= 0 ? String(body.cat) : 'Άλλο';
    const text = String(body.text || '').replace(/\s+/g, ' ').trim().slice(0, CONFIG.FEEDBACK_MAX_CHARS);
    if (!text && cat === 'Άλλο') return json_({ ok: false, error: 'Γράψτε ένα σύντομο σχόλιο.' });
    const ver = String(body.app || '').slice(0, 20);

    if (!rateOk_()) return json_({ ok: false, error: 'Πολλές αναφορές αυτή την ώρα. Δοκιμάστε αργότερα.' });

    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      const sh = feedbackSheet_();
      sh.appendRow([new Date(), safeCell_(id), cat, safeCell_(text), safeCell_(ver), 'νέα']);
    } finally {
      lock.releaseLock();
    }
    return json_({ ok: true });

  } catch (err) {
    return json_({ ok: false, error: String((err && err.message) || err) });
  }
}

function feedbackSheet_() {
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  let sh = ss.getSheetByName(CONFIG.SHEET_FEEDBACK);
  if (!sh) {
    sh = ss.insertSheet(CONFIG.SHEET_FEEDBACK);
    sh.getRange(1, 1, 1, FEEDBACK_HEADER.length).setValues([FEEDBACK_HEADER]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.getRange('A:A').setNumberFormat('dd/mm/yyyy hh:mm');
    sh.setColumnWidth(4, 420);
  }
  return sh;
}

/** Όριο αναφορών ανά ώρα (κοινό για όλους, προστασία από κατάχρηση). */
function rateOk_() {
  const cache = CacheService.getScriptCache();
  const k = 'fb_rate_' + Utilities.formatDate(new Date(), 'Etc/UTC', 'yyyyMMddHH');
  const n = parseInt(cache.get(k) || '0', 10) + 1;
  cache.put(k, String(n), 3700);
  return n <= CONFIG.FEEDBACK_MAX_PER_HOUR;
}

/** Κείμενο που ξεκινά με = + - @ γράφεται ως κείμενο, όχι ως τύπος. */
function safeCell_(s) {
  s = String(s == null ? '' : s);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

// ------------------------------------------------------------
//  Βοηθητικές
// ------------------------------------------------------------

function prop_(k) { return PropertiesService.getScriptProperties().getProperty(k); }

function pilotCodeOk_(code) {
  const real = prop_('PILOT_CODE');
  if (!real) return false;
  return String(code == null ? '' : code).trim().toUpperCase() === real.trim().toUpperCase();
}

/** Περικοπή, πεζά, χωρίς τόνους/διαλυτικά. «Εγκεκριμένο » → «εγκεκριμενο». */
function norm_(s) {
  return String(s == null ? '' : s)
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .trim()
    .toLowerCase();
}

function text_(s) {
  return ContentService.createTextOutput(s).setMimeType(ContentService.MimeType.JSON);
}

function json_(obj) {
  return text_(JSON.stringify(obj));
}

/** Cache σε τμήματα, επειδή το CacheService δέχεται έως 100KB ανά τιμή. */
function cachePut_(key, str) {
  try {
    const cache = CacheService.getScriptCache();
    const n = Math.ceil(str.length / CONFIG.CACHE_CHUNK);
    const obj = {};
    for (let i = 0; i < n; i++) obj[key + '_' + i] = str.substr(i * CONFIG.CACHE_CHUNK, CONFIG.CACHE_CHUNK);
    obj[key + '_n'] = String(n);
    cache.putAll(obj, CONFIG.CACHE_SECONDS);
  } catch (e) {
    // Αν αποτύχει η cache, η εφαρμογή συνεχίζει κανονικά.
  }
}

function cacheGet_(key) {
  try {
    const cache = CacheService.getScriptCache();
    const n = parseInt(cache.get(key + '_n'), 10);
    if (!n) return null;
    const keys = [];
    for (let i = 0; i < n; i++) keys.push(key + '_' + i);
    const got = cache.getAll(keys);
    let s = '';
    for (let j = 0; j < keys.length; j++) {
      if (got[keys[j]] == null) return null;
      s += got[keys[j]];
    }
    return s;
  } catch (e) {
    return null;
  }
}

// ------------------------------------------------------------
//  Συναρτήσεις διαχείρισης (τρέχουν από τον editor)
// ------------------------------------------------------------

/** Δημιουργεί (ή αντικαθιστά) τον κοινό κωδικό πιλότου, π.χ. BIO-7KQM. */
function setupPilotCode() {
  const abc = 'ABCDEFGHJKMNPQRSTUVWXYZ23456789';   // χωρίς I, L, O, 0, 1
  let s = '';
  for (let i = 0; i < 4; i++) s += abc.charAt(Math.floor(Math.random() * abc.length));
  const code = 'BIO-' + s;
  PropertiesService.getScriptProperties().setProperty('PILOT_CODE', code);
  clearCardsCache();
  Logger.log('Νέος κωδικός πιλότου: ' + code);
  Logger.log('Σύνδεσμος για τους μαθητές: https://karyophyllis-edu.github.io/flashcards/?code=' + code);
}

/** Δημιουργεί (ή αντικαθιστά) το κλειδί πρόχειρων. */
function setupDraftKey() {
  const key = Utilities.getUuid().replace(/-/g, '').slice(0, 16);
  PropertiesService.getScriptProperties().setProperty('DRAFT_KEY', key);
  Logger.log('Νέο DRAFT_KEY: ' + key);
  Logger.log('Χρήση: <URL του HTML>?draft=1&key=' + key);
}

/** Αδειάζει την cache, ώστε η επόμενη κλήση να διαβάσει φρέσκα δεδομένα (π.χ. μετά από έγκριση κεφαλαίου). */
function clearCardsCache() {
  const cache = CacheService.getScriptCache();
  const keys = ['cards_v1_public_n'];
  for (let i = 0; i < 20; i++) keys.push('cards_v1_public_' + i);
  Object.keys(CACHE_KEYS).forEach(function (m) {
    keys.push(CACHE_KEYS[m] + '_n');
    for (let i = 0; i < 20; i++) keys.push(CACHE_KEYS[m] + '_' + i);
  });
  cache.removeAll(keys);
  Logger.log('Η cache καθαρίστηκε.');
}

/** Δοκιμή από τον editor: πόσες κάρτες επιστρέφει κάθε λειτουργία. */
function testEndpoints() {
  ['public', 'pilot', 'draft'].forEach(function (m) {
    const p = buildPayload_(m);
    const byCh = {};
    p.cards.forEach(function (c) { byCh[c.chapter] = (byCh[c.chapter] || 0) + 1; });
    Logger.log(m + ': ' + p.count + ' κάρτες ' + JSON.stringify(byCh));
  });
  Logger.log('PILOT_CODE ' + (prop_('PILOT_CODE') ? 'ορισμένος' : 'ΔΕΝ έχει οριστεί (τρέξτε setupPilotCode)'));
  Logger.log('DRAFT_KEY ' + (prop_('DRAFT_KEY') ? 'ορισμένο' : 'ΔΕΝ έχει οριστεί'));
}
