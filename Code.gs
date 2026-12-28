const SS = () => {
  const active = SpreadsheetApp.getActive();
  if (active) return active;
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty('SHEET_ID');
  if (!id) {
    id = SpreadsheetApp.create('School Management Data').getId();
    props.setProperty('SHEET_ID', id);
  }
  return SpreadsheetApp.openById(id);
};

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index').setTitle('School Management System')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/* প্রথমবার এডিটর থেকে একবার Run করুন */
function setup() {
  const db = load_();
  if (db.users.length) return;
  const pass = Utilities.getUuid().slice(0, 8);
  db.users.push(user_('admin', 'Admin', Session.getEffectiveUser().getEmail(), pass, 'admin'));
  save_(db);
  Logger.log('Admin ID: admin | Password: ' + pass);
}

function sheet_(ss, name) {
  name = name.replace(/[\[\]\*\?\/\\:]/g, '-').slice(0, 99);
  return ss.getSheetByName(name) || ss.insertSheet(name);
}
function readJ_(name) {
  const s = sheet_(SS(), name);
  const t = s.getLastRow() ? s.getRange(1, 1, s.getLastRow(), 1).getValues().join('') : '';
  return t ? JSON.parse(t) : null;
}
function writeJ_(name, obj) {
  const s = sheet_(SS(), name), parts = JSON.stringify(obj).match(/[\s\S]{1,40000}/g);
  s.clearContents();
  s.getRange(1, 1, parts.length, 1).setNumberFormat('@').setValues(parts.map(p => [p]));
}
const GEN = 'সাধারণ'; // subject ছাড়া Type 2-এর জন্য
function load_() {
  const db = Object.assign({users: [], terms: [], classes: [], sections: [], subjects: [], assign: [], sheets: {}, sites: [], sfields: ['Father', 'Mobile'], sassign: []}, readJ_('DB'));
  /* প্রতিটি evaluation-এ বিষয়প্রতি একটি নম্বর, আলাদা না দিলে সর্বোচ্চ 100 */
  db.typeNames = db.typeNames || [...new Set(Object.values(db.ev || {}).flat())];
  db.map = db.map || [];
  db.type2 = db.type2 || [];
  /* Admin-এর যোগ করা সংযোগ থেকে class-এর section, subject, evaluation ও type ঠিক হয় */
  db.ccfg = {}; db.csub = {};
  const ev = {}, put = (list, x) => { if (!list.includes(x)) list.push(x); };
  db.map.forEach(m => {
    if (!db.terms.includes(m.term) || !(m.sub === GEN ? db.type2 : db.typeNames).includes(m.type)) return;
    const c = db.ccfg[m.c] = db.ccfg[m.c] || {sections: [], subjects: [], evals: []};
    put(c.sections, m.sec); put(c.subjects, m.sub); put(c.evals, JSON.stringify([m.term, m.type]));
    const k = JSON.stringify([m.c, m.term, m.type]);
    put(db.csub[k] = db.csub[k] || [], m.sub);
    put(ev[m.term] = ev[m.term] || [], m.type);
  });
  db.types = db.terms.map(name => ({name, fields: (ev[name] || [...db.typeNames, ...db.type2]).map(n => ({name: n, max: 100}))}));
  return db;
}
function save_(db) { writeJ_('DB', db); }
function hash_(p, salt) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + p, Utilities.Charset.UTF_8));
}
function user_(id, name, email, pass, role) {
  const salt = Utilities.getUuid();
  return {id, name, email, role, salt, hash: hash_(pass, salt), first: true};
}
function need_(ok, msg) { if (!ok) throw new Error(msg); }
function limit_(key, max) {
  const c = CacheService.getScriptCache(), n = Number(c.get(key) || 0);
  need_(n < max, 'অনেকবার চেষ্টা হয়েছে, ১০ মিনিট পরে আসুন');
  c.put(key, String(n + 1), 600);
}
function safe_(v) { v = String(v == null ? '' : v); return /^[=+\-@]/.test(v) ? "'" + v : v; }
function book_(db, cls) { return db.sheets[cls] ? SpreadsheetApp.openByUrl(db.sheets[cls]) : SS(); }
function rows_(sh) { return sh.getLastRow() ? sh.getDataRange().getDisplayValues().slice(1) : []; }
function write_(sh, head, rows) {
  const all = [head, ...rows.map(r => r.map(safe_))];
  sh.clearContents();
  sh.getRange(1, 1, all.length, head.length).setNumberFormat('@').setValues(all);
}
const shead_ = db => ['Section', 'Roll', 'Name', ...db.sfields];
/* Column শিরোনাম ধরে পড়ে, তাই field বদলালেও পুরোনো তথ্য থাকে */
function students_(db, ss, cls) {
  const sh = sheet_(ss, 'Students_' + cls);
  const all = sh.getLastRow() ? sh.getDataRange().getDisplayValues() : [[]];
  const head = all[0];
  return {sh, head, list: all.slice(1).map(r => Object.fromEntries(head.map((k, i) => [k, r[i]])))};
}
const pick_ = (db, o) => shead_(db).map(k => o[k] || '');
function saveStudents_(db, st, list) {
  const head = [...new Set([...shead_(db), ...st.head.filter(String)])];
  write_(st.sh, head, list.map(o => head.map(k => o[k] || '')));
}
const MHEAD = ['Term', 'Type', 'Section', 'Subject', 'Roll', 'Name', 'Field', 'Marks', 'Teacher', 'Updated'];

/* class-এ evaluation/type টিক দেওয়া থাকলে শুধু সেগুলোই চলবে */
const uses_ = (db, cls, term, kind) => {
  const list = ((db.ccfg || {})[cls] || {}).evals || [];
  return !list.length || list.includes(JSON.stringify([term, kind]));
};
const has_ = (db, cls, term, kind, s) => {
  const list = (db.csub || {})[JSON.stringify([cls, term, kind])];
  return !list || list.includes(s);
};
/* প্রতি Class-Evaluation-Type-এর একটি tab, assign করা subject-গুলো column হিসেবে */
function cols_(db, cls, term, kind, sub) {
  const list = ((db.cols || {})[JSON.stringify([cls, term, kind])] || []).filter(c => sub === GEN && c.sub === GEN);
  if (list.length) return list.map(c => ({field: kind + '::' + c.id, name: c.name, max: c.max}));
  if (sub === GEN) return [];
  const own = (db.max || {})[JSON.stringify([cls, term, sub])] || {};
  return [{field: kind, name: '', max: own[kind] || 100}];
}
function sync_(db, cls, onlyTerm, onlyKind) {
  const ss = book_(db, cls);
  const marks = rows_(sheet_(ss, 'Marks_' + cls));
  const students = students_(db, ss, cls).list.sort((a, b) =>
    String(a.Section).localeCompare(b.Section) || Number(a.Roll) - Number(b.Roll));
  db.types.filter(t => !onlyTerm || t.name === onlyTerm).forEach(t => {
    t.fields.map(f => f.name).filter(k => (!onlyKind || k === onlyKind) && uses_(db, cls, t.name, k)).forEach(kind => {
      const rows = marks.filter(r => r[0] === t.name && (r[6] === kind || r[6].indexOf(kind + '::') === 0));
      const assigned = db.assign.filter(a => a.c === cls && (!a.term || a.term === t.name) && (!a.kind || a.kind === kind)).map(a => a.sub);
      const subs = [...new Set([...assigned, ...rows.map(r => r[3])])].filter(s => has_(db, cls, t.name, kind, s));
      const name = [cls, t.name, kind].join('_');
      if (!subs.length && !ss.getSheetByName(name)) return;
      const body = students.map(st => {
        let total = 0;
        const values = [];
        subs.forEach(s => cols_(db, cls, t.name, kind, s).forEach(c => {
          const m = rows.find(r => r[2] === st.Section && r[3] === s && String(r[4]) === st.Roll && r[6] === c.field);
          total += m ? Number(m[7]) || 0 : 0;
          values.push(m ? m[7] : '');
        }));
        return [st.Section, st.Roll, st.Name, ...values, ...(db.type2.includes(kind) ? [] : [total])];
      });
      write_(sheet_(ss, name), ['Section', 'Roll', 'Name', ...subs.flatMap(s => cols_(db, cls, t.name, kind, s).map(c => ((s === GEN && c.name ? '' : s + ' ') + c.name).trim())), ...(db.type2.includes(kind) ? [] : ['Total'])], body);
    });
  });
}

const skey_ = d => JSON.stringify([d.cls, d.sec, d.sub, d.term, d.kind]);
function locked_(db, d) {
  const st = (db.status || {})[skey_(d)], w = (db.window || {})[JSON.stringify([d.term, d.kind])];
  if (st === 'submitted') return 'Submit করা হয়েছে';
  if (st === 'unlocked' || !w) return '';
  return Date.now() < Date.parse(w.from) || Date.now() > Date.parse(w.to) ? 'নির্ধারিত সময়ের বাইরে' : '';
}

/* Class-এ section/subject ঠিক করা থাকলে তার বাইরে কিছু নেওয়া হবে না */
function allowed_(db, cls, key, value) {
  const c = (db.ccfg || {})[cls];
  need_(!c || !c[key].length || c[key].includes(value), cls + ' class-এ ' + value + ' যোগ করা নেই');
}

/* ---------- Fees ---------- */
const FHEAD = ['Date', 'Class', 'Section', 'Roll', 'Name', 'Purpose', 'Amount', 'TeacherId', 'ReceivedBy', 'Status'];
function feeLog_() {
  const sh = sheet_(SS(), 'FeeLog');
  if (!sh.getLastRow()) write_(sh, FHEAD, []);
  return sh;
}
const paid_ = () => rows_(feeLog_()).filter(r => r[9] === 'paid');
function feeTab_(db, cls) {
  const ss = book_(db, cls), list = db.fees || [];
  const paid = paid_().filter(r => r[1] === cls);
  const body = students_(db, ss, cls).list.map(s => {
    let total = 0;
    const cells = list.flatMap(p => {
      const r = paid.find(x => x[2] === s.Section && x[3] === s.Roll && x[5] === p);
      if (r) total += Number(r[6]);
      return r ? [r[6], r[8]] : ['', ''];
    });
    return [s.Section, s.Roll, s.Name, ...cells, total];
  });
  write_(sheet_(ss, 'Fees_' + cls), ['Section', 'Roll', 'Name', ...list.flatMap(p => [p, p + ' received by']), 'Total'], body);
}
function fees_(action, db, me, d) {
  const admin = me.role === 'admin', onlyAdmin = () => need_(admin, 'অনুমতি নেই');
  db.fees = db.fees || []; db.feeMax = db.feeMax || {}; db.feeView = db.feeView || [];
  const key = p => JSON.stringify([d.cls, p]);
  if (action === 'feeAdd' || action === 'feeDel') {
    onlyAdmin();
    const name = String(d.name || '').trim();
    need_(name && !['Section', 'Roll', 'Name', 'Total'].includes(name), 'Purpose-এর নাম দিন');
    db.fees = db.fees.filter(x => x !== name);
    if (action === 'feeAdd') db.fees.push(name);
    save_(db); db.classes.forEach(c => feeTab_(db, c)); return true;
  }
  if (action === 'feeMax') {
    onlyAdmin();
    need_(db.classes.includes(d.cls), 'ক্লাস বাছুন');
    db.fees.forEach(p => { const n = Number(d.vals[p]); if (n > 0) db.feeMax[key(p)] = n; else delete db.feeMax[key(p)]; });
    save_(db); feeTab_(db, d.cls); return true;
  }
  if (action === 'feeViewers') { onlyAdmin(); db.feeView = d.ids; save_(db); return true; }
  if (action === 'feeReport') {
    need_(admin || db.feeView.includes(me.id), 'Report দেখার অনুমতি নেই');
    return paid_().filter(r => (!d.from || r[0] >= d.from) && (!d.to || r[0] <= d.to) && (!d.cls || r[1] === d.cls) && (!d.teacher || r[7] === d.teacher));
  }
  if (action === 'feeSummary') {
    need_(admin || db.feeView.includes(me.id), 'Report দেখার অনুমতি নেই');
    const y = Number(d.year), m = ('0' + (Number(d.start) || 1)).slice(-2);
    need_(y > 2000, 'Session-এর বছর দিন');
    const all = paid_(), from = y + '-' + m + '-01', end = (y + 1) + '-' + m + '-01';
    const session = all.filter(r => r[0] >= from && r[0] < end);
    const dues = [];
    (d.cls ? [d.cls] : db.classes).forEach(c => students_(db, book_(db, c), c).list.forEach(s => {
      db.fees.forEach(p => {
        const max = db.feeMax[JSON.stringify([c, p])];
        if (!max) return;
        const got = all.filter(r => r[1] === c && r[2] === s.Section && r[3] === s.Roll && r[5] === p).reduce((a, r) => a + Number(r[6]), 0);
        if (got < max) dues.push([c, s.Section, s.Roll, s.Name, p, max, got, max - got]);
      });
    }));
    return {day: all.filter(r => r[0] === d.date), cls: session.filter(r => !d.cls || r[1] === d.cls), session, dues};
  }
  need_(db.classes.includes(d.cls), 'ক্লাস বাছুন');
  const students = students_(db, book_(db, d.cls), d.cls).list.filter(s => s.Section === d.sec);
  if (action === 'feeList') {
    return {students: students.map(s => [s.Roll, s.Name]), paid: paid_().filter(r => r[1] === d.cls && r[2] === d.sec)};
  }
  const st = students.find(s => s.Roll === d.roll);
  need_(st, 'Student পাওয়া যায়নি');
  const same = r => r[1] === d.cls && r[2] === d.sec && r[3] === d.roll && r[9] === 'paid';
  const sh = feeLog_(), all = rows_(sh);
  if (action === 'feeUnlock') {
    onlyAdmin();
    all.forEach((r, i) => { if (same(r) && r[5] === d.purpose) sh.getRange(i + 2, 10).setValue('unlocked'); });
  } else if (action === 'feePay') {
    need_(d.items.length, 'Purpose বাছুন');
    const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
    const seen = [];
    const rows = d.items.map(x => {
      const max = db.feeMax[key(x.p)], amount = Number(x.amount);
      need_(db.fees.includes(x.p) && max, x.p + ': এই class-এর fees ঠিক করা নেই');
      need_(amount > 0 && amount <= max, x.p + ': টাকা ১ থেকে ' + max + '-এর মধ্যে দিন');
      need_(!seen.includes(x.p) && !all.some(r => same(r) && r[5] === x.p), x.p + ' আগেই paid (locked)');
      seen.push(x.p);
      return [today, d.cls, d.sec, d.roll, st.Name, x.p, amount, me.id, me.name, 'paid'].map(safe_);
    });
    sh.getRange(sh.getLastRow() + 1, 1, rows.length, FHEAD.length).setNumberFormat('@').setValues(rows);
  } else need_(false, 'অজানা অনুরোধ');
  feeTab_(db, d.cls);
  return true;
}

function api(action, token, d) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return run_(action, token, d || {}); } finally { lock.releaseLock(); }
}

function run_(action, token, d) {
  const db = load_(), cache = CacheService.getScriptCache();
  const find = id => db.users.find(u => u.id === String(id).trim());

  if (action === 'login') {
    limit_('login_' + d.id, 8);
    const u = find(d.id);
    need_(u && u.hash === hash_(d.pass, u.salt), 'ID বা password ভুল');
    need_(u.role === d.role, u.role === 'admin' ? 'উপরে Admin Login বাছুন' : 'উপরে Teacher Login বাছুন');
    const t = Utilities.getUuid();
    cache.put('s_' + t, u.id, 21600);
    return {token: t};
  }
  if (action === 'forgot') {
    limit_('otp_' + d.id, 3);
    const u = find(d.id);
    if (u && u.role === 'admin' && u.email) {
      const code = String(parseInt(Utilities.getUuid().slice(0, 7), 16) % 900000 + 100000);
      cache.put('c_' + u.id, code, 600);
      MailApp.sendEmail(u.email, 'Password reset code', 'আপনার কোড: ' + code + ' (১০ মিনিট)');
    }
    return true;
  }
  if (action === 'reset') {
    limit_('try_' + d.id, 5);
    const u = find(d.id);
    need_(u && u.role === 'admin' && d.code && cache.get('c_' + u.id) === d.code, 'কোড ভুল বা মেয়াদ শেষ');
    need_(String(d.pass).length >= 8, 'Password কমপক্ষে ৮ অক্ষর');
    u.hash = hash_(d.pass, u.salt); u.first = false;
    cache.remove('c_' + u.id); save_(db);
    return true;
  }

  const me = find(cache.get('s_' + token));
  need_(me, 'আবার login করুন');
  const admin = me.role === 'admin';
  const onlyAdmin = () => need_(admin, 'অনুমতি নেই');
  const can = () => need_(admin || db.assign.some(a => a.t === me.id && a.c === d.cls && a.s === d.sec && a.sub === d.sub && (!a.term || a.term === d.term) && (!a.kind || a.kind === d.kind)), 'এই ক্লাস/বিষয়ে আপনার অনুমতি নেই');

  if (action === 'password') {
    need_(String(d.pass).length >= 8, 'Password কমপক্ষে ৮ অক্ষর');
    need_(hash_(d.pass, me.salt) !== me.hash, 'Default password বাদে নতুন password দিন');
    me.hash = hash_(d.pass, me.salt); me.first = false; save_(db);
    return true;
  }
  need_(!me.first, 'আগে password পরিবর্তন করুন');

  if (action.indexOf('fee') === 0) return fees_(action, db, me, d);
  if (action === 'state') {
    const report = admin || (db.feeView || []).includes(me.id);
    return {
      fees: db.fees || [], feeMax: db.feeMax || {}, feeView: admin ? db.feeView || [] : [], feeReport: report,
      feeTeachers: report ? db.users.map(u => ({id: u.id, name: u.name})) : [],
      me: {id: me.id, name: me.name, role: me.role},
      terms: db.terms, classes: db.classes, sections: db.sections, subjects: db.subjects, types: db.types.filter(t => db.terms.includes(t.name)), max: db.max || {}, csub: db.csub || {}, ccfg: db.ccfg || {}, typeNames: db.typeNames, cols: db.cols || {}, type2: db.type2, map: db.map, sfields: db.sfields, sassign: admin ? db.sassign : db.sassign.filter(a => a.t === me.id), window: db.window || {},
      assign: admin ? db.assign : db.assign.filter(a => a.t === me.id),
      teachers: admin ? db.users.filter(u => u.role === 'teacher').map(u => ({id: u.id, name: u.name, email: u.email})) : [],
      sites: db.sites.filter(s => admin || s.users.includes(me.id))
    };
  }
  if (action === 'add' || action === 'remove') {
    onlyAdmin();
    need_(['terms', 'classes', 'sections', 'subjects', 'types', 'assign', 'sites', 'sassign', 'typeNames', 'type2', 'map'].includes(d.list), 'ভুল তালিকা');
    const row = action === 'remove' ? db[d.list][d.index] : d.value;
    if (action === 'remove') db[d.list].splice(d.index, 1);
    else {
      need_(d.value, 'তথ্য দিন');
      if (d.list === 'sites') need_(/^https:\/\//.test(d.value.url), 'https:// লিংক দিন');
      if (d.list === 'assign' || d.list === 'sassign') allowed_(db, d.value.c, 'sections', d.value.s);
      if (d.list === 'assign') allowed_(db, d.value.c, 'subjects', d.value.sub);
      db[d.list].push(d.value);
    }
    save_(db);
    if ((d.list === 'assign' || d.list === 'map') && row) sync_(load_(), row.c);
    return true;
  }
  if (action === 'teacher') {
    onlyAdmin();
    need_(d.id && d.name && String(d.pass).length >= 6, 'ID, নাম, ৬+ অক্ষরের password দিন');
    need_(!find(d.id), 'এই ID আগে থেকেই আছে');
    db.users.push(user_(d.id.trim(), d.name, d.email, d.pass, 'teacher'));
    save_(db); return true;
  }
  if (action === 'teacherBulk') {
    onlyAdmin();
    let added = 0;
    const skipped = [];
    d.rows.forEach(r => {
      const [id, name, pass, email] = r.map(x => String(x || '').trim());
      if (!id || !name || String(pass).length < 6 || find(id)) return skipped.push(id || name || '?');
      db.users.push(user_(id, name, email, pass, 'teacher')); added++;
    });
    save_(db); return {added, skipped};
  }
  if (action === 'editTeacher' || action === 'delTeacher') {
    onlyAdmin();
    const u = find(d.id);
    need_(u && u.role === 'teacher', 'Teacher পাওয়া যায়নি');
    if (action === 'delTeacher') {
      db.users = db.users.filter(x => x !== u);
      db.assign = db.assign.filter(a => a.t !== u.id);
      db.sassign = db.sassign.filter(a => a.t !== u.id);
      db.feeView = (db.feeView || []).filter(i => i !== u.id);
      db.sites.forEach(s => s.users = s.users.filter(i => i !== u.id));
    } else {
      need_(d.name, 'নাম দিন');
      u.name = d.name; u.email = d.email;
      if (d.pass) { need_(d.pass.length >= 6, 'Password ৬+ অক্ষর'); u.hash = hash_(d.pass, u.salt); u.first = true; cache.remove('login_' + u.id); }
    }
    save_(db); return true;
  }
  if (action === 'window') {
    onlyAdmin();
    need_(db.terms.includes(d.term), 'Evaluation বাছুন');
    need_(db.types.some(t => t.name === d.term && t.fields.some(f => f.name === d.kind)), 'Type বাছুন');
    db.window = db.window || {};
    const k = JSON.stringify([d.term, d.kind]);
    if (!d.from && !d.to) delete db.window[k];
    else {
      need_(Date.parse(d.from) < Date.parse(d.to), 'শুরু ও শেষের সময় ঠিকভাবে দিন');
      db.window[k] = {from: d.from, to: d.to};
    }
    save_(db); return true;
  }
  if (action === 'unlock') {
    onlyAdmin();
    db.status = db.status || {};
    db.status[skey_(d)] = 'unlocked'; save_(db); return true;
  }
  if (action === 'term') {
    onlyAdmin();
    need_(d.name, 'Evaluation নাম দিন');
    if (!db.terms.includes(d.name)) db.terms.push(d.name);
    const names = [...new Set([...(db.ev[d.name] || []), ...d.types.map(x => String(x).trim()).filter(String)])];
    if (names.length) db.ev[d.name] = names;
    save_(db); return true;
  }
  if (action === 'delType') {
    onlyAdmin();
    db.ev[d.name] = (db.ev[d.name] || []).filter(x => x !== d.type);
    if (!db.ev[d.name].length) delete db.ev[d.name];
    save_(db); return true;
  }
  if (action === 'cols') {
    onlyAdmin();
    need_(db.classes.includes(d.cls) && db.terms.includes(d.term) && db.type2.includes(d.kind), 'Class, Evaluation ও Type 2 বাছুন');
    const list = d.cols.map(c => {
      const name = String(c.name).trim();
      need_(name, 'প্রতিটি column-এর নাম দিন');
      return {id: c.id || Utilities.getUuid().slice(0, 8), name, sub: GEN};
    });
    db.cols = db.cols || {};
    db.cols[JSON.stringify([d.cls, d.term, d.kind])] = list;
    save_(db); sync_(db, d.cls, d.term, d.kind);
    return true;
  }
  if (action === 'syncAll') {
    onlyAdmin();
    db.classes.forEach(c => sync_(db, c));
    return true;
  }
  if (action === 'addMap') {
    onlyAdmin();
    need_(db.classes.includes(d.c) && db.terms.includes(d.term) && (d.sub === GEN ? db.type2 : db.typeNames).includes(d.type) && d.sub && d.sec, 'সব বাছাই করুন');
    (d.sec === '*' ? db.sections : [d.sec]).forEach(sec => (d.sub === '*' ? db.subjects : [d.sub]).forEach(s => {
      const row = {c: d.c, term: d.term, type: d.type, sub: s, sec};
      if (!db.map.some(m => JSON.stringify(m) === JSON.stringify(row))) db.map.push(row);
    }));
    save_(db); sync_(load_(), d.c); return true;
  }
  if (action === 'classSetup') {
    onlyAdmin();
    need_(db.classes.includes(d.cls), 'ক্লাস বাছুন');
    db.ccfg = db.ccfg || {};
    db.ccfg[d.cls] = {sections: d.sections.filter(x => db.sections.includes(x)), subjects: d.subjects.filter(x => db.subjects.includes(x)),
      evals: d.evals.filter(x => db.types.some(t => t.fields.some(f => JSON.stringify([t.name, f.name]) === x)))};
    save_(db); return true;
  }
  if (action === 'classSubjects') {
    onlyAdmin();
    need_(db.classes.includes(d.cls) && db.types.some(t => t.name === d.type && t.fields.some(f => f.name === d.kind)), 'Class, Evaluation ও Type বাছুন');
    db.csub = db.csub || {};
    need_(uses_(db, d.cls, d.type, d.kind), 'এই class-এ এই evaluation/type নেই');
    const k = JSON.stringify([d.cls, d.type, d.kind]), list = d.subs.filter(s => db.subjects.includes(s));
    if (list.length) db.csub[k] = list; else delete db.csub[k];
    save_(db); return true;
  }
  if (action === 'setMax') {
    onlyAdmin();
    const type = db.types.find(t => t.name === d.type);
    need_(type && db.classes.includes(d.cls) && (db.subjects.includes(d.sub) || d.sub === GEN), 'Class, Evaluation, Subject বাছুন');
    db.max = db.max || {};
    const k = JSON.stringify([d.cls, d.term, d.sub]), vals = db.max[k] || {};
    type.fields.forEach(f => {
      if (!(f.name in d.vals)) return;
      const n = Number(d.vals[f.name]);
      if (n > 0) vals[f.name] = n; else delete vals[f.name];
    });
    db.max[k] = vals;
    save_(db); return true;
  }
  if (action === 'siteMap') {
    onlyAdmin();
    need_(db.sites[d.index], 'Website পাওয়া যায়নি');
    db.sites[d.index].map = d.map; save_(db); return true;
  }
  if (action === 'layout') { onlyAdmin(); return readJ_('Layout') || {}; }
  if (action === 'saveLayout') {
    onlyAdmin();
    need_(JSON.stringify(d).length < 1500000, 'Layout ফাইল অনেক বড়, ছোট ছবি দিন');
    writeJ_('Layout', d); return true;
  }
  if (action === 'sheet') {
    onlyAdmin();
    SpreadsheetApp.openByUrl(d.url);
    db.sheets[d.cls] = d.url; save_(db); return true;
  }
  const mayEdit = (c, s) => admin || db.sassign.some(a => a.t === me.id && a.c === c && a.s === s);
  if (action === 'students') {
    need_(db.classes.includes(d.cls), 'ক্লাস বাছুন');
    const st = students_(db, book_(db, d.cls), d.cls), map = {}, keys = shead_(db);
    st.list.forEach(o => map[o.Section + '|' + o.Roll] = o);
    let n = 0, skip = 0;
    String(d.text).split('\n').forEach(line => {
      const c = line.split(line.includes('\t') ? '\t' : ',').map(x => x.trim());
      if (!c[0] || !c[1] || !c[2] || c[0] === 'Section') return;
      allowed_(db, d.cls, 'sections', c[0]);
      need_(mayEdit(d.cls, c[0]), 'Section ' + c[0] + '-এ আপনার অনুমতি নেই');
      if (!admin && map[c[0] + '|' + c[1]]) { skip++; return; }
      const o = map[c[0] + '|' + c[1]] || {};
      keys.forEach((k, i) => { if (i < c.length) o[k] = c[i]; });
      map[c[0] + '|' + c[1]] = o; n++;
    });
    need_(n || skip, 'Section, Roll ও Name দিন');
    saveStudents_(db, st, Object.values(map));
    sync_(db, d.cls);
    return {n, skip};
  }
  if (action === 'delStudent') {
    onlyAdmin();
    need_(db.classes.includes(d.cls), 'ক্লাস বাছুন');
    const st = students_(db, book_(db, d.cls), d.cls);
    saveStudents_(db, st, st.list.filter(o => !(o.Section === d.sec && o.Roll === d.roll)));
    return true;
  }
  if (action === 'search') {
    const q = String(d.q || '').trim().toLowerCase(), out = [];
    need_(admin || q.length >= 3, 'নামের অন্তত ৩টি অক্ষর দিন');
    (d.cls ? [d.cls] : db.classes).forEach(c => students_(db, book_(db, c), c).list.forEach(o => {
      const r = pick_(db, o);
      if ((!d.sec || o.Section === d.sec) && (admin ? r.join(' ') : String(o.Name || '')).toLowerCase().includes(q)) out.push([c, ...r]);
    }));
    return out.slice(0, 200);
  }
  if (action === 'fields') {
    onlyAdmin();
    db.sfields = [...new Set(d.fields.map(x => String(x).trim()).filter(x => x && !['Section', 'Roll', 'Name'].includes(x)))];
    save_(db); return true;
  }
  if (action === 'entry') {
    can();
    const ss = book_(db, d.cls);
    return {
      status: (db.status || {})[skey_(d)] || '', locked: locked_(db, d),
      students: rows_(sheet_(ss, 'Students_' + d.cls)).filter(r => r[0] === d.sec),
      marks: rows_(sheet_(ss, 'Marks_' + d.cls)).filter(r => r[0] === d.term && r[1] === d.type && r[2] === d.sec && r[3] === d.sub)
    };
  }
  if (action === 'marks') {
    can();
    allowed_(db, d.cls, 'sections', d.sec);
    allowed_(db, d.cls, 'subjects', d.sub);
    need_(!db.ccfg[d.cls] || db.map.some(m => m.c === d.cls && m.term === d.term && m.type === d.kind && m.sub === d.sub && m.sec === d.sec), 'এই class-এ এই সংযোগটি যোগ করা নেই');
    const lock = locked_(db, d);
    need_(admin || !lock, 'Lock করা আছে: ' + lock);
    const type = db.types.find(t => t.name === d.type);
    need_(type && db.terms.includes(d.term), 'Evaluation বাছুন');
    need_(uses_(db, d.cls, d.term, d.kind), 'এই class-এ এই evaluation/type নেই');
    need_(has_(db, d.cls, d.term, d.kind, d.sub), 'এই class ও evaluation-এ subject-টি যোগ করা নেই');
    const ss = book_(db, d.cls), sh = sheet_(ss, 'Marks_' + d.cls), map = {};
    const key = r => JSON.stringify([r[0], r[1], r[2], r[3], r[4], r[6]]);
    rows_(sh).forEach(r => map[key(r)] = r);
    const cols = cols_(db, d.cls, d.term, d.kind, d.sub);
    d.rows.forEach(x => {
      const f = cols.find(c => c.field === x.field);
      need_(f && (d.sub === GEN ? String(x.value).length <= 500 : x.value === '' || (Number(x.value) >= 0 && Number(x.value) <= f.max)), 'রোল ' + x.roll + ': নম্বর ০ থেকে সর্বোচ্চের মধ্যে দিন');
      const r = [d.term, d.type, d.sec, d.sub, x.roll, x.name, x.field, x.value, me.id, new Date().toISOString()];
      map[key(r)] = r;
    });
    write_(sh, MHEAD, Object.values(map));
    sh.hideColumns(2);
    sync_(db, d.cls, d.term, d.kind);
    if (!admin) {
      db.status = db.status || {};
      const k = skey_(d);
      if (d.submit) db.status[k] = 'submitted';
      else if (db.status[k] !== 'unlocked') db.status[k] = 'draft';
      save_(db);
    }
    return true;
  }
  if (action === 'report') {
    onlyAdmin();
    const ss = book_(db, d.cls);
    return {
      rows: rows_(sheet_(ss, 'Marks_' + d.cls)).filter(r => r[0] === d.term && r[1] === d.term && r[2] === d.sec),
      students: students_(db, ss, d.cls).list.map(o => pick_(db, o)).filter(r => r[0] === d.sec)
    };
  }
  throw new Error('অজানা অনুরোধ');
}
