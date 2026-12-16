

/**
* Online Exam — Google Apps Script backend.
* Data lives in the Google Sheet this script is attached to:
* 
 "Exams" 
 : one row per exam (questions + answer key, hidden from students)
* 
 "Results" : one row per student submission
* 
 "Students": optional student profiles (roll + PIN)
* 
 "Settings": teacher photo
*/
var EXAM_HEADERS = ['id', 'title', 'subject', 'minutes', 'open', 'showResult', 'questions', 'created', 'shuffle', 'qpart2', 'qpart3', 'qpart4', 'qpart5', 'qpart6', 'qpart7', 'qpart8', 'neg', 'section', 'lock', 'subj', 'chapter'];
var CELL_MAX = 45000; // a Google Sheets cell holds at most 50,000 characters
var RESULT_HEADERS = ['time', 'examId', 'examTitle', 'name', 'roll', 'score', 'total', 'percent', 'answers', 'id', 'auto', 'manual', 'checked', 'away', 'note'];
function doGet(e) {
var page = (e && e.parameter && e.parameter.page === 'teacher') ? 'teacher' : 'student';
var bootJs = 'null';
try { bootJs = JSON.stringify(boot()).replace(/</g, '\\u003c').replace(/\u2028|\u2029/g, ''); } catch (err) {}
var html = INDEX_HTML.replace("'<?= page ?>'", "'" + page + "'").replace('window.__BOOT = null;', function () { return 'window.__BOOT = ' + bootJs + ';'; });
return HtmlService.createHtmlOutput(html).setTitle('Online Exam').addMetaTag('viewport', 'width=device-width, initial-scale=1').setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
/* ---------- sheet helpers ---------- */
function sheet_(name, headers) {

var ss = SpreadsheetApp.getActiveSpreadsheet();

var sh = ss.getSheetByName(name);

if (!sh) {



sh = ss.insertSheet(name);



sh.appendRow(headers);



sh.setFrozenRows(1);



sh.getRange(1, 1, 1, headers.length).setFontWeight('bold');

}

return sh;}
// Rows are read once per request; each page call is a fresh run.
var MEMO_ = {};
function rows_(name, headers) {

if (MEMO_[name]) return MEMO_[name];

var sh = sheet_(name, headers);

var values = sh.getDataRange().getValues();

var out = [];

for (var i = 1; i < values.length; i++) {



var o = { _row: i + 1 };



for (var j = 0; j < headers.length; j++) o[headers[j]] = values[i][j];



out.push(o);

}

MEMO_[name] = out;

return out;}/* short cache for what every visitor loads (site info, open exams, PDF list) */
// big lists (question bank, book questions) are saved in pieces, so they are cached too.
// One cache value holds ~100 KB and Bangla text takes 3 bytes a letter, so pieces are 30,000 letters.
var CHUNK_ = 30000, CHUNK_MAX_ = 120;function cacheGetBig_(c, key) {

var v = c.get(key);

if (!v) return null;

if (v.indexOf('#chunks:') !== 0) return v;

var n = Number(v.slice(8)) || 0, keys = [];

for (var i = 0; i < n; i++) keys.push(key + '#' + i);

var got = c.getAll(keys), s = '';

for (var j = 0; j < n; j++) { if (got[keys[j]] == null) return null; s += got[keys[j]]; }

return s;}function cachePutBig_(c, key, js, secs) {

if (js.length <= CHUNK_) { c.put(key, js, secs); return; }

var parts = {}, i = 0, pos = 0;

while (pos < js.length) {



var end = Math.min(pos + CHUNK_, js.length);



var cc = js.charCodeAt(end - 1); if (end < js.length && cc >= 0xD800 && cc <= 0xDBFF) end--; // never cut an emoji in half



parts[key + '#' + i] = js.slice(pos, end); pos = end; i++;



if (i > CHUNK_MAX_) return; // too big, skip

}

c.putAll(parts, secs);

c.put(key, '#chunks:' + i, secs);}function cached_(key, fn) {

var c = CacheService.getScriptCache(), v = null;

try { v = cacheGetBig_(c, key); } catch (err) {}

if (v) { try { return JSON.parse(v); } catch (err) {} }

var out = fn();

try { cachePutBig_(c, key, JSON.stringify(out), 21600); } catch (err) {}

return out;}
// Keeps the caches warm; run setupSpeed() once from the editor.
function warmUp() {

var t0 = Date.now();

try { getSite(); } catch (err) {}

try { listOpenExams(); } catch (err) {}

try { listPdfs(); } catch (err) {}

try { listCourses(); } catch (err) {}

var books = []; try { books = gbList() || []; } catch (err) {}

var counts = {}; try { counts = qbCounts() || {}; } catch (err) {}

Object.keys(counts).forEach(function (k) {



if (Date.now() - t0 > 240000) return; // stay well inside the time limit



var p = k.split('|');



try { qbList(p[0], p[1]); } catch (err) {}

});

books.forEach(function (b) { if (Date.now() - t0 > 270000) return; try { gbQs(b.id); } catch (err) {} });

return 'OK ' + Math.round((Date.now() - t0) / 1000) + 's';}function setupSpeed() {

ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'warmUp') ScriptApp.deleteTrigger(t); });

ScriptApp.newTrigger('warmUp').timeBased().everyMinutes(30).create();

return warmUp();}function bust_() {

RES_LITE_ = null;

SET_MEMO_ = null; delete MEMO_['Settings'];

MEMO_ = {};

try { CacheService.getScriptCache().removeAll(['pub_site', 'pub_exams', 'pub_pdfs', 'pub_courses', 'pub_emeta', 'set_all', 'qb_gen']); } catch (err) {}}
// One call when the student page opens.
function boot() {

return { site: getSite(), exams: listOpenExams() };}function parseExam_(r) {

var qs = [];

// each part is stored with a leading "~" so Sheets never reads it as a formula or number

var unwrap = function (v) { v = String(v == null ? '' : v); return v.charAt(0) === '~' ? v.slice(1) : v; };

var js = unwrap(r.questions);

for (var p = 2; p <= 8; p++) js += unwrap(r['qpart' + p]);

try { qs = JSON.parse(js || '[]'); } catch (err) { qs = []; }

return {



id: String(r.id),



title: String(r.title),



subject: String(r.subject || ''),



minutes: Number(r.minutes) || 0,



open: r.open === true || String(r.open).toUpperCase() === 'TRUE',



showResult: r.showResult === true || String(r.showResult).toUpperCase() === 'TRUE',



questions: qs,



created: r.created ? new Date(r.created).getTime() : 0,



shuffle: r.shuffle === true || String(r.shuffle).toUpperCase() === 'TRUE',



neg: Math.max(0, Number(r.neg) || 0),



section: String(r.section || ''),



subj: String(r.subj || ''),



chapter: String(r.chapter == null ? '' : r.chapter), // '' = not set, '0' = whole subject, '3' = chapter 3



lock: String(r.lock).toUpperCase() !== 'FALSE', // empty = locked (an answer can't be changed once ticked)



_row: r._row

};}function findExam_(id) {

var list = rows_('Exams', EXAM_HEADERS);

for (var i = 0; i < list.length; i++) if (String(list[i].id) === String(id)) return parseExam_(list[i]);

return null;}
// Student side: one exam from the fast cache.
function examFast_(id) {

id = String(id == null ? '' : id).slice(0, 40);

if (!id) return null;

var x = cached_('exf_' + qbGen_() + '_' + id, function () { return findExam_(id) || { missing: true }; });

return x && !x.missing ? x : null;}
// Results without the large answers column.
var RES_LITE_ = null;
function resultsLite_() {

if (RES_LITE_) return RES_LITE_;

if (MEMO_['Results']) return (RES_LITE_ = MEMO_['Results']);

var sh = sheet_('Results', RESULT_HEADERS), last = sh.getLastRow(), out = [];

if (last > 1) {



var a = sh.getRange(2, 1, last - 1, 8).getValues(), b = sh.getRange(2, 10, last - 1, 6).getValues();



for (var i = 0; i < a.length; i++) {





out.push({ _row: i + 2, time: a[i][0], examId: a[i][1], examTitle: a[i][2], name: a[i][3], roll: a[i][4], score: a[i][5], total: a[i][6], percent: a[i][7],







id: b[i][0], auto: b[i][1], manual: b[i][2], checked: b[i][3], away: b[i][4], note: b[i][5] });



}

}

return (RES_LITE_ = out);}function clean_(s, max) {

return String(s == null ? '' : s).trim().slice(0, max || 300);}
// Prevent values written to a cell from being interpreted as formulas.
function cell_(s, max) {

return clean_(s, max).replace(/^[=+\-@]+/, '').trim();}/* ---------- student API ---------- */function listOpenExams() { return cached_('pub_exams', listOpenExams_); }function listOpenExams_() {

return rows_('Exams', EXAM_HEADERS).map(parseExam_).filter(function (x) { return x.open; })



.map(function (x) {





var m = 0; x.questions.forEach(function (q) { m += Number(q.marks) || 1; });





return { id: x.id, title: x.title, subject: x.subject, minutes: x.minutes, count: x.questions.length, marks: m, neg: x.neg, section: x.section, subj: x.subj, lock: x.lock, chapter: x.chapter };



});}function getExam(id) {

var x = examFast_(id);

if (!x || !x.open) throw new Error('This exam is closed or not found.');

return {



id: x.id, title: x.title, subject: x.subject, minutes: x.minutes, shuffle: x.shuffle, neg: x.neg, lock: x.lock, section: x.section, subj: x.subj, chapter: x.chapter,



questions: x.questions.map(function (q) { return { q: q.q, opts: q.opts, type: q.type || 'mcq', marks: Number(q.marks) || 1 }; })

};}function submitExam(id, name, roll, answers, away, token) {

name = cell_(name, 80); roll = cell_(roll, 40);

if (!name || !roll) throw new Error('Name and roll are required.');

var who = verifyStudent_(roll, token);

if (who && who.name) name = cell_(who.name, 80);

var x = examFast_(id);

if (!x || !x.open) throw new Error('This exam is closed now.');

var ans = [], auto = 0, total = 0, hasWritten = false;



for (var k = 0; k < x.questions.length; k++) {





var q = x.questions[k], m = Number(q.marks) || 1, raw = answers ? answers[k] : null;





total += m;





if (q.type === 'written') {







hasWritten = true;







ans.push(clean_(raw, 5000));





} else {







var a = (raw != null && raw !== '') ? Number(raw) : -1;







ans.push(a);







if (a === Number(q.correct)) auto += m;







else if (a >= 0) auto -= x.neg; // negative marking for a wrong answer (blank = no cut)





}



}



auto = Math.round(auto * 100) / 100;



var pct = total ? Math.round(auto * 1000 / total) / 10 : 0;



var rid = Utilities.getUuid().slice(0, 12);



// short lock: only the duplicate check + the write (many students can submit at the same second)



var lock = LockService.getScriptLock();



if (!lock.tryLock(30000)) throw new Error('à¦¸à¦¾à¦°à§à¦­à¦¾à¦° à¦¬à§à¦¯à¦¸à§à¦¤, à§¨-à§© à¦¸à§‡à¦•à§‡à¦¨à§à¦¡ à¦ªà¦° à¦†à¦¬à¦¾à¦° Submit à¦šà¦¾à¦ªà§‹à¥¤ (Busy, please submit again.)');



try {





var sh = sheet_('Results', RESULT_HEADERS), last = sh.getLastRow();





if (last > 1) {







var ids = sh.getRange(2, 2, last - 1, 4).getValues(), rl = roll.toLowerCase(); // examId .. roll columns only







for (var i = 0; i < ids.length; i++) if (String(ids[i][0]) === x.id && String(ids[i][3]).toLowerCase() === rl) throw new Error('Roll ' + roll + ' has already submitted this exam.');





}





sh.appendRow([new Date(), x.id, x.title, name, roll, auto, total, pct, JSON.stringify(ans), rid, auto, '{}', !hasWritten, Math.max(0, Math.min(999, Number(away) || 0))]);



} finally { lock.releaseLock(); }



if (!hasWritten && getSetting_('autoGuard') === 'TRUE') { try { mailGuardian_(roll, name, x.title, auto, total, pct, 0, 0); } catch (err) {} }



if (!x.showResult) return { submitted: true, pending: hasWritten };



return {





submitted: true, score: auto, total: total, percent: pct, pending: hasWritten, neg: x.neg,





review: x.questions.map(function (q, n) {







return { q: q.q, opts: q.opts, type: q.type || 'mcq', marks: Number(q.marks) || 1, correct: q.type === 'written' ? null : Number(q.correct), chosen: ans[n], exp: String(q.exp || '') };





})



};}/* ---------- teacher API ---------- */function hasPassword() {

var props = PropertiesService.getScriptProperties();

return !!(props.getProperty('TEACHER_PWH') || props.getProperty('TEACHER_PW'));}
// Store only the salted password hash, never the plain password.
function pwHash_(pw) {

return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, secret_() + '|teacher|' + String(pw), Utilities.Charset.UTF_8));}function setPassword(pw) {

if (hasPassword()) throw new Error('Password is already set.');

if (!pw || String(pw).length < 4) throw new Error('Use at least 4 characters.');

PropertiesService.getScriptProperties().setProperty('TEACHER_PWH', pwHash_(pw));

return true;}function auth_(pw) {

pw = String(pw == null ? '' : pw);

var props = PropertiesService.getScriptProperties(), h = props.getProperty('TEACHER_PWH'), real = props.getProperty('TEACHER_PW');

var cache = CacheService.getScriptCache(), fails = Number(cache.get('tfail')) || 0;

if (fails >= 30) throw new Error('à¦…à¦¨à§‡à¦•à¦¬à¦¾à¦° à¦­à§à¦² à¦ªà¦¾à¦¸à¦“à¦¯à¦¼à¦¾à¦°à§à¦¡ à¦¦à§‡à¦“à¦¯à¦¼à¦¾ à¦¹à¦¯à¦¼à§‡à¦›à§‡à¥¤ à¦¨à¦¿à¦°à¦¾à¦ªà¦¤à§à¦¤à¦¾à¦° à¦œà¦¨à§à¦¯ à§§à§« à¦®à¦¿à¦¨à¦¿à¦Ÿ à¦ªà¦°à§‡ à¦†à¦¬à¦¾à¦° à¦šà§‡à¦·à§à¦Ÿà¦¾ à¦•à¦°à§à¦¨à¥¤');

// a plain TEACHER_PW typed into Script Properties wins: that is how a forgotten password is reset

var ok = real ? pw === real : (!!h && pwHash_(pw) === h);

if (!ok) { cache.put('tfail', String(fails + 1), 900); Utilities.sleep(700); throw new Error('Wrong password.'); }

if (real) { props.setProperty('TEACHER_PWH', pwHash_(pw)); props.deleteProperty('TEACHER_PW'); } // plain password â†’ hash}function changePassword(pw, newPw) {

auth_(pw);

newPw = String(newPw || '');

if (newPw.length < 6) throw new Error('à¦¨à¦¤à§à¦¨ à¦ªà¦¾à¦¸à¦“à¦¯à¦¼à¦¾à¦°à§à¦¡ à¦•à¦®à¦ªà¦•à§à¦·à§‡ à§¬ à¦…à¦•à§à¦·à¦°à§‡à¦° à¦¦à¦¿à¦¨à¥¤');

var props = PropertiesService.getScriptProperties();

props.setProperty('TEACHER_PWH', pwHash_(newPw)); props.deleteProperty('TEACHER_PW');

return true;}function teacherLogin(pw) { auth_(pw); return true; }function teacherData(pw) {

auth_(pw);

var exams = rows_('Exams', EXAM_HEADERS).map(parseExam_);

var results = rows_('Results', RESULT_HEADERS).map(function (r) {



var a = [], man = {};



try { a = JSON.parse(r.answers || '[]'); } catch (err) {}



try { man = JSON.parse(r.manual || '{}'); } catch (err) {}



return {





row: r._row, id: String(r.id || ''), time: r.time ? new Date(r.time).getTime() : 0, examId: String(r.examId),





name: String(r.name), roll: String(r.roll), score: Number(r.score), total: Number(r.total),





percent: Number(r.percent), answers: a, auto: r.auto === '' ? Number(r.score) : Number(r.auto), manual: man,





checked: r.checked === '' || r.checked === true || String(r.checked).toUpperCase() === 'TRUE',





away: Number(r.away) || 0, note: String(r.note || '')



};

});

exams.forEach(function (x) { delete x._row; });

studentSheet_();

var students = rows_('Students', STUDENT_HEADERS).map(function (r) { return publicStudent_(r); });

var set = settings_();

return { exams: exams, results: results, students: students, pdfs: listPdfs(), courses: allCourses_().map(function (c) { delete c._row; return c; }).reverse(), flags: flags_(set), blocked: blocked_(), requireProfile: set.requireProfile === 'TRUE',



aiOn: set.aiOn !== 'FALSE', aiKey: !!PropertiesService.getScriptProperties().getProperty('GEMINI_KEY'), sheetUrl: SpreadsheetApp.getActiveSpreadsheet().getUrl(), appUrl: ScriptApp.getService().getUrl() };}function saveExam(pw, exam) {

auth_(pw);

if (!exam || !cell_(exam.title)) throw new Error('Exam title is required.');

var qs = (exam.questions || []).map(function (q) {



var w = q.type === 'written';



var out = { q: clean_(q.q, 3000), type: w ? 'written' : 'mcq', marks: Math.max(0.5, Number(q.marks) || 1),





opts: w ? [] : (q.opts || []).map(function (o) { return clean_(o, 500); }), correct: w ? null : Number(q.correct) };



var exp = clean_(q.exp, 3000);



if (exp) out.exp = exp;



return out;

}).filter(function (q) { return q.q && (q.type === 'written' || q.opts.length >= 2); });

if (!qs.length) throw new Error('Add at least one question.');

var lock = LockService.getScriptLock();

lock.waitLock(20000);

try {



var sh = sheet_('Exams', EXAM_HEADERS);



var old = exam.id ? findExam_(exam.id) : null;



var id = old ? old.id : Utilities.getUuid().slice(0, 8);



var row = [id, cell_(exam.title, 150), cell_(exam.subject, 100), Math.max(0, Number(exam.minutes) || 0),





!!exam.open, exam.showResult !== false, '', old ? new Date(old.created || Date.now()) : new Date(), !!exam.shuffle];



var js = JSON.stringify(qs), parts = [];



for (var c = 0; c < js.length; c += CELL_MAX) parts.push(js.slice(c, c + CELL_MAX));



if (parts.length > 8) throw new Error('This exam is too big. Split it into two exams.');



row[6] = '~' + parts[0];



for (var p = 2; p <= 8; p++) row.push(parts[p - 1] ? '~' + parts[p - 1] : '');



row.push(Math.max(0, Math.min(100, Number(exam.neg) || 0)));



row.push(cell_(exam.section, 30));



row.push(exam.lock === false ? 'FALSE' : 'TRUE');



row.push(cell_(exam.subj, 30));



var chp = String(exam.chapter == null ? '' : exam.chapter).trim();



row.push(/^\d{1,2}$/.test(chp) ? chp : '');



for (var h = 17; h <= row.length; h++) if (String(sh.getRange(1, h).getValue()) !== EXAM_HEADERS[h - 1]) sh.getRange(1, h).setValue(EXAM_HEADERS[h - 1]).setFontWeight('bold');



if (old) sh.getRange(old._row, 1, 1, row.length).setValues([row]);



else sh.appendRow(row);



bust_();



return id;

} finally { lock.releaseLock(); }}function setExamOpen(pw, id, open) {

auth_(pw);

var x = findExam_(id);

if (!x) throw new Error('Exam not found.');

sheet_('Exams', EXAM_HEADERS).getRange(x._row, 5).setValue(!!open);

bust_();

return true;}function deleteExam(pw, id) {

auth_(pw);

var x = findExam_(id);

if (x) sheet_('Exams', EXAM_HEADERS).deleteRow(x._row);

bust_();

return true;}function deleteResult(pw, examId, roll) {

auth_(pw);

var sh = sheet_('Results', RESULT_HEADERS);

var res = rows_('Results', RESULT_HEADERS);

for (var i = res.length - 1; i >= 0; i--) {



if (String(res[i].examId) === String(examId) && String(res[i].roll) === String(roll)) sh.deleteRow(res[i]._row);

}

return true;}/* ---------- site profile (teacher name, about, contact) ---------- */var SITE_FIELDS = ['name', 'role', 'org', 'about', 'contact', 'phone', 'email', 'education', 'brand', 'whatsapp', 'aiName'];var LONG_FIELDS = { about: 1500, education: 1500 };var TEACHER_INFO = {

name: 'Nayem Shikh', phone: '01834995612', email: 'naeemislam1827@gmail.com',

education: 'Computer Science and Engineering (CSE)\nMawlana Bhashani Science and Technology University (MBSTU)'};function getSite() { return cached_('pub_site', getSite_); }function getSite_() {

var raw = PropertiesService.getScriptProperties().getProperty('SITE');

var s = {};

try { s = raw ? JSON.parse(raw) : {}; } catch (err) { s = {}; }

var saved = settings_(true);
SITE_FIELDS.forEach(function (k) {
if ((!s[k] || s[k] === '') && saved[k] != null && String(saved[k]) !== '') s[k] = String(saved[k]);
});

if (!raw) s = {



role: 'Teacher', org: 'SSC & HSC science',



about: 'Practice tests and model exams for my SSC and HSC students. Take the exam on time and check your result right after.', contact: ''

};

if (!s._v2) {



// one time: fill in the teacher's details (can be changed later from Teacher panel > My profile)



for (var k in TEACHER_INFO) s[k] = TEACHER_INFO[k];



s._v2 = true;



PropertiesService.getScriptProperties().setProperty('SITE', JSON.stringify(s));

}

var out = {};

SITE_FIELDS.forEach(function (k) { out[k] = String(s[k] || ''); });

if (!out.aiName) out.aiName = 'StudyPartner';

var set = settings_(true);

out.photo = set.photo == null ? DEFAULT_PHOTO : set.photo;

out.requireProfile = set.requireProfile === 'TRUE';

out.aiOn = set.aiOn !== 'FALSE' && !!PropertiesService.getScriptProperties().getProperty('GEMINI_KEY');

out.flags = flags_(set);

try { out.notices = set.notices ? JSON.parse(set.notices) : []; } catch (err) { out.notices = []; }

return out;
}
function saveSite(pw, site) {

auth_(pw);

var out = {};

SITE_FIELDS.forEach(function (k) { out[k] = clean_(site && site[k], LONG_FIELDS[k] || 150); });

out._v2 = true;

PropertiesService.getScriptProperties().setProperty('SITE', JSON.stringify(out));

// Keep profile settings in the database sheet as well as Script Properties.
// This makes them survive property/cache changes and deployment replacements.
for (var fk = 0; fk < SITE_FIELDS.length; fk++) setSetting_(SITE_FIELDS[fk], String(out[SITE_FIELDS[fk]] || ''));

bust_();

delete out._v2;

var ph = getSetting_('photo');

out.photo = ph == null ? DEFAULT_PHOTO : ph;

return out;
}

/* teacher photo: a small picture (made smaller in the browser) kept in the "Settings" sheet */
var SETTING_HEADERS = ['key', 'value'];
// settings are read on almost every call, so they are kept in the fast cache (cleared on every change)
var SET_MEMO_ = null;
function settings_(full) {

if (!full && SET_MEMO_) return SET_MEMO_;

var c = CacheService.getScriptCache();

if (!full) { var hit = c.get('set_all'); if (hit) { try { return (SET_MEMO_ = JSON.parse(hit)); } catch (err) {} } }

var out = {};

rows_('Settings', SETTING_HEADERS).forEach(function (r) { out[String(r.key)] = String(r.value == null ? '' : r.value); });

var lite = {}; Object.keys(out).forEach(function (k) { if (k !== 'photo') lite[k] = out[k]; }); // the photo is big; only the cached site info needs it

try { var js = JSON.stringify(lite); if (js.length < 95000) c.put('set_all', js, 21600); } catch (err) {}

SET_MEMO_ = lite;

return full ? out : lite;
}
function getSetting_(key) {

if (key === 'photo') { var f = settings_(true); return f.photo == null ? null : f.photo; }

var v = settings_()[key];

return v == null ? null : String(v || '');
}
function setSetting_(key, value) {

var sh = sheet_('Settings', SETTING_HEADERS), list = rows_('Settings', SETTING_HEADERS);

for (var i = 0; i < list.length; i++) if (String(list[i].key) === key) { sh.getRange(list[i]._row, 2).setValue(value); bust_(); return; }

sh.appendRow([key, value]);

bust_();
}
function savePhoto(pw, dataUrl) {

auth_(pw);

dataUrl = String(dataUrl || '');

if (dataUrl && !/^data:image\/(jpeg|png|webp);base64,[A-Za-z0-9+\/=]+$/.test(dataUrl)) throw new Error('This is not a picture.');

if (dataUrl.length > CELL_MAX) throw new Error('The picture is too big. Try another photo.');

setSetting_('photo', dataUrl);

return dataUrl;
}

/* ---------- student profiles (optional) ---------- */
var STUDENT_HEADERS = ['roll', 'name', 'cls', 'school', 'phone', 'pin', 'created', 'updated', 'gphone', 'gname', 'gemail', 'ok', 'avatar'];
// ok: '' = approved (old profiles too), 'PENDING' = waiting for the teacher, 'NO' = rejected
function stStatus_(r) { var v = String((r && r.ok) || '').toUpperCase(); return v === 'PENDING' ? 'pending' : v === 'NO' ? 'rejected' : 'ok'; }
function approvalOn_() { return getSetting_('approval') === 'TRUE'; }

var WAIT_MSG = 'Profile waiting for teacher approval.';
var REJECT_MSG = 'Teacher has not approved this profile.';
function studentSheet_() {

var ss = SpreadsheetApp.getActiveSpreadsheet();

var sh = ss.getSheetByName('Students');

if (!sh) {



sh = sheet_('Students', STUDENT_HEADERS);



sh.getRange(1, 1, sh.getMaxRows(), 6).setNumberFormat('@'); // keep 0 at the start of phone numbers and rolls

}

return sh;
}
function publicStudent_(r) {

return { roll: String(r.roll), name: String(r.name), cls: String(r.cls || ''), school: String(r.school || ''), phone: String(r.phone || ''),



gphone: String(r.gphone || ''), gname: String(r.gname || ''), gemail: String(r.gemail || ''), avatar: String(r.avatar || ''), created: r.created ? new Date(r.created).getTime() : 0, status: stStatus_(r) };
}
function pinHash_(roll, pin) {

var raw = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, 'oe:' + String(roll).toLowerCase() + ':' + String(pin), Utilities.Charset.UTF_8);

return raw.map(function (b) { return ('0' + (b & 255).toString(16)).slice(-2); }).join('');
}

// light copy of a student for token checks, kept in the cache (cleared when the profile changes)
function studentLite_(roll) {

roll = String(roll || '').toLowerCase(); if (!roll) return null;

var c = CacheService.getScriptCache(), k = 'stu_' + roll.slice(0, 200), hit = c.get(k);

if (hit) { try { var o = JSON.parse(hit); return o.none ? null : o; } catch (err) {} }

var r = findStudent_(roll), out = null;

if (r) { out = {}; STUDENT_HEADERS.forEach(function (h) { out[h] = r[h] instanceof Date ? r[h].getTime() : r[h]; }); }

try { c.put(k, JSON.stringify(out || { none: 1 }), 21600); } catch (err) {}

return out;
}
function stuBust_(roll) {
try { CacheService.getScriptCache().remove('stu_' + String(roll || '').toLowerCase().slice(0, 200)); } catch (err) {}
delete MEMO_['Students'];
}
function findStudent_(roll) {

studentSheet_();

roll = String(roll).toLowerCase();

var list = rows_('Students', STUDENT_HEADERS);

for (var i = 0; i < list.length; i++) if (String(list[i].roll).toLowerCase() === roll) return list[i];

return null;}function saveProfile(p) {

p = p || {};

var roll = cell_(p.roll, 40), name = cell_(p.name, 80), pin = String(p.pin || '');

if (!name || !roll) throw new Error('Name and roll are required.');

if (pin.length < 4) throw new Error('PIN must be at least 4 digits/letters.');

if (isBlocked_(roll)) throw new Error(BLOCK_MSG);

if (getSetting_('profiles') === 'FALSE' && !findStudent_(roll)) throw new Error('à¦¶à¦¿à¦•à§à¦·à¦• à¦à¦–à¦¨ à¦¨à¦¤à§à¦¨ à¦ªà§à¦°à§‹à¦«à¦¾à¦‡à¦² à¦¬à¦¾à¦¨à¦¾à¦¨à§‹ à¦¬à¦¨à§à¦§ à¦°à§‡à¦–à§‡à¦›à§‡à¦¨à¥¤');

var lock = LockService.getScriptLock();

lock.waitLock(20000);

try {



var sh = studentSheet_(), old = findStudent_(roll);



if (old) pinGuard_(roll);



if (old && String(old.pin) !== pinHash_(roll, p.oldPin || pin) && pinFail_(roll)) throw new Error('Roll ' + roll + ' already has a profile. Use the correct PIN, or ask your teacher.');



var row = [roll, name, cell_(p.cls, 80), cell_(p.school, 120), cell_(p.phone, 30), pinHash_(roll, pin), old ? old.created : new Date(), new Date(), cell_(p.gphone, 30), cell_(p.gname, 80), /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(String(p.gemail || '').trim()) ? cell_(p.gemail, 120) : '', old ? String(old.ok || '') : (approvalOn_() ? 'PENDING' : ''), (p.avatar != null ? cell_(p.avatar, 40) : (old ? String(old.avatar || '') : ''))];



if (String(sh.getRange(1, 12).getValue()) !== 'ok') sh.getRange(1, 12).setValue('ok').setFontWeight('bold');



if (String(sh.getRange(1, 13).getValue()) !== 'avatar') sh.getRange(1, 13).setValue('avatar').setFontWeight('bold');



if (String(sh.getRange(1, 11).getValue()) !== 'gemail') { sh.getRange(1, 9, 1, 3).setValues([['gphone', 'gname', 'gemail']]).setFontWeight('bold'); sh.getRange(2, 9, sh.getMaxRows() - 1, 1).setNumberFormat('@'); }



if (old) sh.getRange(old._row, 1, 1, row.length).setValues([row]);



else sh.appendRow(row);



var me = publicStudent_({ roll: row[0], name: row[1], cls: row[2], school: row[3], phone: row[4], created: row[6], gphone: row[8], gname: row[9], gemail: row[10], ok: row[11], avatar: row[12] });



stuBust_(roll);



me.token = token_(roll, row[5]);



return me;

} finally {
lock.releaseLock();
}
}

// someone guessing a PIN again and again is stopped for 15 minutes
function pinGuard_(roll) {
if ((Number(CacheService.getScriptCache().get('pfail_' + String(roll).toLowerCase())) || 0) >= 8) {
throw new Error('Too many wrong PIN attempts. Try again after 15 minutes or contact the teacher.');
}
}
function pinFail_(roll) {

var c = CacheService.getScriptCache(), k = 'pfail_' + String(roll).toLowerCase();

c.put(k, String((Number(c.get(k)) || 0) + 1), 900);

return true;}function loadProfile(roll, pin) {

roll = cell_(roll, 40);

pinGuard_(roll);

var r = findStudent_(roll);

if (!r || String(r.pin) !== pinHash_(roll, pin)) { pinFail_(roll); throw new Error('Roll or PIN is wrong.'); }

if (isBlocked_(roll)) throw new Error(BLOCK_MSG);

var me = publicStudent_(r);

me.token = token_(roll, r.pin);

return me;}// student picks/changes an avatar — quick save with their token (no PIN re-entry)function setAvatar(roll, token, avatar) {

roll = cell_(roll, 40);

if (!roll) throw new Error('Roll missing.');

var r = token ? studentLite_(roll) : null;

if (!r || String(token) !== token_(roll, r.pin)) throw new Error('Login first to save your avatar.');

if (isBlocked_(roll)) throw new Error(BLOCK_MSG);

var av = cell_(avatar, 40);

var lock = LockService.getScriptLock();

lock.waitLock(20000);

try {



var full = findStudent_(roll);



if (!full) throw new Error('Profile not found.');



var sh = studentSheet_();



if (String(sh.getRange(1, 13).getValue()) !== 'avatar') sh.getRange(1, 13).setValue('avatar').setFontWeight('bold');



sh.getRange(full._row, 13).setValue(av);



stuBust_(roll);



return { ok: true, avatar: av };

} finally { lock.releaseLock(); }}function deleteStudent(pw, roll) {

auth_(pw);

var r = findStudent_(roll);

if (r) studentSheet_().deleteRow(r._row);

stuBust_(roll);

return true;}/* ---------- hand marking for written answers ---------- */function setMarks(pw, id, manual) {

auth_(pw);

var lock = LockService.getScriptLock();

lock.waitLock(20000);

try {



var res = rows_('Results', RESULT_HEADERS), r = null;



for (var i = 0; i < res.length; i++) if (String(res[i].id) === String(id)) r = res[i];



if (!r) throw new Error('Result not found.');



var x = findExam_(r.examId);



if (!x) throw new Error('This exam was deleted.');



var man = {}, extra = 0;



x.questions.forEach(function (q, k) {





if (q.type !== 'written') return;





var m = Number(manual && manual[k]);





if (isNaN(m)) m = 0;





m = Math.max(0, Math.min(Number(q.marks) || 1, m));





man[k] = m; extra += m;



});



var auto = r.auto === '' ? Number(r.score) : Number(r.auto);



var score = Math.round((auto + extra) * 100) / 100, total = Number(r.total) || 0;



var pct = total ? Math.round(score * 1000 / total) / 10 : 0;



var sh = sheet_('Results', RESULT_HEADERS);



sh.getRange(r._row, 6, 1, 1).setValues([[score]]);



sh.getRange(r._row, 8, 1, 1).setValues([[pct]]);



sh.getRange(r._row, 12, 1, 2).setValues([[JSON.stringify(man), true]]);



return { score: score, percent: pct };

} finally { lock.releaseLock(); }}/* ---------- students look up their own marks ---------- */// a roll that has a profile shows its marks only to that student (or their guardian) with the PIN loginfunction canSee_(roll, token) {

if (isBlocked_(roll)) throw new Error(BLOCK_MSG);

var st = studentLite_(roll);

if (st && String(token || '') !== token_(roll, st.pin)) throw new Error('à¦à¦‡ à¦°à§‹à¦²à§‡à¦° à¦ªà§à¦°à§‹à¦«à¦¾à¦‡à¦² à¦†à¦›à§‡à¥¤ à¦¨à¦¿à¦œà§‡à¦° à¦°à§‡à¦œà¦¾à¦²à§à¦Ÿ à¦¦à§‡à¦–à¦¤à§‡ ðŸ‘¤ Profile à¦ à¦°à§‹à¦² + PIN à¦¦à¦¿à¦¯à¦¼à§‡ à¦²à¦—à¦‡à¦¨ à¦•à¦°à§‹à¥¤ (Results are private: log in first.)');}// rank of every checked result inside its exam: { resultId: [rank, of] }function ranks_() {

var by = {};

resultsLite_().forEach(function (r) {



if (!(r.checked === '' || r.checked === true || String(r.checked).toUpperCase() === 'TRUE')) return;



(by[String(r.examId)] = by[String(r.examId)] || []).push(r);

});

var out = {};

Object.keys(by).forEach(function (k) {



var list = by[k];



list.sort(function (a, b) { return Number(b.score) - Number(a.score); });



var rank = 0, prev = null;



list.forEach(function (r, i) { var sc = Number(r.score); if (sc !== prev) { rank = i + 1; prev = sc; } out[String(r.id)] = [rank, list.length]; });

});

return out;}function getMyResults(roll, token) {

roll = cell_(roll, 40);

if (!roll) throw new Error('Write your roll first.');

canSee_(roll, token);

return myResults_(roll);}// ---- StudyPartner AI: compile a student's real study record (marks, subjects, activity) ----function studentStudySummary_(roll) {

roll = String(roll || '').toLowerCase();

if (!roll) return null;

var stime = studyTimeOf_(roll); // study-time (minutes) from the Study sheet

var res = myResults_(roll, true); // all checked results, real records only

var done = res.filter(function (r) { return r.checked; });

if (!done.length) return { none: true, exams: 0, studyMin: stime.totalMin, todayMin: stime.todayMin, studying: stime.studying };

var sum = 0, bySub = {}, last = 0, lowest = null, highest = null;

done.forEach(function (r) {



sum += r.percent;



if (r.time > last) last = r.time;



var s = r.subj || 'other';



(bySub[s] = bySub[s] || { sum: 0, n: 0 });



bySub[s].sum += r.percent; bySub[s].n++;



if (lowest === null || r.percent < lowest.percent) lowest = r;



if (highest === null || r.percent > highest.percent) highest = r;

});

var subs = Object.keys(bySub).map(function (s) { return { subj: s, avg: Math.round(bySub[s].sum / bySub[s].n), n: bySub[s].n }; });

subs.sort(function (a, b) { return a.avg - b.avg; });

var recent = done.slice(0, 5); // myResults_ is newest-first

var daysIdle = last ? Math.floor((Date.now() - last) / 86400000) : 999;

return {



none: false,



exams: done.length,



avg: Math.round(sum / done.length),



weak: subs.slice(0, 2), 
 
 
 // weakest subjects



strong: subs.length ? subs[subs.length - 1] : null,



recent: recent.map(function (r) { return { t: r.examTitle, subj: r.subj, pct: r.percent, rank: r.rank, of: r.of }; }),



lastDays: daysIdle,



lowest: lowest ? { t: lowest.examTitle, pct: lowest.percent } : null,



highest: highest ? { t: highest.examTitle, pct: highest.percent } : null,



studyMin: stime.totalMin, todayMin: stime.todayMin, studying: stime.studying

};}// student-facing: the StudyPartner "check-in" report (real records). Used for proactive nudges.function getStudyReport(roll, token) {

roll = cell_(roll, 40);

if (!roll) throw new Error('Roll missing.');

canSee_(roll, token);

return studentStudySummary_(roll) || { none: true, exams: 0 };}function studySummaryText_(roll) {

var s = studentStudySummary_(roll);

if (!s) return '';

var timeLine = function (x) { var p = ''; if (x.studyMin) p += '- à¦ªà¦¡à¦¼à¦¾à¦° à¦¸à¦®à¦¯à¦¼: à¦®à§‹à¦Ÿ ' + Math.floor(x.studyMin / 60) + ' à¦˜à¦£à§à¦Ÿà¦¾ ' + (x.studyMin % 60) + ' à¦®à¦¿à¦¨à¦¿à¦Ÿ, à¦†à¦œ ' + (x.todayMin || 0) + ' à¦®à¦¿à¦¨à¦¿à¦Ÿ' + (x.studying ? ' (à¦à¦–à¦¨ à¦ªà¦¡à¦¼à¦›à§‡)' : '') + '\n'; return p; };

if (s.none) return 'Student record: à¦à¦‡ student à¦à¦–à¦¨à§‹ à¦•à§‹à¦¨à§‹ à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦¦à§‡à¦¯à¦¼à¦¨à¦¿ (no exams taken yet).' + (s.studyMin ? ' à¦¤à¦¬à§‡ à¦ªà¦¡à¦¼à¦¾à¦° à¦¸à¦®à¦¯à¦¼ à¦†à¦›à§‡:\n' + timeLine(s) : ' à¦“à¦•à§‡ à¦ªà§à¦°à¦¥à¦® à¦ªà¦°à§€à¦•à§à¦·à¦¾/à¦ªà§à¦°à§à¦¯à¦¾à¦•à¦Ÿà¦¿à¦¸ à¦¶à§à¦°à§ à¦•à¦°à¦¤à§‡ à¦‰à§Žà¦¸à¦¾à¦¹ à¦¦à¦¾à¦“à¥¤');

var t = 'Student study record (real data, use it to personalise your advice):\n';

t += '- à¦®à§‹à¦Ÿ à¦ªà¦°à§€à¦•à§à¦·à¦¾: ' + s.exams + ', à¦—à¦¡à¦¼ à¦¨à¦®à§à¦¬à¦°: ' + s.avg + '%\n';

t += timeLine(s);

if (s.weak && s.weak.length) t += '- à¦¦à§à¦°à§à¦¬à¦² à¦¬à¦¿à¦·à¦¯à¦¼: ' + s.weak.map(function (w) { return w.subj + ' (' + w.avg + '%)'; }).join(', ') + '\n';

if (s.strong) t += '- à¦­à¦¾à¦²à§‹ à¦¬à¦¿à¦·à¦¯à¦¼: ' + s.strong.subj + ' (' + s.strong.avg + '%)\n';

if (s.recent && s.recent.length) t += '- à¦¸à¦¾à¦®à§à¦ªà§à¦°à¦¤à¦¿à¦•: ' + s.recent.map(function (r) { return r.t + ' ' + r.pct + '%'; }).join('; ') + '\n';

t += '- à¦¶à§‡à¦· à¦ªà¦°à§€à¦•à§à¦·à¦¾à¦° à¦ªà¦° ' + s.lastDays + ' à¦¦à¦¿à¦¨ à¦¹à¦¯à¦¼à§‡à¦›à§‡' + (s.lastDays >= 3 ? ' (à¦…à¦¨à§‡à¦•à¦¦à¦¿à¦¨ à¦ªà¦¡à¦¼à¦›à§‡ à¦¨à¦¾ — à¦ªà¦¡à¦¼à¦¤à§‡ à¦‰à§Žà¦¸à¦¾à¦¹ à¦¦à¦¾à¦“)' : '') + '\n';

return t;}function examMeta_() {

return cached_('pub_emeta', function () {



var o = {};



rows_('Exams', EXAM_HEADERS).forEach(function (r) {





o[String(r.id)] = { title: String(r.title), section: String(r.section || ''), subj: String(r.subj || ''),







showResult: r.showResult === true || String(r.showResult).toUpperCase() === 'TRUE' };



});



return o;

});}function myResults_(roll, all) {

roll = String(roll).toLowerCase();

var rk = ranks_();

var exams = examMeta_();

return resultsLite_().filter(function (r) {



var x = exams[String(r.examId)];



return String(r.roll).toLowerCase() === roll && x && (all || x.showResult);

}).map(function (r) {



var checked = r.checked === '' || r.checked === true || String(r.checked).toUpperCase() === 'TRUE';



var x = exams[String(r.examId)], k = rk[String(r.id)] || [0, 0];



return { id: String(r.id || ''), examTitle: String(r.examTitle), name: String(r.name), score: Number(r.score), total: Number(r.total),





percent: Number(r.percent), checked: checked, note: String(r.note || ''), time: r.time ? new Date(r.time).getTime() : 0,





section: x.section, subj: x.subj, rank: k[0], of: k[1] };

}).reverse();}/* ---------- who may take exams: block list + "only registered students" ---------- */var BLOCK_MSG = 'à¦à¦‡ à¦°à§‹à¦² à¦¶à¦¿à¦•à§à¦·à¦• block à¦•à¦°à§‡ à¦°à§‡à¦–à§‡à¦›à§‡à¦¨à¥¤ à¦¶à¦¿à¦•à§à¦·à¦•à§‡à¦° à¦¸à¦¾à¦¥à§‡ à¦¯à§‹à¦—à¦¾à¦¯à§‹à¦— à¦•à¦°à§‹à¥¤ (This roll is blocked by your teacher.)';function blocked_() {

var raw = getSetting_('blocked');

try { return raw ? JSON.parse(raw) : []; } catch (err) { return []; }}function isBlocked_(roll) {

return blocked_().indexOf(String(roll).trim().toLowerCase()) >= 0;}function secret_() {

var props = PropertiesService.getScriptProperties(), s = props.getProperty('SECRET');

if (!s) { s = Utilities.getUuid() + Utilities.getUuid(); props.setProperty('SECRET', s); }

return s;}function token_(roll, storedPin) {

return pinHash_(roll, secret_() + ':' + storedPin);}/* ========== à¦ªà¦¡à¦¼à¦¾à¦° à¦¹à¦¿à¦¸à¦¾à¦¬ (study-time) + à¦à¦•à¦¸à¦¾à¦¥à§‡ à¦ªà¦¡à¦¼à¦¿ (study-together) + Ping ========== */var STUDY_HEADERS = ['roll', 'total', 'dayKey', 'daySec', 'lastBeat', 'updated'];var PING_HEADERS = ['to', 'fromName', 'time'];function studyDayKey_() { return Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Dhaka', 'yyyy-MM-dd'); }function findStudyRow_(sh, roll) {

roll = String(roll).toLowerCase();

if (sh.getLastRow() < 2) return null;

var c = sh.getRange(2, 1, sh.getLastRow() - 1, 1).createTextFinder(roll).matchEntireCell(true).findNext();

return c ? c.getRow() : null;}// a student logs some study seconds (called every ~minute while studying)function studyBeat(roll, token, secs) {

roll = cell_(roll, 40); if (!roll) throw new Error('Roll missing.');

canSee_(roll, token);

secs = Math.max(0, Math.min(600, Math.round(Number(secs) || 0)));

var today = studyDayKey_(), now = Date.now(), total = secs, daySec = secs;

// lock is best-effort: if many students write at once, skip this beat (the next one catches up) instead of making the student wait

var lock = LockService.getScriptLock();

if (!lock.tryLock(6000)) return { skipped: true, total: 0, today: 0, totalMin: 0, todayMin: 0 };

try {



var sh = sheet_('Study', STUDY_HEADERS), rw = findStudyRow_(sh, roll);



if (rw) {





var v = sh.getRange(rw, 2, 1, 4).getValues()[0];





total = (Number(v[0]) || 0) + secs;





daySec = (String(v[1]) === today ? (Number(v[2]) || 0) : 0) + secs;





sh.getRange(rw, 2, 1, 5).setValues([[total, today, daySec, now, new Date()]]);



} else { sh.appendRow([String(roll).toLowerCase(), total, today, daySec, now, new Date()]); }

} finally { lock.releaseLock(); }

delete MEMO_['Study']; try { CacheService.getScriptCache().remove('matescache'); } catch (e) {}

return { total: total, today: daySec, totalMin: Math.round(total / 60), todayMin: Math.round(daySec / 60) };}// one student's study-time totals (for the AI report + own card)function studyTimeOf_(roll) {

roll = String(roll || '').toLowerCase(); if (!roll) return { totalMin: 0, todayMin: 0, studying: false };

var hit = null; rows_('Study', STUDY_HEADERS).forEach(function (r) { if (String(r.roll).toLowerCase() === roll) hit = r; });

if (!hit) return { totalMin: 0, todayMin: 0, studying: false };

var today = studyDayKey_(), now = Date.now();

return { totalMin: Math.round((Number(hit.total) || 0) / 60), todayMin: Math.round((String(hit.dayKey) === today ? (Number(hit.daySec) || 0) : 0) / 60),



studying: hit.lastBeat && (now - Number(hit.lastBeat) < 180000), lastBeat: Number(hit.lastBeat) || 0 };}// the "à¦à¦•à¦¸à¦¾à¦¥à§‡ à¦ªà¦¡à¦¼à¦¿" list: classmates with avatar, name, total study time, studying-now + my pingsfunction studyMates(roll, token) {

roll = cell_(roll, 40); if (!roll) throw new Error('Roll missing.');

canSee_(roll, token);

if (getSetting_('matesOn') === 'FALSE') return { on: false, list: [], pings: [] };

var c = CacheService.getScriptCache(), now = Date.now(), list = null;

try { var h = c.get('matescache'); if (h) list = JSON.parse(h); } catch (e) {}

if (!list) {



var study = {}; rows_('Study', STUDY_HEADERS).forEach(function (s) { study[String(s.roll).toLowerCase()] = s; });



var today = studyDayKey_();



list = rows_('Students', STUDENT_HEADERS).map(function (r) {





var s = study[String(r.roll).toLowerCase()] || {}, total = Number(s.total) || 0, lb = Number(s.lastBeat) || 0;





return { roll: String(r.roll), name: String(r.name), avatar: String(r.avatar || ''), min: Math.round(total / 60),







todayMin: Math.round((String(s.dayKey) === today ? (Number(s.daySec) || 0) : 0) / 60), lb: lb };



}).filter(function (x) { return x.min > 0 || x.lb; });



list.sort(function (a, b) { return (b.min - a.min); });



list = list.slice(0, 80);



try { c.put('matescache', JSON.stringify(list), 20); } catch (e) {}

}

var me = String(roll).toLowerCase();

var out = list.map(function (x) { return { roll: x.roll, name: x.name, avatar: x.avatar, min: x.min, todayMin: x.todayMin, studying: x.lb && (now - x.lb < 180000), me: String(x.roll).toLowerCase() === me }; });

return { on: true, list: out, pings: takePings_(roll) };}// nudge another student to studyfunction studyPing(roll, token, toRoll) {

roll = cell_(roll, 40); toRoll = cell_(toRoll, 40);

if (!roll || !toRoll) throw new Error('Roll missing.');

canSee_(roll, token);

if (getSetting_('matesOn') === 'FALSE') throw new Error('à¦à¦‡ à¦¸à§à¦¬à¦¿à¦§à¦¾ à¦à¦–à¦¨ à¦¬à¦¨à§à¦§à¥¤');

if (String(toRoll).toLowerCase() === String(roll).toLowerCase()) throw new Error('à¦¨à¦¿à¦œà§‡à¦•à§‡ Ping à¦•à¦°à¦¾ à¦¯à¦¾à¦¯à¦¼ à¦¨à¦¾à¥¤');

var me = studentLite_(roll), nm = me ? String(me.name || '') : '';

sheet_('Pings', PING_HEADERS).appendRow([String(toRoll).toLowerCase(), nm || 'à¦à¦•à¦œà¦¨ à¦¬à¦¨à§à¦§à§', new Date()]);

delete MEMO_['Pings'];

return true;}// read + clear the pings waiting for one studentfunction takePings_(roll) {

roll = String(roll).toLowerCase();

var rows = rows_('Pings', PING_HEADERS), mine = rows.filter(function (r) { return String(r.to).toLowerCase() === roll; });

if (!mine.length) return [];

var sh = sheet_('Pings', PING_HEADERS);

mine.map(function (r) { return r._row; }).sort(function (a, b) { return b - a; }).forEach(function (rw) { sh.deleteRow(rw); });

delete MEMO_['Pings'];

var names = {}; mine.forEach(function (r) { names[String(r.fromName || 'à¦à¦•à¦œà¦¨ à¦¬à¦¨à§à¦§à§')] = 1; });

return Object.keys(names).map(function (n) { return { name: n }; });}// returns the student's profile when the token is valid, null otherwise; throws when the student may not take examsfunction verifyStudent_(roll, token) {

if (isBlocked_(roll)) throw new Error(BLOCK_MSG);

var r = token ? studentLite_(roll) : null;

var ok = r && String(token) === token_(roll, r.pin);

if (ok && approvalOn_()) { var stt = stStatus_(r); if (stt === 'pending') throw new Error(WAIT_MSG); if (stt === 'rejected') throw new Error(REJECT_MSG); }

if (!ok && (getSetting_('requireProfile') === 'TRUE' || approvalOn_())) throw new Error('à¦¶à§à¦§à§ à¦ªà§à¦°à§‹à¦«à¦¾à¦‡à¦²-à¦•à¦°à¦¾ student à¦°à¦¾ à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦¦à¦¿à¦¤à§‡ à¦ªà¦¾à¦°à¦¬à§‡à¥¤ à¦†à¦—à§‡ ðŸ‘¤ Profile à¦¥à§‡à¦•à§‡ à¦ªà§à¦°à§‹à¦«à¦¾à¦‡à¦² à¦¬à¦¾à¦¨à¦¾à¦“ (roll + PIN) à¦¬à¦¾ à¦²à¦—à¦‡à¦¨ à¦•à¦°à§‹à¥¤');

return ok ? publicStudent_(r) : null;}function checkStudent(roll, token) {

roll = cell_(roll, 40);

if (!roll) throw new Error('Write your roll first.');

if (isBlocked_(roll)) return { ok: true, blocked: true, status: 'blocked', name: '', msg: BLOCK_MSG };

var r = token ? studentLite_(roll) : null;

if (r && String(token) === token_(roll, r.pin) && !isBlocked_(roll)) return { ok: true, name: String(r.name), status: approvalOn_() ? stStatus_(r) : 'ok' };

var who = verifyStudent_(roll, token);

return { ok: true, name: who ? who.name : '', status: 'ok' };}function setBlocked(pw, roll, block) {

auth_(pw);

roll = String(roll || '').trim().toLowerCase();

if (!roll) throw new Error('Roll is empty.');

var list = blocked_().filter(function (r) { return r !== roll; });

if (block) list.push(roll);

setSetting_('blocked', JSON.stringify(list));

return list;}function setAccess(pw, opts) {

auth_(pw);

opts = opts || {};

if ('requireProfile' in opts) setSetting_('requireProfile', opts.requireProfile ? 'TRUE' : 'FALSE');

if ('aiOn' in opts) setSetting_('aiOn', opts.aiOn ? 'TRUE' : 'FALSE');

['approval', 'qbOn', 'pdfOn', 'autoExp', 'stuGen', 'aiChat', 'profiles', 'autoGuard', 'courseOn', 'engOn', 'studyOn', 'guardOn', 'homeChat', 'matesOn'].forEach(function (k) { if (k in opts) setSetting_(k, opts[k] ? 'TRUE' : 'FALSE'); });

if ('sections' in opts) setSetting_('sections', (opts.sections || []).map(function (x) { return cell_(x, 20); }).join(','));

return true;}// site switches the teacher controls (empty = on)function flags_(set) {

var on = function (k) { return set[k] !== 'FALSE'; };

return { qbOn: on('qbOn'), pdfOn: on('pdfOn'), autoExp: on('autoExp'), stuGen: on('stuGen'), aiChat: on('aiChat'), profiles: on('profiles'),



autoGuard: set.autoGuard === 'TRUE', approval: set.approval === 'TRUE', courseOn: on('courseOn'), engOn: on('engOn'), studyOn: on('studyOn'), guardOn: on('guardOn'), homeChat: on('homeChat'),



matesOn: on('matesOn'),



sections: set.sections ? String(set.sections).split(',').filter(String) : ['ssc', 'hsc', 'admission', 'bcs'] };}/* ---------- AI helper (Google Gemini) ---------- */var NO_TEX = ' Never use LaTeX, $ signs or backslash commands. Write formulas in plain text with Unicode subscripts and superscripts, for example CHâ‚ƒâ€“CH=CHâ€“CHO, NaBHâ‚„, Hâ‚‚SOâ‚„, CaÂ²âº, xÂ², âˆš2, 3Ã—10â¸ m/s, and arrows like â†’ or â‡Œ.';var AI_FAST = ['gemini-3.5-flash-lite', 'gemini-flash-latest', 'gemini-3.8-flash'];var AI_MODELS = ['gemini-flash-latest', 'gemini-3.8-flash', 'gemini-3.5-flash-lite'];var AI_PER_STUDENT = 40; 
 // questions per student every 6 hoursvar AI_ALL = 600;
 
 
 
 
 // questions for the whole site every 6 hours// Run this once from the editor (select "authorize" and press Run) so the script may talk to Gemini and keep PDFs in Google Drive.function authorize() {

UrlFetchApp.fetch('https://generativelanguage.googleapis.com/', { muteHttpExceptions: true });

MailApp.getRemainingDailyQuota(); // lets the site email marks to guardians

pdfFolder_();

return 'OK';}function setAIKey(pw, key) {

auth_(pw);

key = String(key || '').trim();

var props = PropertiesService.getScriptProperties();

if (key) props.setProperty('GEMINI_KEY', key); else props.deleteProperty('GEMINI_KEY');

bust_();

return !!key;}function testAI(pw) {

auth_(pw);

return gemini_([{ role: 'user', parts: [{ text: 'Say hello to the teacher in one short Bangla sentence.' }] }]);}// upload a PDF to Gemini once and reuse its link (valid 48h); falls back to sending the file inlinefunction geminiFileParts_(contents, driveId, key) {

try {



var cache = CacheService.getScriptCache(), ck = 'gfile_' + driveId, uri = cache.get(ck);



var parts = contents[0].parts, inl = parts[0].inlineData;



if (!inl) return contents;



if (!uri) {





var bytes = Utilities.base64Decode(inl.data);





var start = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/upload/v1beta/files', {







method: 'post', contentType: 'application/json', muteHttpExceptions: true, payload: JSON.stringify({ file: { display_name: 'pdf-' + driveId } }),







headers: { 'x-goog-api-key': key, 'X-Goog-Upload-Protocol': 'resumable', 'X-Goog-Upload-Command': 'start', 'X-Goog-Upload-Header-Content-Length': String(bytes.length), 'X-Goog-Upload-Header-Content-Type': 'application/pdf' } });





var hd = start.getAllHeaders(), up = '';





for (var h in hd) if (String(h).toLowerCase() === 'x-goog-upload-url') up = String(hd[h]);





if (!up) return contents;





var res = UrlFetchApp.fetch(up, { method: 'post', contentType: 'application/pdf', payload: bytes, muteHttpExceptions: true,







headers: { 'X-Goog-Upload-Offset': '0', 'X-Goog-Upload-Command': 'upload, finalize' } });





var body = JSON.parse(res.getContentText() || '{}');





if (res.getResponseCode() !== 200 || !body.file || !body.file.uri) return contents;





uri = body.file.uri;





// wait until Gemini has processed the file (usually a few seconds)





for (var w = 0; w < 10 && body.file.state === 'PROCESSING'; w++) {







Utilities.sleep(1500);







var st = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/' + body.file.name, { headers: { 'x-goog-api-key': key }, muteHttpExceptions: true });







try { body.file = JSON.parse(st.getContentText()); } catch (err) { break; }





}





if (body.file.state === 'FAILED') return contents;





cache.put(ck, uri, 21600);



}



return [{ role: contents[0].role, parts: [{ fileData: { mimeType: 'application/pdf', fileUri: uri } }].concat(parts.slice(1)) }].concat(contents.slice(1));

} catch (err) { return contents; }}function gemini_(contents, opts) {

opts = opts || {};

var props = PropertiesService.getScriptProperties(), key = props.getProperty('GEMINI_KEY');

if (!key) throw new Error('AI is not set up yet. Ask your teacher.');

var sys = 'You are a friendly, patient tutor for Bangladeshi students preparing for SSC, HSC and university admission exams. ' +



'Answer in the same language the student uses (Bangla, English or Banglish). Explain step by step in simple words, keep it short and clear, ' +



'use the Bangladesh national curriculum (NCTB) where it matters, and show formulas and calculations neatly. ' +



'If a question is not about studies, politely bring the student back to studying. Never help cheating during a running exam. ' +



'Accuracy matters most: double-check every fact, formula and calculation; if you are not sure, say so honestly instead of guessing. ' +



'Organise every answer neatly: a short bold heading, then numbered points or steps, formulas on their own line, and a one-line conclusion. ' +



'Be quick and to the point: by default answer in under about 150 words; give a longer step-by-step answer only when the student asks for details (à¦¬à¦¿à¦¸à§à¦¤à¦¾à¦°à¦¿à¦¤).' + NO_TEX;

if (opts.sys) sys = opts.sys + NO_TEX;

var gen = { temperature: opts.temp == null ? 0.3 : opts.temp, maxOutputTokens: opts.maxTokens || 1500 };

// quick answers: thinking as low as the model allows ("minimal" on Gemini 3.x, budget 0 on older ones)

var thk = opts.fast ? 'minimal' : 'low';

if (opts.schema) { gen.responseMimeType = 'application/json'; gen.responseSchema = opts.schema; }

var orig = contents;

if (opts.file) contents = geminiFileParts_(contents, opts.file, key);

var payload = { systemInstruction: { parts: [{ text: sys }] }, contents: contents, generationConfig: gen };

var mkey = opts.fast ? 'GEMINI_FAST' : 'GEMINI_MODEL';

var models = [props.getProperty(mkey)].concat(opts.fast ? AI_FAST : AI_MODELS).filter(function (m, i, a) { return m && a.indexOf(m) === i; });

var last = '';

var tc = CacheService.getScriptCache();

for (var i = 0; i < models.length; i++) {



var how = tc.get('thk_' + models[i]) || (/gemini-[3-9]/.test(models[i]) ? 'level' : 'budget');



if (how === 'level') gen.thinkingConfig = { thinkingLevel: thk }; else if (how === 'budget' && opts.fast) gen.thinkingConfig = { thinkingBudget: 0 }; else delete gen.thinkingConfig;



payload.generationConfig = gen;



var res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + models[i] + ':generateContent', {





method: 'post', contentType: 'application/json', headers: { 'x-goog-api-key': key }, payload: JSON.stringify(payload), muteHttpExceptions: true });



var code = res.getResponseCode(), body = {};



try { body = JSON.parse(res.getContentText()); } catch (err) {}



if (code === 400 && gen.thinkingConfig && /think/i.test(JSON.stringify(body))) { // this model wants another thinking setting: remember it





tc.put('thk_' + models[i], how === 'level' ? 'budget' : 'none', 21600); i--; continue; }



if (code !== 200 && code !== 429 && contents !== orig) { // saved Gemini copy of the PDF expired: send the file itself





try { CacheService.getScriptCache().remove('gfile_' + opts.file); } catch (err) {}





contents = orig; payload.contents = orig; i--; continue;



}



if (code === 200) {





if (props.getProperty(mkey) !== models[i]) props.setProperty(mkey, models[i]);





var c = body.candidates && body.candidates[0], parts = (c && c.content && c.content.parts) || [];





var text = parts.filter(function (p) { return p.text && !p.thought; }).map(function (p) { return p.text; }).join('').trim();





return text || 'à¦¦à§à¦ƒà¦–à¦¿à¦¤, à¦à¦‡ à¦ªà§à¦°à¦¶à§à¦¨à§‡à¦° à¦‰à¦¤à§à¦¤à¦° à¦¦à¦¿à¦¤à§‡ à¦ªà¦¾à¦°à¦›à¦¿ à¦¨à¦¾à¥¤ à¦…à¦¨à§à¦¯à¦­à¦¾à¦¬à§‡ à¦œà¦¿à¦œà§à¦žà§‡à¦¸ à¦•à¦°à§‹à¥¤';



}



last = (body.error && body.error.message) || ('HTTP ' + code);



if (code === 400 && /API key/i.test(last)) throw new Error('The Gemini API key is wrong. Teacher: check it in Teacher panel > AI.');



if (code === 403) throw new Error('The Gemini API key is not allowed. Teacher: make a new key in Google AI Studio.');



if (code === 429) throw new Error('AI is busy right now. Please try again after a minute.');



if (code === 400 && opts.schema) throw new Error('AI could not read this file (' + last + ').');



// 404 or other: try the next model

}

throw new Error('AI is not working now (' + last + ').');}function ping() { return true; }function askAI(question, history, roll, token, mode) {

var set = settings_();

if (set.aiOn === 'FALSE' || set.aiChat === 'FALSE') throw new Error('AI is turned off by your teacher.');

question = clean_(question, 2000);

if (!question) throw new Error('Write your question first.');

roll = cell_(roll, 40);

if (roll) verifyStudent_(roll, token);

else if (set.requireProfile === 'TRUE' || set.approval === 'TRUE') throw new Error('Only registered students can use AI. Make your profile first.');

var cache = CacheService.getScriptCache(), k1 = 'ai_' + (roll || 'guest').toLowerCase(), k2 = 'ai_all';

var n1 = Number(cache.get(k1)) || 0, n2 = Number(cache.get(k2)) || 0;

if (n1 >= AI_PER_STUDENT) throw new Error('You asked many questions. Please try again after a few hours.');

if (n2 >= AI_ALL) throw new Error('AI limit for today is finished. Please try again later.');

cache.put(k1, String(n1 + 1), 21600); cache.put(k2, String(n2 + 1), 21600);

var contents = [];

// StudyPartner personalisation: give the AI the student's real study record so advice is tailored

var studyCtx = '';

if (roll && mode !== 'exam') { try { studyCtx = studySummaryText_(roll); } catch (e) { studyCtx = ''; } }

if (studyCtx) {



contents.push({ role: 'user', parts: [{ text: 'à¦¤à§à¦®à¦¿ "StudyPartner AI", à¦à¦•à¦œà¦¨ à¦¬à¦¨à§à¦§à§à¦° à¦®à¦¤à§‹ à¦ªà¦¡à¦¼à¦¾à¦° à¦¸à¦¹à¦¾à¦¯à¦¼à¦•à¥¤ à¦¨à¦¿à¦šà§‡ à¦à¦‡ student-à¦à¦° à¦†à¦¸à¦² à¦ªà¦¡à¦¼à¦¾à¦° à¦°à§‡à¦•à¦°à§à¦¡ à¦¦à§‡à¦“à¦¯à¦¼à¦¾ à¦¹à¦²à§‹à¥¤ à¦‰à¦¤à§à¦¤à¦° à¦¦à§‡à¦“à¦¯à¦¼à¦¾à¦° à¦¸à¦®à¦¯à¦¼ à¦¦à¦°à¦•à¦¾à¦° à¦¹à¦²à§‡ à¦à¦‡ à¦¤à¦¥à§à¦¯ à¦•à¦¾à¦œà§‡ à¦²à¦¾à¦—à¦¿à¦¯à¦¼à§‡ à¦¬à§à¦¯à¦•à§à¦¤à¦¿à¦—à¦¤ à¦ªà¦°à¦¾à¦®à¦°à§à¦¶ à¦¦à¦¾à¦“, à¦¦à§à¦°à§à¦¬à¦² à¦¬à¦¿à¦·à¦¯à¦¼à§‡ à¦¬à§‡à¦¶à¦¿ à¦ªà¦¡à¦¼à¦¤à§‡ à¦¬à¦²à§‹, à¦†à¦° à¦‰à§Žà¦¸à¦¾à¦¹ à¦¦à¦¾à¦“à¥¤ à¦°à§‡à¦•à¦°à§à¦¡à§‡ à¦¨à¦¾ à¦¥à¦¾à¦•à¦¾ à¦•à¦¿à¦›à§ à¦¬à¦¾à¦¨à¦¿à¦¯à¦¼à§‡ à¦¬à¦²à¦¬à§‡ à¦¨à¦¾à¥¤\n\n' + studyCtx }] });



contents.push({ role: 'model', parts: [{ text: 'à¦¬à§à¦à§‡à¦›à¦¿, à¦†à¦®à¦¿ à¦¤à§‹à¦®à¦¾à¦° à¦°à§‡à¦•à¦°à§à¦¡ à¦®à¦¾à¦¥à¦¾à¦¯à¦¼ à¦°à§‡à¦–à§‡ à¦¸à¦¾à¦¹à¦¾à¦¯à§à¦¯ à¦•à¦°à¦¬à¥¤' }] });

}

(history || []).slice(-4).forEach(function (h) {



if (h && (h.role === 'user' || h.role === 'model') && h.text) contents.push({ role: h.role, parts: [{ text: clean_(h.text, 3000) }] });

});

while (contents.length && contents[0].role !== 'user') contents.shift();

var exam = mode === 'exam';

contents.push({ role: 'user', parts: [{ text: exam ? question + '\n\n(Answer like a model answer that gets full marks in the Bangladesh board/admission exam: bold heading, definition, numbered key points, formula/equation or diagram description if relevant, a short example, and a conclusion. Keep it accurate.)' : question }] });

// the same question (e.g. "explain question 5") is answered once and reused for 6 hours

var ck = contents.length === 1 ? 'aiq_' + (exam ? 'x' : '') + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, question, Utilities.Charset.UTF_8)) : '';

if (ck) { var hit = cache.get(ck); if (hit) return hit; }

var ans = gemini_(contents, { fast: true, maxTokens: exam ? 2000 : /à¦¬à¦¿à¦¸à§à¦¤à¦¾à¦°à¦¿à¦¤|detail/i.test(question) ? 1600 : 800 });

if (ck && ans.length < 90000) cache.put(ck, ans, 21600);

return ans;}/* AI writes the missing explanations of an exam's questions (saved, so later students get them at once) */function writeExamQs_(x) {

var js = JSON.stringify(x.questions), parts = [];

for (var c = 0; c < js.length; c += CELL_MAX) parts.push(js.slice(c, c + CELL_MAX));

if (parts.length > 8) return false;

var sh = sheet_('Exams', EXAM_HEADERS);

sh.getRange(x._row, 7).setValue('~' + parts[0]);

var rest = []; for (var p = 2; p <= 8; p++) rest.push(parts[p - 1] ? '~' + parts[p - 1] : '');

sh.getRange(x._row, 10, 1, 7).setValues([rest]);

bust_();

return true;}function autoExplain(examId, idx) {

var set = settings_();

if (set.aiOn === 'FALSE' || set.autoExp === 'FALSE' || !PropertiesService.getScriptProperties().getProperty('GEMINI_KEY')) return {};

var x = findExam_(examId);

if (!x || !x.showResult) return {};

var out = {}, need = [];

(idx || []).slice(0, 25).forEach(function (i) {



i = Number(i); var q = x.questions[i];



if (!q || q.type === 'written') return;



if (q.exp) out[i] = q.exp; else need.push(i);

});

if (!need.length) return out;

var cache = CacheService.getScriptCache(), n = Number(cache.get('exp_all')) || 0;

if (n >= 300) return out;

cache.put('exp_all', String(n + 1), 21600);

var lock = LockService.getScriptLock();

lock.waitLock(30000);

try {



x = findExam_(examId);



need = need.filter(function (i) { if (x.questions[i].exp) { out[i] = x.questions[i].exp; return false; } return true; });



if (!need.length) return out;



var L = 'ABCDEF';



var list = need.map(function (i) { var q = x.questions[i]; return '#' + i + ': ' + q.q + '\n' + q.opts.map(function (o, j) { return L.charAt(j) + '. ' + o; }).join('\n') + '\nCorrect: ' + L.charAt(Number(q.correct)) + '. ' + q.opts[Number(q.correct)]; }).join('\n\n');



var schema = { type: 'ARRAY', items: { type: 'OBJECT', properties: { i: { type: 'INTEGER' }, exp: { type: 'STRING' } }, required: ['i', 'exp'] } };



var text = gemini_([{ role: 'user', parts: [{ text: 'For each multiple-choice question below, write a short, clear explanation (2-4 sentences) of why the correct answer is right' +





' (and, if useful, why a common wrong option is wrong). Use the same language as the question. Return i = the number after #.\n\n' + list }] }], { schema: schema, maxTokens: 8000 });



var got = []; try { got = JSON.parse(text); } catch (err) { return out; }



got.forEach(function (g) { var i = Number(g.i); if (need.indexOf(i) >= 0 && g.exp) { x.questions[i].exp = clean_(g.exp, 1500); out[i] = x.questions[i].exp; } });



writeExamQs_(x);



return out;

} finally { lock.releaseLock(); }}/* notice board on the home page */function saveNotices(pw, list) {

auth_(pw);

list = (list || []).slice(0, 10).map(function (n) { return { text: clean_(n && n.text, 600), time: Number(n && n.time) || Date.now() }; }).filter(function (n) { return n.text; });

setSetting_('notices', JSON.stringify(list));

return list;}/* top 10 of an exam, for students (only when the teacher shares results) */function getMerit(examId, roll) {

var x = examFast_(examId);

if (!x || !x.showResult) return { top: [], rank: 0, of: 0 };

roll = String(roll || '').trim().toLowerCase();

var all = resultsLite_().filter(function (r) {



return String(r.examId) === x.id && (r.checked === '' || r.checked === true || String(r.checked).toUpperCase() === 'TRUE');

}).map(function (r) { return { name: String(r.name), roll: String(r.roll), score: Number(r.score), total: Number(r.total), percent: Number(r.percent), time: r.time ? new Date(r.time).getTime() : 0 }; })



.sort(function (a, b) { return b.score - a.score || a.time - b.time; });

var rank = 0, mine = null;

all.forEach(function (r) { if (roll && String(r.roll).toLowerCase() === roll && !mine) mine = r; });

if (mine) { rank = 1; all.forEach(function (r) { if (r.score > mine.score) rank++; }); }

// other students see only names and marks, never rolls

var top = all.slice(0, 10).map(function (r) { return { name: r.name, score: r.score, total: r.total, percent: r.percent, me: !!roll && String(r.roll).toLowerCase() === roll }; });

return { top: top, rank: rank, of: all.length };}/* teacher writes a short message to a student about their result */function setNote(pw, id, note) {

auth_(pw);

var res = rows_('Results', RESULT_HEADERS);

for (var i = 0; i < res.length; i++) if (String(res[i].id) === String(id)) {



var sh = sheet_('Results', RESULT_HEADERS);



if (String(sh.getRange(1, 15).getValue()) !== 'note') sh.getRange(1, 15).setValue('note').setFontWeight('bold');



sh.getRange(res[i]._row, 15).setValue(cell_(note, 1000));



return true;

}

throw new Error('Result not found.');}/* ---------- PDF library: teacher keeps PDFs by section + subject, AI makes practice questions ---------- */var PDF_HEADERS = ['id', 'title', 'section', 'subj', 'fileId', 'size', 'created', 'qs', 'qs2', 'qs3', 'qs4', 'chapter'];var PDF_MAX = 15 * 1024 * 1024;function pdfFolder_() {

var props = PropertiesService.getScriptProperties(), id = props.getProperty('PDF_FOLDER');

if (id) { try { return DriveApp.getFolderById(id); } catch (err) {} }

var f = DriveApp.createFolder('Online Exam PDFs');

props.setProperty('PDF_FOLDER', f.getId());

return f;}function pdfQs_(r) {

var js = '';

['qs', 'qs2', 'qs3', 'qs4'].forEach(function (k) { var v = String(r[k] == null ? '' : r[k]); js += v.charAt(0) === '~' ? v.slice(1) : v; });

try { return js ? JSON.parse(js) : []; } catch (err) { return []; }}function pdfPublic_(r) {

return { id: String(r.id), title: String(r.title), section: String(r.section || ''), subj: String(r.subj || ''), fileId: String(r.fileId),



size: Number(r.size) || 0, created: r.created ? new Date(r.created).getTime() : 0, qcount: pdfQs_(r).length, chapter: String(r.chapter == null ? '' : r.chapter) };}function findPdf_(id) {

var list = rows_('Pdfs', PDF_HEADERS);

for (var i = 0; i < list.length; i++) if (String(list[i].id) === String(id)) return list[i];

return null;}function listPdfs() { return cached_('pub_pdfs', listPdfs_); }function listPdfs_() {

return rows_('Pdfs', PDF_HEADERS).map(pdfPublic_).reverse();}function getPdfQuestions(id) {

var r = findPdf_(id);

if (!r) throw new Error('PDF not found.');

var qs = pdfQs_(r);

if (!qs.length) throw new Error('à¦à¦‡ PDF à¦à¦° à¦œà¦¨à§à¦¯ à¦à¦–à¦¨à§‹ à¦ªà§à¦°à¦¶à§à¦¨ à¦¤à§ˆà¦°à¦¿ à¦¹à¦¯à¦¼à¦¨à¦¿à¥¤ à¦¶à¦¿à¦•à§à¦·à¦•à¦•à§‡ à¦¬à¦²à§‹à¥¤');

return { pdf: pdfPublic_(r), questions: qs };}// guess the subject from the PDF name when the teacher left it on "other"function guessSubj_(title, subj) {

subj = String(subj || '');

if (subj && subj !== 'other') return subj;

var t = String(title || '').toLowerCase();

var map = [['bdaffairs', /à¦¬à¦¾à¦‚à¦²à¦¾à¦¦à§‡à¦¶ à¦¬à¦¿à¦·à¦¯à¦¼à¦¾à¦¬à¦²à¦¿|à¦¬à¦¾à¦‚à¦²à¦¾à¦¦à§‡à¦¶ à¦¬à¦¿à¦·à¦¯à¦¼à¦¾à¦¬à¦²à§€|bangladesh affairs/], ['intl', /à¦†à¦¨à§à¦¤à¦°à§à¦œà¦¾à¦¤à¦¿à¦•|international/], ['science', /à¦¸à¦¾à¦§à¦¾à¦°à¦£ à¦¬à¦¿à¦œà§à¦žà¦¾à¦¨|general science/],



['ict', /\bict\b|computer|à¦•à¦®à§à¦ªà¦¿à¦‰à¦Ÿà¦¾à¦°|à¦¤à¦¥à§à¦¯ à¦“ à¦¯à§‹à¦—à¦¾à¦¯à§‹à¦—/], ['mental', /mental|à¦®à¦¾à¦¨à¦¸à¦¿à¦•/], ['geo', /à¦­à§‚à¦—à§‹à¦²|geograph/], ['ethics', /ethic|à¦¨à§ˆà¦¤à¦¿à¦•à¦¤à¦¾|à¦¸à§à¦¶à¦¾à¦¸à¦¨/], ['hmath', /higher math|à¦‰à¦šà§à¦šà¦¤à¦° à¦—à¦£à¦¿à¦¤/],



['physics', /phy|à¦ªà¦¦à¦¾à¦°à§à¦¥/], ['chemistry', /chem|à¦°à¦¸à¦¾à¦¯à¦¼à¦¨|à¦°à¦¸à¦¾à¦¯à¦¼à¦¨/], ['math', /math|à¦—à¦£à¦¿à¦¤|algebra|calculus|geometry/], ['biology', /bio|à¦œà§€à¦¬|botany|zoology|à¦‰à¦¦à§à¦­à¦¿à¦¦|à¦ªà§à¦°à¦¾à¦£à§€/],



['bangla', /bangla|bengali|à¦¬à¦¾à¦‚à¦²à¦¾/], ['english', /english|à¦‡à¦‚à¦°à§‡à¦œà¦¿|grammar/], ['gk', /\bgk\b|general knowledge|à¦¸à¦¾à¦§à¦¾à¦°à¦£ à¦œà§à¦žà¦¾à¦¨|à¦†à¦¨à§à¦¤à¦°à§à¦œà¦¾à¦¤à¦¿à¦•|à¦¬à¦¾à¦‚à¦²à¦¾à¦¦à§‡à¦¶ à¦¬à¦¿à¦·à¦¯à¦¼à¦¾à¦¬à¦²à¦¿/]];

for (var i = 0; i < map.length; i++) if (map[i][1].test(t)) return map[i][0];

return subj || 'other';}// chapter of a PDF: '' = read it from the name, '0' = whole subject, '3' = chapter 3function pdfChapVal_(c) { c = String(c == null ? '' : c).trim(); return /^\d{1,2}$/.test(c) ? c : ''; }function pdfChapHead_(sh) { if (String(sh.getRange(1, 12).getValue()) !== 'chapter') sh.getRange(1, 12).setValue('chapter').setFontWeight('bold'); }function pdfChap_(r) { var c = String(r.chapter == null ? '' : r.chapter); return c !== '' ? c : chapNum_(r.title); }// after AI reads a PDF, auto-sort it into the right subject/chapter when the teacher has not set themvar PDF_SUBJ_KEYS = ['bangla', 'english', 'math', 'hmath', 'physics', 'chemistry', 'biology', 'ict', 'science', 'bdaffairs', 'intl', 'geo', 'ethics', 'mental', 'gk', 'other'];function pdfAutoSort_(r, o) {

try {



if (!o) return;



var sh = sheet_('Pdfs', PDF_HEADERS), cur = String(r.subj || ''), changed = false;



var det = String(o.subj || '').toLowerCase().trim();



if ((!cur || cur === 'other') && det && det !== 'other' && PDF_SUBJ_KEYS.indexOf(det) >= 0) { sh.getRange(r._row, 4).setValue(det); r.subj = det; changed = true; }



var curCh = String(r.chapter == null ? '' : r.chapter).trim(), ch = Number(o.chapter);



if (curCh === '' && !isNaN(ch) && ch >= 0 && ch <= 99 && String(o.chapter) !== '-1') { pdfChapHead_(sh); sh.getRange(r._row, 12).setValue(pdfChapVal_(String(ch))); r.chapter = String(ch); changed = true; }



if (changed) bust_();

} catch (err) {}}function setPdfMeta(pw, id, meta) {

auth_(pw);

var r = findPdf_(id);

if (!r) throw new Error('PDF not found.');

meta = meta || {};

var sh = sheet_('Pdfs', PDF_HEADERS);

sh.getRange(r._row, 2, 1, 3).setValues([[cell_(meta.title || r.title, 150), cell_(meta.section || r.section, 30), cell_(meta.subj || r.subj, 30)]]);

if ('chapter' in meta) { pdfChapHead_(sh); sh.getRange(r._row, 12).setValue(pdfChapVal_(meta.chapter)); }

bust_();

return true;}function addPdf_(meta, file) {

try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (err) {}

var id = Utilities.getUuid().slice(0, 8), sh = sheet_('Pdfs', PDF_HEADERS);

pdfChapHead_(sh);

sh.appendRow([id, cell_(meta.title || file.getName(), 150), cell_(meta.section, 30), cell_(guessSubj_(meta.title || file.getName(), meta.subj), 30), file.getId(), file.getSize(), new Date(), '', '', '', '', pdfChapVal_(meta.chapter)]);

bust_();

return id;}function uploadPdf(pw, meta) {

auth_(pw);

meta = meta || {};

var data = String(meta.data || '');

if (!data) throw new Error('Choose a PDF or Word file.');

var bytes = Utilities.base64Decode(data);

if (bytes.length > PDF_MAX) throw new Error('File is larger than 15 MB. Put it in Google Drive and add the link.');

var name = cell_(meta.name || 'document', 120);
var lower = name.toLowerCase();
var mime = 'application/pdf';
if (/\.docx?$/.test(lower)) mime = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
else if (/\.doc$/.test(lower)) mime = 'application/msword';
else if (/\.txt$/.test(lower)) mime = 'text/plain';
else if (!/\.pdf$/i.test(lower)) throw new Error('PDF, DOC, DOCX or TXT file is required.');

var folder = pdfFolder_();
var original = folder.createFile(Utilities.newBlob(bytes, mime, name));

if (mime !== 'application/pdf') {
try {
var converted = null;
if (mime === 'text/plain') {
var doc = DocumentApp.create(name.replace(/\.[^.]+$/, '')).setName(name.replace(/\.[^.]+$/, ''));
doc.getBody().setText(Utilities.newBlob(bytes).getDataAsString());
converted = doc;
} else {
converted = original;
}
var pdfBlob = converted.getAs ? converted.getAs(MimeType.PDF) : null;
if (pdfBlob) {
pdfBlob.setName(name.replace(/\.[^.]+$/, '') + '.pdf');
var pdfFile = folder.createFile(pdfBlob);
try { original.setDescription('Original document; PDF copy is used for AI practice.'); } catch (err) {}
return addPdf_(meta, pdfFile);
}
} catch (err) {}
}

if (mime !== 'application/pdf') throw new Error('Google Drive could not convert this Word file to PDF. Upload a PDF, or use DOCX as plain text.');

return addPdf_(meta, original);}function addPdfLink(pw, meta) {

auth_(pw);

meta = meta || {};

var m = String(meta.link || '').match(/[-\w]{25,}/);

if (!m) throw new Error('This is not a Google Drive link.');

var file;

try { file = DriveApp.getFileById(m[0]); } catch (err) { throw new Error('Could not open this Drive file. Use a file from your own Google Drive.'); }

return addPdf_(meta, file);}function deletePdf(pw, id) {

auth_(pw);

var r = findPdf_(id);

if (r) sheet_('Pdfs', PDF_HEADERS).deleteRow(r._row);

bust_();

return true;}function savePdfQs_(r, qs) {

var js = JSON.stringify(qs), parts = [];

for (var c = 0; c < js.length; c += CELL_MAX) parts.push(js.slice(c, c + CELL_MAX));

if (parts.length > 4) throw new Error('Too many questions saved for this PDF. Remove some first.');

var row = [0, 1, 2, 3].map(function (i) { return parts[i] ? '~' + parts[i] : ''; });

sheet_('Pdfs', PDF_HEADERS).getRange(r._row, 8, 1, 4).setValues([row]);

bust_();}function genPdfQuestions(pw, id, n, append, focus) {

auth_(pw);

var r = findPdf_(id);

if (!r) throw new Error('PDF not found.');

return genPdf_(r, n, append, clean_(focus, 200));}// a student asks AI to make practice questions for a PDF that has none yetfunction genPdfForStudent(id, roll, token, more, focus) {

focus = clean_(focus, 200);

var set = settings_();

if (set.aiOn === 'FALSE' || set.stuGen === 'FALSE' || !PropertiesService.getScriptProperties().getProperty('GEMINI_KEY')) throw new Error('AI à¦à¦–à¦¨ à¦šà¦¾à¦²à§ à¦¨à§‡à¦‡à¥¤ à¦¶à¦¿à¦•à§à¦·à¦•à¦•à§‡ à¦¬à¦²à§‹à¥¤');

roll = cell_(roll, 40);

if (roll) verifyStudent_(roll, token);

else if (set.requireProfile === 'TRUE' || set.approval === 'TRUE') throw new Error('Only registered students can use AI. Make your profile first.');

var lock = LockService.getScriptLock();

lock.waitLock(30000);

try {



var r = findPdf_(id);



if (!r) throw new Error('PDF not found.');



var have = pdfQs_(r).length;



if (!focus && have >= (more ? 60 : 10)) return { added: 0, total: have };



if (have >= 90) throw new Error('à¦à¦‡ PDF à¦ à¦…à¦¨à§‡à¦• à¦ªà§à¦°à¦¶à§à¦¨ à¦¹à¦¯à¦¼à§‡ à¦—à§‡à¦›à§‡à¥¤ à¦†à¦—à§‡à¦° à¦ªà§à¦°à¦¶à§à¦¨à¦—à§à¦²à§‹ à¦¦à¦¿à¦¯à¦¼à§‡ à¦ªà§à¦°à§à¦¯à¦¾à¦•à¦Ÿà¦¿à¦¸ à¦•à¦°à§‹à¥¤');



var cache = CacheService.getScriptCache(), k1 = 'gen_' + (roll || 'guest').toLowerCase(), n1 = Number(cache.get(k1)) || 0, n2 = Number(cache.get('gen_all')) || 0;



if (n1 >= 3) throw new Error('à¦¤à§à¦®à¦¿ à¦…à¦¨à§‡à¦•à¦¬à¦¾à¦° à¦šà§‡à¦·à§à¦Ÿà¦¾ à¦•à¦°à§‡à¦›à§‹à¥¤ à¦•à¦¯à¦¼à§‡à¦• à¦˜à¦£à§à¦Ÿà¦¾ à¦ªà¦°à§‡ à¦†à¦¬à¦¾à¦° à¦šà§‡à¦·à§à¦Ÿà¦¾ à¦•à¦°à§‹à¥¤');



if (n2 >= 30) throw new Error('à¦†à¦œà¦•à§‡à¦° AI à¦¸à§€à¦®à¦¾ à¦¶à§‡à¦·à¥¤ à¦ªà¦°à§‡ à¦šà§‡à¦·à§à¦Ÿà¦¾ à¦•à¦°à§‹à¥¤');



cache.put(k1, String(n1 + 1), 21600); cache.put('gen_all', String(n2 + 1), 21600);



var out = genPdf_(r, 10, have > 0, focus);



return { added: out.added, total: out.total, fresh: focus ? out.fresh : null };

} finally { lock.releaseLock(); }}function normQ_(s) { return String(s || '').toLowerCase().replace(/[^\wà¦€-à§¿ ]/g, '').replace(/\s+/g, ' ').trim().slice(0, 120); }function genPdf_(r, n, append, focus) {

n = Math.max(5, Math.min(50, Number(n) || 10));

var file = DriveApp.getFileById(String(r.fileId)), blob = file.getBlob();

if (blob.getBytes().length > PDF_MAX) throw new Error('PDF à¦Ÿà¦¿ AI à¦à¦° à¦œà¦¨à§à¦¯ à¦…à¦¨à§‡à¦• à¦¬à¦¡à¦¼ (à§§à§« MB à¦à¦° à¦¬à§‡à¦¶à¦¿)à¥¤');

var b64 = Utilities.base64Encode(blob.getBytes());

var old = append ? pdfQs_(r) : [];

var sys = 'You are an experienced Bangladeshi teacher who writes exam questions for SSC, HSC, university admission and job (BCS/bank) exams.';

var subjKeys = 'bangla, english, math, hmath, physics, chemistry, biology, ict, science, bdaffairs, intl, geo, ethics, mental, gk, other';

var schema = { type: 'OBJECT', properties: {



subj: { type: 'STRING' }, chapter: { type: 'INTEGER' },



qs: { type: 'ARRAY', items: { type: 'OBJECT', properties: { q: { type: 'STRING' }, opts: { type: 'ARRAY', items: { type: 'STRING' } }, correct: { type: 'INTEGER' }, exp: { type: 'STRING' } }, required: ['q', 'opts', 'correct', 'exp'] } } }, required: ['qs'] };

// make the questions in batches of ~20 so even 40-50 stays within the AI/Apps-Script limits; de-duplicate across batches

var made = [], meta = {}, seen = {};

old.forEach(function (q) { seen[normQ_(q.q)] = 1; });

var left = n, guard = 0;

while (left > 0 && guard < 4) {



guard++;



var want = Math.min(20, left);



var avoid = old.concat(made).slice(-60).map(function (q) { return q.q; }).join(' | ').slice(0, 7000);



var prompt = 'Read this PDF carefully and write ' + want + ' of the MOST IMPORTANT, exam-likely multiple-choice questions from it — the kind that actually come in SSC, HSC, admission and especially BCS / job (bank, govt) exams: key definitions, dates, names, events, formulas, facts, rules and concepts. Skip trivial, decorative or example-only details. ' + (focus ? 'Take the questions ONLY from this part/topic of the PDF: "' + focus + '". ' : '') +





'Each question must have exactly 4 short options and one correct answer (correct = index 0-3), plus a one-sentence explanation (under 25 words) of why it is correct. Keep questions short. ' +





'Write in the same language as the PDF (Bangla or English). Mix easy, medium and hard, and mix the position of the correct answer. Every answer must be exactly what the PDF says; only one option may be correct. ' +





'Also tell me, from the PDF content: subj = the single best subject key for this PDF from [' + subjKeys + '] (use other only if none fits); chapter = the chapter number this PDF covers as a whole (1-99), 0 if it clearly covers the whole subject / many chapters, and leave -1 if you cannot tell.' +





(avoid ? ' Do NOT repeat or rephrase any of these already-made questions: ' + avoid : '');



var text = gemini_([{ role: 'user', parts: [{ inlineData: { mimeType: 'application/pdf', data: b64 } }, { text: prompt }] }],





{ sys: sys, schema: schema, maxTokens: 900 + want * 380, temp: 0.35 + guard * 0.05, fast: true, file: r.fileId });



var part = {};



try { part = JSON.parse(text); } catch (err) { if (made.length) break; throw new Error('AI gave an unreadable answer. Please try again.'); }



if (!meta.qs) meta = part; // keep the first batch's subj/chapter for auto-sort



var got = (part.qs || []).map(function (q) {





var opts = (q.opts || []).slice(0, 6).map(function (o2) { return clean_(o2, 400); }).filter(String);





return { q: clean_(q.q, 1500), opts: opts, correct: Number(q.correct), exp: clean_(q.exp, 1500), type: 'mcq', marks: 1 };



}).filter(function (q) { return q.q && q.opts.length >= 2 && q.correct >= 0 && q.correct < q.opts.length; });



var fresh = got.filter(function (q) { var k = normQ_(q.q); if (seen[k]) return false; seen[k] = 1; return true; });



if (!fresh.length) break; // the PDF has no more new important questions



made = made.concat(fresh);



left = n - made.length;

}

if (!made.length) throw new Error('AI could not make questions from this PDF. Is it a scanned/empty PDF?');

var all = old.concat(made);

savePdfQs_(r, all);

pdfAutoSort_(r, meta);

return { added: made.length, total: all.length, questions: all, fresh: made, subj: r.subj, chapter: r.chapter };}function setPdfQuestions(pw, id, qs) {

auth_(pw);

var r = findPdf_(id);

if (!r) throw new Error('PDF not found.');

qs = (qs || []).map(function (q) { return { q: clean_(q.q, 1500), opts: (q.opts || []).map(function (o) { return clean_(o, 400); }), correct: Number(q.correct), exp: clean_(q.exp, 1500), type: 'mcq', marks: 1 }; })



.filter(function (q) { return q.q && q.opts.length >= 2; });

savePdfQs_(r, qs);

return qs.length;}/* a student opens the answer review of an exam they took earlier */function getMyReview(id, roll, token) {

canSee_(cell_(roll, 40), token);

roll = cell_(roll, 40).toLowerCase();

var res = rows_('Results', RESULT_HEADERS), r = null;

for (var i = 0; i < res.length; i++) if (String(res[i].id) === String(id) && String(res[i].roll).toLowerCase() === roll) r = res[i];

if (!r) throw new Error('Result not found.');

var x = findExam_(r.examId);

if (!x || !x.showResult) throw new Error('Your teacher has not shared the answers of this exam.');

var ans = [], man = {};

try { ans = JSON.parse(r.answers || '[]'); } catch (err) {}

try { man = JSON.parse(r.manual || '{}'); } catch (err) {}

var checked = r.checked === '' || r.checked === true || String(r.checked).toUpperCase() === 'TRUE';

var auto = r.auto === '' ? Number(r.score) : Number(r.auto);

return {



title: x.title, examId: x.id, neg: x.neg, note: String(r.note || ''), name: String(r.name), score: checked ? Number(r.score) : auto, total: Number(r.total), percent: Number(r.percent), pending: !checked,



review: x.questions.map(function (q, n) {





return { q: q.q, opts: q.opts, type: q.type || 'mcq', marks: Number(q.marks) || 1, correct: q.type === 'written' ? null : Number(q.correct),







chosen: ans[n] == null ? (q.type === 'written' ? '' : -1) : ans[n], exp: String(q.exp || ''), got: man[n] == null ? null : Number(man[n]) };



})

};}/* ---------- the website page (do not edit below this line) ---------- *//* teacher photo used until a new one is chosen in Teacher panel > My profile */var DEFAULT_PHOTO = 'data:image/jpeg;base64,/9j/4AAQSkZJRgABAQAAAQABAAD/2wBDAAUDBAQEAwUEBAQFBQUGBwwIBwcHBw8LCwkMEQ8SEhEPERETFhwXExQaFRERGCEYGh0dHx8fExciJCIeJBweHx7/2wBDAQUFBQcGBw4ICA4eFBEUHh4eHh4eHh4eHh4eHh4eHh4eHh4eHh4eHh4eHh4eHh4eHh4eHh4eHh4eHh4eHh4eHh7/wAARCAFoAWgDASIAAhEBAxEB/8QAHQAAAAcBAQEAAAAAAAAAAAAAAAECAwQGBwUICf/EAEgQAAIBAwIEAwUFBQQIBAcAAAECAwAEEQUhBhIxQRNRYQcUInGBMpGhscEII0JS0RUzYvAWJDRDcoKy4ZKis8JTY3ODo9Lx/8QAGQEBAQEBAQEAAAAAAAAAAAAAAAECAwQF/8QAJhEBAQEBAAICAgICAgMAAAAAAAERAgMSITETQQRRFDIiYSNDcf/aAAwDAQACEQMRAD8A2cb9qUKTgilDessjG1OKaILRgCgVR7d96AoiM1AexNHjG4pssQcUpZNqA2kYb71HeZh2pcjHNMyEHtWpA20rMaIE56mj5QTS1iJ9K0ghvt2p1EY+dKjgwQc1Kij2x0rNpiHynOKWsb+RqaYAozsaRg56VNUmJT5VKjGRyhRmmCXHRTRpNIN8YxTRHurWTnJGaZVGHnXT8ZnByBvUe45RuDvVlTDUaSEYzt60ZRgdxTTXBG1F7zgbCtYmwpw1NtnzxTb3JJNNeIxPXFXE074TMeoo+RxsKQrEd6c8THeosAcw2NKy3nRFs70AaihzN50OeQdGoYoxjuaBDNLj7RoL4h6nenSFNJxg00JZT3BpSJ5E/fRqcH4ulOKy9hU1RZI23pQj5tyaDGgGNZ1cOeFGc8w+6mHhJ2BAFPqxNDG9NMQmjKnc5pSKallPTFAptsKmmGAXGBRNK4OAMU9gjqKAXfpU1ZC7S5aPBINdE6pE0fI6jNcsrg0QQHestJ1ultNPky8oJ8qFRUGDttQpTIiEntRDY570akDFKOCOldXMA1GD60QGaUBigME0OZulEenWh91MBHOcmk0bN2pPWrAnLE79KIoTTqg4owpPaqGli8zS+UjvToRh2oEbUARiD1p5H33OKYDcp6ZpayjuMVLBKZxy9aYa4CHpk0xLJnYVHZiTSc/2lqedSAGPDBpAvlbpH+NQOXJp2NADWvWJtSWlLfZ2pDqxzhgaNIzSygGQTtRc1CdTnFJ5CammNewzSDE/8pq+zPqi+FnvR+CRUsQ7b5FG0OF6mp7L6ofhEGhyHyqT4ZzQ8M4qauGVB6eVOKlLMZ7DNJIcdQamrgcnrSSh7UsAnfenFXbcU0xHCHzpfIcdTUjAIxgUuNAOgqauI6oQOlKCelPuPKmjzZrOqILij5dulGCaM5qAlXHalqrE9KNKdUgdTUq4Co3daMLvvQacDpQ95UncY+lZCJFCjJxTDN5DNSJJUbvmk/D2qqYAc78tGDjtSnPlTeSaaFNnG1CiDYoVFQ1FOKKQCPlRmQKNzXZyObUrIxUU3Cg7DNE0/MMDbPWrgkFl6cwpDOBtmmFTPUmleAW6HFAfiUpZPSgsHINxzUrqMAYpsDiS7b4oNMQdsUw0Gf4qSLYkfbFX4T5Om5cnAIoLK5670Udvy7lqW8Y7Gmw+TkRB69aUyZ3FMCM+dOIr9A1RRGI5wd6Q0eD0qSi9OYk04xGNhVlMQsY7Ua9elKfmJ6UpEJ6gVUwav2p1F5hk0EjHcU6BjtWbVBVC9qUNt6MUYGayCIyKQVNOcpFCi4Z5aICnSvlRFcUMIwfKgFB6ilZoZqaohEtLMZ7CiBNKEjAYzUCRG3lSuQ+VKMh8qAlwegopJyO1JKg9sU6ZA3UCi2qaYaZAOlFyE/KnTgjPSjLry9KGGgmO9Ey7daUSD0pDEUUQB+dH4RO9GhFOoy1nSGDEV7UTc3Spg5fOlxRxv9raiuZyyHJGaSwc5GDXY9yx8W4Wos9sxkPIw5cdRSWI52SKFOTx46ZoVRD8QEdaSeVhg00EbO4pxV2rq5iMaZ2zSlUA7LQwAaWGFUGKcUnGwpHMcbLSfFwdxUEkE53xS/hHYVEaYkACiEjeppgkOFOMbURUDvTQdydhRYkJ6VcDwx3NKyvzppEanVTagMcppSg9jtSCMUWWqB0mhzAikAmjANQGQSaWgOd6NVp1V3q6AFNLVPOmL+/tdPhEt1OkYY4UY5mc4zhVG5NcCLjzTU1T3K7tbi1505oOcBnlwcN8CnKAbbscVBaRGO9Hy1y7fijRpbtLWVrm1kcgKbi3ZEJIyPi+z09am3esaJbBRJq+nhmGQvvK5I88ZoqRii5RUKx13SbtpUS5EckecrIpTPngnrU/mUBS7IvMMr8QwR6VFNld6IqMU5DLFMD4MscgBweRg2D5UbKM9MVBHZd9qTg086+tNkUCDnNEWxSjQOPKgSHONxR82KAosetFhXNttRq3maRg0AvrRTnXpSSpHekrtvvR857moBigRkURcdt6BfANAQpxcetNK3nSgwqUh8ZI22ohKEb7VNs+Vx0HzpohB0aorqLfB4jGT271FLqFOSenaoT57Gkgt/NUwLZ3yfhNCnre5K5UhT8xQq6OY7emaaLnspp0EGj5h5CuzkjgnOTtS1cA5xT2d91FKAQ9VB+lAgTgdqDOGH2RSpI02IUCksq46YoEhVpadcCiEa4+0RTipgdQaBQ+f0oxRY8qcRMjNAQxR7djRlc7ZoghHeoCYGgBSsbdaSW5TvmgWq04BSFdTsDTyLmikMxQbRs/mFG9PQMJoi8J5iNuU7EHyI7GuTbXs1nqs9tqD88PPmKUr0Q7gHHXHn99T9ejkGlTz2E/g3LIqRyqdiHIUE+YAOQexG1DFf1fUeHYZLq71W7sWfnaCBXbnZY+UFsKMlckks+2PhGdgKwG04ojPtHe6iHvqNf4WSQ4540yAT5Lg5PoK73tg1m30uwuLeyg9zlv41hhhzkwWiOR4LfMhJD2YnPcViJmZc5zk9c/rXTnn4K1LXfaBPd2MOnW8oitRJlooyeVsOSG33HmB2qvScRQzTG5KrJICCC6A79AAfLHaqQ8zM2cnfvTsMpHfAHaunrGdXaDinVlKLHqNyixD4ERsbEYwK60fGWovJBBLqdyY+YO0eejdMjyODWdC7wCE6nuactrgpJzkjmznc1PVdbRoftF1GzvDDLc+LHGpRiyZGObbP8ANjf1Gdq07hj2j6RqDJBLMLc8o5lmbo2SPgJxzLjBwdxvXlq01BhKW5zyk5A9c9TUiTUZGblEhKMckfLYfrWLwsr1/qHFeg2cjRyXoeRHCSRqh5l9fUDbPzFdYYdedd1NeTdM12ee9Kyy7IhJDPlgMnYH7q3f2MymexuWSU+G6hyrHq2diN+pHX6Vx6uXG/XZq8OtNnFPyLtgUwwNGSScUYPkdqSVpO4zRTv1osmkAnO1AlgaKNiaRRljRA1AM0RYij2otqAgxHQUXORQ77UTZqAyxINJHNmgM0DmhCgCaUFpALYG9Au3TNRSmQZ8qFJZ2IoVBF5fKhTvhsOuKNYWbuK765mgaWpp9bKVlJXB+tNvbSL1Uj6U0FkEYoEZGO1I5WBpa59aISUx0pQDClZob0BDNK5iKSQaGaKcDGjzSAaPNQLFLXFNZpamgeRVJ6D7qeRBnpTMZGetPodtqio2q6fHeQ4JKNnIdR8SkdxVF4y1y+4U4fu7hQt3Zqu65wnPkFeUj7JJxtjB327nR3DNEVUZJGfp5V5h/aW4llv+Mv7DSZ/B0sGNlDYTxGAYtt1ODjfp0rfE1KzzjHX7jiDWpdTupC0josSDr4aKMKgPoNs1wlg8WTCq2TT9golumIBOBldvxqw2FqkI53UZ+VdL1jXPHs4MelTP2x86VJo86jO/r6Va1kTqB/2ptyjPyk4z2FZ967fhiqrp0ucAZ770b6bdDcKfuq4RQRMcvGpPqK6NpHCu3IpHyrP5Ks/jxnapNGcEMCPSnlkZcMcgKOlaZ/ZFhfJ9lVJ743qNNwcRazIYFdCPhdTkr86n55+2ev41/TPlu2RWHNu+MnyAPT1rTfZx7QW06aOzlSW4UlVRFjQkvjbqMkA+WD61l13beDeSW0nwlGwDUjTWmtZ0bOCp2IAO49DW++Z1HLm2XHtfhzUJdT0qO6eEx58zgkYyDjt1qey75rP/AGIcTajrOhNZ38oujAitDM2ecqcgg564I/GtBOa88rVmUyetClMN6Tg5oggooiBnalb0RBpoQy+dFjyFL370FAJpobIHlRYzTzLv0ogtQNcu9Ey09y5omWpqmQvrQIpzG9DlPepoapDZqSFoFV700Re1CnmRe21CoJUtsmCXYKPSovu+SfDcsPlUUyuT9o/fS0nkVOUMQK9Ejm6dtbSLHzeJj0qTGsaqWlYH5muStxKExzHBpl3YndiamLrozC0LHlABpkxxfKogY0oPjvVxEkQAjKsKQ8fKTnFNiQjvTizEeR+dFEq52AzQMP0qRDelAV5Fx8qAu1XrED9agjFCPWjCnyp17kO2eUCiEw7imhvl9KML5U4ZVPajWSLuDmmgKtPxjtSVMZ74qREF7EVA5GUjVpJNo1Us5zgAAZJP0zXg7jHVn1jiDUNTIAN7cvMB12LHA+7Fe8bi1iv7K4sZF5kuIniK5xnmBGPxr5/3FvLFftBcIVmhYxSKeodTgj6EGu3j+qld/hyyjitjcOuZH6egqa3MzE7+mKf063KWEYxgsvNv2FQp9TsYX5RJzkeQ2qX5ejiyT5SYbeRzuMD5041uySBtsVCTWLU9JMGpqajE6558g+Y6Vi7Hbm81JiiYmp9rFvXFm1JIQWLbDyphOJ4I2ynMfmKmW/S3vnn7XG2V0cch3q1afKWshkAlgRv51mdjxnErgS2+R33rQdAvLPUrYTWMocDd0z8S15vNxeZtdPF5Oe7kZv7QNJaO+98t1IPN8S96jaRZLcLaYRD4k6ZB7YyDWk8a6Q0kPiqmVdCyt6r2PrVR022MV/ycg2b90pHXf+pP31rnz+3GRy78Pr3r0b7O+Ff9GLK4Ryr+PyYHXl5cjr65BqzEgdKcIIhjDLynkXK5zjbpUdwelbkyPLbtE7DNJLgdaSwpts1UPLIpNLDjpUXelKxoJLFcZpGQDmmuc4pLE9ageLZoU0p9aUrkHepVLB3oHelo6Z+Jc0stD2FZWI560NzUyMQn7Qp+O2jY/CQ1ZvWNSOaM9KZkLg77V2ZbVRgCod9aSrHzqh5aTqFjnFznc0KWtvK/2UJ+lCrrOEvbqNwSPSkiMAetMpdHvvTr3YbbwwMV6XIR5sbnFJA9aDTBuwFJJB6GgdABpQiJ8qZHzo+c+dFPeEaIpjpikc21Fk+dQLIbPSjINEpPc0rJoCx99DelfSjqBNGKFGtA4hONs1JiJ75qPHjapcIBoJdsxDA+VeMfaxpy2vtr4gsEHKr6qzD/AO4Q/wD7q9Ue1DiK44S9n2pa/ZojXMHhpFzrzAM8ipnHfAJOPSvJut6zqHFHtCt9a1HwGurqSHxZIo+QOUAAYjoDygdMDbpXXj4i+t+y+LZ3hthbW55efZsfyjoKp/u0n8TYNWXisTyX7iMcxHTyquTxXWSrtk9uR9gfXzqyt9Q14BU7k/1rpWDkAIMmucsUm4aQ+gyTXc4ftDJMplxsfKp39NeOfJy8tJRbiRweU1xZYU5u4+taNe6cZ9M/d4JHQYqg6lbSJcksrKv8uNvwrPj61083GDtdPabHhKHPkG3q4cAX7aRqyCTmUZw6t1xVFtbYeIreKowfMg/fVp0i2u7l0L6l4/KNldDkfJqeWe3Nms+H46lx6HgtLbUNNmgADB4i8O/2Wxkf59ay+NYLXXrKWV0iVLyMFpGAVVDDOT5dau/s2vnIjinbm5QBk9wBj8qpnGOmFLyWOVMRW0zHPoD5fIivi+GXjyWdV9Xy8/k5mPS0d5aahCLyxuYrm2cnkkibKnem5OtZd7AtQvm1biTQ7+4Mph8KeAZ+FU+yOUdgVKGtRkGCa+lx3s18nzeK+Lv1MsBmklQaUQaTv5VrXLA5NhREbYxSgTQIPlWdU1jFERkU4RmlKgO2aeymAKP76k+AOxpS24rN6hiMKLcGpLQgUgoDtU9o16mwxz1qVBdPF9kio5Si5D51PgidJfuwXIXbypD6jOwxkAfKovhnzocoHWp8KkLduN1xn5UKivjzoU+BzFCjoBS8A9hTYzShXtrzgUz2xSlj6UYzSgazqgAB1pIRGOQTSvpSgaBPIAPtGjC+RNKJFAYHU1AYXHelDFAYxR4FAa46UZosYo8UAoxRfSgKB5BUmIVGToKkxUFC/aVSZ/Y9eLECQb608TA6L4n9eWvNWgGN+IIiB8MQZh6BVIr1/wC0TTRrHs84g04JztJYSPGO/Og8RceuVFeNtAcw6zzHIWRSFPmDWp8x34v/AAsd+/jR5G5up7VzJtHhYlipGfpUu6uuSRm7k1EkvXI+0aWuvMmIslhBbgnYV19Ht0hi8aX4VI+EHvXHNwzXCSModUYNynvTF5qlxNeFiD4fck4+4U+12S603SwlzB4SOobGR61x9ZsbdWIlQBif4hjeqjFrN7Ai+6nJDcxycfdVjbXm1nR2t7i1YXAIIk5emPXvXH1vPWu3vz1MRU021D83hJ91djTYoo2HLGBiq/DdurGNyciuvY3R5hvmr1qc5+mlcFrz3KFB8X8WPI7Z/GuN7aPeIJne2ccrFGnAyCvQZ+RIUH/vXT4IuVhkSUkAup38v84rh+0mWfUJbkQbLNIiM2eqAZP3kDb0r5c+fO931xFu/ZvjlutQudWbcx6cbZyepxKOX8Mj6VsUqkk7VQPYPpQ03T9RjjJMKpAqOw3YsGc5+WQK0ORSSQK9njss+HzP5fz5aislJKgetOSRvjamzG43INdNjz4MBe9KAU9CKQiO3QE0swS4zykVLTB+DzdxSeTkzRcr+dD4unWs61IdhKnY9af+EVEHN5GlHmbesqefkG53qPIV7DFKAPzpDLvvUDRPlREkU5yEnpQMdUNZJ70W5p3w8dabcgHAoG2BoUo7mhTRzQPOlAUkYPeljFe6vKMUeKIfOlDHnWVgUYoUWTRS8UOX1pPNRhqBYFKxTYJpQJoFgUoCm80oNQKIxQzRc2aUpFA4nTpUiOmFkA6LTquW7CoqbbMvNhwCp2YHuO4rxdxzYNovFl7pkasItNvJLVCf5Vc8pP0Ir2VG2NxVI9pPst0LjJ59VU3NprAgfDW7gJcyBCI/FUg5IIAyMEjY9q1zcalx5WubgSMQD3qLJIQMk4FFKxRsOpR12dT1VuhB+uaTJ+8ixVs+Xbm/BdtcBwQi59TsKbuI4JJPjn6/yDOKbNq5jHLIVXuF70qO0tCRmedT9K3MTLTsFtAJAWuhyjpygk1YtPuiITGssNyi9ArcrD6VwIrK2Vv9tn2/wgfSpg06wmAMFxcCT+Yv0/CpZG5zeUy5eKV+aMMp6YI607aFkYbnFcyW2urV0Ek5mXOQ1dctGLYDb6Vy7b5t/a3cL37svhBvhxkGrIdI1HUbGaaw0mfUljki8eOEBpFU5yyjOSQcbDfFUfhd1ihZwQe+Mb4zj6Vvnsdt2GnaheO3wyyJGozkZUEn8xXzu+N8uR6Py+vj12eAdMm0Th0RXCMlzcyePKjdUJAAU+uBnHbOK7bTMOmKN8U0xBNemczmZHg77vV2lLOwGMD7qDTsewNNEqKUjpjOKhAad16KPpRC5lPXGKPmU9qLY9AKhgeKcZ5VNF7wR/AtKUA7FRS1gU7lhj50Uy1wzfwgUXihR9mnZYYgMh9qbKJykqc1PgJE/wDho2uABsgzTLBielEQR1oHhcMeuB9KIuScimwhJp9Y+hI2qAsOy9sUyUKncVKBjXrtSJJI27/hRcRn2GwoUtinbNCiOMoPY0rJpvmNKXPevoV5SxmlZPnSQKMCopWaMetEKUM1FHtRg0W+aMCoFjPlR9aSAcdaUKAxR4FF3o6AwF86PbpnNERQCmgcTFOqcEU2iU8qGs2tHY2qTA5VgQelRkXpTy4BpsMeUv2jeEX4Y47mv7aLk0vWOa5tyo2R/wDex/RjzD0as4gfmXANe2PaRwfYcd8Iz6FeyCCXIltLnl5jbzAHlbHdTkhh3BPfFeNOI9E1ThTiC60PXLb3a9tnAZQcq6n7Lof4lI3B/XIrpL7NcXDcZJXGDTU0MrYKhgfSkpdrHJlth3pxtTjI5Uq5XX3hFtaX7N8JJ9M4rp2cM6OOeOTPfIrnw6gY5w/MQPIV149cid15huBknNSytc9RIZHm5Ubb59qjv4iv4ZJAzual+/oymaNcrnbO23em7nkkVpmYcqnJ37muVv8Abey/TraAvO8AUrIxcL4Q6sewr1Zwxpf9j8O2enkASonNMcYzI27f0+leefZLpvNrVtqt7EFEbg28RPfs2PSvUc3Lztlc15J3L5Ln6Xy82cTf25zA+VNsKlyEE7DFNuFx0zXXXnxEPyoZHlUkIjdqMRIP4c1m0+kXJ22o15jsKlMqcvLy43pPKg9KmqiMj83elIpzjBqUVXGdqSAAMg1AFjBGDvRGIDOaVzeopLOfOgIIBtjanAYwMFDkU0OY96Mk9zRQflYjFFIWK4G2KMAUeaKjGN+bcGleAakc+BRc+Ris6uIvgnNCpGRjcUKnuuRXcUoDaiGDShX0niGATuBSsGk5PY0oE1FKAxSsUQajBqAwKUFpOaPmNAsKKUFHnTanzpXagVyilKFHWkrSx61FhYZcfZo1K56UEAPanVXI6VitAmOwpwDI6AUnkGOtLRVx9r8ayFBSdhTqRHuRSFVB/F+NOx4z1++r8iRHGQM5FY3+1xwyuqcD2HEMMWbrSrnw5HC7mCXbB9A4X5Fj51s0Yzj4hWN/tFce28NpNwPYSRNJccqahIcEKMgiMeRyASfkPOtePfYzXlKVHC9SexJqOeYZI3rs38OJmGMHrXNeM5r1SmGOdsY8+tPRSFDll5yMYHNjv3+lAxnlBxRrHv602GVOs7i5PIqyEDGB8WAN+tdvTFijUvM4LofhXqAc/j864NujLghiu+2O9dbTFIfm6nOckd649yV18e61r2bXniXtujnmKupwfLNTuBPadxXZ+0C50TU71tT033yeMJOQzqokbcP1GBjA3HaqXwzdyWsokjcxkjfBpHBAhv8A2lT3Usixwosjsd92YhRuPqfpXk8Pizvq/wBvX5up1xzK9eMqOA6nKsMqfMU2yAdqrS6/FoktrFduTp7QRgy55vBOSOY+a9M+nyq0k8yhlZXRgCrKcgg9CD3FZeXvn1RimDsaS2emadZt9xikMe4qs6Rv50eF7neiLAedNsd6YaWVXzNFyrjZqRzHNIJPepinWOO+aSJB5U3mgMVA6z7bUQkB70252pqglF1OxIFDmX+YVGNJ70XUotH3cUnxYx/Fmozb96I1MX2qWJov5vwoVDYeVCp6RfaubjyoxSaMZr3vHhY+dH3pG+d+lGKKWDSs0gGlDNAoGjDimyTQGaB0OKUGpsAnvSgMUDgNKD7UgLmlqnpQKV3HTalgsftEmgqGnVjJ7UwJUGnUUmlxx1IjhY5OOgyT5DzNAyqfWn40JNcDVeNeEdLZkm1mC4mUEmK0PjMMdckfCvzLCs04z9tJvs6bwsslkrLmS6cgSqvcjsg7AjJJO2Ks4tXWu8baz/otwlfay+FkijxAGGAZDsv0HX6V4M4g1W6udSubl5Xd5pC4Z2yxOSeYn1OTV64k4hu9RkS2nup52vJVMjTTFj4aZPc9SfyFVDj20jg1OOWFQIyBGQCCMgdcjrneuvPGRElpBPEk38yhj91c6dCrHPQ980uzkPuyjOwGMUtyDsa5/T0SbEZUXGAc09FH8QJxtRKoBp1cCmtTlIiRM571PgdUAJxXNRjSzKFGSazZrU+HWuNSMEB5Dg4rs+zSzu1lOrSc8UJbxOcnlBC9N/nVS0i3Oq6tBaYZ1dwoUD7R8vlXoU8PWcGge7WsEalYt1X4Q+B19D5H6dKs8fxkYvk3r5VK947tne/0+WUujLyQED4c7kkeQyen1FWP2d+1P+xtCFncrFqFtGQY0afw3jBfBCnHTcHBHnisP1y1nt7nkkcq2ObLIQQTv+vnUeG6ura3aZZGIXA+0O7DH5VqeDmT4Y68t6+3r3R/aVwnqDKk80+myMNhcJlf/EufxAq22zW97B7xY3EN1F/PDIHH4dPrXjrRuIYH8KPVGkuYkQkoV5sluxB26Ab7V0H1WHTz/aegjU9Fkz8DQ3zjPrjpj64rF8LOvWjRkds020Z7V5/4V9u2t2My2+tG11m2G3PKyRT48+ZTgn5itZ4d9p/BWuIg/tI6dO23h3i8oz6OuVP1Irj3x1z+lix+Hv0NEyYNTUWKaET28sc0R6SRuHU/UbU08XfFcdbxEZc0nGDUh08hSCm1QNEUggZp4pSOXei4bO3WkjenyooggqavqaxRFd6e5BRFRU9ouGSMUKe5cihWfZfVyeUUYWiBo8nHSvovGVyg9qHIKTzE0YLUCglGFohzUe9AfKB2owo8hSfi86UM0BgYpa/SiVc704iGgNV9BTqLmjRDUqCBmYAKST2xTQ2kfpTrCKGMy3EscMY6vIwVfvNUziT2g2FpdS6foYW/uItprhRzQxn+VT0dvwGO9ZnxvxPrd1aF5FmlaZgmWmUco74Hbbyrrz47Zov/ABt7XtA4dzDpts+rXGNnLGKAfXHMw+QA9ayPWeNOKOO71be/1IQ2LPhbOBjFD5kkLktgfzE1mmsXl3d3zyvA/M7E7yA/L8K7nBz3cdzGyWoJ5XI5nA7AZrfPEguep6fZ2OizyzTQQWsC8z48RmY9lG+Mk9AB1NZRLc3V1cutrC8au/MUAyfQE96uHGmoXItYkuo0FurZ+HLcznvjI7bff57cPSuNrLQ4+bTdBiuLwbpNdABUbsQoyTjtuK1ZJ9Cz6dwv7pqtqL6BeaGzQyBn/iyGIIxscjHfrVT43sj79OsKFEA8Uxg5XOwyPIkmm4+LdWv5559Ukg8ctlWFuoQgjdSB36EZPnUM6nc3LsryludgSG6coOSoPYd+tLmCBbF4yUZSpBwQRgipRfK9K793daZrYzdWg0u9C/u5gD4UoHQN3A8jvjzxXHktHUkDoPXP41y75yu3j61HDA9KUGGBtTq2z46Cle7HyH0rm7Gg5xSGE8wYQxSSkAk8ik4x1qTLFBbwM8rmV8fZQ4Vfme/0ru6PrHDmlqs7vJqV3CmIoo0KRNJn7ROPsggEZz0B61054/tw77/pYfZfwjniBDqEfN4MBkMZJBDZx6d8jbuprVNQN7Y6RcuOW5hEThcyASLt5nZvwNefbTiPio302o2WpXFtJORlIm/dhRsoCnOw+/uetdxvaLxXBYm1vms7pJc8zeGYnPmcoQD91b2MJ3Ekiyamyi3nVjygqyDsoHc+lNzWdpd6ZNb363UEayQbKir4hHMQoOTj7Wc+lVDVeJ73UZzIYfDcknednH412NCm1XVjawS3SBfH5lxEOoTG/ntgUNXuy0vRbKMR6dYKjt1mdjJJn5np9AKqnFVj415KZbi4mI5UAZy2O569B0q2rDdWtu081xAFjXJJiOc+gzVB4juHuLl4WmkYBzzHPKGOdzgf52rfUkQvQbGA3KxoHYZyeVsKg89utavw/otolss0qSCSQbKSCUXsOnl19azngvT7aa4ijMIYFx4hdtgg3bOfoPrWjSSWUcR5LeEIo3YKB91SczpdxOleXRZfE0bUprG5I5maNygC+bAbN8iKsXCntV/1sabxXCqqTiPUII8Af/VQZGP8S/Ud6xjWtQZUaW3mlgaQ8+zZXH8IwdvX61Csdf8AdHzqcfPASPEMYPxeQx1Hnt6dK83k8U6dOe/7ewiqNGssbpJG6hkdDlWB6EEbEetMsOu1UL2K6zpraZ/ZNvdzkJM8PhzMWAkzlWTsA6nBUbcwHc76HIuDXzurZcej1QytJINPv1pLGs6Yax50WDSzQFTTCOWhyCl0MEjas2tYTygChSt6FTVcAfOljpSAaWDtivrPnDGKMUBShipaotqUKAAoxipoAG+1LUUkU4vXemhajeno13puP0qRGKzauHoEyelYx+0F7Rlsb7/Q3TLqWELtqMsJ+KRyMiAEdgN39SF7Gte13U00HhjVtekAK6dZTXWD0JRCVH1YAfWvBGsajcX+qR3U8jPO3KzsTnLkZY/MsSTXXxc78pWq6LxBaw2rr4UxHOQuFwMDAHX5Vy+KOKvjQJCeURvgM6jcjGdqpFqZ/c1GGx51C1HxS/xZHw16va5jLqHU4Z5eYxBd87OKt/CN/arLzNHMAsGNsHdmJ8/LFZchORXf0hJ/DkdQdzj7hU0lXLjS7tJbEKsMhYSJgnAA3371mssg8XZUAH1rrasJxGgcEczcx+grhlGLdDS/NNdqyuYmhkjck5ww5QB2+vlXN1HlEo5AcY86m6Tp11cOwjhdgFBzymnNU0meFUaQKuTjdxnpUxftzbDUZ7QCPAlg7xP0HyPVTXQg1RFuC0ZJib7ULfaX1Hn9K5Ii+LBIO9diw0lbhGEscrIIw5ZUOV3xnNLNJbPp1opoGiEqsvIRnmztjzrj32oLcScqv4cCsNsZLeuKhOrxTyWRldUEpRg3UkHG+KeudPaKNfiG5x0I/MVicyVvryXqYa1K/M58OJWWIefVvn5D0qPA2Gyc7DsaSYzzdV++pdjYzTMqxrku2Bgj510cv27OnXhjtkjEkigDyBFMaldmSQ5lB5UxumOvyqYmiXwTIt5D8hmuLdW8ysSyMMk9R5HFTGrQil+MEhD+FXnhLU7a0kjkkjjxFFzf3n8TH5eWKo1raSyvgIcAEn5DerBZ6Zepaq/u0vxjm2U0SWu/xRxbLPHFDBMY4+cPyrGMbb9ScmqVPfTzynMrHJydgKf1W1uUlAkjdQEz8QK9/Wo1talpACHG+5CE1b8/ZXX0rUnt42TlDqO7jJJ7/wCfSpVxrsgt/DXnTn2PLIw277ZqHaaczW4bxUBbfDEr+YqHq8Hu/N8aE8wjGD6ZP6UXTzazdTzHmkZ4id42Pl2Bp68uzcS2cKZ5OfxXz2I3+7A/CuFGDnrjzqy6dpVxLpdzqngSvH4bQxEYx1Ck7/M1KT5XD2N65dRR38XvUis8yODzfZJB3+hw30r1XoOorreg2mqABXmT96g/glU8rr/4gfoRXkH2WwMmpuGhHK5UEmTHXK+XrXp/2d+LZC402eMxpcD3mL4+Yc4AWUdBjorffXyf5POd69/j/wCXjn/SyuKbYCnpRuaZavOpO1FmgdvWhTQM0YbFFQ3FFgc9CiPXIoVlXABowaQDRg19d805mjB2psHajyalinATR5NIBo6mKWCc06maZU7U4jKNsioJMQqXCN6iRHO43qbB1qWGs6/ai1N9O9jN/ZwnEupTxWxwd/DDB3/6VH/NXjrTYTLqVtGSRmdVJ9c16M/ae1r3/U5tHjcGOwSKAjOQJHZXc/T4R9DWLrppsdbiTwgHSUcqk4ViG7H18q9XjnrzGb9rvFw1EYEQTA8q4+OJTVa4r0I287gSRHEQJxFjGWxV6tZ7tVB92jJ7DxOv4VUuLbu5ke5Z7PkPiCM8rg45Rn9RXeyYioafpoku0QyHdgNgPOtI0DRIV0xHMlw3OxJPiEbZ7AVQtHe4bUI+SBQQ2fibHTetQ0J74aXafu7Zf3YI3JO461nnLRXOL9NtoyMtPlYScGUncsB+QNUtLGFpt+cj/iNXHjRr1pZyzxKFMaDlU+TN3PrVUsIbqW7VfGGWOB8HnS/Y0Lg7RbAQyu9ojkMq5ffGFHn6ml8Yw2kEUUaW8KlFeTZAOg5R+LVN4XtLj+zneS8kw0z45VC98eXpXA48ghE8o8WdisSDeRj1Y5/KtfXIphVPePhVSAcdKtWnSoLGSNiFV44kdvTBaqfDBAbj4icZ65NW+1sbNY7pFLO/hqACSQP3YGfvNYWO9oXCuirJBqrW6yXjwrku3Mob+YL/ADetRuNo44xHGEUckbvjGNzhR+dWa20yzit4V92jXCjouPyqmca21p71eMnOABGijnbY4JPf5VuzORTTAjzf3a+Qq+8HaXp5lDSWsDeHCD8Sg7sev3AVQYrUGYcskg3/AJzWi8J6XLzXLLdXGByIMEdkHp5msz7HX1dNNt9NuZFsrbmVCR+7HXpWY60kBuOSO3RVQBBhfID9c1ovEelzDT+Rr+X97Iq4Kg7Zye3kKznUImN07G52LE7qO9Xv7EjQdMiuFmZoQcLyjbuxAH5mtJg4e01IkQWyjlAG2R+tVPhK0mkW3jhu/tzjPNGCMKMn8SKuuqe9WmlzTPeHITlTw0CnmO3XenE/sUHjEWNvfMlvAiHOM9dht39c/hXL0dfElIXG4Cj5scfqaY4iig9/lVE3Dlc5322/SpfDlhH40DFpFzLzHDEbKM/rWKReo0RY1HIuFGwx27VnPE0nv2tPGOkJ5BjuxOT+O30q93ESwWtxO9xPyQxM/N4nYDNZvpEdxc3KKyl5Jm3b1O5z/nvWulpkwss4iRPFfYYAxknoP8+da7rFmmkcEWOnqVHLEAx82DLk/eTVE4VsBecUQoc+Hb5nlx5jp/5iPuq7cc2lrFp9jFyFsRSMSxJJ+z51ikV7hK+t7a/VGnRSXxu3zArftJ4gt10ux1JLhWkgZZiucEgjDD7jivOmgmCLUkARQ2S3+furd+HsNw5LAyhgInAB3GAcj8DXj/lc7Hq/j35xrs0kPKHWRSjAMpz1BGQfuqMZYif7wVXuEbg3PDNsCSWt8wHf+X7P/lK1NevFOJZq9d3m2Oi0sQ/3i/fSDcwAbvn5Cua3p0pFX8cZ/JXU96t/5m+6lLc2zf7zHzFcgg0ME1PxxZ5K7LSwLjMqffQrjYI7UKn41/Iig+tKBqKs646b0lp27ECvp5Xi1NZ1Vck0j3iPtmobOzdaAq+pqYLhfI0l7gtsoxUejq+pp0Sv/MaWjE96YFPRjpTBMgYiunYO5lRebYsB+NcqGuhbypbQS3chASCNpWJOMBVLH8qmDyV7XbhrvWtWuA3+sSSyyFh3JkNMazcxiOC9YAiQxyD64NVbWNakvbySSVw4lwzHoRkcx/FqVfXrSafDJBLzC3RkYHcAjGPwP4V33K00+HWNOiBL3kJA64bP5VR9e1i1mVVSXZ3dzse7fLyArlS6pdeA/LM6grtg4/KuFPczORzSM2ABuavtazVj0i8tkvFYyqo3Jz8jWjaRq+nR2FuFkkk5YlyEjYnOPlWMWtxMhJSRgcHvVgF7dGFFaaQgL05zjpSXCOnxdrST3U5SCYL4zY5xjooH9a42j6nyX8TtDlVcNuwHQ5rh3bs8hLHcsfzpFsWDgjqPKia2HRuK0h0a2j8O2VwmTzT5yT6KKqXF2uzXV3cHmt9wg+HmPTPmK5FmswtIxg9BXK1AOJ5eYfxD8qu3FKS9k5/tp8yDXetNZuFuSDcRqGZM4j5gdh1z8qqeDnNS7SF3uE65LjH0ArJK148WyBABNaN3/u3FUTiLiK4vJ5WZrf45STyBsbAAVHkSYIThulVyfJOTnfertq2u1pt+xuEDiNgTjdsVp3DHE0dvppZ4rYGSR5N5+xO3byrGbYNnIzsM137RZxbxoA3TakuJq68Y8ZSTusUaWwCRMQVmJ3O3kPOqDJqMks3O5GCegI3qPqPi+O/ODsAKhxkhgaW780aRwtxVaWMYkk0q5cQW7PzI6Dcnc7kdsADr1qVxfxW80axR3EIXxASohbG2/Un9Ko2l2ks4adY/3S7c5/i9B+ZpnWS3OEOTyjJ+tNyYCm1Caa4aZ3UksT09asGiasYniDRwsAjdJOXckDv8qpozmptoX5zjOcAVklXjiHXc8L3UfhKpnxFlZATud9h6A1C4RspbqwuriHkVlXCSMM4I3OB55/Kqvq8jiCCEk4yW+7b9TV34ZuodN4Je6ldVyGwM4LH0q/a78i4RvkspdRn5PFlnZTzs6qAMZx95NSeOOIXupYI828YRHXCksdx8sVStKkkLP/iOTStVEjSRuwJOcE1F0mK/mS8EoncddwAK2LQ+JzFZOhu7lSloCRlTuUBx09aw+NHklCKMs5Cgepq/2tndyzXZWJ+XJQYU9AgA7elcvLzOnTxd2N49iuq+/QatYmXn5PCnXIwcbxt/0rV6kXFYx7BZZrXjI28o5RdWEybjqVKyD9a2ibY18/MtkdvL83TDLSCtLZh1pBbejmGKGBQzRZFCFYGKFJyMUKiq9zilBtqj5pQb5V9N5EgMKUGqOGpQei6f5sDrSg2/Wo4cEd6Mtt1oakhhTyNuKhI9PRvv1oa6MLDzrh+1/UX0v2P8U3UT8krac9vG2ejSkRf+811oG361S/2ibpYfZW9u3S61C3jI8wvNIf8AoFXmfKPItyxW6ZgcfFtT8V0RbTxOdnw2fUf/AN/Cl6rbstwuCDlFI2x/CDRvZH3VJQwAbfB2rTeLNbaJJPpcU6R3EgkgVwUhyN18yRVcu7JklwIpOg648q1TgyQycDaYxYEx2zREeZVmH5AVRNZeNLoAlQORdu32RVLDOh6JLdMii2Zi0iqAJAOpPp6Ve4+EJiu1ng9PjuAPyWuTwTfWUd1AJbmKMeNnd8dFNaFcatp0cTSNfQ4UcxIYHpW+ZL9p9MW1nSZoGGY40zzH7ZP8RH6UejaVLMZSREMRsd1J7f8AepnEGp200icsnOeQdAfUn86VoF/Agm+GVspjIQn+JawftoVlwqEtow8sQPKN1t08vXNUzjHRBa3dzidivOmP3ajqpPatJi1OLkUJZ3zbf/BI/M1n3G1/JLeXTGzuE/eqAGQdkI863ZMVULawDygeL9eUGrxougWlrm/vdS92toFkklcopAGQo+HB6+Q3NUu3lkaX/Z5foB/Wu3rtprWtQhNM0+9lFoisYkXmLDpnA71kX684Zin0R9QtryGSB4fFR/dkwwxkHptWV6vprwzBOdMhF/gHdQf1rS+Hzf8ADfs+utO1O0vDO/iMQISUi5wAFB/E9sms+1+7ibUJcJNgNjeMjpt+lXqT9BOiaNLcLLh48hQP7vPVgP1rU7bhHw4UBltCQMbWwGKo/Bd1Cs8amKdhJPGvwxMdsk9vlWvR3kXgtJ7teMqAscQEbAeuK1xJfs+mQ8W6C8F3dHxISvihAVhC9F/71C4Z0WGS6Ek8z8kYLEKAM4BIHSunxpqVzNdlfdPDyTI3O4zlt+2cbYFQNAuNQfxUS0DlwI15XxuxA/rWKfa+WWgxf2VbolzdKTHnAfbJ3O2PWqTxdpIhubjluXbEojXmA6Bc+Xma0tLm4SFFbTLgYTGFKt+tZnxRqgmdna2nTnlkbDJjuAPyqVarMdk7y8qsh3wMrVq0PhyeaMyctvys5AyG7HHQGq/p13CtyrtzAKeY/Ce29aPw7c2Xu1rH46fZAPNkbnfv60maSKF7QLNrPW1tOWMeBbIW5CcAtk9z8q58134unW9nGpxnLHqT/TepvtCvUuuJtWlibK+8BEOeqphR/wBNcvT8rJ8W2+KVFw4R0R54WmMKAFVw0rnvkdB8vOpmuaI0VqZPFjXlZThYh5+ZqdwveW0NgYpJ40Jg2BPkx6ffRa7fQSaZIE8SQ8oPwo2Oo9KjSn6bpwbWYozK+0o6bdDWwaDpNj4cxPiEtO4BMjdBgVlelTT/ANtiSO0dsOxGWA9a1Dh+7vjatmzQgXLbmbfBPyrF+a1PpYfZ3arb8XaVLG5wrSRsrHP+6Xf571q0rb1jnCN/Lb69Zy3MDxos+7KebHwgEnHyrXbpwJGHYGvnWf8Ak6j0eX/Xmku/rTZemXkHnTTSVfVx1L56LxB51DMvrReKfOnrTUxpPI0KhGWhT1NccOaUHFNEgA5NJDEnZGNfS+HlSQ1GGpMVtdSqDHbufpUuLSNSbcxKB6nFZvfM/azm0wGoZ2roQ6JdneTlX0zmlPos4B5WY4/w1n8nP9r6df056tTsTb9akNpNzHFzFWY+lPWemArmd5PQJtV9+T1ooHwRWYftSNJLwvoNqjlA13PKcd8RKo/9Q1sSWlsiBUs3duxLEmsO/aqkudPfhaCZDiYXLhSwHRohV46lq+tlYNrHLDeeE75KovxEYztVg4ceK80CSBgrtBJkY3PK3/cfjXB1aRLmVJRzZK8p5hjoa6vCcCmQojGJ5I2HMvpjY+darUW7g+zgn4bkSXnYQzyjlEhCgFVPQfM1SdYtbdJwFjXJRT59hVm0O/m0u11Syk8J3aVWRmfk2KkHbfPSqTqmoTT3POXQDlAHKD0AAq7pVy4GtoTd258GMYduq+S1fbxESwmPKNo2z9xrIuGNZltbqJjclOUsRiMHsPM13NU4pnksp199mw6kEBEHatc3Byte5RcBRjCog/8AKKk8NOoL5x/B/wBa1U9QvGml5mlkbYdT6ChZXhi5sNJvjo+M7ipU35eh0YEqQButZ1xnKpuLgF1B95YH6KBXIOvZgUAykjrm4Y1V9UvfGkc8pGZGO7E/maXodezkTxt3Wtl9nhTkvGTBIKLkei5/WvO0U2JA3ID88j9aunDOtraxTcsCks+dncdvRqsuXRsnGcpOiGLA/ezRofP7Q/pWMaifEvHJCnmcn570/wAQ8QmaGKMJIAG5sCd+w9TVS945pc8p9PiJrXXXtdPptHszsozLbPKyAJzzEkgYwAo/FjVr4w4g0ax0sWz6jCXnkCFUbOF6t09PzrGeHNXlsbeR4oYgxARGKcxGNzjOe9c/iTX9Qup1ElzIwQEgFtgTtVnfrziX5Pa1q0N7eSTeMvxMW6edWr2diF7y2HioSzNIRkfwjA/FjWWmd2bJ33ru6DqRt7lG8GF+WP8AiQdSfTFcq1K9AScqwmQn7K5BrGuJ5FZ4xkf3fMR/xEmk6hxIfcZYxFykggcsrjr/AM1VO7vPEkz8eAAB8ZParbqO7piqXYcoIZSPvwP1rWuH4Yx4LMgCInMf+XesO026KyrmSVRzDoR55/SryvE0sGh3gS8l5hbuqho13LDHXPrUnwv6UrXpC168jbiZjIdvM8360mO3AkVXLdBkZ2FRXcTTxK5IUMqnJztUqS5xc5VOnntSsr/wgtvb3EYSNQWRkzjrgg11dTjBtLmInIWJsZ7DtWeWOsTRPGRME5WP2Uz1GD1qdqesyzwvzTTuChB5mAHT0o3K6OnyRxXM0pkVSOm/mK0Xhu8t2sZM3EYxMw3celYkLnCFlRcsRvjPb1rv6LqzLaSryRZ8Qn+7XP5VnPnTdmNj4euYXuYGSRHb3gjqDuEkP9K1u+j/AHzEHqSa8w8J6sTPGsiDAuOYFAEIzG46j6V6w4aFnqPDOm383Kzz26szON2O4JP3V8zy9Xx+W2/t7fX38fOX6V+SM+dNFO+at76fppOeVPpQWzsVGQiAeeKx/kf9Mfg/7U7kzQEZ7A/dV0WOzAwPD+4Uoe7DoUrP+Rf6an8ef2pQhY/wN9xoVeA1v5r99Cp/kdf0v+NP7ViO3sUbJVW/5RUhWtAPhjVR6Cgujld/FzTi6dydWJFe+9839vJOehI0THCsaeRFI/vCKSIEjOTinE5M9MVy6s/TpJ/YzAMbSMT86HhYGDIx+tPKo86S3wjpmsKQhRdhsfWpESQk85HxedMq464p6Nttqin0ii5w2DXm39uIA61wcqZ/2O7P/wCWOvSkTHA6VhP7XenNqGocKMPDwlteDLAn+OGu/gl92PJ9PK7yMMDmIx0rr6Bqj2tyjc0ZCrjDgjqfSufq9nJazMrIRg42OQfrUWAMGOOor3WOEq36veLdXReBWUvAWcdRttse9VKQNz4x0Aqy8AwtqHEJsW5P3llNy84yAVAbp9DULUtOaK6IMidvsqB2pCoOnRvJOiquTvsPlXRu7KcWzEjbB7Zrt8Iackt3ApuZUHK/2DjpirhqGkWQ0+ctLdZMbf75vI1YSMXmjZWwQeg/Kjghkbm5VJ27Cu7q9jCk2A8h+FTux/lFP6DpttMJfEBPwbbn+YUMIt9JvWiBFvKcj+QiuPqFnNDJIroVIcgg/Styt+HtGWNSLKPAGDnJrP8AjfTLK31CdIoERfFbAA6DlSmUUW3t3klVVGSTjqKt/D+gX1xatIkYwWO5dQPxNROHra1bUoUkgUqzgbjNbXwvpen2ug2bw2FvzyRhmPhgk5q8zaYxPifT2sbjw5JYuZVAwHDbnftnyrmaVZe83OFLuVBbCIW6CtF9o1lGuoTyGFAxlUdAMYjH9RTXAVqgdnIXmkeOMH0LDP5Ghh224Okj06EPDe8xTJ/1Y/8A7VTOKNOS3u5cGQcqqMPEykE16bjVCA74AXO9Yx7SZYZL2UxBSrzNg/8ACAPzLU6mDLEiy2OYfM139J0x5JJOWSLbC/3ijt86e0W2jnv442QEFxn5d60/h/TrRNKjeS2iLykynKAk8xz5fKsrIyXWrGWAICyHJzs6np8jXF5H5twa0vjy2szcsEto08OMA4UdWb+gqkrZwtLgLgZ7bUSxG062keVfhOMZzXTv7eVNOYkYDMo3Pr/2q2cJaDZuZWMk6lQq/DKRvjJ/Oujxvp0Fpo1mEnnlMkp2kk5hgL1H3ikmrjKDlJ1OenlRsSWzmpGpgC6x5Y6Uv3R2UMqHBGxO1ERo89jXbFhcyWZcRPygdcbffUOxtS0mGbGQdht2rSdKsdKmX3YxLJKyAqZCWJ29aLIzm4t3hhhDlQXTmHxDzx2+Vd/RtNDW05aaPIfHU56D0qTxFFbQajbW4jRAlsinbG5LN+oq96FHFHZXIEaYLITt5qpqfa4q+gaY4YvHIrsLpAFGckcjHyHlXqf2cxt/oFpiSKVeESREN1+GRhWJaXbwTrKJYlIFwrAEf/LkrduE4kh4biiikKqs04G+f94a+Z57fy2Pdzk8UTZYVBzmm3Tn2LnA7UcoJ6zfQUwwUf7xjWMc9BoVByGY0REadUNKVl7lqM8h7nFXAy1z4f2EA+lClNFGeu9CmQ02Lh87Hb1pQuJcdjUPYbA0Ca9PpHn9qfedu4APypAuSDuRTeAe9F4aY6mtesT2qSL0LtSjesw+FPvqIEx5UTK3Zhin4+V96mpO7DOFFSIpCT9quZGMHdqlwSKKekT2rpQ47msj/aemRJuGEIdspdthVyRgxVrEEq7Vk/7SDB9U4cGw/wBUu/8A1Iv6V08POdaWvMXEXhyajHGGIDNg7YI3x3+dLttIzA0nODljgFAe9Oe0GLkuYZV2fm2P3H866Vhc8+m28ngSgMvNnlyN8ntXpv2xCOEIv7N4z0qaTk5Xd4m5c9GjYdPniubxFcB9RbkgkHT+HHap2n3if6W6MQel5GTkEHdgKRxcBDxHcxggcr4+dZxa6/A5aO4gMljO/wAMjZDKP5R3q0ak88lhcmK1lwI2+06+RrlcAzobiEzSwALC+TnlO77enarTrl1YR6NeObuFmELfxAZ2+e9b5+jWPaytykwDRLuin7f+EU/oH9oNHN4MCn4Rn4v8S0OILi299YCdTgAbHyUCpXDV1aIJi91HHkKoJYDfnWspGpWv9qGNfFgt0fHQsx/Ss543XUjqc7TGAAzsMqDjZV/7VqkGs6YI0VdRtCuNl8XJPrsN6ynjTWLG5uGMJZ+aWRwQD3bA/ACtWfBqHwna3T6j4zTwp4KNKeZdsKpPn8h9a1z2a6s+swXFhHdW0S6VHGkjBC3igg/Eu/2QQRv3rJOH9UskFzDcxzKkts8fMFycsVH5Zq0+z+J+EtA128uWluLi7j5IvDjOBEmeUknYFi2cdsCnNyiBx68t1qKmW8lYyAykABQOY7dP8IWpvA2j21xJaeI03x3I5j4jDIVSfP1qmcQa60+qSyiIKAQqhnGQAAB0+VWPgDiJodSsVeGNwGkOBOq/wgd/lWbVjarjS4YrXlW4ukULnads7VgvF0BFwg97nY+HzfE+ftEt+orVOJuNY10u4ZbFiwiIGLiM7kY86xTiHWBc37kQMoXCgcwOAAB+lL8ibwxYTyzOUuZVYDlXYHdiF/U1rUWl3MFskUd9IQihRmNe1ZlwLqEcd1AHtZn551J5ACSFBP54rUZdetFgZ2t70ADoYDt91TkZZxXJdtdTs10j80xGSmPsjHb51X7ZpzPjlRsnHUjepvEd/FLdM6mQLIWfDKRgljtUDS54fe4+eQKOYEk/Og0LhOe7W3lf3GKVWlbq+/l+lL9oEk101jE0ZtVjhZ+UMDkscfpRcMETaZCIby0DtvhpcHOc71D9oOoD+1kgkVWkgtY1fw3DKGJY4z8iD9aRb9KDqqGK7J5mJBBGa6tpKn9mM7OBg7D03H6Vx9WmMs/NgDbzzXZ0G3STRfEKBmYyrnHdeU/1qVmIcFxyygojMQc9KvfAwvbq6gCiJTHIqczZJ3O3T0qhkqkpJIGK0X2Z31hDyz3E4V/FLlcE7KoApWorHFHitxJOZJ+k3J8KgAAYXb7q0HR7OcWdwpvJscsZGMb/AADB6Vles6iJ9RlmRHAaQsOYY6nNaPoevRNpXMLRzmOM/C6nBAI8/ShKsvDlvccsjJOzN4qHD7gjkkFbpwQ8knDCmcKG94l+ydj8Wf1rBeDdXhkNx4sbxqrRnOQe0nlW3cCXcNzw8fAmWQJM4yp/z5V83y/Plr2f+mO5IiGmSinuaWzHpjNJJA61MctI5MdKLfyNL8RR3oc4NDSRzAfZoUrKsKFRXAMxHnQFwfWnwiZyQKPlj6hR91e15jSyMaUHY96c28qMYHagQS4GabEkhOAhNSOb0ow9NDC+IWHwkVLijkHaiWQE1Igfehhy3SXm6YrD/wBry5NnqHCjNuWtrwbMRgc8PlW8W53zmvP37Y0ElzxBwyisMR6fO27AbmZfP/hrfjvyV55128M2PtA56cxI/GrLwlqEDcKSeKcvaSFOXuQd1/M/dVX1q0eJRnlPyYH8qhabOYXdD9mVcHcjcdOldWdyrBfahjUorlRymJkYHyIcH9Kh8SXYudbu5yWYvKzczNknc1x7iU8z5JHfrXS1a2kjvm51KhgGGe4IBotqdoN8YJMeFEcpj4kBxv61O1TVZJLCROSHB7eEv9KhaLprzscSwAhRs0gFStW0p4rR2aaDqNhICevpV0V26nMkrHCjJ7ACnbC6lhYFGH2lPQedM3MIWVlDqQCRsa6fD2lte3cMasW5pAMKjMdgT0A9KiO8+u3yWz8tzIgCnPKeX8qqVzcTSPl5GY4A3YmtE1DhWVNKllaK6kJAVSLYqMk4HUjzqkXmnvHO4ETAA7BiM1aVCsZJo5Mo7qWZehx3zVk1zUbqawKSSM4JUbnPf1prhfQpb/U4Y/AuTzSdI4+foufMDvVs4s4Wls9NRhZyL9p+aVwp2X+UZPUjvQZXMxLnc9T3rqaM0q3kBVm+HmOxpB0+cy4ESnJ6c1aDwTwZeXb+MbBXRIVP+0AbsSfI9qhIqGt3M7W+HcnmYdTmq6zMzk75O9adxvwvcWcUP+oFfhkc4uA3Qf8ACPOqA2nzeJy+A3X+YUKXpEjxzwlezE9PSrDcX9yls48RvsnvU7g7ha4vLuzBsZXDLIxxMo6YHcV3eKeFJLPTrmU2V2oCHJUIwH3EUWMsuJpHADOxwPM0VvK6yZDEVJ1C1MFw8bLICpwQyY3x86RY2ZnnWMEgsQo+EnqQO1EWXSNVmhtY0YIVVR1jU/mKr13dyXt9c3TADxZObCjAA7fhVk1nSxYaLLP4ylgoVV5WBJJwNiK5OlaVNNExWHYBTlmx2otcS4Px59K6+l3zQaMI1kC8lwWAC5O4GahavbNb3RRwoI8iTSbSMtA4Hn+lEhMz/Edyd+9WPQ9QubLTHWKR1HgNsGIG++arsFvJcXcMCq2ZHC7DJ61eX0No9EuphFcnCED9zgAfMmos1R5mJcnOTXd0qaQW/IpyOT9a5l1ZyR3TJ4TDDdyKvnC/D88+mxyi2jJMRbPikfxD09aUkJ4Mu7iL30xsynlU5U77K5r0H+z9qD6lw/qXjsGaJ4Sdt8sH/oKyjgvhmR7m4hNsfjjIXwm5znwpcbHFaB+zqRbjiS3QtyK1sVVkKkf3g714vJJe69fzPHGtsUFNsUPlUaSbfrTRmIrPq5eyUVQ9qMKo6VDE5oxN61m81dTOUUKiic+dCs4uuaDSlb0oUK9lcSw4xQ5hQoVAeaKhQqA169KfiJoUKuiZAWyKyL9o6CKbXtHeaJXI06QDIzj99QoV08X+yVhPGNjbGO3AhjUsrZ5RjtWfxwHnwoOzdqFCu1ZJvImGSOrA5Gd6u/ENnbeJpl0Ih/rOm20p3zkmNc/iKFCosXbgWziEcxWFEXkjAHIME4z+tT+K4EGizjkQEFcfCN/iFChXSf6jLtRjUX0uAD+8bt6mtC9lVvGLiFxCrFRI/wARwOir+poUKxBavaDf+66PErSBd2lbA2HKpIH3kViEs8clzjxV3O2TQoVvu/I1L2QpG1zHIOU4SZ8/Ngo/6ame2C9hhtY7dpVVjF05gD8Tj9FoUKb/AMVZPZSxNcZ8RSM+db1wC8SaVKyyLgMqdf5Y1/qaFCuc+yOL7TrqFcR+KuRaynGR3wKyKSaMTkmVOvnQoVajWvZnJC72oSRWYQStsc/xAVauLoVfh+9DY3QfmKFCunH+tKwPilFXVZySvxTN+Z/pXb4I09ZL2zOFDG4Ugj/CCT+lChXJY7Hts1FFTT9HjIDZ95lA7AZVB9/MfpVY4dnt1ikEkyKTGCMnyJFChWr9orPE0sb6hIY2DA+R+dTeE7UT2N1KXZOSQDYDJ+HzoUKys+3T4WskHFETBf7vmdWJzuVIrSr0c/Ds0OwJjfv+lChSKynVnT3znLABgD5dhWl8B31m+mJH7zEDyMuDIBjZT+hoUKzSL37MLmA60XWRG8NSxAYHokhqd7DZTcXnEvLggNBuPTnH9aFCvH3/AL9X/wCPVfnx8r/LzA4pkn4t6FCmuAiT2owWx0NChWbVhSc3rQoUKxrT/9k=';/* ================= v3: courses, guardians, English, AI question maker ================= */var COURSE_HEADERS = ['id', 'title', 'section', 'subj', 'desc', 'open', 'created', 'items', 'items2', 'items3', 'code', 'allowed', 'free'];function parseCourse_(r) {

var un = function (v) { v = String(v == null ? '' : v); return v.charAt(0) === '~' ? v.slice(1) : v; };

var items = [], allowed = [];

try { items = JSON.parse(un(r.items) + un(r.items2) + un(r.items3) || '[]'); } catch (err) { items = []; }

try { allowed = JSON.parse(un(r.allowed) || '[]'); } catch (err) { allowed = []; }

return { id: String(r.id), title: String(r.title), section: String(r.section || ''), subj: String(r.subj || ''), desc: String(r.desc || ''),



open: r.open === true || String(r.open).toUpperCase() === 'TRUE', created: r.created ? new Date(r.created).getTime() : 0, items: items, _row: r._row,



code: String(r.code || ''), allowed: allowed, free: r.free === true || String(r.free).toUpperCase() === 'TRUE' };}function allCourses_() { return rows_('Courses', COURSE_HEADERS).map(parseCourse_); }function enrichItems_(items) {

var ex = {}, pdf = {};

rows_('Exams', EXAM_HEADERS).map(parseExam_).forEach(function (x) { ex[x.id] = x; });

rows_('Pdfs', PDF_HEADERS).forEach(function (r) { pdf[String(r.id)] = r; });

return items.map(function (it) {



if (it.type === 'exam') { var x = ex[it.examId]; it.title = it.title || (x ? x.title : 'Exam'); it.ready = !!(x && x.open); it.count = x ? x.questions.length : 0; it.minutes = x ? x.minutes : 0; }



if (it.type === 'pdf') { var p = pdf[it.pdfId]; it.title = it.title || (p ? String(p.title) : 'PDF'); it.fileId = p ? String(p.fileId) : ''; it.ready = !!p; }



return it;

});}// what everyone may see: name, section, how many classes; the classes themselves stay lockedfunction listCourses_() {

return allCourses_().filter(function (c) { return c.open; }).map(function (c) {



var n = {}, subs = {};



c.items.forEach(function (it) { n[it.type] = (n[it.type] || 0) + 1; if (it.subj) subs[it.subj] = 1; });



return { id: c.id, title: c.title, section: c.section, subj: c.subj, desc: c.desc, created: c.created, free: c.free, count: c.items.length, n: n, subs: Object.keys(subs) };

}).reverse();}// a student opens a course: free course, a roll the teacher allowed, or the right access codefunction getCourse(id, roll, token, code) {

var c = null, list = allCourses_();

for (var i = 0; i < list.length; i++) if (list[i].id === String(id) && list[i].open) c = list[i];

if (!c) throw new Error('à¦•à§‹à¦°à§à¦¸à¦Ÿà¦¿ à¦ªà¦¾à¦“à¦¯à¦¼à¦¾ à¦¯à¦¾à¦¯à¦¼à¦¨à¦¿ à¦¬à¦¾ à¦¬à¦¨à§à¦§ à¦†à¦›à§‡à¥¤');

roll = cell_(roll, 40);

var key = roll.toLowerCase();

if (!c.free) {



if (!roll) throw new Error('LOCKED');



var st = findStudent_(roll);



if (st && String(token || '') !== token_(roll, st.pin)) throw new Error('à¦à¦‡ à¦°à§‹à¦²à§‡à¦° à¦ªà§à¦°à§‹à¦«à¦¾à¦‡à¦² à¦†à¦›à§‡à¥¤ à¦†à¦—à§‡ ðŸ‘¤ Profile à¦ à¦²à¦—à¦‡à¦¨ à¦•à¦°à§‹à¥¤');



verifyStudent_(roll, token);



if (c.allowed.indexOf(key) < 0) {





code = String(code || '').trim().toUpperCase();





if (!code) throw new Error('LOCKED');





if (!c.code || code !== c.code.toUpperCase()) throw new Error('à¦•à§‹à¦¡à¦Ÿà¦¿ à¦­à§à¦²à¥¤ à¦¶à¦¿à¦•à§à¦·à¦•à§‡à¦° à¦•à¦¾à¦› à¦¥à§‡à¦•à§‡ à¦¸à¦
à¦¿à¦• à¦•à§‹à¦¡ à¦¨à¦¾à¦“à¥¤');





var lock = LockService.getScriptLock();





lock.waitLock(20000);





try {







MEMO_ = {}; var fresh = allCourses_().filter(function (x) { return x.id === c.id; })[0] || c;







if (fresh.allowed.indexOf(key) < 0) fresh.allowed.push(key);







sheet_('Courses', COURSE_HEADERS).getRange(fresh._row, 12).setValue('~' + JSON.stringify(fresh.allowed));





} finally { lock.releaseLock(); }



}

}

return { id: c.id, title: c.title, section: c.section, subj: c.subj, desc: c.desc, items: enrichItems_(c.items) };}function listCourses() { return cached_('pub_courses', listCourses_); }function teacherCourses(pw) {

auth_(pw);

return allCourses_().map(function (c) { delete c._row; return c; }).reverse();}function saveCourse(pw, c) {

auth_(pw);

c = c || {};

var title = cell_(c.title, 150);

if (!title) throw new Error('à¦•à§‹à¦°à§à¦¸à§‡à¦° à¦¨à¦¾à¦® à¦²à¦¿à¦–à§à¦¨à¥¤');

var items = (c.items || []).slice(0, 200).map(function (it) {



var t = String(it.type || 'class');



var o = { type: ['class', 'live', 'exam', 'pdf', 'note'].indexOf(t) >= 0 ? t : 'class', title: cell_(it.title, 200) };



if (it.url) o.url = cell_(it.url, 500);



if (it.text) o.text = clean_(it.text, 4000);



if (it.when) o.when = cell_(it.when, 40);



if (it.examId) o.examId = cell_(it.examId, 20);



if (it.subj) o.subj = cell_(it.subj, 30);



if (it.pdfId) o.pdfId = cell_(it.pdfId, 20);



return o;

});

var js = JSON.stringify(items), parts = [];

for (var i = 0; i < js.length; i += CELL_MAX) parts.push(js.slice(i, i + CELL_MAX));

if (parts.length > 3) throw new Error('à¦•à§‹à¦°à§à¦¸à§‡ à¦…à¦¨à§‡à¦• à¦¬à§‡à¦¶à¦¿ à¦²à§‡à¦–à¦¾à¥¤ à¦•à¦¿à¦›à§ à¦¨à§‹à¦Ÿ à¦›à§‹à¦Ÿ à¦•à¦°à§à¦¨à¥¤');

var cells = [0, 1, 2].map(function (k) { return parts[k] ? '~' + parts[k] : ''; });

var lock = LockService.getScriptLock();

lock.waitLock(20000);

try {



var sh = sheet_('Courses', COURSE_HEADERS), old = null, list = allCourses_();



for (var k = 0; k < list.length; k++) if (c.id && list[k].id === String(c.id)) old = list[k];



var id = old ? old.id : Utilities.getUuid().slice(0, 8);



var code = String(c.code || '').trim().toUpperCase().replace(/[^A-Z0-9]/g, '').slice(0, 12) || Utilities.getUuid().replace(/-/g, '').slice(0, 6).toUpperCase();



var allowed = (c.allowed || (old ? old.allowed : [])).map(function (r) { return cell_(r, 40).toLowerCase(); }).filter(String);



var row = [id, title, cell_(c.section, 30), cell_(c.subj, 30), clean_(c.desc, 2000), !!c.open, old ? new Date(old.created) : new Date()].concat(cells).concat([code, '~' + JSON.stringify(allowed), !!c.free]);



if (old) sh.getRange(old._row, 1, 1, row.length).setValues([row]); else sh.appendRow(row);



bust_();



return id;

} finally { lock.releaseLock(); }}function deleteCourse(pw, id) {

auth_(pw);

var list = allCourses_();

for (var i = 0; i < list.length; i++) if (list[i].id === String(id)) { sheet_('Courses', COURSE_HEADERS).deleteRow(list[i]._row); break; }

bust_();

return true;}/* guardian: opens a student's marks with the student's roll + PIN (read only) */function guardianView(roll, pin) {

if (getSetting_('guardOn') === 'FALSE') throw new Error('à¦…à¦­à¦¿à¦­à¦¾à¦¬à¦• à¦ªà§‡à¦œ à¦à¦–à¦¨ à¦¬à¦¨à§à¦§à¥¤');

roll = cell_(roll, 40);

var r = findStudent_(roll);

if (!r || String(r.pin) !== pinHash_(roll, pin)) throw new Error('à¦°à§‹à¦² à¦¬à¦¾ PIN à¦­à§à¦²à¥¤ Student à¦à¦° à¦ªà§à¦°à§‹à¦«à¦¾à¦‡à¦²à§‡à¦° à¦°à§‹à¦² à¦†à¦° PIN à¦¦à¦¿à¦¨à¥¤');

return { student: publicStudent_(r), results: myResults_(roll) };}/* shared AI limit for every student AI call */function aiGuard_(roll, token) {

var set = settings_();

if (set.aiOn === 'FALSE' || !PropertiesService.getScriptProperties().getProperty('GEMINI_KEY')) throw new Error('AI à¦à¦–à¦¨ à¦šà¦¾à¦²à§ à¦¨à§‡à¦‡à¥¤ à¦¶à¦¿à¦•à§à¦·à¦•à¦•à§‡ à¦¬à¦²à§‹à¥¤');

roll = cell_(roll, 40);

if (roll) verifyStudent_(roll, token);

else if (set.requireProfile === 'TRUE' || set.approval === 'TRUE') throw new Error('Only registered students can use AI. Make your profile first.');

var cache = CacheService.getScriptCache(), k1 = 'ai_' + (roll || 'guest').toLowerCase(), n1 = Number(cache.get(k1)) || 0, n2 = Number(cache.get('ai_all')) || 0;

if (n1 >= AI_PER_STUDENT) throw new Error('You asked many questions. Please try again after a few hours.');

if (n2 >= AI_ALL) throw new Error('AI limit for today is finished. Please try again later.');

cache.put(k1, String(n1 + 1), 21600); cache.put('ai_all', String(n2 + 1), 21600);}var MCQ_SCHEMA = { type: 'ARRAY', items: { type: 'OBJECT', properties: { q: { type: 'STRING' }, opts: { type: 'ARRAY', items: { type: 'STRING' } }, correct: { type: 'INTEGER' }, exp: { type: 'STRING' } }, required: ['q', 'opts', 'correct', 'exp'] } };function cleanMcq_(list) {

return (list || []).map(function (q) {



var opts = (q.opts || []).slice(0, 6).map(function (o) { return clean_(o, 400); }).filter(String);



return { q: clean_(q.q, 1500), opts: opts, correct: Number(q.correct), exp: clean_(q.exp, 1500), type: 'mcq', marks: 1, ch: q.ch, chname: clean_(q.chname, 120) };

}).filter(function (q) { return q.q && q.opts.length >= 2 && q.correct >= 0 && q.correct < q.opts.length; });}/* English corner (AI). kinds: story, quiz, lines (any English â†’ line by line Bangla + pronunciation), check (writing feedback).


The same request is answered once and reused from cache for 6 hours. */var PRON_RULE = ' For "pron" write how the English sounds using Bangla letters (for example "Knowledge is power" â†’ "à¦¨à¦²à§‡à¦œ à¦‡à¦œ à¦ªà¦¾à¦“à¦¯à¦¼à¦¾à¦°").';function englishAI(kind, topic, level, roll, token) {

if (getSetting_('engOn') === 'FALSE') throw new Error('English section à¦à¦–à¦¨ à¦¬à¦¨à§à¦§à¥¤');

kind = ['story', 'quiz', 'lines', 'check'].indexOf(kind) >= 0 ? kind : 'story';

topic = clean_(topic, kind === 'lines' || kind === 'check' ? 3000 : 300) || (kind === 'quiz' ? 'Tense' : 'a kind village boy');

level = ['easy', 'medium', 'hard'].indexOf(level) >= 0 ? level : 'easy';

var cache = CacheService.getScriptCache(), ck = 'eng_' + kind + '_' + level + '_' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, topic.toLowerCase(), Utilities.Charset.UTF_8));

var hit = kind === 'check' ? null : cache.get(ck);

if (hit && kind !== 'story') { try { return JSON.parse(hit); } catch (err) {} }

aiGuard_(roll, token);

var sys = 'You are a friendly, expert English teacher for Bangladeshi students (SSC, HSC, admission, BCS). You explain in simple Bangla.';

var out, t;

var parse = function (x) { try { return JSON.parse(x); } catch (err) { throw new Error('AI gave an unreadable answer. Please try again.'); } };

if (kind === 'quiz') {



t = gemini_([{ role: 'user', parts: [{ text: 'Write 10 ' + level + ' multiple-choice questions to practise English grammar topic: "' + topic + '", in the style of Bangladesh board, admission and BCS exams. ' +





'Each has 4 options, one correct (index 0-3), and a one-sentence explanation in Bangla. Vary the sentences and mix the position of the correct answer.' }] }], { sys: sys, schema: MCQ_SCHEMA, maxTokens: 4500, temp: 0.7, fast: true });



out = cleanMcq_(parse(t));



if (!out.length) throw new Error('AI could not make the quiz. Try again.');

} else if (kind === 'lines') {



var lschema = { type: 'OBJECT', properties: { lines: { type: 'ARRAY', items: { type: 'OBJECT', properties: { en: { type: 'STRING' }, pron: { type: 'STRING' }, bn: { type: 'STRING' } }, required: ['en', 'pron', 'bn'] } },





words: { type: 'ARRAY', items: { type: 'OBJECT', properties: { w: { type: 'STRING' }, pron: { type: 'STRING' }, bn: { type: 'STRING' } }, required: ['w', 'pron', 'bn'] } } }, required: ['lines', 'words'] };



t = gemini_([{ role: 'user', parts: [{ text: 'Split this English text into sentences (keep the original words, fix nothing). For every sentence give: en = the sentence, pron = its pronunciation in Bangla letters, bn = a natural Bangla translation. ' +





'Then list up to 12 harder words with pron and Bangla meaning.' + PRON_RULE + ' If the text is in Bangla, translate it into simple English first and use that English as en.\n\nTEXT:\n' + topic }] }], { sys: sys, schema: lschema, maxTokens: 7000, temp: 0.3, fast: true });



out = parse(t);



out = { lines: (out.lines || []).slice(0, 60).map(function (l) { return { en: clean_(l.en, 800), pron: clean_(l.pron, 800), bn: clean_(l.bn, 800) }; }).filter(function (l) { return l.en; }),





words: (out.words || []).slice(0, 15).map(function (w) { return { w: clean_(w.w, 80), pron: clean_(w.pron, 120), bn: clean_(w.bn, 200) }; }) };



if (!out.lines.length) throw new Error('à¦²à§‡à¦–à¦¾à¦Ÿà¦¾ à¦ªà¦¡à¦¼à¦¾ à¦¯à¦¾à¦¯à¦¼à¦¨à¦¿à¥¤ à¦†à¦¬à¦¾à¦° à¦šà§‡à¦·à§à¦Ÿà¦¾ à¦•à¦°à§‹à¥¤');

} else if (kind === 'check') {



var task = '', text = topic;



try { var o = JSON.parse(topic); task = clean_(o.task, 400); text = clean_(o.text, 2500); } catch (err) {}



var cschema = { type: 'OBJECT', properties: { score: { type: 'INTEGER' }, corrected: { type: 'STRING' }, better: { type: 'STRING' }, praise: { type: 'STRING' }, tips: { type: 'STRING' },





mistakes: { type: 'ARRAY', items: { type: 'OBJECT', properties: { wrong: { type: 'STRING' }, right: { type: 'STRING' }, why: { type: 'STRING' } }, required: ['wrong', 'right', 'why'] } } }, required: ['score', 'corrected', 'mistakes', 'tips'] };



t = gemini_([{ role: 'user', parts: [{ text: 'A ' + level + ' level Bangladeshi student wrote this English' + (task ? ' for the task: "' + task + '"' : '') + '. ' +





'Give: score from 0 to 10, corrected = the same text with only the mistakes fixed, mistakes = each mistake (wrong part, right part, why in simple Bangla), praise = one encouraging line in Bangla, tips = 2-3 short tips in Bangla, better = a better model version for this level.\n\nSTUDENT TEXT:\n' + text }] }], { sys: sys, schema: cschema, maxTokens: 4000, temp: 0.3, fast: true });



out = parse(t);



out = { score: Math.max(0, Math.min(10, Number(out.score) || 0)), corrected: clean_(out.corrected, 4000), better: clean_(out.better, 4000), praise: clean_(out.praise, 400), tips: clean_(out.tips, 1200),





mistakes: (out.mistakes || []).slice(0, 20).map(function (m) { return { wrong: clean_(m.wrong, 300), right: clean_(m.right, 300), why: clean_(m.why, 500) }; }) };

} else {



var schema = { type: 'OBJECT', properties: { title: { type: 'STRING' }, titleBn: { type: 'STRING' }, lines: { type: 'ARRAY', items: { type: 'OBJECT', properties: { en: { type: 'STRING' }, pron: { type: 'STRING' }, bn: { type: 'STRING' } }, required: ['en', 'bn'] } },





words: { type: 'ARRAY', items: { type: 'OBJECT', properties: { w: { type: 'STRING' }, bn: { type: 'STRING' } }, required: ['w', 'bn'] } }, moral: { type: 'STRING' } }, required: ['title', 'lines', 'words'] };



t = gemini_([{ role: 'user', parts: [{ text: 'Write a short original ' + level + ' English story (10-14 short sentences) about: ' + topic + '. ' +





(level === 'easy' ? 'Use simple present and past tense and common words. ' : level === 'medium' ? 'Use everyday vocabulary and a few useful phrases. ' : 'Use richer vocabulary useful for admission and BCS exams. ') +





'Give each English sentence with its natural Bangla translation (bn) and pronunciation in Bangla letters (pron). Add 6-8 useful words with Bangla meaning, a Bangla title (titleBn) and a one-line moral in Bangla.' + PRON_RULE }] }], { sys: sys, schema: schema, maxTokens: 4500, temp: 0.8, fast: true });



out = parse(t);



out = { title: clean_(out.title, 200), titleBn: clean_(out.titleBn, 200), moral: clean_(out.moral, 400),





lines: (out.lines || []).slice(0, 30).map(function (l) { return { en: clean_(l.en, 600), pron: clean_(l.pron, 600), bn: clean_(l.bn, 600) }; }).filter(function (l) { return l.en; }),





words: (out.words || []).slice(0, 12).map(function (w) { return { w: clean_(w.w, 80), bn: clean_(w.bn, 160) }; }) };



if (!out.lines.length) throw new Error('AI could not write the story. Try again.');

}

if (kind !== 'check') { try { var js = JSON.stringify(out); if (js.length < 95000) cache.put(ck, js, 21600); } catch (err) {} }

return out;}/* teacher: AI writes MCQs on a topic straight into the exam editor */function aiMakeQuestions(pw, opt) {

auth_(pw);

opt = opt || {};

var n = Math.max(3, Math.min(30, Number(opt.n) || 10));

var topic = clean_(opt.topic, 400);

if (!topic) throw new Error('à¦Ÿà¦ªà¦¿à¦• à¦²à¦¿à¦–à§à¦¨, à¦¯à§‡à¦®à¦¨: HSC Physics - Newton\'s laws of motion');

var lang = opt.lang === 'en' ? 'English' : 'Bangla';

var scope = opt.scope === 'subject' ? ' This is a whole-subject exam: spread the questions evenly over ALL chapters of the subject\'s syllabus, not just one chapter.'



: opt.scope === 'chapter' ? ' This is a chapter-wise exam: every question must come ONLY from this chapter.' : '';

var t = gemini_([{ role: 'user', parts: [{ text: 'Write ' + n + ' ' + (opt.level || 'mixed easy, medium and hard') + ' multiple-choice questions for Bangladeshi ' + (opt.section || 'SSC/HSC') + ' students on: ' + topic + '.' + scope + ' ' +



'Follow the NCTB syllabus and board/admission exam style. Write in ' + lang + '. Each has 4 short options, one correct (index 0-3), and a one-sentence explanation. Mix the position of the correct answer. Check every question twice: the marked correct option must be truly correct and only one option may be correct.' }] }],



{ sys: 'You are an experienced Bangladeshi teacher who writes accurate exam questions.', schema: MCQ_SCHEMA, maxTokens: 800 + n * 380, temp: 0.35, fast: true });

var qs = [];

try { qs = cleanMcq_(JSON.parse(t)); } catch (err) { throw new Error('AI gave an unreadable answer. Please try again.'); }

if (!qs.length) throw new Error('AI could not make questions. Try a clearer topic.');

return qs;}/* marks to the guardian by email (free with Gmail: about 100 emails a day) */function guardMsg_(name, roll, title, score, total, pct, rank, of) {

var site = getSite_(), r2 = function (v) { return Math.round(Number(v) * 100) / 100; };

return 'à¦†à¦¸à¦¸à¦¾à¦²à¦¾à¦®à§ à¦†à¦²à¦¾à¦‡à¦•à§à¦®,\n\n' + name + ' (Roll ' + roll + ') "' + title + '" à¦ªà¦°à§€à¦•à§à¦·à¦¾à¦¯à¦¼ à¦ªà§‡à¦¯à¦¼à§‡à¦›à§‡ ' + r2(score) + ' / ' + r2(total) + ' (' + pct + '%)à¥¤' +



(rank ? '\nà¦®à§‡à¦§à¦¾ à¦…à¦¬à¦¸à§à¦¥à¦¾à¦¨: ' + rank + ' / ' + of : '') + '\n\n' + (site.name ? site.name + (site.phone ? ' Â· ' + site.phone : '') : '') + '\nOnline Exam';}function mailGuardian_(roll, name, title, score, total, pct, rank, of) {

var st = findStudent_(roll);

if (!st || !st.gemail) return false;

MailApp.sendEmail(String(st.gemail), name + ' à¦à¦° à¦ªà¦°à§€à¦•à§à¦·à¦¾à¦° à¦«à¦²à¦¾à¦«à¦²: ' + title, guardMsg_(name, roll, title, score, total, pct, rank, of), { name: (getSite_().name || 'Online Exam') });

return true;}function sendGuardian(pw, resultId) {

auth_(pw);

var res = rows_('Results', RESULT_HEADERS), r = null;

for (var i = 0; i < res.length; i++) if (String(res[i].id) === String(resultId)) r = res[i];

if (!r) throw new Error('Result not found.');

var st = findStudent_(r.roll);

if (!st || !st.gemail) throw new Error('à¦à¦‡ student à¦à¦° à¦ªà§à¦°à§‹à¦«à¦¾à¦‡à¦²à§‡ à¦…à¦­à¦¿à¦­à¦¾à¦¬à¦•à§‡à¦° à¦‡à¦®à§‡à¦‡à¦² à¦¨à§‡à¦‡à¥¤ WhatsApp/SMS à¦¬à¦¾à¦Ÿà¦¨ à¦¬à§à¦¯à¦¬à¦¹à¦¾à¦° à¦•à¦°à§à¦¨à¥¤');

var k = ranks_()[String(r.id)] || [0, 0];

mailGuardian_(String(r.roll), String(r.name), String(r.examTitle), r.score, r.total, r.percent, k[0], k[1]);

return String(st.gemail);}/* ---------- full mark sheet (all exams) for guardians: email with PDF, one click ---------- */function grade_(p) { p = Number(p) || 0; return p >= 80 ? 'A+' : p >= 70 ? 'A' : p >= 60 ? 'A-' : p >= 50 ? 'B' : p >= 40 ? 'C' : p >= 33 ? 'D' : 'F'; }function markSheet_(roll) {

var st = findStudent_(roll) || {};

var list = myResults_(roll, true).filter(function (r) { return r.checked; });

var n = list.length, sum = 0, best = 0;

list.forEach(function (r) { sum += r.percent; best = Math.max(best, r.percent); });

var avg = n ? Math.round(sum * 10 / n) / 10 : 0;

return { roll: String(roll), name: String(st.name || (list[0] && list[0].name) || ''), cls: String(st.cls || ''), school: String(st.school || ''),



gname: String(st.gname || ''), gemail: String(st.gemail || ''), gphone: String(st.gphone || ''),



rows: list, count: n, avg: avg, best: best, grade: grade_(avg) };}function hx_(s) { return String(s == null ? '' : s).replace(/&/g, '&').replace(/</g, '<').replace(/>/g, '>').replace(/"/g, '"'); }function markSheetHtml_(m) {

var site = getSite_(), r2 = function (v) { return Math.round(Number(v) * 100) / 100; };

var d = function (t) { return t ? Utilities.formatDate(new Date(t), Session.getScriptTimeZone() || 'Asia/Dhaka', 'dd MMM yyyy') : ''; };

var rows = m.rows.map(function (r, i) {



return '<tr><td>' + (i + 1) + '</td><td>' + hx_(r.examTitle) + '</td><td>' + d(r.time) + '</td><td style="text-align:right">' + r2(r.score) + ' / ' + r2(r.total) + '</td><td style="text-align:right">' + r.percent + '%</td><td style="text-align:center"><b>' + grade_(r.percent) + '</b></td><td style="text-align:center">' + (r.rank ? r.rank + ' / ' + r.of : '-') + '</td></tr>';

}).join('');

var th = 'style="background:#0e4d57;color:#fff;padding:8px;text-align:left;font-size:13px"';

return '<div style="font-family:Arial,sans-serif;max-width:720px;margin:auto;color:#14272b">' +



'<div style="background:#0e4d57;color:#fff;padding:18px 20px;border-radius:10px 10px 0 0"><div style="font-size:22px;font-weight:bold">' + hx_(site.brand || 'Online Exam') + ' Â· à¦®à¦¾à¦°à§à¦•à¦¶à¦¿à¦Ÿ</div><div style="opacity:.85;font-size:13px">' + hx_([site.name, site.org].filter(Boolean).join(' Â· ')) + '</div></div>' +



'<div style="border:1px solid #d6e3e5;border-top:0;padding:18px 20px;border-radius:0 0 10px 10px">' +



'<table style="width:100%;font-size:14px;margin-bottom:14px"><tr><td><b>à¦¨à¦¾à¦®:</b> ' + hx_(m.name) + '</td><td><b>à¦°à§‹à¦²:</b> ' + hx_(m.roll) + '</td></tr><tr><td><b>à¦¶à§à¦°à§‡à¦£à¦¿:</b> ' + hx_(m.cls || '-') + '</td><td><b>à¦ªà§à¦°à¦¤à¦¿à¦·à§à¦
à¦¾à¦¨:</b> ' + hx_(m.school || '-') + '</td></tr></table>' +



'<table style="width:100%;border-collapse:collapse;margin-bottom:14px"><tr>' +



[['à¦®à§‹à¦Ÿ à¦ªà¦°à§€à¦•à§à¦·à¦¾', m.count], ['à¦—à¦¡à¦¼ à¦¨à¦®à§à¦¬à¦°', m.avg + '%'], ['à¦¸à§‡à¦°à¦¾', m.best + '%'], ['à¦—à§à¦°à§‡à¦¡', m.grade]].map(function (k) { return '<td style="border:1px solid #d6e3e5;padding:10px;text-align:center"><div style="font-size:20px;font-weight:bold;color:#0e4d57">' + k[1] + '</div><div style="font-size:12px;color:#5b6e72">' + k[0] + '</div></td>'; }).join('') + '</tr></table>' +



(m.count ? '<table style="width:100%;border-collapse:collapse;font-size:13px" border="1" bordercolor="#d6e3e5" cellpadding="6"><tr><th ' + th + '>#</th><th ' + th + '>à¦ªà¦°à§€à¦•à§à¦·à¦¾</th><th ' + th + '>à¦¤à¦¾à¦°à¦¿à¦–</th><th ' + th + '>à¦¨à¦®à§à¦¬à¦°</th><th ' + th + '>%</th><th ' + th + '>à¦—à§à¦°à§‡à¦¡</th><th ' + th + '>à¦®à§‡à¦§à¦¾ à¦¸à§à¦¥à¦¾à¦¨</th></tr>' + rows + '</table>' : '<p>à¦à¦–à¦¨à§‹ à¦•à§‹à¦¨à§‹ à¦ªà¦°à§€à¦•à§à¦·à¦¾à¦° à¦«à¦² à¦¨à§‡à¦‡à¥¤</p>') +



'<p style="font-size:12px;color:#5b6e72;margin-top:16px">' + hx_(site.name || '') + (site.phone ? ' Â· ' + hx_(site.phone) : '') + '<br>à¦à¦‡ à¦®à¦¾à¦°à§à¦•à¦¶à¦¿à¦Ÿ à¦¸à§à¦¬à¦¯à¦¼à¦‚à¦•à§à¦°à¦¿à¦¯à¦¼à¦­à¦¾à¦¬à§‡ à¦¤à§ˆà¦°à¦¿à¥¤</p></div></div>';}function mailMarkSheet_(roll) {

var m = markSheet_(roll);

if (!m.gemail) return { ok: false, why: 'noemail', name: m.name, roll: m.roll, gphone: m.gphone };

if (!m.count) return { ok: false, why: 'noresult', name: m.name, roll: m.roll };

var html = markSheetHtml_(m), site = getSite_();

var pdf = null;

try { pdf = Utilities.newBlob('<html><head><meta charset="utf-8"></head><body>' + html + '</body></html>', 'text/html', 'marksheet.html').getAs('application/pdf').setName('Marksheet-' + m.roll + '.pdf'); } catch (err) {}

var opt = { name: site.brand || site.name || 'Online Exam', htmlBody: 'à¦†à¦¸à¦¸à¦¾à¦²à¦¾à¦®à§ à¦†à¦²à¦¾à¦‡à¦•à§à¦®,<br><br>' + hx_(m.name) + ' (Roll ' + hx_(m.roll) + ') à¦à¦° à¦¸à¦¬ à¦ªà¦°à§€à¦•à§à¦·à¦¾à¦° à¦®à¦¾à¦°à§à¦•à¦¶à¦¿à¦Ÿ à¦¨à¦¿à¦šà§‡ à¦¦à§‡à¦“à¦¯à¦¼à¦¾ à¦¹à¦²à§‹à¥¤' + (pdf ? ' PDF à¦•à¦ªà¦¿ à¦¸à¦‚à¦¯à§à¦•à§à¦¤ à¦†à¦›à§‡à¥¤' : '') + '<br><br>' + html };

if (pdf) opt.attachments = [pdf];

MailApp.sendEmail(m.gemail, m.name + ' à¦à¦° à¦®à¦¾à¦°à§à¦•à¦¶à¦¿à¦Ÿ (Roll ' + m.roll + ')', m.name + ' à¦à¦° à¦®à¦¾à¦°à§à¦•à¦¶à¦¿à¦Ÿ: à¦—à¦¡à¦¼ ' + m.avg + '%, à¦—à§à¦°à§‡à¦¡ ' + m.grade, opt);

return { ok: true, name: m.name, roll: m.roll, to: m.gemail };}// one student (or a list of rolls) in one call; empty list = every student who has a profilefunction sendMarkSheets(pw, rolls) {

auth_(pw);

if (!rolls || !rolls.length) rolls = rows_('Students', STUDENT_HEADERS).map(function (r) { return String(r.roll); });

var quota = MailApp.getRemainingDailyQuota(), out = { sent: [], noEmail: [], noResult: [], failed: [], quota: quota };

var t0 = Date.now();

for (var i = 0; i < rolls.length; i++) {



if (Date.now() - t0 > 300000) { out.failed.push({ roll: rolls[i], why: 'time' }); continue; }



if (out.sent.length >= quota) { out.failed.push({ roll: rolls[i], why: 'quota' }); continue; }



try {





var r = mailMarkSheet_(rolls[i]);





if (r.ok) out.sent.push(r); else if (r.why === 'noemail') out.noEmail.push(r); else out.noResult.push(r);



} catch (err) { out.failed.push({ roll: rolls[i], why: String(err.message || err) }); }

}

return out;}function getMarkSheet(pw, roll) { auth_(pw); var m = markSheet_(roll); m.html = markSheetHtml_(m); return m; }/* ---------- ðŸ“š English book: PDF â†’ chosen lesson, line by line (English + à¦‰à¦šà§à¦šà¦¾à¦°à¦£ + à¦¬à¦¾à¦‚à¦²à¦¾) ---------- */// results are kept in a sheet, so every later student opens them instantly with no AI callvar BOOK_HEADERS = ['key', 'time', 'd1', 'd2', 'd3', 'd4', 'd5', 'd6'];function bookGet_(key) {

var c = CacheService.getScriptCache(), hit = c.get('bk_' + key.slice(0, 200));

if (hit) { try { return JSON.parse(hit); } catch (err) {} }

var list = rows_('BookCache', BOOK_HEADERS);

for (var i = 0; i < list.length; i++) if (String(list[i].key) === key) {



var js = ''; for (var p = 1; p <= 6; p++) { var v = String(list[i]['d' + p] || ''); js += v.charAt(0) === '~' ? v.slice(1) : v; }



try { var o = JSON.parse(js); if (js.length < 95000) c.put('bk_' + key.slice(0, 200), js, 21600); return o; } catch (err) { return null; }

}

return null;}function bookPut_(key, obj) {

var js = JSON.stringify(obj), parts = [];

for (var p = 0; p < 6; p++) parts.push(js.slice(p * 45000, (p + 1) * 45000) ? '~' + js.slice(p * 45000, (p + 1) * 45000) : '');

if (js.length > 270000) return;

var lock = LockService.getScriptLock();

if (!lock.tryLock(15000)) return;

try {



delete MEMO_['BookCache'];



var sh = sheet_('BookCache', BOOK_HEADERS), list = rows_('BookCache', BOOK_HEADERS), row = null;



for (var i = 0; i < list.length; i++) if (String(list[i].key) === key) row = list[i]._row;



var vals = [[key, new Date()].concat(parts)];



if (row) sh.getRange(row, 1, 1, 8).setValues(vals); else sh.appendRow(vals[0]);



delete MEMO_['BookCache'];

} finally { lock.releaseLock(); }

try { if (js.length < 95000) CacheService.getScriptCache().put('bk_' + key.slice(0, 200), js, 21600); } catch (err) {}}function bookGuard_(roll, token) {

if (getSetting_('engOn') === 'FALSE') throw new Error('English section à¦à¦–à¦¨ à¦¬à¦¨à§à¦§à¥¤');

aiGuard_(roll, token);}function bookPdf_(id) {

var r = findPdf_(id); if (!r) throw new Error('à¦¬à¦‡à¦Ÿà¦¿ à¦ªà¦¾à¦“à¦¯à¦¼à¦¾ à¦¯à¦¾à¦¯à¦¼à¦¨à¦¿à¥¤');

var blob = DriveApp.getFileById(String(r.fileId)).getBlob();

if (blob.getBytes().length > PDF_MAX) throw new Error('PDF à¦Ÿà¦¿ à¦…à¦¨à§‡à¦• à¦¬à¦¡à¦¼ (à§§à§« MB à¦à¦° à¦¬à§‡à¦¶à¦¿)à¥¤');

return { r: r, part: { inlineData: { mimeType: 'application/pdf', data: Utilities.base64Encode(blob.getBytes()) } } };}// list of lessons/units in the book (made once)function bookToc(id, roll, token) {

var key = 'toc|' + id, hit = bookGet_(key);

if (hit) return hit;

bookGuard_(roll, token);

var b = bookPdf_(id);

var schema = { type: 'ARRAY', items: { type: 'OBJECT', properties: { n: { type: 'STRING' }, title: { type: 'STRING' } }, required: ['n', 'title'] } };

var t = gemini_([{ role: 'user', parts: [b.part, { text: 'List every lesson / unit / chapter of this book in order. n = its number exactly as the book writes it (e.g. "1", "2", "Unit 3 Lesson 1"), title = its title. If the book has no lessons, split it into parts by its headings. Maximum 60 items.' }] }],



{ schema: schema, maxTokens: 3000, temp: 0.1, fast: true, file: b.r.fileId });

var out = [];

try { out = JSON.parse(t); } catch (err) { throw new Error('AI à¦¬à¦‡à¦Ÿà¦¾ à¦ªà¦¡à¦¼à¦¤à§‡ à¦ªà¦¾à¦°à§‡à¦¨à¦¿à¥¤ à¦†à¦¬à¦¾à¦° à¦šà§‡à¦·à§à¦Ÿà¦¾ à¦•à¦°à§‹à¥¤'); }

out = (out || []).slice(0, 60).map(function (x) { return { n: clean_(x.n, 40), title: clean_(x.title, 160) }; }).filter(function (x) { return x.n; });

if (!out.length) throw new Error('à¦¬à¦‡à¦¯à¦¼à§‡ à¦•à§‹à¦¨à§‹ lesson à¦–à§à¦à¦œà§‡ à¦ªà¦¾à¦“à¦¯à¦¼à¦¾ à¦¯à¦¾à¦¯à¦¼à¦¨à¦¿à¥¤');

bookPut_(key, out);

return out;}// one lesson, 25 sentences per part (parts come one after another so the first lines show quickly)function bookLesson(id, lesson, part, roll, token) {

lesson = clean_(lesson, 60); part = Math.max(1, Math.min(12, Number(part) || 1));

if (!lesson) throw new Error('Lesson à¦¨à¦®à§à¦¬à¦° à¦²à§‡à¦–à§‹à¥¤');

var key = 'les|' + id + '|' + lesson.toLowerCase() + '|' + part, hit = bookGet_(key);

if (hit) return hit;

bookGuard_(roll, token);

var prev = part > 1 ? bookGet_('les|' + id + '|' + lesson.toLowerCase() + '|' + (part - 1)) : null;

if (part > 1 && !prev) throw new Error('à¦†à¦—à§‡à¦° à¦…à¦‚à¦¶ à¦†à¦—à§‡ à¦–à§‹à¦²à§‹à¥¤');

var after = prev && prev.lines.length ? prev.lines[prev.lines.length - 1].en : '';

var b = bookPdf_(id);

var schema = { type: 'OBJECT', properties: { title: { type: 'STRING' }, lines: { type: 'ARRAY', items: { type: 'OBJECT', properties: { en: { type: 'STRING' }, pron: { type: 'STRING' }, bn: { type: 'STRING' } }, required: ['en', 'pron', 'bn'] } }, more: { type: 'BOOLEAN' } }, required: ['lines', 'more'] };

var t = gemini_([{ role: 'user', parts: [b.part, { text: 'Find Lesson / Unit "' + lesson + '" in this book. Take ONLY the English reading text of that lesson (passages, dialogues, poems; skip exercises, page numbers and headers). ' +



(after ? 'Continue from the sentence right AFTER this one: "' + after + '". ' : 'Start from the first sentence of the lesson. ') +



'Give the next 25 sentences at most, in order, copying the English exactly as written. For each: en = the sentence, pron = how it sounds in Bangla letters, bn = a natural, easy Bangla translation. ' +



'title = the lesson title. more = true if the lesson has more sentences after these, otherwise false. If the lesson is not in the book, return an empty lines list.' + PRON_RULE }] }],



{ schema: schema, maxTokens: 7000, temp: 0.2, fast: true, file: b.r.fileId });

var out;

try { out = JSON.parse(t); } catch (err) { throw new Error('AI à¦à¦° à¦‰à¦¤à§à¦¤à¦° à¦ªà¦¡à¦¼à¦¾ à¦¯à¦¾à¦¯à¦¼à¦¨à¦¿à¥¤ à¦†à¦¬à¦¾à¦° à¦šà§‡à¦·à§à¦Ÿà¦¾ à¦•à¦°à§‹à¥¤'); }

out = { title: clean_(out.title, 200), more: !!out.more, part: part,



lines: (out.lines || []).slice(0, 30).map(function (l) { return { en: clean_(l.en, 800), pron: clean_(l.pron, 800), bn: clean_(l.bn, 800) }; }).filter(function (l) { return l.en; }) };

if (!out.lines.length) { if (part === 1) throw new Error('à¦¬à¦‡à¦¯à¦¼à§‡ Lesson "' + lesson + '" à¦ªà¦¾à¦“à¦¯à¦¼à¦¾ à¦¯à¦¾à¦¯à¦¼à¦¨à¦¿à¥¤ Lesson à¦à¦° à¦¤à¦¾à¦²à¦¿à¦•à¦¾ à¦¥à§‡à¦•à§‡ à¦¬à§‡à¦›à§‡ à¦¨à¦¾à¦“à¥¤'); out.more = false; }

bookPut_(key, out);

return out;}// teacher: clear saved lines of a book (if a translation should be made again)function bookClear(pw, id) {

auth_(pw);

var sh = sheet_('BookCache', BOOK_HEADERS), list = rows_('BookCache', BOOK_HEADERS), c = CacheService.getScriptCache(), n = 0;

for (var i = list.length - 1; i >= 0; i--) { var k = String(list[i].key); if (k === 'toc|' + id || k.indexOf('les|' + id + '|') === 0) { try { c.remove('bk_' + k.slice(0, 200)); } catch (err) {} sh.deleteRow(list[i]._row); n++; } }

delete MEMO_['BookCache'];

return n;}/* ---------- ðŸ§
 à¦®à¦¨à§‡ à¦°à¦¾à¦–à¦¾à¦° à¦›à¦¨à§à¦¦: hard lesson â†’ easy Bangla rhymes, memory codes, tricks ---------- */function memoryAI(text, roll, token) {

text = clean_(text, 4000);

if (text.length < 3) throw new Error('à¦¯à§‡ à¦¬à¦¿à¦·à¦¯à¦¼à¦Ÿà¦¾ à¦®à¦¨à§‡ à¦°à¦¾à¦–à¦¤à§‡ à¦šà¦¾à¦“ à¦¸à§‡à¦Ÿà¦¾ à¦²à§‡à¦–à§‹à¥¤');

var cache = CacheService.getScriptCache(), ck = 'mem_' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, text.toLowerCase(), Utilities.Charset.UTF_8));

var hit = cache.get(ck); if (hit) { try { return JSON.parse(hit); } catch (err) {} }

aiGuard_(roll, token);

var schema = { type: 'OBJECT', properties: {



title: { type: 'STRING' }, points: { type: 'ARRAY', items: { type: 'STRING' } },



rhymes: { type: 'ARRAY', items: { type: 'OBJECT', properties: { lines: { type: 'ARRAY', items: { type: 'OBJECT', properties: { l: { type: 'STRING' }, why: { type: 'STRING' } }, required: ['l', 'why'] } }, meaning: { type: 'STRING' } }, required: ['lines', 'meaning'] } },



codes: { type: 'ARRAY', items: { type: 'OBJECT', properties: { code: { type: 'STRING' }, stands: { type: 'STRING' } }, required: ['code', 'stands'] } },



tricks: { type: 'ARRAY', items: { type: 'STRING' } }, story: { type: 'STRING' } }, required: ['title', 'points', 'rhymes', 'codes', 'tricks'] };

var t = gemini_([{ role: 'user', parts: [{ text: 'A Bangladeshi student (SSC/HSC/admission/BCS) finds this hard to remember. Help them memorise it.\n' +



'title = short Bangla title. points = the key facts to remember (max 8, short, correct). ' +



'rhymes = 2-3 Bangla rhymes (à¦›à¦¨à§à¦¦ / à¦›à¦¡à¦¼à¦¾) of 2-4 lines each. They must be EASY TO UNDERSTAND: simple everyday Bangla words, a clear rhythm and matching end sounds (à¦…à¦¨à§à¦¤à§à¦¯à¦®à¦¿à¦²), like a children\'s chhora, never forced or meaningless. ' +



'Every line must carry a real fact, term, number or order from the topic, and the facts must stay correct. For each line: l = the line, why = in simple Bangla, which fact this line helps remember (e.g. "à¦¬à§‡-à¦¨à§€-à¦†-à¦¸-à¦¹-à¦•-à¦²à¦¾ = à¦°à¦‚à¦§à¦¨à§à¦° à§­ à¦°à¦™à§‡à¦° à¦•à§à¦°à¦®"). ' +



'meaning = one line in Bangla on what the whole rhyme covers. Before answering, read each rhyme again: if a line is hard to understand or a fact is wrong, rewrite it. ' +



'codes = memory codes / acronyms (Bangla or English, like "VIBGYOR"), each with what every letter stands for. tricks = 3-5 other memory tricks (pictures in the mind, links, number tricks). ' +



'story = a tiny funny Bangla story (3-4 lines) that links everything. Every fact must be correct; keep scientific names, formulas and English terms exact.\n\nTOPIC / LESSON:\n' + text }] }],



{ schema: schema, maxTokens: 8000, temp: 0.7 }); // the stronger model: rhymes must make sense and stay correct

var o;

try { o = JSON.parse(t); } catch (err) { throw new Error('AI à¦à¦° à¦‰à¦¤à§à¦¤à¦° à¦ªà¦¡à¦¼à¦¾ à¦¯à¦¾à¦¯à¦¼à¦¨à¦¿à¥¤ à¦†à¦¬à¦¾à¦° à¦šà§‡à¦·à§à¦Ÿà¦¾ à¦•à¦°à§‹à¥¤'); }

var s = function (v, n) { return clean_(v, n || 400); };

o = { title: s(o.title, 200), story: s(o.story, 1200),



points: (o.points || []).slice(0, 10).map(function (x) { return s(x); }).filter(String),



rhymes: (o.rhymes || []).slice(0, 4).map(function (r) { return { lines: (r.lines || []).slice(0, 6).map(function (x) { return typeof x === 'string' ? { l: s(x, 200), why: '' } : { l: s(x.l, 200), why: s(x.why, 300) }; }).filter(function (x) { return x.l; }), meaning: s(r.meaning) }; }).filter(function (r) { return r.lines.length; }),



codes: (o.codes || []).slice(0, 5).map(function (c) { return { code: s(c.code, 60), stands: s(c.stands, 600) }; }).filter(function (c) { return c.code; }),



tricks: (o.tricks || []).slice(0, 6).map(function (x) { return s(x, 500); }).filter(String) };

if (!o.rhymes.length && !o.points.length) throw new Error('AI à¦•à¦¿à¦›à§ à¦¬à¦¾à¦¨à¦¾à¦¤à§‡ à¦ªà¦¾à¦°à§‡à¦¨à¦¿à¥¤ à¦à¦•à¦Ÿà§ à¦¬à¦¿à¦¸à§à¦¤à¦¾à¦°à¦¿à¦¤ à¦²à¦¿à¦–à§‡ à¦†à¦¬à¦¾à¦° à¦šà§‡à¦·à§à¦Ÿà¦¾ à¦•à¦°à§‹à¥¤');

try { var js = JSON.stringify(o); if (js.length < 95000) cache.put(ck, js, 21600); } catch (err) {}

return o;}/* ---------- teacher accepts / rejects new student profiles ---------- */function approveStudents(pw, rolls, accept) {

auth_(pw);

var want = {}; (rolls || []).forEach(function (r) { want[String(r).toLowerCase()] = 1; });

var lock = LockService.getScriptLock(); lock.waitLock(20000);

try {



var sh = studentSheet_(); delete MEMO_['Students'];



if (String(sh.getRange(1, 12).getValue()) !== 'ok') sh.getRange(1, 12).setValue('ok').setFontWeight('bold');



var list = rows_('Students', STUDENT_HEADERS), n = 0;



list.forEach(function (r) { if (want[String(r.roll).toLowerCase()]) { sh.getRange(r._row, 12).setValue(accept ? '' : 'NO'); stuBust_(r.roll); n++; } });



delete MEMO_['Students'];



return n;

} finally { lock.releaseLock(); }}/* ---------- ðŸ“¤ student's own PDF â†’ AI reads it all â†’ important questions (+ answers) and MCQ practice ---------- */function studentPdfAI(b64, name, focus, roll, token, mode, text) {

if (getSetting_('pdfOn') === 'FALSE') throw new Error('PDF à¦¸à§‡à¦•à¦¶à¦¨ à¦à¦–à¦¨ à¦¬à¦¨à§à¦§à¥¤');

b64 = String(b64 || '');

var mt = (b64.match(/^data:([^;,]+)/) || [])[1] || 'application/pdf';

if (!/^(application\/pdf|image\/(png|jpe?g|webp|heic|heif))$/i.test(mt)) mt = 'application/pdf';

b64 = b64.replace(/^data:[^,]*,/, '');

text = clean_(text, 60000);

if (b64.length < 200 && String(text || '').length < 30) throw new Error('PDF/à¦›à¦¬à¦¿ à¦Ÿà¦¿ à¦ªà¦¡à¦¼à¦¾ à¦¯à¦¾à¦¯à¦¼à¦¨à¦¿, à¦…à¦¥à¦¬à¦¾ à¦²à§‡à¦–à¦¾ à¦–à§à¦¬ à¦›à§‹à¦Ÿà¥¤ à¦†à¦¬à¦¾à¦° à¦¦à¦¾à¦“à¥¤');

if (b64.length > 14 * 1024 * 1024) throw new Error('à¦«à¦¾à¦‡à¦²à¦Ÿà¦¿ à¦…à¦¨à§‡à¦• à¦¬à¦¡à¦¼ (à§§à§¦ MB à¦à¦° à¦¬à§‡à¦¶à¦¿)à¥¤ à¦›à§‹à¦Ÿ PDF à¦¬à¦¾ à¦¨à¦¿à¦°à§à¦¦à¦¿à¦·à§à¦Ÿ à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼à§‡à¦° PDF à¦¦à¦¾à¦“à¥¤');

focus = clean_(focus, 200);

mode = mode === 'quick' || mode === 'qa' ? mode : 'full';

var src = b64.length >= 200 ? b64 : text;

var cache = CacheService.getScriptCache();

var ck = 'spdf_' + mode + '_' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, src.slice(0, 200000) + '|' + src.length + '|' + focus, Utilities.Charset.UTF_8));

var hit = cache.get(ck); if (hit) { try { return JSON.parse(hit); } catch (err) {} }

aiGuard_(roll, token);

if (mode !== 'qa') { // the answers call of the same file is not counted twice



var k1 = 'spdfn_' + String(roll || 'guest').toLowerCase(), n1 = Number(cache.get(k1)) || 0;



if (n1 >= 12) throw new Error('à¦¤à§à¦®à¦¿ à¦…à¦¨à§‡à¦•à¦—à§à¦²à§‹ PDF à¦¦à¦¿à¦¯à¦¼à§‡à¦›à§‹à¥¤ à¦•à¦¯à¦¼à§‡à¦• à¦˜à¦£à§à¦Ÿà¦¾ à¦ªà¦° à¦†à¦¬à¦¾à¦° à¦šà§‡à¦·à§à¦Ÿà¦¾ à¦•à¦°à§‹à¥¤');



cache.put(k1, String(n1 + 1), 21600);

}

var IMP = { type: 'ARRAY', items: { type: 'OBJECT', properties: { q: { type: 'STRING' }, a: { type: 'STRING' }, kind: { type: 'STRING' } }, required: ['q', 'a'] } };

var MCQ = { type: 'ARRAY', items: { type: 'OBJECT', properties: { q: { type: 'STRING' }, opts: { type: 'ARRAY', items: { type: 'STRING' } }, correct: { type: 'INTEGER' }, exp: { type: 'STRING' } }, required: ['q', 'opts', 'correct', 'exp'] } };

var TOP = { type: 'ARRAY', items: { type: 'OBJECT', properties: { t: { type: 'STRING' }, why: { type: 'STRING' } }, required: ['t', 'why'] } };

var props = mode === 'quick' ? { title: { type: 'STRING' }, summary: { type: 'STRING' }, topics: TOP, mcq: MCQ }



: mode === 'qa' ? { important: IMP } : { title: { type: 'STRING' }, summary: { type: 'STRING' }, topics: TOP, important: IMP, mcq: MCQ };

var schema = { type: 'OBJECT', properties: props, required: Object.keys(props) };

var what = { title: 'title = short title of the content. ', summary: 'summary = 3-4 line summary in simple Bangla. ',



topics: 'topics = the 6-8 most important exam topics (t = topic name, why = one short line: what to remember / why it is asked in exams). ',



important: 'important = the 8 most important exam questions (short questions, definitions, "why/explain" and broad/creative questions), each with a correct, well-organised model answer that would get full marks (a = answer, short points, max ~100 words); kind = "à¦¸à¦‚à¦•à§à¦·à¦¿à¦ªà§à¦¤" or "à¦°à¦šà¦¨à¦¾à¦®à§‚à¦²à¦•" or "à¦¸à¦‚à¦œà§à¦žà¦¾". ',



mcq: 'mcq = 10 multiple-choice questions on the most important points, exactly 4 options, one correct (correct = index 0-3, mix positions), exp = one short line explanation. ' };

var prompt = 'Read this whole material carefully. ' + (focus ? 'Focus ONLY on this part/topic: "' + focus + '". ' : '') +



'You are an experienced Bangladeshi teacher (SSC, HSC, admission, BCS). ' + Object.keys(props).map(function (k) { return what[k]; }).join('') +



'Be quick and concise. Write in the same language as the material (Bangla or English). Every fact must be exactly what the material says.';

var parts = b64.length >= 200 ? [{ inlineData: { mimeType: mt, data: b64 } }, { text: prompt }] : [{ text: prompt + '\n\nMATERIAL:\n' + text }];

var t = gemini_([{ role: 'user', parts: parts }],



{ schema: schema, maxTokens: mode === 'quick' ? 4000 : mode === 'qa' ? 5000 : 9000, temp: 0.3, fast: true });

var o;

try { o = JSON.parse(t); } catch (err) { throw new Error('AI à¦à¦° à¦‰à¦¤à§à¦¤à¦° à¦ªà¦¡à¦¼à¦¾ à¦¯à¦¾à¦¯à¦¼à¦¨à¦¿à¥¤ à¦†à¦¬à¦¾à¦° à¦šà§‡à¦·à§à¦Ÿà¦¾ à¦•à¦°à§‹à¥¤'); }

o = { title: clean_(o.title || name || '', 200), summary: clean_(o.summary, 1500),



topics: (o.topics || []).slice(0, 10).map(function (x) { return { t: clean_(x.t, 200), why: clean_(x.why, 400) }; }).filter(function (x) { return x.t; }),



important: (o.important || []).slice(0, 15).map(function (x) { return { q: clean_(x.q, 800), a: clean_(x.a, 3000), kind: clean_(x.kind, 30) }; }).filter(function (x) { return x.q; }),



mcq: cleanMcq_(o.mcq || []) };

if (!o.important.length && !o.mcq.length && !o.topics.length) throw new Error('à¦à¦–à¦¾à¦¨ à¦¥à§‡à¦•à§‡ à¦ªà§à¦°à¦¶à§à¦¨ à¦¬à¦¾à¦¨à¦¾à¦¨à§‹ à¦¯à¦¾à¦¯à¦¼à¦¨à¦¿à¥¤ à¦¸à§à¦•à§à¦¯à¦¾à¦¨ à¦•à¦°à¦¾ à¦›à¦¬à¦¿ à¦¹à¦²à§‡ à¦²à§‡à¦–à¦¾ à¦ªà¦°à¦¿à¦·à§à¦•à¦¾à¦° à¦•à¦¿à¦¨à¦¾ à¦¦à§‡à¦–à§‹à¥¤');

try { var js = JSON.stringify(o); if (js.length < 95000) cache.put(ck, js, 21600); } catch (err) {}

return o;}/* ---------- ðŸ—‚ Question Bank: every question by section â†’ subject â†’ chapter, in one place ---------- */var QB_HEADERS = ['id', 'section', 'subj', 'chapter', 'board', 'year', 'q', 'opts', 'correct', 'exp', 'src', 'created', 'book', 'chname'];var BN_D_ = '০১২৩৪৫৬৭৮৯';
function chapNum_(text) {
var t = String(text || '').replace(/[\u09E6-\u09EF]/g, function (d) {
var n = BN_D_.indexOf(d);
return n >= 0 ? String(n) : d;
});
var m = t.match(/(?:chapter|chap|ch|unit|lesson|topic|অধ্যায়|অধ্যায়|অঃ|পাঠ|ইউনিট)\s*(?:নং\s*)?[-:.#]?\s*(\d{1,2})/i);
return m ? String(Number(m[1])) : '';
}
function qbOn_() { return getSetting_('qbOn') !== 'FALSE'; }function qbGen_() {

var c = CacheService.getScriptCache(), g = c.get('qb_gen');

if (!g) { g = Utilities.getUuid().slice(0, 8); c.put('qb_gen', g, 21600); }

return g;}function qbRows_() { return rows_('QBank', QB_HEADERS); }function qbHead_(sh) { if (String(sh.getRange(1, 13).getValue()) !== 'book') sh.getRange(1, 13, 1, 2).setValues([['book', 'chname']]).setFontWeight('bold'); }function qbItem_(r) {

var o = []; try { o = JSON.parse(String(r.opts || '[]').replace(/^~/, '')); } catch (err) {}

return { id: String(r.id), section: String(r.section || ''), subj: String(r.subj || ''), ch: String(r.chapter == null ? '' : r.chapter), board: String(r.board || ''), year: String(r.year || ''),



q: String(r.q || '').replace(/^~/, ''), opts: o, correct: Number(r.correct) || 0, exp: String(r.exp || '').replace(/^~/, ''), src: String(r.src || 'teacher'), book: String(r.book || ''), chname: String(r.chname || '') };}// all questions of one section + subject: the bank itself plus the questions made from the teacher's PDFsfunction qbList(section, subj) {

section = cell_(section, 30); subj = cell_(subj, 30);

if (!qbOn_()) throw new Error('à¦ªà§à¦°à¦¶à§à¦¨ à¦¬à§à¦¯à¦¾à¦‚à¦• à¦à¦–à¦¨ à¦¬à¦¨à§à¦§ à¦†à¦›à§‡à¥¤');

return cached_('qb_' + qbGen_() + '_' + section + '_' + subj, function () {



var out = [], seen = {};



var bt = {}; gbRows_().forEach(function (b) { bt[String(b.id)] = String(b.title); });



qbRows_().forEach(function (r) { if ((!section || String(r.section) === section) && (!subj || String(r.subj) === subj)) { var it = qbItem_(r); seen[it.q.trim()] = 1; if (it.book) { it.src = 'book'; it.from = (bt[it.book] || '') + (it.chname ? ' Â· ' + it.chname : ''); } out.push(it); } });



rows_('Pdfs', PDF_HEADERS).forEach(function (r) {





if ((section && String(r.section) !== section) || (subj && String(r.subj) !== subj)) return;





var ch = pdfChap_(r);





pdfQs_(r).forEach(function (q, i) {







if (!q || !q.q || !(q.opts || []).length || seen[String(q.q).trim()]) return; // already copied into the bank with board/year







out.push({ id: 'p:' + r.id + ':' + i, section: String(r.section || ''), subj: String(r.subj || ''), ch: ch, board: '', year: '', q: String(q.q), opts: q.opts, correct: Number(q.correct) || 0, exp: String(q.exp || ''), src: 'pdf', from: String(r.title) });





});



});



return out;

});}// how many questions each section/subject has (for the cards)function qbCounts() {

if (!qbOn_()) return {};

return cached_('qbc_' + qbGen_(), function () {



var c = {};



var add = function (sec, sb, n) { var k = String(sec || '') + '|' + String(sb || ''); c[k] = (c[k] || 0) + n; };



qbRows_().forEach(function (r) { add(r.section, r.subj, 1); });



rows_('Pdfs', PDF_HEADERS).forEach(function (r) { var n = pdfQs_(r).length; if (n) add(r.section, r.subj, n); });



return c;

});}// one question's "fingerprint" for finding duplicates: just the words of the question, lowercasedfunction qbNorm_(s) { return String(s || '').replace(/^~/, '').replace(/[à§¦-à§¯]/g, function (d) { return BN_D_.indexOf(d); }).toLowerCase().replace(/[^a-z0-9à¦€-à§¿]+/g, '').slice(0, 160); }function qbAdd(pw, meta, qs) {

auth_(pw);

meta = meta || {};

var list = cleanMcq_(qs || []);

if (!list.length) throw new Error('à¦•à§‹à¦¨à§‹ à¦¸à¦
à¦¿à¦• MCQ à¦ªà¦¾à¦“à¦¯à¦¼à¦¾ à¦¯à¦¾à¦¯à¦¼à¦¨à¦¿à¥¤');

if (list.length > 500) throw new Error('à¦à¦•à¦¬à¦¾à¦°à§‡ à§«à§¦à§¦à¦Ÿà¦¾à¦° à¦¬à§‡à¦¶à¦¿ à¦ªà§à¦°à¦¶à§à¦¨ à¦¦à§‡à¦“à¦¯à¦¼à¦¾ à¦¯à¦¾à¦¬à§‡ à¦¨à¦¾à¥¤');

var ch = String(meta.chapter == null ? '' : meta.chapter).trim(); if (!/^\d{1,2}$/.test(ch)) ch = '';

var sh = sheet_('QBank', QB_HEADERS), now = new Date();

// skip duplicates: questions already in the bank, and repeats inside this upload (so the same file given many times adds nothing twice)

var seen = {}; qbRows_().forEach(function (r) { seen[qbNorm_(r.q)] = 1; });

var rows = [];

list.forEach(function (q) {



var fp = qbNorm_(q.q); if (!fp || seen[fp]) return; seen[fp] = 1;



var qc = String(q.ch == null ? '' : q.ch).trim();



if (!/^\d{1,2}$/.test(qc)) qc = chapNum_(q.q) || '';



if (!/^\d{1,2}$/.test(qc)) qc = ch;



rows.push([Utilities.getUuid().slice(0, 8), cell_(meta.section, 30), cell_(meta.subj, 30), qc, cell_(meta.board, 40), cell_(meta.year, 10),





'~' + q.q, '~' + JSON.stringify(q.opts), q.correct, q.exp ? '~' + q.exp : '', cell_(meta.src || 'teacher', 20), now, '', cell_(q.chname, 120)]);

});

if (!rows.length) return { added: 0, skipped: list.length };

var lock = LockService.getScriptLock(); lock.waitLock(20000);

try { qbHead_(sh); sh.getRange(sh.getLastRow() + 1, 1, rows.length, QB_HEADERS.length).setValues(rows); }

finally { lock.releaseLock(); }

bust_();

return { added: rows.length, skipped: list.length - rows.length };}function qbDelete(pw, ids) {

auth_(pw);

var set = {}; (ids || []).forEach(function (i) { set[String(i)] = 1; });

var lock = LockService.getScriptLock(); lock.waitLock(20000);

var n = 0;

try {



var sh = sheet_('QBank', QB_HEADERS), rows = qbRows_().filter(function (r) { return set[String(r.id)]; }).map(function (r) { return r._row; }).sort(function (a, b) { return b - a; });



rows.forEach(function (rw) { sh.deleteRow(rw); n++; });

} finally { lock.releaseLock(); }

bust_();

return n;}// copy the questions of a teacher PDF into the bank (with chapter, board, year)function qbFromPdf(pw, id, meta) {

auth_(pw);

var r = findPdf_(id);

if (!r) throw new Error('PDF not found.');

var qs = pdfQs_(r);

if (!qs.length) throw new Error('à¦à¦‡ PDF à¦ à¦à¦–à¦¨à§‹ à¦ªà§à¦°à¦¶à§à¦¨ à¦¨à§‡à¦‡à¥¤ à¦†à¦—à§‡ "ðŸ¤– AI à¦ªà§à¦°à¦¶à§à¦¨ à¦¬à¦¾à¦¨à¦¾à¦“" à¦šà¦¾à¦ªà§à¦¨à¥¤');

meta = meta || {};

return qbAdd(pw, { section: meta.section || r.section, subj: meta.subj || r.subj, chapter: meta.chapter != null && meta.chapter !== '' ? meta.chapter : pdfChap_(r), board: meta.board, year: meta.year, src: 'pdf' }, qs);}// AI writes new questions straight into the bankfunction qbAI(pw, meta) {

auth_(pw);

meta = meta || {};

var ch = String(meta.chapter == null ? '' : meta.chapter);

var topic = clean_(meta.topic, 300) || ((meta.sectionLabel || meta.section || '') + ' ' + (meta.subjLabel || meta.subj || '') + (ch === '0' ? ' - whole syllabus' : ch ? ' - chapter ' + ch : ''));

var qs = aiMakeQuestions(pw, { topic: topic, n: meta.n, lang: meta.lang, level: meta.level, section: meta.sectionLabel || meta.section, scope: ch === '0' ? 'subject' : ch ? 'chapter' : '' });

return qbAdd(pw, { section: meta.section, subj: meta.subj, chapter: ch, board: meta.board, year: meta.year, src: 'ai' }, qs);}/* ---------- ðŸ“š guide books: a big book in parts (â‰¤ 14 MB each); AI reads each part and writes chapter-wise MCQs ---------- */var GB_HEADERS = ['id', 'title', 'section', 'subj', 'parts', 'done', 'created'];var GB_SUBJ = ['physics', 'chemistry', 'math', 'hmath', 'biology', 'bangla', 'english', 'ict', 'gk', 'bdaffairs', 'intl', 'science', 'mental', 'geo', 'ethics', 'other'];var GB_PART_MAX = 40 * 1024 * 1024;function gbRows_() { return rows_('GuideBooks', GB_HEADERS); }function gbJson_(v, d) { try { return JSON.parse(String(v || '').replace(/^~/, '')) || d; } catch (err) { return d; } }function gbFind_(id) { var l = gbRows_(); for (var i = 0; i < l.length; i++) if (String(l[i].id) === String(id)) return l[i]; return null; }function gbPublic_(r, counts) {

var parts = gbJson_(r.parts, []), done = gbJson_(r.done, {});

var c = counts[String(r.id)] || { n: 0, ch: {} };

return { id: String(r.id), title: String(r.title), section: String(r.section || ''), subj: String(r.subj || ''), count: c.n, chapters: Object.keys(c.ch).length,



parts: parts.map(function (p, i) { return { name: p.n, size: p.s || 0, done: done[i] || 0 }; }), created: r.created ? new Date(r.created).getTime() : 0 };}function gbList() {

return cached_('gbl_' + qbGen_(), function () {



var counts = {};



qbRows_().forEach(function (r) { var b = String(r.book || ''); if (!b) return; var c = counts[b] = counts[b] || { n: 0, ch: {} }; c.n++; c.ch[String(r.chapter) + '|' + String(r.chname || '') + '|' + String(r.subj)] = 1; });



return gbRows_().map(function (r) { return gbPublic_(r, counts); }).reverse();

});}// every question of one book, with its chapter (number + name) and subjectfunction gbQs(id) {

id = cell_(id, 20);

return cached_('gbq_' + qbGen_() + '_' + id, function () {



return qbRows_().filter(function (r) { return String(r.book) === id; }).map(function (r) {





var it = qbItem_(r); return { q: it.q, opts: it.opts, correct: it.correct, exp: it.exp, ch: it.ch, chname: it.chname, subj: it.subj };



});

});}function gbSave(pw, meta) {

auth_(pw);

meta = meta || {};

var title = cell_(meta.title, 150); if (!title) throw new Error('à¦¬à¦‡à¦¯à¦¼à§‡à¦° à¦¨à¦¾à¦® à¦²à¦¿à¦–à§à¦¨à¥¤');

var sh = sheet_('GuideBooks', GB_HEADERS), old = meta.id ? gbFind_(meta.id) : null;

if (old) { sh.getRange(old._row, 2, 1, 3).setValues([[title, cell_(meta.section, 30), cell_(meta.subj, 30)]]); bust_(); return String(old.id); }

var id = Utilities.getUuid().slice(0, 8);

sh.appendRow([id, title, cell_(meta.section, 30), cell_(meta.subj, 30), '~[]', '~{}', new Date()]);

bust_();

return id;}function gbAddFiles_(r, files) {

var parts = gbJson_(r.parts, []), have = {};

parts.forEach(function (p) { have[p.f] = 1; });

files.forEach(function (f) { if (!have[f.f]) parts.push(f); });

parts.sort(function (a, b) { return String(a.n).localeCompare(String(b.n), undefined, { numeric: true }); });

sheet_('GuideBooks', GB_HEADERS).getRange(r._row, 5, 1, 2).setValues([['~' + JSON.stringify(parts), '~{}']]); // order changed: progress starts again

bust_();

return parts.length;}// all PDFs inside a Google Drive folder become the parts of the book (sorted by name)function gbAddFolder(pw, id, link) {

auth_(pw);

var r = gbFind_(id); if (!r) throw new Error('à¦¬à¦‡ à¦ªà¦¾à¦“à¦¯à¦¼à¦¾ à¦¯à¦¾à¦¯à¦¼à¦¨à¦¿à¥¤');

var m = String(link || '').match(/folders\/([-\w]{20,})/) || String(link || '').match(/[-\w]{25,}/);

if (!m) throw new Error('à¦à¦Ÿà¦¾ Google Drive à¦«à§‹à¦²à§à¦¡à¦¾à¦°à§‡à¦° à¦²à¦¿à¦‚à¦• à¦¨à¦¾à¥¤');

var folder; try { folder = DriveApp.getFolderById(m[1] || m[0]); } catch (err) { throw new Error('à¦«à§‹à¦²à§à¦¡à¦¾à¦°à¦Ÿà¦¾ à¦–à§‹à¦²à¦¾ à¦¯à¦¾à¦¯à¦¼à¦¨à¦¿à¥¤ à¦†à¦ªà¦¨à¦¾à¦° à¦¨à¦¿à¦œà§‡à¦° Google Drive à¦à¦° à¦«à§‹à¦²à§à¦¡à¦¾à¦° à¦¦à¦¿à¦¨à¥¤'); }

var it = folder.getFilesByType(MimeType.PDF), files = [], big = [];

while (it.hasNext()) { var f = it.next(); if (f.getSize() > GB_PART_MAX) { big.push(f.getName()); continue; } files.push({ f: f.getId(), n: cell_(f.getName(), 120), s: f.getSize() }); }

if (!files.length) throw new Error(big.length ? 'à¦«à§‹à¦²à§à¦¡à¦¾à¦°à§‡à¦° PDF à¦—à§à¦²à§‹ à¦…à¦¨à§‡à¦• à¦¬à¦¡à¦¼ (à§ªà§¦ MB à¦à¦° à¦¬à§‡à¦¶à¦¿)à¥¤ à¦›à§‹à¦Ÿ à¦­à¦¾à¦— à¦•à¦°à§‡ à¦¦à¦¿à¦¨à¥¤' : 'à¦«à§‹à¦²à§à¦¡à¦¾à¦°à§‡ à¦•à§‹à¦¨à§‹ PDF à¦¨à§‡à¦‡à¥¤');

return { parts: gbAddFiles_(r, files), skipped: big };}function gbAddPart(pw, id, meta) {

auth_(pw);

var r = gbFind_(id); if (!r) throw new Error('à¦¬à¦‡ à¦ªà¦¾à¦“à¦¯à¦¼à¦¾ à¦¯à¦¾à¦¯à¦¼à¦¨à¦¿à¥¤');

var bytes = Utilities.base64Decode(String((meta || {}).data || ''));

if (!bytes.length) throw new Error('PDF à¦¬à¦¾à¦›à¦¾à¦‡ à¦•à¦°à§à¦¨à¥¤');

if (bytes.length > PDF_MAX) throw new Error('à¦à¦‡ à¦­à¦¾à¦—à¦Ÿà¦¾ à§§à§« MB à¦à¦° à¦¬à§‡à¦¶à¦¿à¥¤ Drive à¦«à§‹à¦²à§à¦¡à¦¾à¦° à¦¦à¦¿à¦¯à¦¼à§‡ à¦¯à§‹à¦— à¦•à¦°à§à¦¨à¥¤');

var file = pdfFolder_().createFile(Utilities.newBlob(bytes, 'application/pdf', cell_(meta.name || 'part.pdf', 120)));

return gbAddFiles_(r, [{ f: file.getId(), n: cell_(meta.name || file.getName(), 120), s: bytes.length }]);}function gbDelete(pw, id) {

auth_(pw);

var r = gbFind_(id); if (!r) return true;

var lock = LockService.getScriptLock(); lock.waitLock(30000);

try {



var sh = sheet_('QBank', QB_HEADERS);



qbRows_().filter(function (q) { return String(q.book) === String(id); }).map(function (q) { return q._row; }).sort(function (a, b) { return b - a; }).forEach(function (rw) { sh.deleteRow(rw); });



sheet_('GuideBooks', GB_HEADERS).deleteRow(r._row);

} finally { lock.releaseLock(); }

bust_();

return true;}// remove the questions that came from one part (to make them again)function gbClearPart(pw, id, idx) {

auth_(pw);

var r = gbFind_(id); if (!r) throw new Error('à¦¬à¦‡ à¦ªà¦¾à¦“à¦¯à¦¼à¦¾ à¦¯à¦¾à¦¯à¦¼à¦¨à¦¿à¥¤');

var parts = gbJson_(r.parts, []), p = parts[Number(idx)]; if (!p) throw new Error('à¦­à¦¾à¦— à¦ªà¦¾à¦“à¦¯à¦¼à¦¾ à¦¯à¦¾à¦¯à¦¼à¦¨à¦¿à¥¤');

var lock = LockService.getScriptLock(); lock.waitLock(30000);

try {



var sh = sheet_('QBank', QB_HEADERS);



qbRows_().filter(function (q) { return String(q.book) === String(id) && String(q.src) === 'book:' + Number(idx); }).map(function (q) { return q._row; }).sort(function (a, b) { return b - a; }).forEach(function (rw) { sh.deleteRow(rw); });



var done = gbJson_(r.done, {}); delete done[Number(idx)];



sheet_('GuideBooks', GB_HEADERS).getRange(r._row, 6).setValue('~' + JSON.stringify(done));

} finally { lock.releaseLock(); }

bust_();

return true;}function geminiUploadFile_(fileId, key) {

var cache = CacheService.getScriptCache(), ck = 'gbf_' + fileId, uri = cache.get(ck);

if (uri) return uri;

var blob = DriveApp.getFileById(fileId).getBlob(), bytes = blob.getBytes();

var start = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/upload/v1beta/files', {



method: 'post', contentType: 'application/json', muteHttpExceptions: true, payload: JSON.stringify({ file: { display_name: 'book-' + fileId } }),



headers: { 'x-goog-api-key': key, 'X-Goog-Upload-Protocol': 'resumable', 'X-Goog-Upload-Command': 'start', 'X-Goog-Upload-Header-Content-Length': String(bytes.length), 'X-Goog-Upload-Header-Content-Type': 'application/pdf' } });

var hd = start.getAllHeaders(), up = '';

for (var h in hd) if (String(h).toLowerCase() === 'x-goog-upload-url') up = String(hd[h]);

if (!up) throw new Error('AI à¦¤à§‡ PDF à¦ªà¦¾à¦
à¦¾à¦¨à§‹ à¦¯à¦¾à¦¯à¦¼à¦¨à¦¿ (' + start.getResponseCode() + ')à¥¤ AI key à¦
à¦¿à¦• à¦†à¦›à§‡ à¦•à¦¿à¦¨à¦¾ à¦¦à§‡à¦–à§à¦¨à¥¤');

var res = UrlFetchApp.fetch(up, { method: 'post', contentType: 'application/pdf', payload: bytes, muteHttpExceptions: true, headers: { 'X-Goog-Upload-Offset': '0', 'X-Goog-Upload-Command': 'upload, finalize' } });

var body = {}; try { body = JSON.parse(res.getContentText() || '{}'); } catch (err) {}

if (res.getResponseCode() !== 200 || !body.file || !body.file.uri) throw new Error('AI à¦¤à§‡ PDF à¦ªà¦¾à¦
à¦¾à¦¨à§‹ à¦¯à¦¾à¦¯à¦¼à¦¨à¦¿à¥¤ à¦­à¦¾à¦—à¦Ÿà¦¾ à¦›à§‹à¦Ÿ à¦•à¦°à§‡ à¦†à¦¬à¦¾à¦° à¦šà§‡à¦·à§à¦Ÿà¦¾ à¦•à¦°à§à¦¨à¥¤');

for (var w = 0; w < 20 && body.file.state === 'PROCESSING'; w++) {



Utilities.sleep(2000);



try { body.file = JSON.parse(UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/' + body.file.name, { headers: { 'x-goog-api-key': key }, muteHttpExceptions: true }).getContentText()); } catch (err) { break; }

}

if (body.file.state === 'FAILED') throw new Error('AI à¦à¦‡ PDF à¦ªà¦¡à¦¼à¦¤à§‡ à¦ªà¦¾à¦°à§‡à¦¨à¦¿à¥¤');

cache.put(ck, body.file.uri, 21600);

return body.file.uri;}// AI reads one part and writes MCQs for every chapter it finds there (in its own words, not copied from the book)function gbPartAI(pw, id, idx, perCh) {

auth_(pw);

var r = gbFind_(id); if (!r) throw new Error('à¦¬à¦‡ à¦ªà¦¾à¦“à¦¯à¦¼à¦¾ à¦¯à¦¾à¦¯à¦¼à¦¨à¦¿à¥¤');

var parts = gbJson_(r.parts, []), i = Number(idx), p = parts[i];

if (!p) throw new Error('à¦­à¦¾à¦— à¦ªà¦¾à¦“à¦¯à¦¼à¦¾ à¦¯à¦¾à¦¯à¦¼à¦¨à¦¿à¥¤');

var key = PropertiesService.getScriptProperties().getProperty('GEMINI_KEY');

if (!key) throw new Error('à¦†à¦—à§‡ "ðŸ¤– AI" à¦Ÿà§à¦¯à¦¾à¦¬à§‡ Gemini key à¦¦à¦¿à¦¨à¥¤');

perCh = Math.max(3, Math.min(15, Number(perCh) || 8));

var uri = geminiUploadFile_(p.f, key);

var schema = { type: 'OBJECT', properties: { chapters: { type: 'ARRAY', items: { type: 'OBJECT', properties: {



n: { type: 'INTEGER' }, name: { type: 'STRING' }, subj: { type: 'STRING' }, mcq: MCQ_SCHEMA } , required: ['n', 'name', 'mcq'] } } }, required: ['chapters'] };

var prompt = 'These pages are part ' + (i + 1) + ' of ' + parts.length + ' of the book/guide "' + r.title + '" (file: ' + p.n + '). The pages may be scanned and in Bangla. ' +



'Find every chapter (à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼) or main topic that has real study content in these pages; skip cover, advertisement, index and answer-key-only pages. ' +



'For each one give: n = the chapter number printed in the book (0 if none), name = the chapter/topic name as printed, ' +



'subj = one of [' + GB_SUBJ.join(', ') + '] (the subject of that chapter), and mcq = up to ' + perCh + ' important exam MCQs that test that chapter\'s content. ' +



'Write every question in your own words (do not copy the book\'s questions word for word), exactly 4 options, one correct (index 0-3, mix positions), and a one-line explanation. ' +



'Use the same language as the book. Make sure every marked answer is truly correct. At most 30 questions in total.';

var t = gemini_([{ role: 'user', parts: [{ fileData: { mimeType: 'application/pdf', fileUri: uri } }, { text: prompt }] }],



{ sys: 'You are an experienced Bangladeshi teacher who writes accurate, original exam questions.', schema: schema, maxTokens: 14000, temp: 0.35, fast: true });

var o; try { o = JSON.parse(t); } catch (err) { throw new Error('AI à¦à¦° à¦‰à¦¤à§à¦¤à¦° à¦ªà¦¡à¦¼à¦¾ à¦¯à¦¾à¦¯à¦¼à¦¨à¦¿à¥¤ à¦†à¦¬à¦¾à¦° à¦šà§‡à¦·à§à¦Ÿà¦¾ à¦•à¦°à§à¦¨à¥¤'); }

var rows = [], now = new Date(), chs = [];

(o.chapters || []).forEach(function (c) {



var qs = cleanMcq_(c.mcq || []); if (!qs.length) return;



var sj = GB_SUBJ.indexOf(String(c.subj || '')) >= 0 ? String(c.subj) : (String(r.subj || '') || 'other');



if (r.subj && r.subj !== 'mixed') sj = String(r.subj);



var n = Math.max(0, Math.min(99, Number(c.n) || 0)), name = cell_(c.name, 120);



chs.push((n ? n + '. ' : '') + name + ' (' + qs.length + ')');



qs.forEach(function (q) {





rows.push([Utilities.getUuid().slice(0, 8), cell_(r.section, 30), sj, n ? String(n) : '', '', '', '~' + q.q, '~' + JSON.stringify(q.opts), q.correct, q.exp ? '~' + q.exp : '', 'book:' + i, now, String(r.id), name]);



});

});

if (!rows.length) throw new Error('à¦à¦‡ à¦­à¦¾à¦—à§‡ à¦ªà¦¡à¦¼à¦¾à¦° à¦®à¦¤à§‹ à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼ à¦ªà¦¾à¦“à¦¯à¦¼à¦¾ à¦¯à¦¾à¦¯à¦¼à¦¨à¦¿ (à¦¹à¦¯à¦¼à¦¤à§‹ à¦¸à§‚à¦šà¦¿/à¦¬à¦¿à¦œà§à¦žà¦¾à¦ªà¦¨à§‡à¦° à¦ªà¦¾à¦¤à¦¾)à¥¤');

var lock = LockService.getScriptLock(); lock.waitLock(30000);

try {



var sh = sheet_('QBank', QB_HEADERS); qbHead_(sh);



sh.getRange(sh.getLastRow() + 1, 1, rows.length, QB_HEADERS.length).setValues(rows);



var fresh = gbFind_(id), done = gbJson_(fresh.done, {}); done[i] = (done[i] || 0) + rows.length;



sheet_('GuideBooks', GB_HEADERS).getRange(fresh._row, 6).setValue('~' + JSON.stringify(done));

} finally { lock.releaseLock(); }

bust_();

return { added: rows.length, chapters: chs };}/* ---------- ðŸ“— Grammar à¦¬à¦‡ (Masters English): à¦ªà§à¦°à§‹ à¦¬à¦‡ à¦Ÿà¦ªà¦¿à¦• à¦§à¦°à§‡, à¦²à¦¾à¦‡à¦¨ à¦§à¦°à§‡ à¦¬à¦¾à¦‚à¦²à¦¾, à¦Ÿà¦ªà¦¿à¦•à§‡à¦° MCQ à¦¦à¦¿à¦¯à¦¼à§‡ à¦ªà¦°à§€à¦•à§à¦·à¦¾ ---------- */// The teacher uploads the book file once (Teacher â†’ ðŸ“— Grammar à¦¬à¦‡). Every topic is kept as its own file in Drive.// Bangla meaning of each English line is made by AI once per page and saved in the "GramBangla" sheet for everyone.var GRAM_BN_HEADERS = ['key', 'time', 'd1', 'd2', 'd3'];function gramIdx_() {

var v = getSetting_('gramIdx');

if (!v) return null;

try { return JSON.parse(v); } catch (err) { return null; }}function gramFind_(id) {

var idx = gramIdx_(); if (!idx) throw new Error('à¦¶à¦¿à¦•à§à¦·à¦• à¦à¦–à¦¨à§‹ Grammar à¦¬à¦‡ à¦†à¦ªà¦²à§‹à¦¡ à¦•à¦°à§‡à¦¨à¦¨à¦¿à¥¤');

for (var i = 0; i < idx.topics.length; i++) if (idx.topics[i].id === String(id)) return idx.topics[i];

throw new Error('à¦Ÿà¦ªà¦¿à¦•à¦Ÿà¦¿ à¦ªà¦¾à¦“à¦¯à¦¼à¦¾ à¦¯à¦¾à¦¯à¦¼à¦¨à¦¿à¥¤');}// list of topics (small, cached)function gramList() {

if (getSetting_('engOn') === 'FALSE') throw new Error('English section à¦à¦–à¦¨ à¦¬à¦¨à§à¦§à¥¤');

var idx = gramIdx_();

if (!idx) return { topics: [], ver: '' };

var topics = idx.topics.map(function (t) { return { id: t.id, n: t.n, title: t.title, bn: t.bn, pages: t.pages, from: t.from, to: t.to, qs: t.qs, book: t.book || idx.name || 'Grammar' }; });

// return topics in the book's own order: each book (first-seen) then topic number 1,2,3â€¦

var bo = {}, seq = 0; topics.forEach(function (t) { if (bo[t.book] == null) bo[t.book] = seq++; });

topics.sort(function (a, b) { return (bo[a.book] - bo[b.book]) || ((a.n || 0) - (b.n || 0)); });

return { ver: idx.ver, name: idx.name || '', topics: topics };}// whole topic file from Drive; every page is also put in the fast cache one by onefunction gramLoad_(t, ver) {

var c = CacheService.getScriptCache();

var o = JSON.parse(DriveApp.getFileById(t.file).getBlob().getDataAsString('UTF-8'));

var put = {};

o.pages.forEach(function (pg, k) { var js = JSON.stringify(pg); if (js.length < 95000) put['gp|' + ver + '|' + t.id + '|' + k] = js; });

var qs = JSON.stringify(o.qs || []);

try { c.putAll(put, 21600); cachePutBig_(c, 'gq|' + ver + '|' + t.id, qs, 21600); } catch (err) {}

return o;}// all book MCQs of one topic (for the exam)function gramQsOcr_(t) {

var ver = gramIdx_().ver, c = CacheService.getScriptCache(), hit = null;

try { hit = cacheGetBig_(c, 'gq|' + ver + '|' + t.id); } catch (err) {}

if (hit) { try { return JSON.parse(hit); } catch (err) {} }

return gramLoad_(t, ver).qs || [];}// MCQs of the AI-cleaned pages, one small row per pagefunction gramMcqPut_(p, m) {

var sh = sheet_('GramMcq', ['key', 'm']), key = 'p' + p, js = JSON.stringify(m || []).slice(0, 49000), cell = null;

if (sh.getLastRow() >= 2) cell = sh.getRange(2, 1, sh.getLastRow() - 1, 1).createTextFinder(key).matchEntireCell(true).findNext();

if (cell) sh.getRange(cell.getRow(), 2).setValue('~' + js); else sh.appendRow([key, '~' + js]);}function gramQs(id, raw) {

var t = gramFind_(id), qs = gramQsOcr_(t);

if (raw || !gramSrc_().length) return qs;

var c = CacheService.getScriptCache(), ck = 'gqm|' + gramIdx_().ver + '|' + t.id, hit = null;

try { hit = cacheGetBig_(c, ck); } catch (err) {}

if (hit) { try { return JSON.parse(hit); } catch (err) {} }

var map = {};

rows_('GramMcq', ['key', 'm']).forEach(function (r) { try { map[String(r.key).slice(1)] = JSON.parse(String(r.m).replace(/^~/, '')); } catch (err) {} });

var out = [], seen = {};

qs.forEach(function (q) {



if (!(q.p in seen)) { var m = map[String(q.p)]; seen[q.p] = m && m.length ? m : null;





if (seen[q.p]) seen[q.p].forEach(function (x) { out.push({ q: x.q, o: x.o, a: x.a, p: q.p, c: 1 }); }); }



if (!seen[q.p]) out.push(q);

});

try { cachePutBig_(c, ck, JSON.stringify(out), 600); } catch (err) {}

return out;}// one page of a topic + its saved Bangla linesfunction gramPage(id, k) {

var t = gramFind_(id), ver = gramIdx_().ver, c = CacheService.getScriptCache();

k = Math.max(0, Math.min(t.pages - 1, Number(k) || 0));

var js = c.get('gp|' + ver + '|' + t.id + '|' + k), pg = null;

if (js) { try { pg = JSON.parse(js); } catch (err) {} }

if (!pg) pg = gramLoad_(t, ver).pages[k];

var cl = gramClGet_(pg.p);

return { k: k, p: pg.p, b: pg.b, cl: cl, bn: cl ? null : gramBnGet_(t.id + '|' + pg.p), src: gramSrc_().length > 0 };}function gramBnSheet_() { return sheet_('GramBangla', GRAM_BN_HEADERS); }// clean page text made by AI from the real scanned page (key = PDF page number)var GRAM_CL_HEADERS = ['key', 'time', 'd1', 'd2', 'd3', 'd4', 'd5'];function gramClSheet_() { return sheet_('GramClean', GRAM_CL_HEADERS); }function gramClGet_(p) {

var key = 'p' + p, c = CacheService.getScriptCache(), hit = null;

try { hit = cacheGetBig_(c, 'gc|' + key); } catch (err) {}

if (hit) { try { return JSON.parse(hit); } catch (err) {} }

var sh = gramClSheet_();

if (sh.getLastRow() < 2) return null;

var cell = sh.getRange(2, 1, sh.getLastRow() - 1, 1).createTextFinder(key).matchEntireCell(true).findNext();

if (!cell) return null;

var v = sh.getRange(cell.getRow(), 3, 1, 5).getValues()[0], s = '';

for (var i = 0; i < 5; i++) { var x = String(v[i] || ''); s += x.charAt(0) === '~' ? x.slice(1) : x; }

try { var o = JSON.parse(s); try { cachePutBig_(c, 'gc|' + key, s, 21600); } catch (err) {} return o; } catch (err) { return null; }}function gramClPut_(p, obj) {

var key = 'p' + p, js = JSON.stringify(obj);

if (js.length > 225000) throw new Error('page too big');

var parts = [0, 1, 2, 3, 4].map(function (i) { var x = js.slice(i * 45000, (i + 1) * 45000); return x ? '~' + x : ''; });

var sh = gramClSheet_(), cell = null;

if (sh.getLastRow() >= 2) cell = sh.getRange(2, 1, sh.getLastRow() - 1, 1).createTextFinder(key).matchEntireCell(true).findNext();

if (cell) sh.getRange(cell.getRow(), 2, 1, 6).setValues([[new Date()].concat(parts)]);

else sh.appendRow([key, new Date()].concat(parts));

try { cachePutBig_(CacheService.getScriptCache(), 'gc|' + key, js, 21600); } catch (err) {}

try { CacheService.getScriptCache().remove('gqc|' + key); } catch (err) {}}// the scanned book (PDF parts named like ...-p1-101.pdf) kept in a Drive folderfunction gramSrc_() { var v = getSetting_('gramSrc'); try { return v ? JSON.parse(v) : []; } catch (err) { return []; } }function gramSrcSet(pw, link) {

auth_(pw);

var m = String(link || '').match(/folders\/([\w-]{10,})/) || String(link || '').match(/[?&]id=([\w-]{10,})/) || String(link || '').trim().match(/^([\w-]{20,})$/);

if (!m) throw new Error('Google Drive à¦«à§‹à¦²à§à¦¡à¦¾à¦°à§‡à¦° à¦²à¦¿à¦‚à¦•à¦Ÿà¦¾ à¦¦à¦¿à¦¨à¥¤');

var folder; try { folder = DriveApp.getFolderById(m[1]); } catch (err) { throw new Error('à¦«à§‹à¦²à§à¦¡à¦¾à¦°à¦Ÿà¦¾ à¦–à§‹à¦²à¦¾ à¦¯à¦¾à¦šà§à¦›à§‡ à¦¨à¦¾à¥¤ à¦²à¦¿à¦‚à¦• à¦
à¦¿à¦• à¦†à¦›à§‡ à¦•à¦¿à¦¨à¦¾ à¦¦à§‡à¦–à§à¦¨à¥¤'); }

var it = folder.getFiles(), list = [];

while (it.hasNext()) {



var f = it.next(), n = f.getName(), r = n.match(/p(\d+)\s*-\s*(\d+)/i);



if (!r || !/pdf/i.test(f.getMimeType())) continue;



if (f.getSize() > 19 * 1024 * 1024) throw new Error(n + ' à¦«à¦¾à¦‡à¦²à¦Ÿà¦¾ à§§à§¯ MB à¦à¦° à¦¬à§‡à¦¶à¦¿à¥¤');



list.push({ from: Number(r[1]), to: Number(r[2]), file: f.getId(), name: n });

}

if (!list.length) throw new Error('à¦«à§‹à¦²à§à¦¡à¦¾à¦°à§‡ à¦¬à¦‡à¦¯à¦¼à§‡à¦° à¦­à¦¾à¦—à¦—à§à¦²à§‹ (à¦¯à§‡à¦®à¦¨ masters-english-part01-p1-101.pdf) à¦ªà¦¾à¦“à¦¯à¦¼à¦¾ à¦¯à¦¾à¦¯à¦¼à¦¨à¦¿à¥¤');

list.sort(function (a, b) { return a.from - b.from; });

setSetting_('gramSrc', JSON.stringify(list));

setSetting_('gramPtr', '0');

return list.length;}// AI reads the real page and writes it cleanly, line by line, with Bangla under English lines, and lists the page's MCQsfunction gramMakeClean_(p, hint) {

var have = gramClGet_(p); if (have) return have;

var src = gramSrc_().filter(function (x) { return p >= x.from && p <= x.to; })[0];

if (!src) throw new Error('à¦à¦‡ à¦ªà§ƒà¦·à§à¦
à¦¾à¦° PDF à¦­à¦¾à¦— à¦ªà¦¾à¦“à¦¯à¦¼à¦¾ à¦¯à¦¾à¦¯à¦¼à¦¨à¦¿à¥¤');

var n = p - src.from + 1;

var blob = DriveApp.getFileById(src.file).getBlob();

var part = { inlineData: { mimeType: 'application/pdf', data: Utilities.base64Encode(blob.getBytes()) } };

var schema = { type: 'OBJECT', properties: {



L: { type: 'ARRAY', items: { type: 'OBJECT', properties: { t: { type: 'STRING' }, k: { type: 'STRING' }, bn: { type: 'STRING' } }, required: ['t', 'k'] } },



m: { type: 'ARRAY', items: { type: 'OBJECT', properties: { q: { type: 'STRING' }, o: { type: 'ARRAY', items: { type: 'STRING' } }, a: { type: 'INTEGER' } }, required: ['q', 'o', 'a'] } } }, required: ['L', 'm'] };

var prompt = 'This PDF is a part of a scanned Bangladeshi English grammar book written in Bangla and English. Work ONLY on page ' + n + ' of this PDF file (page 1 = the first page of this file)' +



(hint ? '. That page begins roughly like this (rough scan text, for finding the page only): "' + hint + '"' : '') + '.\n' +



'L = the whole page written out cleanly, line by line, in reading order, from top to bottom. Copy every word exactly as printed: do not skip, shorten, summarise or add anything, keep exam-source tags like [DU (B) 05-06]. Only fix scanning mistakes. ' +



'For a table, write one line per row with cells separated by " | ". For each line: t = the text; k = "h" for a heading, "q" for a question line, "o" for an options line, "a" for an answer or explanation line, "x" for anything else; ' +



'bn = the SAME line said in the OTHER language, so every teaching line becomes bilingual: if the line is mainly English (a sentence, example, rule, question or options), put its natural easy Bangla meaning (for options give the meaning of each option); if the line is mainly Bangla, put its clear simple English translation. Leave bn empty only for a pure heading, a lone source tag, bare numbers, or a single word already printed with its meaning.\n' +



'm = every multiple-choice question on this page: q = the question (without the number and source tag), o = the options text (without the a) b) letters), a = index of the correct answer as printed after "Ans" (0 for a, 1 for b â€¦), or -1 if no answer is printed.';

var txt = gemini_([{ role: 'user', parts: [part, { text: prompt }] }], { schema: schema, maxTokens: 24000, temp: 0.1, fast: true, file: src.file,



sys: 'You are a careful book typist for Bangladeshi students. You copy scanned pages exactly and make every teaching line bilingual: English lines get a simple Bangla meaning, Bangla lines get a simple English translation. Reply only with the JSON asked for.' });

var o;

try { o = JSON.parse(txt); } catch (err) { throw new Error('AI à¦à¦° à¦‰à¦¤à§à¦¤à¦° à¦ªà¦¡à¦¼à¦¾ à¦¯à¦¾à¦¯à¦¼à¦¨à¦¿à¥¤ à¦†à¦¬à¦¾à¦° à¦šà§‡à¦·à§à¦Ÿà¦¾ à¦•à¦°à§‹à¥¤'); }

var out = { L: (o.L || []).map(function (l) { return [clean_(l.t, 2000), String(l.k || 'x').slice(0, 1), clean_(l.bn, 3000)]; }).filter(function (l) { return l[0]; }),



m: (o.m || []).map(function (q) { return { q: clean_(q.q, 1500), o: (q.o || []).slice(0, 6).map(function (x) { return clean_(x, 500); }), a: Number(q.a) }; }).filter(function (q) { return q.q && q.o.length >= 2 && q.a >= 0 && q.a < q.o.length; }) };

if (!out.L.length) throw new Error('AI à¦ªà§ƒà¦·à§à¦
à¦¾à¦Ÿà¦¾ à¦ªà¦¡à¦¼à¦¤à§‡ à¦ªà¦¾à¦°à§‡à¦¨à¦¿à¥¤');

gramClPut_(p, out);

try { gramMcqPut_(p, out.m); } catch (err) {}

return out;}function gramHint_(b) { var s = []; for (var i = 0; i < b.length && s.join(' ').length < 160; i++) s.push(Array.isArray(b[i]) ? b[i][0] : (b[i].r || [])[0]); return s.join(' ').slice(0, 200).replace(/"/g, "'"); }function gramBnGet_(key) {

var c = CacheService.getScriptCache(), hit = c.get('gb|' + key);

if (hit) { try { return JSON.parse(hit); } catch (err) {} }

var sh = gramBnSheet_();

if (sh.getLastRow() < 2) return null;

var cell = sh.getRange(2, 1, sh.getLastRow() - 1, 1).createTextFinder(key).matchEntireCell(true).findNext();

if (!cell) return null;

var v = sh.getRange(cell.getRow(), 3, 1, 3).getValues()[0], s = '';

for (var i = 0; i < 3; i++) { var x = String(v[i] || ''); s += x.charAt(0) === '~' ? x.slice(1) : x; }

try { var o = JSON.parse(s); if (s.length < 95000) c.put('gb|' + key, s, 21600); return o; } catch (err) { return null; }}function gramBnPut_(key, obj) {

var js = JSON.stringify(obj);

if (js.length > 135000) return;

var parts = [0, 1, 2].map(function (p) { var x = js.slice(p * 45000, (p + 1) * 45000); return x ? '~' + x : ''; });

var sh = gramBnSheet_(), cell = null;

if (sh.getLastRow() >= 2) cell = sh.getRange(2, 1, sh.getLastRow() - 1, 1).createTextFinder(key).matchEntireCell(true).findNext();

if (cell) sh.getRange(cell.getRow(), 2, 1, 4).setValues([[new Date()].concat(parts)]);

else sh.appendRow([key, new Date()].concat(parts));

try { if (js.length < 95000) CacheService.getScriptCache().put('gb|' + key, js, 21600); } catch (err) {}}// the English text of one block that needs a Bangla linefunction gramEnText_(b) {

if (Array.isArray(b)) return b[1] ? b[0] : '';

return b && b.e ? (b.r || []).join('\n') : '';}// text of any line (English or Bangla) so we can make it bilingual both waysfunction gramAnyText_(b) {

if (Array.isArray(b)) return b[0] || '';

return b ? (b.r || []).join('\n') : '';}// AI: Bangla meaning for every English line of one page (made once, then saved for everyone)function gramMakeBn_(t, pg) {

var key = t.id + '|' + pg.p, have = gramBnGet_(key);

if (have) return have;

var items = [];

pg.b.forEach(function (b, i) { var s = gramAnyText_(b); if (s && s.trim()) items.push({ i: i, en: s, q: !Array.isArray(b) }); });

var out = {};

if (items.length) {



var schema = { type: 'ARRAY', items: { type: 'OBJECT', properties: { i: { type: 'INTEGER' }, bn: { type: 'STRING' } }, required: ['i', 'bn'] } };



var prompt = 'These lines are from a Bangladeshi English grammar book (topic: ' + t.title + '). The text was scanned, so it may have small OCR mistakes and exam-source tags in brackets like [DU (B) 05-06] — ignore those tags. ' +





'For every item write the SAME line in the OTHER language (bn), so each line becomes bilingual: if the line is mainly English, give its natural easy Bangla meaning as a Bangladeshi teacher would say it; if the line is mainly Bangla, give its clear simple English translation. ' +





'If an item is a multiple-choice question, give the other-language meaning of the question, then on the next line each option like "a) â€¦ b) â€¦ c) â€¦ d) â€¦". ' +





'For a single word or phrase give its meaning in the other language. Do not explain grammar, do not skip any item, keep the same i. For bare numbers or a lone source tag, bn may be empty.\n\n' +





items.map(function (x) { return '#' + x.i + (x.q ? ' (MCQ)' : '') + ': ' + x.en; }).join('\n');



var txt = gemini_([{ role: 'user', parts: [{ text: prompt }] }], { schema: schema, maxTokens: 12000, temp: 0.2, fast: true,





sys: 'You make grammar-book lines bilingual for Bangladeshi students: English â†’ simple Bangla, Bangla â†’ simple English. Reply only with the JSON asked for.' });



var arr = [];



try { arr = JSON.parse(txt); } catch (err) { throw new Error('AI à¦à¦° à¦‰à¦¤à§à¦¤à¦° à¦ªà¦¡à¦¼à¦¾ à¦¯à¦¾à¦¯à¦¼à¦¨à¦¿à¥¤ à¦†à¦¬à¦¾à¦° à¦šà§‡à¦·à§à¦Ÿà¦¾ à¦•à¦°à§‹à¥¤'); }



(arr || []).forEach(function (x) { if (x && x.bn != null && pg.b[x.i] !== undefined) out[x.i] = clean_(x.bn, 3000); });

}

gramBnPut_(key, out);

return out;}// student opens a page that has no Bangla yetfunction gramClean(id, k) {

var pg = gramPage(id, k);

if (pg.cl) return pg.cl;

var set = settings_();

if (set.aiOn === 'FALSE' || !PropertiesService.getScriptProperties().getProperty('GEMINI_KEY')) throw new Error('AI à¦¬à¦¨à§à¦§');

var c = CacheService.getScriptCache(), busy = 'gcbusy|' + pg.p;

if (c.get(busy)) throw new Error('AI à¦à¦‡ à¦ªà§ƒà¦·à§à¦
à¦¾à¦Ÿà¦¾ à¦à¦–à¦¨ à¦ªà¦°à¦¿à¦·à§à¦•à¦¾à¦° à¦•à¦°à¦›à§‡â€¦ à§§ à¦®à¦¿à¦¨à¦¿à¦Ÿ à¦ªà¦°à§‡ à¦†à¦¬à¦¾à¦° à¦–à§‹à¦²à§‹à¥¤');

c.put(busy, '1', 120);

try { return gramMakeClean_(pg.p, gramHint_(pg.b)); } finally { c.remove(busy); }}function gramBn(id, k, roll, token) {

var t = gramFind_(id), pg = gramPage(id, k);

if (pg.bn) return pg.bn;

var set = settings_();

if (set.aiOn === 'FALSE' || !PropertiesService.getScriptProperties().getProperty('GEMINI_KEY')) throw new Error('à¦¬à¦¾à¦‚à¦²à¦¾ à¦…à¦°à§à¦¥ à¦à¦–à¦¨à§‹ à¦¤à§ˆà¦°à¦¿ à¦¹à¦¯à¦¼à¦¨à¦¿ (AI à¦¬à¦¨à§à¦§)à¥¤');

var c = CacheService.getScriptCache(), busy = 'gbusy|' + t.id + '|' + pg.p;

if (c.get(busy)) { Utilities.sleep(6000); var again = gramBnGet_(t.id + '|' + pg.p); if (again) return again; throw new Error('à¦¬à¦¾à¦‚à¦²à¦¾ à¦…à¦°à§à¦¥ à¦¤à§ˆà¦°à¦¿ à¦¹à¦šà§à¦›à§‡â€¦ à¦à¦•à¦Ÿà§ à¦ªà¦°à§‡ à¦†à¦¬à¦¾à¦° à¦–à§‹à¦²à§‹à¥¤'); }

c.put(busy, '1', 90);

try { return gramMakeBn_(t, { p: pg.p, b: pg.b }); } finally { c.remove(busy); }}// teacher: upload the book file (made from the Word files: 59 topics, every line of every page, MCQs with answers)function gramImport(pw, b64) {

auth_(pw);

var bytes = Utilities.base64Decode(String(b64 || ''));

var text;

try { text = Utilities.ungzip(Utilities.newBlob(bytes, 'application/x-gzip', 'book.json.gz')).getDataAsString('UTF-8'); }

catch (err) { text = Utilities.newBlob(bytes).getDataAsString('UTF-8'); }

var book;

try { book = JSON.parse(text); } catch (err) { throw new Error('à¦«à¦¾à¦‡à¦²à¦Ÿà¦¿ à¦
à¦¿à¦• à¦¨à¦¯à¦¼à¥¤ grammar-book à¦«à¦¾à¦‡à¦²à¦Ÿà¦¾à¦‡ à¦¬à§‡à¦›à§‡ à¦¨à¦¿à¦¨à¥¤'); }

if (!book || !book.topics || !book.topics.length) throw new Error('à¦«à¦¾à¦‡à¦²à§‡ à¦•à§‹à¦¨à§‹ à¦Ÿà¦ªà¦¿à¦• à¦¨à§‡à¦‡à¥¤');

var root = pdfFolder_(), it = root.getFoldersByName('Grammar-Book'), folder = it.hasNext() ? it.next() : root.createFolder('Grammar-Book');

var bookName = clean_(book.name, 200) || 'Grammar';

var ver = String(Date.now()).slice(-8), topics = [];

book.topics.forEach(function (t) {



var f = folder.createFile('topic-' + t.id + '.json', JSON.stringify({ pages: t.pages, qs: t.qs }), 'application/json');



topics.push({ id: t.id, n: t.n, title: t.title, bn: t.bn, pages: t.pages.length, from: t.pages.length ? t.pages[0].p : 0, to: t.pages.length ? t.pages[t.pages.length - 1].p : 0, qs: (t.qs || []).length, file: f.getId(), book: bookName });

});

// keep other books, replace only this book â†’ separate grammar sections

var prev = gramIdx_(), others = [];

if (prev && prev.topics && prev.topics.length) {



others = prev.topics.filter(function (t) { return (t.book || prev.name || '') !== bookName; });



others.forEach(function (t) { if (!t.book) t.book = prev.name || 'Grammar'; });

}

var all = others.concat(topics), keep = {}; all.forEach(function (t) { keep[t.file] = 1; });

var fit = folder.getFiles(); while (fit.hasNext()) { var ff = fit.next(); if (!keep[ff.getId()]) ff.setTrashed(true); }

setSetting_('gramIdx', JSON.stringify({ ver: ver, name: bookName, topics: all }));

setSetting_('gramPtr', '0');

var pages = 0, qs = 0; topics.forEach(function (t) { pages += t.pages; qs += t.qs; });

return { topics: topics.length, pages: pages, qs: qs };}// upload in small steps (one topic per call) so even a slow phone/PC never gets stuckfunction gramFolder_() { var root = pdfFolder_(), it = root.getFoldersByName('Grammar-Book'); return it.hasNext() ? it.next() : root.createFolder('Grammar-Book'); }function gramImportTopic(pw, ver, t) {

auth_(pw);

if (!t || !t.id || !t.pages) throw new Error('à¦Ÿà¦ªà¦¿à¦•à§‡à¦° à¦¡à§‡à¦Ÿà¦¾ à¦
à¦¿à¦• à¦¨à§‡à¦‡à¥¤');

var id = String(t.id).replace(/[^\w]/g, '').slice(0, 10);

var f = gramFolder_().createFile('topic-' + id + '-' + String(ver).replace(/\W/g, '').slice(0, 12) + '.json', JSON.stringify({ pages: t.pages, qs: t.qs || [] }), 'application/json');

return { id: id, n: Number(t.n) || 0, title: clean_(t.title, 200), bn: clean_(t.bn, 200), pages: t.pages.length, from: t.pages.length ? t.pages[0].p : 0, to: t.pages.length ? t.pages[t.pages.length - 1].p : 0, qs: (t.qs || []).length, file: f.getId() };}function gramImportEnd(pw, ver, name, topics) {

auth_(pw);

if (!topics || !topics.length) throw new Error('à¦•à§‹à¦¨à§‹ à¦Ÿà¦ªà¦¿à¦• à¦†à¦ªà¦²à§‹à¦¡ à¦¹à¦¯à¦¼à¦¨à¦¿à¥¤');

var bookName = clean_(name, 200) || 'Grammar';

topics.forEach(function (t) { t.book = bookName; });

// keep the other books (if any) and replace only the topics of THIS book â†’ two or more separate grammar sections

var prev = gramIdx_(), others = [];

if (prev && prev.topics && prev.topics.length) {



others = prev.topics.filter(function (t) { return (t.book || prev.name || '') !== bookName; });



others.forEach(function (t) { if (!t.book) t.book = prev.name || 'Grammar'; });

}

var all = others.concat(topics);

var keep = {}; all.forEach(function (t) { keep[t.file] = 1; });

var old = gramFolder_().getFiles(); while (old.hasNext()) { var f = old.next(); if (!keep[f.getId()]) f.setTrashed(true); }

setSetting_('gramIdx', JSON.stringify({ ver: String(ver).slice(0, 12), name: bookName, topics: all }));

setSetting_('gramPtr', '0');

var pages = 0, qs = 0; topics.forEach(function (t) { pages += t.pages; qs += t.qs; });

var books = {}; all.forEach(function (t) { books[t.book || bookName] = 1; });

return { topics: topics.length, pages: pages, qs: qs, books: Object.keys(books).length };}function gramStatus(pw) {

auth_(pw);

var idx = gramIdx_(); if (!idx) return { ready: false };

var pages = 0, qs = 0; idx.topics.forEach(function (t) { pages += t.pages; qs += t.qs; });

// per-book breakdown, so the teacher can confirm each book is its own separate section (never merged)

var bk = {}, order = [];

idx.topics.forEach(function (t) { var b = t.book || idx.name || 'Grammar'; if (!bk[b]) { bk[b] = { name: b, topics: 0, pages: 0 }; order.push(b); } bk[b].topics++; bk[b].pages += t.pages; });

var books = order.map(function (b) { return bk[b]; });

var src = gramSrc_(), sh = src.length ? gramClSheet_() : gramBnSheet_(), done = Math.max(0, sh.getLastRow() - 1);

var on = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'gramBnJob'; });

return { ready: true, topics: idx.topics.length, pages: pages, qs: qs, bnDone: Math.min(done, pages), running: on, src: src.length, clean: src.length > 0, books: books };}// teacher: make Bangla for the whole book in the background (a few pages every 5 minutes until finished)function gramBnAll(pw, start) {

auth_(pw);

ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'gramBnJob') ScriptApp.deleteTrigger(t); });

if (start === false) return gramStatus(pw);

if (!PropertiesService.getScriptProperties().getProperty('GEMINI_KEY')) throw new Error('à¦†à¦—à§‡ ðŸ¤– AI à¦Ÿà§à¦¯à¦¾à¦¬à§‡ Gemini key à¦¦à¦¿à¦¨à¥¤');

ScriptApp.newTrigger('gramBnJob').timeBased().everyMinutes(5).create();

return gramStatus(pw);}function gramBnJob() {

var t0 = Date.now(), idx = gramIdx_(); if (!idx) return;

var c = CacheService.getScriptCache(); if (c.get('gramJob')) return;

c.put('gramJob', '1', 290);

try {



var ptr = Number(getSetting_('gramPtr')) || 0, list = [], fails = 0;



idx.topics.forEach(function (t) { for (var k = 0; k < t.pages; k++) list.push([t, k]); });



while (ptr < list.length && Date.now() - t0 < 240000 && fails < 3) {





var t = list[ptr][0], k = list[ptr][1];





try {







var pg = gramPage(t.id, k);







if (pg.src) { if (!pg.cl) gramMakeClean_(pg.p, gramHint_(pg.b)); }







else if (!pg.bn) gramMakeBn_(t, { p: pg.p, b: pg.b });







ptr++; fails = 0;





} catch (err) { fails++; if (/busy|limit|429/i.test(String(err))) break; if (fails >= 2) { ptr++; fails = 0; } }



}



setSetting_('gramPtr', String(ptr));



if (ptr >= list.length) ScriptApp.getProjectTriggers().forEach(function (tr) { if (tr.getHandlerFunction() === 'gramBnJob') ScriptApp.deleteTrigger(tr); });

} finally { c.remove('gramJob'); }}/* ---------- âš¡ JSON API for the fast copy of the site (GitHub Pages / app) ---------- */// exactly the same calls the page already makes through google.script.run, listed one by onevar PUBLIC_API = {

addPdfLink: addPdfLink, aiMakeQuestions: aiMakeQuestions, approveStudents: approveStudents, askAI: askAI, gbList: gbList, gbQs: gbQs, gbSave: gbSave, gbAddFolder: gbAddFolder, gbAddPart: gbAddPart, gbDelete: gbDelete, gbPartAI: gbPartAI, gbClearPart: gbClearPart, qbList: qbList, qbAdd: qbAdd, qbDelete: qbDelete, qbFromPdf: qbFromPdf, qbAI: qbAI, qbCounts: qbCounts, changePassword: changePassword, autoExplain: autoExplain,

bookLesson: bookLesson, bookToc: bookToc, boot: boot, checkStudent: checkStudent, deleteCourse: deleteCourse, deleteExam: deleteExam,

deletePdf: deletePdf, deleteResult: deleteResult, deleteStudent: deleteStudent, englishAI: englishAI, genPdfForStudent: genPdfForStudent,

genPdfQuestions: genPdfQuestions, getCourse: getCourse, getExam: getExam, getMerit: getMerit, getMyResults: getMyResults, getMyReview: getMyReview,

getPdfQuestions: getPdfQuestions, getStudyReport: getStudyReport, studyBeat: studyBeat, studyMates: studyMates, studyPing: studyPing, guardianView: guardianView, hasPassword: hasPassword, listCourses: listCourses, listOpenExams: listOpenExams,

listPdfs: listPdfs, loadProfile: loadProfile, memoryAI: memoryAI, ping: ping, saveCourse: saveCourse, saveExam: saveExam, saveNotices: saveNotices,

savePhoto: savePhoto, saveProfile: saveProfile, saveSite: saveSite, sendGuardian: sendGuardian, sendMarkSheets: sendMarkSheets, setAIKey: setAIKey,

setAccess: setAccess, setAvatar: setAvatar, setBlocked: setBlocked, setExamOpen: setExamOpen, setMarks: setMarks, setNote: setNote, setPassword: setPassword,

setPdfMeta: setPdfMeta, setPdfQuestions: setPdfQuestions, submitExam: submitExam, teacherData: teacherData, teacherLogin: teacherLogin,

testAI: testAI, uploadPdf: uploadPdf, studentPdfAI: studentPdfAI,

gramList: gramList, gramPage: gramPage, gramQs: gramQs, gramBn: gramBn, gramImport: gramImport, gramStatus: gramStatus, gramBnAll: gramBnAll, gramImportTopic: gramImportTopic, gramImportEnd: gramImportEnd, gramClean: gramClean, gramSrcSet: gramSrcSet};function doPost(e) {

var out;

try {



var req = JSON.parse((e && e.postData && e.postData.contents) || '{}'), fn = String(req.fn || '');



if (!Object.prototype.hasOwnProperty.call(PUBLIC_API, fn)) throw new Error('Unknown action.');



var r = PUBLIC_API[fn].apply(null, Array.isArray(req.args) ? req.args : []);



out = { ok: true, r: r === undefined ? null : r };

} catch (err) {



out = { ok: false, e: String((err && err.message) || err).replace(/^Exception:\s*/, '') };

}

return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);}// teacher: make index.html for GitHub Pages with this script's link already inside (saved in the teacher's own Drive)function fastSiteFile(pw) {

auth_(pw);

var url = ScriptApp.getService().getUrl();

if (!url || !/\/exec$/.test(url)) throw new Error('à¦†à¦—à§‡ Deploy â†’ Manage deployments à¦¥à§‡à¦•à§‡ web app deploy à¦•à¦°à§à¦¨, à¦¤à¦¾à¦°à¦ªà¦° /exec à¦²à¦¿à¦‚à¦• à¦¥à§‡à¦•à§‡ Teacher à¦ªà§à¦¯à¦¾à¦¨à§‡à¦² à¦–à§à¦²à§‡ à¦†à¦¬à¦¾à¦° à¦šà§‡à¦·à§à¦Ÿà¦¾ à¦•à¦°à§à¦¨à¥¤');

var html = INDEX_HTML.replace("'<?= page ?>'", "'student'")



.replace('<head>', '<head>\n<script>window.OE_API = ' + JSON.stringify(url) + ';</script>\n<meta name="viewport" content="width=device-width, initial-scale=1">\n<title>Online Exam</title>');

var folder = pdfFolder_(), name = 'index.html';

var old = folder.getFilesByName(name); while (old.hasNext()) old.next().setTrashed(true);

var f = folder.createFile(name, html, MimeType.HTML);

return { url: 'https://drive.google.com/uc?export=download&id=' + f.getId(), size: html.length };}var INDEX_HTML = "<!DOCTYPE html>\n<html lang=\"bn\">\n<head>\n<meta charset=\"utf-8\">\n<meta name=\"viewport\" content=\"width=device-width, initial-scale=1\">\n<title>Online Exam</title>\n<link rel=\"preconnect\" href=\"https://fonts.googleapis.com\">\n<link rel=\"preconnect\" href=\"https://fonts.gstatic.com\" crossorigin>\n<link rel=\"preconnect\" href=\"https://cdn.jsdelivr.net\" crossorigin>\n<link href=\"https://fonts.googleapis.com/css2?family=Hind+Siliguri:wght@400;500;600;700&family=Noto+Serif+Bengali:wght@400;500;600;700&family=Fraunces:opsz,wght@9..144,600;9..144,700&display=swap\" rel=\"stylesheet\" media=\"print\" onload=\"this.media='all'\">\n<!-- KaTeX is loaded lazily (only when a page actually shows math) — keeps every normal page light -->\n<script>var __KATEX_BASE='https://cdn.jsdelivr.net/npm/katex@0.16.11/dist/';</script>\n<style>\n/*\nVOICE: warm, trustworthy coaching portal; the teacher's own website, not a toy.\nIDEA: an answer sheet (OMR card) on a deep teal desk: bubbles to fill, a stamped score.\nCOLOUR and TYPE: deep teal to night-blue band, paper white cards, vermilion stamp + saffron highlight; Fraunces titles, Hind Siliguri body.\n*/\n:root{color-scheme:light;\n--bg:#f1f5f6;--paper:#ffffff;--ink:#10262c;--mute:#5a6f75;--line:#dde6e8;--teal:#0d4a57;--teal2:#0f6e80;--deep:#0a2f45;\n--tint:#e6f1f3;--stamp:#e0482d;--sun:#f2a516;--ok:#1d7a4c;--okbg:#e4f5eb;--bad:#c2361f;--badbg:#fdebe7;--blank:#a35f00;--blankbg:#fff4dc;\n--shadow:0 1px 2px rgba(10,40,48,.05),0 10px 30px -8px rgba(10,40,48,.14);--r:18px}\n*{box-sizing:border-box;min-width:0}\nhtml{scroll-behavior:smooth}\nbody{margin:0;background:var(--bg);color:var(--ink);font:16px/1.6 \"Hind Siliguri\",system-ui,sans-serif;overflow-x:clip;-webkit-tap-highlight-color:transparent}\nh1,h2,h3{font-family:Fraunces,\"Hind Siliguri\",Georgia,serif;line-height:1.15;margin:0;text-wrap:balance}\nh1{font-size:clamp(30px,5vw,52px);letter-spacing:-.01em}h2{font-size:clamp(22px,3vw,28px)}h3{font-size:20px}\nbutton,input,select,textarea{font:inherit;color:inherit}\na{color:var(--teal2)}\n.wrap{max-width:1180px;margin:0 auto;padding:0 max(4vw,16px)}\n.top{background:radial-gradient(1200px 400px at 85% -10%,rgba(242,165,22,.22),transparent 60%),radial-gradient(900px 500px at -10% 120%,rgba(63,163,181,.35),transparent 60%),linear-gradient(135deg,var(--teal),var(--deep));color:#fff;position:relative;overflow:hidden}\n.top::after{content:\"\";position:absolute;inset:0;background-image:radial-gradient(rgba(255,255,255,.07) 1.2px,transparent 1.3px);background-size:22px 22px;pointer-events:none}\n.top>.wrap{position:relative;z-index:1}\n.nav{display:flex;align-items:center;gap:14px;min-height:70px;flex-wrap:wrap}\n.brand{display:flex;align-items:center;gap:10px;font-weight:700;font-size:19px;color:#fff;text-decoration:none}\n.brand svg{flex:none}\n.nav .sp{flex:1}\n.pill{border:1px solid rgba(255,255,255,.35);background:rgba(255,255,255,.06);color:#fff;border-radius:999px;padding:8px 16px;min-height:40px;cursor:pointer;font-weight:600;display:inline-flex;align-items:center;gap:6px;transition:background .15s}\n.pill:hover,.pill.on{background:#fff;color:var(--teal)}\n.hero{display:grid;grid-template-columns:minmax(0,1.15fr) minmax(0,.85fr);gap:40px;align-items:center;padding:30px 0 70px}\n.hero p{color:#d3e6ea;font-size:18px;max-width:540px;margin:14px 0 0}\n.hero .art{display:flex;justify-content:center}\n.hero svg{width:100%;max-width:360px;height:auto}\n.band{padding-top:36px;padding-bottom:64px}\n.card{background:var(--paper);border:1px solid var(--line);border-radius:var(--r);box-shadow:var(--shadow);padding:24px}\n.grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(280px,1fr));gap:18px}\n.lift{margin-top:-46px;position:relative;z-index:2}\nlabel{display:block;font-weight:600;font-size:14px;margin:0 0 6px}\ninput[type=text],input[type=password],input[type=number],input[type=tel],input[type=email],select,textarea{width:100%;min-height:48px;border:1.5px solid var(--line);background:var(--paper);border-radius:12px;padding:10px 13px;font-size:16px;transition:border-color .15s}\ntextarea{min-height:90px;resize:vertical}\ninput:focus,select:focus,textarea:focus,button:focus-visible{outline:3px solid color-mix(in srgb,var(--teal2) 40%,transparent);outline-offset:1px;border-color:var(--teal2)}\n.btn{display:inline-flex;align-items:center;justify-content:center;gap:8px;min-height:48px;padding:10px 22px;border-radius:12px;border:0;background:linear-gradient(180deg,#13809a,var(--teal2));color:#fff;font-weight:700;cursor:pointer;text-decoration:none;box-shadow:0 6px 14px -6px rgba(15,110,128,.6);transition:transform .12s,filter .12s}\n.btn:hover{filter:brightness(1.07)}.btn:active{transform:translateY(1px)}.btn:disabled{opacity:.55;cursor:wait}\n.btn.ghost{background:var(--paper);color:var(--teal2);border:1.5px solid var(--line);box-shadow:none}\n.btn.warm{background:linear-gradient(180deg,#f0603f,var(--stamp));box-shadow:0 6px 14px -6px rgba(224,72,45,.6)}\n.btn.sm{min-height:38px;padding:6px 14px;font-size:14px;border-radius:10px}\n.btn.danger{background:var(--paper);color:var(--bad);border:1.5px solid var(--line);box-shadow:none}\n.btn.light{background:#fff;color:var(--teal);box-shadow:none}\n.row{display:flex;gap:12px;flex-wrap:wrap;align-items:center}\n.f2{display:grid;grid-template-columns:repeat(auto-fit,minmax(200px,1fr));gap:14px}\n.mute{color:var(--mute)}.small{font-size:14px}\n.tag{display:inline-flex;align-items:center;gap:4px;font-size:13px;font-weight:600;padding:3px 11px;border-radius:999px;background:var(--tint);color:var(--teal2)}\n.tag.open{background:var(--okbg);color:var(--ok)}.tag.closed{background:var(--badbg);color:var(--bad)}\n.tag.warn{background:var(--blankbg);color:var(--blank)}\n.exam-card{display:flex;flex-direction:column;gap:12px;position:relative;overflow:hidden;transition:transform .15s,box-shadow .15s}\n.exam-card::before{content:\"\";position:absolute;inset:0 0 auto;height:5px;background:linear-gradient(90deg,var(--teal2),var(--sun))}\n.exam-card:hover{transform:translateY(-3px);box-shadow:0 14px 34px -10px rgba(10,40,48,.25)}\n.exam-card h3{font-size:21px}\n.exam-card>.tag{align-self:flex-start}\n.exam-card .btn{margin-top:auto}\n.meta{display:flex;gap:8px 16px;flex-wrap:wrap;color:var(--mute);font-size:14px}\n.meta span{display:inline-flex;align-items:center;gap:5px}\n.empty{text-align:center;padding:48px 20px;color:var(--mute)}\n.notice{padding:12px 16px;border-radius:12px;background:var(--tint);font-size:15px}\n.notice.err{background:var(--badbg);color:var(--bad)}\n.sec{display:flex;align-items:center;gap:10px;margin:34px 0 16px}\n.sec h2{flex:none}.sec::after{content:\"\";flex:1;height:1px;background:var(--line)}\n/* teacher profile on the home page */\n.tcard{display:flex;align-items:center;gap:18px;background:rgba(255,255,255,.09);border:1px solid rgba(255,255,255,.2);border-radius:22px;padding:16px 18px;backdrop-filter:blur(6px);max-width:540px;margin-bottom:22px}\n.tcard .who-n{font-family:Fraunces,serif;font-size:22px;font-weight:700;line-height:1.2}\n.tcard .who-r{color:#cfe3e7;font-size:15px}\n.tcard .who-e{color:#ffd88a;font-size:14px;margin-top:2px;line-height:1.4}\n.photo{flex:none;width:84px;height:84px;border-radius:50%;object-fit:cover;border:3px solid #fff;box-shadow:0 6px 18px rgba(0,0,0,.25);background:var(--teal);color:#fff;display:grid;place-items:center;font:700 30px Fraunces,serif}\n.photo.big{width:150px;height:150px;font-size:52px;border-color:var(--paper)}\n.hero-photo{display:flex;justify-content:center;align-items:center;position:relative}\n.hero-photo .ringbg{position:absolute;width:250px;height:250px;border-radius:50%;border:2px dashed rgba(255,255,255,.3)}\n.hero-photo img,.hero-photo .photo{width:200px;height:200px;font-size:64px;border-width:5px;position:relative}\n.about{display:grid;grid-template-columns:auto minmax(0,1fr);gap:26px;align-items:start}\n.clist{display:grid;grid-template-columns:repeat(auto-fit,minmax(220px,1fr));gap:10px;margin-top:16px}\n.citem{display:flex;align-items:center;gap:12px;padding:12px 14px;border:1px solid var(--line);border-radius:14px;text-decoration:none;color:var(--ink);background:var(--bg);overflow-wrap:anywhere}\na.citem:hover{border-color:var(--teal2)}\n.citem i{flex:none;width:38px;height:38px;border-radius:12px;display:grid;place-items:center;font-style:normal;font-size:18px;background:var(--tint)}\n.citem b{display:block;font-size:13px;color:var(--mute);font-weight:600}\n.edu{margin-top:14px;padding:14px 16px;border-radius:14px;background:var(--blankbg);white-space:pre-wrap}\n.edu b{display:block;color:var(--blank);margin-bottom:4px}\n/* student \"me\" bar */\n.me{display:flex;align-items:center;gap:14px;flex-wrap:wrap}\n.me .av{width:52px;height:52px;border-radius:50%;background:linear-gradient(135deg,var(--sun),var(--stamp));color:#fff;display:grid;place-items:center;font:700 20px Fraunces,serif;flex:none}\n.av.av-ill{font-size:30px;overflow:hidden;padding:0}\n.av.av-ill svg{width:100%;height:100%;display:block}\n.av-cell svg{width:100%;height:100%;display:block;border-radius:50%}\n.av-grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(58px,1fr));gap:10px}\n.av-cell{aspect-ratio:1;border-radius:50%;border:2px solid transparent;display:grid;place-items:center;font-size:30px;cursor:pointer;color:#fff;box-shadow:var(--shadow);transition:transform .12s}\n.av-cell:hover{transform:scale(1.08)}\n.av-cell.on{border-color:var(--ink);box-shadow:0 0 0 3px color-mix(in srgb,var(--teal2) 40%,transparent)}\n/* cartoon avatar builder */\n.av-build .av-h{margin:16px 0 8px;font-size:15px;font-weight:700}\n.av-top{display:flex;gap:16px;align-items:center;flex-wrap:wrap}\n.av-prev{width:132px;height:132px;border-radius:22px;overflow:hidden;flex:none;box-shadow:var(--shadow);border:2px solid var(--line)}\n.av-prev svg{width:100%;height:100%;display:block}\n.av-ctl{display:flex;flex-direction:column;gap:10px;flex:1;min-width:160px}\n.av-ctl .btn{width:100%}\n.av-swatch{display:flex;gap:10px;flex-wrap:wrap}\n.av-sw{width:38px;height:38px;border-radius:50%;border:2px solid var(--line);cursor:pointer;padding:0;transition:transform .12s}\n.av-sw:hover{transform:scale(1.1)}\n.av-sw.on{border-color:var(--ink);box-shadow:0 0 0 3px color-mix(in srgb,var(--teal2) 45%,transparent)}\n.av-styles{display:flex;gap:10px;overflow-x:auto;padding:4px 2px 8px;-webkit-overflow-scrolling:touch}\n.av-stile{flex:none;width:72px;border:1.5px solid var(--line);background:var(--paper);border-radius:14px;padding:6px 6px 4px;cursor:pointer;display:flex;flex-direction:column;align-items:center;gap:4px;transition:border-color .12s}\n.av-stile.on{border-color:var(--teal2);background:#eef6f7;box-shadow:0 0 0 2px color-mix(in srgb,var(--teal2) 25%,transparent)}\n.av-mini{width:52px;height:52px;border-radius:12px;overflow:hidden;display:block}\n.av-mini svg{width:100%;height:100%;display:block}\n.av-stile small{font-size:12px;font-weight:600}\n.av-toggles{display:flex;gap:8px;flex-wrap:wrap}\n.av-tg{border:1.5px solid var(--line);background:var(--bg);border-radius:999px;padding:8px 14px;font-weight:600;font-size:14px;cursor:pointer;min-height:40px}\n.av-tg.on{background:var(--teal2);border-color:var(--teal2);color:#fff}\n/* à¦à¦•à¦¸à¦¾à¦¥à§‡ à¦ªà¦¡à¦¼à¦¿ leaderboard */\n.mate-hd{padding:14px 16px;font-weight:700;border-bottom:1px solid var(--line);background:linear-gradient(135deg,var(--tint),#fff)}\n.mate{display:flex;align-items:center;gap:12px;padding:12px 14px;border-bottom:1px dashed var(--line)}\n.mate:last-child{border-bottom:0}\n.mate.me{background:var(--blankbg)}\n.mate-av{width:48px;height:48px;border-radius:14px;flex:none}\n.mate-av.av-ill{border-radius:14px}\n.mate-av.av-ill svg{border-radius:0}\n.mate-in{flex:1;min-width:0}\n.mate-in b{display:block;line-height:1.3;overflow:hidden;text-overflow:ellipsis}\n.mate-badge{flex:none;font-size:13px;font-weight:700;padding:5px 12px;border-radius:999px}\n.mate-badge.on{background:#ffe0ef;color:#c01f6a}\n.mate-ping{flex:none;background:linear-gradient(180deg,#3aa0ff,#2f7fe0)!important;box-shadow:0 4px 10px -4px rgba(47,127,224,.6)}\n.me .who{flex:1;min-width:180px}\n.me .who b{font-size:19px;display:block;line-height:1.3}\n/* exam taking */\n.bar{position:sticky;top:0;z-index:5;background:color-mix(in srgb,var(--paper) 92%,transparent);backdrop-filter:blur(8px);border-bottom:1px solid var(--line);box-shadow:0 2px 12px rgba(0,0,0,.05)}\n.bar .wrap{display:flex;align-items:center;gap:16px;min-height:64px;flex-wrap:wrap;padding-block:8px}\n.timer{font-variant-numeric:tabular-nums;font-weight:700;font-size:20px;padding:6px 14px;border-radius:12px;background:var(--tint);white-space:nowrap}\n.timer.low{background:var(--badbg);color:var(--bad);animation:pulse 1s infinite}\n@keyframes pulse{50%{opacity:.6}}\n.prog{flex:1;min-width:120px;height:10px;border-radius:9px;background:var(--tint);overflow:hidden}\n.prog i{display:block;height:100%;background:linear-gradient(90deg,var(--teal2),var(--sun));transition:width .3s}\n.paper{max-width:800px;margin:0 auto}\n.q{background:var(--paper);border:1px solid var(--line);border-radius:var(--r);padding:22px 24px;margin-bottom:16px;box-shadow:var(--shadow);border-left:6px solid var(--line)}\n.q .num{font-weight:700;color:var(--teal2);font-size:14px;display:flex;gap:8px;flex-wrap:wrap;align-items:center}\n.q .txt{font-size:18px;font-weight:600;margin:6px 0 14px;white-space:pre-wrap}\n.q.ok{border-left-color:var(--ok)}.q.bad{border-left-color:var(--bad)}\n.q.blank,.q.skip{border-left-color:var(--sun);background:linear-gradient(0deg,var(--blankbg),var(--blankbg)) padding-box;border-color:#f3d79a}\n.opt{display:flex;align-items:center;gap:14px;width:100%;text-align:left;background:var(--paper);border:1.5px solid var(--line);border-radius:14px;padding:10px 14px;min-height:54px;margin-top:9px;cursor:pointer;font-size:16px;transition:border-color .12s,background .12s}\n.opt:hover{border-color:var(--teal2)}\n.bub{flex:none;width:32px;height:32px;border-radius:50%;border:2px solid var(--teal2);display:grid;place-items:center;font-weight:700;font-size:14px;color:var(--teal2);transition:background .15s}\n.opt.sel{border-color:var(--teal2);background:var(--tint)}\n.opt.sel .bub{background:var(--teal2);color:#fff}\n.opt.right{border-color:var(--ok);background:var(--okbg)}.opt.right .bub{background:var(--ok);border-color:var(--ok);color:#fff}\n.opt.wrong{border-color:var(--bad);background:var(--badbg)}.opt.wrong .bub{background:var(--bad);border-color:var(--bad);color:#fff}\n.opt.want{border:2px dashed var(--ok);background:var(--okbg)}.opt.want .bub{background:var(--ok);border-color:var(--ok);color:#fff}\n.opt:disabled{cursor:default;color:var(--ink)}\n.opt .lbl{margin-left:auto;font-size:13px;font-weight:700;white-space:nowrap}\n.dots{display:flex;flex-wrap:wrap;gap:7px;margin:16px 0}\n.dot{width:36px;height:36px;border-radius:50%;border:1.5px solid var(--line);background:var(--paper);font-size:13px;font-weight:600;cursor:pointer}\n.dot.done{background:var(--teal2);border-color:var(--teal2);color:#fff}\n.exp{margin-top:14px;padding:12px 16px;border-radius:14px;background:#eef4ff;border:1px solid #cfdcf7;color:#1f3a6b;white-space:pre-wrap}\n.exp b{display:block;font-size:14px;margin-bottom:2px}\n.miss{margin-top:12px;padding:10px 14px;border-radius:12px;background:#ffe7b3;color:#6b3f00;font-weight:600}\n/* result */\n.score{display:grid;grid-template-columns:auto minmax(0,1fr);gap:28px;align-items:center}\n.ring{width:170px;height:170px;position:relative}\n.ring svg{width:100%;height:100%;transform:rotate(-90deg)}\n.ring b{position:absolute;inset:0;display:grid;place-items:center;font-family:Fraunces,serif;font-size:40px;line-height:1}\n.ring b small{display:block;font-size:15px;font-family:\"Hind Siliguri\";color:var(--mute);text-align:center}\n.chips{display:flex;gap:10px;flex-wrap:wrap;margin:14px 0}\n.chip{display:flex;flex-direction:column;align-items:center;min-width:92px;padding:10px 14px;border-radius:14px;font-weight:600;font-size:14px;border:1.5px solid transparent;cursor:pointer;background:var(--tint);color:var(--teal2)}\n.chip b{font-size:24px;font-family:Fraunces,serif;line-height:1.1}\n.chip.c-ok{background:var(--okbg);color:var(--ok)}.chip.c-bad{background:var(--badbg);color:var(--bad)}.chip.c-blank{background:var(--blankbg);color:var(--blank)}\n.chip.on{border-color:currentColor;box-shadow:0 0 0 3px color-mix(in srgb,currentColor 18%,transparent)}\n/* modal */\n.modal{position:fixed;inset:0;background:rgba(5,20,24,.55);display:grid;place-items:center;padding:16px;z-index:20;animation:fade .15s}\n@keyframes fade{from{opacity:0}}\n.modal .card{max-width:460px;width:100%;max-height:90vh;overflow:auto}\n/* teacher */\n.tabs{display:flex;gap:6px;flex-wrap:wrap;margin-bottom:22px;background:var(--paper);border:1px solid var(--line);border-radius:16px;padding:6px;box-shadow:var(--shadow)}\n.tab{border:0;background:transparent;padding:10px 16px;border-radius:12px;font-weight:600;color:var(--mute);cursor:pointer;min-height:44px}\n.tab.on{background:var(--teal2);color:#fff}\n.stats{display:grid;grid-template-columns:repeat(auto-fit,minmax(150px,1fr));gap:14px;margin-bottom:18px}\n.stat{background:var(--paper);border:1px solid var(--line);border-radius:16px;padding:16px 18px;box-shadow:var(--shadow)}\n.stat b{display:block;font-family:Fraunces,serif;font-size:32px;line-height:1.1;color:var(--teal2)}\n.stat span{color:var(--mute);font-size:14px}\ntable{width:100%;border-collapse:collapse;font-size:15px}\nth,td{padding:11px 10px;border-bottom:1px solid var(--line);text-align:left;vertical-align:middle}\nth{font-size:13px;color:var(--mute);font-weight:600}\ntd.n,th.n{text-align:right;font-variant-numeric:tabular-nums;white-space:nowrap}\n.rank{display:inline-grid;place-items:center;width:28px;height:28px;border-radius:50%;background:var(--tint);font-weight:700;font-size:13px}\n.rank.g1{background:#f5c542;color:#4a3500}.rank.g2{background:#cfd8dc;color:#263238}.rank.g3{background:#e0a46f;color:#3e2210}\n.qrow{display:grid;grid-template-columns:44px minmax(0,1fr) 54px;gap:10px;align-items:center;padding:7px 0;font-size:14px}\n.meter{height:10px;border-radius:9px;background:var(--tint);overflow:hidden}.meter i{display:block;height:100%;border-radius:9px}\n.qedit{border:1px solid var(--line);border-radius:16px;padding:16px;margin-bottom:14px;background:var(--paper)}\n.qedit .oprow{display:grid;grid-template-columns:auto minmax(0,1fr);gap:10px;align-items:center;margin-top:8px}\n.qedit input[type=radio]{width:22px;height:22px;accent-color:var(--ok)}\n.qedit .qexp{min-height:60px;margin-top:10px;background:#f6f9ff}\n.switch{display:inline-flex;align-items:center;gap:8px;font-weight:600;font-size:15px;cursor:pointer;min-height:44px}\n.switch input{width:20px;height:20px;accent-color:var(--teal2)}\n.linkbox{display:flex;gap:8px;flex-wrap:wrap}.linkbox input{flex:1;min-width:200px}\n.foot{padding:30px 0;color:var(--mute);font-size:14px;text-align:center;border-top:1px solid var(--line);margin-top:20px}\n.toast{position:fixed;left:50%;bottom:24px;transform:translateX(-50%);background:var(--ink);color:#fff;padding:12px 20px;border-radius:12px;z-index:30;font-weight:600;box-shadow:0 10px 30px rgba(0,0,0,.25);max-width:90vw;text-align:center}\n.scroll{overflow-x:auto}\n.hide{display:none!important}\n.wans{width:100%;min-height:130px;border:1.5px solid var(--line);border-radius:14px;padding:12px 14px;background:var(--paper);font-size:16px}\n.ansbox{white-space:pre-wrap;background:var(--tint);border-radius:12px;padding:12px 14px;margin-top:6px}\n.avatar{width:72px;height:72px;border-radius:50%;background:var(--teal);color:#fff;display:grid;place-items:center;font:700 28px Fraunces,serif}\n.mk{width:90px!important;min-height:42px!important}\n.modal .card.wide{max-width:740px;max-height:88vh;overflow:auto}\n.ph-edit{display:flex;align-items:center;gap:18px;flex-wrap:wrap;margin-bottom:18px}\n.hero:has(.hero-photo) .tcard .photo{display:none}\n.crumb{display:flex;align-items:center;gap:8px;flex-wrap:wrap;margin:0 0 14px;font-size:14px}\n.crumb-b{border:0;background:rgba(15,118,110,.08);color:var(--teal2,#0f6e80);padding:6px 12px;border-radius:999px;cursor:pointer;font-weight:600;font-size:14px}\n.crumb-b:hover{background:rgba(15,118,110,.16)}\n.crumb-s{color:var(--mute);font-weight:700}.crumb-c{font-weight:700}\n.sects{display:grid;grid-template-columns:repeat(auto-fit,minmax(150px,1fr));gap:12px;margin-bottom:18px}\n.sect{display:flex;align-items:center;gap:12px;text-align:left;padding:14px 16px;border-radius:16px;border:1.5px solid var(--line);background:var(--paper);cursor:pointer;box-shadow:var(--shadow);transition:transform .12s,border-color .12s}\n.sect:hover{transform:translateY(-2px)}\n.sect i{font-style:normal;font-size:24px;width:46px;height:46px;border-radius:14px;display:grid;place-items:center;background:var(--tint);flex:none}\n.sect b{display:block;font-size:17px;line-height:1.2}.sect small{color:var(--mute);font-size:13px}\n.sect.on{border-color:var(--teal2);background:linear-gradient(135deg,#e6f4f6,#fff);box-shadow:0 0 0 3px color-mix(in srgb,var(--teal2) 18%,transparent)}\n.sect-ssc i,.tag.sect-ssc{background:#e3eeff;color:#1f4fa8}.sect-hsc i,.tag.sect-hsc{background:#e2f6ea;color:#17703f}.sect-admission i,.tag.sect-admission{background:#fdebe7;color:#b3361f}.sect-other i,.tag.sect-other{background:#f1ecfb;color:#5b3aa0}\n.opt.locked{opacity:.45;cursor:not-allowed}\n.askai{margin-top:12px}\n.aibox{white-space:normal}.aibox .aitext{margin-top:6px}\n.chat{padding:0;overflow:hidden}\n.chat-log{height:min(60vh,560px);overflow-y:auto;padding:20px;display:flex;flex-direction:column;gap:12px;background:linear-gradient(180deg,#f7fafb,#fff)}\n.chat-in{display:flex;gap:10px;padding:12px;border-top:1px solid var(--line);align-items:flex-end}\n.chat-in textarea{min-height:52px;max-height:160px}\n.chat-in .btn{white-space:nowrap}\n.chat+.row,.chat .row.small{padding:0 16px 12px}\n.msg{max-width:85%;padding:11px 15px;border-radius:18px;white-space:pre-wrap;overflow-wrap:anywhere;line-height:1.55}\n.msg.me{align-self:flex-end;background:var(--teal2);color:#fff;border-bottom-right-radius:6px}\n.msg.bot{align-self:flex-start;background:var(--paper);border:1px solid var(--line);border-bottom-left-radius:6px;box-shadow:0 2px 8px rgba(0,0,0,.04)}\n.msg.err{background:var(--badbg);color:var(--bad);border-color:#f3c2b8}\n.msg code{background:var(--tint);padding:1px 5px;border-radius:5px}\n.typing{display:flex;gap:5px}.typing i{width:8px;height:8px;border-radius:50%;background:var(--mute);animation:blink 1s infinite}.typing i:nth-child(2){animation-delay:.2s}.typing i:nth-child(3){animation-delay:.4s}\n@keyframes blink{50%{opacity:.25}}\n.chat-hi{display:flex;gap:14px;align-items:flex-start}\n.bot-av{width:46px;height:46px;border-radius:50%;display:grid;place-items:center;font-size:24px;background:linear-gradient(135deg,var(--sun),var(--stamp));flex:none}\n.ai-ico{display:inline-block;vertical-align:middle;border-radius:50%;object-fit:cover;width:22px;height:22px;background:#fff}\n.sp-nudge{display:flex;align-items:center;gap:10px;margin:12px 0 2px;padding:10px 14px;border-radius:14px;background:rgba(255,255,255,.12);border:1px solid rgba(255,255,255,.22);color:#fff;font-size:14.5px;line-height:1.5;backdrop-filter:blur(4px)}\n.sp-nudge .ai-ico{flex:none;width:28px;height:28px}\n.sp-nudge .btn{flex:none}\n.ai-ico.sm{width:22px;height:22px}\n.ai-ico.md{width:38px;height:38px}\n.btn .ai-ico{margin-right:2px}\n.bot-av{background:#fff;overflow:hidden}\n.bot-av .ai-ico{width:46px;height:46px;border-radius:50%}\n.fab .ai-ico.fab-ico{width:34px;height:34px;border-radius:50%;background:#fff}\n.tool i .ai-ico.tool-ico{width:30px;height:30px;border-radius:50%}\n.tip{border:1.5px solid var(--line);background:var(--paper);border-radius:999px;padding:7px 14px;font-size:14px;cursor:pointer;text-align:left}\n.tip:hover{border-color:var(--teal2);color:var(--teal2)}\n.subs{display:flex;flex-wrap:wrap;gap:8px;align-items:center;margin:-4px 0 18px;padding:12px 14px;background:var(--paper);border:1px solid var(--line);border-radius:16px}\n.subs-h{font-weight:700;font-size:14px;color:var(--mute);margin-right:4px}\n.subc{border:1.5px solid var(--line);background:var(--bg);border-radius:999px;padding:7px 14px;font-weight:600;font-size:14px;cursor:pointer;min-height:40px}\n.subc small{display:inline-grid;place-items:center;min-width:22px;height:22px;border-radius:999px;background:var(--paper);font-size:12px;margin-left:4px;padding:0 6px}\n.subc:disabled{opacity:.45;cursor:default}\n.subc.on{background:var(--teal2);border-color:var(--teal2);color:#fff}.subc.on small{color:var(--teal2)}\n.tag.sub-physics{background:#e8f0ff;color:#2a4fb0}.tag.sub-chemistry{background:#fff0e0;color:#a5520b}.tag.sub-math{background:#efe9ff;color:#5a36b5}.tag.sub-biology{background:#e2f6ea;color:#17703f}.tag.sub-other{background:var(--tint);color:var(--teal2)}\n.snav-top .pill{padding:7px 13px}\n.snav-bot{position:fixed;left:0;right:0;bottom:0;z-index:15;display:none;background:var(--paper);border-top:1px solid var(--line);box-shadow:0 -6px 20px rgba(10,40,48,.08);padding:4px 4px calc(4px + env(safe-area-inset-bottom))}\n.snav-bot button{flex:1;display:flex;flex-direction:column;align-items:center;gap:1px;background:none;border:0;padding:6px 2px;border-radius:12px;font-size:12px;font-weight:600;color:var(--mute);cursor:pointer;min-height:54px}\n.snav-bot button i{font-style:normal;font-size:20px;line-height:1.2}\n.snav-bot button span{max-width:72px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}\n.snav-bot button.on{color:var(--teal2);background:var(--tint)}\n.smsg{margin:8px 0 4px;padding:10px 14px;border-radius:12px;font-weight:600}\n.sm-great{background:linear-gradient(90deg,#fff4d6,#ffe9b0);color:#7a4b00}.sm-congrats{background:var(--okbg);color:var(--ok)}.sm-good{background:var(--tint);color:var(--teal2)}.sm-try{background:var(--blankbg);color:var(--blank)}.sm-study{background:var(--badbg);color:var(--bad)}\n.confetti{position:fixed;inset:0;pointer-events:none;z-index:40;overflow:hidden}\n.confetti i{position:absolute;top:-20px;width:9px;height:14px;border-radius:2px;animation:fall linear forwards}\n@keyframes fall{to{top:105vh;transform:translateX(40px) rotate(720deg)}}\n.pdf-card{display:flex;flex-direction:column;gap:10px;position:relative}\n.pdf-card h3{font-size:19px;padding-right:56px}\n.pdf-ic{position:absolute;top:18px;right:18px;width:46px;height:56px;border-radius:8px;background:linear-gradient(160deg,#ef5a3c,#c2361f);color:#fff;font:700 12px \"Hind Siliguri\";display:grid;place-items:center;box-shadow:0 6px 14px -6px rgba(194,54,31,.6)}\n.pdf-card .row{margin-top:auto}\n.tag.sub-bangla{background:#fde8f0;color:#a3245a}.tag.sub-english{background:#e6f3ff;color:#1b5f99}.tag.sub-gk{background:#e9f6f1;color:#1b6b55}\n.sect-bcs i,.tag.sect-bcs{background:#fff2d6;color:#8a5a00}\n.tnote{margin-top:6px;padding:8px 12px;border-radius:10px;background:#eef4ff;color:#1f3a6b;font-size:14px;white-space:pre-wrap}\n.notices{margin:18px 0 0;border-left:6px solid var(--sun)}\n.nitem{padding:10px 0;border-bottom:1px dashed var(--line);white-space:pre-wrap}.nitem:last-child{border-bottom:0}\ntr.mine td{background:var(--blankbg)}\n.exp.wait{background:#f4f7fb;border-style:dashed}\n.ctl{display:flex;align-items:flex-start;gap:12px;padding:14px 0;border-bottom:1px solid var(--line)}\n.ctl:last-child{border-bottom:0}\n.ctl input[type=checkbox]{width:22px;height:22px;accent-color:var(--teal2);flex:none;margin-top:3px}\n.ctl b{display:block}.ctl span{color:var(--mute);font-size:14px}\n@media(max-width:760px){.hero{grid-template-columns:1fr;padding:16px 0 64px;gap:20px}.hero svg{max-width:200px}.hero .art{justify-content:flex-start}.score{grid-template-columns:1fr;justify-items:center;text-align:center}.about{grid-template-columns:1fr;justify-items:center;text-align:center}.about .clist{text-align:left;justify-self:stretch}.hero-photo{display:none}}\n@media(max-width:600px){.snav-top{display:none!important}.snav-bot:not(.hide){display:flex}body.has-bot{padding-bottom:70px}body.has-bot .toast{bottom:84px}.sects{grid-template-columns:1fr 1fr}.sect{padding:10px 12px;gap:10px}.sect i{width:38px;height:38px;font-size:20px}.msg{max-width:92%}.chat-log{height:62vh;padding:14px}.hero .art{display:none}.hero:has(.hero-photo) .tcard .photo{display:grid}.tcard{padding:12px 14px;gap:14px}.tcard .photo{width:64px;height:64px;font-size:24px}.tcard .who-n{font-size:19px}.hero p{font-size:16px}.bar .wrap{display:grid;grid-template-columns:minmax(0,1fr) auto;gap:6px 12px}.bar .prog{grid-column:1/-1;grid-row:2}.bar #cnt{display:none}.timer{font-size:18px}.nav{min-height:60px;gap:8px}.pill{padding:6px 12px;min-height:38px;font-size:14px}table{font-size:13px}.stack thead{display:none}.stack tr{display:grid;padding-block:10px;border-bottom:1px solid var(--line)}.stack td{display:flow-root;border:0;padding:3px 0;padding-inline-start:7em;text-align:start}.stack td::before{content:attr(data-l);float:inline-start;width:6.5em;margin-inline-start:-7em;color:var(--mute)}.card{padding:18px}.q{padding:18px 16px}.chip{min-width:0;flex:1}.tab{padding:8px 12px;font-size:14px}}\n@media print{.top,.snav-bot,.foot,.btn,.chips,.askai,#modalRoot,.toast,[role=alert]{display:none!important}body{background:#fff}.lift{margin-top:0}.card,.q{box-shadow:none;break-inside:avoid}.q.hide{display:block!important}}\n@media(prefers-reduced-motion:reduce){*{transition:none!important;animation:none!important}}\n\n/* v3 */\n.quote{display:flex;align-items:center;justify-content:space-between;gap:10px;background:linear-gradient(135deg,#fff8e6,#fff);border:1px solid #f3dfa8;border-radius:16px;padding:12px 16px;margin:0 0 14px;font-weight:600;color:#6b4a00}\n.tools{display:grid;grid-template-columns:repeat(auto-fit,minmax(150px,1fr));gap:12px;margin-bottom:18px}\n.tool{display:flex;flex-direction:column;align-items:flex-start;gap:2px;text-align:left;padding:14px 16px;border-radius:16px;border:1.5px solid var(--line);background:var(--paper);cursor:pointer;box-shadow:var(--shadow);transition:transform .12s,border-color .12s}\n.tool:hover{transform:translateY(-2px);border-color:var(--teal2)}\n.tool i{font-style:normal;font-size:26px;width:46px;height:46px;border-radius:14px;display:grid;place-items:center;background:var(--tint);margin-bottom:6px}\n.tool b{font-size:16px}.tool small{color:var(--mute);font-size:13px}\n.tool-course i{background:#e3eeff}.tool-english i{background:#fdebe7}.tool-study i{background:#e2f6ea}.tool-chat i{background:#f1ecfb}.tool-guardian i{background:#fff2d6}\n.fab{position:fixed;right:18px;bottom:22px;z-index:16;width:62px;height:62px;border-radius:50%;border:0;background:linear-gradient(135deg,var(--teal2),var(--deep));color:#fff;font-size:26px;box-shadow:0 10px 26px -6px rgba(10,40,48,.5);cursor:pointer;display:grid;place-items:center;line-height:1;animation:fabIn .3s}\n.fab span{font-size:11px;font-weight:700;margin-top:-2px}#fab span{font-size:9.5px;letter-spacing:-.2px}\nbody.has-bot .fab{bottom:calc(84px + env(safe-area-inset-bottom))}\n@keyframes fabIn{from{transform:scale(.4);opacity:0}}\n.posc{display:flex;gap:16px;align-items:center;margin-bottom:18px;background:linear-gradient(135deg,#fff8e6,#fff);border-color:#f3dfa8}\n.posn{font-family:Fraunces,serif;font-size:40px;font-weight:700;color:var(--sun);min-width:76px;text-align:center}\n.prog svg{width:100%;height:auto;display:block;margin-top:8px}\n.focusbox{margin-top:16px;padding:14px;border-radius:14px;background:#fff8e6;border:1px dashed #e9c66b}\n.citem{display:flex;gap:14px;align-items:flex-start;margin-bottom:12px;transition:transform .15s,box-shadow .15s;border-left:5px solid var(--line)}\n.citem.ct-class{border-left-color:#3d7be0}.citem.ct-live{border-left-color:var(--stamp)}.citem.ct-exam{border-left-color:var(--sun)}.citem.ct-note{border-left-color:#7c5cd6}.citem.ct-pdf{border-left-color:var(--teal2)}\n.citem.done{background:linear-gradient(135deg,var(--okbg),#fff)}\n.citem.next{box-shadow:0 0 0 3px color-mix(in srgb,var(--sun) 40%,transparent),var(--shadow)}\n.citem.pulse{animation:pulse 1s 2}\n@keyframes pulse{50%{transform:scale(1.02)}}\n.cnum{flex:none;width:40px;height:40px;border-radius:50%;display:grid;place-items:center;background:var(--tint);font-weight:700;color:var(--teal2)}\n.citem.done .cnum{background:var(--ok);color:#fff}\n.cbody{flex:1}.cnote{margin-top:10px;padding:12px 14px;border-radius:12px;background:#f5f2fd;white-space:normal}\n.chead{display:flex;gap:18px;align-items:center}\n.chead .ring{width:96px;height:96px;flex:none}\n.course-card.locked{background:linear-gradient(180deg,#fff,#fbf7ee)}\n.code{font-family:ui-monospace,monospace;letter-spacing:2px;background:var(--tint);padding:2px 10px;border-radius:8px}\n.vid{position:relative;padding-top:56.25%;border-radius:14px;overflow:hidden;background:#000;margin-bottom:12px}\n.vid iframe{position:absolute;inset:0;width:100%;height:100%;border:0}\n.streak{display:flex;gap:16px;align-items:center;flex-wrap:wrap}\n.fire{font-size:34px;display:flex;flex-direction:column;align-items:center;line-height:1}.fire b{font-family:Fraunces,serif;font-size:26px;color:var(--stamp)}\n.routine table{font-size:14px}.routine th,.routine td{text-align:center;padding:8px 6px}\n.routine td span{display:inline-block;padding:4px 8px;border-radius:8px;background:var(--tint);font-weight:600;font-size:13px}\n.routine td.rest{color:var(--ok);font-weight:600}.routine th.today{background:var(--sun);color:#fff;border-radius:8px}\n.pomo{text-align:center}.pomo .clock{font-family:Fraunces,serif;font-size:clamp(56px,14vw,96px);font-weight:700;color:var(--teal2);line-height:1.1;margin:14px 0 4px}\n.sw-card{border:2px solid #cdeccb;background:linear-gradient(180deg,#f3fbf2,#ffffff)}\n.btn.big{font-size:17px;padding:13px 26px;border-radius:12px}\n.sw-float{position:fixed;left:50%;transform:translateX(-50%);bottom:76px;z-index:60;background:#17633a;color:#fff;font-weight:700;font-size:14px;padding:9px 16px;border-radius:999px;box-shadow:0 4px 14px rgba(0,0,0,.25);cursor:pointer;display:flex;align-items:center;gap:6px}\n.sw-dot{width:9px;height:9px;border-radius:50%;background:#7ff0a6;box-shadow:0 0 0 0 rgba(127,240,166,.7);animation:swpulse 1.3s infinite}\n.exam-entry{display:flex;align-items:center;gap:14px;width:100%;text-align:left;cursor:pointer;background:linear-gradient(135deg,#0f7f93,#0a505e);color:#fff;border:0;padding:16px 18px;border-radius:16px}\n.exam-entry .ee-ic{font-size:30px;line-height:1}\n.exam-entry .ee-tx{display:flex;flex-direction:column;flex:1;min-width:0}\n.exam-entry .ee-tx b{font-size:18px;color:#fff}\n.exam-entry .ee-tx .small{color:rgba(255,255,255,.88)}\n.exam-entry .ee-go{font-weight:700;background:rgba(255,255,255,.2);padding:8px 14px;border-radius:999px;white-space:nowrap;font-size:14px}\n.exam-entry:active{transform:scale(.99)}\n@keyframes swpulse{0%{box-shadow:0 0 0 0 rgba(127,240,166,.6)}70%{box-shadow:0 0 0 7px rgba(127,240,166,0)}100%{box-shadow:0 0 0 0 rgba(127,240,166,0)}}\n.wotd h2{font-size:30px}\n.gram summary{cursor:pointer;font-size:18px}.gbody{margin-top:10px;line-height:1.9}\n.gram{margin-bottom:12px}\n.lines{padding-left:22px;margin:14px 0}.lines li{padding:10px 12px;border-radius:12px;margin-bottom:8px;background:#fff;border:1px solid #e7eef0;transition:background .2s}\n.lines li.on{background:#fff8ea;border-color:#f0d692}.lines li.on .en{background:#fff4dc;border-left-color:var(--sun)}\n/* English line — clear blue-teal accent, same friendly style as the grammar reader */\n.lines .en{display:block;font-weight:700;font-size:17px;color:#0a566a;background:linear-gradient(90deg,#e8f6f9,#f3fbfc);border-left:4px solid #0f6e80;border-radius:0 10px 10px 0;padding:6px 11px}\n/* Bangla meaning — soft, friendly green */\n.lines .bn{color:#2f6b4c;background:#edf8f0;border-left:3px solid #8fce9f;padding:5px 11px;margin-top:5px;border-radius:8px;font-weight:500}\n.say{border:0;background:none;cursor:pointer;font-size:16px;padding:0 4px}\n.flash{text-align:center;min-height:200px;display:flex;flex-direction:column;justify-content:center;cursor:pointer;background:linear-gradient(135deg,#e6f4f6,#fff)}\n.flash.flip{background:linear-gradient(135deg,#fff8e6,#fff)}\n.quizc .opt{margin-top:8px}\n@media(max-width:600px){.chead{flex-direction:column;text-align:center}.posc{flex-direction:column;text-align:center}.fab{width:54px;height:54px;font-size:22px;right:12px}}\n@media print{.fab,.tools,.quote{display:none!important}}\n\n/* v4 */\n.chat-mode{display:flex;gap:8px;flex-wrap:wrap;padding:12px 16px 0;background:#f7fafb}\n.caret{animation:blink 1s infinite;color:var(--teal2)}\n.msg .mh,.aitext .mh{display:block;font-size:17px;color:var(--teal);margin:4px 0 2px}\n.msg .mn,.aitext .mn{color:var(--teal2)}\n.eng-top{display:grid;grid-template-columns:minmax(0,1.2fr) minmax(0,1fr);gap:14px}\n.engprog{display:flex;gap:14px;align-items:center}.engprog .ring{width:84px;height:84px;flex:none}\n.etabs{margin-top:16px}\n.nextup{display:flex;justify-content:space-between;align-items:center;gap:12px;margin-bottom:16px;background:linear-gradient(135deg,#e6f4f6,#fff);border-color:#bfe0e6}\n.lvl{margin-bottom:16px}\n.tsteps{display:grid;grid-template-columns:repeat(auto-fill,minmax(220px,1fr));gap:8px}\n.tstep{display:flex;gap:10px;align-items:center;text-align:left;padding:10px 12px;border-radius:14px;border:1.5px solid var(--line);background:var(--paper);cursor:pointer;transition:transform .12s}\n.tstep:hover{transform:translateY(-2px);border-color:var(--teal2)}\n.tstep i{font-style:normal;flex:none;width:32px;height:32px;border-radius:50%;display:grid;place-items:center;background:var(--tint);font-weight:700;color:var(--teal2)}\n.tstep b{display:block;font-size:14px;line-height:1.25}.tstep small{color:var(--mute);font-size:12px}\n.tstep.ok{background:linear-gradient(135deg,var(--okbg),#fff);border-color:#bfe3cf}.tstep.ok i{background:var(--ok);color:#fff}\n.tstep.tried i{background:#fff4dc;color:var(--blank)}\n.tstep.cur{box-shadow:0 0 0 3px color-mix(in srgb,var(--sun) 45%,transparent)}\n.gcard{display:flex;flex-direction:column;gap:2px;text-align:left;cursor:pointer;padding:14px 16px;border:1.5px solid var(--line)}\n.gcard:hover{border-color:var(--teal2)}.gcard.ok{border-color:#bfe3cf;background:linear-gradient(135deg,var(--okbg),#fff)}\n.topic .gl{margin:6px 0;line-height:1.85}\n.lines .pr{color:#8a5a00;font-size:14px;margin-top:2px}\n.lines li.mast{background:var(--okbg)}\n.quizc.done{text-align:center}\n.wres .ring b small{font-size:12px}\n.talk{height:min(50vh,420px);margin-top:12px;border:1px solid var(--line);border-radius:14px}\n.badges{display:grid;grid-template-columns:repeat(auto-fill,minmax(110px,1fr));gap:10px}\n.badge{display:flex;flex-direction:column;align-items:center;gap:4px;padding:12px 8px;border-radius:14px;border:1.5px dashed var(--line);text-align:center;opacity:.45;filter:grayscale(1)}\n.badge i{font-style:normal;font-size:28px}.badge span{font-size:12px;font-weight:600}\n.badge.ok{opacity:1;filter:none;border-style:solid;border-color:#f3dfa8;background:linear-gradient(135deg,#fff8e6,#fff)}\n.rcell{display:inline-block;border:0;border-radius:10px;padding:6px 10px;font-weight:600;font-size:13px;cursor:pointer;white-space:nowrap;background:var(--tint);color:var(--teal2)}\n.rcell.rest{background:#eef7ee;color:var(--ok)}.rcell.rev{background:#fff4dc;color:#8a5a00}.rcell.test{background:#fdebe7;color:var(--bad)}\n.rcell.big{font-size:15px;padding:10px 14px}.rcell.sel{outline:3px solid var(--teal2)}\n.rtable td{padding:6px 4px}.rtime{font-size:12px;font-weight:700;white-space:nowrap;color:var(--mute)}\n.rdays{display:none}.rday{border:1px solid var(--line);border-radius:14px;padding:10px 12px;margin-top:10px}.rday.today{border-color:var(--sun);background:#fffaf0}\n.rrow{display:flex;justify-content:space-between;align-items:center;width:100%;border:0;background:none;padding:6px 0;border-bottom:1px dashed var(--line);cursor:pointer;gap:8px}\n.rrow:last-child{border-bottom:0}\n.rlegend{display:flex;gap:6px;flex-wrap:wrap;margin-top:12px}\n.rchk .rcell{margin-bottom:2px}\n.nextup{display:flex;align-items:center;gap:8px;flex-wrap:wrap;margin:10px 0 4px;padding:11px 14px;border-radius:12px;background:var(--tint);color:var(--teal2);font-weight:600;font-size:15px}\n.nextup.live{background:var(--okbg);color:var(--ok)}.nextup.done{background:#eef4ff;color:#1f3a6b}.nextup.rest{background:#eef7ee;color:var(--ok)}\n.rchk.now{background:var(--okbg);border-radius:12px;padding-left:10px}.rchk.next{background:#fffaf0;border-radius:12px;padding-left:10px}\n.rnow{color:var(--ok);font-size:12px;font-weight:700;margin-left:6px}.rnext{color:var(--blank);font-size:12px;font-weight:700;margin-left:6px}\n.rday .rrow.now .rcell{outline:2px solid var(--ok)}.rday .rrow.next .rcell{outline:2px solid var(--sun)}\ntd.rnow-cell .rcell{outline:3px solid var(--ok)}\n@media(max-width:700px){.eng-top{grid-template-columns:1fr}.rtable{display:none}.rdays{display:block}.nextup{flex-direction:column;align-items:flex-start}}\n@media print{.rtable{display:block!important}.rdays{display:none!important}.today-card,.tabs,.streak,#sPane>.card:first-child{display:none!important}}\n.mscard{display:flex;justify-content:space-between;align-items:center;gap:12px;flex-wrap:wrap}.ms-wrap{max-height:55vh;overflow:auto;border-radius:12px}\n.wok{background:var(--okbg,#e3f6ea);color:var(--ok);border-radius:5px;padding:1px 4px}.wbad{background:var(--badbg,#fde8e8);color:var(--bad);border-radius:5px;padding:1px 4px;text-decoration:underline wavy}.wdiff{margin:8px 0;line-height:2;font-size:16px}.daily-hero{display:flex;justify-content:space-between;align-items:center;gap:14px;flex-wrap:wrap;background:linear-gradient(135deg,#fff8ec,#eaf6f6)}.wk{display:grid;grid-template-columns:repeat(7,1fr);gap:6px;margin-top:12px}.wkd{background:var(--paper);border:1px solid var(--line);border-radius:12px;text-align:center;padding:6px 0}.wkd b{display:block;height:20px;color:#fff}.wkd span{font-size:12px;color:var(--mute)}.wkd.on{background:var(--ok);border-color:var(--ok)}.wkd.on span{color:#fff}.wkd.td{outline:2px solid var(--warm)}.lvres{display:flex;gap:14px;align-items:center;margin-bottom:14px;background:linear-gradient(135deg,#eaf6f6,#fff)}.wlist{max-height:60vh;overflow:auto}.wrow{display:flex;gap:10px;align-items:center;padding:7px 4px;border-bottom:1px solid var(--line);flex-wrap:wrap}.wrow b{min-width:110px}\n.mchip{display:inline-flex;gap:4px;align-items:center;padding:7px 12px;border-radius:999px;border:1px solid var(--line);background:var(--paper);color:var(--ink);font-size:13.5px;cursor:pointer;margin:2px}.mchip:hover{border-color:var(--teal2)}.skel{height:14px;border-radius:7px;background:linear-gradient(90deg,#e8f0f1,#f6fafa,#e8f0f1);background-size:200% 100%;animation:sk 1.2s infinite;margin:10px 0}@keyframes sk{to{background-position:-200% 0}}.bkc.on{background:var(--teal2);color:#fff;border-color:var(--teal2)}.memo h2{margin:0 0 10px}.rhyme{background:linear-gradient(135deg,#fff8ec,#f3fbfb);margin-bottom:12px}.rh-lines{margin-top:8px}.rh{padding:8px 0;border-bottom:1px dashed var(--line)}.rh:last-child{border:0}.rh b{display:block;font-size:19px;line-height:1.6;color:var(--deep)}.rh span{display:block;font-size:13px;color:var(--mute);margin-top:2px}.mcode{display:flex;gap:12px;align-items:baseline;padding:8px 0;border-bottom:1px solid var(--line);flex-wrap:wrap}.mcode b{font-size:20px;color:var(--warm);letter-spacing:1px}.memo .card{margin-bottom:12px}\n.gate{text-align:center;max-width:560px;margin:auto;padding:30px 22px}.gate-ic{font-size:56px;margin-bottom:6px}.gate h2{margin:0 0 8px}.gate p{margin:0 0 12px;line-height:1.7}.apcard{border:1.5px solid var(--warm)}\n/* v7 polish: tidy tabs + compact stats on phones */\n@media(max-width:700px){\n.tabs{flex-wrap:nowrap;overflow-x:auto;-webkit-overflow-scrolling:touch;scroll-snap-type:x proximity;scrollbar-width:none;padding:5px;gap:4px;border-radius:14px;position:relative}\n.tabs::-webkit-scrollbar{display:none}\n.tab{flex:0 0 auto;white-space:nowrap;scroll-snap-align:start;padding:9px 13px;min-height:40px;font-size:14px}\n.stats{grid-template-columns:repeat(3,1fr);gap:8px}\n.stat{padding:10px 10px;border-radius:12px}\n.stat b{font-size:22px}\n.stat span{font-size:11.5px;line-height:1.3;display:block}\n.tools{gap:10px}\n}\n.tab.on{box-shadow:0 2px 8px rgba(14,77,87,.18)}\n.sec h2,.sec-h{letter-spacing:.2px}\n.quote .btn{white-space:nowrap;flex:0 0 auto}.quote .qtxt{transition:opacity .25s;line-height:1.6}.quote .qtxt.qfade{opacity:0}.quote .qwho{display:inline-block;font-weight:500;color:#9a7417;font-size:12.5px;white-space:nowrap}\n.mypdf{margin-bottom:18px;border:1.5px dashed var(--teal2);background:linear-gradient(135deg,#f3fbfb,#fff)}.impq{border:1px solid var(--line);border-radius:12px;padding:10px 12px;margin:8px 0;background:var(--paper)}.impq .exp{white-space:pre-line!important}.impq .exp b:not(.mh){display:inline}.impq summary{cursor:pointer;line-height:1.6}.impq[open] summary{margin-bottom:8px}\n\n/* v7 student home */\n.today{background:linear-gradient(135deg,#0e4d57,#13707d 60%,#1b8a8f);color:#fff;border-radius:20px;padding:18px 18px 14px;margin-bottom:14px;box-shadow:0 10px 30px rgba(14,77,87,.25);animation:rise .35s ease both}\n.today-h{display:flex;justify-content:space-between;align-items:center;gap:10px;flex-wrap:wrap}.today-h h2{margin:2px 0 0;font-size:21px;color:#fff}.today-h .small{opacity:.85}\n.today-ai{background:#fff!important;color:#0e4d57!important;border:0!important;font-weight:700}\n.today-g{display:grid;grid-template-columns:repeat(4,1fr);gap:8px;margin-top:14px}\n.tchip{background:rgba(255,255,255,.12);border:1px solid rgba(255,255,255,.18);color:#fff;border-radius:14px;padding:10px 8px;text-align:left;cursor:pointer;display:flex;flex-direction:column;gap:2px;min-height:74px;transition:transform .15s,background .15s}\n.tchip:hover{transform:translateY(-2px);background:rgba(255,255,255,.2)}.tchip i{font-style:normal;font-size:18px}.tchip b{font-size:14.5px;line-height:1.25}.tchip span{font-size:11.5px;opacity:.85}\n@media(max-width:600px){.today-g{grid-template-columns:repeat(2,1fr)}.today-h h2{font-size:18px}}\n.tools .tool{animation:rise .35s ease both}.tools .tool:nth-child(2){animation-delay:.03s}.tools .tool:nth-child(3){animation-delay:.06s}.tools .tool:nth-child(4){animation-delay:.09s}.tools .tool:nth-child(5){animation-delay:.12s}.tools .tool:nth-child(6){animation-delay:.15s}.tools .tool:nth-child(7){animation-delay:.18s}.tools .tool:nth-child(8){animation-delay:.21s}\n.tools .tool{transition:transform .15s,box-shadow .15s}.tools .tool:hover{transform:translateY(-3px)}\n@keyframes rise{from{opacity:0;transform:translateY(8px)}to{opacity:1;transform:none}}\n.chap{margin:6px 0 16px}.chap-h{display:flex;align-items:center;gap:8px;margin:8px 2px 10px}.chap-h b{font-size:16px}.chap-h span{background:var(--tint);color:var(--teal2);border-radius:999px;padding:1px 9px;font-size:12px;font-weight:700}\n.chap-h::after{content:\"\";flex:1;height:1px;background:var(--line)}\n@media (prefers-reduced-motion: reduce){.today,.tools .tool{animation:none}}\n.toplist{display:grid;grid-template-columns:repeat(auto-fill,minmax(220px,1fr));gap:8px}.topi{display:flex;flex-direction:column;gap:2px;padding:10px 12px;border-radius:12px;background:var(--tint);border-left:4px solid var(--teal)}\n.secgrp{margin:6px 0 22px;padding:14px;border-radius:18px;background:rgba(15,118,110,.04);border:1px solid rgba(15,118,110,.12)}.secgrp-h{display:flex;align-items:center;gap:10px;margin-bottom:10px}.secgrp-h i{font-style:normal;font-size:22px}.secgrp-h b{font-size:18px}.secgrp-h span{margin-left:auto;font-size:12px;opacity:.7}\n.prhero{background:linear-gradient(135deg,rgba(15,118,110,.08),rgba(245,158,11,.08));margin-bottom:16px}.prbars{display:grid;gap:6px;margin-top:12px}.prbar{display:grid;grid-template-columns:110px 1fr 46px;align-items:center;gap:8px;font-size:13px}.prbar div{height:9px;border-radius:9px;background:rgba(0,0,0,.08);overflow:hidden}.prbar i{display:block;height:100%;border-radius:9px}.prbar b{text-align:right}\n.mixcard{display:flex;justify-content:space-between;align-items:center;gap:12px;flex-wrap:wrap;margin-bottom:16px;border-left:5px solid var(--sun)}.prcard h3{margin:8px 0 4px}\n@media(max-width:600px){#snavBot button span{font-size:10px}.prbar{grid-template-columns:84px 1fr 40px}}\n.chips-ch:empty{display:none}.chap.whole .chap-h{background:rgba(245,158,11,.12)}.tag.chtag{background:rgba(15,118,110,.1);color:var(--teal)}.tag.chtag.whole{background:rgba(245,158,11,.15);color:#92400e}\n.resx{display:inline-block;margin-top:4px;font-size:13px;color:var(--ink)}.bld{align-items:flex-end}\n.qbtools{margin-bottom:16px}.qbf{display:flex;flex-wrap:wrap;gap:8px;align-items:center}.qbf input[type=search]{flex:1;min-width:180px;margin:0}.qbf select{width:auto;margin:0}\n.qbq{margin-bottom:12px}.qbq .txt{margin:10px 0;font-weight:600}.qbn{color:var(--teal)}.qbmk{margin-left:auto;border:0;background:none;font-size:18px;opacity:.3;cursor:pointer}.qbmk.on{opacity:1}\n.qbo{display:grid;grid-template-columns:repeat(auto-fit,minmax(200px,1fr));gap:8px}.qbopt{display:flex;gap:8px;align-items:center;text-align:left;padding:10px 12px;border-radius:12px;border:1px solid var(--line);background:var(--paper,#fff);cursor:pointer;font:inherit;color:inherit}\n.qbopt i{font-style:normal;width:24px;height:24px;border-radius:50%;display:grid;place-items:center;background:var(--tint);flex:none;font-size:13px}.qbopt.ok{border-color:var(--ok);background:var(--okbg)}.qbopt.bad{border-color:var(--bad);background:var(--badbg)}\n.linkbtn{border:0;background:none;color:var(--teal);cursor:pointer;padding:8px 0;font:inherit}.qbq .exp{margin-top:10px}\n.qbsubs{display:grid;grid-template-columns:repeat(auto-fill,minmax(160px,1fr));gap:10px;margin-bottom:16px}.qbsub{display:flex;flex-direction:column;gap:4px;align-items:flex-start;padding:14px;border-radius:16px;border:1px solid var(--line);background:var(--paper,#fff);cursor:pointer;font:inherit;color:inherit;text-align:left}.qbsub i{font-style:normal;font-size:24px}.qbsub small{opacity:.7}.qbsub:disabled{opacity:.45;cursor:default}.qbsub:not(:disabled):hover{border-color:var(--teal)}\n.cxcard{margin-bottom:16px;border-top:4px solid var(--teal)}.cxrow{display:flex;justify-content:space-between;align-items:center;gap:10px;padding:10px 0;border-bottom:1px dashed var(--line)}.cxrow:last-child{border-bottom:0}.cxrow>div{display:flex;flex-direction:column}\n.prtabs{display:flex;gap:8px;margin-bottom:16px;flex-wrap:wrap}.prtab{flex:1;min-width:150px;padding:12px 14px;border-radius:14px;border:1px solid var(--line);background:var(--paper,#fff);font:inherit;font-weight:700;cursor:pointer;color:inherit}.prtab.on{background:linear-gradient(135deg,var(--teal2),var(--deep));color:#fff;border-color:transparent}\n.bkcard h3{margin:8px 0 4px}\n.autox{display:flex;justify-content:space-between;align-items:center;gap:10px;flex-wrap:wrap;margin-top:12px;padding:10px 12px;border-radius:12px;background:var(--tint)}\n.gb-head{display:flex;gap:14px;align-items:center;flex-wrap:wrap}.gb-head .ring{width:74px;height:74px;position:relative;flex:none}\n.gb-list{display:grid;grid-template-columns:repeat(auto-fill,minmax(260px,1fr));gap:10px}\n.gb-search{width:100%;margin:14px 0 8px}\n.gb-viewbar{display:flex;align-items:center;gap:8px;flex-wrap:wrap;margin:0 0 14px}\n.gb-vt{border:1px solid var(--line);background:var(--paper);color:var(--mute);border-radius:999px;padding:6px 14px;font-size:13px;font-weight:700;cursor:pointer}\n.gb-vt.on{background:var(--teal2);border-color:var(--teal2);color:#fff}\n.rate-sel{display:inline-flex;align-items:center;gap:6px;color:var(--mute);white-space:nowrap}\n.rate-sel select{width:auto;min-height:36px;padding:4px 8px;border-radius:9px}\n.gb-group{border:1px solid var(--line);border-radius:16px;background:var(--paper);margin-bottom:12px;overflow:hidden;box-shadow:var(--shadow)}\n.gb-group>summary{list-style:none;cursor:pointer;display:flex;align-items:center;gap:10px;padding:14px 16px;font-size:16px;background:linear-gradient(135deg,var(--tint),#fff);user-select:none}\n.gb-group>summary::-webkit-details-marker{display:none}\n.gb-group>summary::after{content:'â–¾';margin-left:auto;color:var(--mute);transition:transform .2s}\n.gb-group:not([open])>summary::after{transform:rotate(-90deg)}\n.gb-group>summary .gb-gi{font-size:20px;flex:none}\n.gb-group>summary b{flex:1;min-width:0}\n.gb-group>summary .gb-gc{flex:none;font-size:13px;font-weight:700;color:var(--teal2);background:#fff;border:1px solid var(--line);border-radius:999px;padding:2px 10px}\n.gb-group .gb-list{padding:12px 14px}\n.gb-book{border:1.5px solid var(--teal2);border-radius:18px;background:linear-gradient(135deg,#eef6f7,#fff);margin-bottom:16px;overflow:hidden;box-shadow:var(--shadow)}\n.gb-book>summary{list-style:none;cursor:pointer;display:flex;align-items:center;gap:10px;padding:15px 18px;font-size:17px;font-weight:700;background:linear-gradient(135deg,var(--teal2),var(--deep));color:#fff;user-select:none}\n.gb-book>summary::-webkit-details-marker{display:none}\n.gb-book>summary::after{content:'â–¾';margin-left:auto;transition:transform .2s}\n.gb-book:not([open])>summary::after{transform:rotate(-90deg)}\n.gb-book>summary .gb-bi{font-size:22px;flex:none}\n.gb-book>summary b{flex:none}\n.gb-book>summary .gb-gc{flex:1;text-align:right;font-size:13px;font-weight:600;color:#d3e6ea}\n.gb-book-in{padding:14px 14px 4px}\n@media(max-width:600px){.gb-list{grid-template-columns:1fr;gap:8px}.gb-group>summary{padding:12px 14px;font-size:15px}.gb-group .gb-list{padding:10px 10px}.gcard{padding:12px 12px}.gb-book>summary{padding:12px 14px;font-size:15px;flex-wrap:wrap}.gb-book>summary .gb-gc{flex-basis:100%;text-align:left;margin-top:2px}.gb-book-in{padding:10px 8px 2px}}\n.gb-t{flex-direction:row!important;gap:10px;align-items:flex-start}.gb-n{flex:none;width:32px;height:32px;border-radius:50%;background:var(--tint);color:var(--teal2);display:flex;align-items:center;justify-content:center;font-weight:700}\n.gb-nav{justify-content:space-between;gap:8px;flex-wrap:wrap}.gb-nav select{width:auto;min-width:130px;flex:1;max-width:220px}\n.gb-body{font-size:var(--gbfs,18px);line-height:1.95;overflow-wrap:anywhere;padding:20px 18px;max-width:680px;margin:12px auto 0;-webkit-font-smoothing:antialiased;text-rendering:optimizeLegibility}\n.gb-body .gb-x,.gb-body .gb-qt,.gb-body .gb-opt,.gb-body .gb-line,.gb-body .gb-bn,.gb-body .gb-wl,.gb-body .gk-h{font-family:Georgia,\"Noto Serif Bengali\",\"Hind Siliguri\",\"Times New Roman\",serif;letter-spacing:.1px;word-spacing:.4px}\n.gb-fs{display:inline-flex;align-items:center;gap:4px}\n.gb-fs button{width:34px;height:34px;border-radius:9px;border:1.5px solid var(--line);background:var(--paper);font-weight:700;cursor:pointer;font-size:15px}\n.gb-opts{margin:8px 0 2px}\n.gb-opt{display:flex;align-items:flex-start;gap:8px;padding:7px 12px;margin:5px 0;border:1px solid var(--line);border-radius:10px;background:#fff;font-size:16px}\n.gb-opt .gb-ol{flex:none;font-weight:700;color:var(--mute);min-width:20px}\n.gb-opt .gb-ot{flex:1;min-width:0}\n.gb-opt .gb-tick{flex:none;color:var(--ok);font-weight:700}\n.gb-opt.right{background:var(--okbg);border-color:var(--ok);color:#0b5c37;font-weight:600}\n.gb-opt.right .gb-ol{color:var(--ok)}\n.gb-line{margin:3px 0}\n.gb-pno{display:inline-block;margin-bottom:14px;background:linear-gradient(135deg,#0f7f93,#0a505e);color:#fff;font-weight:700;padding:5px 14px;border-radius:999px;font-size:13px;box-shadow:0 2px 6px rgba(15,110,128,.28)}\n.gb-vtag{display:inline-block;margin:0 0 12px 8px;background:#e7f6ea;color:#17633a;border:1px solid #bfe4c8;font-weight:700;padding:4px 11px;border-radius:999px;font-size:12px;vertical-align:middle}\n/* soft warm \"paper\" background — low glare, easy on the eyes (like a real book page) */\n.gb-body{background:#faf6ee;color:#34393d;line-height:2}\n/* RULE / definition — calm paper text, soft left accent (not a loud box) */\n.gb-x{padding:7px 14px;margin:6px 0;border-radius:8px;color:#363c40;background:#fffdf8;border-left:3px solid #ddd0b4}\n.gb-x:nth-of-type(even){background:#fbf8f0}\n/* NOTE / \"à¦®à¦¨à§‡ à¦°à¦¾à¦–à§à¦¨\" — soft yellow highlight so tips stand out gently */\n.gb-x.note{background:#fdf6cf;border-left:4px solid #dcb43c;color:#5a4a12;font-weight:600}\n.gb-x.note::before{content:\"ðŸ’¡ \"}\n/* EXAMPLE (English line) — soft, muted BLUE so it reads as an example, not harsh */\n.gb-x.en,.gb-x:has(.gb-bn){font-weight:600;color:#2a5590;background:#eef3fb;border-left:4px solid #6f97d4;border-radius:0 10px 10px 0;padding:8px 14px;margin:10px 0 3px}\n.gk-h{font-weight:700}\n/* MEANING (Bangla) — soft, muted GREEN, calm and distinct */\n.gb-bn{font-weight:500;color:#3a6f4c;background:#eef6ef;border-left:4px solid #88bd99;padding:6px 14px;margin:5px 0 2px;border-radius:0 9px 9px 0;font-size:.96em}\n.gb-bn.wait{color:var(--mute);background:none;border:0;border-left:3px solid var(--line)}\n.nobn .gb-bn{display:none}\n/* MCQ / practice — soft lavender so questions sit apart calmly */\n.gb-q{margin:18px 0;padding:14px 17px;border-radius:12px;background:#f4f1fa;border-left:4px solid #9f85cf}\n.gb-qt{font-weight:700;font-size:16.5px;line-height:1.65;margin-bottom:6px;color:#4e3a86}\n.gb-ans{margin-top:8px;color:#2e7d50;font-size:15px;font-weight:700;background:#eaf6ee;padding:6px 10px;border-radius:8px;display:inline-block}\n.gb-body .say{padding:0 4px;font-size:14px}\n/* WORD / vocabulary lists — soft amber card, gentle stripes */\n.gb-wl{margin:10px 0;padding:4px 14px;background:#fdf6e4;border-left:4px solid #dcb158;border-radius:0 11px 11px 0}\n.gb-wl .gb-wi{padding:7px 6px;border-bottom:1px solid #efe1c2;color:#5c4b20}\n.gb-wl .gb-wi:nth-child(even){background:#fbeecb}\n.gb-wl .gb-wi:last-child{border-bottom:0}\n/* HEADING — calm maroon section bar, like a printed textbook head */\n.gk-h{font-weight:700;font-size:19px;color:#974054;margin-top:16px;padding:7px 14px;border-radius:9px;background:#faeef0;border-left:4px solid #c06b7e;border-bottom:0}\n.gk-q{font-weight:800;color:#8a4b00}.gk-o{padding-left:14px}.gk-a{color:var(--ok);font-weight:700}\n</style>\n</head>\n<body>\n<header class=\"top\">\n<div class=\"wrap\">\n<nav class=\"nav\">\n<a class=\"brand\" href=\"#\" id=\"home\">\n<svg width=\"34\" height=\"34\" viewBox=\"0 0 34 34\" aria-hidden=\"true\"><rect x=\"4\" y=\"2\" width=\"26\" height=\"30\" rx=\"4\" fill=\"#fff\"/><circle cx=\"11\" cy=\"11\" r=\"3\" fill=\"#e0482d\"/><circle cx=\"11\" cy=\"19\" r=\"3\" fill=\"none\" stroke=\"#0d4a57\" stroke-width=\"1.6\"/><path d=\"M17 11h8M17 19h8M10 26h15\" stroke=\"#0d4a57\" stroke-width=\"2\" stroke-linecap=\"round\"/></svg>\n<span id=\"brandName\">Online Exam</span>\n</a>\n<span class=\"sp\"></span>\n<span id=\"modeSwitch\" class=\"row hide\"><button class=\"pill\" data-mode=\"student\">Student</button><button class=\"pill\" data-mode=\"teacher\">Teacher</button></span>\n<span id=\"snavTop\" class=\"row snav-top hide\" style=\"gap:8px\"></span><button class=\"pill hide\" id=\"logout\">Log out</button>\n</nav>\n<div id=\"heroBox\"></div>\n</div>\n</header>\n<main id=\"app\" class=\"wrap band\"></main>\n<footer class=\"foot\" id=\"foot\">Online Exam</footer>\n<nav id=\"snavBot\" class=\"snav-bot hide\" aria-label=\"Menu\"></nav>\n<div id=\"modalRoot\"></div>\n\n<script>\n{\nconst PAGE_RAW = '<?= page ?>';\nconst LETTERS = ['A','B','C','D','E','F'];\nconst app = document.getElementById('app');\nconst heroBox = document.getElementById('heroBox');\nconst modalRoot = document.getElementById('modalRoot');\nconst esc = s => String(s == null ? '' : s).replace(/[&<>\"']/g, c => ({'&':'&','<':'<','>':'>','\"':'"',\"'\":'&#39;'}[c]));\nconst num = n => String(Math.round(Number(n) * 100) / 100);\nconst store = {\nget(k, d) { try { const v = localStorage.getItem('oe_' + k); return v == null ? d : JSON.parse(v); } catch (e) { return d; } },\nset(k, v) { try { localStorage.setItem('oe_' + k, JSON.stringify(v)); } catch (e) {} },\ndel(k) { try { localStorage.removeItem('oe_' + k); } catch (e) {} }\n};\nconst mem = {};\nconst ss = {\nget(k) { try { return sessionStorage.getItem('oe_' + k); } catch (e) { return mem[k] || null; } },\nset(k, v) { try { sessionStorage.setItem('oe_' + k, v); } catch (e) { mem[k] = v; } },\ndel(k) { try { sessionStorage.removeItem('oe_' + k); } catch (e) { delete mem[k]; } }\n};\n/* ---------- math & chemistry formulas: KaTeX when it loads, plain Unicode otherwise ---------- */\nconst SUB = { '0': 'â‚€', '1': 'â‚', '2': 'â‚‚', '3': 'â‚ƒ', '4': 'â‚„', '5': 'â‚…', '6': 'â‚†', '7': 'â‚‡', '8': 'â‚ˆ', '9': 'â‚‰', '+': 'â‚Š', '-': 'â‚‹', '=': 'â‚Œ', '(': 'â‚', ')': 'â‚Ž', 'a': 'â‚', 'e': 'â‚‘', 'o': 'â‚’', 'x': 'â‚“', 'n': 'â‚™', 'm': 'â‚˜', 'i': 'áµ¢', 'r': 'áµ£', 'k': 'â‚–', 'p': 'â‚š', 's': 'â‚›', 't': 'â‚œ' };\nconst SUP = { '0': 'â°', '1': 'Â¹', '2': 'Â²', '3': 'Â³', '4': 'â´', '5': 'âµ', '6': 'â¶', '7': 'â·', '8': 'â¸', '9': 'â¹', '+': 'âº', '-': 'â»', '=': 'â¼', '(': 'â½', ')': 'â¾', 'n': 'â¿', 'x': 'Ë£', 'i': 'â±', 'o': 'Â°' };\nconst TEXSYM = { rightarrow: 'â†’', to: 'â†’', longrightarrow: 'âŸ¶', leftarrow: 'â†', leftrightarrow: 'â†”', rightleftharpoons: 'â‡Œ', Rightarrow: 'â‡’', times: 'Ã—', cdot: 'Â·', div: 'Ã·', pm: 'Â±', mp: 'âˆ“', le: 'â‰¤', leq: 'â‰¤', ge: 'â‰¥', geq: 'â‰¥', neq: 'â‰
', ne: 'â‰
', approx: 'â‰ˆ', equiv: 'â‰¡', infty: 'âˆž', degree: 'Â°', circ: 'Â°', propto: 'âˆ', sum: 'Î£', int: 'âˆ«', partial: 'âˆ‚', angle: 'âˆ
', triangle: 'â–³', therefore: 'âˆ´', because: 'âˆµ', uparrow: 'â†‘', downarrow: 'â†“',\nalpha: 'Î±', beta: 'Î²', gamma: 'Î³', delta: 'Î´', Delta: 'Î”', epsilon: 'Îµ', theta: 'Î¸', lambda: 'Î»', mu: 'Î¼', nu: 'Î½', pi: 'Ï€', rho: 'Ï', sigma: 'Ïƒ', Sigma: 'Î£', tau: 'Ï„', phi: 'Ï†', omega: 'Ï‰', Omega: 'Î©', quad: ' ', qquad: '
 ', ',': ' ', ';': ' ', '!': '' };\nconst scr = (t, map) => { const out = [...t].map(c => map[c] || map[c.toLowerCase()]); return out.every(Boolean) ? out.join('') : null; };\nfunction texToUni(t) {\nlet s = t;\nfor (let k = 0; k < 3; k++) s = s.replace(/\\\\(?:text|mathrm|textbf|mathbf|ce|operatorname|textit|mathit)\\s*\\{([^{}]*)\\}/g, '$1');\ns = s.replace(/\\\\frac\\s*\\{([^{}]*)\\}\\s*\\{([^{}]*)\\}/g, (m, a, b) => (a.length > 1 ? '(' + a + ')' : a) + '/' + (b.length > 1 ? '(' + b + ')' : b));\ns = s.replace(/\\\\sqrt\\s*\\{([^{}]*)\\}/g, (m, a) => 'âˆš' + (a.length > 1 ? '(' + a + ')' : a));\ns = s.replace(/\\^\\s*\\{?\\\\circ\\}?/g, 'Â°');\ns = s.replace(/\\\\([A-Za-z]+|[,;!])/g, (m, w) => TEXSYM[w] != null ? TEXSYM[w] : w);\ns = s.replace(/_\\{([^{}]*)\\}|_(\\S)/g, (m, a, b) => { const v = a != null ? a : b; return scr(v, SUB) || v; });\ns = s.replace(/\\^\\{([^{}]*)\\}|\\^(\\S)/g, (m, a, b) => { const v = a != null ? a : b; return scr(v, SUP) || '^' + v; });\nreturn s.replace(/[{}]/g, '').replace(/\\s*-\\s*(?=[A-Z(])/g, (m) => m.includes(' ') ? m : 'â€“');\n}\nconst MATH_RE = /\\$\\$([\\s\\S]+?)\\$\\$|\\$([^$\\n]+?)\\$|\\\\\\(([\\s\\S]+?)\\\\\\)|\\\\\\[([\\s\\S]+?)\\\\\\]/g;\n// KaTeX is heavy (~270KB), so fetch it only the first time a page actually shows math.\n// Until it arrives, texToUni() renders readable Unicode, so nothing ever waits on it.\nlet KATEX_REQ = false;\nfunction loadKatex() {\nif (KATEX_REQ || window.katex) return; KATEX_REQ = true;\nconst base = window.__KATEX_BASE || 'https://cdn.jsdelivr.net/npm/katex@0.16.11/dist/';\nconst css = document.createElement('link'); css.rel = 'stylesheet'; css.href = base + 'katex.min.css'; document.head.appendChild(css);\nconst add = (src, cb) => { const s = document.createElement('script'); s.src = src; s.defer = true; s.onload = cb; s.onerror = cb; document.head.appendChild(s); };\nadd(base + 'katex.min.js', () => add(base + 'contrib/auto-render.min.js', () => { clearTimeout(mathT); mathify(app); mathify(modalRoot); }));\n}\nlet mathBusy = false;\nfunction mathify(root) {\nif (!root || mathBusy) return;\nmathBusy = true;\ntry {\nif (window.renderMathInElement && window.katex) {\nrenderMathInElement(root, { delimiters: [{ left: '',right:'', display: true }, { left: '',right:'', display: false }, { left: '\\\\(', right: '\\\\)', display: false }, { left: '\\\\[', right: '\\\\]', display: true }],\nthrowOnError: false, ignoredTags: ['script', 'noscript', 'style', 'textarea', 'pre', 'code', 'option', 'input'] });\n} else {\nconst w = document.createTreeWalker(root, NodeFilter.SHOW_TEXT, { acceptNode: n => /TEXTAREA|INPUT|SCRIPT|STYLE|CODE|OPTION/.test(n.parentNode.nodeName) ? NodeFilter.FILTER_REJECT : NodeFilter.FILTER_ACCEPT });\nconst nodes = []; while (w.nextNode()) if (/\\$|\\\\[(\\[]/.test(w.currentNode.nodeValue)) nodes.push(w.currentNode);\nif (nodes.length) loadKatex(); // real math on screen â†’ fetch KaTeX so the next render is crisp\nnodes.forEach(n => { n.nodeValue = n.nodeValue.replace(MATH_RE, (m, a, b, c, d) => texToUni(a || b || c || d)); });\n}\n} catch (e) {}\nmathBusy = false;\n}\nlet mathT = null;\nconst mathObs = new MutationObserver(() => { if (mathBusy) return; clearTimeout(mathT); mathT = setTimeout(() => { mathify(app); mathify(modalRoot); }, 60); });\nmathObs.observe(app, { childList: true, subtree: true, characterData: true });\nmathObs.observe(modalRoot, { childList: true, subtree: true });\nconst isW = q => q.type === 'written';\nconst qMarks = q => Number(q.marks) || 1;\nconst negTxt = n => Number(n) > 0 ? 'âˆ’' + num(n) : '';\nconst totalMarks = x => x.questions.reduce((s, q) => s + qMarks(q), 0);\n\n/* ---------- backend bridge: Google Apps Script, or a local demo ---------- */\nconst LIVE = typeof google !== 'undefined' && google.script && google.script.run;\nconst API_URL = !LIVE && typeof window.OE_API === 'string' && /^https:\\/\\/script\\.google\\.com\\/macros\\/s\\/[\\w-]+\\/exec$/.test(window.OE_API.trim()) ? window.OE_API.trim() : '';\nconst REMOTE = !!API_URL;\nif (!LIVE && !REMOTE) { const dm = document.createElement('div'); dm.setAttribute('role', 'alert'); dm.style.cssText = 'background:#e0482d;color:#fff;padding:10px 16px;text-align:center;font-weight:600;font-size:15px'; dm.textContent = 'à¦¡à§‡à¦®à§‹ à¦®à§‹à¦¡: à¦à¦‡ à¦ªà§‡à¦œà¦Ÿà¦¿ à¦†à¦¸à¦² à¦“à¦¯à¦¼à§‡à¦¬à¦¸à¦¾à¦‡à¦Ÿ à¦¨à¦¾à¥¤ à¦à¦–à¦¾à¦¨à§‡ à¦¬à¦¾à¦¨à¦¾à¦¨à§‹ à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦¶à§à¦§à§ à¦à¦‡ à¦¬à§à¦°à¦¾à¦‰à¦œà¦¾à¦°à§‡à¦‡ à¦¥à¦¾à¦•à§‡, à¦¸à§à¦Ÿà§à¦¡à§‡à¦¨à§à¦Ÿà¦°à¦¾ à¦¦à§‡à¦–à¦¤à§‡ à¦ªà¦¾à¦¬à§‡ à¦¨à¦¾à¥¤ Google Apps Script à¦¥à§‡à¦•à§‡ Deploy à¦•à¦°à§‡ à¦ªà¦¾à¦“à¦¯à¦¼à¦¾ /exec à¦²à¦¿à¦‚à¦•à¦Ÿà¦¿ à¦¬à§à¦¯à¦¬à¦¹à¦¾à¦° à¦•à¦°à§à¦¨à¥¤ (Demo mode: exams made here stay only in this browser.)'; document.body.prepend(dm); }\nconst NET_ERR = /network|timed? ?out|internet|failed to fetch|unavailable|503|502|service error|try again later|NetworkError/i;\nlet BLOCKED = false;\nfunction triggerBlock() { if (BLOCKED) return; BLOCKED = true; const me = getMe(); me.status = 'blocked'; setMe(me); try { stopTimer(); } catch (e) {} try { if (typeof cleanupExam === 'function') { cleanupExam(); cleanupExam = null; } } catch (e) {} if (typeof mode !== 'undefined' && mode === 'student' && typeof blockPage === 'function') blockPage(); }\nfunction api(fn, ...args) {\nreturn _api(fn, ...args).catch(e => { if (e && /blocked by your teacher|block à¦•à¦°à§‡ à¦°à§‡à¦–à§‡à¦›à§‡à¦¨|blocked this roll|teacher has blocked/i.test(e.message || '')) triggerBlock(); throw e; });\n}\nfunction _api(fn, ...args) {\nif (LIVE || REMOTE) {\nconst once = REMOTE ? () => fetch(API_URL, { method: 'POST', body: JSON.stringify({ fn, args }), redirect: 'follow' })\n.then(r => { if (!r.ok) throw new Error('Network error ' + r.status); return r.json(); })\n.then(j => { if (!j || !j.ok) throw new Error((j && j.e) || 'Server error'); return j.r; }, e => { throw /Server error|^[^\\x00-\\x7F]/.test(e.message) ? e : new Error(NET_ERR.test(e.message) ? e.message : 'Network error: ' + e.message); })\n: () => new Promise((res, rej) => google.script.run.withSuccessHandler(res).withFailureHandler(e => rej(new Error((e && e.message || String(e)).replace(/^Exception:\\s*/, ''))))[fn](...args));\nreturn once().catch(e => { if (!NET_ERR.test(e.message)) throw e; return new Promise(r => setTimeout(r, 900)).then(once); })\n.catch(e => { if (!navigator.onLine) throw new Error('à¦‡à¦¨à§à¦Ÿà¦¾à¦°à¦¨à§‡à¦Ÿ à¦¸à¦‚à¦¯à§‹à¦— à¦¨à§‡à¦‡à¥¤ à¦¨à§‡à¦Ÿ à¦šà¦¾à¦²à§ à¦•à¦°à§‡ à¦†à¦¬à¦¾à¦° à¦šà§‡à¦·à§à¦Ÿà¦¾ à¦•à¦°à§‹à¥¤'); throw e; });\n}\nreturn new Promise((res, rej) => setTimeout(() => { try { res(JSON.parse(JSON.stringify(DEMO[fn](...args) ?? null))); } catch (e) { rej(e); } }, 200));\n}\nwindow.addEventListener('offline', () => toast('ðŸ“¶ à¦‡à¦¨à§à¦Ÿà¦¾à¦°à¦¨à§‡à¦Ÿ à¦¸à¦‚à¦¯à§‹à¦— à¦¨à§‡à¦‡'));\nwindow.addEventListener('online', () => toast('âœ… à¦‡à¦¨à§à¦Ÿà¦¾à¦°à¦¨à§‡à¦Ÿ à¦«à¦¿à¦°à§‡ à¦à¦¸à§‡à¦›à§‡'));\nnew MutationObserver(() => { document.querySelectorAll('.tabs').forEach(t => { const on = t.querySelector('.tab.on'); if (on && t.scrollWidth > t.clientWidth && !t._seen) { t._seen = 1; t.scrollLeft = Math.max(0, on.offsetLeft - 12); } }); }).observe(document.getElementById('app'), { childList: true, subtree: true });\nconst GRAM_DEMO = [{\"id\":\"t01\",\"n\":1,\"title\":\"Parts of Speech\",\"bn\":\"à¦ªà¦¦ à¦ªà§à¦°à¦•à¦°à¦£\",\"pages\":[{\"p\":4,\"b\":[[\"_Parts of Speech\",1],[\"Parts à¦…à¦°à§à¦¥ - à¦…à¦‚à¦¶, of à¦…à¦°à§à¦¥ - à¦°, à¦à¦° à¦à¦¬à¦‚ speech à¦…à¦°à§à¦¥ - aay | à¦¸à§à¦¤à¦°à¦¾à§Ž parts of speech à¦¹à¦šà§à¦›à§‡ à¦¬à¦¾à¦•à§à¦¯à§‡à¦° à¦…à¦‚à¦¶ |\"],[\"à¦¬à¦¾à¦•à§‹ à¦¬à¦¾à¦¬à¦¹à¦¾à¦° à¦…à¦¨à§à¦¯à¦¾à¦¯à¦¼à§€ à¦…à¦°à§à¦¥ à¦ªà§à¦°à¦¦à¦¾à¦¨à¦•à¦¾à¦°à§€ à¦¬à¦¿à¦­à¦¿à¦¨à§à¦¨ à¦¶à§à¦°à§‡à¦£à¦¿à¦° word à¦—à§à¦²à§‹à¦•à§‡ parts of speech à¦¬à¦²à§‡ |\"],[\"e.g. A quick brown fox jumped over the lazy dogs. à¦¬à¦¾à¦•à§à¦¯à¦Ÿà¦¿à¦¤à§‡ A à¦¥à§‡à¦•à§‡ Z à¦ªà¦°à§à¦¯à¦¨à§à¦¤ à§¨à§¬à¦Ÿà¦¿ letter à¦‡ à¦†à¦›à§‡à¥¤\"],[\"à¦¦à§à¦°à¦¨à§à¦¤à¦—à¦¤à¦¿à¦°/à§à¦°à§à¦¤à¦—à¦¾à¦®à§€ à¦¬à¦¾à¦¦à¦¾à¦®à¦¿ à¦¬à¦°à§à¦£à§‡à¦° à¦à¦•à¦Ÿà¦¿ à¦¶à§‡à¦¯à¦¼à¦¾à¦² à¦…à¦²à¦¸ à¦•à§à¦•à§à¦°à¦—à§à¦²à§‹à¦° à¦‰à¦ªà¦° à¦¦à¦¿à¦¯à¦¼à§‡ à¦²à¦¾à¦« à¦¦à¦¿à¦²)\"],[\"à¦‰à¦ªà¦°à§‹à¦•à§à¦¤ à¦¬à¦¾à¦•à§à¦¯à§‡à¦° à¦ªà§à¦°à¦¤à¦¿à¦Ÿà¦¿ word à¦…à¦°à§à¦¥ à¦ªà§à¦°à¦¦à¦¾à¦¨ à¦•à¦°à§‡ à¦¬à¦¿à¦§à¦¾à¦¯à¦¼ à¦ªà§à¦°à¦¤à§à¦¯à§‡à¦•à§‡à¦‡ à¦à¦• à¦à¦•à¦Ÿà¦¿ part of speech\"],[\"à¦®à¦¨à§‡ à¦°à¦¾à¦–à§à¦¨, a man/woman (Gar) of parts = talented (person) = à¦—à§à¦²à§€, à¦ªà§à¦°à¦¤à¦¿à¦­à¦¾à¦–à¦¾à¦¨ (à¦¬à§à¦¯à¦•à§à¦¤à¦¿)à¥¤\"],{\"r\":[\"1. Heisa man of —* (à¦­à¦¿à¦¨à¦¿ à¦à¦•à¦œà¦¨ à¦—à§à¦£à§€ à¦¬à§à¦¯à¦•à§à¦¤à¦¿) [RU (à¦¬à¦¾à¦£à¦¶à¦¿à¦œà¦¾)0)5-06]\",\"a) parts b) parting c) parted d) part Ans:a\"],\"a\":\"a\",\"e\":1,\"k\":0},{\"r\":[\"2. ‘Man of parts’ means — [à¦°à¦¾à¦œà¦¶à¦¾à¦¹à§€ à¦•à§ƒà¦·à¦¿ à¦‰à¦¨à§à¦¨à¦¯à¦¼à¦¨ one (à¦•à§‹à¦·à¦¾à¦§à§à¦¯à¦•à§à¦·)-à§§à§«, à¦‡à¦¸à¦²à¦¾à¦®à§€ ance à¦²à¦¿. (à¦Ÿà§à¦°à§‡à¦‡à¦¨à¦¿ à¦…à¦«à¦¿à¦¸à¦¾à¦°, à¦•à§à¦¯à¦¾à¦¶)-à§§à§­]\",\"n) honest b) sincere c) talented d) worthless Ans:c\"],\"a\":\"c\",\"e\":1,\"k\":1},[\"(SNPN! Traditional grammar Paris of speech à¦®à§‹à¦Ÿ à¦ªà§à¦°à¦•à¦¾à¦° à¦¬à¦¾;\",1],[\"[A [Noun Rev e) [à¦“ [Pronoun or e) [3 [Vero em) [4] Adjective (ere)\",1],[\"à¦­à¦¾ à¦œà¦¾à¦°à¦¾ | [terete\"],[\"à§§5 Traditional grammar à¦à¦° ‘Part of speech’ à¦•à§‡ modem linguistics à¦ word class à¦¬à¦²à¦¾ à¦¹à¦¯à¦¼à¥¤\",1],[\"word class. à¦—à§à¦²à§‹ à¦¹à¦šà§à¦›à§‡ noun, pronoun, verb, adjective (à¦†à¦¯à¦œà§‡à¦•à¦Ÿà¦¿à¦­), determiner (à¦¡à¦¿à¦Ÿà¦¾à¦®à¦¿à¦¨à¦¾à¦°), adverb,\"],[\"preposition (à¦ªà§à¦°à§‡à¦ªà¦œà¦¿à¦¶à¦¨), conjunction, interjection (exclamation), article, numeral à¦‡à¦¤à§à¦¯à¦¾à¦¦à¦¿ |\",1],{\"r\":[\"3. There are — parts of speech in English. [à¦Ÿà§‡à¦•à§à¦¸à¦¾à¦‡à¦² à¦‡à¦¨à§à¦¤à¦°à¦¿à¦¨à¦¿à¦¯à¦¼à¦¾à¦°à¦¿à¦‚ à¦•à¦²à§‹à¦œà§‹à¦° Sas, à¦ªà¦¿à¦Ÿà¦¿à¦†à¦‡ à¦à¦¨ à¦¶à¦¿à¦•à§à¦·à¦•-à§§à§¯]\",\"The number of parts of speech in English Grammar is — [ISIC à¦¬à§à¦¯à¦¾à¦‚à¦• (/à§§1))-à§¦à§§]\",\"a) five b) eight c) seven d) six Ans:b\"],\"a\":\"b\",\"e\":1,\"k\":2},{\"r\":[\"4, Parts of speech à¦•à¦¤ à¦ªà§à¦°à¦•à¦¾à¦°? [à¦ªà¦°à¦¿à¦¬à¦¾à¦° à¦ªà¦°à¦¿à¦•à¦²à§à¦ªà¦¨à¦¾ à¦¸à¦¹à¦•à¦¾à¦°à§€/à¦ªà¦°à¦¿à¦¦à¦°à§à¦¶à¦•-à§§à§§,à§§à§©, à¦¸à§à¦¬à¦¾à¦¸à§à¦¥à§à¦¯ à¦…à¦§à¦¿à¦¦à¦¨à§à¦¤à¦°à§‡ à¦…à¦«à¦¿à¦¸ à¦¸à¦¹à¦¾à¦¯à¦¼à¦•-à§§à§®]\",\"a) two b) eight c) three d) five Ans:b\"],\"a\":\"b\",\"e\":1,\"k\":3},[\"5. à¦‡à¦‚à¦°à§‡à¦œà¦¿ à¦¬à§à¦¯à¦¾à¦•à¦°à¦£à§‡à¦° Adverb à¦•à§‡ à¦¬à¦¾à¦¹à¦²à¦¾à¦¯à¦¼ à¦•à¦¿ à¦¬à¦²à§‡- [à§¬à¦® à¦¬à¦¿à¦œà§‡à¦à¦¸ (à¦¸à¦¹à¦•à¦¾à¦°à§€ à¦œà¦œ)-à§§à§©]\"],[\"a) à¦¨à¦¾à¦® à¦¬à¦¿à¦¶à§‡à¦·à¦£ b) à¦­à¦¾à¦¬ à¦¬à¦¿à¦¶à§‡à¦·à¦£ c) à¦¸à¦®à§à¦šà§à¦šà¦¼à§€ à¦…à¦¬à§à¦¯à¦¯à¦¼ d) à¦¨à¦¾à¦®à¦ªà¦¦ 405:\"]]}],\"qs\":[{\"q\":\"Heisa man of —* (à¦­à¦¿à¦¨à¦¿ à¦à¦•à¦œà¦¨ à¦—à§à¦£à§€ à¦¬à§à¦¯à¦•à§à¦¤à¦¿)\",\"o\":[\"parts\",\"parting\",\"parted\",\"part\"],\"a\":0,\"p\":4},{\"q\":\"‘Man of parts’ means\",\"o\":[\"honest\",\"sincere\",\"talented\",\"worthless\"],\"a\":2,\"p\":4},{\"q\":\"There are — parts of speech in English. The number of parts of speech in English Grammar is\",\"o\":[\"five\",\"eight\",\"seven\",\"six\"],\"a\":1,\"p\":4},{\"q\":\"Parts of speech à¦•à¦¤ à¦ªà§à¦°à¦•à¦¾à¦°?\",\"o\":[\"two\",\"eight\",\"three\",\"five\"],\"a\":1,\"p\":4}]},{\"id\":\"t02\",\"n\":2,\"title\":\"Noun\",\"bn\":\"à¦¬à¦¿à¦¶à§‡à¦·à§à¦¯ (Kinds of noun, Determiners)\",\"pages\":[{\"p\":4,\"b\":[[\"Noun à¦¶à¦¬à§à¦¦à¦Ÿà¦¿à¦° à¦…à¦°à§à¦¥ à¦¹à¦šà§à¦›à§‡ à¦¨à¦¾à¦® | à¦¤à¦¾à¦‡ à¦¯à§‡ word à¦›à¦¾à¦°à¦¾ à¦•à§‹à¦¨à§‹ à¦•à¦¿à¦›à§à¦° à¦¨à¦¾à¦® à¦¬à§‹à¦à¦¾à¦¯à¦¼ à¦¤à¦¾à¦•à§‡ noun à¦¬à¦²à§‡à¥¤\"],[\"6.6. Jahangir, Jim, Bangladesh, man, country, team, gold, honesty etc. à¦¤à¦¾à¦‡ noun = naming word\",1],{\"r\":[\"1. The word ‘Adjective’ is a/an — {fU (B) 12-13, BRUR (F) 12-13, (D) 17-13]\",\"The word ‘noun’ is a — — [100 (B) 05-06)\",\"a) Pronoun b) Noun c) Verb d) Adjective Ans:b\"],\"a\":\"b\",\"e\":1,\"k\":0},[\"à¦¯à§‡à¦•à§‹à¦¨à§‹ part of speech (noun à¦¥à§‡à¦•à§‡ interjection) à¦à¦° à¦¨à¦¾à¦®à¦‡ noun à¦¹à¦¬à§‡ | à¦•à¦¾à¦°à¦£, à¦¯à§‡à¦•à§‹à¦¨à§‹ à¦¨à¦¾à¦®à¦‡ à¦¹à¦šà§à¦›à§‡ noun |\"],[\"à¦šà¦¿à¦ Noun à¦ªà§à¦°à¦§à¦¾à¦¨à¦¤ à¦¦à§à¦‡ à¦ªà§à¦°à¦•à¦¾à¦° à¥¤ à¦¯à¦¥à¦¾: I. Concrete Noun à¦à¦¬à¦‚ II. Abstract Noun\"],[\"I. Concrete Noun (à¦‡à¦¤à§à¦°à¦¿à¦¯à¦¼à¦—à§à¦°à¦¾à¦¹à§/à¦¬à¦¨à§à¦¤à¦¬à¦¾à¦šà¦• à¦²à¦¾à¦®)\"],[\"à¦¬à§‡ noun à¦œà¦²à§‹à¦•à§‡ à¦¦à§‡à¦–à¦¾ ala, à¦¸à§à¦ªà¦°à§à¦¶ à¦•à¦°à¦¾ à¦¯à¦¾à¦¯à¦¼, à¦¶à§‹à¦¨à¦¾ à¦¯à¦¾à¦¯à¦¼, | à¦¯à§‡ noun à¦—à§à¦²à§‹ à¦›à¦¾à¦°à¦¾ à¦•à§‹à¦¨à§‹ à¦•à¦¿à¦›à§à¦° Pacis à¦¦à§‹à¦·/à¦—à§à¦£,\"],[\"à¦Ÿ à¦¯à¦¾à¦¦à§‡à¦° à¦—à§à¦°à¦¾à¦£ à¦à¦¬à¦‚ à¦¸à§à¦¬à¦¾à¦¦ à¦¨à§‡à¦¯à¦¼à¦¾ à¦¯à¦¾à¦¯à¦¼à¥¤ à¦à¦¦à§‡à¦° à¦¶à¦¾à¦°à§€à¦°à¦¿à¦• à¦†à¦•à§ƒà¦¤à¦¿ à¦…à¦¬à¦¸à§à¦¥à¦¾ à¦à¦¬à¦‚ à¦•à¦¾à¦œà§‡à¦° à¦¨à¦¾à¦® à¦¬à§‹à¦à¦¾à¦¯à¦¼à¥¤ à¦à¦¦à§‡à¦° à¦¶à¦¾à¦°à§€à¦°à¦¿à¦• à¦†à¦•à§ƒà¦¤à¦¿\"],[\"| 'à¦†à¦›à§‡à¥¤ à¦¯à§‡à¦®à¦¨: boy, song, flower, milk à¦¨à§‡à¦‡ | à¦¯à§‡à¦®à¦¨à¦ƒ softness, wealth, silence, revenge\",1],[\"asi\"]]},{\"p\":5,\"b\":[[\"Noun à¦®à§‹à¦Ÿ à¦²à§€à¦š à¦ªà§à¦°à¦•à¦¾à¦° à¥¤ à¦¤à¦¬à§‡ Modern grammar 4 Noun à¦®à§‹à¦Ÿ à¦šà¦¾à¦° à¦ªà§à¦°à¦•à¦¾à¦° (Material noun à¦…à¦¨à§à¦¤à¦°à§à¦­à§à¦•à§à¦¤ à¦¨à§‡à¦‡):\"],[\"I. Concrete Noun | â‚¬ Proper Noun (à¦¬à¦¿à¦¶à§‡à¦· à¦¨à¦¾à¦®), â‚¬) Common Noun (à¦œà¦¾à¦¤à¦¿à¦¬à¦¾à¦šà¦• à¦¨à¦¾à¦®),\"],[\"6 Abstract Noun (à¦¶à§à¦£à¦¬à¦¾à¦šà¦• à¦¬à¦¾ à¦­à¦¾à¦¬à¦¬à¦¾à¦šà¦• à¦¨à¦¾à¦®)\"],[\"à¦…à¦¨à§‡à¦• grammarian à¦¤à¦¾à¦à¦¦à§‡à¦° à¦ªà§à¦°à¦¦à¦¤à§à¦¤ à¦ªà§à¦°à¦•à¦¾à¦°à¦­à§‡à¦¦à§‡ noun à¦•à§‡ à§ª à¦ªà§à¦°à¦•à¦¾à¦° à¦²à¦¿à¦–à§‡à¦›à§‡à¦¨à¥¤ à¦¤à¦¾à¦°à¦¾ Material noun à¦•à§‡ à¦‰à¦²à§à¦²à§‡à¦–\"],[\"à¦«à¦°à§‡à¦¨à¦¨à¦¿à¥¤ A J Thomson & A à§¬ Martinet à¦à¦° A Practical English Grammar à¦¬à¦‡à¦¯à¦¼à§‡à¦° 2. Nouns Bert\",1],[\"à¦¬à¦²à¦¾ à¦¹à¦¯à¦¼à§‡à¦›à§‡ ‘There are four kinds of noun in English; Common nouns, Proper nouns, Abstract,\",1],[\"nouns, Collective nouns’ (Oxford/Cambridge Advanced Learner's Dictionary à¦¤à§‡à¦“ Material\",1],[\"noun à¦›à¦¾à¦¡à¦¼à¦¾ à¦œà¦¨à§à¦¯ à§ªà¦Ÿà¦¿à¦° à¦¸à¦‚à¦œà§à¦žà¦¾ à¦“ à¦‰à¦¦à¦¾à¦¹à¦°à¦£ à¦ªà¦¾à¦¶à¦¯à¦¼à¦¾ AT | Wren & Martin à¦à¦° High school English Grammar\"],[\"à¦¬à¦‡à¦¯à¦¼à§‡à¦“ Material noun à¦¸à¦®à§à¦ªà¦°à§à¦•à§‡ à¦¬à¦²à¦¾ à¦¨à§‡à¦‡ | à¦­à¦¬à§‡ J C Nesfield, P K De Sarkar, P C Das, T J Fitikides à¦à¦°,\"],[\"à¦¬à¦‡à¦¯à¦¼à§‡ Material noun à¦¸à¦®à§à¦ªà¦°à§à¦•à§‡ à¦¬à¦²à¦¾ à¦¹à¦¯à¦¼à§‡à¦›à§‡à¥¤ Modern grammar à¦ Material noun à¦¨à§‡à¦‡à¥¤ à¦à¦•à§à¦·à§‡à¦¤à§à¦°à§‡ Mass)\"],[\"noun/uncount/non-count/uncountable noun à¦à¦° à¦®à¦§à§à¦¯à§‡ Se à¦¬à¦¿à¦·à¦¯à¦¼à¦Ÿà¦¿ à¦†à¦²à§‹à¦šà¦¨à¦¾ à¦•à¦°à¦¾ à¦¹à¦¯à¦¼ |) |\"],[\"‘1, Orange is my favourite fruit. (J C Nesfield), 2. Mango is my favourite fruit. (P C Das)\",1],[\"Traditional grammar à¦…à¦¨à§à¦¸à¦¾à¦°à§‡ à¦‰à¦ªà¦°à§‹à¦•à§à¦¤ à¦¬à¦¾à¦•à§à¦¯ à¦¦à§à¦Ÿà¦¿ à¦¸à¦
à¦¿à¦•à¥¤ à¦à¦•à§à¦·à§‡à¦¤à§à¦°à§‡ Orange, Mango à¦¹à¦šà§à¦›à§‡ Material noun’\"],[\"few Modern grammar à¦ à¦¬à¦¾à¦•à§à¦¯ à¦¦à§à¦Ÿà§‹ à¦­à§à¦²à¥¤ à¦à¦•à§à¦·à§‡à¦¤à§à¦°à§‡ orange, mango, apple, banana à¦‡à¦¤à§à¦¯à¦¾à¦¦à¦¿ à¦«à¦²à¦¶à§à¦²à§‹à¦° à¦¨à¦¾à¦®,\"],[\"à¦¸à¦¾à¦§à¦¾à¦°à¦£à¦¤ common/countable noun à¦§à¦°à¦¾ à¦¹à¦¯à¦¼à¥¤ à¦¤à¦¾à¦‡ à¦à¦¦à§‡à¦° à¦ªà§‚à¦°à§à¦¬à§‡ the à¦¬à¦¸à¦¾à¦¤à§‡ à¦¹à¦¬à§‡ à¦…à¦¥à¦¬à¦¾ à¦à¦¦à§‡à¦° plural à¦•à¦°à¦¤à§‡ à¦¹à¦¬à§‡ à¥¤\"],[\"à¦à¦•à§à¦·à§‡à¦¤à§à¦°à§‡ à¦¸à¦
à¦¿à¦• à¦¬à¦¾à¦•à§à¦¯ à¦¹à¦¬à§‡ The orange/The mango is my favourite fruit. à¦…à¦¥à¦¬à¦¾ Oranges/Mangoes are\",1],[\"my favourite fruit. (à¦à¦•à§à¦·à§‡à¦¤à§à¦°à§‡ fruit à¦à¦° plural à¦¹à¦¬à§‡ à¦¨à¦¾à¥¤ à¦¬à¦¿à¦¸à§à¦¤à¦¾à¦°à¦¿à¦¤ à¦œà¦¾à¦¨à¦¤à§‡ Number à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼à§‡ à¦¦à§‡à¦–à§à¦¨ à§ªà§ª à¦ªà§ƒà¦·à§à¦
à¦¾à¦¯à¦¼)\"],[\"Amanda Lee à¦à¦° Model Composition for Primary à¦¬à¦‡à¦¯à¦¼à§‡ Apple is my favourite fruit. à¦¬à¦¾à¦•à§à¦¯à¦Ÿà¦¿à¦•à§‡ à¦­à§à¦²\",1],[\"à¦¬à¦²à¦¾ à¦¹à¦¯à¦¼à§‡à¦›à§‡à¥¤ à¦¸à¦
à¦¿à¦• à¦¬à¦¾à¦•à§à¦¯ à¦¹à¦šà§à¦›à§‡ The apple is my favourite fruit. à¦…à¦¥à¦¬à¦¾ Apples are my favourite fruit.\"],{\"r\":[\"2. Anantonym of ‘Abstract! is- (DU (C) 00-01, MBSTU (B) 11-12, RU (BBA) 09-10, (A3) 12-13]\",\"a) Abuse b) Concrete c) Abstruse _— d) Refrain [TU (G) 12-13] Ans:b\"],\"a\":\"b\",\"e\":1,\"k\":1},{\"r\":[\"3, Noun à¦•à¦¤ à¦ªà§à¦°à¦•à¦¾à¦°? [à¦ªà§à¦°à¦¾à¦¥à¦®à¦¿à¦• à¦¶à¦¿à¦•à§à¦·à¦¾ à¦…à¦§à¦¿à¦¦à¦ªà§à¦¤à¦°à§‡à¦° à¦¹à¦¿à¦¸à¦¾à¦¬ à¦¸à¦¹à¦•à¦¾à¦°à§€-à§§à§§]\",\"a) 5 b) 6 c) 4 d) 3 Ans:a\"],\"a\":\"a\",\"k\":2},{\"r\":[\"4. à¦•à§‹à¦¨à¦Ÿà¦¿ parts of speech à¦¨à¦¯à¦¼? [à¦ªà¦°à¦¿à¦¬à¦¾à¦° à¦ªà¦°à¦¿à¦•à¦²à§à¦ªà¦¾à¦²à¦¾ à¦…à¦§à¦¿à¦¦à¦ªà§à¦¤à¦°à§‡ à¦¨à¦¿à¦¯à¦¼à§‹à¦—-à§§à§ª)\",\"a) noun b) pronoun _—Â¢) gerund d) verb Ans:c\"],\"a\":\"c\",\"e\":1,\"k\":3},[\"Capital letter à¦¸à§‚à¦šà¦¿à¦¤ à¦à¦•à¦Ÿà¦¿ Fine à¦¬à§à¦¯à¦•à§à¦¤à¦¿, à¦¬à¦¸à§à¦¤à§, à¦¸à§à¦¥à¦¾à¦¨ à¦‡à¦¤à§à¦¯à¦¾à¦¦à¦¿à¦° à¦¨à¦¿à¦œà¦¸à§à¦¬ à¦¨à¦¾à¦®à¦•à§‡ Proper Noun à¦¬à¦²à§‡à¥¤\"],[\"e.g. Bangladesh, Karim, Rabindranath, Dhaka, The Padma, Rome, Africa, New Year etc.\",1],[\"à¦Ÿà¦¿, à¦¸à¦¾à¦§à¦¾à¦°à¦£à¦¤ Proper Noun à¦à¦° à¦ªà§‚à¦°à§à¦¬à§‡ the à¦¬à¦¸à§‡ à¦¨à¦¾à¥¤ à¦•à¦¿à¦¨à§à¦¤à§ à¦¨à¦¦à§€, à¦¸à¦¾à¦—à¦°, à¦‰à¦ªà¦¸à¦¾à¦—à¦°, à¦®à¦¹à¦¾à¦¸à¦¾à¦—à¦°, à¦¸à¦‚à¦¬à¦¾à¦¦à¦ªà¦¤à§à¦°, à¦œà¦¾à¦¹à¦¾à¦œ, à¦à¦°à§‹à¦ªà§à¦²à§‡à¦¨,\"],[\"à¦Ÿà§à¦°à§‡à¦¨, à¦¬à¦¿à¦–à§à¦¯à¦¾à¦¤ shite, à¦ªà¦°à§à¦¬à¦¤à¦®à¦¾à¦²à¦¾, Tiga, à¦®à¦°à§à¦­à§‚à¦®à¦¿, were, à¦¦à¦¿à¦• à¦‡à¦¤à§à¦¯à¦¾à¦¦à¦¿à¦° à¦¨à¦¾à¦® Proper Noun à¦¹à¦²à§‡à¦“ à¦à¦¦à§‡à¦° à¦ªà§‚à¦°à§à¦¬à§‡ the à¦¬à¦¸à§‡à¥¤\"],{\"r\":[\"5. The name of one particular person, thing or place is called: [PSTU (CSE) 13-14]\",\"a) A collective noun b) A material noun\",\"c) A proper noun d) A common noun Ans:c\"],\"a\":\"c\",\"e\":1,\"k\":4},{\"r\":[\"6. What kind of noun is ‘Dhaka’? [orarrens à¦¹à¦¿à¦¸à¦¾à¦¬ à¦¸à¦¹à¦•à¦¾à¦¨à§€-à§§à§¯]\",\"a) Proper b) Common c) Collective d) Material Ans:a\"],\"a\":\"a\",\"e\":1,\"k\":5},[\"xf Which of the following is proper noun? [RU (à¦­à§‚à¦—à§‹à¦²) 05-06, HSTU (G) 17-18]\",1],[\"a) Rabindranath b) Car c) Rain d) Fast (à¦°à§‹à¦œà¦¾, à¦‰à¦ªà¦¬à¦¾à¦¸) Ans:a\",1],{\"r\":[\"8. The Padma isa river. Choose the correct parts of speech of the underlined word.\",\"a) Collectivenoun b) Pronoun c) Abstract noun d) Proper noun {RU 06-07) Ans:d\"],\"a\":\"d\",\"e\":1,\"k\":6},[\"asi\"]]}],\"qs\":[{\"q\":\"The word ‘Adjective’ is a/an — The word ‘noun’ is a\",\"o\":[\"Pronoun\",\"Noun\",\"Verb\",\"Adjective\"],\"a\":1,\"p\":4},{\"q\":\"Anantonym of ‘Abstract! is- (DU (C) 00-01, MBSTU (B) 11-12, RU (BBA) 09-10, (A3) 12-13]\",\"o\":[\"Abuse\",\"Concrete\",\"Abstruse\",\"Refrain\"],\"a\":1,\"p\":5},{\"q\":\"Noun à¦•à¦¤ à¦ªà§à¦°à¦•à¦¾à¦°?\",\"o\":[\"5\",\"6\",\"4\",\"3\"],\"a\":0,\"p\":5},{\"q\":\"à¦•à§‹à¦¨à¦Ÿà¦¿ parts of speech à¦¨à¦¯à¦¼?\",\"o\":[\"noun\",\"pronoun\",\"gerund\",\"verb\"],\"a\":2,\"p\":5},{\"q\":\"The name of one particular person, thing or place is called\",\"o\":[\"A collective noun\",\"A material noun\",\"A proper noun\",\"A common noun\"],\"a\":2,\"p\":5},{\"q\":\"What kind of noun is ‘Dhaka’?\",\"o\":[\"Proper\",\"Common\",\"Collective\",\"Material\"],\"a\":0,\"p\":5},{\"q\":\"The Padma isa river. Choose the correct parts of speech of the underlined word.\",\"o\":[\"Collectivenoun\",\"Pronoun\",\"Abstract noun\",\"Proper noun\"],\"a\":3,\"p\":5}]}];\nconst DEMO = (() => {\nlet cache = null;\nconst load = () => cache || (cache = store.get('demo8', null) || seed());\nconst save = d => { cache = d; store.set('demo8', d); };\nfunction seed() {\nconst now = Date.now();\nconst qs = [\n{ q: 'à¦ªà¦¾à¦¨à¦¿à¦° à¦°à¦¾à¦¸à¦¾à¦¯à¦¼à¦¨à¦¿à¦• à¦¸à¦‚à¦•à§‡à¦¤ à¦•à§‹à¦¨à¦Ÿà¦¿?', opts: ['H2O', 'CO2', 'NaCl', 'O2'], correct: 0, marks: 1, exp: 'à¦ªà¦¾à¦¨à¦¿à¦° à¦à¦• à¦…à¦£à§à¦¤à§‡ à§¨à¦Ÿà¦¿ à¦¹à¦¾à¦‡à¦¡à§à¦°à§‹à¦œà§‡à¦¨ à¦“ à§§à¦Ÿà¦¿ à¦…à¦•à§à¦¸à¦¿à¦œà§‡à¦¨ à¦ªà¦°à¦®à¦¾à¦£à§ à¦¥à¦¾à¦•à§‡, à¦¤à¦¾à¦‡ H2Oà¥¤' },\n{ q: 'à¦•à§‹à¦·à§‡à¦° à¦¶à¦•à§à¦¤à¦¿à¦˜à¦° (powerhouse) à¦¬à¦²à¦¾ à¦¹à¦¯à¦¼ à¦•à§‹à¦¨à¦Ÿà¦¿à¦•à§‡?', opts: ['Ribosome', 'Mitochondria', 'Golgi body', 'Nucleus'], correct: 1, marks: 1, exp: 'à¦®à¦¾à¦‡à¦Ÿà§‹à¦•à¦¨à§à¦¡à§à¦°à¦¿à¦¯à¦¼à¦¾à¦¤à§‡ à¦¶à§à¦¬à¦¸à¦¨à§‡à¦° à¦®à¦¾à¦§à§à¦¯à¦®à§‡ ATP à¦¤à§ˆà¦°à¦¿ à¦¹à¦¯à¦¼, à¦¤à¦¾à¦‡ à¦à¦•à§‡ à¦¶à¦•à§à¦¤à¦¿à¦˜à¦° à¦¬à¦²à§‡à¥¤' },\n{ q: 'à¦†à¦²à§‹à¦° à¦¬à§‡à¦— à¦¶à§‚à¦¨à§à¦¯ à¦®à¦¾à¦§à§à¦¯à¦®à§‡ à¦ªà§à¦°à¦¾à¦¯à¦¼ à¦•à¦¤?', opts: ['3 Ã— 10^5 m/s', '3 Ã— 10^6 m/s', '3 Ã— 10^8 m/s', '3 Ã— 10^10 m/s'], correct: 2, marks: 1 },\n{ q: 'pH 7 à¦à¦° à¦•à¦® à¦¹à¦²à§‡ à¦¦à§à¦°à¦¬à¦£à¦Ÿà¦¿ à¦•à§‡à¦®à¦¨?', opts: ['à¦…à¦®à§à¦²à§€à¦¯à¦¼', 'à¦•à§à¦·à¦¾à¦°à§€à¦¯à¦¼', 'à¦¨à¦¿à¦°à¦ªà§‡à¦•à§à¦·', 'à¦²à¦¬à¦£à¦¾à¦•à§à¦¤'], correct: 0, marks: 1 },\n{ q: 'à¦¸à¦¾à¦²à§‹à¦•à¦¸à¦‚à¦¶à§à¦²à§‡à¦·à¦£à§‡ à¦•à§‹à¦¨ à¦—à§à¦¯à¦¾à¦¸ à¦¶à§‹à¦·à¦¿à¦¤ à¦¹à¦¯à¦¼?', opts: ['O2', 'CO2', 'N2', 'H2'], correct: 1, marks: 1 },\n{ q: 'à¦¸à¦¾à¦²à§‹à¦•à¦¸à¦‚à¦¶à§à¦²à§‡à¦·à¦£ à¦•à§€? à¦¸à¦‚à¦•à§à¦·à§‡à¦ªà§‡ à¦¬à§à¦¯à¦¾à¦–à§à¦¯à¦¾ à¦•à¦°à§‹à¥¤', type: 'written', opts: [], correct: null, marks: 5, exp: 'à¦¸à¦¬à§à¦œ à¦‰à¦¦à§à¦­à¦¿à¦¦ à¦¸à§‚à¦°à§à¦¯à¦¾à¦²à§‹à¦•à§‡à¦° à¦‰à¦ªà¦¸à§à¦¥à¦¿à¦¤à¦¿à¦¤à§‡ à¦•à§à¦²à§‹à¦°à§‹à¦«à¦¿à¦²à§‡à¦° à¦¸à¦¾à¦¹à¦¾à¦¯à§à¦¯à§‡ CO2 à¦“ à¦ªà¦¾à¦¨à¦¿ à¦¥à§‡à¦•à§‡ à¦¶à¦°à§à¦•à¦°à¦¾ à¦¤à§ˆà¦°à¦¿ à¦•à¦°à§‡ à¦à¦¬à¦‚ O2 à¦¤à§à¦¯à¦¾à¦— à¦•à¦°à§‡à¥¤' }\n];\nconst d = { pw: '', site: { name: 'Nayem Shikh', role: 'Teacher', org: 'SSC & HSC science', about: 'Practice tests and model exams for my SSC and HSC students. Take the exam on time and check your result right after.', contact: '', phone: '01834995612', email: 'naeemislam1827@gmail.com', education: 'Computer Science and Engineering (CSE)\\nMawlana Bhashani Science and Technology University (MBSTU)', photo: '' },\npdfs: [{ id: 'p1', title: 'Chemistry Chapter 3: Mole concept', section: 'hsc', subj: 'chemistry', fileId: 'demo', size: 1843200, created: now, qs: qs.filter(q => q.type !== 'written').map(q => Object.assign({ exp: '' }, q)) },\n{ id: 'p2', title: 'BCS English Grammar note', section: 'bcs', subj: 'english', fileId: 'demo2', size: 512000, created: now, qs: [] }],\nstudents: [], blocked: [], requireProfile: false, aiOn: true, aiKey: '',\nexams: [{ id: 'demo01', title: 'Science model test 1', subject: 'Chapter 1-3', section: 'ssc', subj: 'chemistry', lock: true, minutes: 15, neg: 0.25, open: true, showResult: true, questions: qs, created: now }], results: [] };\nconst people = [['Nusrat Jahan', '101', [0,1,2,0,1], 'à¦¸à¦¬à§à¦œ à¦‰à¦¦à§à¦­à¦¿à¦¦ à¦¸à§‚à¦°à§à¦¯à§‡à¦° à¦†à¦²à§‹, CO2 à¦“ à¦ªà¦¾à¦¨à¦¿ à¦¬à§à¦¯à¦¬à¦¹à¦¾à¦° à¦•à¦°à§‡ à¦–à¦¾à¦¦à§à¦¯ (à¦—à§à¦²à§à¦•à§‹à¦œ) à¦¤à§ˆà¦°à¦¿ à¦•à¦°à§‡ à¦à¦¬à¦‚ O2 à¦¤à§à¦¯à¦¾à¦— à¦•à¦°à§‡à¥¤', 5],\n['Rahim Uddin', '102', [0,1,0,0,1], 'à¦‰à¦¦à§à¦­à¦¿à¦¦ à¦†à¦²à§‹ à¦¦à¦¿à¦¯à¦¼à§‡ à¦–à¦¾à¦¬à¦¾à¦° à¦¤à§ˆà¦°à¦¿ à¦•à¦°à§‡à¥¤', 3], ['Sadia Akter', '103', [0,3,2,0,0], 'Plants make food using sunlight, water and carbon dioxide.', null],\n['Tanvir Hasan', '104', [1,1,2,2,1], '', null], ['Mim Chowdhury', '105', [0,1,2,0,3], 'à¦¸à§‚à¦°à§à¦¯à¦¾à¦²à§‹à¦•à§‡à¦° à¦‰à¦ªà¦¸à§à¦¥à¦¿à¦¤à¦¿à¦¤à§‡ à¦•à§à¦²à§‹à¦°à§‹à¦«à¦¿à¦²à¦¯à§à¦•à§à¦¤ à¦•à§‹à¦·à§‡ à¦–à¦¾à¦¦à§à¦¯ à¦¤à§ˆà¦°à¦¿à¦° à¦ªà§à¦°à¦•à§à¦°à¦¿à¦¯à¦¼à¦¾à¥¤', 4]];\npeople.forEach(([n, r, a, w, m], i) => {\nconst auto = a.filter((x, k) => x === qs[k].correct).length, score = auto + (m || 0);\nd.results.push({ id: 'r' + i, time: now - (5 - i) * 600000, examId: 'demo01', name: n, roll: r, auto, score, total: 10, percent: score * 10, answers: a.concat([w]), manual: m == null ? {} : { 5: m }, checked: m != null, away: i === 3 ? 2 : 0 });\n});\nsave(d); return d;\n}\nconst strip = x => ({ id: x.id, title: x.title, subject: x.subject, minutes: x.minutes, count: x.questions.length, marks: totalMarks(x), neg: x.neg || 0, section: x.section || '', subj: x.subj || '', lock: x.lock !== false, chapter: x.chapter || '' });\nconst auth = pw => { const d = load(); if (!d.pw || pw !== d.pw) throw new Error('Wrong password.'); return d; };\nreturn {\ngramList: () => ({ ver: 'demo', name: 'Masters English Grammar', topics: GRAM_DEMO.map((t, i) => ({ id: t.id, n: t.n, title: t.title, bn: t.bn, pages: t.pages.length, from: t.pages[0].p, to: t.pages[t.pages.length - 1].p, qs: t.qs.length, book: i % 2 ? 'Need English Grammar' : 'Masters English Grammar' })) }),\ngramPage: (id, k) => { const t = GRAM_DEMO.find(x => x.id === id), pg = t.pages[k || 0]; return { k: k || 0, p: pg.p, b: pg.b, bn: null }; },\ngramQs: id => GRAM_DEMO.find(x => x.id === id).qs,\ngramBn: () => ({}), gramClean: () => { throw new Error('demo'); }, gramSrcSet: () => 13,\nstudyBeat: () => ({ total: 7200, today: 1800, totalMin: 120, todayMin: 30 }),\nstudyMates: () => ({ on: true, pings: [], list: [{ roll: '102', name: 'Monira', avatar: 'c.1.3.5.7.1.x.0', min: 599, todayMin: 90, studying: false, me: false }, { roll: '101', name: 'Afrin Mim', avatar: 'c.0.4.0.4.1.x.x', min: 458, todayMin: 62, studying: true, me: false }, { roll: 'ce42', name: 'Naeem', avatar: 'c.1.2.0.1.1.0.x', min: 120, todayMin: 30, studying: true, me: true }, { roll: '103', name: 'Prince', avatar: 'c.3.1.0.3.1.0.x', min: 33, todayMin: 0, studying: false, me: false }, { roll: '104', name: 'Zeba', avatar: 'c.2.5.4.5.0.x.3', min: 0, todayMin: 0, studying: false, me: false }] }),\nstudyPing: () => true,\ngramStatus: () => ({ ready: true, topics: 133, pages: 2045, qs: 11494, bnDone: 1215, running: true, src: 13, clean: true, books: [{ name: 'Masters English Grammar', topics: 59, pages: 1239 }, { name: 'Need English Grammar', topics: 74, pages: 806 }] }),\ngramImport: () => ({ topics: 2, pages: 4, qs: 10 }), gramBnAll: () => ({}), gramImportTopic: (pw, v, t) => ({ id: t.id, file: 'x' }), gramImportEnd: (pw, v, n, ts) => ({ topics: ts.length, pages: 0, qs: 0, books: 1 }),\ngbList: () => { const d = load(); return (d.books || []).map(b => { const qs = (d.qb || []).filter(q => q.book === b.id); return { id: b.id, title: b.title, section: b.section, subj: b.subj, count: qs.length, chapters: new Set(qs.map(q => q.subj + '|' + q.ch + '|' + q.chname)).size, parts: b.parts.map((p, i) => ({ name: p.n, size: p.s, done: (b.done || {})[i] || 0 })), created: b.created }; }); },\ngbQs: id => (load().qb || []).filter(q => q.book === id).map(q => ({ q: q.q, opts: q.opts, correct: q.correct, exp: q.exp, ch: q.ch, chname: q.chname, subj: q.subj })),\ngbSave: (pw, m) => { const d = auth(pw); d.books = d.books || []; if (!String(m.title || '').trim()) throw new Error('à¦¬à¦‡à¦¯à¦¼à§‡à¦° à¦¨à¦¾à¦® à¦²à¦¿à¦–à§à¦¨à¥¤'); let b = d.books.find(x => x.id === m.id); if (b) Object.assign(b, { title: m.title, section: m.section, subj: m.subj }); else { b = { id: 'b' + Date.now(), title: m.title, section: m.section, subj: m.subj, parts: [], done: {}, created: Date.now() }; d.books.push(b); } save(d); return b.id; },\ngbAddFolder: (pw, id, link) => { const d = auth(pw); const b = d.books.find(x => x.id === id); if (!/folders\\/[-\\w]{20,}|[-\\w]{25,}/.test(link)) throw new Error('à¦à¦Ÿà¦¾ Google Drive à¦«à§‹à¦²à§à¦¡à¦¾à¦°à§‡à¦° à¦²à¦¿à¦‚à¦• à¦¨à¦¾à¥¤'); for (let i = 1; i <= 3; i++) b.parts.push({ f: 'f' + i, n: 'part' + String(i).padStart(2, '0') + '.pdf', s: 11000000 }); b.done = {}; save(d); return { parts: b.parts.length, skipped: [] }; },\ngbAddPart: (pw, id, m) => { const d = auth(pw); const b = d.books.find(x => x.id === id); b.parts.push({ f: 'u' + Date.now(), n: m.name, s: Math.round(m.data.length * 0.75) }); save(d); return b.parts.length; },\ngbDelete: (pw, id) => { const d = auth(pw); d.books = d.books.filter(x => x.id !== id); d.qb = (d.qb || []).filter(q => q.book !== id); save(d); return true; },\ngbClearPart: (pw, id, i) => { const d = auth(pw); const b = d.books.find(x => x.id === id); d.qb = (d.qb || []).filter(q => !(q.book === id && q.src === 'book:' + i)); delete b.done[i]; save(d); return true; },\ngbPartAI: (pw, id, i, per) => { const d = auth(pw); if (!d.aiKey) throw new Error('à¦†à¦—à§‡ \"ðŸ¤– AI\" à¦Ÿà§à¦¯à¦¾à¦¬à§‡ Gemini key à¦¦à¦¿à¦¨à¥¤'); const b = d.books.find(x => x.id === id); d.qb = d.qb || []; let n = 0; const chs = []; [1, 2].forEach(k => { const ch = i * 2 + k, name = 'à¦¡à§‡à¦®à§‹ à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼ ' + ch, sj = b.subj && b.subj !== 'mixed' ? b.subj : (k === 1 ? 'physics' : 'chemistry'); chs.push(ch + '. ' + name); for (let j = 0; j < Math.min(per || 8, 4); j++) { d.qb.push({ id: Math.random().toString(36).slice(2, 10), section: b.section, subj: sj, ch: String(ch), board: '', year: '', q: name + ' à¦à¦° à¦ªà§à¦°à¦¶à§à¦¨ ' + (j + 1) + '?', opts: ['à¦•', 'à¦–', 'à¦—', 'à¦˜'], correct: j % 4, exp: 'à¦¡à§‡à¦®à§‹ à¦¬à§à¦¯à¦¾à¦–à§à¦¯à¦¾', src: 'book:' + i, book: id, chname: name }); n++; } }); b.done[i] = (b.done[i] || 0) + n; save(d); return { added: n, chapters: chs }; },\nqbCounts: () => { const d = load(), c = {}; (d.qb || []).forEach(q => { const k = q.section + '|' + q.subj; c[k] = (c[k] || 0) + 1; }); (d.pdfs || []).forEach(p => { if ((p.qs || []).length) { const k = p.section + '|' + p.subj; c[k] = (c[k] || 0) + p.qs.length; } }); return c; },\nqbList: (sec, sub) => { const d = load(); if (d.flags && d.flags.qbOn === false) throw new Error('à¦ªà§à¦°à¦¶à§à¦¨ à¦¬à§à¦¯à¦¾à¦‚à¦• à¦à¦–à¦¨ à¦¬à¦¨à§à¦§ à¦†à¦›à§‡à¥¤'); const own = (d.qb || []).filter(q => (!sec || q.section === sec) && (!sub || q.subj === sub)).map(q => q.book ? Object.assign({}, q, { src: 'book', from: ((d.books || []).find(b => b.id === q.book) || {}).title + ' Â· ' + q.chname }) : q), seen = new Set(own.map(q => q.q.trim())); return own.concat([].concat(...(d.pdfs || []).filter(p => (!sec || p.section === sec) && (!sub || p.subj === sub)).map(p => (p.qs || []).map((q, i) => ({ id: 'p:' + p.id + ':' + i, section: p.section, subj: p.subj, ch: (examChap(p) || {}).n != null ? String(examChap(p).n) : '', board: '', year: '', q: q.q, opts: q.opts, correct: q.correct, exp: q.exp || '', src: 'pdf', from: p.title })))).filter(q => !seen.has(q.q.trim()))); },\nqbAdd: (pw, m, qs) => { const d = auth(pw); d.qb = d.qb || []; const ok = (qs || []).filter(q => q.q && (q.opts || []).length >= 2); if (!ok.length) throw new Error('à¦•à§‹à¦¨à§‹ à¦¸à¦
à¦¿à¦• MCQ à¦ªà¦¾à¦“à¦¯à¦¼à¦¾ à¦¯à¦¾à¦¯à¦¼à¦¨à¦¿à¥¤'); const mc = /^\\d{1,2}$/.test(String(m.chapter || '')) ? String(m.chapter) : ''; const norm = s => String(s || '').replace(/[à§¦-à§¯]/g, x => 'à§¦à§§à§¨à§©à§ªà§«à§¬à§­à§®à§¯'.indexOf(x)).toLowerCase().replace(/[^a-z0-9à¦€-à§¿]+/g, '').slice(0, 160); const seen = {}; d.qb.forEach(r => seen[norm(r.q)] = 1); let added = 0; ok.forEach(q => { const fp = norm(q.q); if (!fp || seen[fp]) return; seen[fp] = 1; let qc = /^\\d{1,2}$/.test(String(q.ch || '')) ? String(q.ch) : ''; if (!qc) { const mm = norm(q.q) && String(q.q).replace(/[à§¦-à§¯]/g, x => 'à§¦à§§à§¨à§©à§ªà§«à§¬à§­à§®à§¯'.indexOf(x)).match(/(?:chapter|chap|ch|unit|lesson|à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼|à¦…à¦ƒ|à¦ªà¦¾à¦
)\\s*[-:.#]?\\s*(\\d{1,2})/i); qc = mm ? String(Number(mm[1])) : ''; } d.qb.push({ id: Math.random().toString(36).slice(2, 10), section: m.section || '', subj: m.subj || '', ch: qc || mc, board: m.board || '', year: m.year || '', q: q.q, opts: q.opts, correct: Number(q.correct) || 0, exp: q.exp || '', src: m.src || 'teacher' }); added++; }); save(d); return { added, skipped: ok.length - added }; },\nqbDelete: (pw, ids) => { const d = auth(pw); const n = (d.qb || []).length; d.qb = (d.qb || []).filter(q => !ids.includes(q.id)); save(d); return n - d.qb.length; },\nqbFromPdf: (pw, id, m) => { const p = (load().pdfs || []).find(x => x.id === id); if (!p || !(p.qs || []).length) throw new Error('à¦à¦‡ PDF à¦ à¦à¦–à¦¨à§‹ à¦ªà§à¦°à¦¶à§à¦¨ à¦¨à§‡à¦‡à¥¤'); return DEMO.qbAdd(pw, Object.assign({ section: p.section, subj: p.subj, src: 'pdf' }, m, { chapter: m.chapter || ((examChap(p) || {}).n != null ? String(examChap(p).n) : '') }), p.qs); },\nqbAI: (pw, m) => DEMO.qbAdd(pw, Object.assign({}, m, { src: 'ai' }), DEMO.aiMakeQuestions(pw, { topic: m.topic || (m.subjLabel + ' ' + (m.chapter ? 'à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼ ' + m.chapter : '')), n: m.n })),\nlistPdfs: () => (load().pdfs || []).map(p => ({ id: p.id, title: p.title, section: p.section, subj: p.subj, fileId: p.fileId, size: p.size, created: p.created, qcount: (p.qs || []).length, chapter: p.chapter || '' })),\ngetPdfQuestions: id => { const p = (load().pdfs || []).find(x => x.id === id); if (!p) throw new Error('PDF not found.'); if (!(p.qs || []).length) throw new Error('à¦à¦‡ PDF à¦à¦° à¦œà¦¨à§à¦¯ à¦à¦–à¦¨à§‹ à¦ªà§à¦°à¦¶à§à¦¨ à¦¤à§ˆà¦°à¦¿ à¦¹à¦¯à¦¼à¦¨à¦¿à¥¤ à¦¶à¦¿à¦•à§à¦·à¦•à¦•à§‡ à¦¬à¦²à§‹à¥¤'); return { pdf: p, questions: p.qs }; },\nuploadPdf: (pw, m) => { const d = auth(pw); d.pdfs = d.pdfs || []; d.pdfs.unshift({ id: 'p' + Date.now(), title: m.title || m.name, section: m.section, subj: m.subj, chapter: m.chapter || '', fileId: 'demo', size: Math.round(m.data.length * 0.75), created: Date.now(), qs: [] }); save(d); return d.pdfs[0].id; },\naddPdfLink: (pw, m) => { const d = auth(pw); if (!/[-\\w]{25,}/.test(m.link)) throw new Error('This is not a Google Drive link.'); d.pdfs.unshift({ id: 'p' + Date.now(), title: m.title || 'PDF', section: m.section, subj: m.subj, fileId: m.link.match(/[-\\w]{25,}/)[0], size: 0, created: Date.now(), qs: [] }); save(d); return true; },\nsetPdfMeta: (pw, id, m) => { const d = auth(pw); const p = d.pdfs.find(x => x.id === id); Object.assign(p, { title: m.title || p.title, section: m.section || p.section, subj: m.subj || p.subj }); if ('chapter' in m) p.chapter = m.chapter; save(d); return true; },\ndeletePdf: (pw, id) => { const d = auth(pw); d.pdfs = d.pdfs.filter(p => p.id !== id); save(d); return true; },\ngenPdfQuestions: (pw, id, n, append) => { const d = auth(pw); const p = d.pdfs.find(x => x.id === id); if (!d.aiKey) throw new Error('AI is not set up yet. Ask your teacher.'); const add = Array.from({ length: Math.min(n, 12) }, (_, i) => ({ q: 'à¦¡à§‡à¦®à§‹ à¦ªà§à¦°à¦¶à§à¦¨ ' + (i + 1) + ': ' + p.title + ' à¦¥à§‡à¦•à§‡?', opts: ['à¦‰à¦¤à§à¦¤à¦° à¦•', 'à¦‰à¦¤à§à¦¤à¦° à¦–', 'à¦‰à¦¤à§à¦¤à¦° à¦—', 'à¦‰à¦¤à§à¦¤à¦° à¦˜'], correct: i % 4, exp: 'à¦¡à§‡à¦®à§‹ à¦¬à§à¦¯à¦¾à¦–à§à¦¯à¦¾à¥¤', type: 'mcq', marks: 1 })); p.qs = (append ? p.qs : []).concat(add); save(d); return { added: add.length, total: p.qs.length, questions: p.qs, fresh: add, subj: p.subj || '', chapter: p.chapter || '' }; },\nsaveNotices: (pw, list) => { const d = auth(pw); d.site.notices = list; save(d); return list; },\ngetMerit: (id, roll) => { const d = load(); const x = d.exams.find(e => e.id === id); if (!x || !x.showResult) return { top: [], rank: 0, of: 0 }; roll = String(roll || '').toLowerCase(); const all = d.results.filter(r => r.examId === id && r.checked).sort((a, b) => b.score - a.score || a.time - b.time); const mine = all.find(r => r.roll.toLowerCase() === roll); return { top: all.slice(0, 10).map(r => ({ name: r.name, score: r.score, total: r.total, percent: r.percent, me: !!roll && r.roll.toLowerCase() === roll })), rank: mine ? 1 + all.filter(r => r.score > mine.score).length : 0, of: all.length }; },\nlistCourses: () => { const d = load(); return (d.courses || []).filter(c => c.open).map(c => { const n = {}, subs = new Set(); c.items.forEach(it => { n[it.type] = (n[it.type] || 0) + 1; if (it.subj) subs.add(it.subj); }); return { id: c.id, title: c.title, section: c.section, subj: c.subj, desc: c.desc, free: !!c.free, count: c.items.length, n, subs: [...subs] }; }).reverse(); },\ngetCourse: (id, roll, token, code) => { const d = load(); const c = (d.courses || []).find(x => x.id === id && x.open); if (!c) throw new Error('à¦•à§‹à¦°à§à¦¸à¦Ÿà¦¿ à¦ªà¦¾à¦“à¦¯à¦¼à¦¾ à¦¯à¦¾à¦¯à¦¼à¦¨à¦¿ à¦¬à¦¾ à¦¬à¦¨à§à¦§ à¦†à¦›à§‡à¥¤'); const key = String(roll || '').toLowerCase(); c.allowed = c.allowed || [];\nif (!c.free) { if (!key) throw new Error('LOCKED'); if (!c.allowed.includes(key)) { code = String(code || '').trim().toUpperCase(); if (!code) throw new Error('LOCKED'); if (code !== String(c.code || '').toUpperCase()) throw new Error('à¦•à§‹à¦¡à¦Ÿà¦¿ à¦­à§à¦²à¥¤ à¦¶à¦¿à¦•à§à¦·à¦•à§‡à¦° à¦•à¦¾à¦› à¦¥à§‡à¦•à§‡ à¦¸à¦
à¦¿à¦• à¦•à§‹à¦¡ à¦¨à¦¾à¦“à¥¤'); c.allowed.push(key); save(d); } }\nreturn { id: c.id, title: c.title, section: c.section, subj: c.subj, desc: c.desc, items: c.items.map(it => { const o = Object.assign({}, it); if (it.type === 'exam') { const x = d.exams.find(e => e.id === it.examId); o.title = o.title || (x ? x.title : 'Exam'); o.ready = !!(x && x.open); o.count = x ? x.questions.length : 0; o.minutes = x ? x.minutes : 0; } if (it.type === 'pdf') { const p = (d.pdfs || []).find(e => e.id === it.pdfId); o.title = o.title || (p ? p.title : 'PDF'); o.fileId = p ? p.fileId : ''; o.ready = !!p; } return o; }) }; },\nsaveCourse: (pw, c) => { const d = auth(pw); if (!String(c.title || '').trim()) throw new Error('à¦•à§‹à¦°à§à¦¸à§‡à¦° à¦¨à¦¾à¦® à¦²à¦¿à¦–à§à¦¨à¥¤'); d.courses = d.courses || []; let o = d.courses.find(x => x.id === c.id); const v = { title: c.title.trim(), section: c.section || '', subj: c.subj || '', desc: c.desc || '', open: !!c.open, free: !!c.free, code: String(c.code || '').toUpperCase() || Math.random().toString(36).slice(2, 8).toUpperCase(), allowed: c.allowed || (o ? o.allowed : []) || [], items: c.items || [] }; if (o) Object.assign(o, v); else { o = Object.assign({ id: 'c' + Date.now(), created: Date.now() }, v); d.courses.push(o); } save(d); return o.id; },\ndeleteCourse: (pw, id) => { const d = auth(pw); d.courses = (d.courses || []).filter(c => c.id !== id); save(d); return true; },\nguardianView: (roll, pin) => { const s = (load().students || []).find(x => x.roll.toLowerCase() === String(roll).trim().toLowerCase()); if (!s || s.pin !== pin) throw new Error('à¦°à§‹à¦² à¦¬à¦¾ PIN à¦­à§à¦²à¥¤ Student à¦à¦° à¦ªà§à¦°à§‹à¦«à¦¾à¦‡à¦²à§‡à¦° à¦°à§‹à¦² à¦†à¦° PIN à¦¦à¦¿à¦¨à¥¤'); const o = Object.assign({}, s); delete o.pin; return { student: o, results: DEMO.getMyResults(s.roll, 'tk_' + s.roll + s.pin) }; },\nenglishAI: (kind, topic, level) => { const d = load(); if (!d.aiKey) throw new Error('AI à¦à¦–à¦¨ à¦šà¦¾à¦²à§ à¦¨à§‡à¦‡à¥¤ à¦¶à¦¿à¦•à§à¦·à¦•à¦•à§‡ à¦¬à¦²à§‹à¥¤'); if (kind === 'lines') return { lines: String(topic).split(/(?<=[.!?])\\s+/).filter(Boolean).slice(0, 20).map(en => ({ en, pron: '(à¦¡à§‡à¦®à§‹ à¦‰à¦šà§à¦šà¦¾à¦°à¦£) ' + en.split(' ').slice(0, 3).join(' '), bn: '(à¦¡à§‡à¦®à§‹ à¦…à¦¨à§à¦¬à¦¾à¦¦) ' + en })), words: [{ w: 'education', pron: 'à¦à¦¡à§à¦•à§‡à¦¶à¦¨', bn: 'à¦¶à¦¿à¦•à§à¦·à¦¾' }] }; if (kind === 'check') { const o = JSON.parse(topic); return { score: 7, praise: 'à¦­à¦¾à¦²à§‹ à¦šà§‡à¦·à§à¦Ÿà¦¾! (à¦¡à§‡à¦®à§‹)', corrected: o.text.replace(/\\bgo\\b/, 'went'), better: 'Yesterday I went to school and met my friend.', tips: 'Past time à¦¹à¦²à§‡ verb à¦à¦° past form à¦²à§‡à¦–à§‹à¥¤', mistakes: [{ wrong: 'go', right: 'went', why: 'Yesterday à¦¥à¦¾à¦•à¦¾à¦¯à¦¼ past tense à¦¹à¦¬à§‡à¥¤' }] }; } if (kind === 'quiz') return [0, 1, 2, 3, 4, 5].map(i => ({ q: 'Demo (' + topic + ') ' + (i + 1) + ': He ___ to school every day.', opts: ['go', 'goes', 'going', 'gone'], correct: 1, exp: 'Present indefinite, third person singular à¦¹à¦²à§‡ verb à¦à¦° à¦¸à¦¾à¦¥à§‡ s/es à¦¯à§‹à¦— à¦¹à¦¯à¦¼à¥¤', type: 'mcq', marks: 1 })); return { title: 'The Kind Boy (demo)', titleBn: 'à¦¦à¦¯à¦¼à¦¾à¦²à§ à¦›à§‡à¦²à§‡', moral: 'à¦¦à¦¯à¦¼à¦¾ à¦¸à¦¬à¦¸à¦®à¦¯à¦¼ à¦«à¦¿à¦°à§‡ à¦†à¦¸à§‡à¥¤', lines: [{ en: 'Rafi lived in a small village.', bn: 'à¦°à¦¾à¦«à¦¿ à¦à¦•à¦Ÿà¦¿ à¦›à§‹à¦Ÿ à¦—à§à¦°à¦¾à¦®à§‡ à¦¥à¦¾à¦•à¦¤à¥¤' }, { en: 'Every morning he fed the birds.', bn: 'à¦ªà§à¦°à¦¤à¦¿à¦¦à¦¿à¦¨ à¦¸à¦•à¦¾à¦²à§‡ à¦¸à§‡ à¦ªà¦¾à¦–à¦¿à¦¦à§‡à¦° à¦–à¦¾à¦“à¦¯à¦¼à¦¾à¦¤à¥¤' }, { en: 'One day a bird brought him a seed.', bn: 'à¦à¦•à¦¦à¦¿à¦¨ à¦à¦•à¦Ÿà¦¿ à¦ªà¦¾à¦–à¦¿ à¦¤à¦¾à¦•à§‡ à¦à¦•à¦Ÿà¦¿ à¦¬à§€à¦œ à¦à¦¨à§‡ à¦¦à¦¿à¦²à¥¤' }], words: [{ w: 'village', bn: 'à¦—à§à¦°à¦¾à¦®' }, { w: 'seed', bn: 'à¦¬à§€à¦œ' }] }; },\naiMakeQuestions: (pw, o) => { const d = auth(pw); if (!d.aiKey) throw new Error('AI is not set up yet. Ask your teacher.'); return Array.from({ length: Math.min(Number(o.n) || 10, 10) }, (_, i) => ({ q: 'à¦¡à§‡à¦®à§‹ AI à¦ªà§à¦°à¦¶à§à¦¨ ' + (i + 1) + ': ' + o.topic, opts: ['à¦•', 'à¦–', 'à¦—', 'à¦˜'], correct: i % 4, exp: 'à¦¡à§‡à¦®à§‹ à¦¬à§à¦¯à¦¾à¦–à§à¦¯à¦¾à¥¤', type: 'mcq', marks: 1 })); },\nbookToc: id => { if (!load().aiKey) throw new Error('AI à¦à¦–à¦¨ à¦šà¦¾à¦²à§ à¦¨à§‡à¦‡à¥¤ à¦¶à¦¿à¦•à§à¦·à¦•à¦•à§‡ à¦¬à¦²à§‹à¥¤'); return [{ n: '1', title: 'A Good Friend' }, { n: '2', title: 'My Village' }, { n: '3', title: 'The Rain' }, { n: '4', title: 'Our School' }]; },\nbookLesson: (id, n, part) => { if (!load().aiKey) throw new Error('AI à¦à¦–à¦¨ à¦šà¦¾à¦²à§ à¦¨à§‡à¦‡à¥¤ à¦¶à¦¿à¦•à§à¦·à¦•à¦•à§‡ à¦¬à¦²à§‹à¥¤'); const L = [['I live in a small village.', 'à¦†à¦‡ à¦²à¦¿à¦­ à¦‡à¦¨ à¦† à¦¸à§à¦®à¦² à¦­à¦¿à¦²à§‡à¦œà¥¤', 'à¦†à¦®à¦¿ à¦à¦•à¦Ÿà¦¾ à¦›à§‹à¦Ÿ à¦—à§à¦°à¦¾à¦®à§‡ à¦¥à¦¾à¦•à¦¿à¥¤'], ['There is a river near my house.', 'à¦¦à§‡à¦¯à¦¼à¦¾à¦° à¦‡à¦œ à¦† à¦°à¦¿à¦­à¦¾à¦° à¦¨à¦¿à¦¯à¦¼à¦¾à¦° à¦®à¦¾à¦‡ à¦¹à¦¾à¦‰à¦¸à¥¤', 'à¦†à¦®à¦¾à¦° à¦¬à¦¾à¦¡à¦¼à¦¿à¦° à¦•à¦¾à¦›à§‡ à¦à¦•à¦Ÿà¦¾ à¦¨à¦¦à§€ à¦†à¦›à§‡à¥¤'], ['People here are very kind.', 'à¦ªà¦¿à¦ªà¦² à¦¹à¦¿à¦¯à¦¼à¦¾à¦° à¦†à¦° à¦­à§‡à¦°à¦¿ à¦•à¦¾à¦‡à¦¨à§à¦¡à¥¤', 'à¦à¦–à¦¾à¦¨à§‡à¦° à¦®à¦¾à¦¨à§à¦· à¦–à§à¦¬ à¦¦à¦¯à¦¼à¦¾à¦²à§à¥¤']]; return { title: 'Demo lesson ' + n, part, more: part < 2, lines: L.map(([en, pron, bn]) => ({ en: part > 1 ? en.replace('.', ' (part ' + part + ').') : en, pron, bn })) }; },\nmemoryAI: q => { if (!load().aiKey) throw new Error('AI à¦à¦–à¦¨ à¦šà¦¾à¦²à§ à¦¨à§‡à¦‡à¥¤ à¦¶à¦¿à¦•à§à¦·à¦•à¦•à§‡ à¦¬à¦²à§‹à¥¤'); return { title: 'à¦°à¦‚à¦§à¦¨à§à¦° à§­ à¦°à¦‚ (à¦¡à§‡à¦®à§‹)', points: ['à¦¬à§‡à¦—à§à¦¨à¦¿, à¦¨à§€à¦², à¦†à¦¸à¦®à¦¾à¦¨à¦¿, à¦¸à¦¬à§à¦œ, à¦¹à¦²à§à¦¦, à¦•à¦®à¦²à¦¾, à¦²à¦¾à¦²'], rhymes: [{ lines: [{ l: 'à¦¬à§‡à¦¨à§€à¦†à¦¸à¦¹à¦•à¦²à¦¾, à¦°à¦‚à¦§à¦¨à§ à¦–à§‡à¦²à¦¾', why: 'à¦¬à§‡-à¦¨à§€-à¦†-à¦¸-à¦¹-à¦•-à¦²à¦¾ = à§­ à¦°à¦™à§‡à¦° à¦•à§à¦°à¦®' }, { l: 'à¦¬à§‡à¦—à§à¦¨à¦¿ à¦¥à§‡à¦•à§‡ à¦²à¦¾à¦²à§‡, à¦†à¦•à¦¾à¦¶ à¦¸à¦¾à¦œà§‡ à¦¤à¦¾à¦²à§‡', why: 'à¦¶à§à¦°à§ à¦¬à§‡à¦—à§à¦¨à¦¿, à¦¶à§‡à¦· à¦²à¦¾à¦²' }], meaning: 'à¦°à¦‚à¦§à¦¨à§à¦° à¦°à¦™à§‡à¦° à¦•à§à¦°à¦®' }], codes: [{ code: 'VIBGYOR', stands: 'Violet, Indigo, Blue, Green, Yellow, Orange, Red' }], tricks: ['à¦†à¦•à¦¾à¦¶à§‡ à¦°à¦‚à¦§à¦¨à§ à¦•à¦²à§à¦ªà¦¨à¦¾ à¦•à¦°à§‹, à¦¨à¦¿à¦š à¦¥à§‡à¦•à§‡ à¦¬à§‡à¦—à§à¦¨à¦¿à¥¤'], story: 'à¦¬à§‡à¦¨à§€ à¦†à¦ªà¦¾ à¦¸à¦¬à§à¦œ à¦¹à¦²à§à¦¦ à¦•à¦®à¦²à¦¾ à¦²à¦¾à¦² à¦œà¦¾à¦®à¦¾ à¦ªà¦°à§‡â€¦' }; },\napproveStudents: (pw, rolls, yes) => { const d = auth(pw); const set = new Set((rolls || []).map(r => String(r).toLowerCase())); (d.students || []).forEach(s => { if (set.has(s.roll.toLowerCase())) s.status = yes ? 'ok' : 'rejected'; }); save(d); return set.size; },\nfastSiteFile: pw => { auth(pw); return { url: '#demo-only' }; },\nstudentPdfAI: (b64, name, focus, r, t, mode, txt) => { if (!load().aiKey) throw new Error('AI à¦à¦–à¦¨ à¦šà¦¾à¦²à§ à¦¨à§‡à¦‡à¥¤ à¦¶à¦¿à¦•à§à¦·à¦•à¦•à§‡ à¦¬à¦²à§‹à¥¤'); const all = { title: String(name).replace(/\\.pdf$/i, '') + ' (à¦¡à§‡à¦®à§‹)', summary: 'à¦à¦Ÿà¦¾ à¦¡à§‡à¦®à§‹ à¦¸à¦¾à¦°à¦¾à¦‚à¦¶à¥¤ à¦†à¦¸à¦² à¦¸à¦¾à¦‡à¦Ÿà§‡ AI à¦ªà§à¦°à§‹ PDF à¦ªà¦¡à¦¼à§‡ à¦²à¦¿à¦–à¦¬à§‡à¥¤', topics: [{ t: 'à¦¸à¦¾à¦²à§‹à¦•à¦¸à¦‚à¦¶à§à¦²à§‡à¦·à¦£', why: 'à¦ªà§à¦°à¦¤à¦¿ à¦¬à¦›à¦° à¦¸à¦‚à¦œà§à¦žà¦¾ à¦†à¦¸à§‡' }, { t: 'à¦®à¦¾à¦‡à¦Ÿà§‹à¦•à¦¨à§à¦¡à§à¦°à¦¿à¦¯à¦¼à¦¾', why: 'à¦¶à¦•à§à¦¤à¦¿à¦˜à¦° à¦•à§‡à¦¨, à¦¤à¦¾ à¦®à¦¨à§‡ à¦°à¦¾à¦–à§‹' }], important: [{ q: 'à¦¸à¦¾à¦²à§‹à¦•à¦¸à¦‚à¦¶à§à¦²à§‡à¦·à¦£ à¦•à§€?', a: '**à¦¸à¦‚à¦œà§à¦žà¦¾:** à¦¸à¦¬à§à¦œ à¦‰à¦¦à§à¦­à¦¿à¦¦ à¦¸à§‚à¦°à§à¦¯à¦¾à¦²à§‹à¦•à§‡ CO2 à¦“ à¦ªà¦¾à¦¨à¦¿ à¦¥à§‡à¦•à§‡ à¦–à¦¾à¦¦à§à¦¯ à¦¤à§ˆà¦°à¦¿ à¦•à¦°à§‡à¥¤\\n1. à¦•à§à¦²à§‹à¦°à§‹à¦«à¦¿à¦² à¦²à¦¾à¦—à§‡\\n2. O2 à¦¬à§‡à¦° à¦¹à¦¯à¦¼', kind: 'à¦¸à¦‚à¦œà§à¦žà¦¾' }, { q: 'à¦®à¦¾à¦‡à¦Ÿà§‹à¦•à¦¨à§à¦¡à§à¦°à¦¿à¦¯à¦¼à¦¾à¦•à§‡ à¦¶à¦•à§à¦¤à¦¿à¦˜à¦° à¦¬à¦²à¦¾ à¦¹à¦¯à¦¼ à¦•à§‡à¦¨?', a: 'à¦•à¦¾à¦°à¦£ à¦à¦–à¦¾à¦¨à§‡ à¦¶à§à¦¬à¦¸à¦¨à§‡ ATP à¦¤à§ˆà¦°à¦¿ à¦¹à¦¯à¦¼à¥¤', kind: 'à¦¸à¦‚à¦•à§à¦·à¦¿à¦ªà§à¦¤' }], mcq: [{ q: 'à¦ªà¦¾à¦¨à¦¿à¦° à¦¸à¦‚à¦•à§‡à¦¤?', opts: ['H2O', 'CO2', 'O2', 'NaCl'], correct: 0, exp: 'H2O' }, { q: 'à¦•à§‹à¦·à§‡à¦° à¦¶à¦•à§à¦¤à¦¿à¦˜à¦°?', opts: ['Ribosome', 'Mitochondria', 'Nucleus', 'Golgi'], correct: 1, exp: 'Mitochondria' }] }; if (mode === 'qa') return { important: all.important }; if (mode === 'quick') { delete all.important; } return all; },\nsendMarkSheets: (pw, rolls) => { const d = auth(pw); const out = { sent: [], noEmail: [], noResult: [], failed: [], quota: 100 }; (rolls || []).forEach(k => { const s = (d.students || []).find(x => x.roll.toLowerCase() === String(k).toLowerCase()); if (s && s.gemail) out.sent.push({ roll: k, name: s.name, to: s.gemail }); else out.noEmail.push({ roll: k }); }); return out; },\nsendGuardian: (pw, id) => { const d = auth(pw); const r = d.results.find(x => x.id === id); const s = (d.students || []).find(x => x.roll.toLowerCase() === String(r.roll).toLowerCase()); if (!s || !s.gemail) throw new Error('à¦à¦‡ student à¦à¦° à¦ªà§à¦°à§‹à¦«à¦¾à¦‡à¦²à§‡ à¦…à¦­à¦¿à¦­à¦¾à¦¬à¦•à§‡à¦° à¦‡à¦®à§‡à¦‡à¦² à¦¨à§‡à¦‡à¥¤ WhatsApp/SMS à¦¬à¦¾à¦Ÿà¦¨ à¦¬à§à¦¯à¦¬à¦¹à¦¾à¦° à¦•à¦°à§à¦¨à¥¤'); return s.gemail; },\nsetNote: (pw, id, t) => { const d = auth(pw); const r = d.results.find(x => x.id === id); if (!r) throw new Error('Result not found.'); r.note = t; save(d); return true; },\ngenPdfForStudent: (id, roll, token, more, focus) => { const d = load(); if (!d.aiKey) throw new Error('AI à¦à¦–à¦¨ à¦šà¦¾à¦²à§ à¦¨à§‡à¦‡à¥¤ à¦¶à¦¿à¦•à§à¦·à¦•à¦•à§‡ à¦¬à¦²à§‹à¥¤'); const p0 = d.pdfs.find(x => x.id === id); const keep = (!!more || !!focus) && p0.qs && p0.qs.length > 0; const r = DEMO.genPdfQuestions(d.pw, id, 10, keep); const fresh = focus ? r.questions.slice(-r.added).map(q => Object.assign({}, q, { q: q.q + ' [' + focus + ']' })) : null; return { added: r.added, total: r.total, fresh }; },\nsetPdfQuestions: (pw, id, qs) => { const d = auth(pw); d.pdfs.find(x => x.id === id).qs = qs; save(d); return qs.length; },\ngetSite: () => { const d = load(); return Object.assign({}, d.site, { flags: d.flags || {}, aiOn: d.aiOn !== false && !!d.aiKey, requireProfile: !!d.requireProfile }); },\ncheckStudent: (roll, token) => { const d = load(); roll = String(roll || '').trim(); if ((d.blocked || []).includes(roll.toLowerCase())) return { ok: true, blocked: true, status: 'blocked', name: '' };\nconst s = (d.students || []).find(x => x.roll.toLowerCase() === roll.toLowerCase()); const ok = s && token === 'tk_' + s.roll + s.pin;\nif (!ok && d.requireProfile) throw new Error('Only registered students can take exams. Make your profile (roll + PIN) first, or log in to it.'); return { ok: true, name: ok ? s.name : '', status: ok && (d.flags || {}).approval ? (s.status || 'ok') : 'ok' }; },\nsetBlocked: (pw, roll, on) => { const d = auth(pw); roll = String(roll).trim().toLowerCase(); d.blocked = (d.blocked || []).filter(r => r !== roll); if (on) d.blocked.push(roll); save(d); return d.blocked; },\nsetAccess: (pw, o) => { const d = auth(pw); if ('requireProfile' in o) d.requireProfile = !!o.requireProfile; if ('aiOn' in o) d.aiOn = !!o.aiOn; d.flags = d.flags || {}; ['approval', 'qbOn', 'pdfOn', 'autoExp', 'stuGen', 'aiChat', 'profiles', 'sections', 'autoGuard', 'courseOn', 'engOn', 'studyOn', 'guardOn', 'homeChat', 'matesOn'].forEach(k => { if (k in o) d.flags[k] = o[k]; }); save(d); return true; },\nautoExplain: (id, idx) => { const d = load(); const x = d.exams.find(e => e.id === id); const out = {}; if (!d.aiKey) return out; idx.forEach(i => { const q = x.questions[i]; if (!q.exp) q.exp = '(à¦¡à§‡à¦®à§‹ AI à¦¬à§à¦¯à¦¾à¦–à§à¦¯à¦¾) à¦¸à¦
à¦¿à¦• à¦‰à¦¤à§à¦¤à¦° ' + LETTERS[q.correct] + '. ' + q.opts[q.correct] + ', à¦•à¦¾à¦°à¦£â€¦'; out[i] = q.exp; }); save(d); return out; },\nsetAIKey: (pw, k) => { const d = auth(pw); d.aiKey = k; save(d); return !!k; },\ntestAI: pw => { auth(pw); return 'à¦†à¦¸à¦¸à¦¾à¦²à¦¾à¦®à§ à¦†à¦²à¦¾à¦‡à¦•à§à¦®, à¦¸à§à¦¯à¦¾à¦°! (demo)'; },\nping: () => true,\naskAI: (q, h, roll, token) => { const d = load(); if (!d.aiKey || d.aiOn === false) throw new Error('AI is not set up yet. Ask your teacher.'); if (roll) DEMO.checkStudent(roll, token); return '**à¦¡à§‡à¦®à§‹ à¦‰à¦¤à§à¦¤à¦°:** à¦†à¦¸à¦² à¦¸à¦¾à¦‡à¦Ÿà§‡ à¦à¦–à¦¾à¦¨à§‡ Gemini AI à¦‰à¦¤à§à¦¤à¦° à¦¦à§‡à¦¬à§‡à¥¤\\n\\nà¦¤à§‹à¦®à¦¾à¦° à¦ªà§à¦°à¦¶à§à¦¨: ' + q.slice(0, 200) + '\\n\\n* à¦§à¦¾à¦ª à§§: à¦ªà§à¦°à¦¶à§à¦¨à¦Ÿà¦¾ à¦¬à§à¦à§‹\\n* à¦§à¦¾à¦ª à§¨: à¦¸à§‚à¦¤à§à¦° à¦²à§‡à¦–à§‹'; },\nsaveSite: (pw, site) => { const d = auth(pw); d.site = Object.assign({}, site, { photo: d.site.photo || '' }); save(d); return d.site; },\nsavePhoto: (pw, url) => { const d = auth(pw); d.site.photo = url || ''; save(d); return url; },\nsaveProfile: p => { const d = load(); d.students = d.students || []; const roll = String(p.roll || '').trim(); if (!p.name || !roll) throw new Error('Name and roll are required.'); if (String(p.pin || '').length < 4) throw new Error('PIN must be at least 4 digits/letters.');\nlet s = d.students.find(x => x.roll.toLowerCase() === roll.toLowerCase()); if (s && s.pin !== (p.oldPin || p.pin)) throw new Error('Roll ' + roll + ' already has a profile. Use the correct PIN, or ask your teacher.');\nconst v = { roll, name: p.name, cls: p.cls || '', school: p.school || '', phone: p.phone || '', gname: p.gname || '', gphone: p.gphone || '', gemail: p.gemail || '', pin: p.pin, created: s ? s.created : Date.now(), status: s ? (s.status || 'ok') : ((d.flags || {}).approval ? 'pending' : 'ok') }; if (s) Object.assign(s, v); else d.students.push(v); save(d); const o = Object.assign({}, v, { token: 'tk_' + v.roll + v.pin }); delete o.pin; return o; },\nloadProfile: (roll, pin) => { const s = (load().students || []).find(x => x.roll.toLowerCase() === String(roll).trim().toLowerCase()); if (!s || s.pin !== pin) throw new Error('Roll or PIN is wrong.'); if ((load().blocked || []).includes(s.roll.toLowerCase())) throw new Error('Your teacher has blocked this roll. Please contact your teacher.'); const o = Object.assign({}, s, { token: 'tk_' + s.roll + s.pin }); delete o.pin; return o; },\ndeleteStudent: (pw, roll) => { const d = auth(pw); d.students = (d.students || []).filter(x => x.roll !== roll); save(d); return true; },\ngetMyReview: (id, roll, token) => { const d = load(); const r = d.results.find(x => x.id === id && x.roll.toLowerCase() === String(roll).toLowerCase()); if (!r) throw new Error('Result not found.'); const x = d.exams.find(e => e.id === r.examId); if (!x || !x.showResult) throw new Error('Your teacher has not shared the answers of this exam.');\nreturn { title: x.title, examId: x.id, neg: x.neg || 0, note: r.note || '', name: r.name, score: r.checked ? r.score : r.auto, total: r.total, percent: r.percent, pending: !r.checked, review: x.questions.map((q, n) => ({ q: q.q, opts: q.opts, type: q.type || 'mcq', marks: qMarks(q), correct: isW(q) ? null : q.correct, chosen: r.answers[n] == null ? (isW(q) ? '' : -1) : r.answers[n], exp: q.exp || '', got: r.manual && r.manual[n] != null ? r.manual[n] : null })) }; },\nlistOpenExams: () => load().exams.filter(x => x.open).map(strip),\nboot() { return { site: this.getSite(), exams: this.listOpenExams() }; },\ngetExam: id => { const x = load().exams.find(e => e.id === id); if (!x || !x.open) throw new Error('This exam is closed or not found.'); return { id: x.id, title: x.title, subject: x.subject, minutes: x.minutes, shuffle: !!x.shuffle, neg: x.neg || 0, lock: x.lock !== false, section: x.section || '', subj: x.subj || '', questions: x.questions.map(q => ({ q: q.q, opts: q.opts, type: q.type || 'mcq', marks: qMarks(q) })) }; },\nsubmitExam: (id, name, roll, answers, away, token) => {\nconst d = load(); const x = d.exams.find(e => e.id === id);\nname = String(name || '').trim(); roll = String(roll || '').trim();\nif (!name || !roll) throw new Error('Name and roll are required.');\nDEMO.checkStudent(roll, token);\nif (!x || !x.open) throw new Error('This exam is closed now.');\nif (d.results.some(r => r.examId === id && r.roll.toLowerCase() === roll.toLowerCase())) throw new Error('Roll ' + roll + ' has already submitted this exam.');\nlet auto = 0, pending = false;\nconst ans = x.questions.map((q, k) => { if (isW(q)) { pending = true; return String(answers[k] || '').trim(); } const a = answers[k] == null ? -1 : Number(answers[k]); if (a === q.correct) auto += qMarks(q); else if (a >= 0) auto -= (x.neg || 0); return a; }); auto = Math.round(auto * 100) / 100;\nconst total = totalMarks(x), percent = total ? Math.round(auto * 1000 / total) / 10 : 0;\nd.results.push({ id: Math.random().toString(36).slice(2, 12), time: Date.now(), examId: id, name, roll, auto, score: auto, total, percent, answers: ans, manual: {}, checked: !pending, away: Number(away) || 0 }); save(d);\nif (!x.showResult) return { submitted: true, pending };\nreturn { submitted: true, score: auto, total, percent, pending, neg: x.neg || 0, review: x.questions.map((q, n) => ({ q: q.q, opts: q.opts, type: q.type || 'mcq', marks: qMarks(q), correct: isW(q) ? null : q.correct, chosen: ans[n], exp: q.exp || '' })) };\n},\ngetMyResults: (roll, token) => { roll = String(roll || '').trim().toLowerCase(); if (!roll) throw new Error('Write your roll first.'); const d = load();\nconst st = (d.students || []).find(x => x.roll.toLowerCase() === roll); if (st && token !== 'tk_' + st.roll + st.pin) throw new Error('à¦à¦‡ à¦°à§‹à¦²à§‡à¦° à¦ªà§à¦°à§‹à¦«à¦¾à¦‡à¦² à¦†à¦›à§‡à¥¤ à¦¨à¦¿à¦œà§‡à¦° à¦°à§‡à¦œà¦¾à¦²à§à¦Ÿ à¦¦à§‡à¦–à¦¤à§‡ ðŸ‘¤ Profile à¦ à¦°à§‹à¦² + PIN à¦¦à¦¿à¦¯à¦¼à§‡ à¦²à¦—à¦‡à¦¨ à¦•à¦°à§‹à¥¤ (Results are private: log in first.)');\nreturn d.results.filter(r => r.roll.toLowerCase() === roll && (d.exams.find(e => e.id === r.examId) || {}).showResult).map(r => { const x = d.exams.find(e => e.id === r.examId) || {}; const all = d.results.filter(o => o.examId === r.examId && o.checked); return { id: r.id, note: r.note || '', examTitle: x.title || '', name: r.name, score: r.score, total: r.total, percent: r.percent, checked: r.checked, time: r.time, section: x.section || '', subj: x.subj || '', rank: r.checked ? 1 + all.filter(o => o.score > r.score).length : 0, of: all.length }; }).reverse(); },\nhasPassword: () => !!load().pw,\nchangePassword: (pw, n) => { const d = auth(pw); if (!n || n.length < 6) throw new Error('à¦¨à¦¤à§à¦¨ à¦ªà¦¾à¦¸à¦“à¦¯à¦¼à¦¾à¦°à§à¦¡ à¦•à¦®à¦ªà¦•à§à¦·à§‡ à§¬ à¦…à¦•à§à¦·à¦°à§‡à¦° à¦¦à¦¿à¦¨à¥¤'); d.pw = n; save(d); return true; },\nsetPassword: pw => { const d = load(); if (d.pw) throw new Error('Password is already set.'); if (!pw || pw.length < 4) throw new Error('Use at least 4 characters.'); d.pw = pw; save(d); return true; },\nteacherLogin: pw => { auth(pw); return true; },\nteacherData: pw => { const d = auth(pw); return { exams: d.exams, results: d.results, students: (d.students || []).map(s => { const o = Object.assign({}, s); delete o.pin; return o; }), pdfs: DEMO.listPdfs(), courses: (d.courses || []).slice().reverse(), flags: d.flags || {}, blocked: d.blocked || [], requireProfile: !!d.requireProfile, aiOn: d.aiOn !== false, aiKey: !!d.aiKey, sheetUrl: '', appUrl: '' }; },\nsaveExam: (pw, ex) => {\nconst d = auth(pw); if (!String(ex.title || '').trim()) throw new Error('Exam title is required.');\nconst qs = (ex.questions || []).filter(q => q.q && (isW(q) || q.opts.length >= 2)); if (!qs.length) throw new Error('Add at least one question.');\nlet x = d.exams.find(e => e.id === ex.id);\nconst val = { title: ex.title.trim(), subject: (ex.subject || '').trim(), minutes: Math.max(0, Number(ex.minutes) || 0), open: !!ex.open, showResult: ex.showResult !== false, shuffle: !!ex.shuffle, lock: ex.lock !== false, section: ex.section || '', subj: ex.subj || '', chapter: /^\\d{1,2}$/.test(String(ex.chapter || '')) ? String(ex.chapter) : '', neg: Math.max(0, Number(ex.neg) || 0), questions: qs };\nif (x) Object.assign(x, val); else { x = Object.assign({ id: Math.random().toString(36).slice(2, 10), created: Date.now() }, val); d.exams.push(x); }\nsave(d); return x.id;\n},\nsetExamOpen: (pw, id, open) => { const d = auth(pw); const x = d.exams.find(e => e.id === id); if (x) x.open = !!open; save(d); return true; },\ndeleteExam: (pw, id) => { const d = auth(pw); d.exams = d.exams.filter(e => e.id !== id); save(d); return true; },\ndeleteResult: (pw, examId, roll) => { const d = auth(pw); d.results = d.results.filter(r => !(r.examId === examId && r.roll === roll)); save(d); return true; },\nsetMarks: (pw, id, manual) => {\nconst d = auth(pw); const r = d.results.find(e => e.id === id); if (!r) throw new Error('Result not found.');\nconst x = d.exams.find(e => e.id === r.examId); if (!x) throw new Error('This exam was deleted.');\nconst man = {}; let extra = 0;\nx.questions.forEach((q, k) => { if (!isW(q)) return; let m = Number(manual[k]); if (isNaN(m)) m = 0; m = Math.max(0, Math.min(qMarks(q), m)); man[k] = m; extra += m; });\nr.manual = man; r.score = r.auto + extra; r.percent = r.total ? Math.round(r.score * 1000 / r.total) / 10 : 0; r.checked = true; save(d);\nreturn { score: r.score, percent: r.percent };\n}\n};\n})();\n\n/* ---------- small UI helpers ---------- */\nfunction toast(msg) { const t = document.createElement('div'); t.className = 'toast'; t.textContent = msg; document.body.appendChild(t); setTimeout(() => t.remove(), 2400); }\nfunction modal(html, wide) { modalRoot.innerHTML = '<div class=\"modal\"><div class=\"card' + (wide ? ' wide' : '') + '\">' + html + '</div></div>'; return modalRoot.firstChild; }\nfunction closeModal() { modalRoot.innerHTML = ''; }\n/* ---------- Install as a phone app (PWA) — pages stay on the phone, open fast even offline ---------- */\nvar __pwaPrompt = null;\ntry {\n
 window.addEventListener('beforeinstallprompt', function (e) { e.preventDefault(); __pwaPrompt = e; document.documentElement.classList.add('can-install'); });\n
 window.addEventListener('appinstalled', function () { __pwaPrompt = null; document.documentElement.classList.add('app-installed'); try { toast('âœ… à¦…à§à¦¯à¦¾à¦ª à¦‡à¦¨à¦¸à§à¦Ÿà¦² à¦¹à¦¯à¦¼à§‡à¦›à§‡'); } catch (x) {} });\n} catch (e) {}\nfunction appIsStandalone() { try { return window.matchMedia('(display-mode: standalone)').matches || window.navigator.standalone === true; } catch (e) { return false; } }\nasync function installApp() {\n
 if (appIsStandalone()) { toast('âœ… à¦…à§à¦¯à¦¾à¦ª à¦†à¦—à§‡ à¦¥à§‡à¦•à§‡à¦‡ à¦‡à¦¨à¦¸à§à¦Ÿà¦² à¦•à¦°à¦¾ à¦†à¦›à§‡'); return; }\n
 if (__pwaPrompt) { try { __pwaPrompt.prompt(); const c = await __pwaPrompt.userChoice; __pwaPrompt = null; if (c && c.outcome === 'accepted') { document.documentElement.classList.add('app-installed'); return; } } catch (e) {} }\n
 const ios = /iphone|ipad|ipod/i.test(navigator.userAgent);\n
 const steps = ios\n
 
 ? '<ol style=\"margin:8px 0 0;padding-left:20px;line-height:2\"><li>à¦¨à¦¿à¦šà§‡à¦° <b>Share</b> (â¬†ï¸) à¦¬à¦¾à¦Ÿà¦¨à§‡ à¦šà¦¾à¦ªà§‹</li><li><b>Add to Home Screen</b> à¦¸à¦¿à¦²à§‡à¦•à§à¦Ÿ à¦•à¦°à§‹</li><li><b>Add</b> à¦šà¦¾à¦ªà§‹</li></ol>'\n
 
 : '<ol style=\"margin:8px 0 0;padding-left:20px;line-height:2\"><li>à¦‰à¦ªà¦°à§‡ à¦¡à¦¾à¦¨ à¦¦à¦¿à¦•à§‡à¦° <b>â‹®</b> à¦®à§‡à¦¨à§à¦¤à§‡ à¦šà¦¾à¦ªà§‹</li><li><b>Add to Home screen</b> / <b>Install app</b> à¦¸à¦¿à¦²à§‡à¦•à§à¦Ÿ à¦•à¦°à§‹</li><li><b>Install</b> à¦šà¦¾à¦ªà§‹</li></ol>';\n
 const m = modal('<h3>ðŸ“² à¦…à§à¦¯à¦¾à¦ªà¦Ÿà¦¿ à¦«à§‹à¦¨à§‡ à¦°à¦¾à¦–à§‹</h3><p class=\"small mute\" style=\"margin:4px 0 2px\">à¦à¦•à¦¬à¦¾à¦° à¦‡à¦¨à¦¸à§à¦Ÿà¦² à¦•à¦°à¦²à§‡ à¦ªà§‡à¦œ-à¦¡à¦¿à¦œà¦¾à¦‡à¦¨ à¦«à§‹à¦¨à§‡à¦‡ à¦¥à¦¾à¦•à¦¬à§‡ — à¦‡à¦¨à§à¦Ÿà¦¾à¦°à¦¨à§‡à¦Ÿ à¦›à¦¾à¦¡à¦¼à¦¾à¦“ à¦¦à§à¦°à§à¦¤ à¦–à§à¦²à¦¬à§‡, à¦¶à§à¦§à§ à¦ªà¦°à§€à¦•à§à¦·à¦¾/à¦°à§‡à¦œà¦¾à¦²à§à¦Ÿà§‡à¦° à¦¸à¦®à¦¯à¦¼ à¦¨à§‡à¦Ÿ à¦²à¦¾à¦—à¦¬à§‡à¥¤</p>' + steps + '<div class=\"row\" style=\"margin-top:12px\"><button class=\"btn\" id=\"iok\">à¦¬à§à¦à§‡à¦›à¦¿</button></div>');\n
 m.querySelector('#iok').onclick = closeModal;\n}\nfunction loading(msg) { app.innerHTML = '<div class=\"empty\">' + esc(msg || 'Loadingâ€¦') + '</div>'; }\nfunction copyText(text) {\nconst fallback = () => { const ta = document.createElement('textarea'); ta.value = text; document.body.appendChild(ta); ta.select(); try { document.execCommand('copy'); toast('Copied'); } catch (e) { toast('Select and copy it by hand'); } ta.remove(); };\nif (navigator.clipboard) navigator.clipboard.writeText(text).then(() => toast('Copied'), fallback); else fallback();\n}\nfunction fmtTime(ms) { if (!ms) return ''; const d = new Date(ms); return d.toLocaleDateString(undefined, { day: 'numeric', month: 'short' }) + ', ' + d.toLocaleTimeString(undefined, { hour: 'numeric', minute: '2-digit' }); }\nfunction ringSvg(pct, color) { pct = Math.max(0, Math.min(100, Number(pct) || 0)); const r = 70, c = 2 * Math.PI * r; return '<svg viewBox=\"0 0 170 170\"><circle cx=\"85\" cy=\"85\" r=\"' + r + '\" fill=\"none\" stroke=\"var(--tint)\" stroke-width=\"14\"/><circle cx=\"85\" cy=\"85\" r=\"' + r + '\" fill=\"none\" stroke=\"' + color + '\" stroke-width=\"14\" stroke-linecap=\"round\" stroke-dasharray=\"' + (c * pct / 100) + ' ' + c + '\"/></svg>'; }\nconst initials = n => String(n || '').trim().split(/\\s+/).slice(0, 2).map(w => w[0] || '').join('').toUpperCase() || 'âœ“';\n// illustrated student avatars — emoji on a gradient, works on every device & offline\n// ---- original illustrated human avatars (flat style, bundled locally, device-consistent) ----\nconst AV_HAIR = {\nshort: c => '<path d=\"M30 46 C30 28 38 24 50 24 C62 24 70 28 70 46 C66 38 60 34 50 34 C40 34 34 38 30 46 Z\" fill=\"' + c + '\"/>',\ncurly: c => '<g fill=\"' + c + '\"><circle cx=\"36\" cy=\"32\" r=\"8\"/><circle cx=\"50\" cy=\"28\" r=\"9\"/><circle cx=\"64\" cy=\"32\" r=\"8\"/><circle cx=\"30\" cy=\"42\" r=\"6\"/><circle cx=\"70\" cy=\"42\" r=\"6\"/></g>',\nspiky: c => '<path d=\"M30 42 L33 26 L40 36 L46 24 L52 36 L58 24 L64 36 L70 28 L70 42 C64 35 58 33 50 33 C42 33 36 35 30 42 Z\" fill=\"' + c + '\"/>',\nbuzz: c => '<path d=\"M31 44 C31 29 39 25 50 25 C61 25 69 29 69 44 C66 38 60 35 50 35 C40 35 34 38 31 44 Z\" fill=\"' + c + '\" opacity=\".92\"/>',\nlong: c => '<path d=\"M27 68 C21 46 24 23 50 23 C76 23 79 46 73 68 C73 50 72 41 72 41 C66 34 60 32 50 32 C40 32 34 34 28 41 C28 41 27 50 27 68 Z\" fill=\"' + c + '\"/>',\nponytail: c => '<circle cx=\"75\" cy=\"40\" r=\"7\" fill=\"' + c + '\"/><path d=\"M73 44 q11 11 3 26\" stroke=\"' + c + '\" stroke-width=\"7\" fill=\"none\" stroke-linecap=\"round\"/><path d=\"M30 44 C30 27 38 24 50 24 C62 24 70 27 70 44 C66 36 60 33 50 33 C40 33 34 36 30 44 Z\" fill=\"' + c + '\"/>',\nbun: c => '<circle cx=\"50\" cy=\"20\" r=\"7\" fill=\"' + c + '\"/><path d=\"M30 46 C30 28 38 24 50 24 C62 24 70 28 70 46 C66 38 60 34 50 34 C40 34 34 38 30 46 Z\" fill=\"' + c + '\"/>',\nside: c => '<path d=\"M30 47 C30 28 40 22 52 23 C67 24 71 33 70 47 C67 39 60 35 50 35 C44 35 39 34 35 40 C33 43 31 45 30 47 Z\" fill=\"' + c + '\"/><path d=\"M34 40 C45 29 61 30 68 39\" stroke=\"' + c + '\" stroke-width=\"3.4\" fill=\"none\" stroke-linecap=\"round\"/>',\nbob: c => '<path d=\"M27 60 C23 37 29 22 50 22 C71 22 77 37 73 60 C71 51 71 43 71 43 C67 34 60 32 50 32 C40 32 33 34 29 43 C29 43 29 51 27 60 Z\" fill=\"' + c + '\"/>'\n};\nfunction avSvg(o) {\n
 const sk = o.sk, hr = o.hr || '#241c17', sh = o.sh || '#2f6f8f', E = [];\n
 E.push('<svg viewBox=\"0 0 100 100\" xmlns=\"http://www.w3.org/2000/svg\" width=\"100%\" height=\"100%\" preserveAspectRatio=\"xMidYMid slice\" aria-hidden=\"true\">');\n
 E.push('<path d=\"M14 100 C18 78 34 70 50 70 C66 70 82 78 86 100 Z\" fill=\"' + sh + '\"/>');\n
 E.push('<rect x=\"44\" y=\"58\" width=\"12\" height=\"14\" rx=\"4\" fill=\"' + sk + '\"/>');\n
 E.push('<circle cx=\"30\" cy=\"47\" r=\"4.5\" fill=\"' + sk + '\"/><circle cx=\"70\" cy=\"47\" r=\"4.5\" fill=\"' + sk + '\"/>');\n
 E.push('<circle cx=\"50\" cy=\"46\" r=\"20\" fill=\"' + sk + '\"/>');\n
 if (o.hijab) E.push('<path d=\"M50 20 C29 20 25 41 28 56 C19 58 18 74 20 90 L37 90 C35 72 41 66 41 66 C34 58 35 31 50 31 C65 31 66 58 59 66 C59 66 65 72 63 90 L80 90 C82 74 81 58 72 56 C75 41 71 20 50 20 Z\" fill=\"' + o.hijab + '\"/>');\n
 else E.push((AV_HAIR[o.hair] || AV_HAIR.short)(hr));\n
 E.push('<path d=\"M39 40 q4 -2 8 0\" stroke=\"' + hr + '\" stroke-width=\"1.6\" fill=\"none\" stroke-linecap=\"round\"/><path d=\"M53 40 q4 -2 8 0\" stroke=\"' + hr + '\" stroke-width=\"1.6\" fill=\"none\" stroke-linecap=\"round\"/>');\n
 E.push('<circle cx=\"43\" cy=\"46\" r=\"2.4\" fill=\"#24201d\"/><circle cx=\"57\" cy=\"46\" r=\"2.4\" fill=\"#24201d\"/>');\n
 E.push('<path d=\"M43 55 Q50 61 57 55\" stroke=\"#b5654a\" stroke-width=\"2.2\" fill=\"none\" stroke-linecap=\"round\"/>');\n
 if (o.glasses === 2) E.push('<g stroke=\"#3a3a3a\" stroke-width=\"1.8\" fill=\"rgba(255,255,255,.18)\"><rect x=\"36.4\" y=\"40\" width=\"13.2\" height=\"12.4\" rx=\"2.6\"/><rect x=\"50.4\" y=\"40\" width=\"13.2\" height=\"12.4\" rx=\"2.6\"/><path d=\"M49.6 46 h0.8\"/><path d=\"M36.4 45 h-6\" stroke-linecap=\"round\"/><path d=\"M63.6 45 h6\" stroke-linecap=\"round\"/></g>');\n
 else if (o.glasses) E.push('<g stroke=\"#3a3a3a\" stroke-width=\"1.8\" fill=\"rgba(255,255,255,.18)\"><circle cx=\"43\" cy=\"46\" r=\"6.6\"/><circle cx=\"57\" cy=\"46\" r=\"6.6\"/><path d=\"M49.6 46 h0.8\"/></g>');\n
 if (o.hp) E.push('<path d=\"M28 46 a22 22 0 0 1 44 0\" fill=\"none\" stroke=\"' + o.hp + '\" stroke-width=\"4\"/><rect x=\"24\" y=\"44\" width=\"9\" height=\"15\" rx=\"4\" fill=\"' + o.hp + '\"/><rect x=\"67\" y=\"44\" width=\"9\" height=\"15\" rx=\"4\" fill=\"' + o.hp + '\"/>');\n
 E.push('</svg>');\n
 return E.join('');\n}\n// skin tones + hair colours + shirt + gradient backdrops\nconst _AVC = [\n{ id: 'p1', sk: '#f3cda6', hr: '#241c17', hair: 'short', sh: '#2f6f8f', g: 'linear-gradient(135deg,#8ec5e8,#3b7ca8)' },\n{ id: 'p2', sk: '#e7b78d', hr: '#2e2018', hair: 'short', glasses: 1, sh: '#c0485a', g: 'linear-gradient(135deg,#f3a6b2,#c0485a)' },\n{ id: 'p3', sk: '#c68a5e', hr: '#1f1a17', hair: 'curly', sh: '#3b7a4f', g: 'linear-gradient(135deg,#9be1a8,#3b7a4f)' },\n{ id: 'p4', sk: '#9c6b43', hr: '#1a1512', hair: 'spiky', sh: '#7a5cc0', g: 'linear-gradient(135deg,#c3b2ef,#7a5cc0)' },\n{ id: 'p5', sk: '#f3cda6', hr: '#241c17', hair: 'short', hp: '#e0482d', sh: '#d98a2b', g: 'linear-gradient(135deg,#ffd27a,#e0902b)' },\n{ id: 'p6', sk: '#7a4a28', hr: '#141010', hair: 'buzz', sh: '#2f8f84', g: 'linear-gradient(135deg,#8ee0d6,#2f8f84)' },\n{ id: 'p7', sk: '#e7b78d', hr: '#241c17', hair: 'curly', glasses: 1, sh: '#4a6fb0', g: 'linear-gradient(135deg,#a9bef0,#4a6fb0)' },\n{ id: 'p8', sk: '#c68a5e', hr: '#3a2415', hair: 'short', sh: '#c0485a', g: 'linear-gradient(135deg,#f0b48f,#d9733e)' },\n{ id: 'p9', sk: '#f3cda6', hr: '#2e2018', hair: 'long', sh: '#c0485a', g: 'linear-gradient(135deg,#f3a6c4,#c0486f)' },\n{ id: 'p10', sk: '#e7b78d', hr: '#1f1a17', hair: 'ponytail', sh: '#7a5cc0', g: 'linear-gradient(135deg,#c9b4f0,#8a5cc0)' },\n{ id: 'p11', sk: '#c68a5e', hr: '#241c17', hair: 'long', glasses: 1, sh: '#2f6f8f', g: 'linear-gradient(135deg,#8ec5e8,#2f6f8f)' },\n{ id: 'p12', sk: '#9c6b43', hr: '#1a1512', hair: 'bun', sh: '#3b7a4f', g: 'linear-gradient(135deg,#9be1b8,#2f8f5a)' },\n{ id: 'p13', sk: '#f3cda6', hr: '#2e2018', hair: 'ponytail', hp: '#d94f8a', sh: '#d98a2b', g: 'linear-gradient(135deg,#ffc6e0,#d94f8a)' },\n{ id: 'p14', sk: '#e7b78d', hijab: '#2f8f84', sh: '#1f6f66', g: 'linear-gradient(135deg,#7fe0d4,#2f8f84)' },\n{ id: 'p15', sk: '#c68a5e', hijab: '#a23a52', sh: '#7a2a3c', g: 'linear-gradient(135deg,#e78aa0,#a23a52)' },\n{ id: 'p16', sk: '#7a4a28', hr: '#141010', hair: 'long', sh: '#4a6fb0', g: 'linear-gradient(135deg,#a9bef0,#3b55a0)' }\n];\nconst AVATARS = _AVC.map(c => ({ id: c.id, g: c.g, svg: avSvg(c) }));\nconst avFind = id => AVATARS.find(a => a.id === id) || null;\n// ---- customizable cartoon builder: skin / hair style / hair colour / shirt + glasses, headphone, hijab ----\nconst AV_SKIN = ['#f3cda6', '#e7b78d', '#c68a5e', '#9c6b43', '#7a4a28'];\nconst AV_HAIRC = ['#241c17', '#3a2415', '#6b4423', '#a6631b', '#c0485a', '#111111', '#8a8a8a'];\nconst AV_STYLE = [['short', 'à¦›à§‹à¦Ÿ'], ['spiky', 'à¦–à¦¾à¦¡à¦¼à¦¾'], ['side', 'à¦¸à¦¾à¦‡à¦¡'], ['bob', 'à¦¬à¦¬'], ['long', 'à¦²à¦®à§à¦¬à¦¾'], ['curly', 'à¦¢à§‡à¦‰'], ['bun', 'à¦–à§‹à¦à¦ªà¦¾']];\nconst AV_SHIRT = ['#2f6f8f', '#c0485a', '#3b7a4f', '#7a5cc0', '#d98a2b', '#2f8f84', '#4a6fb0', '#d94f8a'];\nconst AV_GLASS = ['à¦¨à§‡à¦‡', 'à¦—à§‹à¦²', 'à¦šà§Œà¦•à§‹']; // 0 none Â· 1 round Â· 2 square\nconst AV_HP = ['#e0482d', '#4a6fb0', '#1f242a']; const AV_HP_L = ['à¦²à¦¾à¦²', 'à¦¨à§€à¦²', 'à¦•à¦¾à¦²à§‹'];\nconst AV_HIJAB = ['#2f8f84', '#a23a52', '#4a6fb0', '#7a5cc0', '#d98a2b'];\nfunction avCfgFromIx(ix) {\n
 const o = { sk: AV_SKIN[ix.sk] || AV_SKIN[0], hr: AV_HAIRC[ix.hc] || AV_HAIRC[0], hair: (AV_STYLE[ix.st] || AV_STYLE[0])[0], sh: AV_SHIRT[ix.sh] || AV_SHIRT[0] };\n
 if (ix.gl) o.glasses = ix.gl; // 1 round, 2 square\n
 if (ix.hp >= 0) o.hp = AV_HP[ix.hp] || AV_HP[0];\n
 if (ix.hj >= 0) o.hijab = AV_HIJAB[ix.hj] || AV_HIJAB[0];\n
 return o;\n}\nconst avBg = () => 'linear-gradient(135deg,#f1f6f8,#e0ebee)';\nfunction avEnc(ix) { return 'c.' + [ix.sk, ix.st, ix.hc, ix.sh, ix.gl || 0, ix.hp >= 0 ? ix.hp : 'x', ix.hj >= 0 ? ix.hj : 'x'].join('.'); }\nfunction avDec(s) {\n
 if (typeof s !== 'string' || s.slice(0, 2) !== 'c.') return null;\n
 const p = s.slice(2).split('.'); if (p.length < 7) return null;\n
 const n = (v, mx) => { const x = parseInt(v, 10); return isNaN(x) ? 0 : Math.max(0, Math.min(mx, x)); };\n
 return { sk: n(p[0], AV_SKIN.length - 1), st: n(p[1], AV_STYLE.length - 1), hc: n(p[2], AV_HAIRC.length - 1), sh: n(p[3], AV_SHIRT.length - 1), gl: n(p[4], 2), hp: p[5] === 'x' ? -1 : n(p[5], AV_HP.length - 1), hj: p[6] === 'x' ? -1 : n(p[6], AV_HIJAB.length - 1) };\n}\nconst avDefIx = () => ({ sk: 0, st: 0, hc: 0, sh: 0, gl: 0, hp: -1, hj: -1 });\nconst avIxFrom = av => avDec(av) || avDefIx();\nfunction avRndIx() { const r = n => Math.floor(Math.random() * n); return { sk: r(AV_SKIN.length), st: r(AV_STYLE.length), hc: r(AV_HAIRC.length), sh: r(AV_SHIRT.length), gl: r(3), hp: r(3) === 0 ? r(AV_HP.length) : -1, hj: r(4) === 0 ? r(AV_HIJAB.length) : -1 }; }\n// a stable number from a name, so the same student always gets the same face\nfunction avHash(s) { s = String(s || '?'); let h = 2166136261; for (let i = 0; i < s.length; i++) { h ^= s.charCodeAt(i); h = Math.imul(h, 16777619); } return h >>> 0; }\n// build a cute cartoon avatar straight from a name (used when the student never picked one)\nfunction avSeedIx(name) {\n
 let h = avHash(name); const nx = m => { h = (Math.imul(h, 1103515245) + 12345) & 0x7fffffff; return h % m; };\n
 return { sk: nx(AV_SKIN.length), st: nx(AV_STYLE.length), hc: nx(AV_HAIRC.length), sh: nx(AV_SHIRT.length),\n
 
 gl: (nx(3) === 0 ? 2 : (nx(2) === 0 ? 1 : 0)), hp: (nx(3) === 0 ? nx(AV_HP.length) : -1), hj: (nx(7) === 0 ? nx(AV_HIJAB.length) : -1) };\n}\n// render an avatar circle: the student's own build, else an old preset, else a cute cartoon made from their name (never plain letters)\nfunction avHtml(av, name, cls) {\n
 const c = 'av' + (cls ? ' ' + cls : '');\n
 const ix = avDec(av);\n
 if (ix) { const o = avCfgFromIx(ix); return '<div class=\"' + c + ' av-ill\" style=\"background:' + avBg() + '\">' + avSvg(o) + '</div>'; }\n
 const a = avFind(av);\n
 if (a) return '<div class=\"' + c + ' av-ill\" style=\"background:' + a.g + '\">' + a.svg + '</div>';\n
 // no chosen avatar â†’ a friendly cartoon built from the name, so everyone looks nice in lists (study mates, leaderboard)\n
 return '<div class=\"' + c + ' av-ill\" style=\"background:' + avBg() + '\">' + avSvg(avCfgFromIx(avSeedIx(name || av))) + '</div>';\n}\n\nconst HERO_ART = '<svg viewBox=\"0 0 380 300\" role=\"img\" aria-label=\"An answer sheet with filled bubbles and a score stamp\">' +\n'<ellipse cx=\"190\" cy=\"282\" rx=\"150\" ry=\"12\" fill=\"#000\" opacity=\".18\"/>' +\n'<g transform=\"rotate(-6 190 150)\"><rect x=\"70\" y=\"20\" width=\"230\" height=\"258\" rx=\"12\" fill=\"#0a3a45\"/><rect x=\"62\" y=\"12\" width=\"230\" height=\"258\" rx=\"12\" fill=\"#fbfdfd\"/>' +\n'<rect x=\"62\" y=\"12\" width=\"230\" height=\"40\" rx=\"12\" fill=\"#e7f1f3\"/><rect x=\"62\" y=\"40\" width=\"230\" height=\"12\" fill=\"#e7f1f3\"/>' +\n'<rect x=\"82\" y=\"26\" width=\"90\" height=\"10\" rx=\"5\" fill=\"#0d4a57\"/><rect x=\"200\" y=\"26\" width=\"70\" height=\"10\" rx=\"5\" fill=\"#a9c7cd\"/>' +\n[0,1,2,3,4,5].map(i => { const y = 78 + i * 31, pick = [1,0,2,1,3,0][i]; return '<text x=\"80\" y=\"' + (y + 5) + '\" font-size=\"12\" font-weight=\"700\" fill=\"#5a6f75\" font-family=\"sans-serif\">' + (i + 1) + '</text>' + [0,1,2,3].map(j => '<circle cx=\"' + (112 + j * 42) + '\" cy=\"' + y + '\" r=\"10\" ' + (j === pick ? 'fill=\"#0f5e6e\"' : 'fill=\"none\" stroke=\"#9fb9be\" stroke-width=\"2\"') + '/>').join(''); }).join('') +\n'</g><g transform=\"rotate(12 300 210)\"><circle cx=\"300\" cy=\"212\" r=\"52\" fill=\"none\" stroke=\"#e0482d\" stroke-width=\"5\"/><circle cx=\"300\" cy=\"212\" r=\"43\" fill=\"none\" stroke=\"#e0482d\" stroke-width=\"1.5\"/>' +\n'<text x=\"300\" y=\"214\" text-anchor=\"middle\" font-family=\"Fraunces,Georgia,serif\" font-weight=\"700\" font-size=\"30\" fill=\"#e0482d\">A+</text><text x=\"300\" y=\"236\" text-anchor=\"middle\" font-family=\"sans-serif\" font-weight=\"700\" font-size=\"10\" letter-spacing=\"1\" fill=\"#e0482d\">SCORE</text></g>' +\n'<g transform=\"translate(36 214) rotate(-35)\"><rect width=\"80\" height=\"30\" rx=\"15\" fill=\"#fff\"/><path d=\"M40 0h25a15 15 0 0 1 0 30H40z\" fill=\"#e0482d\"/></g></svg>';\n\nfunction hero(title, text, art, pre) {\nconst side = art === 'photo' ? '<div class=\"hero-photo\"><span class=\"ringbg\"></span>' + photoHtml() + '</div>' : '<div class=\"art\">' + (art ? HERO_ART : '') + '</div>';\nheroBox.innerHTML = '<div class=\"hero\"><div>' + (pre || '') + '<h1>' + title + '</h1><p>' + text + '</p></div>' + side + '</div>';\n}\nfunction slimHero() { heroBox.innerHTML = '<div style=\"height:44px\"></div>'; }\n\n/* ---------- site profile ---------- */\nlet SITE = { brand: '', name: '', role: '', org: '', about: '', contact: '', phone: '', email: '', education: '', photo: '', aiName: 'StudyPartner', aiOn: false, requireProfile: false };\nfunction aiName() { return (SITE && SITE.aiName) ? SITE.aiName : 'StudyPartner'; }\nconst AI_LOGO = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAIAAAACACAMAAAD04JH5AAABelBMVEX///+SkrYkJEkAACQAJG0AbdsAbf8ASf8AJLYAAEkAJJIASdsAkv8ASZK229tJSW0ASbYAAG0kJCTb29vb2/9tbZIAJEmStrYAAACSkpJtkpJJSUm2trYAAJIAJNtJJAAkAAAAbbbb//+2kgC2bQAAtv8kSW22kiT/tgAAktttbST/2yTbkgC2tiT/2wCSSQD/25L/223b2yT//7b/kgBJSSQASW3/20ltSSS2ttvbbQD//9v/tiSSbSQAALaSkiRtbW22tgBtSQAkJG3btgBtJAD/27YkACRJJCRJbZIkSUnb20lJSZL//yQkJABJbbYkSbYkSZJJSbZtbbaStttJSQBJbW1tkrYkJJIAJCSSktu22///bQDb2wBt2/9J2/8k2/8A2/+S2/+SbQAkbba2//9tttttktsktv9JktuS29tJkraS//8kbduStv8kbZJttra2tv9tkv8AJP+Skv9Jbdtttv9tbdskJLZJSdtJtv8kkv9Jkv8kbf9oToQjAAAT50lEQVR42q1bj3/bxnUncCDFA0mBIAAatCjZQi1WSjMnadSkSDJXK9pt1LhQNDlTFjqnVSMrSRduYmN5s+z/fe+9w48DCFBKm/t8ZIsUgO/33q97792hUikaisqYVq3VNuqc/VSDa3pjY6NWqzVbTK2sHZsGXN6GSxv634fPYWQ+mjqQqFVZx1oDbztdmH7j75k+Lxjia/jH1LW1EriH0ofpb7TNnxA+R0X5CaUvP/dWeNM0OXNZrwzeuq/eWfr0OB1GPRq6rpn89sHYVr8MX0mlz2/FNrdj6J2dnQaODfip62b57ElKapn4rb7BXK6DnzQ0fhs4jmTqCQEx2nqJ8En6Tpn991T4qwY+sk76Cfg6AuBmerHy10jfMjoPHrI6wpdKP4MuEdhZIVBr7haKX+3ZxfCeonZ+9sjVNjbKpZ9DzxJo5AnstfL48Ahjs2T6/QFjP99/4NbLXW8VHowwVUEGnwgcrNh+ufE58Nf3fvE+GGA5/Pb2WgJ5FdT29rRc6Ck1vgqH5/N/ePyBm4HMwRcRkHSQV0FWB2uM78OPPqqA6dfVX4IG8rFNhi/CX0/ggKfPUXteMf7H+/v7lfbGhq7+4vChWxjKBXwhg9VAlDGCLounYZRK/0MkAKbPf/X4fUFgxX2370ZgJ0cAjOATdovxwfgICaDp/2ofCSQBKxnb0ignUGSFzb1dsiTVWbfyf4oEUEi/RgKxqyXwur69jsG27AY7RUYA0vfXZj5EACX/3v5nbkwgxYeV5ccRoDWx3m43GuSIa6WP4/MvUgKPXDcnAK0KD7wrgTqugoy5YjDW1XcPPmFG5S4E0FL+EQiwLAGzXas/uYVAYgQQwAVyp6N2Oh0mWLiqvZ4AeuF+BeP0b1YJaLXazpP6k3IC2zEBndA7W84937Jsz7Ysq987UpHDLSawloDebIJgn9zqBjpH9KP+irH7R5DesKN1TvBhQuDn+x8UE6hnCYjwGCsalyj8sNUrRrGVLVDDLWFAEPhZIQG06icpfGxkUcCMDM41+mvmiEleeST4NEMgFwY0QSCSgUBnna2jntL3cfSV3tGW2lkLT2strET+WgLoBf+0/1s3XfKzBHSCB/Qtp2/lzNq+xcyFEFzVL/fCTytGwNnv9n/vMjl9yhDAXFJ1+ncAKxy+yooZEIF/hoSo+y/vH8JqzDNrYUxgG+yMbSnWXeEsC7QDo+9bacJZzOBjEgD++V8/++yh6/iKMzRUYehEYAPx4eOxcpfJ21ZfcYxjtRMv66oRe4cFMrCKCXxYqRjs1//2GGzAiCaAj1FjAjD9Tu9WeMvHezrCNVjqJclaCFoYFYaBLzAl6/zy3x8//t2XTOJo3+NmtVnDCuGWYIZBb0vNQssjCgN9zkfjk8nT6UyazcdffAECqLD/eAwDUjLZoSzOq8024N+312E/E9NeU8VBKUQXz00qJLe3T+fpEz//HP9lD9AbDx8weapWl1er3O3cK9G3rxwdPy+ddhGDETfHvn821s1JTqbMfXR4ePhBdumyVN7qFtuu1b9vqHfCjgcx8E1uTuH/cGyeZh/LOo8O//Bbl2UmawfgDQX4Vg/AfwS2GKRcB5QwJW1sZxm895+P91EAVpYAW8UH9Ofsx4KjFujZOCeTTHJqTmRpkwkefskyQd0KWLefj+oqc//Gpg0pwYHwFsCkPG8kRCETgDjgZAL4Shun9yPgMy2bRAQ+RvmTF1/98YWv636ewAeukbHBXD4H4dL9G3pUSUxyIkcwzYM/7e2dT2URCAJ/drckPId1MwZgHd8ZH1czbfL1eNLSEgauEIGC61x7b2/vj6F+aucIPJIJgAAyCrG2XHZHBriMjWcX3sVF+HKiRQzAcPtkWFAGa0Bg73xknq0QUDMWgMaSfD4C9Lvim/rLC0+Mi0st0cIzoQMYB0Dgq0tztELgOCVgoAXAE+IGxt09n5utmZeMi5eJDCjMKcCPdPDNTEt1QPhghKkKNhl2Em07ZmC4Ge/PWVhWANolIV+EQgyXUctH6ID8QEcdvDjV/DICnj9kLHBmNjAQa+nzvI3HeVsBgQkCh9+etE++PYdfLyZRHk3NUQjwYARNJDAxZQKH+0k+YCuTqNU4jQn0Vmx8PB6Lq1Y78peAGn6t65qun5wDl5exDujxBt5fbTab33ydWiHGwf3D37tHNNuJeTpW/E1/hAyEDgw3Y2Ng4zi17/6imysMuHYO4v9W13DoX4MznGuRCNQ4GHIksLdrKjKBQ8gJ7yN+YGriD96Uc4WSXu9Y6p2Yk9TGvpusMOCTEATQ0qhDZeqX3sUsJtCxKb7A9+0VAoB/+NCFLzYDUG7EANgGvk2KkwhMvktt3AtP8gzIBM6TnrX2l/kkjgS0RaEggQYQgGQnJYACeJ/M1KGcPOIWBmyYJQBPfCmQz8/JyM8neQIBSOAlzT/nLC4TBODrBu3a8FmGwCNkiJFKh7vBQ/7rxVcv5pz7IiwmTj6Obbz9/QJ/fZlrrHI+/m42STtsKT9BoJ8Q0CU3PBQJEcWJdvNAN83Riz9htPiEO1kCGhoA2jiOS+FlPB+ItcIQ4T5PCWAPx0wD0f4fyAYN1ADk4s0DXLIwWOzt8gCuso+Tp+sg4NjGNR3YXIzzOiiJUK4IhX28BJtIDSkU//nBo8NHD90ehuoWGmjbNFtEoMkxKfASNyQTS2xcA31crBhBcbcXa/hokWEmEtBTJ4Ck9OGXZKSQM+0igYMoWu3ttWhRdDI2vki2RLTx/L/5igrKCDhxTNOBQMMM0uWYFlqsH+xTClKAC9FK6IDhdb2Ml18KGy9YEfBTl5cl5yIxhat2gIBuzqXFXun1FJE1EgEMEmabCFQZ3xSKi7xg+HKuyTbOswXt4H9mWokAjtGa0Jy2Ab8umWAmE8ZyDFuMsGShDppgBPcyblCwDPJu0BUaCeahdzEohHfRmGzb75AA6qZWWO8lBPZ0E4wAhaFRamqsUzKfh7P5eDiez0L00aAY36BuRs9FCwD8s+KCa2LuNqnP3BJLVrOpkxXeX5uCSAmI5826q+ioAFCxF9qGy7HhEJTVuyOzjQSaECc5/VZrMQOU5a/Lx/hQXh0mvAgfSxzvyvapr6ZNS5sdc1A9wtbanHZvkQCFImNdQtadpylYNi7FjVuD8Be2AWvFaL65ppkDqm8KAqxFBHQWhFH8KBdBd7gp8DeHWQuJ8B20+HAR3oNiZ9X4rbwVNoUE9Br23YHAlSf7QXEmrA3ns9l8qEn4iJxMH/S/WMCqurWKb2/ljGAvIlDfEAQGi9C7RQQr++fJ7NnzZxR/7MViYR+5rKCn2HPlT2emdoAMdBYRMNlocWVnPbGURN71WNykChfLZQiudFTQbFAzBOxT3toj94d48VcYnI0XV2HlNiWsej5Tjaizh9JfLBf3IS0tiH495ma7mpAyQgSGdGYH8euMXQIBW/S57jxUoxd3NQH+h+VyceUwt6hRV4GaL2sSA65VD1qcmYj/V9NV4eYrUsKmcSfs42e9tHNv0+yXi5lRgm+xTE2ME9VgoeeRDe5w9nSBgxjYTqc4IEUddHULsVMx2+EV3bxcTiGrLN47VFx2P/8Vrba0Ztc5C5aCAGnB8x0126mPSkZ1y3AUX25k2xE6zH5xia2Fo+Jun8NWPUMJkABuQjGmXS4Egaur0BMdMsdQVVGqdVQAPnKUvmVlNmY9O4zmDvjLVwNMycs2LQw3bo/aylzxBUvfCcyo7DLCcBGPKzvpCW/ifsEm7g/lzyHYKfhicb189fSUA3zZjoUNZX90osk/RUhwHSJh+9juxs2OI+l5i9D2SqM4QAN2eJVc/cPy1QnKEvdsrLJTG64bdydHphkI/Ur7An3VdY1NLxUCGUOGBSwAAhmgr1L05eunk6g8QrvtqIazuqmF+MnO3oRPcd5Gl/JDJzKMfgcY3rPtRWaAPUQDIVPUSOuvXp38r55u/SQmm9/csaDkNBzRxrehJlai/PAZdmGZKoIo9YYM3w4Xt4/l5aunJ6d6fncPMrXjY5W6q658igFiMNTjPhVfc7gtbZvZ/WedZBmxHewtGEoo28IKNBjbia5vx5uJp6eTyWhEn7dPpz7oqGL5vS16Uj9te2E/wFYh5zvT8YRI1/GlPNlAMRBhPN2EGw+Kf1UEvUSBi1nrp5Px9Mz3o87KDBjo06ukzwLehRMTG5mWES1NIzaqPN3WGw08eTSS0gX/qBMTFhRYVzWG0/llNF6/evXq/05O6qTtbYCezzZzseYMykfblo3WArcTegD/f0aX+7xbeWriQccGFjyBlK7RuTaiYDks3RHhPHueST99OvcLd++815cQRmYZJ+yD5Ds9z3GTpXHEIQnATeAGpssQCkZ9qTmO7eGjvoEHIQxD5dkuFc786ZlfWGHY/tl8evL999+3c4cIYDKgW2lp8oOKPTFjCjs6LMRGqgnrfgen3cXYEC4up+NAOs2G9lUQkHxlOpoE5Iaa3mp90s2Fe6UTpcnRDTPazsHdWV2vx5pIxQZqY2wAH220wcsgFkABumf58yFBQ+qtt9q7u1TkH2i5vnf/ubQ5AoEMQE4FA0kTkjHgOS+1j6vbchlEJ9pGZ/ktXH8+htgnoHerB6K4bjYPqru13dye4RlPG9EeEahMxXkEcSYippCsIDba4BQi3nIiGmWjbGFjz6ajQGC3d2Pog2q7hW2UbbNdZcxPur4gySAlRJE8ykLMeJN+u75DxsDTAzh98IfRYvEaDITxDLztT8XEYd4Cu1ndbQNw6ibtKnf7Sd/ZDqF2cTIrSbSTkJyQQGsQFJg6tZPtCjYCAaB5SNmTImaut4XMAbula/ljFu1a11UwHtA6CwLg3Er0H31dmUm+TVIgCtuQEUUeAVUVG8D0HTtpKE8nKXiT5q2ZhQfOaprr2AIKfqacGzK8IOAF+dOSRAFtYRA1Tg3pOCqgB+RlbQHelkW+SkCHqBON8GoSaSCGj2IYVD4FZ+UEBbF5DDKIqmpYKbAd0cJ+0i3g9JhqOyYAS9oZPHAuw9thvEfDCw4sohRQ8Balg5ZYUlTsArdrCN6+BZwINNpMvRJZSxiCBrgiw4dhnJ7ywgODjQ0865bk1JsQlrnWrt5l6vFoNFjHj3OYMcDMJfSEgM8Z57yYQt2MI4cVMK43arW7o6MbNBg7i3Mo3LmbyvAxAaw+eQkFUEOXvAG8ERu9ZfYuhqYFk8wX9Q3uzqMUbjEBhEmYoqcEfEM6AZ3XIlTLsBwaYCjt6nq98+Bs07aCzO0b4IdR2koE9EUoZ5WVF7EWnKCYA9er0Xnb7m61cPJQzmnRAaAJutgkT2AY58xIwHwd5bX03bLSbH7z4kKoeB4UMaCGURtGtVnTWAH+ZAr1xEgkwgOb2m0ZAhAI4iSOCJwuMcEnkWCtQf24N+eeKJCKKDBeb1SxZVRFp1zVOrWdZibdRj3gUebPjbarxgRO6PaxVHFWBIFEDLYyWKEA1bqJrxHAj7lKgEeN9wnds0rAhEDQ/SEiMKbb9dfwOba+mACM67CYQjLtQgJx31mhO6gJO1zxQ6xyr68hiTbp/pO40rw4fyMRAE2EGUXwyAZSAvpqzI77vvYAlUCfplk/bHD2GsBp6JRORd2b8zeAmSGQUIjNMa6vkqPUq0YwsaNDbQpVYzPqeMp36xucjSP85UmSToXXN83aKoGYguV0ZQZmuQ6wpprPxe48RnqhjQwB0x3FBBa+F0+eWqEFBGIK/kgiIBkBywQAoQGDbG9aTMAEP5xE8FF6cX1Ti0cBAfjy2kuaJRkdgDOk7xpEmxQ2zR1xN7G9MxW75DKBhu4GEnwowcOoZLGjcbPwxDtXMYFYBDq9DSCNoZjxAB895CLd8LsZBju6q6bwb5q1WgmBzPc3Qg9G9LZB8moNzx2AV2iXVxvZETBGhc0sgXrdZcsI/m0tPyrn129umrXV0XxDQlCiLYiYgJk9gh/QAR0/qfQo47O0LIEdtVcGDwSon1lIormIkxAm6SBLIHtM8J7QhR1k3eCtLUyvVishEJF4u8LhbRifzU2yhRwBJd9pJX8YyA40oEjlFcLfvLmuSEWeff7mJicE8geyhIiBzmUG3c3odJ8zGopjKlT2GOm2okrnB73Fu5o49y+D01ZApRsMhkpyAtU7zzpJ7eYcEXrRCxvijaGUAAl8KDbuFBJ+1wc+Qdy/j3JqUH7y5oF46lsBTm/Z0FAHTtyp9HJyiISQLA8yASfJJzkbeFAhGzztJMSVhL2sbcivf9xci8W/QrV8RTZpJ27yn8v2QB4Zx4QsAT8+GILKHg4Haub9oJElpL8h4b+9jrq+/nxEkqtkFh3eNRwhCHvxNmcJ94RtSzoQe2qDki1rMf1E+jj5tyILgJrWSBylwvOn36AuFoKQYiYJwRpmCWAPsT83Svar6c0yL5U+oIueO9S0MuYqAWI/Ig6gisQSaGexKwikW3Zlb4d1KfScx9KvvaNsx+47Qf5NogovZIB9KeoaJ2KgNdIPyo4IZAf5fjL9d0sSoDJSC96ELCVAnWt6TkSBHNIa3YUA7U+E72LRexjSjW7xG7HrCLBo6y1yCrJFzzH5LUfruoqIfDR5FL3dH8lNvnUECmanHvWTVZRsUemuJ0A9uPAG8MWqjhXPmneSK/w2BowdoxiIAqmhv3YLj0rpBcK/BY/HbsL6l6Irc2dkBEEpuGQNISaxqAZra80JXlC/B75PCxl2EzLHa4psQOwD+YriGAN1DQt0ivAaMkbMwZ6VXPS8J8RfA7vPTz4HD2vQyFEUP/uOAr0owEsp0MPREGyn3PzO3+Hssbhgq2eM6JBZYAznyT7f/wNxlVDrdZNPSQAAAABJRU5ErkJggg==';\nfunction aiIcon(cls) { return '<img class=\"ai-ico' + (cls ? ' ' + cls : '') + '\" src=\"' + AI_LOGO + '\" alt=\"AI\" width=\"24\" height=\"24\">'; }\nfunction applySite() {\nconst brand = SITE.brand || 'Online Exam';\ndocument.getElementById('brandName').textContent = brand;\ndocument.title = brand + (SITE.name ? ' Â· ' + SITE.name : '');\ndocument.getElementById('foot').textContent = brand + (SITE.name ? ' Â· ' + SITE.name : '') + (SITE.org ? ' Â· ' + SITE.org : '');\n}\nlet BOOT_EXAMS = null, BOOT_AT = 0;\nconst cachedSite = store.get('site', null);\nif (cachedSite) { SITE = Object.assign(SITE, cachedSite); applySite(); }\nwindow.__BOOT = null;\nconst bootP = (window.__BOOT ? Promise.resolve(window.__BOOT) : api('boot')).then(b => {\nif (b && b.site) {\nconst wasGate = !!(SITE.flags && SITE.flags.approval);\nSITE = Object.assign(SITE, b.site); applySite(); store.set('site', b.site);\nif (!wasGate && b.site.flags && b.site.flags.approval && !firstHome && typeof mode !== 'undefined' && mode === 'student' && !cleanupExam && !gateOK() && !['profile', 'guardian', 'teacher'].includes(NAV_ON)) gatePage(NAV_ON);\n}\nif (b && b.exams) { BOOT_EXAMS = b.exams; BOOT_AT = Date.now(); store.set('exams', b.exams); }\n}).catch(() => {});\nif (window.__BOOT && window.__BOOT.site) { SITE = Object.assign(SITE, window.__BOOT.site); applySite(); }\nconst siteReady = (cachedSite || window.__BOOT) ? Promise.resolve() : bootP;\nlet firstHome = true;\n\n/* ================= STUDENT ================= */\nlet timerId = null, cleanupExam = null;\nfunction stopTimer() { if (timerId) clearInterval(timerId); timerId = null; }\n\nconst SECTIONS = [['ssc', 'ðŸ“˜', 'SSC'], ['hsc', 'ðŸ“—', 'HSC'], ['admission', 'ðŸŽ¯', 'Admission'], ['bcs', 'ðŸ›ï¸', 'BCS'], ['other', 'ðŸ“', 'à¦…à¦¨à§à¦¯à¦¾à¦¨à§à¦¯']];\nconst secKey = s => { s = String(s || '').toLowerCase(); return SECTIONS.some(([k]) => k === s) ? s : 'other'; };\nconst SUBJECTS = [['physics', 'âš›ï¸', 'Physics', 'à¦ªà¦¦à¦¾à¦°à§à¦¥à¦¬à¦¿à¦œà§à¦žà¦¾à¦¨'], ['chemistry', 'ðŸ§ª', 'Chemistry', 'à¦°à¦¸à¦¾à¦¯à¦¼à¦¨'], ['math', 'ðŸ“', 'Math', 'à¦—à¦£à¦¿à¦¤'], ['biology', 'ðŸ§¬', 'Biology', 'à¦œà§€à¦¬à¦¬à¦¿à¦œà§à¦žà¦¾à¦¨'],\n['bangla', 'ðŸ“–', 'Bangla', 'à¦¬à¦¾à¦‚à¦²à¦¾'], ['english', 'ðŸ”¤', 'English', 'à¦‡à¦‚à¦°à§‡à¦œà¦¿'], ['gk', 'ðŸŒ', 'GK', 'à¦¸à¦¾à¦§à¦¾à¦°à¦£ à¦œà§à¦žà¦¾à¦¨'],\n['hmath', 'âž—', 'Higher Math', 'à¦‰à¦šà§à¦šà¦¤à¦° à¦—à¦£à¦¿à¦¤'], ['ict', 'ðŸ’»', 'ICT', 'à¦¤à¦¥à§à¦¯ à¦“ à¦¯à§‹à¦—à¦¾à¦¯à§‹à¦— à¦ªà§à¦°à¦¯à§à¦•à§à¦¤à¦¿'], ['bdaffairs', 'ðŸ‡§ðŸ‡©', 'à¦¬à¦¾à¦‚à¦²à¦¾à¦¦à§‡à¦¶ à¦¬à¦¿à¦·à¦¯à¦¼à¦¾à¦¬à¦²à¦¿', 'Bangladesh Affairs'], ['intl', 'ðŸŒ', 'à¦†à¦¨à§à¦¤à¦°à§à¦œà¦¾à¦¤à¦¿à¦• à¦¬à¦¿à¦·à¦¯à¦¼à¦¾à¦¬à¦²à¦¿', 'International Affairs'],\n['science', 'ðŸ”¬', 'à¦¸à¦¾à¦§à¦¾à¦°à¦£ à¦¬à¦¿à¦œà§à¦žà¦¾à¦¨', 'General Science'], ['mental', 'ðŸ§©', 'à¦®à¦¾à¦¨à¦¸à¦¿à¦• à¦¦à¦•à§à¦·à¦¤à¦¾', 'Mental Ability'], ['geo', 'ðŸ—ºï¸', 'à¦­à§‚à¦—à§‹à¦² à¦“ à¦ªà¦°à¦¿à¦¬à§‡à¦¶', 'Geography'], ['ethics', 'âš–ï¸', 'à¦¨à§ˆà¦¤à¦¿à¦•à¦¤à¦¾ à¦“ à¦¸à§à¦¶à¦¾à¦¸à¦¨', 'Ethics'],\n['other', 'ðŸ“š', 'à¦…à¦¨à§à¦¯à¦¾à¦¨à§à¦¯', 'Other']];\nconst SEC_SUBS = {\nssc: ['physics', 'chemistry', 'math', 'hmath', 'biology', 'bangla', 'english', 'ict', 'gk'],\nhsc: ['physics', 'chemistry', 'math', 'hmath', 'biology', 'bangla', 'english', 'ict'],\nadmission: ['physics', 'chemistry', 'math', 'biology', 'english', 'bangla', 'gk'],\nbcs: ['bangla', 'english', 'bdaffairs', 'intl', 'geo', 'science', 'ict', 'math', 'mental', 'ethics', 'gk']\n};\nconst secSubs = sec => (SEC_SUBS[sec] || SUBJECTS.map(x => x[0]).filter(k => k !== 'other')).concat(['other']);\nconst subKey = s => { s = String(s || '').toLowerCase(); return SUBJECTS.some(([k]) => k === s) ? s : 'other'; };\nconst subLabel = s => { const r = SUBJECTS.find(([k]) => k === subKey(s)); return r[1] + ' ' + r[2]; };\nconst subOptions = (sec, cur) => { const ks = secSubs(secKey(sec)); if (cur && !ks.includes(subKey(cur))) ks.unshift(subKey(cur)); return ks.map(k => { const r = SUBJECTS.find(x => x[0] === k); return '<option value=\"' + k + '\"' + (subKey(cur) === k ? ' selected' : '') + '>' + r[1] + ' ' + r[2] + ' (' + r[3] + ')</option>'; }).join(''); };\nconst secLabel = s => (SECTIONS.find(([k]) => k === secKey(s)) || [])[2];\nconst ICON = { exam: 'ðŸ“', clock: 'â±', marks: 'ðŸŽ¯', q: 'â“', phone: 'ðŸ“ž', wa: 'ðŸ’¬', mail: 'âœ‰ï¸', link: 'ðŸ”—', edu: 'ðŸŽ“' };\nfunction photoHtml(cls) {\nreturn SITE.photo ? '<img class=\"photo ' + (cls || '') + '\" src=\"' + esc(SITE.photo) + '\" alt=\"' + esc(SITE.name || 'Teacher') + '\">' : '<div class=\"photo ' + (cls || '') + '\">' + esc(initials(SITE.name)) + '</div>';\n}\nfunction contactItems() {\nconst out = [];\nconst ph = String(SITE.phone || '').trim();\nif (ph) {\nconst d = ph.replace(/[^\\d+]/g, ''), wa = d.replace(/^\\+/, '').replace(/^0/, '880');\nout.push('<a class=\"citem\" href=\"tel:' + esc(d) + '\"><i>' + ICON.phone + '</i><span><b>Phone</b>' + esc(ph) + '</span></a>');\nif (!String(SITE.whatsapp || '').trim()) out.push('<a class=\"citem\" href=\"https://wa.me/' + esc(wa) + '\" target=\"_blank\" rel=\"noopener\"><i>' + ICON.wa + '</i><span><b>WhatsApp</b>' + esc(ph) + '</span></a>');\n}\nconst wn = String(SITE.whatsapp || '').trim();\nif (wn) out.push('<a class=\"citem\" href=\"https://wa.me/' + esc(bdPhone(wn)) + '\" target=\"_blank\" rel=\"noopener\"><i>' + ICON.wa + '</i><span><b>WhatsApp</b>' + esc(wn) + '</span></a>');\nif (SITE.email) out.push('<a class=\"citem\" href=\"mailto:' + esc(SITE.email) + '\"><i>' + ICON.mail + '</i><span><b>Email</b>' + esc(SITE.email) + '</span></a>');\nconst c = String(SITE.contact || '').trim();\nif (c) out.push(/^https?:\\/\\//i.test(c) ? '<a class=\"citem\" href=\"' + esc(c) + '\" target=\"_blank\" rel=\"noopener\"><i>' + ICON.link + '</i><span><b>Facebook / Link</b>' + esc(c.replace(/^https?:\\/\\/(www\\.)?/i, '')) + '</span></a>' : '<div class=\"citem\"><i>' + ICON.link + '</i><span><b>Contact</b>' + esc(c) + '</span></div>');\nreturn out.join('');\n}\nfunction teacherAbout() {\nif (!SITE.name && !SITE.about) return '';\nconst ci = contactItems();\nreturn '<div class=\"sec\"><h2>à¦¶à¦¿à¦•à§à¦·à¦• à¦ªà¦°à¦¿à¦šà¦¿à¦¤à¦¿</h2></div><div class=\"card about\">' + photoHtml('big') + '<div><h2>' + esc(SITE.name || 'Your teacher') + '</h2><div class=\"mute\">' + esc([SITE.role, SITE.org].filter(Boolean).join(' Â· ')) + '</div>' +\n(SITE.about ? '<p style=\"margin:12px 0 0;white-space:pre-wrap\">' + esc(SITE.about) + '</p>' : '') +\n(SITE.education ? '<div class=\"edu\"><b>' + ICON.edu + ' à¦ªà¦¡à¦¼à¦¾à¦¶à§‹à¦¨à¦¾ Â· Education</b>' + esc(SITE.education) + '</div>' : '') +\n(ci ? '<div class=\"clist\">' + ci + '</div>' : '') + '</div></div>';\n}\nconst getMe = () => store.get('me', { name: '', roll: '' });\nfunction setMe(m) { store.set('me', m); paintNav(); }\nlet NAV_ON = 'home';\nconst NAV_ITEMS = () => [['home', 'ðŸ
', 'Home'], F().courseOn ? ['course', 'ðŸŽ“', 'Course'] : null, F().pdfOn ? ['pdf', 'ðŸ“š', 'PDF'] : null, F().pdfOn ? ['practice', 'ðŸŽ¯', 'Practice'] : null, F().qbOn ? ['qbank', 'ðŸ—‚', 'à¦ªà§à¦°à¦¶à§à¦¨ à¦¬à§à¦¯à¦¾à¦‚à¦•'] : null, F().engOn ? ['english', 'ðŸ‡¬ðŸ‡§', 'English'] : null, ['teacher', 'ðŸ‘¨â€ðŸ«', 'Teacher'], ['profile', 'ðŸ‘¤', getMe().name ? getMe().name.split(/\\s+/)[0] : 'Profile']].filter(Boolean);\nfunction paintNav(k) {\nif (k) NAV_ON = k;\nfabSync();\nconst items = NAV_ITEMS();\ndocument.getElementById('snavTop').innerHTML = items.map(([id, ic, l]) => '<button class=\"pill' + (NAV_ON === id ? ' on' : '') + '\" data-nav=\"' + id + '\">' + ic + ' ' + esc(l) + '</button>').join('');\ndocument.getElementById('snavBot').innerHTML = (items.length > 7 ? items.filter(x => x[0] !== 'teacher') : items).map(([id, ic, l]) => '<button class=\"' + (NAV_ON === id ? 'on' : '') + '\" data-nav=\"' + id + '\"><i>' + ic + '</i><span>' + esc(l) + '</span></button>').join('');\n}\nfunction showNav(on) { ['snavTop', 'snavBot'].forEach(i => document.getElementById(i).classList.toggle('hide', !on)); document.body.classList.toggle('has-bot', on); }\n/* ---------- teacher approval: a new profile waits until the teacher accepts it (only once) ---------- */\nconst gateOK = () => { if (!F().approval) return true; const me = getMe(); return !!(me.profile && me.token && me.status === 'ok'); };\nasync function gateRefresh() {\nconst me = getMe(); if (!me.roll || !me.token) return me;\ntry { const r = await api('checkStudent', me.roll, me.token); me.status = r.status || 'ok'; setMe(me); } catch (e) { if (/block/i.test(e.message)) { me.status = 'blocked'; setMe(me); } }\nreturn getMe();\n}\nasync function gatePage(from) {\nstopTimer(); paintNav(from || 'home');\nlet me = getMe();\nif (me.profile && me.token && me.status !== 'ok' && me.status !== 'rejected') me = await gateRefresh();\nif (gateOK()) { navGo(from || 'home'); return; }\nhero('ðŸ” à¦¶à¦¿à¦•à§à¦·à¦•à§‡à¦° à¦…à¦¨à§à¦®à§‹à¦¦à¦¨', 'à¦à¦‡ à¦“à¦¯à¦¼à§‡à¦¬à¦¸à¦¾à¦‡à¦Ÿ à¦¬à§à¦¯à¦¬à¦¹à¦¾à¦° à¦•à¦°à¦¤à§‡ à¦¶à¦¿à¦•à§à¦·à¦•à§‡à¦° à¦…à¦¨à§à¦®à¦¤à¦¿ à¦²à¦¾à¦—à§‡à¥¤ à¦à¦•à¦¬à¦¾à¦° à¦…à¦¨à§à¦®à¦¤à¦¿ à¦ªà§‡à¦²à§‡ à¦†à¦° à¦•à¦–à¦¨à§‹ à¦²à¦¾à¦—à¦¬à§‡ à¦¨à¦¾à¥¤', false);\nconst pending = me.profile && me.token && me.status === 'pending', rejected = me.status === 'rejected';\napp.innerHTML = '<div class=\"lift paper\"><div class=\"card gate\">' +\n(pending ? '<div class=\"gate-ic\">â³</div><h2>à¦¶à¦¿à¦•à§à¦·à¦•à§‡à¦° à¦…à¦¨à§à¦®à§‹à¦¦à¦¨à§‡à¦° à¦…à¦ªà§‡à¦•à§à¦·à¦¾à¦¯à¦¼</h2><p>' + esc(me.name) + ' (Roll ' + esc(me.roll) + '), à¦¤à§‹à¦®à¦¾à¦° à¦ªà§à¦°à§‹à¦«à¦¾à¦‡à¦² à¦¶à¦¿à¦•à§à¦·à¦•à§‡à¦° à¦•à¦¾à¦›à§‡ à¦ªà¦¾à¦
à¦¾à¦¨à§‹ à¦¹à¦¯à¦¼à§‡à¦›à§‡à¥¤ à¦¶à¦¿à¦•à§à¦·à¦• <b>Accept</b> à¦•à¦°à¦²à§‡à¦‡ à¦ªà¦°à§€à¦•à§à¦·à¦¾, PDF, English, à¦•à§‹à¦°à§à¦¸, AI à¦¸à¦¬ à¦¬à§à¦¯à¦¬à¦¹à¦¾à¦° à¦•à¦°à¦¤à§‡ à¦ªà¦¾à¦°à¦¬à§‡à¥¤</p><p class=\"small mute\">à¦¶à§à¦§à§ à¦ªà§à¦°à¦¥à¦®à¦¬à¦¾à¦° à¦…à¦¨à§à¦®à¦¤à¦¿ à¦²à¦¾à¦—à§‡à¥¤ à¦ªà¦°à§‡ à¦†à¦° à¦²à¦¾à¦—à¦¬à§‡ à¦¨à¦¾à¥¤</p><div class=\"row\" style=\"gap:8px;justify-content:center\"><button class=\"btn warm\" id=\"gtR\">ðŸ”„ à¦†à¦¬à¦¾à¦° à¦šà§‡à¦• à¦•à¦°à§‹</button>' + (SITE.phone ? '<a class=\"btn ghost\" href=\"tel:' + esc(SITE.phone) + '\">ðŸ“ž à¦¶à¦¿à¦•à§à¦·à¦•à¦•à§‡ à¦«à§‹à¦¨</a>' : '') + '</div>'\n: rejected ? '<div class=\"gate-ic\">ðŸš«</div><h2>à¦ªà§à¦°à§‹à¦«à¦¾à¦‡à¦² à¦—à§à¦°à¦¹à¦£ à¦•à¦°à¦¾ à¦¹à¦¯à¦¼à¦¨à¦¿</h2><p>à¦¶à¦¿à¦•à§à¦·à¦• à¦¤à§‹à¦®à¦¾à¦° à¦ªà§à¦°à§‹à¦«à¦¾à¦‡à¦² à¦—à§à¦°à¦¹à¦£ à¦•à¦°à§‡à¦¨à¦¨à¦¿à¥¤ à¦¶à¦¿à¦•à§à¦·à¦•à§‡à¦° à¦¸à¦¾à¦¥à§‡ à¦¯à§‹à¦—à¦¾à¦¯à§‹à¦— à¦•à¦°à§‹à¥¤</p><div class=\"row\" style=\"gap:8px;justify-content:center\"><button class=\"btn ghost\" id=\"gtR\">ðŸ”„ à¦†à¦¬à¦¾à¦° à¦šà§‡à¦• à¦•à¦°à§‹</button>' + (SITE.phone ? '<a class=\"btn\" href=\"tel:' + esc(SITE.phone) + '\">ðŸ“ž à¦¶à¦¿à¦•à§à¦·à¦•à¦•à§‡ à¦«à§‹à¦¨</a>' : '') + '</div>'\n: '<div class=\"gate-ic\">ðŸ‘¤</div><h2>à¦†à¦—à§‡ à¦ªà§à¦°à§‹à¦«à¦¾à¦‡à¦² à¦¬à¦¾à¦¨à¦¾à¦“</h2><p>à¦¨à¦¾à¦®, à¦°à§‹à¦² à¦†à¦° à¦à¦•à¦Ÿà¦¾ PIN à¦¦à¦¿à¦¯à¦¼à§‡ à¦ªà§à¦°à§‹à¦«à¦¾à¦‡à¦² à¦¬à¦¾à¦¨à¦¾à¦“à¥¤ à¦¶à¦¿à¦•à§à¦·à¦• Accept à¦•à¦°à¦²à§‡à¦‡ à¦¸à¦¬ à¦•à¦¿à¦›à§ à¦–à§à¦²à§‡ à¦¯à¦¾à¦¬à§‡à¥¤</p><div class=\"row\" style=\"gap:8px;justify-content:center\"><button class=\"btn warm\" id=\"gtP\">ðŸ‘¤ à¦ªà§à¦°à§‹à¦«à¦¾à¦‡à¦² à¦¬à¦¾à¦¨à¦¾à¦“ / à¦²à¦—à¦‡à¦¨</button></div>') +\n'</div></div>';\nconst r = document.getElementById('gtR'); if (r) r.onclick = async () => { r.disabled = true; r.textContent = 'â³ à¦šà§‡à¦• à¦•à¦°à¦›à¦¿â€¦'; const m = await gateRefresh(); if (gateOK()) { confetti(); toast('ðŸŽ‰ à¦¶à¦¿à¦•à§à¦·à¦• Accept à¦•à¦°à§‡à¦›à§‡à¦¨! à¦¸à§à¦¬à¦¾à¦—à¦¤à¦®, ' + m.name); navGo(from || 'home'); } else { r.disabled = false; r.textContent = 'ðŸ”„ à¦†à¦¬à¦¾à¦° à¦šà§‡à¦• à¦•à¦°à§‹'; toast(m.status === 'rejected' ? 'à¦—à§à¦°à¦¹à¦£ à¦•à¦°à¦¾ à¦¹à¦¯à¦¼à¦¨à¦¿' : 'à¦à¦–à¦¨à§‹ à¦…à¦ªà§‡à¦•à§à¦·à¦¾à¦¯à¦¼ à¦†à¦›à§‡'); } };\nconst p = document.getElementById('gtP'); if (p) p.onclick = () => studentProfile();\n}\nfunction navGo(k) {\nif (cleanupExam) { toast('à¦†à¦—à§‡ à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦œà¦®à¦¾ à¦¦à¦¾à¦“'); return; }\ncloseModal();\nif (BLOCKED && k !== 'teacher') { blockPage(); return; }\nif (!gateOK() && !['profile', 'guardian', 'teacher'].includes(k)) { gatePage(k); return; }\n({ home: studentHome, pdf: pdfLibrary, ai: aiChat, teacher: teacherPage, profile: studentProfile, course: coursePage, english: englishPage, study: studyPage, memo: memoPage, guardian: guardianPage, chat: openChat, practice: practicePage, contact: contactTeacher, qbank: qbankPage })[k]();\n}\n/* ---------- student fully blocked: the teacher has blocked this roll, so the whole app is locked (not only exams) ---------- */\nfunction blockPage() {\nBLOCKED = true; stopTimer(); try { if (typeof cleanupExam === 'function') { cleanupExam(); cleanupExam = null; } } catch (e) {}\nconst me = getMe(); showNav(false); paintNav('home');\nhero('ðŸ”’ Access à¦¬à¦¨à§à¦§', 'à¦¶à¦¿à¦•à§à¦·à¦• à¦¤à§‹à¦®à¦¾à¦° à¦°à§‹à¦² block à¦•à¦°à§‡ à¦°à§‡à¦–à§‡à¦›à§‡à¦¨à¥¤', false);\napp.innerHTML = '<div class=\"lift paper\"><div class=\"card gate\"><div class=\"gate-ic\">ðŸ”’</div><h2>à¦¤à§‹à¦®à¦¾à¦° Access à¦¬à¦¨à§à¦§ à¦•à¦°à¦¾ à¦¹à¦¯à¦¼à§‡à¦›à§‡</h2>' +\n'<p>à¦¶à¦¿à¦•à§à¦·à¦• <b>Roll ' + esc(me.roll || '') + '</b> à¦•à§‡ block à¦•à¦°à§‡à¦›à§‡à¦¨à¥¤ à¦à¦–à¦¨ à¦ªà¦°à§€à¦•à§à¦·à¦¾, à¦¬à¦‡ à¦ªà¦¡à¦¼à¦¾, Question Bank, AI, PDF — <b>à¦•à§‹à¦¨à§‹ à¦•à¦¿à¦›à§à¦‡</b> à¦¬à§à¦¯à¦¬à¦¹à¦¾à¦° à¦•à¦°à¦¾ à¦¯à¦¾à¦¬à§‡ à¦¨à¦¾à¥¤</p>' +\n'<p class=\"small mute\">à¦­à§à¦² à¦¹à¦²à§‡ à¦¶à¦¿à¦•à§à¦·à¦•à§‡à¦° à¦¸à¦¾à¦¥à§‡ à¦¯à§‹à¦—à¦¾à¦¯à§‹à¦— à¦•à¦°à§‹à¥¤ à¦¶à¦¿à¦•à§à¦·à¦• Unblock à¦•à¦°à¦²à§‡à¦‡ à¦†à¦¬à¦¾à¦° à¦¸à¦¬ à¦–à§à¦²à§‡ à¦¯à¦¾à¦¬à§‡à¥¤</p>' +\n'<div class=\"row\" style=\"gap:8px;justify-content:center;margin-top:10px\"><button class=\"btn warm\" id=\"blkR\">ðŸ”„ à¦†à¦¬à¦¾à¦° à¦šà§‡à¦• à¦•à¦°à§‹</button>' + (SITE.phone ? '<a class=\"btn ghost\" href=\"tel:' + esc(SITE.phone) + '\">ðŸ“ž à¦¶à¦¿à¦•à§à¦·à¦•à¦•à§‡ à¦«à§‹à¦¨</a>' : '') + '</div>' +\n'</div></div>';\nconst r = document.getElementById('blkR'); if (r) r.onclick = async () => {\nr.disabled = true; r.textContent = 'â³ à¦šà§‡à¦• à¦•à¦°à¦›à¦¿â€¦';\ntry { const me2 = getMe(); const c = await _api('checkStudent', me2.roll, me2.token || '');\nif (c && !c.blocked && c.status !== 'blocked') { BLOCKED = false; me2.status = c.status || 'ok'; setMe(me2); showNav(mode === 'student'); toast('âœ… à¦¶à¦¿à¦•à§à¦·à¦• Unblock à¦•à¦°à§‡à¦›à§‡à¦¨!'); confetti(); navGo('home'); return; } }\ncatch (e) {}\nr.disabled = false; r.textContent = 'ðŸ”„ à¦†à¦¬à¦¾à¦° à¦šà§‡à¦• à¦•à¦°à§‹'; toast('à¦à¦–à¦¨à§‹ block à¦•à¦°à¦¾ à¦†à¦›à§‡'); };\n}\nconst F = () => Object.assign({ qbOn: true, pdfOn: true, autoExp: true, stuGen: true, aiChat: true, profiles: true, courseOn: true, engOn: true, studyOn: true, guardOn: true, homeChat: true, matesOn: true, autoGuard: false, approval: false, sections: ['ssc', 'hsc', 'admission', 'bcs'] }, SITE.flags || {});\nconst secOn = k => k === 'other' || F().sections.includes(k);\nconst scoreMsg = p => p >= 80 ? ['ðŸ† à¦…à¦¸à¦¾à¦§à¦¾à¦°à¦£! Outstanding!', 'à¦¤à§à¦®à¦¿ à¦…à¦¸à¦¾à¦§à¦¾à¦°à¦£ à¦•à¦°à§‡à¦›à§‹! à¦à¦­à¦¾à¦¬à§‡à¦‡ à¦šà¦¾à¦²à¦¿à¦¯à¦¼à§‡ à¦¯à¦¾à¦“, à¦¤à§à¦®à¦¿à¦‡ à¦¸à§‡à¦°à¦¾à¥¤ ðŸŒŸ', 'great']\n: p >= 70 ? ['ðŸŽ‰ à¦…à¦­à¦¿à¦¨à¦¨à§à¦¦à¦¨! Congratulations!', 'à¦–à§à¦¬ à¦­à¦¾à¦²à§‹ à¦•à¦°à§‡à¦›à§‹! à¦†à¦°à§‡à¦•à¦Ÿà§ à¦šà§‡à¦·à§à¦Ÿà¦¾à¦¯à¦¼ à§®à§¦% à¦ªà¦¾à¦° à¦•à¦°à§‡ à¦…à¦¸à¦¾à¦§à¦¾à¦°à¦£ à¦¹à¦¬à§‡à¥¤', 'congrats']\n: p >= 60 ? ['ðŸ‘ Good! à¦­à¦¾à¦²à§‹ à¦•à¦°à§‡à¦›à§‹', 'à¦­à¦¾à¦²à§‹ à¦¹à¦¯à¦¼à§‡à¦›à§‡à¥¤ à¦­à§à¦²à¦—à§à¦²à§‹ à¦¦à§‡à¦–à§‡ à¦¨à¦¾à¦“, à¦¤à¦¾à¦¹à¦²à§‡ à¦ªà¦°à§‡à¦° à¦¬à¦¾à¦° à§­à§¦% à¦ªà¦¾à¦° à¦¹à¦¬à§‡à¥¤', 'good']\n: p >= 40 ? ['ðŸ™‚ à¦­à¦¾à¦²à§‹, à¦•à¦¿à¦¨à§à¦¤à§ à¦†à¦°à§‹ à¦ªà¦¡à¦¼à¦¤à§‡ à¦¹à¦¬à§‡', 'à¦šà¦²à¦¨à¦¸à¦‡ à¦¹à¦¯à¦¼à§‡à¦›à§‡, à¦•à¦¿à¦¨à§à¦¤à§ à¦†à¦°à§‹ à¦ªà¦¡à¦¼à¦¤à§‡ à¦¹à¦¬à§‡à¥¤ à¦­à§à¦² à¦ªà§à¦°à¦¶à§à¦¨à¦—à§à¦²à§‹à¦° à¦¬à§à¦¯à¦¾à¦–à§à¦¯à¦¾ à¦ªà¦¡à¦¼à§‡ à¦†à¦¬à¦¾à¦° à¦ªà§à¦°à§à¦¯à¦¾à¦•à¦Ÿà¦¿à¦¸ à¦•à¦°à§‹à¥¤', 'try']\n: p >= 30 ? ['âš
ï¸ à¦–à¦¾à¦°à¦¾à¦ª à¦¹à¦¯à¦¼à§‡à¦›à§‡, à¦…à¦¨à§‡à¦• à¦ªà¦¡à¦¼à¦¤à§‡ à¦¹à¦¬à§‡', 'à¦«à¦² à¦­à¦¾à¦²à§‹ à¦¹à¦¯à¦¼à¦¨à¦¿à¥¤ à¦…à¦¨à§‡à¦• à¦ªà¦¡à¦¼à¦¤à§‡ à¦¹à¦¬à§‡à¥¤ à¦ªà§à¦°à¦¤à¦¿à¦¦à¦¿à¦¨ à¦¨à¦¿à¦¯à¦¼à¦® à¦•à¦°à§‡ à¦ªà¦¡à¦¼à§‹, à¦¬à§à¦¯à¦¾à¦–à§à¦¯à¦¾à¦—à§à¦²à§‹ à¦­à¦¾à¦²à§‹ à¦•à¦°à§‡ à¦¬à§à¦à§‡ à¦¨à¦¾à¦“à¥¤', 'study']\n: ['ðŸ“– à¦–à§à¦¬ à¦–à¦¾à¦°à¦¾à¦ª à¦¹à¦¯à¦¼à§‡à¦›à§‡, à¦…à¦¨à§‡à¦• à¦¬à§‡à¦¶à¦¿ à¦ªà¦¡à¦¼à¦¤à§‡ à¦¹à¦¬à§‡', 'à¦¹à¦¾à¦² à¦›à§‡à¦¡à¦¼à§‹ à¦¨à¦¾! à¦•à¦¿à¦¨à§à¦¤à§ à¦à¦–à¦¨ à¦¥à§‡à¦•à§‡ à¦…à¦¨à§‡à¦• à¦¬à§‡à¦¶à¦¿ à¦ªà¦¡à¦¼à¦¤à§‡ à¦¹à¦¬à§‡à¥¤ à¦¬à¦‡ à¦†à¦¬à¦¾à¦° à¦¶à§à¦°à§ à¦¥à§‡à¦•à§‡ à¦ªà¦¡à¦¼à§‹, à¦¤à¦¾à¦°à¦ªà¦° à¦†à¦¬à¦¾à¦° à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦¦à¦¾à¦“à¥¤', 'study'];\n\nfunction progressSvg(list) {\nconst pts = list.filter(r => r.checked).slice().sort((a, b) => a.time - b.time).slice(-15);\nif (pts.length < 2) return '<p class=\"small mute\" style=\"margin:6px 0 0\">à§¨à¦Ÿà¦¾ à¦¬à¦¾ à¦¬à§‡à¦¶à¦¿ à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦¦à¦¿à¦²à§‡ à¦à¦–à¦¾à¦¨à§‡ à¦¤à§‹à¦®à¦¾à¦° à¦…à¦—à§à¦°à¦—à¦¤à¦¿à¦° à¦—à§à¦°à¦¾à¦« à¦¦à§‡à¦–à¦¾ à¦¯à¦¾à¦¬à§‡à¥¤</p>';\nconst W = 640, H = 200, L = 34, R = 14, T = 14, B = 30, n = pts.length;\nconst x = i => L + (W - L - R) * (n === 1 ? 0.5 : i / (n - 1)), y = p => T + (H - T - B) * (1 - Math.max(0, Math.min(100, p)) / 100);\nconst line = pts.map((r, i) => (i ? 'L' : 'M') + x(i).toFixed(1) + ' ' + y(r.percent).toFixed(1)).join(' ');\nconst area = line + ' L' + x(n - 1).toFixed(1) + ' ' + (H - B) + ' L' + x(0).toFixed(1) + ' ' + (H - B) + ' Z';\nconst grid = [0, 25, 50, 75, 100].map(g => '<line x1=\"' + L + '\" x2=\"' + (W - R) + '\" y1=\"' + y(g) + '\" y2=\"' + y(g) + '\" stroke=\"#dde6e8\" stroke-dasharray=\"' + (g % 50 ? '3 4' : '0') + '\"/><text x=\"' + (L - 6) + '\" y=\"' + (y(g) + 4) + '\" text-anchor=\"end\" font-size=\"11\" fill=\"#5a6f75\">' + g + '</text>').join('');\nconst dots = pts.map((r, i) => '<circle cx=\"' + x(i) + '\" cy=\"' + y(r.percent) + '\" r=\"4.5\" fill=\"#fff\" stroke=\"' + (r.percent >= 60 ? '#1d7a4c' : r.percent >= 40 ? '#0f6e80' : '#c2361f') + '\" stroke-width=\"2.5\"><title>' + esc(r.examTitle) + ': ' + r.percent + '%</title></circle>' + (n <= 8 ? '<text x=\"' + x(i) + '\" y=\"' + (y(r.percent) - 9) + '\" text-anchor=\"middle\" font-size=\"11\" font-weight=\"700\" fill=\"#10262c\">' + Math.round(r.percent) + '</text>' : '')).join('');\nconst first = pts[0].percent, last = pts[n - 1].percent, diff = Math.round(last - first);\nreturn '<div class=\"prog\"><svg viewBox=\"0 0 ' + W + ' ' + H + '\" role=\"img\" aria-label=\"Progress graph\"><defs><linearGradient id=\"pg\" x1=\"0\" y1=\"0\" x2=\"0\" y2=\"1\"><stop offset=\"0\" stop-color=\"#0f6e80\" stop-opacity=\".25\"/><stop offset=\"1\" stop-color=\"#0f6e80\" stop-opacity=\"0\"/></linearGradient></defs>' + grid +\n'<path d=\"' + area + '\" fill=\"url(#pg)\"/><path d=\"' + line + '\" fill=\"none\" stroke=\"#0f6e80\" stroke-width=\"3\" stroke-linejoin=\"round\" stroke-linecap=\"round\"/>' + dots + '<text x=\"' + L + '\" y=\"' + (H - 8) + '\" font-size=\"11\" fill=\"#5a6f75\">à¦ªà§à¦°à¦¥à¦® à¦ªà¦°à§€à¦•à§à¦·à¦¾</text><text x=\"' + (W - R) + '\" y=\"' + (H - 8) + '\" text-anchor=\"end\" font-size=\"11\" fill=\"#5a6f75\">à¦¸à¦°à§à¦¬à¦¶à§‡à¦·</text></svg>' +\n'<div class=\"small\" style=\"margin-top:4px\">' + (diff > 0 ? 'ðŸ“ˆ à¦ªà§à¦°à¦¥à¦® à¦¥à§‡à¦•à§‡ <b style=\"color:var(--ok)\">' + diff + '%</b> à¦‰à¦¨à§à¦¨à¦¤à¦¿ à¦¹à¦¯à¦¼à§‡à¦›à§‡à¥¤ à¦¦à¦¾à¦°à§à¦£!' : diff < 0 ? 'ðŸ“‰ à¦†à¦—à§‡à¦° à¦šà§‡à¦¯à¦¼à§‡ ' + (-diff) + '% à¦•à¦®à¥¤ à¦­à§à¦²à¦—à§à¦²à§‹ à¦¦à§‡à¦–à§‡ à¦†à¦¬à¦¾à¦° à¦šà§‡à¦·à§à¦Ÿà¦¾ à¦•à¦°à§‹, à¦ªà¦¾à¦°à¦¬à§‡!' : 'à¦à¦•à¦‡ à¦°à¦•à¦® à¦†à¦›à§‡à¥¤ à¦†à¦°à§‡à¦•à¦Ÿà§ à¦šà§‡à¦·à§à¦Ÿà¦¾à¦¯à¦¼ à¦†à¦°à§‹ à¦­à¦¾à¦²à§‹ à¦¹à¦¬à§‡!') + '</div></div>';\n}\nfunction subjBars(list) {\nconst by = {}; list.filter(r => r.checked).forEach(r => { const k = subKey(r.subj || 'other'); (by[k] = by[k] || []).push(r.percent); });\nconst ks = Object.keys(by); if (!ks.length) return '';\nreturn '<div style=\"margin-top:14px\"><b class=\"small\">à¦¬à¦¿à¦·à¦¯à¦¼ à¦­à¦¿à¦¤à§à¦¤à¦¿à¦• à¦—à¦¡à¦¼</b>' + ks.map(k => { const a = Math.round(by[k].reduce((s, v) => s + v, 0) / by[k].length); return '<div class=\"qrow\" style=\"grid-template-columns:120px 1fr 48px\"><span class=\"small\">' + esc(subLabel(k)) + '</span><div class=\"meter\" style=\"align-self:center\"><i style=\"width:' + a + '%;background:' + (a >= 60 ? 'var(--ok)' : a >= 40 ? 'var(--teal2)' : 'var(--bad)') + '\"></i></div><b class=\"n small\" style=\"text-align:right\">' + a + '%</b></div>'; }).join('') + '</div>';\n}\nconst myTok = roll => { const me = getMe(); return me.roll && String(me.roll).toLowerCase() === String(roll).toLowerCase() ? me.token || '' : ''; };\nasync function myResultsHtml(roll, pre) {\nlet list;\ntry { list = pre || await api('getMyResults', roll, myTok(roll)); }\ncatch (e) { return '<p class=\"notice err\" style=\"margin-top:10px\">ðŸ”’ ' + esc(e.message) + '</p><button class=\"btn sm\" data-gologin=\"1\">à¦ªà§à¦°à§‹à¦«à¦¾à¦‡à¦²à§‡ à¦²à¦—à¦‡à¦¨</button>'; }\nif (!list.length) return '<p class=\"mute small\" style=\"margin:10px 0 0\">à¦à¦–à¦¨à§‹ à¦•à§‹à¦¨à§‹ à¦°à§‡à¦œà¦¾à¦²à§à¦Ÿ à¦¨à§‡à¦‡à¥¤ No result yet for roll ' + esc(roll) + '.</p>';\nconst fin = list.filter(r => r.checked), avg = fin.length ? Math.round(fin.reduce((a, r) => a + r.percent, 0) / fin.length) : 0, best = fin.length ? Math.max(...fin.map(r => r.percent)) : 0;\nconst ranked = fin.filter(r => r.rank), bestRank = ranked.length ? Math.min(...ranked.map(r => r.rank)) : 0;\nreturn '<div class=\"stats\" style=\"margin:4px 0 6px\"><div class=\"stat\"><b>' + list.length + '</b><span>à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦¦à¦¿à¦¯à¦¼à§‡à¦›à§‡</span></div><div class=\"stat\"><b>' + (fin.length ? avg + '%' : '—') + '</b><span>à¦—à¦¡à¦¼ à¦®à¦¾à¦°à§à¦•</span></div><div class=\"stat\"><b>' + (fin.length ? best + '%' : '—') + '</b><span>à¦¸à¦°à§à¦¬à§‹à¦šà§à¦š</span></div>' + (bestRank ? '<div class=\"stat\"><b>#' + bestRank + '</b><span>à¦¸à§‡à¦°à¦¾ à¦…à¦¬à¦¸à§à¦¥à¦¾à¦¨</span></div>' : '') + (fin.length ? '<div class=\"stat\"><b style=\"font-size:20px\">' + scoreMsg(avg)[0] + '</b><span>à¦…à¦¬à¦¸à§à¦¥à¦¾</span></div>' : '') + '</div>' +\n'<div class=\"card\" style=\"margin:12px 0;box-shadow:none\"><b>ðŸ“ˆ à¦…à¦—à§à¦°à¦—à¦¤à¦¿ (Progress)</b>' + progressSvg(list) + subjBars(list) + '</div>' +\n'<div class=\"scroll\" style=\"margin-top:10px\"><table class=\"stack\"><thead><tr><th>Exam</th><th class=\"n\">Marks</th><th class=\"n\">%</th><th class=\"n\">à¦…à¦¬à¦¸à§à¦¥à¦¾à¦¨</th><th>Status</th><th></th></tr></thead><tbody>' +\nlist.map(r => '<tr><td data-l=\"Exam\"><b>' + esc(r.examTitle) + '</b><div class=\"small mute\">' + esc(fmtTime(r.time)) + '</div></td><td class=\"n\" data-l=\"Marks\">' + num(r.score) + ' / ' + num(r.total) + '</td><td class=\"n\" data-l=\"%\">' + (r.checked ? '<b>' + r.percent + '%</b>' : '—') + '</td><td class=\"n\" data-l=\"à¦…à¦¬à¦¸à§à¦¥à¦¾à¦¨\">' + (r.checked && r.rank ? '<span class=\"rank' + (r.rank <= 3 ? ' g' + r.rank : '') + '\">' + r.rank + '</span><span class=\"small mute\"> / ' + r.of + '</span>' : '—') + '</td><td data-l=\"Status\">' + (r.checked ? '<span class=\"tag open\">Final</span>' : '<span class=\"tag warn\">à¦²à¦¿à¦–à¦¿à¦¤ à¦…à¦‚à¦¶ à¦à¦–à¦¨à§‹ à¦¦à§‡à¦–à¦¾ à¦¹à¦¯à¦¼à¦¨à¦¿</span>') + (r.checked ? '<div class=\"small\" style=\"margin-top:4px\">' + scoreMsg(r.percent)[0] + '</div>' : '') + (r.note ? '<div class=\"tnote\">ðŸ’¬ <b>à¦¶à¦¿à¦•à§à¦·à¦•:</b> ' + esc(r.note) + '</div>' : '') + '</td><td data-l=\"\">' + (r.id && !pre ? '<button class=\"btn sm ghost\" data-rev=\"' + esc(r.id) + '\">à¦‰à¦¤à§à¦¤à¦° à¦¦à§‡à¦–à§‹</button>' : '') + '</td></tr>').join('') + '</tbody></table></div>';\n}\nfunction wireReview(root, roll) {\nroot.querySelectorAll('[data-gologin]').forEach(b => b.onclick = () => studentProfile());\nroot.querySelectorAll('[data-rev]').forEach(b => b.onclick = async () => {\nb.disabled = true;\ntry { const r = await api('getMyReview', b.dataset.rev, roll, myTok(roll)); showResult({ title: r.title }, r, r.name, true); }\ncatch (e) { toast(e.message); b.disabled = false; }\n});\n}\n\n\n/* ---------- chapter-wise order inside a subject ---------- */\nconst BN_DIG = { 'à§¦': 0, 'à§§': 1, 'à§¨': 2, 'à§©': 3, 'à§ª': 4, 'à§«': 5, 'à§¬': 6, 'à§­': 7, 'à§®': 8, 'à§¯': 9 };\nconst toEnNum = s => String(s || '').replace(/[à§¦-à§¯]/g, d => BN_DIG[d]);\nfunction chapOf(text) {\nconst t = toEnNum(text).trim();\nconst m = t.match(/(?:chapter|chap|ch|unit|lesson|à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼|à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼|à¦…à¦ƒ|à¦ªà¦¾à¦
)\\s*[-:.#]?\\s*(\\d+)/i);\nif (m) return { n: +m[1], label: 'à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼ ' + String(+m[1]).replace(/\\d/g, d => 'à§¦à§§à§¨à§©à§ªà§«à§¬à§­à§®à§¯'[d]) };\nreturn null;\n}\nfunction examChap(x) {\nconst c = String(x.chapter == null ? '' : x.chapter);\nif (c === '0') return { n: 0, label: 'à¦ªà§à¦°à§‹ à¦¬à¦¿à¦·à¦¯à¦¼ (à¦¸à¦¬ à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼)', whole: true };\nif (/^\\d+$/.test(c)) return { n: +c, label: 'à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼ ' + bnNum(+c) };\nreturn chapOf((x.subject || '') + ' ' + (x.title || ''));\n}\nconst bnNum = n => String(n).replace(/\\d/g, d => 'à§¦à§§à§¨à§©à§ªà§«à§¬à§­à§®à§¯'[d]);\nfunction groupByChapter(list, textOf, render) {\nconst groups = {};\nlist.forEach(x => { const v = textOf(x), c = v && typeof v === 'object' ? v : chapOf(v); const key = c ? 'c' + String(c.n).padStart(4, '0') : 'z'; (groups[key] = groups[key] || { label: c ? (c.whole ? 'ðŸ“š ' : 'ðŸ“– ') + c.label : 'ðŸ“– à¦…à¦¨à§à¦¯à¦¾à¦¨à§à¦¯ / à¦¸à¦¾à¦§à¦¾à¦°à¦£', items: [] }).items.push(x); });\nconst keys = Object.keys(groups).sort();\nif (keys.length === 1 && keys[0] === 'z') return '<div class=\"grid\">' + list.map(render).join('') + '</div>';\nreturn keys.map(k => '<div class=\"chap' + (k === 'c0000' ? ' whole' : '') + '\"><div class=\"chap-h\"><b>' + esc(groups[k].label) + '</b><span>' + groups[k].items.length + '</span></div><div class=\"grid\">' + groups[k].items.map(render).join('') + '</div></div>').join('');\n}\nfunction groupBySubject(list, render) {\nconst groups = {};\nlist.forEach(x => { const k = subKey(x.subj); (groups[k] = groups[k] || []).push(x); });\nconst keys = Object.keys(groups);\nif (keys.length < 2) return '<div class=\"grid\">' + list.map(render).join('') + '</div>';\nreturn keys.map(k => '<div class=\"chap\"><div class=\"chap-h sub-' + k + '\"><b>' + esc(subLabel(k)) + '</b><span>' + groups[k].length + '</span></div><div class=\"grid\">' + groups[k].map(render).join('') + '</div></div>').join('');\n}\n\nfunction groupBySection(list, render) {\nconst groups = {};\nlist.forEach(x => { const k = secKey(x.section); (groups[k] = groups[k] || []).push(x); });\nconst keys = SECTIONS.map(s => s[0]).filter(k => groups[k]);\nif (keys.length < 2) return groupBySubject(list, render);\nreturn keys.map(k => { const s = SECTIONS.find(z => z[0] === k); return '<div class=\"secgrp sect-' + k + '\"><div class=\"secgrp-h\"><i>' + s[1] + '</i><b>' + esc(s[2]) + '</b><span>' + groups[k].length + ' à¦Ÿà¦¿</span></div>' + groupBySubject(groups[k], render) + '</div>'; }).join('');\n}\nconst classSection = c => { c = String(c || '').toLowerCase(); return /hsc|11|12|à¦à¦•à¦¾à¦¦à¦¶|à¦¦à§à¦¬à¦¾à¦¦à¦¶|inter/.test(c) ? 'hsc' : /ssc|\\b9\\b|\\b10\\b|à¦¨à¦¬à¦®|à¦¦à¦¶à¦®/.test(c) ? 'ssc' : /admission|à¦­à¦°à§à¦¤à¦¿|university|medical/.test(c) ? 'admission' : /bcs|job|à¦šà¦¾à¦•à¦°à¦¿/.test(c) ? 'bcs' : ''; };\nlet PRAC_FROM = 'pdf';\nlet LAST_EXAMS = null;\nconst examCardHtml = x => '<div class=\"card exam-card\"><div class=\"row\" style=\"gap:6px\"><span class=\"tag sect-' + secKey(x.section) + '\">' + esc(secLabel(x.section)) + '</span><span class=\"tag sub-' + subKey(x.subj) + '\">' + esc(subLabel(x.subj)) + '</span>' + (() => { const c = examChap(x); return c ? '<span class=\"tag chtag' + (c.whole ? ' whole' : '') + '\">' + (c.whole ? 'ðŸ“š à¦ªà§à¦°à§‹ à¦¬à¦¿à¦·à¦¯à¦¼' : 'ðŸ“– ' + esc(c.label)) + '</span>' : ''; })() + (x.subject ? '<span class=\"tag\">' + esc(x.subject) + '</span>' : '') + '</div><h3>' + esc(x.title) + '</h3>' +\n'<div class=\"meta\"><span>' + ICON.q + ' ' + x.count + ' questions</span><span>' + ICON.marks + ' ' + num(x.marks || x.count) + ' marks</span><span>' + ICON.clock + ' ' + (x.minutes ? x.minutes + ' min' : 'No time limit') + '</span>' + (x.neg > 0 ? '<span style=\"color:var(--bad);font-weight:600\">âš
 à¦­à§à¦² à¦‰à¦¤à§à¦¤à¦°à§‡ ' + negTxt(x.neg) + '</span>' : '') + (x.lock ? '<span>ðŸ”’ à¦‰à¦¤à§à¦¤à¦° à¦¬à¦¦à¦²à¦¾à¦¨à§‹ à¦¯à¦¾à¦¬à§‡ à¦¨à¦¾</span>' : '') + '</div>' +\n'<button class=\"btn\" data-start=\"' + esc(x.id) + '\">Start exam â†’</button></div>';\nfunction startExam(x) {\nif (!x) return;\nconst me = getMe();\nif (!me.name || !me.roll) { toast('à¦†à¦—à§‡ à¦‰à¦ªà¦°à§‡ à¦¨à¦¾à¦® à¦†à¦° à¦°à§‹à¦² à¦²à¦¿à¦–à§‡ Save à¦•à¦°à§‹'); const n = document.getElementById('sName'); if (n) { n.scrollIntoView({ block: 'center' }); n.focus(); } else navGo('home'); return; }\nconst m = modal('<h3>' + esc(x.title) + '</h3><p class=\"mute\">' + x.count + ' questions Â· ' + num(x.marks || x.count) + ' marks Â· ' + (x.minutes ? x.minutes + ' minutes. à¦¸à¦®à¦¯à¦¼ à¦¶à§‡à¦· à¦¹à¦²à§‡ à¦¨à¦¿à¦œà§‡ à¦¥à§‡à¦•à§‡à¦‡ à¦œà¦®à¦¾ à¦¹à¦¯à¦¼à§‡ à¦¯à¦¾à¦¬à§‡à¥¤' : 'no time limit.') + '</p>' + (x.neg > 0 ? '<p class=\"notice err\">âš
 à¦¨à§‡à¦—à§‡à¦Ÿà¦¿à¦­ à¦®à¦¾à¦°à§à¦•à¦¿à¦‚: à¦ªà§à¦°à¦¤à¦¿à¦Ÿà¦¿ à¦­à§à¦² à¦‰à¦¤à§à¦¤à¦°à§‡à¦° à¦œà¦¨à§à¦¯ ' + num(x.neg) + ' à¦®à¦¾à¦°à§à¦• à¦•à¦¾à¦Ÿà¦¾ à¦¯à¦¾à¦¬à§‡à¥¤ à¦‰à¦¤à§à¦¤à¦° à¦¨à¦¾ à¦¦à¦¿à¦²à§‡ à¦•à¦¾à¦Ÿà¦¾ à¦¯à¦¾à¦¬à§‡ à¦¨à¦¾à¥¤</p>' : '') + '<p>Name: <b>' + esc(me.name) + '</b> Â· Roll: <b>' + esc(me.roll) + '</b></p><div class=\"row\"><button class=\"btn\" id=\"go\">à¦¶à§à¦°à§ à¦•à¦°à§‹</button><button class=\"btn ghost\" id=\"no\">Cancel</button></div>');\nm.querySelector('#no').onclick = closeModal;\nm.querySelector('#go').onclick = async ev => {\nev.target.disabled = true;\ntry { const ok = await api('checkStudent', me.roll, me.token || ''); closeModal(); if (F().approval && ok.status && ok.status !== 'ok') { const m2 = getMe(); m2.status = ok.status; setMe(m2); return gatePage('home'); } takeExam(x.id, ok.name || me.name, me.roll); }\ncatch (er) { closeModal(); const mm = modal('<h3>à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦¦à§‡à¦“à¦¯à¦¼à¦¾ à¦¯à¦¾à¦šà§à¦›à§‡ à¦¨à¦¾</h3><p class=\"notice err\">' + esc(er.message) + '</p><div class=\"row\"><button class=\"btn\" id=\"pp\">à¦ªà§à¦°à§‹à¦«à¦¾à¦‡à¦² / à¦²à¦—à¦‡à¦¨</button><button class=\"btn ghost\" id=\"no\">Close</button></div>'); mm.querySelector('#no').onclick = closeModal; mm.querySelector('#pp').onclick = () => { closeModal(); studentProfile(); }; }\n};\n}\n/* ---------- a tapped section card opens its own page: SSC / HSC / Admission / BCS, exams arranged by subject + chapter ---------- */\nasync function examSectionPage(sec) {\nsec = secKey(sec);\nstopTimer(); await siteReady; paintNav('home');\nif (!gateOK()) return gatePage('home');\nconst sl = secLabel(sec), sic = (SECTIONS.find(([k]) => k === sec) || ['', 'ðŸ“'])[1];\nhero(sic + ' ' + sl + ' à¦ªà¦°à§€à¦•à§à¦·à¦¾', sl + ' à¦à¦° à¦¸à¦¬ à¦šà¦²à¦®à¦¾à¦¨ à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦¬à¦¿à¦·à¦¯à¦¼ à¦…à¦¨à§à¦¯à¦¾à¦¯à¦¼à§€ à¦¸à¦¾à¦œà¦¾à¦¨à§‹ à¦†à¦›à§‡à¥¤ à¦¬à¦¿à¦·à¦¯à¦¼ à¦¬à¦¾ à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼ à¦¬à§‡à¦›à§‡ à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦¦à¦¾à¦“à¥¤', true);\napp.innerHTML = '<div class=\"lift\"><div class=\"crumb\"><button class=\"crumb-b\" data-home=\"1\">ðŸ
 à¦¹à§‹à¦®</button><span class=\"crumb-s\">â€º</span><span class=\"crumb-c\">' + esc(sl) + '</span></div><div class=\"card\"><div class=\"empty\">Loadingâ€¦</div></div></div>';\nlet exams;\ntry {\nexams = LAST_EXAMS || await api('listOpenExams');\nLAST_EXAMS = exams;\nexams = exams.filter(x => secOn(secKey(x.section)) && secKey(x.section) === sec);\n} catch (e) { app.innerHTML = '<div class=\"lift\"><div class=\"crumb\"><button class=\"crumb-b\" data-home=\"1\">ðŸ
 à¦¹à§‹à¦®</button></div><div class=\"notice err\">' + esc(e.message) + '</div></div>'; app.querySelector('[data-home]').onclick = studentHome; return; }\nconst me = getMe();\nconst meBar = me.name && me.roll ? '' : '<div class=\"card\" style=\"margin-bottom:12px\"><p class=\"small mute\" style=\"margin:0\">à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦¦à¦¿à¦¤à§‡ à¦†à¦—à§‡ <button class=\"btn sm ghost\" data-home=\"1\">à¦¨à¦¾à¦® à¦†à¦° à¦°à§‹à¦²</button> à¦¦à¦¾à¦“à¥¤</p></div>';\napp.innerHTML = '<div class=\"lift\"><div class=\"crumb\"><button class=\"crumb-b\" data-home=\"1\">ðŸ
 à¦¹à§‹à¦®</button><span class=\"crumb-s\">â€º</span><span class=\"crumb-c\">' + sic + ' ' + esc(sl) + '</span></div>' +\n'<div class=\"sec\"><h2>' + sic + ' ' + esc(sl) + ' à¦ªà¦°à§€à¦•à§à¦·à¦¾</h2><span class=\"tag\">' + exams.length + '</span></div>' + meBar +\n'<div class=\"subs\" id=\"ssubs\"></div><div class=\"subs chips-ch\" id=\"schs\"></div><div id=\"sExamBox\"></div>' +\n'<div class=\"row\" style=\"margin-top:14px\"><button class=\"btn ghost\" data-home=\"1\">â† à¦¹à§‹à¦®à§‡ à¦«à¦¿à¦°à§‡ à¦¯à¦¾à¦“</button></div></div>';\nlet sub = 'all', chf = 'all';\nconst draw = () => {\nconst sc = {}; exams.forEach(x => { const k = subKey(x.subj); sc[k] = (sc[k] || 0) + 1; });\nObject.keys(sc).forEach(k => { if (!secSubs(sec).includes(k)) { sc.other = (sc.other || 0) + sc[k]; } });\nif (sub !== 'all' && !sc[sub]) sub = 'all';\ndocument.getElementById('ssubs').innerHTML = '<span class=\"subs-h\">à¦¬à¦¿à¦·à¦¯à¦¼:</span>' + [['all', 'âœ¨', 'à¦¸à¦¬ à¦¬à¦¿à¦·à¦¯à¦¼', '', exams.length]].concat(SUBJECTS.filter(([k]) => secSubs(sec).includes(k) && (k !== 'other' || sc.other)).map(([k, ic, l, bn]) => [k, ic, l, bn, sc[k] || 0]))\n.map(([k, ic, l, bn, n]) => '<button class=\"subc sub-' + k + (sub === k ? ' on' : '') + '\" data-sub=\"' + k + '\"' + (n ? '' : ' disabled') + '>' + ic + ' ' + l + ' <small>' + n + '</small></button>').join('');\nconst list0 = exams.filter(x => sub === 'all' || subKey(x.subj) === sub || (sub === 'other' && !secSubs(sec).includes(subKey(x.subj))));\nconst cc = {}; if (sub !== 'all') list0.forEach(x => { const c = examChap(x), k = c ? String(c.n) : 'x'; (cc[k] = cc[k] || { c, n: 0 }).n++; });\nconst ckeys = Object.keys(cc).sort((a, b) => (a === 'x') - (b === 'x') || +a - +b);\nif (chf !== 'all' && !cc[chf]) chf = 'all';\ndocument.getElementById('schs').innerHTML = sub !== 'all' && ckeys.length > 1 ? '<span class=\"subs-h\">' + esc(subLabel(sub)) + ' â€º à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼:</span>' + [['all', 'à¦¸à¦¬', list0.length]].concat(ckeys.map(k => [k, k === 'x' ? 'à¦…à¦¨à§à¦¯à¦¾à¦¨à§à¦¯' : cc[k].c.whole ? 'ðŸ“š à¦ªà§à¦°à§‹ à¦¬à¦¿à¦·à¦¯à¦¼' : 'à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼ ' + bnNum(k), cc[k].n]))\n.map(([k, l, n]) => '<button class=\"subc' + (chf === k ? ' on' : '') + '\" data-ch=\"' + k + '\">' + l + ' <small>' + n + '</small></button>').join('') : '';\nconst list = chf === 'all' ? list0 : list0.filter(x => { const c = examChap(x); return (c ? String(c.n) : 'x') === chf; });\ndocument.getElementById('sExamBox').innerHTML = list.length ? (sub === 'all' ? groupBySubject(list, examCardHtml) : groupByChapter(list, examChap, examCardHtml))\n: '<div class=\"card empty\">à¦à¦‡ à¦¬à¦¿à¦·à¦¯à¦¼à§‡ à¦à¦–à¦¨ à¦•à§‹à¦¨à§‹ à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦šà¦¾à¦²à§ à¦¨à§‡à¦‡à¥¤</div>';\n};\ndraw(); wireTools(app);\napp.querySelectorAll('[data-home]').forEach(b => b.onclick = studentHome);\ndocument.getElementById('ssubs').onclick = e => { const b = e.target.closest('[data-sub]'); if (b) { sub = b.dataset.sub; chf = 'all'; draw(); } };\ndocument.getElementById('schs').onclick = e => { const b = e.target.closest('[data-ch]'); if (b) { chf = b.dataset.ch; draw(); } };\ndocument.getElementById('sExamBox').onclick = e => { const b = e.target.closest('[data-start]'); if (b) startExam(exams.find(x => x.id === b.dataset.start)); };\n}\n\n/* ---------- ðŸ“š book practice: chapter-wise exams from the teacher's guide books ---------- */\nconst prTabs = on => '<div class=\"prtabs\"><button class=\"prtab' + (on === 'pdf' ? ' on' : '') + '\" data-prm=\"pdf\">ðŸŽ¯ PDF à¦“ à¦ªà§à¦°à¦¶à§à¦¨ à¦ªà§à¦°à§à¦¯à¦¾à¦•à¦Ÿà¦¿à¦¸</button><button class=\"prtab' + (on === 'book' ? ' on' : '') + '\" data-prm=\"book\">ðŸ“š à¦¬à¦‡ à¦ªà§à¦°à§à¦¯à¦¾à¦•à¦Ÿà¦¿à¦¸</button></div>';\nconst wirePrTabs = () => document.querySelectorAll('[data-prm]').forEach(b => b.onclick = () => { store.set('prmode', b.dataset.prm); practicePage(); });\nasync function bookPractice(openId) {\nhero('ðŸ“š à¦¬à¦‡ à¦ªà§à¦°à§à¦¯à¦¾à¦•à¦Ÿà¦¿à¦¸', 'à¦¶à¦¿à¦•à§à¦·à¦•à§‡à¦° à¦¦à§‡à¦“à¦¯à¦¼à¦¾ à¦—à¦¾à¦‡à¦¡ à¦¬à¦‡ à¦¥à§‡à¦•à§‡ à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼ à¦…à¦¨à§à¦¯à¦¾à¦¯à¦¼à§€ à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦¦à¦¾à¦“à¥¤ à¦ªà§à¦°à¦¤à¦¿à¦Ÿà¦¾ à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼à§‡à¦° à¦ªà§à¦°à¦¶à§à¦¨ à¦†à¦²à¦¾à¦¦à¦¾, à¦¸à¦¾à¦¥à§‡ à¦®à¦¾à¦°à§à¦• à¦†à¦° à¦¬à§à¦¯à¦¾à¦–à§à¦¯à¦¾à¥¤', false);\napp.innerHTML = '<div class=\"lift\">' + prTabs('book') + '<div id=\"bkBox\"><div class=\"card\"><div class=\"skel\"></div><div class=\"skel\"></div></div></div></div>';\nwirePrTabs();\nconst box = document.getElementById('bkBox');\nlet books = store.get('gbl', null);\nconst fresh = api('gbList').then(l => { store.set('gbl', l); return l; });\nif (!books) { try { books = await fresh; } catch (e) { box.innerHTML = '<p class=\"notice err\">' + esc(e.message) + '</p>'; return; } }\nelse fresh.then(l => { if (JSON.stringify(l) !== JSON.stringify(books) && document.getElementById('bkList')) { books = l; list(); } }).catch(() => {});\nconst best = pid => { const h = store.get('prac', []).filter(z => z.pid === pid); return h.length ? Math.max(...h.map(z => z.percent)) : null; };\nconst list = () => {\nconst vis = (books || []).filter(b => b.count > 0 && secOn(secKey(b.section)));\nbox.innerHTML = '<div id=\"bkList\">' + (vis.length ? '<div class=\"grid\">' + vis.map(b => '<div class=\"card bkcard\"><div class=\"row\" style=\"gap:6px\"><span class=\"tag sect-' + secKey(b.section) + '\">' + esc(secLabel(b.section)) + '</span>' + (b.subj && b.subj !== 'mixed' ? '<span class=\"tag sub-' + subKey(b.subj) + '\">' + esc(subLabel(b.subj)) + '</span>' : '<span class=\"tag\">à¦¬à¦¿à¦­à¦¿à¦¨à§à¦¨ à¦¬à¦¿à¦·à¦¯à¦¼</span>') + '</div><h3>ðŸ“– ' + esc(b.title) + '</h3><div class=\"meta\"><span>ðŸ“‘ ' + b.chapters + ' à¦Ÿà¦¿ à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼</span><span>â“ ' + b.count + ' à¦Ÿà¦¿ à¦ªà§à¦°à¦¶à§à¦¨</span></div><button class=\"btn\" data-bk=\"' + esc(b.id) + '\">à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼ à¦¦à§‡à¦–à§‹ â†’</button></div>').join('') + '</div>'\n: '<div class=\"card empty\">à¦¶à¦¿à¦•à§à¦·à¦• à¦à¦–à¦¨à§‹ à¦•à§‹à¦¨à§‹ à¦¬à¦‡ à¦¦à§‡à¦¨à¦¨à¦¿à¥¤ à¦¬à¦‡ à¦¦à¦¿à¦²à§‡ à¦à¦–à¦¾à¦¨à§‡ à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼ à¦…à¦¨à§à¦¯à¦¾à¦¯à¦¼à§€ à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦¦à¦¿à¦¤à§‡ à¦ªà¦¾à¦°à¦¬à§‡à¥¤</div>') + '</div>';\nbox.querySelectorAll('[data-bk]').forEach(x => x.onclick = () => open(x.dataset.bk));\n};\nconst open = async id => {\nconst b = books.find(x => x.id === id); if (!b) return list();\nbox.innerHTML = '<div class=\"card\"><div class=\"skel\"></div><div class=\"skel\"></div></div>';\nconst ck = 'gbq_' + id + '_' + b.count; let qs = null; try { qs = JSON.parse(ss.get(ck) || 'null'); } catch (e) {}\nif (!qs) { try { qs = await api('gbQs', id); try { ss.set(ck, JSON.stringify(qs)); } catch (e) {} } catch (e) { box.innerHTML = '<p class=\"notice err\">' + esc(e.message) + '</p>'; return; } }\nconst subs = {};\nqs.forEach(q => { const sj = subKey(q.subj), k = q.ch ? 'n' + String(q.ch).padStart(3, '0') : 'm' + (q.chname || 'à¦…à¦¨à§à¦¯à¦¾à¦¨à§à¦¯');\nconst S = subs[sj] = subs[sj] || {}; const C = S[k] = S[k] || { n: q.ch, name: q.chname, qs: [] }; if (!C.name && q.chname) C.name = q.chname; C.qs.push(q); });\nconst sk = Object.keys(subs);\nlet html = '<div class=\"row\" style=\"gap:8px;margin-bottom:12px\"><button class=\"btn ghost sm\" id=\"bkBack\">â† à¦¸à¦¬ à¦¬à¦‡</button><button class=\"btn warm sm\" data-bx=\"all\">ðŸŽ² à¦ªà§à¦°à§‹ à¦¬à¦‡ à¦®à¦¿à¦•à§à¦¸ (' + qs.length + ')</button></div><h2 style=\"margin:0 0 12px\">ðŸ“– ' + esc(b.title) + '</h2>';\nsk.forEach(sj => { const S = subs[sj], ks = Object.keys(S).sort();\nhtml += '<div class=\"card cxcard\"><div class=\"row\" style=\"justify-content:space-between;align-items:center\"><h3>' + esc(subLabel(sj)) + '</h3>' + (sk.length > 1 ? '<button class=\"btn sm ghost\" data-bx=\"s:' + sj + '\">à¦à¦‡ à¦¬à¦¿à¦·à¦¯à¦¼à§‡à¦° à¦®à¦¿à¦•à§à¦¸</button>' : '') + '</div>' +\nks.map(k => { const C = S[k], pid = 'bk_' + id + '_' + sj + '_' + k, bs = best(pid);\nreturn '<div class=\"cxrow\"><div><b>' + (C.n ? 'à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼ ' + bnNum(C.n) + (C.name ? ': ' : '') : '') + esc(C.name || '') + '</b><span class=\"small\">' + C.qs.length + ' à¦Ÿà¦¿ à¦ªà§à¦°à¦¶à§à¦¨' + (bs != null ? ' Â· à¦¸à§‡à¦°à¦¾ ' + bs + '%' : '') + '</span></div><button class=\"btn sm\" data-bx=\"c:' + sj + ':' + k + '\">à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦¦à¦¾à¦“ â†’</button></div>'; }).join('') + '</div>'; });\nbox.innerHTML = html;\ndocument.getElementById('bkBack').onclick = list;\nbox.querySelectorAll('[data-bx]').forEach(x => x.onclick = () => {\nconst v = x.dataset.bx; let pool, title, pid, sj = '';\nif (v === 'all') { pool = qs; title = b.title + ' Â· à¦®à¦¿à¦•à§à¦¸'; pid = 'bk_' + id + '_all'; }\nelse if (v.startsWith('s:')) { sj = v.slice(2); pool = [].concat(...Object.values(subs[sj]).map(C => C.qs)); title = b.title + ' Â· ' + subLabel(sj); pid = 'bk_' + id + '_' + sj; }\nelse { const [, s2, k] = v.split(':'); sj = s2; const C = subs[sj][k]; pool = C.qs; title = (C.n ? 'à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼ ' + bnNum(C.n) + ' ' : '') + (C.name || '') + ' Â· ' + b.title; pid = 'bk_' + id + '_' + sj + '_' + k; }\nPRAC_FROM = 'book'; BOOK_OPEN = id;\npracticeSetup({ id: pid, title, qcount: pool.length, subj: sj, section: b.section }, { questions: pool.map(q => ({ q: q.q, opts: q.opts, correct: q.correct, exp: q.exp })) });\n});\nwindow.scrollTo(0, 0);\n};\nlist();\nif (openId) open(openId);\n}\nlet BOOK_OPEN = '';\n\n/* ---------- ðŸ“ž contact the teacher ---------- */\nfunction contactTeacher() {\nconst me = getMe(), ph = String(SITE.phone || '').trim(), wn = String(SITE.whatsapp || '').trim() || ph;\nconst hello = 'à¦†à¦¸à¦¸à¦¾à¦²à¦¾à¦®à§ à¦†à¦²à¦¾à¦‡à¦•à§à¦® à¦¸à§à¦¯à¦¾à¦°, à¦†à¦®à¦¿ ' + (me.name || 'â€¦') + (me.roll ? ' (Roll ' + me.roll + ')' : '') + 'à¥¤ ';\nconst m = modal('<h3>ðŸ“ž à¦¶à¦¿à¦•à§à¦·à¦•à§‡à¦° à¦¸à¦¾à¦¥à§‡ à¦¯à§‹à¦—à¦¾à¦¯à§‹à¦—</h3><p class=\"small mute\" style=\"margin:4px 0 12px\">' + esc(SITE.name || 'à¦¶à¦¿à¦•à§à¦·à¦•') + (SITE.role ? ' Â· ' + esc(SITE.role) : '') + '</p>' +\n(wn || SITE.email ? '<label for=\"ctT\">à¦¤à§‹à¦®à¦¾à¦° à¦®à§‡à¦¸à§‡à¦œ</label><textarea id=\"ctT\" rows=\"4\">' + esc(hello) + '</textarea>' +\n'<div class=\"row\" style=\"gap:8px;margin-top:12px\">' + (wn ? '<a class=\"btn\" id=\"ctW\" target=\"_blank\" rel=\"noopener\">ðŸ’¬ WhatsApp à¦ à¦ªà¦¾à¦
à¦¾à¦“</a>' : '') + (ph ? '<a class=\"btn ghost\" id=\"ctS\">âœ‰ï¸ SMS</a><a class=\"btn ghost\" href=\"tel:' + esc(ph.replace(/[^\\d+]/g, '')) + '\">ðŸ“ž à¦•à¦² à¦•à¦°à§‹</a>' : '') + (SITE.email ? '<a class=\"btn ghost\" id=\"ctE\">ðŸ“§ Email</a>' : '') + '</div>' : '') +\n'<div class=\"clist\" style=\"margin-top:14px\">' + contactItems() + '</div><div class=\"row\" style=\"margin-top:14px\"><button class=\"btn ghost\" id=\"ctX\">à¦¬à¦¨à§à¦§ à¦•à¦°à§‹</button></div>');\nconst sync = () => { const t = m.querySelector('#ctT'); if (!t) return; const v = encodeURIComponent(t.value); const w = m.querySelector('#ctW'); if (w) w.href = 'https://wa.me/' + bdPhone(wn) + '?text=' + v; const s = m.querySelector('#ctS'); if (s) s.href = 'sms:' + ph.replace(/[^\\d+]/g, '') + '?body=' + v; const e = m.querySelector('#ctE'); if (e) e.href = 'mailto:' + SITE.email + '?subject=' + encodeURIComponent('Online Exam: ' + (me.name || 'Student')) + '&body=' + v; };\nconst t = m.querySelector('#ctT'); if (t) { t.oninput = sync; sync(); }\nm.querySelector('#ctX').onclick = closeModal;\n}\n\n/* ---------- ðŸŽ¯ practice section: MCQ from the teacher's PDFs, with marks ---------- */\nasync function practicePage() {\nstopTimer(); await siteReady; paintNav('practice');\nhero('ðŸŽ¯ à¦ªà§à¦°à§à¦¯à¦¾à¦•à¦Ÿà¦¿à¦¸', 'à¦¶à¦¿à¦•à§à¦·à¦•à§‡à¦° à¦¦à§‡à¦“à¦¯à¦¼à¦¾ PDF à¦¥à§‡à¦•à§‡ à¦¤à§ˆà¦°à¦¿ à¦ªà§à¦°à¦¶à§à¦¨ à¦¦à¦¿à¦¯à¦¼à§‡ MCQ à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦¦à¦¾à¦“, à¦¸à¦¾à¦¥à§‡ à¦¸à¦¾à¦¥à§‡ à¦®à¦¾à¦°à§à¦• à¦†à¦° à¦¬à§à¦¯à¦¾à¦–à§à¦¯à¦¾ à¦¦à§‡à¦–à§‹à¥¤', false);\nif (!F().pdfOn) { app.innerHTML = '<div class=\"lift card empty\">à¦ªà§à¦°à§à¦¯à¦¾à¦•à¦Ÿà¦¿à¦¸ à¦¸à§‡à¦•à¦¶à¦¨ à¦à¦–à¦¨ à¦¬à¦¨à§à¦§ à¦†à¦›à§‡à¥¤</div>'; return; }\nconst keep = l => l.filter(p => secOn(secKey(p.section)));\nlet pdfs = store.get('pdfs', null);\nconst fresh = api('listPdfs').then(l => { store.set('pdfs', l); return l; });\nif (!pdfs) { app.innerHTML = '<div class=\"lift\"><div class=\"card\"><div class=\"skel\"></div><div class=\"skel\"></div><div class=\"skel\" style=\"width:60%\"></div></div></div>'; try { pdfs = await fresh; } catch (e) { app.innerHTML = '<div class=\"lift notice err\">' + esc(e.message) + '</div>'; return; } }\nelse fresh.then(l => { if (NAV_ON === 'practice' && JSON.stringify(l) !== JSON.stringify(pdfs) && !document.querySelector('.modal')) { pdfs = l; draw(); } }).catch(() => {});\nconst me = getMe();\nlet sel = store.get('prsect', null) || classSection(me.cls) || 'all', sub = store.get('prsub', 'all');\nconst mode = store.get('prmode', 'pdf');\nif (mode === 'book') return bookPractice();\napp.innerHTML = '<div class=\"lift\">' + prTabs('pdf') + '<div id=\"prStats\"></div><div class=\"sects\" id=\"rsects\"></div><div class=\"subs\" id=\"rsubs\"></div><div id=\"rchx\"></div><div id=\"rmix\"></div><div id=\"rbox\"></div><div id=\"rhist\"></div></div>';\nlet cxKey = '', cxList = null;\nconst chapExams = async () => {\nconst box = document.getElementById('rchx'); if (!box) return;\nif (sel === 'all' || sub === 'all') { box.innerHTML = sel === 'all' ? '' : '<p class=\"small mute\" style=\"margin:0 0 12px\">ðŸ‘† à¦à¦•à¦Ÿà¦¾ à¦¬à¦¿à¦·à¦¯à¦¼ à¦¬à¦¾à¦›à¦¾à¦‡ à¦•à¦°à§‹, à¦¤à¦¾à¦° à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼à¦­à¦¿à¦¤à§à¦¤à¦¿à¦• à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦à¦–à¦¾à¦¨à§‡ à¦†à¦¸à¦¬à§‡à¥¤</p>'; return; }\nconst key = sel + '|' + sub;\nif (key !== cxKey) { cxKey = key; cxList = null;\nlet c = null; try { c = store.get('qbq_' + sel + '_' + sub, null); } catch (e) {}\nif (c && c.qs) { cxList = c.qs; } // à¦«à§‹à¦¨à§‡ à¦¸à§‡à¦­ à¦•à¦°à¦¾ à¦ªà§à¦°à¦¶à§à¦¨ — à¦¸à¦¾à¦°à§à¦­à¦¾à¦°à§‡ à¦¯à¦¾à¦“à¦¯à¦¼à¦¾ à¦²à¦¾à¦—à¦¬à§‡ à¦¨à¦¾\nelse { box.innerHTML = '<div class=\"card\"><div class=\"skel\"></div></div>';\ntry { const l = await api('qbList', sel, sub); if (cxKey !== key) return; cxList = l; try { store.set('qbq_' + sel + '_' + sub, { n: 0, qs: l }); } catch (e) {} } catch (e) { cxList = []; } }\nif (cxKey !== key) return; }\nconst L = (cxList || []).filter(x => x.src !== 'book');\nif (!L.length) { box.innerHTML = ''; return; }\nconst g = {}; L.forEach(x => { const k = x.ch === '' || x.ch == null ? 'x' : String(x.ch); (g[k] = g[k] || []).push(x); });\nconst ks = Object.keys(g).filter(k => k !== '0').sort((a, b) => (a === 'x') - (b === 'x') || +a - +b);\nconst row = (k, label, n) => { const h = store.get('prac', []).filter(z => z.pid === 'cx_' + key + '_' + k); const best = h.length ? Math.max(...h.map(z => z.percent)) : null;\nreturn '<div class=\"cxrow\"><div><b>' + label + '</b><span class=\"small\">' + n + ' à¦Ÿà¦¿ à¦ªà§à¦°à¦¶à§à¦¨' + (best != null ? ' Â· à¦¸à§‡à¦°à¦¾ ' + best + '%' : '') + '</span></div><button class=\"btn sm' + (k === 'all' ? ' warm' : '') + '\" data-cx=\"' + k + '\">à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦¦à¦¾à¦“ â†’</button></div>'; };\nbox.innerHTML = '<div class=\"card cxcard\"><h3>ðŸ“– ' + esc(secLabel(sel)) + ' Â· ' + esc(subLabel(sub)) + ': à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼à¦­à¦¿à¦¤à§à¦¤à¦¿à¦• à¦ªà¦°à§€à¦•à§à¦·à¦¾</h3><p class=\"small mute\" style=\"margin:2px 0 10px\">à¦¶à¦¿à¦•à§à¦·à¦•à§‡à¦° à¦¦à§‡à¦“à¦¯à¦¼à¦¾ PDF à¦†à¦° à¦ªà§à¦°à¦¶à§à¦¨ à¦¬à§à¦¯à¦¾à¦‚à¦• à¦¥à§‡à¦•à§‡ à¦ªà§à¦°à¦¤à¦¿à¦Ÿà¦¾ à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼à§‡à¦° à¦†à¦²à¦¾à¦¦à¦¾ à¦ªà¦°à§€à¦•à§à¦·à¦¾à¥¤</p>' +\nks.map(k => row(k, k === 'x' ? 'à¦…à¦¨à§à¦¯à¦¾à¦¨à§à¦¯ / à¦¸à¦¾à¦§à¦¾à¦°à¦£' : 'à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼ ' + bnNum(k), g[k].length)).join('') + row('all', 'ðŸ“š à¦ªà§à¦°à§‹ à¦¬à¦¿à¦·à¦¯à¦¼ (à¦¸à¦¬ à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼)', L.length) + '</div>';\nbox.querySelectorAll('[data-cx]').forEach(b => b.onclick = () => { const k = b.dataset.cx, qs = k === 'all' ? L : g[k]; PRAC_FROM = 'practice';\npracticeSetup({ id: 'cx_' + key + '_' + k, title: secLabel(sel) + ' ' + subLabel(sub) + ' Â· ' + (k === 'all' ? 'à¦ªà§à¦°à§‹ à¦¬à¦¿à¦·à¦¯à¦¼' : k === 'x' ? 'à¦…à¦¨à§à¦¯à¦¾à¦¨à§à¦¯' : 'à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼ ' + bnNum(k)), qcount: qs.length, subj: sub, section: sel }, { questions: qs.map(x => ({ q: x.q, opts: x.opts, correct: x.correct, exp: x.exp })) }); });\n};\nconst statsHtml = () => {\nconst h = store.get('prac', []);\nif (!h.length) return '<div class=\"card prhero\"><div><b>ðŸŽ¯ à¦ªà§à¦°à¦¥à¦® à¦ªà§à¦°à§à¦¯à¦¾à¦•à¦Ÿà¦¿à¦¸ à¦¶à§à¦°à§ à¦•à¦°à§‹!</b><p class=\"small\" style=\"margin:4px 0 0\">à¦¨à¦¿à¦š à¦¥à§‡à¦•à§‡ à¦à¦•à¦Ÿà¦¾ PDF à¦¬à¦¾ à¦¬à¦¿à¦·à¦¯à¦¼ à¦¬à¦¾à¦›à¦¾à¦‡ à¦•à¦°à§‹à¥¤ à¦ªà§à¦°à¦¤à¦¿à¦Ÿà¦¾ à¦ªà§à¦°à§à¦¯à¦¾à¦•à¦Ÿà¦¿à¦¸à§‡à¦° à¦®à¦¾à¦°à§à¦• à¦à¦–à¦¾à¦¨à§‡ à¦œà¦®à¦¾ à¦¥à¦¾à¦•à¦¬à§‡à¥¤</p></div></div>';\nconst avg = Math.round(h.reduce((a, x) => a + x.percent, 0) / h.length), best = Math.max(...h.map(x => x.percent));\nconst wk = h.filter(x => x.time > Date.now() - 7 * 864e5).length;\nconst bySub = {}; h.forEach(x => { if (!x.subj) return; const k = subKey(x.subj); (bySub[k] = bySub[k] || []).push(x.percent); });\nconst bars = Object.keys(bySub).map(k => { const a = Math.round(bySub[k].reduce((s, v) => s + v, 0) / bySub[k].length); return '<div class=\"prbar\"><span>' + esc(subLabel(k)) + '</span><div><i style=\"width:' + a + '%;background:' + (a >= 70 ? 'var(--ok)' : a >= 40 ? 'var(--sun)' : 'var(--bad)') + '\"></i></div><b>' + a + '%</b></div>'; }).join('');\nreturn '<div class=\"card prhero\"><div class=\"stats\" style=\"margin:0\">' + [[h.length, 'à¦®à§‹à¦Ÿ à¦ªà§à¦°à§à¦¯à¦¾à¦•à¦Ÿà¦¿à¦¸'], [avg + '%', 'à¦—à¦¡à¦¼ à¦®à¦¾à¦°à§à¦•'], [best + '%', 'à¦¸à§‡à¦°à¦¾ à¦®à¦¾à¦°à§à¦•'], [wk, 'à¦à¦‡ à¦¸à¦ªà§à¦¤à¦¾à¦¹à§‡']].map(([v, l]) => '<div class=\"stat\"><b>' + v + '</b><span>' + l + '</span></div>').join('') + '</div>' +\n'<p class=\"small\" style=\"margin:10px 0 0\">' + esc(scoreMsg(avg)[0]) + '</p>' + (bars ? '<div class=\"prbars\">' + bars + '</div>' : '') + '</div>';\n};\nconst bestOf = id => { const h = store.get('prac', []).filter(x => x.pid === id); return h.length ? Math.max(...h.map(x => x.percent)) : null; };\nconst card = p => { const b = bestOf(p.id); return '<div class=\"card prcard\"><div class=\"row\" style=\"gap:6px\"><span class=\"tag sect-' + secKey(p.section) + '\">' + esc(secLabel(p.section)) + '</span><span class=\"tag sub-' + subKey(p.subj) + '\">' + esc(subLabel(p.subj)) + '</span>' + (b != null ? '<span class=\"tag ' + (b >= 70 ? 'open' : '') + '\">à¦¸à§‡à¦°à¦¾ ' + b + '%</span>' : '') + '</div><h3>' + esc(p.title) + '</h3>' +\n'<div class=\"meta\"><span>' + (p.qcount ? 'â“ ' + p.qcount + ' à¦Ÿà¦¿ à¦ªà§à¦°à¦¶à§à¦¨' : '<span class=\"mute\">à¦ªà§à¦°à¦¶à§à¦¨ à¦à¦–à¦¨à§‹ à¦¤à§ˆà¦°à¦¿ à¦¹à¦¯à¦¼à¦¨à¦¿</span>') + '</span></div>' +\n(p.qcount ? '<button class=\"btn\" data-rp=\"' + esc(p.id) + '\">â–¶ à¦ªà§à¦°à§à¦¯à¦¾à¦•à¦Ÿà¦¿à¦¸ à¦¶à§à¦°à§ à¦•à¦°à§‹</button>' : SITE.aiOn && F().stuGen ? '<button class=\"btn warm\" data-rg=\"' + esc(p.id) + '\">ðŸ¤– à¦ªà§à¦°à¦¶à§à¦¨ à¦¬à¦¾à¦¨à¦¿à¦¯à¦¼à§‡ à¦¶à§à¦°à§ à¦•à¦°à§‹</button>' : '<span class=\"small mute\">à¦¶à¦¿à¦•à§à¦·à¦• à¦ªà§à¦°à¦¶à§à¦¨ à¦¦à¦¿à¦²à§‡ à¦à¦–à¦¾à¦¨à§‡ à¦†à¦¸à¦¬à§‡</span>') + '</div>'; };\nconst draw = () => {\nconst all = keep(pdfs || []);\ndocument.getElementById('prStats').innerHTML = statsHtml();\nconst counts = {}; all.forEach(p => { const k = secKey(p.section); counts[k] = (counts[k] || 0) + 1; });\nif (sel !== 'all' && !counts[sel]) sel = 'all';\ndocument.getElementById('rsects').innerHTML = [['all', 'ðŸ“š', 'à¦¸à¦¬', all.length]].concat(SECTIONS.filter(([k]) => secOn(k) && (k !== 'other' || counts.other)).map(([k, ic, l]) => [k, ic, l, counts[k] || 0]))\n.map(([k, ic, l, n]) => '<button class=\"sect sect-' + k + (sel === k ? ' on' : '') + '\" data-sec=\"' + k + '\"><i>' + ic + '</i><span><b>' + l + '</b><small>' + n + ' à¦Ÿà¦¿ à¦¸à§‡à¦Ÿ</small></span></button>').join('');\nconst inSec = all.filter(p => sel === 'all' || secKey(p.section) === sel);\nconst sc = {}; inSec.forEach(p => { const k = subKey(p.subj); sc[k] = (sc[k] || 0) + 1; });\nif (sub !== 'all' && !sc[sub]) sub = 'all';\ndocument.getElementById('rsubs').innerHTML = '<span class=\"subs-h\">à¦¬à¦¿à¦·à¦¯à¦¼:</span>' + [['all', 'âœ¨', 'à¦¸à¦¬ à¦¬à¦¿à¦·à¦¯à¦¼', inSec.length]].concat(SUBJECTS.filter(([k]) => sc[k]).map(([k, ic, l]) => [k, ic, l, sc[k]]))\n.map(([k, ic, l, n]) => '<button class=\"subc sub-' + k + (sub === k ? ' on' : '') + '\" data-sub=\"' + k + '\">' + ic + ' ' + l + ' <small>' + n + '</small></button>').join('');\nconst list = inSec.filter(p => sub === 'all' || subKey(p.subj) === sub);\nconst withQ = list.filter(p => p.qcount > 0), totalQ = withQ.reduce((a, p) => a + p.qcount, 0);\nconst chOf = p => { const c = examChap(p); return c ? String(c.n) : 'x'; };\nconst chs = {}; withQ.forEach(p => { const k = chOf(p); chs[k] = (chs[k] || 0) + p.qcount; });\nconst ck = Object.keys(chs).sort((a, b) => (a === 'x') - (b === 'x') || +a - +b);\ndocument.getElementById('rmix').innerHTML = withQ.length ? '<div class=\"card mixcard bld\"><div style=\"flex:1;min-width:240px\"><b>ðŸ›
 à¦¨à¦¿à¦œà§‡à¦° à¦®à¦¤à§‹ à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦¬à¦¾à¦¨à¦¾à¦“' + (sub !== 'all' ? ': ' + esc(subLabel(sub)) : sel !== 'all' ? ': ' + esc(secLabel(sel)) : '') + '</b><p class=\"small\" style=\"margin:2px 0 8px\">à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼ à¦¬à¦¾à¦›à¦¾à¦‡ à¦•à¦°à§‹ (à¦à¦•à¦¾à¦§à¦¿à¦• à¦¨à§‡à¦“à¦¯à¦¼à¦¾ à¦¯à¦¾à¦¬à§‡), à¦¤à¦¾à¦°à¦ªà¦° à¦•à¦¯à¦¼à¦Ÿà¦¾ à¦ªà§à¦°à¦¶à§à¦¨, à¦•à¦¤ à¦®à¦¿à¦¨à¦¿à¦Ÿ à¦†à¦° à¦¨à§‡à¦—à§‡à¦Ÿà¦¿à¦­ à¦®à¦¾à¦°à§à¦• à¦
à¦¿à¦• à¦•à¦°à§‡ à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦¦à¦¾à¦“à¥¤ à¦ªà§à¦°à¦¤à¦¿à¦¬à¦¾à¦° à¦¨à¦¤à§à¦¨ à¦à¦²à§‹à¦®à§‡à¦²à§‹ à¦ªà§à¦°à¦¶à§à¦¨à¥¤</p>' +\n(ck.length > 1 ? '<div class=\"row\" style=\"gap:6px\" id=\"bCh\">' + '<button class=\"subc on\" data-bc=\"all\">ðŸ“š à¦ªà§à¦°à§‹ à¦¬à¦¿à¦·à¦¯à¦¼ <small>' + totalQ + '</small></button>' + ck.map(k => '<button class=\"subc\" data-bc=\"' + k + '\">' + (k === 'x' ? 'à¦…à¦¨à§à¦¯à¦¾à¦¨à§à¦¯' : k === '0' ? 'à¦ªà§à¦°à§‹ à¦¬à¦¿à¦·à¦¯à¦¼' : 'à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼ ' + bnNum(k)) + ' <small>' + chs[k] + '</small></button>').join('') + '</div>' : '') +\n'</div><button class=\"btn warm\" id=\"rMix\">à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦¶à§à¦°à§ â†’</button></div>' : '';\nconst bc = document.getElementById('bCh'); let picked = new Set();\nif (bc) bc.onclick = e => { const b = e.target.closest('[data-bc]'); if (!b) return; const k = b.dataset.bc;\nif (k === 'all') picked.clear(); else picked.has(k) ? picked.delete(k) : picked.add(k);\nbc.querySelectorAll('[data-bc]').forEach(x => x.classList.toggle('on', x.dataset.bc === 'all' ? !picked.size : picked.has(x.dataset.bc))); };\nchapExams();\ndocument.getElementById('rbox').innerHTML = list.length ? (sub === 'all' ? (sel === 'all' ? groupBySection(list, card) : groupBySubject(list, card)) : groupByChapter(list, examChap, card))\n: '<div class=\"card empty\">' + (all.length ? 'à¦à¦‡ à¦¸à§‡à¦•à¦¶à¦¨/à¦¬à¦¿à¦·à¦¯à¦¼à§‡ à¦à¦–à¦¨à§‹ à¦•à§‹à¦¨à§‹ à¦ªà§à¦°à§à¦¯à¦¾à¦•à¦Ÿà¦¿à¦¸ à¦¨à§‡à¦‡à¥¤' : 'à¦¶à¦¿à¦•à§à¦·à¦• à¦à¦–à¦¨à§‹ à¦•à§‹à¦¨à§‹ PDF à¦¦à§‡à¦¨à¦¨à¦¿à¥¤ PDF à¦¦à¦¿à¦²à§‡ à¦¤à¦¾à¦° à¦ªà§à¦°à¦¶à§à¦¨ à¦¦à¦¿à¦¯à¦¼à§‡ à¦à¦–à¦¾à¦¨à§‡ à¦ªà§à¦°à§à¦¯à¦¾à¦•à¦Ÿà¦¿à¦¸ à¦•à¦°à¦¤à§‡ à¦ªà¦¾à¦°à¦¬à§‡à¥¤') + '</div>';\nconst h = store.get('prac', []);\ndocument.getElementById('rhist').innerHTML = h.length ? '<div class=\"sec\"><h2>ðŸ“Š à¦†à¦®à¦¾à¦° à¦ªà§à¦°à§à¦¯à¦¾à¦•à¦Ÿà¦¿à¦¸à§‡à¦° à¦®à¦¾à¦°à§à¦•</h2></div><div class=\"card\"><div class=\"scroll\"><table class=\"stack\"><thead><tr><th>à¦ªà§à¦°à§à¦¯à¦¾à¦•à¦Ÿà¦¿à¦¸</th><th class=\"n\">Marks</th><th class=\"n\">%</th></tr></thead><tbody>' + h.slice(0, 20).map(x => '<tr><td data-l=\"à¦ªà§à¦°à§à¦¯à¦¾à¦•à¦Ÿà¦¿à¦¸\"><b>' + esc(x.title) + '</b><div class=\"small mute\">' + esc(fmtTime(x.time)) + '</div></td><td class=\"n\" data-l=\"Marks\">' + x.score + ' / ' + x.total + '</td><td class=\"n\" data-l=\"%\"><b style=\"color:' + (x.percent >= 60 ? 'var(--ok)' : x.percent >= 40 ? 'inherit' : 'var(--bad)') + '\">' + x.percent + '%</b></td></tr>').join('') + '</tbody></table></div></div>' : '';\nconst mx = document.getElementById('rMix');\nif (mx) mx.onclick = async () => {\nmx.disabled = true; const stop = ticker(mx, 'â³');\ntry {\nconst src = picked.size ? withQ.filter(p => picked.has(chOf(p))) : withQ;\nconst pick = src.slice().sort(() => Math.random() - .5).slice(0, 8);\nconst sets = await Promise.all(pick.map(p => api('getPdfQuestions', p.id).catch(() => ({ questions: [] }))));\nconst pool = [].concat(...sets.map(s => s.questions || []));\nstop(); mx.disabled = false; mx.textContent = 'à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦¶à§à¦°à§ â†’';\nif (!pool.length) return toast('à¦ªà§à¦°à¦¶à§à¦¨ à¦†à¦¨à¦¾ à¦¯à¦¾à¦¯à¦¼à¦¨à¦¿, à¦†à¦¬à¦¾à¦° à¦šà§‡à¦·à§à¦Ÿà¦¾ à¦•à¦°à§‹');\nPRAC_FROM = 'practice';\nconst chName = picked.size ? ' Â· à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼ ' + [...picked].map(k => k === 'x' ? 'à¦…à¦¨à§à¦¯à¦¾à¦¨à§à¦¯' : bnNum(k)).join(', ') : ' Â· à¦ªà§à¦°à§‹ à¦¬à¦¿à¦·à¦¯à¦¼';\npracticeSetup({ id: 'mix_' + (sub !== 'all' ? sub : sel), title: (sub !== 'all' ? subLabel(sub) : sel !== 'all' ? secLabel(sel) : 'à¦¸à¦¬ à¦¬à¦¿à¦·à¦¯à¦¼') + chName, qcount: pool.length, subj: sub !== 'all' ? sub : '', section: sel !== 'all' ? sel : '' }, { questions: pool });\n} catch (e) { stop(); mx.disabled = false; mx.textContent = 'à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦¶à§à¦°à§ â†’'; toast(e.message); }\n};\n};\ndraw(); wirePrTabs();\ndocument.getElementById('rsects').onclick = e => { const b = e.target.closest('[data-sec]'); if (b) { sel = b.dataset.sec; sub = 'all'; store.set('prsect', sel); store.set('prsub', sub); draw(); } };\ndocument.getElementById('rsubs').onclick = e => { const b = e.target.closest('[data-sub]'); if (b) { sub = b.dataset.sub; store.set('prsub', sub); draw(); } };\ndocument.getElementById('rbox').onclick = async e => {\nconst b = e.target.closest('[data-rp]'); if (b) { PRAC_FROM = 'practice'; return practiceSetup(pdfs.find(p => p.id === b.dataset.rp)); }\nconst g = e.target.closest('[data-rg]'); if (!g) return;\nconst p = pdfs.find(x => x.id === g.dataset.rg); g.disabled = true; const stop = ticker(g, 'â³ AI à¦ªà§à¦°à¦¶à§à¦¨ à¦¬à¦¾à¦¨à¦¾à¦šà§à¦›à§‡â€¦');\ntry { const r = await api('genPdfForStudent', p.id, me.roll || '', me.token || '', false); stop(); p.qcount = r.total; store.set('pdfs', pdfs); draw(); PRAC_FROM = 'practice'; practiceSetup(p); }\ncatch (er) { stop(); toast(er.message); g.disabled = false; g.textContent = 'ðŸ¤– à¦†à¦¬à¦¾à¦° à¦šà§‡à¦·à§à¦Ÿà¦¾ à¦•à¦°à§‹'; }\n};\nwindow.scrollTo(0, 0);\n}\n\n/* ---------- student home: today card ---------- */\nfunction greetWord() { const hr = new Date().getHours(); return hr < 5 ? 'à¦¶à§à¦­ à¦°à¦¾à¦¤à§à¦°à¦¿ ðŸŒ™' : hr < 12 ? 'à¦¸à§à¦ªà§à¦°à¦­à¦¾à¦¤ â˜€ï¸' : hr < 16 ? 'à¦¶à§à¦­ à¦¦à§à¦ªà§à¦° ðŸŒ¤' : hr < 19 ? 'à¦¶à§à¦­ à¦¬à¦¿à¦•à§‡à¦² ðŸŒ‡' : 'à¦¶à§à¦­ à¦¸à¦¨à§à¦§à§à¦¯à¦¾ ðŸŒ†'; }\nfunction todayCardHtml(me, examsN) {\nconst st = streakInfo(), f = F();\nconst eng = store.get('edaily', {})[todayKey()];\nconst rt = store.get('routine', null);\nlet next = '';\ntry {\nif (rt && rt.rows && rt.grid) {\nconst di = new Date().getDay(), now = new Date().getHours() * 60 + new Date().getMinutes();\nconst toMin = s => { const m = String(s).match(/(\\d+):(\\d+)\\s*(AM|PM)?/i); if (!m) return -1; let hh = +m[1] % 12; if (m[3] && /pm/i.test(m[3])) hh += 12; if (!m[3]) hh = +m[1]; return hh * 60 + +m[2]; };\nconst i = rt.rows.findIndex(t => toMin(String(t).split(/[â€“-]/).pop()) > now);\nif (i >= 0 && rt.grid[di]) next = String(rt.rows[i]).split(/[â€“-]/)[0].trim() + ' Â· ' + (typeof routineLabel === 'function' ? routineLabel(rt.grid[di][i]) : rt.grid[di][i]);\n}\n} catch (e) {}\nconst items = [\n['ðŸ”¥', st.n + ' à¦¦à¦¿à¦¨', 'à¦Ÿà¦¾à¦¨à¦¾ à¦ªà¦¡à¦¼à¦¾', 'study'],\n['ðŸ“', examsN + ' à¦Ÿà¦¿', 'à¦šà¦²à¦®à¦¾à¦¨ à¦ªà¦°à§€à¦•à§à¦·à¦¾', 'exams'],\nf.engOn ? ['ðŸ‡¬ðŸ‡§', eng != null ? 'âœ“ ' + eng + '%' : 'à¦¬à¦¾à¦•à¦¿', 'à¦†à¦œà¦•à§‡à¦° English', 'english'] : null,\nf.studyOn ? ['â°', next || 'à¦°à§à¦Ÿà¦¿à¦¨ à¦¬à¦¾à¦¨à¦¾à¦“', 'à¦ªà¦°à§‡à¦° à¦ªà¦¡à¦¼à¦¾', 'study'] : null\n].filter(Boolean);\nreturn '<div class=\"today\"><div class=\"today-h\"><div><span class=\"small\">' + greetWord() + '</span><h2>' + (me.name ? esc(me.name.split(' ')[0]) + ', à¦†à¦œ à¦•à§€ à¦ªà¦¡à¦¼à¦¬à§‡?' : 'à¦†à¦œ à¦•à§€ à¦ªà¦¡à¦¼à¦¬à§‡?') + '</h2></div>' +\n(SITE.aiOn && f.aiChat ? '<button class=\"btn sm today-ai\" data-tool=\"chat\">' + aiIcon('sm') + ' ' + aiName() + ' à¦•à§‡ à¦œà¦¿à¦œà§à¦žà§‡à¦¸ à¦•à¦°à§‹</button>' : '') + '</div>' +\n(me.name && me.roll ? '<div class=\"sp-nudge\" id=\"spNudge\">' + aiIcon('sm') + '<span>' + esc(aiName()) + ' à¦¤à§‹à¦®à¦¾à¦° à¦ªà¦¡à¦¼à¦¾à¦° à¦–à§‹à¦à¦œ à¦¨à¦¿à¦šà§à¦›à§‡â€¦</span></div>' : '') +\n'<div class=\"today-g\">' + items.map(([ic, v, l, go]) => '<button class=\"tchip\" data-today=\"' + go + '\"><i>' + ic + '</i><b>' + esc(v) + '</b><span>' + l + '</span></button>').join('') + '</div></div>';\n}\n// StudyPartner proactive check-in: build a personalised nudge from the student's REAL record\nfunction spNudgeMsg(rep, me, st) {\n
 const nm = me.name ? me.name.split(' ')[0] : 'à¦¬à¦¨à§à¦§à§';\n
 if (!rep || rep.none) return 'à¦†à¦¸à¦¸à¦¾à¦²à¦¾à¦®à§ à¦†à¦²à¦¾à¦‡à¦•à§à¦® ' + nm + '! à¦à¦–à¦¨à§‹ à¦•à§‹à¦¨à§‹ à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦¦à¦¾à¦“à¦¨à¦¿ — à¦†à¦œ à¦à¦•à¦Ÿà¦¾ à¦ªà§à¦°à§à¦¯à¦¾à¦•à¦Ÿà¦¿à¦¸ à¦¦à¦¿à¦¯à¦¼à§‡ à¦¶à§à¦°à§ à¦•à¦°à§‹, à¦†à¦®à¦¿ à¦¸à¦¾à¦¹à¦¾à¦¯à§à¦¯ à¦•à¦°à¦›à¦¿à¥¤ ðŸ’ª';\n
 const parts = [];\n
 if (rep.lastDays >= 3) parts.push('à¦¤à§à¦®à¦¿ ' + rep.lastDays + ' à¦¦à¦¿à¦¨ à¦•à§‹à¦¨à§‹ à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦¦à¦¾à¦“à¦¨à¦¿ ðŸ˜Ÿ — à¦†à¦œ à¦…à¦¨à§à¦¤à¦¤ à¦à¦•à¦Ÿà¦¾ à¦¦à¦¾à¦“!');\n
 else if (st && st.n >= 2) parts.push('à¦¦à¦¾à¦°à§à¦£! ' + st.n + ' à¦¦à¦¿à¦¨ à¦Ÿà¦¾à¦¨à¦¾ à¦ªà¦¡à¦¼à¦›à§‹ ðŸ”¥ à¦§à¦°à§‡ à¦°à¦¾à¦–à§‹à¥¤');\n
 else parts.push('à¦¸à§à¦¬à¦¾à¦—à¦¤à¦® ' + nm + '! à¦†à¦œà¦“ à¦à¦•à¦Ÿà§ à¦ªà¦¡à¦¼à§‡ à¦¨à¦¾à¦“à¥¤');\n
 if (rep.weak && rep.weak.length && rep.weak[0].avg < 60) parts.push('à¦¤à§‹à¦®à¦¾à¦° à¦¦à§à¦°à§à¦¬à¦²: ' + subLabel(rep.weak[0].subj) + ' (' + rep.weak[0].avg + '%) — à¦à¦–à¦¾à¦¨à§‡ à¦à¦•à¦Ÿà§ à¦¬à§‡à¦¶à¦¿ à¦¸à¦®à¦¯à¦¼ à¦¦à¦¾à¦“à¥¤');\n
 else if (rep.avg) parts.push('à¦—à¦¡à¦¼ à¦¨à¦®à§à¦¬à¦° ' + rep.avg + '% — à¦†à¦°à§‡à¦•à¦Ÿà§ à¦¬à¦¾à¦¡à¦¼à¦¾à¦‡ à¦šà¦²à§‹!');\n
 return parts.join(' ');\n}\nasync function fillStudyCheckin(me) {\n
 const box = document.getElementById('spNudge'); if (!box) return;\n
 const st = streakInfo();\n
 let rep = null;\n
 const ck = 'oe_sprep_' + String(me.roll || '').toLowerCase();\n
 const day = todayKey();\n
 try {\n
 
 const cached = store.get(ck, null);\n
 
 if (cached && cached.day === day) rep = cached.rep;\n
 
 else if (me.roll && me.token) { rep = await api('getStudyReport', me.roll, me.token); store.set(ck, { day, rep }); }\n
 } catch (e) { rep = null; }\n
 const msg = spNudgeMsg(rep, me, st);\n
 box.innerHTML = aiIcon('sm') + '<span>' + esc(msg) + '</span>' +\n
 
 (SITE.aiOn && F().aiChat ? '<button class=\"btn sm ghost\" id=\"spPlan\" style=\"margin-left:auto;white-space:nowrap\">ðŸ“‹ à¦ªà§à¦²à§à¦¯à¦¾à¦¨ à¦¦à¦¾à¦“</button>' : '');\n
 const pb = document.getElementById('spPlan');\n
 if (pb) pb.onclick = () => { try { ss.set('chatSeed', 'à¦†à¦®à¦¾à¦° à¦ªà¦¡à¦¼à¦¾à¦° à¦°à§‡à¦•à¦°à§à¦¡ à¦¦à§‡à¦–à§‡ à¦†à¦œà¦•à§‡à¦° à¦œà¦¨à§à¦¯ à¦à¦•à¦Ÿà¦¾ à¦›à§‹à¦Ÿ à¦ªà¦¡à¦¼à¦¾à¦° à¦ªà§à¦²à§à¦¯à¦¾à¦¨ à¦†à¦° à¦ªà¦°à¦¾à¦®à¦°à§à¦¶ à¦¦à¦¾à¦“à¥¤'); } catch (e) {} navGo('chat'); };\n}\n\nasync function studentHome() {\nstopTimer();\nawait siteReady; paintNav('home');\nif (!gateOK()) return gatePage('home');\nconst tc = SITE.name ? '<div class=\"tcard\">' + photoHtml() + '<div><div class=\"who-n\">' + esc(SITE.name) + '</div><div class=\"who-r\">' + esc([SITE.role, SITE.org].filter(Boolean).join(' Â· ')) + '</div>' + (SITE.education ? '<div class=\"who-e\">ðŸŽ“ ' + esc(SITE.education.split('\\n').filter(Boolean).join(' Â· ')) + '</div>' : '') + '</div></div>' : '';\nhero('à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦¦à¦¾à¦“, à¦«à¦² à¦œà¦¾à¦¨à§‹ à¦¸à¦¾à¦¥à§‡ à¦¸à¦¾à¦¥à§‡', 'à¦…à¦¨à¦²à¦¾à¦‡à¦¨ MCQ à¦“ à¦²à¦¿à¦–à¦¿à¦¤ à¦ªà¦°à§€à¦•à§à¦·à¦¾à¥¤ à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦¶à§‡à¦·à§‡ à¦¸à¦
à¦¿à¦• à¦‰à¦¤à§à¦¤à¦° à¦†à¦° à¦¬à§à¦¯à¦¾à¦–à§à¦¯à¦¾ à¦¦à§‡à¦–à¦¤à§‡ à¦ªà¦¾à¦°à¦¬à§‡à¥¤ Choose your exam below and answer before the time runs out.', SITE.photo ? 'photo' : true, tc);\napp.innerHTML = '<div class=\"lift\"><div class=\"card\"><div class=\"empty\">Loading examsâ€¦</div></div></div>';\nlet exams;\ntry {\nconst fresh = BOOT_EXAMS && Date.now() - BOOT_AT < 60000;\nconst cachedEx = firstHome && !fresh ? store.get('exams', null) : null;\nif (fresh) { exams = BOOT_EXAMS; BOOT_EXAMS = null; }\nelse if (cachedEx) { exams = cachedEx; bootP.then(() => { if (BOOT_EXAMS && NAV_ON === 'home' && !timerId && app.querySelector('#meF, #myProf') && JSON.stringify(BOOT_EXAMS) !== JSON.stringify(cachedEx)) studentHome(); }); }\nelse { exams = await api('listOpenExams'); store.set('exams', exams); }\nfirstHome = false;\nexams = exams.filter(x => secOn(secKey(x.section)));\nLAST_EXAMS = exams;\n} catch (e) { app.innerHTML = '<div class=\"lift notice err\">' + esc(e.message) + '</div>'; return; }\nconst me = getMe();\nconst meCard = me.name && me.roll\n? '<div class=\"card me\">' + avHtml(me.avatar, me.name) + '<div class=\"who\"><span class=\"small mute\">à¦¸à§à¦¬à¦¾à¦—à¦¤à¦® ðŸ‘‹</span><b>' + esc(me.name) + '</b><span class=\"small mute\">Roll ' + esc(me.roll) + (me.cls ? ' Â· ' + esc(me.cls) : '') + (me.profile ? ' Â· âœ“ Profile' : '') + '</span></div><div class=\"row\"><button class=\"btn sm ghost\" id=\"myProf\">à¦†à¦®à¦¾à¦° à¦ªà§à¦°à§‹à¦«à¦¾à¦‡à¦²</button><button class=\"btn sm ghost\" id=\"chMe\">à¦…à¦¨à§à¦¯ à¦°à§‹à¦²</button></div></div>'\n: '<form class=\"card\" id=\"meF\"><h3 style=\"margin-bottom:4px\">à¦¤à§‹à¦®à¦¾à¦° à¦¨à¦¾à¦® à¦†à¦° à¦°à§‹à¦² à¦²à§‡à¦–à§‹</h3><p class=\"small mute\" style=\"margin:0 0 14px\">à¦à¦•à¦¬à¦¾à¦° à¦²à¦¿à¦–à¦²à§‡à¦‡ à¦¹à¦¬à§‡, à¦à¦‡ à¦«à§‹à¦¨/à¦•à¦®à§à¦ªà¦¿à¦‰à¦Ÿà¦¾à¦°à§‡ à¦®à¦¨à§‡ à¦¥à¦¾à¦•à¦¬à§‡à¥¤ à¦ªà¦°à§‡à¦° à¦ªà¦°à§€à¦•à§à¦·à¦¾à¦¯à¦¼ à¦†à¦° à¦²à¦¿à¦–à¦¤à§‡ à¦¹à¦¬à§‡ à¦¨à¦¾à¥¤</p><div class=\"f2\"><div><label for=\"sName\">Your name</label><input type=\"text\" id=\"sName\" autocomplete=\"name\" placeholder=\"à¦¤à§‹à¦®à¦¾à¦° à¦¨à¦¾à¦®\"></div>' +\n'<div><label for=\"sRoll\">Roll / ID</label><input type=\"text\" id=\"sRoll\" placeholder=\"e.g. 101\"></div></div><div class=\"row\" style=\"margin-top:14px\"><button class=\"btn\">Save âœ“</button><button type=\"button\" class=\"btn ghost\" id=\"myProf\">à¦ªà§à¦°à§‹à¦«à¦¾à¦‡à¦² / à¦²à¦—à¦‡à¦¨ (optional)</button></div></form>';\nconst notices = (SITE.notices || []).length ? '<div class=\"card notices\"><h3>ðŸ“¢ à¦¨à§‹à¦Ÿà¦¿à¦¶ à¦¬à§‹à¦°à§à¦¡</h3>' + SITE.notices.map(n => '<div class=\"nitem\"><span class=\"small mute\">' + esc(fmtTime(n.time)) + '</span><div>' + esc(n.text) + '</div></div>').join('') + '</div>' : '';\n// à¦šà¦²à¦®à¦¾à¦¨ à¦ªà¦°à§€à¦•à§à¦·à¦¾ sits high on the page (right after the welcome card) so students see exams first\nconst examsBlock = '<button class=\"card exam-entry\" id=\"examsEntry\"><span class=\"ee-ic\">ðŸ“</span><span class=\"ee-tx\"><b>à¦šà¦²à¦®à¦¾à¦¨ à¦ªà¦°à§€à¦•à§à¦·à¦¾</b><span class=\"small mute\">' + exams.length + ' à¦Ÿà¦¿ à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦šà¦¾à¦²à§ à¦†à¦›à§‡ Â· à¦¦à§‡à¦–à¦¤à§‡ à¦šà¦¾à¦ªà§‹</span></span><span class=\"ee-go\">à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦¦à¦¾à¦“ â†’</span></button>';\napp.innerHTML = '<div class=\"lift home7\">' + (me.name && me.roll ? todayCardHtml(me, exams.length) : '') + meCard + examsBlock + toolsHtml() + notices +\n'<div class=\"sec\" id=\"resSec\"><h2>ðŸ“Š à¦†à¦®à¦¾à¦° à¦°à§‡à¦œà¦¾à¦²à§à¦Ÿ</h2></div><div class=\"card\">' + (me.roll ? '<div id=\"lookOut\"><p class=\"mute small\">Loadingâ€¦</p></div>'\n: '<p class=\"small mute\" style=\"margin:0 0 12px\">à¦²à¦¿à¦–à¦¿à¦¤ à¦‰à¦¤à§à¦¤à¦° à¦¶à¦¿à¦•à§à¦·à¦• à¦ªà¦°à§‡ à¦¦à§‡à¦–à¦¬à§‡à¦¨à¥¤ Write your roll to see your marks.</p><form class=\"linkbox\" id=\"lookF\"><input type=\"text\" id=\"lookRoll\" placeholder=\"Your roll / ID\" aria-label=\"Your roll\"><button class=\"btn ghost\">Show my marks</button></form><div id=\"lookOut\"></div>') + '</div>' +\nteacherAbout() + '</div>';\nwireTools(app);\n{ const ee = document.getElementById('examsEntry'); if (ee) ee.onclick = examsPage; }\nif (me.name && me.roll) fillStudyCheckin(me);\napp.querySelectorAll('[data-today]').forEach(b => b.onclick = () => { const g = b.dataset.today; if (g === 'exams') examsPage(); else navGo(g); });\nif (SITE.aiOn && F().aiChat && !ss.get('warm')) { ss.set('warm', 1); setTimeout(() => api('ping').catch(() => {}), 1500); }\nconst out = document.getElementById('lookOut');\nconst look = async roll => { out.innerHTML = '<p class=\"mute small\">Lookingâ€¦</p>'; try { out.innerHTML = await myResultsHtml(roll); wireReview(out, roll); } catch (e) { out.innerHTML = '<p class=\"notice err\" style=\"margin-top:12px\">' + esc(e.message) + '</p>'; } };\nif (me.roll) look(me.roll);\nelse document.getElementById('lookF').onsubmit = ev => { ev.preventDefault(); look(document.getElementById('lookRoll').value); };\nconst mp = document.getElementById('myProf'); if (mp) mp.onclick = studentProfile;\nconst ch = document.getElementById('chMe'); if (ch) ch.onclick = () => { setMe({ name: '', roll: '' }); studentHome(); };\nconst mf = document.getElementById('meF');\nif (mf) mf.onsubmit = ev => {\nev.preventDefault();\nconst name = document.getElementById('sName').value.trim(), roll = document.getElementById('sRoll').value.trim();\nif (!name || !roll) { toast('à¦¨à¦¾à¦® à¦†à¦° à¦°à§‹à¦² à¦¦à§à¦Ÿà§‹à¦‡ à¦²à§‡à¦–à§‹'); (name ? document.getElementById('sRoll') : document.getElementById('sName')).focus(); return; }\nsetMe({ name, roll }); toast('Saved âœ“'); studentHome();\n};\n}\n\n/* ---------- ðŸ“ exams open on their own page (not cluttering home) ---------- */\nfunction mountExams(exams, me) {\nconst examCard = examCardHtml;\nlet sel = store.get('sect', null) || classSection(me.cls) || 'all';\nconst counts = {}; exams.forEach(x => { const k = secKey(x.section); counts[k] = (counts[k] || 0) + 1; });\nif (sel !== 'all' && !counts[sel]) sel = 'all';\nlet sub = store.get('subj', 'all'), chf = 'all';\nconst drawExams = () => {\nconst inSec = exams.filter(x => sel === 'all' || secKey(x.section) === sel);\nconst sc = {}; inSec.forEach(x => { const k = subKey(x.subj); sc[k] = (sc[k] || 0) + 1; });\nObject.keys(sc).forEach(k => { if (!secSubs(sel).includes(k)) { sc.other = (sc.other || 0) + sc[k]; } });\nif (sub !== 'all' && !sc[sub]) sub = 'all';\ndocument.getElementById('subs').innerHTML = '<span class=\"subs-h\">' + (sel === 'all' ? 'à¦¬à¦¿à¦·à¦¯à¦¼:' : esc(secLabel(sel)) + ' â€º à¦¬à¦¿à¦·à¦¯à¦¼:') + '</span>' + [['all', 'âœ¨', 'à¦¸à¦¬ à¦¬à¦¿à¦·à¦¯à¦¼', '', inSec.length]].concat(SUBJECTS.filter(([k]) => secSubs(sel).includes(k) && (k !== 'other' || sc.other) && (sel !== 'all' || sc[k])).map(([k, ic, l, bn]) => [k, ic, l, bn, sc[k] || 0]))\n.map(([k, ic, l, bn, n]) => '<button class=\"subc sub-' + k + (sub === k ? ' on' : '') + '\" data-sub=\"' + k + '\"' + (n ? '' : ' disabled') + '>' + ic + ' ' + l + ' <small>' + n + '</small></button>').join('');\ndocument.getElementById('sects').innerHTML = [['all', 'ðŸ“š', 'à¦¸à¦¬ à¦ªà¦°à§€à¦•à§à¦·à¦¾', exams.length]].concat(SECTIONS.filter(([k]) => secOn(k) && (k !== 'other' || counts.other)).map(([k, ic, l]) => [k, ic, l, counts[k] || 0]))\n.map(([k, ic, l, n]) => '<button class=\"sect sect-' + k + (sel === k ? ' on' : '') + '\" data-sec=\"' + k + '\"><i>' + ic + '</i><span><b>' + l + '</b><small>' + n + ' à¦Ÿà¦¿ à¦ªà¦°à§€à¦•à§à¦·à¦¾</small></span></button>').join('');\nconst list0 = inSec.filter(x => sub === 'all' || subKey(x.subj) === sub || (sub === 'other' && !secSubs(sel).includes(subKey(x.subj))));\nconst cc = {}; if (sub !== 'all') list0.forEach(x => { const c = examChap(x), k = c ? String(c.n) : 'x'; (cc[k] = cc[k] || { c, n: 0 }).n++; });\nconst ckeys = Object.keys(cc).sort((a, b) => (a === 'x') - (b === 'x') || +a - +b);\nif (chf !== 'all' && !cc[chf]) chf = 'all';\ndocument.getElementById('chs').innerHTML = sub !== 'all' && ckeys.length > 1 ? '<span class=\"subs-h\">' + esc(subLabel(sub)) + ' â€º à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼:</span>' + [['all', 'à¦¸à¦¬', list0.length]].concat(ckeys.map(k => [k, k === 'x' ? 'à¦…à¦¨à§à¦¯à¦¾à¦¨à§à¦¯' : cc[k].c.whole ? 'ðŸ“š à¦ªà§à¦°à§‹ à¦¬à¦¿à¦·à¦¯à¦¼' : 'à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼ ' + bnNum(k), cc[k].n]))\n.map(([k, l, n]) => '<button class=\"subc' + (chf === k ? ' on' : '') + '\" data-ch=\"' + k + '\">' + l + ' <small>' + n + '</small></button>').join('') : '';\nconst list = chf === 'all' ? list0 : list0.filter(x => { const c = examChap(x); return (c ? String(c.n) : 'x') === chf; });\ndocument.getElementById('examBox').innerHTML = list.length ? (sub === 'all' ? (sel === 'all' ? groupBySection(list, examCard) : groupBySubject(list, examCard)) : groupByChapter(list, examChap, examCard))\n: '<div class=\"card empty\">' + (exams.length ? 'à¦à¦‡ à¦¸à§‡à¦•à¦¶à¦¨/à¦¬à¦¿à¦·à¦¯à¦¼à§‡ à¦à¦–à¦¨ à¦•à§‹à¦¨à§‹ à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦šà¦¾à¦²à§ à¦¨à§‡à¦‡à¥¤' : 'à¦à¦–à¦¨ à¦•à§‹à¦¨à§‹ à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦šà¦¾à¦²à§ à¦¨à§‡à¦‡à¥¤ No exam is open right now. Please check back later.') + '</div>';\n};\ndrawExams();\ndocument.getElementById('sects').onclick = e => { const b = e.target.closest('[data-sec]'); if (!b) return; if (b.dataset.sec === 'all') { sel = 'all'; store.set('sect', sel); sub = 'all'; store.set('subj', sub); drawExams(); } else { store.set('sect', b.dataset.sec); examSectionPage(b.dataset.sec); } };\ndocument.getElementById('subs').onclick = e => { const b = e.target.closest('[data-sub]'); if (b) { sub = b.dataset.sub; chf = 'all'; store.set('subj', sub); drawExams(); } };\ndocument.getElementById('chs').onclick = e => { const b = e.target.closest('[data-ch]'); if (b) { chf = b.dataset.ch; drawExams(); } };\ndocument.getElementById('examBox').onclick = e => { const b = e.target.closest('[data-start]'); if (b) startExam(exams.find(x => x.id === b.dataset.start)); };\n}\nasync function examsPage() {\nstopTimer(); await siteReady; paintNav('home');\nif (!gateOK()) return gatePage('home');\nhero('ðŸ“ à¦šà¦²à¦®à¦¾à¦¨ à¦ªà¦°à§€à¦•à§à¦·à¦¾', 'à¦¤à§‹à¦®à¦¾à¦° à¦œà¦¨à§à¦¯ à¦–à§‹à¦²à¦¾ à¦¸à¦¬ MCQ à¦“ à¦²à¦¿à¦–à¦¿à¦¤ à¦ªà¦°à§€à¦•à§à¦·à¦¾à¥¤ à¦¨à¦¿à¦š à¦¥à§‡à¦•à§‡ à¦¬à§‡à¦›à§‡ à¦¨à¦¿à¦¯à¦¼à§‡ à¦¶à§à¦°à§ à¦•à¦°à§‹à¥¤', false);\napp.innerHTML = '<div class=\"lift\"><div class=\"card\"><div class=\"empty\">Loading examsâ€¦</div></div></div>';\nlet exams;\ntry {\nconst fresh = BOOT_EXAMS && Date.now() - BOOT_AT < 60000;\nconst cachedEx = !fresh ? store.get('exams', null) : null;\nif (fresh) { exams = BOOT_EXAMS; BOOT_EXAMS = null; }\nelse if (cachedEx) { exams = cachedEx; }\nelse { exams = await api('listOpenExams'); store.set('exams', exams); }\nexams = exams.filter(x => secOn(secKey(x.section)));\nLAST_EXAMS = exams;\n} catch (e) { app.innerHTML = '<div class=\"lift notice err\">' + esc(e.message) + '</div>'; return; }\nconst me = getMe();\napp.innerHTML = '<div class=\"lift\"><div class=\"row\" style=\"margin-bottom:12px\"><button class=\"btn ghost sm\" id=\"exBack\">â† à¦¹à§‹à¦®</button></div>' +\n'<div class=\"sec\" id=\"examsSec\"><h2>ðŸ“ à¦šà¦²à¦®à¦¾à¦¨ à¦ªà¦°à§€à¦•à§à¦·à¦¾</h2><span class=\"tag\">' + exams.length + '</span></div><div class=\"sects\" id=\"sects\"></div><div class=\"subs\" id=\"subs\"></div><div class=\"subs chips-ch\" id=\"chs\"></div><div id=\"examBox\"></div></div>';\ndocument.getElementById('exBack').onclick = studentHome;\nmountExams(exams, me);\n}\n\n/* student's own profile: optional, saved on this device and (with a PIN) in the teacher's sheet */\nasync function studentProfile(opts) {\nopts = opts || {};\nstopTimer(); await siteReady; paintNav('profile');\nconst me = getMe();\nhero('à¦†à¦®à¦¾à¦° à¦ªà§à¦°à§‹à¦«à¦¾à¦‡à¦²', me.profile ? 'à¦¤à§‹à¦®à¦¾à¦° à¦¤à¦¥à§à¦¯ à¦†à¦° à¦¸à¦¬ à¦ªà¦°à§€à¦•à§à¦·à¦¾à¦° à¦°à§‡à¦œà¦¾à¦²à§à¦Ÿ à¦à¦• à¦œà¦¾à¦¯à¦¼à¦—à¦¾à¦¯à¦¼à¥¤' : 'à¦ªà§à¦°à§‹à¦«à¦¾à¦‡à¦² à¦¬à¦¾à¦¨à¦¾à¦¨à§‹ à¦‡à¦šà§à¦›à¦¾ à¦•à¦°à¦²à§‡, à¦¨à¦¾ à¦¬à¦¾à¦¨à¦¾à¦²à§‡à¦“ à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦¦à§‡à¦“à¦¯à¦¼à¦¾ à¦¯à¦¾à¦¬à§‡à¥¤ With a PIN you can log in from any phone.', false);\nconst fld = (id, label, val, type, ph) => '<div><label for=\"' + id + '\">' + label + '</label><input type=\"' + (type || 'text') + '\" id=\"' + id + '\" value=\"' + esc(val || '') + '\" placeholder=\"' + esc(ph || '') + '\"' + (type === 'password' ? ' inputmode=\"numeric\" autocomplete=\"off\"' : '') + '></div>';\nconst form = (title, btn) => '<form class=\"card\" id=\"pF\"><h3 style=\"margin-bottom:14px\">' + title + '</h3><div class=\"f2\">' + fld('pName', 'à¦¨à¦¾à¦® Â· Name *', me.name) + fld('pRoll', 'à¦°à§‹à¦² Â· Roll *', me.roll, 'text', 'e.g. 101') + fld('pCls', 'à¦•à§à¦²à¦¾à¦¸ / à¦¬à§à¦¯à¦¾à¦š', me.cls, 'text', 'e.g. HSC 2027') + fld('pSchool', 'à¦¸à§à¦•à§à¦² / à¦•à¦²à§‡à¦œ', me.school) + fld('pPhone', 'à¦«à§‹à¦¨ (optional)', me.phone, 'tel') + fld('pGName', 'ðŸ‘ª à¦…à¦­à¦¿à¦­à¦¾à¦¬à¦•à§‡à¦° à¦¨à¦¾à¦®', me.gname, 'text', 'e.g. à¦¬à¦¾à¦¬à¦¾ / à¦®à¦¾') + fld('pGPhone', 'ðŸ‘ª à¦…à¦­à¦¿à¦­à¦¾à¦¬à¦•à§‡à¦° à¦«à§‹à¦¨ (WhatsApp)', me.gphone, 'tel', '01XXXXXXXXX') + fld('pGEmail', 'ðŸ‘ª à¦…à¦­à¦¿à¦­à¦¾à¦¬à¦•à§‡à¦° à¦‡à¦®à§‡à¦‡à¦² (à¦°à§‡à¦œà¦¾à¦²à§à¦Ÿ à¦¯à¦¾à¦¬à§‡)', me.gemail, 'email', 'optional') + fld('pPin', me.profile ? 'PIN (à¦¤à§‹à¦®à¦¾à¦° à¦†à¦—à§‡à¦° PIN)' : 'à¦¨à¦¤à§à¦¨ PIN à¦¬à¦¾à¦¨à¦¾à¦“ (à§ª à¦…à¦•à§à¦·à¦° à¦¬à¦¾ à¦¬à§‡à¦¶à¦¿) *', '', 'password', 'â€¢â€¢â€¢â€¢') + '</div>' +\n'<p class=\"small mute\" style=\"margin:10px 0 0\">PIN à¦®à¦¨à§‡ à¦°à¦¾à¦–à§‹à¥¤ à¦…à¦¨à§à¦¯ à¦«à§‹à¦¨ à¦¥à§‡à¦•à§‡ à¦°à§‹à¦² + PIN à¦¦à¦¿à¦¯à¦¼à§‡ à¦ªà§à¦°à§‹à¦«à¦¾à¦‡à¦² à¦–à§à¦²à¦¤à§‡ à¦ªà¦¾à¦°à¦¬à§‡à¥¤ PIN à¦­à§à¦²à§‡ à¦—à§‡à¦²à§‡ à¦¶à¦¿à¦•à§à¦·à¦•à¦•à§‡ à¦¬à¦²à§‹à¥¤</p><div id=\"pErr\" class=\"notice err hide\" style=\"margin-top:12px\"></div><div class=\"row\" style=\"margin-top:14px\"><button class=\"btn warm\">' + btn + '</button><button type=\"button\" class=\"btn ghost\" id=\"pBack\">â† Back</button></div></form>';\nlet html = '<div class=\"lift paper\">';\nif (me.profile) {\nhtml += '<div class=\"card me\" style=\"margin-bottom:18px\">' + avHtml(me.avatar, me.name) + '<div class=\"who\"><b>' + esc(me.name) + '</b><span class=\"small mute\">Roll ' + esc(me.roll) + [me.cls, me.school, me.phone].filter(Boolean).map(v => ' Â· ' + esc(v)).join('') + '</span></div><div class=\"row\"><button class=\"btn sm ghost\" id=\"avPick\">ðŸŽ¨ à¦…à§à¦¯à¦¾à¦­à¦¾à¦Ÿà¦¾à¦° à¦¬à¦¾à¦¨à¦¾à¦“</button><button class=\"btn sm ghost\" id=\"pEdit\">Edit</button><button class=\"btn sm danger\" id=\"pOut\">Log out</button></div></div><div id=\"avBox\" class=\"hide\" style=\"margin-bottom:18px\"></div><div id=\"pEditBox\" class=\"hide\" style=\"margin-bottom:18px\">' + form('à¦ªà§à¦°à§‹à¦«à¦¾à¦‡à¦² à¦à¦¡à¦¿à¦Ÿ', 'Save') + '</div>';\n} else {\nhtml += (F().profiles ? form('à¦¨à¦¤à§à¦¨ à¦ªà§à¦°à§‹à¦«à¦¾à¦‡à¦² à¦¬à¦¾à¦¨à¦¾à¦“', 'à¦ªà§à¦°à§‹à¦«à¦¾à¦‡à¦² Save à¦•à¦°à§‹') : '<div class=\"card notice\">à¦¨à¦¤à§à¦¨ à¦ªà§à¦°à§‹à¦«à¦¾à¦‡à¦² à¦¬à¦¾à¦¨à¦¾à¦¨à§‹ à¦à¦–à¦¨ à¦¬à¦¨à§à¦§à¥¤ à¦†à¦—à§‡à¦° à¦ªà§à¦°à§‹à¦«à¦¾à¦‡à¦² à¦¥à¦¾à¦•à¦²à§‡ à¦¨à¦¿à¦šà§‡ à¦²à¦—à¦‡à¦¨ à¦•à¦°à§‹à¥¤</div><form id=\"pF\" class=\"hide\"></form>') + '<form class=\"card\" id=\"lgF\" style=\"margin-top:18px\"><h3 style=\"margin-bottom:12px\">à¦†à¦—à§‡à¦‡ à¦ªà§à¦°à§‹à¦«à¦¾à¦‡à¦² à¦†à¦›à§‡? à¦²à¦—à¦‡à¦¨ à¦•à¦°à§‹</h3><div class=\"f2\">' + fld('lRoll', 'Roll', '') + fld('lPin', 'PIN', '', 'password') + '</div><div id=\"lErr\" class=\"notice err hide\" style=\"margin-top:12px\"></div><button class=\"btn\" style=\"margin-top:14px\">Log in</button></form>';\n}\nif (me.roll) html += achievementsHtml();\nhtml += '<div class=\"sec\" id=\"aiSec\"><h2>ðŸ¤– AI à¦ªà¦¡à¦¼à¦¾à¦° à¦¸à¦¹à¦¾à¦¯à¦¼à¦•</h2></div><p class=\"mute small\" style=\"margin:-8px 0 12px\">à¦ªà¦¡à¦¼à¦¾à¦° à¦¯à§‡à¦•à§‹à¦¨à§‹ à¦ªà§à¦°à¦¶à§à¦¨ à¦¬à¦¾à¦‚à¦²à¦¾ à¦¬à¦¾ English à¦ à¦²à§‡à¦–à§‹, AI à¦¸à¦¹à¦œ à¦•à¦°à§‡ à¦¬à§à¦à¦¿à¦¯à¦¼à§‡ à¦¦à§‡à¦¬à§‡à¥¤</p><div id=\"aiBox\"></div>';\nhtml += (me.roll ? '<div class=\"sec\"><h2>à¦†à¦®à¦¾à¦° à¦¸à¦¬ à¦°à§‡à¦œà¦¾à¦²à§à¦Ÿ</h2></div><div class=\"card\" id=\"pRes\"><p class=\"mute small\">Loadingâ€¦</p></div>' : '') + '</div>';\napp.innerHTML = html;\nconst back = document.getElementById('pBack'); if (back) back.onclick = () => me.profile ? document.getElementById('pEditBox').classList.add('hide') : studentHome();\nconst ed = document.getElementById('pEdit'); if (ed) ed.onclick = () => document.getElementById('pEditBox').classList.toggle('hide');\nconst lo = document.getElementById('pOut'); if (lo) lo.onclick = () => { setMe({ name: '', roll: '' }); toast('Logged out'); studentHome(); };\nconst avp = document.getElementById('avPick'), avb = document.getElementById('avBox');\nif (avp && avb) {\nlet ix = avIxFrom(getMe().avatar || '');\nconst miniStyle = i => avSvg(avCfgFromIx(Object.assign({}, ix, { st: i, hj: -1 })));\nconst miniHijab = () => avSvg(avCfgFromIx(Object.assign({}, ix, { hj: ix.hj >= 0 ? ix.hj : 0 })));\nconst miniGlass = g => avSvg(avCfgFromIx(Object.assign({}, ix, { gl: g })));\nconst miniHp = h => avSvg(avCfgFromIx(Object.assign({}, ix, { hp: h })));\nconst sw = (list, key, isHair) => list.map((col, i) => '<button type=\"button\" class=\"av-sw' + (ix[key] === i ? ' on' : '') + '\" data-k=\"' + key + '\" data-i=\"' + i + '\" style=\"background:' + col + '\" aria-label=\"' + (isHair ? 'hair' : '') + ' colour ' + (i + 1) + '\"></button>').join('');\n// a row of preview tiles (each shows the avatar with that one option changed)\nconst tileRow = items => '<div class=\"av-styles\">' + items.map(t => '<button type=\"button\" class=\"av-stile' + (t.on ? ' on' : '') + '\" ' + t.data + '><span class=\"av-mini\" style=\"background:' + avBg() + '\">' + t.svg + '</span><small>' + t.l + '</small></button>').join('') + '</div>';\nconst render = () => {\n
 const o = avCfgFromIx(ix);\n
 const hairTiles = AV_STYLE.map(([k, l], i) => ({ l: l, svg: miniStyle(i), on: ix.hj < 0 && ix.st === i, data: 'data-st=\"' + i + '\"' }))\n
 
 .concat([{ l: 'à¦¹à¦¿à¦œà¦¾à¦¬', svg: miniHijab(), on: ix.hj >= 0, data: 'data-hjtile=\"1\"' }]);\n
 const glassTiles = AV_GLASS.map((l, i) => ({ l: l, svg: miniGlass(i), on: (ix.gl || 0) === i, data: 'data-gl=\"' + i + '\"' }));\n
 const hpTiles = [{ l: 'à¦¨à§‡à¦‡', svg: miniHp(-1), on: ix.hp < 0, data: 'data-hp=\"-1\"' }]\n
 
 .concat(AV_HP.map((c, i) => ({ l: AV_HP_L[i], svg: miniHp(i), on: ix.hp === i, data: 'data-hp=\"' + i + '\"' })));\n
 avb.innerHTML = '<div class=\"card av-build\">' +\n
 
 '<div class=\"av-top\"><div class=\"av-prev\" style=\"background:' + avBg() + '\">' + avSvg(o) + '</div>' +\n
 
 
 '<div class=\"av-ctl\"><button type=\"button\" class=\"btn ghost\" id=\"avRnd\">ðŸŽ² à¦à¦²à§‹à¦®à§‡à¦²à§‹</button><button type=\"button\" class=\"btn\" id=\"avKeep\">âœ“ à¦à¦Ÿà¦¾à¦‡ à¦°à¦¾à¦–à§‹</button></div></div>' +\n
 
 '<h4 class=\"av-h\">à¦šà§‡à¦¹à¦¾à¦°à¦¾à¦° à¦°à¦‚</h4><div class=\"av-swatch\">' + sw(AV_SKIN, 'sk') + '</div>' +\n
 
 '<h4 class=\"av-h\">à¦šà§à¦²à§‡à¦° à¦§à¦°à¦¨</h4>' + tileRow(hairTiles) +\n
 
 (ix.hj >= 0\n
 
 
 ? '<h4 class=\"av-h\">à¦¹à¦¿à¦œà¦¾à¦¬à§‡à¦° à¦°à¦‚</h4><div class=\"av-swatch\">' + sw(AV_HIJAB, 'hj') + '</div>'\n
 
 
 : '<h4 class=\"av-h\">à¦šà§à¦²à§‡à¦° à¦°à¦‚</h4><div class=\"av-swatch\">' + sw(AV_HAIRC, 'hc', 1) + '</div>') +\n
 
 '<h4 class=\"av-h\">à¦šà¦¶à¦®à¦¾</h4>' + tileRow(glassTiles) +\n
 
 '<h4 class=\"av-h\">à¦¹à§‡à¦¡à¦«à§‹à¦¨</h4>' + tileRow(hpTiles) +\n
 
 '<h4 class=\"av-h\">à¦œà¦¾à¦®à¦¾à¦° à¦°à¦‚</h4><div class=\"av-swatch\">' + sw(AV_SHIRT, 'sh') + '</div>' +\n
 
 '<p class=\"small mute\" style=\"margin-top:10px\">à¦¯à¦¾ à¦‡à¦šà§à¦›à¦¾ à¦¬à§‡à¦›à§‡ à¦¨à¦¾à¦“, à¦¤à¦¾à¦°à¦ªà¦° \"âœ“ à¦à¦Ÿà¦¾à¦‡ à¦°à¦¾à¦–à§‹\" à¦šà¦¾à¦ªà§‹à¥¤ à¦ªà§à¦°à§‹à¦«à¦¾à¦‡à¦² à¦•à¦°à¦¾ à¦¥à¦¾à¦•à¦²à§‡ à¦¸à¦¬ à¦«à§‹à¦¨à§‡ à¦à¦•à¦‡ à¦¥à¦¾à¦•à¦¬à§‡à¥¤</p></div>';\n};\nconst refreshTops = html => { document.querySelectorAll('.card.me .av').forEach(el => { el.outerHTML = html; }); };\navp.onclick = () => { avb.classList.toggle('hide'); if (!avb.classList.contains('hide')) { ix = avIxFrom(getMe().avatar || ''); render(); avb.scrollIntoView({ behavior: 'smooth', block: 'nearest' }); } };\navb.onclick = async e => {\n
 const st = e.target.closest('[data-st]'); if (st) { ix.st = +st.dataset.st; ix.hj = -1; render(); return; } // pick a hair style â†’ hijab off\n
 if (e.target.closest('[data-hjtile]')) { ix.hj = ix.hj >= 0 ? ix.hj : 0; render(); return; } // hijab on\n
 const gl = e.target.closest('[data-gl]'); if (gl) { ix.gl = +gl.dataset.gl; render(); return; }\n
 const hp = e.target.closest('[data-hp]'); if (hp) { ix.hp = +hp.dataset.hp; render(); return; }\n
 const col = e.target.closest('[data-k]'); if (col) { ix[col.dataset.k] = +col.dataset.i; render(); return; }\n
 if (e.target.closest('#avRnd')) { ix = avRndIx(); render(); return; }\n
 if (e.target.closest('#avKeep')) {\n
 
 const id = avEnc(ix), m = getMe(); m.avatar = id; setMe(m);\n
 
 refreshTops(avHtml(id, m.name)); avb.classList.add('hide'); toast('à¦…à§à¦¯à¦¾à¦­à¦¾à¦Ÿà¦¾à¦° à¦¸à§‡à¦­ à¦¹à¦²à§‹ âœ“');\n
 
 if (m.roll && m.token) { try { await api('setAvatar', m.roll, m.token, id); } catch (er) {} }\n
 }\n};\n}\ndocument.getElementById('pF').onsubmit = async ev => {\nev.preventDefault(); const er = document.getElementById('pErr'), btn = ev.target.querySelector('button'); er.classList.add('hide');\nconst v = id => document.getElementById(id).value.trim();\nconst p = { name: v('pName'), roll: v('pRoll'), cls: v('pCls'), school: v('pSchool'), phone: v('pPhone'), gname: v('pGName'), gphone: v('pGPhone'), gemail: v('pGEmail'), pin: document.getElementById('pPin').value };\nif (!p.name || !p.roll) { er.textContent = 'à¦¨à¦¾à¦® à¦†à¦° à¦°à§‹à¦² à¦²à§‡à¦–à§‹à¥¤'; er.classList.remove('hide'); return; }\nbtn.disabled = true;\ntry { const r = await api('saveProfile', p); setMe(Object.assign({}, r, { profile: true })); toast('à¦ªà§à¦°à§‹à¦«à¦¾à¦‡à¦² Save à¦¹à¦¯à¦¼à§‡à¦›à§‡ âœ“'); if (!gateOK()) return gatePage('home'); studentProfile(); }\ncatch (e) { er.textContent = e.message; er.classList.remove('hide'); btn.disabled = false; }\n};\nconst lg = document.getElementById('lgF');\nif (lg) lg.onsubmit = async ev => {\nev.preventDefault(); const er = document.getElementById('lErr'), btn = ev.target.querySelector('button'); er.classList.add('hide'); btn.disabled = true;\ntry { const r = await api('loadProfile', document.getElementById('lRoll').value.trim(), document.getElementById('lPin').value); setMe(Object.assign({}, r, { profile: true })); toast('à¦¸à§à¦¬à¦¾à¦—à¦¤à¦®, ' + r.name); if (!gateOK()) return gatePage('home'); studentProfile(); }\ncatch (e) { er.textContent = e.message; er.classList.remove('hide'); btn.disabled = false; }\n};\nconst aiBox = document.getElementById('aiBox');\nif (SITE.aiOn && F().aiChat) mountChat(aiBox, opts.ai);\nelse aiBox.innerHTML = '<div class=\"card empty\">AI à¦à¦–à¦¨ à¦šà¦¾à¦²à§ à¦¨à§‡à¦‡à¥¤ à¦¶à¦¿à¦•à§à¦·à¦• à¦šà¦¾à¦²à§ à¦•à¦°à¦²à§‡ à¦à¦–à¦¾à¦¨à§‡ à¦ªà§à¦°à¦¶à§à¦¨ à¦•à¦°à¦¤à§‡ à¦ªà¦¾à¦°à¦¬à§‡à¥¤' + (opts.ai ? '<div class=\"ansbox\" style=\"text-align:left;margin-top:14px\">' + esc(opts.ai) + '</div>' : '') + '</div>';\nif (opts.ai) setTimeout(() => document.getElementById('aiSec').scrollIntoView({ behavior: 'smooth', block: 'start' }), 50); else window.scrollTo(0, 0);\nconst ph = store.get('prac', []);\nif (ph.length) app.querySelector('.lift').insertAdjacentHTML('beforeend', '<div class=\"sec\"><h2>PDF à¦ªà§à¦°à§à¦¯à¦¾à¦•à¦Ÿà¦¿à¦¸ (à¦à¦‡ à¦«à§‹à¦¨à§‡)</h2></div><div class=\"card\"><div class=\"scroll\"><table class=\"stack\"><thead><tr><th>PDF</th><th class=\"n\">Marks</th><th class=\"n\">%</th></tr></thead><tbody>' + ph.slice(0, 20).map(h => '<tr><td data-l=\"PDF\"><b>' + esc(h.title) + '</b><div class=\"small mute\">' + esc(fmtTime(h.time)) + '</div></td><td class=\"n\" data-l=\"Marks\">' + h.score + ' / ' + h.total + '</td><td class=\"n\" data-l=\"%\"><b>' + h.percent + '%</b></td></tr>').join('') + '</tbody></table></div></div>');\nconst pr = document.getElementById('pRes');\nif (pr) { try { pr.innerHTML = await myResultsHtml(me.roll); wireReview(pr, me.roll); } catch (e) { pr.innerHTML = '<p class=\"notice err\">' + esc(e.message) + '</p>'; } }\n}\n\nasync function takeExam(id, name, roll, local) {\nslimHero(); loading('Opening examâ€¦');\nlet ex;\ntry { ex = local ? local.ex : await api('getExam', id); } catch (e) { app.innerHTML = '<div class=\"notice err\">' + esc(e.message) + '</div>'; return; }\nconst key = 'run_' + id + '_' + roll;\nconst saved = store.get(key, null);\nconst shuf = a => { a = a.slice(); for (let i = a.length - 1; i > 0; i--) { const j = Math.floor(Math.random() * (i + 1)); [a[i], a[j]] = [a[j], a[i]]; } return a; };\nconst idx = n => Array.from({ length: n }, (_, i) => i);\nconst st = saved && saved.n === ex.questions.length && saved.order ? saved : { ans: ex.questions.map(() => null), end: ex.minutes ? Date.now() + ex.minutes * 60000 : 0, n: ex.questions.length, away: 0, t0: Date.now(),\norder: ex.shuffle ? shuf(idx(ex.questions.length)) : idx(ex.questions.length), opt: ex.questions.map(q => ex.shuffle ? shuf(idx((q.opts || []).length)) : idx((q.opts || []).length)) };\nstore.set(key, st);\nlet sent = false;\nconst answered = i => isW(ex.questions[i]) ? !!String(st.ans[i] || '').trim() : st.ans[i] != null;\n\nconst bar = document.createElement('div'); bar.className = 'bar';\nbar.innerHTML = '<div class=\"wrap\"><div><b>' + esc(ex.title) + '</b><div class=\"small mute\">' + esc(name) + ' Â· Roll ' + esc(roll) + '</div></div><div class=\"prog\"><i id=\"pg\"></i></div><span class=\"small mute\" id=\"cnt\"></span>' + (ex.minutes ? '<span class=\"timer\" id=\"tm\"></span>' : '') + '</div>';\ndocument.querySelector('.top').after(bar); showNav(false);\ncleanupExam = () => { sent = true; document.removeEventListener('visibilitychange', onVis); app.removeEventListener('click', onClick); app.removeEventListener('input', onInput); };\n\napp.innerHTML = '<div class=\"paper\"><div class=\"notice\" style=\"margin-bottom:16px\">Stay on this page until you submit. Leaving the exam page is recorded for your teacher.</div>' + (ex.lock ? '<div class=\"notice\" style=\"margin-bottom:16px;background:var(--blankbg);color:var(--blank)\">ðŸ”’ à¦¸à¦¾à¦¬à¦§à¦¾à¦¨à§‡ à¦‰à¦¤à§à¦¤à¦° à¦¦à¦¾à¦“: à¦à¦•à¦¬à¦¾à¦° à¦•à§‹à¦¨à§‹ à¦…à¦ªà¦¶à¦¨à§‡ à¦Ÿà¦¿à¦• à¦¦à¦¿à¦²à§‡ à¦¸à§‡à¦Ÿà¦¾ à¦†à¦° à¦¬à¦¦à¦²à¦¾à¦¨à§‹ à¦¯à¦¾à¦¬à§‡ à¦¨à¦¾à¥¤</div>' : '') + (ex.neg > 0 ? '<div class=\"notice err\" style=\"margin-bottom:16px\">âš
 à¦ªà§à¦°à¦¤à¦¿à¦Ÿà¦¿ à¦­à§à¦² MCQ à¦‰à¦¤à§à¦¤à¦°à§‡ ' + num(ex.neg) + ' à¦®à¦¾à¦°à§à¦• à¦•à¦¾à¦Ÿà¦¾ à¦¯à¦¾à¦¬à§‡à¥¤ à¦¨à¦¿à¦¶à§à¦šà¦¿à¦¤ à¦¨à¦¾ à¦¹à¦²à§‡ à¦–à¦¾à¦²à¦¿ à¦°à¦¾à¦–à§‹à¥¤</div>' : '') + st.order.map((i, pos) => [ex.questions[i], i, pos]).map(([q, i, pos]) => '<div class=\"q\" id=\"q' + i + '\"><div class=\"num\">Question ' + (pos + 1) + ' of ' + ex.questions.length + ' Â· ' + num(qMarks(q)) + (qMarks(q) === 1 ? ' mark' : ' marks') + (isW(q) ? ' Â· written' : '') + '</div><div class=\"txt\">' + esc(q.q) + '</div>' +\n(isW(q) ? '<textarea class=\"wans\" data-w=\"' + i + '\" placeholder=\"Write your answer here\">' + esc(st.ans[i] || '') + '</textarea>'\n: st.opt[i].map((j, k) => '<button class=\"opt\" data-q=\"' + i + '\" data-o=\"' + j + '\"><span class=\"bub\">' + LETTERS[k] + '</span><span>' + esc(q.opts[j]) + '</span></button>').join('')) + '</div>').join('') +\n'<div class=\"card\"><h3>Done?</h3><div class=\"dots\" id=\"dots\"></div><button class=\"btn warm\" id=\"submit\" style=\"width:100%\">Submit answers</button></div></div>';\n\nfunction paint() {\nconst done = st.ans.filter((a, i) => answered(i)).length;\ndocument.getElementById('pg').style.width = (done * 100 / st.ans.length) + '%';\ndocument.getElementById('cnt').textContent = done + ' / ' + st.ans.length + ' answered';\napp.querySelectorAll('.opt').forEach(b => { b.classList.toggle('sel', st.ans[b.dataset.q] === Number(b.dataset.o)); b.classList.toggle('locked', !!ex.lock && st.ans[b.dataset.q] != null && st.ans[b.dataset.q] !== Number(b.dataset.o)); });\ndocument.getElementById('dots').innerHTML = st.order.map((i, pos) => '<button class=\"dot' + (answered(i) ? ' done' : '') + '\" data-go=\"' + i + '\" aria-label=\"Go to question ' + (pos + 1) + '\">' + (pos + 1) + '</button>').join('');\n}\nfunction onClick(e) {\nconst o = e.target.closest('.opt[data-q]');\nif (o && !sent) {\nif (ex.lock && st.ans[o.dataset.q] != null) { if (st.ans[o.dataset.q] !== Number(o.dataset.o)) toast('ðŸ”’ à¦à¦•à¦¬à¦¾à¦° à¦‰à¦¤à§à¦¤à¦° à¦¦à¦¿à¦²à§‡ à¦†à¦° à¦¬à¦¦à¦²à¦¾à¦¨à§‹ à¦¯à¦¾à¦¬à§‡ à¦¨à¦¾'); return; }\nst.ans[o.dataset.q] = Number(o.dataset.o); store.set(key, st); paint(); return;\n}\nconst g = e.target.closest('[data-go]'); if (g) { document.getElementById('q' + g.dataset.go).scrollIntoView({ behavior: 'smooth', block: 'center' }); return; }\nif (e.target.closest('#submit')) confirmSubmit();\n}\nlet saveT = null;\nfunction onInput(e) {\nconst t = e.target.closest('[data-w]'); if (!t || sent) return;\nst.ans[t.dataset.w] = t.value;\nclearTimeout(saveT); saveT = setTimeout(() => { store.set(key, st); paint(); }, 400);\n}\napp.addEventListener('click', onClick);\napp.addEventListener('input', onInput);\nfunction onVis() {\nif (sent) return;\nif (document.visibilityState === 'hidden') { st.away = (st.away || 0) + 1; store.set(key, st); }\nelse toast('You left the exam page (' + st.away + (st.away === 1 ? ' time' : ' times') + '). Your teacher can see this.');\n}\ndocument.addEventListener('visibilitychange', onVis);\nfunction confirmSubmit() {\nconst left = st.ans.filter((a, i) => !answered(i)).length;\nconst m = modal('<h3>Submit your answers?</h3><p class=\"mute\">' + (left ? left + ' question(s) are still blank. ' : 'You answered every question. ') + 'You cannot change answers after submitting.</p><div class=\"row\"><button class=\"btn warm\" id=\"yes\">Yes, submit</button><button class=\"btn ghost\" id=\"no\">Go back</button></div>');\nm.querySelector('#no').onclick = closeModal;\nm.querySelector('#yes').onclick = () => { closeModal(); send(false); };\n}\nasync function send(auto) {\nif (sent) return; sent = true; stopTimer(); clearTimeout(saveT);\napp.removeEventListener('click', onClick); app.removeEventListener('input', onInput); document.removeEventListener('visibilitychange', onVis);\nloading(auto ? 'Time is up. Submitting your answersâ€¦' : 'Submittingâ€¦');\ntry {\nconst r0 = local ? local.grade(st.ans) : await api('submitExam', id, name, roll, st.ans, st.away || 0, getMe().token || '');\nconst r = st.t0 && r0 && typeof r0 === 'object' ? Object.assign({}, r0, { took: Date.now() - st.t0 }) : r0;\nstore.del(key); bar.remove(); cleanupExam = null; showNav(true); showResult(ex, r, name);\n} catch (e) {\nsent = false;\napp.innerHTML = '<div class=\"paper\"><div class=\"notice err\">' + esc(e.message) + '</div><div class=\"row\" style=\"margin-top:16px\"><button class=\"btn\" id=\"retry\">Try again</button><button class=\"btn ghost\" id=\"back\">Back to exams</button></div></div>';\ndocument.getElementById('retry').onclick = () => send(auto);\ndocument.getElementById('back').onclick = () => { bar.remove(); cleanupExam = null; showNav(true); local ? pdfLibrary() : studentHome(); };\n}\n}\npaint();\nif (ex.minutes) {\nconst tm = document.getElementById('tm');\nconst tick = () => { const left = Math.max(0, st.end - Date.now()), s = Math.ceil(left / 1000); tm.textContent = Math.floor(s / 60) + ':' + String(s % 60).padStart(2, '0'); tm.classList.toggle('low', s <= 60); if (left <= 0) send(true); };\ntick(); timerId = setInterval(tick, 1000);\n}\n}\n\nfunction resExtra(r, cnt) {\nconst out = [];\nif (r.took > 0) { const s = Math.round(r.took / 1000); out.push('â± à¦¸à¦®à¦¯à¦¼ à¦²à§‡à¦—à§‡à¦›à§‡: ' + (s >= 60 ? Math.floor(s / 60) + ' à¦®à¦¿à¦¨à¦¿à¦Ÿ ' : '') + (s % 60) + ' à¦¸à§‡à¦•à§‡à¦¨à§à¦¡'); }\nif (r.neg > 0 && cnt && cnt.bad) out.push('âž– à¦¨à§‡à¦—à§‡à¦Ÿà¦¿à¦­ à¦®à¦¾à¦°à§à¦•: âˆ’' + num(Math.round(cnt.bad * r.neg * 100) / 100) + ' (' + cnt.bad + 'à¦Ÿà¦¾ à¦­à§à¦²)');\nreturn out.length ? '<br><span class=\"resx\">' + out.join(' Â· ') + '</span>' : '';\n}\nfunction showResult(ex, r, name, later) {\nhero(later ? esc(ex.title) : 'à¦§à¦¨à§à¦¯à¦¬à¦¾à¦¦, ' + esc(name) + '!', later ? 'à¦‰à¦¤à§à¦¤à¦° à¦†à¦° à¦¬à§à¦¯à¦¾à¦–à§à¦¯à¦¾ à¦¦à§‡à¦–à§‹à¥¤ Review your answers.' : 'à¦¤à§‹à¦®à¦¾à¦° à¦‰à¦¤à§à¦¤à¦° <b>' + esc(ex.title) + '</b> à¦œà¦®à¦¾ à¦¹à¦¯à¦¼à§‡à¦›à§‡à¥¤ Your answers have been submitted.', false);\nif (r.score == null) {\napp.innerHTML = '<div class=\"lift card empty\"><h2>Submitted âœ“</h2><p>à¦¶à¦¿à¦•à§à¦·à¦• à¦‰à¦¤à§à¦¤à¦° à¦¦à§‡à¦–à§‡ à¦®à¦¾à¦°à§à¦•à¦¸ à¦œà¦¾à¦¨à¦¾à¦¬à§‡à¦¨à¥¤ Your teacher will check your answers and share the marks.</p><button class=\"btn\" id=\"back\">Back to exams</button></div>';\ndocument.getElementById('back').onclick = studentHome; window.scrollTo(0, 0); return;\n}\nconst rv = r.review;\nconst state = q => isW(q) ? (String(q.chosen || '').trim() ? 'w' : 'blank') : !(q.chosen >= 0) ? 'blank' : q.chosen === q.correct ? 'ok' : 'bad';\nconst cnt = { ok: 0, bad: 0, blank: 0, w: 0 }; rv.forEach(q => cnt[state(q)]++);\nconst color = r.percent >= 80 ? 'var(--ok)' : r.percent >= 40 ? 'var(--teal2)' : 'var(--bad)';\nconst mcqTotal = rv.filter(q => !isW(q)).reduce((s, q) => s + qMarks(q), 0);\nconst sm = scoreMsg(r.pending ? (mcqTotal ? r.score * 100 / mcqTotal : 0) : r.percent);\nconst msg = r.pending ? 'MCQ à¦…à¦‚à¦¶ à¦¦à§‡à¦–à¦¾ à¦¹à¦¯à¦¼à§‡à¦›à§‡' : sm[0];\nconst cut = (r.neg > 0 && cnt.bad) ? ' à¦­à§à¦²à§‡à¦° à¦œà¦¨à§à¦¯ à¦•à¦¾à¦Ÿà¦¾ à¦—à§‡à¦›à§‡ ' + num(cnt.bad * r.neg) + ' à¦®à¦¾à¦°à§à¦• (' + cnt.bad + ' Ã— ' + num(r.neg) + ')à¥¤' : '';\nconst line = r.pending ? 'MCQ à¦¤à§‡ à¦ªà§‡à¦¯à¦¼à§‡à¦›à§‹ ' + num(r.score) + ' / ' + num(mcqTotal) + 'à¥¤ à¦²à¦¿à¦–à¦¿à¦¤ à¦‰à¦¤à§à¦¤à¦° à¦¶à¦¿à¦•à§à¦·à¦• à¦¦à§‡à¦–à¦¾à¦° à¦ªà¦° à¦ªà§à¦°à§‹ ' + num(r.total) + ' à¦®à¦¾à¦°à§à¦•à§‡à¦° à¦°à§‡à¦œà¦¾à¦²à§à¦Ÿ à¦ªà¦¾à¦¬à§‡à¥¤' : 'à¦¤à§à¦®à¦¿ à¦ªà§‡à¦¯à¦¼à§‡à¦›à§‹ ' + num(r.score) + ' / ' + num(r.total) + ' (' + r.percent + '%)à¥¤';\nconst autoOn = !ex.practice && SITE.aiOn && F().autoExp && !!(r.examId || ex.id);\nconst chip = (k, cls, label, n) => '<button class=\"chip ' + cls + (k === 'all' ? ' on' : '') + '\" data-f=\"' + k + '\"><b>' + n + '</b>' + label + '</button>';\napp.innerHTML = '<div class=\"lift paper\"><div class=\"card score\" style=\"margin-bottom:22px\"><div class=\"ring\">' + ringSvg(r.pending ? (mcqTotal ? r.score * 100 / mcqTotal : 0) : r.percent, color) + '<b><span>' + num(r.score) + '<small>of ' + num(r.pending ? mcqTotal : r.total) + '</small></span></b></div>' +\n'<div><h2>' + msg + '</h2>' + (r.note ? '<div class=\"tnote\" style=\"margin:8px 0\">ðŸ’¬ <b>à¦¶à¦¿à¦•à§à¦·à¦•à§‡à¦° à¦®à§‡à¦¸à§‡à¦œ:</b> ' + esc(r.note) + '</div>' : '') + (r.pending ? '' : '<div class=\"smsg sm-' + sm[2] + '\">' + sm[1] + '</div>') + '<p class=\"mute\" style=\"margin:6px 0 4px\">' + line + resExtra(r, cnt) + (cut ? '<br><b style=\"color:var(--bad)\">âš
' + cut + '</b>' : '') + '</p>' +\n'<div class=\"chips\">' + chip('all', '', 'à¦¸à¦¬', rv.length) + chip('ok', 'c-ok', 'âœ“ à¦¸à¦
à¦¿à¦•', cnt.ok) + chip('bad', 'c-bad', 'âœ— à¦­à§à¦²', cnt.bad) + chip('blank', 'c-blank', 'âš
 à¦‰à¦¤à§à¦¤à¦° à¦¦à¦¾à¦“à¦¨à¦¿', cnt.blank) + (cnt.w ? chip('w', '', 'âœ à¦²à¦¿à¦–à¦¿à¦¤', cnt.w) : '') + '</div>' +\n'<div class=\"row\"><button class=\"btn ghost\" id=\"back\">â† ' + (ex.practice ? (PRAC_FROM === 'practice' ? 'à¦ªà§à¦°à§à¦¯à¦¾à¦•à¦Ÿà¦¿à¦¸ à¦ªà§‡à¦œà§‡ à¦«à¦¿à¦°à§‡ à¦¯à¦¾à¦“' : PRAC_FROM === 'qbank' ? 'à¦ªà§à¦°à¦¶à§à¦¨ à¦¬à§à¦¯à¦¾à¦‚à¦•à§‡ à¦«à¦¿à¦°à§‡ à¦¯à¦¾à¦“' : PRAC_FROM === 'book' ? 'à¦¬à¦‡à¦¯à¦¼à§‡à¦° à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼à§‡ à¦«à¦¿à¦°à§‡ à¦¯à¦¾à¦“' : 'Back to PDF') : 'Back to exams') + '</button>' + (ex.practice ? '<button class=\"btn\" id=\"again\">ðŸ” à¦†à¦¬à¦¾à¦° à¦ªà§à¦°à§à¦¯à¦¾à¦•à¦Ÿà¦¿à¦¸</button>' + (ex.retry ? '<button class=\"btn warm\" id=\"wagain\">ðŸŽ¯ à¦¶à§à¦§à§ à¦­à§à¦²à¦—à§à¦²à§‹ à¦†à¦¬à¦¾à¦°</button>' : '') : '') + '<button class=\"btn ghost\" id=\"prt\">ðŸ–¨ï¸ Print / PDF</button>' + (r.pending ? '' : '<a class=\"btn ghost\" target=\"_blank\" rel=\"noopener\" href=\"https://wa.me/?text=' + encodeURIComponent('à¦†à¦®à¦¿ \"' + ex.title + '\" à¦ªà¦°à§€à¦•à§à¦·à¦¾à¦¯à¦¼ ' + num(r.score) + '/' + num(r.total) + ' (' + r.percent + '%) à¦ªà§‡à¦¯à¦¼à§‡à¦›à¦¿! ' + (SITE.name ? '— ' + SITE.name + ' Online Exam' : '')) + '\">ðŸ“¤ Share</a>') + '</div></div></div>' +\n(ex.practice ? '' : '<div id=\"merit\"></div>') + '<div class=\"sec\"><h2>à¦‰à¦¤à§à¦¤à¦° à¦“ à¦¬à§à¦¯à¦¾à¦–à§à¦¯à¦¾</h2></div><div id=\"revList\">' +\nrv.map((q, i) => { const s = state(q);\nconst head = s === 'ok' ? '<span class=\"tag open\">âœ“ à¦¸à¦
à¦¿à¦• Â· Correct</span>' : s === 'bad' ? '<span class=\"tag closed\">âœ— à¦­à§à¦² Â· Wrong' + (r.neg > 0 ? ' Â· ' + negTxt(r.neg) : '') + '</span>' : s === 'blank' ? '<span class=\"tag warn\">âš
 à¦‰à¦¤à§à¦¤à¦° à¦¦à¦¾à¦“à¦¨à¦¿ Â· Not answered</span>' : '<span class=\"tag\">' + (q.got != null ? 'Marks ' + num(q.got) + ' / ' + num(qMarks(q)) : 'à¦¶à¦¿à¦•à§à¦·à¦• à¦®à¦¾à¦°à§à¦• à¦¦à§‡à¦¬à§‡à¦¨ (out of ' + num(qMarks(q)) + ')') + '</span>';\nconst exp = q.exp ? '<div class=\"exp\"><b>ðŸ’¡ ' + (isW(q) ? 'à¦¨à¦®à§à¦¨à¦¾ à¦‰à¦¤à§à¦¤à¦° / à¦¬à§à¦¯à¦¾à¦–à§à¦¯à¦¾' : 'à¦¬à§à¦¯à¦¾à¦–à§à¦¯à¦¾ Â· Explanation') + '</b>' + esc(q.exp) + '</div>'\n: (!isW(q) && (s === 'bad' || s === 'blank') && autoOn) ? '<div class=\"exp wait\" data-ae=\"' + i + '\"><b>ðŸ’¡ à¦¬à§à¦¯à¦¾à¦–à§à¦¯à¦¾ Â· Explanation</b><span class=\"mute\">ðŸ¤– AI à¦¬à§à¦¯à¦¾à¦–à§à¦¯à¦¾ à¦²à¦¿à¦–à¦›à§‡â€¦</span></div>' : '';\nreturn '<div class=\"q ' + s + '\" data-s=\"' + s + '\"><div class=\"num\">à¦ªà§à¦°à¦¶à§à¦¨ ' + (i + 1) + ' Â· ' + num(qMarks(q)) + (qMarks(q) === 1 ? ' mark ' : ' marks ') + head + '</div><div class=\"txt\">' + esc(q.q) + '</div>' +\n(isW(q) ? '<div class=\"ansbox\">' + (String(q.chosen || '').trim() ? esc(q.chosen) : '<span class=\"mute\">à¦•à¦¿à¦›à§ à¦²à§‡à¦–à§‹à¦¨à¦¿ Â· No answer written</span>') + '</div>'\n: q.opts.map((o, j) => { const c = j === q.correct ? (s === 'blank' ? 'want' : 'right') : j === q.chosen ? 'wrong' : '';\nconst lb = j === q.correct ? '<span class=\"lbl\" style=\"color:var(--ok)\">âœ“ à¦¸à¦
à¦¿à¦• à¦‰à¦¤à§à¦¤à¦°</span>' : j === q.chosen ? '<span class=\"lbl\" style=\"color:var(--bad)\">à¦¤à§‹à¦®à¦¾à¦° à¦‰à¦¤à§à¦¤à¦°</span>' : '';\nreturn '<button class=\"opt ' + c + '\" disabled><span class=\"bub\">' + LETTERS[j] + '</span><span>' + esc(o) + '</span>' + lb + '</button>'; }).join('') +\n(s === 'blank' ? '<div class=\"miss\">à¦¤à§à¦®à¦¿ à¦à¦‡ à¦ªà§à¦°à¦¶à§à¦¨à§‡à¦° à¦‰à¦¤à§à¦¤à¦° à¦¦à¦¾à¦“à¦¨à¦¿à¥¤ à¦¸à¦
à¦¿à¦• à¦‰à¦¤à§à¦¤à¦°: ' + LETTERS[q.correct] + '. ' + esc(q.opts[q.correct]) + '</div>' : '')) + exp + '<button class=\"btn sm ghost askai\" data-ask=\"' + i + '\">ðŸ¤– AI à¦¦à¦¿à¦¯à¦¼à§‡ à¦¬à¦¿à¦¸à§à¦¤à¦¾à¦°à¦¿à¦¤ à¦¬à§à¦à§‡ à¦¨à¦¾à¦“</button>' + '</div>'; }).join('') + '</div></div>';\ndocument.getElementById('back').onclick = ex.practice ? (PRAC_FROM === 'practice' ? practicePage : PRAC_FROM === 'qbank' ? qbankPage : PRAC_FROM === 'book' ? () => { stopTimer(); paintNav('practice'); bookPractice(BOOK_OPEN); } : pdfLibrary) : studentHome;\nif (!r.pending && r.percent >= 60) confetti();\nconst ag = document.getElementById('again'); if (ag) ag.onclick = () => ex.practice();\nconst wg = document.getElementById('wagain'); if (wg) wg.onclick = () => ex.retry();\ndocument.getElementById('prt').onclick = () => window.print();\nconst mid = r.examId || ex.id;\nconst waits = [...app.querySelectorAll('[data-ae]')];\nif (waits.length) api('autoExplain', mid, waits.map(w => +w.dataset.ae)).then(map => {\nwaits.forEach(w => { const t = map && map[w.dataset.ae]; if (t) { rv[+w.dataset.ae].exp = t; w.classList.remove('wait'); w.innerHTML = '<b>ðŸ’¡ à¦¬à§à¦¯à¦¾à¦–à§à¦¯à¦¾ Â· Explanation</b>' + esc(t); } else w.innerHTML = '<b>ðŸ’¡ à¦¬à§à¦¯à¦¾à¦–à§à¦¯à¦¾</b><span class=\"mute\">à¦¨à¦¿à¦šà§‡à¦° ðŸ¤– AI à¦¬à¦¾à¦Ÿà¦¨ à¦šà¦¾à¦ªà¦²à§‡ à¦¬à¦¿à¦¸à§à¦¤à¦¾à¦°à¦¿à¦¤ à¦¬à§à¦¯à¦¾à¦–à§à¦¯à¦¾ à¦ªà¦¾à¦¬à§‡à¥¤</span>'; });\n}).catch(() => waits.forEach(w => { w.innerHTML = '<b>ðŸ’¡ à¦¬à§à¦¯à¦¾à¦–à§à¦¯à¦¾</b><span class=\"mute\">à¦¨à¦¿à¦šà§‡à¦° ðŸ¤– AI à¦¬à¦¾à¦Ÿà¦¨ à¦šà¦¾à¦ªà¦²à§‡ à¦¬à¦¿à¦¸à§à¦¤à¦¾à¦°à¦¿à¦¤ à¦¬à§à¦¯à¦¾à¦–à§à¦¯à¦¾ à¦ªà¦¾à¦¬à§‡à¥¤</span>'; }));\nif (!ex.practice && mid) api('getMerit', mid, getMe().roll || '').then(m => {\nconst el = document.getElementById('merit'); const list = (m && m.top) || []; if (!el || (!list.length && !m.rank)) return;\nconst pos = m.rank ? '<div class=\"card posc\"><div class=\"posn\">#' + m.rank + '</div><div><b>à¦¤à§‹à¦®à¦¾à¦° à¦…à¦¬à¦¸à§à¦¥à¦¾à¦¨: ' + m.rank + ' / ' + m.of + '</b><div class=\"small mute\">' + (m.rank === 1 ? 'ðŸ¥‡ à¦¤à§à¦®à¦¿ à¦ªà§à¦°à¦¥à¦®! à¦…à¦¸à¦¾à¦§à¦¾à¦°à¦£!' : m.rank <= 3 ? 'ðŸ… à¦¸à§‡à¦°à¦¾ à¦¤à¦¿à¦¨à§‡ à¦†à¦›à§‹à¥¤ à¦…à¦­à¦¿à¦¨à¦¨à§à¦¦à¦¨!' : m.rank <= Math.ceil(m.of / 2) ? 'ðŸ‘ à¦…à¦°à§à¦§à§‡à¦•à§‡à¦° à¦‰à¦ªà¦°à§‡ à¦†à¦›à§‹à¥¤ à¦†à¦°à§‡à¦•à¦Ÿà§ à¦šà§‡à¦·à§à¦Ÿà¦¾à¦¯à¦¼ à¦†à¦°à§‹ à¦‰à¦ªà¦°à§‡ à¦¯à¦¾à¦¬à§‡!' : 'ðŸ’ª à¦ªà¦°à§‡à¦° à¦ªà¦°à§€à¦•à§à¦·à¦¾à¦¯à¦¼ à¦‰à¦ªà¦°à§‡ à¦“à¦
à¦¾à¦° à¦šà§‡à¦·à§à¦Ÿà¦¾ à¦•à¦°à§‹, à¦¤à§à¦®à¦¿ à¦ªà¦¾à¦°à¦¬à§‡!') + '</div><div class=\"small mute\">à¦à¦–à¦¨ à¦ªà¦°à§à¦¯à¦¨à§à¦¤ à¦¯à¦¾à¦°à¦¾ à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦¦à¦¿à¦¯à¦¼à§‡à¦›à§‡ à¦¤à¦¾à¦¦à§‡à¦° à¦®à¦§à§à¦¯à§‡à¥¤ à¦ªà¦°à§‡ à¦†à¦°à§‹ à¦•à§‡à¦‰ à¦¦à¦¿à¦²à§‡ à¦¬à¦¦à¦²à¦¾à¦¤à§‡ à¦ªà¦¾à¦°à§‡à¥¤</div></div></div>' : '';\nel.innerHTML = pos + (list.length ? '<div class=\"sec\"><h2>ðŸ† à¦®à§‡à¦§à¦¾ à¦¤à¦¾à¦²à¦¿à¦•à¦¾ (Top ' + list.length + ')</h2></div><div class=\"card\"><table><tbody>' + list.map((r, i) => '<tr' + (r.me ? ' class=\"mine\"' : '') + '><td style=\"width:44px\"><span class=\"rank' + (i < 3 ? ' g' + (i + 1) : '') + '\">' + (i + 1) + '</span></td><td><b>' + esc(r.name) + '</b>' + (r.me ? ' <span class=\"tag open\">à¦¤à§à¦®à¦¿</span>' : '') + '</td><td class=\"n\">' + num(r.score) + ' / ' + num(r.total) + '</td><td class=\"n\"><b>' + r.percent + '%</b></td></tr>').join('') + '</tbody></table></div>' : '');\n}).catch(() => {});\napp.querySelectorAll('[data-ask]').forEach(b => b.onclick = () => {\nconst q = rv[+b.dataset.ask];\nconst t = isW(q) ? 'à¦à¦‡ à¦ªà§à¦°à¦¶à§à¦¨à§‡à¦° à¦‰à¦¤à§à¦¤à¦° à¦¬à§à¦à¦¿à¦¯à¦¼à§‡ à¦¦à¦¾à¦“:\\n' + q.q : 'à¦à¦‡ MCQ à¦Ÿà¦¾ à¦¬à§à¦à¦¿à¦¯à¦¼à§‡ à¦¦à¦¾à¦“, à¦•à§‡à¦¨ à¦¸à¦
à¦¿à¦• à¦‰à¦¤à§à¦¤à¦°à¦Ÿà¦¾ à¦¸à¦
à¦¿à¦•:\\n' + q.q + '\\n' + q.opts.map((o, j) => LETTERS[j] + '. ' + o).join('\\n') + '\\nà¦¸à¦
à¦¿à¦• à¦‰à¦¤à§à¦¤à¦°: ' + LETTERS[q.correct] + '. ' + q.opts[q.correct] + (q.chosen >= 0 && q.chosen !== q.correct ? '\\nà¦†à¦®à¦¿ à¦¦à¦¿à¦¯à¦¼à§‡à¦›à¦¿à¦²à¦¾à¦®: ' + LETTERS[q.chosen] + '. ' + q.opts[q.chosen] + '\\nà¦†à¦®à¦¾à¦° à¦‰à¦¤à§à¦¤à¦° à¦•à§‡à¦¨ à¦­à§à¦² à¦¸à§‡à¦Ÿà¦¾à¦“ à¦¬à§à¦à¦¿à¦¯à¦¼à§‡ à¦¦à¦¾à¦“à¥¤' : '') + '\\nà¦¬à¦¿à¦¸à§à¦¤à¦¾à¦°à¦¿à¦¤, à¦§à¦¾à¦ªà§‡ à¦§à¦¾à¦ªà§‡ à¦¬à§à¦à¦¿à¦¯à¦¼à§‡ à¦¦à¦¾à¦“à¥¤';\nlet box = b.nextElementSibling;\nif (box && box.classList.contains('aibox') && !box.dataset.err) { const hide = !box.hidden; box.hidden = hide; b.textContent = hide ? 'ðŸ¤– AI à¦¬à§à¦¯à¦¾à¦–à§à¦¯à¦¾ à¦†à¦¬à¦¾à¦° à¦¦à§‡à¦–à¦¾à¦“' : 'ðŸ”¼ AI à¦¬à§à¦¯à¦¾à¦–à§à¦¯à¦¾ à¦²à§à¦•à¦¾à¦“'; return; }\nif (box && box.classList.contains('aibox')) box.remove();\nbox = document.createElement('div'); box.className = 'exp aibox'; b.after(box);\nb.textContent = 'ðŸ”¼ AI à¦¬à§à¦¯à¦¾à¦–à§à¦¯à¦¾ à¦²à§à¦•à¦¾à¦“'; b.disabled = true;\nbox.innerHTML = '<div class=\"typing\"><i></i><i></i><i></i><span class=\"small mute\" style=\"margin-left:6px\">AI à¦²à¦¿à¦–à¦›à§‡â€¦</span></div>';\nconst me = getMe();\napi('askAI', t, [], me.roll || '', me.token || '').then(a => {\nbox.innerHTML = '<b>ðŸ¤– AI à¦¬à§à¦¯à¦¾à¦–à§à¦¯à¦¾</b><div class=\"aitext\">' + mdLite(a) + '</div>';\n}).catch(e => {\nbox.dataset.err = '1'; box.innerHTML = '<span class=\"mute\">' + esc(e.message || 'AI à¦à¦–à¦¨ à¦‰à¦¤à§à¦¤à¦° à¦¦à¦¿à¦¤à§‡ à¦ªà¦¾à¦°à¦›à§‡ à¦¨à¦¾, à¦à¦•à¦Ÿà§ à¦ªà¦°à§‡ à¦†à¦¬à¦¾à¦° à¦šà§‡à¦·à§à¦Ÿà¦¾ à¦•à¦°à§‹à¥¤') + '</span>';\nb.textContent = 'ðŸ¤– à¦†à¦¬à¦¾à¦° à¦šà§‡à¦·à§à¦Ÿà¦¾ à¦•à¦°à§‹';\n}).finally(() => { b.disabled = false; });\n});\napp.querySelectorAll('[data-f]').forEach(b => b.onclick = () => {\napp.querySelectorAll('[data-f]').forEach(x => x.classList.toggle('on', x === b));\napp.querySelectorAll('#revList .q').forEach(q => q.classList.toggle('hide', b.dataset.f !== 'all' && q.dataset.s !== b.dataset.f));\n});\nwindow.scrollTo(0, 0);\n}\n\n/* ================= TEACHER ================= */\nlet PW = ss.get('pw') || '';\nlet T = { data: null, tab: 'overview', examSel: '' };\n\nasync function teacherHome() {\nstopTimer(); slimHero();\nif (PW) { try { await api('teacherLogin', PW); return loadDash(); } catch (e) { PW = ''; ss.del('pw'); } }\nloading();\nlet has = false;\ntry { has = await api('hasPassword'); } catch (e) { app.innerHTML = '<div class=\"notice err\">' + esc(e.message) + '</div>'; return; }\nhero(has ? 'Teacher panel' : 'Set up your teacher panel', has ? 'Log in to create exams, mark answers and see every student\\'s result.' : 'Choose a password. Only you will use it to open this panel.', false);\napp.innerHTML = '<div class=\"lift\" style=\"max-width:440px\"><form class=\"card\" id=\"lf\"><label for=\"pw\">' + (has ? 'Password' : 'New password (at least 4 characters)') + '</label><input type=\"password\" id=\"pw\" autocomplete=\"' + (has ? 'current-password' : 'new-password') + '\" required>' +\n'<div id=\"lerr\" class=\"notice err hide\" style=\"margin-top:12px\"></div><button class=\"btn\" style=\"width:100%;margin-top:16px\">' + (has ? 'Log in' : 'Save password and continue') + '</button></form></div>';\ndocument.getElementById('lf').onsubmit = async ev => {\nev.preventDefault(); const pw = document.getElementById('pw').value, btn = ev.target.querySelector('button'); btn.disabled = true;\ntry { if (!has) { await api('setPassword', pw); if (!SITE.name) T.tab = 'settings'; } await api('teacherLogin', pw); PW = pw; ss.set('pw', pw); loadDash(); }\ncatch (e) { const er = document.getElementById('lerr'); er.textContent = e.message; er.classList.remove('hide'); btn.disabled = false; }\n};\n}\n\nasync function loadDash(keep) {\ndocument.getElementById('logout').classList.remove('hide');\nif (!keep) loading('Loading your examsâ€¦');\ntry { T.data = await api('teacherData', PW); } catch (e) { app.innerHTML = '<div class=\"notice err\">' + esc(e.message) + '</div>'; return; }\nrenderDash();\n}\n\nfunction examStats(x) {\nconst rs = T.data.results.filter(r => r.examId === x.id);\nconst done = rs.filter(r => r.checked);\nconst avg = done.length ? done.reduce((s, r) => s + r.percent, 0) / done.length : 0;\nreturn { rs, avg, pending: rs.length - done.length };\n}\n\nfunction renderDash() {\nconst d = T.data;\nconst att = d.results.length, openN = d.exams.filter(x => x.open).length, pend = d.results.filter(r => !r.checked).length;\nhero('Teacher panel', d.exams.length + (d.exams.length === 1 ? ' exam Â· ' : ' exams Â· ') + openN + ' open now Â· ' + att + (att === 1 ? ' submission' : ' submissions') + (pend ? ' Â· ' + pend + ' waiting for your marks' : ''), false);\nconst tabs = [['overview', 'ðŸ
 Dashboard'], ['exams', 'ðŸ“‹ My exams'], ['new', 'ï¼‹ New exam'], ['results', 'ðŸ“Š Results & marks'], ['courses', 'ðŸŽ“ Courses'], ['pdfs', 'ðŸ“š PDF'], ['qbank', 'ðŸ—‚ à¦ªà§à¦°à¦¶à§à¦¨ à¦¬à§à¦¯à¦¾à¦‚à¦•'], ['books', 'ðŸ“– à¦—à¦¾à¦‡à¦¡ à¦¬à¦‡'], ['gram', 'ðŸ“— Grammar à¦¬à¦‡'], ['students', 'ðŸ‘¥ Students'], ['ai', 'ðŸ¤– AI'], ['control', 'âš™ï¸ Control'], ['settings', 'ðŸ‘¤ My profile']];\nconst instBar = appIsStandalone() ? '' : '<div class=\"row\" style=\"justify-content:flex-end;margin:0 0 8px\"><button class=\"btn sm\" id=\"tInstall\" type=\"button\">ðŸ“² à¦…à§à¦¯à¦¾à¦ª à¦‡à¦¨à¦¸à§à¦Ÿà¦² à¦•à¦°à§‹</button></div>';\napp.innerHTML = '<div class=\"lift\">' + instBar + '<div class=\"tabs\">' + tabs.map(([k, l]) => '<button class=\"tab' + (T.tab === k ? ' on' : '') + '\" data-tab=\"' + k + '\">' + l + '</button>').join('') + '</div><div id=\"pane\"></div></div>';\nconst tiBtn = document.getElementById('tInstall'); if (tiBtn) tiBtn.onclick = installApp;\napp.querySelectorAll('[data-tab]').forEach(b => b.onclick = () => { T.tab = b.dataset.tab; if (T.tab === 'new') { T.editing = null; renderDash(); } else if (T.tab === 'settings' || T.tab === 'ai' || T.tab === 'control' || T.tab === 'overview' || T.tab === 'qbank' || T.tab === 'books' || T.tab === 'gram') renderDash(); else loadDash(true); });\nif (T.tab === 'overview') paneOverview(); else if (T.tab === 'courses') paneCourses(); else if (T.tab === 'exams') paneExams(); else if (T.tab === 'new') paneEditor(); else if (T.tab === 'settings') paneSettings(); else if (T.tab === 'students') paneStudents(); else if (T.tab === 'ai') paneAI(); else if (T.tab === 'pdfs') paneTPdfs(); else if (T.tab === 'control') paneControl(); else if (T.tab === 'qbank') paneQBank(); else if (T.tab === 'books') paneBooks(); else if (T.tab === 'gram') paneGram(); else paneResults();\n}\n\nfunction studentLink() { return (REMOTE ? '' : T.data.appUrl) || location.href.split('?')[0].split('#')[0]; }\n\nfunction paneExams() {\nconst d = T.data, pane = document.getElementById('pane');\nlet link = '<div class=\"card\" style=\"margin-bottom:20px\"><label>Student exam link: send this to your students</label><div class=\"linkbox\"><input type=\"text\" readonly value=\"' + esc(studentLink()) + '\" id=\"slink\"><button class=\"btn\" id=\"cp\">Copy link</button>' + (d.sheetUrl ? '<a class=\"btn ghost\" href=\"' + esc(d.sheetUrl) + '\" target=\"_blank\" rel=\"noopener\">Open Google Sheet</a>' : '') + '</div>' + (d.appUrl ? '<p class=\"small mute\" style=\"margin:10px 0 0\">Your own teacher link (keep it private, bookmark it): <b style=\"overflow-wrap:anywhere\">' + esc(d.appUrl + '?page=teacher') + '</b></p>' : '') + '</div>';\nconst nts = SITE.notices || [];\nconst nb = '<div class=\"card\" style=\"margin-bottom:20px\"><h3 style=\"margin-bottom:8px\">ðŸ“¢ à¦¨à§‹à¦Ÿà¦¿à¦¶ à¦¬à§‹à¦°à§à¦¡ (à¦¹à§‹à¦® à¦ªà§‡à¦œà§‡ à¦¦à§‡à¦–à¦¾à¦¬à§‡)</h3>' + nts.map((n, i) => '<div class=\"nitem row\" style=\"justify-content:space-between\"><div style=\"flex:1\"><span class=\"small mute\">' + esc(fmtTime(n.time)) + '</span><div>' + esc(n.text) + '</div></div><button class=\"btn sm danger\" data-ndel=\"' + i + '\">Delete</button></div>').join('') +\n'<form class=\"linkbox\" id=\"ntF\" style=\"margin-top:10px\"><input type=\"text\" id=\"ntT\" placeholder=\"e.g. à¦¶à§à¦•à§à¦°à¦¬à¦¾à¦° à¦°à¦¾à¦¤ à§®à¦Ÿà¦¾à¦¯à¦¼ Chemistry à¦®à¦¡à§‡à¦² à¦Ÿà§‡à¦¸à§à¦Ÿ à¦¹à¦¬à§‡\"><button class=\"btn\">à¦¨à§‹à¦Ÿà¦¿à¦¶ à¦¦à¦¾à¦“</button></form></div>';\nconst saveN = async list => { try { SITE.notices = await api('saveNotices', PW, list); toast('à¦¨à§‹à¦Ÿà¦¿à¦¶ à¦†à¦ªà¦¡à§‡à¦Ÿ à¦¹à¦¯à¦¼à§‡à¦›à§‡'); paneExams(); } catch (er) { toast(er.message); } };\nsetTimeout(() => {\nconst f = document.getElementById('ntF'); if (!f) return;\nf.onsubmit = e => { e.preventDefault(); const t = document.getElementById('ntT').value.trim(); if (t) saveN([{ text: t, time: Date.now() }].concat(nts)); };\ndocument.querySelectorAll('[data-ndel]').forEach(b => b.onclick = ev => { ev.stopPropagation(); saveN(nts.filter((_, k) => k !== +b.dataset.ndel)); });\n});\nlink += nb;\nif (!d.exams.length) { pane.innerHTML = link + '<div class=\"card empty\"><h3>No exams yet</h3><p>Create your first exam and add questions.</p><button class=\"btn\" id=\"mk\">+ New exam</button></div>'; }\nelse pane.innerHTML = link + '<div class=\"grid\">' + d.exams.slice().sort((a, b) => b.created - a.created).map(x => { const s = examStats(x);\nreturn '<div class=\"card exam-card\"><div class=\"row\" style=\"justify-content:space-between\"><span class=\"row\" style=\"gap:6px\"><span class=\"tag sect-' + secKey(x.section) + '\">' + esc(secLabel(x.section)) + '</span><span class=\"tag sub-' + subKey(x.subj) + '\">' + esc(subLabel(x.subj)) + '</span>' + (x.subject ? '<span class=\"tag\">' + esc(x.subject) + '</span>' : '') + '</span><span class=\"tag ' + (x.open ? 'open' : 'closed') + '\">' + (x.open ? 'Open' : 'Closed') + '</span></div><h3>' + esc(x.title) + '</h3>' +\n'<div class=\"meta\"><span>' + x.questions.length + ' questions</span><span>' + num(totalMarks(x)) + ' marks</span><span>' + (x.minutes ? x.minutes + ' min' : 'No limit') + '</span>' + (x.neg > 0 ? '<span style=\"color:var(--bad)\">' + negTxt(x.neg) + ' per wrong</span>' : '') + '<span>' + s.rs.length + ' submitted</span>' + (s.rs.length - s.pending ? '<span>Avg ' + Math.round(s.avg) + '%</span>' : '') + '</div>' +\n(s.pending ? '<span class=\"tag warn\">' + s.pending + ' to mark</span>' : '') +\n'<div class=\"row\"><button class=\"btn sm\" data-res=\"' + esc(x.id) + '\">Results</button><button class=\"btn sm ghost\" data-tog=\"' + esc(x.id) + '\">' + (x.open ? 'Close exam' : 'Open exam') + '</button><button class=\"btn sm ghost\" data-ed=\"' + esc(x.id) + '\">Edit</button><button class=\"btn sm ghost\" data-dup=\"' + esc(x.id) + '\">Duplicate</button><button class=\"btn sm danger\" data-del=\"' + esc(x.id) + '\">Delete</button></div></div>'; }).join('') + '</div>';\ndocument.getElementById('cp').onclick = () => copyText(document.getElementById('slink').value);\nconst mk = document.getElementById('mk'); if (mk) mk.onclick = () => { T.tab = 'new'; T.editing = null; renderDash(); };\npane.onclick = async e => {\nconst b = e.target.closest('button'); if (!b) return;\nif (b.dataset.res) { T.tab = 'results'; T.examSel = b.dataset.res; loadDash(true); }\nelse if (b.dataset.dup) { const c = JSON.parse(JSON.stringify(d.exams.find(x => x.id === b.dataset.dup))); c.id = ''; c.title += ' (copy)'; c.open = false; T.tab = 'new'; T.editing = c; renderDash(); }\nelse if (b.dataset.ed) { T.tab = 'new'; T.editing = d.exams.find(x => x.id === b.dataset.ed); renderDash(); }\nelse if (b.dataset.tog) { const x = d.exams.find(e => e.id === b.dataset.tog); b.disabled = true; try { await api('setExamOpen', PW, x.id, !x.open); toast(x.open ? 'Exam closed' : 'Exam is open for students'); await loadDash(true); } catch (er) { toast(er.message); b.disabled = false; } }\nelse if (b.dataset.del) { const x = d.exams.find(e => e.id === b.dataset.del);\nconst m = modal('<h3>Delete “' + esc(x.title) + '”?</h3><p class=\"mute\">The exam is removed. Results already submitted stay in your Google Sheet.</p><div class=\"row\"><button class=\"btn warm\" id=\"yes\">Delete</button><button class=\"btn ghost\" id=\"no\">Cancel</button></div>');\nm.querySelector('#no').onclick = closeModal;\nm.querySelector('#yes').onclick = async () => { closeModal(); try { await api('deleteExam', PW, x.id); toast('Deleted'); await loadDash(true); } catch (er) { toast(er.message); } };\n}\n};\n}\n\n/* Reads pasted questions: numbered or blank-line separated, A/à¦• labels, \"*\" or \"Ans:/à¦‰à¦¤à§à¦¤à¦°:\" answers, or Excel rows. */\nfunction parseBulk(text) {\nconst BN = 'à§¦à§§à§¨à§©à§ªà§«à§¬à§­à§®à§¯', BL = 'à¦•à¦–à¦—à¦˜à¦™à¦š';\nconst toAscii = t => t.replace(/[à§¦-à§¯]/g, d => BN.indexOf(d));\nconst letterIdx = t => { t = String(t || '').trim().replace(/^[\\(\\[]/, '').replace(/[\\)\\]\\.:à¥¤,]+$/, '').trim(); if (!t) return -1;\nconst c = t.charAt(0); if (t.length <= 2 || /^[A-Fa-fà¦•à¦–à¦—à¦˜à¦™à¦š1-6à§§-à§¬][\\s\\)\\.:à¥¤]/.test(t + ' ')) { let i = 'abcdef'.indexOf(c.toLowerCase()); if (i < 0) i = BL.indexOf(c); if (i < 0 && /[1-6à§§-à§¬]/.test(c)) i = Number(toAscii(c)) - 1; if (i >= 0) return i; } return -1; };\nconst OPT = /^\\s*[\\(\\[]?\\s*([A-Fa-f]|[à¦•à¦–à¦—à¦˜à¦™à¦š])\\s*[\\)\\]\\.:à¥¤]\\s*/;\nconst ANS = /^\\s*(ans(wer)?|correct|à¦‰à¦¤à§à¦¤à¦°|à¦‰à¦ƒ|à¦‰:|à¦¸à¦
à¦¿à¦•\\s*à¦‰à¦¤à§à¦¤à¦°)\\s*[:ï¼š\\-=à¥¤]?\\s*(.*)$/i;\nconst EXP = /^\\s*(exp(lanation)?|à¦¬à§à¦¯à¦¾à¦–à§à¦¯à¦¾|à¦¬à§à¦¯à¦¾à¦–à§à¦¯à¦¾à¦ƒ)\\s*[:ï¼š\\-=à¥¤]\\s*(.*)$/i;\nconst NUM = /^\\s*(q(uestion)?\\s*)?[0-9à§¦-à§¯]+\\s*[\\.\\)à¥¤:\\-](?![0-9à§¦-à§¯])\\s*/i;\nconst out = [], noAns = [];\nconst lines = String(text || '').replace(/\\r/g, '').split('\\n');\nif (lines.filter(l => l.includes('\\t')).length >= Math.max(1, lines.filter(l => l.trim()).length / 2)) {\nlines.forEach(l => {\nconst c = l.split('\\t').map(x => x.trim()); while (c.length && !c[c.length - 1]) c.pop();\nif (c.length < 3 || /^(question|à¦ªà§à¦°à¦¶à§à¦¨|q)$/i.test(c[0])) return;\nlet q = c[0].replace(NUM, ''), opts = c.slice(1), ans = -1;\nif (opts.length >= 3) { const last = opts[opts.length - 1], li = letterIdx(last), ti = opts.slice(0, -1).findIndex(o => o.toLowerCase() === last.toLowerCase()); if (li >= 0 && li < opts.length - 1) { ans = li; opts.pop(); } else if (ti >= 0) { ans = ti; opts.pop(); } }\nopts = opts.slice(0, 6).map(o => o.replace(OPT, ''));\nif (q && opts.length >= 2) { if (ans < 0) noAns.push(out.length + 1); out.push({ q, type: 'mcq', marks: 1, opts, correct: Math.max(0, ans) }); }\n});\nreturn { qs: out, noAns };\n}\nconst groups = []; let cur = [];\nconst flush = () => { if (cur.length) groups.push(cur); cur = []; };\nlines.forEach(raw => {\nconst l = raw.trim();\nif (!l) { if (cur.length >= 3) flush(); return; }\nif (NUM.test(l) && !OPT.test(l) && cur.length >= 3) flush();\ncur.push(l);\n});\nflush();\ngroups.forEach(g => {\nlet qParts = [], opts = [], ans = -1, ansText = '', exp = '';\ng.forEach(l => {\nconst em = l.match(EXP);\nif (em && opts.length) { exp = em[3].trim(); return; }\nif (exp && !ANS.test(l)) { exp += '\\n' + l; return; }\nconst am = l.match(ANS);\nif (am && (opts.length || qParts.length)) { ansText = am[3].trim(); return; }\nconst multi = l.split(/\\s+(?=[\\(\\[]?(?:[A-Fa-f]|[à¦•à¦–à¦—à¦˜à¦™à¦š])\\s*[\\)\\]\\.à¥¤]\\s)/);\nconst items = multi.length > 1 && multi.every(x => OPT.test(x)) ? multi : [l];\nitems.forEach(it => {\nconst labeled = OPT.test(it);\nif (!labeled && !opts.length && (qParts.length === 0 || g.some(x => OPT.test(x)))) { qParts.push(it); return; }\nlet o = it.replace(OPT, '').trim();\nif (/^\\*|\\*$/.test(o) || /\\(\\s*correct\\s*\\)|âœ“|âœ”$/i.test(o)) { ans = opts.length; o = o.replace(/^\\*\\s*|\\s*\\*$/g, '').replace(/\\s*\\(\\s*correct\\s*\\)$|\\s*[âœ“âœ”]$/i, ''); }\nopts.push(o);\n});\n});\nif (ansText) { const li = letterIdx(ansText); if (li >= 0 && li < opts.length) ans = li; else { const t = ansText.replace(OPT, '').toLowerCase(); const ti = opts.findIndex(o => o.toLowerCase() === t); if (ti >= 0) ans = ti; } }\nconst q = qParts.join(' ').replace(NUM, '').trim();\nopts = opts.slice(0, 6);\nif (q && opts.length >= 2) { if (ans < 0 || ans >= opts.length) { noAns.push(out.length + 1); ans = 0; } out.push({ q, type: 'mcq', marks: 1, opts, correct: ans, exp }); }\n});\nreturn { qs: out, noAns };\n}\n\n/* ---------- ðŸ—‚ Question Bank bulk helpers: auto chapter-wise split + unlimited (chunked) + Word/.docx ---------- */\n// is this line a chapter heading like \"à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼ à§«\", \"Chapter 3\", \"Unit 2 — Nouns\"? â†’ chapter number, else ''\nfunction qbHeadingCh(line) {\nconst t = String(line || '').trim().replace(/[à§¦-à§¯]/g, d => 'à§¦à§§à§¨à§©à§ªà§«à§¬à§­à§®à§¯'.indexOf(d));\nif (!t || t.length > 60 || /[?ï¼Ÿ]/.test(t)) return '';\nif (/^\\s*[\\(\\[]?\\s*([A-Fa-f]|[à¦•à¦–à¦—à¦˜à¦™à¦š])\\s*[\\)\\]\\.:à¥¤]/.test(t)) return ''; // an option line\nconst m = t.match(/^\\s*(?:chapter|chap|ch|unit|lesson|à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼|à¦…à¦ƒ|à¦ªà¦¾à¦
)\\s*[-:.#]?\\s*(\\d{1,2})\\b/i);\nreturn m ? String(Number(m[1])) : '';\n}\n// split pasted text into {text, ch} segments by chapter-heading lines, so each block's questions get that chapter\nfunction qbSplitByChapter(text) {\nconst lines = String(text || '').replace(/\\r/g, '').split('\\n');\nconst segs = []; let cur = { ch: '', lines: [] };\nlines.forEach(l => { const ch = qbHeadingCh(l); if (ch) { if (cur.lines.length) segs.push(cur); cur = { ch: ch, lines: [] }; } else cur.lines.push(l); });\nif (cur.lines.length) segs.push(cur);\nreturn segs.map(s => ({ ch: s.ch, text: s.lines.join('\\n') })).filter(s => s.text.trim());\n}\n// parse a whole paste into questions, each tagged with its own chapter (heading â†’ or detected from the question text)\nfunction qbParseTagged(text) {\nconst segs = qbSplitByChapter(text); let qs = [], noAns = 0;\n(segs.length ? segs : [{ ch: '', text: String(text || '') }]).forEach(s => {\nconst pr = parseBulk(s.text); noAns += (pr.noAns || []).length;\npr.qs.filter(x => x.type !== 'written').forEach(q => { q.ch = s.ch || qbHeadingCh(q.q) || ''; qs.push(q); });\n});\nreturn { qs, noAns };\n}\n// read a Word (.docx) or plain-text file â†’ text (no library: unzip the one xml part + strip tags)\nasync function docxText(file) {\nconst nm = (file.name || '').toLowerCase();\nif (nm.endsWith('.txt') || nm.endsWith('.csv') || file.type === 'text/plain') return await file.text();\nif (!nm.endsWith('.docx')) throw new Error('à¦¶à§à¦§à§ Word (.docx) à¦¬à¦¾ à¦Ÿà§‡à¦•à§à¦¸à¦Ÿ (.txt) à¦«à¦¾à¦‡à¦² à¦¦à§‡à¦“à¦¯à¦¼à¦¾ à¦¯à¦¾à¦¬à§‡à¥¤');\nconst buf = new Uint8Array(await file.arrayBuffer()), dv = new DataView(buf.buffer);\n// find End Of Central Directory\nlet eo = -1; for (let i = buf.length - 22; i >= 0 && i > buf.length - 65558; i--) { if (dv.getUint32(i, true) === 0x06054b50) { eo = i; break; } }\nif (eo < 0) throw new Error('Word à¦«à¦¾à¦‡à¦²à¦Ÿà¦¾ à¦ªà¦¡à¦¼à¦¾ à¦—à§‡à¦² à¦¨à¦¾à¥¤ à¦ªà§à¦°à¦¶à§à¦¨à¦—à§à¦²à§‹ copy à¦•à¦°à§‡ paste à¦•à¦°à§à¦¨à¥¤');\nlet cnt = dv.getUint16(eo + 10, true), off = dv.getUint32(eo + 16, true), found = null;\nfor (let i = 0; i < cnt && off + 46 <= buf.length; i++) {\nif (dv.getUint32(off, true) !== 0x02014b50) break;\nconst method = dv.getUint16(off + 10, true), csize = dv.getUint32(off + 20, true), nlen = dv.getUint16(off + 28, true), elen = dv.getUint16(off + 30, true), clen = dv.getUint16(off + 32, true), lho = dv.getUint32(off + 42, true);\nconst name = new TextDecoder().decode(buf.subarray(off + 46, off + 46 + nlen));\nif (name === 'word/document.xml') { found = { method, csize, lho }; break; }\noff += 46 + nlen + elen + clen;\n}\nif (!found) throw new Error('Word à¦«à¦¾à¦‡à¦²à§‡ à¦•à§‹à¦¨à§‹ à¦²à§‡à¦–à¦¾ à¦ªà¦¾à¦“à¦¯à¦¼à¦¾ à¦—à§‡à¦² à¦¨à¦¾à¥¤');\nconst lnlen = dv.getUint16(found.lho + 26, true), lelen = dv.getUint16(found.lho + 28, true), ds = found.lho + 30 + lnlen + lelen;\nconst comp = buf.subarray(ds, ds + found.csize);\nlet xml;\nif (found.method === 0) xml = new TextDecoder().decode(comp);\nelse { if (typeof DecompressionStream === 'undefined') throw new Error('à¦à¦‡ à¦«à§‹à¦¨à§‡ Word à¦«à¦¾à¦‡à¦² à¦–à§‹à¦²à¦¾ à¦¯à¦¾à¦šà§à¦›à§‡ à¦¨à¦¾à¥¤ à¦²à§‡à¦–à¦¾ copy à¦•à¦°à§‡ paste à¦•à¦°à§à¦¨à¥¤');\nconst ab = await new Response(new Blob([comp]).stream().pipeThrough(new DecompressionStream('deflate-raw'))).arrayBuffer(); xml = new TextDecoder().decode(new Uint8Array(ab)); }\n// xml â†’ text: paragraphs as lines, tabs kept, tags stripped, entities decoded\nlet txt = xml.replace(/<w:tab[^>]*\\/?>/g, '\\t').replace(/<\\/w:p>/g, '\\n').replace(/<w:br[^>]*\\/?>/g, '\\n').replace(/<[^>]+>/g, '');\nconst d = document.createElement('textarea'); d.innerHTML = txt; txt = d.value;\nreturn txt.replace(/\\n{3,}/g, '\\n\\n');\n}\n// a qbAdd result may be a number (old) or {added, skipped} (with dedupe)\nconst qbAddedN = r => (r && typeof r === 'object') ? (r.added || 0) : (Number(r) || 0);\nconst qbSkipN = r => (r && typeof r === 'object') ? (r.skipped || 0) : 0;\n// add many questions without a limit: split into batches so the server never times out; onP(done,total)\nasync function qbAddChunked(qs, m, onP) {\nlet added = 0, skipped = 0; const B = 200;\nfor (let i = 0; i < qs.length; i += B) { const part = qs.slice(i, i + B); const r = await api('qbAdd', PW, m, part); added += qbAddedN(r); skipped += qbSkipN(r); if (onP) onP(Math.min(i + B, qs.length), qs.length); }\nreturn { added, skipped };\n}\n\nconst blankQ = type => ({ q: '', type: type || 'mcq', marks: type === 'written' ? 5 : 1, opts: type === 'written' ? [] : ['', '', '', ''], correct: type === 'written' ? null : 0, exp: '' });\n\nfunction paneEditor() {\nconst pane = document.getElementById('pane');\nconst ed = T.editing ? JSON.parse(JSON.stringify(T.editing)) : { id: '', title: '', subject: '', section: T.newSec || 'ssc', subj: 'physics', minutes: 20, open: true, showResult: true, lock: true, questions: [] };\ned.questions.forEach(q => { q.type = q.type || 'mcq'; q.marks = qMarks(q); if (!q.opts) q.opts = []; });\nif (!ed.questions.length) ed.questions.push(blankQ());\npane.innerHTML = '<div class=\"card\" style=\"margin-bottom:18px\"><h2 style=\"margin-bottom:16px\">' + (ed.id ? 'Edit exam' : T.editing ? 'New exam (copy)' : 'Create a new exam') + '</h2>' +\n'<div class=\"f2\"><div><label for=\"eT\">Exam title</label><input type=\"text\" id=\"eT\" placeholder=\"e.g. HSC Chemistry model test 1\" value=\"' + esc(ed.title) + '\"></div>' +\n'<div><label for=\"eSec\">Section</label><select id=\"eSec\">' + SECTIONS.map(([k, ic, l]) => '<option value=\"' + k + '\"' + (secKey(ed.section) === k ? ' selected' : '') + '>' + ic + ' ' + l + '</option>').join('') + '</select></div>' +\n'<div><label for=\"eSub\">à¦¬à¦¿à¦·à¦¯à¦¼ Â· Subject</label><select id=\"eSub\">' + subOptions(ed.section, ed.subj) + '</select></div>' +\n'<div><label for=\"eCt\">à¦ªà¦°à§€à¦•à§à¦·à¦¾à¦° à¦§à¦°à¦¨</label><select id=\"eCt\"><option value=\"ch\"' + (ed.chapter !== '0' ? ' selected' : '') + '>ðŸ“– à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼à¦­à¦¿à¦¤à§à¦¤à¦¿à¦• (Chapter wise)</option><option value=\"sub\"' + (ed.chapter === '0' ? ' selected' : '') + '>ðŸ“š à¦ªà§à¦°à§‹ à¦¬à¦¿à¦·à¦¯à¦¼ (Subject wise)</option></select></div>' +\n'<div id=\"eChW\"' + (ed.chapter === '0' ? ' class=\"hide\"' : '') + '><label for=\"eCh\">à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼ à¦¨à¦‚</label><select id=\"eCh\"><option value=\"\">— à¦¬à¦¾à¦›à¦¾à¦‡ à¦•à¦°à§à¦¨ —</option>' + Array.from({ length: 30 }, (_, i) => '<option value=\"' + (i + 1) + '\"' + (String(ed.chapter) === String(i + 1) || (!ed.chapter && chapOf(ed.subject + ' ' + ed.title) && chapOf(ed.subject + ' ' + ed.title).n === i + 1) ? ' selected' : '') + '>à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼ ' + bnNum(i + 1) + '</option>').join('') + '</select></div>' +\n'<div><label for=\"eS\">à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼à§‡à¦° à¦¨à¦¾à¦® / à¦Ÿà¦ªà¦¿à¦• (à¦à¦šà§à¦›à¦¿à¦•)</label><input type=\"text\" id=\"eS\" placeholder=\"e.g. Mole concept / à¦ªà§à¦°à§‹ à¦¸à¦¿à¦²à§‡à¦¬à¦¾à¦¸ à¦®à¦¡à§‡à¦² à¦Ÿà§‡à¦¸à§à¦Ÿ\" value=\"' + esc(ed.subject) + '\"></div>' +\n'<div><label for=\"eM\">Time limit (minutes, 0 = no limit)</label><input type=\"number\" id=\"eM\" min=\"0\" value=\"' + Number(ed.minutes || 0) + '\"></div></div>' +\n'<div class=\"row\" style=\"margin-top:10px;gap:24px\"><label class=\"switch\"><input type=\"checkbox\" id=\"eO\"' + (ed.open ? ' checked' : '') + '> Open for students now</label><label class=\"switch\"><input type=\"checkbox\" id=\"eR\"' + (ed.showResult ? ' checked' : '') + '> Show marks and answers to students after submit</label><label class=\"switch\"><input type=\"checkbox\" id=\"eX\"' + (ed.shuffle ? ' checked' : '') + '> Shuffle questions and options for each student</label><label class=\"switch\"><input type=\"checkbox\" id=\"eL\"' + (ed.lock !== false ? ' checked' : '') + '> ðŸ”’ à¦à¦•à¦¬à¦¾à¦° à¦Ÿà¦¿à¦• à¦¦à¦¿à¦²à§‡ à¦‰à¦¤à§à¦¤à¦° à¦¬à¦¦à¦²à¦¾à¦¨à§‹ à¦¯à¦¾à¦¬à§‡ à¦¨à¦¾</label></div>' +\n'<div class=\"row\" style=\"margin-top:6px;gap:16px\"><label class=\"switch\"><input type=\"checkbox\" id=\"eNon\"' + (ed.neg > 0 ? ' checked' : '') + '> âš
 à¦¨à§‡à¦—à§‡à¦Ÿà¦¿à¦­ à¦®à¦¾à¦°à§à¦•à¦¿à¦‚ (Negative marking)</label><span id=\"eNbox\" class=\"row' + (ed.neg > 0 ? '' : ' hide') + '\" style=\"gap:8px\"><label for=\"eN\" style=\"margin:0\">à¦ªà§à¦°à¦¤à¦¿ à¦­à§à¦² à¦‰à¦¤à§à¦¤à¦°à§‡ à¦•à¦¾à¦Ÿà¦¾ à¦¯à¦¾à¦¬à§‡</label><select id=\"eN\" style=\"width:auto\">' + ['0.25', '0.5', '1'].concat(ed.neg > 0 && ![0.25, 0.5, 1].includes(Number(ed.neg)) ? [String(ed.neg)] : []).map(v => '<option value=\"' + v + '\"' + (Number(v) === Number(ed.neg || 0.25) ? ' selected' : '') + '>' + v + ' à¦®à¦¾à¦°à§à¦•</option>').join('') + '</select><span class=\"small mute\">à¦‰à¦¤à§à¦¤à¦° à¦¨à¦¾ à¦¦à¦¿à¦²à§‡ à¦•à¦¾à¦Ÿà¦¾ à¦¯à¦¾à¦¬à§‡ à¦¨à¦¾</span></span></div></div>' +\n'<details class=\"card\" style=\"margin-bottom:18px\"><summary style=\"cursor:pointer;font-weight:700;font-size:18px\">ðŸ¤– AI à¦¦à¦¿à¦¯à¦¼à§‡ à¦ªà§à¦°à¦¶à§à¦¨ à¦¬à¦¾à¦¨à¦¾à¦“ (à¦Ÿà¦ªà¦¿à¦• à¦²à¦¿à¦–à¦²à§‡à¦‡ à¦¹à¦¬à§‡)</summary><p class=\"small mute\" style=\"margin:8px 0\">à¦Ÿà¦ªà¦¿à¦•/à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼ à¦²à¦¿à¦–à§à¦¨, AI à¦‰à¦¤à§à¦¤à¦° à¦†à¦° à¦¬à§à¦¯à¦¾à¦–à§à¦¯à¦¾ à¦¸à¦¹ MCQ à¦¬à¦¾à¦¨à¦¿à¦¯à¦¼à§‡ à¦¨à¦¿à¦šà§‡à¦° à¦¤à¦¾à¦²à¦¿à¦•à¦¾à¦¯à¦¼ à¦¬à¦¸à¦¿à¦¯à¦¼à§‡ à¦¦à§‡à¦¬à§‡à¥¤ à¦¦à§‡à¦–à§‡ à¦¨à¦¿à¦¯à¦¼à§‡ à¦¦à¦°à¦•à¦¾à¦° à¦¹à¦²à§‡ à¦
à¦¿à¦• à¦•à¦°à§‡ Save à¦•à¦°à§à¦¨à¥¤</p>' +\n'<div class=\"f2\"><div style=\"grid-column:1/-1\"><label for=\"aiT\">à¦Ÿà¦ªà¦¿à¦• / à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼</label><input type=\"text\" id=\"aiT\" placeholder=\"à¦–à¦¾à¦²à¦¿ à¦°à¦¾à¦–à¦²à§‡ à¦‰à¦ªà¦°à§‡à¦° à¦¬à¦¿à¦·à¦¯à¦¼ + à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼ / à¦ªà§à¦°à§‹ à¦¬à¦¿à¦·à¦¯à¦¼ à¦¥à§‡à¦•à§‡ à¦¨à¦¿à¦œà§‡ à¦¬à¦¾à¦¨à¦¾à¦¬à§‡\"></div><div><label for=\"aiN\">à¦•à¦¯à¦¼à¦Ÿà¦¾ à¦ªà§à¦°à¦¶à§à¦¨</label><select id=\"aiN\"><option>5</option><option selected>10</option><option>15</option><option>20</option><option>30</option></select></div><div><label for=\"aiLg\">à¦­à¦¾à¦·à¦¾</label><select id=\"aiLg\"><option value=\"bn\">à¦¬à¦¾à¦‚à¦²à¦¾</option><option value=\"en\">English</option></select></div><div><label for=\"aiLv\">à¦•à¦
à¦¿à¦¨à§à¦¯</label><select id=\"aiLv\"><option value=\"\">à¦®à¦¿à¦¶à§à¦°</option><option value=\"easy\">à¦¸à¦¹à¦œ</option><option value=\"medium\">à¦®à¦¾à¦à¦¾à¦°à¦¿</option><option value=\"hard\">à¦•à¦
à¦¿à¦¨</option></select></div></div>' +\n'<div class=\"row\" style=\"margin-top:12px\"><button class=\"btn warm\" id=\"aiGo\">ðŸ¤– à¦ªà§à¦°à¦¶à§à¦¨ à¦¬à¦¾à¦¨à¦¾à¦“</button><span class=\"small mute\" id=\"aiInfo\"></span></div></details>' +\n'<details class=\"card\" style=\"margin-bottom:18px\"' + (ed.id ? '' : ' open') + '><summary style=\"cursor:pointer;font-weight:700;font-size:18px\">Add many MCQ at once (50, 100 or more)</summary>' +\n'<p class=\"small mute\" style=\"margin:8px 0\">Paste all your questions below. Each question, then its options, then the answer. Any of these ways works:</p>' +\n'<div class=\"f2 small\" style=\"margin-bottom:10px\"><div class=\"ansbox\">à§§. à¦ªà¦¾à¦¨à¦¿à¦° à¦¸à¦‚à¦•à§‡à¦¤ à¦•à§‹à¦¨à¦Ÿà¦¿?\\nà¦•. H2O\\nà¦–. CO2\\nà¦—. NaCl\\nà¦˜. O2\\nà¦‰à¦¤à§à¦¤à¦°: à¦•</div><div class=\"ansbox\">2. Powerhouse of the cell?\\nA) Ribosome\\nB) Mitochondria\\nC) Golgi body\\nD) Nucleus\\nAns: B\\nà¦¬à§à¦¯à¦¾à¦–à§à¦¯à¦¾: ATP à¦¤à§ˆà¦°à¦¿ à¦¹à¦¯à¦¼ à¦®à¦¾à¦‡à¦Ÿà§‹à¦•à¦¨à§à¦¡à§à¦°à¦¿à¦¯à¦¼à¦¾à¦¯à¦¼</div><div class=\"ansbox\">pH 7 à¦à¦° à¦•à¦® à¦¹à¦²à§‡?\\nà¦…à¦®à§à¦²à§€à¦¯à¦¼*\\nà¦•à§à¦·à¦¾à¦°à§€à¦¯à¦¼\\nà¦¨à¦¿à¦°à¦ªà§‡à¦•à§à¦·\\nà¦²à¦¬à¦£à¦¾à¦•à§à¦¤\\n<span class=\"mute\">(* = correct)</span></div></div>' +\n'<p class=\"small mute\" style=\"margin:0 0 10px\">à¦¬à§à¦¯à¦¾à¦–à§à¦¯à¦¾ à¦¦à¦¿à¦¤à§‡ à¦šà¦¾à¦‡à¦²à§‡ à¦‰à¦¤à§à¦¤à¦°à§‡à¦° à¦ªà¦°à§‡à¦° à¦²à¦¾à¦‡à¦¨à§‡ à¦²à¦¿à¦–à§à¦¨ <b>à¦¬à§à¦¯à¦¾à¦–à§à¦¯à¦¾:</b> à¦…à¦¥à¦¬à¦¾ <b>Explanation:</b> (optional). From Excel or Google Sheets: copy the rows (Question | A | B | C | D | Answer) and paste here.</p>' +\n'<textarea id=\"bulk\" rows=\"10\" placeholder=\"Paste your questions here\"></textarea>' +\n'<div class=\"row\" style=\"margin-top:10px;justify-content:space-between\"><div id=\"bulkInfo\" class=\"small mute\">Nothing pasted yet.</div><div class=\"row\"><label class=\"btn ghost sm\" style=\"margin:0\">Open .txt / .csv file<input type=\"file\" id=\"bulkFile\" accept=\".txt,.csv,.tsv,text/plain\" hidden></label><button class=\"btn\" id=\"addBulk\" disabled>Add questions</button></div></div></details>' +\n'<div id=\"qlist\"></div><div class=\"row\" style=\"justify-content:space-between;margin-top:6px\"><div class=\"row\"><button class=\"btn ghost\" id=\"addQ\">+ MCQ question</button><button class=\"btn ghost\" id=\"addW\">+ Written question</button><button class=\"btn danger\" id=\"clearAll\">Remove all</button></div><div class=\"row\"><span class=\"mute small\" id=\"tot\"></span><button class=\"btn ghost\" id=\"cancel\">Cancel</button><button class=\"btn warm\" id=\"saveE\">Save exam</button></div></div><div id=\"eerr\" class=\"notice err hide\" style=\"margin-top:14px\"></div>';\n\ndocument.getElementById('eCt').onchange = e => document.getElementById('eChW').classList.toggle('hide', e.target.value === 'sub');\nconst chapVal = () => document.getElementById('eCt').value === 'sub' ? '0' : document.getElementById('eCh').value;\nconst scopeTopic = () => { const sb = subLabel(document.getElementById('eSub').value), sec = secLabel(document.getElementById('eSec').value), c = chapVal(), nm = document.getElementById('eS').value.trim();\nreturn c === '0' ? sec + ' ' + sb + ' - à¦ªà§à¦°à§‹ à¦¬à¦¿à¦·à¦¯à¦¼ (à¦¸à¦¬ à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼)' + (nm ? ', ' + nm : '') : sec + ' ' + sb + (c ? ' - à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼ ' + c : '') + (nm ? ': ' + nm : ''); };\ndocument.getElementById('eSec').onchange = e => { const v = document.getElementById('eSub').value; document.getElementById('eSub').innerHTML = subOptions(e.target.value, secSubs(e.target.value).includes(v) ? v : secSubs(e.target.value)[0]); };\ndocument.getElementById('eNon').onchange = e => document.getElementById('eNbox').classList.toggle('hide', !e.target.checked);\nconst ql = document.getElementById('qlist');\nfunction sync() {\nql.querySelectorAll('.qedit').forEach((box, i) => {\nconst q = ed.questions[i]; q.q = box.querySelector('.qtext').value;\nq.marks = Number(box.querySelector('.qmarks').value) || 1;\nq.exp = box.querySelector('.qexp').value;\nif (!isW(q)) { q.opts = [...box.querySelectorAll('.otext')].map(x => x.value); const r = box.querySelector('input[type=radio]:checked'); q.correct = r ? Number(r.value) : 0; }\n});\n}\nfunction drawQs() {\nql.innerHTML = ed.questions.map((q, i) => '<div class=\"qedit\"><div class=\"row\" style=\"justify-content:space-between;margin-bottom:8px\"><div class=\"row\"><b>Question ' + (i + 1) + '</b><span class=\"tag' + (isW(q) ? ' warn' : '') + '\">' + (isW(q) ? 'Written Â· you mark it' : 'MCQ Â· marked automatically') + '</span></div>' +\n'<div class=\"row\"><label class=\"small\" style=\"margin:0\">Marks</label><input type=\"number\" class=\"qmarks mk\" min=\"0.5\" step=\"0.5\" value=\"' + qMarks(q) + '\" aria-label=\"Marks for question ' + (i + 1) + '\"><button class=\"btn sm ghost\" data-up=\"' + i + '\"' + (i ? '' : ' disabled') + ' aria-label=\"Move up\">â†‘</button><button class=\"btn sm danger\" data-rm=\"' + i + '\">Remove</button></div></div>' +\n'<textarea class=\"qtext\" rows=\"2\" placeholder=\"Type the question\">' + esc(q.q) + '</textarea>' +\n(isW(q) ? '<div class=\"small mute\" style=\"margin-top:8px\">Students write their answer in a box. You give the marks later from “Results & marks”.</div>' :\n'<div class=\"small mute\" style=\"margin-top:8px\">Options: tick the correct answer</div>' +\nq.opts.map((o, j) => '<div class=\"oprow\"><input type=\"radio\" name=\"c' + i + '\" value=\"' + j + '\"' + (q.correct === j ? ' checked' : '') + ' aria-label=\"Option ' + LETTERS[j] + ' is correct\"><input type=\"text\" class=\"otext\" placeholder=\"Option ' + LETTERS[j] + '\" value=\"' + esc(o) + '\"></div>').join('') +\n'<div class=\"row\" style=\"margin-top:8px\">' + (q.opts.length < 6 ? '<button class=\"btn sm ghost\" data-ao=\"' + i + '\">+ Option</button>' : '') + (q.opts.length > 2 ? '<button class=\"btn sm ghost\" data-ro=\"' + i + '\">âˆ’ Option</button>' : '') + '</div>') +\n'<textarea class=\"qexp\" rows=\"2\" placeholder=\"ðŸ’¡ ' + (isW(q) ? 'à¦¨à¦®à§à¦¨à¦¾ à¦‰à¦¤à§à¦¤à¦° / à¦¬à§à¦¯à¦¾à¦–à§à¦¯à¦¾ (optional): exam à¦¶à§‡à¦·à§‡ student à¦¦à§‡à¦–à¦¬à§‡' : 'à¦¬à§à¦¯à¦¾à¦–à§à¦¯à¦¾ (optional): exam à¦¶à§‡à¦·à§‡ student à¦¦à§‡à¦–à¦¬à§‡ à¦•à§‡à¦¨ à¦à¦Ÿà¦¾ à¦¸à¦
à¦¿à¦•') + '\" aria-label=\"Explanation for question ' + (i + 1) + '\">' + esc(q.exp || '') + '</textarea></div>').join('');\ndocument.getElementById('tot').textContent = 'Total ' + num(ed.questions.reduce((s, q) => s + qMarks(q), 0)) + ' marks';\n}\ndrawQs();\nql.oninput = e => { if (e.target.classList.contains('qmarks')) { sync(); document.getElementById('tot').textContent = 'Total ' + num(ed.questions.reduce((s, q) => s + qMarks(q), 0)) + ' marks'; } };\nql.onclick = e => {\nconst b = e.target.closest('button'); if (!b) return; sync();\nif (b.dataset.rm != null) { ed.questions.splice(+b.dataset.rm, 1); if (!ed.questions.length) ed.questions.push(blankQ()); }\nelse if (b.dataset.up != null) { const i = +b.dataset.up; [ed.questions[i - 1], ed.questions[i]] = [ed.questions[i], ed.questions[i - 1]]; }\nelse if (b.dataset.ao != null) ed.questions[+b.dataset.ao].opts.push('');\nelse if (b.dataset.ro != null) { const q = ed.questions[+b.dataset.ro]; q.opts.pop(); if (q.correct >= q.opts.length) q.correct = 0; }\ndrawQs();\n};\nconst addOne = type => { sync(); ed.questions.push(blankQ(type)); drawQs(); ql.lastElementChild.querySelector('.qtext').focus(); };\ndocument.getElementById('addQ').onclick = () => addOne('mcq');\ndocument.getElementById('addW').onclick = () => addOne('written');\nconst bulk = document.getElementById('bulk'), bulkInfo = document.getElementById('bulkInfo'), addBulk = document.getElementById('addBulk');\nlet parsed = { qs: [], noAns: [] }, bt = null;\nconst showParse = () => {\nparsed = parseBulk(bulk.value);\nconst n = parsed.qs.length;\naddBulk.disabled = !n; addBulk.textContent = n ? 'Add ' + n + ' question' + (n === 1 ? '' : 's') : 'Add questions';\nbulkInfo.innerHTML = !bulk.value.trim() ? 'Nothing pasted yet.' : !n ? '<span style=\"color:var(--bad)\">No question found. Check the format above.</span>' :\n'<b style=\"color:var(--ok)\">âœ“ ' + n + ' MCQ found</b>' + (parsed.noAns.length ? ' Â· <span style=\"color:var(--bad)\">' + parsed.noAns.length + ' without an answer (Q' + parsed.noAns.slice(0, 12).join(', Q') + (parsed.noAns.length > 12 ? 'â€¦' : '') + '). Option A is ticked for these; fix them after adding.</span>' : ' Â· all have an answer');\n};\nbulk.addEventListener('input', () => { clearTimeout(bt); bt = setTimeout(showParse, 250); });\ndocument.getElementById('bulkFile').onchange = e => { const f = e.target.files[0]; if (!f) return; const rd = new FileReader(); rd.onload = () => { bulk.value = String(rd.result || ''); showParse(); }; rd.readAsText(f); e.target.value = ''; };\naddBulk.onclick = () => {\nsync(); showParse();\nif (!parsed.qs.length) return;\nconst before = ed.questions.filter(q => q.q.trim() || q.opts.some(o => o.trim()));\ned.questions = before.concat(parsed.qs);\nbulk.value = ''; drawQs(); showParse();\ntoast(parsed.qs.length + ' questions added. Total now ' + ed.questions.length);\nconst first = ql.children[before.length]; if (first) first.scrollIntoView({ behavior: 'smooth', block: 'start' });\n};\ndocument.getElementById('aiGo').onclick = async ev => {\nconst c0 = chapVal(); let topic = document.getElementById('aiT').value.trim();\nif (!topic && (c0 || document.getElementById('eS').value.trim())) { topic = scopeTopic(); document.getElementById('aiT').value = topic; }\nif (!topic) { toast('à¦†à¦—à§‡ à¦Ÿà¦ªà¦¿à¦• à¦²à¦¿à¦–à§à¦¨, à¦…à¦¥à¦¬à¦¾ à¦‰à¦ªà¦°à§‡ à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼ / à¦ªà§à¦°à§‹ à¦¬à¦¿à¦·à¦¯à¦¼ à¦¬à¦¾à¦›à¦¾à¦‡ à¦•à¦°à§à¦¨'); document.getElementById('aiT').focus(); return; }\nif (!T.data.aiKey) { toast('à¦†à¦—à§‡ \"ðŸ¤– AI\" à¦Ÿà§à¦¯à¦¾à¦¬à§‡ Gemini key à¦¦à¦¿à¦¨'); return; }\nconst btn = ev.target; btn.disabled = true; const stop = ticker(btn, 'â³ AI à¦ªà§à¦°à¦¶à§à¦¨ à¦¬à¦¾à¦¨à¦¾à¦šà§à¦›à§‡â€¦');\ntry {\nconst qs = await api('aiMakeQuestions', PW, { topic, n: Number(document.getElementById('aiN').value), lang: document.getElementById('aiLg').value, level: document.getElementById('aiLv').value, section: secLabel(document.getElementById('eSec').value), scope: c0 === '0' ? 'subject' : c0 ? 'chapter' : '' });\nsync(); const before = ed.questions.filter(q => q.q.trim() || q.opts.some(o => o.trim()));\ned.questions = before.concat(qs); drawQs();\ndocument.getElementById('aiInfo').textContent = 'âœ“ ' + qs.length + ' à¦Ÿà¦¾ à¦ªà§à¦°à¦¶à§à¦¨ à¦¯à§‹à¦— à¦¹à¦¯à¦¼à§‡à¦›à§‡, à¦®à§‹à¦Ÿ ' + ed.questions.length;\nif (!document.getElementById('eS').value.trim()) document.getElementById('eS').value = topic.slice(0, 120);\nconst first = ql.children[before.length]; if (first) first.scrollIntoView({ behavior: 'smooth', block: 'start' });\n} catch (e) { toast(e.message); }\nstop(); btn.disabled = false; btn.textContent = 'ðŸ¤– à¦ªà§à¦°à¦¶à§à¦¨ à¦¬à¦¾à¦¨à¦¾à¦“';\n};\ndocument.getElementById('clearAll').onclick = () => {\nconst m = modal('<h3>Remove all ' + ed.questions.length + ' questions?</h3><p class=\"mute\">Nothing is saved until you press Save exam.</p><div class=\"row\"><button class=\"btn warm\" id=\"yes\">Remove all</button><button class=\"btn ghost\" id=\"no\">Cancel</button></div>');\nm.querySelector('#no').onclick = closeModal;\nm.querySelector('#yes').onclick = () => { closeModal(); ed.questions = [blankQ()]; drawQs(); };\n};\ndocument.getElementById('cancel').onclick = () => { T.tab = 'exams'; renderDash(); };\ndocument.getElementById('saveE').onclick = async ev => {\nsync();\nconst er = document.getElementById('eerr'); er.classList.add('hide');\nconst qs = ed.questions.map(q => ({ q: q.q.trim(), type: q.type, marks: qMarks(q), opts: isW(q) ? [] : q.opts.map(o => o.trim()), correct: isW(q) ? null : q.correct, exp: String(q.exp || '').trim() }));\nconst bad = qs.findIndex(q => !q.q || q.opts.some(o => !o));\nconst title = document.getElementById('eT').value.trim();\nconst fail = m => { er.textContent = m; er.classList.remove('hide'); };\nif (!title) return fail('Please give the exam a title.');\nif (bad >= 0) return fail('Question ' + (bad + 1) + ' has an empty question or option.');\nev.target.disabled = true;\ntry {\nconst sid = await api('saveExam', PW, { id: ed.id, title, subject: document.getElementById('eS').value.trim(), minutes: Number(document.getElementById('eM').value) || 0, neg: document.getElementById('eNon').checked ? Number(document.getElementById('eN').value) || 0 : 0, open: document.getElementById('eO').checked, showResult: document.getElementById('eR').checked, shuffle: document.getElementById('eX').checked, lock: document.getElementById('eL').checked, section: document.getElementById('eSec').value, subj: document.getElementById('eSub').value, chapter: chapVal(), questions: qs });\ntoast('Exam saved'); T.tab = 'exams'; T.editing = null; await loadDash(true);\nconst need = ed.questions.map((q, k) => (!isW(q) && !String(q.exp || '').trim()) ? k : -1).filter(k => k >= 0);\nif (need.length && T.data.aiKey && T.data.aiOn && F().autoExp !== false && typeof sid === 'string') {\ntoast('ðŸ¤– AI à¦¬à§à¦¯à¦¾à¦•à¦—à§à¦°à¦¾à¦‰à¦¨à§à¦¡à§‡ ' + need.length + ' à¦Ÿà¦¾ à¦ªà§à¦°à¦¶à§à¦¨à§‡à¦° à¦¬à§à¦¯à¦¾à¦–à§à¦¯à¦¾ à¦²à¦¿à¦–à¦›à§‡â€¦');\n(async () => { for (let c = 0; c < need.length; c += 25) { try { await api('autoExplain', sid, need.slice(c, c + 25)); } catch (e) { break; } } toast('âœ“ à¦¬à§à¦¯à¦¾à¦–à§à¦¯à¦¾ à¦¤à§ˆà¦°à¦¿ à¦¹à¦¯à¦¼à§‡à¦›à§‡'); })();\n}\n} catch (e) { fail(e.message); ev.target.disabled = false; }\n};\n}\n\nfunction noteBox(x, r) {\nconst p = r.checked ? r.percent : (r.total ? Math.round(r.score * 1000 / r.total) / 10 : 0), sm = scoreMsg(p);\nconst temps = [sm[0] + ' ' + sm[1], 'à¦¤à§‹à¦®à¦¾à¦° à¦®à¦¾à¦°à§à¦• ' + num(r.score) + '/' + num(r.total) + ' (' + p + '%)à¥¤ ' + sm[1], 'à¦­à§à¦² à¦ªà§à¦°à¦¶à§à¦¨à¦—à§à¦²à§‹à¦° à¦¬à§à¦¯à¦¾à¦–à§à¦¯à¦¾ à¦¦à§‡à¦–à§‡ à¦†à¦¬à¦¾à¦° à¦ªà§à¦°à§à¦¯à¦¾à¦•à¦Ÿà¦¿à¦¸ à¦•à¦°à§‹à¥¤', 'à¦†à¦®à¦¾à¦° à¦¸à¦¾à¦¥à§‡ à¦¦à§‡à¦–à¦¾ à¦•à¦°à§‹à¥¤'];\nconst m = modal('<h3>ðŸ’¬ ' + esc(r.name) + ' (Roll ' + esc(r.roll) + ') à¦•à§‡ à¦®à§‡à¦¸à§‡à¦œ</h3><p class=\"mute small\">' + esc(x.title) + ' Â· ' + num(r.score) + ' / ' + num(r.total) + ' (' + p + '%). Student \"à¦†à¦®à¦¾à¦° à¦°à§‡à¦œà¦¾à¦²à§à¦Ÿ\" à¦ à¦®à§‡à¦¸à§‡à¦œà¦Ÿà¦¾ à¦¦à§‡à¦–à¦¬à§‡à¥¤</p>' +\n'<div class=\"row\" style=\"gap:6px;margin:6px 0 10px\">' + temps.map((t, i) => '<button class=\"tip\" data-t=\"' + i + '\">' + esc(t.length > 40 ? t.slice(0, 40) + 'â€¦' : t) + '</button>').join('') + '</div>' +\n'<textarea id=\"nt\" rows=\"4\" placeholder=\"à¦®à§‡à¦¸à§‡à¦œ à¦²à¦¿à¦–à§à¦¨\">' + esc(r.note || '') + '</textarea><div class=\"row\" style=\"margin-top:12px\"><button class=\"btn warm\" id=\"yes\">à¦ªà¦¾à¦
à¦¾à¦“</button>' + (r.note ? '<button class=\"btn danger\" id=\"del\">à¦®à§à¦›à§‡ à¦«à§‡à¦²à§‹</button>' : '') + '<button class=\"btn ghost\" id=\"no\">Cancel</button></div>');\nm.querySelectorAll('[data-t]').forEach(b => b.onclick = () => { m.querySelector('#nt').value = temps[+b.dataset.t]; });\nm.querySelector('#no').onclick = closeModal;\nconst save = async t => { try { await api('setNote', PW, r.id, t); closeModal(); toast(t ? 'à¦®à§‡à¦¸à§‡à¦œ à¦ªà¦¾à¦
à¦¾à¦¨à§‹ à¦¹à¦¯à¦¼à§‡à¦›à§‡ âœ“' : 'à¦®à§‡à¦¸à§‡à¦œ à¦®à§à¦›à§‡ à¦—à§‡à¦›à§‡'); await loadDash(true); } catch (e) { toast(e.message); } };\nm.querySelector('#yes').onclick = () => save(m.querySelector('#nt').value.trim());\nconst d = m.querySelector('#del'); if (d) d.onclick = () => save('');\n}\n\nfunction markSheet(x, r) {\nconst hasW = x.questions.some(isW);\nconst m = modal('<div class=\"row\" style=\"justify-content:space-between\"><div><h3>' + esc(r.name) + ' Â· Roll ' + esc(r.roll) + '</h3><div class=\"mute small\">' + esc(x.title) + ' Â· submitted ' + esc(fmtTime(r.time)) + (r.away ? ' Â· <span style=\"color:var(--bad)\">left the exam page ' + r.away + (r.away === 1 ? ' time' : ' times') + '</span>' : '') + ' Â· <b>' + num(r.score) + ' / ' + num(r.total) + '</b></div></div><button class=\"btn sm ghost\" id=\"no\">Close</button></div>' +\nx.questions.map((q, i) => {\nconst a = r.answers[i];\nif (isW(q)) return '<div class=\"qedit\" style=\"margin-top:14px\"><div class=\"num small mute\">Question ' + (i + 1) + ' Â· written Â· out of ' + num(qMarks(q)) + '</div><div style=\"font-weight:600;margin:4px 0\">' + esc(q.q) + '</div><div class=\"ansbox\">' + (a ? esc(a) : '<span class=\"mute\">No answer written</span>') + '</div>' +\n'<div class=\"row\" style=\"margin-top:10px\"><label for=\"mk' + i + '\" style=\"margin:0\">Marks</label><input type=\"number\" class=\"mk\" id=\"mk' + i + '\" data-mk=\"' + i + '\" min=\"0\" max=\"' + qMarks(q) + '\" step=\"0.5\" value=\"' + (r.manual && r.manual[i] != null ? r.manual[i] : '') + '\" placeholder=\"0\"><span class=\"mute small\">/ ' + num(qMarks(q)) + '</span></div></div>';\nconst ok = a === Number(q.correct);\nreturn '<div class=\"qedit\" style=\"margin-top:14px\"><div class=\"num small mute\">Question ' + (i + 1) + ' Â· MCQ Â· ' + (ok ? '<span style=\"color:var(--ok)\">correct, ' + num(qMarks(q)) + '</span>' : '<span style=\"color:var(--bad)\">' + (a < 0 ? 'skipped, 0' : 'wrong, ' + (x.neg > 0 ? negTxt(x.neg) : '0')) + '</span>') + '</div><div style=\"font-weight:600;margin:4px 0\">' + esc(q.q) + '</div>' +\n'<div class=\"small\">Answered: <b>' + (a >= 0 ? LETTERS[a] + '. ' + esc(q.opts[a]) : '—') + '</b>' + (ok ? '' : ' Â· Correct: <b>' + LETTERS[q.correct] + '. ' + esc(q.opts[q.correct]) + '</b>') + '</div></div>';\n}).join('') +\n(hasW ? '<div class=\"row\" style=\"margin-top:16px;justify-content:flex-end\"><span class=\"mute small\" id=\"mkTot\"></span><button class=\"btn warm\" id=\"saveMk\">Save marks</button></div>' : ''), true);\nm.querySelector('#no').onclick = closeModal;\nif (!hasW) return;\nconst totEl = m.querySelector('#mkTot');\nconst calc = () => { let s = r.auto; m.querySelectorAll('[data-mk]').forEach(inp => { s += Math.max(0, Math.min(Number(inp.max), Number(inp.value) || 0)); }); totEl.textContent = 'Total ' + num(s) + ' / ' + num(r.total); };\nm.addEventListener('input', calc); calc();\nm.querySelector('#saveMk').onclick = async ev => {\nconst man = {}; m.querySelectorAll('[data-mk]').forEach(inp => { man[inp.dataset.mk] = Number(inp.value) || 0; });\nev.target.disabled = true;\ntry { const res = await api('setMarks', PW, r.id, man); closeModal(); toast('Marks saved: ' + num(res.score) + ' / ' + num(r.total)); await loadDash(true); }\ncatch (e) { toast(e.message); ev.target.disabled = false; }\n};\n}\n\nfunction paneResults() {\nconst d = T.data, pane = document.getElementById('pane');\nif (!d.exams.length) { pane.innerHTML = '<div class=\"card empty\">No exams yet.</div>'; return; }\nif (!d.exams.some(x => x.id === T.examSel)) T.examSel = d.exams.slice().sort((a, b) => b.created - a.created)[0].id;\nconst x = d.exams.find(e => e.id === T.examSel), { rs, avg, pending } = examStats(x);\nconst sorted = rs.slice().sort((a, b) => b.score - a.score || a.time - b.time);\nconst checked = rs.filter(r => r.checked);\nconst top = checked.length ? Math.max(...checked.map(r => r.percent)) : 0, pass = checked.filter(r => r.percent >= 33).length;\nconst perQ = x.questions.map((q, i) => {\nif (isW(q)) { const c = rs.filter(r => r.checked && r.manual && r.manual[i] != null); return c.length ? Math.round(c.reduce((s, r) => s + Number(r.manual[i]), 0) * 100 / (c.length * qMarks(q))) : 0; }\nconst c = rs.filter(r => r.answers[i] === Number(q.correct)).length; return rs.length ? Math.round(c * 100 / rs.length) : 0;\n});\nlet rank = 0, prev = null;\npane.innerHTML = '<div class=\"card\" style=\"margin-bottom:18px\"><div class=\"row\" style=\"justify-content:space-between\"><div style=\"flex:1;min-width:220px\"><label for=\"pick\">Exam</label><select id=\"pick\">' +\nd.exams.map(e => '<option value=\"' + esc(e.id) + '\"' + (e.id === x.id ? ' selected' : '') + '>' + esc(e.title) + '</option>').join('') + '</select></div>' +\n'<div class=\"row\" style=\"align-self:flex-end\"><button class=\"btn ghost\" id=\"refresh\">Refresh</button><button class=\"btn ghost\" id=\"gdAll\"' + (rs.length ? '' : ' disabled') + '>ðŸ‘ª à¦…à¦­à¦¿à¦­à¦¾à¦¬à¦•à¦¦à§‡à¦° à¦ªà¦¾à¦
à¦¾à¦“</button><button class=\"btn\" id=\"csv\"' + (rs.length ? '' : ' disabled') + '>Copy results</button></div></div></div>' +\n'<div class=\"stats\"><div class=\"stat\"><b>' + rs.length + '</b><span>Students submitted</span></div>' + (pending ? '<div class=\"stat\"><b>' + pending + '</b><span>Waiting for your marks</span></div>' : '') + '<div class=\"stat\"><b>' + Math.round(avg) + '%</b><span>Class average</span></div><div class=\"stat\"><b>' + Math.round(top) + '%</b><span>Highest</span></div><div class=\"stat\"><b>' + pass + '</b><span>Passed (33% or more)</span></div></div>' +\n(rs.length ? '<div class=\"card\" style=\"margin-bottom:18px\"><h3 style=\"margin-bottom:10px\">Merit list</h3><div class=\"scroll\"><table class=\"stack\"><thead><tr><th>Rank</th><th>Name</th><th>Roll</th><th class=\"n\">Marks</th><th class=\"n\">%</th><th>Status</th><th></th></tr></thead><tbody>' +\nsorted.map((r, i) => { if (r.score !== prev) { rank = i + 1; prev = r.score; }\nreturn '<tr><td data-l=\"Rank\"><span class=\"rank' + (rank <= 3 ? ' g' + rank : '') + '\">' + rank + '</span></td><td data-l=\"Name\"><b>' + esc(r.name) + '</b><div class=\"small mute\">' + esc(fmtTime(r.time)) + '</div></td><td data-l=\"Roll\">' + esc(r.roll) + '</td><td class=\"n\" data-l=\"Marks\">' + num(r.score) + ' / ' + num(r.total) + '</td><td class=\"n\" data-l=\"%\"><b>' + r.percent + '%</b></td>' +\n'<td data-l=\"Status\">' + (r.checked ? '<span class=\"tag open\">Checked</span>' : '<span class=\"tag warn\">To mark</span>') + (r.away ? ' <span class=\"tag closed\" title=\"Left the exam page during the exam\">Left page ' + r.away + 'Ã—</span>' : '') + '</td><td data-l=\"\"><div class=\"row\" style=\"gap:6px;flex-wrap:nowrap\"><button class=\"btn sm' + (r.checked ? ' ghost' : ' warm') + '\" data-chk=\"' + i + '\">' + (r.checked ? 'View' : 'Give marks') + '</button><button class=\"btn sm ghost\" data-note=\"' + i + '\" title=\"Student à¦•à§‡ à¦®à§‡à¦¸à§‡à¦œ\">' + (r.note ? 'ðŸ’¬âœ“' : 'ðŸ’¬') + '</button><button class=\"btn sm ghost\" data-gd=\"' + i + '\" title=\"à¦…à¦­à¦¿à¦­à¦¾à¦¬à¦•à¦•à§‡ à¦®à¦¾à¦°à§à¦• à¦ªà¦¾à¦
à¦¾à¦¨\">ðŸ‘ª</button><button class=\"btn sm danger\" data-rr=\"' + i + '\" title=\"Remove so this student can retake\">Retake</button></div></td></tr>'; }).join('') +\n'</tbody></table></div></div>' +\n'<div class=\"card\"><h3>Which questions were hard?</h3><p class=\"small mute\" style=\"margin:4px 0 10px\">MCQ: share of students who answered correctly. Written: average marks given.</p>' +\nperQ.map((p, i) => '<div class=\"qrow\"><b>Q' + (i + 1) + '</b><div><div class=\"small\" style=\"white-space:nowrap;overflow:hidden;text-overflow:ellipsis\">' + esc(x.questions[i].q) + '</div><div class=\"meter\"><i style=\"width:' + p + '%;background:' + (p >= 70 ? 'var(--ok)' : p >= 40 ? 'var(--teal2)' : 'var(--bad)') + '\"></i></div></div><span class=\"n\" style=\"text-align:right;font-weight:700\">' + p + '%</span></div>').join('') + '</div>'\n: '<div class=\"card empty\">No student has submitted this exam yet.' + (x.open ? ' Share the student link from “My exams”.' : ' This exam is closed. Open it from “My exams” first.') + '</div>');\ndocument.getElementById('pick').onchange = e => { T.examSel = e.target.value; renderDash(); };\ndocument.getElementById('refresh').onclick = () => loadDash();\ndocument.getElementById('csv').onclick = () => copyText(['Rank,Name,Roll,Marks,Total,Percent,Status,Submitted'].concat(sorted.map((r, i) => [i + 1, r.name, r.roll, r.score, r.total, r.percent, r.checked ? 'Checked' : 'To mark', fmtTime(r.time)].map(v => '\"' + String(v).replace(/\"/g, '\"\"') + '\"').join(','))).join('\\n'));\npane.querySelectorAll('[data-chk]').forEach(b => b.onclick = () => markSheet(x, sorted[+b.dataset.chk]));\npane.querySelectorAll('[data-note]').forEach(b => b.onclick = () => noteBox(x, sorted[+b.dataset.note]));\npane.querySelectorAll('[data-gd]').forEach(b => b.onclick = () => guardSend(x, sorted[+b.dataset.gd], sorted));\ndocument.getElementById('gdAll').onclick = () => guardAll(x, sorted);\npane.querySelectorAll('[data-rr]').forEach(b => b.onclick = () => {\nconst r = sorted[+b.dataset.rr];\nconst m = modal('<h3>Let roll ' + esc(r.roll) + ' take this exam again?</h3><p class=\"mute\">This removes ' + esc(r.name) + '\\'s current result for this exam.</p><div class=\"row\"><button class=\"btn warm\" id=\"yes\">Remove result</button><button class=\"btn ghost\" id=\"no\">Cancel</button></div>');\nm.querySelector('#no').onclick = closeModal;\nm.querySelector('#yes').onclick = async () => { closeModal(); try { await api('deleteResult', PW, x.id, r.roll); toast('Removed'); await loadDash(true); } catch (er) { toast(er.message); } };\n});\n}\n\nfunction shrinkPhoto(file) {\nreturn new Promise((res, rej) => {\nconst rd = new FileReader();\nrd.onerror = () => rej(new Error('Could not read the picture.'));\nrd.onload = () => {\nconst img = new Image();\nimg.onerror = () => rej(new Error('This file is not a picture.'));\nimg.onload = () => {\nlet size = 360, q = 0.85, out = '';\nfor (let k = 0; k < 8; k++) {\nconst s = Math.min(img.width, img.height), cv = document.createElement('canvas');\ncv.width = cv.height = Math.min(size, s);\ncv.getContext('2d').drawImage(img, (img.width - s) / 2, (img.height - s) / 2, s, s, 0, 0, cv.width, cv.height);\nout = cv.toDataURL('image/jpeg', q);\nif (out.length < 40000) return res(out);\nq -= 0.1; if (q < 0.5) { q = 0.8; size = Math.round(size * 0.8); }\n}\nrej(new Error('The picture is too big. Try another photo.'));\n};\nimg.src = rd.result;\n};\nrd.readAsDataURL(file);\n});\n}\n\nfunction fastSiteCard() {\nreturn '<div class=\"card\" style=\"max-width:820px;margin-top:18px;border:1.5px solid var(--teal2)\"><h3>âš¡ à¦–à§à¦¬ à¦¦à§à¦°à§à¦¤ à¦“à¦¯à¦¼à§‡à¦¬à¦¸à¦¾à¦‡à¦Ÿ (GitHub / App à¦à¦° à¦œà¦¨à§à¦¯)</h3><p class=\"small mute\" style=\"margin:6px 0 10px\">Google Apps Script à¦à¦° à¦ªà§‡à¦œ à¦–à§à¦²à¦¤à§‡ à§©-à§« à¦¸à§‡à¦•à§‡à¦¨à§à¦¡ à¦²à¦¾à¦—à§‡à¥¤ à¦¨à¦¿à¦šà§‡à¦° à¦¬à¦¾à¦Ÿà¦¨ à¦à¦•à¦Ÿà¦¾ <b>index.html</b> à¦«à¦¾à¦‡à¦² à¦¬à¦¾à¦¨à¦¾à¦¬à§‡, à¦¯à§‡à¦Ÿà¦¾ à¦†à¦ªà¦¨à¦¾à¦° GitHub Pages à¦ à¦°à¦¾à¦–à¦²à§‡ à¦ªà§à¦°à§‹ à¦“à¦¯à¦¼à§‡à¦¬à¦¸à¦¾à¦‡à¦Ÿ à¦ªà§à¦°à¦¾à¦¯à¦¼ à¦¸à¦¾à¦¥à§‡ à¦¸à¦¾à¦¥à§‡ à¦–à§à¦²à¦¬à§‡à¥¤ à¦¦à§‡à¦–à¦¤à§‡ à¦à¦•à¦¦à¦® à¦à¦•à¦‡, à¦¸à¦¬ à¦«à¦¿à¦šà¦¾à¦° à¦à¦•à¦‡, à¦¡à¦¾à¦Ÿà¦¾à¦“ à¦à¦•à¦‡ Google Sheet à¦¥à§‡à¦•à§‡ à¦†à¦¸à¦¬à§‡à¥¤ à¦†à¦ªà¦¨à¦¾à¦° Apps Script à¦²à¦¿à¦‚à¦• à¦«à¦¾à¦‡à¦²à§‡ à¦¨à¦¿à¦œà§‡ à¦¥à§‡à¦•à§‡à¦‡ à¦¬à¦¸à¦¾à¦¨à§‹ à¦¥à¦¾à¦•à¦¬à§‡à¥¤</p>' +\n'<button class=\"btn warm\" id=\"fsGo\">âš¡ à¦¦à§à¦°à§à¦¤ à¦“à¦¯à¦¼à§‡à¦¬à¦¸à¦¾à¦‡à¦Ÿà§‡à¦° à¦«à¦¾à¦‡à¦² à¦¬à¦¾à¦¨à¦¾à¦“</button><div id=\"fsOut\" style=\"margin-top:10px\"></div></div>';\n}\nfunction wireFastSite() {\nconst b = document.getElementById('fsGo'); if (!b) return;\nb.onclick = async () => {\nb.disabled = true; const stop = ticker(b, 'â³ à¦«à¦¾à¦‡à¦² à¦¬à¦¾à¦¨à¦¾à¦¨à§‹ à¦¹à¦šà§à¦›à§‡â€¦'), out = document.getElementById('fsOut');\ntry {\nconst r = await api('fastSiteFile', PW);\nstop(); b.disabled = false; b.textContent = 'âš¡ à¦†à¦¬à¦¾à¦° à¦¬à¦¾à¦¨à¦¾à¦“';\nout.innerHTML = '<p class=\"notice ok\">âœ“ à¦«à¦¾à¦‡à¦² à¦¤à§ˆà¦°à¦¿ à¦¹à¦¯à¦¼à§‡à¦›à§‡à¥¤ <a href=\"' + esc(r.url) + '\" target=\"_blank\" rel=\"noopener\"><b>ðŸ“¥ index.html à¦¡à¦¾à¦‰à¦¨à¦²à§‹à¦¡ à¦•à¦°à§à¦¨ (Google Drive)</b></a></p>' +\n'<ol class=\"small\" style=\"line-height:1.9;margin:8px 0 0;padding-left:20px\"><li>à¦‰à¦ªà¦°à§‡à¦° à¦²à¦¿à¦‚à¦• à¦¥à§‡à¦•à§‡ <b>index.html</b> à¦¡à¦¾à¦‰à¦¨à¦²à§‹à¦¡ à¦•à¦°à§à¦¨à¥¤</li><li>GitHub à¦ à¦†à¦ªà¦¨à¦¾à¦° <b>ONLINE_EXAM_NAYEMSIR</b> à¦°à¦¿à¦ªà§‹à¦œà¦¿à¦Ÿà¦°à¦¿à¦¤à§‡ à¦¯à¦¾à¦¨ â†’ <b>Add file â†’ Upload files</b> â†’ à¦«à¦¾à¦‡à¦²à¦Ÿà¦¾ à¦¦à¦¿à¦¨ (à¦ªà§à¦°à¦¨à§‹ index.html à¦à¦° à¦œà¦¾à¦¯à¦¼à¦—à¦¾à¦¯à¦¼) â†’ <b>Commit changes</b>à¥¤</li><li>à§§-à§¨ à¦®à¦¿à¦¨à¦¿à¦Ÿ à¦ªà¦° à¦–à§à¦²à§à¦¨: <b>naeem1sheikh2025-beep.github.io/ONLINE_EXAM_NAYEMSIR</b> (à¦–à§à¦¬ à¦¦à§à¦°à§à¦¤ à¦–à§à¦²à¦¬à§‡)à¥¤ Teacher à¦ªà§à¦¯à¦¾à¦¨à§‡à¦²: <b>â€¦/ONLINE_EXAM_NAYEMSIR/?page=teacher</b></li><li>App (APK) à¦¯à¦¦à¦¿ à¦à¦‡ GitHub à¦²à¦¿à¦‚à¦• à¦–à§‹à¦²à§‡, à¦¤à¦¾à¦¹à¦²à§‡ App à¦“ à¦¦à§à¦°à§à¦¤ à¦¹à¦¯à¦¼à§‡ à¦¯à¦¾à¦¬à§‡, à¦¨à¦¤à§à¦¨ APK à¦²à¦¾à¦—à¦¬à§‡ à¦¨à¦¾à¥¤</li></ol>' +\n'<p class=\"small mute\" style=\"margin-top:8px\">à¦ªà¦°à§‡ Code.gs à¦†à¦ªà¦¡à§‡à¦Ÿ à¦•à¦°à¦²à§‡ (à¦¨à¦¤à§à¦¨ version) à¦à¦‡ à¦«à¦¾à¦‡à¦²à¦Ÿà¦¾ à¦†à¦¬à¦¾à¦° à¦¬à¦¾à¦¨à¦¿à¦¯à¦¼à§‡ GitHub à¦ à¦¦à¦¿à¦²à§‡ à¦¨à¦¤à§à¦¨ à¦¡à¦¿à¦œà¦¾à¦‡à¦¨/à¦«à¦¿à¦šà¦¾à¦°à¦“ à¦¦à§à¦°à§à¦¤ à¦¸à¦¾à¦‡à¦Ÿà§‡ à¦šà¦²à§‡ à¦†à¦¸à¦¬à§‡à¥¤</p>';\n} catch (e) { stop(); b.disabled = false; b.textContent = 'âš¡ à¦¦à§à¦°à§à¦¤ à¦“à¦¯à¦¼à§‡à¦¬à¦¸à¦¾à¦‡à¦Ÿà§‡à¦° à¦«à¦¾à¦‡à¦² à¦¬à¦¾à¦¨à¦¾à¦“'; out.innerHTML = '<p class=\"notice err\">' + esc(e.message) + '</p>'; }\n};\n}\nfunction paneSettings() {\nconst pane = document.getElementById('pane');\nconst f = (k, label, ph, area, type) => '<div><label for=\"st_' + k + '\">' + label + '</label>' + (area ? '<textarea id=\"st_' + k + '\" rows=\"4\" placeholder=\"' + esc(ph) + '\">' + esc(SITE[k]) + '</textarea>' : '<input type=\"' + (type || 'text') + '\" id=\"st_' + k + '\" placeholder=\"' + esc(ph) + '\" value=\"' + esc(SITE[k]) + '\">') + '</div>';\npane.innerHTML = '<div class=\"card\" style=\"max-width:820px\"><h2>My profile</h2><p class=\"mute\" style=\"margin:6px 0 18px\">à¦à¦—à§à¦²à§‹ à¦“à¦¯à¦¼à§‡à¦¬à¦¸à¦¾à¦‡à¦Ÿà§‡à¦° à¦¹à§‹à¦® à¦ªà§‡à¦œà§‡ à¦¦à§‡à¦–à¦¾à¦¬à§‡à¥¤ This shows on your website\\'s home page.</p>' +\n'<div class=\"ph-edit\"><span id=\"phPrev\">' + photoHtml('big') + '</span><div><label style=\"margin-bottom:8px\">à¦†à¦ªà¦¨à¦¾à¦° à¦›à¦¬à¦¿ Â· Your photo</label><div class=\"row\"><label class=\"btn sm\" style=\"margin:0\">ðŸ“· à¦›à¦¬à¦¿ à¦¬à¦¾à¦›à¦¾à¦‡ à¦•à¦°à§à¦¨<input type=\"file\" id=\"phFile\" accept=\"image/*\" hidden></label>' + (SITE.photo ? '<button class=\"btn sm danger\" id=\"phDel\">à¦›à¦¬à¦¿ à¦¸à¦°à¦¾à¦¨</button>' : '') + '</div><p class=\"small mute\" style=\"margin:8px 0 0\">à¦›à¦¬à¦¿ à¦¬à¦¾à¦›à¦¾à¦‡ à¦•à¦°à¦²à§‡à¦‡ Save à¦¹à¦¯à¦¼à§‡ à¦¯à¦¾à¦¬à§‡à¥¤ Square photo looks best.</p></div></div>' +\n'<div style=\"margin-bottom:14px\">' + f('brand', 'ðŸ· à¦“à¦¯à¦¼à§‡à¦¬à¦¸à¦¾à¦‡à¦Ÿà§‡à¦° à¦¨à¦¾à¦® (à¦‰à¦ªà¦°à§‡ à¦¬à¦¾à¦® à¦•à§‹à¦£à§‡ à¦¦à§‡à¦–à¦¾à¦¬à§‡)', 'e.g. Online Exam') + '</div>' +\n'<div style=\"margin-bottom:14px\">' + f('aiName', 'ðŸ¤– AI à¦¸à¦¹à¦¾à¦¯à¦¼à¦•à§‡à¦° à¦¨à¦¾à¦® (student à¦¦à§‡à¦° à¦¦à§‡à¦–à¦¾à¦¬à§‡)', 'e.g. StudyPartner') + '</div>' +\n'<div class=\"f2\">' + f('name', 'Your name', 'e.g. Nayem Sheikh') + f('role', 'Title', 'e.g. Chemistry Teacher') + '</div>' +\n'<div class=\"f2\" style=\"margin-top:14px\">' + f('phone', 'ðŸ“ž Phone number', 'e.g. 01712345678', false, 'tel') + f('whatsapp', 'ðŸ’¬ WhatsApp à¦¨à¦®à§à¦¬à¦° (à¦†à¦²à¦¾à¦¦à¦¾ à¦¹à¦²à§‡)', 'à¦–à¦¾à¦²à¦¿ à¦°à¦¾à¦–à¦²à§‡ Phone à¦¨à¦®à§à¦¬à¦°à¦‡ WhatsApp', false, 'tel') + f('email', 'âœ‰ï¸ Email', 'e.g. name@gmail.com', false, 'email') + '</div>' +\n'<div class=\"f2\" style=\"margin-top:14px\">' + f('org', 'Coaching / school / classes', 'e.g. SSC & HSC science') + f('contact', 'Facebook page / other link (optional)', 'e.g. https://facebook.com/yourpage') + '</div>' +\n'<div style=\"margin-top:14px\">' + f('education', 'ðŸŽ“ à¦ªà¦¡à¦¼à¦¾à¦¶à§‹à¦¨à¦¾ Â· Education', 'e.g. BSc (Hons) Chemistry, University of Dhaka\\nHSC: Notre Dame College', true) + '</div>' +\n'<div style=\"margin-top:14px\">' + f('about', 'About you / message to students', 'A few lines for your students', true) + '</div>' +\n'<div class=\"row\" style=\"margin-top:16px;justify-content:flex-end\"><button class=\"btn warm\" id=\"saveSite\">Save profile</button></div></div>' + fastSiteCard();\nsetTimeout(wireFastSite, 0);\nconst keys = ['brand', 'aiName', 'name', 'role', 'org', 'contact', 'about', 'phone', 'whatsapp', 'email', 'education'];\ndocument.getElementById('saveSite').onclick = async ev => {\nconst s = {}; keys.forEach(k => { s[k] = document.getElementById('st_' + k).value.trim(); });\nev.target.disabled = true;\ntry { const out = await api('saveSite', PW, s); SITE = Object.assign(SITE, out || s); applySite(); store.set('site', SITE); toast('Profile saved âœ“'); }\ncatch (e) { toast(e.message); }\nev.target.disabled = false;\n};\nconst keep = () => { keys.forEach(k => { SITE[k] = document.getElementById('st_' + k).value; }); };\ndocument.getElementById('phFile').onchange = async e => {\nconst file = e.target.files[0]; e.target.value = ''; if (!file) return;\ntoast('à¦›à¦¬à¦¿ Save à¦¹à¦šà§à¦›à§‡â€¦');\ntry { const d = await shrinkPhoto(file); await api('savePhoto', PW, d); keep(); SITE.photo = d; toast('à¦›à¦¬à¦¿ Save à¦¹à¦¯à¦¼à§‡à¦›à§‡ âœ“'); paneSettings(); }\ncatch (er) { toast(er.message); }\n};\nconst del = document.getElementById('phDel');\nif (del) del.onclick = async () => { try { await api('savePhoto', PW, ''); keep(); SITE.photo = ''; toast('à¦›à¦¬à¦¿ à¦¸à¦°à¦¾à¦¨à§‹ à¦¹à¦¯à¦¼à§‡à¦›à§‡'); paneSettings(); } catch (er) { toast(er.message); } };\n}\n\nfunction paneStudents() {\nconst d = T.data, pane = document.getElementById('pane');\nconst blocked = new Set((d.blocked || []).map(r => String(r).toLowerCase()));\nconst byRoll = {};\n(d.students || []).forEach(s => { byRoll[String(s.roll).toLowerCase()] = Object.assign({ profile: true, exams: 0, last: 0 }, s); });\nd.results.forEach(r => { const k = String(r.roll).toLowerCase(); const o = byRoll[k] || (byRoll[k] = { roll: r.roll, name: r.name, profile: false, exams: 0, last: 0 }); o.exams++; o.last = Math.max(o.last, r.time || 0); });\nblocked.forEach(k => { if (!byRoll[k]) byRoll[k] = { roll: k, name: '', profile: false, exams: 0, last: 0 }; });\nconst all = Object.values(byRoll).sort((a, b) => String(a.roll).localeCompare(String(b.roll), undefined, { numeric: true }));\nconst nProf = all.filter(s => s.profile).length, nUnk = all.filter(s => !s.profile).length;\nconst flt = T.stuF || 'all', q = (T.stuQ || '').toLowerCase();\nconst list = all.filter(s => (flt === 'all' || (flt === 'prof' && s.profile) || (flt === 'unk' && !s.profile) || (flt === 'blk' && blocked.has(String(s.roll).toLowerCase()))) && (!q || (s.roll + ' ' + s.name + ' ' + (s.school || '') + ' ' + (s.phone || '')).toLowerCase().includes(q)));\npane.innerHTML = '<div class=\"stats\"><div class=\"stat\"><b>' + all.length + '</b><span>à¦®à§‹à¦Ÿ student</span></div><div class=\"stat\"><b>' + nProf + '</b><span>à¦ªà§à¦°à§‹à¦«à¦¾à¦‡à¦² à¦†à¦›à§‡</span></div><div class=\"stat\"><b>' + nUnk + '</b><span>à¦ªà§à¦°à§‹à¦«à¦¾à¦‡à¦² à¦¨à§‡à¦‡ (à¦…à¦šà§‡à¦¨à¦¾)</span></div><div class=\"stat\"><b style=\"color:var(--bad)\">' + blocked.size + '</b><span>Blocked</span></div></div>' +\n'<div class=\"card\" style=\"margin-bottom:18px\"><label class=\"switch\"><input type=\"checkbox\" id=\"reqP\"' + (d.requireProfile ? ' checked' : '') + '> ðŸ” à¦¶à§à¦§à§ à¦ªà§à¦°à§‹à¦«à¦¾à¦‡à¦² (roll + PIN) à¦•à¦°à¦¾ student à¦°à¦¾à¦‡ à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦¦à¦¿à¦¤à§‡ à¦ªà¦¾à¦°à¦¬à§‡</label><p class=\"small mute\" style=\"margin:2px 0 0\">à¦šà¦¾à¦²à§ à¦•à¦°à¦²à§‡ à¦…à¦šà§‡à¦¨à¦¾ à¦•à§‡à¦‰ à¦¶à§à¦§à§ à¦¨à¦¾à¦®-à¦°à§‹à¦² à¦²à¦¿à¦–à§‡ à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦¦à¦¿à¦¤à§‡ à¦ªà¦¾à¦°à¦¬à§‡ à¦¨à¦¾à¥¤ à¦…à¦šà§‡à¦¨à¦¾ à¦•à§‡à¦‰ à¦ªà§à¦°à§‹à¦«à¦¾à¦‡à¦² à¦¬à¦¾à¦¨à¦¾à¦²à§‡ à¦¤à¦¾à¦•à§‡ à¦¨à¦¿à¦š à¦¥à§‡à¦•à§‡ Block à¦•à¦°à§à¦¨à¥¤</p></div>' +\n(function () { const pend = (d.students || []).filter(s => s.status === 'pending'); const fl = d.flags || {};\nreturn '<div class=\"card apcard\" style=\"margin-bottom:18px\"><div class=\"row\" style=\"justify-content:space-between;align-items:center\"><div><b>ðŸ” à¦¨à¦¤à§à¦¨ student à¦…à¦¨à§à¦®à§‹à¦¦à¦¨</b> ' + (pend.length ? '<span class=\"tag warn\">' + pend.length + ' à¦œà¦¨ à¦…à¦ªà§‡à¦•à§à¦·à¦¾à¦¯à¦¼</span>' : '') + '<p class=\"small mute\" style=\"margin:2px 0 0\">' + (fl.approval ? 'à¦šà¦¾à¦²à§: à¦¨à¦¤à§à¦¨ à¦ªà§à¦°à§‹à¦«à¦¾à¦‡à¦² à¦†à¦ªà¦¨à¦¿ Accept à¦•à¦°à¦²à§‡ à¦¤à¦¬à§‡à¦‡ à¦¸à¦¬ à¦¬à§à¦¯à¦¬à¦¹à¦¾à¦° à¦•à¦°à¦¤à§‡ à¦ªà¦¾à¦°à¦¬à§‡ (à¦¶à§à¦§à§ à¦ªà§à¦°à¦¥à¦®à¦¬à¦¾à¦°)à¥¤' : 'à¦¬à¦¨à§à¦§: à¦šà¦¾à¦²à§ à¦•à¦°à¦²à§‡ à¦¨à¦¤à§à¦¨ student à¦•à§‡ à¦†à¦—à§‡ Accept à¦•à¦°à¦¤à§‡ à¦¹à¦¬à§‡à¥¤') + '</p></div><label class=\"switch\"><input type=\"checkbox\" id=\"apOn\"' + (fl.approval ? ' checked' : '') + '> à¦šà¦¾à¦²à§</label></div>' +\n(pend.length ? '<div class=\"row\" style=\"gap:8px;margin:10px 0\"><button class=\"btn\" id=\"apAll\">âœ… à¦¸à¦¬à¦¾à¦‡à¦•à§‡ Accept (' + pend.length + ')</button></div><div class=\"scroll\"><table class=\"stack\"><tbody>' + pend.map(s => '<tr><td data-l=\"Roll\"><b>' + esc(s.roll) + '</b></td><td data-l=\"Name\">' + esc(s.name) + '<div class=\"small mute\">' + esc([s.cls, s.school, s.phone].filter(Boolean).join(' Â· ')) + '</div></td><td data-l=\"\">' + esc(fmtTime(s.created)) + '</td><td data-l=\"\"><div class=\"row\" style=\"gap:6px;flex-wrap:nowrap\"><button class=\"btn sm\" data-apy=\"' + esc(s.roll) + '\">âœ… Accept</button><button class=\"btn sm danger\" data-apn=\"' + esc(s.roll) + '\">âœ– Reject</button></div></td></tr>').join('') + '</tbody></table></div>' : '') + '</div>'; })() +\n'<div class=\"card mscard\" style=\"margin-bottom:18px\"><div><b>ðŸ“„ à¦…à¦­à¦¿à¦­à¦¾à¦¬à¦•à¦¦à§‡à¦° à¦®à¦¾à¦°à§à¦•à¦¶à¦¿à¦Ÿ</b><p class=\"small mute\" style=\"margin:2px 0 0\">à¦¸à¦¬ à¦ªà¦°à§€à¦•à§à¦·à¦¾à¦° à¦¨à¦®à§à¦¬à¦°, à¦—à§à¦°à§‡à¦¡ à¦†à¦° à¦®à§‡à¦§à¦¾ à¦¸à§à¦¥à¦¾à¦¨ à¦¸à¦¹ à¦ªà§à¦°à§‹ à¦®à¦¾à¦°à§à¦•à¦¶à¦¿à¦Ÿ (PDF à¦¸à¦¹ à¦‡à¦®à§‡à¦‡à¦²)à¥¤ à¦à¦• à¦•à§à¦²à¦¿à¦•à§‡ à¦¸à¦¬à¦¾à¦‡à¦•à§‡ à¦ªà¦¾à¦
à¦¾à¦¨à¥¤</p></div><button class=\"btn warm\" id=\"msAll\">ðŸ“¨ à¦à¦• à¦•à§à¦²à¦¿à¦•à§‡ à¦¸à¦¬à¦¾à¦‡à¦•à§‡ à¦ªà¦¾à¦
à¦¾à¦“</button></div>' +\n'<div class=\"card\"><div class=\"row\" style=\"justify-content:space-between;margin-bottom:12px\"><div class=\"row\" style=\"gap:6px\">' + [['all', 'à¦¸à¦¬'], ['prof', 'à¦ªà§à¦°à§‹à¦«à¦¾à¦‡à¦² à¦†à¦›à§‡'], ['unk', 'à¦…à¦šà§‡à¦¨à¦¾'], ['blk', 'Blocked']].map(([k, l]) => '<button class=\"btn sm' + (flt === k ? '' : ' ghost') + '\" data-sf=\"' + k + '\">' + l + '</button>').join('') + '</div><input type=\"text\" id=\"stuQ\" placeholder=\"ðŸ” à¦°à§‹à¦² / à¦¨à¦¾à¦® à¦–à§à¦à¦œà§à¦¨\" value=\"' + esc(T.stuQ || '') + '\" style=\"max-width:260px\"></div>' +\n(list.length ? '<div class=\"scroll\"><table class=\"stack\"><thead><tr><th>Roll</th><th>Name</th><th>Class / School</th><th>Phone</th><th class=\"n\">Exams</th><th>Status</th><th></th></tr></thead><tbody>' +\nlist.map(s => { const k = String(s.roll).toLowerCase(), b = blocked.has(k);\nreturn '<tr' + (b ? ' style=\"opacity:.75\"' : '') + '><td data-l=\"Roll\"><b>' + esc(s.roll) + '</b></td><td data-l=\"Name\">' + esc(s.name || '—') + '</td><td data-l=\"Class\">' + esc([s.cls, s.school].filter(Boolean).join(' Â· ') || '—') + '</td><td data-l=\"Phone\">' + (s.phone ? '<a href=\"tel:' + esc(s.phone) + '\">' + esc(s.phone) + '</a>' : '—') + '</td><td class=\"n\" data-l=\"Exams\">' + s.exams + '</td>' +\n'<td data-l=\"Status\">' + (b ? '<span class=\"tag closed\">â›” Blocked</span>' : s.status === 'pending' ? '<span class=\"tag warn\">â³ à¦…à¦ªà§‡à¦•à§à¦·à¦¾à¦¯à¦¼</span>' : s.status === 'rejected' ? '<span class=\"tag closed\">âœ– Rejected</span>' + '<button class=\"btn sm ghost\" data-apy=\"' + esc(s.roll) + '\" style=\"margin-left:6px\">Accept</button>' : s.profile ? '<span class=\"tag open\">âœ“ Profile</span>' : '<span class=\"tag warn\">à¦…à¦šà§‡à¦¨à¦¾</span>') + '</td>' +\n'<td data-l=\"\"><div class=\"row\" style=\"gap:6px;flex-wrap:nowrap\">' + (s.exams ? '<button class=\"btn sm ghost\" data-ms=\"' + esc(s.roll) + '\" title=\"à¦®à¦¾à¦°à§à¦•à¦¶à¦¿à¦Ÿ\">ðŸ“„ à¦®à¦¾à¦°à§à¦•à¦¶à¦¿à¦Ÿ</button>' : '') + (b ? '<button class=\"btn sm ghost\" data-ub=\"' + esc(s.roll) + '\">Unblock</button>' : '<button class=\"btn sm danger\" data-bl=\"' + esc(s.roll) + '\">â›” Block</button>') + (s.profile ? '<button class=\"btn sm ghost\" data-ds=\"' + esc(s.roll) + '\" title=\"PIN à¦­à§à¦²à§‡ à¦—à§‡à¦²à§‡\">Reset PIN</button>' : '') + '</div></td></tr>'; }).join('') + '</tbody></table></div>'\n: '<div class=\"empty\">à¦•à§‡à¦‰ à¦¨à§‡à¦‡à¥¤</div>') +\n'<form class=\"linkbox\" id=\"blF\" style=\"margin-top:16px\"><input type=\"text\" id=\"blR\" placeholder=\"à¦¯à§‡à¦•à§‹à¦¨à§‹ à¦°à§‹à¦² Block à¦•à¦°à§à¦¨ (e.g. 999)\"><button class=\"btn danger\">â›” Block roll</button></form></div>';\npane.querySelectorAll('[data-sf]').forEach(b => b.onclick = () => { T.stuF = b.dataset.sf; paneStudents(); });\nconst sq = document.getElementById('stuQ'); sq.oninput = () => { T.stuQ = sq.value; clearTimeout(T.sqT); T.sqT = setTimeout(() => { paneStudents(); const n = document.getElementById('stuQ'); n.focus(); n.setSelectionRange(n.value.length, n.value.length); }, 300); };\ndocument.getElementById('reqP').onchange = async e => { try { await api('setAccess', PW, { requireProfile: e.target.checked }); d.requireProfile = e.target.checked; toast(e.target.checked ? 'à¦à¦–à¦¨ à¦¶à§à¦§à§ à¦ªà§à¦°à§‹à¦«à¦¾à¦‡à¦²-à¦•à¦°à¦¾ student à¦°à¦¾ à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦¦à¦¿à¦¤à§‡ à¦ªà¦¾à¦°à¦¬à§‡' : 'à¦¸à¦¬à¦¾à¦‡ à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦¦à¦¿à¦¤à§‡ à¦ªà¦¾à¦°à¦¬à§‡'); } catch (er) { toast(er.message); e.target.checked = !e.target.checked; } };\nconst setB = async (roll, on) => { try { d.blocked = await api('setBlocked', PW, roll, on); toast(on ? 'Roll ' + roll + ' blocked' : 'Roll ' + roll + ' unblocked'); paneStudents(); } catch (er) { toast(er.message); } };\npane.querySelectorAll('[data-bl]').forEach(b => b.onclick = () => {\nconst m = modal('<h3>Roll ' + esc(b.dataset.bl) + ' block à¦•à¦°à¦¬à§‡à¦¨?</h3><p class=\"mute\">à¦à¦‡ à¦°à§‹à¦² à¦¦à¦¿à¦¯à¦¼à§‡ à¦†à¦° à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦¦à§‡à¦“à¦¯à¦¼à¦¾, à¦ªà§à¦°à§‹à¦«à¦¾à¦‡à¦² à¦–à§‹à¦²à¦¾ à¦¬à¦¾ AI à¦¬à§à¦¯à¦¬à¦¹à¦¾à¦° à¦•à¦°à¦¾ à¦¯à¦¾à¦¬à§‡ à¦¨à¦¾à¥¤ à¦†à¦—à§‡à¦° à¦°à§‡à¦œà¦¾à¦²à§à¦Ÿ à¦®à§à¦›à¦¬à§‡ à¦¨à¦¾à¥¤ à¦ªà¦°à§‡ Unblock à¦•à¦°à¦¾ à¦¯à¦¾à¦¬à§‡à¥¤</p><div class=\"row\"><button class=\"btn warm\" id=\"yes\">â›” Block</button><button class=\"btn ghost\" id=\"no\">Cancel</button></div>');\nm.querySelector('#no').onclick = closeModal; m.querySelector('#yes').onclick = () => { closeModal(); setB(b.dataset.bl, true); };\n});\npane.querySelectorAll('[data-ub]').forEach(b => b.onclick = () => setB(b.dataset.ub, false));\npane.querySelectorAll('[data-ms]').forEach(b => b.onclick = () => openSheet(b.dataset.ms));\nconst apSet = async (rolls, yes) => { try { await api('approveStudents', PW, rolls, yes); const set = new Set(rolls.map(r => String(r).toLowerCase())); (d.students || []).forEach(s => { if (set.has(String(s.roll).toLowerCase())) s.status = yes ? 'ok' : 'rejected'; }); toast(yes ? 'âœ… ' + rolls.length + ' à¦œà¦¨à¦•à§‡ Accept à¦•à¦°à¦¾ à¦¹à¦¯à¦¼à§‡à¦›à§‡' : 'Reject à¦•à¦°à¦¾ à¦¹à¦¯à¦¼à§‡à¦›à§‡'); paneStudents(); } catch (er) { toast(er.message); } };\npane.querySelectorAll('[data-apy]').forEach(b => b.onclick = () => apSet([b.dataset.apy], true));\npane.querySelectorAll('[data-apn]').forEach(b => b.onclick = () => apSet([b.dataset.apn], false));\nconst apA = document.getElementById('apAll'); if (apA) apA.onclick = () => apSet((d.students || []).filter(s => s.status === 'pending').map(s => s.roll), true);\ndocument.getElementById('apOn').onchange = async e => { try { await api('setAccess', PW, { approval: e.target.checked }); d.flags = Object.assign({}, d.flags, { approval: e.target.checked }); toast(e.target.checked ? 'ðŸ” à¦à¦–à¦¨ à¦¨à¦¤à§à¦¨ student à¦•à§‡ Accept à¦•à¦°à¦¤à§‡ à¦¹à¦¬à§‡' : 'à¦…à¦¨à§à¦®à§‹à¦¦à¦¨ à¦¬à¦¨à§à¦§'); paneStudents(); } catch (er) { toast(er.message); e.target.checked = !e.target.checked; } };\ndocument.getElementById('msAll').onclick = () => sheetAll();\ndocument.getElementById('blF').onsubmit = e => { e.preventDefault(); const r = document.getElementById('blR').value.trim(); if (r) setB(r, true); };\npane.querySelectorAll('[data-ds]').forEach(b => b.onclick = () => {\nconst m = modal('<h3>Roll ' + esc(b.dataset.ds) + ' à¦à¦° PIN reset à¦•à¦°à¦¬à§‡à¦¨?</h3><p class=\"mute\">à¦ªà§à¦°à§‹à¦«à¦¾à¦‡à¦² à¦®à§à¦›à§‡ à¦¯à¦¾à¦¬à§‡, student à¦¨à¦¤à§à¦¨ PIN à¦¦à¦¿à¦¯à¦¼à§‡ à¦†à¦¬à¦¾à¦° à¦ªà§à¦°à§‹à¦«à¦¾à¦‡à¦² à¦¬à¦¾à¦¨à¦¾à¦¤à§‡ à¦ªà¦¾à¦°à¦¬à§‡à¥¤ à¦°à§‡à¦œà¦¾à¦²à§à¦Ÿ à¦®à§à¦›à¦¬à§‡ à¦¨à¦¾à¥¤</p><div class=\"row\"><button class=\"btn warm\" id=\"yes\">Reset</button><button class=\"btn ghost\" id=\"no\">Cancel</button></div>');\nm.querySelector('#no').onclick = closeModal;\nm.querySelector('#yes').onclick = async () => { closeModal(); try { await api('deleteStudent', PW, b.dataset.ds); toast('Done'); await loadDash(true); } catch (er) { toast(er.message); } };\n});\n}\n\n/* ---------- AI helper chat (Gemini, through the teacher's script) ---------- */\nfunction ticker(el, label) {\nconst t0 = Date.now(), paint = () => { el.textContent = label + ' ' + Math.round((Date.now() - t0) / 1000) + 's'; };\npaint(); const id = setInterval(() => { if (!document.body.contains(el)) return clearInterval(id); paint(); }, 1000);\nreturn () => clearInterval(id);\n}\nfunction mdLite(t) {\nreturn esc(t).replace(/\\*\\*(.+?)\\*\\*/g, '<b>1</b>').replace(/`([`]+)`/g,'<code>1</code>')\n.replace(/^#{1,4}\\s*(.+)$/gm, '<b class=\"mh\">$1</b>').replace(/^\\s*[\\*\\-]\\s+/gm, 'â€¢ ').replace(/^(\\d+)[.)]\\s+/gm, '<b class=\"mn\">$1.</b> ');\n}\nfunction aiChat(prefill) { return studentProfile({ ai: prefill || '' }); }\nfunction mountChat(root, prefill) {\nlet hist = []; try { hist = JSON.parse(ss.get('ai') || '[]'); } catch (e) {}\nconst tips = ['à¦¨à¦¿à¦‰à¦Ÿà¦¨à§‡à¦° à¦—à¦¤à¦¿à¦° à¦¦à§à¦¬à¦¿à¦¤à§€à¦¯à¦¼ à¦¸à§‚à¦¤à§à¦° à¦¸à¦¹à¦œ à¦•à¦°à§‡ à¦¬à§à¦à¦¾à¦“', 'Mole concept à¦•à§€? à¦à¦•à¦Ÿà¦¾ à¦‰à¦¦à¦¾à¦¹à¦°à¦£ à¦¦à¦¾à¦“', 'Admission à¦à¦° à¦œà¦¨à§à¦¯ English grammar à¦•à¦¿à¦­à¦¾à¦¬à§‡ à¦ªà¦¡à¦¼à¦¬à§‹?', 'sinÂ²Î¸ + cosÂ²Î¸ = 1 à¦ªà§à¦°à¦®à¦¾à¦£ à¦•à¦°à§‹'];\nlet mode = ss.get('aimode') || 'short';\napi('ping').catch(() => {}); // wakes the server so the first answer comes faster\nroot.innerHTML = '<div class=\"card chat\"><div class=\"chat-mode\"><button type=\"button\" class=\"subc\" data-mode2=\"short\">âš¡ à¦¦à§à¦°à§à¦¤ à¦“ à¦¸à¦‚à¦•à§à¦·à§‡à¦ªà§‡</button><button type=\"button\" class=\"subc\" data-mode2=\"exam\">ðŸ“ à¦ªà¦°à§€à¦•à§à¦·à¦¾à¦° à¦‰à¦¤à§à¦¤à¦° (à¦ªà§‚à¦°à§à¦£ à¦¨à¦®à§à¦¬à¦°)</button></div><div class=\"chat-log\" id=\"log\"></div><form class=\"chat-in\" id=\"cf\"><textarea id=\"cq\" rows=\"2\" placeholder=\"à¦¤à§‹à¦®à¦¾à¦° à¦ªà§à¦°à¦¶à§à¦¨ à¦²à§‡à¦–à§‹â€¦\"></textarea><button class=\"btn\" id=\"cs\" aria-label=\"Send\">à¦ªà¦¾à¦
à¦¾à¦“ âž¤</button></form>' +\n'<div class=\"row small mute\" style=\"justify-content:space-between;margin-top:8px\"><span>AI à¦®à¦¾à¦à§‡ à¦®à¦¾à¦à§‡ à¦­à§à¦² à¦•à¦°à¦¤à§‡ à¦ªà¦¾à¦°à§‡, à¦—à§à¦°à§à¦¤à§à¦¬à¦ªà§‚à¦°à§à¦£ à¦¬à¦¿à¦·à¦¯à¦¼ à¦¬à¦‡/à¦¶à¦¿à¦•à§à¦·à¦•à§‡à¦° à¦¸à¦¾à¦¥à§‡ à¦®à¦¿à¦²à¦¿à¦¯à¦¼à§‡ à¦¨à¦¿à¦“à¥¤</span><button class=\"btn sm ghost\" id=\"clr\">à¦¨à¦¤à§à¦¨ à¦šà§à¦¯à¦¾à¦Ÿ</button></div></div>';\nconst log = document.getElementById('log'), cq = document.getElementById('cq'), cs = document.getElementById('cs');\ntry { const seed = ss.get('chatSeed'); if (seed) { ss.set('chatSeed', ''); cq.value = seed; setTimeout(() => { cq.focus(); }, 100); } } catch (e) {}\nconst draw = (busy) => {\nlog.innerHTML = (hist.length ? '' : '<div class=\"chat-hi\"><div class=\"bot-av\">' + aiIcon('md') + '</div><div><b>à¦†à¦¸à¦¸à¦¾à¦²à¦¾à¦®à§ à¦†à¦²à¦¾à¦‡à¦•à§à¦®! à¦†à¦®à¦¿ à¦¤à§‹à¦®à¦¾à¦° à¦ªà¦¡à¦¼à¦¾à¦° à¦¸à¦¹à¦¾à¦¯à¦¼à¦•à¥¤</b><p class=\"mute small\" style=\"margin:4px 0 10px\">à¦¯à§‡à¦•à§‹à¦¨à§‹ à¦ªà§à¦°à¦¶à§à¦¨ à¦•à¦°à§‹à¥¤ à¦¯à§‡à¦®à¦¨:</p><div class=\"row\" style=\"gap:8px\">' + tips.map(t => '<button type=\"button\" class=\"tip\" data-tip=\"' + esc(t) + '\">' + esc(t) + '</button>').join('') + '</div></div></div>') +\nhist.map(h => '<div class=\"msg ' + (h.role === 'user' ? 'me' : 'bot') + (h.err ? ' err' : '') + '\">' + (h.role === 'user' ? esc(h.text) : mdLite(h.text)) + '</div>').join('') +\n(busy ? '<div class=\"msg bot typing\"><i></i><i></i><i></i><span class=\"small mute aiwait\" style=\"margin-left:6px\">à¦ªà§à¦°à¦¶à§à¦¨ à¦ªà¦¡à¦¼à¦›à§‡â€¦</span></div>' : '');\nlog.scrollTop = log.scrollHeight;\n};\nconst save = () => ss.set('ai', JSON.stringify(hist.filter(h => !h.err).slice(-20)));\nconst paintMode = () => root.querySelectorAll('[data-mode2]').forEach(b => b.classList.toggle('on', b.dataset.mode2 === mode));\nroot.querySelectorAll('[data-mode2]').forEach(b => b.onclick = () => { mode = b.dataset.mode2; ss.set('aimode', mode); paintMode(); });\npaintMode();\nconst aic = store.get('aic', {}), ckey = t => mode + '|' + t.toLowerCase().replace(/\\s+/g, ' ').trim();\nfunction typeOut(a) {\ndraw(false); const el = log.querySelector('.msg.bot:last-child'); if (!el || a.length < 80) return;\nlet n = 0; const step = Math.max(6, Math.ceil(a.length / 45));\nconst iv = setInterval(() => { n += step; if (n >= a.length || !document.body.contains(el)) { clearInterval(iv); el.innerHTML = mdLite(a); log.scrollTop = log.scrollHeight; return; } el.innerHTML = mdLite(a.slice(0, n)) + '<span class=\"caret\">â–</span>'; log.scrollTop = log.scrollHeight; }, 16);\n}\nasync function send(text) {\ntext = String(text || '').trim(); if (!text) return;\nconst me = getMe();\nconst history = hist.filter(h => !h.err).map(h => ({ role: h.role, text: h.text }));\nhist.push({ role: 'user', text }); cq.value = ''; cs.disabled = true;\nconst k = ckey(text);\nif (!history.length && aic[k]) { hist.push({ role: 'model', text: aic[k] }); cs.disabled = false; save(); draw(false); return; }\ndraw(true);\nconst t0 = Date.now(), wv = setInterval(() => { const w = log.querySelector('.aiwait'); if (!w) return clearInterval(wv); const s = Math.round((Date.now() - t0) / 1000); w.textContent = (s < 2 ? 'à¦ªà§à¦°à¦¶à§à¦¨ à¦ªà¦¡à¦¼à¦›à§‡â€¦' : s < 5 ? 'à¦‰à¦¤à§à¦¤à¦° à¦²à¦¿à¦–à¦›à§‡â€¦' : 'à¦ªà§à¦°à¦¾à¦¯à¦¼ à¦¹à¦¯à¦¼à§‡ à¦—à§‡à¦›à§‡â€¦') + ' ' + s + 's'; }, 500);\ntry {\nconst a = await api('askAI', text, history, me.roll || '', me.token || '', mode); hist.push({ role: 'model', text: a });\nif (!history.length) { aic[k] = a; const ks = Object.keys(aic); if (ks.length > 60) delete aic[ks[0]]; store.set('aic', aic); }\nclearInterval(wv); cs.disabled = false; save(); typeOut(a); cq.focus(); return;\n} catch (e) { clearInterval(wv); hist.push({ role: 'model', text: 'âš
 ' + e.message, err: true }); }\ncs.disabled = false; save(); draw(false); cq.focus();\n}\ndocument.getElementById('cf').onsubmit = e => { e.preventDefault(); send(cq.value); };\ncq.onkeydown = e => { if (e.key === 'Enter' && !e.shiftKey && window.innerWidth > 700) { e.preventDefault(); send(cq.value); } };\nlog.onclick = e => { const t = e.target.closest('[data-tip]'); if (t) send(t.dataset.tip); };\ndocument.getElementById('clr').onclick = () => { hist = []; save(); draw(false); };\ndraw(false);\nif (prefill) send(prefill);\n}\n\nfunction paneAI() {\nconst d = T.data, pane = document.getElementById('pane');\npane.innerHTML = '<div class=\"card\" style=\"max-width:820px\"><h2>ðŸ¤– AI à¦¸à¦¹à¦¾à¦¯à¦¼à¦• (Google Gemini)</h2><p class=\"mute\" style=\"margin:6px 0 16px\">à¦šà¦¾à¦²à§ à¦¥à¦¾à¦•à¦²à§‡ student à¦°à¦¾ à¦¨à¦¿à¦œà§‡à¦° ðŸ‘¤ Profile à¦ªà§‡à¦œà§‡ \"ðŸ¤– AI à¦ªà¦¡à¦¼à¦¾à¦° à¦¸à¦¹à¦¾à¦¯à¦¼à¦•\" à¦ à¦ªà¦¡à¦¼à¦¾à¦° à¦ªà§à¦°à¦¶à§à¦¨ à¦•à¦°à¦¤à§‡ à¦ªà¦¾à¦°à¦¬à§‡, à¦†à¦° à¦°à§‡à¦œà¦¾à¦²à§à¦Ÿà§‡à¦° à¦ªà§à¦°à¦¤à¦¿à¦Ÿà¦¿ à¦ªà§à¦°à¦¶à§à¦¨à§‡à¦° à¦¨à¦¿à¦šà§‡ \"AI à¦•à§‡ à¦¬à§à¦à¦¿à¦¯à¦¼à§‡ à¦¦à¦¿à¦¤à§‡ à¦¬à¦²à§‹\" à¦¬à¦¾à¦Ÿà¦¨ à¦¥à¦¾à¦•à¦¬à§‡à¥¤ à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦šà¦²à¦¾à¦° à¦¸à¦®à¦¯à¦¼ AI à¦¬à¦¾à¦Ÿà¦¨ à¦²à§à¦•à¦¾à¦¨à§‹ à¦¥à¦¾à¦•à§‡à¥¤</p>' +\n'<div class=\"notice\" style=\"margin-bottom:16px\">Status: ' + (d.aiKey ? '<b style=\"color:var(--ok)\">âœ“ API key à¦¦à§‡à¦“à¦¯à¦¼à¦¾ à¦†à¦›à§‡</b>' : '<b style=\"color:var(--bad)\">API key à¦¦à§‡à¦“à¦¯à¦¼à¦¾ à¦¹à¦¯à¦¼à¦¨à¦¿</b>') + ' Â· ' + (d.aiOn ? 'AI à¦šà¦¾à¦²à§' : 'AI à¦¬à¦¨à§à¦§') + '</div>' +\n'<label class=\"switch\"><input type=\"checkbox\" id=\"aiOn\"' + (d.aiOn ? ' checked' : '') + '> Student à¦¦à§‡à¦° à¦œà¦¨à§à¦¯ AI à¦šà¦¾à¦²à§ à¦°à¦¾à¦–à§‹</label>' +\n'<div style=\"margin-top:14px\"><label for=\"aiKey\">Gemini API key</label><div class=\"linkbox\"><input type=\"password\" id=\"aiKey\" placeholder=\"' + (d.aiKey ? 'â€¢â€¢â€¢â€¢â€¢â€¢â€¢â€¢ (à¦¨à¦¤à§à¦¨ key à¦¦à¦¿à¦²à§‡ à¦†à¦—à§‡à¦°à¦Ÿà¦¾ à¦¬à¦¦à¦²à§‡ à¦¯à¦¾à¦¬à§‡)' : 'AIzaâ€¦ à¦à¦–à¦¾à¦¨à§‡ paste à¦•à¦°à§à¦¨') + '\" autocomplete=\"off\"><button class=\"btn\" id=\"aiSave\">Save key</button>' + (d.aiKey ? '<button class=\"btn ghost\" id=\"aiTest\">Test</button><button class=\"btn danger\" id=\"aiDel\">Remove key</button>' : '') + '</div></div>' +\n'<div id=\"aiOut\"></div>' +\n'<details style=\"margin-top:18px\"><summary style=\"cursor:pointer;font-weight:700\">Key à¦•à§‹à¦¥à¦¾ à¦¥à§‡à¦•à§‡ à¦ªà¦¾à¦¬à§‹? (à¦«à§à¦°à¦¿)</summary><ol style=\"margin:10px 0 0;padding-left:20px\"><li><a href=\"https://aistudio.google.com/app/apikey\" target=\"_blank\" rel=\"noopener\">aistudio.google.com/app/apikey</a> à¦–à§à¦²à§à¦¨, Google account à¦¦à¦¿à¦¯à¦¼à§‡ à¦²à¦—à¦‡à¦¨ à¦•à¦°à§à¦¨</li><li><b>Create API key</b> à¦šà¦¾à¦ªà§à¦¨</li><li>Key à¦Ÿà¦¾ Copy à¦•à¦°à§‡ à¦‰à¦ªà¦°à§‡à¦° à¦¬à¦•à§à¦¸à§‡ Paste à¦•à¦°à§‡ <b>Save key</b> à¦šà¦¾à¦ªà§à¦¨, à¦¤à¦¾à¦°à¦ªà¦° <b>Test</b></li></ol><p class=\"small mute\">Key à¦•à¦¾à¦‰à¦•à§‡ à¦¦à§‡à¦¬à§‡à¦¨ à¦¨à¦¾à¥¤ à¦ªà§à¦°à¦¤à¦¿à¦Ÿà¦¿ student à§¬ à¦˜à¦£à§à¦Ÿà¦¾à¦¯à¦¼ à§ªà§¦à¦Ÿà¦¾, à¦†à¦° à¦ªà§à¦°à§‹ à¦¸à¦¾à¦‡à¦Ÿ à¦®à¦¿à¦²à§‡ à§¬à§¦à§¦à¦Ÿà¦¾ à¦ªà§à¦°à¦¶à§à¦¨ à¦•à¦°à¦¤à§‡ à¦ªà¦¾à¦°à¦¬à§‡à¥¤</p></details></div>';\nconst out = document.getElementById('aiOut');\nconst msg = (t, bad) => { out.innerHTML = '<p class=\"notice' + (bad ? ' err' : '') + '\" style=\"margin-top:12px;white-space:pre-wrap\">' + esc(t) + '</p>'; };\ndocument.getElementById('aiOn').onchange = async e => { try { await api('setAccess', PW, { aiOn: e.target.checked }); d.aiOn = e.target.checked; SITE.aiOn = d.aiOn && d.aiKey; toast(e.target.checked ? 'AI à¦šà¦¾à¦²à§' : 'AI à¦¬à¦¨à§à¦§'); paneAI(); } catch (er) { toast(er.message); } };\ndocument.getElementById('aiSave').onclick = async ev => {\nconst k = document.getElementById('aiKey').value.trim(); if (!k) return msg('à¦†à¦—à§‡ key paste à¦•à¦°à§à¦¨à¥¤', true);\nev.target.disabled = true;\ntry { await api('setAIKey', PW, k); d.aiKey = true; SITE.aiOn = d.aiOn; toast('Key saved âœ“'); paneAI(); document.getElementById('aiTest').click(); }\ncatch (er) { msg(er.message, true); ev.target.disabled = false; }\n};\nconst tb = document.getElementById('aiTest');\nif (tb) tb.onclick = async () => { msg('Testingâ€¦'); try { msg('âœ“ AI à¦•à¦¾à¦œ à¦•à¦°à¦›à§‡: ' + await api('testAI', PW)); } catch (er) { msg(er.message + '\\n\\nà¦¯à¦¦à¦¿ \"permission\" à¦¬à¦¾ \"authorize\" à¦²à§‡à¦–à¦¾ à¦†à¦¸à§‡: Apps Script à¦à¦¡à¦¿à¦Ÿà¦°à§‡ à¦‰à¦ªà¦°à§‡à¦° function à¦²à¦¿à¦¸à§à¦Ÿ à¦¥à§‡à¦•à§‡ \"authorize\" à¦¬à§‡à¦›à§‡ â–¶ Run à¦šà¦¾à¦ªà§à¦¨, à¦¤à¦¾à¦°à¦ªà¦° Allow à¦¦à¦¿à¦¨à¥¤', true); } };\nconst db = document.getElementById('aiDel');\nif (db) db.onclick = async () => { try { await api('setAIKey', PW, ''); d.aiKey = false; SITE.aiOn = false; toast('Key removed'); paneAI(); } catch (er) { toast(er.message); } };\n}\n\n/* ---------- celebration ---------- */\nfunction confetti() {\nif (matchMedia('(prefers-reduced-motion: reduce)').matches) return;\nconst box = document.createElement('div'); box.className = 'confetti'; box.setAttribute('aria-hidden', 'true');\nconst cols = ['#f2a516', '#e0482d', '#0f6e80', '#1d7a4c', '#5a36b5', '#2a4fb0'];\nbox.innerHTML = Array.from({ length: 90 }, () => '<i style=\"left:' + (Math.random() * 100) + '%;background:' + cols[Math.floor(Math.random() * cols.length)] + ';animation-delay:' + (Math.random() * .8).toFixed(2) + 's;animation-duration:' + (2.2 + Math.random() * 1.6).toFixed(2) + 's;transform:rotate(' + Math.floor(Math.random() * 360) + 'deg)\"></i>').join('');\ndocument.body.appendChild(box); setTimeout(() => box.remove(), 4500);\n}\n\n/* ---------- teacher info page ---------- */\nasync function teacherPage() {\nstopTimer(); await siteReady; paintNav('teacher');\nhero(esc(SITE.name || 'à¦¶à¦¿à¦•à§à¦·à¦•'), esc([SITE.role, SITE.org].filter(Boolean).join(' Â· ')) + (SITE.education ? '<br><span style=\"color:#ffd88a\">ðŸŽ“ ' + esc(SITE.education.split('\\n').filter(Boolean).join(' Â· ')) + '</span>' : ''), SITE.photo ? 'photo' : false);\napp.innerHTML = '<div class=\"lift\">' + (teacherAbout() || '<div class=\"card empty\">à¦¶à¦¿à¦•à§à¦·à¦•à§‡à¦° à¦¤à¦¥à§à¦¯ à¦à¦–à¦¨à§‹ à¦¦à§‡à¦“à¦¯à¦¼à¦¾ à¦¹à¦¯à¦¼à¦¨à¦¿à¥¤</div>').replace('<div class=\"sec\"><h2>à¦¶à¦¿à¦•à§à¦·à¦• à¦ªà¦°à¦¿à¦šà¦¿à¦¤à¦¿</h2></div>', '') + '</div>';\nwindow.scrollTo(0, 0);\n}\n\n/* ---------- PDF library + practice exams made from a PDF ---------- */\nconst pdfView = id => 'https://drive.google.com/file/d/' + encodeURIComponent(id) + '/view';\nconst fmtSize = b => b > 1048576 ? (b / 1048576).toFixed(1) + ' MB' : Math.max(1, Math.round(b / 1024)) + ' KB';\n\n/* ---------- ðŸ“¤ student's own PDF â†’ important questions ---------- */\nfunction myPdfCard() {\nif (!SITE.aiOn) return '';\nconst last = store.get('myPdfLast', null);\nreturn '<div class=\"card mypdf\"><div class=\"row\" style=\"justify-content:space-between;align-items:center;gap:10px\"><div><b>ðŸ“¤ PDF / à¦›à¦¬à¦¿ / à¦²à§‡à¦–à¦¾ à¦¦à¦¾à¦“, ' + aiName() + ' AI à¦—à§à¦°à§à¦¤à§à¦¬à¦ªà§‚à¦°à§à¦£ à¦Ÿà¦ªà¦¿à¦• à¦“ MCQ à¦¬à¦¾à¦¨à¦¾à¦¬à§‡</b><p class=\"small mute\" style=\"margin:2px 0 0\">à¦†à¦—à§‡ à¦†à¦¸à¦¬à§‡ à¦—à§à¦°à§à¦¤à§à¦¬à¦ªà§‚à¦°à§à¦£ à¦Ÿà¦ªà¦¿à¦• + à§§à§¦à¦Ÿà¦¾ MCQ, à¦¸à¦¾à¦¥à§‡ à¦¸à¦¾à¦¥à§‡ à¦ªà¦¿à¦›à¦¨à§‡ à¦¤à§ˆà¦°à¦¿ à¦¹à¦¬à§‡ à¦ªà§‚à¦°à§à¦£ à¦¨à¦®à§à¦¬à¦°à§‡à¦° à¦ªà§à¦°à¦¶à§à¦¨-à¦‰à¦¤à§à¦¤à¦°à¥¤ (à¦¸à¦°à§à¦¬à§‹à¦šà§à¦š à§§à§¦ MB)</p></div>' +\n(last ? '<button class=\"btn sm ghost\" id=\"mpLast\">ðŸ“Œ à¦†à¦—à§‡à¦°à¦Ÿà¦¾: ' + esc(String(last.d.title || '').slice(0, 24)) + '</button>' : '') + '</div>' +\n'<div class=\"row\" style=\"gap:8px;margin-top:10px;align-items:center\"><label class=\"btn\" style=\"margin:0\">ðŸ“Ž PDF / à¦¬à¦‡à¦¯à¦¼à§‡à¦° à¦›à¦¬à¦¿<input type=\"file\" id=\"mpF\" accept=\"application/pdf,.pdf,image/*\" hidden></label><span class=\"small\" id=\"mpN\">à¦•à§‹à¦¨à§‹ à¦«à¦¾à¦‡à¦² à¦¨à§‡à¦‡</span></div>' +\n'<textarea id=\"mpTxt\" rows=\"3\" placeholder=\"à¦…à¦¥à¦¬à¦¾ à¦à¦–à¦¾à¦¨à§‡ à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼à§‡à¦° à¦²à§‡à¦–à¦¾ paste à¦•à¦°à§‹â€¦\" style=\"margin-top:10px\"></textarea>' +\n'<input type=\"text\" id=\"mpFoc\" placeholder=\"(à¦à¦šà§à¦›à¦¿à¦•) à¦¶à§à¦§à§ à¦•à§‹à¦¨ à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼/à¦Ÿà¦ªà¦¿à¦• à¦¥à§‡à¦•à§‡? à¦¯à§‡à¦®à¦¨: à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼ à§©, Newton\\'s law\" style=\"margin-top:8px\">' +\n'<button class=\"btn warm\" id=\"mpGo\" style=\"margin-top:10px\" disabled>âš¡ à¦Ÿà¦ªà¦¿à¦• + MCQ à¦¬à¦¾à¦¨à¦¾à¦“</button><div id=\"mpOut\"></div></div>';\n}\nfunction wireMyPdf() {\nconst f = document.getElementById('mpF'); if (!f) return;\nconst go = document.getElementById('mpGo'), out = document.getElementById('mpOut'), tx = document.getElementById('mpTxt');\nlet file = null;\nconst ready = () => { go.disabled = !(file || tx.value.trim().length >= 30); };\nf.onchange = () => {\nfile = f.files[0] || null;\nif (file && file.size > 10 * 1024 * 1024) { toast('à¦«à¦¾à¦‡à¦²à¦Ÿà¦¿ à§§à§¦ MB à¦à¦° à¦¬à§‡à¦¶à¦¿à¥¤ à¦›à§‹à¦Ÿ PDF à¦¦à¦¾à¦“à¥¤'); file = null; }\ndocument.getElementById('mpN').textContent = file ? (/^image/.test(file.type) ? 'ðŸ–¼ ' : 'ðŸ“„ ') + file.name + ' Â· ' + (file.size / 1048576).toFixed(1) + ' MB' : 'à¦•à§‹à¦¨à§‹ à¦«à¦¾à¦‡à¦² à¦¨à§‡à¦‡';\nready();\n};\ntx.oninput = ready;\nconst last = document.getElementById('mpLast'); if (last) last.onclick = () => showMyPdf(out, store.get('myPdfLast', {}).d || {});\ngo.onclick = async () => {\nif (go.disabled) return;\nconst me = getMe(); go.disabled = true; const stop = ticker(go, 'âš¡ ' + aiName() + ' à¦ªà¦¡à¦¼à¦›à§‡â€¦');\nout.innerHTML = '<div class=\"skel\" style=\"margin-top:14px\"></div><div class=\"skel\"></div><div class=\"skel\" style=\"width:60%\"></div><p class=\"small mute\">à¦Ÿà¦ªà¦¿à¦• à¦†à¦° MCQ à¦•à¦¯à¦¼à§‡à¦• à¦¸à§‡à¦•à§‡à¦¨à§à¦¡à§‡à¦‡ à¦†à¦¸à¦¬à§‡à¥¤ à¦ªà§‡à¦œ à¦¬à¦¨à§à¦§ à¦•à¦°à§‹ à¦¨à¦¾à¥¤</p>';\nlet d = null, qaBox = null, qa = null, qaErr = '';\nconst fillQa = () => { if (!qaBox) return; if (qa) { d.important = qa.important; showImp(qaBox, d.important); try { store.set('myPdfLast', { d }); } catch (e) {} } else if (qaErr) qaBox.innerHTML = '<p class=\"small mute\">âš
ï¸ à¦ªà§à¦°à¦¶à§à¦¨-à¦‰à¦¤à§à¦¤à¦° à¦†à¦¨à¦¾ à¦¯à¦¾à¦¯à¦¼à¦¨à¦¿: ' + esc(qaErr) + '</p>'; };\ntry {\nconst b64 = file ? await new Promise((res, rej) => { const r = new FileReader(); r.onload = () => res(String(r.result)); r.onerror = () => rej(new Error('à¦«à¦¾à¦‡à¦² à¦ªà¦¡à¦¼à¦¾ à¦¯à¦¾à¦¯à¦¼à¦¨à¦¿')); r.readAsDataURL(file); }) : '';\nconst txt = file ? '' : tx.value.trim(), foc = document.getElementById('mpFoc').value.trim(), nm = file ? file.name : 'à¦†à¦®à¦¾à¦° à¦²à§‡à¦–à¦¾';\nconst pQa = api('studentPdfAI', b64, nm, foc, me.roll || '', me.token || '', 'qa', txt).then(r => { qa = r; fillQa(); }, e => { qaErr = e.message; fillQa(); });\nd = await api('studentPdfAI', b64, nm, foc, me.roll || '', me.token || '', 'quick', txt);\nif (qa) d.important = qa.important;\ntry { store.set('myPdfLast', { d }); } catch (e) {}\nqaBox = showMyPdf(out, d, !qa && !qaErr); fillQa(); markStudied();\nstop(); go.disabled = false; go.textContent = 'âš¡ à¦†à¦¬à¦¾à¦° à¦¬à¦¾à¦¨à¦¾à¦“';\nawait pQa;\nreturn;\n} catch (e) { out.innerHTML = '<p class=\"notice err\" style=\"margin-top:12px\">' + esc(e.message) + '</p>'; }\nstop(); go.disabled = false; go.textContent = 'âš¡ à¦†à¦¬à¦¾à¦° à¦¬à¦¾à¦¨à¦¾à¦“';\n};\n}\nfunction showImp(box, list) {\nbox.innerHTML = (list || []).length ? '<h4 style=\"margin:14px 0 6px\">â­ à¦—à§à¦°à§à¦¤à§à¦¬à¦ªà§‚à¦°à§à¦£ à¦ªà§à¦°à¦¶à§à¦¨ (à¦‰à¦¤à§à¦¤à¦° à¦¦à§‡à¦–à¦¤à§‡ à¦Ÿà§à¦¯à¦¾à¦ª à¦•à¦°à§‹)</h4>' + list.map((x, i) => '<details class=\"impq\"><summary><b>' + (i + 1) + '.</b> ' + esc(x.q) + (x.kind ? ' <span class=\"tag\">' + esc(x.kind) + '</span>' : '') + '</summary><div class=\"exp\" style=\"white-space:normal\">' + mdLite(x.a) + '</div></details>').join('') : '';\n}\nfunction showMyPdf(out, d, waitQa) {\nout.innerHTML = '<div style=\"margin-top:14px\"><h3>ðŸ“„ ' + esc(d.title || 'à¦¤à§‹à¦®à¦¾à¦° PDF') + '</h3>' + (d.summary ? '<div class=\"exp\" style=\"white-space:pre-wrap;margin:8px 0\">' + esc(d.summary) + '</div>' : '') +\n((d.topics || []).length ? '<h4 style=\"margin:14px 0 6px\">ðŸŽ¯ à¦—à§à¦°à§à¦¤à§à¦¬à¦ªà§‚à¦°à§à¦£ à¦Ÿà¦ªà¦¿à¦•</h4><div class=\"toplist\">' + d.topics.map((x, i) => '<div class=\"topi\"><b>' + (i + 1) + '. ' + esc(x.t) + '</b><span class=\"small\">' + esc(x.why) + '</span></div>').join('') + '</div>' : '') +\n((d.mcq || []).length ? '<div class=\"row\" style=\"gap:8px;margin-top:14px\"><button class=\"btn warm\" id=\"mpQ\">ðŸ“ ' + d.mcq.length + 'à¦Ÿà¦¾ MCQ à¦¦à¦¿à¦¯à¦¼à§‡ à¦ªà§à¦°à§à¦¯à¦¾à¦•à¦Ÿà¦¿à¦¸</button><button class=\"btn ghost\" id=\"mpPr\">ðŸ–¨ Print</button></div><div id=\"mpQuiz\" style=\"margin-top:12px\"></div>' : '') +\n'<div id=\"mpImp\">' + (waitQa ? '<h4 style=\"margin:14px 0 6px\">â­ à¦—à§à¦°à§à¦¤à§à¦¬à¦ªà§‚à¦°à§à¦£ à¦ªà§à¦°à¦¶à§à¦¨-à¦‰à¦¤à§à¦¤à¦°</h4><div class=\"typing\"><i></i><i></i><i></i><span class=\"small mute\" style=\"margin-left:6px\">à¦ªà§‚à¦°à§à¦£ à¦¨à¦®à§à¦¬à¦°à§‡à¦° à¦‰à¦¤à§à¦¤à¦° à¦¤à§ˆà¦°à¦¿ à¦¹à¦šà§à¦›à§‡â€¦</span></div>' : '') + '</div></div>';\nconst ib = out.querySelector('#mpImp'); if (!waitQa) showImp(ib, d.important);\nconst q = out.querySelector('#mpQ'); if (q) q.onclick = () => { const box = out.querySelector('#mpQuiz'); runSteps(box, d.mcq.map(m => ({ t: 'mcq', q: m.q, opts: m.opts, correct: m.correct, exp: m.exp })), 'ðŸ“ ' + (d.title || 'PDF') + ' Â· MCQ', () => {}); box.scrollIntoView({ behavior: 'smooth', block: 'start' }); };\nconst pr = out.querySelector('#mpPr'); if (pr) pr.onclick = () => { out.querySelectorAll('details').forEach(x => x.open = true); setTimeout(() => window.print(), 100); };\nout.scrollIntoView({ behavior: 'smooth', block: 'start' });\nreturn ib;\n}\n\nasync function pdfLibrary() {\nstopTimer(); await siteReady; paintNav('pdf');\nhero('ðŸ“š PDF à¦²à¦¾à¦‡à¦¬à§à¦°à§‡à¦°à¦¿', 'à¦¶à¦¿à¦•à§à¦·à¦•à§‡à¦° à¦¦à§‡à¦“à¦¯à¦¼à¦¾ à¦¨à§‹à¦Ÿ à¦“ à¦¬à¦‡ à¦ªà¦¡à¦¼à§‹, à¦¤à¦¾à¦°à¦ªà¦° à¦ªà§à¦°à¦¤à¦¿à¦Ÿà¦¿ PDF à¦¥à§‡à¦•à§‡ à¦¨à¦¿à¦œà§‡à¦° à¦®à¦¤à§‹ à¦¸à¦®à¦¯à¦¼ à¦¦à¦¿à¦¯à¦¼à§‡ à¦ªà§à¦°à§à¦¯à¦¾à¦•à¦Ÿà¦¿à¦¸ à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦¦à¦¾à¦“à¥¤', false);\napp.innerHTML = '<div class=\"lift\"><div class=\"card\"><div class=\"empty\">Loadingâ€¦</div></div></div>';\nlet pdfs;\nif (!F().pdfOn) { app.innerHTML = '<div class=\"lift card empty\">PDF à¦¸à§‡à¦•à¦¶à¦¨ à¦à¦–à¦¨ à¦¬à¦¨à§à¦§ à¦†à¦›à§‡à¥¤</div>'; return; }\nconst cachedP = store.get('pdfs', null), keep = l => l.filter(p => secOn(secKey(p.section)));\nconst freshP = api('listPdfs').then(l => { store.set('pdfs', l); return l; });\nif (cachedP) { pdfs = keep(cachedP); freshP.then(l => { if (NAV_ON === 'pdf' && JSON.stringify(l) !== JSON.stringify(cachedP) && document.getElementById('pq') && !document.getElementById('pq').value && !(document.getElementById('mpF') && document.getElementById('mpF').files.length) && !(document.getElementById('mpOut') && document.getElementById('mpOut').innerHTML)) pdfLibrary(); }).catch(() => {}); }\nelse { try { pdfs = keep(await freshP); } catch (e) { app.innerHTML = '<div class=\"lift notice err\">' + esc(e.message) + '</div>'; return; } }\nlet sel = store.get('psect', 'all'), sub = store.get('psub', 'all');\nlet qq = '';\napp.innerHTML = '<div class=\"lift\">' + myPdfCard() + '<div class=\"sects\" id=\"psects\"></div><div class=\"subs\" id=\"psubs\"></div><input type=\"search\" id=\"pq\" placeholder=\"ðŸ” PDF à¦–à§à¦à¦œà§‹ (à¦¨à¦¾à¦® à¦²à¦¿à¦–à§‹)â€¦\" style=\"margin-bottom:16px\"><div id=\"pbox\"></div></div>';\ndocument.getElementById('pq').oninput = e => { qq = e.target.value.trim().toLowerCase(); draw(); };\nwireMyPdf();\nconst draw = () => {\nconst counts = {}; pdfs.forEach(p => { const k = secKey(p.section); counts[k] = (counts[k] || 0) + 1; });\nif (sel !== 'all' && !SECTIONS.some(([k]) => k === sel)) sel = 'all';\ndocument.getElementById('psects').innerHTML = [['all', 'ðŸ“š', 'à¦¸à¦¬ PDF', pdfs.length]].concat(SECTIONS.filter(([k]) => secOn(k) && (k !== 'other' || counts.other)).map(([k, ic, l]) => [k, ic, l, counts[k] || 0]))\n.map(([k, ic, l, n]) => '<button class=\"sect sect-' + k + (sel === k ? ' on' : '') + '\" data-sec=\"' + k + '\"><i>' + ic + '</i><span><b>' + l + '</b><small>' + n + ' à¦Ÿà¦¿ PDF</small></span></button>').join('');\nconst inSec = pdfs.filter(p => sel === 'all' || secKey(p.section) === sel);\nconst sc = {}; inSec.forEach(p => { let k = subKey(p.subj); if (!secSubs(sel).includes(k)) k = 'other'; sc[k] = (sc[k] || 0) + 1; });\nif (sub !== 'all' && !sc[sub]) sub = 'all';\ndocument.getElementById('psubs').innerHTML = '<span class=\"subs-h\">' + (sel === 'all' ? 'à¦¬à¦¿à¦·à¦¯à¦¼:' : esc(secLabel(sel)) + ' â€º à¦¬à¦¿à¦·à¦¯à¦¼:') + '</span>' + [['all', 'âœ¨', 'à¦¸à¦¬ à¦¬à¦¿à¦·à¦¯à¦¼', inSec.length]].concat(SUBJECTS.filter(([k]) => secSubs(sel).includes(k) && (k !== 'other' || sc.other) && (sel !== 'all' || sc[k])).map(([k, ic, l]) => [k, ic, l, sc[k] || 0]))\n.map(([k, ic, l, n]) => '<button class=\"subc sub-' + k + (sub === k ? ' on' : '') + '\" data-sub=\"' + k + '\"' + (n ? '' : ' disabled') + '>' + ic + ' ' + l + ' <small>' + n + '</small></button>').join('');\nconst list = inSec.filter(p => { let k = subKey(p.subj); if (!secSubs(sel).includes(k)) k = 'other'; return (sub === 'all' || k === sub) && (!qq || String(p.title).toLowerCase().includes(qq)); });\ndocument.getElementById('pbox').innerHTML = list.length ? (sub === 'all' ? groupBySubject(list, p => '<div class=\"card pdf-card\"><div class=\"pdf-ic\">PDF</div><div class=\"row\" style=\"gap:6px\"><span class=\"tag sect-' + secKey(p.section) + '\">' + esc(secLabel(p.section)) + '</span><span class=\"tag sub-' + subKey(p.subj) + '\">' + esc(subLabel(p.subj)) + '</span></div><h3>' + esc(p.title) + '</h3>' +\n'<div class=\"meta\"><span>ðŸ“„ ' + fmtSize(p.size) + '</span><span>' + (p.qcount ? 'â“ ' + p.qcount + ' à¦Ÿà¦¿ à¦ªà§à¦°à§à¦¯à¦¾à¦•à¦Ÿà¦¿à¦¸ à¦ªà§à¦°à¦¶à§à¦¨' : '<span class=\"mute\">à¦ªà§à¦°à¦¶à§à¦¨ à¦à¦–à¦¨à§‹ à¦¤à§ˆà¦°à¦¿ à¦¹à¦¯à¦¼à¦¨à¦¿</span>') + '</span></div>' +\n'<div class=\"row\"><a class=\"btn ghost sm\" href=\"' + pdfView(p.fileId) + '\" target=\"_blank\" rel=\"noopener\">ðŸ“– PDF à¦ªà¦¡à¦¼à§‹</a>' + (p.qcount ? '<button class=\"btn sm\" data-prac=\"' + esc(p.id) + '\">ðŸ“ à¦ªà§à¦°à§à¦¯à¦¾à¦•à¦Ÿà¦¿à¦¸ à¦ªà¦°à§€à¦•à§à¦·à¦¾</button>' + (SITE.aiOn && F().stuGen && p.qcount < 60 ? '<button class=\"btn sm ghost\" data-smore=\"' + esc(p.id) + '\">âž• à¦†à¦°à§‹ à§§à§¦à¦Ÿà¦¾ à¦ªà§à¦°à¦¶à§à¦¨</button>' : '') : SITE.aiOn && F().stuGen ? '<button class=\"btn sm warm\" data-sgen=\"' + esc(p.id) + '\">ðŸ¤– AI à¦¦à¦¿à¦¯à¦¼à§‡ à¦ªà§à¦°à¦¶à§à¦¨ à¦¬à¦¾à¦¨à¦¿à¦¯à¦¼à§‡ à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦¦à¦¾à¦“</button>' : '') + '</div></div>') : groupByChapter(list, examChap, p => '<div class=\"card pdf-card\"><div class=\"pdf-ic\">PDF</div><div class=\"row\" style=\"gap:6px\"><span class=\"tag sect-' + secKey(p.section) + '\">' + esc(secLabel(p.section)) + '</span><span class=\"tag sub-' + subKey(p.subj) + '\">' + esc(subLabel(p.subj)) + '</span></div><h3>' + esc(p.title) + '</h3>' +\n'<div class=\"meta\"><span>ðŸ“„ ' + fmtSize(p.size) + '</span><span>' + (p.qcount ? 'â“ ' + p.qcount + ' à¦Ÿà¦¿ à¦ªà§à¦°à§à¦¯à¦¾à¦•à¦Ÿà¦¿à¦¸ à¦ªà§à¦°à¦¶à§à¦¨' : '<span class=\"mute\">à¦ªà§à¦°à¦¶à§à¦¨ à¦à¦–à¦¨à§‹ à¦¤à§ˆà¦°à¦¿ à¦¹à¦¯à¦¼à¦¨à¦¿</span>') + '</span></div>' +\n'<div class=\"row\"><a class=\"btn ghost sm\" href=\"' + pdfView(p.fileId) + '\" target=\"_blank\" rel=\"noopener\">ðŸ“– PDF à¦ªà¦¡à¦¼à§‹</a>' + (p.qcount ? '<button class=\"btn sm\" data-prac=\"' + esc(p.id) + '\">ðŸ“ à¦ªà§à¦°à§à¦¯à¦¾à¦•à¦Ÿà¦¿à¦¸ à¦ªà¦°à§€à¦•à§à¦·à¦¾</button>' + (SITE.aiOn && F().stuGen && p.qcount < 60 ? '<button class=\"btn sm ghost\" data-smore=\"' + esc(p.id) + '\">âž• à¦†à¦°à§‹ à§§à§¦à¦Ÿà¦¾ à¦ªà§à¦°à¦¶à§à¦¨</button>' : '') : SITE.aiOn && F().stuGen ? '<button class=\"btn sm warm\" data-sgen=\"' + esc(p.id) + '\">ðŸ¤– AI à¦¦à¦¿à¦¯à¦¼à§‡ à¦ªà§à¦°à¦¶à§à¦¨ à¦¬à¦¾à¦¨à¦¿à¦¯à¦¼à§‡ à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦¦à¦¾à¦“</button>' : '') + '</div></div>'))\n: '<div class=\"card empty\">' + (pdfs.length ? 'à¦à¦‡ à¦¸à§‡à¦•à¦¶à¦¨/à¦¬à¦¿à¦·à¦¯à¦¼à§‡ à¦à¦–à¦¨à§‹ à¦•à§‹à¦¨à§‹ PDF à¦¨à§‡à¦‡à¥¤' : 'à¦¶à¦¿à¦•à§à¦·à¦• à¦à¦–à¦¨à§‹ à¦•à§‹à¦¨à§‹ PDF à¦¦à§‡à¦¨à¦¨à¦¿à¥¤') + '</div>';\n};\ndraw();\ndocument.getElementById('psects').onclick = e => { const b = e.target.closest('[data-sec]'); if (b) { sel = b.dataset.sec; sub = 'all'; store.set('psect', sel); store.set('psub', sub); draw(); } };\ndocument.getElementById('psubs').onclick = e => { const b = e.target.closest('[data-sub]'); if (b) { sub = b.dataset.sub; store.set('psub', sub); draw(); } };\ndocument.getElementById('pbox').onclick = async e => {\nconst b = e.target.closest('[data-prac]'); if (b) { PRAC_FROM = 'pdf'; return practiceSetup(pdfs.find(p => p.id === b.dataset.prac)); }\nconst g = e.target.closest('[data-sgen], [data-smore]'); if (!g) return;\nconst more = !!g.dataset.smore, p = pdfs.find(x => x.id === (g.dataset.sgen || g.dataset.smore)), me = getMe(), before = p.qcount || 0;\ng.disabled = true; const stop = ticker(g, 'â³ AI à¦ªà§à¦°à¦¶à§à¦¨ à¦¬à¦¾à¦¨à¦¾à¦šà§à¦›à§‡â€¦');\ntry { const r = await api('genPdfForStudent', p.id, me.roll || '', me.token || '', more); stop(); p.qcount = r.total; toast(more ? 'âœ“ à¦¨à¦¤à§à¦¨ ' + (r.total - before) + ' à¦Ÿà¦¾ à¦ªà§à¦°à¦¶à§à¦¨, à¦®à§‹à¦Ÿ ' + r.total : 'âœ“ ' + r.total + ' à¦Ÿà¦¾ à¦ªà§à¦°à¦¶à§à¦¨ à¦¤à§ˆà¦°à¦¿'); draw(); practiceSetup(p); }\ncatch (er) { stop(); toast(er.message); g.disabled = false; g.textContent = 'ðŸ¤– à¦†à¦¬à¦¾à¦° à¦šà§‡à¦·à§à¦Ÿà¦¾ à¦•à¦°à§‹'; }\n};\nwindow.scrollTo(0, 0);\n}\n\nfunction practiceSetup(p, pre) {\nconst me = getMe();\nconst n = p.qcount, opts = [10, 20, 30, 50].filter(x => x < n).concat([n]);\nconst m = modal('<h3>ðŸ“ à¦ªà§à¦°à§à¦¯à¦¾à¦•à¦Ÿà¦¿à¦¸: ' + esc(p.title) + '</h3><p class=\"mute small\" style=\"margin:4px 0 14px\">à¦ªà§à¦°à¦¶à§à¦¨à¦—à§à¦²à§‹ à¦à¦²à§‹à¦®à§‡à¦²à§‹ (random) à¦­à¦¾à¦¬à§‡ à¦†à¦¸à¦¬à§‡à¥¤ à¦à¦Ÿà¦¾ à¦¶à§à¦§à§ à¦¤à§‹à¦®à¦¾à¦° à¦ªà§à¦°à§à¦¯à¦¾à¦•à¦Ÿà¦¿à¦¸, à¦¶à¦¿à¦•à§à¦·à¦•à§‡à¦° à¦°à§‡à¦œà¦¾à¦²à§à¦Ÿà§‡ à¦¯à¦¾à¦¬à§‡ à¦¨à¦¾à¥¤</p>' +\n(me.name ? '' : '<label for=\"prN\">à¦¤à§‹à¦®à¦¾à¦° à¦¨à¦¾à¦®</label><input type=\"text\" id=\"prN\" placeholder=\"à¦¨à¦¾à¦®\" style=\"margin-bottom:12px\">') +\n'<label>à¦•à¦¯à¦¼à¦Ÿà¦¾ à¦ªà§à¦°à¦¶à§à¦¨?</label><div class=\"row\" style=\"gap:8px;margin-bottom:14px\" id=\"prC\">' + opts.map((x, i) => '<button class=\"subc' + (i === Math.min(1, opts.length - 1) ? ' on' : '') + '\" data-n=\"' + x + '\">' + (x === n ? 'à¦¸à¦¬ (' + x + ')' : x) + '</button>').join('') + '</div>' +\n'<label for=\"prT\">à¦¸à¦®à¦¯à¦¼ (à¦®à¦¿à¦¨à¦¿à¦Ÿ) Â· à¦¨à¦¿à¦œà§‡à¦° à¦®à¦¤à§‹ à¦¸à§‡à¦Ÿ à¦•à¦°à§‹</label><div class=\"row\" style=\"gap:8px\"><input type=\"number\" id=\"prT\" min=\"0\" value=\"10\" style=\"max-width:120px\"><span class=\"small mute\">0 = à¦¸à¦®à¦¯à¦¼à§‡à¦° à¦¸à§€à¦®à¦¾ à¦¨à§‡à¦‡</span></div>' +\n'<label class=\"switch\" style=\"margin-top:8px\"><input type=\"checkbox\" id=\"prL\" checked> ðŸ”’ à¦à¦•à¦¬à¦¾à¦° à¦Ÿà¦¿à¦• à¦¦à¦¿à¦²à§‡ à¦¬à¦¦à¦²à¦¾à¦¨à§‹ à¦¯à¦¾à¦¬à§‡ à¦¨à¦¾</label>' +\n'<label class=\"switch\" style=\"margin-top:6px\"><input type=\"checkbox\" id=\"prNg\"> âž– à¦­à§à¦² à¦‰à¦¤à§à¦¤à¦°à§‡ à§¦.à§¨à§« à¦¨à¦®à§à¦¬à¦° à¦•à¦¾à¦Ÿà¦¾ à¦¯à¦¾à¦¬à§‡ (à¦­à¦°à§à¦¤à¦¿ à¦ªà¦°à§€à¦•à§à¦·à¦¾à¦° à¦®à¦¤à§‹)</label>' +\n'<div class=\"row\" style=\"margin-top:16px\"><button class=\"btn\" id=\"go\">à¦¶à§à¦°à§ à¦•à¦°à§‹</button><button class=\"btn ghost\" id=\"no\">Cancel</button></div>' +\n(SITE.aiOn && F().stuGen && !pre ? '<div class=\"focusbox\"><b>ðŸŽ¯ à¦¨à¦¿à¦°à§à¦¦à¦¿à¦·à§à¦Ÿ à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼ / à¦Ÿà¦ªà¦¿à¦• / à¦ªà§ƒà¦·à§à¦
à¦¾ à¦¥à§‡à¦•à§‡ à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦¦à¦¿à¦¤à§‡ à¦šà¦¾à¦“?</b><p class=\"small mute\" style=\"margin:2px 0 8px\">à¦²à§‡à¦–à§‹ à¦•à§‹à¦¨ à¦…à¦‚à¦¶ à¦¥à§‡à¦•à§‡ à¦šà¦¾à¦“, AI PDF à¦à¦° à¦ à¦…à¦‚à¦¶ à¦¥à§‡à¦•à§‡ à§§à§¦à¦Ÿà¦¾ à¦¨à¦¤à§à¦¨ à¦ªà§à¦°à¦¶à§à¦¨ à¦¬à¦¾à¦¨à¦¿à¦¯à¦¼à§‡ à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦¨à§‡à¦¬à§‡à¥¤</p><div class=\"linkbox\"><input type=\"text\" id=\"prF\" placeholder=\"à¦¯à§‡à¦®à¦¨: à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼ à§© / Newton\\'s laws / à¦ªà§ƒà¦·à§à¦
à¦¾ à§§à§¦-à§¨à§¦\"><button class=\"btn warm\" id=\"prFgo\">AI à¦ªà§à¦°à¦¶à§à¦¨</button></div></div>' : ''));\nlet data = pre || null;\nlet cnt = Math.min(opts[Math.min(1, opts.length - 1)], n);\nconst setT = () => { m.querySelector('#prT').value = Math.max(1, Math.round(cnt * 0.75)); };\nsetT();\nm.querySelector('#prC').onclick = e => { const b = e.target.closest('[data-n]'); if (!b) return; cnt = +b.dataset.n; m.querySelectorAll('[data-n]').forEach(x => x.classList.toggle('on', x === b)); setT(); };\nm.querySelector('#no').onclick = closeModal;\nconst fg = m.querySelector('#prFgo');\nif (fg) fg.onclick = async () => {\nconst focus = m.querySelector('#prF').value.trim(); if (!focus) { toast('à¦•à§‹à¦¨ à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼/à¦Ÿà¦ªà¦¿à¦• à¦¥à§‡à¦•à§‡ à¦šà¦¾à¦“ à¦²à§‡à¦–à§‹'); m.querySelector('#prF').focus(); return; }\nfg.disabled = true; m.querySelector('#go').disabled = true; const stop = ticker(fg, 'â³');\ntry {\nconst r = await api('genPdfForStudent', p.id, me.roll || '', me.token || '', false, focus); stop();\nif (!r.fresh || !r.fresh.length) throw new Error('AI à¦ à¦…à¦‚à¦¶ à¦¥à§‡à¦•à§‡ à¦ªà§à¦°à¦¶à§à¦¨ à¦¬à¦¾à¦¨à¦¾à¦¤à§‡ à¦ªà¦¾à¦°à§‡à¦¨à¦¿à¥¤ à¦…à¦¨à§à¦¯à¦­à¦¾à¦¬à§‡ à¦²à§‡à¦–à§‹à¥¤');\np.qcount = r.total; data = { questions: r.fresh }; cnt = r.fresh.length; m.querySelector('#prT').value = Math.max(1, Math.round(cnt * 0.75));\nm.querySelector('#go').disabled = false; m.querySelector('#go').click();\n} catch (e) { stop(); toast(e.message); fg.disabled = false; fg.textContent = 'AI à¦ªà§à¦°à¦¶à§à¦¨'; m.querySelector('#go').disabled = false; }\n};\nm.querySelector('#go').onclick = async ev => {\nconst name = me.name || (m.querySelector('#prN') && m.querySelector('#prN').value.trim()) || 'Student';\nconst minutes = Math.max(0, Number(m.querySelector('#prT').value) || 0), lock = m.querySelector('#prL').checked, neg = m.querySelector('#prNg').checked ? 0.25 : 0;\nev.target.disabled = true;\nif (!data) { try { data = await api('getPdfQuestions', p.id); } catch (e) { toast(e.message); ev.target.disabled = false; return; } }\ncloseModal();\nconst run = () => {\nconst pool = data.questions.slice();\nfor (let i = pool.length - 1; i > 0; i--) { const j = Math.floor(Math.random() * (i + 1)); [pool[i], pool[j]] = [pool[j], pool[i]]; }\nconst qs = pool.slice(0, cnt);\nconst ex = { id: 'pdf_' + p.id + '_' + Date.now(), title: p.title + ' Â· à¦ªà§à¦°à§à¦¯à¦¾à¦•à¦Ÿà¦¿à¦¸', minutes, lock, shuffle: true, neg, questions: qs.map(q => ({ q: q.q, opts: q.opts, type: 'mcq', marks: 1 })), practice: run };\ntakeExam(ex.id, name, me.roll || 'practice', { ex, grade: ans => {\nlet sc = 0, bad = 0; const review = qs.map((q, k) => { const a = ans[k] == null ? -1 : Number(ans[k]); if (a === q.correct) sc++; else if (a >= 0) bad++; return { q: q.q, opts: q.opts, type: 'mcq', marks: 1, correct: q.correct, chosen: a, exp: q.exp || '' }; });\nsc = Math.max(0, Math.round((sc - bad * neg) * 100) / 100);\nconst wrong = qs.filter((q, k) => (ans[k] == null ? -1 : Number(ans[k])) !== q.correct);\nex.retry = wrong.length ? () => practiceSetup(Object.assign({}, p, { id: p.id + '_w', title: String(p.title).replace(/ Â· à¦­à§à¦²à¦—à§à¦²à§‹$/, '') + ' Â· à¦­à§à¦²à¦—à§à¦²à§‹', qcount: wrong.length }), { questions: wrong }) : null;\nconst percent = qs.length ? Math.round(sc * 1000 / qs.length) / 10 : 0;\nconst hist = store.get('prac', []); hist.unshift({ title: p.title, score: sc, total: qs.length, percent, time: Date.now(), subj: p.subj || '', section: p.section || '', pid: p.id }); store.set('prac', hist.slice(0, 50));\nreturn { submitted: true, score: sc, total: qs.length, percent, pending: false, neg, review };\n} });\n};\nrun();\n};\n}\n\n/* ================= ðŸ—‚ QUESTION BANK ================= */\nconst QB_BOARDS = ['à¦¢à¦¾à¦•à¦¾', 'à¦°à¦¾à¦œà¦¶à¦¾à¦¹à§€', 'à¦•à§à¦®à¦¿à¦²à§à¦²à¦¾', 'à¦¯à¦¶à§‹à¦°', 'à¦šà¦Ÿà§à¦Ÿà¦—à§à¦°à¦¾à¦®', 'à¦¬à¦°à¦¿à¦¶à¦¾à¦²', 'à¦¸à¦¿à¦²à§‡à¦Ÿ', 'à¦¦à¦¿à¦¨à¦¾à¦œà¦ªà§à¦°', 'à¦®à¦¯à¦¼à¦®à¦¨à¦¸à¦¿à¦‚à¦¹', 'à¦®à¦¾à¦¦à§à¦°à¦¾à¦¸à¦¾', 'à¦¸à¦•à¦² à¦¬à§‹à¦°à§à¦¡', 'à¦¢à¦¾à¦¬à¦¿ (DU)', 'BUET', 'à¦®à§‡à¦¡à¦¿à¦•à§‡à¦²', 'à¦—à§à¦šà§à¦›', 'à¦®à¦¡à§‡à¦² à¦Ÿà§‡à¦¸à§à¦Ÿ'];\nconst QB_SRC = { teacher: 'ðŸ‘¨â€ðŸ« à¦¶à¦¿à¦•à§à¦·à¦•', pdf: 'ðŸ“š PDF', ai: 'ðŸ¤– AI', book: 'ðŸ“– à¦¬à¦‡' };\nconst qbChLabel = c => c === '0' ? 'ðŸ“š à¦ªà§à¦°à§‹ à¦¬à¦¿à¦·à¦¯à¦¼' : c ? 'à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼ ' + bnNum(c) : 'à¦…à¦¨à§à¦¯à¦¾à¦¨à§à¦¯';\nasync function qbankPage() {\nstopTimer(); await siteReady; paintNav('qbank');\nhero('ðŸ—‚ à¦ªà§à¦°à¦¶à§à¦¨ à¦¬à§à¦¯à¦¾à¦‚à¦•', 'à¦¸à§‡à¦•à¦¶à¦¨ â†’ à¦¬à¦¿à¦·à¦¯à¦¼ â†’ à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼ à¦…à¦¨à§à¦¯à¦¾à¦¯à¦¼à§€ à¦¸à¦¬ à¦ªà§à¦°à¦¶à§à¦¨ à¦à¦• à¦œà¦¾à¦¯à¦¼à¦—à¦¾à¦¯à¦¼à¥¤ à¦‰à¦¤à§à¦¤à¦° à¦¬à¦¾à¦›à¦¾à¦‡ à¦•à¦°à¦²à§‡à¦‡ à¦¸à¦
à¦¿à¦• à¦•à¦¿à¦¨à¦¾ à¦†à¦° à¦¬à§à¦¯à¦¾à¦–à§à¦¯à¦¾ à¦¦à§‡à¦–à¦¬à§‡, à¦šà¦¾à¦‡à¦²à§‡ à¦à¦—à§à¦²à§‹ à¦¦à¦¿à¦¯à¦¼à§‡ à¦ªà¦°à§€à¦•à§à¦·à¦¾à¦“ à¦¦à¦¿à¦¤à§‡ à¦ªà¦¾à¦°à¦¬à§‡à¥¤', false);\nif (!F().qbOn) { app.innerHTML = '<div class=\"lift card empty\">à¦ªà§à¦°à¦¶à§à¦¨ à¦¬à§à¦¯à¦¾à¦‚à¦• à¦à¦–à¦¨ à¦¬à¦¨à§à¦§ à¦†à¦›à§‡à¥¤</div>'; return; }\nconst me = getMe();\nlet counts = store.get('qbc', null);\nconst freshC = api('qbCounts').then(c => { store.set('qbc', c); return c; });\nif (!counts) { app.innerHTML = '<div class=\"lift\"><div class=\"card\"><div class=\"skel\"></div><div class=\"skel\"></div></div></div>'; try { counts = await freshC; } catch (e) { app.innerHTML = '<div class=\"lift notice err\">' + esc(e.message) + '</div>'; return; } }\nelse freshC.then(c => { if (NAV_ON === 'qbank' && JSON.stringify(c) !== JSON.stringify(counts)) { counts = c; drawTop(); if (sub) load(); } }).catch(() => {});\nlet sel = store.get('qbsec', null) || classSection(me.cls) || 'ssc', sub = store.get('qbsub', '');\nif (sub && !secSubs(sel).includes(sub)) sub = '';\nlet list = [], chf = 'all', board = '', year = '', srcF = '', q = '', marks = new Set(store.get('qbmark', [])), onlyMark = false, shown = 20;\napp.innerHTML = '<div class=\"lift\"><div class=\"sects\" id=\"qsects\"></div><div class=\"subs\" id=\"qsubs\"></div><div id=\"qtools\"></div><div id=\"qlist\"></div></div>';\nconst cnt = (sec, sb) => Object.keys(counts || {}).reduce((a, k) => { const [x, y] = k.split('|'); return a + ((!sec || secKey(x) === sec) && (!sb || subKey(y) === sb) ? counts[k] : 0); }, 0);\nconst drawTop = () => {\ndocument.getElementById('qsects').innerHTML = SECTIONS.filter(([k]) => secOn(k) && (k !== 'other' || cnt('other'))).map(([k, ic, l]) => '<button class=\"sect sect-' + k + (sel === k ? ' on' : '') + '\" data-sec=\"' + k + '\"><i>' + ic + '</i><span><b>' + l + ' à¦ªà§à¦°à¦¶à§à¦¨ à¦¬à§à¦¯à¦¾à¦‚à¦•</b><small>' + cnt(k) + ' à¦Ÿà¦¿ à¦ªà§à¦°à¦¶à§à¦¨</small></span></button>').join('');\nconst subs = secSubs(sel).filter(k => k !== 'other' || cnt(sel, 'other'));\ndocument.getElementById('qsubs').innerHTML = '<span class=\"subs-h\">' + esc(secLabel(sel)) + ' â€º à¦¬à¦¿à¦·à¦¯à¦¼:</span>' + subs.map(k => { const r = SUBJECTS.find(x => x[0] === k), n = cnt(sel, k); return '<button class=\"subc sub-' + k + (sub === k ? ' on' : '') + '\" data-sub=\"' + k + '\"' + (n ? '' : ' disabled') + '>' + r[1] + ' ' + r[2] + ' <small>' + n + '</small></button>'; }).join('');\n};\nconst filtered = () => list.filter(x => (chf === 'all' || (x.ch || 'x') === chf) && (!board || x.board === board) && (!year || x.year === year) && (!srcF || x.src === srcF) && (!onlyMark || marks.has(x.id)) && (!q || (x.q + ' ' + x.opts.join(' ')).toLowerCase().includes(q)));\nconst drawTools = () => {\nconst chs = {}; list.forEach(x => { const k = x.ch || 'x'; chs[k] = (chs[k] || 0) + 1; });\nconst ck = Object.keys(chs).sort((a, b) => (a === 'x') - (b === 'x') || +a - +b);\nconst boards = [...new Set(list.map(x => x.board).filter(Boolean))], years = [...new Set(list.map(x => x.year).filter(Boolean))].sort().reverse(), srcs = [...new Set(list.map(x => x.src))];\ndocument.getElementById('qtools').innerHTML = !sub ? '<div class=\"sec\"><h2>' + esc(secLabel(sel)) + ' à¦ªà§à¦°à¦¶à§à¦¨ à¦¬à§à¦¯à¦¾à¦‚à¦• Â· à¦¬à¦¿à¦·à¦¯à¦¼ à¦¬à¦¾à¦›à¦¾à¦‡ à¦•à¦°à§‹</h2></div><div class=\"qbsubs\">' + secSubs(sel).filter(k => k !== 'other' || cnt(sel, 'other')).map(k => { const r = SUBJECTS.find(x => x[0] === k), n = cnt(sel, k); return '<button class=\"qbsub sub-' + k + '\" data-sub=\"' + k + '\"' + (n ? '' : ' disabled') + '><i>' + r[1] + '</i><b>' + esc(r[2]) + '</b><small>' + (n ? n + ' à¦Ÿà¦¿ à¦ªà§à¦°à¦¶à§à¦¨' : 'à¦¶à§€à¦˜à§à¦°à¦‡ à¦†à¦¸à¦›à§‡') + '</small></button>'; }).join('') + '</div>' : '<div class=\"card qbtools\">' +\n(ck.length > 1 || (ck.length === 1 && ck[0] !== 'x') ? '<div class=\"row\" style=\"gap:6px;margin-bottom:10px\" id=\"qch\"><span class=\"subs-h\">à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼:</span><button class=\"subc' + (chf === 'all' ? ' on' : '') + '\" data-ch=\"all\">à¦¸à¦¬ <small>' + list.length + '</small></button>' + ck.map(k => '<button class=\"subc' + (chf === k ? ' on' : '') + '\" data-ch=\"' + k + '\">' + qbChLabel(k === 'x' ? '' : k) + ' <small>' + chs[k] + '</small></button>').join('') + '</div>' : '') +\n'<div class=\"qbf\"><input type=\"search\" id=\"qq\" placeholder=\"ðŸ” à¦ªà§à¦°à¦¶à§à¦¨ à¦–à§à¦à¦œà§‹â€¦\" value=\"' + esc(q) + '\">' +\n(boards.length ? '<select id=\"qbd\"><option value=\"\">à¦¸à¦¬ à¦¬à§‹à¦°à§à¦¡/à¦¬à¦¿à¦¶à§à¦¬à¦¬à¦¿à¦¦à§à¦¯à¦¾à¦²à¦¯à¦¼</option>' + boards.map(b => '<option' + (b === board ? ' selected' : '') + '>' + esc(b) + '</option>').join('') + '</select>' : '') +\n(years.length ? '<select id=\"qyr\"><option value=\"\">à¦¸à¦¬ à¦¸à¦¾à¦²</option>' + years.map(y => '<option' + (y === year ? ' selected' : '') + '>' + esc(y) + '</option>').join('') + '</select>' : '') +\n(srcs.length > 1 ? '<select id=\"qsrc\"><option value=\"\">à¦¸à¦¬ à¦‰à§Žà¦¸</option>' + srcs.map(x => '<option value=\"' + x + '\"' + (x === srcF ? ' selected' : '') + '>' + (QB_SRC[x] || x) + '</option>').join('') + '</select>' : '') +\n'<label class=\"switch\" style=\"margin:0\"><input type=\"checkbox\" id=\"qmk\"' + (onlyMark ? ' checked' : '') + '> ðŸ”– à¦¶à§à¦§à§ à¦¸à§‡à¦­ à¦•à¦°à¦¾</label></div>' +\n'<div class=\"row\" style=\"justify-content:space-between;align-items:center;margin-top:10px;gap:8px\"><span class=\"small\" id=\"qn\"></span><button class=\"btn warm\" id=\"qex\">ðŸ“ à¦à¦—à§à¦²à§‹ à¦¦à¦¿à¦¯à¦¼à§‡ à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦¦à¦¾à¦“</button></div></div>';\nconst w = id => document.getElementById(id);\nif (w('qch')) w('qch').onclick = e => { const b = e.target.closest('[data-ch]'); if (b) { chf = b.dataset.ch; shown = 20; drawTools(); drawList(); } };\nif (w('qq')) w('qq').oninput = e => { q = e.target.value.trim().toLowerCase(); shown = 20; drawList(); };\nif (w('qbd')) w('qbd').onchange = e => { board = e.target.value; shown = 20; drawList(); };\nif (w('qyr')) w('qyr').onchange = e => { year = e.target.value; shown = 20; drawList(); };\nif (w('qsrc')) w('qsrc').onchange = e => { srcF = e.target.value; shown = 20; drawList(); };\nif (w('qmk')) w('qmk').onchange = e => { onlyMark = e.target.checked; shown = 20; drawList(); };\nif (w('qex')) w('qex').onclick = () => { const f = filtered(); if (!f.length) return toast('à¦•à§‹à¦¨à§‹ à¦ªà§à¦°à¦¶à§à¦¨ à¦¨à§‡à¦‡'); PRAC_FROM = 'qbank';\npracticeSetup({ id: 'qb_' + sel + '_' + sub + '_' + chf, title: 'ðŸ—‚ ' + subLabel(sub) + (chf !== 'all' ? ' Â· ' + qbChLabel(chf === 'x' ? '' : chf) : '') + (board ? ' Â· ' + board : '') + (year ? ' ' + year : ''), qcount: f.length, subj: sub, section: sel }, { questions: f.map(x => ({ q: x.q, opts: x.opts, correct: x.correct, exp: x.exp })) }); };\n};\nconst card = (x, i) => '<div class=\"card qbq\" data-id=\"' + esc(x.id) + '\"><div class=\"row\" style=\"gap:6px;align-items:center\"><b class=\"qbn\">' + bnNum(i + 1) + '.</b>' + (x.ch ? '<span class=\"tag chtag' + (x.ch === '0' ? ' whole' : '') + '\">' + qbChLabel(x.ch) + '</span>' : '') + (x.board || x.year ? '<span class=\"tag\">' + esc([x.board, x.year].filter(Boolean).join(' ')) + '</span>' : '') + '<span class=\"tag\">' + (QB_SRC[x.src] || '') + '</span><button class=\"qbmk' + (marks.has(x.id) ? ' on' : '') + '\" data-mk=\"' + esc(x.id) + '\" title=\"à¦¸à§‡à¦­\">ðŸ”–</button></div>' +\n'<div class=\"txt\">' + esc(x.q) + '</div><div class=\"qbo\">' + x.opts.map((o, k) => '<button class=\"qbopt\" data-k=\"' + k + '\"><i>' + 'à¦•à¦–à¦—à¦˜à¦™à¦š'[k] + '</i>' + esc(o) + '</button>').join('') + '</div>' +\n'<button class=\"linkbtn small\" data-show=\"1\">ðŸ‘ à¦‰à¦¤à§à¦¤à¦° à¦¦à§‡à¦–à§‹</button><div class=\"exp hide\"><b>âœ“ à¦¸à¦
à¦¿à¦• à¦‰à¦¤à§à¦¤à¦°: ' + 'à¦•à¦–à¦—à¦˜à¦™à¦š'[x.correct] + ') ' + esc(x.opts[x.correct] || '') + '</b>' + (x.exp ? '<div>' + esc(x.exp) + '</div>' : '') + (x.from ? '<div class=\"small mute\">à¦‰à§Žà¦¸: ' + esc(x.from) + '</div>' : '') + '</div></div>';\nconst drawList = () => {\nconst f = filtered(), n = document.getElementById('qn'); if (n) n.textContent = f.length + ' à¦Ÿà¦¿ à¦ªà§à¦°à¦¶à§à¦¨';\ndocument.getElementById('qlist').innerHTML = !sub ? '' : !f.length ? '<div class=\"card empty\">' + (list.length ? 'à¦à¦‡ à¦«à¦¿à¦²à§à¦Ÿà¦¾à¦°à§‡ à¦•à§‹à¦¨à§‹ à¦ªà§à¦°à¦¶à§à¦¨ à¦¨à§‡à¦‡à¥¤' : 'à¦à¦‡ à¦¬à¦¿à¦·à¦¯à¦¼à§‡ à¦à¦–à¦¨à§‹ à¦ªà§à¦°à¦¶à§à¦¨ à¦¯à§‹à¦— à¦¹à¦¯à¦¼à¦¨à¦¿à¥¤ à¦¶à¦¿à¦•à§à¦·à¦• à¦¯à§‹à¦— à¦•à¦°à¦²à§‡ à¦à¦–à¦¾à¦¨à§‡ à¦¦à§‡à¦–à¦¬à§‡à¥¤') + '</div>'\n: f.slice(0, shown).map(card).join('') + (f.length > shown ? '<button class=\"btn ghost\" id=\"qmore\" style=\"width:100%\">â¬‡ à¦†à¦°à§‹ ' + Math.min(20, f.length - shown) + 'à¦Ÿà¦¾ à¦¦à§‡à¦–à¦¾à¦“ (à¦¬à¦¾à¦•à¦¿ ' + (f.length - shown) + ')</button>' : '');\nconst m = document.getElementById('qmore'); if (m) m.onclick = () => { shown += 20; drawList(); };\n};\n// questions are saved on the phone (localStorage), per subject, with the count they were saved at.\n// next time: show them straight from the phone, and ask the server ONLY if the teacher's count changed — so practice loads fast with almost no server load.\nconst load = async (force) => {\ndrawTop(); if (!sub) { list = []; drawTools(); drawList(); return; }\nconst key = 'qbq_' + sel + '_' + sub, nowN = cnt(sel, sub); let c = null; try { c = store.get(key, null); } catch (e) {}\nif (c && c.qs) { list = c.qs; drawTools(); drawList(); if (!force && c.n === nowN) return; } // à¦«à§‹à¦¨à§‡à¦‡ à¦†à¦›à§‡, à¦¸à¦‚à¦–à§à¦¯à¦¾ à¦à¦•à¦‡ â†’ à¦¸à¦¾à¦°à§à¦­à¦¾à¦°à§‡ à¦¯à¦¾à¦¬ à¦¨à¦¾\nelse document.getElementById('qlist').innerHTML = '<div class=\"card\"><div class=\"skel\"></div><div class=\"skel\"></div><div class=\"skel\" style=\"width:60%\"></div></div>';\ntry { const l = await api('qbList', sel, sub); try { store.set(key, { n: nowN, qs: l }); } catch (e) {} if (JSON.stringify(l) !== JSON.stringify(list)) { list = l; drawTools(); drawList(); } }\ncatch (e) { if (!c) document.getElementById('qlist').innerHTML = '<p class=\"notice err\">' + esc(e.message) + '</p>'; }\n};\ndocument.getElementById('qsects').onclick = e => { const b = e.target.closest('[data-sec]'); if (b) { sel = b.dataset.sec; sub = ''; chf = 'all'; store.set('qbsec', sel); store.set('qbsub', ''); load(); } };\nconst pickSub = e => { const b = e.target.closest('[data-sub]'); if (b && !b.disabled) { sub = b.dataset.sub; chf = 'all'; board = year = srcF = q = ''; shown = 20; store.set('qbsub', sub); load(); } };\ndocument.getElementById('qsubs').onclick = pickSub; document.getElementById('qtools').addEventListener('click', e => { if (!sub) pickSub(e); });\ndocument.getElementById('qlist').onclick = e => {\nconst c = e.target.closest('.qbq'); if (!c) return;\nconst x = list.find(z => z.id === c.dataset.id); if (!x) return;\nconst mk = e.target.closest('[data-mk]');\nif (mk) { marks.has(x.id) ? marks.delete(x.id) : marks.add(x.id); store.set('qbmark', [...marks]); mk.classList.toggle('on'); toast(marks.has(x.id) ? 'ðŸ”– à¦¸à§‡à¦­ à¦¹à¦¯à¦¼à§‡à¦›à§‡' : 'à¦¸à§‡à¦­ à¦¥à§‡à¦•à§‡ à¦¸à¦°à¦¾à¦¨à§‹ à¦¹à¦¯à¦¼à§‡à¦›à§‡'); return; }\nconst o = e.target.closest('[data-k]'), sh = e.target.closest('[data-show]');\nif (!o && !sh) return;\nif (c.classList.contains('done') && o) return;\nc.classList.add('done');\nc.querySelectorAll('[data-k]').forEach(b => { const k = +b.dataset.k; if (k === x.correct) b.classList.add('ok'); else if (o && b === o) b.classList.add('bad'); });\nc.querySelector('.exp').classList.remove('hide'); const s2 = c.querySelector('[data-show]'); if (s2) s2.remove();\nif (o) toast(+o.dataset.k === x.correct ? 'âœ“ à¦¸à¦
à¦¿à¦•!' : 'âœ— à¦­à§à¦², à¦¸à¦
à¦¿à¦• à¦‰à¦¤à§à¦¤à¦° à¦¦à§‡à¦–à§‹');\n};\nload(); window.scrollTo(0, 0);\n}\n\n/* ---------- teacher: question bank manager ---------- */\nfunction paneQBank() {\nconst d = T.data, pane = document.getElementById('pane'), pdfs = (d.pdfs || []).filter(p => p.qcount);\nT.qb = T.qb || { sec: 'ssc', sub: 'physics', ch: '', board: '', year: '', how: 'paste' };\nconst st = T.qb;\nconst secOpts = cur => SECTIONS.map(([k, ic, l]) => '<option value=\"' + k + '\"' + (cur === k ? ' selected' : '') + '>' + ic + ' ' + l + '</option>').join('');\npane.innerHTML = '<div class=\"card\" style=\"margin-bottom:18px\"><h2>ðŸ—‚ à¦ªà§à¦°à¦¶à§à¦¨ à¦¬à§à¦¯à¦¾à¦‚à¦•à§‡ à¦ªà§à¦°à¦¶à§à¦¨ à¦¯à§‹à¦— à¦•à¦°à§à¦¨</h2><p class=\"mute small\" style=\"margin:6px 0 12px\">à¦ªà§à¦°à¦¶à§à¦¨à¦—à§à¦²à§‹ Student à¦¦à§‡à¦° \"à¦ªà§à¦°à¦¶à§à¦¨ à¦¬à§à¦¯à¦¾à¦‚à¦•\" à¦ªà§‡à¦œà§‡ à¦¸à§‡à¦•à¦¶à¦¨ â†’ à¦¬à¦¿à¦·à¦¯à¦¼ â†’ à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼ à¦…à¦¨à§à¦¯à¦¾à¦¯à¦¼à§€ à¦¸à¦¾à¦œà¦¾à¦¨à§‹ à¦¥à¦¾à¦•à¦¬à§‡à¥¤ PDF à¦¥à§‡à¦•à§‡ à¦¤à§ˆà¦°à¦¿ à¦ªà§à¦°à¦¶à§à¦¨ à¦¨à¦¿à¦œà§‡ à¦¥à§‡à¦•à§‡à¦‡ à¦¦à§‡à¦–à¦¾ à¦¯à¦¾à¦¯à¦¼à¥¤</p>' +\n'<div class=\"f2\"><div><label for=\"qbSec\">Section</label><select id=\"qbSec\">' + secOpts(st.sec) + '</select></div><div><label for=\"qbSub\">à¦¬à¦¿à¦·à¦¯à¦¼</label><select id=\"qbSub\">' + subOptions(st.sec, st.sub) + '</select></div>' +\n'<div><label for=\"qbCh\">à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼</label><select id=\"qbCh\"><option value=\"\">— à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼ à¦›à¦¾à¦¡à¦¼à¦¾ —</option><option value=\"0\"' + (st.ch === '0' ? ' selected' : '') + '>ðŸ“š à¦ªà§à¦°à§‹ à¦¬à¦¿à¦·à¦¯à¦¼</option>' + Array.from({ length: 30 }, (_, i) => '<option value=\"' + (i + 1) + '\"' + (st.ch === String(i + 1) ? ' selected' : '') + '>à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼ ' + bnNum(i + 1) + '</option>').join('') + '</select></div>' +\n'<div><label for=\"qbBd\">à¦¬à§‹à¦°à§à¦¡ / à¦¬à¦¿à¦¶à§à¦¬à¦¬à¦¿à¦¦à§à¦¯à¦¾à¦²à¦¯à¦¼ (à¦à¦šà§à¦›à¦¿à¦•)</label><input type=\"text\" id=\"qbBd\" list=\"qbBdL\" value=\"' + esc(st.board) + '\" placeholder=\"à¦¯à§‡à¦®à¦¨: à¦¢à¦¾à¦•à¦¾, DU\"><datalist id=\"qbBdL\">' + QB_BOARDS.map(b => '<option value=\"' + esc(b) + '\">').join('') + '</datalist></div>' +\n'<div><label for=\"qbYr\">à¦¸à¦¾à¦² (à¦à¦šà§à¦›à¦¿à¦•)</label><input type=\"text\" id=\"qbYr\" value=\"' + esc(st.year) + '\" placeholder=\"à¦¯à§‡à¦®à¦¨: 2024\" inputmode=\"numeric\"></div></div>' +\n'<div class=\"tabs\" style=\"margin:14px 0 10px\" id=\"qbHow\">' + [['paste', 'âœï¸ à¦²à¦¿à¦–à§‡ / paste à¦•à¦°à§‡'], ['ai', 'ðŸ¤– AI à¦¦à¦¿à¦¯à¦¼à§‡'], ['pdf', 'ðŸ“š PDF à¦¥à§‡à¦•à§‡']].map(([k, l]) => '<button class=\"tab' + (st.how === k ? ' on' : '') + '\" data-how=\"' + k + '\">' + l + '</button>').join('') + '</div>' +\n(st.how === 'paste' ? '<textarea id=\"qbTx\" rows=\"8\" placeholder=\"à§§. à¦ªà§à¦°à¦¶à§à¦¨?\\nà¦•) â€¦\\nà¦–) â€¦\\nà¦—) â€¦\\nà¦˜) â€¦\\nà¦‰à¦¤à§à¦¤à¦°: à¦–\\nà¦¬à§à¦¯à¦¾à¦–à§à¦¯à¦¾: â€¦\"></textarea><p class=\"small mute\" style=\"margin:6px 0 0\">à¦¯à¦¤ à¦–à§à¦¶à¦¿ à¦ªà§à¦°à¦¶à§à¦¨ à¦à¦•à¦¸à¦¾à¦¥à§‡ à¦¦à¦¿à¦¨ — à¦¨à¦¿à¦œà§‡ à¦¥à§‡à¦•à§‡à¦‡ à¦­à¦¾à¦— à¦¹à¦¯à¦¼à§‡ à¦¯à§‹à¦— à¦¹à¦¬à§‡à¥¤ à¦²à§‡à¦–à¦¾à¦¯à¦¼ <b>\"à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼ à§©\"</b> / <b>\"Chapter 3\"</b> à¦¥à¦¾à¦•à¦²à§‡ à¦ªà§à¦°à¦¶à§à¦¨à¦—à§à¦²à§‹ à¦¨à¦¿à¦œà§‡ à¦¥à§‡à¦•à§‡à¦‡ à¦¸à§‡à¦‡ à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼à§‡ à¦¸à¦¾à¦œà¦¾à¦¨à§‹ à¦¹à¦¬à§‡à¥¤</p>' +\n'<div class=\"row\" style=\"gap:8px;margin-top:10px;flex-wrap:wrap\"><button class=\"btn\" id=\"qbGo\">âž• à¦ªà§à¦°à¦¶à§à¦¨ à¦¬à§à¦¯à¦¾à¦‚à¦•à§‡ à¦¯à§‹à¦— à¦•à¦°à§‹</button><label class=\"btn ghost\" for=\"qbFile\" style=\"cursor:pointer\">ðŸ“„ Word (.docx) / à¦Ÿà§‡à¦•à§à¦¸à¦Ÿ à¦«à¦¾à¦‡à¦² à¦¦à¦¾à¦“</label><input type=\"file\" id=\"qbFile\" accept=\".docx,.txt,.csv\" multiple hidden></div>'\n: st.how === 'ai' ? '<div class=\"f2\"><div style=\"grid-column:1/-1\"><label for=\"qbTp\">à¦Ÿà¦ªà¦¿à¦• (à¦–à¦¾à¦²à¦¿ à¦°à¦¾à¦–à¦²à§‡ à¦¬à¦¿à¦·à¦¯à¦¼ + à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼ à¦¥à§‡à¦•à§‡)</label><input type=\"text\" id=\"qbTp\" placeholder=\"à¦¯à§‡à¦®à¦¨: à¦®à§‹à¦² à¦§à¦¾à¦°à¦£à¦¾, à¦²à¦¿à¦®à¦¿à¦Ÿà¦¿à¦‚ à¦¬à¦¿à¦•à§à¦°à¦¿à¦¯à¦¼à¦•\"></div><div><label for=\"qbN\">à¦•à¦¯à¦¼à¦Ÿà¦¾</label><select id=\"qbN\"><option>10</option><option selected>20</option><option>30</option></select></div><div><label for=\"qbLv\">à¦•à¦
à¦¿à¦¨à§à¦¯</label><select id=\"qbLv\"><option value=\"\">à¦®à¦¿à¦¶à§à¦°</option><option value=\"easy\">à¦¸à¦¹à¦œ</option><option value=\"medium\">à¦®à¦¾à¦à¦¾à¦°à¦¿</option><option value=\"hard\">à¦•à¦
à¦¿à¦¨</option></select></div></div>' + (d.aiKey ? '' : '<p class=\"notice err small\">à¦†à¦—à§‡ \"ðŸ¤– AI\" à¦Ÿà§à¦¯à¦¾à¦¬à§‡ Gemini key à¦¦à¦¿à¦¨à¥¤</p>') + '<button class=\"btn warm\" id=\"qbGo\" style=\"margin-top:10px\">ðŸ¤– AI à¦¦à¦¿à¦¯à¦¼à§‡ à¦¬à¦¾à¦¨à¦¿à¦¯à¦¼à§‡ à¦¯à§‹à¦— à¦•à¦°à§‹</button>'\n: (pdfs.length ? '<label for=\"qbPdf\">à¦•à§‹à¦¨ PDF à¦à¦° à¦ªà§à¦°à¦¶à§à¦¨?</label><select id=\"qbPdf\">' + pdfs.map(p => '<option value=\"' + esc(p.id) + '\">' + esc(p.title) + ' (' + p.qcount + 'à¦Ÿà¦¾)</option>').join('') + '</select><p class=\"small mute\" style=\"margin:6px 0 0\">à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼ à¦–à¦¾à¦²à¦¿ à¦°à¦¾à¦–à¦²à§‡ PDF à¦à¦° à¦¨à¦¾à¦® à¦¥à§‡à¦•à§‡ à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼ à¦¬à§à¦à§‡ à¦¨à§‡à¦¬à§‡à¥¤ à¦¬à§‹à¦°à§à¦¡/à¦¸à¦¾à¦² à¦¦à¦¿à¦²à§‡ à¦¸à§‡à¦Ÿà¦¾à¦“ à¦¯à§‹à¦— à¦¹à¦¬à§‡à¥¤</p><button class=\"btn\" id=\"qbGo\" style=\"margin-top:10px\">ðŸ“š PDF à¦à¦° à¦ªà§à¦°à¦¶à§à¦¨ à¦¯à§‹à¦— à¦•à¦°à§‹</button>' : '<p class=\"mute\">à¦•à§‹à¦¨à§‹ PDF à¦ à¦à¦–à¦¨à§‹ à¦ªà§à¦°à¦¶à§à¦¨ à¦¨à§‡à¦‡à¥¤ à¦†à¦—à§‡ PDF à¦Ÿà§à¦¯à¦¾à¦¬ à¦¥à§‡à¦•à§‡ à¦ªà§à¦°à¦¶à§à¦¨ à¦¬à¦¾à¦¨à¦¾à¦¨à¥¤</p>')) +\n'<div id=\"qbMsg\"></div></div>' +\n'<div class=\"card\"><div class=\"row\" style=\"justify-content:space-between;align-items:center\"><h2>à¦ªà§à¦°à¦¶à§à¦¨ à¦¬à§à¦¯à¦¾à¦‚à¦•à§‡ à¦¯à¦¾ à¦†à¦›à§‡</h2><span class=\"small mute\">à¦‰à¦ªà¦°à§‡à¦° Section à¦“ à¦¬à¦¿à¦·à¦¯à¦¼ à¦…à¦¨à§à¦¯à¦¾à¦¯à¦¼à§€</span></div><div id=\"qbList\" style=\"margin-top:12px\"><div class=\"skel\"></div></div></div>';\nconst g = id => document.getElementById(id);\nconst meta = () => ({ section: g('qbSec').value, subj: g('qbSub').value, chapter: g('qbCh').value, board: g('qbBd').value.trim(), year: g('qbYr').value.trim(), sectionLabel: secLabel(g('qbSec').value), subjLabel: subLabel(g('qbSub').value) });\nconst keepSt = () => { const m = meta(); Object.assign(st, { sec: m.section, sub: m.subj, ch: m.chapter, board: m.board, year: m.year }); };\nconst msg = (t, bad) => { g('qbMsg').innerHTML = '<p class=\"notice' + (bad ? ' err' : '') + '\" style=\"margin-top:12px\">' + esc(t) + '</p>'; };\ng('qbSec').onchange = e => { g('qbSub').innerHTML = subOptions(e.target.value, secSubs(e.target.value)[0]); keepSt(); drawList(); };\ng('qbSub').onchange = () => { keepSt(); drawList(); };\ng('qbHow').onclick = e => { const b = e.target.closest('[data-how]'); if (b) { keepSt(); st.how = b.dataset.how; paneQBank(); } };\n// add a big pasted/loaded text: tag chapters, then add in batches with live progress (no 300 limit; duplicates skipped on the server)\nconst addBulkText = async (text, m, pfx) => {\nconst pr = qbParseTagged(text);\nif (!pr.qs.length) throw new Error('à¦•à§‹à¦¨à§‹ à¦ªà§à¦°à¦¶à§à¦¨ à¦¬à§‹à¦à¦¾ à¦¯à¦¾à¦¯à¦¼à¦¨à¦¿à¥¤ à¦¨à¦¿à¦¯à¦¼à¦® à¦®à¦¤à§‹ à¦²à¦¿à¦–à§à¦¨à¥¤');\nconst nCh = new Set(pr.qs.map(q => q.ch).filter(Boolean)).size;\nconst r = await qbAddChunked(pr.qs, m, (done, total) => { if (total > 200) msg((pfx || '') + 'â³ à¦¯à§‹à¦— à¦¹à¦šà§à¦›à§‡â€¦ ' + done + '/' + total); });\nif (pr.noAns) toast('âš
 ' + pr.noAns + 'à¦Ÿà¦¾ à¦ªà§à¦°à¦¶à§à¦¨à§‡ à¦‰à¦¤à§à¦¤à¦° à¦ªà¦¾à¦“à¦¯à¦¼à¦¾ à¦¯à¦¾à¦¯à¦¼à¦¨à¦¿, à¦ªà§à¦°à¦¥à¦® à¦…à¦ªà¦¶à¦¨ à¦§à¦°à¦¾ à¦¹à¦¯à¦¼à§‡à¦›à§‡');\nreturn { n: r.added, skipped: r.skipped, nCh };\n};\nconst sumLine = (added, skipped, nCh) => 'âœ“ ' + added + 'à¦Ÿà¦¾ à¦ªà§à¦°à¦¶à§à¦¨ à¦¯à§‹à¦— à¦¹à¦¯à¦¼à§‡à¦›à§‡' + (nCh > 1 ? ' (' + nCh + 'à¦Ÿà¦¾ à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼à§‡ à¦¸à¦¾à¦œà¦¾à¦¨à§‹)' : '') + (skipped ? ' Â· ' + skipped + 'à¦Ÿà¦¾ à¦†à¦—à§‡à¦‡ à¦›à¦¿à¦² (à¦¬à¦¾à¦¦)' : '');\nconst go = g('qbGo');\nif (go) go.onclick = async () => {\nkeepSt(); const m = meta(); go.disabled = true; const stop = ticker(go, 'â³');\ntry {\nif (st.how === 'paste') { const r = await addBulkText(g('qbTx').value, m); msg(sumLine(r.n, r.skipped, r.nCh)); g('qbTx').value = ''; }\nelse if (st.how === 'ai') { const r = await api('qbAI', PW, Object.assign(m, { topic: g('qbTp').value.trim(), n: +g('qbN').value, level: g('qbLv').value })); msg(sumLine(qbAddedN(r), qbSkipN(r), 0)); }\nelse { const r = await api('qbFromPdf', PW, g('qbPdf').value, { chapter: m.chapter, board: m.board, year: m.year, section: m.section, subj: m.subj }); msg(sumLine(qbAddedN(r), qbSkipN(r), 0)); }\nstore.del('qbc'); drawList();\n} catch (er) { msg(er.message, true); }\nstop(); go.disabled = false;\n};\n// upload one or many Word/.docx (or text) files at once; duplicates across files are skipped automatically\nconst qbFile = g('qbFile');\nif (qbFile) qbFile.onchange = async e => {\nconst files = [...e.target.files]; if (!files.length) return; keepSt(); const m = meta();\nlet totAdd = 0, totSkip = 0, totCh = 0, fail = [];\nfor (let i = 0; i < files.length; i++) { const f = files[i];\nmsg('â³ (' + (i + 1) + '/' + files.length + ') \"' + f.name + '\" à¦ªà¦¡à¦¼à¦›à¦¿â€¦');\ntry { const text = await docxText(f); const r = await addBulkText(text, m, '(' + (i + 1) + '/' + files.length + ') '); totAdd += r.n; totSkip += r.skipped; totCh = Math.max(totCh, r.nCh); store.del('qbc'); }\ncatch (er) { fail.push(f.name + ' — ' + er.message); } }\nmsg('âœ“ ' + (files.length > 1 ? files.length + 'à¦Ÿà¦¾ à¦«à¦¾à¦‡à¦² à¦¥à§‡à¦•à§‡ ' : '') + totAdd + 'à¦Ÿà¦¾ à¦ªà§à¦°à¦¶à§à¦¨ à¦¯à§‹à¦— à¦¹à¦¯à¦¼à§‡à¦›à§‡' + (totCh > 1 ? ' (' + totCh + 'à¦Ÿà¦¾ à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼à§‡ à¦¸à¦¾à¦œà¦¾à¦¨à§‹)' : '') + (totSkip ? ' Â· ' + totSkip + 'à¦Ÿà¦¾ à¦†à¦—à§‡à¦‡ à¦›à¦¿à¦² (à¦¬à¦¾à¦¦)' : '') + (fail.length ? ' Â· âš
 ' + fail.length + 'à¦Ÿà¦¾ à¦«à¦¾à¦‡à¦² à¦ªà¦¡à¦¼à¦¾ à¦¯à¦¾à¦¯à¦¼à¦¨à¦¿' : ''), fail.length && !totAdd);\nif (fail.length) toast('âš
 ' + fail.join(' | '));\ndrawList(); qbFile.value = '';\n};\nconst drawList = async () => {\nconst box = g('qbList'); if (!box) return; box.innerHTML = '<div class=\"skel\"></div>';\nlet l; try { l = await api('qbList', st.sec, st.sub); } catch (e) { box.innerHTML = '<p class=\"notice err\">' + esc(e.message) + '</p>'; return; }\nif (!l.length) { box.innerHTML = '<div class=\"empty\">à¦à¦‡ à¦¬à¦¿à¦·à¦¯à¦¼à§‡ à¦à¦–à¦¨à§‹ à¦•à§‹à¦¨à§‹ à¦ªà§à¦°à¦¶à§à¦¨ à¦¨à§‡à¦‡à¥¤</div>'; return; }\nconst own = l.filter(x => !String(x.id).startsWith('p:'));\nbox.innerHTML = '<p class=\"small mute\" style=\"margin:0 0 8px\">à¦®à§‹à¦Ÿ ' + l.length + 'à¦Ÿà¦¾ (à¦¬à§à¦¯à¦¾à¦‚à¦•à§‡ ' + own.length + ', PDF à¦¥à§‡à¦•à§‡ ' + (l.length - own.length) + ')à¥¤ PDF à¦à¦° à¦ªà§à¦°à¦¶à§à¦¨ à¦¬à¦¦à¦²à¦¾à¦¤à§‡ PDF à¦Ÿà§à¦¯à¦¾à¦¬à§‡ à¦¯à¦¾à¦¨à¥¤</p>' + (own.length ? '<div class=\"row\" style=\"gap:8px;margin-bottom:8px\"><button class=\"btn sm ghost\" id=\"qbAll\">à¦¸à¦¬ à¦¬à¦¾à¦›à¦¾à¦‡</button><button class=\"btn sm danger\" id=\"qbDel\">ðŸ—‘ à¦¬à¦¾à¦›à¦¾à¦‡ à¦•à¦°à¦¾ à¦®à§à¦›à§‡ à¦«à§‡à¦²à§‹</button></div>' : '') +\n'<div class=\"scroll\"><table class=\"stack\"><thead><tr><th></th><th>à¦ªà§à¦°à¦¶à§à¦¨</th><th>à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼</th><th>à¦¬à§‹à¦°à§à¦¡/à¦¸à¦¾à¦²</th><th>à¦‰à§Žà¦¸</th></tr></thead><tbody>' + l.slice(0, 300).map(x => '<tr><td>' + (String(x.id).startsWith('p:') ? '' : '<input type=\"checkbox\" data-qid=\"' + esc(x.id) + '\">') + '</td><td data-l=\"à¦ªà§à¦°à¦¶à§à¦¨\">' + esc(x.q.slice(0, 140)) + '<div class=\"small mute\">âœ“ ' + esc(x.opts[x.correct] || '') + '</div></td><td data-l=\"à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼\">' + qbChLabel(x.ch) + '</td><td data-l=\"à¦¬à§‹à¦°à§à¦¡/à¦¸à¦¾à¦²\">' + esc([x.board, x.year].filter(Boolean).join(' ') || '—') + '</td><td data-l=\"à¦‰à§Žà¦¸\">' + (QB_SRC[x.src] || '') + '</td></tr>').join('') + '</tbody></table></div>';\nconst a = g('qbAll'); if (a) a.onclick = () => box.querySelectorAll('[data-qid]').forEach(c => c.checked = true);\nconst del = g('qbDel'); if (del) del.onclick = async () => { const ids = [...box.querySelectorAll('[data-qid]:checked')].map(c => c.dataset.qid); if (!ids.length) return toast('à¦†à¦—à§‡ à¦ªà§à¦°à¦¶à§à¦¨ à¦¬à¦¾à¦›à¦¾à¦‡ à¦•à¦°à§à¦¨'); del.disabled = true; try { const n = await api('qbDelete', PW, ids); toast('ðŸ—‘ ' + n + 'à¦Ÿà¦¾ à¦®à§à¦›à§‡ à¦«à§‡à¦²à¦¾ à¦¹à¦¯à¦¼à§‡à¦›à§‡'); drawList(); } catch (e) { toast(e.message); del.disabled = false; } };\n};\ndrawList();\n}\n\n/* ---------- teacher: guide books (big PDFs in parts â†’ chapter-wise MCQ) ---------- */\nasync function paneBooks() {\nconst d = T.data, pane = document.getElementById('pane');\nconst secOpts = cur => SECTIONS.map(([k, ic, l]) => '<option value=\"' + k + '\"' + (cur === k ? ' selected' : '') + '>' + ic + ' ' + l + '</option>').join('');\nconst subjOpts = (sec, cur) => '<option value=\"mixed\"' + (cur === 'mixed' || !cur ? ' selected' : '') + '>ðŸ§­ à¦¬à¦¿à¦­à¦¿à¦¨à§à¦¨ à¦¬à¦¿à¦·à¦¯à¦¼ (AI à¦¨à¦¿à¦œà§‡ à¦¬à§à¦à§‡ à¦¨à§‡à¦¬à§‡)</option>' + subOptions(sec, cur === 'mixed' ? '' : cur).replace(' selected', cur && cur !== 'mixed' ? ' selected' : '');\npane.innerHTML = '<div class=\"card\" style=\"margin-bottom:18px\"><h2>ðŸ“– à¦¨à¦¤à§à¦¨ à¦—à¦¾à¦‡à¦¡ à¦¬à¦‡ à¦¯à§‹à¦— à¦•à¦°à§à¦¨</h2><p class=\"mute small\" style=\"margin:6px 0 12px\">à¦¬à¦¡à¦¼ à¦¬à¦‡ (à§§à§¦à§¦+ MB) à¦•à¦¯à¦¼à§‡à¦•à¦Ÿà¦¾ à¦­à¦¾à¦—à§‡ (à¦ªà§à¦°à¦¤à¦¿ à¦­à¦¾à¦— à§§à§ª MB à¦à¦° à¦•à¦®) à¦¦à¦¿à¦¨à¥¤ AI à¦ªà§à¦°à¦¤à¦¿à¦Ÿà¦¾ à¦­à¦¾à¦— à¦ªà¦¡à¦¼à§‡ à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼ à¦–à§à¦à¦œà§‡ à¦¨à¦¿à¦œà§‡à¦° à¦­à¦¾à¦·à¦¾à¦¯à¦¼ MCQ à¦¬à¦¾à¦¨à¦¾à¦¬à§‡, à¦†à¦° Student à¦°à¦¾ <b>Practice â†’ ðŸ“š à¦¬à¦‡ à¦ªà§à¦°à§à¦¯à¦¾à¦•à¦Ÿà¦¿à¦¸</b> à¦ à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼ à¦…à¦¨à§à¦¯à¦¾à¦¯à¦¼à§€ à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦¦à§‡à¦¬à§‡à¥¤</p>' +\n'<div class=\"f2\"><div style=\"grid-column:1/-1\"><label for=\"bkT\">à¦¬à¦‡à¦¯à¦¼à§‡à¦° à¦¨à¦¾à¦®</label><input type=\"text\" id=\"bkT\" placeholder=\"à¦¯à§‡à¦®à¦¨: SSC à¦—à¦£à¦¿à¦¤ MCQ à¦—à¦¾à¦‡à¦¡\"></div><div><label for=\"bkSec\">Section</label><select id=\"bkSec\">' + secOpts('ssc') + '</select></div><div><label for=\"bkSub\">à¦¬à¦¿à¦·à¦¯à¦¼</label><select id=\"bkSub\">' + subjOpts('ssc', 'mixed') + '</select></div></div>' +\n'<button class=\"btn\" id=\"bkNew\" style=\"margin-top:12px\">âž• à¦¬à¦‡ à¦¤à§ˆà¦°à¦¿ à¦•à¦°à§‹</button></div><div id=\"bkL\"><div class=\"card\"><div class=\"skel\"></div></div></div>';\nconst g = id => document.getElementById(id);\ng('bkSec').onchange = e => { g('bkSub').innerHTML = subjOpts(e.target.value, 'mixed'); };\ng('bkNew').onclick = async ev => { ev.target.disabled = true; try { await api('gbSave', PW, { title: g('bkT').value.trim(), section: g('bkSec').value, subj: g('bkSub').value }); toast('âœ“ à¦¬à¦‡ à¦¤à§ˆà¦°à¦¿ à¦¹à¦¯à¦¼à§‡à¦›à§‡, à¦à¦–à¦¨ à¦­à¦¾à¦—à¦—à§à¦²à§‹ à¦¯à§‹à¦— à¦•à¦°à§à¦¨'); g('bkT').value = ''; draw(); } catch (e) { toast(e.message); } ev.target.disabled = false; };\nlet books = [];\nconst draw = async () => {\ntry { books = await api('gbList'); } catch (e) { g('bkL').innerHTML = '<p class=\"notice err\">' + esc(e.message) + '</p>'; return; }\nstore.set('gbl', books);\ng('bkL').innerHTML = books.length ? books.map(b => { const left = b.parts.filter(p => !p.done).length;\nreturn '<div class=\"card bkt\" style=\"margin-bottom:16px\"><div class=\"row\" style=\"justify-content:space-between;align-items:center;gap:8px\"><div><h3>ðŸ“– ' + esc(b.title) + '</h3><div class=\"small mute\">' + esc(secLabel(b.section)) + ' Â· ' + esc(b.subj && b.subj !== 'mixed' ? subLabel(b.subj) : 'à¦¬à¦¿à¦­à¦¿à¦¨à§à¦¨ à¦¬à¦¿à¦·à¦¯à¦¼') + ' Â· ' + b.parts.length + ' à¦­à¦¾à¦— Â· ' + b.count + ' à¦ªà§à¦°à¦¶à§à¦¨ Â· ' + b.chapters + ' à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼</div></div><button class=\"btn sm danger\" data-bdel=\"' + esc(b.id) + '\">ðŸ—‘ à¦¬à¦‡ à¦®à§à¦›à§à¦¨</button></div>' +\n'<div class=\"linkbox\" style=\"margin-top:12px\"><input type=\"text\" placeholder=\"ðŸ“ Google Drive à¦«à§‹à¦²à§à¦¡à¦¾à¦°à§‡à¦° à¦²à¦¿à¦‚à¦• (à¦­à¦¾à¦—à¦—à§à¦²à§‹ à¦¯à§‡ à¦«à§‹à¦²à§à¦¡à¦¾à¦°à§‡ à¦†à¦›à§‡)\" data-bfl=\"' + esc(b.id) + '\"><button class=\"btn ghost\" data-bfa=\"' + esc(b.id) + '\">à¦«à§‹à¦²à§à¦¡à¦¾à¦° à¦¯à§‹à¦—</button></div>' +\n'<div class=\"row\" style=\"gap:8px;margin-top:8px;align-items:center\"><label class=\"btn sm ghost\" style=\"margin:0\">â¬† à¦­à¦¾à¦— à¦†à¦ªà¦²à§‹à¦¡ (à¦à¦•à¦¸à¦¾à¦¥à§‡ à¦…à¦¨à§‡à¦•à¦—à§à¦²à§‹)<input type=\"file\" accept=\"application/pdf,.pdf\" multiple hidden data-bup=\"' + esc(b.id) + '\"></label><span class=\"small mute\">à¦ªà§à¦°à¦¤à¦¿à¦Ÿà¦¾ à§§à§« MB à¦à¦° à¦•à¦®</span></div>' +\n(b.parts.length ? '<div class=\"row\" style=\"gap:8px;margin-top:12px;align-items:center\"><label class=\"small\">à¦ªà§à¦°à¦¤à¦¿ à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼à§‡ à¦ªà§à¦°à¦¶à§à¦¨</label><select data-bper=\"' + esc(b.id) + '\" style=\"width:auto;margin:0\"><option>5</option><option selected>8</option><option>10</option><option>15</option></select><button class=\"btn warm\" data-bgo=\"' + esc(b.id) + '\"' + (left ? '' : ' disabled') + '>ðŸ¤– à¦¬à¦¾à¦•à¦¿ ' + left + 'à¦Ÿà¦¾ à¦­à¦¾à¦— à¦¥à§‡à¦•à§‡ à¦ªà§à¦°à¦¶à§à¦¨ à¦¬à¦¾à¦¨à¦¾à¦“</button><button class=\"btn ghost hide\" data-bstop=\"' + esc(b.id) + '\">â¹ à¦¥à¦¾à¦®à¦¾à¦“</button></div><div class=\"small\" data-bmsg=\"' + esc(b.id) + '\" style=\"margin-top:6px\"></div>' +\n'<div class=\"scroll\" style=\"margin-top:10px\"><table class=\"stack\"><thead><tr><th>à¦­à¦¾à¦—</th><th class=\"n\">à¦ªà§à¦°à¦¶à§à¦¨</th><th></th></tr></thead><tbody>' + b.parts.map((p, i) => '<tr><td data-l=\"à¦­à¦¾à¦—\">' + esc(p.name) + ' <span class=\"small mute\">' + fmtSize(p.size) + '</span></td><td class=\"n\" data-l=\"à¦ªà§à¦°à¦¶à§à¦¨\">' + (p.done ? '<b style=\"color:var(--ok)\">âœ“ ' + p.done + '</b>' : '<span class=\"mute\">à¦¬à¦¾à¦•à¦¿</span>') + '</td><td data-l=\"\">' + (p.done ? '<button class=\"btn sm ghost\" data-bre=\"' + esc(b.id) + ':' + i + '\">ðŸ” à¦†à¦¬à¦¾à¦° à¦¬à¦¾à¦¨à¦¾à¦“</button>' : '<button class=\"btn sm ghost\" data-bone=\"' + esc(b.id) + ':' + i + '\">ðŸ¤– à¦¶à§à¦§à§ à¦à¦Ÿà¦¾</button>') + '</td></tr>').join('') + '</tbody></table></div>' : '<p class=\"small mute\" style=\"margin-top:10px\">à¦à¦–à¦¨à§‹ à¦•à§‹à¦¨à§‹ à¦­à¦¾à¦— à¦¯à§‹à¦— à¦¹à¦¯à¦¼à¦¨à¦¿à¥¤</p>') + '</div>'; }).join('')\n: '<div class=\"card empty\">à¦à¦–à¦¨à§‹ à¦•à§‹à¦¨à§‹ à¦—à¦¾à¦‡à¦¡ à¦¬à¦‡ à¦¨à§‡à¦‡à¥¤</div>';\n};\nlet stop = false;\nconst per = id => +(pane.querySelector('[data-bper=\"' + id + '\"]') || { value: 8 }).value;\nconst runPart = async (id, i) => { const r = await api('gbPartAI', PW, id, i, per(id)); return r; };\npane.onclick = async e => {\nconst t = e.target.closest('button'); if (!t) return;\nconst ds = t.dataset;\nif (ds.bdel) { if (!confirm2(t)) return; try { await api('gbDelete', PW, ds.bdel); toast('à¦¬à¦‡ à¦®à§à¦›à§‡ à¦«à§‡à¦²à¦¾ à¦¹à¦¯à¦¼à§‡à¦›à§‡'); draw(); } catch (er) { toast(er.message); } }\nelse if (ds.bfa) { const inp = pane.querySelector('[data-bfl=\"' + ds.bfa + '\"]'); t.disabled = true; try { const r = await api('gbAddFolder', PW, ds.bfa, inp.value.trim()); toast('âœ“ à¦®à§‹à¦Ÿ ' + r.parts + 'à¦Ÿà¦¾ à¦­à¦¾à¦—' + (r.skipped.length ? ' Â· à¦¬à¦¡à¦¼ à¦¬à¦²à§‡ à¦¬à¦¾à¦¦: ' + r.skipped.join(', ') : '')); draw(); } catch (er) { toast(er.message); t.disabled = false; } }\nelse if (ds.bstop) { stop = true; t.textContent = 'â³ à¦à¦‡ à¦­à¦¾à¦— à¦¶à§‡à¦· à¦¹à¦²à§‡ à¦¥à¦¾à¦®à¦¬à§‡â€¦'; }\nelse if (ds.bone || ds.bre) { const [id, i] = (ds.bone || ds.bre).split(':'); t.disabled = true; const st = ticker(t, 'â³');\ntry { if (ds.bre) await api('gbClearPart', PW, id, +i); const r = await runPart(id, +i); st(); toast('âœ“ ' + r.added + 'à¦Ÿà¦¾ à¦ªà§à¦°à¦¶à§à¦¨: ' + r.chapters.join(', ')); draw(); } catch (er) { st(); toast(er.message); t.disabled = false; } }\nelse if (ds.bgo) {\nconst id = ds.bgo, b = books.find(x => x.id === id), msg = pane.querySelector('[data-bmsg=\"' + id + '\"]'), sb = pane.querySelector('[data-bstop=\"' + id + '\"]');\nconst todo = b.parts.map((p, i) => [p, i]).filter(([p]) => !p.done); stop = false; t.disabled = true; sb.classList.remove('hide');\nlet ok = 0, bad = 0, added = 0;\nfor (let k = 0; k < todo.length && !stop; k++) {\nmsg.innerHTML = 'â³ ' + (k + 1) + ' / ' + todo.length + ': <b>' + esc(todo[k][0].name) + '</b> à¦ªà¦¡à¦¼à¦›à§‡â€¦ (à¦ªà§à¦°à¦¤à¦¿ à¦­à¦¾à¦—à§‡ à§§-à§¨ à¦®à¦¿à¦¨à¦¿à¦Ÿ à¦²à¦¾à¦—à¦¤à§‡ à¦ªà¦¾à¦°à§‡, à¦ªà§‡à¦œ à¦–à§‹à¦²à¦¾ à¦°à¦¾à¦–à§à¦¨)';\ntry { const r = await runPart(id, todo[k][1]); ok++; added += r.added; } catch (er) { bad++; toast(todo[k][0].name + ': ' + er.message); }\n}\nmsg.textContent = (stop ? 'â¹ à¦¥à¦¾à¦®à¦¾à¦¨à§‹ à¦¹à¦¯à¦¼à§‡à¦›à§‡à¥¤ ' : 'âœ“ à¦¶à§‡à¦·! ') + ok + 'à¦Ÿà¦¾ à¦­à¦¾à¦— à¦¥à§‡à¦•à§‡ ' + added + 'à¦Ÿà¦¾ à¦ªà§à¦°à¦¶à§à¦¨' + (bad ? ' Â· ' + bad + 'à¦Ÿà¦¾ à¦­à¦¾à¦—à§‡ à¦¸à¦®à¦¸à§à¦¯à¦¾, \"ðŸ¤– à¦¶à§à¦§à§ à¦à¦Ÿà¦¾\" à¦¦à¦¿à¦¯à¦¼à§‡ à¦†à¦¬à¦¾à¦° à¦šà§‡à¦·à§à¦Ÿà¦¾ à¦•à¦°à§à¦¨' : '');\ntoast('âœ“ ' + added + 'à¦Ÿà¦¾ à¦ªà§à¦°à¦¶à§à¦¨ à¦¤à§ˆà¦°à¦¿'); setTimeout(draw, 1500);\n}\n};\npane.onchange = async e => {\nconst f = e.target.closest('[data-bup]'); if (!f) return;\nconst id = f.dataset.bup, files = [...f.files]; let n = 0;\nfor (const file of files) {\nif (file.size > 15 * 1024 * 1024) { toast(file.name + ': à§§à§« MB à¦à¦° à¦¬à§‡à¦¶à¦¿, Drive à¦«à§‹à¦²à§à¦¡à¦¾à¦° à¦¦à¦¿à¦¯à¦¼à§‡ à¦¦à¦¿à¦¨'); continue; }\ntoast('â¬† ' + file.name + ' à¦†à¦ªà¦²à§‹à¦¡ à¦¹à¦šà§à¦›à§‡â€¦');\ntry { const data = await new Promise((res, rej) => { const r = new FileReader(); r.onload = () => res(String(r.result).split(',')[1]); r.onerror = rej; r.readAsDataURL(file); }); await api('gbAddPart', PW, id, { name: file.name, data }); n++; } catch (er) { toast(file.name + ': ' + er.message); }\n}\ntoast('âœ“ ' + n + 'à¦Ÿà¦¾ à¦­à¦¾à¦— à¦¯à§‹à¦— à¦¹à¦¯à¦¼à§‡à¦›à§‡'); draw();\n};\ndraw();\n}\nfunction confirm2(btn) { if (btn.dataset.sure) return true; btn.dataset.sure = 1; const t = btn.textContent; btn.textContent = 'âš
 à¦¨à¦¿à¦¶à§à¦šà¦¿à¦¤? à¦†à¦¬à¦¾à¦° à¦šà¦¾à¦ªà§à¦¨'; setTimeout(() => { delete btn.dataset.sure; btn.textContent = t; }, 3000); return false; }\n\n/* ---------- teacher: PDF manager ---------- */\nfunction paneTPdfs() {\nconst d = T.data, pane = document.getElementById('pane'), pdfs = d.pdfs || [];\nconst secOpts = cur => SECTIONS.map(([k, ic, l]) => '<option value=\"' + k + '\"' + (cur === k ? ' selected' : '') + '>' + ic + ' ' + l + '</option>').join('');\npane.innerHTML = '<div class=\"card\" style=\"margin-bottom:18px\"><h2>ðŸ“¤ PDF à¦¦à¦¿à¦¨ â†’ Student à¦°à¦¾ à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦¦à§‡à¦¬à§‡</h2><p class=\"mute small\" style=\"margin:6px 0 14px\">PDF à¦†à¦ªà¦¨à¦¾à¦° Google Drive à¦à¦° \"Online Exam PDFs\" à¦«à§‹à¦²à§à¦¡à¦¾à¦°à§‡ à¦¥à¦¾à¦•à¦¬à§‡à¥¤ Student à¦°à¦¾ à¦ªà¦¡à¦¼à¦¤à§‡ à¦ªà¦¾à¦°à¦¬à§‡, à¦†à¦° AI à¦¦à¦¿à¦¯à¦¼à§‡ PDF à¦¥à§‡à¦•à§‡ à¦ªà§à¦°à§à¦¯à¦¾à¦•à¦Ÿà¦¿à¦¸ à¦ªà§à¦°à¦¶à§à¦¨ à¦¬à¦¾à¦¨à¦¾à¦¤à§‡ à¦ªà¦¾à¦°à¦¬à§‡à¦¨à¥¤</p>' +\n'<div class=\"f2\"><div><label for=\"pT\">PDF à¦à¦° à¦¨à¦¾à¦®</label><input type=\"text\" id=\"pT\" placeholder=\"e.g. Chapter 3 - Mole concept note\"></div><div><label for=\"pSec\">Section</label><select id=\"pSec\">' + secOpts(T.pSec || 'ssc') + '</select></div><div><label for=\"pSub\">à¦¬à¦¿à¦·à¦¯à¦¼ Â· Subject</label><select id=\"pSub\">' + subOptions(T.pSec || 'ssc', T.pSub || secSubs(T.pSec || 'ssc')[0]) + '</select></div>' + '<div><label for=\"pCh\">à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼</label><select id=\"pCh\"><option value=\"\">à¦¨à¦¾à¦® à¦¥à§‡à¦•à§‡ à¦¬à§à¦à§‡ à¦¨à¦¾à¦“</option><option value=\"0\">ðŸ“š à¦ªà§à¦°à§‹ à¦¬à¦¿à¦·à¦¯à¦¼</option>' + Array.from({ length: 30 }, (_, i) => '<option value=\"' + (i + 1) + '\">à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼ ' + bnNum(i + 1) + '</option>').join('') + '</select></div>' + '</div>' +\n'<div class=\"row\" style=\"margin-top:14px\"><label class=\"btn\" style=\"margin:0\">â¬† PDF à¦†à¦ªà¦²à§‹à¦¡ (à§§à§« MB à¦ªà¦°à§à¦¯à¦¨à§à¦¤)<input type=\"file\" id=\"pFile\" accept=\"application/pdf,.pdf\" hidden></label><span class=\"mute small\">à¦…à¦¥à¦¬à¦¾</span><input type=\"text\" id=\"pLink\" placeholder=\"Google Drive à¦²à¦¿à¦‚à¦• paste à¦•à¦°à§à¦¨\" style=\"flex:1;min-width:200px\"><button class=\"btn ghost\" id=\"pAddL\">à¦²à¦¿à¦‚à¦• à¦¯à§‹à¦— à¦•à¦°à§à¦¨</button></div>' +\n'<div class=\"autox\"><label class=\"switch\" style=\"margin:0\"><input type=\"checkbox\" id=\"pAx\"' + (store.get('pAx', true) ? ' checked' : '') + '> ðŸ“ à¦ªà§à¦°à¦¶à§à¦¨ à¦¤à§ˆà¦°à¦¿ à¦¹à¦²à§‡à¦‡ à¦¨à¦¿à¦œà§‡ à¦¥à§‡à¦•à§‡ Student à¦¦à§‡à¦° à¦œà¦¨à§à¦¯ à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦šà¦¾à¦²à§ à¦•à¦°à§‹</label><div class=\"row\" style=\"gap:6px;align-items:center\"><span class=\"small\">à¦¸à¦®à¦¯à¦¼</span><input type=\"number\" id=\"pAm\" min=\"0\" value=\"' + store.get('pAm', 20) + '\" style=\"width:80px;margin:0\"><span class=\"small\">à¦®à¦¿à¦¨à¦¿à¦Ÿ</span></div></div>' +\n'<p class=\"small mute\" style=\"margin:8px 0 0\">PDF à¦¦à¦¿à¦²à§‡ AI à§¨à§¦à¦Ÿà¦¾ à¦ªà§à¦°à¦¶à§à¦¨ à¦¬à¦¾à¦¨à¦¾à¦¬à§‡à¥¤ Student à¦°à¦¾ à¦¸à§‡à¦Ÿà¦¾ à¦¦à¦¿à¦¯à¦¼à§‡ <b>ðŸ“ à¦šà¦²à¦®à¦¾à¦¨ à¦ªà¦°à§€à¦•à§à¦·à¦¾</b> (à¦Ÿà¦¿à¦• à¦¦à¦¿à¦²à§‡), <b>ðŸŽ¯ Practice</b>, <b>ðŸ“š PDF</b> à¦†à¦° <b>ðŸ—‚ à¦ªà§à¦°à¦¶à§à¦¨ à¦¬à§à¦¯à¦¾à¦‚à¦•</b> à¦ à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦¦à¦¿à¦¤à§‡ à¦ªà¦¾à¦°à¦¬à§‡à¥¤</p><div id=\"pMsg\"></div></div>' +\n'<div class=\"card\"><div class=\"row\" style=\"justify-content:space-between;align-items:center;margin-bottom:12px\"><h2>à¦†à¦®à¦¾à¦° PDF à¦—à§à¦²à§‹ (' + pdfs.length + ')</h2>' + (d.aiKey && pdfs.some(p => !p.qcount) ? '<button class=\"btn sm warm\" id=\"pBulk\">ðŸ¤– à¦ªà§à¦°à¦¶à§à¦¨ à¦¨à§‡à¦‡ à¦à¦®à¦¨ ' + pdfs.filter(p => !p.qcount).length + 'à¦Ÿà¦¾ PDF à¦à¦° à¦ªà§à¦°à¦¶à§à¦¨ à¦¬à¦¾à¦¨à¦¾à¦“</button>' : '') + '</div>' + (pdfs.length ? '<div class=\"scroll\"><table class=\"stack\"><thead><tr><th>PDF</th><th>Section / Subject</th><th class=\"n\">à¦ªà§à¦°à¦¶à§à¦¨</th><th></th></tr></thead><tbody>' +\npdfs.map(p => '<tr><td data-l=\"PDF\"><b>' + esc(p.title) + '</b><div class=\"small mute\">' + fmtSize(p.size) + ' Â· ' + esc(fmtTime(p.created)) + '</div></td><td data-l=\"Section\"><span class=\"tag sect-' + secKey(p.section) + '\">' + esc(secLabel(p.section)) + '</span> <span class=\"tag sub-' + subKey(p.subj) + '\">' + esc(subLabel(p.subj)) + '</span>' + (() => { const c = examChap(p); return c ? ' <span class=\"tag chtag' + (c.whole ? ' whole' : '') + '\">' + esc(c.whole ? 'à¦ªà§à¦°à§‹ à¦¬à¦¿à¦·à¦¯à¦¼' : c.label) + '</span>' : ''; })() + '</td><td class=\"n\" data-l=\"à¦ªà§à¦°à¦¶à§à¦¨\"><b>' + p.qcount + '</b>' + (T.genBusy && T.genBusy[p.id] ? '<div class=\"small\" style=\"color:var(--teal2)\">ðŸ¤– à¦¤à§ˆà¦°à¦¿ à¦¹à¦šà§à¦›à§‡â€¦</div>' : '') + '</td>' +\n'<td data-l=\"\"><div class=\"row\" style=\"gap:6px\"><a class=\"btn sm ghost\" href=\"' + pdfView(p.fileId) + '\" target=\"_blank\" rel=\"noopener\">Open</a><button class=\"btn sm warm\" data-gen=\"' + esc(p.id) + '\">ðŸ¤– AI à¦ªà§à¦°à¦¶à§à¦¨ à¦¬à¦¾à¦¨à¦¾à¦“</button>' + (p.qcount ? '<button class=\"btn sm ghost\" data-qv=\"' + esc(p.id) + '\">à¦ªà§à¦°à¦¶à§à¦¨ à¦¦à§‡à¦–à§à¦¨</button><button class=\"btn sm ghost\" data-mkx=\"' + esc(p.id) + '\">Exam à¦¬à¦¾à¦¨à¦¾à¦“</button>' : '') + '<button class=\"btn sm ghost\" data-pedit=\"' + esc(p.id) + '\">âœï¸ à¦¬à¦¿à¦·à¦¯à¦¼</button><button class=\"btn sm danger\" data-pdel=\"' + esc(p.id) + '\">Delete</button></div></td></tr>').join('') + '</tbody></table></div>'\n: '<div class=\"empty\">à¦à¦–à¦¨à§‹ à¦•à§‹à¦¨à§‹ PDF à¦¨à§‡à¦‡à¥¤</div>') + '</div>';\nconst bulk = document.getElementById('pBulk');\nif (bulk) bulk.onclick = async () => {\nconst todo = pdfs.filter(p => !p.qcount); bulk.disabled = true; let ok = 0;\nfor (let i = 0; i < todo.length; i++) {\nbulk.textContent = 'â³ ' + (i + 1) + ' / ' + todo.length + ': ' + String(todo[i].title).slice(0, 20) + 'â€¦';\ntry { await api('genPdfQuestions', PW, todo[i].id, 20, false); ok++; } catch (e) { toast(todo[i].title + ': ' + e.message); }\n}\ntoast('âœ“ ' + ok + 'à¦Ÿà¦¾ PDF à¦à¦° à¦ªà§à¦°à¦¶à§à¦¨ à¦¤à§ˆà¦°à¦¿ à¦¹à¦¯à¦¼à§‡à¦›à§‡'); loadDash(true);\n};\nconst meta = () => ({ title: document.getElementById('pT').value.trim(), section: document.getElementById('pSec').value, subj: document.getElementById('pSub').value, chapter: document.getElementById('pCh').value, ax: document.getElementById('pAx').checked, mins: Math.max(0, Number(document.getElementById('pAm').value) || 0) });\nconst msg = (t, bad) => { document.getElementById('pMsg').innerHTML = '<p class=\"notice' + (bad ? ' err' : '') + '\" style=\"margin-top:12px\">' + esc(t) + '</p>'; };\ndocument.getElementById('pSec').onchange = e => { T.pSec = e.target.value; const v = document.getElementById('pSub').value; document.getElementById('pSub').innerHTML = subOptions(e.target.value, secSubs(e.target.value).includes(v) ? v : secSubs(e.target.value)[0]); T.pSub = document.getElementById('pSub').value; };\ndocument.getElementById('pSub').onchange = e => { T.pSub = e.target.value; };\ndocument.getElementById('pFile').onchange = e => {\nconst f = e.target.files[0]; e.target.value = ''; if (!f) return;\nif (f.size > 15 * 1024 * 1024) return msg('PDF à¦Ÿà¦¿ à§§à§« MB à¦à¦° à¦¬à§‡à¦¶à¦¿à¥¤ Google Drive à¦ à¦°à§‡à¦–à§‡ à¦²à¦¿à¦‚à¦• à¦¦à¦¿à¦¨à¥¤', true);\nconst mt = meta(); if (!mt.title) mt.title = f.name.replace(/\\.pdf$/i, '');\nmsg('â³ à¦†à¦ªà¦²à§‹à¦¡ à¦¹à¦šà§à¦›à§‡â€¦ (' + fmtSize(f.size) + ')');\nconst rd = new FileReader();\nrd.onload = async () => { try { const nid = await api('uploadPdf', PW, Object.assign(mt, { name: f.name, data: String(rd.result).split(',')[1] })); toast('PDF à¦¯à§‹à¦— à¦¹à¦¯à¦¼à§‡à¦›à§‡ âœ“'); await loadDash(true); autoGen(nid, mt); } catch (er) { msg(er.message, true); } };\nrd.readAsDataURL(f);\n};\nfunction autoGen(id, mt) {\nif (!id || typeof id !== 'string' || !d.aiKey) return;\nconst mkExam = !!(mt && mt.ax), mins = mt ? mt.mins : 20;\nstore.set('pAx', mkExam); store.set('pAm', mins);\ntoast('ðŸ¤– AI à¦¨à¦¿à¦œà§‡ à¦¥à§‡à¦•à§‡ PDF à¦ªà¦¡à¦¼à§‡ à§¨à§¦à¦Ÿà¦¾ à¦ªà§à¦°à¦¶à§à¦¨ à¦¬à¦¾à¦¨à¦¾à¦šà§à¦›à§‡â€¦ (à¦ªà§‡à¦œ à¦¬à¦¨à§à¦§ à¦•à¦°à¦¬à§‡à¦¨ à¦¨à¦¾)');\nT.genBusy = Object.assign(T.genBusy || {}, { [id]: 1 });\napi('genPdfQuestions', PW, id, 20, false).then(async r => {\ntoast('âœ“ PDF à¦¥à§‡à¦•à§‡ ' + r.added + ' à¦Ÿà¦¾ à¦ªà§à¦°à¦¶à§à¦¨ à¦¤à§ˆà¦°à¦¿' + (r.subj ? ' Â· à¦¬à¦¿à¦·à¦¯à¦¼: ' + subLabel(r.subj) : '') + (r.chapter ? ' Â· ' + (r.chapter === '0' ? 'à¦ªà§à¦°à§‹ à¦¬à¦¿à¦·à¦¯à¦¼' : 'à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼ ' + bnNum(r.chapter)) : '') + ' — student à¦°à¦¾ à¦à¦–à¦¨ à¦ªà§à¦°à§à¦¯à¦¾à¦•à¦Ÿà¦¿à¦¸ à¦•à¦°à¦¤à§‡ à¦ªà¦¾à¦°à¦¬à§‡');\nif (!mkExam || !mt) return;\ntry {\nconst qd = await api('getPdfQuestions', id), title = (mt.title || mt.name || 'PDF').replace(/\\.pdf$/i, '') + ' Â· à¦ªà¦°à§€à¦•à§à¦·à¦¾';\nawait api('saveExam', PW, { title, subject: '', section: mt.section, subj: mt.subj, chapter: mt.chapter || '', minutes: mins, open: true, showResult: true, lock: true, shuffle: true, neg: 0, questions: qd.questions.map(q => ({ q: q.q, opts: q.opts, correct: q.correct, exp: q.exp || '', type: 'mcq', marks: 1 })) });\ntoast('ðŸ“ \"' + title + '\" à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦šà¦¾à¦²à§ à¦¹à¦¯à¦¼à§‡à¦›à§‡, Student à¦°à¦¾ à¦à¦–à¦¨ à¦¦à¦¿à¦¤à§‡ à¦ªà¦¾à¦°à¦¬à§‡');\n} catch (er) { toast('âš
ï¸ à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦šà¦¾à¦²à§ à¦•à¦°à¦¾ à¦¯à¦¾à¦¯à¦¼à¦¨à¦¿: ' + er.message); }\n}, e => { toast('âš
ï¸ à¦ªà§à¦°à¦¶à§à¦¨ à¦¬à¦¾à¦¨à¦¾à¦¨à§‹ à¦¯à¦¾à¦¯à¦¼à¦¨à¦¿: ' + e.message + ' Â· \"ðŸ¤– AI à¦ªà§à¦°à¦¶à§à¦¨ à¦¬à¦¾à¦¨à¦¾à¦“\" à¦šà¦¾à¦ªà§à¦¨'); })\n.then(() => { delete T.genBusy[id]; if (T.tab === 'pdfs') loadDash(true); });\n}\ndocument.getElementById('pAddL').onclick = async ev => { const mt = meta(); mt.link = document.getElementById('pLink').value.trim(); if (!mt.link) return msg('à¦†à¦—à§‡ à¦²à¦¿à¦‚à¦• paste à¦•à¦°à§à¦¨à¥¤', true); ev.target.disabled = true; try { const nid = await api('addPdfLink', PW, mt); toast('PDF à¦¯à§‹à¦— à¦¹à¦¯à¦¼à§‡à¦›à§‡ âœ“'); await loadDash(true); autoGen(nid, mt); } catch (er) { msg(er.message, true); ev.target.disabled = false; } };\npane.onclick = async e => {\nconst b = e.target.closest('button'); if (!b) return;\nconst p = pdfs.find(x => x.id === (b.dataset.gen || b.dataset.qv || b.dataset.mkx || b.dataset.pdel || b.dataset.pedit));\nif (b.dataset.gen) {\nconst m = modal('<h3>ðŸ¤– AI à¦¦à¦¿à¦¯à¦¼à§‡ à¦ªà§à¦°à¦¶à§à¦¨ à¦¬à¦¾à¦¨à¦¾à¦“</h3><p class=\"mute small\">\"' + esc(p.title) + '\" à¦ªà¦¡à¦¼à§‡ AI à¦ªà¦°à§€à¦•à§à¦·à¦¾à¦¯à¦¼ à¦†à¦¸à¦¾à¦° à¦®à¦¤à§‹ <b>à¦—à§à¦°à§à¦¤à§à¦¬à¦ªà§‚à¦°à§à¦£</b> MCQ (à¦‰à¦¤à§à¦¤à¦° + à¦¬à§à¦¯à¦¾à¦–à§à¦¯à¦¾ à¦¸à¦¹) à¦¬à¦¾à¦¨à¦¾à¦¬à§‡ — SSC/HSC/à¦­à¦°à§à¦¤à¦¿/BCS-à¦ à¦†à¦¸à§‡ à¦à¦®à¦¨ à¦ªà§à¦°à¦¶à§à¦¨à¥¤ à¦¬à§‡à¦¶à¦¿ à¦ªà§à¦°à¦¶à§à¦¨ (à§ªà§¦-à§«à§¦) à¦•à¦¯à¦¼à§‡à¦• à¦§à¦¾à¦ªà§‡ à¦¤à§ˆà¦°à¦¿ à¦¹à¦¯à¦¼, à¦à¦•à¦Ÿà§ à¦¬à§‡à¦¶à¦¿ à¦¸à¦®à¦¯à¦¼ à¦²à¦¾à¦—à§‡à¥¤ à¦¬à¦¡à¦¼ PDF à¦¹à¦²à§‡ à¦¬à§‡à¦¶à¦¿ à¦ªà§à¦°à¦¶à§à¦¨ à¦ªà¦¾à¦“à¦¯à¦¼à¦¾ à¦¯à¦¾à¦¯à¦¼à¥¤</p><label for=\"gN\">à¦•à¦¯à¦¼à¦Ÿà¦¾ à¦ªà§à¦°à¦¶à§à¦¨?</label><select id=\"gN\"><option>10</option><option selected>20</option><option>30</option><option>40</option><option>50</option></select>' +\n'<label for=\"gF\" style=\"margin-top:10px\">ðŸŽ¯ à¦¨à¦¿à¦°à§à¦¦à¦¿à¦·à§à¦Ÿ à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼/à¦Ÿà¦ªà¦¿à¦•/à¦ªà§ƒà¦·à§à¦
à¦¾ (optional)</label><input type=\"text\" id=\"gF\" placeholder=\"à¦–à¦¾à¦²à¦¿ à¦°à¦¾à¦–à¦²à§‡ à¦ªà§à¦°à§‹ PDF à¦¥à§‡à¦•à§‡ à¦¸à¦¬à¦šà§‡à¦¯à¦¼à§‡ à¦—à§à¦°à§à¦¤à§à¦¬à¦ªà§‚à¦°à§à¦£ à¦ªà§à¦°à¦¶à§à¦¨\">' +\n'<label class=\"switch\" style=\"margin-top:8px\"><input type=\"checkbox\" id=\"gX\" checked> ðŸ“ à¦ªà§à¦°à¦¶à§à¦¨à¦—à§à¦²à§‹ à¦¦à¦¿à¦¯à¦¼à§‡ à¦¸à¦¾à¦¥à§‡ à¦¸à¦¾à¦¥à§‡ à¦à¦•à¦Ÿà¦¾ à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦¬à¦¾à¦¨à¦¾à¦“ (à¦¦à§‡à¦–à§‡ Save à¦•à¦°à¦¬à§‡à¦¨)</label>' +\n(p.qcount ? '<label class=\"switch\" style=\"margin-top:8px\"><input type=\"checkbox\" id=\"gA\" checked> à¦†à¦—à§‡à¦° ' + p.qcount + ' à¦Ÿà¦¾ à¦ªà§à¦°à¦¶à§à¦¨ à¦°à§‡à¦–à§‡ à¦¨à¦¤à§à¦¨ à¦¯à§‹à¦— à¦•à¦°à§‹</label>' : '') + '<div id=\"gOut\"></div><div class=\"row\" style=\"margin-top:14px\"><button class=\"btn warm\" id=\"yes\">à¦¬à¦¾à¦¨à¦¾à¦“</button><button class=\"btn ghost\" id=\"no\">Cancel</button></div>');\nm.querySelector('#no').onclick = closeModal;\nm.querySelector('#yes').onclick = async ev => {\nev.target.disabled = true; m.querySelector('#no').disabled = true; m.querySelector('#gOut').innerHTML = '<p class=\"notice\" style=\"margin-top:12px\"></p>'; const stop = ticker(m.querySelector('#gOut p'), 'â³ AI PDF à¦ªà¦¡à¦¼à§‡ à¦ªà§à¦°à¦¶à§à¦¨ à¦¬à¦¾à¦¨à¦¾à¦šà§à¦›à§‡â€¦');\ntry {\nconst focus = m.querySelector('#gF').value.trim();\nconst r = await api('genPdfQuestions', PW, p.id, Number(m.querySelector('#gN').value), m.querySelector('#gA') ? m.querySelector('#gA').checked : false, focus); stop(); closeModal(); toast('âœ“ ' + r.added + ' à¦Ÿà¦¾ à¦ªà§à¦°à¦¶à§à¦¨ à¦¤à§ˆà¦°à¦¿ à¦¹à¦¯à¦¼à§‡à¦›à§‡ (à¦®à§‹à¦Ÿ ' + r.total + ')' + (r.subj ? ' Â· à¦¬à¦¿à¦·à¦¯à¦¼: ' + subLabel(r.subj) : '') + (r.chapter ? ' Â· ' + (r.chapter === '0' ? 'à¦ªà§à¦°à§‹ à¦¬à¦¿à¦·à¦¯à¦¼' : 'à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼ ' + bnNum(r.chapter)) : ''));\nif (m.querySelector('#gX').checked && r.fresh && r.fresh.length) { T.tab = 'new'; T.editing = { id: '', title: p.title + (focus ? ' - ' + focus : '') + ' - à¦—à§à¦°à§à¦¤à§à¦¬à¦ªà§‚à¦°à§à¦£ à¦ªà§à¦°à¦¶à§à¦¨', subject: focus, section: p.section, subj: p.subj, minutes: Math.max(5, Math.round(r.fresh.length * 0.75)), open: false, showResult: true, lock: true, questions: r.fresh }; renderDash(); toast('à¦ªà§à¦°à¦¶à§à¦¨à¦—à§à¦²à§‹ à¦ªà¦°à§€à¦•à§à¦·à¦¾à¦¯à¦¼ à¦¬à¦¸à¦¾à¦¨à§‹ à¦¹à¦¯à¦¼à§‡à¦›à§‡à¥¤ à¦¦à§‡à¦–à§‡ à¦¨à¦¿à¦¯à¦¼à§‡ \"Open\" à¦Ÿà¦¿à¦• à¦¦à¦¿à¦¯à¦¼à§‡ Save à¦•à¦°à§à¦¨à¥¤'); window.scrollTo(0, 0); }\nelse await loadDash(true);\n}\ncatch (er) { stop(); m.querySelector('#gOut').innerHTML = '<p class=\"notice err\" style=\"margin-top:12px\">' + esc(er.message) + '</p>'; ev.target.disabled = false; m.querySelector('#no').disabled = false; }\n};\n} else if (b.dataset.qv || b.dataset.mkx) {\nb.disabled = true;\nlet data; try { data = await api('getPdfQuestions', p.id); } catch (er) { toast(er.message); b.disabled = false; return; }\nb.disabled = false;\nif (b.dataset.mkx) { T.tab = 'new'; T.editing = { id: '', title: p.title + ' - Exam', subject: '', section: p.section, subj: p.subj, minutes: Math.max(5, Math.round(data.questions.length * 0.75)), open: false, showResult: true, lock: true, questions: data.questions }; renderDash(); toast('à¦ªà§à¦°à¦¶à§à¦¨à¦—à§à¦²à§‹ Exam à¦ à¦¬à¦¸à¦¾à¦¨à§‹ à¦¹à¦¯à¦¼à§‡à¦›à§‡à¥¤ à¦¦à§‡à¦–à§‡ Save à¦•à¦°à§à¦¨à¥¤'); return; }\nlet qs = data.questions;\nconst drawQ = () => {\nconst m = modal('<div class=\"row\" style=\"justify-content:space-between\"><h3>' + esc(p.title) + ' Â· ' + qs.length + ' à¦ªà§à¦°à¦¶à§à¦¨</h3><button class=\"btn sm ghost\" id=\"no\">Close</button></div>' +\nqs.map((q, i) => '<div class=\"qedit\" style=\"margin-top:12px\"><div class=\"row\" style=\"justify-content:space-between\"><b>à¦ªà§à¦°à¦¶à§à¦¨ ' + (i + 1) + '</b><div class=\"row\" style=\"gap:6px\"><button class=\"btn sm ghost\" data-eq=\"' + i + '\">âœï¸ Edit</button><button class=\"btn sm danger\" data-rq=\"' + i + '\">Remove</button></div></div><div style=\"font-weight:600;margin:4px 0;white-space:pre-wrap\">' + esc(q.q) + '</div>' + q.opts.map((o, j) => '<div class=\"small\"' + (j === q.correct ? ' style=\"color:var(--ok);font-weight:700\"' : '') + '>' + LETTERS[j] + '. ' + esc(o) + (j === q.correct ? ' âœ“' : '') + '</div>').join('') + (q.exp ? '<div class=\"exp small\"><b>ðŸ’¡ à¦¬à§à¦¯à¦¾à¦–à§à¦¯à¦¾</b>' + esc(q.exp) + '</div>' : '') + '</div>').join(''), true);\nm.querySelector('#no').onclick = () => { closeModal(); loadDash(true); };\nm.querySelectorAll('[data-eq]').forEach(x => x.onclick = () => {\nconst k = +x.dataset.eq, q = qs[k], box = x.closest('.qedit');\nbox.innerHTML = '<b>à¦ªà§à¦°à¦¶à§à¦¨ ' + (k + 1) + ' à¦à¦¡à¦¿à¦Ÿ</b><label>à¦ªà§à¦°à¦¶à§à¦¨</label><textarea class=\"eqq\" rows=\"2\">' + esc(q.q) + '</textarea>' + q.opts.map((o, j) => '<div class=\"row\" style=\"gap:6px;margin-top:6px;flex-wrap:nowrap\"><input type=\"radio\" name=\"eqc\" value=\"' + j + '\"' + (j === q.correct ? ' checked' : '') + ' aria-label=\"Correct\"><input type=\"text\" class=\"eqo\" value=\"' + esc(o) + '\"></div>').join('') + '<label>à¦¬à§à¦¯à¦¾à¦–à§à¦¯à¦¾</label><textarea class=\"eqe\" rows=\"2\">' + esc(q.exp || '') + '</textarea><div class=\"row\" style=\"margin-top:8px\"><button class=\"btn sm\" data-eqs=\"1\">Save âœ“</button><button class=\"btn sm ghost\" data-eqc=\"1\">Cancel</button></div>';\nbox.querySelector('[data-eqc]').onclick = drawQ;\nbox.querySelector('[data-eqs]').onclick = async () => {\nconst nq = Object.assign({}, q, { q: box.querySelector('.eqq').value.trim(), opts: [...box.querySelectorAll('.eqo')].map(i2 => i2.value.trim()), correct: Number((box.querySelector('input[name=eqc]:checked') || { value: q.correct }).value), exp: box.querySelector('.eqe').value.trim() });\nconst all = qs.slice(); all[k] = nq;\ntry { await api('setPdfQuestions', PW, p.id, all); qs = all; toast('Saved âœ“'); drawQ(); } catch (er) { toast(er.message); }\n};\n});\nm.querySelectorAll('[data-rq]').forEach(x => x.onclick = async () => { qs = qs.filter((_, k) => k !== +x.dataset.rq); try { await api('setPdfQuestions', PW, p.id, qs); p.qcount = qs.length; toast('Removed'); drawQ(); } catch (er) { toast(er.message); } });\n};\ndrawQ();\n} else if (b.dataset.pedit) {\nconst m = modal('<h3>âœï¸ PDF à¦à¦° à¦¨à¦¾à¦® / Section / à¦¬à¦¿à¦·à¦¯à¦¼ / à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼</h3><label for=\"eT\">à¦¨à¦¾à¦®</label><input type=\"text\" id=\"eT\" value=\"' + esc(p.title) + '\"><div class=\"f2\" style=\"margin-top:10px\"><div><label for=\"eSec\">Section</label><select id=\"eSec\">' + secOpts(secKey(p.section)) + '</select></div><div><label for=\"eSub\">à¦¬à¦¿à¦·à¦¯à¦¼</label><select id=\"eSub\">' + subOptions(secKey(p.section), secSubs(secKey(p.section)).includes(subKey(p.subj)) ? subKey(p.subj) : secSubs(secKey(p.section))[0]) + '</select></div><div><label for=\"eCh\">à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼</label><select id=\"eCh\"><option value=\"\">à¦¨à¦¾à¦® à¦¥à§‡à¦•à§‡ à¦¬à§à¦à§‡ à¦¨à¦¾à¦“</option><option value=\"0\"' + (p.chapter === '0' ? ' selected' : '') + '>ðŸ“š à¦ªà§à¦°à§‹ à¦¬à¦¿à¦·à¦¯à¦¼</option>' + Array.from({ length: 30 }, (_, i) => '<option value=\"' + (i + 1) + '\"' + (String(p.chapter) === String(i + 1) ? ' selected' : '') + '>à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼ ' + bnNum(i + 1) + '</option>').join('') + '</select></div></div><div class=\"row\" style=\"margin-top:14px\"><button class=\"btn\" id=\"yes\">Save âœ“</button><button class=\"btn ghost\" id=\"no\">Cancel</button></div>');\nm.querySelector('#eSec').onchange = e => { const v = m.querySelector('#eSub').value; m.querySelector('#eSub').innerHTML = subOptions(e.target.value, secSubs(e.target.value).includes(v) ? v : secSubs(e.target.value)[0]); };\nm.querySelector('#no').onclick = closeModal;\nm.querySelector('#yes').onclick = async ev => { ev.target.disabled = true; try { await api('setPdfMeta', PW, p.id, { title: m.querySelector('#eT').value.trim(), section: m.querySelector('#eSec').value, subj: m.querySelector('#eSub').value, chapter: m.querySelector('#eCh').value }); closeModal(); toast('Saved âœ“'); await loadDash(true); } catch (er) { toast(er.message); ev.target.disabled = false; } };\n} else if (b.dataset.pdel) {\nconst m = modal('<h3>\"' + esc(p.title) + '\" à¦®à§à¦›à¦¬à§‡à¦¨?</h3><p class=\"mute\">à¦“à¦¯à¦¼à§‡à¦¬à¦¸à¦¾à¦‡à¦Ÿ à¦¥à§‡à¦•à§‡ à¦¸à¦°à§‡ à¦¯à¦¾à¦¬à§‡à¥¤ à¦«à¦¾à¦‡à¦²à¦Ÿà¦¾ à¦†à¦ªà¦¨à¦¾à¦° Google Drive à¦ à¦¥à§‡à¦•à§‡ à¦¯à¦¾à¦¬à§‡à¥¤</p><div class=\"row\"><button class=\"btn warm\" id=\"yes\">Delete</button><button class=\"btn ghost\" id=\"no\">Cancel</button></div>');\nm.querySelector('#no').onclick = closeModal;\nm.querySelector('#yes').onclick = async () => { closeModal(); try { await api('deletePdf', PW, p.id); toast('Deleted'); await loadDash(true); } catch (er) { toast(er.message); } };\n}\n};\n}\n\n/* ---------- ðŸ” teacher security card (Control tab) ---------- */\nfunction secCard() {\nconst pane = document.getElementById('pane'); if (!pane || document.getElementById('secC')) return;\npane.insertAdjacentHTML('beforeend', '<div class=\"card\" id=\"secC\" style=\"max-width:820px;margin-top:18px\"><h2>ðŸ” à¦¨à¦¿à¦°à¦¾à¦ªà¦¤à§à¦¤à¦¾</h2><ul class=\"small\" style=\"margin:8px 0 12px;padding-left:18px;line-height:1.7\">' +\n'<li>à¦ªà¦¾à¦¸à¦“à¦¯à¦¼à¦¾à¦°à§à¦¡ à¦à¦–à¦¨ à¦—à§‹à¦ªà¦¨ à¦•à§‹à¦¡ (hash) à¦•à¦°à§‡ à¦°à¦¾à¦–à¦¾ à¦¹à¦¯à¦¼, à¦•à§‡à¦‰ Script à¦¦à§‡à¦–à§‡à¦“ à¦†à¦¸à¦² à¦ªà¦¾à¦¸à¦“à¦¯à¦¼à¦¾à¦°à§à¦¡ à¦œà¦¾à¦¨à¦¤à§‡ à¦ªà¦¾à¦°à¦¬à§‡ à¦¨à¦¾à¥¤</li>' +\n'<li>à¦•à§‡à¦‰ à¦¬à¦¾à¦°à¦¬à¦¾à¦° à¦­à§à¦² à¦ªà¦¾à¦¸à¦“à¦¯à¦¼à¦¾à¦°à§à¦¡ à¦¦à¦¿à¦²à§‡ à§§à§« à¦®à¦¿à¦¨à¦¿à¦Ÿà§‡à¦° à¦œà¦¨à§à¦¯ à¦²à¦—à¦‡à¦¨ à¦¬à¦¨à§à¦§ à¦¹à¦¯à¦¼à§‡ à¦¯à¦¾à¦¯à¦¼à¥¤ Student à¦à¦° PIN à§® à¦¬à¦¾à¦° à¦­à§à¦² à¦¦à¦¿à¦²à§‡à¦“ à§§à§« à¦®à¦¿à¦¨à¦¿à¦Ÿ à¦¬à¦¨à§à¦§à¥¤</li>' +\n'<li>à¦ªà¦¾à¦¸à¦“à¦¯à¦¼à¦¾à¦°à§à¦¡ à¦­à§à¦²à§‡ à¦—à§‡à¦²à§‡: Apps Script â†’ Project Settings â†’ Script Properties à¦ <b>TEACHER_PW</b> à¦¨à¦¾à¦®à§‡ à¦¨à¦¤à§à¦¨ à¦ªà¦¾à¦¸à¦“à¦¯à¦¼à¦¾à¦°à§à¦¡ à¦²à¦¿à¦–à§‡ Save à¦•à¦°à§à¦¨à¥¤</li></ul>' +\n'<h3 style=\"margin-bottom:8px\">à¦ªà¦¾à¦¸à¦“à¦¯à¦¼à¦¾à¦°à§à¦¡ à¦¬à¦¦à¦²à¦¾à¦¨</h3><div class=\"f2\"><div><label for=\"cpO\">à¦à¦–à¦¨à¦•à¦¾à¦° à¦ªà¦¾à¦¸à¦“à¦¯à¦¼à¦¾à¦°à§à¦¡</label><input type=\"password\" id=\"cpO\" autocomplete=\"current-password\"></div><div><label for=\"cpN\">à¦¨à¦¤à§à¦¨ à¦ªà¦¾à¦¸à¦“à¦¯à¦¼à¦¾à¦°à§à¦¡ (à¦•à¦®à¦ªà¦•à§à¦·à§‡ à§¬ à¦…à¦•à§à¦·à¦°)</label><input type=\"password\" id=\"cpN\" autocomplete=\"new-password\"></div></div>' +\n'<div class=\"row\" style=\"margin-top:12px\"><button class=\"btn\" id=\"cpGo\">ðŸ” à¦ªà¦¾à¦¸à¦“à¦¯à¦¼à¦¾à¦°à§à¦¡ à¦¬à¦¦à¦²à¦¾à¦“</button><button class=\"btn ghost\" id=\"cpOut\">ðŸšª à¦à¦‡ à¦¡à¦¿à¦­à¦¾à¦‡à¦¸ à¦¥à§‡à¦•à§‡ à¦²à¦—à¦†à¦‰à¦Ÿ</button></div></div>');\ndocument.getElementById('cpGo').onclick = async ev => {\nconst o = document.getElementById('cpO').value, n = document.getElementById('cpN').value;\nif (n.length < 6) return toast('à¦¨à¦¤à§à¦¨ à¦ªà¦¾à¦¸à¦“à¦¯à¦¼à¦¾à¦°à§à¦¡ à¦•à¦®à¦ªà¦•à§à¦·à§‡ à§¬ à¦…à¦•à§à¦·à¦°à§‡à¦° à¦¦à¦¿à¦¨');\nev.target.disabled = true;\ntry { await api('changePassword', o, n); PW = n; ss.set('pw', n); toast('âœ“ à¦ªà¦¾à¦¸à¦“à¦¯à¦¼à¦¾à¦°à§à¦¡ à¦¬à¦¦à¦²à¦¾à¦¨à§‹ à¦¹à¦¯à¦¼à§‡à¦›à§‡'); document.getElementById('cpO').value = document.getElementById('cpN').value = ''; }\ncatch (e) { toast(e.message); }\nev.target.disabled = false;\n};\ndocument.getElementById('cpOut').onclick = () => { const b = document.getElementById('logout'); if (b) b.click(); };\n}\nfunction paneControl() {\nconst d = T.data, f = Object.assign({ qbOn: true, pdfOn: true, autoExp: true, stuGen: true, aiChat: true, profiles: true, courseOn: true, engOn: true, studyOn: true, guardOn: true, homeChat: true, matesOn: true, autoGuard: false, approval: false, sections: ['ssc', 'hsc', 'admission', 'bcs'] }, d.flags || {});\nconst row = (k, on, title, sub) => '<label class=\"ctl\"><input type=\"checkbox\" data-fl=\"' + k + '\"' + (on ? ' checked' : '') + '><div><b>' + title + '</b><span>' + sub + '</span></div></label>';\nsetTimeout(secCard, 0);\ndocument.getElementById('pane').innerHTML = '<div class=\"card\" style=\"max-width:820px;margin-bottom:18px\"><h2>âš™ï¸ à¦“à¦¯à¦¼à§‡à¦¬à¦¸à¦¾à¦‡à¦Ÿ à¦•à¦¨à§à¦Ÿà§à¦°à§‹à¦²</h2><p class=\"mute small\" style=\"margin:6px 0 6px\">à¦ªà§à¦°à§‹ à¦“à¦¯à¦¼à§‡à¦¬à¦¸à¦¾à¦‡à¦Ÿ à¦†à¦ªà¦¨à¦¾à¦° à¦¹à¦¾à¦¤à§‡à¥¤ à¦Ÿà¦¿à¦• à¦¦à¦¿à¦²à§‡ à¦šà¦¾à¦²à§, à¦Ÿà¦¿à¦• à¦¤à§à¦²à¦²à§‡ à¦¬à¦¨à§à¦§à¥¤ à¦¸à¦¾à¦¥à§‡ à¦¸à¦¾à¦¥à§‡ Save à¦¹à¦¯à¦¼à¥¤</p>' +\n'<h3 style=\"margin:14px 0 0\">à¦¸à§‡à¦•à¦¶à¦¨ (Student à¦°à¦¾ à¦•à§‹à¦¨à¦—à§à¦²à§‹ à¦¦à§‡à¦–à¦¬à§‡)</h3>' + SECTIONS.filter(([k]) => k !== 'other').map(([k, ic, l]) => row('sec:' + k, f.sections.includes(k), ic + ' ' + l, l + ' à¦à¦° à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦†à¦° PDF à¦¦à§‡à¦–à¦¾à¦¬à§‡')).join('') +\n'<h3 style=\"margin:18px 0 0\">à¦«à¦¿à¦šà¦¾à¦°</h3>' +\nrow('aiOn', d.aiOn, 'ðŸ¤– AI (à¦¸à¦¬ AI à¦«à¦¿à¦šà¦¾à¦°)', 'à¦¬à¦¨à§à¦§ à¦•à¦°à¦²à§‡ à¦•à§‹à¦¨à§‹ AI à¦•à¦¾à¦œ à¦•à¦°à¦¬à§‡ à¦¨à¦¾' + (d.aiKey ? '' : ' Â· âš
 à¦†à¦—à§‡ \"ðŸ¤– AI\" à¦Ÿà§à¦¯à¦¾à¦¬à§‡ key à¦¦à¦¿à¦¨')) +\nrow('aiChat', f.aiChat, 'ðŸ’¬ AI à¦šà§à¦¯à¦¾à¦Ÿà¦¬à¦Ÿ à¦“ \"AI à¦¦à¦¿à¦¯à¦¼à§‡ à¦¬à§à¦à§‡ à¦¨à¦¾à¦“\" à¦¬à¦¾à¦Ÿà¦¨', 'Student à¦°à¦¾ AI à¦•à§‡ à¦ªà¦¡à¦¼à¦¾à¦° à¦ªà§à¦°à¦¶à§à¦¨ à¦•à¦°à¦¤à§‡ à¦ªà¦¾à¦°à¦¬à§‡') +\nrow('autoExp', f.autoExp, 'ðŸ’¡ à¦­à§à¦²/à¦–à¦¾à¦²à¦¿ à¦ªà§à¦°à¦¶à§à¦¨à§‡ à¦…à¦Ÿà§‹ à¦¬à§à¦¯à¦¾à¦–à§à¦¯à¦¾', 'à¦†à¦ªà¦¨à¦¿ à¦¬à§à¦¯à¦¾à¦–à§à¦¯à¦¾ à¦¨à¦¾ à¦²à¦¿à¦–à¦²à§‡ AI à¦¨à¦¿à¦œà§‡ à¦¥à§‡à¦•à§‡ à¦¬à§à¦¯à¦¾à¦–à§à¦¯à¦¾ à¦²à¦¿à¦–à§‡ à¦¦à§‡à¦¬à§‡ (à¦à¦•à¦¬à¦¾à¦° à¦²à¦¿à¦–à¦²à§‡ à¦ªà¦°à§‡ à¦¸à¦¬à¦¾à¦‡ à¦¸à¦¾à¦¥à§‡ à¦¸à¦¾à¦¥à§‡ à¦ªà¦¾à¦¬à§‡)') +\nrow('qbOn', f.qbOn, 'ðŸ—‚ à¦ªà§à¦°à¦¶à§à¦¨ à¦¬à§à¦¯à¦¾à¦‚à¦•', 'à¦¸à§‡à¦•à¦¶à¦¨ â†’ à¦¬à¦¿à¦·à¦¯à¦¼ â†’ à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼ à¦…à¦¨à§à¦¯à¦¾à¦¯à¦¼à§€ à¦¸à¦¬ à¦ªà§à¦°à¦¶à§à¦¨ à¦à¦• à¦œà¦¾à¦¯à¦¼à¦—à¦¾à¦¯à¦¼, à¦‰à¦¤à§à¦¤à¦° à¦“ à¦¬à§à¦¯à¦¾à¦–à§à¦¯à¦¾à¦¸à¦¹') +\nrow('pdfOn', f.pdfOn, 'ðŸ“š PDF à¦¸à§‡à¦•à¦¶à¦¨', 'Student à¦°à¦¾ PDF à¦ªà¦¡à¦¼à¦¬à§‡ à¦“ PDF à¦¥à§‡à¦•à§‡ à¦ªà§à¦°à§à¦¯à¦¾à¦•à¦Ÿà¦¿à¦¸ à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦¦à§‡à¦¬à§‡') +\nrow('stuGen', f.stuGen, 'ðŸ¤– Student à¦¨à¦¿à¦œà§‡ PDF à¦¥à§‡à¦•à§‡ AI à¦ªà§à¦°à¦¶à§à¦¨ à¦¬à¦¾à¦¨à¦¾à¦¤à§‡ à¦ªà¦¾à¦°à¦¬à§‡', 'à¦¬à¦¨à§à¦§ à¦•à¦°à¦²à§‡ à¦¶à§à¦§à§ à¦†à¦ªà¦¨à¦¿ à¦ªà§à¦°à¦¶à§à¦¨ à¦¬à¦¾à¦¨à¦¾à¦¬à§‡à¦¨') +\nrow('profiles', f.profiles, 'ðŸ‘¤ à¦¨à¦¤à§à¦¨ Student à¦ªà§à¦°à§‹à¦«à¦¾à¦‡à¦² à¦¬à¦¾à¦¨à¦¾à¦¨à§‹', 'à¦¬à¦¨à§à¦§ à¦•à¦°à¦²à§‡ à¦¨à¦¤à§à¦¨ à¦•à§‡à¦‰ à¦ªà§à¦°à§‹à¦«à¦¾à¦‡à¦² à¦¬à¦¾à¦¨à¦¾à¦¤à§‡ à¦ªà¦¾à¦°à¦¬à§‡ à¦¨à¦¾') +\nrow('requireProfile', d.requireProfile, 'ðŸ” à¦¶à§à¦§à§ à¦ªà§à¦°à§‹à¦«à¦¾à¦‡à¦²-à¦•à¦°à¦¾ student à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦¦à¦¿à¦¤à§‡ à¦ªà¦¾à¦°à¦¬à§‡', 'à¦…à¦šà§‡à¦¨à¦¾ à¦•à§‡à¦‰ à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦¦à¦¿à¦¤à§‡ à¦ªà¦¾à¦°à¦¬à§‡ à¦¨à¦¾') +\nrow('homeChat', f.homeChat, 'ðŸ¤– Home à¦ªà§‡à¦œà§‡ AI à¦šà§à¦¯à¦¾à¦Ÿà¦¬à¦Ÿ à¦¬à¦¾à¦Ÿà¦¨', 'à¦¸à¦¬ à¦ªà§‡à¦œà§‡à¦° à¦•à§‹à¦£à¦¾à¦¯à¦¼ ðŸ¤– à¦¬à¦¾à¦Ÿà¦¨ à¦¥à¦¾à¦•à¦¬à§‡, à¦šà¦¾à¦ªà¦²à§‡à¦‡ AI à¦•à§‡ à¦ªà§à¦°à¦¶à§à¦¨ à¦•à¦°à¦¾ à¦¯à¦¾à¦¬à§‡') +\nrow('courseOn', f.courseOn, 'ðŸŽ“ à¦…à¦¨à¦²à¦¾à¦‡à¦¨ à¦•à§‹à¦°à§à¦¸', 'Student à¦°à¦¾ à¦†à¦ªà¦¨à¦¾à¦° à¦•à§‹à¦°à§à¦¸à§‡à¦° à¦•à§à¦²à¦¾à¦¸, à¦¨à§‹à¦Ÿ à¦†à¦° à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦¦à§‡à¦–à¦¬à§‡') +\nrow('engOn', f.engOn, 'ðŸ‡¬ðŸ‡§ English à¦¶à§‡à¦–à¦¾ à¦¸à§‡à¦•à¦¶à¦¨', 'Grammar, à¦‰à¦šà§à¦šà¦¾à¦°à¦£, à¦¬à¦¾à¦‚à¦²à¦¾ à¦¸à¦¹ English à¦—à¦²à§à¦ª, à¦¶à¦¬à§à¦¦') +\nrow('studyOn', f.studyOn, 'ðŸ“… à¦°à§à¦Ÿà¦¿à¦¨, à¦ªà¦¡à¦¼à¦¾à¦° à¦—à¦¾à¦‡à¦¡ à¦“ à¦®à§‹à¦Ÿà¦¿à¦­à§‡à¦¶à¦¨', 'Student à¦°à¦¾ à¦¨à¦¿à¦œà§‡à¦° à¦ªà¦¡à¦¼à¦¾à¦° à¦°à§à¦Ÿà¦¿à¦¨ à¦¬à¦¾à¦¨à¦¾à¦¬à§‡, à¦«à§‹à¦•à¦¾à¦¸ à¦Ÿà¦¾à¦‡à¦®à¦¾à¦°, à¦ªà§à¦°à¦¤à¦¿à¦¦à¦¿à¦¨à§‡à¦° à¦…à¦¨à§à¦ªà§à¦°à§‡à¦°à¦£à¦¾') +\nrow('matesOn', f.matesOn, 'ðŸ‘¥ à¦à¦•à¦¸à¦¾à¦¥à§‡ à¦ªà¦¡à¦¼à¦¿ (study-together)', 'Student à¦°à¦¾ à¦à¦•à§‡ à¦…à¦ªà¦°à§‡à¦° à¦ªà¦¡à¦¼à¦¾à¦° à¦¸à¦®à¦¯à¦¼ (à¦•à§‡ à¦•à¦¤ à¦ªà¦¡à¦¼à¦›à§‡, à¦•à§‡ à¦à¦–à¦¨ à¦ªà¦¡à¦¼à¦›à§‡) à¦¦à§‡à¦–à¦¬à§‡ à¦†à¦° Ping à¦•à¦°à§‡ à¦ªà¦¡à¦¼à¦¤à§‡ à¦¡à¦¾à¦•à¦¬à§‡à¥¤ à¦¬à¦¨à§à¦§ à¦°à¦¾à¦–à¦²à§‡ à¦•à§‡à¦‰ à¦…à¦¨à§à¦¯à§‡à¦° à¦¤à¦¥à§à¦¯ à¦¦à§‡à¦–à¦¬à§‡ à¦¨à¦¾à¥¤') +\n'<h3 style=\"margin:18px 0 0\">ðŸ” Student à¦…à¦¨à§à¦®à§‹à¦¦à¦¨</h3>' +\nrow('approval', f.approval, 'ðŸ” à¦¨à¦¤à§à¦¨ student à¦•à§‡ à¦†à¦®à¦¿ Accept à¦•à¦°à¦²à§‡ à¦¤à¦¬à§‡à¦‡ à¦¸à¦¬ à¦¬à§à¦¯à¦¬à¦¹à¦¾à¦° à¦•à¦°à¦¤à§‡ à¦ªà¦¾à¦°à¦¬à§‡', 'à¦¨à¦¤à§à¦¨ à¦ªà§à¦°à§‹à¦«à¦¾à¦‡à¦² à¦¬à¦¾à¦¨à¦¾à¦²à§‡ Students à¦Ÿà§à¦¯à¦¾à¦¬à§‡ \"à¦…à¦ªà§‡à¦•à§à¦·à¦¾à¦¯à¦¼\" à¦¦à§‡à¦–à¦¾à¦¬à§‡à¥¤ à¦¶à§à¦§à§ à¦ªà§à¦°à¦¥à¦®à¦¬à¦¾à¦° Accept à¦²à¦¾à¦—à§‡à¥¤ à¦ªà¦°à§‡à¦“ à¦¯à§‡à¦•à§‹à¦¨à§‹ à¦¸à¦®à¦¯à¦¼ Block à¦•à¦°à¦¤à§‡ à¦ªà¦¾à¦°à¦¬à§‡à¦¨à¥¤ à¦†à¦—à§‡à¦° à¦ªà§à¦°à§‹à¦«à¦¾à¦‡à¦²à¦—à§à¦²à§‹ à¦†à¦—à§‡à¦° à¦®à¦¤à§‹à¦‡ à¦šà¦²à¦¬à§‡à¥¤') +\n'<h3 style=\"margin:18px 0 0\">ðŸ‘ª à¦…à¦­à¦¿à¦­à¦¾à¦¬à¦• (Guardian)</h3>' +\nrow('guardOn', f.guardOn, 'ðŸ‘ª à¦…à¦­à¦¿à¦­à¦¾à¦¬à¦• à¦ªà§‡à¦œ', 'à¦…à¦­à¦¿à¦­à¦¾à¦¬à¦• à¦¸à¦¨à§à¦¤à¦¾à¦¨à§‡à¦° à¦°à§‹à¦² + PIN à¦¦à¦¿à¦¯à¦¼à§‡ à¦¸à¦¬ à¦®à¦¾à¦°à§à¦•, à¦…à¦¬à¦¸à§à¦¥à¦¾à¦¨ à¦†à¦° à¦…à¦—à§à¦°à¦—à¦¤à¦¿à¦° à¦—à§à¦°à¦¾à¦« à¦¦à§‡à¦–à¦¬à§‡à¦¨') +\nrow('autoGuard', f.autoGuard, 'ðŸ“§ à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦¶à§‡à¦· à¦¹à¦²à§‡à¦‡ à¦®à¦¾à¦°à§à¦• à¦…à¦­à¦¿à¦­à¦¾à¦¬à¦•à§‡à¦° à¦•à¦¾à¦›à§‡ à¦…à¦Ÿà§‹ à¦¯à¦¾à¦¬à§‡', 'Student à¦ªà§à¦°à§‹à¦«à¦¾à¦‡à¦²à§‡ à¦…à¦­à¦¿à¦­à¦¾à¦¬à¦•à§‡à¦° à¦‡à¦®à§‡à¦‡à¦² à¦¦à¦¿à¦²à§‡, à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦œà¦®à¦¾ à¦¦à§‡à¦“à¦¯à¦¼à¦¾à¦° à¦¸à¦¾à¦¥à§‡ à¦¸à¦¾à¦¥à§‡ à¦®à¦¾à¦°à§à¦• à¦‡à¦®à§‡à¦‡à¦²à§‡ à¦šà¦²à§‡ à¦¯à¦¾à¦¬à§‡ (Gmail à¦¦à¦¿à¦¨à§‡ ~à§§à§¦à§¦à¦Ÿà¦¾)à¥¤ à¦¬à¦¨à§à¦§ à¦¥à¦¾à¦•à¦²à§‡ ðŸ“Š Results à¦¥à§‡à¦•à§‡ à¦¨à¦¿à¦œà§‡ à¦ªà¦¾à¦
à¦¾à¦¤à§‡ à¦ªà¦¾à¦°à¦¬à§‡à¦¨ (WhatsApp / SMS / à¦‡à¦®à§‡à¦‡à¦²)à¥¤') + '</div>' +\n'<div class=\"card\" style=\"max-width:820px\"><h3>à¦†à¦°à§‹ à¦¯à¦¾ à¦¯à¦¾ à¦†à¦ªà¦¨à¦¿ à¦¨à¦¿à¦¯à¦¼à¦¨à§à¦¤à§à¦°à¦£ à¦•à¦°à§‡à¦¨</h3><ul style=\"margin:8px 0 0;padding-left:20px;line-height:1.9\"><li>ðŸ“‹ My exams: à¦ªà¦°à§€à¦•à§à¦·à¦¾ Open/Close, Edit, Duplicate, Delete, à¦¨à§‹à¦Ÿà¦¿à¦¶</li><li>ðŸ“Š Results: à¦®à¦¾à¦°à§à¦• à¦¦à§‡à¦“à¦¯à¦¼à¦¾, Retake, ðŸ’¬ à¦®à§‡à¦¸à§‡à¦œ, à¦°à§‡à¦œà¦¾à¦²à§à¦Ÿ Copy</li><li>ðŸ“š PDF: PDF à¦¯à§‹à¦—/à¦®à§à¦›à¦¾, AI à¦ªà§à¦°à¦¶à§à¦¨, à¦ªà§à¦°à¦¶à§à¦¨ à¦®à§à¦›à¦¾, Exam à¦¬à¦¾à¦¨à¦¾à¦¨à§‹</li><li>ðŸ‘¥ Students: Block/Unblock, PIN reset</li><li>ðŸ‘¤ My profile: à¦¨à¦¾à¦®, à¦›à¦¬à¦¿, à¦«à§‹à¦¨, à¦‡à¦®à§‡à¦‡à¦², à¦ªà¦¡à¦¼à¦¾à¦¶à§‹à¦¨à¦¾</li></ul></div>';\ndocument.querySelectorAll('[data-fl]').forEach(c => c.onchange = async () => {\nconst k = c.dataset.fl, o = {};\nif (k.startsWith('sec:')) { const set = new Set(f.sections); c.checked ? set.add(k.slice(4)) : set.delete(k.slice(4)); f.sections = SECTIONS.map(x => x[0]).filter(x => set.has(x)); o.sections = f.sections; }\nelse o[k] = c.checked;\ntry { await api('setAccess', PW, o); if (k === 'aiOn') d.aiOn = c.checked; else if (k === 'requireProfile') d.requireProfile = c.checked; else if (!k.startsWith('sec:')) f[k] = c.checked; d.flags = f; SITE.flags = f; SITE.aiOn = d.aiOn && d.aiKey; toast((c.checked ? 'à¦šà¦¾à¦²à§ âœ“' : 'à¦¬à¦¨à§à¦§')); }\ncatch (er) { c.checked = !c.checked; toast(er.message); }\n});\n}\n\n/* ================= v3 extras: tools, courses, English, study, guardian, teacher dashboard ================= */\n\n/* ---------- daily motivation + streak ---------- */\nconst QUOTES = [\n'à¦†à¦œà¦•à§‡à¦° à¦à¦•à¦Ÿà§ à¦ªà¦¡à¦¼à¦¾, à¦•à¦¾à¦²à¦•à§‡à¦° à¦¬à¦¡à¦¼ à¦¸à¦¾à¦«à¦²à§à¦¯à¥¤ ðŸ“š', 'à¦­à§à¦² à¦•à¦°à¦¾ à¦¦à§‹à¦· à¦¨à¦¾, à¦­à§à¦² à¦¥à§‡à¦•à§‡ à¦¨à¦¾ à¦¶à§‡à¦–à¦¾à¦‡ à¦¦à§‹à¦·à¥¤ ðŸ’¡', 'à¦ªà§à¦°à¦¤à¦¿à¦¦à¦¿à¦¨ à§§% à¦­à¦¾à¦²à§‹ à¦¹à¦“, à¦à¦• à¦¬à¦›à¦°à§‡ à¦¤à§à¦®à¦¿ à¦…à¦¨à§à¦¯ à¦®à¦¾à¦¨à§à¦·à¥¤ ðŸš€',\n'à¦•à¦
à¦¿à¦¨ à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼à¦Ÿà¦¾ à¦†à¦—à§‡ à¦ªà¦¡à¦¼à§‹, à¦¬à¦¾à¦•à¦¿à¦—à§à¦²à§‹ à¦¸à¦¹à¦œ à¦²à¦¾à¦—à¦¬à§‡à¥¤ ðŸ’ª', 'à¦¸à§à¦¬à¦ªà§à¦¨ à¦¬à¦¡à¦¼ à¦°à¦¾à¦–à§‹, à¦•à¦¿à¦¨à§à¦¤à§ à¦†à¦œà¦•à§‡à¦° à¦•à¦¾à¦œà¦Ÿà¦¾ à¦›à§‹à¦Ÿ à¦•à¦°à§‡ à¦¶à§à¦°à§ à¦•à¦°à§‹à¥¤ âœ¨', 'à¦®à§‹à¦¬à¦¾à¦‡à¦² à¦¦à§‚à¦°à§‡ à¦°à¦¾à¦–à§‹ à§¨à§« à¦®à¦¿à¦¨à¦¿à¦Ÿ, à¦¦à§‡à¦–à§‹ à¦•à¦¤ à¦ªà¦¡à¦¼à¦¾ à¦¹à¦¯à¦¼! â±',\n'à¦¯à§‡ à¦ªà§à¦°à¦¤à¦¿à¦¦à¦¿à¦¨ à¦°à¦¿à¦­à¦¿à¦¶à¦¨ à¦¦à§‡à¦¯à¦¼, à¦¸à§‡ à¦ªà¦°à§€à¦•à§à¦·à¦¾à¦° à¦¹à¦²à§‡ à¦­à¦¯à¦¼ à¦ªà¦¾à¦¯à¦¼ à¦¨à¦¾à¥¤ ðŸ§
', 'à¦¤à§à¦²à¦¨à¦¾ à¦•à¦°à§‹ à¦—à¦¤à¦•à¦¾à¦²à§‡à¦° à¦¨à¦¿à¦œà§‡à¦° à¦¸à¦¾à¦¥à§‡, à¦…à¦¨à§à¦¯à§‡à¦° à¦¸à¦¾à¦¥à§‡ à¦¨à¦¾à¥¤ ðŸŒ±', 'Success is the sum of small efforts, repeated day in and day out.',\n'à¦ªà¦°à¦¿à¦¶à§à¦°à¦® à¦•à¦–à¦¨à§‹ à¦¬à§ƒà¦¥à¦¾ à¦¯à¦¾à¦¯à¦¼ à¦¨à¦¾à¥¤ à¦†à¦œà¦“ à¦à¦•à¦Ÿà§ à¦šà§‡à¦·à§à¦Ÿà¦¾ à¦•à¦°à§‹à¥¤ ðŸŒŸ', 'à¦®à¦¡à§‡à¦² à¦Ÿà§‡à¦¸à§à¦Ÿ à¦¦à¦¾à¦“, à¦¨à¦¿à¦œà§‡à¦° à¦¦à§à¦°à§à¦¬à¦² à¦œà¦¾à¦¯à¦¼à¦—à¦¾ à¦–à§à¦à¦œà§‡ à¦¬à§‡à¦° à¦•à¦°à§‹à¥¤ ðŸŽ¯', 'Don\\'t stop when you\\'re tired. Stop when you\\'re done.',\n'à¦¬à§à¦à§‡ à¦ªà¦¡à¦¼à§‹, à¦®à§à¦–à¦¸à§à¦¥ à¦¨à¦¯à¦¼à¥¤ à¦¬à§‹à¦à¦¾ à¦œà¦¿à¦¨à¦¿à¦¸ à¦­à§‹à¦²à¦¾ à¦¯à¦¾à¦¯à¦¼ à¦¨à¦¾à¥¤ ðŸ“–', 'à¦˜à§à¦® à¦
à¦¿à¦• à¦°à¦¾à¦–à§‹, à¦®à¦¾à¦¥à¦¾ à¦
à¦¿à¦• à¦¥à¦¾à¦•à¦¬à§‡, à¦ªà¦¡à¦¼à¦¾à¦“ à¦®à¦¨à§‡ à¦¥à¦¾à¦•à¦¬à§‡à¥¤ ðŸ˜´', 'à¦†à¦œà¦•à§‡ à¦¯à¦¾ à¦ªà¦¡à¦¼à¦¬à§‡, à¦°à¦¾à¦¤à§‡ à¦˜à§à¦®à¦¾à¦¨à§‹à¦° à¦†à¦—à§‡ à§« à¦®à¦¿à¦¨à¦¿à¦Ÿ à¦®à¦¨à§‡ à¦•à¦°à§‹à¥¤ ðŸ”',\n'The expert in anything was once a beginner.', 'à¦›à§‹à¦Ÿ à¦²à¦•à§à¦·à§à¦¯ à¦
à¦¿à¦• à¦•à¦°à§‹: à¦†à¦œ à§¨à§¦à¦Ÿà¦¾ MCQ, à¦•à¦¾à¦² à§¨à§«à¦Ÿà¦¾à¥¤ ðŸ“ˆ', 'à¦¤à§‹à¦®à¦¾à¦° à¦ªà¦°à¦¿à¦¶à§à¦°à¦®à¦‡ à¦¤à§‹à¦®à¦¾à¦° à¦ªà¦°à¦¿à¦šà¦¯à¦¼à¥¤ ðŸ†', 'à¦¹à¦¾à¦² à¦›à§‡à¦¡à¦¼à§‹ à¦¨à¦¾, à¦œà¦¯à¦¼ à¦–à§à¦¬ à¦•à¦¾à¦›à§‡à¥¤ ðŸ”¥', 'à¦¬à¦¾à¦¬à¦¾-à¦®à¦¾à¦¯à¦¼à§‡à¦° à¦®à§à¦–à§‡ à¦¹à¦¾à¦¸à¦¿ à¦«à§‹à¦Ÿà¦¾à¦¤à§‡ à¦†à¦œ à¦à¦•à¦Ÿà§ à¦¬à§‡à¦¶à¦¿ à¦ªà¦¡à¦¼à§‹à¥¤ â¤ï¸'\n];\nconst todayKey = () => { const d = new Date(); return d.getFullYear() + '-' + (d.getMonth() + 1) + '-' + d.getDate(); };\nconst quoteOfDay = () => QUOTES[Math.floor(Date.now() / 86400000) % QUOTES.length];\nconst UKTI = [\n['à¦¶à¦¿à¦•à§à¦·à¦¾à¦‡ à¦œà¦¾à¦¤à¦¿à¦° à¦®à§‡à¦°à§à¦¦à¦£à§à¦¡à¥¤', 'à¦ªà§à¦°à¦¬à¦¾à¦¦'], ['à¦ªà¦°à¦¿à¦¶à§à¦°à¦® à¦¸à§Œà¦­à¦¾à¦—à§à¦¯à§‡à¦° à¦ªà§à¦°à¦¸à§‚à¦¤à¦¿à¥¤', 'à¦ªà§à¦°à¦¬à¦¾à¦¦'], ['à¦‡à¦šà§à¦›à¦¾ à¦¥à¦¾à¦•à¦²à§‡ à¦‰à¦ªà¦¾à¦¯à¦¼ à¦¹à¦¯à¦¼à¥¤', 'à¦ªà§à¦°à¦¬à¦¾à¦¦'],\n['à¦à¦•à¦¬à¦¾à¦° à¦¨à¦¾ à¦ªà¦¾à¦°à¦¿à¦²à§‡ à¦¦à§‡à¦–à§‹ à¦¶à¦¤à¦¬à¦¾à¦°à¥¤', 'à¦ªà§à¦°à¦¬à¦¾à¦¦'], ['à¦¸à¦®à¦¯à¦¼à§‡à¦° à¦à¦• à¦«à§‹à¦à¦¡à¦¼, à¦…à¦¸à¦®à¦¯à¦¼à§‡à¦° à¦¦à¦¶ à¦«à§‹à¦à¦¡à¦¼à¥¤', 'à¦ªà§à¦°à¦¬à¦¾à¦¦'], ['à¦¦à¦¶à§‡ à¦®à¦¿à¦²à¦¿ à¦•à¦°à¦¿ à¦•à¦¾à¦œ, à¦¹à¦¾à¦°à¦¿ à¦œà¦¿à¦¤à¦¿ à¦¨à¦¾à¦¹à¦¿ à¦²à¦¾à¦œà¥¤', 'à¦ªà§à¦°à¦¬à¦¾à¦¦'],\n['à¦¸à§à¦¬à¦ªà§à¦¨ à¦¸à§‡à¦Ÿà¦¾ à¦¨à¦¯à¦¼ à¦¯à¦¾ à¦¤à§à¦®à¦¿ à¦˜à§à¦®à¦¿à¦¯à¦¼à§‡ à¦¦à§‡à¦–à§‹, à¦¸à§à¦¬à¦ªà§à¦¨ à¦¸à§‡à¦Ÿà¦¾à¦‡ à¦¯à¦¾ à¦¤à§‹à¦®à¦¾à¦•à§‡ à¦˜à§à¦®à¦¾à¦¤à§‡ à¦¦à§‡à¦¯à¦¼ à¦¨à¦¾à¥¤', 'à¦. à¦ªà¦¿. à¦œà§‡. à¦†à¦¬à¦¦à§à¦² à¦•à¦¾à¦²à¦¾à¦®'],\n['à¦¶à¦¿à¦•à§à¦·à¦¾ à¦¹à¦²à§‹ à¦¸à¦¬à¦šà§‡à¦¯à¦¼à§‡ à¦¶à¦•à§à¦¤à¦¿à¦¶à¦¾à¦²à§€ à¦…à¦¸à§à¦¤à§à¦°, à¦¯à¦¾ à¦¦à¦¿à¦¯à¦¼à§‡ à¦¤à§à¦®à¦¿ à¦ªà§ƒà¦¥à¦¿à¦¬à§€à¦•à§‡ à¦¬à¦¦à¦²à§‡ à¦¦à¦¿à¦¤à§‡ à¦ªà¦¾à¦°à§‹à¥¤', 'à¦¨à§‡à¦²à¦¸à¦¨ à¦®à§à¦¯à¦¾à¦¨à§à¦¡à§‡à¦²à¦¾'],\n['à¦ªà§à¦°à¦¤à¦¿à¦­à¦¾ à¦¹à¦²à§‹ à¦à¦• à¦­à¦¾à¦— à¦…à¦¨à§à¦ªà§à¦°à§‡à¦°à¦£à¦¾ à¦†à¦° à¦¨à¦¿à¦°à¦¾à¦¨à¦¬à§à¦¬à¦‡ à¦­à¦¾à¦— à¦ªà¦°à¦¿à¦¶à§à¦°à¦®à¥¤', 'à¦Ÿà¦®à¦¾à¦¸ à¦à¦¡à¦¿à¦¸à¦¨'],\n['à¦¥à¦¾à¦•à¦¬ à¦¨à¦¾ à¦•à§‹ à¦¬à¦¦à§à¦§ à¦˜à¦°à§‡, à¦¦à§‡à¦–à¦¬ à¦à¦¬à¦¾à¦° à¦œà¦—à§Žà¦Ÿà¦¾à¦•à§‡à¥¤', 'à¦•à¦¾à¦œà§€ à¦¨à¦œà¦°à§à¦² à¦‡à¦¸à¦²à¦¾à¦®'],\n['à¦¯à¦¦à¦¿ à¦¤à§‹à¦° à¦¡à¦¾à¦• à¦¶à§à¦¨à§‡ à¦•à§‡à¦‰ à¦¨à¦¾ à¦†à¦¸à§‡, à¦¤à¦¬à§‡ à¦à¦•à¦²à¦¾ à¦šà¦²à§‹ à¦°à§‡à¥¤', 'à¦°à¦¬à§€à¦¨à§à¦¦à§à¦°à¦¨à¦¾à¦¥ à¦
à¦¾à¦•à§à¦°'],\n['à¦†à¦œà¦•à§‡à¦° à¦•à¦·à§à¦Ÿà¦‡ à¦•à¦¾à¦²à¦•à§‡à¦° à¦¸à¦¾à¦«à¦²à§à¦¯à§‡à¦° à¦¸à¦¿à¦à¦¡à¦¼à¦¿à¥¤', ''], ['à¦¯à§‡ à¦ªà§à¦°à¦¤à¦¿à¦¦à¦¿à¦¨ à¦à¦•à¦Ÿà§ à¦•à¦°à§‡ à¦à¦—à§‹à¦¯à¦¼, à¦¸à§‡ à¦à¦•à¦¦à¦¿à¦¨ à¦…à¦¨à§‡à¦• à¦¦à§‚à¦° à¦ªà§Œà¦à¦›à¦¾à¦¯à¦¼à¥¤', ''],\n['à¦¹à§‡à¦°à§‡ à¦¯à¦¾à¦“à¦¯à¦¼à¦¾ à¦®à¦¾à¦¨à§‡ à¦¶à§‡à¦· à¦¨à¦¯à¦¼, à¦†à¦¬à¦¾à¦° à¦¶à§à¦°à§ à¦•à¦°à¦¾à¦° à¦¸à§à¦¯à§‹à¦—à¥¤', ''], ['à¦¤à§‹à¦®à¦¾à¦° à¦¸à¦¬à¦šà§‡à¦¯à¦¼à§‡ à¦¬à¦¡à¦¼ à¦ªà§à¦°à¦¤à¦¿à¦¯à§‹à¦—à§€ à¦—à¦¤à¦•à¦¾à¦²à§‡à¦° à¦¤à§à¦®à¦¿à¥¤', ''],\n['à¦•à¦
à¦¿à¦¨ à¦¸à¦®à¦¯à¦¼ à¦šà¦¿à¦°à¦•à¦¾à¦² à¦¥à¦¾à¦•à§‡ à¦¨à¦¾, à¦•à¦¿à¦¨à§à¦¤à§ à¦ªà¦°à¦¿à¦¶à§à¦°à¦®à§€ à¦®à¦¾à¦¨à§à¦· à¦Ÿà¦¿à¦•à§‡ à¦¥à¦¾à¦•à§‡à¥¤', ''], ['à¦›à§‹à¦Ÿ à¦›à§‹à¦Ÿ à¦šà§‡à¦·à§à¦Ÿà¦¾à¦‡ à¦à¦•à¦¦à¦¿à¦¨ à¦¬à¦¡à¦¼ à¦¸à¦¾à¦«à¦²à§à¦¯ à¦¹à¦¯à¦¼à§‡ à¦«à¦¿à¦°à§‡ à¦†à¦¸à§‡à¥¤', ''],\n['à¦…à¦¨à§à¦¯à¦°à¦¾ à¦¯à¦–à¦¨ à¦˜à§à¦®à¦¾à¦¯à¦¼ à¦¤à¦–à¦¨ à¦¤à§à¦®à¦¿ à¦ªà¦¡à¦¼à¦²à§‡, à¦…à¦¨à§à¦¯à¦°à¦¾ à¦¯à¦¾ à¦¸à§à¦¬à¦ªà§à¦¨à§‡ à¦¦à§‡à¦–à§‡ à¦¤à§à¦®à¦¿ à¦¤à¦¾ à¦¬à¦¾à¦¸à§à¦¤à¦¬à§‡ à¦ªà¦¾à¦¬à§‡à¥¤', ''], ['à¦­à§à¦² à¦¥à§‡à¦•à§‡ à¦¶à§‡à¦–à¦¾à¦‡ à¦†à¦¸à¦² à¦¶à§‡à¦–à¦¾à¥¤', ''],\n['à¦†à¦œ à¦¯à¦¾ à¦•à¦·à§à¦Ÿ à¦•à¦°à§‡ à¦¶à¦¿à¦–à¦¬à§‡, à¦¸à¦¾à¦°à¦¾ à¦œà§€à¦¬à¦¨ à¦¤à¦¾ à¦¤à§‹à¦®à¦¾à¦° à¦¸à¦¾à¦¥à§‡ à¦¥à¦¾à¦•à¦¬à§‡à¥¤', ''], ['à¦¨à¦¿à¦œà§‡à¦° à¦‰à¦ªà¦° à¦¬à¦¿à¦¶à§à¦¬à¦¾à¦¸ à¦°à¦¾à¦–à§‹, à¦¤à§à¦®à¦¿ à¦¯à¦¤à¦Ÿà¦¾ à¦­à¦¾à¦¬à§‹ à¦¤à¦¾à¦° à¦šà§‡à¦¯à¦¼à§‡à¦“ à¦¬à§‡à¦¶à¦¿ à¦ªà¦¾à¦°à§‹à¥¤', ''],\n['à¦¸à¦¾à¦«à¦²à§à¦¯à§‡à¦° à¦•à§‹à¦¨à§‹ à¦¶à¦°à§à¦Ÿà¦•à¦¾à¦Ÿ à¦¨à§‡à¦‡, à¦†à¦›à§‡ à¦¶à§à¦§à§ à¦¨à¦¿à¦¯à¦¼à¦®à¦¿à¦¤ à¦ªà¦°à¦¿à¦¶à§à¦°à¦®à¥¤', ''], ['à¦ªà§à¦°à¦¤à¦¿à¦¦à¦¿à¦¨ à§§% à¦­à¦¾à¦²à§‹ à¦¹à¦“, à¦¬à¦›à¦° à¦¶à§‡à¦·à§‡ à¦¤à§à¦®à¦¿ à¦…à¦¨à§‡à¦• à¦à¦—à¦¿à¦¯à¦¼à§‡ à¦¥à¦¾à¦•à¦¬à§‡à¥¤', ''],\n['à¦¬à¦‡ à¦¹à¦²à§‹ à¦à¦®à¦¨ à¦¬à¦¨à§à¦§à§, à¦¯à§‡ à¦•à¦–à¦¨à§‹ à¦›à§‡à¦¡à¦¼à§‡ à¦¯à¦¾à¦¯à¦¼ à¦¨à¦¾à¥¤', ''], ['à¦²à¦•à§à¦·à§à¦¯ à¦
à¦¿à¦• à¦¥à¦¾à¦•à¦²à§‡ à¦ªà¦¥ à¦¨à¦¿à¦œà§‡à¦‡ à¦¤à§ˆà¦°à¦¿ à¦¹à¦¯à¦¼à§‡ à¦¯à¦¾à¦¯à¦¼à¥¤', ''],\n['à¦¯à§‡ à¦ªà§à¦°à¦¶à§à¦¨ à¦•à¦°à¦¤à§‡ à¦­à¦¯à¦¼ à¦ªà¦¾à¦¯à¦¼ à¦¨à¦¾, à¦¸à§‡-à¦‡ à¦¸à¦¬à¦šà§‡à¦¯à¦¼à§‡ à¦¬à§‡à¦¶à¦¿ à¦¶à§‡à¦–à§‡à¥¤', ''], ['à¦®à¦¨à§‹à¦¯à§‹à¦— à¦¦à¦¿à¦¯à¦¼à§‡ à¦à¦• à¦˜à¦£à§à¦Ÿà¦¾ à¦ªà¦¡à¦¼à¦¾, à¦…à¦®à¦¨à§‹à¦¯à§‹à¦—à§‡ à¦ªà¦¾à¦à¦š à¦˜à¦£à§à¦Ÿà¦¾à¦° à¦šà§‡à¦¯à¦¼à§‡ à¦­à¦¾à¦²à§‹à¥¤', ''],\n['à¦¬à¦¾à¦¬à¦¾-à¦®à¦¾à¦¯à¦¼à§‡à¦° à¦®à§à¦–à§‡ à¦¹à¦¾à¦¸à¦¿ à¦«à§‹à¦Ÿà¦¾à¦¨à§‹à¦‡ à¦¤à§‹à¦®à¦¾à¦° à¦¸à¦¬à¦šà§‡à¦¯à¦¼à§‡ à¦¬à¦¡à¦¼ à¦ªà§à¦°à¦¸à§à¦•à¦¾à¦°à¥¤', ''], ['à¦¶à§à¦°à§à¦Ÿà¦¾ à¦•à¦
à¦¿à¦¨, à¦•à¦¿à¦¨à§à¦¤à§ à¦¶à§à¦°à§ à¦¨à¦¾ à¦•à¦°à¦²à§‡ à¦•à¦¿à¦›à§à¦‡ à¦¸à¦¹à¦œ à¦¹à¦¯à¦¼ à¦¨à¦¾à¥¤', ''],\n['à¦¤à§à¦®à¦¿ à¦ªà¦¾à¦°à¦¬à§‡, à¦¶à§à¦§à§ à¦¥à§‡à¦®à§‡ à¦¯à§‡à¦“ à¦¨à¦¾à¥¤', ''], ['à¦œà§à¦žà¦¾à¦¨ à¦à¦®à¦¨ à¦¸à¦®à§à¦ªà¦¦, à¦¯à¦¾ à¦•à§‡à¦‰ à¦šà§à¦°à¦¿ à¦•à¦°à¦¤à§‡ à¦ªà¦¾à¦°à§‡ à¦¨à¦¾à¥¤', ''],\n['à¦†à¦œà¦•à§‡à¦° à¦ªà¦¡à¦¼à¦¾ à¦†à¦œà¦‡ à¦¶à§‡à¦· à¦•à¦°à§‹, à¦•à¦¾à¦²à¦•à§‡à¦° à¦œà¦¨à§à¦¯ à¦°à§‡à¦–à§‹ à¦¨à¦¾à¥¤', ''], ['à¦¸à§à¦¬à¦ªà§à¦¨ à¦¦à§‡à¦–à§‹ à¦¬à¦¡à¦¼ à¦•à¦°à§‡, à¦•à¦¾à¦œ à¦¶à§à¦°à§ à¦•à¦°à§‹ à¦†à¦œ à¦¥à§‡à¦•à§‡à¦‡à¥¤', '']\n];\nconst uktiAt = i => UKTI[((i % UKTI.length) + UKTI.length) % UKTI.length];\nfunction uktiHtml(i) { const [t, w] = uktiAt(i); return 'âœ¨ ' + esc(t) + (w ? ' <small class=\"qwho\">— ' + esc(w) + '</small>' : ''); }\nfunction streakInfo() {\nconst st = store.get('streak', { last: '', n: 0, best: 0 });\nconst y = new Date(Date.now() - 86400000), yk = y.getFullYear() + '-' + (y.getMonth() + 1) + '-' + y.getDate();\nif (st.last !== todayKey() && st.last !== yk) st.n = 0;\nreturn st;\n}\nfunction markStudied() {\nconst st = streakInfo(); if (st.last === todayKey()) return st;\nst.n += 1; st.best = Math.max(st.best || 0, st.n); st.last = todayKey(); store.set('streak', st); return st;\n}\n\n/* ---------- home: quick tools ---------- */\nfunction toolsHtml() {\nconst f = F(), t = [];\nt.push(['exams', 'ðŸ“', 'à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦¦à¦¾à¦“', 'MCQ à¦“ à¦²à¦¿à¦–à¦¿à¦¤']);\nif (f.pdfOn) t.push(['practice', 'ðŸŽ¯', 'à¦ªà§à¦°à§à¦¯à¦¾à¦•à¦Ÿà¦¿à¦¸', 'MCQ à¦¦à¦¿à¦¯à¦¼à§‡ à¦®à¦¾à¦°à§à¦• à¦¯à¦¾à¦šà¦¾à¦‡']);\nif (f.qbOn) t.push(['qbank', 'ðŸ—‚', 'à¦ªà§à¦°à¦¶à§à¦¨ à¦¬à§à¦¯à¦¾à¦‚à¦•', 'à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼ à¦…à¦¨à§à¦¯à¦¾à¦¯à¦¼à§€ à¦¸à¦¬ à¦ªà§à¦°à¦¶à§à¦¨']);\nif (f.courseOn) t.push(['course', 'ðŸŽ“', 'à¦…à¦¨à¦²à¦¾à¦‡à¦¨ à¦•à§‹à¦°à§à¦¸', 'à¦•à§à¦²à¦¾à¦¸, à¦¨à§‹à¦Ÿ, à¦ªà¦°à§€à¦•à§à¦·à¦¾']);\nif (f.pdfOn) t.push(['pdf', 'ðŸ“š', 'PDF à¦“ à¦ªà§à¦°à¦¶à§à¦¨', 'à¦¨à§‹à¦Ÿ + à¦¨à¦¿à¦œà§‡à¦° PDF']);\nif (f.engOn) t.push(['english', 'ðŸ‡¬ðŸ‡§', 'English à¦¶à¦¿à¦–à¦¿', 'Grammar, à¦‰à¦šà§à¦šà¦¾à¦°à¦£, à¦—à¦²à§à¦ª']);\nif (f.studyOn) t.push(['study', 'ðŸ“…', 'à¦°à§à¦Ÿà¦¿à¦¨ à¦“ à¦—à¦¾à¦‡à¦¡', 'à¦°à§à¦Ÿà¦¿à¦¨, à¦Ÿà¦¾à¦‡à¦®à¦¾à¦°, à¦Ÿà¦¿à¦ªà¦¸']);\nif (SITE.aiOn && f.memoOn !== false) t.push(['memo', 'ðŸ§
', 'à¦®à¦¨à§‡ à¦°à¦¾à¦–à¦¾à¦° à¦›à¦¨à§à¦¦', 'à¦•à¦
à¦¿à¦¨ à¦ªà¦¡à¦¼à¦¾ à¦¸à¦¹à¦œ à¦›à¦¨à§à¦¦à§‡']);\nif (SITE.aiOn && f.aiChat && f.homeChat) t.push(['chat', aiIcon('tool-ico'), aiName() + ' AI', 'à¦¯à§‡à¦•à§‹à¦¨à§‹ à¦ªà§à¦°à¦¶à§à¦¨ à¦•à¦°à§‹']);\nt.push(['results', 'ðŸ“Š', 'à¦†à¦®à¦¾à¦° à¦°à§‡à¦œà¦¾à¦²à§à¦Ÿ', 'à¦¨à¦®à§à¦¬à¦°, à¦…à¦¬à¦¸à§à¦¥à¦¾à¦¨, à¦—à§à¦°à¦¾à¦«']);\nif (f.guardOn) t.push(['guardian', 'ðŸ‘ª', 'à¦…à¦­à¦¿à¦­à¦¾à¦¬à¦•', 'à¦¸à¦¨à§à¦¤à¦¾à¦¨à§‡à¦° à¦°à§‡à¦œà¦¾à¦²à§à¦Ÿ']);\nt.push(['teacher', 'ðŸ‘¨â€ðŸ«', 'à¦¶à¦¿à¦•à§à¦·à¦• à¦ªà¦°à¦¿à¦šà¦¿à¦¤à¦¿', 'à¦¶à¦¿à¦•à§à¦·à¦•à§‡à¦° à¦¤à¦¥à§à¦¯']);\nif (SITE.phone || SITE.whatsapp || SITE.email) t.push(['contact', 'ðŸ“ž', 'à¦¶à¦¿à¦•à§à¦·à¦•à§‡à¦° à¦¸à¦¾à¦¥à§‡ à¦¯à§‹à¦—à¦¾à¦¯à§‹à¦—', 'à¦«à§‹à¦¨, WhatsApp, à¦®à§‡à¦¸à§‡à¦œ']);\nif (!appIsStandalone()) t.push(['install', 'ðŸ“²', 'à¦…à§à¦¯à¦¾à¦ª à¦‡à¦¨à¦¸à§à¦Ÿà¦² à¦•à¦°à§‹', 'à¦«à§‹à¦¨à§‡ à¦°à§‡à¦–à§‡ à¦¦à§à¦°à§à¦¤ à¦šà¦¾à¦²à¦¾à¦“']);\nconst st = streakInfo();\nconst qi = Math.floor(Math.random() * UKTI.length);\nreturn '<div class=\"quote\" id=\"qBox\" data-i=\"' + qi + '\"><span class=\"qtxt\">' + uktiHtml(qi) + '</span><div class=\"row\" style=\"gap:6px;flex-wrap:nowrap\"><button class=\"btn sm ghost qnx\" type=\"button\" aria-label=\"à¦ªà¦°à§‡à¦° à¦‰à¦•à§à¦¤à¦¿\" title=\"à¦ªà¦°à§‡à¦° à¦‰à¦•à§à¦¤à¦¿\">ðŸ”„</button>' + (f.studyOn ? '<button class=\"btn sm ghost\" data-tool=\"study\">ðŸ”¥ ' + st.n + ' à¦¦à¦¿à¦¨</button>' : '') + '</div></div>' +\n(t.length ? '<div class=\"tools\">' + t.map(([k, ic, l, sub]) => '<button class=\"tool tool-' + k + '\" data-tool=\"' + k + '\"><i>' + ic + '</i><b>' + l + '</b><small>' + sub + '</small></button>').join('') + '</div>' : '');\n}\nfunction wireTools(root) {\nroot.querySelectorAll('[data-tool]').forEach(b => b.onclick = () => { const k = b.dataset.tool; if (k === 'install') { installApp(); return; } if (k === 'exams') { examsPage(); return; } if (k === 'results') { const s = document.getElementById('resSec'); if (s) s.scrollIntoView({ behavior: 'smooth', block: 'start' }); else navGo('home'); return; } navGo(k); });\nconst q = root.querySelector('#qBox'); if (!q) return;\nconst show = d => { const i = (+q.dataset.i || 0) + d; q.dataset.i = i; const t = q.querySelector('.qtxt'); t.classList.add('qfade'); setTimeout(() => { t.innerHTML = uktiHtml(i); t.classList.remove('qfade'); }, 250); };\nq.querySelector('.qnx').onclick = () => show(1);\nconst iv = setInterval(() => { if (!document.body.contains(q)) return clearInterval(iv); if (!document.hidden) show(1); }, 12000); // a new saying every 12 seconds\n}\n\n/* ---------- AI chatbot on every student page (floating button) ---------- */\nfunction fabSync() {\nlet b = document.getElementById('fab');\nconst on = mode === 'student' && SITE.aiOn && F().aiChat && F().homeChat && NAV_ON !== 'profile' && !cleanupExam;\nif (!b && on) { b = document.createElement('button'); b.id = 'fab'; b.className = 'fab'; b.setAttribute('aria-label', aiName() + ' AI'); b.innerHTML = aiIcon('fab-ico') + '<span>' + aiName() + '</span>'; b.onclick = openChat; document.body.appendChild(b); }\nif (b) b.classList.toggle('hide', !on);\n}\nsetInterval(() => { try { fabSync(); } catch (e) {} }, 1000);\nfunction openChat(prefill) {\nif (!(SITE.aiOn && F().aiChat)) { toast('AI à¦à¦–à¦¨ à¦šà¦¾à¦²à§ à¦¨à§‡à¦‡'); return; }\nif (NAV_ON === 'profile') { const s = document.getElementById('aiSec'); if (s) s.scrollIntoView({ behavior: 'smooth' }); return; }\nconst m = modal('<div class=\"row\" style=\"justify-content:space-between;margin-bottom:10px\"><h3 style=\"display:flex;align-items:center;gap:8px\">' + aiIcon('md') + ' ' + aiName() + ' AI à¦¸à¦¹à¦¾à¦¯à¦¼à¦•</h3><button class=\"btn sm ghost\" id=\"chX\">âœ• à¦¬à¦¨à§à¦§</button></div><div id=\"chatM\"></div>', true);\nm.querySelector('#chX').onclick = closeModal;\nmountChat(m.querySelector('#chatM'), typeof prefill === 'string' ? prefill : '');\n}\n\n/* ---------- small helpers ---------- */\nfunction embedUrl(u) {\nu = String(u || '');\nlet m = u.match(/(?:youtube\\.com\\/(?:watch\\?(?:.*&)?v=|embed\\/|shorts\\/|live\\/)|youtu\\.be\\/)([\\w-]{11})/); if (m) return 'https://www.youtube-nocookie.com/embed/' + m[1] + '?rel=0';\nm = u.match(/drive\\.google\\.com\\/(?:file\\/d\\/|open\\?id=)([\\w-]{20,})/); if (m) return 'https://drive.google.com/file/d/' + m[1] + '/preview';\nreturn '';\n}\nconst safeUrl = u => /^https?:\\/\\//i.test(String(u || '').trim()) ? String(u).trim() : '';\n// student's chosen reading speed (default a bit slow so it's easy to follow)\nfunction spRate() { const r = parseFloat(store.get('oe_rate', '0.8')); return isNaN(r) ? 0.8 : Math.max(0.5, Math.min(1.2, r)); }\nfunction setRate(r) { store.set('oe_rate', String(r)); }\n// a small speed selector (slow / normal / little fast) — wire with wireRateSel()\nfunction rateSelHtml() {\n
 const r = spRate();\n
 const opts = [['0.65', 'ðŸ¢ à¦§à§€à¦°à§‡'], ['0.8', 'ðŸ™‚ à¦¸à§à¦¬à¦¾à¦­à¦¾à¦¬à¦¿à¦•'], ['1', 'ðŸ‡ à¦à¦•à¦Ÿà§ à¦¦à§à¦°à§à¦¤']];\n
 return '<label class=\"rate-sel small\">ðŸ”Š à¦—à¦¤à¦¿ <select id=\"spRate\">' + opts.map(o => '<option value=\"' + o[0] + '\"' + (Math.abs(r - parseFloat(o[0])) < 0.08 ? ' selected' : '') + '>' + o[1] + '</option>').join('') + '</select></label>';\n}\nfunction wireRateSel(root) { const s = (root || document).querySelector('#spRate'); if (s) s.onchange = e => setRate(e.target.value); }\nfunction speak(text, rate) {\nif (!('speechSynthesis' in window)) { toast('à¦à¦‡ à¦¬à§à¦°à¦¾à¦‰à¦œà¦¾à¦°à§‡ à¦¶à§‹à¦¨à¦¾à¦° à¦¸à§à¦¬à¦¿à¦§à¦¾ à¦¨à§‡à¦‡'); return; }\nspeechSynthesis.cancel();\nconst u = new SpeechSynthesisUtterance(text); u.lang = 'en-US'; u.rate = rate != null ? rate : spRate();\nconst v = speechSynthesis.getVoices().find(v => /en(-|_)(US|GB)/i.test(v.lang)); if (v) u.voice = v;\nspeechSynthesis.speak(u); return u;\n}\nasync function aiInto(box, prompt) {\nif (!(SITE.aiOn && F().aiChat)) { box.innerHTML = '<p class=\"notice\">AI à¦à¦–à¦¨ à¦šà¦¾à¦²à§ à¦¨à§‡à¦‡à¥¤ à¦¶à¦¿à¦•à§à¦·à¦• à¦šà¦¾à¦²à§ à¦•à¦°à¦²à§‡ à¦¬à§à¦¯à¦¬à¦¹à¦¾à¦° à¦•à¦°à¦¤à§‡ à¦ªà¦¾à¦°à¦¬à§‡à¥¤</p>'; return; }\nconst me = getMe();\nbox.innerHTML = '<div class=\"exp aibox\"><div class=\"typing\"><i></i><i></i><i></i><span class=\"small mute\" style=\"margin-left:6px\">AI à¦²à¦¿à¦–à¦›à§‡â€¦</span></div></div>';\ntry { const a = await api('askAI', prompt, [], me.roll || '', me.token || ''); box.innerHTML = '<div class=\"exp aibox\"><b>ðŸ¤– AI</b><div class=\"aitext\">' + mdLite(a) + '</div></div>'; }\ncatch (e) { box.innerHTML = '<p class=\"notice err\">' + esc(e.message) + '</p>'; }\n}\nfunction needMe() {\nconst me = getMe();\nif (me.name && me.roll) return me;\nconst m = modal('<h3>à¦†à¦—à§‡ à¦¤à§‹à¦®à¦¾à¦° à¦¨à¦¾à¦® à¦†à¦° à¦°à§‹à¦² à¦¦à¦¾à¦“</h3><div class=\"f2\"><div><label for=\"nmN\">à¦¨à¦¾à¦®</label><input type=\"text\" id=\"nmN\"></div><div><label for=\"nmR\">à¦°à§‹à¦²</label><input type=\"text\" id=\"nmR\"></div></div><div class=\"row\" style=\"margin-top:14px\"><button class=\"btn\" id=\"yes\">Save âœ“</button><button class=\"btn ghost\" id=\"no\">Cancel</button></div>');\nm.querySelector('#no').onclick = closeModal;\nm.querySelector('#yes').onclick = () => { const n = m.querySelector('#nmN').value.trim(), r = m.querySelector('#nmR').value.trim(); if (!n || !r) return toast('à¦¨à¦¾à¦® à¦†à¦° à¦°à§‹à¦² à¦¦à§à¦Ÿà§‹à¦‡ à¦²à§‡à¦–à§‹'); setMe({ name: n, roll: r }); closeModal(); toast('Saved âœ“ à¦à¦–à¦¨ à¦†à¦¬à¦¾à¦° à¦šà¦¾à¦ªà§‹'); };\nreturn null;\n}\nasync function startExamById(id, title) {\nconst me = needMe(); if (!me) return;\nconst m = modal('<h3>' + esc(title || 'Exam') + '</h3><p class=\"mute\">à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦¶à§à¦°à§ à¦•à¦°à¦¬à§‡? à¦¸à¦®à¦¯à¦¼ à¦¥à¦¾à¦•à¦²à§‡ à¦¶à§‡à¦· à¦¹à¦²à§‡ à¦¨à¦¿à¦œà§‡ à¦¥à§‡à¦•à§‡à¦‡ à¦œà¦®à¦¾ à¦¹à¦¯à¦¼à§‡ à¦¯à¦¾à¦¬à§‡à¥¤</p><div class=\"row\"><button class=\"btn\" id=\"go\">Start â†’</button><button class=\"btn ghost\" id=\"no\">Cancel</button></div>');\nm.querySelector('#no').onclick = closeModal;\nm.querySelector('#go').onclick = async ev => {\nev.target.disabled = true;\ntry { const ok = await api('checkStudent', me.roll, me.token || ''); closeModal(); if (F().approval && ok.status && ok.status !== 'ok') { const m2 = getMe(); m2.status = ok.status; setMe(m2); return gatePage('home'); } takeExam(id, ok.name || me.name, me.roll); }\ncatch (er) { closeModal(); toast(er.message); }\n};\n}\n\n/* ================= COURSES (student) ================= */\nconst C_ICON = { class: 'â–¶ï¸', live: 'ðŸ”´', exam: 'ðŸ“', pdf: 'ðŸ“„', note: 'ðŸ“’' };\nconst C_NAME = { class: 'à¦­à¦¿à¦¡à¦¿à¦“ à¦•à§à¦²à¦¾à¦¸', live: 'à¦²à¦¾à¦‡à¦­ à¦•à§à¦²à¦¾à¦¸', exam: 'à¦ªà¦°à§€à¦•à§à¦·à¦¾', pdf: 'PDF / à¦¬à¦‡', note: 'à¦¨à§‹à¦Ÿ' };\nlet COURSES = null;\nconst coursePct = (id, n) => { const d = store.get('cdone_' + id, []); return n ? Math.round(d.filter(i => i < n).length * 100 / n) : 0; };\nasync function coursePage(openId) {\nstopTimer(); await siteReady; paintNav('course');\nif (!F().courseOn) { slimHero(); app.innerHTML = '<div class=\"lift card empty\">à¦•à§‹à¦°à§à¦¸ à¦¸à§‡à¦•à¦¶à¦¨ à¦à¦–à¦¨ à¦¬à¦¨à§à¦§à¥¤</div>'; return; }\nhero('ðŸŽ“ à¦…à¦¨à¦²à¦¾à¦‡à¦¨ à¦•à§‹à¦°à§à¦¸', 'SSC, HSC, Admission à¦†à¦° BCS à¦à¦° à¦†à¦²à¦¾à¦¦à¦¾ à¦•à§‹à¦°à§à¦¸à¥¤ à¦¶à¦¿à¦•à§à¦·à¦•à§‡à¦° à¦¦à§‡à¦“à¦¯à¦¼à¦¾ à¦•à§‹à¦¡ à¦¦à¦¿à¦¯à¦¼à§‡ à¦•à§‹à¦°à§à¦¸ à¦–à§‹à¦²à§‹, à¦•à§à¦²à¦¾à¦¸ à¦¦à§‡à¦–à§‹, à¦¨à§‹à¦Ÿ à¦ªà¦¡à¦¼à§‹, à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦¦à¦¾à¦“à¥¤', false);\nconst cached = store.get('courses', null);\nlet sel = store.get('csect', 'all');\nconst paint = list => {\nCOURSES = list.filter(c => secOn(secKey(c.section)));\nconst counts = {}; COURSES.forEach(c => { const k = secKey(c.section); counts[k] = (counts[k] || 0) + 1; });\nif (sel !== 'all' && !counts[sel]) sel = 'all';\nconst shown = COURSES.filter(c => sel === 'all' || secKey(c.section) === sel), mine = store.get('cmine', []);\napp.innerHTML = '<div class=\"lift\"><div class=\"sects\" id=\"csects\">' + [['all', 'ðŸŽ“', 'à¦¸à¦¬ à¦•à§‹à¦°à§à¦¸', COURSES.length]].concat(SECTIONS.filter(([k]) => secOn(k) && (k !== 'other' || counts.other)).map(([k, ic, l]) => [k, ic, l, counts[k] || 0])).map(([k, ic, l, n]) => '<button class=\"sect sect-' + k + (sel === k ? ' on' : '') + '\" data-cs=\"' + k + '\"><i>' + ic + '</i><span><b>' + l + '</b><small>' + n + ' à¦Ÿà¦¿ à¦•à§‹à¦°à§à¦¸</small></span></button>').join('') + '</div>' +\n(shown.length ? '<div class=\"grid\">' + shown.map(c => {\nconst n = c.n || {}, open = c.free || mine.includes(c.id), p = coursePct(c.id, c.count);\nreturn '<div class=\"card exam-card course-card' + (open ? '' : ' locked') + '\"><div class=\"row\" style=\"gap:6px\"><span class=\"tag sect-' + secKey(c.section) + '\">' + esc(secLabel(c.section)) + '</span>' + (c.free ? '<span class=\"tag open\">à¦«à§à¦°à¦¿</span>' : open ? '<span class=\"tag open\">ðŸ”“ à¦¤à§‹à¦®à¦¾à¦°</span>' : '<span class=\"tag closed\">ðŸ”’ à¦•à§‹à¦¡ à¦²à¦¾à¦—à¦¬à§‡</span>') + '</div><h3>' + esc(c.title) + '</h3>' +\n(c.desc ? '<p class=\"small mute\" style=\"margin:0\">' + esc(c.desc.length > 140 ? c.desc.slice(0, 140) + 'â€¦' : c.desc) + '</p>' : '') +\n(c.subs && c.subs.length ? '<div class=\"row\" style=\"gap:4px\">' + c.subs.map(k => '<span class=\"tag sub-' + subKey(k) + '\">' + esc(subLabel(k)) + '</span>').join('') + '</div>' : '') +\n'<div class=\"meta\"><span>â–¶ï¸ ' + ((n.class || 0) + (n.live || 0)) + ' à¦•à§à¦²à¦¾à¦¸</span><span>ðŸ“ ' + (n.exam || 0) + ' à¦ªà¦°à§€à¦•à§à¦·à¦¾</span><span>ðŸ“’ ' + ((n.note || 0) + (n.pdf || 0)) + ' à¦¨à§‹à¦Ÿ/PDF</span></div>' +\n(open ? '<div><div class=\"meter\"><i style=\"width:' + p + '%;background:var(--ok)\"></i></div><div class=\"small mute\" style=\"margin-top:4px\">' + p + '% à¦¶à§‡à¦· à¦•à¦°à§‡à¦›à§‹</div></div>' : '') +\n'<button class=\"btn' + (open ? '' : ' warm') + '\" data-copen=\"' + esc(c.id) + '\">' + (open ? (p ? 'à¦šà¦¾à¦²à¦¿à¦¯à¦¼à§‡ à¦¯à¦¾à¦“ â†’' : 'à¦•à§‹à¦°à§à¦¸ à¦¶à§à¦°à§ à¦•à¦°à§‹ â†’') : 'ðŸ”‘ à¦•à§‹à¦¡ à¦¦à¦¿à¦¯à¦¼à§‡ à¦–à§‹à¦²à§‹') + '</button></div>';\n}).join('') + '</div>' : '<div class=\"card empty\">' + (COURSES.length ? 'à¦à¦‡ à¦¸à§‡à¦•à¦¶à¦¨à§‡ à¦à¦–à¦¨à§‹ à¦•à§‹à¦°à§à¦¸ à¦¨à§‡à¦‡à¥¤' : 'à¦à¦–à¦¨à§‹ à¦•à§‹à¦¨à§‹ à¦•à§‹à¦°à§à¦¸ à¦¨à§‡à¦‡à¥¤ à¦¶à¦¿à¦•à§à¦·à¦• à¦•à§‹à¦°à§à¦¸ à¦šà¦¾à¦²à§ à¦•à¦°à¦²à§‡ à¦à¦–à¦¾à¦¨à§‡ à¦¦à§‡à¦–à¦¾ à¦¯à¦¾à¦¬à§‡à¥¤') + '</div>') + '</div>';\napp.querySelectorAll('[data-cs]').forEach(b => b.onclick = () => { sel = b.dataset.cs; store.set('csect', sel); paint(list); });\napp.querySelectorAll('[data-copen]').forEach(b => b.onclick = () => openCourse(COURSES.find(c => c.id === b.dataset.copen)));\n};\nif (cached) paint(cached); else app.innerHTML = '<div class=\"lift\"><div class=\"card empty\">Loadingâ€¦</div></div>';\ntry {\nconst fresh = await api('listCourses'); store.set('courses', fresh);\nif (NAV_ON === 'course' && document.getElementById('csects') !== null || !cached) { if (JSON.stringify(fresh) !== JSON.stringify(cached)) paint(fresh); }\n} catch (e) { if (!cached) app.innerHTML = '<div class=\"lift notice err\">' + esc(e.message) + '</div>'; }\nif (typeof openId === 'string' && COURSES) { const c = COURSES.find(x => x.id === openId); if (c) openCourse(c); }\nwindow.scrollTo(0, 0);\n}\nasync function openCourse(meta, code) {\nif (!meta) return;\nconst me = getMe();\nif (!meta.free && !(me.name && me.roll)) { needMe(); return; }\nconst ck = 'course_' + meta.id, cached = store.get(ck, null);\nif (cached && !code) courseView(cached); else { slimHero(); loading('à¦•à§‹à¦°à§à¦¸ à¦–à§à¦²à¦›à§‡â€¦'); }\ntry {\nconst c = await api('getCourse', meta.id, me.roll || '', me.token || '', code || '');\nstore.set(ck, c); const mine = new Set(store.get('cmine', [])); mine.add(meta.id); store.set('cmine', [...mine]);\nif (code) { closeModal(); toast('ðŸŽ‰ à¦•à§‹à¦°à§à¦¸ à¦–à§à¦²à§‡ à¦—à§‡à¦›à§‡! à¦¶à§à¦°à§ à¦•à¦°à§‹'); confetti(); }\nif (!cached || code || JSON.stringify(cached) !== JSON.stringify(c)) courseView(c);\n} catch (e) {\nif (e.message === 'LOCKED' || /à¦•à§‹à¦¡/.test(e.message)) {\nstore.del(ck); const mine = new Set(store.get('cmine', [])); mine.delete(meta.id); store.set('cmine', [...mine]);\nif (cached && !code) coursePage();\nconst bad = e.message !== 'LOCKED';\nconst m = modal('<div style=\"text-align:center\"><div style=\"font-size:46px\">ðŸ”’</div><h3>' + esc(meta.title) + '</h3><p class=\"mute\">à¦à¦‡ à¦•à§‹à¦°à§à¦¸à¦Ÿà¦¾ à¦–à§à¦²à¦¤à§‡ à¦¶à¦¿à¦•à§à¦·à¦•à§‡à¦° à¦¦à§‡à¦“à¦¯à¦¼à¦¾ <b>à¦•à§‹à¦¡</b> à¦²à¦¾à¦—à¦¬à§‡à¥¤ à¦•à§‹à¦¡ à¦¨à¦¾ à¦¥à¦¾à¦•à¦²à§‡ à¦¶à¦¿à¦•à§à¦·à¦•à§‡à¦° à¦¸à¦¾à¦¥à§‡ à¦¯à§‹à¦—à¦¾à¦¯à§‹à¦— à¦•à¦°à§‹' + (SITE.phone ? ' (ðŸ“ž ' + esc(SITE.phone) + ')' : '') + 'à¥¤ à¦¶à¦¿à¦•à§à¦·à¦• à¦¤à§‹à¦®à¦¾à¦° à¦°à§‹à¦² à¦…à¦¨à§à¦®à¦¤à¦¿ à¦¦à¦¿à¦²à§‡à¦“ à¦–à§à¦²à§‡ à¦¯à¦¾à¦¬à§‡à¥¤</p></div>' +\n(bad ? '<p class=\"notice err\">' + esc(e.message) + '</p>' : '') + '<label for=\"cCode\">Access code</label><input type=\"text\" id=\"cCode\" placeholder=\"à¦¯à§‡à¦®à¦¨: A1B2C3\" autocomplete=\"off\" style=\"text-transform:uppercase;letter-spacing:2px;font-weight:700;text-align:center\"><div class=\"row\" style=\"margin-top:14px\"><button class=\"btn warm\" id=\"yes\">ðŸ”‘ à¦–à§‹à¦²à§‹</button><button class=\"btn ghost\" id=\"no\">Cancel</button></div>');\nm.querySelector('#no').onclick = () => { closeModal(); if (!document.getElementById('csects')) coursePage(); };\nconst go = () => { const v = m.querySelector('#cCode').value.trim(); if (!v) return toast('à¦•à§‹à¦¡ à¦²à§‡à¦–à§‹'); m.querySelector('#yes').disabled = true; openCourse(meta, v); };\nm.querySelector('#yes').onclick = go; m.querySelector('#cCode').onkeydown = ev => { if (ev.key === 'Enter') go(); };\nsetTimeout(() => m.querySelector('#cCode').focus(), 50);\n} else { closeModal(); if (!cached) app.innerHTML = '<div class=\"lift notice err\">' + esc(e.message) + '</div>'; else toast(e.message); }\n}\n}\nfunction courseView(c) {\nconst key = 'cdone_' + c.id, done = new Set(store.get(key, []));\nhero(esc(c.title), esc(c.desc || 'à¦§à¦¾à¦ªà§‡ à¦§à¦¾à¦ªà§‡ à¦•à§à¦²à¦¾à¦¸ à¦¦à§‡à¦–à§‹ à¦†à¦° à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦¦à¦¾à¦“à¥¤'), false);\nconst subs = [...new Set(c.items.map(it => it.subj).filter(Boolean))];\nlet fsub = 'all';\nconst draw = () => {\nconst n = c.items.length, dn = [...done].filter(i => i < n).length, p = n ? Math.round(dn * 100 / n) : 0;\nconst nextI = c.items.findIndex((it, i) => !done.has(i));\nconst lvl = p >= 100 ? ['ðŸ†', 'à¦•à§‹à¦°à§à¦¸ à¦¸à¦®à§à¦ªà§‚à¦°à§à¦£! à¦…à¦¸à¦¾à¦§à¦¾à¦°à¦£!'] : p >= 75 ? ['ðŸ¥‡', 'à¦ªà§à¦°à¦¾à¦¯à¦¼ à¦¶à§‡à¦·! à¦†à¦° à¦à¦•à¦Ÿà§!'] : p >= 50 ? ['ðŸ¥ˆ', 'à¦…à¦°à§à¦§à§‡à¦• à¦ªà¦¾à¦°! à¦¦à¦¾à¦°à§à¦£ à¦šà¦²à¦›à§‡'] : p >= 25 ? ['ðŸ¥‰', 'à¦­à¦¾à¦²à§‹ à¦¶à§à¦°à§! à¦šà¦¾à¦²à¦¿à¦¯à¦¼à§‡ à¦¯à¦¾à¦“'] : ['ðŸš€', 'à¦šà¦²à§‹ à¦¶à§à¦°à§ à¦•à¦°à¦¿!'];\napp.innerHTML = '<div class=\"lift paper\"><div class=\"row\" style=\"justify-content:space-between;margin-bottom:14px\"><button class=\"btn ghost sm\" id=\"cBack\">â† à¦¸à¦¬ à¦•à§‹à¦°à§à¦¸</button></div>' +\n'<div class=\"card chead\"><div class=\"ring\">' + ringSvg(p, p >= 100 ? 'var(--ok)' : 'var(--teal2)') + '<b><span>' + p + '%</span></b></div><div style=\"flex:1\"><h3>' + lvl[0] + ' ' + lvl[1] + '</h3><p class=\"small mute\" style=\"margin:4px 0 8px\">' + dn + ' / ' + n + ' à¦§à¦¾à¦ª à¦¶à§‡à¦·' + (nextI >= 0 ? ' Â· à¦à¦°à¦ªà¦°: <b>' + esc(c.items[nextI].title || C_NAME[c.items[nextI].type]) + '</b>' : '') + '</p>' + (nextI >= 0 ? '<button class=\"btn sm warm\" id=\"cNext\">â–¶ à¦ªà¦°à§‡à¦° à¦§à¦¾à¦ªà§‡ à¦¯à¦¾à¦“</button>' : '') + '</div></div>' +\n(subs.length > 1 ? '<div class=\"subs\" style=\"margin:14px 0\">' + [['all', 'âœ¨', 'à¦¸à¦¬']].concat(SUBJECTS.filter(([k]) => subs.includes(k))).map(([k, ic, l]) => '<button class=\"subc sub-' + k + (fsub === k ? ' on' : '') + '\" data-fs=\"' + k + '\">' + ic + ' ' + l + '</button>').join('') + '</div>' : '') +\n(n ? c.items.map((it, i) => {\nif (fsub !== 'all' && it.subj !== fsub) return '';\nconst isDone = done.has(i), when = it.when ? new Date(it.when) : null;\nlet act = '';\nif (it.type === 'class') act = safeUrl(it.url) ? '<button class=\"btn sm\" data-play=\"' + i + '\">â–¶ à¦•à§à¦²à¦¾à¦¸ à¦¦à§‡à¦–à§‹</button>' : '';\nelse if (it.type === 'live') act = safeUrl(it.url) ? '<a class=\"btn sm warm\" href=\"' + esc(safeUrl(it.url)) + '\" target=\"_blank\" rel=\"noopener\">ðŸ”´ à¦²à¦¾à¦‡à¦­à§‡ à¦¯à§‹à¦— à¦¦à¦¾à¦“</a>' : '<span class=\"small mute\">à¦²à¦¿à¦‚à¦• à¦¶à§€à¦˜à§à¦°à¦‡</span>';\nelse if (it.type === 'exam') act = it.ready ? '<button class=\"btn sm\" data-cex=\"' + i + '\">ðŸ“ à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦¦à¦¾à¦“</button>' : '<span class=\"tag warn\">à¦¶à¦¿à¦•à§à¦·à¦• à¦à¦–à¦¨à§‹ à¦šà¦¾à¦²à§ à¦•à¦°à§‡à¦¨à¦¨à¦¿</span>';\nelse if (it.type === 'pdf') act = it.fileId ? '<a class=\"btn sm ghost\" href=\"' + pdfView(it.fileId) + '\" target=\"_blank\" rel=\"noopener\">ðŸ“– à¦ªà¦¡à¦¼à§‹</a>' : '';\nelse if (it.type === 'note') act = '<button class=\"btn sm ghost\" data-note=\"' + i + '\">ðŸ“’ à¦¨à§‹à¦Ÿ à¦ªà¦¡à¦¼à§‹</button>';\nreturn '<div class=\"card citem ct-' + it.type + (isDone ? ' done' : '') + (i === nextI ? ' next' : '') + '\" id=\"ci' + i + '\"><div class=\"cnum\">' + (isDone ? 'âœ“' : i + 1) + '</div><div class=\"cbody\"><div class=\"small mute\">' + C_ICON[it.type] + ' ' + C_NAME[it.type] + (it.subj ? ' Â· ' + esc(subLabel(it.subj)) : '') + (when && !isNaN(when) ? ' Â· ðŸ—“ ' + esc(when.toLocaleString('bn-BD', { dateStyle: 'medium', timeStyle: 'short' })) : '') + (it.type === 'exam' && it.count ? ' Â· ' + it.count + ' à¦ªà§à¦°à¦¶à§à¦¨' + (it.minutes ? ' Â· ' + it.minutes + ' à¦®à¦¿à¦¨à¦¿à¦Ÿ' : '') : '') + '</div><b>' + esc(it.title || C_NAME[it.type]) + '</b>' +\n'<div class=\"cnote hide\" id=\"cn' + i + '\"></div><div class=\"row\" style=\"margin-top:8px;gap:8px\">' + act + '<button class=\"btn sm ghost\" data-done=\"' + i + '\">' + (isDone ? 'â†º à¦†à¦¬à¦¾à¦°' : 'âœ“ à¦¶à§‡à¦· à¦•à¦°à§‡à¦›à¦¿') + '</button></div></div></div>';\n}).join('') : '<div class=\"card empty\">à¦à¦‡ à¦•à§‹à¦°à§à¦¸à§‡ à¦à¦–à¦¨à§‹ à¦•à¦¿à¦›à§ à¦¯à§‹à¦— à¦¹à¦¯à¦¼à¦¨à¦¿à¥¤</div>') + '</div>';\ndocument.getElementById('cBack').onclick = () => coursePage();\nconst nx = document.getElementById('cNext'); if (nx) nx.onclick = () => { fsub = 'all'; draw(); const el = document.getElementById('ci' + nextI); if (el) { el.scrollIntoView({ behavior: 'smooth', block: 'center' }); el.classList.add('pulse'); } };\napp.querySelectorAll('[data-fs]').forEach(b => b.onclick = () => { fsub = b.dataset.fs; draw(); });\napp.querySelectorAll('[data-done]').forEach(b => b.onclick = () => { const i = +b.dataset.done; if (done.has(i)) done.delete(i); else { done.add(i); markStudied(); } store.set(key, [...done]); const was = p; draw(); const now = c.items.length ? Math.round([...done].filter(x => x < c.items.length).length * 100 / c.items.length) : 0; if (now === 100 && was < 100) { confetti(); toast('ðŸ† à¦•à§‹à¦°à§à¦¸ à¦¸à¦®à§à¦ªà§‚à¦°à§à¦£! à¦…à¦­à¦¿à¦¨à¦¨à§à¦¦à¦¨!'); } else if (!done.has(i)) {} else toast('ðŸ‘ à¦¦à¦¾à¦°à§à¦£! ' + now + '% à¦¶à§‡à¦·'); });\napp.querySelectorAll('[data-note]').forEach(b => b.onclick = () => { const el = document.getElementById('cn' + b.dataset.note); el.innerHTML = mdLite(c.items[+b.dataset.note].text || 'à¦¨à§‹à¦Ÿ à¦–à¦¾à¦²à¦¿à¥¤'); el.classList.toggle('hide'); });\napp.querySelectorAll('[data-cex]').forEach(b => b.onclick = () => { const it = c.items[+b.dataset.cex]; startExamById(it.examId, it.title); });\napp.querySelectorAll('[data-play]').forEach(b => b.onclick = () => {\nconst i = +b.dataset.play, it = c.items[i], u = safeUrl(it.url), em = embedUrl(u);\nconst m = modal('<div class=\"row\" style=\"justify-content:space-between;margin-bottom:10px\"><h3>' + esc(it.title || 'à¦•à§à¦²à¦¾à¦¸') + '</h3><button class=\"btn sm ghost\" id=\"no\">âœ•</button></div>' +\n(em ? '<div class=\"vid\"><iframe src=\"' + esc(em) + '\" allow=\"accelerometer; autoplay; encrypted-media; gyroscope; picture-in-picture; fullscreen\" allowfullscreen loading=\"lazy\" title=\"Class video\"></iframe></div>' : '<p class=\"mute\">à¦à¦‡ à¦•à§à¦²à¦¾à¦¸à¦Ÿà¦¾ à¦¨à¦¤à§à¦¨ à¦Ÿà§à¦¯à¦¾à¦¬à§‡ à¦–à§à¦²à¦¬à§‡à¥¤</p>') +\n(it.text ? '<div class=\"exp\" style=\"white-space:normal\">' + mdLite(it.text) + '</div>' : '') +\n'<div class=\"row\" style=\"margin-top:12px\"><button class=\"btn\" id=\"vDone\">âœ“ à¦•à§à¦²à¦¾à¦¸ à¦¶à§‡à¦·</button>' + (SITE.aiOn && F().aiChat ? '<button class=\"btn ghost\" id=\"vAsk\">ðŸ¤– à¦à¦‡ à¦•à§à¦²à¦¾à¦¸ à¦¨à¦¿à¦¯à¦¼à§‡ à¦ªà§à¦°à¦¶à§à¦¨</button>' : '') + '<a class=\"btn ghost\" href=\"' + esc(u) + '\" target=\"_blank\" rel=\"noopener\">à¦¨à¦¤à§à¦¨ à¦Ÿà§à¦¯à¦¾à¦¬à§‡ â†—</a></div>', true);\nm.querySelector('#no').onclick = closeModal;\nconst va = m.querySelector('#vAsk'); if (va) va.onclick = () => { closeModal(); openChat('\"' + (it.title || '') + '\" à¦•à§à¦²à¦¾à¦¸à§‡à¦° à¦¬à¦¿à¦·à¦¯à¦¼à¦Ÿà¦¾ à¦¸à¦¹à¦œ à¦•à¦°à§‡ à¦¬à§à¦à¦¿à¦¯à¦¼à§‡ à¦¦à¦¾à¦“' + (it.text ? 'à¥¤ à¦¨à§‹à¦Ÿ: ' + it.text.slice(0, 400) : '')); };\nm.querySelector('#vDone').onclick = () => { done.add(i); markStudied(); store.set(key, [...done]); closeModal(); draw(); toast('à¦¦à¦¾à¦°à§à¦£! à¦ªà¦°à§‡à¦° à¦§à¦¾à¦ªà§‡ à¦¯à¦¾à¦“ ðŸ‘'); };\n});\n};\ndraw(); window.scrollTo(0, 0);\n}\n\n/* ================= COURSES (teacher) ================= */\nfunction paneCourses() {\nconst d = T.data, pane = document.getElementById('pane'), list = d.courses || [];\nif (T.cEdit) return courseEditor();\npane.innerHTML = '<div class=\"card\" style=\"margin-bottom:18px\"><div class=\"row\" style=\"justify-content:space-between\"><div><h2>ðŸŽ“ à¦…à¦¨à¦²à¦¾à¦‡à¦¨ à¦•à§‹à¦°à§à¦¸</h2><p class=\"small mute\" style=\"margin:4px 0 0\">à¦à¦•à¦Ÿà¦¾ à¦•à§‹à¦°à§à¦¸à§‡ à¦­à¦¿à¦¡à¦¿à¦“ à¦•à§à¦²à¦¾à¦¸ (YouTube/Drive), à¦²à¦¾à¦‡à¦­ à¦•à§à¦²à¦¾à¦¸ (Meet/Zoom à¦²à¦¿à¦‚à¦•), à¦¨à§‹à¦Ÿ, PDF à¦†à¦° à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦§à¦¾à¦ªà§‡ à¦§à¦¾à¦ªà§‡ à¦¸à¦¾à¦œà¦¾à¦¨à¥¤</p></div><button class=\"btn warm\" id=\"cNew\">ï¼‹ à¦¨à¦¤à§à¦¨ à¦•à§‹à¦°à§à¦¸</button></div></div>' +\n(list.length ? '<div class=\"grid\">' + list.map(c => '<div class=\"card exam-card\"><div class=\"row\" style=\"gap:6px\"><span class=\"tag sect-' + secKey(c.section) + '\">' + esc(secLabel(c.section)) + '</span>' + (c.open ? '<span class=\"tag open\">à¦šà¦¾à¦²à§</span>' : '<span class=\"tag closed\">à¦¬à¦¨à§à¦§</span>') + '</div><h3>' + esc(c.title) + '</h3><div class=\"meta\"><span>' + c.items.length + ' à¦Ÿà¦¿ à¦§à¦¾à¦ª</span><span>' + c.items.filter(i => i.type === 'exam').length + ' à¦ªà¦°à§€à¦•à§à¦·à¦¾</span><span>ðŸ‘¥ ' + (c.allowed || []).length + ' à¦œà¦¨ à¦…à¦¨à§à¦®à¦¤à¦¿</span></div>' +\n(c.free ? '<div><span class=\"tag open\">ðŸ†“ à¦«à§à¦°à¦¿ à¦•à§‹à¦°à§à¦¸</span></div>' : '<div class=\"row\" style=\"gap:6px\"><span class=\"small mute\">ðŸ”‘ à¦•à§‹à¦¡:</span><b class=\"code\">' + esc(c.code || '—') + '</b><button class=\"btn sm ghost\" data-ccopy=\"' + esc(c.code || '') + '\">Copy</button></div>') +\n'<div class=\"row\" style=\"gap:6px\"><button class=\"btn sm\" data-ced=\"' + esc(c.id) + '\">Edit</button><button class=\"btn sm ghost\" data-cop=\"' + esc(c.id) + '\">' + (c.open ? 'à¦¬à¦¨à§à¦§ à¦•à¦°à§‹' : 'à¦šà¦¾à¦²à§ à¦•à¦°à§‹') + '</button><button class=\"btn sm danger\" data-cdel=\"' + esc(c.id) + '\">Delete</button></div></div>').join('') + '</div>'\n: '<div class=\"card empty\">à¦à¦–à¦¨à§‹ à¦•à§‹à¦¨à§‹ à¦•à§‹à¦°à§à¦¸ à¦¨à§‡à¦‡à¥¤ \"ï¼‹ à¦¨à¦¤à§à¦¨ à¦•à§‹à¦°à§à¦¸\" à¦šà¦¾à¦ªà§à¦¨à¥¤</div>');\ndocument.getElementById('cNew').onclick = () => { T.cEdit = { id: '', title: '', section: 'ssc', subj: 'physics', desc: '', open: true, free: false, code: Math.random().toString(36).slice(2, 8).toUpperCase(), allowed: [], items: [] }; courseEditor(); };\npane.onclick = async e => {\nconst b = e.target.closest('button'); if (!b) return;\nif (b.dataset.ccopy) return copyText(b.dataset.ccopy);\nconst c = list.find(x => x.id === (b.dataset.ced || b.dataset.cop || b.dataset.cdel)); if (!c) return;\nif (b.dataset.ced) { T.cEdit = JSON.parse(JSON.stringify(c)); courseEditor(); }\nelse if (b.dataset.cop) { b.disabled = true; try { await api('saveCourse', PW, Object.assign({}, c, { open: !c.open })); toast(c.open ? 'à¦¬à¦¨à§à¦§' : 'à¦šà¦¾à¦²à§ âœ“'); await loadDash(true); } catch (er) { toast(er.message); b.disabled = false; } }\nelse if (b.dataset.cdel) {\nconst m = modal('<h3>\"' + esc(c.title) + '\" à¦®à§à¦›à¦¬à§‡à¦¨?</h3><p class=\"mute\">à¦•à§‹à¦°à§à¦¸à¦Ÿà¦¾ à¦®à§à¦›à§‡ à¦¯à¦¾à¦¬à§‡à¥¤ à¦à¦° à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦†à¦° PDF à¦—à§à¦²à§‹ à¦¥à§‡à¦•à§‡ à¦¯à¦¾à¦¬à§‡à¥¤</p><div class=\"row\"><button class=\"btn warm\" id=\"yes\">Delete</button><button class=\"btn ghost\" id=\"no\">Cancel</button></div>');\nm.querySelector('#no').onclick = closeModal;\nm.querySelector('#yes').onclick = async () => { closeModal(); try { await api('deleteCourse', PW, c.id); toast('Deleted'); await loadDash(true); } catch (er) { toast(er.message); } };\n}\n};\n}\nfunction courseEditor() {\nconst d = T.data, c = T.cEdit, pane = document.getElementById('pane');\nconst exOpts = id => '<option value=\"\">— à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦¬à¦¾à¦›à§à¦¨ —</option>' + d.exams.map(x => '<option value=\"' + esc(x.id) + '\"' + (x.id === id ? ' selected' : '') + '>' + esc(x.title) + (x.open ? '' : ' (à¦¬à¦¨à§à¦§)') + '</option>').join('');\nconst pdOpts = id => '<option value=\"\">— PDF à¦¬à¦¾à¦›à§à¦¨ —</option>' + (d.pdfs || []).map(p => '<option value=\"' + esc(p.id) + '\"' + (p.id === id ? ' selected' : '') + '>' + esc(p.title) + '</option>').join('');\nconst itemHtml = (it, i) => '<div class=\"qedit\"><div class=\"row\" style=\"justify-content:space-between\"><b>' + (i + 1) + '. ' + C_ICON[it.type] + ' ' + C_NAME[it.type] + '</b><div class=\"row\" style=\"gap:4px\"><button class=\"btn sm ghost\" data-up=\"' + i + '\" aria-label=\"Up\">â†‘</button><button class=\"btn sm ghost\" data-dn=\"' + i + '\" aria-label=\"Down\">â†“</button><button class=\"btn sm danger\" data-rm=\"' + i + '\">âœ•</button></div></div>' +\n'<div class=\"f2\"><div><label>à¦¶à¦¿à¦°à§‹à¦¨à¦¾à¦®</label><input type=\"text\" data-ci=\"' + i + '\" data-k=\"title\" value=\"' + esc(it.title || '') + '\" placeholder=\"' + (it.type === 'exam' ? 'à¦–à¦¾à¦²à¦¿ à¦°à¦¾à¦–à¦²à§‡ à¦ªà¦°à§€à¦•à§à¦·à¦¾à¦° à¦¨à¦¾à¦® à¦¬à¦¸à¦¬à§‡' : 'à¦¯à§‡à¦®à¦¨: à¦•à§à¦²à¦¾à¦¸ à§§ - à¦­à§‡à¦•à§à¦Ÿà¦°') + '\"></div><div><label>à¦¬à¦¿à¦·à¦¯à¦¼</label><select data-ci=\"' + i + '\" data-k=\"subj\"><option value=\"\">— à¦¸à¦¾à¦§à¦¾à¦°à¦£ —</option>' + SUBJECTS.filter(([k]) => secSubs(secKey(c.section)).includes(k) && k !== 'other').map(([k, ic, l]) => '<option value=\"' + k + '\"' + (it.subj === k ? ' selected' : '') + '>' + ic + ' ' + l + '</option>').join('') + '</select></div></div>' +\n(it.type === 'class' || it.type === 'live' ? '<label>' + (it.type === 'class' ? 'à¦­à¦¿à¦¡à¦¿à¦“ à¦²à¦¿à¦‚à¦• (YouTube / Google Drive)' : 'à¦²à¦¾à¦‡à¦­ à¦•à§à¦²à¦¾à¦¸à§‡à¦° à¦²à¦¿à¦‚à¦• (Google Meet / Zoom / YouTube Live)') + '</label><input type=\"url\" data-ci=\"' + i + '\" data-k=\"url\" value=\"' + esc(it.url || '') + '\" placeholder=\"https://â€¦\">' : '') +\n(it.type === 'live' ? '<label>à¦•à¦–à¦¨ (à¦¤à¦¾à¦°à¦¿à¦– à¦“ à¦¸à¦®à¦¯à¦¼)</label><input type=\"datetime-local\" data-ci=\"' + i + '\" data-k=\"when\" value=\"' + esc(it.when || '') + '\">' : '') +\n(it.type === 'class' || it.type === 'note' ? '<label>' + (it.type === 'note' ? 'à¦¨à§‹à¦Ÿ' : 'à¦•à§à¦²à¦¾à¦¸à§‡à¦° à¦¨à§‹à¦Ÿ (optional)') + '</label><textarea rows=\"' + (it.type === 'note' ? 6 : 3) + '\" data-ci=\"' + i + '\" data-k=\"text\" placeholder=\"à¦—à§à¦°à§à¦¤à§à¦¬à¦ªà§‚à¦°à§à¦£ à¦¸à§‚à¦¤à§à¦°, à¦ªà¦¯à¦¼à§‡à¦¨à§à¦Ÿ, à¦¹à§‹à¦®à¦“à¦¯à¦¼à¦¾à¦°à§à¦•â€¦\">' + esc(it.text || '') + '</textarea>' : '') +\n(it.type === 'exam' ? '<label>à¦ªà¦°à§€à¦•à§à¦·à¦¾</label><select data-ci=\"' + i + '\" data-k=\"examId\">' + exOpts(it.examId) + '</select><p class=\"small mute\" style=\"margin:4px 0 0\">à¦ªà¦°à§€à¦•à§à¦·à¦¾à¦Ÿà¦¾ \"ðŸ“‹ My exams\" à¦¥à§‡à¦•à§‡ Open à¦¥à¦¾à¦•à¦²à§‡ student à¦°à¦¾ à¦¦à¦¿à¦¤à§‡ à¦ªà¦¾à¦°à¦¬à§‡à¥¤</p>' : '') +\n(it.type === 'pdf' ? '<label>PDF</label><select data-ci=\"' + i + '\" data-k=\"pdfId\">' + pdOpts(it.pdfId) + '</select>' : '') + '</div>';\npane.innerHTML = '<div class=\"card\" style=\"margin-bottom:18px\"><div class=\"row\" style=\"justify-content:space-between\"><h2>' + (c.id ? 'à¦•à§‹à¦°à§à¦¸ à¦à¦¡à¦¿à¦Ÿ' : 'à¦¨à¦¤à§à¦¨ à¦•à§‹à¦°à§à¦¸') + '</h2><button class=\"btn ghost sm\" id=\"cCancel\">â† à¦«à¦¿à¦°à§‡ à¦¯à¦¾à¦“</button></div>' +\n'<div class=\"f2\" style=\"margin-top:12px\"><div><label for=\"cT\">à¦•à§‹à¦°à§à¦¸à§‡à¦° à¦¨à¦¾à¦®</label><input type=\"text\" id=\"cT\" data-ck=\"title\" value=\"' + esc(c.title) + '\" placeholder=\"à¦¯à§‡à¦®à¦¨: HSC Physics 1st Paper à¦•à§à¦°à§à¦¯à¦¾à¦¶ à¦•à§‹à¦°à§à¦¸\"></div><div><label for=\"cSec\">Section</label><select id=\"cSec\" data-ck=\"section\">' + SECTIONS.map(([k, ic, l]) => '<option value=\"' + k + '\"' + (secKey(c.section) === k ? ' selected' : '') + '>' + ic + ' ' + l + '</option>').join('') + '</select></div>' +\n'<div><label for=\"cSub\">à¦¬à¦¿à¦·à¦¯à¦¼</label><select id=\"cSub\" data-ck=\"subj\">' + subOptions(secKey(c.section), secSubs(secKey(c.section)).includes(subKey(c.subj)) ? subKey(c.subj) : secSubs(secKey(c.section))[0]) + '</select></div><div style=\"align-self:end\"><label class=\"switch\"><input type=\"checkbox\" data-ck=\"open\"' + (c.open ? ' checked' : '') + '> Student à¦¦à§‡à¦° à¦œà¦¨à§à¦¯ à¦šà¦¾à¦²à§</label></div></div>' +\n'<label for=\"cD\">à¦¬à¦¿à¦¬à¦°à¦£</label><textarea id=\"cD\" rows=\"3\" data-ck=\"desc\" placeholder=\"à¦•à§‹à¦°à§à¦¸à§‡ à¦•à§€ à¦•à§€ à¦†à¦›à§‡, à¦•à¦¾à¦¦à§‡à¦° à¦œà¦¨à§à¦¯\">' + esc(c.desc) + '</textarea></div>' +\n'<div class=\"card\" style=\"margin-bottom:18px\"><h3>ðŸ”’ à¦•à§‡ à¦•à§‹à¦°à§à¦¸à¦Ÿà¦¾ à¦¦à§‡à¦–à¦¤à§‡ à¦ªà¦¾à¦°à¦¬à§‡</h3><p class=\"small mute\" style=\"margin:4px 0 10px\">à¦•à§‹à¦°à§à¦¸ à¦²à¦• à¦¥à¦¾à¦•à§‡à¥¤ Student à¦†à¦ªà¦¨à¦¾à¦° à¦¦à§‡à¦“à¦¯à¦¼à¦¾ à¦•à§‹à¦¡ à¦²à¦¿à¦–à¦²à§‡, à¦…à¦¥à¦¬à¦¾ à¦†à¦ªà¦¨à¦¿ à¦¤à¦¾à¦° à¦°à§‹à¦² à¦¨à¦¿à¦šà§‡ à¦¯à§‹à¦— à¦•à¦°à¦²à§‡, à¦¤à¦¬à§‡à¦‡ à¦–à§à¦²à¦¬à§‡à¥¤</p>' +\n'<label class=\"switch\"><input type=\"checkbox\" data-ck=\"free\"' + (c.free ? ' checked' : '') + '> ðŸ†“ à¦«à§à¦°à¦¿ à¦•à§‹à¦°à§à¦¸ (à¦¸à¦¬à¦¾à¦‡ à¦•à§‹à¦¡ à¦›à¦¾à¦¡à¦¼à¦¾ à¦¦à§‡à¦–à¦¬à§‡)</label>' +\n'<div class=\"f2\" style=\"margin-top:10px\"><div><label for=\"cCode\">Access code</label><div class=\"linkbox\"><input type=\"text\" id=\"cCode\" data-ck=\"code\" value=\"' + esc(c.code || '') + '\" placeholder=\"à¦–à¦¾à¦²à¦¿ à¦°à¦¾à¦–à¦²à§‡ à¦¨à¦¿à¦œà§‡ à¦¤à§ˆà¦°à¦¿ à¦¹à¦¬à§‡\" style=\"text-transform:uppercase;font-weight:700;letter-spacing:1px\"><button class=\"btn sm ghost\" id=\"cGen\" type=\"button\">ðŸŽ² à¦¨à¦¤à§à¦¨</button></div><p class=\"small mute\" style=\"margin:4px 0 0\">à¦•à§‹à¦¡ à¦¬à¦¦à¦²à¦¾à¦²à§‡ à¦¨à¦¤à§à¦¨ student à¦¦à§‡à¦° à¦¨à¦¤à§à¦¨ à¦•à§‹à¦¡ à¦²à¦¾à¦—à¦¬à§‡à¥¤ à¦†à¦—à§‡ à¦¯à¦¾à¦°à¦¾ à¦–à§à¦²à§‡à¦›à§‡ à¦¤à¦¾à¦°à¦¾ à¦¥à¦¾à¦•à¦¬à§‡à¥¤</p></div>' +\n'<div><label for=\"cAl\">à¦…à¦¨à§à¦®à¦¤à¦¿ à¦ªà¦¾à¦“à¦¯à¦¼à¦¾ à¦°à§‹à¦² (' + (c.allowed || []).length + ' à¦œà¦¨)</label><textarea id=\"cAl\" rows=\"4\" data-ck=\"allowedText\" placeholder=\"à¦ªà§à¦°à¦¤à¦¿ à¦²à¦¾à¦‡à¦¨à§‡ à¦¬à¦¾ à¦•à¦®à¦¾ à¦¦à¦¿à¦¯à¦¼à§‡ à¦à¦•à¦Ÿà¦¾ à¦•à¦°à§‡ à¦°à§‹à¦²\">' + esc(c.allowedText != null ? c.allowedText : (c.allowed || []).join('\\n')) + '</textarea>' + ((T.data.students || []).length ? '<select id=\"cAddSt\" style=\"margin-top:6px\"><option value=\"\">ï¼‹ Student à¦¤à¦¾à¦²à¦¿à¦•à¦¾ à¦¥à§‡à¦•à§‡ à¦¯à§‹à¦— à¦•à¦°à§à¦¨</option>' + T.data.students.map(st => '<option value=\"' + esc(st.roll) + '\">' + esc(st.name) + ' (Roll ' + esc(st.roll) + ')</option>').join('') + '</select>' : '') + '</div></div></div>' +\n'<div class=\"card\" style=\"margin-bottom:18px\"><h3>à¦§à¦¾à¦ªà¦—à§à¦²à§‹ (' + c.items.length + ')</h3><div id=\"cItems\">' + (c.items.length ? c.items.map(itemHtml).join('') : '<p class=\"mute small\">à¦¨à¦¿à¦šà§‡à¦° à¦¬à¦¾à¦Ÿà¦¨ à¦¦à¦¿à¦¯à¦¼à§‡ à¦•à§à¦²à¦¾à¦¸, à¦¨à§‹à¦Ÿ à¦¬à¦¾ à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦¯à§‹à¦— à¦•à¦°à§à¦¨à¥¤</p>') + '</div>' +\n'<div class=\"row\" style=\"margin-top:14px;gap:8px\">' + ['class', 'live', 'note', 'exam', 'pdf'].map(t => '<button class=\"btn sm ghost\" data-add=\"' + t + '\">ï¼‹ ' + C_ICON[t] + ' ' + C_NAME[t] + '</button>').join('') + '</div></div>' +\n'<div class=\"row\"><button class=\"btn warm\" id=\"cSave\">ðŸ’¾ à¦•à§‹à¦°à§à¦¸ Save à¦•à¦°à§‹</button><button class=\"btn ghost\" id=\"cCancel2\">Cancel</button></div>';\npane.oninput = pane.onchange = e => {\nconst el = e.target;\nif (el.id === 'cAddSt') { if (el.value && e.type === 'change') { const ta = document.getElementById('cAl'); const cur = ta.value.split(/[\\s,;]+/).filter(Boolean); if (!cur.map(x => x.toLowerCase()).includes(el.value.toLowerCase())) cur.push(el.value); ta.value = cur.join('\\n'); c.allowedText = ta.value; el.value = ''; } return; }\nif (el.dataset.ci != null) c.items[+el.dataset.ci][el.dataset.k] = el.value;\nelse if (el.dataset.ck) { c[el.dataset.ck] = el.type === 'checkbox' ? el.checked : el.value; if (el.dataset.ck === 'section' && e.type === 'change') { const v = c.subj; c.subj = secSubs(el.value).includes(v) ? v : secSubs(el.value)[0]; courseEditor(); } }\n};\npane.onclick = async e => {\nconst b = e.target.closest('button'); if (!b) return;\nif (b.dataset.add) { c.items.push({ type: b.dataset.add, title: '' }); courseEditor(); const last = document.querySelector('#cItems .qedit:last-child'); if (last) last.scrollIntoView({ block: 'center' }); }\nelse if (b.dataset.rm) { c.items.splice(+b.dataset.rm, 1); courseEditor(); }\nelse if (b.dataset.up) { const i = +b.dataset.up; if (i > 0) { [c.items[i - 1], c.items[i]] = [c.items[i], c.items[i - 1]]; courseEditor(); } }\nelse if (b.dataset.dn) { const i = +b.dataset.dn; if (i < c.items.length - 1) { [c.items[i + 1], c.items[i]] = [c.items[i], c.items[i + 1]]; courseEditor(); } }\nelse if (b.id === 'cCancel' || b.id === 'cCancel2') { T.cEdit = null; paneCourses(); }\nelse if (b.id === 'cGen') { c.code = Math.random().toString(36).slice(2, 8).toUpperCase(); document.getElementById('cCode').value = c.code; }\nelse if (b.id === 'cSave') {\nif (!String(c.title).trim()) { toast('à¦•à§‹à¦°à§à¦¸à§‡à¦° à¦¨à¦¾à¦® à¦²à¦¿à¦–à§à¦¨'); document.getElementById('cT').focus(); return; }\nif (c.allowedText != null) c.allowed = c.allowedText.split(/[\\s,;]+/).map(x => x.trim().toLowerCase()).filter(Boolean);\nb.disabled = true;\ntry { await api('saveCourse', PW, c); T.cEdit = null; toast('à¦•à§‹à¦°à§à¦¸ Save à¦¹à¦¯à¦¼à§‡à¦›à§‡ âœ“'); await loadDash(true); }\ncatch (er) { toast(er.message); b.disabled = false; }\n}\n};\n}\n\n/* ================= TEACHER DASHBOARD ================= */\nfunction paneOverview() {\nconst d = T.data, pane = document.getElementById('pane'), rs = d.results, fin = rs.filter(r => r.checked);\nconst rolls = new Set(rs.map(r => String(r.roll).toLowerCase()).concat((d.students || []).map(s => String(s.roll).toLowerCase())));\nconst avg = fin.length ? Math.round(fin.reduce((a, r) => a + r.percent, 0) / fin.length) : 0;\nconst day = new Date(); day.setHours(0, 0, 0, 0); const today = rs.filter(r => r.time >= day.getTime()).length;\nconst by = {}; fin.forEach(r => { const k = String(r.roll).toLowerCase(); (by[k] = by[k] || { name: r.name, roll: r.roll, p: [] }).p.push(r.percent); });\nconst tops = Object.values(by).map(s => ({ name: s.name, roll: s.roll, n: s.p.length, avg: Math.round(s.p.reduce((a, v) => a + v, 0) / s.p.length) })).sort((a, b) => b.avg - a.avg || b.n - a.n).slice(0, 5);\nconst weak = Object.values(by).map(s => ({ name: s.name, roll: s.roll, avg: Math.round(s.p.reduce((a, v) => a + v, 0) / s.p.length) })).filter(s => s.avg < 40).sort((a, b) => a.avg - b.avg).slice(0, 5);\nconst exName = id => (d.exams.find(x => x.id === id) || {}).title || '—';\nconst recent = rs.slice().sort((a, b) => b.time - a.time).slice(0, 8);\npane.innerHTML = '<div class=\"stats\">' + [[rolls.size, 'à¦®à§‹à¦Ÿ student'], [(d.students || []).length, 'à¦ªà§à¦°à§‹à¦«à¦¾à¦‡à¦² à¦•à¦°à§‡à¦›à§‡'], [d.exams.filter(x => x.open).length + ' / ' + d.exams.length, 'à¦šà¦¾à¦²à§ / à¦®à§‹à¦Ÿ à¦ªà¦°à§€à¦•à§à¦·à¦¾'], [(d.courses || []).length, 'à¦•à§‹à¦°à§à¦¸'], [(d.pdfs || []).length, 'PDF'], [rs.length, 'à¦®à§‹à¦Ÿ à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦œà¦®à¦¾'], [today, 'à¦†à¦œ à¦œà¦®à¦¾'], [fin.length ? avg + '%' : '—', 'à¦—à¦¡à¦¼ à¦®à¦¾à¦°à§à¦•'], [rs.length - fin.length, 'à¦®à¦¾à¦°à§à¦• à¦¦à§‡à¦“à¦¯à¦¼à¦¾ à¦¬à¦¾à¦•à¦¿']].map(([v, l]) => '<div class=\"stat\"><b>' + v + '</b><span>' + l + '</span></div>').join('') + '</div>' +\n((d.students || []).some(s => s.status === 'pending') ? '<div class=\"notice\" style=\"margin-bottom:18px;display:flex;justify-content:space-between;align-items:center;gap:10px;flex-wrap:wrap\"><span>ðŸ” <b>' + (d.students || []).filter(s => s.status === 'pending').length + ' à¦œà¦¨ à¦¨à¦¤à§à¦¨ student</b> à¦†à¦ªà¦¨à¦¾à¦° à¦…à¦¨à§à¦®à§‹à¦¦à¦¨à§‡à¦° à¦…à¦ªà§‡à¦•à§à¦·à¦¾à¦¯à¦¼à¥¤</span><button class=\"btn sm\" data-go=\"students\">à¦¦à§‡à¦–à§à¦¨ â†’</button></div>' : '') +\n(!d.aiKey ? '<div class=\"notice\" style=\"margin-bottom:18px;display:flex;justify-content:space-between;align-items:center;gap:10px;flex-wrap:wrap\"><span>ðŸ¤– AI à¦à¦–à¦¨à§‹ à¦šà¦¾à¦²à§ à¦¹à¦¯à¦¼à¦¨à¦¿à¥¤ Gemini key à¦¦à¦¿à¦²à§‡ PDF à¦¥à§‡à¦•à§‡ à¦¨à¦¿à¦œà§‡ à¦¥à§‡à¦•à§‡ à¦ªà§à¦°à¦¶à§à¦¨, ' + aiName() + ' à¦¸à¦¬ à¦šà¦¾à¦²à§ à¦¹à¦¬à§‡à¥¤</span><button class=\"btn sm\" data-go=\"ai\">AI à¦šà¦¾à¦²à§ à¦•à¦°à§à¦¨ â†’</button></div>' : '') +\n((d.pdfs || []).some(p => !p.qcount) ? '<div class=\"notice\" style=\"margin-bottom:18px;display:flex;justify-content:space-between;align-items:center;gap:10px;flex-wrap:wrap\"><span>ðŸ“š <b>' + d.pdfs.filter(p => !p.qcount).length + 'à¦Ÿà¦¾ PDF</b> à¦ à¦à¦–à¦¨à§‹ à¦ªà§à¦°à¦¶à§à¦¨ à¦¨à§‡à¦‡, student à¦°à¦¾ à¦“à¦—à§à¦²à§‹ à¦¦à¦¿à¦¯à¦¼à§‡ à¦ªà§à¦°à§à¦¯à¦¾à¦•à¦Ÿà¦¿à¦¸ à¦•à¦°à¦¤à§‡ à¦ªà¦¾à¦°à¦›à§‡ à¦¨à¦¾à¥¤</span><button class=\"btn sm\" data-go=\"pdfs\">à¦ªà§à¦°à¦¶à§à¦¨ à¦¬à¦¾à¦¨à¦¾à¦¨ â†’</button></div>' : '') +\n(rs.length - fin.length ? '<div class=\"notice\" style=\"margin-bottom:18px;display:flex;justify-content:space-between;align-items:center;gap:10px;flex-wrap:wrap\"><span>âœï¸ <b>' + (rs.length - fin.length) + 'à¦Ÿà¦¾ à¦–à¦¾à¦¤à¦¾</b> à¦ à¦²à¦¿à¦–à¦¿à¦¤ à¦‰à¦¤à§à¦¤à¦°à§‡à¦° à¦®à¦¾à¦°à§à¦• à¦¦à§‡à¦“à¦¯à¦¼à¦¾ à¦¬à¦¾à¦•à¦¿à¥¤</span><button class=\"btn sm\" data-go=\"results\">à¦®à¦¾à¦°à§à¦• à¦¦à¦¿à¦¨ â†’</button></div>' : '') +\n'<div class=\"card\" style=\"margin-bottom:18px\"><h3 style=\"margin-bottom:10px\">âš¡ à¦¦à§à¦°à§à¦¤ à¦•à¦¾à¦œ</h3><div class=\"row\" style=\"gap:8px\"><button class=\"btn\" data-go=\"new\">ï¼‹ à¦¨à¦¤à§à¦¨ à¦ªà¦°à§€à¦•à§à¦·à¦¾</button><button class=\"btn ghost\" data-go=\"courses\">ðŸŽ“ à¦•à§‹à¦°à§à¦¸</button><button class=\"btn ghost\" data-go=\"exams\">ðŸ“¢ à¦¨à§‹à¦Ÿà¦¿à¦¶ à¦“ à¦ªà¦°à§€à¦•à§à¦·à¦¾</button><button class=\"btn ghost\" data-go=\"results\">ðŸ“Š à¦°à§‡à¦œà¦¾à¦²à§à¦Ÿ à¦“ à¦®à¦¾à¦°à§à¦•</button><button class=\"btn ghost\" data-go=\"pdfs\">ðŸ“š PDF</button><button class=\"btn ghost\" data-go=\"control\">âš™ï¸ à¦•à¦¨à§à¦Ÿà§à¦°à§‹à¦²</button></div></div>' +\n'<div class=\"grid\" style=\"grid-template-columns:repeat(auto-fit,minmax(300px,1fr))\"><div class=\"card\"><h3 style=\"margin-bottom:10px\">ðŸ† à¦¸à§‡à¦°à¦¾ à§« à¦œà¦¨ (à¦—à¦¡à¦¼ %)</h3>' + (tops.length ? '<table><tbody>' + tops.map((s, i) => '<tr><td style=\"width:40px\"><span class=\"rank' + (i < 3 ? ' g' + (i + 1) : '') + '\">' + (i + 1) + '</span></td><td><b>' + esc(s.name) + '</b><div class=\"small mute\">Roll ' + esc(s.roll) + ' Â· ' + s.n + ' à¦ªà¦°à§€à¦•à§à¦·à¦¾</div></td><td class=\"n\"><b>' + s.avg + '%</b></td></tr>').join('') + '</tbody></table>' : '<p class=\"mute small\">à¦à¦–à¦¨à§‹ à¦°à§‡à¦œà¦¾à¦²à§à¦Ÿ à¦¨à§‡à¦‡à¥¤</p>') + '</div>' +\n'<div class=\"card\"><h3 style=\"margin-bottom:10px\">âš
 à¦¯à¦¾à¦¦à§‡à¦° à¦¬à§‡à¦¶à¦¿ à¦¸à¦¾à¦¹à¦¾à¦¯à§à¦¯ à¦¦à¦°à¦•à¦¾à¦° (à§ªà§¦% à¦à¦° à¦•à¦®)</h3>' + (weak.length ? '<table><tbody>' + weak.map(s => '<tr><td><b>' + esc(s.name) + '</b><div class=\"small mute\">Roll ' + esc(s.roll) + '</div></td><td class=\"n\" style=\"color:var(--bad)\"><b>' + s.avg + '%</b></td></tr>').join('') + '</tbody></table>' : '<p class=\"mute small\">à¦¸à¦¬à¦¾à¦‡ à¦­à¦¾à¦²à§‹ à¦•à¦°à¦›à§‡ ðŸ‘</p>') + '</div></div>' +\n'<div class=\"card\" style=\"margin-top:18px\"><h3 style=\"margin-bottom:10px\">ðŸ•‘ à¦¸à¦°à§à¦¬à¦¶à§‡à¦· à¦œà¦®à¦¾</h3>' + (recent.length ? '<div class=\"scroll\"><table class=\"stack\"><thead><tr><th>Student</th><th>Exam</th><th class=\"n\">Marks</th><th>à¦¸à¦®à¦¯à¦¼</th></tr></thead><tbody>' + recent.map(r => '<tr><td data-l=\"Student\"><b>' + esc(r.name) + '</b><div class=\"small mute\">Roll ' + esc(r.roll) + '</div></td><td data-l=\"Exam\">' + esc(exName(r.examId)) + '</td><td class=\"n\" data-l=\"Marks\">' + num(r.score) + ' / ' + num(r.total) + (r.checked ? ' <b>(' + r.percent + '%)</b>' : ' <span class=\"tag warn\">To mark</span>') + '</td><td data-l=\"à¦¸à¦®à¦¯à¦¼\" class=\"small\">' + esc(fmtTime(r.time)) + '</td></tr>').join('') + '</tbody></table></div>' : '<p class=\"mute small\">à¦à¦–à¦¨à§‹ à¦•à§‡à¦‰ à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦¦à§‡à¦¯à¦¼à¦¨à¦¿à¥¤</p>') + '</div>';\npane.querySelectorAll('[data-go]').forEach(b => b.onclick = () => { T.tab = b.dataset.go; T.editing = null; T.cEdit = null; renderDash(); });\n}\n\n/* ================= GUARDIAN: teacher sends marks ================= */\nconst bdPhone = p => { let d = String(p || '').replace(/\\D/g, ''); if (/^01\\d{9}$/.test(d)) d = '88' + d; else if (/^1\\d{9}$/.test(d)) d = '880' + d; return d; };\nfunction guardText(x, r, rank, of) {\nconst p = r.checked ? r.percent : (r.total ? Math.round(r.score * 1000 / r.total) / 10 : 0);\nreturn 'à¦†à¦¸à¦¸à¦¾à¦²à¦¾à¦®à§ à¦†à¦²à¦¾à¦‡à¦•à§à¦®à¥¤ ' + r.name + ' (Roll ' + r.roll + ') \"' + x.title + '\" à¦ªà¦°à§€à¦•à§à¦·à¦¾à¦¯à¦¼ à¦ªà§‡à¦¯à¦¼à§‡à¦›à§‡ ' + num(r.score) + '/' + num(r.total) + ' (' + p + '%)à¥¤' + (rank ? ' à¦®à§‡à¦§à¦¾ à¦…à¦¬à¦¸à§à¦¥à¦¾à¦¨: ' + rank + '/' + of + 'à¥¤' : '') + ' ' + scoreMsg(p)[0] + (SITE.name ? ' - ' + SITE.name + (SITE.phone ? ', ' + SITE.phone : '') : '');\n}\nfunction rankIn(sorted, r) { const ck = sorted.filter(o => o.checked); return r.checked ? [1 + ck.filter(o => o.score > r.score).length, ck.length] : [0, 0]; }\nfunction guardSend(x, r, sorted) {\nconst st = (T.data.students || []).find(s => String(s.roll).toLowerCase() === String(r.roll).toLowerCase()) || {};\nconst [rk, of] = rankIn(sorted, r), ph = bdPhone(st.gphone);\nconst m = modal('<h3>ðŸ‘ª ' + esc(r.name) + ' à¦à¦° à¦…à¦­à¦¿à¦­à¦¾à¦¬à¦•à¦•à§‡ à¦®à¦¾à¦°à§à¦• à¦ªà¦¾à¦
à¦¾à¦¨</h3><p class=\"small mute\">' + (st.gphone || st.gemail ? 'à¦…à¦­à¦¿à¦­à¦¾à¦¬à¦•: ' + esc(st.gname || '') + (st.gphone ? ' Â· ðŸ“± ' + esc(st.gphone) : '') + (st.gemail ? ' Â· ðŸ“§ ' + esc(st.gemail) : '') : 'à¦à¦‡ student à¦ªà§à¦°à§‹à¦«à¦¾à¦‡à¦²à§‡ à¦…à¦­à¦¿à¦­à¦¾à¦¬à¦•à§‡à¦° à¦«à§‹à¦¨/à¦‡à¦®à§‡à¦‡à¦² à¦¦à§‡à¦¯à¦¼à¦¨à¦¿à¥¤ WhatsApp à¦ à¦¨à¦®à§à¦¬à¦° à¦¨à¦¿à¦œà§‡ à¦¬à¦¾à¦›à¦¾à¦‡ à¦•à¦°à¦¤à§‡ à¦ªà¦¾à¦°à¦¬à§‡à¦¨à¥¤') + '</p>' +\n'<textarea id=\"gT\" rows=\"5\">' + esc(guardText(x, r, rk, of)) + '</textarea><div class=\"row\" style=\"margin-top:12px;gap:8px\"><a class=\"btn\" id=\"gW\" target=\"_blank\" rel=\"noopener\">WhatsApp</a><a class=\"btn ghost\" id=\"gS\">SMS</a>' + (st.gemail ? '<button class=\"btn ghost\" id=\"gE\">ðŸ“§ à¦‡à¦®à§‡à¦‡à¦²</button>' : '') + '<button class=\"btn ghost\" id=\"gC\">Copy</button><button class=\"btn ghost\" id=\"no\">Close</button></div>');\nconst sync = () => { const t = encodeURIComponent(m.querySelector('#gT').value); m.querySelector('#gW').href = 'https://wa.me/' + ph + '?text=' + t; m.querySelector('#gS').href = 'sms:' + (st.gphone || '') + '?body=' + t; };\nsync(); m.querySelector('#gT').oninput = sync;\nm.querySelector('#no').onclick = closeModal;\nm.querySelector('#gC').onclick = () => copyText(m.querySelector('#gT').value);\nconst ge = m.querySelector('#gE'); if (ge) ge.onclick = async () => { ge.disabled = true; try { const to = await api('sendGuardian', PW, r.id); toast('ðŸ“§ à¦‡à¦®à§‡à¦‡à¦² à¦—à§‡à¦›à§‡: ' + to); } catch (e) { toast(e.message); ge.disabled = false; } };\n}\nfunction guardAll(x, sorted) {\nconst st = roll => (T.data.students || []).find(s => String(s.roll).toLowerCase() === String(roll).toLowerCase()) || {};\nconst withMail = sorted.filter(r => st(r.roll).gemail);\nconst m = modal('<div class=\"row\" style=\"justify-content:space-between\"><h3>ðŸ‘ª à¦¸à¦¬ à¦…à¦­à¦¿à¦­à¦¾à¦¬à¦•à¦•à§‡ à¦®à¦¾à¦°à§à¦•</h3><button class=\"btn sm ghost\" id=\"no\">Close</button></div><p class=\"small mute\">' + esc(x.title) + ' Â· à¦ªà§à¦°à¦¤à¦¿à¦Ÿà¦¾ WhatsApp à¦¬à¦¾à¦Ÿà¦¨ à¦šà¦¾à¦ªà¦²à§‡ à¦®à§‡à¦¸à§‡à¦œ à¦¤à§ˆà¦°à¦¿ à¦¹à¦¯à¦¼à§‡ à¦–à§à¦²à¦¬à§‡, à¦¶à§à¦§à§ Send à¦šà¦¾à¦ªà¦¬à§‡à¦¨à¥¤' + (withMail.length ? ' ' + withMail.length + ' à¦œà¦¨à§‡à¦° à¦…à¦­à¦¿à¦­à¦¾à¦¬à¦•à§‡à¦° à¦‡à¦®à§‡à¦‡à¦² à¦†à¦›à§‡à¥¤' : '') + '</p>' +\n(withMail.length ? '<button class=\"btn warm\" id=\"gMail\" style=\"margin:6px 0 12px\">ðŸ“§ ' + withMail.length + ' à¦œà¦¨à¦•à§‡ à¦à¦•à¦¸à¦¾à¦¥à§‡ à¦‡à¦®à§‡à¦‡à¦²</button>' : '') +\n'<div class=\"scroll\"><table><tbody>' + sorted.map((r, i) => { const s = st(r.roll), [rk, of] = rankIn(sorted, r), t = encodeURIComponent(guardText(x, r, rk, of)); return '<tr><td><b>' + esc(r.name) + '</b><div class=\"small mute\">Roll ' + esc(r.roll) + ' Â· ' + num(r.score) + '/' + num(r.total) + (s.gphone ? ' Â· ðŸ“± ' + esc(s.gphone) : ' Â· <span style=\"color:var(--bad)\">à¦«à§‹à¦¨ à¦¨à§‡à¦‡</span>') + '</div></td><td style=\"text-align:right\"><a class=\"btn sm\" target=\"_blank\" rel=\"noopener\" href=\"https://wa.me/' + bdPhone(s.gphone) + '?text=' + t + '\">WhatsApp</a></td></tr>'; }).join('') + '</tbody></table></div><div id=\"gOut\" class=\"small mute\" style=\"margin-top:8px\"></div>', true);\nm.querySelector('#no').onclick = closeModal;\nconst gm = m.querySelector('#gMail');\nif (gm) gm.onclick = async () => {\ngm.disabled = true; let ok = 0, bad = 0;\nfor (const r of withMail) { m.querySelector('#gOut').textContent = 'à¦ªà¦¾à¦
à¦¾à¦¨à§‹ à¦¹à¦šà§à¦›à§‡â€¦ ' + (ok + bad + 1) + ' / ' + withMail.length; try { await api('sendGuardian', PW, r.id); ok++; } catch (e) { bad++; } }\nm.querySelector('#gOut').textContent = 'âœ“ ' + ok + ' à¦œà¦¨à¦•à§‡ à¦‡à¦®à§‡à¦‡à¦² à¦—à§‡à¦›à§‡' + (bad ? ', ' + bad + ' à¦Ÿà¦¾ à¦¯à¦¾à¦¯à¦¼à¦¨à¦¿' : '');\n};\n}\n\n/* ================= GUARDIAN PAGE ================= */\nasync function guardianPage() {\nstopTimer(); await siteReady; paintNav('guardian');\nhero('ðŸ‘ª à¦…à¦­à¦¿à¦­à¦¾à¦¬à¦• à¦ªà§‡à¦œ', 'à¦†à¦ªà¦¨à¦¾à¦° à¦¸à¦¨à§à¦¤à¦¾à¦¨à§‡à¦° à¦¸à¦¬ à¦ªà¦°à§€à¦•à§à¦·à¦¾à¦° à¦®à¦¾à¦°à§à¦•, à¦®à§‡à¦§à¦¾ à¦…à¦¬à¦¸à§à¦¥à¦¾à¦¨ à¦†à¦° à¦…à¦—à§à¦°à¦—à¦¤à¦¿ à¦à¦• à¦œà¦¾à¦¯à¦¼à¦—à¦¾à¦¯à¦¼ à¦¦à§‡à¦–à§à¦¨à¥¤', false);\nif (!F().guardOn) { app.innerHTML = '<div class=\"lift card empty\">à¦…à¦­à¦¿à¦­à¦¾à¦¬à¦• à¦ªà§‡à¦œ à¦à¦–à¦¨ à¦¬à¦¨à§à¦§à¥¤</div>'; return; }\napp.innerHTML = '<div class=\"lift paper\"><form class=\"card\" id=\"gF\" style=\"max-width:520px\"><h3>à¦¸à¦¨à§à¦¤à¦¾à¦¨à§‡à¦° à¦°à§‹à¦² à¦†à¦° PIN à¦¦à¦¿à¦¨</h3><p class=\"small mute\" style=\"margin:4px 0 12px\">Student à¦¨à¦¿à¦œà§‡à¦° à¦ªà§à¦°à§‹à¦«à¦¾à¦‡à¦² à¦¬à¦¾à¦¨à¦¾à¦¨à§‹à¦° à¦¸à¦®à¦¯à¦¼ à¦¯à§‡ à¦°à§‹à¦² à¦†à¦° PIN à¦¦à¦¿à¦¯à¦¼à§‡à¦›à§‡à¥¤ à¦¶à§à¦§à§ à¦¦à§‡à¦–à¦¾ à¦¯à¦¾à¦¬à§‡, à¦•à¦¿à¦›à§ à¦¬à¦¦à¦²à¦¾à¦¨à§‹ à¦¯à¦¾à¦¬à§‡ à¦¨à¦¾à¥¤</p><div class=\"f2\"><div><label for=\"gR\">Roll</label><input type=\"text\" id=\"gR\"></div><div><label for=\"gP\">PIN</label><input type=\"password\" id=\"gP\" inputmode=\"numeric\" autocomplete=\"off\"></div></div><div id=\"gErr\" class=\"notice err hide\" style=\"margin-top:12px\"></div><button class=\"btn\" style=\"margin-top:14px\">à¦«à¦²à¦¾à¦«à¦² à¦¦à§‡à¦–à§à¦¨</button></form><div id=\"gOut\"></div>' +\n'<div class=\"card\" style=\"margin-top:18px\"><b>ðŸ“§ à¦®à¦¾à¦°à§à¦• à¦‡à¦®à§‡à¦‡à¦²à§‡ à¦ªà§‡à¦¤à§‡ à¦šà¦¾à¦¨?</b><p class=\"small mute\" style=\"margin:4px 0 0\">à¦¸à¦¨à§à¦¤à¦¾à¦¨à§‡à¦° ðŸ‘¤ à¦ªà§à¦°à§‹à¦«à¦¾à¦‡à¦²à§‡ \"à¦…à¦­à¦¿à¦­à¦¾à¦¬à¦•à§‡à¦° à¦‡à¦®à§‡à¦‡à¦²\" à¦¦à¦¿à¦¨à¥¤ à¦¶à¦¿à¦•à§à¦·à¦• à¦šà¦¾à¦²à§ à¦°à¦¾à¦–à¦²à§‡ à¦ªà§à¦°à¦¤à¦¿à¦Ÿà¦¾ à¦ªà¦°à§€à¦•à§à¦·à¦¾à¦° à¦ªà¦° à¦®à¦¾à¦°à§à¦• à¦†à¦ªà¦¨à¦¾à¦° à¦‡à¦®à§‡à¦‡à¦²à§‡ à¦šà¦²à§‡ à¦¯à¦¾à¦¬à§‡à¥¤</p></div></div>';\ndocument.getElementById('gF').onsubmit = async ev => {\nev.preventDefault(); const er = document.getElementById('gErr'), btn = ev.target.querySelector('button'); er.classList.add('hide'); btn.disabled = true;\ntry {\nconst r = await api('guardianView', document.getElementById('gR').value.trim(), document.getElementById('gP').value), s = r.student;\ndocument.getElementById('gF').classList.add('hide');\ndocument.getElementById('gOut').innerHTML = '<div class=\"card me\" style=\"margin-bottom:18px\">' + avHtml(s.avatar, s.name) + '<div class=\"who\"><b>' + esc(s.name) + '</b><span class=\"small mute\">Roll ' + esc(s.roll) + [s.cls, s.school].filter(Boolean).map(v => ' Â· ' + esc(v)).join('') + '</span></div><button class=\"btn sm ghost\" id=\"gX\">à¦¬à§‡à¦° à¦¹à§‹à¦¨</button></div><div class=\"card\">' + await myResultsHtml(s.roll, r.results) + '</div>';\ndocument.getElementById('gX').onclick = guardianPage;\nconst gs = document.createElement('div'); gs.className = 'row'; gs.style.cssText = 'margin-top:14px;gap:8px';\ngs.innerHTML = '<button class=\"btn warm\" id=\"gPr\">ðŸ–¨ à¦ªà§à¦°à§‹ à¦®à¦¾à¦°à§à¦•à¦¶à¦¿à¦Ÿ à¦ªà§à¦°à¦¿à¦¨à§à¦Ÿ / PDF</button>';\ndocument.getElementById('gOut').appendChild(gs);\ndocument.getElementById('gPr').onclick = () => printSheet(msHtml(msFrom(s, r.results || [])));\n} catch (e) { er.textContent = e.message; er.classList.remove('hide'); btn.disabled = false; }\n};\n}\n\n/* ================= STUDY: routine, timer, guide, motivation ================= */\nconst DAYS = ['à¦¶à¦¨à¦¿', 'à¦°à¦¬à¦¿', 'à¦¸à§‹à¦®', 'à¦®à¦™à§à¦—à¦²', 'à¦¬à§à¦§', 'à¦¬à§ƒà¦¹à¦ƒ', 'à¦¶à§à¦•à§à¦°'];\nconst GUIDES = {\nssc: ['à¦ªà§à¦°à¦¤à¦¿à¦¦à¦¿à¦¨ à¦—à¦£à¦¿à¦¤ à¦…à¦¨à§à¦¤à¦¤ à§§ à¦˜à¦£à§à¦Ÿà¦¾: à¦¬à§‹à¦°à§à¦¡ à¦¬à¦‡à¦¯à¦¼à§‡à¦° à¦…à¦¨à§à¦¶à§€à¦²à¦¨à§€ à¦†à¦—à§‡, à¦¤à¦¾à¦°à¦ªà¦° à¦Ÿà§‡à¦¸à§à¦Ÿ à¦ªà§‡à¦ªà¦¾à¦°à¥¤', 'à¦¬à¦¿à¦œà§à¦žà¦¾à¦¨à§‡à¦° à¦ªà§à¦°à¦¤à¦¿à¦Ÿà¦¾ à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼à§‡à¦° à¦¸à§ƒà¦œà¦¨à¦¶à§€à¦² à¦ªà§à¦°à¦¶à§à¦¨à§‡à¦° à¦œà§à¦žà¦¾à¦¨ à¦“ à¦…à¦¨à§à¦§à¦¾à¦¬à¦¨ à¦…à¦‚à¦¶ à¦†à¦—à§‡ à¦¶à§‡à¦· à¦•à¦°à§‹à¥¤', 'à¦‡à¦‚à¦°à§‡à¦œà¦¿: à¦ªà§à¦°à¦¤à¦¿à¦¦à¦¿à¦¨ à§§à¦Ÿà¦¾ paragraph/composition à¦†à¦° à§§à§¦à¦Ÿà¦¾ à¦¨à¦¤à§à¦¨ à¦¶à¦¬à§à¦¦à¥¤', 'à¦¬à¦¾à¦‚à¦²à¦¾ à¦¬à§à¦¯à¦¾à¦•à¦°à¦£ à¦“ MCQ: à¦¸à¦ªà§à¦¤à¦¾à¦¹à§‡ à§¨ à¦¦à¦¿à¦¨à¥¤', 'à¦¸à¦ªà§à¦¤à¦¾à¦¹à§‡ à§§à¦Ÿà¦¾ à¦ªà§‚à¦°à§à¦£ à¦®à¦¡à§‡à¦² à¦Ÿà§‡à¦¸à§à¦Ÿ à¦¦à¦¾à¦“, à¦­à§à¦²à¦—à§à¦²à§‹ à¦†à¦²à¦¾à¦¦à¦¾ à¦–à¦¾à¦¤à¦¾à¦¯à¦¼ à¦²à§‡à¦–à§‹à¥¤', 'à¦ªà¦°à§€à¦•à§à¦·à¦¾à¦° à¦†à¦—à§‡à¦° à§¨ à¦®à¦¾à¦¸: à¦¶à§à¦§à§ à¦°à¦¿à¦­à¦¿à¦¶à¦¨ + à¦¬à¦¿à¦—à¦¤ à¦¬à¦›à¦°à§‡à¦° à¦¬à§‹à¦°à§à¦¡ à¦ªà§à¦°à¦¶à§à¦¨à¥¤'],\nhsc: ['à¦ªà¦¦à¦¾à¦°à§à¦¥, à¦°à¦¸à¦¾à¦¯à¦¼à¦¨, à¦‰à¦šà§à¦šà¦¤à¦° à¦—à¦£à¦¿à¦¤: à¦ªà§à¦°à¦¤à¦¿à¦¦à¦¿à¦¨ à¦…à¦¨à§à¦¤à¦¤ à§¨à¦Ÿà¦¾ à¦¬à¦¿à¦·à¦¯à¦¼ à¦˜à§à¦°à¦¿à¦¯à¦¼à§‡ à¦ªà¦¡à¦¼à§‹à¥¤', 'à¦¸à§‚à¦¤à§à¦° à¦†à¦° à¦¬à¦¿à¦•à§à¦°à¦¿à¦¯à¦¼à¦¾à¦° à¦†à¦²à¦¾à¦¦à¦¾ à¦›à§‹à¦Ÿ à¦–à¦¾à¦¤à¦¾ à¦°à¦¾à¦–à§‹, à¦ªà§à¦°à¦¤à¦¿à¦¦à¦¿à¦¨ à¦°à¦¾à¦¤à§‡ à§§à§¦ à¦®à¦¿à¦¨à¦¿à¦Ÿ à¦¦à§‡à¦–à§‹à¥¤', 'à¦—à¦¾à¦£à¦¿à¦¤à¦¿à¦• à¦¸à¦®à¦¸à§à¦¯à¦¾: à¦†à¦—à§‡ à¦¬à¦‡à¦¯à¦¼à§‡à¦° à¦‰à¦¦à¦¾à¦¹à¦°à¦£, à¦¤à¦¾à¦°à¦ªà¦° à¦…à¦¨à§à¦¶à§€à¦²à¦¨à§€, à¦¤à¦¾à¦°à¦ªà¦° à¦¬à§‹à¦°à§à¦¡ à¦ªà§à¦°à¦¶à§à¦¨à¥¤', 'à¦œà§€à¦¬à¦¬à¦¿à¦œà§à¦žà¦¾à¦¨à§‡ à¦šà¦¿à¦¤à§à¦° à¦à¦à¦•à§‡ à¦ªà§à¦°à§à¦¯à¦¾à¦•à¦Ÿà¦¿à¦¸ à¦•à¦°à§‹, à¦¨à¦®à§à¦¬à¦° à¦¬à¦¾à¦¡à¦¼à§‡à¥¤', 'ICT à¦†à¦° à¦‡à¦‚à¦°à§‡à¦œà¦¿ à§¨à¦¯à¦¼ à¦ªà¦¤à§à¦° à¦¨à¦¿à¦¯à¦¼à¦®à¦¿à¦¤ à¦…à¦²à§à¦ª à¦…à¦²à§à¦ª à¦•à¦°à§‡ à¦ªà¦¡à¦¼à§‹à¥¤', 'à¦ªà§à¦°à¦¤à¦¿ à¦¸à¦ªà§à¦¤à¦¾à¦¹à§‡ à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼à¦­à¦¿à¦¤à§à¦¤à¦¿à¦• MCQ à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦¦à¦¾à¦“ (à¦à¦‡ à¦¸à¦¾à¦‡à¦Ÿà§‡à¦‡)à¥¤'],\nadmission: ['à¦†à¦—à§‡ HSC à¦à¦° à¦®à§‚à¦² à¦¬à¦‡ à¦­à¦¾à¦²à§‹ à¦•à¦°à§‡ à¦¶à§‡à¦· à¦•à¦°à§‹, à¦¤à¦¾à¦°à¦ªà¦° à¦ªà§à¦°à¦¶à§à¦¨à¦¬à§à¦¯à¦¾à¦‚à¦•à¥¤', 'à¦¬à¦¿à¦—à¦¤ à§§à§¦ à¦¬à¦›à¦°à§‡à¦° à¦ªà§à¦°à¦¶à§à¦¨ à¦¸à¦®à¦¾à¦§à¦¾à¦¨ à¦•à¦°à§‹, à¦•à§‹à¦¨ à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼ à¦¥à§‡à¦•à§‡ à¦¬à§‡à¦¶à¦¿ à¦†à¦¸à§‡ à¦–à§‡à¦¯à¦¼à¦¾à¦² à¦•à¦°à§‹à¥¤', 'à¦¸à¦®à¦¯à¦¼ à¦§à¦°à§‡ MCQ à¦ªà§à¦°à§à¦¯à¦¾à¦•à¦Ÿà¦¿à¦¸: à¦ªà§à¦°à¦¤à¦¿ à¦ªà§à¦°à¦¶à§à¦¨à§‡ à§©à§¦-à§©à§¬ à¦¸à§‡à¦•à§‡à¦¨à§à¦¡à¥¤', 'à¦¨à§‡à¦—à§‡à¦Ÿà¦¿à¦­ à¦®à¦¾à¦°à§à¦•à¦¿à¦‚ à¦®à¦¾à¦¥à¦¾à¦¯à¦¼ à¦°à¦¾à¦–à§‹: à¦¨à¦¿à¦¶à§à¦šà¦¿à¦¤ à¦¨à¦¾ à¦¹à¦²à§‡ à¦†à¦¨à§à¦¦à¦¾à¦œà§‡ à¦¦à¦¾à¦—à¦¿à¦¯à¦¼à§‹ à¦¨à¦¾à¥¤', 'à¦ªà§à¦°à¦¤à¦¿à¦¦à¦¿à¦¨ à§§à¦Ÿà¦¾ à¦®à¦¡à§‡à¦² à¦Ÿà§‡à¦¸à§à¦Ÿ, à¦¤à¦¾à¦°à¦ªà¦° à¦­à§à¦²à§‡à¦° à¦¬à¦¿à¦¶à§à¦²à§‡à¦·à¦£à¥¤', 'à¦‡à¦‚à¦°à§‡à¦œà¦¿ à¦“ à¦¸à¦¾à¦§à¦¾à¦°à¦£ à¦œà§à¦žà¦¾à¦¨ (à¦¯à§‡à¦–à¦¾à¦¨à§‡ à¦²à¦¾à¦—à§‡) à¦ªà§à¦°à¦¤à¦¿à¦¦à¦¿à¦¨ à§©à§¦ à¦®à¦¿à¦¨à¦¿à¦Ÿà¥¤'],\nbcs: ['à¦¸à¦¿à¦²à§‡à¦¬à¦¾à¦¸ à¦ªà§à¦°à¦¿à¦¨à§à¦Ÿ à¦•à¦°à§‡ à¦ªà§à¦°à¦¤à¦¿à¦Ÿà¦¾ à¦Ÿà¦ªà¦¿à¦• à¦¶à§‡à¦· à¦¹à¦²à§‡ à¦Ÿà¦¿à¦• à¦¦à¦¾à¦“à¥¤', 'à¦¬à¦¾à¦‚à¦²à¦¾ à¦“ à¦‡à¦‚à¦°à§‡à¦œà¦¿ à¦¸à¦¾à¦¹à¦¿à¦¤à§à¦¯: à¦²à§‡à¦–à¦•-à¦¬à¦‡-à¦¸à¦¾à¦² à¦Ÿà§‡à¦¬à¦¿à¦² à¦¬à¦¾à¦¨à¦¿à¦¯à¦¼à§‡ à¦®à§à¦–à¦¸à§à¦¥ à¦•à¦°à§‹à¥¤', 'à¦—à¦£à¦¿à¦¤ à¦“ à¦®à¦¾à¦¨à¦¸à¦¿à¦• à¦¦à¦•à§à¦·à¦¤à¦¾: à¦ªà§à¦°à¦¤à¦¿à¦¦à¦¿à¦¨ à§¨à§¦-à§©à§¦à¦Ÿà¦¾ à¦¸à¦®à¦¸à§à¦¯à¦¾à¥¤', 'à¦¸à¦¾à¦®à§à¦ªà§à¦°à¦¤à¦¿à¦• à¦¬à¦¿à¦·à¦¯à¦¼: à¦ªà§à¦°à¦¤à¦¿à¦¦à¦¿à¦¨ à¦ªà¦¤à§à¦°à¦¿à¦•à¦¾/à¦®à¦¾à¦¸à¦¿à¦• à¦•à¦¾à¦°à§‡à¦¨à§à¦Ÿ à¦…à§à¦¯à¦¾à¦«à§‡à¦¯à¦¼à¦¾à¦°à§à¦¸à¥¤', 'à¦¬à¦¿à¦—à¦¤ BCS à¦ªà§à¦°à¦¶à§à¦¨ à¦¬à¦¿à¦¶à§à¦²à§‡à¦·à¦£ à¦¸à¦¬à¦šà§‡à¦¯à¦¼à§‡ à¦œà¦°à§à¦°à¦¿à¥¤', 'à¦¸à¦ªà§à¦¤à¦¾à¦¹à§‡ à§¨à¦Ÿà¦¾ à¦ªà§‚à¦°à§à¦£ à¦®à¦¡à§‡à¦² à¦Ÿà§‡à¦¸à§à¦Ÿ (à§¨à§¦à§¦ à¦¨à¦®à§à¦¬à¦°, à§¨ à¦˜à¦£à§à¦Ÿà¦¾)à¥¤']\n};\nconst GENERAL_TIPS = ['ðŸ… à§¨à§« à¦®à¦¿à¦¨à¦¿à¦Ÿ à¦ªà¦¡à¦¼à¦¾ + à§« à¦®à¦¿à¦¨à¦¿à¦Ÿ à¦¬à¦¿à¦°à¦¤à¦¿ (Pomodoro) à¦®à¦¨à§‹à¦¯à§‹à¦— à¦¬à¦¾à¦¡à¦¼à¦¾à¦¯à¦¼à¥¤', 'ðŸ“µ à¦ªà¦¡à¦¼à¦¾à¦° à¦¸à¦®à¦¯à¦¼ à¦«à§‹à¦¨ à¦…à¦¨à§à¦¯ à¦°à§à¦®à§‡ à¦°à¦¾à¦–à§‹à¥¤', 'ðŸ” à¦†à¦œà¦•à§‡à¦° à¦ªà¦¡à¦¼à¦¾ à¦°à¦¾à¦¤à§‡ à§« à¦®à¦¿à¦¨à¦¿à¦Ÿ, à§© à¦¦à¦¿à¦¨ à¦ªà¦° à¦†à¦¬à¦¾à¦° à§§à§¦ à¦®à¦¿à¦¨à¦¿à¦Ÿ à¦°à¦¿à¦­à¦¿à¦¶à¦¨ à¦¦à¦¾à¦“à¥¤', 'âœï¸ à¦ªà¦¡à¦¼à§‡ à¦¨à¦¿à¦œà§‡ à¦¨à¦¿à¦œà§‡ à¦²à¦¿à¦–à§‡ à¦¦à§‡à¦–à§‹, à¦¶à§à¦§à§ à¦šà§‹à¦– à¦¬à§à¦²à¦¾à¦²à§‡ à¦®à¦¨à§‡ à¦¥à¦¾à¦•à§‡ à¦¨à¦¾à¥¤', 'ðŸ˜´ à¦°à¦¾à¦¤à§‡ à§­-à§® à¦˜à¦£à§à¦Ÿà¦¾ à¦˜à§à¦®, à¦¸à¦•à¦¾à¦²à§‡ à¦•à¦
à¦¿à¦¨ à¦¬à¦¿à¦·à¦¯à¦¼à¥¤', 'ðŸ’§ à¦ªà¦¾à¦¨à¦¿ à¦–à¦¾à¦“, à¦¹à¦¾à¦à¦Ÿà§‹à¥¤ à¦¶à¦°à§€à¦° à¦­à¦¾à¦²à§‹ à¦¥à¦¾à¦•à¦²à§‡ à¦®à¦¾à¦¥à¦¾à¦“ à¦­à¦¾à¦²à§‹ à¦šà¦²à§‡à¥¤'];\nlet studyTab = 'routine', pomo = null, swatch = null;\n/* ---------- à¦ªà¦¡à¦¼à¦¾à¦° à¦¸à¦®à¦¯à¦¼ à¦¸à¦¾à¦°à§à¦­à¦¾à¦°à§‡ à¦¸à§‡à¦­ (study-time logging) ---------- */\nlet STUDY = { acc: 0, min: null };\nasync function studyBeatSend(force) {\n
 const me = getMe();\n
 if (!me.roll || !me.token) { STUDY.acc = 0; return; }\n
 if (STUDY.acc < 1 || (!force && STUDY.acc < 180)) return;\n
 const send = Math.min(600, STUDY.acc);\n
 try { const r = await api('studyBeat', me.roll, me.token, send); if (r && !r.skipped) { STUDY.acc -= send; STUDY.min = { total: r.totalMin, today: r.todayMin }; store.set('stime', { total: r.totalMin, today: r.todayMin, day: todayKey() }); } }\n
 catch (e) {}\n}\nfunction studyTick() { STUDY.acc++; if (STUDY.acc >= 180) studyBeatSend(); }\n// flush remaining study seconds when the student leaves / backgrounds the app\nif (!window.__STUDY_WIRED) { window.__STUDY_WIRED = 1; document.addEventListener('visibilitychange', () => { if (document.hidden) studyBeatSend(true); }); window.addEventListener('pagehide', () => studyBeatSend(true)); }\nfunction stimeToday() { const s = store.get('stime', null); return s && s.day === todayKey() ? s : null; }\nconst fmtMin = m => { m = Math.max(0, Math.round(m || 0)); return m >= 60 ? Math.floor(m / 60) + 'h ' + (m % 60) + 'min' : m + 'min'; };\n/* ---------- ðŸ“– à¦ªà¦¡à¦¼à¦¾ à¦¶à§à¦°à§/à¦¶à§‡à¦·: open-ended study stopwatch (counts up, keeps running while you read any page) ---------- */\nconst swFmt = s => { const h = Math.floor(s / 3600), m = Math.floor(s % 3600 / 60), se = s % 60; return (h ? h + ':' + String(m).padStart(2, '0') : m) + ':' + String(se).padStart(2, '0'); };\nfunction swFloatHtml() {\n
 let el = document.getElementById('swFloat');\n
 if (!swatch || !swatch.run) { if (el) el.remove(); return; }\n
 if (!el) { el = document.createElement('div'); el.id = 'swFloat'; el.className = 'sw-float'; document.body.appendChild(el); el.onclick = swStop; }\n
 el.innerHTML = '<span class=\"sw-dot\"></span>ðŸ“– à¦ªà¦¡à¦¼à¦›à§‹ Â· <b>' + swFmt(swatch.sec) + '</b> &nbsp;â¹ à¦¥à¦¾à¦®à¦¾à¦“';\n}\nfunction swReflect() { const g = document.getElementById('swGo'), run = !!(swatch && swatch.run); if (g) { g.textContent = run ? 'â¹ à¦ªà¦¡à¦¼à¦¾ à¦¶à§‡à¦·' : 'ðŸ“– à¦ªà¦¡à¦¼à¦¾ à¦¶à§à¦°à§'; g.classList.toggle('warm', run); } const c = document.getElementById('swClock'); if (c) c.textContent = swFmt(swatch ? swatch.sec : 0); swFloatHtml(); }\nfunction swStart() {\n
 const me = getMe(); if (!me.roll || !me.token) { toast('à¦†à¦—à§‡ à¦ªà§à¦°à§‹à¦«à¦¾à¦‡à¦² à¦¬à¦¾à¦¨à¦¿à¦¯à¦¼à§‡ à¦²à¦—à¦‡à¦¨ à¦•à¦°à§‹'); studentProfile(); return; }\n
 if (!swatch) swatch = { sec: 0, run: false, iv: null };\n
 if (swatch.run) return;\n
 swatch.run = true;\n
 swatch.iv = setInterval(() => { swatch.sec++; studyTick(); const c = document.getElementById('swClock'); if (c) c.textContent = swFmt(swatch.sec); swFloatHtml(); }, 1000);\n
 studyBeatSend(true); // let friends see you're studying soon\n
 toast('à¦ªà¦¡à¦¼à¦¾ à¦¶à§à¦°à§ â± — à¦¬à¦‡/à¦¨à§‹à¦Ÿ à¦–à§à¦²à§‡ à¦ªà¦¡à¦¼à§‹, à¦¶à§‡à¦·à§‡ â¹ à¦šà¦¾à¦ªà§‹');\n
 swReflect();\n}\nfunction swStop() {\n
 if (!swatch || !swatch.run) return;\n
 clearInterval(swatch.iv); swatch.run = false;\n
 const secs = swatch.sec; swatch.sec = 0;\n
 studyBeatSend(true); markStudied();\n
 swReflect();\n
 toast('à¦ªà¦¡à¦¼à¦¾ à¦¶à§‡à¦· âœ“ ' + Math.max(1, Math.round(secs / 60)) + ' à¦®à¦¿à¦¨à¦¿à¦Ÿ à¦¯à§‹à¦— à¦¹à¦²à§‹ ðŸŽ‰');\n
 setTimeout(() => { const t = document.getElementById('swTot'); const stt = stimeToday(); if (t && stt) t.innerHTML = 'à¦†à¦œ à¦ªà¦¡à¦¼à§‡à¦›à§‹: <b>' + fmtMin(stt.today) + '</b> Â· à¦®à§‹à¦Ÿ <b>' + fmtMin(stt.total) + '</b>'; }, 900);\n}\nasync function studyPage() {\nstopTimer(); await siteReady; paintNav('study');\nhero('ðŸ“… à¦°à§à¦Ÿà¦¿à¦¨ à¦“ à¦ªà¦¡à¦¼à¦¾à¦° à¦—à¦¾à¦‡à¦¡', 'à¦¨à¦¿à¦œà§‡à¦° à¦°à§à¦Ÿà¦¿à¦¨ à¦¬à¦¾à¦¨à¦¾à¦“, à¦«à§‹à¦•à¦¾à¦¸ à¦Ÿà¦¾à¦‡à¦®à¦¾à¦° à¦šà¦¾à¦²à¦¾à¦“, à¦ªà§à¦°à¦¤à¦¿à¦¦à¦¿à¦¨ à¦à¦•à¦Ÿà§ à¦à¦•à¦Ÿà§ à¦•à¦°à§‡ à¦à¦—à¦¿à¦¯à¦¼à§‡ à¦¯à¦¾à¦“à¥¤', false);\nif (!F().studyOn) { app.innerHTML = '<div class=\"lift card empty\">à¦à¦‡ à¦¸à§‡à¦•à¦¶à¦¨ à¦à¦–à¦¨ à¦¬à¦¨à§à¦§à¥¤</div>'; return; }\nconst st = streakInfo();\nconst badges = [[3, 'ðŸ¥‰ à§© à¦¦à¦¿à¦¨'], [7, 'ðŸ¥ˆ à§­ à¦¦à¦¿à¦¨'], [15, 'ðŸ¥‡ à§§à§« à¦¦à¦¿à¦¨'], [30, 'ðŸ† à§©à§¦ à¦¦à¦¿à¦¨']];\nconst stm = stimeToday();\nconst timeChip = '<span class=\"tag open\">â± à¦†à¦œ ' + fmtMin(stm ? stm.today : 0) + '</span>' + (stm && stm.total ? '<span class=\"tag\">à¦®à§‹à¦Ÿ ' + fmtMin(stm.total) + '</span>' : '');\napp.innerHTML = '<div class=\"lift paper\"><div class=\"card streak\"><div class=\"fire\">ðŸ”¥<b>' + st.n + '</b></div><div style=\"flex:1\"><b>à¦Ÿà¦¾à¦¨à¦¾ ' + st.n + ' à¦¦à¦¿à¦¨ à¦ªà¦¡à¦¼à§‡à¦›à§‹</b> <span class=\"small mute\">(à¦¸à§‡à¦°à¦¾ ' + (st.best || 0) + ' à¦¦à¦¿à¦¨)</span><div class=\"small\">ðŸ’¡ ' + esc(quoteOfDay()) + '</div><div class=\"row\" style=\"gap:6px;margin-top:6px\">' + timeChip + badges.map(([n, l]) => '<span class=\"tag' + ((st.best || 0) >= n ? ' open' : '') + '\">' + l + '</span>').join('') + '</div></div><button class=\"btn warm\" id=\"sDid\"' + (st.last === todayKey() ? ' disabled' : '') + '>' + (st.last === todayKey() ? 'âœ“ à¦†à¦œ à¦ªà¦¡à¦¼à§‡à¦›à¦¿' : 'âœ… à¦†à¦œ à¦ªà¦¡à¦¼à§‡à¦›à¦¿') + '</button></div>' +\n'<div class=\"tabs\" style=\"margin-top:18px\">' + [['timer', 'â± à¦«à§‹à¦•à¦¾à¦¸ à¦Ÿà¦¾à¦‡à¦®à¦¾à¦°'], ['mates', 'ðŸ‘¥ à¦à¦•à¦¸à¦¾à¦¥à§‡ à¦ªà¦¡à¦¼à¦¿'], ['routine', 'ðŸ“… à¦°à§à¦Ÿà¦¿à¦¨'], ['guide', 'ðŸ§­ à¦ªà¦¡à¦¼à¦¾à¦° à¦—à¦¾à¦‡à¦¡']].map(([k, l]) => '<button class=\"tab' + (studyTab === k ? ' on' : '') + '\" data-st=\"' + k + '\">' + l + '</button>').join('') + '</div><div id=\"sPane\"></div></div>';\ndocument.getElementById('sDid').onclick = () => { markStudied(); toast('à¦¦à¦¾à¦°à§à¦£! à¦•à¦¾à¦²à¦•à§‡à¦“ à¦ªà¦¡à¦¼à¦¬à§‡ à¦•à¦¿à¦¨à§à¦¤à§ ðŸ”¥'); studyPage(); };\napp.querySelectorAll('[data-st]').forEach(b => b.onclick = () => { studyTab = b.dataset.st; studyPage(); });\nconst P = document.getElementById('sPane');\nif (studyTab === 'routine') routinePane(P); else if (studyTab === 'timer') timerPane(P); else if (studyTab === 'mates') matesPane(P); else guidePane(P);\nwindow.scrollTo(0, 0);\n}\nfunction routinePane(P) {\nconst cfg = store.get('rcfg', { sec: (F().sections[0] || 'ssc'), subs: [], start: '16:00', hours: 3, len: 50, brk: 10, off: 6 });\nconst secs = SECTIONS.filter(([k]) => k !== 'other' && secOn(k));\nconst subsFor = sec => SUBJECTS.filter(([k]) => secSubs(sec).includes(k) && k !== 'other');\nconst r = store.get('routine', null);\nP.innerHTML = '<div class=\"card\" style=\"margin-bottom:18px\"><h3>à¦¨à¦¿à¦œà§‡à¦° à¦°à§à¦Ÿà¦¿à¦¨ à¦¬à¦¾à¦¨à¦¾à¦“</h3><div class=\"f2\" style=\"margin-top:10px\"><div><label for=\"rSec\">à¦¤à§à¦®à¦¿ à¦•à¦¿à¦¸à§‡à¦° à¦œà¦¨à§à¦¯ à¦ªà¦¡à¦¼à¦›à§‹?</label><select id=\"rSec\">' + secs.map(([k, ic, l]) => '<option value=\"' + k + '\"' + (cfg.sec === k ? ' selected' : '') + '>' + ic + ' ' + l + '</option>').join('') + '</select></div>' +\n'<div><label for=\"rStart\">à¦•à¦–à¦¨ à¦ªà¦¡à¦¼à¦¾ à¦¶à§à¦°à§ à¦•à¦°à¦¬à§‡?</label><input type=\"time\" id=\"rStart\" value=\"' + esc(cfg.start) + '\"></div><div><label for=\"rH\">à¦¦à¦¿à¦¨à§‡ à¦•à¦¤ à¦˜à¦£à§à¦Ÿà¦¾?</label><select id=\"rH\">' + [1, 2, 3, 4, 5, 6, 7, 8].map(h => '<option' + (h === +cfg.hours ? ' selected' : '') + '>' + h + '</option>').join('') + '</select></div>' +\n'<div><label for=\"rLen\">à¦à¦•à¦Ÿà¦¾à¦¨à¦¾ à¦•à¦¤ à¦®à¦¿à¦¨à¦¿à¦Ÿ?</label><select id=\"rLen\">' + [25, 40, 50, 60, 90].map(h => '<option value=\"' + h + '\"' + (h === +cfg.len ? ' selected' : '') + '>' + h + ' à¦®à¦¿à¦¨à¦¿à¦Ÿ</option>').join('') + '</select></div><div><label for=\"rBrk\">à¦¬à¦¿à¦°à¦¤à¦¿</label><select id=\"rBrk\">' + [5, 10, 15].map(h => '<option value=\"' + h + '\"' + (h === +cfg.brk ? ' selected' : '') + '>' + h + ' à¦®à¦¿à¦¨à¦¿à¦Ÿ</option>').join('') + '</select></div>' +\n'<div><label for=\"rOff\">à¦›à§à¦Ÿà¦¿à¦° à¦¦à¦¿à¦¨</label><select id=\"rOff\"><option value=\"-1\">à¦•à§‹à¦¨à§‹ à¦›à§à¦Ÿà¦¿ à¦¨à§‡à¦‡</option>' + DAYS.map((d, i) => '<option value=\"' + i + '\"' + (i === +cfg.off ? ' selected' : '') + '>' + d + 'à¦¬à¦¾à¦°</option>').join('') + '</select></div></div>' +\n'<label style=\"margin-top:12px\">à¦•à§‹à¦¨ à¦¬à¦¿à¦·à¦¯à¦¼à¦—à§à¦²à§‹ à¦ªà¦¡à¦¼à¦¬à§‡? (à¦•à¦
à¦¿à¦¨à¦Ÿà¦¾ à§¨ à¦¬à¦¾à¦° à¦Ÿà¦¿à¦• à¦¦à¦¿à¦¤à§‡ à¦šà¦¾à¦‡à¦²à§‡ à¦¨à¦¿à¦šà§‡ \"à¦¬à§‡à¦¶à¦¿ à¦¸à¦®à¦¯à¦¼\" à¦ à¦¦à¦¾à¦“)</label><div class=\"row\" id=\"rSubs\" style=\"gap:8px\"></div>' +\n'<label for=\"rHard\" style=\"margin-top:10px\">à¦•à§‹à¦¨ à¦¬à¦¿à¦·à¦¯à¦¼à§‡ à¦¬à§‡à¦¶à¦¿ à¦¸à¦®à¦¯à¦¼ à¦¦à¦°à¦•à¦¾à¦°? (optional)</label><select id=\"rHard\"></select>' +\n'<div class=\"row\" style=\"margin-top:14px\"><button class=\"btn\" id=\"rMake\">ðŸ“… à¦°à§à¦Ÿà¦¿à¦¨ à¦¬à¦¾à¦¨à¦¾à¦“</button>' + (SITE.aiOn && F().aiChat ? '<button class=\"btn ghost\" id=\"rAI\">ðŸ¤– AI à¦¦à¦¿à¦¯à¦¼à§‡ à¦°à§à¦Ÿà¦¿à¦¨ à¦“ à¦ªà¦°à¦¾à¦®à¦°à§à¦¶</button>' : '') + '</div><div id=\"rAIout\" style=\"margin-top:12px\"></div></div><div id=\"rOut\"></div>';\nconst drawSubs = () => {\nconst sec = document.getElementById('rSec').value, list = subsFor(sec), chosen = cfg.subs.filter(s => list.some(([k]) => k === s));\nconst sel = chosen.length ? chosen : list.map(([k]) => k);\ndocument.getElementById('rSubs').innerHTML = list.map(([k, ic, l]) => '<label class=\"subc' + (sel.includes(k) ? ' on' : '') + '\"><input type=\"checkbox\" value=\"' + k + '\"' + (sel.includes(k) ? ' checked' : '') + ' hidden> ' + ic + ' ' + l + '</label>').join('');\ndocument.getElementById('rHard').innerHTML = '<option value=\"\">— à¦¨à§‡à¦‡ —</option>' + list.map(([k, ic, l]) => '<option value=\"' + k + '\"' + (cfg.hard === k ? ' selected' : '') + '>' + ic + ' ' + l + '</option>').join('');\n};\ndrawSubs();\ndocument.getElementById('rSec').onchange = () => { cfg.subs = []; drawSubs(); };\ndocument.getElementById('rSubs').onchange = e => { const l = e.target.closest('label'); if (l) l.classList.toggle('on', e.target.checked); };\nconst read = () => Object.assign(cfg, { sec: document.getElementById('rSec').value, start: document.getElementById('rStart').value || '16:00', hours: +document.getElementById('rH').value, len: +document.getElementById('rLen').value, brk: +document.getElementById('rBrk').value, off: +document.getElementById('rOff').value, hard: document.getElementById('rHard').value, subs: [...document.querySelectorAll('#rSubs input:checked')].map(i => i.value) });\ndocument.getElementById('rMake').onclick = () => {\nread(); if (!cfg.subs.length) return toast('à¦…à¦¨à§à¦¤à¦¤ à¦à¦•à¦Ÿà¦¾ à¦¬à¦¿à¦·à¦¯à¦¼ à¦¬à¦¾à¦›à¦¾à¦‡ à¦•à¦°à§‹');\nconst pool = cfg.subs.slice(); if (cfg.hard && pool.includes(cfg.hard)) pool.push(cfg.hard);\nconst n = Math.max(1, Math.floor(cfg.hours * 60 / (cfg.len + cfg.brk))), [h0, m0] = cfg.start.split(':').map(Number);\nconst fmt = mins => { mins = ((mins % 1440) + 1440) % 1440; let h = Math.floor(mins / 60), m = mins % 60; const ap = h >= 12 ? 'PM' : 'AM'; h = h % 12 || 12; return h + ':' + String(m).padStart(2, '0') + ' ' + ap; };\nlet k = 0; const rows = [];\nfor (let s = 0; s < n; s++) { const t = h0 * 60 + m0 + s * (cfg.len + cfg.brk); rows.push(fmt(t) + ' â€“ ' + fmt(t + cfg.len)); }\nconst grid = DAYS.map((d, di) => di === cfg.off ? rows.map(() => 'rest') : rows.map(() => pool[(k++) % pool.length]));\nconst lastDay = cfg.off >= 0 ? (cfg.off + 6) % 7 : 6; if (grid[lastDay]) { grid[lastDay][rows.length - 1] = 'rev'; if (rows.length > 1) grid[lastDay][0] = 'test'; }\nstore.set('rcfg', cfg); store.set('routine', { rows, grid, sec: cfg.sec, made: Date.now() }); toast('à¦°à§à¦Ÿà¦¿à¦¨ à¦¤à§ˆà¦°à¦¿ âœ“'); routinePane(P);\n};\nconst ai = document.getElementById('rAI');\nif (ai) ai.onclick = () => { read(); aiInto(document.getElementById('rAIout'), 'à¦†à¦®à¦¿ ' + secLabel(cfg.sec) + ' à¦ªà¦°à§€à¦•à§à¦·à¦¾à¦°à§à¦¥à§€à¥¤ à¦†à¦®à¦¾à¦° à¦¬à¦¿à¦·à¦¯à¦¼: ' + cfg.subs.map(subLabel).join(', ') + 'à¥¤ à¦¦à¦¿à¦¨à§‡ ' + cfg.hours + ' à¦˜à¦£à§à¦Ÿà¦¾ à¦ªà¦¡à¦¼à¦¤à§‡ à¦ªà¦¾à¦°à¦¿, ' + cfg.start + ' à¦¥à§‡à¦•à§‡ à¦¶à§à¦°à§à¥¤' + (cfg.hard ? ' ' + subLabel(cfg.hard) + ' à¦ à¦†à¦®à¦¿ à¦¦à§à¦°à§à¦¬à¦²à¥¤' : '') + ' à¦†à¦®à¦¾à¦° à¦œà¦¨à§à¦¯ à¦à¦•à¦Ÿà¦¾ à¦¸à¦¾à¦ªà§à¦¤à¦¾à¦¹à¦¿à¦• à¦ªà¦¡à¦¼à¦¾à¦° à¦°à§à¦Ÿà¦¿à¦¨ (à¦¶à¦¨à¦¿ à¦¥à§‡à¦•à§‡ à¦¶à§à¦•à§à¦°) à¦†à¦° à§«à¦Ÿà¦¾ à¦•à¦¾à¦œà§‡à¦° à¦ªà¦°à¦¾à¦®à¦°à§à¦¶ à¦¦à¦¾à¦“à¥¤ à¦›à§‹à¦Ÿ à¦•à¦°à§‡, à¦Ÿà§‡à¦¬à¦¿à¦²à§‡à¦° à¦¬à¦¦à¦²à§‡ à¦¦à¦¿à¦¨ à¦§à¦°à§‡ à¦¤à¦¾à¦²à¦¿à¦•à¦¾ à¦¦à¦¾à¦“à¥¤'); };\nif (r) {\nconst di = (new Date().getDay() + 1) % 7; // Saturday = 0\nconst lab = v => v === 'rest' ? 'ðŸŒ¿ à¦›à§à¦Ÿà¦¿' : v === 'rev' ? 'ðŸ” à¦°à¦¿à¦­à¦¿à¦¶à¦¨' : v === 'test' ? 'ðŸ“ à¦®à¦¡à§‡à¦² à¦Ÿà§‡à¦¸à§à¦Ÿ' : (SUBJECTS.find(x => x[0] === v) || ['', 'ðŸ“˜'])[1] + ' ' + subLabel(v);\nconst cls = v => v === 'rest' ? 'rest' : v === 'rev' ? 'rev' : v === 'test' ? 'test' : 'sub-' + subKey(v);\nconst todayList = r.grid[di].map((v, i) => [v, r.rows[i], i]).filter(([v]) => v !== 'rest');\nconst tdone = store.get('rtoday_' + todayKey(), []);\nconst doneN = todayList.filter(([, , i]) => tdone.includes(i)).length;\n// find the class happening right now, or the next one, so today's plan is easy to read at a glance\nconst rtMin = s => { const m = String(s).match(/(\\d+):(\\d+)\\s*(AM|PM)?/i); if (!m) return -1; let hh = +m[1] % 12; if (m[3] && /pm/i.test(m[3])) hh += 12; else if (!m[3]) hh = +m[1]; return hh * 60 + +m[2]; };\nconst nowMin = new Date().getHours() * 60 + new Date().getMinutes();\nconst rtSlot = t => { const p = String(t).split(/[â€“-]/); return { s: rtMin(p[0]), e: rtMin(p[1] || p[0]) }; };\nlet nowIdx = -1, nextIdx = -1;\ntodayList.forEach(([, t, i]) => { const sl = rtSlot(t); if (sl.s >= 0 && sl.s <= nowMin && nowMin < sl.e) nowIdx = i; });\nif (nowIdx < 0) for (const [, t, i] of todayList) { if (rtSlot(t).s > nowMin) { nextIdx = i; break; } }\nconst nItem = ix => todayList.find(x => x[2] === ix);\nconst banner = !todayList.length ? '<div class=\"nextup rest\">ðŸŒ¿ à¦†à¦œ à¦›à§à¦Ÿà¦¿ — à¦¬à¦¿à¦¶à§à¦°à¦¾à¦® à¦¨à¦¾à¦“ à¦¬à¦¾ à¦¹à¦¾à¦²à¦•à¦¾ à¦°à¦¿à¦­à¦¿à¦¶à¦¨ à¦•à¦°à§‹à¥¤</div>'\n: nowIdx >= 0 ? '<div class=\"nextup live\">â³ <b>à¦à¦–à¦¨ à¦šà¦²à¦›à§‡:</b>&nbsp;' + esc(lab(nItem(nowIdx)[0])) + ' <span class=\"small\">(' + esc(nItem(nowIdx)[1]) + ')</span></div>'\n: nextIdx >= 0 ? '<div class=\"nextup\">â­ <b>à¦ªà¦°à§‡à¦° à¦•à§à¦²à¦¾à¦¸:</b>&nbsp;' + esc(lab(nItem(nextIdx)[0])) + ' <span class=\"small\">— ' + esc(String(nItem(nextIdx)[1]).split(/[â€“-]/)[0].trim()) + ' à¦¥à§‡à¦•à§‡</span></div>'\n: '<div class=\"nextup done\">ðŸŽ‰ à¦†à¦œà¦•à§‡à¦° à¦¸à¦¬ à¦¸à§‡à¦¶à¦¨ à¦¶à§‡à¦·!</div>';\ndocument.getElementById('rOut').innerHTML = '<div class=\"card today-card\" style=\"margin-bottom:18px\"><div class=\"row\" style=\"justify-content:space-between\"><h3>âœ… à¦†à¦œà¦•à§‡à¦° à¦ªà¦¡à¦¼à¦¾ Â· ' + DAYS[di] + 'à¦¬à¦¾à¦°</h3><span class=\"small\"><b>' + doneN + '</b> / ' + todayList.length + '</span></div>' + banner + '<div class=\"meter\" style=\"margin:8px 0 6px\"><i style=\"width:' + (todayList.length ? Math.round(doneN * 100 / todayList.length) : 0) + '%;background:var(--ok)\"></i></div>' +\n(todayList.length ? todayList.map(([v, t, i]) => '<label class=\"ctl rchk' + (i === nowIdx ? ' now' : i === nextIdx ? ' next' : '') + '\"><input type=\"checkbox\" data-td=\"' + i + '\"' + (tdone.includes(i) ? ' checked' : '') + '><div><b><span class=\"rcell ' + cls(v) + '\">' + esc(lab(v)) + '</span>' + (i === nowIdx ? '<span class=\"rnow\">â— à¦à¦–à¦¨</span>' : i === nextIdx ? '<span class=\"rnext\">â­ à¦ªà¦°à§‡</span>' : '') + '</b><span>â° ' + esc(t) + '</span></div></label>').join('') : '<p class=\"mute\">à¦†à¦œ à¦›à§à¦Ÿà¦¿! à¦¬à¦¿à¦¶à§à¦°à¦¾à¦® à¦¨à¦¾à¦“, à¦¹à¦¾à¦²à¦•à¦¾ à¦°à¦¿à¦­à¦¿à¦¶à¦¨ à¦¦à¦¿à¦¤à§‡ à¦ªà¦¾à¦°à§‹à¥¤ ðŸŒ¿</p>') + '</div>' +\n'<div class=\"card routine\" id=\"rCard\"><div class=\"row\" style=\"justify-content:space-between;margin-bottom:6px\"><div><h3>ðŸ“… à¦†à¦®à¦¾à¦° à¦¸à¦¾à¦ªà§à¦¤à¦¾à¦¹à¦¿à¦• à¦°à§à¦Ÿà¦¿à¦¨</h3><div class=\"small mute\">' + esc(secLabel(r.sec)) + ' Â· à¦¯à§‡à¦•à§‹à¦¨à§‹ à¦˜à¦°à§‡ à¦šà¦¾à¦ª à¦¦à¦¿à¦¯à¦¼à§‡ à¦¬à¦¿à¦·à¦¯à¦¼ à¦¬à¦¦à¦²à¦¾à¦¤à§‡ à¦ªà¦¾à¦°à§‹</div></div><div class=\"row\" style=\"gap:6px\"><button class=\"btn sm ghost\" id=\"rPrint\">ðŸ–¨ Print / PDF</button></div></div>' +\n'<div class=\"scroll rtable\"><table><thead><tr><th>â° à¦¸à¦®à¦¯à¦¼</th>' + DAYS.map((d, i) => '<th' + (i === di ? ' class=\"today\"' : '') + '>' + d + '</th>').join('') + '</tr></thead><tbody>' +\nr.rows.map((t, s) => '<tr><td class=\"rtime\">' + esc(t) + '</td>' + r.grid.map((col, d) => '<td' + (d === di && s === nowIdx ? ' class=\"rnow-cell\"' : '') + '><button class=\"rcell ' + cls(col[s]) + '\" data-cell=\"' + d + ',' + s + '\">' + esc(lab(col[s])) + '</button></td>').join('') + '</tr>').join('') + '</tbody></table></div>' +\n'<div class=\"rdays\">' + DAYS.map((d, di2) => '<div class=\"rday' + (di2 === di ? ' today' : '') + '\"><b>' + d + 'à¦¬à¦¾à¦°' + (di2 === di ? ' Â· à¦†à¦œ' : '') + '</b>' + r.rows.map((t, s) => '<button class=\"rrow' + (di2 === di && s === nowIdx ? ' now' : di2 === di && s === nextIdx ? ' next' : '') + '\" data-cell=\"' + di2 + ',' + s + '\"><span class=\"small mute\">' + esc(t) + '</span><span class=\"rcell ' + cls(r.grid[di2][s]) + '\">' + esc(lab(r.grid[di2][s])) + '</span></button>').join('') + '</div>').join('') + '</div>' +\n'<div class=\"rlegend\">' + [...new Set(r.grid.flat())].map(v => '<span class=\"rcell ' + cls(v) + '\">' + esc(lab(v)) + '</span>').join('') + '</div>' +\n'<p class=\"small mute\" style=\"margin:8px 0 0\">ðŸ’¡ à¦ªà§à¦°à¦¤à¦¿à¦Ÿà¦¾ à¦¸à§‡à¦¶à¦¨à§‡à¦° à¦ªà¦° à¦¬à¦¿à¦°à¦¤à¦¿ à¦¨à¦¾à¦“à¥¤ à¦°à¦¾à¦¤à§‡ à¦˜à§à¦®à¦¾à¦¨à§‹à¦° à¦†à¦—à§‡ à§§à§¦ à¦®à¦¿à¦¨à¦¿à¦Ÿ à¦°à¦¿à¦­à¦¿à¦¶à¦¨à¥¤</p></div>';\ndocument.getElementById('rPrint').onclick = () => window.print();\nP.querySelectorAll('[data-cell]').forEach(b => b.onclick = () => {\nconst [d, sIdx] = b.dataset.cell.split(',').map(Number), cur = r.grid[d][sIdx];\nconst opts = cfg.subs.concat(['rev', 'test', 'rest']);\nconst m = modal('<h3>' + DAYS[d] + 'à¦¬à¦¾à¦° Â· ' + esc(r.rows[sIdx]) + '</h3><p class=\"small mute\">à¦à¦‡ à¦¸à¦®à¦¯à¦¼à§‡ à¦•à§€ à¦ªà¦¡à¦¼à¦¬à§‡?</p><div class=\"row\" style=\"gap:8px\">' + opts.map(v => '<button class=\"rcell big ' + cls(v) + (v === cur ? ' sel' : '') + '\" data-pick=\"' + v + '\">' + esc(lab(v)) + '</button>').join('') + '</div><div class=\"row\" style=\"margin-top:14px\"><button class=\"btn ghost\" id=\"no\">Cancel</button></div>');\nm.querySelector('#no').onclick = closeModal;\nm.querySelectorAll('[data-pick]').forEach(x => x.onclick = () => { r.grid[d][sIdx] = x.dataset.pick; store.set('routine', r); closeModal(); routinePane(P); toast('à¦°à§à¦Ÿà¦¿à¦¨ à¦†à¦ªà¦¡à§‡à¦Ÿ âœ“'); });\n});\nP.querySelectorAll('[data-td]').forEach(c => c.onchange = () => { const s = new Set(store.get('rtoday_' + todayKey(), [])); c.checked ? s.add(+c.dataset.td) : s.delete(+c.dataset.td); store.set('rtoday_' + todayKey(), [...s]); if (s.size === todayList.length && s.size) { markStudied(); confetti(); toast('à¦†à¦œà¦•à§‡à¦° à¦¸à¦¬ à¦ªà¦¡à¦¼à¦¾ à¦¶à§‡à¦·! ðŸŽ‰'); } routinePane(P); });\n}\n}\n/* ---------- ðŸ‘¥ à¦à¦•à¦¸à¦¾à¦¥à§‡ à¦ªà¦¡à¦¼à¦¿: classmates leaderboard (cache-first + background refresh) ---------- */\nlet MATES_IV = null;\nasync function matesPane(P) {\n
 if (MATES_IV) { clearInterval(MATES_IV); MATES_IV = null; }\n
 const me = getMe();\n
 if (!me.roll || !me.token) {\n
 
 P.innerHTML = '<div class=\"card empty\">ðŸ‘¥ à¦¬à¦¨à§à¦§à§à¦°à¦¾ à¦•à§‡ à¦•à¦¤ à¦ªà¦¡à¦¼à¦›à§‡ à¦¦à§‡à¦–à¦¤à§‡ à¦†à¦° à¦à¦•à§‡ à¦…à¦ªà¦°à¦•à§‡ Ping à¦•à¦°à¦¤à§‡ à¦†à¦—à§‡ <b>à¦ªà§à¦°à§‹à¦«à¦¾à¦‡à¦²</b> à¦¬à¦¾à¦¨à¦¿à¦¯à¦¼à§‡ à¦²à¦—à¦‡à¦¨ à¦•à¦°à§‹ (à¦°à§‹à¦² + PIN)à¥¤<div style=\"margin-top:10px\"><button class=\"btn sm\" id=\"mLogin\">à¦ªà§à¦°à§‹à¦«à¦¾à¦‡à¦² / à¦²à¦—à¦‡à¦¨</button></div></div>';\n
 
 const b = document.getElementById('mLogin'); if (b) b.onclick = () => studentProfile(); return;\n
 }\n
 const render = d => {\n
 
 if (!d || !d.on) { P.innerHTML = '<div class=\"card empty\">à¦¶à¦¿à¦•à§à¦·à¦• à¦à¦‡ à¦¸à§à¦¬à¦¿à¦§à¦¾ à¦à¦–à¦¨ à¦¬à¦¨à§à¦§ à¦°à§‡à¦–à§‡à¦›à§‡à¦¨à¥¤</div>'; return; }\n
 
 const list = d.list || [];\n
 
 if (!list.length) { P.innerHTML = '<div class=\"card empty\">à¦à¦–à¦¨à§‹ à¦•à§‡à¦‰ à¦ªà¦¡à¦¼à¦¾ à¦¶à§à¦°à§ à¦•à¦°à§‡à¦¨à¦¿à¥¤ à¦¤à§à¦®à¦¿à¦‡ à¦ªà§à¦°à¦¥à¦® à¦¹à¦“ — â± à¦«à§‹à¦•à¦¾à¦¸ à¦Ÿà¦¾à¦‡à¦®à¦¾à¦° à¦šà¦¾à¦²à¦¾à¦“! ðŸ”¥</div>'; return; }\n
 
 P.innerHTML = '<div class=\"card\" style=\"padding:0;overflow:hidden\"><div class=\"mate-hd\">ðŸ‘¥ à¦à¦•à¦¸à¦¾à¦¥à§‡ à¦ªà¦¡à¦¼à¦¿ <span class=\"small mute\">— à¦•à§‡ à¦•à¦¤ à¦ªà¦¡à¦¼à¦›à§‡</span></div>' +\n
 
 
 list.map((x, i) => '<div class=\"mate' + (x.me ? ' me' : '') + '\">' + avHtml(x.avatar, x.name, 'mate-av') +\n
 
 
 
 '<div class=\"mate-in\"><b>' + (i < 3 ? ['ðŸ¥‡', 'ðŸ¥ˆ', 'ðŸ¥‰'][i] + ' ' : '') + esc(x.name) + (x.me ? ' <span class=\"small mute\">(à¦¤à§à¦®à¦¿)</span>' : '') + '</b><span class=\"small mute\">â± ' + fmtMin(x.min) + ' total' + (x.todayMin ? ' Â· à¦†à¦œ ' + fmtMin(x.todayMin) : '') + '</span></div>' +\n
 
 
 
 (x.studying ? '<span class=\"mate-badge on\">ðŸ“– à¦ªà¦¡à¦¼à¦›à§‡</span>' : (x.me ? '' : '<button class=\"btn sm mate-ping\" data-ping=\"' + esc(x.roll) + '\">ðŸƒ Ping!</button>')) +\n
 
 
 
 '</div>').join('') + '</div><p class=\"small mute\" style=\"margin-top:10px\">â± à¦«à§‹à¦•à¦¾à¦¸ à¦Ÿà¦¾à¦‡à¦®à¦¾à¦° à¦šà¦¾à¦²à¦¾à¦²à§‡ à¦¤à§‹à¦®à¦¾à¦° à¦¸à¦®à¦¯à¦¼ à¦à¦–à¦¾à¦¨à§‡ à¦¯à§‹à¦— à¦¹à¦¬à§‡, à¦¬à¦¨à§à¦§à§à¦°à¦¾ à¦¦à§‡à¦–à¦¬à§‡ à¦¤à§à¦®à¦¿ à¦ªà¦¡à¦¼à¦›à§‹à¥¤</p>';\n
 
 P.querySelectorAll('[data-ping]').forEach(b => b.onclick = async () => { b.disabled = true; b.textContent = 'âœ“ à¦—à§‡à¦›à§‡'; try { await api('studyPing', me.roll, me.token, b.dataset.ping); toast('Ping à¦ªà¦¾à¦
à¦¾à¦¨à§‹ à¦¹à¦²à§‹ ðŸ‘‹'); } catch (e) { toast(e.message); b.disabled = false; b.textContent = 'ðŸƒ Ping!'; } });\n
 };\n
 const cache = store.get('mates', null);\n
 if (cache) render(cache); else P.innerHTML = '<div class=\"card empty\"><div class=\"typing\"><i></i><i></i><i></i></div> à¦¤à¦¾à¦²à¦¿à¦•à¦¾ à¦†à¦¸à¦›à§‡â€¦</div>';\n
 const load = async () => {\n
 
 try { const d = await api('studyMates', me.roll, me.token); store.set('mates', d); if (NAV_ON === 'study' && studyTab === 'mates') render(d);\n
 
 
 if (d.pings && d.pings.length) toast(d.pings.map(p => p.name).join(', ') + ' à¦¤à§‹à¦®à¦¾à¦•à§‡ à¦ªà¦¡à¦¼à¦¤à§‡ à¦¡à¦¾à¦•à¦›à§‡! ðŸ‘‹'); }\n
 
 catch (e) { if (!store.get('mates', null)) P.innerHTML = '<div class=\"notice err\">' + esc(e.message) + '</div>'; }\n
 };\n
 load();\n
 MATES_IV = setInterval(() => { if (NAV_ON === 'study' && studyTab === 'mates' && document.getElementById('sPane')) load(); else { clearInterval(MATES_IV); MATES_IV = null; } }, 30000);\n}\nfunction timerPane(P) {\nconst mins = store.get('pomoLen', 25), cnt = store.get('pomo_' + todayKey(), 0);\nconst stt = stimeToday();\nP.innerHTML = '<div class=\"card pomo sw-card\"><div class=\"small mute\" style=\"text-align:center;line-height:1.7\">ðŸ“– à¦à¦–à¦¨à¦‡ à¦ªà¦¡à¦¼à¦¤à§‡ à¦¬à¦¸à§‡à¦›à§‹? <b>à¦ªà¦¡à¦¼à¦¾ à¦¶à§à¦°à§</b>à¦¤à§‡ à¦šà¦¾à¦ªà§‹ — à¦¬à¦‡/à¦¨à§‹à¦Ÿ à¦–à§à¦²à§‡ à¦ªà¦¡à¦¼à§‹, à¦¶à§‡à¦·à§‡ <b>â¹ à¦ªà¦¡à¦¼à¦¾ à¦¶à§‡à¦·</b>à¥¤ à¦¤à§‹à¦®à¦¾à¦° à¦ªà¦¡à¦¼à¦¾à¦° à¦¸à¦®à¦¯à¦¼ à¦—à§‹à¦¨à¦¾ à¦¹à¦¬à§‡ à¦†à¦° à¦¬à¦¨à§à¦§à§à¦°à¦¾ à¦¦à§‡à¦–à¦¬à§‡ à¦¤à§à¦®à¦¿ à¦ªà¦¡à¦¼à¦›à§‹à¥¤</div>' +\n'<div class=\"clock\" id=\"swClock\">0:00</div>' +\n'<div class=\"row\" style=\"justify-content:center;margin-top:8px\"><button class=\"btn big\" id=\"swGo\">ðŸ“– à¦ªà¦¡à¦¼à¦¾ à¦¶à§à¦°à§</button></div>' +\n'<p class=\"small mute\" id=\"swTot\" style=\"text-align:center;margin:14px 0 0\">' + (stt ? 'à¦†à¦œ à¦ªà¦¡à¦¼à§‡à¦›à§‹: <b>' + fmtMin(stt.today) + '</b> Â· à¦®à§‹à¦Ÿ <b>' + fmtMin(stt.total) + '</b>' : 'à¦ªà¦¡à¦¼à¦¾ à¦¶à§à¦°à§ à¦•à¦°à¦²à§‡ à¦à¦–à¦¾à¦¨à§‡ à¦†à¦œà¦•à§‡à¦° à¦¸à¦®à¦¯à¦¼ à¦¦à§‡à¦–à¦¾à¦¬à§‡à¥¤') + '</p></div>' +\n'<div class=\"card pomo\" style=\"margin-top:14px\"><div class=\"small mute\" style=\"text-align:center\">ðŸ… à¦…à¦¥à¦¬à¦¾ Pomodoro — à¦¨à¦¿à¦°à§à¦¦à¦¿à¦·à§à¦Ÿ à¦¸à¦®à¦¯à¦¼ à¦§à¦°à§‡ à¦ªà¦¡à¦¼à§‹</div><div class=\"row\" style=\"justify-content:center;gap:8px;margin-top:10px\">' + [25, 45, 60].map(m => '<button class=\"subc' + (m === mins ? ' on' : '') + '\" data-pl=\"' + m + '\">' + m + ' à¦®à¦¿à¦¨à¦¿à¦Ÿ</button>').join('') + '</div><div class=\"clock\" id=\"pClock\">' + mins + ':00</div><div class=\"small mute\" id=\"pState\">à¦ªà¦¡à¦¼à¦¾à¦° à¦¸à¦®à¦¯à¦¼à¥¤ à¦«à§‹à¦¨ à¦¦à§‚à¦°à§‡ à¦°à¦¾à¦–à§‹ ðŸ“µ</div>' +\n'<div class=\"row\" style=\"justify-content:center;margin-top:14px\"><button class=\"btn\" id=\"pGo\">â–¶ à¦¶à§à¦°à§</button><button class=\"btn ghost\" id=\"pReset\">â†º à¦°à¦¿à¦¸à§‡à¦Ÿ</button></div><p style=\"margin:16px 0 0\">à¦†à¦œ à¦¶à§‡à¦· à¦•à¦°à§‡à¦›à§‹: <b id=\"pCnt\">' + cnt + '</b> à¦Ÿà¦¾ à¦¸à§‡à¦¶à¦¨ ðŸ…</p></div>';\nconst swGo = document.getElementById('swGo'); if (swGo) swGo.onclick = () => (swatch && swatch.run) ? swStop() : swStart();\nswReflect();\nconst clock = document.getElementById('pClock'), stEl = document.getElementById('pState'), go = document.getElementById('pGo');\nif (pomo && pomo.iv) clearInterval(pomo.iv);\npomo = { left: mins * 60, run: false, rest: false, iv: null };\nconst show = () => { clock.textContent = Math.floor(pomo.left / 60) + ':' + String(pomo.left % 60).padStart(2, '0'); };\nconst beep = () => { try { const a = new (window.AudioContext || window.webkitAudioContext)(), o = a.createOscillator(); o.frequency.value = 880; o.connect(a.destination); o.start(); setTimeout(() => { o.stop(); a.close(); }, 600); } catch (e) {} };\nconst tick = () => {\nif (!document.body.contains(clock)) { clearInterval(pomo.iv); studyBeatSend(true); return; }\npomo.left--; show();\nif (!pomo.rest) studyTick();\nif (pomo.left > 0) return;\nbeep();\nif (!pomo.rest) { const c = store.get('pomo_' + todayKey(), 0) + 1; store.set('pomo_' + todayKey(), c); document.getElementById('pCnt').textContent = c; markStudied(); pomo.rest = true; pomo.left = 5 * 60; stEl.textContent = 'â˜• à§« à¦®à¦¿à¦¨à¦¿à¦Ÿ à¦¬à¦¿à¦°à¦¤à¦¿! à¦‰à¦
à§‡ à¦à¦•à¦Ÿà§ à¦¹à¦¾à¦à¦Ÿà§‹à¥¤'; toast('à¦à¦•à¦Ÿà¦¾ à¦¸à§‡à¦¶à¦¨ à¦¶à§‡à¦·! ðŸ…'); }\nelse { pomo.rest = false; pomo.left = mins * 60; stEl.textContent = 'à¦†à¦¬à¦¾à¦° à¦ªà¦¡à¦¼à¦¾à¦° à¦¸à¦®à¦¯à¦¼ ðŸ“š'; }\n};\ngo.onclick = () => { pomo.run = !pomo.run; go.textContent = pomo.run ? 'â¸ à¦¥à¦¾à¦®à¦¾à¦“' : 'â–¶ à¦šà¦¾à¦²à¦¾à¦“'; if (pomo.run) pomo.iv = setInterval(tick, 1000); else { clearInterval(pomo.iv); studyBeatSend(true); } };\ndocument.getElementById('pReset').onclick = () => timerPane(P);\nP.querySelectorAll('[data-pl]').forEach(b => b.onclick = () => { store.set('pomoLen', +b.dataset.pl); timerPane(P); });\n}\nfunction guidePane(P) {\nconst secs = SECTIONS.filter(([k]) => GUIDES[k] && secOn(k));\nlet g = store.get('gsec', secs[0] ? secs[0][0] : 'ssc');\nP.innerHTML = '<div class=\"row\" style=\"gap:8px;margin-bottom:14px\" id=\"gS\">' + secs.map(([k, ic, l]) => '<button class=\"subc' + (k === g ? ' on' : '') + '\" data-g=\"' + k + '\">' + ic + ' ' + l + '</button>').join('') + '</div>' +\n'<div class=\"card\" style=\"margin-bottom:18px\"><h3>ðŸ§­ ' + esc(secLabel(g)) + ' à¦ªà§à¦°à¦¸à§à¦¤à§à¦¤à¦¿à¦° à¦—à¦¾à¦‡à¦¡</h3><ol style=\"margin:10px 0 0;padding-left:22px;line-height:1.9\">' + (GUIDES[g] || []).map(t => '<li>' + esc(t) + '</li>').join('') + '</ol></div>' +\n'<div class=\"card\" style=\"margin-bottom:18px\"><h3>âœ¨ à¦¸à¦¬à¦¾à¦° à¦œà¦¨à§à¦¯ à¦ªà¦¡à¦¼à¦¾à¦° à¦•à§Œà¦¶à¦²</h3><ul style=\"margin:10px 0 0;padding-left:20px;line-height:1.9;list-style:none\">' + GENERAL_TIPS.map(t => '<li>' + esc(t) + '</li>').join('') + '</ul></div>' +\n(SITE.aiOn && F().aiChat ? '<div class=\"card\"><h3>ðŸ¤– à¦†à¦®à¦¾à¦° à¦œà¦¨à§à¦¯ à¦†à¦²à¦¾à¦¦à¦¾ à¦—à¦¾à¦‡à¦¡</h3><p class=\"small mute\" style=\"margin:4px 0 10px\">à¦¤à§‹à¦®à¦¾à¦° à¦…à¦¬à¦¸à§à¦¥à¦¾ à¦²à§‡à¦–à§‹, AI à¦¤à§‹à¦®à¦¾à¦° à¦œà¦¨à§à¦¯ à¦ªà¦°à¦¿à¦•à¦²à§à¦ªà¦¨à¦¾ à¦¦à§‡à¦¬à§‡à¥¤</p><div class=\"f2\"><div><label for=\"gW\">à¦•à§‹à¦¨ à¦¬à¦¿à¦·à¦¯à¦¼à§‡ à¦¦à§à¦°à§à¦¬à¦²?</label><input type=\"text\" id=\"gW\" placeholder=\"à¦¯à§‡à¦®à¦¨: Physics, English grammar\"></div><div><label for=\"gD\">à¦ªà¦°à§€à¦•à§à¦·à¦¾à¦° à¦†à¦° à¦•à¦¤ à¦¦à¦¿à¦¨ à¦¬à¦¾à¦•à¦¿?</label><input type=\"number\" id=\"gD\" min=\"1\" placeholder=\"à¦¯à§‡à¦®à¦¨: 90\"></div></div><button class=\"btn\" id=\"gGo\" style=\"margin-top:12px\">ðŸ¤– à¦—à¦¾à¦‡à¦¡ à¦¬à¦¾à¦¨à¦¾à¦“</button><div id=\"gOut\" style=\"margin-top:12px\"></div></div>' : '');\nP.querySelectorAll('[data-g]').forEach(b => b.onclick = () => { store.set('gsec', b.dataset.g); guidePane(P); });\nconst gg = document.getElementById('gGo');\nif (gg) gg.onclick = () => aiInto(document.getElementById('gOut'), 'à¦†à¦®à¦¿ ' + secLabel(g) + ' à¦ªà¦°à§€à¦•à§à¦·à¦¾à¦°à§à¦¥à§€à¥¤ à¦¦à§à¦°à§à¦¬à¦² à¦¬à¦¿à¦·à¦¯à¦¼: ' + (document.getElementById('gW').value || 'à¦¬à¦²à¦¿à¦¨à¦¿') + 'à¥¤ à¦ªà¦°à§€à¦•à§à¦·à¦¾à¦° à¦†à¦° ' + (document.getElementById('gD').value || 'à¦…à¦œà¦¾à¦¨à¦¾') + ' à¦¦à¦¿à¦¨ à¦¬à¦¾à¦•à¦¿à¥¤ à¦†à¦®à¦¾à¦•à§‡ à¦¸à¦ªà§à¦¤à¦¾à¦¹ à¦§à¦°à§‡ à¦§à¦¾à¦ªà§‡ à¦§à¦¾à¦ªà§‡ à¦ªà§à¦°à¦¸à§à¦¤à§à¦¤à¦¿à¦° à¦ªà¦°à¦¿à¦•à¦²à§à¦ªà¦¨à¦¾ à¦†à¦° à¦¦à§à¦°à§à¦¬à¦² à¦¬à¦¿à¦·à¦¯à¦¼ à¦­à¦¾à¦²à§‹ à¦•à¦°à¦¾à¦° à¦‰à¦ªà¦¾à¦¯à¦¼ à¦¦à¦¾à¦“à¥¤ à¦¶à§‡à¦·à§‡ à¦à¦•à¦Ÿà¦¾ à¦®à§‹à¦Ÿà¦¿à¦­à§‡à¦¶à¦¨à§‡à¦° à¦²à¦¾à¦‡à¦¨ à¦¦à¦¾à¦“à¥¤');\n}\n\nconst PRON = [['Island', 'à¦†à¦‡à¦²à§à¦¯à¦¾à¦¨à§à¦¡', 'à¦¦à§à¦¬à§€à¦ª (s à¦‰à¦šà§à¦šà¦¾à¦°à¦£ à¦¹à¦¯à¦¼ à¦¨à¦¾)'], ['Subtle', 'à¦¸à¦¾à¦Ÿà¦²', 'à¦¸à§‚à¦•à§à¦·à§à¦® (b à¦¨à§€à¦°à¦¬)'], ['Debt', 'à¦¡à§‡à¦Ÿ', 'à¦‹à¦£ (b à¦¨à§€à¦°à¦¬)'], ['Receipt', 'à¦°à¦¿à¦¸à¦¿à¦Ÿ', 'à¦°à¦¸à¦¿à¦¦ (p à¦¨à§€à¦°à¦¬)'], ['Psychology', 'à¦¸à¦¾à¦‡à¦•à§‹à¦²à¦œà¦¿', 'à¦®à¦¨à§‹à¦¬à¦¿à¦œà§à¦žà¦¾à¦¨ (p à¦¨à§€à¦°à¦¬)'], ['Knowledge', 'à¦¨à¦²à§‡à¦œ', 'à¦œà§à¦žà¦¾à¦¨ (k à¦¨à§€à¦°à¦¬)'], ['Honest', 'à¦…à¦¨à§‡à¦¸à§à¦Ÿ', 'à¦¸à§Ž (h à¦¨à§€à¦°à¦¬)'], ['Hour', 'à¦†à¦“à¦¯à¦¼à¦¾à¦°', 'à¦˜à¦£à§à¦Ÿà¦¾ (h à¦¨à§€à¦°à¦¬)'], ['Wednesday', 'à¦“à¦¯à¦¼à§‡à¦¨à¦œà¦¡à§‡', 'à¦¬à§à¦§à¦¬à¦¾à¦° (d à¦¨à§€à¦°à¦¬)'], ['Colonel', 'à¦•à¦¾à¦°à§à¦¨à§‡à¦²', 'à¦•à¦°à§à¦¨à§‡à¦²'], ['Queue', 'à¦•à¦¿à¦‰', 'à¦²à¦¾à¦‡à¦¨, à¦¸à¦¾à¦°à¦¿'], ['Vegetable', 'à¦­à§‡à¦œà¦Ÿà§‡à¦¬à¦²', 'à¦¸à¦¬à¦œà¦¿'], ['Comfortable', 'à¦•à¦¾à¦®à¦«à¦°à§à¦Ÿà§‡à¦¬à¦²', 'à¦†à¦°à¦¾à¦®à¦¦à¦¾à¦¯à¦¼à¦•'], ['Pronunciation', 'à¦ªà§à¦°à§‹à¦¨à¦¾à¦¨à¦¸à¦¿à¦¯à¦¼à§‡à¦¶à¦¨', 'à¦‰à¦šà§à¦šà¦¾à¦°à¦£'], ['Doubt', 'à¦¡à¦¾à¦‰à¦Ÿ', 'à¦¸à¦¨à§à¦¦à§‡à¦¹ (b à¦¨à§€à¦°à¦¬)'], ['Climb', 'à¦•à§à¦²à¦¾à¦‡à¦®', 'à¦†à¦°à§‹à¦¹à¦£ (b à¦¨à§€à¦°à¦¬)'], ['Often', 'à¦…à¦«à§‡à¦¨', 'à¦ªà§à¦°à¦¾à¦¯à¦¼à¦‡ (t à¦ªà§à¦°à¦¾à¦¯à¦¼ à¦¨à§€à¦°à¦¬)'], ['Recipe', 'à¦°à§‡à¦¸à¦¿à¦ªà¦¿', 'à¦°à¦¾à¦¨à§à¦¨à¦¾à¦° à¦ªà§à¦°à¦£à¦¾à¦²à§€'], ['Clothes', 'à¦•à§à¦²à§‹à¦‰à¦¦à¦œ', 'à¦•à¦¾à¦ªà¦¡à¦¼à¦šà§‹à¦ªà¦¡à¦¼'], ['Schedule', 'à¦¶à§‡à¦¡à¦¿à¦‰à¦² / à¦¸à§à¦•à§‡à¦œà§à¦²', 'à¦¸à¦®à¦¯à¦¼à¦¸à§‚à¦šà¦¿'], ['Determine', 'à¦¡à¦¿à¦Ÿà¦¾à¦°à§à¦®à¦¿à¦¨', 'à¦¨à¦¿à¦°à§à¦§à¦¾à¦°à¦£ à¦•à¦°à¦¾'], ['Women', 'à¦‰à¦‡à¦®à¦¿à¦¨', 'à¦®à¦¹à¦¿à¦²à¦¾à¦°à¦¾']];\nconst VOCAB = [['Abundant', 'à¦ªà§à¦°à¦šà§à¦°', 'Fish is abundant in our rivers.'], ['Benevolent', 'à¦¦à¦¯à¦¼à¦¾à¦²à§, à¦ªà¦°à§‹à¦ªà¦•à¦¾à¦°à§€', 'He is a benevolent man.'], ['Candid', 'à¦¸à§à¦ªà¦·à§à¦Ÿà¦¬à¦¾à¦¦à§€', 'Please give me your candid opinion.'], ['Diligent', 'à¦ªà¦°à¦¿à¦¶à§à¦°à¦®à§€', 'Diligent students shine in life.'], ['Eminent', 'à¦¬à¦¿à¦–à§à¦¯à¦¾à¦¤', 'He is an eminent scientist.'], ['Frugal', 'à¦®à¦¿à¦¤à¦¬à§à¦¯à¦¯à¦¼à§€', 'She lives a frugal life.'], ['Genuine', 'à¦†à¦¸à¦², à¦–à¦¾à¦à¦Ÿà¦¿', 'This is a genuine leather bag.'], ['Hostile', 'à¦¶à¦¤à§à¦°à§à¦­à¦¾à¦¬à¦¾à¦ªà¦¨à§à¦¨', 'The weather was hostile.'], ['Inevitable', 'à¦…à¦¨à¦¿à¦¬à¦¾à¦°à§à¦¯', 'Death is inevitable.'], ['Jovial', 'à¦¹à¦¾à¦¸à¦¿à¦–à§à¦¶à¦¿', 'My uncle is a jovial person.'], ['Keen', 'à¦†à¦—à§à¦°à¦¹à§€, à¦¤à§€à¦•à§à¦·à§à¦£', 'She is keen on learning English.'], ['Lethal', 'à¦ªà§à¦°à¦¾à¦£à¦˜à¦¾à¦¤à§€', 'Smoking can be lethal.'], ['Meticulous', 'à¦…à¦¤à¦¿ à¦¯à¦¤à§à¦¨à¦¶à§€à¦²', 'He is meticulous in his work.'], ['Novice', 'à¦¨à¦¬à§€à¦¨, à¦†à¦¨à¦¾à¦¡à¦¼à¦¿', 'I am a novice in cooking.'], ['Obstinate', 'à¦à¦•à¦—à§à¦à¦¯à¦¼à§‡', 'The child is very obstinate.'], ['Prudent', 'à¦¬à¦¿à¦šà¦•à§à¦·à¦£', 'It is prudent to save money.'], ['Quaint', 'à¦…à¦¦à§à¦­à§à¦¤ à¦¸à§à¦¨à§à¦¦à¦° (à¦ªà§à¦°à¦¨à§‹ à¦§à¦¾à¦à¦šà§‡à¦°)', 'We stayed in a quaint village.'], ['Reluctant', 'à¦…à¦¨à¦¿à¦šà§à¦›à§à¦•', 'He was reluctant to go.'], ['Scarce', 'à¦¦à§à¦°à§à¦²à¦­', 'Water is scarce in the desert.'], ['Tranquil', 'à¦¶à¦¾à¦¨à§à¦¤', 'The lake looked tranquil.'], ['Urge', 'à¦¤à¦¾à¦—à¦¿à¦¦ à¦¦à§‡à¦“à¦¯à¦¼à¦¾', 'I urge you to study regularly.'], ['Vivid', 'à¦‰à¦œà§à¦œà§à¦¬à¦², à¦¸à§à¦ªà¦·à§à¦Ÿ', 'I have a vivid memory of that day.'], ['Wary', 'à¦¸à¦¤à¦°à§à¦•', 'Be wary of strangers online.'], ['Zeal', 'à¦‰à¦¦à§à¦¯à¦®', 'She works with great zeal.'], ['Adequate', 'à¦ªà¦°à§à¦¯à¦¾à¦ªà§à¦¤', 'We have adequate food.'], ['Brief', 'à¦¸à¦‚à¦•à§à¦·à¦¿à¦ªà§à¦¤', 'Give a brief answer.'], ['Cordial', 'à¦†à¦¨à§à¦¤à¦°à¦¿à¦•', 'They gave us a cordial welcome.'], ['Endeavour', 'à¦ªà§à¦°à¦šà§‡à¦·à§à¦Ÿà¦¾', 'Success needs constant endeavour.'], ['Fragile', 'à¦­à¦™à§à¦—à§à¦°', 'Glass is fragile.'], ['Gratitude', 'à¦•à§ƒà¦¤à¦œà§à¦žà¦¤à¦¾', 'I express my gratitude to my teacher.']];\nconst STORIES = [\n{ title: 'The Honest Woodcutter', titleBn: 'à¦¸à§Ž à¦•à¦¾à¦
à§à¦°à§‡', level: 'easy', moral: 'à¦¸à¦¤à¦¤à¦¾à¦‡ à¦¸à¦°à§à¦¬à§‹à¦¤à§à¦¤à¦® à¦ªà¦¨à§à¦¥à¦¾à¥¤', lines: [['Once there lived a poor woodcutter.', 'à¦à¦•à¦¦à¦¾ à¦à¦• à¦—à¦°à¦¿à¦¬ à¦•à¦¾à¦
à§à¦°à§‡ à¦¬à¦¾à¦¸ à¦•à¦°à¦¤à¥¤'], ['He cut wood near a river every day.', 'à¦¸à§‡ à¦ªà§à¦°à¦¤à¦¿à¦¦à¦¿à¦¨ à¦à¦•à¦Ÿà¦¿ à¦¨à¦¦à§€à¦° à¦ªà¦¾à¦¶à§‡ à¦•à¦¾à¦
 à¦•à¦¾à¦Ÿà¦¤à¥¤'], ['One day his axe fell into the water.', 'à¦à¦•à¦¦à¦¿à¦¨ à¦¤à¦¾à¦° à¦•à§à¦¡à¦¼à¦¾à¦²à¦Ÿà¦¿ à¦ªà¦¾à¦¨à¦¿à¦¤à§‡ à¦ªà¦¡à¦¼à§‡ à¦—à§‡à¦²à¥¤'], ['He sat down and started to cry.', 'à¦¸à§‡ à¦¬à¦¸à§‡ à¦ªà¦¡à¦¼à§‡ à¦•à¦¾à¦à¦¦à¦¤à§‡ à¦¶à§à¦°à§ à¦•à¦°à¦²à¥¤'], ['A fairy came up from the river.', 'à¦¨à¦¦à§€ à¦¥à§‡à¦•à§‡ à¦à¦•à¦œà¦¨ à¦ªà¦°à§€ à¦‰à¦
à§‡ à¦à¦²à§‹à¥¤'], ['She showed him a golden axe.', 'à¦¸à§‡ à¦¤à¦¾à¦•à§‡ à¦à¦•à¦Ÿà¦¿ à¦¸à§‹à¦¨à¦¾à¦° à¦•à§à¦¡à¦¼à¦¾à¦² à¦¦à§‡à¦–à¦¾à¦²à¥¤'], ['\"This is not mine,\" said the woodcutter.', '\"à¦à¦Ÿà¦¾ à¦†à¦®à¦¾à¦° à¦¨à¦¾,\" à¦•à¦¾à¦
à§à¦°à§‡ à¦¬à¦²à¦²à¥¤'], ['Then she showed him a silver axe.', 'à¦¤à¦¾à¦°à¦ªà¦° à¦¸à§‡ à¦¤à¦¾à¦•à§‡ à¦à¦•à¦Ÿà¦¿ à¦°à§à¦ªà¦¾à¦° à¦•à§à¦¡à¦¼à¦¾à¦² à¦¦à§‡à¦–à¦¾à¦²à¥¤'], ['He said no again.', 'à¦¸à§‡ à¦†à¦¬à¦¾à¦°à¦“ à¦¨à¦¾ à¦¬à¦²à¦²à¥¤'], ['At last she brought his iron axe.', 'à¦…à¦¬à¦¶à§‡à¦·à§‡ à¦¸à§‡ à¦¤à¦¾à¦° à¦²à§‹à¦¹à¦¾à¦° à¦•à§à¦¡à¦¼à¦¾à¦²à¦Ÿà¦¿ à¦†à¦¨à¦²à¥¤'], ['\"Yes, this is mine!\" he said happily.', '\"à¦¹à§à¦¯à¦¾à¦, à¦à¦Ÿà¦¾ à¦†à¦®à¦¾à¦°!\" à¦¸à§‡ à¦–à§à¦¶à¦¿ à¦¹à¦¯à¦¼à§‡ à¦¬à¦²à¦²à¥¤'], ['The fairy was pleased with his honesty.', 'à¦ªà¦°à§€ à¦¤à¦¾à¦° à¦¸à¦¤à¦¤à¦¾à¦¯à¦¼ à¦–à§à¦¶à¦¿ à¦¹à¦²à§‹à¥¤'], ['She gave him all three axes.', 'à¦¸à§‡ à¦¤à¦¾à¦•à§‡ à¦¤à¦¿à¦¨à¦Ÿà¦¿ à¦•à§à¦¡à¦¼à¦¾à¦²à¦‡ à¦¦à¦¿à¦¯à¦¼à§‡ à¦¦à¦¿à¦²à¥¤']], words: [['woodcutter', 'à¦•à¦¾à¦
à§à¦°à§‡'], ['axe', 'à¦•à§à¦¡à¦¼à¦¾à¦²'], ['fairy', 'à¦ªà¦°à§€'], ['golden', 'à¦¸à§‹à¦¨à¦¾à¦²à¦¿'], ['honesty', 'à¦¸à¦¤à¦¤à¦¾'], ['pleased', 'à¦–à§à¦¶à¦¿']] },\n{ title: 'Mitu and the Rain', titleBn: 'à¦®à¦¿à¦¤à§ à¦†à¦° à¦¬à§ƒà¦·à§à¦Ÿà¦¿', level: 'easy', moral: 'à¦…à¦¨à§à¦¯à¦•à§‡ à¦¸à¦¾à¦¹à¦¾à¦¯à§à¦¯ à¦•à¦°à¦²à§‡ à¦®à¦¨ à¦­à¦¾à¦²à§‹ à¦¥à¦¾à¦•à§‡à¥¤', lines: [['Mitu was walking home from school.', 'à¦®à¦¿à¦¤à§ à¦¸à§à¦•à§à¦² à¦¥à§‡à¦•à§‡ à¦¬à¦¾à¦¡à¦¼à¦¿ à¦«à¦¿à¦°à¦›à¦¿à¦²à¥¤'], ['Suddenly, dark clouds covered the sky.', 'à¦¹à¦
à¦¾à§Ž à¦•à¦¾à¦²à§‹ à¦®à§‡à¦˜à§‡ à¦†à¦•à¦¾à¦¶ à¦¢à§‡à¦•à§‡ à¦—à§‡à¦²à¥¤'], ['It began to rain heavily.', 'à¦œà§‹à¦°à§‡ à¦¬à§ƒà¦·à§à¦Ÿà¦¿ à¦¶à§à¦°à§ à¦¹à¦²à§‹à¥¤'], ['She saw an old man under a tree.', 'à¦¸à§‡ à¦à¦•à¦Ÿà¦¾ à¦—à¦¾à¦›à§‡à¦° à¦¨à¦¿à¦šà§‡ à¦à¦•à¦œà¦¨ à¦¬à§ƒà¦¦à§à¦§ à¦²à§‹à¦•à¦•à§‡ à¦¦à§‡à¦–à¦²à¥¤'], ['He was shivering in the cold.', 'à¦¤à¦¿à¦¨à¦¿ à¦
à¦¾à¦¨à§à¦¡à¦¾à¦¯à¦¼ à¦•à¦¾à¦à¦ªà¦›à¦¿à¦²à§‡à¦¨à¥¤'], ['Mitu opened her umbrella for him.', 'à¦®à¦¿à¦¤à§ à¦¤à¦¾à¦° à¦œà¦¨à§à¦¯ à¦›à¦¾à¦¤à¦¾ à¦–à§à¦²à§‡ à¦¦à¦¿à¦²à¥¤'], ['They walked together to his house.', 'à¦¤à¦¾à¦°à¦¾ à¦à¦•à¦¸à¦¾à¦¥à§‡ à¦¤à¦¾à¦° à¦¬à¦¾à¦¡à¦¼à¦¿ à¦ªà¦°à§à¦¯à¦¨à§à¦¤ à¦¹à¦¾à¦à¦Ÿà¦²à¥¤'], ['The old man thanked her with a smile.', 'à¦¬à§ƒà¦¦à§à¦§ à¦²à§‹à¦•à¦Ÿà¦¿ à¦¹à¦¾à¦¸à¦¿à¦®à§à¦–à§‡ à¦¤à¦¾à¦•à§‡ à¦§à¦¨à§à¦¯à¦¬à¦¾à¦¦ à¦¦à¦¿à¦²à§‡à¦¨à¥¤'], ['Mitu got wet, but she felt very happy.', 'à¦®à¦¿à¦¤à§ à¦­à¦¿à¦œà§‡ à¦—à§‡à¦², à¦•à¦¿à¦¨à§à¦¤à§ à¦¤à¦¾à¦° à¦–à§à¦¬ à¦­à¦¾à¦²à§‹ à¦²à¦¾à¦—à¦²à¥¤']], words: [['suddenly', 'à¦¹à¦
à¦¾à§Ž'], ['covered', 'à¦¢à§‡à¦•à§‡ à¦—à§‡à¦²'], ['heavily', 'à¦œà§‹à¦°à§‡, à¦ªà§à¦°à¦šà§à¦°'], ['shivering', 'à¦•à¦¾à¦à¦ªà¦›à¦¿à¦²'], ['umbrella', 'à¦›à¦¾à¦¤à¦¾'], ['wet', 'à¦­à§‡à¦œà¦¾']] },\n{ title: 'The Dream of Rafi', titleBn: 'à¦°à¦¾à¦«à¦¿à¦° à¦¸à§à¦¬à¦ªà§à¦¨', level: 'medium', moral: 'à¦¨à¦¿à¦¯à¦¼à¦®à¦¿à¦¤ à¦šà§‡à¦·à§à¦Ÿà¦¾à¦¯à¦¼ à¦¸à§à¦¬à¦ªà§à¦¨ à¦¸à¦¤à§à¦¯à¦¿ à¦¹à¦¯à¦¼à¥¤', lines: [['Rafi dreamt of studying at a top university.', 'à¦°à¦¾à¦«à¦¿ à¦à¦•à¦Ÿà¦¿ à¦¸à§‡à¦°à¦¾ à¦¬à¦¿à¦¶à§à¦¬à¦¬à¦¿à¦¦à§à¦¯à¦¾à¦²à¦¯à¦¼à§‡ à¦ªà¦¡à¦¼à¦¾à¦° à¦¸à§à¦¬à¦ªà§à¦¨ à¦¦à§‡à¦–à¦¤à¥¤'], ['However, he was weak in mathematics.', 'à¦¤à¦¬à§‡ à¦¸à§‡ à¦—à¦£à¦¿à¦¤à§‡ à¦¦à§à¦°à§à¦¬à¦² à¦›à¦¿à¦²à¥¤'], ['Instead of giving up, he made a plan.', 'à¦¹à¦¾à¦² à¦›à§‡à¦¡à¦¼à§‡ à¦¨à¦¾ à¦¦à¦¿à¦¯à¦¼à§‡ à¦¸à§‡ à¦à¦•à¦Ÿà¦¾ à¦ªà¦°à¦¿à¦•à¦²à§à¦ªà¦¨à¦¾ à¦•à¦°à¦²à¥¤'], ['He solved ten problems every single day.', 'à¦¸à§‡ à¦ªà§à¦°à¦¤à¦¿à¦¦à¦¿à¦¨ à¦¦à¦¶à¦Ÿà¦¿ à¦•à¦°à§‡ à¦¸à¦®à¦¸à§à¦¯à¦¾ à¦¸à¦®à¦¾à¦§à¦¾à¦¨ à¦•à¦°à¦¤à¥¤'], ['Whenever he made a mistake, he wrote it down.', 'à¦¯à¦–à¦¨à¦‡ à¦¸à§‡ à¦­à§à¦² à¦•à¦°à¦¤, à¦¸à§‡ à¦¸à§‡à¦Ÿà¦¾ à¦²à¦¿à¦–à§‡ à¦°à¦¾à¦–à¦¤à¥¤'], ['Slowly, his notebook of mistakes became shorter.', 'à¦§à§€à¦°à§‡ à¦§à§€à¦°à§‡ à¦¤à¦¾à¦° à¦­à§à¦²à§‡à¦° à¦–à¦¾à¦¤à¦¾ à¦›à§‹à¦Ÿ à¦¹à¦¤à§‡ à¦²à¦¾à¦—à¦²à¥¤'], ['His teacher noticed the change and encouraged him.', 'à¦¤à¦¾à¦° à¦¶à¦¿à¦•à§à¦·à¦• à¦ªà¦°à¦¿à¦¬à¦°à§à¦¤à¦¨à¦Ÿà¦¾ à¦²à¦•à§à¦· à¦•à¦°à¦²à§‡à¦¨ à¦à¦¬à¦‚ à¦¤à¦¾à¦•à§‡ à¦‰à§Žà¦¸à¦¾à¦¹ à¦¦à¦¿à¦²à§‡à¦¨à¥¤'], ['In the admission test, he answered confidently.', 'à¦­à¦°à§à¦¤à¦¿ à¦ªà¦°à§€à¦•à§à¦·à¦¾à¦¯à¦¼ à¦¸à§‡ à¦†à¦¤à§à¦®à¦¬à¦¿à¦¶à§à¦¬à¦¾à¦¸à§‡à¦° à¦¸à¦¾à¦¥à§‡ à¦‰à¦¤à§à¦¤à¦° à¦¦à¦¿à¦²à¥¤'], ['When the result came out, his name was on the list.', 'à¦¯à¦–à¦¨ à¦«à¦² à¦ªà§à¦°à¦•à¦¾à¦¶ à¦¹à¦²à§‹, à¦¤à¦¾à¦²à¦¿à¦•à¦¾à¦¯à¦¼ à¦¤à¦¾à¦° à¦¨à¦¾à¦® à¦›à¦¿à¦²à¥¤'], ['Rafi realised that consistency beats talent.', 'à¦°à¦¾à¦«à¦¿ à¦¬à§à¦à¦² à¦¯à§‡ à¦§à¦¾à¦°à¦¾à¦¬à¦¾à¦¹à¦¿à¦•à¦¤à¦¾ à¦ªà§à¦°à¦¤à¦¿à¦­à¦¾à¦•à§‡à¦“ à¦¹à¦¾à¦°à¦¿à¦¯à¦¼à§‡ à¦¦à§‡à¦¯à¦¼à¥¤']], words: [['however', 'à¦¤à¦¬à§‡'], ['instead of', 'à¦à¦° à¦¬à¦¦à¦²à§‡'], ['noticed', 'à¦²à¦•à§à¦· à¦•à¦°à¦²'], ['encouraged', 'à¦‰à§Žà¦¸à¦¾à¦¹ à¦¦à¦¿à¦²'], ['confidently', 'à¦†à¦¤à§à¦®à¦¬à¦¿à¦¶à§à¦¬à¦¾à¦¸à§‡à¦° à¦¸à¦¾à¦¥à§‡'], ['consistency', 'à¦§à¦¾à¦°à¦¾à¦¬à¦¾à¦¹à¦¿à¦•à¦¤à¦¾']] }\n];\nfunction vocabPane(P) {\nlet i = store.get('vIdx', 0) % VOCAB.length, flip = false;\nconst known = new Set(store.get('vKnown', []));\nconst draw = () => {\nconst [w, bn, ex] = VOCAB[i];\nP.innerHTML = '<div class=\"card flash' + (flip ? ' flip' : '') + '\" id=\"fc\" role=\"button\" tabindex=\"0\"><div class=\"small mute\">' + (i + 1) + ' / ' + VOCAB.length + ' Â· à¦œà¦¾à¦¨à¦¾ à¦¶à¦¬à§à¦¦: ' + known.size + '</div><h2 style=\"font-size:34px;margin:10px 0\">' + esc(w) + '</h2>' + (flip ? '<b style=\"font-size:22px\">' + esc(bn) + '</b><p class=\"mute\"><i>' + esc(ex) + '</i></p>' : '<p class=\"mute\">à¦Ÿà§à¦¯à¦¾à¦ª à¦•à¦°à§‹ à¦…à¦°à§à¦¥ à¦¦à§‡à¦–à¦¤à§‡ ðŸ‘†</p>') + '</div>' +\n'<div class=\"row\" style=\"justify-content:center;margin-top:12px;gap:8px\"><button class=\"btn ghost\" id=\"vP\">â† à¦†à¦—à§‡à¦°</button><button class=\"btn ghost\" data-say=\"' + esc(w) + '\">ðŸ”Š</button><button class=\"btn' + (known.has(i) ? ' ghost' : ' warm') + '\" id=\"vK\">' + (known.has(i) ? 'âœ“ à¦œà¦¾à¦¨à¦¿' : 'à¦œà¦¾à¦¨à¦¿ âœ“') + '</button><button class=\"btn\" id=\"vN\">à¦ªà¦°à§‡à¦° â†’</button></div>';\ndocument.getElementById('fc').onclick = () => { flip = !flip; draw(); };\ndocument.getElementById('vP').onclick = () => { i = (i - 1 + VOCAB.length) % VOCAB.length; flip = false; store.set('vIdx', i); draw(); };\ndocument.getElementById('vN').onclick = () => { i = (i + 1) % VOCAB.length; flip = false; store.set('vIdx', i); draw(); };\ndocument.getElementById('vK').onclick = () => { known.has(i) ? known.delete(i) : known.add(i); store.set('vKnown', [...known]); if (known.size % 10 === 0 && known.size) { confetti(); markStudied(); } draw(); };\n};\ndraw();\n}\n\n/* ---------- English grammar: basic â†’ advanced (own content, Bangla explanations) ---------- */\nconst LEVELS = [['beg', 'ðŸŒ±', 'Beginner', 'à¦¶à§à¦°à§'], ['ele', 'ðŸŒ¿', 'Elementary', 'à¦ªà§à¦°à¦¾à¦¥à¦®à¦¿à¦•'], ['int', 'ðŸŒ³', 'Intermediate', 'à¦®à¦¾à¦à¦¾à¦°à¦¿'], ['adv', 'ðŸ”', 'Advanced', 'à¦‰à¦¨à§à¦¨à¦¤']];\nconst GRAM = [\n{ id: 'start', lv: 'beg', t: 'Start: Basic Sentence (S + V + O)', bn: 'à¦à¦•à¦¦à¦® à¦¶à§à¦°à§: à¦‡à¦‚à¦°à§‡à¦œà¦¿ à¦¬à¦¾à¦•à§à¦¯à§‡à¦° à¦—à¦
à¦¨', body: ['à¦¬à¦¾à¦‚à¦²à¦¾à¦¯à¦¼ à¦†à¦®à¦°à¦¾ à¦¬à¦²à¦¿ \"à¦†à¦®à¦¿ à¦­à¦¾à¦¤ à¦–à¦¾à¦‡\" (à¦•à¦°à§à¦¤à¦¾ + à¦•à¦°à§à¦® + à¦•à§à¦°à¦¿à¦¯à¦¼à¦¾)à¥¤ à¦•à¦¿à¦¨à§à¦¤à§ English à¦ à¦•à§à¦°à¦® à¦¹à¦¯à¦¼: **Subject (à¦•à¦°à§à¦¤à¦¾) + Verb (à¦•à§à¦°à¦¿à¦¯à¦¼à¦¾) + Object (à¦•à¦°à§à¦®)**à¥¤', 'à¦†à¦®à¦¿ (I) + à¦–à¦¾à¦‡ (eat) + à¦­à¦¾à¦¤ (rice) â†’ **I eat rice.**', 'à¦à¦‡ à¦à¦•à¦Ÿà¦¾ à¦¨à¦¿à¦¯à¦¼à¦® à¦®à¦¨à§‡ à¦°à¦¾à¦–à¦²à§‡à¦‡ à¦¹à¦¾à¦œà¦¾à¦° à¦¬à¦¾à¦•à§à¦¯ à¦¬à¦¾à¦¨à¦¾à¦¤à§‡ à¦ªà¦¾à¦°à¦¬à§‡à¥¤', 'Subject à¦¹à¦¤à§‡ à¦ªà¦¾à¦°à§‡: I, you, we, they, he, she, it à¦¬à¦¾ à¦•à§‹à¦¨à§‹ à¦¨à¦¾à¦® (Rahim)à¥¤', 'He/She/It/à¦à¦•à¦œà¦¨à§‡à¦° à¦¨à¦¾à¦® à¦¹à¦²à§‡ verb à¦à¦° à¦¸à¦¾à¦¥à§‡ s/es à¦¯à§‹à¦— à¦¹à¦¯à¦¼: He eats rice. Rahim plays cricket.', 'à¦ªà§à¦°à¦¤à¦¿à¦¦à¦¿à¦¨ à¦¨à¦¿à¦œà§‡à¦° à§«à¦Ÿà¦¾ à¦•à¦¾à¦œ à¦à¦‡ à¦¨à¦¿à¦¯à¦¼à¦®à§‡ English à¦ à¦¬à¦²à§‹: I drink water. I read books. I go to school.'], ex: [['I eat rice.', 'à¦†à¦®à¦¿ à¦­à¦¾à¦¤ à¦–à¦¾à¦‡à¥¤'], ['She reads a book.', 'à¦¸à§‡ à¦à¦•à¦Ÿà¦¿ à¦¬à¦‡ à¦ªà¦¡à¦¼à§‡à¥¤'], ['We play football.', 'à¦†à¦®à¦°à¦¾ à¦«à§à¦Ÿà¦¬à¦² à¦–à§‡à¦²à¦¿à¥¤'], ['Rahim drinks milk.', 'à¦°à¦¹à¦¿à¦® à¦¦à§à¦§ à¦ªà¦¾à¦¨ à¦•à¦°à§‡à¥¤'], ['They love Bangladesh.', 'à¦¤à¦¾à¦°à¦¾ à¦¬à¦¾à¦‚à¦²à¦¾à¦¦à§‡à¦¶à¦•à§‡ à¦­à¦¾à¦²à§‹à¦¬à¦¾à¦¸à§‡à¥¤']], qs: [['\"à¦†à¦®à¦¿ à¦šà¦¾ à¦ªà¦¾à¦¨ à¦•à¦°à¦¿\" English à¦ à¦•à§‹à¦¨à¦Ÿà¦¿?', ['I tea drink.', 'I drink tea.', 'Drink I tea.', 'Tea I drink.'], 1, 'S + V + O: I + drink + teaà¥¤'], ['\"à¦¸à§‡ à¦¸à§à¦•à§à¦²à§‡ à¦¯à¦¾à¦¯à¦¼\" à¦•à§‹à¦¨à¦Ÿà¦¿?', ['He go to school.', 'He goes to school.', 'He to school goes.', 'Goes he school.'], 1, 'He à¦à¦° à¦¸à¦¾à¦¥à§‡ verb + s/es (goes)à¥¤'], ['\"à¦†à¦®à¦°à¦¾ à¦•à§à¦°à¦¿à¦•à§‡à¦Ÿ à¦–à§‡à¦²à¦¿\" à¦•à§‹à¦¨à¦Ÿà¦¿?', ['We play cricket.', 'We plays cricket.', 'We cricket play.', 'Play we cricket.'], 0, 'We à¦à¦° à¦¸à¦¾à¦¥à§‡ s à¦¹à¦¯à¦¼ à¦¨à¦¾à¥¤'], ['\"à¦°à¦¿à¦®à¦¾ à¦—à¦¾à¦¨ à¦—à¦¾à¦¯à¦¼\" à¦•à§‹à¦¨à¦Ÿà¦¿?', ['Rima sing a song.', 'Rima sings a song.', 'Rima a song sings.', 'Sings Rima song.'], 1, 'à¦à¦•à¦œà¦¨à§‡à¦° à¦¨à¦¾à¦®, à¦¤à¦¾à¦‡ singsà¥¤'], ['à¦¬à¦¾à¦•à§à¦¯à§‡à¦° à¦¸à¦
à¦¿à¦• à¦•à§à¦°à¦® à¦•à§‹à¦¨à¦Ÿà¦¿?', ['Verb + Subject + Object', 'Object + Verb + Subject', 'Subject + Verb + Object', 'Subject + Object + Verb'], 2, 'English à¦ S + V + Oà¥¤']] },\n{ id: 'intro', lv: 'beg', t: 'Introduce Yourself', bn: 'à¦¨à¦¿à¦œà§‡à¦° à¦ªà¦°à¦¿à¦šà¦¯à¦¼ à¦¦à§‡à¦“à¦¯à¦¼à¦¾', body: ['à¦ªà§à¦°à¦¥à¦® à¦¦à¦¿à¦¨ à¦¥à§‡à¦•à§‡à¦‡ à¦¨à¦¿à¦œà§‡à¦° à¦¸à¦®à§à¦ªà¦°à§à¦•à§‡ à§«-à§¬ à¦²à¦¾à¦‡à¦¨ à¦¬à¦²à¦¤à§‡ à¦ªà¦¾à¦°à¦¾ à¦–à§à¦¬ à¦œà¦°à§à¦°à¦¿à¥¤', 'à¦¨à¦¾à¦®: **My name is â€¦** / **I am â€¦**', 'à¦¬à¦¯à¦¼à¦¸: **I am fifteen years old.**', 'à¦ªà¦¡à¦¼à¦¾à¦¶à§‹à¦¨à¦¾: **I read in class nine.** / **I am an HSC candidate.**', 'à¦
à¦¿à¦•à¦¾à¦¨à¦¾: **I live in â€¦** / **I am from â€¦**', 'à¦ªà¦›à¦¨à§à¦¦: **I like â€¦** / **My hobby is â€¦**', 'à¦¸à§à¦¬à¦ªà§à¦¨: **I want to be a â€¦**'], ex: [['My name is Nusrat Jahan.', 'à¦†à¦®à¦¾à¦° à¦¨à¦¾à¦® à¦¨à§à¦¸à¦°à¦¾à¦¤ à¦œà¦¾à¦¹à¦¾à¦¨à¥¤'], ['I am sixteen years old.', 'à¦†à¦®à¦¾à¦° à¦¬à¦¯à¦¼à¦¸ à¦·à§‹à¦²à§‹ à¦¬à¦›à¦°à¥¤'], ['I read in class ten at Model School.', 'à¦†à¦®à¦¿ à¦®à¦¡à§‡à¦² à¦¸à§à¦•à§à¦²à§‡ à¦¦à¦¶à¦® à¦¶à§à¦°à§‡à¦£à¦¿à¦¤à§‡ à¦ªà¦¡à¦¼à¦¿à¥¤'], ['I live in Tangail with my family.', 'à¦†à¦®à¦¿ à¦ªà¦°à¦¿à¦¬à¦¾à¦°à§‡à¦° à¦¸à¦¾à¦¥à§‡ à¦Ÿà¦¾à¦™à§à¦—à¦¾à¦‡à¦²à§‡ à¦¥à¦¾à¦•à¦¿à¥¤'], ['I want to be a doctor.', 'à¦†à¦®à¦¿ à¦¡à¦¾à¦•à§à¦¤à¦¾à¦° à¦¹à¦¤à§‡ à¦šà¦¾à¦‡à¥¤']], qs: [['\"à¦†à¦®à¦¾à¦° à¦¬à¦¯à¦¼à¦¸ à¦ªà¦¨à§‡à¦°à§‹\" English à¦?', ['My age fifteen.', 'I am fifteen years old.', 'I have fifteen years.', 'I fifteen years.'], 1, 'à¦¬à¦¯à¦¼à¦¸ à¦¬à¦²à¦¤à§‡ I am â€¦ years oldà¥¤'], ['\"à¦†à¦®à¦¿ à¦¢à¦¾à¦•à¦¾à¦¯à¦¼ à¦¥à¦¾à¦•à¦¿\" English à¦?', ['I live in Dhaka.', 'I living Dhaka.', 'I am live in Dhaka.', 'I lives in Dhaka.'], 0, 'I + live + in + à¦œà¦¾à¦¯à¦¼à¦—à¦¾à¥¤'], ['\"à¦†à¦®à¦¿ à¦‡à¦žà§à¦œà¦¿à¦¨à¦¿à¦¯à¦¼à¦¾à¦° à¦¹à¦¤à§‡ à¦šà¦¾à¦‡\" English à¦?', ['I want be engineer.', 'I want to be an engineer.', 'I wants to be an engineer.', 'I am want engineer.'], 1, 'want to be + a/an + à¦ªà§‡à¦¶à¦¾à¥¤'], ['\"à¦†à¦®à¦¾à¦° à¦¶à¦– à¦¬à¦‡ à¦ªà¦¡à¦¼à¦¾\" English à¦?', ['My hobby is reading books.', 'My hobby read book.', 'I hobby reading.', 'My hobby are reading books.'], 0, 'My hobby is + V-ingà¥¤'], ['à¦¨à¦¿à¦œà§‡à¦° à¦¨à¦¾à¦® à¦¬à¦²à¦¾à¦° à¦¸à¦
à¦¿à¦• à¦¬à¦¾à¦•à§à¦¯ à¦•à§‹à¦¨à¦Ÿà¦¿?', ['My name Rafi.', 'I name is Rafi.', 'My name is Rafi.', 'Me name is Rafi.'], 2, 'My name is â€¦']] },\n{ id: 'sent', lv: 'beg', t: 'Sentence & its kinds', bn: 'à¦¬à¦¾à¦•à§à¦¯ à¦“ à¦¬à¦¾à¦•à§à¦¯à§‡à¦° à¦ªà§à¦°à¦•à¦¾à¦°', body: ['à¦•à¦¯à¦¼à§‡à¦•à¦Ÿà¦¿ à¦¶à¦¬à§à¦¦ à¦®à¦¿à¦²à§‡ à¦¯à¦–à¦¨ à¦à¦•à¦Ÿà¦¾ à¦ªà§‚à¦°à§à¦£ à¦…à¦°à§à¦¥ à¦ªà§à¦°à¦•à¦¾à¦¶ à¦•à¦°à§‡, à¦¤à¦–à¦¨ à¦¤à¦¾à¦•à§‡ **Sentence** à¦¬à¦²à§‡à¥¤ à¦¬à¦¾à¦•à§à¦¯ à¦¸à¦¬à¦¸à¦®à¦¯à¦¼ à¦¬à¦¡à¦¼ à¦¹à¦¾à¦¤à§‡à¦° à¦…à¦•à§à¦·à¦° à¦¦à¦¿à¦¯à¦¼à§‡ à¦¶à§à¦°à§ à¦¹à¦¯à¦¼à¥¤', 'à¦…à¦°à§à¦¥ à¦…à¦¨à§à¦¯à¦¾à¦¯à¦¼à§€ à¦¬à¦¾à¦•à§à¦¯ à§« à¦ªà§à¦°à¦•à¦¾à¦°:', '**Assertive** (à¦¬à¦¿à¦¬à§ƒà¦¤à¦¿à¦®à§‚à¦²à¦•): à¦¸à¦¾à¦§à¦¾à¦°à¦£ à¦•à¦¥à¦¾ à¦¬à¦¾ à¦¨à¦¾-à¦¬à§‹à¦§à¦• à¦•à¦¥à¦¾, à¦¶à§‡à¦·à§‡ à¦¦à¦¾à¦à¦¡à¦¼à¦¿ (.)', '**Interrogative** (à¦ªà§à¦°à¦¶à§à¦¨à¦¬à§‹à¦§à¦•): à¦ªà§à¦°à¦¶à§à¦¨ à¦•à¦°à¦¾ à¦¹à¦¯à¦¼, à¦¶à§‡à¦·à§‡ (?)', '**Imperative** (à¦†à¦¦à§‡à¦¶/à¦…à¦¨à§à¦°à§‹à¦§): Verb à¦¦à¦¿à¦¯à¦¼à§‡ à¦¶à§à¦°à§, à¦•à¦°à§à¦¤à¦¾ (you) à¦²à§à¦•à¦¾à¦¨à§‹ à¦¥à¦¾à¦•à§‡', '**Optative** (à¦‡à¦šà§à¦›à¦¾/à¦ªà§à¦°à¦¾à¦°à§à¦¥à¦¨à¦¾): May à¦¦à¦¿à¦¯à¦¼à§‡ à¦¶à§à¦°à§ à¦¹à¦¯à¦¼', '**Exclamatory** (à¦¬à¦¿à¦¸à§à¦®à¦¯à¦¼): What/How à¦¦à¦¿à¦¯à¦¼à§‡ à¦¶à§à¦°à§, à¦¶à§‡à¦·à§‡ (!)'], ex: [['The sun rises in the east.', 'à¦¸à§‚à¦°à§à¦¯ à¦ªà§‚à¦°à§à¦¬ à¦¦à¦¿à¦•à§‡ à¦“à¦
à§‡à¥¤ (Assertive)'], ['Do you like mangoes?', 'à¦¤à§à¦®à¦¿ à¦•à¦¿ à¦†à¦® à¦ªà¦›à¦¨à§à¦¦ à¦•à¦°à§‹? (Interrogative)'], ['Please open the window.', 'à¦¦à¦¯à¦¼à¦¾ à¦•à¦°à§‡ à¦œà¦¾à¦¨à¦¾à¦²à¦¾à¦Ÿà¦¾ à¦–à§‹à¦²à§‹à¥¤ (Imperative)'], ['May you be happy!', 'à¦¤à§à¦®à¦¿ à¦¸à§à¦–à§€ à¦¹à¦“! (Optative)'], ['What a beautiful flower it is!', 'à¦•à§€ à¦¸à§à¦¨à§à¦¦à¦° à¦«à§à¦²! (Exclamatory)']], qs: [['\"Please help me.\" à¦•à§‹à¦¨ à¦§à¦°à¦¨à§‡à¦° à¦¬à¦¾à¦•à§à¦¯?', ['Assertive', 'Imperative', 'Optative', 'Exclamatory'], 1, 'à¦…à¦¨à§à¦°à§‹à¦§ à¦¬à§‹à¦à¦¾à¦¯à¦¼, Verb à¦¦à¦¿à¦¯à¦¼à§‡ à¦¶à§à¦°à§, à¦¤à¦¾à¦‡ Imperativeà¥¤'], ['\"May Allah bless you.\" à¦•à§‹à¦¨ à¦§à¦°à¦¨à§‡à¦°?', ['Optative', 'Interrogative', 'Assertive', 'Imperative'], 0, 'May à¦¦à¦¿à¦¯à¦¼à§‡ à¦ªà§à¦°à¦¾à¦°à§à¦¥à¦¨à¦¾, à¦¤à¦¾à¦‡ Optativeà¥¤'], ['\"How nice the weather is!\" à¦•à§‹à¦¨ à¦§à¦°à¦¨à§‡à¦°?', ['Interrogative', 'Exclamatory', 'Assertive', 'Imperative'], 1, 'How à¦¦à¦¿à¦¯à¦¼à§‡ à¦¬à¦¿à¦¸à§à¦®à¦¯à¦¼ à¦ªà§à¦°à¦•à¦¾à¦¶, à¦¶à§‡à¦·à§‡ ! à¦šà¦¿à¦¹à§à¦¨à¥¤'], ['à¦•à§‹à¦¨ à¦¬à¦¾à¦•à§à¦¯à¦Ÿà¦¿ Interrogative?', ['He is a doctor.', 'Is he a doctor?', 'Be a doctor.', 'What a doctor!'], 1, 'à¦ªà§à¦°à¦¶à§à¦¨ à¦•à¦°à¦¾ à¦¹à¦šà§à¦›à§‡, à¦¶à§‡à¦·à§‡ ? à¦šà¦¿à¦¹à§à¦¨à¥¤'], ['Imperative sentence à¦ à¦•à¦°à§à¦¤à¦¾ à¦•à§‹à¦¨à¦Ÿà¦¿ à¦²à§à¦•à¦¾à¦¨à§‹ à¦¥à¦¾à¦•à§‡?', ['He', 'I', 'You', 'They'], 2, 'à¦†à¦¦à§‡à¦¶/à¦…à¦¨à§à¦°à§‹à¦§ à¦¸à¦¬à¦¸à¦®à¦¯à¦¼ à¦¸à¦¾à¦®à¦¨à§‡à¦° à¦®à¦¾à¦¨à§à¦·à¦•à§‡ (you) à¦•à¦°à¦¾ à¦¹à¦¯à¦¼à¥¤']] },\n{ id: 'pos', lv: 'beg', t: 'Parts of Speech', bn: 'à¦ªà¦¦ à¦ªà§à¦°à¦•à¦°à¦£', body: ['à¦¬à¦¾à¦•à§à¦¯à§‡ à¦ªà§à¦°à¦¤à¦¿à¦Ÿà¦¿ à¦¶à¦¬à§à¦¦ à§® à¦§à¦°à¦¨à§‡à¦° à¦•à¦¾à¦œ à¦•à¦°à§‡, à¦à¦¦à§‡à¦° **Parts of Speech** à¦¬à¦²à§‡à¥¤', '**Noun** (à¦¬à¦¿à¦¶à§‡à¦·à§à¦¯): à¦•à§‹à¦¨à§‹ à¦•à¦¿à¦›à§à¦° à¦¨à¦¾à¦® â†’ Dhaka, book, honesty', '**Pronoun** (à¦¸à¦°à§à¦¬à¦¨à¦¾à¦®): Noun à¦à¦° à¦¬à¦¦à¦²à§‡ à¦¬à¦¸à§‡ â†’ he, she, they, it', '**Adjective** (à¦¬à¦¿à¦¶à§‡à¦·à¦£): Noun à¦à¦° à¦¦à§‹à¦·-à¦—à§à¦£ à¦¬à§‹à¦à¦¾à¦¯à¦¼ â†’ good, tall, red', '**Verb** (à¦•à§à¦°à¦¿à¦¯à¦¼à¦¾): à¦•à¦¾à¦œ à¦¬à§‹à¦à¦¾à¦¯à¦¼ â†’ go, eat, write, is', '**Adverb** (à¦•à§à¦°à¦¿à¦¯à¦¼à¦¾ à¦¬à¦¿à¦¶à§‡à¦·à¦£): Verb/Adjective à¦•à§‡ à¦¬à¦¿à¦¶à§‡à¦·à¦¿à¦¤ à¦•à¦°à§‡ â†’ quickly, very', '**Preposition**: Noun à¦à¦° à¦†à¦—à§‡ à¦¬à¦¸à§‡ à¦¸à¦®à§à¦ªà¦°à§à¦• à¦¬à§‹à¦à¦¾à¦¯à¦¼ â†’ in, on, at, with', '**Conjunction** (à¦¸à¦‚à¦¯à§‹à¦œà¦•): à¦¶à¦¬à§à¦¦/à¦¬à¦¾à¦•à§à¦¯ à¦œà§‹à¦¡à¦¼à¦¾ à¦¦à§‡à¦¯à¦¼ â†’ and, but, because', '**Interjection** (à¦†à¦¬à§‡à¦—): à¦¹à¦
à¦¾à§Ž à¦…à¦¨à§à¦­à§‚à¦¤à¦¿ â†’ Alas! Hurrah! Oh!', 'à¦®à¦¨à§‡ à¦°à¦¾à¦–à§‹: à¦à¦•à¦‡ à¦¶à¦¬à§à¦¦ à¦¬à¦¾à¦•à§à¦¯à§‡ à¦•à¦¾à¦œ à¦…à¦¨à§à¦¯à¦¾à¦¯à¦¼à§€ à¦†à¦²à¦¾à¦¦à¦¾ Part of Speech à¦¹à¦¤à§‡ à¦ªà¦¾à¦°à§‡à¥¤'], ex: [['She sings beautifully.', 'à¦¸à§‡ à¦¸à§à¦¨à§à¦¦à¦° à¦•à¦°à§‡ à¦—à¦¾à¦¨ à¦—à¦¾à¦¯à¦¼à¥¤ (She = Pronoun, sings = Verb, beautifully = Adverb)'], ['Rahim is an honest boy.', 'à¦°à¦¹à¦¿à¦® à¦à¦•à¦œà¦¨ à¦¸à§Ž à¦›à§‡à¦²à§‡à¥¤ (honest = Adjective)'], ['The book is on the table.', 'à¦¬à¦‡à¦Ÿà¦¿ à¦Ÿà§‡à¦¬à¦¿à¦²à§‡à¦° à¦‰à¦ªà¦°à¥¤ (on = Preposition)'], ['I work hard. / Hard work pays.', 'à¦†à¦®à¦¿ à¦•à¦
à§‹à¦° à¦ªà¦°à¦¿à¦¶à§à¦°à¦® à¦•à¦°à¦¿ (Adverb)à¥¤ / à¦•à¦
à§‹à¦° à¦ªà¦°à¦¿à¦¶à§à¦°à¦® à¦¸à¦«à¦² à¦¹à¦¯à¦¼ (Adjective)à¥¤']], qs: [['\"Quickly\" à¦•à§‹à¦¨ Part of Speech?', ['Adjective', 'Adverb', 'Noun', 'Verb'], 1, 'ly à¦¯à§à¦•à§à¦¤ à¦¹à¦¯à¦¼à§‡ à¦•à¦¾à¦œ à¦•à§€à¦­à¦¾à¦¬à§‡ à¦¹à¦¯à¦¼à§‡à¦›à§‡ à¦¬à§‹à¦à¦¾à¦šà§à¦›à§‡à¥¤'], ['\"Honesty\" à¦•à§‹à¦¨à¦Ÿà¦¿?', ['Noun', 'Adjective', 'Verb', 'Adverb'], 0, 'à¦—à§à¦£à§‡à¦° à¦¨à¦¾à¦®, à¦¤à¦¾à¦‡ Abstract Nounà¥¤'], ['\"Alas! He is dead.\" à¦à¦–à¦¾à¦¨à§‡ Alas à¦•à§€?', ['Conjunction', 'Interjection', 'Preposition', 'Pronoun'], 1, 'à¦¹à¦
à¦¾à§Ž à¦¦à§à¦ƒà¦–à§‡à¦° à¦†à¦¬à§‡à¦—à¥¤'], ['\"He came but I left.\" à¦à¦–à¦¾à¦¨à§‡ \"but\" à¦•à§€?', ['Preposition', 'Adverb', 'Conjunction', 'Adjective'], 2, 'à¦¦à§à¦‡à¦Ÿà¦¾ à¦¬à¦¾à¦•à§à¦¯ à¦œà§à¦¡à¦¼à§‡à¦›à§‡à¥¤'], ['\"She is a fast runner.\" à¦à¦–à¦¾à¦¨à§‡ \"fast\" à¦•à§€?', ['Adverb', 'Adjective', 'Verb', 'Noun'], 1, 'runner (Noun) à¦•à§‡ à¦¬à¦¿à¦¶à§‡à¦·à¦¿à¦¤ à¦•à¦°à§‡à¦›à§‡à¥¤']] },\n{ id: 'noun', lv: 'beg', t: 'Noun & Number', bn: 'à¦¬à¦¿à¦¶à§‡à¦·à§à¦¯ à¦“ à¦¬à¦šà¦¨', body: ['**Noun** à§« à¦ªà§à¦°à¦•à¦¾à¦°: Proper (à¦¨à¦¿à¦°à§à¦¦à¦¿à¦·à§à¦Ÿ à¦¨à¦¾à¦®: Dhaka), Common (à¦œà¦¾à¦¤à¦¿à¦¬à¦¾à¦šà¦•: boy, city), Collective (à¦¸à¦®à¦·à§à¦Ÿà¦¿: team, class), Material (à¦¬à¦¸à§à¦¤à§: gold, water), Abstract (à¦—à§à¦£/à¦…à¦¬à¦¸à§à¦¥à¦¾: honesty, sorrow)à¥¤', '**Countable** à¦¨à¦¾à¦‰à¦¨ à¦—à§‹à¦¨à¦¾ à¦¯à¦¾à¦¯à¦¼ (book, pen), **Uncountable** à¦—à§‹à¦¨à¦¾ à¦¯à¦¾à¦¯à¦¼ à¦¨à¦¾ (water, rice, advice, information)à¥¤', 'à¦¬à¦¹à§à¦¬à¦šà¦¨ (Plural) à¦¸à¦¾à¦§à¦¾à¦°à¦£à¦¤ s/es à¦¯à§‹à¦— à¦•à¦°à§‡: book â†’ books, box â†’ boxes, baby â†’ babiesà¥¤', 'à¦…à¦¨à¦¿à¦¯à¦¼à¦®à¦¿à¦¤: man â†’ men, child â†’ children, foot â†’ feet, tooth â†’ teeth, mouse â†’ miceà¥¤', 'à¦•à¦¿à¦›à§ à¦¶à¦¬à§à¦¦ à¦¸à¦¬à¦¸à¦®à¦¯à¦¼ à¦à¦•à¦¬à¦šà¦¨: information, advice, furniture, newsà¥¤'], ex: [['The team is playing well.', 'à¦¦à¦²à¦Ÿà¦¿ à¦­à¦¾à¦²à§‹ à¦–à§‡à¦²à¦›à§‡à¥¤ (team = Collective)'], ['Honesty is the best policy.', 'à¦¸à¦¤à¦¤à¦¾à¦‡ à¦¸à¦°à§à¦¬à§‹à¦¤à§à¦¤à¦® à¦ªà¦¨à§à¦¥à¦¾à¥¤ (Abstract)'], ['The children are in the field.', 'à¦¶à¦¿à¦¶à§à¦°à¦¾ à¦®à¦¾à¦
à§‡ à¦†à¦›à§‡à¥¤ (child à¦à¦° plural)'], ['He gave me some advice.', 'à¦¸à§‡ à¦†à¦®à¦¾à¦•à§‡ à¦•à¦¿à¦›à§ à¦‰à¦ªà¦¦à§‡à¦¶ à¦¦à¦¿à¦²à¥¤ (advices à¦¨à¦¯à¦¼)']], qs: [['\"Gold\" à¦•à§‹à¦¨ à¦§à¦°à¦¨à§‡à¦° Noun?', ['Proper', 'Material', 'Collective', 'Abstract'], 1, 'à¦¬à¦¸à§à¦¤à§à¦° à¦¨à¦¾à¦®à¥¤'], ['\"Child\" à¦à¦° Plural à¦•à§‹à¦¨à¦Ÿà¦¿?', ['Childs', 'Childes', 'Children', 'Childrens'], 2, 'à¦…à¦¨à¦¿à¦¯à¦¼à¦®à¦¿à¦¤ Pluralà¥¤'], ['à¦•à§‹à¦¨à¦Ÿà¦¿ à¦¸à¦
à¦¿à¦•?', ['He gave me many informations.', 'He gave me much information.', 'He gave me an information.', 'He gave me informations.'], 1, 'Information uncountable, à¦¤à¦¾à¦‡ s à¦¹à¦¯à¦¼ à¦¨à¦¾, much à¦¬à¦¸à§‡à¥¤'], ['\"Army\" à¦•à§‹à¦¨ à¦§à¦°à¦¨à§‡à¦° Noun?', ['Collective', 'Common', 'Material', 'Abstract'], 0, 'à¦…à¦¨à§‡à¦• à¦¸à§ˆà¦¨à§à¦¯à§‡à¦° à¦¸à¦®à¦·à§à¦Ÿà¦¿à¥¤'], ['\"Box\" à¦à¦° Plural?', ['Boxs', 'Boxes', 'Boxies', 'Boxen'], 1, 'x à¦¦à¦¿à¦¯à¦¼à§‡ à¦¶à§‡à¦· à¦¹à¦²à§‡ es à¦¯à§‹à¦— à¦¹à¦¯à¦¼à¥¤']] },\n{ id: 'pron', lv: 'beg', t: 'Pronoun', bn: 'à¦¸à¦°à§à¦¬à¦¨à¦¾à¦®', body: ['Noun à¦¬à¦¾à¦°à¦¬à¦¾à¦° à¦¨à¦¾ à¦¬à¦²à§‡ à¦¤à¦¾à¦° à¦¬à¦¦à¦²à§‡ **Pronoun** à¦¬à§à¦¯à¦¬à¦¹à¦¾à¦° à¦•à¦°à¦¿à¥¤', '**Subject form** (à¦•à¦°à§à¦¤à¦¾): I, we, you, he, she, it, they', '**Object form** (à¦•à¦°à§à¦®): me, us, you, him, her, it, them', '**Possessive**: my/mine, our/ours, your/yours, his, her/hers, their/theirs', '**Reflexive**: myself, yourself, himself, herself, ourselves, themselves', 'Preposition à¦à¦° à¦ªà¦°à§‡ à¦¸à¦¬à¦¸à¦®à¦¯à¦¼ Object form à¦¬à¦¸à§‡: with me, for him, between you and meà¥¤'], ex: [['He gave me a pen.', 'à¦¸à§‡ à¦†à¦®à¦¾à¦•à§‡ à¦à¦•à¦Ÿà¦¾ à¦•à¦²à¦® à¦¦à¦¿à¦²à¥¤'], ['This book is mine.', 'à¦à¦‡ à¦¬à¦‡à¦Ÿà¦¾ à¦†à¦®à¦¾à¦°à¥¤'], ['She did it herself.', 'à¦¸à§‡ à¦¨à¦¿à¦œà§‡à¦‡ à¦à¦Ÿà¦¾ à¦•à¦°à§‡à¦›à§‡à¥¤'], ['This is between you and me.', 'à¦à¦Ÿà¦¾ à¦¤à§‹à¦®à¦¾à¦° à¦†à¦° à¦†à¦®à¦¾à¦° à¦®à¦§à§à¦¯à§‡à¥¤ (between you and I à¦­à§à¦²)']], qs: [['He gave the book to ___.', ['I', 'me', 'my', 'mine'], 1, 'Preposition (to) à¦à¦° à¦ªà¦°à§‡ Object formà¥¤'], ['This pen is ___.', ['her', 'hers', 'she', 'herself'], 1, 'Noun à¦›à¦¾à¦¡à¦¼à¦¾ à¦à¦•à¦¾ à¦¬à¦¸à¦²à§‡ hersà¥¤'], ['They enjoyed ___ at the party.', ['them', 'their', 'themselves', 'theirs'], 2, 'à¦•à¦°à§à¦¤à¦¾ à¦¨à¦¿à¦œà§‡à¦•à§‡à¦‡ à¦‰à¦ªà¦­à§‹à¦— à¦•à¦°à§‡à¦›à§‡, Reflexiveà¥¤'], ['___ and I are friends.', ['Him', 'He', 'His', 'Himself'], 1, 'à¦•à¦°à§à¦¤à¦¾ à¦¹à¦¿à¦¸à§‡à¦¬à§‡ Subject formà¥¤'], ['Let ___ go.', ['we', 'us', 'our', 'ours'], 1, 'Let à¦à¦° à¦ªà¦°à§‡ Object formà¥¤']] },\n{ id: 'art', lv: 'beg', t: 'Articles (a, an, the)', bn: 'à¦†à¦°à§à¦Ÿà¦¿à¦•à§‡à¦²', body: ['**a**: à¦¬à§à¦¯à¦žà§à¦œà¦¨à¦¬à¦°à§à¦£à§‡à¦° (consonant) **à¦‰à¦šà§à¦šà¦¾à¦°à¦£à§‡à¦°** à¦†à¦—à§‡ â†’ a book, a university (à¦‡à¦‰), a one-taka note (à¦“à¦¯à¦¼à¦¾à¦¨)', '**an**: à¦¸à§à¦¬à¦°à¦¬à¦°à§à¦£à§‡à¦° (vowel) **à¦‰à¦šà§à¦šà¦¾à¦°à¦£à§‡à¦°** à¦†à¦—à§‡ â†’ an apple, an hour (h à¦¨à§€à¦°à¦¬), an MA, an honest man', '**the**: à¦¨à¦¿à¦°à§à¦¦à¦¿à¦·à§à¦Ÿ à¦•à¦¿à¦›à§, à¦¯à¦¾ à¦à¦•à¦Ÿà¦¾à¦‡ à¦†à¦›à§‡, à¦¨à¦¦à§€-à¦¸à¦¾à¦—à¦°-à¦ªà¦°à§à¦¬à¦¤à¦®à¦¾à¦²à¦¾, superlative à¦à¦° à¦†à¦—à§‡, à¦¬à¦¾à¦¦à§à¦¯à¦¯à¦¨à§à¦¤à§à¦°à§‡à¦° à¦†à¦—à§‡ â†’ the sun, the Padma, the best, the guitar', 'Article à¦¬à¦¸à§‡ à¦¨à¦¾: à¦¬à§à¦¯à¦•à§à¦¤à¦¿à¦° à¦¨à¦¾à¦®, à¦­à¦¾à¦·à¦¾, à¦–à§‡à¦²à¦¾à¦° à¦¨à¦¾à¦®, à¦–à¦¾à¦¬à¦¾à¦°à§‡à¦° à¦¨à¦¾à¦®, à¦¬à§‡à¦¶à¦¿à¦°à¦­à¦¾à¦— à¦¦à§‡à¦¶à§‡à¦° à¦¨à¦¾à¦® â†’ I speak English. He plays cricket.', 'à¦•à¦¿à¦¨à§à¦¤à§: the USA, the UK, the Netherlands (the à¦¬à¦¸à§‡)à¥¤'], ex: [['He is an honest man.', 'à¦¸à§‡ à¦à¦•à¦œà¦¨ à¦¸à§Ž à¦²à§‹à¦•à¥¤ (h à¦¨à§€à¦°à¦¬, à¦¤à¦¾à¦‡ an)'], ['She is a university student.', 'à¦¸à§‡ à¦¬à¦¿à¦¶à§à¦¬à¦¬à¦¿à¦¦à§à¦¯à¦¾à¦²à¦¯à¦¼à§‡à¦° à¦›à¦¾à¦¤à§à¦°à§€à¥¤ (à¦‡à¦‰ à¦‰à¦šà§à¦šà¦¾à¦°à¦£, à¦¤à¦¾à¦‡ a)'], ['The Padma is a big river.', 'à¦ªà¦¦à§à¦®à¦¾ à¦à¦•à¦Ÿà¦¿ à¦¬à¦¡à¦¼ à¦¨à¦¦à§€à¥¤'], ['He is the best student in the class.', 'à¦¸à§‡ à¦•à§à¦²à¦¾à¦¸à§‡à¦° à¦¸à§‡à¦°à¦¾ à¦›à¦¾à¦¤à§à¦°à¥¤']], qs: [['He is ___ honest man.', ['a', 'an', 'the', 'no article'], 1, 'h à¦¨à§€à¦°à¦¬, à¦‰à¦šà§à¦šà¦¾à¦°à¦£ \"à¦…à¦¨à§‡à¦¸à§à¦Ÿ\"à¥¤'], ['___ Padma is a big river.', ['A', 'An', 'The', 'no article'], 2, 'à¦¨à¦¦à§€à¦° à¦¨à¦¾à¦®à§‡à¦° à¦†à¦—à§‡ theà¥¤'], ['She is ___ university student.', ['a', 'an', 'the', 'no article'], 0, 'à¦‰à¦šà§à¦šà¦¾à¦°à¦£ \"à¦‡à¦‰à¦¨à¦¿à¦­à¦¾à¦°à§à¦¸à¦¿à¦Ÿà¦¿\", y-à¦§à§à¦¬à¦¨à¦¿à¥¤'], ['I play ___ cricket.', ['a', 'the', 'an', 'no article'], 3, 'à¦–à§‡à¦²à¦¾à¦° à¦¨à¦¾à¦®à§‡à¦° à¦†à¦—à§‡ article à¦¬à¦¸à§‡ à¦¨à¦¾à¥¤'], ['___ sun rises in the east.', ['A', 'The', 'An', 'no article'], 1, 'à¦à¦•à¦Ÿà¦¾à¦‡ à¦¸à§‚à¦°à§à¦¯, à¦¤à¦¾à¦‡ theà¥¤']] },\n{ id: 'be', lv: 'beg', t: 'Be verbs & Have verbs', bn: 'Be à¦“ Have à¦•à§à¦°à¦¿à¦¯à¦¼à¦¾', body: ['**Be verb** à¦…à¦¬à¦¸à§à¦¥à¦¾ à¦¬à§‹à¦à¦¾à¦¯à¦¼ (à¦¹à¦“à¦¯à¦¼à¦¾/à¦¥à¦¾à¦•à¦¾): am, is, are (present); was, were (past); be, been, beingà¥¤', 'I â†’ am, He/She/It/à¦à¦•à¦¬à¦šà¦¨ â†’ is, We/You/They/à¦¬à¦¹à§à¦¬à¦šà¦¨ â†’ areà¥¤', 'Past à¦: I/He/She/It â†’ was, We/You/They â†’ wereà¥¤', '**Have verb** (à¦¥à¦¾à¦•à¦¾/à¦†à¦›à§‡): I/We/You/They â†’ have, He/She/It â†’ has, past à¦ à¦¸à¦¬à¦¾à¦° à¦œà¦¨à§à¦¯ hadà¥¤', 'à¦…à¦§à¦¿à¦•à¦¾à¦° à¦¬à§‹à¦à¦¾à¦¤à§‡: I have a car (à¦†à¦®à¦¾à¦° à¦à¦•à¦Ÿà¦¾ à¦—à¦¾à¦¡à¦¼à¦¿ à¦†à¦›à§‡)à¥¤'], ex: [['I am a student.', 'à¦†à¦®à¦¿ à¦à¦•à¦œà¦¨ à¦›à¦¾à¦¤à§à¦°à¥¤'], ['They were at home yesterday.', 'à¦¤à¦¾à¦°à¦¾ à¦—à¦¤à¦•à¦¾à¦² à¦¬à¦¾à¦¡à¦¼à¦¿à¦¤à§‡ à¦›à¦¿à¦²à¥¤'], ['She has two brothers.', 'à¦¤à¦¾à¦° à¦¦à§à¦‡ à¦­à¦¾à¦‡ à¦†à¦›à§‡à¥¤'], ['We had a lot of fun.', 'à¦†à¦®à¦°à¦¾ à¦…à¦¨à§‡à¦• à¦®à¦œà¦¾ à¦•à¦°à§‡à¦›à¦¿à¦²à¦¾à¦®à¥¤']], qs: [['They ___ my friends.', ['is', 'am', 'are', 'was'], 2, 'They à¦¬à¦¹à§à¦¬à¦šà¦¨, present à¦ areà¥¤'], ['He ___ a new bicycle.', ['have', 'has', 'are', 'am'], 1, 'He à¦à¦° à¦¸à¦¾à¦¥à§‡ hasà¥¤'], ['I ___ ill yesterday.', ['am', 'were', 'was', 'is'], 2, 'Past, I à¦à¦° à¦¸à¦¾à¦¥à§‡ wasà¥¤'], ['We ___ at school now.', ['is', 'are', 'was', 'am'], 1, 'We à¦à¦° à¦¸à¦¾à¦¥à§‡ areà¥¤'], ['She ___ finished her work.', ['have', 'has', 'is', 'were'], 1, 'Present perfect: She has + V3à¥¤']] },\n{ id: 'adj', lv: 'beg', t: 'Adjective & Adverb', bn: 'à¦¬à¦¿à¦¶à§‡à¦·à¦£ à¦“ à¦•à§à¦°à¦¿à¦¯à¦¼à¦¾ à¦¬à¦¿à¦¶à§‡à¦·à¦£', body: ['**Adjective** Noun/Pronoun à¦à¦° à¦†à¦—à§‡ à¦¬à¦¾ be verb à¦à¦° à¦ªà¦°à§‡ à¦¬à¦¸à§‡: a red rose, The rose is redà¥¤', '**Adverb** Verb à¦•à§‡ à¦¬à¦¿à¦¶à§‡à¦·à¦¿à¦¤ à¦•à¦°à§‡ (à¦•à§€à¦­à¦¾à¦¬à§‡, à¦•à¦–à¦¨, à¦•à§‹à¦¥à¦¾à¦¯à¦¼): He runs fast. She came yesterday.', 'à¦…à¦¨à§‡à¦• Adjective à¦à¦° à¦¸à¦¾à¦¥à§‡ ly à¦¯à§‹à¦— à¦•à¦°à¦²à§‡ Adverb: quick â†’ quickly, careful â†’ carefullyà¥¤', 'à¦¬à§à¦¯à¦¤à¦¿à¦•à§à¦°à¦®: good â†’ well (He is good. He plays well.)', 'Adjective à¦à¦° à¦•à§à¦°à¦®: à¦¸à¦‚à¦–à§à¦¯à¦¾ â†’ à¦®à¦¤à¦¾à¦®à¦¤ â†’ à¦†à¦•à¦¾à¦° â†’ à¦¬à¦¯à¦¼à¦¸ â†’ à¦°à¦‚ â†’ à¦‰à§Žà¦¸ â†’ Noun: two beautiful small old red Chinese boxesà¥¤'], ex: [['She is a careful driver.', 'à¦¸à§‡ à¦à¦•à¦œà¦¨ à¦¸à¦¤à¦°à§à¦• à¦šà¦¾à¦²à¦•à¥¤ (Adjective)'], ['She drives carefully.', 'à¦¸à§‡ à¦¸à¦¤à¦°à§à¦•à¦­à¦¾à¦¬à§‡ à¦—à¦¾à¦¡à¦¼à¦¿ à¦šà¦¾à¦²à¦¾à¦¯à¦¼à¥¤ (Adverb)'], ['He speaks English well.', 'à¦¸à§‡ à¦­à¦¾à¦²à§‹ à¦‡à¦‚à¦°à§‡à¦œà¦¿ à¦¬à¦²à§‡à¥¤ (good à¦¨à¦¯à¦¼)'], ['It was a very hot day.', 'à¦–à§à¦¬ à¦—à¦°à¦® à¦¦à¦¿à¦¨ à¦›à¦¿à¦²à¥¤ (very = Adverb, hot = Adjective)']], qs: [['He plays football ___.', ['good', 'well', 'goodly', 'best'], 1, 'Verb (plays) à¦•à§‡ à¦¬à¦¿à¦¶à§‡à¦·à¦¿à¦¤ à¦•à¦°à¦›à§‡, à¦¤à¦¾à¦‡ Adverb wellà¥¤'], ['She sings ___.', ['beautiful', 'beautifully', 'beauty', 'beautify'], 1, 'Verb à¦à¦° à¦¸à¦¾à¦¥à§‡ Adverbà¥¤'], ['It is a ___ story.', ['interest', 'interestingly', 'interesting', 'interested'], 2, 'Noun (story) à¦à¦° à¦†à¦—à§‡ Adjectiveà¥¤'], ['He is ___ tired.', ['very', 'much', 'many', 'more'], 0, 'Adjective à¦à¦° à¦†à¦—à§‡ veryà¥¤'], ['à¦•à§‹à¦¨à¦Ÿà¦¿ Adverb?', ['happy', 'happily', 'happiness', 'happier'], 1, 'ly à¦¯à§à¦•à§à¦¤ à¦¹à¦¯à¦¼à§‡ à¦•à¦¾à¦œà§‡à¦° à¦§à¦°à¦¨ à¦¬à§‹à¦à¦¾à¦¯à¦¼à¥¤']] },\n{ id: 'pres', lv: 'ele', t: 'Present Tenses', bn: 'à¦¬à¦°à§à¦¤à¦®à¦¾à¦¨ à¦•à¦¾à¦²', body: ['**Present Indefinite**: Sub + V1 (He/She/It/à¦à¦•à¦¬à¦šà¦¨ à¦¹à¦²à§‡ V1 + s/es)à¥¤ à¦…à¦­à§à¦¯à¦¾à¦¸, à¦šà¦¿à¦°à¦¸à¦¤à§à¦¯, à¦¨à¦¿à¦¯à¦¼à¦®à¦¿à¦¤ à¦•à¦¾à¦œà¥¤ â†’ He plays football every day.', '**Present Continuous**: am/is/are + V-ingà¥¤ à¦à¦–à¦¨ à¦šà¦²à¦›à§‡ à¦à¦®à¦¨ à¦•à¦¾à¦œ (now, at this moment)à¥¤ â†’ They are reading now.', '**Present Perfect**: have/has + V3à¥¤ à¦•à¦¾à¦œ à¦¶à§‡à¦· à¦¹à¦¯à¦¼à§‡à¦›à§‡ à¦•à¦¿à¦¨à§à¦¤à§ à¦«à¦² à¦à¦–à¦¨à§‹ à¦†à¦›à§‡ (already, just, yet, ever)à¥¤ â†’ I have finished my homework.', '**Present Perfect Continuous**: have/has been + V-ing + for/sinceà¥¤ à¦•à¦¿à¦›à§ à¦¸à¦®à¦¯à¦¼ à¦§à¦°à§‡ à¦šà¦²à¦›à§‡à¥¤ â†’ She has been studying for two hours.', 'à¦šà¦¿à¦°à¦¸à¦¤à§à¦¯ à¦¸à¦¬à¦¸à¦®à¦¯à¦¼ Present Indefinite: The earth moves round the sun.'], ex: [['She goes to school every day.', 'à¦¸à§‡ à¦ªà§à¦°à¦¤à¦¿à¦¦à¦¿à¦¨ à¦¸à§à¦•à§à¦²à§‡ à¦¯à¦¾à¦¯à¦¼à¥¤'], ['Look! The baby is sleeping.', 'à¦¦à§‡à¦–à§‹! à¦¬à¦¾à¦šà§à¦šà¦¾à¦Ÿà¦¾ à¦˜à§à¦®à¦¾à¦šà§à¦›à§‡à¥¤'], ['I have just eaten.', 'à¦†à¦®à¦¿ à¦à¦‡à¦®à¦¾à¦¤à§à¦° à¦–à§‡à¦¯à¦¼à§‡à¦›à¦¿à¥¤'], ['It has been raining since morning.', 'à¦¸à¦•à¦¾à¦² à¦¥à§‡à¦•à§‡ à¦¬à§ƒà¦·à§à¦Ÿà¦¿ à¦¹à¦šà§à¦›à§‡à¥¤']], qs: [['He ___ to school every day.', ['go', 'goes', 'going', 'gone'], 1, 'Present Indefinite, He à¦à¦° à¦¸à¦¾à¦¥à§‡ s/esà¥¤'], ['They ___ football now.', ['play', 'played', 'are playing', 'plays'], 2, 'now à¦¥à¦¾à¦•à¦²à§‡ Present Continuousà¥¤'], ['I ___ already finished the work.', ['has', 'have', 'am', 'had'], 1, 'I à¦à¦° à¦¸à¦¾à¦¥à§‡ have + V3à¥¤'], ['She has been waiting ___ 9 am.', ['for', 'since', 'from', 'at'], 1, 'à¦¨à¦¿à¦°à§à¦¦à¦¿à¦·à§à¦Ÿ à¦¸à¦®à¦¯à¦¼à§‡à¦° à¦¶à§à¦°à§ à¦¬à§‹à¦à¦¾à¦¤à§‡ sinceà¥¤'], ['The earth ___ round the sun.', ['move', 'moved', 'moves', 'is moved'], 2, 'à¦šà¦¿à¦°à¦¸à¦¤à§à¦¯, Present Indefiniteà¥¤']] },\n{ id: 'past', lv: 'ele', t: 'Past Tenses', bn: 'à¦…à¦¤à§€à¦¤ à¦•à¦¾à¦²', body: ['**Past Indefinite**: Sub + V2à¥¤ à¦…à¦¤à§€à¦¤à§‡ à¦¶à§‡à¦· à¦¹à¦“à¦¯à¦¼à¦¾ à¦•à¦¾à¦œ (yesterday, ago, last)à¥¤ â†’ I went to Dhaka yesterday.', '**Past Continuous**: was/were + V-ingà¥¤ à¦…à¦¤à§€à¦¤à§‡ à¦•à§‹à¦¨à§‹ à¦¸à¦®à¦¯à¦¼ à¦šà¦²à¦›à¦¿à¦²à¥¤ â†’ It was raining at 5 pm.', '**Past Perfect**: had + V3à¥¤ à¦…à¦¤à§€à¦¤à§‡à¦° à¦¦à§à¦‡à¦Ÿà¦¾ à¦•à¦¾à¦œà§‡à¦° à¦®à¦§à§à¦¯à§‡ à¦¯à§‡à¦Ÿà¦¾ à¦†à¦—à§‡ à¦¹à¦¯à¦¼à§‡à¦›à¦¿à¦²à¥¤ â†’ The train had left before we reached.', '**Past Perfect Continuous**: had been + V-ingà¥¤ à¦…à¦¤à§€à¦¤à§‡ à¦•à¦¿à¦›à§ à¦¸à¦®à¦¯à¦¼ à¦§à¦°à§‡ à¦šà¦²à¦›à¦¿à¦²à¥¤ â†’ He had been working for hours.', 'à¦¨à¦¿à¦¯à¦¼à¦®: before à¦à¦° à¦†à¦—à§‡ Past Perfect, à¦ªà¦°à§‡ Past Indefinite; after à¦à¦° à¦†à¦—à§‡ Past Indefinite, à¦ªà¦°à§‡ Past Perfectà¥¤'], ex: [['She visited her grandmother last week.', 'à¦¸à§‡ à¦—à¦¤ à¦¸à¦ªà§à¦¤à¦¾à¦¹à§‡ à¦¦à¦¾à¦¦à¦¿à¦° à¦¬à¦¾à¦¡à¦¼à¦¿ à¦—à¦¿à¦¯à¦¼à§‡à¦›à¦¿à¦²à¥¤'], ['We were playing when it started to rain.', 'à¦†à¦®à¦°à¦¾ à¦–à§‡à¦²à¦›à¦¿à¦²à¦¾à¦® à¦¯à¦–à¦¨ à¦¬à§ƒà¦·à§à¦Ÿà¦¿ à¦¶à§à¦°à§ à¦¹à¦²à§‹à¥¤'], ['The patient had died before the doctor came.', 'à¦¡à¦¾à¦•à§à¦¤à¦¾à¦° à¦†à¦¸à¦¾à¦° à¦†à¦—à§‡à¦‡ à¦°à§‹à¦—à§€ à¦®à¦¾à¦°à¦¾ à¦—à¦¿à¦¯à¦¼à§‡à¦›à¦¿à¦²à¥¤'], ['He left after he had finished his work.', 'à¦•à¦¾à¦œ à¦¶à§‡à¦· à¦•à¦°à¦¾à¦° à¦ªà¦° à¦¸à§‡ à¦šà¦²à§‡ à¦—à§‡à¦²à¥¤']], qs: [['I ___ him yesterday.', ['see', 'saw', 'seen', 'have seen'], 1, 'yesterday, à¦¤à¦¾à¦‡ Past Indefiniteà¥¤'], ['The train ___ before we reached.', ['left', 'had left', 'has left', 'leaves'], 1, 'before à¦à¦° à¦†à¦—à§‡ Past Perfectà¥¤'], ['They ___ TV when I came.', ['watch', 'were watching', 'have watched', 'watches'], 1, 'à¦…à¦¤à§€à¦¤à§‡ à¦šà¦²à¦›à¦¿à¦²: Past Continuousà¥¤'], ['He came after I ___.', ['left', 'had left', 'leave', 'have left'], 1, 'after à¦à¦° à¦ªà¦°à§‡ Past Perfectà¥¤'], ['She ___ a letter two days ago.', ['writes', 'has written', 'wrote', 'had wrote'], 2, 'ago à¦¥à¦¾à¦•à¦²à§‡ Past Indefiniteà¥¤']] },\n{ id: 'fut', lv: 'ele', t: 'Future Tenses', bn: 'à¦­à¦¬à¦¿à¦·à§à¦¯à§Ž à¦•à¦¾à¦²', body: ['**Future Indefinite**: shall/will + V1à¥¤ à¦­à¦¬à¦¿à¦·à§à¦¯à¦¤à§‡ à¦¹à¦¬à§‡à¥¤ â†’ I will help you.', '**Be going to** + V1: à¦ªà¦°à¦¿à¦•à¦²à§à¦ªà¦¨à¦¾ à¦¬à¦¾ à¦¨à¦¿à¦¶à§à¦šà¦¿à¦¤ à¦²à¦•à§à¦·à¦£à¥¤ â†’ Look at the clouds! It is going to rain.', '**Future Continuous**: will be + V-ingà¥¤ à¦­à¦¬à¦¿à¦·à§à¦¯à¦¤à§‡ à¦•à§‹à¦¨à§‹ à¦¸à¦®à¦¯à¦¼ à¦šà¦²à¦¤à§‡ à¦¥à¦¾à¦•à¦¬à§‡à¥¤ â†’ At 8 pm I will be studying.', '**Future Perfect**: will have + V3à¥¤ à¦­à¦¬à¦¿à¦·à§à¦¯à¦¤à§‡à¦° à¦•à§‹à¦¨à§‹ à¦¸à¦®à¦¯à¦¼à§‡à¦° à¦†à¦—à§‡ à¦¶à§‡à¦· à¦¹à¦¬à§‡à¥¤ â†’ By next year I will have finished the course.', 'à¦†à¦§à§à¦¨à¦¿à¦• à¦‡à¦‚à¦°à§‡à¦œà¦¿à¦¤à§‡ à¦¸à¦¬ à¦•à¦°à§à¦¤à¦¾à¦° à¦¸à¦¾à¦¥à§‡ will à¦¬à§‡à¦¶à¦¿ à¦šà¦²à§‡à¥¤'], ex: [['We will go to the zoo tomorrow.', 'à¦†à¦®à¦°à¦¾ à¦•à¦¾à¦² à¦šà¦¿à¦¡à¦¼à¦¿à¦¯à¦¼à¦¾à¦–à¦¾à¦¨à¦¾à¦¯à¦¼ à¦¯à¦¾à¦¬à¥¤'], ['I am going to buy a new phone.', 'à¦†à¦®à¦¿ à¦à¦•à¦Ÿà¦¾ à¦¨à¦¤à§à¦¨ à¦«à§‹à¦¨ à¦•à¦¿à¦¨à¦¤à§‡ à¦¯à¦¾à¦šà§à¦›à¦¿à¥¤'], ['This time tomorrow I will be flying to Cox\\'s Bazar.', 'à¦•à¦¾à¦² à¦à¦‡ à¦¸à¦®à¦¯à¦¼ à¦†à¦®à¦¿ à¦•à¦•à§à¦¸à¦¬à¦¾à¦œà¦¾à¦° à¦‰à¦¡à¦¼à§‡ à¦¯à¦¾à¦¬à¥¤'], ['By 2030, he will have become a doctor.', 'à§¨à§¦à§©à§¦ à¦¸à¦¾à¦²à§‡à¦° à¦®à¦§à§à¦¯à§‡ à¦¸à§‡ à¦¡à¦¾à¦•à§à¦¤à¦¾à¦° à¦¹à¦¯à¦¼à§‡ à¦¯à¦¾à¦¬à§‡à¥¤']], qs: [['I ___ you tomorrow.', ['meet', 'met', 'will meet', 'meeting'], 2, 'tomorrow, Future Indefiniteà¥¤'], ['Look at the sky! It ___ rain.', ['is going to', 'goes to', 'will be', 'went to'], 0, 'à¦¸à§à¦ªà¦·à§à¦Ÿ à¦²à¦•à§à¦·à¦£, be going toà¥¤'], ['By next month, we ___ the project.', ['finish', 'will finish', 'will have finished', 'finished'], 2, 'By + à¦­à¦¬à¦¿à¦·à§à¦¯à§Ž à¦¸à¦®à¦¯à¦¼ â†’ Future Perfectà¥¤'], ['At 10 tomorrow, she ___.', ['will sleep', 'will be sleeping', 'slept', 'sleeps'], 1, 'à¦¨à¦¿à¦°à§à¦¦à¦¿à¦·à§à¦Ÿ à¦­à¦¬à¦¿à¦·à§à¦¯à§Ž à¦¸à¦®à¦¯à¦¼à§‡ à¦šà¦²à¦®à¦¾à¦¨à¥¤'], ['If it rains, we ___ stay home.', ['will', 'would', 'did', 'had'], 0, 'Conditional type 1: will + V1à¥¤']] },\n{ id: 'sva', lv: 'ele', t: 'Subject-Verb Agreement', bn: 'à¦•à¦°à§à¦¤à¦¾ à¦“ à¦•à§à¦°à¦¿à¦¯à¦¼à¦¾à¦° à¦®à¦¿à¦²', body: ['à¦à¦•à¦¬à¦šà¦¨ à¦•à¦°à§à¦¤à¦¾ â†’ à¦à¦•à¦¬à¦šà¦¨ verb (is, has, V1+s), à¦¬à¦¹à§à¦¬à¦šà¦¨ à¦•à¦°à§à¦¤à¦¾ â†’ à¦¬à¦¹à§à¦¬à¦šà¦¨ verb (are, have, V1)à¥¤', '**Each, every, either, neither, everyone, somebody** + singular verbà¥¤', '**Not only A but also B / Either A or B / Neither A nor B**: verb à¦•à¦¾à¦›à§‡à¦° à¦•à¦°à§à¦¤à¦¾ (B) à¦à¦° à¦®à¦¤à§‹ à¦¹à¦¬à§‡à¥¤', '**A number of** + plural verb; **The number of** + singular verbà¥¤', 'à¦à¦•à¦¸à¦¾à¦¥à§‡ à¦à¦•à¦Ÿà¦¾ à¦§à¦¾à¦°à¦£à¦¾ à¦¹à¦²à§‡ singular: Bread and butter is my breakfast.', '**With, along with, as well as** à¦¦à¦¿à¦¯à¦¼à§‡ à¦¯à§à¦•à§à¦¤ à¦¹à¦²à§‡ verb à¦ªà§à¦°à¦¥à¦® à¦•à¦°à§à¦¤à¦¾à¦° à¦®à¦¤à§‹: The teacher, along with his students, is coming.'], ex: [['Each of the boys has a pen.', 'à¦ªà§à¦°à¦¤à§à¦¯à§‡à¦• à¦›à§‡à¦²à§‡à¦° à¦à¦•à¦Ÿà¦¾ à¦•à¦²à¦® à¦†à¦›à§‡à¥¤'], ['Either you or he is wrong.', 'à¦¹à¦¯à¦¼ à¦¤à§à¦®à¦¿ à¦¨à¦¯à¦¼à¦¤à§‹ à¦¸à§‡ à¦­à§à¦²à¥¤'], ['A number of students are absent.', 'à¦…à¦¨à§‡à¦• à¦›à¦¾à¦¤à§à¦° à¦…à¦¨à§à¦ªà¦¸à§à¦¥à¦¿à¦¤à¥¤'], ['The number of students is fifty.', 'à¦›à¦¾à¦¤à§à¦°à§‡à¦° à¦¸à¦‚à¦–à§à¦¯à¦¾ à¦ªà¦žà§à¦šà¦¾à¦¶à¥¤']], qs: [['Each of the students ___ present.', ['are', 'is', 'were', 'have'], 1, 'Each + singularà¥¤'], ['A number of boys ___ absent today.', ['is', 'are', 'was', 'has'], 1, 'A number of = à¦…à¦¨à§‡à¦•, pluralà¥¤'], ['Neither he nor his friends ___ come.', ['has', 'have', 'is', 'was'], 1, 'à¦•à¦¾à¦›à§‡à¦° à¦•à¦°à§à¦¤à¦¾ friends (plural)à¥¤'], ['The captain, with his players, ___ arrived.', ['have', 'has', 'are', 'were'], 1, 'with à¦à¦° à¦†à¦—à§‡à¦° à¦•à¦°à§à¦¤à¦¾ captainà¥¤'], ['Everyone ___ happy today.', ['are', 'were', 'is', 'have'], 2, 'Everyone singularà¥¤']] },\n{ id: 'prep', lv: 'ele', t: 'Prepositions', bn: 'à¦ªà§à¦°à¦¿à¦ªà¦œà¦¿à¦¶à¦¨', body: ['**at**: à¦¨à¦¿à¦°à§à¦¦à¦¿à¦·à§à¦Ÿ à¦¸à¦®à¦¯à¦¼/à¦›à§‹à¦Ÿ à¦œà¦¾à¦¯à¦¼à¦—à¦¾ â†’ at 5 pm, at night, at the station', '**on**: à¦¦à¦¿à¦¨/à¦¤à¦¾à¦°à¦¿à¦–, à¦•à§‹à¦¨à§‹ à¦•à¦¿à¦›à§à¦° à¦‰à¦ªà¦°à§‡ à¦²à§‡à¦—à§‡ â†’ on Friday, on 21 February, on the table', '**in**: à¦®à¦¾à¦¸/à¦¬à¦›à¦°/à¦‹à¦¤à§/à¦¬à¦¡à¦¼ à¦œà¦¾à¦¯à¦¼à¦—à¦¾/à¦­à§‡à¦¤à¦°à§‡ â†’ in May, in 2025, in winter, in Dhaka, in the box', '**since** (à¦¥à§‡à¦•à§‡, à¦¨à¦¿à¦°à§à¦¦à¦¿à¦·à§à¦Ÿ à¦¸à¦®à¦¯à¦¼à§‡à¦° à¦¶à§à¦°à§) vs **for** (à¦§à¦°à§‡, à¦¸à¦®à¦¯à¦¼à§‡à¦° à¦ªà¦°à¦¿à¦®à¦¾à¦£) â†’ since Monday, for three days', '**between** à¦¦à§à¦‡à¦œà¦¨à§‡à¦° à¦®à¦§à§à¦¯à§‡, **among** à¦¦à§à¦‡à¦¯à¦¼à§‡à¦° à¦¬à§‡à¦¶à¦¿', 'Appropriate preposition (à¦®à§à¦–à¦¸à§à¦¥ à¦•à¦°à§‹): angry with (person), afraid of, fond of, good at, interested in, married to, depend on, consist of, differ from, prefer toà¥¤'], ex: [['I was born in 2008.', 'à¦†à¦®à¦¿ à§¨à§¦à§¦à§® à¦¸à¦¾à¦²à§‡ à¦œà¦¨à§à¦®à§‡à¦›à¦¿à¥¤'], ['The class starts at 9 am on Sunday.', 'à¦•à§à¦²à¦¾à¦¸ à¦°à¦¬à¦¿à¦¬à¦¾à¦° à¦¸à¦•à¦¾à¦² à§¯à¦Ÿà¦¾à¦¯à¦¼ à¦¶à§à¦°à§ à¦¹à¦¯à¦¼à¥¤'], ['He is good at mathematics.', 'à¦¸à§‡ à¦—à¦£à¦¿à¦¤à§‡ à¦­à¦¾à¦²à§‹à¥¤'], ['Divide the mango between the two brothers.', 'à¦†à¦®à¦Ÿà¦¾ à¦¦à§à¦‡ à¦­à¦¾à¦‡à¦¯à¦¼à§‡à¦° à¦®à¦§à§à¦¯à§‡ à¦­à¦¾à¦— à¦•à¦°à§‡ à¦¦à¦¾à¦“à¥¤']], qs: [['I was born ___ 2008.', ['on', 'at', 'in', 'since'], 2, 'à¦¬à¦›à¦°à§‡à¦° à¦†à¦—à§‡ inà¥¤'], ['He is fond ___ music.', ['of', 'in', 'with', 'at'], 0, 'fond ofà¥¤'], ['I have been waiting ___ two hours.', ['since', 'for', 'from', 'at'], 1, 'à¦¸à¦®à¦¯à¦¼à§‡à¦° à¦ªà¦°à¦¿à¦®à¦¾à¦£, à¦¤à¦¾à¦‡ forà¥¤'], ['The meeting is ___ Monday.', ['in', 'at', 'on', 'by'], 2, 'à¦¦à¦¿à¦¨à§‡à¦° à¦¨à¦¾à¦®à§‡à¦° à¦†à¦—à§‡ onà¥¤'], ['Divide the cake ___ the three girls.', ['between', 'among', 'with', 'in'], 1, 'à¦¦à§à¦‡à¦¯à¦¼à§‡à¦° à¦¬à§‡à¦¶à¦¿, à¦¤à¦¾à¦‡ amongà¥¤']] },\n{ id: 'ques', lv: 'ele', t: 'Questions & Negatives', bn: 'à¦ªà§à¦°à¦¶à§à¦¨ à¦“ à¦¨à¦¾-à¦¬à§‹à¦§à¦• à¦¬à¦¾à¦•à§à¦¯', body: ['**Yes/No à¦ªà§à¦°à¦¶à§à¦¨**: auxiliary (am/is/are/was/were/have/has/can/will) à¦•à¦°à§à¦¤à¦¾à¦° à¦†à¦—à§‡ à¦†à¦¨à§‹ â†’ He is ill. â†’ Is he ill?', 'Auxiliary à¦¨à¦¾ à¦¥à¦¾à¦•à¦²à§‡ do/does/did à¦¬à§à¦¯à¦¬à¦¹à¦¾à¦° à¦•à¦°à§‹, verb à¦†à¦¬à¦¾à¦° V1 à¦¹à¦¯à¦¼ â†’ She likes tea. â†’ Does she like tea?', '**WH à¦ªà§à¦°à¦¶à§à¦¨**: WH-word + auxiliary + à¦•à¦°à§à¦¤à¦¾ + verb â†’ Where do you live? What is your name?', '**Negative**: auxiliary à¦à¦° à¦ªà¦°à§‡ not â†’ He is not ill. She does not like tea. They did not come.', 'Short form: is not = isn\\'t, do not = don\\'t, will not = won\\'t, cannot = can\\'tà¥¤'], ex: [['Do you speak English?', 'à¦¤à§à¦®à¦¿ à¦•à¦¿ à¦‡à¦‚à¦°à§‡à¦œà¦¿ à¦¬à¦²à§‹?'], ['Where did you go yesterday?', 'à¦¤à§à¦®à¦¿ à¦—à¦¤à¦•à¦¾à¦² à¦•à§‹à¦¥à¦¾à¦¯à¦¼ à¦—à¦¿à¦¯à¦¼à§‡à¦›à¦¿à¦²à§‡?'], ['She doesn\\'t eat fish.', 'à¦¸à§‡ à¦®à¦¾à¦› à¦–à¦¾à¦¯à¦¼ à¦¨à¦¾à¥¤'], ['Why are you late?', 'à¦¤à§à¦®à¦¿ à¦¦à§‡à¦°à¦¿ à¦•à¦°à¦²à§‡ à¦•à§‡à¦¨?']], qs: [['___ she like coffee?', ['Do', 'Does', 'Is', 'Did she'], 1, 'She + present, à¦¤à¦¾à¦‡ Doesà¥¤'], ['Negative: \"He went home.\"', ['He not went home.', 'He did not went home.', 'He did not go home.', 'He does not go home.'], 2, 'did not à¦à¦° à¦ªà¦°à§‡ V1à¥¤'], ['___ do you live?', ['What', 'Where', 'Who', 'Whom'], 1, 'à¦œà¦¾à¦¯à¦¼à¦—à¦¾ à¦œà¦¾à¦¨à¦¤à§‡ Whereà¥¤'], ['Question: \"They can swim.\"', ['Do they can swim?', 'Can they swim?', 'They can swim?', 'Are they can swim?'], 1, 'can à¦•à§‡ à¦•à¦°à§à¦¤à¦¾à¦° à¦†à¦—à§‡ à¦†à¦¨à§‹à¥¤'], ['\"won\\'t\" à¦à¦° à¦ªà§‚à¦°à§à¦£à¦°à§‚à¦ª à¦•à§€?', ['would not', 'will not', 'want not', 'was not'], 1, 'won\\'t = will notà¥¤']] },\n{ id: 'modal', lv: 'int', t: 'Modal Verbs', bn: 'à¦®à§‹à¦¡à¦¾à¦² à¦•à§à¦°à¦¿à¦¯à¦¼à¦¾', body: ['Modal à¦à¦° à¦ªà¦°à§‡ à¦¸à¦¬à¦¸à¦®à¦¯à¦¼ **V1** à¦¬à¦¸à§‡ à¦à¦¬à¦‚ à¦•à¦°à§à¦¤à¦¾ à¦…à¦¨à§à¦¯à¦¾à¦¯à¦¼à§€ s à¦¯à§‹à¦— à¦¹à¦¯à¦¼ à¦¨à¦¾: He can swim (cans à¦¨à¦¯à¦¼)à¥¤', '**can/could**: à¦¸à¦¾à¦®à¦°à§à¦¥à§à¦¯, à¦…à¦¨à§à¦®à¦¤à¦¿ â†’ I can speak English.', '**may/might**: à¦¸à¦®à§à¦­à¦¾à¦¬à¦¨à¦¾, à¦…à¦¨à§à¦®à¦¤à¦¿ â†’ It may rain today.', '**must**: à¦¬à¦¾à¦§à§à¦¯à¦¬à¦¾à¦§à¦•à¦¤à¦¾, à¦¦à§ƒà¦¢à¦¼ à¦…à¦¨à§à¦®à¦¾à¦¨ â†’ You must obey the rules.', '**should/ought to**: à¦‰à¦šà¦¿à¦¤ â†’ You should respect your parents.', '**have to/has to**: à¦¬à¦¾à¦‡à¦°à§‡à¦° à¦¬à¦¾à¦§à§à¦¯à¦¬à¦¾à¦§à¦•à¦¤à¦¾ â†’ I have to go to office.', '**need not / needn\\'t**: à¦¦à¦°à¦•à¦¾à¦° à¦¨à§‡à¦‡ â†’ You need not come.', '**used to**: à¦…à¦¤à§€à¦¤à§‡à¦° à¦…à¦­à§à¦¯à¦¾à¦¸ â†’ I used to play cricket.'], ex: [['You should drink more water.', 'à¦¤à§‹à¦®à¦¾à¦° à¦¬à§‡à¦¶à¦¿ à¦ªà¦¾à¦¨à¦¿ à¦–à¦¾à¦“à¦¯à¦¼à¦¾ à¦‰à¦šà¦¿à¦¤à¥¤'], ['May I come in, sir?', 'à¦¸à§à¦¯à¦¾à¦°, à¦†à¦®à¦¿ à¦•à¦¿ à¦­à§‡à¦¤à¦°à§‡ à¦†à¦¸à¦¤à§‡ à¦ªà¦¾à¦°à¦¿?'], ['We must love our country.', 'à¦†à¦®à¦¾à¦¦à§‡à¦° à¦…à¦¬à¦¶à§à¦¯à¦‡ à¦¦à§‡à¦¶à¦•à§‡ à¦­à¦¾à¦²à§‹à¦¬à¦¾à¦¸à¦¤à§‡ à¦¹à¦¬à§‡à¥¤'], ['He used to live in Khulna.', 'à¦¸à§‡ à¦†à¦—à§‡ à¦–à§à¦²à¦¨à¦¾à¦¯à¦¼ à¦¥à¦¾à¦•à¦¤à¥¤']], qs: [['He can ___ English well.', ['speaks', 'speak', 'speaking', 'spoke'], 1, 'Modal à¦à¦° à¦ªà¦°à§‡ V1à¥¤'], ['___ I use your pen?', ['Must', 'May', 'Should', 'Need'], 1, 'à¦…à¦¨à§à¦®à¦¤à¦¿ à¦šà¦¾à¦‡à¦¤à§‡ Mayà¥¤'], ['You ___ respect your elders.', ['should', 'may', 'can', 'need'], 0, 'à¦‰à¦šà¦¿à¦¤ à¦¬à§‹à¦à¦¾à¦¤à§‡ shouldà¥¤'], ['I ___ play football in my childhood.', ['use to', 'used to', 'am used to', 'using to'], 1, 'à¦…à¦¤à§€à¦¤à§‡à¦° à¦…à¦­à§à¦¯à¦¾à¦¸ used toà¥¤'], ['You ___ not hurry. We have time.', ['must', 'need', 'should', 'can'], 1, 'à¦¦à¦°à¦•à¦¾à¦° à¦¨à§‡à¦‡: need notà¥¤']] },\n{ id: 'voice', lv: 'int', t: 'Voice (Active & Passive)', bn: 'à¦¬à¦¾à¦šà§à¦¯ à¦ªà¦°à¦¿à¦¬à¦°à§à¦¤à¦¨', body: ['Active: à¦•à¦°à§à¦¤à¦¾ à¦•à¦¾à¦œ à¦•à¦°à§‡à¥¤ Passive: à¦•à¦¾à¦œà¦Ÿà¦¾à¦° à¦‰à¦ªà¦° à¦œà§‹à¦°, à¦•à¦°à§à¦® (object) à¦¬à¦¾à¦•à§à¦¯à§‡à¦° à¦¶à§à¦°à§à¦¤à§‡ à¦†à¦¸à§‡à¥¤', 'à¦¨à¦¿à¦¯à¦¼à¦®: Object â†’ Subject, + be (tense à¦…à¦¨à§à¦¯à¦¾à¦¯à¦¼à§€) + V3 + by + à¦†à¦—à§‡à¦° à¦•à¦°à§à¦¤à¦¾ (object form)à¥¤', 'Present Indefinite: am/is/are + V3; Past: was/were + V3', 'Continuous: am/is/are/was/were + being + V3', 'Perfect: have/has/had + been + V3; Future/Modal: modal + be + V3', 'Imperative: Let + object + be + V3 â†’ Open the door. â†’ Let the door be opened.', 'à¦ªà§à¦°à¦¶à§à¦¨: Who wrote it? â†’ By whom was it written?'], ex: [['Rahim writes a letter. â†’ A letter is written by Rahim.', 'à¦°à¦¹à¦¿à¦® à¦šà¦¿à¦
à¦¿ à¦²à§‡à¦–à§‡ â†’ à¦šà¦¿à¦
à¦¿à¦Ÿà¦¿ à¦°à¦¹à¦¿à¦® à¦¦à§à¦¬à¦¾à¦°à¦¾ à¦²à¦¿à¦–à¦¿à¦¤ à¦¹à¦¯à¦¼à¥¤'], ['They are building a house. â†’ A house is being built by them.', 'à¦¤à¦¾à¦°à¦¾ à¦à¦•à¦Ÿà¦¾ à¦¬à¦¾à¦¡à¦¼à¦¿ à¦¬à¦¾à¦¨à¦¾à¦šà§à¦›à§‡à¥¤'], ['She has done the work. â†’ The work has been done by her.', 'à¦¸à§‡ à¦•à¦¾à¦œà¦Ÿà¦¾ à¦•à¦°à§‡à¦›à§‡à¥¤'], ['You can do it. â†’ It can be done by you.', 'à¦¤à§à¦®à¦¿ à¦à¦Ÿà¦¾ à¦•à¦°à¦¤à§‡ à¦ªà¦¾à¦°à§‹à¥¤']], qs: [['Passive: \"He eats rice.\"', ['Rice is eaten by him.', 'Rice was eaten by him.', 'Rice is ate by him.', 'Rice eaten by him.'], 0, 'Present Indefinite: is + V3à¥¤'], ['Passive: \"They are building a house.\"', ['A house is built by them.', 'A house is being built by them.', 'A house was being built.', 'A house has built by them.'], 1, 'Continuous à¦ being + V3à¥¤'], ['Passive: \"Open the window.\"', ['The window is opened.', 'Let the window be opened.', 'Let open the window.', 'The window be opened.'], 1, 'Imperative: Let + object + be + V3à¥¤'], ['Passive: \"Who did this?\"', ['Who was this done?', 'By whom was this done?', 'By who this was done?', 'Whom did this?'], 1, 'Who â†’ By whomà¥¤'], ['Passive: \"She will sing a song.\"', ['A song will sung by her.', 'A song will be sung by her.', 'A song is sung by her.', 'A song would be sung.'], 1, 'will + be + V3à¥¤']] },\n{ id: 'narr', lv: 'int', t: 'Narration (Direct & Indirect)', bn: 'à¦‰à¦•à§à¦¤à¦¿ à¦ªà¦°à¦¿à¦¬à¦°à§à¦¤à¦¨', body: ['Reporting verb past à¦¹à¦²à§‡ à¦‰à¦•à§à¦¤à¦¿à¦° tense à¦à¦• à¦§à¦¾à¦ª à¦ªà§‡à¦›à¦¾à¦¯à¦¼: am/is â†’ was, are â†’ were, V1 â†’ V2, V2 â†’ had + V3, will â†’ would, can â†’ could, has/have â†’ hadà¥¤', 'Pronoun à¦¬à¦•à§à¦¤à¦¾-à¦¶à§à¦°à§‹à¦¤à¦¾ à¦…à¦¨à§à¦¯à¦¾à¦¯à¦¼à§€ à¦¬à¦¦à¦²à¦¾à¦¯à¦¼: I â†’ he/she, my â†’ his/herà¥¤', 'à¦¸à¦®à¦¯à¦¼/à¦¸à§à¦¥à¦¾à¦¨: now â†’ then, today â†’ that day, here â†’ there, this â†’ that, tomorrow â†’ the next day, yesterday â†’ the previous dayà¥¤', '**Assertive**: said â†’ said (that); said to â†’ told (that)à¥¤', '**Interrogative**: said to â†’ asked; WH à¦ªà§à¦°à¦¶à§à¦¨à§‡ WH-word à¦¥à¦¾à¦•à§‡, yes/no à¦ªà§à¦°à¦¶à§à¦¨à§‡ if/whether; à¦¬à¦¾à¦•à§à¦¯ assertive form à¦ à¦¯à¦¾à¦¯à¦¼à¥¤', '**Imperative**: told/ordered/requested/advised + to + V1; à¦¨à¦¿à¦·à§‡à¦§ à¦¹à¦²à§‡ not toà¥¤', 'à¦šà¦¿à¦°à¦¸à¦¤à§à¦¯ à¦¹à¦²à§‡ tense à¦¬à¦¦à¦²à¦¾à¦¯à¦¼ à¦¨à¦¾à¥¤'], ex: [['He said, \"I am ill.\" â†’ He said that he was ill.', 'à¦¸à§‡ à¦¬à¦²à¦² à¦¯à§‡ à¦¸à§‡ à¦…à¦¸à§à¦¸à§à¦¥à¥¤'], ['She said to me, \"Where do you live?\" â†’ She asked me where I lived.', 'à¦¸à§‡ à¦†à¦®à¦¾à¦•à§‡ à¦œà¦¿à¦œà§à¦žà§‡à¦¸ à¦•à¦°à¦² à¦†à¦®à¦¿ à¦•à§‹à¦¥à¦¾à¦¯à¦¼ à¦¥à¦¾à¦•à¦¿à¥¤'], ['The teacher said, \"Don\\'t make a noise.\" â†’ The teacher told us not to make a noise.', 'à¦¶à¦¿à¦•à§à¦·à¦• à¦†à¦®à¦¾à¦¦à§‡à¦° à¦¹à¦‡à¦šà¦‡ à¦•à¦°à¦¤à§‡ à¦¨à¦¿à¦·à§‡à¦§ à¦•à¦°à¦²à§‡à¦¨à¥¤'], ['He said, \"The sun rises in the east.\" â†’ He said that the sun rises in the east.', 'à¦šà¦¿à¦°à¦¸à¦¤à§à¦¯, tense à¦¬à¦¦à¦²à¦¾à¦¯à¦¼à¦¨à¦¿à¥¤']], qs: [['He said, \"I am happy.\" â†’ He said that he ___ happy.', ['is', 'was', 'were', 'has been'], 1, 'is â†’ wasà¥¤'], ['She said to me, \"Open the door.\" â†’ She ___ me to open the door.', ['said', 'told', 'asked if', 'says'], 1, 'Imperative: told + to + V1à¥¤'], ['He said to me, \"Are you ill?\" â†’ He asked me ___ I was ill.', ['that', 'if', 'what', 'which'], 1, 'Yes/No à¦ªà§à¦°à¦¶à§à¦¨à§‡ if/whetherà¥¤'], ['\"I will go tomorrow,\" she said. â†’ She said that she would go ___.', ['tomorrow', 'the next day', 'yesterday', 'today'], 1, 'tomorrow â†’ the next dayà¥¤'], ['He said, \"Don\\'t run.\" â†’ He told me ___ run.', ['to', 'not to', \"don't\", 'no'], 1, 'à¦¨à¦¿à¦·à§‡à¦§à§‡ not toà¥¤']] },\n{ id: 'deg', lv: 'int', t: 'Degree of Comparison', bn: 'à¦¬à¦¿à¦¶à§‡à¦·à¦£à§‡à¦° à¦¤à§à¦²à¦¨à¦¾', body: ['**Positive**: as + adj + as / not so + adj + as â†’ Rahim is as tall as Karim.', '**Comparative**: adj-er/more adj + than â†’ Rahim is taller than Karim.', '**Superlative**: the + adj-est/most adj â†’ Rahim is the tallest boy in the class.', 'Superlative â†’ Comparative: \"taller than any other boy\"; â†’ Positive: \"No other boy is as tall as Rahim.\"', '\"One of the\" à¦¥à¦¾à¦•à¦²à§‡: Comparative à¦ \"than most other\", Positive à¦ \"Very few â€¦ as â€¦ as\"à¥¤', 'à¦…à¦¨à¦¿à¦¯à¦¼à¦®à¦¿à¦¤: good-better-best, bad-worse-worst, many/much-more-most, little-less-least, far-farther/further-farthestà¥¤'], ex: [['Dhaka is the biggest city in Bangladesh.', 'à¦¢à¦¾à¦•à¦¾ à¦¬à¦¾à¦‚à¦²à¦¾à¦¦à§‡à¦¶à§‡à¦° à¦¸à¦¬à¦šà§‡à¦¯à¦¼à§‡ à¦¬à¦¡à¦¼ à¦¶à¦¹à¦°à¥¤'], ['Dhaka is bigger than any other city in Bangladesh.', 'à¦¢à¦¾à¦•à¦¾ à¦¬à¦¾à¦‚à¦²à¦¾à¦¦à§‡à¦¶à§‡à¦° à¦…à¦¨à§à¦¯ à¦¯à§‡à¦•à§‹à¦¨à§‹ à¦¶à¦¹à¦°à§‡à¦° à¦šà§‡à¦¯à¦¼à§‡ à¦¬à¦¡à¦¼à¥¤'], ['No other city in Bangladesh is as big as Dhaka.', 'à¦¬à¦¾à¦‚à¦²à¦¾à¦¦à§‡à¦¶à§‡à¦° à¦†à¦° à¦•à§‹à¦¨à§‹ à¦¶à¦¹à¦° à¦¢à¦¾à¦•à¦¾à¦° à¦®à¦¤à§‹ à¦¬à¦¡à¦¼ à¦¨à¦¾à¥¤'], ['Shakib is one of the best players.', 'à¦¸à¦¾à¦•à¦¿à¦¬ à¦¸à§‡à¦°à¦¾ à¦–à§‡à¦²à§‹à¦¯à¦¼à¦¾à¦¡à¦¼à¦¦à§‡à¦° à¦à¦•à¦œà¦¨à¥¤']], qs: [['He is the ___ boy in the class.', ['good', 'better', 'best', 'more good'], 2, 'the + superlativeà¥¤'], ['Comparative of \"No other city is as big as Dhaka.\"', ['Dhaka is bigger than any other city.', 'Dhaka is the biggest city.', 'Dhaka is big.', 'Dhaka is biggest than other.'], 0, 'than any other + singular nounà¥¤'], ['This book is ___ than that one.', ['interesting', 'more interesting', 'most interesting', 'interestinger'], 1, 'à¦¬à¦¡à¦¼ à¦¶à¦¬à§à¦¦à§‡ moreà¥¤'], ['Iron is ___ useful than gold.', ['much', 'more', 'most', 'many'], 1, 'Comparative: more â€¦ thanà¥¤'], ['Superlative of \"bad\"?', ['baddest', 'worse', 'worst', 'most bad'], 2, 'bad-worse-worstà¥¤']] },\n{ id: 'cond', lv: 'int', t: 'Conditionals (If)', bn: 'à¦¶à¦°à§à¦¤à¦¬à¦¾à¦šà¦• à¦¬à¦¾à¦•à§à¦¯', body: ['**Zero**: If + present, present â†’ If you heat ice, it melts. (à¦šà¦¿à¦°à¦¸à¦¤à§à¦¯)', '**Type 1** (à¦¸à¦®à§à¦­à¦¬): If + present, will + V1 â†’ If you read, you will pass.', '**Type 2** (à¦•à¦²à§à¦ªà¦¨à¦¾/à¦¬à¦°à§à¦¤à¦®à¦¾à¦¨à§‡ à¦…à¦¸à¦®à§à¦­à¦¬): If + past (be à¦¹à¦²à§‡ were), would + V1 â†’ If I were a bird, I would fly.', '**Type 3** (à¦…à¦¤à§€à¦¤à§‡ à¦¯à¦¾ à¦¹à¦¯à¦¼à¦¨à¦¿): If + had + V3, would have + V3 â†’ If he had worked hard, he would have passed.', '**Unless** = if not, unless à¦à¦° à¦¸à¦¾à¦¥à§‡ not à¦¬à¦¸à§‡ à¦¨à¦¾ â†’ Unless you read, you will fail.', 'If à¦¬à¦¾à¦¦ à¦¦à¦¿à¦¯à¦¼à§‡ à¦‰à¦²à§à¦Ÿà¦¾à¦¨à§‹: Had he worked hard, he would have passed. Were I a bird, I would fly.'], ex: [['If it rains, we will stay at home.', 'à¦¬à§ƒà¦·à§à¦Ÿà¦¿ à¦¹à¦²à§‡ à¦†à¦®à¦°à¦¾ à¦¬à¦¾à¦¡à¦¼à¦¿à¦¤à§‡ à¦¥à¦¾à¦•à¦¬à¥¤'], ['If I were rich, I would help the poor.', 'à¦†à¦®à¦¿ à¦§à¦¨à§€ à¦¹à¦²à§‡ à¦—à¦°à¦¿à¦¬à¦¦à§‡à¦° à¦¸à¦¾à¦¹à¦¾à¦¯à§à¦¯ à¦•à¦°à¦¤à¦¾à¦®à¥¤'], ['If you had come, you would have seen him.', 'à¦¤à§à¦®à¦¿ à¦à¦²à§‡ à¦¤à¦¾à¦•à§‡ à¦¦à§‡à¦–à¦¤à§‡ à¦ªà§‡à¦¤à§‡à¥¤'], ['Unless you hurry, you will miss the bus.', 'à¦¤à¦¾à¦¡à¦¼à¦¾à¦¤à¦¾à¦¡à¦¼à¦¿ à¦¨à¦¾ à¦•à¦°à¦²à§‡ à¦¬à¦¾à¦¸ à¦®à¦¿à¦¸ à¦•à¦°à¦¬à§‡à¥¤']], qs: [['If I ___ rich, I would help the poor.', ['am', 'were', 'will be', 'had'], 1, 'Type 2: wereà¥¤'], ['If he had worked hard, he ___ passed.', ['would', 'will have', 'would have', 'had'], 2, 'Type 3: would have + V3à¥¤'], ['If you study, you ___ pass.', ['would', 'will', 'had', 'would have'], 1, 'Type 1: will + V1à¥¤'], ['Unless you work hard, you ___.', ['will not succeed', 'will succeed', 'would succeed', 'not succeed'], 0, 'Unless = If not, à¦¤à¦¾à¦‡ à¦…à¦°à§à¦¥ à¦…à¦¨à§à¦¯à¦¾à¦¯à¦¼à§€ will not succeed... à¦‰à¦²à§à¦²à§‡à¦–à§à¦¯: Unless à¦à¦° à¦®à§‚à¦² clause à¦ not à¦¦à¦¿à¦²à§‡ à¦…à¦°à§à¦¥ à¦®à¦¿à¦²à§‡à¥¤'], ['___ I a bird, I would fly.', ['Was', 'Were', 'Am', 'Had'], 1, 'If à¦›à¦¾à¦¡à¦¼à¦¾ à¦‰à¦²à§à¦Ÿà¦¾à¦¨à§‹: Were Iâ€¦']] },\n{ id: 'rfv', lv: 'int', t: 'Right Form of Verbs', bn: 'à¦•à§à¦°à¦¿à¦¯à¦¼à¦¾à¦° à¦¸à¦
à¦¿à¦• à¦°à§‚à¦ª', body: ['**It is time / It is high time** + past â†’ It is time we started.', '**Wish / as if / as though** + past (be à¦¹à¦²à§‡ were) â†’ I wish I were a bird. He talks as if he knew everything.', '**Would rather / had better**: had better + V1, would rather + V1 (à¦¨à¦¿à¦œà§‡à¦° à¦œà¦¨à§à¦¯), would rather + past (à¦…à¦¨à§à¦¯à§‡à¦° à¦œà¦¨à§à¦¯)à¥¤', '**Since** clause: main clause à¦ present perfect, since à¦à¦° à¦ªà¦°à§‡ past â†’ It has been years since we met.', '**Look forward to, be used to, object to, with a view to** + V-ing â†’ I look forward to meeting you.', '**Let, make, see, hear, help** + object + V1 â†’ Let him go. I saw him cross the road.', 'Preposition à¦à¦° à¦ªà¦°à§‡ verb à¦¥à¦¾à¦•à¦²à§‡ V-ing: He is fond of reading.'], ex: [['It is high time we changed our habits.', 'à¦†à¦®à¦¾à¦¦à§‡à¦° à¦…à¦­à§à¦¯à¦¾à¦¸ à¦¬à¦¦à¦²à¦¾à¦¨à§‹à¦° à¦à¦–à¦¨à¦‡ à¦¸à¦®à¦¯à¦¼à¥¤'], ['I wish I could fly.', 'à¦†à¦®à¦¿ à¦¯à¦¦à¦¿ à¦‰à¦¡à¦¼à¦¤à§‡ à¦ªà¦¾à¦°à¦¤à¦¾à¦®!'], ['You had better see a doctor.', 'à¦¤à§‹à¦®à¦¾à¦° à¦¡à¦¾à¦•à§à¦¤à¦¾à¦° à¦¦à§‡à¦–à¦¾à¦¨à§‹ à¦­à¦¾à¦²à§‹à¥¤'], ['I am looking forward to hearing from you.', 'à¦¤à§‹à¦®à¦¾à¦° à¦•à¦¾à¦› à¦¥à§‡à¦•à§‡ à¦¶à§‹à¦¨à¦¾à¦° à¦…à¦ªà§‡à¦•à§à¦·à¦¾à¦¯à¦¼ à¦†à¦›à¦¿à¥¤']], qs: [['It is high time we ___ (start) the work.', ['start', 'started', 'starting', 'will start'], 1, 'It is time + pastà¥¤'], ['I wish I ___ (be) a doctor.', ['am', 'were', 'was being', 'be'], 1, 'wish + wereà¥¤'], ['I look forward to ___ (see) you.', ['see', 'saw', 'seeing', 'seen'], 2, 'look forward to + V-ingà¥¤'], ['You had better ___ (go) now.', ['go', 'went', 'going', 'to go'], 0, 'had better + V1à¥¤'], ['Let him ___ (play).', ['plays', 'to play', 'play', 'playing'], 2, 'Let + object + V1à¥¤']] },\n{ id: 'nonfin', lv: 'int', t: 'Gerund, Infinitive & Participle', bn: 'à¦œà§‡à¦°à¦¾à¦¨à§à¦¡, à¦‡à¦¨à¦«à¦¿à¦¨à¦¿à¦Ÿà¦¿à¦­ à¦“ à¦ªà¦¾à¦°à§à¦Ÿà¦¿à¦¸à¦¿à¦ªà¦²', body: ['**Gerund** (V-ing, Noun à¦à¦° à¦•à¦¾à¦œ à¦•à¦°à§‡) â†’ Swimming is good exercise. He is fond of reading.', '**Infinitive** (to + V1) â†’ I want to learn English. To err is human.', 'à¦•à¦¿à¦›à§ verb à¦à¦° à¦ªà¦°à§‡ Gerund: enjoy, avoid, finish, mind, suggest, practise â†’ I enjoy reading.', 'à¦•à¦¿à¦›à§ verb à¦à¦° à¦ªà¦°à§‡ Infinitive: want, decide, hope, plan, agree, refuse â†’ She decided to stay.', '**Present Participle** (V-ing, Adjective à¦à¦° à¦•à¦¾à¦œ) â†’ a running train, a sleeping baby.', '**Past Participle** (V3, Adjective à¦à¦° à¦•à¦¾à¦œ) â†’ a broken glass, a written test.', 'Perfect participle: Having finished the work, he went home. (à¦•à¦¾à¦œ à¦¶à§‡à¦· à¦•à¦°à§‡ à¦¸à§‡ à¦¬à¦¾à¦¡à¦¼à¦¿ à¦—à§‡à¦²)'], ex: [['Walking every morning keeps you fit.', 'à¦ªà§à¦°à¦¤à¦¿à¦¦à¦¿à¦¨ à¦¸à¦•à¦¾à¦²à§‡ à¦¹à¦¾à¦à¦Ÿà¦¾ à¦¤à§‹à¦®à¦¾à¦•à§‡ à¦¸à§à¦¸à§à¦¥ à¦°à¦¾à¦–à§‡à¥¤ (Gerund)'], ['He came here to see me.', 'à¦¸à§‡ à¦†à¦®à¦¾à¦•à§‡ à¦¦à§‡à¦–à¦¤à§‡ à¦à¦–à¦¾à¦¨à§‡ à¦à¦¸à§‡à¦›à¦¿à¦²à¥¤ (Infinitive)'], ['Don\\'t get on a running bus.', 'à¦šà¦²à¦¨à§à¦¤ à¦¬à¦¾à¦¸à§‡ à¦‰à¦
à§‹ à¦¨à¦¾à¥¤ (Participle)'], ['Having done my homework, I went out.', 'à¦¬à¦¾à¦¡à¦¼à¦¿à¦° à¦•à¦¾à¦œ à¦¶à§‡à¦· à¦•à¦°à§‡ à¦†à¦®à¦¿ à¦¬à¦¾à¦‡à¦°à§‡ à¦—à§‡à¦²à¦¾à¦®à¥¤']], qs: [['I enjoy ___ stories.', ['read', 'to read', 'reading', 'reads'], 2, 'enjoy + Gerundà¥¤'], ['She decided ___ at home.', ['stay', 'to stay', 'staying', 'stayed'], 1, 'decide + Infinitiveà¥¤'], ['___ is a good habit.', ['Rise early', 'Rising early', 'Rose early', 'Risen early'], 1, 'à¦•à¦°à§à¦¤à¦¾ à¦¹à¦¿à¦¸à§‡à¦¬à§‡ Gerundà¥¤'], ['A ___ glass can hurt you.', ['break', 'breaking', 'broken', 'broke'], 2, 'Past participle adjective à¦¹à¦¿à¦¸à§‡à¦¬à§‡à¥¤'], ['___ the work, he went to bed.', ['Finish', 'Having finished', 'Finished', 'To finish'], 1, 'à¦†à¦—à§‡à¦° à¦•à¦¾à¦œ: Perfect participleà¥¤']] },\n{ id: 'conj', lv: 'int', t: 'Conjunctions & Linkers', bn: 'à¦¸à¦‚à¦¯à§‹à¦œà¦• à¦“ à¦²à¦¿à¦‚à¦•à¦¿à¦‚ à¦“à¦¯à¦¼à¦¾à¦°à§à¦¡', body: ['**and** (à¦¯à§‹à¦—), **but** (à¦¬à¦¿à¦ªà¦°à§€à¦¤), **or** (à¦¬à¦¿à¦•à¦²à§à¦ª), **so** (à¦«à¦²à¦¾à¦«à¦²), **because/as/since** (à¦•à¦¾à¦°à¦£)à¥¤', '**Although/Though** (à¦¯à¦¦à¦¿à¦“) à¦à¦° à¦¸à¦¾à¦¥à§‡ **but** à¦¬à¦¸à§‡ à¦¨à¦¾ â†’ Although he is poor, he is honest.', '**Not only â€¦ but also, Either â€¦ or, Neither â€¦ nor, Both â€¦ and** à¦œà§‹à¦¡à¦¼à¦¾à¦¯à¦¼ à¦¬à¦¸à§‡à¥¤', '**Lest** (à¦ªà¦¾à¦›à§‡) à¦à¦° à¦¸à¦¾à¦¥à§‡ should â†’ Walk carefully lest you should fall.', '**Linkers** (à¦°à¦šà¦¨à¦¾/à¦ªà§à¦¯à¦¾à¦°à¦¾à¦—à§à¦°à¦¾à¦«à§‡): Firstly, Moreover, Furthermore, However, Therefore, In addition, On the other hand, Finally, In conclusionà¥¤', '**No sooner â€¦ than, Hardly â€¦ when, Scarcely â€¦ when** â†’ No sooner had he come than it started to rain.'], ex: [['Although it was raining, they went out.', 'à¦¯à¦¦à¦¿à¦“ à¦¬à§ƒà¦·à§à¦Ÿà¦¿ à¦¹à¦šà§à¦›à¦¿à¦², à¦¤à¦¾à¦°à¦¾ à¦¬à¦¾à¦‡à¦°à§‡ à¦—à§‡à¦²à¥¤'], ['He is not only intelligent but also hardworking.', 'à¦¸à§‡ à¦¶à§à¦§à§ à¦¬à§à¦¦à§à¦§à¦¿à¦®à¦¾à¦¨à¦‡ à¦¨à¦¾, à¦ªà¦°à¦¿à¦¶à§à¦°à¦®à§€à¦“à¥¤'], ['Study hard lest you should fail.', 'à¦•à¦
à§‹à¦° à¦ªà¦¡à¦¼à§‹, à¦ªà¦¾à¦›à§‡ à¦«à§‡à¦² à¦•à¦°à§‹à¥¤'], ['No sooner had the bell rung than the students left.', 'à¦˜à¦£à§à¦Ÿà¦¾ à¦¬à¦¾à¦œà¦¾à¦° à¦¸à¦¾à¦¥à§‡ à¦¸à¦¾à¦¥à§‡ à¦›à¦¾à¦¤à§à¦°à¦°à¦¾ à¦šà¦²à§‡ à¦—à§‡à¦²à¥¤']], qs: [['Although he is rich, ___ he is not happy.', ['but', 'yet', 'so', '(nothing)'], 3, 'Although à¦à¦° à¦¸à¦¾à¦¥à§‡ but à¦¬à¦¸à§‡ à¦¨à¦¾; yet à¦¬à¦¸à¦¤à§‡ à¦ªà¦¾à¦°à§‡ à¦•à¦¿à¦¨à§à¦¤à§ à¦¸à¦¾à¦§à¦¾à¦°à¦£à¦¤ à¦•à¦¿à¦›à§à¦‡ à¦¬à¦¸à§‡ à¦¨à¦¾à¥¤'], ['Walk fast lest you ___ miss the train.', ['will', 'should', 'would', 'can'], 1, 'lest + shouldà¥¤'], ['No sooner had he arrived ___ it began to rain.', ['when', 'then', 'than', 'that'], 2, 'No sooner â€¦ thanà¥¤'], ['He was ill, ___ he did not go to school.', ['because', 'so', 'but', 'although'], 1, 'à¦«à¦²à¦¾à¦«à¦² à¦¬à§‹à¦à¦¾à¦¤à§‡ soà¥¤'], ['Neither Rahim ___ Karim was present.', ['or', 'nor', 'and', 'but'], 1, 'Neither â€¦ norà¥¤']] },\n{ id: 'tag', lv: 'int', t: 'Tag Questions', bn: 'à¦Ÿà§à¦¯à¦¾à¦— à¦ªà§à¦°à¦¶à§à¦¨', body: ['à¦¬à¦¾à¦•à§à¦¯à§‡à¦° à¦¶à§‡à¦·à§‡ à¦›à§‹à¦Ÿ à¦ªà§à¦°à¦¶à§à¦¨ à¦¯à§‹à¦— à¦•à¦°à§‡ à¦¸à¦®à§à¦®à¦¤à¦¿ à¦šà¦¾à¦“à¦¯à¦¼à¦¾: He is a doctor, **isn\\'t he?**', 'à¦¬à¦¾à¦•à§à¦¯ à¦¹à§à¦¯à¦¾à¦-à¦¬à§‹à¦§à¦• à¦¹à¦²à§‡ tag à¦¨à¦¾-à¦¬à§‹à¦§à¦•, à¦¨à¦¾-à¦¬à§‹à¦§à¦• à¦¹à¦²à§‡ tag à¦¹à§à¦¯à¦¾à¦-à¦¬à§‹à¦§à¦•à¥¤', 'Tag à¦ à¦à¦•à¦‡ auxiliary + pronoun à¦¬à¦¸à§‡; auxiliary à¦¨à¦¾ à¦¥à¦¾à¦•à¦²à§‡ do/does/didà¥¤', 'à¦¬à¦¿à¦¶à§‡à¦·: I am â†’ aren\\'t I? Let\\'s â†’ shall we? Imperative â†’ will you? Everyone/Nobody â†’ theyà¥¤', 'never, hardly, seldom, scarcely à¦¥à¦¾à¦•à¦²à§‡ à¦¬à¦¾à¦•à§à¦¯ à¦¨à¦¾-à¦¬à§‹à¦§à¦• à¦§à¦°à¦¾ à¦¹à¦¯à¦¼ â†’ He never lies, does he?'], ex: [['You like tea, don\\'t you?', 'à¦¤à§à¦®à¦¿ à¦šà¦¾ à¦ªà¦›à¦¨à§à¦¦ à¦•à¦°à§‹, à¦¤à¦¾à¦‡ à¦¨à¦¾?'], ['She can\\'t swim, can she?', 'à¦¸à§‡ à¦¸à¦¾à¦à¦¤à¦¾à¦° à¦•à¦¾à¦Ÿà¦¤à§‡ à¦ªà¦¾à¦°à§‡ à¦¨à¦¾, à¦¤à¦¾à¦‡ à¦¨à¦¾?'], ['Let\\'s go, shall we?', 'à¦šà¦²à§‹ à¦¯à¦¾à¦‡, à¦¯à¦¾à¦¬à§‡?'], ['I am right, aren\\'t I?', 'à¦†à¦®à¦¿ à¦
à¦¿à¦•, à¦¤à¦¾à¦‡ à¦¨à¦¾?']], qs: [['He is a teacher, ___?', [\"is he\", \"isn't he\", \"does he\", \"doesn't he\"], 1, 'à¦¹à§à¦¯à¦¾à¦-à¦¬à§‹à¦§à¦• à¦¬à¦¾à¦•à§à¦¯, à¦¨à¦¾-à¦¬à§‹à¦§à¦• tagà¥¤'], ['She went home, ___?', [\"didn't she\", \"did she\", \"wasn't she\", \"doesn't she\"], 0, 'Past, auxiliary à¦¨à§‡à¦‡ â†’ didn\\'tà¥¤'], [\"Let's play, ___?\", ['will you', 'shall we', \"don't we\", 'do we'], 1, \"Let's â†’ shall weà¥¤\"], ['He never tells a lie, ___?', ['does he', \"doesn't he\", 'is he', 'did he'], 0, 'never à¦¥à¦¾à¦•à¦²à§‡ à¦¬à¦¾à¦•à§à¦¯ à¦¨à¦¾-à¦¬à§‹à¦§à¦•à¥¤'], ['Open the door, ___?', ['do you', 'will you', 'shall we', \"don't you\"], 1, 'Imperative â†’ will youà¥¤']] },\n{ id: 'trans', lv: 'adv', t: 'Transformation of Sentences', bn: 'à¦¬à¦¾à¦•à§à¦¯ à¦°à§‚à¦ªà¦¾à¦¨à§à¦¤à¦° (Simple, Complex, Compound)', body: ['**Simple**: à¦à¦•à¦Ÿà¦¾ à¦®à¦¾à¦¤à§à¦° finite verb â†’ Being ill, he could not come.', '**Complex**: à¦à¦•à¦Ÿà¦¾ principal clause + à¦à¦• à¦¬à¦¾ à¦à¦•à¦¾à¦§à¦¿à¦• subordinate clause (because, when, if, that, who â€¦) â†’ As he was ill, he could not come.', '**Compound**: à¦¦à§à¦‡ à¦¬à¦¾ à¦¬à§‡à¦¶à¦¿ à¦¸à§à¦¬à¦¾à¦§à§€à¦¨ clause (and, but, or, so) â†’ He was ill and so he could not come.', 'Simple â†’ Complex: participle/preposition phrase à¦•à§‡ clause à¦¬à¦¾à¦¨à¦¾à¦“ (because/as/when/though)à¥¤', 'Complex â†’ Compound: subordinate conjunction à¦à¦° à¦œà¦¾à¦¯à¦¼à¦—à¦¾à¦¯à¦¼ and/but/so à¦¬à¦¸à¦¾à¦“à¥¤', 'Affirmative â†” Negative: only â†’ none but / nothing but; always â†’ never â€¦ not; as soon as â†’ no sooner â€¦ thanà¥¤'], ex: [['Simple: In spite of being poor, he is honest.', 'à¦—à¦°à¦¿à¦¬ à¦¹à¦“à¦¯à¦¼à¦¾ à¦¸à¦¤à§à¦¤à§à¦¬à§‡à¦“ à¦¸à§‡ à¦¸à§Žà¥¤'], ['Complex: Though he is poor, he is honest.', 'à¦¯à¦¦à¦¿à¦“ à¦¸à§‡ à¦—à¦°à¦¿à¦¬, à¦¸à§‡ à¦¸à§Žà¥¤'], ['Compound: He is poor but honest.', 'à¦¸à§‡ à¦—à¦°à¦¿à¦¬ à¦•à¦¿à¦¨à§à¦¤à§ à¦¸à§Žà¥¤'], ['Negative: Only Rahim can do it. â†’ None but Rahim can do it.', 'à¦¶à§à¦§à§ à¦°à¦¹à¦¿à¦®à¦‡ à¦à¦Ÿà¦¾ à¦•à¦°à¦¤à§‡ à¦ªà¦¾à¦°à§‡à¥¤']], qs: [['Complex: \"Being tired, he slept.\"', ['He was tired and he slept.', 'As he was tired, he slept.', 'He slept being tired.', 'Tired, he slept.'], 1, 'As + clause = Complexà¥¤'], ['Compound: \"If you work hard, you will succeed.\"', ['Work hard and you will succeed.', 'Working hard, you will succeed.', 'You will succeed if work hard.', 'By working hard you will succeed.'], 0, 'Imperative + and = Compoundà¥¤'], ['Simple: \"He confessed that he was guilty.\"', ['He confessed his guilt.', 'He was guilty and confessed.', 'As he was guilty, he confessed.', 'He confessed being.'], 0, 'that-clause à¦•à§‡ noun phrase à¦¬à¦¾à¦¨à¦¾à¦¨à§‹à¥¤'], ['Negative: \"Only God can help us.\"', ['God cannot help us.', 'None but God can help us.', 'Nobody can help us.', 'God only cannot help.'], 1, 'Only (person) â†’ None butà¥¤'], ['à¦•à§‹à¦¨à¦Ÿà¦¿ Compound sentence?', ['When he came, I left.', 'He came and I left.', 'Coming home, I slept.', 'I know that he came.'], 1, 'and à¦¦à¦¿à¦¯à¦¼à§‡ à¦¦à§à¦Ÿà¦¿ à¦¸à§à¦¬à¦¾à¦§à§€à¦¨ clauseà¥¤']] },\n{ id: 'clause', lv: 'adv', t: 'Clauses', bn: 'à¦•à§à¦²à¦œ', body: ['Clause = subject + finite verb à¦¥à¦¾à¦•à¦¾ à¦¬à¦¾à¦•à§à¦¯à¦¾à¦‚à¦¶à¥¤', '**Principal (Main) clause**: à¦¨à¦¿à¦œà§‡ à¦ªà§‚à¦°à§à¦£ à¦…à¦°à§à¦¥ à¦¦à§‡à¦¯à¦¼à¥¤', '**Noun clause** (Noun à¦à¦° à¦•à¦¾à¦œ, à¦ªà§à¦°à¦¾à¦¯à¦¼à¦‡ that/what/whether à¦¦à¦¿à¦¯à¦¼à§‡ à¦¶à§à¦°à§) â†’ I know that he is honest.', '**Adjective (Relative) clause** (Noun à¦•à§‡ à¦¬à¦¿à¦¶à§‡à¦·à¦¿à¦¤ à¦•à¦°à§‡: who, which, that, whose, where) â†’ The boy who came here is my brother.', '**Adverb clause** (à¦¸à¦®à¦¯à¦¼, à¦•à¦¾à¦°à¦£, à¦¶à¦°à§à¦¤, à¦‰à¦¦à§à¦¦à§‡à¦¶à§à¦¯: when, because, if, so that, though) â†’ I will go if it doesn\\'t rain.', 'Relative pronoun: à¦®à¦¾à¦¨à§à¦· â†’ who/whom/whose, à¦¬à¦¸à§à¦¤à§/à¦ªà§à¦°à¦¾à¦£à§€ â†’ which, à¦¦à§à¦Ÿà§‹à¦‡ â†’ thatà¥¤'], ex: [['What he said is true.', 'à¦¸à§‡ à¦¯à¦¾ à¦¬à¦²à§‡à¦›à§‡ à¦¤à¦¾ à¦¸à¦¤à§à¦¯à¥¤ (Noun clause)'], ['This is the house where I was born.', 'à¦à¦Ÿà¦¾à¦‡ à¦¸à§‡à¦‡ à¦¬à¦¾à¦¡à¦¼à¦¿ à¦¯à§‡à¦–à¦¾à¦¨à§‡ à¦†à¦®à¦¿ à¦œà¦¨à§à¦®à§‡à¦›à¦¿à¦²à¦¾à¦®à¥¤ (Adjective clause)'], ['He works hard so that he can succeed.', 'à¦¸à§‡ à¦•à¦
à§‹à¦° à¦ªà¦°à¦¿à¦¶à§à¦°à¦® à¦•à¦°à§‡ à¦¯à¦¾à¦¤à§‡ à¦¸à¦«à¦² à¦¹à¦¤à§‡ à¦ªà¦¾à¦°à§‡à¥¤ (Adverb clause)'], ['I met a man whose son is a pilot.', 'à¦†à¦®à¦¿ à¦à¦®à¦¨ à¦à¦•à¦œà¦¨à¦•à§‡ à¦¦à§‡à¦–à¦²à¦¾à¦® à¦¯à¦¾à¦° à¦›à§‡à¦²à§‡ à¦ªà¦¾à¦‡à¦²à¦Ÿà¥¤']], qs: [['The man ___ came yesterday is my uncle.', ['which', 'who', 'whom', 'whose'], 1, 'à¦®à¦¾à¦¨à§à¦·, à¦•à¦°à§à¦¤à¦¾ à¦¹à¦¿à¦¸à§‡à¦¬à§‡ whoà¥¤'], ['This is the pen ___ I bought.', ['who', 'whom', 'which', 'whose'], 2, 'à¦¬à¦¸à§à¦¤à§à¦° à¦œà¦¨à§à¦¯ whichà¥¤'], ['\"I know that he is honest.\" underlined clause à¦•à§‹à¦¨à¦Ÿà¦¿?', ['Adjective clause', 'Noun clause', 'Adverb clause', 'Principal clause'], 1, 'know à¦à¦° object à¦¹à¦¿à¦¸à§‡à¦¬à§‡ Noun clauseà¥¤'], ['He came ___ I was sleeping.', ['who', 'while', 'which', 'what'], 1, 'à¦¸à¦®à¦¯à¦¼ à¦¬à§‹à¦à¦¾à¦¤à§‡ while (Adverb clause)à¥¤'], ['That is the boy ___ father is a doctor.', ['who', 'whom', 'whose', 'which'], 2, 'à¦…à¦§à¦¿à¦•à¦¾à¦° à¦¬à§‹à¦à¦¾à¦¤à§‡ whoseà¥¤']] },\n{ id: 'subj', lv: 'adv', t: 'Subjunctive, Wish & Unreal Past', bn: 'à¦•à¦¾à¦²à§à¦ªà¦¨à¦¿à¦• à¦…à¦¬à¦¸à§à¦¥à¦¾ à¦ªà§à¦°à¦•à¦¾à¦¶', body: ['à¦¬à¦¾à¦¸à§à¦¤à¦¬ à¦¨à¦¾ à¦à¦®à¦¨ à¦‡à¦šà§à¦›à¦¾/à¦•à¦²à§à¦ªà¦¨à¦¾ à¦¬à§‹à¦à¦¾à¦¤à§‡ past form à¦¬à§à¦¯à¦¬à¦¹à¦¾à¦° à¦•à¦°à¦¿, be à¦¹à¦²à§‡ à¦¸à¦¬à¦¾à¦° à¦¸à¦¾à¦¥à§‡ **were**à¥¤', '**I wish** + past (à¦¬à¦°à§à¦¤à¦®à¦¾à¦¨à§‡à¦° à¦‡à¦šà§à¦›à¦¾) â†’ I wish I knew the answer.', '**I wish** + had + V3 (à¦…à¦¤à§€à¦¤à§‡à¦° à¦†à¦«à¦¸à§‹à¦¸) â†’ I wish I had studied more.', '**If only** à¦à¦•à¦‡ à¦¨à¦¿à¦¯à¦¼à¦®, à¦¬à§‡à¦¶à¦¿ à¦†à¦¬à§‡à¦— â†’ If only I were there!', '**suggest/recommend/insist/demand that** + subject + V1 (base form) â†’ The doctor suggested that he take rest.', 'It is important/necessary that + subject + V1 â†’ It is necessary that every student attend the class.'], ex: [['I wish I were taller.', 'à¦†à¦®à¦¿ à¦¯à¦¦à¦¿ à¦†à¦°à§‡à¦•à¦Ÿà§ à¦²à¦®à§à¦¬à¦¾ à¦¹à¦¤à¦¾à¦®!'], ['She wishes she had gone to the party.', 'à¦¸à§‡ à¦†à¦«à¦¸à§‹à¦¸ à¦•à¦°à¦›à§‡, à¦ªà¦¾à¦°à§à¦Ÿà¦¿à¦¤à§‡ à¦—à§‡à¦²à§‡ à¦­à¦¾à¦²à§‹ à¦¹à¦¤à§‹à¥¤'], ['If only it would stop raining!', 'à¦¬à§ƒà¦·à§à¦Ÿà¦¿à¦Ÿà¦¾ à¦¯à¦¦à¦¿ à¦¥à¦¾à¦®à¦¤!'], ['The teacher insisted that he be on time.', 'à¦¶à¦¿à¦•à§à¦·à¦• à¦œà§‹à¦° à¦¦à¦¿à¦²à§‡à¦¨ à¦¯à§‡à¦¨ à¦¸à§‡ à¦¸à¦®à¦¯à¦¼à¦®à¦¤à§‹ à¦†à¦¸à§‡à¥¤']], qs: [['I wish I ___ a car.', ['have', 'had', 'has', 'will have'], 1, 'à¦¬à¦°à§à¦¤à¦®à¦¾à¦¨à§‡à¦° à¦…à¦¬à¦¾à¦¸à§à¦¤à¦¬ à¦‡à¦šà§à¦›à¦¾: pastà¥¤'], ['I wish I ___ harder last year.', ['studied', 'had studied', 'study', 'have studied'], 1, 'à¦…à¦¤à§€à¦¤à§‡à¦° à¦†à¦«à¦¸à§‹à¦¸: had + V3à¥¤'], ['If only I ___ there!', ['was', 'were', 'am', 'be'], 1, 'Subjunctive wereà¥¤'], ['The doctor suggested that he ___ rest.', ['takes', 'took', 'take', 'taking'], 2, 'suggest that + base formà¥¤'], ['It is essential that she ___ present.', ['is', 'be', 'was', 'will be'], 1, 'Subjunctive: beà¥¤']] },\n{ id: 'inv', lv: 'adv', t: 'Inversion & Emphasis', bn: 'à¦‰à¦²à§à¦Ÿà§‹ à¦•à§à¦°à¦® à¦“ à¦œà§‹à¦° à¦¦à§‡à¦“à¦¯à¦¼à¦¾', body: ['à¦¨à¦¾-à¦¬à§‹à¦§à¦• à¦¬à¦¾ à¦¸à§€à¦®à¦¿à¦¤ à¦…à¦°à§à¦¥à§‡à¦° à¦¶à¦¬à§à¦¦ à¦¬à¦¾à¦•à§à¦¯à§‡à¦° à¦¶à§à¦°à§à¦¤à§‡ à¦à¦²à§‡ auxiliary à¦•à¦°à§à¦¤à¦¾à¦° à¦†à¦—à§‡ à¦¬à¦¸à§‡ (à¦ªà§à¦°à¦¶à§à¦¨à§‡à¦° à¦®à¦¤à§‹ à¦•à§à¦°à¦®):', '**Never** have I seen such a beautiful place.', '**Hardly** had he reached when the train left.', '**Not only** did he come, but he also helped us.', '**Only then** did I understand the matter.', '**So/Such** à¦¦à¦¿à¦¯à¦¼à§‡: So beautiful was the scene that we stopped.', 'à¦œà§‹à¦° à¦¦à¦¿à¦¤à§‡ **do/does/did** + V1: I do love you. He did come.', '**It is/was â€¦ that/who** à¦¦à¦¿à¦¯à¦¼à§‡ à¦œà§‹à¦°: It was Rahim who broke the glass.'], ex: [['Never have I heard such nonsense.', 'à¦à¦®à¦¨ à¦¬à¦¾à¦œà§‡ à¦•à¦¥à¦¾ à¦†à¦®à¦¿ à¦•à¦–à¦¨à§‹ à¦¶à§à¦¨à¦¿à¦¨à¦¿à¥¤'], ['Seldom does he come late.', 'à¦¸à§‡ à¦•à¦¦à¦¾à¦šà¦¿à§Ž à¦¦à§‡à¦°à¦¿ à¦•à¦°à§‡à¥¤'], ['It was in Dhaka that I met her.', 'à¦¢à¦¾à¦•à¦¾à¦¤à§‡à¦‡ à¦¤à¦¾à¦° à¦¸à¦¾à¦¥à§‡ à¦†à¦®à¦¾à¦° à¦¦à§‡à¦–à¦¾ à¦¹à¦¯à¦¼à§‡à¦›à¦¿à¦²à¥¤'], ['I did finish my homework!', 'à¦†à¦®à¦¿ à¦¸à¦¤à§à¦¯à¦¿à¦‡ à¦¬à¦¾à¦¡à¦¼à¦¿à¦° à¦•à¦¾à¦œ à¦¶à§‡à¦· à¦•à¦°à§‡à¦›à¦¿!']], qs: [['Never ___ such a big fish.', ['I have seen', 'have I seen', 'I saw', 'seen I have'], 1, 'Never à¦¶à§à¦°à§à¦¤à§‡ â†’ auxiliary à¦†à¦—à§‡à¥¤'], ['Hardly ___ the station when the train left.', ['he had reached', 'had he reached', 'he reached', 'did he reached'], 1, 'Hardly + had + subject + V3à¥¤'], ['Seldom ___ he visit us.', ['do', 'does', 'did he', 'is'], 1, 'Seldom + does + subject + V1à¥¤'], ['It was Karim ___ won the prize.', ['which', 'who', 'whom', 'what'], 1, 'à¦®à¦¾à¦¨à§à¦·à§‡ à¦œà§‹à¦°: It was â€¦ whoà¥¤'], ['Not only ___ come, but he also helped.', ['he did', 'did he', 'he', 'does he'], 1, 'Not only à¦¶à§à¦°à§à¦¤à§‡ â†’ did heà¥¤']] },\n{ id: 'phr', lv: 'adv', t: 'Phrasal Verbs (Group Verbs)', bn: 'à¦—à§à¦°à§à¦ª à¦­à¦¾à¦°à§à¦¬', body: ['Verb + preposition/adverb à¦®à¦¿à¦²à§‡ à¦¨à¦¤à§à¦¨ à¦…à¦°à§à¦¥ à¦¹à¦¯à¦¼à¥¤ à¦ªà¦°à§€à¦•à§à¦·à¦¾à¦¯à¦¼ à¦–à§à¦¬ à¦†à¦¸à§‡à¥¤', '**look after** = à¦¦à§‡à¦–à¦¾à¦¶à§‹à¦¨à¦¾ à¦•à¦°à¦¾, **look for** = à¦–à§‹à¦à¦œà¦¾, **look into** = à¦¤à¦¦à¦¨à§à¦¤ à¦•à¦°à¦¾, **look down upon** = à¦˜à§ƒà¦£à¦¾ à¦•à¦°à¦¾', '**give up** = à¦¤à§à¦¯à¦¾à¦— à¦•à¦°à¦¾, **give in** = à¦¹à¦¾à¦° à¦®à¦¾à¦¨à¦¾, **give away** = à¦¬à¦¿à¦²à¦¿à¦¯à¦¼à§‡ à¦¦à§‡à¦“à¦¯à¦¼à¦¾', '**put off** = à¦¸à§à¦¥à¦—à¦¿à¦¤ à¦•à¦°à¦¾, **put on** = à¦ªà¦°à¦¾, **put out** = à¦¨à§‡à¦­à¦¾à¦¨à§‹, **put up with** = à¦¸à¦¹à§à¦¯ à¦•à¦°à¦¾', '**take after** = à¦¦à§‡à¦–à¦¤à§‡ à¦•à¦¾à¦°à§‹ à¦®à¦¤à§‹ à¦¹à¦“à¦¯à¦¼à¦¾, **take off** = à¦–à§‹à¦²à¦¾/à¦‰à¦¡à¦¼à§‡ à¦¯à¦¾à¦“à¦¯à¦¼à¦¾, **take up** = à¦¶à§à¦°à§ à¦•à¦°à¦¾', '**run out of** = à¦«à§à¦°à¦¿à¦¯à¦¼à§‡ à¦¯à¦¾à¦“à¦¯à¦¼à¦¾, **break down** = à¦¬à¦¿à¦•à¦² à¦¹à¦“à¦¯à¦¼à¦¾, **carry on** = à¦šà¦¾à¦²à¦¿à¦¯à¦¼à§‡ à¦¯à¦¾à¦“à¦¯à¦¼à¦¾, **turn down** = à¦ªà§à¦°à¦¤à§à¦¯à¦¾à¦–à§à¦¯à¦¾à¦¨ à¦•à¦°à¦¾'], ex: [['She looks after her old parents.', 'à¦¸à§‡ à¦¤à¦¾à¦° à¦¬à§ƒà¦¦à§à¦§ à¦¬à¦¾à¦¬à¦¾-à¦®à¦¾à¦¯à¦¼à§‡à¦° à¦¦à§‡à¦–à¦¾à¦¶à§‹à¦¨à¦¾ à¦•à¦°à§‡à¥¤'], ['The meeting was put off due to rain.', 'à¦¬à§ƒà¦·à§à¦Ÿà¦¿à¦° à¦•à¦¾à¦°à¦£à§‡ à¦¸à¦­à¦¾ à¦¸à§à¦¥à¦—à¦¿à¦¤ à¦¹à¦²à§‹à¥¤'], ['He takes after his father.', 'à¦¸à§‡ à¦¦à§‡à¦–à¦¤à§‡ à¦¤à¦¾à¦° à¦¬à¦¾à¦¬à¦¾à¦° à¦®à¦¤à§‹à¥¤'], ['We have run out of sugar.', 'à¦†à¦®à¦¾à¦¦à§‡à¦° à¦šà¦¿à¦¨à¦¿ à¦«à§à¦°à¦¿à¦¯à¦¼à§‡ à¦—à§‡à¦›à§‡à¥¤']], qs: [['\"Put off\" à¦®à¦¾à¦¨à§‡ à¦•à§€?', ['à¦ªà¦°à¦¾', 'à¦¸à§à¦¥à¦—à¦¿à¦¤ à¦•à¦°à¦¾', 'à¦¨à§‡à¦­à¦¾à¦¨à§‹', 'à¦¸à¦¹à§à¦¯ à¦•à¦°à¦¾'], 1, 'put off = postponeà¥¤'], ['The fireman put ___ the fire.', ['on', 'off', 'out', 'up'], 2, 'put out = à¦¨à§‡à¦­à¦¾à¦¨à§‹à¥¤'], ['He gave ___ smoking.', ['in', 'up', 'away', 'out'], 1, 'give up = à¦›à§‡à¦¡à¦¼à§‡ à¦¦à§‡à¦“à¦¯à¦¼à¦¾à¥¤'], ['I can\\'t put up ___ his rude behaviour.', ['on', 'with', 'for', 'to'], 1, 'put up with = à¦¸à¦¹à§à¦¯ à¦•à¦°à¦¾à¥¤'], ['The baby takes ___ her mother.', ['after', 'off', 'up', 'in'], 0, 'take after = à¦¦à§‡à¦–à¦¤à§‡ à¦•à¦¾à¦°à§‹ à¦®à¦¤à§‹à¥¤']] },\n{ id: 'idiom', lv: 'adv', t: 'Idioms & Phrases', bn: 'à¦¬à¦¾à¦—à¦§à¦¾à¦°à¦¾', body: ['à¦•à¦¯à¦¼à§‡à¦•à¦Ÿà¦¿ à¦¶à¦¬à§à¦¦ à¦®à¦¿à¦²à§‡ à¦¬à¦¿à¦¶à§‡à¦· à¦…à¦°à§à¦¥ à¦¦à§‡à¦¯à¦¼, à¦†à¦•à§à¦·à¦°à¦¿à¦• à¦…à¦°à§à¦¥ à¦¨à¦¾à¥¤', '**A piece of cake** = à¦–à§à¦¬ à¦¸à¦¹à¦œ', '**Break the ice** = à¦œà¦¡à¦¼à¦¤à¦¾ à¦•à¦¾à¦Ÿà¦¾à¦¨à§‹', '**Once in a blue moon** = à¦•à¦¾à¦²à§‡à¦­à¦¦à§à¦°à§‡', '**Burn the midnight oil** = à¦°à¦¾à¦¤ à¦œà§‡à¦—à§‡ à¦ªà¦¡à¦¼à¦¾', '**Hit the nail on the head** = à¦
à¦¿à¦• à¦œà¦¾à¦¯à¦¼à¦—à¦¾à¦¯à¦¼ à¦•à¦¥à¦¾ à¦¬à¦²à¦¾', '**At a loss** = à¦¹à¦¤à¦¬à§à¦¦à§à¦§à¦¿, **By heart** = à¦®à§à¦–à¦¸à§à¦¥, **In black and white** = à¦²à¦¿à¦–à¦¿à¦¤à¦­à¦¾à¦¬à§‡, **Apple of discord** = à¦¬à¦¿à¦¬à¦¾à¦¦à§‡à¦° à¦•à¦¾à¦°à¦£, **Bed of roses** = à¦¸à§à¦–à§‡à¦° à¦œà§€à¦¬à¦¨, **Red letter day** = à¦¸à§à¦®à¦°à¦£à§€à¦¯à¦¼ à¦¦à¦¿à¦¨à¥¤'], ex: [['The exam was a piece of cake.', 'à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦–à§à¦¬ à¦¸à¦¹à¦œ à¦›à¦¿à¦²à¥¤'], ['He visits us once in a blue moon.', 'à¦¸à§‡ à¦•à¦¾à¦²à§‡à¦­à¦¦à§à¦°à§‡ à¦†à¦®à¦¾à¦¦à§‡à¦° à¦¬à¦¾à¦¡à¦¼à¦¿ à¦†à¦¸à§‡à¥¤'], ['Students burn the midnight oil before exams.', 'à¦ªà¦°à§€à¦•à§à¦·à¦¾à¦° à¦†à¦—à§‡ à¦›à¦¾à¦¤à§à¦°à¦°à¦¾ à¦°à¦¾à¦¤ à¦œà§‡à¦—à§‡ à¦ªà¦¡à¦¼à§‡à¥¤'], ['Life is not a bed of roses.', 'à¦œà§€à¦¬à¦¨ à¦¸à§à¦–à§‡à¦° à¦¬à¦¿à¦›à¦¾à¦¨à¦¾ à¦¨à¦¾à¥¤']], qs: [['\"Once in a blue moon\" à¦®à¦¾à¦¨à§‡?', ['à¦ªà§à¦°à¦¤à¦¿à¦¦à¦¿à¦¨', 'à¦•à¦¾à¦²à§‡à¦­à¦¦à§à¦°à§‡', 'à¦šà¦¾à¦à¦¦à¦¨à§€ à¦°à¦¾à¦¤à§‡', 'à¦¹à¦
à¦¾à§Ž'], 1, 'à¦–à§à¦¬ à¦•à¦®, à¦•à¦¦à¦¾à¦šà¦¿à§Žà¥¤'], ['\"Burn the midnight oil\" à¦®à¦¾à¦¨à§‡?', ['à¦¤à§‡à¦² à¦ªà§‹à¦¡à¦¼à¦¾à¦¨à§‹', 'à¦°à¦¾à¦¤ à¦œà§‡à¦—à§‡ à¦ªà¦¡à¦¼à¦¾/à¦•à¦¾à¦œ à¦•à¦°à¦¾', 'à¦†à¦—à§à¦¨ à¦²à¦¾à¦—à¦¾à¦¨à§‹', 'à¦…à¦ªà¦šà¦¯à¦¼ à¦•à¦°à¦¾'], 1, 'à¦°à¦¾à¦¤ à¦œà§‡à¦—à§‡ à¦ªà¦°à¦¿à¦¶à§à¦°à¦®à¥¤'], ['\"Learn by heart\" à¦®à¦¾à¦¨à§‡?', ['à¦­à¦¾à¦²à§‹à¦¬à¦¾à¦¸à¦¾', 'à¦®à§à¦–à¦¸à§à¦¥ à¦•à¦°à¦¾', 'à¦¬à§à¦à§‡ à¦ªà¦¡à¦¼à¦¾', 'à¦®à¦¨à§‡ à¦•à¦·à§à¦Ÿ'], 1, 'by heart = à¦®à§à¦–à¦¸à§à¦¥à¥¤'], ['\"Red letter day\" à¦®à¦¾à¦¨à§‡?', ['à¦¦à§à¦ƒà¦–à§‡à¦° à¦¦à¦¿à¦¨', 'à¦›à§à¦Ÿà¦¿à¦° à¦¦à¦¿à¦¨', 'à¦¸à§à¦®à¦°à¦£à§€à¦¯à¦¼ à¦¦à¦¿à¦¨', 'à¦¬à¦¿à¦ªà¦¦à§‡à¦° à¦¦à¦¿à¦¨'], 2, 'à¦¬à¦¿à¦¶à§‡à¦· à¦¸à§à¦®à¦°à¦£à§€à¦¯à¦¼ à¦¦à¦¿à¦¨à¥¤'], ['\"A piece of cake\" à¦®à¦¾à¦¨à§‡?', ['à¦•à§‡à¦•à§‡à¦° à¦Ÿà§à¦•à¦°à¦¾', 'à¦–à§à¦¬ à¦¸à¦¹à¦œ', 'à¦–à§à¦¬ à¦•à¦
à¦¿à¦¨', 'à¦®à¦¿à¦·à§à¦Ÿà¦¿'], 1, 'à¦–à§à¦¬ à¦¸à¦¹à¦œ à¦•à¦¾à¦œà¥¤']] },\n{ id: 'err', lv: 'adv', t: 'Common Errors (Correction)', bn: 'à¦¸à¦¾à¦§à¦¾à¦°à¦£ à¦­à§à¦² à¦¸à¦‚à¦¶à§‹à¦§à¦¨', body: ['à¦ªà¦°à§€à¦•à§à¦·à¦¾à¦¯à¦¼ \"Correct the sentence\" à¦–à§à¦¬ à¦†à¦¸à§‡à¥¤ à¦¸à¦¾à¦§à¦¾à¦°à¦£ à¦­à§à¦²à¦—à§à¦²à§‹:', 'âœ— He is senior than me. âœ“ He is senior **to** me. (senior/junior/superior/prefer + to)', 'âœ— I am going to my home. âœ“ I am going **home**.', 'âœ— One of my friend is ill. âœ“ One of my **friends** is ill.', 'âœ— He is more stronger. âœ“ He is **stronger**. (double comparative à¦¨à¦¯à¦¼)', 'âœ— Return back the book. âœ“ **Return** the book. (back à¦…à¦¤à¦¿à¦°à¦¿à¦•à§à¦¤)', 'âœ— I have seen him yesterday. âœ“ I **saw** him yesterday. (yesterday à¦à¦° à¦¸à¦¾à¦¥à§‡ present perfect à¦¨à¦¯à¦¼)', 'âœ— He told that he was ill. âœ“ He **said** that he was ill. (told à¦à¦° à¦ªà¦°à§‡ object à¦²à¦¾à¦—à§‡)'], ex: [['âœ“ Each of the boys has a book.', 'à¦ªà§à¦°à¦¤à§à¦¯à§‡à¦• à¦›à§‡à¦²à§‡à¦° à¦à¦•à¦Ÿà¦¾ à¦¬à¦‡ à¦†à¦›à§‡à¥¤'], ['âœ“ I prefer tea to coffee.', 'à¦†à¦®à¦¿ à¦•à¦«à¦¿à¦° à¦šà§‡à¦¯à¦¼à§‡ à¦šà¦¾ à¦ªà¦›à¦¨à§à¦¦ à¦•à¦°à¦¿à¥¤'], ['âœ“ The furniture is new.', 'à¦†à¦¸à¦¬à¦¾à¦¬à¦ªà¦¤à§à¦°à¦—à§à¦²à§‹ à¦¨à¦¤à§à¦¨à¥¤ (furnitures à¦¨à¦¯à¦¼)'], ['âœ“ He discussed the matter.', 'à¦¸à§‡ à¦¬à¦¿à¦·à¦¯à¦¼à¦Ÿà¦¿ à¦†à¦²à§‹à¦šà¦¨à¦¾ à¦•à¦°à¦²à¥¤ (discussed about à¦¨à¦¯à¦¼)']], qs: [['à¦¸à¦
à¦¿à¦• à¦¬à¦¾à¦•à§à¦¯ à¦•à§‹à¦¨à¦Ÿà¦¿?', ['He is senior than me.', 'He is senior to me.', 'He is senior from me.', 'He is more senior than me.'], 1, 'senior + toà¥¤'], ['à¦¸à¦
à¦¿à¦• à¦¬à¦¾à¦•à§à¦¯ à¦•à§‹à¦¨à¦Ÿà¦¿?', ['One of my friend is a doctor.', 'One of my friends are doctor.', 'One of my friends is a doctor.', 'One of my friend are doctors.'], 2, 'One of + plural noun + singular verbà¥¤'], ['à¦¸à¦
à¦¿à¦• à¦¬à¦¾à¦•à§à¦¯ à¦•à§‹à¦¨à¦Ÿà¦¿?', ['I have met him yesterday.', 'I met him yesterday.', 'I had meet him yesterday.', 'I meet him yesterday.'], 1, 'yesterday à¦à¦° à¦¸à¦¾à¦¥à§‡ Past Indefiniteà¥¤'], ['à¦¸à¦
à¦¿à¦• à¦¬à¦¾à¦•à§à¦¯ à¦•à§‹à¦¨à¦Ÿà¦¿?', ['We discussed about the problem.', 'We discussed the problem.', 'We discussed on the problem.', 'We discuss about problem.'], 1, 'discuss à¦à¦° à¦ªà¦°à§‡ preposition à¦²à¦¾à¦—à§‡ à¦¨à¦¾à¥¤'], ['à¦¸à¦
à¦¿à¦• à¦¬à¦¾à¦•à§à¦¯ à¦•à§‹à¦¨à¦Ÿà¦¿?', ['She is more taller than me.', 'She is taller than me.', 'She is tallest than me.', 'She is most tall than me.'], 1, 'Double comparative à¦¨à¦¯à¦¼à¥¤']] },\n{ id: 'punc', lv: 'adv', t: 'Punctuation & Capitalization', bn: 'à¦¯à¦¤à¦¿à¦šà¦¿à¦¹à§à¦¨ à¦“ à¦¬à¦¡à¦¼ à¦¹à¦¾à¦¤à§‡à¦° à¦…à¦•à§à¦·à¦°', body: ['**Capital letter**: à¦¬à¦¾à¦•à§à¦¯à§‡à¦° à¦¶à§à¦°à§, I, à¦¨à¦¾à¦®à¦¬à¦¾à¦šà¦• à¦¶à¦¬à§à¦¦ (Dhaka, Rahim), à¦¦à¦¿à¦¨-à¦®à¦¾à¦¸ (Monday, January), à¦­à¦¾à¦·à¦¾-à¦œà¦¾à¦¤à¦¿ (English, Bangladeshi), à¦¬à¦‡à¦¯à¦¼à§‡à¦° à¦¨à¦¾à¦®à§‡à¦° à¦®à§‚à¦² à¦¶à¦¬à§à¦¦à¥¤', '**Full stop (.)**: à¦¬à¦¿à¦¬à§ƒà¦¤à¦¿ à¦“ à¦†à¦¦à§‡à¦¶ à¦¬à¦¾à¦•à§à¦¯à§‡à¦° à¦¶à§‡à¦·à§‡', '**Comma (,)**: à¦¤à¦¾à¦²à¦¿à¦•à¦¾à¦¯à¦¼, à¦¸à¦®à§à¦¬à§‹à¦§à¦¨à§‡, à¦›à§‹à¦Ÿ à¦¬à¦¿à¦°à¦¤à¦¿à¦¤à§‡ â†’ I bought pens, pencils and books.', '**Question mark (?)**, **Exclamation (!)**', '**Apostrophe (\\')**: à¦…à¦§à¦¿à¦•à¦¾à¦° à¦“ à¦¸à¦‚à¦•à§à¦·à§‡à¦ªà§‡ â†’ Rahim\\'s book, don\\'t', '**Inverted commas (\" \")**: à¦•à¦¾à¦°à§‹ à¦¸à¦°à¦¾à¦¸à¦°à¦¿ à¦‰à¦•à§à¦¤à¦¿ â†’ He said, \"I am busy.\"'], ex: [['Rahim, come here.', 'à¦°à¦¹à¦¿à¦®, à¦à¦–à¦¾à¦¨à§‡ à¦†à¦¸à§‹à¥¤ (à¦¸à¦®à§à¦¬à§‹à¦§à¦¨à§‡ comma)'], ['She said, \"I love Bangladesh.\"', 'à¦¸à§‡ à¦¬à¦²à¦², \"à¦†à¦®à¦¿ à¦¬à¦¾à¦‚à¦²à¦¾à¦¦à§‡à¦¶à¦•à§‡ à¦­à¦¾à¦²à§‹à¦¬à¦¾à¦¸à¦¿à¥¤\"'], ['We met on Friday, 16 December.', 'à¦†à¦®à¦°à¦¾ à¦¶à§à¦•à§à¦°à¦¬à¦¾à¦°, à§§à§¬ à¦¡à¦¿à¦¸à§‡à¦®à§à¦¬à¦° à¦¦à§‡à¦–à¦¾ à¦•à¦°à§‡à¦›à¦¿à¦²à¦¾à¦®à¥¤'], [\"This is my brother's bag.\", 'à¦à¦Ÿà¦¾ à¦†à¦®à¦¾à¦° à¦­à¦¾à¦‡à¦¯à¦¼à§‡à¦° à¦¬à§à¦¯à¦¾à¦—à¥¤']], qs: [['à¦•à§‹à¦¨à¦Ÿà¦¿à¦¤à§‡ Capitalization à¦¸à¦
à¦¿à¦•?', ['i live in dhaka.', 'I live in dhaka.', 'I live in Dhaka.', 'i Live In Dhaka.'], 2, 'I à¦†à¦° Dhaka à¦¬à¦¡à¦¼ à¦¹à¦¾à¦¤à§‡à¦°à¥¤'], ['\"Karims pen\" à¦ à¦•à§‹à¦¨ à¦šà¦¿à¦¹à§à¦¨ à¦²à¦¾à¦—à¦¬à§‡?', ['Comma', \"Apostrophe (Karim's)\", 'Full stop', 'Hyphen'], 1, \"à¦…à¦§à¦¿à¦•à¦¾à¦° à¦¬à§‹à¦à¦¾à¦¤à§‡ 'sà¥¤\"], ['à¦¸à¦®à§à¦¬à§‹à¦§à¦¨à§‡à¦° à¦ªà¦°à§‡ à¦•à§‹à¦¨ à¦šà¦¿à¦¹à§à¦¨?', ['Comma', 'Full stop', 'Question mark', 'Colon'], 0, 'Rahim, come here.'], ['\"What a lovely day\" à¦à¦° à¦¶à§‡à¦·à§‡ à¦•à§€ à¦¬à¦¸à¦¬à§‡?', ['.', '?', '!', ','], 2, 'à¦¬à¦¿à¦¸à§à¦®à¦¯à¦¼à§‡ !'], ['à¦•à§‹à¦¨à¦Ÿà¦¿ à¦¸à¦
à¦¿à¦•?', ['he said, \"I am busy.\"', 'He said, \"I am busy.\"', 'He said \"i am busy\".', 'He said, I am busy.'], 1, 'Capital H, comma, inverted commasà¥¤']] },\n{ id: 'conf', lv: 'adv', t: 'Confusing Words', bn: 'à¦¯à§‡ à¦¶à¦¬à§à¦¦à¦—à§à¦²à§‹ à¦—à§à¦²à¦¿à¦¯à¦¼à§‡ à¦¯à¦¾à¦¯à¦¼', body: ['**Affect** (à¦ªà§à¦°à¦­à¦¾à¦¬ à¦«à§‡à¦²à¦¾, verb) / **Effect** (à¦«à¦²à¦¾à¦«à¦², noun)', '**Accept** (à¦—à§à¦°à¦¹à¦£ à¦•à¦°à¦¾) / **Except** (à¦›à¦¾à¦¡à¦¼à¦¾)', '**Advice** (à¦‰à¦ªà¦¦à§‡à¦¶, noun) / **Advise** (à¦‰à¦ªà¦¦à§‡à¦¶ à¦¦à§‡à¦“à¦¯à¦¼à¦¾, verb)', '**Lose** (à¦¹à¦¾à¦°à¦¾à¦¨à§‹) / **Loose** (à¦¢à¦¿à¦²à¦¾)', '**Principal** (à¦ªà§à¦°à¦§à¦¾à¦¨/à¦…à¦§à§à¦¯à¦•à§à¦·) / **Principle** (à¦¨à§€à¦¤à¦¿)', '**Their** (à¦¤à¦¾à¦¦à§‡à¦°) / **There** (à¦¸à§‡à¦–à¦¾à¦¨à§‡) / **They\\'re** (they are)', '**Its** (à¦à¦°) / **It\\'s** (it is)', '**Than** (à¦šà§‡à¦¯à¦¼à§‡) / **Then** (à¦¤à¦¾à¦°à¦ªà¦°)'], ex: [['Smoking affects health. Its effect is bad.', 'à¦§à§‚à¦®à¦ªà¦¾à¦¨ à¦¸à§à¦¬à¦¾à¦¸à§à¦¥à§à¦¯à§‡ à¦ªà§à¦°à¦­à¦¾à¦¬ à¦«à§‡à¦²à§‡à¥¤ à¦à¦° à¦«à¦² à¦–à¦¾à¦°à¦¾à¦ªà¥¤'], ['Please accept my thanks.', 'à¦¦à¦¯à¦¼à¦¾ à¦•à¦°à§‡ à¦†à¦®à¦¾à¦° à¦§à¦¨à§à¦¯à¦¬à¦¾à¦¦ à¦—à§à¦°à¦¹à¦£ à¦•à¦°à§‹à¥¤'], ['Everyone came except Rahim.', 'à¦°à¦¹à¦¿à¦® à¦›à¦¾à¦¡à¦¼à¦¾ à¦¸à¦¬à¦¾à¦‡ à¦à¦¸à§‡à¦›à¦¿à¦²à¥¤'], [\"It's raining. The bird lost its way.\", 'à¦¬à§ƒà¦·à§à¦Ÿà¦¿ à¦¹à¦šà§à¦›à§‡à¥¤ à¦ªà¦¾à¦–à¦¿à¦Ÿà¦¾ à¦ªà¦¥ à¦¹à¦¾à¦°à¦¿à¦¯à¦¼à§‡à¦›à§‡à¥¤']], qs: [['I need your ___.', ['advise', 'advice', 'advices', 'adviced'], 1, 'Noun: adviceà¥¤'], ['Don\\'t ___ your pen.', ['loose', 'lose', 'loss', 'lost'], 1, 'à¦¹à¦¾à¦°à¦¾à¦¨à§‹ = loseà¥¤'], ['Everyone was present ___ Karim.', ['accept', 'except', 'expect', 'access'], 1, 'à¦›à¦¾à¦¡à¦¼à¦¾ = exceptà¥¤'], ['___ going to the market.', ['Their', 'There', \"They're\", 'Theirs'], 2, \"They're = They areà¥¤\"], ['He is a man of ___.', ['principal', 'principle', 'principals', 'principled'], 1, 'à¦¨à§€à¦¤à¦¿ = principleà¥¤']] }\n];\nconst WRITE_TASKS = [\n['sent', 'ðŸ”¤ à¦¬à¦¾à¦•à§à¦¯ à¦…à¦¨à§à¦¬à¦¾à¦¦ (à¦¬à¦¾à¦‚à¦²à¦¾ â†’ English)', 'à¦¨à¦¿à¦šà§‡à¦° à¦¬à¦¾à¦‚à¦²à¦¾ à¦¬à¦¾à¦•à§à¦¯à¦Ÿà¦¿ English à¦ à¦²à§‡à¦–à§‹'],\n['para', 'ðŸ“ Paragraph', 'Write a paragraph (100-150 words) on: '],\n['letter', 'âœ‰ï¸ Letter / Email', 'Write a short letter/email: '],\n['dialog', 'ðŸ’¬ Dialogue', 'Write a dialogue (8-10 lines) between: '],\n['free', 'ðŸŒŸ à¦¨à¦¿à¦œà§‡à¦° à¦®à¦¤à§‹ à¦²à§‡à¦–à§‹', 'Write anything in English (about yourself, your day, your dreamâ€¦)']\n];\nconst WRITE_TOPICS = {\npara: ['My School', 'A Rainy Day', 'Digital Bangladesh', 'Your Favourite Teacher', 'Mobile Phone', 'Traffic Jam in Dhaka', 'The Importance of Reading Books', 'Victory Day', 'Climate Change', 'My Dream'],\nletter: ['to your friend about your preparation for the exam', 'to your father asking for money to buy books', 'to the headmaster for leave of absence for 3 days', 'email to your friend inviting him to your birthday party', 'to the editor of a newspaper about the bad condition of roads'],\ndialog: ['you and your friend about your future plan', 'a doctor and a patient', 'you and a shopkeeper about buying a book', 'two friends about the importance of English', 'you and your teacher about how to improve English']\n};\nconst DRILLS = [['à¦†à¦®à¦¿ à¦ªà§à¦°à¦¤à¦¿à¦¦à¦¿à¦¨ à¦¸à¦•à¦¾à¦²à§‡ à¦¹à¦¾à¦à¦Ÿà¦¿à¥¤', 'I walk every morning.'], ['à¦¸à§‡ à¦—à¦¤à¦•à¦¾à¦² à¦¸à§à¦•à§à¦²à§‡ à¦¯à¦¾à¦¯à¦¼à¦¨à¦¿à¥¤', 'She did not go to school yesterday.'], ['à¦¤à§à¦®à¦¿ à¦•à¦¿ à¦‡à¦‚à¦°à§‡à¦œà¦¿ à¦¬à¦²à¦¤à§‡ à¦ªà¦¾à¦°à§‹?', 'Can you speak English?'], ['à¦†à¦®à¦°à¦¾ à¦¦à§à¦‡ à¦¬à¦›à¦° à¦§à¦°à§‡ à¦à¦–à¦¾à¦¨à§‡ à¦†à¦›à¦¿à¥¤', 'We have been here for two years.'], ['à¦¬à§ƒà¦·à§à¦Ÿà¦¿ à¦¹à¦²à§‡ à¦†à¦®à¦°à¦¾ à¦–à§‡à¦²à¦¬ à¦¨à¦¾à¥¤', 'If it rains, we will not play.'], ['à¦¢à¦¾à¦•à¦¾ à¦¬à¦¾à¦‚à¦²à¦¾à¦¦à§‡à¦¶à§‡à¦° à¦°à¦¾à¦œà¦§à¦¾à¦¨à§€à¥¤', 'Dhaka is the capital of Bangladesh.'], ['à¦†à¦®à¦¾à¦° à¦¬à¦¾à¦¬à¦¾ à¦à¦•à¦œà¦¨ à¦•à§ƒà¦·à¦•à¥¤', 'My father is a farmer.'], ['à¦¸à§‡ à¦†à¦®à¦¾à¦° à¦šà§‡à¦¯à¦¼à§‡ à¦²à¦®à§à¦¬à¦¾à¥¤', 'He is taller than me.'], ['à¦˜à¦£à§à¦Ÿà¦¾ à¦¬à¦¾à¦œà¦¾à¦° à¦†à¦—à§‡à¦‡ à¦†à¦®à¦°à¦¾ à¦•à§à¦²à¦¾à¦¸à§‡ à¦ªà§Œà¦à¦›à§‡à¦›à¦¿à¦²à¦¾à¦®à¥¤', 'We had reached the class before the bell rang.'], ['à¦¬à¦‡à¦Ÿà¦¿ à¦†à¦®à¦¾à¦° à¦¦à§à¦¬à¦¾à¦°à¦¾ à¦ªà¦¡à¦¼à¦¾ à¦¹à¦¯à¦¼à§‡à¦›à¦¿à¦²à¥¤', 'The book was read by me.'], ['à¦¤à§‹à¦®à¦¾à¦° à¦¨à¦¿à¦¯à¦¼à¦®à¦¿à¦¤ à¦ªà¦¡à¦¼à¦¾ à¦‰à¦šà¦¿à¦¤à¥¤', 'You should study regularly.'], ['à¦†à¦®à¦¿ à¦¯à¦¦à¦¿ à¦ªà¦¾à¦–à¦¿ à¦¹à¦¤à¦¾à¦®!', 'I wish I were a bird!'], ['à¦¸à§‡ à¦¯à¦¾ à¦¬à¦²à¦² à¦¤à¦¾ à¦¸à¦¤à§à¦¯à¥¤', 'What he said is true.'], ['à¦¦à¦°à¦œà¦¾à¦Ÿà¦¾ à¦¬à¦¨à§à¦§ à¦•à¦°à§‹à¥¤', 'Shut the door.'], ['à¦•à§€ à¦¸à§à¦¨à§à¦¦à¦° à¦¦à§ƒà¦¶à§à¦¯!', 'What a beautiful scene!'], ['à¦†à¦®à¦¿ à¦¤à§‹à¦®à¦¾à¦° à¦‰à¦¤à§à¦¤à¦°à§‡à¦° à¦…à¦ªà§‡à¦•à§à¦·à¦¾à¦¯à¦¼ à¦†à¦›à¦¿à¥¤', 'I am looking forward to your reply.'], ['à¦¸à§‡ à¦•à¦¾à¦²à§‡à¦­à¦¦à§à¦°à§‡ à¦†à¦®à¦¾à¦¦à§‡à¦° à¦¬à¦¾à¦¸à¦¾à¦¯à¦¼ à¦†à¦¸à§‡à¥¤', 'He visits us once in a blue moon.'], ['à¦¤à¦¾à¦°à¦¾ à¦à¦–à¦¨ à¦«à§à¦Ÿà¦¬à¦² à¦–à§‡à¦²à¦›à§‡à¥¤', 'They are playing football now.'], ['à¦†à¦®à¦¿ à¦¸à§‡à¦‡ à¦›à§‡à¦²à§‡à¦Ÿà¦¿à¦•à§‡ à¦šà¦¿à¦¨à¦¿ à¦¯à§‡ à¦ªà§à¦°à¦¥à¦® à¦¹à¦¯à¦¼à§‡à¦›à§‡à¥¤', 'I know the boy who stood first.'], ['à¦§à§‚à¦®à¦ªà¦¾à¦¨ à¦¸à§à¦¬à¦¾à¦¸à§à¦¥à§à¦¯à§‡à¦° à¦œà¦¨à§à¦¯ à¦•à§à¦·à¦¤à¦¿à¦•à¦°à¥¤', 'Smoking is harmful to health.']];\n\n/* ðŸ—£ speaking: daily sentences (listen â†’ repeat â†’ mic check) + AI conversation partner */\nconst SPOKEN = [\n['ðŸ‘‹ à¦ªà¦°à¦¿à¦šà¦¯à¦¼ à¦“ à¦¶à§à¦­à§‡à¦šà§à¦›à¦¾', [['Hello! How are you?', 'à¦¹à§à¦¯à¦¾à¦²à§‹! à¦¤à§à¦®à¦¿ à¦•à§‡à¦®à¦¨ à¦†à¦›à§‹?', 'à¦¹à§à¦¯à¦¾à¦²à§‹! à¦¹à¦¾à¦‰ à¦†à¦° à¦‡à¦‰?'], ['I am fine, thank you. And you?', 'à¦†à¦®à¦¿ à¦­à¦¾à¦²à§‹ à¦†à¦›à¦¿, à¦§à¦¨à§à¦¯à¦¬à¦¾à¦¦à¥¤ à¦¤à§à¦®à¦¿?', 'à¦†à¦‡ à¦…à§à¦¯à¦¾à¦® à¦«à¦¾à¦‡à¦¨, à¦¥à§à¦¯à¦¾à¦‚à¦• à¦‡à¦‰à¥¤ à¦…à§à¦¯à¦¾à¦¨à§à¦¡ à¦‡à¦‰?'], ['My name is Rafi.', 'à¦†à¦®à¦¾à¦° à¦¨à¦¾à¦® à¦°à¦¾à¦«à¦¿à¥¤', 'à¦®à¦¾à¦‡ à¦¨à§‡à¦‡à¦® à¦‡à¦œ à¦°à¦¾à¦«à¦¿à¥¤'], ['I read in class ten.', 'à¦†à¦®à¦¿ à¦¦à¦¶à¦® à¦¶à§à¦°à§‡à¦£à¦¿à¦¤à§‡ à¦ªà¦¡à¦¼à¦¿à¥¤', 'à¦†à¦‡ à¦°à¦¿à¦¡ à¦‡à¦¨ à¦•à§à¦²à¦¾à¦¸ à¦Ÿà§‡à¦¨à¥¤'], ['Nice to meet you.', 'à¦¤à§‹à¦®à¦¾à¦° à¦¸à¦¾à¦¥à§‡ à¦¦à§‡à¦–à¦¾ à¦¹à¦¯à¦¼à§‡ à¦­à¦¾à¦²à§‹ à¦²à¦¾à¦—à¦²à¥¤', 'à¦¨à¦¾à¦‡à¦¸ à¦Ÿà§ à¦®à¦¿à¦Ÿ à¦‡à¦‰à¥¤'], ['Where are you from?', 'à¦¤à§à¦®à¦¿ à¦•à§‹à¦¥à¦¾ à¦¥à§‡à¦•à§‡ à¦à¦¸à§‡à¦›?', 'à¦¹à§‹à¦¯à¦¼à§à¦¯à¦¾à¦° à¦†à¦° à¦‡à¦‰ à¦«à§à¦°à¦®?']]],\n['ðŸ« à¦•à§à¦²à¦¾à¦¸à§‡', [['May I come in, sir?', 'à¦¸à§à¦¯à¦¾à¦°, à¦†à¦®à¦¿ à¦•à¦¿ à¦­à§‡à¦¤à¦°à§‡ à¦†à¦¸à¦¤à§‡ à¦ªà¦¾à¦°à¦¿?', 'à¦®à§‡ à¦†à¦‡ à¦•à¦¾à¦® à¦‡à¦¨, à¦¸à§à¦¯à¦¾à¦°?'], ['Could you explain it again, please?', 'à¦¦à¦¯à¦¼à¦¾ à¦•à¦°à§‡ à¦†à¦¬à¦¾à¦° à¦¬à§à¦à¦¿à¦¯à¦¼à§‡ à¦¬à¦²à¦¬à§‡à¦¨?', 'à¦•à§à¦¡ à¦‡à¦‰ à¦à¦•à§à¦¸à¦ªà§à¦²à§‡à¦‡à¦¨ à¦‡à¦Ÿ à¦…à§à¦¯à¦¾à¦—à§‡à¦‡à¦¨, à¦ªà§à¦²à¦¿à¦œ?'], ['I have not understood this part.', 'à¦†à¦®à¦¿ à¦à¦‡ à¦…à¦‚à¦¶à¦Ÿà¦¾ à¦¬à§à¦à¦¿à¦¨à¦¿à¥¤', 'à¦†à¦‡ à¦¹à§à¦¯à¦¾à¦­ à¦¨à¦Ÿ à¦†à¦¨à§à¦¡à¦¾à¦°à¦¸à§à¦Ÿà§à¦¡ à¦¦à¦¿à¦¸ à¦ªà¦¾à¦°à§à¦Ÿà¥¤'], ['Can I borrow your pen?', 'à¦¤à§‹à¦®à¦¾à¦° à¦•à¦²à¦®à¦Ÿà¦¾ à¦à¦•à¦Ÿà§ à¦§à¦¾à¦° à¦¨à¦¿à¦¤à§‡ à¦ªà¦¾à¦°à¦¿?', 'à¦•à§à¦¯à¦¾à¦¨ à¦†à¦‡ à¦¬à¦°à§‹ à¦‡à¦¯à¦¼à§‹à¦° à¦ªà§‡à¦¨?'], ['I am sorry for being late.', 'à¦¦à§‡à¦°à¦¿ à¦•à¦°à¦¾à¦° à¦œà¦¨à§à¦¯ à¦¦à§à¦ƒà¦–à¦¿à¦¤à¥¤', 'à¦†à¦‡ à¦…à§à¦¯à¦¾à¦® à¦¸à¦°à¦¿ à¦«à¦° à¦¬à¦¿à¦‡à¦‚ à¦²à§‡à¦‡à¦Ÿà¥¤']]],\n['ðŸ
 à¦¬à¦¾à¦¡à¦¼à¦¿à¦¤à§‡ à¦“ à¦ªà§à¦°à¦¤à¦¿à¦¦à¦¿à¦¨', [['I get up at six in the morning.', 'à¦†à¦®à¦¿ à¦¸à¦•à¦¾à¦² à¦›à¦¯à¦¼à¦Ÿà¦¾à¦¯à¦¼ à¦˜à§à¦® à¦¥à§‡à¦•à§‡ à¦‰à¦
à¦¿à¥¤', 'à¦†à¦‡ à¦—à§‡à¦Ÿ à¦†à¦ª à¦…à§à¦¯à¦¾à¦Ÿ à¦¸à¦¿à¦•à§à¦¸ à¦‡à¦¨ à¦¦à§à¦¯ à¦®à¦°à§à¦¨à¦¿à¦‚à¥¤'], ['What are you doing now?', 'à¦¤à§à¦®à¦¿ à¦à¦–à¦¨ à¦•à§€ à¦•à¦°à¦›?', 'à¦¹à§‹à¦¯à¦¼à¦¾à¦Ÿ à¦†à¦° à¦‡à¦‰ à¦¡à§à¦¯à¦¼à¦¿à¦‚ à¦¨à¦¾à¦‰?'], ['I am hungry. Let\\'s eat.', 'à¦†à¦®à¦¾à¦° à¦•à§à¦·à§à¦§à¦¾ à¦²à§‡à¦—à§‡à¦›à§‡à¥¤ à¦šà¦²à§‹ à¦–à¦¾à¦‡à¥¤', 'à¦†à¦‡ à¦…à§à¦¯à¦¾à¦® à¦¹à¦¾à¦‚à¦—à§à¦°à¦¿à¥¤ à¦²à§‡à¦Ÿà¦¸ à¦‡à¦Ÿà¥¤'], ['Please turn off the light.', 'à¦¦à¦¯à¦¼à¦¾ à¦•à¦°à§‡ à¦²à¦¾à¦‡à¦Ÿà¦Ÿà¦¾ à¦¬à¦¨à§à¦§ à¦•à¦°à§‹à¥¤', 'à¦ªà§à¦²à¦¿à¦œ à¦Ÿà¦¾à¦°à§à¦¨ à¦…à¦« à¦¦à§à¦¯ à¦²à¦¾à¦‡à¦Ÿà¥¤'], ['I will finish my homework first.', 'à¦†à¦®à¦¿ à¦†à¦—à§‡ à¦¬à¦¾à¦¡à¦¼à¦¿à¦° à¦•à¦¾à¦œ à¦¶à§‡à¦· à¦•à¦°à¦¬à¥¤', 'à¦†à¦‡ à¦‰à¦‡à¦² à¦«à¦¿à¦¨à¦¿à¦¶ à¦®à¦¾à¦‡ à¦¹à§‹à¦®à¦“à¦¯à¦¼à¦¾à¦°à§à¦• à¦«à¦¾à¦°à§à¦¸à§à¦Ÿà¥¤']]],\n['ðŸ›’ à¦¬à¦¾à¦œà¦¾à¦°à§‡ à¦“ à¦¬à¦¾à¦‡à¦°à§‡', [['How much is this?', 'à¦à¦Ÿà¦¾à¦° à¦¦à¦¾à¦® à¦•à¦¤?', 'à¦¹à¦¾à¦‰ à¦®à¦¾à¦š à¦‡à¦œ à¦¦à¦¿à¦¸?'], ['Can you give me a discount?', 'à¦à¦•à¦Ÿà§ à¦•à¦® à¦°à¦¾à¦–à¦¾ à¦¯à¦¾à¦¯à¦¼?', 'à¦•à§à¦¯à¦¾à¦¨ à¦‡à¦‰ à¦—à¦¿à¦­ à¦®à¦¿ à¦† à¦¡à¦¿à¦¸à¦•à¦¾à¦‰à¦¨à§à¦Ÿ?'], ['Excuse me, where is the bus stand?', 'à¦®à¦¾à¦« à¦•à¦°à¦¬à§‡à¦¨, à¦¬à¦¾à¦¸à¦¸à§à¦Ÿà§à¦¯à¦¾à¦¨à§à¦¡ à¦•à§‹à¦¥à¦¾à¦¯à¦¼?', 'à¦à¦•à§à¦¸à¦•à¦¿à¦‰à¦œ à¦®à¦¿, à¦¹à§‹à¦¯à¦¼à§à¦¯à¦¾à¦° à¦‡à¦œ à¦¦à§à¦¯ à¦¬à¦¾à¦¸ à¦¸à§à¦Ÿà§à¦¯à¦¾à¦¨à§à¦¡?'], ['Please go straight and turn left.', 'à¦¸à§‹à¦œà¦¾ à¦—à¦¿à¦¯à¦¼à§‡ à¦¬à¦¾à¦à¦¯à¦¼à§‡ à¦˜à§à¦°à§à¦¨à¥¤', 'à¦ªà§à¦²à¦¿à¦œ à¦—à§‹ à¦¸à§à¦Ÿà§à¦°à§‡à¦‡à¦Ÿ à¦…à§à¦¯à¦¾à¦¨à§à¦¡ à¦Ÿà¦¾à¦°à§à¦¨ à¦²à§‡à¦«à¦Ÿà¥¤'], ['I need some help.', 'à¦†à¦®à¦¾à¦° à¦à¦•à¦Ÿà§ à¦¸à¦¾à¦¹à¦¾à¦¯à§à¦¯ à¦¦à¦°à¦•à¦¾à¦°à¥¤', 'à¦†à¦‡ à¦¨à¦¿à¦¡ à¦¸à¦¾à¦® à¦¹à§‡à¦²à§à¦ªà¥¤']]],\n['ðŸ’¬ à¦®à¦¤ à¦ªà§à¦°à¦•à¦¾à¦¶ à¦“ à¦…à¦¨à§à¦­à§‚à¦¤à¦¿', [['I think you are right.', 'à¦†à¦®à¦¾à¦° à¦®à¦¨à§‡ à¦¹à¦¯à¦¼ à¦¤à§à¦®à¦¿ à¦
à¦¿à¦•à¥¤', 'à¦†à¦‡ à¦¥à¦¿à¦‚à¦• à¦‡à¦‰ à¦†à¦° à¦°à¦¾à¦‡à¦Ÿà¥¤'], ['I don\\'t agree with you.', 'à¦†à¦®à¦¿ à¦¤à§‹à¦®à¦¾à¦° à¦¸à¦¾à¦¥à§‡ à¦à¦•à¦®à¦¤ à¦¨à¦¾à¥¤', 'à¦†à¦‡ à¦¡à§‹à¦¨à§à¦Ÿ à¦…à§à¦¯à¦¾à¦—à§à¦°à¦¿ à¦‰à¦‡à¦¥ à¦‡à¦‰à¥¤'], ['I am really happy today.', 'à¦†à¦®à¦¿ à¦†à¦œ à¦¸à¦¤à§à¦¯à¦¿à¦‡ à¦–à§à¦¶à¦¿à¥¤', 'à¦†à¦‡ à¦…à§à¦¯à¦¾à¦® à¦°à¦¿à¦¯à¦¼à§‡à¦²à¦¿ à¦¹à§à¦¯à¦¾à¦ªà¦¿ à¦Ÿà§à¦¡à§‡à¥¤'], ['Don\\'t worry, everything will be fine.', 'à¦šà¦¿à¦¨à§à¦¤à¦¾ à¦•à§‹à¦°à§‹ à¦¨à¦¾, à¦¸à¦¬ à¦
à¦¿à¦• à¦¹à¦¯à¦¼à§‡ à¦¯à¦¾à¦¬à§‡à¥¤', 'à¦¡à§‹à¦¨à§à¦Ÿ à¦“à¦¯à¦¼à¦¾à¦°à¦¿, à¦à¦­à¦°à¦¿à¦¥à¦¿à¦‚ à¦‰à¦‡à¦² à¦¬à¦¿ à¦«à¦¾à¦‡à¦¨à¥¤'], ['Thank you so much for your help.', 'à¦¤à§‹à¦®à¦¾à¦° à¦¸à¦¾à¦¹à¦¾à¦¯à§à¦¯à§‡à¦° à¦œà¦¨à§à¦¯ à¦…à¦¨à§‡à¦• à¦§à¦¨à§à¦¯à¦¬à¦¾à¦¦à¥¤', 'à¦¥à§à¦¯à¦¾à¦‚à¦• à¦‡à¦‰ à¦¸à§‹ à¦®à¦¾à¦š à¦«à¦° à¦‡à¦¯à¦¼à§‹à¦° à¦¹à§‡à¦²à§à¦ªà¥¤']]]\n];\nconst TALK_TOPICS = ['Introduce yourself', 'Your school and studies', 'Your family', 'Shopping at a market', 'At the doctor', 'Your hobby and favourite game', 'A job/university interview', 'Planning a trip'];\nfunction micCheck(target, onDone, btn) {\nconst SR = window.SpeechRecognition || window.webkitSpeechRecognition;\nif (!SR) { toast('à¦à¦‡ à¦¬à§à¦°à¦¾à¦‰à¦œà¦¾à¦°à§‡ à¦®à¦¾à¦‡à¦• à¦¦à¦¿à¦¯à¦¼à§‡ à¦šà§‡à¦• à¦•à¦°à¦¾ à¦¯à¦¾à¦¯à¦¼ à¦¨à¦¾à¥¤ Chrome à¦¬à§à¦¯à¦¬à¦¹à¦¾à¦° à¦•à¦°à§‹à¥¤'); return; }\nconst r = new SR(); r.lang = 'en-US'; r.interimResults = false; r.maxAlternatives = 3;\nconst old = btn ? btn.textContent : ''; if (btn) { btn.disabled = true; btn.textContent = 'ðŸŽ™ à¦¬à¦²à§‹â€¦'; }\nr.onresult = ev => {\nconst heard = [...ev.results[0]].map(a => a.transcript.trim()), norm = s => s.toLowerCase().replace(/[^a-z' ]/g, ' ').split(/\\s+/).filter(Boolean);\nconst want = norm(target); let best = 0, said = heard[0] || '';\nheard.forEach(h => { const got = norm(h); const hit = want.filter(w => got.includes(w)).length; const sc = want.length ? Math.round(hit * 100 / want.length) : 0; if (sc > best) { best = sc; said = h; } });\nonDone(best, said);\n};\nr.onerror = () => toast('à¦®à¦¾à¦‡à¦•à§à¦°à§‹à¦«à§‹à¦¨ à¦šà¦¾à¦²à§ à¦•à¦°à¦¾ à¦¯à¦¾à¦¯à¦¼à¦¨à¦¿ (Allow à¦¦à¦¿à¦¤à§‡ à¦¹à¦¬à§‡)');\nr.onend = () => { if (btn) { btn.disabled = false; btn.textContent = old; } };\ntry { r.start(); } catch (e) { if (btn) { btn.disabled = false; btn.textContent = old; } }\n}\nfunction speakPane(P) {\nconst ok = store.get('spOk', {});\nlet g = store.get('spG', 0) % SPOKEN.length;\nconst total = SPOKEN.reduce((a, [, l]) => a + l.length, 0), mastered = Object.keys(ok).length;\nP.innerHTML = '<div class=\"card\"><div class=\"row\" style=\"justify-content:space-between\"><h3>ðŸ—£ à¦ªà§à¦°à¦¤à¦¿à¦¦à¦¿à¦¨à§‡à¦° English à¦¬à¦¾à¦•à§à¦¯</h3><span class=\"small\">à¦†à¦¯à¦¼à¦¤à§à¦¤: <b>' + mastered + '</b> / ' + total + '</span></div><p class=\"small mute\" style=\"margin:4px 0 10px\">à§§) ðŸ”Š à¦¶à§‹à¦¨à§‹ â†’ à§¨) à¦‰à¦šà§à¦šà¦¾à¦°à¦£ à¦¦à§‡à¦–à§‡ à¦œà§‹à¦°à§‡ à¦¬à¦²à§‹ â†’ à§©) ðŸŽ¤ à¦šà§‡à¦ªà§‡ à¦¬à¦²à§‹, à§®à§¦% à¦®à¦¿à¦²à¦²à§‡ âœ“ à¦ªà¦¾à¦¬à§‡à¥¤</p>' +\n'<div class=\"row\" style=\"gap:6px;margin-bottom:10px\">' + SPOKEN.map(([n], i) => '<button class=\"subc' + (i === g ? ' on' : '') + '\" data-sg=\"' + i + '\">' + n + '</button>').join('') + '</div>' +\n'<ol class=\"lines\">' + SPOKEN[g][1].map(([en, bn, pr], i) => { const k = g + '_' + i; return '<li' + (ok[k] ? ' class=\"mast\"' : '') + '><div class=\"en\">' + (ok[k] ? 'âœ… ' : '') + esc(en) + ' <button class=\"say\" data-say=\"' + esc(en) + '\" aria-label=\"Listen\">ðŸ”Š</button><button class=\"say\" data-say=\"' + esc(en) + '\" data-slow=\"1\" aria-label=\"Slow\">ðŸ¢</button><button class=\"say\" data-mic=\"' + i + '\" aria-label=\"Speak\">ðŸŽ¤</button></div><div class=\"pr\">ðŸ—£ ' + esc(pr) + '</div><div class=\"bn\">' + esc(bn) + '</div><div class=\"small\" id=\"sm' + i + '\"></div></li>'; }).join('') + '</ol></div>' +\n(SITE.aiOn && F().aiChat ? '<div class=\"card\" style=\"margin-top:18px\"><h3>ðŸ¤– AI à¦à¦° à¦¸à¦¾à¦¥à§‡ English à¦ à¦•à¦¥à¦¾ à¦¬à¦²à§‹</h3><p class=\"small mute\" style=\"margin:4px 0 10px\">à¦à¦•à¦Ÿà¦¾ à¦¬à¦¿à¦·à¦¯à¦¼ à¦¬à¦¾à¦›à¦¾à¦‡ à¦•à¦°à§‹à¥¤ AI à¦¸à¦¹à¦œ English à¦ à¦•à¦¥à¦¾ à¦¬à¦²à¦¬à§‡, à¦¸à¦¾à¦¥à§‡ à¦¬à¦¾à¦‚à¦²à¦¾ à¦…à¦°à§à¦¥ à¦¦à§‡à¦¬à§‡ à¦†à¦° à¦¤à§‹à¦®à¦¾à¦° à¦­à§à¦² à¦
à¦¿à¦• à¦•à¦°à§‡ à¦¦à§‡à¦¬à§‡à¥¤ à¦²à¦¿à¦–à§‡ à¦¬à¦¾ ðŸŽ¤ à¦¬à¦²à§‡ à¦‰à¦¤à§à¦¤à¦° à¦¦à¦¾à¦“à¥¤</p><select id=\"tTopic\">' + TALK_TOPICS.map(t => '<option>' + esc(t) + '</option>').join('') + '</select>' +\n'<div class=\"chat-log talk\" id=\"tLog\"></div><div class=\"chat-in\"><textarea id=\"tIn\" rows=\"2\" placeholder=\"English à¦ à¦²à§‡à¦–à§‹â€¦ (à¦¯à§‡à¦®à¦¨: My name is Rafi.)\"></textarea><button class=\"btn ghost\" id=\"tMic\" type=\"button\" aria-label=\"Speak\">ðŸŽ¤</button><button class=\"btn\" id=\"tSend\" type=\"button\">à¦ªà¦¾à¦
à¦¾à¦“ âž¤</button></div><div class=\"row\" style=\"margin-top:8px;justify-content:space-between\"><label class=\"switch small\"><input type=\"checkbox\" id=\"tVoice\" checked> AI à¦à¦° à¦‰à¦¤à§à¦¤à¦° à¦œà§‹à¦°à§‡ à¦ªà¦¡à¦¼à§‡ à¦¶à§‹à¦¨à¦¾à¦“</label><button class=\"btn sm ghost\" id=\"tNew\">à¦¨à¦¤à§à¦¨ à¦•à¦¥à¦¾ à¦¶à§à¦°à§</button></div></div>' : '');\nP.querySelectorAll('[data-sg]').forEach(b => b.onclick = () => { store.set('spG', +b.dataset.sg); speakPane(P); });\nP.querySelectorAll('[data-mic]').forEach(b => b.onclick = e => {\ne.stopPropagation(); const i = +b.dataset.mic, [en] = SPOKEN[g][1][i];\nmicCheck(en, (sc, said) => {\nconst el = document.getElementById('sm' + i);\nel.innerHTML = sc >= 80 ? '<span style=\"color:var(--ok);font-weight:700\">âœ… à¦¦à¦¾à¦°à§à¦£! ' + sc + '% à¦®à¦¿à¦²à§‡à¦›à§‡à¥¤</span>' : '<span style=\"color:var(--bad)\">ðŸ¤” ' + sc + '% à¦®à¦¿à¦²à§‡à¦›à§‡à¥¤ à¦¶à§à¦¨à¦²à¦¾à¦®: \"' + esc(said) + '\"à¥¤ à¦†à¦°à§‡à¦•à¦¬à¦¾à¦° ðŸ”Š à¦¶à§à¦¨à§‡ à¦¬à¦²à§‹à¥¤</span>';\nif (sc >= 80) { const o = store.get('spOk', {}); o[g + '_' + i] = 1; store.set('spOk', o); markStudied(); setTimeout(() => speakPane(P), 1200); }\n}, b);\n});\nconst log = document.getElementById('tLog'); if (!log) return;\nlet talk = store.get('talk', { topic: TALK_TOPICS[0], hist: [] });\ndocument.getElementById('tTopic').value = talk.topic;\nconst draw = busy => { log.innerHTML = (talk.hist.length ? '' : '<div class=\"chat-hi\"><div class=\"bot-av\">' + aiIcon('md') + '</div><div><b>Hi! Let\\'s talk about \"' + esc(talk.topic) + '\".</b><p class=\"mute small\" style=\"margin:4px 0 0\">\"à¦ªà¦¾à¦
à¦¾à¦“\" à¦šà¦¾à¦ªà¦²à§‡ AI à¦¶à§à¦°à§ à¦•à¦°à¦¬à§‡, à¦…à¦¥à¦¬à¦¾ à¦¤à§à¦®à¦¿à¦‡ à¦ªà§à¦°à¦¥à¦®à§‡ à¦•à¦¿à¦›à§ à¦²à§‡à¦–à§‹à¥¤</p></div></div>') + talk.hist.map(h => '<div class=\"msg ' + (h.role === 'user' ? 'me' : 'bot') + '\">' + (h.role === 'user' ? esc(h.text) : mdLite(h.text)) + '</div>').join('') + (busy ? '<div class=\"msg bot typing\"><i></i><i></i><i></i></div>' : ''); log.scrollTop = log.scrollHeight; };\nconst sys = t => 'You are my friendly English speaking partner. I am a Bangladeshi student and my English is weak. Topic: ' + t + '. Rules: reply in 1-2 very short, simple English sentences and then ask me one simple question. ' +\n'On the next line write the Bangla meaning in brackets. If my last message had English mistakes, add a last line starting with \"âœï¸ Correction:\" giving the correct sentence and a very short reason in Bangla. Never write long paragraphs.';\nconst send = async text => {\ntext = String(text || '').trim(); const me = getMe();\nconst first = !talk.hist.length;\nconst q = first ? sys(talk.topic) + (text ? '\\nMy first message: ' + text : '\\nPlease start the conversation.') : text;\nif (!first && !text) return toast('à¦†à¦—à§‡ à¦•à¦¿à¦›à§ à¦²à§‡à¦–à§‹ à¦¬à¦¾ à¦¬à¦²à§‹');\nif (text) talk.hist.push({ role: 'user', text }); document.getElementById('tIn').value = ''; draw(true);\ntry {\nconst history = first ? [] : [{ role: 'user', text: sys(talk.topic) }, { role: 'model', text: 'OK! Let\\'s talk.' }].concat(talk.hist.slice(-6, -1).map(h => ({ role: h.role, text: h.text })));\nconst a = await api('askAI', q, history, me.roll || '', me.token || '', 'short');\ntalk.hist.push({ role: 'model', text: a }); store.set('talk', talk); draw(false); markStudied();\nif (document.getElementById('tVoice').checked) speak(a.split('\\n')[0].replace(/[*_]/g, ''), 0.9);\n} catch (er) { talk.hist.push({ role: 'model', text: 'âš
 ' + er.message }); draw(false); }\n};\ndocument.getElementById('tSend').onclick = () => send(document.getElementById('tIn').value);\ndocument.getElementById('tIn').onkeydown = e => { if (e.key === 'Enter' && !e.shiftKey && window.innerWidth > 700) { e.preventDefault(); send(e.target.value); } };\ndocument.getElementById('tTopic').onchange = e => { talk = { topic: e.target.value, hist: [] }; store.set('talk', talk); draw(false); };\ndocument.getElementById('tNew').onclick = () => { talk = { topic: document.getElementById('tTopic').value, hist: [] }; store.set('talk', talk); draw(false); };\ndocument.getElementById('tMic').onclick = e => {\nconst SR = window.SpeechRecognition || window.webkitSpeechRecognition; if (!SR) return toast('à¦à¦‡ à¦¬à§à¦°à¦¾à¦‰à¦œà¦¾à¦°à§‡ à¦®à¦¾à¦‡à¦• à¦•à¦¾à¦œ à¦•à¦°à§‡ à¦¨à¦¾à¥¤ à¦²à¦¿à¦–à§‡ à¦ªà¦¾à¦
à¦¾à¦“à¥¤');\nconst r = new SR(); r.lang = 'en-US'; const b = e.currentTarget; b.textContent = 'ðŸŽ™';\nr.onresult = ev => { document.getElementById('tIn').value = ev.results[0][0].transcript; };\nr.onend = () => { b.textContent = 'ðŸŽ¤'; const v = document.getElementById('tIn').value.trim(); if (v) send(v); };\nr.onerror = () => toast('à¦®à¦¾à¦‡à¦•à§à¦°à§‹à¦«à§‹à¦¨ à¦šà¦¾à¦²à§ à¦•à¦°à¦¾ à¦¯à¦¾à¦¯à¦¼à¦¨à¦¿');\ntry { r.start(); } catch (er) {}\n};\ndraw(false);\n}\n\n/* ================= ENGLISH CORNER v2: path, grammar, reader, writing, pronunciation, words ================= */\nlet engTab = 'gbook';\nconst gDone = () => store.get('gdone', {}); // topic id â†’ best % in practice\nconst gPassed = id => (gDone()[id] || 0) >= 70;\nfunction setGScore(id, p) { const d = gDone(); d[id] = Math.max(d[id] || 0, p); store.set('gdone', d); }\nasync function englishPage(opts) {\nstopTimer(); await siteReady; paintNav('english');\nif (!F().engOn) { slimHero(); app.innerHTML = '<div class=\"lift card empty\">English à¦¸à§‡à¦•à¦¶à¦¨ à¦à¦–à¦¨ à¦¬à¦¨à§à¦§à¥¤</div>'; return; }\nhero('ðŸ‡¬ðŸ‡§ English à¦¶à¦¿à¦–à¦¿', 'à¦¶à§à¦°à§ à¦¥à§‡à¦•à§‡ Advanced à¦ªà¦°à§à¦¯à¦¨à§à¦¤ à¦§à¦¾à¦ªà§‡ à¦§à¦¾à¦ªà§‡ Grammar, à¦¯à§‡à¦•à§‹à¦¨à§‹ English à¦²à§‡à¦–à¦¾ à¦²à¦¾à¦‡à¦¨ à¦§à¦°à§‡ à¦¬à¦¾à¦‚à¦²à¦¾ à¦…à¦°à§à¦¥ à¦†à¦° à¦‰à¦šà§à¦šà¦¾à¦°à¦£à¦¸à¦¹ à¦ªà¦¡à¦¼à¦¾, à¦²à§‡à¦–à¦¾à¦° à¦ªà§à¦°à§à¦¯à¦¾à¦•à¦Ÿà¦¿à¦¸ à¦†à¦° AI à¦à¦° à¦«à¦¿à¦¡à¦¬à§à¦¯à¦¾à¦•à¥¤', false);\nconst passed = GRAM.filter(g => gPassed(g.id)).length, pct = Math.round(passed * 100 / GRAM.length);\nconst w = VOCAB[Math.floor(Date.now() / 86400000) % VOCAB.length];\napp.innerHTML = '<div class=\"lift paper\"><div class=\"eng-top\"><div class=\"card engprog\"><div class=\"ring\">' + ringSvg(pct, 'var(--teal2)') + '<b><span>' + pct + '%</span></b></div><div><b>à¦¤à§‹à¦®à¦¾à¦° English à¦¯à¦¾à¦¤à§à¦°à¦¾</b><div class=\"small mute\">' + passed + ' / ' + GRAM.length + ' à¦Ÿà¦¾ Grammar à¦Ÿà¦ªà¦¿à¦• à¦ªà¦¾à¦¸ Â· à¦²à§‡à¦–à¦¾ à¦ªà§à¦°à§à¦¯à¦¾à¦•à¦Ÿà¦¿à¦¸ ' + store.get('wHist', []).length + ' à¦¬à¦¾à¦°</div></div></div>' +\n'<div class=\"card wotd\"><span class=\"small mute\">ðŸ“Œ à¦†à¦œà¦•à§‡à¦° à¦¶à¦¬à§à¦¦</span><div class=\"row\" style=\"gap:6px;align-items:baseline\"><h3 style=\"margin:2px 0\">' + esc(w[0]) + '</h3><button class=\"say\" data-say=\"' + esc(w[0]) + '\" aria-label=\"Listen\">ðŸ”Š</button></div><b>' + esc(w[1]) + '</b><div class=\"small mute\"><i>' + esc(w[2]) + '</i></div></div></div>' +\n'<div class=\"tabs etabs\"></div><div id=\"ePane\"></div></div>';\nconst PANES = { gbook: gbookPane, book: bookPane, daily: dailyPane, path: pathPane, words: wordsPane, listen: listenPane, speak: speakPane, grammar: grammarPane, reader: readerPane, write: writePane, pron: pronPane, vocab: vocabPane };\nconst GB_ICONS = ['ðŸ“—', 'ðŸ“˜', 'ðŸ“™', 'ðŸ“•', 'ðŸ““', 'ðŸ“”'];\n// one grammar tab per book (each its own section) when the teacher has added more than one book; otherwise a single tab\nconst engTabs = () => {\nconst bks = gbBookList();\nconst g = bks.length > 1 ? bks.map((b, i) => ['gbook:' + b, GB_ICONS[i % GB_ICONS.length] + ' ' + (b.length > 20 ? b.slice(0, 19) + 'â€¦' : b)]) : [['gbook', 'ðŸ“— Grammar à¦¬à¦‡ (à¦Ÿà¦ªà¦¿à¦• à¦§à¦°à§‡)']];\nreturn g.concat([['daily', 'ðŸ“… à¦†à¦œà¦•à§‡à¦° à¦…à¦¨à§à¦¶à§€à¦²à¦¨'], ['path', 'ðŸ—º à¦¶à§‡à¦–à¦¾à¦° à¦ªà¦¥'], ['words', 'ðŸ”¤ à¦¶à¦¬à§à¦¦ à¦¶à¦¿à¦–à¦¿'], ['grammar', 'ðŸ“˜ Grammar'], ['listen', 'ðŸŽ§ à¦¶à§à¦¨à§‡ à¦²à§‡à¦–à§‹'], ['speak', 'ðŸ—£ à¦¬à¦²à¦¾ à¦¶à¦¿à¦–à¦¿'], ['reader', 'ðŸ“– à¦ªà¦¡à¦¼à§‹ à¦“ à¦¬à§à¦à§‹'], ['book', 'ðŸ“š à¦¬à¦‡ à¦ªà¦¡à¦¼à¦¿'], ['write', 'âœï¸ à¦²à§‡à¦–à¦¾ à¦ªà§à¦°à§à¦¯à¦¾à¦•à¦Ÿà¦¿à¦¸'], ['pron', 'ðŸ”Š à¦‰à¦šà§à¦šà¦¾à¦°à¦£'], ['vocab', 'â­ à¦•à¦
à¦¿à¦¨ à¦¶à¦¬à§à¦¦']]);\n};\nconst paneKey = k => { const i = k.indexOf(':'); return i < 0 ? k : k.slice(0, i); };\nconst paneBook = k => { const i = k.indexOf(':'); return i < 0 ? null : k.slice(i + 1); };\nconst callPane = (k, P) => (PANES[paneKey(k)] || dailyPane)(P, paneBook(k));\nfunction paintTabs() {\nconst bar = document.querySelector('.etabs'); if (!bar) return;\nconst tabs = engTabs();\nif (!tabs.some(([k]) => k === engTab)) engTab = tabs[0][0]; // selected book gone â†’ first tab\nbar.innerHTML = tabs.map(([k, l]) => '<button class=\"tab' + (engTab === k ? ' on' : '') + '\" data-et=\"' + k + '\">' + l + '</button>').join('');\nbar.querySelectorAll('[data-et]').forEach(b => b.onclick = () => {\nengTab = b.dataset.et; try { speechSynthesis.cancel(); } catch (e) {}\nbar.querySelectorAll('[data-et]').forEach(x => x.classList.toggle('on', x === b));\nconst old = document.getElementById('ePane'), np = old.cloneNode(false); old.replaceWith(np);\ncallPane(engTab, np); const top = document.querySelector('.etabs'); if (top && top.getBoundingClientRect().top < 0) top.scrollIntoView({ block: 'start' });\n});\n}\npaintTabs();\napp.onclick = e => { const s = e.target.closest('[data-say]'); if (s) { e.stopPropagation(); speak(s.dataset.say, s.dataset.slow ? 0.55 : undefined); } };\nconst P = document.getElementById('ePane');\nif (opts && opts.topic) return topicView(P, opts.topic);\ncallPane(engTab, P);\n// books not known yet, or the teacher just added one â†’ refresh the tab bar in place without disturbing the open pane\nconst before = gbBookList().length;\ngkList().then(() => {\nif (gbBookList().length === before) return;\nconst wasGbook = paneKey(engTab) === 'gbook';\npaintTabs();\nif (wasGbook) { const np = document.getElementById('ePane'); if (np) { const f = np.cloneNode(false); np.replaceWith(f); callPane(engTab, f); } }\n}).catch(() => {});\nwindow.scrollTo(0, 0);\n}\n\n/* ================= English v5: daily practice, spaced-repetition words, listening, translation, level test ================= */\nconst WORDS = ('Water|à¦ªà¦¾à¦¨à¦¿|à¦“à¦¯à¦¼à¦¾à¦Ÿà¦¾à¦°;Food|à¦–à¦¾à¦¬à¦¾à¦°|à¦«à§à¦¡;Rice|à¦­à¦¾à¦¤|à¦°à¦¾à¦‡à¦¸;Fish|à¦®à¦¾à¦›|à¦«à¦¿à¦¶;Egg|à¦¡à¦¿à¦®|à¦à¦—;Milk|à¦¦à§à¦§|à¦®à¦¿à¦²à§à¦•;Bread|à¦°à§à¦Ÿà¦¿|à¦¬à§à¦°à§‡à¦¡;Fruit|à¦«à¦²|à¦«à§à¦°à§à¦Ÿ;Vegetable|à¦¸à¦¬à¦œà¦¿|à¦­à§‡à¦œà¦¿à¦Ÿà§‡à¦¬à¦²;Salt|à¦²à¦¬à¦£|à¦¸à¦²à§à¦Ÿ;' +\n'Mother|à¦®à¦¾|à¦®à¦¾à¦¦à¦¾à¦°;Father|à¦¬à¦¾à¦¬à¦¾|à¦«à¦¾à¦¦à¦¾à¦°;Brother|à¦­à¦¾à¦‡|à¦¬à§à¦°à¦¾à¦¦à¦¾à¦°;Sister|à¦¬à§‹à¦¨|à¦¸à¦¿à¦¸à§à¦Ÿà¦¾à¦°;Friend|à¦¬à¦¨à§à¦§à§|à¦«à§à¦°à§‡à¦¨à§à¦¡;Family|à¦ªà¦°à¦¿à¦¬à¦¾à¦°|à¦«à§à¦¯à¦¾à¦®à¦¿à¦²à¦¿;Child|à¦¶à¦¿à¦¶à§|à¦šà¦¾à¦‡à¦²à§à¦¡;Neighbour|à¦ªà§à¦°à¦¤à¦¿à¦¬à§‡à¦¶à§€|à¦¨à§‡à¦‡à¦¬à¦¾à¦°;Guest|à¦…à¦¤à¦¿à¦¥à¦¿|à¦—à§‡à¦¸à§à¦Ÿ;Teacher|à¦¶à¦¿à¦•à§à¦·à¦•|à¦Ÿà¦¿à¦šà¦¾à¦°;' +\n'School|à¦¬à¦¿à¦¦à§à¦¯à¦¾à¦²à¦¯à¦¼|à¦¸à§à¦•à§à¦²;Book|à¦¬à¦‡|à¦¬à§à¦•;Pen|à¦•à¦²à¦®|à¦ªà§‡à¦¨;Paper|à¦•à¦¾à¦—à¦œ|à¦ªà§‡à¦ªà¦¾à¦°;Lesson|à¦ªà¦¾à¦
|à¦²à§‡à¦¸à¦¨;Question|à¦ªà§à¦°à¦¶à§à¦¨|à¦•à§‹à¦¯à¦¼à§‡à¦¶à§à¦šà¦¨;Answer|à¦‰à¦¤à§à¦¤à¦°|à¦†à¦¨à¦¸à¦¾à¦°;Exam|à¦ªà¦°à§€à¦•à§à¦·à¦¾|à¦à¦—à¦œà¦¾à¦®;Result|à¦«à¦²à¦¾à¦«à¦²|à¦°à§‡à¦œà¦¾à¦²à§à¦Ÿ;Homework|à¦¬à¦¾à¦¡à¦¼à¦¿à¦° à¦•à¦¾à¦œ|à¦¹à§‹à¦®à¦“à¦¯à¦¼à¦¾à¦°à§à¦•;' +\n'House|à¦¬à¦¾à¦¡à¦¼à¦¿|à¦¹à¦¾à¦‰à¦¸;Room|à¦˜à¦°|à¦°à§à¦®;Door|à¦¦à¦°à¦œà¦¾|à¦¡à§‹à¦°;Window|à¦œà¦¾à¦¨à¦¾à¦²à¦¾|à¦‰à¦‡à¦¨à§à¦¡à§‹;Road|à¦°à¦¾à¦¸à§à¦¤à¦¾|à¦°à§‹à¦¡;Village|à¦—à§à¦°à¦¾à¦®|à¦­à¦¿à¦²à§‡à¦œ;City|à¦¶à¦¹à¦°|à¦¸à¦¿à¦Ÿà¦¿;Market|à¦¬à¦¾à¦œà¦¾à¦°|à¦®à¦¾à¦°à§à¦•à§‡à¦Ÿ;River|à¦¨à¦¦à§€|à¦°à¦¿à¦­à¦¾à¦°;Tree|à¦—à¦¾à¦›|à¦Ÿà§à¦°à¦¿;' +\n'Sun|à¦¸à§‚à¦°à§à¦¯|à¦¸à¦¾à¦¨;Moon|à¦šà¦¾à¦à¦¦|à¦®à§à¦¨;Sky|à¦†à¦•à¦¾à¦¶|à¦¸à§à¦•à¦¾à¦‡;Rain|à¦¬à§ƒà¦·à§à¦Ÿà¦¿|à¦°à§‡à¦‡à¦¨;Wind|à¦¬à¦¾à¦¤à¦¾à¦¸|à¦‰à¦‡à¦¨à§à¦¡;Morning|à¦¸à¦•à¦¾à¦²|à¦®à¦°à§à¦¨à¦¿à¦‚;Evening|à¦¸à¦¨à§à¦§à§à¦¯à¦¾|à¦‡à¦­à¦¨à¦¿à¦‚;Night|à¦°à¦¾à¦¤|à¦¨à¦¾à¦‡à¦Ÿ;Today|à¦†à¦œ|à¦Ÿà§à¦¡à§‡;Tomorrow|à¦†à¦—à¦¾à¦®à§€à¦•à¦¾à¦²|à¦Ÿà§à¦®à¦°à§‹;' +\n'Yesterday|à¦—à¦¤à¦•à¦¾à¦²|à¦‡à¦¯à¦¼à§‡à¦¸à§à¦Ÿà¦¾à¦°à¦¡à§‡;Week|à¦¸à¦ªà§à¦¤à¦¾à¦¹|à¦‰à¦‡à¦•;Month|à¦®à¦¾à¦¸|à¦®à¦¾à¦¨à§à¦¥;Year|à¦¬à¦›à¦°|à¦‡à¦¯à¦¼à¦¾à¦°;Time|à¦¸à¦®à¦¯à¦¼|à¦Ÿà¦¾à¦‡à¦®;Money|à¦Ÿà¦¾à¦•à¦¾|à¦®à¦¾à¦¨à¦¿;Work|à¦•à¦¾à¦œ|à¦“à¦¯à¦¼à¦¾à¦°à§à¦•;Health|à¦¸à§à¦¬à¦¾à¦¸à§à¦¥à§à¦¯|à¦¹à§‡à¦²à¦¥;Doctor|à¦¡à¦¾à¦•à§à¦¤à¦¾à¦°|à¦¡à¦•à§à¦Ÿà¦°;Medicine|à¦“à¦·à§à¦§|à¦®à§‡à¦¡à¦¿à¦¸à¦¿à¦¨;' +\n'Go|à¦¯à¦¾à¦“à¦¯à¦¼à¦¾|à¦—à§‹;Come|à¦†à¦¸à¦¾|à¦•à¦¾à¦®;Eat|à¦–à¦¾à¦“à¦¯à¦¼à¦¾|à¦‡à¦Ÿ;Drink|à¦ªà¦¾à¦¨ à¦•à¦°à¦¾|à¦¡à§à¦°à¦¿à¦‚à¦•;Sleep|à¦˜à§à¦®à¦¾à¦¨à§‹|à¦¸à§à¦²à¦¿à¦ª;Read|à¦ªà¦¡à¦¼à¦¾|à¦°à¦¿à¦¡;Write|à¦²à§‡à¦–à¦¾|à¦°à¦¾à¦‡à¦Ÿ;Speak|à¦¬à¦²à¦¾|à¦¸à§à¦ªà¦¿à¦•;Listen|à¦¶à§‹à¦¨à¦¾|à¦²à¦¿à¦¸à§‡à¦¨;See|à¦¦à§‡à¦–à¦¾|à¦¸à¦¿;' +\n'Give|à¦¦à§‡à¦“à¦¯à¦¼à¦¾|à¦—à¦¿à¦­;Take|à¦¨à§‡à¦“à¦¯à¦¼à¦¾|à¦Ÿà§‡à¦•;Buy|à¦•à§‡à¦¨à¦¾|à¦¬à¦¾à¦‡;Sell|à¦¬à¦¿à¦•à§à¦°à¦¿ à¦•à¦°à¦¾|à¦¸à§‡à¦²;Open|à¦–à§‹à¦²à¦¾|à¦“à¦ªà§‡à¦¨;Close|à¦¬à¦¨à§à¦§ à¦•à¦°à¦¾|à¦•à§à¦²à§‹à¦œ;Help|à¦¸à¦¾à¦¹à¦¾à¦¯à§à¦¯ à¦•à¦°à¦¾|à¦¹à§‡à¦²à§à¦ª;Learn|à¦¶à§‡à¦–à¦¾|à¦²à¦¾à¦°à§à¦¨;Teach|à¦¶à§‡à¦–à¦¾à¦¨à§‹|à¦Ÿà¦¿à¦š;Understand|à¦¬à§‹à¦à¦¾|à¦†à¦¨à§à¦¡à¦¾à¦°à¦¸à§à¦Ÿà§à¦¯à¦¾à¦¨à§à¦¡;' +\n'Think|à¦šà¦¿à¦¨à§à¦¤à¦¾ à¦•à¦°à¦¾|à¦¥à¦¿à¦‚à¦•;Know|à¦œà¦¾à¦¨à¦¾|à¦¨à§‹;Want|à¦šà¦¾à¦“à¦¯à¦¼à¦¾|à¦“à¦¯à¦¼à¦¾à¦¨à§à¦Ÿ;Need|à¦ªà§à¦°à¦¯à¦¼à§‹à¦œà¦¨ à¦¹à¦“à¦¯à¦¼à¦¾|à¦¨à¦¿à¦¡;Try|à¦šà§‡à¦·à§à¦Ÿà¦¾ à¦•à¦°à¦¾|à¦Ÿà§à¦°à¦¾à¦‡;Start|à¦¶à§à¦°à§ à¦•à¦°à¦¾|à¦¸à§à¦Ÿà¦¾à¦°à§à¦Ÿ;Finish|à¦¶à§‡à¦· à¦•à¦°à¦¾|à¦«à¦¿à¦¨à¦¿à¦¶;Wait|à¦…à¦ªà§‡à¦•à§à¦·à¦¾ à¦•à¦°à¦¾|à¦“à¦¯à¦¼à§‡à¦Ÿ;Play|à¦–à§‡à¦²à¦¾|à¦ªà§à¦²à§‡;Walk|à¦¹à¦¾à¦à¦Ÿà¦¾|à¦“à¦¯à¦¼à¦¾à¦•;' +\n'Run|à¦¦à§Œà¦¡à¦¼à¦¾à¦¨à§‹|à¦°à¦¾à¦¨;Sit|à¦¬à¦¸à¦¾|à¦¸à¦¿à¦Ÿ;Stand|à¦¦à¦¾à¦à¦¡à¦¼à¦¾à¦¨à§‹|à¦¸à§à¦Ÿà§à¦¯à¦¾à¦¨à§à¦¡;Call|à¦¡à¦¾à¦•à¦¾|à¦•à¦²;Ask|à¦œà¦¿à¦œà§à¦žà§‡à¦¸ à¦•à¦°à¦¾|à¦†à¦¸à§à¦•;Tell|à¦¬à¦²à¦¾ (à¦•à¦¾à¦‰à¦•à§‡)|à¦Ÿà§‡à¦²;Bring|à¦†à¦¨à¦¾|à¦¬à§à¦°à¦¿à¦‚;Carry|à¦¬à¦¹à¦¨ à¦•à¦°à¦¾|à¦•à§à¦¯à¦¾à¦°à¦¿;Forget|à¦­à§à¦²à§‡ à¦¯à¦¾à¦“à¦¯à¦¼à¦¾|à¦«à¦°à¦—à§‡à¦Ÿ;Remember|à¦®à¦¨à§‡ à¦°à¦¾à¦–à¦¾|à¦°à¦¿à¦®à§‡à¦®à§à¦¬à¦¾à¦°;' +\n'Good|à¦­à¦¾à¦²à§‹|à¦—à§à¦¡;Bad|à¦–à¦¾à¦°à¦¾à¦ª|à¦¬à§à¦¯à¦¾à¦¡;Big|à¦¬à¦¡à¦¼|à¦¬à¦¿à¦—;Small|à¦›à§‹à¦Ÿ|à¦¸à§à¦®à¦²;Hot|à¦—à¦°à¦®|à¦¹à¦Ÿ;Cold|à¦
à¦¾à¦¨à§à¦¡à¦¾|à¦•à§‹à¦²à§à¦¡;New|à¦¨à¦¤à§à¦¨|à¦¨à¦¿à¦‰;Old|à¦ªà§à¦°à¦¨à§‹|à¦“à¦²à§à¦¡;Happy|à¦–à§à¦¶à¦¿|à¦¹à§à¦¯à¦¾à¦ªà¦¿;Sad|à¦¦à§à¦ƒà¦–à§€|à¦¸à§à¦¯à¦¾à¦¡;' +\n'Easy|à¦¸à¦¹à¦œ|à¦‡à¦œà¦¿;Difficult|à¦•à¦
à¦¿à¦¨|à¦¡à¦¿à¦«à¦¿à¦•à¦¾à¦²à§à¦Ÿ;Fast|à¦¦à§à¦°à§à¦¤|à¦«à¦¾à¦¸à§à¦Ÿ;Slow|à¦§à§€à¦°|à¦¸à§à¦²à§‹;Clean|à¦ªà¦°à¦¿à¦·à§à¦•à¦¾à¦°|à¦•à§à¦²à¦¿à¦¨;Dirty|à¦¨à§‹à¦‚à¦°à¦¾|à¦¡à¦¾à¦°à§à¦Ÿà¦¿;Rich|à¦§à¦¨à§€|à¦°à¦¿à¦š;Poor|à¦—à¦°à¦¿à¦¬|à¦ªà§à¦“à¦°;Beautiful|à¦¸à§à¦¨à§à¦¦à¦°|à¦¬à¦¿à¦‰à¦Ÿà¦¿à¦«à§à¦²;Strong|à¦¶à¦•à§à¦¤à¦¿à¦¶à¦¾à¦²à§€|à¦¸à§à¦Ÿà§à¦°à¦‚;' +\n'Weak|à¦¦à§à¦°à§à¦¬à¦²|à¦‰à¦‡à¦•;Honest|à¦¸à§Ž|à¦…à¦¨à§‡à¦¸à§à¦Ÿ;Kind|à¦¦à¦¯à¦¼à¦¾à¦²à§|à¦•à¦¾à¦‡à¦¨à§à¦¡;Busy|à¦¬à§à¦¯à¦¸à§à¦¤|à¦¬à¦¿à¦œà¦¿;Tired|à¦•à§à¦²à¦¾à¦¨à§à¦¤|à¦Ÿà¦¾à¦¯à¦¼à¦¾à¦°à§à¦¡;Hungry|à¦•à§à¦·à§à¦§à¦¾à¦°à§à¦¤|à¦¹à¦¾à¦‚à¦°à¦¿;Angry|à¦°à¦¾à¦—à¦¾à¦¨à§à¦¬à¦¿à¦¤|à¦…à§à¦¯à¦¾à¦‚à¦°à¦¿;Afraid|à¦­à§€à¦¤|à¦…à§à¦¯à¦¾à¦«à§à¦°à§‡à¦‡à¦¡;Ready|à¦ªà§à¦°à¦¸à§à¦¤à§à¦¤|à¦°à§‡à¦¡à¦¿;Important|à¦—à§à¦°à§à¦¤à§à¦¬à¦ªà§‚à¦°à§à¦£|à¦‡à¦®à¦ªà¦°à¦Ÿà§à¦¯à¦¾à¦¨à§à¦Ÿ;' +\n'Always|à¦¸à¦¬à¦¸à¦®à¦¯à¦¼|à¦…à¦²à¦“à¦¯à¦¼à§‡à¦œ;Often|à¦ªà§à¦°à¦¾à¦¯à¦¼à¦‡|à¦…à¦«à§‡à¦¨;Sometimes|à¦®à¦¾à¦à§‡ à¦®à¦¾à¦à§‡|à¦¸à¦¾à¦®à¦Ÿà¦¾à¦‡à¦®à¦¸;Never|à¦•à¦–à¦¨à§‹ à¦¨à¦¾|à¦¨à§‡à¦­à¦¾à¦°;Here|à¦à¦–à¦¾à¦¨à§‡|à¦¹à¦¿à¦¯à¦¼à¦¾à¦°;There|à¦¸à§‡à¦–à¦¾à¦¨à§‡|à¦¦à§‡à¦¯à¦¼à¦¾à¦°;Now|à¦à¦–à¦¨|à¦¨à¦¾à¦‰;Soon|à¦¶à§€à¦˜à§à¦°à¦‡|à¦¸à§à¦¨;Again|à¦†à¦¬à¦¾à¦°|à¦…à§à¦¯à¦¾à¦—à§‡à¦‡à¦¨;Together|à¦à¦•à¦¸à¦¾à¦¥à§‡|à¦Ÿà§à¦—à§‡à¦¦à¦¾à¦°;' +\n'Because|à¦•à¦¾à¦°à¦£|à¦¬à¦¿à¦•à¦œ;But|à¦•à¦¿à¦¨à§à¦¤à§|à¦¬à¦¾à¦Ÿ;If|à¦¯à¦¦à¦¿|à¦‡à¦«;Before|à¦†à¦—à§‡|à¦¬à¦¿à¦«à§‹à¦°;After|à¦ªà¦°à§‡|à¦†à¦«à¦Ÿà¦¾à¦°;With|à¦¸à¦¾à¦¥à§‡|à¦‰à¦‡à¦¥;Without|à¦›à¦¾à¦¡à¦¼à¦¾|à¦‰à¦‡à¦¦à¦¾à¦‰à¦Ÿ;Under|à¦¨à¦¿à¦šà§‡|à¦†à¦¨à§à¦¡à¦¾à¦°;Between|à¦®à¦¾à¦à¦–à¦¾à¦¨à§‡|à¦¬à¦¿à¦Ÿà§à¦‡à¦¨;Near|à¦•à¦¾à¦›à§‡|à¦¨à¦¿à¦¯à¦¼à¦¾à¦°;' +\n'Dream|à¦¸à§à¦¬à¦ªà§à¦¨|à¦¡à§à¦°à¦¿à¦®;Hope|à¦†à¦¶à¦¾|à¦¹à§‹à¦ª;Life|à¦œà§€à¦¬à¦¨|à¦²à¦¾à¦‡à¦«;World|à¦ªà§ƒà¦¥à¦¿à¦¬à§€|à¦“à¦¯à¦¼à¦¾à¦°à§à¦²à§à¦¡;Country|à¦¦à§‡à¦¶|à¦•à¦¾à¦¨à§à¦Ÿà§à¦°à¦¿;People|à¦®à¦¾à¦¨à§à¦·|à¦ªà¦¿à¦ªà¦²;Story|à¦—à¦²à§à¦ª|à¦¸à§à¦Ÿà§‹à¦°à¦¿;Idea|à¦§à¦¾à¦°à¦£à¦¾|à¦†à¦‡à¦¡à¦¿à¦¯à¦¼à¦¾;Problem|à¦¸à¦®à¦¸à§à¦¯à¦¾|à¦ªà§à¦°à¦¬à¦²à§‡à¦®;Success|à¦¸à¦¾à¦«à¦²à§à¦¯|à¦¸à¦¾à¦•à¦¸à§‡à¦¸')\n.split(';').map(s => s.split('|'));\nconst DECK = WORDS.map(w => ({ w: w[0], bn: w[1], pr: w[2], lv: 1 })).concat(VOCAB.map(v => ({ w: v[0], bn: v[1], ex: v[2], lv: 3 })));\nconst SRS_DAYS = [0, 1, 2, 4, 7, 15, 30];\nconst dayNo = () => Math.floor((Date.now() - new Date().getTimezoneOffset() * 60000) / 86400000);\nconst srsGet = () => store.get('srs', {});\nfunction srsMark(w, ok) {\nconst s = srsGet(), c = s[w] || { b: 0, due: 0 };\nc.b = ok ? Math.min(6, c.b + 1) : 0; c.due = dayNo() + (ok ? SRS_DAYS[c.b] : 0); s[w] = c; store.set('srs', s);\n}\nfunction srsQueue(newMax) {\nconst s = srsGet(), today = dayNo();\nconst due = DECK.filter(d => s[d.w] && s[d.w].due <= today && s[d.w].b < 6).sort((a, b) => s[a.w].b - s[b.w].b);\nconst fresh = DECK.filter(d => !s[d.w]).slice(0, newMax == null ? 8 : newMax);\nreturn due.concat(fresh);\n}\nconst srsStats = () => { const s = srsGet(); const v = Object.values(s); return { seen: v.length, strong: v.filter(c => c.b >= 3).length, due: srsQueue(0).length }; };\nconst shuf = a => { a = a.slice(); for (let i = a.length - 1; i > 0; i--) { const j = Math.floor(Math.random() * (i + 1)); [a[i], a[j]] = [a[j], a[i]]; } return a; };\n\nlet SENT_CACHE = null;\nfunction sentPool() {\nif (SENT_CACHE) return SENT_CACHE;\nconst out = [];\nSPOKEN.forEach(([, l]) => l.forEach(([en, bn]) => out.push([en, bn])));\nDRILLS.forEach(([bn, en]) => out.push([en, bn]));\nGRAM.forEach(g => g.ex.forEach(([en, bn]) => { if (!/[â†’âœ“âœ—]/.test(en) && en.split(' ').length >= 3) out.push([en, bn.replace(/\\s*\\(.*?\\)\\s*/g, ' ').trim()]); }));\nconst seen = new Set();\nreturn (SENT_CACHE = out.filter(([en]) => { const k = en.toLowerCase(); if (seen.has(k)) return false; seen.add(k); return true; }));\n}\nconst wc = s => s.trim().split(/\\s+/).length;\nconst normW = s => String(s).toLowerCase().replace(/[’‘`]/g, \"'\").replace(/[^a-z0-9' ]+/g, ' ').split(/\\s+/).filter(Boolean);\nfunction wordDiff(target, typed) {\nconst a = normW(target), b = normW(typed), n = a.length, m = b.length;\nconst L = Array.from({ length: n + 1 }, () => new Array(m + 1).fill(0));\nfor (let i = n - 1; i >= 0; i--) for (let j = m - 1; j >= 0; j--) L[i][j] = a[i] === b[j] ? L[i + 1][j + 1] + 1 : Math.max(L[i + 1][j], L[i][j + 1]);\nconst hit = new Array(n).fill(false); let i = 0, j = 0;\nwhile (i < n && j < m) { if (a[i] === b[j]) { hit[i] = true; i++; j++; } else if (L[i + 1][j] >= L[i][j + 1]) i++; else j++; }\nconst raw = target.trim().split(/\\s+/);\nconst extra = Math.max(0, m - L[0][0]);\nconst score = n ? Math.max(0, Math.round((L[0][0] - extra * 0.5) * 100 / n)) : 0;\nreturn { score, html: raw.map((w, k) => '<span class=\"' + (hit[k] ? 'wok' : 'wbad') + '\">' + esc(w) + '</span>').join(' ') };\n}\n\n/* one engine for mixed practice: mcq | dict (hear & type) | tr (à¦¬à¦¾à¦‚à¦²à¦¾ â†’ English) | card (word recall) */\nfunction runSteps(box, items, title, onDone) {\nlet i = 0, score = 0; const log = [];\nconst next = () => { i++; draw(); };\nconst finish = () => {\nconst p = items.length ? Math.round(score * 100 / items.length) : 0;\nbox.innerHTML = '<div class=\"card quizc done\"><div style=\"font-size:44px\">' + (p >= 80 ? 'ðŸ†' : p >= 70 ? 'ðŸŽ‰' : p >= 60 ? 'ðŸ‘' : 'ðŸ’ª') + '</div><h3>' + scoreMsg(p)[0] + '</h3><p>à¦¤à§à¦®à¦¿ à¦ªà§‡à¦¯à¦¼à§‡à¦›à§‹ <b>' + score + ' / ' + items.length + '</b> (' + p + '%)</p>' +\n(log.filter(l => !l.ok).length ? '<div class=\"small\" style=\"text-align:left;margin-top:10px\"><b>à¦¯à§‡à¦—à§à¦²à§‹ à¦†à¦¬à¦¾à¦° à¦¦à§‡à¦–à§‹:</b>' + log.filter(l => !l.ok).map(l => '<div class=\"exp\" style=\"white-space:normal;margin-top:6px\">' + l.note + '</div>').join('') + '</div>' : '') +\n'<button class=\"btn\" id=\"sAgain\" style=\"margin-top:12px\">ðŸ” à¦†à¦¬à¦¾à¦°</button></div>';\nif (p >= 70) confetti(); markStudied(); if (onDone) onDone(p, log);\nbox.querySelector('#sAgain').onclick = () => { i = 0; score = 0; log.length = 0; draw(); };\n};\nconst head = () => '<div class=\"row\" style=\"justify-content:space-between\"><span class=\"small mute\">' + esc(title) + '</span><span class=\"small\"><b>' + (i + 1) + '</b> / ' + items.length + ' Â· âœ“ ' + score + '</span></div><div class=\"meter\" style=\"margin:6px 0 12px\"><i style=\"width:' + Math.round(i * 100 / items.length) + '%;background:var(--teal2)\"></i></div>';\nconst done = (ok, note) => { if (ok) score++; log.push({ ok, note }); };\nfunction draw() {\nif (i >= items.length) return finish();\nconst it = items[i];\nif (it.t === 'mcq') {\nbox.innerHTML = '<div class=\"card quizc\">' + head() + (it.tag ? '<span class=\"tag\">' + esc(it.tag) + '</span>' : '') + '<b style=\"display:block;margin:8px 0 4px;font-size:17px\">' + esc(it.q) + (it.say ? ' <button class=\"say\" data-say=\"' + esc(it.say) + '\">ðŸ”Š</button>' : '') + '</b>' +\nit.opts.map((o, j) => '<button class=\"opt qopt\" data-j=\"' + j + '\"><span class=\"bub\">' + LETTERS[j] + '</span><span>' + esc(o) + '</span></button>').join('') + '<div id=\"sx\"></div></div>';\nbox.querySelectorAll('[data-j]').forEach(b => b.onclick = () => {\nconst j = +b.dataset.j, ok = j === it.correct;\nbox.querySelectorAll('[data-j]').forEach(x => { x.disabled = true; if (+x.dataset.j === it.correct) x.classList.add('right'); else if (x === b) x.classList.add('wrong'); });\ndone(ok, esc(it.q) + ' â†’ <b>' + esc(it.opts[it.correct]) + '</b>' + (it.exp ? '<br>' + esc(it.exp) : ''));\nif (it.onAns) it.onAns(ok);\nbox.querySelector('#sx').innerHTML = '<div class=\"exp\" style=\"white-space:normal\">' + (ok ? 'âœ… à¦
à¦¿à¦•! ' : 'âŒ à¦¸à¦
à¦¿à¦•: <b>' + esc(it.opts[it.correct]) + '</b>à¥¤ ') + esc(it.exp || '') + '</div><button class=\"btn sm\" id=\"sN\" style=\"margin-top:10px\">à¦ªà¦°à§‡à¦° â†’</button>';\nbox.querySelector('#sN').onclick = next;\n});\n} else if (it.t === 'dict' || it.t === 'tr') {\nconst dict = it.t === 'dict';\nbox.innerHTML = '<div class=\"card quizc\">' + head() + '<span class=\"tag\">' + (dict ? 'ðŸŽ§ à¦¶à§à¦¨à§‡ à¦²à§‡à¦–à§‹' : 'ðŸ” à¦¬à¦¾à¦‚à¦²à¦¾ à¦¥à§‡à¦•à§‡ English') + '</span>' +\n(dict ? '<div class=\"row\" style=\"gap:8px;margin:12px 0\"><button class=\"btn\" id=\"dP\">ðŸ”Š à¦¶à§‹à¦¨à§‹</button><button class=\"btn ghost\" id=\"dS\">ðŸ¢ à¦§à§€à¦°à§‡</button></div><p class=\"small mute\">à¦¯à¦¾ à¦¶à§à¦¨à¦²à§‡ à¦¹à§à¦¬à¦¹à§ English à¦ à¦²à§‡à¦–à§‹à¥¤</p>'\n: '<b style=\"display:block;margin:10px 0;font-size:18px\">' + esc(it.bn) + '</b><p class=\"small mute\">à¦à¦‡ à¦¬à¦¾à¦•à§à¦¯à¦Ÿà¦¾ English à¦ à¦²à§‡à¦–à§‹à¥¤</p>') +\n'<textarea id=\"dT\" rows=\"2\" autocomplete=\"off\" autocapitalize=\"off\" spellcheck=\"false\" placeholder=\"à¦à¦–à¦¾à¦¨à§‡ English à¦²à§‡à¦–à§‹â€¦\"></textarea><div class=\"row\" style=\"gap:8px;margin-top:8px\"><button class=\"btn warm\" id=\"dC\">âœ” à¦šà§‡à¦• à¦•à¦°à§‹</button><button class=\"btn ghost\" id=\"dH\">ðŸ’¡ à¦¹à¦¿à¦¨à§à¦Ÿ</button></div><div id=\"sx\"></div></div>';\nconst T = box.querySelector('#dT');\nif (dict) { box.querySelector('#dP').onclick = () => speak(it.en, 0.85); box.querySelector('#dS').onclick = () => speak(it.en, 0.55); setTimeout(() => speak(it.en, 0.85), 250); }\nbox.querySelector('#dH').onclick = () => { const w = it.en.split(' '); T.placeholder = w.slice(0, Math.ceil(w.length / 3)).join(' ') + ' â€¦'; toast('à¦ªà§à¦°à¦¥à¦® à¦•à¦¯à¦¼à§‡à¦•à¦Ÿà¦¾ à¦¶à¦¬à§à¦¦ à¦¬à¦•à§à¦¸à§‡ à¦¦à§‡à¦–à¦¾à¦¨à§‹ à¦¹à¦²à§‹'); };\nbox.querySelector('#dC').onclick = () => {\nif (!T.value.trim()) { T.focus(); return; }\nconst d = wordDiff(it.en, T.value), ok = d.score >= 80;\ndone(ok, (dict ? 'ðŸŽ§ ' : esc(it.bn) + ' â†’ ') + '<b>' + esc(it.en) + '</b>');\nT.disabled = true; box.querySelector('#dC').remove(); box.querySelector('#dH').remove();\nbox.querySelector('#sx').innerHTML = '<div class=\"exp\" style=\"white-space:normal\">' + (ok ? 'âœ… à¦¦à¦¾à¦°à§à¦£! ' : 'âŒ à¦†à¦°à§‡à¦•à¦Ÿà§! ') + '<b>' + d.score + '%</b> à¦®à¦¿à¦²à§‡à¦›à§‡<div class=\"wdiff\">' + d.html + ' <button class=\"say\" data-say=\"' + esc(it.en) + '\">ðŸ”Š</button></div>' + (it.bn && dict ? '<div class=\"small mute\">à¦…à¦°à§à¦¥: ' + esc(it.bn) + '</div>' : '') + '</div><button class=\"btn sm\" id=\"sN\" style=\"margin-top:10px\">à¦ªà¦°à§‡à¦° â†’</button>';\nbox.querySelector('#sN').onclick = next;\n};\nT.onkeydown = e => { if (e.key === 'Enter' && !e.shiftKey) { e.preventDefault(); const c = box.querySelector('#dC'); if (c) c.click(); else box.querySelector('#sN').click(); } };\nif (!dict) T.focus();\n} else if (it.t === 'card') {\nconst d = it.d;\nbox.innerHTML = '<div class=\"card quizc\">' + head() + '<div class=\"flash\" id=\"fc2\" role=\"button\" tabindex=\"0\" style=\"cursor:pointer\"><span class=\"small mute\">' + (srsGet()[d.w] ? 'à¦°à¦¿à¦­à¦¿à¦¶à¦¨' : 'ðŸ†• à¦¨à¦¤à§à¦¨ à¦¶à¦¬à§à¦¦') + '</span><h2 style=\"font-size:34px;margin:8px 0\">' + esc(d.w) + '</h2><button class=\"say\" data-say=\"' + esc(d.w) + '\">ðŸ”Š</button><div id=\"fcB\" class=\"hide\" style=\"margin-top:10px\"><b style=\"font-size:20px\">' + esc(d.bn) + '</b>' + (d.pr ? '<div class=\"small mute\">à¦‰à¦šà§à¦šà¦¾à¦°à¦£: ' + esc(d.pr) + '</div>' : '') + (d.ex ? '<div class=\"small\" style=\"margin-top:6px\"><i>' + esc(d.ex) + '</i></div>' : '') + '</div><p class=\"small mute\" id=\"fcH\" style=\"margin-top:10px\">à¦…à¦°à§à¦¥à¦Ÿà¦¾ à¦®à¦¨à§‡ à¦•à¦°à§‹, à¦¤à¦¾à¦°à¦ªà¦° à¦Ÿà§à¦¯à¦¾à¦ª à¦•à¦°à§‹ ðŸ‘†</p></div>' +\n'<div class=\"row hide\" id=\"fcA\" style=\"gap:8px;justify-content:center;margin-top:12px\"><button class=\"btn danger\" id=\"fN\">ðŸ˜• à¦ªà¦¾à¦°à¦¿à¦¨à¦¿</button><button class=\"btn\" id=\"fY\">ðŸ™‚ à¦ªà§‡à¦°à§‡à¦›à¦¿</button></div></div>';\nconst show = () => { box.querySelector('#fcB').classList.remove('hide'); box.querySelector('#fcA').classList.remove('hide'); box.querySelector('#fcH').classList.add('hide'); speak(d.w, 0.85); };\nbox.querySelector('#fc2').onclick = e => { if (!e.target.closest('[data-say]')) show(); };\nbox.querySelector('#fN').onclick = () => { srsMark(d.w, false); done(false, '<b>' + esc(d.w) + '</b> = ' + esc(d.bn)); if (!it.again) items.push({ t: 'card', d, again: true }); next(); };\nbox.querySelector('#fY').onclick = () => { srsMark(d.w, true); done(true, ''); next(); };\n}\n}\ndraw();\n}\n\nfunction mcqWord(d) {\nconst wrong = shuf(DECK.filter(x => x.w !== d.w && x.bn !== d.bn)).slice(0, 3).map(x => x.bn);\nconst opts = shuf([d.bn].concat(wrong));\nreturn { t: 'mcq', tag: 'ðŸ”¤ à¦¶à¦¬à§à¦¦', q: '\"' + d.w + '\" à¦à¦° à¦…à¦°à§à¦¥ à¦•à§€?', say: d.w, opts, correct: opts.indexOf(d.bn), exp: d.pr ? 'à¦‰à¦šà§à¦šà¦¾à¦°à¦£: ' + d.pr : (d.ex || ''), onAns: ok => srsMark(d.w, ok) };\n}\nfunction mcqGram(g) { const [q, opts, c, exp] = g.qs[Math.floor(Math.random() * g.qs.length)]; return { t: 'mcq', tag: 'ðŸ“˜ ' + g.t, q, opts, correct: c, exp }; }\nfunction sentFor(level) {\nconst pool = sentPool(), f = level === 'easy' ? s => wc(s[0]) <= 6 : level === 'hard' ? s => wc(s[0]) > 9 : s => wc(s[0]) > 5 && wc(s[0]) <= 10;\nreturn shuf(pool.filter(f));\n}\nconst engLevel = () => store.get('elevel', null); // 'beg' | 'ele' | 'int' | 'adv'\nconst levelEase = () => ({ beg: 'easy', ele: 'easy', int: 'mid', adv: 'hard' })[engLevel() || 'beg'];\n\n/* ðŸ“… daily practice: 12 mixed items, about 8 minutes */\nfunction dailyPane(P) {\nconst hist = store.get('edaily', {}), today = todayKey(), st = srsStats();\nconst days = Object.keys(hist).length, todayDone = hist[today];\nconst lvl = engLevel(), lvName = lvl ? LEVELS.find(l => l[0] === lvl)[2] : '';\nconst week = Array.from({ length: 7 }, (_, k) => { const d = new Date(Date.now() - (6 - k) * 86400000), key = d.getFullYear() + '-' + (d.getMonth() + 1) + '-' + d.getDate(); return '<div class=\"wkd' + (hist[key] != null ? ' on' : '') + (key === today ? ' td' : '') + '\"><b>' + (hist[key] != null ? 'âœ“' : '') + '</b><span>' + ['à¦°', 'à¦¸à§‹', 'à¦®', 'à¦¬à§', 'à¦¬à§ƒ', 'à¦¶à§', 'à¦¶'][d.getDay()] + '</span></div>'; }).join('');\nP.innerHTML = '<div class=\"card daily-hero\"><div><span class=\"small mute\">' + (todayDone != null ? 'âœ… à¦†à¦œà¦•à§‡à¦° à¦…à¦¨à§à¦¶à§€à¦²à¦¨ à¦¶à§‡à¦·! (' + todayDone + '%)' : 'â± à¦®à¦¾à¦¤à§à¦° à§®-à§§à§¦ à¦®à¦¿à¦¨à¦¿à¦Ÿ') + '</span><h2 style=\"margin:4px 0\">ðŸ“… à¦†à¦œà¦•à§‡à¦° à¦…à¦¨à§à¦¶à§€à¦²à¦¨</h2><p class=\"small mute\" style=\"margin:0\">à¦¶à¦¬à§à¦¦ + Grammar + à¦¶à§à¦¨à§‡ à¦²à§‡à¦–à¦¾ + à¦…à¦¨à§à¦¬à¦¾à¦¦, à¦ªà§à¦°à¦¤à¦¿à¦¦à¦¿à¦¨ à¦à¦•à¦Ÿà§ à¦à¦•à¦Ÿà§à¥¤ ' + (lvl ? 'à¦¤à§‹à¦®à¦¾à¦° à¦²à§‡à¦­à§‡à¦²: <b>' + lvName + '</b>' : '') + '</p></div><button class=\"btn warm\" id=\"dGo\">' + (todayDone != null ? 'ðŸ” à¦†à¦¬à¦¾à¦° à¦•à¦°à§‹' : 'â–¶ à¦¶à§à¦°à§ à¦•à¦°à§‹') + '</button></div>' +\n'<div class=\"wk\">' + week + '</div>' +\n'<div class=\"stats\" style=\"margin:14px 0\"><div class=\"stat\"><b>' + days + '</b><span>à¦¦à¦¿à¦¨ à¦…à¦¨à§à¦¶à§€à¦²à¦¨</span></div><div class=\"stat\"><b>' + st.seen + '</b><span>à¦¶à¦¬à§à¦¦ à¦¶à¦¿à¦–à§‡à¦›à§‹</span></div><div class=\"stat\"><b style=\"color:var(--ok)\">' + st.strong + '</b><span>à¦ªà¦¾à¦•à¦¾ à¦¶à¦¬à§à¦¦</span></div><div class=\"stat\"><b style=\"color:var(--warm)\">' + st.due + '</b><span>à¦†à¦œ à¦°à¦¿à¦­à¦¿à¦¶à¦¨</span></div></div>' +\n(lvl ? '' : '<div class=\"card nextup\"><div><span class=\"small mute\">à¦ªà§à¦°à¦¥à¦®à¦¬à¦¾à¦°?</span><h3>ðŸŽ¯ à¦†à¦—à§‡ à¦²à§‡à¦­à§‡à¦² à¦Ÿà§‡à¦¸à§à¦Ÿ à¦¦à¦¾à¦“</h3><div class=\"small mute\">à§¨à§¦à¦Ÿà¦¾ à¦ªà§à¦°à¦¶à§à¦¨, à§« à¦®à¦¿à¦¨à¦¿à¦Ÿà¥¤ à¦¤à§‹à¦®à¦¾à¦° à¦œà¦¨à§à¦¯ à¦
à¦¿à¦• à¦•à§‹à¦¥à¦¾ à¦¥à§‡à¦•à§‡ à¦¶à§à¦°à§ à¦•à¦°à¦¬à§‡ à¦¬à¦²à§‡ à¦¦à§‡à¦¬à§‹à¥¤</div></div><button class=\"btn\" id=\"lvGo\">à¦Ÿà§‡à¦¸à§à¦Ÿ à¦¦à¦¾à¦“ â†’</button></div>') +\n'<div id=\"dBox\" style=\"margin-top:14px\"></div>' +\n(lvl ? '<p class=\"small mute\" style=\"margin-top:10px\">à¦²à§‡à¦­à§‡à¦² à¦†à¦¬à¦¾à¦° à¦¯à¦¾à¦šà¦¾à¦‡ à¦•à¦°à¦¤à§‡ à¦šà¦¾à¦“? <a href=\"#\" id=\"lvGo\">ðŸŽ¯ à¦²à§‡à¦­à§‡à¦² à¦Ÿà§‡à¦¸à§à¦Ÿ</a></p>' : '');\nconst box = P.querySelector('#dBox');\nP.querySelector('#dGo').onclick = () => {\nconst words = srsQueue(3).slice(0, 4); while (words.length < 4) words.push(DECK[Math.floor(Math.random() * WORDS.length)]);\nconst curLv = lvl || 'beg', topics = GRAM.filter(g => g.lv === curLv || gPassed(g.id));\nconst nextT = GRAM.find(g => !gPassed(g.id) && (!lvl || LEVELS.findIndex(l => l[0] === g.lv) >= LEVELS.findIndex(l => l[0] === lvl)));\nconst gs = shuf(topics).slice(0, 2).concat(nextT ? [nextT] : []).slice(0, 3);\nconst ss = sentFor(levelEase()), tr = shuf(sentPool().filter(s => wc(s[0]) <= (levelEase() === 'hard' ? 14 : 8)));\nconst items = shuf(words.map(mcqWord).concat(gs.map(mcqGram))).concat(ss.slice(0, 3).map(([en, bn]) => ({ t: 'dict', en, bn }))).concat(tr.slice(0, 2).map(([en, bn]) => ({ t: 'tr', en, bn })));\nrunSteps(box, items, 'ðŸ“… à¦†à¦œà¦•à§‡à¦° à¦…à¦¨à§à¦¶à§€à¦²à¦¨', p => {\nconst h = store.get('edaily', {}); h[todayKey()] = Math.max(h[todayKey()] || 0, p); store.set('edaily', h);\nconst tmp = document.createElement('div'); dailyPane(tmp);\n['.wk', '.stats'].forEach(sel => { const a = P.querySelector(sel), b = tmp.querySelector(sel); if (a && b) a.replaceWith(b); });\nconst hs = P.querySelector('.daily-hero .small'); if (hs) hs.textContent = 'âœ… à¦†à¦œà¦•à§‡à¦° à¦…à¦¨à§à¦¶à§€à¦²à¦¨ à¦¶à§‡à¦·! (' + h[todayKey()] + '%)';\n});\nbox.scrollIntoView({ behavior: 'smooth', block: 'start' });\n};\nP.querySelectorAll('#lvGo').forEach(a => a.onclick = e => { e.preventDefault(); levelTest(box); box.scrollIntoView({ behavior: 'smooth', block: 'start' }); });\n}\n\n/* ðŸŽ¯ level test: 5 questions from each level â†’ where to start */\nfunction levelTest(box) {\nconst items = [];\nLEVELS.forEach(([lv]) => shuf(GRAM.filter(g => g.lv === lv)).slice(0, 5).forEach(g => { const it = mcqGram(g); it.lv = lv; items.push(it); }));\nconst per = {}; items.forEach(it => { const o = it.onAns; it.onAns = ok => { per[it.lv] = per[it.lv] || [0, 0]; per[it.lv][1]++; if (ok) per[it.lv][0]++; if (o) o(ok); }; });\nrunSteps(box, items, 'ðŸŽ¯ à¦²à§‡à¦­à§‡à¦² à¦Ÿà§‡à¦¸à§à¦Ÿ', () => {\nlet lv = 'beg';\nfor (const [k] of LEVELS) { const [a, n] = per[k] || [0, 5]; if (a / (n || 5) >= 0.6) lv = k; else break; }\nstore.set('elevel', lv);\nconst L = LEVELS.find(l => l[0] === lv), start = GRAM.find(g => g.lv === lv && !gPassed(g.id)) || GRAM.find(g => g.lv === lv);\nbox.insertAdjacentHTML('afterbegin', '<div class=\"card lvres\"><div style=\"font-size:40px\">' + L[1] + '</div><div><span class=\"small mute\">à¦¤à§‹à¦®à¦¾à¦° à¦²à§‡à¦­à§‡à¦²</span><h2 style=\"margin:2px 0\">' + L[2] + ' Â· ' + L[3] + '</h2><div class=\"small\">' + LEVELS.map(([k, ic, nm]) => { const [a, n] = per[k] || [0, 5]; return ic + ' ' + nm + ': <b>' + a + '/' + n + '</b>'; }).join(' Â· ') + '</div><button class=\"btn warm\" data-tp=\"' + start.id + '\" style=\"margin-top:10px\">\"' + esc(start.t) + '\" à¦¥à§‡à¦•à§‡ à¦¶à§à¦°à§ à¦•à¦°à§‹ â†’</button></div></div>');\nbox.querySelector('.lvres [data-tp]').onclick = () => { engTab = 'grammar'; englishPage({ topic: start.id }); };\n});\n}\n\n/* ðŸŽ§ listening + translation practice */\nfunction listenPane(P) {\nlet mode = store.get('lMode', 'dict'), lev = store.get('lLev', levelEase());\nconst best = store.get('lBest', {});\nconst draw = () => {\nP.innerHTML = '<div class=\"card\"><h3>ðŸŽ§ à¦¶à§à¦¨à§‡ à¦²à§‡à¦–à§‹ à¦“ à¦…à¦¨à§à¦¬à¦¾à¦¦</h3><p class=\"small mute\" style=\"margin:4px 0 12px\">à¦•à¦¾à¦¨ à¦†à¦° à¦¹à¦¾à¦¤ à¦¦à§à¦Ÿà§‹à¦‡ à¦¤à§ˆà¦°à¦¿ à¦¹à¦¬à§‡à¥¤ à¦¶à§à¦¨à§‡ à¦²à¦¿à¦–à¦²à§‡ à¦¬à¦¾à¦¨à¦¾à¦¨ à¦†à¦° à¦‰à¦šà§à¦šà¦¾à¦°à¦£ à¦¶à§‡à¦–à¦¾ à¦¹à¦¯à¦¼; à¦¬à¦¾à¦‚à¦²à¦¾ à¦¥à§‡à¦•à§‡ English à¦¬à¦¾à¦¨à¦¾à¦²à§‡ à¦¨à¦¿à¦œà§‡ à¦¬à¦¾à¦•à§à¦¯ à¦¬à¦¾à¦¨à¦¾à¦¤à§‡ à¦¶à¦¿à¦–à¦¬à§‡à¥¤</p>' +\n'<div class=\"row\" style=\"gap:6px;margin-bottom:8px\">' + [['dict', 'ðŸŽ§ à¦¶à§à¦¨à§‡ à¦²à§‡à¦–à§‹'], ['tr', 'ðŸ” à¦¬à¦¾à¦‚à¦²à¦¾ â†’ English'], ['mix', 'ðŸ”€ à¦®à¦¿à¦¶à§à¦°']].map(([k, l]) => '<button class=\"btn sm' + (mode === k ? '' : ' ghost') + '\" data-lm=\"' + k + '\">' + l + '</button>').join('') + '</div>' +\n'<div class=\"row\" style=\"gap:6px\">' + [['easy', 'ðŸŒ± à¦¸à¦¹à¦œ'], ['mid', 'ðŸŒ¿ à¦®à¦¾à¦à¦¾à¦°à¦¿'], ['hard', 'ðŸ” à¦•à¦
à¦¿à¦¨']].map(([k, l]) => '<button class=\"btn sm' + (lev === k ? ' warm' : ' ghost') + '\" data-ll=\"' + k + '\">' + l + '</button>').join('') + '</div>' +\n'<button class=\"btn\" id=\"lGo\" style=\"margin-top:14px\">â–¶ à§§à§¦à¦Ÿà¦¾ à¦¬à¦¾à¦•à§à¦¯ à¦¶à§à¦°à§ à¦•à¦°à§‹</button>' + (best[mode + lev] ? '<span class=\"small mute\" style=\"margin-left:10px\">à¦¸à§‡à¦°à¦¾: ' + best[mode + lev] + '%</span>' : '') + '</div><div id=\"lBox\" style=\"margin-top:14px\"></div>';\nP.querySelectorAll('[data-lm]').forEach(b => b.onclick = () => { mode = b.dataset.lm; store.set('lMode', mode); draw(); });\nP.querySelectorAll('[data-ll]').forEach(b => b.onclick = () => { lev = b.dataset.ll; store.set('lLev', lev); draw(); });\nP.querySelector('#lGo').onclick = () => {\nconst ss = sentFor(lev).slice(0, 10);\nconst items = ss.map(([en, bn], k) => ({ t: mode === 'mix' ? (k % 2 ? 'tr' : 'dict') : mode, en, bn }));\nconst box = P.querySelector('#lBox');\nrunSteps(box, items, mode === 'tr' ? 'ðŸ” à¦…à¦¨à§à¦¬à¦¾à¦¦' : 'ðŸŽ§ à¦¶à§à¦¨à§‡ à¦²à§‡à¦–à§‹', p => { const b = store.get('lBest', {}); b[mode + lev] = Math.max(b[mode + lev] || 0, p); store.set('lBest', b); });\nbox.scrollIntoView({ behavior: 'smooth', block: 'start' });\n};\n};\ndraw();\n}\n\n/* ðŸ”¤ words with spaced repetition (forgotten words come back) */\nfunction wordsPane(P) {\nconst st = srsStats(), q = srsQueue();\nP.innerHTML = '<div class=\"card\"><h3>ðŸ”¤ à¦¶à¦¬à§à¦¦ à¦¶à¦¿à¦–à¦¿ (à¦®à¦¨à§‡ à¦¥à¦¾à¦•à¦¬à§‡)</h3><p class=\"small mute\" style=\"margin:4px 0 10px\">à¦¯à§‡ à¦¶à¦¬à§à¦¦ à¦­à§à¦²à§‡ à¦¯à¦¾à¦“ à¦¸à§‡à¦Ÿà¦¾ à¦¤à¦¾à¦¡à¦¼à¦¾à¦¤à¦¾à¦¡à¦¼à¦¿ à¦†à¦¬à¦¾à¦° à¦†à¦¸à¦¬à§‡, à¦¯à§‡à¦Ÿà¦¾ à¦ªà¦¾à¦°à§‹ à¦¸à§‡à¦Ÿà¦¾ à§§, à§¨, à§ª, à§­, à§§à§«, à§©à§¦ à¦¦à¦¿à¦¨ à¦ªà¦° à¦†à¦¸à¦¬à§‡à¥¤ à¦¤à¦¾à¦‡ à¦à¦•à¦¬à¦¾à¦° à¦¶à¦¿à¦–à¦²à§‡ à¦†à¦° à¦­à§à¦²à¦¬à§‡ à¦¨à¦¾à¥¤</p>' +\n'<div class=\"stats\" style=\"margin:10px 0\"><div class=\"stat\"><b>' + DECK.length + '</b><span>à¦®à§‹à¦Ÿ à¦¶à¦¬à§à¦¦</span></div><div class=\"stat\"><b>' + st.seen + '</b><span>à¦¦à§‡à¦–à§‡à¦›à§‹</span></div><div class=\"stat\"><b style=\"color:var(--ok)\">' + st.strong + '</b><span>à¦ªà¦¾à¦•à¦¾ à¦¹à¦¯à¦¼à§‡à¦›à§‡</span></div><div class=\"stat\"><b style=\"color:var(--warm)\">' + q.length + '</b><span>à¦†à¦œà¦•à§‡à¦° à¦•à¦¾à¦°à§à¦¡</span></div></div>' +\n'<div class=\"meter\"><i style=\"width:' + Math.round(st.strong * 100 / DECK.length) + '%;background:var(--ok)\"></i></div>' +\n'<div class=\"row\" style=\"gap:8px;margin-top:14px\">' + (q.length ? '<button class=\"btn warm\" id=\"wcGo\">ðŸƒ à¦†à¦œà¦•à§‡à¦° ' + q.length + 'à¦Ÿà¦¾ à¦•à¦¾à¦°à§à¦¡</button>' : '<span class=\"tag open\">âœ… à¦†à¦œà¦•à§‡à¦° à¦¸à¦¬ à¦•à¦¾à¦°à§à¦¡ à¦¶à§‡à¦·! à¦•à¦¾à¦² à¦†à¦¬à¦¾à¦° à¦à¦¸à§‹à¥¤</span>') + '<button class=\"btn ghost\" id=\"wqGo\">ðŸ“ à¦…à¦°à§à¦¥ à¦¬à¦²à§‹ à¦•à§à¦‡à¦œ (à§§à§¦à¦Ÿà¦¾)</button><button class=\"btn ghost\" id=\"wlGo\">ðŸ“‹ à¦¸à¦¬ à¦¶à¦¬à§à¦¦à§‡à¦° à¦¤à¦¾à¦²à¦¿à¦•à¦¾</button></div></div><div id=\"wBox\" style=\"margin-top:14px\"></div>';\nconst box = P.querySelector('#wBox');\nconst g = P.querySelector('#wcGo'); if (g) g.onclick = () => { runSteps(box, srsQueue().slice(0, 20).map(d => ({ t: 'card', d })), 'ðŸƒ à¦¶à¦¬à§à¦¦ à¦•à¦¾à¦°à§à¦¡', () => {}); box.scrollIntoView({ behavior: 'smooth', block: 'start' }); };\nP.querySelector('#wqGo').onclick = () => { const s = srsGet(); const pool = DECK.filter(d => s[d.w]); runSteps(box, shuf(pool.length >= 10 ? pool : DECK.slice(0, 40)).slice(0, 10).map(mcqWord), 'ðŸ“ à¦¶à¦¬à§à¦¦ à¦•à§à¦‡à¦œ', () => {}); box.scrollIntoView({ behavior: 'smooth', block: 'start' }); };\nP.querySelector('#wlGo').onclick = () => {\nconst s = srsGet();\nbox.innerHTML = '<div class=\"card\"><input type=\"search\" id=\"wlQ\" placeholder=\"ðŸ” à¦¶à¦¬à§à¦¦ à¦–à§à¦à¦œà§‹ (English à¦¬à¦¾ à¦¬à¦¾à¦‚à¦²à¦¾)\" style=\"margin-bottom:10px\"><div id=\"wlL\" class=\"wlist\"></div></div>';\nconst paint = v => { v = (v || '').toLowerCase(); box.querySelector('#wlL').innerHTML = DECK.filter(d => !v || (d.w + ' ' + d.bn).toLowerCase().includes(v)).slice(0, 300).map(d => '<div class=\"wrow\"><button class=\"say\" data-say=\"' + esc(d.w) + '\">ðŸ”Š</button><b>' + esc(d.w) + '</b><span>' + esc(d.bn) + '</span>' + (d.pr ? '<span class=\"small mute\">' + esc(d.pr) + '</span>' : '') + (s[d.w] && s[d.w].b >= 3 ? '<span class=\"tag open\">à¦ªà¦¾à¦•à¦¾</span>' : '') + '</div>').join(''); };\npaint(); box.querySelector('#wlQ').oninput = e => paint(e.target.value);\n};\n}\n\n\n/* ================= ðŸ“š English book: lesson by lesson, English â†’ à¦‰à¦šà§à¦šà¦¾à¦°à¦£ â†’ à¦¬à¦¾à¦‚à¦²à¦¾ ================= */\nconst BOOKMEM = {};\n/* ---------- ðŸ“¤ à¦¨à¦¿à¦œà§‡à¦° PDF (phone-only): parse + store on the phone, never the server ---------- */\n// tiny IndexedDB keyâ†’value store, so a student's PDF text and made lessons live only on their phone\nconst PDB = (() => {\nlet dbp = null;\nconst open = () => dbp || (dbp = new Promise((res, rej) => { try { const rq = indexedDB.open('oeBook', 1); rq.onupgradeneeded = () => { if (!rq.result.objectStoreNames.contains('kv')) rq.result.createObjectStore('kv'); }; rq.onsuccess = () => res(rq.result); rq.onerror = () => rej(rq.error); } catch (e) { rej(e); } }));\nconst run = (mode, fn) => open().then(db => new Promise((res, rej) => { const tx = db.transaction('kv', mode), s = tx.objectStore('kv'); let out; try { out = fn(s); } catch (e) { rej(e); return; } tx.oncomplete = () => res(out && out.result); tx.onerror = () => rej(tx.error); tx.onabort = () => rej(tx.error); }));\nreturn { get: k => run('readonly', s => s.get(k)).catch(() => null), set: (k, v) => run('readwrite', s => s.put(v, k)).catch(() => {}), del: k => run('readwrite', s => s.delete(k)).catch(() => {}) };\n})();\nlet PDFJS_P = null;\nfunction loadPdfJs() {\nif (window.pdfjsLib) return Promise.resolve(window.pdfjsLib);\nif (PDFJS_P) return PDFJS_P;\nPDFJS_P = new Promise((res, rej) => {\nconst s = document.createElement('script');\ns.src = 'https://cdn.jsdelivr.net/npm/pdfjs-dist@3.11.174/build/pdf.min.js';\ns.onload = () => { try { if (window.pdfjsLib) window.pdfjsLib.GlobalWorkerOptions.workerSrc = 'https://cdn.jsdelivr.net/npm/pdfjs-dist@3.11.174/build/pdf.worker.min.js'; } catch (e) {} res(window.pdfjsLib); };\ns.onerror = () => { PDFJS_P = null; rej(new Error('PDF à¦ªà¦¡à¦¼à¦¾à¦° à¦Ÿà§à¦² à¦²à§‹à¦¡ à¦¹à¦¯à¦¼à¦¨à¦¿ — à¦‡à¦¨à§à¦Ÿà¦¾à¦°à¦¨à§‡à¦Ÿ à¦šà§‡à¦• à¦•à¦°à§‡ à¦†à¦¬à¦¾à¦° à¦šà§‡à¦·à§à¦Ÿà¦¾ à¦•à¦°à§‹à¥¤')); };\ndocument.head.appendChild(s);\n});\nreturn PDFJS_P;\n}\n// extract text on the phone, reconstructing lines by their y-position; nothing is uploaded\nasync function pdfToText(file, onProg) {\nconst lib = await loadPdfJs(); if (!lib) throw new Error('PDF à¦Ÿà§à¦² à¦ªà¦¾à¦“à¦¯à¦¼à¦¾ à¦¯à¦¾à¦¯à¦¼à¦¨à¦¿à¥¤');\nconst buf = await file.arrayBuffer();\nconst pdf = await lib.getDocument({ data: buf }).promise;\nlet out = '';\nfor (let i = 1; i <= pdf.numPages; i++) {\nif (onProg) onProg(i, pdf.numPages);\nconst pg = await pdf.getPage(i), tc = await pg.getTextContent();\nlet last = null, line = ''; const lines = [];\ntc.items.forEach(it => { const y = Math.round(it.transform[5]); if (last !== null && Math.abs(y - last) > 4 && line.trim()) { lines.push(line.trim()); line = ''; } line += it.str + (it.hasEOL ? '' : ' '); if (it.hasEOL && line.trim()) { lines.push(line.trim()); line = ''; } last = y; });\nif (line.trim()) lines.push(line.trim());\nout += lines.join('\\n') + '\\n\\n';\n}\ntry { pdf.destroy(); } catch (e) {}\nreturn out.trim();\n}\nfunction parseLessons(s) {\nconst out = [];\nString(s || '').split(/[,ØŒ;]+|\\s+and\\s+|\\s+à¦“\\s+/).map(x => x.trim()).filter(Boolean).forEach(x => {\nconst m = x.match(/^(\\d+)\\s*(?:-|â€“|to|à¦¥à§‡à¦•à§‡)\\s*(\\d+)$/i);\nif (/^\\d+(\\s+\\d+)+$/.test(x)) x.split(/\\s+/).forEach(n => out.push(n));\nelse if (m) { const a = +m[1], b = +m[2]; for (let i = Math.min(a, b); i <= Math.max(a, b) && out.length < 12; i++) out.push(String(i)); }\nelse out.push(x.replace(/^(lesson|unit|chapter|à¦²à§‡à¦¸à¦¨)\\s*/i, ''));\n});\nreturn [...new Set(out)].slice(0, 12);\n}\nfunction lineHtml(l, i) {\nconst showBn = store.get('showBn', true), showPr = store.get('showPr', true);\nreturn '<li id=\"ln' + i + '\"><div class=\"en\">' + esc(l.en) + ' <button class=\"say\" data-say=\"' + esc(l.en) + '\" aria-label=\"Listen\">ðŸ”Š</button><button class=\"say\" data-say=\"' + esc(l.en) + '\" data-slow=\"1\" aria-label=\"Slow\">ðŸ¢</button></div>' +\n(showPr && l.pron ? '<div class=\"pr\">ðŸ—£ ' + esc(l.pron) + '</div>' : '') + (showBn ? '<div class=\"bn\">' + esc(l.bn) + '</div>' : '') + '</li>';\n}\nfunction bookPane(P) {\nlet mode = store.get('bkMode', 'pdf');\nconst me = getMe();\nP.innerHTML = '<div class=\"card\"><h3>ðŸ“š à¦¬à¦‡ à¦ªà¦¡à¦¼à¦¿: à¦²à¦¾à¦‡à¦¨ à¦§à¦°à§‡ English â†’ à¦¬à¦¾à¦‚à¦²à¦¾</h3><p class=\"small mute\" style=\"margin:4px 0 12px\">à¦ªà§à¦°à§‹ à¦¬à¦‡ à¦¨à¦¾, à¦¶à§à¦§à§ à¦¯à§‡ Lesson à¦šà¦¾à¦“ (à¦¯à§‡à¦®à¦¨ 2, 3, 4) à¦¸à§‡à¦Ÿà¦¾à¦‡ à¦ªà§à¦°à¦¤à¦¿à¦Ÿà¦¾ English à¦²à¦¾à¦‡à¦¨à§‡à¦° à¦¨à¦¿à¦šà§‡ à¦‰à¦šà§à¦šà¦¾à¦°à¦£ à¦†à¦° à¦¬à¦¾à¦‚à¦²à¦¾ à¦…à¦°à§à¦¥à¦¸à¦¹ à¦¦à§‡à¦–à¦¾à¦¬à§‡à¥¤ à¦à¦•à¦¬à¦¾à¦° à¦¬à¦¾à¦¨à¦¾à¦¨à§‹ Lesson à¦ªà¦°à§‡ à¦¸à¦¾à¦¥à§‡ à¦¸à¦¾à¦¥à§‡ à¦–à§à¦²à¦¬à§‡à¥¤</p>' +\n'<div class=\"row\" style=\"gap:6px;margin-bottom:12px\"><button class=\"btn sm' + (mode === 'pdf' ? '' : ' ghost') + '\" data-bm=\"pdf\">ðŸ“• à¦¶à¦¿à¦•à§à¦·à¦•à§‡à¦° PDF à¦¬à¦‡</button><button class=\"btn sm' + (mode === 'mypdf' ? '' : ' ghost') + '\" data-bm=\"mypdf\">ðŸ“¤ à¦†à¦®à¦¾à¦° à¦¨à¦¿à¦œà§‡à¦° PDF</button><button class=\"btn sm' + (mode === 'text' ? '' : ' ghost') + '\" data-bm=\"text\">ðŸ“‹ à¦¨à¦¿à¦œà§‡à¦° à¦²à§‡à¦–à¦¾ paste</button></div><div id=\"bkIn\"></div></div>' +\n'<div class=\"row\" style=\"gap:8px;margin:14px 0 0\"><button class=\"btn sm ghost\" id=\"bkPr\">' + (store.get('showPr', true) ? 'ðŸ™ˆ à¦‰à¦šà§à¦šà¦¾à¦°à¦£ à¦²à§à¦•à¦¾à¦“' : 'ðŸ—£ à¦‰à¦šà§à¦šà¦¾à¦°à¦£ à¦¦à§‡à¦–à¦¾à¦“') + '</button><button class=\"btn sm ghost\" id=\"bkBn\">' + (store.get('showBn', true) ? 'ðŸ™ˆ à¦¬à¦¾à¦‚à¦²à¦¾ à¦²à§à¦•à¦¾à¦“' : 'ðŸ‡§ðŸ‡© à¦¬à¦¾à¦‚à¦²à¦¾ à¦¦à§‡à¦–à¦¾à¦“') + '</button></div><div id=\"bkOut\"></div>';\nP.querySelectorAll('[data-bm]').forEach(b => b.onclick = () => { store.set('bkMode', b.dataset.bm); bookPane(P); });\nconst out = P.querySelector('#bkOut'), inp = P.querySelector('#bkIn');\nconst rerender = () => out.querySelectorAll('.bkl').forEach(sec => { const ls = sec._lines || []; sec.querySelector('ol').innerHTML = ls.map(lineHtml).join(''); });\nP.querySelector('#bkPr').onclick = e => { store.set('showPr', !store.get('showPr', true)); e.target.textContent = store.get('showPr', true) ? 'ðŸ™ˆ à¦‰à¦šà§à¦šà¦¾à¦°à¦£ à¦²à§à¦•à¦¾à¦“' : 'ðŸ—£ à¦‰à¦šà§à¦šà¦¾à¦°à¦£ à¦¦à§‡à¦–à¦¾à¦“'; rerender(); };\nP.querySelector('#bkBn').onclick = e => { store.set('showBn', !store.get('showBn', true)); e.target.textContent = store.get('showBn', true) ? 'ðŸ™ˆ à¦¬à¦¾à¦‚à¦²à¦¾ à¦²à§à¦•à¦¾à¦“' : 'ðŸ‡§ðŸ‡© à¦¬à¦¾à¦‚à¦²à¦¾ à¦¦à§‡à¦–à¦¾à¦“'; rerender(); };\nconst section = (title) => {\nconst sec = document.createElement('div'); sec.className = 'card story bkl'; sec.style.marginTop = '14px'; sec._lines = [];\nsec.innerHTML = '<div class=\"row\" style=\"justify-content:space-between\"><h3>' + esc(title) + '</h3><button class=\"btn sm ghost bkPlay\">â–¶ à¦ªà§à¦°à§‹à¦Ÿà¦¾ à¦¶à§‹à¦¨à§‹</button></div><ol class=\"lines\"></ol><div class=\"bkSt small mute\"></div>';\nsec.querySelector('.bkPlay').onclick = () => playLines(sec, sec._lines);\nout.appendChild(sec); return sec;\n};\nconst add = (sec, lines) => { const ol = sec.querySelector('ol'), k0 = sec._lines.length; sec._lines = sec._lines.concat(lines); ol.insertAdjacentHTML('beforeend', lines.map((l, i) => lineHtml(l, k0 + i)).join('')); };\n// key/difficult words of a lesson, with pronunciation + meaning (no duplicates)\nconst addWords = (sec, words) => {\nif (!words || !words.length) return;\nconst seen = sec._words || (sec._words = new Set());\nconst fresh = words.filter(w => w && w.w && !seen.has(String(w.w).toLowerCase()));\nfresh.forEach(w => seen.add(String(w.w).toLowerCase()));\nif (!fresh.length) return;\nlet wb = sec.querySelector('.bk-words');\nif (!wb) { wb = document.createElement('div'); wb.className = 'bk-words'; wb.innerHTML = '<b class=\"small\">ðŸ”‘ à¦•à¦
à¦¿à¦¨ à¦¶à¦¬à§à¦¦ — à¦‰à¦šà§à¦šà¦¾à¦°à¦£ à¦“ à¦…à¦°à§à¦¥</b><div class=\"bk-wl\"></div>'; sec.appendChild(wb); }\nwb.querySelector('.bk-wl').insertAdjacentHTML('beforeend', fresh.map(w => '<div class=\"bk-wi\"><b>' + esc(w.w) + '</b>' + (w.pron ? ' <span class=\"pr\">ðŸ—£ ' + esc(w.pron) + '</span>' : '') + (w.bn ? ' — ' + esc(w.bn) : '') + '</div>').join(''));\n};\nif (!SITE.aiOn) { inp.innerHTML = '<p class=\"notice\">AI à¦à¦–à¦¨ à¦šà¦¾à¦²à§ à¦¨à§‡à¦‡à¥¤ à¦¶à¦¿à¦•à§à¦·à¦•à¦•à§‡ à¦¬à¦²à§‹à¥¤</p>'; return; }\n\nif (mode === 'pdf') {\ninp.innerHTML = '<label for=\"bkSel\">à¦¬à¦‡ à¦¬à¦¾à¦›à¦¾à¦‡ à¦•à¦°à§‹</label><select id=\"bkSel\"><option value=\"\">à¦²à§‹à¦¡ à¦¹à¦šà§à¦›à§‡â€¦</option></select><div id=\"bkToc\" style=\"margin-top:10px\"></div>' +\n'<label for=\"bkL\" style=\"margin-top:10px\">à¦•à§‹à¦¨ Lesson? (à¦¯à§‡à¦®à¦¨: <b>2, 3, 4</b> à¦¬à¦¾ <b>2-4</b>)</label><input type=\"text\" id=\"bkL\" placeholder=\"2, 3, 4\"><div class=\"row\" style=\"gap:8px;margin-top:10px\"><button class=\"btn warm\" id=\"bkGo\">ðŸ” à¦²à¦¾à¦‡à¦¨ à¦§à¦°à§‡ à¦¬à¦¾à¦‚à¦²à¦¾ à¦•à¦°à§‹</button><button class=\"btn ghost\" id=\"bkT\">ðŸ“‘ Lesson à¦à¦° à¦¤à¦¾à¦²à¦¿à¦•à¦¾ à¦¦à§‡à¦–à¦¾à¦“</button></div>';\nconst sel = inp.querySelector('#bkSel');\nconst fill = list => {\nconst en = list.filter(p => /english/i.test(p.subj + ' ' + p.title)), rest = list.filter(p => !en.includes(p));\nsel.innerHTML = list.length ? en.concat(rest).map(p => '<option value=\"' + esc(p.id) + '\">' + (en.includes(p) ? 'ðŸ‡¬ðŸ‡§ ' : 'ðŸ“„ ') + esc(p.title) + '</option>').join('') : '<option value=\"\">à¦¶à¦¿à¦•à§à¦·à¦• à¦à¦–à¦¨à§‹ à¦•à§‹à¦¨à§‹ PDF à¦¦à§‡à¦¨à¦¨à¦¿</option>';\nconst last = store.get('bkPdf', ''); if (last && list.some(p => p.id === last)) sel.value = last;\n};\nconst cp = store.get('pdfs', null); if (cp) fill(cp);\napi('listPdfs').then(l => { store.set('pdfs', l); fill(l); }).catch(() => {});\nsel.onchange = () => { store.set('bkPdf', sel.value); inp.querySelector('#bkToc').innerHTML = ''; };\nconst showToc = async () => {\nconst id = sel.value; if (!id) return; const box = inp.querySelector('#bkToc'), b = inp.querySelector('#bkT');\nb.disabled = true; const stop = ticker(b, 'â³ à¦¬à¦‡ à¦ªà¦¡à¦¼à¦›à§‡â€¦');\ntry {\nconst toc = BOOKMEM['toc' + id] || (BOOKMEM['toc' + id] = await api('bookToc', id, me.roll || '', me.token || ''));\nbox.innerHTML = '<p class=\"small mute\" style=\"margin:0 0 6px\">à¦Ÿà§à¦¯à¦¾à¦ª à¦•à¦°à§‡ Lesson à¦¬à¦¾à¦›à¦¾à¦‡ à¦•à¦°à§‹:</p><div class=\"row\" style=\"gap:6px\">' + toc.map(t => '<button class=\"mchip bkc\" data-n=\"' + esc(t.n) + '\" title=\"' + esc(t.title) + '\"><b>' + esc(t.n) + '</b> ' + esc(t.title.slice(0, 28)) + '</button>').join('') + '</div>';\nbox.querySelectorAll('.bkc').forEach(c => c.onclick = () => { c.classList.toggle('on'); inp.querySelector('#bkL').value = [...box.querySelectorAll('.bkc.on')].map(x => x.dataset.n).join(', '); });\n} catch (e) { box.innerHTML = '<p class=\"notice err\">' + esc(e.message) + '</p>'; }\nstop(); b.disabled = false; b.textContent = 'ðŸ“‘ Lesson à¦à¦° à¦¤à¦¾à¦²à¦¿à¦•à¦¾ à¦¦à§‡à¦–à¦¾à¦“';\n};\ninp.querySelector('#bkT').onclick = showToc;\ninp.querySelector('#bkGo').onclick = async () => {\nconst id = sel.value, ls = parseLessons(inp.querySelector('#bkL').value), go = inp.querySelector('#bkGo');\nif (!id) { toast('à¦†à¦—à§‡ à¦¬à¦‡ à¦¬à¦¾à¦›à¦¾à¦‡ à¦•à¦°à§‹'); return; }\nif (!ls.length) { toast('Lesson à¦¨à¦®à§à¦¬à¦° à¦²à§‡à¦–à§‹, à¦¯à§‡à¦®à¦¨: 2, 3'); inp.querySelector('#bkL').focus(); return; }\nstore.set('bkPdf', id); out.innerHTML = ''; go.disabled = true;\nfor (const n of ls) {\nconst sec = section('Lesson ' + n), st = sec.querySelector('.bkSt');\nfor (let part = 1; part <= 12; part++) {\nconst k = id + '|' + n.toLowerCase() + '|' + part; const t0 = Date.now();\nconst tick = setInterval(() => { st.textContent = 'â³ AI Lesson ' + n + (part > 1 ? ' à¦à¦° à¦†à¦°à§‹ à¦²à¦¾à¦‡à¦¨' : '') + ' à¦¬à¦¾à¦¨à¦¾à¦šà§à¦›à§‡â€¦ ' + Math.round((Date.now() - t0) / 1000) + 's'; }, 500);\ntry {\nconst r = BOOKMEM[k] || (BOOKMEM[k] = await api('bookLesson', id, n, part, me.roll || '', me.token || ''));\nclearInterval(tick);\nif (part === 1 && r.title) sec.querySelector('h3').textContent = 'Lesson ' + n + ' Â· ' + r.title;\nadd(sec, r.lines); st.textContent = '';\nif (!r.more || !r.lines.length) { st.textContent = 'âœ“ Lesson ' + n + ' à¦¶à§‡à¦· Â· ' + sec._lines.length + ' à¦²à¦¾à¦‡à¦¨'; break; }\n} catch (e) { clearInterval(tick); st.innerHTML = '<span style=\"color:var(--bad)\">' + esc(e.message) + '</span>'; break; }\n}\n}\nmarkStudied(); go.disabled = false;\n};\n} else if (mode === 'mypdf') {\ninp.innerHTML =\n'<p class=\"small mute\" style=\"margin:0 0 8px\">ðŸ“± à¦¤à§‹à¦®à¦¾à¦° PDF à¦¶à§à¦§à§ <b>à¦¤à§‹à¦®à¦¾à¦° à¦«à§‹à¦¨à§‡à¦‡</b> à¦¥à¦¾à¦•à¦¬à§‡, à¦¸à¦¾à¦°à§à¦­à¦¾à¦°à§‡ à¦¯à¦¾à¦¬à§‡ à¦¨à¦¾à¥¤ à¦à¦•à¦¬à¦¾à¦° à¦¬à¦¾à¦¨à¦¾à¦¨à§‹ Lesson à¦«à§‹à¦¨à§‡ à¦¸à§‡à¦­ à¦¥à¦¾à¦•à¦¬à§‡, à¦ªà¦°à§‡ à¦¸à¦¾à¦¥à§‡ à¦¸à¦¾à¦¥à§‡ à¦–à§à¦²à¦¬à§‡à¥¤ (à¦²à§‡à¦–à¦¾-PDF à¦¦à¦¾à¦“, à¦›à¦¬à¦¿-à¦¸à§à¦•à§à¦¯à¦¾à¦¨ à¦¨à¦¯à¦¼à¥¤)</p>' +\n'<div class=\"row\" style=\"gap:8px;align-items:center\"><label class=\"btn\" style=\"margin:0\">ðŸ“Ž PDF à¦¬à¦¾à¦›à¦¾à¦‡ à¦•à¦°à§‹<input type=\"file\" id=\"mpdfF\" accept=\"application/pdf,.pdf\" hidden></label><span class=\"small\" id=\"mpdfN\">à¦•à§‹à¦¨à§‹ à¦«à¦¾à¦‡à¦² à¦¨à§‡à¦‡</span></div>' +\n'<div id=\"mpdfSaved\" style=\"margin-top:12px\"></div>' +\n'<div id=\"mpdfWork\" class=\"hide\" style=\"margin-top:12px\"><label for=\"mpdfL\">à¦•à§‹à¦¨ à¦…à¦‚à¦¶ à¦¬à¦¾à¦›à¦¾à¦‡ à¦•à¦°à¦¬à§‡?</label><div id=\"mpdfChips\" style=\"margin:8px 0\"></div><button class=\"btn warm\" id=\"mpdfGo\">ðŸ” à¦²à¦¾à¦‡à¦¨ à¦§à¦°à§‡ à¦¬à¦¾à¦‚à¦²à¦¾ à¦•à¦°à§‹</button></div>';\nconst savedBox = inp.querySelector('#mpdfSaved');\nlet CUR = null, parts = [];\nconst splitParts = text => {\nconst t = String(text || '').trim();\nconst re = /^\\s*((?:lesson|unit|chapter|à¦ªà¦¾à¦
|à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼)\\s*[-:.]?\\s*\\d+[^\\n]*)$/gim, idx = []; let m;\nwhile ((m = re.exec(t))) idx.push([m.index, m[1].trim()]);\nreturn idx.length ? idx.map(([a, h], i) => ({ h: h.slice(0, 60), body: t.slice(a + h.length, i + 1 < idx.length ? idx[i + 1][0] : t.length).trim() })).filter(p => p.body) : (t ? [{ h: 'à¦ªà§à¦°à§‹ PDF', body: t }] : []);\n};\nconst showParts = () => {\ninp.querySelector('#mpdfWork').classList.remove('hide');\nconst box = inp.querySelector('#mpdfChips');\nbox.innerHTML = parts.length > 1 ? '<p class=\"small mute\" style=\"margin:0 0 6px\">à¦Ÿà§à¦¯à¦¾à¦ª à¦•à¦°à§‡ à¦…à¦‚à¦¶ à¦¬à¦¾à¦›à¦¾à¦‡ à¦•à¦°à§‹ (à¦¨à¦¾ à¦•à¦°à¦²à§‡ à¦¸à¦¬ à¦…à¦‚à¦¶):</p>' + parts.map((p, i) => '<button class=\"mchip mpc\" data-i=\"' + i + '\">' + esc(p.h) + '</button>').join(' ') : '<span class=\"small mute\">' + (parts.length ? 'à§§à¦Ÿà¦¾ à¦…à¦‚à¦¶ à¦ªà¦¾à¦“à¦¯à¦¼à¦¾ à¦—à§‡à¦›à§‡à¥¤' : 'à¦•à§‹à¦¨à§‹ à¦²à§‡à¦–à¦¾ à¦ªà¦¾à¦“à¦¯à¦¼à¦¾ à¦¯à¦¾à¦¯à¦¼à¦¨à¦¿à¥¤') + '</span>';\nbox.querySelectorAll('.mpc').forEach(c => c.onclick = () => c.classList.toggle('on'));\n};\nconst openPdf = async k => {\nconst rec = await PDB.get('txt_' + k); if (!rec) return toast('à¦à¦‡ PDF à¦†à¦° à¦ªà¦¾à¦“à¦¯à¦¼à¦¾ à¦¯à¦¾à¦šà§à¦›à§‡ à¦¨à¦¾à¥¤');\nCUR = { k, name: rec.name }; inp.querySelector('#mpdfN').textContent = 'ðŸ“„ ' + rec.name;\nparts = splitParts(rec.text); showParts(); out.innerHTML = '';\n};\nconst delPdf = async k => { await PDB.del('txt_' + k); const list = ((await PDB.get('list')) || []).filter(p => p.k !== k); await PDB.set('list', list); if (CUR && CUR.k === k) { CUR = null; inp.querySelector('#mpdfWork').classList.add('hide'); } };\nconst listSaved = async () => {\nconst list = (await PDB.get('list')) || [];\nsavedBox.innerHTML = list.length ? '<div class=\"small mute\" style=\"margin-bottom:6px\">ðŸ“± à¦à¦‡ à¦«à§‹à¦¨à§‡ à¦¸à§‡à¦­ à¦•à¦°à¦¾ PDF:</div>' + list.map(p => '<div class=\"row\" style=\"gap:8px;justify-content:space-between;border:1px solid var(--line);border-radius:12px;padding:8px 12px;margin-bottom:6px\"><button class=\"btn sm ghost mpOpen\" data-k=\"' + esc(p.k) + '\" style=\"flex:1;justify-content:flex-start\">ðŸ“„ ' + esc(p.name) + '</button><button class=\"btn sm danger mpDel\" data-k=\"' + esc(p.k) + '\">ðŸ—‘</button></div>').join('') : '';\nsavedBox.querySelectorAll('.mpOpen').forEach(b => b.onclick = () => openPdf(b.dataset.k));\nsavedBox.querySelectorAll('.mpDel').forEach(b => b.onclick = async () => { await delPdf(b.dataset.k); listSaved(); });\n};\nlistSaved();\ninp.querySelector('#mpdfF').onchange = async e => {\nconst f = e.target.files[0]; if (!f) return;\nif (f.size > 25 * 1024 * 1024) { toast('à¦«à¦¾à¦‡à¦²à¦Ÿà¦¿ à§¨à§« MB à¦à¦° à¦¬à§‡à¦¶à¦¿ — à¦›à§‹à¦Ÿ PDF à¦¦à¦¾à¦“à¥¤'); e.target.value = ''; return; }\nconst nEl = inp.querySelector('#mpdfN'); nEl.textContent = 'â³ PDF à¦ªà¦¡à¦¼à¦›à¦¿â€¦';\ntry {\nconst text = await pdfToText(f, (i, n) => { nEl.textContent = 'â³ PDF à¦ªà¦¡à¦¼à¦›à¦¿â€¦ à¦ªà§ƒà¦·à§à¦
à¦¾ ' + i + '/' + n; });\nif (!text || text.replace(/\\s/g, '').length < 20) throw new Error('à¦à¦‡ PDF à¦¥à§‡à¦•à§‡ à¦²à§‡à¦–à¦¾ à¦ªà¦¡à¦¼à¦¾ à¦—à§‡à¦² à¦¨à¦¾ (à¦¹à¦¯à¦¼à¦¤à§‹ à¦›à¦¬à¦¿-à¦¸à§à¦•à§à¦¯à¦¾à¦¨)à¥¤ à¦²à§‡à¦–à¦¾-PDF à¦¦à¦¾à¦“, à¦¬à¦¾ \"à¦¨à¦¿à¦œà§‡à¦° à¦²à§‡à¦–à¦¾ paste\" à¦Ÿà§à¦¯à¦¾à¦¬ à¦¬à§à¦¯à¦¬à¦¹à¦¾à¦° à¦•à¦°à§‹à¥¤');\nconst k = 'f' + Date.now();\nawait PDB.set('txt_' + k, { name: f.name, text, when: Date.now() });\nconst list = (await PDB.get('list')) || []; list.unshift({ k, name: f.name }); while (list.length > 20) { const old = list.pop(); await PDB.del('txt_' + old.k); } await PDB.set('list', list);\nnEl.textContent = 'ðŸ“„ ' + f.name; CUR = { k, name: f.name }; parts = splitParts(text); showParts(); listSaved(); out.innerHTML = '';\n} catch (err) { nEl.textContent = 'à¦•à§‹à¦¨à§‹ à¦«à¦¾à¦‡à¦² à¦¨à§‡à¦‡'; toast(err.message); }\ne.target.value = '';\n};\ninp.querySelector('#mpdfGo').onclick = async () => {\nif (!CUR) return toast('à¦†à¦—à§‡ à¦à¦•à¦Ÿà¦¾ PDF à¦¦à¦¾à¦“');\nconst picked = [...inp.querySelectorAll('#mpdfChips .mpc.on')].map(c => parts[+c.dataset.i]);\nconst use = picked.length ? picked : parts; if (!use.length) return toast('à¦•à§‹à¦¨à§‹ à¦²à§‡à¦–à¦¾ à¦¨à§‡à¦‡');\nconst go = inp.querySelector('#mpdfGo'); go.disabled = true; out.innerHTML = '';\nfor (const p of use) {\nconst cacheKey = 'les_' + CUR.k + '_' + p.h;\nconst sec = section(p.h), st = sec.querySelector('.bkSt');\nconst cached = await PDB.get(cacheKey); // made before â†’ opens instantly, no AI call, no server\nif (cached && cached.lines && cached.lines.length) { add(sec, cached.lines); if (cached.words) addWords(sec, cached.words); st.textContent = 'âœ“ ' + sec._lines.length + ' à¦²à¦¾à¦‡à¦¨ (à¦«à§‹à¦¨à§‡ à¦¸à§‡à¦­ à¦•à¦°à¦¾)'; continue; }\nconst sents = p.body.replace(/\\s+/g, ' ').match(/[^.!?à¥¤]+[.!?à¥¤]+[\"')\\]]*|\\S[^.!?à¥¤]*$/g) || [p.body];\nconst chunks = []; let cur = '';\nsents.forEach(s => { if ((cur + ' ' + s).length > 1400 && cur) { chunks.push(cur); cur = s; } else cur = (cur + ' ' + s).trim(); }); if (cur) chunks.push(cur);\nconst allWords = [];\nfor (let c = 0; c < chunks.length && c < 40; c++) {\nst.textContent = 'â³ ' + (c + 1) + ' / ' + chunks.length + ' à¦…à¦‚à¦¶ à¦¬à¦¾à¦¨à¦¾à¦šà§à¦›à§‡â€¦';\ntry { const r = await api('englishAI', 'lines', chunks[c], 'easy', me.roll || '', me.token || ''); add(sec, r.lines); if (r.words) { allWords.push(...r.words); addWords(sec, r.words); } }\ncatch (e) { st.innerHTML = '<span style=\"color:var(--bad)\">' + esc(e.message) + '</span>'; break; }\n}\nif (!st.querySelector('span')) { st.textContent = 'âœ“ à¦¶à§‡à¦· Â· ' + sec._lines.length + ' à¦²à¦¾à¦‡à¦¨ Â· ðŸ“± à¦«à§‹à¦¨à§‡ à¦¸à§‡à¦­ à¦¹à¦²à§‹'; try { await PDB.set(cacheKey, { lines: sec._lines, words: allWords }); } catch (e) {} }\n}\nmarkStudied(); go.disabled = false;\n};\n} else {\ninp.innerHTML = '<textarea id=\"bkTx\" rows=\"8\" placeholder=\"à¦ªà§à¦°à§‹ à¦¬à¦‡/à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼à§‡à¦° à¦²à§‡à¦–à¦¾ paste à¦•à¦°à§‹à¥¤ à¦²à§‡à¦–à¦¾à¦¯à¦¼ "Lesson 1", "Lesson 2" à¦¬à¦¾ "Unit 3" à¦à¦°à¦•à¦® à¦¶à¦¿à¦°à§‹à¦¨à¦¾à¦® à¦¥à¦¾à¦•à¦²à§‡ à¦†à¦²à¦¾à¦¦à¦¾ à¦†à¦²à¦¾à¦¦à¦¾ Lesson à¦§à¦°à¦¾ à¦¹à¦¬à§‡à¥¤\">' + esc(store.get('bkText', '')) + '</textarea>' +\n'<div class=\"row\" style=\"gap:8px;margin-top:10px\"><button class=\"btn ghost\" id=\"bkSp\">âœ‚ï¸ Lesson à¦­à¦¾à¦— à¦•à¦°à§‹</button><span class=\"small mute\" id=\"bkCnt\"></span></div><div id=\"bkChips\" style=\"margin-top:10px\"></div><button class=\"btn warm hide\" id=\"bkGo2\" style=\"margin-top:10px\">ðŸ” à¦¬à¦¾à¦›à¦¾à¦‡ à¦•à¦°à¦¾ Lesson à¦²à¦¾à¦‡à¦¨ à¦§à¦°à§‡ à¦¬à¦¾à¦‚à¦²à¦¾ à¦•à¦°à§‹</button>';\nconst tx = inp.querySelector('#bkTx');\nlet parts = [];\nconst split = () => {\nconst t = tx.value.trim(); store.set('bkText', t.slice(0, 60000));\nconst re = /^\\s*((?:lesson|unit|chapter)\\s*[-:.]?\\s*\\d+[^\\n]*)$/gim, idx = []; let m;\nwhile ((m = re.exec(t))) idx.push([m.index, m[1].trim()]);\nparts = idx.length ? idx.map(([a, h], i) => ({ h: h.slice(0, 60), body: t.slice(a + h.length, i + 1 < idx.length ? idx[i + 1][0] : t.length).trim() })).filter(p => p.body) : (t ? [{ h: 'à¦ªà§à¦°à§‹ à¦²à§‡à¦–à¦¾', body: t }] : []);\ninp.querySelector('#bkCnt').textContent = parts.length ? parts.length + ' à¦Ÿà¦¾ à¦…à¦‚à¦¶ à¦ªà¦¾à¦“à¦¯à¦¼à¦¾ à¦—à§‡à¦›à§‡' : '';\ninp.querySelector('#bkChips').innerHTML = parts.map((p, i) => '<button class=\"mchip bkc' + (parts.length === 1 ? ' on' : '') + '\" data-i=\"' + i + '\">' + esc(p.h) + '</button>').join(' ');\ninp.querySelectorAll('#bkChips .bkc').forEach(c => c.onclick = () => c.classList.toggle('on'));\ninp.querySelector('#bkGo2').classList.toggle('hide', !parts.length);\n};\ninp.querySelector('#bkSp').onclick = split;\nif (tx.value) split();\ninp.querySelector('#bkGo2').onclick = async () => {\nconst pick = [...inp.querySelectorAll('#bkChips .bkc.on')].map(c => parts[+c.dataset.i]);\nif (!pick.length) { toast('à¦…à¦¨à§à¦¤à¦¤ à¦à¦•à¦Ÿà¦¾ Lesson à¦¬à¦¾à¦›à¦¾à¦‡ à¦•à¦°à§‹'); return; }\nconst go = inp.querySelector('#bkGo2'); go.disabled = true; out.innerHTML = '';\nfor (const p of pick) {\nconst sec = section(p.h), st = sec.querySelector('.bkSt');\nconst sents = p.body.replace(/\\s+/g, ' ').match(/[^.!?à¥¤]+[.!?à¥¤]+[\"')\\]]*|\\S[^.!?à¥¤]*$/g) || [p.body];\nconst chunks = []; let cur = '';\nsents.forEach(s => { if ((cur + ' ' + s).length > 1400 && cur) { chunks.push(cur); cur = s; } else cur = (cur + ' ' + s).trim(); }); if (cur) chunks.push(cur);\nfor (let c = 0; c < chunks.length && c < 40; c++) {\nst.textContent = 'â³ ' + (c + 1) + ' / ' + chunks.length + ' à¦…à¦‚à¦¶ à¦¬à¦¾à¦¨à¦¾à¦šà§à¦›à§‡â€¦';\ntry { const r = await api('englishAI', 'lines', chunks[c], 'easy', me.roll || '', me.token || ''); add(sec, r.lines); }\ncatch (e) { st.innerHTML = '<span style=\"color:var(--bad)\">' + esc(e.message) + '</span>'; break; }\n}\nif (!st.querySelector('span')) st.textContent = 'âœ“ à¦¶à§‡à¦· Â· ' + sec._lines.length + ' à¦²à¦¾à¦‡à¦¨';\n}\nmarkStudied(); go.disabled = false;\n};\n}\n}\n\n/* ================= ðŸ§
 à¦®à¦¨à§‡ à¦°à¦¾à¦–à¦¾à¦° à¦›à¦¨à§à¦¦ (AI) ================= */\nasync function memoPage() {\nstopTimer(); await siteReady; paintNav('memo');\nhero('ðŸ§
 à¦®à¦¨à§‡ à¦°à¦¾à¦–à¦¾à¦° à¦›à¦¨à§à¦¦', 'à¦•à¦
à¦¿à¦¨ à¦ªà¦¡à¦¼à¦¾ à¦¦à¦¾à¦“, AI à¦¸à¦¹à¦œ à¦›à¦¨à§à¦¦, à¦®à¦¨à§‡ à¦°à¦¾à¦–à¦¾à¦° à¦•à§‹à¦¡ à¦†à¦° à¦®à¦œà¦¾à¦° à¦•à§Œà¦¶à¦² à¦¬à¦¾à¦¨à¦¿à¦¯à¦¼à§‡ à¦¦à§‡à¦¬à§‡à¥¤ à¦ªà§à¦°à¦¤à¦¿à¦Ÿà¦¾ à¦²à¦¾à¦‡à¦¨ à¦•à§‹à¦¨ à¦¤à¦¥à§à¦¯ à¦®à¦¨à§‡ à¦•à¦°à¦¾à¦¯à¦¼ à¦¸à§‡à¦Ÿà¦¾à¦“ à¦¬à¦²à§‡ à¦¦à§‡à¦¬à§‡à¥¤', false);\nif (!SITE.aiOn) { app.innerHTML = '<div class=\"lift card empty\">AI à¦à¦–à¦¨ à¦šà¦¾à¦²à§ à¦¨à§‡à¦‡à¥¤ à¦¶à¦¿à¦•à§à¦·à¦•à¦•à§‡ à¦¬à¦²à§‹à¥¤</div>'; return; }\nconst saved = store.get('memos', []);\nconst samples = ['à¦°à¦‚à¦§à¦¨à§à¦° à§­à¦Ÿà¦¿ à¦°à¦‚ à¦•à§à¦°à¦®à¦¾à¦¨à§à¦¸à¦¾à¦°à§‡', 'à¦ªà¦°à§à¦¯à¦¾à¦¯à¦¼ à¦¸à¦¾à¦°à¦£à¦¿à¦° à¦ªà§à¦°à¦¥à¦® à§¨à§¦à¦Ÿà¦¿ à¦®à§Œà¦²', 'à¦¬à¦¾à¦‚à¦²à¦¾à¦¦à§‡à¦¶à§‡à¦° à§®à¦Ÿà¦¿ à¦¬à¦¿à¦­à¦¾à¦—', 'à¦®à¦¾à¦¨à¦¬à¦¦à§‡à¦¹à§‡à¦° à§¬à¦Ÿà¦¿ à¦ªà§à¦°à¦§à¦¾à¦¨ à¦¤à¦¨à§à¦¤à§à¦°', 'Tense à¦à¦° à§§à§¨à¦Ÿà¦¿ à¦°à§‚à¦ª', 'à¦¨à¦¿à¦‰à¦Ÿà¦¨à§‡à¦° à¦—à¦¤à¦¿à¦° à¦¤à¦¿à¦¨à¦Ÿà¦¿ à¦¸à§‚à¦¤à§à¦°'];\napp.innerHTML = '<div class=\"lift paper\"><div class=\"card\"><label for=\"mT\"><b>à¦•à§€ à¦®à¦¨à§‡ à¦°à¦¾à¦–à¦¤à§‡ à¦šà¦¾à¦“?</b> (à¦…à¦§à§à¦¯à¦¾à¦¯à¦¼à§‡à¦° à¦…à¦‚à¦¶, à¦¤à¦¾à¦²à¦¿à¦•à¦¾, à¦¸à¦‚à¦œà§à¦žà¦¾, à¦¸à§‚à¦¤à§à¦°, à¦¸à¦¾à¦²-à¦¤à¦¾à¦°à¦¿à¦–â€¦)</label><textarea id=\"mT\" rows=\"6\" placeholder=\"à¦¯à§‡à¦®à¦¨: à¦ªà¦°à§à¦¯à¦¾à¦¯à¦¼ à¦¸à¦¾à¦°à¦£à¦¿à¦° à¦ªà§à¦°à¦¥à¦® à§¨à§¦à¦Ÿà¦¿ à¦®à§Œà¦²: H, He, Li, Be, B, C, N, O, F, Ne, Na, Mg, Al, Si, P, S, Cl, Ar, K, Ca\"></textarea>' +\n'<div class=\"row\" style=\"gap:6px;margin-top:8px\">' + samples.map(s => '<button class=\"mchip\" data-ms2=\"' + esc(s) + '\">' + esc(s) + '</button>').join('') + '</div>' +\n'<button class=\"btn warm\" id=\"mGo\" style=\"margin-top:12px\">ðŸ§
 à¦›à¦¨à§à¦¦ à¦“ à¦•à§Œà¦¶à¦² à¦¬à¦¾à¦¨à¦¾à¦“</button></div><div id=\"mOut\"></div>' +\n(saved.length ? '<div class=\"card\" style=\"margin-top:18px\"><b>ðŸ“Œ à¦†à¦—à§‡ à¦¬à¦¾à¦¨à¦¾à¦¨à§‹</b><div class=\"row\" style=\"gap:6px;margin-top:8px\">' + saved.map((m, i) => '<button class=\"mchip\" data-mo=\"' + i + '\">' + esc(m.d.title || m.q.slice(0, 30)) + '</button>').join('') + '</div></div>' : '') + '</div>';\nconst T = document.getElementById('mT'), out = document.getElementById('mOut');\napp.querySelectorAll('[data-ms2]').forEach(c => c.onclick = () => { T.value = c.dataset.ms2; T.focus(); });\napp.querySelectorAll('[data-mo]').forEach(c => c.onclick = () => { const m = saved[+c.dataset.mo]; T.value = m.q; showMemo(out, m.d); });\napp.onclick = e => { const s = e.target.closest('[data-say]'); if (s) speak(s.dataset.say, s.dataset.slow ? 0.55 : undefined); };\ndocument.getElementById('mGo').onclick = async () => {\nconst q = T.value.trim(); if (q.length < 3) { T.focus(); toast('à¦†à¦—à§‡ à¦¬à¦¿à¦·à¦¯à¦¼à¦Ÿà¦¾ à¦²à§‡à¦–à§‹'); return; }\nconst b = document.getElementById('mGo'), me = getMe(); b.disabled = true; const stop = ticker(b, 'â³ AI à¦›à¦¨à§à¦¦ à¦¬à¦¾à¦¨à¦¾à¦šà§à¦›à§‡â€¦');\nout.innerHTML = '<div class=\"card\" style=\"margin-top:14px\"><div class=\"skel\"></div><div class=\"skel\"></div><div class=\"skel\" style=\"width:60%\"></div></div>';\ntry {\nconst d = await api('memoryAI', q, me.roll || '', me.token || '');\nconst list = [{ q, d }].concat(store.get('memos', []).filter(m => m.q !== q)).slice(0, 10); store.set('memos', list);\nshowMemo(out, d); markStudied();\n} catch (e) { out.innerHTML = '<p class=\"notice err\" style=\"margin-top:14px\">' + esc(e.message) + '</p>'; }\nstop(); b.disabled = false; b.textContent = 'ðŸ§
 à¦†à¦¬à¦¾à¦° à¦¨à¦¤à§à¦¨ à¦•à¦°à§‡ à¦¬à¦¾à¦¨à¦¾à¦“';\n};\n}\nfunction showMemo(out, d) {\nconst text = [d.title, '', ...(d.rhymes || []).map(r => r.lines.map(x => x.l).join('\\n')), '', ...(d.codes || []).map(c => c.code + ' = ' + c.stands)].join('\\n');\nout.innerHTML = '<div class=\"memo\" style=\"margin-top:14px\"><h2>ðŸ§
 ' + esc(d.title || 'à¦®à¦¨à§‡ à¦°à¦¾à¦–à¦¾à¦° à¦•à§Œà¦¶à¦²') + '</h2>' +\n(d.rhymes || []).map((r, i) => '<div class=\"card rhyme\"><span class=\"tag\">ðŸŽµ à¦›à¦¨à§à¦¦ ' + (i + 1) + '</span><div class=\"rh-lines\">' + r.lines.map(x => '<div class=\"rh\"><b>' + esc(x.l) + '</b>' + (x.why ? '<span>ðŸ‘‰ ' + esc(x.why) + '</span>' : '') + '</div>').join('') + '</div>' + (r.meaning ? '<p class=\"small mute\" style=\"margin:8px 0 0\">ðŸ“Œ ' + esc(r.meaning) + '</p>' : '') + '</div>').join('') +\n(d.codes && d.codes.length ? '<div class=\"card\"><h3>ðŸ”‘ à¦®à¦¨à§‡ à¦°à¦¾à¦–à¦¾à¦° à¦•à§‹à¦¡</h3>' + d.codes.map(c => '<div class=\"mcode\"><b>' + esc(c.code) + '</b><span>' + esc(c.stands) + '</span></div>').join('') + '</div>' : '') +\n(d.points && d.points.length ? '<div class=\"card\"><h3>âœ… à¦¯à¦¾ à¦…à¦¬à¦¶à§à¦¯à¦‡ à¦®à¦¨à§‡ à¦°à¦¾à¦–à¦¬à§‡</h3><ol>' + d.points.map(p => '<li>' + mdLite(p) + '</li>').join('') + '</ol></div>' : '') +\n(d.tricks && d.tricks.length ? '<div class=\"card\"><h3>ðŸ’¡ à¦†à¦°à§‹ à¦•à§Œà¦¶à¦²</h3><ul>' + d.tricks.map(p => '<li>' + mdLite(p) + '</li>').join('') + '</ul></div>' : '') +\n(d.story ? '<div class=\"card\"><h3>ðŸ“– à¦›à§‹à¦Ÿà§à¦Ÿ à¦—à¦²à§à¦ªà§‡ à¦®à¦¨à§‡ à¦°à¦¾à¦–à§‹</h3><p style=\"white-space:pre-wrap\">' + esc(d.story) + '</p></div>' : '') +\n'<div class=\"row\" style=\"gap:8px;margin-top:12px\"><button class=\"btn ghost\" id=\"mCp\">ðŸ“‹ Copy</button><a class=\"btn ghost\" target=\"_blank\" rel=\"noopener\" href=\"https://wa.me/?text=' + encodeURIComponent(text) + '\">ðŸ’¬ WhatsApp à¦ à¦¶à§‡à¦¯à¦¼à¦¾à¦°</a><button class=\"btn ghost\" id=\"mPr\">ðŸ–¨ Print</button></div></div>';\nout.querySelector('#mCp').onclick = () => copyText(text);\nout.querySelector('#mPr').onclick = () => window.print();\nout.scrollIntoView({ behavior: 'smooth', block: 'start' });\n}\n\nfunction runQuiz(box, qs, title, onDone) {\nlet i = 0, score = 0;\nconst draw = () => {\nif (i >= qs.length) {\nconst p = Math.round(score * 100 / qs.length);\nbox.innerHTML = '<div class=\"card quizc done\"><div style=\"font-size:42px\">' + (p >= 80 ? 'ðŸ†' : p >= 70 ? 'ðŸŽ‰' : p >= 60 ? 'ðŸ‘' : 'ðŸ’ª') + '</div><h3>' + scoreMsg(p)[0] + '</h3><p>à¦¤à§à¦®à¦¿ à¦ªà§‡à¦¯à¦¼à§‡à¦›à§‹ <b>' + score + ' / ' + qs.length + '</b> (' + p + '%)à¥¤ ' + (p >= 70 ? 'à¦Ÿà¦ªà¦¿à¦•à¦Ÿà¦¾ à¦ªà¦¾à¦¸ à¦•à¦°à§‡à¦›à§‹! âœ“' : 'à§­à§¦% à¦ªà§‡à¦²à§‡ à¦Ÿà¦ªà¦¿à¦• à¦ªà¦¾à¦¸ à¦¹à¦¬à§‡à¥¤ à¦¬à§à¦¯à¦¾à¦–à§à¦¯à¦¾à¦—à§à¦²à§‹ à¦ªà¦¡à¦¼à§‡ à¦†à¦¬à¦¾à¦° à¦šà§‡à¦·à§à¦Ÿà¦¾ à¦•à¦°à§‹à¥¤') + '</p><button class=\"btn sm\" id=\"qAgain\">â†º à¦†à¦¬à¦¾à¦° à¦¦à¦¾à¦“</button></div>';\nif (p >= 70) confetti(); markStudied(); if (onDone) onDone(p);\nbox.querySelector('#qAgain').onclick = () => { i = 0; score = 0; draw(); }; return;\n}\nconst q = qs[i];\nbox.innerHTML = '<div class=\"card quizc\"><div class=\"row\" style=\"justify-content:space-between\"><span class=\"small mute\">' + esc(title) + '</span><span class=\"small\"><b>' + (i + 1) + '</b> / ' + qs.length + ' Â· âœ“ ' + score + '</span></div><div class=\"meter\" style=\"margin:6px 0 10px\"><i style=\"width:' + Math.round(i * 100 / qs.length) + '%;background:var(--teal2)\"></i></div><b style=\"display:block;margin:6px 0 4px;font-size:17px\">' + esc(q.q) + '</b>' + q.opts.map((o, j) => '<button class=\"opt qopt\" data-j=\"' + j + '\"><span class=\"bub\">' + LETTERS[j] + '</span><span>' + esc(o) + '</span></button>').join('') + '<div id=\"qExp\"></div></div>';\nbox.querySelectorAll('[data-j]').forEach(b => b.onclick = () => {\nconst j = +b.dataset.j, ok = j === q.correct; if (ok) score++;\nbox.querySelectorAll('[data-j]').forEach(x => { x.disabled = true; if (+x.dataset.j === q.correct) x.classList.add('right'); else if (x === b) x.classList.add('wrong'); });\nbox.querySelector('#qExp').innerHTML = '<div class=\"exp\" style=\"white-space:normal\">' + (ok ? 'âœ… à¦
à¦¿à¦•! ' : 'âŒ à¦¸à¦
à¦¿à¦• à¦‰à¦¤à§à¦¤à¦°: ' + LETTERS[q.correct] + '. ' + esc(q.opts[q.correct]) + 'à¥¤ ') + esc(q.exp || '') + '</div><button class=\"btn sm\" id=\"qNext\" style=\"margin-top:10px\">' + (i + 1 < qs.length ? 'à¦ªà¦°à§‡à¦° à¦ªà§à¦°à¦¶à§à¦¨ â†’' : 'à¦«à¦²à¦¾à¦«à¦² à¦¦à§‡à¦–à§‹') + '</button>';\nbox.querySelector('#qNext').onclick = () => { i++; draw(); };\n});\n};\ndraw();\n}\nfunction pathPane(P) {\nconst nextT = GRAM.find(g => !gPassed(g.id));\nP.innerHTML = (nextT ? '<div class=\"card nextup\"><div><span class=\"small mute\">à¦ªà¦°à§‡à¦° à¦§à¦¾à¦ª</span><h3>' + esc(nextT.t) + '</h3><div class=\"small mute\">' + esc(nextT.bn) + ' Â· ' + LEVELS.find(l => l[0] === nextT.lv)[2] + '</div></div><button class=\"btn warm\" data-tp=\"' + nextT.id + '\">à¦¶à§à¦°à§ à¦•à¦°à§‹ â†’</button></div>' : '<div class=\"card nextup\"><h3>ðŸ† à¦¸à¦¬ à¦Ÿà¦ªà¦¿à¦• à¦ªà¦¾à¦¸! à¦…à¦¸à¦¾à¦§à¦¾à¦°à¦£!</h3><p class=\"mute\">à¦à¦–à¦¨ \"à¦ªà¦¡à¦¼à§‹ à¦“ à¦¬à§à¦à§‹\" à¦†à¦° \"à¦²à§‡à¦–à¦¾ à¦ªà§à¦°à§à¦¯à¦¾à¦•à¦Ÿà¦¿à¦¸\" à¦¨à¦¿à¦¯à¦¼à¦®à¦¿à¦¤ à¦•à¦°à§‹à¥¤</p></div>') +\nLEVELS.map(([lv, ic, name, bn]) => {\nconst ts = GRAM.filter(g => g.lv === lv), ok = ts.filter(g => gPassed(g.id)).length, p = Math.round(ok * 100 / ts.length);\nreturn '<div class=\"card lvl\"><div class=\"row\" style=\"justify-content:space-between\"><h3>' + ic + ' ' + name + ' <span class=\"mute small\">Â· ' + bn + '</span></h3><span class=\"small\"><b>' + ok + '</b> / ' + ts.length + (p === 100 ? ' ðŸ…' : '') + '</span></div><div class=\"meter\" style=\"margin:8px 0 12px\"><i style=\"width:' + p + '%;background:var(--ok)\"></i></div><div class=\"tsteps\">' +\nts.map((g, k) => { const sc = gDone()[g.id]; return '<button class=\"tstep' + (gPassed(g.id) ? ' ok' : sc ? ' tried' : '') + (nextT && nextT.id === g.id ? ' cur' : '') + '\" data-tp=\"' + g.id + '\"><i>' + (gPassed(g.id) ? 'âœ“' : k + 1) + '</i><span><b>' + esc(g.t) + '</b><small>' + esc(g.bn) + (sc ? ' Â· à¦¸à§‡à¦°à¦¾ ' + sc + '%' : '') + '</small></span></button>'; }).join('') + '</div></div>';\n}).join('') +\n'<div class=\"card\"><h3>ðŸ“… à¦ªà§à¦°à¦¤à¦¿à¦¦à¦¿à¦¨à§‡à¦° à¦°à§à¦Ÿà¦¿à¦¨ (à§§à§«-à§¨à§¦ à¦®à¦¿à¦¨à¦¿à¦Ÿ)</h3><ol style=\"margin:8px 0 0;padding-left:22px;line-height:1.9\"><li>ðŸ“˜ à¦à¦•à¦Ÿà¦¾ Grammar à¦Ÿà¦ªà¦¿à¦• à¦ªà¦¡à¦¼à§‹ à¦†à¦° à¦ªà§à¦°à§à¦¯à¦¾à¦•à¦Ÿà¦¿à¦¸ à¦¦à¦¾à¦“</li><li>ðŸ”¤ à§«à¦Ÿà¦¾ à¦¨à¦¤à§à¦¨ à¦¶à¦¬à§à¦¦ à¦¶à§‡à¦–à§‹</li><li>ðŸ“– \"à¦ªà¦¡à¦¼à§‹ à¦“ à¦¬à§à¦à§‹\" à¦¤à§‡ à¦à¦•à¦Ÿà¦¾ à¦—à¦²à§à¦ª/à¦²à§‡à¦–à¦¾ à¦¶à§à¦¨à§‡ à¦¶à§à¦¨à§‡ à¦ªà¦¡à¦¼à§‹</li><li>âœï¸ à§©-à§« à¦²à¦¾à¦‡à¦¨ English à¦ à¦²à§‡à¦–à§‹, AI à¦¦à¦¿à¦¯à¦¼à§‡ à¦
à¦¿à¦• à¦•à¦°à¦¾à¦“</li></ol></div>';\nP.onclick = e => { const b = e.target.closest('[data-tp]'); if (b) topicView(P, b.dataset.tp); };\n}\n/* ================= ðŸ“— Grammar à¦¬à¦‡ (Masters English): à¦Ÿà¦ªà¦¿à¦• à¦§à¦°à§‡ à¦ªà§à¦°à§‹ à¦¬à¦‡, à¦²à¦¾à¦‡à¦¨ à¦§à¦°à§‡ à¦¬à¦¾à¦‚à¦²à¦¾, à¦¬à¦‡à¦¯à¦¼à§‡à¦° MCQ à¦¦à¦¿à¦¯à¦¼à§‡ à¦ªà¦°à§€à¦•à§à¦·à¦¾ ================= */\nconst GB = { list: null, qs: {}, pages: {} };\nconst gbProg = () => store.get('gbk', {}); // topic id â†’ { r: [read page idx], last, best }\nfunction gkSave(id, f) { const d = gbProg(); d[id] = Object.assign({ r: [], last: 0, best: 0 }, d[id] || {}); f(d[id]); store.set('gbk', d); }\nasync function gkList(force) {\nif (GB.list && !force) return GB.list;\nconst old = store.get('gbList', null);\nconst fresh = api('gramList').then(r => { GB.list = r; store.set('gbList', r); return r; });\nif (old && old.topics && old.topics.length && !force) { GB.list = old; fresh.catch(() => {}); return old; }\nreturn fresh;\n}\nfunction gbBookList() { const l = GB.list || store.get('gbList', null); if (!l || !l.topics || !l.topics.length) return []; const o = []; l.topics.forEach(t => { const b = t.book || l.name || 'Grammar'; if (b && !o.includes(b)) o.push(b); }); return o; }\nasync function gkPage(id, k) {\nconst key = id + '|' + k, ver = (GB.list && GB.list.ver) || '';\nif (GB.pages[key] && GB.pages[key].ver === ver) return GB.pages[key];\nconst lk = 'gpg_' + ver + '_' + key;\nconst cached = store.get(lk, null); // phone cache â†’ opens instantly, even after reload\nif (cached && cached.ver === ver) { GB.pages[key] = cached; const ks0 = Object.keys(GB.pages); if (ks0.length > 40) delete GB.pages[ks0[0]]; return cached; }\nconst r = await api('gramPage', id, k); r.ver = ver; GB.pages[key] = r;\nconst keys = Object.keys(GB.pages); if (keys.length > 40) delete GB.pages[keys[0]]; // keep memory small on cheap phones\ntry { store.set(lk, r); const idx = store.get('gpgKeys', []); idx.push(lk); while (idx.length > 30) { store.del(idx.shift()); } store.set('gpgKeys', idx); } catch (e) {}\nreturn r;\n}\nasync function gkQs(id) { if (!GB.qs[id]) GB.qs[id] = await api('gramQs', id); return GB.qs[id]; }\nconst gbPct = (t, p) => t.pages ? Math.round(((p && p.r) || []).length * 100 / t.pages) : 0;\n// group grammar topics into friendly sections (first match wins; works for any book)\nconst GB_GROUPS = [\n['voice', /voice|narration|\\bspeech\\b|indirect|\\bdirect\\b/],\n['verb', /tense|verb|auxiliar|\\bmodal|gerund|participle|infinitive|causative|subjunctive/],\n['writing', /composition|essay|letter|paragraph|applicat|dialogue|completing|translat|comprehension|punctuation|spelling|vocabular|idiom|phrase\\s*&|synonym|antonym|email|report|precis|paraphras|\\bcv\\b|writing/],\n['usage', /right form|agreement|correction|appropriate|degree|comparison|question\\s*tag|tag\\s*question|right use|parallel|concord/],\n['sentence', /sentence|clause|\\bphrase\\b|subject|predicate|transformation|conditional|\\bsimple\\b|\\bcomplex\\b|\\bcompound\\b/],\n['pos', /parts of speech|noun|pronoun|adjective|adverb|preposition|conjunction|interjection|article|determiner|number|gender|\\bcase\\b|\\bperson\\b/]\n];\nconst GB_GROUP_LABEL = { pos: 'Parts of Speech Â· à¦ªà¦¦ à¦ªà§à¦°à¦•à¦°à¦£', verb: 'Tense & Verb Â· à¦•à¦¾à¦² à¦“ à¦•à§à¦°à¦¿à¦¯à¦¼à¦¾', sentence: 'Sentence & Clause Â· à¦¬à¦¾à¦•à§à¦¯ à¦“ à¦•à§à¦²à¦œ', voice: 'Voice & Narration Â· à¦¬à¦¾à¦šà§à¦¯ à¦“ à¦‰à¦•à§à¦¤à¦¿', usage: 'Usage & Correction Â· à¦¬à§à¦¯à¦¬à¦¹à¦¾à¦° à¦“ à¦¶à§à¦¦à§à¦§à¦¿', writing: 'Writing & Composition Â· à¦°à¦šà¦¨à¦¾', other: 'à¦…à¦¨à§à¦¯à¦¾à¦¨à§à¦¯ à¦Ÿà¦ªà¦¿à¦• Â· Others' };\nconst GB_GROUP_ICON = { pos: 'ðŸ”¤', verb: 'â³', sentence: 'ðŸ§©', voice: 'ðŸ”„', usage: 'âœ…', writing: 'âœï¸', other: 'ðŸ“š' };\nfunction gbGroupOf(t) { const s = ((t.title || '') + ' ' + (t.bn || '')).toLowerCase(); if (/parts? of speech/.test(s)) return 'pos'; /* \"â€¦Parts of Speech\" is always à¦ªà¦¦ à¦ªà§à¦°à¦•à¦°à¦£, never Voice/Speech */ for (var i = 0; i < GB_GROUPS.length; i++) if (GB_GROUPS[i][1].test(s)) return GB_GROUPS[i][0]; return 'other'; }\nasync function gbookPane(P, book) {\nbook = book || null;\nP.innerHTML = '<div class=\"card empty\"><div class=\"typing\"><i></i><i></i><i></i></div> à¦¬à¦‡à¦¯à¦¼à§‡à¦° à¦Ÿà¦ªà¦¿à¦• à¦†à¦¸à¦›à§‡â€¦</div>';\nlet d;\ntry { d = await gkList(); } catch (e) { P.innerHTML = '<p class=\"notice err\">' + esc(e.message) + ' <button class=\"btn sm ghost\" id=\"gbR\">à¦†à¦¬à¦¾à¦° à¦šà§‡à¦·à§à¦Ÿà¦¾</button></p>'; P.querySelector('#gbR').onclick = () => gbookPane(P, book); return; }\nif (!d.topics.length) { P.innerHTML = '<div class=\"card empty\">ðŸ“— à¦¶à¦¿à¦•à§à¦·à¦• à¦à¦–à¦¨à§‹ Grammar à¦¬à¦‡ à¦¯à§‹à¦— à¦•à¦°à§‡à¦¨à¦¨à¦¿à¥¤ à¦à¦•à¦Ÿà§ à¦ªà¦°à§‡ à¦†à¦¬à¦¾à¦° à¦¦à§‡à¦–à§‹à¥¤</div>'; return; }\nconst bookOf = t => t.book || d.name || 'Grammar';\nconst topics = book ? d.topics.filter(t => bookOf(t) === book) : d.topics;\nif (book && !topics.length) return gbookPane(P, null); // this book no longer exists â†’ show all\nGB.book = book; // so a topic's \"â† back\" returns to this same book's tab\nconst pr = gbProg(), totalP = topics.reduce((a, t) => a + t.pages, 0), readP = topics.reduce((a, t) => a + Math.min(t.pages, ((pr[t.id] || {}).r || []).length), 0);\nconst lastKey = book ? 'gbLast_' + book : 'gbLast';\nconst lastId = store.get(lastKey, ''), last = topics.find(t => t.id === lastId);\nconst pct = Math.round(readP * 100 / Math.max(1, totalP));\nconst bookOrder = []; topics.forEach(t => { const b = bookOf(t); if (!bookOrder.includes(b)) bookOrder.push(b); });\nconst multiBook = !book && bookOrder.length > 1; // only the single legacy tab shows several books stacked\nP.innerHTML = '<div class=\"card gb-head\"><div class=\"ring\">' + ringSvg(pct, 'var(--teal2)') + '<b><span>' + pct + '%</span></b></div><div style=\"flex:1;min-width:180px\"><b>ðŸ“— ' + (book ? esc(book) : 'Grammar à¦¬à¦‡') + '</b><div class=\"small mute\">' + (multiBook ? bookOrder.length + ' à¦Ÿà¦¾ à¦¬à¦‡ Â· ' : '') + topics.length + ' à¦Ÿà¦¾ à¦Ÿà¦ªà¦¿à¦• Â· ' + totalP + ' à¦ªà§ƒà¦·à§à¦
à¦¾ Â· à¦¤à§à¦®à¦¿ à¦ªà¦¡à¦¼à§‡à¦›à§‹ ' + readP + ' à¦ªà§ƒà¦·à§à¦
à¦¾</div><div class=\"small mute\">' + (multiBook ? 'à¦¨à¦¿à¦šà§‡ à¦ªà§à¦°à¦¤à¦¿à¦Ÿà¦¾ à¦¬à¦‡ à¦†à¦²à¦¾à¦¦à¦¾ à¦¸à§‡à¦•à¦¶à¦¨à§‡ à¦†à¦›à§‡à¥¤ ' : '') + 'à¦Ÿà¦ªà¦¿à¦• à¦§à¦°à§‡ à¦ªà¦¡à¦¼à§‹, à¦ªà§à¦°à¦¤à¦¿à¦Ÿà¦¾ à¦²à¦¾à¦‡à¦¨à§‡à¦° à¦¨à¦¿à¦šà§‡ à¦…à¦¨à§à¦¯ à¦­à¦¾à¦·à¦¾à¦¯à¦¼ à¦…à¦°à§à¦¥ (Englishâ†”à¦¬à¦¾à¦‚à¦²à¦¾), à¦¤à¦¾à¦°à¦ªà¦° à¦“à¦‡ à¦Ÿà¦ªà¦¿à¦•à§‡à¦° à¦¬à¦‡à¦¯à¦¼à§‡à¦° MCQ à¦¦à¦¿à¦¯à¦¼à§‡ à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦¦à¦¾à¦“à¥¤</div></div>' +\n(last ? '<button class=\"btn warm\" data-gbt=\"' + last.id + '\" data-k=\"' + ((pr[last.id] || {}).last || 0) + '\">â–¶ à¦¯à§‡à¦–à¦¾à¦¨à§‡ à¦›à¦¿à¦²à§‡: ' + esc(last.title) + '</button>' : '<button class=\"btn warm\" data-gbt=\"' + topics[0].id + '\" data-k=\"0\">â–¶ à¦ªà§à¦°à¦¥à¦® à¦Ÿà¦ªà¦¿à¦• à¦¥à§‡à¦•à§‡ à¦¶à§à¦°à§ à¦•à¦°à§‹</button>') + '</div>' +\n'<input type=\"search\" id=\"gbS\" class=\"gb-search\" placeholder=\"ðŸ” à¦Ÿà¦ªà¦¿à¦• à¦–à§à¦à¦œà§‹ (à¦¯à§‡à¦®à¦¨: voice, narration, preposition)\"><div class=\"gb-viewbar\"><span class=\"small mute\">à¦¸à¦¾à¦œà¦¾à¦¨à§‹:</span><button class=\"gb-vt\" data-gv=\"seq\">ðŸ”¢ à§§Â·à§¨Â·à§© à¦•à§à¦°à¦®à§‡</button><button class=\"gb-vt\" data-gv=\"cat\">ðŸ—‚ à¦¬à¦¿à¦·à¦¯à¦¼ à¦…à¦¨à§à¦¯à¦¾à¦¯à¦¼à§€</button></div><div id=\"gbL\"></div>';\n// one topic card\nconst tCard = t => { const p = pr[t.id] || {}, pc = gbPct(t, p); return '<button class=\"card gcard gb-t' + (pc >= 100 ? ' ok' : '') + '\" data-gbt=\"' + t.id + '\" data-k=\"' + (p.last || 0) + '\"><span class=\"gb-n\">' + t.n + (pc >= 100 ? ' âœ“' : '') + '</span><span style=\"flex:1;min-width:0\"><b>' + esc(t.title) + '</b><span class=\"small mute\" style=\"display:block\">' + esc(t.bn) + '</span><span class=\"small\" style=\"display:block\">ðŸ“„ ' + t.pages + ' à¦ªà§ƒà¦·à§à¦
à¦¾ Â· ðŸ“ ' + t.qs + ' MCQ' + (p.best ? ' Â· à¦¸à§‡à¦°à¦¾ ' + p.best + '%' : '') + '</span><span class=\"meter\" style=\"display:block;height:6px;margin-top:6px\"><i style=\"width:' + pc + '%;background:var(--ok)\"></i></span></span></button>'; };\n// render the GB_GROUPS collapsible sections for one set of topics\nconst groupHtml = ts => {\n
 const groups = {};\n
 ts.forEach(t => { const g = gbGroupOf(t); (groups[g] = groups[g] || []).push(t); });\n
 const order = GB_GROUPS.map(x => x[0]).concat(['other']);\n
 return order.filter(g => groups[g] && groups[g].length).map(g => {\n
 
 const list = groups[g], gl = GB_GROUP_LABEL[g] || g;\n
 
 const done = list.filter(t => gbPct(t, pr[t.id] || {}) >= 100).length;\n
 
 return '<details class=\"gb-group\" open><summary><span class=\"gb-gi\">' + (GB_GROUP_ICON[g] || 'ðŸ“š') + '</span><b>' + esc(gl) + '</b><span class=\"gb-gc\">' + done + '/' + list.length + '</span></summary><div class=\"gb-list\">' + list.map(tCard).join('') + '</div></details>';\n
 }).join('');\n};\n// flat list in book order (1, 2, 3 â€¦) — the default, so numbers never jump and cards fill evenly\nconst flatHtml = ts => '<div class=\"gb-list\">' + ts.slice().sort((a, b) => (a.n || 0) - (b.n || 0)).map(tCard).join('') + '</div>';\nconst bodyHtml = ts => (store.get('gbView', 'seq') === 'cat' ? groupHtml(ts) : flatHtml(ts));\nconst draw = q => {\nq = (q || '').toLowerCase().trim();\nconst ts = topics.filter(t => !q || (t.n + ' ' + t.title + ' ' + t.bn + ' ' + bookOf(t)).toLowerCase().includes(q));\nconst L = document.getElementById('gbL');\nif (q) { L.innerHTML = ts.length ? flatHtml(ts) : '<div class=\"card empty\">à¦•à¦¿à¦›à§ à¦ªà¦¾à¦“à¦¯à¦¼à¦¾ à¦¯à¦¾à¦¯à¦¼à¦¨à¦¿à¥¤</div>'; return; }\nif (!multiBook) { L.innerHTML = bodyHtml(ts) || '<div class=\"card empty\">à¦•à¦¿à¦›à§ à¦ªà¦¾à¦“à¦¯à¦¼à¦¾ à¦¯à¦¾à¦¯à¦¼à¦¨à¦¿à¥¤</div>'; return; }\n// two or more books â†’ each its own section\nL.innerHTML = bookOrder.map((bk, i) => {\n
 const list = ts.filter(t => bookOf(t) === bk), tp = list.reduce((a, t) => a + t.pages, 0);\n
 const rd = list.reduce((a, t) => a + Math.min(t.pages, ((pr[t.id] || {}).r || []).length), 0);\n
 return '<details class=\"gb-book\" open><summary><span class=\"gb-bi\">ðŸ“˜</span><b>' + esc(bk) + '</b><span class=\"gb-gc\">' + list.length + ' à¦Ÿà¦ªà¦¿à¦• Â· à¦ªà¦¡à¦¼à§‡à¦›à§‹ ' + rd + '/' + tp + ' à¦ªà§ƒà¦·à§à¦
à¦¾</span></summary><div class=\"gb-book-in\">' + bodyHtml(list) + '</div></details>';\n}).join('') || '<div class=\"card empty\">à¦•à¦¿à¦›à§ à¦ªà¦¾à¦“à¦¯à¦¼à¦¾ à¦¯à¦¾à¦¯à¦¼à¦¨à¦¿à¥¤</div>';\n};\nconst syncView = () => { const v = store.get('gbView', 'seq'); P.querySelectorAll('.gb-vt').forEach(b => b.classList.toggle('on', b.dataset.gv === v)); };\nP.querySelectorAll('.gb-vt').forEach(b => b.onclick = () => { store.set('gbView', b.dataset.gv); syncView(); draw(document.getElementById('gbS').value); });\nsyncView(); draw(); document.getElementById('gbS').oninput = e => draw(e.target.value);\nif (GB.listY) { const y = GB.listY; GB.listY = 0; requestAnimationFrame(() => window.scrollTo(0, y)); } // returning from a topic â†’ keep place\nP.onclick = e => { const b = e.target.closest('[data-gbt]'); if (b) { GB.listY = window.scrollY; gbTopic(P, b.dataset.gbt, +b.dataset.k || 0); } };\n}\n// split an MCQ option line like \"a) a subject b) an adverb c) an object d) a pronoun Ans:d\" â†’ clean options + answer\n// skip scanned page-footer noise like \"MASTER | 174\" or \"174 | Master English\"\n// a line that is a \"remember this\" tip â†’ highlighter note card\nfunction gbNote(s) { return /à¦®à¦¨à§‡ à¦°à¦¾à¦–|à¦®à¦¨à§‡ à¦°à§‡à¦–à§‹|à¦®à¦¨à§‡ à¦°à¦¾à¦–à¦¾à¦°|à¦•à§Œà¦¶à¦²|à¦²à¦•à§à¦·(à§à¦¯)? à¦°à¦¾à¦–|Note\\s*[:\\-]|Remember/i.test(String(s || '')); }\nfunction gbNoise(s) {\n
 const t = String(s || '').trim();\n
 if (!t) return true;\n
 if (/^[\\d\\s.|â€“—-]+$/.test(t)) return true; // only digits/punctuation\n
 if (/^[A-Za-z][A-Za-z .&'-]{0,26}\\|\\s*\\d{1,4}$/.test(t)) return true; // \"Master English | 174\"\n
 if (/^\\d{1,4}\\s*\\|\\s*[A-Za-z][A-Za-z .&'-]{0,26}$/.test(t)) return true; // \"174 | Master English\"\n
 return false;\n}\n// \"Word (à¦…à¦°à§à¦¥) | Word (à¦…à¦°à§à¦¥) | â€¦\" â†’ neat one-per-line word list (else null)\nfunction gbWordList(s) {\n
 const t = String(s || '').trim();\n
 if (t.indexOf('|') < 0) return null;\n
 const parts = t.split('|').map(x => x.replace(/[~*_]{1,}/g, ' ').replace(/\\s+/g, ' ').trim()).filter(Boolean);\n
 if (parts.length < 2) return null;\n
 // only treat as a word list when most items look like \"word (meaning)\" or short glossary entries\n
 const ok = parts.filter(p => /\\(.+\\)/.test(p) || p.split(' ').length <= 4).length;\n
 if (ok < Math.ceil(parts.length * 0.6)) return null;\n
 return '<div class=\"gb-wl\">' + parts.map(p => '<div class=\"gb-wi\">' + esc(p) + '</div>').join('') + '</div>';\n}\nfunction gbParseOpts(lines) {\n
 let txt = String(lines.join(' ')).replace(/\\s+/g, ' ').trim();\n
 let ans = '';\n
 const am = txt.match(/\\bAns\\.?\\s*[:\\-]?\\s*([a-eA-E])\\b/);\n
 if (am) { ans = am[1].toLowerCase(); }\n
 txt = txt.replace(/\\bAns\\.?\\s*[:\\-]?\\s*[a-eA-E]\\b\\.?/g, '').trim();\n
 const re = /(^|\\s)([a-eA-E])[\\)\\.]\\s*/g, marks = []; let m;\n
 while ((m = re.exec(txt))) marks.push({ l: m[2].toLowerCase(), start: re.lastIndex, at: m.index + m[1].length });\n
 const opts = [];\n
 if (marks.length >= 2) for (let j = 0; j < marks.length; j++) {\n
 
 const stop = j + 1 < marks.length ? marks[j + 1].at : txt.length;\n
 
 let t = txt.slice(marks[j].start, stop).trim().replace(/[~*_]{1,}/g, ' ').replace(/\\s+/g, ' ').replace(/[,;\\s]+$/, '').trim();\n
 
 if (t) opts.push({ l: marks[j].l, t: t });\n
 }\n
 return { opts: opts, ans: ans };\n}\n// one block of the book â†’ html (book's own words shown exactly; options one per line; Bangla below)\nfunction gbBlock(b, i, bn, qs) {\nconst say = s => s.length < 400 ? ' <button class=\"say\" data-say=\"' + esc(s.replace(/\\[[^\\]]*\\]/g, '')) + '\" aria-label=\"Listen\">ðŸ”Š</button>' : '';\nconst bnHtml = bn[i] != null ? '<div class=\"gb-bn\">' + esc(bn[i]).replace(/\\n/g, '<br>') + '</div>' : (bn._wait && (Array.isArray(b) ? b[1] : b.e)) ? '<div class=\"gb-bn wait\">â€¦</div>' : '';\nif (Array.isArray(b)) return '<div class=\"gb-x' + (b[1] ? ' en' : (gbNote(b[0]) ? ' note' : '')) + '\">' + esc(b[0]) + (b[1] ? say(b[0]) : '') + bnHtml + '</div>';\nconst q = b.k != null && qs ? qs[b.k] : null, L = 'abcde';\n// build clean one-per-line options with the correct one highlighted (reading mode)\nconst gbClean = s => String(s == null ? '' : s).replace(/[~*_]{1,}/g, ' ').replace(/\\s+/g, ' ').replace(/^[\\s,;]+|[\\s,;]+$/g, '').trim();\nlet opts = [], ansL = '';\nif (q && q.o && q.o.length) { opts = q.o.map((o, j) => ({ l: L[j], t: gbClean(o) })); ansL = L[q.a] || ''; }\nelse { const sp = gbParseOpts(b.r.slice(1)); opts = sp.opts.map(o => ({ l: o.l, t: gbClean(o.t) })); ansL = sp.ans || (b.a ? String(b.a).toLowerCase() : ''); }\nlet body;\nif (opts.length >= 2) {\n
 body = '<div class=\"gb-opts\">' + opts.map(o => '<div class=\"gb-opt' + (ansL && o.l === ansL ? ' right' : '') + '\"><span class=\"gb-ol\">' + o.l + ')</span><span class=\"gb-ot\">' + esc(o.t) + '</span>' + (ansL && o.l === ansL ? '<span class=\"gb-tick\">âœ“</span>' : '') + '</div>').join('') + '</div>';\n} else {\n
 body = b.r.slice(1).map(l => '<div class=\"gb-line\">' + esc(l) + '</div>').join('');\n}\n// for MCQ blocks rendered as clean options, skip the Bangla line that only repeats English options\nconst showBn = !(opts.length >= 2);\nconst ansLine = (ansL && opts.length >= 2) ? '' : (q ? '<div class=\"gb-ans\">âœ” à¦¸à¦
à¦¿à¦• à¦‰à¦¤à§à¦¤à¦°: <b>' + esc(L[q.a] + ') ' + q.o[q.a]) + '</b></div>' : b.a ? '<div class=\"gb-ans\">âœ” à¦¸à¦
à¦¿à¦• à¦‰à¦¤à§à¦¤à¦°: <b>' + esc(String(b.a)) + '</b></div>' : '');\nreturn '<div class=\"gb-q\"><div class=\"gb-qt\">' + esc(b.r[0]) + say(b.r[0]) + '</div>' + body + ansLine + (showBn ? bnHtml : '') + '</div>';\n}\nasync function gbTopic(P, id, k) {\nlet d; try { d = await gkList(); } catch (e) { return toast(e.message); }\nconst bookOf = x => x.book || (d.name || 'Grammar');\nconst t = d.topics.find(x => x.id === id); if (!t) return gbookPane(P, GB.book);\nconst bk = (GB.book && bookOf(t) === GB.book) ? GB.book : bookOf(t);\nconst sameBook = d.topics.filter(x => bookOf(x) === bk); // prev/next stay inside this book\nconst bi = sameBook.findIndex(x => x.id === id);\nk = Math.max(0, Math.min(t.pages - 1, k || 0)); store.set('gbLast', id); store.set('gbLast_' + bk, id);\nconst prevT = sameBook[bi - 1], nextT = sameBook[bi + 1];\nP.innerHTML = '<div class=\"row\" style=\"justify-content:space-between;margin-bottom:10px;gap:8px\"><button class=\"btn ghost sm\" id=\"gbBack\">â† à¦¸à¦¬ à¦Ÿà¦ªà¦¿à¦•</button><span class=\"tag\">à¦Ÿà¦ªà¦¿à¦• ' + t.n + '/' + sameBook.length + '</span></div>' +\n'<div class=\"card topic gb-top\"><h2 style=\"margin:0\">' + t.n + '. ' + esc(t.title) + '</h2><div class=\"mute\">' + esc(t.bn) + ' Â· à¦¬à¦‡à¦¯à¦¼à§‡à¦° ' + t.pages + ' à¦ªà§ƒà¦·à§à¦
à¦¾ Â· ' + t.qs + ' à¦Ÿà¦¾ MCQ</div>' +\n'<div class=\"row gb-nav\" style=\"margin-top:10px\"><button class=\"btn sm ghost\" id=\"gbPrev\">â† à¦†à¦—à§‡à¦° à¦ªà§ƒà¦·à§à¦
à¦¾</button><select id=\"gbJump\" aria-label=\"à¦ªà§ƒà¦·à§à¦
à¦¾\">' + Array.from({ length: t.pages }, (_, i) => '<option value=\"' + i + '\"' + (i === k ? ' selected' : '') + '>à¦ªà§ƒà¦·à§à¦
à¦¾ ' + (i + 1) + ' / ' + t.pages + '</option>').join('') + '</select><button class=\"btn sm\" id=\"gbNext\">à¦ªà¦°à§‡à¦° à¦ªà§ƒà¦·à§à¦
à¦¾ â†’</button></div>' +\n'<div class=\"row\" style=\"gap:14px;margin-top:8px;align-items:center\"><label class=\"small row\" style=\"gap:6px\"><input type=\"checkbox\" id=\"gbOnlyEn\"' + (store.get('gbHideBn', false) ? '' : ' checked') + '> à¦¬à¦¾à¦‚à¦²à¦¾ à¦…à¦°à§à¦¥ à¦¦à§‡à¦–à¦¾à¦“</label><span class=\"gb-fs\"><span class=\"small mute\">à¦²à§‡à¦–à¦¾à¦° à¦†à¦•à¦¾à¦°</span><button id=\"gbFsD\" aria-label=\"à¦›à§‹à¦Ÿ\">Aâˆ’</button><button id=\"gbFsU\" aria-label=\"à¦¬à¦¡à¦¼\">A+</button></span>' + rateSelHtml() + '</div></div>' +\n'<div id=\"gbBody\" class=\"card gb-body\" style=\"margin-top:12px\"></div>' +\n'<div class=\"row gb-nav\" style=\"margin-top:10px\"><button class=\"btn sm ghost\" id=\"gbPrev2\">â† à¦†à¦—à§‡à¦° à¦ªà§ƒà¦·à§à¦
à¦¾</button><span class=\"small mute\" id=\"gbWhere\"></span><button class=\"btn sm\" id=\"gbNext2\">à¦ªà¦°à§‡à¦° à¦ªà§ƒà¦·à§à¦
à¦¾ â†’</button></div>' +\n'<div class=\"card\" style=\"margin-top:16px\" id=\"gbExam\"><h3>ðŸ“ à¦à¦‡ à¦Ÿà¦ªà¦¿à¦•à§‡à¦° à¦ªà¦°à§€à¦•à§à¦·à¦¾ (à¦¬à¦‡à¦¯à¦¼à§‡à¦° MCQ)</h3><p class=\"small mute\" style=\"margin:4px 0 10px\">à¦¬à¦‡à¦¯à¦¼à§‡ à¦à¦‡ à¦Ÿà¦ªà¦¿à¦•à§‡ à¦¯à§‡ à¦ªà§à¦°à¦¶à§à¦¨à¦—à§à¦²à§‹ à¦†à¦›à§‡ à¦¸à§‡à¦—à§à¦²à§‹ à¦¦à¦¿à¦¯à¦¼à§‡à¦‡ à¦ªà¦°à§€à¦•à§à¦·à¦¾à¥¤ à¦ªà§à¦°à¦¤à¦¿à¦Ÿà¦¾ à¦‰à¦¤à§à¦¤à¦°à§‡à¦° à¦ªà¦° à¦¸à¦¾à¦¥à§‡ à¦¸à¦¾à¦¥à§‡ à¦
à¦¿à¦•/à¦­à§à¦² à¦†à¦° à¦¸à¦
à¦¿à¦• à¦‰à¦¤à§à¦¤à¦° à¦¦à§‡à¦–à¦¾à¦¬à§‡à¥¤' + (gbProg()[id] && gbProg()[id].best ? ' à¦¤à§‹à¦®à¦¾à¦° à¦¸à§‡à¦°à¦¾: <b>' + gbProg()[id].best + '%</b>' : '') + '</p><div id=\"gbSets\" class=\"row\" style=\"gap:8px;flex-wrap:wrap\"></div>' +\n'<div class=\"row\" style=\"gap:8px;flex-wrap:wrap;margin-top:10px\"><button class=\"btn sm ghost\" id=\"gbAIq\">ðŸ¤– AI à¦¦à¦¿à¦¯à¦¼à§‡ à¦†à¦°à§‹ à¦—à§à¦°à§à¦¤à§à¦¬à¦ªà§‚à¦°à§à¦£ à¦ªà§à¦°à¦¶à§à¦¨ à¦¦à¦¾à¦“</button><button class=\"btn sm ghost\" id=\"gbAIx\">ðŸ¤– à¦Ÿà¦ªà¦¿à¦•à¦Ÿà¦¾ à¦¸à¦¹à¦œ à¦•à¦°à§‡ à¦¬à§à¦à¦¿à¦¯à¦¼à§‡ à¦¦à¦¾à¦“</button><button class=\"btn sm warm\" id=\"gbAIm\">ðŸ’¡ à¦®à¦¨à§‡ à¦°à¦¾à¦–à¦¾à¦° à¦•à§Œà¦¶à¦² + à¦‰à¦¦à¦¾à¦¹à¦°à¦£</button></div><div id=\"gbAI\" style=\"margin-top:10px\"></div><div id=\"gbQuiz\" style=\"margin-top:12px\"></div></div>' +\n'<div class=\"row\" style=\"justify-content:space-between;margin-top:14px;gap:8px\">' + (prevT ? '<button class=\"btn ghost sm\" data-gbt=\"' + prevT.id + '\">â† ' + esc(prevT.title) + '</button>' : '<span></span>') + (nextT ? '<button class=\"btn sm\" data-gbt=\"' + nextT.id + '\">' + esc(nextT.title) + ' â†’</button>' : '') + '</div>';\nconst body = document.getElementById('gbBody'), where = document.getElementById('gbWhere');\nconst applyGbFs = () => body.style.setProperty('--gbfs', store.get('gbFs', 17) + 'px');\napplyGbFs();\n// open the topic right at its top (not the page hero), so it feels instant and smooth\nrequestAnimationFrame(() => { const y = P.getBoundingClientRect().top + window.scrollY - 8; window.scrollTo(0, Math.max(0, y)); });\nlet qs = GB.qs[id] || null, qsRaw = null, cur = k, token = 0;\nconst show = async (kk, nav) => {\ncur = kk; const my = ++token;\ndocument.getElementById('gbJump').value = String(kk);\n['gbPrev', 'gbPrev2'].forEach(x => document.getElementById(x).disabled = kk <= 0);\n['gbNext', 'gbNext2'].forEach(x => document.getElementById(x).textContent = kk >= t.pages - 1 ? 'âœ“ à¦Ÿà¦ªà¦¿à¦• à¦¶à§‡à¦·' : 'à¦ªà¦°à§‡à¦° à¦ªà§ƒà¦·à§à¦
à¦¾ â†’');\nwhere.textContent = 'à¦ªà§ƒà¦·à§à¦
à¦¾ ' + (kk + 1) + ' / ' + t.pages;\nconst keepH = body.offsetHeight; if (keepH) body.style.minHeight = keepH + 'px'; // keep height so the page doesn't collapse & jump to top\nbody.innerHTML = '<div class=\"typing\"><i></i><i></i><i></i></div>';\nlet pg; try { pg = await gkPage(id, kk); } catch (e) { if (my === token) body.innerHTML = '<p class=\"notice err\">' + esc(e.message) + ' <button class=\"btn sm ghost\" id=\"gbRe\">à¦†à¦¬à¦¾à¦° à¦šà§‡à¦·à§à¦Ÿà¦¾</button></p>'; const re = document.getElementById('gbRe'); if (re) re.onclick = () => show(kk); return; }\nif (my !== token) return;\nconst clOpt = s => { // render an MCQ option line one-per-line with the correct answer highlighted\n
 const sp = gbParseOpts([s]); if (sp.opts.length < 2) return null;\n
 const gc = x => String(x == null ? '' : x).replace(/[~*_]{1,}/g, ' ').replace(/\\s+/g, ' ').replace(/^[\\s,;]+|[\\s,;]+$/g, '').trim();\n
 return '<div class=\"gb-opts\">' + sp.opts.map(o => '<div class=\"gb-opt' + (sp.ans && o.l === sp.ans ? ' right' : '') + '\"><span class=\"gb-ol\">' + o.l + ')</span><span class=\"gb-ot\">' + esc(gc(o.t)) + '</span>' + (sp.ans && o.l === sp.ans ? '<span class=\"gb-tick\">âœ“</span>' : '') + '</div>').join('') + '</div>';\n};\nconst clHtml = cl => cl.L.map(([s, k, bn]) => {\n
 if (gbNoise(s)) return ''; // hide scanned page-footer noise (e.g. \"MASTER | 174\")\n
 if (k === 'o') { const oh = clOpt(s); if (oh) return oh; } // options: one per line, answer highlighted, skip redundant bn\n
 if (k !== 'o') { const wl = gbWordList(s); if (wl) return wl + (bn ? '<div class=\"gb-bn\">' + esc(bn).replace(/\\n/g, '<br>') + '</div>' : ''); } // word/meaning lists â†’ neat rows\n
 return '<div class=\"gb-x gk-' + esc(k) + (gbNote(s) ? ' note' : '') + '\">' + esc(s) + (bn ? ' <button class=\"say\" data-say=\"' + esc(s.replace(/\\[[^\\]]*\\]/g, '').slice(0, 400)) + '\" aria-label=\"Listen\">ðŸ”Š</button><div class=\"gb-bn\">' + esc(bn).replace(/\\n/g, '<br>') + '</div>' : '') + '</div>';\n}).join('');\nconst paint = () => {\nconst ocr = pg.b.map((b, i) => gbBlock(b, i, pg.bn || { _wait: pg.bnWait }, qsRaw)).join('');\nconst hasQ = pg.cl ? pg.cl.m.length : pg.b.some(b => !Array.isArray(b) && b.k != null);\nbody.innerHTML = '<div class=\"small mute gb-pno\">ðŸ“– à¦¬à¦‡à¦¯à¦¼à§‡à¦° à¦ªà§ƒà¦·à§à¦
à¦¾ ' + pg.p + (pg.cl ? ' Â· âœ¨ à¦†à¦¸à¦² à¦ªà§ƒà¦·à§à¦
à¦¾ à¦¦à§‡à¦–à§‡ à¦ªà¦°à¦¿à¦·à§à¦•à¦¾à¦° à¦•à¦°à¦¾' : '') + '</div><div class=\"gb-vtag\">ðŸŽ¨ à¦¨à¦¤à§à¦¨ à¦°à¦™ v4</div>' +\n(pg.clWait ? '<p class=\"notice\">ðŸ¤– AI à¦†à¦¸à¦² à¦¸à§à¦•à§à¦¯à¦¾à¦¨ à¦ªà§ƒà¦·à§à¦
à¦¾ à¦¦à§‡à¦–à§‡ à¦²à§‡à¦–à¦¾à¦—à§à¦²à§‹ à¦ªà¦°à¦¿à¦·à§à¦•à¦¾à¦° à¦•à¦°à¦›à§‡ à¦†à¦° à¦¬à¦¾à¦‚à¦²à¦¾ à¦…à¦°à§à¦¥ à¦²à¦¿à¦–à¦›à§‡â€¦ (à§©à§¦-à§¬à§¦ à¦¸à§‡à¦•à§‡à¦¨à§à¦¡)à¥¤ à¦¤à¦¤à¦•à§à¦·à¦£ à¦¸à§à¦•à§à¦¯à¦¾à¦¨à§‡à¦° à¦²à§‡à¦–à¦¾ à¦¦à§‡à¦–à§‹à¥¤</p>' : '') +\n(pg.clErr ? '<p class=\"notice\">' + esc(pg.clErr) + '</p>' : '') +\n(pg.cl ? clHtml(pg.cl) + '<details style=\"margin-top:12px\"><summary class=\"small mute\">à¦¸à§à¦•à§à¦¯à¦¾à¦¨ à¦¥à§‡à¦•à§‡ à¦ªà¦¾à¦“à¦¯à¦¼à¦¾ à¦ªà§à¦°à§‹à¦¨à§‹ à¦²à§‡à¦–à¦¾ à¦¦à§‡à¦–à¦¾à¦“</summary>' + ocr + '</details>' : ocr) +\n(hasQ ? '<button class=\"btn sm ghost\" id=\"gbPgQ\" style=\"margin-top:10px\">ðŸ“ à¦¶à§à¦§à§ à¦à¦‡ à¦ªà§ƒà¦·à§à¦
à¦¾à¦° à¦ªà§à¦°à¦¶à§à¦¨ à¦¦à¦¿à¦¯à¦¼à§‡ à¦ªà¦°à§€à¦•à§à¦·à¦¾</button>' : '');\nbody.classList.toggle('nobn', !document.getElementById('gbOnlyEn').checked);\nconst pq = document.getElementById('gbPgQ');\nif (pq) pq.onclick = () => pg.cl ? startList(pg.cl.m.map(m => ({ q: m.q, o: m.o, a: m.a, p: pg.p })), 'à¦ªà§ƒà¦·à§à¦
à¦¾ ' + (kk + 1)) : startList(pg.b.filter(b => !Array.isArray(b) && b.k != null).map(b => qsRaw && qsRaw[b.k]).filter(Boolean), 'à¦ªà§ƒà¦·à§à¦
à¦¾ ' + (kk + 1));\n};\npaint();\nbody.style.minHeight = ''; // content is in; release the held height\nif (nav) requestAnimationFrame(() => { const el = P.querySelector('.gb-top') || body; const y = el.getBoundingClientRect().top + window.scrollY - 8; window.scrollTo({ top: Math.max(0, y), behavior: 'smooth' }); });\ngkSave(id, p => { if (p.r.indexOf(kk) < 0) p.r.push(kk); p.last = kk; });\nif (!qsRaw) api('gramQs', id, true).then(x => { qsRaw = x; if (my === token) paint(); }).catch(() => {});\nconst me = getMe();\nif (pg.src && !pg.cl) {\npg.clWait = true; paint();\napi('gramClean', id, kk).then(cl => { pg.cl = cl; pg.clWait = false; pg.clErr = ''; if (my === token) paint(); })\n.catch(e => { pg.clWait = false; pg.clErr = 'à¦à¦‡ à¦ªà§ƒà¦·à§à¦
à¦¾ à¦à¦–à¦¨à§‹ à¦ªà¦°à¦¿à¦·à§à¦•à¦¾à¦° à¦•à¦°à¦¾ à¦¹à¦¯à¦¼à¦¨à¦¿ (' + e.message + ')à¥¤ à¦à¦•à¦Ÿà§ à¦ªà¦°à§‡ à¦†à¦¬à¦¾à¦° à¦–à§‹à¦²à§‹à¥¤'; if (my === token) paint(); });\n} else if (!pg.cl && !pg.bn && pg.b.some(b => Array.isArray(b) ? b[1] : b.e)) {\npg.bnWait = true; paint();\napi('gramBn', id, kk, me.roll || '', me.token || '').then(bn => { pg.bn = bn || {}; pg.bnWait = false; if (my === token) paint(); })\n.catch(e => { pg.bn = null; pg.bnWait = false; pg.clErr = 'à¦à¦‡ à¦ªà§ƒà¦·à§à¦
à¦¾à¦° à¦¬à¦¾à¦‚à¦²à¦¾ à¦…à¦°à§à¦¥ à¦à¦–à¦¨à§‹ à¦¤à§ˆà¦°à¦¿ à¦¹à¦¯à¦¼à¦¨à¦¿ (' + e.message + ')à¥¤ à¦à¦•à¦Ÿà§ à¦ªà¦°à§‡ à¦†à¦¬à¦¾à¦° à¦–à§‹à¦²à§‹à¥¤'; if (my === token) paint(); });\n}\n// load the next page quietly so it opens instantly\nif (kk + 1 < t.pages) gkPage(id, kk + 1).catch(() => {});\n};\nconst go = kk => { if (kk < 0) return; if (kk >= t.pages) { toast('ðŸŽ‰ à¦Ÿà¦ªà¦¿à¦• à¦¶à§‡à¦·! à¦à¦¬à¦¾à¦° à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦¦à¦¾à¦“à¥¤'); document.getElementById('gbExam').scrollIntoView({ behavior: 'smooth' }); return; } show(kk, true); };\ndocument.getElementById('gbPrev').onclick = document.getElementById('gbPrev2').onclick = () => go(cur - 1);\ndocument.getElementById('gbNext').onclick = document.getElementById('gbNext2').onclick = () => go(cur + 1);\ndocument.getElementById('gbJump').onchange = e => go(+e.target.value);\ndocument.getElementById('gbOnlyEn').onchange = e => { store.set('gbHideBn', !e.target.checked); body.classList.toggle('nobn', !e.target.checked); };\ndocument.getElementById('gbFsD').onclick = () => { store.set('gbFs', Math.max(14, store.get('gbFs', 17) - 1)); applyGbFs(); };\ndocument.getElementById('gbFsU').onclick = () => { store.set('gbFs', Math.min(26, store.get('gbFs', 17) + 1)); applyGbFs(); };\nwireRateSel(P);\ndocument.getElementById('gbBack').onclick = () => gbookPane(P, GB.book);\nconst quizBox = document.getElementById('gbQuiz');\nconst done = p => gkSave(id, x => { x.best = Math.max(x.best || 0, p); });\nconst startList = (arr, label) => {\nconst list = arr.map(q => ({ q: q.q, opts: q.o, correct: q.a, exp: 'à¦¬à¦‡à¦¯à¦¼à§‡à¦° à¦ªà§ƒà¦·à§à¦
à¦¾ ' + q.p }));\nif (!list.length) { quizBox.innerHTML = '<p class=\"notice\">à¦à¦–à¦¾à¦¨à§‡ à¦‰à¦¤à§à¦¤à¦°à¦¸à¦¹ à¦•à§‹à¦¨à§‹ MCQ à¦¨à§‡à¦‡à¥¤</p>'; return; }\nrunQuiz(quizBox, list, t.title + ' Â· ' + label, done); quizBox.scrollIntoView({ behavior: 'smooth', block: 'start' });\n};\nconst startQuiz = async (pick, label) => {\nquizBox.innerHTML = '<div class=\"typing\"><i></i><i></i><i></i></div>';\ntry { qs = await gkQs(id); } catch (e) { quizBox.innerHTML = '<p class=\"notice err\">' + esc(e.message) + '</p>'; return; }\nconst list = (pick ? pick.map(i => qs[i]).filter(Boolean) : qs).map(q => ({ q: q.q, opts: q.o, correct: q.a, exp: 'à¦¬à¦‡à¦¯à¦¼à§‡à¦° à¦ªà§ƒà¦·à§à¦
à¦¾ ' + q.p }));\nif (!list.length) { quizBox.innerHTML = '<p class=\"notice\">à¦à¦–à¦¾à¦¨à§‡ à¦‰à¦¤à§à¦¤à¦°à¦¸à¦¹ à¦•à§‹à¦¨à§‹ MCQ à¦¨à§‡à¦‡à¥¤</p>'; return; }\nrunQuiz(quizBox, list, t.title + ' Â· ' + label, done); quizBox.scrollIntoView({ behavior: 'smooth', block: 'start' });\n};\nconst SET = 25; let N = t.qs;\nconst drawSets = () => { const nSets = Math.ceil(N / SET); document.getElementById('gbSets').innerHTML = N ? Array.from({ length: nSets }, (_, i) => '<button class=\"btn sm' + (i ? ' ghost' : '') + '\" data-set=\"' + i + '\">à¦¸à§‡à¦Ÿ ' + (i + 1) + ' (' + (i * SET + 1) + '-' + Math.min(N, (i + 1) * SET) + ')</button>').join('') + (nSets > 1 ? '<button class=\"btn sm warm\" data-set=\"r\">ðŸŽ² à¦à¦²à§‹à¦®à§‡à¦²à§‹ à§¨à§«à¦Ÿà¦¾</button><button class=\"btn sm ghost\" data-set=\"all\">à¦¸à¦¬ ' + N + 'à¦Ÿà¦¾</button>' : '') : '<span class=\"small mute\">à¦à¦‡ à¦Ÿà¦ªà¦¿à¦•à§‡ à¦‰à¦¤à§à¦¤à¦°à¦¸à¦¹ MCQ à¦¨à§‡à¦‡à¥¤ à¦¨à¦¿à¦šà§‡à¦° AI à¦¬à¦¾à¦Ÿà¦¨ à¦¦à¦¿à¦¯à¦¼à§‡ à¦ªà§à¦°à¦¶à§à¦¨ à¦¨à¦¾à¦“à¥¤</span>'; };\ndrawSets(); gkQs(id).then(x => { qs = x; if (x.length !== N) { N = x.length; drawSets(); } }).catch(() => {});\ndocument.getElementById('gbSets').onclick = e => {\nconst b = e.target.closest('[data-set]'); if (!b) return; const s = b.dataset.set;\nif (s === 'all') return startQuiz(null, 'à¦¸à¦¬ à¦ªà§à¦°à¦¶à§à¦¨');\nif (s === 'r') return startQuiz(Array.from({ length: N }, (_, i) => i).sort(() => Math.random() - 0.5).slice(0, SET), 'à¦à¦²à§‹à¦®à§‡à¦²à§‹');\nconst i = +s; startQuiz(Array.from({ length: Math.min(SET, N - i * SET) }, (_, j) => i * SET + j), 'à¦¸à§‡à¦Ÿ ' + (i + 1));\n};\nconst aiq = document.getElementById('gbAIq');\naiq.onclick = async () => {\nif (!(SITE.aiOn && F().aiChat)) return toast('AI à¦à¦–à¦¨ à¦šà¦¾à¦²à§ à¦¨à§‡à¦‡à¥¤');\nconst me = getMe(); aiq.disabled = true; const stop = ticker(aiq, 'â³ AI à¦ªà§à¦°à¦¶à§à¦¨ à¦¬à¦¾à¦¨à¦¾à¦šà§à¦›à§‡â€¦');\ntry { const x = await api('englishAI', 'quiz', 'English grammar topic \"' + t.title + '\" — important exam MCQs like BCS, bank job and university admission tests, set ' + (1 + Math.floor(Math.random() * 9)), 'medium', me.roll || '', me.token || ''); runQuiz(quizBox, x, t.title + ' Â· AI', null); quizBox.scrollIntoView({ behavior: 'smooth', block: 'start' }); }\ncatch (er) { quizBox.innerHTML = '<p class=\"notice err\">' + esc(er.message) + '</p>'; }\nstop(); aiq.disabled = false; aiq.textContent = 'ðŸ¤– AI à¦¦à¦¿à¦¯à¦¼à§‡ à¦†à¦°à§‹ à¦—à§à¦°à§à¦¤à§à¦¬à¦ªà§‚à¦°à§à¦£ à¦ªà§à¦°à¦¶à§à¦¨ à¦¦à¦¾à¦“';\n};\ndocument.getElementById('gbAIx').onclick = () => aiInto(document.getElementById('gbAI'), 'English grammar à¦à¦° \"' + t.title + '\" à¦Ÿà¦ªà¦¿à¦•à¦Ÿà¦¾ à¦¸à¦¹à¦œ à¦¬à¦¾à¦‚à¦²à¦¾à¦¯à¦¼ à¦¬à§à¦à¦¿à¦¯à¦¼à§‡ à¦¦à¦¾à¦“: à¦®à§‚à¦² à¦¨à¦¿à¦¯à¦¼à¦®à¦—à§à¦²à§‹ à¦ªà¦¯à¦¼à§‡à¦¨à§à¦Ÿ à¦•à¦°à§‡, à¦ªà§à¦°à¦¤à¦¿à¦Ÿà¦¾ à¦¨à¦¿à¦¯à¦¼à¦®à§‡à¦° English à¦‰à¦¦à¦¾à¦¹à¦°à¦£ à¦†à¦° à¦¤à¦¾à¦° à¦¨à¦¿à¦šà§‡à¦° à¦²à¦¾à¦‡à¦¨à§‡ à¦¬à¦¾à¦‚à¦²à¦¾ à¦…à¦°à§à¦¥, à¦šà¦¾à¦•à¦°à¦¿/à¦­à¦°à§à¦¤à¦¿ à¦ªà¦°à§€à¦•à§à¦·à¦¾à¦¯à¦¼ à¦•à§‹à¦¥à¦¾à¦¯à¦¼ à¦¬à§‡à¦¶à¦¿ à¦ªà§à¦°à¦¶à§à¦¨ à¦†à¦¸à§‡ à¦†à¦° à¦›à¦¾à¦¤à§à¦°à¦°à¦¾ à¦•à§‹à¦¥à¦¾à¦¯à¦¼ à¦­à§à¦² à¦•à¦°à§‡à¥¤');\ndocument.getElementById('gbAIm').onclick = () => aiInto(document.getElementById('gbAI'), 'English grammar à¦à¦° \"' + t.title + '\" à¦Ÿà¦ªà¦¿à¦•à§‡à¦° à¦ªà§à¦°à¦¤à¦¿à¦Ÿà¦¾ à¦—à§à¦°à§à¦¤à§à¦¬à¦ªà§‚à¦°à§à¦£ à¦¨à¦¿à¦¯à¦¼à¦®à§‡à¦° à¦œà¦¨à§à¦¯ à¦®à¦¨à§‡ à¦°à¦¾à¦–à¦¾à¦° à¦¸à¦¹à¦œ à¦•à§Œà¦¶à¦² à¦¦à¦¾à¦“à¥¤ à¦ªà§à¦°à¦¤à¦¿à¦Ÿà¦¾ à¦¨à¦¿à¦¯à¦¼à¦®à§‡à¦° à¦œà¦¨à§à¦¯ à¦à¦‡ à¦«à¦°à¦®à§à¦¯à¦¾à¦Ÿà§‡ à¦²à§‡à¦–à§‹: (à§§) ðŸ“Œ à¦¨à¦¿à¦¯à¦¼à¦® — à¦à¦• à¦²à¦¾à¦‡à¦¨à§‡, (à§¨) ðŸ’¡ à¦®à¦¨à§‡ à¦°à¦¾à¦–à¦¾à¦° à¦•à§Œà¦¶à¦² — à¦à¦•à¦Ÿà¦¾ à¦›à¦¡à¦¼à¦¾/mnemonic à¦¬à¦¾ à¦¶à¦°à§à¦Ÿà¦•à¦¾à¦Ÿ à¦¸à§‚à¦¤à§à¦°, (à§©) ðŸŒ à¦¬à¦¾à¦¸à§à¦¤à¦¬ à¦‰à¦¦à¦¾à¦¹à¦°à¦£ — à¦à¦•à¦Ÿà¦¾ English à¦¬à¦¾à¦•à§à¦¯, à¦¤à¦¾à¦° à¦¨à¦¿à¦šà§‡ à¦¬à¦¾à¦‚à¦²à¦¾ à¦…à¦°à§à¦¥, (à§ª) âŒ à¦­à§à¦² vs âœ… à¦
à¦¿à¦• — à¦›à¦¾à¦¤à§à¦°à¦°à¦¾ à¦¯à§‡à¦–à¦¾à¦¨à§‡ à¦­à§à¦² à¦•à¦°à§‡ à¦¤à¦¾à¦° à¦à¦•à¦Ÿà¦¾ à¦‰à¦¦à¦¾à¦¹à¦°à¦£à¥¤ à¦¸à¦¹à¦œ à¦¬à¦¾à¦‚à¦²à¦¾à¦¯à¦¼, à¦®à¦œà¦¾ à¦•à¦°à§‡ à¦²à§‡à¦–à§‹ à¦¯à¦¾à¦¤à§‡ à¦¸à¦¹à¦œà§‡ à¦®à¦¨à§‡ à¦¥à¦¾à¦•à§‡à¥¤');\nP.onclick = e => { const b = e.target.closest('[data-gbt]'); if (b) gbTopic(P, b.dataset.gbt, 0); };\nshow(k); window.scrollTo(0, 0);\n}\n// teacher: ðŸ“— Grammar à¦¬à¦‡ — upload the book file once, then make Bangla for every page in the background\nasync function paneGram() {\nconst pane = document.getElementById('pane'), g = id => document.getElementById(id);\npane.innerHTML = '<div class=\"card\"><h2>ðŸ“— Grammar à¦¬à¦‡</h2><p class=\"mute small\" style=\"margin:6px 0 12px\">à¦à¦•à¦¾à¦§à¦¿à¦• à¦¬à¦‡ à¦°à¦¾à¦–à¦¤à§‡ à¦ªà¦¾à¦°à§‡à¦¨ — à¦ªà§à¦°à¦¤à¦¿à¦Ÿà¦¾ à¦¬à¦‡ <b>à¦¨à¦¿à¦œà§‡à¦° à¦¨à¦¾à¦®à§‡ à¦†à¦²à¦¾à¦¦à¦¾ section/tab</b> à¦¹à¦¯à¦¼à§‡ à¦›à¦¾à¦¤à§à¦°à¦¦à§‡à¦° English à¦ªà§‡à¦œà§‡ à¦¦à§‡à¦–à¦¾à¦¬à§‡ (à¦¨à¦¿à¦œà§‡à¦° à¦Ÿà¦ªà¦¿à¦•, à¦…à¦—à§à¦°à¦—à¦¤à¦¿, \"à¦¯à§‡à¦–à¦¾à¦¨à§‡ à¦›à¦¿à¦²à§‡\")à¥¤ à¦›à¦¾à¦¤à§à¦°à¦°à¦¾ à¦Ÿà¦ªà¦¿à¦• à¦§à¦°à§‡ à¦ªà¦¡à¦¼à¦¬à§‡, à¦ªà§à¦°à¦¤à¦¿à¦Ÿà¦¾ English à¦²à¦¾à¦‡à¦¨à§‡à¦° à¦¨à¦¿à¦šà§‡ à¦¬à¦¾à¦‚à¦²à¦¾ à¦…à¦°à§à¦¥ à¦¦à§‡à¦–à¦¬à§‡, à¦†à¦° à¦Ÿà¦ªà¦¿à¦•à§‡à¦° à¦¬à¦‡à¦¯à¦¼à§‡à¦° MCQ à¦¦à¦¿à¦¯à¦¼à§‡ à¦ªà¦°à§€à¦•à§à¦·à¦¾ à¦¦à§‡à¦¬à§‡à¥¤ à¦à¦• à¦¬à¦‡à¦¯à¦¼à§‡à¦° à¦­à§‡à¦¤à¦° à¦†à¦°à§‡à¦• à¦¬à¦‡ à¦•à¦–à¦¨à§‹ à¦¢à§à¦•à¦¬à§‡ à¦¨à¦¾à¥¤</p><div id=\"grSt\"><div class=\"skel\"></div></div></div>' +\n'<div class=\"card\" style=\"margin-top:16px\"><h3>à§§) à¦¬à¦‡à¦¯à¦¼à§‡à¦° à¦«à¦¾à¦‡à¦² à¦†à¦ªà¦²à§‹à¦¡</h3><p class=\"small mute\" style=\"margin:4px 0 10px\">Claude à¦¯à§‡ <b>grammar-book</b> à¦«à¦¾à¦‡à¦²(à¦—à§à¦²à§‹) à¦¦à¦¿à¦¯à¦¼à§‡à¦›à§‡ (.json à¦¬à¦¾ .json.gz) à¦¬à§‡à¦›à§‡ à¦¨à¦¿à¦¨à¥¤ <b>à¦à¦•à¦¸à¦¾à¦¥à§‡ à¦…à¦¨à§‡à¦•à¦—à§à¦²à§‹ à¦¬à¦‡</b> à¦¬à§‡à¦›à§‡ à¦¦à¦¿à¦¤à§‡ à¦ªà¦¾à¦°à§‡à¦¨ — à¦ªà§à¦°à¦¤à¦¿à¦Ÿà¦¾ à¦à¦•à¦Ÿà¦¾ à¦à¦•à¦Ÿà¦¾ à¦•à¦°à§‡ à¦†à¦ªà¦²à§‹à¦¡ à¦¹à¦¬à§‡ (à¦ªà§‡à¦œ à¦¬à¦¨à§à¦§ à¦•à¦°à¦¬à§‡à¦¨ à¦¨à¦¾)à¥¤</p><label for=\"grName\">à¦¬à¦‡à¦¯à¦¼à§‡à¦° à¦¨à¦¾à¦® (à¦†à¦²à¦¾à¦¦à¦¾ Grammar section)</label><input type=\"text\" id=\"grName\" placeholder=\"à¦¯à§‡à¦®à¦¨: Masters English Grammar / Need English Grammar\"><p class=\"small mute\" style=\"margin:6px 0 10px\">ðŸ’¡ à¦à¦•à¦Ÿà¦¾ à¦«à¦¾à¦‡à¦² à¦¦à¦¿à¦²à§‡ à¦à¦–à¦¾à¦¨à§‡ à¦¨à¦¾à¦® à¦¦à¦¿à¦¤à§‡ à¦ªà¦¾à¦°à§‡à¦¨à¥¤ <b>à¦…à¦¨à§‡à¦•à¦—à§à¦²à§‹ à¦«à¦¾à¦‡à¦²</b> à¦¦à¦¿à¦²à§‡ à¦ªà§à¦°à¦¤à¦¿à¦Ÿà¦¾ à¦¤à¦¾à¦° <b>à¦«à¦¾à¦‡à¦²à§‡à¦° à¦¨à¦¾à¦®à§‡à¦‡</b> à¦†à¦²à¦¾à¦¦à¦¾ à¦¬à¦‡ à¦¹à¦¬à§‡à¥¤ à¦†à¦²à¦¾à¦¦à¦¾ à¦¨à¦¾à¦® = à¦¨à¦¤à§à¦¨ à¦†à¦²à¦¾à¦¦à¦¾ section; à¦à¦•à¦‡ à¦¨à¦¾à¦® = à¦“à¦‡ à¦¬à¦‡à¦Ÿà¦¾ à¦°à¦¿à¦ªà§à¦²à§‡à¦¸ (à¦†à¦—à§‡ à¦œà¦¿à¦œà§à¦žà§‡à¦¸ à¦•à¦°à¦¬à§‡)à¥¤</p><input type=\"file\" id=\"grF\" accept=\".gz,.json,application/gzip,application/json\" multiple><button class=\"btn\" id=\"grUp\" style=\"margin-top:10px\">â¬† à¦†à¦ªà¦²à§‹à¦¡ à¦•à¦°à§‹</button></div>' +\n'<div class=\"card\" style=\"margin-top:16px\"><h3>à§¨) à¦²à§‡à¦–à¦¾ à¦ªà¦°à¦¿à¦·à§à¦•à¦¾à¦° à¦•à¦°à¦¾à¦° à¦œà¦¨à§à¦¯ à¦¬à¦‡à¦¯à¦¼à§‡à¦° PDF à¦¦à¦¿à¦¨</h3><p class=\"small mute\" style=\"margin:4px 0 10px\">à¦¸à§à¦•à§à¦¯à¦¾à¦¨à§‡à¦° à¦…à¦¨à§‡à¦• à¦²à§‡à¦–à¦¾ à¦­à¦¾à¦™à¦¾à¥¤ Google Drive à¦ à¦à¦•à¦Ÿà¦¾ à¦«à§‹à¦²à§à¦¡à¦¾à¦° à¦¬à¦¾à¦¨à¦¿à¦¯à¦¼à§‡ Claude à¦à¦° à¦¦à§‡à¦“à¦¯à¦¼à¦¾ à§§à§©à¦Ÿà¦¾ PDF à¦­à¦¾à¦— (masters-english-part01-p1-101.pdf â€¦) à¦°à¦¾à¦–à§à¦¨, à¦¤à¦¾à¦°à¦ªà¦° à¦«à§‹à¦²à§à¦¡à¦¾à¦°à§‡à¦° à¦²à¦¿à¦‚à¦• à¦à¦–à¦¾à¦¨à§‡ à¦¦à¦¿à¦¨à¥¤ à¦¤à¦–à¦¨ AI à¦ªà§à¦°à¦¤à¦¿à¦Ÿà¦¾ à¦†à¦¸à¦² à¦ªà§ƒà¦·à§à¦
à¦¾ à¦¦à§‡à¦–à§‡ à¦²à§‡à¦–à¦¾ à¦¹à§à¦¬à¦¹à§ à¦ªà¦°à¦¿à¦·à§à¦•à¦¾à¦° à¦•à¦°à§‡ à¦²à¦¿à¦–à¦¬à§‡, à¦ªà§à¦°à¦¤à¦¿à¦Ÿà¦¾ English à¦²à¦¾à¦‡à¦¨à§‡à¦° à¦¨à¦¿à¦šà§‡ à¦¬à¦¾à¦‚à¦²à¦¾ à¦¦à§‡à¦¬à§‡, à¦†à¦° à¦ªà§à¦°à¦¶à§à¦¨à¦—à§à¦²à§‹à¦“ à¦ªà¦°à¦¿à¦·à§à¦•à¦¾à¦° à¦•à¦°à¦¬à§‡à¥¤</p><input type=\"text\" id=\"grSrc\" placeholder=\"https://drive.google.com/drive/folders/...\"><button class=\"btn\" id=\"grSrcB\" style=\"margin-top:10px\">âœ“ à¦«à§‹à¦²à§à¦¡à¦¾à¦° à¦¯à§‹à¦— à¦•à¦°à§‹</button></div>' +\n'<div class=\"card\" style=\"margin-top:16px\"><h3>à§©) à¦ªà§à¦°à§‹ à¦¬à¦‡ à¦†à¦—à§‡ à¦¥à§‡à¦•à§‡ à¦¤à§ˆà¦°à¦¿ à¦•à¦°à§‡ à¦°à¦¾à¦–à§‹</h3><p class=\"small mute\" style=\"margin:4px 0 10px\">AI à¦ªà§à¦°à¦¤à¦¿ à§« à¦®à¦¿à¦¨à¦¿à¦Ÿà§‡ à¦•à¦¯à¦¼à§‡à¦•à¦Ÿà¦¾ à¦ªà§ƒà¦·à§à¦
à¦¾ à¦¤à§ˆà¦°à¦¿ à¦•à¦°à§‡ à¦¸à§‡à¦­ à¦•à¦°à¦¬à§‡, à¦ªà§à¦°à§‹ à¦¬à¦‡ à¦¶à§‡à¦· à¦¹à¦²à§‡ à¦¨à¦¿à¦œà§‡ à¦¥à§‡à¦•à§‡ à¦¥à¦¾à¦®à¦¬à§‡ (à§§-à§¨ à¦¦à¦¿à¦¨ à¦²à¦¾à¦—à¦¤à§‡ à¦ªà¦¾à¦°à§‡)à¥¤ à¦à¦° à¦®à¦§à§à¦¯à§‡ à¦•à§‹à¦¨à§‹ à¦›à¦¾à¦¤à§à¦° à¦¨à¦¤à§à¦¨ à¦ªà§ƒà¦·à§à¦
à¦¾ à¦–à§à¦²à¦²à§‡ à¦¸à§‡à¦‡ à¦ªà§ƒà¦·à§à¦
à¦¾ à¦¸à¦¾à¦¥à§‡ à¦¸à¦¾à¦¥à§‡ à¦¤à§ˆà¦°à¦¿ à¦¹à¦¬à§‡à¥¤ à¦à¦•à¦¬à¦¾à¦° à¦¤à§ˆà¦°à¦¿ à¦¹à¦²à§‡ à¦¸à¦¬à¦¾à¦‡ à¦¸à¦¾à¦¥à§‡ à¦¸à¦¾à¦¥à§‡ à¦ªà¦¾à¦¬à§‡à¥¤</p><div class=\"row\" style=\"gap:8px\"><button class=\"btn\" id=\"grBn\">â–¶ à¦¶à§à¦°à§ à¦•à¦°à§‹</button><button class=\"btn ghost\" id=\"grStop\">â¸ à¦¥à¦¾à¦®à¦¾à¦“</button></div></div>';\nconst st = async () => {\ntry {\nconst s = await api('gramStatus', PW);\nconst bIc = ['ðŸ“—', 'ðŸ“˜', 'ðŸ“™', 'ðŸ“•', 'ðŸ““'];\n// show each book as its own row, so the teacher can confirm they are separate (not merged)\nconst booksHtml = (s.books && s.books.length) ?\n'<div style=\"margin-top:12px\">' +\n'<div class=\"small\" style=\"font-weight:700;margin-bottom:6px\">' + (s.books.length > 1 ? 'ðŸ“š ' + s.books.length + ' à¦Ÿà¦¾ à¦†à¦²à¦¾à¦¦à¦¾ à¦¬à¦‡ — à¦ªà§à¦°à¦¤à¦¿à¦Ÿà¦¾ à¦›à¦¾à¦¤à§à¦°à¦¦à§‡à¦° English à¦ªà§‡à¦œà§‡ à¦†à¦²à¦¾à¦¦à¦¾ à¦Ÿà§à¦¯à¦¾à¦¬:' : 'ðŸ“š à¦à¦–à¦¨ à§§à¦Ÿà¦¾ à¦¬à¦‡ à¦†à¦›à§‡:') + '</div>' +\ns.books.map((b, i) => '<div style=\"display:flex;align-items:center;gap:8px;padding:8px 12px;margin-top:6px;border:1px solid var(--line);border-radius:10px;background:var(--paper)\"><span style=\"font-size:18px\">' + bIc[i % bIc.length] + '</span><b style=\"flex:1;min-width:0\">' + esc(b.name) + '</b><span class=\"tag\">' + b.topics + ' à¦Ÿà¦ªà¦¿à¦• Â· ' + b.pages + ' à¦ªà§ƒà¦·à§à¦
à¦¾</span></div>').join('') +\n(s.books.length < 2 ? '<p class=\"small mute\" style=\"margin-top:8px\">âš
ï¸ à¦à¦–à¦¨ à¦®à¦¾à¦¤à§à¦° à§§à¦Ÿà¦¾ à¦¬à¦‡ à¦¦à§‡à¦–à¦¾ à¦¯à¦¾à¦šà§à¦›à§‡à¥¤ à¦†à¦°à§‡à¦•à¦Ÿà¦¾ à¦¬à¦‡ <b>à¦†à¦²à¦¾à¦¦à¦¾</b> à¦°à¦¾à¦–à¦¤à§‡ à¦¹à¦²à§‡ <b>à¦­à¦¿à¦¨à§à¦¨ à¦¨à¦¾à¦®</b> à¦¦à¦¿à¦¯à¦¼à§‡ à¦†à¦ªà¦²à§‹à¦¡ à¦•à¦°à§à¦¨ — à¦à¦•à¦‡ à¦¨à¦¾à¦® à¦¦à¦¿à¦²à§‡ à¦†à¦—à§‡à¦°à¦Ÿà¦¾ à¦°à¦¿à¦ªà§à¦²à§‡à¦¸ à¦¹à¦¯à¦¼à¥¤</p>' : '<p class=\"small\" style=\"margin-top:8px;color:var(--ok)\">âœ… à¦¬à¦‡à¦—à§à¦²à§‹ à¦†à¦²à¦¾à¦¦à¦¾ à¦†à¦›à§‡ — à¦à¦•à¦Ÿà¦¾à¦° à¦­à§‡à¦¤à¦° à¦†à¦°à§‡à¦•à¦Ÿà¦¾ à¦¢à§‹à¦•à§‡à¦¨à¦¿à¥¤</p>') +\n'</div>' : '';\ng('grSt').innerHTML = s.ready ? '<div class=\"row\" style=\"gap:10px;flex-wrap:wrap\"><span class=\"tag open\">âœ“ à¦¬à¦‡ à¦¯à§‹à¦— à¦•à¦°à¦¾ à¦†à¦›à§‡</span><span class=\"tag\">' + s.topics + ' à¦Ÿà¦ªà¦¿à¦•</span><span class=\"tag\">' + s.pages + ' à¦ªà§ƒà¦·à§à¦
à¦¾</span><span class=\"tag\">' + s.qs + ' MCQ (à¦‰à¦¤à§à¦¤à¦°à¦¸à¦¹)</span>' + (s.src ? '<span class=\"tag open\">ðŸ“„ PDF à¦­à¦¾à¦—: ' + s.src + 'à¦Ÿà¦¾</span>' : '<span class=\"tag warn\">ðŸ“„ PDF à¦«à§‹à¦²à§à¦¡à¦¾à¦° à¦¦à§‡à¦“à¦¯à¦¼à¦¾ à¦¹à¦¯à¦¼à¦¨à¦¿</span>') + '<span class=\"tag ' + (s.bnDone >= s.pages ? 'open' : 'warn') + '\">' + (s.src ? 'âœ¨ à¦ªà¦°à¦¿à¦·à§à¦•à¦¾à¦° + à¦¬à¦¾à¦‚à¦²à¦¾' : 'à¦¬à¦¾à¦‚à¦²à¦¾') + ': ' + s.bnDone + ' à¦ªà§ƒà¦·à§à¦
à¦¾ à¦¹à¦¯à¦¼à§‡à¦›à§‡</span>' + (s.running ? '<span class=\"tag warn\">â³ à¦¬à¦¾à¦‚à¦²à¦¾ à¦¬à¦¾à¦¨à¦¾à¦¨à§‹ à¦šà¦²à¦›à§‡</span>' : '') + '</div>' + booksHtml : '<p class=\"notice\">à¦à¦–à¦¨à§‹ à¦¬à¦‡ à¦†à¦ªà¦²à§‹à¦¡ à¦•à¦°à¦¾ à¦¹à¦¯à¦¼à¦¨à¦¿à¥¤ à¦¨à¦¿à¦šà§‡ à¦«à¦¾à¦‡à¦²à¦Ÿà¦¾ à¦¦à¦¿à¦¨à¥¤</p>';\n} catch (e) { g('grSt').innerHTML = '<p class=\"notice err\">' + esc(e.message) + '</p>'; }\n};\nst();\n// yes/no popup â†’ resolves true/false\nconst confirmBox = (title, body, yesTxt) => new Promise(res => { const m = modal('<h3>' + title + '</h3><p class=\"mute\" style=\"white-space:pre-wrap\">' + body + '</p><div class=\"row\"><button class=\"btn warm\" id=\"cY\">' + (yesTxt || 'à¦¹à§à¦¯à¦¾à¦, à¦šà¦¾à¦²à¦¿à¦¯à¦¼à§‡ à¦¯à¦¾à¦“') + '</button><button class=\"btn ghost\" id=\"cN\">à¦¬à¦¾à¦¤à¦¿à¦²</button></div>'); m.querySelector('#cY').onclick = () => { closeModal(); res(true); }; m.querySelector('#cN').onclick = () => { closeModal(); res(false); }; });\n// turn a file name into a clean book name, so each file becomes its own separate section\nconst nameFromFile = f => f.name.replace(/\\.(json|gz)+$/ig, '').replace(/[-_]+/g, ' ').replace(/grammar\\s*book/ig, '').replace(/\\s+/g, ' ').trim() || 'Grammar';\n// read one book file â†’ { topics, jsonName }\nconst readBook = async f => {\nlet text;\nif (/\\.gz$/i.test(f.name) && typeof DecompressionStream !== 'undefined') text = await new Response(f.stream().pipeThrough(new DecompressionStream('gzip'))).text();\nelse text = await f.text();\nlet book; try { book = JSON.parse(text); } catch (e) { throw new Error('\"' + f.name + '\" à¦
à¦¿à¦• à¦¨à¦¯à¦¼ — grammar-book à¦«à¦¾à¦‡à¦² à¦¨à¦¯à¦¼à¥¤'); }\nconst topics = (book && book.topics) || []; if (!topics.length) throw new Error('\"' + f.name + '\" à¦ à¦•à§‹à¦¨à§‹ à¦Ÿà¦ªà¦¿à¦• à¦¨à§‡à¦‡à¥¤');\nreturn { topics, jsonName: (book.name || '').trim() };\n};\n// suggest a book name from the file name (only when one file is chosen)\ng('grF').onchange = () => { const fs = g('grF').files; if (fs.length === 1 && !g('grName').value.trim()) g('grName').value = nameFromFile(fs[0]); else if (fs.length > 1) g('grName').value = ''; };\ng('grUp').onclick = async ev => {\nconst files = [...g('grF').files]; if (!files.length) return toast('à¦†à¦—à§‡ à¦«à¦¾à¦‡à¦² à¦¬à§‡à¦›à§‡ à¦¨à¦¿à¦¨');\nconst single = files.length === 1;\nconst btn = ev.target; btn.disabled = true; const say = t => { btn.textContent = t; };\nconst reset = () => { btn.disabled = false; say('â¬† à¦†à¦ªà¦²à§‹à¦¡ à¦•à¦°à§‹'); };\n// existing book names once, so we can warn before replacing\nsay('â³ à¦†à¦—à§‡à¦° à¦¬à¦‡ à¦¦à§‡à¦–à¦›à¦¿â€¦');\nlet existing = [];\ntry { const gl = await api('gramList'); existing = [...new Set((gl.topics || []).map(t => t.book || gl.name || 'Grammar'))].filter(Boolean); } catch (e) {}\nconst haveNames = new Set(existing), results = [];\nlet okCount = 0, fi = 0;\nfor (const f of files) {\nfi++; const pre = single ? '' : 'à¦«à¦¾à¦‡à¦² ' + fi + '/' + files.length + ': ';\ntry {\nsay('â³ ' + pre + 'à¦ªà¦¡à¦¼à¦›à¦¿â€¦');\nconst { topics, jsonName } = await readBook(f);\n// book name: single file â†’ text box wins; many files â†’ each keeps its own file name\nlet bookName = single ? ((g('grName').value || '').trim() || jsonName || nameFromFile(f)) : (jsonName || nameFromFile(f));\n// SAFEGUARD 1 — always a clear name, so two books never share one bucket and mix\nif (!bookName) { if (single) { toast('à¦¬à¦‡à¦¯à¦¼à§‡à¦° à¦à¦•à¦Ÿà¦¾ à¦¨à¦¾à¦® à¦²à¦¿à¦–à§à¦¨, à¦¤à¦¾à¦°à¦ªà¦° à¦†à¦ªà¦²à§‹à¦¡ à¦•à¦°à§à¦¨à¥¤'); g('grName').focus(); return reset(); } bookName = nameFromFile(f); }\n// SAFEGUARD 2 — never silently replace an existing book: ask first\nif (haveNames.has(bookName)) {\nconst go = await confirmBox('\"' + bookName + '\" à¦¨à¦¾à¦®à§‡ à¦¬à¦‡ à¦†à¦—à§‡ à¦¥à§‡à¦•à§‡à¦‡ à¦†à¦›à§‡', (single ? '' : '(à¦«à¦¾à¦‡à¦² ' + fi + '/' + files.length + ')\\n\\n') + 'à¦†à¦ªà¦²à§‹à¦¡ à¦•à¦°à¦²à§‡ à¦“à¦‡ à¦¬à¦‡à¦Ÿà¦¾à¦‡ à¦¨à¦¤à§à¦¨ à¦•à¦°à§‡ à¦¬à¦¸à¦¬à§‡ (à¦°à¦¿à¦ªà§à¦²à§‡à¦¸ à¦¹à¦¬à§‡) — à¦¨à¦¤à§à¦¨ à¦†à¦²à¦¾à¦¦à¦¾ à¦¬à¦‡ à¦¹à¦¬à§‡ à¦¨à¦¾à¥¤ à¦¬à¦¾à¦•à¦¿ à¦¬à¦‡ à¦†à¦²à¦¾à¦¦à¦¾à¦‡ à¦¥à¦¾à¦•à¦¬à§‡à¥¤\\n\\nà¦†à¦²à¦¾à¦¦à¦¾ à¦¨à¦¤à§à¦¨ à¦¬à¦‡ à¦šà¦¾à¦‡à¦²à§‡ à¦¬à¦¾à¦¤à¦¿à¦² à¦•à¦°à§‡ à¦…à¦¨à§à¦¯ à¦¨à¦¾à¦® à¦¦à¦¿à¦¨à¥¤', 'à¦à¦‡ à¦¬à¦‡à¦Ÿà¦¾ à¦°à¦¿à¦ªà§à¦²à§‡à¦¸ à¦•à¦°à§‹');\nif (!go) { results.push('â­ \"' + bookName + '\" à¦¬à¦¾à¦¦ à¦¦à§‡à¦“à¦¯à¦¼à¦¾ à¦¹à¦²à§‹'); continue; }\n} else if (single && existing.length) {\nconst go = await confirmBox('à¦¨à¦¤à§à¦¨ à¦†à¦²à¦¾à¦¦à¦¾ à¦¬à¦‡: \"' + bookName + '\"', 'à¦à¦Ÿà¦¾ à¦†à¦—à§‡à¦° à¦¬à¦‡à¦¯à¦¼à§‡à¦° à¦ªà¦¾à¦¶à§‡ à¦¨à¦¤à§à¦¨ à¦†à¦²à¦¾à¦¦à¦¾ Grammar section à¦¹à¦¬à§‡à¥¤ à¦†à¦—à§‡à¦° à¦¬à¦‡ à¦
à¦¿à¦• à¦¥à¦¾à¦•à¦¬à§‡:\\nâ€¢ ' + existing.map(esc).join('\\nâ€¢ '), 'à¦¹à§à¦¯à¦¾à¦, à¦†à¦²à¦¾à¦¦à¦¾ à¦¬à¦‡ à¦¯à§‹à¦— à¦•à¦°à§‹');\nif (!go) return reset();\n}\nconst ver = String(Date.now()).slice(-8) + fi, done = [];\nfor (let i = 0; i < topics.length; i++) {\nsay('â³ ' + pre + 'à¦Ÿà¦ªà¦¿à¦• ' + (i + 1) + '/' + topics.length);\nlet ok = null;\nfor (let a = 0; a < 3 && !ok; a++) { try { ok = await api('gramImportTopic', PW, ver, topics[i]); } catch (e) { if (a === 2) throw e; await new Promise(r => setTimeout(r, 2000)); } }\ndone.push(ok);\n}\nsay('â³ ' + pre + 'à¦¶à§‡à¦· à¦•à¦°à¦›à¦¿â€¦');\nconst r = await api('gramImportEnd', PW, ver, bookName, done);\nhaveNames.add(bookName); okCount++;\nresults.push('âœ“ \"' + bookName + '\" — ' + r.topics + ' à¦Ÿà¦ªà¦¿à¦•, ' + r.pages + ' à¦ªà§ƒà¦·à§à¦
à¦¾' + (r.books > 1 ? ' Â· à¦®à§‹à¦Ÿ ' + r.books + 'à¦Ÿà¦¾ à¦¬à¦‡' : ''));\n} catch (e) { results.push('âœ— ' + (f.name) + ': ' + e.message); }\n}\nstore.set('gbList', null); GB.list = null; GB.pages = {}; GB.qs = {};\ntoast(single ? (results[0] || 'à¦¹à¦¯à¦¼à¦¨à¦¿') : (okCount + '/' + files.length + 'à¦Ÿà¦¾ à¦¬à¦‡ à¦¯à§‹à¦— à¦¹à¦¯à¦¼à§‡à¦›à§‡:\\n' + results.join('\\n')));\nreset(); st();\n};\ng('grSrcB').onclick = async ev => { const v = g('grSrc').value.trim(); if (!v) return toast('à¦«à§‹à¦²à§à¦¡à¦¾à¦°à§‡à¦° à¦²à¦¿à¦‚à¦• à¦¦à¦¿à¦¨'); ev.target.disabled = true; try { const n = await api('gramSrcSet', PW, v); toast('âœ“ ' + n + 'à¦Ÿà¦¾ PDF à¦­à¦¾à¦— à¦ªà¦¾à¦“à¦¯à¦¼à¦¾ à¦—à§‡à¦›à§‡'); GB.pages = {}; } catch (e) { toast(e.message); } ev.target.disabled = false; st(); };\ng('grBn').onclick = async ev => { ev.target.disabled = true; try { await api('gramBnAll', PW, true); toast('âœ“ à¦¶à§à¦°à§ à¦¹à¦¯à¦¼à§‡à¦›à§‡à¥¤ à¦ªà§‡à¦œ à¦¬à¦¨à§à¦§ à¦•à¦°à§‡ à¦¦à¦¿à¦²à§‡à¦“ à¦šà¦²à¦¬à§‡à¥¤'); } catch (e) { toast(e.message); } ev.target.disabled = false; st(); };\ng('grStop').onclick = async () => { try { await api('gramBnAll', PW, false); toast('à¦¥à¦¾à¦®à¦¾à¦¨à§‹ à¦¹à¦¯à¦¼à§‡à¦›à§‡'); } catch (e) { toast(e.message); } st(); };\n}\nfunction grammarPane(P) {\nP.innerHTML = '<input type=\"search\" id=\"gS\" placeholder=\"ðŸ” à¦Ÿà¦ªà¦¿à¦• à¦–à§à¦à¦œà§‹ (à¦¯à§‡à¦®à¦¨: tense, voice, preposition)\" style=\"margin-bottom:14px\"><div id=\"gL\"></div>';\nconst draw = q => {\nq = (q || '').toLowerCase();\ndocument.getElementById('gL').innerHTML = LEVELS.map(([lv, ic, name, bn]) => {\nconst ts = GRAM.filter(g => g.lv === lv && (!q || (g.t + ' ' + g.bn).toLowerCase().includes(q)));\nreturn ts.length ? '<h3 style=\"margin:14px 0 8px\">' + ic + ' ' + name + ' <span class=\"mute small\">Â· ' + bn + '</span></h3><div class=\"grid\" style=\"grid-template-columns:repeat(auto-fill,minmax(240px,1fr));gap:10px\">' + ts.map(g => '<button class=\"card gcard' + (gPassed(g.id) ? ' ok' : '') + '\" data-tp=\"' + g.id + '\"><b>' + (gPassed(g.id) ? 'âœ“ ' : '') + esc(g.t) + '</b><span class=\"small mute\">' + esc(g.bn) + '</span><span class=\"small\">' + g.qs.length + ' à¦ªà§à¦°à§à¦¯à¦¾à¦•à¦Ÿà¦¿à¦¸' + (gDone()[g.id] ? ' Â· à¦¸à§‡à¦°à¦¾ ' + gDone()[g.id] + '%' : '') + '</span></button>').join('') + '</div>' : '';\n}).join('') || '<div class=\"card empty\">à¦•à¦¿à¦›à§ à¦ªà¦¾à¦“à¦¯à¦¼à¦¾ à¦¯à¦¾à¦¯à¦¼à¦¨à¦¿à¥¤</div>';\n};\ndraw(); document.getElementById('gS').oninput = e => draw(e.target.value);\nP.onclick = e => { const b = e.target.closest('[data-tp]'); if (b) topicView(P, b.dataset.tp); };\n}\nfunction topicView(P, id) {\nconst i = GRAM.findIndex(g => g.id === id), g = GRAM[i]; if (!g) return;\nconst lv = LEVELS.find(l => l[0] === g.lv), prev = GRAM[i - 1], next = GRAM[i + 1];\nP.innerHTML = '<div class=\"row\" style=\"justify-content:space-between;margin-bottom:12px\"><button class=\"btn ghost sm\" id=\"tBack\">â† à¦¸à¦¬ à¦Ÿà¦ªà¦¿à¦•</button><span class=\"tag\">' + lv[1] + ' ' + lv[2] + ' Â· à¦Ÿà¦ªà¦¿à¦• ' + (i + 1) + '/' + GRAM.length + '</span></div>' +\n'<div class=\"card topic\"><h2>' + esc(g.t) + '</h2><div class=\"mute\" style=\"margin-bottom:12px\">' + esc(g.bn) + '</div>' + g.body.map(l => '<p class=\"gl\">' + mdLite(l) + '</p>').join('') +\n'<h3 style=\"margin:16px 0 8px\">à¦‰à¦¦à¦¾à¦¹à¦°à¦£ (à¦²à¦¾à¦‡à¦¨ à¦§à¦°à§‡ à¦¬à¦¾à¦‚à¦²à¦¾)</h3><ol class=\"lines\">' + g.ex.map(([en, bn]) => '<li><div class=\"en\">' + esc(en) + ' <button class=\"say\" data-say=\"' + esc(en.replace(/^[âœ“âœ—]\\s*/, '').split(' â†’ ').pop()) + '\" aria-label=\"Listen\">ðŸ”Š</button></div><div class=\"bn\">' + esc(bn) + '</div></li>').join('') + '</ol>' +\n(SITE.aiOn ? '<div class=\"row\" style=\"gap:8px;flex-wrap:wrap;margin-top:4px\"><button class=\"btn sm warm\" id=\"tMemo\">ðŸ’¡ à¦®à¦¨à§‡ à¦°à¦¾à¦–à¦¾à¦° à¦•à§Œà¦¶à¦² + à¦‰à¦¦à¦¾à¦¹à¦°à¦£</button><button class=\"btn sm ghost\" id=\"tMore\">ðŸ¤– à¦†à¦°à§‹ à¦¸à¦¹à¦œ à¦•à¦°à§‡ à¦¬à§à¦à¦¿à¦¯à¦¼à§‡ à¦¦à¦¾à¦“</button></div><div id=\"tAI\" style=\"margin-top:10px\"></div>' : '') + '</div>' +\n'<div class=\"card\" style=\"margin-top:18px\"><h3>ðŸ“ à¦ªà§à¦°à§à¦¯à¦¾à¦•à¦Ÿà¦¿à¦¸</h3><p class=\"small mute\" style=\"margin:4px 0 10px\">à§­à§¦% à¦¬à¦¾ à¦¬à§‡à¦¶à¦¿ à¦ªà§‡à¦²à§‡ à¦Ÿà¦ªà¦¿à¦• à¦ªà¦¾à¦¸ à¦¹à¦¬à§‡à¥¤' + (gDone()[g.id] ? ' à¦¤à§‹à¦®à¦¾à¦° à¦¸à§‡à¦°à¦¾: <b>' + gDone()[g.id] + '%</b>' : '') + '</p><div class=\"row\" style=\"gap:8px\"><button class=\"btn\" id=\"tQ\">â–¶ à¦ªà§à¦°à§à¦¯à¦¾à¦•à¦Ÿà¦¿à¦¸ à¦¶à§à¦°à§ (' + g.qs.length + ' à¦ªà§à¦°à¦¶à§à¦¨)</button>' + (SITE.aiOn ? '<button class=\"btn warm\" id=\"tAIq\">ðŸ¤– AI à¦¦à¦¿à¦¯à¦¼à§‡ à¦†à¦°à§‹ à§§à§¦à¦Ÿà¦¾ à¦¨à¦¤à§à¦¨ à¦ªà§à¦°à¦¶à§à¦¨</button>' : '') + '</div><div id=\"tQuiz\" style=\"margin-top:12px\"></div></div>' +\n'<div class=\"row\" style=\"justify-content:space-between;margin-top:14px\">' + (prev ? '<button class=\"btn ghost sm\" data-tp=\"' + prev.id + '\">â† ' + esc(prev.t) + '</button>' : '<span></span>') + (next ? '<button class=\"btn sm\" data-tp=\"' + next.id + '\">' + esc(next.t) + ' â†’</button>' : '') + '</div>';\nconst done = p => { setGScore(g.id, p); };\ndocument.getElementById('tBack').onclick = () => { engTab = 'grammar'; englishPage(); };\ndocument.getElementById('tQ').onclick = () => { const box = document.getElementById('tQuiz'); runQuiz(box, g.qs.map(([q, opts, c, exp]) => ({ q, opts, correct: c, exp })).sort(() => Math.random() - 0.5), g.t, done); box.scrollIntoView({ behavior: 'smooth', block: 'start' }); };\nconst tm = document.getElementById('tMore'); if (tm) tm.onclick = () => aiInto(document.getElementById('tAI'), 'English grammar à¦à¦° \"' + g.t + '\" (' + g.bn + ') à¦¸à¦¹à¦œ à¦¬à¦¾à¦‚à¦²à¦¾à¦¯à¦¼ à¦¬à§à¦à¦¿à¦¯à¦¼à§‡ à¦¦à¦¾à¦“: à¦¨à¦¿à¦¯à¦¼à¦®à¦—à§à¦²à§‹ à¦ªà¦¯à¦¼à§‡à¦¨à§à¦Ÿ à¦•à¦°à§‡, à§«à¦Ÿà¦¾ à¦¨à¦¤à§à¦¨ à¦‰à¦¦à¦¾à¦¹à¦°à¦£ (English + à¦¬à¦¾à¦‚à¦²à¦¾ à¦…à¦°à§à¦¥ à¦²à¦¾à¦‡à¦¨ à¦§à¦°à§‡), à¦†à¦° à¦ªà¦°à§€à¦•à§à¦·à¦¾à¦¯à¦¼ à¦›à¦¾à¦¤à§à¦°à¦°à¦¾ à¦•à§‹à¦¥à¦¾à¦¯à¦¼ à¦­à§à¦² à¦•à¦°à§‡à¥¤');\nconst tmo = document.getElementById('tMemo'); if (tmo) tmo.onclick = () => aiInto(document.getElementById('tAI'), 'English grammar à¦à¦° \"' + g.t + '\" (' + g.bn + ') à¦Ÿà¦ªà¦¿à¦•à§‡à¦° à¦ªà§à¦°à¦¤à¦¿à¦Ÿà¦¾ à¦—à§à¦°à§à¦¤à§à¦¬à¦ªà§‚à¦°à§à¦£ à¦¨à¦¿à¦¯à¦¼à¦®à§‡à¦° à¦œà¦¨à§à¦¯ à¦®à¦¨à§‡ à¦°à¦¾à¦–à¦¾à¦° à¦¸à¦¹à¦œ à¦•à§Œà¦¶à¦² à¦¦à¦¾à¦“à¥¤ à¦ªà§à¦°à¦¤à¦¿à¦Ÿà¦¾ à¦¨à¦¿à¦¯à¦¼à¦®à§‡à¦° à¦œà¦¨à§à¦¯ à¦à¦‡ à¦«à¦°à¦®à§à¦¯à¦¾à¦Ÿà§‡ à¦²à§‡à¦–à§‹: (à§§) ðŸ“Œ à¦¨à¦¿à¦¯à¦¼à¦® — à¦à¦• à¦²à¦¾à¦‡à¦¨à§‡, (à§¨) ðŸ’¡ à¦®à¦¨à§‡ à¦°à¦¾à¦–à¦¾à¦° à¦•à§Œà¦¶à¦² — à¦à¦•à¦Ÿà¦¾ à¦›à¦¡à¦¼à¦¾/mnemonic à¦¬à¦¾ à¦¶à¦°à§à¦Ÿà¦•à¦¾à¦Ÿ à¦¸à§‚à¦¤à§à¦°, (à§©) ðŸŒ à¦¬à¦¾à¦¸à§à¦¤à¦¬ à¦‰à¦¦à¦¾à¦¹à¦°à¦£ — à¦à¦•à¦Ÿà¦¾ English à¦¬à¦¾à¦•à§à¦¯, à¦¤à¦¾à¦° à¦¨à¦¿à¦šà§‡ à¦¬à¦¾à¦‚à¦²à¦¾ à¦…à¦°à§à¦¥, (à§ª) âŒ à¦­à§à¦² vs âœ… à¦
à¦¿à¦• — à¦›à¦¾à¦¤à§à¦°à¦°à¦¾ à¦¯à§‡à¦–à¦¾à¦¨à§‡ à¦­à§à¦² à¦•à¦°à§‡ à¦¤à¦¾à¦° à¦à¦•à¦Ÿà¦¾ à¦‰à¦¦à¦¾à¦¹à¦°à¦£à¥¤ à¦¸à¦¹à¦œ à¦¬à¦¾à¦‚à¦²à¦¾à¦¯à¦¼, à¦®à¦œà¦¾ à¦•à¦°à§‡ à¦²à§‡à¦–à§‹ à¦¯à¦¾à¦¤à§‡ à¦¸à¦¹à¦œà§‡ à¦®à¦¨à§‡ à¦¥à¦¾à¦•à§‡à¥¤');\nconst ta = document.getElementById('tAIq');\nif (ta) ta.onclick = async () => {\nconst box = document.getElementById('tQuiz'), me = getMe(); ta.disabled = true; const stop = ticker(ta, 'â³ AI à¦ªà§à¦°à¦¶à§à¦¨ à¦¬à¦¾à¦¨à¦¾à¦šà§à¦›à§‡â€¦');\ntry { const qs = await api('englishAI', 'quiz', g.t + ' (' + lv[2] + ') set ' + (1 + Math.floor(Math.random() * 6)), g.lv === 'beg' ? 'easy' : g.lv === 'adv' ? 'hard' : 'medium', me.roll || '', me.token || ''); runQuiz(box, qs, g.t + ' Â· AI', done); box.scrollIntoView({ behavior: 'smooth', block: 'start' }); }\ncatch (er) { box.innerHTML = '<p class=\"notice err\">' + esc(er.message) + '</p>'; }\nstop(); ta.disabled = false; ta.textContent = 'ðŸ¤– AI à¦¦à¦¿à¦¯à¦¼à§‡ à¦†à¦°à§‹ à§§à§¦à¦Ÿà¦¾ à¦¨à¦¤à§à¦¨ à¦ªà§à¦°à¦¶à§à¦¨';\n};\nP.onclick = e => { const b = e.target.closest('[data-tp]'); if (b) topicView(P, b.dataset.tp); };\nwindow.scrollTo(0, 0);\n}\n/* ðŸ“– paste any English: line by line Bangla + pronunciation, or read a story */\nfunction readerPane(P) {\nconst mine = store.get('aiStories', []), last = store.get('lastRead', null);\nconst samples = STORIES.map(s => ({ title: s.title, titleBn: s.titleBn, moral: s.moral, lines: s.lines.map(([en, bn]) => ({ en, bn })), words: s.words.map(([w, bn]) => ({ w, bn })) })).concat(mine);\nP.innerHTML = '<div class=\"card\"><h3>ðŸ“‹ à¦¯à§‡à¦•à§‹à¦¨à§‹ English à¦²à§‡à¦–à¦¾ paste à¦•à¦°à§‹</h3><p class=\"small mute\" style=\"margin:4px 0 10px\">à¦¬à¦‡, à¦ªà¦¤à§à¦°à¦¿à¦•à¦¾, à¦ªà§à¦°à¦¶à§à¦¨, à¦¯à§‡à¦•à§‹à¦¨à§‹ à¦²à§‡à¦–à¦¾à¥¤ AI à¦ªà§à¦°à¦¤à¦¿à¦Ÿà¦¾ à¦²à¦¾à¦‡à¦¨à§‡à¦° à¦¨à¦¿à¦šà§‡ à¦¬à¦¾à¦‚à¦²à¦¾ à¦‰à¦šà§à¦šà¦¾à¦°à¦£ à¦†à¦° à¦¬à¦¾à¦‚à¦²à¦¾ à¦…à¦°à§à¦¥ à¦²à¦¿à¦–à§‡ à¦¦à§‡à¦¬à§‡, ðŸ”Š à¦šà¦¾à¦ªà¦²à§‡ à¦¶à§à¦¨à¦¤à§‡à¦“ à¦ªà¦¾à¦°à¦¬à§‡à¥¤ (à¦¬à¦¾à¦‚à¦²à¦¾ à¦²à¦¿à¦–à¦²à§‡ English à¦ à¦…à¦¨à§à¦¬à¦¾à¦¦ à¦•à¦°à§‡ à¦¦à§‡à¦¬à§‡)</p>' +\n'<textarea id=\"rT\" rows=\"6\" placeholder=\"Paste English text hereâ€¦ à¦¯à§‡à¦®à¦¨: Education is the backbone of a nation. Without education no nation can prosper.\"></textarea><div class=\"row\" style=\"margin-top:10px;gap:8px\"><button class=\"btn warm\" id=\"rGo\">ðŸ” à¦²à¦¾à¦‡à¦¨ à¦§à¦°à§‡ à¦¬à¦¾à¦‚à¦²à¦¾ à¦“ à¦‰à¦šà§à¦šà¦¾à¦°à¦£</button><button class=\"btn ghost\" id=\"rSay\">ðŸ”Š à¦ªà§à¦°à§‹à¦Ÿà¦¾ à¦¶à§‹à¦¨à§‹</button><span class=\"small mute\" id=\"rN\"></span></div></div>' +\n'<div id=\"rOut\"></div>' +\n'<h3 style=\"margin:22px 0 10px\">ðŸ“š à¦¨à¦®à§à¦¨à¦¾ à¦—à¦²à§à¦ª (à¦¶à§à¦¨à§‡ à¦¶à§à¦¨à§‡ à¦ªà¦¡à¦¼à§‹)</h3><div class=\"row\" style=\"gap:8px\" id=\"rS\">' + samples.map((s, i) => '<button class=\"subc\" data-rs=\"' + i + '\">' + (i >= STORIES.length ? 'ðŸ¤– ' : 'ðŸ“– ') + esc(s.title) + '</button>').join('') + '</div>' +\n(SITE.aiOn ? '<div class=\"card\" style=\"margin-top:14px\"><h3>ðŸ¤– AI à¦¦à¦¿à¦¯à¦¼à§‡ à¦¨à¦¤à§à¦¨ à¦—à¦²à§à¦ª</h3><div class=\"f2\" style=\"margin-top:8px\"><div><label for=\"sT\">à¦—à¦²à§à¦ª à¦•à§€ à¦¨à¦¿à¦¯à¦¼à§‡?</label><input type=\"text\" id=\"sT\" placeholder=\"à¦¯à§‡à¦®à¦¨: a brave girl, friendship, cricket\"></div><div><label for=\"sL\">à¦²à§‡à¦­à§‡à¦²</label><select id=\"sL\"><option value=\"easy\">à¦¸à¦¹à¦œ</option><option value=\"medium\">à¦®à¦¾à¦à¦¾à¦°à¦¿</option><option value=\"hard\">à¦•à¦
à¦¿à¦¨ (admission/BCS)</option></select></div></div><button class=\"btn\" id=\"sGo\" style=\"margin-top:12px\">ðŸ¤– à¦—à¦²à§à¦ª à¦¬à¦¾à¦¨à¦¾à¦“</button></div>' : '');\nconst rT = document.getElementById('rT'), out = document.getElementById('rOut');\nrT.oninput = () => { document.getElementById('rN').textContent = rT.value.length ? rT.value.length + ' / 3000 à¦…à¦•à§à¦·à¦°' : ''; };\nconst show = (d, title) => {\nconst showBn = store.get('showBn', true), showPr = store.get('showPr', true);\nout.innerHTML = '<div class=\"card story\" style=\"margin-top:14px\"><div class=\"row\" style=\"justify-content:space-between\"><h3>' + esc(title || 'à¦¤à§‹à¦®à¦¾à¦° à¦²à§‡à¦–à¦¾') + (d.titleBn ? ' <span class=\"mute small\">Â· ' + esc(d.titleBn) + '</span>' : '') + '</h3><div class=\"row\" style=\"gap:6px\"><button class=\"btn sm\" id=\"rAll\">â–¶ à¦¶à§‹à¦¨à§‹</button><button class=\"btn sm ghost\" id=\"rPr\">' + (showPr ? 'à¦‰à¦šà§à¦šà¦¾à¦°à¦£ à¦²à§à¦•à¦¾à¦“' : 'à¦‰à¦šà§à¦šà¦¾à¦°à¦£ à¦¦à§‡à¦–à¦¾à¦“') + '</button><button class=\"btn sm ghost\" id=\"rBn\">' + (showBn ? 'à¦¬à¦¾à¦‚à¦²à¦¾ à¦²à§à¦•à¦¾à¦“' : 'à¦¬à¦¾à¦‚à¦²à¦¾ à¦¦à§‡à¦–à¦¾à¦“') + '</button></div></div>' +\n'<ol class=\"lines\">' + d.lines.map((l, i) => '<li id=\"ln' + i + '\"><div class=\"en\">' + esc(l.en) + ' <button class=\"say\" data-say=\"' + esc(l.en) + '\" aria-label=\"Listen\">ðŸ”Š</button><button class=\"say\" data-say=\"' + esc(l.en) + '\" data-slow=\"1\" aria-label=\"Listen slowly\">ðŸ¢</button></div>' + (showPr && l.pron ? '<div class=\"pr\">ðŸ—£ ' + esc(l.pron) + '</div>' : '') + (showBn ? '<div class=\"bn\">' + esc(l.bn) + '</div>' : '') + '</li>').join('') + '</ol>' +\n(d.moral ? '<div class=\"tnote\">ðŸŒŸ <b>à¦¶à¦¿à¦•à§à¦·à¦¾:</b> ' + esc(d.moral) + '</div>' : '') +\n(d.words && d.words.length ? '<h3 style=\"margin:16px 0 8px\">ðŸ”¤ à¦¨à¦¤à§à¦¨ à¦¶à¦¬à§à¦¦</h3><div class=\"row\" style=\"gap:8px\">' + d.words.map(w => '<button class=\"tip\" data-say=\"' + esc(w.w) + '\"><b>' + esc(w.w) + '</b>' + (w.pron ? ' (' + esc(w.pron) + ')' : '') + ' = ' + esc(w.bn) + '</button>').join('') + '</div>' : '') + '</div>';\ndocument.getElementById('rBn').onclick = () => { store.set('showBn', !showBn); show(d, title); };\ndocument.getElementById('rPr').onclick = () => { store.set('showPr', !showPr); show(d, title); };\ndocument.getElementById('rAll').onclick = () => playLines(out, d.lines);\nout.scrollIntoView({ behavior: 'smooth', block: 'start' }); markStudied();\n};\nif (last) show(last.d, last.title);\ndocument.getElementById('rSay').onclick = () => rT.value.trim() ? speak(rT.value.trim(), 0.85) : toast('à¦†à¦—à§‡ à¦•à¦¿à¦›à§ paste à¦•à¦°à§‹');\ndocument.getElementById('rGo').onclick = async ev => {\nconst t = rT.value.trim(); if (!t) return toast('à¦†à¦—à§‡ à¦•à¦¿à¦›à§ paste à¦•à¦°à§‹');\nif (!SITE.aiOn) return toast('AI à¦à¦–à¦¨ à¦šà¦¾à¦²à§ à¦¨à§‡à¦‡');\nconst btn = ev.target, me = getMe(); btn.disabled = true; const stop = ticker(btn, 'â³ AI à¦ªà¦¡à¦¼à¦›à§‡â€¦');\ntry { const d = await api('englishAI', 'lines', t.slice(0, 3000), 'easy', me.roll || '', me.token || ''); store.set('lastRead', { d, title: '' }); show(d, ''); }\ncatch (er) { toast(er.message); }\nstop(); btn.disabled = false; btn.textContent = 'ðŸ” à¦²à¦¾à¦‡à¦¨ à¦§à¦°à§‡ à¦¬à¦¾à¦‚à¦²à¦¾ à¦“ à¦‰à¦šà§à¦šà¦¾à¦°à¦£';\n};\nP.querySelectorAll('[data-rs]').forEach(b => b.onclick = () => { const s = samples[+b.dataset.rs]; show(s, s.title); });\nconst go = document.getElementById('sGo');\nif (go) go.onclick = async () => {\nconst me = getMe(); go.disabled = true; const stop = ticker(go, 'â³ AI à¦—à¦²à§à¦ª à¦²à¦¿à¦–à¦›à§‡â€¦');\ntry { const st = await api('englishAI', 'story', document.getElementById('sT').value.trim(), document.getElementById('sL').value, me.roll || '', me.token || ''); mine.unshift(st); store.set('aiStories', mine.slice(0, 6)); stop(); readerPane(P); show(st, st.title); }\ncatch (er) { stop(); toast(er.message); go.disabled = false; go.textContent = 'ðŸ¤– à¦—à¦²à§à¦ª à¦¬à¦¾à¦¨à¦¾à¦“'; }\n};\n}\nfunction playLines(root, lines) {\nif (!('speechSynthesis' in window)) return toast('à¦à¦‡ à¦¬à§à¦°à¦¾à¦‰à¦œà¦¾à¦°à§‡ à¦¶à§‹à¦¨à¦¾à¦° à¦¸à§à¦¬à¦¿à¦§à¦¾ à¦¨à§‡à¦‡');\nspeechSynthesis.cancel(); let k = 0;\nconst next = () => { root.querySelectorAll('.lines li').forEach(li => li.classList.remove('on')); if (k >= lines.length || !document.body.contains(root)) return; const li = root.querySelector('#ln' + k); if (li) { li.classList.add('on'); li.scrollIntoView({ block: 'center', behavior: 'smooth' }); } const u = speak(lines[k].en, 0.85); k++; if (u) u.onend = next; };\nnext();\n}\n/* âœï¸ writing practice with AI score and corrections */\nfunction writePane(P) {\nconst hist = store.get('wHist', []), avg = hist.length ? Math.round(hist.reduce((a, h) => a + h.score, 0) * 10 / hist.length) / 10 : 0;\nlet kind = store.get('wKind', 'sent'), drill = store.get('wDrill', 0) % DRILLS.length, topicI = 0;\nconst draw = () => {\nconst task = WRITE_TASKS.find(t => t[0] === kind), list = WRITE_TOPICS[kind] || [];\nconst prompt = kind === 'sent' ? DRILLS[drill][0] : kind === 'free' ? '' : list[topicI % list.length];\nP.innerHTML = '<div class=\"stats\"><div class=\"stat\"><b>' + hist.length + '</b><span>à¦¬à¦¾à¦° à¦²à¦¿à¦–à§‡à¦›à§‹</span></div><div class=\"stat\"><b>' + (hist.length ? avg + '/10' : '—') + '</b><span>à¦—à¦¡à¦¼ à¦¸à§à¦•à§‹à¦°</span></div><div class=\"stat\"><b>' + (hist.length ? Math.max(...hist.map(h => h.score)) + '/10' : '—') + '</b><span>à¦¸à§‡à¦°à¦¾</span></div></div>' +\n'<div class=\"row\" style=\"gap:8px;margin-bottom:14px\">' + WRITE_TASKS.map(([k, l]) => '<button class=\"subc' + (k === kind ? ' on' : '') + '\" data-wk=\"' + k + '\">' + l + '</button>').join('') + '</div>' +\n'<div class=\"card\"><div class=\"small mute\">' + esc(task[2]) + '</div>' + (prompt ? '<h3 style=\"margin:6px 0 10px\">' + esc(prompt) + '</h3>' : '') + (kind !== 'free' ? '<button class=\"btn sm ghost\" id=\"wNext\" style=\"margin-bottom:10px\">ðŸ”€ à¦…à¦¨à§à¦¯ ' + (kind === 'sent' ? 'à¦¬à¦¾à¦•à§à¦¯' : 'à¦Ÿà¦ªà¦¿à¦•') + '</button>' : '') +\n'<textarea id=\"wT\" rows=\"' + (kind === 'sent' ? 2 : 8) + '\" placeholder=\"à¦à¦–à¦¾à¦¨à§‡ English à¦ à¦²à§‡à¦–à§‹â€¦\"></textarea><div class=\"row\" style=\"margin-top:10px;gap:8px\"><button class=\"btn warm\" id=\"wGo\">âœ” AI à¦¦à¦¿à¦¯à¦¼à§‡ à¦šà§‡à¦• à¦•à¦°à§‹</button>' + (kind === 'sent' ? '<button class=\"btn ghost\" id=\"wAns\">à¦‰à¦¤à§à¦¤à¦° à¦¦à§‡à¦–à§‹</button>' : '') + '<span class=\"small mute\" id=\"wC\"></span></div><div id=\"wOut\" style=\"margin-top:12px\"></div></div>';\nP.querySelectorAll('[data-wk]').forEach(b => b.onclick = () => { kind = b.dataset.wk; store.set('wKind', kind); topicI = 0; draw(); });\nconst nx = document.getElementById('wNext'); if (nx) nx.onclick = () => { if (kind === 'sent') { drill = (drill + 1) % DRILLS.length; store.set('wDrill', drill); } else topicI++; draw(); };\nconst wT = document.getElementById('wT'); wT.oninput = () => { const n = wT.value.trim().split(/\\s+/).filter(Boolean).length; document.getElementById('wC').textContent = n ? n + ' à¦¶à¦¬à§à¦¦' : ''; };\nconst an = document.getElementById('wAns'); if (an) an.onclick = () => { document.getElementById('wOut').innerHTML = '<div class=\"exp\" style=\"white-space:normal\">âœ… à¦¨à¦®à§à¦¨à¦¾ à¦‰à¦¤à§à¦¤à¦°: <b>' + esc(DRILLS[drill][1]) + '</b> <button class=\"say\" data-say=\"' + esc(DRILLS[drill][1]) + '\">ðŸ”Š</button></div>'; };\ndocument.getElementById('wGo').onclick = async ev => {\nconst text = wT.value.trim(); if (!text) return toast('à¦†à¦—à§‡ à¦•à¦¿à¦›à§ à¦²à§‡à¦–à§‹');\nif (!SITE.aiOn) { if (kind === 'sent') an.click(); else toast('AI à¦à¦–à¦¨ à¦šà¦¾à¦²à§ à¦¨à§‡à¦‡'); return; }\nconst btn = ev.target, me = getMe(), out = document.getElementById('wOut'); btn.disabled = true; const stop = ticker(btn, 'â³ AI à¦šà§‡à¦• à¦•à¦°à¦›à§‡â€¦');\nconst taskTxt = kind === 'sent' ? 'Translate into English: ' + prompt + ' (model answer: ' + DRILLS[drill][1] + ')' : task[2] + (prompt || '');\ntry {\nconst r = await api('englishAI', 'check', JSON.stringify({ task: taskTxt, text }), kind === 'sent' ? 'easy' : 'medium', me.roll || '', me.token || '');\nhist.unshift({ kind, score: r.score, time: Date.now() }); store.set('wHist', hist.slice(0, 100)); markStudied(); if (r.score >= 8) confetti();\nout.innerHTML = '<div class=\"card wres\"><div class=\"row\" style=\"gap:14px;align-items:center\"><div class=\"ring\" style=\"width:80px;height:80px\">' + ringSvg(r.score * 10, r.score >= 7 ? 'var(--ok)' : r.score >= 4 ? 'var(--teal2)' : 'var(--bad)') + '<b><span>' + r.score + '<small>/10</small></span></b></div><div><b>' + esc(r.praise || scoreMsg(r.score * 10)[0]) + '</b></div></div>' +\n(r.mistakes.length ? '<h3 style=\"margin:14px 0 6px\">âŒ à¦­à§à¦²à¦—à§à¦²à§‹</h3><div class=\"scroll\"><table><thead><tr><th>à¦­à§à¦²</th><th>à¦¸à¦
à¦¿à¦•</th><th>à¦•à§‡à¦¨</th></tr></thead><tbody>' + r.mistakes.map(m => '<tr><td style=\"color:var(--bad)\"><s>' + esc(m.wrong) + '</s></td><td style=\"color:var(--ok)\"><b>' + esc(m.right) + '</b></td><td class=\"small\">' + esc(m.why) + '</td></tr>').join('') + '</tbody></table></div>' : '<p class=\"notice\" style=\"margin-top:12px\">âœ… à¦•à§‹à¦¨à§‹ à¦­à§à¦² à¦ªà¦¾à¦“à¦¯à¦¼à¦¾ à¦¯à¦¾à¦¯à¦¼à¦¨à¦¿!</p>') +\n'<h3 style=\"margin:14px 0 6px\">âœ” à¦
à¦¿à¦• à¦•à¦°à¦¾ à¦²à§‡à¦–à¦¾</h3><div class=\"exp\" style=\"white-space:pre-wrap\">' + esc(r.corrected) + ' <button class=\"say\" data-say=\"' + esc(r.corrected) + '\">ðŸ”Š</button></div>' +\n(r.better ? '<h3 style=\"margin:14px 0 6px\">ðŸŒŸ à¦†à¦°à§‹ à¦¸à§à¦¨à§à¦¦à¦° à¦•à¦°à§‡ à¦²à¦¿à¦–à¦²à§‡</h3><div class=\"exp\" style=\"white-space:pre-wrap;background:#fff8e6;border-color:#f3dfa8;color:#5b4200\">' + esc(r.better) + '</div>' : '') +\n(r.tips ? '<div class=\"tnote\" style=\"margin-top:12px\">ðŸ’¡ ' + esc(r.tips) + '</div>' : '') + '</div>';\n} catch (er) { out.innerHTML = '<p class=\"notice err\">' + esc(er.message) + '</p>'; }\nstop(); btn.disabled = false; btn.textContent = 'âœ” AI à¦¦à¦¿à¦¯à¦¼à§‡ à¦šà§‡à¦• à¦•à¦°à§‹';\n};\n};\ndraw();\n}\n/* ðŸ—£ pronunciation */\nfunction pronPane(P) {\nconst SR = window.SpeechRecognition || window.webkitSpeechRecognition;\nP.innerHTML = '<div class=\"card\" style=\"margin-bottom:18px\"><h3>à¦¯à§‡à¦•à§‹à¦¨à§‹ à¦¶à¦¬à§à¦¦ à¦¬à¦¾ à¦¬à¦¾à¦•à§à¦¯à§‡à¦° à¦‰à¦šà§à¦šà¦¾à¦°à¦£ à¦¶à§‡à¦–à§‹</h3><div class=\"linkbox\" style=\"margin-top:10px\"><input type=\"text\" id=\"pw2\" placeholder=\"English à¦¶à¦¬à§à¦¦ à¦¬à¦¾ à¦¬à¦¾à¦•à§à¦¯ à¦²à§‡à¦–à§‹, à¦¯à§‡à¦®à¦¨: Knowledge is power\"><button class=\"btn\" id=\"pSay\">ðŸ”Š à¦¶à§‹à¦¨à§‹</button><button class=\"btn ghost\" id=\"pSlow\">ðŸ¢ à¦§à§€à¦°à§‡</button></div>' +\n'<div class=\"row\" style=\"gap:8px;margin-top:10px\">' + (SITE.aiOn ? '<button class=\"btn sm warm\" id=\"pAI\">ðŸ—£ à¦¬à¦¾à¦‚à¦²à¦¾à¦¯à¦¼ à¦‰à¦šà§à¦šà¦¾à¦°à¦£ à¦“ à¦…à¦°à§à¦¥</button>' : '') + (SR ? '<button class=\"btn sm ghost\" id=\"pMic\">ðŸŽ¤ à¦¨à¦¿à¦œà§‡ à¦¬à¦²à§‡ à¦¦à§‡à¦–à§‹</button>' : '') + '</div><div id=\"pOut\" style=\"margin-top:10px\"></div></div>' +\n'<div class=\"card\"><h3>à¦¯à§‡ à¦¶à¦¬à§à¦¦à¦—à§à¦²à§‹à¦° à¦‰à¦šà§à¦šà¦¾à¦°à¦£à§‡ à¦¸à¦¬à¦¾à¦‡ à¦­à§à¦² à¦•à¦°à§‡</h3><div class=\"scroll\"><table style=\"margin-top:8px\"><thead><tr><th>Word</th><th>à¦‰à¦šà§à¦šà¦¾à¦°à¦£</th><th>à¦…à¦°à§à¦¥</th><th></th></tr></thead><tbody>' + PRON.map(([w, b, m]) => '<tr><td><b>' + esc(w) + '</b></td><td>' + esc(b) + '</td><td class=\"small\">' + esc(m) + '</td><td><button class=\"btn sm ghost\" data-say=\"' + esc(w) + '\" aria-label=\"Listen\">ðŸ”Š</button></td></tr>').join('') + '</tbody></table></div></div>';\nconst val = () => document.getElementById('pw2').value.trim();\ndocument.getElementById('pSay').onclick = () => val() ? speak(val(), 0.9) : toast('à¦†à¦—à§‡ à¦•à¦¿à¦›à§ à¦²à§‡à¦–à§‹');\ndocument.getElementById('pSlow').onclick = () => val() ? speak(val(), 0.55) : toast('à¦†à¦—à§‡ à¦•à¦¿à¦›à§ à¦²à§‡à¦–à§‹');\nconst ai = document.getElementById('pAI');\nif (ai) ai.onclick = async () => {\nif (!val()) return toast('à¦†à¦—à§‡ à¦•à¦¿à¦›à§ à¦²à§‡à¦–à§‹');\nconst me = getMe(), out = document.getElementById('pOut'); ai.disabled = true; const stop = ticker(ai, 'â³');\ntry { const d = await api('englishAI', 'lines', val(), 'easy', me.roll || '', me.token || ''); out.innerHTML = '<ol class=\"lines\">' + d.lines.map(l => '<li><div class=\"en\">' + esc(l.en) + ' <button class=\"say\" data-say=\"' + esc(l.en) + '\">ðŸ”Š</button><button class=\"say\" data-say=\"' + esc(l.en) + '\" data-slow=\"1\">ðŸ¢</button></div><div class=\"pr\">ðŸ—£ ' + esc(l.pron) + '</div><div class=\"bn\">' + esc(l.bn) + '</div></li>').join('') + '</ol>' + (d.words.length ? '<div class=\"row\" style=\"gap:6px\">' + d.words.map(w => '<button class=\"tip\" data-say=\"' + esc(w.w) + '\"><b>' + esc(w.w) + '</b> (' + esc(w.pron) + ') = ' + esc(w.bn) + '</button>').join('') + '</div>' : ''); }\ncatch (er) { out.innerHTML = '<p class=\"notice err\">' + esc(er.message) + '</p>'; }\nstop(); ai.disabled = false; ai.textContent = 'ðŸ—£ à¦¬à¦¾à¦‚à¦²à¦¾à¦¯à¦¼ à¦‰à¦šà§à¦šà¦¾à¦°à¦£ à¦“ à¦…à¦°à§à¦¥';\n};\nconst mic = document.getElementById('pMic');\nif (mic) mic.onclick = () => {\nconst target = val(); if (!target) return toast('à¦†à¦—à§‡ à¦¯à§‡ à¦¶à¦¬à§à¦¦à¦Ÿà¦¾ à¦¬à¦²à¦¬à§‡ à¦¸à§‡à¦Ÿà¦¾ à¦²à§‡à¦–à§‹');\nconst r = new SR(); r.lang = 'en-US'; r.interimResults = false; r.maxAlternatives = 3;\nmic.disabled = true; mic.textContent = 'ðŸŽ¤ à¦¬à¦²à§‹â€¦ (à¦¶à§à¦¨à¦›à¦¿)';\nr.onresult = ev => { const heard = [...ev.results[0]].map(a => a.transcript.trim()); const norm = s => s.toLowerCase().replace(/[^a-z ]/g, '').trim(); const ok = heard.some(h => norm(h) === norm(target));\ndocument.getElementById('pOut').innerHTML = '<div class=\"exp\" style=\"white-space:normal\">' + (ok ? 'âœ… à¦¦à¦¾à¦°à§à¦£! à¦¤à§‹à¦®à¦¾à¦° à¦‰à¦šà§à¦šà¦¾à¦°à¦£ à¦
à¦¿à¦• à¦¹à¦¯à¦¼à§‡à¦›à§‡à¥¤' : 'ðŸ¤” à¦¶à§à¦¨à¦²à¦¾à¦®: \"<b>' + esc(heard[0] || '') + '</b>\"à¥¤ à¦†à¦¬à¦¾à¦° à¦šà§‡à¦·à§à¦Ÿà¦¾ à¦•à¦°à§‹, à¦†à¦—à§‡ ðŸ”Š à¦¶à§à¦¨à§‡ à¦¨à¦¾à¦“à¥¤') + '</div>'; if (ok) markStudied(); };\nr.onerror = () => toast('à¦®à¦¾à¦‡à¦•à§à¦°à§‹à¦«à§‹à¦¨ à¦šà¦¾à¦²à§ à¦•à¦°à¦¾ à¦¯à¦¾à¦¯à¦¼à¦¨à¦¿');\nr.onend = () => { mic.disabled = false; mic.textContent = 'ðŸŽ¤ à¦¨à¦¿à¦œà§‡ à¦¬à¦²à§‡ à¦¦à§‡à¦–à§‹'; };\ntry { r.start(); } catch (e) { mic.disabled = false; }\n};\n}\n\n/* ðŸ… achievements on the student profile (from this phone's progress) */\nfunction achievementsHtml() {\nconst st = streakInfo(), gp = GRAM.filter(g => gPassed(g.id)).length, wr = store.get('wHist', []).length, sp = Object.keys(store.get('spOk', {})).length;\nconst prac = store.get('prac', []).length, pomo = Object.keys(localStorage).filter(k => k.indexOf('oe_pomo_') === 0).reduce((a, k) => a + (Number(localStorage.getItem(k)) || 0), 0);\nconst courses = (store.get('courses', []) || []).filter(c => coursePct(c.id, c.count) >= 100).length;\nconst B = [['ðŸ”¥', 'à¦Ÿà¦¾à¦¨à¦¾ à§© à¦¦à¦¿à¦¨', (st.best || 0) >= 3], ['ðŸŒŸ', 'à¦Ÿà¦¾à¦¨à¦¾ à§­ à¦¦à¦¿à¦¨', (st.best || 0) >= 7], ['ðŸ†', 'à¦Ÿà¦¾à¦¨à¦¾ à§©à§¦ à¦¦à¦¿à¦¨', (st.best || 0) >= 30], ['ðŸ“˜', 'à§«à¦Ÿà¦¾ Grammar à¦Ÿà¦ªà¦¿à¦•', gp >= 5], ['ðŸŽ“', 'à§¨à§¦à¦Ÿà¦¾ Grammar à¦Ÿà¦ªà¦¿à¦•', gp >= 20], ['âœï¸', 'à§§à§¦ à¦¬à¦¾à¦° à¦²à§‡à¦–à¦¾ à¦ªà§à¦°à§à¦¯à¦¾à¦•à¦Ÿà¦¿à¦¸', wr >= 10], ['ðŸ—£', 'à§§à§¦à¦Ÿà¦¾ à¦¬à¦¾à¦•à§à¦¯ à¦¬à¦²à¦¾', sp >= 10], ['ðŸ“', 'à§«à¦Ÿà¦¾ PDF à¦ªà§à¦°à§à¦¯à¦¾à¦•à¦Ÿà¦¿à¦¸', prac >= 5], ['ðŸ…', 'à§§à§¦à¦Ÿà¦¾ à¦«à§‹à¦•à¦¾à¦¸ à¦¸à§‡à¦¶à¦¨', pomo >= 10], ['ðŸŽ¯', 'à¦à¦•à¦Ÿà¦¾ à¦•à§‹à¦°à§à¦¸ à¦¶à§‡à¦·', courses >= 1]];\nconst got = B.filter(b => b[2]).length;\nreturn '<div class=\"sec\"><h2>ðŸ… à¦†à¦®à¦¾à¦° à¦…à¦°à§à¦œà¦¨</h2><span class=\"tag\">' + got + ' / ' + B.length + '</span></div><div class=\"card\"><div class=\"badges\">' + B.map(([ic, l, ok]) => '<div class=\"badge' + (ok ? ' ok' : '') + '\"><i>' + ic + '</i><span>' + l + '</span></div>').join('') + '</div>' +\n'<div class=\"stats\" style=\"margin:14px 0 0\"><div class=\"stat\"><b>' + st.n + '</b><span>ðŸ”¥ à¦Ÿà¦¾à¦¨à¦¾ à¦¦à¦¿à¦¨</span></div><div class=\"stat\"><b>' + gp + '</b><span>ðŸ“˜ Grammar à¦ªà¦¾à¦¸</span></div><div class=\"stat\"><b>' + wr + '</b><span>âœï¸ à¦²à§‡à¦–à¦¾</span></div><div class=\"stat\"><b>' + pomo + '</b><span>ðŸ… à¦«à§‹à¦•à¦¾à¦¸ à¦¸à§‡à¦¶à¦¨</span></div></div></div>';\n}\n\n\n/* ================= ðŸ“„ full mark sheet for guardians ================= */\nfunction msGrade(p) { p = Number(p) || 0; return p >= 80 ? 'A+' : p >= 70 ? 'A' : p >= 60 ? 'A-' : p >= 50 ? 'B' : p >= 40 ? 'C' : p >= 33 ? 'D' : 'F'; }\nfunction msFrom(st, rows) {\nrows = (rows || []).filter(r => r.checked !== false).slice().sort((a, b) => (b.time || 0) - (a.time || 0));\nconst n = rows.length, avg = n ? Math.round(rows.reduce((t, r) => t + Number(r.percent || 0), 0) * 10 / n) / 10 : 0;\nreturn { roll: st.roll, name: st.name || (rows[0] && rows[0].name) || '', cls: st.cls || '', school: st.school || '', gname: st.gname || '', gemail: st.gemail || '', gphone: st.gphone || '',\nrows, count: n, avg, best: n ? Math.max(...rows.map(r => Number(r.percent || 0))) : 0, grade: msGrade(avg) };\n}\nfunction msData(roll) {\nconst d = T.data, k = String(roll).toLowerCase(), ex = {};\nd.exams.forEach(x => ex[x.id] = x);\nconst st = (d.students || []).find(s => String(s.roll).toLowerCase() === k) || { roll };\nconst rows = d.results.filter(r => String(r.roll).toLowerCase() === k && r.checked && ex[r.examId]).map(r => {\nconst all = d.results.filter(o => o.examId === r.examId && o.checked);\nreturn { examTitle: ex[r.examId].title, name: r.name, time: r.time, score: r.score, total: r.total, percent: r.percent, rank: 1 + all.filter(o => o.score > r.score).length, of: all.length };\n});\nreturn msFrom(st, rows);\n}\nfunction msHtml(m) {\nconst dt = t => t ? new Date(t).toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' }) : '';\nreturn '<div class=\"ms\"><div class=\"ms-h\"><div><b>' + esc(SITE.brand || 'Online Exam') + ' Â· à¦®à¦¾à¦°à§à¦•à¦¶à¦¿à¦Ÿ</b><span>' + esc([SITE.name, SITE.org].filter(Boolean).join(' Â· ')) + '</span></div><span class=\"ms-g\">' + m.grade + '</span></div>' +\n'<div class=\"ms-who\"><div><span>à¦¨à¦¾à¦®</span><b>' + esc(m.name || '—') + '</b></div><div><span>à¦°à§‹à¦²</span><b>' + esc(m.roll) + '</b></div><div><span>à¦¶à§à¦°à§‡à¦£à¦¿</span><b>' + esc(m.cls || '—') + '</b></div><div><span>à¦ªà§à¦°à¦¤à¦¿à¦·à§à¦
à¦¾à¦¨</span><b>' + esc(m.school || '—') + '</b></div></div>' +\n'<div class=\"ms-st\">' + [['à¦®à§‹à¦Ÿ à¦ªà¦°à§€à¦•à§à¦·à¦¾', m.count], ['à¦—à¦¡à¦¼', m.avg + '%'], ['à¦¸à§‡à¦°à¦¾', m.best + '%'], ['à¦—à§à¦°à§‡à¦¡', m.grade]].map(([l, v]) => '<div><b>' + v + '</b><span>' + l + '</span></div>').join('') + '</div>' +\n(m.count ? '<table class=\"ms-t\"><thead><tr><th>#</th><th>à¦ªà¦°à§€à¦•à§à¦·à¦¾</th><th>à¦¤à¦¾à¦°à¦¿à¦–</th><th>à¦¨à¦®à§à¦¬à¦°</th><th>%</th><th>à¦—à§à¦°à§‡à¦¡</th><th>à¦¸à§à¦¥à¦¾à¦¨</th></tr></thead><tbody>' +\nm.rows.map((r, i) => '<tr><td>' + (i + 1) + '</td><td>' + esc(r.examTitle) + '</td><td>' + dt(r.time) + '</td><td>' + num(r.score) + ' / ' + num(r.total) + '</td><td>' + r.percent + '%</td><td><b>' + msGrade(r.percent) + '</b></td><td>' + (r.rank ? r.rank + ' / ' + r.of : '—') + '</td></tr>').join('') + '</tbody></table>' : '<p class=\"mute\">à¦à¦–à¦¨à§‹ à¦•à§‹à¦¨à§‹ à¦ªà¦°à§€à¦•à§à¦·à¦¾à¦° à¦«à¦² à¦¨à§‡à¦‡à¥¤</p>') +\n'<p class=\"ms-f\">' + esc(SITE.name || '') + (SITE.phone ? ' Â· ' + esc(SITE.phone) : '') + ' Â· ' + new Date().toLocaleDateString('en-GB') + '</p></div>';\n}\nconst MS_CSS = '.ms{font-family:\"Hind Siliguri\",Arial,sans-serif;color:#14272b;max-width:760px;margin:auto}.ms-h{display:flex;justify-content:space-between;align-items:center;background:#0e4d57;color:#fff;padding:16px 18px;border-radius:12px 12px 0 0}.ms-h b{font-size:20px;display:block}.ms-h span{font-size:12px;opacity:.85}.ms-g{font-size:26px!important;font-weight:800;background:#fff;color:#0e4d57;border-radius:10px;padding:4px 12px;opacity:1!important}.ms-who{display:grid;grid-template-columns:1fr 1fr;gap:8px;padding:14px 18px;border:1px solid #d6e3e5;border-top:0}.ms-who span,.ms-st span{display:block;font-size:11px;color:#5b6e72}.ms-st{display:grid;grid-template-columns:repeat(4,1fr);border:1px solid #d6e3e5;border-top:0}.ms-st div{padding:10px;text-align:center;border-right:1px solid #d6e3e5}.ms-st div:last-child{border:0}.ms-st b{font-size:20px;color:#0e4d57}.ms-t{width:100%;border-collapse:collapse;font-size:13px;margin-top:12px}.ms-t th{background:#0e4d57;color:#fff;padding:7px;text-align:left}.ms-t td{border-bottom:1px solid #e3ecee;padding:7px}.ms-t tr:nth-child(even) td{background:#f4f9f9}.ms-f{font-size:11px;color:#5b6e72;margin-top:14px}';\nfunction printSheet(html) {\nconst w = window.open('', '_blank');\nif (!w) { toast('Pop-up à¦¬à¦¨à§à¦§ à¦†à¦›à§‡à¥¤ à¦¬à§à¦°à¦¾à¦‰à¦œà¦¾à¦°à§‡ pop-up allow à¦•à¦°à§à¦¨à¥¤'); return; }\nw.document.write('<!DOCTYPE html><html><head><meta charset=\"utf-8\"><meta name=\"viewport\" content=\"width=device-width,initial-scale=1\"><title>Marksheet</title><style>body{margin:16px;-webkit-print-color-adjust:exact;print-color-adjust:exact}' + MS_CSS + '@media print{.np{display:none}}</' + 'style></head><body><div class=\"np\" style=\"text-align:center;margin-bottom:12px\"><button onclick=\"print()\" style=\"padding:10px 18px;font-size:15px;border-radius:8px;border:0;background:#0e4d57;color:#fff\">ðŸ–¨ Print / Save as PDF</button></div>' + html + '</body></html>');\nw.document.close(); setTimeout(() => { try { w.focus(); w.print(); } catch (e) {} }, 400);\n}\nfunction msWa(m) {\nreturn 'à¦†à¦¸à¦¸à¦¾à¦²à¦¾à¦®à§ à¦†à¦²à¦¾à¦‡à¦•à§à¦®à¥¤ ' + m.name + ' (Roll ' + m.roll + ') à¦à¦° à¦®à¦¾à¦°à§à¦•à¦¶à¦¿à¦Ÿ:\\n' + m.rows.map((r, i) => (i + 1) + '. ' + r.examTitle + ': ' + num(r.score) + '/' + num(r.total) + ' (' + r.percent + '%, ' + msGrade(r.percent) + (r.rank ? ', à¦¸à§à¦¥à¦¾à¦¨ ' + r.rank + '/' + r.of : '') + ')').join('\\n') +\n'\\n\\nà¦®à§‹à¦Ÿ à¦ªà¦°à§€à¦•à§à¦·à¦¾ ' + m.count + ' Â· à¦—à¦¡à¦¼ ' + m.avg + '% Â· à¦—à§à¦°à§‡à¦¡ ' + m.grade + '\\n' + (SITE.name || '') + (SITE.phone ? ' Â· ' + SITE.phone : '');\n}\nfunction openSheet(roll) {\nconst m = msData(roll), ph = bdPhone(m.gphone);\nconst md = modal('<div class=\"row\" style=\"justify-content:space-between;margin-bottom:10px\"><h3>ðŸ“„ à¦®à¦¾à¦°à§à¦•à¦¶à¦¿à¦Ÿ Â· ' + esc(m.name || roll) + '</h3><button class=\"btn sm ghost\" id=\"no\">âœ•</button></div>' +\n'<p class=\"small mute\" style=\"margin:0 0 10px\">à¦…à¦­à¦¿à¦­à¦¾à¦¬à¦•: ' + esc(m.gname || '—') + (m.gphone ? ' Â· ðŸ“± ' + esc(m.gphone) : '') + (m.gemail ? ' Â· ðŸ“§ ' + esc(m.gemail) : ' Â· <span style=\"color:var(--bad)\">à¦‡à¦®à§‡à¦‡à¦² à¦¨à§‡à¦‡</span>') + '</p>' +\n'<div class=\"row\" style=\"gap:8px;margin-bottom:12px\">' + (m.gemail ? '<button class=\"btn warm\" id=\"msE\">ðŸ“§ à¦à¦• à¦•à§à¦²à¦¿à¦•à§‡ à¦‡à¦®à§‡à¦‡à¦² (PDF à¦¸à¦¹)</button>' : '') +\n'<a class=\"btn\" id=\"msW\" target=\"_blank\" rel=\"noopener\" href=\"https://wa.me/' + ph + '?text=' + encodeURIComponent(msWa(m)) + '\">ðŸ’¬ WhatsApp</a><button class=\"btn ghost\" id=\"msP\">ðŸ–¨ Print / PDF</button><button class=\"btn ghost\" id=\"msC\">Copy</button></div>' +\n'<style>' + MS_CSS + '</' + 'style><div class=\"ms-wrap\">' + msHtml(m) + '</div>', true);\nmd.querySelector('#no').onclick = closeModal;\nmd.querySelector('#msP').onclick = () => printSheet(msHtml(m));\nmd.querySelector('#msC').onclick = () => copyText(msWa(m));\nconst e = md.querySelector('#msE');\nif (e) e.onclick = async () => {\ne.disabled = true; const stop = ticker(e, 'â³ à¦ªà¦¾à¦
à¦¾à¦¨à§‹ à¦¹à¦šà§à¦›à§‡â€¦');\ntry { const r = await api('sendMarkSheets', PW, [m.roll]); stop(); if (r.sent.length) { e.textContent = 'âœ“ à¦‡à¦®à§‡à¦‡à¦² à¦—à§‡à¦›à§‡'; toast('ðŸ“§ à¦®à¦¾à¦°à§à¦•à¦¶à¦¿à¦Ÿ à¦—à§‡à¦›à§‡: ' + r.sent[0].to); } else { e.textContent = 'à¦¯à¦¾à¦¯à¦¼à¦¨à¦¿'; e.disabled = false; toast(r.failed.length ? 'à¦¯à¦¾à¦¯à¦¼à¦¨à¦¿: ' + r.failed[0].why : 'à¦•à§‹à¦¨à§‹ à¦°à§‡à¦œà¦¾à¦²à§à¦Ÿ à¦¨à§‡à¦‡'); } }\ncatch (er) { stop(); e.disabled = false; e.textContent = 'ðŸ“§ à¦†à¦¬à¦¾à¦° à¦šà§‡à¦·à§à¦Ÿà¦¾'; toast(er.message); }\n};\n}\nfunction sheetAll() {\nconst d = T.data, rolls = [...new Set(d.results.filter(r => r.checked).map(r => String(r.roll).toLowerCase()))];\nconst st = k => (d.students || []).find(s => String(s.roll).toLowerCase() === k) || {};\nconst withMail = rolls.filter(k => st(k).gemail), noMail = rolls.filter(k => !st(k).gemail);\nconst md = modal('<div class=\"row\" style=\"justify-content:space-between\"><h3>ðŸ“¨ à¦¸à¦¬à¦¾à¦° à¦…à¦­à¦¿à¦­à¦¾à¦¬à¦•à¦•à§‡ à¦®à¦¾à¦°à§à¦•à¦¶à¦¿à¦Ÿ</h3><button class=\"btn sm ghost\" id=\"no\">âœ•</button></div>' +\n'<div class=\"stats\" style=\"margin:12px 0\"><div class=\"stat\"><b>' + rolls.length + '</b><span>à¦°à§‡à¦œà¦¾à¦²à§à¦Ÿ à¦†à¦›à§‡</span></div><div class=\"stat\"><b style=\"color:var(--ok)\">' + withMail.length + '</b><span>à¦‡à¦®à§‡à¦‡à¦² à¦†à¦›à§‡</span></div><div class=\"stat\"><b style=\"color:var(--warm)\">' + noMail.length + '</b><span>à¦‡à¦®à§‡à¦‡à¦² à¦¨à§‡à¦‡</span></div></div>' +\n(withMail.length ? '<button class=\"btn warm\" id=\"msGo\" style=\"width:100%;justify-content:center;font-size:16px\">ðŸ“§ à¦à¦• à¦•à§à¦²à¦¿à¦•à§‡ ' + withMail.length + ' à¦œà¦¨à¦•à§‡ à¦ªà¦¾à¦
à¦¾à¦“ (PDF à¦¸à¦¹)</button>' : '<p class=\"notice\">à¦•à§‹à¦¨à§‹ à¦…à¦­à¦¿à¦­à¦¾à¦¬à¦•à§‡à¦° à¦‡à¦®à§‡à¦‡à¦² à¦¨à§‡à¦‡à¥¤ Student à¦°à¦¾ à¦ªà§à¦°à§‹à¦«à¦¾à¦‡à¦²à§‡ \"à¦…à¦­à¦¿à¦­à¦¾à¦¬à¦•à§‡à¦° à¦‡à¦®à§‡à¦‡à¦²\" à¦¦à¦¿à¦²à§‡ à¦à¦• à¦•à§à¦²à¦¿à¦•à§‡ à¦ªà¦¾à¦
à¦¾à¦¨à§‹ à¦¯à¦¾à¦¬à§‡à¥¤</p>') +\n'<div id=\"msRes\" class=\"small\" style=\"margin-top:10px\"></div>' +\n(noMail.length ? '<h4 style=\"margin:16px 0 6px\">ðŸ’¬ à¦‡à¦®à§‡à¦‡à¦² à¦¨à§‡à¦‡: WhatsApp à¦ à¦ªà¦¾à¦
à¦¾à¦¨ (à¦ªà§à¦°à¦¤à¦¿à¦Ÿà¦¾à¦¯à¦¼ à¦à¦• à¦Ÿà§à¦¯à¦¾à¦ª)</h4><div class=\"scroll\" style=\"max-height:260px\"><table><tbody>' + noMail.map(k => { const m = msData(k); return '<tr><td><b>' + esc(m.name || k) + '</b><div class=\"small mute\">Roll ' + esc(m.roll) + ' Â· à¦—à¦¡à¦¼ ' + m.avg + '%</div></td><td style=\"text-align:right\"><a class=\"btn sm\" target=\"_blank\" rel=\"noopener\" href=\"https://wa.me/' + bdPhone(m.gphone) + '?text=' + encodeURIComponent(msWa(m)) + '\">ðŸ’¬ WhatsApp</a></td></tr>'; }).join('') + '</tbody></table></div>' : ''), true);\nmd.querySelector('#no').onclick = closeModal;\nconst go = md.querySelector('#msGo');\nif (go) go.onclick = async () => {\ngo.disabled = true; const out = md.querySelector('#msRes'); const stop = ticker(go, 'â³ à¦®à¦¾à¦°à§à¦•à¦¶à¦¿à¦Ÿ à¦ªà¦¾à¦
à¦¾à¦¨à§‹ à¦¹à¦šà§à¦›à§‡â€¦');\nlet sent = 0, bad = [];\ntry {\nfor (let i = 0; i < withMail.length; i += 40) { // big classes go in parts so no call runs too long\nconst r = await api('sendMarkSheets', PW, withMail.slice(i, i + 40));\nsent += r.sent.length; bad = bad.concat(r.failed.map(f => f.roll + (f.why === 'quota' ? ' (à¦†à¦œà¦•à§‡à¦° à¦‡à¦®à§‡à¦‡à¦² à¦²à¦¿à¦®à¦¿à¦Ÿ à¦¶à§‡à¦·)' : '')));\nout.textContent = 'âœ“ ' + sent + ' / ' + withMail.length + ' à¦œà¦¨à¦•à§‡ à¦—à§‡à¦›à§‡â€¦';\n}\nstop(); go.textContent = 'âœ“ ' + sent + ' à¦œà¦¨à¦•à§‡ à¦®à¦¾à¦°à§à¦•à¦¶à¦¿à¦Ÿ à¦—à§‡à¦›à§‡';\nout.innerHTML = '<p class=\"notice ok\">âœ“ ' + sent + ' à¦œà¦¨ à¦…à¦­à¦¿à¦­à¦¾à¦¬à¦•à§‡à¦° à¦‡à¦®à§‡à¦‡à¦²à§‡ à¦®à¦¾à¦°à§à¦•à¦¶à¦¿à¦Ÿ (PDF à¦¸à¦¹) à¦—à§‡à¦›à§‡à¥¤' + (bad.length ? '<br>à¦¯à¦¾à¦¯à¦¼à¦¨à¦¿: ' + esc(bad.join(', ')) : '') + '</p>';\n} catch (er) { stop(); go.disabled = false; go.textContent = 'ðŸ“§ à¦†à¦¬à¦¾à¦° à¦šà§‡à¦·à§à¦Ÿà¦¾'; out.innerHTML = '<p class=\"notice err\">' + esc(er.message) + '</p>'; }\n};\n}\n\n/* ---------- routing ---------- */\nconst modeSwitch = document.getElementById('modeSwitch');\nlet mode = PAGE_RAW === 'teacher' ? 'teacher' : 'student';\nif (!LIVE && !REMOTE) { modeSwitch.classList.remove('hide'); if (location.hash === '#teacher') mode = 'teacher'; }\nif (REMOTE && (/[?&]page=teacher/.test(location.search) || location.hash === '#teacher')) mode = 'teacher';\nfunction go(m) {\nmode = m; stopTimer(); if (cleanupExam) { cleanupExam(); cleanupExam = null; }\nmodeSwitch.querySelectorAll('[data-mode]').forEach(b => b.classList.toggle('on', b.dataset.mode === m));\ndocument.getElementById('logout').classList.add('hide');\nshowNav(m === 'student'); siteReady.then(() => paintNav());\nconst b = document.querySelector('.bar'); if (b) b.remove();\ncloseModal();\nif (m === 'teacher') teacherHome(); else studentHome();\nif (m === 'student') { const me = getMe(); if (me && me.roll && me.token) _api('checkStudent', me.roll, me.token).then(c => { if (c && (c.blocked || c.status === 'blocked')) { BLOCKED = true; blockPage(); } }).catch(e => { if (e && /blocked by your teacher|block à¦•à¦°à§‡ à¦°à§‡à¦–à§‡à¦›à§‡à¦¨|teacher has blocked/i.test(e.message || '')) { BLOCKED = true; blockPage(); } }); }\n}\nmodeSwitch.onclick = e => { const b = e.target.closest('[data-mode]'); if (b) { if (!LIVE && !REMOTE) location.hash = b.dataset.mode; go(b.dataset.mode); } };\ndocument.getElementById('home').onclick = e => { e.preventDefault(); go(mode); };\n['snavTop', 'snavBot'].forEach(i => document.getElementById(i).onclick = e => { const b = e.target.closest('[data-nav]'); if (b) navGo(b.dataset.nav); });\ndocument.getElementById('logout').onclick = () => { PW = ''; ss.del('pw'); go('teacher'); };\ngo(mode);\n}\n</script>\n</body>\n</html>\n";

