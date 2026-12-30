/**
 * אתר תרגול למבחנים - צד השרת (Google Apps Script, מחובר לגיליון), גרסה 2
 * מבנה: מקצועות > נושאים (חומר לימוד) > שאלות. מבחנים ובחנים הם אירועים עם תאריך שבוחרים נושאים מתוך מקצוע.
 * לשוניות: מקצועות, משתמשים, מבחנים, נושאים, שאלות, תשובות
 * האתר מוגש גם מכאן (doGet) וגם מאתר חיצוני שקורא ל-doPost ב-JSON.
 */

var TAB = {
  subjects: 'מקצועות',
  users: 'משתמשים',
  tests: 'מבחנים',
  topics: 'נושאים',
  questions: 'שאלות',
  log: 'תשובות'
};

var HEADERS = {
  'מקצועות': ['מזהה', 'שם המקצוע', 'אייקון', 'סדר'],
  'משתמשים': ['שם', 'קוד', 'תפקיד (תלמיד/הורה)', 'מקצועות (מזהים מופרדים בפסיק)', 'הערות'],
  'מבחנים': ['מזהה', 'שם', 'מקצוע', 'תאריך', 'פעיל (כן/לא)', 'הערות', 'סוג (מבחן/בוחן)', 'נושאים (מזהים מופרדים בפסיק, ריק = כל המקצוע)'],
  'נושאים': ['מקצוע', 'מזהה נושא', 'שם הנושא', 'סדר', 'חומר לימוד'],
  'שאלות': ['מקצוע', 'נושא', 'מזהה', 'סוג', 'רמה', 'שאלה', 'קוד', 'אפשרויות', 'תשובה', 'הסבר', 'מושג', 'בדיקות', 'פעיל'],
  'תשובות': ['זמן', 'משתמש', 'מקצוע', 'נושא', 'שאלה', 'סוג', 'נכון', 'התשובה שניתנה', 'שניות', 'סשן', 'בדיקה עצמית', 'מבחן']
};

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('מתרגלים למבחן')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** API ב-JSON בשביל האתר החיצוני. גוף הבקשה: {"fn": "...", "args": [...]} */
var API_FNS = { getUserNames: getUserNames, login: login, bootstrap: bootstrap, logAnswers: logAnswers, getDashboard: getDashboard };

function doPost(e) {
  var out;
  try {
    var body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    var fn = API_FNS.hasOwnProperty(body.fn) ? API_FNS[body.fn] : null;
    if (!fn) throw new Error('פעולה לא מוכרת');
    var args = Array.isArray(body.args) ? body.args.slice(0, 5) : [];
    out = { ok: true, data: fn.apply(null, args) };
  } catch (err) {
    out = { ok: false, error: err && err.message ? err.message : String(err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/** להרצה ידנית אם חסרות לשוניות. לא מוחק כלום. */
function setupSheets() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(HEADERS).forEach(function (name) {
    var sh = ss.getSheetByName(name) || ss.insertSheet(name);
    if (sh.getLastRow() === 0) {
      sh.appendRow(HEADERS[name]);
      sh.setFrozenRows(1);
      sh.getRange(1, 1, 1, HEADERS[name].length).setFontWeight('bold');
    }
  });
}

// ---------- עזרים ----------
function rows_(name, optional) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sh) { if (optional) return []; throw new Error('חסרה בגיליון הלשונית: ' + name); }
  var v = sh.getDataRange().getValues();
  v.shift();
  return v.filter(function (r) { return r.some(function (c) { return c !== '' && c !== null; }); });
}
function s_(v) { return v === null || v === undefined ? '' : String(v).trim(); }
function list_(v) { return s_(v).split(',').map(s_).filter(String); }
function fmtDate_(v) {
  if (isDate_(v)) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return s_(v);
}
function isDate_(v) { return Object.prototype.toString.call(v) === '[object Date]'; }
function isNo_(v) { var t = s_(v).toLowerCase(); return t === 'לא' || t === 'no' || t === 'false'; }
function safeCell_(v) {
  var t = String(v === null || v === undefined ? '' : v).slice(0, 1000);
  return /^[=+\-@]/.test(t) ? "'" + t : t;
}

/** כל המבנה מהגיליון: מקצועות, מבחנים, ומיפוי ממזהה מבחן ישן למקצוע */
function catalog_() {
  var subjects = rows_(TAB.subjects, true).map(function (r) {
    return { id: s_(r[0]), name: s_(r[1]) || s_(r[0]), icon: s_(r[2]), order: Number(r[3]) || 0 };
  }).filter(function (x) { return x.id; });
  var byId = {}, byName = {};
  subjects.forEach(function (x) { byId[x.id] = x; byName[x.name] = x; });
  function subj(v) {
    v = s_(v);
    if (!v) return '';
    if (byId[v]) return v;
    if (byName[v]) return byName[v].id;
    var x = { id: v, name: v, icon: '', order: 100 + subjects.length };
    subjects.push(x); byId[v] = x; byName[v] = x;
    return v;
  }
  var testSubject = {};
  var tests = rows_(TAB.tests).map(function (r) {
    var t = {
      id: s_(r[0]), name: s_(r[1]), subject: subj(r[2]), date: fmtDate_(r[3]), active: !isNo_(r[4]),
      type: s_(r[6]) === 'בוחן' ? 'בוחן' : 'מבחן', topics: list_(r[7])
    };
    if (t.id) testSubject[t.id] = t.subject;
    return t;
  }).filter(function (t) { return t.id; });
  function toSubject(v) { v = s_(v); return testSubject[v] || subj(v); }
  subjects.sort(function (a, b) { return a.order - b.order; });
  return { subjects: subjects, tests: tests, toSubject: toSubject };
}

function users_(cat) {
  return rows_(TAB.users).map(function (r) {
    var role = s_(r[2]);
    var subs = {};
    list_(r[3]).forEach(function (x) { var s = cat ? cat.toSubject(x) : x; if (s) subs[s] = 1; });
    return {
      name: s_(r[0]),
      code: s_(r[1]),
      role: (role === 'הורה' || role.toLowerCase() === 'parent') ? 'parent' : 'student',
      subjects: Object.keys(subs)
    };
  }).filter(function (u) { return u.name; });
}

function auth_(name, code, cat) {
  name = s_(name); code = s_(code);
  var cache = CacheService.getScriptCache();
  var key = 'fail_' + Utilities.base64EncodeWebSafe(name, Utilities.Charset.UTF_8);
  var fails = Number(cache.get(key) || 0);
  if (fails >= 8) throw new Error('יותר מדי ניסיונות. נסו שוב בעוד כמה דקות.');
  var u = users_(cat).filter(function (x) { return x.name === name; })[0];
  if (!u) throw new Error('המשתמש לא נמצא');
  if (!u.code || /^לקבוע/.test(u.code)) throw new Error('עוד לא נקבע קוד למשתמש הזה. צריך לקבוע אותו בגיליון, בלשונית משתמשים.');
  var ok = u.code === code || (/^\d+$/.test(u.code) && /^\d+$/.test(code) && Number(u.code) === Number(code));
  if (!ok) {
    cache.put(key, String(fails + 1), 600);
    throw new Error('הקוד לא נכון');
  }
  return u;
}

function topics_(cat, subjIds) {
  return rows_(TAB.topics).map(function (r) {
    return { subject: cat.toSubject(r[0]), id: s_(r[1]), title: s_(r[2]), order: Number(r[3]) || 0, expl: String(r[4] || '') };
  }).filter(function (t) { return t.id && subjIds.indexOf(t.subject) >= 0; })
    .sort(function (a, b) { return a.order - b.order; });
}

function questions_(cat, subjIds) {
  return rows_(TAB.questions).filter(function (r) {
    return s_(r[2]) && !isNo_(r[12]);
  }).map(function (r) {
    var checks = null;
    if (s_(r[11])) { try { checks = JSON.parse(String(r[11])); } catch (e) { checks = null; } }
    return {
      subject: cat.toSubject(r[0]), topic: s_(r[1]), id: s_(r[2]), type: s_(r[3]) || 'output', diff: Number(r[4]) || 1,
      q: String(r[5] || ''), code: String(r[6] || ''),
      options: String(r[7] || '').split('\n').map(function (o) { return o.trim(); }).filter(String),
      answer: String(r[8] === null || r[8] === undefined ? '' : r[8]), expl: String(r[9] || ''), concept: s_(r[10]),
      checks: checks
    };
  }).filter(function (q) { return subjIds.indexOf(q.subject) >= 0; });
}

function logRows_(cat) {
  return rows_(TAB.log).map(function (r) {
    return {
      ts: isDate_(r[0]) ? r[0].getTime() : new Date(r[0]).getTime(),
      user: s_(r[1]), subject: cat.toSubject(r[2]), topic: s_(r[3]), qid: s_(r[4]), type: s_(r[5]),
      correct: r[6] === true || s_(r[6]).toUpperCase() === 'TRUE',
      given: s_(r[7]), sec: Number(r[8]) || 0, session: s_(r[9]), self: s_(r[10]) === 'כן', test: s_(r[11])
    };
  });
}

function mySubjects_(u, cat) {
  var all = cat.subjects.map(function (x) { return x.id; });
  return u.role === 'parent' ? all : all.filter(function (id) { return u.subjects.indexOf(id) >= 0; });
}

// ---------- פונקציות שהאתר קורא להן ----------
function getUserNames() {
  return users_(null).map(function (u) { return { name: u.name, role: u.role }; });
}

function login(name, code) {
  var u = auth_(name, code, null);
  return { name: u.name, role: u.role };
}

function bootstrap(name, code) {
  var cat = catalog_();
  var u = auth_(name, code, cat);
  var ids = mySubjects_(u, cat);
  var history = logRows_(cat).filter(function (l) { return l.user === u.name; })
    .map(function (l) { return [l.qid, l.correct ? 1 : 0, l.ts, l.session, l.sec, l.type]; });
  return {
    user: { name: u.name, role: u.role },
    subjects: cat.subjects.filter(function (x) { return ids.indexOf(x.id) >= 0; }),
    tests: cat.tests.filter(function (t) { return t.active && ids.indexOf(t.subject) >= 0; }),
    topics: topics_(cat, ids),
    questions: questions_(cat, ids),
    history: history
  };
}

function logAnswers(name, code, recs) {
  var u = auth_(name, code, null);
  if (!recs || !recs.length) return 0;
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(TAB.log);
    var rows = recs.slice(0, 200).map(function (r) {
      return [new Date(r.ts || Date.now()), u.name, safeCell_(r.subject || r.test), safeCell_(r.topic), safeCell_(r.qid), safeCell_(r.type),
        !!r.correct, safeCell_(r.given), Math.min(Number(r.sec) || 0, 3600), safeCell_(r.session), r.self ? 'כן' : '', safeCell_(r.subject ? r.test : '')];
    });
    sh.getRange(sh.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
  } finally {
    lock.releaseLock();
  }
  return recs.length;
}

function status_(n, acc) {
  if (!n) return 'new';
  if (acc >= 0.8 && n >= 5) return 'strong';
  if (acc >= 0.6) return 'ok';
  return 'weak';
}

function topicSummary_(tl, tp, qs) {
  var a = tl.filter(function (l) { return l.topic === tp.id; });
  var last = a.slice(-10);
  var acc = last.length ? last.filter(function (l) { return l.correct; }).length / last.length : null;
  var seen = {};
  a.forEach(function (l) { seen[l.qid] = true; });
  var qCount = qs.filter(function (q) { return q.subject === tp.subject && q.topic === tp.id; }).length;
  return { id: tp.id, title: tp.title, attempts: a.length, acc: acc, qCount: qCount, seen: Object.keys(seen).length, status: status_(a.length, acc) };
}
function readiness_(tTopics) {
  if (!tTopics.length) return 0;
  return Math.round(100 * tTopics.reduce(function (s, x) { return s + (x.acc || 0) * Math.min(1, x.attempts / 5); }, 0) / tTopics.length);
}

function getDashboard(name, code) {
  var cat = catalog_();
  var u = auth_(name, code, cat);
  if (u.role !== 'parent') throw new Error('הדשבורד פתוח רק להורה');
  var students = users_(cat).filter(function (x) { return x.role === 'student'; });
  var allIds = cat.subjects.map(function (x) { return x.id; });
  var topics = topics_(cat, allIds);
  var qs = questions_(cat, allIds);
  var qmap = {};
  qs.forEach(function (q) { qmap[q.id] = q; });
  var logs = logRows_(cat);
  var now = Date.now();
  var DAY = 86400000;
  var tz = Session.getScriptTimeZone();

  var kids = students.map(function (st) {
    var all = logs.filter(function (l) { return l.user === st.name; }).sort(function (a, b) { return a.ts - b.ts; });
    var mine = all.filter(function (l) { return l.type !== 'study'; });
    var days = {};
    var minutes = 0;
    all.forEach(function (l) {
      days[Utilities.formatDate(new Date(l.ts), tz, 'yyyy-MM-dd')] = true;
      minutes += Math.min(l.sec, l.type === 'study' ? 900 : 300) / 60;
    });
    var pst = planStats_(all, function (ts) { return Utilities.formatDate(new Date(ts), tz, 'yyyy-MM-dd'); });
    var todayK = Utilities.formatDate(new Date(now), tz, 'yyyy-MM-dd');
    var blank = function (k) { return { day: k, doneCount: 0, total: 0, minutes: 0, trophy: false }; };
    var pick = function (k) { var d = pst.days[k]; return d ? { day: k, doneCount: d.doneCount, total: d.total, minutes: d.minutes, trophy: d.trophy } : blank(k); };
    var week = [];
    for (var w = 6; w >= 0; w--) week.push(pick(planAddDays_(todayK, -w)));
    var plan = { today: pick(todayK), week: week, streak: planStreak_(pst, todayK), trophies: pst.trophies, points: pst.points, goal: PLAN_TIME_MIN };
    var activity = [];
    for (var i = 13; i >= 0; i--) {
      var d = Utilities.formatDate(new Date(now - i * DAY), tz, 'yyyy-MM-dd');
      activity.push({ day: d, n: mine.filter(function (l) { return Utilities.formatDate(new Date(l.ts), tz, 'yyyy-MM-dd') === d; }).length });
    }
    var mySubs = cat.subjects.filter(function (x) { return st.subjects.indexOf(x.id) >= 0; }).map(function (sb) {
      var tl = mine.filter(function (l) { return l.subject === sb.id; });
      var sTopics = topics.filter(function (tp) { return tp.subject === sb.id; }).map(function (tp) { return topicSummary_(tl, tp, qs); });
      var upcoming = cat.tests.filter(function (t) { return t.active && t.subject === sb.id && t.date; }).map(function (t) {
        var dd = new Date(t.date + 'T00:00:00');
        var left = Math.ceil((dd.getTime() - now) / DAY);
        var tt = sTopics.filter(function (x) { return !t.topics.length || t.topics.indexOf(x.id) >= 0; });
        return { id: t.id, name: t.name, type: t.type, date: t.date, daysLeft: left, readiness: readiness_(tt) };
      }).filter(function (t) { return t.daysLeft >= 0; }).sort(function (a, b) { return a.daysLeft - b.daysLeft; });
      var conc = {};
      tl.slice(-200).forEach(function (l) {
        var q = qmap[l.qid];
        if (!q || !q.concept) return;
        var c = conc[q.concept] || (conc[q.concept] = { concept: q.concept, n: 0, wrong: 0 });
        c.n++;
        if (!l.correct) c.wrong++;
      });
      var concepts = Object.keys(conc).map(function (k) { return conc[k]; })
        .filter(function (c) { return c.wrong >= 2 && c.wrong / c.n >= 0.4; })
        .sort(function (a, b) { return b.wrong / b.n - a.wrong / a.n || b.wrong - a.wrong; }).slice(0, 6);
      var byQ = {};
      tl.forEach(function (l) {
        var b = byQ[l.qid] || (byQ[l.qid] = { wrong: 0, n: 0, lastCorrect: false, lastGiven: '' });
        b.n++;
        if (!l.correct) { b.wrong++; b.lastGiven = l.given; }
        b.lastCorrect = l.correct;
      });
      var repeated = Object.keys(byQ).filter(function (k) { return byQ[k].wrong >= 2 && !byQ[k].lastCorrect && qmap[k]; })
        .map(function (k) { var q = qmap[k]; return { q: q.q, code: q.code, answer: q.answer, expl: q.expl, wrong: byQ[k].wrong, given: byQ[k].lastGiven, topic: q.topic }; })
        .slice(0, 8);
      var recentWrong = tl.filter(function (l) { return !l.correct && qmap[l.qid]; }).slice(-6).reverse().map(function (l) {
        var q = qmap[l.qid];
        return { q: q.q, code: q.code, given: l.given, answer: q.answer, topic: q.topic, ts: l.ts };
      });
      var weak = sTopics.filter(function (x) { return x.status === 'weak' || x.status === 'new'; })
        .sort(function (a, b) { return (a.acc === null ? -1 : a.acc) - (b.acc === null ? -1 : b.acc); });
      return { id: sb.id, name: sb.name, icon: sb.icon, topics: sTopics, upcoming: upcoming, concepts: concepts, repeated: repeated,
        recentWrong: recentWrong, weak: weak.slice(0, 3), readiness: readiness_(sTopics), answers: tl.length };
    });
    var correct = mine.filter(function (l) { return l.correct; }).length;
    return {
      name: st.name, answers: mine.length, acc: mine.length ? correct / mine.length : null, minutes: Math.round(minutes),
      days: Object.keys(days).length, last: all.length ? all[all.length - 1].ts : null, activity: activity, subjects: mySubs, plan: plan
    };
  });
  return { kids: kids, generated: now };
}

// ---------- תוכנית יומית: חישוב משותף לאתר ולשרת ----------
// תג סשן של משימה: P~יום~משימה~מספר שאלות~אחוז נדרש~מספר משימות ביום~מזהה
var PLAN_TIME_MIN = 60;
function planAddDays_(key, n) { return new Date(new Date(key + 'T12:00:00Z').getTime() + n * 86400000).toISOString().slice(0, 10); }
function planStats_(rows, dayOf) {
  var days = {}, sessions = {}, order = [];
  function day(k) { return days[k] || (days[k] = { day: k, minutes: 0, answers: 0, correct: 0, total: 0, done: {}, items: {} }); }
  rows.forEach(function (r) {
    var d = day(dayOf(r.ts));
    d.minutes += Math.min(Number(r.sec) || 0, r.type === 'study' ? 900 : 300) / 60;
    if (r.type !== 'study') { d.answers++; if (r.correct) d.correct++; }
    var sid = String(r.session || ''), p = sid.split('~');
    if (p[0] !== 'P' || p.length < 7) return;
    var s = sessions[sid];
    if (!s) { s = sessions[sid] = { day: p[1], key: p[2], need: Number(p[3]) || 1, acc: Number(p[4]) || 0, total: Number(p[5]) || 0, n: 0, c: 0, ts: r.ts }; order.push(sid); }
    if (r.type === 'study') return;
    s.n++; if (r.correct) s.c++;
  });
  order.forEach(function (sid) {
    var s = sessions[sid], d = day(s.day);
    d.total = Math.max(d.total, s.total);
    var it = d.items[s.key] || (d.items[s.key] = { tries: 0, last: null, best: 0 });
    it.tries++;
    it.last = { n: s.n, c: s.c, need: s.need, acc: s.acc };
    if (s.n) it.best = Math.max(it.best, Math.round(100 * s.c / s.n));
    if (s.n >= s.need && s.c * 100 >= s.acc * s.n) d.done[s.key] = 1;
  });
  var keys = Object.keys(days).sort(), points = 0, trophies = 0, bestStreak = 0, run = 0, prev = null;
  keys.forEach(function (k) {
    var d = days[k];
    d.minutes = Math.round(d.minutes);
    if (d.total && d.minutes >= PLAN_TIME_MIN) d.done.time = 1;
    d.doneCount = Object.keys(d.done).length;
    d.trophy = d.total > 0 && d.doneCount >= d.total;
    points += d.correct * 10 + d.doneCount * 50 + (d.trophy ? 150 : 0);
    if (d.trophy) { trophies++; run = (prev && planAddDays_(prev, 1) === k) ? run + 1 : 1; prev = k; bestStreak = Math.max(bestStreak, run); }
  });
  return { days: days, points: points, trophies: trophies, bestStreak: bestStreak };
}
function planStreak_(st, todayKey) {
  var k = st.days[todayKey] && st.days[todayKey].trophy ? todayKey : planAddDays_(todayKey, -1), n = 0;
  while (st.days[k] && st.days[k].trophy) { n++; k = planAddDays_(k, -1); }
  return n;
}
