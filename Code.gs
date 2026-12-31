/**
 * תרגול בכירים: שרת הנתונים האנונימיים (שמות בדויים בלבד).
 * ההרשאה מוגבלת לגיליון הזה בלבד.
 * @OnlyCurrentDoc
 */
var TZ = 'Asia/Jerusalem', MAXU = 1500, PCOLS = 6, CH = 45000;
var WORDS = ['אדרנלין','אטרופין','אמיודרון','אדנוזין','פנטניל','קטמין','דורמיקום','ונטולין','אירובנט','סולומדרול','הפרין','פוסיד','מגנזיום','קלציום','דופמין','אקמול','אספירין','גלוקוז','סליין','זופרן','נרקן','חמצן','אסטמה','פרפור','טכיקרדיה','ברדיקרדיה','אסיסטולה','אנפילקסיס','ספסיס','סטרידור','היפוקסיה','מיגרנה','מוניטור','אט״ן','נט״ן','מד״א'];
var HEAD = {
  Users: ['id','כינוי','נוצר','פעיל לאחרונה','מוזג אל','גרסה','p1','p2','p3','p4','p5','p6'],
  UQ: ['שורת משתמש','שאלות','מכשירים','100 אחרונות'],
  Log: ['זמן','משתמש','מכשיר','מספר','אירועים'],
  Days: ['יום','משתמש','נושא','תשובות','נקודות','שאלות שונות','שניות','ראשון','נקודות ראשון'],
  Exams: ['זמן','יום','משתמש','מבחן','ציון','שאלות','שניות','נושא','פעם ראשונה'],
  QS: ['שבוע','שאלה','גרסה','תשובות','נקודות','ראשון','נקודות ראשון','טעויות','שניות'],
  Hours: ['יום','שעה','תשובות'],
  Reports: ['זמן','שאלה','גרסה','סיבה','פירוט','חתימה','טופל','כינוי']
};

// חשוב: לא למיין ולא למחוק שורות בלשונית Users. מספר השורה הוא המזהה של המשתמש בכל שאר הלשוניות.
function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.setSpreadsheetTimeZone(TZ);
  Object.keys(HEAD).forEach(function (n) {
    var sh = ss.getSheetByName(n);
    if (!sh) { sh = ss.insertSheet(n); sh.getRange(1, 1, 1, HEAD[n].length).setValues([HEAD[n]]).setFontWeight('bold'); sh.setFrozenRows(1); }
    var extra = sh.getMaxColumns() - HEAD[n].length; if (extra > 0) sh.deleteColumns(HEAD[n].length + 1, extra);
  });
  var s = ss.getSheetByName('הגדרות');
  if (!s) {
    s = ss.insertSheet('הגדרות', 0);
    s.setRightToLeft(true);
    s.getRange('A1:B1').setValues([['הסיסמה לדף הסטטיסטיקה (לפחות 6 תווים)', '']]);
    s.getRange('A2').setValue('כותבים את הסיסמה בתא הצהוב. לא משתמשים בסיסמה של שום אתר אחר.');
    s.getRange('B1').setNumberFormat('@').setBackground('#fff2a8');
    s.setColumnWidth(1, 330); s.setColumnWidth(2, 220);
  }
}

function sh_(n) { return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(n); }
function rows_(n) { var s = sh_(n), l = s.getLastRow(); return l < 2 ? [] : s.getRange(2, 1, l - 1, HEAD[n].length).getValues(); }
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function doGet() { return out_({ ok: 1 }); }
function doPost(e) {
  try {
    var q = JSON.parse(e.postData.contents), f = API_[q.a];
    if (!f || !Object.prototype.hasOwnProperty.call(API_, q.a)) return out_({ err: 'action' });
    return out_(f(q));
  } catch (x) { return out_({ err: String(x && x.code || x && x.message || x) }); }
}
function fail_(c) { var e = new Error(c); e.code = c; throw e; }
function lock_(ms, f) { var l = LockService.getScriptLock(); if (!l.tryLock(ms)) fail_('busy'); try { var r = f(); SpreadsheetApp.flush(); return r; } finally { l.releaseLock(); } }
function rnd_(n, abc) { var s = '', h = ''; while (s.length < n) { if (h.length < 2) h = Utilities.getUuid().replace(/-/g, '').slice(0, 12); var v = parseInt(h.slice(0, 2), 16); h = h.slice(2); if (v < 256 - 256 % abc.length) s += abc[v % abc.length]; } return s; }

/* ---------- users ---------- */
function user_(id) {
  id = String(id || ''); if (!/^u[a-z0-9]{24}$/.test(id)) fail_('nouser');
  var c = CacheService.getScriptCache(), r = +c.get('r' + id), s = sh_('Users'), hop = 0;
  while (hop++ < 30) {
    if (r && s.getRange(r, 1).getValue() !== id) r = 0;
    if (!r) {
      var l = s.getLastRow(); if (l < 2) fail_('nouser');
      var ids = s.getRange(2, 1, l - 1, 1).getValues(); r = 0;
      for (var i = 0; i < ids.length; i++) if (ids[i][0] === id) { r = i + 2; break; }
      if (!r) fail_('nouser'); c.put('r' + id, String(r), 21600);
    }
    var v = s.getRange(r, 1, 1, 6).getValues()[0];
    if (!v[4]) return { row: r, id: v[0], nick: v[1], pv: +v[5] || 0 };
    id = v[4]; r = +c.get('r' + id);
  }
  fail_('nouser');
}
function prog_(row) { return sh_('Users').getRange(row, 7, 1, PCOLS).getValues()[0].map(function (x) { return String(x).slice(1); }).join(''); }
function saveProg_(row, p, pv) {
  var a = []; for (var i = 0; i < PCOLS; i++) { var k = p.slice(i * CH, i * CH + CH); a.push(k ? '~' + k : ''); }
  sh_('Users').getRange(row, 6, 1, PCOLS + 1).setValues([[pv].concat(a)]);
}

/* ---------- סיסמה של 4 ספרות ----------
   k_<ספרות> = המזהה של המשתמש, c_<מזהה> = הספרות שלו. נשמר ב־Script Properties ולא בגיליון */
var PRES = { '0000': 1 }; // שמורות, אף אחד לא יכול לבחור אותן
function pcode_(x) { x = String(x == null ? '' : x); if (!/^\d{4}$/.test(x)) fail_('pin'); return x; }
function hasPin_(id) { return PropertiesService.getScriptProperties().getProperty('c_' + id) ? 1 : 0; }
function pinId_(code) { var id = PropertiesService.getScriptProperties().getProperty('k_' + code); if (!id) return null; try { return user_(id); } catch (e) { if (e && e.code === 'nouser') return null; throw e; } }
// לקרוא רק מתוך lock_
function setPin_(id, code) {
  var P = PropertiesService.getScriptProperties(), o = pinId_(code); if (PRES[code] || (o && o.id !== id)) fail_('taken');
  var was = P.getProperty('c_' + id); if (was && was !== code) P.deleteProperty('k_' + was);
  P.setProperty('k_' + code, id); P.setProperty('c_' + id, code);
}
// ניסיונות שגויים: עד 5 לכל מכשיר ועד 80 לכולם ב־10 דקות
function find_(q) {
  var c = CacheService.getScriptCache(), dk = 'pw' + (/^[a-z][a-z0-9]{0,11}$/.test(String(q.d)) ? q.d : 'x'), n = +c.get(dk) || 0, g = +c.get('pwg') || 0;
  if (n >= 5 || g >= 80) fail_('wait');
  var u = pinId_(pcode_(q.pin)); if (u) return u;
  c.put(dk, String(n + 1), 600); c.put('pwg', String(g + 1), 600); fail_('nopin');
}

var API_ = {
  pin: function (q) { var code = pcode_(q.pin), u = user_(q.id); return lock_(15000, function () { setPin_(u.id, code); return { ok: 1, pn: 1 }; }); },
  who: function (q) { return { nick: find_(q).nick }; },
  enter: function (q) { var u = find_(q); return { id: u.id, nick: u.nick }; },
  // d ו־pin: הרשמה עם סיסמה. ניסיון חוזר מאותו מכשיר אחרי ניתוק מקבל את אותו שם ולא "תפוס"
  reg: function (q) {
    var code = q && q.pin != null ? pcode_(q.pin) : null, dk = 'rd' + (q && /^[a-z][a-z0-9]{0,11}$/.test(String(q.d)) ? q.d : '');
    return lock_(15000, function () {
      if (code) { var o = pinId_(code); if (o && dk !== 'rd' && CacheService.getScriptCache().get(dk) === o.id) return { id: o.id, nick: o.nick, pn: 1 }; if (o || PRES[code]) fail_('taken'); }
      var rc = CacheService.getScriptCache(), rk = 'rg' + Math.floor(Date.now() / 36e5), rn = +rc.get(rk) || 0; if (rn >= 200) fail_('wait'); rc.put(rk, String(rn + 1), 3700);
      var s = sh_('Users'), n = s.getLastRow(); if (n > MAXU) fail_('full');
      var used = {}; if (n > 1) s.getRange(2, 2, n - 1, 1).getValues().forEach(function (r) { used[r[0]] = 1; });
      var nick, k = 0; do { nick = WORDS[Math.floor(Math.random() * WORDS.length)] + ' ' + (10 + Math.floor(Math.random() * (k++ > 60 ? 990 : 90))); } while (used[nick]);
      var id = 'u' + rnd_(24, 'abcdefghijkmnpqrstuvwxyz23456789'), t = Date.now();
      s.appendRow([id, nick, t, t, '', 0]);
      if (code) { SpreadsheetApp.flush(); setPin_(id, code); if (dk !== 'rd') rc.put(dk, id, 21600); }
      return { id: id, nick: nick, pn: code ? 1 : 0 };
    });
  },
  get: function (q) {
    var u = user_(q.id);
    return { id: u.id, nick: u.nick, pn: hasPin_(u.id), p: prog_(u.row), pv: u.pv, rank: rank_(u.row), tp: top3_(u.row) };
  },
  ev: function (q) {
    var u = user_(q.id), r = { id: u.id, nick: u.nick, pv: u.pv, pn: hasPin_(u.id) }, now = Date.now();
    if (Array.isArray(q.ev) && q.ev.length) {
      if (!/^[a-z][a-z0-9]{0,11}$/.test(String(q.d))) fail_('dev');
      var ev = q.ev.slice(0, 150).filter(function (e) { return Array.isArray(e) && e.length < 12 && e.every(function (x) { return x === null || typeof x === 'number' || (typeof x === 'string' && x.length < 60); }); }), j = JSON.stringify(ev); if (j.length > 40000) fail_('big');
      sh_('Log').appendRow([now, u.row, String(q.d), Math.floor(+q.s) || 0, j]);
      sh_('Users').getRange(u.row, 4).setValue(now); r.s = +q.s || 0;
    }
    if (typeof q.p === 'string' && q.p.length <= PCOLS * CH) {
      lock_(10000, function () {
        var cur = +sh_('Users').getRange(u.row, 6).getValue() || 0;
        if (cur !== (+q.pv || 0) || q.id !== u.id) { r.conf = 1; r.p = prog_(u.row); r.pv = cur; }
        else {
          // דף ישן שעוד פתוח לא מכיר את ההתקדמות במגה קוד: שומרים את מה שכבר נשמר
          if (q.p.indexOf('"megakod1"') < 0) { var op = prog_(u.row); if (op.indexOf('"megakod1"') >= 0) try { var np = JSON.parse(q.p); np.megakod1 = JSON.parse(op).megakod1; np = JSON.stringify(np); if (np.length <= PCOLS * CH) q.p = np; } catch (_) {} }
          saveProg_(u.row, q.p, cur + 1); r.pv = cur + 1; r.saved = 1; }
      });
    }
    try { var cc = CacheService.getScriptCache(), fx = Array.isArray(q.ev) && q.ev.some(function (e) { return e && e[0] === 'x'; }) && !cc.get('ax'); if (fx) cc.put('ax', '1', 3); agg_(fx); } catch (_) {}
    r.rank = rank_(u.row); r.tp = top3_(u.row); return r;
  },
  board: function (q) {
    var u = q.id ? user_(q.id) : null; try { agg_(false); } catch (_) {}
    var T = table_(), per = q.per === 'a' ? 'a' : 'w', sub = String(q.sub || '*'), o = { m: [], w: week_(day_(Date.now())) };
    for (var m = 0; m < 5; m++) {
      var L = list_(T, per, sub, m), me = null;
      if (u) for (var i = 0; i < L.length; i++) if (L[i][0] === u.row) { var up = i ? L[i - 1][1] : null, to = i; if (i) { while (to > 0 && L[to - 1][1] === up) to--; } me = { r: i + 1, v: L[i][1], up: up, to: to + 1 }; break; }
      var mine = u && T[per][u.row] && T[per][u.row][sub];
      o.m.push({ n: L.length, top: L.slice(0, 10).map(function (x) { return [T.n[x[0]], x[1], u && x[0] === u.row ? 1 : 0]; }), me: me, ex: mine ? mine[m === 3 ? 4 : 6] : 0 });
    }
    return o;
  },
  lb: function (q) {
    var u = q.id ? user_(q.id) : null; try { agg_(false); } catch (_) {}
    var T = table_(), row = u ? u.row : 0, o = { q: rk_(T, 'w', '*', 0, row), a: rk_(T, 'a', '*', 90, row), s: {} };
    if (row && T.l[row]) o.a.my.push(String(sh_('UQ').getRange(row, 4).getValue()).slice(1).split(',').map(Number)); // לחישוב כמה תשובות עד המקום הבא
    ['GE', 'AW', 'RE', 'CO', 'MA', 'MC', 'CU', 'AT'].forEach(function (k) { o.s[k] = rk_(T, 'a', k, 30, row); });
    o.s.GA = o.s.GB = o.s.GE; // דפים ישנים שעוד פתוחים
    o.rg = regions_(T);
    o.m = { q: rk_(T, 'w', 'MC', 'p', row), a: rk_(T, 'a', 'MC', 30, row), e: row && T.a[row] && T.a[row].ME ? [T.a[row].ME[7], Math.round(T.a[row].ME[8])] : [0, 0], h: row && T.a[row] && T.a[row].MH ? [T.a[row].MH[7], Math.round(T.a[row].MH[8])] : [0, 0] };
    return o;
  },
  cls: function () {
    var c = CacheService.getScriptCache(), h = c.get('cls3'); if (h) return JSON.parse(h);
    var w = week_(day_(Date.now())), pw = week_(day_(Date.now() - 7 * 864e5)), R = rows_('QS'), g = {};
    R.forEach(function (r) { if (r[0] === w || r[0] === pw) { var x = g[r[0]] = g[r[0]] || {}; x = x[r[1]] = x[r[1]] || [0, 0]; x[0] += r[5]; x[1] += r[6]; } });
    var pack = function (x) { return Object.keys(x || {}).map(function (k) { return [k, x[k][0], Math.round(x[k][1])]; }); };
    var F = {}, E = {}; // ממוצע לכל מבחן: הסבב הראשון של כל אחד, לפחות 3 פותרים
    rows_('Exams').forEach(function (r) { var k = r[3] + '|' + r[5] + '|' + r[2]; if (!F[k] || +r[0] < F[k][0]) F[k] = [+r[0], +r[4], r[3], +r[5]]; });
    Object.keys(F).forEach(function (k) { var f = F[k], e = f[2] + '|' + f[3], x = E[e] = E[e] || [f[2], f[3], 0, 0]; x[2]++; x[3] += f[1]; });
    var o = { w: pack(g[w]), p: pack(g[pw]), x: Object.keys(E).filter(function (e) { return E[e][2] >= 3; }).map(function (e) { var x = E[e]; return [x[0], x[1], Math.round(x[3] / x[2])]; }) }, j = JSON.stringify(o); if (j.length < 90000) c.put('cls3', j, 900); return o;
  },
  feed: function () {
    var c = CacheService.getScriptCache(), h = c.get('F1'); if (h) return JSON.parse(h);
    try { agg_(false); } catch (_) {}
    var o = { f: feed_(), w: week_(day_(Date.now())) }, j = JSON.stringify(o); if (j.length < 90000) c.put('F1', j, 240); return o;
  },
  cmp: function (q) { // השוואה לכיתה: הסבב הראשון של כל אחד, באותה גרסה של המבחן (אותו מספר שאלות)
    var u = user_(q.id), z = String(q.z || ''), n = +q.n || 0, g = Math.max(0, Math.min(100, +q.g || 0)), F = {}; try { agg_(false); } catch (_) {}
    rows_('Exams').forEach(function (r) { if (r[3] === z && +r[5] === n && (!F[r[2]] || r[0] < F[r[2]][0])) F[r[2]] = [+r[0], +r[4]]; });
    var me = F[u.row] ? F[u.row][1] : g; delete F[u.row];
    var l = last100_(u.row), k = Object.keys(F), o = { k: k.length, me: me, my: [l.length, l.length ? Math.round(l.reduce(function (a, x) { return a + x; }, 0) / l.length) : 0] }; if (k.length < 3) return o;
    o.avg = Math.round(k.reduce(function (a, x) { return a + F[x][1]; }, 0) / k.length); o.lt = k.filter(function (x) { return F[x][1] < me; }).length; return o;
  },
  // הסטטיסטיקה שלי: רק הנתונים של מי ששואל, וממוצע הכיתה בלי שמות. בלי מגה קוד
  mine: function (q) {
    var u = user_(q.id); try { agg_(false); } catch (_) {}
    var td = day_(Date.now()), P = { d: td, w: week_(td), m: Math.floor(td / 100) * 100 + 1, a: 0 }, D = {}, X = {}, G = {}, start = td;
    Object.keys(P).forEach(function (p) { G[p] = { u: {}, q: 0, f: 0, p: 0, x: 0 }; });
    rows_('Days').forEach(function (r) {
      if (!r[3] || isMc_(r[2])) return; var d = +r[0]; if (d < start) start = d;
      if (+r[1] === u.row) { var x = D[d] = D[d] || [d, 0, 0, 0, 0]; x[1] += r[3]; x[2] += r[7]; x[3] += r[8]; }
      Object.keys(P).forEach(function (p) { if (d < P[p]) return; var g = G[p]; g.u[r[1]] = 1; g.q += r[3]; g.f += r[7]; g.p += r[8]; });
    });
    rows_('Exams').forEach(function (r) {
      if (/^mc_/.test(r[3])) return; var d = +r[1];
      if (+r[2] === u.row) X[d] = (X[d] || 0) + 1;
      Object.keys(P).forEach(function (p) { if (d >= P[p]) G[p].x++; });
    });
    Object.keys(X).forEach(function (d) { (D[d] = D[d] || [+d, 0, 0, 0, 0])[4] = X[d]; });
    var c = {}; Object.keys(P).forEach(function (p) { var g = G[p], n = Object.keys(g.u).length; c[p] = n < 5 ? null : [Math.round(g.q / n), g.f ? Math.round(g.p / g.f) : null, Math.round(g.f / n), Math.round(g.x / n * 10) / 10]; });
    return { today: td, start: start, d: Object.keys(D).sort().map(function (k) { return D[k]; }), c: c };
  },
  pair: function (q) { var u = user_(q.id), code = rnd_(8, 'ABCDEFGHJKMNPQRSTUVWXYZ23456789'); CacheService.getScriptCache().put('pc' + code, u.id, 900); return { code: code }; },
  use: function (q) {
    var c = CacheService.getScriptCache(), k = String(q.code || '').toUpperCase().replace(/[^A-Z0-9]/g, '');
    var f = +c.get('pf') || 0; if (f > 60) fail_('wait');
    var id = k.length === 8 && c.get('pc' + k); if (!id) { c.put('pf', String(f + 1), 600); fail_('code'); }
    var u = user_(id); return { id: u.id, nick: u.nick };
  },
  merge: function (q) {
    agg_(true);
    return lock_(25000, function () {
      var a = user_(q.from), b = user_(q.id), P = PropertiesService.getScriptProperties(); if (a.row === b.row) return { id: b.id, nick: b.nick };
      P.setProperty('dirty', '1');
      var L = sh_('Log'), n = L.getLastRow();
      if (n > 1) { var R = L.getRange(2, 2, n - 1, 1), v = R.getValues(); v.forEach(function (x) { if (x[0] === a.row) x[0] = b.row; }); R.setValues(v); }
      rebuild_(a.row, b.row); sh_('Users').getRange(a.row, 5).setValue(b.id); SpreadsheetApp.flush(); P.deleteProperty('dirty'); CacheService.getScriptCache().remove('T6');
      // הסיסמה: של השם שנשאר. אם לו אין, עוברת אליו הסיסמה של השם שהתמזג
      var ca = P.getProperty('c_' + a.id); if (ca) { P.deleteProperty('c_' + a.id); if (hasPin_(b.id)) P.deleteProperty('k_' + ca); else { P.setProperty('k_' + ca, b.id); P.setProperty('c_' + b.id, ca); } }
      return { id: b.id, nick: b.nick, pn: hasPin_(b.id) };
    });
  },
  login: function (q) {
    var c = CacheService.getScriptCache(), f = +c.get('lf') || 0; if (f >= 12) fail_('wait');
    var pw = pass_(); if (pw.length < 6) fail_('nopass');
    if (String(q.pw || '').trim() !== pw) { c.put('lf', String(f + 1), 900); fail_('pw'); }
    var t = rnd_(40, 'abcdefghijkmnpqrstuvwxyz23456789'), P = PropertiesService.getScriptProperties(), all = P.getProperties();
    Object.keys(all).forEach(function (k) { if (k.indexOf('t_') === 0 && +all[k].split('|')[0] < Date.now()) P.deleteProperty(k); });
    P.setProperty('t_' + t, (Date.now() + 90 * 864e5) + '|' + hash_(pw)); return { tok: t };
  },
  stat: function (q) {
    auth_(q); agg_(true);
    var us = sh_('Users'), ul = us.getLastRow(), U = ul > 1 ? us.getRange(2, 1, ul - 1, 5).getValues() : [], n = {}; U.forEach(function (r, i) { if (!r[4]) n[i + 2] = [r[1], day_(+r[2]), +r[3]]; });
    return { now: Date.now(), today: day_(Date.now()), users: n, days: rows_('Days'), exams: rows_('Exams').map(function (r) { return r.slice(1); }), qs: rows_('QS'), hours: rows_('Hours'), reps: reps_() };
  },
  // דיווח על שאלה. הכינוי נשמר רק כשהדף הודיע על כך למדווח (nk). בלי nk הדיווח נשאר בלי כינוי. החתימה מונעת דיווח כפול
  rep: function (q) {
    var u = user_(q.id), id = String(q.q || ''), v = String(q.v || 'v').slice(0, 12), r = Math.floor(+q.r), t = String(q.t || '').replace(/[\u0000-\u001f]+/g, ' ').trim().slice(0, 200);
    if (!/^[A-Za-z][A-Za-z0-9_\-]{0,23}$/.test(id) || !/^[A-Za-z0-9]{1,12}$/.test(v) || !(r >= 0 && r <= 3)) fail_('bad');
    var c = CacheService.getScriptCache(), ck = 'rp' + u.row, n = +c.get(ck) || 0; if (n >= 40) fail_('wait'); c.put(ck, String(n + 1), 21600);
    var sig = hash_(u.id + '|' + id + '|' + v).slice(0, 20);
    return lock_(15000, function () {
      var s = repSheet_(), R = rows_('Reports'); if (R.length >= 5000) fail_('full');
      if (R.some(function (x) { return String(x[5]) === '~' + sig; })) fail_('dup');
      s.appendRow([Date.now(), '~' + id, '~' + v, r, '~' + t, '~' + sig, 0, q.nk === 1 ? '~' + u.nick : '']); return { ok: 1 };
    });
  },
  reps: function (q) { auth_(q); var k = {}; reps_().forEach(function (r) { if (!r[5]) k[r[1]] = 1; }); return { n: Object.keys(k).length }; },
  repd: function (q) {
    auth_(q); var v = q.v ? 1 : 0;
    return lock_(15000, function () { var s = repSheet_(), n = 0; rows_('Reports').forEach(function (r, i) { if (String(r[1]) === '~' + q.q && +r[6] !== v) { s.getRange(i + 2, 7).setValue(v); n++; } }); return { n: n }; });
  }
};
function auth_(q) {
  var v = /^[a-z0-9]{40}$/.test(String(q.tok)) && PropertiesService.getScriptProperties().getProperty('t_' + q.tok);
  if (!v || +v.split('|')[0] < Date.now() || v.split('|')[1] !== hash_(pass_())) fail_('auth');
}
function repSheet_() { var s = sh_('Reports'); if (!s) { s = SpreadsheetApp.getActiveSpreadsheet().insertSheet('Reports'); s.getRange(1, 1, 1, HEAD.Reports.length).setValues([HEAD.Reports]).setFontWeight('bold'); s.setFrozenRows(1); }
  var w = HEAD.Reports.length, m = s.getMaxColumns(); if (m < w) s.insertColumnsAfter(m, w - m);
  if (s.getRange(1, w).getValue() !== HEAD.Reports[w - 1]) s.getRange(1, w).setValue(HEAD.Reports[w - 1]); return s; }
// [זמן, שאלה, גרסה, סיבה, פירוט, טופל, כינוי]
function reps_() { return sh_('Reports') && repSheet_() ? rows_('Reports').map(function (r) { return [+r[0], String(r[1]).slice(1), String(r[2]).slice(1), +r[3], String(r[4]).slice(1), +r[6] || 0, String(r[7] || '').slice(1)]; }) : []; }
function pass_() { return String(sh_('הגדרות').getRange('B1').getValue()).trim(); }
function hash_(s) { return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8)); }

/* ---------- time ---------- */
var dc_ = {};
function dh_(t) { var h = Math.floor(t / 18e5); return dc_[h] || (dc_[h] = Utilities.formatDate(new Date(t), TZ, 'yyyyMMdd|H').split('|').map(Number)); }
function day_(t) { return dh_(t)[0]; }
function week_(d) { var x = new Date(Date.UTC(Math.floor(d / 1e4), Math.floor(d / 100) % 100 - 1, d % 100)); x.setUTCDate(x.getUTCDate() - x.getUTCDay()); return x.getUTCFullYear() * 1e4 + (x.getUTCMonth() + 1) * 100 + x.getUTCDate(); }

/* ---------- aggregation: only new Log rows, at most once every 20 seconds ---------- */
function agg_(force) {
  var P = PropertiesService.getScriptProperties(), c = CacheService.getScriptCache();
  if (!force && c.get('ag')) return;
  var l = LockService.getScriptLock(); if (!l.tryLock(force ? 20000 : 50)) return;
  try {
    c.put('ag', '1', 20); var t0 = Date.now();
    if (!P.getProperty('l100')) fill100_(P);
    // 'dirty' = עדכון קודם נקטע באמצע: בונים הכול מחדש מהיומן
    if (P.getProperty('dirty')) { ['Days', 'Exams', 'QS', 'Hours', 'UQ'].forEach(function (k) { var s = sh_(k), m = s.getMaxRows(); if (m > 1) s.getRange(2, 1, m - 1, HEAD[k].length).clearContent(); }); SpreadsheetApp.flush(); P.setProperty('ptr', '1'); P.deleteProperty('dirty'); }
    for (var k = 0; k < 8; k++) {
      var L = sh_('Log'), ptr = +P.getProperty('ptr') || 1, last = L.getLastRow(); if (last <= ptr) break;
      var n = Math.min(2500, last - ptr), R = L.getRange(ptr + 1, 1, n, 5).getValues();
      P.setProperty('dirty', '1'); play_(R, true); SpreadsheetApp.flush(); P.setProperties({ ptr: String(ptr + n) }); P.deleteProperty('dirty'); c.remove('T6'); if (Date.now() - t0 > 15000) break;
    }
  } finally { l.releaseLock(); }
}
// הממוצע הכללי הוא לפי 100 השאלות החדשות האחרונות של כל אחד. פעם אחת: מוסיף עמודה ל־UQ וממלא אותה מהיומן
function fill100_(P) {
  var S = sh_('UQ'), mc = S.getMaxColumns(); if (mc < 4) S.insertColumnsAfter(mc, 4 - mc); S.getRange(1, 4).setValue(HEAD.UQ[3]);
  var g = {}; rows_('Log').slice(0, (+P.getProperty('ptr') || 1) - 1).forEach(function (r) {
    var u = +r[1]; if (!u) return; var U = g[u] = g[u] || { d: {}, q: {}, l: [] }, dev = r[2] || '-'; if (+r[3] && +r[3] <= (U.d[dev] || 0)) return; if (+r[3]) U.d[dev] = +r[3];
    var ev; try { ev = JSON.parse(r[4]); } catch (_) { return; } if (!Array.isArray(ev)) return;
    ev.forEach(function (e) { if (!Array.isArray(e) || e[0] !== 'q') return; var id = String(e[2] || ''); if (!/^[A-Za-z][A-Za-z0-9_\-]{0,23}$/.test(id) || U.q[id]) return; U.q[id] = 1; if (!/^M[CEH]$/.test(String(e[7]))) U.l.push(num_(e[4], 0, 100)); });
  });
  Object.keys(g).forEach(function (u) { u = +u; if (u > S.getMaxRows()) S.insertRowsAfter(S.getMaxRows(), u - S.getMaxRows() + 100); S.getRange(u, 4).setValue('~' + g[u].l.slice(-100).join(',')); });
  SpreadsheetApp.flush(); P.setProperty('l100', '1'); CacheService.getScriptCache().remove('T6');
}
function Tab_(name, keyN) { this.name = name; this.k = keyN; this.v = rows_(name); this.n0 = this.v.length; this.lo = 1e9; this.hi = -1; this.ix = {}; for (var i = 0; i < this.v.length; i++) this.ix[this.v[i].slice(0, keyN).join('|')] = i; }
Tab_.prototype.row = function (key, zero) { var s = key.join('|'), i = this.ix[s]; if (i === undefined) { i = this.v.length; this.v.push(key.concat(zero)); this.ix[s] = i; } else if (i < this.n0) { this.lo = Math.min(this.lo, i); this.hi = Math.max(this.hi, i); } return this.v[i]; };
Tab_.prototype.save = function () { var s = sh_(this.name), w = HEAD[this.name].length; if (this.hi >= 0) s.getRange(this.lo + 2, 1, this.hi - this.lo + 1, w).setValues(this.v.slice(this.lo, this.hi + 1)); if (this.v.length > this.n0) put_(s, this.n0 + 2, this.v.slice(this.n0), w); };
function put_(s, at, v, w) { if (!v.length) return; var need = at + v.length - 1 - s.getMaxRows(); if (need > 0) s.insertRowsAfter(s.getMaxRows(), need + 200); s.getRange(at, 1, v.length, w).setValues(v); }
function num_(x, a, b) { x = +x; return x >= a ? Math.min(x, b) : a; }

function play_(R, full, tabs) {
  var D = tabs ? tabs.D : new Tab_('Days', 3), Q = full ? new Tab_('QS', 3) : null, H = full ? new Tab_('Hours', 2) : null, X = [], us = {}, S = sh_('UQ'), seenX = {};
  if (!tabs) rows_('Exams').forEach(function (r) { seenX[r[2] + '|' + r[3]] = 1; });
  R.forEach(function (r) {
    var u = +r[1]; if (!u) return;
    if (!us[u]) { var v = tabs ? ['', '', '', ''] : (u <= S.getMaxRows() ? S.getRange(u, 1, 1, 4).getValues()[0] : ['', '', '', '']), q = {}; String(v[1]).slice(1).split(',').forEach(function (z) { var p = z.split(':'); if (p[1]) q[p[0]] = +p[1]; }); us[u] = { q: q, d: v[2] ? JSON.parse(v[2]) : {}, l: String(v[3]).length > 1 ? String(v[3]).slice(1).split(',').map(Number) : [] }; }
    var U = us[u], dev = r[2] || '-'; if (+r[3] && +r[3] <= (U.d[dev] || 0)) return; if (+r[3]) U.d[dev] = +r[3];
    var ev; try { ev = JSON.parse(r[4]); } catch (_) { return; }
    if (Array.isArray(ev)) ev.forEach(function (e) { try {
      if (!Array.isArray(e)) return;
      var t = +e[1]; if (!(t > r[0] - 60 * 864e5)) t = +r[0]; if (t > +r[0] + 3e5) t = +r[0];
      var dh = dh_(t), d = dh[0], w = week_(d), clean = function (x) { x = String(x || ''); return /^[A-Za-z][A-Za-z0-9_\-]{0,23}$/.test(x) ? x : ''; };
      if (e[0] === 'q') {
        var id = clean(e[2]), sub = clean(e[7]) || 'XX'; if (!id) return;
        var pts = num_(e[4], 0, 100), sec = num_(e[6], 0, 600), first = !U.q[id], neu = !(U.q[id] >= w);
        if (neu) U.q[id] = w;
        var a = D.row([d, u, sub], [0, 0, 0, 0, 0, 0]); // מגה קוד (ME קל, MH קשה): wt = כמה החלטות יש בשלב. נקודות השבוע: כל שלב פעם אחת בשבוע
        var mc = /^M[CEH]$/.test(sub), wt = mc ? num_(e[8], 1, 15) : 1;
        a[3]++; a[4] += mc ? (neu ? pts * wt : 0) : pts; if (neu) a[5]++; a[6] += sec; if (first) { a[7] += wt; a[8] += pts * wt; if (!mc) { U.l.push(pts); if (U.l.length > 100) U.l.shift(); } }
        if (full) {
          H.row([d, dh[1]], [0])[2]++;
          var b = Q.row([w, id, clean(e[3]) || 'v'], [0, 0, 0, 0, '{}', 0]); b[3]++; b[4] += pts; if (first) { b[5]++; b[6] += pts; } b[8] += sec;
          if (first && pts < 100 && e[5] != null && e[5] !== '') { var g = JSON.parse(b[7] || '{}'); String(e[5]).split(',').slice(0, 8).forEach(function (k) { if (/^[wm]?\d$/.test(k)) g[k] = (g[k] || 0) + 1; }); b[7] = JSON.stringify(g); }
        }
      } else if (e[0] === 't') { var s2 = clean(e[2]) || 'XX'; D.row([d, u, s2], [0, 0, 0, 0, 0, 0])[6] += num_(e[3], 0, 3600); }
      else if (e[0] === 'x') {
        var z = clean(e[2]), nq = num_(e[4], 0, 400), xs = num_(e[5], 0, 36000); if (!z || nq < 8 || xs < 2 * nq) return;
        var fk = u + '|' + z; X.push([t, d, u, z, num_(e[3], 0, 100), nq, xs, clean(e[6]) || 'XX', seenX[fk] ? 0 : 1]); seenX[fk] = 1;
      }
    } catch (_) {} });
  });
  if (tabs) { tabs.X = X; } else { D.save(); if (full) { Q.save(); H.save(); } var xs_ = sh_('Exams'); put_(xs_, xs_.getLastRow() + 1, X, 9); }
  Object.keys(us).forEach(function (u) { u = +u; var ds = Object.keys(us[u].d); while (ds.length > 25) delete us[u].d[ds.shift()]; if (u > S.getMaxRows()) S.insertRowsAfter(S.getMaxRows(), u - S.getMaxRows() + 100); var q = us[u].q, s = '~' + Object.keys(q).map(function (k) { return k + ':' + q[k]; }).join(','); S.getRange(u, 1, 1, 4).setValues([[u, s.length < 49900 ? s : s.slice(0, 49900).replace(/,[^,]*$/, ''), JSON.stringify(us[u].d), '~' + us[u].l.join(',')]]); });
}
function rebuild_(a, b) {
  var L = rows_('Log').slice(0, (+PropertiesService.getScriptProperties().getProperty('ptr') || 1) - 1).filter(function (r) { return +r[1] === b; });
  sh_('UQ').getRange(a, 1, 1, 4).clearContent(); sh_('UQ').getRange(b, 1, 1, 4).clearContent();
  var D = { v: rows_('Days').filter(function (r) { return +r[1] !== a && +r[1] !== b; }) }, X = rows_('Exams').filter(function (r) { return +r[2] !== a && +r[2] !== b; });
  var T = Object.create(Tab_.prototype); T.name = 'Days'; T.k = 3; T.v = D.v; T.n0 = 0; T.lo = 1e9; T.hi = -1; T.ix = {};
  var tabs = { D: T }; play_(L, false, tabs); X = X.concat(tabs.X).sort(function (p, q) { return p[0] - q[0]; });
  [['Days', T.v, 9], ['Exams', X, 9]].forEach(function (z) { var s = sh_(z[0]), l = s.getLastRow(); if (l > 1) s.getRange(2, 1, l - 1, z[2]).clearContent(); put_(s, 2, z[1], z[2]); });
}

/* ---------- leaderboard: per period, user and subject [sec, questions, exams, firstSum, firstN, allSum, allN] ---------- */
function table_() {
  var c = CacheService.getScriptCache(), h = c.get('T6'); if (h) { h = JSON.parse(h); if (h.wk === week_(day_(Date.now()))) return h; }
  var wk = week_(day_(Date.now())), T = { wk: wk, w: {}, a: {}, n: {}, rg: {}, l: {} }, al = {};
  var us = sh_('Users'), ul = us.getLastRow(); if (ul > 1) us.getRange(2, 1, ul - 1, 5).getValues().forEach(function (r, i) { if (!r[4]) T.n[i + 2] = r[1]; });
  // מגה קוד הוא תחרות נפרדת, ולא נכנס ל־'*' (שאלות השבוע והממוצע הכללי)
  // GA ו־GB הם רישומים ישנים של אותו נושא: מצבי חירום כלליים
  var add = function (d, u, s, f) { if (!T.n[u]) return; if (s === 'GA' || s === 'GB') s = 'GE'; var mc = /^M[CEH]$/.test(s); ['a'].concat(d >= wk ? ['w'] : []).forEach(function (p) { (mc ? (s === 'MC' ? ['MC'] : ['MC', s]) : ['*', s]).forEach(function (k) { var x = T[p][u] = T[p][u] || {}; f(x[k] = x[k] || [0, 0, 0, 0, 0, 0, 0, 0, 0, 0]); }); }); };
  // RG_xx = המרחב שהמשתמש בחר (הבחירה האחרונה קובעת), לא נושא
  rows_('Days').forEach(function (r) { if (String(r[2]).indexOf('RG_') === 0) { if (T.n[+r[1]]) T.rg[+r[1]] = String(r[2]).slice(3); return; } add(+r[0], +r[1], r[2], function (x) { x[0] += r[6]; x[1] += r[3]; x[7] += r[7]; x[8] += r[8]; x[9] += r[4]; }); });
  rows_('Exams').forEach(function (r) { var k = r[1] + '|' + r[2] + '|' + r[3], once = !al[k]; al[k] = 1; add(+r[1], +r[2], r[7], function (x) { if (once) x[2]++; if (r[8]) { x[3] += r[4]; x[4]++; } x[5] += r[4]; x[6]++; }); });
  var uq = sh_('UQ'), ql = uq.getMaxColumns() < 4 ? 0 : uq.getLastRow(); if (ql > 1) uq.getRange(2, 4, ql - 1, 1).getValues().forEach(function (r, i) { var s = String(r[0]); if (s.length < 2 || !T.n[i + 2]) return; var l = s.slice(1).split(','), t = 0; l.forEach(function (x) { t += +x; }); T.l[i + 2] = [l.length, t]; });
  var j = JSON.stringify(T); if (j.length < 95000) c.put('T6', j, 300); return T;
}
function isMc_(s) { return /^M[CEH]$/.test(s); }
function last100_(row) { var s = sh_('UQ'); if (row > s.getMaxRows()) return []; var v = String(s.getRange(row, 4).getValue()); return v.length < 2 ? [] : v.slice(1).split(',').map(Number); }
function list_(T, per, sub, m) {
  var L = []; Object.keys(T[per]).forEach(function (u) {
    var x = T[per][u][sub]; if (!x) return; var v = m < 3 ? x[m] : m === 3 ? (x[4] >= 3 ? Math.round(x[3] / x[4] * 10) / 10 : 0) : (x[6] >= 3 ? Math.round(x[5] / x[6] * 10) / 10 : 0);
    if (v > 0) L.push([+u, v, x[1]]);
  });
  return L.sort(function (a, b) { return b[1] - a[1] || b[2] - a[2] || a[0] - b[0]; });
}
// דירוג: min=0 שאלות השבוע, אחרת אחוז נכון בתשובה הראשונה (רק מי שענה על min שאלות). ערך שווה = אותו מקום
function rk_(T, per, sub, min, row) {
  var L = [], P = T[per]; Object.keys(P).forEach(function (u) { var x = P[u][sub]; if (!x) return; var v = min === 'p' ? Math.round((x[9] || 0) / 100) : min ? (x[7] >= min ? (sub === '*' && T.l[u] ? Math.round(T.l[u][1] / T.l[u][0]) : Math.round(x[8] / x[7])) : -1) : x[1]; if (v > 0 || (min && min !== 'p' && v === 0)) L.push([+u, v, x[7]]); });
  L.sort(function (a, b) { return b[1] - a[1] || b[2] - a[2] || a[0] - b[0]; });
  var pl = 0, me = null, upv = null, upr = 0;
  L.forEach(function (x, i) { if (!i || L[i - 1][1] !== x[1]) { if (i) { upv = L[i - 1][1]; upr = pl; } pl = i + 1; } x[3] = pl; if (x[0] === row) me = { r: pl, v: x[1], upv: upv, upr: upr }; });
  var z = row && P[row] && P[row][sub];
  return { n: L.length, top: L.slice(0, 10).map(function (x) { return [T.n[x[0]], x[1], x[0] === row ? 1 : 0, x[3]]; }), me: me, my: z ? [z[7], z[8]] : [0, 0] };
}
// לתחרות המרחבים, רק מרחב עם 3 לומדים לפחות: [לומדים, פעילים השבוע, שאלות השבוע, שאלות בסך הכול, ראשונות, נקודות ראשונות]
function regions_(T) {
  var g = T.rg || {}, o = {}; Object.keys(g).forEach(function (u) { var x = o[g[u]] = o[g[u]] || [0, 0, 0, 0, 0, 0], w = T.w[u] && T.w[u]['*'], a = T.a[u] && T.a[u]['*']; x[0]++; if (w && w[1]) { x[1]++; x[2] += w[1]; } if (a) { x[3] += a[1]; x[4] += a[7]; x[5] += a[8]; } });
  Object.keys(o).forEach(function (k) { if (o[k][0] < 3) delete o[k]; else o[k][5] = Math.round(o[k][5]); }); return o;
}
function top3_(row) { try { var k = rk_(table_(), 'w', '*', 0, row); return { t: k.top.slice(0, 3), v: k.me ? k.me.v : 0, w: week_(day_(Date.now())) }; } catch (_) { return null; } }
function rank_(row) { try { var k = rk_(table_(), 'w', '*', 0, row); return [k.me ? k.me.r : 0, k.n]; } catch (_) { return [0, 0]; } }

/* ---------- פרגונים: רק דברים טובים, בשמות הבדויים. כל פריט: [סוג, כינוי, ערך, פרט נוסף, יום] ---------- */
function feed_() {
  var T = table_(), now = Date.now(), td = day_(now), yd = day_(now - 864e5), wk = T.wk, pw = week_(day_(now - 7 * 864e5)), F = [], U = {}, ord = {};
  var put = function (k, u, v, x, d) { if (u && !T.n[u]) return; F.push([k, u ? T.n[u] : '', v, x || '', d || td]); };
  var big = function (v, A) { var r = 0; A.forEach(function (a) { if (v >= a) r = a; }); return r; };
  // יומן אחרון: רצפים, שעות ומי מתרגל עכשיו
  var L = sh_('Log'), l = L.getLastRow(), n = Math.min(1200, l - 1), ev = [];
  if (n > 0) L.getRange(l - n + 1, 1, n, 5).getValues().forEach(function (r) {
    if (r[0] < now - 1728e5) return;
    try { JSON.parse(r[4]).forEach(function (e) { if (!Array.isArray(e)) return; var t = +e[1]; if (!(t > now - 1728e5) || t > now + 3e5) return; if (e[0] === 'q') ev.push([t, +r[1], String(e[2]), +e[4], String(e[7])]); }); } catch (_) {}
  });
  ev.sort(function (a, b) { return a[0] - b[0]; });
  var act = {}, tq = 0;
  ev.forEach(function (e) {
    var x = U[e[1]] = U[e[1]] || { c: {}, k: 0, best: 0, bd: 0, d: 0, s: {}, night: 0, dawn: 0 }, h = dh_(e[0]);
    if (e[3] >= 100) { if (!x.c[e[2]]) { x.c[e[2]] = 1; x.k++; } if (x.k > x.best) { x.best = x.k; x.bd = h[0]; } } else { x.c = {}; x.k = 0; }
    if (h[0] === td) { x.d++; tq++; if (e[4] && e[4] !== 'XX') x.s[e[4] === 'GA' || e[4] === 'GB' ? 'GE' : e[4]] = 1; if (h[1] >= 5 && h[1] < 8) x.dawn++; }
    if ((h[0] === yd && h[1] >= 23) || (h[0] === td && h[1] < 4) || (h[0] === td && h[1] >= 23)) x.night++;
    if (e[0] > now - 6e5) act[e[1]] = 1;
  });
  Object.keys(U).forEach(function (u) {
    var x = U[u], b = big(x.best, [10, 15, 20, 25, 30, 40, 50, 75, 100, 150, 200]); if (b) put('run', +u, b, '', x.bd);
    b = big(x.d, [30, 50, 75, 100, 150, 200, 300, 400, 500]); if (b) put('day', +u, b);
    var ns = Object.keys(x.s).length; if (ns >= 3) put('mix', +u, ns);
    if (x.night >= 10) put('owl', +u, x.night >= 20 ? 20 : 10); if (x.dawn >= 10) put('sun', +u, 10);
  });
  var an = Object.keys(act).filter(function (u) { return T.n[u]; }).length; if (an >= 2) put('now', 0, an);
  // ימים: ימים ברצף, מצטיין השבוע שעבר, זמן, אבני דרך
  var D = {}, PW = {}, cw = 0, cd = {}, cp = 0;
  rows_('Days').forEach(function (r) { var d = +r[0], u = +r[1]; if (!T.n[u]) return; var x = D[u] = D[u] || {}; x[d] = (x[d] || 0) + r[3]; cd[d] = (cd[d] || 0) + r[3]; if (d >= wk) cw += r[3]; else if (d >= pw) { PW[u] = (PW[u] || 0) + r[3]; cp += r[3]; } });
  Object.keys(D).forEach(function (u) { var x = D[u], t = now, k = 0; if (!(x[td] >= 5)) t -= 864e5; while (x[day_(t)] >= 5 && k < 90) { k++; t -= 864e5; } var b = big(k, [3, 4, 5, 6, 7, 10, 14, 21, 30, 45, 60, 90]); if (b) put('fire', +u, b); });
  var top = function (O) { var b = 0, v = 0; Object.keys(O).forEach(function (u) { if (O[u] > v) { v = O[u]; b = +u; } }); return [b, v]; }, z = top(PW);
  if (z[1] >= 30) put('champ', z[0], z[1], '', wk);
  var q = rk_(T, 'w', '*', 0, 0), nm = function (x) { return x && x[0]; };
  var nk = function (k, nick, v, x) { if (nick) F.push([k, nick, v, x || '', td]); };
  if (q.top[0] && q.top[0][1] >= 20) nk('first', nm(q.top[0]), q.top[0][1]);
  if (q.top[1] && q.top[0][1] >= 20 && q.top[0][1] - q.top[1][1] <= 15 && q.top[0][1] > q.top[1][1]) nk('close', nm(q.top[1]), q.top[0][1] - q.top[1][1], nm(q.top[0]));
  var a = rk_(T, 'a', '*', 90, 0); if (a.top[0]) nk('avg', nm(a.top[0]), a.top[0][1]); if (a.top[1] && a.top[1][1] >= 85) nk('avg2', nm(a.top[1]), a.top[1][1]);
  ['GE', 'AW', 'RE', 'CO', 'MA', 'MC', 'CU', 'AT'].forEach(function (s) { var k = rk_(T, 'a', s, 30, 0); if (k.top[0] && k.top[0][1] >= 75) nk('sub', nm(k.top[0]), k.top[0][1], s); });
  var M = {}; Object.keys(T.w).forEach(function (u) { var x = T.w[u]['*']; if (x) M[u] = x[0]; }); z = top(M); if (z[1] >= 1800) put('time', z[0], Math.floor(z[1] / 60));
  Object.keys(T.a).forEach(function (u) { var x = T.a[u]['*'], w = T.w[u] && T.w[u]['*']; if (!x || !w) return; var b = big(x[7], [50, 100, 200, 300, 500, 750, 1000, 1500, 2000]); if (b && x[7] - w[7] < b) put('mile', +u, b, '', wk); });
  // מבחנים ביומיים האחרונים
  var best = {}, seen = {}, xw = {}; rows_('Exams').forEach(function (r) {
    var u = +r[2], id = r[3], k = u + '|' + id, g = r[4], hot = r[0] > now - 1728e5, was = best[k];
    if (T.n[u]) {
      if (hot && r[5] >= 10) { if (g === 100) put('hund', u, 100, id, r[1]); else if (g >= 90 && r[5] >= 20) put('ace', u, g, id, r[1]); if (was !== undefined && g >= 75 && g - was >= 15 && g < 100) put('up', u, g - was, id, r[1]); if (!seen[id] && r[5] >= 20 && g >= 75) put('pio', u, g, id, r[1]); }
      if (+r[1] >= wk && g >= 75) { xw[u] = xw[u] || {}; xw[u][id] = 1; }
      best[k] = Math.max(was === undefined ? 0 : was, g);
    }
    seen[id] = 1;
  });
  Object.keys(xw).forEach(function (u) { var b = big(Object.keys(xw[u]).length, [3, 5, 7, 10, 15, 20, 30]); if (b) put('pass', +u, b, '', wk); });
  // כל הכיתה
  var b1 = big(cd[td] || tq, [100, 200, 300, 500, 750, 1000, 1500, 2000, 3000, 5000]); if (b1) put('cday', 0, b1);
  b1 = big(cw, [500, 1000, 2000, 3000, 5000, 7500, 10000, 15000, 20000, 30000]); if (b1) put('cweek', 0, b1, '', wk);
  if (cp >= 200 && cw > cp) put('crec', 0, cw - cp, '', wk);
  return F.slice(0, 400);
}

/* בדיקה ידנית (Ausführen, רק קריאה): לכל משתמש, האם כל מה שהמכשיר שלו יודע הגיע לשרת והוכנס לסיכומים.
   miss = שאלות שנפתרו לפי ההתקדמות ולא הגיעו ליומן, gap = שליחות שחסרות באמצע הרצף, agg = הפרש בין היומן לסיכומים */
function audit() {
  agg_(true); var U = rows_('Users'), g = {}, days = {}, ex = {}, dv = {};
  rows_('Log').forEach(function (r) { var u = +r[1], x = g[u] = g[u] || { q: {}, n: 0, x: 0, d: {}, mc: 0, dup: 0 }, s = +r[3], w = dv[r[2]] = dv[r[2]] || { s: {}, u: {} }; w.s[s] = 1; w.u[u] = 1; var d = x.d[r[2]] = x.d[r[2]] || {}; if (s && d[s]) { x.dup++; return; } d[s] = 1;
    JSON.parse(r[4]).forEach(function (e) { if (e[0] === 'q') { x.n++; x.q[e[2]] = 1; if (/^mc_/.test(e[2])) x.mc++; } if (e[0] === 'x') x.x++; }); });
  rows_('Days').forEach(function (r) { days[r[1]] = (days[r[1]] || 0) + r[3]; }); rows_('Exams').forEach(function (r) { ex[r[2]] = (ex[r[2]] || 0) + 1; });
  U.forEach(function (r, i) { var u = i + 2, x = g[u] || { q: {}, n: 0, x: 0, d: {}, mc: 0, dup: 0 }; if (r[4]) { console.log(u + ' ' + r[1] + ' merged'); return; } var p = {}, bad = 0; try { p = JSON.parse(prog_(u) || '{}'); } catch (_) { bad = 1; }
    var qs = Object.keys(p.qs || {}), ms = qs.filter(function (k) { return !x.q[k]; }), last = ms.reduce(function (a, k) { return Math.max(a, p.qs[k][1] || 0); }, 0), gap = 0, sw = [];
    Object.keys(x.d).forEach(function (d) { var k = Object.keys(dv[d].s).map(Number); if (Object.keys(dv[d].u).length > 1) sw.push(Object.keys(dv[d].u).join('+')); var m = Math.max.apply(null, k); var f = k.filter(function (z) { return z > 0; }).sort(function (a, b) { return a - b; }); gap += m - f.length; if (m > f.length) sw.push('missing ' + f.reduce(function (o, z, i) { var pr = i ? f[i - 1] : 0; if (z - pr > 1) o.push((pr + 1) + '-' + (z - 1)); return o; }, []).join(',') + ' of ' + m + ' first ' + Utilities.formatDate(new Date(Math.min.apply(null, rows_('Log').filter(function (r) { return r[2] === d; }).map(function (r) { return +r[0]; }))), TZ, 'dd.MM HH:mm')); });
    console.log([u, r[1], 'ans=' + x.n, 'uniq=' + Object.keys(x.q).length, 'dev_qs=' + qs.length, 'miss=' + ms.length + (last ? '@' + Utilities.formatDate(new Date(last * 6e4), TZ, 'dd.MM HH:mm') : ''), 'gap=' + gap, 'devs=' + Object.keys(x.d).length + (sw.length ? '(note ' + sw.join(' ') + ')' : ''), 'exams=' + x.x + '/' + (ex[u] || 0) + '/best' + Object.keys(p.best || {}).length, 'mc=' + x.mc, 'agg=' + ((days[u] || 0) - x.n), 'dup=' + x.dup, bad ? 'BADPROG' : '', 'seen=' + Utilities.formatDate(new Date(+r[3]), TZ, 'dd.MM HH:mm')].join(' ')); });
}
