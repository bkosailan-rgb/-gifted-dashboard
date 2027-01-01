
/* ===== مسابقة كانجارو ===== */
TABS.kattempts = ['محاولات كانجارو', ['at', 'day', 'student', 'q', 'lv', 'pt', 'sk', 'choice', 'ok', 'sec', 'kind'],
  ['الوقت', 'اليوم', 'رمز الطالب', 'السؤال', 'المستوى', 'النقاط', 'المهارة', 'الاختيار', 'صحيح', 'الثواني', 'النوع']];
TABS.kstate = ['حالة كانجارو', ['id', 'updated', 'lv', 'hl', 'st'],
  ['الرمز', 'آخر تحديث', 'المستوى', 'القفزات حسب المستوى', 'بيانات التقدم (لا تعدلها)']];
var K_SK = { pat: 1, spa: 1, log: 1, cnt: 1, geo: 1, num: 1 }, K_KIND = { station: 1, daily: 1, pouch: 1, skill: 1, mock: 1 };
function kEnsure_(t) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (ss.getSheetByName(TABS[t][0])) return;
  var sh = ss.insertSheet(TABS[t][0]), w = TABS[t][1].length;
  sh.setRightToLeft(true);
  sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).setNumberFormat('@');
  sh.getRange(1, 1, 1, w).setValues([TABS[t][2]]).setFontWeight('bold');
  sh.setFrozenRows(1);
}
function kHl_(v) { var a = String(v || '').split(',').map(Number); while (a.length < 5) a.push(0); return a.slice(0, 5).map(function (n) { return n > 0 ? n : 0; }); }
PUBLIC.kSync = function (store, x, now) {
  kEnsure_('kattempts'); kEnsure_('kstate');
  var s = needStudent(store, x.code), rows = [];
  (x.items || []).slice(0, 200).forEach(function (w) {
    var id = String(w.q || ''); if (!/^k[1-5]-\d{3}$/.test(id)) return;
    var at = Number(w.at) || now; if (at > now + 60000 || at < now - 90 * 86400000) at = now;
    rows.push({ at: String(at), day: dayOf(at), student: s.id, q: id, lv: id.charAt(1), pt: String([3, 4, 5].indexOf(Number(w.pt)) >= 0 ? Number(w.pt) : ''),
      sk: K_SK[w.sk] ? w.sk : '', choice: String(Math.max(-1, Math.min(4, Math.round(Number(w.c)))) || 0), ok: w.ok ? '1' : '0',
      sec: String(Math.min(600, Math.max(0, Math.round(Number(w.s) || 0)))), kind: K_KIND[w.k] ? w.k : 'station' });
  });
  var st = String(x.st || ''); if (st.length > 45000) st = '';
  var hl = (x.hl || []).slice(0, 5).map(function (n) { n = Math.round(Number(n) || 0); return Math.max(0, Math.min(600, n)); }).join(',');
  var lv = String(Math.max(1, Math.min(5, Math.round(Number(x.lv) || 1))));
  store.lock(function () {
    if (rows.length) store.append('kattempts', rows);
    var o = { id: s.id, updated: String(now), lv: lv, hl: hl, st: st };
    var old = store.find('kstate', s.id);
    if (old) { if (!st) o.st = old.st; store.update('kstate', s.id, o); } else store.append('kstate', [o]);
  });
  return { saved: rows.length };
};
PUBLIC.kState = function (store, x) {
  var s = needStudent(store, x.code);
  if (!SpreadsheetApp.getActiveSpreadsheet().getSheetByName(TABS.kstate[0])) return { st: '' };
  var o = store.find('kstate', s.id); return { st: o ? o.st : '' };
};
PUBLIC.kBoard = function (store, x) {
  var s = needStudent(store, x.code), lv = Math.max(1, Math.min(5, Math.round(Number(x.lv) || 1)));
  if (!SpreadsheetApp.getActiveSpreadsheet().getSheetByName(TABS.kstate[0])) return { top: [], rank: 0 };
  var stus = {}; store.read('students').forEach(function (u) { stus[u.id] = u; });
  var list = store.read('kstate').map(function (r) { var u = stus[r.id]; return u && String(u.grade) === String(s.grade) ? { id: r.id, name: String(u.name).trim().split(/\s+/)[0], hops: kHl_(r.hl)[lv - 1] } : null; })
    .filter(function (r) { return r && r.hops > 0; }).sort(function (a, b) { return b.hops - a.hops; });
  var rank = 0; list.forEach(function (r, i) { if (r.id === s.id) rank = i + 1; });
  return { top: list.slice(0, 10).map(function (r) { return { name: r.name, hops: r.hops, me: r.id === s.id ? 1 : 0 }; }), rank: rank };
};
TEACHER.kDash = function (store, x, now) {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), has = !!ss.getSheetByName(TABS.kattempts[0]);
  var att = has ? store.read('kattempts') : [], sts = ss.getSheetByName(TABS.kstate[0]) ? store.read('kstate') : [];
  var stus = {}; store.read('students').forEach(function (u) { stus[u.id] = u; });
  var today = dayOf(now), days = [], byDay = {}, week = {};
  for (var i = 29; i >= 0; i--) { var d = dayOf(now - i * 86400000); days.push(d); byDay[d] = {}; }
  var w7 = days.slice(-7), per = {}, qs = {}, skills = {}, levels = {}, k = { answers: 0, right: 0, secs: 0 };
  att.forEach(function (a) {
    var ok = a.ok === '1', u = per[a.student] || (per[a.student] = { n: 0, r: 0, last: 0 });
    u.n++; if (ok) u.r++; u.last = Math.max(u.last, Number(a.at) || 0);
    k.answers++; if (ok) k.right++; k.secs += Number(a.sec) || 0;
    if (byDay[a.day]) byDay[a.day][a.student] = 1;
    var q = qs[a.q] || (qs[a.q] = { id: a.q, n: 0, r: 0 }); q.n++; if (ok) q.r++;
    if (a.sk) { var sk = skills[a.sk] || (skills[a.sk] = { n: 0, r: 0 }); sk.n++; if (ok) sk.r++; }
    var lv = levels[a.lv] || (levels[a.lv] = { s: {}, a: 0, r: 0 }); lv.a++; if (ok) lv.r++; lv.s[a.student] = 1;
  });
  w7.forEach(function (d) { for (var id in byDay[d]) week[id] = 1; });
  var stateOf = {}; sts.forEach(function (r) { stateOf[r.id] = r; });
  var mocks = 0, certs = 0, bests = [], stu = [];
  var ids = {}; for (var id in per) ids[id] = 1; for (var id2 in stateOf) ids[id2] = 1;
  for (var sid in ids) {
    var u = stus[sid]; if (!u) continue;
    var r = stateOf[sid] || {}, p = per[sid] || { n: 0, r: 0, last: 0 }, lvn = Number(r.lv) || 1, best = null, nm = 0;
    try { var o = JSON.parse(r.st || '{}'); (o.mocks || []).forEach(function (m) { if (m.off == null) return; nm++; if (best == null || m.off > best) best = m.off; }); } catch (e) {}
    mocks += nm; if (best != null) { bests.push(best); if (best >= 80) certs++; }
    stu.push({ code: sid, name: String(u.name), grade: Number(u.grade), lv: lvn, hops: kHl_(r.hl)[lvn - 1], n: p.n, r: p.r, best: best, mocks: nm, last: Math.max(p.last, Number(r.updated) || 0) });
  }
  var lvOut = {}; for (var l = 1; l <= 5; l++) { var v = levels[String(l)]; lvOut[l] = v ? { s: Object.keys(v.s).length, a: v.a, r: v.r } : { s: 0, a: 0, r: 0 }; }
  k.students = Object.keys(per).length; k.today = Object.keys(byDay[today] || {}).length; k.week = Object.keys(week).length;
  k.mocks = mocks; k.certs = certs; k.avgBest = bests.length ? Math.round(bests.reduce(function (a, b) { return a + b; }, 0) / bests.length * 10) / 10 : null;
  return { k: k, days: days.map(function (d) { return [d, Object.keys(byDay[d]).length]; }), levels: lvOut, skills: skills, stu: stu, qs: Object.keys(qs).map(function (id) { return qs[id]; }) };
};
