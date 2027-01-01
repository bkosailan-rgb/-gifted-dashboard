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
  var mocks = 0, sims = 0, planS = 0, planDone = 0, inactive = 0, lvlMd = [0, 0, 0, 0], grades = {}, bests = [], stu = [];
  var ids = {}; for (var id in per) ids[id] = 1; for (var id2 in stateOf) ids[id2] = 1;
  for (var sid in ids) {
    var u = stus[sid]; if (!u) continue;
    var r = stateOf[sid] || {}, p = per[sid] || { n: 0, r: 0, last: 0 }, lvn = Number(r.lv) || 1, best = null, nm = 0, md = 0, plan = 0, pw = 0;
    try {
      var o = JSON.parse(r.st || '{}');
      (o.mocks || []).forEach(function (m) { if (m.v !== 3) return; nm++; var v = Math.round(m.sc / m.max * 120 * 10) / 10; if (best == null || v > best) best = v; if ((m.md || 0) > md) md = m.md; });
      plan = o.plan && Object.keys(o.plan).length ? 1 : 0; pw = Number(o.pw) || 0;
    } catch (e) {}
    var last = Math.max(p.last, Number(r.updated) || 0);
    mocks += nm; if (nm) sims++; if (best != null) bests.push(best); if (plan) planS++; if (pw >= 6) planDone++;
    if ((p.n || nm) && last < now - 7 * 86400000) inactive++;
    lvlMd[md]++;
    var g = Number(u.grade), gg = grades[g] || (grades[g] = { s: 0, sims: 0, m: [0, 0, 0, 0] }); gg.s++; if (nm) { gg.sims++; gg.m[md]++; }
    stu.push({ code: sid, name: String(u.name), grade: g, lv: lvn, hops: kHl_(r.hl)[lvn - 1], n: p.n, r: p.r, best: best, mocks: nm, md: md, plan: plan, pw: pw, last: last });
  }
  var lvOut = {}; for (var l = 1; l <= 5; l++) { var v = levels[String(l)]; lvOut[l] = v ? { s: Object.keys(v.s).length, a: v.a, r: v.r } : { s: 0, a: 0, r: 0 }; }
  k.students = stu.length; k.today = Object.keys(byDay[today] || {}).length; k.week = Object.keys(week).length;
  k.mocks = mocks; k.sims = sims; k.planS = planS; k.planDone = planDone; k.inactive = inactive; k.md = lvlMd;
  k.avgBest = bests.length ? Math.round(bests.reduce(function (a, b) { return a + b; }, 0) / bests.length * 10) / 10 : null;
  return { k: k, grades: grades, days: days.map(function (d) { return [d, Object.keys(byDay[d]).length]; }), levels: lvOut, skills: skills, stu: stu, qs: Object.keys(qs).map(function (id) { return qs[id]; }) };
};
