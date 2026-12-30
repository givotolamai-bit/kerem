/**
 * @OnlyCurrentDoc
 */
var TZ = 'Asia/Jerusalem';
function doGet() { // the old pages are closed: they would let a spray go out without the two photos and the manager's approval
  return HtmlService.createHtmlOutput('<div dir="rtl" style="font:20px sans-serif;text-align:center;padding:40px 16px"><p>האפליקציה עברה לכתובת חדשה<br>แอปย้ายไปที่ลิงก์ใหม่</p><p><a target="_top" style="display:inline-block;background:#6b1238;color:#fff;padding:16px 28px;border-radius:12px;text-decoration:none" href="https://givotolamai-bit.github.io/kerem/">לאפליקציה · เปิดแอป</a></p></div>')
    .setTitle('כרם').addMetaTag('viewport', 'width=device-width,initial-scale=1');
}
// The pages and the photos are kept in two hidden tabs: one column for each, the name on top, the content cut into cells that start with "x:".
function stored(t, name) {
  var s = tab(t), i = s.getRange(1, 1, 1, s.getLastColumn()).getValues()[0].indexOf(name);
  if (i < 0) return '';
  return s.getRange(2, i + 1, s.getLastRow() - 1, 1).getValues().map(function (r) { return String(r[0]).slice(2); }).join('');
}
function page(name) { return Utilities.newBlob(Utilities.base64Decode(stored('דפים', name))).getDataAsString('UTF-8'); }
function image(id) { return stored('תמונות', String(id)); }
function tab(n) { return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(n); }
function rows(n) {
  var v = tab(n).getDataRange().getValues(), h = v.shift();
  return v.map(function (r, i) { var o = {row: i + 2}; h.forEach(function (k, j) { o[k] = r[j]; }); return o; });
}
function iso(v) { return v instanceof Date ? Utilities.formatDate(v, TZ, 'yyyy-MM-dd') : String(v || ''); }
function now(f) { return Utilities.formatDate(new Date(), TZ, f || 'yyyy-MM-dd HH:mm'); }
function codes(v) { return (String(v).match(/\d+/g) || []).map(Number); }
function rules() {
  var o = {}; rows('כללים').forEach(function (r) { o[r['כלל']] = r['ערך']; });
  var s = 'חומר עשבייה סיסטמי: ';
  return {last: o[s + 'יום אחרון לשימוש, חודש'] * 100 + +o[s + 'יום אחרון לשימוש, יום'],
    open: o[s + 'נפתח מחדש, חודש'] * 100 + +o[s + 'נפתח מחדש, יום'],
    young: codes(o['חלקות צעירות (קודים)']), code: String(o['קוד כניסה למנהל'] || '').trim()};
}
function sprayer() {
  var o = {}; rows('מרסס').forEach(function (r) { o[r['נתון']] = r['ערך']; });
  return {speed: +o['מהירות בריסוס עשבייה (קמ"ש)'], flow: +o['ספיקה של שתי הדיזות יחד (ליטר לדקה)'], width: +o['רוחב הפס המרוסס מתחת לשורה (מטר)'], tank: +o['נפח המיכל (ליטר)']};
}
function materials() {
  return rows('חומרים').filter(function (r) { return r['מצב'] === 'מאושר' && String(r['אושר על ידי']).trim() && /^כן/.test(r['מותר בגפן לפי התווית']) && +r['מינון מקסימום'] > 0; })
    .map(function (r) {
      return {name: r['חומר'], en: r['שם באנגלית'] || '', type: r['סוג'], sys: r['סיסטמי'], min: +r['מינון מינימום'], max: +r['מינון מקסימום'],
        unit: r['יחידה'], vol: parseFloat(r['נפח תרסיס בתווית (ליטר לדונם)']) || 0, vols: String(r['נפח תרסיס בתווית (ליטר לדונם)']), phi: String(r['ימי המתנה לבציר']), back: r['כניסה חוזרת לכרם'],
        limits: r['הגבלות חשובות'], opts: r['אפשרויות מינון'] || '', noYoung: r['אסור בחלקות צעירות'] === 'כן', noTwo: r['אסור שנתיים ברצף'] === 'כן',
        perYear: +r['מקסימום פעמים בשנה'] || 0, he: r['הערה לעובד'] || '', th: r['הערה לעובד בתאילנדית'] || '', mix: String(r['מותר לערבב עם'] || '').split(',').map(function (x) { return x.trim(); }), pic: r['תמונה'] || '',
        srf: +r['ריכוז משטח (אחוז)'] > 0 ? String(r['משטח'] || '').trim() : '', srfPct: +r['ריכוז משטח (אחוז)'] || 0, srfTo: +r['משטח נדרש עד מינון'] || 0,
        srfNo: String(r['משטח לא נדרש יחד עם'] || '').split(',').map(function (x) { return x.trim(); }).filter(String), gly: +r['גלייפוסט (גרם לליטר)'] || 0};
    });
}
function plots() {
  var o = {}; rows('חלקות').forEach(function (r) { if (+r['קוד']) o[+r['קוד']] = {dunam: +r['דונם כרם'], strip: +r['דונם מרוסס (רק הפס)']}; }); return o;
}
function now0(d) { return Utilities.formatDate(d, TZ, 'yyyy-MM-dd HH:mm'); }
function plotTimes(s) { var o = {}; String(s || '').split(';').forEach(function (x) { var p = x.split('='); if (p[1]) o[+p[0]] = p[1]; }); return o; } // "17=2026-12-26 18:05;18=…"
function orders() {
  return rows('הוראות').filter(function (r) { return +r['מספר']; }).map(function (r) {
    return {row: r.row, id: +r['מספר'], date: iso(r['תאריך לריסוס']), plots: codes(r['חלקות']), items: ['', ' 2'].filter(function (k) { return r['חומר' + k]; }).map(function (k) {
        return {mat: r['חומר' + k], dose: +r['מינון' + k], unit: r['יחידה' + k], total: +r['כמות חומר' + k], fullAmt: +r['במיכל מלא' + k], restAmt: +r['במיכל אחרון' + k]}; }),
      speed: +r['מהירות'] || 0, water: +r['מים (ליטר)'], full: +r['מיכלים מלאים'], tank: +r['נפח מיכל'], rest: +r['מים במיכל אחרון'], state: r['מצב'], done: iso(r['בוצע']),
      chk: r['בקרה'] || '', pm: [r['תמונת מנהל'], r['תמונת מנהל 2']].filter(String), pw: [r['תמונת עובד'], r['תמונת עובד 2']].filter(String), note: String(r['הערת מנהל'] || ''), by: String(r['מי ביצע'] || ''), out: r['יצא לריסוס'] instanceof Date ? now0(r['יצא לריסוס']) : String(r['יצא לריסוס'] || ''), pd: plotTimes(r['חלקות שבוצעו']), srf: String(r['משטח'] || ''), srfok: String(r['משטח הוסף'] || '')};
  });
}
// ---- worker page, open to anyone with the link
function workerData() {
  var m = {}; rows('חומרים').forEach(function (r) {
    m[r['חומר']] = {en: r['שם באנגלית'] || '', type: r['סוג'], back: r['כניסה חוזרת לכרם'], he: r['הערה לעובד'] || '', th: r['הערה לעובד בתאילנדית'] || '', pic: r['תמונה'] || ''}; });
  return {today: now('yyyy-MM-dd'), mats: m, orders: orders().filter(function (o) { return o.state === 'פתוח'; }).sort(function (a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : a.id - b.id; })};
}
function setState(id, s) {
  var L = LockService.getScriptLock(); L.waitLock(10000);
  try {
    var o = orders().filter(function (x) { return x.id === +id; })[0];
    if (!o || o.state !== 'פתוח') return;
    var h = tab('הוראות').getDataRange().getValues()[0];
    tab('הוראות').getRange(o.row, h.indexOf('מצב') + 1).setValue(s);
    tab('הוראות').getRange(o.row, h.indexOf('בוצע') + 1).setValue(now());
  } finally { L.releaseLock(); }
}
// ---- manager page, every call needs the code
function check(code) {
  var c = CacheService.getScriptCache(), n = +c.get('bad') || 0, k = rules().code;
  if (n >= 10) throw new Error('יותר מדי ניסיונות. נסו שוב בעוד 10 דקות.');
  if (k.length < 4) throw new Error('עוד לא הוגדר קוד כניסה בגיליון.');
  if (String(code).trim() !== k) { c.put('bad', String(n + 1), 600); throw new Error('הקוד לא נכון.'); }
}
function managerData(code) {
  check(code); var r = rules(); delete r.code;
  return {today: now('yyyy-MM-dd'), rules: r, spr: sprayer(), mats: materials(), plots: plots(), orders: orders().slice(-300)};
}
function season(d) { return +d.slice(0, 4) - (+d.slice(5, 7) < 7 ? 1 : 0); } // July to June
function why(m, plot, date, r, all) { // reason this material may not be used in this plot, or ''
  if (m.noYoung && r.young.indexOf(plot) >= 0) return 'חלקה צעירה';
  var h = all.filter(function (o) { return o.items.some(function (i) { return i.mat === m.name; }) && o.state !== 'בוטל' && o.plots.indexOf(plot) >= 0; });
  if (h.some(function (o) { return o.state === 'פתוח'; })) return 'כבר נשלחה הוראה';
  var s = season(date);
  if (m.noTwo && h.some(function (o) { return Math.abs(s - season(o.date)) < 2; })) return 'אסור שנתיים ברצף';
  if (m.perYear && h.filter(function (o) { return Math.abs(Date.parse(date) - Date.parse(o.date)) < 365 * 864e5; }).length >= m.perYear) return 'כבר ' + m.perYear + ' פעמים בשנה';
  return '';
}
function canMix(a, b) { return a.mix.indexOf(b.name) >= 0 || b.mix.indexOf(a.name) >= 0; }
function managerSend(code, q) {
  check(code);
  var L = LockService.getScriptLock(); L.waitLock(10000);
  try {
    var all = orders(), r = rules(), P = plots(), mats = materials(), date = String(q.date);
    if (!/^\d{4}-\d\d-\d\d$/.test(date) || date < now('yyyy-MM-dd')) throw new Error('התאריך לא תקין.');
    var list = (q.plots || []).map(Number).filter(function (x, i, a) { return P[x] && a.indexOf(x) === i; });
    if (!list.length) throw new Error('לא נבחרו חלקות.');
    var it = (q.items || []).map(function (x) { return {m: mats.filter(function (y) { return y.name === x.mat; })[0], dose: +x.dose}; }), notes = [];
    if (it.length < 1 || it.length > 2) throw new Error('צריך לבחור חומר אחד או שניים.');
    it.forEach(function (x) {
      if (!x.m) throw new Error('החומר לא מאושר בגיליון.');
      if (closedOn(x.m, date, r)) throw new Error(x.m.name + ' חסום בתאריך הזה.');
      list.forEach(function (p) { var w = why(x.m, p, date, r, all); if (w) throw new Error('חלקה ' + p + ', ' + x.m.name + ': ' + w + '.'); });
      if (!(x.dose > 0)) throw new Error('חסר מינון.');
      var out = x.dose > x.m.max ? 'מעל התווית' : x.dose < x.m.min ? 'מתחת לתווית' : '';
      if (out && !q.out) throw new Error('המינון ' + out + ' ולא אושר.');
      if (out) notes.push(x.m.name + ' ' + out);
    });
    if (it.length === 2) {
      if (it[0].m.name === it[1].m.name || it[0].m.type !== it[1].m.type) throw new Error('אי אפשר לערבב את שני החומרים האלה.');
      if (!canMix(it[0].m, it[1].m)) { if (!q.mixok) throw new Error('הערבוב לא מופיע בתווית ולא אושר.'); notes.push('ערבוב שלא מופיע בתווית'); }
    }
    var herb = it[0].m.type === 'עשבייה', sp = {l: +q.l, tank: +q.tank}, speed = '';
    if (herb) {
      sp = sprayer(); speed = q.speed === undefined ? sp.speed : +q.speed;
      if (!(speed >= 1 && speed <= 8)) throw new Error('המהירות צריכה להיות בין 1 ל-8 קמ"ש.');
      sp.l = perDunam(sp, speed);
      it.forEach(function (x) { var w = volOut(x.m, sp.l); if (w) notes.push(x.m.name + ': תרסיס ' + w); });
    }
    if (!(sp.l > 0 && sp.tank > 0)) throw new Error('חסר נפח תרסיס או נפח מיכל.');
    var area = list.reduce(function (t, p) { return t + (herb ? P[p].strip : P[p].dunam); }, 0), c = calc(it[0].m, it[0].dose, area, sp);
    var id = all.reduce(function (t, o) { return Math.max(t, o.id); }, 0) + 1;
    var rec = {'מספר': id, 'נשלח': now(), 'תאריך לריסוס': date, 'חלקות': 'חלקות ' + list.join(', '), 'דונם מרוסס': Math.round(area * 10) / 10,
      'מהירות': speed, 'מים (ליטר)': c.water, 'מיכלים מלאים': c.full, 'נפח מיכל': c.tank, 'מים במיכל אחרון': c.rest, 'אישורים חריגים': notes.join(', '), 'מצב': 'פתוח', 'בוצע': ''};
    it.forEach(function (x, i) { var k = i ? ' 2' : '', z = calc(x.m, x.dose, area, sp);
      rec['חומר' + k] = x.m.name; rec['מינון' + k] = x.dose; rec['יחידה' + k] = x.m.unit; rec['כמות חומר' + k] = z.total; rec['במיכל מלא' + k] = z.fullAmt; rec['במיכל אחרון' + k] = z.restAmt; });
    rec['משטח'] = it.map(function (x) { return needSrf(x.m, x.dose, it.map(function (y) { return y.m.name; })); }).filter(String)[0] || '';
    if (rec['משטח'] && !q.srf) throw new Error('צריך לאשר שהוספת משטח להוראה.');
    tab('הוראות').appendRow(tab('הוראות').getDataRange().getValues()[0].map(function (k) { return k in rec ? rec[k] : ''; }));
  } finally { L.releaseLock(); }
  return managerData(code);
}

// Shared by the sheet script and the manager page, so both give the same numbers.
function calc(m, dose, area, s) {
  // s: {l: litres per dunam, tank: litres}. area: dunams actually sprayed.
  // The last tank is rounded up to 50 litres, so that it doesn't run out before the end. The product follows the rounded water, so the strength stays the same.
  var need = area * s.l, perWater = /ל-100 ליטר/.test(m.unit);
  var strength = (perWater && s.l >= (m.vol || 0) ? need / 100 * dose : area * dose) / need; // of product in each litre
  var full = Math.floor(need / s.tank + 1e-9), rest = need - full * s.tank;
  rest = rest < 1 ? 0 : Math.min(Math.ceil(rest / 50 - 1e-9) * 50, s.tank);
  if (rest === s.tank) { full++; rest = 0; }
  var f = full ? roundAmt(s.tank * strength, m, dose) : 0, r = rest ? roundAmt(rest * strength, m, dose) : 0;
  return {water: full * s.tank + rest, total: full * f + r, full: full, tank: s.tank, fullAmt: f, rest: rest, restAmt: r};
}
function needSrf(m, dose, names) { // the surfactant that the label asks for at this dose. names: everything in the tank
  return m.srf && dose > 0 && !(names || []).some(function (n) { return m.srfNo.indexOf(n) >= 0; }) && (!m.srfTo || dose <= m.srfTo) ? m.srf + ' ' + m.srfPct + '%' : '';
}
function roundAmt(x, m, dose) { // to 100 ml or g. A product dosed in tens (under 100) is not rounded, only to a whole ml. A small amount gets a finer step, so that rounding never moves the dose by over 5% or past the label's maximum
  var steps = dose < 100 ? [1] : [100, 50, 10, 5, 1];
  for (var i = 0; i < steps.length; i++) {
    var t = steps[i], y = Math.round(x / t) * t;
    if (dose <= m.max && y / x * dose > m.max + 1e-6) y = Math.floor(x / t + 1e-9) * t;
    if (y > 0 && Math.abs(y / x - 1) <= .05) return y;
  }
  return Math.max(1, Math.floor(x));
}
function closedOn(m, iso, r) { // systemic weed killers are closed from the day after the last date until the reopening date
  if (m.type !== 'עשבייה' || m.sys === 'לא') return false;
  var md = +iso.slice(5, 7) * 100 + +iso.slice(8, 10);
  return md > r.last && md < r.open;
}

// Litres on each sprayed dunam: slower driving puts more on it. s: {flow: litres a minute of both nozzles, width: metres}, speed in km/h.
function perDunam(s, speed) { return s.flow * 60 / (speed * s.width); }
function volOut(m, l) { // is the spray volume outside the label's range (5% slack)? '' if fine or if the label gives no range
  var r = /(\d+) עד (\d+)/.exec(m.vols || '');
  return !r ? '' : l < r[1] * .95 ? 'מתחת לתווית (' + r[0] + ' ליטר לדונם)' : l > r[2] * 1.05 ? 'מעל התווית (' + r[0] + ' ליטר לדונם)' : '';
}
// ---------- the vineyard app: one address, JSON in and out. The pages live elsewhere and only the app calls this.
// A request is {f: name, t: token, q: {...}}. The answer is {ok: result} or {err: text for the person}.
var ROLE = {'מנהל': 'm', 'כרם': 'w', 'טרקטור': 't'};
function doPost(e) {
  var out;
  try {
    var r = JSON.parse(e.postData.contents), F = {data: apiData, mark: apiMark, unmark: apiUnmark, sprayOut: apiSprayOut, sprayPlot: apiSprayPlot, sprayClose: apiSprayClose, spray: apiSpray, sprayCancel: apiSprayCancel,
      sprayCheck: apiSprayCheck, sprayApprove: apiSprayApprove, photo: apiPhoto, work: apiWork, workEnd: apiWorkEnd, worker: apiWorker, type: apiType, mach: apiMach, machPlot: apiMachPlot, machEnd: apiMachEnd};
    if (r.f === 'login') out = {ok: apiLogin(r.q || {})};
    else if (F.hasOwnProperty(r.f)) { var u = who(r.t); out = {ok: F[r.f](u, r.q || {}) || apiData(u)}; }
    else throw new Error('בקשה לא מוכרת.');
  } catch (x) { out = {err: x.message, out: x.message === OUT}; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}
var OUT = 'צריך להיכנס מחדש.';
function secret() {
  var p = PropertiesService.getScriptProperties(), s = p.getProperty('secret');
  if (!s) { s = Utilities.getUuid() + Utilities.getUuid(); p.setProperty('secret', s); }
  return s;
}
function sign(x) { return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(x, secret())).slice(0, 32); }
function token(id) { return id + '.' + sign(id === 'm' ? 'm|' + rules().code : id); } // a new manager code signs the managers out
function people() {
  return rows('עובדים').filter(function (r) { return +r['מספר']; }).map(function (r) {
    return {row: r.row, n: +r['מספר'], he: String(r['שם'] || ''), th: String(r['שם בתאילנדית'] || ''), role: ROLE[r['תפקיד']] || 'w', tel: String(r['טלפון'] || ''), on: r['פעיל'] !== 'לא'}; });
}
function apiLogin(q) {
  if (q.code !== undefined) { check(q.code); return {t: token('m'), role: 'm'}; }
  var p = people().filter(function (x) { return x.n === +q.n && x.on; })[0];
  if (!p) throw new Error('המספר לא מוכר.');
  return {t: token(String(p.n)), role: p.role, n: p.n};
}
function who(t) {
  var id = String(t || '').split('.')[0];
  if (!id || token(id) !== t) throw new Error(OUT);
  if (id === 'm') return {role: 'm', n: 0};
  var p = people().filter(function (x) { return x.n === +id && x.on; })[0];
  if (!p) throw new Error(OUT);
  return p;
}
function need(u, role) { if (u.role !== role) throw new Error('אין הרשאה לפעולה הזאת.'); }
// row numbers are written with a long dash (1–12, 14), because the sheet reads 1-12 as a date
function span(a) {
  var o = []; a.slice().sort(function (x, y) { return x - y; }).forEach(function (n) { var l = o[o.length - 1]; if (l && l[1] === n - 1) l[1] = n; else o.push([n, n]); });
  return o.map(function (p) { return p[0] === p[1] ? '' + p[0] : p[0] + '–' + p[1]; }).join(', ');
}
function unspan(s) {
  var o = []; String(s).split(',').forEach(function (p) { var m = p.match(/\d+/g); if (m) for (var i = +m[0]; i <= +(m[1] || m[0]); i++) o.push(i); }); return o;
}
function works() {
  return rows('עבודות').filter(function (r) { return +r['מספר']; }).map(function (r) {
    return {row: r.row, id: +r['מספר'], date: iso(r['תאריך']), job: String(r['עבודה']), plots: codes(r['חלקות']), who: codes(r['עובדים']), state: r['מצב'], done: iso(r['הסתיים']).slice(0, 10)}; }); // no numbers in עובדים = everyone
}
function marks() {
  return rows('שורות שבוצעו').filter(function (r) { return r['מזהה'] && r['מצב'] !== 'בוטל'; }).map(function (r) {
    return {row: r.row, id: String(r['מזהה']), k: +r['מספר עבודה'], job: String(r['עבודה']), c: +r['חלקה'], r: unspan(r['שורות']), w: +r['עובד'], d: iso(r['תאריך']), h: r['חצי'] === 'כן' ? 0.5 : 1}; }); // h: a row can be done in two halves, by two people or on two days
}
function lengths() { var o = {}; rows('אורכי שורות').forEach(function (r) { o[+r['קוד']] = {a: +r['דונם'], l: String(r['אורכים']).split(' ').map(Number)}; }); return o; }
function put(name, rec) { var s = tab(name); s.appendRow(s.getDataRange().getValues()[0].map(function (k) { return k in rec ? rec[k] : ''; })); }
function set(name, row, key, v) { var s = tab(name); s.getRange(row, s.getDataRange().getValues()[0].indexOf(key) + 1).setValue(v); }
function locked(f) { var L = LockService.getScriptLock(); L.waitLock(15000); try { return f(); } finally { SpreadsheetApp.flush(); L.releaseLock(); } }
function bare(a) { return a.map(function (x) { delete x.row; return x; }); }
function ago(n) { return Utilities.formatDate(new Date(Date.now() - n * 864e5), TZ, 'yyyy-MM-dd'); }
function types() { return rows('סוגי עבודה').filter(function (r) { return r['עבודה']; }).map(function (r) { return {he: String(r['עבודה']), th: String(r['בתאילנדית'] || ''), kind: r['סוג'] === 'מיכון' ? 'm' : 'w', on: r['פעיל'] !== 'לא'}; }); }
function apiData(u) {
  var o = {role: u.role, n: u.n, he: u.he || '', th: u.th || '', today: now('yyyy-MM-dd')};
  if (u.role === 't') { var w = workerData(); o.mats = w.mats; o.orders = w.orders; o.mach = bare(machines().filter(function (x) { return x.state === 'פתוח'; })); o.types = types().filter(function (t) { return t.kind === 'm'; }); return o; }
  var W = works(), K = marks(), T = types();
  if (u.role === 'w') {
    o.works = W.filter(function (x) { return x.state === 'פתוח' && (!x.who.length || x.who.indexOf(u.n) >= 0); });
    var ids = o.works.map(function (x) { return x.id; });
    o.marks = bare(K.filter(function (k) { return ids.indexOf(k.k) >= 0 || k.w === u.n && k.d === o.today; })); bare(o.works); o.types = T; o.names = {}; people().forEach(function (p) { if (p.role === 'w') o.names[p.n] = p.th || p.he; }); return o;
  }
  var r = rules(); delete r.code; var from = ago(400);
  o.rules = r; o.spr = sprayer(); o.mats = materials(); o.plots = plots(); o.orders = orders().slice(-300); o.all = {};
  rows('חומרים').forEach(function (x) { if (x['חומר']) o.all[x['חומר']] = {en: x['שם באנגלית'] || '', type: x['סוג'], back: x['כניסה חוזרת לכרם'], state: x['מצב']}; });
  o.works = bare(W.filter(function (x) { return x.state !== 'בוטל' && (x.state === 'פתוח' || x.date >= from); }));
  o.mach = bare(machines().filter(function (x) { return x.state !== 'בוטל' && (x.state === 'פתוח' || x.date >= from); }));
  o.marks = bare(K.filter(function (k) { return k.d >= from; })); o.types = T; o.people = bare(people()); return o;
}
function apiMark(u, q) {
  need(u, 'w');
  var free = [], taken = [];
  locked(function () {
    var w = works().filter(function (x) { return x.id === +q.k; })[0], c = +q.c, id = String(q.id), all = marks();
    if (!/^m[a-z0-9]{6,20}$/.test(id)) throw new Error('בקשה לא תקינה.');
    if (rows('שורות שבוצעו').some(function (r) { return String(r['מזהה']) === id; })) return; // sent twice from a phone with weak reception
    if (!w || w.state === 'בוטל') throw new Error('העבודה בוטלה.');
    if (w.plots.indexOf(c) < 0 || w.who.length && w.who.indexOf(u.n) < 0) throw new Error('העבודה הזאת לא רשומה עליך.');
    var L = lengths()[c], used = {}, whole = [], half = []; all.forEach(function (k) { if (k.k === w.id && k.c === c) k.r.forEach(function (n) { used[n] = (used[n] || 0) + k.h; }); });
    // q.h = 0.5: half a row was done. Otherwise the row is finished, and if somebody did a half before, only the other half is counted now
    (q.r || []).map(Number).filter(function (n, i, a) { return n >= 1 && n <= L.l.length && n % 1 === 0 && a.indexOf(n) === i; }).forEach(function (n) {
      if (used[n] >= 1 || used[n] && +q.h === 0.5) taken.push(n); else { free.push(n); (used[n] || +q.h === 0.5 ? half : whole).push(n); } });
    if (!free.length) return;
    var sum = L.l.reduce(function (a, b) { return a + b; }, 0), t = now('yyyy-MM-dd'), d = String(q.d || '');
    if (!/^\d{4}-\d\d-\d\d$/.test(d) || d > t || d < ago(4)) d = t;
    [[whole, 1, id], [half, 0.5, whole.length ? id + 'h' : id]].forEach(function (x) {
      if (!x[0].length) return;
      var m = x[0].reduce(function (s, n) { return s + L.l[n - 1]; }, 0) * x[1];
      put('שורות שבוצעו', {'מזהה': x[2], 'נרשם': now(), 'תאריך': d, 'מספר עבודה': w.id, 'עבודה': w.job, 'חלקה': c, 'שורות': span(x[0]), 'כמה שורות': x[0].length * x[1], 'עובד': u.n, 'שם': u.he,
        'דונם': Math.round(m / sum * L.a * 100) / 100, 'מטר': Math.round(m), 'מצב': 'בוצע', 'חצי': x[1] < 1 ? 'כן' : ''});
      all.push({k: w.id, c: c, r: x[0], h: x[1]});
    });
    settle(w, all);
  });
  var o = apiData(u); o.free = free; o.taken = taken; return o;
}
function settle(w, all) { // a job closes when every row of its plots is done, and opens again when a row is taken back
  var L = lengths(), full = w.plots.every(function (c) { return all.reduce(function (t, k) { return t + (k.k === w.id && k.c === c ? k.r.length * k.h : 0); }, 0) >= L[c].l.length; });
  if (full && w.state === 'פתוח') { set('עבודות', w.row, 'מצב', 'בוצע'); set('עבודות', w.row, 'הסתיים', now()); }
  if (!full && w.state === 'בוצע') { set('עבודות', w.row, 'מצב', 'פתוח'); set('עבודות', w.row, 'הסתיים', ''); }
}
function apiUnmark(u, q) {
  locked(function () {
    var all = marks(), k = all.filter(function (x) { return x.id === String(q.id); })[0];
    if (!k) return;
    if (u.role !== 'm' && (k.w !== u.n || k.d < ago(1))) throw new Error('רק המנהל יכול לבטל את הרישום הזה.');
    var keep = q.n && k.r.length > 1 ? k.r.filter(function (n) { return n !== +q.n; }) : [];
    if (keep.length) { // one row out of a list that was reported together
      var L = lengths()[k.c], m = keep.reduce(function (s, n) { return s + L.l[n - 1]; }, 0) * k.h, sum = L.l.reduce(function (a, b) { return a + b; }, 0);
      setAll('שורות שבוצעו', k.row, {'שורות': span(keep), 'כמה שורות': keep.length * k.h, 'דונם': Math.round(m / sum * L.a * 100) / 100, 'מטר': Math.round(m)});
    } else set('שורות שבוצעו', k.row, 'מצב', 'בוטל');
    var w = works().filter(function (x) { return x.id === k.k; })[0];
    if (w) settle(w, all.map(function (x) { return x === k ? {k: k.k, c: k.c, r: keep, h: k.h} : x; }));
  });
}
function apiWork(u, q) {
  need(u, 'm');
  locked(function () {
    var P = plots(), list = (q.plots || []).map(Number).filter(function (c, i, a) { return P[c] && a.indexOf(c) === i; }), on = people().filter(function (p) { return p.on && p.role === 'w'; }).map(function (p) { return p.n; });
    if (!list.length) throw new Error('לא נבחרו חלקות.');
    if (!types().some(function (t) { return t.he === q.job && t.on && t.kind === 'w'; })) throw new Error('העבודה לא נמצאת ברשימה.');
    if (!/^\d{4}-\d\d-\d\d$/.test(q.date) || q.date < now('yyyy-MM-dd')) throw new Error('התאריך לא תקין.');
    var ppl = (q.who || []).map(Number); if (ppl.some(function (n) { return on.indexOf(n) < 0; })) throw new Error('העובד לא נמצא ברשימה.');
    if (works().some(function (w) { return w.state === 'פתוח' && w.job === q.job && w.plots.some(function (c) { return list.indexOf(c) >= 0; }); })) throw new Error('העבודה הזאת כבר פתוחה באחת החלקות.');
    put('עבודות', {'מספר': works().reduce(function (t, w) { return Math.max(t, w.id); }, 0) + 1, 'נשלח': now(), 'תאריך': q.date, 'עבודה': q.job, 'חלקות': 'חלקות ' + list.join(', '),
      'עובדים': ppl.length ? 'עובדים ' + ppl.join(', ') : 'כולם', 'מצב': 'פתוח'});
  });
}
// ---- machine work of the tractor driver (pre-pruning, mulching, topping): reported plot by plot, and the last plot closes the job
function machines() {
  return rows('מיכון').filter(function (r) { return +r['מספר']; }).map(function (r) {
    return {row: r.row, id: +r['מספר'], date: iso(r['תאריך']), job: String(r['עבודה']), plots: codes(r['חלקות']), state: r['מצב'], by: String(r['מי ביצע'] || ''), pd: plotTimes(r['חלקות שבוצעו']), done: iso(r['הסתיים']).slice(0, 10), note: String(r['הערות'] || '')}; });
}
function setAll(name, row, rec) { for (var k in rec) set(name, row, k, rec[k]); }
function apiMach(u, q) {
  need(u, 'm');
  locked(function () {
    var P = plots(), list = (q.plots || []).map(Number).filter(function (c, i, a) { return P[c] && a.indexOf(c) === i; }), M = machines();
    if (!list.length) throw new Error('לא נבחרו חלקות.');
    if (!types().some(function (t) { return t.he === q.job && t.on && t.kind === 'm'; })) throw new Error('העבודה לא נמצאת ברשימה.');
    if (!/^\d{4}-\d\d-\d\d$/.test(q.date) || q.date < now('yyyy-MM-dd')) throw new Error('התאריך לא תקין.');
    var twice = list.filter(function (c) { return M.some(function (m) { return m.state === 'פתוח' && m.job === q.job && m.plots.indexOf(c) >= 0 && !m.pd[c]; }); });
    if (twice.length) throw new Error('העבודה הזאת כבר פתוחה בחלקה ' + twice.join(', ') + '.');
    put('מיכון', {'מספר': M.reduce(function (t, m) { return Math.max(t, m.id); }, 0) + 1, 'נשלח': now(), 'תאריך': q.date, 'עבודה': q.job, 'חלקות': 'חלקות ' + list.join(', '), 'מצב': 'פתוח'});
  });
}
function apiMachPlot(u, q) { // on: true = this plot is finished, false = reported by mistake
  need(u, 't');
  locked(function () {
    var o = machines().filter(function (x) { return x.id === +q.id; })[0], c = +q.c;
    if (!o || o.state !== 'פתוח') return;
    if (o.plots.indexOf(c) < 0) throw new Error('החלקה הזאת לא בהוראה.');
    if (q.on) o.pd[c] = o.pd[c] || stamp(q.at); else delete o.pd[c];
    var rec = {'חלקות שבוצעו': o.plots.filter(function (p) { return o.pd[p]; }).map(function (p) { return p + '=' + o.pd[p]; }).join(';'), 'מי ביצע': u.n + (u.he ? ' ' + u.he : '')};
    if (o.plots.every(function (p) { return o.pd[p]; })) { rec['מצב'] = 'בוצע'; rec['הסתיים'] = stamp(q.at); }
    setAll('מיכון', o.row, rec);
  });
}
function apiMachEnd(u, q) { // nothing reported yet, or a finished job that did not really happen: cancelled. Stopped in the middle: closed with the finished plots only
  need(u, 'm');
  locked(function () {
    var o = machines().filter(function (x) { return x.id === +q.id; })[0]; if (!o || o.state === 'בוטל') return;
    var did = o.plots.filter(function (p) { return o.pd[p]; }), left = o.plots.filter(function (p) { return !o.pd[p]; });
    if (q.state === 'בוצע') { if (o.state !== 'פתוח') return; if (!did.length) throw new Error('עוד לא דווחה חלקה שבוצעה. אפשר לבטל את העבודה.');
      setAll('מיכון', o.row, {'חלקות': 'חלקות ' + did.join(', '), 'מצב': 'בוצע', 'הסתיים': now(), 'הערות': 'נסגר באמצע, לא בוצעו חלקות ' + left.join(', ')}); }
    else if (q.state === 'בוטל') { if (o.state === 'פתוח' && did.length) throw new Error('כבר דווחו חלקות. סוגרים את העבודה, לא מבטלים.'); setAll('מיכון', o.row, {'מצב': 'בוטל', 'הסתיים': now()}); }
  });
}
function apiWorkEnd(u, q) { // state: 'בוצע' closes it as it is, 'בוטל' cancels it
  need(u, 'm');
  locked(function () {
    var w = works().filter(function (x) { return x.id === +q.k; })[0];
    if (!w || w.state !== 'פתוח' || ['בוצע', 'בוטל'].indexOf(q.state) < 0) return;
    if (q.state === 'בוטל' && marks().some(function (k) { return k.k === w.id; })) throw new Error('כבר נרשמו שורות בעבודה הזאת. אפשר לסגור אותה, לא לבטל.');
    set('עבודות', w.row, 'מצב', q.state); set('עבודות', w.row, 'הסתיים', now());
  });
}
// ---- in the field: the driver leaves after mixing, then reports each plot when it is really finished. The last plot closes the order
function stamp(s) { return /^\d{4}-\d\d-\d\d \d\d:\d\d$/.test(s) && s <= now() && s.slice(0, 10) >= ago(4) ? s : now(); } // the phone's time, when a report waited for reception
function apiSprayOut(u, q) {
  need(u, 't');
  locked(function () {
    var o = orders().filter(function (x) { return x.id === +q.id; })[0];
    if (!o || o.state !== 'פתוח' || o.chk === 'בשטח') return;
    if (o.chk !== 'אושר') throw new Error('המנהל עוד לא אישר את הריסוס הזה.');
    if (o.srf) fill(o.row, {'משטח הוסף': q.srf ? 'כן, העובד אישר' : 'העובד לא אישר'});
    fill(o.row, {'בקרה': 'בשטח', 'יצא לריסוס': stamp(q.at), 'מי ביצע': u.n + (u.he ? ' ' + u.he : '')});
  });
}
function apiSprayPlot(u, q) { // on: true = this plot is finished, false = reported by mistake
  need(u, 't');
  locked(function () {
    var o = orders().filter(function (x) { return x.id === +q.id; })[0], c = +q.c;
    if (!o || o.state !== 'פתוח') return;
    if (o.chk !== 'בשטח') throw new Error('קודם מסמנים שיצאתם לריסוס.');
    if (o.plots.indexOf(c) < 0) throw new Error('החלקה הזאת לא בהוראה.');
    if (q.on) o.pd[c] = o.pd[c] || stamp(q.at); else delete o.pd[c];
    var rec = {'חלקות שבוצעו': o.plots.filter(function (p) { return o.pd[p]; }).map(function (p) { return p + '=' + o.pd[p]; }).join(';'), 'מי ביצע': u.n + (u.he ? ' ' + u.he : '')};
    if (o.plots.every(function (p) { return o.pd[p]; })) { rec['מצב'] = 'בוצע'; rec['בוצע'] = stamp(q.at); }
    fill(o.row, rec);
  });
}
function apiSprayClose(u, q) { // the manager closes an order that stopped in the middle: it stays in the history with the sprayed plots only
  need(u, 'm');
  locked(function () {
    var o = orders().filter(function (x) { return x.id === +q.id; })[0]; if (!o || o.state !== 'פתוח') return;
    var did = o.plots.filter(function (p) { return o.pd[p]; }), left = o.plots.filter(function (p) { return !o.pd[p]; });
    if (!did.length) throw new Error('עוד לא דווחה חלקה שבוצעה. אפשר לבטל את הריסוס.');
    var h = tab('הוראות').getDataRange().getValues()[0], old = tab('הוראות').getRange(o.row, h.indexOf('אישורים חריגים') + 1, 1, 1).getValues()[0][0];
    fill(o.row, {'חלקות': 'חלקות ' + did.join(', '), 'אישורים חריגים': [old, 'נסגר באמצע, לא רוססו חלקות ' + left.join(', ')].filter(String).join(', '), 'מצב': 'בוצע', 'בוצע': now()});
  });
}
// ---- the double check of a spray: the manager's photo of each product, the worker's photo of what was taken, water in the tank, and only then approval to mix
// בקרה: empty = the worker has not sent it yet, ממתין, אושר, נדחה
function goodPhoto(b) { return typeof b === 'string' && b.length > 800 && b.length < 450000 && b.slice(0, 4) === '/9j/' && /^[A-Za-z0-9+\/=]+$/.test(b); }
function keepPhoto(b, order, mat, by) { // a photo is one row in צילומים, cut into cells that start with "x:"
  var id = 'p' + Utilities.getUuid().replace(/-/g, '').slice(0, 16), c = [id, now(), order, mat, by];
  for (var i = 0; i < b.length; i += 45000) c.push('x:' + b.slice(i, i + 45000));
  tab('צילומים').appendRow(c); return id;
}
function apiPhoto(u, q) {
  if (u.role === 'w') need(u, 'm');
  var s = tab('צילומים'), n = s.getLastRow(); if (n < 2) return {b: ''};
  var ids = s.getRange(2, 1, n - 1, 1).getValues(); for (var i = 0; i < ids.length && ids[i][0] !== q.id; i++);
  if (i === ids.length) return {b: ''};
  return {b: s.getRange(i + 2, 6, 1, s.getLastColumn() - 5).getValues()[0].filter(String).map(function (x) { return String(x).slice(2); }).join('')};
}
function fill(row, rec) { var s = tab('הוראות'), h = s.getRange(1, 1, 1, s.getLastColumn()).getValues()[0]; for (var k in rec) s.getRange(row, h.indexOf(k) + 1).setValue(rec[k]); }
function apiSpray(u, q) {
  need(u, 'm');
  var it = q.items || [], ph = q.photos || [], old = {};
  orders().forEach(function (o) { o.pm.forEach(function (id) { old[id] = 1; }); });
  if (ph.length !== it.length || !ph.every(function (p) { return p && (p.id ? old[p.id] : goodPhoto(p.b)); })) throw new Error('חסרה תמונה של החומר.');
  managerSend(rules().code, q);
  locked(function () {
    var o = orders().reduce(function (a, b) { return !a || b.id > a.id ? b : a; }, null), rec = {};
    ph.forEach(function (p, i) { rec['תמונת מנהל' + (i ? ' 2' : '')] = p.id || keepPhoto(p.b, o.id, o.items[i].mat, 'מנהל'); });
    fill(o.row, rec);
  });
}
function apiSprayCheck(u, q) {
  need(u, 't');
  locked(function () {
    var o = orders().filter(function (x) { return x.id === +q.id; })[0], ph = q.photos || [];
    if (!o || o.state !== 'פתוח') throw new Error('הריסוס הזה כבר לא פתוח.');
    if (['אושר', 'ממתין', 'בשטח'].indexOf(o.chk) >= 0) return;
    if (!q.water) throw new Error('צריך לאשר שמילאת מים.');
    if (ph.length !== o.items.length || !ph.every(goodPhoto)) throw new Error('חסרה תמונה של החומר.');
    var rec = {'הערת מנהל': '', 'נשלח לאישור': now(), 'מי ביצע': u.n + (u.he ? ' ' + u.he : '')};
    ph.forEach(function (b, i) { rec['תמונת עובד' + (i ? ' 2' : '')] = keepPhoto(b, o.id, o.items[i].mat, u.n); });
    rec['בקרה'] = 'ממתין'; fill(o.row, rec);
  });
}
function apiSprayApprove(u, q) {
  need(u, 'm');
  locked(function () {
    var o = orders().filter(function (x) { return x.id === +q.id; })[0];
    if (!o || o.state !== 'פתוח' || o.chk !== 'ממתין') throw new Error('הריסוס הזה לא מחכה לאישור.');
    if (String(q.shots) !== String(o.pw)) throw new Error('העובד שלח תמונה חדשה. בדקו שוב.');
    if (!q.ok && !word(q.note, 120)) throw new Error('צריך לבחור מה לא בסדר.');
    fill(o.row, {'הערת מנהל': q.ok ? '' : word(q.note, 120), 'אושר': q.ok ? now() : '', 'בקרה': q.ok ? 'אושר' : 'נדחה'});
  });
}
function apiSprayCancel(u, q) { // also takes back one that was reported done by mistake. The row stays in the sheet, marked as cancelled
  need(u, 'm');
  locked(function () { var o = orders().filter(function (x) { return x.id === +q.id; })[0]; if (!o || o.state === 'בוטל') return;
    if (o.state === 'פתוח' && Object.keys(o.pd).length) throw new Error('כבר רוססו חלקות. סוגרים את הריסוס, לא מבטלים.');
    set('הוראות', o.row, 'מצב', 'בוטל'); });
}
var word = function (s, n) { return String(s || '').replace(/[\r\n\t]/g, ' ').trim().replace(/^[=+@-]+/, '').slice(0, n); };
function phone(s) { // kept as WhatsApp needs it, with the country code: 972501234567
  var d = String(s || '').replace(/\D/g, ''); if (!d) return '';
  d = d.replace(/^00/, ''); if (/^0/.test(d)) d = '972' + d.slice(1); else if (/^5\d{8}$/.test(d)) d = '972' + d;
  d = d.replace(/^9720/, '972');
  if (!/^\d{10,15}$/.test(d) || /^972/.test(d) && !/^9725\d{8}$/.test(d)) throw new Error('מספר הטלפון לא תקין. כותבים למשל 0501234567.');
  return d;
}
function apiWorker(u, q) { // add a worker, or change the one with this number
  need(u, 'm');
  locked(function () {
    var n = +q.n, name = word(q.he, 40), role = {w: 'כרם', t: 'טרקטור'}[q.role];
    if (!(n >= 1 && n <= 99999 && n % 1 === 0)) throw new Error('מספר העובד צריך להיות מספר שלם.');
    if (!name) throw new Error('חסר שם.'); if (!role) throw new Error('חסר תפקיד.');
    var p = people().filter(function (x) { return x.n === n; })[0];
    if (q.isNew && p) throw new Error('המספר ' + n + ' כבר שייך ל' + (p.he || 'עובד אחר') + '.');
    var tel = q.tel === undefined ? null : phone(q.tel);
    if (!p) put('עובדים', {'טלפון': tel || '', 'מספר': n, 'שם': name, 'שם בתאילנדית': word(q.th, 40), 'תפקיד': role, 'פעיל': 'כן'});
    else { set('עובדים', p.row, 'שם', name); set('עובדים', p.row, 'שם בתאילנדית', word(q.th, 40)); set('עובדים', p.row, 'תפקיד', role); if (tel !== null) set('עובדים', p.row, 'טלפון', tel); set('עובדים', p.row, 'פעיל', q.on === false ? 'לא' : 'כן'); }
  });
}
function apiType(u, q) {
  need(u, 'm');
  locked(function () {
    var name = word(q.he, 40), th = word(q.th, 60), r = rows('סוגי עבודה').filter(function (x) { return String(x['עבודה']).trim() === name; })[0];
    if (!name) throw new Error('חסר שם לעבודה.');
    if (q.isNew && r) throw new Error('העבודה הזאת כבר ברשימה.');
    if (!r) put('סוגי עבודה', {'עבודה': name, 'בתאילנדית': th, 'פעיל': 'כן', 'סוג': q.kind === 'm' ? 'מיכון' : 'כרם'});
    else { set('סוגי עבודה', r.row, 'בתאילנדית', th); set('סוגי עבודה', r.row, 'פעיל', q.on === false ? 'לא' : 'כן'); }
  });
}
