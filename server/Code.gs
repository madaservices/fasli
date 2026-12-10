/**
 * فصلي التفاعلي — الخادم (عدة فصول)
 * @OnlyCurrentDoc
 */
const ADMIN_KEY = String(PropertiesService.getScriptProperties().getProperty('ADMIN_KEY') || ''); // رمز الإدارة محفوظ في «خصائص النص البرمجي»، مو في الكود
const MAX_TRIES = 10, LOCK_SEC = 300;   // ١٠ محاولات ثم قفل ٥ دقائق
const CLASS_MAX = 60;                   // حد المحاولات الخاطئة للفصل كامل
const ALERT_AT = 15;                    // تنبيه المعلمة إذا تجاوزت المحاولات الخاطئة هذا العدد خلال ساعة

// ===== الأوراق =====
const SH = {
  cls: ['الفصول', ['المعرف','الفصل','المادة','المعلمة','رمز المعلمة','مفعل','الأسبوع','رقم الأسبوع','الثيم','السبورة','آخر نشر','المواد','إخفاء الخانات','تاريخ الإنشاء']],
  stu: ['طالبات الفصول', ['الفصل','الاسم','الرمز','البطاقة','المعرف']],
  wk:  ['أسابيع الفصول', ['الفصل','الأسبوع','البيانات']],
  ms:  ['إتقان الفصول', ['الفصل','المعرف','الرصد']]
};
function sheet(k) {
  const ss = SpreadsheetApp.getActive(), [name, head] = SH[k]; let s = ss.getSheetByName(name);
  if (!s) { s = ss.insertSheet(name); s.getRange(1,1,1,head.length).setValues([head]).setFontWeight('bold'); s.setRightToLeft(true); s.setFrozenRows(1); }
  return s;
}
const out = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
const rnd = (n, abc) => { let s = ''; for (let i = 0; i < n; i++) s += abc[Math.floor(Math.random() * abc.length)]; return s; };
const newId = () => Utilities.getUuid().slice(0, 8);
const newKey = () => rnd(8, '23456789');
function rows(k) { const s = sheet(k), n = s.getLastRow() - 1; return n > 0 ? s.getRange(2, 1, n, SH[k][1].length).getValues() : []; }

// ===== الفصل =====
const CF = ['id','cls','subject','teacher','key','active','week','weekIdx','theme','board','pub','subjects','hideBars','created'];
function getClass(cid) {
  const v = rows('cls');
  for (let i = 0; i < v.length; i++) if (String(v[i][0]) === String(cid)) { const o = {row: i + 2}; CF.forEach((f, j) => o[f] = v[i][j]); return o; }
  return null;
}
function setClass(c, patch) { const s = sheet('cls'); Object.keys(patch).forEach(f => { const j = CF.indexOf(f); if (j >= 0) { s.getRange(c.row, j + 1).setValue(f === 'key' || f === 'pub' ? "'" + patch[f] : patch[f]); c[f] = patch[f]; } }); }
const isOn = v => v === true || v === 'TRUE' || v === 'نعم';
const fmt = (v, p) => v instanceof Date ? Utilities.formatDate(v, 'Asia/Riyadh', p || 'yyyy-MM-dd HH:mm') : v;
function students(cid) {
  const v = rows('stu'), o = [];
  v.forEach((r, k) => { if (String(r[0]) === String(cid)) o.push({row: k + 2, n: String(r[1]), code: String(r[2]).replace(/^'/,''), card: r[3], id: String(r[4])}); });
  return o;
}
// الأسماء العامة: الاسم الأول بس، ولو تكرر يضاف أول حرف من الاسم الثاني
function shortNames(L) {
  const w = L.map(s => String(s.n).trim().split(/\s+/)), first = w.map(x => x[0] || ''), cnt = {};
  first.forEach(f => cnt[f] = (cnt[f] || 0) + 1);
  const o = w.map((x, i) => cnt[first[i]] > 1 && x[1] ? first[i] + ' ' + x[1].charAt(0) : first[i]), c2 = {};
  o.forEach(n => c2[n] = (c2[n] || 0) + 1);
  const seen = {};
  return o.map(n => { if (c2[n] < 2) return n; seen[n] = (seen[n] || 0) + 1; return n + ' ' + seen[n]; });
}
function pub(c, full) {
  let board = {}; try { board = JSON.parse(c.board || '{}'); } catch (e) {}
  const L = students(c.id);
  return { cls: c.cls, subject: c.subject, teacher: c.teacher, week: c.week, theme: c.theme || 'pink', board: board, pub: fmt(c.pub), names: full ? L.map(s => s.n) : shortNames(L), ids: L.map(s => s.id) };
}
function allCodes() { return rows('stu').map(r => String(r[2]).replace(/^'/,'')); }
function newCode(used) { let c; do { c = String(100000 + Math.floor(Math.random() * 900000)); } while (used.indexOf(c) >= 0); used.push(c); return c; }

function doGet(e) {
  const cid = String((e && e.parameter && (e.parameter.cls || e.parameter.c)) || 'demo'), cache = CacheService.getScriptCache();
  let j = cache.get('pub2_' + cid);
  if (!j) { const c = getClass(cid); if (!c || !isOn(c.active)) return out({ok:false, err:'noclass'}); j = JSON.stringify(pub(c)); cache.put('pub2_' + cid, j, 60); }
  return ContentService.createTextOutput(j).setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  let q; try { q = JSON.parse(e.postData.contents); } catch (x) { return out({ok:false, err:'bad'}); }
  const cache = CacheService.getScriptCache();
  if (q.admin !== undefined) return admin(q, cache);
  const cid = String(q.c || 'demo');

  if (q.a === 'card') {
    const id = String(q.id), k = 'f' + id, f = Number(cache.get(k) || 0), g = Number(cache.get('fall_' + cid) || 0);
    if (f >= MAX_TRIES || g >= CLASS_MAX) return out({ok:false, err:'locked'});
    const s = students(cid).filter(x => x.id === id)[0];
    if (!s || String(q.code) !== s.code) {
      const h = Number(cache.get('fhr_' + cid) || 0);
      cache.putAll({[k]: String(f + 1), ['fall_' + cid]: String(g + 1)}, LOCK_SEC);
      cache.put('fhr_' + cid, String(h + 1), 3600);
      return out({ok:false, err:'wrong', left: MAX_TRIES - f - 1});
    }
    cache.remove(k);
    if (!s.card) return out({ok:false, err:'empty', name: s.n});
    return out({ok:true, card: JSON.parse(s.card), name: s.n});
  }

  // ===== المعلمة =====
  const tk = 'tf_' + cid, tf = Number(cache.get(tk) || 0);
  if (tf >= 10) return out({ok:false, err:'locked'});
  const c = getClass(cid);
  if (!c || !isOn(c.active)) return out({ok:false, err:'noclass'});
  if (String(q.key) !== String(c.key).replace(/^'/,'')) { cache.put(tk, String(tf + 1), LOCK_SEC); return out({ok:false, err:'wrong'}); }
  const drop = () => cache.removeAll(['pub_' + cid, 'pub2_' + cid]);
  if (q.a === 'tsecurity') return out(Object.assign({ok:true}, security(cid, cache)));
  if (q.a === 'tunlock') {
    cache.removeAll(students(cid).map(s => 'f' + s.id).concat(['fall_' + cid, 'fhr_' + cid]));
    return out({ok:true});
  }
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    if (q.a === 'tget') {
      const weeks = {}; rows('wk').forEach(r => { if (String(r[0]) === cid) { try { weeks[r[1]] = JSON.parse(r[2]); } catch (x) {} } });
      const m = {}; rows('ms').forEach(r => { if (String(r[0]) === cid) { try { m[String(r[1])] = JSON.parse(r[2]); } catch (x) {} } });
      let subjects = []; try { subjects = JSON.parse(c.subjects || '[]'); } catch (x) {}
      const L = students(cid);
      return out(Object.assign({ok:true, pub: pub(c, true), codes: L.map(s => s.code), ids: L.map(s => s.id), weeks: weeks, weekIdx: (c.weekIdx === '' ? 4 : Number(c.weekIdx)), subjects: subjects, hideBars: isOn(c.hideBars), mastery: m}, security(cid, cache, L)));
    }
    if (q.a === 'tsave') { saveWeek(cid, q.week, q.data); if (q.weekIdx !== undefined) setClass(c, {weekIdx: q.weekIdx}); return out({ok:true}); }
    if (q.a === 'tpublish') {
      saveWeek(cid, q.week, q.data);
      const s = sheet('stu'); students(cid).forEach(x => s.getRange(x.row, 4).setValue(q.cards && q.cards[x.id] ? JSON.stringify(q.cards[x.id]) : ''));
      const t = Utilities.formatDate(new Date(), 'Asia/Riyadh', 'yyyy-MM-dd HH:mm');
      setClass(c, {weekIdx: q.weekIdx, week: q.weekName, theme: q.theme || 'pink', board: JSON.stringify(q.board || {}), pub: t}); drop();
      return out({ok:true, at: t});
    }
    if (q.a === 'tboard') { setClass(c, {board: JSON.stringify(q.board || {}), theme: q.theme || 'pink'}); drop(); return out({ok:true}); }
    if (q.a === 'tsubjects') { setClass(c, {subjects: JSON.stringify(q.subjects || []), hideBars: !!q.hideBars}); return out({ok:true}); }
    if (q.a === 'tmastery') {
      const s = sheet('ms'), v = rows('ms'), at = {};
      v.forEach((r, i) => { if (String(r[0]) === cid) at[String(r[1])] = i + 2; });
      Object.keys(q.data || {}).forEach(id => { const j = JSON.stringify(q.data[id]); if (at[id]) s.getRange(at[id], 3).setValue(j); else { s.appendRow([cid, id, j]); at[id] = s.getLastRow(); } });
      return out({ok:true});
    }
    if (q.a === 'tcode') {
      const L = students(cid), x = L.filter(y => y.id === String(q.id))[0]; if (!x) return out({ok:false, err:'notfound'});
      const code = newCode(allCodes()); sheet('stu').getRange(x.row, 3).setValue("'" + code); cache.remove('f' + x.id); return out({ok:true, code: code});
    }
    if (q.a === 'tstudent') {
      const s = sheet('stu'), name = String(q.name || '').trim().slice(0, 40);
      if (q.op === 'add') { if (!name) return out({ok:false, err:'name'}); s.appendRow([cid, name, "'" + newCode(allCodes()), '', newId()]); }
      else if (q.op === 'addmany') {
        const used = allCodes(), list = (q.names || []).map(n => String(n).trim().slice(0, 40)).filter(Boolean).slice(0, 80);
        if (!list.length) return out({ok:false, err:'name'});
        s.getRange(s.getLastRow() + 1, 1, list.length, 5).setValues(list.map(n => [cid, n, "'" + newCode(used), '', newId()]));
      } else {
        const x = students(cid).filter(y => y.id === String(q.id))[0]; if (!x) return out({ok:false, err:'notfound'});
        if (q.op === 'rename') { if (!name) return out({ok:false, err:'name'}); s.getRange(x.row, 2).setValue(name); }
        else if (q.op === 'delete') s.deleteRow(x.row);
      }
      drop(); const N = students(cid);
      return out({ok:true, names: N.map(y => y.n), ids: N.map(y => y.id), codes: N.map(y => y.code)});
    }
    if (q.a === 'tinfo') { // إعدادات الفصل من المعلمة
      const p = {}; ['cls','subject','teacher'].forEach(f => { if (q[f] !== undefined) p[f] = String(q[f]).trim().slice(0, 40); }); setClass(c, p); drop(); return out({ok:true});
    }
    return out({ok:false, err:'unknown'});
  } finally { lock.releaseLock(); }
}
// حالة الحماية للمعلمة: المحاولات الخاطئة خلال الساعة، وهل الفصل مقفول، والبطاقات المقفولة
function security(cid, cache, L) {
  L = L || students(cid);
  const keys = L.map(s => 'f' + s.id), got = cache.getAll(keys.concat(['fall_' + cid, 'fhr_' + cid]));
  return {
    fails: Number(got['fhr_' + cid] || 0),
    alertAt: ALERT_AT,
    classLocked: Number(got['fall_' + cid] || 0) >= CLASS_MAX,
    lockedIds: L.filter(s => Number(got['f' + s.id] || 0) >= MAX_TRIES).map(s => s.id)
  };
}
function saveWeek(cid, week, data) {
  const s = sheet('wk'), v = rows('wk'), j = JSON.stringify(data || {});
  for (let i = 0; i < v.length; i++) if (String(v[i][0]) === cid && String(v[i][1]) === String(week)) { s.getRange(i + 2, 3).setValue(j); return; }
  s.appendRow([cid, String(week), j]);
}

// ===== الإدارة =====
function admin(q, cache) {
  const af = Number(cache.get('af') || 0);
  if (af >= 10) return out({ok:false, err:'locked'});
  if (!ADMIN_KEY || String(q.admin) !== ADMIN_KEY) { cache.put('af', String(af + 1), LOCK_SEC); return out({ok:false, err:'wrong'}); }
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    if (q.a === 'alist') {
      const cnt = {}; rows('stu').forEach(r => cnt[r[0]] = (cnt[r[0]] || 0) + 1);
      return out({ok:true, classes: rows('cls').map(r => { const o = {}; CF.forEach((f, j) => o[f] = r[j]); o.key = String(o.key).replace(/^'/,''); o.pub = fmt(o.pub); o.created = fmt(o.created, 'yyyy-MM-dd'); o.active = isOn(o.active); o.count = cnt[o.id] || 0; delete o.board; delete o.subjects; return o; })});
    }
    if (q.a === 'acreate') {
      let id; const have = rows('cls').map(r => String(r[0])); do { id = rnd(6, 'abcdefghjkmnpqrstuvwxyz23456789'); } while (have.indexOf(id) >= 0);
      const key = newKey(), t = Utilities.formatDate(new Date(), 'Asia/Riyadh', 'yyyy-MM-dd');
      sheet('cls').appendRow([id, String(q.cls || '').slice(0, 20), String(q.subject || '').slice(0, 30), String(q.teacher || '').slice(0, 40), "'" + key, true, 'الأسبوع الأول', 0, 'pink', JSON.stringify({t: 'أهلًا بكنّ في فصلنا 🌸', m: ''}), '', '[]', false, "'" + t]);
      return out({ok:true, id: id, key: key});
    }
    const c = getClass(q.id); if (!c) return out({ok:false, err:'notfound'});
    if (q.a === 'aupdate') { const p = {}; ['cls','subject','teacher'].forEach(f => { if (q[f] !== undefined) p[f] = String(q[f]).trim().slice(0, 40); }); if (q.active !== undefined) p.active = !!q.active; setClass(c, p); cache.removeAll(['pub_' + c.id, 'pub2_' + c.id]); return out({ok:true}); }
    if (q.a === 'akey') { const key = newKey(); setClass(c, {key: key}); cache.remove('tf_' + c.id); return out({ok:true, key: key}); }
    if (q.a === 'adelete') {
      ['stu','wk','ms'].forEach(k => { const s = sheet(k), v = rows(k); for (let i = v.length - 1; i >= 0; i--) if (String(v[i][0]) === c.id) s.deleteRow(i + 2); });
      sheet('cls').deleteRow(c.row); cache.removeAll(['pub_' + c.id, 'pub2_' + c.id]); return out({ok:true});
    }
    return out({ok:false, err:'unknown'});
  } finally { lock.releaseLock(); }
}

// ===== نقل الفصل القديم (مرة وحدة) =====
function migrate() {
  const ss = SpreadsheetApp.getActive();
  if (getClass('demo')) return 'موجود مسبقًا';
  const cfgS = ss.getSheetByName('الإعدادات'), cfg = {};
  if (cfgS) cfgS.getDataRange().getValues().slice(1).forEach(r => cfg[r[0]] = r[1]);
  sheet('cls').appendRow(['demo', cfg['الفصل'] || '٢/٣', cfg['المادة'] || '', cfg['المعلمة'] || '', "'22459333", true, cfg['الأسبوع'] || '', cfg['رقم الأسبوع'] === undefined ? 4 : cfg['رقم الأسبوع'], cfg['الثيم'] || 'pink', cfg['السبورة'] || '{}', cfg['آخر نشر'] || '', cfg['المواد'] || '[]', isOn(cfg['إخفاء الخانات']), Utilities.formatDate(new Date(), 'Asia/Riyadh', 'yyyy-MM-dd')]);
  const old = ss.getSheetByName('الطالبات');
  if (old && old.getLastRow() > 1) { const v = old.getRange(2, 1, old.getLastRow() - 1, 4).getValues(); sheet('stu').getRange(2, 1, v.length, 5).setValues(v.map(r => ['demo', r[0], "'" + String(r[1]).replace(/^'/,''), r[2], r[3] || newId()])); }
  const ow = ss.getSheetByName('الأسابيع');
  if (ow && ow.getLastRow() > 1) { const v = ow.getRange(2, 1, ow.getLastRow() - 1, 2).getValues(); sheet('wk').getRange(2, 1, v.length, 3).setValues(v.map(r => ['demo', String(r[0]), r[1]])); }
  const om = ss.getSheetByName('الإتقان');
  if (om && om.getLastRow() > 1) { const v = om.getRange(2, 1, om.getLastRow() - 1, 2).getValues(); sheet('ms').getRange(2, 1, v.length, 3).setValues(v.map(r => ['demo', String(r[0]), r[1]])); }
  return 'تم النقل';
}
