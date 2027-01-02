// Enbika: öğrenci girişi ve çalışma kaydı (Google Sheet > Uzantılar > Apps Script).
// Öğrenci adları, şifreler ve öğretmen kodu yalnız bu tabloda durur; bu dosyaya hiçbirini yazmayın.
// - Öğrenci listesi: başlıklarında "First Name" ve "Access Code" olan sayfa (ZipGrade'in students.csv dosyası, olduğu gibi).
// - Settings: öğretmen kodu. Log: oyunun gönderdiği kayıtlar. İkisini kurulum() açar.
// - Class themes: her sınıfın okulda işlediği tema. Teacher page'den seçilir.
// - Teachers ve Class lists: oyundaki Teacher page'den eklenen öğretmenler ve onların öğrencileri. Kodları betik verir, elle değiştirmeyin.
const LOG = "Log", SETTINGS = "Settings", TEACHERS = "Teachers", LISTS = "Class lists", PATH = "Class themes", MIN = 8;   // MIN: öğretmen kodunun en az uzunluğu
const HEAD = ["Date", "Class", "Student", "ID", "Mode", "Unit", "Part", "Score", "Right", "Wrong", "Blank", "Seconds", "Work", "Chunk", "Answers"];

// Bir kez elle çalıştırılır; öğrenci listesi değişince denetim için yeniden çalıştırılabilir.
function kurulum() {
  const book = SpreadsheetApp.getActiveSpreadsheet();
  log_();
  if (!book.getSheetByName(SETTINGS)) {
    const s = book.insertSheet(SETTINGS, book.getSheets().length);
    s.getRange(1, 1, 1, 2).setNumberFormat("@");
    s.appendRow(["Teacher code", newCode_()]);
    s.appendRow(["Kodu değiştirebilirsiniz. En az " + MIN + " harf ya da rakam olsun. Öğrencilere vermeyin.", ""]);
  }
  const list = students_(), bad = problems_(list);
  console.log(list.length ? "HAZIR: " + list.length + " öğrenci bulundu." : "ÖĞRENCİ LİSTESİ BULUNAMADI. students.csv dosyasını bu tabloya aktarın, sonra kurulum'u yeniden çalıştırın.");
  bad.forEach(x => console.log("DİKKAT: " + x));
  console.log("Öğretmen kodunuz tablodaki \"" + SETTINGS + "\" sayfasında.");
}

function newCode_() {
  const abc = "ABCDEFGHJKMNPQRSTUVWXYZ23456789";
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.getUuid() + Utilities.getUuid())
    .slice(0, 10).map(b => abc[(b + 256) % abc.length]).join("");
}

function log_() {
  const book = SpreadsheetApp.getActiveSpreadsheet();
  let s = book.getSheetByName(LOG);
  if (!s) { s = book.insertSheet(LOG, book.getSheets().length); s.appendRow(HEAD); s.setFrozenRows(1); }
  return s;
}

const locked_ = f => { const k = LockService.getScriptLock(); k.waitLock(20000); try { const x = f(); SpreadsheetApp.flush(); return x; } finally { k.releaseLock(); } };
const clean_ = v => String(v === null || v === undefined ? "" : v).trim();
const heads_ = s => s.getLastColumn() ? s.getRange(1, 1, 1, s.getLastColumn()).getValues()[0].map(x => clean_(x).replace(/^\uFEFF/, "").toLowerCase()) : [];
const isList_ = h => h.indexOf("access code") >= 0 && h.indexOf("first name") >= 0;

function students_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets().find(s => isList_(heads_(s)));
  if (!sheet || sheet.getLastRow() < 2) return [];
  const h = heads_(sheet), at = n => h.indexOf(n);
  const cls = at("classes") >= 0 ? at("classes") : at("class");
  return sheet.getRange(2, 1, sheet.getLastRow() - 1, h.length).getValues().map((r, i) => {
    const get = k => k < 0 ? "" : clean_(r[k]);
    const name = (get(at("first name")) + " " + get(at("last name"))).trim().replace(/\s+/g, " "), c = get(cls);
    // the ID stays the same when a code changes, so the student keeps the old results
    return { row: i + 2, id: "S" + (get(at("zipgrade id")) || get(at("external id")) || c + "/" + name), name: name, cls: c, code: get(at("access code")) };
  }).filter(s => s.name);
}

function problems_(list) {
  const out = [], codes = {}, ids = {};
  list.forEach(s => {
    if (!s.code) out.push(s.row + ". satır: şifre boş.");
    else if (/E\+?\d/.test(s.code) && Number(s.code) > 1e9) out.push(s.row + ". satır: şifre sayıya dönüşmüş görünüyor.");
    else if (codes[s.code]) out.push(s.row + ". ve " + codes[s.code] + ". satır: aynı şifre, ikisi de giremez.");
    if (ids[s.id]) out.push(s.row + ". ve " + ids[s.id] + ". satır: aynı ZipGrade ID, kayıtları karışır.");
    codes[s.code] = codes[s.code] || s.row; ids[s.id] = s.row;
  });
  return out;
}

// Exact code first. Small/capital letters are forgiven only if one student fits.
function find_(list, code) {
  const c = clean_(code); if (!c) return null;
  const same = list.filter(s => s.code === c);
  if (same.length) return same.length === 1 ? same[0] : null;
  const near = list.filter(s => s.code.toLowerCase() === c.toLowerCase());
  return near.length === 1 ? near[0] : null;
}

// The first teacher is the owner of the sheet (id ""): the code is in Settings, the students are in the ZipGrade list.
function teachers_() {
  const book = SpreadsheetApp.getActiveSpreadsheet(), a = book.getSheetByName(SETTINGS), b = book.getSheetByName(TEACHERS), n = b ? b.getLastRow() - 1 : 0;
  const list = [{ id: "", name: "Teacher", code: a ? clean_(a.getRange(1, 2).getValue()).toLowerCase() : "" }];
  if (n > 0) b.getRange(2, 1, n, 3).getValues().forEach((r, i) => { if (clean_(r[0]) && clean_(r[2])) list.push({ row: i + 2, id: clean_(r[2]), name: clean_(r[0]).slice(0, 40), code: clean_(r[1]).toLowerCase() }); });
  return list.filter(t => t.code.length >= MIN);
}
// Only the owner: op list, add (name), code (id; the old code stops working), del (id; with all students and results). The answer is the whole list with the codes.
function staff_(t, r) {
  if (t.id) return { error: "owner" };
  const book = SpreadsheetApp.getActiveSpreadsheet();
  const e = r.op && r.op !== "list" ? locked_(() => {
    let s = book.getSheetByName(TEACHERS);
    if (r.op === "add") {
      const name = clean_(r.name).replace(/[^\p{L}\p{M}\d .'’-]/gu, " ").replace(/\s+/g, " ").replace(/^[^\p{L}]+/u, "").slice(0, 40), low = x => x.toLocaleLowerCase("tr");
      if (!name) return "data";
      if (teachers_().some(x => low(x.name) === low(name))) return "same";
      if (!s) { s = book.insertSheet(TEACHERS, book.getSheets().length); s.appendRow(["Teacher", "Code", "ID"]); s.setFrozenRows(1); }
      const at = s.getLastRow() + 1;
      if (at > s.getMaxRows()) s.insertRowsAfter(s.getMaxRows(), 50);
      s.getRange(at, 1, 1, 3).setNumberFormat("@").setValues([[name, newCode_(), "K" + newCode_()]]);
      return "";
    }
    const x = teachers_().find(y => y.id && y.id === clean_(r.id));
    if (!x) return "data";
    if (r.op === "code") { s.getRange(x.row, 2).setNumberFormat("@").setValue(newCode_()); return ""; }
    if (r.op === "del") { forget_(added_().filter(y => y.tid === x.id)); s.getRange(x.row, 1, 1, 3).clearContent(); return ""; }
    return "data";
  }) : "";
  if (e) return { error: e };
  const all = added_();
  return { ok: true, teachers: teachers_().filter(x => x.id).map(x => [x.id, x.name, x.code.toUpperCase(), all.filter(y => y.tid === x.id).length]) };
}
const teacher_ = code => { const c = clean_(code).toLowerCase(); return teachers_().find(t => t.code === c) || null; };

// ---- CLASS LISTS of the other teachers. One row per student: teacher id, class, short name, code, student id.
function added_() {
  const s = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(LISTS), n = s ? s.getLastRow() - 1 : 0;
  if (n < 1) return [];
  return s.getRange(2, 1, n, 5).getValues().map((r, i) => ({ row: i + 2, tid: clean_(r[0]), cls: clean_(r[1]), name: clean_(r[2]), code: clean_(r[3]), id: clean_(r[4]) })).filter(x => x.id && x.tid);
}
// the students of one teacher, and everybody who can sign in now (students of a deleted teacher cannot)
const mine_ = t => t.id ? added_().filter(s => s.tid === t.id) : students_();
function everybody_() {
  const ids = teachers_().map(t => t.id);
  return students_().map(s => { s.tid = ""; return s; }).concat(added_().filter(s => ids.indexOf(s.tid) >= 0));
}
// Full names are not kept: the last word becomes its first letter ("Ada Yılmaz" > "Ada Y."). "Ada Yı." stays, for two students with the same short name.
function short_(v) {
  const w = clean_(v).replace(/[^\p{L}\p{M}\d .'’-]/gu, " ").split(/\s+/).map(x => x.replace(/^[^\p{L}]+/u, "")).filter(Boolean);
  if (w.length > 1 && !/^\p{L}{1,3}\.$/u.test(w[w.length - 1])) w.push(Array.from(w.pop())[0] + ".");
  return w.join(" ").slice(0, 30);
}
// No vowels: no words, no dates and no numbers can come out. Every code is new in all lists.
function studentCode_(used) {
  const abc = "BCDFGHJKMNPQRTVWXY23479";
  for (;;) {
    const b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.getUuid() + Utilities.getUuid()).map(x => (x + 256) % 256).filter(x => x < 253);
    const c = b.slice(0, 6).map(x => abc[x % 23]).join("");
    if (c.length === 6 && /[A-Z]/.test(c[0]) && !used[c.toLowerCase()]) { used[c.toLowerCase()] = 1; return c; }
  }
}
// op: list, add (cls, names), name (id, name), code (id: a new code, the results stay), del (ids). The answer is always the whole list of this teacher.
function classes_(t, r) {
  if (!t.id) return { error: "owner" };   // the owner's list is the ZipGrade page
  const out = { ok: true };
  if (r.op && r.op !== "list") {
    const e = locked_(() => change_(t, r, out));
    if (e) return { error: e };
  }
  out.students = added_().filter(s => s.tid === t.id).map(s => [s.id, s.name, s.cls, s.code]);
  return out;
}
function change_(t, r, out) {
  const all = added_(), own = all.filter(s => s.tid === t.id), low = x => x.toLocaleLowerCase("tr");
  if (r.op === "add") {
    const cls = clean_(r.cls).toLocaleUpperCase("tr");
    if (!/^\d{1,2}\p{L}{0,8}$/u.test(cls) || !Array.isArray(r.names)) return "data";
    const here = {}, used = {}, rows = []; out.skipped = [];
    own.forEach(s => { if (s.cls === cls) here[low(s.name)] = 1; });
    all.concat(students_()).forEach(s => { used[s.code.toLowerCase()] = 1; });
    r.names.slice(0, 60).map(short_).filter(Boolean).forEach(n => {
      if (here[low(n)]) { out.skipped.push(n); return; }
      here[low(n)] = 1; rows.push([t.id, cls, n, studentCode_(used), "E" + Utilities.getUuid().replace(/-/g, "").slice(0, 16)]);
    });
    if (own.length + rows.length > 300) return "full";
    out.added = rows.length;
    if (rows.length) {
      const book = SpreadsheetApp.getActiveSpreadsheet();
      let s = book.getSheetByName(LISTS);
      if (!s) { s = book.insertSheet(LISTS, book.getSheets().length); s.appendRow(["Teacher ID", "Class", "Student", "Code", "ID"]); s.setFrozenRows(1); }
      const at = s.getLastRow() + 1;
      if (at + rows.length > s.getMaxRows()) s.insertRowsAfter(s.getMaxRows(), rows.length + 50);
      s.getRange(at, 1, rows.length, 5).setNumberFormat("@").setValues(rows);
    }
    return "";
  }
  if (r.op === "name") {
    const s = own.find(x => x.id === r.id), n = short_(r.name);
    if (!s || !n) return "data";
    if (own.some(x => x !== s && x.cls === s.cls && low(x.name) === low(n))) return "same";
    SpreadsheetApp.getActiveSpreadsheet().getSheetByName(LISTS).getRange(s.row, 3).setValue(n);
    return "";
  }
  if (r.op === "code") {
    const s = own.find(x => x.id === r.id), used = {};
    if (!s) return "data";
    all.concat(students_()).forEach(x => { used[x.code.toLowerCase()] = 1; });
    SpreadsheetApp.getActiveSpreadsheet().getSheetByName(LISTS).getRange(s.row, 4).setNumberFormat("@").setValue(studentCode_(used));
    return "";
  }
  if (r.op === "del") {
    const ids = Array.isArray(r.ids) ? r.ids : [], l = own.filter(s => ids.indexOf(s.id) >= 0);
    forget_(l); out.deleted = l.length;
    return "";
  }
  return "data";
}
// Deletes students and all their results. Rows are emptied, not removed: a result that arrives at the same moment is never lost or moved.
function forget_(list) {
  if (!list.length) return;
  const ids = {}, log = log_(), a = []; list.forEach(s => { ids[s.id] = 1; });
  SpreadsheetApp.getActiveSpreadsheet().getSheetByName(LISTS).getRangeList(list.map(s => "A" + s.row + ":E" + s.row)).clearContent();
  let from = 0;
  rows_(4).concat([["", "", "", ""]]).forEach((r, i) => {
    const hit = !!ids[r[3]];
    if (hit && !from) from = i + 2;
    if (!hit && from) { a.push("A" + from + ":O" + (i + 1)); from = 0; }
  });
  for (let i = 0; i < a.length; i += 500) log.getRangeList(a.slice(i, i + 500)).clearContent();
}

const json_ = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
const safe_ = (v, n) => clean_(v).slice(0, n || 200).replace(/^[=+\-@]/, "'$&");
const num_ = (v, max) => Math.min(max, Math.max(0, Math.round(Number(v) || 0)));

function doPost(e) {
  const r = JSON.parse(e.postData.contents);
  if (!r.a) return ContentService.createTextOutput("ok");   // a page from before the student codes: nothing is saved
  if (r.a === "place") return json_(place_(r));
  if (r.a === "report" || r.a === "answers" || r.a === "topics" || r.a === "classes" || r.a === "teachers" || r.a === "path") {
    const t = teacher_(r.code);
    if (!t) { Utilities.sleep(1000); return json_({ error: "code" }); }
    return json_(r.a === "report" ? report_(t) : r.a === "answers" ? answers_(t, clean_(r.id)) : r.a === "topics" ? topics_(t, r) : r.a === "path" ? setPath_(t, r) : r.a === "classes" ? classes_(t, r) : staff_(t, r));
  }
  if (r.a === "login") {
    const t = teacher_(r.code);
    if (t) return json_({ ok: true, role: "teacher", name: t.name, key: placeKey_(t), tid: t.id });
  }
  const list = everybody_();
  if (r.a === "login") {
    if (!list.length) return json_({ error: "setup" });
    const s = find_(list, r.code);
    if (s) return json_({ ok: true, role: "student", name: s.name, cls: s.cls, now: path_(s.tid)[s.cls] || "" });
    Utilities.sleep(1000);   // makes guessing slow
    return json_({ error: "code" });
  }
  if (r.a === "log" || r.a === "top" || r.a === "mine") {
    if (!list.length) return json_({ error: "setup" });
    const s = find_(list, r.code);
    if (!s) return json_({ error: "code" });
    if (r.a === "mine") { const all = rows_(14); return json_({ ok: true, name: s.name, cls: s.cls, now: path_(s.tid)[s.cls] || "", rows: work_([s], all), answers: given_(s.id, all) }); }   // a student sees only the own results
    return r.a === "log" ? save_(s, r) : json_(top_(list.filter(x => x.tid === s.tid), s, clean_(r.unit)));
  }
  return json_({ error: "action" });
}

function save_(s, r) {
  const now = Date.now(), at = Number(r.at), when = at > now - 60 * 864e5 && at < now ? at : now;   // results made without internet arrive later
  let a = Array.isArray(r.answers) ? r.answers.slice(0, 200) : [], text = JSON.stringify(a);
  while (text.length > 45000) { a = a.slice(0, -5); text = JSON.stringify(a); }   // one cell holds 50,000 letters
  const done = typeof r.score === "number";
  log_().appendRow([new Date(when), safe_(s.cls), safe_(s.name), safe_(s.id), safe_(r.mode, 20), safe_(r.unit), safe_(r.part), done ? num_(r.score, 9999) : "",
    num_(r.right, 999), num_(r.wrong, 999), num_(r.blank, 999), num_(r.secs, 36000), safe_(r.work, 40), safe_(r.chunk, 40), text]);
  return json_({ ok: true });
}

// Where every class is in the book: one row per teacher, the owner in the first. The key comes from the teacher code (a new code gives a new key) and opens nothing but this one cell.
const placeKey_ = t => Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, "book place/" + t.code).map(b => ((b + 256) % 256).toString(16).padStart(2, "0")).join("").slice(0, 32);
function place_(r) {
  const key = clean_(r.key), t = key.length === 32 && teachers_().find(x => placeKey_(x) === key);
  if (!t) { Utilities.sleep(1000); return { error: "code" }; }
  const book = SpreadsheetApp.getActiveSpreadsheet();
  const cell = make => {
    let s = book.getSheetByName("Book");
    if (!s) { if (!make) return null; s = book.insertSheet("Book", book.getSheets().length); s.appendRow(["Place in the book (please do not change)", ""]); }
    if (!t.id) return s.getRange(1, 2);
    let n = s.getRange(1, 1, s.getLastRow(), 1).getValues().findIndex(x => clean_(x[0]) === t.id) + 1;
    if (!n) { if (!make) return null; s.appendRow([t.id, ""]); n = s.getLastRow(); }
    return s.getRange(n, 2);
  };
  if (r.data) {
    const d = JSON.stringify(r.data);
    if (d.length > 45000 || !Array.isArray(r.data.classes)) return { error: "data" };
    locked_(() => cell(true).setValue(d));
    return { ok: true };
  }
  const c = cell(false); let d = null; try { d = JSON.parse(c.getValue()); } catch (e) {}
  return { ok: true, data: d };
}

// The theme that every class has at school now ({"6A": "T4"}): the students' path in the game begins there. One row per class; the teacher chooses on the Teacher page.
function path_(tid) {
  const s = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(PATH), n = s ? s.getLastRow() - 1 : 0, out = {};
  if (n > 0) s.getRange(2, 1, n, 3).getValues().forEach(r => { if (clean_(r[0]) === (tid || "-") && clean_(r[2])) out[clean_(r[1])] = clean_(r[2]); });
  return out;
}
function setPath_(t, r) {
  const cls = clean_(r.cls), unit = clean_(r.unit), tid = t.id || "-";
  if (!/^((G5)?T[1-8]|G8U[1-9]|G4U([1-9]|10))?$/.test(unit) || !cls || !mine_(t).some(s => s.cls === cls)) return { error: "data" };
  locked_(() => {
    const book = SpreadsheetApp.getActiveSpreadsheet();
    let s = book.getSheetByName(PATH);
    if (!s) { s = book.insertSheet(PATH, book.getSheets().length); s.appendRow(["Teacher ID", "Class", "Theme"]); s.setFrozenRows(1); }
    const last = s.getLastRow(), at = last > 1 ? s.getRange(2, 1, last - 1, 2).getValues().findIndex(x => clean_(x[0]) === tid && clean_(x[1]) === cls) : -1;
    const row = at < 0 ? last + 1 : at + 2;
    if (row > s.getMaxRows()) s.insertRowsAfter(s.getMaxRows(), 50);
    s.getRange(row, 1, 1, 3).setNumberFormat("@").setValues([[tid, safe_(cls), unit]]);
  });
  return { ok: true, path: path_(t.id) };
}

function rows_(cols) {
  const s = log_(), n = s.getLastRow() - 1;
  return n > 0 ? s.getRange(2, 1, n, cols).getValues() : [];
}

// Top 10 of one unit in Home Practice: first name and the first letter of the surname
function top_(list, me, unit) {
  const best = {}, short = {};
  list.forEach(s => { const p = s.name.split(" "); short[s.id] = p.length > 1 ? p.slice(0, -1).join(" ") + " " + p[p.length - 1][0] + "." : s.name; });
  rows_(8).forEach(r => { if (r[4] === "home" && !r[6] && r[5] === unit && r[7] !== "" && short[r[3]]) best[r[3]] = Math.max(best[r[3]] || 0, Number(r[7])); });
  return { ok: true, top: Object.keys(best).sort((a, b) => best[b] - best[a]).slice(0, 10).map(id => ({ name: short[id], score: best[id], me: id === me.id })) };
}

// Teacher page: the teacher's own students and their records, without the answers. classes: this teacher adds the students in the game.
function report_(t) {
  const list = mine_(t);
  return { ok: true, classes: !!t.id, staff: !t.id, name: t.name, students: list.map(s => [s.id, s.name, s.cls]), problems: t.id ? 0 : problems_(list).length, path: path_(t.id),
    rows: work_(list) };
}
// the records of these students, without the answers
function work_(list, all) {
  const ids = {}; list.forEach(s => { ids[s.id] = 1; });
  return (all || rows_(14)).filter(r => ids[r[3]]).map(r => [new Date(r[0]).getTime(), r[3], r[4], r[5], r[6], r[7], r[8], r[9], r[10], r[11], r[12], r[13]]);
}

function answers_(t, id) {
  return mine_(t).some(s => s.id === id) ? { ok: true, answers: given_(id) } : { error: "student" };
}
// What the classes miss most: the answers of all students of this teacher in these units since "from" (at most 31 days). Only the question and right or wrong.
function topics_(t, r) {
  const ids = {}, units = {}, from = Math.max(Number(r.from) || 0, Date.now() - 31 * 864e5), out = [];
  mine_(t).forEach(s => { ids[s.id] = 1; });
  (Array.isArray(r.units) ? r.units.slice(0, 10) : []).forEach(u => { units[clean_(u)] = 1; });
  const hit = rows_(6).map((x, i) => ids[x[3]] && units[x[5]] && new Date(x[0]).getTime() >= from && ["home", "test", "words"].indexOf(x[4]) >= 0 ? i + 2 : 0).filter(Boolean);
  if (!hit.length) return { ok: true, answers: out };
  log_().getRange(hit[0], 1, hit[hit.length - 1] - hit[0] + 1, 15).getValues().forEach((x, i) => {
    if (hit.indexOf(hit[0] + i) < 0) return;
    let a = []; try { a = JSON.parse(x[14]); } catch (e) {}
    out.push([x[3], new Date(x[0]).getTime(), x[4], x[5], x[13], a.map(y => [y[0], "", y[2]])]);
  });
  return { ok: true, answers: out };
}
// every answer of one student
function given_(id, all) {
  const s = log_(), out = [];
  (all || rows_(4)).forEach((r, i) => { if (r[3] === id) out.push(i + 2); });
  // Every reading takes time: near rows are read together, and there are never more than 10 readings (the smallest gaps are closed first)
  const blocks = [];
  out.forEach(n => { const b = blocks[blocks.length - 1]; if (b && n - b[1] <= 20) b[1] = n; else blocks.push([n, n]); });
  while (blocks.length > 10) {
    let k = 1; for (let i = 2; i < blocks.length; i++) if (blocks[i][0] - blocks[i - 1][1] < blocks[k][0] - blocks[k - 1][1]) k = i;
    blocks[k - 1][1] = blocks[k][1]; blocks.splice(k, 1);
  }
  const list = [];
  blocks.forEach(b => s.getRange(b[0], 1, b[1] - b[0] + 1, 15).getValues().forEach(r => {
    if (r[3] === id) { let a = []; try { a = JSON.parse(r[14]); } catch (e) {} list.push([new Date(r[0]).getTime(), r[4], r[5], r[13], a]); }
  }));
  return list;
}

// Opening the address shows no names and no results. The game only asks if student codes are ready: {"v":2,"login":true}
function doGet(e) {
  if (e.parameter.v) return json_({ v: 4, login: everybody_().some(s => s.code) });
  return json_([]);   // the ranking of the old pages, without a code, is closed
}
