// Tikabo: öğrenci girişi ve çalışma kaydı (Google Sheet > Uzantılar > Apps Script).
// Öğrenci adları, şifreler ve öğretmen kodu yalnız bu tabloda durur; bu dosyaya hiçbirini yazmayın.
// - Öğrenci listesi: başlıklarında "First Name" ve "Access Code" olan sayfa (ZipGrade'in students.csv dosyası, olduğu gibi).
// - Settings: öğretmen kodu. Log: oyunun gönderdiği kayıtlar. İkisini kurulum() açar.
const LOG = "Log", SETTINGS = "Settings", MIN = 8;   // MIN: öğretmen kodunun en az uzunluğu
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

function isTeacher_(code) {
  const s = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SETTINGS), c = clean_(code).toLowerCase();
  const real = s ? clean_(s.getRange(1, 2).getValue()).toLowerCase() : "";
  return real.length >= MIN && real === c;
}

const json_ = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
const safe_ = (v, n) => clean_(v).slice(0, n || 200).replace(/^[=+\-@]/, "'$&");
const num_ = (v, max) => Math.min(max, Math.max(0, Math.round(Number(v) || 0)));

function doPost(e) {
  const r = JSON.parse(e.postData.contents);
  if (!r.a) return ContentService.createTextOutput("ok");   // a page from before the student codes: nothing is saved
  const list = students_();
  if (r.a === "login") {
    if (isTeacher_(r.code)) return json_({ ok: true, role: "teacher", name: "Teacher", key: placeKey_() });
    if (!list.length) return json_({ error: "setup" });
    const s = find_(list, r.code);
    if (s) return json_({ ok: true, role: "student", name: s.name, cls: s.cls });
    Utilities.sleep(1000);   // makes guessing slow
    return json_({ error: "code" });
  }
  if (r.a === "log" || r.a === "top") {
    if (!list.length) return json_({ error: "setup" });
    const s = find_(list, r.code);
    if (!s) return json_({ error: "code" });
    return r.a === "log" ? save_(s, r) : json_(top_(list, s, clean_(r.unit)));
  }
  if (r.a === "report" || r.a === "answers") {
    if (!isTeacher_(r.code)) { Utilities.sleep(1000); return json_({ error: "code" }); }
    return json_(r.a === "report" ? report_(list) : answers_(clean_(r.id)));
  }
  if (r.a === "place") return json_(place_(r));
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

// Where every class is in the book. The key comes from the teacher code (a new code gives a new key) and opens nothing but this one cell.
function placeKey_() {
  const code = clean_(SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SETTINGS).getRange(1, 2).getValue()).toLowerCase();
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, "book place/" + code).map(b => ((b + 256) % 256).toString(16).padStart(2, "0")).join("").slice(0, 32);
}
function place_(r) {
  if (!SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SETTINGS) || clean_(r.key).length < 32 || clean_(r.key) !== placeKey_()) { Utilities.sleep(1000); return { error: "code" }; }
  const book = SpreadsheetApp.getActiveSpreadsheet();
  let s = book.getSheetByName("Book");
  if (!s) { s = book.insertSheet("Book", book.getSheets().length); s.appendRow(["Place in the book (please do not change)", ""]); }
  if (r.data) {
    const t = JSON.stringify(r.data);
    if (t.length > 45000 || !Array.isArray(r.data.classes)) return { error: "data" };
    s.getRange(1, 2).setValue(t);
    return { ok: true };
  }
  let d = null; try { d = JSON.parse(s.getRange(1, 2).getValue()); } catch (e) {}
  return { ok: true, data: d };
}

function rows_(cols) {
  const s = log_(), n = s.getLastRow() - 1;
  return n > 0 ? s.getRange(2, 1, n, cols).getValues() : [];
}

// Top 10 of one unit in Home Practice: first name and the first letter of the surname
function top_(list, me, unit) {
  const best = {}, short = {};
  list.forEach(s => { const p = s.name.split(" "); short[s.id] = p.length > 1 ? p.slice(0, -1).join(" ") + " " + p[p.length - 1][0] + "." : s.name; });
  rows_(8).forEach(r => { if (r[4] === "home" && r[5] === unit && r[7] !== "" && short[r[3]]) best[r[3]] = Math.max(best[r[3]] || 0, Number(r[7])); });
  return { ok: true, top: Object.keys(best).sort((a, b) => best[b] - best[a]).slice(0, 10).map(id => ({ name: short[id], score: best[id], me: id === me.id })) };
}

// Teacher page: every student and every record, without the answers
function report_(list) {
  return { ok: true, students: list.map(s => [s.id, s.name, s.cls]), problems: problems_(list).length,
    rows: rows_(14).map(r => [new Date(r[0]).getTime(), r[3], r[4], r[5], r[6], r[7], r[8], r[9], r[10], r[11], r[12], r[13]]) };
}

function answers_(id) {
  const s = log_(), out = [];
  rows_(4).forEach((r, i) => { if (r[3] === id) out.push(i + 2); });
  // rows that follow each other are read together
  const blocks = [];
  out.forEach(n => { const b = blocks[blocks.length - 1]; if (b && n - b[1] <= 20) b[1] = n; else blocks.push([n, n]); });
  const list = [];
  blocks.forEach(b => s.getRange(b[0], 1, b[1] - b[0] + 1, 15).getValues().forEach(r => {
    if (r[3] === id) { let a = []; try { a = JSON.parse(r[14]); } catch (e) {} list.push([new Date(r[0]).getTime(), r[4], r[5], r[13], a]); }
  }));
  return { ok: true, answers: list };
}

// Opening the address shows no names and no results. The game only asks if student codes are ready: {"v":2,"login":true}
function doGet(e) {
  if (e.parameter.v) return json_({ v: 2, login: students_().some(s => s.code) });
  return json_([]);   // the ranking of the old pages, without a code, is closed
}
