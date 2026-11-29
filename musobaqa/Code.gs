/**
 * Kuch musobaqasi: Google Sheet "server"i.
 *
 * O'rnatish (bir marta):
 *  1. Natijalar yoziladigan Google Sheetni oching: Kengaytmalar (Extensions) -> Apps Script.
 *  2. Ochilgan oynadagi bor kodni o'chirib, shu faylning hammasini qo'ying va saqlang.
 *  3. Pastdagi PIN qiymatini o'zingizning kodingizga almashtiring.
 *  4. Deploy -> New deployment -> turi "Web app":
 *       Execute as: Me,  Who has access: Anyone  -> Deploy -> ruxsat bering.
 *  5. Chiqqan ".../exec" manzilini nusxalab, index.html dagi API_URL ga yozing.
 * Kodni keyin o'zgartirsangiz: Deploy -> Manage deployments -> Edit -> Version: New version -> Deploy.
 */
var PIN = "2026";            // Saytga kirish kodi. O'zgartiring va hakamlarga ayting.
var TZ = "Asia/Tashkent";

var S_ENTRIES = "_natijalar", S_PARTS = "_ishtirokchilar", S_LOG = "_tarix";
var FIELDS = {
  entries: ["id", "ev", "name", "value", "extra", "at", "byName", "editName", "editAt", "extraBy"],
  parts: ["id", "name", "events", "src", "when", "came", "cameAt", "cameBy", "at", "byName"],
  log: ["id", "at", "who", "act", "ev", "text"]
};
var NUM_FIELDS = ["value", "extra", "at", "editAt", "cameAt"];
var SHEET_OF = { entries: S_ENTRIES, parts: S_PARTS, log: S_LOG };
var EVENTS = [
  { id: "turnik", title: "Turnik tortilish", kind: "count" },
  { id: "blin", title: "Blin ushlab turish", kind: "time" },
  { id: "espander", title: "Espander siqish", kind: "time" }
];
var TIE_NOTE = "Teng natija: alohida bellashuv o'tkazing";
var VIEW_REG = "Ro'yxat";
var REG_HEAD = ["№", "Ism Familiya", "Mashq", "Keldi", "Natija", "Ro'yxatga oldi", "Vaqt"];

/* ---------- HTTP ---------- */
function doGet() {
  return json_({ ok: true, app: "kuch-musobaqasi", rev: getRev_() });
}

function doPost(e) {
  var req;
  try { req = JSON.parse(e.postData.contents); } catch (x) { return json_({ ok: false, error: "bad_json" }); }
  try { return json_(handle_(req)); }
  catch (err) { return json_({ ok: false, error: String((err && err.message) || err) }); }
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function handle_(req) {
  if (!req || String(req.pin || "") !== String(PIN)) return { ok: false, error: "pin" };
  if (!req.ops) {
    var rev = getRev_();
    if (req.rev && Number(req.rev) === rev) return { ok: true, rev: rev, same: true };
    return { ok: true, rev: rev, state: readState_() };
  }
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) return { ok: false, error: "busy" };
  try {
    ensureSheets_();
    var errors = [];
    for (var i = 0; i < req.ops.length; i++) {
      try { applyOp_(req.ops[i]); } catch (err) { errors.push(String((err && err.message) || err)); }
    }
    SpreadsheetApp.flush();
    var rev2 = bumpRev_();
    var st = readState_();
    try { buildViews_(st); } catch (err) { errors.push("views: " + ((err && err.message) || err)); }
    return { ok: true, rev: rev2, state: st, errors: errors };
  } finally {
    lock.releaseLock();
  }
}

function applyOp_(o) {
  if (!o || !o.op) throw new Error("bad_op");
  switch (o.op) {
    case "addEntry": return addRow_("entries", o.item);
    case "updateEntry": return updateRow_("entries", o.id, o.patch);
    case "deleteEntry": return deleteRow_("entries", o.id);
    case "addPart": return addRow_("parts", o.item);
    case "updatePart": return updateRow_("parts", o.id, o.patch);
    case "deletePart": return deleteRow_("parts", o.id);
    case "log": return addRow_("log", o.item);
  }
  throw new Error("unknown_op: " + o.op);
}

/* ---------- storage sheets ---------- */
function sheet_(kind) { return SpreadsheetApp.getActive().getSheetByName(SHEET_OF[kind]); }

function ensureSheets_() {
  var ss = SpreadsheetApp.getActive();
  Object.keys(FIELDS).forEach(function (kind) {
    if (ss.getSheetByName(SHEET_OF[kind])) return;
    var sh = ss.insertSheet(SHEET_OF[kind]);
    sh.getRange(1, 1, 1, FIELDS[kind].length).setValues([FIELDS[kind]]).setFontWeight("bold");
    sh.setFrozenRows(1);
    if (kind === "parts" && SEED.length) {
      var rows = SEED.map(function (s, i) {
        return ["'f" + ("00" + (i + 1)).slice(-3), "'" + s[0], "'" + s[1], "'forma", "'" + s[2], "", "", "", i + 1, ""];
      });
      sh.getRange(2, 1, rows.length, FIELDS.parts.length).setValues(rows);
    }
  });
  if (!ss.getSheetByName(VIEW_REG)) makeView_(ss, VIEW_REG, REG_HEAD);
  EVENTS.forEach(function (ev) {
    if (!ss.getSheetByName(ev.title)) {
      makeView_(ss, ev.title, ["O'rin", "Ism Familiya", ev.kind === "count" ? "Natija (dona)" : "Natija (soniya)",
        "Qo'shimcha bellashuv", "Izoh", "Kiritdi"]);
    }
  });
}

function makeView_(ss, name, head) {
  var sh = ss.insertSheet(name);
  sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight("bold");
  sh.setFrozenRows(1);
}

function findRow_(sh, id) {
  var last = sh.getLastRow();
  if (last < 2) return -1;
  var ids = sh.getRange(2, 1, last - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 2;
  return -1;
}

// Text is written with a leading apostrophe so Sheets never turns a name or time into a formula or date.
function cell_(v) {
  if (v === null || v === undefined) return "";
  if (Object.prototype.toString.call(v) === "[object Array]") v = v.join(",");
  if (typeof v === "number" || typeof v === "boolean") return v;
  v = String(v);
  return v === "" ? "" : "'" + v;
}

function toObj_(fields, row) {
  var o = {};
  for (var i = 0; i < fields.length; i++) {
    var f = fields[i], v = row[i];
    if (v === "" || v === null || v === undefined) continue;
    if (v instanceof Date) v = v.getTime();
    if (f === "events") v = String(v).split(",").filter(function (s) { return s; });
    else if (f === "came") v = v === true || String(v).toUpperCase() === "TRUE";
    else if (NUM_FIELDS.indexOf(f) !== -1) { var n = Number(v); if (isNaN(n)) continue; v = n; }
    else v = String(v);
    o[f] = v;
  }
  return o;
}

function addRow_(kind, item) {
  if (!item || !item.id) throw new Error("no_id");
  var sh = sheet_(kind);
  if (findRow_(sh, item.id) > 0) return;          // already saved (a retried request)
  sh.appendRow(FIELDS[kind].map(function (f) { return cell_(item[f]); }));
}

function updateRow_(kind, id, patch) {
  var sh = sheet_(kind), row = findRow_(sh, id);
  if (row < 0 || !patch) return;
  var fields = FIELDS[kind];
  var range = sh.getRange(row, 1, 1, fields.length);
  var obj = toObj_(fields, range.getValues()[0]);
  Object.keys(patch).forEach(function (k) { if (k !== "id" && fields.indexOf(k) !== -1) obj[k] = patch[k]; });
  range.setValues([fields.map(function (f) { return cell_(obj[f]); })]);
}

function deleteRow_(kind, id) {
  var sh = sheet_(kind), row = findRow_(sh, id);
  if (row > 0) sh.deleteRow(row);
}

function readSheet_(kind) {
  var sh = sheet_(kind);
  if (!sh) return [];
  var last = sh.getLastRow();
  if (last < 2) return [];
  var f = FIELDS[kind];
  return sh.getRange(2, 1, last - 1, f.length).getValues()
    .filter(function (r) { return r[0] !== "" && r[0] !== null; })
    .map(function (r) { return toObj_(f, r); });
}

function readState_() {
  var log = readSheet_("log").sort(function (a, b) { return (b.at || 0) - (a.at || 0); }).slice(0, 60);
  var parts = readSheet_("parts");
  if (!parts.length && !sheet_("parts")) {
    parts = SEED.map(function (s, i) { return { id: "f" + ("00" + (i + 1)).slice(-3), name: s[0], events: [s[1]], src: "forma", when: s[2], at: i + 1 }; });
  }
  return { entries: readSheet_("entries"), parts: parts, log: log };
}

function getRev_() { return Number(PropertiesService.getScriptProperties().getProperty("rev") || "1"); }
function bumpRev_() {
  var r = getRev_() + 1;
  PropertiesService.getScriptProperties().setProperty("rev", String(r));
  return r;
}

/* ---------- readable tabs: Ro'yxat and one ranked tab per event ---------- */
var CYR = { "а": "a", "б": "b", "в": "v", "г": "g", "д": "d", "е": "e", "ё": "yo", "ж": "j", "з": "z", "и": "i", "й": "y", "к": "k",
  "л": "l", "м": "m", "н": "n", "о": "o", "п": "p", "р": "r", "с": "s", "т": "t", "у": "u", "ф": "f", "х": "x", "ц": "ts", "ч": "ch",
  "ш": "sh", "щ": "sh", "ъ": "", "ы": "i", "ь": "", "э": "e", "ю": "yu", "я": "ya", "ў": "o", "қ": "q", "ғ": "g", "ҳ": "h" };
function key_(s) {
  return String(s || "").replace(/\s+/g, " ").trim().toLowerCase().replace(/[ʻʼ’‘`´']/g, "")
    .replace(/[а-яёўқғҳ]/g, function (c) { return CYR[c] != null ? CYR[c] : c; });
}
function evById_(id) { for (var i = 0; i < EVENTS.length; i++) if (EVENTS[i].id === id) return EVENTS[i]; return EVENTS[0]; }
function numText_(v) { return v % 1 === 0 ? String(v) : v.toFixed(2).replace(/0$/, ""); }
function resultText_(e) { var ev = evById_(e.ev); return ev.kind === "count" ? e.value + " dona" : numText_(e.value) + " soniya"; }
function hasExtra_(e) { return typeof e.extra === "number" && isFinite(e.extra); }
function byText_(e) {
  var p = [];
  if (e.byName) p.push(e.byName);
  if (e.editName) p.push("tahrir: " + e.editName);
  if (hasExtra_(e) && e.extraBy) p.push("qo'shimcha: " + e.extraBy);
  return p.join(", ");
}

function rank_(entries, evId) {
  var list = entries.filter(function (e) { return e.ev === evId && typeof e.value === "number"; });
  function ex(e) { return hasExtra_(e) ? e.extra : -1; }
  list.sort(function (a, b) { return (b.value - a.value) || (ex(b) - ex(a)) || String(a.name).localeCompare(String(b.name)); });
  var rows = [];
  for (var i = 0; i < list.length; i++) {
    var place = i + 1;
    if (i > 0 && list[i].value === list[i - 1].value && ex(list[i]) === ex(list[i - 1])) place = rows[i - 1].place;
    rows.push({ e: list[i], place: place, tie: false });
  }
  for (var j = 0; j < rows.length; j++) {
    if ((j > 0 && rows[j - 1].place === rows[j].place) || (j + 1 < rows.length && rows[j + 1].place === rows[j].place)) rows[j].tie = true;
  }
  return rows;
}

function writeBlock_(sh, rows, cols) {
  var max = Math.max(sh.getMaxRows() - 1, 1);
  sh.getRange(2, 1, max, cols).clearContent();
  if (!rows.length) return;
  if (rows.length > max) sh.insertRowsAfter(sh.getMaxRows(), rows.length - max);
  sh.getRange(2, 1, rows.length, cols).setValues(rows);
}

function buildViews_(st) {
  var ss = SpreadsheetApp.getActive();
  var byName = {};
  st.entries.forEach(function (e) { var k = key_(e.name); (byName[k] = byName[k] || []).push(e); });
  EVENTS.forEach(function (ev) {
    var sh = ss.getSheetByName(ev.title);
    if (!sh) return;
    writeBlock_(sh, rank_(st.entries, ev.id).map(function (r) {
      var by = byText_(r.e);
      return [r.place, cell_(r.e.name), r.e.value, hasExtra_(r.e) ? r.e.extra : "", r.tie ? TIE_NOTE : "", cell_(by)];
    }), 6);
  });
  var reg = ss.getSheetByName(VIEW_REG);
  if (!reg) return;
  var parts = st.parts.slice().sort(function (a, b) { return (a.at || 0) - (b.at || 0); });
  writeBlock_(reg, parts.map(function (p, i) {
    var evs = p.events || [], rs = byName[key_(p.name)] || [];
    var res = rs.filter(function (e) { return evs.indexOf(e.ev) !== -1; })[0] || rs[0];
    var came = p.came === true || rs.length > 0;
    var when = p.when ? p.when : (p.at > 100000 ? Utilities.formatDate(new Date(p.at), TZ, "HH:mm") : "");
    return [i + 1, cell_(p.name), evs.map(function (id) { return evById_(id).title; }).join(", "), came ? "✓" : "",
      res ? cell_(resultText_(res)) : "", p.src === "forma" ? "Google Forma" : cell_(p.byName || ""), cell_(when)];
  }), 7);
}

/* ---------- Google Formadan olingan ro'yxat (ism, mashq, yozilgan vaqti) ---------- */
var SEED = [
  ["Ahroraliy", "espander", "16/10 18:18"],
  ["Ismoilov Sodiqjon", "blin", "16/10 18:26"],
  ["Baxrom Mamadaliyev", "espander", "16/10 18:49"],
  ["Nasimjonov Yashnarbek", "blin", "16/10 18:51"],
  ["Husanboy Ibrohimov", "blin", "16/10 19:01"],
  ["Yoqubjanov Bilolxon", "blin", "16/10 19:02"],
  ["Parpibayev Sardorbek", "blin", "16/10 19:11"],
  ["Qobiljon Iminjanov", "turnik", "16/10 19:11"],
  ["Abdulloh Vohobov", "espander", "16/10 19:13"],
  ["Dilmurod Vaqqosov", "espander", "16/10 19:14"],
  ["Бахтиёр Рахимджанов", "turnik", "16/10 19:37"],
  ["Исламов Комил", "espander", "16/10 19:54"],
  ["Abubakr Azimov", "blin", "16/10 19:55"],
  ["Nuriddinov Doniyor", "turnik", "16/10 20:01"],
  ["Abdulxamid Axmadxanov", "blin", "16/10 20:14"],
  ["Sirojiddin", "blin", "16/10 20:16"],
  ["Usmonov Qobiljon", "turnik", "16/10 20:17"],
  ["Humaydulayev Muhammad", "blin", "16/10 20:18"],
  ["Hoshimjonov Asadbek", "turnik", "16/10 20:20"],
  ["Nozimjon Inamjanov", "turnik", "16/10 20:24"],
  ["Otabek Qodirov", "espander", "16/10 20:26"],
  ["Qudrat Mamadaliyev", "blin", "16/10 20:41"],
  ["Firdavs Azamjonov", "turnik", "16/10 20:51"],
  ["Kamalhanov Lutfullox", "turnik", "16/10 21:06"],
  ["Jahongirmirza Mirzaahmedov", "espander", "16/10 21:11"],
  ["Tohirjon", "turnik", "16/10 21:15"],
  ["Xakimjanov Muhammadqodir", "blin", "16/10 21:20"],
  ["Abdulbosid Umarov", "blin", "16/10 21:25"],
  ["Yuldashev Sirojiddin", "blin", "16/10 21:29"],
  ["Xabibullayev Nasibullo", "turnik", "16/10 21:33"],
  ["Asadbek Hakimov", "blin", "16/10 21:36"],
  ["Shahrizod Vilijonov", "turnik", "16/10 21:42"],
  ["Axrorbek Yunusaliyev", "blin", "16/10 21:44"],
  ["Bilolxon Toxirov", "turnik", "16/10 21:49"],
  ["Azamjonov Farrux", "blin", "16/10 22:11"],
  ["Muhammad Ali Xasanov", "turnik", "16/10 22:18"],
  ["Rajabboy Abdullayev", "blin", "16/10 22:22"],
  ["Muxamadaliev Tursunpolat", "turnik", "16/10 22:25"],
  ["Ismoil Norkuziyev", "turnik", "16/10 22:54"],
  ["Достон Х", "espander", "16/10 23:09"],
  ["Buzrukxoja Abbosxonov", "turnik", "16/10 23:24"],
  ["Komiljon", "blin", "16/10 23:48"],
  ["Muhammad Yusuf Mahmudov", "turnik", "17/10 00:18"],
  ["Mirzaolim", "espander", "17/10 00:36"],
  ["Javlon Jorayev", "turnik", "17/10 00:59"],
  ["Muhammadjon", "blin", "17/10 02:21"],
  ["Toxirov Azamjon", "turnik", "17/10 02:37"],
  ["Doniyorbek Olimjonov", "turnik", "17/10 04:22"],
  ["Urinbaev Nozimjon", "blin", "17/10 06:22"],
  ["Abdulaziz Abdullayev", "turnik", "17/10 06:59"],
  ["Davranov Zaynobillo", "turnik", "17/10 07:22"],
  ["Abdullo Abdullayev", "turnik", "17/10 08:00"],
  ["Жамолиддинов Шахриёр", "turnik", "17/10 08:07"],
  ["Ubaydullayev Halilullo", "turnik", "17/10 08:15"],
  ["Javlonbek Sobirjonov", "turnik", "17/10 08:41"],
  ["Адилов Тимур", "turnik", "17/10 08:53"],
  ["Javohir Abdulhafizov", "blin", "17/10 09:03"],
  ["Umidjon Ozodjonov", "blin", "17/10 09:49"],
  ["Axror", "espander", "17/10 10:00"],
  ["Jamshidbek", "espander", "17/10 10:22"],
  ["Husniddin Sayfiddinov", "blin", "17/10 10:34"],
  ["Muxammadqodir", "espander", "17/10 11:10"],
  ["Ziyayev Abdullo", "turnik", "17/10 11:12"],
  ["Asadbek Tursunaliyev", "espander", "17/10 11:22"],
  ["Ismailov Azizbek", "turnik", "17/10 11:46"],
  ["Adxam Zokirjanov", "turnik", "17/10 11:57"],
  ["Nematjanov Nozimjon", "espander", "17/10 12:00"],
  ["Shohruzbek Vahobjonov", "turnik", "17/10 12:10"],
  ["Abdurahim Ganiyev", "blin", "17/10 12:13"],
  ["Sadriddinov Baxtiyor", "turnik", "17/10 12:15"],
  ["Mubosher", "espander", "17/10 12:19"],
  ["Anasxon", "espander", "17/10 12:20"],
  ["Shohjahon Hasanov", "espander", "17/10 12:28"],
  ["Muzaffar Djabbarov", "blin", "17/10 12:47"],
  ["Muxtorjon Sharipov", "turnik", "17/10 13:33"],
  ["Faxriddin", "turnik", "17/10 13:35"],
  ["Kamoliddin", "turnik", "17/10 13:58"],
  ["Muhriddin Yusulov", "turnik", "17/10 14:58"],
  ["Muhammad Ali Abdurahmanov", "espander", "17/10 16:12"],
  ["Jorayev Muhammadsodiq", "turnik", "17/10 16:12"],
  ["Dilmurod", "turnik", "17/10 16:22"],
  ["Sattarov Muhammadnur", "blin", "17/10 16:32"],
  ["Turdaliyev Yunusbek", "espander", "17/10 16:34"],
  ["Shuhratbek Isroilov", "turnik", "17/10 16:50"],
  ["Husniddin Kamalov", "turnik", "17/10 16:54"],
  ["Karimov Abrorbek", "turnik", "17/10 18:41"],
  ["Izzatulla G‘aybullayev", "espander", "17/10 18:58"],
  ["Baxtiyor Odiljonov", "blin", "17/10 19:54"],
  ["Jurayev Abduqodir Baxodir ogli", "blin", "17/10 20:45"],
  ["Baxramov Miraxmadbek", "turnik", "17/10 23:02"],
  ["Abdurahim Tohirjanov", "turnik", "18/10 00:56"],
  ["Muksinjanov Olimjon", "turnik", "18/10 02:15"],
  ["Azizbek Xoshimjanov", "turnik", "18/10 08:28"],
  ["Abdulloh Mahmudjanov", "turnik", "18/10 09:53"],
  ["To'ychibayev Azamat", "turnik", "18/10 11:21"],
  ["Rustamov Odiljon", "blin", "18/10 14:14"],
  ["Бобур Азизов", "turnik", "18/10 15:02"],
  ["Dilshodbek Fazliddinov", "turnik", "18/10 15:34"],
  ["Javoxir", "espander", "18/10 15:37"],
  ["Жавохир Боходиров", "turnik", "18/10 15:52"],
  ["Saidkamol", "turnik", "18/10 15:56"],
  ["Shavkatjon Xalilov", "espander", "18/10 15:59"],
  ["Xojiakbar Muxammadjanov", "turnik", "18/10 16:03"],
  ["Режабоев Хусниддин", "blin", "18/10 16:06"],
  ["Маматов Абубакр", "espander", "18/10 16:18"],
  ["Ibrohim Muhiddinov", "turnik", "18/10 17:03"],
  ["Bilolxon Jõraxanov", "turnik", "18/10 17:07"],
  ["Ismatulloh Jamoliddinov", "espander", "18/10 17:27"],
  ["Boyxon", "blin", "18/10 17:32"],
  ["Bilolxon Aloxojayeva", "blin", "18/10 17:44"],
  ["Abdugaffarov Abdumajid", "turnik", "18/10 17:46"],
  ["Yoqubjonov Vohidjon", "espander", "18/10 17:52"],
  ["Abdulaziz Karimbaev", "blin", "18/10 18:08"],
  ["Juraev Hamidullo", "espander", "18/10 18:09"],
  ["Dostonbek Gulomov", "blin", "18/10 18:27"],
  ["Kamalov Islombek", "espander", "18/10 18:32"],
  ["Hayrullo Tursunov", "turnik", "18/10 19:02"],
  ["Sardorbek Ganixanov", "espander", "18/10 19:05"],
  ["Muhammadjon Abdusamiyev", "espander", "18/10 19:09"],
  ["Orif Boy Inamov", "espander", "18/10 20:05"],
  ["Акрамжон Набиев", "espander", "18/10 20:06"],
  ["Zunnunboy To'ychibayev", "turnik", "18/10 20:36"],
  ["Ahmadbek Abduvohidov", "blin", "18/10 20:53"],
  ["Avazbek Yusupov", "blin", "18/10 21:57"],
  ["Doston Mahmudov", "espander", "18/10 22:00"],
  ["Sherzodbek Abdusalomov", "blin", "18/10 22:13"],
  ["Muxiddinov Muxammadali", "blin", "18/10 22:55"],
  ["Murodxon Solihanov", "turnik", "19/10 00:00"],
  ["Jaloliddin Abdullaev", "blin", "19/10 01:01"],
  ["Oybek", "espander", "19/10 06:31"],
  ["Otabek Mirkamolov", "turnik", "19/10 11:04"],
  ["Тураев Шарифжон", "blin", "19/10 11:28"],
  ["Abrorjon Qudratov", "espander", "19/10 11:35"],
  ["Muhammadhanov Qobilxon", "turnik", "19/10 12:02"],
  ["Miliboyev Ahliddin", "espander", "19/10 12:03"],
  ["Roziqjanov Otabek", "espander", "19/10 13:07"],
  ["Музаффар Атамирзаев", "espander", "19/10 13:08"],
  ["Bahromjon Akbaraliyev", "turnik", "19/10 15:44"],
  ["Дилшодбек Казаков", "blin", "19/10 17:28"],
  ["Lutfullayev Dilmurod", "blin", "19/10 20:29"],
  ["Кадиров Маруф", "blin", "19/10 23:18"],
  ["Isoxon Abdullayev", "turnik", "20/10 01:40"],
  ["Abduğofurov Ahmadxon", "blin", "20/10 09:07"],
  ["Yosinbek G'ofurjanov", "blin", "20/10 09:21"],
  ["Sherzodbek", "espander", "20/10 17:02"],
  ["Axmadjanov Muhammadali", "turnik", "20/10 20:29"],
  ["Holid Rahimjanov", "blin", "20/10 20:30"],
  ["Nezometdinov Temur", "blin", "20/10 20:55"],
  ["Komiljon Sattorov", "espander", "21/10 01:04"],
  ["Muhammadyusuf Haydarov", "espander", "21/10 09:42"],
  ["Salohiddinov Saydullo", "turnik", "21/10 10:09"],
  ["Asqarov Nurmuhammad", "espander", "21/10 10:12"],
  ["Axmadov Umarxon", "espander", "21/10 15:12"],
  ["Boburshoh Ibrohimov", "blin", "21/10 16:33"],
  ["Bobur Bahramov", "espander", "21/10 16:33"],
  ["Behruz", "blin", "21/10 22:39"],
  ["Shuhratjonov Shavkat", "turnik", "22/10 09:55"],
  ["Shoxrux Mirzahakimov", "turnik", "22/10 11:09"],
  ["Abdullayev Kodir", "turnik", "22/10 11:13"],
  ["Husniddin Mahmudov", "turnik", "22/10 12:15"],
  ["Ayubxon Jorayev", "blin", "22/10 13:25"],
  ["Abdulloe Azizbek", "turnik", "22/10 14:15"],
  ["Azizbek Yoʻldoshev", "turnik", "22/10 21:49"],
  ["Рахимов Жасур", "blin", "22/10 22:29"],
  ["Azamjon Xojimirzayev", "espander", "22/10 23:05"],
  ["Jamshid Teshaboyev", "turnik", "23/10 07:54"],
  ["Fayzullo Qoshmatov", "turnik", "23/10 15:50"],
  ["Alisher", "turnik", "23/10 16:54"],
  ["Barkamol Mirzaxamdamov", "turnik", "23/10 18:42"],
  ["Ahrorbek Ibrayimov", "turnik", "23/10 21:48"],
  ["Akmal", "turnik", "24/10 11:11"],
  ["Ahrorbek Ganiyev", "blin", "24/10 11:59"],
  ["Azimjanov Rahmonali", "blin", "24/10 13:53"],
  ["Sultonbek Axmadjonov", "turnik", "24/10 14:19"],
  ["Сайфуллох Махаммаджанов", "espander", "25/10 00:06"],
  ["Ahmadali Gofirjanov", "blin", "25/10 09:24"],
  ["Ota Mirzayev Shermuhammad", "turnik", "25/10 20:04"],
  ["Abdunosir Ibragimov", "blin", "26/10 00:39"],
  ["Tursunpolatov Rahmonjon", "turnik", "26/10 02:40"],
  ["Bohodirov Muhammad", "turnik", "26/10 16:38"],
  ["Mirobid Ollomuradov", "espander", "26/10 21:05"],
  ["Bek", "blin", "27/10 09:06"],
  ["Abror Ataxanov", "turnik", "27/10 11:21"],
  ["Muhiddinov Dovudxon", "espander", "27/10 18:12"],
  ["Mubashshir Tursunbayev", "espander", "27/10 19:51"],
  ["Zokirjanov Kamolxon", "espander", "27/10 21:13"],
  ["Azizbek", "blin", "28/10 11:43"],
  ["Isobek", "blin", "28/10 12:32"],
  ["Bobur Hotamjanov", "turnik", "29/10 14:49"],
  ["Rustamjanov Yosinxon", "espander", "29/10 19:03"],
  ["Kamalov Mansurbek", "turnik", "29/10 21:00"],
  ["Javohir Nasibjanov", "espander", "30/10 10:55"],
  ["Shuxrat Xamrayev", "turnik", "30/10 10:56"],
  ["Nursaid Yoldoshev", "turnik", "01/11 08:46"],
  ["Baxtiyor Abdurahimov", "espander", "03/11 02:40"],
  ["Shavkatov Sardor", "turnik", "04/11 11:21"],
  ["Amir", "blin", "14/11 11:43"],
  ["Halilov Toxir", "blin", "14/11 11:47"],
  ["Abdullayev Abdullo", "turnik", "14/11 11:52"],
  ["Abdugafurov Hasanboy", "turnik", "14/11 12:19"],
  ["Fozil Abdurashidov", "turnik", "14/11 12:31"],
  ["Abdullayev Abdug’ani", "turnik", "14/11 13:00"],
  ["Ahmadov Muhammadxon", "blin", "14/11 13:10"],
  ["Satiev Firdavs", "blin", "14/11 18:45"],
  ["Aliev Abdulaziz", "espander", "19/11 11:46"],
  ["Dovudxon", "espander", "21/11 11:48"],
  ["Xusanboy Usmanov", "espander", "25/11 23:00"],
  ["Abdulaziz Shamilov", "blin", "26/11 14:44"],
  ["Abduhalimov Abdulaziz", "blin", "26/11 17:47"],
  ["Olimjonov Ilyosbek", "blin", "26/11 18:58"],
  ["M Sardor", "turnik", "26/11 20:26"],
  ["Ulug'xanov Husanxoja", "turnik", "27/11 06:30"],
  ["Yodgor Akvarov", "blin", "27/11 10:05"],
  ["Tursunbayev Abdulaxad", "blin", "27/11 12:27"],
  ["Abubakr Akbarhojayev", "blin", "27/11 12:39"],
  ["Habibullayev Osimxon", "blin", "27/11 12:41"],
  ["Abdulhamid Boqijanov", "espander", "27/11 12:42"],
  ["Abdullokh Alimov", "turnik", "27/11 12:42"],
  ["Dilshodbek", "espander", "27/11 12:46"],
  ["Abdurashidov Javohir", "turnik", "27/11 12:52"],
  ["Foziljon Nurmamatov", "espander", "27/11 12:58"],
  ["Akramov Abrorxon", "espander", "27/11 13:15"],
  ["Ibrohim", "turnik", "27/11 13:16"],
  ["Muhammadsaid Yusufjanov", "blin", "27/11 13:17"],
  ["Turgunov Doston", "blin", "27/11 13:27"],
  ["Kamronbek Ergashev", "blin", "27/11 13:29"],
  ["Nurillayev Muhsinjon", "turnik", "27/11 13:34"],
  ["Usmonjonov Baxtiyor", "blin", "27/11 13:36"],
  ["Rahmatillo", "turnik", "27/11 13:41"],
  ["Erkinov Abduvohid", "turnik", "27/11 13:42"],
  ["Muhammadali Bodirov", "turnik", "27/11 13:43"],
  ["Muhammad Ali Zayniddinov", "espander", "27/11 13:46"],
  ["Abdullaev Jalolxon", "blin", "27/11 14:01"],
  ["Farrux Mamasoliyev", "espander", "27/11 14:06"],
  ["Abdulahad", "blin", "27/11 14:57"],
  ["Nurmuhammad", "espander", "27/11 15:05"],
  ["Ali Xasanov", "espander", "27/11 15:27"],
  ["Muhammadali Muksinjanov", "espander", "27/11 15:27"],
  ["Tohirov Ibodulloh", "espander", "27/11 15:30"],
  ["Каримов Муроджон", "espander", "27/11 15:46"],
  ["Adashev Abror", "turnik", "27/11 15:47"],
  ["Haydaraliyev Muhammad Yusuf", "turnik", "27/11 16:10"],
  ["Abubakir Toxirov", "turnik", "27/11 16:39"],
  ["Abduraxmonov Jamshidbek", "turnik", "27/11 16:43"],
  ["Muhammadaliyev Hojiakbar", "turnik", "27/11 17:16"],
  ["Abdulhamid Ustabayev", "turnik", "27/11 17:53"],
  ["Azamov Azamjon", "turnik", "27/11 18:00"],
  ["Husanboy Nabiyev", "espander", "27/11 18:02"],
  ["Abduraximov Dilmurod", "espander", "27/11 18:40"],
  ["Ахмадали Нажмиддинов", "turnik", "27/11 19:26"],
  ["Xolmirzayev A", "turnik", "27/11 21:01"],
  ["Otabek", "blin", "27/11 21:21"],
  ["Abdunabiyev Sardorbek", "turnik", "27/11 21:33"],
  ["Казаков Темур", "blin", "27/11 22:02"],
  ["Yunusxon Botirhanov", "turnik", "27/11 22:11"],
  ["Джураев Фарход", "turnik", "27/11 22:13"],
  ["Abdulbosit Maxmutov", "blin", "27/11 22:49"],
  ["Анвар Журабаев", "espander", "27/11 22:58"],
  ["Umarov Akbarjon", "blin", "28/11 00:14"],
  ["Töxtamurodov Sarvarjon", "espander", "28/11 00:19"],
  ["Abdulaziz Ziyoviddinov", "turnik", "28/11 11:28"],
  ["Muhammad Vohidov", "espander", "28/11 11:41"],
  ["Izzatilla Polatov", "blin", "28/11 13:30"],
  ["Abdurazzaqov Akbarali", "blin", "28/11 14:17"],
  ["Ikramov Xojaaxmad", "blin", "28/11 14:24"],
  ["Tadjibayeva Manzura", "espander", "28/11 14:25"],
  ["Karimov Mubosher", "espander", "28/11 14:28"],
  ["Akbarov Azamat", "turnik", "28/11 14:41"],
  ["Avazbek Abduvohidov", "espander", "28/11 14:44"],
  ["Axunov Xusanboy", "blin", "28/11 14:47"],
  ["Bahodir Boydadayev", "blin", "28/11 14:57"],
  ["Abdulhay Abdusattarov", "espander", "28/11 15:07"],
  ["Saydullaev Farodis", "blin", "28/11 15:09"],
  ["Inomdjanov Abdulaziz", "espander", "28/11 15:18"],
  ["Azizbek Xamidullayev", "espander", "28/11 15:38"],
  ["Abdurasul Ibragimov", "espander", "28/11 15:42"],
  ["Saidakbar Xaydaraliyev", "espander", "28/11 16:16"],
  ["Fayzullo Abduvohidov", "blin", "28/11 16:18"],
  ["Qohorov Azizbek", "blin", "28/11 16:20"],
  ["Humoyun Shorahimov", "blin", "28/11 16:30"],
  ["Oʻljaboyev Sanʼatbek", "turnik", "28/11 16:38"],
  ["Melikhanov Mukhammadqodirxon", "blin", "28/11 17:14"],
  ["Faxriyor Mirzayev", "turnik", "28/11 17:34"],
  ["Абдуллажанов Давронбек", "espander", "28/11 17:39"],
  ["Ayubxon Ganiyev", "espander", "28/11 17:45"],
  ["Sharifjanov Azamboy", "turnik", "28/11 17:47"],
  ["Muhammadali Marufjanov", "espander", "28/11 17:50"],
  ["Ahmadullo", "espander", "28/11 18:25"],
  ["Temur", "espander", "28/11 18:54"],
  ["Jamshid Abduraxmatov", "blin", "28/11 19:01"],
  ["Akbarov Yodgor", "espander", "28/11 19:04"],
  ["Abduvaliyev Ulugbek", "blin", "28/11 19:15"],
  ["Abdulmuxayev Abdujalil", "turnik", "28/11 20:07"],
  ["Bahtiyor Kozakov", "blin", "28/11 20:10"],
  ["Ismoil", "turnik", "28/11 20:23"],
  ["Rahimov Ravshan", "turnik", "28/11 20:39"],
  ["Abduqaxxarov Islombek", "espander", "28/11 20:47"],
  ["Rahmatullayev Ne'matullo", "blin", "28/11 20:49"],
  ["Sharifjonov Muhammadali Ali", "blin", "28/11 21:38"],
  ["Oybek Mahammadiyev", "turnik", "28/11 22:03"],
  ["Ali Boxadirov", "blin", "28/11 22:26"],
  ["Abdullayev Abdulhay", "turnik", "28/11 22:34"],
  ["Aripjonov Ozodbek", "blin", "28/11 22:51"],
  ["Botir", "blin", "28/11 23:34"],
  ["Abubakr Sobitov", "blin", "28/11 23:47"],
  ["Kamoliddin Jalilov", "turnik", "29/11 00:10"],
  ["Javohir Husanboyev", "turnik", "29/11 00:15"],
  ["Muhammad Yoqubov", "blin", "29/11 01:02"],
  ["Tolibjon Ziyatov", "espander", "29/11 03:37"],
  ["Jalilov Asadbek", "blin", "29/11 08:09"]
];
