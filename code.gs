        CONFIGURATION

const TARGET_LAT = 4.87311798854605;
const TARGET_LNG = 7.001143578445284;
const RADIUS_METERS = 150;
const MAX_ACCURACY_METERS = 100;
const TIMEZONE = "Africa/Lagos";
const ALLOWED_DAYS = [2, 3, 4];     // Tue, Wed, Thu
const ENFORCE_DAYS = false;         
const OTP_SECONDS = 300;            // code valid 5 minutes
const MAX_OTP_TRIES = 3;
const SESSION_SECONDS = 6 * 3600;

const USERS = "Users", RESPONSES = "Responses", AUDIT = "Audit";
const HEADERS = ["Timestamp", "Name", "Email", "Phone Number", "Ward Number", "Check-in Time",
  "Latitude", "Longitude", "Distance from site (m)", "Status", "GPS accuracy (m)", "Day key"];

            ENTRY POINT

function doGet(e) {
  if (e && e.parameter && e.parameter.action === "read") {
    if (e.parameter.key !== adminKey_()) return json_({ status: "error", message: "Unauthorized." });
    return exportJson_();
  }
  return HtmlService.createHtmlOutputFromFile("Index")
    .setTitle("Obio/Akpor Revenue Marshals Attendance")
    .addMetaTag("viewport", "width=device-width, initial-scale=1");
}
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

                SETUP
function setup() {
  usersSheet_(); responsesSheet_(); auditSheet_(); adminKey_();
}
function showAdminKey() { Logger.log("Export key: " + adminKey_()); }
function adminKey_() {
  const p = PropertiesService.getScriptProperties();
  let k = p.getProperty("ADMIN_KEY");
  if (!k) { k = Utilities.getUuid() + Utilities.getUuid(); p.setProperty("ADMIN_KEY", k); }
  return k;
}

            SHEETS
function head_(s, n) { s.getRange(1, 1, 1, n).setFontWeight("bold").setBackground("#26365e").setFontColor("#fff"); s.setFrozenRows(1); }
function usersSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(USERS);
  if (!s) {
    s = ss.insertSheet(USERS);
    s.appendRow(["Name", "Email", "Active", "Role"]);
    s.appendRow(["Your Name", Session.getEffectiveUser().getEmail(), "Yes", "Admin"]);
    head_(s, 4);
  } else {                                   // upgrade an old Name/PIN/Active sheet
    const h = s.getRange(1, 1, 1, s.getLastColumn()).getValues()[0].map(x => String(x).toLowerCase());
    ["email", "role"].forEach(c => { if (h.indexOf(c) < 0) { s.getRange(1, s.getLastColumn() + 1).setValue(c === "email" ? "Email" : "Role"); } });
  }
  return s;
}
function responsesSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(RESPONSES);
  if (!s) { s = ss.insertSheet(RESPONSES); s.appendRow(HEADERS); head_(s, HEADERS.length); }
  else if (s.getLastColumn() < HEADERS.length) { s.getRange(1, 11, 1, 2).setValues([[HEADERS[10], HEADERS[11]]]); head_(s, HEADERS.length); }
  s.getRange("L:L").setNumberFormat("@");
  return s;
}
function auditSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(AUDIT);
  if (!s) { s = ss.insertSheet(AUDIT); s.appendRow(["Time", "Who", "Action", "Detail"]); head_(s, 4); }
  return s;
}
function audit_(who, action, detail) { try { auditSheet_().appendRow([new Date(), safe_(who), action, safe_(detail)]); } catch (e) {} }
function safe_(v) { const s = String(v == null ? "" : v).trim().slice(0, 120); return /^[=+\-@]/.test(s) ? "'" + s : s; }

                USERS
function readUsers_() {
  const v = usersSheet_().getDataRange().getValues();
  const h = v[0].map(x => String(x).trim().toLowerCase());
  const c = { name: h.indexOf("name"), email: h.indexOf("email"), active: h.indexOf("active"), role: h.indexOf("role") };
  return v.slice(1).filter(r => String(r[c.name]).trim()).map((r, i) => ({
    row: i + 2, name: String(r[c.name]).trim(), email: String(r[c.email] || "").trim(),
    active: !/^(no|false)$/i.test(String(r[c.active]).trim()), role: String(r[c.role] || "").trim(), cols: c
  }));
}
function findUser_(name) { const n = String(name).trim().toLowerCase(); return readUsers_().filter(u => u.name.toLowerCase() === n)[0] || null; }
function isAdmin_(u) {
  return /^admin$/i.test(u.role) || (u.email && u.email.toLowerCase() === String(Session.getEffectiveUser().getEmail()).toLowerCase());
}

         EMAIL OTP LOGIN
function key_(name) { return String(name).trim().toLowerCase().replace(/\s+/g, "_").slice(0, 60); }
function hash_(s) { return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s)); }
function newCode_() {
  const b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.getUuid() + Date.now());
  let n = 0; for (let i = 0; i < 6; i++) n = (n * 256 + (b[i] & 255)) % 1000000;
  return ("000000" + n).slice(-6);
}

function requestCode(name) {
  const generic = { success: true, message: "If that name is registered, a 6-digit code has been sent to its email. It expires in 5 minutes." };
  try {
    name = String(name || "").trim();
    if (!name) return { success: false, message: "Enter your name." };
    const cache = CacheService.getScriptCache(), k = key_(name);
    if (cache.get("cd_" + k)) return { success: false, message: "Please wait a minute before asking for another code." };
    cache.put("cd_" + k, "1", 60);
    const u = findUser_(name);
    if (!u || !u.active || !/^\S+@\S+\.\S+$/.test(u.email)) { audit_(name, "OTP_DENIED", "unknown, inactive or no email"); return generic; }
    const code = newCode_();
    cache.put("otp_" + k, hash_(code + k), OTP_SECONDS);
    cache.put("try_" + k, "0", OTP_SECONDS);
    MailApp.sendEmail(u.email, "Your attendance login code",
      "Hello " + u.name + ",\n\nYour Obio/Akpor Marshals login code is: " + code +
      "\n\nIt expires in 5 minutes. If you did not ask for it, ignore this email and do not share the code.");
    audit_(u.name, "OTP_SENT", "");
    return generic;
  } catch (e) { Logger.log("requestCode: " + e); return { success: false, message: "Could not send the code. Contact the admin." }; }
}

function verifyCode(name, code) {
  try {
    const cache = CacheService.getScriptCache(), k = key_(name);
    const stored = cache.get("otp_" + k);
    if (!stored) return { success: false, message: "Code expired or not requested. Ask for a new code." };
    if (hash_(String(code).trim() + k) !== stored) {
      const t = Number(cache.get("try_" + k) || 0) + 1;
      if (t >= MAX_OTP_TRIES) { cache.remove("otp_" + k); audit_(name, "OTP_LOCKED", ""); return { success: false, message: "Too many wrong codes. Ask for a new code." }; }
      cache.put("try_" + k, String(t), OTP_SECONDS);
      return { success: false, message: "Wrong code. " + (MAX_OTP_TRIES - t) + " tries left." };
    }
    cache.remove("otp_" + k);                
    const u = findUser_(name);
    if (!u || !u.active) return { success: false, message: "This account is not active. Contact the admin." };
    const token = Utilities.getUuid() + Utilities.getUuid();
    cache.put("s_" + token, u.name, SESSION_SECONDS);
    audit_(u.name, "LOGIN", isAdmin_(u) ? "admin" : "marshal");
    return { success: true, token: token, name: u.name, admin: isAdmin_(u) };
  } catch (e) { return { success: false, message: "Server Error: " + e.message }; }
}


function session_(token, needAdmin) {
  const name = token ? CacheService.getScriptCache().get("s_" + token) : null;
  if (!name) return { error: "Your session expired. Please sign in again." };
  const u = findUser_(name);
  if (!u || !u.active) return { error: "This account is not active." };
  if (needAdmin && !isAdmin_(u)) { audit_(name, "DENIED", "admin call"); return { error: "Admin access required." }; }
  return { user: u };
}

                ADMIN
function adminList(token) {
  const s = session_(token, true); if (s.error) return { success: false, message: s.error };
  const day = Utilities.formatDate(new Date(), TIMEZONE, "yyyy-MM-dd");
  const today = responsesSheet_().getDataRange().getValues().slice(1)
    .filter(r => r[11] === day).map(r => ({ name: r[1], ward: r[4], checkin: r[5], dist: r[8], status: r[9] }));
  return { success: true, today: today,
    users: readUsers_().map(u => ({ name: u.name, email: u.email, active: u.active, role: isAdmin_(u) ? "Admin" : "Marshal" })) };
}

function adminSaveUser(token, p) {
  const s = session_(token, true); if (s.error) return { success: false, message: s.error };
  const name = String(p.name || "").trim(), email = String(p.email || "").trim();
  if (!name || !/^\S+@\S+\.\S+$/.test(email)) return { success: false, message: "Enter a name and a valid email." };
  const role = /^admin$/i.test(p.role) ? "Admin" : "Marshal";
  const lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    const sh = usersSheet_(), u = findUser_(name);
    if (u) {
      sh.getRange(u.row, u.cols.email + 1).setValue(email);
      sh.getRange(u.row, u.cols.role + 1).setValue(role);
      sh.getRange(u.row, u.cols.active + 1).setValue("Yes");
    } else {
      const c = readUsers_()[0] ? readUsers_()[0].cols : { name: 0, email: 1, active: 2, role: 3 };
      const row = new Array(sh.getLastColumn()).fill("");
      row[c.name] = name; row[c.email] = email; row[c.active] = "Yes"; row[c.role] = role;
      sh.appendRow(row);
    }
    audit_(s.user.name, "SAVE_USER", name + " as " + role);
    return { success: true };
  } finally { lock.releaseLock(); }
}

function adminSetActive(token, name, active) {
  const s = session_(token, true); if (s.error) return { success: false, message: s.error };
  const u = findUser_(name);
  if (!u) return { success: false, message: "Person not found." };
  if (u.name === s.user.name && !active) return { success: false, message: "You cannot deactivate yourself." };
  usersSheet_().getRange(u.row, u.cols.active + 1).setValue(active ? "Yes" : "No");
  audit_(s.user.name, active ? "ACTIVATE" : "DEACTIVATE", name);
  return { success: true };
}

            DISTANCE
function distanceMeters_(a, b, c, d) {
  const R = 6371000, r = x => x * Math.PI / 180, dLat = r(c - a), dLng = r(d - b);
  const h = Math.sin(dLat / 2) ** 2 + Math.cos(r(a)) * Math.cos(r(c)) * Math.sin(dLng / 2) ** 2;
  return R * 2 * Math.atan2(Math.sqrt(h), Math.sqrt(1 - h));
}

            SUBMIT ATTENDANCE
function submitAttendance(p) {
  const lock = LockService.getScriptLock();
  try {
    if (!p) return { success: false, message: "No data received." };
    const s = session_(p.token, false); if (s.error) return { success: false, message: s.error };
    const name = s.user.name;
    const email = String(p.email || "").trim(), phone = String(p.phone || "").trim();
    const ward = String(p.ward || "").trim(), checkin = String(p.checkinTime || "").trim();
    if (!/^\S+@\S+\.\S+$/.test(email)) return { success: false, message: "Enter a valid email address." };
    if (!/^\+?[0-9\s-]{10,16}$/.test(phone)) return { success: false, message: "Enter a valid phone number." };
    if (!ward || !checkin) return { success: false, message: "Ward and check-in time are required." };
    if (typeof p.lat !== "number" || typeof p.lng !== "number") return { success: false, message: "Location was not received. Enable GPS and try again." };

    const now = new Date();
    if (ENFORCE_DAYS && ALLOWED_DAYS.indexOf(Number(Utilities.formatDate(now, TIMEZONE, "u"))) < 0)
      return { success: false, message: "Attendance is only open on Tuesday, Wednesday and Thursday." };

    lock.waitLock(15000);
    const sheet = responsesSheet_(), dayKey = Utilities.formatDate(now, TIMEZONE, "yyyy-MM-dd");
    const rows = sheet.getDataRange().getValues();
    for (let i = rows.length - 1; i >= 1; i--)
      if (rows[i][1] === name && rows[i][11] === dayKey && rows[i][9] === "SUBMITTED") return { success: false, message: "You have already checked in today." };

    const dist = Math.round(distanceMeters_(TARGET_LAT, TARGET_LNG, p.lat, p.lng)), acc = Math.round(Number(p.accuracy) || 0);
    let status = "SUBMITTED", err = null;
    if (dist > RADIUS_METERS) { status = "REJECTED - outside geofence"; err = "You are about " + dist + " m from the site. You must be within " + RADIUS_METERS + " m."; }
    else if (acc > MAX_ACCURACY_METERS) { status = "REJECTED - weak GPS"; err = "Your GPS signal is too weak (±" + acc + " m). Step outside and try again."; }

    sheet.appendRow([now, safe_(name), safe_(email), safe_(phone), safe_(ward), safe_(checkin), p.lat, p.lng, dist, status, acc, dayKey]);
    return err ? { success: false, message: err } : { success: true, message: "Attendance submitted successfully.", distance: dist };
  } catch (e) { Logger.log("submit: " + e); return { success: false, message: "Server Error: " + e.message }; }
  finally { try { lock.releaseLock(); } catch (e) {} }
}

function exportJson_() {
  const v = responsesSheet_().getDataRange().getValues(); v.shift();
  return json_({ status: v.length ? "success" : "empty", total: v.length, data: v.map(r => ({
    timestamp: r[0], name: r[1], email: r[2], phone: r[3], ward: r[4], checkinTime: r[5],
    latitude: r[6], longitude: r[7], distanceMeters: r[8], status: r[9], gpsAccuracy: r[10] })) });
}

function testSheet() {
  Logger.log(SpreadsheetApp.getActiveSpreadsheet().getName());
}