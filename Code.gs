/****************************************************
 * LUMIO Quality Management - Projector — Google Apps Script backend
 * v4: Models + Black Dot spec are stored in the "Models" sheet
 *     and managed by admin from the app (nothing hardcoded).
 ****************************************************/

var SS_ID        = "1WC6WGmwiqqytYobfoM9P4dP1RIptj5Rj17LSYtP_8tI";
var FIXED_LOT    = 90;
var FIXED_SAMPLE = 13;

// All data lives in ONE spreadsheet (SS_ID): inspection tabs and the BOM tabs (model BOMs, PART_MASTER,
// BOM_CONTROL, ECN_HISTORY, BOM_VERIFY_LOG, LOT_BOM_DETAIL). The old Lumio_Part_Reference_DB is only read
// until migrateBomIntoPortal() has copied its tabs in, and stays as a backup afterwards.
var LEGACY_BOM_SS_ID = "11BFVHMfnDGymLNYfBNLp9CRKIAE0X5fLX8qX-R8DeYk";
var BOM_TABS_SYSTEM  = ["PART_MASTER","BOM_CONTROL","ECN_HISTORY","BOM_VERIFY_LOG","LOT_BOM_DETAIL","LOT_BOM_VIEW","BOM_COMPARE","MODEL_COMPARE"];
var TZ           = "Asia/Kolkata";

// Part DB web app (BOM tools bound to the old BOM sheet). Owner only now; BOM management runs in the portal.
var PARTDB_URL   = "https://script.google.com/macros/s/AKfycbyPiE-gcrUZH7cEA6KKBgXHJa93MUl2r7-GseHkZ0FGdKBmTJrOnl7r7SOpm3SNjdjZ/exec";

// Login sessions (sheet "Sessions"; the Part DB script reads it too)
var SESSION_HOURS = 12;
// Modules an admin can give each user (Users sheet, column E "Access", comma separated).
// Admins always have every module. An empty cell means the original inspector set.
var MODULES        = ["bomverify","fai","sampling","reports","createbatch","models","data","bommgmt","quality"];
var DEFAULT_ACCESS = ["bomverify","fai","sampling"];
// Actions any signed-in user may call (reading, own password)
// Actions that only read; every other successful action clears the cache
var READ_ACTIONS = ["login","logout","whoami","bootstrap","getBatches","getModels","modelInsights","getBomList","getBom","getBomRev","getNotify","ping","chatSend","chatRead","chatHistory","teamChats","teamAttendance","riskList","riskUnits","riskLogFor","riskExport","riskInspect","riskUnitHistory","getBomVerification","getBomDraft",
                    "getLotUnits","checkSerial","getFaiSpec","getFai","listUsers","scanDuplicates","searchRecords","qListAll","qLogFor","qAnalytics"];
var ALWAYS_ACTIONS = ["qListAll","qLogFor","qAnalytics","bootstrap","modelInsights","logout","whoami","getBatches","getModels","getBomList","getBomVerification","getLotUnits","changePassword","getFaiSpec","getFai","getBom","getBomRev","ping","chatSend","chatRead","chatHistory"];
// recordRework (rework data + reoffer) belongs to the sampling module
// Actions unlocked by a module; everything not listed here or above is admin only
var ACTION_MODULE  = {getBom:"bomverify", submitBomVerification:"bomverify", getBomDraft:"bomverify", saveBomDraft:"bomverify",
                      riskList:"sampling", riskUnitHistory:"sampling", riskUnits:"sampling", riskLogFor:"sampling", riskExport:"sampling", riskOffer:"sampling", riskInspect:"sampling", riskCloseOffer:"sampling",
                      checkSerial:"sampling", submitLot:"sampling", inspectHeldUnit:"sampling", recordRework:"sampling", setOfferedQty:"sampling",
                      saveFai:"fai", saveFaiSpec:"models",
                      createBatch:"createbatch",
                      saveModel:"models", deleteModel:"models",
                      scanDuplicates:"data", searchRecords:"data", removeDuplicates:"data", approveSerial:"data",
                      bom:"bommgmt",
                      qSaveDefect:"quality", qCreateDefects:"quality", qMoveDefect:"quality", qBulkDefects:"quality", qSaveCapa:"quality", qMoveCapa:"quality"};

// Security settings
var PW_ITERATIONS    = 1000;    // PBKDF2-HMAC-SHA256 rounds (each round is slow in Apps Script: 1000 = about 1.5 s per login)
var PW_MIN_LENGTH    = 10;
var LOGIN_MAX_FAILS  = 5;       // failed logins per username ...
var LOGIN_LOCK_SECS  = 900;     // ... locks that username for 15 minutes
var LOGIN_FAILS_PER_MIN = 20;   // failed logins across ALL usernames per minute (slows down guessing one password on many accounts)
var RATE_PER_MINUTE  = 120;     // API calls per signed-in session per minute
var MAX_BODY_CHARS   = 500000;  // largest request accepted

// Batches sheet stage columns (1-based)
var COL_BOM_STATUS = 16;   // "", Pending, Passed, Failed, Waived  ("" = created before the BOM step)
var COL_BOM_VER    = 17;   // Ver_ID of the verification that set the status
var COL_FAI_STATUS = 18;   // reserved for FAI inspection
var COL_ROUND      = 19;   // inspection round of the lot: 1 = first offer, 2+ = reoffer after rework
var COL_REOFFER    = 20;   // serial numbers picked for the current reoffer (comma separated)
var COL_BOM_REV    = 21;   // BOM revision the batch was built on (set by its BOM verification, or by an admin for older batches)
var MASTER_ROUND_COL = 20; // Master: round the sample row belongs to (blank = 1)

// Lot status (Batches column F): Open -> (defect) Hold -> (rework saved) Reoffered -> ... -> Closed
var LOT_STATUSES   = ["Open","Hold","Reoffered","Closed"];
var CHECKPOINTS    = ["Aesthetic","General","Functional","Screen","Black dot"];
var UNIT_STATUSES  = ["Reworked OK","Scrapped"];

var SS_CACHE_ = null;
function getSpreadsheet(){
  if(!SS_CACHE_) SS_CACHE_ = SpreadsheetApp.openById(SS_ID);
  return SS_CACHE_;
}

function getOrCreateSheet(name, headers){
  var ss = getSpreadsheet();
  var s  = ss.getSheetByName(name);
  if(!s){
    s = ss.insertSheet(name);
    if(headers && headers.length > 0) s.appendRow(headers);
  }
  return s;
}

function setup(){
  getOrCreateSheet("Batches", [
    "BatchName","LotNumber","LotSize","SampleSize","BDMax",
    "Status","CreatedBy","CreatedAt","Result",
    "BatchQty","TotalLots","Model","ProdMonthCode","FGPassQty","ProdMonthCode2"
  ]);
  getOrCreateSheet("Master", [
    "Timestamp","Inspector","BatchName","LotNumber","SerialNumber",
    "Aesthetic","General","Functional","Screen","BlackDot",
    "Remark","SampleResult","LotResult",
    "BatchQty","TotalLots","Model","ProdMonthCode","FGPassQty","BDSpec"
  ]);
  getOrCreateSheet("Users", ["Username","Password","Role","Name"]);
  modelsSheet_();
  // No default accounts are created. Add the first admin by hand in the Users sheet
  // (any password; it is hashed automatically at the first login).
  return "Setup done";
}

function doGet(e){
  return ContentService
    .createTextOutput(JSON.stringify({ok:true, msg:"LUMIO Quality Management - Projector API running", version:"v5"}))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e){
  try {
    var raw  = (e && e.postData && e.postData.contents) || "";
    if(raw.length > MAX_BODY_CHARS) return json_({ok:false, error:"Request is too large."});
    var data;
    try { data = JSON.parse(raw); } catch(pe) { return json_({ok:false, error:"Bad request."}); }
    if(!data || typeof data !== "object" || Array.isArray(data)) return json_({ok:false, error:"Bad request."});
    var action = String(data.action || "");
    var result = {ok:false, error:"Unknown action: " + action};

    // Every action except login needs a valid session; most need the admin role.
    if(action !== "login"){
      var sess = sessionFor_(data.token);
      if(!sess) return json_({ok:false, auth:true, error:"Your session has expired. Please log in again."});
      if(!rateOk_("r_" + sha256_(data.token).slice(0, 32), RATE_PER_MINUTE, 60))
        return json_({ok:false, error:"Too many requests. Wait a minute and try again."});
      if(!allowed_(sess, action))
        return json_({ok:false, error: ACTION_MODULE[action] ? "You do not have access to this. Ask an admin to give you the " + moduleName_(ACTION_MODULE[action]) + " module." : "Only an admin can do this."});
      data._session = sess;
      // record who did it from the session, not from what the browser sent
      if(action === "submitLot" || action === "inspectHeldUnit" || action === "recordRework" || action === "holdLot" || action === "setOfferedQty" || action === "saveFai" || action === "saveFaiSpec") data.inspector = sess.name;
      if(action === "submitBomVerification" || action === "saveBomDraft") data.by = sess.name;
      if(/^q(Save|Create|Move|Bulk|Approve)/.test(action)) data.by = sess.name;
      if(["createBatch","saveModel","removeDuplicates","approveSerial","setBatchStage","resetPassword","deleteUser","setUserAccess"].indexOf(action) > -1){
        data.createdBy = sess.username; data.updatedBy = sess.username; data.by = sess.username;
      }
    }

    if(action === "login"){
      result = login(data);
    }
    if(action === "addUser"){
      result = addUser(data);
    }
    if(action === "listUsers"){
      result = listUsers();
    }
    if(action === "setUserAccess"){
      result = setUserAccess(data);
    }
    if(action === "whoami"){
      result = whoami(data._session);
    }
    if(action === "bootstrap"){
      result = bootstrap(data);
    }
    if(action === "modelInsights"){
      result = modelInsights();
    }
    if(action === "resetPassword"){
      result = resetPassword(data);
    }
    if(action === "deleteUser"){
      result = deleteUser(data);
    }
    if(action === "changePassword"){
      result = changePassword(data);
    }
    if(action === "getBatches"){
      result = getBatches();
    }
    if(action === "createBatch"){
      result = createBatch(data);
    }
    if(action === "updateLot"){
      result = updateLot(data);
    }
    if(action === "deleteBatch"){
      result = deleteBatch(data);
    }
    if(action === "deleteLot"){
      result = deleteLot(data);
    }
    if(action === "checkSerial"){
      result = checkSerial(data);
    }
    if(action === "submitLot"){
      result = submitLot(data);
    }
    if(action === "getModels"){
      result = getModels();
    }
    if(action === "saveModel"){
      result = saveModel(data);
    }
    if(action === "deleteModel"){
      result = deleteModel(data);
    }
    if(action === "recordRework"){
      result = recordRework(data);
    }
    if(action === "getFaiSpec"){
      result = getFaiSpec(data);
    }
    if(action === "saveFaiSpec"){
      result = saveFaiSpec(data);
    }
    if(action === "getFai"){
      result = getFai(data);
    }
    if(action === "saveFai"){
      result = saveFai(data);
    }
    if(action === "setOfferedQty"){
      result = setOfferedQty(data);
    }
    if(action === "holdLot"){
      result = holdLot(data);
    }
    if(action === "getLotUnits"){
      result = getLotUnits(data);
    }
    if(action === "scanDuplicates"){
      result = scanDuplicates();
    }
    if(action === "removeDuplicates"){
      result = removeDuplicates(data);
    }
    if(action === "searchRecords"){
      result = searchRecords(data);
    }
    if(action === "approveSerial"){
      result = approveSerial(data);
    }
    if(action === "logout"){
      result = logout(data);
    }
    if(action === "getBomList"){
      result = getBomList();
    }
    if(action === "getBom"){
      result = getBom(data);
    }
    if(action === "getBomRev"){
      result = getBomRev(data);
    }
    if(action === "submitBomVerification"){
      result = submitBomVerification(data);
    }
    if(action === "getBomVerification"){
      result = getBomVerification(data);
    }
    if(action === "inspectHeldUnit") result = inspectHeldUnit(data);
    if(action === "qListAll") result = qListAll(data);
    if(action === "qAnalytics") result = qAnalytics();
    if(action === "qLogFor") result = qLogFor(data);
    if(action === "qSaveDefect") result = qSaveDefect(data);
    if(action === "qCreateDefects") result = qCreateDefects(data);
    if(action === "qMoveDefect") result = qMoveDefect(data);
    if(action === "qBulkDefects") result = qBulkDefects(data);
    if(action === "qSaveCapa") result = qSaveCapa(data);
    if(action === "qMoveCapa") result = qMoveCapa(data);
    if(action === "qApproveCapa") result = qApproveCapa(data);
    if(action === "getBomDraft"){
      result = getBomDraft(data);
    }
    if(action === "saveBomDraft"){
      result = saveBomDraft(data);
    }
    if(action === "setBatchStage"){
      result = setBatchStage(data);
    }
    if(action === "bom"){
      result = bomCall(data);
    }
    if(action === "getNotify") result = getNotify();
    if(action === "ping") result = ping(data);
    if(action === "riskList") result = riskList(data);
    if(action === "riskCreateGroup") result = riskCreateGroup(data);
    if(action === "riskOffer") result = riskOffer(data);
    if(action === "riskUnits") result = riskUnits(data);
    if(action === "riskInspect") result = riskInspect(data);
    if(action === "riskCloseOffer") result = riskCloseOffer(data);
    if(action === "riskLogFor") result = riskLogFor(data);
    if(action === "riskUnitHistory") result = riskUnitHistory(data);
    if(action === "riskExport") result = riskExport(data);
    if(action === "chatSend") result = chatSend(data);
    if(action === "chatRead") result = chatRead(data);
    if(action === "chatHistory") result = chatHistory(data);
    if(action === "teamChats") result = teamChats(data);
    if(action === "teamAttendance") result = teamAttendance(data);
    if(action === "saveNotify") result = saveNotify(data);
    if(action === "testNotify") result = testNotify(data);

    // any change clears the cached lists so the next read is fresh
    if(result && result.ok && (action === "bom" ? result.write : READ_ACTIONS.indexOf(action) === -1)) dropCache_();
    // tell the Chat space (never fails the action)
    if(result && result.ok) notifyAfter_(action, data, result);
    return ContentService
      .createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);

  } catch(err) {
    // details go to the Apps Script execution log only, never to the browser
    console.error("doPost failed: " + (err && err.stack || err));
    return json_({ok:false, error:"Server error. Please try again, or ask an admin to check the Apps Script log."});
  }
}

function login(d){
  var username = String(d.username || "").trim();
  var password = String(d.password || "");
  if(!username || !password || username.length > 64 || password.length > 200)
    return {ok:false, error:"Invalid username or password"};
  var failKey = "lf_" + sha256_(username.toLowerCase()).slice(0, 40);
  var cache = CacheService.getScriptCache();
  var fails = Number(cache.get(failKey) || 0);
  if(fails >= LOGIN_MAX_FAILS)
    return {ok:false, error:"Too many failed attempts for this username. Try again in 15 minutes."};
  var allKey = "lfall_" + Math.floor(Date.now() / 60000);
  var allFails = Number(cache.get(allKey) || 0);
  if(allFails >= LOGIN_FAILS_PER_MIN)
    return {ok:false, error:"Too many failed logins right now. Wait a minute and try again."};

  migratePasswords_();
  var rows = getOrCreateSheet("Users",[]).getDataRange().getValues();
  var row = null;
  for(var i = 1; i < rows.length; i++){
    if(String(rows[i][0]).trim() === username){ row = rows[i]; break; }
  }
  // the same amount of work whether or not the user exists, so timing does not reveal usernames
  var ok = row ? verifyPassword_(password, String(row[1])) : (verifyPassword_(password, DUMMY_HASH_()) && false);
  if(!ok){
    cache.put(failKey, String(fails + 1), LOGIN_LOCK_SECS);
    cache.put(allKey, String(allFails + 1), 70);
    if(fails + 1 === LOGIN_MAX_FAILS) console.warn("Login locked for 15 minutes after " + LOGIN_MAX_FAILS + " failed attempts: " + username);
    return {ok:false, error:"Invalid username or password"};
  }
  cache.remove(failKey);
  // a password typed into the sheet by hand, or hashed with a different round count: store it hashed now
  if(!isHashed_(String(row[1])) || String(row[1]).split("$")[1] !== String(PW_ITERATIONS)){
    var ush = getOrCreateSheet("Users",[]), uv = ush.getDataRange().getValues(), ui = findUserRow_(uv, username);
    if(ui > -1) ush.getRange(ui + 1, 2).setNumberFormat("@").setValue(hashPassword_(password));
  }
  var role = String(row[2]||"inspector").trim().toLowerCase() === "admin" ? "admin" : "inspector";
  var access = parseAccess_(row[4], role);
  var s = createSession_(String(row[0]).trim(), String(row[3]||row[0]), role, access);
  var out = whoami({username:String(row[0]).trim(), name:String(row[3]||row[0]), role:role, access:access});
  out.token = s.token; out.expiresAt = s.expiresAt;
  return out;
}

/* Run from the Apps Script editor if someone keeps locking an account (the lock is per username,
 * because Apps Script cannot see who is sending the requests). Example: unlockUser("admin") */
function unlockUser(username){
  CacheService.getScriptCache().remove("lf_" + sha256_(String(username || "").trim().toLowerCase()).slice(0, 40));
  return "Unlocked " + username;
}

/* ---------------- passwords ----------------
 * Stored as  pbkdf2$<iterations>$<salt base64>$<hash base64>  (PBKDF2-HMAC-SHA256, 32-byte key).
 * Plain-text passwords left from before are converted the first time anyone logs in. */
function toArr_(b){ return Array.prototype.slice.call(b); }
function bytesOf_(str){ return toArr_(Utilities.newBlob(String(str)).getBytes()); }
function pbkdf2_(password, saltBytes, iterations){
  var pw = bytesOf_(password);
  var u = toArr_(Utilities.computeHmacSha256Signature(toArr_(saltBytes).concat([0, 0, 0, 1]), pw));
  var t = u.slice();
  for(var i = 1; i < iterations; i++){
    u = toArr_(Utilities.computeHmacSha256Signature(u, pw));
    for(var j = 0; j < t.length; j++) t[j] ^= u[j];
  }
  return t.map(function(b){ return ((b << 24) >> 24); });   // keep signed bytes for base64Encode
}
function randomBytes_(n){
  var hex = "";
  while(hex.length < n * 2) hex += Utilities.getUuid().replace(/-/g, "");
  var out = [];
  for(var i = 0; i < n; i++) out.push(((parseInt(hex.substr(i * 2, 2), 16)) << 24) >> 24);
  return out;
}
function hashPassword_(password){
  var salt = randomBytes_(16);
  return "pbkdf2$" + PW_ITERATIONS + "$" + Utilities.base64Encode(salt) + "$" +
         Utilities.base64Encode(pbkdf2_(password, salt, PW_ITERATIONS));
}
function isHashed_(stored){ return /^pbkdf2\$\d+\$[^$]+\$[^$]+$/.test(String(stored)); }
function sameText_(a, b){
  a = String(a); b = String(b);
  var diff = a.length ^ b.length;
  for(var i = 0; i < Math.max(a.length, b.length); i++) diff |= (a.charCodeAt(i) || 0) ^ (b.charCodeAt(i) || 0);
  return diff === 0;
}
function verifyPassword_(password, stored){
  stored = String(stored || "");
  if(!isHashed_(stored)) return stored !== "" && sameText_(password, stored);   // not converted yet
  var p = stored.split("$");
  var iters = Number(p[1]);
  if(!(iters >= 1 && iters <= 1000000)) return false;
  var calc = Utilities.base64Encode(pbkdf2_(password, Utilities.base64Decode(p[2]), iters));
  return sameText_(calc, p[3]);
}
var DUMMY_HASH_CACHE_ = null;
function DUMMY_HASH_(){
  if(!DUMMY_HASH_CACHE_) DUMMY_HASH_CACHE_ = "pbkdf2$" + PW_ITERATIONS + "$AAAAAAAAAAAAAAAAAAAAAA==$AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA=";
  return DUMMY_HASH_CACHE_;
}
/* Converts any plain-text password in the Users sheet to a hash (only does work when one is found). */
function migratePasswords_(){
  var sh = getOrCreateSheet("Users",[]);
  var pending = sh.getDataRange().getValues().some(function(r, i){
    return i > 0 && String(r[1] == null ? "" : r[1]) !== "" && !isHashed_(String(r[1]));
  });
  if(!pending) return 0;
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try{
    var v = sh.getDataRange().getValues(), n = 0;
    for(var i = 1; i < v.length; i++){
      var cur = String(v[i][1] == null ? "" : v[i][1]);
      if(cur !== "" && !isHashed_(cur)){
        sh.getRange(i + 1, 2).setNumberFormat("@").setValue(hashPassword_(cur));
        n++;
      }
    }
    return n;
  } finally { lock.releaseLock(); }
}

/* ---------------- cache: batches, models and BOM list are read on every page load ---------------- */
function cached_(key, secs, fresh, fn){
  var cache = CacheService.getScriptCache();
  if(!fresh){ var hit = cache.get(key); if(hit){ try { return JSON.parse(hit); } catch(e){} } }
  var val = fn();
  try { var j = JSON.stringify(val); if(val && val.ok && j.length < 95000) cache.put(key, j, secs); } catch(e){}
  return val;
}
function dropCache_(){ CacheService.getScriptCache().removeAll(["c_batches","c_models","c_bomlist"]); }
/* Everything the portal needs to start, in one request. fresh = skip the cache (Refresh button). */
function bootstrap(d){
  var fresh = !!d.fresh;
  return {ok:true, me:whoami(d._session),
          batches:cached_("c_batches", 600, fresh, getBatches),
          models:cached_("c_models", 600, fresh, getModels),
          bomList:cached_("c_bomlist", 300, fresh, getBomList)};
}

/* ---------------- request limits + input safety ---------------- */
function rateOk_(key, max, windowSecs){
  var cache = CacheService.getScriptCache();
  var bucket = key + "_" + Math.floor(Date.now() / (windowSecs * 1000));
  var n = Number(cache.get(bucket) || 0) + 1;
  cache.put(bucket, String(n), windowSecs + 5);
  return n <= max;
}
/* Text going into a sheet cell: never let it start a formula (=, +, -, @), cap its length. */
function safe_(v, maxLen){
  if(v === null || v === undefined) return "";
  if(typeof v === "number" || typeof v === "boolean" || v instanceof Date) return v;
  var t = String(v).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, "");
  if(maxLen && t.length > maxLen) t = t.substring(0, maxLen);
  if(/^[=+\-@\t\r]/.test(t)) t = "'" + t;
  return t;
}
var NAME_RE_ = /^[A-Za-z0-9][A-Za-z0-9 _.\-\/()#&]{0,79}$/;

function json_(o){
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------------- module access ---------------- */
function parseAccess_(cell, role){
  if(role === "admin") return MODULES.slice();
  var t = String(cell == null ? "" : cell).trim().toLowerCase();
  if(t === "") return DEFAULT_ACCESS.slice();
  if(t === "none") return [];
  return t.split(/[\s,;]+/).filter(function(m){ return MODULES.indexOf(m) > -1; });
}
function allowed_(sess, action){
  if(sess.role === "admin") return true;
  if(ALWAYS_ACTIONS.indexOf(action) > -1) return true;
  var m = ACTION_MODULE[action];
  return !!m && (sess.access || []).indexOf(m) > -1;
}
function moduleName_(m){
  return {bomverify:"BOM verification", fai:"FAI inspection", sampling:"Sampling inspection", reports:"Reports", createbatch:"Create batches",
          models:"Models and black dot spec", data:"Data records", bommgmt:"BOM management", quality:"Defects and CAPA"}[m] || m;
}
/* Who is signed in, and what they may use (the portal calls this on every refresh). */
function whoami(sess){
  var out = {ok:true, username:sess.username, name:sess.name, role:sess.role, access:sess.access || []};
  if(sess.role === "admin" || out.access.indexOf("bommgmt") > -1){
    out.bomSheetUrl = "https://docs.google.com/spreadsheets/d/" + (bomMigrated_() ? SS_ID : LEGACY_BOM_SS_ID) + "/edit";
  }
  return out;
}

/* ---------------- sessions ----------------
 * Sessions sheet: TokenHash | Username | Name | Role | CreatedAt | ExpiresAt | Access
 * Only a SHA-256 hash of each token is stored. */
function sha256_(s){
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(s), Utilities.Charset.UTF_8)
    .map(function(b){ return ("0" + (b & 0xff).toString(16)).slice(-2); }).join("");
}
function sessionsSheet_(){
  var sh = getSpreadsheet().getSheetByName("Sessions");
  if(!sh){
    sh = getSpreadsheet().insertSheet("Sessions");
    sh.appendRow(["TokenHash","Username","Name","Role","CreatedAt","ExpiresAt","Access"]);
    sh.setFrozenRows(1);
  }
  return sh;
}
function createSession_(username, name, role, access){
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try{
    var sh = sessionsSheet_();
    var now = new Date();
    // drop expired sessions
    var v = sh.getDataRange().getValues();
    var w = v[0].length;
    if(String(v[0][6] || "") === ""){ sh.getRange(1, 7).setValue("Access"); }
    var keep = [v[0]];
    for(var i = 1; i < v.length; i++){ if(v[i][5] instanceof Date && v[i][5] > now) keep.push(v[i]); }
    if(keep.length !== v.length){
      sh.getRange(1, 1, v.length, w).clearContent();
      sh.getRange(1, 1, keep.length, w).setValues(keep);
      if(String(v[0][6] || "") === "") sh.getRange(1, 7).setValue("Access");
    }
    var token = Utilities.getUuid().replace(/-/g,"") + Utilities.getUuid().replace(/-/g,"");
    var exp = new Date(now.getTime() + SESSION_HOURS * 3600 * 1000);
    sh.appendRow([sha256_(token), username, name, role, now, exp, (access && access.length) ? access.join(",") : "none"]);
    return {token:token, expiresAt:exp.toISOString()};
  } finally { lock.releaseLock(); }
}
function sessionFor_(token){
  token = String(token||"").trim();
  if(!token) return null;
  var h = sha256_(token);
  var cache = CacheService.getScriptCache();
  var hit = cache.get("s_" + h);
  if(hit) return JSON.parse(hit);
  var v = sessionsSheet_().getDataRange().getValues();
  for(var i = v.length - 1; i >= 1; i--){
    if(String(v[i][0]) !== h) continue;
    if(!(v[i][5] instanceof Date) || v[i][5] <= new Date()) return null;
    var role = String(v[i][3]).toLowerCase() === "admin" ? "admin" : "inspector";
    var s = {username:String(v[i][1]), name:String(v[i][2]), role:role, access:parseAccess_(v[i][6], role)};
    cache.put("s_" + h, JSON.stringify(s), 300);
    return s;
  }
  return null;
}
/* Ends every session of one user (password reset, user removed). */
function revokeSessions_(username){
  var sh = sessionsSheet_(), v = sh.getDataRange().getValues(), cache = CacheService.getScriptCache();
  for(var i = 1; i < v.length; i++){
    if(String(v[i][1]) === String(username) && v[i][5] instanceof Date && v[i][5] > new Date()){
      sh.getRange(i+1, 6).setValue(new Date(0));
      cache.remove("s_" + String(v[i][0]));
    }
  }
}
function logout(d){
  var h = sha256_(String(d.token||""));
  CacheService.getScriptCache().remove("s_" + h);
  if(d._session && d._session.username) CacheService.getScriptCache().remove(presenceKey_(d._session.username));   // no longer online
  var sh = sessionsSheet_(), v = sh.getDataRange().getValues();
  for(var i = v.length - 1; i >= 1; i--){
    if(String(v[i][0]) === h) sh.getRange(i+1, 6).setValue(new Date(0));
  }
  return {ok:true};
}

function findUserRow_(v, username){
  for(var i = 1; i < v.length; i++) if(String(v[i][0]).trim().toLowerCase() === String(username).trim().toLowerCase()) return i;
  return -1;
}
var COMMON_PW_ = ["password","password1","password12","password123","1234567890","0123456789","qwertyuiop","1q2w3e4r5t",
                  "qwerty1234","iloveyou12","welcome123","admin12345","administrator","lumio12345","inspector1","changeme123"];
function pwProblem_(pw, username){
  pw = String(pw || "");
  if(pw.length < PW_MIN_LENGTH) return "Password must be at least " + PW_MIN_LENGTH + " characters";
  if(pw.length > 200) return "Password is too long";
  var low = pw.toLowerCase();
  if(COMMON_PW_.indexOf(low) > -1 || /^(.)\1+$/.test(pw)) return "That password is too easy to guess. Choose another.";
  var u = String(username || "").trim().toLowerCase();
  if(u.length >= 3 && low.indexOf(u) > -1) return "The password must not contain the username.";
  return "";
}
function addUser(d){
  var username = String(d.username || "").trim(), name = String(d.name || "").trim();
  var role = String(d.role || "inspector").toLowerCase();
  if(!/^[A-Za-z0-9._-]{3,32}$/.test(username)) return {ok:false, error:"Username: 3 to 32 letters, numbers, dot, dash or underscore"};
  if(!name || name.length > 80) return {ok:false, error:"Full name is required (up to 80 characters)"};
  if(["inspector","admin"].indexOf(role) === -1) return {ok:false, error:"Role must be inspector or admin"};
  var p = pwProblem_(d.password, username); if(p) return {ok:false, error:p};
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try{
    var sh = getOrCreateSheet("Users",[]);
    if(findUserRow_(sh.getDataRange().getValues(), username) > -1) return {ok:false, error:"Username " + username + " already exists"};
    var acc = Array.isArray(d.access) ? MODULES.filter(function(m){ return d.access.indexOf(m) > -1; }) : DEFAULT_ACCESS.slice();
    if(String(sh.getRange(1, 5).getValue() || "") === "") sh.getRange(1, 5).setValue("Access");
    sh.appendRow([username, hashPassword_(String(d.password)), role, safe_(name, 80), acc.length ? acc.join(",") : "none"]);
    sh.getRange(sh.getLastRow(), 2).setNumberFormat("@");
    return {ok:true};
  } finally { lock.releaseLock(); }
}
function listUsers(){
  var v = getOrCreateSheet("Users",[]).getDataRange().getValues(), out = [];
  for(var i = 1; i < v.length; i++){
    if(String(v[i][0]).trim() === "") continue;
    var role = String(v[i][2]||"inspector").trim().toLowerCase() === "admin" ? "admin" : "inspector";
    out.push({username:String(v[i][0]).trim(), name:String(v[i][3]||""), role:role, access:parseAccess_(v[i][4], role)});
  }
  return {ok:true, users:out, modules:MODULES};
}
/* Admin: set a user's role and modules. Signed-in sessions of that user change at once. */
function setUserAccess(d){
  var role = String(d.role || "inspector").toLowerCase();
  if(["inspector","admin"].indexOf(role) === -1) return {ok:false, error:"Role must be inspector or admin"};
  var list = Array.isArray(d.access) ? d.access.map(String) : [];
  for(var k = 0; k < list.length; k++) if(MODULES.indexOf(list[k]) === -1) return {ok:false, error:"Unknown module " + list[k]};
  var access = MODULES.filter(function(m){ return list.indexOf(m) > -1; });
  var me = d._session.username;
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try{
    var sh = getOrCreateSheet("Users",[]), v = sh.getDataRange().getValues();
    if(String(v[0][4] || "") === "") sh.getRange(1, 5).setValue("Access");
    var i = findUserRow_(v, d.username);
    if(i < 0) return {ok:false, error:"User not found"};
    var uname = String(v[i][0]).trim();
    var oldRole = String(v[i][2]||"").trim().toLowerCase() === "admin" ? "admin" : "inspector";
    if(uname.toLowerCase() === String(me).toLowerCase() && role !== "admin") return {ok:false, error:"You cannot remove your own admin role"};
    if(oldRole === "admin" && role !== "admin"){
      var admins = 0;
      for(var r = 1; r < v.length; r++) if(String(v[r][2]||"").trim().toLowerCase() === "admin" && String(v[r][0]).trim() !== "") admins++;
      if(admins < 2) return {ok:false, error:"There must be at least one admin"};
    }
    sh.getRange(i + 1, 3).setValue(role);
    sh.getRange(i + 1, 5).setValue(access.length ? access.join(",") : "none");
    // update live sessions of this user
    var ss = sessionsSheet_(), sv = ss.getDataRange().getValues(), cache = CacheService.getScriptCache();
    for(var j = 1; j < sv.length; j++){
      if(String(sv[j][1]) !== uname) continue;
      ss.getRange(j + 1, 4).setValue(role);
      ss.getRange(j + 1, 7).setValue(access.length ? access.join(",") : "none");
      cache.remove("s_" + String(sv[j][0]));
    }
    return {ok:true, role:role, access:parseAccess_(access.length ? access.join(",") : "none", role)};
  } finally { lock.releaseLock(); }
}
function resetPassword(d){
  var p = pwProblem_(d.password, d.username); if(p) return {ok:false, error:p};
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try{
    var sh = getOrCreateSheet("Users",[]), v = sh.getDataRange().getValues();
    var i = findUserRow_(v, d.username);
    if(i < 0) return {ok:false, error:"User not found"};
    sh.getRange(i + 1, 2).setNumberFormat("@").setValue(hashPassword_(String(d.password)));
    revokeSessions_(String(v[i][0]).trim());
    return {ok:true};
  } finally { lock.releaseLock(); }
}
function deleteUser(d){
  var me = d._session ? d._session.username : "";
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try{
    var sh = getOrCreateSheet("Users",[]), v = sh.getDataRange().getValues();
    var i = findUserRow_(v, d.username);
    if(i < 0) return {ok:false, error:"User not found"};
    var uname = String(v[i][0]).trim();
    if(uname.toLowerCase() === String(me).toLowerCase()) return {ok:false, error:"You cannot remove your own account"};
    sh.deleteRow(i + 1);
    revokeSessions_(uname);
    return {ok:true};
  } finally { lock.releaseLock(); }
}
function changePassword(d){
  var me = d._session.username;
  var p = pwProblem_(d.newPassword, me); if(p) return {ok:false, error:p};
  var failKey = "cp_" + sha256_(me.toLowerCase()).slice(0, 40), cache = CacheService.getScriptCache();
  var fails = Number(cache.get(failKey) || 0);
  if(fails >= LOGIN_MAX_FAILS) return {ok:false, error:"Too many wrong attempts. Try again in 15 minutes."};
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try{
    var sh = getOrCreateSheet("Users",[]), v = sh.getDataRange().getValues();
    var i = findUserRow_(v, me);
    if(i < 0) return {ok:false, error:"User not found"};
    if(!verifyPassword_(String(d.currentPassword || ""), String(v[i][1]))){
      cache.put(failKey, String(fails + 1), LOGIN_LOCK_SECS);
      return {ok:false, error:"Current password is wrong"};
    }
    cache.remove(failKey);
    sh.getRange(i + 1, 2).setNumberFormat("@").setValue(hashPassword_(String(d.newPassword)));
    revokeSessions_(String(v[i][0]).trim());
    var s = createSession_(String(v[i][0]).trim(), d._session.name, d._session.role, d._session.access);
    return {ok:true, token:s.token, expiresAt:s.expiresAt};
  } finally { lock.releaseLock(); }
}

function getBatches(){
  var sheet = getOrCreateSheet("Batches",[]);
  var rows  = sheet.getDataRange().getValues();
  var out   = [];
  var drafts = bomDraftSummaries_();
  var openHolds = {}; unitHoldRows_().forEach(function(x){ if(x.status === "On hold"){ var k = x.batch + "||" + x.lot; (openHolds[k] = openHolds[k] || []).push(x.serial); } });
  for(var i = 1; i < rows.length; i++){
    var r = rows[i];
    var rawPM = String(r[12]||"").replace(/^'/,'');
    if(rawPM && rawPM.length===3) rawPM = '0'+rawPM;
    var rawPM2 = String(r[14]||"").replace(/^'/,'');
    if(rawPM2 && rawPM2.length===3) rawPM2 = '0'+rawPM2;
    out.push({
      batchName     : String(r[0]||""),
      lotNumber     : String(r[1]||""),
      lotSize       : Number(r[2])||FIXED_LOT,
      sampleSize    : Number(r[3])||FIXED_SAMPLE,
      bdMax         : Number(r[4])||0,
      status        : String(r[5]||"Open"),
      createdBy     : String(r[6]||""),
      createdAt     : r[7] ? r[7].toString() : "",
      result        : String(r[8]||""),
      batchQty      : Number(r[9])||0,
      totalLots     : Number(r[10])||0,
      model         : String(r[11]||""),
      prodMonthCode : rawPM,
      fgPassQty     : isNaN(Number(r[13])) ? 0 : Number(r[13]),
      prodMonthCode2: rawPM2,
      bomStatus     : String(r[COL_BOM_STATUS-1]||""),
      bomVerId      : String(r[COL_BOM_VER-1]||""),
      bomRev        : String(r[COL_BOM_REV-1] === undefined ? "" : r[COL_BOM_REV-1]).trim(),
      riskGroup     : String(r[COL_RISK-1] || "").trim(),
      faiStatus     : String(r[COL_FAI_STATUS-1]||""),
      round         : Number(r[COL_ROUND-1]) || 1,
      reofferSerials: String(r[COL_REOFFER-1]||"").split(",").map(function(x){ return x.trim(); }).filter(String),
      bomDraft      : drafts[String(r[0]||"")] || null,
      unitHolds     : openHolds[String(r[0]||"") + "||" + String(r[1]||"")] || []
    });
  }
  return {ok:true, batches:out};
}

function createBatch(d){
  var batchName = String(d.batchName||d.kitName||"").trim();
  var batchQty  = parseInt(d.batchQty||d.kitSize)||0;
  var model     = String(d.model||"");
  var pm        = String(d.prodMonthCode||"");
  var pm2       = String(d.prodMonthCode2||"");
  var by        = safe_(String(d.createdBy||""), 64);

  if(!batchName) return {ok:false, error:"Batch Name is required"};
  if(!NAME_RE_.test(batchName)) return {ok:false, error:"Batch Name: up to 80 letters, numbers, spaces and _ - . / ( ) # &, starting with a letter or number"};
  if(batchQty < 1 || batchQty > 1000000) return {ok:false, error:"Batch Quantity must be between 1 and 1000000"};
  if(pm && !/^\d{4}$/.test(pm)) return {ok:false, error:"Production month is not valid"};
  if(pm2 && !/^\d{4}$/.test(pm2)) return {ok:false, error:"Production month 2 is not valid"};
  var existing = getOrCreateSheet("Batches",[]).getDataRange().getValues();
  for(var x = 1; x < existing.length; x++)
    if(String(existing[x][0]).trim().toLowerCase() === batchName.toLowerCase()) return {ok:false, error:"A batch named " + batchName + " already exists"};
  var spec = findModel_(model);
  if(!spec) return {ok:false, error:"Model \"" + model + "\" not found. Add it in Models first."};
  var bdMax = spec.maxD;

  var fullLots  = Math.floor(batchQty / FIXED_LOT);
  var remainder = batchQty % FIXED_LOT;
  var total     = fullLots + (remainder > 0 ? 1 : 0);
  var sheet     = getOrCreateSheet("Batches",[]);
  ensureStageHeaders_(sheet);
  var now       = new Date();

  for(var i = 1; i <= fullLots; i++){
    sheet.appendRow([
      batchName,
      batchName + " Lot " + i,
      FIXED_LOT, FIXED_SAMPLE, bdMax, "Open", by, now, "",
      batchQty, total, model, "'" + pm, "", "'" + pm2, "Pending", "", ""
    ]);
  }

  if(remainder > 0){
    sheet.appendRow([
      batchName,
      batchName + " Lot " + (fullLots + 1),
      remainder, Math.min(FIXED_SAMPLE, remainder), bdMax, "Open", by, now, "",
      batchQty, total, model, "'" + pm, "", "'" + pm2, "Pending", "", ""
    ]);
  }

  return {ok:true, lotsCreated:total, batchQty:batchQty};
}

function updateLot(d){
  var sheet = getOrCreateSheet("Batches",[]);
  var rows  = sheet.getDataRange().getValues();
  for(var i = 1; i < rows.length; i++){
    if(rows[i][0] === d.batchName && rows[i][1] === d.lotNumber){
      if(d.status !== undefined && LOT_STATUSES.indexOf(String(d.status)) === -1) return {ok:false, error:"Status must be Open, Hold, Reoffered or Closed"};
      if(d.bdMax !== undefined && (isNaN(Number(d.bdMax)) || Number(d.bdMax) < 0)) return {ok:false, error:"Black dot limit is not valid"};
      if(d.model !== undefined && !findModel_(d.model)) return {ok:false, error:"Model not found"};
      if(d.prodMonthCode !== undefined && !/^'?\d{0,4}$/.test(String(d.prodMonthCode))) return {ok:false, error:"Production month is not valid"};
      if(d.prodMonthCode2 !== undefined && !/^'?\d{0,4}$/.test(String(d.prodMonthCode2))) return {ok:false, error:"Production month 2 is not valid"};
      if(d.status        !== undefined) sheet.getRange(i+1, 6).setValue(String(d.status));
      if(d.bdMax         !== undefined) sheet.getRange(i+1, 5).setValue(Number(d.bdMax));
      if(d.model         !== undefined) sheet.getRange(i+1, 12).setValue(safe_(d.model, 80));
      if(d.prodMonthCode !== undefined) sheet.getRange(i+1, 13).setValue(safe_(d.prodMonthCode, 5));
      if(d.prodMonthCode2!== undefined) sheet.getRange(i+1, 15).setValue(safe_(d.prodMonthCode2, 5));
      return {ok:true};
    }
  }
  return {ok:false, error:"Lot not found"};
}

function deleteBatch(d){
  var sheet = getOrCreateSheet("Batches",[]);
  var rows  = sheet.getDataRange().getValues();
  for(var i = rows.length - 1; i >= 1; i--){
    if(rows[i][0] === d.batchName) sheet.deleteRow(i + 1);
  }
  return {ok:true};
}

function deleteLot(d){
  var sheet = getOrCreateSheet("Batches",[]);
  var rows  = sheet.getDataRange().getValues();
  for(var i = rows.length - 1; i >= 1; i--){
    if(rows[i][0] === d.batchName && rows[i][1] === d.lotNumber){
      sheet.deleteRow(i + 1);
      return {ok:true};
    }
  }
  return {ok:false, error:"Lot not found"};
}

function checkSerial(d){
  var sn = normSerial_(d.serial);
  if(!sn) return {ok:true, exists:false};
  var bn = String(d.batchName||""), ln = String(d.lotNumber||"");
  var master = getOrCreateSheet("Master",[]);
  var last = master.getLastRow();
  if(last < 2) return {ok:true, exists:false};
  // search only the serial column for the exact value (much faster than reading the whole sheet)
  var hits = master.getRange(2, 5, last - 1, 1).createTextFinder(sn).matchEntireCell(true).findAll();
  var sameLot = false;
  for(var i = 0; i < hits.length; i++){
    var row = master.getRange(hits[i].getRow(), 3, 1, 2).getValues()[0];
    if(bn && String(row[0]) === bn && String(row[1]) === ln){ sameLot = true; continue; }
    return {ok:true, exists:true, batch:row[0], lot:row[1]};
  }
  return {ok:true, exists:false, sameLot:sameLot};
}

function submitLot(d){
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try{ return submitLotLocked_(d); } finally { lock.releaseLock(); }
}
function lotRowOf_(bRows, batchName, lotNumber){
  for(var i = 1; i < bRows.length; i++)
    if(String(bRows[i][0]) === String(batchName) && String(bRows[i][1]) === String(lotNumber)) return i;
  return -1;
}
/* Lots are inspected in sequence: a lot's first inspection needs every lower-numbered lot of the batch
   to be inspected (no longer Open). Held and reoffered lots can be reinspected at any time. */
function lotNo_(name){ var m = String(name || "").match(/Lot\s+(\d+)\s*$/i); return m ? Number(m[1]) : null; }
function earlierOpenLot_(bRows, batchName, lotNumber){
  var n = lotNo_(lotNumber); if(n == null) return "";
  var best = null, bestName = "";
  for(var i = 1; i < bRows.length; i++){
    if(String(bRows[i][0]) !== String(batchName) || String(bRows[i][5]) !== "Open") continue;
    var k = lotNo_(bRows[i][1]);
    if(k != null && k < n && (best == null || k < best)){ best = k; bestName = String(bRows[i][1]); }
  }
  return bestName;
}
function sequenceError_(bRows, batchName, lotNumber){
  var prev = earlierOpenLot_(bRows, batchName, lotNumber);
  return prev ? "Lots are inspected in sequence. Inspect " + prev + " first; " + lotNumber + " opens after it." : "";
}
function logLot_(batch, lot, round, event, details, by){
  var sh = getOrCreateSheet("LotHistory", ["Time","Batch","Lot","Round","Event","Details","By"]);
  sh.appendRow([new Date(), safe_(batch, 80), safe_(lot, 100), round, event, safe_(details, 1000), safe_(by, 80)]);
}
function mmyy_(v){ var t = String(v == null ? "" : v).replace(/^'/, "").trim(); if(/^\d{3}$/.test(t)) t = "0" + t; return /^\d{4}$/.test(t) ? t : ""; }
/* Serial: 15 digits = model code (4) + production month MMYY (one of the batch months) + unit number (7) */
function serialFormatError_(s, code, months){
  if(!/^\d{15}$/.test(s)) return "serial must be exactly 15 digits";
  if(s.substring(0,4) !== code4_(code)) return "model code must be " + code4_(code);
  var mm = Number(s.substring(4,6));
  if(mm < 1 || mm > 12) return "month digits must be 01 to 12";
  if(months.length && months.indexOf(s.substring(4,8)) < 0) return "production month must be " + months.join(" or ");
  return "";
}
/* Black dot, same order as the inspection screen: no dot / not visible at 2 m pass; D > fail D, N > max N,
   DS < min DS (N > 1) fail; D <= OK D passes; otherwise the chosen area's spot limit decides. */
function judgeBlackDot_(b, spec){
  if(b.noDot) return {ok:true, reason:"No Black Dot"};
  if(!b.visible) return {ok:true, reason:"Not visible at 2m"};
  var D = parseFloat(b.D), N = parseInt(b.N, 10), DS = parseFloat(b.DS);
  if(!(D > 0)) return {incomplete:true, reason:"Enter D (mm)"};
  if(!(N >= 1)) return {incomplete:true, reason:"Enter N (spots)"};
  if(N > 1 && !(DS >= 0)) return {incomplete:true, reason:"Enter DS (mm)"};
  var ds = N > 1 ? ", DS=" + DS + "mm" : "";
  if(D > spec.maxD) return {ok:false, reason:"D=" + D + "mm > " + spec.maxD + "mm — FAIL"};
  if(N > spec.maxN) return {ok:false, reason:"N=" + N + " > " + spec.maxN + " — FAIL"};
  if(N > 1 && DS < spec.minDS) return {ok:false, reason:"DS=" + DS + "mm < " + spec.minDS + "mm — FAIL"};
  if(D <= spec.smallD) return {ok:true, reason:"D=" + D + "mm ≤ " + spec.smallD + "mm, N=" + N + ds + " — OK"};
  var area = b.area === "B" || b.area === "A+B" ? b.area : "A";
  var lim = area === "A" ? spec.nA : area === "B" ? spec.nB : spec.nAB;
  if(N <= lim) return {ok:true, reason:"D=" + D + "mm in Area " + area + ", N=" + N + "≤" + lim + ds + " — OK"};
  return {ok:false, reason:"Area " + area + ": N=" + N + ">" + lim + " — FAIL"};
}
function judgeSample_(u, spec){
  var bd = judgeBlackDot_(u.bdIn || {}, spec);
  if(bd.incomplete) return {incomplete:true, reason:bd.reason};
  var pass = String(u.aes) === "Pass" && String(u.general) === "Pass" && String(u.func) === "Pass" && String(u.screen) === "Pass" && bd.ok;
  return {result: pass ? "Pass" : "Fail", reason: bd.ok ? "" : bd.reason, bdText: bd.reason};
}
/* Any defective sample puts the whole lot on HOLD straight away (submitted with the samples inspected so far).
   PASS needs every sample inspected and none defective. */
function submitLotLocked_(d){
  var bsh   = getOrCreateSheet("Batches",[]);
  ensureStageHeaders_(bsh);
  var bRows = bsh.getDataRange().getValues();
  var lotRow = lotRowOf_(bRows, d.batchName, d.lotNumber);
  if(lotRow < 0) return {ok:false, error:"Lot not found. Refresh and try again."};
  var status = String(bRows[lotRow][5]);
  if(status === 'Closed') return {ok:false, error:'This lot is already submitted and closed. Duplicate submission blocked.'};
  var riskErr = riskBlock_(bRows[lotRow]); if(riskErr) return {ok:false, error:riskErr};
  if(status === 'Hold') return {ok:false, error:'This lot is on hold. Record the rework data to reoffer it.'};
  // Flow gate: sampling needs BOM verification passed (or waived) for batches created with the flow
  var bs = String(bRows[lotRow][COL_BOM_STATUS-1]||"");
  if(bs === "Pending" || bs === "Failed")
    return {ok:false, error:"BOM verification for " + d.batchName + " is " + (bs === "Pending" ? "not done yet" : "failed") + ". Sampling can start after BOM verification passes."};
  if(status === "Open"){ var seqErr = sequenceError_(bRows, d.batchName, d.lotNumber); if(seqErr) return {ok:false, error:seqErr}; }

  var lotResult = String(d.lotResult||"");
  if(lotResult !== "PASS" && lotResult !== "HOLD") return {ok:false, error:"Lot result must be PASS or HOLD"};
  var round = Number(bRows[lotRow][COL_ROUND-1]) || 1;
  var lotSize = Number(bRows[lotRow][2]) || FIXED_LOT;
  var sampleSize = Number(bRows[lotRow][3]) || FIXED_SAMPLE;
  var units = Array.isArray(d.units) ? d.units : [];
  var pf = function(v){ return String(v) === "Pass" ? "Pass" : "Fail"; };
  // The server applies the rules itself: serial format, checkpoints and black dot limits of the lot's model
  var spec = findModel_(String(bRows[lotRow][11]||""));
  if(!spec) return {ok:false, error:"Model of this lot is not in Models. Ask an admin to add it."};
  var months = [bRows[lotRow][12], bRows[lotRow][14]].map(mmyy_).filter(String);
  for(var q = 0; q < units.length; q++){
    var uq = units[q] || {};
    var se = serialFormatError_(normSerial_(uq.serial), spec.code, months);
    if(se) return {ok:false, error:"Sample " + (q+1) + " (" + normSerial_(uq.serial) + "): " + se};
    if(!uq.bdIn) return {ok:false, error:"This page is out of date. Reload it (your draft is kept) and submit again."};
    var j = judgeSample_(uq, spec);
    if(j.incomplete) return {ok:false, error:"Sample " + (q+1) + ": black dot entry is not complete (" + j.reason + ")"};
    if(j.result !== pf(uq.sampleResult)) return {ok:false, error:"Sample " + (q+1) + ": the result sent (" + pf(uq.sampleResult) + ") does not match the rules (" + j.result + (j.reason ? ", " + j.reason : "") + "). Reload the page and check it."};
    uq.sampleResult = j.result;
    if(uq.bdIn.noDot) uq.bd = "No BD"; else if(!uq.bdIn.visible) uq.bd = "Not visible @2m"; else uq.bd = j.bdText;
  }
  var defective = units.filter(function(u){ return pf(u && u.sampleResult) === "Fail"; }).length;
  // Reoffer: a picked unit that is not available is put on hold (with a reason) and an alternate unit is inspected in its place
  var needAll = String(bRows[lotRow][COL_REOFFER-1]||"").split(",").map(function(x){ return normSerial_(x); }).filter(String);
  var held = Array.isArray(d.heldUnits) ? d.heldUnits.slice(0, 13) : [], heldSet = {};
  for(var hu = 0; hu < held.length; hu++){
    var hs = normSerial_(held[hu] && held[hu].serial), why = cleanStr_(held[hu] && held[hu].reason, 300).trim();
    if(needAll.indexOf(hs) < 0) return {ok:false, error:"Only units picked for this reoffer can be put on hold (" + hs + ")."};
    if(!why) return {ok:false, error:"Give the reason why unit " + hs + " is not available."};
    if(units.some(function(u){ return normSerial_(u && u.serial) === hs; })) return {ok:false, error:"Unit " + hs + " is inspected in this round, so it cannot also be on hold."};
    heldSet[hs] = {reason:why, alternate:normSerial_(held[hu].alternate)};
  }
  if(lotResult === "PASS"){
    if(units.length !== sampleSize) return {ok:false, error:"Expected " + sampleSize + " samples, got " + units.length};
    if(defective) return {ok:false, error:"A defective sample puts the lot on hold; it cannot pass."};
    var need = String(bRows[lotRow][COL_REOFFER-1]||"").split(",").map(function(x){ return normSerial_(x); }).filter(String);
    var got = {}; units.forEach(function(u){ got[normSerial_(u.serial)] = true; });
    var missing = need.filter(function(x){ return !got[x] && !heldSet[x]; });
    if(missing.length) return {ok:false, error:"The reoffer must include these reworked units, or put them on hold with a reason: " + missing.join(", ")};
  } else {
    if(!defective) return {ok:false, error:"Hold needs at least one defective sample."};
    if(units.length < 1 || units.length > sampleSize) return {ok:false, error:"Between 1 and " + sampleSize + " samples expected"};
  }
  var fgPassQty = lotResult === "PASS" ? Math.max(0, lotSize - Object.keys(heldSet).length) : 0;

  var master = getOrCreateSheet("Master",[]);
  if(master.getRange(1, 19).getValue() === "") master.getRange(1, 19).setValue("BDSpec");
  if(master.getRange(1, MASTER_ROUND_COL).getValue() === "") master.getRange(1, MASTER_ROUND_COL).setValue("Round");

  // Rule: a serial number is recorded only once, except when the same lot re-inspects it after rework
  var seen = {}, existing = {}, clash = [];
  var mRows = master.getDataRange().getValues();
  var thisBatch = String(bRows[lotRow][0]), thisLot = String(bRows[lotRow][1]);
  for(var x = 1; x < mRows.length; x++){
    var sx = normSerial_(mRows[x][4]);
    if(!sx) continue;
    var same = String(mRows[x][2]) === thisBatch && String(mRows[x][3]) === thisLot;
    var rx = Number(mRows[x][MASTER_ROUND_COL-1]) || 1;
    if(same && rx < round) continue;              // inspected in an earlier round of this lot: fine
    if(!existing[sx]) existing[sx] = String(mRows[x][3]||"");
  }
  for(var k = 0; k < units.length; k++){
    var su = normSerial_(units[k] && units[k].serial);
    if(!/^[A-Z0-9]{1,40}$/.test(su)) return {ok:false, error:"Sample " + (k+1) + ": serial number is missing or not valid"};
    if(seen[su]) clash.push(su + " (repeated in this lot)");
    else if(existing[su]) clash.push(su + " (already recorded in " + existing[su] + ")");
    seen[su] = true;
  }
  if(clash.length) return {ok:false, error:"Duplicate serial number, nothing was saved: " + clash.join(", ")};

  var out = units.map(function(u){
    var ts = u.inspectedAt ? new Date(u.inspectedAt) : new Date();
    if(isNaN(ts.getTime()) || ts > new Date(Date.now() + 86400000)) ts = new Date();
    return [ts, safe_(d.inspector, 80), thisBatch, thisLot, safe_(normSerial_(u.serial), 40),
      pf(u.aes), pf(u.general), pf(u.func), pf(u.screen), safe_(u.bd, 300),
      safe_(u.remark, 500), pf(u.sampleResult), lotResult,
      Number(bRows[lotRow][9]) || "", Number(bRows[lotRow][10]) || "",
      safe_(bRows[lotRow][11], 80), safe_(d.prodMonthCode, 5), fgPassQty,
      safe_(d.bdSpec, 500), round];
  });
  master.getRange(master.getLastRow() + 1, 1, out.length, out[0].length).setValues(out);

  var heldList = Object.keys(heldSet);
  if(heldList.length){
    var uh = unitHoldSheet_(), base = uh.getLastRow();
    heldList.forEach(function(sn, k){
      uh.appendRow(["UH-" + Utilities.formatDate(new Date(), TZ, "yyMMddHHmmss") + "-" + (k + 1), new Date(), thisBatch, thisLot, round, "'" + sn,
                    safe_(heldSet[sn].reason, 300), "On hold", safe_(d.inspector, 80), "'" + heldSet[sn].alternate, "", "", "", "", ""]);
      logLot_(thisBatch, thisLot, round, "Unit on hold", sn + " not available for the reoffer (" + heldSet[sn].reason + "); alternate " + (heldSet[sn].alternate || "-") + " inspected", d.inspector);
    });
  }
  if(lotResult === "PASS"){
    bsh.getRange(lotRow+1, 6).setValue("Closed");
    bsh.getRange(lotRow+1, 9).setValue("PASS");
    bsh.getRange(lotRow+1, 14).setValue(fgPassQty);
    bsh.getRange(lotRow+1, COL_REOFFER).setValue("");
    logLot_(thisBatch, thisLot, round, "Passed", units.length + " samples, none defective" + (round > 1 ? " (reoffer)" : "") + (heldList.length ? "; " + heldList.length + " unit(s) on hold, FG released " + fgPassQty : ""), d.inspector);
  } else {
    bsh.getRange(lotRow+1, 6).setValue("Hold");
    bsh.getRange(lotRow+1, 9).setValue("HOLD");
    bsh.getRange(lotRow+1, 14).setValue(0);
    var bad = units.filter(function(u){ return pf(u.sampleResult) === "Fail"; }).map(function(u){ return normSerial_(u.serial); });
    logLot_(thisBatch, thisLot, round, "Hold", "Defective: " + bad.join(", ") + " (" + units.length + " samples inspected)", d.inspector);
  }
  return {ok:true, result:lotResult, round:round};
}

/* Rework of a lot on hold. Saves every reworked unit against its inspection check point,
   then reoffers the lot: the defective sample units always go into the new sample,
   the rest are picked at random from the reworked units; any slots left are scanned fresh. */
function recordRework(d){
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try{
    var bsh = getOrCreateSheet("Batches",[]);
    ensureStageHeaders_(bsh);
    var bRows = bsh.getDataRange().getValues();
    var lotRow = lotRowOf_(bRows, d.batchName, d.lotNumber);
    if(lotRow < 0) return {ok:false, error:"Lot not found. Refresh and try again."};
    var riskErr = riskBlock_(bRows[lotRow]); if(riskErr) return {ok:false, error:riskErr};
    if(String(bRows[lotRow][5]) !== "Hold") return {ok:false, error:"Only a lot on hold can be reworked."};
    var thisBatch = String(bRows[lotRow][0]), thisLot = String(bRows[lotRow][1]);
    var round = Number(bRows[lotRow][COL_ROUND-1]) || 1;
    var sampleSize = Number(bRows[lotRow][3]) || FIXED_SAMPLE;
    var lotSize = Number(bRows[lotRow][2]) || FIXED_LOT;

    var items = Array.isArray(d.items) ? d.items : [];
    var count = parseInt(d.unitsReworked, 10);
    if(!(count >= 1)) return {ok:false, error:"Enter the number of units reworked."};
    if(count > lotSize) return {ok:false, error:"Units reworked cannot be more than the lot size (" + lotSize + ")."};
    if(items.length !== count) return {ok:false, error:"You entered " + count + " units reworked but listed " + items.length + " serial numbers. They must match."};
    var seen = {}, clean = [];
    for(var i = 0; i < items.length; i++){
      var it = items[i] || {}, sn = normSerial_(it.serial);
      if(!/^[A-Z0-9]{1,40}$/.test(sn)) return {ok:false, error:"Row " + (i+1) + ": serial number is missing or not valid"};
      if(seen[sn]) return {ok:false, error:"Serial " + sn + " is listed twice"};
      seen[sn] = true;
      var cp = String(it.checkpoint||"");
      if(CHECKPOINTS.indexOf(cp) === -1) return {ok:false, error:"Row " + (i+1) + ": choose the inspection check point"};
      var st = String(it.status||"");
      if(UNIT_STATUSES.indexOf(st) === -1) return {ok:false, error:"Row " + (i+1) + ": choose the unit status"};
      if(!String(it.defect||"").trim()) return {ok:false, error:"Row " + (i+1) + ": describe the defect"};
      if(!String(it.action||"").trim()) return {ok:false, error:"Row " + (i+1) + ": describe the rework done"};
      clean.push({serial:sn, checkpoint:cp, defect:String(it.defect), action:String(it.action), status:st});
    }

    // defective sample units of this round must all be in the rework list
    var mRows = getOrCreateSheet("Master",[]).getDataRange().getValues(), bad = [];
    for(var m = 1; m < mRows.length; m++){
      if(String(mRows[m][2]) !== thisBatch || String(mRows[m][3]) !== thisLot) continue;
      if((Number(mRows[m][MASTER_ROUND_COL-1]) || 1) !== round) continue;
      if(String(mRows[m][11]) === "Fail") bad.push(normSerial_(mRows[m][4]));
    }
    var notListed = bad.filter(function(x){ return !seen[x]; });
    if(notListed.length) return {ok:false, error:"Add the defective sample units to the rework list: " + notListed.join(", ")};

    // reoffer sample: defective units first (unless scrapped), then random reworked units
    var byS = {}; clean.forEach(function(c){ byS[c.serial] = c; });
    var must = bad.filter(function(x){ return byS[x] && byS[x].status !== "Scrapped"; });
    var pool = clean.filter(function(c){ return c.status !== "Scrapped" && must.indexOf(c.serial) === -1; }).map(function(c){ return c.serial; });
    for(var p = pool.length - 1; p > 0; p--){ var q = Math.floor(Math.random() * (p + 1)); var t = pool[p]; pool[p] = pool[q]; pool[q] = t; }
    var pick = must.concat(pool).slice(0, sampleSize);

    var rid = "RW-" + Utilities.formatDate(new Date(), TZ, "yyyyMMdd-HHmmss");
    var rsh = getOrCreateSheet("Rework", ["ReworkID","Time","Batch","Lot","Round","UnitsReworked","SerialNumber","CheckPoint","Defect","ReworkAction","UnitStatus","InReoffer","Remarks","By"]);
    var now = new Date();
    var rows = clean.map(function(c){
      return [rid, now, safe_(thisBatch, 80), safe_(thisLot, 100), round, count, "'" + c.serial, c.checkpoint, safe_(c.defect, 300),
              safe_(c.action, 300), c.status, pick.indexOf(c.serial) > -1 ? "Yes" : "No", safe_(d.remarks||"", 500), safe_(d.inspector, 80)];
    });
    rsh.getRange(rsh.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);

    bsh.getRange(lotRow+1, 6).setValue("Reoffered");
    bsh.getRange(lotRow+1, 9).setValue("");
    bsh.getRange(lotRow+1, COL_ROUND).setValue(round + 1);
    bsh.getRange(lotRow+1, COL_REOFFER).setValue(pick.join(","));
    var scrapped = clean.filter(function(c){ return c.status === "Scrapped"; }).length;
    logLot_(thisBatch, thisLot, round, "Rework", rid + ": " + count + " units reworked" + (scrapped ? ", " + scrapped + " scrapped" : ""), d.inspector);
    logLot_(thisBatch, thisLot, round + 1, "Reoffered", pick.length + " units picked (" + must.length + " defective" + (pick.length < sampleSize ? ", " + (sampleSize - pick.length) + " to scan fresh" : "") + ")", d.inspector);
    return {ok:true, reworkId:rid, round:round + 1, reoffer:pick, fresh:sampleSize - pick.length};
  } finally { lock.releaseLock(); }
}

/* Offered quantity of a lot (1 to 90), changeable any time before the lot is inspected.
   Fewer units: the lot keeps only the offered units (13 samples, or all if fewer);
   the units not offered go back to the batch: every untouched open lot is recalculated into lots of 90 plus
   one remainder lot, and those lots are renumbered into the free lot numbers. Lots already inspected keep
   their numbers and data. */
function lotNum_(ln){ var m = String(ln).match(/(\d+)\s*$/); return m ? Number(m[1]) : 0; }
function setOfferedQty(d){
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try{
    var bsh = getOrCreateSheet("Batches",[]);
    ensureStageHeaders_(bsh);
    var v = bsh.getDataRange().getValues();
    var lotRow = lotRowOf_(v, d.batchName, d.lotNumber);
    if(lotRow < 0) return {ok:false, error:"Lot not found. Refresh and try again."};
    var riskErr = riskBlock_(v[lotRow]); if(riskErr) return {ok:false, error:riskErr};
    var batch = String(v[lotRow][0]);
    var qty = parseInt(d.qty, 10), size = Number(v[lotRow][2]) || FIXED_LOT;
    if(!(qty >= 1) || qty > FIXED_LOT) return {ok:false, error:"Offered quantity must be between 1 and " + FIXED_LOT + "."};
    if(qty === size) return {ok:false, error:"The lot already has " + size + " units."};

    // which lots of this batch are untouched (never inspected, never reworked)
    var inspected = {};
    var m = getOrCreateSheet("Master",[]).getDataRange().getValues();
    for(var i = 1; i < m.length; i++) if(String(m[i][2]) === batch) inspected[String(m[i][3])] = true;
    // other lots whose offered quantity was set keep their size and number when the batch is recalculated
    var offered = {};
    var hs = getSpreadsheet().getSheetByName("LotHistory");
    if(hs){ var hv = hs.getDataRange().getValues(); for(var j = 1; j < hv.length; j++) if(String(hv[j][1]) === batch && String(hv[j][4]) === "Offered") offered[String(hv[j][2])] = true; }
    var untouched = function(r){
      return String(r[5]) === "Open" && String(r[8]||"") === "" && (Number(r[COL_ROUND-1]) || 1) === 1 &&
             String(r[COL_REOFFER-1]||"") === "" && !inspected[String(r[1])];
    };
    if(!untouched(v[lotRow])) return {ok:false, error:"The offered quantity can only be changed before the lot is inspected."};
    var seqErr = sequenceError_(v, d.batchName, d.lotNumber); if(seqErr) return {ok:false, error:seqErr};

    var rows = [];   // sheet row numbers (1-based) of this batch
    for(var r = 1; r < v.length; r++) if(String(v[r][0]) === batch) rows.push(r);
    var fixedNums = {}, pool = [], poolQty = size - qty;
    rows.forEach(function(r){
      if(r === lotRow) { fixedNums[lotNum_(v[r][1])] = true; return; }
      if(untouched(v[r]) && !offered[String(v[r][1])]) { pool.push(r); poolQty += Number(v[r][2]) || 0; }
      else fixedNums[lotNum_(v[r][1])] = true;
    });

    if(poolQty < 0) return {ok:false, error:"Not enough units in the open lots of this batch to offer " + qty + " (only " + (qty + poolQty) + " available)."};
    // recalculate the untouched units into lots of 90 + remainder
    var sizes = [];
    for(var left = poolQty; left > 0; left -= FIXED_LOT) sizes.push(Math.min(FIXED_LOT, left));
    var nums = [], n = 1;
    while(nums.length < sizes.length){ if(!fixedNums[n]) nums.push(n); n++; }
    var total = Object.keys(fixedNums).length + sizes.length;
    var tpl = v[lotRow].slice();
    var lotName = function(k){ return batch + " Lot " + k; };

    // 1. the offered lot keeps its number with the offered quantity
    bsh.getRange(lotRow + 1, 3, 1, 2).setValues([[qty, Math.min(FIXED_SAMPLE, qty)]]);
    // 2. reuse the untouched rows for the new lots, add or remove rows as needed
    var w = tpl.length;
    var newRow = function(k, sz){
      var x = tpl.slice(); while(x.length < w) x.push("");
      x[1] = lotName(k); x[2] = sz; x[3] = Math.min(FIXED_SAMPLE, sz); x[5] = "Open"; x[8] = ""; x[13] = "";
      x[COL_ROUND-1] = ""; x[COL_REOFFER-1] = "";
      return x;
    };
    for(var k = 0; k < sizes.length; k++){
      var data = newRow(nums[k], sizes[k]);
      if(k < pool.length) bsh.getRange(pool[k] + 1, 1, 1, w).setValues([data]);
      else bsh.appendRow(data);
    }
    for(var z = pool.length - 1; z >= sizes.length; z--) bsh.deleteRow(pool[z] + 1);   // bottom-up keeps row numbers valid
    // 3. total lots for every lot of the batch
    var v2 = bsh.getDataRange().getValues();
    for(var y = 1; y < v2.length; y++) if(String(v2[y][0]) === batch) bsh.getRange(y + 1, 11).setValue(total);

    logLot_(batch, String(v[lotRow][1]), 1, "Offered", qty + " units offered, was " + size + " (" + Math.min(FIXED_SAMPLE, qty) + " samples). " +
            (qty < size ? (size - qty) + " units moved back to" : (qty - size) + " units taken from") + " the open lots; recalculated: " + sizes.length + " lot" + (sizes.length === 1 ? "" : "s") +
            (sizes.length ? " (" + nums.map(function(x, i){ return "Lot " + x + ": " + sizes[i]; }).join(", ") + ")" : "") + ". Batch now has " + total + " lots.", d.inspector);
    return {ok:true, qty:qty, was:size, samples:Math.min(FIXED_SAMPLE, qty), moved:size - qty, lots:nums.map(function(x, i){ return {lotNumber:lotName(x), size:sizes[i]}; }), totalLots:total};
  } finally { lock.releaseLock(); }
}

/****************************************************
 * FAI (first article inspection): 5 samples per batch, in the format of the
 * "Projection Unit Finished Product Outgoing Inspection Report".
 *  FAISpec   : Model | SpecJSON | UpdatedBy | UpdatedAt      (check items + limits per model)
 *  FAI       : ReportID | Batch | Lot | Model | Result | Defective | Inspector | Reviewer | InspectionDate |
 *              Revision | CreatedBy | CreatedAt | UpdatedBy | UpdatedAt | DataJSON
 *  FAI_Detail: ReportID | Batch | Lot | Sample | Serial | Section | Item | Value | Judgment   (one row per sample and item)
 *  One report per batch (Lot column left blank). Batches column R (FAIStatus) holds the batch FAI result on every lot.
 ****************************************************/
var FAI_SAMPLES = 5;
var FAI_RESULTS = ["Pass","Fail","Special procurement"];
var FAI_TYPES   = ["check","text","number","xy","bright9","contrast"];
var FAI_POINTS  = ["Top left","Top centre","Top right","Middle left","Middle centre","Middle right","Bottom left","Bottom centre","Bottom right"];
function faiItem_(id, section, name, content, type, extra){
  var o = {id:id, section:section, name:name, content:content||"", type:type||"check", na:false};
  for(var k in (extra||{})) o[k] = extra[k];
  return o;
}
function defaultFaiSpec_(){
  return {customer:"Lumio", samples:FAI_SAMPLES, items:[
    faiItem_("pack","Appearance","Packaging inspection","Printing content, dimensions, colours etc. of the packaging materials comply with the SIP or specification."),
    faiItem_("appear","Appearance","Appearance inspection","Product colour, surface spots, scratches, silk screen, lens etc. meet the SIP or specification."),
    faiItem_("struct","Appearance","Structure inspection","Each component is compact; clearances and step differences comply with the SIP."),
    faiItem_("accModel","Appearance","Accessory inspection: model, quantity, size","Model, quantity, dimensions etc. of accessories comply with the SIP or specification."),
    faiItem_("accPack","Appearance","Accessory inspection: packaging, appearance","Packaging and appearance of accessories comply with the SIP or specification."),
    faiItem_("model","Functional test","Product model","Model shown matches the order.","text",{expected:""}),
    faiItem_("sw","Functional test","Software version","Software version matches the release.","text",{expected:""}),
    faiItem_("led","Functional test","Indicator light check"),
    faiItem_("res","Functional test","Resolution"),
    faiItem_("av","Functional test","Video (AV)","", "check",{na:true}),
    faiItem_("usb","Functional test","USB"),
    faiItem_("chan","Functional test","Channel test","", "check",{na:true}),
    faiItem_("headset","Functional test","Headset test"),
    faiItem_("spdif","Functional test","Optical fibre (SPDIF)","", "check",{na:true}),
    faiItem_("af","Functional test","Auto focus test"),
    faiItem_("mf","Functional test","Manual focus test"),
    faiItem_("ak","Functional test","Auto keystone test"),
    faiItem_("mk","Functional test","Manual keystone test"),
    faiItem_("wifi","Functional test","Wi-Fi test"),
    faiItem_("bt","Functional test","Bluetooth"),
    faiItem_("hdmi","Functional test","HDMI"),
    faiItem_("reset","Functional test","Restore factory settings"),
    faiItem_("remote","Functional test","Remote control test"),
    faiItem_("power","Functional test","Power cord / adapter"),
    faiItem_("otherAcc","Functional test","Other accessories"),
    faiItem_("pure","Picture inspection","Pure colour pattern (R/G/B/Y/W/B)"),
    faiItem_("zoom","Picture inspection","Picture zoom (max, min)"),
    faiItem_("bright","Optical testing","Brightness","9-point white pattern: lux at top left, top centre, top right, middle left, middle centre, middle right, bottom left, bottom centre, bottom right. Brightness (ANSI lumens) = average of the 9 points × screen area.","bright9",{unit:"lm", area:0.992, gt:""}),
    faiItem_("contrast","Optical testing","Contrast ratio","Centre brightness on the white pattern ÷ centre brightness on the black pattern.","contrast",{unit:":1", gt:""}),
    faiItem_("color","Optical testing","Colour coordinates","x and y on the white pattern.","xy",{x:"", y:"", xTolP:"", xTolM:"", yTolP:"", yTolM:""}),
    faiItem_("dimL","Finished product dimensions","L (length)","","number",{unit:"mm", nom:"", tol:"", min:"", max:""}),
    faiItem_("dimW","Finished product dimensions","W (width)","","number",{unit:"mm", nom:"", tol:"", min:"", max:""}),
    faiItem_("dimH","Finished product dimensions","H (height)","","number",{unit:"mm", nom:"", tol:"", min:"", max:""}),
    faiItem_("prodLabel","Packaging","Product label"),
    faiItem_("packLabel","Packaging","Packaging label"),
    faiItem_("packAppear","Packaging","Packaging appearance"),
    faiItem_("packMethod","Packaging","Packaging method")
  ]};
}
function faiSpecSheet_(){ return getOrCreateSheet("FAISpec", ["Model","SpecJSON","UpdatedBy","UpdatedAt"]); }
function getFaiSpec(d){
  var model = String(d.model||"").trim();
  var v = faiSpecSheet_().getDataRange().getValues();
  for(var i = 1; i < v.length; i++){
    if(String(v[i][0]).trim() === model && model){
      try { return {ok:true, model:model, spec:upgradeFaiSpec_(JSON.parse(String(v[i][1]))), saved:true, updatedBy:String(v[i][2]||""),
                    updatedAt: v[i][3] instanceof Date ? v[i][3].toISOString() : String(v[i][3]||"")}; } catch(e){}
    }
  }
  return {ok:true, model:model, spec:defaultFaiSpec_(), saved:false};
}
/* specs saved before brightness and contrast were calculated: switch those two items to the calculated types */
function upgradeFaiSpec_(sp){
  (sp.items || []).forEach(function(it){
    if(it.type === "number" && it.calcPending && it.id === "bright"){ it.type = "bright9"; it.area = 0.992; it.gt = it.min === "" || it.min == null ? "" : it.min; it.unit = it.unit || "lm"; delete it.calcPending; }
    if(it.type === "number" && it.calcPending && it.id === "contrast"){ it.type = "contrast"; it.gt = it.min === "" || it.min == null ? "" : it.min; it.unit = it.unit || ":1"; delete it.calcPending; }
    if(it.type === "xy" && it.tol !== "" && it.tol != null && it.xTolP === undefined){ it.xTolP = it.xTolM = it.yTolP = it.yTolM = it.tol; }
  });
  return sp;
}
/* value of a calculated FAI item from what was entered, or "" while inputs are missing */
function faiCalc_(it, val){
  val = val || {};
  var num = function(x){ var t = String(x == null ? "" : x).trim(); if(t === "") return null; var n = Number(t); return isFinite(n) ? n : NaN; };
  if(it.type === "bright9"){
    var p = Array.isArray(val.p) ? val.p : [], sum = 0;
    for(var i = 0; i < 9; i++){ var n = num(p[i]); if(n === null) return ""; if(isNaN(n) || n < 0) return NaN; sum += n; }
    var area = Number(it.area) > 0 ? Number(it.area) : 1;
    return Math.round(sum / 9 * area * 100) / 100;   // ANSI lumens = average illuminance (lux) × screen area (m²)
  }
  if(it.type === "contrast"){
    var w = num(val.w), b = num(val.b);
    if(w === null || b === null) return "";
    if(isNaN(w) || isNaN(b) || b <= 0 || w < 0) return NaN;
    return Math.round(w / b * 100) / 100;
  }
  return "";
}
function cleanStr_(v, n){ return String(v == null ? "" : v).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, "").substring(0, n || 200); }
function cleanNum_(v){ if(v === "" || v == null) return ""; var x = Number(v); return isFinite(x) ? x : ""; }
function cleanFaiSpec_(sp){
  sp = sp || {};
  var items = Array.isArray(sp.items) ? sp.items : [];
  if(!items.length || items.length > 150) throw new Error("A specification needs between 1 and 150 check items");
  var ids = {};
  var out = {customer:cleanStr_(sp.customer||"Lumio", 80), samples:FAI_SAMPLES, items:items.map(function(it, i){
    var id = cleanStr_(it.id || ("item" + i), 40).replace(/[^A-Za-z0-9_-]/g, "") || ("item" + i);
    while(ids[id]) id = id + "_"; ids[id] = true;
    var type = FAI_TYPES.indexOf(it.type) > -1 ? it.type : "check";
    var o = {id:id, section:cleanStr_(it.section, 60) || "Other", name:cleanStr_(it.name, 120), content:cleanStr_(it.content, 400), type:type, na:!!it.na};
    if(!o.name) throw new Error("Item " + (i + 1) + " needs a name");
    if(type === "text") o.expected = cleanStr_(it.expected, 120);
    if(type === "number"){ o.unit = cleanStr_(it.unit, 12); ["min","max","nom","tol"].forEach(function(k){ o[k] = cleanNum_(it[k]); }); o.calcPending = !!it.calcPending; }
    if(type === "xy"){ ["x","y","xTolP","xTolM","yTolP","yTolM"].forEach(function(k){ o[k] = cleanNum_(it[k]); }); }
    if(type === "bright9"){ o.unit = cleanStr_(it.unit || "lm", 12); o.area = cleanNum_(it.area); if(!(o.area > 0)) throw new Error(o.name + ": enter the screen area in square metres"); o.gt = cleanNum_(it.gt); }
    if(type === "contrast"){ o.unit = cleanStr_(it.unit || ":1", 12); o.gt = cleanNum_(it.gt); }
    return o;
  })};
  return out;
}
function saveFaiSpec(d){
  var model = String(d.model||"").trim();
  if(!findModel_(model)) return {ok:false, error:"Model not found"};
  var spec;
  try { spec = cleanFaiSpec_(d.spec); } catch(e){ return {ok:false, error:e.message}; }
  var json = JSON.stringify(spec);
  if(json.length > 45000) return {ok:false, error:"The specification is too large"};
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try{
    var sh = faiSpecSheet_(), v = sh.getDataRange().getValues(), row = -1;
    for(var i = 1; i < v.length; i++) if(String(v[i][0]).trim() === model){ row = i + 1; break; }
    var data = [[model, json, safe_(d.inspector, 80), new Date()]];
    if(row < 0) sh.appendRow(data[0]); else sh.getRange(row, 1, 1, 4).setValues(data);
    return {ok:true};
  } finally { lock.releaseLock(); }
}
function faiSheet_(){ return getOrCreateSheet("FAI", ["ReportID","Batch","Lot","Model","Result","Defective","Inspector","Reviewer","InspectionDate","Revision","CreatedBy","CreatedAt","UpdatedBy","UpdatedAt","DataJSON"]); }
function getFai(d){
  var bn = String(d.batchName||""), ln = "";
  var sh = getSpreadsheet().getSheetByName("FAI");
  if(!sh) return {ok:true, found:false};
  var v = sh.getDataRange().getValues();
  for(var i = v.length - 1; i >= 1; i--){
    if(String(v[i][1]) !== bn || String(v[i][2]) !== ln) continue;
    var data = {}; try { data = JSON.parse(String(v[i][14]||"{}")); } catch(e){}
    var t = function(x){ return x instanceof Date ? x.toISOString() : String(x||""); };
    return {ok:true, found:true, report:{id:String(v[i][0]), result:String(v[i][4]), defective:Number(v[i][5])||0, inspector:String(v[i][6]),
            reviewer:String(v[i][7]), revision:Number(v[i][9])||1, createdBy:String(v[i][10]), createdAt:t(v[i][11]),
            updatedBy:String(v[i][12]), updatedAt:t(v[i][13]), data:data}};
  }
  return {ok:true, found:false};
}
/* Saves or updates the FAI report of one batch. The judgment of every measured item is worked out here again
   from the lot model's specification, so the stored result does not depend on the browser. */
function faiJudge_(it, val){
  if(it.na) return "N/A";
  if(it.type === "check") return val === "Pass" || val === "Fail" ? val : "";
  if(it.type === "text"){
    var t = String(val && val.v != null ? val.v : "").trim();
    if(!t) return "";
    if(it.expected) return t.toLowerCase() === String(it.expected).trim().toLowerCase() ? "Pass" : "Fail";
    return val && (val.j === "Pass" || val.j === "Fail") ? val.j : "";
  }
  if(it.type === "number"){
    var raw = val && val.v != null ? String(val.v).trim() : "";
    if(raw === "") return "";
    var x = Number(raw); if(!isFinite(x)) return "Fail";
    var hasNom = it.nom !== "" && it.tol !== "" && it.nom != null && it.tol != null;
    var hasMin = it.min !== "" && it.min != null, hasMax = it.max !== "" && it.max != null;
    if(hasNom) return Math.abs(x - Number(it.nom)) <= Number(it.tol) + 1e-9 ? "Pass" : "Fail";
    if(hasMin || hasMax) return (!hasMin || x >= Number(it.min)) && (!hasMax || x <= Number(it.max)) ? "Pass" : "Fail";
    return val && (val.j === "Pass" || val.j === "Fail") ? val.j : "";
  }
  if(it.type === "xy"){
    var xs = val && val.x != null ? String(val.x).trim() : "", ys = val && val.y != null ? String(val.y).trim() : "";
    if(xs === "" || ys === "") return "";
    var X = Number(xs), Y = Number(ys); if(!isFinite(X) || !isFinite(Y)) return "Fail";
    var has = function(k){ return it[k] !== "" && it[k] != null; };
    // x and y each within their own minus and plus tolerance (older specs: one tolerance for both)
    var xp = has("xTolP") ? Number(it.xTolP) : Number(it.tol), xm = has("xTolM") ? Number(it.xTolM) : Number(it.tol);
    var yp = has("yTolP") ? Number(it.yTolP) : Number(it.tol), ym = has("yTolM") ? Number(it.yTolM) : Number(it.tol);
    if(has("x") && has("y") && isFinite(xp) && isFinite(xm) && isFinite(yp) && isFinite(ym) && (has("xTolP") || has("tol")))
      return X >= Number(it.x) - xm - 1e-9 && X <= Number(it.x) + xp + 1e-9 && Y >= Number(it.y) - ym - 1e-9 && Y <= Number(it.y) + yp + 1e-9 ? "Pass" : "Fail";
    return val && (val.j === "Pass" || val.j === "Fail") ? val.j : "";
  }
  if(it.type === "bright9" || it.type === "contrast"){
    var c = faiCalc_(it, val);
    if(c === "") return "";
    if(isNaN(c)) return "Fail";
    if(it.gt !== "" && it.gt != null) return c > Number(it.gt) ? "Pass" : "Fail";   // specification is "greater than"
    return val && (val.j === "Pass" || val.j === "Fail") ? val.j : "";
  }
  return "";
}
function saveFai(d){
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try{
    var bsh = getOrCreateSheet("Batches",[]);
    ensureStageHeaders_(bsh);
    var bv = bsh.getDataRange().getValues();
    var batch = String(d.batchName||""), lots = [];
    for(var q = 1; q < bv.length; q++) if(String(bv[q][0]) === batch) lots.push(q);
    if(!lots.length) return {ok:false, error:"Batch not found. Refresh and try again."};
    var lot = "", model = String(bv[lots[0]][11]||"");
    var batchQty = Number(bv[lots[0]][9]) || lots.reduce(function(t, r){ return t + (Number(bv[r][2]) || 0); }, 0);
    var rep = d.report || {};
    var spec = getFaiSpec({model:model}).spec;
    var nS = Math.min(FAI_SAMPLES, batchQty || FAI_SAMPLES);
    var samples = Array.isArray(rep.samples) ? rep.samples.slice(0, nS) : [];
    if(samples.length !== nS) return {ok:false, error:"FAI needs " + nS + " samples"};
    var seen = {};
    for(var s = 0; s < nS; s++){
      var sn = normSerial_(samples[s] && samples[s].serial);
      if(!/^[A-Z0-9]{1,40}$/.test(sn)) return {ok:false, error:"Sample " + (s+1) + ": enter the serial number"};
      if(seen[sn]) return {ok:false, error:"Serial " + sn + " is used for two samples"};
      seen[sn] = true; samples[s].serial = sn;
    }
    // judge every item for every sample against the specification
    var detail = [], defective = 0, missing = [];
    var clean = {header:{}, samples:[], remarks:{}, others:cleanStr_(rep.others, 1000), defects:cleanStr_(rep.defects, 1000)};
    var H = rep.header || {};
    ["salesOrder","customer","reviewer","inspectionDate","firstSerial","lastSerial","approval"].forEach(function(k){ clean.header[k] = cleanStr_(H[k], 120); });
    if(clean.header.inspectionDate && !/^\d{4}-\d{2}-\d{2}$/.test(clean.header.inspectionDate)) return {ok:false, error:"Inspection date is not valid"};
    for(var k2 in (rep.remarks || {})) if(spec.items.some(function(it){ return it.id === k2; })) clean.remarks[k2] = cleanStr_(rep.remarks[k2], 300);
    for(var j = 0; j < nS; j++){
      var res = (samples[j] && samples[j].results) || {}, cs = {serial:samples[j].serial, results:{}}, bad = false;
      spec.items.forEach(function(it){
        var val = res[it.id], jd = faiJudge_(it, val);
        var keep = it.type === "check" ? jd : it.type === "xy" ? {x:cleanStr_(val && val.x, 20), y:cleanStr_(val && val.y, 20), j:jd}
          : it.type === "bright9" ? {p:[0,1,2,3,4,5,6,7,8].map(function(q){ return cleanStr_(val && Array.isArray(val.p) ? val.p[q] : "", 20); }), v:String(faiCalc_(it, val)), j:jd}
          : it.type === "contrast" ? {w:cleanStr_(val && val.w, 20), b:cleanStr_(val && val.b, 20), v:String(faiCalc_(it, val)), j:jd}
          : {v:cleanStr_(val && val.v, 60), j:jd};
        cs.results[it.id] = keep;
        if(jd === "") missing.push(it.name + " (sample " + (j+1) + ")");
        if(jd === "Fail") bad = true;
        var shown = it.type === "check" ? "" : it.type === "xy" ? ("x " + keep.x + ", y " + keep.y)
          : it.type === "bright9" ? (keep.v + " " + (it.unit || "") + " (9 points " + keep.p.join("/") + " lux × " + it.area + " m²)")
          : it.type === "contrast" ? (keep.v + ":1 (white " + keep.w + ", black " + keep.b + ")") : keep.v;
        detail.push(["", safe_(batch, 80), safe_(lot, 100), j + 1, "'" + samples[j].serial, safe_(it.section, 60), safe_(it.name, 120), safe_(shown, 200), jd]);
      });
      if(bad) defective++;
      clean.samples.push(cs);
    }
    if(missing.length) return {ok:false, error:"Not filled yet: " + missing.slice(0, 6).join(", ") + (missing.length > 6 ? " and " + (missing.length - 6) + " more" : "")};
    var result = String(rep.result||"");
    if(FAI_RESULTS.indexOf(result) === -1) return {ok:false, error:"Choose the final determination"};
    if(result === "Pass" && defective) return {ok:false, error:defective + " sample(s) failed; the final determination cannot be Pass."};
    if(result === "Special procurement" && (!clean.header.approval || !clean.defects)) return {ok:false, error:"Special procurement needs the defect description and the customer approval reference"};
    clean.result = result; clean.defective = defective;
    var json = JSON.stringify(clean);
    if(json.length > 45000) return {ok:false, error:"The report is too large"};

    var sh = faiSheet_(), v = sh.getDataRange().getValues(), row = -1;
    for(var i = 1; i < v.length; i++) if(String(v[i][1]) === batch && String(v[i][2]) === lot){ row = i + 1; }
    var now = new Date(), id, rev;
    if(row < 0){
      id = "FAI-" + Utilities.formatDate(now, TZ, "yyyyMMdd-HHmmss");
      rev = 1;
      sh.appendRow([id, safe_(batch, 80), safe_(lot, 100), safe_(model, 80), result, defective, safe_(d.inspector, 80), safe_(clean.header.reviewer, 80),
                    clean.header.inspectionDate, rev, safe_(d.inspector, 80), now, safe_(d.inspector, 80), now, json]);
    } else {
      id = String(v[row-1][0]); rev = (Number(v[row-1][9]) || 1) + 1;
      sh.getRange(row, 5, 1, 11).setValues([[result, defective, String(v[row-1][6]), safe_(clean.header.reviewer, 80), clean.header.inspectionDate, rev,
                                              String(v[row-1][10]), v[row-1][11], safe_(d.inspector, 80), now, json]]);
    }
    // detail rows: replace this report's rows
    var ds = getOrCreateSheet("FAI_Detail", ["ReportID","Batch","Lot","Sample","SerialNumber","Section","Item","Value","Judgment"]);
    var dv = ds.getDataRange().getValues();
    for(var r = dv.length - 1; r >= 1; r--) if(String(dv[r][0]) === id) ds.deleteRow(r + 1);
    detail.forEach(function(x){ x[0] = id; });
    if(detail.length) ds.getRange(ds.getLastRow() + 1, 1, detail.length, detail[0].length).setValues(detail);

    lots.forEach(function(r){ bsh.getRange(r + 1, COL_FAI_STATUS).setValue(result); });
    logLot_(batch, "", 1, rev === 1 ? "FAI" : "FAI edited",
            id + " revision " + rev + ": " + result + ", " + defective + " of " + nS + " samples defective", d.inspector);
    return {ok:true, id:id, revision:rev, result:result, defective:defective};
  } finally { lock.releaseLock(); }
}

/* Admin: put a lot that failed under the old rule on hold, so it can be reworked and reoffered. */
function holdLot(d){
  var bsh = getOrCreateSheet("Batches",[]);
  ensureStageHeaders_(bsh);
  var bRows = bsh.getDataRange().getValues();
  var lotRow = lotRowOf_(bRows, d.batchName, d.lotNumber);
  if(lotRow < 0) return {ok:false, error:"Lot not found"};
  if(String(bRows[lotRow][8]) !== "FAIL") return {ok:false, error:"Only a failed lot can be moved to hold"};
  bsh.getRange(lotRow+1, 6).setValue("Hold");
  bsh.getRange(lotRow+1, 9).setValue("HOLD");
  logLot_(String(bRows[lotRow][0]), String(bRows[lotRow][1]), Number(bRows[lotRow][COL_ROUND-1]) || 1, "Hold", "Failed lot moved to hold for rework", d.inspector);
  return {ok:true};
}

/****************************************************
 * MODELS + BLACK DOT SPEC  (sheet: "Models")
 * name | code | maxD | smallD | maxN | minDS | nA | nB | nAB | updatedBy | updatedAt | lumioModel
 *   code   = first 4 digits of serial
 *   lumioModel = Lumio model number (product name/number shown to users)
 *   maxD   = FAIL if D > maxD
 *   smallD = OK if D <= smallD (no area check)
 *   maxN   = FAIL if N > maxN
 *   minDS  = FAIL if DS < minDS (only when N > 1)
 *   nA/nB/nAB = max N in Area A / B / A+B for smallD < D <= maxD
 ****************************************************/
var MODEL_COLS     = ["name","code","maxD","smallD","maxN","minDS","nA","nB","nAB","updatedBy","updatedAt","lumioModel"];
var MODEL_NUM_COLS = ["maxD","smallD","maxN","minDS","nA","nB","nAB"];

function modelsSheet_(){
  var ss = getSpreadsheet();
  var sh = ss.getSheetByName("Models");
  if(!sh){
    sh = ss.insertSheet("Models");
    sh.appendRow(MODEL_COLS);
    sh.getRange("B:B").setNumberFormat("@");   // keep code as text (e.g. 0123)
    sh.setFrozenRows(1);
  }
  if(sh.getRange(1, MODEL_COLS.length).getValue() === "") sh.getRange(1, MODEL_COLS.length).setValue(MODEL_COLS[MODEL_COLS.length-1]);
  return sh;
}

function code4_(v){ return ("0000" + String(v).replace(/^'/,"").trim()).slice(-4); }

function readModels_(){
  var v = modelsSheet_().getDataRange().getValues();
  var out = [];
  for(var i = 1; i < v.length; i++){
    var r = v[i];
    if(String(r[0]).trim() === "") continue;
    out.push({
      name:String(r[0]).trim(), code:code4_(r[1]),
      maxD:Number(r[2]), smallD:Number(r[3]), maxN:Number(r[4]), minDS:Number(r[5]),
      nA:Number(r[6]), nB:Number(r[7]), nAB:Number(r[8]),
      lumioModel:String(r[11]||"").trim()
    });
  }
  return out;
}

function mostCommon_(counts){
  var best = "", n = 0;
  for(var k in counts){ if(counts[k] > n){ best = k; n = counts[k]; } }
  return best;
}

/* Models only (fast). Usage and suggestions come from modelInsights() on the Models page. */
function getModels(){ return {ok:true, models:readModels_()}; }
/* Models + what is already in Batches/Master (used to suggest models to add) */
function modelInsights(){
  var models = readModels_();
  var known = {};
  models.forEach(function(m){ known[m.name.toLowerCase()] = true; });

  var info = {};   // model name -> {lots, open, closed, bd:{}, codes:{}, months:{}}
  function slot(name){
    if(!info[name]) info[name] = {lots:0, open:0, closed:0, bd:{}, codes:{}, months:{}, batches:{}};
    return info[name];
  }
  var b = getOrCreateSheet("Batches",[]).getDataRange().getValues();
  for(var i = 1; i < b.length; i++){
    var name = String(b[i][11]||"").trim();
    if(!name) continue;
    var s = slot(name);
    s.lots++;
    if(String(b[i][5]) === "Open") s.open++; else s.closed++;
    s.batches[String(b[i][0])] = true;
    var bd = String(b[i][4]||""); if(bd) s.bd[bd] = (s.bd[bd]||0) + 1;
  }
  var m = getOrCreateSheet("Master",[]).getDataRange().getValues();
  for(var j = 1; j < m.length; j++){
    var mn = String(m[j][15]||"").trim();
    var serial = String(m[j][4]||"").trim();
    if(!mn || !/^\d{15}$/.test(serial)) continue;
    var ms = slot(mn);
    var c = serial.substring(0,4);
    ms.codes[c] = (ms.codes[c]||0) + 1;
  }

  var usage = {}, suggestions = [];
  for(var nm in info){
    var x = info[nm];
    var row = {
      name: nm,
      code: mostCommon_(x.codes),
      maxD: Number(mostCommon_(x.bd)) || "",
      lots: x.lots, openLots: x.open, closedLots: x.closed,
      batches: Object.keys(x.batches).length
    };
    usage[nm] = row;
    if(!known[nm.toLowerCase()]) suggestions.push(row);
  }
  return {ok:true, models:models, usage:usage, suggestions:suggestions};
}

function findModel_(name){
  var list = readModels_();
  for(var i = 0; i < list.length; i++){
    if(list[i].name === String(name).trim()) return list[i];
  }
  return null;
}

function saveModel(d){
  var m    = d.model || {};
  var name = String(m.name||"").trim();
  var code = String(m.code||"").trim();
  var lumio = String(m.lumioModel||"").trim();
  if(!name) return {ok:false, error:"Model name is required"};
  if(!lumio) return {ok:false, error:"Lumio model number is required"};
  if(!NAME_RE_.test(name)) return {ok:false, error:"Model name: up to 80 letters, numbers, spaces and _ - . / ( ) # &"};
  if(!NAME_RE_.test(lumio)) return {ok:false, error:"Lumio model number: up to 80 letters, numbers, spaces and _ - . / ( ) # &"};
  if(!/^\d{4}$/.test(code)) return {ok:false, error:"Serial code must be exactly 4 digits"};
  for(var k = 0; k < MODEL_NUM_COLS.length; k++){
    var key = MODEL_NUM_COLS[k];
    if(m[key] === "" || m[key] === null || m[key] === undefined || isNaN(Number(m[key])) || Number(m[key]) < 0)
      return {ok:false, error:"Invalid value for " + key};
  }
  if(Number(m.smallD) > Number(m.maxD)) return {ok:false, error:"OK D limit cannot be bigger than Fail D limit"};

  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try{
    var sh = modelsSheet_();
    var v  = sh.getDataRange().getValues();
    var original = String(d.originalName||"").trim().toLowerCase();
    var rowIdx = -1;
    for(var i = 1; i < v.length; i++){
      var rn = String(v[i][0]).trim().toLowerCase();
      if(original && rn === original){ rowIdx = i; continue; }
      if(rn === name.toLowerCase()) return {ok:false, error:"Model \"" + name + "\" already exists"};
      if(code4_(v[i][1]) === code)   return {ok:false, error:"Serial code " + code + " is already used by " + v[i][0]};
    }
    if(original && rowIdx === -1) return {ok:false, error:"Model to edit not found - refresh and try again"};

    var row = [name, code, Number(m.maxD), Number(m.smallD), Number(m.maxN), Number(m.minDS),
               Number(m.nA), Number(m.nB), Number(m.nAB), safe_(d.updatedBy||"", 64), new Date(), lumio];
    var target;
    if(rowIdx === -1){
      sh.appendRow(row);
      target = sh.getLastRow();
    } else {
      target = rowIdx + 1;
      sh.getRange(target, 1, 1, row.length).setValues([row]);
    }
    sh.getRange(target, 2).setNumberFormat("@").setValue(code);

    // Renamed model: update open lots that used the old name
    if(original && original !== name.toLowerCase()){
      var bs = getOrCreateSheet("Batches",[]);
      var br = bs.getDataRange().getValues();
      for(var j = 1; j < br.length; j++){
        if(String(br[j][11]).trim().toLowerCase() === original) bs.getRange(j+1, 12).setValue(name);
      }
    }
    return {ok:true};
  } finally {
    lock.releaseLock();
  }
}

function deleteModel(d){
  var name = String(d.name||"").trim().toLowerCase();
  if(!name) return {ok:false, error:"Model name is required"};
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try{
    var sh = modelsSheet_();
    var v  = sh.getDataRange().getValues();
    for(var i = v.length - 1; i >= 1; i--){
      if(String(v[i][0]).trim().toLowerCase() === name){
        sh.deleteRow(i + 1);
        return {ok:true};
      }
    }
    return {ok:false, error:"Model not found"};
  } finally {
    lock.releaseLock();
  }
}

/****************************************************
 * LOT RESULTS — sample rows from Master for one lot
 ****************************************************/
/* Units held out of a reoffer until they are inspected on their own */
var UH_COLS = ["HoldID","Time","Batch","Lot","Round","Serial","Reason","Status","HeldBy","Alternate","InspectedAt","InspectedBy","Result","Checkpoints","Remark"];
function unitHoldSheet_(){ return getOrCreateSheet("UnitHolds", UH_COLS); }
function unitHoldRows_(){
  var sh = getSpreadsheet().getSheetByName("UnitHolds"); if(!sh || sh.getLastRow() < 2) return [];
  var t = function(x){ return x instanceof Date ? x.toISOString() : String(x || ""); };
  return sh.getRange(2, 1, sh.getLastRow() - 1, UH_COLS.length).getValues().map(function(r, i){
    return {row:i + 2, id:String(r[0]), time:t(r[1]), batch:String(r[2]), lot:String(r[3]), round:Number(r[4]) || 1, serial:normSerial_(r[5]), reason:String(r[6]),
            status:String(r[7]), by:String(r[8]), alternate:normSerial_(r[9]), inspectedAt:t(r[10]), inspectedBy:String(r[11]), result:String(r[12]), checkpoints:String(r[13]), remark:String(r[14])};
  }).filter(function(x){ return x.id; });
}
/* Inspect a held unit: all checkpoints pass = released (and added to the FG released quantity of a passed lot); any fail = stays on hold */
function inspectHeldUnit(d){
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try{
    var list = unitHoldRows_(), h = list.filter(function(x){ return x.id === String(d.holdId || ""); })[0];
    if(!h) return {ok:false, error:"Held unit not found. Refresh and try again."};
    if(h.status !== "On hold") return {ok:false, error:"Unit " + h.serial + " is already " + h.status.toLowerCase() + "."};
    var r = d.results || {}, names = {aes:"Aesthetic", general:"General", func:"Functional", screen:"Screen", bd:"Black dot"}, fails = [];
    for(var k in names){ if(r[k] !== "Pass" && r[k] !== "Fail") return {ok:false, error:"Mark every checkpoint Pass or Fail."}; if(r[k] === "Fail") fails.push(names[k]); }
    var remark = cleanStr_(d.remark, 300).trim();
    if(fails.length && !remark) return {ok:false, error:"Describe the defect in the remark."};
    var pass = !fails.length, sh = unitHoldSheet_(), now = new Date();
    sh.getRange(h.row, 8).setValue(pass ? "Released" : "On hold");
    sh.getRange(h.row, 11, 1, 5).setValues([[now, safe_(d.inspector, 80), pass ? "Pass" : "Fail", fails.length ? "Failed: " + fails.join(", ") : "All passed", safe_(remark, 300)]]);
    var fg = null;
    if(pass){
      var bsh = getOrCreateSheet("Batches",[]), bv = bsh.getDataRange().getValues(), li = lotRowOf_(bv, h.batch, h.lot);
      if(li > 0 && String(bv[li][5]) === "Closed" && String(bv[li][8]) === "PASS"){
        fg = Math.min(Number(bv[li][2]) || FIXED_LOT, (Number(bv[li][13]) || 0) + 1);
        bsh.getRange(li + 1, 14).setValue(fg);
      }
    }
    logLot_(h.batch, h.lot, h.round, pass ? "Unit released" : "Unit failed", h.serial + (pass ? " passed its inspection" + (fg != null ? "; FG released now " + fg : "") : " failed (" + fails.join(", ") + "): " + remark + "; stays on hold"), d.inspector);
    return {ok:true, status:pass ? "Released" : "On hold", result:pass ? "Pass" : "Fail", fg:fg};
  } finally { lock.releaseLock(); }
}
function getLotUnits(d){
  var bn = String(d.batchName||""), ln = String(d.lotNumber||"");
  if(!bn || !ln) return {ok:false, error:"Batch and lot are required"};
  var rows = getOrCreateSheet("Master",[]).getDataRange().getValues();
  var out = [];
  for(var i = 1; i < rows.length; i++){
    var r = rows[i];
    if(String(r[2]) !== bn || String(r[3]) !== ln) continue;
    out.push({
      time: r[0] instanceof Date ? r[0].toISOString() : String(r[0]||""),
      inspector: String(r[1]||""), serial: normSerial_(r[4]),
      aes: String(r[5]||""), general: String(r[6]||""), func: String(r[7]||""), screen: String(r[8]||""),
      bd: String(r[9]||""), remark: String(r[10]||""),
      sampleResult: String(r[11]||""), lotResult: String(r[12]||""),
      round: Number(r[MASTER_ROUND_COL-1]) || 1
    });
  }
  var hist = [], rw = [];
  var hs = getSpreadsheet().getSheetByName("LotHistory");
  if(hs){
    var hv = hs.getDataRange().getValues();
    for(var h = 1; h < hv.length; h++){
      if(String(hv[h][1]) !== bn || String(hv[h][2]) !== ln) continue;
      hist.push({time: hv[h][0] instanceof Date ? hv[h][0].toISOString() : String(hv[h][0]||""), round:Number(hv[h][3])||1,
                 event:String(hv[h][4]||""), details:String(hv[h][5]||""), by:String(hv[h][6]||"")});
    }
  }
  var rs = getSpreadsheet().getSheetByName("Rework");
  if(rs){
    var rv = rs.getDataRange().getValues();
    for(var k = 1; k < rv.length; k++){
      if(String(rv[k][2]) !== bn || String(rv[k][3]) !== ln) continue;
      rw.push({id:String(rv[k][0]), time: rv[k][1] instanceof Date ? rv[k][1].toISOString() : String(rv[k][1]||""),
               round:Number(rv[k][4])||1, unitsReworked:Number(rv[k][5])||0, serial:normSerial_(rv[k][6]), checkpoint:String(rv[k][7]||""),
               defect:String(rv[k][8]||""), action:String(rv[k][9]||""), status:String(rv[k][10]||""), inReoffer:String(rv[k][11]||"") === "Yes",
               remarks:String(rv[k][12]||""), by:String(rv[k][13]||"")});
    }
  }
  var holds = unitHoldRows_().filter(function(x){ return x.batch === bn && x.lot === ln; }).map(function(x){ delete x.row; return x; });
  return {ok:true, units:out, history:hist, rework:rw, holds:holds};
}

/****************************************************
 * DUPLICATE SERIAL RULE
 * Each serial number may appear in Master only once.
 * The original is the earliest record (by timestamp, then row order).
 * Extra copies are moved to the "Duplicates" sheet, never deleted outright.
 ****************************************************/
function normSerial_(v){
  return String(v == null ? "" : v).replace(/^'/,"").replace(/\.0+$/,"").trim().toUpperCase();
}

function recOf_(r, rowNo){
  return {
    row: rowNo,
    time: r[0] instanceof Date ? r[0].toISOString() : String(r[0]||""),
    inspector: String(r[1]||""), batch: String(r[2]||""), lot: String(r[3]||""),
    serial: normSerial_(r[4]), result: String(r[11]||""), lotResult: String(r[12]||""),
    remark: String(r[10]||"")
  };
}

/* Serials an admin approved to stay in more than one lot (one record per lot). */
function exceptionsSheet_(){
  var ss = getSpreadsheet();
  var sh = ss.getSheetByName("SerialExceptions");
  if(!sh){
    sh = ss.insertSheet("SerialExceptions");
    sh.appendRow(["SerialNumber","Reason","ApprovedBy","ApprovedAt"]);
    sh.getRange("A:A").setNumberFormat("@");
    sh.setFrozenRows(1);
  }
  return sh;
}
function readExceptions_(){
  var sh = getSpreadsheet().getSheetByName("SerialExceptions");
  var out = {};
  if(!sh) return out;
  var v = sh.getDataRange().getValues();
  for(var i = 1; i < v.length; i++){
    var s = normSerial_(v[i][0]);
    if(s) out[s] = {serial:s, reason:String(v[i][1]||""), by:String(v[i][2]||""),
                    at: v[i][3] instanceof Date ? v[i][3].toISOString() : String(v[i][3]||"")};
  }
  return out;
}
function approveSerial(d){
  var s = normSerial_(d.serial);
  if(!/^\d{15}$/.test(s)) return {ok:false, error:"Serial number must be 15 digits"};
  if(readExceptions_()[s]) return {ok:true, already:true};
  exceptionsSheet_().appendRow(["'" + s, safe_(d.reason||"Kept in more than one lot", 200), safe_(d.by||"", 64), new Date()]);
  return {ok:true};
}

function findDuplicates_(rows, exc){
  exc = exc || {};
  var bySerial = {}, order = [];
  for(var i = 1; i < rows.length; i++){
    var sn = normSerial_(rows[i][4]);
    if(!sn) continue;
    // Approved exceptions: duplicates are only checked inside the same lot
    var rnd = Number(rows[i][MASTER_ROUND_COL-1]) || 1;
    // approved exceptions are only checked inside the same lot; reoffer rounds re-inspect the same units on purpose
    var s = exc[sn] ? sn + "||" + String(rows[i][3]||"") : sn;
    if(rnd > 1) s = sn + "||" + String(rows[i][3]||"") + "||r" + rnd;
    if(!bySerial[s]){ bySerial[s] = []; order.push(s); }
    bySerial[s].push(i);
  }
  var groups = [], dupIdx = {};
  order.forEach(function(s){
    var idx = bySerial[s];
    if(idx.length < 2) return;
    idx.sort(function(a, b){
      var ta = rows[a][0] instanceof Date ? rows[a][0].getTime() : Infinity;
      var tb = rows[b][0] instanceof Date ? rows[b][0].getTime() : Infinity;
      return ta === tb ? a - b : ta - tb;
    });
    var keep = idx[0];
    var dups = idx.slice(1);
    dups.forEach(function(k){ dupIdx[k] = keep; });
    groups.push({serial:s.split("||")[0], keep:recOf_(rows[keep], keep+1), dups:dups.map(function(k){ return recOf_(rows[k], k+1); })});
  });
  var uniq = {};
  order.forEach(function(k){ uniq[k.split("||")[0]] = true; });
  return {groups:groups, dupIdx:dupIdx, unique:Object.keys(uniq).length};
}

function scanDuplicates(){
  var rows = getOrCreateSheet("Master",[]).getDataRange().getValues();
  var exc = readExceptions_();
  var f = findDuplicates_(rows, exc);
  var extra = Object.keys(f.dupIdx).length;
  var archived = getSpreadsheet().getSheetByName("Duplicates");
  return {ok:true, totalRecords: rows.length - 1, uniqueSerials: f.unique,
          duplicateSerials: f.groups.length, extraRows: extra,
          archivedRows: archived ? Math.max(archived.getLastRow() - 1, 0) : 0,
          exceptions: Object.keys(exc).map(function(k){ return exc[k]; }),
          groups: f.groups.slice(0, 500)};
}

function removeDuplicates(d){
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try{
    var master = getOrCreateSheet("Master",[]);
    var rows = master.getDataRange().getValues();
    var f = findDuplicates_(rows, readExceptions_());
    var extra = Object.keys(f.dupIdx).length;
    if(extra === 0) return {ok:true, removed:0, message:"No duplicates found"};
    if(Number(d.expected) !== extra)
      return {ok:false, error:"The data changed since you checked (" + extra + " duplicate rows now). Check again before removing."};

    var width = rows[0].length;
    var arch = getSpreadsheet().getSheetByName("Duplicates");
    if(!arch){
      arch = getSpreadsheet().insertSheet("Duplicates");
      arch.appendRow(rows[0].concat(["RemovedAt","RemovedBy","KeptMasterRow"]));
      arch.setFrozenRows(1);
    }
    var keepRows = [rows[0]], moved = [], now = new Date(), by = safe_(d.by||"", 64);
    // first pass: final row number of each kept record after cleanup
    var newRowOf = {}, n = 1;
    for(var i = 1; i < rows.length; i++){ if(!(i in f.dupIdx)){ n++; newRowOf[i] = n; } }
    for(var j = 1; j < rows.length; j++){
      if(j in f.dupIdx){
        var r = rows[j].slice(0, width);
        while(r.length < width) r.push("");
        moved.push(r.concat([now, by, newRowOf[f.dupIdx[j]] || ""]));
      } else keepRows.push(rows[j]);
    }
    // archive first, then rewrite Master in one write
    arch.getRange(arch.getLastRow()+1, 1, moved.length, moved[0].length).setValues(moved);
    master.getRange(1, 1, rows.length, width).clearContent();
    master.getRange(1, 1, keepRows.length, width).setValues(keepRows);
    SpreadsheetApp.flush();
    return {ok:true, removed: moved.length, remaining: keepRows.length - 1};
  } finally {
    lock.releaseLock();
  }
}

function searchRecords(d){
  var q = normSerial_(d.q);
  if(q.length < 3) return {ok:false, error:"Type at least 3 characters"};
  var out = [];
  function scan(sheet, status){
    if(!sheet) return;
    var rows = sheet.getDataRange().getValues();
    var remCol = rows.length ? rows[0].indexOf("RemovedAt") : -1;
    for(var i = 1; i < rows.length && out.length < 300; i++){
      var s = normSerial_(rows[i][4]);
      var lot = String(rows[i][3]||"").toUpperCase();
      if(s.indexOf(q) === -1 && lot.indexOf(q) === -1) continue;
      var rec = recOf_(rows[i], i+1);
      rec.status = status;
      if(remCol > -1 && rows[i][remCol] instanceof Date) rec.removedAt = rows[i][remCol].toISOString();
      out.push(rec);
    }
  }
  scan(getOrCreateSheet("Master",[]), "Active");
  scan(getSpreadsheet().getSheetByName("Duplicates"), "Removed duplicate");
  return {ok:true, records: out, truncated: out.length >= 300};
}

/****************************************************
 * BATCH FLOW: 1 BOM verification  ->  2 FAI (later)  ->  3 Sampling
 * BOM data lives in this spreadsheet (after migrateBomIntoPortal), see bomSS_().
 * Each verification is written to BOM_VERIFY_LOG + LOT_BOM_DETAIL there,
 * in the same format as earlier verifications.
 ****************************************************/
function ensureStageHeaders_(sheet){
  var h = sheet.getRange(1, COL_BOM_STATUS, 1, 3).getValues()[0];
  if(h[0] === "") sheet.getRange(1, COL_BOM_STATUS).setValue("BOMStatus");
  if(h[1] === "") sheet.getRange(1, COL_BOM_VER).setValue("BOMVerId");
  if(h[2] === "") sheet.getRange(1, COL_FAI_STATUS).setValue("FAIStatus");
  var h2 = sheet.getRange(1, COL_ROUND, 1, 2).getValues()[0];
  if(h2[0] === "") sheet.getRange(1, COL_ROUND).setValue("Round");
  if(h2[1] === "") sheet.getRange(1, COL_REOFFER).setValue("ReofferSerials");
  if(sheet.getRange(1, COL_BOM_REV).getValue() === "") sheet.getRange(1, COL_BOM_REV).setValue("BOMRev");
}
var BOM_SS_CACHE_ = null;
function bomMigrated_(){ return !!getSpreadsheet().getSheetByName("BOM_CONTROL"); }
function bomSS_(){
  if(!BOM_SS_CACHE_) BOM_SS_CACHE_ = bomMigrated_() ? getSpreadsheet() : SpreadsheetApp.openById(LEGACY_BOM_SS_ID);
  return BOM_SS_CACHE_;
}
/* One-off: copies every tab of the old Lumio_Part_Reference_DB into this spreadsheet (same names).
   Tabs that already exist here are left alone, so it is safe to run again. The old file is not changed.
   Run it from the Apps Script editor (select migrateBomIntoPortal, Run). */
function migrateBomIntoPortal(){
  var src = SpreadsheetApp.openById(LEGACY_BOM_SS_ID), dst = getSpreadsheet(), done = [], skipped = [];
  var tabs = src.getSheets();
  tabs.sort(function(a, b){ return (a.getName() === "BOM_CONTROL") - (b.getName() === "BOM_CONTROL"); });
  tabs.forEach(function(sh){
    var name = sh.getName();
    if(dst.getSheetByName(name)){ skipped.push(name); return; }
    var c = sh.copyTo(dst);
    c.setName(name);
    done.push(name + " (" + Math.max(sh.getLastRow() - 1, 0) + " rows)");
  });
  // BOM_CONTROL is copied last: the portal switches to this spreadsheet only once every other tab is here
  CacheService.getScriptCache().removeAll(["c_batches","c_models","c_bomlist"]);
  var msg = "Copied: " + (done.join(", ") || "nothing") + ". Already here: " + (skipped.join(", ") || "none") + ".";
  console.log(msg);
  return msg;
}
function headerIndex_(row){
  var m = {};
  row.forEach(function(h, i){ m[String(h).trim().toLowerCase()] = i; });
  return m;
}
function bomControl_(ss){
  var sh = ss.getSheetByName("BOM_CONTROL");
  var out = {};
  if(!sh) return out;
  var v = sh.getDataRange().getValues();
  var h = headerIndex_(v[0]);
  for(var i = 1; i < v.length; i++){
    var m = String(v[i][h["model"]]||"").trim();
    if(!m) continue;
    out[m] = {model:m, status:String(v[i][h["status"]]||""), rev:String(v[i][h["rev"]]),
              lockedBy:String(v[i][h["locked_by"]]||""),
              lockedOn: v[i][h["locked_on"]] instanceof Date ? v[i][h["locked_on"]].toISOString() : String(v[i][h["locked_on"]]||""),
              lastEcn:String(v[i][h["last_ecn"]]||"")};
  }
  return out;
}

function getBomList(){
  try{
    var ss = bomSS_();
    var ctl = bomControl_(ss);
    var models = Object.keys(ctl).map(function(k){
      var c = ctl[k];
      var tab = ss.getSheetByName(k);
      c.hasTab = !!tab;
      c.parts = tab ? Math.max(tab.getLastRow() - 1, 0) : 0;
      return c;
    });
    return {ok:true, models:models};
  }catch(e){
    console.error(e); return {ok:false, error:"Cannot open the BOM sheet. Ask an admin to check access to it."};
  }
}

function readBom_(ss, model){
  var tab = ss.getSheetByName(model);
  if(!tab) return null;
  var v = tab.getDataRange().getValues();
  var h = headerIndex_(v[0]);
  var parts = [];
  for(var i = 1; i < v.length; i++){
    var pn = String(v[i][h["part_no"]]||"").trim();
    if(!pn) continue;
    var altRaw = h["alternate part"] !== undefined ? String(v[i][h["alternate part"]]||"") : "";
    parts.push({
      partNo: pn,
      description: String(v[i][h["part_description"]]||""),
      imageUrl: String(v[i][h["image_url"]]||""),
      alternates: altRaw.split(/[,;\/\n]+/).map(function(x){ return x.trim(); }).filter(String),
      supplier: String(v[i][h["supplier"]]||""),
      uom: String(v[i][h["uom"]]||""),
      qps: Number(v[i][h["qps"]])
    });
  }
  return parts;
}

/* part number → {cat, sub} from PART_MASTER (one place for the classification) */
function partClassMap_(ss){
  var out = {}, m = ss.getSheetByName("PART_MASTER");
  if(!m || m.getLastRow() < 2) return out;
  var v = m.getDataRange().getValues(), h = v[0].map(String), ci = catColOf_(h) - 1, si = subColOf_(h) - 1;
  if(ci < 0) return out;
  for(var i = 1; i < v.length; i++){ var k = String(v[i][0] || "").replace(/^'/, "").trim().toUpperCase(); if(k) out[k] = {cat:String(v[i][ci] || "").trim(), sub:si >= 0 ? String(v[i][si] || "").trim() : ""}; }
  return out;
}
function getBom(d){
  var model = String(d.model||"").trim();
  if(!model) return {ok:false, error:"No BOM model given. Set the Lumio model number for this model."};
  try{
    var ss = bomSS_();
    var parts = readBom_(ss, model);
    if(!parts) return {ok:false, error:"No BOM tab named \"" + model + "\" in the BOM sheet."};
    var ctl = bomControl_(ss)[model] || {model:model, status:"", rev:""};
    var cls = partClassMap_(ss);
    parts.forEach(function(p){ var c = cls[String(p.partNo).trim().toUpperCase()] || {}; p.category = c.cat || ""; p.subCategory = c.sub || ""; });
    return {ok:true, model:model, control:ctl, parts:parts};
  }catch(e){
    console.error(e); return {ok:false, error:"Cannot open the BOM sheet. Ask an admin to check access to it."};
  }
}

/* A model BOM as it stood at an older revision (for batches built on it), for every signed-in user. */
function getBomRev(d){
  var r = BOMX.call({fn:"getBomAtRevision", args:{model:String(d.model||""), rev:d.rev}, _session:d._session});
  if(!r.ok) return r;
  var b = r.data;
  return {ok:true, model:b.model, rev:b.rev, current:b.current, status:b.status, source:b.source, lastEcn:b.asOfEcn||"",
          parts:b.parts.map(function(p){ return {partNo:p.partNo, description:p.desc, imageUrl:p.img, qps:p.qps, category:p.cat||"", subCategory:p.sub||""}; })};
}

function nextVerId_(log){
  var v = log.getDataRange().getValues(), max = 0;
  for(var i = 1; i < v.length; i++){
    var m = String(v[i][0]||"").match(/(\d+)\s*$/);
    if(m) max = Math.max(max, Number(m[1]));
  }
  return "VER-" + ("0000" + (max + 1)).slice(-4);
}

function setBomStatus_(batchName, status, verId, rev){
  var sh = getOrCreateSheet("Batches",[]);
  ensureStageHeaders_(sh);
  var v = sh.getDataRange().getValues();
  var n = 0;
  for(var i = 1; i < v.length; i++){
    if(String(v[i][0]) !== String(batchName)) continue;
    sh.getRange(i+1, COL_BOM_STATUS, 1, 2).setValues([[status, verId||""]]);
    if(rev !== undefined && rev !== "") sh.getRange(i+1, COL_BOM_REV).setValue(rev);
    n++;
  }
  return n;
}

function submitBomVerification(d){
  var batchName = String(d.batchName||"").trim();
  var model = String(d.model||"").trim();
  var items = d.items || [];
  if(!batchName || !model) return {ok:false, error:"Batch and BOM model are required"};

  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try{
    // batch must exist and still need BOM verification
    var bv = getOrCreateSheet("Batches",[]).getDataRange().getValues(), cur = null, bModel = "";
    for(var b = 1; b < bv.length; b++){ if(String(bv[b][0]) === batchName){ cur = String(bv[b][COL_BOM_STATUS-1]||""); bModel = String(bv[b][11]||""); break; } }
    if(cur === null) return {ok:false, error:"Batch " + batchName + " not found"};
    if(cur === "Passed") return {ok:false, error:"BOM verification for this batch has already passed."};
    if(cur !== "Pending" && cur !== "Failed") return {ok:false, error:"This batch does not need BOM verification."};
    var spec = findModel_(bModel);
    if(!spec || spec.lumioModel !== model) return {ok:false, error:"This batch must be verified against the BOM of its own model" + (spec && spec.lumioModel ? " (" + spec.lumioModel + ")" : "") + "."};

    var ss = bomSS_();
    var parts = readBom_(ss, model);
    if(!parts) return {ok:false, error:"No BOM tab named \"" + model + "\" in the BOM sheet."};
    var ctl = bomControl_(ss)[model] || {status:"", rev:""};
    if(ctl.status && ctl.status.toLowerCase() !== "locked")
      return {ok:false, error:"The BOM for " + model + " is " + ctl.status + " (being changed). Lock it before verifying."};

    var byPart = {};
    items.forEach(function(it){ byPart[String(it.partNo||"").trim()] = it; });
    var missing = parts.filter(function(p){ return !byPart[p.partNo]; });
    if(missing.length) return {ok:false, error:missing.length + " BOM parts were not checked (BOM may have changed). Reload the BOM and check again."};

    var rows = [], dev = 0;
    for(var pi = 0; pi < parts.length; pi++){
      var p = parts[pi], it = cleanBomItem_(byPart[p.partNo]);
      if(!it) return {ok:false, error:"Part " + p.partNo + ": enter the quantity found."};
      var j = judgeBomItem_(p, it);
      if(j.state === "open") return {ok:false, error:"Part " + p.partNo + " is not finished: " + j.why + "."};
      if(j.state === "deviation") dev++;
      if(j.state === "deviation" && !it.remark) return {ok:false, error:"Remark is required for the deviation on " + p.partNo + "."};
      rows.push({p:p, lotPn:safe_(j.found, 80), lotQ:j.total, remark:safe_(it.remark, 500), res:j.result, locs:safe_(bomLocText_(it), 2000)});
    }
    var log = ss.getSheetByName("BOM_VERIFY_LOG");
    var det = ss.getSheetByName("LOT_BOM_DETAIL");
    if(!log || !det) return {ok:false, error:"BOM_VERIFY_LOG or LOT_BOM_DETAIL tab missing in the BOM sheet"};
    var verId = nextVerId_(log);
    var when = Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd HH:mm:ss");
    var result = dev === 0 ? "All matched" : "Deviation";
    log.appendRow([verId, when, model, safe_(batchName, 80), ctl.rev, String(ctl.status).toLowerCase() === "locked" ? "Locked" : "Not locked", parts.length, dev, result,
                   safe_(d.by||"", 80), safe_(d.remarks||"", 1000)]);
    if(det.getRange(1, 13).getValue() === "") det.getRange(1, 13).setValue("Locations (stage: qty)");
    var detail = rows.map(function(r){
      return [verId, model, safe_(batchName, 80), ctl.rev, safe_(r.p.partNo, 80), safe_(r.p.description, 500), safe_(r.p.imageUrl, 500), r.p.qps,
              r.lotPn, r.lotQ, r.remark, r.res, r.locs];
    });
    det.getRange(det.getLastRow()+1, 1, detail.length, detail[0].length).setValues(detail);

    var status = dev === 0 ? "Passed" : "Failed";
    setBomStatus_(batchName, status, verId, ctl.rev);
    deleteBomDraft_(batchName);
    return {ok:true, verId:verId, status:status, partsChecked:parts.length, deviations:dev, result:result};
  }catch(e){
    var msg = String(e && e.message || e);
    if(/^Remark is required/.test(msg)) return {ok:false, error:msg};
    console.error("submitBomVerification failed: " + (e && e.stack || e));
    return {ok:false, error:"Could not save the BOM verification. Please try again."};
  }finally{
    lock.releaseLock();
  }
}

function getBomVerification(d){
  try{
    var ss = bomSS_();
    var log = ss.getSheetByName("BOM_VERIFY_LOG"), det = ss.getSheetByName("LOT_BOM_DETAIL");
    if(!log || !det) return {ok:false, error:"Verification tabs missing in the BOM sheet"};
    var want = String(d.verId||""), batch = String(d.batchName||"");
    var lv = log.getDataRange().getValues(), head = null;
    for(var i = lv.length - 1; i >= 1; i--){
      if((want && String(lv[i][0]) === want) || (!want && batch && String(lv[i][3]) === batch)){
        head = {verId:String(lv[i][0]), time: lv[i][1] instanceof Date ? Utilities.formatDate(lv[i][1], TZ, "yyyy-MM-dd HH:mm:ss") : String(lv[i][1]),
                model:String(lv[i][2]), lot:String(lv[i][3]), rev:String(lv[i][4]), bomStatus:String(lv[i][5]),
                partsChecked:Number(lv[i][6]), deviations:Number(lv[i][7]), result:String(lv[i][8]),
                by:String(lv[i][9]), remarks:String(lv[i][10]||"")};
        break;
      }
    }
    if(!head) return {ok:true, found:false};
    var dv = det.getDataRange().getValues(), items = [], cls = partClassMap_(ss);
    for(var j = 1; j < dv.length; j++){
      if(String(dv[j][0]) !== head.verId) continue;
      items.push({partNo:String(dv[j][4]), description:String(dv[j][5]), imageUrl:String(dv[j][6]),
                  bomQps:dv[j][7], lotPartNo:String(dv[j][8]), lotQps:dv[j][9], remark:String(dv[j][10]||""), result:String(dv[j][11]),
                  locations:String(dv[j][12]||""),
                  category:(cls[String(dv[j][4]).trim().toUpperCase()] || {}).cat || "", subCategory:(cls[String(dv[j][4]).trim().toUpperCase()] || {}).sub || ""});
    }
    return {ok:true, found:true, verification:head, items:items};
  }catch(e){
    console.error(e); return {ok:false, error:"Cannot open the BOM sheet. Ask an admin to check access to it."};
  }
}

/* ── BOM verification items and drafts ──────────────────────────────
   An item is what was found for one BOM part:
     found  = part number found on the material (blank = the BOM part)
     lines  = stage-wise quantities [{loc, qty, note}]; their total is compared with the BOM QPS
     remark = why it differs; ecn = deviation confirmed, an ECN is to be raised
   Result: Matched when the part (or an approved alternate) and the total QPS agree.
   A deviation is a different part, a total above the QPS, or a shortage confirmed with ecn;
   a total still below the QPS (stages not all entered yet) stays open. */
function cleanBomItem_(it){
  if(!it || typeof it !== "object") return null;
  var lines = Array.isArray(it.lines) ? it.lines.slice(0, 50) : [];
  if(!lines.length && it.lotQps !== undefined && it.lotQps !== "") lines = [{loc:"", qty:it.lotQps}];   // older drafts
  return {
    found : cleanStr_(it.found !== undefined ? it.found : (it.lotPartNo || ""), 80).trim(),
    lines : lines.map(function(l){ l = l || {}; return {loc:cleanStr_(l.loc, 80).trim(), qty:cleanNum_(l.qty), note:cleanStr_(l.note, 200).trim()}; }),
    remark: cleanStr_(it.remark, 500).trim(),
    ecn   : !!it.ecn
  };
}
function judgeBomItem_(p, it){
  var found = it.found || p.partNo;
  var okPn = found === p.partNo || (p.alternates || []).indexOf(found) > -1;
  var total = 0, blank = 0;
  it.lines.forEach(function(l){ if(l.qty === "" || l.qty < 0) blank++; else total += Number(l.qty); });
  total = Math.round(total * 1e6) / 1e6;
  if(!it.lines.length || blank) return {state:"open", why:"a quantity is missing", found:found, total:total};
  if(it.lines.length > 1 && it.lines.some(function(l){ return !l.loc; })) return {state:"open", why:"enter the location of each quantity", found:found, total:total};
  var qps = Number(p.qps), okQ = Math.abs(total - qps) < 1e-9;
  if(okPn && okQ) return {state:"match", result:"Matched", found:found, total:total};
  if(okPn && total < qps && !it.ecn) return {state:"open", why:total + " of " + qps + " entered", found:found, total:total};
  return {state:"deviation", found:found, total:total,
          result: total === 0 ? "Not used in lot" : !okPn ? "Part changed" : "QPS changed"};
}
function bomLocText_(it){
  return it.lines.map(function(l){ return (l.loc || "All") + ": " + l.qty + (l.note ? " (" + l.note + ")" : ""); }).join("; ");
}
var BOM_DRAFT_COLS = ["Batch","Model","Version","UpdatedBy","UpdatedAt","Checked","Total","Deviations","EcnPending","Open","Data1","Data2","Data3","Data4","Data5","Data6","Data7","Data8"];
var BOM_DRAFT_CHUNK = 45000;
function bomDraftSheet_(){ return getOrCreateSheet("BomDrafts", BOM_DRAFT_COLS); }
function bomDraftRow_(v, batch){
  for(var i = 1; i < v.length; i++) if(String(v[i][0]) === batch) return i;
  return -1;
}
function bomDraftSummaries_(){
  var sh = getSpreadsheet().getSheetByName("BomDrafts"), out = {};
  if(!sh || sh.getLastRow() < 2) return out;
  var v = sh.getRange(2, 1, sh.getLastRow() - 1, 10).getValues();
  v.forEach(function(r){
    if(!r[0]) return;
    out[String(r[0])] = {model:String(r[1]), by:String(r[3]), at: r[4] instanceof Date ? r[4].toISOString() : String(r[4]),
                         checked:Number(r[5])||0, total:Number(r[6])||0, deviations:Number(r[7])||0, ecn:Number(r[8])||0, open:Number(r[9])||0};
  });
  return out;
}
function getBomDraft(d){
  var batch = String(d.batchName||"").trim();
  var sh = bomDraftSheet_(), v = sh.getDataRange().getValues(), i = bomDraftRow_(v, batch);
  if(i < 0) return {ok:true, draft:null};
  var json = v[i].slice(10).map(function(x){ return String(x).replace(/^~/, ""); }).join("");
  var data = {};
  try{ data = JSON.parse(json || "{}"); }catch(e){ data = {}; }
  return {ok:true, draft:{model:String(v[i][1]), version:Number(v[i][2])||0, by:String(v[i][3]),
          at: v[i][4] instanceof Date ? v[i][4].toISOString() : String(v[i][4]), data:data}};
}
function saveBomDraft(d){
  var batch = String(d.batchName||"").trim(), model = String(d.model||"").trim();
  if(!batch || !model) return {ok:false, error:"Batch and BOM model are required"};
  var src = d.items && typeof d.items === "object" && !Array.isArray(d.items) ? d.items : {};
  var keys = Object.keys(src);
  if(keys.length > 3000) return {ok:false, error:"Too many parts in the draft"};
  var items = {};
  keys.forEach(function(k){ var c = cleanBomItem_(src[k]); if(c) items[cleanStr_(k, 80)] = c; });
  var data = {items:items, remarks:cleanStr_(d.remarks, 1000), rev:cleanStr_(d.rev, 20)};
  var json = JSON.stringify(data);
  if(json.length > BOM_DRAFT_CHUNK * 8) return {ok:false, error:"The draft is too large to save"};
  var chunks = [];
  // every piece starts with "~" so the sheet never reads it as a number or a formula
  for(var c = 0; c < 8; c++){ var piece = json.substring(c * BOM_DRAFT_CHUNK, (c + 1) * BOM_DRAFT_CHUNK); chunks.push(piece ? "~" + piece : ""); }
  var sum = d.summary || {}, n = function(x){ x = Number(x); return isFinite(x) && x >= 0 ? Math.round(x) : 0; };

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try{
    var bv = getOrCreateSheet("Batches",[]).getDataRange().getValues(), cur = null;
    for(var b = 1; b < bv.length; b++) if(String(bv[b][0]) === batch){ cur = String(bv[b][COL_BOM_STATUS-1]||""); break; }
    if(cur === null) return {ok:false, error:"Batch " + batch + " not found"};
    if(cur !== "Pending" && cur !== "Failed") return {ok:false, error:"BOM verification for this batch is " + (cur || "not required") + "; the draft was not saved."};
    var sh = bomDraftSheet_(), v = sh.getDataRange().getValues(), i = bomDraftRow_(v, batch);
    var ver = i < 0 ? 0 : (Number(v[i][2]) || 0);
    if(d.baseVersion !== undefined && d.baseVersion !== null && Number(d.baseVersion) !== ver)
      return {ok:false, conflict:true, error:"Someone else saved this draft (" + String(i < 0 ? "deleted" : v[i][3]) + "). Reopen the BOM verification to load the latest draft."};
    var row = [safe_(batch, 80), safe_(model, 80), ver + 1, safe_(d.by||"", 80), new Date(),
               n(sum.checked), n(sum.total), n(sum.deviations), n(sum.ecn), n(sum.open)].concat(chunks);
    if(i < 0) sh.appendRow(row); else sh.getRange(i + 1, 1, 1, row.length).setValues([row]);
    return {ok:true, version:ver + 1, at:new Date().toISOString()};
  } finally { lock.releaseLock(); }
}
function deleteBomDraft_(batch){
  var sh = getSpreadsheet().getSheetByName("BomDrafts");
  if(!sh) return;
  var v = sh.getDataRange().getValues(), i = bomDraftRow_(v, batch);
  if(i > 0) sh.deleteRow(i + 1);
}

/* Admin: change a batch's BOM step (Waived = not required, Pending = require verification) */
function setBatchStage(d){
  var st = String(d.bomStatus||"");
  if(["Waived","Pending"].indexOf(st) === -1) return {ok:false, error:"Unsupported status"};
  var n = setBomStatus_(String(d.batchName||""), st, st === "Waived" ? safe_("Waived by " + String(d.by||"admin"), 80) : "");
  return n ? {ok:true, lots:n} : {ok:false, error:"Batch not found"};
}

/* =====================================================================
   BOM MANAGEMENT (native). Same rules as the Part DB tools; data in this spreadsheet.
   Ported from PartDB.gs. Everything here is reached through the "bom" action only.
   ===================================================================== */
/* Category / Sub Category columns of PART_MASTER, found by header name (used by the portal and the BOM engine) */
function catColOf_(mh) { const i = mh.findIndex(h => /^(part[\s_-]*)?category$/i.test(String(h).trim())); return i >= 0 ? i + 1 : 0; }
function subColOf_(mh) { const i = mh.findIndex(h => /^(part[\s_-]*)?sub[\s_-]*category$/i.test(String(h).trim())); return i >= 0 ? i + 1 : 0; }
var BOMX = (function(){
const IMAGE_FOLDER_ID = '1xwpe_z03u3dk2z40QHJ_559yDouuAFHM';
const SHEET_NAME      = 'PART_MASTER';
const HEADER_ROW      = 1;
const COL_PART_NO     = 1;   // A
const COL_IMAGE       = 3;   // C  (=IMAGE formula goes here)
const COL_IMAGE_URL   = 4;   // D  (raw link, used by other tools)
const ROW_HEIGHT_PX   = 90;  // row height so thumbnails are readable
const THUMB_WIDTH     = 400; // px width requested from Drive
const MAKE_PUBLIC     = true; // set false if your domain blocks link sharing

function dedupePartMaster_() {
  const sheet = dataSS_().getSheetByName(SHEET_NAME);
  if (!sheet) return { removed: 0, parts: [] };
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow <= HEADER_ROW || lastCol === 0) return { removed: 0, parts: [] };

  const numRows = lastRow - HEADER_ROW;
  const rng   = sheet.getRange(HEADER_ROW + 1, 1, numRows, lastCol);
  const vals  = rng.getValues();
  const forms = rng.getFormulas();

  // A column counts as a "formula column" (e.g. the =IMAGE() column) if any
  // row in it currently holds a formula - those are written back with
  // setFormulas, everything else with setValues, so neither call clobbers
  // the other's cells.
  const formulaCol = [];
  for (let c = 0; c < lastCol; c++) formulaCol.push(forms.some(r => r[c]));

  const firstRowOf = {};
  const dupRowIdx  = [];
  const removedParts = [];

  for (let i = 0; i < vals.length; i++) {
    const key = norm_(vals[i][COL_PART_NO - 1]);
    if (!key) continue;
    if (!(key in firstRowOf)) { firstRowOf[key] = i; continue; }

    const keepIdx = firstRowOf[key];
    for (let c = 0; c < lastCol; c++) {
      const keptIsBlank = formulaCol[c]
        ? !forms[keepIdx][c]
        : (vals[keepIdx][c] === '' || vals[keepIdx][c] === null || vals[keepIdx][c] === undefined);
      if (!keptIsBlank) continue;
      if (formulaCol[c]) {
        if (forms[i][c]) forms[keepIdx][c] = forms[i][c];
      } else if (vals[i][c] !== '' && vals[i][c] !== null && vals[i][c] !== undefined) {
        vals[keepIdx][c] = vals[i][c];
      }
    }
    dupRowIdx.push(i);
    removedParts.push(String(vals[i][COL_PART_NO - 1]).trim());
  }

  if (!dupRowIdx.length) return { removed: 0, parts: [] };

  for (let c = 0; c < lastCol; c++) {
    const colRange = sheet.getRange(HEADER_ROW + 1, c + 1, numRows, 1);
    if (formulaCol[c]) colRange.setFormulas(forms.map(r => [r[c]]));
    else colRange.setValues(vals.map(r => [r[c]]));
  }

  dupRowIdx.slice().sort((a, b) => b - a).forEach(i => sheet.deleteRow(HEADER_ROW + 1 + i));

  return { removed: dupRowIdx.length, parts: removedParts };
}

// ======================================================================
//        SHARED HELPERS, SYSTEM SHEETS, BOM LOCK, ECN LOG
// ======================================================================
const CONTROL_SHEET = 'BOM_CONTROL';
const ECN_SHEET     = 'ECN_HISTORY';
const VERIFY_SHEET  = 'BOM_VERIFY_LOG';
const LOT_SHEET     = 'LOT_BOM_DETAIL';
const LOTVIEW_SHEET = 'LOT_BOM_VIEW';
const PROTECT_DESC  = 'BOM LOCKED - change only via Part DB menu with an ECN';
const QPS_HEADER    = 'QPS';
const DESC_COL      = 2;   // B = fallback description column, used only if no header matches /desc/i

const CONTROL_HDR = ['Model', 'Status', 'Rev', 'Locked_By', 'Locked_On', 'Last_ECN'];
const ECN_HDR     = ['Date_Time', 'ECN_No', 'Model', 'BOM_Rev', 'Part_No', 'Action',
                     'Old_QPS', 'New_QPS', 'Description', 'Effective_Date', 'Document_Link', 'Changed_By'];
const ECN_DOC_FOLDER = 'ECN_Documents'; // Drive folder name, created alongside the spreadsheet
const VERIFY_HDR  = ['Ver_ID', 'Date_Time', 'Model', 'Lot_No', 'BOM_Rev', 'BOM_Status',
                     'Parts_Checked', 'Deviations', 'Result', 'Verified_By', 'Remarks'];
// LOT_HDR is defined in the verification module (BOM-interface column order).

// ---------------------------- basic helpers ----------------------------
function norm_(v) { return String(v === null || v === undefined ? '' : v).trim().toUpperCase(); }

function txt_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
  return v === null || v === undefined ? '' : String(v);
}

function now_() {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
}

function user_() {
  let u = '';
  try { u = Session.getActiveUser().getEmail() || Session.getEffectiveUser().getEmail(); } catch (e) {}
  return u || 'unknown';
}

function withLock_(fn) {
  const l = LockService.getDocumentLock() || LockService.getScriptLock();
  l.waitLock(30000);
  try { return fn(); } finally { l.releaseLock(); }
}

function isSystemSheet_(name) {
  return [SHEET_NAME, COMPARE_SHEET, CONTROL_SHEET, ECN_SHEET, VERIFY_SHEET, LOT_SHEET, LOTVIEW_SHEET]
    .indexOf(name) >= 0;
}

/** Model sheets = every sheet that is not a system sheet and has a Part_No heading in row 1
 *  (the spreadsheet also holds the portal's own tabs: Batches, Master, Users, ...). */
function getModelSheets_() {
  return dataSS_().getSheets().filter(s => {
    const n = s.getName();
    if (isSystemSheet_(n) || n === TWO_SHEET) return false;
    if (s.getLastColumn() < 1) return false;
    const h = s.getRange(HEADER_ROW, 1, 1, Math.min(s.getLastColumn(), 40)).getValues()[0];
    return h.some(x => String(x).toLowerCase().replace(/[^a-z0-9]/g, '') === 'partno');
  });
}

function headersOf_(sheet) {
  const lc = sheet.getLastColumn();
  if (lc === 0) return [];
  return sheet.getRange(HEADER_ROW, 1, 1, lc).getValues()[0].map(h => String(h).trim());
}

/** Column number of the Part_No column inside a model sheet. */
function partColIn_(sheet, masterHeaders) {
  const target = norm_(masterHeaders[COL_PART_NO - 1] || '');
  const idx = headersOf_(sheet).findIndex(h => norm_(h) === target);
  return idx >= 0 ? idx + 1 : 1;
}

/** Creates a system sheet (plain-text columns, header row) if missing. */
function sysSheet_(name, headers) {
  const ss = dataSS_();
  let sh = ss.getSheetByName(name);
  if (sh) return sh;
  const prev = ss.getActiveSheet();
  sh = ss.insertSheet(name);
  sh.getRange(1, 1, sh.getMaxRows(), headers.length).setNumberFormat('@');
  sh.getRange(1, 1, 1, headers.length).setValues([headers])
    .setFontWeight('bold').setBackground('#1a73e8').setFontColor('#ffffff');
  sh.setFrozenRows(1);
  sh.setColumnWidths(1, headers.length, 130);
  try { ss.setActiveSheet(prev); } catch (e) {}
  return sh;
}

function appendRows_(sh, rows) {
  if (!rows.length) return;
  sh.getRange(sh.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
}

/**
 * Gets a system sheet and makes sure its header row matches wantHeaders,
 * inserting any missing columns so old rows keep their data instead of
 * reading back shifted or blank once the schema gains a column. Each
 * missing header is anchored to insert right after whatever precedes it
 * in wantHeaders (so several new columns added at once still land in the
 * right order relative to each other). Existing sheets are migrated in
 * place; new sheets are created with the header already correct.
 */
function migratedSheet_(name, wantHeaders) {
  const sh = sysSheet_(name, wantHeaders);
  const have = headersOf_(sh).map(norm_);
  const want = wantHeaders.map(norm_);
  if (have.length && have.join('|') !== want.join('|')) {
    want.forEach((h, i) => {
      if (have.indexOf(h) < 0) {
        const anchor = i > 0 ? want[i - 1] : '';
        const afterIdx = anchor ? have.indexOf(anchor) : -1;
        const at = afterIdx >= 0 ? afterIdx + 1 : have.length;
        sh.insertColumnAfter(at || 1);
        have.splice(at, 0, h);
      }
    });
    sh.getRange(1, 1, 1, wantHeaders.length).setValues([wantHeaders])
      .setFontWeight('bold').setBackground('#1a73e8').setFontColor('#ffffff');
  }
  return sh;
}

// ---------------------------- BOM control (lock) ----------------------------
/** { MODEL_UPPER : {row, model, status, rev, by, on, ecn} } - read only. */
function controlMap_() {
  const sh = dataSS_().getSheetByName(CONTROL_SHEET);
  const map = {};
  if (!sh || sh.getLastRow() < 2) return map;
  sh.getRange(2, 1, sh.getLastRow() - 1, CONTROL_HDR.length).getValues().forEach((r, i) => {
    if (r[0]) map[norm_(r[0])] = {
      row: i + 2, model: String(r[0]), status: String(r[1]) || 'Unlocked',
      rev: Number(r[2]) || 0, by: txt_(r[3]), on: txt_(r[4]), ecn: txt_(r[5])
    };
  });
  return map;
}

function getControl_(model) {
  return controlMap_()[norm_(model)] || { row: 0, model: model, status: 'Unlocked', rev: 0, by: '', on: '', ecn: '' };
}

function setControl_(model, c) {
  const sh = sysSheet_(CONTROL_SHEET, CONTROL_HDR);
  const old = getControl_(model);
  const vals = [model, c.status, c.rev, c.by, c.on, c.ecn];
  if (old.row) sh.getRange(old.row, 1, 1, CONTROL_HDR.length).setValues([vals]);
  else appendRows_(sh, [vals]);
}

function countParts_(sheet, mh) {
  const n = sheet.getLastRow() - HEADER_ROW;
  if (n <= 0) return 0;
  return sheet.getRange(HEADER_ROW + 1, partColIn_(sheet, mh), n, 1).getValues()
    .filter(r => norm_(r[0])).length;
}


function getControlData() {
  const ctrl = controlMap_();
  const mh = headersOf_(dataSS_().getSheetByName(SHEET_NAME));
  return getModelSheets_().map(s => {
    const c = ctrl[norm_(s.getName())];
    return {
      model: s.getName(), parts: countParts_(s, mh),
      status: c ? c.status : 'Unlocked', rev: c ? c.rev : 0,
      by: c ? c.by : '', on: c ? c.on : '', ecn: c ? c.ecn : ''
    };
  });
}

function lockBom(model) {
  return withLock_(() => {
    const ss = dataSS_();
    const sh = ss.getSheetByName(model);
    if (!sh || isSystemSheet_(model)) throw uerr_('Model sheet not found: ' + model);
    const mh = headersOf_(ss.getSheetByName(SHEET_NAME));
    if (countParts_(sh, mh) === 0) throw uerr_('BOM is empty - add parts before locking.');
    const c = getControl_(model);
    if (c.status === 'Locked') throw uerr_(model + ' is already locked.');
    const rev = c.row ? c.rev + 1 : 0;   // first lock = Rev 0, re-lock after unlock = next rev
    setControl_(model, { status: 'Locked', rev: rev, by: user_(), on: now_(), ecn: c.ecn });
    appendRows_(migratedSheet_(ECN_SHEET, ECN_HDR),
      [[now_(), '-', model, rev, '', 'BOM LOCKED', '', '', 'BOM baseline locked', '', '', user_()]]);
    try {
      const p = sh.protect();
      p.setDescription(PROTECT_DESC);
      p.setWarningOnly(true);
    } catch (e) { Logger.log('Protect failed: ' + e.message); }
    return { ok: true };
  });
}

function unlockBom(model, reason) {
  return withLock_(() => {
    const ss = dataSS_();
    const sh = ss.getSheetByName(model);
    if (!sh) throw uerr_('Model sheet not found: ' + model);
    if (!String(reason || '').trim()) throw uerr_('Enter a reason for unlocking.');
    const c = getControl_(model);
    if (c.status !== 'Locked') throw uerr_(model + ' is not locked.');
    freezeCurrentRev_(model);   // keep the locked revision before it can be edited
    setControl_(model, { status: 'Unlocked', rev: c.rev, by: c.by, on: c.on, ecn: c.ecn });
    appendRows_(migratedSheet_(ECN_SHEET, ECN_HDR),
      [[now_(), '-', model, c.rev, '', 'BOM UNLOCKED', '', '', String(reason).trim(), '', '', user_()]]);
    try {
      sh.getProtections(SpreadsheetApp.ProtectionType.SHEET).forEach(p => {
        if (p.getDescription() === PROTECT_DESC) p.remove();
      });
    } catch (e) { Logger.log('Unprotect failed: ' + e.message); }
    return { ok: true };
  });
}

// ---------------------------- master + BOM change engine ----------------------------
/** 1-based column number of the first header matching re, or 0 if none. */
function findCol_(headers, re) {
  const i = headers.findIndex(h => re.test(String(h)));
  return i >= 0 ? i + 1 : 0;
}

function readMaster_() {
  const master = dataSS_().getSheetByName(SHEET_NAME);
  const mh = headersOf_(master);
  const last = master.getLastRow();
  let mVals = [], mForm = [];
  if (last > HEADER_ROW) {
    const rng = master.getRange(HEADER_ROW + 1, 1, last - HEADER_ROW, mh.length);
    mVals = rng.getValues();
    mForm = rng.getFormulas();
  }
  const idx = {};
  mVals.forEach((r, i) => {
    const k = norm_(r[COL_PART_NO - 1]);
    if (k && !(k in idx)) idx[k] = i;
  });
  // Description / image-URL columns are found by header name (e.g. "Description",
  // "Part Description", "Image_URL"), so this works whatever order PART_MASTER uses.
  // Falls back to the fixed DESC_COL / COL_IMAGE_URL only if no header matches.
  const descCol = findCol_(mh, /desc/i) || DESC_COL;
  const urlCol  = findCol_(mh, /image.*url|url.*image/i) || COL_IMAGE_URL;
  const catCol  = catColOf_(mh), subCol = subColOf_(mh);
  return { mh: mh, mVals: mVals, mForm: mForm, idx: idx, descCol: descCol, urlCol: urlCol, catCol: catCol, subCol: subCol };
}

/** Description + image URL of PART_MASTER row i (0-based), or blanks if i is undefined. */
function masterExtra_(ctx, i) {
  if (i === undefined || i === null) return { desc: '', img: '', cat: '', sub: '' };
  return {
    desc: ctx.descCol ? String(ctx.mVals[i][ctx.descCol - 1] || '').trim() : '',
    img:  ctx.urlCol  ? String(ctx.mVals[i][ctx.urlCol  - 1] || '').trim() : '',
    cat:  ctx.catCol  ? String(ctx.mVals[i][ctx.catCol  - 1] || '').trim() : '',
    sub:  ctx.subCol  ? String(ctx.mVals[i][ctx.subCol  - 1] || '').trim() : ''
  };
}

/** Makes sure the model sheet has headers and a QPS column. */
function ensureHeaders_(sheet, masterHeaders) {
  if (sheet.getLastRow() === 0 || sheet.getLastColumn() === 0) {
    sheet.getRange(1, 1, 1, masterHeaders.length + 1)
      .setValues([masterHeaders.concat([QPS_HEADER])]);
  }
  const headers = headersOf_(sheet);
  let qpsCol = headers.findIndex(h => norm_(h) === QPS_HEADER) + 1;
  if (!qpsCol) {
    qpsCol = headers.length + 1;
    sheet.getRange(HEADER_ROW, qpsCol).setValue(QPS_HEADER);
    headers.push(QPS_HEADER);
  }
  return { headers: headers, qpsCol: qpsCol };
}

/** Finds { row, qps } of a part in a model sheet, or null. */
function findInModel_(sheet, partNo, masterHeaders) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= HEADER_ROW) return null;
  const pc   = partColIn_(sheet, masterHeaders);
  const vals = sheet.getRange(HEADER_ROW + 1, pc, lastRow - HEADER_ROW, 1).getValues();
  const key  = norm_(partNo);
  for (let i = 0; i < vals.length; i++) {
    if (norm_(vals[i][0]) === key) {
      const row = HEADER_ROW + 1 + i;
      const qc  = headersOf_(sheet).findIndex(h => norm_(h) === QPS_HEADER) + 1;
      return { row: row, qps: qc ? sheet.getRange(row, qc).getValue() : '' };
    }
  }
  return null;
}

/** Works out what would change in one model sheet. Writes nothing (except a missing header). */
function planBom_(sheet, ctx, items, remove) {
  const h  = ensureHeaders_(sheet, ctx.mh);
  const pc = partColIn_(sheet, ctx.mh);
  const n  = Math.max(sheet.getLastRow() - HEADER_ROW, 0);
  const existing = {};
  let qv = [];
  if (n > 0) {
    const pv = sheet.getRange(HEADER_ROW + 1, pc, n, 1).getValues();
    qv = sheet.getRange(HEADER_ROW + 1, h.qpsCol, n, 1).getValues();
    pv.forEach((r, i) => {
      const k = norm_(r[0]);
      if (k && !(k in existing)) existing[k] = i;
    });
  }
  const changes = [], newRows = [], missing = [], removeIdx = [];

  (items || []).forEach(it => {
    const k = norm_(it.partNo), q = Number(it.qps);
    if (!(q > 0)) throw uerr_('Invalid QPS for ' + it.partNo);
    if (k in existing) {
      const old = qv[existing[k]][0];
      if (Number(old) !== q) {
        changes.push({ partNo: it.partNo, action: 'QPS changed', oldQ: old, newQ: q });
        qv[existing[k]][0] = q;
      }
    } else if (k in ctx.idx) {
      const i = ctx.idx[k];
      newRows.push(h.headers.map((name, j) => {
        if (j + 1 === h.qpsCol) return q;
        const m = ctx.mh.findIndex(x => norm_(x) === norm_(name));
        if (m < 0) return '';
        return ctx.mForm[i][m] || ctx.mVals[i][m];
      }));
      changes.push({ partNo: it.partNo, action: 'Added', oldQ: '', newQ: q });
    } else {
      missing.push(it.partNo);
    }
  });

  (remove || []).forEach(p => {
    const k = norm_(p);
    if (k in existing) {
      removeIdx.push(existing[k]);
      changes.push({ partNo: p, action: 'Removed', oldQ: qv[existing[k]][0], newQ: '' });
    }
  });
  return { h: h, n: n, qv: qv, newRows: newRows, removeIdx: removeIdx, changes: changes, missing: missing };
}

function applyBom_(sheet, plan) {
  if (plan.changes && plan.changes.length) freezeCurrentRev_(sheet.getName());
  if (plan.n > 0 && plan.changes.some(c => c.action === 'QPS changed'))
    sheet.getRange(HEADER_ROW + 1, plan.h.qpsCol, plan.n, 1).setValues(plan.qv);
  if (plan.newRows.length) {
    const start = Math.max(sheet.getLastRow(), HEADER_ROW) + 1;
    sheet.getRange(start, 1, plan.newRows.length, plan.h.headers.length).setValues(plan.newRows);
    sheet.setRowHeights(start, plan.newRows.length, ROW_HEIGHT_PX);
  }
  plan.removeIdx.slice().sort((a, b) => b - a).forEach(i => sheet.deleteRow(HEADER_ROW + 1 + i));
}

/**
 * Applies plans for one or more models. Locked models with changes
 * need an ECN (checked BEFORE anything is written) and get logged.
 */
function commitPlans_(list, ecn) {
  const ctrl = controlMap_();
  const locked = list.filter(x => x.plan.changes.length &&
    (ctrl[norm_(x.sheet.getName())] || {}).status === 'Locked');

  let e = null;
  if (locked.length) {
    const no   = String((ecn && ecn.no) || '').trim();
    const desc = String((ecn && ecn.desc) || '').trim();
    if (!no || !desc)
      throw uerr_('BOM of ' + locked.map(x => x.sheet.getName()).join(', ') +
        ' is LOCKED. Enter the ECN number and a change description.');
    e = { no: no, desc: desc };
  }

  list.forEach(x => applyBom_(x.sheet, x.plan));

  if (e) {
    const rows = [];
    locked.forEach(x => {
      const name = x.sheet.getName();
      const c = ctrl[norm_(name)];
      const rev = (c.rev || 0) + 1;
      setControl_(name, { status: 'Locked', rev: rev, by: c.by, on: c.on, ecn: e.no });
      x.plan.changes.forEach(ch =>
        rows.push([now_(), e.no, name, rev, ch.partNo, ch.action, ch.oldQ, ch.newQ, e.desc, '', '', user_()]));
    });
    appendRows_(migratedSheet_(ECN_SHEET, ECN_HDR), rows);
  }
}


/** Next auto ECN number: one past the highest existing ECN-#### in ECN_HISTORY. */
function nextEcnNo_() {
  const sh = migratedSheet_(ECN_SHEET, ECN_HDR);
  let max = 0;
  if (sh.getLastRow() > 1) {
    sh.getRange(2, 2, sh.getLastRow() - 1, 1).getValues().forEach(r => {
      const m = /^ECN-(\d+)$/i.exec(String(r[0]).trim());
      if (m) max = Math.max(max, parseInt(m[1], 10));
    });
  }
  return 'ECN-' + ('0000' + (max + 1)).slice(-4);
}

/** Looks up one part inside a model's current BOM, for the "before part" check in the ECN wizard. */
function getPartInModel(model, partNo) {
  const b = getVerifyBom(model);
  const key = norm_(partNo);
  const found = b.parts.find(p => norm_(p.partNo) === key);
  return {
    locked: b.locked, rev: b.rev,
    found: !!found,
    desc: found ? found.desc : '', img: found ? found.img : '', qps: found ? found.qps : ''
  };
}

/** Looks up one part in PART_MASTER itself, for live-checking new part numbers in the ECN wizard. */
function getMasterPart(partNo) {
  const ctx = readMaster_();
  const i = ctx.idx[norm_(partNo)];
  if (i === undefined) return { found: false, desc: '', img: '' };
  const ex = masterExtra_(ctx, i);
  return { found: true, desc: ex.desc, img: ex.img };
}

/**
 * Combined check for one "after" (new) part number in the ECN wizard: is it
 * in PART_MASTER at all, and - separately - is it already in the selected
 * model's current BOM (and at what QPS). The UI uses the second part to
 * offer "add to" / "subtract from" the existing QPS instead of just
 * overwriting it, for when the new part happens to already be on the BOM.
 */
function getAfterPartInfo(model, partNo) {
  const master = getMasterPart(partNo);
  let inModel = { found: false, qps: '' };
  if (model) {
    try {
      const r = getPartInModel(model, partNo);
      inModel = { found: r.found, qps: r.qps };
    } catch (e) { /* model not found yet, etc. - ignore, treat as not in model */ }
  }
  return { master: master, inModel: inModel };
}

/** Bulk version of getPartInModel - checks several "before" part numbers in one call (one sheet read). */
function getPartsInModel(model, partNos) {
  const b = getVerifyBom(model);
  const byKey = {};
  b.parts.forEach(p => { byKey[norm_(p.partNo)] = p; });
  return (partNos || []).map(partNo => {
    const found = byKey[norm_(partNo)];
    return {
      partNo: partNo, locked: b.locked, rev: b.rev, found: !!found,
      desc: found ? found.desc : '', img: found ? found.img : '', qps: found ? found.qps : ''
    };
  });
}

/** Bulk version of getMasterPart - checks several "after" part numbers in one call (one sheet read). */
function getMasterParts(partNos) {
  const ctx = readMaster_();
  return (partNos || []).map(partNo => {
    const i = ctx.idx[norm_(partNo)];
    if (i === undefined) return { partNo: partNo, found: false, desc: '', img: '' };
    const ex = masterExtra_(ctx, i);
    return { partNo: partNo, found: true, desc: ex.desc, img: ex.img };
  });
}

/** Today's date as yyyy-MM-dd in the spreadsheet's timezone, for the ECN wizard's effective-date default. */
function getTodayStr() {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

/**
 * Replaces one or more existing BOM parts with one or more new parts each
 * (a split, a straight swap, or a bulk batch of several old parts at once -
 * e.g. pasted in bulk from Excel). Always generates and logs ONE ECN
 * covering the whole batch, regardless of whether the model is currently
 * locked, and always bumps the model's BOM revision once - this tool is
 * the explicit "make an ECN" path.
 *
 * payload = { model, oldParts:[partNo,...] (or legacy oldPart: string),
 *             newParts:[{partNo,qps}], received (bool),
 *             docBase64, docMime, docName, reason, effectiveDate }
 */
function runEcnChange(payload) {
  return withLock_(() => {
    const ss = dataSS_();
    const model = String(payload.model || '').trim();
    const reason = String(payload.reason || '').trim();
    const effectiveDate = String(payload.effectiveDate || '').trim();
    const newParts = payload.newParts || [];

    // Accept either the new bulk "oldParts" array or the original single
    // "oldPart" string, de-duplicated and with blanks dropped.
    let oldParts = Array.isArray(payload.oldParts) ? payload.oldParts.slice() : [];
    if (!oldParts.length && payload.oldPart) oldParts = [payload.oldPart];
    oldParts = oldParts.map(p => String(p || '').trim()).filter(Boolean);
    const seenOld = {};
    oldParts = oldParts.filter(p => {
      const k = norm_(p);
      if (seenOld[k]) return false;
      seenOld[k] = true;
      return true;
    });

    const sheet = ss.getSheetByName(model);
    if (!sheet || isSystemSheet_(model)) throw uerr_('Model sheet not found: ' + model);
    if (!oldParts.length && !newParts.length) throw uerr_('Enter the parts to remove or replace, the parts to add, or both.');
    if (!reason) throw uerr_('Enter the reason for the change.');
    if (!effectiveDate) throw uerr_('Enter the effective date.');
    if (payload.received && !docLink_(payload.docUrl)) throw uerr_('Paste the link to the ECN document, or answer "No" if you have not received it yet.');

    const ctx = readMaster_();
    const notFound = oldParts.filter(p => !findInModel_(sheet, p, ctx.mh));
    if (notFound.length)
      throw uerr_('Not found in ' + model + '\'s current BOM, so they cannot be replaced: ' +
        notFound.join(', ') + '. Check the part number(s) and try again.');

    // If the same new part number is listed more than once (typed twice, or
    // split across rows by mistake), merge those rows into one by summing
    // their QPS rather than rejecting the ECN.
    const mergedByKey = {};
    const mergedOrder = [];
    newParts.forEach(p => {
      const k = norm_(p.partNo);
      if (!k) throw uerr_('One of the new part rows has no part number.');
      const q = Number(p.qps);
      if (!(q > 0)) throw uerr_('Enter a valid QPS for ' + p.partNo + '.');
      if (mergedByKey[k]) {
        mergedByKey[k].qps += q;
      } else {
        mergedByKey[k] = { partNo: p.partNo, qps: q };
        mergedOrder.push(k);
      }
    });
    const mergedNewParts = mergedOrder.map(k => mergedByKey[k]);

    // A part listed in BOTH the before and after lists (e.g. "replace P2
    // with P2 + P4", meaning "keep P2, also add P4") must not be deleted -
    // only parts that are being removed outright go to planBom_'s remove list.
    const keptKeys = {};
    mergedNewParts.forEach(p => { keptKeys[norm_(p.partNo)] = true; });
    const removeParts = oldParts.filter(p => !keptKeys[norm_(p)]);

    const plan = planBom_(sheet, ctx, mergedNewParts, removeParts);
    if (plan.missing.length)
      throw uerr_('Not in PART_MASTER yet, so they cannot be added: ' + plan.missing.join(', ') +
        '. Add them to PART_MASTER first, then run this ECN again.');

    const ecnNo = nextEcnNo_();
    const docUrl = payload.received ? docLink_(payload.docUrl) : '';

    applyBom_(sheet, plan);

    const c = getControl_(model);
    const rev = (c.row ? c.rev : -1) + 1;
    setControl_(model, { status: c.status || 'Unlocked', rev: rev, by: c.by, on: c.on, ecn: ecnNo });

    const rows = plan.changes.map(ch =>
      [now_(), ecnNo, model, rev, ch.partNo, ch.action, ch.oldQ, ch.newQ, reason, effectiveDate, docUrl, user_()]);
    appendRows_(migratedSheet_(ECN_SHEET, ECN_HDR), rows);

    return {
      ok: true, ecnNo: ecnNo, model: model, rev: rev, docUrl: docUrl,
      removed: removeParts, added: mergedNewParts.map(p => p.partNo + ' (QPS ' + p.qps + ')')
    };
  });
}

/** Recent ECN_HISTORY rows, newest first, optionally filtered to one model. */
function getEcnLog(model) {
  const sh = migratedSheet_(ECN_SHEET, ECN_HDR);
  if (sh.getLastRow() < 2) return [];
  const want = model ? norm_(model) : '';
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, ECN_HDR.length).getValues()
    .filter(r => !want || norm_(r[2]) === want)
    .map(r => ({
      when: txt_(r[0]), ecnNo: txt_(r[1]), model: txt_(r[2]), rev: txt_(r[3]), part: txt_(r[4]),
      action: txt_(r[5]), oldQ: txt_(r[6]), newQ: txt_(r[7]), reason: txt_(r[8]),
      effectiveDate: txt_(r[9]), docUrl: txt_(r[10]), by: txt_(r[11])
    }));
  return rows.reverse().slice(0, 300);
}

/**
 * All ECN_HISTORY rows sharing one ECN number, grouped for the "Edit ECN"
 * panel: the shared metadata (model, reason, effective date, document) plus
 * the list of individual part changes it covers (read-only - editing here
 * only corrects the metadata, never re-applies the BOM change).
 */
function getEcnByNo(ecnNo) {
  const want = norm_(ecnNo);
  const sh = migratedSheet_(ECN_SHEET, ECN_HDR);
  if (sh.getLastRow() < 2) return null;
  const all = sh.getRange(2, 1, sh.getLastRow() - 1, ECN_HDR.length).getValues();
  const mine = all.filter(r => norm_(r[1]) === want);
  if (!mine.length) return null;
  const first = mine[0];
  return {
    ecnNo: txt_(first[1]), model: txt_(first[2]), rev: txt_(first[3]),
    reason: txt_(first[8]), effectiveDate: txt_(first[9]), docUrl: txt_(first[10]), by: txt_(first[11]),
    changes: mine.map(r => ({
      part: txt_(r[4]), action: txt_(r[5]), oldQ: txt_(r[6]), newQ: txt_(r[7]), when: txt_(r[0])
    }))
  };
}

/**
 * Data for a formatted, printable ECN report: one entry per ECN (not per
 * part-change row), with its Before (old/removed) parts and After
 * (new/added, or qty-changed-to) parts separated out - each with its
 * PART_MASTER description alongside the part number - plus the reason,
 * effective date, the BOM revision it produced, who raised it and the
 * saved document link. Newest first.
 *
 * model: filter to just that model, or '' / omit for every model.
 * ecnNo: filter to just that one ECN number, or '' / omit for every ECN
 *        (within whatever model filter also applies).
 */
function getEcnReportData(model, ecnNo) {
  const sh = migratedSheet_(ECN_SHEET, ECN_HDR);
  if (sh.getLastRow() < 2) return [];
  const want = model ? norm_(model) : '';
  const wantEcn = ecnNo ? norm_(ecnNo) : '';
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, ECN_HDR.length).getValues()
    .filter(r => (!want || norm_(r[2]) === want) && (!wantEcn || norm_(r[1]) === wantEcn) && String(r[4]).trim()); // part-level rows only

  const ctx = readMaster_();
  const descOf = partNo => { const i = ctx.idx[norm_(partNo)]; return i === undefined ? '' : masterExtra_(ctx, i).desc; };

  const groups = {};
  const order = [];
  rows.forEach(r => {
    const no = txt_(r[1]);
    if (!groups[no]) {
      groups[no] = {
        ecnNo: no, model: txt_(r[2]), rev: Number(r[3]) || 0, when: txt_(r[0]),
        reasons: [], effectiveDate: txt_(r[9]), docUrl: txt_(r[10]), by: txt_(r[11]),
        before: [], after: []
      };
      order.push(no);
    }
    const g = groups[no];
    if (txt_(r[0]) > g.when) g.when = txt_(r[0]); // latest timestamp among this ECN's rows
    const reason = txt_(r[8]);
    if (reason && g.reasons.indexOf(reason) < 0) g.reasons.push(reason); // several when ECNs were merged
    const partNo = txt_(r[4]), action = txt_(r[5]), oldQ = r[6], newQ = r[7], desc = descOf(partNo);
    if (action === 'Removed') {
      g.before.push({ partNo: partNo, desc: desc, qps: oldQ, action: action });
    } else if (action === 'Added') {
      g.after.push({ partNo: partNo, desc: desc, qps: newQ, action: action });
    } else { // 'QPS changed' - the same part, before AND after at different quantities
      g.before.push({ partNo: partNo, desc: desc, qps: oldQ, action: action });
      g.after.push({ partNo: partNo, desc: desc, qps: newQ, action: action });
    }
  });

  return order.map(no => {
    const g = groups[no];
    g.reason = g.reasons.join(' | ');
    delete g.reasons;
    return g;
  }).sort((a, b) => (b.rev - a.rev) || (a.when < b.when ? 1 : -1));
}

/** Every ECN number on record (optionally for one model), for the report's ECN picker. */
function getAllEcnNos(model) {
  const sh = migratedSheet_(ECN_SHEET, ECN_HDR);
  if (sh.getLastRow() < 2) return [];
  const want = model ? norm_(model) : '';
  const seen = {};
  const out = [];
  sh.getRange(2, 1, sh.getLastRow() - 1, ECN_HDR.length).getValues().forEach(r => {
    const no = txt_(r[1]);
    if (!no || !String(r[4]).trim()) return;
    if (want && norm_(r[2]) !== want) return;
    if (seen[no]) return;
    seen[no] = true;
    out.push({ ecnNo: no, model: txt_(r[2]) });
  });
  return out.sort((a, b) => a.ecnNo < b.ecnNo ? 1 : -1);
}

/**
 * Corrects an ECN's metadata (reason / effective date / document) after the
 * fact, across every ECN_HISTORY row filed under that ECN number. Does NOT
 * touch which parts were added or removed - that record is the audit trail
 * of what actually happened on the sheet, and reopening it would break the
 * link between ECN_HISTORY and the BOM. To change the parts themselves,
 * generate a new ECN instead.
 *
 * payload = { ecnNo, reason, effectiveDate, received(bool), docBase64,
 *             docMime, docName, keepExistingDoc(bool) }
 */
function updateEcnMeta(payload) {
  return withLock_(() => {
    const ecnNo = String(payload.ecnNo || '').trim();
    const reason = String(payload.reason || '').trim();
    const effectiveDate = String(payload.effectiveDate || '').trim();
    if (!ecnNo) throw uerr_('Missing ECN number.');
    if (!reason) throw uerr_('Enter the reason for the change.');
    if (!effectiveDate) throw uerr_('Enter the effective date.');
    if (payload.received && !payload.keepExistingDoc && !docLink_(payload.docUrl))
      throw uerr_('Paste the link to the ECN document, or keep the existing one.');

    const sh = migratedSheet_(ECN_SHEET, ECN_HDR);
    const last = sh.getLastRow();
    if (last < 2) throw uerr_('ECN ' + ecnNo + ' was not found.');
    const rng = sh.getRange(2, 1, last - 1, ECN_HDR.length);
    const vals = rng.getValues();
    const want = norm_(ecnNo);
    const idxs = [];
    vals.forEach((r, i) => { if (norm_(r[1]) === want) idxs.push(i); });
    if (!idxs.length) throw uerr_('ECN ' + ecnNo + ' was not found.');

    const model = txt_(vals[idxs[0]][2]);
    let docUrl = txt_(vals[idxs[0]][10]);
    if (payload.received && !payload.keepExistingDoc) {
      docUrl = docLink_(payload.docUrl);
    } else if (!payload.received) {
      docUrl = '';
    }

    idxs.forEach(i => {
      vals[i][8] = reason;        // Description / reason
      vals[i][9] = effectiveDate; // Effective_Date
      vals[i][10] = docUrl;       // Document_Link
    });
    rng.setValues(vals);

    return { ok: true, ecnNo: ecnNo, model: model, docUrl: docUrl, rowsUpdated: idxs.length };
  });
}

/**
 * Deletes an ECN that was done by mistake: reverses what it changed on the
 * model's live BOM (an "Added" part is removed again, a "Removed" part is
 * put back at its old QPS, a "QPS changed" part is put back to its old
 * QPS), then deletes its rows from ECN_HISTORY and renumbers later
 * revisions to close the gap.
 *
 * This works on ANY ECN for the model, not only the latest one. It is safe
 * to do even when a later ECN exists, as long as that later ECN never
 * touched the same part(s) - in that case the live sheet still holds
 * exactly what this ECN set those parts to, so putting them back is
 * correct. If a later ECN DID touch the same part(s), reversing this one
 * blindly could clobber that later change, so it's refused instead, naming
 * which ECN(s) are in the way.
 */
function deleteEcn(ecnNo) {
  return withLock_(() => {
    const want = norm_(ecnNo);
    const sh = migratedSheet_(ECN_SHEET, ECN_HDR);
    const last = sh.getLastRow();
    if (last < 2) throw uerr_('ECN ' + ecnNo + ' was not found.');
    const rng = sh.getRange(2, 1, last - 1, ECN_HDR.length);
    const vals = rng.getValues();
    const idxs = [];
    vals.forEach((r, i) => { if (norm_(r[1]) === want) idxs.push(i); });
    if (!idxs.length) throw uerr_('ECN ' + ecnNo + ' was not found.');

    const model = txt_(vals[idxs[0]][2]);
    const ecnRev = Number(vals[idxs[0]][3]) || 0;
    const sheet = dataSS_().getSheetByName(model);
    if (!sheet || isSystemSheet_(model)) throw uerr_('Model sheet not found: ' + model);

    const hasPartRows = idxs.some(i => String(vals[i][4]).trim());
    if (!hasPartRows) throw uerr_('ECN ' + ecnNo + ' has no part changes to undo.');

    const modelWant = norm_(model);
    const touchedParts = {};
    idxs.forEach(i => { const p = txt_(vals[i][4]); if (p) touchedParts[norm_(p)] = true; });

    // Any LATER row for this model (a different ECN, a higher Rev) that touched the same part(s)?
    const conflicts = {};
    vals.forEach((r, i) => {
      if (idxs.indexOf(i) >= 0) return;
      if (norm_(r[2]) !== modelWant) return;
      if (Number(r[3]) <= ecnRev) return;
      const p = txt_(r[4]);
      if (p && touchedParts[norm_(p)]) conflicts[txt_(r[1])] = true;
    });
    const conflictList = Object.keys(conflicts);
    if (conflictList.length)
      throw uerr_('Cannot delete ' + ecnNo + ' - ' + conflictList.join(', ') +
        ' changed the same part(s) afterwards (' + Object.keys(touchedParts).join(', ') + '). ' +
        'Delete ' + (conflictList.length > 1 ? 'those ECNs' : conflictList[0]) + ' first (most recent first), ' +
        'or use "BOM version history" to restore an earlier revision instead.');

    const ctx = readMaster_();
    const toAdd = [], toRemove = [];
    idxs.forEach(i => {
      const r = vals[i];
      const partNo = txt_(r[4]);
      if (!partNo) return;
      const action = txt_(r[5]);
      const oldQ = r[6];
      if (action === 'Added') toRemove.push(partNo);
      else toAdd.push({ partNo: partNo, qps: oldQ }); // "Removed" or "QPS changed" -> put old QPS back
    });

    const plan = planBom_(sheet, ctx, toAdd, toRemove);
    if (plan.missing.length)
      throw uerr_('Cannot undo ' + ecnNo + ' - part(s) no longer in PART_MASTER: ' + plan.missing.join(', '));
    applyBom_(sheet, plan);

    const keepRows = vals.filter((r, i) => idxs.indexOf(i) < 0);

    // Close the numbering gap: if other rows still occupy ecnRev (e.g. it was a merged
    // revision with more than one ECN in it), later revisions keep their numbers as-is;
    // otherwise everything after ecnRev shifts down by one.
    const stillAtEcnRev = keepRows.some(r => norm_(r[2]) === modelWant && Number(r[3]) === ecnRev);
    const shiftAmount = stillAtEcnRev ? 0 : 1;
    keepRows.forEach(r => {
      if (norm_(r[2]) !== modelWant) return;
      const rv = Number(r[3]);
      if (rv > ecnRev) r[3] = rv - shiftAmount;
    });

    sh.getRange(2, 1, last - 1, ECN_HDR.length).clearContent();
    if (keepRows.length) sh.getRange(2, 1, keepRows.length, ECN_HDR.length).setValues(keepRows);

    const c = getControl_(model);
    let newRev;
    if (c.rev === ecnRev) newRev = stillAtEcnRev ? ecnRev : ecnRev - 1;
    else if (c.rev > ecnRev) newRev = c.rev - shiftAmount;
    else newRev = c.rev;

    let lastEcnNo = '';
    keepRows.forEach(r => { if (norm_(r[2]) === modelWant && Number(r[3]) === newRev) lastEcnNo = txt_(r[1]); });
    setControl_(model, { status: c.status || 'Unlocked', rev: newRev, by: c.by, on: c.on, ecn: lastEcnNo });

    return { ok: true, ecnNo: ecnNo, model: model, newRev: newRev, partsReverted: idxs.length };
  });
}

/**
 * Removes an ECN's rows from ECN_HISTORY WITHOUT touching the live BOM at
 * all - for cleaning up a duplicate/accidental entry whose changes are
 * already reflected by another ECN (e.g. the same change got submitted
 * twice), where the current BOM is already correct and only the extra
 * history record needs to go. Unlike deleteEcn(), this does nothing to the
 * model's sheet, so it never conflicts with later ECNs - but for that same
 * reason it's on the caller to be sure the ECN being removed is genuinely
 * redundant. If its changes are NOT duplicated elsewhere, removing its
 * record this way leaves the BOM looking like it changed with no ECN to
 * explain why. Still closes the revision-numbering gap it leaves behind.
 */
function deleteEcnRecordOnly(ecnNo) {
  return withLock_(() => {
    const want = norm_(ecnNo);
    const sh = migratedSheet_(ECN_SHEET, ECN_HDR);
    const last = sh.getLastRow();
    if (last < 2) throw uerr_('ECN ' + ecnNo + ' was not found.');
    const rng = sh.getRange(2, 1, last - 1, ECN_HDR.length);
    const vals = rng.getValues();
    const idxs = [];
    vals.forEach((r, i) => { if (norm_(r[1]) === want) idxs.push(i); });
    if (!idxs.length) throw uerr_('ECN ' + ecnNo + ' was not found.');

    const model = txt_(vals[idxs[0]][2]);
    const ecnRev = Number(vals[idxs[0]][3]) || 0;
    const modelWant = norm_(model);

    const keepRows = vals.filter((r, i) => idxs.indexOf(i) < 0);

    const stillAtEcnRev = keepRows.some(r => norm_(r[2]) === modelWant && Number(r[3]) === ecnRev);
    const shiftAmount = stillAtEcnRev ? 0 : 1;
    keepRows.forEach(r => {
      if (norm_(r[2]) !== modelWant) return;
      const rv = Number(r[3]);
      if (rv > ecnRev) r[3] = rv - shiftAmount;
    });

    sh.getRange(2, 1, last - 1, ECN_HDR.length).clearContent();
    if (keepRows.length) sh.getRange(2, 1, keepRows.length, ECN_HDR.length).setValues(keepRows);

    const c = getControl_(model);
    let newRev;
    if (c.rev === ecnRev) newRev = stillAtEcnRev ? ecnRev : ecnRev - 1;
    else if (c.rev > ecnRev) newRev = c.rev - shiftAmount;
    else newRev = c.rev;

    let lastEcnNo = '';
    keepRows.forEach(r => { if (norm_(r[2]) === modelWant && Number(r[3]) === newRev) lastEcnNo = txt_(r[1]); });
    setControl_(model, { status: c.status || 'Unlocked', rev: newRev, by: c.by, on: c.on, ecn: lastEcnNo });

    return { ok: true, ecnNo: ecnNo, model: model, newRev: newRev, rowsRemoved: idxs.length };
  });
}

// ======================================================================
//              BOM VERSION HISTORY (view / restore an old revision)
// ======================================================================

/** Every part-level ECN_HISTORY row for one model, in the order they were logged. */
function ecnPartRowsFor_(model) {
  const sh = migratedSheet_(ECN_SHEET, ECN_HDR);
  if (sh.getLastRow() < 2) return [];
  const want = norm_(model);
  return sh.getRange(2, 1, sh.getLastRow() - 1, ECN_HDR.length).getValues()
    .filter(r => norm_(r[2]) === want && String(r[4]).trim()) // same model, Part_No not blank
    .map(r => ({
      when: txt_(r[0]), ecnNo: txt_(r[1]), rev: Number(r[3]) || 0, partNo: txt_(r[4]),
      action: txt_(r[5]), oldQ: r[6], newQ: r[7], reason: txt_(r[8])
    }));
}

/**
 * Every revision checkpoint recorded for a model (one entry per distinct
 * Rev value in ECN_HISTORY), newest first, each showing the ECN(s) and
 * reason(s) that produced it and how many parts it touched. The live
 * current BOM (its rev, from BOM_CONTROL) is flagged separately so the UI
 * can mark it "(current)".
 */
function getBomRevisions(model) {
  const rows = ecnPartRowsFor_(model);
  const byRev = {};
  const order = [];
  rows.forEach(r => {
    if (!byRev[r.rev]) { byRev[r.rev] = { rev: r.rev, when: r.when, ecnNos: [], reasons: [], count: 0 }; order.push(r.rev); }
    const g = byRev[r.rev];
    g.when = r.when; // keep the latest timestamp seen for this rev
    if (g.ecnNos.indexOf(r.ecnNo) < 0) g.ecnNos.push(r.ecnNo);
    if (g.reasons.indexOf(r.reason) < 0) g.reasons.push(r.reason);
    g.count++;
  });
  const curRev = getControl_(model).rev;
  return order.sort((a, b) => b - a).map(rev => {
    const g = byRev[rev];
    return { rev: rev, when: g.when, ecnNo: g.ecnNos.join(', '), reason: g.reasons.join(' | '), partsChanged: g.count, isCurrent: rev === curRev };
  });
}

/* ── BOM revisions kept for old batches ─────────────────────────────
   BOM_REVISIONS holds a frozen copy of every revision once the BOM has moved past it:
   Model | Rev | Line | Part_No | Description | QPS | Frozen_At | Frozen_By | Source.
   A revision is frozen (a) just before an ECN changes a locked BOM, or (b) the first time an
   older revision is opened, rebuilt by undoing the ECN history from today's BOM. A frozen
   revision never changes, so batches built on it can always download their BOM. */
const REV_SHEET = 'BOM_REVISIONS';
const REV_HDR = ['Model', 'Rev', 'Line', 'Part_No', 'Description', 'QPS', 'Frozen_At', 'Frozen_By', 'Source'];
function frozenRev_(model, rev) {
  const sh = dataSS_().getSheetByName(REV_SHEET);
  if (!sh || sh.getLastRow() < 2) return null;
  const want = norm_(model);
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, REV_HDR.length).getValues()
    .filter(r => norm_(r[0]) === want && String(r[1]).trim() !== '' && Number(r[1]) === Number(rev) && String(r[3]).trim());
  if (!rows.length) return null;
  rows.sort((x, y) => Number(x[2]) - Number(y[2]));
  return { at: txt_(rows[0][6]), by: txt_(rows[0][7]), source: txt_(rows[0][8]),
           parts: rows.map(r => ({ partNo: txt_(r[3]).replace(/^'/, ''), desc: txt_(r[4]).replace(/^'/, ''), qps: r[5] })) };
}
function freezeRev_(model, rev, parts, source) {
  if (frozenRev_(model, rev) || !parts.length) return false;
  const sh = sysSheet_(REV_SHEET, REV_HDR);
  appendRows_(sh, parts.map((p, i) => [model, rev, i + 1, "'" + p.partNo, safe_(String(p.desc || ''), 500), p.qps, now_(), user_(), source]));
  return true;
}
/** Called before a BOM tab is changed: a locked revision is kept as it stands. */
function freezeCurrentRev_(model) {
  const c = getControl_(model);
  if (!c.row || c.status !== 'Locked') return;
  try { freezeRev_(model, c.rev, getVerifyBom(model).parts, 'Locked revision, saved before the next change'); }
  catch (e) { console.error('freeze ' + model + ' Rev ' + c.rev + ': ' + e); }
}
/** Undoes the ECN history, newest first, from today's BOM back to the given revision. */
function rebuildRev_(model, target, curParts) {
  const list = curParts.map(p => ({ partNo: p.partNo, qps: p.qps }));
  const find = pn => list.findIndex(x => norm_(x.partNo) === norm_(pn));
  ecnPartRowsFor_(model).filter(r => r.rev > target).reverse().forEach(r => {
    const i = find(r.partNo);
    if (r.action === 'Added') { if (i >= 0) list.splice(i, 1); }
    else if (i >= 0) list[i].qps = r.oldQ;            // Removed or QPS changed: back to the old QPS
    else list.push({ partNo: r.partNo, qps: r.oldQ });
  });
  return list;
}
/**
 * The model's BOM as it stood at a revision: today's BOM for the current revision, the frozen
 * copy when there is one, otherwise rebuilt from the ECN history (and then frozen).
 * Category, image and (when blank) description come from PART_MASTER as it is today.
 */
function getBomAtRevision(model, rev) {
  const target = Number(rev);
  if (String(rev).trim() === '' || !isFinite(target) || target < 0 || Math.floor(target) !== target) throw uerr_('Choose a BOM revision.');
  const c = getControl_(model), cur = getVerifyBom(model);
  if (target > c.rev) throw uerr_(model + ' is at Rev ' + c.rev + '; Rev ' + target + ' does not exist.');
  const ctx = readMaster_();
  const dress = list => list.map(p => {
    const ex = masterExtra_(ctx, ctx.idx[norm_(p.partNo)]);
    return { partNo: p.partNo, desc: p.desc || ex.desc, img: ex.img, cat: ex.cat, sub: ex.sub, qps: p.qps };
  });
  const lastEcn = () => { let e = ''; ecnPartRowsFor_(model).forEach(r => { if (r.rev <= target) e = r.ecnNo; }); return e; };
  if (target === c.rev) return { model: model, rev: target, current: true, status: c.status, source: 'Current BOM', asOfEcn: c.ecn || '', parts: cur.parts };
  const fz = frozenRev_(model, target);
  if (fz) return { model: model, rev: target, current: false, status: 'Superseded', source: 'Frozen ' + fz.at + (fz.source ? ' (' + fz.source + ')' : ''), asOfEcn: lastEcn(), parts: dress(fz.parts) };
  const parts = dress(rebuildRev_(model, target, cur.parts).map(p => ({ partNo: p.partNo, qps: p.qps, desc: '' })));
  try { withLock_(() => freezeRev_(model, target, parts, 'Rebuilt from the ECN history')); } catch (e) { console.error(e); }
  return { model: model, rev: target, current: false, status: 'Superseded', source: 'Rebuilt from the ECN history', asOfEcn: lastEcn(), parts: parts };
}

/** CSV download of a model's BOM as it stood at a given historical revision. */
function getBomRevisionCsv(model, rev) {
  const snap = getBomAtRevision(model, rev);
  const rowsOut = [['Part No', 'Description', 'QPS']];
  snap.parts.forEach(p => rowsOut.push([p.partNo, p.desc, p.qps]));
  const csv = rowsOut.map(r => r.map(csvField_).join(',')).join('\r\n');
  return { csv: csv, filename: model + '_rev' + rev + '_BOM.csv' };
}

/**
 * Restores a model's live BOM to match how it stood at an older revision.
 * This does not rewind BOM_CONTROL's revision number - it computes the
 * difference between the target revision and today's BOM and applies that
 * as a brand-new ECN (so the restore itself is fully audited, same as any
 * other BOM change), which bumps the revision forward by one as usual.
 */
function restoreBomVersion(model, rev, reason) {
  return withLock_(() => {
    const ss = dataSS_();
    const sheet = ss.getSheetByName(model);
    if (!sheet || isSystemSheet_(model)) throw uerr_('Model sheet not found: ' + model);
    const r = String(reason || '').trim() || ('Restored to Rev ' + rev);

    const target = getBomAtRevision(model, rev);
    const current = getVerifyBom(model);
    const targetKeys = {};
    target.parts.forEach(p => { targetKeys[norm_(p.partNo)] = true; });
    const removeList = current.parts
      .filter(p => !targetKeys[norm_(p.partNo)])
      .map(p => p.partNo);

    const ctx = readMaster_();
    const plan = planBom_(sheet, ctx, target.parts, removeList);
    if (plan.missing.length)
      throw uerr_('Revision ' + rev + ' includes part(s) no longer in PART_MASTER: ' + plan.missing.join(', ') +
        '. Add them back to PART_MASTER first, then restore again.');
    if (!plan.changes.length)
      return { ok: true, ecnNo: '', model: model, rev: current.rev, changes: 0, note: 'Already matches revision ' + rev + ' - nothing to restore.' };

    applyBom_(sheet, plan);

    const ecnNo = nextEcnNo_();
    const c = getControl_(model);
    const newRev = (c.row ? c.rev : -1) + 1;
    setControl_(model, { status: c.status || 'Unlocked', rev: newRev, by: c.by, on: c.on, ecn: ecnNo });

    const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
    const rows = plan.changes.map(ch =>
      [now_(), ecnNo, model, newRev, ch.partNo, ch.action, ch.oldQ, ch.newQ, r, today, '', user_()]);
    appendRows_(migratedSheet_(ECN_SHEET, ECN_HDR), rows);

    return { ok: true, ecnNo: ecnNo, model: model, rev: newRev, restoredToRev: rev, changes: plan.changes.length };
  });
}

/**
 * Merges two or more ADJACENT (consecutive) revisions of a model's BOM
 * history into one: the same single revision number, AND the same single
 * ECN number, so "BOM version history" shows one combined entry and the
 * "ECN history / edit" tab in Generate ECN shows one combined ECN row
 * (with every part change that happened across the merged revisions listed
 * under it) instead of several. The individual part-level change rows
 * themselves are kept exactly as they happened - only the Rev and ECN_No
 * they're filed under change. The lowest-numbered of the ECNs being merged
 * is kept as the surviving ECN number (its reason/date/document become the
 * combined ECN's); every later revision number shifts down to stay
 * contiguous. The live BOM itself is never touched, because the final part
 * list only depends on the order the changes happened in, not how they
 * happen to be numbered or filed. This cannot be undone.
 */
function mergeBomRevisions(model, revs) {
  return withLock_(() => {
    model = String(model || '').trim();
    if (!model) throw uerr_('Missing model.');
    let list = (revs || []).map(Number).filter(n => !isNaN(n));
    list = Array.from(new Set(list)).sort((a, b) => a - b);
    if (list.length < 2) throw uerr_('Pick at least two revisions to merge.');
    for (let i = 1; i < list.length; i++) {
      if (list[i] !== list[i - 1] + 1)
        throw uerr_('Only adjacent revisions can be merged together (e.g. Rev 2 and Rev 3) - not revisions with a gap between them.');
    }
    const minMerged = list[0];
    const maxMerged = list[list.length - 1];

    const sh = migratedSheet_(ECN_SHEET, ECN_HDR);
    const last = sh.getLastRow();
    if (last < 2) throw uerr_('No ECN history found for ' + model + '.');
    const rng = sh.getRange(2, 1, last - 1, ECN_HDR.length);
    const vals = rng.getValues();
    const modelWant = norm_(model);

    const foundRevs = {};
    vals.forEach(r => { if (norm_(r[2]) === modelWant) foundRevs[Number(r[3])] = true; });
    const missing = list.filter(rv => !foundRevs[rv]);
    if (missing.length) throw uerr_('Revision(s) not found for ' + model + ': ' + missing.join(', '));

    // The surviving ECN number: the lowest-numbered ECN among the merged revisions.
    const ecnNum_ = no => { const m = /(\d+)\s*$/.exec(String(no || '')); return m ? Number(m[1]) : Infinity; };
    let targetEcnNo = '';
    vals.forEach(r => {
      if (norm_(r[2]) !== modelWant) return;
      const rv = Number(r[3]);
      if (rv < minMerged || rv > maxMerged) return;
      const no = txt_(r[1]);
      if (!targetEcnNo || ecnNum_(no) < ecnNum_(targetEcnNo)) targetEcnNo = no;
    });

    const mergedEcnNos = new Set();
    const shift = rv => {
      if (rv < minMerged) return rv;
      if (rv <= maxMerged) return minMerged;
      return rv - (list.length - 1);
    };
    vals.forEach(r => {
      if (norm_(r[2]) !== modelWant) return;
      const origRev = Number(r[3]);
      if (origRev >= minMerged && origRev <= maxMerged) {
        mergedEcnNos.add(txt_(r[1]));
        r[1] = targetEcnNo; // consolidate every row in range under the one surviving ECN number
      }
      r[3] = shift(origRev);
    });
    rng.setValues(vals);

    const c = getControl_(model);
    const newCurRev = shift(c.rev);
    const newLastEcn = (c.rev >= minMerged && c.rev <= maxMerged) ? targetEcnNo : c.ecn;
    if (newCurRev !== c.rev || newLastEcn !== c.ecn)
      setControl_(model, { status: c.status || 'Unlocked', rev: newCurRev, by: c.by, on: c.on, ecn: newLastEcn });

    return {
      ok: true, model: model, mergedInto: minMerged,
      targetEcnNo: targetEcnNo, revisionsMerged: list.length, ecnsMerged: mergedEcnNos.size, newCurrentRev: newCurRev
    };
  });
}

function assignPart(payload) {
  return withLock_(() => {
    const ss  = dataSS_();
    const ctx = readMaster_();
    if (!(norm_(payload.partNo) in ctx.idx))
      throw uerr_('Part ' + payload.partNo + ' not found in ' + SHEET_NAME);

    const per = {};   // model -> { items, remove }
    (payload.add || []).forEach(a => {
      (per[a.model] = per[a.model] || { items: [], remove: [] }).items.push({ partNo: payload.partNo, qps: a.qps });
    });
    (payload.remove || []).forEach(m => {
      (per[m] = per[m] || { items: [], remove: [] }).remove.push(payload.partNo);
    });

    const list = Object.keys(per).map(name => {
      const sheet = ss.getSheetByName(name);
      if (!sheet || isSystemSheet_(name)) throw uerr_('Sheet not found: ' + name);
      return { sheet: sheet, plan: planBom_(sheet, ctx, per[name].items, per[name].remove) };
    });

    commitPlans_(list, payload.ecn);

    const done = [];
    list.forEach(x => {
      const name = x.sheet.getName();
      if (!x.plan.changes.length) { done.push(name + ': no change'); return; }
      x.plan.changes.forEach(c => {
        if (c.action === 'Added') done.push(name + ': added with QPS ' + c.newQ);
        else if (c.action === 'Removed') done.push(name + ': removed');
        else done.push(name + ': QPS ' + c.oldQ + ' -> ' + c.newQ);
      });
    });
    return { ok: true, done: done };
  });
}

/** All model sheet names + every part in PART_MASTER (with description + image). */
function getBomData() {
  const ctx = readMaster_();
  const parts = [], seen = {};
  ctx.mVals.forEach((r, i) => {
    const p = String(r[COL_PART_NO - 1]).trim();
    if (!p || seen[norm_(p)]) return;
    seen[norm_(p)] = true;
    const ex = masterExtra_(ctx, i);
    parts.push({ partNo: p, desc: ex.desc, img: ex.img });
  });
  return { models: getModelSheets_().map(s => s.getName()), parts: parts };
}

/** { parts:{ PART_UPPER: qps }, locked, rev } for one model sheet. */
function getModelParts(name) {
  const ss    = dataSS_();
  const sheet = ss.getSheetByName(name);
  const out   = {};
  const c     = getControl_(name);
  if (!sheet || sheet.getLastRow() <= HEADER_ROW)
    return { parts: out, locked: c.status === 'Locked', rev: c.rev };

  const mh = headersOf_(ss.getSheetByName(SHEET_NAME));
  const pc = partColIn_(sheet, mh);
  const qc = headersOf_(sheet).findIndex(h => norm_(h) === QPS_HEADER) + 1;
  const n  = sheet.getLastRow() - HEADER_ROW;
  const pv = sheet.getRange(HEADER_ROW + 1, pc, n, 1).getValues();
  const qv = qc ? sheet.getRange(HEADER_ROW + 1, qc, n, 1).getValues() : null;
  pv.forEach((r, i) => {
    const k = norm_(r[0]);
    if (k) out[k] = qv ? qv[i][0] : '';
  });
  return { parts: out, locked: c.status === 'Locked', rev: c.rev };
}

/** payload = { model, newModel, items:[{partNo,qps}], remove:[partNo], ecn:{no,desc} } */
function saveBom(payload) {
  return withLock_(() => {
    const ss  = dataSS_();
    const ctx = readMaster_();

    let sheet, created = false;
    const nm = String(payload.newModel || '').trim();
    if (nm) {
      if (isSystemSheet_(nm)) throw uerr_('"' + nm + '" is a reserved sheet name.');
      if (ss.getSheetByName(nm)) throw uerr_('A sheet named "' + nm + '" already exists.');
      sheet = ss.insertSheet(nm);
      created = true;
    } else {
      sheet = ss.getSheetByName(payload.model);
      if (!sheet || isSystemSheet_(payload.model)) throw uerr_('Model sheet not found: ' + payload.model);
    }

    try {
      const plan = planBom_(sheet, ctx, payload.items || [], payload.remove || []);
      commitPlans_([{ sheet: sheet, plan: plan }], payload.ecn);
      const cnt = a => plan.changes.filter(c => c.action === a).length;
      return {
        ok: true, model: sheet.getName(),
        models: getModelSheets_().map(s => s.getName()),
        added: cnt('Added'), updated: cnt('QPS changed'), removed: cnt('Removed'),
        missing: plan.missing
      };
    } catch (err) {
      if (created) ss.deleteSheet(sheet);
      throw err;
    }
  });
}

/** Model list for the dialog, with lock state. */
function getVerifyModels() {
  const ctrl = controlMap_();
  return getModelSheets_().map(s => {
    const c = ctrl[norm_(s.getName())];
    return { name: s.getName(), locked: !!(c && c.status === 'Locked'), rev: c ? c.rev : 0 };
  });
}

/** Current BOM of a model: [{partNo, desc, img, qps}] + lock info. */
function getVerifyBom(model) {
  const ss    = dataSS_();
  const sheet = ss.getSheetByName(model);
  if (!sheet || isSystemSheet_(model)) throw uerr_('Model sheet not found: ' + model);
  const ctx = readMaster_();
  const c   = getControl_(model);
  const parts = [];
  const n = sheet.getLastRow() - HEADER_ROW;
  if (n > 0) {
    const pc = partColIn_(sheet, ctx.mh);
    const qc = headersOf_(sheet).findIndex(h => norm_(h) === QPS_HEADER) + 1;
    const pv = sheet.getRange(HEADER_ROW + 1, pc, n, 1).getValues();
    const qv = qc ? sheet.getRange(HEADER_ROW + 1, qc, n, 1).getValues() : null;
    pv.forEach((r, i) => {
      const p = String(r[0]).trim();
      if (!p) return;
      const ex = masterExtra_(ctx, ctx.idx[norm_(p)]);
      parts.push({ partNo: p, desc: ex.desc, img: ex.img, cat: ex.cat, sub: ex.sub, qps: qv ? qv[i][0] : '' });
    });
  }
  return { locked: c.status === 'Locked', rev: c.rev, parts: parts };
}

// BOM-interface style column order for the lot detail log: identifying
// columns first, then the same fields the BOM builder shows (Part No,
// Description, Image, QPS), then what the lot actually used, with Result last.
const LOT_HDR = ['Ver_ID', 'Model', 'Lot_No', 'BOM_Rev', 'Part_No', 'Description', 'Image_URL',
                 'BOM_QPS', 'Lot_Part_No', 'Lot_QPS', 'Remark', 'Result'];

/**
 * p = { model, lot, by, remarks, rows:[{partNo, desc, qps, ok, actualPart, actualQps, remark, extra}] }
 * Appends one line to BOM_VERIFY_LOG and one line per part to LOT_BOM_DETAIL.
 */
function saveVerification(p) {
  return withLock_(() => {
    const ss    = dataSS_();
    const model = String(p.model || '').trim();
    const lot   = String(p.lot || '').trim();
    if (!model || !ss.getSheetByName(model)) throw uerr_('Choose a model.');
    if (!lot) throw uerr_('Enter the Lot No.');

    const c    = getControl_(model);
    const vlog = sysSheet_(VERIFY_SHEET, VERIFY_HDR);
    const dsh  = migratedSheet_(LOT_SHEET, LOT_HDR);
    const verId = 'VER-' + ('0000' + vlog.getLastRow()).slice(-4);

    const detail = [];
    let deviations = 0, checked = 0;

    (p.rows || []).forEach(r => {
      const remark = String(r.remark || '').trim();
      let lotPart, lotQps, result, bomPart = String(r.partNo || '').trim(), bomQps = r.qps,
          desc = String(r.desc || '').trim(), img = String(r.img || '').trim();

      if (r.extra) {
        lotPart = String(r.actualPart || '').trim();
        if (!lotPart) return;               // empty extra row - ignore
        lotQps = r.actualQps === '' || r.actualQps === null ? '' : Number(r.actualQps);
        result = 'Extra part';
        bomPart = ''; bomQps = ''; desc = ''; img = '';
      } else {
        checked++;
        if (r.ok) {
          lotPart = bomPart; lotQps = bomQps; result = 'Matched';
        } else {
          lotPart = String(r.actualPart || '').trim();
          const aq = String(r.actualQps === null || r.actualQps === undefined ? '' : r.actualQps).trim();
          lotQps = aq === '' ? bomQps : Number(aq);
          if (!lotPart)                              { result = 'Not used in lot'; lotQps = ''; }
          else if (norm_(lotPart) !== norm_(bomPart)) result = 'Part changed';
          else if (Number(lotQps) !== Number(bomQps)) result = 'QPS changed';
          else                                        result = 'Matched';
        }
      }
      if (result !== 'Matched') deviations++;
      detail.push([verId, model, lot, c.rev, bomPart, desc, img, bomQps, lotPart, lotQps, remark, result]);
    });

    if (!detail.length) throw uerr_('This model has no BOM parts to verify.');
    const overall = deviations === 0 ? 'All matched' : 'Deviation';

    appendRows_(dsh, detail);
    appendRows_(vlog, [[verId, now_(), model, lot, c.rev, c.status === 'Locked' ? 'Locked' : 'Not locked',
      checked, deviations, overall, String(p.by || '').trim() || user_(), String(p.remarks || '').trim()]]);
    return { ok: true, verId: verId, result: overall, deviations: deviations, checked: checked };
  });
}

function verifyRowToObj_(r) {
  return {
    verId: txt_(r[0]), when: txt_(r[1]), model: txt_(r[2]), lot: txt_(r[3]), rev: txt_(r[4]),
    bomStatus: txt_(r[5]), checked: txt_(r[6]), dev: txt_(r[7]), result: txt_(r[8]),
    by: txt_(r[9]), remarks: txt_(r[10])
  };
}

/** All verifications of a model, newest first. */
function getLotList(model) {
  const sh = sysSheet_(VERIFY_SHEET, VERIFY_HDR);
  if (sh.getLastRow() < 2) return [];
  const out = [];
  sh.getRange(2, 1, sh.getLastRow() - 1, VERIFY_HDR.length).getValues().forEach(r => {
    if (norm_(r[2]) === norm_(model)) out.push(verifyRowToObj_(r));
  });
  return out.reverse();
}

function findVerification_(verId) {
  const sh = sysSheet_(VERIFY_SHEET, VERIFY_HDR);
  if (sh.getLastRow() < 2) return null;
  const v = sh.getRange(2, 1, sh.getLastRow() - 1, VERIFY_HDR.length).getValues();
  for (let i = 0; i < v.length; i++) if (txt_(v[i][0]) === verId) return verifyRowToObj_(v[i]);
  return null;
}

/** Detail rows in BOM-interface order: Part_No, Description, Image, BOM_QPS, Lot_Part_No, Lot_QPS, Remark, Result. */
function getLotDetailRows_(verId) {
  const sh = migratedSheet_(LOT_SHEET, LOT_HDR);
  if (sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, LOT_HDR.length).getValues()
    .filter(r => txt_(r[0]) === verId)
    .map(r => ({ part: txt_(r[4]), desc: txt_(r[5]), img: txt_(r[6]), bomQps: txt_(r[7]),
                 lotPart: txt_(r[8]), lotQps: txt_(r[9]), remark: txt_(r[10]), result: txt_(r[11]) }));
}

/** The BOM as verified for one lot (BOM + what was actually used). */
function getLotBom(verId) {
  return { info: findVerification_(verId), rows: getLotDetailRows_(verId) };
}


/** One CSV field, quoted if it needs it. */
function csvField_(v) {
  const s = txt_(v);
  return /[",\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s;
}

/** CSV text of one lot's verification, same columns as exportLotBom, Result last. Client triggers the download. */
function getLotCsv(verId) {
  const info = findVerification_(verId);
  if (!info) throw uerr_('Verification not found: ' + verId);
  const rows = getLotDetailRows_(verId);
  const hdr = ['Part_No', 'Description', 'Image_URL', 'BOM_QPS', 'Lot_Part_No', 'Lot_QPS', 'Remark', 'Result'];
  const lines = [
    ['Model', info.model].map(csvField_).join(','),
    ['Lot_No', info.lot].map(csvField_).join(','),
    ['BOM_Rev', info.rev, info.bomStatus].map(csvField_).join(','),
    ['Result', info.result, info.dev + ' deviation(s)'].map(csvField_).join(','),
    ['Verified', info.when, info.by].map(csvField_).join(','),
    '',
    hdr.map(csvField_).join(',')
  ];
  if (!rows.length) {
    lines.push(csvField_('No part rows were recorded for this verification ' +
      '(its BOM had 0 parts at the time, or it predates part-level logging). Re-verify this lot for a full record.'));
  }
  rows.forEach(r => lines.push([r.part, r.desc, r.img, r.bomQps, r.lotPart, r.lotQps, r.remark, r.result].map(csvField_).join(',')));
  return {
    filename: 'BOM_Verification_' + info.model + '_' + info.lot + '_' + info.verId + '.csv',
    csv: lines.join('\r\n')
  };
}

/** CSV text of a model's current BOM (Part_No, Description, Image_URL, QPS). Client triggers the download. */
function getModelBomCsv(model) {
  const b = getVerifyBom(model);
  const hdr = ['Part_No', 'Description', 'Image_URL', 'QPS'];
  const lines = [
    ['Model', model].map(csvField_).join(','),
    ['BOM_Rev', b.rev, b.locked ? 'Locked' : 'Not locked'].map(csvField_).join(','),
    ['Parts', b.parts.length].map(csvField_).join(','),
    '',
    hdr.map(csvField_).join(',')
  ];
  if (!b.parts.length) lines.push(csvField_('This model has no parts in its BOM yet.'));
  b.parts.forEach(p => lines.push([p.partNo, p.desc, p.img, p.qps].map(csvField_).join(',')));
  return { filename: 'BOM_' + model + '.csv', csv: lines.join('\r\n') };
}

const COMPARE_SHEET      = 'BOM_COMPARE';
const COMPARE_SHOW_IMAGE = true;   // true = add part thumbnail column (makes rows tall)


const TWO_SHEET = 'MODEL_COMPARE';

/** Common / only-in-A / only-in-B parts of two model sheets. */
function compareTwoModels(a, b) {
  if (!a || !b) throw uerr_('Choose both models.');
  if (norm_(a) === norm_(b)) throw uerr_('Choose two different models.');
  const A = getVerifyBom(a), B = getVerifyBom(b);

  const mapB = {};
  B.parts.forEach(p => { mapB[norm_(p.partNo)] = p; });
  const seenA = {};
  const common = [], onlyA = [], onlyB = [];

  A.parts.forEach(p => {
    const k = norm_(p.partNo);
    seenA[k] = true;
    const o = mapB[k];
    if (o) common.push({ part: p.partNo, desc: p.desc, img: p.img, cat: p.cat, sub: p.sub, qa: p.qps, qb: o.qps,
                         same: Number(p.qps) === Number(o.qps) });
    else   onlyA.push({ part: p.partNo, desc: p.desc, img: p.img, cat: p.cat, sub: p.sub, q: p.qps });
  });
  B.parts.forEach(p => {
    if (!seenA[norm_(p.partNo)]) onlyB.push({ part: p.partNo, desc: p.desc, img: p.img, cat: p.cat, sub: p.sub, q: p.qps });
  });

  return {
    a: { name: a, locked: A.locked, rev: A.rev, count: A.parts.length },
    b: { name: b, locked: B.locked, rev: B.rev, count: B.parts.length },
    common: common, onlyA: onlyA, onlyB: onlyB
  };
}

/** Where is one part used? Same shape as getSelectedPart(), but by part number (web version of the sidebar). */
function getPartUsage(partNo) {
  partNo = String(partNo || '').trim();
  if (!partNo) return { ok: false, msg: 'Enter a part number.' };
  const ctx = readMaster_();
  const i = ctx.idx[norm_(partNo)];
  if (i === undefined) return { ok: false, msg: partNo + ' is not in ' + SHEET_NAME + '.' };
  const real = String(ctx.mVals[i][COL_PART_NO - 1]).trim();
  const ex = masterExtra_(ctx, i);
  const ctrl = controlMap_();
  const models = getModelSheets_().map(s => {
    const f = findInModel_(s, real, ctx.mh);
    const c = ctrl[norm_(s.getName())];
    return { name: s.getName(), listed: !!f, qps: f ? f.qps : '', locked: !!(c && c.status === 'Locked') };
  });
  return { ok: true, partNo: real, desc: ex.desc, img: ex.img, models: models };
}

// ---------------- portal overrides ----------------
let CUR_USER_ = '';
function uerr_(m) { const e = new Error(m); e.userMsg = true; return e; }
function dataSS_() { return getSpreadsheet(); }
function user_() { return CUR_USER_ || 'unknown'; }
function withLock_(fn) {
  const l = LockService.getScriptLock();
  l.waitLock(30000);
  try { return fn(); } finally { l.releaseLock(); }
}
function docLink_(u) {
  u = String(u || '').replace(/^'/, '').trim();
  return /^https:\/\/[A-Za-z0-9.-]+\.[A-Za-z]{2,}(\/[^\s"<>]*)?$/.test(u) && u.length < 600 ? u : '';
}
// The portal's own tabs are never model BOMs, whatever they hold.
const PORTAL_TABS_ = ['batches','master','users','sessions','models','rework','lothistory','fai','fai_detail','faispec',
                      'duplicates','serialexceptions'];
function hasPartNo_(s) {
  if (s.getLastColumn() < 1) return false;
  const h = s.getRange(HEADER_ROW, 1, 1, Math.min(s.getLastColumn(), 40)).getValues()[0];
  return h.some(x => String(x).toLowerCase().replace(/[^a-z0-9]/g, '') === 'partno');
}
function reservedName_(name) {
  name = String(name || '');
  return [SHEET_NAME, COMPARE_SHEET, CONTROL_SHEET, ECN_SHEET, VERIFY_SHEET, LOT_SHEET, LOTVIEW_SHEET, TWO_SHEET, 'PART_LOG', REV_SHEET].indexOf(name) >= 0 ||
         PORTAL_TABS_.indexOf(name.toLowerCase()) >= 0;
}
function isSystemSheet_(name) {
  if (reservedName_(name)) return true;
  const s = dataSS_().getSheetByName(name);
  return !!s && s.getLastRow() > 0 && !hasPartNo_(s);   // an existing tab that is not a BOM
}
function getModelSheets_() {
  return dataSS_().getSheets().filter(s => !reservedName_(s.getName()) && hasPartNo_(s));
}
function sysSheet_(name, headers) {
  const ss = dataSS_();
  let sh = ss.getSheetByName(name);
  if (sh) return sh;
  sh = ss.insertSheet(name);
  sh.getRange(1, 1, sh.getMaxRows(), headers.length).setNumberFormat('@');
  sh.getRange(1, 1, 1, headers.length).setValues([headers])
    .setFontWeight('bold').setBackground('#1a73e8').setFontColor('#ffffff');
  sh.setFrozenRows(1);
  return sh;
}
function modelOk_(model) {
  const sh = dataSS_().getSheetByName(String(model || ''));
  if (!sh || isSystemSheet_(model) || !hasPartNo_(sh)) throw uerr_('Model BOM not found: ' + model);
  return sh;
}

/** Every model side by side (read only; nothing is written to a sheet). */
function compareAll() {
  const ctx = readMaster_();
  const names = [], parts = {};
  getModelSheets_().forEach(s => {
    const name = s.getName();
    names.push(name);
    const n = s.getLastRow() - HEADER_ROW;
    if (n <= 0) return;
    const pc = partColIn_(s, ctx.mh);
    const qc = headersOf_(s).findIndex(h => norm_(h) === QPS_HEADER) + 1;
    const pv = s.getRange(HEADER_ROW + 1, pc, n, 1).getValues();
    const qv = qc ? s.getRange(HEADER_ROW + 1, qc, n, 1).getValues() : null;
    pv.forEach((r, i) => {
      const raw = String(r[0]).trim(), k = norm_(raw);
      if (!k) return;
      if (!parts[k]) parts[k] = { partNo: raw, q: {} };
      parts[k].q[name] = qv ? qv[i][0] : '';
    });
  });
  const total = names.length;
  const rows = Object.keys(parts).map(k => {
    const p = parts[k];
    const used = names.filter(n => n in p.q);
    const qs = used.map(n => String(p.q[n]));
    const ex = masterExtra_(ctx, ctx.idx[k]);
    return { partNo: p.partNo, desc: ex.desc, img: ex.img, cat: ex.cat, sub: ex.sub, qps: names.map(n => n in p.q ? p.q[n] : null),
             used: used.length,
             status: used.length === total ? 'Common' : used.length === 1 ? 'Only in ' + used[0] : 'Shared',
             check: used.length < 2 ? '' : (qs.filter((x, i) => qs.indexOf(x) === i).length === 1 ? 'Same' : 'Different') };
  }).sort((a, b) => b.used - a.used || a.partNo.localeCompare(b.partNo));
  return { models: names, rows: rows };
}

// ---------------- parts (PART_MASTER) ----------------
const PART_RE_ = /^[A-Za-z0-9][A-Za-z0-9._\-\/ ]{0,59}$/;
const PART_LOG_HDR = ['Date_Time', 'Part_No', 'Field', 'Old_Value', 'New_Value', 'Changed_By'];
function partFields_(ctx) {
  return ctx.mh.map((h, i) => ({ h: h, i: i }))
    .filter(x => x.h && x.i !== COL_PART_NO - 1 && ['IMAGE', 'BLANK'].indexOf(norm_(x.h)) < 0);
}
function imgFormula_(u) { u = docLink_(u); return u ? '=IMAGE("' + u.replace(/"/g, '%22') + '",1)' : ''; }
function usageMap_(mh) {
  const m = {};
  getModelSheets_().forEach(s => {
    const n = s.getLastRow() - HEADER_ROW;
    if (n <= 0) return;
    s.getRange(HEADER_ROW + 1, partColIn_(s, mh), n, 1).getValues().forEach(r => {
      const k = norm_(r[0]);
      if (k) (m[k] = m[k] || []).indexOf(s.getName()) < 0 && m[k].push(s.getName());
    });
  });
  return m;
}
/* ── part classification: Category and Sub Category ──
   The list lives in the PART_CATEGORIES tab: Category | Sub_Category | Codes | Keywords.
   Codes are part-number group codes (the digits after the prefix, e.g. 41 in D018.410190202) used to suggest the category;
   Keywords are words in a part description used to suggest the sub category. */
const CAT_HDR = ['Category', 'Sub_Category', 'Codes', 'Keywords'];
function readPartCategories_() {
  const sh = dataSS_().getSheetByName('PART_CATEGORIES');
  const cats = [];
  if (!sh || sh.getLastRow() < 2) return { cats: cats };
  sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues().forEach(r => {
    const cn = String(r[0] || '').trim(), sn = String(r[1] || '').trim();
    if (!cn) return;
    let c = cats.filter(x => x.name === cn)[0];
    if (!c) { c = { name: cn, subs: [], codes: [] }; cats.push(c); }
    String(r[2] || '').replace(/^'/, '').split(/[\s,;]+/).map(x => x.trim().replace(/^'/, '')).filter(String).forEach(x => { if (c.codes.indexOf(x) < 0) c.codes.push(x); });
    if (sn && !c.subs.some(x => x.name === sn)) c.subs.push({ name: sn, keywords: String(r[3] || '').split(/\s*,\s*/).map(x => x.trim().toLowerCase()).filter(String) });
  });
  return { cats: cats };
}
function getPartCategories() {
  const t = readPartCategories_(), ctx = readMaster_();
  const used = {};
  if (ctx.catCol && ctx.subCol) ctx.mVals.forEach(r => { const k = String(r[ctx.catCol - 1] || '').trim() + '\u0001' + String(r[ctx.subCol - 1] || '').trim(); used[k] = (used[k] || 0) + 1; });
  t.cats.forEach(c => c.subs.forEach(s => { s.parts = used[c.name + '\u0001' + s.name] || 0; }));
  t.unclassified = ctx.catCol ? ctx.mVals.filter(r => String(r[COL_PART_NO - 1]).trim() && !String(r[ctx.catCol - 1] || '').trim()).length : 0;
  t.ready = !!(ctx.catCol && ctx.subCol);
  return t;
}
/** payload = { rows:[{cat, sub, codes, keywords}] }. A category / sub category that parts still use cannot be removed. */
function savePartCategories(p) {
  return withLock_(() => {
    const rows = (Array.isArray(p.rows) ? p.rows : []).slice(0, 400).map(r => ({
      cat: String(r.cat || '').trim().substring(0, 60), sub: String(r.sub || '').trim().substring(0, 60),
      codes: String(r.codes || '').trim().substring(0, 120), keywords: String(r.keywords || '').trim().substring(0, 400) }));
    if (rows.some(r => !r.cat || !r.sub)) throw uerr_('Every row needs a category and a sub category.');
    const seen = {};
    rows.forEach(r => { const k = (r.cat + '|' + r.sub).toLowerCase(); if (seen[k]) throw uerr_(r.cat + ' / ' + r.sub + ' is listed twice.'); seen[k] = 1; });
    const now = getPartCategories(), gone = [];
    now.cats.forEach(c => c.subs.forEach(s => { if (s.parts && !rows.some(r => r.cat === c.name && r.sub === s.name)) gone.push(c.name + ' / ' + s.name + ' (' + s.parts + ' parts)'); }));
    if (gone.length) throw uerr_('These are still used by parts; move the parts first: ' + gone.join(', '));
    const sh = migratedSheet_('PART_CATEGORIES', CAT_HDR);
    if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 4).clearContent();
    if (rows.length) sh.getRange(2, 1, rows.length, 4).setValues(rows.map(r => [r.cat, r.sub, "'" + r.codes, r.keywords].map(x => typeof x === 'string' ? safe_(x, 400) : x)));
    appendRows_(migratedSheet_('PART_LOG', PART_LOG_HDR), [[now_(), '(category list)', 'Categories', now.cats.length + ' categories', rows.length + ' rows', user_()]]);
    return { rows: rows.length };
  });
}
/** Every part with its editable fields and the model BOMs that use it. */
function listParts() {
  let ctx = readMaster_();
  // the Image column broke (#REF!) when the tabs moved into this spreadsheet: rewrite it once
  const ic = ctx.mh.findIndex(h => norm_(h) === 'IMAGE');
  if (ic >= 0 && ctx.mVals.some(r => String(r[ic]).indexOf('#REF') === 0)) { repairImages(); ctx = readMaster_(); }
  const f = partFields_(ctx), use = usageMap_(ctx.mh), rows = [];
  ctx.mVals.forEach(r => {
    const p = String(r[COL_PART_NO - 1]).trim();
    if (p) rows.push({ partNo: p, v: f.map(x => txt_(r[x.i])), used: use[norm_(p)] || [] });
  });
  return { fields: f.map(x => x.h), catField: ctx.catCol ? ctx.mh[ctx.catCol - 1] : '', subField: ctx.subCol ? ctx.mh[ctx.subCol - 1] : '', descField: ctx.descCol ? ctx.mh[ctx.descCol - 1] : '',
           urlField: ctx.urlCol ? ctx.mh[ctx.urlCol - 1] : '', rows: rows };
}
/** payload = { partNo, isNew, values:{ header: value } }. Edits are copied to every model BOM that lists the part. */
function savePart(p) {
  return withLock_(() => {
    const sh = dataSS_().getSheetByName(SHEET_NAME);
    const ctx = readMaster_(), fields = partFields_(ctx);
    const partNo = String(p.partNo || '').replace(/^'/, '').trim();
    if (!PART_RE_.test(partNo)) throw uerr_('Part numbers may use letters, numbers, . _ - / and spaces (up to 60 characters).');
    const k = norm_(partNo), exists = k in ctx.idx;
    if (p.isNew && exists) throw uerr_(partNo + ' is already in PART_MASTER.');
    if (!p.isNew && !exists) throw uerr_(partNo + ' was not found in PART_MASTER.');
    const vals = (p.values && typeof p.values === 'object') ? p.values : {};
    const descH = ctx.descCol ? ctx.mh[ctx.descCol - 1] : '', urlH = ctx.urlCol ? ctx.mh[ctx.urlCol - 1] : '';
    if (descH && descH in vals && !String(vals[descH]).trim()) throw uerr_('Enter the part description.');
    if (p.isNew && descH && !String(vals[descH] || '').trim()) throw uerr_('Enter the part description.');
    if (urlH && String(vals[urlH] || '').trim() && !docLink_(vals[urlH])) throw uerr_('The image link must be an https link.');
    // Category and sub category come from the PART_CATEGORIES list; the sub category must belong to the category
    const catH = ctx.catCol ? ctx.mh[ctx.catCol - 1] : '', subH = ctx.subCol ? ctx.mh[ctx.subCol - 1] : '';
    const tax = readPartCategories_();
    if (catH && subH && tax.cats.length) {
      const curRow = exists ? ctx.mVals[ctx.idx[k]] : null;
      const cat = String(catH in vals ? vals[catH] : (curRow ? curRow[ctx.catCol - 1] : '') || '').trim();
      const sub = String(subH in vals ? vals[subH] : (curRow ? curRow[ctx.subCol - 1] : '') || '').trim();
      if (p.isNew || catH in vals || subH in vals) {
        if (!cat) throw uerr_('Choose the part category.');
        const c = tax.cats.filter(x => x.name === cat)[0];
        if (!c) throw uerr_('Category "' + cat + '" is not in the category list.');
        if (!sub) throw uerr_('Choose the sub category.');
        if (c.subs.map(x => x.name).indexOf(sub) < 0) throw uerr_('Sub category "' + sub + '" does not belong to ' + cat + '.');
        vals[catH] = cat; vals[subH] = sub;
      }
    }
    if (urlH && urlH in vals) vals[urlH] = docLink_(vals[urlH]);
    const imgCol = ctx.mh.findIndex(h => norm_(h) === 'IMAGE') + 1;
    const log = migratedSheet_('PART_LOG', PART_LOG_HDR), when = now_(), by = user_();
    if (p.isNew) {
      const row = ctx.mh.map((h, i) => i === COL_PART_NO - 1 ? partNo : (fields.some(x => x.i === i) && vals[h] != null ? vals[h] : ''));
      const r = Math.max(sh.getLastRow(), HEADER_ROW) + 1;
      sh.getRange(r, COL_PART_NO).setNumberFormat('@');
      sh.getRange(r, 1, 1, row.length).setValues([row]);
      if (imgCol && urlH && vals[urlH]) sh.getRange(r, imgCol).setFormula(imgFormula_(vals[urlH]));
      appendRows_(log, [[when, partNo, 'Created', '', String(vals[descH] || ''), by]]);
      return { partNo: partNo, created: true, changed: 0, models: 0 };
    }
    const i = ctx.idx[k], r = HEADER_ROW + 1 + i, changed = [];
    fields.forEach(x => {
      if (!(x.h in vals)) return;
      const nv = vals[x.h] == null ? '' : vals[x.h];
      if (txt_(ctx.mVals[i][x.i]) === String(nv).replace(/^'/, '')) return;
      changed.push({ h: x.h, i: x.i, old: txt_(ctx.mVals[i][x.i]), nv: nv });
    });
    if (!changed.length) return { partNo: partNo, created: false, changed: 0, models: 0 };
    changed.forEach(c => sh.getRange(r, c.i + 1).setValue(c.nv));
    const urlChanged = changed.some(c => c.h === urlH);
    if (urlChanged && imgCol) sh.getRange(r, imgCol).setFormula(imgFormula_(vals[urlH]));
    let models = 0;
    getModelSheets_().forEach(s => {
      const f = findInModel_(s, partNo, ctx.mh);
      if (!f) return;
      models++;
      const hs = headersOf_(s);
      changed.forEach(c => { const j = hs.findIndex(h => norm_(h) === norm_(c.h)); if (j >= 0) s.getRange(f.row, j + 1).setValue(c.nv); });
      if (urlChanged) { const j = hs.findIndex(h => norm_(h) === 'IMAGE'); if (j >= 0) s.getRange(f.row, j + 1).setFormula(imgFormula_(vals[urlH])); }
    });
    appendRows_(log, changed.map(c => [when, partNo, c.h, c.old, String(c.nv).replace(/^'/, ''), by]));
    return { partNo: partNo, created: false, changed: changed.length, models: models };
  });
}
/** Rewrites the Image column (=IMAGE of Image_URL) in PART_MASTER and every model BOM. */
function repairImages() {
  return withLock_(() => {
    const mh = headersOf_(dataSS_().getSheetByName(SHEET_NAME));
    let fixed = 0;
    [dataSS_().getSheetByName(SHEET_NAME)].concat(getModelSheets_()).forEach(s => {
      const hs = headersOf_(s), n = s.getLastRow() - HEADER_ROW;
      const ic = hs.findIndex(h => norm_(h) === 'IMAGE') + 1, uc = findCol_(hs, /image.*url|url.*image/i);
      if (n <= 0 || !ic || !uc) return;
      const urls = s.getRange(HEADER_ROW + 1, uc, n, 1).getValues();
      s.getRange(HEADER_ROW + 1, ic, n, 1).setFormulas(urls.map(u => [imgFormula_(u[0])]));
      fixed += urls.filter(u => docLink_(u[0])).length;
    });
    return { fixed: fixed };
  });
}
/** New model BOM from a part list; it is locked straight away as Rev 0 so BOM verification can use it. */
function createModel(p) {
  const name = String(p.newModel || '').trim();
  if (!(p.items || []).length) throw uerr_('Add at least one part with its QPS.');
  const r = saveBom({ newModel: name, items: p.items });
  if (r.missing && r.missing.length) {
    const ss = dataSS_(), sh = ss.getSheetByName(name);
    if (sh) ss.deleteSheet(sh);
    throw uerr_('Not in PART_MASTER yet: ' + r.missing.join(', ') + '. Create these parts first.');
  }
  lockBom(name);
  return { model: name, parts: r.added };
}

/** PART_MASTER as a list (part, description, image link) for pickers. */
function masterList() {
  return getBomData();
}
function dedupe() { return withLock_(() => dedupePartMaster_()); }

// fn -> [write?, argument names]; anything else cannot be called
const API_ = {
  getControlData: [0, []], getVerifyModels: [0, []], getBomData: [0, []], getTodayStr: [0, []],
  getVerifyBom: [0, ['model']], getModelParts: [0, ['model']], getModelBomCsv: [0, ['model']],
  getEcnLog: [0, ['model']], getAllEcnNos: [0, ['model']], getEcnByNo: [0, ['ecnNo']],
  getEcnReportData: [0, ['model', 'ecnNo']], getBomRevisions: [0, ['model']],
  getBomAtRevision: [0, ['model', 'rev']], getBomRevisionCsv: [0, ['model', 'rev']],
  getPartInModel: [0, ['model', 'partNo']], getMasterPart: [0, ['partNo']],
  getAfterPartInfo: [0, ['model', 'partNo']], getPartsInModel: [0, ['model', 'partNos']],
  getMasterParts: [0, ['partNos']], getLotList: [0, ['model']], getLotBom: [0, ['verId']],
  getLotCsv: [0, ['verId']], compareTwoModels: [0, ['a', 'b']], compareAll: [0, []],
  getPartUsage: [0, ['partNo']],
  lockBom: [1, ['model']], unlockBom: [1, ['model', 'reason']], runEcnChange: [1, ['payload']],
  updateEcnMeta: [1, ['payload']], deleteEcn: [1, ['ecnNo']], deleteEcnRecordOnly: [1, ['ecnNo']],
  restoreBomVersion: [1, ['model', 'rev', 'reason']], mergeBomRevisions: [1, ['model', 'revs']],
  assignPart: [1, ['payload']], saveBom: [1, ['payload']], dedupe: [1, []],
  listParts: [0, []], savePart: [1, ['payload']], repairImages: [1, []], createModel: [1, ['payload']],
  getPartCategories: [0, []], savePartCategories: [1, ['payload']]
};
const FNS_ = {
  getControlData, getVerifyModels, getBomData, getTodayStr, getVerifyBom, getModelParts, getModelBomCsv,
  getEcnLog, getAllEcnNos, getEcnByNo, getEcnReportData, getBomRevisions, getBomAtRevision, getBomRevisionCsv,
  getPartInModel, getMasterPart, getAfterPartInfo, getPartsInModel, getMasterParts, getLotList, getLotBom,
  getLotCsv, compareTwoModels, compareAll, getPartUsage, lockBom, unlockBom, runEcnChange, updateEcnMeta,
  deleteEcn, deleteEcnRecordOnly, restoreBomVersion, mergeBomRevisions, assignPart, saveBom, dedupe,
  listParts, savePart, repairImages, createModel, getPartCategories, savePartCategories
};
// Functions that take a model name check it is a real model BOM first.
const MODEL_ARG_ = { model: 1, a: 1, b: 1 };

function clean_(v, depth) {
  if (depth > 6) return null;
  if (Array.isArray(v)) return v.slice(0, 2000).map(x => clean_(x, depth + 1));
  if (v && typeof v === 'object') {
    const o = {};
    Object.keys(v).slice(0, 50).forEach(k => { o[k] = clean_(v[k], depth + 1); });
    return o;
  }
  if (typeof v === 'string') return safe_(v, 2000);
  if (typeof v === 'number') return isFinite(v) ? v : null;
  return typeof v === 'boolean' ? v : (v == null ? '' : null);
}

function call(d) {
  const fn = String(d.fn || '');
  const spec = API_[fn];
  if (!spec || !FNS_[fn]) return { ok: false, error: 'Unknown BOM tool.' };
  const a = (d.args && typeof d.args === 'object' && !Array.isArray(d.args)) ? clean_(d.args, 0) : {};
  CUR_USER_ = String(d._session && (d._session.name || d._session.username) || '');
  try {
    const args = spec[1].map(name => {
      const v = a[name];
      if (MODEL_ARG_[name] && v !== '' && v != null) modelOk_(v);
      if (name === 'payload' && v && v.model && !v.newModel && fn !== 'savePart' && fn !== 'savePartCategories') modelOk_(v.model);
      if (name === 'payload' && v && v.newModel) {
        if (!NAME_RE_.test(String(v.newModel))) throw uerr_('Model names may use letters, numbers, spaces and - _ . / ( ) # & only.');
      }
      return v == null ? '' : v;
    });
    if (fn === 'assignPart') ((a.payload || {}).add || []).concat(((a.payload || {}).remove || []).map(m => ({ model: m })))
      .forEach(x => modelOk_(x.model));
    const data = FNS_[fn].apply(null, args);
    return { ok: true, write: !!spec[0], data: data === undefined ? null : data };
  } catch (e) {
    if (e && e.userMsg) return { ok: false, error: e.message };
    console.error('BOM ' + fn + ' failed: ' + (e && e.stack || e));
    return { ok: false, error: 'Could not complete that. Please try again, or ask an admin to check the Apps Script log.' };
  }
}
return { call: call, isWrite: fn => !!(API_[fn] && API_[fn][0]), repairImages: repairImages };
})();
function bomCall(d){ return BOMX.call(d); }
/* Run once from the editor: fixes the Image column (#REF! after the move into this spreadsheet). */
function repairBomImages(){ var r = BOMX.repairImages(); console.log('Images rewritten: ' + r.fixed); return r; }

/* ═══════════════════════════════════════════════════════════════════════
   QUALITY: defects, CAPA and their audit log
   Sheets: Defects, CAPA (key columns + DataJSON), QualityLog (every change).
   The lifecycle rules live here; the portal shows the same gates.
   ═══════════════════════════════════════════════════════════════════════ */
var DEF_STAGES   = ["Open","Containment","Root Cause Analysis","Corrective Action","Verification","Effectiveness Review","Closed"];
var DEF_CATS     = ["Design Limitation","Defective Part / Component Failure","Process Failure","Workmanship Error","Functional Failure","Cosmetic Defect","Compliance Failure","Other"];
var DEF_SEV      = ["Critical","Major","Minor"];
var DEF_SOURCES  = ["Sampling inspection","FAI inspection","BOM verification","Rework","Customer / field","Other"];
var CAPA_STAGES  = ["Open","Root Cause Analysis","Action in Progress","Verification","Effectiveness Check","Awaiting Approval","Closed"];
var DEF_COLS  = ["DefectID","Title","Status","Severity","Category","Source","Model","Batch","Lot","Serial","Owner","TargetDate","CapaID","CreatedBy","CreatedAt","UpdatedBy","UpdatedAt","ClosedAt","DataJSON"];
var CAPA_COLS = ["CapaID","Title","Status","Severity","Owner","DueDate","DefectIDs","CreatedBy","CreatedAt","UpdatedBy","UpdatedAt","ClosedAt","ApprovedBy","ApprovedAt","DataJSON"];
var QLOG_COLS = ["Time","Kind","ID","Event","From","To","Details","By"];
/* text fields kept in DataJSON, with their size limit */
var DEF_TEXT  = {description:2000, checkpoint:80, sourceRef:200, rootCause:2000, containment:2000, corrective:2000, preventive:2000,
                 verification:2000, verificationResult:40, effectiveness:2000, effectivenessResult:40, productionDate:20};
var CAPA_TEXT = {problem:2000, containment:2000, rootCause:2000, corrective:2000, preventive:2000, verificationEvidence:2000,
                 verificationResult:40, effectiveness:2000, effectivenessResult:40, approvalNote:1000};
var FISH_KEYS = ["man","machine","method","material","measurement","environment"];

function qSheet_(name, cols){
  var sh = getOrCreateSheet(name, cols);
  if(sh.getLastRow() < 1) sh.appendRow(cols);
  return sh;
}
function qNow_(){ return new Date(); }
function qIso_(v){ return v instanceof Date ? v.toISOString() : String(v || ""); }
function qDate_(v){ var t = String(v || "").trim(); return /^\d{4}-\d{2}-\d{2}$/.test(t) ? t : ""; }
function qLinks_(v){
  var arr = Array.isArray(v) ? v : String(v || "").split(/\s*\n\s*/);
  return arr.map(function(x){ return String(x || "").trim(); }).filter(function(x){ return /^https:\/\/\S{3,1500}$/.test(x); }).slice(0, 20);
}
function qLog_(kind, id, event, from, to, details, by){
  qSheet_("QualityLog", QLOG_COLS).appendRow([qNow_(), kind, id, safe_(event, 80), safe_(from, 60), safe_(to, 60), safe_(details, 1500), safe_(by, 80)]);
}
function qNextId_(sh, prefix){
  var v = sh.getDataRange().getValues(), max = 0;
  for(var i = 1; i < v.length; i++){ var m = String(v[i][0] || "").match(/(\d+)\s*$/); if(m) max = Math.max(max, Number(m[1])); }
  return prefix + ("0000" + (max + 1)).slice(-4);
}
function qRead_(name, cols){
  var sh = qSheet_(name, cols), v = sh.getDataRange().getValues(), out = [];
  for(var i = 1; i < v.length; i++){
    if(!v[i][0]) continue;
    var o = {_row:i + 1};
    cols.forEach(function(c, j){ if(c !== "DataJSON") o[c] = v[i][j] instanceof Date ? v[i][j].toISOString() : String(v[i][j] == null ? "" : v[i][j]); });
    var data = {}; try{ data = JSON.parse(String(v[i][cols.indexOf("DataJSON")] || "{}")); }catch(e){}
    o.data = data;
    out.push(o);
  }
  return {sh:sh, rows:out};
}
function qWrite_(sh, cols, rowNo, obj){
  var row = cols.map(function(c){ return c === "DataJSON" ? JSON.stringify(obj.data || {}) : (obj[c] === undefined ? "" : obj[c]); });
  row = row.map(function(x){ return typeof x === "string" ? safe_(x, 49000) : x; });
  if(rowNo) sh.getRange(rowNo, 1, 1, cols.length).setValues([row]); else sh.appendRow(row);
}
function qPublicDefect_(r){
  var o = {}; Object.keys(r).forEach(function(k){ if(k !== "_row") o[k] = r[k]; }); return o;
}

/* ── defect gates: what a defect needs before it can enter each stage ── */
function defectGate_(d, to){
  var x = d.data || {}, has = function(k){ return String(x[k] || "").trim() !== ""; };
  var need = [];
  var idx = DEF_STAGES.indexOf(to);
  if(idx >= 1 && !has("containment")) need.push("containment action");
  if(idx >= 2 && !String(d.Owner || "").trim()) need.push("responsible owner");
  if(idx >= 3 && !has("rootCause")) need.push("root cause");
  if(idx >= 4 && !has("corrective")) need.push("corrective action");
  if(idx >= 4 && !has("preventive")) need.push("preventive action");
  if(idx >= 5 && !(has("verification") && x.verificationResult === "Verified")) need.push("verification result: Verified");
  if(idx >= 6 && !(has("effectiveness") && x.effectivenessResult === "Effective")) need.push("effectiveness result: Effective");
  return need;
}
function capaGate_(c, to){
  var x = c.data || {}, has = function(k){ return String(x[k] || "").trim() !== ""; };
  var whys = (x.whys || []).filter(function(w){ return String(w || "").trim(); }).length;
  var fish = FISH_KEYS.some(function(k){ return String((x.fishbone || {})[k] || "").trim(); });
  var need = [], idx = CAPA_STAGES.indexOf(to);
  if(idx >= 1 && !has("problem")) need.push("problem statement");
  if(idx >= 1 && !has("containment")) need.push("immediate containment");
  if(idx >= 2 && !has("rootCause")) need.push("root cause");
  if(idx >= 2 && !whys && !fish) need.push("5 Whys or fishbone analysis");
  if(idx >= 2 && !has("corrective")) need.push("corrective action");
  if(idx >= 2 && !String(c.Owner || "").trim()) need.push("action owner");
  if(idx >= 2 && !qDate_(c.DueDate)) need.push("due date");
  if(idx >= 3 && !has("preventive")) need.push("preventive action");
  if(idx >= 4 && !(has("verificationEvidence") && x.verificationResult === "Verified")) need.push("verification evidence and result: Verified");
  if(idx >= 5 && !(has("effectiveness") && x.effectivenessResult === "Effective")) need.push("effectiveness check result: Effective");
  return need;
}

function qListAll(d){
  var D = qRead_("Defects", DEF_COLS).rows.map(qPublicDefect_);
  var C = qRead_("CAPA", CAPA_COLS).rows.map(qPublicDefect_);
  return {ok:true, defects:D, capa:C,
          meta:{defectStages:DEF_STAGES, categories:DEF_CATS, severities:DEF_SEV, sources:DEF_SOURCES, capaStages:CAPA_STAGES}};
}
function qLogFor(d){
  var id = String(d.id || "").trim();
  var sh = qSheet_("QualityLog", QLOG_COLS), v = sh.getDataRange().getValues(), out = [];
  for(var i = 1; i < v.length; i++) if(String(v[i][2]) === id)
    out.push({time:qIso_(v[i][0]), kind:String(v[i][1]), event:String(v[i][3]), from:String(v[i][4]), to:String(v[i][5]), details:String(v[i][6]), by:String(v[i][7])});
  return {ok:true, log:out};
}
/* Fill a defect record from what the portal sent; returns an error text or "" */
function qApplyDefect_(rec, f, isNew){
  if(f.Title !== undefined) rec.Title = cleanStr_(f.Title, 200).trim();
  if(f.Severity !== undefined){ if(DEF_SEV.indexOf(f.Severity) < 0) return "Choose a severity"; rec.Severity = f.Severity; }
  if(f.Category !== undefined){ if(DEF_CATS.indexOf(f.Category) < 0) return "Choose a defect category"; rec.Category = f.Category; }
  if(f.Source !== undefined){ if(DEF_SOURCES.indexOf(f.Source) < 0) return "Choose where the defect was found"; rec.Source = f.Source; }
  ["Model","Batch","Lot","Owner"].forEach(function(k){ if(f[k] !== undefined) rec[k] = cleanStr_(f[k], 100).trim(); });
  if(f.Serial !== undefined) rec.Serial = cleanStr_(f.Serial, 40).trim().toUpperCase();
  if(f.TargetDate !== undefined){ if(f.TargetDate && !qDate_(f.TargetDate)) return "Target date must be a date"; rec.TargetDate = qDate_(f.TargetDate); }
  rec.data = rec.data || {};
  Object.keys(DEF_TEXT).forEach(function(k){ if(f[k] !== undefined) rec.data[k] = cleanStr_(f[k], DEF_TEXT[k]).trim(); });
  if(f.verificationResult !== undefined && ["","Verified","Not effective"].indexOf(rec.data.verificationResult) < 0) return "Verification result must be Verified or Not effective";
  if(f.effectivenessResult !== undefined && ["","Effective","Not effective"].indexOf(rec.data.effectivenessResult) < 0) return "Effectiveness result must be Effective or Not effective";
  if(f.evidence !== undefined) rec.data.evidence = qLinks_(f.evidence);
  if(isNew || f.Title !== undefined){ if(!rec.Title) return "Enter a defect title"; }
  if(isNew){ if(!rec.Severity) return "Choose a severity"; if(!rec.Category) return "Choose a defect category"; }
  return "";
}
var DEF_FIELD_LABEL = {Title:"title",Severity:"severity",Category:"category",Source:"source",Model:"model",Batch:"batch",Lot:"lot",Serial:"serial",Owner:"owner",TargetDate:"target date",
  description:"description",rootCause:"root cause",containment:"containment",corrective:"corrective action",preventive:"preventive action",verification:"verification",
  verificationResult:"verification result",effectiveness:"effectiveness",effectivenessResult:"effectiveness result",evidence:"evidence",checkpoint:"checkpoint",sourceRef:"source reference",productionDate:"production date"};
function qChanged_(before, after){
  var out = [];
  Object.keys(DEF_FIELD_LABEL).forEach(function(k){
    var a = DEF_TEXT[k] !== undefined || k === "evidence" ? (before.data || {})[k] : before[k];
    var b = DEF_TEXT[k] !== undefined || k === "evidence" ? (after.data || {})[k] : after[k];
    if(JSON.stringify(a == null ? "" : a) !== JSON.stringify(b == null ? "" : b)) out.push(DEF_FIELD_LABEL[k]);
  });
  return out;
}
function qSaveDefect(d){
  var by = String(d.by || ""), f = d.fields || {};
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try{
    var R = qRead_("Defects", DEF_COLS), now = qNow_();
    if(!d.id){
      var rec = {Status:"Open", Source:"Other", data:{}};
      var err = qApplyDefect_(rec, f, true); if(err) return {ok:false, error:err};
      rec.DefectID = qNextId_(R.sh, "DEF-");
      rec.CreatedBy = by; rec.CreatedAt = now; rec.UpdatedBy = by; rec.UpdatedAt = now;
      qWrite_(R.sh, DEF_COLS, 0, rec);
      qLog_("Defect", rec.DefectID, "Created", "", "Open", rec.Severity + ", " + rec.Category + (rec.Lot ? ", " + rec.Lot : "") + (rec.Serial ? ", " + rec.Serial : ""), by);
      return {ok:true, id:rec.DefectID};
    }
    var cur = R.rows.filter(function(x){ return x.DefectID === String(d.id); })[0];
    if(!cur) return {ok:false, error:"Defect " + d.id + " not found"};
    if(d.baseUpdatedAt && String(d.baseUpdatedAt) !== cur.UpdatedAt) return {ok:false, conflict:true, error:"Someone else changed " + d.id + " (" + cur.UpdatedBy + "). Reopen it to see the latest."};
    var before = JSON.parse(JSON.stringify(cur));
    var err2 = qApplyDefect_(cur, f, false); if(err2) return {ok:false, error:err2};
    if(cur.Status === "Closed") return {ok:false, error:"A closed defect cannot be changed. Reopen it first."};
    var ch = qChanged_(before, cur);
    if(!ch.length) return {ok:true, id:cur.DefectID, unchanged:true};
    cur.UpdatedBy = by; cur.UpdatedAt = now;
    qWrite_(R.sh, DEF_COLS, cur._row, cur);
    qLog_("Defect", cur.DefectID, "Updated", "", "", "Changed: " + ch.join(", "), by);
    return {ok:true, id:cur.DefectID};
  } finally { lock.releaseLock(); }
}
/* several defects at once, e.g. one per defective sample of a lot put on hold */
function qCreateDefects(d){
  var list = Array.isArray(d.items) ? d.items.slice(0, 50) : [], by = String(d.by || "");
  if(!list.length) return {ok:false, error:"Nothing to create"};
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try{
    var R = qRead_("Defects", DEF_COLS), now = qNow_(), ids = [];
    var recs = [];
    for(var i = 0; i < list.length; i++){
      var rec = {Status:"Open", Source:"Other", data:{}};
      var err = qApplyDefect_(rec, list[i] || {}, true); if(err) return {ok:false, error:"Row " + (i + 1) + ": " + err};
      recs.push(rec);
    }
    var next = Number(qNextId_(R.sh, "DEF-").replace(/\D/g, ""));
    recs.forEach(function(rec, k){
      rec.DefectID = "DEF-" + ("0000" + (next + k)).slice(-4);
      rec.CreatedBy = by; rec.CreatedAt = now; rec.UpdatedBy = by; rec.UpdatedAt = now;
      qWrite_(R.sh, DEF_COLS, 0, rec); ids.push(rec.DefectID);
      qLog_("Defect", rec.DefectID, "Created", "", "Open", rec.Severity + ", " + rec.Category + (rec.Lot ? ", " + rec.Lot : "") + (rec.Serial ? ", " + rec.Serial : ""), by);
    });
    return {ok:true, ids:ids};
  } finally { lock.releaseLock(); }
}
function qMoveDefect(d){
  var to = String(d.to || ""), by = String(d.by || ""), note = cleanStr_(d.note, 1000).trim();
  if(DEF_STAGES.indexOf(to) < 0) return {ok:false, error:"Unknown stage"};
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try{
    var R = qRead_("Defects", DEF_COLS);
    var cur = R.rows.filter(function(x){ return x.DefectID === String(d.id); })[0];
    if(!cur) return {ok:false, error:"Defect " + d.id + " not found"};
    var from = cur.Status, fi = DEF_STAGES.indexOf(from), ti = DEF_STAGES.indexOf(to);
    if(ti === fi) return {ok:false, error:"The defect is already in " + to};
    if(ti > fi + 1) return {ok:false, error:"Move one stage at a time: next is " + DEF_STAGES[fi + 1]};
    if(ti > fi){ var need = defectGate_(cur, to); if(need.length) return {ok:false, error:"Before " + to + ", enter: " + need.join(", ") + "."}; }
    else if(!note) return {ok:false, error:"Give the reason for moving it back to " + to + "."};
    cur.Status = to; cur.UpdatedBy = by; cur.UpdatedAt = qNow_();
    cur.ClosedAt = to === "Closed" ? qNow_() : "";
    qWrite_(R.sh, DEF_COLS, cur._row, cur);
    qLog_("Defect", cur.DefectID, ti > fi ? "Stage advanced" : (from === "Closed" ? "Reopened" : "Moved back"), from, to, note, by);
    return {ok:true, id:cur.DefectID, status:to};
  } finally { lock.releaseLock(); }
}
/* bulk: owner or target date for several defects */
function qBulkDefects(d){
  var ids = Array.isArray(d.ids) ? d.ids.map(String).slice(0, 200) : [], f = {}, by = String(d.by || "");
  if(d.Owner !== undefined) f.Owner = d.Owner;
  if(d.TargetDate !== undefined) f.TargetDate = d.TargetDate;
  if(!ids.length || !Object.keys(f).length) return {ok:false, error:"Nothing to change"};
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try{
    var R = qRead_("Defects", DEF_COLS), n = 0;
    for(var i = 0; i < R.rows.length; i++){
      var cur = R.rows[i]; if(ids.indexOf(cur.DefectID) < 0 || cur.Status === "Closed") continue;
      var before = JSON.parse(JSON.stringify(cur));
      var err = qApplyDefect_(cur, f, false); if(err) return {ok:false, error:err};
      var ch = qChanged_(before, cur); if(!ch.length) continue;
      cur.UpdatedBy = by; cur.UpdatedAt = qNow_(); qWrite_(R.sh, DEF_COLS, cur._row, cur);
      qLog_("Defect", cur.DefectID, "Updated", "", "", "Changed: " + ch.join(", ") + " (bulk)", by); n++;
    }
    return {ok:true, changed:n};
  } finally { lock.releaseLock(); }
}

/* ── CAPA ── */
function qApplyCapa_(rec, f, isNew){
  if(f.Title !== undefined) rec.Title = cleanStr_(f.Title, 200).trim();
  if(f.Severity !== undefined){ if(DEF_SEV.indexOf(f.Severity) < 0) return "Choose a severity"; rec.Severity = f.Severity; }
  if(f.Owner !== undefined) rec.Owner = cleanStr_(f.Owner, 100).trim();
  if(f.DueDate !== undefined){ if(f.DueDate && !qDate_(f.DueDate)) return "Due date must be a date"; rec.DueDate = qDate_(f.DueDate); }
  if(f.DefectIDs !== undefined){
    var ids = (Array.isArray(f.DefectIDs) ? f.DefectIDs : String(f.DefectIDs).split(/[\s,]+/)).map(function(x){ return String(x).trim().toUpperCase(); }).filter(function(x){ return /^DEF-\d{4,}$/.test(x); });
    rec.DefectIDs = ids.filter(function(x, i){ return ids.indexOf(x) === i; }).slice(0, 50).join(", ");
  }
  rec.data = rec.data || {};
  Object.keys(CAPA_TEXT).forEach(function(k){ if(f[k] !== undefined) rec.data[k] = cleanStr_(f[k], CAPA_TEXT[k]).trim(); });
  if(f.whys !== undefined) rec.data.whys = (Array.isArray(f.whys) ? f.whys : []).slice(0, 5).map(function(w){ return cleanStr_(w, 500).trim(); });
  if(f.fishbone !== undefined){ var fb = {}; FISH_KEYS.forEach(function(k){ fb[k] = cleanStr_((f.fishbone || {})[k], 1000).trim(); }); rec.data.fishbone = fb; }
  if(f.evidence !== undefined) rec.data.evidence = qLinks_(f.evidence);
  if(f.verificationResult !== undefined && ["","Verified","Not effective"].indexOf(rec.data.verificationResult) < 0) return "Verification result must be Verified or Not effective";
  if(f.effectivenessResult !== undefined && ["","Effective","Not effective"].indexOf(rec.data.effectivenessResult) < 0) return "Effectiveness result must be Effective or Not effective";
  if(isNew || f.Title !== undefined){ if(!rec.Title) return "Enter a CAPA title"; }
  if(isNew && !rec.Severity) return "Choose a severity";
  return "";
}
function qSaveCapa(d){
  var by = String(d.by || ""), f = d.fields || {};
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try{
    var R = qRead_("CAPA", CAPA_COLS), now = qNow_();
    var defs = qRead_("Defects", DEF_COLS);
    var known = {}; defs.rows.forEach(function(x){ known[x.DefectID] = x; });
    if(!d.id){
      var rec = {Status:"Open", data:{}};
      var err = qApplyCapa_(rec, f, true); if(err) return {ok:false, error:err};
      var bad = String(rec.DefectIDs || "").split(", ").filter(function(x){ return x && !known[x]; });
      if(bad.length) return {ok:false, error:"Defect not found: " + bad.join(", ")};
      rec.CapaID = qNextId_(R.sh, "CAPA-");
      rec.CreatedBy = by; rec.CreatedAt = now; rec.UpdatedBy = by; rec.UpdatedAt = now;
      qWrite_(R.sh, CAPA_COLS, 0, rec);
      qLog_("CAPA", rec.CapaID, "Created", "", "Open", rec.Severity + (rec.DefectIDs ? ", defects " + rec.DefectIDs : ""), by);
      qLinkDefects_(defs, rec.CapaID, rec.DefectIDs, by);
      return {ok:true, id:rec.CapaID};
    }
    var cur = R.rows.filter(function(x){ return x.CapaID === String(d.id); })[0];
    if(!cur) return {ok:false, error:"CAPA " + d.id + " not found"};
    if(cur.Status === "Closed") return {ok:false, error:"A closed CAPA cannot be changed."};
    if(d.baseUpdatedAt && String(d.baseUpdatedAt) !== cur.UpdatedAt) return {ok:false, conflict:true, error:"Someone else changed " + d.id + " (" + cur.UpdatedBy + "). Reopen it to see the latest."};
    var beforeJson = JSON.stringify([cur.Title, cur.Severity, cur.Owner, cur.DueDate, cur.DefectIDs, cur.data]);
    var err2 = qApplyCapa_(cur, f, false); if(err2) return {ok:false, error:err2};
    var bad2 = String(cur.DefectIDs || "").split(", ").filter(function(x){ return x && !known[x]; });
    if(bad2.length) return {ok:false, error:"Defect not found: " + bad2.join(", ")};
    if(beforeJson === JSON.stringify([cur.Title, cur.Severity, cur.Owner, cur.DueDate, cur.DefectIDs, cur.data])) return {ok:true, id:cur.CapaID, unchanged:true};
    cur.UpdatedBy = by; cur.UpdatedAt = now;
    qWrite_(R.sh, CAPA_COLS, cur._row, cur);
    qLog_("CAPA", cur.CapaID, "Updated", "", "", "Changed: " + Object.keys(f).join(", "), by);
    qLinkDefects_(defs, cur.CapaID, cur.DefectIDs, by);
    return {ok:true, id:cur.CapaID};
  } finally { lock.releaseLock(); }
}
/* defects listed on a CAPA point back to it */
function qLinkDefects_(defs, capaId, idList, by){
  var ids = String(idList || "").split(", ").filter(String);
  defs.rows.forEach(function(x){
    var want = ids.indexOf(x.DefectID) > -1;
    if(want && x.CapaID !== capaId){ x.CapaID = capaId; qWrite_(defs.sh, DEF_COLS, x._row, x); qLog_("Defect", x.DefectID, "Linked to CAPA", "", "", capaId, by); }
    else if(!want && x.CapaID === capaId){ x.CapaID = ""; qWrite_(defs.sh, DEF_COLS, x._row, x); qLog_("Defect", x.DefectID, "Unlinked from CAPA", "", "", capaId, by); }
  });
}
function qMoveCapa(d){
  var to = String(d.to || ""), by = String(d.by || ""), note = cleanStr_(d.note, 1000).trim();
  if(CAPA_STAGES.indexOf(to) < 0) return {ok:false, error:"Unknown stage"};
  if(to === "Closed") return {ok:false, error:"A CAPA is closed by approving it."};
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try{
    var R = qRead_("CAPA", CAPA_COLS);
    var cur = R.rows.filter(function(x){ return x.CapaID === String(d.id); })[0];
    if(!cur) return {ok:false, error:"CAPA " + d.id + " not found"};
    if(cur.Status === "Closed") return {ok:false, error:"This CAPA is closed."};
    var fi = CAPA_STAGES.indexOf(cur.Status), ti = CAPA_STAGES.indexOf(to);
    if(ti === fi) return {ok:false, error:"The CAPA is already in " + to};
    if(ti > fi + 1) return {ok:false, error:"Move one stage at a time: next is " + CAPA_STAGES[fi + 1]};
    if(ti > fi){ var need = capaGate_(cur, to); if(need.length) return {ok:false, error:"Before " + to + ", enter: " + need.join(", ") + "."}; }
    else if(!note) return {ok:false, error:"Give the reason for moving it back to " + to + "."};
    var from = cur.Status; cur.Status = to; cur.UpdatedBy = by; cur.UpdatedAt = qNow_();
    qWrite_(R.sh, CAPA_COLS, cur._row, cur);
    qLog_("CAPA", cur.CapaID, ti > fi ? "Stage advanced" : "Moved back", from, to, note, by);
    return {ok:true, id:cur.CapaID, status:to};
  } finally { lock.releaseLock(); }
}
/* Admin: approve (closes the CAPA) or send back to the effectiveness check */
function qApproveCapa(d){
  var by = String(d.by || ""), approve = !!d.approve, note = cleanStr_(d.note, 1000).trim();
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try{
    var R = qRead_("CAPA", CAPA_COLS);
    var cur = R.rows.filter(function(x){ return x.CapaID === String(d.id); })[0];
    if(!cur) return {ok:false, error:"CAPA " + d.id + " not found"};
    if(cur.Status !== "Awaiting Approval") return {ok:false, error:"Only a CAPA awaiting approval can be approved or sent back."};
    var need = capaGate_(cur, "Awaiting Approval");
    if(approve && need.length) return {ok:false, error:"Cannot approve, missing: " + need.join(", ") + "."};
    if(!approve && !note) return {ok:false, error:"Say why it is sent back."};
    cur.data = cur.data || {}; cur.data.approvalNote = note;
    if(approve){ cur.Status = "Closed"; cur.ClosedAt = qNow_(); cur.ApprovedBy = by; cur.ApprovedAt = qNow_(); }
    else cur.Status = "Effectiveness Check";
    cur.UpdatedBy = by; cur.UpdatedAt = qNow_();
    qWrite_(R.sh, CAPA_COLS, cur._row, cur);
    qLog_("CAPA", cur.CapaID, approve ? "Approved and closed" : "Sent back", "Awaiting Approval", cur.Status, note, by);
    return {ok:true, id:cur.CapaID, status:cur.Status};
  } finally { lock.releaseLock(); }
}

/* ── analytics feed for the dashboard, inspections table and insights ──
   One call, compact rows. Everything shown on those pages is calculated in the portal from these records. */
function qAnalytics(){
  var ss = getSpreadsheet(), out = {ok:true, samples:[], history:[], qlog:[], bomlog:[]};
  var tz = function(v){ return v instanceof Date ? v.toISOString() : String(v || ""); };
  var pf = function(v){ return String(v) === "Fail" ? "F" : "P"; };
  var m = ss.getSheetByName("Master");
  if(m && m.getLastRow() > 1){
    var v = m.getRange(2, 1, m.getLastRow() - 1, 20).getValues();
    v.forEach(function(r){
      if(!r[3] || !r[4]) return;
      var bdFail = /FAIL/i.test(String(r[9] || "")) ? "F" : "P";
      out.samples.push([tz(r[0]), String(r[1] || ""), String(r[2] || ""), String(r[3] || ""), normSerial_(r[4]),
        pf(r[5]) + pf(r[6]) + pf(r[7]) + pf(r[8]) + bdFail, pf(r[11]), String(r[12] || ""), String(r[15] || ""),
        mmyy_(r[16]), Number(r[19]) || 1, String(r[10] || "").substring(0, 160), String(r[9] || "").substring(0, 120)]);
    });
  }
  var h = ss.getSheetByName("LotHistory");
  if(h && h.getLastRow() > 1){
    var n = Math.min(h.getLastRow() - 1, 600), hv = h.getRange(h.getLastRow() - n + 1, 1, n, 7).getValues();
    hv.forEach(function(r){ out.history.push([tz(r[0]), String(r[1]), String(r[2]), Number(r[3]) || 1, String(r[4]), String(r[5]).substring(0, 240), String(r[6])]); });
  }
  var q = ss.getSheetByName("QualityLog");
  if(q && q.getLastRow() > 1){
    var k = Math.min(q.getLastRow() - 1, 300), qv = q.getRange(q.getLastRow() - k + 1, 1, k, 8).getValues();
    qv.forEach(function(r){ out.qlog.push([tz(r[0]), String(r[1]), String(r[2]), String(r[3]), String(r[4]), String(r[5]), String(r[6]).substring(0, 240), String(r[7])]); });
  }
  var b = ss.getSheetByName("BOM_VERIFY_LOG");
  if(b && b.getLastRow() > 1){
    b.getRange(2, 1, b.getLastRow() - 1, 10).getValues().forEach(function(r){
      if(r[0]) out.bomlog.push([String(r[0]), tz(r[1]), String(r[2]), String(r[3]), Number(r[6]) || 0, Number(r[7]) || 0, String(r[8]), String(r[9])]);
    });
  }
  return out;
}

/* ═══════════════════════════════════════════════════════════════════════
   NOTIFICATIONS: Google Chat
   Settings live in the NOTIFY tab (Key | Value | Note); admins edit them on the Notifications page.
   After an action succeeds, a short message is posted to the Chat space's incoming webhook,
   threaded per batch (or per model for BOM changes). A daily summary goes out at the set hour.
   A failed post never fails the action; it is written to the execution log.
   ═══════════════════════════════════════════════════════════════════════ */
var NOTIFY_SHEET = "NOTIFY";
var NOTIFY_EVENTS = [
  ["lotHold",   "Lot on hold (with the defects)"],
  ["lotPass",   "Lot passed"],
  ["rework",    "Rework recorded and lot reoffered"],
  ["heldUnit",  "Held unit inspected"],
  ["fai",       "FAI saved"],
  ["bomVer",    "BOM verification submitted"],
  ["bomChange", "ECN, BOM lock and BOM changes"],
  ["batch",     "Batch created"],
  ["defect",    "Defects logged or moved"],
  ["capa",      "CAPA created, moved or approved"],
  ["risk",      "Risk batches: units offered and 100% rescreening results"]
];
var NOTIFY_KEYS = ["chat_webhook", "active", "events", "summary_hour", "portal_url"];
function notifySheet_(){
  var sh = getOrCreateSheet(NOTIFY_SHEET, ["Key", "Value", "Note"]);
  if(sh.getLastRow() < 2){
    sh.getRange(2, 1, 5, 3).setValues([
      ["chat_webhook", "", "Google Chat incoming webhook (https://chat.googleapis.com/v1/spaces/...)"],
      ["active", "Yes", "Yes or No"],
      ["events", "all", "all, or a comma list of: " + NOTIFY_EVENTS.map(function(e){ return e[0]; }).join(", ")],
      ["summary_hour", "18", "Hour of the daily summary, 0 to 23 (blank = no summary)"],
      ["portal_url", "https://saikrishna-blip.github.io/oba-inspection/", "Link added to each message"]]);
  }
  return sh;
}
function notifySettings_(){
  var c = CacheService.getScriptCache(), hit = c.get("c_notify");
  if(hit) return JSON.parse(hit);
  var v = notifySheet_().getDataRange().getValues(), m = {};
  for(var i = 1; i < v.length; i++) m[String(v[i][0]).trim()] = String(v[i][1] == null ? "" : v[i][1]).trim();
  var all = NOTIFY_EVENTS.map(function(e){ return e[0]; });
  var ev = /^all$/i.test(m.events || "all") ? all : String(m.events).split(/[\s,;]+/).filter(function(x){ return all.indexOf(x) > -1; });
  var h = String(m.summary_hour || "").trim();
  var cfg = {webhook: m.chat_webhook || "", active: !/^(no|off|false|0)$/i.test(m.active || "Yes"), events: ev,
             hour: /^\d{1,2}$/.test(h) && Number(h) <= 23 ? Number(h) : null, portal: m.portal_url || ""};
  c.put("c_notify", JSON.stringify(cfg), 300);
  return cfg;
}
function okWebhook_(u){ return /^https:\/\/chat\.googleapis\.com\/v1\/spaces\/[A-Za-z0-9_-]+\/messages\?[^\s]*key=[^\s]+$/.test(String(u || "")); }
function postChat_(cfg, text, thread){
  if(!okWebhook_(cfg.webhook)) throw new Error("No valid Google Chat webhook is set.");
  var url = cfg.webhook + (thread ? "&messageReplyOption=REPLY_MESSAGE_FALLBACK_TO_NEW_THREAD" : "");
  var body = {text: String(text).slice(0, 4000)};
  if(thread) body.thread = {threadKey: String(thread).replace(/[^\w.-]+/g, "_").slice(0, 100)};
  var res = UrlFetchApp.fetch(url, {method: "post", contentType: "application/json; charset=UTF-8", payload: JSON.stringify(body), muteHttpExceptions: true});
  var code = res.getResponseCode();
  if(code >= 300) throw new Error("Google Chat answered " + code + ": " + String(res.getContentText()).slice(0, 300));
}
function nTime_(){ return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd MMM, HH:mm"); }
function nFoot_(cfg, who){ return "\n_" + (who ? "by " + who + " · " : "") + nTime_() + "_" + (cfg.portal ? "  <" + cfg.portal + "|Open portal>" : ""); }
function nClean_(s, n){ return String(s == null ? "" : s).replace(/[<`]/g, "").slice(0, n || 200); }

/** Builds the message for a finished action, or null when the action does not notify. */
function notifyMessage_(action, d, r){
  var who = nClean_((d._session && d._session.name) || d.inspector || d.by || "", 80);
  var batch = nClean_(d.batchName, 80), lot = nClean_(d.lotNumber, 100);
  var chk = function(u){
    var f = [];
    if(String(u.aes) !== "Pass") f.push("Aesthetic");
    if(String(u.general) !== "Pass") f.push("General");
    if(String(u.func) !== "Pass") f.push("Functional");
    if(String(u.screen) !== "Pass") f.push("Screen");
    if(!f.length) f.push("Black dot" + (u.bd ? " (" + nClean_(u.bd, 80) + ")" : ""));
    return f.join(", ") + (u.remark ? ": " + nClean_(u.remark, 120) : "");
  };
  if(action === "submitLot"){
    var units = Array.isArray(d.units) ? d.units : [];
    if(r.result === "PASS")
      return {ev: "lotPass", thread: batch, who: who, text: "✅ *Lot passed* · " + lot + "\n" + units.length + " samples, none defective" + ((r.round || 1) > 1 ? " · reoffer round " + r.round : "")};
    var bad = units.filter(function(u){ return u && String(u.sampleResult) !== "Pass"; });
    return {ev: "lotHold", thread: batch, who: who, text: "🔴 *Lot on hold* · " + lot + "\n" + bad.length + " of " + units.length + " samples defective" + ((r.round || 1) > 1 ? " · reoffer round " + r.round : "") +
            bad.slice(0, 13).map(function(u){ return "\n• " + nClean_(u.serial, 20) + ": " + chk(u); }).join("")};
  }
  if(action === "holdLot") return {ev: "lotHold", thread: batch, who: who, text: "🔴 *Lot moved to hold for rework* · " + lot};
  if(action === "recordRework")
    return {ev: "rework", thread: batch, who: who, text: "🛠 *Rework recorded, lot reoffered* · " + lot + "\n" + (Number(d.unitsReworked) || 0) + " units reworked · reoffer round " + r.round + ": " +
            (r.reoffer || []).length + " units picked" + (r.fresh ? ", " + r.fresh + " scanned fresh" : "")};
  if(action === "inspectHeldUnit")
    return {ev: "heldUnit", thread: "held", who: who, text: (r.result === "Pass" ? "✅" : "🔴") + " *Held unit " + (r.result === "Pass" ? "released" : "failed") + "*" + (r.fg != null ? " · FG released now " + r.fg : "")};
  if(action === "saveFai")
    return {ev: "fai", thread: batch, who: who, text: (r.result === "Pass" ? "✅" : "❌") + " *FAI " + nClean_(r.result, 20) + "* · " + batch + "\n" + r.defective + " sample(s) defective · " + nClean_(r.id, 40) + (r.revision > 1 ? " revision " + r.revision : "")};
  if(action === "submitBomVerification")
    return {ev: "bomVer", thread: batch, who: who, text: (r.status === "Passed" ? "✅" : "📋") + " *BOM verification " + nClean_(r.status, 30) + "* · " + batch + "\n" + nClean_(r.verId, 20) + ": " + r.partsChecked + " parts, " + r.deviations + " deviation(s) · " + nClean_(r.result, 60)};
  if(action === "createBatch")
    return {ev: "batch", thread: batch, who: who, text: "🆕 *Batch created* · " + batch + "\nModel " + nClean_(d.model, 40) + " · " + (r.batchQty || d.batchQty) + " units in " + r.lotsCreated + " lots"};
  if(action === "qCreateDefects")
    return {ev: "defect", thread: "quality", who: who, text: "⚠️ *" + (r.ids || []).length + " defect(s) logged* · " + (r.ids || []).map(function(x){ return nClean_(x, 30); }).join(", ")};
  if(action === "qSaveDefect" && !d.id) return {ev: "defect", thread: "quality", who: who, text: "⚠️ *Defect logged* · " + nClean_(r.id, 30) + (d.fields && d.fields.Title ? ": " + nClean_(d.fields.Title, 120) : "")};
  if(action === "qMoveDefect") return {ev: "defect", thread: "quality", who: who, text: "↪️ *Defect " + nClean_(r.id, 30) + "* moved to " + nClean_(r.status, 40)};
  if(action === "qSaveCapa" && !d.id) return {ev: "capa", thread: "quality", who: who, text: "🧭 *CAPA opened* · " + nClean_(r.id, 30) + (d.fields && d.fields.Title ? ": " + nClean_(d.fields.Title, 120) : "")};
  if(action === "qMoveCapa") return {ev: "capa", thread: "quality", who: who, text: (r.status === "Awaiting Approval" ? "🖊 *CAPA waiting for approval* · " : "↪️ *CAPA moved* · ") + nClean_(r.id, 30) + " → " + nClean_(r.status, 40)};
  if(action === "qApproveCapa") return {ev: "capa", thread: "quality", who: who, text: (d.approve ? "✅ *CAPA approved* · " : "↩️ *CAPA sent back* · ") + nClean_(r.id, 30) + " → " + nClean_(r.status, 40)};
  if(action === "riskCreateGroup") return {ev:"risk", thread:"risk-" + r.id, who:who, text:"⚠️ *Risk batch, 100% rescreening* · " + nClean_(r.id, 20) + "\n" + (d.batches || []).map(function(x){ return nClean_(x, 60); }).join(" + ") + " · " + r.total + " units to inspect one by one; lot sampling stopped"};
  if(action === "riskOffer") return {ev:"risk", thread:"risk-" + r.group, who:who, text:"📦 *" + r.units + " units offered for 100% inspection* · " + nClean_(r.id, 20) + "\n" + nClean_(r.groupName, 120) + (r.reoffered ? " · " + r.reoffered + " offered again after an earlier fail" : "")};
  if(action === "riskCloseOffer") return {ev:"risk", thread:"risk-" + r.group, who:who, text:(r.failed ? "🟠" : "✅") + " *" + nClean_(r.id, 20) + " inspected* · " + r.passed + " passed, " + r.failed + " failed of " + r.units +
      "\n" + nClean_(r.groupName, 120) + ": " + r.released + " of " + r.total + " released, " + r.remaining + " remaining" + (r.failedSerials.length ? "\nFailed: " + r.failedSerials.slice(0, 15).map(function(x){ return nClean_(x, 120); }).join("; ") : "")};
  if(action === "bom" && r.write){
    var fn = String(d.fn || ""), a = d.args || {}, x = r.data || {}, p = a.payload || {};
    var model = nClean_(x.model || a.model || p.model, 40);
    if(fn === "runEcnChange")
      return {ev: "bomChange", thread: "bom-" + model, who: who, text: "📐 *" + nClean_(x.ecnNo, 20) + "* · " + model + " now Rev " + x.rev +
              ((x.removed || []).length ? "\nRemoved: " + x.removed.map(function(s){ return nClean_(s, 40); }).join(", ") : "") +
              ((x.added || []).length ? "\nAdded: " + x.added.map(function(s){ return nClean_(s, 60); }).join(", ") : "") +
              (p.reason ? "\nReason: " + nClean_(p.reason, 200) : "")};
    if(fn === "deleteEcn") return {ev: "bomChange", thread: "bom-" + model, who: who, text: "↩️ *" + nClean_(x.ecnNo, 20) + " undone* · " + model + " now Rev " + x.newRev + " (" + x.partsReverted + " part changes reverted)"};
    if(fn === "restoreBomVersion" && x.changes) return {ev: "bomChange", thread: "bom-" + model, who: who, text: "⏪ *BOM restored* · " + model + " to the parts of Rev " + x.restoredToRev + ", now Rev " + x.rev + " (" + nClean_(x.ecnNo, 20) + ")"};
    if(fn === "lockBom") return {ev: "bomChange", thread: "bom-" + model, who: who, text: "🔒 *BOM locked* · " + model};
    if(fn === "unlockBom") return {ev: "bomChange", thread: "bom-" + model, who: who, text: "🔓 *BOM unlocked* · " + model + (a.reason ? "\nReason: " + nClean_(a.reason, 200) : "")};
    if(fn === "saveBom") return {ev: "bomChange", thread: "bom-" + model, who: who, text: "🧾 *BOM saved* · " + model + "\n" + (x.added || 0) + " added, " + (x.updated || 0) + " QPS changed, " + (x.removed || 0) + " removed"};
  }
  return null;
}
/** Called by doPost after a successful action. */
function notifyAfter_(action, d, r){
  try{
    if(["submitLot","holdLot","recordRework","inspectHeldUnit","saveFai","submitBomVerification","createBatch","bom","riskCreateGroup","riskOffer","riskCloseOffer"].indexOf(action) < 0 && !/^q(Create|Save|Move|Approve)/.test(action)) return;
    var cfg = notifySettings_();
    if(!cfg.active || !cfg.webhook) return;
    var m = notifyMessage_(action, d, r);
    if(!m || cfg.events.indexOf(m.ev) < 0) return;
    postChat_(cfg, m.text + nFoot_(cfg, m.who), m.thread);
  }catch(e){ console.error("Chat notification failed (" + action + "): " + e); }
}

/** Daily summary: today's activity and what is open now. Run by a time trigger, or from the Notifications page. */
function sendDailySummary(){
  var cfg = notifySettings_();
  if(!cfg.active || !cfg.webhook) return {ok:false, error:"Notifications are off or no webhook is set."};
  var tz = Session.getScriptTimeZone(), today = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd");
  var isToday = function(t){ return t instanceof Date && Utilities.formatDate(t, tz, "yyyy-MM-dd") === today; };
  var cnt = {}, holds = [];
  var lh = getOrCreateSheet("LotHistory", ["Time","Batch","Lot","Round","Event","Details","By"]).getDataRange().getValues();
  for(var i = 1; i < lh.length; i++) if(isToday(lh[i][0])){
    var ev = String(lh[i][4]); cnt[ev] = (cnt[ev] || 0) + 1;
    if(ev === "Hold") holds.push(nClean_(lh[i][2], 60));
  }
  var bv = getOrCreateSheet("Batches", []).getDataRange().getValues(), open = 0, onHold = [], reoff = 0, bomPend = {};
  for(var b = 1; b < bv.length; b++){
    var st = String(bv[b][5]);
    if(st === "Open") open++;
    else if(st === "Hold") onHold.push(nClean_(bv[b][1], 60));
    else if(st === "Reoffered") reoff++;
    if(st !== "Closed"){
      if(String(bv[b][COL_BOM_STATUS-1]) === "Pending") bomPend[String(bv[b][0])] = 1;
    }
  }
  var vl = getOrCreateSheet("BOM_VERIFY_LOG", []).getDataRange().getValues(), verToday = 0;
  for(var v = 1; v < vl.length; v++) if(String(vl[v][1]).slice(0, 10) === today) verToday++;
  var dOpen = 0, cOpen = 0, cAppr = 0;
  try{
    qRead_("Defects", DEF_COLS).rows.forEach(function(x){ if(x.Status !== "Closed") dOpen++; });
    qRead_("CAPA", CAPA_COLS).rows.forEach(function(x){ if(x.Status !== "Closed") cOpen++; if(x.Status === "Awaiting Approval") cAppr++; });
  }catch(e){}
  var n = function(k){ return cnt[k] || 0; };
  var t = "📊 *Daily summary* · " + Utilities.formatDate(new Date(), tz, "EEE dd MMM yyyy") +
    "\n*Today:* " + n("Passed") + " lots passed, " + n("Hold") + " put on hold, " + n("Reoffered") + " reoffered, " + (n("FAI") + n("FAI edited")) + " FAI, " + verToday + " BOM verification(s)" +
    (n("Unit released") + n("Unit failed") ? ", " + n("Unit released") + " held units released, " + n("Unit failed") + " failed" : "") +
    (holds.length ? "\nHeld today: " + holds.slice(0, 10).join(", ") + (holds.length > 10 ? " …" : "") : "") +
    "\n*Open now:* " + open + " lots to inspect, " + onHold.length + " on hold, " + reoff + " waiting for reoffer inspection" +
    (onHold.length ? "\nOn hold: " + onHold.slice(0, 10).join(", ") + (onHold.length > 10 ? " …" : "") : "") +
    (Object.keys(bomPend).length ? "\nBOM verification pending: " + Object.keys(bomPend).map(function(x){ return nClean_(x, 60); }).join(", ") : "") +
    "\n*Quality:* " + dOpen + " open defects, " + cOpen + " open CAPA" + (cAppr ? ", " + cAppr + " waiting for approval" : "");
  postChat_(cfg, t + nFoot_(cfg, ""), "summary-" + today.slice(0, 7));
  return {ok:true};
}
function setSummaryTrigger_(hour){
  ScriptApp.getProjectTriggers().forEach(function(t){ if(t.getHandlerFunction() === "sendDailySummary") ScriptApp.deleteTrigger(t); });
  if(hour == null) return false;
  ScriptApp.newTrigger("sendDailySummary").timeBased().everyDays(1).atHour(hour).nearMinute(0).inTimezone(Session.getScriptTimeZone()).create();
  return true;
}
/** Run once from the editor so Google asks for the permissions to post to Chat and to schedule the summary. */
function authorizeNotifications(){
  UrlFetchApp.getRequest("https://chat.googleapis.com/");
  var n = ScriptApp.getProjectTriggers().length;
  var cfg = notifySettings_();
  if(cfg.hour != null) setSummaryTrigger_(cfg.hour);
  console.log("Notifications authorized. Daily summary " + (cfg.hour != null ? "at " + cfg.hour + ":00" : "off") + ". Triggers before: " + n);
}

/* admin actions */
function getNotify(){
  var cfg = notifySettings_();
  var hasTrig = false;
  try{ hasTrig = ScriptApp.getProjectTriggers().some(function(t){ return t.getHandlerFunction() === "sendDailySummary"; }); }catch(e){}
  return {ok:true, hasWebhook: okWebhook_(cfg.webhook), webhookTail: cfg.webhook ? cfg.webhook.slice(-6) : "", active: cfg.active,
          events: cfg.events, hour: cfg.hour, portal: cfg.portal, summaryScheduled: hasTrig, catalog: NOTIFY_EVENTS};
}
function saveNotify(d){
  var hook = String(d.webhook || "").trim();
  if(hook && !okWebhook_(hook)) return {ok:false, error:"That is not a Google Chat webhook. It starts with https://chat.googleapis.com/v1/spaces/ and contains key= and token=."};
  var all = NOTIFY_EVENTS.map(function(e){ return e[0]; });
  var ev = (Array.isArray(d.events) ? d.events : []).filter(function(x){ return all.indexOf(x) > -1; });
  var h = d.hour === "" || d.hour == null ? "" : Number(d.hour);
  if(h !== "" && !(h >= 0 && h <= 23 && Math.floor(h) === h)) return {ok:false, error:"Summary hour must be 0 to 23, or blank for no summary."};
  var portal = String(d.portal || "").trim();
  if(portal && !/^https:\/\/[^\s<>|]+$/.test(portal)) return {ok:false, error:"Portal link must start with https://"};
  var sh = notifySheet_(), v = sh.getDataRange().getValues();
  var put = function(k, val){
    for(var i = 1; i < v.length; i++) if(String(v[i][0]).trim() === k){ sh.getRange(i + 1, 2).setNumberFormat("@").setValue(val); return; }
    sh.appendRow([k, val, ""]); v = sh.getDataRange().getValues();
  };
  if(hook) put("chat_webhook", hook);
  if(d.clearWebhook) put("chat_webhook", "");
  put("active", d.active ? "Yes" : "No");
  put("events", ev.length === all.length ? "all" : ev.join(", "));
  put("summary_hour", h === "" ? "" : String(h));
  put("portal_url", portal);
  CacheService.getScriptCache().remove("c_notify");
  var sched = null, warn = "";
  try{ sched = setSummaryTrigger_(h === "" ? null : h); }
  catch(e){ warn = "Saved, but the daily summary could not be scheduled yet: run authorizeNotifications once in the Apps Script editor."; }
  return {ok:true, summaryScheduled: sched, warning: warn};
}
function testNotify(d){
  var cfg = notifySettings_();
  if(!cfg.webhook) return {ok:false, error:"Save a Google Chat webhook first."};
  try{
    if(d && d.summary) return sendDailySummary();
    postChat_(cfg, "👋 *LUMIO QM notifications are working.*\nYou will get: " + NOTIFY_EVENTS.filter(function(e){ return cfg.events.indexOf(e[0]) > -1; }).map(function(e){ return e[1]; }).join("; ") +
              (cfg.hour != null ? "\nDaily summary at " + cfg.hour + ":00." : "") + nFoot_(cfg, d && d._session ? d._session.name : ""), "");
    return {ok:true};
  }catch(e){
    var msg = String(e && e.message || e);
    if(/permission|authoriz/i.test(msg)) return {ok:false, error:"The script needs your permission to post to Google Chat: open the Apps Script editor, run authorizeNotifications once and click Allow."};
    return {ok:false, error:msg};
  }
}

/* ═══════════════════════════════════════════════════════════════════════
   TEAM: who is online, live inspections, attendance and chat
   Every signed-in browser calls "ping" about every 30 s (every 2 min while its tab is hidden).
   Presence lives in the script cache (one key per user, gone after PRESENCE_TTL).
   Attendance: one row per user per day in the Attendance tab, flushed at most every ATT_FLUSH_MS.
   Chat: one row per message in the Chat tab; the newest CHAT_KEEP are also kept in the cache.
   Admins can read every conversation; the chat panel says so.
   ═══════════════════════════════════════════════════════════════════════ */
var PRESENCE_TTL  = 150;            // seconds a ping keeps someone online
var ATT_FLUSH_MS  = 5 * 60 * 1000;  // write attendance to the sheet at most this often per user
var ATT_GAP_MS    = 3 * 60 * 1000;  // longer gaps between pings do not count as active time
var CHAT_KEEP     = 300;
var CHAT_MAX_LEN  = 1000;
var ATT_HDR  = ["Date","Username","Name","First_Seen","Last_Seen","Active_Minutes"];
var CHAT_HDR = ["ID","Time","From","From_Name","To","Text"];

function teamTz_(){ return Session.getScriptTimeZone(); }
function teamDay_(d){ return Utilities.formatDate(d || new Date(), teamTz_(), "yyyy-MM-dd"); }
function teamClock_(ms){ return Utilities.formatDate(new Date(ms), teamTz_(), "HH:mm"); }
function teamUsers_(){
  var c = CacheService.getScriptCache(), hit = c.get("c_team_users");
  if(hit) return JSON.parse(hit);
  var v = getOrCreateSheet("Users", []).getDataRange().getValues(), out = [];
  for(var i = 1; i < v.length; i++){
    var u = String(v[i][0] || "").trim(); if(!u) continue;
    out.push({u: u, n: String(v[i][3] || u), role: String(v[i][2]).toLowerCase() === "admin" ? "admin" : "inspector"});
  }
  c.put("c_team_users", JSON.stringify(out), 600);
  return out;
}
function presenceKey_(u){ return "pr_" + sha256_(String(u).toLowerCase()).slice(0, 24); }
function readPresence_(){
  var users = teamUsers_(), keys = users.map(function(x){ return presenceKey_(x.u); });
  var got = keys.length ? CacheService.getScriptCache().getAll(keys) : {}, now = Date.now(), out = [];
  users.forEach(function(x, i){
    var raw = got[keys[i]]; if(!raw) return;
    var p = JSON.parse(raw); if(now - p.last > PRESENCE_TTL * 1000) return;
    p.ago = Math.round((now - p.last) / 1000); out.push(p);
  });
  out.sort(function(a, b){ return a.n.localeCompare(b.n); });
  return out;
}

/* attendance */
function attSheet_(){ return getOrCreateSheet("Attendance", ATT_HDR); }
function attFindRow_(sh, day, u){
  var last = sh.getLastRow(); if(last < 2) return 0;
  var from = Math.max(2, last - 400), v = sh.getRange(from, 1, last - from + 1, 2).getValues();
  for(var i = v.length - 1; i >= 0; i--){
    var d = v[i][0] instanceof Date ? teamDay_(v[i][0]) : String(v[i][0]);
    if(d === day && String(v[i][1]) === u) return from + i;
  }
  return 0;
}
function attTouch_(s, away){
  var c = CacheService.getScriptCache(), k = "att_" + presenceKey_(s.username), now = Date.now(), day = teamDay_();
  var a = null; try{ a = JSON.parse(c.get(k) || "null"); }catch(e){}
  if(!a || a.d !== day){
    a = {d: day, first: now, last: now, mins: 0, wrote: 0};
    // the cache may have been cleared during the day: keep what the sheet already has
    try{
      var sh = attSheet_(), r = attFindRow_(sh, day, s.username);
      if(r){ var v = sh.getRange(r, 1, 1, 6).getValues()[0];
        if(v[3] instanceof Date) a.first = v[3].getTime();
        a.mins = Number(v[5]) || 0; a.wrote = now; }
    }catch(e){}
  } else {
    var gap = now - a.last;
    if(!away && gap > 0 && gap <= ATT_GAP_MS) a.mins += gap / 60000;
    a.last = now;
  }
  if(now - a.wrote >= ATT_FLUSH_MS){
    var lock = LockService.getScriptLock();
    if(lock.tryLock(3000)){
      try{
        var sh2 = attSheet_(), row = attFindRow_(sh2, day, s.username);
        var vals = [day, s.username, s.name || s.username, new Date(a.first), new Date(a.last), Math.round(a.mins)];
        if(row) sh2.getRange(row, 1, 1, 6).setValues([vals]); else sh2.appendRow(vals);
        a.wrote = now;
      } finally { lock.releaseLock(); }
    }
  }
  c.put(k, JSON.stringify(a), 21600);
}

/* chat */
function chatSheet_(){ return getOrCreateSheet("Chat", CHAT_HDR); }
function chatRecent_(){
  var c = CacheService.getScriptCache(), hit = c.get("chat_recent");
  if(hit) return JSON.parse(hit);
  var sh = chatSheet_(), last = sh.getLastRow(), out = [];
  if(last >= 2){
    var from = Math.max(2, last - CHAT_KEEP + 1);
    sh.getRange(from, 1, last - from + 1, 6).getValues().forEach(function(r){
      if(r[0] === "" || r[0] == null) return;
      out.push({id: Number(r[0]), t: r[1] instanceof Date ? r[1].getTime() : Number(new Date(r[1])), f: String(r[2]), fn: String(r[3]), to: String(r[4]), x: String(r[5])});
    });
  }
  try{ c.put("chat_recent", JSON.stringify(out), 21600); }catch(e){}
  return out;
}
function chatMine_(m, me){ return m.to === "all" || m.to === me || m.f === me; }
function chatPeer_(m, me){ return m.to === "all" ? "all" : (m.f === me ? m.to : m.f); }
/* what each person has read: ChatRead tab (Username | Read_JSON), cached */
function chatReadSheet_(){ return getOrCreateSheet("ChatRead", ["Username","Read_JSON"]); }
function chatReadMap_(me){
  var c = CacheService.getScriptCache(), k = "cr_" + presenceKey_(me), hit = c.get(k);
  if(hit) return JSON.parse(hit);
  var map = {};
  try{ var v = chatReadSheet_().getDataRange().getValues();
    for(var i = 1; i < v.length; i++) if(String(v[i][0]) === me){ map = JSON.parse(String(v[i][1]) || "{}"); break; } }catch(e){}
  c.put(k, JSON.stringify(map), 21600);
  return map;
}
function chatUnread_(me, recent){
  var rd = chatReadMap_(me), out = {};
  recent.forEach(function(m){
    if(m.f === me || !chatMine_(m, me)) return;
    var p = chatPeer_(m, me); if(m.id > (Number(rd[p]) || 0)) out[p] = (out[p] || 0) + 1;
  });
  return out;
}

/* actions */
function ping(d){
  var s = d._session, me = s.username, c = CacheService.getScriptCache(), now = Date.now();
  if(d.gone){ c.remove(presenceKey_(me)); return {ok:true}; }
  var prev = null; try{ prev = JSON.parse(c.get(presenceKey_(me)) || "null"); }catch(e){}
  var lot = String(d.lot || "").slice(0, 120), batch = String(d.batch || "").slice(0, 80);
  var p = {u: me, n: s.name || me, role: s.role, page: String(d.page || "").slice(0, 40), batch: batch, lot: lot,
           filled: Math.max(0, Math.min(999, Number(d.filled) || 0)), total: Math.max(0, Math.min(999, Number(d.total) || 0)),
           away: !!d.away, last: now,
           since: prev && prev.lot === lot ? prev.since : now,
           on: prev && now - prev.last <= PRESENCE_TTL * 1000 ? prev.on : now};
  c.put(presenceKey_(me), JSON.stringify(p), 21600);
  try{ attTouch_(s, !!d.away); }catch(e){ console.error("attendance: " + e); }
  var recent = chatRecent_(), sinceId = Number(d.since) || 0;
  var msgs = recent.filter(function(m){ return m.id > sinceId && chatMine_(m, me); }).slice(-100);
  return {ok:true, now: now, online: readPresence_().map(function(x){
            return {u:x.u, n:x.n, role:x.role, page:x.page, batch:x.batch, lot:x.lot, filled:x.filled, total:x.total, away:x.away, ago:x.ago, since:x.since, on:x.on};
          }),
          people: teamUsers_().map(function(x){ return {u:x.u, n:x.n, role:x.role}; }),
          msgs: msgs, lastId: recent.length ? recent[recent.length - 1].id : 0, unread: chatUnread_(me, recent)};
}
function chatSend(d){
  var s = d._session, me = s.username;
  var text = String(d.text || "").replace(/\r/g, "").trim();
  if(!text) return {ok:false, error:"Type a message first."};
  if(text.length > CHAT_MAX_LEN) return {ok:false, error:"Messages are limited to " + CHAT_MAX_LEN + " characters."};
  var to = String(d.to || "").trim();
  if(to !== "all"){
    var who = teamUsers_().filter(function(x){ return x.u === to; })[0];
    if(!who) return {ok:false, error:"That person is not a portal user."};
    if(to === me) return {ok:false, error:"Choose someone else to message."};
  }
  if(!rateOk_("chat_" + presenceKey_(me), 20, 60)) return {ok:false, error:"Too many messages. Wait a moment."};
  var lock = LockService.getScriptLock(); lock.waitLock(10000);
  try{
    var sh = chatSheet_(), last = sh.getLastRow(), id = 1;
    if(last >= 2){ var prevId = Number(sh.getRange(last, 1).getValue()); id = (prevId || last - 1) + 1; }
    var now = new Date();
    sh.appendRow([id, now, me, safe_(s.name || me, 80), to, safe_(text, CHAT_MAX_LEN)]);
    var m = {id: id, t: now.getTime(), f: me, fn: s.name || me, to: to, x: String(safe_(text, CHAT_MAX_LEN))};
    var recent = chatRecent_(); recent.push(m); if(recent.length > CHAT_KEEP) recent = recent.slice(-CHAT_KEEP);
    try{ CacheService.getScriptCache().put("chat_recent", JSON.stringify(recent), 21600); }catch(e){ CacheService.getScriptCache().remove("chat_recent"); }
    return {ok:true, msg: m};
  } finally { lock.releaseLock(); }
}
function chatRead(d){
  var me = d._session.username, peer = String(d.peer || ""), id = Number(d.id) || 0;
  if(!peer || !id) return {ok:true};
  var rd = chatReadMap_(me);
  if(id > (Number(rd[peer]) || 0)){
    rd[peer] = id;
    CacheService.getScriptCache().put("cr_" + presenceKey_(me), JSON.stringify(rd), 21600);
    var lock = LockService.getScriptLock();
    if(lock.tryLock(5000)){
      try{
        var sh = chatReadSheet_(), v = sh.getDataRange().getValues(), row = 0;
        for(var i = 1; i < v.length; i++) if(String(v[i][0]) === me){ row = i + 1; break; }
        if(row) sh.getRange(row, 2).setValue(JSON.stringify(rd)); else sh.appendRow([me, JSON.stringify(rd)]);
      } finally { lock.releaseLock(); }
    }
  }
  return {ok:true};
}
function chatRows_(filter, limit){
  var sh = chatSheet_(), last = sh.getLastRow(), out = [];
  if(last < 2) return out;
  sh.getRange(2, 1, last - 1, 6).getValues().forEach(function(r){
    if(r[0] === "" || r[0] == null) return;
    var m = {id: Number(r[0]), t: r[1] instanceof Date ? r[1].getTime() : Number(new Date(r[1])), f: String(r[2]), fn: String(r[3]), to: String(r[4]), x: String(r[5])};
    if(filter(m)) out.push(m);
  });
  return limit ? out.slice(-limit) : out;
}
/** Older messages of one conversation (the panel gets new ones from ping). */
function chatHistory(d){
  var me = d._session.username, peer = String(d.peer || "");
  if(!peer) return {ok:false, error:"Choose a conversation."};
  var before = Number(d.before) || Infinity;
  var msgs = chatRows_(function(m){
    if(m.id >= before) return false;
    return peer === "all" ? m.to === "all" : ((m.f === me && m.to === peer) || (m.f === peer && m.to === me));
  }, 100);
  return {ok:true, msgs: msgs};
}
/* admin: conversations, one thread, attendance */
function teamChats(d){
  var a = String(d.a || ""), b = String(d.b || "");
  if(a){
    var msgs = chatRows_(function(m){
      if(a === "all") return m.to === "all";
      return (m.f === a && m.to === b) || (m.f === b && m.to === a);
    }, 500);
    return {ok:true, msgs: msgs};
  }
  var convs = {}, names = {};
  teamUsers_().forEach(function(x){ names[x.u] = x.n; });
  chatRows_(function(){ return true; }).forEach(function(m){
    var k = m.to === "all" ? "all" : [m.f, m.to].sort().join("|");
    var cv = convs[k] || (convs[k] = {a: m.to === "all" ? "all" : [m.f, m.to].sort()[0], b: m.to === "all" ? "" : [m.f, m.to].sort()[1], count: 0, last: 0, lastText: ""});
    cv.count++; if(m.t >= cv.last){ cv.last = m.t; cv.lastText = String(m.x).slice(0, 120); cv.lastFrom = m.fn; }
  });
  var list = Object.keys(convs).map(function(k){ var cv = convs[k]; cv.an = cv.a === "all" ? "Everyone" : (names[cv.a] || cv.a); cv.bn = cv.b ? (names[cv.b] || cv.b) : ""; return cv; });
  list.sort(function(x, y){ return y.last - x.last; });
  return {ok:true, conversations: list};
}
function teamAttendance(d){
  var from = String(d.from || ""), to = String(d.to || "");
  if(!/^\d{4}-\d{2}-\d{2}$/.test(from) || !/^\d{4}-\d{2}-\d{2}$/.test(to)) return {ok:false, error:"Choose a date range."};
  var rows = [];
  var v = attSheet_().getDataRange().getValues();
  for(var i = 1; i < v.length; i++){
    var day = v[i][0] instanceof Date ? teamDay_(v[i][0]) : String(v[i][0]);
    if(day < from || day > to) continue;
    rows.push({day: day, u: String(v[i][1]), n: String(v[i][2]),
               first: v[i][3] instanceof Date ? teamClock_(v[i][3].getTime()) : String(v[i][3]),
               last:  v[i][4] instanceof Date ? teamClock_(v[i][4].getTime()) : String(v[i][4]),
               mins: Number(v[i][5]) || 0, lots: 0, samples: 0});
  }
  // lots submitted per person per day, from the lot history
  var hs = getSpreadsheet().getSheetByName("LotHistory"), lotsBy = {};
  if(hs){ hs.getDataRange().getValues().slice(1).forEach(function(r){
    if(!(r[0] instanceof Date)) return;
    var day = teamDay_(r[0]); if(day < from || day > to) return;
    if(["Passed","Hold","Failed"].indexOf(String(r[4])) < 0) return;
    var k = day + "|" + String(r[6]); lotsBy[k] = (lotsBy[k] || 0) + 1;
  }); }
  rows.forEach(function(r){ r.lots = lotsBy[r.day + "|" + r.n] || 0; });
  rows.sort(function(x, y){ return x.day < y.day ? 1 : x.day > y.day ? -1 : x.n.localeCompare(y.n); });
  return {ok:true, rows: rows, online: readPresence_()};
}

/* ═══════════════════════════════════════════════════════════════════════
   RISK BATCHES: 100% rescreening
   A risk group joins one or more batches whose units are mixed (e.g. SDMC repaired units of two
   batches together). Sampling stops for those batches. SDMC offers repaired units in tranches;
   OBA inspects every offered unit (same checkpoints and black dot rules as sampling) and the result
   is recorded against the unit. Units passed by OBA are released; failed units go back to SDMC
   and can be offered again. Released = units passed, up to the group's total quantity.
   Tabs: RiskGroups, RiskOffers, RiskUnits, RiskLog.  Batches column V (RiskGroup) marks the batches.
   ═══════════════════════════════════════════════════════════════════════ */
var COL_RISK = 22;
var RG_HDR = ["ID","Name","Batches","Model","Total_Qty","Status","Created","Created_By","Note"];
var RO_HDR = ["ID","Group","Time","Units","Offered_By","Note","Status","Closed","Closed_By"];
var RU_HDR = ["Offer","Group","Serial","Result","Aesthetic","General","Functional","Screen","Black_Dot","Remark","Inspector","Time","BD_Input","Edits",
              "SDMC_Pre_BlackDot","SDMC_Pre_WhiteSpot","SDMC_Pre_Other","SDMC_Pre_Result","SDMC_Post_BlackDot","SDMC_Post_WhiteSpot","SDMC_Post_Other","SDMC_Repairs","SDMC_Final"];
var RU_SDMC = ["preBD","preWS","preOther","preResult","postBD","postWS","postOther","repairs","final"];
var RL_HDR = ["Time","Group","Offer","Serial","Event","Details","By"];
function riskSheets_(){
  var u = getOrCreateSheet("RiskUnits", RU_HDR);
  if(u.getMaxColumns() < RU_HDR.length) u.insertColumnsAfter(u.getMaxColumns(), RU_HDR.length - u.getMaxColumns());
  if(String(u.getRange(1, RU_HDR.length).getValue()) !== RU_HDR[RU_HDR.length - 1]) u.getRange(1, 1, 1, RU_HDR.length).setValues([RU_HDR]);
  return {g: getOrCreateSheet("RiskGroups", RG_HDR), o: getOrCreateSheet("RiskOffers", RO_HDR), u: u, l: getOrCreateSheet("RiskLog", RL_HDR)};
}
function riskLog_(sh, group, offer, serial, ev, det, by){ sh.l.appendRow([new Date(), group, offer, serial ? "'" + serial : "", ev, safe_(det, 1000), by]); }
function riskRows_(sh, hdr){ var v = sh.getDataRange().getValues(); return v.slice(1).filter(function(r){ return String(r[0]).trim() !== ""; }); }
function riskGroupsAll_(sh){
  return riskRows_(sh.g).map(function(r){ return {id:String(r[0]), name:String(r[1]), batches:String(r[2]).split(/\s*,\s*/).filter(String), model:String(r[3]),
    total:Number(r[4])||0, status:String(r[5]||"Open"), created:r[6] instanceof Date ? r[6].getTime() : null, by:String(r[7]), note:String(r[8]||"")}; });
}
function riskOffersAll_(sh){
  return riskRows_(sh.o).map(function(r){ return {id:String(r[0]), group:String(r[1]), time:r[2] instanceof Date ? r[2].getTime() : null, units:Number(r[3])||0,
    by:String(r[4]), note:String(r[5]||""), status:String(r[6]||"Open"), closed:r[7] instanceof Date ? r[7].getTime() : null, closedBy:String(r[8]||"")}; });
}
function riskSdmcOf_(r){
  var o = {}, any = false;
  RU_SDMC.forEach(function(k, i){ var x = r[14 + i]; o[k] = x === undefined || x === null ? "" : String(x).trim(); if(o[k] !== "") any = true; });
  return any ? o : null;
}
function riskSdmcRow_(x){
  x = x || {};
  return RU_SDMC.map(function(k){ return safe_(String(x[k] == null ? "" : x[k]).trim(), 80); });
}
function riskUnitsAll_(sh){
  var v = sh.u.getDataRange().getValues(), out = [];
  for(var i = 1; i < v.length; i++){ var r = v[i]; if(String(r[0]).trim() === "") continue;
    out.push({row:i+1, offer:String(r[0]), group:String(r[1]), serial:String(r[2]).replace(/^'/, ""), result:String(r[3]||"Pending"),
      aes:String(r[4]||""), general:String(r[5]||""), func:String(r[6]||""), screen:String(r[7]||""), bd:String(r[8]||""), remark:String(r[9]||""),
      by:String(r[10]||""), time:r[11] instanceof Date ? r[11].getTime() : null, edits:Number(r[13])||0,
      sdmc: riskSdmcOf_(r)}); }
  return out;
}
/* per group: latest result per serial decides */
function riskStats_(g, offers, units){
  var latest = {}, offerOrder = {};
  offers.forEach(function(o, i){ offerOrder[o.id] = i; });
  units.filter(function(u){ return u.group === g.id; }).forEach(function(u){
    var p = latest[u.serial]; if(!p || offerOrder[u.offer] >= offerOrder[p.offer]) latest[u.serial] = u; });
  var s = {offered:0, passed:0, failed:0, pending:0, offers:0, openOffers:0};
  Object.keys(latest).forEach(function(k){ var u = latest[k]; if(u.result === "Pass") s.passed++; else if(u.result === "Fail") s.failed++; else s.pending++; });
  s.offered = units.filter(function(u){ return u.group === g.id; }).length;
  offers.forEach(function(o){ if(o.group === g.id){ s.offers++; if(o.status === "Open") s.openOffers++; } });
  s.remaining = Math.max(0, g.total - s.passed);
  s.latest = latest;
  return s;
}
function riskGroupOf_(batchRow){ return String(batchRow[COL_RISK-1] || "").trim(); }
function riskBlock_(bRow){
  var rg = riskGroupOf_(bRow);
  return rg ? "This is a risk batch under 100% rescreening (" + rg + "). Inspect its units on the Rescreening page; lot sampling is stopped." : "";
}
function riskMonths_(batches){
  var v = getOrCreateSheet("Batches", []).getDataRange().getValues(), m = {};
  for(var i = 1; i < v.length; i++) if(batches.indexOf(String(v[i][0])) > -1){ [v[i][12], v[i][14]].map(mmyy_).forEach(function(x){ if(x) m[x] = 1; }); }
  return Object.keys(m);
}

/* actions */
function riskList(d){
  var sh = riskSheets_(), groups = riskGroupsAll_(sh), offers = riskOffersAll_(sh), units = riskUnitsAll_(sh);
  return {ok:true, groups: groups.map(function(g){ var s = riskStats_(g, offers, units); delete s.latest; g.stats = s; return g; }),
          offers: offers.map(function(o){ var us = units.filter(function(u){ return u.offer === o.id; });
            o.passed = us.filter(function(u){ return u.result === "Pass"; }).length; o.failed = us.filter(function(u){ return u.result === "Fail"; }).length;
            o.pending = us.length - o.passed - o.failed; return o; })};
}
function riskCreateGroup(d){ var lk = LockService.getScriptLock(); lk.waitLock(20000); try{ return riskCreateGroupLocked_(d); } finally { lk.releaseLock(); } }
function riskCreateGroupLocked_(d){
  var names = (Array.isArray(d.batches) ? d.batches : []).map(String).filter(String);
  if(!names.length) return {ok:false, error:"Choose the batches to put under 100% rescreening."};
  var bsh = getOrCreateSheet("Batches", []); ensureStageHeaders_(bsh);
  if(bsh.getRange(1, COL_RISK).getValue() === "") bsh.getRange(1, COL_RISK).setValue("RiskGroup");
  var v = bsh.getDataRange().getValues(), total = 0, model = "", seen = {};
  for(var i = 1; i < v.length; i++){
    var b = String(v[i][0]); if(names.indexOf(b) < 0) continue;
    if(riskGroupOf_(v[i])) return {ok:false, error:b + " is already in " + riskGroupOf_(v[i]) + "."};
    if(!seen[b]){ seen[b] = 1; total += Number(v[i][9]) || 0; }
    var m = String(v[i][11]); if(model && m !== model) return {ok:false, error:"All batches must be the same model (" + model + " and " + m + ")."}; model = m;
  }
  var missing = names.filter(function(n){ return !seen[n]; });
  if(missing.length) return {ok:false, error:"Batch not found: " + missing.join(", ")};
  var sh = riskSheets_(), groups = riskGroupsAll_(sh);
  var id = "RG-" + ("000" + (groups.length + 1)).slice(-4);
  var name = String(d.name || "").trim() || (model + " rescreening (" + names.join(" + ") + ")");
  var released = 0;   // units already released through sampling stay released
  for(var k = 1; k < v.length; k++) if(names.indexOf(String(v[k][0])) > -1) released += Number(v[k][13]) || 0;
  var qty = Math.max(0, total - released);
  sh.g.appendRow([id, safe_(name, 120), names.join(", "), model, qty, "Open", new Date(), d._session.name, safe_(String(d.note || ""), 500)]);
  for(var j = 1; j < v.length; j++) if(names.indexOf(String(v[j][0])) > -1) bsh.getRange(j + 1, COL_RISK).setValue(id);
  riskLog_(sh, id, "", "", "Created", names.join(" + ") + ": " + qty + " units to rescreen 100%" + (released ? " (" + released + " already released by sampling)" : "") + (d.note ? ". " + d.note : ""), d._session.name);
  return {ok:true, id:id, total:qty};
}
function riskOffer(d){ var lk = LockService.getScriptLock(); lk.waitLock(20000); try{ return riskOfferLocked_(d); } finally { lk.releaseLock(); } }
function riskOfferLocked_(d){
  var sh = riskSheets_(), g = riskGroupsAll_(sh).filter(function(x){ return x.id === String(d.group); })[0];
  if(!g) return {ok:false, error:"Risk group not found."};
  if(g.status !== "Open") return {ok:false, error:g.id + " is closed."};
  var spec = findModel_(g.model); if(!spec) return {ok:false, error:"Model " + g.model + " is not in Models."};
  var months = riskMonths_(g.batches);
  var sdmc = {};
  if(Array.isArray(d.rows) && d.rows.length){
    d.rows.forEach(function(x){ var sn = normSerial_(x && x.serial); if(sn) sdmc[sn] = x; });
    d.serials = Object.keys(sdmc);
  }
  var raw = (Array.isArray(d.serials) ? d.serials : String(d.serials || "").split(/[\s,;]+/)).map(normSerial_).filter(String);
  if(!raw.length) return {ok:false, error:"Paste or scan the serial numbers offered."};
  var notPass = raw.filter(function(sn){ return sdmc[sn] && sdmc[sn].final && !/^pass/i.test(String(sdmc[sn].final).trim()); });
  if(notPass.length) return {ok:false, error:notPass.length + " unit(s) are not SDMC Pass (e.g. " + notPass[0] + "). Offer only units SDMC passed."};
  var dup = {}, list = [];
  for(var i = 0; i < raw.length; i++){
    var se = serialFormatError_(raw[i], spec.code, months);
    if(se) return {ok:false, error:raw[i] + ": " + se};
    if(dup[raw[i]]) return {ok:false, error:raw[i] + " is in the list twice."};
    dup[raw[i]] = 1; list.push(raw[i]);
  }
  var offers = riskOffersAll_(sh), units = riskUnitsAll_(sh), st = riskStats_(g, offers, units);
  var bad = list.filter(function(s){ var u = st.latest[s]; return u && u.result !== "Fail"; });
  if(bad.length){ var u0 = st.latest[bad[0]]; return {ok:false, error:bad.length + " serial(s) already " + (u0.result === "Pass" ? "passed" : "waiting for inspection") + ", e.g. " + bad[0] + " (" + u0.offer + "). Remove them and offer again."}; }
  if(st.passed + st.pending + list.length > g.total) return {ok:false, error:"This offer would take the group past its " + g.total + " units (" + st.passed + " passed, " + st.pending + " waiting). Check the list."};
  var re = list.filter(function(s){ return st.latest[s]; }).length;
  var id = "RO-" + ("000" + (offers.length + 1)).slice(-4), now = new Date();
  sh.o.appendRow([id, g.id, now, list.length, d._session.name, safe_(String(d.note || ""), 500), "Open", "", ""]);
  sh.u.getRange(sh.u.getLastRow() + 1, 1, list.length, RU_HDR.length).setValues(list.map(function(s){ return [id, g.id, "'" + s, "Pending", "", "", "", "", "", "", "", "", "", 0].concat(riskSdmcRow_(sdmc[s])); }));
  riskLog_(sh, g.id, id, "", "Offered", list.length + " units offered" + (re ? " (" + re + " offered again after an earlier fail)" : "") + (d.note ? ". " + d.note : ""), d._session.name);
  return {ok:true, id:id, units:list.length, reoffered:re, group:g.id, groupName:g.name};
}
function riskUnits(d){
  var sh = riskSheets_(), oid = String(d.offer || "");
  var o = riskOffersAll_(sh).filter(function(x){ return x.id === oid; })[0];
  if(!o) return {ok:false, error:"Offer not found."};
  var g = riskGroupsAll_(sh).filter(function(x){ return x.id === o.group; })[0];
  var spec = findModel_(g.model) || {};
  return {ok:true, offer:o, group:g, spec:{name:spec.name, maxD:spec.maxD, smallD:spec.smallD, maxN:spec.maxN, minDS:spec.minDS, nA:spec.nA, nB:spec.nB, nAB:spec.nAB},
          units: riskUnitsAll_(sh).filter(function(u){ return u.offer === oid; }).map(function(u){ delete u.row; return u; })};
}
function riskInspect(d){ var lk = LockService.getScriptLock(); lk.waitLock(20000); try{ return riskInspectLocked_(d); } finally { lk.releaseLock(); } }
function riskInspectLocked_(d){
  var sh = riskSheets_(), oid = String(d.offer || ""), serial = normSerial_(d.serial);
  var o = riskOffersAll_(sh).filter(function(x){ return x.id === oid; })[0];
  if(!o) return {ok:false, error:"Offer not found."};
  if(o.status !== "Open") return {ok:false, error:oid + " is closed. Its results can no longer change."};
  var u = riskUnitsAll_(sh).filter(function(x){ return x.offer === oid && x.serial === serial; })[0];
  if(!u) return {ok:false, error:serial + " is not in " + oid + "."};
  var g = riskGroupsAll_(sh).filter(function(x){ return x.id === o.group; })[0];
  var spec = findModel_(g.model); if(!spec) return {ok:false, error:"Model " + g.model + " is not in Models."};
  var pf = function(v){ return String(v) === "Fail" ? "Fail" : "Pass"; };
  var unit = {aes:pf(d.aes), general:pf(d.general), func:pf(d.func), screen:pf(d.screen), bdIn:d.bdIn || {noDot:true}};
  var j = judgeSample_(unit, spec);
  if(j.incomplete) return {ok:false, error:"Black dot entry is not complete: " + j.reason};
  var remark = safe_(String(d.remark || "").trim(), 300);
  if(j.result === "Fail" && !remark) return {ok:false, error:"Write what failed in the note before saving a failed unit."};
  var edit = u.result !== "Pending";
  var who = d._session.name, now = new Date();
  sh.u.getRange(u.row, 4, 1, 11).setValues([[j.result, unit.aes, unit.general, unit.func, unit.screen, j.bdText, remark, who, now, JSON.stringify(unit.bdIn).slice(0, 300), u.edits + (edit ? 1 : 0)]]);
  if(edit) riskLog_(sh, g.id, oid, serial, "Changed", u.result + " → " + j.result + (remark ? ": " + remark : ""), who);
  else if(j.result === "Fail") riskLog_(sh, g.id, oid, serial, "Fail", remark + (j.bdText ? " · " + j.bdText : ""), who);
  return {ok:true, serial:serial, result:j.result, bd:j.bdText, remark:remark, by:who, time:now.getTime(), edited:edit};
}
function riskCloseOffer(d){ var lk = LockService.getScriptLock(); lk.waitLock(20000); try{ return riskCloseOfferLocked_(d); } finally { lk.releaseLock(); } }
function riskCloseOfferLocked_(d){
  var sh = riskSheets_(), oid = String(d.offer || "");
  var oi = riskOffersAll_(sh).map(function(x){ return x.id; }).indexOf(oid);
  if(oi < 0) return {ok:false, error:"Offer not found."};
  var o = riskOffersAll_(sh)[oi];
  if(o.status !== "Open") return {ok:false, error:oid + " is already closed."};
  var us = riskUnitsAll_(sh).filter(function(u){ return u.offer === oid; });
  var pend = us.filter(function(u){ return u.result === "Pending"; }).length;
  if(pend) return {ok:false, error:pend + " unit(s) still waiting for inspection."};
  var passed = us.filter(function(u){ return u.result === "Pass"; }).length, failed = us.length - passed;
  sh.o.getRange(oi + 2, 7, 1, 3).setValues([["Closed", new Date(), d._session.name]]);
  var g = riskGroupsAll_(sh).filter(function(x){ return x.id === o.group; })[0];
  var st = riskStats_(g, riskOffersAll_(sh), riskUnitsAll_(sh));
  riskLog_(sh, g.id, oid, "", "Closed", us.length + " inspected: " + passed + " passed (released), " + failed + " failed. Group: " + st.passed + " of " + g.total + " released, " + st.remaining + " remaining.", d._session.name);
  return {ok:true, id:oid, group:g.id, groupName:g.name, units:us.length, passed:passed, failed:failed,
          failedSerials: us.filter(function(u){ return u.result === "Fail"; }).map(function(u){ return u.serial + (u.remark ? " (" + u.remark + ")" : ""); }),
          released:st.passed, total:g.total, remaining:st.remaining};
}
/** Everything known about one serial: OBA sampling records, its batch's holds, SDMC rework data and every rescreening result. */
function riskUnitHistory(d){
  var serial = normSerial_(d.serial);
  if(!serial) return {ok:false, error:"Enter a serial number."};
  var sh = riskSheets_(), groups = riskGroupsAll_(sh), offers = riskOffersAll_(sh), times = {};
  offers.forEach(function(o){ times[o.id] = o.time; });
  var rescreen = riskUnitsAll_(sh).filter(function(u){ return u.serial === serial; })
    .map(function(u){ delete u.row; u.offerTime = times[u.offer]; return u; });
  var g = rescreen.length ? groups.filter(function(x){ return x.id === rescreen[rescreen.length - 1].group; })[0] : null;
  // OBA sampling records of this serial (Master)
  var sampling = [], m = getOrCreateSheet("Master", []).getDataRange().getValues();
  for(var i = 1; i < m.length; i++){
    if(normSerial_(m[i][4]) !== serial) continue;
    sampling.push({t: m[i][0] instanceof Date ? m[i][0].getTime() : String(m[i][0]), by:String(m[i][1]), batch:String(m[i][2]), lot:String(m[i][3]),
      aes:String(m[i][5]), general:String(m[i][6]), func:String(m[i][7]), screen:String(m[i][8]), bd:String(m[i][9]), remark:String(m[i][10]),
      result:String(m[i][11]), lotResult:String(m[i][12]), round:Number(m[i][19]) || 1});
  }
  // holds and passes of the group's batches (or of the sampled batch)
  var batchesOf = g ? g.batches : sampling.map(function(x){ return x.batch; });
  var events = [], lh = getSpreadsheet().getSheetByName("LotHistory");
  if(lh) lh.getDataRange().getValues().slice(1).forEach(function(r){
    if(batchesOf.indexOf(String(r[1])) < 0) return;
    var ev = String(r[4]); if(["Hold","Passed","Reoffered","Corrected"].indexOf(ev) < 0) return;
    events.push({t: r[0] instanceof Date ? r[0].getTime() : null, batch:String(r[1]), lot:String(r[2]), ev:ev, det:String(r[5]), by:String(r[6])});
  });
  var model = g ? g.model : "", spec = model ? findModel_(model) : null;
  return {ok:true, serial:serial, group:g, model:model, prod: serial.length === 15 ? serial.substring(4, 6) + "/20" + serial.substring(6, 8) : "",
          spec: spec ? {maxD:spec.maxD, maxN:spec.maxN, minDS:spec.minDS} : null,
          sampling:sampling, events:events.slice(-12), rescreen:rescreen};
}
function riskLogFor(d){
  var sh = riskSheets_(), gid = String(d.group || "");
  var v = sh.l.getDataRange().getValues().slice(1).filter(function(r){ return String(r[1]) === gid; });
  return {ok:true, log: v.slice(-300).reverse().map(function(r){ return {t:r[0] instanceof Date ? r[0].getTime() : null, offer:String(r[2]), serial:String(r[3]).replace(/^'/, ""), ev:String(r[4]), det:String(r[5]), by:String(r[6])}; })};
}
function riskExport(d){
  var sh = riskSheets_(), gid = String(d.group || "");
  var g = riskGroupsAll_(sh).filter(function(x){ return x.id === gid; })[0]; if(!g) return {ok:false, error:"Risk group not found."};
  var offers = riskOffersAll_(sh), times = {}; offers.forEach(function(o){ times[o.id] = o.time; });
  return {ok:true, group:g, units: riskUnitsAll_(sh).filter(function(u){ return u.group === gid; }).map(function(u){ delete u.row; u.offerTime = times[u.offer]; return u; })};
}
