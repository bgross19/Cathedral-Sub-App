// ============================================================================
// CORE.GS — Web App Entrypoint, Auth & Permissions, Period Helpers & Audit Log
// ============================================================================

var AUTH_TOKEN_PREFIX = "auth1|";
var DEFAULT_AUTH_TOKEN_TTL_MS = 30 * 24 * 60 * 60 * 1000; // 30 days
var _cachedAuthTokenSecret = null;
var PRIVILEGED_SSO_ROLES = {
  "admin": true,
  "hr": true,
  "sub coordinator": true,
  "principal": true
};
var LOGIN_OTP_COOLDOWN_MS = 60 * 1000;        // 60 seconds between sends per email
var LOGIN_OTP_MAX_PER_HOUR = 5;               // max 5 OTP emails per rolling hour per email
var LOGIN_OTP_WINDOW_MS = 60 * 60 * 1000;     // 1 hour
var PRIVILEGED_SSO_ERROR_MSG = "Access Denied: Admin, HR, Sub Coordinator, and Principal accounts must sign in using Google Workspace SSO.";

function isPrivilegedSsoRole_(role) {
  return Boolean(PRIVILEGED_SSO_ROLES[String(role || "").trim().toLowerCase()]);
}

/**
 * Returns true if the current request is authenticated via a native Google Workspace SSO session.
 */
function isGoogleSsoSessionActive() {
  try {
    var sessionEmail = Session.getActiveUser().getEmail();
    return Boolean(sessionEmail && typeof sessionEmail === 'string' && sessionEmail.indexOf('@') > 0);
  } catch (e) {
    return false;
  }
}

/**
 * Retrieves or initializes the server-side HMAC secret used to sign manual-login session tokens.
 */
function getAuthTokenSecret_() {
  if (_cachedAuthTokenSecret) return _cachedAuthTokenSecret;
  try {
    if (typeof PropertiesService !== 'undefined' && PropertiesService && typeof PropertiesService.getScriptProperties === 'function') {
      var props = PropertiesService.getScriptProperties();
      var secret = props.getProperty("AUTH_TOKEN_SECRET");
      if (!secret) {
        var u1 = (typeof Utilities !== 'undefined' && Utilities && typeof Utilities.getUuid === 'function') ? Utilities.getUuid() : String(Date.now());
        var u2 = (typeof Utilities !== 'undefined' && Utilities && typeof Utilities.getUuid === 'function') ? Utilities.getUuid() : String(Math.random());
        secret = u1 + "-" + u2;
        props.setProperty("AUTH_TOKEN_SECRET", secret);
      }
      _cachedAuthTokenSecret = secret;
      return secret;
    }
  } catch (e) {
    // Fallback if PropertiesService is unavailable (e.g. local unit test harness)
  }
  _cachedAuthTokenSecret = "cathedral-sub-app-fallback-hmac-secret-v1";
  return _cachedAuthTokenSecret;
}

/**
 * Computes a lowercase hex HMAC-SHA256 signature for payloadStr using secret.
 */
function computeHmacHex_(payloadStr, secret) {
  var str = String(payloadStr || "");
  var key = String(secret || "");
  if (typeof Utilities !== 'undefined' && Utilities && typeof Utilities.computeHmacSha256Signature === 'function') {
    var bytes = Utilities.computeHmacSha256Signature(str, key);
    var hex = [];
    for (var i = 0; i < bytes.length; i++) {
      var b = bytes[i];
      if (b < 0) b += 256;
      var h = b.toString(16);
      hex.push(h.length === 1 ? "0" + h : h);
    }
    return hex.join("");
  }
  // Deterministic fallback hash for local test environments where computeHmacSha256Signature is not mocked
  var h1 = 0xdeadbeef ^ key.length;
  var h2 = 0x41c6ce57 ^ str.length;
  var combined = key + "|" + str + "|" + key;
  for (var j = 0; j < combined.length; j++) {
    var ch = combined.charCodeAt(j);
    h1 = Math.imul(h1 ^ ch, 2654435761);
    h2 = Math.imul(h2 ^ ch, 1597334677);
  }
  h1 = Math.imul(h1 ^ (h1 >>> 16), 2246822507) ^ Math.imul(h2 ^ (h2 >>> 13), 3266489909);
  h2 = Math.imul(h2 ^ (h2 >>> 16), 2246822507) ^ Math.imul(h1 ^ (h1 >>> 13), 3266489909);
  var p1 = (h1 >>> 0).toString(16);
  var p2 = (h2 >>> 0).toString(16);
  while (p1.length < 8) p1 = "0" + p1;
  while (p2.length < 8) p2 = "0" + p2;
  return p1 + p2 + p1 + p2 + p1 + p2 + p1 + p2;
}

/**
 * Creates a cryptographically signed session token ("auth1|<email>|<expiresAt>|<sig>")
 * after a manual-login user verifies their 6-digit email code.
 */
function createSignedAuthToken_(email, ttlMs) {
  var cleanEmail = String(email || "").trim().toLowerCase();
  if (!cleanEmail || cleanEmail.indexOf("@") <= 0) return "";
  var duration = (typeof ttlMs === 'number' && !isNaN(ttlMs)) ? ttlMs : DEFAULT_AUTH_TOKEN_TTL_MS;
  var expiresAt = Date.now() + duration;
  var payloadStr = cleanEmail + "|" + String(expiresAt);
  var sigHex = computeHmacHex_(payloadStr, getAuthTokenSecret_());
  return AUTH_TOKEN_PREFIX + payloadStr + "|" + sigHex;
}

/**
 * Verifies a signed session token and returns the lowercase email if valid and unexpired, or "" otherwise.
 */
function verifySignedAuthToken_(tokenStr) {
  if (!tokenStr || typeof tokenStr !== 'string') return "";
  var trimmed = tokenStr.trim();
  if (trimmed.indexOf(AUTH_TOKEN_PREFIX) !== 0) return "";
  var parts = trimmed.split("|");
  if (parts.length !== 4) return "";
  var email = String(parts[1] || "").trim().toLowerCase();
  var expiresAt = parseInt(parts[2], 10);
  var providedSig = String(parts[3] || "").trim().toLowerCase();
  if (!email || email.indexOf("@") <= 0 || isNaN(expiresAt) || !providedSig) return "";
  if (Date.now() > expiresAt) return "";
  var payloadStr = email + "|" + String(expiresAt);
  var expectedSig = computeHmacHex_(payloadStr, getAuthTokenSecret_()).toLowerCase();
  if (providedSig.length !== expectedSig.length) return "";
  var diff = 0;
  for (var i = 0; i < expectedSig.length; i++) {
    diff |= (providedSig.charCodeAt(i) ^ expectedSig.charCodeAt(i));
  }
  return diff === 0 ? email : "";
}

function getActiveUserEmail(clientEmail) {
  try {
    var sessionEmail = Session.getActiveUser().getEmail();
    if (sessionEmail && typeof sessionEmail === 'string' && sessionEmail.indexOf('@') > 0) {
      return sessionEmail.trim().toLowerCase();
    }
  } catch(e) {
    // Session unavailable or restricted; check signed clientEmail token below
  }
  if (clientEmail && typeof clientEmail === 'string') {
    var trimmed = clientEmail.trim();
    if (trimmed.indexOf(AUTH_TOKEN_PREFIX) === 0) {
      return verifySignedAuthToken_(trimmed);
    }
  }
  return "";
}


/**
 * Helper to normalize a period string.
 */
function parsePeriod(period) {
  var p = String(period === undefined || period === null ? '' : period).replace(/^'+/, '').toLowerCase().trim();
  if (p === 'a' || p === 'advisory') return '10';
  return p;
}

/**
 * Parses a Date object or date string into a valid local Date object.
 * When given an ISO "YYYY-MM-DD" string, constructs local noon (12:00:00)
 * rather than UTC midnight (`new Date("YYYY-MM-DD")`), preventing a -1 day
 * timezone shift in America/Indiana/Indianapolis (UTC-5 / UTC-4).
 */
function parseLocalDateSafe(dateRaw) {
  if (dateRaw instanceof Date) {
    return new Date(dateRaw.getTime());
  }
  var str = String(dateRaw === undefined || dateRaw === null ? "" : dateRaw).trim();
  if (!str) return new Date(NaN);
  var isoMatch = str.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (isoMatch) {
    return new Date(parseInt(isoMatch[1], 10), parseInt(isoMatch[2], 10) - 1, parseInt(isoMatch[3], 10), 12, 0, 0, 0);
  }
  return new Date(str);
}

/**
 * Helper to format a single period value ('10' -> 'Advisory') for user-facing display/emails.
 */
function formatPeriodDisplay(period) {
  var p = parsePeriod(period);
  if (p === '10') return 'Advisory';
  return String(period === undefined || period === null ? '' : period).replace(/^'+/, '').trim();
}

/**
 * Helper to format a single period with "Period " prefix (or "Advisory" for 10) for email subjects/lists.
 */
function formatPeriodLabelDisplay(period) {
  var p = parsePeriod(period);
  if (p === '10') return 'Advisory';
  return 'Period ' + String(period === undefined || period === null ? '' : period).replace(/^'+/, '').trim();
}

/**
 * Normalizes a raw `Periods` cell value (which may have a leading apostrophe `'1, 2, 3`,
 * a 4-digit year artifact like `"5, 6, 2008"`, or even a legacy `Date` object if Google Sheets
 * previously coerced `"1, 2, 3"` into `Jan 2, 2003`) into a clean comma-separated string.
 */
function normalizePeriodsListValue(rawVal) {
  if (rawVal === undefined || rawVal === null || rawVal === "") return "";
  if (rawVal instanceof Date && !isNaN(rawVal.getTime())) {
    var m = rawVal.getMonth() + 1;
    var d = rawVal.getDate();
    var yr = rawVal.getFullYear();
    if (yr >= 2001 && yr <= 2010) {
      return m + ", " + d + ", " + (yr - 2000);
    }
    return m + ", " + d;
  }
  return String(rawVal)
    .replace(/^'+/, "")
    .replace(/\b200(\d)\b/g, "$1")
    .replace(/\b2010\b/g, "10")
    .trim();
}

/**
 * Helper to format a comma-separated periods string (e.g. "1, 10, 2" -> "1, Advisory, 2") for user-facing display/emails.
 */
function formatPeriodsListDisplay(periodsStr) {
  var normalized = normalizePeriodsListValue(periodsStr);
  if (!normalized) return "";
  return normalized
    .split(",")
    .map(function(p) { return p.replace(/^'+/, "").trim(); })
    .filter(function(p) { return p !== ""; })
    .map(function(p) { return formatPeriodDisplay(p); })
    .join(", ");
}

/**
 * Helper to get the 1-based column index for a given period.
 * 0-based array index is one less.
 */
function getSubColumnIndex(period) {
  var p = parsePeriod(period);
  if (p === '0') return 18; // Col R
  if (p === '10') return 19; // Col S
  var pNum = parseInt(p);
  if (!isNaN(pNum) && pNum >= 1 && pNum <= 8) {
    return 10 + pNum - 1; // Col J is 10 for Period 1
  }
  return -1;
}

/**
 * Helper to get the master schedule join period.
 */
function getScheduleJoinPeriod(period) {
  var p = parsePeriod(period);
  if (p === '0') return '9';
  if (p === '10') return '10';
  return p;
}

/**
 * Helper to extract Sub Plan URL from an Absence Requests row (Col 21 / index 20),
 * ignoring legacy Sub Feedback JSON arrays if they were previously written into Col 21.
 */
function extractSubPlanUrl(row) {
  if (!row || row.length <= 20) return "";
  var val = String(row[20] || "").trim();
  if (val.indexOf("[") === 0) return "";
  return val;
}

/**
 * Helper to extract Sub Feedback JSON string from an Absence Requests row (Col 22 / index 21),
 * falling back to Col 21 (index 20) if legacy feedback JSON was stored there.
 */
function extractSubFeedbackRaw(row) {
  if (!row) return "[]";
  if (row.length > 21 && row[21] !== undefined && row[21] !== null && String(row[21]).trim() !== "") {
    return String(row[21]).trim();
  }
  if (row.length > 20) {
    var legacyVal = String(row[20] || "").trim();
    if (legacyVal.indexOf("[") === 0) return legacyVal;
  }
  return "[]";
}

const APP_VERSION = "1.0.0";
const SPREADSHEET_ID = "1PaHptRCCSweEeRpYsuY1nDBTGD9DcGtGte84B96wc3A";
const DEFAULT_APP_URL = "https://script.google.com/a/macros/gocathedral.com/s/AKfycbwKZrBo4R-9O97aVNCjOHk9PddWCb6XNKviDS1lj4nNc49khl3T9OL8pGUDa7E1XE0/exec";
const MASKED_SECRET_VALUE = "••••••••";

const V2_ABSENCES_HEADERS = [
  "Absence ID",
  "Created At",
  "Date",
  "Teacher Email",
  "Teacher Name",
  "Duration",
  "Reason",
  "Urgency",
  "Status",
  "HR Docs Provided",
  "Submitted By",
  "Sub Plan URL",
  "Instructions"
];

const V2_ASSIGNMENTS_HEADERS = [
  "Assignment ID",
  "Absence ID",
  "Date",
  "Period",
  "Teacher Email",
  "Teacher Name",
  "Course Name",
  "Room",
  "Status",
  "Sub Email",
  "Sub Name",
  "Pay Type",
  "Pay Amount",
  "Feedback Rating",
  "Feedback Note"
];

/**
 * Checks whether the normalized v2 absence tables (`Absences` + `Coverage_Assignments`) exist
 * and have been initialized on the given spreadsheet.
 */
function hasV2AbsenceSheets(ss) {
  if (!ss || typeof ss.getSheetByName !== "function") return false;
  var absSheet = ss.getSheetByName("Absences");
  var asgSheet = ss.getSheetByName("Coverage_Assignments");
  return Boolean(absSheet && asgSheet);
}

/**
 * Ensures the `Absences` and `Coverage_Assignments` sheets exist with headers.
 */
function ensureV2AbsenceSheets_(ss) {
  if (!ss) return null;
  var absSheet = ss.getSheetByName("Absences");
  if (!absSheet && typeof ss.insertSheet === "function") {
    absSheet = ss.insertSheet("Absences");
    absSheet.getRange(1, 1, 1, V2_ABSENCES_HEADERS.length).setValues([V2_ABSENCES_HEADERS]);
    absSheet.getRange(1, 1, 1, V2_ABSENCES_HEADERS.length).setFontWeight("bold");
  }
  var asgSheet = ss.getSheetByName("Coverage_Assignments");
  if (!asgSheet && typeof ss.insertSheet === "function") {
    asgSheet = ss.insertSheet("Coverage_Assignments");
    asgSheet.getRange(1, 1, 1, V2_ASSIGNMENTS_HEADERS.length).setValues([V2_ASSIGNMENTS_HEADERS]);
    asgSheet.getRange(1, 1, 1, V2_ASSIGNMENTS_HEADERS.length).setFontWeight("bold");
  }
  return { absSheet: absSheet, asgSheet: asgSheet };
}

/**
 * Builds lookup maps from Staff Roster data for v2 normalization.
 */
function buildV2RosterLookups(rosterData) {
  var emailToName = {};
  var nameToEmail = {};
  var nameToDuty = {};
  var nameToRole = {};
  if (rosterData && Array.isArray(rosterData)) {
    for (var i = 1; i < rosterData.length; i++) {
      var r = rosterData[i];
      if (!r || r.length < 2) continue;
      var name = String(r[0] || "").trim();
      var email = String(r[1] || "").trim().toLowerCase();
      var role = String(r[2] || "").trim();
      var duty = String(r[3] || "").trim();
      if (email && name) {
        emailToName[email] = name;
        nameToEmail[name.toLowerCase()] = email;
      }
      if (name) {
        nameToDuty[name.toLowerCase()] = duty;
        nameToRole[name.toLowerCase()] = role;
      }
    }
  }
  return {
    emailToName: emailToName,
    nameToEmail: nameToEmail,
    nameToDuty: nameToDuty,
    nameToRole: nameToRole
  };
}

/**
 * Converts a single 22-column legacy `Absence Requests` row into one 13-column `Absences` row
 * and N 15-column `Coverage_Assignments` rows.
 */
function convertLegacyAbsenceRowToV2(row, rosterLookups, scheduleLookup, dateColors, settings) {
  if (!row || !row[0]) return null;
  var rLookups = rosterLookups || { emailToName: {}, nameToEmail: {}, nameToDuty: {}, nameToRole: {} };
  var dColors = dateColors || {};
  var cfg = settings || {};

  var absenceId = String(row[0]).trim();
  var createdAt = row[1] || "";
  var teacherEmail = String(row[2] || "").trim().toLowerCase();
  var teacherName = rLookups.emailToName[teacherEmail] || String(row[2] || "").trim();
  var rawDate = row[3];
  var isoDate = getStandardizedDateString(rawDate) || String(rawDate || "").trim();
  if (isoDate.indexOf(",") !== -1) {
    isoDate = isoDate.split(",")[0].trim();
  }

  var rawPeriods = normalizePeriodsListValue(row[4]);
  var reason = String(row[5] || "").trim();
  var duration = String(row[6] || "Full Day").trim();
  var urgency = String(row[7] || "Standard (Advanced Notice)").trim();
  var rawInstructions = String(row[8] || "").trim();
  var status = String(row[19] || "Active").trim() || "Active";
  var subPlanUrl = extractSubPlanUrl(row);
  var feedbackRaw = extractSubFeedbackRaw(row);

  var hrDocsProvided = "FALSE";
  var cleanInstructions = rawInstructions;
  if (cleanInstructions.indexOf("[HR Docs Provided]") !== -1) {
    hrDocsProvided = "TRUE";
    cleanInstructions = cleanInstructions.replace(/(\[HR Docs Provided\]\s*)+/g, "").trim();
  }

  var submittedBy = teacherEmail;
  var subMatch = cleanInstructions.match(/\(Submitted by ([^)]+)\)/i);
  if (subMatch && subMatch[1]) {
    submittedBy = subMatch[1].trim();
  }

  var v2AbsenceRow = [
    absenceId,
    createdAt,
    isoDate,
    teacherEmail,
    teacherName,
    duration,
    reason,
    urgency,
    status,
    hrDocsProvided,
    submittedBy,
    subPlanUrl,
    cleanInstructions
  ];

  var feedbackByPeriod = {};
  if (feedbackRaw && feedbackRaw.indexOf("[") === 0) {
    try {
      var fbArr = JSON.parse(feedbackRaw);
      if (Array.isArray(fbArr)) {
        for (var f = 0; f < fbArr.length; f++) {
          var fbItem = fbArr[f];
          if (fbItem && fbItem.period !== undefined) {
            var fbPKey = parsePeriod(fbItem.period);
            feedbackByPeriod[fbPKey] = {
              rating: fbItem.rating !== undefined && fbItem.rating !== null ? String(fbItem.rating) : "",
              note: String(fbItem.note || "")
            };
          }
        }
      }
    } catch (e) {}
  }

  var specialRatesMap = {};
  try {
    var specialArr = JSON.parse(cfg["Special Pay Rates"] || "[]");
    if (Array.isArray(specialArr)) {
      for (var sp = 0; sp < specialArr.length; sp++) {
        if (specialArr[sp] && specialArr[sp].date) {
          specialRatesMap[String(specialArr[sp].date).trim()] = parseFloat(specialArr[sp].rate || 0);
        }
      }
    }
  } catch (e) {}

  var greenRate = parseFloat(cfg["Green Day Pay Rate"] || "10") || 10;
  var blueGoldRate = parseFloat(cfg["Blue/Gold Day Pay Rate"] || "20") || 20;

  var periodTokens = rawPeriods
    .split(",")
    .map(function(s) { return s.trim(); })
    .filter(function(s) { return s !== "" && s.toLowerCase() !== "none"; });

  var seenPeriods = {};
  var v2AssignmentRows = [];

  for (var pIdx = 0; pIdx < periodTokens.length; pIdx++) {
    var pKey = parsePeriod(periodTokens[pIdx]);
    if (!pKey || seenPeriods[pKey]) continue;
    seenPeriods[pKey] = true;

    var subColOneBased = getSubColumnIndex(pKey);
    var assignedSubRaw = (subColOneBased > 0 && subColOneBased - 1 < row.length)
      ? String(row[subColOneBased - 1] || "").trim()
      : "";

    var schedInfo = (typeof lookupTeacherScheduleInfo === "function" && scheduleLookup)
      ? lookupTeacherScheduleInfo(scheduleLookup, teacherEmail, pKey, isoDate, cfg)
      : null;
    var courseStr = (schedInfo && schedInfo.course) ? String(schedInfo.course) : "No Class Assigned";
    var roomStr = (schedInfo && schedInfo.room) ? String(schedInfo.room) : "No Class Assigned";

    var assignStatus = "Unfilled";
    var subEmail = "";
    var subName = "";
    var payType = "";
    var payAmount = "";

    if (status.toLowerCase() === "canceled" || status.toLowerCase() === "cancelled") {
      assignStatus = "Canceled";
      subName = assignedSubRaw;
      if (subName && subName.toLowerCase() !== "no sub needed") {
        subEmail = rLookups.nameToEmail[subName.toLowerCase()] || "";
      }
    } else if (assignedSubRaw.toLowerCase() === "no sub needed") {
      assignStatus = "No Sub Needed";
      subName = "No Sub Needed";
    } else if (assignedSubRaw !== "") {
      assignStatus = "Assigned";
      subName = assignedSubRaw;
      subEmail = rLookups.nameToEmail[subName.toLowerCase()] || "";

      var subRole = String(rLookups.nameToRole[subName.toLowerCase()] || "").toLowerCase();
      var rawDutyStr = rLookups.nameToDuty[subName.toLowerCase()] || "";
      var dutyStr = (typeof resolveStaffDutyForDate === "function")
        ? resolveStaffDutyForDate(rawDutyStr, isoDate, cfg)
        : rawDutyStr;
      var dutyArr = dutyStr ? dutyStr.split(",").map(function(d) { return parsePeriod(d); }) : [];
      var isDuty = dutyArr.indexOf(pKey) !== -1;

      if (subRole.indexOf("substitute") !== -1) {
        payType = "External Sub";
        payAmount = "0";
      } else if (isDuty) {
        payType = "Duty";
        payAmount = "0";
      } else if (specialRatesMap[isoDate] !== undefined) {
        payType = "Special";
        payAmount = String(specialRatesMap[isoDate]);
      } else {
        var dayColor = dColors[isoDate] || "Green";
        payType = dayColor;
        payAmount = (String(dayColor).toLowerCase() === "blue" || String(dayColor).toLowerCase() === "gold")
          ? String(blueGoldRate)
          : String(greenRate);
      }
    }

    var fb = feedbackByPeriod[pKey] || { rating: "", note: "" };

    v2AssignmentRows.push([
      absenceId + "_P" + pKey,
      absenceId,
      isoDate,
      pKey,
      teacherEmail,
      teacherName,
      courseStr,
      roomStr,
      assignStatus,
      subEmail,
      subName,
      payType,
      payAmount,
      fb.rating,
      fb.note
    ]);
  }

  return {
    absenceRow: v2AbsenceRow,
    assignmentRows: v2AssignmentRows
  };
}

/**
 * Synchronizes one or more legacy `Absence Requests` rows into the v2 `Absences` and `Coverage_Assignments` sheets.
 * Safe no-op if the v2 sheets are not present on `ss`.
 */
function syncV2SheetsForAbsenceRows_(ss, legacyRows, optionalScheduleLookup, optionalRosterData, optionalDateColors, optionalSettings) {
  try {
    if (!hasV2AbsenceSheets(ss) || !legacyRows || legacyRows.length === 0) return false;
    var absSheet = ss.getSheetByName("Absences");
    var asgSheet = ss.getSheetByName("Coverage_Assignments");
    if (!absSheet || !asgSheet) return false;

    var rosterData = optionalRosterData || (typeof getRosterDataCached_ === "function" ? getRosterDataCached_(ss) : []);
    var settings = optionalSettings || (typeof getSettings_ === "function" ? getSettings_(ss) : {});
    var dateColors = optionalDateColors || (typeof getDateColorsCached_ === "function" ? getDateColorsCached_(ss) : {});

    var existingAbsRaw = absSheet.getDataRange().getValues();
    var existingAsgRaw = asgSheet.getDataRange().getValues();

    var preliminaryTargetIds = {};
    for (var pIdx = 0; pIdx < legacyRows.length; pIdx++) {
      if (legacyRows[pIdx] && legacyRows[pIdx][0]) {
        preliminaryTargetIds[String(legacyRows[pIdx][0])] = true;
      }
    }

    var scheduleLookup = optionalScheduleLookup;
    if (!scheduleLookup) {
      // Check if existing Coverage_Assignments already has snapshotted course/room for all target rows, dates & periods
      var snapshottedByAbsPeriod = {};
      if (existingAsgRaw && existingAsgRaw.length > 1) {
        for (var sIdx = 1; sIdx < existingAsgRaw.length; sIdx++) {
          var sRow = existingAsgRaw[sIdx];
          if (!sRow || !sRow[1]) continue;
          var sAbsId = String(sRow[1]);
          if (preliminaryTargetIds[sAbsId]) {
            var sDate = getStandardizedDateString(sRow[2]) || String(sRow[2] || "").trim();
            var sPd = getScheduleJoinPeriod(sRow[3]);
            var sCourse = String(sRow[6] || "").trim();
            var sRoom = String(sRow[7] || "").trim();
            if (sPd) {
              snapshottedByAbsPeriod[sAbsId + "|" + sDate + "|" + sPd] = { course: sCourse || "No Class Assigned", room: sRoom || "No Class Assigned" };
            }
          }
        }
      }

      var allPeriodsSnapshotted = true;
      var syntheticLookup = {};
      for (var lIdx = 0; lIdx < legacyRows.length; lIdx++) {
        var lRow = legacyRows[lIdx];
        if (!lRow || !lRow[0]) continue;
        var lAbsId = String(lRow[0]);
        var lEmail = String(lRow[2] || "").trim().toLowerCase();
        var lDate = getStandardizedDateString(lRow[3]) || String(lRow[3] || "").trim();
        var lPds = normalizePeriodsListValue(lRow[4]).split(",").map(function(p) { return p.trim(); }).filter(function(p) { return p !== "" && p.toLowerCase() !== "none"; });
        if (lPds.length === 0) {
          allPeriodsSnapshotted = false;
          break;
        }
        for (var lp = 0; lp < lPds.length; lp++) {
          var joinPd = getScheduleJoinPeriod(parsePeriod(lPds[lp]));
          var snap = snapshottedByAbsPeriod[lAbsId + "|" + lDate + "|" + joinPd];
          if (snap && lEmail) {
            syntheticLookup[lEmail + "-" + joinPd] = snap;
          } else {
            allPeriodsSnapshotted = false;
            break;
          }
        }
        if (!allPeriodsSnapshotted) break;
      }

      if (allPeriodsSnapshotted && Object.keys(syntheticLookup).length > 0) {
        scheduleLookup = syntheticLookup;
      } else if (typeof getMasterScheduleData_ === "function" && typeof buildScheduleLookup === "function") {
        var schedData = getMasterScheduleData_();
        var activeTerm = String(settings["Term ID"] || "3601").trim();
        scheduleLookup = buildScheduleLookup(schedData, activeTerm);
      }
    }

    var rosterLookups = buildV2RosterLookups(rosterData);

    var targetIds = {};
    var convertedById = {};
    var convertedIdCount = 0;
    for (var i = 0; i < legacyRows.length; i++) {
      var conv = convertLegacyAbsenceRowToV2(legacyRows[i], rosterLookups, scheduleLookup, dateColors, settings);
      if (conv && conv.absenceRow && conv.absenceRow[0]) {
        var idKey = String(conv.absenceRow[0]);
        if (!targetIds[idKey]) convertedIdCount++;
        targetIds[idKey] = true;
        convertedById[idKey] = conv;
      }
    }

    var hasValidAbsHeader = Boolean(existingAbsRaw && existingAbsRaw.length >= 1 && existingAbsRaw[0] && existingAbsRaw[0][0]);
    var existingAbs = hasValidAbsHeader ? existingAbsRaw : [V2_ABSENCES_HEADERS];
    var updatedAbs = [existingAbs[0]];
    var seenAbsIds = {};
    var hadDuplicateOrBlankAbs = false;
    var inPlaceAbsUpdates = [];
    for (var a = 1; a < existingAbs.length; a++) {
      if (!existingAbs[a] || !existingAbs[a][0]) {
        hadDuplicateOrBlankAbs = true;
        continue;
      }
      var rowAbsId = String(existingAbs[a][0]);
      if (targetIds[rowAbsId]) {
        if (!seenAbsIds[rowAbsId]) {
          updatedAbs.push(convertedById[rowAbsId].absenceRow);
          seenAbsIds[rowAbsId] = true;
          inPlaceAbsUpdates.push({ rowNumber: a + 1, rowValues: convertedById[rowAbsId].absenceRow });
        } else {
          hadDuplicateOrBlankAbs = true;
        }
      } else {
        updatedAbs.push(existingAbs[a]);
      }
    }
    var appendedAbsRows = [];
    for (var newId in convertedById) {
      if (Object.prototype.hasOwnProperty.call(convertedById, newId) && !seenAbsIds[newId]) {
        updatedAbs.push(convertedById[newId].absenceRow);
        appendedAbsRows.push(convertedById[newId].absenceRow);
      }
    }

    // Use targeted row updates/appends for Absences when possible to avoid clearing and rewriting the entire sheet
    if (hasValidAbsHeader && !hadDuplicateOrBlankAbs && convertedIdCount <= 10) {
      for (var uIdx = 0; uIdx < inPlaceAbsUpdates.length; uIdx++) {
        absSheet.getRange(inPlaceAbsUpdates[uIdx].rowNumber, 1, 1, V2_ABSENCES_HEADERS.length).setValues([inPlaceAbsUpdates[uIdx].rowValues]);
      }
      if (appendedAbsRows.length > 0) {
        absSheet.getRange(existingAbs.length + 1, 1, appendedAbsRows.length, V2_ABSENCES_HEADERS.length).setValues(appendedAbsRows);
      }
    } else {
      if (typeof absSheet.clearContents === "function") absSheet.clearContents();
      absSheet.getRange(1, 1, updatedAbs.length, V2_ABSENCES_HEADERS.length).setValues(updatedAbs);
    }

    var hasValidAsgHeader = Boolean(existingAsgRaw && existingAsgRaw.length >= 1 && existingAsgRaw[0] && existingAsgRaw[0][0]);
    var existingAsg = hasValidAsgHeader ? existingAsgRaw : [V2_ASSIGNMENTS_HEADERS];
    var updatedAsg = [existingAsg[0]];
    var matchedExistingAsgIndices = [];
    var hadBlankAsgRow = false;
    for (var g = 1; g < existingAsg.length; g++) {
      if (!existingAsg[g] || !existingAsg[g][0]) {
        hadBlankAsgRow = true;
        continue;
      }
      var parentAbsId = String(existingAsg[g][1] || "");
      if (!targetIds[parentAbsId]) {
        updatedAsg.push(existingAsg[g]);
      } else {
        matchedExistingAsgIndices.push(g);
      }
    }
    var allNewAsgRows = [];
    var newAsgById = {};
    for (var cId in convertedById) {
      if (Object.prototype.hasOwnProperty.call(convertedById, cId)) {
        var asgRows = convertedById[cId].assignmentRows;
        for (var k = 0; k < asgRows.length; k++) {
          updatedAsg.push(asgRows[k]);
          allNewAsgRows.push(asgRows[k]);
          newAsgById[String(asgRows[k][0])] = asgRows[k];
        }
      }
    }

    var canUpdateAsgInPlace = false;
    if (hasValidAsgHeader && !hadBlankAsgRow && matchedExistingAsgIndices.length > 0 &&
        matchedExistingAsgIndices.length === allNewAsgRows.length && allNewAsgRows.length <= 15) {
      canUpdateAsgInPlace = true;
      for (var mIdx = 0; mIdx < matchedExistingAsgIndices.length; mIdx++) {
        var exAsgId = String(existingAsg[matchedExistingAsgIndices[mIdx]][0] || "");
        if (!newAsgById[exAsgId]) {
          canUpdateAsgInPlace = false;
          break;
        }
      }
    }

    if (hasValidAsgHeader && !hadBlankAsgRow && matchedExistingAsgIndices.length === 0) {
      // Brand-new absence(s): simply append new assignment rows at the bottom without clearing the sheet
      if (allNewAsgRows.length > 0) {
        asgSheet.getRange(existingAsg.length + 1, 1, allNewAsgRows.length, V2_ASSIGNMENTS_HEADERS.length).setValues(allNewAsgRows);
      }
    } else if (canUpdateAsgInPlace) {
      var firstAsgIdx = matchedExistingAsgIndices[0];
      var lastAsgIdx = matchedExistingAsgIndices[matchedExistingAsgIndices.length - 1];
      var isContiguous = (lastAsgIdx - firstAsgIdx + 1 === matchedExistingAsgIndices.length);
      if (isContiguous) {
        var contiguousAsgRows = [];
        for (var cIdx = 0; cIdx < matchedExistingAsgIndices.length; cIdx++) {
          var rowId = String(existingAsg[matchedExistingAsgIndices[cIdx]][0]);
          contiguousAsgRows.push(newAsgById[rowId]);
        }
        asgSheet.getRange(firstAsgIdx + 1, 1, contiguousAsgRows.length, V2_ASSIGNMENTS_HEADERS.length).setValues(contiguousAsgRows);
      } else {
        for (var nIdx = 0; nIdx < matchedExistingAsgIndices.length; nIdx++) {
          var rIdx = matchedExistingAsgIndices[nIdx];
          var rId = String(existingAsg[rIdx][0]);
          asgSheet.getRange(rIdx + 1, 1, 1, V2_ASSIGNMENTS_HEADERS.length).setValues([newAsgById[rId]]);
        }
      }
    } else {
      if (typeof asgSheet.clearContents === "function") asgSheet.clearContents();
      asgSheet.getRange(1, 1, updatedAsg.length, V2_ASSIGNMENTS_HEADERS.length).setValues(updatedAsg);
    }
    return true;
  } catch (e) {
    console.warn("syncV2SheetsForAbsenceRows warning: " + e.message);
    return false;
  }
}

/**
 * Rebuilds the entire `Absences` and `Coverage_Assignments` sheets from the full `Absence Requests` table.
 */
function rebuildAllV2AbsenceSheets_(ss) {
  ss = ss || getSS_();
  var mainSheet = ss.getSheetByName("Absence Requests");
  if (!mainSheet) return { success: false, error: "Absence Requests sheet not found." };

  var sheets = ensureV2AbsenceSheets_(ss);
  var absSheet = sheets.absSheet;
  var asgSheet = sheets.asgSheet;

  var legacyData = mainSheet.getDataRange().getValues();
  var rosterData = typeof getRosterDataCached_ === "function" ? getRosterDataCached_(ss) : [];
  var settings = typeof getSettings_ === "function" ? getSettings_(ss) : {};
  var dateColors = typeof getDateColorsCached_ === "function" ? getDateColorsCached_(ss) : {};
  var schedData = typeof getMasterScheduleData_ === "function" ? getMasterScheduleData_() : [];
  var activeTerm = String(settings["Term ID"] || "3601").trim();
  var scheduleLookup = typeof buildScheduleLookup === "function" ? buildScheduleLookup(schedData, activeTerm) : {};
  var rosterLookups = buildV2RosterLookups(rosterData);

  var v2AbsRows = [V2_ABSENCES_HEADERS];
  var v2AsgRows = [V2_ASSIGNMENTS_HEADERS];

  for (var i = 1; i < legacyData.length; i++) {
    if (!legacyData[i] || !legacyData[i][0]) continue;
    var conv = convertLegacyAbsenceRowToV2(legacyData[i], rosterLookups, scheduleLookup, dateColors, settings);
    if (conv) {
      v2AbsRows.push(conv.absenceRow);
      for (var j = 0; j < conv.assignmentRows.length; j++) {
        v2AsgRows.push(conv.assignmentRows[j]);
      }
    }
  }

  if (typeof absSheet.clearContents === "function") absSheet.clearContents();
  absSheet.getRange(1, 1, v2AbsRows.length, V2_ABSENCES_HEADERS.length).setValues(v2AbsRows);

  if (typeof asgSheet.clearContents === "function") asgSheet.clearContents();
  asgSheet.getRange(1, 1, v2AsgRows.length, V2_ASSIGNMENTS_HEADERS.length).setValues(v2AsgRows);

  return {
    success: true,
    absencesCount: v2AbsRows.length - 1,
    assignmentsCount: v2AsgRows.length - 1
  };
}

/**
 * Reads the normalized v2 `Absences` and `Coverage_Assignments` sheets and returns:
 * - `absenceData`: reconstructed 22-column virtual rows compatible with all existing payload/digest/export logic
 * - `snapshottedScheduleLookup`: pre-joined `{ room, course }` map built directly from `Coverage_Assignments`
 *   so `getInitialPayload()` does not need to read `Master Schedule Cache` for every absence row.
 */
function readV2AbsenceDataCompat_(ss) {
  if (!hasV2AbsenceSheets(ss)) return null;
  var absSheet = ss.getSheetByName("Absences");
  var asgSheet = ss.getSheetByName("Coverage_Assignments");
  if (!absSheet || !asgSheet) return null;

  var absValues = absSheet.getDataRange().getValues();
  var asgValues = asgSheet.getDataRange().getValues();
  if (!absValues || absValues.length === 0) return null;

  var assignmentsByAbsenceId = {};
  var snapshottedScheduleLookup = {};
  var hasMissingScheduleSnapshots = false;
  var v2Settings = typeof getSettings_ === "function" ? getSettings_(ss) : {};

  for (var g = 1; g < asgValues.length; g++) {
    var gRow = asgValues[g];
    if (!gRow || !gRow[1]) continue;
    var parentId = String(gRow[1]).trim();
    if (!assignmentsByAbsenceId[parentId]) {
      assignmentsByAbsenceId[parentId] = [];
    }
    assignmentsByAbsenceId[parentId].push(gRow);

    var gEmail = String(gRow[4] || "").toLowerCase().trim();
    var gPeriod = parsePeriod(String(gRow[3] || "").replace(/^'+/, ""));
    var gCourse = String(gRow[6] || "").trim();
    var gRoom = String(gRow[7] || "").trim();
    var gDate = getStandardizedDateString(gRow[2]) || String(gRow[2] || "").trim();
    var hasValidCourse = gCourse !== "" && gCourse.toLowerCase() !== "no class assigned";
    var hasValidRoom = gRoom !== "" && gRoom.toLowerCase() !== "no class assigned";
    if (!hasValidCourse || !hasValidRoom) {
      hasMissingScheduleSnapshots = true;
    }
    if (gEmail && gPeriod && (hasValidCourse || hasValidRoom)) {
      var joinKey = gEmail + "-" + getScheduleJoinPeriod(gPeriod);
      var entry = {
        room: hasValidRoom ? gRoom : "No Class Assigned",
        course: hasValidCourse ? gCourse : "No Class Assigned"
      };
      snapshottedScheduleLookup[joinKey] = entry;
      if (gDate && typeof resolveTermIdForDate === "function") {
        var termForDate = String(resolveTermIdForDate(gDate, v2Settings) || "").toLowerCase().trim();
        if (termForDate) {
          snapshottedScheduleLookup[joinKey + "-" + termForDate] = entry;
        }
      }
    }
  }

  var compatRows = [[
    "ID", "Timestamp", "Email", "Date", "Periods", "Reason", "Duration",
    "Urgency", "Instructions", "Period 1 Sub", "Period 2 Sub", "Period 3 Sub",
    "Period 4 Sub", "Period 5 Sub", "Period 6 Sub", "Period 7 Sub", "Period 8 Sub",
    "Period 0 Sub", "Advisory Sub", "Status", "Sub Plan URL", "Sub Feedback"
  ]];

  for (var a = 1; a < absValues.length; a++) {
    var aRow = absValues[a];
    if (!aRow || !aRow[0]) continue;

    var absId = String(aRow[0]).trim();
    var createdAt = aRow[1];
    var dateVal = aRow[2];
    var teacherEmail = String(aRow[3] || "").trim();
    var duration = String(aRow[5] || "").trim();
    var reason = String(aRow[6] || "").trim();
    var urgency = String(aRow[7] || "").trim();
    var status = String(aRow[8] || "Active").trim();
    var hrDocs = String(aRow[9] || "").toLowerCase().trim() === "true";
    var subPlanUrl = String(aRow[11] || "").trim();
    var instructions = String(aRow[12] || "").trim();
    if (hrDocs && instructions.indexOf("[HR Docs Provided]") === -1) {
      instructions = ("[HR Docs Provided] " + instructions).trim();
    }

    var childAsgs = assignmentsByAbsenceId[absId] || [];
    var periodsList = [];
    var subCols = ["", "", "", "", "", "", "", "", "", ""]; // indices 0..9 -> cols 10..19
    var feedbackArr = [];

    for (var c = 0; c < childAsgs.length; c++) {
      var cRow = childAsgs[c];
      var pClean = parsePeriod(String(cRow[3] || "").replace(/^'/, ""));
      if (!pClean) continue;
      periodsList.push(pClean);

      var subColOneBased = getSubColumnIndex(pClean);
      var subNameVal = String(cRow[10] || "").trim();
      var asgStatus = String(cRow[8] || "").trim();
      if (asgStatus === "No Sub Needed" && !subNameVal) {
        subNameVal = "No Sub Needed";
      }
      if (subColOneBased >= 10 && subColOneBased <= 19) {
        subCols[subColOneBased - 10] = subNameVal;
      }

      var fbRating = cRow[13];
      var fbNote = String(cRow[14] || "").trim();
      if ((fbRating !== undefined && fbRating !== null && String(fbRating).trim() !== "") || fbNote !== "") {
        feedbackArr.push({
          subName: subNameVal,
          period: pClean,
          rating: parseInt(fbRating, 10) || 0,
          note: fbNote
        });
      }
    }

    compatRows.push([
      absId,
      createdAt,
      teacherEmail,
      dateVal,
      periodsList.join(", "),
      reason,
      duration,
      urgency,
      instructions,
      subCols[0],
      subCols[1],
      subCols[2],
      subCols[3],
      subCols[4],
      subCols[5],
      subCols[6],
      subCols[7],
      subCols[8],
      subCols[9],
      status,
      subPlanUrl,
      JSON.stringify(feedbackArr)
    ]);
  }

  return {
    absenceData: compatRows,
    snapshottedScheduleLookup: snapshottedScheduleLookup,
    hasMissingScheduleSnapshots: hasMissingScheduleSnapshots,
    rawAbsences: absValues,
    rawAssignments: asgValues
  };
}

/**
 * Primary read helper for absence records across the application.
 * Reads directly from the normalized v2 tables (`Absences` + `Coverage_Assignments`),
 * falling back to legacy `Absence Requests` only if the v2 sheets are absent (e.g. in legacy test mocks).
 */
function readAbsenceDataFromStore_(ss) {
  ss = ss || getSS_();
  var v2Compat = readV2AbsenceDataCompat_(ss);
  if (v2Compat && Array.isArray(v2Compat.absenceData)) {
    return v2Compat.absenceData;
  }
  var legacySheet = ss && typeof ss.getSheetByName === "function" ? ss.getSheetByName("Absence Requests") : null;
  if (legacySheet && typeof legacySheet.getDataRange === "function") {
    return legacySheet.getDataRange().getValues();
  }
  return [[
    "ID", "Timestamp", "Email", "Date", "Periods", "Reason", "Duration",
    "Urgency", "Instructions", "Period 1 Sub", "Period 2 Sub", "Period 3 Sub",
    "Period 4 Sub", "Period 5 Sub", "Period 6 Sub", "Period 7 Sub", "Period 8 Sub",
    "Period 0 Sub", "Advisory Sub", "Status", "Sub Plan URL", "Sub Feedback"
  ]];
}

var PS_SCRIPT_PROPERTY_KEYS = ["PS_URL", "PS_CLIENT_ID", "PS_CLIENT_SECRET"];

/**
 * Reads PowerSchool API config from ScriptProperties, falling back to (and auto-migrating
 * from) the Settings sheet so credentials stay out of spreadsheet exports.
 */
function getPowerSchoolConfig_(optionalSettings) {
  var settings = optionalSettings || (typeof getSettings_ === "function" ? getSettings_() : {});
  var config = { PS_URL: "", PS_CLIENT_ID: "", PS_CLIENT_SECRET: "" };
  var props = null;
  try {
    if (typeof PropertiesService !== "undefined" && PropertiesService && typeof PropertiesService.getScriptProperties === "function") {
      props = PropertiesService.getScriptProperties();
    }
  } catch (e) {
    props = null;
  }

  for (var i = 0; i < PS_SCRIPT_PROPERTY_KEYS.length; i++) {
    var key = PS_SCRIPT_PROPERTY_KEYS[i];
    var propVal = "";
    if (props && typeof props.getProperty === "function") {
      try {
        propVal = String(props.getProperty(key) || "").trim();
      } catch (e) {}
    }
    if (propVal) {
      config[key] = propVal;
    } else {
      var sheetVal = settings && settings[key] ? String(settings[key]).trim() : "";
      config[key] = sheetVal;
      if (sheetVal && props && typeof props.setProperty === "function") {
        try {
          props.setProperty(key, sheetVal);
        } catch (e) {}
      }
    }
  }
  return config;
}

/**
 * Persists PowerSchool API config keys into ScriptProperties.
 * Returns true if ScriptProperties handled the write, false if unavailable.
 */
function savePowerSchoolConfig_(patch) {
  if (!patch || typeof patch !== "object") return false;
  var hasPsKey = false;
  for (var i = 0; i < PS_SCRIPT_PROPERTY_KEYS.length; i++) {
    if (Object.prototype.hasOwnProperty.call(patch, PS_SCRIPT_PROPERTY_KEYS[i])) {
      hasPsKey = true;
      break;
    }
  }
  if (!hasPsKey) return false;
  try {
    if (typeof PropertiesService !== "undefined" && PropertiesService && typeof PropertiesService.getScriptProperties === "function") {
      var props = PropertiesService.getScriptProperties();
      for (var j = 0; j < PS_SCRIPT_PROPERTY_KEYS.length; j++) {
        var key = PS_SCRIPT_PROPERTY_KEYS[j];
        if (!Object.prototype.hasOwnProperty.call(patch, key)) continue;
        var rawVal = patch[key] === undefined || patch[key] === null ? "" : String(patch[key]).trim();
        if (key === "PS_CLIENT_SECRET" && rawVal === MASKED_SECRET_VALUE) {
          continue;
        }
        if (rawVal === "") {
          if (typeof props.deleteProperty === "function") {
            props.deleteProperty(key);
          } else if (typeof props.setProperty === "function") {
            props.setProperty(key, "");
          }
        } else if (typeof props.setProperty === "function") {
          props.setProperty(key, rawVal);
        }
      }
      return true;
    }
  } catch (e) {}
  return false;
}

/**
 * Returns a copy of settings safe to send to client payloads.
 * - When includeAdminFields is false (general initial payload), strips PowerSchool API credentials.
 * - When includeAdminFields is true (Settings page), masks PS_CLIENT_SECRET if present.
 */
function sanitizeSettingsForClient_(settings, includeAdminFields) {
  var safe = {};
  if (!settings) return safe;
  var sensitiveKeys = { "PS_CLIENT_SECRET": true, "PS_CLIENT_ID": true, "PS_URL": true };
  var serverOnlyPublicKeys = { "Date Bell Schedule Names": true };
  for (var k in settings) {
    if (!Object.prototype.hasOwnProperty.call(settings, k)) continue;
    if (!includeAdminFields && (sensitiveKeys[k] || serverOnlyPublicKeys[k])) continue;
    if (includeAdminFields && k === "PS_CLIENT_SECRET") {
      safe[k] = settings[k] ? MASKED_SECRET_VALUE : "";
    } else {
      safe[k] = settings[k];
    }
  }
  return safe;
}


function notifyAdminOfError_(funcName, e) {
  console.error("Global Error in " + funcName + ": " + e.message + "\nStack: " + e.stack);
  try {
    var settings = getSettings_();
    var adminEmail = settings["Redirect Email"];
    var senderName = settings["Email Sender Name"] || "Cathedral Sub App";
    var replyToEmail = settings["Reply To Email"] || "";
    if (adminEmail && adminEmail.trim() !== "") {
      var subject = "Critical App Error: " + funcName;
      var body = "An error occurred in the Cathedral Sub App.\n\n" +
                 "Function: " + funcName + "\n" +
                 "User: " + getActiveUserEmail(typeof clientEmail !== 'undefined' ? clientEmail : undefined) + "\n" +
                 "Error Message: " + e.message;

      var options = { name: senderName };
      if (replyToEmail && replyToEmail.trim() !== "") options.replyTo = replyToEmail.trim();
      GmailApp.sendEmail(adminEmail, subject, body, options);
    }
  } catch (mailError) {
    console.error("Failed to send admin error email: " + mailError.message);
  }
}

/**
 * Serves the web app.
 */
function doGet(e) {
  var email = getActiveUserEmail(typeof clientEmail !== 'undefined' ? clientEmail : undefined);
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var rosterSheet = ss.getSheetByName("Staff Roster");

  var isAuthorized = false;
  if (rosterSheet) {
    var rosterData = rosterSheet.getDataRange().getValues();
    var targetEmail = String(email).toLowerCase();
    for (var i = 1; i < rosterData.length; i++) {
      if (!rosterData[i] || rosterData[i].length < 3) continue;
      if (rosterData[i] && String(rosterData[i][1]).toLowerCase() === targetEmail) {
        isAuthorized = true;
        break;
      }
    }
  }

  // Access Denied check moved to frontend to allow custom login

  var template = HtmlService.createTemplateFromFile('Index');
  template.userEmail = email;
  
  var htmlOutput = template.evaluate();
  htmlOutput.setTitle('Cathedral Sub Coverage');
  htmlOutput.addMetaTag('viewport', 'width=device-width, initial-scale=1');
  
  return htmlOutput;
}

/**
 * Includes an HTML partial file into a template.
 * @param {string} filename - Name of the HTML file to include.
 * @returns {string} Raw HTML/JS content of the partial.
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/**
 * Asserts that a user has one of the allowed roles.
 * @param {Object} user - The user object returned by getUserData(undefined, typeof clientEmail !== 'undefined' ? clientEmail : undefined).
 * @param {string|string[]} allowedRoles - A single role or an array of allowed roles.
 * @param {string} [customErrorMessage="Unauthorized"] - Optional custom error message.
 * @throws {Error} If the user's role is not in the allowed list.
 */
/**
 * Returns the active spreadsheet.
 */
function getSS_() {
  return SpreadsheetApp.getActiveSpreadsheet();
}


/**
 * Retrieves a sheet by name or throws an error if not found.
 * @param {SpreadsheetApp.Spreadsheet} ss - The spreadsheet object.
 * @param {string} sheetName - The exact name of the sheet.
 * @returns {SpreadsheetApp.Sheet} The requested sheet.
 * @throws {Error} If the sheet is not found.
 */
function getSheetOrThrow_(ss, sheetName) {
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet && sheetName === "PayPeriods") {
    sheet = ss.getSheetByName("Payperiods");
  } else if (!sheet && sheetName === "Payperiods") {
    sheet = ss.getSheetByName("PayPeriods");
  }
  if (!sheet && typeof ss.getSheets === "function") {
    var sheets = ss.getSheets() || [];
    var targetLower = String(sheetName || "").toLowerCase();
    for (var i = 0; i < sheets.length; i++) {
      if (sheets[i] && typeof sheets[i].getName === "function" && String(sheets[i].getName()).toLowerCase() === targetLower) {
        sheet = sheets[i];
        break;
      }
    }
  }
  if (!sheet) {
    throw new Error(sheetName + " sheet not found.");
  }
  return sheet;
}

function assertRole(user, allowedRoles, customErrorMessage) {
  if (!user || !user.role) {
    throw new Error(customErrorMessage || "Unauthorized");
  }
  var role = user.role.toLowerCase();
  var allowed = Array.isArray(allowedRoles) ? allowedRoles : [allowedRoles];
  var isAuthorized = allowed.some(function(r) { return r.toLowerCase() === role; });
  if (!isAuthorized) {
    throw new Error(customErrorMessage || "Unauthorized");
  }
}

/**
 * Grabs the user's name and role on startup.
 */

/**
 * Asserts that a user has a specific permission view via Settings.
 */
function assertPermission(user, viewName, customErrorMessage) {
  if (!user || !user.role) {
    throw new Error(customErrorMessage || "Unauthorized");
  }

  var lowerRole = user.role.toLowerCase();
  if (lowerRole === "admin") return; // Admin bypass

  var settings = getSettings_();
  var rolePermissionsStr = settings["RolePermissions"] || "{}";

  if (!hasPermission(lowerRole, viewName, rolePermissionsStr)) {
    throw new Error(customErrorMessage || "Unauthorized");
  }
}

function getUserData_(ss, clientEmail) {
  var email = getActiveUserEmail(typeof clientEmail !== 'undefined' ? clientEmail : undefined);
  ss = ss || getSS_();
  
  var rosterData = getRosterDataCached_(ss);
  var name = null;
  var role = null;
  var targetEmail = String(email).toLowerCase();
  
  for (var i = 1; i < rosterData.length; i++) {
      if (!rosterData[i] || rosterData[i].length < 3) continue;
      if (rosterData[i] && String(rosterData[i][1]).toLowerCase() === targetEmail) {
      name = rosterData[i][0]; 
      role = rosterData[i][2] ? String(rosterData[i][2]).trim() : "Teacher";
      break;
    }
  }

  if (!name) {
    throw new Error("Access Denied: Please Contact Technology@gocathedral.com");
  }

  if (isPrivilegedSsoRole_(role) && !isGoogleSsoSessionActive()) {
    throw new Error(PRIVILEGED_SSO_ERROR_MSG);
  }

  var settings = getSettings_(ss);
  var appUrl = settings["App URL"] || DEFAULT_APP_URL;
  var urgencyCutoffTime = settings["Urgency Cutoff Time"] || "15";
  var defaultAbsenceReasons = JSON.stringify([
      {reason: "Personal", hrRequired: false, principalRequired: false},
      {reason: "Professional Development", hrRequired: false, principalRequired: false},
      {reason: "Retreat", hrRequired: false, principalRequired: false},
      {reason: "Athletics", hrRequired: false, principalRequired: true},
      {reason: "Jury Duty", hrRequired: true, principalRequired: false},
      {reason: "Bereavement", hrRequired: true, principalRequired: false}
  ]);
  var absenceReasons = settings["Absence Reasons"] || defaultAbsenceReasons;

  return {

    name: String(name),
    role: String(role),
    email: String(email),
    appUrl: String(appUrl),
    urgencyCutoffTime: String(urgencyCutoffTime),
    absenceReasons: String(absenceReasons)
  };
}

/**
 * Helper to check if a role has a specific permission.
 */
function hasPermission(role, view, rolePermissionsStr) {
  try {
    var permissions = JSON.parse(rolePermissionsStr || '{}');
    var lowerRole = String(role).toLowerCase();

    // Check if the permission is explicitly set
    if (permissions[lowerRole] && typeof permissions[lowerRole][view] !== 'undefined') {
      return permissions[lowerRole][view] === true;
    }

    // Fallback to default if not explicitly set in the saved JSON
    var defaultSettings = {
        "admin": { "Admin Dashboard": true, "HR Dashboard": true, "Today at a Glance": true, "My Upcoming Sub Duties": true, "Today's Absences": true, "My Past Absences": true, "Settings": true, "Add Request on Behalf": true },
        "hr": { "Admin Dashboard": false, "HR Dashboard": true, "Today at a Glance": false, "My Upcoming Sub Duties": true, "Today's Absences": false, "My Past Absences": true, "Settings": true, "Add Request on Behalf": true },
        "sub coordinator": { "Admin Dashboard": true, "HR Dashboard": false, "Today at a Glance": true, "My Upcoming Sub Duties": true, "Today's Absences": true, "My Past Absences": true, "Settings": true, "Add Request on Behalf": true },
        "principal": { "Admin Dashboard": true, "HR Dashboard": true, "Today at a Glance": false, "My Upcoming Sub Duties": true, "Today's Absences": false, "My Past Absences": true, "Settings": true, "Add Request on Behalf": true },
        "teacher": { "Admin Dashboard": false, "HR Dashboard": false, "Today at a Glance": false, "My Upcoming Sub Duties": true, "Today's Absences": true, "My Past Absences": true, "Settings": false, "Add Request on Behalf": false },
        "substitute": { "Admin Dashboard": false, "HR Dashboard": false, "Today at a Glance": false, "My Upcoming Sub Duties": true, "Today's Absences": false, "My Past Absences": false, "Settings": false, "Add Request on Behalf": false }
    };

    if (defaultSettings[lowerRole] && typeof defaultSettings[lowerRole][view] !== 'undefined') {
        return defaultSettings[lowerRole][view] === true;
    }

    return false;
  } catch (e) {
    return false;
  }
}


function getPeriodSortValue(p) {
  if (String(p).toLowerCase() === '10') return 1.5;
  var num = parseInt(p, 10);
  return isNaN(num) ? 99 : num;
}

/**
 * Logs an action to the hidden Audit Log sheet.
 * @param {string} actionType - The type of action (e.g., "ASSIGN_SUB", "CANCEL_ABSENCE").
 * @param {string} targetId - The ID of the affected record.
 * @param {string} details - A description of the action.
 * @param {string} [clientEmail] - Optional fallback email from caller.
 */
function logAuditAction_(actionType, targetId, details, clientEmail) {
  try {
    var ss = getSS_();
    var auditSheet = ss.getSheetByName("Audit Log");
    if (!auditSheet) return; // Fail silently if not set up

    var timestamp = new Date();
    var actor = getActiveUserEmail(typeof clientEmail !== 'undefined' ? clientEmail : undefined) || "Unknown";

    // Sanitize inputs for appendRow
    var safeActionType = String(actionType != null ? actionType : "");
    var safeTargetId = typeof targetId === 'object' ? JSON.stringify(targetId) : String(targetId != null ? targetId : "");
    var safeDetails = typeof details === 'object' ? JSON.stringify(details) : String(details != null ? details : "");

    auditSheet.appendRow([timestamp, actor, safeActionType, safeTargetId, safeDetails]);
  } catch (e) {
    console.error("Failed to log audit action: " + e.message);
  }
}

function getAuditLogs(startDateStr, endDateStr, clientEmail) {
  try {
    var ss = getSS_();
    var user = getUserData_(ss, typeof clientEmail !== 'undefined' ? clientEmail : undefined);
    assertPermission(user, "Settings");

    var auditSheet = ss.getSheetByName("Audit Log");
    if (!auditSheet) return [];

    var data;
    if (typeof auditSheet.getLastRow === "function" && typeof auditSheet.getRange === "function") {
      var lastRow = auditSheet.getLastRow();
      if (lastRow <= 1) return [];
      var maxRowsToRead = 5000;
      var startRow = Math.max(1, lastRow - maxRowsToRead + 1);
      var numRows = lastRow - startRow + 1;
      var rawSlice = auditSheet.getRange(startRow, 1, numRows, 5).getValues();
      data = startRow === 1 ? rawSlice : [["Timestamp", "Actor", "Action", "Target", "Details"]].concat(rawSlice);
    } else {
      data = auditSheet.getDataRange().getValues();
    }
    var logs = [];

    var startDate = parseLocalDateSafe(startDateStr);
    startDate.setHours(0,0,0,0);
    var endDate = parseLocalDateSafe(endDateStr);
    endDate.setHours(23,59,59,999);

    // Skip header
    for (var i = 1; i < data.length; i++) {
    if (!data[i]) continue;
      var rowDate = new Date(data[i][0]);
      if (rowDate >= startDate && rowDate <= endDate) {
        logs.push({
          timestamp: Utilities.formatDate(rowDate, Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss"),
          actor: (data[i] ? String(data[i][1]) : ""),
          actionType: String(data[i][2]),
          targetId: String(data[i][3]),
          details: String(data[i][4])
        });
      }
    }

    // Reverse to show newest first
    return logs.reverse();
  } catch (err) {
    notifyAdminOfError_("getAuditLogs", err);
    throw new Error("Failed to load audit logs: " + err.message);
  }
}

/**
 * Returns the current backend app version for frontend polling.
 * @returns {string} The APP_VERSION.
 */
function getAppVersion(clientEmail) {
  return APP_VERSION;
}

/**
 * Normalizes any Date object or date string ("YYYY-MM-DD", "M/D/YYYY", "MMM d, yyyy", etc.)
 * into a standardized "YYYY-MM-DD" string.
 */
function getStandardizedDateString(dateRaw) {
  if (!dateRaw) return "";
  if (dateRaw instanceof Date) {
    if (isNaN(dateRaw.getTime())) return "";
    return Utilities.formatDate(dateRaw, Session.getScriptTimeZone(), "yyyy-MM-dd");
  }
  var s = String(dateRaw).trim();
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;

  // Support M/D/YYYY or M-D-YYYY
  var parts = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})$/);
  if (parts) {
    var mm = parts[1].length < 2 ? "0" + parts[1] : parts[1];
    var dd = parts[2].length < 2 ? "0" + parts[2] : parts[2];
    return parts[3] + "-" + mm + "-" + dd;
  }

  try {
    var parsed = new Date(s);
    if (!isNaN(parsed.getTime())) {
      return Utilities.formatDate(parsed, Session.getScriptTimeZone(), "yyyy-MM-dd");
    }
  } catch (e) {}
  return "";
}

/**
 * Normalizes a bell schedule color / day type string to "Green", "Blue", "Gold", "No School",
 * or the exact Bell Schedule Name for special schedules (e.g. "FINALS 1-2").
 */
function normalizeBellScheduleColor(colorRaw) {
  if (!colorRaw) return "";
  var c = String(colorRaw).trim().toLowerCase();
  if (c === "none" || c === "clear" || c === "unset" || c === "") return "";
  if (c === "green" || c === "green day" || c === "g") return "Green";
  if (c === "blue" || c === "blue day" || c === "b") return "Blue";
  if (c === "gold" || c === "gold day" || c === "y") return "Gold";
  if (c === "no school" || c === "holiday" || c === "break" || c === "n") return "No School";
  return String(colorRaw).trim();
}

/**
 * Default period start/end clock times (24-hour HH:MM) by day type / bell schedule.
 * Synced automatically from PowerSchool `com.cathedral.subapp.bellscheduletimes` when available,
 * or customizable via Settings["Period Bell Times"].
 */
var DEFAULT_PERIOD_BELL_TIMES = {
  "Green": {
    "0":  { start: "07:00", end: "07:45" },
    "9":  { start: "07:00", end: "07:45" },
    "1":  { start: "07:50", end: "08:35" },
    "10": { start: "08:40", end: "09:05" },
    "2":  { start: "09:10", end: "09:55" },
    "3":  { start: "10:00", end: "10:45" },
    "4":  { start: "10:50", end: "11:35" },
    "5":  { start: "11:40", end: "12:55" },
    "6":  { start: "13:00", end: "13:45" },
    "7":  { start: "13:50", end: "14:35" },
    "8":  { start: "14:40", end: "15:25" }
  },
  "Blue": {
    "0":  { start: "07:00", end: "07:45" },
    "9":  { start: "07:00", end: "07:45" },
    "1":  { start: "07:50", end: "09:15" },
    "10": { start: "09:20", end: "09:50" },
    "2":  { start: "09:55", end: "11:20" },
    "3":  { start: "11:25", end: "13:25" },
    "4":  { start: "13:30", end: "14:55" }
  },
  "Gold": {
    "0":  { start: "07:00", end: "07:45" },
    "9":  { start: "07:00", end: "07:45" },
    "5":  { start: "07:50", end: "09:15" },
    "10": { start: "09:20", end: "09:50" },
    "6":  { start: "09:55", end: "11:20" },
    "7":  { start: "11:25", end: "13:25" },
    "8":  { start: "13:30", end: "14:55" }
  }
};

/**
 * Resolves the PowerSchool Semester Term ID (e.g. "3601" for Semester 1, "3603" for Semester 2)
 * for a given date string.
 */
function resolveTermIdForDate(dateStr, optionalSettings) {
  var settings = optionalSettings || (typeof getSettings_ === "function" ? getSettings_() : {});
  var configuredTerm = String(settings["Term ID"] || "3601").trim();
  var termNum = parseInt(configuredTerm, 10);
  var yearPrefix = !isNaN(termNum) && termNum >= 100 ? Math.floor(termNum / 100) : 36;
  var sem1Term = String(yearPrefix * 100 + 1);
  var sem2Term = String(yearPrefix * 100 + 3);

  if (!dateStr) return configuredTerm;
  var isoDate = typeof getStandardizedDateString === "function" ? getStandardizedDateString(dateStr) : String(dateStr).trim();
  if (!isoDate || !/^\d{4}-\d{2}-\d{2}$/.test(isoDate)) {
    return configuredTerm;
  }

  var sem2Start = String(settings["Semester 2 Start Date"] || "").trim();
  if (sem2Start && /^\d{4}-\d{2}-\d{2}$/.test(sem2Start)) {
    return isoDate >= sem2Start ? sem2Term : sem1Term;
  }

  var month = parseInt(isoDate.split("-")[1], 10);
  if (month >= 1 && month <= 7) {
    return sem2Term;
  }
  return sem1Term;
}

/**
 * Merges period lists from a teacher's SCHEDULE_BY_TERM map for targetTermId
 * together with any full-year term periods (e.g. "3603" + "3600").
 * Returns a deduplicated, sorted array of normalized join periods, or null if
 * neither targetTermId nor fullYearTerm exists in byTermMap.
 */
function mergeSchedulePeriodsForTerm(byTermMap, targetTermId) {
  if (!byTermMap || typeof byTermMap !== "object") return null;
  var cleanTarget = String(targetTermId || "").trim();
  var termNum = parseInt(cleanTarget, 10);
  var fullYearTerm = (!isNaN(termNum) && termNum >= 100)
    ? String(Math.floor(termNum / 100) * 100)
    : "";
  var hasTarget = Boolean(cleanTarget && Array.isArray(byTermMap[cleanTarget]));
  var hasFullYear = Boolean(fullYearTerm && fullYearTerm !== cleanTarget && Array.isArray(byTermMap[fullYearTerm]));
  if (!hasTarget && !hasFullYear) return null;
  var merged = [];
  var seen = {};
  var addList = function(list) {
    if (!Array.isArray(list)) return;
    for (var i = 0; i < list.length; i++) {
      var p = (typeof getScheduleJoinPeriod === "function") ? getScheduleJoinPeriod(list[i]) : String(list[i] || "").trim();
      if (p && !seen[p]) {
        seen[p] = true;
        merged.push(p);
      }
    }
  };
  if (hasTarget) addList(byTermMap[cleanTarget]);
  if (hasFullYear) addList(byTermMap[fullYearTerm]);
  merged.sort(function(a, b) {
    var nA = parseInt(a, 10);
    var nB = parseInt(b, 10);
    if (!isNaN(nA) && !isNaN(nB)) return nA - nB;
    return a < b ? -1 : (a > b ? 1 : 0);
  });
  return merged;
}

/**
 * Parses a staff member's raw Duty string into separate Semester 1 (s1) and Semester 2 (s2) period arrays.
 * Plain legacy strings without semester prefixes (e.g. "2" or "1, 5") apply to both S1 and S2.
 */
function parseStaffDutyBySemester(rawDutyStr) {
  var raw = String(rawDutyStr === undefined || rawDutyStr === null ? "" : rawDutyStr).replace(/^'+/, "").trim();
  if (!raw) return { s1: [], s2: [] };

  var cleanList = function(str) {
    return String(str || "")
      .split(",")
      .map(function(d) { return String(d || "").replace(/^'+/, "").trim(); })
      .filter(function(d) { return d !== ""; });
  };

  if (!/(?:^|[|;/])\s*(?:S[12]|Sem(?:ester)?\s*[12]|\d{4})\s*[:=]/i.test(raw)) {
    var both = cleanList(raw);
    return { s1: both.slice(), s2: both.slice() };
  }

  var segments = raw.split(/[|;/]+/);
  var s1 = [];
  var s2 = [];
  for (var i = 0; i < segments.length; i++) {
    var seg = String(segments[i] || "").trim();
    var m = seg.match(/^(S1|S2|Sem(?:ester)?\s*1|Sem(?:ester)?\s*2|\d{4})\s*[:=]\s*(.*)$/i);
    if (m) {
      var keyRaw = m[1].replace(/\s+/g, "").toUpperCase();
      var vals = cleanList(m[2]);
      if (keyRaw === "S1" || keyRaw === "SEM1" || keyRaw === "SEMESTER1") {
        s1 = vals;
      } else if (keyRaw === "S2" || keyRaw === "SEM2" || keyRaw === "SEMESTER2") {
        s2 = vals;
      } else if (/^\d{4}$/.test(keyRaw)) {
        var termNum = parseInt(keyRaw, 10);
        if (termNum % 100 === 2 || termNum % 100 === 3) {
          s2 = vals;
        } else {
          s1 = vals;
        }
      }
    }
  }
  return { s1: s1, s2: s2 };
}

/**
 * Formats Semester 1 and Semester 2 duty period lists into the canonical Staff Roster Duty string
 * ("S1:<periods> | S2:<periods>", or "" if both semesters have no assigned sub duties).
 */
function formatStaffDutyBySemester(s1Input, s2Input) {
  var normalizeArr = function(input) {
    var arr = Array.isArray(input) ? input : (input ? String(input).split(",") : []);
    var seen = {};
    var out = [];
    for (var i = 0; i < arr.length; i++) {
      var v = String(arr[i] === undefined || arr[i] === null ? "" : arr[i]).replace(/^'+/, "").trim();
      if (v && !seen[v]) {
        seen[v] = true;
        out.push(v);
      }
    }
    out.sort(function(a, b) {
      var nA = parseInt(a, 10);
      var nB = parseInt(b, 10);
      if (!isNaN(nA) && !isNaN(nB)) return nA - nB;
      return a < b ? -1 : (a > b ? 1 : 0);
    });
    return out;
  };

  var s1Clean = normalizeArr(s1Input);
  var s2Clean = normalizeArr(s2Input);
  if (s1Clean.length === 0 && s2Clean.length === 0) return "";
  return "S1:" + s1Clean.join(", ") + " | S2:" + s2Clean.join(", ");
}

/**
 * Resolves a staff member's sub duty period(s) for a specific date (or active semester term if dateRaw is omitted).
 * Supports both plain duty strings (e.g. "3" or "2, 5") and semester-prefixed strings
 * (e.g. "S1:2 | S2:7", "S1: | S2:7", "3601:2 | 3603:7").
 */
function resolveStaffDutyForDate(rawDutyStr, dateRaw, optionalSettings) {
  var raw = String(rawDutyStr === undefined || rawDutyStr === null ? "" : rawDutyStr).trim();
  if (!raw) return "";
  if (!/(?:^|[|;/])\s*(?:S[12]|Sem(?:ester)?\s*[12]|\d{4})\s*[:=]/i.test(raw)) {
    return raw;
  }
  var settings = optionalSettings || (typeof getSettings_ === "function" ? getSettings_() : {});
  var targetTerm = (typeof resolveTermIdForDate === "function")
    ? String(resolveTermIdForDate(dateRaw, settings) || "").trim()
    : String(settings["Term ID"] || "3601").trim();
  var termNum = parseInt(targetTerm, 10);
  var isSem2 = (!isNaN(termNum) && (termNum % 100 === 2 || termNum % 100 === 3));
  var targetSemKey = isSem2 ? "S2" : "S1";

  var segments = raw.split(/[|;/]+/);
  var parsedByKey = {};
  for (var i = 0; i < segments.length; i++) {
    var seg = String(segments[i] || "").trim();
    var m = seg.match(/^(S1|S2|Sem(?:ester)?\s*1|Sem(?:ester)?\s*2|\d{4})\s*[:=]\s*(.*)$/i);
    if (m) {
      var keyRaw = m[1].replace(/\s+/g, "").toUpperCase();
      var val = String(m[2] || "").trim();
      if (keyRaw === "S1" || keyRaw === "SEM1" || keyRaw === "SEMESTER1") {
        parsedByKey["S1"] = val;
      } else if (keyRaw === "S2" || keyRaw === "SEM2" || keyRaw === "SEMESTER2") {
        parsedByKey["S2"] = val;
      } else {
        parsedByKey[keyRaw] = val;
      }
    }
  }

  if (targetTerm && Object.prototype.hasOwnProperty.call(parsedByKey, targetTerm)) {
    return parsedByKey[targetTerm];
  }
  if (Object.prototype.hasOwnProperty.call(parsedByKey, targetSemKey)) {
    return parsedByKey[targetSemKey];
  }
  return "";
}

/**
 * Resolves the exact start and end clock times for a specific date and period
 * using the day's Bell Schedule (from PowerSchool or Settings) and Day Color.
 *
 * @return {Object|null} { startTime: "HH:MM", endTime: "HH:MM", startLocalStr: "YYYYMMDDTHHMM00", endLocalStr: "YYYYMMDDTHHMM00", startDateObj: Date, endDateObj: Date, scheduleName: string }
 */
function getPeriodTimeRangeForDate(dateStr, period, optionalDateColors, optionalSettings) {
  if (!dateStr || period === undefined || period === null || String(period).trim() === "") return null;

  var isoDate = typeof getStandardizedDateString === "function" ? getStandardizedDateString(dateStr) : String(dateStr).trim();
  if (!isoDate || !/^\d{4}-\d{2}-\d{2}$/.test(isoDate)) return null;

  var settings = optionalSettings || (typeof getSettings_ === "function" ? getSettings_() : {});
  var dateColors = optionalDateColors || (typeof getDateColorsCached_ === "function" ? getDateColorsCached_() : {});
  var dayColor = (dateColors && dateColors[isoDate]) ? String(dateColors[isoDate]).trim() : "Green";
  if (dayColor === "No School") return null;

  var bellTimesMap = DEFAULT_PERIOD_BELL_TIMES;
  if (settings && settings["Period Bell Times"]) {
    try {
      var parsed = JSON.parse(settings["Period Bell Times"]);
      if (parsed && typeof parsed === "object") {
        bellTimesMap = parsed;
      }
    } catch (e) {
      // fallback to DEFAULT_PERIOD_BELL_TIMES
    }
  }

  var scheduleName = dayColor;
  if (typeof getDateBellScheduleNamesCached_ === "function") {
    var cachedSchedMap = getDateBellScheduleNamesCached_();
    if (cachedSchedMap && cachedSchedMap[isoDate] && bellTimesMap[cachedSchedMap[isoDate]]) {
      scheduleName = cachedSchedMap[isoDate];
    }
  }
  if (scheduleName === dayColor && settings && settings["Date Bell Schedule Names"]) {
    try {
      var dateSchedMap = JSON.parse(settings["Date Bell Schedule Names"]);
      if (dateSchedMap && dateSchedMap[isoDate] && bellTimesMap[dateSchedMap[isoDate]]) {
        scheduleName = dateSchedMap[isoDate];
      }
    } catch (e) {
      // ignore
    }
  }

  var schedTimes = bellTimesMap[scheduleName] || bellTimesMap[dayColor] || DEFAULT_PERIOD_BELL_TIMES[dayColor] || DEFAULT_PERIOD_BELL_TIMES["Green"];
  if (!schedTimes) return null;

  var normP = parsePeriod(period);
  var timeEntry = schedTimes[normP] || (normP === "0" ? schedTimes["9"] : (normP === "9" ? schedTimes["0"] : null));
  if (!timeEntry && DEFAULT_PERIOD_BELL_TIMES[dayColor]) {
    timeEntry = DEFAULT_PERIOD_BELL_TIMES[dayColor][normP];
  }
  if (!timeEntry && DEFAULT_PERIOD_BELL_TIMES["Green"]) {
    timeEntry = DEFAULT_PERIOD_BELL_TIMES["Green"][normP];
  }
  if (!timeEntry || !timeEntry.start || !timeEntry.end) return null;

  var startMatch = String(timeEntry.start).trim().match(/^(\d{1,2}):(\d{2})$/);
  var endMatch = String(timeEntry.end).trim().match(/^(\d{1,2}):(\d{2})$/);
  if (!startMatch || !endMatch) return null;

  var dParts = isoDate.split("-");
  var yr = parseInt(dParts[0], 10);
  var mo = parseInt(dParts[1], 10);
  var dy = parseInt(dParts[2], 10);

  var sh = parseInt(startMatch[1], 10);
  var sm = parseInt(startMatch[2], 10);
  var eh = parseInt(endMatch[1], 10);
  var em = parseInt(endMatch[2], 10);

  var pad2 = function(n) { return n < 10 ? "0" + n : String(n); };
  var ymd = String(yr) + pad2(mo) + pad2(dy);
  var startLocalStr = ymd + "T" + pad2(sh) + pad2(sm) + "00";
  var endLocalStr = ymd + "T" + pad2(eh) + pad2(em) + "00";

  var startDateObj = new Date(yr, mo - 1, dy, sh, sm, 0);
  var endDateObj = new Date(yr, mo - 1, dy, eh, em, 0);

  var fmt12 = function(h, m) {
    var h12 = h === 0 ? 12 : (h > 12 ? h - 12 : h);
    return String(h12) + ":" + pad2(m);
  };

  return {
    startTime: pad2(sh) + ":" + pad2(sm),
    endTime: pad2(eh) + ":" + pad2(em),
    displayRange: fmt12(sh, sm) + "-" + fmt12(eh, em),
    startLocalStr: startLocalStr,
    endLocalStr: endLocalStr,
    startDateObj: startDateObj,
    endDateObj: endDateObj,
    scheduleName: scheduleName,
    dayColor: dayColor
  };
}

/**
 * Step 1 of 2-Step Manual Login:
 * Validates that rawEmail belongs to an active non-Admin staff member in Staff Roster,
 * generates a 6-digit verification code (valid for 10 minutes), stores it in ScriptCache,
 * and emails the verification code to the staff member.
 * Admin accounts are strictly required to sign in via Google Workspace SSO.
 */
function requestLoginVerificationCode(rawEmail) {
  try {
    var targetEmail = String(rawEmail || "").trim().toLowerCase();
    if (!targetEmail || targetEmail.indexOf("@") <= 0) {
      return { success: false, error: "Please enter a valid staff email address." };
    }

    var ss = getSS_();
    var rosterData = getRosterDataCached_(ss);
    var name = null;
    var role = null;

    for (var i = 1; i < rosterData.length; i++) {
      if (!rosterData[i] || rosterData[i].length < 2) continue;
      var rowEmail = String(rosterData[i][1] || "").trim().toLowerCase();
      if (rowEmail === targetEmail) {
        name = String(rosterData[i][0] || "").trim();
        role = rosterData[i][2] ? String(rosterData[i][2]).trim() : "Teacher";
        break;
      }
    }

    if (!name) {
      return { success: false, error: "Access Denied: Please Contact Technology@gocathedral.com" };
    }

    if (isPrivilegedSsoRole_(role)) {
      logAuditAction_("LOGIN_OTP_BLOCKED_PRIVILEGED", targetEmail, "Blocked manual login OTP request for privileged role: " + role);
      return {
        success: false,
        error: PRIVILEGED_SSO_ERROR_MSG
      };
    }

    var cache = CacheService.getScriptCache();
    var rateKey = "LOGIN_OTP_RATE_" + targetEmail;
    var now = Date.now();
    var rateRecord = null;
    try {
      var rawRateJson = cache.get(rateKey);
      if (rawRateJson) {
        rateRecord = JSON.parse(rawRateJson);
      }
    } catch (rateParseErr) {
      rateRecord = null;
    }

    if (rateRecord && rateRecord.lastSentAt && (now - rateRecord.lastSentAt) < LOGIN_OTP_COOLDOWN_MS) {
      var waitSec = Math.ceil((LOGIN_OTP_COOLDOWN_MS - (now - rateRecord.lastSentAt)) / 1000);
      return {
        success: false,
        error: "Please wait " + waitSec + " seconds before requesting another verification code."
      };
    }

    if (rateRecord && rateRecord.windowStart && (now - rateRecord.windowStart) < LOGIN_OTP_WINDOW_MS && rateRecord.count >= LOGIN_OTP_MAX_PER_HOUR) {
      logAuditAction_("LOGIN_OTP_RATE_LIMITED", targetEmail, "Hourly OTP send limit reached.");
      return {
        success: false,
        error: "Too many verification code requests. Please try again later."
      };
    }

    var codeNum = Math.floor(100000 + Math.random() * 900000);
    var codeStr = String(codeNum);
    var cacheKey = "LOGIN_OTP_" + targetEmail;
    var otpPayload = JSON.stringify({
      code: codeStr,
      attempts: 0,
      createdAt: now
    });
    cache.put(cacheKey, otpPayload, 600); // 10 minutes TTL

    var settings = getSettings_(ss);
    var safeNameHtml = (typeof escapeHtmlServer_ === "function") ? escapeHtmlServer_(name) : name;
    var subject = "Cathedral Sub App - Your Login Verification Code (" + codeStr + ")";
    var plainBody =
      "Hello " + name + ",\n\n" +
      "Your 6-digit verification code to sign in to the Cathedral Sub Coverage App is:\n\n" +
      codeStr + "\n\n" +
      "This code will expire in 10 minutes.\n\n" +
      "If you did not request this code, you can safely ignore this email.";

    var htmlBody =
      '<div style="font-family: Arial, sans-serif; max-width: 480px; margin: 0 auto; padding: 24px; border: 1px solid #e5e7eb; border-radius: 12px; color: #1f2937;">' +
        '<h2 style="color: #002147; margin-top: 0;">Cathedral Sub Coverage</h2>' +
        '<p>Hello <strong>' + safeNameHtml + '</strong>,</p>' +
        '<p>Use the 6-digit verification code below to complete your sign-in:</p>' +
        '<div style="background-color: #f3f4f6; border-radius: 8px; padding: 16px; text-align: center; margin: 20px 0;">' +
          '<span style="font-size: 28px; font-weight: bold; letter-spacing: 6px; color: #002147;">' + codeStr + '</span>' +
        '</div>' +
        '<p style="font-size: 13px; color: #6b7280;">This code will expire in 10 minutes. If you did not request this code, please ignore this email.</p>' +
      '</div>';

    sendEmailHelper_(targetEmail, subject, plainBody, { htmlBody: htmlBody }, settings);
    var withinWindow = Boolean(rateRecord && rateRecord.windowStart && (now - rateRecord.windowStart) < LOGIN_OTP_WINDOW_MS);
    var nextRate = {
      lastSentAt: now,
      windowStart: withinWindow ? rateRecord.windowStart : now,
      count: withinWindow ? ((rateRecord.count || 0) + 1) : 1
    };
    cache.put(rateKey, JSON.stringify(nextRate), 3600);
    logAuditAction_("LOGIN_OTP_SENT", targetEmail, "Sent 6-digit login verification code.");

    return {
      success: true,
      email: targetEmail,
      message: "A 6-digit verification code has been sent to " + targetEmail + "."
    };
  } catch (e) {
    console.error("Error in requestLoginVerificationCode: " + e.message);
    return { success: false, error: "Failed to send verification code: " + e.message };
  }
}

/**
 * Step 2 of 2-Step Manual Login:
 * Verifies the 6-digit code sent to rawEmail and returns a cryptographically signed session token.
 * Enforces a maximum of 5 attempts per code and blocks Admin accounts from manual login.
 */
function verifyLoginCode(rawEmail, rawCode) {
  try {
    var targetEmail = String(rawEmail || "").trim().toLowerCase();
    var submittedCode = String(rawCode || "").replace(/\s+/g, "");
    if (!targetEmail || targetEmail.indexOf("@") <= 0) {
      return { success: false, error: "Invalid email address." };
    }
    if (!/^\d{6}$/.test(submittedCode)) {
      return { success: false, error: "Please enter a valid 6-digit verification code." };
    }

    var ss = getSS_();
    var rosterData = getRosterDataCached_(ss);
    var name = null;
    var role = null;

    for (var i = 1; i < rosterData.length; i++) {
      if (!rosterData[i] || rosterData[i].length < 2) continue;
      var rowEmail = String(rosterData[i][1] || "").trim().toLowerCase();
      if (rowEmail === targetEmail) {
        name = String(rosterData[i][0] || "").trim();
        role = rosterData[i][2] ? String(rosterData[i][2]).trim() : "Teacher";
        break;
      }
    }

    if (!name) {
      return { success: false, error: "Access Denied: Please Contact Technology@gocathedral.com" };
    }

    if (isPrivilegedSsoRole_(role)) {
      logAuditAction_("LOGIN_OTP_BLOCKED_PRIVILEGED", targetEmail, "Blocked manual login OTP verification for privileged role: " + role);
      return {
        success: false,
        error: PRIVILEGED_SSO_ERROR_MSG
      };
    }

    var cache = CacheService.getScriptCache();
    var cacheKey = "LOGIN_OTP_" + targetEmail;
    var rawOtpJson = cache.get(cacheKey);
    if (!rawOtpJson) {
      return {
        success: false,
        error: "Verification code expired or not found. Please request a new code."
      };
    }

    var otpRecord = null;
    try {
      otpRecord = JSON.parse(rawOtpJson);
    } catch (parseErr) {
      cache.remove(cacheKey);
      return {
        success: false,
        error: "Verification code invalid. Please request a new code."
      };
    }

    var attempts = (otpRecord && typeof otpRecord.attempts === "number") ? otpRecord.attempts : 0;
    if (attempts >= 5) {
      cache.remove(cacheKey);
      logAuditAction_("LOGIN_OTP_LOCKED", targetEmail, "Exceeded maximum OTP verification attempts.");
      return {
        success: false,
        error: "Too many incorrect attempts. Please request a new verification code."
      };
    }

    if (!otpRecord || String(otpRecord.code) !== submittedCode) {
      otpRecord.attempts = attempts + 1;
      if (otpRecord.attempts >= 5) {
        cache.remove(cacheKey);
        logAuditAction_("LOGIN_OTP_LOCKED", targetEmail, "Exceeded maximum OTP verification attempts.");
        return {
          success: false,
          error: "Too many incorrect attempts. Please request a new verification code."
        };
      }
      cache.put(cacheKey, JSON.stringify(otpRecord), 600);
      return {
        success: false,
        error: "Invalid verification code (" + (5 - otpRecord.attempts) + " attempts remaining)."
      };
    }

    // Success: consume OTP so it cannot be reused and issue a signed session token
    cache.remove(cacheKey);
    var authToken = createSignedAuthToken_(targetEmail);
    logAuditAction_("LOGIN_OTP_VERIFIED", targetEmail, "Verified 6-digit email code for manual login.");

    return {
      success: true,
      email: targetEmail,
      authToken: authToken
    };
  } catch (e) {
    console.error("Error in verifyLoginCode: " + e.message);
    return { success: false, error: "Verification failed: " + e.message };
  }
}



