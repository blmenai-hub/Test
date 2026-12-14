// ============================================================
// QUIZ BACKEND - step 6: groups G1/G2/G3, options A-E, save points
//
// After pasting this over the old code:
//   1. Choose "setup" in the function list and click Run.
//      Google will ask for permission to use Drive: allow it
//      (Advanced > Go to project). setup keeps your passwords.
//   2. Deploy > Manage deployments > pencil icon > Version: New version > Deploy.
//   3. The Sheet has a "Groups" tab (password + schema of G1, G2, G3) and a "Bank" tab
//      (the 24 questions). Put your own teacher password in the Settings tab (teacher_password).
//   4. New: a "Savepoints" tab, and two new columns at the end of the Students tab (group, saved_answers).
// ============================================================

const SUBMIT_GRACE_MS = 15000;        // a slow laptop may still submit this long after the end
const AUTO_RELEASE_DELAY_MS = 10000;  // grades appear this long after the end if nobody is locked
const INVALID_SESSION = "Your session is no longer valid. Please join again.";
const ALREADY_JOINED = "This name is already connected. If it is you, wait 15 seconds and join again. " +
  "If another student has exactly the same name, add your middle name or an initial.";
const ONLINE_MS = 15000;              // "online" = the page asked the server in the last 15 seconds

// The instructions shown in the waiting room. One per line in the Settings tab, separated by |
// {questions}, {minutes} and {points} are replaced by the real numbers.
const DEFAULT_INSTRUCTIONS =
  "This test has {questions} questions and lasts {minutes} minutes. It is marked out of {points} points. | " +
  "Each question may have one correct answer or several. Tick every answer you think is correct. | " +
  "A question counts only if you tick exactly the right answers, no more and no less. Otherwise it scores 0, with no penalty. | " +
  "Stay in fullscreen until you submit. If you leave fullscreen, switch tab or click outside this page, your test is locked and your teacher decides what happens. | " +
  "Your answers are saved as you go. Your grade appears on your screen when your teacher releases the results.";

// Column numbers of the Students tab (1 = column A)
const COL = { JOINED: 1, FIRST: 2, LAST: 3, TOKEN: 4, STATUS: 5, SESSION: 6,
              PAPER: 7, ANSWERS: 8, SCORE: 9, SUBMITTED: 10, LOCKED: 11, GROUP: 12, SAVED: 13 };
const STUDENT_HEADER = ["joined_at", "first_name", "last_name", "token", "status", "session",
                        "paper", "answers", "score", "submitted_at", "locked", "group", "saved_answers"];
const SAVE_EVERY_MS = 45000;          // a save point is taken about this often while a test is on


// ============================================================
// SETUP (run from the editor; safe to run many times)
// ============================================================
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  let settings = ss.getSheetByName("Settings");
  if (!settings) {
    settings = ss.insertSheet("Settings");
    settings.getRange("A1:B1").setValues([["key", "value"]]);
  }
  // Adds a setting only if it is missing, so values you changed are kept.
  ensureSetting_(settings, "teacher_password", "CHANGE-ME-teacher");  // only you know it (student passwords are in the Groups tab)
  ensureSetting_(settings, "test_minutes", 40);                       // length of the test
  ensureSetting_(settings, "countdown_seconds", 10);                  // pause between Start and question 1
  ensureSetting_(settings, "questions_per_student", 20);              // at most this many questions per student (a test with fewer gives them all)
  ensureSetting_(settings, "total_points", 8);                        // the test is marked out of this
  ensureSetting_(settings, "university", "University of Algiers 1");  // the next 5 are shown in the waiting room
  ensureSetting_(settings, "faculty", "Faculty of Science");
  ensureSetting_(settings, "department", "Department of Computer Science");
  ensureSetting_(settings, "course", "Advanced Databases");
  ensureSetting_(settings, "test_title", "Second test");
  ensureSetting_(settings, "instructions", DEFAULT_INSTRUCTIONS);     // separated by |

  let students = ss.getSheetByName("Students");
  if (!students) students = ss.insertSheet("Students");
  students.getRange(1, 1, 1, STUDENT_HEADER.length).setValues([STUDENT_HEADER]);

  ensureTestTabs_(ss);
  ensureTab_(ss, "Results", ["group", "first_name", "last_name", "grade", "out_of", "percent", "status", "submitted_at"]);
  ensureTab_(ss, "Log", ["time", "session", "id", "name", "event", "detail"]);
  ensureTab_(ss, "Savepoints", SAVEPOINT_HEADER);

  const props = props_();
  if (!props.getProperty("sessionId")) props.setProperty("sessionId", Utilities.getUuid());

  DriveApp.getRootFolder();   // makes Google ask now for permission to use Drive
}

const SAVEPOINT_HEADER = ["time", "group", "session", "event", "students", "with_answers", "submitted", "locked"];

function ensureTab_(ss, name, header) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.getRange(1, 1, 1, header.length).setValues([header]);
  }
  return sheet;
}

// The Groups tab (password and schema of each group) and the Bank tab (the questions of every group).
// They are created and filled with the 3 tests only if they do not exist yet: your own edits are never touched.
function ensureTestTabs_(ss) {
  if (ss.getSheetByName("Groups") && ss.getSheetByName("Bank")) return;
  writeTests_(ss);
}

// Run this from the editor to put the 3 original tests back (it OVERWRITES the Groups and Bank tabs).
function loadTests() {
  writeTests_(SpreadsheetApp.getActiveSpreadsheet());
  clearInfoCache_();
}

function writeTests_(ss) {
  const groups = ss.getSheetByName("Groups") || ss.insertSheet("Groups");
  const bank = ss.getSheetByName("Bank") || ss.insertSheet("Bank");
  const g = [["group", "password", "schema"]];
  const b = [["group", "question", "option_a", "option_b", "option_c", "option_d", "option_e", "correct"]];
  Object.keys(TESTS_SEED).forEach(function (name) {
    const t = TESTS_SEED[name];
    g.push([name, t.password, t.schema]);
    t.questions.forEach(function (q) {
      b.push([name, q.text].concat(["A", "B", "C", "D", "E"].map(function (l) { return q.options[l] || ""; }), [q.correct.join(",")]));
    });
  });
  // Plain-text format first, so Sheets never turns "10" into a number or "=..." into a formula.
  groups.clear(); bank.clear();
  groups.getRange(1, 1, g.length, 3).setNumberFormat("@").setValues(g);
  bank.getRange(1, 1, b.length, 8).setNumberFormat("@").setValues(b);
  groups.setColumnWidth(3, 620); groups.getRange(2, 3, g.length - 1, 1).setWrap(true);
  bank.setColumnWidth(2, 420);
  for (let c = 3; c <= 7; c++) bank.setColumnWidth(c, 300);
  bank.getRange(2, 2, b.length - 1, 6).setWrap(true);
}


// ============================================================
// ENTRY POINT: every request to the web app URL arrives here
// ============================================================
function doGet(e) {
  const p = e.parameter || {};
  let out;
  try {
    switch (p.action) {
      case "ping":      out = { ok: true, serverTime: Date.now() }; break;
      // --- students ---
      case "info":      out = info_(); break;
      case "join":      out = join_(p.password, p.first, p.last, p.group); break;
      case "poll":      out = poll_(p.token, p.fs); break;
      case "sheet":     out = sheet_(p.token); break;
      case "questions": out = questions_(p.token); break;
      case "save":      out = storeAnswers_(p.token, p.a, p.seq, false); break;
      case "submit":    out = storeAnswers_(p.token, p.a, p.seq, true); break;
      case "lock":      out = lock_(p.token, p.reason); break;
      // --- teacher (need the teacher password) ---
      case "who":       out = who_(p.teacherPassword); break;
      case "check":     out = check_(p.teacherPassword); break;
      case "setgroup":  out = setgroup_(p.teacherPassword, p.group); break;
      case "start":     out = start_(p.teacherPassword); break;
      case "unlock":    out = unlock_(p.teacherPassword, p.id); break;
      case "release":   out = release_(p.teacherPassword, p.force); break;
      case "savepoint": out = savepoint_(p.teacherPassword); break;
      case "restore":   out = restore_(p.teacherPassword); break;
      case "pages":     out = pages_(p.teacherPassword); break;
      case "reset":     out = reset_(p.teacherPassword); break;
      default:          out = { ok: false, error: "Unknown action" };
    }
  } catch (err) {
    out = { ok: false, error: String(err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out))
    .setMimeType(ContentService.MimeType.JSON);
}


// ============================================================
// STUDENT ACTIONS
// ============================================================

// A student enters the board password and their name.
// One row per student: if the same name joins again (a closed page, a second click),
// the existing row is reused and only the ticket (token) is replaced.
function join_(password, first, last, group) {
  // The check happens HERE, on the server: the page never contains any password.
  // Only the group the teacher opened accepts students, and only with that group's password.
  const open = activeGroup_();
  if (!open) return { ok: false, error: "Your teacher has not opened a test yet. Please wait." };
  // The student says which group they are in. (An older page that sends no group is still accepted.)
  if (group !== undefined) {
    const want = String(group || "").trim().toUpperCase();
    if (!want) return { ok: false, error: "Please choose your group." };
    if (!findGroup_(want)) return { ok: false, error: "Unknown group " + want + ". Choose your group in the list." };
    if (want !== open) return { ok: false, error: "Group " + want + " is not open now. Your teacher is running another group: wait for your turn, or check that you chose your own group." };
  }
  const mine = findGroup_(open);
  if (!mine || !normPw_(mine.password)) return { ok: false, error: "No password is set for group " + open + ". Tell your teacher." };
  if (normPw_(password) !== normPw_(mine.password)) {
    const other = readGroups_().some(function (g) { return g.group !== open && normPw_(g.password) === normPw_(password); });
    return { ok: false, error: other ? "That password is for another group, which is not open yet. Ask your teacher." : "Wrong password" };
  }
  first = clean_(first);
  last = clean_(last);
  if (!first || !last) return { ok: false, error: "First name and last name are required" };
  const late = { ok: false, error: "The test has already started. Please tell your teacher." };
  if (state_().phase !== "waiting") return late;

  const token = Utilities.getUuid();   // this student's private ticket
  const sid = getSession_();
  const cache = CacheService.getScriptCache();
  let row;

  const lock = LockService.getScriptLock();   // 30 students at once: queue, don't collide
  lock.waitLock(20000);
  try {
    if (state_().phase !== "waiting") return late;   // Start may have been pressed while we waited
    const sheet = studentsSheet_();

    // Is this student already in the list? (same group, same name; capitals and accents do not matter)
    let existing = 0, oldToken = "";
    const n = sheet.getLastRow() - 1;
    if (n > 0) {
      const v = sheet.getRange(2, COL.FIRST, n, COL.SESSION - COL.FIRST + 1).getValues();   // columns B..F
      const wantFirst = normName_(first), wantLast = normName_(last);
      for (let i = v.length - 1; i >= 0; i--) {
        if (v[i][COL.SESSION - COL.FIRST] === sid && normName_(v[i][0]) === wantFirst && normName_(v[i][1]) === wantLast) {
          existing = i + 2;
          oldToken = String(v[i][COL.TOKEN - COL.FIRST]);
          first = String(v[i][0]); last = String(v[i][1]);     // keep the spelling already in the list
          break;
        }
      }
    }

    if (existing) {
      // Someone is using this name right now: refuse. Otherwise the old page is gone: take over its row.
      const seen = cache.get("seen:" + oldToken);
      if (seen && Date.now() - Number(seen.split("|")[0]) < ONLINE_MS) return { ok: false, error: ALREADY_JOINED };
      sheet.getRange(existing, COL.TOKEN).setValue(token);
      cache.removeAll(["t:" + oldToken, "row:" + oldToken, "seen:" + oldToken]);
      row = existing;
    } else {
      sheet.appendRow([new Date(), first, last, token, "waiting", sid, "", "", "", "", "", open, ""]);
      row = sheet.getLastRow();
    }
  } finally {
    lock.releaseLock();
  }

  // The cache is a fast memory (6 hours max). It saves reading the whole Sheet on every request.
  cache.putAll({
    ["t:" + token]: JSON.stringify({ first: first, last: last, session: sid }),
    ["row:" + token]: String(row)
  }, 21600);
  return { ok: true, token: token };
}

// Every few seconds each student's page asks: "what is happening?"
// fs is "1" when the student's browser is in fullscreen.
function poll_(token, fs) {
  const who = lookupToken_(token);
  if (!who) return { ok: false, error: INVALID_SESSION };
  const cache = CacheService.getScriptCache();
  cache.put("seen:" + token, Date.now() + "|" + (fs === "1" ? 1 : 0), 60);   // "online just now"

  let st = state_();
  maybeCheckpoint_(st);                                          // keeps the Sheet up to date with the answers
  // Time is up and nobody is locked: the first student to ask after the end triggers the release.
  if (!st.released && st.startAt && st.locks === 0 && st.serverTime >= st.endAt + AUTO_RELEASE_DELAY_MS) {
    finalize_(false, false);
    st = state_();
  }
  const got = cache.getAll(["lock:" + token, "final:" + token, "result:" + token]);
  let result = null;
  if (st.released) result = got["result:" + token] ? JSON.parse(got["result:" + token]) : resultFromSheet_(token);

  return Object.assign({
    ok: true, first: who.first, last: who.last,
    locked: !!got["lock:" + token], submitted: !!got["final:" + token], result: result
  }, st);
}

// The database schema of the student's group. Only for a student who joined (so it needs the group password).
function sheet_(token) {
  if (!lookupToken_(token)) return { ok: false, error: INVALID_SESSION };
  const open = activeGroup_();
  const g = open ? findGroup_(open) : null;
  return { ok: true, group: open, schema: g ? String(g.schema) : "" };
}

// The student's own questions (without the answers). Only while the test is running.
function questions_(token) {
  const who = lookupToken_(token);
  if (!who) return { ok: false, error: INVALID_SESSION };
  const st = state_();
  if (st.phase === "waiting" || st.phase === "countdown") return { ok: false, error: "The test has not started yet." };
  if (st.released || !withinTest_(st)) return { ok: false, error: "The test is over." };

  const cache = CacheService.getScriptCache();
  const got = cache.getAll(["lock:" + token, "paperv:" + token, "ans:" + token, "final:" + token, "cp:alive"]);
  if (got["lock:" + token]) return { ok: false, locked: true, error: "Your test is locked." };

  let shown = got["paperv:" + token] ? JSON.parse(got["paperv:" + token]) : null;
  if (!shown) {
    const paper = paperFor_(token);
    if (!paper) return { ok: false, error: "No questions were prepared for you. Tell your teacher." };
    shown = stripAnswers_(paper);
    cache.put("paperv:" + token, JSON.stringify(shown), 21600);
  }
  let saved = "", seq = 0, submitted = !!got["final:" + token];
  if (got["ans:" + token]) {
    const c = JSON.parse(got["ans:" + token]);
    saved = c.a; seq = c.seq || 0;
  } else if (!got["cp:alive"]) {                                 // the cache looks emptied: the save point in the Sheet still has the answers
    const kept = savedFromSheet_(token);
    saved = kept.a; submitted = submitted || kept.final;
  }
  // seq: the page numbers its saves; after a refresh it must carry on from here, or the server would ignore its new answers.
  return { ok: true, questions: shown, saved: saved, seq: seq, submitted: submitted };
}

// "save" = autosave while answering. "submit" = the student is finished.
// a is one character per question: the ticked options as a base-32 bit mask, or "-" for none.
function storeAnswers_(token, a, seq, isFinal) {
  const who = lookupToken_(token);
  if (!who) return { ok: false, error: INVALID_SESSION };
  const st = state_();
  if (st.released) return { ok: false, released: true, error: "The results have already been released." };
  if (!withinTest_(st)) return { ok: false, error: "The test is not running." };

  const cache = CacheService.getScriptCache();
  const got = cache.getAll(["lock:" + token, "final:" + token, "ans:" + token, "paperv:" + token]);
  if (got["lock:" + token]) return { ok: false, locked: true, error: "Your test is locked." };
  if (got["final:" + token]) return { ok: true, already: true };      // already submitted

  let shown = got["paperv:" + token] ? JSON.parse(got["paperv:" + token]) : null;
  if (!shown) {
    const paper = paperFor_(token);
    if (!paper) return { ok: false, error: "No questions were prepared for you." };
    shown = stripAnswers_(paper);
  }
  a = String(a || "");
  if (!validAnswers_(a, shown)) return { ok: false, error: "Invalid answers." };

  const n = Number(seq) || 0;
  const prev = got["ans:" + token] ? JSON.parse(got["ans:" + token]) : null;
  if (!isFinal && prev && n <= prev.seq) return { ok: true, stale: true };   // an older save arrived late
  cache.put("ans:" + token, JSON.stringify({ seq: n, a: a }), 21600);

  if (isFinal) {
    writeAnswerRow_(token, a);                       // the durable copy goes into the Sheet
    cache.put("final:" + token, String(Date.now()), 21600);
  }
  return { ok: true };
}

// The student's page reports that they left fullscreen, switched tab, etc.
// The test is locked until the teacher unlocks it. (Needs no teacher password.)
function lock_(token, reason) {
  const who = lookupToken_(token);
  if (!who) return { ok: false, error: INVALID_SESSION };
  const st = state_();
  if (st.released || !withinTest_(st)) return { ok: true, ignored: true };   // nothing to lock any more
  reason = cleanReason_(reason);

  const cache = CacheService.getScriptCache();
  if (cache.get("lock:" + token)) return { ok: true, already: true };

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    if (cache.get("lock:" + token)) return { ok: true, already: true };
    const sheet = studentsSheet_();
    const row = rowOf_(sheet, token);
    if (row) sheet.getRange(row, COL.LOCKED).setValue(Date.now() + "|" + reason);
    const props = props_();
    props.setProperty("locks", String(Number(props.getProperty("locks") || 0) + 1));
    log_(who.session, token, who.first + " " + who.last, "LOCKED", reason);
    cache.put("lock:" + token, Date.now() + "|" + reason, 21600);
  } finally {
    lock.releaseLock();
  }
  return { ok: true };
}


// ============================================================
// TEACHER ACTIONS (all need the teacher password)
// ============================================================

// The teacher's list: who joined, who is online, in fullscreen, submitted, locked.
function who_(teacherPassword) {
  if (!teacherOk_(teacherPassword)) return { ok: false, error: "Wrong teacher password" };
  maybeCheckpoint_(state_());                                    // the teacher's page also keeps the save point fresh

  const sid = getSession_();
  const rows = studentsSheet_().getDataRange().getValues();
  const mine = rows.slice(1).filter(function (r) { return r[COL.SESSION - 1] === sid; });
  const keys = [];
  mine.forEach(function (r) { keys.push("seen:" + r[3], "final:" + r[3], "lock:" + r[3]); });
  const got = cacheGetAll_(keys);
  const now = Date.now();

  const students = mine.map(function (r) {
    const t = r[3];
    const seen = got["seen:" + t] ? got["seen:" + t].split("|") : null;   // "timestamp|fullscreen"
    const lockCell = r[COL.LOCKED - 1] !== "" && r[COL.LOCKED - 1] !== null ? String(r[COL.LOCKED - 1]) : "";   // the Sheet remembers locks too
    const lockText = got["lock:" + t] || lockCell;
    const lockInfo = lockText ? lockText.split("|") : null;   // "timestamp|reason"
    return {
      id: String(t).slice(0, 8),
      first: String(r[1]),
      last: String(r[2]),
      online: seen ? now - Number(seen[0]) < ONLINE_MS : false,    // seen in the last 15 s
      fullscreen: seen ? seen[1] === "1" : false,
      submitted: !!got["final:" + t] || String(r[COL.ANSWERS - 1]).indexOf("ans:") === 0,
      locked: !!lockInfo,
      lockReason: lockInfo ? lockInfo.slice(1).join("|") : "",
      lockedAt: lockInfo ? Number(lockInfo[0]) : 0
    };
  });

  return Object.assign({
    ok: true,
    count: students.length,
    online: students.filter(function (s) { return s.online; }).length,
    submittedCount: students.filter(function (s) { return s.submitted; }).length,
    lockedCount: students.filter(function (s) { return s.locked; }).length,
    pagesUrl: props_().getProperty("pagesUrl") || "",
    savedAt: Number(props_().getProperty("savedAt") || 0),
    groups: readGroups_().map(function (g) { return g.group; }),
    students: students
  }, state_());
}

// Are the groups and their questions in good shape? The teacher page calls this when it opens.
function check_(teacherPassword) {
  if (!teacherOk_(teacherPassword)) return { ok: false, error: "Wrong teacher password" };
  const wanted = Number(getSetting_("questions_per_student"));
  const groups = readGroups_().map(function (g) {
    const bank = readBank_(g.group);
    const problems = bank.problems.slice();
    if (!normPw_(g.password)) problems.push("Groups tab: group " + g.group + " has no password");
    const count = bank.items.length;
    return { group: g.group, count: count, perStudent: Math.min(wanted, count), schema: !!String(g.schema).trim(),
             problems: problems, ready: problems.length === 0 && count > 0 };
  });
  const problems = [];
  groups.forEach(function (g) { g.problems.forEach(function (x) { problems.push(x); }); });
  return { ok: true, groups: groups, problems: problems, ready: groups.length > 0 && groups.every(function (g) { return g.ready; }) };
}

// The teacher presses Start. We do NOT start "now": we pick a moment a few seconds
// ahead. Every laptop learns that moment on its next poll and counts down to it,
// so they all begin together. In the same moment each student gets their own
// random questions, prepared here so nobody has to wait for them later.
function start_(teacherPassword) {
  if (!teacherOk_(teacherPassword)) return { ok: false, error: "Wrong teacher password" };

  const group = activeGroup_();
  if (!group) return { ok: false, error: "Choose a group first (G1, G2 or G3)." };
  const bank = readBank_(group);
  if (bank.problems.length > 0) return { ok: false, error: "Fix the Bank tab first: " + bank.problems[0] };
  if (bank.items.length === 0) return { ok: false, error: "The Bank tab has no questions for group " + group + "." };
  const perStudent = Math.min(Number(getSetting_("questions_per_student")), bank.items.length);

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    if (state_().phase !== "waiting") {
      return { ok: false, error: "The test has already started. Choose a group (or Reset) for the next one." };
    }
    const sid = getSession_();
    const sheet = studentsSheet_();
    const rows = sheet.getDataRange().getValues().slice(1);
    if (!rows.some(function (r) { return r[COL.SESSION - 1] === sid; })) {
      return { ok: false, error: "Nobody has joined yet." };
    }

    // One paper per student of this group, written to the Sheet in ONE batch.
    const cachePut = {};
    const papers = rows.map(function (r) {
      if (r[COL.SESSION - 1] !== sid) return [r[COL.PAPER - 1]];     // other groups: unchanged
      const paper = makePaper_(bank.items, perStudent);
      cachePut["paperv:" + r[3]] = JSON.stringify(stripAnswers_(paper));
      return [JSON.stringify(paper)];
    });
    sheet.getRange(2, COL.PAPER, papers.length, 1).setValues(papers);
    CacheService.getScriptCache().putAll(cachePut, 21600);

    clearInfoCache_();                                               // the page details are read fresh
    const startAt = Date.now() + Number(getSetting_("countdown_seconds")) * 1000;
    const endAt = startAt + Number(getSetting_("test_minutes")) * 60 * 1000;
    props_().setProperties({ startAt: String(startAt), endAt: String(endAt), locks: "0", savedAt: String(Date.now()) });
    CacheService.getScriptCache().put("cp:alive", "1", 21600);
    const joined = papers.filter(function (x, i) { return rows[i][COL.SESSION - 1] === sid; }).length;
    addSavepoint_("start", { students: joined, withAnswers: 0, submitted: 0, locked: 0 });
  } finally {
    lock.releaseLock();
  }
  return Object.assign({ ok: true }, state_());
}

// A locked student may continue (their answers so far are kept).
function unlock_(teacherPassword, id) {
  if (!teacherOk_(teacherPassword)) return { ok: false, error: "Wrong teacher password" };
  if (state_().released) return { ok: false, error: "The results have already been released." };
  const sid = getSession_();
  const sheet = studentsSheet_();
  const rows = sheet.getDataRange().getValues();
  const cache = CacheService.getScriptCache();

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    for (let i = 1; i < rows.length; i++) {
      const r = rows[i];
      if (r[COL.SESSION - 1] === sid && String(r[3]).slice(0, 8) === String(id) && r[COL.LOCKED - 1] !== "") {
        sheet.getRange(i + 1, COL.LOCKED).setValue("");
        cache.remove("lock:" + r[3]);
        const props = props_();
        props.setProperty("locks", String(Math.max(0, Number(props.getProperty("locks") || 0) - 1)));
        log_(sid, r[3], r[1] + " " + r[2], "UNLOCKED", "by teacher");
        return { ok: true };
      }
    }
  } finally {
    lock.releaseLock();
  }
  return { ok: false, error: "That student is not locked." };
}

// Release the grades. Without force, only when everyone submitted or time is up and nobody is locked.
// With force (the teacher's button), right now; students still locked get zero.
function release_(teacherPassword, force) {
  if (!teacherOk_(teacherPassword)) return { ok: false, error: "Wrong teacher password" };
  return finalize_(force === "1", true);
}

// New group: forget the start time and open a fresh session.
// Old rows stay in the Students and Results tabs as a record.
function reset_(teacherPassword) {
  if (!teacherOk_(teacherPassword)) return { ok: false, error: "Wrong teacher password" };
  const before = state_();
  if (before.startAt && !before.released) {                      // a test is on: keep its answers in the Sheet before forgetting it
    try { const r = checkpoint_("before reset", true); if (r.ok) addSavepoint_("before reset", r); } catch (e) { /* the reset must still work */ }
  }
  const props = props_();
  ["startAt", "endAt", "released", "locks", "pagesUrl", "savedAt"].forEach(function (k) { props.deleteProperty(k); });
  props.setProperty("sessionId", Utilities.getUuid());
  clearInfoCache_();
  return Object.assign({ ok: true }, state_());
}

// The teacher opens a group: only its password is accepted from now on, and its test is the one that will run.
// Switching starts a clean lobby (students who joined before have to join again).
// Not possible while a test is running, or finished but not released yet: that would lose answers.
function setgroup_(teacherPassword, group) {
  if (!teacherOk_(teacherPassword)) return { ok: false, error: "Wrong teacher password" };
  const name = String(group || "").trim().toUpperCase();
  if (!findGroup_(name)) return { ok: false, error: "Unknown group " + name + ". The groups are listed in the Groups tab." };
  const st = state_();
  if (st.startAt && !st.released) {
    return { ok: false, error: "The test of " + (activeGroup_() || "the current group") + " is not finished: release its grades first." };
  }
  if (name === activeGroup_() && !st.startAt) return Object.assign({ ok: true, unchanged: true }, st);   // already open

  const props = props_();
  ["startAt", "endAt", "released", "locks", "pagesUrl", "savedAt"].forEach(function (k) { props.deleteProperty(k); });
  props.setProperty("sessionId", Utilities.getUuid());
  props.setProperty("group", name);
  clearInfoCache_();
  return Object.assign({ ok: true }, state_());
}


// ============================================================
// SAVE POINTS
// While a test runs, each student's latest answers live in the cache: fast, but Google may empty it at any
// moment. A save point copies them into the Sheet (Students tab, column saved_answers). One is taken by itself
// about every 45 seconds (by whichever student or teacher page asks next), when you click "Save point now",
// and just before a Reset. If the cache is found empty, it is refilled from the Sheet.
// ============================================================

// Called on every poll: takes a save point if the last one is old, or if the cache was emptied.
function maybeCheckpoint_(st) {
  if (!st.startAt || st.released || st.phase === "waiting" || st.phase === "countdown") return;
  const cache = CacheService.getScriptCache();
  const got = cache.getAll(["cp:next", "cp:alive"]);
  if (got["cp:next"] && got["cp:alive"]) return;
  cache.put("cp:next", "1", Math.round(SAVE_EVERY_MS / 1000));
  try { checkpoint_("auto", false); } catch (e) { /* a save point must never break a student's request */ }
}

// Copies every student's latest answers from the cache into the Sheet.
function checkpoint_(label, wait) {
  const lock = LockService.getScriptLock();
  if (wait) lock.waitLock(20000);
  else if (!lock.tryLock(0)) return { ok: false, busy: true };
  try {
    const sid = getSession_();
    const sheet = studentsSheet_();
    const cache = CacheService.getScriptCache();
    const props = props_();
    const n = sheet.getLastRow() - 1;
    const rows = n > 0 ? sheet.getRange(2, 1, n, COL.SAVED).getValues() : [];
    const mine = rows.filter(function (r) { return r[COL.SESSION - 1] === sid; });
    const keys = [];
    mine.forEach(function (r) { keys.push("ans:" + r[3], "final:" + r[3], "lock:" + r[3]); });
    let got = cacheGetAll_(keys);

    let refilled = null;
    if (!cache.get("cp:alive") && props.getProperty("savedAt")) {      // the cache was emptied since the last save point
      refilled = refillCache_(mine, got);
      got = cacheGetAll_(keys);
    }
    if (n > 0) {
      const col = rows.map(function (r) {
        if (r[COL.SESSION - 1] !== sid) return [r[COL.SAVED - 1]];
        const c = got["ans:" + r[3]];
        return [c ? "sav:" + JSON.parse(c).a : r[COL.SAVED - 1]];     // "sav:" in front stops Sheets from turning 0123 into a number
      });
      sheet.getRange(2, COL.SAVED, n, 1).setValues(col);
    }
    const savedAt = Date.now();
    cache.put("cp:alive", "1", 21600);
    props.setProperty("savedAt", String(savedAt));
    return Object.assign({ ok: true, savedAt: savedAt, refilled: refilled }, countSaved_(mine, got));
  } finally {
    lock.releaseLock();
  }
}

// How many students have answers, have submitted, are locked (cache first, then what the Sheet remembers).
function countSaved_(mine, got) {
  let withAnswers = 0, submitted = 0, locked = 0;
  mine.forEach(function (r) {
    const t = r[3];
    const h = String(r[COL.ANSWERS - 1]), sv = String(r[COL.SAVED - 1]);
    const a = got["ans:" + t] ? JSON.parse(got["ans:" + t]).a : (h.indexOf("ans:") === 0 ? h.slice(4) : (sv.indexOf("sav:") === 0 ? sv.slice(4) : ""));
    if (/[^-]/.test(a)) withAnswers++;
    if (got["final:" + t] || h.indexOf("ans:") === 0) submitted++;
    if (got["lock:" + t] || (r[COL.LOCKED - 1] !== "" && r[COL.LOCKED - 1] !== null)) locked++;
  });
  return { students: mine.length, withAnswers: withAnswers, submitted: submitted, locked: locked };
}

// Puts back in the cache what it forgot: autosaved answers, submitted flags, locks. Never overwrites anything it still has.
function refillCache_(mine, got) {
  const put = {};
  let answers = 0, submitted = 0, locks = 0;
  mine.forEach(function (r) {
    const t = r[3];
    const h = String(r[COL.ANSWERS - 1]), sv = String(r[COL.SAVED - 1]), k = r[COL.LOCKED - 1];
    if (!got["lock:" + t] && k !== "" && k !== null) { put["lock:" + t] = String(k); locks++; }
    if (h.indexOf("ans:") === 0) {                                      // submitted: the Sheet has the final answers
      if (!got["final:" + t]) { put["final:" + t] = String(Date.now()); submitted++; }
      if (!got["ans:" + t]) put["ans:" + t] = JSON.stringify({ seq: 0, a: h.slice(4) });
    } else if (!got["ans:" + t] && sv.indexOf("sav:") === 0) {          // not submitted: the last save point
      put["ans:" + t] = JSON.stringify({ seq: 0, a: sv.slice(4) });
      answers++;
    }
  });
  cachePutAll_(put);
  return { answers: answers, submitted: submitted, locks: locks };
}

// One student's answers as the Sheet remembers them (used when the cache looks emptied).
function savedFromSheet_(token) {
  const sheet = studentsSheet_();
  const row = rowOf_(sheet, token);
  if (!row) return { a: "", final: false };
  const v = sheet.getRange(row, COL.ANSWERS, 1, COL.SAVED - COL.ANSWERS + 1).getValues()[0];   // columns H..M
  const h = String(v[0]), sv = String(v[COL.SAVED - COL.ANSWERS]);
  if (h.indexOf("ans:") === 0) return { a: h.slice(4), final: true };
  return { a: sv.indexOf("sav:") === 0 ? sv.slice(4) : "", final: false };
}

// The teacher's "Save point now" button.
function savepoint_(teacherPassword) {
  if (!teacherOk_(teacherPassword)) return { ok: false, error: "Wrong teacher password" };
  const st = state_();
  if (!st.startAt) return { ok: false, error: "Nothing to save yet: the test has not started." };
  if (st.released) return { ok: false, error: "The grades are already released: everything is in the Results tab." };
  const r = checkpoint_("manual", true);
  if (r.ok) addSavepoint_("manual", r);
  return r;
}

// The teacher's "Restore" button: refills what the cache forgot from the last save point. Safe: it never replaces newer answers.
function restore_(teacherPassword) {
  if (!teacherOk_(teacherPassword)) return { ok: false, error: "Wrong teacher password" };
  const st = state_();
  if (!st.startAt) return { ok: false, error: "Nothing to restore: the test has not started." };
  if (st.released) return { ok: false, error: "The grades are already released: everything is in the Results tab." };
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sid = getSession_();
    const sheet = studentsSheet_();
    const n = sheet.getLastRow() - 1;
    const rows = n > 0 ? sheet.getRange(2, 1, n, COL.SAVED).getValues() : [];
    const mine = rows.filter(function (r) { return r[COL.SESSION - 1] === sid; });
    const keys = [];
    mine.forEach(function (r) { keys.push("ans:" + r[3], "final:" + r[3], "lock:" + r[3]); });
    const got = cacheGetAll_(keys);
    const done = refillCache_(mine, got);
    CacheService.getScriptCache().put("cp:alive", "1", 21600);
    addSavepoint_("restore", countSaved_(mine, cacheGetAll_(keys)));
    return { ok: true, answers: done.answers, submitted: done.submitted, locks: done.locks, savedAt: Number(props_().getProperty("savedAt") || 0) };
  } finally {
    lock.releaseLock();
  }
}

// One line in the Savepoints tab (a record you can read: when, which group, how many students had answers).
function addSavepoint_(event, c) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureTab_(ss, "Savepoints", SAVEPOINT_HEADER)
    .appendRow([new Date(), activeGroup_(), "#" + String(getSession_()).slice(0, 8), event, c.students, c.withAnswers, c.submitted, c.locked]);
}

function cachePutAll_(obj) {
  const cache = CacheService.getScriptCache();
  const keys = Object.keys(obj);
  for (let i = 0; i < keys.length; i += 50) {
    const part = {};
    keys.slice(i, i + 50).forEach(function (k) { part[k] = obj[k]; });
    cache.putAll(part, 21600);
  }
}


// ============================================================
// GRADING AND RESULTS
// ============================================================

// Grades every student of the group, writes the Results tab, and releases the grades.
function finalize_(force, wait) {
  const lock = LockService.getScriptLock();
  if (wait) lock.waitLock(30000);
  else if (!lock.tryLock(0)) return { ok: false, busy: true, error: "Busy, try again." };   // someone else is already doing it
  try {
    const st = state_();
    if (st.released) return Object.assign({ ok: true, already: true }, st);
    if (!st.startAt) return { ok: false, error: "The test has not started." };

    const sid = getSession_();
    const sheet = studentsSheet_();
    const rows = sheet.getDataRange().getValues();
    const body = rows.slice(1);
    const mine = body.filter(function (r) { return r[COL.SESSION - 1] === sid; });
    const keys = [];
    mine.forEach(function (r) { keys.push("final:" + r[3], "ans:" + r[3]); });
    const got = cacheGetAll_(keys);

    const isLocked = function (r) { return r[COL.LOCKED - 1] !== "" && r[COL.LOCKED - 1] !== null; };
    const isSubmitted = function (r) { return !!got["final:" + r[3]] || String(r[COL.ANSWERS - 1]).indexOf("ans:") === 0; };

    if (!force) {
      if (mine.some(isLocked)) return { ok: false, error: "Some students are locked: unlock them, or release anyway." };
      const everyoneDone = mine.length > 0 && mine.every(isSubmitted);
      const timeUp = st.serverTime >= st.endAt + AUTO_RELEASE_DELAY_MS;
      if (!everyoneDone && !timeUp) return { ok: false, error: "Not everyone has submitted and time is not up yet." };
    }

    // Grade each student of this group
    const points = pointsSetting_();
    const results = [];
    const cachePut = {};
    const out = body.map(function (r) {
      const keep = r.slice(COL.STATUS - 1, COL.LOCKED);           // columns E..K, unchanged by default
      if (r[COL.SESSION - 1] !== sid) return keep;

      const token = r[3];
      const paper = r[COL.PAPER - 1] ? JSON.parse(r[COL.PAPER - 1]) : [];
      const durable = String(r[COL.ANSWERS - 1]).indexOf("ans:") === 0 ? String(r[COL.ANSWERS - 1]).slice(4) : "";
      const autosaved = got["ans:" + token] ? JSON.parse(got["ans:" + token]).a : "";
      const savePoint = String(r[COL.SAVED - 1]).indexOf("sav:") === 0 ? String(r[COL.SAVED - 1]).slice(4) : "";
      const a = durable || autosaved || savePoint;               // submitted, else the latest autosave, else the last save point
      const locked = isLocked(r);

      let score = 0;
      if (!locked) {
        paper.forEach(function (q, k) {
          const c = a.charAt(k);
          if (c !== "" && c !== "-" && parseInt(c, 32) === q.correct) score++;     // exactly the right boxes
        });
      }
      const status = locked ? "Left the test (zero)"
                   : isSubmitted(r) ? "Submitted"
                   : st.serverTime >= st.endAt ? "Time up" : "Released early";

      const grade = gradeOf_(score, paper.length, points);
      results.push({ first: String(r[1]), last: String(r[2]), score: score, outOf: paper.length, grade: grade,
                     status: status, submittedAt: r[COL.SUBMITTED - 1] });
      cachePut["result:" + token] = JSON.stringify({ score: score, outOf: paper.length, points: points, grade: grade, status: status });

      keep[0] = status;                                          // E: status
      keep[COL.ANSWERS - COL.STATUS] = a ? "ans:" + a : "";      // H: answers (also the autosaved ones)
      keep[COL.SCORE - COL.STATUS] = score;                      // I: score = number of questions fully right
      return keep;
    });

    if (out.length > 0) sheet.getRange(2, COL.STATUS, out.length, out[0].length).setValues(out);

    // The Results tab: first name, last name, grade
    results.sort(function (x, y) { return (x.last + " " + x.first).localeCompare(y.last + " " + y.first); });
    if (results.length > 0) {
      const rs = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Results");
      const label = groupLabel_(st.startAt);
      const lines = results.map(function (x) {
        return [label, x.first, x.last, x.grade, points,
                x.outOf ? Math.round(100 * x.score / x.outOf) : 0, x.status, x.submittedAt];
      });
      rs.getRange(rs.getLastRow() + 1, 1, lines.length, 8).setValues(lines);
    }

    CacheService.getScriptCache().putAll(cachePut, 21600);
    props_().setProperty("released", "1");
    const total = results.reduce(function (s, x) { return s + x.grade; }, 0);
    return Object.assign({
      ok: true, count: results.length,
      average: results.length ? Math.round(100 * total / results.length) / 100 : 0
    }, state_());
  } finally {
    lock.releaseLock();
  }
}

// Saves one HTML page per student (their answers, marked) in a Drive folder.
function pages_(teacherPassword) {
  if (!teacherOk_(teacherPassword)) return { ok: false, error: "Wrong teacher password" };
  const st = state_();
  if (!st.released) return { ok: false, error: "Release the results first." };
  const props = props_();
  const existing = props.getProperty("pagesUrl");
  if (existing) return { ok: true, url: existing, already: true };

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(0)) return { ok: false, busy: true, error: "Already saving, please wait." };
  try {
    if (props.getProperty("pagesUrl")) return { ok: true, url: props.getProperty("pagesUrl"), already: true };

    const sid = getSession_();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const tz = ss.getSpreadsheetTimeZone();
    const rows = studentsSheet_().getDataRange().getValues().slice(1)
      .filter(function (r) { return r[COL.SESSION - 1] === sid; });
    const events = ss.getSheetByName("Log").getDataRange().getValues().slice(1)
      .filter(function (r) { return r[1] === sid; });

    const rootIt = DriveApp.getFoldersByName("Quiz results");
    const root = rootIt.hasNext() ? rootIt.next() : DriveApp.createFolder("Quiz results");
    const label = groupLabel_(st.startAt);
    const folder = root.createFolder(label);

    const points = pointsSetting_();
    const used = {};
    rows.forEach(function (r) {
      const id = String(r[3]).slice(0, 8);
      const paper = r[COL.PAPER - 1] ? JSON.parse(r[COL.PAPER - 1]) : [];
      const a = String(r[COL.ANSWERS - 1]).indexOf("ans:") === 0 ? String(r[COL.ANSWERS - 1]).slice(4) : "";
      const mineEvents = events.filter(function (ev) { return ev[2] === "#" + id; }).map(function (ev) {
        return { time: Utilities.formatDate(new Date(ev[0]), tz, "HH:mm:ss"), event: String(ev[4]), detail: String(ev[5]) };
      });
      const html = answerPageHtml_({
        first: String(r[1]), last: String(r[2]), score: Number(r[COL.SCORE - 1]) || 0, points: points,
        status: String(r[COL.STATUS - 1]), paper: paper, answers: a, events: mineEvents, group: label
      });
      let name = safeFileName_(r[2] + " " + r[1]);
      if (used[name]) { used[name]++; name = name + " (" + used[name] + ")"; } else { used[name] = 1; }
      folder.createFile(name + ".html", html, MimeType.HTML);
    });

    props.setProperty("pagesUrl", folder.getUrl());
    return { ok: true, url: folder.getUrl(), count: rows.length };
  } finally {
    lock.releaseLock();
  }
}

// One student's answer page. Each option shows whether it is right and whether the student ticked it.
function answerPageHtml_(d) {
  const outOf = d.paper.length;
  const pct = outOf ? Math.round(100 * d.score / outOf) : 0;
  const grade = gradeOf_(d.score, outOf, d.points);
  const letters = ["A", "B", "C", "D", "E"];
  let body = "";
  d.paper.forEach(function (q, i) {
    const c = d.answers.charAt(i);
    const chosen = (c !== "" && c !== "-") ? parseInt(c, 32) : 0;
    let opts = "";
    q.options.forEach(function (t, k) {
      const isRight = (q.correct >> k) & 1, isTicked = (chosen >> k) & 1;
      const cls = isRight ? (isTicked ? "correct" : "missed") : (isTicked ? "wrong" : "");
      const tag = (isTicked ? " &larr; ticked by the student" : "") + (isRight ? " &#10003; correct answer" : "");
      opts += '<li class="' + cls + '"><b>' + letters[k] + '.</b> ' + esc_(t) + tag + "</li>";
    });
    const verdict = chosen === 0 ? '<p class="none">No answer: 0</p>'
                  : chosen === q.correct ? '<p class="full">Fully correct</p>'
                  : '<p class="none">Not fully correct: 0</p>';
    body += '<li class="q"><p class="qt">' + esc_(q.text) + "</p><ul>" + opts + "</ul>" + verdict + "</li>";
  });
  let ev = "";
  if (d.events.length) {
    ev = "<h2>Events</h2><ul>" + d.events.map(function (e) {
      return "<li>" + esc_(e.time) + " &mdash; " + esc_(e.event) + ": " + esc_(e.detail) + "</li>";
    }).join("") + "</ul>";
  }
  return '<!DOCTYPE html><html lang="en"><head><meta charset="utf-8"><title>' + esc_(d.last + " " + d.first) + "</title><style>" +
    "body{font-family:system-ui,Arial,sans-serif;max-width:760px;margin:24px auto;padding:0 16px;color:#14211a;line-height:1.5;background:#f6faf7}" +
    "h1{margin:0 0 4px}.grade{font-size:2rem;font-weight:700;color:#15803d;margin:8px 0}.muted{color:#5b6b62}" +
    "ol{padding-left:20px}li.q{background:#fff;border:1px solid #d5e3da;border-radius:10px;padding:12px 16px;margin:12px 0;list-style-position:inside}" +
    ".qt{font-weight:600;margin:4px 0 8px}ul{list-style:none;padding:0;margin:0}ul li{padding:4px 8px;border-radius:6px}" +
    "li.correct{background:#dcfce7;color:#14532d}li.wrong{background:#fee2e2;color:#991b1b}li.missed{background:#fef3c7;color:#92400e}" +
    ".none{color:#b45309;margin:6px 0 0}.full{color:#15803d;font-weight:600;margin:6px 0 0}" +
    "</style></head><body><h1>" + esc_(d.first + " " + d.last) + '</h1><div class="grade">' + grade + " / " + d.points +
    '</div><p class="muted">' + d.score + " of " + outOf + " questions fully correct (" + pct + "%) &middot; Status: " + esc_(d.status) +
    " &middot; " + esc_(d.group) + "</p><ol>" + body + "</ol>" + ev + "</body></html>";
}


// ============================================================
// SESSION STATE
// ============================================================

// The phase is worked out from the clock, so no timer has to run on the server:
//   waiting   - Start not pressed yet
//   countdown - Start pressed, first question not shown yet
//   running   - test in progress
//   ended     - time is up
function state_() {
  const p = props_().getProperties();
  const startAt = Number(p.startAt || 0);
  const endAt = Number(p.endAt || 0);
  const now = Date.now();
  let phase = "waiting";
  if (startAt) phase = now < startAt ? "countdown" : (now < endAt ? "running" : "ended");
  return { phase: phase, startAt: startAt, endAt: endAt, serverTime: now, group: p.group || "",
           released: p.released === "1", locks: Number(p.locks || 0) };
}

// True while answers may still be saved: the test itself plus a short grace period.
function withinTest_(st) {
  return st.phase === "running" || (st.phase === "ended" && st.serverTime <= st.endAt + SUBMIT_GRACE_MS);
}

function getSession_() {
  const id = props_().getProperty("sessionId");
  if (!id) throw new Error("Run setup() once from the editor first");
  return id;
}


// ============================================================
// QUESTIONS
// ============================================================

// Reads the questions of ONE group from the Bank tab. Returns the good questions and a list of problems.
// Columns: group, question, option_a ... option_e, correct.
function readBank_(group) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Bank");
  if (!sheet) throw new Error('There is no "Bank" tab. Run setup again.');
  const rows = sheet.getDataRange().getValues();
  const items = [], problems = [];
  const wantGroup = String(group).trim().toUpperCase();
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    if (String(r[0]).trim().toUpperCase() !== wantGroup) continue;
    const text = String(r[1]).trim();
    const opts = [];
    ["A", "B", "C", "D", "E"].forEach(function (letter, k) {
      const t = String(r[2 + k]).trim();
      if (t) opts.push({ letter: letter, text: t });
    });
    if (!text && opts.length === 0) continue;                    // an empty line: ignore
    const where = "Bank tab, row " + (i + 1) + " (" + wantGroup + ")";
    if (!text) { problems.push(where + ": the question text is empty"); continue; }
    if (opts.length < 2) { problems.push(where + ": needs at least 2 options"); continue; }
    // "correct" is one letter (B) or several (A,C). Spaces, commas, ; / + & are allowed between letters.
    const raw = String(r[7]).toUpperCase();
    if (!raw.trim() || /[^A-E\s,;\/+&]/.test(raw)) {
      problems.push(where + ': "correct" must be a letter A-E, or several like A,C'); continue;
    }
    const letters = [];
    (raw.match(/[A-E]/g) || []).forEach(function (l) { if (letters.indexOf(l) < 0) letters.push(l); });
    const correct = letters.map(function (l) { return opts.findIndex(function (o) { return o.letter === l; }); });
    if (correct.some(function (i) { return i < 0; })) {
      problems.push(where + ': "correct" names a letter whose option is empty'); continue;
    }
    items.push({ text: text, options: opts.map(function (o) { return o.text; }), correct: correct });
  }
  return { items: items, problems: problems };
}

// One student's paper: a random selection, in random order, with the options shuffled too.
// "correct" is a bit mask of the right options AS DISPLAYED: bit 0 = first option shown, bit 1 = second...
// (A and C right, shown in positions 2 and 0, gives 1 + 4 = 5.)
function makePaper_(bank, k) {
  return shuffle_(bank).slice(0, k).map(function (q) {
    const order = shuffle_(q.options.map(function (_, i) { return i; }));   // shown position -> original index
    let mask = 0;
    q.correct.forEach(function (orig) { mask |= 1 << order.indexOf(orig); });
    return { text: q.text, options: order.map(function (i) { return q.options[i]; }), correct: mask };
  });
}

// What the student's browser may see: no "correct" field.
function stripAnswers_(paper) {
  return paper.map(function (q) { return { text: q.text, options: q.options }; });
}

// Fisher-Yates shuffle (returns a new list)
function shuffle_(list) {
  const a = list.slice();
  for (let i = a.length - 1; i > 0; i--) {
    const j = Math.floor(Math.random() * (i + 1));
    const t = a[i]; a[i] = a[j]; a[j] = t;
  }
  return a;
}

// answers: one character per question. "-" = nothing ticked. Otherwise one character 1-9 or a-v:
// the ticked options as a bit mask written in base 32 (bit 0 = first option shown, up to 5 options).
// "5" = first and third, "p" = the first, second, third and fifth (1+2+4+16 = 23).
function validAnswers_(a, shown) {
  if (a.length !== shown.length) return false;
  for (let i = 0; i < a.length; i++) {
    const c = a.charAt(i);
    if (c === "-") continue;
    if (!/^[1-9a-v]$/.test(c) || parseInt(c, 32) >= (1 << shown[i].options.length)) return false;
  }
  return true;
}

// The full paper (with correct answers) as stored in the Sheet, or null.
function paperFor_(token) {
  const sheet = studentsSheet_();
  const row = rowOf_(sheet, token);
  if (!row) return null;
  const cell = sheet.getRange(row, COL.PAPER).getValue();
  return cell ? JSON.parse(cell) : null;
}


// ============================================================
// HELPERS (a trailing _ means "internal, not a web action")
// ============================================================

function props_() { return PropertiesService.getScriptProperties(); }
function studentsSheet_() { return SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Students"); }
function teacherOk_(pw) {
  const real = String(getSetting_("teacher_password")).trim();
  return real !== "" && String(pw === undefined || pw === null ? "" : pw).trim() === real;
}

// Finds who a token belongs to. Fast path: the cache. Slow path: the Sheet.
// A token from an old session (before a Reset) counts as unknown.
function lookupToken_(token) {
  if (!token) return null;
  const cache = CacheService.getScriptCache();
  const hit = cache.get("t:" + token);
  let who = hit ? JSON.parse(hit) : null;
  if (!who) {
    const rows = studentsSheet_().getDataRange().getValues();
    for (let i = rows.length - 1; i >= 1; i--) {
      if (rows[i][COL.TOKEN - 1] === token) {
        who = { first: String(rows[i][1]), last: String(rows[i][2]), session: rows[i][COL.SESSION - 1] };
        cache.put("t:" + token, JSON.stringify(who), 21600);
        break;
      }
    }
  }
  return who && who.session === getSession_() ? who : null;
}

// The Sheet row of a token (cached; checked against the Sheet; found by scanning if needed). 0 = not found.
function rowOf_(sheet, token) {
  const cache = CacheService.getScriptCache();
  const cached = Number(cache.get("row:" + token) || 0);
  if (cached && sheet.getRange(cached, COL.TOKEN).getValue() === token) return cached;
  const n = sheet.getLastRow() - 1;
  if (n < 1) return 0;
  const col = sheet.getRange(2, COL.TOKEN, n, 1).getValues();
  for (let i = 0; i < n; i++) {
    if (col[i][0] === token) {
      cache.put("row:" + token, String(i + 2), 21600);
      return i + 2;
    }
  }
  return 0;
}

// The durable copy of a submitted test (the autosave lives in the cache).
// "ans:" in front stops Sheets from turning something like 0123 into a number.
function writeAnswerRow_(token, a) {
  const sheet = studentsSheet_();
  const row = rowOf_(sheet, token);
  if (row) sheet.getRange(row, COL.ANSWERS, 1, 3).setValues([["ans:" + a, "", new Date()]]);
}

// A student's grade, read from the Sheet (used if the cache forgot it).
function resultFromSheet_(token) {
  const sheet = studentsSheet_();
  const row = rowOf_(sheet, token);
  if (!row) return null;
  const v = sheet.getRange(row, 1, 1, COL.LOCKED).getValues()[0];
  const paper = v[COL.PAPER - 1] ? JSON.parse(v[COL.PAPER - 1]) : [];
  const score = Number(v[COL.SCORE - 1]) || 0, points = pointsSetting_();
  return { score: score, outOf: paper.length, points: points, grade: gradeOf_(score, paper.length, points), status: String(v[COL.STATUS - 1]) };
}

function log_(session, token, name, event, detail) {
  SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Log")
    .appendRow([new Date(), session, "#" + String(token).slice(0, 8), name, event, detail]);   // "#" keeps Sheets from turning an id like 91457414 into a number
}

// The cache can only be asked for 100 keys at a time.
function cacheGetAll_(keys) {
  const cache = CacheService.getScriptCache();
  const out = {};
  for (let i = 0; i < keys.length; i += 90) {
    Object.assign(out, cache.getAll(keys.slice(i, i + 90)));
  }
  return out;
}

// ---- groups (Groups tab: group, password, schema) ----
function activeGroup_() { return props_().getProperty("group") || ""; }

function readGroups_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Groups");
  if (!sheet) throw new Error('There is no "Groups" tab. Run setup again.');
  return sheet.getDataRange().getValues().slice(1)
    .filter(function (r) { return String(r[0]).trim() !== ""; })
    .map(function (r) { return { group: String(r[0]).trim().toUpperCase(), password: String(r[1]), schema: String(r[2]) }; });
}

function findGroup_(name) {
  const want = String(name).trim().toUpperCase();
  const hit = readGroups_().filter(function (g) { return g.group === want; });
  return hit.length ? hit[0] : null;
}

// Passwords are compared without capitals and without spaces around them.
function normPw_(s) { return String(s === undefined || s === null ? "" : s).trim().toLowerCase(); }

// "G1 2026-11-27 17h30": names the Results rows and the Drive folder of one test.
function groupLabel_(startAt) {
  const tz = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone();
  return (activeGroup_() || "Group") + " " + Utilities.formatDate(new Date(startAt), tz, "yyyy-MM-dd HH'h'mm");
}

function clearInfoCache_() {
  const keys = ["info:"];
  try { readGroups_().forEach(function (g) { keys.push("info:" + g.group); }); } catch (e) {}
  CacheService.getScriptCache().removeAll(keys);
}

// A name compared without capitals, accents or extra spaces: "  Amine  " = "amine" = "Aminé".
function normName_(s) {
  return String(s).replace(/^'/, "").normalize("NFD").replace(/[\u0300-\u036f]/g, "").replace(/\s+/g, " ").trim().toLowerCase();
}

// The grade out of the total points, with 2 decimals at most (14 of 20 questions, out of 8 = 5.6).
function gradeOf_(score, outOf, points) {
  return outOf ? Math.round(100 * points * score / outOf) / 100 : 0;
}

// The test is marked out of this (Settings tab: total_points). 8 if the value is missing or wrong.
function pointsSetting_() {
  let p = 8;
  try { p = Number(getSetting_("total_points")); } catch (e) {}
  return p > 0 ? p : 8;
}

// All settings at once, as { key: value }.
function allSettings_() {
  const rows = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Settings").getDataRange().getValues();
  const out = {};
  for (let i = 1; i < rows.length; i++) out[rows[i][0]] = rows[i][1];
  return out;
}

// What the page shows about the test (course, points, instructions). No secret in here, so no password is needed.
// The number of questions depends on the open group. Kept 60 seconds in the cache so
// 30 laptops do not each read the Sheet.
function info_() {
  const open = activeGroup_();
  const cache = CacheService.getScriptCache();
  const hit = cache.get("info:" + open);
  if (hit) return JSON.parse(hit);

  const s = allSettings_();
  const get = function (key, fallback) {
    return s[key] !== undefined && String(s[key]).trim() !== "" ? String(s[key]).trim() : fallback;
  };
  let count = 0;
  if (open) {
    count = Number(get("questions_per_student", "20")) || 0;
    try { const n = readBank_(open).items.length; if (n > 0) count = Math.min(count, n); } catch (e) {}
  }
  const minutes = Number(get("test_minutes", "40"));
  const points = Number(get("total_points", "8"));
  const fill = function (t) {
    return t.replace(/\{questions\}/g, count).replace(/\{minutes\}/g, minutes).replace(/\{points\}/g, points);
  };
  const out = {
    ok: true,
    info: {
      university: get("university", ""), faculty: get("faculty", ""), department: get("department", ""),
      course: get("course", ""), title: get("test_title", ""), group: open,
      groups: readGroups_().map(function (g) { return g.group; }),
      questions: count, minutes: minutes, points: points,
      instructions: get("instructions", DEFAULT_INSTRUCTIONS).split(/\n|\|/)
        .map(function (x) { return x.trim(); }).filter(Boolean).map(fill)
    }
  };
  cache.put("info:" + open, JSON.stringify(out), 60);
  return out;
}

// Adds "key / value" to the Settings tab only if the key is not there yet.
function ensureSetting_(sheet, key, defaultValue) {
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] === key) return;
  }
  sheet.appendRow([key, defaultValue]);
}

// Reads one value from the Settings tab.
function getSetting_(key) {
  const rows = SpreadsheetApp.getActiveSpreadsheet()
    .getSheetByName("Settings").getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] === key) return String(rows[i][1]);
  }
  throw new Error("Missing setting: " + key + " (run setup again)");
}

// Trims a name, limits its length, and stops it being read as a formula.
function clean_(s) {
  s = String(s || "").trim().slice(0, 40);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}

// The reason text sent by a student's page: plain letters, digits and basic punctuation only.
function cleanReason_(s) {
  return String(s || "left the page").replace(/[^A-Za-z0-9 .,:()\-]/g, "").trim().slice(0, 60) || "left the page";
}

// Makes text safe to put inside HTML.
function esc_(s) {
  return String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}

// A file name without characters Drive dislikes.
function safeFileName_(s) {
  return String(s).replace(/[\\\/:*?"<>|\u0000-\u001f]/g, " ").replace(/\s+/g, " ").trim().slice(0, 80) || "student";
}

// ============================================================
// THE 3 TESTS (from your PDFs). setup() copies them into the Groups and Bank tabs
// the first time; after that the Sheet is the master. loadTests() puts them back.
// ============================================================
const TESTS_SEED = {
 "G1": {
  "password": "A123456",
  "schema": "CREATE TYPE place_t AS (city VARCHAR(40), country VARCHAR(40)) FINAL;\nperson     (person_ref, person_id, last_name, first_name, birth_date,\n            phones VARCHAR(20) ARRAY[2])\npassenger  UNDER person (passport_no, miles INTEGER)\ncrew       UNDER person (staff_no, job VARCHAR(20),\n            languages VARCHAR(20) MULTISET, base REF(airport_t))\nairport    (airport_ref, code, name, location place_t)\naircraft   (aircraft_ref, reg_no, model, seats INTEGER)\nflight     (flight_ref, flight_no, dep_airport REF(airport_t),\n            arr_airport REF(airport_t), aircraft REF(aircraft_t), dep_date DATE)\nbooking    (passenger REF(passenger_t), flight REF(flight_t),\n            seat CHAR(3), price DECIMAL(8,2))\n-- passenger and crew have no subtables",
  "questions": [
   {
    "text": "For each passenger who has two phone numbers, display the last name and the second phone number. Which of the following queries is/are correct?",
    "options": {
     "A": "SELECT p.last_name, p.phones[1]\nFROM passenger p\nWHERE CARDINALITY(p.phones) = 2;",
     "B": "SELECT p.last_name, p.phones[2]\nFROM passenger p\nWHERE COUNT(p.phones) = 2;",
     "C": "SELECT p.last_name, p.phones[2]\nFROM person p\nWHERE CARDINALITY(p.phones) = 2;",
     "D": "SELECT p.last_name, p.phones[2]\nFROM passenger p\nWHERE CARDINALITY(p.phones) = 2;",
     "E": "SELECT p.last_name, p.phones[2]\nFROM passenger p;"
    },
    "correct": [
     "D"
    ]
   },
   {
    "text": "Which of the following queries return(s) the last names of the crew members who speak 'French' and whose base airport is in 'Algeria'? (Assume no crew member lists the same language twice.)",
    "options": {
     "A": "SELECT c.last_name FROM crew c\nWHERE 'French' MEMBER OF c.languages\n  AND c.base.location.country = 'Algeria';",
     "B": "SELECT c.last_name FROM crew c\nWHERE 'French' MEMBER OF c.languages\n  AND c.base->location.country = 'Algeria';",
     "C": "SELECT c.last_name FROM crew c\nWHERE c.languages MEMBER OF 'French'\n  AND c.base->location.country = 'Algeria';",
     "D": "SELECT c.last_name\nFROM crew c, UNNEST(c.languages) AS l(lang)\nWHERE l.lang = 'French'\n  AND c.base->location.country = 'Algeria';",
     "E": "SELECT c.last_name FROM crew c\nWHERE 'French' MEMBER OF c.languages\n  AND c.base->location->country = 'Algeria';"
    },
    "correct": [
     "B",
     "D"
    ]
   },
   {
    "text": "Which of the following queries give(s), for each arrival city, the total price of the bookings, keeping only the cities where this total is above 500000?",
    "options": {
     "A": "SELECT b.flight->arr_airport->location.city, SUM(b.price)\nFROM booking b\nWHERE SUM(b.price) > 500000\nGROUP BY b.flight->arr_airport->location.city;",
     "B": "SELECT b.flight->arr_airport->location->city, SUM(b.price)\nFROM booking b\nGROUP BY b.flight->arr_airport->location->city\nHAVING SUM(b.price) > 500000;",
     "C": "SELECT b.flight->arr_airport.location.city, SUM(b.price)\nFROM booking b\nGROUP BY b.flight->arr_airport.location.city\nHAVING SUM(b.price) > 500000;",
     "D": "SELECT b.flight->arr_airport->location.city, SUM(b.price)\nFROM booking b\nGROUP BY b.flight->dep_airport->location.city\nHAVING SUM(b.price) > 500000;",
     "E": "SELECT b.flight->arr_airport->location.city, SUM(b.price)\nFROM booking b\nGROUP BY b.flight->arr_airport->location.city\nHAVING SUM(b.price) > 500000;"
    },
    "correct": [
     "E"
    ]
   },
   {
    "text": "The type person_t, the table person, the type airport_t and the table airport already exist. Which of the following pairs of statements correctly create(s) the type crew_t and the table crew, a subtable of person whose base reference may only point to rows of the table airport?",
    "options": {
     "A": "CREATE TYPE crew_t UNDER person AS (\n  staff_no CHAR(6), base REF(airport_t)) NOT FINAL;\nCREATE TABLE crew OF crew_t UNDER person (\n  base WITH OPTIONS SCOPE airport);",
     "B": "CREATE TYPE crew_t UNDER person_t AS (\n  staff_no CHAR(6), base REF(airport_t)) NOT FINAL;\nCREATE TABLE crew OF crew_t UNDER person_t (\n  base WITH OPTIONS SCOPE airport);",
     "C": "CREATE TYPE crew_t UNDER person_t AS (\n  staff_no CHAR(6), base REF(airport_t)) NOT FINAL;\nCREATE TABLE crew OF crew_t UNDER person (\n  base WITH OPTIONS SCOPE airport);",
     "D": "CREATE TYPE crew_t UNDER person_t AS (\n  staff_no CHAR(6), base REF(airport_t)) NOT FINAL;\nCREATE TABLE crew OF crew_t UNDER person (\n  base WITH OPTIONS SCOPE airport_t);",
     "E": "CREATE TABLE crew OF crew_t UNDER person (\n  base WITH OPTIONS SCOPE airport);\nCREATE TYPE crew_t UNDER person_t AS (\n  staff_no CHAR(6), base REF(airport_t)) NOT FINAL;"
    },
    "correct": [
     "C"
    ]
   },
   {
    "text": "Which of the following queries return(s) the last names of the passengers who have at least 10000 miles and who booked at least one flight departing from an airport located in 'Algeria'? (Each passenger must appear once.)",
    "options": {
     "A": "SELECT p.last_name FROM passenger p\nWHERE p.miles >= 10000\n  AND EXISTS\n    (SELECT 1 FROM booking b\n     WHERE b.passenger = p.person_ref\n       AND b.flight->dep_airport->location.country = 'Algeria');",
     "B": "SELECT p.last_name FROM passenger p\nWHERE p.miles > 10000\n  AND p.person_ref IN\n    (SELECT b.passenger FROM booking b\n     WHERE b.flight->dep_airport->location.country = 'Algeria');",
     "C": "SELECT p.last_name FROM passenger p\nWHERE p.miles >= 10000\n  AND p.person_ref IN\n    (SELECT b.passenger FROM booking b\n     WHERE b.flight IN\n       (SELECT f.flight_ref FROM flight f\n        WHERE f.dep_airport->location.country = 'Algeria'));",
     "D": "SELECT p.last_name FROM passenger p\nWHERE p.miles >= 10000\n  AND p.person_ref IN\n    (SELECT b.passenger FROM booking b\n     WHERE b.flight->arr_airport->location.country = 'Algeria');",
     "E": "SELECT p.last_name FROM passenger p\nWHERE p.miles >= 10000\n  AND p.person_ref IN\n    (SELECT b.passenger FROM booking b\n     WHERE b.flight->dep_airport->location.country = 'Algeria');"
    },
    "correct": [
     "A",
     "C",
     "E"
    ]
   },
   {
    "text": "Which of the following statements about identity and references is/are correct?",
    "options": {
     "A": "A REF is a foreign key written with another syntax: both are chosen by the designer and, in both cases, navigation needs a join.",
     "B": "A primary key is the system-given identity of an object, independent of its values and never reused.",
     "C": "SCOPE guarantees that the referenced row exists, while REFERENCES ARE CHECKED restricts the table a reference may point to.",
     "D": "An object's OID is derived from its primary key, so it changes when the key value changes.",
     "E": "A REF holds the system-given identity of a row of a typed table and is followed with ->; a foreign key is a constraint on designer-chosen values, and navigation needs a join."
    },
    "correct": [
     "E"
    ]
   },
   {
    "text": "Which of the following statements about CAP and PACELC is/are correct?",
    "options": {
     "A": "PACELC states that, even without a partition, a system must trade availability against consistency.",
     "B": "In CAP, when a partition occurs, a system that keeps operating must choose between strong consistency and availability.",
     "C": "In PACELC, HBase and Bigtable favour availability during a partition and latency otherwise.",
     "D": "In PACELC, Dynamo, Cassandra and Riak favour availability during a partition and latency otherwise, and consistency is tunable per request.",
     "E": "CAP shows that replication lets a distributed database guarantee consistency, availability and partition tolerance at the same time."
    },
    "correct": [
     "B",
     "D"
    ]
   },
   {
    "text": "Which of the following statements about why NoSQL exists and how it scales is/are correct?",
    "options": {
     "A": "Relational databases cannot be replicated or sharded, which is why NoSQL had to be invented.",
     "B": "Aggregate-oriented stores keep an object as the application uses it, so one read returns everything that belongs together.",
     "C": "Vertical scaling adds many commodity servers and partitions the data between them.",
     "D": "Graph databases are aggregate-oriented, like key-value, document and column stores.",
     "E": "Horizontal scaling grows incrementally, but partitions, failures and consistency become the application's problem."
    },
    "correct": [
     "B",
     "E"
    ]
   }
  ]
 },
 "G2": {
  "password": "SD12345",
  "schema": "CREATE TYPE stadium_t AS (name VARCHAR(40), city VARCHAR(40), capacity INTEGER) FINAL;\nperson   (person_ref, person_id, last_name, first_name, birth_date,\n          nationality VARCHAR(30), phones VARCHAR(20) ARRAY[3])\n          -- methods of person_t: full_name(), description()\nplayer   UNDER person (shirt_no CHAR(2), positions VARCHAR(10) ARRAY[3],\n          nicknames VARCHAR(30) MULTISET, club REF(club_t))\ncoach    UNDER person (licence VARCHAR(10), club REF(club_t))\nclub     (club_ref, club_name, founded INTEGER, stadium stadium_t)\ngame     (game_ref, game_no, home REF(club_t), away REF(club_t),\n          game_date DATE, attendance INTEGER)\ngoal     (game REF(game_t), scorer REF(player_t), minute INTEGER)\n-- player and coach have no subtables; game_no is the key of game;\n-- the column minute is never NULL",
  "questions": [
   {
    "text": "The table person holds 10 rows: 3 plain persons (referees), 5 players and 2 coaches. person_id is the primary key of person. Which of the following queries return(s) exactly 8 rows?",
    "options": {
     "A": "SELECT last_name FROM player\nUNION ALL\nSELECT last_name FROM ONLY (person);",
     "B": "SELECT last_name FROM person;",
     "C": "SELECT last_name FROM person\nWHERE person_id IN (SELECT person_id FROM player);",
     "D": "SELECT last_name FROM person\nWHERE person_id NOT IN (SELECT person_id FROM coach);",
     "E": "SELECT last_name FROM ONLY (person);"
    },
    "correct": [
     "A",
     "D"
    ]
   },
   {
    "text": "For each player, display the last name and the last recorded position (the last element of the array positions, which holds at most 3 elements). Which of the following queries is/are correct?",
    "options": {
     "A": "SELECT p.last_name, p.positions[CARDINALITY(p.positions) - 1]\nFROM player p;",
     "B": "SELECT p.last_name, p.positions[3]\nFROM player p;",
     "C": "SELECT p.last_name, p.positions[CARDINALITY(p.positions)]\nFROM player p;",
     "D": "SELECT p.last_name, p.positions[-1]\nFROM player p;",
     "E": "SELECT p.last_name, LAST(p.positions)\nFROM player p;"
    },
    "correct": [
     "C"
    ]
   },
   {
    "text": "Which of the following queries give(s) the last name of the scorer and the minute of every goal scored in a game of 2026 whose home club is 'JS Kabylie'?",
    "options": {
     "A": "SELECT g.scorer->last_name, g.minute\nFROM goal g\nWHERE g.scorer->club->club_name = 'JS Kabylie'\n  AND EXTRACT(YEAR FROM g.game->game_date) = 2026;",
     "B": "SELECT g.scorer->last_name, g.minute\nFROM goal g\nWHERE g.game->home->club_name = 'JS Kabylie'\n  AND EXTRACT(YEAR FROM g.game->game_date) = 2026;",
     "C": "SELECT g.scorer->last_name, g.minute\nFROM goal g\nWHERE g.game->away->club_name = 'JS Kabylie'\n  AND EXTRACT(YEAR FROM g.game->game_date) = 2026;",
     "D": "SELECT g.scorer->last_name, g.minute\nFROM goal g\nWHERE g.game->home->club_name = 'JS Kabylie'\n   OR EXTRACT(YEAR FROM g.game->game_date) = 2026;",
     "E": "SELECT g.scorer->last_name, g.minute\nFROM goal g\nWHERE g.game->home.club_name = 'JS Kabylie'\n  AND EXTRACT(YEAR FROM g.game->game_date) = 2026;"
    },
    "correct": [
     "B"
    ]
   },
   {
    "text": "The type person_t already declares METHOD description() RETURNS VARCHAR(200) and has a body for it. Which of the following sets of statements correctly give(s) player_t its own version of description()?",
    "options": {
     "A": "CREATE TYPE player_t UNDER person AS (shirt_no CHAR(2)) NOT FINAL\n  OVERRIDING METHOD description() RETURNS VARCHAR(200);\nCREATE INSTANCE METHOD description() RETURNS VARCHAR(200) FOR player_t\nBEGIN RETURN 'Player ' || SELF.shirt_no || ' - ' || SELF.full_name(); END;",
     "B": "CREATE TYPE player_t UNDER person_t AS (shirt_no CHAR(2)) NOT FINAL\n  METHOD description() RETURNS VARCHAR(200);\nCREATE INSTANCE METHOD description() RETURNS VARCHAR(200) FOR player_t\nBEGIN RETURN 'Player ' || SELF.shirt_no || ' - ' || SELF.full_name(); END;",
     "C": "CREATE TYPE player_t UNDER person_t AS (shirt_no CHAR(2)) NOT FINAL\n  OVERRIDING METHOD description() RETURNS VARCHAR(200);\nCREATE INSTANCE METHOD description() RETURNS VARCHAR(200)\nBEGIN RETURN 'Player ' || SELF.shirt_no || ' - ' || SELF.full_name(); END;",
     "D": "CREATE TYPE player_t UNDER person_t AS (shirt_no CHAR(2)) NOT FINAL\n  OVERRIDING METHOD description() RETURNS VARCHAR(200);\nCREATE INSTANCE METHOD description() RETURNS VARCHAR(200) FOR player_t\nBEGIN RETURN 'Player ' || SELF.shirt_no || ' - ' || SELF.full_name(); END;",
     "E": "CREATE TYPE player_t UNDER person_t AS (shirt_no CHAR(2)) NOT FINAL\n  OVERRIDING METHOD description() RETURNS VARCHAR(200);\nCREATE INSTANCE METHOD description() RETURNS VARCHAR(200) FOR person_t\nBEGIN RETURN 'Player ' || SELF.shirt_no || ' - ' || SELF.full_name(); END;"
    },
    "correct": [
     "D"
    ]
   },
   {
    "text": "Which of the following queries return(s) every game (one row per game, even a goalless draw) with the number of goals recorded in the table goal?",
    "options": {
     "A": "SELECT gm.game_no, COUNT(*)\nFROM game gm LEFT JOIN goal g ON g.game = gm.game_ref\nGROUP BY gm.game_no;",
     "B": "SELECT gm.game_no, COUNT(g.minute)\nFROM game gm LEFT JOIN goal g ON g.game = gm.game_ref\nGROUP BY gm.game_no;",
     "C": "SELECT gm.game_no, COUNT(g.minute)\nFROM game gm JOIN goal g ON g.game = gm.game_ref\nGROUP BY gm.game_no;",
     "D": "SELECT gm.game_no,\n       (SELECT COUNT(*) FROM goal g WHERE g.game = gm.game_ref)\nFROM game gm;",
     "E": "SELECT gm.game_no, COUNT(g.minute)\nFROM game gm LEFT JOIN goal g ON g.game->game_no = gm.game_no\nGROUP BY gm.game_no;"
    },
    "correct": [
     "B",
     "D",
     "E"
    ]
   },
   {
    "text": "Which of the following statements comparing SQL:1999 with real DBMSs is/are correct?",
    "options": {
     "A": "PostgreSQL composite types can carry methods, as in SQL:1999.",
     "B": "In PostgreSQL, INHERITS behaves like SQL:1999 table inheritance: primary keys, unique constraints and indexes are inherited by child tables.",
     "C": "PostgreSQL has no REF type: a foreign key plays the role of the reference.",
     "D": "Oracle implements SQL:1999 table inheritance, with subtables created through UNDER.",
     "E": "In PostgreSQL, a child table created with INHERITS does not inherit the parent's primary key, unique constraints, foreign keys or indexes."
    },
    "correct": [
     "C",
     "E"
    ]
   },
   {
    "text": "Which of the following statements about ACID and BASE is/are correct?",
    "options": {
     "A": "ACID and BASE are two mutually exclusive categories: a database follows exactly one of them.",
     "B": "BASE stands for Basically Available, Soft state, Eventually consistent.",
     "C": "In BASE, replicas must be identical at every instant, so stale reads cannot happen.",
     "D": "The C of ACID and the C of CAP mean the same thing: every read returns the most recent successful write.",
     "E": "Some NoSQL databases provide ACID transactions: MongoDB (multi-document transactions) and Neo4j (fully ACID)."
    },
    "correct": [
     "B",
     "E"
    ]
   },
   {
    "text": "A hospital network collects: (1) a continuous flow of heart-rate events from wearables, to be handled as they arrive; (2) readings from faulty sensors and duplicate patient accounts; (3) scans, free-text notes and JSON documents; (4) early detection of epidemics from all this data. Which of the following assignments of the five V's is/are correct?",
    "options": {
     "A": "(1) Volume, (2) Veracity, (3) Variety, (4) Value",
     "B": "(1) Velocity, (2) Variety, (3) Veracity, (4) Value",
     "C": "(1) Velocity, (2) Veracity, (3) Variety, (4) Value",
     "D": "(1) Velocity, (2) Veracity, (3) Variety, (4) Volume",
     "E": "(1) Velocity, (2) Value, (3) Variety, (4) Veracity"
    },
    "correct": [
     "C"
    ]
   }
  ]
 },
 "G3": {
  "password": "groupe03",
  "schema": "CREATE TYPE contact_t AS (email VARCHAR(60), city VARCHAR(40), country VARCHAR(40)) FINAL;\nhotel       (hotel_ref, hotel_code, name, stars INTEGER, contact contact_t)\nroom        (room_ref, room_no INTEGER, floor INTEGER, price_per_night DECIMAL(8,2),\n             amenities VARCHAR(30) MULTISET, hotel REF(hotel_t))\n             -- method of room_t: description()\nsuite       UNDER room (living_area INTEGER, services VARCHAR(30) ARRAY[3])\nfamily_room UNDER room (beds INTEGER)\nguest       (guest_ref, guest_id, last_name, first_name, birth_date,\n             phones VARCHAR(20) ARRAY[3], contact contact_t)\n             -- method of guest_t: full_name()\nreservation (guest REF(guest_t), room REF(room_t), check_in DATE, nights INTEGER)\n-- hotel_code is the key of hotel; suite and family_room have no subtables",
  "questions": [
   {
    "text": "Which of the following VALUES clauses correctly complete(s) this statement?\n\nINSERT INTO suite (room_no, floor,\n  price_per_night, amenities,\n  hotel, living_area, services)\nVALUES ...",
    "options": {
     "A": "(305, 3, 240.00,\n MULTISET['sea view', 'minibar'],\n 'ALG01',\n 65, ARRAY['spa', 'late checkout']);",
     "B": "(305, 3, 240.00,\n ARRAY['sea view', 'minibar'],\n (SELECT h.hotel_ref FROM hotel h WHERE h.hotel_code = 'ALG01'),\n 65, ARRAY['spa', 'late checkout']);",
     "C": "(305, 3, 240.00,\n MULTISET['sea view', 'minibar'],\n (SELECT h.hotel_ref FROM hotel h WHERE h.hotel_code = 'ALG01'),\n 65, ARRAY['spa', 'late checkout']);",
     "D": "(305, 3, 240.00,\n MULTISET['sea view', 'minibar'],\n (SELECT h.hotel_ref FROM hotel h WHERE h.hotel_code = 'ALG01'),\n 65, ARRAY['spa', 'late checkout', 'airport transfer', 'butler']);",
     "E": "(305, 3, 240.00,\n MULTISET['sea view', 'minibar'],\n (SELECT DEREF(h.hotel_ref) FROM hotel h WHERE h.hotel_code = 'ALG01'),\n 65, ARRAY['spa', 'late checkout']);"
    },
    "correct": [
     "C"
    ]
   },
   {
    "text": "Which of the following queries return(s), for every room of the hotels (standard rooms, suites and family rooms), the description() computed by the version of the method that belongs to the object's own type?",
    "options": {
     "A": "SELECT r.room_no, r.description()\nFROM room r;",
     "B": "SELECT r.room_no, r.room_ref->description()\nFROM ONLY (room) r;",
     "C": "SELECT r.room_no, description(r)\nFROM room r;",
     "D": "SELECT r.room_no, r.room_ref->description()\nFROM room r;",
     "E": "SELECT r.room_no, r->description()\nFROM room r;"
    },
    "correct": [
     "A",
     "D"
    ]
   },
   {
    "text": "The type is declared as follows. Which of the following definitions correctly write(s) the body of full_name() (first name, a space, then last name)?\n\nCREATE TYPE guest_t AS (\n  last_name VARCHAR(40),\n  first_name VARCHAR(40)) NOT FINAL\n  METHOD full_name() RETURNS VARCHAR(80);",
    "options": {
     "A": "CREATE INSTANCE METHOD full_name() RETURNS VARCHAR(80) FOR guest\nBEGIN\n  RETURN SELF.first_name || ' ' || SELF.last_name;\nEND;",
     "B": "CREATE INSTANCE METHOD full_name() RETURNS VARCHAR(80) FOR guest_t\nBEGIN\n  RETURN SELF.first_name || ' ' || SELF.last_name;\nEND;",
     "C": "CREATE INSTANCE METHOD full_name() RETURNS VARCHAR(80) FOR guest_t\nBEGIN\n  RETURN first_name || ' ' || last_name;\nEND;",
     "D": "CREATE INSTANCE METHOD full_name() RETURNS VARCHAR(80) FOR guest_t\nBEGIN\n  RETURN SELF.first_name + ' ' + SELF.last_name;\nEND;",
     "E": "CREATE INSTANCE METHOD full_name() RETURNS VARCHAR(80) FOR guest_t\nBEGIN\n  RETURN THIS.first_name || ' ' || THIS.last_name;\nEND;"
    },
    "correct": [
     "B"
    ]
   },
   {
    "text": "Which of the following queries return(s) the name of the hotel and the price per night of the room, for each reservation of the guest whose guest_id is 77?",
    "options": {
     "A": "SELECT r.room.hotel->name, r.room->price_per_night\nFROM reservation r\nWHERE r.guest->guest_id = 77;",
     "B": "SELECT r.room->hotel->name, r.room->price_per_night\nFROM reservation r\nWHERE r.guest->guest_id = 77;",
     "C": "SELECT r.room->hotel->name, r.room->price_per_night\nFROM reservation r\nWHERE r.guest = 77;",
     "D": "SELECT DEREF(DEREF(r.room).hotel).name,\n       DEREF(r.room).price_per_night\nFROM reservation r\nWHERE DEREF(r.guest).guest_id = 77;",
     "E": "SELECT DEREF(r.room)->hotel->name, r.room->price_per_night\nFROM reservation r\nWHERE r.guest->guest_id = 77;"
    },
    "correct": [
     "B",
     "D"
    ]
   },
   {
    "text": "Which of the following queries return(s), for each hotel, the number of its rooms (standard rooms, suites and family rooms) that offer 'sea view'? (Hotels without such a room may be absent. Assume no room lists the same amenity twice.)",
    "options": {
     "A": "SELECT r.hotel->hotel_code, COUNT(*)\nFROM room r\nWHERE 'sea view' MEMBER OF r.amenities\nGROUP BY r.hotel->hotel_code;",
     "B": "SELECT r.hotel->hotel_code, COUNT(*)\nFROM room r, UNNEST(r.amenities) AS a(amenity)\nWHERE a.amenity = 'sea view'\nGROUP BY r.hotel->hotel_code;",
     "C": "SELECT DEREF(r.hotel).hotel_code, COUNT(*)\nFROM room r\nWHERE 'sea view' MEMBER OF r.amenities\nGROUP BY DEREF(r.hotel).hotel_code;",
     "D": "SELECT r.hotel->hotel_code, COUNT(*)\nFROM ONLY (room) r\nWHERE 'sea view' MEMBER OF r.amenities\nGROUP BY r.hotel->hotel_code;",
     "E": "SELECT r.hotel->hotel_code, COUNT(*)\nFROM room r\nWHERE 'sea view' MEMBER OF r.amenities\nGROUP BY r.hotel->name;"
    },
    "correct": [
     "A",
     "B",
     "C"
    ]
   },
   {
    "text": "Which of the following situations favour(s) a separate table (like STUDENT_SKILL) over a collection column?",
    "options": {
     "A": "The values belong to one object only, such as a person's phones.",
     "B": "All the students having a given skill are searched often, and an index on skill would help.",
     "C": "There are few values, rarely searched on their own, and their order matters.",
     "D": "The values are always read together with the object.",
     "E": "The skills come from a controlled reference list and carry their own level and description."
    },
    "correct": [
     "B",
     "E"
    ]
   },
   {
    "text": "Which of the following statements correctly describe(s) the pressure on relational databases and the nature of NoSQL?",
    "options": {
     "A": "Relational databases cannot be replicated or sharded, which is why NoSQL had to be invented.",
     "B": "NoSQL systems share a common query language, so applications can move from one system to another unchanged.",
     "C": "Joins, integrity and ACID transactions remain possible on a cluster, but become costly and complex when related rows sit on different nodes.",
     "D": "NoSQL means a database without tables, and being open source is what defines it.",
     "E": "Vertical scaling has no upper limit and no single point of failure, which makes horizontal scaling unnecessary."
    },
    "correct": [
     "C"
    ]
   },
   {
    "text": "A client writes x = 1 on replica R1. R1 copies it to R2 immediately, but the message to R3 is delayed. A second client then reads x from R3 and gets 0. Which of the following statements is/are correct?",
    "options": {
     "A": "The system favours strong consistency, since R1 and R2 already hold the latest value.",
     "B": "This cannot happen in a distributed database: a write is only accepted once every replica holds it.",
     "C": "The durability of the write is violated: the value x = 1 has been lost.",
     "D": "R3 stayed available but returned a stale value: the system gives up strong consistency and R3 will converge once the delayed message arrives.",
     "E": "R3 behaves as a CP system: it answered with the last value it knew, which keeps the data consistent."
    },
    "correct": [
     "D"
    ]
   }
  ]
 }
};