// Helpers shared by the student page and the teacher page.

const $ = id => document.getElementById(id);
const sleep = ms => new Promise(r => setTimeout(r, ms));

// ---- Is config.js filled in? ------------------------------------
// Returns "" when all is fine, otherwise a sentence saying what to fix.
function configProblem() {
  if (typeof API === "undefined") {
    return "config.js was not found. Unzip the folder and keep all 4 files together.";
  }
  if (!/^https:\/\/script\.google\.com\/.+\/exec$/.test(API)) {
    return "config.js does not have your Web app URL yet. Paste it between the quotes. " +
           "It starts with https://script.google.com/ and ends with /exec.";
  }
  return "";
}

// ---- Safe storage -------------------------------------------------
// Some browsers refuse to store anything (private mode, strict settings).
// The pages must still work then; they just cannot remember across a refresh.
const store = {
  get(k)    { try { return sessionStorage.getItem(k); } catch (e) { return null; } },
  set(k, v) { try { sessionStorage.setItem(k, v); } catch (e) {} },
  remove(k) { try { sessionStorage.removeItem(k); } catch (e) {} }
};

// Sends one request to the backend and returns its answer as an object.
// When something goes wrong it throws an Error whose message says what to check.
async function api(params) {
  const problem = configProblem();
  if (problem) throw new Error(problem);

  const t0 = Date.now();
  let res;
  try {
    res = await fetch(API + "?" + new URLSearchParams(params));
  } catch (e) {
    throw new Error("Cannot reach the server. Check the internet connection, then check the URL in config.js.");
  }
  let data;
  try {
    data = await res.json();
  } catch (e) {
    throw new Error("The server answered, but not with data. In Apps Script, Deploy > Manage deployments: " +
                    "\"Who has access\" must be Anyone, and the URL in config.js must end with /exec.");
  }
  learnClock(data, t0, Date.now());
  return data;
}

// ---- Clock sync ------------------------------------------------
// Every laptop's clock is a little different. The server's reply contains
// its own time (serverTime), so we work out the gap and keep it in
// clockOffset. serverNow() then gives "the time according to the server",
// which is what makes the start (and the end) the same for everyone.
let clockOffset = 0, bestRtt = Infinity;

function learnClock(data, t0, t1) {
  if (!data.serverTime) return;
  const rtt = t1 - t0;                      // round trip: there and back
  if (rtt < bestRtt) {                      // the fastest trip is the most accurate
    bestRtt = rtt;
    clockOffset = data.serverTime - (t0 + rtt / 2);   // the server answered mid-trip
  }
}

const serverNow = () => Date.now() + clockOffset;

// 125000 ms -> "02:05"
function mmss(ms) {
  const s = Math.max(0, Math.ceil(ms / 1000));
  return String(Math.floor(s / 60)).padStart(2, "0") + ":" + String(s % 60).padStart(2, "0");
}
