// ============================================================
// The ONLY file you need to edit.
// ============================================================

// Paste the Web app URL from Apps Script (Deploy > Manage deployments).
// It ends with /exec and stays the same when you deploy a new version.
const API = "https://script.google.com/macros/s/AKfycbz5ajasixbvSToGw-24R-oDUTrwkzSYBdaDjmyvDi22bCJXwVk55wZkMPUmF5gHGqDEeg/exec";

// How often a student's page asks the server what is happening (milliseconds).
// A random 0-1 second is added so 30 laptops do not all ask at the same instant.
const POLL_MS = 3000;

// How often your teacher page refreshes its list (milliseconds).
const TEACHER_POLL_MS = 3000;
