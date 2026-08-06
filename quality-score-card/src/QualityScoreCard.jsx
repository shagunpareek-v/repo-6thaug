import React, { useState, useMemo } from "react";
import * as XLSX from "xlsx";

const ACCENT = "#F05A22";
const ACCENT_DARK = "#C8481B";
const BG = "#f7f7f5";
const INK = "#141414";
const MUTE = "#6b6b6b";
const LINE = "#dcdcd8";

function guessColumn(headers, keywords) {
  const lower = headers.map((h) => String(h || "").toLowerCase());
  for (const kw of keywords) {
    const idx = lower.findIndex((h) => h.includes(kw));
    if (idx !== -1) return idx;
  }
  return -1;
}

function findColumnExact(headers, name) {
  const target = name.trim().toLowerCase();
  return headers.findIndex((h) => String(h || "").trim().toLowerCase() === target);
}

const SCORE_COLUMN_NAME = "QA Quality %";
const COMPLIANCE_COLUMN_NAME = "QA Compliance";

const EXCLUDED_AGENTS = ["shagun", "sp", "jarvan - team yellow"];

function isExcludedAgent(name) {
  return EXCLUDED_AGENTS.includes(String(name || "").trim().toLowerCase());
}

// Default team roster (from the org list). Grouped by each agent's listed
// Manager, which is their team captain. Only front-line roles are included
// here — captain/senior-captain/management rows are structural, not a "team".
// This can be overridden in the UI by uploading an updated roster file, so a
// future roster change doesn't require editing this tool.
const DEFAULT_ROSTER = [
  { name: "Aarthi Kannaiah Paul Raj", position: "Technical Support Specialist", manager: "Dare Amusan" },
  { name: "Arya Shah", position: "Technical Support Specialist", manager: "Dare Amusan" },
  { name: "David Chiemeka Ilechukwu", position: "Technical Support Specialist", manager: "Dare Amusan" },
  { name: "Ebenezer Iyke Chijioke", position: "Technical Support Specialist", manager: "Dare Amusan" },
  { name: "Gavish Sethi", position: "Technical Support Specialist", manager: "Dare Amusan" },
  { name: "Jheel Patel", position: "Technical Support Specialist", manager: "Dare Amusan" },
  { name: "Majid Aden Ighe", position: "Technical Support Specialist", manager: "Dare Amusan" },
  { name: "Oghomwen Maxwell Eguavoen", position: "Technical Support Specialist", manager: "Dare Amusan" },
  { name: "Rahul Sharma", position: "Technical Support Specialist", manager: "Dare Amusan" },

  { name: "Devarsh Kamleshkumar Patel", position: "Technical Support Specialist", manager: "Jarvan Chinoy" },
  { name: "Hussein Zebian", position: "Technical Support Specialist", manager: "Jarvan Chinoy" },
  { name: "Keerthana Kumaraguru", position: "Technical Support Specialist", manager: "Jarvan Chinoy" },
  { name: "Mansiben Dilipbhai Patel", position: "Technical Support Specialist", manager: "Jarvan Chinoy" },
  { name: "Mohsin Iqbal", position: "Technical Support Specialist", manager: "Jarvan Chinoy" },
  { name: "Muhammad Khizar Raza Khan", position: "Technical Support Specialist", manager: "Jarvan Chinoy" },
  { name: "Nidhi Bhanot", position: "Technical Support Specialist", manager: "Jarvan Chinoy" },
  { name: "Oluwafemi Ayodipupo Okeowo", position: "Technical Support Specialist", manager: "Jarvan Chinoy" },
  { name: "Stephanie Onyinye Onwukaike", position: "Technical Support Specialist", manager: "Jarvan Chinoy" },
  { name: "Zuhayr Ahmed", position: "Technical Support Specialist", manager: "Jarvan Chinoy" },

  { name: "Ali Masood", position: "Technical Support Specialist", manager: "Pedro Rodriguez" },
  { name: "Kunal Sharma", position: "Technical Support Specialist", manager: "Pedro Rodriguez" },
  { name: "Mareeha Sattar", position: "Technical Support Specialist", manager: "Pedro Rodriguez" },
  { name: "Muhammad Haroon", position: "Technical Support Specialist", manager: "Pedro Rodriguez" },
  { name: "Parneet Kaur Panaag", position: "Technical Support Specialist", manager: "Pedro Rodriguez" },
  { name: "Ricardo Andres Camacaro", position: "Technical Support Specialist", manager: "Pedro Rodriguez" },
  { name: "Ronald Andrew Joseph Binns", position: "Technical Support Specialist", manager: "Pedro Rodriguez" },
  { name: "Sandeep Kaur", position: "Technical Support Specialist", manager: "Pedro Rodriguez" },
  { name: "Serena Tiffany Lam", position: "Technical Support Specialist", manager: "Pedro Rodriguez" },

  { name: "Ayaz Ahmad", position: "Technical Support Specialist", manager: "Rafia Karim" },
  { name: "Dixita Arvindbhai Patel", position: "Technical Support Specialist", manager: "Rafia Karim" },
  { name: "Justin Kwodwo Richards", position: "Technical Support Specialist", manager: "Rafia Karim" },
  { name: "Kashaan Ali", position: "Technical Support Specialist", manager: "Rafia Karim" },
  { name: "Manisha Manisha", position: "Technical Support Specialist", manager: "Rafia Karim" },
  { name: "Nithin Suneel Krishna", position: "Technical Support Specialist", manager: "Rafia Karim" },
  { name: "Sharlet Annie Cherian", position: "Technical Support Specialist", manager: "Rafia Karim" },
  { name: "Shereena George", position: "Technical Support Specialist", manager: "Rafia Karim" },
  { name: "Vladan Filipovic", position: "Technical Support Specialist", manager: "Rafia Karim" },

  { name: "Abdullah Tariq", position: "Technical Support Specialist", manager: "Rebecca Paul" },
  { name: "Adeoluwa Aderemi", position: "Technical Support Specialist", manager: "Rebecca Paul" },
  { name: "Deqa Osman Yusuf", position: "Technical Support Specialist", manager: "Rebecca Paul" },
  { name: "Dhruv Janak Vyas", position: "Technical Support Specialist", manager: "Rebecca Paul" },
  { name: "Dirk Michael Goettsche", position: "Technical Support Specialist", manager: "Rebecca Paul" },
  { name: "Gul Zaib Sheikh", position: "Technical Support Specialist", manager: "Rebecca Paul" },
  { name: "Kingsley Munongo Nganyu", position: "Technical Support Specialist", manager: "Rebecca Paul" },
  { name: "Mohammad Adib Sheikh", position: "Technical Support Specialist", manager: "Rebecca Paul" },
  { name: "Stephen McFadzean", position: "Technical Support Specialist", manager: "Rebecca Paul" },
  { name: "Zeeshan Ahad Khan", position: "Technical Support Specialist", manager: "Rebecca Paul" },

  { name: "Albert Anthony Howard", position: "Technical Support Specialist", manager: "Sutuithi Mailvaganam" },
  { name: "Anirudh Ranawat", position: "Technical Support Specialist", manager: "Sutuithi Mailvaganam" },
  { name: "Arushi Agrawal", position: "Technical Support Specialist", manager: "Sutuithi Mailvaganam" },
  { name: "Blessing Oruma", position: "Technical Support Specialist", manager: "Sutuithi Mailvaganam" },
  { name: "Harsh Bhatt", position: "Technical Support Specialist", manager: "Sutuithi Mailvaganam" },
  { name: "James Mark Guising", position: "Technical Support Specialist", manager: "Sutuithi Mailvaganam" },
  { name: "Javier Alejandro Menegotti", position: "Technical Support Specialist", manager: "Sutuithi Mailvaganam" },
  { name: "Swetha Sanjeev", position: "Technical Support Specialist", manager: "Sutuithi Mailvaganam" },
];

const ROSTER_ROLE_KEYWORDS = ["captain", "manager", "senior"];

function isRosterMemberRole(position) {
  const p = String(position || "").trim().toLowerCase();
  if (!p) return true; // no position info at all — treat as a member
  return !ROSTER_ROLE_KEYWORDS.some((kw) => p.includes(kw));
}

function sumEntries(list, displayName) {
  return {
    name: displayName,
    total: list.reduce((s, e) => s + e.total, 0),
    fails: list.reduce((s, e) => s + e.fails, 0),
    scoreSum: list.reduce((s, e) => s + e.scoreSum, 0),
    scoreCount: list.reduce((s, e) => s + e.scoreCount, 0),
    failedTickets: list.reduce((acc, e) => acc.concat(e.failedTickets || []), []),
  };
}

function levenshtein(a, b) {
  const al = a.length;
  const bl = b.length;
  const dp = Array.from({ length: al + 1 }, () => new Array(bl + 1).fill(0));
  for (let i = 0; i <= al; i++) dp[i][0] = i;
  for (let j = 0; j <= bl; j++) dp[0][j] = j;
  for (let i = 1; i <= al; i++) {
    for (let j = 1; j <= bl; j++) {
      const cost = a[i - 1] === b[j - 1] ? 0 : 1;
      dp[i][j] = Math.min(dp[i - 1][j] + 1, dp[i][j - 1] + 1, dp[i - 1][j - 1] + cost);
    }
  }
  return dp[al][bl];
}

// Catches things like "Kingsley Munongo Nganyu" vs "Kingsley Munongo Ngnayu"
// (a couple of swapped/misspelled letters) without lumping together names
// that are just genuinely different, like "Khizar Khan" vs "Khizar Ali".
function namesAreCloseTypo(a, b) {
  const an = a.trim().toLowerCase();
  const bn = b.trim().toLowerCase();
  if (an === bn) return true;
  const maxLen = Math.max(an.length, bn.length);
  if (maxLen < 6) return false; // too short to safely fuzzy-match
  const dist = levenshtein(an, bn);
  return dist <= 2 && dist / maxLen <= 0.15;
}

function clusterByTypo(list) {
  const clusters = [];
  list.forEach((e) => {
    const cluster = clusters.find((c) => c.some((existing) => namesAreCloseTypo(existing.name, e.name)));
    if (cluster) cluster.push(e);
    else clusters.push([e]);
  });
  return clusters;
}

function pickCanonicalName(list) {
  return list
    .slice()
    .sort((a, b) => {
      if (b.total !== a.total) return b.total - a.total;
      if (b.name.length !== a.name.length) return b.name.length - a.name.length;
      return a.name.localeCompare(b.name);
    })[0].name;
}

// Some rows have just a first name ("Khizar") and others have the full name
// ("Khizar Khan") for the same person; some have near-identical full names
// with a typo or swapped letters ("Nganyu" vs "Ngnayu"). Merge those together
// under one canonical name, but only when it's unambiguous — if "Khizar"
// could belong to both "Khizar Khan" and "Khizar Ali" (genuinely different
// last names, not a typo of each other), leave the bare entry alone since we
// can't safely tell which one it belongs to.
function mergeNameVariants(entries) {
  const byFirstToken = new Map();
  entries.forEach((e) => {
    const firstToken = e.name.split(" ")[0].toLowerCase();
    if (!byFirstToken.has(firstToken)) byFirstToken.set(firstToken, []);
    byFirstToken.get(firstToken).push(e);
  });

  const merged = [];
  byFirstToken.forEach((group) => {
    if (group.length === 1) {
      merged.push(group[0]);
      return;
    }

    const fullVariants = group.filter((e) => e.name.trim().split(" ").length > 1);
    const bareVariants = group.filter((e) => e.name.trim().split(" ").length === 1);

    if (fullVariants.length === 0) {
      merged.push(sumEntries(group, group[0].name));
      return;
    }

    const clusters = clusterByTypo(fullVariants);

    if (clusters.length === 1) {
      const canonical = pickCanonicalName(clusters[0]);
      merged.push(sumEntries([...clusters[0], ...bareVariants], canonical));
    } else {
      clusters.forEach((cluster) => {
        const canonical = pickCanonicalName(cluster);
        merged.push(sumEntries(cluster, canonical));
      });
      bareVariants.forEach((e) => merged.push(e));
    }
  });

  return merged;
}

function normTokens(s) {
  return s.trim().toLowerCase().split(/\s+/).filter(Boolean);
}

// Two name tokens "match" if identical, or if one is a >=3-letter prefix of
// the other — catches nicknames/truncations like "Mansi" for "Mansiben" or
// "Ric" for "Ricardo" without letting very short tokens ("sp", "al") match
// almost anything.
function tokensMatch(t1, t2) {
  if (t1 === t2) return true;
  if (t1.length >= 3 && t2.length >= 3 && (t1.startsWith(t2) || t2.startsWith(t1))) return true;
  return false;
}

function allTokensCovered(smallTokens, bigTokens) {
  return smallTokens.length > 0 && smallTokens.every((t) => bigTokens.some((b) => tokensMatch(t, b)));
}

// Matches an already-canonicalized agent name against a roster name.
// Middle names, dropped surnames, and short nicknames are all tolerated —
// e.g. roster "Aarthi Kannaiah Paul Raj" matches a QA sheet entry of
// "Aarthi Raj"; "Ric" matches "Ricardo Andres Camacaro"; "Mansi Patel"
// matches "Mansiben Dilipbhai Patel". A match requires every token on the
// shorter name to be found (exactly, or as a prefix) somewhere among the
// longer name's tokens — requiring *every* token, not just one, is what
// keeps "Zaib Sheikh" from matching the wrong "<Other> Sheikh" on another
// team.
function namesRefSamePerson(agentName, rosterName) {
  const an = agentName.trim().toLowerCase();
  const rn = rosterName.trim().toLowerCase();
  if (an === rn) return true;
  if (namesAreCloseTypo(agentName, rosterName)) return true;

  const aTokens = normTokens(agentName);
  const rTokens = normTokens(rosterName);
  return aTokens.length <= rTokens.length
    ? allTokensCovered(aTokens, rTokens)
    : allTokensCovered(rTokens, aTokens);
}

// Fallback for a name that shares no token at all with the roster's legal
// name — e.g. a preferred name like "Daniel" for someone whose roster row
// reads "Oluwafemi Ayodipupo Okeowo". This only looks at the last token
// (surname) of each; the caller only trusts it when exactly one
// still-unmatched roster row shares that surname, so it never guesses
// between two different people who happen to share a last name.
function surnameMatch(agentName, rosterName) {
  const aTokens = normTokens(agentName);
  const rTokens = normTokens(rosterName);
  if (aTokens.length < 2 || rTokens.length < 2) return false;
  return tokensMatch(aTokens[aTokens.length - 1], rTokens[rTokens.length - 1]);
}

export default function QAFailFinder() {
  const [headers, setHeaders] = useState([]);
  const [rows, setRows] = useState([]);
  const [fileName, setFileName] = useState("");
  const [scoreCol, setScoreCol] = useState(-1);
  const [complianceCol, setComplianceCol] = useState(-1);
  const [nameCol, setNameCol] = useState(-1);
  const [ticketIdCol, setTicketIdCol] = useState(-1);
  const [dateCol, setDateCol] = useState(-1);
  const [reasonCol, setReasonCol] = useState(-1);
  const [spellingCol, setSpellingCol] = useState(-1);
  const [policyCol, setPolicyCol] = useState(-1);
  const [feedbackCol, setFeedbackCol] = useState(-1);
  const [threshold, setThreshold] = useState(70);
  const [sortBy, setSortBy] = useState("name");
  const [error, setError] = useState("");
  const [loading, setLoading] = useState(false);
  const [expandedAgent, setExpandedAgent] = useState(null);
  const [dateFrom, setDateFrom] = useState("");
  const [dateTo, setDateTo] = useState("");

  const roster = DEFAULT_ROSTER;

  function handleFile(e) {
    const file = e.target.files && e.target.files[0];
    if (!file) return;
    setError("");
    setLoading(true);
    setFileName(file.name);
    const reader = new FileReader();
    reader.onload = (evt) => {
      try {
        const data = new Uint8Array(evt.target.result);
        const wb = XLSX.read(data, { type: "array" });
        const sheet = wb.Sheets[wb.SheetNames[0]];
        const json = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: "" });
        if (!json.length) {
          setError("This file appears to be empty.");
          setLoading(false);
          return;
        }
        const head = json[0].map((h, i) => (h === "" ? `Column ${i + 1}` : String(h)));
        const body = json.slice(1).filter((r) => r.some((c) => String(c).trim() !== ""));
        setHeaders(head);
        setRows(body);

        const sGuess = findColumnExact(head, SCORE_COLUMN_NAME);
        const cGuess = findColumnExact(head, COMPLIANCE_COLUMN_NAME);
        const nGuess = guessColumn(head, ["agent", "name", "trainee"]);
        const tGuess = guessColumn(head, ["ticket", "case", "conversation", "zendesk", "id"]);
        const dGuess = findColumnExact(head, "Timestamp") !== -1
          ? findColumnExact(head, "Timestamp")
          : guessColumn(head, ["timestamp", "date"]);
        // These three columns, when present, are the actual breakdown of
        // *why* a ticket failed — preferred over a generic "reason" guess.
        const spellingGuess = findColumnExact(head, "QA Spelling");
        const policyGuess = findColumnExact(head, "QA Policy");
        const feedbackGuess = findColumnExact(head, "QA Feedback");
        // Generic reason/comments column, used only as a fallback when the
        // three specific columns above aren't found.
        const rGuess = guessColumn(head, ["reason", "comment", "note", "feedback", "explanation", "justification"]);
        setScoreCol(sGuess);
        setComplianceCol(cGuess);
        setNameCol(nGuess);
        setTicketIdCol(tGuess);
        setDateCol(dGuess);
        setSpellingCol(spellingGuess);
        setPolicyCol(policyGuess);
        setFeedbackCol(feedbackGuess);
        setReasonCol(rGuess !== cGuess && rGuess !== sGuess ? rGuess : -1);
        setExpandedAgent(null);
      } catch (err) {
        setError("Couldn't read that file. Make sure it's a valid .xlsx or .csv export.");
      }
      setLoading(false);
    };
    reader.onerror = () => {
      setError("Couldn't read that file.");
      setLoading(false);
    };
    reader.readAsArrayBuffer(file);
  }

  function parseScore(val) {
    if (val === "" || val == null) return null;
    // Excel stores percentage-formatted cells (e.g. displayed "78%") as the
    // raw fraction 0.78, not 78. If we get a raw number in (0,1], it's a
    // percent-formatted cell, so scale it up to match what's shown in Excel.
    if (typeof val === "number") {
      return val > 0 && val <= 1 ? Math.round(val * 10000) / 100 : val;
    }
    const cleaned = String(val).replace("%", "").trim();
    const num = parseFloat(cleaned);
    return isNaN(num) ? null : num;
  }

  // Converts a Timestamp/Date cell value into a JS Date, or null if it can't
  // be parsed. Handles three shapes seen in QA exports: a real JS Date
  // (rare, since xlsx.js usually gives raw values), an Excel serial date
  // number (days since 1899-12-30, sometimes with a fractional time-of-day),
  // and a plain string like "2026-07-29 12:54:58.883" or "2026-07-29".
  function parseRowDate(val) {
    if (val === "" || val == null) return null;
    if (val instanceof Date) return isNaN(val.getTime()) ? null : val;
    if (typeof val === "number") {
      // Excel serial date -> ms since epoch. 25569 = days between
      // 1899-12-30 and 1970-01-01.
      const ms = Math.round((val - 25569) * 86400 * 1000);
      const d = new Date(ms);
      return isNaN(d.getTime()) ? null : d;
    }
    const s = String(val).trim();
    if (!s) return null;
    const d = new Date(s.replace(" ", "T"));
    return isNaN(d.getTime()) ? null : d;
  }

  // Local-time YYYY-MM-DD, matching what an <input type="date"> both shows
  // and submits — using toISOString() here would shift the day for anyone
  // not at UTC.
  function toDateInputValue(d) {
    const yr = d.getFullYear();
    const mo = String(d.getMonth() + 1).padStart(2, "0");
    const da = String(d.getDate()).padStart(2, "0");
    return `${yr}-${mo}-${da}`;
  }

  function isNotCorrect(val) {
    return /not correct|fail/i.test(String(val || ""));
  }

  // Some QA sheets don't have a separate "reason" column at all — the
  // reason is baked into the Compliance cell itself, e.g. "Fail — cc_owner"
  // or "Not Correct - wrong article". Pull whatever follows the dash/colon.
  function extractReasonFromCompliance(complianceText) {
    const match = String(complianceText || "").match(/[-–—:]\s*(.+)$/);
    return match ? match[1].trim() : "";
  }

  // QA Spelling / QA Policy values look like "Correct — clean, no typos..."
  // or "Not correct — Outline X governs...". Only the leading status word
  // (before the first dash) tells us pass/fail — everything after it is
  // just explanation, which can read as either praise or a fault depending
  // on that leading word. So: read the leading word first, and only keep
  // the detail after the dash when the leading word says something failed.
  const STATUS_OK_WORDS = [
    "", "no", "n", "n/a", "na", "none", "-", "--", "0", "false", "clean",
    "correct", "pass", "passed", "ok", "okay", "good", "compliant",
    "met", "satisfactory", "fine", "not applicable", "positive",
    "no issue", "no issues", "no defects",
  ];
  const STATUS_BAD_WORDS = [
    "yes", "y", "true", "1", "x", "✓", "checked",
    "incorrect", "not correct", "wrong", "fail", "failed", "bad", "poor",
    "violation", "violated", "issue", "error", "not met",
    "non-compliant", "noncompliant", "not clean",
  ];

  function parseStatusValue(raw) {
    const val = String(raw || "").trim();
    if (!val) return { flagged: false, detail: "" };
    const dashMatch = val.match(/^(.*?)[-–—]\s*(.+)$/);
    const lead = (dashMatch ? dashMatch[1] : val).trim().toLowerCase();
    const detail = dashMatch ? dashMatch[2].trim() : "";
    if (STATUS_OK_WORDS.includes(lead)) return { flagged: false, detail: "" };
    if (STATUS_BAD_WORDS.includes(lead)) return { flagged: true, detail: detail || val };
    // No recognized status word — treat the whole cell as the message.
    return { flagged: true, detail: val };
  }


  // QA Spelling / QA Policy / QA Feedback all go through the same status
  // parsing, so a cell that opens with "Correct"/"Pass"/etc never leaks its
  // explanation into the reason — only genuine faults (and their detail)
  // show up, which is what an agent actually needs to improve on.
  function buildReasonFromQaColumns(r, spellingCol, policyCol, feedbackCol) {
    const parts = [];
    if (spellingCol !== -1) {
      const { flagged, detail } = parseStatusValue(r[spellingCol]);
      if (flagged) parts.push(detail ? `Spelling: ${detail}` : "Spelling issue");
    }
    if (policyCol !== -1) {
      const { flagged, detail } = parseStatusValue(r[policyCol]);
      if (flagged) parts.push(detail ? `Policy: ${detail}` : "Policy issue");
    }
    if (feedbackCol !== -1) {
      const { flagged, detail } = parseStatusValue(r[feedbackCol]);
      if (flagged) parts.push(detail || "");
    }
    return parts.filter(Boolean).join(" | ");
  }

  // The full min/max date range found in the sheet's date column, so the
  // filter inputs can be bounded/placeholder-hinted rather than starting
  // blank with no context.
  const dateRangeInData = useMemo(() => {
    if (!rows.length || dateCol === -1) return { min: null, max: null };
    let min = null;
    let max = null;
    rows.forEach((r) => {
      const d = parseRowDate(r[dateCol]);
      if (!d) return;
      if (!min || d < min) min = d;
      if (!max || d > max) max = d;
    });
    return { min, max };
  }, [rows, dateCol]);

  // Applies the date-from/date-to filter (inclusive) against the sheet's
  // Timestamp/date column before anything downstream — score card, team
  // rollup, and the failing-tickets drill-down — is computed. "To" is
  // treated as end-of-day so a single selected day includes every row from
  // that day, not just rows exactly at midnight.
  const filteredRows = useMemo(() => {
    if (dateCol === -1 || (!dateFrom && !dateTo)) return rows;
    const from = dateFrom ? new Date(dateFrom + "T00:00:00") : null;
    const to = dateTo ? new Date(dateTo + "T23:59:59.999") : null;
    return rows.filter((r) => {
      const d = parseRowDate(r[dateCol]);
      if (!d) return false;
      if (from && d < from) return false;
      if (to && d > to) return false;
      return true;
    });
  }, [rows, dateCol, dateFrom, dateTo]);

  const dateFilterActive = dateCol !== -1 && (dateFrom || dateTo);

  const agentStats = useMemo(() => {
    if (!filteredRows.length || nameCol === -1 || scoreCol === -1 || complianceCol === -1) return [];
    const map = new Map();

    filteredRows.forEach((r) => {
      const rawName = String(r[nameCol] || "")
        .trim()
        .replace(/\s*\([^)]*\)\s*$/, "")
        .trim()
        .replace(/\s+/g, " ");
      if (!rawName || isExcludedAgent(rawName)) return;
      const key = rawName.toLowerCase();

      const score = parseScore(r[scoreCol]);
      const complianceText = String(r[complianceCol] || "").trim();
      const complianceFail = isNotCorrect(complianceText);
      const scoreFail = score !== null && score <= threshold;
      const failed = complianceFail || scoreFail;

      if (!map.has(key)) {
        map.set(key, { name: rawName, total: 0, fails: 0, scoreSum: 0, scoreCount: 0, failedTickets: [] });
      }
      const entry = map.get(key);
      entry.total += 1;
      if (failed) entry.fails += 1;
      if (score !== null) {
        entry.scoreSum += score;
        entry.scoreCount += 1;
      }
      if (failed) {
        entry.failedTickets.push({
          ticketId: ticketIdCol !== -1 ? String(r[ticketIdCol] || "").trim() : "",
          date: dateCol !== -1 ? String(r[dateCol] || "").trim() : "",
          score,
          compliance: complianceText,
          reason:
            spellingCol !== -1 || policyCol !== -1 || feedbackCol !== -1
              ? buildReasonFromQaColumns(r, spellingCol, policyCol, feedbackCol)
              : reasonCol !== -1
              ? String(r[reasonCol] || "").trim()
              : extractReasonFromCompliance(complianceText),
          failedOn: complianceFail && scoreFail ? "both" : complianceFail ? "compliance" : "score",
        });
      }
    });

    const list = mergeNameVariants(Array.from(map.values())).map((e) => ({
      name: e.name,
      total: e.total,
      fails: e.fails,
      passed: e.total - e.fails,
      avgScore: e.scoreCount ? Math.round((e.scoreSum / e.scoreCount) * 10) / 10 : null,
      scoreSum: e.scoreSum,
      scoreCount: e.scoreCount,
      failedTickets: e.failedTickets || [],
    }));

    const sorters = {
      name: (a, b) => a.name.localeCompare(b.name, undefined, { sensitivity: "base" }),
      tickets: (a, b) => b.total - a.total,
      passed: (a, b) => b.passed - a.passed,
      failed: (a, b) => b.fails - a.fails,
      aggregate: (a, b) => (b.avgScore ?? -1) - (a.avgScore ?? -1),
    };
    return list.sort(sorters[sortBy] || sorters.name);
  }, [filteredRows, nameCol, scoreCol, complianceCol, ticketIdCol, dateCol, reasonCol, spellingCol, policyCol, feedbackCol, threshold, sortBy]);

  // Team-wise rollup: groups agentStats by each roster member's manager
  // (team captain). Members with no matching QA rows still show up with
  // zeros, so a TL can see their whole roster, not just reviewed agents.
  const teamStats = useMemo(() => {
    if (!agentStats.length) return { teams: [], unmatchedAgents: [] };

    const memberRoster = roster.filter((r) => isRosterMemberRole(r.position));

    // A captain's own reviewed tickets (if any) should roll into their own
    // team, even though captains aren't listed as "members" in the roster —
    // add one self-row per unique manager name so they get picked up too.
    const managerNames = Array.from(new Set(memberRoster.map((r) => r.manager.trim()).filter(Boolean)));
    const existingNames = new Set(memberRoster.map((r) => r.name.trim().toLowerCase()));
    const selfCaptainRows = managerNames
      .filter((m) => !existingNames.has(m.trim().toLowerCase()))
      .map((m) => ({ name: m, position: "Team Captain", manager: m }));

    const activeRoster = [...memberRoster, ...selfCaptainRows];
    const claimed = new Set(); // agentStats indices already assigned
    const rosterMatch = new Map(); // roster row index -> agentStats index

    // Pass 1: exact / typo-tolerant / token-overlap match (handles middle
    // names, dropped surnames, and nicknames — see namesRefSamePerson).
    activeRoster.forEach((r, ri) => {
      const idx = agentStats.findIndex((a, i) => !claimed.has(i) && namesRefSamePerson(a.name, r.name));
      if (idx !== -1) {
        claimed.add(idx);
        rosterMatch.set(ri, idx);
      }
    });

    // Pass 2: unique-surname fallback, for names that share no token with
    // the roster's legal name (e.g. a preferred name). Only applied when
    // exactly one still-unmatched roster row shares that surname.
    agentStats.forEach((a, i) => {
      if (claimed.has(i)) return;
      const candidates = [];
      activeRoster.forEach((r, ri) => {
        if (rosterMatch.has(ri)) return;
        if (surnameMatch(a.name, r.name)) candidates.push(ri);
      });
      if (candidates.length === 1) {
        claimed.add(i);
        rosterMatch.set(candidates[0], i);
      }
    });

    const byManager = new Map();
    activeRoster.forEach((r, ri) => {
      const key = r.manager.trim();
      if (!key) return;
      if (!byManager.has(key)) byManager.set(key, []);
      byManager.get(key).push({ r, ri });
    });

    const teams = Array.from(byManager.entries())
      .map(([captain, members]) => {
        let total = 0;
        let fails = 0;
        let scoreSum = 0;
        let scoreCount = 0;

        const memberRows = members
          .map(({ r, ri }) => {
            const idx = rosterMatch.get(ri);
            if (idx !== undefined) {
              const a = agentStats[idx];
              total += a.total;
              fails += a.fails;
              scoreSum += a.scoreSum;
              scoreCount += a.scoreCount;
              return { name: r.name, total: a.total, passed: a.passed, fails: a.fails, avgScore: a.avgScore, hasData: true };
            }
            return { name: r.name, total: 0, passed: 0, fails: 0, avgScore: null, hasData: false };
          })
          .sort((x, y) => x.name.localeCompare(y.name, undefined, { sensitivity: "base" }));

        return {
          captain,
          members: memberRows,
          total,
          passed: total - fails,
          fails,
          avgScore: scoreCount ? Math.round((scoreSum / scoreCount) * 10) / 10 : null,
        };
      })
      .sort((a, b) => a.captain.localeCompare(b.captain, undefined, { sensitivity: "base" }));

    const unmatchedAgents = agentStats.filter((a, i) => !claimed.has(i));
    return { teams, unmatchedAgents };
  }, [agentStats, roster]);

  function downloadScoreCard() {
    const exportHeaders = ["Agent", "Tickets", "Passed", "Failed", "Aggregate %"];
    const exportRows = agentStats.map((a) => [
      a.name,
      a.total,
      a.passed,
      a.fails,
      a.avgScore !== null ? `${a.avgScore}%` : "",
    ]);
    const ws = XLSX.utils.aoa_to_sheet([exportHeaders, ...exportRows]);
    ws["!cols"] = exportHeaders.map(() => ({ wch: 24 }));
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Quality Score Card");

    if (teamStats.teams.length) {
      const teamHeaders = ["Team Captain", "Team Members", "Tickets", "Passed", "Failed", "Aggregate %"];
      const teamRows = teamStats.teams.map((t) => [
        t.captain,
        t.members.map((m) => m.name).join(", "),
        t.total,
        t.passed,
        t.fails,
        t.avgScore !== null ? `${t.avgScore}%` : "",
      ]);
      const wsTeam = XLSX.utils.aoa_to_sheet([teamHeaders, ...teamRows]);
      wsTeam["!cols"] = [{ wch: 22 }, { wch: 60 }, { wch: 12 }, { wch: 12 }, { wch: 12 }, { wch: 14 }];
      XLSX.utils.book_append_sheet(wb, wsTeam, "Team Performance");
    }

    XLSX.writeFile(wb, "quality_score_card.xlsx");
  }

  const ready = headers.length > 0;
  const mapped = scoreCol !== -1 && complianceCol !== -1;

  return (
    <div
      style={{
        fontFamily: "'IBM Plex Sans', system-ui, sans-serif",
        background: BG,
        color: INK,
        minHeight: "100%",
        padding: "28px 24px",
        boxSizing: "border-box",
        borderTop: `4px solid ${ACCENT}`,
      }}
    >
      <style>{`
        @import url('https://fonts.googleapis.com/css2?family=IBM+Plex+Sans:wght@400;500;600&family=IBM+Plex+Mono:wght@500&display=swap');
        * { box-sizing: border-box; }
        .qff-btn {
          background: ${ACCENT}; color: white; border: none; border-radius: 6px;
          padding: 9px 16px; font-weight: 600; font-size: 13.5px; cursor: pointer;
          font-family: inherit;
        }
        .qff-btn:hover { background: ${ACCENT_DARK}; }
        .qff-btn:disabled { background: #b9b9b9; cursor: not-allowed; }
        .qff-btn-ghost {
          background: white; color: ${ACCENT}; border: 1px solid ${ACCENT}; border-radius: 6px;
          padding: 8px 14px; font-weight: 600; font-size: 13px; cursor: pointer;
          font-family: inherit;
        }
        .qff-btn-ghost:hover { background: #fdf0ea; }
        .qff-select {
          font-family: inherit; font-size: 13px; padding: 6px 8px; border-radius: 5px;
          border: 1px solid ${LINE}; background: white; color: ${INK};
        }
        table.qff-table { border-collapse: collapse; width: 100%; font-size: 13px; }
        table.qff-table th {
          text-align: left; padding: 8px 10px; background: #ececea; border-bottom: 2px solid ${LINE};
          font-size: 11px; text-transform: uppercase; letter-spacing: 0.04em; color: ${MUTE};
          position: sticky; top: 0;
        }
        .qff-th-sub {
          font-size: 10px; text-transform: none; letter-spacing: 0; font-weight: 400;
          color: ${MUTE}; margin-top: 3px; white-space: normal; max-width: 200px; line-height: 1.35;
        }
        table.qff-table td {
          padding: 8px 10px; border-bottom: 1px solid ${LINE}; vertical-align: top;
        }
        table.qff-table tr:nth-child(even) td { background: #fbfbfa; }
        .qff-member-pill {
          display: inline-block; padding: 2px 8px; margin: 2px 4px 2px 0;
          border-radius: 999px; background: #ececea; font-size: 11.5px;
        }
        .qff-member-pill.qff-no-data { color: ${MUTE}; }
        .qff-row-clickable { cursor: pointer; }
        .qff-row-clickable:hover td { background: #f1f2fb; }
        table.qff-drill-table { border-collapse: collapse; width: 100%; font-size: 12.5px; background: white; border-radius: 6px; overflow: hidden; }
        table.qff-drill-table th {
          text-align: left; padding: 6px 10px; background: #f1f1ef; border-bottom: 1px solid ${LINE};
          font-size: 10.5px; text-transform: uppercase; letter-spacing: 0.03em; color: ${MUTE};
        }
        table.qff-drill-table td { padding: 6px 10px; border-bottom: 1px solid ${LINE}; }
        table.qff-drill-table tr:last-child td { border-bottom: none; }
      `}</style>

      <div style={{ maxWidth: 1000, margin: "0 auto" }}>
        <div style={{ marginBottom: 22 }}>
          <div style={{ display: "flex", alignItems: "baseline", gap: 10, marginBottom: 14 }}>
            <span
              style={{
                fontWeight: 700,
                fontSize: 23,
                letterSpacing: "-0.01em",
                color: ACCENT,
              }}
            >
              Boldr<span aria-hidden="true">.</span>
            </span>
            <span style={{ width: 1, height: 14, background: LINE }} />
            <span
              style={{
                fontSize: 11,
                letterSpacing: "0.08em",
                color: MUTE,
                fontFamily: "'IBM Plex Mono', monospace",
                textTransform: "uppercase",
              }}
            >
              QA Review
            </span>
          </div>
          <h1 style={{ fontSize: 24, fontWeight: 600, margin: 0 }}>Quality score card</h1>
          <p style={{ color: MUTE, fontSize: 13.5, marginTop: 6, maxWidth: 640, lineHeight: 1.5 }}>
            Upload a QA review export and this tool reads it entirely in your browser — nothing is
            sent to a server. It reads each row's Agent, {SCORE_COLUMN_NAME}, and{" "}
            {COMPLIANCE_COLUMN_NAME}, matches agent names to Boldr's team roster (handling
            nicknames, typos, and dropped names), then rolls everything up into pass/fail counts and
            an aggregate score per agent and per team — click a row to see exactly which tickets
            failed and why.
          </p>
        </div>

        <div
          style={{
            border: `1px dashed ${LINE}`,
            borderRadius: 10,
            padding: 20,
            background: "white",
            marginBottom: 20,
            display: "flex",
            alignItems: "center",
            gap: 16,
            flexWrap: "wrap",
          }}
        >
          <label className="qff-btn" style={{ display: "inline-block" }}>
            {fileName ? "Choose a different file" : "Upload spreadsheet"}
            <input
              type="file"
              accept=".xlsx,.xls,.csv"
              onChange={handleFile}
              style={{ display: "none" }}
            />
          </label>
          {fileName && (
            <span style={{ fontSize: 13, color: MUTE }}>
              {fileName} — {rows.length} row{rows.length === 1 ? "" : "s"} read
            </span>
          )}
          {loading && <span style={{ fontSize: 13, color: MUTE }}>Reading…</span>}
          {error && <span style={{ fontSize: 13, color: "#b23b3b" }}>{error}</span>}
        </div>

        {ready && (
          <div
            style={{
              border: `1px dashed ${LINE}`,
              borderRadius: 10,
              padding: 16,
              background: "white",
              marginBottom: 20,
              display: "flex",
              alignItems: "center",
              gap: 14,
              flexWrap: "wrap",
            }}
          >
            {dateCol === -1 ? (
              <span style={{ fontSize: 12.5, color: MUTE }}>
                No Timestamp/date column found in this file — date filtering isn't available.
              </span>
            ) : (
              <>
                <span style={{ fontSize: 11.5, color: MUTE, textTransform: "uppercase", letterSpacing: "0.04em" }}>
                  Filter by date
                </span>
                <div style={{ display: "flex", alignItems: "center", gap: 6 }}>
                  <span style={{ fontSize: 12.5, color: MUTE }}>From</span>
                  <input
                    type="date"
                    className="qff-select"
                    value={dateFrom}
                    min={dateRangeInData.min ? toDateInputValue(dateRangeInData.min) : undefined}
                    max={dateRangeInData.max ? toDateInputValue(dateRangeInData.max) : undefined}
                    onChange={(e) => setDateFrom(e.target.value)}
                  />
                </div>
                <div style={{ display: "flex", alignItems: "center", gap: 6 }}>
                  <span style={{ fontSize: 12.5, color: MUTE }}>To</span>
                  <input
                    type="date"
                    className="qff-select"
                    value={dateTo}
                    min={dateRangeInData.min ? toDateInputValue(dateRangeInData.min) : undefined}
                    max={dateRangeInData.max ? toDateInputValue(dateRangeInData.max) : undefined}
                    onChange={(e) => setDateTo(e.target.value)}
                  />
                </div>
                {dateFilterActive && (
                  <button
                    className="qff-btn-ghost"
                    onClick={() => {
                      setDateFrom("");
                      setDateTo("");
                    }}
                  >
                    Clear
                  </button>
                )}
                {dateRangeInData.min && dateRangeInData.max && (
                  <span style={{ fontSize: 12, color: MUTE }}>
                    Data spans {toDateInputValue(dateRangeInData.min)} to {toDateInputValue(dateRangeInData.max)}
                  </span>
                )}
                {dateFilterActive && (
                  <span style={{ fontSize: 12.5, color: ACCENT, fontWeight: 600 }}>
                    {filteredRows.length} of {rows.length} row{rows.length === 1 ? "" : "s"} in range
                  </span>
                )}
              </>
            )}
          </div>
        )}

        {ready && mapped && (
          <div
            style={{
              background: "white",
              border: `1px solid ${LINE}`,
              borderRadius: 10,
              padding: 18,
              marginBottom: 20,
            }}
          >
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 12, flexWrap: "wrap", gap: 12 }}>
              <div style={{ fontSize: 11, color: MUTE, textTransform: "uppercase", letterSpacing: "0.04em" }}>
                Quality score card
              </div>
              <div style={{ display: "flex", alignItems: "center", gap: 16, flexWrap: "wrap" }}>
                <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
                  <span style={{ fontSize: 11.5, color: MUTE }}>Sort by</span>
                  <select className="qff-select" value={sortBy} onChange={(e) => setSortBy(e.target.value)}>
                    <option value="name">Agent name (A–Z)</option>
                    <option value="tickets">Tickets</option>
                    <option value="passed">Passed</option>
                    <option value="failed">Failed</option>
                    <option value="aggregate">Aggregate %</option>
                  </select>
                </div>
                <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
                  <span style={{ fontSize: 11.5, color: MUTE }}>Fail threshold (score ≤)</span>
                  <input
                    type="number"
                    className="qff-select"
                    style={{ width: 60 }}
                    value={threshold}
                    onChange={(e) => setThreshold(Number(e.target.value))}
                  />
                </div>
                {agentStats.length > 0 && (
                  <button className="qff-btn" onClick={downloadScoreCard}>
                    Download as .xlsx
                  </button>
                )}
              </div>
            </div>
            {nameCol === -1 ? (
              <div style={{ color: MUTE, fontSize: 13.5 }}>No agent name column detected — can't build the score card.</div>
            ) : agentStats.length === 0 ? (
              <div style={{ color: MUTE, fontSize: 13.5 }}>
                {dateFilterActive ? "No cases fall within the selected date range." : "No cases found in this file."}
              </div>
            ) : (
              <div style={{ border: `1px solid ${LINE}`, borderRadius: 8, overflow: "auto", maxHeight: 480 }}>
                <table className="qff-table">
                  <thead>
                    <tr>
                      <th style={{ width: 22 }}></th>
                      <th>Agent</th>
                      <th>
                        Tickets
                        <div className="qff-th-sub">Total cases reviewed</div>
                      </th>
                      <th>
                        Passed
                        <div className="qff-th-sub">Tickets not marked Failed</div>
                      </th>
                      <th>
                        Failed
                        <div className="qff-th-sub">Compliance = Fail/Not correct, or score ≤ threshold — click to view</div>
                      </th>
                      <th>
                        Aggregate %
                        <div className="qff-th-sub">Average of {SCORE_COLUMN_NAME} across tickets</div>
                      </th>
                    </tr>
                  </thead>
                  <tbody>
                    {agentStats.map((a, i) => {
                      const isOpen = expandedAgent === a.name;
                      return (
                        <React.Fragment key={i}>
                          <tr
                            className="qff-row-clickable"
                            onClick={() => setExpandedAgent(isOpen ? null : a.name)}
                          >
                            <td style={{ color: MUTE, fontSize: 11 }}>{isOpen ? "▾" : "▸"}</td>
                            <td>{a.name}</td>
                            <td>{a.total}</td>
                            <td style={{ color: "#2f7a3d", fontWeight: 600 }}>{a.passed}</td>
                            <td style={{ color: a.fails > 0 ? "#b23b3b" : INK, fontWeight: a.fails > 0 ? 600 : 400 }}>{a.fails}</td>
                            <td
                              style={{
                                fontFamily: "'IBM Plex Mono', monospace",
                                fontWeight: 600,
                                whiteSpace: "nowrap",
                                color: a.avgScore !== null && a.avgScore < threshold ? "#b23b3b" : INK,
                              }}
                            >
                              {a.avgScore !== null ? `${a.avgScore}%` : "—"}
                            </td>
                          </tr>
                          {isOpen && (
                            <tr>
                              <td colSpan={6} style={{ background: "#fbfbfa", padding: "10px 10px 14px 34px" }}>
                                {a.failedTickets.length === 0 ? (
                                  <div style={{ color: MUTE, fontSize: 12.5 }}>No failed tickets for {a.name}.</div>
                                ) : (
                                  <table className="qff-drill-table">
                                    <thead>
                                      <tr>
                                        {ticketIdCol !== -1 && <th>Ticket</th>}
                                        {dateCol !== -1 && <th>Date</th>}
                                        <th>Score</th>
                                        <th>Compliance</th>
                                        <th>Reason</th>
                                        <th>Why it failed</th>
                                      </tr>
                                    </thead>
                                    <tbody>
                                      {a.failedTickets.map((t, ti) => (
                                        <tr key={ti}>
                                          {ticketIdCol !== -1 && <td>{t.ticketId || "—"}</td>}
                                          {dateCol !== -1 && <td>{t.date || "—"}</td>}
                                          <td style={{ fontFamily: "'IBM Plex Mono', monospace" }}>
                                            {t.score !== null ? `${t.score}%` : "—"}
                                          </td>
                                          <td>{t.compliance || "—"}</td>
                                          <td>{t.reason || "—"}</td>
                                          <td style={{ color: MUTE }}>
                                            {t.failedOn === "both"
                                              ? "Compliance + low score"
                                              : t.failedOn === "compliance"
                                              ? "Compliance"
                                              : `Score ≤ ${threshold}`}
                                          </td>
                                        </tr>
                                      ))}
                                    </tbody>
                                  </table>
                                )}
                              </td>
                            </tr>
                          )}
                        </React.Fragment>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            )}
          </div>
        )}

        {ready && mapped && agentStats.length > 0 && (
          <div
            style={{
              background: "white",
              border: `1px solid ${LINE}`,
              borderRadius: 10,
              padding: 18,
              marginBottom: 20,
            }}
          >
            <div style={{ fontSize: 11, color: MUTE, textTransform: "uppercase", letterSpacing: "0.04em", marginBottom: 12 }}>
              Team performance
            </div>
            {teamStats.teams.length === 0 ? (
              <div style={{ color: MUTE, fontSize: 13.5 }}>No team roster loaded.</div>
            ) : (
              <div style={{ border: `1px solid ${LINE}`, borderRadius: 8, overflow: "auto", maxHeight: 560 }}>
                <table className="qff-table">
                  <thead>
                    <tr>
                      <th>Team Captain</th>
                      <th>
                        Team Members
                        <div className="qff-th-sub">Grey pill = no tickets found for this person</div>
                      </th>
                      <th>
                        Tickets
                        <div className="qff-th-sub">Total across the team</div>
                      </th>
                      <th>Passed</th>
                      <th>Failed</th>
                      <th>
                        Aggregate %
                        <div className="qff-th-sub">Weighted average across the team</div>
                      </th>
                    </tr>
                  </thead>
                  <tbody>
                    {teamStats.teams.map((t, i) => (
                      <tr key={i}>
                        <td style={{ fontWeight: 600, whiteSpace: "nowrap" }}>{t.captain}</td>
                        <td style={{ minWidth: 260 }}>
                          {t.members.map((m, j) => (
                            <span key={j} className={`qff-member-pill${m.hasData ? "" : " qff-no-data"}`}>
                              {m.name}
                            </span>
                          ))}
                        </td>
                        <td>{t.total}</td>
                        <td style={{ color: "#2f7a3d", fontWeight: 600 }}>{t.passed}</td>
                        <td style={{ color: t.fails > 0 ? "#b23b3b" : INK, fontWeight: t.fails > 0 ? 600 : 400 }}>{t.fails}</td>
                        <td
                          style={{
                            fontFamily: "'IBM Plex Mono', monospace",
                            fontWeight: 600,
                            whiteSpace: "nowrap",
                            color: t.avgScore !== null && t.avgScore < threshold ? "#b23b3b" : INK,
                          }}
                        >
                          {t.avgScore !== null ? `${t.avgScore}%` : "—"}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            )}
            {teamStats.unmatchedAgents.length > 0 && (
              <div style={{ marginTop: 12, fontSize: 12.5, color: MUTE }}>
                Not found on the roster (not counted in any team above): {teamStats.unmatchedAgents.map((a) => a.name).join(", ")}
              </div>
            )}
          </div>
        )}

        {ready && !mapped && (
          <div style={{ color: MUTE, fontSize: 13.5 }}>
            Couldn't find columns named "{SCORE_COLUMN_NAME}" and "{COMPLIANCE_COLUMN_NAME}" in this file. Rename the columns and re-upload.
          </div>
        )}
      </div>
    </div>
  );
}
