/* global Office, Word */

const STORAGE_KEYS = {
  ledger: "wordTally.ledger",       // array of { id, dateISO, timestampISO, words }
  dailyGoal: "wordTally.dailyGoal",
  overallGoal: "wordTally.overallGoal",
  sessionBaseline: "wordTally.sessionBaseline", // number or null
  sessionActive: "wordTally.sessionActive"
};

const POLL_INTERVAL_MS = 1500;
const DEFAULT_DAILY_GOAL = 500;
const DEFAULT_OVERALL_GOAL = 80000;

let pollTimer = null;
let currentDocTotal = 0;

// ---------- storage helpers ----------

function loadLedger() {
  try {
    const raw = localStorage.getItem(STORAGE_KEYS.ledger);
    return raw ? JSON.parse(raw) : [];
  } catch (e) {
    return [];
  }
}

function saveLedger(ledger) {
  localStorage.setItem(STORAGE_KEYS.ledger, JSON.stringify(ledger));
}

function getGoal(key, fallback) {
  const raw = localStorage.getItem(key);
  const n = raw === null ? NaN : Number(raw);
  return Number.isFinite(n) && n >= 0 ? n : fallback;
}

function setGoal(key, value) {
  localStorage.setItem(key, String(value));
}

function getSessionBaseline() {
  const raw = localStorage.getItem(STORAGE_KEYS.sessionBaseline);
  return raw === null ? null : Number(raw);
}

function setSessionBaseline(value) {
  if (value === null) {
    localStorage.removeItem(STORAGE_KEYS.sessionBaseline);
  } else {
    localStorage.setItem(STORAGE_KEYS.sessionBaseline, String(value));
  }
}

function isSessionActive() {
  return localStorage.getItem(STORAGE_KEYS.sessionActive) === "1";
}

function setSessionActive(active) {
  localStorage.setItem(STORAGE_KEYS.sessionActive, active ? "1" : "0");
}

function todayISO() {
  const d = new Date();
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
}

// ---------- word counting ----------

function countWords(text) {
  if (!text) return 0;
  const trimmed = text.trim();
  if (!trimmed) return 0;
  return trimmed.split(/\s+/).filter(Boolean).length;
}

async function getDocWordCount() {
  return Word.run(async (context) => {
    const body = context.document.body;
    body.load("text");
    await context.sync();
    return countWords(body.text);
  });
}

// ---------- UI refs ----------

const el = {};

function cacheEls() {
  el.statusBanner = document.getElementById("status-banner");
  el.counter = document.getElementById("counter");
  el.counterSign = document.getElementById("counter-sign");
  el.counterDigits = document.getElementById("counter-digits");
  el.docTotal = document.getElementById("doc-total");
  el.btnStart = document.getElementById("btn-start");
  el.btnSave = document.getElementById("btn-save");
  el.dailyTotal = document.getElementById("daily-total");
  el.dailyGoalLabel = document.getElementById("daily-goal-label");
  el.dailyPct = document.getElementById("daily-pct");
  el.dailyBar = document.getElementById("daily-bar");
  el.overallTotal = document.getElementById("overall-total");
  el.overallGoalLabel = document.getElementById("overall-goal-label");
  el.overallPct = document.getElementById("overall-pct");
  el.overallBar = document.getElementById("overall-bar");
  el.historyChart = document.getElementById("history-chart");
  el.inputDailyGoal = document.getElementById("input-daily-goal");
  el.inputOverallGoal = document.getElementById("input-overall-goal");
  el.btnResetSession = document.getElementById("btn-reset-session");
  el.btnResetLedger = document.getElementById("btn-reset-ledger");
}

function showStatus(message) {
  if (!message) {
    el.statusBanner.hidden = true;
    return;
  }
  el.statusBanner.textContent = message;
  el.statusBanner.hidden = false;
}

// ---------- rendering ----------

function renderCounter(delta) {
  const sign = delta < 0 ? "-" : "+";
  const digits = String(Math.abs(delta)).padStart(4, "0");
  el.counterSign.textContent = sign;
  el.counterDigits.textContent = digits;
  el.counter.classList.toggle("is-negative", delta < 0);
  el.counter.classList.toggle("is-positive", delta >= 0);
  el.docTotal.textContent = currentDocTotal.toLocaleString();
}

function renderGoals() {
  const ledger = loadLedger();
  const dailyGoal = getGoal(STORAGE_KEYS.dailyGoal, DEFAULT_DAILY_GOAL);
  const overallGoal = getGoal(STORAGE_KEYS.overallGoal, DEFAULT_OVERALL_GOAL);

  const today = todayISO();
  const dailyTotal = ledger
    .filter((entry) => entry.dateISO === today)
    .reduce((sum, entry) => sum + entry.words, 0);
  const overallTotal = ledger.reduce((sum, entry) => sum + entry.words, 0);

  el.dailyTotal.textContent = Math.max(0, dailyTotal).toLocaleString();
  el.dailyGoalLabel.textContent = dailyGoal.toLocaleString();
  const dailyPct = dailyGoal > 0 ? Math.min(100, Math.round((dailyTotal / dailyGoal) * 100)) : 0;
  el.dailyPct.textContent = `${dailyPct}%`;
  el.dailyBar.style.width = `${dailyPct}%`;

  el.overallTotal.textContent = Math.max(0, overallTotal).toLocaleString();
  el.overallGoalLabel.textContent = overallGoal.toLocaleString();
  const overallPct = overallGoal > 0 ? Math.min(100, Math.round((overallTotal / overallGoal) * 100)) : 0;
  el.overallPct.textContent = `${overallPct}%`;
  el.overallBar.style.width = `${overallPct}%`;

  el.inputDailyGoal.value = dailyGoal;
  el.inputOverallGoal.value = overallGoal;
}

function renderHistory() {
  const ledger = loadLedger();
  const dailyGoal = getGoal(STORAGE_KEYS.dailyGoal, DEFAULT_DAILY_GOAL);

  const days = [];
  for (let i = 13; i >= 0; i--) {
    const d = new Date();
    d.setDate(d.getDate() - i);
    const iso = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
    const total = ledger.filter((e) => e.dateISO === iso).reduce((sum, e) => sum + e.words, 0);
    days.push({ iso, total, label: `${d.getMonth() + 1}/${d.getDate()}` });
  }

  const maxVal = Math.max(dailyGoal, ...days.map((d) => d.total), 1);

  el.historyChart.innerHTML = "";
  days.forEach((day) => {
    const col = document.createElement("div");
    col.className = "hist-col";

    const bar = document.createElement("div");
    bar.className = "hist-bar";
    if (day.total >= dailyGoal && dailyGoal > 0) bar.classList.add("has-goal-hit");
    const heightPct = Math.max(2, Math.round((Math.max(0, day.total) / maxVal) * 100));
    bar.style.height = `${heightPct}%`;
    bar.title = `${day.label}: ${day.total} words`;

    const label = document.createElement("div");
    label.className = "hist-label";
    label.textContent = day.label.split("/")[1];

    col.appendChild(bar);
    col.appendChild(label);
    el.historyChart.appendChild(col);
  });
}

function renderSessionButtons() {
  const active = isSessionActive();
  el.btnStart.textContent = active ? "Restart session" : "Start session";
  el.btnSave.disabled = !active;
}

// ---------- polling ----------

async function poll() {
  try {
    currentDocTotal = await getDocWordCount();
    showStatus(null);
  } catch (e) {
    showStatus("Could not read the document. Make sure a document is open.");
    return;
  }

  const baseline = getSessionBaseline();
  const delta = baseline === null ? 0 : currentDocTotal - baseline;
  renderCounter(delta);
}

function startPolling() {
  if (pollTimer) return;
  poll();
  pollTimer = setInterval(poll, POLL_INTERVAL_MS);
}

// ---------- actions ----------

function handleStart() {
  setSessionBaseline(currentDocTotal);
  setSessionActive(true);
  renderSessionButtons();
  renderCounter(0);
}

function handleSave() {
  const baseline = getSessionBaseline();
  if (baseline === null) return;

  const delta = currentDocTotal - baseline;
  const ledger = loadLedger();
  ledger.push({
    id: `${Date.now()}`,
    dateISO: todayISO(),
    timestampISO: new Date().toISOString(),
    words: delta
  });
  saveLedger(ledger);

  // re-baseline so the writer can keep going and save again later
  setSessionBaseline(currentDocTotal);
  renderCounter(0);
  renderGoals();
  renderHistory();
}

function handleResetSession() {
  setSessionBaseline(currentDocTotal);
  renderCounter(0);
}

function handleResetLedger() {
  const confirmed = window.confirm("This clears all saved sessions and goal history. This cannot be undone. Continue?");
  if (!confirmed) return;
  saveLedger([]);
  renderGoals();
  renderHistory();
}

function handleGoalChange(key, inputEl, fallback) {
  const value = Number(inputEl.value);
  if (Number.isFinite(value) && value >= 0) {
    setGoal(key, value);
  }
  renderGoals();
  renderHistory();
}

// ---------- init ----------

function bindEvents() {
  el.btnStart.addEventListener("click", handleStart);
  el.btnSave.addEventListener("click", handleSave);
  el.btnResetSession.addEventListener("click", handleResetSession);
  el.btnResetLedger.addEventListener("click", handleResetLedger);
  el.inputDailyGoal.addEventListener("change", () =>
    handleGoalChange(STORAGE_KEYS.dailyGoal, el.inputDailyGoal, DEFAULT_DAILY_GOAL)
  );
  el.inputOverallGoal.addEventListener("change", () =>
    handleGoalChange(STORAGE_KEYS.overallGoal, el.inputOverallGoal, DEFAULT_OVERALL_GOAL)
  );
}

Office.onReady((info) => {
  if (info.host !== Office.HostType.Word) {
    showStatus("Open this add-in inside Word to track your document.");
  }
  cacheEls();
  bindEvents();
  renderSessionButtons();
  renderGoals();
  renderHistory();
  startPolling();
});
