"use strict";

/* ------------------------------------------------------------------ *
 * Interactive, editable spreadsheet demo of the nonprofit's tools.
 * Pure vanilla JS so it runs on GitHub Pages with no build step.
 * ------------------------------------------------------------------ */

const STORAGE_KEY = "nonprofit-demo-v7";

const CARE_EMBED_URL =
  "https://docs.google.com/spreadsheets/d/e/2PACX-1vQK0WJJcJ5OSlwZWI3OuW1m5O3p0ZiuiX9CgY5c0LjM1iJ4n9E1uxOQ8VIHwBPgBbX-YfmvprYXqXMy/pubhtml?widget=true&headers=false";

const STRATEGY_EMBED_URL =
  "https://docs.google.com/spreadsheets/d/e/2PACX-1vSKPVBWsSDNe3E57Yt6ZIivtj-Qwr8YIt5SRjt2bKLtKd7mh4NK7a7YWxjUti4gkbTFsf8XWGjsdgyK/pubhtml?widget=true&headers=false";

const GRANTS_EMBED_URL =
  "https://docs.google.com/spreadsheets/d/e/2PACX-1vQfIfvKn3rvd5FbnZz9GP8JbqN8bkUSpmiWR5T-42ovXGvnRNe4JsKlL9Jl8Q6729Ief2q_IbMLqcEx/pubhtml?widget=true&headers=false";

const SELECT_OPTIONS = {
  status: ["", "Not Started", "In Progress", "Completed", "Attended", "Missed", "Scheduled"],
  priority: ["", "P1", "P2", "P3"],
  eligible: ["", "yes", "maybe", "no"],
  incomingStatus: ["", "New", "Reviewing", "Moved to Tracker", "Declined"],
  trackerStatus: ["", "Not Started", "Draft In Progress", "Ready For Review", "Final Copy", "Submitted"],
  resultStatus: ["", "Awarded", "Not Awarded", "Did Not Apply", "Pending"],
};

/* ---------- Column schemas (kept out of saved state, derived by id) ---------- */
function col(name, opts = {}) {
  return { name, type: opts.type || "text", w: opts.w || 140 };
}

const SCHEMAS = {
  strat: [
    col("Strategy", { w: 150 }),
    col("Task / Question", { w: 260 }),
    col("Status", { type: "status", w: 150 }),
    col("Owner", { w: 130 }),
    col("Due Date", { w: 120 }),
    col("Priority", { type: "priority", w: 110 }),
    col("Notes", { w: 240 }),
  ],
  grant: [
    col("Grant + Link to Folder", { w: 230 }),
    col("Funder + Link to Opportunity", { w: 230 }),
    col("Priority", { type: "priority", w: 110 }),
    col("Deadline", { w: 130 }),
    col("Notes", { w: 260 }),
  ],
  top: [
    col("Strategy", { w: 150 }),
    col("Task / Question", { w: 260 }),
    col("Status", { type: "status", w: 150 }),
    col("Owner", { w: 130 }),
    col("Due Date", { w: 120 }),
    col("Notes", { w: 260 }),
  ],
  overview: [col("Fund Development Strategy", { w: 200 }), col("Description", { w: 640 })],
  case: [
    col("Meeting Day", { w: 120 }),
    col("Interaction Type", { w: 200 }),
    col("Status", { type: "status", w: 150 }),
    col("Action Items", { w: 300 }),
    col("Additional Notes", { w: 300 }),
  ],
  todo: [
    col("Task", { w: 300 }),
    col("Client", { w: 130 }),
    col("Due Date", { w: 120 }),
    col("Status", { type: "status", w: 150 }),
  ],
  text: [col("Things to Notice", { w: 760 })],
  toc: [col("Page", { w: 220 }), col("Intention", { w: 600 })],
  gdash: [col("Metric", { w: 300 }), col("Value", { w: 180 })],
  incoming: [
    col("Date Added", { w: 120 }),
    col("Title", { w: 320 }),
    col("Agency", { w: 220 }),
    col("Deadline", { w: 120 }),
    col("Award Amount", { w: 130 }),
    col("Eligible?", { type: "eligible", w: 110 }),
    col("Relevance", { w: 100 }),
    col("Reason", { w: 360 }),
    col("Link", { w: 150 }),
    col("Status", { type: "incomingStatus", w: 160 }),
  ],
  tracker: [
    col("Grant + Link to Folder", { w: 240 }),
    col("Funder + Link to Opportunity", { w: 250 }),
    col("Status", { type: "trackerStatus", w: 170 }),
    col("Focus Area", { w: 200 }),
    col("Amount", { w: 120 }),
    col("Timeline", { w: 130 }),
    col("Deadline", { w: 120 }),
    col("Next Steps & Notes", { w: 280 }),
  ],
  results: [
    col("Grant", { w: 240 }),
    col("Funder", { w: 220 }),
    col("Status", { type: "resultStatus", w: 150 }),
    col("Amount Awarded", { w: 140 }),
    col("Amount Requested", { w: 150 }),
    col("Month Applied", { w: 130 }),
    col("Notes", { w: 320 }),
  ],
};

/* ---------- Default workbook data (all fictional) ---------- */
function buildDefaults() {
  return {
    care: {
      key: "care",
      title: "Care Coordination & Case Notes",
      embed: CARE_EMBED_URL,
      sheets: [],
    },

    grants: {
      key: "grants",
      title: "Grant Tracker Dashboard",
      embed: GRANTS_EMBED_URL,
      sheets: [],
    },

    strategy: {
      key: "strategy",
      title: "Development Strategy Dashboard",
      embed: STRATEGY_EMBED_URL,
      sheets: [],
    },
  };
}

const TOOL_ORDER = [
  { key: "care", label: "Care Coordination" },
  { key: "grants", label: "Grant Tracker" },
  { key: "strategy", label: "Development Strategy" },
];

/* ---------- State ---------- */
let state = loadState();
let activeWb = "care";
const activeSheet = { care: "Jordan M.", grants: "FY26-27 Grants Tracker", strategy: "Top Priorities" };

function clone(obj) {
  return JSON.parse(JSON.stringify(obj));
}

function loadState() {
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    if (raw) return JSON.parse(raw);
  } catch (err) {
    /* ignore corrupt storage */
  }
  return clone(buildDefaults());
}

let saveTimer = null;
function saveState() {
  try {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(state));
  } catch (err) {
    /* storage may be unavailable; demo still works in-memory */
  }
}
function scheduleSave() {
  clearTimeout(saveTimer);
  saveTimer = setTimeout(saveState, 400);
}

/* ---------- DOM helpers ---------- */
function el(tag, className) {
  const node = document.createElement(tag);
  if (className) node.className = className;
  return node;
}

function colLetter(index) {
  let letter = "";
  let n = index;
  do {
    letter = String.fromCharCode(65 + (n % 26)) + letter;
    n = Math.floor(n / 26) - 1;
  } while (n >= 0);
  return letter;
}

function getSheet(wbKey, sheetName) {
  return state[wbKey].sheets.find((s) => s.name === sheetName);
}

/* ---------- Pills ---------- */
const VALUE_CLASS = {
  P1: "p1", P2: "p2", P3: "p3",
  "In Progress": "s-prog",
  Completed: "s-done", Attended: "s-done",
  "Not Started": "s-idle",
  Missed: "s-miss",
  Scheduled: "s-sched",
  yes: "s-prog", maybe: "s-amber", no: "s-miss",
  New: "s-idle", Reviewing: "s-amber", "Moved to Tracker": "s-prog", Declined: "s-miss",
  "Draft In Progress": "s-amber",
  "Ready For Review": "s-sched",
  "Final Copy": "s-done",
  Submitted: "s-prog",
  Awarded: "s-prog",
  "Not Awarded": "s-miss",
  "Did Not Apply": "s-idle",
  Pending: "s-amber",
};

function classForValue(value) {
  return VALUE_CLASS[value] || "";
}

function isSelectType(type) {
  return Object.prototype.hasOwnProperty.call(SELECT_OPTIONS, type);
}

function buildSelect(type, value) {
  const options = SELECT_OPTIONS[type] || [""];
  const select = el("select", "pill-select " + classForValue(value));
  options.forEach((opt) => {
    const option = document.createElement("option");
    option.value = opt;
    option.textContent = opt === "" ? "—" : opt;
    if (opt === value) option.selected = true;
    select.appendChild(option);
  });
  return select;
}

/* ---------- Automation: roll up P1 items into Top Priorities ---------- */
function recomputeTopPriorities(wb) {
  const top = wb.sheets.find((s) => s.computed);
  if (!top) return;
  const rows = [];
  wb.sheets.forEach((sheet) => {
    if (sheet.computed || sheet.schema === "overview") return;
    if (sheet.schema === "grant") {
      sheet.rows.forEach((r) => {
        if (r[2] === "P1" && (r[0] || "").trim()) {
          rows.push(["Grants", r[0], "", "", r[3] || "", r[4] || ""]);
        }
      });
    } else if (sheet.schema === "strat") {
      sheet.rows.forEach((r) => {
        if (r[5] === "P1" && (r[1] || "").trim()) {
          rows.push([r[0] || sheet.name, r[1], r[2] || "", r[3] || "", r[4] || "", r[6] || ""]);
        }
      });
    }
  });
  top.rows = rows;
}

/* ---------- Grid rendering ---------- */
function buildGrid(wb, sheet) {
  const cols = SCHEMAS[sheet.schema];
  const table = el("table", "grid");

  const colgroup = el("colgroup");
  colgroup.appendChild(el("col", "rownum-col"));
  cols.forEach((c) => {
    const cc = el("col");
    cc.style.width = c.w + "px";
    colgroup.appendChild(cc);
  });
  table.appendChild(colgroup);

  const thead = el("thead");
  const letterRow = el("tr", "letter-row");
  letterRow.appendChild(el("th", "corner"));
  cols.forEach((_c, i) => {
    const th = el("th", "letter");
    th.textContent = colLetter(i);
    letterRow.appendChild(th);
  });
  thead.appendChild(letterRow);
  table.appendChild(thead);

  const tbody = el("tbody");

  const fieldRow = el("tr", "field-row");
  const fieldNum = el("th", "rownum");
  fieldNum.textContent = "1";
  fieldRow.appendChild(fieldNum);
  cols.forEach((c) => {
    const td = el("td", "field");
    td.textContent = c.name;
    fieldRow.appendChild(td);
  });
  tbody.appendChild(fieldRow);

  sheet.rows.forEach((row, ri) => {
    const tr = el("tr");
    const rn = el("th", "rownum");
    rn.textContent = String(ri + 2);
    tr.appendChild(rn);

    cols.forEach((c, ci) => {
      const value = row[ci] == null ? "" : row[ci];
      const cellReadOnly =
        sheet.readOnly || (sheet.derived && !(sheet.editableCols || []).includes(ci));

      if (cellReadOnly) {
        const td = el("td", "cell ro");
        if (isSelectType(c.type)) {
          td.innerHTML = value ? `<span class="pill ${classForValue(value)}"></span>` : "";
          if (value) td.firstChild.textContent = value;
        } else {
          td.textContent = value;
        }
        tr.appendChild(td);
        return;
      }

      if (isSelectType(c.type)) {
        const td = el("td", "cell cell-select");
        const select = buildSelect(c.type, value);
        select.addEventListener("change", () => {
          row[ci] = select.value;
          select.className = "pill-select " + classForValue(select.value);
          onEdit(wb, sheet, true);
        });
        td.appendChild(select);
        tr.appendChild(td);
        return;
      }

      const td = el("td", "cell");
      td.contentEditable = "true";
      td.spellcheck = false;
      td.textContent = value;
      td.addEventListener("input", () => {
        row[ci] = td.innerText;
        scheduleSave();
      });
      td.addEventListener("blur", () => {
        row[ci] = td.innerText;
        onEdit(wb, sheet, false);
      });
      tr.appendChild(td);
    });

    tbody.appendChild(tr);
  });

  table.appendChild(tbody);
  return table;
}

/* ---------- Automation: Grants Dashboard summary ---------- */
function parseMoney(value) {
  const digits = String(value || "").replace(/[^0-9.]/g, "");
  const amount = parseFloat(digits);
  return Number.isFinite(amount) ? amount : 0;
}

function formatMoney(amount) {
  return "$" + Math.round(amount).toLocaleString("en-US");
}

function recomputeGrantsDashboard(wb) {
  const dash = wb.sheets.find((s) => s.computed);
  if (!dash) return;
  let requested = 0;
  let awarded = 0;
  const counts = { Awarded: 0, "Not Awarded": 0, "Did Not Apply": 0, Pending: 0 };
  let trackerActive = 0;
  let incoming = 0;
  wb.sheets.forEach((sheet) => {
    if (sheet.schema === "results") {
      sheet.rows.forEach((r) => {
        if (!(r[0] || "").trim() && !(r[1] || "").trim()) return;
        requested += parseMoney(r[4]);
        // Only awarded rows contribute to "Total Awarded"; fall back to the
        // requested amount when no explicit award amount has been entered yet.
        if (r[2] === "Awarded") awarded += parseMoney(r[3]) || parseMoney(r[4]);
        if (counts[r[2]] != null) counts[r[2]] += 1;
      });
    } else if (sheet.schema === "tracker") {
      sheet.rows.forEach((r) => { if ((r[0] || "").trim()) trackerActive += 1; });
    } else if (sheet.schema === "incoming") {
      sheet.rows.forEach((r) => { if ((r[1] || "").trim()) incoming += 1; });
    }
  });
  dash.rows = [
    ["Total Requested (all years)", formatMoney(requested)],
    ["Total Awarded (all years)", formatMoney(awarded)],
    ["Grants Awarded", String(counts.Awarded)],
    ["Not Awarded", String(counts["Not Awarded"])],
    ["Did Not Apply", String(counts["Did Not Apply"])],
    ["Active in FY26-27 Tracker", String(trackerActive)],
    ["Incoming Opportunities", String(incoming)],
  ];
}

/* ---------- Automation: pipeline moves (mirrors the Apps Script) ---------- */
function findSheet(wb, predicate) {
  return wb.sheets.find(predicate);
}

// Incoming Grants -> FY26-27 Grants Tracker (status "Moved to Tracker")
function promoteIncomingToTracker(wb) {
  const inc = findSheet(wb, (s) => s.schema === "incoming");
  const trk = findSheet(wb, (s) => s.schema === "tracker");
  if (!inc || !trk) return;
  const keep = [];
  inc.rows.forEach((r) => {
    if ((r[9] || "") === "Moved to Tracker" && (r[1] || "").trim()) {
      trk.rows.push([r[1], r[2] || "", "Not Started", "", r[4] || "", "", r[3] || "", r[7] || ""]);
    } else {
      keep.push(r);
    }
  });
  inc.rows = keep;
}

// FY26-27 Grants Tracker -> FY26-27 Results (status "Submitted")
function moveSubmittedToResults(wb) {
  const trk = findSheet(wb, (s) => s.schema === "tracker");
  const res = findSheet(wb, (s) => s.name === "FY26-27 Results");
  if (!trk || !res) return;
  const month = new Date().toLocaleString("en-US", { month: "long" });
  const keep = [];
  trk.rows.forEach((r) => {
    if ((r[2] || "") === "Submitted" && (r[0] || "").trim()) {
      res.rows.push([r[0], r[1] || "", "Pending", "", r[4] || "", month, r[7] || ""]);
    } else {
      keep.push(r);
    }
  });
  trk.rows = keep;
}

// Grant Tracker "FY26-27 Grants Tracker" -> Strategy "Grants" tab (syncGrantsTab).
// Copies grant/funder/deadline/notes; preserves manually set Priority by grant name.
function syncGrantsToStrategy() {
  const g = state.grants;
  const s = state.strategy;
  if (!g || !s) return;
  const src = findSheet(g, (sh) => sh.name === "FY26-27 Grants Tracker");
  const dest = findSheet(s, (sh) => sh.name === "Grants" && sh.schema === "grant");
  if (!src || !dest) return;
  const priorByGrant = {};
  dest.rows.forEach((r) => {
    if ((r[0] || "").trim()) priorByGrant[r[0]] = r[2] || "";
  });
  dest.rows = src.rows
    .filter((r) => (r[0] || "").trim())
    .map((r) => [r[0], r[1] || "", priorByGrant[r[0]] || "", r[6] || "", r[7] || ""]);
}

// Runs the whole connected pipeline, like the Apps Script's syncAll() on every edit.
function runAutomations() {
  const g = state.grants;
  const s = state.strategy;
  if (g) {
    promoteIncomingToTracker(g);
    moveSubmittedToResults(g);
    recomputeGrantsDashboard(g);
  }
  if (s) {
    syncGrantsToStrategy();
    recomputeTopPriorities(s);
  }
}

/* ---------- Edit handler ---------- */
function onEdit(_wb, _sheet, fromSelect) {
  runAutomations();
  saveState();
  const active = getSheet(activeWb, activeSheet[activeWb]);
  if (fromSelect || active.readOnly || active.derived || active.computed) {
    renderGrid();
  }
}

/* ---------- Meta fields (per-client info) ---------- */
function buildMeta(sheet) {
  const wrap = document.getElementById("meta");
  wrap.innerHTML = "";
  if (!sheet.meta) return;
  sheet.meta.forEach((pair, i) => {
    const field = el("div", "meta-field");
    const label = el("label");
    const id = "meta-" + i;
    label.setAttribute("for", id);
    label.textContent = pair[0];
    const input = el("input");
    input.id = id;
    input.value = pair[1];
    input.addEventListener("input", () => {
      pair[1] = input.value;
      scheduleSave();
    });
    field.appendChild(label);
    field.appendChild(input);
    wrap.appendChild(field);
  });
}

/* ---------- Renderers ---------- */
function renderToolSwitch() {
  const nav = document.getElementById("toolswitch");
  nav.innerHTML = "";
  TOOL_ORDER.forEach((tool) => {
    const btn = el("button");
    btn.type = "button";
    btn.textContent = tool.label;
    btn.setAttribute("aria-pressed", String(tool.key === activeWb));
    btn.addEventListener("click", () => {
      activeWb = tool.key;
      renderAll();
    });
    nav.appendChild(btn);
  });
}

function renderTabs() {
  const wb = state[activeWb];
  const bar = document.getElementById("tabbar");
  bar.innerHTML = "";
  wb.sheets.forEach((sheet) => {
    const btn = el("button");
    btn.type = "button";
    btn.setAttribute("role", "tab");
    btn.setAttribute("aria-selected", String(sheet.name === activeSheet[activeWb]));
    btn.textContent = sheet.name;
    if (sheet.computed) {
      const badge = el("span", "tab-badge");
      badge.textContent = "auto";
      btn.appendChild(badge);
    }
    btn.addEventListener("click", () => {
      activeSheet[activeWb] = sheet.name;
      renderAll();
    });
    bar.appendChild(btn);
  });
}

function renderGrid() {
  const wb = state[activeWb];
  const sheet = getSheet(activeWb, activeSheet[activeWb]);
  const wrap = document.getElementById("gridWrap");
  wrap.innerHTML = "";
  wrap.appendChild(buildGrid(wb, sheet));
}

function renderChrome() {
  const wb = state[activeWb];
  const sheet = getSheet(activeWb, activeSheet[activeWb]);

  document.getElementById("wbTitle").textContent = wb.title;
  document.getElementById("subtitle").textContent = sheet.subtitle || "";

  const banner = document.getElementById("banner");
  if (wb.key === "strategy") {
    banner.hidden = false;
    banner.textContent =
      "Connected: the Grants tab is synced from the Grant Tracker, and any row marked P1 (here or on a strategy tab) rolls up into Top Priorities automatically.";
  } else if (wb.key === "grants") {
    banner.hidden = false;
    banner.textContent =
      "Connected pipeline: set an Incoming grant to \u201CMoved to Tracker\u201D \u2192 it appears in the Grants Tracker. Set a tracked grant to \u201CSubmitted\u201D \u2192 it moves to FY26-27 Results and the Dashboard totals update.";
  } else {
    banner.hidden = true;
  }

  const addBtn = document.getElementById("addRow");
  const hint = document.getElementById("hint");
  if (sheet.readOnly || sheet.derived) {
    addBtn.disabled = true;
    addBtn.style.opacity = "0.5";
    addBtn.style.cursor = "not-allowed";
    hint.textContent = sheet.derived
      ? "This tab is synced automatically — only highlighted columns are editable."
      : "This tab is generated automatically — edit the source tabs instead.";
  } else {
    addBtn.disabled = false;
    addBtn.style.opacity = "";
    addBtn.style.cursor = "";
    hint.textContent = "Tip: click a cell to edit. Use the dropdowns for Status and Priority.";
  }

  buildMeta(sheet);
}

/* ---------- Embedded (live Google Sheet) view ---------- */
function setEmbedLayout(isEmbed) {
  document.getElementById("toolbar").hidden = isEmbed;
  document.getElementById("gridWrap").hidden = isEmbed;
  document.getElementById("tabbar").hidden = isEmbed;
  document.getElementById("embedWrap").hidden = !isEmbed;
}

function renderEmbed(wb) {
  setEmbedLayout(true);
  document.getElementById("wbTitle").textContent = wb.title;
  document.getElementById("banner").hidden = true;
  document.getElementById("meta").innerHTML = "";
  document.getElementById("subtitle").textContent =
    "Live, read-only view of the actual Google Sheet — use the tabs inside the sheet to explore.";
  document.getElementById("disclaimer").innerHTML =
    "This is the <strong>live, published Google Sheet</strong> embedded directly. All data is fictional; the view is read-only.";
  const embedWrap = document.getElementById("embedWrap");
  if (embedWrap.dataset.src === wb.embed) return;
  embedWrap.innerHTML = "";
  const frame = el("iframe", "embed-frame");
  frame.src = wb.embed;
  frame.title = wb.title;
  frame.loading = "lazy";
  frame.setAttribute("allowfullscreen", "");
  embedWrap.appendChild(frame);
  embedWrap.dataset.src = wb.embed;
}

function restoreDisclaimer() {
  document.getElementById("disclaimer").innerHTML =
    'This is a working demo — <strong>click any cell to edit it</strong>. All data is fictional; ' +
    "your edits are saved only in this browser. Layout references the real Google Sheets tools.";
}

function renderAll() {
  renderToolSwitch();
  const wb = state[activeWb];
  if (wb.embed) {
    renderEmbed(wb);
    return;
  }
  setEmbedLayout(false);
  restoreDisclaimer();
  renderChrome();
  renderTabs();
  renderGrid();
}

/* ---------- Toolbar actions ---------- */
function addRow() {
  const sheet = getSheet(activeWb, activeSheet[activeWb]);
  if (sheet.readOnly || sheet.derived) return;
  const cols = SCHEMAS[sheet.schema];
  sheet.rows.push(new Array(cols.length).fill(""));
  saveState();
  renderGrid();
}

function resetDemo() {
  if (!window.confirm("Reset the demo to its original sample data? Your edits will be cleared.")) return;
  state = clone(buildDefaults());
  runAutomations();
  saveState();
  renderAll();
}

/* ---------- Init ---------- */
function init() {
  runAutomations();
  document.getElementById("addRow").addEventListener("click", addRow);
  document.getElementById("resetDemo").addEventListener("click", resetDemo);
  renderAll();
}

document.addEventListener("DOMContentLoaded", init);
