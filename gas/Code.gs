/**
 * On Track — Derek's Self-Sustaining Timeblock, Tasks_Board & Fitness Cloud Engine (Google Apps Script)
 *
 * Bound to: Habit & Metric Progression Tracker (15dIn64ky-LmlAoKlrnYZJEGB4q1WWz2AsmLpKM8d7og)
 *
 * What this engine does automatically (daily self-sustaining schedule + Tasks_Board automation):
 * 1. Tasks_Board Auto-Cleanup: Checking any checkbox on 'Tasks_Board' (or completing a task in On Track)
 *    immediately removes that task and shifts the remaining items in that column cleanly upward.
 * 2. Tasks_Board Monthly Rollover: At the start of each new month (e.g. Nov -> Dec -> Jan), automatically
 *    combines any incomplete tasks from the ended month into the upcoming month, clears the next-month
 *    column, and updates the Row 1 month headers ('This month - Dec', 'Next month - Jan', etc.).
 * 3. Daily Auto-Planner: Reads all 9 side-by-side columns from 'Tasks_Board', fetches live daily weather
 *    for South Patrick Shores, FL (Open-Meteo API), and builds today's schedule using your exact rules.
 * 4. Two-way sync: Checking off a task in On Track removes it from 'Tasks_Board', and checking off a task
 *    in 'Tasks_Board' marks it Completed in On Track!
 */

const SHEET_ID = "15dIn64ky-LmlAoKlrnYZJEGB4q1WWz2AsmLpKM8d7og";
const SPS_LAT = 28.2036;
const SPS_LON = -80.5945;
const MONTH_ABBRS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];

const OUTDOOR_REGEX = /(sprinkler|trailer|walkway|wash|paint|lean-to|leanto|yard|palm|weed|grass|shed|outdoor|window|garage floor|roof|solar|edger|trunk|driveway|plumb|dirt|rock wall)/i;

function getSpreadsheet(ssOverride) {
  if (ssOverride) return ssOverride;
  try {
    const active = SpreadsheetApp.getActiveSpreadsheet();
    if (active) return active;
  } catch (e) {}
  return SpreadsheetApp.openById(SHEET_ID);
}

function fmtSec(totalSec) {
  const s = Math.max(0, Math.round(Number(totalSec || 0)));
  const m = Math.floor(s / 60);
  const rem = s % 60;
  return m + ":" + (rem < 10 ? "0" + rem : rem);
}

function getLocalDateKey(dateObj) {
  return Utilities.formatDate(dateObj, "America/New_York", "yyyy-MM-dd");
}

function getDayShortLabel(dateObj) {
  return Utilities.formatDate(dateObj, "America/New_York", "EEE M/d");
}

function getDayFullLabel(dateObj) {
  return Utilities.formatDate(dateObj, "America/New_York", "EEEE M/d");
}

function normalizeTaskTitle_(raw) {
  return String(raw || "")
    .replace(/★/g, "")
    .replace(/\[\*\]/g, "")
    .replace(/^\s*-\s*/, "")
    .trim()
    .toLowerCase();
}

function normalizeTierName_(headerText) {
  const h = String(headerText || "").trim();
  if (/^this\s+week\b/i.test(h)) return "This week";
  if (/^this\s+month\b/i.test(h)) return "This month";
  if (/^next\s+month\b/i.test(h)) return "Next month";
  if (/^youtube\b/i.test(h)) return "YouTube";
  if (/^bigger\b/i.test(h)) return "Bigger projects";
  if (/^computer\b/i.test(h)) return "Computer Tasks";
  if (/^general\b/i.test(h)) return "General To Do";
  return h;
}

function isCheckedValue_(val) {
  return val === true || String(val).trim().toUpperCase() === "TRUE";
}

function readLiveState(ssOverride) {
  const ss = getSpreadsheet(ssOverride);
  let sheet = ss.getSheetByName("App_State");
  if (!sheet) {
    sheet = ss.insertSheet("App_State");
    sheet.getRange("A1:C1").setValues([["Key", "JSON_State", "Updated_At"]]);
  }
  const raw = sheet.getRange("B2").getValue();
  if (!raw) return {};
  try {
    return JSON.parse(raw);
  } catch (e) {
    return {};
  }
}

function writeLiveState(stateObj, ssOverride) {
  const ss = getSpreadsheet(ssOverride);
  let sheet = ss.getSheetByName("App_State");
  if (!sheet) {
    sheet = ss.insertSheet("App_State");
    sheet.getRange("A1:C1").setValues([["Key", "JSON_State", "Updated_At"]]);
  }
  const nowIso = new Date().toISOString();
  sheet.getRange("A2:C2").setValues([["LIVE_STATE", JSON.stringify(stateObj), nowIso]]);
  return { ok: true, updatedAt: nowIso };
}

function markRemovedInLiveState_(removedTitles, ssOverride) {
  if (!removedTitles || removedTitles.length === 0) return;
  try {
    const state = readLiveState(ssOverride);
    if (state && Array.isArray(state.backlog)) {
      const removedSet = {};
      removedTitles.forEach(function(t) { removedSet[normalizeTaskTitle_(t)] = true; });
      const todayKey = getLocalDateKey(new Date());
      let changed = false;
      state.backlog.forEach(function(item) {
        if (item && item.status !== "Completed" && removedSet[normalizeTaskTitle_(item.title)]) {
          item.status = "Completed";
          item.completedDate = todayKey;
          changed = true;
        }
      });
      if (changed) writeLiveState(state, ssOverride);
    }
  } catch (err) {}
}

/**
 * Writes a compact list of task titles into a single 2-column category block on 'Tasks_Board'
 * ([checkCol, checkCol + 1]) starting at Row 2, keeping checkboxes on occupied rows and
 * clearing any trailing vacated rows without disturbing other columns.
 */
function writeBoardColumnItems_(sheet, checkCol, rawTitles) {
  const lastRow = Math.max(sheet.getLastRow(), rawTitles.length + 1, 2);
  const titleCol = checkCol + 1;

  if (rawTitles.length > 0) {
    const outRows = rawTitles.map(function(t) { return [false, t]; });
    const targetRange = sheet.getRange(2, checkCol, rawTitles.length, 2);
    targetRange.setValues(outRows);
    sheet.getRange(2, checkCol, rawTitles.length, 1).insertCheckboxes();
  }

  const clearStartRow = rawTitles.length + 2;
  if (clearStartRow <= lastRow) {
    const clearCount = lastRow - clearStartRow + 1;
    sheet.getRange(clearStartRow, checkCol, clearCount, 2).clearContent();
  }
}

/**
 * Removes checked (TRUE) items and any items matching extraRemoveSet from one 2-column category
 * on 'Tasks_Board', compacting remaining items upward cleanly.
 */
function compactTasksBoardColumn_(sheet, checkCol, extraRemoveSet) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const numRows = lastRow - 1;
  const colValues = sheet.getRange(2, checkCol, numRows, 2).getValues();
  const kept = [];
  const removed = [];
  let sawBlankBeforeItem = false;
  let sawBlank = false;

  for (let i = 0; i < colValues.length; i++) {
    const checked = isCheckedValue_(colValues[i][0]);
    const rawTitle = String(colValues[i][1] || "");
    const trimmed = rawTitle.trim();

    if (!trimmed) {
      sawBlank = true;
      continue;
    }

    // Never auto-delete section headers like "Shorts:" or "Longs:"
    const isSectionHeader = trimmed.endsWith(":");
    const norm = normalizeTaskTitle_(rawTitle);
    const shouldRemove = !isSectionHeader && (checked || (extraRemoveSet && extraRemoveSet[norm]));

    if (shouldRemove) {
      removed.push(trimmed);
      continue;
    }

    if (sawBlank) sawBlankBeforeItem = true;
    kept.push(rawTitle);
  }

  if (removed.length > 0 || sawBlankBeforeItem) {
    writeBoardColumnItems_(sheet, checkCol, kept);
  }
  return removed;
}

/**
 * Scans all category columns on 'Tasks_Board', removes any checked (TRUE) tasks,
 * and compacts each column upward cleanly.
 */
function cleanupCompletedOnTasksBoard(ssOverride) {
  const ss = getSpreadsheet(ssOverride);
  const sheet = ss.getSheetByName("Tasks_Board");
  if (!sheet) return { removedCount: 0, removedTitles: [] };

  const lastCol = sheet.getLastColumn();
  if (lastCol < 2) return { removedCount: 0, removedTitles: [] };

  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  const allRemoved = [];

  for (let c = 0; c < headers.length; c += 2) {
    const headerTitle = String(headers[c + 1] || "").trim();
    if (!headerTitle) continue;
    const removed = compactTasksBoardColumn_(sheet, c + 1, null);
    for (let i = 0; i < removed.length; i++) {
      allRemoved.push(removed[i]);
    }
  }

  if (allRemoved.length > 0) {
    markRemovedInLiveState_(allRemoved, ss);
  }

  return { removedCount: allRemoved.length, removedTitles: allRemoved };
}

/**
 * Automatically updates 'This month - <Mon>' and 'Next month - <Mon>' headers when the calendar
 * month rolls over, combining all incomplete tasks from the ended month with the upcoming month's
 * tasks and clearing the 'Next month' column for the following month.
 * Idempotent: safe to call repeatedly on the same month.
 */
function rolloverTasksBoardMonthIfNeeded(nowDate, ssOverride) {
  const ss = getSpreadsheet(ssOverride);
  const sheet = ss.getSheetByName("Tasks_Board");
  if (!sheet) return { rolledOver: false, reason: "Tasks_Board not found" };

  const lastCol = sheet.getLastColumn();
  if (lastCol < 2) return { rolledOver: false, reason: "Empty header row" };

  const now = nowDate || new Date();
  const monthNum = Number(Utilities.formatDate(now, "America/New_York", "M")); // 1..12
  const thisMonthAbbr = MONTH_ABBRS[monthNum - 1];
  const nextMonthAbbr = MONTH_ABBRS[monthNum % 12];
  const expectedThisHeader = "This month - " + thisMonthAbbr;
  const expectedNextHeader = "Next month - " + nextMonthAbbr;

  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  let thisMonthCheckCol = -1;
  let nextMonthCheckCol = -1;
  let thisHeaderRaw = "";
  let nextHeaderRaw = "";

  for (let c = 0; c < headers.length; c += 2) {
    const h = String(headers[c + 1] || "").trim();
    if (/^this\s+month\b/i.test(h)) {
      thisMonthCheckCol = c + 1;
      thisHeaderRaw = h;
    } else if (/^next\s+month\b/i.test(h)) {
      nextMonthCheckCol = c + 1;
      nextHeaderRaw = h;
    }
  }

  if (thisMonthCheckCol === -1) {
    return { rolledOver: false, reason: "No 'This month' column found" };
  }

  const monthMatch = thisHeaderRaw.match(/\b(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\b/i);
  const existingMonthAbbr = monthMatch ? monthMatch[1].slice(0, 3) : "";

  // Month has changed (e.g. header says "Nov" and today is "Dec") -> merge incomplete + upcoming month!
  if (existingMonthAbbr && existingMonthAbbr.toLowerCase() !== thisMonthAbbr.toLowerCase()) {
    const lastRow = sheet.getLastRow();
    const combined = [];
    const droppedChecked = [];
    const seen = {};

    function collectUnchecked(checkCol) {
      if (checkCol === -1 || lastRow < 2) return;
      const vals = sheet.getRange(2, checkCol, lastRow - 1, 2).getValues();
      for (let i = 0; i < vals.length; i++) {
        const checked = isCheckedValue_(vals[i][0]);
        const rawTitle = String(vals[i][1] || "");
        const trimmed = rawTitle.trim();
        if (!trimmed) continue;
        if (checked) {
          droppedChecked.push(trimmed);
          continue;
        }
        const key = normalizeTaskTitle_(rawTitle);
        if (!seen[key]) {
          seen[key] = true;
          combined.push(rawTitle);
        }
      }
    }

    // Incomplete tasks from the ended month first, followed by the upcoming month's tasks
    collectUnchecked(thisMonthCheckCol);
    collectUnchecked(nextMonthCheckCol);

    writeBoardColumnItems_(sheet, thisMonthCheckCol, combined);
    if (nextMonthCheckCol !== -1) {
      writeBoardColumnItems_(sheet, nextMonthCheckCol, []);
      sheet.getRange(1, nextMonthCheckCol + 1).setValue(expectedNextHeader);
    }
    sheet.getRange(1, thisMonthCheckCol + 1).setValue(expectedThisHeader);

    if (droppedChecked.length > 0) {
      markRemovedInLiveState_(droppedChecked, ss);
    }

    return {
      rolledOver: true,
      fromMonth: existingMonthAbbr,
      toMonth: thisMonthAbbr,
      nextMonth: nextMonthAbbr,
      combinedCount: combined.length
    };
  }

  // Same month (or first time adding month labels): ensure headers display the current & next month names
  let headerUpdated = false;
  if (thisHeaderRaw !== expectedThisHeader) {
    sheet.getRange(1, thisMonthCheckCol + 1).setValue(expectedThisHeader);
    headerUpdated = true;
  }
  if (nextMonthCheckCol !== -1 && nextHeaderRaw !== expectedNextHeader) {
    sheet.getRange(1, nextMonthCheckCol + 1).setValue(expectedNextHeader);
    headerUpdated = true;
  }

  return { rolledOver: false, headerUpdated: headerUpdated };
}

/**
 * Scans all category columns on 'Tasks_Board' in one batch read and compacts any column
 * that has a blank gap above an item, a checked item, or a stray checkbox on an empty row.
 * Keeps native Google Sheets drag-and-drop and cell deletes tidy automatically.
 */
function compactAllTasksBoardGaps_(sheet) {
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow < 2 || lastCol < 2) return [];

  const data = sheet.getRange(1, 1, lastRow, lastCol).getValues();
  const headers = data[0];
  const allRemoved = [];

  for (let c = 0; c < headers.length; c += 2) {
    const headerTitle = String(headers[c + 1] || "").trim();
    if (!headerTitle) continue;

    const kept = [];
    const removed = [];
    let needsWrite = false;
    let sawBlank = false;

    for (let r = 1; r < data.length; r++) {
      const rawCheck = data[r][c];
      const checked = isCheckedValue_(rawCheck);
      const rawTitle = String(data[r][c + 1] || "");
      const trimmed = rawTitle.trim();

      if (!trimmed) {
        sawBlank = true;
        if (rawCheck !== "" && rawCheck !== null && rawCheck !== undefined) {
          needsWrite = true;
        }
        continue;
      }

      const isSectionHeader = trimmed.endsWith(":");
      if (!isSectionHeader && checked) {
        removed.push(trimmed);
        allRemoved.push(trimmed);
        needsWrite = true;
        continue;
      }

      if (sawBlank || rawCheck !== false) {
        needsWrite = true;
      }
      kept.push(rawTitle);
    }

    if (needsWrite) {
      writeBoardColumnItems_(sheet, c + 1, kept);
    }
  }

  return allRemoved;
}

/**
 * Reads all category columns from 'Tasks_Board' in structured column order for the
 * Drag & Drop Kanban Board (both the Sheets popup and the On Track web app).
 */
function getTasksBoardColumns(ssOverride) {
  const ss = getSpreadsheet(ssOverride);
  rolloverTasksBoardMonthIfNeeded(null, ss);

  const sheet = ss.getSheetByName("Tasks_Board");
  if (!sheet) return { ok: false, error: "Tasks_Board not found", columns: [] };

  const lastCol = sheet.getLastColumn();
  if (lastCol < 2) return { ok: true, columns: [] };

  const lastRow = Math.max(sheet.getLastRow(), 1);
  const data = sheet.getRange(1, 1, lastRow, lastCol).getValues();
  const headers = data[0];
  const columns = [];

  for (let c = 0; c < headers.length; c += 2) {
    const rawHeader = String(headers[c + 1] || "").trim();
    if (!rawHeader) continue;

    const items = [];
    for (let r = 1; r < data.length; r++) {
      const checked = isCheckedValue_(data[r][c]);
      const rawTitle = String(data[r][c + 1] || "");
      const trimmed = rawTitle.trim();
      if (!trimmed) continue;
      if (!trimmed.endsWith(":") && checked) continue;
      items.push(rawTitle);
    }

    columns.push({
      checkCol: c + 1,
      header: rawHeader,
      tier: normalizeTierName_(rawHeader),
      items: items
    });
  }

  return { ok: true, columns: columns };
}

/**
 * Writes updated Kanban board columns back to 'Tasks_Board' and refreshes App_State.backlog
 * (preserving pushCount and deferredFromDate metadata on existing tasks).
 */
function saveTasksBoardColumns(columnsPayload, ssOverride) {
  const ss = getSpreadsheet(ssOverride);
  const sheet = ss.getSheetByName("Tasks_Board");
  if (!sheet) return { ok: false, error: "Tasks_Board not found" };

  const cols = Array.isArray(columnsPayload) ? columnsPayload : [];
  if (cols.length === 0) return { ok: false, error: "No columns provided" };

  const lastCol = sheet.getLastColumn();
  const headers = lastCol >= 2 ? sheet.getRange(1, 1, 1, lastCol).getValues()[0] : [];
  const headerToCheckCol = {};
  for (let c = 0; c < headers.length; c += 2) {
    const h = String(headers[c + 1] || "").trim();
    if (h) headerToCheckCol[h.toLowerCase()] = c + 1;
  }

  for (let i = 0; i < cols.length; i++) {
    const colObj = cols[i];
    if (!colObj) continue;
    const hKey = String(colObj.header || "").trim().toLowerCase();
    const checkCol = headerToCheckCol[hKey] || Number(colObj.checkCol || 0);
    if (!checkCol || checkCol < 1 || checkCol % 2 !== 1) continue;

    const cleanItems = (Array.isArray(colObj.items) ? colObj.items : [])
      .map(function(t) { return String(t || ""); })
      .filter(function(t) { return t.trim().length > 0; });

    writeBoardColumnItems_(sheet, checkCol, cleanItems);
  }

  // Sync updated active backlog into App_State so On Track reflects moves immediately
  let updatedState = null;
  try {
    const state = readLiveState(ss);
    const boardTasks = readTasksBoard();
    const prevMetaMap = {};
    (state.backlog || []).forEach(function(old) {
      if (old && old.title) {
        prevMetaMap[normalizeTaskTitle_(old.title)] = {
          pushCount: Number(old.pushCount || 0),
          deferredFromDate: old.deferredFromDate || ""
        };
      }
    });
    boardTasks.forEach(function(t) {
      const prev = prevMetaMap[normalizeTaskTitle_(t.title)];
      if (prev) {
        if (prev.pushCount) t.pushCount = prev.pushCount;
        if (prev.deferredFromDate) t.deferredFromDate = prev.deferredFromDate;
      }
    });
    state.backlog = boardTasks;
    writeLiveState(state, ss);
    updatedState = state;
  } catch (err) {
    Logger.log("saveTasksBoardColumns state sync error: " + err);
  }

  const fresh = getTasksBoardColumns(ss);
  return { ok: true, columns: fresh.columns, state: updatedState };
}

/**
 * Opens an interactive Trello-style Drag & Drop Kanban Board modal right inside Google Sheets.
 */
function openKanbanBoardDialog() {
  const html = HtmlService.createHtmlOutput(buildKanbanBoardHtml_())
    .setWidth(1180)
    .setHeight(720);
  SpreadsheetApp.getUi().showModalDialog(html, "On Track — Drag & Drop Tasks Board");
}

function buildKanbanBoardHtml_() {
  return [
    "<!DOCTYPE html><html><head><meta charset='UTF-8' />",
    "<style>",
    ":root{--bg:#0b0f17;--col:#121824;--card:#1a2233;--card-hover:#222c42;--border:#253047;--text:#f1f5f9;--muted:#94a3b8;--accent:#3b82f6;--green:#10b981;--amber:#f59e0b;}",
    "*{box-sizing:border-box;margin:0;padding:0;font-family:-apple-system,BlinkMacSystemFont,'Segoe UI',Roboto,sans-serif;}",
    "body{background:var(--bg);color:var(--text);height:100vh;display:flex;flex-direction:column;overflow:hidden;}",
    ".topbar{display:flex;align-items:center;justify-content:space-between;padding:10px 16px;border-bottom:1px solid var(--border);background:#0f1520;gap:12px;}",
    ".topbar-left{display:flex;align-items:center;gap:10px;}",
    ".topbar-title{font-size:15px;font-weight:800;letter-spacing:-0.01em;}",
    ".status-pill{font-size:12px;font-weight:600;padding:3px 10px;border-radius:999px;background:rgba(16,185,129,0.15);color:#34d399;border:1px solid rgba(16,185,129,0.3);}",
    ".status-pill.saving{background:rgba(59,130,246,0.16);color:#93c5fd;border-color:rgba(59,130,246,0.35);}",
    ".status-pill.err{background:rgba(239,68,68,0.16);color:#fca5a5;border-color:rgba(239,68,68,0.35);}",
    ".topbar-actions{display:flex;align-items:center;gap:8px;}",
    ".btn{background:var(--card);color:var(--text);border:1px solid var(--border);border-radius:8px;padding:6px 12px;font-size:12px;font-weight:600;cursor:pointer;}",
    ".btn:hover{background:var(--card-hover);}",
    ".btn-undo{background:rgba(245,158,11,0.18);border-color:rgba(245,158,11,0.45);color:#fcd34d;display:none;}",
    ".board{flex:1;display:flex;gap:12px;padding:14px 16px;overflow-x:auto;overflow-y:hidden;align-items:flex-start;}",
    ".col{width:255px;min-width:255px;max-height:100%;background:var(--col);border:1px solid var(--border);border-radius:12px;display:flex;flex-direction:column;overflow:hidden;}",
    ".col.drag-over{border-color:var(--accent);box-shadow:0 0 0 2px rgba(59,130,246,0.28);}",
    ".col-head{padding:10px 12px;font-size:13px;font-weight:800;display:flex;align-items:center;justify-content:space-between;color:#fff;}",
    ".col-count{font-size:11px;font-weight:700;background:rgba(0,0,0,0.28);padding:2px 7px;border-radius:999px;}",
    ".col-body{flex:1;overflow-y:auto;padding:8px;display:flex;flex-direction:column;gap:6px;min-height:80px;}",
    ".card{background:var(--card);border:1px solid var(--border);border-radius:8px;padding:8px 9px;display:flex;align-items:flex-start;gap:8px;cursor:grab;transition:background .12s,border-color .12s,opacity .12s;}",
    ".card:hover{background:var(--card-hover);border-color:#354666;}",
    ".card:active{cursor:grabbing;}",
    ".card.dragging{opacity:0.35;}",
    ".card.section-hdr{background:rgba(59,130,246,0.1);border-color:rgba(59,130,246,0.28);font-weight:700;color:#93c5fd;}",
    ".card.sub-item{margin-left:14px;border-left:2px solid #475569;padding-left:8px;font-size:12px;color:#cbd5e1;}",
    ".card.drop-above{box-shadow:0 -3px 0 0 var(--accent);}",
    ".card.drop-below{box-shadow:0 3px 0 0 var(--accent);}",
    ".chk{width:17px;height:17px;min-width:17px;margin-top:1px;border-radius:5px;border:1.5px solid #64748b;background:transparent;color:transparent;display:flex;align-items:center;justify-content:center;cursor:pointer;font-size:11px;font-weight:900;}",
    ".chk:hover{border-color:var(--green);color:var(--green);background:rgba(16,185,129,0.12);}",
    ".card-text{flex:1;font-size:12.5px;line-height:1.35;word-break:break-word;user-select:none;}",
    ".star-btn{background:none;border:none;color:#475569;cursor:pointer;font-size:13px;padding:0 2px;line-height:1;}",
    ".star-btn.on{color:var(--amber);}",
    ".star-btn:hover{color:#fbbf24;}",
    ".add-row{padding:8px;border-top:1px solid var(--border);display:flex;gap:6px;background:#0f1520;}",
    ".add-input{flex:1;background:var(--card);border:1px solid var(--border);border-radius:7px;color:var(--text);padding:6px 8px;font-size:12px;outline:none;}",
    ".add-input:focus{border-color:var(--accent);}",
    ".add-btn{background:var(--accent);color:#fff;border:none;border-radius:7px;padding:0 10px;font-size:14px;font-weight:800;cursor:pointer;}",
    ".empty-hint{font-size:11.5px;color:#64748b;text-align:center;padding:18px 8px;border:1px dashed #253047;border-radius:8px;}",
    "</style></head><body>",
    "<div class='topbar'>",
    "  <div class='topbar-left'>",
    "    <span class='topbar-title'>Drag any task to reorder or move between columns</span>",
    "    <span id='statusPill' class='status-pill'>Loading...</span>",
    "  </div>",
    "  <div class='topbar-actions'>",
    "    <button id='undoBtn' class='btn btn-undo' onclick='undoLastComplete()'>Undo Complete</button>",
    "    <button class='btn' onclick='loadBoard()'>Refresh</button>",
    "    <button class='btn' onclick='google.script.host.close()'>Done</button>",
    "  </div>",
    "</div>",
    "<div id='board' class='board'></div>",
    "<scr" + "ipt>",
    "let columns = [];",
    "let dragSrc = null;",
    "let lastCompleted = null;",
    "let undoTimer = null;",
    "function headerColor(h){",
    "  const s = (h||'').toLowerCase();",
    "  if(s.startsWith('this week')) return '#1d4ed8';",
    "  if(s.startsWith('this month')) return '#15803d';",
    "  if(s.startsWith('next month')) return '#6d28d9';",
    "  if(s.startsWith('general')) return '#475569';",
    "  if(s.startsWith('bigger')) return '#b45309';",
    "  if(s.startsWith('youtube')) return '#b91c1c';",
    "  if(s.startsWith('computer')) return '#0f766e';",
    "  return '#334155';",
    "}",
    "function setStatus(txt, cls){",
    "  const el = document.getElementById('statusPill');",
    "  el.textContent = txt;",
    "  el.className = 'status-pill' + (cls ? ' ' + cls : '');",
    "}",
    "function loadBoard(){",
    "  setStatus('Loading Tasks_Board...', 'saving');",
    "  google.script.run.withSuccessHandler(function(res){",
    "    columns = (res && res.columns) ? res.columns : [];",
    "    render();",
    "    setStatus('Synced with Tasks_Board', '');",
    "  }).withFailureHandler(function(err){",
    "    setStatus('Load failed: ' + err, 'err');",
    "  }).getTasksBoardColumns();",
    "}",
    "function persistBoard(){",
    "  setStatus('Saving to Tasks_Board...', 'saving');",
    "  const payload = columns.map(function(c){ return { checkCol: c.checkCol, header: c.header, items: c.items }; });",
    "  google.script.run.withSuccessHandler(function(){",
    "    setStatus('Saved to Tasks_Board', '');",
    "  }).withFailureHandler(function(err){",
    "    setStatus('Save error: ' + err, 'err');",
    "  }).saveTasksBoardColumns(payload);",
    "}",
    "function clearDropMarks(){",
    "  document.querySelectorAll('.drop-above,.drop-below,.drag-over').forEach(function(el){",
    "    el.classList.remove('drop-above','drop-below','drag-over');",
    "  });",
    "}",
    "function moveItem(fromCol, fromIdx, toCol, toIdx){",
    "  if(fromCol === toCol && (fromIdx === toIdx || fromIdx + 1 === toIdx)) return;",
    "  const moved = columns[fromCol].items.splice(fromIdx, 1)[0];",
    "  let insertAt = toIdx;",
    "  if(fromCol === toCol && fromIdx < toIdx) insertAt--;",
    "  columns[toCol].items.splice(insertAt, 0, moved);",
    "  render();",
    "  persistBoard();",
    "}",
    "function completeItem(ci, ii){",
    "  const text = columns[ci].items.splice(ii, 1)[0];",
    "  lastCompleted = { ci: ci, ii: ii, text: text };",
    "  const ub = document.getElementById('undoBtn');",
    "  ub.style.display = 'inline-block';",
    "  if(undoTimer) clearTimeout(undoTimer);",
    "  undoTimer = setTimeout(function(){ ub.style.display = 'none'; lastCompleted = null; }, 6000);",
    "  render();",
    "  persistBoard();",
    "}",
    "function undoLastComplete(){",
    "  if(!lastCompleted) return;",
    "  columns[lastCompleted.ci].items.splice(lastCompleted.ii, 0, lastCompleted.text);",
    "  lastCompleted = null;",
    "  document.getElementById('undoBtn').style.display = 'none';",
    "  render();",
    "  persistBoard();",
    "}",
    "function toggleStar(ci, ii){",
    "  const cur = columns[ci].items[ii];",
    "  if(cur.indexOf('★') !== -1){",
    "    columns[ci].items[ii] = cur.replace(/★\\s*/g, '').replace(/\\s{2,}/g, ' ');",
    "  } else {",
    "    const lead = cur.match(/^(\\s*-\\s*)/);",
    "    columns[ci].items[ii] = lead ? lead[1] + '★ ' + cur.slice(lead[1].length) : '★ ' + cur;",
    "  }",
    "  render();",
    "  persistBoard();",
    "}",
    "function addItem(ci){",
    "  const inp = document.getElementById('add-' + ci);",
    "  const val = (inp.value || '').trim();",
    "  if(!val) return;",
    "  columns[ci].items.push(val);",
    "  inp.value = '';",
    "  render();",
    "  persistBoard();",
    "}",
    "function render(){",
    "  const board = document.getElementById('board');",
    "  board.innerHTML = '';",
    "  columns.forEach(function(col, ci){",
    "    const colEl = document.createElement('div');",
    "    colEl.className = 'col';",
    "    const head = document.createElement('div');",
    "    head.className = 'col-head';",
    "    head.style.background = headerColor(col.header);",
    "    head.innerHTML = '<span>' + col.header + '</span><span class=\"col-count\">' + col.items.length + '</span>';",
    "    colEl.appendChild(head);",
    "    const body = document.createElement('div');",
    "    body.className = 'col-body';",
    "    body.addEventListener('dragover', function(e){ e.preventDefault(); colEl.classList.add('drag-over'); });",
    "    body.addEventListener('dragleave', function(e){ if(!colEl.contains(e.relatedTarget)) colEl.classList.remove('drag-over'); });",
    "    body.addEventListener('drop', function(e){",
    "      e.preventDefault(); clearDropMarks();",
    "      if(!dragSrc) return;",
    "      moveItem(dragSrc.ci, dragSrc.ii, ci, col.items.length);",
    "      dragSrc = null;",
    "    });",
    "    if(col.items.length === 0){",
    "      const empty = document.createElement('div');",
    "      empty.className = 'empty-hint';",
    "      empty.textContent = 'Drop tasks here';",
    "      body.appendChild(empty);",
    "    }",
    "    col.items.forEach(function(rawText, ii){",
    "      const trimmed = rawText.trim();",
    "      const isSec = trimmed.endsWith(':');",
    "      const isSub = /^\\s*-\\s+/.test(rawText);",
    "      const isStar = rawText.indexOf('★') !== -1;",
    "      const card = document.createElement('div');",
    "      card.className = 'card' + (isSec ? ' section-hdr' : '') + (isSub ? ' sub-item' : '');",
    "      card.draggable = true;",
    "      card.addEventListener('dragstart', function(e){",
    "        dragSrc = { ci: ci, ii: ii };",
    "        card.classList.add('dragging');",
    "        e.dataTransfer.effectAllowed = 'move';",
    "      });",
    "      card.addEventListener('dragend', function(){ card.classList.remove('dragging'); clearDropMarks(); dragSrc = null; });",
    "      card.addEventListener('dragover', function(e){",
    "        e.preventDefault(); e.stopPropagation();",
    "        clearDropMarks();",
    "        colEl.classList.add('drag-over');",
    "        const rect = card.getBoundingClientRect();",
    "        const after = (e.clientY - rect.top) > rect.height / 2;",
    "        card.classList.add(after ? 'drop-below' : 'drop-above');",
    "      });",
    "      card.addEventListener('drop', function(e){",
    "        e.preventDefault(); e.stopPropagation();",
    "        const rect = card.getBoundingClientRect();",
    "        const after = (e.clientY - rect.top) > rect.height / 2;",
    "        clearDropMarks();",
    "        if(!dragSrc) return;",
    "        moveItem(dragSrc.ci, dragSrc.ii, ci, after ? ii + 1 : ii);",
    "        dragSrc = null;",
    "      });",
    "      if(!isSec){",
    "        const chk = document.createElement('button');",
    "        chk.className = 'chk'; chk.title = 'Complete & remove'; chk.textContent = '✓';",
    "        chk.onclick = function(e){ e.stopPropagation(); completeItem(ci, ii); };",
    "        card.appendChild(chk);",
    "      }",
    "      const txt = document.createElement('div');",
    "      txt.className = 'card-text';",
    "      txt.textContent = trimmed.replace(/^★\\s*/, '');",
    "      card.appendChild(txt);",
    "      if(!isSec){",
    "        const st = document.createElement('button');",
    "        st.className = 'star-btn' + (isStar ? ' on' : ''); st.title = 'Toggle priority star'; st.textContent = '★';",
    "        st.onclick = function(e){ e.stopPropagation(); toggleStar(ci, ii); };",
    "        card.appendChild(st);",
    "      }",
    "      body.appendChild(card);",
    "    });",
    "    colEl.appendChild(body);",
    "    const addRow = document.createElement('div');",
    "    addRow.className = 'add-row';",
    "    addRow.innerHTML = '<input id=\"add-' + ci + '\" class=\"add-input\" placeholder=\"Add task...\" /><button class=\"add-btn\" onclick=\"addItem(' + ci + ')\">+</button>';",
    "    addRow.querySelector('input').addEventListener('keydown', function(e){ if(e.key === 'Enter') addItem(ci); });",
    "    colEl.appendChild(addRow);",
    "    board.appendChild(colEl);",
    "  });",
    "}",
    "loadBoard();",
    "</scr" + "ipt></body></html>"
  ].join("\n");
}

/**
 * Simple trigger: runs whenever the spreadsheet is opened.
 * Automatically checks month rollover, cleans up any checked tasks, and adds the 'On Track' menu.
 */
function onOpen(e) {
  const ss = getSpreadsheet(e && e.source);
  try {
    rolloverTasksBoardMonthIfNeeded(null, ss);
    cleanupCompletedOnTasksBoard(ss);
  } catch (err) {
    Logger.log("onOpen maintenance error: " + err);
  }

  try {
    SpreadsheetApp.getUi()
      .createMenu("On Track")
      .addItem("Open Drag & Drop Board", "openKanbanBoardDialog")
      .addSeparator()
      .addItem("Plan Today Now", "runDailyMaintenanceMenu")
      .addItem("Remove Checked Tasks", "runCleanupMenu")
      .addItem("Check / Run Month Rollover", "runMonthRolloverMenu")
      .addSeparator()
      .addItem("Install Auto Daily Trigger (4 AM)", "setupOnTrackAutomation")
      .addToUi();
  } catch (err) {
    // Ignore when called outside UI context
  }
}

/**
 * Simple trigger: runs immediately when any cell is edited in Google Sheets.
 * - Checking any task checkbox on 'Tasks_Board' removes the task and shifts that column up cleanly.
 * - Typing, clearing, or natively dragging tasks automatically adds checkboxes and closes any blank gaps.
 */
function onEdit(e) {
  if (!e || !e.range) return;
  const sheet = e.range.getSheet();
  if (!sheet || sheet.getName() !== "Tasks_Board") return;

  const row = e.range.getRow();
  const col = e.range.getColumn();
  if (row < 2) return;

  const ss = getSpreadsheet(e.source);

  // Case 1: Single checkbox clicked (odd columns: A, C, E, G, I, K, M, O, Q)
  if (col % 2 === 1 && e.range.getNumRows() === 1 && e.range.getNumColumns() === 1) {
    const val = e.range.getValue();
    if (!isCheckedValue_(val)) return;

    const titleCell = sheet.getRange(row, col + 1);
    const titleText = String(titleCell.getValue() || "").trim();

    // Ignore accidental clicks on empty rows or section headers ("Shorts:", "Longs:")
    if (!titleText) {
      e.range.clearContent();
      return;
    }
    if (titleText.endsWith(":")) {
      e.range.setValue(false);
      return;
    }

    const removed = compactTasksBoardColumn_(sheet, col, null);

    // Mirror completion into App_State backlog so On Track reflects it right away
    if (removed.length > 0) {
      markRemovedInLiveState_(removed, ss);
    }
    return;
  }

  // Case 2: Task title edit, delete, paste, or native cell drag-and-drop -> auto-close gaps & ensure checkboxes
  const removed = compactAllTasksBoardGaps_(sheet);
  if (removed.length > 0) {
    markRemovedInLiveState_(removed, ss);
  }
}

/**
 * Daily automated maintenance entry point (runs at ~4:00 AM ET via time-driven trigger)
 */
function dailyOnTrackTrigger() {
  rolloverTasksBoardMonthIfNeeded();
  cleanupCompletedOnTasksBoard();
  replanToday();
}

/**
 * Installs a daily 4:00 AM ET time-driven trigger so month rollovers & daily schedules run automatically.
 */
function setupOnTrackAutomation() {
  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(function(t) {
    const fn = t.getHandlerFunction();
    if (fn === "dailyOnTrackTrigger" || fn === "replanRollingWeek" || fn === "replanToday") {
      ScriptApp.deleteTrigger(t);
    }
  });

  ScriptApp.newTrigger("dailyOnTrackTrigger")
    .timeBased()
    .everyDays(1)
    .atHour(4)
    .inTimezone("America/New_York")
    .create();

  // Also run once right away so today's rollover & schedule are immediately up to date
  dailyOnTrackTrigger();

  try {
    SpreadsheetApp.getUi().alert("On Track automation installed! Daily rollover & schedule planning will run automatically around 4:00 AM ET.");
  } catch (e) {}
}

function runDailyMaintenanceMenu() {
  dailyOnTrackTrigger();
  try { SpreadsheetApp.getUi().alert("Tasks_Board updated & today's schedule planned!"); } catch (e) {}
}

function runCleanupMenu() {
  const res = cleanupCompletedOnTasksBoard();
  try { SpreadsheetApp.getUi().alert("Removed " + res.removedCount + " completed task(s) from Tasks_Board."); } catch (e) {}
}

function runMonthRolloverMenu() {
  const res = rolloverTasksBoardMonthIfNeeded();
  try {
    if (res.rolledOver) {
      SpreadsheetApp.getUi().alert("Rolled over " + res.fromMonth + " -> " + res.toMonth + " (" + res.combinedCount + " tasks combined into 'This month - " + res.toMonth + "').");
    } else {
      SpreadsheetApp.getUi().alert("Month headers are already up to date.");
    }
  } catch (e) {}
}

/**
 * Reads all 9 side-by-side category columns from 'Tasks_Board'
 * Automatically runs monthly rollover & cleanup first so active tasks are always current.
 */
function readTasksBoard() {
  rolloverTasksBoardMonthIfNeeded();

  const ss = getSpreadsheet();
  const sheet = ss.getSheetByName("Tasks_Board");
  if (!sheet) return [];

  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];

  const headers = values[0];
  const tasks = [];

  for (let col = 0; col < headers.length; col += 2) {
    const rawHeader = String(headers[col + 1] || "").trim();
    if (!rawHeader) continue;
    const tierName = normalizeTierName_(rawHeader);

    for (let r = 1; r < values.length; r++) {
      const checkedVal = values[r][col];
      const titleRaw = String(values[r][col + 1] || "").trim();
      if (!titleRaw) continue;
      // Skip section headers like "Shorts:" or "Longs:" or indented sub-bullets
      if (titleRaw.endsWith(":") || titleRaw.startsWith("- ")) continue;

      const isCompleted = isCheckedValue_(checkedVal);
      if (isCompleted) continue;

      const isStarred = titleRaw.indexOf("★") !== -1 || titleRaw.indexOf("[*]") !== -1;
      const cleanTitle = titleRaw.replace(/★/g, "").replace(/\[\*\]/g, "").trim();
      const env = OUTDOOR_REGEX.test(cleanTitle) ? "Outdoor" : "Indoor";

      tasks.push({
        id: "TB-" + (r + 1) + "-" + (col + 2),
        boardRow: r + 1,
        boardCheckCol: col + 1,
        boardHeader: rawHeader,
        tier: tierName,
        title: cleanTitle,
        starred: isStarred,
        env: env,
        status: "Active",
        pushCount: 0
      });
    }
  }
  return tasks;
}

/**
 * Removes completed items from 'Tasks_Board' and compacts each affected column cleanly upward.
 * Matches by category column + normalized title so shifted row numbers never cause mismatches.
 */
function syncCompletedToTasksBoard(stateObj) {
  if (!stateObj || !Array.isArray(stateObj.backlog)) return;
  const ss = getSpreadsheet();
  const sheet = ss.getSheetByName("Tasks_Board");
  if (!sheet) return;

  const lastCol = sheet.getLastColumn();
  if (lastCol < 2) return;

  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  const completedSet = {};

  stateObj.backlog.forEach(function(item) {
    if (!item || item.status !== "Completed" || !item.title) return;
    completedSet[normalizeTaskTitle_(item.title)] = true;
  });

  if (Object.keys(completedSet).length === 0) return;

  for (let c = 0; c < headers.length; c += 2) {
    const headerTitle = String(headers[c + 1] || "").trim();
    if (!headerTitle) continue;
    compactTasksBoardColumn_(sheet, c + 1, completedSet);
  }
}

/**
 * Fetches live daily forecast for South Patrick Shores, FL via Open-Meteo (free, no key)
 */
function fetchSouthPatrickWeather() {
  const forecastByDate = {};
  try {
    const url = "https://api.open-meteo.com/v1/forecast?latitude=" + SPS_LAT +
      "&longitude=" + SPS_LON +
      "&daily=temperature_2m_max,precipitation_probability_max&temperature_unit=fahrenheit&timezone=America%2FNew_York&forecast_days=2";
    const resp = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
    if (resp.getResponseCode() === 200) {
      const json = JSON.parse(resp.getContentText());
      const dates = (json.daily && json.daily.time) || [];
      const highs = (json.daily && json.daily.temperature_2m_max) || [];
      const rains = (json.daily && json.daily.precipitation_probability_max) || [];
      for (let i = 0; i < dates.length; i++) {
        forecastByDate[dates[i]] = {
          highF: Math.round(highs[i] || 75),
          rainPct: Math.round(rains[i] || 15),
          isRainy: (rains[i] || 0) >= 40
        };
      }
    }
  } catch (e) {
    // Fallback gracefully if offline
  }
  return forecastByDate;
}

/**
 * Priority Scoring Formula for Derek's 6-Tier System + Weather Routing + Red Push Urgency
 */
function scoreTaskForSlot(task, isRainyDay, slotType, dow, todayKey) {
  if (task.status === "Completed") return -9999;

  // Respect "Not Today" deferral for the rest of today; it rises to the top tomorrow via pushCount heat
  if (task.deferredFromDate && task.deferredFromDate === todayKey) return -9999;

  // Haircut place is closed Mondays
  if (dow === 1 && /haircut/i.test(task.title || "")) return -500;

  let score = 0;
  const tier = (task.tier || "").toLowerCase();

  // Base tier weights
  if (tier.indexOf("this week") !== -1) score += 100;
  else if (tier.indexOf("this month") !== -1) score += 75;
  else if (tier.indexOf("youtube") !== -1) score += 60;
  else if (tier.indexOf("bigger") !== -1) score += 50;
  else if (tier.indexOf("computer") !== -1) score += 45;
  else if (tier.indexOf("next month") !== -1) score += 30;
  else if (tier.indexOf("general") !== -1) score += 25;
  else score += 10; // Lowes / Publix

  // Starred priority boost
  if (task.starred) score += 35;

  // Progressive Red Urgency Boost (each "Not Today" push adds +30 priority!)
  score += Number(task.pushCount || 0) * 30;

  // Slot-specific affinity
  if (slotType === "youtube" && (tier.indexOf("youtube") !== -1 || /youtube|short/i.test(task.title))) {
    score += 90;
  }
  if (slotType === "deep_work" && tier.indexOf("bigger") !== -1) {
    score += 120;
  }
  if (slotType === "computer" && tier.indexOf("computer") !== -1) {
    score += 95;
  }

  // Weather Routing (South Patrick Shores, FL)
  if (isRainyDay) {
    if (task.env === "Outdoor") score -= 80;
    else score += 20;
  } else {
    if (task.env === "Outdoor" && slotType !== "youtube" && slotType !== "computer") {
      score += 15;
    }
  }

  return score;
}

/**
 * Daily Smart Auto-Scheduler Engine
 * Builds/updates ONLY today's schedule directly from 'Tasks_Board' + Live Weather + Rules
 * while preserving today's completed checkboxes, workout metrics, and pushed items.
 */
function replanToday() {
  const state = readLiveState();
  const boardTasks = readTasksBoard();
  const weatherMap = fetchSouthPatrickWeather();

  // Preserve pushCount and deferredFromDate from existing backlog so red urgency & same-day deferrals are never lost
  const prevMetaMap = {};
  (state.backlog || []).forEach(function(old) {
    if (old.title) {
      prevMetaMap[old.title.toLowerCase()] = {
        pushCount: Number(old.pushCount || 0),
        deferredFromDate: old.deferredFromDate || ""
      };
    }
  });
  boardTasks.forEach(function(t) {
    const prev = prevMetaMap[t.title.toLowerCase()];
    if (prev) {
      if (prev.pushCount) t.pushCount = prev.pushCount;
      if (prev.deferredFromDate) t.deferredFromDate = prev.deferredFromDate;
    }
  });

  if (boardTasks.length > 0) {
    state.backlog = boardTasks;
  }

  const now = new Date();
  const todayKey = getLocalDateKey(now);
  state.days = state.days || {};
  state.weatherMap = weatherMap;

  // Daily mode: remove pre-generated future days and keep up to 3 recent past days for reference
  const pruneCutoffKey = getLocalDateKey(new Date(now.getTime() - 3 * 86400000));
  Object.keys(state.days).forEach(function(k) {
    if (k < pruneCutoffKey || k > todayKey) {
      delete state.days[k];
    }
  });

  const activePool = (state.backlog || []).filter(function(t) { return t.status !== "Completed"; });
  const assignedIds = {};

  function pickTopTask(isRainy, slotType, dow) {
    let best = null;
    let bestScore = -9999;
    for (let i = 0; i < activePool.length; i++) {
      const t = activePool[i];
      if (assignedIds[t.id]) continue;
      const sc = scoreTaskForSlot(t, isRainy, slotType, dow, todayKey);
      if (sc > bestScore) {
        bestScore = sc;
        best = t;
      }
    }
    if (best) assignedIds[best.id] = true;
    return best;
  }

  const pushupCfg = state.pushupSetConfig || [33, 33, 34];
  const hc = state.holdConfig || { plankTargetSec: 105, horseTargetSec: 80, plankGoalSec: 300, horseGoalSec: 240, countdownSec: 3 };

  const dow = Number(Utilities.formatDate(now, "America/New_York", "u")); // 1=Mon ... 7=Sun
  const isWorkday = dow >= 1 && dow <= 4;
  const isSat = dow === 6;
  const isSun = dow === 7;
  const isAbDay = dow === 2 || dow === 4; // Tue & Thu

  const wx = weatherMap[todayKey] || { highF: 75, rainPct: 15, isRainy: false };
  const existingDay = state.days[todayKey];

  // Preserve completed status of any already-checked blocks on today
  const completedTitles = {};
  if (existingDay && Array.isArray(existingDay.blocks)) {
    existingDay.blocks.forEach(function(b) {
      if (b.completed) completedTitles[b.task] = true;
    });
  }

  const blocks = [];
  function addB(time, task, recurring, backlogItem) {
    blocks.push({
      row: blocks.length + 1,
      time: time,
      task: task,
      completed: Boolean(completedTitles[task]),
      recurring: recurring,
      pushCount: backlogItem ? Number(backlogItem.pushCount || 0) : 0,
      backlogId: backlogItem ? backlogItem.id : "",
      metricKeys: []
    });
  }

  if (isWorkday) {
    addB("4:20 - 4:50 AM", "Morning Routine (Feed Dogs, Coffee)", true);
    addB("4:50 - 5:15 AM", "Morning Pushups", true);
    addB("5:15 - 6:00 AM", "Commute to Work", true);
    addB("6:00 AM - 2:30 PM", "Work", true);
    addB("2:30 - 3:15 PM", "Commute Home", true);

    const slot1Type = (dow >= 2 && dow <= 4) ? "youtube" : "general";
    const t1 = pickTopTask(wx.isRainy, slot1Type, dow);
    const t2 = pickTopTask(wx.isRainy, dow === 4 ? "computer" : "general", dow);

    if (t1) addB("3:15 - 4:30 PM", t1.tier + ": " + t1.title, false, t1);
    if (t2) addB("4:30 - 5:00 PM", t2.tier + ": " + t2.title, false, t2);

    addB("5:15 - 6:00 PM", "Dinner (5:15) & Feed Dogs (5:45)", true);
    addB("6:00 - 6:35 PM", "Walk Dogs (Walking Off Dinner)", true);
    addB("6:35 - 7:20 PM", isAbDay ? "Evening Peloton Ride, Stretch, Ab Class & Check-In" : "Evening Peloton Ride, Stretch & 7:05 PM Check-In", true);
    addB("8:30 PM", "Wind Down & Sleep", true);
  } else if (isSat) {
    addB("7:00 - 8:00 AM", "Off-Day Morning Routine (Feed Dogs, Coffee)", true);
    addB("8:00 - 8:30 AM", "Morning Pushups", true);
    const deepTask = pickTopTask(wx.isRainy, "deep_work", dow);
    if (deepTask) addB("8:30 AM - 12:30 PM", "4-Hr Deep Work: " + deepTask.title, false, deepTask);
    addB("12:30 - 2:00 PM", "Workshop Tidy & Project Reset", true);
    const pm1 = pickTopTask(wx.isRainy, "general", dow);
    const pm2 = pickTopTask(wx.isRainy, "general", dow);
    if (pm1) addB("2:00 - 3:30 PM", pm1.tier + ": " + pm1.title, false, pm1);
    if (pm2) addB("3:30 - 5:00 PM", pm2.tier + ": " + pm2.title, false, pm2);
    addB("5:15 - 6:00 PM", "Dinner (5:15) & Feed Dogs (5:45)", true);
    addB("6:00 - 6:35 PM", "Walk Dogs", true);
    addB("6:35 - 7:20 PM", "Evening Peloton Ride, Stretch & 7:05 PM Check-In", true);
    addB("8:30 PM", "Wind Down & Sleep", true);
  } else {
    // Friday or Sunday Off-Day
    addB("7:00 - 8:00 AM", "Off-Day Morning Routine (Feed Dogs, Coffee)", true);
    addB("8:00 - 8:30 AM", "Morning Pushups", true);
    const amTask = pickTopTask(wx.isRainy, "general", dow);
    if (amTask) addB("8:30 - 11:30 AM", amTask.tier + ": " + amTask.title, false, amTask);
    addB("11:30 AM - 1:00 PM", "Daytime Buffer & Errand Prep", true);
    const pm1 = pickTopTask(wx.isRainy, isSun ? "computer" : "general", dow);
    const pm2 = pickTopTask(wx.isRainy, "general", dow);
    if (pm1) addB("1:00 - 3:00 PM", pm1.tier + ": " + pm1.title, false, pm1);
    if (pm2) addB("3:00 - 5:00 PM", pm2.tier + ": " + pm2.title, false, pm2);
    addB("5:15 - 6:00 PM", "Dinner (5:15) & Feed Dogs (5:45)", true);
    addB("6:00 - 6:35 PM", "Walk Dogs", true);
    addB("6:35 - 7:20 PM", "Evening Peloton Ride, Stretch & 7:05 PM Check-In", true);
    addB("8:30 PM", "Wind Down & Sleep", true);
  }

  const dayMetrics = (existingDay && existingDay.metrics) ? existingDay.metrics : {
    pushup_sets_done: pushupCfg.map(function() { return false; }),
    pushup_extra_log: [],
    pushups_morning: 0,
    pushups_day: 0,
    plank_sec: hc.plankTargetSec,
    plank_done: false,
    horse_sec: hc.horseTargetSec,
    horse_done: false,
    peloton_bike: 10,
    peloton_bike_done: false,
    peloton_stretch: 10,
    peloton_stretch_done: false,
    peloton_ab: isAbDay ? "10m Core" : "Off",
    peloton_ab_done: false,
    youtube_mins: 0,
    notes: ""
  };

  const fullLabel = getDayFullLabel(now);
  state.days[todayKey] = {
    label: getDayShortLabel(now),
    fullLabel: fullLabel,
    dayType: isWorkday ? "Workday" : (isSat ? "Deep Work" : "Off-Day"),
    weather: wx.highF + "°F · " + wx.rainPct + "% Rain" + (wx.isRainy ? " (Indoor Routed)" : ""),
    blocks: blocks,
    metrics: dayMetrics
  };

  state.scheduleMode = "daily";
  state.activeDay = todayKey;
  state.weekTitle = fullLabel + ", " + Utilities.formatDate(now, "America/New_York", "yyyy");
  state.lastAutoPlanned = new Date().toISOString();
  writeLiveState(state);
  return state;
}

// Backwards-compatible alias for any existing Apps Script triggers
function replanRollingWeek() {
  return replanToday();
}

function migrateMorningRoutineBlocks_(dayObj) {
  if (!dayObj || !Array.isArray(dayObj.blocks)) return false;
  let changed = false;
  const hasPushupsBlock = dayObj.blocks.some(function(b) {
    return /morning\s+pushups/i.test(String((b && b.task) || ""));
  });

  for (let i = 0; i < dayObj.blocks.length; i++) {
    const b = dayObj.blocks[i];
    const task = String((b && b.task) || "");
    if (/morning\s+routine\s*\([^)]*(stretch|calisthenics)/i.test(task)) {
      const isOffDay = /^off-day/i.test(task) || (dayObj.dayType && dayObj.dayType !== "Workday");
      b.task = isOffDay ? "Off-Day Morning Routine (Feed Dogs, Coffee)" : "Morning Routine (Feed Dogs, Coffee)";
      b.time = isOffDay ? "7:00 - 8:00 AM" : "4:20 - 4:50 AM";
      changed = true;

      if (!hasPushupsBlock) {
        dayObj.blocks.splice(i + 1, 0, {
          row: i + 2,
          time: isOffDay ? "8:00 - 8:30 AM" : "4:50 - 5:15 AM",
          task: "Morning Pushups",
          completed: false,
          recurring: true,
          pushCount: 0,
          backlogId: "",
          metricKeys: []
        });
      }
      break;
    }
  }

  if (changed) {
    dayObj.blocks.forEach(function(b, idx) { b.row = idx + 1; });
  }
  return changed;
}

function ensureStateHasToday(stateObj) {
  const todayKey = getLocalDateKey(new Date());
  if (!stateObj || !stateObj.days || !stateObj.days[todayKey]) {
    return replanToday();
  }
  let dirty = false;
  if (migrateMorningRoutineBlocks_(stateObj.days[todayKey])) {
    dirty = true;
  }
  if (stateObj.activeDay !== todayKey) {
    stateObj.activeDay = todayKey;
    dirty = true;
  }
  if (dirty) {
    writeLiveState(stateObj);
  }
  return stateObj;
}

function syncDayToDatabaseTabs(dayKey, stateObj) {
  const state = stateObj || readLiveState();
  const key = dayKey || state.activeDay;
  if (!state.days || !state.days[key]) {
    return { ok: false, error: "Day not found: " + key };
  }

  writeLiveState(state);
  syncCompletedToTasksBoard(state);

  const dayObj = state.days[key];
  const m = dayObj.metrics || {};
  const amNum = Number(m.pushups_morning || 0);
  const dayNum = Number(m.pushups_day || 0);
  const totalPushups = String(amNum + dayNum);
  const splitStr = (state.pushupSetConfig || [33, 33, 34]).join("/");
  const amDisplay = amNum > 0 ? amNum + " (" + splitStr + ")" : "0";
  const dayDisplay = dayNum > 0 ? String(dayNum) : "0";
  const plankStr = fmtSec(m.plank_sec || 105);
  const horseStr = fmtSec(m.horse_sec || 80);

  const dayName = (dayObj.fullLabel || dayObj.label || key).split(" ")[0];
  const completedTasks = (dayObj.blocks || []).filter(function(b) { return b.completed; }).map(function(b) { return b.task; });
  const tasksSummary = completedTasks.length > 0 ? completedTasks.join("; ") : "In progress";
  const notes = m.notes || ("Synced via On Track (" + completedTasks.length + "/" + (dayObj.blocks || []).length + " blocks checked)");

  const ss = getSpreadsheet();

  const logSheet = ss.getSheetByName("Untitled");
  if (logSheet) {
    logSheet.appendRow([
      key,
      dayName,
      amDisplay,
      dayDisplay,
      totalPushups,
      plankStr,
      horseStr,
      (m.peloton_bike_done ? (m.peloton_bike || 10) : 0) + " mins",
      String(m.peloton_ab || "Off"),
      (m.peloton_stretch_done ? (m.peloton_stretch || 10) : 0) + " mins",
      (m.youtube_mins || 0) + " mins",
      tasksSummary,
      notes
    ]);
  }

  const tbSheet = ss.getSheetByName("Timeblocks_DB");
  if (tbSheet) {
    const nowIso = new Date().toISOString();
    (dayObj.blocks || []).forEach(function(b) {
      tbSheet.appendRow([
        key,
        dayObj.label || key,
        String(b.row || ""),
        b.time || "",
        b.task || "",
        b.completed ? "TRUE" : "FALSE",
        b.row === 1 ? ("Push:" + amNum + "+" + dayNum + " | Plank:" + plankStr + " | Horse:" + horseStr) : "",
        nowIso
      ]);
    });
  }

  return { ok: true };
}

function doGet(e) {
  const params = (e && e.parameter) ? e.parameter : {};

  if (params.api === "replan") {
    const updated = replanToday();
    return ContentService
      .createTextOutput(JSON.stringify(updated))
      .setMimeType(ContentService.MimeType.JSON);
  }

  if (params.api === "board") {
    const boardRes = getTasksBoardColumns();
    return ContentService
      .createTextOutput(JSON.stringify(boardRes))
      .setMimeType(ContentService.MimeType.JSON);
  }

  if (params.api === "state") {
    const state = ensureStateHasToday(readLiveState());
    return ContentService
      .createTextOutput(JSON.stringify(state))
      .setMimeType(ContentService.MimeType.JSON);
  }

  if (params.toggleRow) {
    const rowNum = parseInt(params.toggleRow, 10);
    const state = ensureStateHasToday(readLiveState());
    const todayKey = getLocalDateKey(new Date());
    const activeKey = (state.days && state.days[todayKey]) ? todayKey : (state.activeDay || Object.keys(state.days || {})[0]);
    if (activeKey && state.days[activeKey]) {
      const blocks = state.days[activeKey].blocks || [];
      for (let i = 0; i < blocks.length; i++) {
        if (Number(blocks[i].row) === rowNum) {
          blocks[i].completed = !blocks[i].completed;
          break;
        }
      }
      writeLiveState(state);
    }
  }

  const tpl = HtmlService.createHtmlOutputFromFile("index");
  tpl.setTitle("On Track");
  tpl.addMetaTag("viewport", "width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no, viewport-fit=cover");
  return tpl;
}

function doPost(e) {
  try {
    const payload = JSON.parse(e.postData.contents || "{}");
    if (payload.action === "replan") {
      const updated = replanToday();
      return ContentService.createTextOutput(JSON.stringify({ ok: true, state: updated })).setMimeType(ContentService.MimeType.JSON);
    }
    if (payload.action === "save-board") {
      const res = saveTasksBoardColumns(payload.columns);
      return ContentService.createTextOutput(JSON.stringify(res)).setMimeType(ContentService.MimeType.JSON);
    }
    if (payload.action === "log-sheet") {
      const res = syncDayToDatabaseTabs(payload.dayKey, payload.state);
      return ContentService.createTextOutput(JSON.stringify(res)).setMimeType(ContentService.MimeType.JSON);
    }
    const stateToSave = payload.state || payload;
    const res = writeLiveState(stateToSave);
    syncCompletedToTasksBoard(stateToSave);
    return ContentService.createTextOutput(JSON.stringify(res)).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: String(err) })).setMimeType(ContentService.MimeType.JSON);
  }
}
