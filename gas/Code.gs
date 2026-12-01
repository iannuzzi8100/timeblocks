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
 * - Typing a new task into a title column automatically adds an unchecked checkbox to its left.
 */
function onEdit(e) {
  if (!e || !e.range) return;
  const sheet = e.range.getSheet();
  if (!sheet || sheet.getName() !== "Tasks_Board") return;

  const row = e.range.getRow();
  const col = e.range.getColumn();
  if (row < 2) return;

  const ss = getSpreadsheet(e.source);

  // Case 1: Checkbox column (odd columns: A, C, E, G, I, K, M, O, Q)
  if (col % 2 === 1) {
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

  // Case 2: Task title column (even columns: B, D, F, H, J, L, N, P, R)
  if (col % 2 === 0 && e.range.getNumRows() === 1 && e.range.getNumColumns() === 1) {
    const newText = String(e.range.getValue() || "").trim();
    const checkCell = sheet.getRange(row, col - 1);
    if (newText) {
      checkCell.insertCheckboxes();
      if (checkCell.getValue() === "" || checkCell.getValue() === null) {
        checkCell.setValue(false);
      }
    } else {
      checkCell.clearContent();
    }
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
