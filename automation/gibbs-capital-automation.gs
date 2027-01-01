/****************************************************************************************
 * GIBBS CAPITAL — SHEET AUTOMATION  (for the "STOCK PRICE ANALYSIS" spreadsheet)
 * **************************************************************************************
 * WHAT THIS DOES
 * This script lives inside the spreadsheet and runs the mechanical, no-judgment
 * parts of the weekday morning sweep by itself, on a timer (Mon–Fri, ~9:15 AM
 * America/New_York). It needs no outside program and no AI to run. One run does:
 *
 *   1. FEAR & GREED TRACKER — pulls the CNN Fear & Greed reading, rewrites the
 *      "NOW:" line (row 188) with the reading and its close date, paints that
 *      row's band color across columns A:G, and appends the day to the hidden
 *      log (columns R:Z, one row per trading day, never a duplicate date).
 *      The dashboard's Fear & Greed tile reads the NOW line by formula, so it
 *      follows on its own — this script writes nothing on the dashboard for it.
 *   2. SNDK SPLIT GUARD (one-time, self-guarding) — on/after Fri Nov 20, 2026,
 *      if SNDK's note (column AF) does not already carry a split-adjustment
 *      line, it divides SNDK's Bear/Base/Median/Bull/FOMO, EPS YR4 and ATH by 8
 *      exactly once (the 8-for-1 split) and appends a dated line to the note
 *      recording that it did so. If the line is already there, it does nothing.
 *      It runs BEFORE the all-time-high refresh so the fresh Yahoo high (which
 *      is already split-adjusted) is the value that survives the run.
 *   3. RSI(30) — for every stock row whose STANDS OUT cell (column L) contains
 *      a star or a warning sign, it computes the 30-period RSI from ~1 year of
 *      daily closes (Yahoo Finance chart API, Wilder smoothing, whole number)
 *      and writes it to column X. Rows no longer flagged get X cleared.
 *      Column Y (RSI TAG) is a formula and is never written.
 *   4. ALL-TIME HIGH — for every stock row (rows 6–112), it pulls the full daily
 *      price history from Yahoo in bounded 5-year windows (a single long pull
 *      silently truncates and understates old highs), takes the highest daily
 *      close ever, writes it to AG, and writes G/AG − 1 (a decimal) to AH.
 *      Rows whose history cannot be fetched are left blank, like the sweep did.
 *   5b. EPS SERIES REFRESH (8-year hold lens) — for every row whose 8yr gate
 *      (column AI) says PASS, plus any row that already carries an EPS series
 *      in AL:AU, it pulls annual diluted EPS straight from SEC EDGAR filings
 *      (the official source — no AI, no middleman), writes the newest 10
 *      fiscal years into AL:AU, and updates the EPS year headers to match.
 *      The HIST GROWTH (HOPE), assumed growth, projection and 8-YR RETURN
 *      columns are formulas, so they update themselves off the new series.
 *      A failed fetch leaves the existing series untouched.
 *   5. HOLDINGS PRICE LOG — appends one row per trading day to the DASHBOARD
 *      tab's hidden log (date in I, the seven holdings' closes in J–P in the
 *      order AMZN, AMD, CELH, NFLX, SOFI, ELF, HNST). The prices on the main
 *      tab in the morning are the previous trading day's closes, so the row is
 *      dated with that trading day. No duplicate dates; earlier rows are never
 *      edited; nothing else on the dashboard is touched.
 *
 *   6. CLEAN BUY GATES (columns AZ:BF) — a mechanical five-gate screen that
 *      re-reads each row's LIVE PRICE (G), EPS TTM (I), EXIT P/E ASSUMP. (S,
 *      the sheet's own fair multiple) and FWD EPS (AZ, a maintained input)
 *      and writes TRAP RATIO (BA), VAL EPS (BB), CAP MULT (BC), GATE FAIR
 *      VALUE (BD), CLEAN BUY PRICE (BE) and the CLEAN BUY verdict (BF).
 *      It exists to snuff out the peak-earnings trap: a stock whose trailing
 *      P/E looks cheap only because its earnings are about to shrink. The
 *      gates never write the input column (AZ) and never touch the judged
 *      columns — see the section at the bottom of this file for the gates
 *      themselves, in plain language.
 *   7. RISK/REWARD RANKING (columns BG:BL) — runs right after the gates and
 *      scores each row's risk against its reward the way Jeremy's
 *      case-based method does (Bear/Base/Bull): DOWNSIDE % (BG), UPSIDE
 *      BASE % (BH), R/R RATIO (BI), EV PRICE (BJ), EV RETURN/YR (BK) and
 *      an OPPORTUNITY verdict (BL). A row whose gate verdict is TRAP gets
 *      its bear rebuilt from the gate's own numbers first (ValEPS × 12) —
 *      levels built on peak earnings never feed the score — and its
 *      verdict reads "TRAP — levels untrusted". The ranking writes ONLY
 *      BG:BL; the levels it reads stay exactly as judged. See section 8.
 *
 * WHAT THIS DOES *NOT* DO (on purpose)
 * The judgment work is NOT in here and still has to be done by a person:
 *   - evaluating new tickers and setting their Bear/Base/Bull/FOMO levels,
 *   - refreshing earnings-call transcript links,
 *   - value-trap checks (column Q),
 *   - setting FWD EPS (column AZ) — the Clean Buy gates READ it; keeping it
 *     current is the post-earnings recalculation's job, never a script guess,
 *   - share-count changes (Z), margin sanity checks, balance-sheet grades (H),
 *   - N-YPI historical norms (AB),
 *   - the 8-year hold lens GATE (AI PASS/blank) and exit multiple (AJ): the
 *     script refreshes the EPS numbers, but deciding a company has earned
 *     the long lens stays a human judgment call.
 * This script never adds rows, never reorders anything, never changes case
 * levels, projections, or notes — the one exception is the one-time SNDK split
 * adjustment above, which is exactly what it records in SNDK's note when it
 * fires. The Fear & Greed tracker is market weather only: nothing in here ever
 * changes a buy price, a star, or a trap flag.
 *
 * INSTALL (one time — full click-by-click guide is in the install .md file)
 *   1. Open the sheet → Extensions → Apps Script.
 *   2. Delete any starter code, paste this whole file in, and save.
 *   3. Project Settings (gear icon) → Time zone → America/New_York. (Required:
 *      the 9:15 AM timer and the trading-day dates assume Eastern time.)
 *   4. Back in the editor, choose "installAutomation" in the function dropdown
 *      and click Run. Google shows a one-time authorization warning because
 *      the script is yours and unverified: Advanced → Go to project → Allow.
 *   5. Reload the sheet: a "Gibbs Capital" menu appears with "Run sweep now"
 *      (test it once by hand) and "Install weekday timer".
 *   To turn it OFF: Apps Script → Triggers (clock icon) → delete the
 *   dailySweep triggers, or run the removeAutomation function from the editor.
 ****************************************************************************************/

// ---------------------------------------------------------------------------
// Constants — the sheet's current layout. If rows are ever inserted above the
// table or the Fear & Greed block, these numbers must be updated to match.
// ---------------------------------------------------------------------------
var TAB1 = "STOCK analysis ";        // main tab — the trailing space is part of the name
var DASH = "DASHBOARD";              // dashboard tab
var TZ = "America/New_York";         // all dates/times in this script are Eastern
var FIRST_ROW = 6;                   // first stock row (rows 2–5 are benchmarks — never touched)
var LAST_ROW = 115;                  // last stock row — FALLBACK only; lastStockRow_() finds the live one
var FG_NOW_ROW = 190;                // Fear & Greed "NOW:" line — fallback only; fgRows_() locates it by text at runtime
var FG_LOG_FIRST = 193;              // first hidden F&G log row — fallback only; fgRows_() locates it by text at runtime
var FG_LOG_LAST = 600;               // scan bound for the hidden F&G log (not a layout row)
var HOLD_LOG_FIRST = 88;             // first dashboard holdings-log row (headers at row 87)
var HOLD_LOG_LAST = 410;             // read bound for the dashboard holdings log
var HOLDINGS = ["AMZN", "AMD", "CELH", "NFLX", "SOFI", "ELF", "HNST"];  // dashboard log order J–P
// Yahoo Finance symbol mapping for the tickers whose sheet text is not the Yahoo symbol.
var YMAP = { "TSE:BIR": "BIR.TO", "BRK.B": "BRK-B", "NIKE": "NKE", "FINV/ 🇨🇳": "FINV" };
var UA = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36";
var SPLIT_EPOCH = "2026-11-20";      // SNDK 8-for-1 split-adjusted trading begins this date

// ---------------------------------------------------------------------------
// Main entry point — the weekday timer fires this. Each step is wrapped so one
// failure cannot block the rest; everything is written to the execution log.
// Step order note: the SNDK guard runs before the all-time-high refresh (in
// the original sweep the guard was job 6 and ATH was job 11) so a freshly
// computed, already split-adjusted Yahoo high is never divided a second time.
// ---------------------------------------------------------------------------
// ---------------------------------------------------------------------------
// Layout helpers — the stock table grows by row insertion (see the weekday
// sweep's job 1A), so the last stock row is located by the LAST UPDATED stamp
// that sits directly below the table instead of trusting the constant.
// ---------------------------------------------------------------------------
function lastStockRow_(sh) {
  var colA = sh.getRange(FIRST_ROW, 1, 400, 1).getValues();
  for (var i = 0; i < colA.length; i++) {
    if (String(colA[i][0] || "").indexOf("LAST UPDATED") === 0) return FIRST_ROW + i - 2;
  }
  return LAST_ROW;  // stamp not found — fall back to the constant
}

// Keeps at least 40 blank runway rows between the guide block and the Fear &
// Greed block, so a new ticker row inserted at the bottom of the table never
// crowds the tracker. Inserting inside the runway shifts the F&G block, its
// log, and the chart down together; the in-memory F&G constants are bumped so
// the rest of this run writes to the right rows. If rows are added, the log
// line says so — update the saved constants at the top of this script to match.
function ensureRunway_(ss) {
  var sh = ss.getSheetByName(TAB1);
  var colA = sh.getRange(1, 1, sh.getMaxRows(), 1).getValues();
  var guideRow = 0, fgRow = 0;
  for (var i = 0; i < colA.length; i++) {
    var v = String(colA[i][0] || "");
    if (!guideRow && v.indexOf("HOW TO READ THIS SHEET") === 0) guideRow = i + 1;
    if (!fgRow && v.indexOf("FEAR & GREED TRACKER") === 0) fgRow = i + 1;
  }
  if (!guideRow || !fgRow) { Logger.log("Runway: guide/F&G markers not found - skipped."); return; }
  var blank = fgRow - guideRow - 1;
  if (blank >= 40) { Logger.log("Runway: " + blank + " blank rows before the F&G block - no top-up needed."); return; }
  var add = 40 - blank;
  sh.insertRowsAfter(guideRow, add);
  FG_NOW_ROW += add; FG_LOG_FIRST += add; FG_LOG_LAST += add;
  Logger.log("Runway: inserted " + add + " blank rows after row " + guideRow +
             " - the F&G block moved to row " + (fgRow + add) +
             ". Update FG_NOW_ROW / FG_LOG_FIRST / FG_LOG_LAST at the top of this script to match.");
}

function dailySweep() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var steps = [
    ["Runway top-up",        function () { ensureRunway_(ss); }],
    ["Fear & Greed tracker", function () { updateFearGreed_(ss); }],
    ["SNDK split guard",     function () { sndkSplitGuard_(ss); }],
    ["RSI(30) refresh",      function () { updateRsi_(ss); }],
    ["All-time-high refresh", function () { updateAth_(ss); }],
    ["EPS series refresh (SEC)", function () { refreshEpsSeries_(ss); }],
    ["Clean Buy gates",      function () { cleanBuyGates_(ss); }],
    ["Risk/Reward ranking",  function () { riskReward_(ss); }],
    ["Holdings price log",   function () { appendHoldingsLog_(ss); }]
  ];
  Logger.log("=== Gibbs Capital daily sweep — " +
    Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd HH:mm") + " ET ===");
  for (var i = 0; i < steps.length; i++) {
    try {
      steps[i][1]();
      Logger.log("OK: " + steps[i][0]);
    } catch (e) {
      Logger.log("FAILED: " + steps[i][0] + " — " + e);
    }
  }
  Logger.log("=== sweep done ===");
}

// ---------------------------------------------------------------------------
// Custom menu, shown when the spreadsheet is opened.
// ---------------------------------------------------------------------------
function onOpen() {
  SpreadsheetApp.getUi().createMenu("Gibbs Capital")
    .addItem("Run sweep now", "dailySweep")
    .addItem("Refresh EPS series (SEC)", "refreshEpsSeriesMenu")
    .addItem("Recalculate Clean Buy gates", "cleanBuyGatesMenu")
    .addItem("Recalculate Risk/Reward ranking", "riskRewardMenu")
    .addItem("Install weekday timer", "installAutomation")
    .addToUi();
}

// ---------------------------------------------------------------------------
// Install the weekday timer: one time-driven trigger per weekday (Mon–Fri) at
// ~9:15 AM in the PROJECT's timezone (must be set to America/New_York — see
// the header). Any existing dailySweep triggers are removed first, so running
// this twice never creates duplicates.
// ---------------------------------------------------------------------------
function installAutomation() {
  removeAutomation_(true);
  var days = [ScriptApp.WeekDay.MONDAY, ScriptApp.WeekDay.TUESDAY,
              ScriptApp.WeekDay.WEDNESDAY, ScriptApp.WeekDay.THURSDAY,
              ScriptApp.WeekDay.FRIDAY];
  for (var i = 0; i < days.length; i++) {
    ScriptApp.newTrigger("dailySweep").timeBased()
      .onWeekDay(days[i]).atHour(9).nearMinute(15).create();
  }
  Logger.log("installAutomation: Mon–Fri ~9:15 AM triggers installed for dailySweep.");
  try {
    SpreadsheetApp.getUi().alert("Gibbs Capital automation is ON: the sweep runs " +
      "Mon–Fri at about 9:15 AM. Make sure the project timezone is America/New_York " +
      "(Project Settings → Time zone).");
  } catch (e) { /* no UI when run from the editor's trigger page — the log line is enough */ }
}

// Turn the automation off: delete every dailySweep trigger. The script itself
// stays in the project and does nothing without a trigger or a manual run.
function removeAutomation() {
  var n = removeAutomation_(false);
  try { SpreadsheetApp.getUi().alert("Gibbs Capital automation is OFF (" + n + " trigger(s) deleted)."); }
  catch (e) { /* log-only context */ }
}

function removeAutomation_(quiet) {
  var triggers = ScriptApp.getProjectTriggers();
  var n = 0;
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === "dailySweep") {
      ScriptApp.deleteTrigger(triggers[i]);
      n++;
    }
  }
  if (!quiet || n > 0) Logger.log("removeAutomation: deleted " + n + " dailySweep trigger(s).");
  return n;
}

// ---------------------------------------------------------------------------
// 1) FEAR & GREED TRACKER (sweep job 7)
// CNN refuses plain scripted fetches — a browser User-Agent and the CNN
// markets Referer are required, same as the sweep's curl call.
// The NOW line keeps the exact "NOW: <score> - <Rating> (close <date>)" shape:
// the dashboard's tile-color helper parses the score out of this text with a
// formula, so the format must not change.
// ---------------------------------------------------------------------------
function updateFearGreed_(ss) {
  var resp = UrlFetchApp.fetch("https://production.dataviz.cnn.io/index/fearandgreed/graphdata", {
    headers: { "User-Agent": UA, "Referer": "https://www.cnn.com/markets/fear-and-greed" },
    muteHttpExceptions: true
  });
  if (resp.getResponseCode() !== 200) {
    throw new Error("CNN Fear & Greed fetch returned HTTP " + resp.getResponseCode());
  }
  var fg = JSON.parse(resp.getContentText()).fear_and_greed;
  if (!fg || fg.score === undefined || fg.score === null) {
    throw new Error("CNN Fear & Greed payload is missing the current reading");
  }
  var score = Math.round(parseFloat(fg.score) * 10) / 10;   // 1 decimal, like the sweep
  var rating = titleCase_(String(fg.rating || ""));
  var ts = new Date(fg.timestamp);                          // the reading's own timestamp = latest close
  if (isNaN(ts.getTime())) throw new Error("CNN Fear & Greed timestamp unparseable: " + fg.timestamp);
  // The sweep dated the NOW line and the log row by the timestamp's UTC date.
  var dateStr = Utilities.formatDate(ts, "Etc/UTC", "yyyy-MM-dd");
  var closeLabel = Utilities.formatDate(ts, "Etc/UTC", "EEE MMM d, yyyy");

  var sh = ss.getSheetByName(TAB1);
  var fgPos = fgRows_(sh);
  var nowRow = fgPos.nowRow, logFirst = fgPos.logFirst;
  sh.getRange(nowRow, 1).setValue(
    "NOW: " + score.toFixed(1) + " - " + rating + " (close " + closeLabel + ")");

  // Band highlight across A:G of the NOW line (the one hand-painted format the
  // sheet's owner explicitly asked for). Colors are the sweep's exact palette.
  var band = fgBand_(score, rating);
  sh.getRange(nowRow, 1, 1, 7)
    .setBackground(band.bg).setFontColor(band.fg).setFontWeight("bold");

  // Hidden history log: R = date, S = score, T/U/V/Z = the 25/45/55/75 level
  // constants the chart plots. One row per trading day — append a new date
  // directly below the last row, update an existing date in place, never
  // duplicate a date, never write constants below the last log row.
  var numRows = FG_LOG_LAST - logFirst + 1;
  var vals = sh.getRange(logFirst, 18, numRows, 2).getValues();  // columns R:S
  var lastRow = 0, lastDate = "", matchRow = 0;
  for (var i = 0; i < vals.length; i++) {
    var d = cellDateStr_(vals[i][0]);
    if (d) {
      lastRow = logFirst + i;
      lastDate = d;
      if (d === dateStr) matchRow = logFirst + i;
    }
  }
  if (matchRow) {
    sh.getRange(matchRow, 19).setValue(score);  // column S, in place
    Logger.log("F&G: log row " + matchRow + " already held " + dateStr + " — score updated in place to " + score + ".");
  } else if (!lastRow || dateStr > lastDate) {
    var target = lastRow ? lastRow + 1 : logFirst;
    if (target > FG_LOG_LAST) {
      Logger.log("F&G: WARNING — log is full at row " + lastRow + "; append skipped. " +
                 "The chart's source ranges need extending.");
      return;
    }
    var p = dateStr.split("-");
    var dateObj = new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2]));
    // R:Z = date, score, 25, 45, 55, (W/X/Y blank), 75 — exactly the sweep's row shape.
    sh.getRange(target, 18, 1, 9).setValues([[dateObj, score, 25, 45, 55, "", "", "", 75]]);
    Logger.log("F&G: appended log row " + target + " — " + dateStr + " = " + score + ".");
    if (target >= 405) {
      Logger.log("F&G: WARNING — log reaching row " + target + "; the chart's source " +
                 "ranges will need extending before row 409.");
    }
  } else {
    Logger.log("F&G: reading date " + dateStr + " is older than the last log date " +
               lastDate + " and not in the log — skipped (no duplicates, no reordering).");
  }
  Logger.log("F&G: NOW line = " + score.toFixed(1) + " - " + rating + " (close " + closeLabel + ").");
}

// Band colors — the sweep's palette (Sheets API floats converted to hex):
// Extreme Fear dark red (0.55,0.08,0.08) white text; Fear red (0.83,0.18,0.15)
// white text; Neutral yellow (0.95,0.85,0.25) black text; Greed light green
// (0.65,0.85,0.55) black text; Extreme Greed green (0.20,0.65,0.30) white text.

// Locates the Fear & Greed rows by their text: the NOW line sits 3 rows below
// the "FEAR & GREED TRACKER" header line and the first log row 6 below it
// (headers 5 below). Row inserts anywhere above the block (new tickers,
// runway top-ups, ADD TICKER promotions) can therefore never make the F&G
// writes land on a stale row number.
function fgRows_(sh) {
  var colA = sh.getRange(1, 1, sh.getMaxRows(), 1).getValues();
  for (var i = 0; i < colA.length; i++) {
    if (String(colA[i][0] || "").indexOf("FEAR & GREED TRACKER") === 0) {
      return { nowRow: i + 1 + 3, logFirst: i + 1 + 6 };
    }
  }
  throw new Error("F&G tracker header not found on tab " + TAB1);
}

// ---------------------------------------------------------------------------
// ADD TICKER SLOT - the highlighted row directly below the last stock row,
// just above the guide block. Its column-A cell is a BLANK yellow entry
// cell (the "ADD TICKER HERE" label sits in column B) - Caleb's design call,
// 2026-11-24: he wants an empty spot to type into, not a caption to overwrite.
// When Caleb types a ticker into that cell, this simple onEdit trigger (it arms itself the moment this script is
// saved in the project - no install step) promotes the ticker into the stock
// table: it inserts a row AT the last stock row (so the dashboard ranges and
// the conditional-format ranges stretch to cover it), copies the formula
// pattern across, puts the ticker in column A linked to its transcripts
// page, and restores the slot's placeholder text. The weekday sweep then
// completes the row's evaluation (levels, grade, notes) like any other new
// ticker.
// ---------------------------------------------------------------------------
var ADD_SLOT_LABEL = "<- ADD TICKER HERE - type the symbol in the blank yellow cell";

function onEdit(e) {
  try {
    if (!e || !e.range || !e.range.getSheet) return;
    var sh = e.range.getSheet();
    if (sh.getName() !== TAB1) return;
    if (e.range.getNumRows() !== 1 || e.range.getNumColumns() !== 1) return;
    var slotRow = addSlotRow_(sh);
    if (!slotRow) return;
    if (e.range.getRow() !== slotRow || e.range.getColumn() !== 1) return;
    var typed = String((e.value != null ? e.value : e.range.getValue()) || "").trim().toUpperCase();
    if (!typed) return;
    if (!/^[A-Z][A-Z0-9.\-]{0,9}$/.test(typed)) { restoreAddSlot_(sh, slotRow, ""); return; }
    promoteTicker_(sh, slotRow, typed);
  } catch (err) {
    Logger.log("ADD TICKER onEdit: " + err);
  }
}

// The slot sits one row above the LAST UPDATED stamp (last stock row, slot,
// stamp, pointer) - Caleb's layout call, 2026-11-24.
function addSlotRow_(sh) {
  var colA = sh.getRange(FIRST_ROW, 1, 400, 1).getValues();
  for (var i = 0; i < colA.length; i++) {
    if (String(colA[i][0] || "").indexOf("LAST UPDATED") === 0) return FIRST_ROW + i - 1;
  }
  return 0;
}

function restoreAddSlot_(sh, row, note) {
  sh.getRange(row, 1).setValue("");
  sh.getRange(row, 2).setValue(note || ADD_SLOT_LABEL);
}

function promoteTicker_(sh, slotRow, ticker) {
  var lastRow = lastStockRow_(sh);
  // DUPLICATE GUARD (hardened 2026-12-22, after NU was promoted twice more on
  // top of its existing row): scan the ENTIRE column A top to bottom - not
  // just the range up to the computed last stock row - and read each cell
  // three ways (raw value, display value, and the label inside a HYPERLINK
  // formula), so a ticker is caught however its cell happens to be stored.
  // Any match anywhere in the column blocks the add.
  var maxRow = sh.getMaxRows();
  var disp = sh.getRange(1, 1, maxRow, 1).getDisplayValues();
  var vals = sh.getRange(1, 1, maxRow, 1).getValues();
  var fmls = sh.getRange(1, 1, maxRow, 1).getFormulas();
  for (var i = 0; i < maxRow; i++) {
    if (i + 1 === slotRow) continue;   // the typed ticker sits in the slot's own A cell while this runs - never count it as a duplicate
    var cands = [disp[i][0], vals[i][0]];
    var f = String(fmls[i][0] || "");
    var m = f.match(/HYPERLINK\([^,]+,\s*"([^"]*)"/i);
    if (m) cands.push(m[1]);
    for (var j = 0; j < cands.length; j++) {
      if (String(cands[j] || "").trim().toUpperCase() === ticker) {
        restoreAddSlot_(sh, slotRow, ticker + " is already on the sheet (row " + (i + 1) + ") - type a different ticker in the yellow cell");
        Logger.log("ADD TICKER: " + ticker + " rejected - already on the sheet at row " + (i + 1) + ".");
        return;
      }
    }
  }
  sh.insertRowsBefore(lastRow, 1);   // new row AT the last stock row; that row moves down to lastRow+1
  // Copy the formula pattern from the displaced row (PASTE_FORMULA carries
  // formulas only - the judged constants in B-F and friends stay out).
  // Copy A:AY (51 cols) so the 8-year hold lens formulas (T link, U hope,
  // V return, AL assumed growth, AW projection, W 3-checks, AY score) come across too.
  sh.getRange(lastRow + 1, 1, 1, 51).copyTo(sh.getRange(lastRow, 1, 1, 51),
    SpreadsheetApp.CopyPasteType.PASTE_FORMULA, false);
  // Set the new ticker in column A FIRST (fixed 2027-01-01): the old order ran
  // the clear loop before this line, so any error in the loop stranded a bare
  // formula-copy of the previous last row - that is how two stray NU copies
  // landed above the real NU row when AMPL was added on 2027-01-01.
  sh.getRange(lastRow, 1).setFormula(
    '=HYPERLINK("https://stockanalysis.com/stocks/' + ticker.toLowerCase() +
    '/transcripts/","' + ticker + '")');
  // Belt-and-braces: clear the judgment/input columns in case anything carried
  // over. NOT cleared: T/U/V/W/AL/AW/AY formulas (they read blank until the gate
  // passes and an EPS series exists, so a new row shows nothing there).
  // Each clear is wrapped so one bad column can never strand the row again.
  var clearCols = [2, 3, 4, 5, 6, 8, 16, 17, 18, 19, 24, 25, 27, 29, 31, 32, 33, 34, 35,
                   36, 37, 39, 40, 41, 42, 43, 44, 45, 46, 47, 48, 50];  // incl AX Lynch PASS
  for (var c = 0; c < clearCols.length; c++) {
    try { sh.getRange(lastRow, clearCols[c]).clearContent(); } catch (cerr) {}
  }
  // STACK AT THE BOTTOM (Caleb, 2027-01-01): the newest ticker belongs BELOW
  // the previous last row, like stacking another row onto the list - not in
  // its place. The insert above had to happen AT the last row so the dashboard
  // and conditional-format ranges stretch; now swap the two rows' contents so
  // the previous stock keeps its spot and the new ticker lands at the bottom.
  swapRows_(sh, lastRow, lastRow + 1, 51);
  restoreAddSlot_(sh, slotRow + 1, "");   // the insert pushed the slot down one row
  Logger.log("ADD TICKER: " + ticker + " promoted into the table at row " + (lastRow + 1) +
             " (bottom of the list) - the weekday sweep will complete its evaluation.");
}

function swapRows_(sh, r1, r2, ncols) {
  var f1 = sh.getRange(r1, 1, 1, ncols).getFormulas()[0];
  var v1 = sh.getRange(r1, 1, 1, ncols).getValues()[0];
  var f2 = sh.getRange(r2, 1, 1, ncols).getFormulas()[0];
  var v2 = sh.getRange(r2, 1, 1, ncols).getValues()[0];
  writeRow_(sh, r1, f2, v2);
  writeRow_(sh, r2, f1, v1);
}

function writeRow_(sh, r, formulas, values) {
  for (var c = 0; c < formulas.length; c++) {
    var cell = sh.getRange(r, c + 1);
    if (formulas[c]) cell.setFormula(formulas[c]); else cell.setValue(values[c]);
  }
}

function fgBand_(score, ratingTitle) {
  var bands = {
    "Extreme Fear":  { bg: "#8C1414", fg: "#FFFFFF" },
    "Fear":          { bg: "#D42E26", fg: "#FFFFFF" },
    "Neutral":       { bg: "#F2D940", fg: "#000000" },
    "Greed":         { bg: "#A6D98C", fg: "#000000" },
    "Extreme Greed": { bg: "#33A64D", fg: "#FFFFFF" }
  };
  if (bands.hasOwnProperty(ratingTitle)) return bands[ratingTitle];
  // Fall back to the score bands (0–24 / 25–44 / 45–55 / 56–74 / 75–100).
  if (score < 25) return bands["Extreme Fear"];
  if (score < 45) return bands["Fear"];
  if (score <= 55) return bands["Neutral"];
  if (score < 75) return bands["Greed"];
  return bands["Extreme Greed"];
}

// ---------------------------------------------------------------------------
// 2) SNDK SPLIT GUARD (sweep job 6 — one-time, self-guarding)
// SNDK's row was written pre-split on 2026-11-16; its 8-for-1 split begins
// split-adjusted trading Fri Nov 20, 2026. On the first run on/after that
// date: if AF does not yet carry a split-adjustment line, divide B–F, AD
// (EPS YR4) and AG (ATH) by 8 exactly once and append a dated line to AF
// recording it. If the line is already there, do nothing. (Column I is
// GOOGLEFINANCE-live and adjusts on its own; R, S, Z are ratios — unchanged.)
// The row is found by ticker in column A, never hardcoded.
// ---------------------------------------------------------------------------
function sndkSplitGuard_(ss) {
  var todayStr = Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd");
  if (todayStr < SPLIT_EPOCH) {
    Logger.log("SNDK guard: before " + SPLIT_EPOCH + " — nothing to do.");
    return;
  }
  var sh = ss.getSheetByName(TAB1);
  var n = lastStockRow_(sh) - FIRST_ROW + 1;
  var colA = sh.getRange(FIRST_ROW, 1, n, 1).getValues();
  var row = 0;
  for (var i = 0; i < colA.length; i++) {
    if (String(colA[i][0]).trim() === "SNDK") { row = FIRST_ROW + i; break; }
  }
  if (!row) { Logger.log("SNDK guard: no SNDK row found — skipped."); return; }

  var vals = sh.getRange(row, 1, 1, 35).getValues()[0];  // A..AI of the SNDK row
  var af = String(vals[32] || "");                        // AG = index 32
  if (/split/i.test(af) && /(adjust|8-for-1|8:1|divided by 8)/i.test(af)) {
    Logger.log("SNDK guard: AF already carries a split-adjustment line — nothing to do.");
    return;
  }
  function div8(v) { return (typeof v === "number") ? v / 8 : v; }  // blanks/formulas untouched
  sh.getRange(row, 2, 1, 5).setValues([[div8(vals[1]), div8(vals[2]), div8(vals[3]),
                                        div8(vals[4]), div8(vals[5])]]);   // B–F
  if (typeof vals[30] === "number") sh.getRange(row, 31).setValue(vals[30] / 8);  // AE
  if (typeof vals[33] === "number") sh.getRange(row, 34).setValue(vals[33] / 8);  // AH
  var line = "[" + todayStr + "] 8-for-1 split adjustment: Bear/Base/Median/Bull/FOMO, " +
             "EPS YR4 and ATH divided by 8 (split-adjusted trading began Fri Nov 20, 2026).";
  sh.getRange(row, 33).setValue(af ? af + "\n" + line : line);                  // AG
  Logger.log("SNDK guard: applied the 8-for-1 split adjustment on row " + row + ".");
}

// ---------------------------------------------------------------------------
// 3) RSI(30) REFRESH (sweep job 4)
// Column Y holds RSI with a 30-trading-day lookback, computed ONLY for
// flagged rows — every stock row whose STANDS OUT cell (column L) contains
// "★" or "⚠". Computed outside the sheet from ~1 year of daily closes (the
// Yahoo Finance chart API), Wilder smoothing, rounded to a whole number —
// GOOGLEFINANCE history throttles to #N/A inside this workbook, so it is
// never used for this. Y is cleared on any stock row no longer flagged; a
// flagged row whose fetch fails keeps its previous Y (the sweep's behavior).
// Column Z is a live formula — never written. RSI is a timing layer only.
// ---------------------------------------------------------------------------
function updateRsi_(ss) {
  var sh = ss.getSheetByName(TAB1);
  var n = lastStockRow_(sh) - FIRST_ROW + 1;
  var vals = sh.getRange(FIRST_ROW, 1, n, 25).getValues();  // A..Y
  var out = [];
  var jobs = [];
  for (var i = 0; i < n; i++) {
    var tk = String(vals[i][0] || "").trim();
    var L = String(vals[i][11] || "");                       // L = index 11
    var oldX = vals[i][24];                                  // Y = index 24
    var flagged = !!tk && (L.indexOf("★") !== -1 || L.indexOf("⚠") !== -1);
    if (flagged) {
      out.push([oldX === null ? "" : oldX]);  // placeholder: kept if the fetch fails
      jobs.push({ i: i, tk: tk, sym: rsiSymbol_(tk), oldX: oldX });
    } else {
      out.push([""]);                          // not flagged — clear X
    }
  }
  if (jobs.length) {
    var reqs = [];
    for (var j = 0; j < jobs.length; j++) {
      reqs.push({
        url: "https://query1.finance.yahoo.com/v8/finance/chart/" +
             encodeURIComponent(jobs[j].sym) + "?range=1y&interval=1d",
        headers: { "User-Agent": UA },
        muteHttpExceptions: true
      });
    }
    var resps = UrlFetchApp.fetchAll(reqs);
    for (var k = 0; k < jobs.length; k++) {
      var v = null;
      try {
        if (resps[k].getResponseCode() === 200) {
          var d = JSON.parse(resps[k].getContentText());
          var q = d.chart.result[0].indicators.quote[0].close || [];
          var closes = [];
          for (var c = 0; c < q.length; c++) {
            if (q[c] !== null && q[c] !== undefined) closes.push(q[c]);
          }
          v = rsiWilder_(closes, 30);
        }
      } catch (e) { v = null; }
      if (v !== null) {
        out[jobs[k].i] = [v];
        Logger.log("RSI: " + jobs[k].tk + " -> " + v);
      } else {
        Logger.log("RSI: " + jobs[k].tk + " — fetch/compute failed, kept old X (" +
                   (jobs[k].oldX === "" || jobs[k].oldX === null ? "blank" : jobs[k].oldX) + ").");
      }
    }
  }
  sh.getRange(FIRST_ROW, 25, n, 1).setValues(out);  // the whole Y block in one write
}

// RSI symbol: the explicit map first, else the leading ticker-shaped token —
// exactly the sweep's lookup order.
function rsiSymbol_(tk) {
  if (Object.prototype.hasOwnProperty.call(YMAP, tk)) return YMAP[tk];
  var m = tk.match(/^[A-Za-z0-9.:]+/);
  return m ? m[0] : tk;
}

// Wilder-smoothed RSI. Seed = simple average of the first `period` gains and
// losses; every later change folds in as (avg*(period-1) + current)/period.
// Returns a whole number, or null when there is not enough history.
function rsiWilder_(closes, period) {
  if (!closes || closes.length < period + 1) return null;
  var gains = [], losses = [];
  for (var i = 1; i < closes.length; i++) {
    var d = closes[i] - closes[i - 1];
    gains.push(d > 0 ? d : 0);
    losses.push(d < 0 ? -d : 0);
  }
  var ag = 0, al = 0;
  for (var i = 0; i < period; i++) { ag += gains[i]; al += losses[i]; }
  ag /= period; al /= period;
  for (var i = period; i < gains.length; i++) {
    ag = (ag * (period - 1) + gains[i]) / period;
    al = (al * (period - 1) + losses[i]) / period;
  }
  if (al === 0) return 100;
  return Math.round(100 - 100 / (1 + ag / al));
}

// ---------------------------------------------------------------------------
// 4) ALL-TIME HIGH (AG) + % OFF ATH (AH) (sweep job 11)
// AG = the highest daily CLOSE ever (split-adjusted, as Yahoo reports it);
// AH = live price G / AG − 1, written as a decimal (0 = at its high).
// History is pulled in bounded windows of 5 years or less and the max is
// taken across all windows — a single range=max pull silently downsamples
// long histories and understates old highs (that is how AMD's high was once
// understated). Every stock row is refreshed each run; a row whose history
// cannot be fetched is left blank. Fetches are batched with fetchAll; if a
// run ever runs past ~5 minutes (Apps Script caps an execution at 6), the
// remaining rows keep their existing AG/AH instead of being wiped, and the
// next run picks them up.
// ---------------------------------------------------------------------------
function updateAth_(ss) {
  var sh = ss.getSheetByName(TAB1);
  var n = lastStockRow_(sh) - FIRST_ROW + 1;
  var vals = sh.getRange(FIRST_ROW, 1, n, 35).getValues();  // A..AI
  var windows = [];
  var starts = [1995, 2000, 2005, 2010, 2015, 2020];
  for (var w = 0; w < starts.length; w++) {
    windows.push([Date.UTC(starts[w], 0, 1) / 1000, Date.UTC(starts[w] + 5, 0, 1) / 1000]);
  }
  windows.push([Date.UTC(2025, 0, 1) / 1000, Date.UTC(2027, 0, 1) / 1000]);

  var tickers = [], prices = [], syms = [];
  for (var i = 0; i < n; i++) {
    var tk = String(vals[i][0] || "").trim();
    tickers.push(tk);
    prices.push(parseNum_(vals[i][6]));                      // G = index 6
    syms.push(tk ? athSymbol_(tk) : "");
  }

  var best = [], attempted = [];
  for (var i = 0; i < n; i++) { best.push(null); attempted.push(false); }
  var startMs = Date.now();
  var BATCH = 20;                                            // tickers per fetchAll round
  for (var b = 0; b < n; b += BATCH) {
    if (Date.now() - startMs > 300000) {
      Logger.log("ATH: 5-minute guard hit — rows from " + (FIRST_ROW + b) +
                 " down keep their existing AG/AH this run.");
      break;
    }
    var reqs = [], owner = [];
    for (var i = b; i < Math.min(b + BATCH, n); i++) {
      if (!tickers[i]) continue;
      attempted[i] = true;
      for (var wi = 0; wi < windows.length; wi++) {
        reqs.push({
          url: "https://query1.finance.yahoo.com/v8/finance/chart/" +
               encodeURIComponent(syms[i]) + "?period1=" + windows[wi][0] +
               "&period2=" + windows[wi][1] + "&interval=1d",
          headers: { "User-Agent": UA },
          muteHttpExceptions: true
        });
        owner.push(i);
      }
    }
    if (!reqs.length) continue;
    var resps = UrlFetchApp.fetchAll(reqs);
    for (var k = 0; k < resps.length; k++) {
      try {
        if (resps[k].getResponseCode() !== 200) continue;
        var d = JSON.parse(resps[k].getContentText());
        var res = d.chart && d.chart.result;
        if (!res || !res[0]) continue;
        var closes = res[0].indicators.quote[0].close || [];
        for (var j = 0; j < closes.length; j++) {
          var c = closes[j];
          if (c !== null && c !== undefined &&
              (best[owner[k]] === null || c > best[owner[k]])) {
            best[owner[k]] = c;
          }
        }
      } catch (e) { /* one window failed — the others still count, like the sweep */ }
    }
  }

  var out = [];
  for (var i = 0; i < n; i++) {
    if (!attempted[i] && (vals[i][35] !== "" || vals[i][35] !== "")) {
      out.push([vals[i][35], vals[i][35]]);                  // not attempted — keep existing
    } else if (best[i] === null) {
      out.push(["", ""]);                                    // history could not be fetched
    } else {
      var ath = Math.round(best[i] * 100) / 100;
      var pct = (prices[i] !== null && prices[i] !== 0)
        ? Math.round((prices[i] / best[i] - 1) * 10000) / 10000
        : "";
      out.push([ath, pct]);
    }
  }
  sh.getRange(FIRST_ROW, 34, n, 2).setValues(out);           // AH:AI in one write
  Logger.log("ATH: refreshed AH/AI for rows " + FIRST_ROW + "–" + LAST_ROW + ".");
}

// ATH symbol: the explicit map first, else the text before any "/" —
// the sweep's ATH lookup (its RSI lookup differs slightly; both are mirrored).
function athSymbol_(tk) {
  if (Object.prototype.hasOwnProperty.call(YMAP, tk)) return YMAP[tk];
  return tk.split("/")[0].trim();
}

// ---------------------------------------------------------------------------
// 5) HOLDINGS PRICE LOG (sweep job 10 — DASHBOARD, feeds the TREND sparklines)
// One row per trading day: date (YYYY-MM-DD) in column I, the seven holdings'
// closes in J–P in the fixed order AMZN, AMD, CELH, NFLX, SOFI, ELF, HNST
// (headers at row 87, data from row 88). The prices showing on the main tab
// at the morning run are the PREVIOUS trading day's closes, so the new row
// is dated with that trading day. Never edit or reorder earlier rows, never
// duplicate a date, and never write anything else into dashboard columns
// I–P (row 85 holds the Fear & Greed score helper — a formula — leave it).
// ---------------------------------------------------------------------------
function appendHoldingsLog_(ss) {
  var dash = ss.getSheetByName(DASH);
  var numRows = HOLD_LOG_LAST - HOLD_LOG_FIRST + 1;
  var colI = dash.getRange(HOLD_LOG_FIRST, 9, numRows, 1).getValues();  // column I
  var lastRow = 0, lastDate = "";
  for (var i = 0; i < colI.length; i++) {
    var d = cellDateStr_(colI[i][0]);
    if (d) { lastRow = HOLD_LOG_FIRST + i; lastDate = d; }
  }

  var prevDay = previousTradingDay_();
  if (!prevDay) {
    Logger.log("Holdings log: could not determine the previous trading day — skipped.");
    return;
  }
  if (lastDate && prevDay <= lastDate) {
    Logger.log("Holdings log: already logged through " + lastDate +
               " (previous trading day " + prevDay + ") — nothing to append.");
    return;
  }

  // Each holding's live price from the main tab's column G, matched by ticker.
  var sh = ss.getSheetByName(TAB1);
  var n = lastStockRow_(sh) - FIRST_ROW + 1;
  var vals = sh.getRange(FIRST_ROW, 1, n, 7).getValues();  // A..G
  var priceByTicker = {};
  for (var i = 0; i < n; i++) {
    var tk = String(vals[i][0] || "").trim();
    if (tk) priceByTicker[tk] = vals[i][6];
  }
  var p = prevDay.split("-");
  var rowVals = [new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2]))];
  for (var h = 0; h < HOLDINGS.length; h++) {
    var px = priceByTicker[HOLDINGS[h]];
    if (typeof px === "number") {
      rowVals.push(px);
    } else {
      rowVals.push("");
      Logger.log("Holdings log: no live price found for " + HOLDINGS[h] + " — wrote blank.");
    }
  }
  var target = lastRow ? lastRow + 1 : HOLD_LOG_FIRST;
  dash.getRange(target, 9, 1, 8).setValues([rowVals]);  // I..P
  Logger.log("Holdings log: appended row " + target + " dated " + prevDay + ".");
  if (target >= 405) {
    Logger.log("Holdings log: WARNING — last log row at " + target +
               "; the sparkline ranges will need extending soon.");
  }
}

// The previous trading day, read off the S&P 500's own daily bars (Yahoo
// ^GSPC): the latest bar dated before today (Eastern). This skips weekends
// AND market holidays on its own. If the fetch fails, fall back to the
// previous weekday (Mon–Fri) — right except when that day was a holiday.
function previousTradingDay_() {
  var todayStr = Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd");
  try {
    var resp = UrlFetchApp.fetch(
      "https://query1.finance.yahoo.com/v8/finance/chart/%5EGSPC?range=5d&interval=1d",
      { headers: { "User-Agent": UA }, muteHttpExceptions: true });
    if (resp.getResponseCode() === 200) {
      var d = JSON.parse(resp.getContentText());
      var tsArr = (d.chart.result[0].timestamp) || [];
      var best = "";
      for (var i = 0; i < tsArr.length; i++) {
        var ds = Utilities.formatDate(new Date(tsArr[i] * 1000), TZ, "yyyy-MM-dd");
        if (ds < todayStr && ds > best) best = ds;
      }
      if (best) return best;
    }
  } catch (e) {
    Logger.log("previousTradingDay_: ^GSPC fetch failed (" + e + ") — weekday fallback.");
  }
  var dt = new Date();
  do { dt.setDate(dt.getDate() - 1); } while (dt.getDay() === 0 || dt.getDay() === 6);
  return Utilities.formatDate(dt, TZ, "yyyy-MM-dd");
}


// ---------------------------------------------------------------------------
// 6) EPS SERIES REFRESH — 8-YEAR HOLD LENS (columns AL:AU, hidden inputs)
// Caleb's rule: this sheet should not be run on anybody. The EPS history
// behind the 8-year lens now refreshes itself from the official source:
// SEC EDGAR's XBRL company-concept API (EarningsPerShareDiluted).
//
// Which rows: AI = "PASS" (gate passed), plus any row already carrying an
// EPS series in AL:AU (so a loaded-but-not-yet-passed row stays current).
// What it writes: the newest 10 fiscal years of annual diluted EPS into
// AL:AU, oldest first, and the AL1:AU1 year headers when every refreshed
// row shares the same latest fiscal year. T (EPS history link), U (HIST
// GROWTH (HOPE)), AK, AV and V are formulas and update themselves.
// What it never does: touch the gate (AI) or exit multiple (AJ) — those are
// judgment. A failed fetch, an unknown ticker, or fewer than 10 clean
// annual values leaves the existing series exactly as it was.
//
// Fiscal years are labeled by the PERIOD END year (the year the fiscal year
// ended in), never the filing's "fy" field — a 10-K carries two comparative
// prior years whose fy field names the filing year, not their own.
// Split note: EDGAR values are as reported in each filing; comparative
// years in the newest 10-K are split-adjusted by the company, but very old
// values pulled from old filings may not be after a later split. If a
// series ever shows a sudden ~2x/3x/10x step with no business reason,
// suspect a split and check before trusting the growth percent.
// ---------------------------------------------------------------------------
var SEC_UA = "Gibbs Capital sheet automation cdg.solutions.mi@gmail.com";

function refreshEpsSeriesMenu() {
  refreshEpsSeries_(SpreadsheetApp.getActiveSpreadsheet());
  try { SpreadsheetApp.getUi().alert("EPS series refresh done — see the execution log for details."); }
  catch (e) { /* log-only context */ }
}

function refreshEpsSeries_(ss) {
  var sh = ss.getSheetByName(TAB1);
  var n = lastStockRow_(sh) - FIRST_ROW + 1;
  var vals = sh.getRange(FIRST_ROW, 1, n, 49).getValues();  // A..AW
  var targets = [];
  for (var i = 0; i < n; i++) {
    var tk = String(vals[i][0] || "").trim();
    if (!tk) continue;
    var gate = String(vals[i][35] || "").trim().toUpperCase();  // AJ = index 35
    var seriesCount = 0;
    for (var c = 38; c <= 47; c++) if (typeof vals[i][c] === "number") seriesCount++;  // AL:AU
    if (gate === "PASS" || seriesCount > 0) {
      targets.push({ row: FIRST_ROW + i, tk: tk, secTk: secTicker_(tk) });
    }
  }
  if (!targets.length) { Logger.log("EPS refresh: no gated/loaded rows — nothing to do."); return; }

  var cikByTicker = secCikMap_();
  var latestYears = [];
  for (var t = 0; t < targets.length; t++) {
    var tg = targets[t];
    try {
      if (!tg.secTk) { Logger.log("EPS refresh: " + tg.tk + " — no SEC ticker mapping, left untouched."); continue; }
      var cik = cikByTicker[tg.secTk];
      if (!cik) { Logger.log("EPS refresh: " + tg.tk + " (" + tg.secTk + ") not in SEC ticker list, left untouched."); continue; }
      var series = secAnnualEps_(cik);   // [{year, val}, ...] newest 10, oldest first; null on failure
      var src = "SEC EDGAR";
      if (!series) { series = cmcAnnualEps_(tg.secTk); src = "companiesmarketcap (SEC blocked)"; }
      if (!series) { Logger.log("EPS refresh: " + tg.tk + " — no clean 10-year annual EPS from EDGAR or fallback, left untouched."); continue; }
      var out = [];
      for (var k = 0; k < series.length; k++) out.push(series[k].val);
      sh.getRange(tg.row, 39, 1, 10).setValues([out]);  // AL:AU
      latestYears.push(series[series.length - 1].year);
      Logger.log("EPS refresh: " + tg.tk + " row " + tg.row + " — EPS " +
                 series[0].year + "–" + series[series.length - 1].year + " = " + out.join(", ") + " [" + src + "]");
    } catch (e) {
      Logger.log("EPS refresh: " + tg.tk + " FAILED (" + e + ") — existing series left untouched.");
    }
    Utilities.sleep(150);  // stay well inside SEC fair-access limits
  }

  // Year headers: only when every refreshed row ends in the same fiscal year,
  // so the labels can never lie about a mixed set.
  if (latestYears.length) {
    var y = latestYears[0], same = true;
    for (var j = 1; j < latestYears.length; j++) if (latestYears[j] !== y) same = false;
    if (same) {
      var heads = [];
      for (var h = 9; h >= 0; h--) heads.push("EPS " + (y - h));
      sh.getRange(1, 39, 1, 10).setValues([heads]);  // AL1:AU1
      Logger.log("EPS refresh: headers set to EPS " + (y - 9) + " … EPS " + y + ".");
    } else {
      Logger.log("EPS refresh: refreshed rows end in different fiscal years (" +
                 latestYears.join(", ") + ") — year headers left as-is.");
    }
  }
}

// Sheet ticker -> SEC ticker. Foreign listings (TSE:...) have no EDGAR EPS
// and return "" so their series is never overwritten with a wrong company.
function secTicker_(tk) {
  if (tk.indexOf(":") !== -1) return "";
  var clean = tk.split("/")[0].trim().toUpperCase();   // "FINV/ 🇨🇳" -> "FINV"
  if (clean === "BRK.B") return "BRK-B";               // SEC writes class shares with a dash
  if (clean === "NIKE") return "NKE";
  return /^[A-Z][A-Z0-9.\-]{0,9}$/.test(clean) ? clean : "";
}

// Ticker -> CIK from SEC's official mapping file (one fetch per run).
// Fallback (added 2026-12-15 after the first live run): SEC answered the
// company_tickers.json fetch from Apps Script with HTTP 403, which killed
// the whole EPS refresh before any row was touched. So a failed mapping
// fetch no longer throws — it falls back to the embedded CIKs below for
// every row that currently carries the 8-year gate or a loaded EPS series
// (verified against SEC's mapping file 2026-12-15). Any other ticker is
// simply left untouched that run, exactly as a missing mapping already was.
// When a new row earns the gate, add its ticker/CIK here if SEC is still
// refusing the mapping fetch; the per-company EDGAR data fetch below is a
// different SEC host (data.sec.gov) and is unaffected by this fallback.
var SEC_CIK_FALLBACK_ = {
  "PGR": 80661, "CB": 896159, "COST": 909832, "MSFT": 789019,
  "MA": 1141391, "V": 1403161, "AXP": 4962, "CPRT": 900075,
  "CTAS": 723254, "ADP": 8670, "MCO": 1059556, "HD": 354950,
  "WM": 823768, "GOOGL": 1652044, "UNH": 731766
};

function secCikMap_() {
  var resp = UrlFetchApp.fetch("https://www.sec.gov/files/company_tickers.json", {
    headers: { "User-Agent": SEC_UA }, muteHttpExceptions: true
  });
  if (resp.getResponseCode() !== 200) {
    Logger.log("EPS refresh: SEC company_tickers.json returned HTTP " +
               resp.getResponseCode() + " — using embedded CIK fallback for gated/loaded rows.");
    return SEC_CIK_FALLBACK_;
  }
  var data = JSON.parse(resp.getContentText());
  var map = {};
  for (var key in data) {
    if (data.hasOwnProperty(key)) map[String(data[key].ticker).toUpperCase()] = data[key].cik_str;
  }
  return map;
}

// Newest 10 fiscal years of annual diluted EPS for one CIK, oldest first,
// or null when EDGAR cannot give a clean 10. Annual = 10-K/10-K/A (20-F for
// foreign filers), full-year period (300–400 days), fp FY; when the same
// fiscal year appears in several filings the latest-filed value wins
// (restatements and split-adjusted comparatives supersede older prints).
function secAnnualEps_(cik) {
  var cik10 = ("0000000000" + cik).slice(-10);
  var resp = UrlFetchApp.fetch(
    "https://data.sec.gov/api/xbrl/companyconcept/CIK" + cik10 +
    "/us-gaap/EarningsPerShareDiluted.json",
    { headers: { "User-Agent": SEC_UA }, muteHttpExceptions: true });
  if (resp.getResponseCode() !== 200) {
    Logger.log("EPS refresh: EDGAR concept fetch HTTP " + resp.getResponseCode() + " for CIK " + cik10);
    return null;
  }
  var units = JSON.parse(resp.getContentText()).units || {};
  var rows = units["USD/shares"] || [];
  var byYear = {};
  for (var i = 0; i < rows.length; i++) {
    var x = rows[i];
    if (x.form !== "10-K" && x.form !== "10-K/A" && x.form !== "20-F") continue;
    if (x.fp !== "FY" || !x.start || !x.end || typeof x.val !== "number") continue;
    var dur = (new Date(x.end) - new Date(x.start)) / 86400000;
    if (dur < 300 || dur > 400) continue;              // full fiscal year only
    var year = Number(String(x.end).slice(0, 4));      // period-end year labels the fiscal year
    if (!byYear[year] || String(x.filed) > String(byYear[year].filed)) {
      byYear[year] = { year: year, val: x.val, filed: x.filed };
    }
  }
  var years = Object.keys(byYear).map(Number).sort(function (a, b) { return a - b; });
  if (years.length < 10) return null;
  var last10 = years.slice(-10);
  for (var j = 1; j < last10.length; j++) {
    if (last10[j] !== last10[j - 1] + 1) return null;  // gap year — do not fake a series
  }
  var out = [];
  for (var k = 0; k < last10.length; k++) out.push(byYear[last10[k]]);
  return out;
}


// Fallback EPS source (added 2026-12-15): SEC returns HTTP 403 to Apps
// Script on both sec.gov and data.sec.gov (Google IP block, verified live
// 2026-12-15), so when EDGAR fails this reads the annual EPS table from
// companiesmarketcap.com (free, no key). Values track SEC diluted EPS
// closely but not to the cent (PGR 2025: $19.29 there vs $19.23 SEC);
// fiscal years are labeled by period-end year, TTM row ignored, and a
// series is only used when 10 consecutive years parse cleanly — gaps
// (e.g. COST, CB) leave the existing series untouched. Slug map covers
// the gated/loaded rows; add a slug when a new row earns the gate.
var CMC_EPS_SLUG_ = {
  "PGR": "progressive", "CB": "chubb", "COST": "costco", "MSFT": "microsoft",
  "MA": "mastercard", "V": "visa", "AXP": "american-express", "CPRT": "copart",
  "CTAS": "cintas", "ADP": "automatic-data-processing", "MCO": "moodys",
  "HD": "home-depot", "WM": "waste-management", "GOOGL": "alphabet-google",
  "UNH": "united-health"
};
function cmcAnnualEps_(ticker) {
  var slug = CMC_EPS_SLUG_[ticker];
  if (!slug) return null;
  var resp = UrlFetchApp.fetch("https://companiesmarketcap.com/" + slug + "/eps/", {
    headers: { "User-Agent": UA }, muteHttpExceptions: true
  });
  if (resp.getResponseCode() !== 200) {
    Logger.log("EPS refresh: companiesmarketcap HTTP " + resp.getResponseCode() + " for " + ticker);
    return null;
  }
  var html = resp.getContentText();
  var byYear = {};
  var re = /<td[^>]*>\s*(20\d\d)\s*<\/td>\s*<td[^>]*>\s*(-?\$[\d,]+(?:\.\d+)?)\s*<\/td>/g;
  var m;
  while ((m = re.exec(html)) !== null) {
    byYear[Number(m[1])] = parseFloat(m[2].replace(/[$,]/g, ""));
  }
  var years = Object.keys(byYear).map(Number).sort(function (a, b) { return a - b; });
  if (years.length < 10) return null;
  var last10 = years.slice(-10);
  for (var j = 1; j < last10.length; j++) {
    if (last10[j] !== last10[j - 1] + 1) return null;
  }
  var out = [];
  for (var k = 0; k < last10.length; k++) out.push({ year: last10[k], val: byYear[last10[k]] });
  return out;
}

// ---------------------------------------------------------------------------
// 7) CLEAN BUY GATES (columns AZ:BF) — the peak-earnings trap sniffer
// Designed with Caleb 2026-12-28, off the PGR worked example: PGR printed a
// trailing P/E of 11.6 that looked cheap, but the market expected EPS to fall
// from $19.85 to ~$15.62 — the "cheap" price was full price for shrinking
// earnings. Think of the five gates as stops on a jig: every stock slides
// through the same five stops, in the same order, and a part that fails a
// stop never gets to skip ahead and call itself a buy.
//
//   GATE 1 — TRAP FLAG.  TrapRatio = Forward P/E / Trailing P/E.
//     Over 1.00 means earnings are expected to SHRINK, so the trailing
//     cheapness is fake. (Both P/Es divide the same live price, so the
//     ratio is just TTM EPS / Forward EPS — the price cancels out.)
//   GATE 2 — VALUATION EPS.  ValEPS = MIN(TTM EPS, Forward EPS).
//     Always value the stock on the LOWER earnings number — the one it has
//     already earned or the smaller one it is expected to earn, never the
//     bigger one. This is Jeremy's rule in formula form: never pay today
//     for earnings not yet earned.
//   GATE 3 — MULTIPLE CAP.  g = Forward EPS / TTM EPS − 1 (the expected
//     earnings growth). If g ≤ 0 the multiple caps at 12 — quality earns
//     the top of the cap, never a pass above it. If g > 0 the cap is
//     MIN(the sheet's fair multiple (S), 100×g + 8), so the multiple a
//     grower may carry rises with its growth and no faster.
//   GATE 4 — FAIR VALUE + MARGIN.  FairValue = ValEPS × CapMultiple, and
//     CleanBuyPrice = FairValue × 0.90 — a built-in 10% margin of safety.
//   GATE 5 — VERDICT (column BF).  "CLEAN BUY" only when Gate 1 passes
//     (TrapRatio ≤ 1.00) AND the live price is at or under CleanBuyPrice.
//     Otherwise: "TRAP" (Gate 1 failed), "OVER FAIR" (price above gate
//     fair value), or "WATCH" (between CleanBuyPrice and FairValue).
//
// Inputs, all read fresh from the sheet on every run — nothing is cached in
// this script, so when the post-earnings full recalculation refreshes EPS,
// levels and the forward EPS input, the next sweep's gate pass re-derives
// everything from the new numbers. That is what "plugged into the existing
// recalculation" means here: the gates are a downstream reader, not a fork.
//   G  LIVE PRICE        (live GOOGLEFINANCE)
//   I  EPS (TTM, LIVE)   (live GOOGLEFINANCE)
//   S  EXIT P/E ASSUMP.  (the sheet's own fair multiple for the stock)
//   AZ FWD EPS           (INPUT — next fiscal year's consensus EPS. The
//                         sheet never carried this before and GOOGLEFINANCE
//                         has no forward EPS, so the script READS it and
//                         never invents it. The post-earnings recalculation
//                         keeps it current from the stockanalysis.com
//                         forecast page — the same house source as the
//                         transcript links in column T. A row with no FWD
//                         EPS gets the verdict "NO FWD EPS" and no numbers:
//                         a missing input is shown, never papered over.)
//
// Rows the gates leave blank on purpose: no ticker, no live price, or TTM
// EPS at/below zero — a company that has not earned a profit yet is outside
// this lens entirely (the sheet's orange-rule names live by other rules).
// A row whose fair multiple (S) is missing gets "NO EXIT P/E".
// The gates write ONLY BA:BF. Column Q (the judged trap check), the B–F
// levels, the grade (H) and every other judged column stay human, exactly
// as before. New tickers promoted by the ADD TICKER slot pick up gate
// values on the next sweep on their own — the outputs live past column AY,
// outside the A:AY formula pattern the promotion copies.
// ---------------------------------------------------------------------------
var CB_FWD_COL = 52;        // AZ — FWD EPS (input, never written by the script)
var CB_OUT_FIRST = 53;      // BA — first script-written gate column
var CB_HEADERS = ["FWD EPS", "TRAP RATIO", "VAL EPS", "CAP MULT",
                  "GATE FAIR VALUE", "CLEAN BUY PRICE", "CLEAN BUY"];

function cleanBuyGatesMenu() {
  cleanBuyGates_(SpreadsheetApp.getActiveSpreadsheet());
  try { SpreadsheetApp.getUi().alert("Clean Buy gates recalculated — see the execution log for the verdict counts."); }
  catch (e) { /* log-only context */ }
}

function cleanBuyGates_(ss) {
  var sh = ss.getSheetByName(TAB1);

  // Column headers: written once, only if the block is not set up yet —
  // the same self-guarding pattern as the SNDK split guard. After that the
  // headers are Caleb's sheet furniture and are never rewritten.
  if (!String(sh.getRange(1, CB_FWD_COL).getValue() || "").trim()) {
    sh.getRange(1, CB_FWD_COL, 1, CB_HEADERS.length).setValues([CB_HEADERS]);
    Logger.log("Clean Buy gates: wrote the AZ:BF headers (first run).");
  }

  var n = lastStockRow_(sh) - FIRST_ROW + 1;
  var vals = sh.getRange(FIRST_ROW, 1, n, 58).getValues();   // A..BF
  var out = [];
  var counts = { clean: 0, trap: 0, over: 0, watch: 0, noFwd: 0, noMult: 0, blank: 0 };
  for (var i = 0; i < n; i++) {
    var tk = String(vals[i][0] || "").trim();                // A
    var price = parseNum_(vals[i][6]);                       // G  = index 6
    var ttmEps = parseNum_(vals[i][8]);                      // I  = index 8
    var fairMult = parseNum_(vals[i][18]);                   // S  = index 18
    var fwdEps = parseNum_(vals[i][CB_FWD_COL - 1]);         // AZ = index 51
    var row = ["", "", "", "", "", ""];                      // BA..BF

    if (!tk || price === null || ttmEps === null || ttmEps <= 0) {
      counts.blank++;                                        // outside this lens — leave blank
    } else if (fwdEps === null || fwdEps <= 0) {
      row[5] = "NO FWD EPS";                                 // the missing input, named
      counts.noFwd++;
    } else if (fairMult === null || fairMult <= 0) {
      row[5] = "NO EXIT P/E";
      counts.noMult++;
    } else {
      // Gate 1 — trap flag. Forward P/E and trailing P/E off the same price.
      var trailingPE = price / ttmEps;
      var forwardPE = price / fwdEps;
      var trapRatio = forwardPE / trailingPE;
      // Gate 2 — valuation EPS: the lower of the two earnings numbers.
      var valEps = Math.min(ttmEps, fwdEps);
      // Gate 3 — multiple cap. No growth coming → 12, hard stop. Growing →
      // the sheet's fair multiple, but never more than growth justifies.
      var g = fwdEps / ttmEps - 1;
      var capMult = (g <= 0) ? 12 : Math.min(fairMult, 100 * g + 8);
      // Gate 4 — fair value, then the clean-buy line 10% under it.
      var fairValue = valEps * capMult;
      var cleanBuyPrice = fairValue * 0.90;
      // Gate 5 — verdict. Gate 1's label wins: a trapped stock is called a
      // trap even when it is also over fair value (PGR was both).
      var verdict;
      if (trapRatio > 1) { verdict = "TRAP"; counts.trap++; }
      else if (price <= cleanBuyPrice) { verdict = "CLEAN BUY"; counts.clean++; }
      else if (price > fairValue) { verdict = "OVER FAIR"; counts.over++; }
      else { verdict = "WATCH"; counts.watch++; }

      row = [Math.round(trapRatio * 100) / 100,
             Math.round(valEps * 10000) / 10000,
             Math.round(capMult * 100) / 100,
             Math.round(fairValue * 100) / 100,
             Math.round(cleanBuyPrice * 100) / 100,
             verdict];
    }
    out.push(row);
  }
  sh.getRange(FIRST_ROW, CB_OUT_FIRST, n, 6).setValues(out);  // BA:BF in one write
  Logger.log("Clean Buy gates: " + counts.clean + " CLEAN BUY, " + counts.trap +
             " TRAP, " + counts.over + " OVER FAIR, " + counts.watch + " WATCH, " +
             counts.noFwd + " NO FWD EPS, " + counts.noMult + " NO EXIT P/E, " +
             counts.blank + " blank (no positive TTM EPS / no price).");
}

// ---------------------------------------------------------------------------
// 8) RISK/REWARD RANKING (columns BG:BL) — Jeremy's cases, scored
// Designed with Caleb 2026-12-28, as the layer that sits ON TOP of the
// Clean Buy gates: the gates decide which names are allowed to be buys at
// all; this layer ranks the survivors by how much you stand to make for
// each dollar you stand to lose — Jeremy's Bear/Base/Bull case method,
// turned into arithmetic. Think of it as weighing a part before you quote
// the job: the downside is what the job can cost you, the upside is what
// it pays, and you only reach for the jobs where the pay dwarfs the cost.
//
//   STEP 0 — GATE-ADJUSTED LEVELS FIRST (the PGR lesson). If the row's
//     gate verdict (BF) is TRAP, the sheet's Bear/Base/Bull levels were
//     built on peak or trailing earnings and must NOT feed the score.
//     The bear is rebuilt from the gate's own numbers — gate bear =
//     ValEPS (BB) × 12, Gate 3's no-growth cap — the row's verdict reads
//     "TRAP — levels untrusted", and the only number still shown is the
//     downside measured against that honest bear. Every other row uses
//     its sheet levels exactly as judged; this layer never edits a level.
//   DOWNSIDE % (BG) = Price / Bear_adj − 1. Negative means the price sits
//     BELOW the bear case — the market is offering the stock for less
//     than the bad-outcome value, the first thing Jeremy looks for.
//   UPSIDE % (BH) = Base / Price − 1. (Bull / Price − 1 is the stretch
//     version; it is not carried as its own column — the bull case feeds
//     the EV below instead.)
//   R/R RATIO (BI) = (Base − Price) / (Price − Bear_adj) — dollars of
//     upside per dollar of downside. When Price ≤ Bear_adj there is no
//     downside in the cases (the bad case still pays), so BI shows "—",
//     the verdict carries the flag "(BELOW BEAR)", and the ladder treats
//     the risk test as passed. A below-bear score is only real if the
//     bear itself is trusted — which is exactly why Step 0 exists.
//   EV PRICE (BJ) = 0.25 × Bear_adj + 0.50 × Base + 0.25 × Bull — the
//     probability-weighted middle of the three cases, base case carrying
//     half the weight. EV RETURN/YR (BK) = (EV Price / Price)^(1/4) − 1:
//     the levels are TODAY'S cases (multiples of current EPS — the 4-year
//     projection lives in its own columns, N/O), so the 1/4 exponent
//     annualizes the climb from today's price to that expected value
//     over the sheet's standard 4-year lens.
//   OPPORTUNITY (BL) — "TOP OPPORTUNITY" when the gates pass (BF is
//     CLEAN BUY or WATCH) AND R/R ≥ 3 AND the sheet's 4-YR RETURN/YR
//     (column O) ≥ 20%. "STRONG" when the gates pass AND R/R ≥ 2 AND
//     column O ≥ 15%. EV Return/Yr (BK) is displayed, not a gate —
//     it blends today's cases, so a 20% EV bar double-counts the
//     conservatism (Caleb's calibration call, 2026-12-28). Otherwise
//     "—". TRAP rows always read "TRAP — levels untrusted", whatever
//     their ratio would have said. The top of this ranking is what feeds
//     deeper research — the formulas narrow the field; they do not make
//     the final call (see the Tier-2 checklist in risk-reward-formulas.md).
//
// Inputs, read fresh every run, nothing cached: G (live price), B/C/E
// (Bear/Base/Bull), BB (gate ValEPS) and BF (gate verdict). This step
// runs AFTER cleanBuyGates_ in the sweep so BF is fresh; run from the
// menu on its own, it scores off whatever gate verdicts the sheet
// currently holds. It writes ONLY BG:BL. Rows left blank on purpose: no
// ticker, no live price, or (for non-TRAP rows) missing levels — a score
// with a hole in it is worse than no score. A TRAP row whose ValEPS is
// somehow missing still gets the TRAP verdict, just no downside number.
// ---------------------------------------------------------------------------
var RR_OUT_FIRST = 59;      // BG — first Risk/Reward column
var RR_HEADERS = ["DOWNSIDE %", "UPSIDE BASE %", "R/R RATIO",
                  "EV PRICE", "EV RETURN/YR", "OPPORTUNITY"];

function riskRewardMenu() {
  riskReward_(SpreadsheetApp.getActiveSpreadsheet());
  try { SpreadsheetApp.getUi().alert("Risk/Reward ranking recalculated — see the execution log for the verdict counts."); }
  catch (e) { /* log-only context */ }
}

function riskReward_(ss) {
  var sh = ss.getSheetByName(TAB1);

  // Column headers: written once, only if the block is not set up yet —
  // the same self-guarding pattern as the AZ:BF block.
  if (!String(sh.getRange(1, RR_OUT_FIRST).getValue() || "").trim()) {
    sh.getRange(1, RR_OUT_FIRST, 1, RR_HEADERS.length).setValues([RR_HEADERS]);
    Logger.log("Risk/Reward: wrote the BG:BL headers (first run).");
  }

  var n = lastStockRow_(sh) - FIRST_ROW + 1;
  var vals = sh.getRange(FIRST_ROW, 1, n, 64).getValues();   // A..BL
  var out = [];
  var counts = { top: 0, strong: 0, trap: 0, dash: 0, blank: 0 };
  for (var i = 0; i < n; i++) {
    var tk = String(vals[i][0] || "").trim();                // A
    var bear = parseNum_(vals[i][1]);                        // B  = index 1
    var base = parseNum_(vals[i][2]);                        // C  = index 2
    var bull = parseNum_(vals[i][4]);                        // E  = index 4
    var price = parseNum_(vals[i][6]);                       // G  = index 6
    var retYr = parseNum_(vals[i][14]);                      // O  = index 14 (4-YR RETURN/YR)
    var valEps = parseNum_(vals[i][53]);                     // BB = index 53
    var gateVerdict = String(vals[i][57] || "").trim();      // BF = index 57
    var row = ["", "", "", "", "", ""];                      // BG..BL

    if (!tk || price === null || price <= 0) {
      counts.blank++;                                        // nothing to score
    } else if (gateVerdict === "TRAP") {
      // Step 0 — the sheet's levels are untrusted on a trapped row. The
      // bear is rebuilt from the gate's earnings (ValEPS × 12) and ONLY
      // the downside against that honest bear is shown; the base/bull
      // cases never feed the score, so BH:BK stay blank.
      if (valEps !== null && valEps > 0) {
        var gateBear = valEps * 12;
        row[0] = Math.round((price / gateBear - 1) * 10000) / 10000;
      }
      row[5] = "TRAP — levels untrusted";
      counts.trap++;
    } else if (bear === null || bear <= 0 || base === null || base <= 0 ||
               bull === null || bull <= 0) {
      counts.blank++;                                        // a level is missing — no score
    } else {
      var downside = price / bear - 1;
      var upsideBase = base / price - 1;
      // R/R in plain words: dollars of upside (Base − Price) per dollar
      // of downside (Price − Bear). Below the bear case there IS no
      // downside in the cases — the bad case still pays — so the cell
      // shows "—" instead of a giant fake ratio, and the ladder treats
      // the risk test as passed. (The old 2%-floor math printed things
      // like 27.20 for TPR; the meaning was "no case-risk", the number
      // was noise. Caleb asked for clarity, 2026-12-28.)
      var belowBear = price <= bear;
      var rrRatio = (base - price) / Math.max(price - bear, price * 0.02);
      var rrForLadder = belowBear ? Infinity : rrRatio;
      var evPrice = 0.25 * bear + 0.50 * base + 0.25 * bull;
      var evReturn = Math.pow(evPrice / price, 0.25) - 1;
      // The opportunity ladder — the gates decide who may climb it, the
      // R/R ratio carries the risk side, and column O (the sheet's own
      // 4-yr return/yr, which credits the EPS growth along the path)
      // carries the reward side. EV Return/Yr is still computed and
      // shown in BK, but it does NOT gate the label: EV blends today's
      // cases, so annualizing it double-counts the conservatism and
      // almost nothing could ever clear a 20% bar (calibration decided
      // by Caleb, 2026-12-28 — see risk-reward-formulas.md).
      var gatesPass = (gateVerdict === "CLEAN BUY" || gateVerdict === "WATCH");
      var verdict;
      if (gatesPass && rrForLadder >= 3 && retYr !== null && retYr >= 0.20) { verdict = "TOP OPPORTUNITY"; counts.top++; }
      else if (gatesPass && rrForLadder >= 2 && retYr !== null && retYr >= 0.15) { verdict = "STRONG"; counts.strong++; }
      else { verdict = "—"; counts.dash++; }
      if (belowBear) verdict += " (BELOW BEAR)";
      row = [Math.round(downside * 10000) / 10000,
             Math.round(upsideBase * 10000) / 10000,
             belowBear ? "—" : Math.round(rrRatio * 100) / 100,
             Math.round(evPrice * 100) / 100,
             Math.round(evReturn * 10000) / 10000,
             verdict];
    }
    out.push(row);
  }
  sh.getRange(FIRST_ROW, RR_OUT_FIRST, n, 6).setValues(out);  // BG:BL in one write
  Logger.log("Risk/Reward: " + counts.top + " TOP OPPORTUNITY, " + counts.strong +
             " STRONG, " + counts.trap + " TRAP — levels untrusted, " + counts.dash +
             " scored but no opportunity label, " + counts.blank +
             " blank (no price / missing levels).");
}

// ---------------------------------------------------------------------------
// Small shared helpers
// ---------------------------------------------------------------------------

// Normalize a cell that should hold a date (a real Date, or a "YYYY-MM-DD"
// string) to a "YYYY-MM-DD" string in Eastern time; "" when empty/unreadable.
function cellDateStr_(v) {
  if (v === "" || v === null || v === undefined) return "";
  if (Object.prototype.toString.call(v) === "[object Date]") {
    return Utilities.formatDate(v, TZ, "yyyy-MM-dd");
  }
  var m = String(v).trim().match(/^(\d{4})-(\d{2})-(\d{2})/);
  return m ? (m[1] + "-" + m[2] + "-" + m[3]) : "";
}

// "fear" -> "Fear", "extreme fear" -> "Extreme Fear" (CNN sends lowercase).
function titleCase_(s) {
  return s.toLowerCase().replace(/(^|\s)\S/g, function (c) { return c.toUpperCase(); });
}

// Parse a price cell to a number (commas tolerated); null when not numeric.
function parseNum_(v) {
  if (typeof v === "number") return v;
  if (v === "" || v === null || v === undefined) return null;
  var x = parseFloat(String(v).replace(/,/g, ""));
  return isNaN(x) ? null : x;
}
