/**
 * Google Apps Script (V8) - Wide Summary Report Generator + Global Rollups
 *
 * OUTPUT SHEETS:
 * 1) "Report"  -> One row per target sheet (wide: Human Status + Date|Status columns)
 * 2) "Weekly"  -> One row per Date (wide: Status columns), totals across ALL sheets (date columns only)
 * 3) "Summary" -> Two side-by-side tables:
 *    A:C  -> Status Rollup (Manual TRUE + Human Status + Date Status (All Dates))
 *    E:G  -> Current Rollup (Manual TRUE + Human Status + Current Date Status (Last COLUMN of each sheet))
 *
 * CURRENT ROLLUP RULE:
 * - "Last date column" means the sheet's LAST COLUMN (e.g., A:Z -> Z), not max-date.
 * - Current status is taken from that LAST COLUMN per row.
 * - Includes:
 *    - Total Rows (count of non-empty rows across all sheets)
 *    - Blank Count (count of blank current-status cells from last column)
 * - Does NOT output rows with Total=0 (except totals like Total Rows).
 *
 * INPUT:
 * - Tracker!D:D contains target sheet names (trim, ignore blanks, de-dupe). Missing sheets skipped + logged.
 * - Each target sheet uses fixed positions:
 *   A: Website link
 *   B: Target link
 *   C: Human Status (overall, dynamic text)
 *   D: Manual Check (boolean-like)
 *   E onward: Date columns (headers represent dates; dynamic count/order)
 */

const REPORT_WIDE_CONFIG = {
    TRACKER_SHEET: 'Tracker',
    TRACKER_COL: 4, // D
    SUMMARY_SHEET: 'Report',
    DATE_ROLLUP_SHEET: 'Weekly',
    STATUS_ROLLUP_SHEET: 'Summary',

    // Fixed positional schema (1-based)
    COL_WEBSITE: 1, // A
    COL_TARGET: 2, // B
    COL_HUMAN_STATUS: 3, // C
    COL_MANUAL_CHECK: 4, // D
    COL_DATES_START: 5, // E

    HEADER_ROW: 1,
    DATA_START_ROW: 2,

    BLANK: 'Blank',
    WRITE_CHUNK_SIZE: 20000,

    DATE_FORMAT: 'yyyy-MM-dd',

    // Summary layout
    ROLLUP_START_COL: 1, // A
    CURRENT_START_COL: 5, // E
};


function generateWideSummary() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    const targetNames = getTargetSheetNames(ss);
    if (!targetNames.length) {
        Logger.log('No target sheets listed in Tracker!D:D.');
        writeSheet_(ss, REPORT_WIDE_CONFIG.SUMMARY_SHEET, buildBaseHeader_(), []);
        writeSheet_(ss, REPORT_WIDE_CONFIG.DATE_ROLLUP_SHEET, ['Date'], []);
        writeStatusSummarySheet_(
            ss,
            ['Type', 'Status', 'Total'],
            [],
            ['Type', 'Status', 'Total'],
            []
        );
        return;
    }

    const missing = [];
    const sheets = [];
    for (let i = 0; i < targetNames.length; i++) {
        const sh = ss.getSheetByName(targetNames[i]);
        if (!sh) {
            missing.push(targetNames[i]);
            continue;
        }
        sheets.push(sh);
    }
    if (missing.length) Logger.log('Skipped missing sheets: ' + JSON.stringify(missing));

    // PASS 1: Discovery / Schema
    const schema = buildSchema_(sheets);

    // PASS 2: Counting / Rows + current metrics across all sheets
    const currentDateStatusTotals = new Map(); // status -> total across ALL sheets (ONLY last column per sheet)
    const currentMetrics = { totalRows: 0, blankCount: 0 }; // for CURRENT rollup
    const rows = buildRows_(sheets, schema, currentDateStatusTotals, currentMetrics);

    // Write Report
    writeSheet_(ss, REPORT_WIDE_CONFIG.SUMMARY_SHEET, schema.header, rows);

    // Global Rollups (includes CURRENT rollup with Total Rows + Blank Count)
    const rollups = buildGlobalRollups_(schema, rows, currentDateStatusTotals, currentMetrics);

    // Write Weekly
    writeSheet_(ss, REPORT_WIDE_CONFIG.DATE_ROLLUP_SHEET, rollups.dateRollupHeader, rollups.dateRollupRows);

    // Write Summary (two tables)
    writeStatusSummarySheet_(
        ss,
        rollups.statusRollupHeader,
        rollups.statusRollupRows,
        rollups.currentRollupHeader,
        rollups.currentRollupRows
    );

    Logger.log(
        'Reports generated. listed=' +
        targetNames.length +
        ', processed=' +
        sheets.length +
        ', missing=' +
        missing.length +
        ', humanStatuses=' +
        schema.humanStatuses.length +
        ', dates=' +
        schema.dates.length +
        ', reportColumns=' +
        schema.header.length +
        ', reportRows=' +
        rows.length +
        ', weeklyRows=' +
        rollups.dateRollupRows.length +
        ', statusRollupRows=' +
        rollups.statusRollupRows.length +
        ', currentRollupRows=' +
        rollups.currentRollupRows.length +
        ', currentTotalRows=' +
        currentMetrics.totalRows +
        ', currentBlankCount=' +
        currentMetrics.blankCount
    );
}

/** =========================
 * PASS 1: DISCOVERY / SCHEMA BUILD
 * ========================= */

function buildSchema_(sheets) {
    const allHumanStatusesSet = new Set();
    const allDatesSet = new Set();
    const statusesByDateSet = new Map(); // date(yyyy-mm-dd) -> Set(status)

    // Always include Blank safely
    allHumanStatusesSet.add(REPORT_WIDE_CONFIG.BLANK);

    const noDateSheets = [];
    const emptySheets = [];

    const tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone() || 'Etc/UTC';

    for (let s = 0; s < sheets.length; s++) {
        const sh = sheets[s];
        const lastRow = sh.getLastRow();
        const lastCol = sh.getLastColumn();

        if (lastRow < REPORT_WIDE_CONFIG.HEADER_ROW || lastCol < REPORT_WIDE_CONFIG.COL_HUMAN_STATUS) {
            emptySheets.push(sh.getName());
            continue;
        }

        const header = sh.getRange(REPORT_WIDE_CONFIG.HEADER_ROW, 1, 1, lastCol).getValues()[0] || [];

        const dateCols = []; // {date, colIndex0}
        for (let c0 = REPORT_WIDE_CONFIG.COL_DATES_START - 1; c0 < lastCol; c0++) {
            const date = normalizeDateHeader_(header[c0], tz);
            if (date) {
                dateCols.push({ date, colIndex0: c0 });
                allDatesSet.add(date);

                if (!statusesByDateSet.has(date)) statusesByDateSet.set(date, new Set());
                statusesByDateSet.get(date).add(REPORT_WIDE_CONFIG.BLANK);
            }
        }

        if (!dateCols.length) noDateSheets.push(sh.getName());
        if (lastRow < REPORT_WIDE_CONFIG.DATA_START_ROW) continue;

        const data = sh.getRange(REPORT_WIDE_CONFIG.DATA_START_ROW, 1, lastRow - 1, lastCol).getValues();

        for (let r = 0; r < data.length; r++) {
            const row = data[r];
            if (isRowEmpty(row)) continue;

            const human = normalizeText_(row[REPORT_WIDE_CONFIG.COL_HUMAN_STATUS - 1]);
            allHumanStatusesSet.add(human);

            for (let i = 0; i < dateCols.length; i++) {
                const dc = dateCols[i];
                const st = normalizeText_(row[dc.colIndex0]);
                statusesByDateSet.get(dc.date).add(st);
            }
        }
    }

    if (noDateSheets.length) Logger.log('Sheets with no date columns (E+): ' + JSON.stringify(noDateSheets));
    if (emptySheets.length) Logger.log('Empty/insufficient sheets: ' + JSON.stringify(emptySheets));

    const humanStatuses = sortWithBlankLast_(Array.from(allHumanStatusesSet));
    const dates = Array.from(allDatesSet).sort();

    const statusesByDate = new Map(); // date -> string[]
    for (let i = 0; i < dates.length; i++) {
        const date = dates[i];
        const set = statusesByDateSet.get(date) || new Set([REPORT_WIDE_CONFIG.BLANK]);
        set.add(REPORT_WIDE_CONFIG.BLANK);
        statusesByDate.set(date, sortWithBlankLast_(Array.from(set)));
    }

    const headerOut = [];

    // Base columns
    headerOut.push('Sheet Name');
    headerOut.push('Total Website Links');
    headerOut.push('Total Target Links');
    headerOut.push('Total Rows');
    headerOut.push('Manual Checked (TRUE Count)');

    // Human status columns
    for (let i = 0; i < humanStatuses.length; i++) {
        headerOut.push('Human Status ' + (i + 1) + ' | ' + humanStatuses[i]);
    }

    // Date | Status columns
    for (let d = 0; d < dates.length; d++) {
        const date = dates[d];
        const sts = statusesByDate.get(date) || [REPORT_WIDE_CONFIG.BLANK];
        for (let i = 0; i < sts.length; i++) {
            headerOut.push(date + ' | ' + sts[i]);
        }
    }

    // Keys aligned to header
    const keys = [];
    keys.push({ type: 'BASE', name: 'Sheet Name' });
    keys.push({ type: 'BASE', name: 'Total Website Links' });
    keys.push({ type: 'BASE', name: 'Total Target Links' });
    keys.push({ type: 'BASE', name: 'Total Rows' });
    keys.push({ type: 'BASE', name: 'Manual Checked (TRUE Count)' });

    for (let i = 0; i < humanStatuses.length; i++) keys.push({ type: 'HUMAN', status: humanStatuses[i] });

    for (let d = 0; d < dates.length; d++) {
        const date = dates[d];
        const sts = statusesByDate.get(date) || [REPORT_WIDE_CONFIG.BLANK];
        for (let i = 0; i < sts.length; i++) keys.push({ type: 'DATE', date, status: sts[i] });
    }

    return { header: headerOut, keys, humanStatuses, dates, statusesByDate };
}

function buildBaseHeader_() {
    return [
        'Sheet Name',
        'Total Website Links',
        'Total Target Links',
        'Total Rows',
        'Manual Checked (TRUE Count)',
    ];
}

/** =========================
 * PASS 2: COUNTING / ROW BUILD
 * + Current status totals and metrics:
 *   - currentMetrics.totalRows: total non-empty rows across all sheets
 *   - currentMetrics.blankCount: count of BLANK current-status in last column
 * ========================= */

function buildRows_(sheets, schema, currentDateStatusTotals, currentMetrics) {
    const outRows = [];
    const globalDateSet = new Set(schema.dates);
    const tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone() || 'Etc/UTC';

    for (let s = 0; s < sheets.length; s++) {
        const sh = sheets[s];
        const sheetName = sh.getName();
        const lastRow = sh.getLastRow();
        const lastCol = sh.getLastColumn();

        if (lastRow < REPORT_WIDE_CONFIG.HEADER_ROW || lastCol < REPORT_WIDE_CONFIG.COL_HUMAN_STATUS) {
            outRows.push(buildZeroRow_(schema.keys, sheetName));
            continue;
        }

        const header = sh.getRange(REPORT_WIDE_CONFIG.HEADER_ROW, 1, 1, lastCol).getValues()[0] || [];

        const dateToColIndex0 = new Map(); // date(yyyy-mm-dd) -> colIndex0
        for (let c0 = REPORT_WIDE_CONFIG.COL_DATES_START - 1; c0 < lastCol; c0++) {
            const date = normalizeDateHeader_(header[c0], tz);
            if (date && globalDateSet.has(date)) dateToColIndex0.set(date, c0);
        }

        // LAST COLUMN per sheet (current status source)
        const lastColIndex0 = lastCol - 1;

        let data = [];
        if (lastRow >= REPORT_WIDE_CONFIG.DATA_START_ROW) {
            data = sh.getRange(REPORT_WIDE_CONFIG.DATA_START_ROW, 1, lastRow - 1, lastCol).getValues();
        }

        let totalRows = 0;
        let websiteCount = 0;
        let targetCount = 0;
        let manualTrueCount = 0;

        const humanCounts = new Map();
        const dateCounts = new Map(); // date -> Map(status -> count)
        dateToColIndex0.forEach((c0, date) => dateCounts.set(date, new Map()));

        for (let r = 0; r < data.length; r++) {
            const row = data[r];
            if (isRowEmpty(row)) continue;

            totalRows++;
            currentMetrics.totalRows++; // global

            if (!isEmpty_(row[REPORT_WIDE_CONFIG.COL_WEBSITE - 1])) websiteCount++;
            if (!isEmpty_(row[REPORT_WIDE_CONFIG.COL_TARGET - 1])) targetCount++;

            if (normalizeBoolean_(row[REPORT_WIDE_CONFIG.COL_MANUAL_CHECK - 1])) manualTrueCount++;

            const human = normalizeText_(row[REPORT_WIDE_CONFIG.COL_HUMAN_STATUS - 1]);
            incrementCount_(humanCounts, human, 1);

            // wide report date counts
            dateToColIndex0.forEach((c0, date) => {
                const st = normalizeText_(row[c0]);
                const m = dateCounts.get(date);
                incrementCount_(m, st, 1);
            });

            // current status: LAST COLUMN
            const currentStatus = normalizeText_(row[lastColIndex0]);
            incrementCount_(currentDateStatusTotals, currentStatus, 1);
            if (currentStatus === REPORT_WIDE_CONFIG.BLANK) currentMetrics.blankCount++;
        }

        const out = new Array(schema.keys.length);
        for (let i = 0; i < schema.keys.length; i++) {
            const k = schema.keys[i];

            if (k.type === 'BASE') {
                switch (k.name) {
                    case 'Sheet Name':
                        out[i] = sheetName;
                        break;
                    case 'Total Website Links':
                        out[i] = websiteCount;
                        break;
                    case 'Total Target Links':
                        out[i] = targetCount;
                        break;
                    case 'Total Rows':
                        out[i] = totalRows;
                        break;
                    case 'Manual Checked (TRUE Count)':
                        out[i] = manualTrueCount;
                        break;
                    default:
                        out[i] = 0;
                }
                continue;
            }

            if (k.type === 'HUMAN') {
                out[i] = humanCounts.get(k.status) || 0;
                continue;
            }

            // DATE
            if (!dateToColIndex0.has(k.date)) {
                out[i] = 0;
            } else {
                const m = dateCounts.get(k.date);
                out[i] = m ? (m.get(k.status) || 0) : 0;
            }
        }

        outRows.push(out);
    }

    return outRows;
}

function buildZeroRow_(keys, sheetName) {
    const row = new Array(keys.length);
    for (let i = 0; i < keys.length; i++) {
        const k = keys[i];
        if (k.type === 'BASE' && k.name === 'Sheet Name') row[i] = sheetName;
        else row[i] = 0;
    }
    return row;
}

/** =========================
 * GLOBAL ROLLUPS
 * ========================= */

function buildGlobalRollups_(schema, summaryRows, currentDateStatusTotals, currentMetrics) {
    // Date Rollup
    const allDateStatusesSet = new Set();
    for (const statuses of schema.statusesByDate.values()) {
        for (let i = 0; i < statuses.length; i++) allDateStatusesSet.add(statuses[i]);
    }
    allDateStatusesSet.add(REPORT_WIDE_CONFIG.BLANK);

    const allDateStatuses = sortWithBlankLast_(Array.from(allDateStatusesSet));
    const dates = schema.dates.slice().sort();

    const dateRollup = new Map(); // date -> Map(status -> sum)
    for (let d = 0; d < dates.length; d++) {
        const date = dates[d];
        const m = new Map();
        for (let i = 0; i < allDateStatuses.length; i++) m.set(allDateStatuses[i], 0);
        dateRollup.set(date, m);
    }

    const humanTotals = new Map();
    for (let i = 0; i < schema.humanStatuses.length; i++) humanTotals.set(schema.humanStatuses[i], 0);

    const dateStatusTotals = new Map();
    for (let i = 0; i < allDateStatuses.length; i++) dateStatusTotals.set(allDateStatuses[i], 0);

    let manualTrueTotal = 0;

    let manualIndex = -1;
    for (let i = 0; i < schema.keys.length; i++) {
        const k = schema.keys[i];
        if (k.type === 'BASE' && k.name === 'Manual Checked (TRUE Count)') {
            manualIndex = i;
            break;
        }
    }

    for (let r = 0; r < (summaryRows || []).length; r++) {
        const row = summaryRows[r];
        if (!row || !row.length) continue;

        if (manualIndex >= 0) manualTrueTotal += (Number(row[manualIndex] || 0) || 0);

        for (let i = 0; i < schema.keys.length; i++) {
            const k = schema.keys[i];
            const val = Number(row[i] || 0) || 0;
            if (!val) continue;

            if (k.type === 'DATE') {
                const dm = dateRollup.get(k.date);
                if (dm) dm.set(k.status, (dm.get(k.status) || 0) + val);
                dateStatusTotals.set(k.status, (dateStatusTotals.get(k.status) || 0) + val);
            } else if (k.type === 'HUMAN') {
                humanTotals.set(k.status, (humanTotals.get(k.status) || 0) + val);
            }
        }
    }

    const dateRollupHeader = ['Date'].concat(allDateStatuses);
    const dateRollupRows = [];
    for (let d = 0; d < dates.length; d++) {
        const date = dates[d];
        const m = dateRollup.get(date) || new Map();
        const row = new Array(1 + allDateStatuses.length);
        row[0] = date;
        for (let i = 0; i < allDateStatuses.length; i++) row[i + 1] = m.get(allDateStatuses[i]) || 0;
        dateRollupRows.push(row);
    }

    // LEFT table
    const statusRollupHeader = ['Type', 'Status', 'Total'];
    const statusRollupRows = [];

    statusRollupRows.push(['Manual Check', 'TRUE', manualTrueTotal]);

    for (let i = 0; i < schema.humanStatuses.length; i++) {
        const st = schema.humanStatuses[i];
        statusRollupRows.push(['Human Status', st, humanTotals.get(st) || 0]);
    }

    for (let i = 0; i < allDateStatuses.length; i++) {
        const st = allDateStatuses[i];
        statusRollupRows.push(['Date Status (All Dates)', st, dateStatusTotals.get(st) || 0]);
    }

    // RIGHT table (CURRENT) - include Total Rows + Blank Count + current status counts (non-zero only)
    const currentRollupHeader = ['Type', 'Status', 'Total'];
    const currentRollupRows = [];

    currentRollupRows.push(['Total Rows', '', currentMetrics.totalRows || 0]);
    // currentRollupRows.push(['Blank (Last Column)', REPORT_WIDE_CONFIG.BLANK, currentMetrics.blankCount || 0]);

    currentRollupRows.push(['Manual Check', 'TRUE', manualTrueTotal]);

    for (let i = 0; i < schema.humanStatuses.length; i++) {
        const st = schema.humanStatuses[i];
        const total = humanTotals.get(st) || 0;
        if (total !== 0) currentRollupRows.push(['Human Status', st, total]);
    }

    const currentKeys = sortWithBlankLast_(
        Array.from(new Set(Array.from(currentDateStatusTotals.keys()).concat([REPORT_WIDE_CONFIG.BLANK])))
    );
    for (let i = 0; i < currentKeys.length; i++) {
        const st = currentKeys[i];
        const total = currentDateStatusTotals.get(st) || 0;
        if (total !== 0) currentRollupRows.push(['Current Date Status', st, total]);
    }

    return {
        dateRollupHeader,
        dateRollupRows,
        statusRollupHeader,
        statusRollupRows,
        currentRollupHeader,
        currentRollupRows,
    };
}

/** =========================
 * Required helpers
 * ========================= */

function getTargetSheetNames(ss) {
    const tracker = ss.getSheetByName(REPORT_WIDE_CONFIG.TRACKER_SHEET);
    if (!tracker) {
        Logger.log('Tracker sheet not found: ' + REPORT_WIDE_CONFIG.TRACKER_SHEET);
        return [];
    }
    const lastRow = tracker.getLastRow();
    if (lastRow < 1) return [];

    const values = tracker.getRange(1, REPORT_WIDE_CONFIG.TRACKER_COL, lastRow, 1).getValues();
    const seen = new Set();
    const out = [];

    for (let i = 0; i < values.length; i++) {
        const v = values[i][0];
        const name = v === null || v === undefined ? '' : String(v).trim();
        if (!name) continue;
        if (seen.has(name)) continue;
        seen.add(name);
        out.push(name);
    }
    return out;
}

function normalizeDateHeader_(headerValue, tz) {
    if (headerValue === null || headerValue === undefined) return '';

    if (Object.prototype.toString.call(headerValue) === '[object Date]' && !isNaN(headerValue.getTime())) {
        return Utilities.formatDate(headerValue, tz, REPORT_WIDE_CONFIG.DATE_FORMAT);
    }

    if (typeof headerValue === 'number' && isFinite(headerValue)) {
        const ms = Math.round(headerValue * 24 * 60 * 60 * 1000);
        const dt = new Date(Date.UTC(1899, 11, 30) + ms);
        if (!isNaN(dt.getTime())) {
            return Utilities.formatDate(dt, tz, REPORT_WIDE_CONFIG.DATE_FORMAT);
        }
    }

    const s = String(headerValue).trim();
    if (!s) return '';

    if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;

    if (/^\d{4}[\/-]\d{1,2}[\/-]\d{1,2}$/.test(s)) {
        const parts = s.split(/[\/-]/).map(p => parseInt(p, 10));
        if (parts.length === 3) {
            const y = parts[0],
                m = parts[1],
                d = parts[2];
            if (y >= 1900 && y <= 2100 && m >= 1 && m <= 12 && d >= 1 && d <= 31) {
                const dt = new Date(Date.UTC(y, m - 1, d));
                return Utilities.formatDate(dt, tz, REPORT_WIDE_CONFIG.DATE_FORMAT);
            }
        }
    }

    return '';
}

function normalizeText_(value) {
    if (value === null || value === undefined) return REPORT_WIDE_CONFIG.BLANK;
    const s = String(value).trim();
    return s ? s : REPORT_WIDE_CONFIG.BLANK;
}

function normalizeBoolean_(value) {
    if (value === true) return true;
    if (value === false) return false;
    if (value === null || value === undefined) return false;

    if (typeof value === 'number') return value !== 0;

    const s = String(value).trim().toLowerCase();
    if (!s) return false;

    return s === 'true' || s === '1' || s === 'yes' || s === 'y';
}

function isRowEmpty(rowArray) {
    if (!rowArray || rowArray.length === 0) return true;
    for (let i = 0; i < rowArray.length; i++) {
        if (!isEmpty_(rowArray[i])) return false;
    }
    return true;
}

function incrementCount_(map, key, inc) {
    const prev = map.get(key) || 0;
    map.set(key, prev + (inc || 1));
}

function sortWithBlankLast_(arr) {
    const blank = REPORT_WIDE_CONFIG.BLANK;

    const seen = new Set();
    const uniq = [];
    for (let i = 0; i < (arr || []).length; i++) {
        const s = String(arr[i]);
        if (seen.has(s)) continue;
        seen.add(s);
        uniq.push(s);
    }

    const nonBlank = [];
    let hasBlank = false;
    for (let i = 0; i < uniq.length; i++) {
        if (uniq[i] === blank) hasBlank = true;
        else nonBlank.push(uniq[i]);
    }

    nonBlank.sort((a, b) => {
        const al = a.toLowerCase();
        const bl = b.toLowerCase();
        if (al < bl) return -1;
        if (al > bl) return 1;
        return a < b ? -1 : a > b ? 1 : 0;
    });

    return hasBlank ? nonBlank.concat([blank]) : nonBlank;
}

/** =========================
 * Sheet writing
 * ========================= */

function writeSheet_(ss, sheetName, headerRow, dataRows) {
    const sh = getOrCreateSheet_(ss, sheetName);

    sh.clearContents();
    sh.clearFormats();

    const output = [headerRow].concat(dataRows || []);
    setValuesInChunksAt_(sh, output, 1, 1);

    sh.setFrozenRows(1);
    if (headerRow && headerRow.length) {
        sh.getRange(1, 1, 1, headerRow.length).setFontWeight('bold');
        try {
            sh.autoResizeColumns(1, Math.min(headerRow.length, sh.getMaxColumns()));
        } catch (e) {
            // ignore
        }
    }
}

function writeStatusSummarySheet_(ss, rollupHeader, rollupRows, currentHeader, currentRows) {
    const sh = getOrCreateSheet_(ss, REPORT_WIDE_CONFIG.STATUS_ROLLUP_SHEET);

    sh.clearContents();
    sh.clearFormats();

    const rollupTable = [rollupHeader].concat(rollupRows || []);
    const currentTable = [currentHeader].concat(currentRows || []);

    // A:C rollup
    setValuesInChunksAt_(sh, rollupTable, 1, REPORT_WIDE_CONFIG.ROLLUP_START_COL);

    // E:G current
    setValuesInChunksAt_(sh, currentTable, 1, REPORT_WIDE_CONFIG.CURRENT_START_COL);

    sh.setFrozenRows(1);

    if (rollupHeader && rollupHeader.length) {
        sh.getRange(1, REPORT_WIDE_CONFIG.ROLLUP_START_COL, 1, rollupHeader.length).setFontWeight('bold');
    }
    if (currentHeader && currentHeader.length) {
        sh.getRange(1, REPORT_WIDE_CONFIG.CURRENT_START_COL, 1, currentHeader.length).setFontWeight('bold');
    }

    try {
        const maxCol = sh.getMaxColumns();
        sh.autoResizeColumns(REPORT_WIDE_CONFIG.ROLLUP_START_COL, Math.min(rollupHeader.length, maxCol - REPORT_WIDE_CONFIG.ROLLUP_START_COL + 1));
        sh.autoResizeColumns(REPORT_WIDE_CONFIG.CURRENT_START_COL, Math.min(currentHeader.length, maxCol - REPORT_WIDE_CONFIG.CURRENT_START_COL + 1));
    } catch (e) {
        // ignore
    }
}

function setValuesInChunksAt_(sh, values2d, startRow, startCol) {
    if (!values2d || values2d.length === 0) return;

    const totalRows = values2d.length;
    const totalCols = (values2d[0] || []).length;
    if (totalCols === 0) return;

    for (let r = 0; r < values2d.length; r++) {
        const row = values2d[r] || [];
        if (row.length !== totalCols) {
            const fixed = new Array(totalCols);
            for (let c = 0; c < totalCols; c++) fixed[c] = row[c] !== undefined ? row[c] : '';
            values2d[r] = fixed;
        }
    }

    const chunkSize = REPORT_WIDE_CONFIG.WRITE_CHUNK_SIZE;
    let offset = 0;
    while (offset < totalRows) {
        const end = Math.min(offset + chunkSize, totalRows);
        const chunk = values2d.slice(offset, end);
        sh.getRange(startRow + offset, startCol, chunk.length, totalCols).setValues(chunk);
        offset = end;
    }
}

function getOrCreateSheet_(ss, name) {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    return sh;
}

function isEmpty_(v) {
    if (v === null || v === undefined) return true;
    if (typeof v === 'string') return v.trim() === '';
    return String(v).trim() === '';
}

/**
 * Google Apps Script (V8)
 *
 * Reads sheet names from Tracker!D, goes to each sheet:
 *   1) Counts non-empty cells in Column A (row 2 onward) → "Total Websites"
 *   2) Finds last non-empty row in Column A → defines the data range (A2:A_lastRow)
 *   3) Uses that SAME row range on the LAST COLUMN → value_count (blanks counted as "Blank")
 *
 * Summary output (A:B):
 *   Row 1: Total Websites | <number>
 *   Row 2: (blank spacer)
 *   Row 3: Status | Count   (header)
 *   Row 4+: value counts sorted descending
 */

const REPORT_BASIC_CONFIG = {
    TRACKER_SHEET: 'Tracker',
    TRACKER_COL: 4,          // D
    SUMMARY_SHEET: 'Summary',
    HEADER_ROW: 1,
    DATA_START_ROW: 2,
    BLANK_LABEL: 'Blank',
};


function generateBasicSummary() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    // 1) Read sheet names from Tracker!D
    const sheetNames = getTargetSheetNames(ss);
    if (!sheetNames.length) {
        Logger.log('No sheet names found in Tracker!D.');
        writeSummary_(ss, 0, new Map());
        return;
    }

    // 2) Walk each sheet
    let totalWebsites = 0;
    const globalCounts = new Map(); // value -> count
    let sheetsProcessed = 0;

    for (const name of sheetNames) {
        const sh = ss.getSheetByName(name);
        if (!sh) {
            Logger.log('Sheet not found, skipping: ' + name);
            continue;
        }

        const lastRow = sh.getLastRow();
        const lastCol = sh.getLastColumn();
        if (lastRow < REPORT_WIDE_CONFIG.DATA_START_ROW || lastCol < 1) {
            Logger.log('Sheet empty or no data rows, skipping: ' + name);
            continue;
        }

        // --- Column A: find last non-empty row & count non-empty cells ---
        const colAValues = sh
            .getRange(REPORT_WIDE_CONFIG.DATA_START_ROW, 1, lastRow - REPORT_WIDE_CONFIG.HEADER_ROW, 1)
            .getValues();

        let lastNonEmptyRowIndex = -1; // 0-based index within colAValues
        let websiteCount = 0;

        for (let r = 0; r < colAValues.length; r++) {
            const raw = colAValues[r][0];
            const text = (raw === null || raw === undefined) ? '' : String(raw).trim();
            if (text) {
                websiteCount++;
                lastNonEmptyRowIndex = r;
            }
        }

        totalWebsites += websiteCount;

        if (lastNonEmptyRowIndex < 0) {
            Logger.log('No non-empty rows in Column A, skipping: ' + name);
            continue;
        }

        // --- Last column: use same range as A2 : A(lastNonEmptyRow) ---
        const dataRowCount = lastNonEmptyRowIndex + 1; // rows from A2 to last non-empty A row

        const lastColValues = sh
            .getRange(REPORT_WIDE_CONFIG.DATA_START_ROW, lastCol, dataRowCount, 1)
            .getValues();

        for (let r = 0; r < lastColValues.length; r++) {
            const raw = lastColValues[r][0];
            const text = (raw === null || raw === undefined) ? '' : String(raw).trim();
            const key = text || REPORT_WIDE_CONFIG.BLANK_LABEL;
            globalCounts.set(key, (globalCounts.get(key) || 0) + 1);
        }

        sheetsProcessed++;
    }

    // 3) Write to Summary
    writeSummary_(ss, totalWebsites, globalCounts);

    Logger.log(
        'Done. Listed=' + sheetNames.length +
        ', Processed=' + sheetsProcessed +
        ', Total Websites=' + totalWebsites +
        ', Unique statuses=' + globalCounts.size
    );
}


// ── Helpers ──────────────────────────────────────────────

function getTargetSheetNames(ss) {
    const tracker = ss.getSheetByName(REPORT_WIDE_CONFIG.TRACKER_SHEET);
    if (!tracker) return [];

    const lastRow = tracker.getLastRow();
    if (lastRow < 1) return [];

    const raw = tracker.getRange(1, REPORT_WIDE_CONFIG.TRACKER_COL, lastRow, 1).getValues();
    const seen = new Set();
    const out = [];

    for (let i = 0; i < raw.length; i++) {
        const name = (raw[i][0] == null ? '' : String(raw[i][0])).trim();
        if (!name || seen.has(name)) continue;
        seen.add(name);
        out.push(name);
    }
    return out;
}


function writeSummary_(ss, totalWebsites, countsMap) {
    let sh = ss.getSheetByName(REPORT_WIDE_CONFIG.SUMMARY_SHEET);
    if (!sh) sh = ss.insertSheet(REPORT_WIDE_CONFIG.SUMMARY_SHEET);

    sh.clearContents();
    sh.clearFormats();

    // Row 1: Total Websites
    sh.getRange(1, 1, 1, 2).setValues([['Total Websites', totalWebsites]]);
    sh.getRange(1, 1, 1, 2).setFontWeight('bold');

    // Row 2: spacer (blank)

    // Row 3: Value count header
    sh.getRange(3, 1, 1, 2).setValues([['Status', 'Count']]);
    sh.getRange(3, 1, 1, 2).setFontWeight('bold');

    // Row 4+: sorted value counts (descending by count, then alphabetical)
    const sorted = Array.from(countsMap.entries()).sort((a, b) => {
        // Keep "Blank" at the bottom
        if (a[0] === REPORT_WIDE_CONFIG.BLANK_LABEL && b[0] !== REPORT_WIDE_CONFIG.BLANK_LABEL) return 1;
        if (b[0] === REPORT_WIDE_CONFIG.BLANK_LABEL && a[0] !== REPORT_WIDE_CONFIG.BLANK_LABEL) return -1;
        if (b[1] !== a[1]) return b[1] - a[1];
        return a[0].localeCompare(b[0]);
    });

    if (sorted.length > 0) {
        const rows = sorted.map(([status, count]) => [status, count]);
        sh.getRange(4, 1, rows.length, 2).setValues(rows);
    }

    // Formatting
    sh.setFrozenRows(3);
    try { sh.autoResizeColumns(1, 2); } catch (e) { /* ignore */ }
}


// --- FINAL REPORT GENERATOR ---

function generateFinalTextReport() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    // Get Target Sheets from Tracker
    const targetNames = getTargetSheetNames(ss);
    const totalOrders = targetNames.length;

    let totalSites = 0;
    let workingCount = 0;
    let notWorkingCount = 0;
    let manualCheckedUp = 0;
    let manualCheckedDown = 0;

    // 1. Calculate metrics from Order sheets
    for (let i = 0; i < targetNames.length; i++) {
        const sh = ss.getSheetByName(targetNames[i]);
        if (!sh) continue;

        const lastRow = sh.getLastRow();
        const lastCol = sh.getLastColumn();
        if (lastRow < REPORT_WIDE_CONFIG.DATA_START_ROW || lastCol < REPORT_WIDE_CONFIG.COL_MANUAL_CHECK) continue;

        const dataRowsCount = lastRow - (REPORT_WIDE_CONFIG.DATA_START_ROW - 1);
        if (dataRowsCount <= 0) continue;

        const dataRowValues = sh.getRange(REPORT_WIDE_CONFIG.DATA_START_ROW, 1, dataRowsCount, lastCol).getValues();

        for (let r = 0; r < dataRowValues.length; r++) {
            const row = dataRowValues[r];
            const website = String(row[REPORT_WIDE_CONFIG.COL_WEBSITE - 1] || '').trim();
            if (!website) continue; // Only count if Column A has a website link

            totalSites++;

            const manualCheckRaw = row[REPORT_WIDE_CONFIG.COL_MANUAL_CHECK - 1];
            const isManual = normalizeBoolean_(manualCheckRaw);

            // Only evaluate the LAST COLUMN for real-time status!
            const lastColIndex0 = lastCol - 1;
            const currentStatusRaw = String(row[lastColIndex0] || '').trim();
            
            // Logic: "Working" if status contains "working", otherwise "Not Working" (including blanks)
            const isWorking = currentStatusRaw.toLowerCase().includes('working');

            if (isWorking) {
                workingCount++;
                if (isManual) manualCheckedUp++;
            } else {
                notWorkingCount++;
                if (isManual) manualCheckedDown++;
            }
        }
    }

    // 2. Date Range for the Report (Today and 4 days prior to match example 24th to 28th)
    const today = new Date();
    const startDate = new Date();
    startDate.setDate(today.getDate() - 4);
    
    const tz = ss.getSpreadsheetTimeZone() || 'Etc/UTC';
    const formatDate = (date) => Utilities.formatDate(date, tz, 'dd/MM/yyyy');
    
    const startStr = formatDate(startDate);
    const endStr = formatDate(today);

    // 3. Build string report based on "Dear Will" template
    let reportText = [];
    reportText.push(`KPIs:Dear Will, `);
    reportText.push(`I'll be updating you about the sites manual automation checking status each week as I do it as a roster duty once a week (which approx takes me an hour)`);
    reportText.push(``);
    reportText.push(`the status for this week: start date: ${startStr} - end date:${endStr} is:`);
    reportText.push(``);
    reportText.push(`If 40 per order should be ideally working, then;`);
    reportText.push(`Total Orders: ${totalOrders}`);
    reportText.push(`Total Sites (Estimated): ${totalOrders} * 40`);
    reportText.push(`Total Websites (Actual): ${totalSites}`);
    reportText.push(`*Manually Check Up Sites: ${manualCheckedUp}`);
    reportText.push(`*Manually Checked Down Sites:* ${manualCheckedDown}`);
    reportText.push(`Total working sites (including manually checked): ${workingCount}`);
    reportText.push(`Total Down Sites (including manually checked): ${notWorkingCount}`);


    const outputString = reportText.join('\n');
    Logger.log(outputString);

    // Display to User in UI
    const ui = SpreadsheetApp.getUi();
    ui.alert('Final KPI Report', outputString, ui.ButtonSet.OK);
}

