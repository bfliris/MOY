/**
 * MOY Student Growth Dashboard — Read-Only Live Sheet Reader + Growth-to-Target Engine (Code.gs)
 * Embeds official DIBELS 8th Edition Benchmark Goals (K-8) and IXL Grade-Level Targets.
 * Strictly read-only: no action-plan or group-move writes to the spreadsheet.
 */

// 1. PASTE YOUR LIVE SPREADSHEET ID HERE (leave blank '' if script is bound inside the Sheet):
const SPREADSHEET_ID = 'PASTE_YOUR_SPREADSHEET_ID_HERE';

// Legacy tabs ignored when scanning for student data tabs
const IGNORED_TABS = ['_actions', '_groupmoves', '_tutoringgroups', '_tutoringmoves', 'staff', 'config', 'cutoffs'];

// Hidden tab holding custom tutoring group names (Data Tab | Group Key | Name | Updated By | Updated At)
const TUTORING_NAMES_TAB = '_TutoringGroups';
// Hidden tab holding students moved by hand between tutoring groups (Data Tab | Scope | Student Key | Group ID | Updated By | Updated At)
const TUTORING_MOVES_TAB = '_TutoringMoves';
// Column on each data tab that shows every tutoring student's current group, kept in step with the web app
const TUTORING_GROUP_HEADER = 'Tutoring Group';
// Column on each data tab with the teacher of each tutoring student's group
const TUTORING_TEACHER_HEADER = 'Tutoring Teacher';

// Default thresholds (automatically overridden if you add an optional 'Config' tab with name | value columns)
const DEFAULT_SETTINGS = {
  DIBELS_NEAR_BENCHMARK_PTS: 10,      // 1 to 10 points below MOY Core cutoff = Near Benchmark
  IXL_NEAR_BENCHMARK_PTS: null,       // Set a number (e.g. 20) in Config or here only if school enables IXL near-benchmark
  PASS_PUSH_MAX_GROWTH_PCT: 150,      // Test Outlook 'Needs a push': needs up to 150% of typical MOY->EOY growth to reach the EOY goal
  MIN_DEMOGRAPHIC_GROUP_SIZE: 10      // Teacher packet comparisons: hide school/grade scopes with fewer students than this
};

/**
 * Official University of Oregon DIBELS 8th Edition Composite Benchmark Goals (July 2020)
 * Core = Green minimum ("At Benchmark"), Blue = Negligible risk ("Above Benchmark"), Strategic = Yellow minimum ("Below Benchmark")
 */
const DIBELS_8TH_GOALS = {
  'K': { BOY: { strategic: 280, core: 306, blue: 332 }, MOY: { strategic: 356, core: 371, blue: 393 }, EOY: { strategic: 406, core: 420, blue: 450 } },
  '1': { BOY: { strategic: 321, core: 330, blue: 354 }, MOY: { strategic: 377, core: 389, blue: 424 }, EOY: { strategic: 427, core: 441, blue: 480 } },
  '2': { BOY: { strategic: 316, core: 329, blue: 361 }, MOY: { strategic: 373, core: 389, blue: 423 }, EOY: { strategic: 421, core: 439, blue: 474 } },
  '3': { BOY: { strategic: 314, core: 332, blue: 365 }, MOY: { strategic: 377, core: 393, blue: 427 }, EOY: { strategic: 424, core: 442, blue: 467 } },
  '4': { BOY: { strategic: 310, core: 331, blue: 368 }, MOY: { strategic: 380, core: 399, blue: 431 }, EOY: { strategic: 421, core: 442, blue: 461 } },
  '5': { BOY: { strategic: 313, core: 335, blue: 370 }, MOY: { strategic: 380, core: 394, blue: 421 }, EOY: { strategic: 436, core: 449, blue: 469 } },
  '6': { BOY: { strategic: 313, core: 336, blue: 364 }, MOY: { strategic: 370, core: 386, blue: 411 }, EOY: { strategic: 419, core: 435, blue: 454 } },
  '7': { BOY: { strategic: 315, core: 336, blue: 358 }, MOY: { strategic: 374, core: 385, blue: 407 }, EOY: { strategic: 417, core: 430, blue: 450 } },
  '8': { BOY: { strategic: 345, core: 361, blue: 378 }, MOY: { strategic: 391, core: 404, blue: 434 }, EOY: { strategic: 437, core: 452, blue: 478 } }
};

/**
 * IXL Diagnostic Criterion Grade-Level Targets ("On grade" entry thresholds aligned to export scale:
 * 100*G + 10 at MOY, 100*G - 40 at BOY, 100*G + 80 at EOY; Kindergarten 0-100 scale: 20 BOY, 40 MOY, 80 EOY).
 */
const IXL_GOALS = {
  'K': { BOY: { core: 20, blue: 60 },  MOY: { core: 40, blue: 80 },  EOY: { core: 80, blue: 100 } },
  '1': { BOY: { core: 60, blue: 150 }, MOY: { core: 110, blue: 180 }, EOY: { core: 180, blue: 220 } },
  '2': { BOY: { core: 160, blue: 250 }, MOY: { core: 210, blue: 280 }, EOY: { core: 280, blue: 320 } },
  '3': { BOY: { core: 260, blue: 350 }, MOY: { core: 310, blue: 380 }, EOY: { core: 380, blue: 420 } },
  '4': { BOY: { core: 360, blue: 450 }, MOY: { core: 410, blue: 480 }, EOY: { core: 480, blue: 520 } },
  '5': { BOY: { core: 460, blue: 550 }, MOY: { core: 510, blue: 580 }, EOY: { core: 580, blue: 620 } },
  '6': { BOY: { core: 560, blue: 650 }, MOY: { core: 610, blue: 680 }, EOY: { core: 680, blue: 720 } },
  '7': { BOY: { core: 660, blue: 750 }, MOY: { core: 710, blue: 780 }, EOY: { core: 780, blue: 820 } },
  '8': { BOY: { core: 760, blue: 850 }, MOY: { core: 810, blue: 880 }, EOY: { core: 880, blue: 920 } }
};

/**
 * Resolves the target Google Spreadsheet either from SPREADSHEET_ID or the active bound sheet.
 */
function getTargetSpreadsheet_() {
  const cleanId = String(SPREADSHEET_ID || '').trim();
  if (cleanId && cleanId !== 'PASTE_YOUR_SPREADSHEET_ID_HERE') {
    return SpreadsheetApp.openById(cleanId);
  }
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (!active) {
    throw new Error('Please paste your Google Sheet ID into SPREADSHEET_ID on line 8 of Code.gs.');
  }
  return active;
}

/**
 * Adds a custom menu inside Google Sheets when bound to a spreadsheet.
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('MOY Dashboard')
    .addItem('Open MOY Growth Dashboard', 'openDashboardModal')
    .addToUi();
}

/**
 * Opens the dashboard inside a large Google Sheets modal dialog.
 */
function openDashboardModal() {
  const html = HtmlService.createHtmlOutputFromFile('Index')
    .setWidth(1360)
    .setHeight(870)
    .setTitle('MOY Student Growth Dashboard');
  SpreadsheetApp.getUi().showModalDialog(html, 'MOY Student Growth Dashboard');
}

/**
 * Web App entry point when deployed as a Google Apps Script Web App.
 */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('MOY Student Growth Dashboard')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/**
 * Loads optional configuration overrides from a 'Config' tab if present.
 */
function loadSettings_(ss) {
  const cfg = Object.assign({}, DEFAULT_SETTINGS);
  const sh = ss.getSheetByName('Config');
  if (!sh || sh.getLastRow() < 2) return cfg;
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 2).getDisplayValues();
  rows.forEach(function(r) {
    const k = String(r[0] || '').trim().toLowerCase();
    const v = String(r[1] || '').trim();
    if (!k || v === '') return;
    const num = Number(v);
    if (k === 'dibels_near_benchmark_pts' && Number.isFinite(num)) cfg.DIBELS_NEAR_BENCHMARK_PTS = num;
    if (k === 'ixl_near_benchmark_pts' && Number.isFinite(num)) cfg.IXL_NEAR_BENCHMARK_PTS = num;
    if (k === 'pass_push_max_growth_pct' && Number.isFinite(num) && num > 100) cfg.PASS_PUSH_MAX_GROWTH_PCT = num;
    if (k === 'min_demographic_group_size' && Number.isFinite(num)) cfg.MIN_DEMOGRAPHIC_GROUP_SIZE = num;
  });
  return cfg;
}

/**
 * Main read-only data loader invoked by Index.html via google.script.run.
 */
function getLiveDashboardData(requestedTabName) {
  const ss = getTargetSpreadsheet_();
  const settings = loadSettings_(ss);
  const userInfo = resolveUserRole_(ss);
  if (!userInfo.authorized) {
    return { authorized: false, reason: userInfo.reason };
  }

  const allSheets = ss.getSheets();
  const dataTabs = [];
  allSheets.forEach(function(sh) {
    const name = sh.getName();
    if (IGNORED_TABS.indexOf(name.toLowerCase()) !== -1) {
      return;
    }
    if (sh.getLastRow() < 2 || sh.getLastColumn() < 8) return;
    const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0]
      .map(function(h) { return String(h || '').trim().toLowerCase(); });
    if (headers.indexOf('moy dibels level') !== -1 || headers.indexOf('moy ixl level') !== -1 ||
        headers.indexOf('moy dibels score') !== -1 || headers.indexOf('moy ixl score') !== -1) {
      dataTabs.push(name);
    }
  });

  // The demo class is offered last, and opens first only when the spreadsheet has no data tab yet
  const requestedSheet = requestedTabName && requestedTabName !== DEMO_TAB_NAME ? ss.getSheetByName(requestedTabName) : null;
  const isDemo = requestedTabName === DEMO_TAB_NAME || (!requestedSheet && dataTabs.length === 0);
  const tabChoices = dataTabs.concat([DEMO_TAB_NAME]);

  let sheet = null;
  if (isDemo) {
    sheet = null;
  } else if (requestedSheet) {
    sheet = requestedSheet;
  } else {
    sheet = ss.getSheetByName(dataTabs[0]);
  }
  const sheetName = isDemo ? DEMO_TAB_NAME : sheet.getName();

  const demoGrid = isDemo ? buildDemoGrid_() : null;
  const lastRow = isDemo ? demoGrid.length : sheet.getLastRow();
  const lastCol = isDemo ? demoGrid[0].length : sheet.getLastColumn();
  const todayIso = Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), 'yyyy-MM-dd');

  if (lastRow < 2) {
    return {
      authorized: true,
      user: userInfo,
      settings: settings,
      benchmarkGoals: { DIBELS: DIBELS_8TH_GOALS, IXL: IXL_GOALS },
      sheetName: sheetName,
      availableTabs: tabChoices,
      isDemo: isDemo,
      asOfDate: todayIso,
      hasGradesPopulated: false,
      tutoringGroupNames: readTutoringGroupNames_(ss, sheetName),
      tutoringMoves: readTutoringMoves_(ss, sheetName),
      students: []
    };
  }

  let rawVals, dispVals;
  if (isDemo) {
    rawVals = demoGrid;
    dispVals = demoGrid.map(function(row) { return row.map(function(v) { return v === null ? '' : String(v); }); });
  } else {
    const range = sheet.getRange(1, 1, lastRow, lastCol);
    rawVals = range.getValues();
    dispVals = range.getDisplayValues();
  }

  const colMap = {};
  dispVals[0].forEach(function(h, i) {
    const clean = String(h || '').trim().replace(/\s+/g, ' ').toLowerCase();
    if (clean && colMap[clean] === undefined) colMap[clean] = i;
  });

  function getStr(r, colName) {
    const idx = colMap[colName];
    return idx === undefined ? '' : String(dispVals[r][idx] || '').trim();
  }

  /**
   * Strictly parses finite numeric cell values while rejecting dates, formula errors,
   * placeholders ('--', 'Incomplete', 'N/A'), and non-numeric strings.
   */
  function getNum(r, colName) {
    const idx = colMap[colName];
    if (idx === undefined) return null;
    const raw = rawVals[r][idx];
    const disp = String(dispVals[r][idx] || '').trim();
    if (!disp) return null;
    const low = disp.toLowerCase();
    if (low === '--' || low === '-' || low === 'incomplete' || low === 'n/a' || low === 'na' || low === 'missing' || low.charAt(0) === '#') {
      return null;
    }
    if (raw instanceof Date || typeof raw === 'boolean') return null;
    if (typeof raw === 'number' && Number.isFinite(raw)) return raw;
    const cleaned = disp.replace(/,/g, '');
    if (!/^[+-]?\d+(\.\d+)?$/.test(cleaned)) return null;
    const n = Number(cleaned);
    return Number.isFinite(n) ? n : null;
  }

  const historyCols = findHistoryColumns_(Object.keys(colMap));

  const students = [];
  const comparison = { DIBELS: { school: null, grades: {} }, IXL: { school: null, grades: {} } };
  let gradedStudentCount = 0;

  for (let r = 1; r < lastRow; r++) {
    const hasData = dispVals[r].some(function(c) { return String(c || '').trim() !== ''; });
    if (!hasData) continue;

    const sheetRow = r + 1;
    const rawId = getStr(r, 'student id');
    const rawName = getStr(r, 'name');
    const grade = normalizeGrade_(getStr(r, 'grade'));
    const homeroom = getStr(r, 'homeroom') || 'Unassigned';
    const tutoringRaw = getStr(r, 'tutoring');
    const tutoring = tutoringRaw.toLowerCase() === 'yes';

    // Parse DIBELS (uses official DIBELS 8th Ed grade cutoffs when Grade is present; falls back to export level label)
    const boyDibels = parseDibels_(getStr(r, 'boy dibels level'), getNum(r, 'boy dibels score'), grade, 'BOY');
    const moyDibels = parseDibels_(getStr(r, 'moy dibels level'), getNum(r, 'moy dibels score'), grade, 'MOY');
    const dibelsEval = evaluateGrowthToTarget_(
      boyDibels, moyDibels, 'DIBELS', grade, DIBELS_8TH_GOALS[grade] || null, settings.DIBELS_NEAR_BENCHMARK_PTS
    );

    // Parse IXL (uses export level label, plus IXL grade-level targets when Grade is present)
    const boyIxl = parseIxl_(getStr(r, 'boy ixl level'), getNum(r, 'boy ixl score'), grade, 'BOY');
    const moyIxl = parseIxl_(getStr(r, 'moy ixl level'), getNum(r, 'moy ixl score'), grade, 'MOY');
    const ixlEval = evaluateGrowthToTarget_(
      boyIxl, moyIxl, 'IXL', grade, IXL_GOALS[grade] || null, settings.IXL_NEAR_BENCHMARK_PTS
    );

    // Anonymous school/grade counts cover every student, so they are tallied before the access check.
    // Everyone may see the made-up demo students.
    const visible = isDemo || canAccessStudent_(userInfo, grade, homeroom);
    tallyComparison_(comparison, grade, { DIBELS: dibelsEval, IXL: ixlEval }, visible);

    if (!visible) continue;
    if (grade !== 'Unassigned') gradedStudentCount++;

    const studentKey = rawId || ('ROW-' + sheetRow);
    const displayName = rawName || ('Student #' + (students.length + 1) + ' (Row ' + sheetRow + ')');

    students.push({
      sheetRow: sheetRow,
      student_key: studentKey,
      name: displayName,
      grade: grade,
      cohort: getStr(r, 'graduation cohort') || 'Unassigned',
      homeroom: homeroom,
      tutoring: tutoring,
      tutoringRaw: tutoringRaw || '#N/A',
      tutoringGroup: getStr(r, TUTORING_GROUP_HEADER.toLowerCase()),
      tutoringTeacher: getStr(r, TUTORING_TEACHER_HEADER.toLowerCase()),
      // CORE Phonics Survey as typed: section letter (or PASS) and score. Interpreted by parsePhonics() in Index.html
      phonics: { section: getStr(r, 'cp moy s'), score: getStr(r, 'cp moy #') },
      history: readHistory_(historyCols, r, getStr, getNum),
      demographics: userInfo.canSeeDemographics ? {
        race: getStr(r, 'race/ethnicity') || 'Unspecified',
        gender: getStr(r, 'gender') || 'Unspecified',
        sped: getStr(r, 'sped') || 'No',
        disadvantaged: getStr(r, 'disadvantaged') || 'No',
        el: getStr(r, 'el') || 'No',
        kaiapuni: getStr(r, 'kaiapuni') || 'No',
        plan504: getStr(r, '504') || 'No'
      } : null,
      assessments: {
        DIBELS: dibelsEval,
        IXL: ixlEval
      }
    });
  }

  return {
    authorized: true,
    user: userInfo,
    settings: settings,
    benchmarkGoals: { DIBELS: DIBELS_8TH_GOALS, IXL: IXL_GOALS },
    sheetName: sheetName,
    availableTabs: tabChoices,
    isDemo: isDemo,
    asOfDate: todayIso,
    hasGradesPopulated: gradedStudentCount > 0,
    historyColumns: historyCols,
    tutoringGroupNames: isDemo ? {} : readTutoringGroupNames_(ss, sheetName),
    tutoringMoves: isDemo ? {} : readTutoringMoves_(ss, sheetName),
    students: students,
    comparison: finalizeComparison_(comparison, userInfo, settings.MIN_DEMOGRAPHIC_GROUP_SIZE)
  };
}

/* ==========================================================================
   PRIOR-YEAR HISTORY
   ========================================================================== */

/**
 * Finds prior-year columns: any header starting with a school year, such as "25-26 ELA MOY" or
 * "24-25 MOY Math". Columns without a year are always this year's data. Expects lowercase headers.
 * Prior-year attendance columns are skipped on purpose (the dashboard shows assessment data only).
 * Returns { years: ['24-25', '25-26'], cols: { '25-26': { elaMoy: header, ... } }, ignored: [header] }.
 */
function findHistoryColumns_(headers) {
  const out = { years: [], cols: {}, ignored: [] };
  headers.forEach(function(header) {
    const m = header.match(/^(?:sy\s*)?(?:20)?(\d{2})\s*[-\u2013\/]\s*(?:20)?(\d{2})\s+(.+)$/);
    if (!m || (Number(m[1]) + 1) % 100 !== Number(m[2])) return;
    const year = m[1] + '-' + m[2], rest = m[3];
    const subj = /\b(?:ela|dibels|reading)\b/.test(rest) ? 'ela' : (/\b(?:math|ixl)\b/.test(rest) ? 'math' : '');
    const term = (rest.match(/\b(boy|moy|eoy)\b/) || [])[1];
    let key = null;
    if (subj && /\bgrow/.test(rest)) key = subj + 'Growth';
    else if (subj && term && !/\bscore\b/.test(rest)) key = subj + term.charAt(0).toUpperCase() + term.slice(1);
    else if (!subj && /\b(?:attn|attendance|absen\w*|tard\w*)\b/.test(rest)) return;

    if (!key || (out.cols[year] && out.cols[year][key])) { out.ignored.push(header); return; }
    if (!out.cols[year]) { out.cols[year] = {}; out.years.push(year); }
    out.cols[year][key] = header;
  });
  out.years.sort();
  return out;
}

/** One entry per prior year that has any data for this student. "null", "#N/A" and blanks count as no data. */
function readHistory_(historyCols, r, getStr, getNum) {
  const out = [];
  historyCols.years.forEach(function(year) {
    const cols = historyCols.cols[year], e = { year: year };
    Object.keys(cols).forEach(function(key) {
      let v = null;
      if (key === 'elaGrowth' || key === 'mathGrowth') {
        // ELA growth is a rating such as "2. Above Average"; math growth is points
        v = getNum(r, cols[key]);
        const text = getStr(r, cols[key]).replace(/^\d+\s*[.):-]\s*/, '');
        if (v === null && /average|typical|expected/i.test(text)) v = text;
      } else v = historyLevel_(getStr(r, cols[key]), key.indexOf('ela') === 0);
      if (v !== null) e[key] = v;
    });
    // The export shows 0 growth for some students who were never tested
    ['ela', 'math'].forEach(function(s) {
      if (e[s + 'Growth'] === 0 && !e[s + 'Boy'] && !e[s + 'Moy'] && !e[s + 'Eoy']) delete e[s + 'Growth'];
    });
    if (Object.keys(e).length > 1) out.push(e);
  });
  return out;
}

/** Returns the same level names used for this year's data, or null when the cell isn't a level. */
function historyLevel_(raw, isEla) {
  const s = raw.toLowerCase().replace(/^\d+\s*[.):-]\s*/, '').replace(/\s+/g, ' ');
  const names = isEla
    ? { 'well below benchmark': 'Well Below Benchmark', 'below benchmark': 'Below Benchmark', 'at benchmark': 'At Benchmark', 'above benchmark': 'Above Benchmark' }
    : { 'far below grade': 'Far below grade', 'below grade': 'Below grade', 'on grade': 'On grade', 'above grade': 'Above grade' };
  return names[s] || null;
}

/* ==========================================================================
   BENCHMARK STATUS & GROWTH-TO-TARGET ENGINE
   ========================================================================== */

/**
 * Normalizes common grade spellings ("Grade K", "Kindergarten", "01", "1st", "First Grade") to
 * the keys used by the goal tables: PK, K, 1-12. Unrecognized text is returned as typed.
 */
function normalizeGrade_(g) {
  const s = String(g || '').trim().toUpperCase()
    .replace(/^(?:GRADE|GR\.?|G(?=\d))\s*/, '')
    .replace(/\s*GRADE$/, '')
    .trim();
  if (!s) return 'Unassigned';
  if (/^(?:PK|PRE-?\s?K(?:INDERGARTEN)?)$/.test(s)) return 'PK';
  if (/^(?:K|KG|KDG|KINDER|KINDERGARTEN)$/.test(s)) return 'K';
  const num = s.match(/^(\d{1,2})(?:\.0+)?(?:ST|ND|RD|TH)?$/);
  if (num) return Number(num[1]) === 0 ? 'K' : String(Number(num[1]));
  const word = ['FIRST', 'SECOND', 'THIRD', 'FOURTH', 'FIFTH', 'SIXTH', 'SEVENTH', 'EIGHTH'].indexOf(s);
  return word !== -1 ? String(word + 1) : s;
}

function parseDibels_(rawLevel, score, grade, win) {
  let clean = String(rawLevel || '').trim();
  const low = clean.toLowerCase();
  const validScore = (score !== null && Number.isFinite(score)) ? score : null;

  if ((!clean || low === '--') && validScore !== null && DIBELS_8TH_GOALS[grade] && DIBELS_8TH_GOALS[grade][win]) {
    const cut = DIBELS_8TH_GOALS[grade][win];
    if (validScore >= cut.blue) clean = 'Above Benchmark';
    else if (validScore >= cut.core) clean = 'At Benchmark';
    else if (validScore >= cut.strategic) clean = 'Below Benchmark';
    else clean = 'Well Below Benchmark';
  }

  const normLow = clean.toLowerCase();
  if ((!clean || normLow === '--') && validScore !== null) {
    // Score present but no level label or grade goals to rate it against: keep the score, leave the level unrated
    return { rawLevel: 'Missing', specTier: 'Missing', exactRank: null, specRank: null, atBenchmark: null, score: validScore, hasScore: false, hasNumericScore: true };
  }
  if (!clean || normLow === '--' || normLow === 'incomplete' || normLow === 'missing') {
    return { rawLevel: 'Missing', specTier: 'Missing', exactRank: null, specRank: null, atBenchmark: null, score: null, hasScore: false, hasNumericScore: false };
  }
  if (normLow === 'above benchmark') {
    return { rawLevel: 'Above Benchmark', specTier: 'Core', exactRank: 4, specRank: 3, atBenchmark: true, score: validScore, hasScore: true, hasNumericScore: validScore !== null };
  }
  if (normLow === 'at benchmark') {
    return { rawLevel: 'At Benchmark', specTier: 'Core', exactRank: 3, specRank: 3, atBenchmark: true, score: validScore, hasScore: true, hasNumericScore: validScore !== null };
  }
  if (normLow === 'below benchmark') {
    return { rawLevel: 'Below Benchmark', specTier: 'Strategic', exactRank: 2, specRank: 2, atBenchmark: false, score: validScore, hasScore: true, hasNumericScore: validScore !== null };
  }
  if (normLow === 'well below benchmark') {
    return { rawLevel: 'Well Below Benchmark', specTier: 'Intensive', exactRank: 1, specRank: 1, atBenchmark: false, score: validScore, hasScore: true, hasNumericScore: validScore !== null };
  }
  return { rawLevel: clean, specTier: clean, exactRank: null, specRank: null, atBenchmark: null, score: validScore, hasScore: validScore !== null, hasNumericScore: validScore !== null };
}

function parseIxl_(rawLevel, score, grade, win) {
  let clean = String(rawLevel || '').trim();
  const low = clean.toLowerCase();
  const validScore = (score !== null && Number.isFinite(score)) ? score : null;

  if ((!clean || low === '--') && validScore !== null && IXL_GOALS[grade] && IXL_GOALS[grade][win]) {
    const cut = IXL_GOALS[grade][win];
    if (validScore >= cut.blue) clean = 'Above grade';
    else if (validScore >= cut.core) clean = 'On grade';
    else if (validScore >= Math.max(10, cut.core - 100)) clean = 'Below grade';
    else clean = 'Far below grade';
  }

  const normLow = clean.toLowerCase();
  if ((!clean || normLow === '--') && validScore !== null) {
    // Score present but no level label or grade goals to rate it against: keep the score, leave the level unrated
    return { rawLevel: 'Missing', specTier: 'Missing', exactRank: null, specRank: null, atBenchmark: null, score: validScore, hasScore: false, hasNumericScore: true };
  }
  if (!clean || normLow === '--' || normLow === 'incomplete' || normLow === 'missing') {
    return { rawLevel: 'Missing', specTier: 'Missing', exactRank: null, specRank: null, atBenchmark: null, score: null, hasScore: false, hasNumericScore: false };
  }
  if (normLow === 'above grade') {
    return { rawLevel: 'Above grade', specTier: 'Above Grade', exactRank: 4, specRank: 3, atBenchmark: true, score: validScore, hasScore: true, hasNumericScore: validScore !== null };
  }
  if (normLow === 'on grade') {
    return { rawLevel: 'On grade', specTier: 'On Grade', exactRank: 3, specRank: 3, atBenchmark: true, score: validScore, hasScore: true, hasNumericScore: validScore !== null };
  }
  if (normLow === 'below grade') {
    return { rawLevel: 'Below grade', specTier: 'Below Grade', exactRank: 2, specRank: 2, atBenchmark: false, score: validScore, hasScore: true, hasNumericScore: validScore !== null };
  }
  if (normLow === 'far below grade') {
    return { rawLevel: 'Far below grade', specTier: 'Far Below Grade', exactRank: 1, specRank: 1, atBenchmark: false, score: validScore, hasScore: true, hasNumericScore: validScore !== null };
  }
  return { rawLevel: clean, specTier: clean, exactRank: null, specRank: null, atBenchmark: null, score: validScore, hasScore: validScore !== null, hasNumericScore: validScore !== null };
}

/** Points of leeway around the expected rise that still count as growing on pace. */
function paceTolerance_(expectedMoyRise) {
  return Math.max(4, Math.round(expectedMoyRise * 0.15));
}

function classifyGrowthPace_(scoreDelta, expectedMoyRise, exactShift, type) {
  if (scoreDelta === null || !Number.isFinite(scoreDelta)) {
    return { id: 'INCOMPLETE', label: 'Incomplete BOY/MOY Score' };
  }
  if (scoreDelta <= 0) {
    return { id: 'NONE_BACKWARD', label: 'Not growing or going backwards' };
  }
  if (expectedMoyRise !== null && expectedMoyRise > 0) {
    const tol = paceTolerance_(expectedMoyRise);
    if (scoreDelta >= expectedMoyRise + tol) return { id: 'FASTER', label: 'Growing faster than expected' };
    if (scoreDelta >= expectedMoyRise - tol) return { id: 'ADEQUATE', label: 'Growing adequately' };
    return { id: 'LAGGING', label: 'Growing but not fast enough' };
  }
  if (exactShift !== null) {
    if (exactShift > 0) return { id: 'FASTER', label: 'Growing faster than expected' };
    if (exactShift === 0) return { id: 'ADEQUATE', label: 'Growing adequately' };
    return { id: 'LAGGING', label: 'Growing but not fast enough' };
  }
  const fallbackExpected = type === 'DIBELS' ? 58 : 50;
  const fallbackTol = Math.round(fallbackExpected * 0.15);
  if (scoreDelta >= fallbackExpected + fallbackTol) return { id: 'FASTER', label: 'Growing faster than expected' };
  if (scoreDelta >= fallbackExpected - fallbackTol) return { id: 'ADEQUATE', label: 'Growing adequately' };
  return { id: 'LAGGING', label: 'Growing but not fast enough' };
}

function evaluateGrowthToTarget_(boy, moy, type, grade, gradeGoals, nearPtsThreshold) {
  const hasBothScores = boy.hasNumericScore && moy.hasNumericScore;
  const scoreDelta = hasBothScores ? Math.round((moy.score - boy.score) * 10) / 10 : null;
  const exactShift = (boy.exactRank !== null && moy.exactRank !== null) ? (moy.exactRank - boy.exactRank) : null;
  const specShift = (boy.specRank !== null && moy.specRank !== null) ? (moy.specRank - boy.specRank) : null;
  const slipped = type === 'DIBELS' ? (specShift !== null && specShift < 0) : (exactShift !== null && exactShift < 0);

  const boyTarget = (gradeGoals && gradeGoals.BOY) ? gradeGoals.BOY.core : null;
  const moyTarget = (gradeGoals && gradeGoals.MOY) ? gradeGoals.MOY.core : null;
  const moyStrategic = (gradeGoals && gradeGoals.MOY && gradeGoals.MOY.strategic) ? gradeGoals.MOY.strategic : null;
  const eoyTarget = (gradeGoals && gradeGoals.EOY) ? gradeGoals.EOY.core : null;

  const expectedMoyRise = (boyTarget !== null && moyTarget !== null) ? (moyTarget - boyTarget) : null;
  const expectedAnnualRise = (boyTarget !== null && eoyTarget !== null) ? (eoyTarget - boyTarget) : null;
  const moyTargetDiff = (moy.hasNumericScore && moyTarget !== null) ? Math.round((moy.score - moyTarget) * 10) / 10 : null;
  const ptsToEoyTarget = (moy.hasNumericScore && eoyTarget !== null) ? Math.max(0, Math.round((eoyTarget - moy.score) * 10) / 10) : null;

  const nearBenchmark = (
    nearPtsThreshold !== null && nearPtsThreshold > 0 && moy.hasNumericScore && moyTarget !== null &&
    moy.atBenchmark === false && (moyTarget - moy.score) >= 1 && (moyTarget - moy.score) <= nearPtsThreshold
  );

  const benchmarkPacePct = (scoreDelta !== null && expectedMoyRise !== null && expectedMoyRise > 0)
    ? Math.round((scoreDelta / expectedMoyRise) * 100)
    : null;

  let gapClosedPct = null;
  let personalMoyGoalPts = null;
  if (boy.hasNumericScore && moyTarget !== null) {
    personalMoyGoalPts = Math.max(0, Math.round((moyTarget - boy.score) * 10) / 10);
    if (moy.hasNumericScore && personalMoyGoalPts > 0) {
      gapClosedPct = Math.max(0, Math.min(150, Math.round(((moy.score - boy.score) / personalMoyGoalPts) * 100)));
    } else if (moy.hasNumericScore && personalMoyGoalPts === 0) {
      gapClosedPct = moy.score >= moyTarget ? 100 : 0;
    }
  }

  let eoyRunwayPct = null;
  if (moy.hasNumericScore && eoyTarget !== null && boyTarget !== null) {
    const base = boy.hasNumericScore ? Math.min(boy.score, boyTarget) : Math.max(0, boyTarget - 40);
    const denom = eoyTarget - base;
    if (denom > 0) eoyRunwayPct = Math.max(0, Math.min(100, Math.round(((moy.score - base) / denom) * 100)));
  }

  let quadrant = 'Not available';
  let growthStrong = null;
  if (boy.hasScore && moy.hasScore && moy.atBenchmark !== null) {
    if (moy.atBenchmark) {
      const heldPace = (expectedMoyRise !== null && scoreDelta !== null) ? (scoreDelta >= expectedMoyRise - paceTolerance_(expectedMoyRise) || moy.exactRank === 4) : (exactShift !== null && exactShift >= 0);
      quadrant = heldPace ? 'Extend' : 'Coasting';
      growthStrong = heldPace;
    } else {
      const closingGap = (exactShift !== null && exactShift > 0) || (expectedMoyRise !== null && scoreDelta !== null && scoreDelta > expectedMoyRise);
      quadrant = closingGap ? 'Working' : 'Change the plan';
      growthStrong = closingGap;
    }
  }

  const paceCat = classifyGrowthPace_(scoreDelta, expectedMoyRise, exactShift, type);

  return {
    boyLevel: boy.rawLevel, moyLevel: moy.rawLevel, boySpecTier: boy.specTier, moySpecTier: moy.specTier,
    boyScore: boy.score, moyScore: moy.score, boyHasScore: boy.hasScore, moyHasScore: moy.hasScore,
    boyHasNumericScore: boy.hasNumericScore, moyHasNumericScore: moy.hasNumericScore,
    boyAtBenchmark: boy.atBenchmark, moyAtBenchmark: moy.atBenchmark,
    scoreDelta: scoreDelta, tierShift: exactShift, specShift: specShift, slipped: slipped,
    nearBenchmark: nearBenchmark, quadrant: quadrant, growthStrong: growthStrong,
    growthGroupId: paceCat.id, growthGroup: paceCat.label,
    hasTargets: moyTarget !== null, boyTarget: boyTarget, moyStrategicTarget: moyStrategic,
    moyTarget: moyTarget, eoyTarget: eoyTarget, expectedMoyRise: expectedMoyRise,
    expectedAnnualRise: expectedAnnualRise, personalMoyGoalPts: personalMoyGoalPts,
    moyTargetDiff: moyTargetDiff, ptsToEoyTarget: ptsToEoyTarget,
    benchmarkPacePct: benchmarkPacePct, gapClosedPct: gapClosedPct, eoyRunwayPct: eoyRunwayPct
  };
}

/* ==========================================================================
   OPTIONAL ROLE FILTERING & PRIVACY SUPPRESSION
   ========================================================================== */

/**
 * True only when the signed-in user can edit the spreadsheet itself. getEditors() throws for
 * accounts without edit access, which is treated as "not an editor".
 */
function isSpreadsheetEditor_(ss, email) {
  if (!email) return false;
  try {
    const editors = ss.getEditors().map(function(u) { return String(u.getEmail() || '').trim().toLowerCase(); });
    if (editors.indexOf(email) !== -1) return true;
    // Editors through a group or shared drive may not be listed individually. If the script is running
    // as this user, getEditors() succeeding already proves they have edit access.
    return String(Session.getEffectiveUser().getEmail() || '').trim().toLowerCase() === email;
  } catch (e) {
    return false;
  }
}

/**
 * Roles come from the 'Staff' tab (email | role | grade | homeroom). Until that tab lists someone,
 * only people who can edit the spreadsheet get in (as admin); everyone else is refused.
 */
function resolveUserRole_(ss) {
  const email = String(Session.getActiveUser().getEmail() || '').trim().toLowerCase();
  const staffSheet = ss.getSheetByName('Staff');

  if (!staffSheet || staffSheet.getLastRow() < 2) {
    if (!isSpreadsheetEditor_(ss, email)) {
      return { authorized: false, reason: 'Staff access is not set up yet. Ask the spreadsheet owner to add a "Staff" tab with email, role, grade and homeroom columns, and list you on it.' };
    }
    return { authorized: true, email: email, role: 'admin', defaultView: 'CORE_CHECK', canSeeDemographics: true, allowedGrades: [], allowedHomerooms: [] };
  }
  if (!email) return { authorized: false, reason: 'Please sign in with your school Google account.' };

  const vals = staffSheet.getDataRange().getDisplayValues();
  const headers = vals[0].map(function(h) { return String(h || '').trim().toLowerCase(); });
  const eIdx = headers.indexOf('email'), rIdx = headers.indexOf('role'), gIdx = headers.indexOf('grade'), hIdx = headers.indexOf('homeroom');

  let role = null;
  const grades = {}, homerooms = {};
  for (let i = 1; i < vals.length; i++) {
    if (String(vals[i][eIdx] || '').trim().toLowerCase() === email) {
      const r = String(vals[i][rIdx] || 'teacher').trim().toLowerCase();
      if (r === 'admin' || r === 'administrator') role = 'admin';
      else if ((r === 'grade team' || r === 'grade_team') && role !== 'admin') role = 'grade team';
      else if (!role) role = 'teacher';
      if (gIdx !== -1 && vals[i][gIdx]) grades[normalizeGrade_(vals[i][gIdx])] = true;
      if (hIdx !== -1 && vals[i][hIdx]) homerooms[String(vals[i][hIdx]).trim()] = true;
    }
  }
  if (!role) return { authorized: false, reason: 'Your email (' + email + ') is not listed on the Staff tab.' };

  return {
    authorized: true, email: email, role: role,
    defaultView: role === 'admin' ? 'CORE_CHECK' : 'MONDAY_LIST',
    canSeeDemographics: role === 'admin',
    allowedGrades: Object.keys(grades), allowedHomerooms: Object.keys(homerooms)
  };
}

function canAccessStudent_(userInfo, grade, homeroom) {
  if (userInfo.role === 'admin') return true;
  if (userInfo.role === 'grade team') return userInfo.allowedGrades.indexOf(grade) !== -1;
  if (userInfo.role === 'teacher') return userInfo.allowedHomerooms.indexOf(homeroom) !== -1;
  return false;
}

/**
 * Adds one student to the anonymous whole-school and grade counts used on teacher packets.
 * Field names match summarizeScope() in Index.html.
 */
function tallyComparison_(comparison, grade, assessments, visible) {
  Object.keys(comparison).forEach(function(subj) {
    const c = comparison[subj];
    const a = assessments[subj];
    if (!c.school) c.school = newScopeStats_();
    if (!c.grades[grade]) c.grades[grade] = newScopeStats_();
    [c.school, c.grades[grade]].forEach(function(t) {
      t.n++;
      if (visible) t.visible++;
      const key = a.boyLevel + '|' + a.moyLevel;
      t.pairs[key] = (t.pairs[key] || 0) + 1;
      if (a.moyHasScore) { t.moyTested++; if (a.moyAtBenchmark) t.moyAt++; }
      if (a.boyHasScore && a.moyHasScore) {
        t.both++;
        if (a.boyAtBenchmark) { t.holdDenom++; if (a.moyAtBenchmark) t.held++; }
      }
      if (a.nearBenchmark) t.near++;
    });
  });
}

function newScopeStats_() {
  return { n: 0, visible: 0, pairs: {}, moyTested: 0, moyAt: 0, both: 0, holdDenom: 0, held: 0, near: 0 };
}

/**
 * For non-admins, hides a scope when it adds only a few students beyond the ones they can already see,
 * because subtracting their own class would reveal those students' results.
 */
function finalizeComparison_(comparison, userInfo, minSize) {
  function clean(t) {
    if (!t) return null;
    const others = t.n - t.visible;
    if (userInfo.role !== 'admin' && others > 0 && others < minSize) return { suppressed: true };
    delete t.visible;
    return t;
  }
  Object.keys(comparison).forEach(function(subj) {
    const c = comparison[subj];
    c.school = clean(c.school);
    Object.keys(c.grades).forEach(function(g) {
      // Non-admins only need the grades they have students in
      if (userInfo.role !== 'admin' && c.grades[g].visible === 0) delete c.grades[g];
      else c.grades[g] = clean(c.grades[g]);
    });
  });
  return comparison;
}

/* ==========================================================================
   TUTORING GROUP NAMES (shared by everyone, stored on a hidden tab)
   ========================================================================== */

/** { groupKey: name } for one data tab. */
function readTutoringGroupNames_(ss, dataTab) {
  const sh = ss.getSheetByName(TUTORING_NAMES_TAB);
  const out = {};
  if (!sh || sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, 3).getDisplayValues().forEach(function(r) {
    if (String(r[0]) === dataTab && r[1] && String(r[2]).trim()) out[String(r[1])] = String(r[2]).trim();
  });
  return out;
}

/**
 * Saves (or, with a blank name, removes) one tutoring group's name. Called from Index.html.
 * Returns the tab's names after the change.
 */
function saveTutoringGroupName(dataTab, groupKey, name) {
  assertNotDemo_(dataTab);
  const ss = getTargetSpreadsheet_();
  const userInfo = resolveUserRole_(ss);
  if (!userInfo.authorized) throw new Error(userInfo.reason || 'Not authorized.');
  dataTab = String(dataTab || '').trim();
  groupKey = String(groupKey || '').trim().slice(0, 200);
  name = String(name || '').trim().slice(0, 80);
  if (!dataTab || !groupKey) throw new Error('Missing tab or group.');
  if (/^[=+\-@]/.test(name)) name = "'" + name; // stored as text, never as a formula

  const lock = LockService.getDocumentLock() || LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    let sh = ss.getSheetByName(TUTORING_NAMES_TAB);
    if (!sh) {
      sh = ss.insertSheet(TUTORING_NAMES_TAB);
      sh.getRange(1, 1, 1, 5).setValues([['Data Tab', 'Group Key', 'Name', 'Updated By', 'Updated At']]).setFontWeight('bold');
      sh.setFrozenRows(1);
      sh.hideSheet();
    }
    const last = sh.getLastRow();
    let row = -1;
    if (last >= 2) {
      const vals = sh.getRange(2, 1, last - 1, 2).getDisplayValues();
      for (let i = 0; i < vals.length; i++) {
        if (vals[i][0] === dataTab && vals[i][1] === groupKey) { row = i + 2; break; }
      }
    }
    if (!name) {
      if (row !== -1) sh.deleteRow(row);
    } else {
      const rec = [[dataTab, groupKey, name, userInfo.email || '', new Date()]];
      if (row === -1) sh.appendRow(rec[0]);
      else sh.getRange(row, 1, 1, 5).setValues(rec);
    }
  } finally {
    lock.releaseLock();
  }
  return readTutoringGroupNames_(ss, dataTab);
}

/* ==========================================================================
   TUTORING GROUP MOVES (drag and drop) AND THE "TUTORING GROUP" COLUMN
   ========================================================================== */

function getOrCreateHiddenTab_(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.hideSheet();
  }
  return sh;
}

function withDocLock_(fn) {
  const lock = LockService.getDocumentLock() || LockService.getScriptLock();
  lock.waitLock(15000);
  try { return fn(); } finally { lock.releaseLock(); }
}

/** { scope: { studentKey: groupId } } for one data tab. */
function readTutoringMoves_(ss, dataTab) {
  const sh = ss.getSheetByName(TUTORING_MOVES_TAB);
  const out = {};
  if (!sh || sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, 4).getDisplayValues().forEach(function(r) {
    if (String(r[0]) !== dataTab || !r[1] || !r[2] || !r[3]) return;
    (out[r[1]] = out[r[1]] || {})[r[2]] = r[3];
  });
  return out;
}

/**
 * Records hand moves for one grouping scope. moves: [{ studentKey, groupId }]; a blank groupId removes the
 * student's move (back to the computed group). clearScope: true first removes every move in the scope.
 * Then writes the Tutoring Group column (see writeTutoringGroupColumn_). Returns { moves, written }.
 */
function saveTutoringMoves(dataTab, scope, moves, clearScope, columnUpdates) {
  assertNotDemo_(dataTab);
  const ss = getTargetSpreadsheet_();
  const userInfo = resolveUserRole_(ss);
  if (!userInfo.authorized) throw new Error(userInfo.reason || 'Not authorized.');
  dataTab = String(dataTab || '').trim();
  scope = String(scope || '').trim().slice(0, 300);
  if (!dataTab || !scope || !ss.getSheetByName(dataTab)) throw new Error('Unknown data tab.');
  const allowedKeys = getAccessibleStudentKeys_(ss.getSheetByName(dataTab), userInfo);

  return withDocLock_(function() {
    const sh = getOrCreateHiddenTab_(ss, TUTORING_MOVES_TAB, ['Data Tab', 'Scope', 'Student Key', 'Group ID', 'Updated By', 'Updated At']);
    const last = sh.getLastRow();
    const vals = last >= 2 ? sh.getRange(2, 1, last - 1, 6).getValues() : [];
    let rows = vals.filter(function(r) {
      if (String(r[0]) !== dataTab || String(r[1]) !== scope) return true;
      if (!clearScope) return true;
      return !allowedKeys[String(r[2])]; // only remove moves for students this user can see
    });
    (moves || []).forEach(function(m) {
      const key = String(m.studentKey || '');
      const gid = String(m.groupId || '').slice(0, 60);
      if (!allowedKeys[key]) return;
      rows = rows.filter(function(r) { return !(String(r[0]) === dataTab && String(r[1]) === scope && String(r[2]) === key); });
      if (gid) rows.push([dataTab, scope, key, gid, userInfo.email || '', new Date()]);
    });
    if (last >= 2) sh.getRange(2, 1, last - 1, 6).clearContent();
    if (rows.length) sh.getRange(2, 1, rows.length, 6).setValues(rows);
    const written = writeTutoringGroupColumn_(ss, dataTab, userInfo, columnUpdates || []);
    return { moves: readTutoringMoves_(ss, dataTab), written: written };
  });
}

/** Writes the Tutoring Group column only. updates: [{ sheetRow, studentKey, group }]. Returns how many cells changed. */
function saveTutoringGroupColumn(dataTab, updates) {
  assertNotDemo_(dataTab);
  const ss = getTargetSpreadsheet_();
  const userInfo = resolveUserRole_(ss);
  if (!userInfo.authorized) throw new Error(userInfo.reason || 'Not authorized.');
  return withDocLock_(function() { return writeTutoringGroupColumn_(ss, String(dataTab || ''), userInfo, updates || []); });
}

/** Student keys (as the dashboard builds them) that this user may see on a data tab. */
function getAccessibleStudentKeys_(sheet, userInfo) {
  const vals = sheet.getDataRange().getDisplayValues();
  const head = vals[0].map(function(h) { return String(h || '').trim().replace(/\s+/g, ' ').toLowerCase(); });
  const idC = head.indexOf('student id'), gC = head.indexOf('grade'), hC = head.indexOf('homeroom');
  const out = {};
  for (let i = 1; i < vals.length; i++) {
    const key = (idC !== -1 && String(vals[i][idC]).trim()) || ('ROW-' + (i + 1));
    const grade = normalizeGrade_(gC !== -1 ? String(vals[i][gC]).trim() : '');
    const hr = (hC !== -1 && String(vals[i][hC]).trim()) || 'Unassigned';
    if (canAccessStudent_(userInfo, grade, hr)) out[key] = i + 1;
  }
  return out;
}

/**
 * Puts each student's group name in the data tab's "Tutoring Group" column, adding the column after the last one
 * if needed. Rows are found by Student ID, so the write lands on the right student even if the tab was re-sorted.
 * Only students the user can see are written. Names are stored as text, never as formulas.
 */
function writeTutoringGroupColumn_(ss, dataTab, userInfo, updates) {
  if (!updates.length) return 0;
  const sheet = ss.getSheetByName(dataTab);
  if (!sheet) throw new Error('Unknown data tab.');
  const keyRows = getAccessibleStudentKeys_(sheet, userInfo);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return 0;
  // Each field is written only when the update carries it (older pages send just the group)
  const fields = [{ key: 'group', header: TUTORING_GROUP_HEADER }, { key: 'teacher', header: TUTORING_TEACHER_HEADER }]
    .filter(function(f) { return updates.some(function(u) { return u[f.key] !== undefined && u[f.key] !== null; }); });
  let changed = 0;
  fields.forEach(function(f) {
    const lastCol = sheet.getLastColumn();
    const head = sheet.getRange(1, 1, 1, lastCol).getDisplayValues()[0].map(function(h) { return String(h || '').trim().replace(/\s+/g, ' ').toLowerCase(); });
    let col = head.indexOf(f.header.toLowerCase()) + 1;
    if (!col) {
      col = lastCol + 1;
      sheet.getRange(1, col).setValue(f.header).setFontWeight('bold');
    }
    const range = sheet.getRange(2, col, lastRow - 1, 1);
    const cur = range.getValues();
    let n = 0;
    updates.forEach(function(u) {
      const row = keyRows[String(u.studentKey || '')];
      if (!row || u[f.key] === undefined || u[f.key] === null) return;
      let v = String(u[f.key]).trim().slice(0, 120);
      if (/^[=+\-@]/.test(v)) v = "'" + v;
      if (String(cur[row - 2][0]) !== v) { cur[row - 2][0] = v; n++; }
    });
    if (n) range.setValues(cur);
    changed += n;
  });
  return changed;
}

/**
 * Saves the order of tutoring groups for one grouping scope (blank list = default order), stored on the
 * _TutoringGroups tab under the key "ORDER | <scope>", then writes the Tutoring Group column.
 * Returns { names, written }.
 */
function saveTutoringGroupOrder(dataTab, scope, groupIds, columnUpdates) {
  assertNotDemo_(dataTab);
  const ss = getTargetSpreadsheet_();
  const userInfo = resolveUserRole_(ss);
  if (!userInfo.authorized) throw new Error(userInfo.reason || 'Not authorized.');
  dataTab = String(dataTab || '').trim();
  scope = String(scope || '').trim().slice(0, 300);
  if (!dataTab || !scope || !ss.getSheetByName(dataTab)) throw new Error('Unknown data tab.');
  const key = 'ORDER | ' + scope;
  const value = (groupIds || []).map(function(id) { return String(id).replace(/[^A-Za-z0-9_]/g, '').slice(0, 40); })
    .filter(Boolean).slice(0, 30).join(',');

  return withDocLock_(function() {
    const sh = getOrCreateHiddenTab_(ss, TUTORING_NAMES_TAB, ['Data Tab', 'Group Key', 'Name', 'Updated By', 'Updated At']);
    const last = sh.getLastRow();
    let row = -1;
    if (last >= 2) {
      const vals = sh.getRange(2, 1, last - 1, 2).getDisplayValues();
      for (let i = 0; i < vals.length; i++) {
        if (vals[i][0] === dataTab && vals[i][1] === key) { row = i + 2; break; }
      }
    }
    if (!value) {
      if (row !== -1) sh.deleteRow(row);
    } else {
      const rec = [dataTab, key, value, userInfo.email || '', new Date()];
      if (row === -1) sh.appendRow(rec);
      else sh.getRange(row, 1, 1, 5).setValues([rec]);
    }
    const written = writeTutoringGroupColumn_(ss, dataTab, userInfo, columnUpdates || []);
    return { names: readTutoringGroupNames_(ss, dataTab), written: written };
  });
}

/* ==========================================================================
   TUTORING ATTENDANCE SPREADSHEET
   ========================================================================== */

/**
 * Creates a new Google Sheet with one tab per tutoring group: Name | Student ID | one checkbox column per date.
 * groups: [{ name, students: [{ name, id }] }]; dates: ['2027-01-11', ...]. Shares it with the signed-in user
 * when the script runs as someone else. Returns { url, name }.
 */
function createTutoringAttendanceSheet(title, groups, dates) {
  const ss = getTargetSpreadsheet_();
  const userInfo = resolveUserRole_(ss);
  if (!userInfo.authorized) throw new Error(userInfo.reason || 'Not authorized.');
  groups = (groups || []).filter(function(g) { return g && (g.students || []).length; }).slice(0, 40);
  dates = (dates || []).filter(function(d) { return /^\d{4}-\d{2}-\d{2}$/.test(String(d)); }).slice(0, 200);
  if (!groups.length) throw new Error('No tutoring groups with students to export.');
  if (!dates.length) throw new Error('No dates in the chosen range.');

  const DAY = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];
  const dateHeaders = dates.map(function(iso) {
    const p = iso.split('-').map(Number);
    const d = new Date(Date.UTC(p[0], p[1] - 1, p[2]));
    return DAY[d.getUTCDay()] + ' ' + p[1] + '/' + p[2];
  });
  function safeText(v) {
    v = String(v === null || v === undefined ? '' : v).trim();
    return /^[=+\-@]/.test(v) ? "'" + v : v;
  }

  const name = String(title || 'Tutoring Attendance').trim().slice(0, 150) || 'Tutoring Attendance';
  const out = SpreadsheetApp.create(name);
  const firstSheet = out.getSheets()[0];
  const used = {};
  groups.forEach(function(g, gi) {
    // Tab names: max 100 characters, no : \ / ? * [ ], unique
    // Teacher first so each teacher finds their tab; the group name is shortened if the tab name is too long
    const teacher = String(g.teacher || '').replace(/\s+/g, ' ').trim().slice(0, 40);
    let tab = String((teacher ? teacher + ' - ' : '') + (g.name || ('Group ' + (gi + 1)))).replace(/\s*:\s*/g, ' - ').replace(/[:\\\/?*\[\]]/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 90) || ('Group ' + (gi + 1));
    let n = 2, base = tab;
    while (used[tab.toLowerCase()]) tab = base + ' (' + (n++) + ')';
    used[tab.toLowerCase()] = true;

    const sh = out.insertSheet(tab, gi);
    const students = g.students.slice(0, 500);
    const header = ['Name', 'Student ID'].concat(dateHeaders);
    const rows = students.map(function(st) {
      return [safeText(st.name), safeText(st.id)].concat(dates.map(function() { return false; }));
    });
    // Plain text first: otherwise Sheets reads "Fri 1/15" as a date in the current year and shows the wrong weekday
    sh.getRange(1, 1, 1, header.length).setNumberFormat('@');
    sh.getRange(1, 1, 1, header.length).setValues([header]).setFontWeight('bold').setBackground('#e2e8f0').setWrap(true);
    sh.getRange(2, 1, rows.length, 2).setNumberFormat('@'); // keep IDs such as 00123 as typed
    sh.getRange(2, 1, rows.length, header.length).setValues(rows);
    sh.getRange(2, 3, rows.length, dates.length).insertCheckboxes().setHorizontalAlignment('center');
    sh.setFrozenRows(1);
    sh.setFrozenColumns(2);
    sh.setColumnWidth(1, 200);
    sh.setColumnWidth(2, 110);
    sh.setColumnWidths(3, dates.length, 62);
    sh.getRange(1, 3, 1, dates.length).setHorizontalAlignment('center');
  });
  out.deleteSheet(firstSheet);

  const owner = String(Session.getEffectiveUser().getEmail() || '').toLowerCase();
  if (userInfo.email && userInfo.email !== owner) {
    try { out.addEditor(userInfo.email); } catch (e) { /* sharing not allowed; the link still works for the owner */ }
  }
  return { url: out.getUrl(), name: out.getName() };
}

/* ==========================================================================
   DEMO CLASS (made-up Grade 3 homeroom, shown in the tab picker, never saved)
   ========================================================================== */

/**
 * Name of the demo class in the tab picker. It is not a real tab: its rows are built here and run
 * through the same scoring as a real data tab. Nothing about it is written to the spreadsheet.
 */
const DEMO_TAB_NAME = 'DEMO: Grade 3 Sample Class';

/**
 * What the demo class is modeled on: an average Grade 3 homeroom at Keonepoko Elementary (Pahoa, HI).
 * Published school figures (U.S. News / HIDOE school profile, about 550 students PK-6):
 *   - Native Hawaiian is the largest group, about 37% of students  -> 8 of 22
 *   - about 73% economically disadvantaged                          -> 16 of 22
 * Estimates (no published figure found; change the roster below to match your own data):
 *   - class size 22 (about 75 students per grade across 3-4 homerooms)
 *   - the rest of the race/ethnicity mix, 3 SPED (about 14%), 2 EL (about 9%), one 504 plan, no Kaiapuni
 *   - MOY DIBELS: 9 of 21 tested at or above benchmark (43%); MOY IXL math: 6 of 22 on or above grade (27%)
 *   - 12 students in tutoring (those below benchmark in DIBELS at MOY)
 * The roster also shows every case the dashboard handles: faster, on-pace, lagging and backward growth,
 * near-benchmark students, students who slipped a level, one student absent for MOY DIBELS and one
 * newcomer with no prior-year history.
 */
const DEMO_HOMEROOM = '3-Demo';
const DEMO_COHORT = '2036';
const DEMO_PRIOR_YEAR = '25-26';

/**
 * One row per student. DIBELS/IXL: BOY and MOY scores (null = not tested). Phonics: CORE Phonics Survey
 * section and score. History: last year's ELA and math levels at BOY/MOY/EOY
 * (A = Above, T = At/On, B = Below, W = Well/Far below) and growth.
 */
const DEMO_ROSTER = [
  // name,                    gender, race/ethnicity,      disadv, sped,  el,    504,   dibels BOY/MOY, ixl BOY/MOY, phonics,      ELA history, ELA growth,                 math history, math growth
  ['Kaimana Kahananui',       'F', 'Native Hawaiian',      false, false, false, false, 372, 441,  355, 395, 'PASS', '',   'TAA', '2. Above Average',      'TTA',  95],
  ['Leila Moreno',            'F', 'Hispanic',             true,  false, false, false, 368, 445,  330, 392, 'PASS', '',   'AAA', '3. Average',            'TAA', 110],
  ['Bodhi Carlson',           'M', 'White',                false, false, false, false, 380, 432,  300, 352, 'PASS', '',   'AAA', '3. Average',            'TTT',  80],
  ['Kawika Kamakau',          'M', 'Native Hawaiian',      true,  false, false, false, 345, 410,  270, 318, 'PASS', '',   'BTT', '2. Above Average',      'BTT',  90],
  ['Isla Whitford',           'F', 'White',                true,  false, false, false, 336, 402,  262, 325, 'L',    '22', 'BBT', '3. Average',            'BBT',  85],
  ['Mana Keliihoomalu',       'M', 'Native Hawaiian',      true,  false, false, false, 328, 398,  250, 312, 'L',    '20', 'WBB', '1. Well Above Average', 'BBB',  70],
  ['Jasmine Dela Cruz',       'F', 'Filipino',             true,  false, false, false, 350, 396,  245, 290, 'PASS', '',   'TTT', '4. Below Average',      'BBT',  60],
  ['Ezekiel Moss',            'M', 'White',                false, false, false, true,  340, 400,  280, 305, 'K',    '14', 'BTT', '3. Average',            'TTB',  40],
  ['Pualani Kealamakia',      'F', 'Native Hawaiian',      true,  false, false, false, 320, 394,  230, 288, 'K',    '13', 'WBB', '2. Above Average',      'BBB',  75],
  ['Tyler Brandt',            'M', 'White',                true,  false, false, false, 325, 388,  215, 270, 'J',    '11', 'BBB', '3. Average',            'BBB',  65],
  ['Aubree Nakamura',         'F', 'Japanese',             false, false, false, false, 331, 385,  240, 296, 'J',    '12', 'BBT', '4. Below Average',      'BBB',  55],
  ['Keoni Pahia',             'M', 'Native Hawaiian',      true,  false, false, false, 318, 380,  225, 262, 'I',    '10', 'WWB', '2. Above Average',      'WBB',  80],
  ['Rosie Hendricks',         'F', 'White',                false, false, false, false, 336, 379,  235, 250, 'J',    '9',  'BTT', '5. Well Below Average', 'BBB',  30],
  ['Makoa Kauhane',           'M', 'Native Hawaiian',      true,  false, false, false, 300, 370,  190, 248, 'H',    '12', 'WWW', '1. Well Above Average', 'WBB',  85],
  ['Kimson Ioanis',           'M', 'Micronesian',          true,  false, true,  false, 290, 340,  150, 200, 'G',    '10', '',    '',                     '',     null],
  ['Lehua Kamai',             'F', 'Native Hawaiian',      true,  true,  false, false, 305, 362,  205, 240, 'G',    '11', 'WWW', '3. Average',            'WWB',  60],
  ['Carter Lowell',           'M', 'White',                true,  true,  false, false, 298, 330,  170, 205, 'F',    '9',  'WWW', '4. Below Average',      'WWW',  25],
  ['Nalu Kekona',             'M', 'Native Hawaiian',      true,  true,  false, false, 310, 305,  180, 175, 'H',    '8',  'WBW', '5. Well Below Average', 'WBW', -10],
  ['Anela Domingo',           'F', 'Filipino',             true,  false, false, false, 285, 344,  165, 230, 'G',    '12', 'WWW', '2. Above Average',      'WWB',  70],
  ['Merina Sapun',            'F', 'Micronesian',          true,  false, true,  false, 270, 318,  140, 185, 'E',    '10', 'WWW', '3. Average',            'WWW',  45],
  ['Kaia Rivera',             'F', 'Hispanic',             true,  false, false, false, 312, 368,  195, 215, 'H',    '11', 'WWB', '3. Average',            'WBB',  50],
  ['Dominic Kalani-Reyes',    'M', 'Two or More Races',    false, false, false, false, 322, null, 210, 228, '',     '',   'BBB', '3. Average',            'BBB',  55]
];

/**
 * The demo class as a sheet would return it: a header row plus one row per student, using the same
 * column names as a real data tab. Levels are left blank so they are rated from the scores.
 */
function buildDemoGrid_() {
  const ela = { A: 'Above Benchmark', T: 'At Benchmark', B: 'Below Benchmark', W: 'Well Below Benchmark' };
  const math = { A: 'Above grade', T: 'On grade', B: 'Below grade', W: 'Far below grade' };
  const y = DEMO_PRIOR_YEAR;
  const header = ['Student ID', 'Name', 'Grade', 'Homeroom', 'Graduation Cohort', 'Tutoring',
    TUTORING_GROUP_HEADER, TUTORING_TEACHER_HEADER,
    'BOY DIBELS Level', 'BOY DIBELS Score', 'MOY DIBELS Level', 'MOY DIBELS Score',
    'BOY IXL Level', 'BOY IXL Score', 'MOY IXL Level', 'MOY IXL Score', 'CP MOY S', 'CP MOY #',
    'Race/Ethnicity', 'Gender', 'SPED', 'Disadvantaged', 'EL', 'Kaiapuni', '504',
    y + ' ELA BOY', y + ' ELA MOY', y + ' ELA EOY', y + ' ELA Growth',
    y + ' Math BOY', y + ' Math MOY', y + ' Math EOY', y + ' Math Growth'];
  const yn = function(b) { return b ? 'Yes' : 'No'; };
  const num = function(n) { return n === null || n === undefined ? '' : n; };
  const levels = function(codes, names) {
    return [0, 1, 2].map(function(i) { return codes.charAt(i) ? names[codes.charAt(i)] : ''; });
  };
  const rows = DEMO_ROSTER.map(function(s, i) {
    const dMoy = s[8];
    const inTutoring = dMoy !== null && dMoy < DIBELS_8TH_GOALS['3'].MOY.core;
    return [
      'DEMO-' + (301 + i), s[0], '3', DEMO_HOMEROOM, DEMO_COHORT, inTutoring ? 'Yes' : 'No', '', '',
      '', num(s[7]), '', num(dMoy), '', num(s[9]), '', num(s[10]), s[11], s[12],
      s[2], s[1], yn(s[4]), yn(s[3]), yn(s[5]), 'No', yn(s[6])
    ].concat(levels(s[13], ela), [s[14]], levels(s[15], math), [num(s[16])]);
  });
  return [header].concat(rows);
}

/** Stops the demo class from ever being written to the spreadsheet. */
function assertNotDemo_(dataTab) {
  if (String(dataTab || '').trim() === DEMO_TAB_NAME) throw new Error('The demo class is not saved to the spreadsheet.');
}
