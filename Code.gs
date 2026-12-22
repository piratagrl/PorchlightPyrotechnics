/**
 * Porchlight & Pyrotechnics — Google Apps Script Backend
 *
 * Deployment Settings:
 *   1. Open your bound Google Sheet -> Extensions -> Apps Script.
 *   2. Paste Code.gs, index.html, and construction.html.
 *   3. Deploy -> New deployment -> Web app:
 *      - Execute as: Me
 *      - Who has access: Anyone within your organization
 *
 * Optional Wrap-Up Preview:
 *   Append ?page=construction to the deployed web app URL.
 */

var SHEET_TAB_NAME = 'AppProgress';
// Closes right after July 31, 2028 (12:00 AM PDT on Aug 1, 2028 / 2028-08-01T07:00:00Z)
var EVENT_END_ISO = '2028-08-01T07:00:00Z';
var APP_TITLE = 'Porchlight & Pyrotechnics';

var HEADERS = [
  'Email',
  'Moniker',
  'EarnedShells',
  'TotalWordsFound',
  'TotalHoopsCompleted',
  'TotalShellsLaunched',
  'ThemeIndex',
  'AudioMode',
  'SelectedShape',
  'SelectedColor',
  'SelectedFuse',
  'StopwatchMode',
  'StopwatchRunsJSON',
  'UpdatedAt',
];

function doGet(e) {
  var params = (e && e.parameter) || {};
  var forceConstruction = params.page === 'construction';
  var isPastEndDate = new Date().getTime() >= new Date(EVENT_END_ISO).getTime();

  var targetFile = forceConstruction || isPastEndDate ? 'construction' : 'index';
  var output = HtmlService.createHtmlOutputFromFile(targetFile)
    .setTitle(APP_TITLE)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);

  return output;
}

function getOrCreateSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_TAB_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_TAB_NAME);
    sheet.appendRow(HEADERS);
    var headerRange = sheet.getRange(1, 1, 1, HEADERS.length);
    headerRange.setFontWeight('bold');
    headerRange.setBackground('#1c2432');
    headerRange.setFontColor('#f5c870');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function getCurrentUserEmail_() {
  try {
    var email = Session.getActiveUser().getEmail();
    return email ? String(email).trim().toLowerCase() : '';
  } catch (err) {
    return '';
  }
}

function findRowByEmail_(values, email) {
  for (var i = 1; i < values.length; i++) {
    if (String(values[i][0] || '').trim().toLowerCase() === email) {
      return i + 1; // 1-indexed sheet row
    }
  }
  return -1;
}

function parseRunsSafe_(raw) {
  try {
    var parsed = JSON.parse(raw || '[]');
    return Array.isArray(parsed) ? parsed : [];
  } catch (err) {
    return [];
  }
}

function buildLeaderboardFromValues_(values, currentEmail) {
  var stitchers = [];
  var pyros = [];

  for (var i = 1; i < values.length; i++) {
    var row = values[i];
    var email = String(row[0] || '').trim().toLowerCase();
    if (!email) continue;

    var moniker = String(row[1] || '').trim() || email.split('@')[0];
    var hoops = Number(row[4]) || 0;
    var shells = Number(row[5]) || 0;
    var runs = parseRunsSafe_(row[12]);

    if (shells > 0 || hoops > 0) {
      pyros.push({
        id: 'sheet-pyro-' + i,
        moniker: moniker,
        shellsLaunched: shells,
        hoopsCompleted: hoops,
        isPlayer: email === currentEmail,
      });
    }

    for (var j = 0; j < runs.length; j++) {
      var run = runs[j];
      if (!run || typeof run.timeSeconds !== 'number' || run.timeSeconds <= 0) continue;
      stitchers.push({
        id: String(run.id || 'sheet-run-' + i + '-' + j),
        moniker: moniker,
        timeSeconds: Math.round(run.timeSeconds),
        themeTitle: String(run.themeTitle || 'Porch Hoop'),
        completedAt: String(run.completedAt || 'Jul 2028'),
        isPlayer: email === currentEmail,
      });
    }
  }

  stitchers.sort(function (a, b) {
    return a.timeSeconds - b.timeSeconds;
  });

  pyros.sort(function (a, b) {
    if (b.shellsLaunched !== a.shellsLaunched) {
      return b.shellsLaunched - a.shellsLaunched;
    }
    return b.hoopsCompleted - a.hoopsCompleted;
  });

  return {
    stitchers: stitchers.slice(0, 25),
    pyros: pyros.slice(0, 25),
  };
}

/**
 * Loads the signed-in user's saved progress plus live shared leaderboard rows.
 */
function loadPlayerState() {
  var email = getCurrentUserEmail_();
  var sheet = getOrCreateSheet_();
  var values = sheet.getDataRange().getValues();
  var leaderboard = buildLeaderboardFromValues_(values, email);

  if (!email) {
    return {
      state: null,
      leaderboard: leaderboard,
      userEmail: '',
    };
  }

  var rowIndex = findRowByEmail_(values, email);
  if (rowIndex === -1) {
    return {
      state: null,
      leaderboard: leaderboard,
      userEmail: email,
    };
  }

  var row = values[rowIndex - 1];
  return {
    state: {
      playerMoniker: String(row[1] || '').trim() || email.split('@')[0],
      earnedShells: Math.max(0, Number(row[2]) || 0),
      totalWordsFound: Math.max(0, Number(row[3]) || 0),
      totalHoopsCompleted: Math.max(0, Number(row[4]) || 0),
      totalShellsLaunched: Math.max(0, Number(row[5]) || 0),
      themeIndex: Math.max(0, Number(row[6]) || 0),
      audioMode: row[7] === 'silent' ? 'silent' : 'soft',
      selectedShape: String(row[8] || 'willow'),
      selectedColor: String(row[9] || 'gold'),
      selectedFuse: Math.max(0, Math.min(3, Number(row[10]) || 0)),
      stopwatchMode: row[11] === true || String(row[11]).toLowerCase() === 'true',
      stopwatchRuns: parseRunsSafe_(row[12]),
    },
    leaderboard: leaderboard,
    userEmail: email,
  };
}

/**
 * Saves the signed-in user's state under LockService.getScriptLock() to
 * prevent simultaneous save collisions across 300+ concurrent users.
 */
function savePlayerState(stateJson) {
  var email = getCurrentUserEmail_();
  if (!email) {
    return { ok: false, reason: 'no_email' };
  }

  var state;
  try {
    state = JSON.parse(stateJson);
  } catch (err) {
    return { ok: false, reason: 'invalid_json' };
  }

  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var sheet = getOrCreateSheet_();
    var values = sheet.getDataRange().getValues();
    var rowIndex = findRowByEmail_(values, email);
    var nowIso = new Date().toISOString();

    var safeMoniker = String(state.playerMoniker || email.split('@')[0])
      .trim()
      .slice(0, 18);
    var runs = Array.isArray(state.stopwatchRuns)
      ? state.stopwatchRuns.slice(-50)
      : [];

    var rowData = [
      email,
      safeMoniker,
      Math.max(0, Math.round(Number(state.earnedShells) || 0)),
      Math.max(0, Math.round(Number(state.totalWordsFound) || 0)),
      Math.max(0, Math.round(Number(state.totalHoopsCompleted) || 0)),
      Math.max(0, Math.round(Number(state.totalShellsLaunched) || 0)),
      Math.max(0, Math.round(Number(state.themeIndex) || 0)),
      state.audioMode === 'silent' ? 'silent' : 'soft',
      String(state.selectedShape || 'willow'),
      String(state.selectedColor || 'gold'),
      Math.max(0, Math.min(3, Math.round(Number(state.selectedFuse) || 0))),
      Boolean(state.stopwatchMode),
      JSON.stringify(runs),
      nowIso,
    ];

    if (rowIndex > -1) {
      sheet.getRange(rowIndex, 1, 1, HEADERS.length).setValues([rowData]);
    } else {
      sheet.appendRow(rowData);
    }

    return { ok: true, updatedAt: nowIso };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Returns live shared leaderboard rankings from the AppProgress sheet.
 */
function getLeaderboardData() {
  var email = getCurrentUserEmail_();
  var sheet = getOrCreateSheet_();
  var values = sheet.getDataRange().getValues();
  return buildLeaderboardFromValues_(values, email);
}
