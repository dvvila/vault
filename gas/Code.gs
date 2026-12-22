/**
 * Perspectiva — Long-Term Personal Finance & Net Worth Tracker
 * Google Apps Script Backend (Google Sheets Database + Automated FX & Inflation APIs)
 *
 * Deployment:
 *   1. Open your Google Sheet -> Extensions -> Apps Script.
 *   2. Paste this file into Code.gs and save.
 *   3. Run `initializeSheets()` once to create all 5 tabs and default Config rows.
 *   4. (Optional) Run `setupMonthlyInflationTrigger()` once to automate monthly inflation checks.
 *   5. Click Deploy -> New deployment -> Web app:
 *        - Execute as: Me
 *        - Who has access: Anyone (or Anyone with Google account; "Anyone" is required for direct browser fetch)
 *   6. Copy the Web App URL into Perspectiva -> Settings -> Backend Connection.
 */

var SHEET_SCHEMAS = {
  Config: ['key', 'value'],
  Accounts: [
    'account_id',
    'name',
    'type',
    'currency',
    'active',
    'est_monthly_savings',
    'est_annual_return',
    'notes',
  ],
  Snapshots: [
    'snapshot_id',
    'date',
    'account_id',
    'balance',
    'fx_rate_eur_pln',
    'notes',
  ],
  Goals: [
    'goal_id',
    'name',
    'description',
    'target_amount',
    'currency',
    'account_types',
    'target_date',
  ],
  Pending: [
    'pending_id',
    'account_id',
    'concept',
    'amount',
    'currency',
    'notes',
  ],
};

var DEFAULT_CONFIG = {
  birth_date: '1995-05-14',
  default_currency: 'EUR',
  inflation_country: 'ESP',
  base_year: '2026',
  inflation_factor: '1.0',
  last_eur_pln_rate: '4.29',
};

var FX_CACHE_KEY = 'PERSPECTIVA_FX_EUR_PLN';
var FX_CACHE_TTL_SECONDS = 600; // 10 minutes
var FX_PROP_KEY = 'LAST_EUR_PLN_RATE';
var FX_PROP_TS_KEY = 'LAST_EUR_PLN_UPDATED_AT';

/* ============================================================================
 * INITIALIZATION & TRIGGERS
 * ========================================================================== */

/**
 * Creates all 5 required tabs with exact headers if they do not exist,
 * and populates default Config keys without overwriting existing values.
 */
function initializeSheets() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    throw new Error('No active spreadsheet found. Bind this script to a Google Sheet.');
  }

  Object.keys(SHEET_SCHEMAS).forEach(function (sheetName) {
    var headers = SHEET_SCHEMAS[sheetName];
    var sheet = ss.getSheetByName(sheetName);
    if (!sheet) {
      sheet = ss.insertSheet(sheetName);
    }

    if (sheet.getLastRow() === 0) {
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      sheet.setFrozenRows(1);
      sheet
        .getRange(1, 1, 1, headers.length)
        .setFontWeight('bold')
        .setBackground('#161920')
        .setFontColor('#F1F3F6');
    }
  });

  // Ensure all default Config keys exist
  var configSheet = ss.getSheetByName('Config');
  var existingConfig = readConfigMap_(configSheet);
  var rowsToAppend = [];

  Object.keys(DEFAULT_CONFIG).forEach(function (key) {
    if (existingConfig[key] === undefined || existingConfig[key] === '') {
      rowsToAppend.push([key, DEFAULT_CONFIG[key]]);
    }
  });

  if (rowsToAppend.length > 0) {
    configSheet
      .getRange(configSheet.getLastRow() + 1, 1, rowsToAppend.length, 2)
      .setValues(rowsToAppend);
  }

  return {
    initialized: true,
    sheets: Object.keys(SHEET_SCHEMAS),
  };
}

/**
 * Helper to programmatically install a monthly time-driven trigger for
 * `updateInflationFactor()`. Safe to re-run (clears prior duplicates first).
 */
function setupMonthlyInflationTrigger() {
  var triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(function (trigger) {
    if (trigger.getHandlerFunction() === 'updateInflationFactor') {
      ScriptApp.deleteTrigger(trigger);
    }
  });

  ScriptApp.newTrigger('updateInflationFactor')
    .timeBased()
    .onMonthDay(1)
    .atHour(6)
    .create();

  return { scheduled: true, handler: 'updateInflationFactor', schedule: 'Monthly on day 1 at 06:00' };
}

/* ============================================================================
 * HTTP ENTRYPOINTS (doGet / doPost)
 * ========================================================================== */

/**
 * Handles GET requests.
 * Query params:
 *   - ?action=ping               -> Quick connectivity test + live FX check
 *   - ?action=refresh_inflation  -> Recomputes inflation_factor from World Bank
 *   - (default)                  -> Returns full app state + live FX rate
 */
function doGet(e) {
  try {
    var action = (e && e.parameter && e.parameter.action) || 'get_all';
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    ensureSheetsExist_(ss);

    if (action === 'ping') {
      var pingFx = getLiveEurPlnRate_(ss);
      return jsonResponse_({
        ok: true,
        status: 'connected',
        fx: pingFx,
        timestamp: new Date().toISOString(),
      });
    }

    if (action === 'refresh_inflation') {
      var inflationResult = updateInflationFactor();
      return jsonResponse_({
        ok: true,
        data: inflationResult,
      });
    }

    var fx = getLiveEurPlnRate_(ss);
    var payload = readFullState_(ss, fx);
    return jsonResponse_({
      ok: true,
      data: payload,
    });
  } catch (err) {
    return jsonResponse_({
      ok: false,
      error: err && err.message ? err.message : String(err),
    });
  }
}

/**
 * Handles POST requests.
 * Frontend sends JSON with Content-Type: text/plain;charset=utf-8 to avoid
 * CORS preflight OPTIONS requests (which Google Apps Script does not handle).
 */
function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    ensureSheetsExist_(ss);

    if (!e || !e.postData || !e.postData.contents) {
      throw new Error('Missing POST body.');
    }

    var body = JSON.parse(e.postData.contents);
    var action = body.action;
    var payload = body.payload || {};
    var result = null;

    switch (action) {
      case 'initialize_sheets':
        result = initializeSheets();
        break;
      case 'batch_snapshots':
        result = handleBatchSnapshots_(ss, payload);
        break;
      case 'upsert_account':
        result = handleUpsertAccount_(ss, payload);
        break;
      case 'delete_account':
        result = handleDeleteRowById_(ss, 'Accounts', 'account_id', payload.account_id);
        break;
      case 'save_default_plan':
        result = handleSaveDefaultPlan_(ss, payload);
        break;
      case 'upsert_goal':
        result = handleUpsertGoal_(ss, payload);
        break;
      case 'delete_goal':
        result = handleDeleteRowById_(ss, 'Goals', 'goal_id', payload.goal_id);
        break;
      case 'upsert_pending':
        result = handleUpsertPending_(ss, payload);
        break;
      case 'delete_pending':
        result = handleDeleteRowById_(ss, 'Pending', 'pending_id', payload.pending_id);
        break;
      case 'update_config':
        result = handleUpdateConfig_(ss, payload);
        break;
      case 'refresh_inflation':
        result = updateInflationFactor();
        break;
      default:
        throw new Error('Unknown action: ' + action);
    }

    var fx = getLiveEurPlnRate_(ss);
    return jsonResponse_({
      ok: true,
      result: result,
      data: readFullState_(ss, fx),
    });
  } catch (err) {
    return jsonResponse_({
      ok: false,
      error: err && err.message ? err.message : String(err),
    });
  } finally {
    try {
      lock.releaseLock();
    } catch (_) {
      // Ignore if lock was not acquired
    }
  }
}

/* ============================================================================
 * EXTERNAL AUTOMATED APIS (FRANKFURTER FX & WORLD BANK INFLATION)
 * ========================================================================== */

/**
 * Fetches live EUR -> PLN rate from Frankfurter API (ECB) with 10-minute
 * CacheService caching and PropertiesService + Config sheet fallback.
 */
function getLiveEurPlnRate_(ss) {
  var cache = CacheService.getScriptCache();
  var props = PropertiesService.getScriptProperties();

  // 1. Try 10-minute cache
  var cachedRaw = cache.get(FX_CACHE_KEY);
  if (cachedRaw) {
    try {
      var cached = JSON.parse(cachedRaw);
      if (cached && cached.rate > 0) {
        return {
          rate: Number(cached.rate),
          source: 'cache',
          updated_at: cached.updated_at || new Date().toISOString(),
        };
      }
    } catch (_) {
      // Proceed to live fetch
    }
  }

  // 2. Fetch live from Frankfurter API (ECB)
  try {
    var url = 'https://api.frankfurter.app/latest?from=EUR&to=PLN';
    var response = UrlFetchApp.fetch(url, {
      muteHttpExceptions: true,
      followRedirects: true,
    });

    if (response.getResponseCode() === 200) {
      var json = JSON.parse(response.getContentText());
      var rate = json && json.rates && Number(json.rates.PLN);
      if (rate && !isNaN(rate) && rate > 0) {
        var roundedRate = Math.round(rate * 10000) / 10000;
        var nowIso = new Date().toISOString();

        cache.put(
          FX_CACHE_KEY,
          JSON.stringify({ rate: roundedRate, updated_at: nowIso }),
          FX_CACHE_TTL_SECONDS
        );
        props.setProperty(FX_PROP_KEY, String(roundedRate));
        props.setProperty(FX_PROP_TS_KEY, nowIso);

        // Persist in Config sheet as durable fallback
        try {
          setConfigKey_(ss.getSheetByName('Config'), 'last_eur_pln_rate', String(roundedRate));
        } catch (_) {
          // Non-fatal if read-only context
        }

        return {
          rate: roundedRate,
          source: 'live',
          updated_at: nowIso,
          fx_date: json.date || null,
        };
      }
    }
  } catch (_) {
    // Fall through to persistent fallback
  }

  // 3. Fallback to PropertiesService -> Config sheet -> safe constant
  var propRate = Number(props.getProperty(FX_PROP_KEY));
  if (propRate && !isNaN(propRate) && propRate > 0) {
    return {
      rate: propRate,
      source: 'fallback',
      updated_at: props.getProperty(FX_PROP_TS_KEY) || new Date().toISOString(),
    };
  }

  var configMap = readConfigMap_(ss.getSheetByName('Config'));
  var sheetRate = Number(configMap.last_eur_pln_rate);
  if (sheetRate && !isNaN(sheetRate) && sheetRate > 0) {
    return {
      rate: sheetRate,
      source: 'fallback',
      updated_at: new Date().toISOString(),
    };
  }

  return {
    rate: 4.3,
    source: 'default',
    updated_at: new Date().toISOString(),
  };
}

/**
 * Computes cumulative inflation multiplier since `base_year` (default 2026)
 * using the World Bank CPI annual % change indicator (FP.CPI.TOTL.ZG).
 * Designed to run on a monthly or annual time-driven trigger.
 */
function updateInflationFactor() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureSheetsExist_(ss);

  var configSheet = ss.getSheetByName('Config');
  var config = readConfigMap_(configSheet);
  var country = String(config.inflation_country || 'ESP').toUpperCase();
  var baseYear = parseInt(config.base_year || '2026', 10);
  if (isNaN(baseYear)) {
    baseYear = 2026;
  }

  var factor = 1.0;
  var appliedYears = [];

  try {
    var url =
      'https://api.worldbank.org/v2/country/' +
      encodeURIComponent(country) +
      '/indicator/FP.CPI.TOTL.ZG?format=json&per_page=20';

    var response = UrlFetchApp.fetch(url, {
      muteHttpExceptions: true,
      followRedirects: true,
    });

    if (response.getResponseCode() === 200) {
      var parsed = JSON.parse(response.getContentText());
      var observations = Array.isArray(parsed) && Array.isArray(parsed[1]) ? parsed[1] : [];

      // Sort chronologically by year ascending
      observations.sort(function (a, b) {
        return parseInt(a.date, 10) - parseInt(b.date, 10);
      });

      observations.forEach(function (obs) {
        var year = parseInt(obs.date, 10);
        var val = obs.value;
        if (!isNaN(year) && year > baseYear && val !== null && val !== undefined && !isNaN(Number(val))) {
          var pct = Number(val);
          factor = factor * (1 + pct / 100);
          appliedYears.push({ year: year, pct: pct });
        }
      });

      factor = Math.round(factor * 10000) / 10000;
      if (!isFinite(factor) || factor <= 0) {
        factor = 1.0;
      }
    }
  } catch (err) {
    // Safe fallback to 1.0 on API error
    factor = 1.0;
  }

  setConfigKey_(configSheet, 'inflation_factor', String(factor));

  return {
    inflation_factor: factor,
    country: country,
    base_year: baseYear,
    applied_years: appliedYears,
    updated_at: new Date().toISOString(),
  };
}

/* ============================================================================
 * WRITE HANDLERS
 * ========================================================================== */

function handleBatchSnapshots_(ss, payload) {
  var entries = Array.isArray(payload.entries) ? payload.entries : [];
  if (entries.length === 0) {
    throw new Error('No snapshot entries provided.');
  }

  var dateStr = String(payload.date || formatIsoDate_(new Date()));
  var fxRate = Number(payload.fx_rate_eur_pln);
  if (!fxRate || isNaN(fxRate) || fxRate <= 0) {
    fxRate = getLiveEurPlnRate_(ss).rate;
  }

  var sheet = ss.getSheetByName('Snapshots');
  var rows = entries.map(function (entry, idx) {
    var snapId = entry.snapshot_id || generateId_('snap') + '_' + idx;
    var balance = Number(entry.balance);
    if (isNaN(balance)) {
      throw new Error('Invalid balance for account ' + entry.account_id);
    }
    return [
      snapId,
      dateStr,
      String(entry.account_id),
      balance,
      fxRate,
      entry.notes ? String(entry.notes) : '',
    ];
  });

  sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, SHEET_SCHEMAS.Snapshots.length).setValues(rows);
  return { inserted: rows.length, date: dateStr, fx_rate_eur_pln: fxRate };
}

function handleUpsertAccount_(ss, payload) {
  var sheet = ss.getSheetByName('Accounts');
  var accountId = payload.account_id ? String(payload.account_id) : generateId_('acc');
  var rowValues = [
    accountId,
    String(payload.name || '').trim(),
    String(payload.type || 'CHECKING').toUpperCase(),
    String(payload.currency || 'PLN').toUpperCase(),
    payload.active === false || String(payload.active).toUpperCase() === 'FALSE' ? 'FALSE' : 'TRUE',
    payload.est_monthly_savings !== undefined && payload.est_monthly_savings !== ''
      ? Number(payload.est_monthly_savings)
      : 0,
    payload.est_annual_return !== undefined && payload.est_annual_return !== ''
      ? Number(payload.est_annual_return)
      : 0,
    payload.notes ? String(payload.notes) : '',
  ];

  upsertRowById_(sheet, 'account_id', accountId, rowValues);
  return { account_id: accountId };
}

function handleSaveDefaultPlan_(ss, payload) {
  var updates = Array.isArray(payload.accounts) ? payload.accounts : [];
  if (updates.length === 0) {
    return { updated: 0 };
  }

  var sheet = ss.getSheetByName('Accounts');
  var data = sheet.getDataRange().getValues();
  if (data.length <= 1) return { updated: 0 };

  var headers = data[0];
  var idCol = headers.indexOf('account_id');
  var savingsCol = headers.indexOf('est_monthly_savings');
  var returnCol = headers.indexOf('est_annual_return');

  var updateMap = {};
  updates.forEach(function (u) {
    updateMap[String(u.account_id)] = u;
  });

  var updatedCount = 0;
  for (var r = 1; r < data.length; r++) {
    var accId = String(data[r][idCol]);
    if (updateMap[accId]) {
      var u = updateMap[accId];
      if (savingsCol >= 0 && u.est_monthly_savings !== undefined) {
        sheet.getRange(r + 1, savingsCol + 1).setValue(Number(u.est_monthly_savings) || 0);
      }
      if (returnCol >= 0 && u.est_annual_return !== undefined) {
        sheet.getRange(r + 1, returnCol + 1).setValue(Number(u.est_annual_return) || 0);
      }
      updatedCount++;
    }
  }

  return { updated: updatedCount };
}

function handleUpsertGoal_(ss, payload) {
  var sheet = ss.getSheetByName('Goals');
  var goalId = payload.goal_id ? String(payload.goal_id) : generateId_('goal');
  var accountTypes = Array.isArray(payload.account_types)
    ? payload.account_types.join(',')
    : String(payload.account_types || 'ALL');

  var rowValues = [
    goalId,
    String(payload.name || '').trim(),
    payload.description ? String(payload.description) : '',
    Number(payload.target_amount) || 0,
    String(payload.currency || 'EUR').toUpperCase(),
    accountTypes || 'ALL',
    payload.target_date ? String(payload.target_date) : '',
  ];

  upsertRowById_(sheet, 'goal_id', goalId, rowValues);
  return { goal_id: goalId };
}

function handleUpsertPending_(ss, payload) {
  var sheet = ss.getSheetByName('Pending');
  var pendingId = payload.pending_id ? String(payload.pending_id) : generateId_('pend');
  var rowValues = [
    pendingId,
    payload.account_id ? String(payload.account_id) : '',
    String(payload.concept || '').trim(),
    Number(payload.amount) || 0,
    String(payload.currency || 'EUR').toUpperCase(),
    payload.notes ? String(payload.notes) : '',
  ];

  upsertRowById_(sheet, 'pending_id', pendingId, rowValues);
  return { pending_id: pendingId };
}

function handleUpdateConfig_(ss, payload) {
  var sheet = ss.getSheetByName('Config');
  var allowedKeys = [
    'birth_date',
    'default_currency',
    'inflation_country',
    'base_year',
    'inflation_factor',
    'last_eur_pln_rate',
  ];

  allowedKeys.forEach(function (key) {
    if (payload[key] !== undefined && payload[key] !== null) {
      setConfigKey_(sheet, key, String(payload[key]));
    }
  });

  return { updated: true };
}

function handleDeleteRowById_(ss, sheetName, idColumnName, idValue) {
  if (!idValue) {
    throw new Error('Missing ' + idColumnName + ' for deletion.');
  }
  var sheet = ss.getSheetByName(sheetName);
  var data = sheet.getDataRange().getValues();
  if (data.length <= 1) return { deleted: false };

  var idCol = data[0].indexOf(idColumnName);
  if (idCol < 0) return { deleted: false };

  for (var r = data.length - 1; r >= 1; r--) {
    if (String(data[r][idCol]) === String(idValue)) {
      sheet.deleteRow(r + 1);
      return { deleted: true, id: idValue };
    }
  }
  return { deleted: false };
}

/* ============================================================================
 * READ & SHEET UTILITY HELPERS
 * ========================================================================== */

function ensureSheetsExist_(ss) {
  var missing = Object.keys(SHEET_SCHEMAS).some(function (name) {
    return !ss.getSheetByName(name);
  });
  if (missing) {
    initializeSheets();
  }
}

function readFullState_(ss, fx) {
  var configMap = readConfigMap_(ss.getSheetByName('Config'));
  var accounts = readTableObjects_(ss.getSheetByName('Accounts')).map(function (row) {
    return {
      account_id: String(row.account_id),
      name: String(row.name || ''),
      type: String(row.type || 'CHECKING').toUpperCase(),
      currency: String(row.currency || 'PLN').toUpperCase(),
      active: String(row.active).toUpperCase() !== 'FALSE' && row.active !== false,
      est_monthly_savings: Number(row.est_monthly_savings) || 0,
      est_annual_return: Number(row.est_annual_return) || 0,
      notes: row.notes ? String(row.notes) : '',
    };
  });

  var snapshots = readTableObjects_(ss.getSheetByName('Snapshots')).map(function (row) {
    return {
      snapshot_id: String(row.snapshot_id),
      date: normalizeDateValue_(row.date),
      account_id: String(row.account_id),
      balance: Number(row.balance) || 0,
      fx_rate_eur_pln: Number(row.fx_rate_eur_pln) || fx.rate,
      notes: row.notes ? String(row.notes) : '',
    };
  });

  var goals = readTableObjects_(ss.getSheetByName('Goals')).map(function (row) {
    return {
      goal_id: String(row.goal_id),
      name: String(row.name || ''),
      description: row.description ? String(row.description) : '',
      target_amount: Number(row.target_amount) || 0,
      currency: String(row.currency || 'EUR').toUpperCase(),
      account_types: String(row.account_types || 'ALL'),
      target_date: row.target_date ? normalizeDateValue_(row.target_date) : '',
    };
  });

  var pending = readTableObjects_(ss.getSheetByName('Pending')).map(function (row) {
    return {
      pending_id: String(row.pending_id),
      account_id: row.account_id ? String(row.account_id) : '',
      concept: String(row.concept || ''),
      amount: Number(row.amount) || 0,
      currency: String(row.currency || 'EUR').toUpperCase(),
      notes: row.notes ? String(row.notes) : '',
    };
  });

  return {
    config: {
      birth_date: normalizeDateValue_(configMap.birth_date || DEFAULT_CONFIG.birth_date),
      default_currency: String(configMap.default_currency || 'EUR').toUpperCase(),
      inflation_country: String(configMap.inflation_country || 'ESP').toUpperCase(),
      base_year: parseInt(configMap.base_year || '2026', 10) || 2026,
      inflation_factor: Number(configMap.inflation_factor) || 1.0,
      last_eur_pln_rate: Number(configMap.last_eur_pln_rate) || fx.rate,
    },
    accounts: accounts,
    snapshots: snapshots,
    goals: goals,
    pending: pending,
    fx: fx,
  };
}

function readConfigMap_(sheet) {
  var map = {};
  if (!sheet || sheet.getLastRow() <= 1) return map;
  var values = sheet.getDataRange().getValues();
  for (var r = 1; r < values.length; r++) {
    var key = String(values[r][0] || '').trim();
    if (key) {
      map[key] = values[r][1];
    }
  }
  return map;
}

function setConfigKey_(sheet, key, value) {
  var values = sheet.getDataRange().getValues();
  for (var r = 1; r < values.length; r++) {
    if (String(values[r][0] || '').trim() === key) {
      sheet.getRange(r + 1, 2).setValue(value);
      return;
    }
  }
  sheet.appendRow([key, value]);
}

function readTableObjects_(sheet) {
  if (!sheet || sheet.getLastRow() <= 1) return [];
  var values = sheet.getDataRange().getValues();
  var headers = values[0].map(function (h) {
    return String(h || '').trim();
  });
  var rows = [];

  for (var r = 1; r < values.length; r++) {
    var row = values[r];
    var isEmpty = row.every(function (cell) {
      return cell === '' || cell === null || cell === undefined;
    });
    if (isEmpty) continue;

    var obj = {};
    for (var c = 0; c < headers.length; c++) {
      if (headers[c]) {
        obj[headers[c]] = row[c];
      }
    }
    rows.push(obj);
  }
  return rows;
}

function upsertRowById_(sheet, idColumnName, idValue, rowValues) {
  var data = sheet.getDataRange().getValues();
  var headers = data[0];
  var idCol = headers.indexOf(idColumnName);
  if (idCol < 0) {
    throw new Error('Column ' + idColumnName + ' not found in sheet ' + sheet.getName());
  }

  for (var r = 1; r < data.length; r++) {
    if (String(data[r][idCol]) === String(idValue)) {
      sheet.getRange(r + 1, 1, 1, rowValues.length).setValues([rowValues]);
      return;
    }
  }
  sheet.appendRow(rowValues);
}

function normalizeDateValue_(val) {
  if (!val) return '';
  if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val.getTime())) {
    return formatIsoDate_(val);
  }
  var str = String(val).trim();
  if (/^\d{4}-\d{2}-\d{2}/.test(str)) {
    return str.slice(0, 10);
  }
  var parsed = new Date(str);
  if (!isNaN(parsed.getTime())) {
    return formatIsoDate_(parsed);
  }
  return str;
}

function formatIsoDate_(date) {
  var y = date.getFullYear();
  var m = String(date.getMonth() + 1).padStart(2, '0');
  var d = String(date.getDate()).padStart(2, '0');
  return y + '-' + m + '-' + d;
}

function generateId_(prefix) {
  return prefix + '_' + new Date().getTime().toString(36) + '_' + Math.random().toString(36).slice(2, 6);
}

function jsonResponse_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
