// ============================================================
// EVENTS.gs — MIA·PEV V5.1 — Centralized Triggers
//
// Purpose: Single place for all script triggers (onEdit, onOpen,
//          time-based). Prevents trigger conflicts and duplicates.
//          Replaces DAL's installerTousLesTriggers() with a more
//          robust, deduplicated version.
//
// Architecture:
//   - installerTousTriggers() creates all triggers idempotently
//   - _verifierTriggersDupes() detects and removes duplicates
//   - Each trigger handler is a thin wrapper that delegates
//     to the appropriate module (DAL, DIAGNOSTIC, CACHE, etc.)
//   - All triggers are logged via waLogDAL
//
// Trigger Schedule:
//   - onOpen   : _triggerOnOpen()         — menu + quick check
//   - onEdit   : _triggerOnEdit(e)        — auto-timestamp, auto-status
//   - Hourly   : _triggerHealthCheck()    — health verification
//   - 6-hour   : _triggerAuditQuotidien() — full audit
//   - Weekly   : _triggerPurgeHebdo()     — log purge (Sunday)
//
// Dependencies:
//   - CONSTANTS.gs : SHEETS, ERR, GRAVITE, MODULES, SYS
//   - DAL.gs       : waLogDAL
//   - DIAGNOSTIC.gs : runFullAudit (optional)
//   - CACHE.gs      : _purgeExpiredCache (optional)
//
// ES5 STRICT — Zéro ES6 : pas de const/let/arrow/template/destructuring
// ============================================================


// ============================================================
// TRIGGER REGISTRY — defines all project triggers
// ============================================================

var _TRIGGER_REGISTRY = [
  {
    handler:    "_triggerOnOpen",
    type:       "ON_OPEN",
    every:      null,
    description: "Menu admin + quick check à l'ouverture"
  },
  {
    handler:    "_triggerOnEdit",
    type:       "ON_EDIT",
    every:      null,
    description: "Auto-timestamp et auto-status sur édition"
  },
  {
    handler:    "_triggerHealthCheck",
    type:       "TIME_DRIVEN",
    every:      1,   // hours
    unit:       "HOURS",
    description: "Vérification santé horaire"
  },
  {
    handler:    "_triggerAuditQuotidien",
    type:       "TIME_DRIVEN",
    every:      6,   // hours
    unit:       "HOURS",
    description: "Audit complet toutes les 6 heures"
  },
  {
    handler:    "_triggerPurgeHebdo",
    type:       "TIME_DRIVEN",
    every:      1,   // weeks
    unit:       "WEEKS",
    onDay:      "SUN",
    atHour:     2,
    description: "Purge hebdomadaire des logs (dimanche 2h)"
  }
];


// ============================================================
// PUBLIC API
// ============================================================

// ── installerTousTriggers — install all project triggers ───────
// Idempotent: removes existing triggers first, then creates fresh ones.
// Prevents duplicates by checking handler names.
// @returns {Object} — { ok, installes, supprimes, erreurs }
function installerTousTriggers() {
  var installes  = 0;
  var supprimes  = 0;
  var erreurs    = [];

  try {
    // Step 1: Remove all existing project triggers to prevent duplicates
    var existing = ScriptApp.getProjectTriggers();
    for (var i = 0; i < existing.length; i++) {
      try {
        ScriptApp.deleteTrigger(existing[i]);
        supprimes++;
      } catch (de) {
        Logger.log("EVENTS.installerTousTriggers deleteTrigger : " + de.message);
        erreurs.push("deleteTrigger: " + de.message);
      }
    }

    // Step 2: Create triggers from registry
    for (var r = 0; r < _TRIGGER_REGISTRY.length; r++) {
      var trig = _TRIGGER_REGISTRY[r];
      try {
        if (trig.type === "ON_OPEN") {
          ScriptApp.newTrigger(trig.handler)
            .forSpreadsheet(SpreadsheetApp.getActive())
            .onOpen()
            .create();
          installes++;

        } else if (trig.type === "ON_EDIT") {
          ScriptApp.newTrigger(trig.handler)
            .forSpreadsheet(SpreadsheetApp.getActive())
            .onEdit()
            .create();
          installes++;

        } else if (trig.type === "TIME_DRIVEN") {
          var builder = ScriptApp.newTrigger(trig.handler).timeBased();

          if (trig.unit === "HOURS") {
            builder.everyHours(trig.every);
          } else if (trig.unit === "WEEKS") {
            builder.onWeekDay(ScriptApp.WeekDay[trig.onDay || "SUN"]);
            if (trig.atHour !== undefined) {
              builder.atHour(trig.atHour);
            }
          } else if (trig.unit === "DAYS") {
            builder.everyDays(trig.every);
          } else if (trig.unit === "MINUTES") {
            builder.everyMinutes(trig.every);
          }

          builder.create();
          installes++;
        }
      } catch (te) {
        Logger.log("EVENTS.installerTousTriggers createTrigger(" + trig.handler + ") : " + te.message);
        erreurs.push(trig.handler + ": " + te.message);
      }
    }

    // Log the result
    _eventsLog("SYSTEM_TEMPLATES", "TRIGGERS_INSTALL",
               installes + " installés, " + supprimes + " supprimés",
               erreurs.length > 0 ? "WARN" : "INFO");

    return {
      ok:         erreurs.length === 0,
      installes:  installes,
      supprimes:  supprimes,
      erreurs:    erreurs.length > 0 ? erreurs.join(" | ") : null
    };

  } catch (e) {
    Logger.log("EVENTS.installerTousTriggers : " + e.message);
    return { ok: false, installes: installes, supprimes: supprimes, erreurs: e.message };
  }
}


// ── desinstallerTousTriggers — remove all project triggers ────
// @returns {Object} — { ok, supprimes }
function desinstallerTousTriggers() {
  var supprimes = 0;

  try {
    var triggers = ScriptApp.getProjectTriggers();
    for (var i = 0; i < triggers.length; i++) {
      try {
        ScriptApp.deleteTrigger(triggers[i]);
        supprimes++;
      } catch (de) {
        Logger.log("EVENTS.desinstallerTousTriggers : " + de.message);
      }
    }

    _eventsLog("SYSTEM_TEMPLATES", "TRIGGERS_UNINSTALL",
               supprimes + " triggers supprimés", "INFO");

    return { ok: true, supprimes: supprimes };

  } catch (e) {
    Logger.log("EVENTS.desinstallerTousTriggers : " + e.message);
    return { ok: false, supprimes: supprimes, erreur: e.message };
  }
}


// ── listerTriggersActifs — list active triggers ────────────────
// @returns {Array} — [{ handler, type, every, uniqueId }]
function listerTriggersActifs() {
  var result = [];

  try {
    var triggers = ScriptApp.getProjectTriggers();
    for (var i = 0; i < triggers.length; i++) {
      var t = triggers[i];
      result.push({
        handler:  t.getHandlerFunction(),
        type:     t.getEventType().toString(),
        uniqueId: t.getUniqueId()
      });
    }
  } catch (e) {
    Logger.log("EVENTS.listerTriggersActifs : " + e.message);
  }

  return result;
}


// ── _verifierTriggersDupes — detect and remove duplicate triggers
// Compares active triggers against registry. If a handler has
// more than one trigger of the same type, removes the extras.
// @returns {Object} — { ok, doublons, supprimes }
function _verifierTriggersDupes() {
  var doublons  = 0;
  var supprimes = 0;

  try {
    var triggers = ScriptApp.getProjectTriggers();
    var seen     = {};  // key: "handler_type" → count

    // First pass: count occurrences
    for (var i = 0; i < triggers.length; i++) {
      var key = triggers[i].getHandlerFunction() + "_" + triggers[i].getEventType();
      seen[key] = (seen[key] || 0) + 1;
    }

    // Second pass: remove duplicates (keep first occurrence)
    var cleaned = {};
    for (var j = 0; j < triggers.length; j++) {
      var t = triggers[j];
      var tkey = t.getHandlerFunction() + "_" + t.getEventType();

      if (seen[tkey] > 1) {
        if (cleaned[tkey]) {
          // This is a duplicate — remove it
          try {
            ScriptApp.deleteTrigger(t);
            supprimes++;
          } catch (de) {
            Logger.log("EVENTS._verifierTriggersDupes deleteTrigger : " + de.message);
          }
        } else {
          cleaned[tkey] = true;
          doublons += seen[tkey] - 1;
        }
      }
    }

    if (supprimes > 0) {
      _eventsLog("SYSTEM_TEMPLATES", "TRIGGERS_DEDUPE",
                 doublons + " doublons, " + supprimes + " supprimés", "WARN");
    }

    return { ok: true, doublons: doublons, supprimes: supprimes };

  } catch (e) {
    Logger.log("EVENTS._verifierTriggersDupes : " + e.message);
    return { ok: false, doublons: 0, supprimes: 0, erreur: e.message };
  }
}


// ============================================================
// TRIGGER HANDLERS
// ============================================================

// ── _triggerOnOpen — onOpen handler ────────────────────────────
// Creates admin menu and runs quick check of critical sheets.
function _triggerOnOpen(e) {
  try {
    // Create admin menu
    var ui = SpreadsheetApp.getUi();
    ui.createMenu("MIA·PEV Admin")
      .addItem("Vérification rapide", "_quickCheckOnOpen")
      .addSeparator()
      .addItem("Audit complet", "_triggerAuditQuotidien")
      .addItem("Installer triggers", "installerTousTriggers")
      .addSeparator()
      .addItem("Statut cache", "_showCacheStats")
      .addItem("Statut triggers", "_showTriggerStats")
      .addToUi();

    // Quick check of critical sheets
    _quickCheckOnOpen();

    _eventsLog("SYSTEM", "ON_OPEN", "Menu admin créé + quick check", "INFO");

  } catch (ex) {
    Logger.log("EVENTS._triggerOnOpen : " + ex.message);
  }
}


// ── _triggerOnEdit — onEdit handler ────────────────────────────
// Auto-timestamp: updates DATE_MAJ when a data row is edited.
// Auto-status: updates STATUT_CALCUL to EN_ATTENTE on data change.
function _triggerOnEdit(e) {
  try {
    if (!e || !e.range) return;

    var sheet = e.range.getSheet();
    var sheetName = sheet.getName();

    // Only process business sheets (not system sheets)
    var businessSheets = _getBusinessSheets();
    if (businessSheets.indexOf(sheetName) === -1) return;

    // Skip header row
    var row = e.range.getRow();
    if (row < 2) return;

    // Auto-timestamp: find DATE_MAJ column and update it
    var lastCol = sheet.getLastColumn();
    if (lastCol < 1) return;

    var header = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
    var dateMajCol = -1;
    var statutCol  = -1;

    for (var c = 0; c < header.length; c++) {
      var colName = String(header[c]).trim().toUpperCase();
      if (colName === "DATE_MAJ" || colName === "DATE_MODIFICATION") {
        dateMajCol = c + 1;
      }
      if (colName === "STATUT_CALCUL") {
        statutCol = c + 1;
      }
    }

    // Update DATE_MAJ
    if (dateMajCol > 0) {
      sheet.getRange(row, dateMajCol).setValue(new Date().toISOString());
    }

    // Update STATUT_CALCUL to EN_ATTENTE when data changes
    if (statutCol > 0) {
      var statutCourant = sheet.getRange(row, statutCol).getValue();
      if (statutCourant !== "EN_ATTENTE") {
        var nouveauStatut = (typeof STATUTS_CALCUL !== "undefined") ?
                            STATUTS_CALCUL.EN_ATTENTE : "EN_ATTENTE";
        sheet.getRange(row, statutCol).setValue(nouveauStatut);
      }
    }

    // Invalidate cache for this sheet
    if (typeof invalidateCachePattern === "function") {
      invalidateCachePattern("CACHE_G_" + sheetName + "_");
      invalidateCachePattern("CACHE_R_" + sheetName + "_");
    }

  } catch (ex) {
    Logger.log("EVENTS._triggerOnEdit : " + ex.message);
  }
}


// ── _triggerAuditQuotidien — daily audit (6-hour interval) ────
// Delegates to runFullAudit() from DIAGNOSTIC.gs
function _triggerAuditQuotidien() {
  try {
    _eventsLog("SYSTEM_TEMPLATES", "AUDIT_QUOTIDIEN_START", "Début audit planifié", "INFO");

    if (typeof runFullAudit === "function") {
      var result = runFullAudit();
      _eventsLog("SYSTEM_TEMPLATES", "AUDIT_QUOTIDIEN_DONE",
                 "Audit terminé — " + (result.erreurs ? result.erreurs.length : 0) + " erreurs",
                 result && result.ok ? "INFO" : "WARN");
    } else {
      Logger.log("EVENTS._triggerAuditQuotidien : runFullAudit non disponible");
      _eventsLog("SYSTEM_TEMPLATES", "AUDIT_QUOTIDIEN_SKIP",
                 "runFullAudit non disponible", "WARN");
    }

  } catch (ex) {
    Logger.log("EVENTS._triggerAuditQuotidien : " + ex.message);
    _eventsLog("SYSTEM_TEMPLATES", "AUDIT_QUOTIDIEN_ERROR", ex.message, "ERROR");
  }
}


// ── _triggerPurgeHebdo — weekly log purge (Sunday) ────────────
// Purges expired log entries from JOURNAL_GLOBAL and LOG_SYSTEM.
function _triggerPurgeHebdo() {
  try {
    _eventsLog("SYSTEM_TEMPLATES", "PURGE_HEBDO_START", "Début purge hebdomadaire", "INFO");

    var purgedTotal = 0;

    // Purge expired cache entries
    if (typeof _purgeExpiredCache === "function") {
      var cachePurged = _purgeExpiredCache();
      purgedTotal += cachePurged;
    }

    // Purge old log entries (delegate to DAL's _dalPurgerLogs if available)
    var logSheets = [];
    if (typeof SHEETS !== "undefined") {
      logSheets = [SHEETS.JOURNAL_GLOBAL, SHEETS.LOG_SYSTEM, SHEETS.LOG_ADMIN];
    } else {
      logSheets = ["JOURNAL_GLOBAL", "LOG_SYSTEM", "LOG_ADMIN"];
    }

    for (var i = 0; i < logSheets.length; i++) {
      try {
        var ss    = SpreadsheetApp.getActiveSpreadsheet();
        var sheet = ss.getSheetByName(logSheets[i]);
        if (sheet && sheet.getLastRow() > 500) {
          // Delegate purging to DAL's internal function if accessible
          // Otherwise, use batchDeleteOldRows
          if (typeof batchDeleteOldRows === "function") {
            var cutoff = new Date();
            cutoff.setDate(cutoff.getDate() - 90); // 90 days default
            var result = batchDeleteOldRows(logSheets[i], 0, cutoff);
            if (result.ok) {
              purgedTotal += result.supprimees || 0;
            }
          }
        }
      } catch (le) {
        Logger.log("EVENTS._triggerPurgeHebdo [" + logSheets[i] + "] : " + le.message);
      }
    }

    _eventsLog("SYSTEM_TEMPLATES", "PURGE_HEBDO_DONE",
               purgedTotal + " entrées purgées au total", "INFO");

  } catch (ex) {
    Logger.log("EVENTS._triggerPurgeHebdo : " + ex.message);
    _eventsLog("SYSTEM_TEMPLATES", "PURGE_HEBDO_ERROR", ex.message, "ERROR");
  }
}


// ── _triggerHealthCheck — hourly health verification ───────────
// Checks: spreadsheet accessible, critical sheets exist, no quota issues.
function _triggerHealthCheck() {
  try {
    var checks  = [];
    var problemes = 0;

    // Check 1: Spreadsheet accessible
    try {
      var ss = SpreadsheetApp.getActiveSpreadsheet();
      if (!ss) {
        checks.push("Spreadsheet inaccessible");
        problemes++;
      } else {
        checks.push("Spreadsheet OK");
      }
    } catch (se) {
      checks.push("Spreadsheet ERROR: " + se.message);
      problemes++;
    }

    // Check 2: Critical sheets exist
    var criticalSheets = [];
    if (typeof SHEETS !== "undefined") {
      criticalSheets = [
        SHEETS.DATA_MASTER, SHEETS.PARAMETRES, SHEETS.CONNEXION,
        SHEETS.MANIFEST, SHEETS.SCHEMA_REGISTRY
      ];
    } else {
      criticalSheets = ["DATA_MASTER", "PARAMETRES", "CONNEXION", "MANIFEST", "SCHEMA_REGISTRY"];
    }

    for (var i = 0; i < criticalSheets.length; i++) {
      if (typeof sheetExistsDAL === "function") {
        if (!sheetExistsDAL(criticalSheets[i])) {
          checks.push("Feuille critique absente: " + criticalSheets[i]);
          problemes++;
        }
      }
    }

    // Check 3: Manifest schema version
    if (typeof getSchemaVersionDAL === "function") {
      try {
        var version = getSchemaVersionDAL();
        var expectedVersion = (typeof SCHEMA_VERSION !== "undefined") ? SCHEMA_VERSION : "5.1.0";
        if (version !== expectedVersion) {
          checks.push("Version schéma mismatch: " + version + " vs " + expectedVersion);
          problemes++;
        } else {
          checks.push("Schema version OK (" + version + ")");
        }
      } catch (ve) {
        checks.push("Schema version check ERROR: " + ve.message);
        problemes++;
      }
    }

    // Check 4: Verify no duplicate triggers
    var dupeResult = _verifierTriggersDupes();
    if (dupeResult.supprimes > 0) {
      checks.push("Triggers dupliqués supprimés: " + dupeResult.supprimes);
    }

    // Purge expired cache entries
    if (typeof _purgeExpiredCache === "function") {
      _purgeExpiredCache();
    }

    // Log result
    _eventsLog("SYSTEM_TEMPLATES", "HEALTH_CHECK",
               problemes + " problème(s) — " + checks.join(" | "),
               problemes > 0 ? "WARN" : "INFO");

  } catch (ex) {
    Logger.log("EVENTS._triggerHealthCheck : " + ex.message);
  }
}


// ============================================================
// UI HELPERS (called from menu)
// ============================================================

// ── Quick check on open — verifies critical sheets exist ──────
function _quickCheckOnOpen() {
  try {
    var criticalSheets = [];
    if (typeof SHEETS !== "undefined") {
      criticalSheets = [SHEETS.DATA_MASTER, SHEETS.PARAMETRES, SHEETS.CONNEXION];
    } else {
      criticalSheets = ["DATA_MASTER", "PARAMETRES", "CONNEXION"];
    }

    var missing = [];
    var ss = SpreadsheetApp.getActiveSpreadsheet();

    for (var i = 0; i < criticalSheets.length; i++) {
      if (!ss.getSheetByName(criticalSheets[i])) {
        missing.push(criticalSheets[i]);
      }
    }

    if (missing.length > 0) {
      SpreadsheetApp.getUi().alert(
        "MIA·PEV — Feuilles critiques manquantes",
        "Les feuilles suivantes sont introuvables :\n" + missing.join("\n") +
        "\n\nVeuillez contacter l'administrateur.",
        SpreadsheetApp.getUi().ButtonSet.OK
      );
    }
  } catch (e) {
    Logger.log("EVENTS._quickCheckOnOpen : " + e.message);
  }
}


// ── Show cache stats dialog ───────────────────────────────────
function _showCacheStats() {
  try {
    var stats = { entries: 0, hitRate: 0, sizeKB: 0 };
    if (typeof getCacheStats === "function") {
      stats = getCacheStats();
    }

    var msg = "Cache en mémoire :\n" +
              "  Entrées : " + stats.entries + "\n" +
              "  Hit rate : " + stats.hitRate + "%\n" +
              "  Taille : ~" + stats.sizeKB + " Ko";

    SpreadsheetApp.getUi().alert("MIA·PEV — Statut Cache", msg, SpreadsheetApp.getUi().ButtonSet.OK);
  } catch (e) {
    Logger.log("EVENTS._showCacheStats : " + e.message);
  }
}


// ── Show trigger stats dialog ─────────────────────────────────
function _showTriggerStats() {
  try {
    var triggers = listerTriggersActifs();
    var msg = "Triggers actifs (" + triggers.length + ") :\n";

    for (var i = 0; i < triggers.length; i++) {
      msg += "  " + (i + 1) + ". " + triggers[i].handler + " [" + triggers[i].type + "]\n";
    }

    SpreadsheetApp.getUi().alert("MIA·PEV — Statut Triggers", msg, SpreadsheetApp.getUi().ButtonSet.OK);
  } catch (e) {
    Logger.log("EVENTS._showTriggerStats : " + e.message);
  }
}


// ============================================================
// PRIVATE HELPERS
// ============================================================

// ── Centralized event logging ─────────────────────────────────
function _eventsLog(userId, action, detail, gravite) {
  try {
    var graviteVal = gravite || "INFO";
    var module = "EVENTS";

    if (typeof waLogDAL === "function") {
      waLogDAL(userId, "", action, module, detail, graviteVal);
    } else {
      Logger.log("EVENTS " + action + " : " + detail);
    }
  } catch (e) {
    Logger.log("EVENTS._eventsLog : " + e.message);
  }
}


// ── Get list of business sheet names ──────────────────────────
function _getBusinessSheets() {
  var sheets = [];

  if (typeof SHEETS !== "undefined") {
    sheets = [
      SHEETS.FICHE_ENTREPRISE,
      SHEETS.DONNEES_FINANCIERES_HISTO,
      SHEETS.FIABILITE_CONTROLES,
      SHEETS.HYPOTHESES,
      SHEETS.MULTIPLES,
      SHEETS.WACC,
      SHEETS.DCF,
      SHEETS.NORMALISATION,
      SHEETS.RATIOS_HISTORIQUES,
      SHEETS.SYNTHESE_DECISION,
      SHEETS.CAPTABLE,
      SHEETS.HYPOTHESES_MARCHE,
      SHEETS.PROJECTIONS_FINANCIERES,
      SHEETS.BENCHMARKS,
      SHEETS.SCENARIOS,
      SHEETS.SENSIBILITES
    ];
  } else {
    sheets = [
      "FICHE_ENTREPRISE", "DONNEES_FINANCIERES_HISTO",
      "FIABILITE_CONTROLES", "HYPOTHESES", "MULTIPLES",
      "WACC", "DCF", "NORMALISATION", "RATIOS_HISTORIQUES",
      "SYNTHESE_DECISION", "CAPTABLE", "HYPOTHESES_MARCHE",
      "PROJECTIONS_FINANCIERES", "BENCHMARKS", "SCENARIOS", "SENSIBILITES"
    ];
  }

  return sheets;
}
