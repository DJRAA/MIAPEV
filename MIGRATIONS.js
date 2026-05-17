// ============================================================
// MIGRATIONS.gs — MIA·PEV V5.1 — Schema Migration Engine
//
// Purpose: Version-controlled database schema migrations.
//          Works with MANIFEST and SCHEMA_REGISTRY sheets to
//          track schema version and apply incremental changes.
//
// Architecture:
//   - Migrations are version-ordered functions (_migrationVxxtovYy)
//   - executerMigrations() runs all pending migrations in order
//   - Each migration is atomic: success logs, failure aborts
//   - MANIFEST sheet tracks SCHEMA_VERSION
//   - SCHEMA_REGISTRY sheet logs each migration execution
//   - Lock prevents concurrent migrations
//
// Migration Path:
//   V4.0 → V5.0 : +Import sheets, +Wizard, +Gemini API
//   V5.0 → V5.1 : +Templates, +MANIFEST, +SCHEMA_REGISTRY, +batch/cache
//   V5.1 → V5.2 : (placeholder for future)
//
// Dependencies:
//   - CONSTANTS.gs : SHEETS, ERR, SYS, SCHEMA_VERSION, MODULES, GRAVITE
//   - DAL.gs       : getManifestValueDAL, setManifestValueDAL,
//                    waLogDAL, sheetExistsDAL
//
// ES5 STRICT — Zéro ES6 : pas de const/let/arrow/template/destructuring
// ============================================================


// ── Migration registry: ordered list of version transitions ────
// Each entry: { from, to, fn }
// Functions are called with (ss) as parameter.
var _MIGRATION_STEPS = [
  { from: "4.0.0", to: "5.0.0", fn: "_migrationV40toV50" },
  { from: "5.0.0", to: "5.1.0", fn: "_migrationV50toV51" },
  { from: "5.1.0", to: "5.2.0", fn: "_migrationV51toV52" }
];


// ============================================================
// PUBLIC API
// ============================================================

// ── executerMigrations — run all pending migrations ────────────
// Reads current version from MANIFEST, then applies each migration
// in sequence until the target version (SCHEMA_VERSION) is reached.
// @param {Spreadsheet} ss — optional Spreadsheet object (default: active)
// @returns {Object}       — { ok, fromVersion, toVersion, migrationsExecuted, erreurs }
function executerMigrations(ss) {
  var lock = LockService.getScriptLock();
  try {
    var lockTimeout = (typeof MIGRATION_LOCK_TIMEOUT_MS !== "undefined") ?
                      MIGRATION_LOCK_TIMEOUT_MS : 30000;

    if (!lock.tryLock(lockTimeout)) {
      _migrationLog("MIGRATION_LOCK_TIMEOUT", "Verrou de migration occupé", "ERROR");
      return {
        ok: false,
        fromVersion: null,
        toVersion: null,
        migrationsExecuted: 0,
        erreurs: "Verrou de migration occupé — une autre migration est en cours"
      };
    }

    // Get active spreadsheet
    if (!ss) {
      ss = SpreadsheetApp.getActiveSpreadsheet();
    }

    // Read current schema version
    var currentVersion = getSchemaVersion();
    var targetVersion  = (typeof SCHEMA_VERSION !== "undefined") ? SCHEMA_VERSION : "5.1.0";

    _migrationLog("MIGRATION_START",
                  "Version courante: " + currentVersion + " → Cible: " + targetVersion,
                  "INFO");

    // Already at target version
    if (currentVersion === targetVersion) {
      _migrationLog("MIGRATION_SKIP", "Schéma déjà à jour (" + targetVersion + ")", "INFO");
      return {
        ok: true,
        fromVersion: currentVersion,
        toVersion: targetVersion,
        migrationsExecuted: 0,
        erreurs: null
      };
    }

    // Run migrations in order
    var executed = 0;
    var version = currentVersion;
    var erreurs = [];

    for (var i = 0; i < _MIGRATION_STEPS.length; i++) {
      var step = _MIGRATION_STEPS[i];

      // Skip if we haven't reached this migration's from version
      if (_compareVersions(version, step.from) < 0) {
        continue;
      }

      // Skip if we've already passed this migration's to version
      if (_compareVersions(version, step.to) >= 0) {
        continue;
      }

      // Check if migration function exists
      if (typeof this[step.fn] !== "function") {
        var errMsg = "Fonction de migration introuvable: " + step.fn;
        _migrationLog("MIGRATION_MISSING_FN", errMsg, "ERROR");
        erreurs.push(errMsg);
        continue;
      }

      // Execute the migration
      _migrationLog("MIGRATION_EXEC",
                    "Exécution " + step.from + " → " + step.to + " (" + step.fn + ")",
                    "INFO");

      try {
        var result = this[step.fn](ss);

        if (result && result.ok) {
          // Update version in MANIFEST
          version = step.to;
          setSchemaVersion(version);
          enregistrerMigration(step.to, step.fn + " — " + (result.detail || "OK"));
          executed++;

          _migrationLog("MIGRATION_STEP_OK",
                        step.from + " → " + step.to + " réussie", "INFO");
        } else {
          var stepErr = (result && result.erreur) ? result.erreur : "Erreur inconnue";
          _migrationLog("MIGRATION_STEP_FAIL",
                        step.from + " → " + step.to + " échouée: " + stepErr, "ERROR");
          erreurs.push(step.fn + ": " + stepErr);

          // Stop migration chain on failure
          break;
        }
      } catch (me) {
        _migrationLog("MIGRATION_STEP_EXCEPTION",
                      step.fn + " exception: " + me.message, "ERROR");
        erreurs.push(step.fn + ": " + me.message);
        break;
      }
    }

    // Verify integrity after migrations
    if (executed > 0) {
      try {
        verifierIntegritePostMigration(ss);
      } catch (ve) {
        _migrationLog("MIGRATION_INTEGRITY_WARN",
                      "Post-migration verification a échoué: " + ve.message, "WARN");
      }
    }

    _migrationLog("MIGRATION_DONE",
                  "Migrations terminées: " + executed + " exécutées, version: " + version,
                  erreurs.length > 0 ? "WARN" : "INFO");

    return {
      ok:               erreurs.length === 0,
      fromVersion:      currentVersion,
      toVersion:        version,
      migrationsExecuted: executed,
      erreurs:          erreurs.length > 0 ? erreurs.join(" | ") : null
    };

  } catch (e) {
    Logger.log("MIGRATIONS.executerMigrations : " + e.message);
    _migrationLog("MIGRATION_FATAL", e.message, "FATAL");
    return {
      ok: false,
      fromVersion: null,
      toVersion: null,
      migrationsExecuted: 0,
      erreurs: e.message
    };
  } finally {
    lock.releaseLock();
  }
}


// ── getSchemaVersion — read current version from MANIFEST ──────
// @returns {string} — current schema version (e.g., "5.1.0")
function getSchemaVersion() {
  try {
    // Try DAL's getManifestValueDAL first
    if (typeof getManifestValueDAL === "function") {
      var version = getManifestValueDAL("SCHEMA_VERSION");
      if (version && String(version).trim() !== "") {
        return String(version).trim();
      }
    }

    // Fallback: read MANIFEST sheet directly
    var ss  = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName("MANIFEST");
    if (!sheet || sheet.getLastRow() < 2) {
      return "0.0.0"; // No manifest = uninitialized
    }

    var lastRow = sheet.getLastRow();
    var data = sheet.getRange(2, 1, lastRow - 1, 2).getValues();
    for (var i = 0; i < data.length; i++) {
      if (String(data[i][0]).trim() === "SCHEMA_VERSION") {
        var v = String(data[i][1]).trim();
        return v || "0.0.0";
      }
    }

    return "0.0.0";

  } catch (e) {
    Logger.log("MIGRATIONS.getSchemaVersion : " + e.message);
    return "0.0.0";
  }
}


// ── setSchemaVersion — update MANIFEST with new version ────────
// @param {string} version — new schema version
function setSchemaVersion(version) {
  try {
    if (!version || typeof version !== "string") {
      Logger.log("MIGRATIONS.setSchemaVersion : version invalide");
      return;
    }

    // Try DAL's setManifestValueDAL first
    if (typeof setManifestValueDAL === "function") {
      setManifestValueDAL("SCHEMA_VERSION", version);
      return;
    }

    // Fallback: write directly to MANIFEST sheet
    var ss    = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName("MANIFEST");
    if (!sheet) {
      Logger.log("MIGRATIONS.setSchemaVersion : feuille MANIFEST introuvable");
      return;
    }

    var lastRow = sheet.getLastRow();
    if (lastRow >= 2) {
      var data = sheet.getRange(2, 1, lastRow - 1, 2).getValues();
      for (var i = 0; i < data.length; i++) {
        if (String(data[i][0]).trim() === "SCHEMA_VERSION") {
          sheet.getRange(i + 2, 2).setValue(version);
          sheet.getRange(i + 2, 3).setValue(new Date().toISOString());
          return;
        }
      }
    }

    // Not found — insert new row
    sheet.getRange(lastRow + 1, 1, 1, 3)
         .setValues([["SCHEMA_VERSION", version, new Date().toISOString()]]);

  } catch (e) {
    Logger.log("MIGRATIONS.setSchemaVersion : " + e.message);
  }
}


// ── enregistrerMigration — log migration to SCHEMA_REGISTRY ────
// @param {string} version     — target version of the migration
// @param {string} description — description of what was done
function enregistrerMigration(version, description) {
  try {
    var ss    = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName("SCHEMA_REGISTRY");
    if (!sheet) {
      Logger.log("MIGRATIONS.enregistrerMigration : feuille SCHEMA_REGISTRY introuvable");
      return;
    }

    var lastRow = sheet.getLastRow();
    var entry = [
      "_MIGRATION_LOG",
      version || "",
      "MIGRATION_EXEC",
      new Date().toISOString(),
      description || ""
    ];

    // Determine column count from header
    var lastCol = sheet.getLastColumn();
    if (lastCol < entry.length) lastCol = entry.length;

    // Pad entry to match column count
    while (entry.length < lastCol) entry.push("");

    sheet.getRange(lastRow + 1, 1, 1, entry.length).setValues([entry]);

  } catch (e) {
    Logger.log("MIGRATIONS.enregistrerMigration : " + e.message);
  }
}


// ── verifierIntegritePostMigration — verify after migration ────
// Checks that all expected sheets exist and headers are coherent.
// @param {Spreadsheet} ss — optional Spreadsheet object
// @returns {Object}       — { ok, problemes }
function verifierIntegritePostMigration(ss) {
  var problemes = [];

  try {
    if (!ss) {
      ss = SpreadsheetApp.getActiveSpreadsheet();
    }

    // Check 1: MANIFEST exists and has SCHEMA_VERSION
    var manifest = ss.getSheetByName("MANIFEST");
    if (!manifest) {
      problemes.push("Feuille MANIFEST introuvable");
    } else {
      var version = getSchemaVersion();
      if (version === "0.0.0") {
        problemes.push("SCHEMA_VERSION non défini dans MANIFEST");
      }
    }

    // Check 2: SCHEMA_REGISTRY exists
    var registry = ss.getSheetByName("SCHEMA_REGISTRY");
    if (!registry) {
      problemes.push("Feuille SCHEMA_REGISTRY introuvable");
    }

    // Check 3: Critical system sheets exist
    var criticalSheets = ["DATA_MASTER", "PARAMETRES", "CONNEXION",
                          "GESTION_USERS", "JOURNAL_GLOBAL"];
    for (var i = 0; i < criticalSheets.length; i++) {
      if (!ss.getSheetByName(criticalSheets[i])) {
        problemes.push("Feuille critique absente: " + criticalSheets[i]);
      }
    }

    // Check 4: Business sheets have headers
    var businessSheets = [];
    if (typeof TEMPLATES_FEUILLES_METIER !== "undefined") {
      businessSheets = TEMPLATES_FEUILLES_METIER;
    } else {
      businessSheets = ["FICHE_ENTREPRISE", "DONNEES_FINANCIERES_HISTO",
                        "HYPOTHESES", "WACC", "DCF", "MULTIPLES"];
    }

    for (var b = 0; b < businessSheets.length; b++) {
      var bSheet = ss.getSheetByName(businessSheets[b]);
      if (bSheet && bSheet.getLastRow() < 1) {
        problemes.push("Feuille sans header: " + businessSheets[b]);
      }
    }

    _migrationLog("MIGRATION_INTEGRITY",
                  problemes.length + " problème(s) détecté(s)",
                  problemes.length > 0 ? "WARN" : "INFO");

    return { ok: problemes.length === 0, problemes: problemes };

  } catch (e) {
    Logger.log("MIGRATIONS.verifierIntegritePostMigration : " + e.message);
    return { ok: false, problemes: ["Exception: " + e.message] };
  }
}


// ============================================================
// MIGRATION FUNCTIONS — Version-specific implementations
// ============================================================

// ── _migrationV40toV50 — V4.0 → V5.0 ─────────────────────────
// Adds: Import pipeline sheets, Wizard sheets, Gemini configuration.
// @param {Spreadsheet} ss
// @returns {Object} — { ok, detail?, erreur? }
function _migrationV40toV50(ss) {
  try {
    if (!ss) {
      ss = SpreadsheetApp.getActiveSpreadsheet();
    }

    var sheetsAdded = 0;

    // Import pipeline sheets to create
    var importSheets = [
      { name: "IMPORT_FILES",    headers: ["FILE_ID", "FILE_NAME", "FILE_TYPE", "FILE_SIZE", "UPLOADED_BY", "UPLOAD_DATE", "STATUS", "PROCESSING_NOTES"] },
      { name: "IMPORT_QUEUE",    headers: ["QUEUE_ID", "FILE_ID", "STATUS", "PRIORITY", "CREATED_DATE", "STARTED_DATE", "COMPLETED_DATE", "ERROR_MSG"] },
      { name: "IMPORT_RAW_DATA", headers: ["FILE_ID", "SHEET_NAME", "ROW_INDEX", "RAW_VALUES", "EXTRACTION_STATUS", "CONFIDENCE"] },
      { name: "IMPORT_MAPPING",  headers: ["FILE_ID", "SOURCE_COL", "TARGET_FIELD", "TARGET_SHEET", "MAPPING_TYPE", "CONFIDENCE", "VALIDATED"] },
      { name: "IMPORT_VALIDATION", headers: ["FILE_ID", "FIELD", "VALUE", "EXPECTED_FORMAT", "VALID", "CORRECTED_VALUE", "NOTES"] },
      { name: "IMPORT_ERRORS",   headers: ["FILE_ID", "ERROR_CODE", "ERROR_MSG", "SEVERITY", "ROW_INDEX", "RESOLVED", "RESOLUTION_DATE"] },
      { name: "IMPORT_HISTORY",  headers: ["IMPORT_ID", "USER_ID", "FILE_NAME", "IMPORT_DATE", "ROWS_TOTAL", "ROWS_VALID", "ROWS_ERRORS", "STATUS"] },
      { name: "IMPORT_SOURCES",  headers: ["SOURCE_ID", "SOURCE_NAME", "SOURCE_TYPE", "API_URL", "API_KEY", "LAST_SYNC", "STATUS"] },
      { name: "IMPORT_TEMPLATES", headers: ["TEMPLATE_ID", "TEMPLATE_NAME", "FILE_TYPE", "SECTOR", "MAPPING_CONFIG", "DESCRIPTION"] }
    ];

    for (var i = 0; i < importSheets.length; i++) {
      var sheetDef = importSheets[i];
      var existing = ss.getSheetByName(sheetDef.name);

      if (!existing) {
        var newSheet = ss.insertSheet(sheetDef.name);
        // Write headers
        var headerRow = [sheetDef.headers];
        newSheet.getRange(1, 1, 1, sheetDef.headers.length).setValues(headerRow);
        // Style header
        newSheet.getRange(1, 1, 1, sheetDef.headers.length)
                .setBackground("#263238")
                .setFontColor("#FFFFFF")
                .setFontWeight("bold");
        sheetsAdded++;
        Utilities.sleep(200);
      }
    }

    // Add Gemini API parameters to PARAMETRES if missing
    if (typeof setParametreDAL === "function") {
      setParametreDAL("GEMINI_API_KEY", "");
      setParametreDAL("GEMINI_MODEL", "gemini-1.5-flash");
    }

    return {
      ok: true,
      detail: sheetsAdded + " feuilles import créées"
    };

  } catch (e) {
    Logger.log("MIGRATIONS._migrationV40toV50 : " + e.message);
    return { ok: false, erreur: e.message };
  }
}


// ── _migrationV50toV51 — V5.0 → V5.1 ─────────────────────────
// Adds: MANIFEST, SCHEMA_REGISTRY, template system, TYPE_ENTREPRISE column.
// @param {Spreadsheet} ss
// @returns {Object} — { ok, detail?, erreur? }
function _migrationV50toV51(ss) {
  try {
    if (!ss) {
      ss = SpreadsheetApp.getActiveSpreadsheet();
    }

    var changesCount = 0;

    // Step 1: Create MANIFEST sheet
    var manifest = ss.getSheetByName("MANIFEST");
    if (!manifest) {
      manifest = ss.insertSheet("MANIFEST");
      manifest.getRange(1, 1, 1, 4).setValues([["KEY", "VALUE", "TYPE", "LAST_MODIFIED"]]);
      manifest.getRange(1, 1, 1, 4)
              .setBackground("#263238").setFontColor("#FFFFFF").setFontWeight("bold");

      // Insert default manifest entries
      var manifestEntries = [
        ["SCHEMA_VERSION", "5.1.0", "STRING", new Date().toISOString()],
        ["APP_VERSION", "V5.1", "STRING", new Date().toISOString()],
        ["LAST_MIGRATION", new Date().toISOString(), "DATE", new Date().toISOString()],
        ["MIGRATION_COUNT", "1", "NUMBER", new Date().toISOString()]
      ];
      manifest.getRange(2, 1, manifestEntries.length, 4).setValues(manifestEntries);
      changesCount++;
      Utilities.sleep(200);
    }

    // Step 2: Create SCHEMA_REGISTRY sheet
    var registry = ss.getSheetByName("SCHEMA_REGISTRY");
    if (!registry) {
      registry = ss.insertSheet("SCHEMA_REGISTRY");
      registry.getRange(1, 1, 1, 5).setValues([["NOM_FEUILLE", "COL_INDEX", "NOM_COLONNE", "TYPE", "DESCRIPTION"]]);
      registry.getRange(1, 1, 1, 5)
              .setBackground("#263238").setFontColor("#FFFFFF").setFontWeight("bold");
      changesCount++;
      Utilities.sleep(200);
    }

    // Step 3: Add TYPE_ENTREPRISE column to DB_ENTREPRISES if missing
    _ajouterColonneSiAbsente(ss, "DB_ENTREPRISES", "TYPE_ENTREPRISE", -1, "USER");

    // Step 4: Add DB_ENTREPRISES_TEMPLATES sheet if missing
    var tplDb = ss.getSheetByName("DB_ENTREPRISES_TEMPLATES");
    if (!tplDb) {
      tplDb = ss.insertSheet("DB_ENTREPRISES_TEMPLATES");
      var tplHeaders = ["USER_ID", "CODE_ENTREPRISE", "NOM", "SECTEUR", "PAYS",
                        "TYPE_ENTREPRISE", "TEMPLATE_CODE", "DATE_CREATION",
                        "DESCRIPTION", "ETAPE_MAX", "DIFFICULTE"];
      tplDb.getRange(1, 1, 1, tplHeaders.length).setValues([tplHeaders]);
      tplDb.getRange(1, 1, 1, tplHeaders.length)
           .setBackground("#263238").setFontColor("#FFFFFF").setFontWeight("bold");
      changesCount++;
      Utilities.sleep(200);
    }

    // Step 5: Populate MANIFEST with SCHEMA_VERSION
    setSchemaVersion("5.1.0");

    return {
      ok: true,
      detail: changesCount + " changements V5.0→V5.1 appliqués"
    };

  } catch (e) {
    Logger.log("MIGRATIONS._migrationV50toV51 : " + e.message);
    return { ok: false, erreur: e.message };
  }
}


// ── _migrationV51toV52 — V5.1 → V5.2 (placeholder) ────────────
// Future migration placeholder. Add actual migration logic here.
// @param {Spreadsheet} ss
// @returns {Object} — { ok, detail?, erreur? }
function _migrationV51toV52(ss) {
  try {
    // Placeholder — no actual migrations defined for V5.2 yet
    // When V5.2 features are planned, implement them here.

    _migrationLog("MIGRATION_V51_V52_SKIP",
                  "Migration V5.1→V5.2 non encore implémentée (placeholder)", "INFO");

    return {
      ok: true,
      detail: "Aucune migration nécessaire (V5.2 placeholder)"
    };

  } catch (e) {
    Logger.log("MIGRATIONS._migrationV51toV52 : " + e.message);
    return { ok: false, erreur: e.message };
  }
}


// ============================================================
// MIGRATION HELPERS
// ============================================================

// ── _ajouterColonneSiAbsente — add a column if it doesn't exist ─
// @param {Spreadsheet} ss          — spreadsheet object
// @param {string}      nomFeuille  — sheet name
// @param {string}      nomColonne  — column name to add
// @param {number}      position    — 1-based position (-1 = append at end)
// @param {*}           valeurDefaut — default value for existing rows
// @returns {boolean}               — true if column was added
function _ajouterColonneSiAbsente(ss, nomFeuille, nomColonne, position, valeurDefaut) {
  try {
    if (!ss) {
      ss = SpreadsheetApp.getActiveSpreadsheet();
    }

    var sheet = ss.getSheetByName(nomFeuille);
    if (!sheet) {
      Logger.log("MIGRATIONS._ajouterColonneSiAbsente : feuille " + nomFeuille + " introuvable");
      return false;
    }

    // Check if column already exists in header
    var lastCol = sheet.getLastColumn();
    if (lastCol < 1) {
      Logger.log("MIGRATIONS._ajouterColonneSiAbsente : feuille " + nomFeuille + " sans header");
      return false;
    }

    var header = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
    for (var c = 0; c < header.length; c++) {
      if (String(header[c]).trim() === nomColonne) {
        return false; // Already exists
      }
    }

    // Add column at end (position -1) or at specified position
    var insertCol = (position > 0 && position <= lastCol + 1) ? position : lastCol + 1;

    // Insert column
    if (insertCol <= lastCol) {
      sheet.insertColumns(insertCol);
    }

    // Set header
    sheet.getRange(1, insertCol).setValue(nomColonne);
    sheet.getRange(1, insertCol)
         .setBackground("#263238").setFontColor("#FFFFFF").setFontWeight("bold");

    // Set default value for existing data rows
    var lastRow = sheet.getLastRow();
    if (lastRow > 1 && valeurDefaut !== undefined && valeurDefaut !== null) {
      var defaultValue = valeurDefaut;
      if (typeof valeurDefaut === "string") {
        // Batch set string values
        var values = [];
        for (var r = 0; r < lastRow - 1; r++) {
          values.push([defaultValue]);
        }
        sheet.getRange(2, insertCol, lastRow - 1, 1).setValues(values);
      } else {
        sheet.getRange(2, insertCol, lastRow - 1, 1).setValue(defaultValue);
      }
    }

    _migrationLog("MIGRATION_COL_ADDED",
                  nomFeuille + "." + nomColonne + " ajoutée à la position " + insertCol,
                  "INFO");

    return true;

  } catch (e) {
    Logger.log("MIGRATIONS._ajouterColonneSiAbsente : " + e.message);
    return false;
  }
}


// ── _renommerColonneSiPresente — rename a column if it exists ──
// @param {Spreadsheet} ss         — spreadsheet object
// @param {string}      nomFeuille — sheet name
// @param {string}      ancienNom  — current column name
// @param {string}      nouveauNom — new column name
// @returns {boolean}              — true if column was renamed
function _renommerColonneSiPresente(ss, nomFeuille, ancienNom, nouveauNom) {
  try {
    if (!ss) {
      ss = SpreadsheetApp.getActiveSpreadsheet();
    }

    var sheet = ss.getSheetByName(nomFeuille);
    if (!sheet) {
      Logger.log("MIGRATIONS._renommerColonneSiPresente : feuille " + nomFeuille + " introuvable");
      return false;
    }

    var lastCol = sheet.getLastColumn();
    if (lastCol < 1) return false;

    var header = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
    for (var c = 0; c < header.length; c++) {
      if (String(header[c]).trim() === ancienNom) {
        sheet.getRange(1, c + 1).setValue(nouveauNom);
        _migrationLog("MIGRATION_COL_RENAMED",
                      nomFeuille + ": " + ancienNom + " → " + nouveauNom,
                      "INFO");
        return true;
      }
    }

    return false; // Column not found

  } catch (e) {
    Logger.log("MIGRATIONS._renommerColonneSiPresente : " + e.message);
    return false;
  }
}


// ============================================================
// PRIVATE HELPERS
// ============================================================

// ── Compare semantic versions (e.g., "5.1.0" vs "5.2.0") ────
// @returns {number} — -1 if a < b, 0 if a === b, 1 if a > b
function _compareVersions(a, b) {
  try {
    var partsA = String(a).split(".");
    var partsB = String(b).split(".");

    var maxLen = Math.max(partsA.length, partsB.length);

    for (var i = 0; i < maxLen; i++) {
      var numA = parseInt(partsA[i]) || 0;
      var numB = parseInt(partsB[i]) || 0;

      if (numA < numB) return -1;
      if (numA > numB) return 1;
    }

    return 0;
  } catch (e) {
    Logger.log("MIGRATIONS._compareVersions : " + e.message);
    return 0;
  }
}


// ── Centralized migration logging ─────────────────────────────
function _migrationLog(action, detail, gravite) {
  try {
    var graviteVal = gravite || "INFO";
    var module = (typeof MODULES !== "undefined" && MODULES.MIGRATION) || "MIGRATION";

    if (typeof waLogDAL === "function") {
      waLogDAL("SYSTEM_TEMPLATES", "", action, module, detail, graviteVal);
    } else {
      Logger.log("MIGRATION " + action + " [" + graviteVal + "] : " + detail);
    }
  } catch (e) {
    Logger.log("MIGRATIONS._migrationLog : " + e.message);
  }
}
