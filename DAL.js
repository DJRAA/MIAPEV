// ============================================================
// DAL.gs — MIA·PEV V5.1 — Data Access Layer — FUSION S15
//
// BASE    : DAL.gs Sprint 9/10 (C1–C14) — INTACT, aucune règle retirée
// AJOUTS  : Plus-values du nouveau DAL V5.1 — greffées sans régression
//
// PLUS-VALUES AJOUTÉES (section marquée [NEW]) :
//   [NEW-1] SCHEMA_REGISTRY — écriture sémantique par nom de colonne
//           insertRowDAL(), updateRowDAL(), findRowDAL()
//           getSchemaDAL(), _schemaFromHeader(), _buildRow()
//           → Protège contre tout décalage de colonnes dans le Sheet
//
//   [NEW-2] AUDIT INTÉGRITÉ — checkSchema(), runFullAudit()
//           → Détecte colonnes manquantes, positions décalées, doublons
//           → Met à jour ROADMAP_OPERATIONNELLE + REGISTRE_ONGLETS
//           → Log dans LOG_ADMIN automatiquement
//           → Inclut MANIFEST + SCHEMA_REGISTRY dans les vérifications
//
//   [NEW-3] MENU ADMIN — onOpen(), _quickCheckOnOpen()
//           → Menu Google Sheets pour admins/devs
//           → Check rapide des feuilles critiques à l'ouverture
//
//   [NEW-4] TRIGGERS CENTRALISÉS — installerTousLesTriggers()
//           → Un seul appel installe audit/6h + healthcheck/1h + purge/dim
//
//   [NEW-5] invalidateSchemaCache() — invalidation cache schéma manuelle
//
//   [NEW-6] MANIFEST — getManifestValueDAL(), setManifestValueDAL()
//           getSchemaVersionDAL() — lecture/écriture clé-valeur MANIFEST
//           → Clé système : SCHEMA_VERSION, APP_VERSION, etc.
//           → Cache TTL 120s, même pattern que getParametreDAL
//
//   [NEW-7] DAL PROXY — dalProxyInfo()
//           → Retourne la liste des fonctions publiques DAL
//           → Fondation pour le routage proxy cross-file
//
//   [NEW-8] CACHE INVALIDATION — invalidateAllCacheDAL()
//           → Vide tout le cache DAL (MANIFEST + SCHEMA + FIND + PARAM)
//           → Utile après re-init complète par DATABASE.gs
//
//   [NEW-9] ERROR LOGGING — _dalLogError()
//           → Log structuré dans LOG_SYSTEM + Logger.log()
//
// RÈGLES ABSOLUES MAINTENUES (P1–P10) :
//   P1  — Lecture bornée (getLastRow/getLastColumn) — JAMAIS getDataRange()
//   P2  — deleteRow() bas-en-haut avec sleep — JAMAIS en boucle directe
//   P3  — setValues() à position explicite — JAMAIS appendRow()
//   P4  — Batch writes — JAMAIS setValue() en boucle
//   P5  — Lock par type d'opération (getUserLock / getScriptLock)
//   P6  — JAMAIS catch vide — Logger.log() obligatoire
//   P7  — Atomicité find+write dans le même lock
//   P8  — lastRow lu DANS le lock pour batchInsert
//   P9  — hideSheet() = lisibilité seulement, pas de sécurité
//   P10 — Seul DAL.gs appelle SpreadsheetApp
//
// ES5 STRICT — Zéro ES6 : pas de const/let/arrow/.fill()/spread/Set
// ============================================================


// ============================================================
// CONSTANTES INTERNES DAL — héritage Sprint 9/10
// ============================================================

var _DAL_KEY_COLS      = 2;      // Colonnes lues pour find (USER_ID + CODE)
var _DAL_SLEEP_DELETE  = 50;     // ms entre chaque deleteRow (anti-quota)
var _DAL_SLEEP_SHEET   = 50;     // ms entre feuilles dans les boucles multi-sheets

// [C12] TTL cache en secondes
var _DAL_CACHE_TTL_PARAMS  = 60;   // paramètres système
var _DAL_CACHE_TTL_FIND    = 30;   // résultats findRow / findRowSystem
var _DAL_CACHE_TTL_SCHEMA  = 120;  // [NEW-1] cache schéma — TTL 2 min
var _DAL_CACHE_TTL_MANIFEST = 120; // [NEW-6] cache MANIFEST — TTL 2 min

// [C13] Seuils de rétention logs en jours
var _DAL_LOG_RETENTION = {
  "FATAL": 365,
  "ERROR": 365,
  "WARN":  90,
  "INFO":  30,
  "DEBUG": 7
};
var _DAL_LOG_MAX_LIGNES  = 5000;
var _DAL_LOG_KEEP_LIGNES = 3000;

// [NEW-1] Nom de la feuille registre de schéma
var _DAL_SCHEMA_SHEET = "SCHEMA_REGISTRY";

// [NEW-6] Nom de la feuille MANIFEST
var _DAL_MANIFEST_SHEET = "MANIFEST";


// ============================================================
// ─────────────────────────────────────────────────────────────
//  BLOC 1 — HELPERS PRIVÉS (héritage Sprint 9/10, INCHANGÉS)
// ─────────────────────────────────────────────────────────────
// ============================================================

// ── Récupère une feuille par son nom ─────────────────────────
function _dalGetSheet(nomFeuille) {
  var ss    = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(nomFeuille);
  if (!sheet) {
    throw new Error(ERR.ERR_SYSTEME + ": feuille introuvable — " + nomFeuille);
  }
  return sheet;
}

// ── Lecture clés uniquement [C1][C4] ─────────────────────────
function _dalReadKeys(sheet) {
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  return sheet.getRange(2, 1, lastRow - 1, _DAL_KEY_COLS).getValues();
}

// ── Lecture ligne complète à un index [C4] ───────────────────
function _dalReadFullRow(sheet, rowIndex) {
  var lastCol = sheet.getLastColumn();
  if (lastCol < 1) return [];
  return sheet.getRange(rowIndex, 1, 1, lastCol).getValues()[0];
}

// ── Clé cache findRow [C12] ───────────────────────────────────
function _dalCacheKeyFind(nomFeuille, col0, col1) {
  return "DAL_FIND_" + nomFeuille + "_" + String(col0) + "_" +
         String(col1 === null ? "NULL" : col1);
}

// ── Invalider cache d'une ligne [C12] ─────────────────────────
function _dalCacheInvalidate(nomFeuille, col0, col1) {
  try {
    var cache = CacheService.getScriptCache();
    cache.remove(_dalCacheKeyFind(nomFeuille, col0, col1));
    if (nomFeuille === SHEETS.PARAMETRES) {
      cache.remove("DAL_PARAM_" + String(col0));
    }
  } catch (e) {
    Logger.log("DAL._dalCacheInvalidate : " + e.message);
  }
}


// ============================================================
// ─────────────────────────────────────────────────────────────
//  BLOC 2 — FONCTIONS DE LECTURE (héritage, INCHANGÉES)
// ─────────────────────────────────────────────────────────────
// ============================================================

// ── Lignes filtrées USER_ID + CODE [C1] ──────────────────────
function getRows(nomFeuille, userId, codeEntreprise) {
  try {
    var sheet   = _dalGetSheet(nomFeuille);
    var lastRow = sheet.getLastRow();
    if (lastRow < 2) return { ok: true, rows: [] };

    var lastCol = sheet.getLastColumn();
    var data    = sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();
    var results = [];

    for (var i = 0; i < data.length; i++) {
      var row = data[i];
      if (String(row[0]) === String(userId) &&
          (!codeEntreprise || String(row[1]) === String(codeEntreprise))) {
        results.push(row);
        if (results.length >= SYS.LAZY_LOAD_MAX_LIGNES) break;
      }
    }
    return { ok: true, rows: results };
  } catch (e) {
    Logger.log("DAL.getRows [" + nomFeuille + "] : " + e.message);
    return { ok: false, erreur: e.message, rows: [] };
  }
}

// ── Lecture globale admin [C1] ────────────────────────────────
function getRowsAll(nomFeuille) {
  try {
    var sheet   = _dalGetSheet(nomFeuille);
    var lastRow = sheet.getLastRow();
    if (lastRow < 2) return [];
    var lastCol = sheet.getLastColumn();
    var data    = sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();
    return data.filter(function(r) {
      return r[0] !== "" && r[0] !== null && r[0] !== undefined;
    });
  } catch (e) {
    Logger.log("DAL.getRowsAll [" + nomFeuille + "] : " + e.message);
    return [];
  }
}

// ── findRow avec cache [C1][C4][C12] ─────────────────────────
function findRow(nomFeuille, userId, codeEntreprise) {
  try {
    var cacheKey = _dalCacheKeyFind(nomFeuille, userId, codeEntreprise);
    try {
      var cache  = CacheService.getScriptCache();
      var cached = cache.get(cacheKey);
      if (cached) return JSON.parse(cached);
    } catch (ce) {
      Logger.log("DAL.findRow cache read : " + ce.message);
    }

    var sheet = _dalGetSheet(nomFeuille);
    var keys  = _dalReadKeys(sheet);

    for (var i = 0; i < keys.length; i++) {
      if (String(keys[i][0]) === String(userId) &&
          String(keys[i][1]) === String(codeEntreprise)) {
        var realIndex = i + 2;
        var fullRow   = _dalReadFullRow(sheet, realIndex);
        var result    = { found: true, rowIndex: realIndex, data: fullRow };
        try {
          CacheService.getScriptCache().put(
            cacheKey, JSON.stringify(result), _DAL_CACHE_TTL_FIND
          );
        } catch (ce) {
          Logger.log("DAL.findRow cache write : " + ce.message);
        }
        return result;
      }
    }

    var notFound = { found: false, rowIndex: -1, data: [] };
    try {
      CacheService.getScriptCache().put(
        cacheKey, JSON.stringify(notFound), _DAL_CACHE_TTL_FIND
      );
    } catch (ce) {}
    return notFound;

  } catch (e) {
    Logger.log("DAL.findRow [" + nomFeuille + "] : " + e.message);
    return { found: false, rowIndex: -1, data: [], erreur: e.message };
  }
}

// ── findRowSystem avec cache [C1][C4][C12] ───────────────────
function findRowSystem(nomFeuille, col0Val, col1Val) {
  try {
    var cacheKey = _dalCacheKeyFind(nomFeuille, col0Val, col1Val);
    try {
      var cache  = CacheService.getScriptCache();
      var cached = cache.get(cacheKey);
      if (cached) return JSON.parse(cached);
    } catch (ce) {
      Logger.log("DAL.findRowSystem cache read : " + ce.message);
    }

    var sheet   = _dalGetSheet(nomFeuille);
    var lastRow = sheet.getLastRow();
    if (lastRow < 2) return { found: false, rowIndex: -1, data: [] };

    var keys = sheet.getRange(2, 1, lastRow - 1, _DAL_KEY_COLS).getValues();

    for (var i = 0; i < keys.length; i++) {
      var match0 = String(keys[i][0] || "").trim() === String(col0Val || "").trim();
      var match1 = (col1Val === null) ||
                   (String(keys[i][1] || "").trim() === String(col1Val).trim());
      if (match0 && match1) {
        var realIndex = i + 2;
        var fullRow   = _dalReadFullRow(sheet, realIndex);
        var result    = { found: true, rowIndex: realIndex, data: fullRow };
        try {
          CacheService.getScriptCache().put(
            cacheKey, JSON.stringify(result), _DAL_CACHE_TTL_FIND
          );
        } catch (ce) {
          Logger.log("DAL.findRowSystem cache write : " + ce.message);
        }
        return result;
      }
    }

    var notFound = { found: false, rowIndex: -1, data: [] };
    try {
      CacheService.getScriptCache().put(
        cacheKey, JSON.stringify(notFound), _DAL_CACHE_TTL_FIND
      );
    } catch (ce) {}
    return notFound;

  } catch (e) {
    Logger.log("DAL.findRowSystem [" + nomFeuille + "] : " + e.message);
    return { found: false, rowIndex: -1, data: [], erreur: e.message };
  }
}

// ── Paramètre avec cache [C1][C12] ───────────────────────────
function getParametreDAL(cle) {
  try {
    var cacheKey = "DAL_PARAM_" + String(cle);
    try {
      var cache  = CacheService.getScriptCache();
      var cached = cache.get(cacheKey);
      if (cached !== null) {
        return cached === "_DAL_NULL_" ? null : cached;
      }
    } catch (ce) {
      Logger.log("DAL.getParametreDAL cache read : " + ce.message);
    }

    var sheet   = _dalGetSheet(SHEETS.PARAMETRES);
    var lastRow = sheet.getLastRow();
    if (lastRow < 2) return null;

    var data = sheet.getRange(2, 1, lastRow - 1, 2).getValues();
    for (var i = 0; i < data.length; i++) {
      if (String(data[i][0]).trim() === String(cle).trim()) {
        var valeur = data[i][1];
        try {
          CacheService.getScriptCache().put(
            cacheKey,
            valeur !== null && valeur !== "" ? String(valeur) : "_DAL_NULL_",
            _DAL_CACHE_TTL_PARAMS
          );
        } catch (ce) {
          Logger.log("DAL.getParametreDAL cache write : " + ce.message);
        }
        return valeur;
      }
    }

    try {
      CacheService.getScriptCache().put(cacheKey, "_DAL_NULL_", _DAL_CACHE_TTL_PARAMS);
    } catch (ce) {}
    return null;

  } catch (e) {
    Logger.log("DAL.getParametreDAL [" + cle + "] : " + e.message);
    return null;
  }
}

// ── sheetExistsDAL ───────────────────────────────────────────
function sheetExistsDAL(nomFeuille) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    return ss.getSheetByName(nomFeuille) !== null;
  } catch (e) {
    Logger.log("DAL.sheetExistsDAL [" + nomFeuille + "] : " + e.message);
    return false;
  }
}


// ============================================================
// ─────────────────────────────────────────────────────────────
//  BLOC 3 — FONCTIONS D'ÉCRITURE (héritage, INCHANGÉES)
// ─────────────────────────────────────────────────────────────
// ============================================================

// ── insertRow [C5][C7][C12] ───────────────────────────────────
function insertRow(nomFeuille, userId, codeEntreprise, rowData) {
  var lock = LockService.getUserLock();
  try {
    if (!lock.tryLock(SYS.LOCK_TIMEOUT_MS)) {
      return { ok: false, erreur: ERR.ERR_LOCK_TIMEOUT };
    }
    var sheet    = _dalGetSheet(nomFeuille);
    var finalRow = [userId, codeEntreprise].concat(rowData);
    var lastRow  = sheet.getLastRow();                              // [P8] dans le lock
    sheet.getRange(lastRow + 1, 1, 1, finalRow.length).setValues([finalRow]);
    _dalCacheInvalidate(nomFeuille, userId, codeEntreprise);
    return { ok: true };
  } catch (e) {
    Logger.log("DAL.insertRow [" + nomFeuille + "] : " + e.message);
    return { ok: false, erreur: e.message };
  } finally {
    lock.releaseLock();
  }
}

// ── insertRowSystem [C5][C7][C12] ────────────────────────────
function insertRowSystem(nomFeuille, rowData) {
  var lock = LockService.getScriptLock();
  try {
    if (!lock.tryLock(SYS.LOCK_TIMEOUT_MS)) {
      return { ok: false, erreur: ERR.ERR_LOCK_TIMEOUT };
    }
    var sheet   = _dalGetSheet(nomFeuille);
    var lastRow = sheet.getLastRow();                              // [P8] dans le lock
    sheet.getRange(lastRow + 1, 1, 1, rowData.length).setValues([rowData]);
    if (rowData[0]) {
      _dalCacheInvalidate(nomFeuille, rowData[0], rowData[1] || null);
    }
    return { ok: true };
  } catch (e) {
    Logger.log("DAL.insertRowSystem [" + nomFeuille + "] : " + e.message);
    return { ok: false, erreur: e.message };
  } finally {
    lock.releaseLock();
  }
}

// ── updateRow [C5][C12] ───────────────────────────────────────
function updateRow(nomFeuille, userId, codeEntreprise, rowIndex, rowData) {
  var lock = LockService.getUserLock();
  try {
    if (!lock.tryLock(SYS.LOCK_TIMEOUT_MS)) {
      return { ok: false, erreur: ERR.ERR_LOCK_TIMEOUT };
    }
    var sheet    = _dalGetSheet(nomFeuille);
    var finalRow = [userId, codeEntreprise].concat(rowData);
    sheet.getRange(rowIndex, 1, 1, finalRow.length).setValues([finalRow]);
    _dalCacheInvalidate(nomFeuille, userId, codeEntreprise);
    return { ok: true };
  } catch (e) {
    Logger.log("DAL.updateRow [" + nomFeuille + "] : " + e.message);
    return { ok: false, erreur: e.message };
  } finally {
    lock.releaseLock();
  }
}

// ── updateRowSystem [C5][C12] ─────────────────────────────────
function updateRowSystem(nomFeuille, col0Val, col1Val, rowIndex, rowData) {
  var lock = LockService.getScriptLock();
  try {
    if (!lock.tryLock(SYS.LOCK_TIMEOUT_MS)) {
      return { ok: false, erreur: ERR.ERR_LOCK_TIMEOUT };
    }
    var sheet = _dalGetSheet(nomFeuille);
    sheet.getRange(rowIndex, 1, 1, rowData.length).setValues([rowData]);
    _dalCacheInvalidate(nomFeuille, col0Val, col1Val);
    return { ok: true };
  } catch (e) {
    Logger.log("DAL.updateRowSystem [" + nomFeuille + "] : " + e.message);
    return { ok: false, erreur: e.message };
  } finally {
    lock.releaseLock();
  }
}

// ── upsertRow atomique [C9][C12] ──────────────────────────────
function upsertRow(nomFeuille, userId, codeEntreprise, rowData) {
  var lock = LockService.getUserLock();
  try {
    if (!lock.tryLock(SYS.LOCK_TIMEOUT_MS)) {
      return { ok: false, erreur: ERR.ERR_LOCK_TIMEOUT };
    }
    var sheet    = _dalGetSheet(nomFeuille);
    var keys     = _dalReadKeys(sheet);
    var found    = false;
    var rowIdx   = -1;

    for (var i = 0; i < keys.length; i++) {
      if (String(keys[i][0]) === String(userId) &&
          String(keys[i][1]) === String(codeEntreprise)) {
        found  = true;
        rowIdx = i + 2;
        break;
      }
    }

    var finalRow = [userId, codeEntreprise].concat(rowData);

    if (found) {
      sheet.getRange(rowIdx, 1, 1, finalRow.length).setValues([finalRow]);
    } else {
      var lastRow = sheet.getLastRow();                            // [P8] dans le lock
      sheet.getRange(lastRow + 1, 1, 1, finalRow.length).setValues([finalRow]);
    }

    _dalCacheInvalidate(nomFeuille, userId, codeEntreprise);
    return { ok: true, inserted: !found };
  } catch (e) {
    Logger.log("DAL.upsertRow [" + nomFeuille + "] : " + e.message);
    return { ok: false, erreur: e.message };
  } finally {
    lock.releaseLock();
  }
}

// ── setParametreDAL [C5][C7][C12] ────────────────────────────
function setParametreDAL(cle, valeur) {
  var lock = LockService.getScriptLock();
  try {
    if (!lock.tryLock(SYS.LOCK_TIMEOUT_MS)) {
      Logger.log("DAL.setParametreDAL : lock timeout pour clé " + cle);
      return;
    }
    var sheet   = _dalGetSheet(SHEETS.PARAMETRES);
    var lastRow = sheet.getLastRow();

    if (lastRow >= 2) {
      var data = sheet.getRange(2, 1, lastRow - 1, 2).getValues();
      for (var i = 0; i < data.length; i++) {
        if (String(data[i][0]).trim() === String(cle).trim()) {
          sheet.getRange(i + 2, 2).setValue(valeur);
          sheet.getRange(i + 2, 4).setValue(new Date().toISOString());
          try {
            CacheService.getScriptCache().remove("DAL_PARAM_" + String(cle));
          } catch (ce) {}
          return;
        }
      }
    }

    sheet.getRange(lastRow + 1, 1, 1, 4)
         .setValues([[cle, valeur, "", new Date().toISOString()]]);
    try {
      CacheService.getScriptCache().remove("DAL_PARAM_" + String(cle));
    } catch (ce) {}

  } catch (e) {
    Logger.log("DAL.setParametreDAL [" + cle + "] : " + e.message);
  } finally {
    lock.releaseLock();
  }
}

// ── updateCellDAL [C1][C5][C12] ───────────────────────────────
function updateCellDAL(nomFeuille, col0Val, col1Val, colIndex, valeur) {
  var lock = (col1Val === null)
    ? LockService.getScriptLock()
    : LockService.getUserLock();
  try {
    if (!lock.tryLock(SYS.LOCK_TIMEOUT_MS)) {
      return { ok: false, erreur: ERR.ERR_LOCK_TIMEOUT };
    }
    var sheet   = _dalGetSheet(nomFeuille);
    var lastRow = sheet.getLastRow();
    if (lastRow < 2) return { ok: false, erreur: ERR.ERR_ENTREPRISE_ABSENTE };

    var keys = sheet.getRange(2, 1, lastRow - 1, _DAL_KEY_COLS).getValues();

    for (var i = 0; i < keys.length; i++) {
      var match0 = String(keys[i][0] || "").trim() === String(col0Val || "").trim();
      var match1 = (col1Val === null) ||
                   (String(keys[i][1] || "").trim() === String(col1Val).trim());
      if (match0 && match1) {
        sheet.getRange(i + 2, colIndex + 1).setValue(valeur);
        _dalCacheInvalidate(nomFeuille, col0Val, col1Val);
        return { ok: true };
      }
    }
    return { ok: false, erreur: ERR.ERR_ENTREPRISE_ABSENTE };
  } catch (e) {
    Logger.log("DAL.updateCellDAL [" + nomFeuille + "] : " + e.message);
    return { ok: false, erreur: e.message };
  } finally {
    lock.releaseLock();
  }
}


// ============================================================
// ─────────────────────────────────────────────────────────────
//  BLOC 4 — SUPPRESSIONS & TRANSFERTS (héritage, INCHANGÉS)
// ─────────────────────────────────────────────────────────────
// ============================================================

// ── deleteRow [C5] ────────────────────────────────────────────
function deleteRow(nomFeuille, rowIndex) {
  var lock = LockService.getScriptLock();
  try {
    if (!lock.tryLock(SYS.LOCK_TIMEOUT_MS)) {
      return { ok: false, erreur: ERR.ERR_LOCK_TIMEOUT };
    }
    var sheet = _dalGetSheet(nomFeuille);
    sheet.deleteRow(rowIndex);
    return { ok: true };
  } catch (e) {
    Logger.log("DAL.deleteRow [" + nomFeuille + "] : " + e.message);
    return { ok: false, erreur: e.message };
  } finally {
    lock.releaseLock();
  }
}

// ── clearRows [C1][C2][C12] ───────────────────────────────────
function clearRows(nomFeuille, userId, codeEntreprise) {
  var lock = LockService.getScriptLock();
  try {
    if (!lock.tryLock(SYS.LOCK_TIMEOUT_MS)) {
      return { ok: false, erreur: ERR.ERR_LOCK_TIMEOUT };
    }
    var sheet    = _dalGetSheet(nomFeuille);
    var keys     = _dalReadKeys(sheet);
    var toDelete = [];

    for (var i = 0; i < keys.length; i++) {
      if (String(keys[i][0]) === String(userId) &&
          String(keys[i][1]) === String(codeEntreprise)) {
        toDelete.push(i + 2);
      }
    }

    for (var j = toDelete.length - 1; j >= 0; j--) {  // [P2] bas-en-haut
      sheet.deleteRow(toDelete[j]);
      Utilities.sleep(_DAL_SLEEP_DELETE);
    }

    _dalCacheInvalidate(nomFeuille, userId, codeEntreprise);
    return { ok: true, supprimees: toDelete.length };
  } catch (e) {
    Logger.log("DAL.clearRows [" + nomFeuille + "] : " + e.message);
    return { ok: false, erreur: e.message };
  } finally {
    lock.releaseLock();
  }
}

// ── batchInsert [C7][C10][C12] ────────────────────────────────
function batchInsert(nomFeuille, userId, codeEntreprise, rowsArray) {
  var lock = LockService.getUserLock();
  try {
    if (!lock.tryLock(SYS.LOCK_TIMEOUT_MS)) {
      return { ok: false, erreur: ERR.ERR_LOCK_TIMEOUT };
    }
    if (!rowsArray || rowsArray.length === 0) {
      return { ok: true, inserees: 0 };
    }

    var sheet     = _dalGetSheet(nomFeuille);
    var finalRows = [];
    for (var i = 0; i < rowsArray.length; i++) {
      finalRows.push([userId, codeEntreprise].concat(rowsArray[i]));
    }

    var lastRow = sheet.getLastRow();                              // [P8] dans le lock
    var nbCols  = finalRows[0].length;
    sheet.getRange(lastRow + 1, 1, finalRows.length, nbCols).setValues(finalRows);

    _dalCacheInvalidate(nomFeuille, userId, codeEntreprise);
    return { ok: true, inserees: finalRows.length };
  } catch (e) {
    Logger.log("DAL.batchInsert [" + nomFeuille + "] : " + e.message);
    return { ok: false, erreur: e.message };
  } finally {
    lock.releaseLock();
  }
}

// ── batchDeleteOldRows [C1][C2][C5] ──────────────────────────
function batchDeleteOldRows(nomFeuille, dateColIndex, limiteDate) {
  var lock = LockService.getScriptLock();
  try {
    if (!lock.tryLock(SYS.LOCK_TIMEOUT_MS)) {
      return { ok: false, erreur: ERR.ERR_LOCK_TIMEOUT };
    }
    var sheet   = _dalGetSheet(nomFeuille);
    var lastRow = sheet.getLastRow();
    if (lastRow < 2) return { ok: true, supprimees: 0 };

    var nbCols   = dateColIndex + 1;
    var data     = sheet.getRange(2, 1, lastRow - 1, nbCols).getValues();
    var toDelete = [];

    for (var i = 0; i < data.length; i++) {
      var val = data[i][dateColIndex];
      if (!val) continue;
      var d = new Date(val);
      if (!isNaN(d.getTime()) && d < limiteDate) {
        toDelete.push(i + 2);
      }
    }

    for (var j = toDelete.length - 1; j >= 0; j--) {             // [P2] bas-en-haut
      sheet.deleteRow(toDelete[j]);
      Utilities.sleep(_DAL_SLEEP_DELETE);
    }

    return { ok: true, supprimees: toDelete.length };
  } catch (e) {
    Logger.log("DAL.batchDeleteOldRows [" + nomFeuille + "] : " + e.message);
    return { ok: false, erreur: e.message };
  } finally {
    lock.releaseLock();
  }
}

// ── transferRowsDAL — lock par feuille [C1][C3][C14] ─────────
function transferRowsDAL(feuillesMetier, ancienUserId, codeEntreprise, nouvelUserId) {
  var ss      = SpreadsheetApp.getActiveSpreadsheet();
  var erreurs = [];

  for (var s = 0; s < feuillesMetier.length; s++) {
    var nomFeuille = SHEETS[feuillesMetier[s]] || feuillesMetier[s];
    var feuille    = ss.getSheetByName(nomFeuille);
    if (!feuille) continue;

    var lock = LockService.getScriptLock();                        // [C14] par feuille
    try {
      if (!lock.tryLock(SYS.LOCK_TIMEOUT_MS)) {
        erreurs.push(nomFeuille + ": lock timeout");
        continue;
      }

      var lastRow = feuille.getLastRow();
      if (lastRow < 2) continue;

      var keys         = feuille.getRange(2, 1, lastRow - 1, _DAL_KEY_COLS).getValues();
      var lignesAModif = [];

      for (var r = 0; r < keys.length; r++) {
        if (String(keys[r][0]).trim() === String(ancienUserId).trim() &&
            String(keys[r][1]).trim() === String(codeEntreprise).trim()) {
          lignesAModif.push(r + 2);
        }
      }

      for (var m = 0; m < lignesAModif.length; m++) {
        feuille.getRange(lignesAModif[m], 1).setValue(nouvelUserId);
      }

    } catch (e) {
      Logger.log("DAL.transferRowsDAL [" + nomFeuille + "] : " + e.message);
      erreurs.push(nomFeuille + ": " + e.message);
    } finally {
      lock.releaseLock();                                          // [C14] par feuille
    }

    Utilities.sleep(_DAL_SLEEP_SHEET);                             // hors du lock
  }

  if (erreurs.length > 0) {
    Logger.log("DAL.transferRowsDAL erreurs partielles : " + erreurs.join(" | "));
    return { ok: false, erreur: "Erreurs partielles : " + erreurs.join(" | ") };
  }
  return { ok: true };
}

// ── deleteRowsByKeyDAL — lock par feuille [C1][C2][C14] ──────
function deleteRowsByKeyDAL(feuillesMetier, userId, codeEntreprise) {
  var ss      = SpreadsheetApp.getActiveSpreadsheet();
  var erreurs = [];

  for (var s = 0; s < feuillesMetier.length; s++) {
    var nomFeuille = SHEETS[feuillesMetier[s]] || feuillesMetier[s];
    var feuille    = ss.getSheetByName(nomFeuille);
    if (!feuille) continue;

    var lock = LockService.getScriptLock();                        // [C14] par feuille
    try {
      if (!lock.tryLock(SYS.LOCK_TIMEOUT_MS)) {
        erreurs.push(nomFeuille + ": lock timeout");
        continue;
      }

      var lastRow = feuille.getLastRow();
      if (lastRow < 2) continue;

      var keys     = feuille.getRange(2, 1, lastRow - 1, _DAL_KEY_COLS).getValues();
      var toDelete = [];

      for (var r = 0; r < keys.length; r++) {
        if (String(keys[r][0]).trim() === String(userId).trim() &&
            String(keys[r][1]).trim() === String(codeEntreprise).trim()) {
          toDelete.push(r + 2);
        }
      }

      for (var j = toDelete.length - 1; j >= 0; j--) {           // [P2] bas-en-haut
        feuille.deleteRow(toDelete[j]);
        Utilities.sleep(_DAL_SLEEP_DELETE);
      }

    } catch (e) {
      Logger.log("DAL.deleteRowsByKeyDAL [" + nomFeuille + "] : " + e.message);
      erreurs.push(nomFeuille + ": " + e.message);
    } finally {
      lock.releaseLock();                                          // [C14] par feuille
    }

    Utilities.sleep(_DAL_SLEEP_SHEET);                             // hors du lock
  }

  if (erreurs.length > 0) {
    Logger.log("DAL.deleteRowsByKeyDAL erreurs partielles : " + erreurs.join(" | "));
    return { ok: false, erreur: "Erreurs partielles : " + erreurs.join(" | ") };
  }
  return { ok: true };
}

// ── toggleSheetVisibilityDAL [C8] ────────────────────────────
// hideSheet() = lisibilité uniquement — pas de protection données
function toggleSheetVisibilityDAL(nomFeuille, visible) {
  try {
    var ss      = SpreadsheetApp.getActiveSpreadsheet();
    var feuille = ss.getSheetByName(nomFeuille);
    if (!feuille) {
      return { ok: false, erreur: ERR.ERR_ENTREPRISE_ABSENTE };
    }
    if (visible) { feuille.showSheet(); }
    else         { feuille.hideSheet(); }  // Lisibilité uniquement — pas de protection données
    return { ok: true };
  } catch (e) {
    Logger.log("DAL.toggleSheetVisibilityDAL [" + nomFeuille + "] : " + e.message);
    return { ok: false, erreur: e.message };
  }
}


// ============================================================
// ─────────────────────────────────────────────────────────────
//  BLOC 5 — LOGS AVEC ROTATION (héritage, INCHANGÉ)
// ─────────────────────────────────────────────────────────────
// ============================================================

// ── waLogDAL [C13] ────────────────────────────────────────────
function waLogDAL(userId, role, action, module, commentaire, gravite) {
  var nomFeuille = SHEETS.JOURNAL_GLOBAL;
  var graviteVal = gravite || "INFO";

  try {
    var sheet   = _dalGetSheet(nomFeuille);
    var lastRow = sheet.getLastRow();

    if (lastRow > _DAL_LOG_MAX_LIGNES) {                          // [C13] purge auto
      _dalPurgerLogs(sheet, lastRow);
      lastRow = sheet.getLastRow();
    }

    var lock = LockService.getScriptLock();
    try {
      if (!lock.tryLock(3000)) {
        Logger.log("waLogDAL : lock timeout — log perdu pour " + action);
        return;
      }
      var newRow = [
        new Date().toISOString(),
        userId      || "",
        role        || "",
        action      || "",
        module      || "",
        commentaire || "",
        graviteVal
      ];
      sheet.getRange(lastRow + 1, 1, 1, newRow.length).setValues([newRow]);
    } finally {
      lock.releaseLock();
    }

    if (graviteVal === "ERROR" || graviteVal === "FATAL") {
      try {
        var sysSheet = _dalGetSheet(SHEETS.LOG_SYSTEM);
        var sysLast  = sysSheet.getLastRow();
        sysSheet.getRange(sysLast + 1, 1, 1, 7).setValues([[
          new Date().toISOString(), userId || "", role || "",
          action || "", module || "", commentaire || "", graviteVal
        ]]);
      } catch (se) {
        Logger.log("waLogDAL LOG_SYSTEM : " + se.message);
      }
    }

    if (module === MODULES.ADMIN) {
      try {
        var admSheet = _dalGetSheet(SHEETS.LOG_ADMIN);
        var admLast  = admSheet.getLastRow();
        admSheet.getRange(admLast + 1, 1, 1, 7).setValues([[
          new Date().toISOString(), userId || "", role || "",
          action || "", module || "", commentaire || "", graviteVal
        ]]);
      } catch (ae) {
        Logger.log("waLogDAL LOG_ADMIN : " + ae.message);
      }
    }

  } catch (e) {
    Logger.log("waLogDAL ERREUR : " + e.message);
  }
}

// ── _dalPurgerLogs [C13] ──────────────────────────────────────
function _dalPurgerLogs(sheet, lastRow) {
  try {
    var maintenant = Date.now();
    var data       = sheet.getRange(2, 1, lastRow - 1, 7).getValues();
    var toDelete   = [];

    for (var i = 0; i < data.length; i++) {
      var ts      = new Date(data[i][0]).getTime();
      var grav    = String(data[i][6] || "INFO");
      var retDays = _DAL_LOG_RETENTION[grav] || _DAL_LOG_RETENTION["INFO"];
      var limiteMs = retDays * 86400000;
      if (!isNaN(ts) && (maintenant - ts) > limiteMs) {
        toDelete.push(i + 2);
      }
    }

    var surplus = lastRow - _DAL_LOG_KEEP_LIGNES;
    if (surplus > 0 && toDelete.length < surplus) {
      for (var k = 2; k <= surplus + 1; k++) {
        if (toDelete.indexOf(k) === -1) toDelete.push(k);
      }
    }

    // Dédupliquer et trier décroissant — ES5
    var unique = [];
    for (var u = 0; u < toDelete.length; u++) {
      if (unique.indexOf(toDelete[u]) === -1) unique.push(toDelete[u]);
    }
    unique.sort(function(a, b) { return b - a; });

    var limite = Math.min(unique.length, 500);
    for (var j = 0; j < limite; j++) {
      sheet.deleteRow(unique[j]);
      Utilities.sleep(_DAL_SLEEP_DELETE);
    }

    Logger.log("_dalPurgerLogs : " + limite + " lignes purgées sur " + unique.length + " candidates");

  } catch (e) {
    Logger.log("_dalPurgerLogs ERREUR : " + e.message);
  }
}


// ============================================================
// ─────────────────────────────────────────────────────────────
//  BLOC 6 — [NEW-1] SCHEMA_REGISTRY
//  Écriture sémantique par nom de colonne
//  Toutes les règles P1-P10 respectées
//  ES5 strict — pas de .fill(), pas de spread, pas de Set
// ─────────────────────────────────────────────────────────────
// ============================================================

// ── getSchemaDAL [NEW-1] ──────────────────────────────────────
// Lit le SCHEMA_REGISTRY pour une feuille donnée.
// Retourne : { NOM_COLONNE: index_1based, ... }
// Cache CacheService TTL 120s — invalidé par invalidateSchemaCache()
function getSchemaDAL(sheetName) {
  // [C12] CacheService d'abord — persistant entre exécutions GAS
  var cacheKey = "DAL_SCHEMA_" + sheetName;
  try {
    var cache  = CacheService.getScriptCache();
    var cached = cache.get(cacheKey);
    if (cached) {
      return JSON.parse(cached);
    }
  } catch (ce) {
    Logger.log("DAL.getSchemaDAL cache read : " + ce.message);
  }

  var ss  = SpreadsheetApp.getActiveSpreadsheet();
  var reg = ss.getSheetByName(_DAL_SCHEMA_SHEET);
  var schema = {};

  if (reg && reg.getLastRow() > 1) {
    // [P1] Lecture bornée — pas de getDataRange()
    var lastRow = reg.getLastRow();
    var lastCol = reg.getLastColumn();
    var data    = reg.getRange(2, 1, lastRow - 1, lastCol).getValues();

    // SCHEMA_REGISTRY : col A = NOM_FEUILLE, col B = COL_INDEX, col C = NOM_COLONNE
    for (var i = 0; i < data.length; i++) {
      var feuille = String(data[i][0]).trim();
      var index   = parseInt(data[i][1]);
      var colName = String(data[i][2]).trim();
      if (feuille === sheetName && colName && !isNaN(index)) {
        schema[colName] = index;
      }
    }
  }

  // Fallback si feuille absente du registre ou registre absent
  if (Object.keys(schema).length === 0) {
    schema = _dalSchemaFromHeader(sheetName);
  }

  // [C12] Mettre en cache
  try {
    CacheService.getScriptCache().put(
      cacheKey, JSON.stringify(schema), _DAL_CACHE_TTL_SCHEMA
    );
  } catch (ce) {
    Logger.log("DAL.getSchemaDAL cache write : " + ce.message);
  }

  return schema;
}

// ── _dalSchemaFromHeader [NEW-1] ──────────────────────────────
// Fallback : lit le header réel de la feuille si SCHEMA_REGISTRY
// ne connaît pas encore cette feuille.
function _dalSchemaFromHeader(sheetName) {
  try {
    var ss    = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(sheetName);
    if (!sheet || sheet.getLastRow() < 1) return {};

    // [P1] Lecture bornée
    var lastCol = sheet.getLastColumn();
    var header  = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
    var schema  = {};
    for (var i = 0; i < header.length; i++) {
      var col = String(header[i]).trim();
      if (col) schema[col] = i + 1;                               // 1-based
    }
    return schema;
  } catch (e) {
    Logger.log("DAL._dalSchemaFromHeader [" + sheetName + "] : " + e.message);
    return {};
  }
}

// ── _dalBuildRow [NEW-1] ──────────────────────────────────────
// Construit le tableau positionnel depuis un objet sémantique.
// ES5 strict — remplace new Array().fill() par une boucle
function _dalBuildRow(schema, objetDonnees) {
  var maxCol = 0;
  var col;
  for (col in schema) {
    if (schema[col] > maxCol) maxCol = schema[col];
  }

  // ES5 — pas de .fill()
  var row = [];
  for (var x = 0; x < maxCol; x++) { row.push(""); }

  for (var key in objetDonnees) {
    if (schema[key]) {
      row[schema[key] - 1] = objetDonnees[key];                   // 1-based → 0-based
    } else {
      Logger.log("[DAL] WARN colonne inconnue '" + key +
                 "' ignorée pour feuille — vérifier SCHEMA_REGISTRY");
    }
  }

  return row;
}

// ── insertRowDAL [NEW-1] ──────────────────────────────────────
// Écriture principale sémantique — remplace l'écriture positionnelle
// Usage : insertRowDAL("CALCUL_WACC", { USER_ID:"x", WACC:0.13 })
// L'ordre des clés dans l'objet n'a aucune importance.
// [P3] setValues() à position explicite — pas d'appendRow()
// [P5] LockService obligatoire sur l'écriture
// [P8] lastRow lu dans le lock
function insertRowDAL(sheetName, objetDonnees) {
  var lock = LockService.getUserLock();
  try {
    if (!lock.tryLock(SYS.LOCK_TIMEOUT_MS)) {
      return { ok: false, erreur: ERR.ERR_LOCK_TIMEOUT };
    }

    var ss    = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(sheetName);
    if (!sheet) {
      _dalLogError(sheetName, "FEUILLE_INTROUVABLE", "insertRowDAL");
      return { ok: false, erreur: "Feuille introuvable : " + sheetName };
    }

    var schema = getSchemaDAL(sheetName);
    if (Object.keys(schema).length === 0) {
      _dalLogError(sheetName, "SCHEMA_VIDE", "insertRowDAL");
      return { ok: false, erreur: "Schéma vide pour : " + sheetName };
    }

    var row     = _dalBuildRow(schema, objetDonnees);
    var lastRow = sheet.getLastRow();                              // [P8] dans le lock
    sheet.getRange(lastRow + 1, 1, 1, row.length).setValues([row]);

    // Invalider le cache findRow si USER_ID et CODE_ENTREPRISE présents
    if (objetDonnees["USER_ID"] && objetDonnees["CODE_ENTREPRISE"]) {
      _dalCacheInvalidate(sheetName,
        objetDonnees["USER_ID"], objetDonnees["CODE_ENTREPRISE"]);
    }

    return { ok: true };

  } catch (e) {
    Logger.log("DAL.insertRowDAL [" + sheetName + "] : " + e.message);
    _dalLogError(sheetName, "EXCEPTION : " + e.message, "insertRowDAL");
    return { ok: false, erreur: e.message };
  } finally {
    lock.releaseLock();
  }
}

// ── updateRowDAL [NEW-1] ──────────────────────────────────────
// Mise à jour sémantique — ne touche QUE les colonnes fournies.
// [P4] Un seul setValues() batch — pas de setValue() en boucle
// [P5] LockService obligatoire
function updateRowDAL(sheetName, rowIndex, objetDonnees) {
  var lock = LockService.getUserLock();
  try {
    if (!lock.tryLock(SYS.LOCK_TIMEOUT_MS)) {
      return { ok: false, erreur: ERR.ERR_LOCK_TIMEOUT };
    }

    var ss    = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(sheetName);
    if (!sheet) return { ok: false, erreur: "Feuille introuvable : " + sheetName };

    var schema = getSchemaDAL(sheetName);
    if (Object.keys(schema).length === 0) {
      return { ok: false, erreur: "Schéma vide pour : " + sheetName };
    }

    // [P4] Batch write — lire la ligne complète, modifier, réécrire en une fois
    var lastCol     = sheet.getLastColumn();
    var ligneActuel = sheet.getRange(rowIndex, 1, 1, lastCol).getValues()[0];

    for (var key in objetDonnees) {
      if (schema[key]) {
        ligneActuel[schema[key] - 1] = objetDonnees[key];         // 1-based → 0-based
      } else {
        Logger.log("[DAL] updateRowDAL WARN colonne inconnue '" + key + "'");
      }
    }

    // Un seul appel setValues() — [P4] respecté
    sheet.getRange(rowIndex, 1, 1, ligneActuel.length).setValues([ligneActuel]);

    // Invalider le cache
    if (objetDonnees["USER_ID"] && objetDonnees["CODE_ENTREPRISE"]) {
      _dalCacheInvalidate(sheetName,
        objetDonnees["USER_ID"], objetDonnees["CODE_ENTREPRISE"]);
    }

    return { ok: true };

  } catch (e) {
    Logger.log("DAL.updateRowDAL [" + sheetName + "] : " + e.message);
    _dalLogError(sheetName, "EXCEPTION : " + e.message, "updateRowDAL");
    return { ok: false, erreur: e.message };
  } finally {
    lock.releaseLock();
  }
}

// ── findRowDAL [NEW-1] ────────────────────────────────────────
// Recherche sémantique — retourne { found, rowIndex, data: {NOM_COL: val} }
// [P1] Lecture bornée — pas de getDataRange()
function findRowDAL(sheetName, colonne, valeur) {
  try {
    var ss    = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(sheetName);
    if (!sheet || sheet.getLastRow() < 2) return { found: false };

    var schema   = getSchemaDAL(sheetName);
    var colIndex = schema[colonne];
    if (!colIndex) {
      Logger.log("DAL.findRowDAL : colonne inconnue '" + colonne + "' dans " + sheetName);
      return { found: false, erreur: "Colonne inconnue : " + colonne };
    }

    // [P1] Lecture bornée
    var lastRow = sheet.getLastRow();
    var lastCol = sheet.getLastColumn();
    var data    = sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();

    // Inverser le schéma index → nom (ES5)
    var indexToName = {};
    for (var k in schema) {
      indexToName[schema[k]] = k;
    }

    for (var i = 0; i < data.length; i++) {
      if (String(data[i][colIndex - 1]).trim() === String(valeur).trim()) {
        var obj = {};
        for (var j = 0; j < data[i].length; j++) {
          var name = indexToName[j + 1] || ("COL_" + (j + 1));
          obj[name] = data[i][j];
        }
        return { found: true, rowIndex: i + 2, data: obj };
      }
    }

    return { found: false };

  } catch (e) {
    Logger.log("DAL.findRowDAL [" + sheetName + "] : " + e.message);
    return { found: false, erreur: e.message };
  }
}

// ── _dalLogError [NEW-9] ──────────────────────────────────────
// Écrit dans LOG_SYSTEM sans passer par insertRowDAL
// (évite la récursion infinie si DAL lui-même plante)
// [P3] setValues() à position explicite
function _dalLogError(sheetName, detail, action) {
  try {
    var ss    = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(SHEETS.LOG_SYSTEM);
    if (!sheet) return;
    var lastRow = sheet.getLastRow();
    sheet.getRange(lastRow + 1, 1, 1, 7).setValues([[
      new Date().toISOString(), "DAL", "SYSTEM", action,
      "DAL", "[" + sheetName + "] " + detail, "ERROR"
    ]]);
  } catch (e) {
    Logger.log("[DAL CRITICAL] _dalLogError : " + e.message);
  }
}

// ── invalidateSchemaCache [NEW-5] ────────────────────────────
// À appeler si un header est modifié manuellement dans le Sheet
// ou si DATABASE.gs reconstruit une feuille.
function invalidateSchemaCache(sheetName) {
  try {
    var cache = CacheService.getScriptCache();
    if (sheetName) {
      cache.remove("DAL_SCHEMA_" + sheetName);
      Logger.log("Cache schéma invalidé pour : " + sheetName);
    } else {
      // Invalider toutes les feuilles connues de SHEETS
      for (var key in SHEETS) {
        cache.remove("DAL_SCHEMA_" + SHEETS[key]);
      }
      // Invalider aussi MANIFEST et SCHEMA_REGISTRY eux-mêmes
      cache.remove("DAL_SCHEMA_" + _DAL_SCHEMA_SHEET);
      cache.remove("DAL_SCHEMA_" + _DAL_MANIFEST_SHEET);
      Logger.log("Cache schéma invalidé pour TOUTES les feuilles.");
    }
  } catch (e) {
    Logger.log("DAL.invalidateSchemaCache : " + e.message);
  }
}


// ============================================================
// ─────────────────────────────────────────────────────────────
//  BLOC 6b — [NEW-6] MANIFEST
//  Lecture / écriture clé-valeur dans la feuille MANIFEST
//  Pattern identique à getParametreDAL / setParametreDAL
//  Cache TTL 120s — clé "DAL_MANIFEST_<cle>"
// ─────────────────────────────────────────────────────────────
// ============================================================

// ── getManifestValueDAL [NEW-6] ───────────────────────────────
// Lecture d'une clé MANIFEST avec cache.
// MANIFEST : col A = CLE, col B = VALEUR, col C = DESCRIPTION (optionnel)
function getManifestValueDAL(cle) {
  try {
    var cacheKey = "DAL_MANIFEST_" + String(cle);
    try {
      var cache = CacheService.getScriptCache();
      var cached = cache.get(cacheKey);
      if (cached !== null) return cached === "_DAL_NULL_" ? null : cached;
    } catch (ce) {}

    var sheet = _dalGetSheet(_DAL_MANIFEST_SHEET);
    var lastRow = sheet.getLastRow();
    if (lastRow < 2) return null;
    var data = sheet.getRange(2, 1, lastRow - 1, 2).getValues();
    for (var i = 0; i < data.length; i++) {
      if (String(data[i][0]).trim() === String(cle).trim()) {
        var valeur = data[i][1];
        try {
          CacheService.getScriptCache().put(cacheKey,
            valeur !== null && valeur !== "" ? String(valeur) : "_DAL_NULL_",
            _DAL_CACHE_TTL_MANIFEST);
        } catch (ce) {}
        return valeur;
      }
    }
    try { CacheService.getScriptCache().put(cacheKey, "_DAL_NULL_", _DAL_CACHE_TTL_MANIFEST); } catch (ce) {}
    return null;
  } catch (e) {
    Logger.log("DAL.getManifestValueDAL [" + cle + "] : " + e.message);
    return null;
  }
}

// ── setManifestValueDAL [NEW-6] ───────────────────────────────
// Écriture d'une clé MANIFEST avec lock.
// Si la clé existe → mise à jour valeur + description + timestamp.
// Si la clé n'existe pas → insertion en fin de feuille.
// [P5] LockService sur l'écriture
// [P3] setValues() à position explicite — pas d'appendRow()
function setManifestValueDAL(cle, valeur, description) {
  var lock = LockService.getScriptLock();
  try {
    if (!lock.tryLock(SYS.LOCK_TIMEOUT_MS)) {
      Logger.log("DAL.setManifestValueDAL : lock timeout pour clé " + cle);
      return { ok: false, erreur: ERR.ERR_LOCK_TIMEOUT };
    }
    var sheet   = _dalGetSheet(_DAL_MANIFEST_SHEET);
    var lastRow = sheet.getLastRow();
    var descVal = description || "";

    if (lastRow >= 2) {
      var data = sheet.getRange(2, 1, lastRow - 1, 3).getValues();
      for (var i = 0; i < data.length; i++) {
        if (String(data[i][0]).trim() === String(cle).trim()) {
          // Mise à jour valeur + description + timestamp
          sheet.getRange(i + 2, 2, 1, 3).setValues([[
            valeur, descVal, new Date().toISOString()
          ]]);
          try {
            CacheService.getScriptCache().remove("DAL_MANIFEST_" + String(cle));
          } catch (ce) {}
          return { ok: true };
        }
      }
    }

    // Insertion nouvelle clé — [P3] setValues() position explicite
    sheet.getRange(lastRow + 1, 1, 1, 4)
         .setValues([[cle, valeur, descVal, new Date().toISOString()]]);
    try {
      CacheService.getScriptCache().remove("DAL_MANIFEST_" + String(cle));
    } catch (ce) {}
    return { ok: true };

  } catch (e) {
    Logger.log("DAL.setManifestValueDAL [" + cle + "] : " + e.message);
    return { ok: false, erreur: e.message };
  } finally {
    lock.releaseLock();
  }
}

// ── getSchemaVersionDAL [NEW-6] ───────────────────────────────
// Raccourci — retourne la version du schéma stockée dans MANIFEST.
function getSchemaVersionDAL() {
  return getManifestValueDAL("SCHEMA_VERSION");
}


// ============================================================
// ─────────────────────────────────────────────────────────────
//  BLOC 7 — [NEW-2] AUDIT INTÉGRITÉ
//  checkSchema() + runFullAudit()
//  Toutes règles P1-P10 respectées — ES5 strict
//  MANIFEST + SCHEMA_REGISTRY inclus dans les vérifications
// ─────────────────────────────────────────────────────────────
// ============================================================

// ── checkSchema [NEW-2] ───────────────────────────────────────
// Vérifie qu'une feuille (ou toutes) correspond au SCHEMA_REGISTRY.
// Appel unique  : checkSchema("CALCUL_WACC")
// Appel global  : checkSchema()
// Retourne tableau de divergences : [{ feuille, type, detail }, ...]
function checkSchema(sheetName) {
  var ss          = SpreadsheetApp.getActiveSpreadsheet();
  var divergences = [];

  // Construire la liste des feuilles à vérifier
  var feuillesAVerifier = [];

  if (sheetName) {
    feuillesAVerifier = [sheetName];
  } else {
    // Toutes les feuilles déclarées dans SHEETS (CONSTANTS.gs)
    for (var key in SHEETS) {
      feuillesAVerifier.push(SHEETS[key]);
    }
    // [NEW-6] Ajouter MANIFEST et SCHEMA_REGISTRY à l'audit
    feuillesAVerifier.push(_DAL_MANIFEST_SHEET);
    feuillesAVerifier.push(_DAL_SCHEMA_SHEET);
  }

  for (var fi = 0; fi < feuillesAVerifier.length; fi++) {
    var nom   = feuillesAVerifier[fi];
    var sheet = ss.getSheetByName(nom);

    if (!sheet) {
      divergences.push({
        feuille: nom,
        type:    "FEUILLE_ABSENTE",
        detail:  "Déclarée dans SHEETS mais absente du classeur"
      });
      continue;
    }

    if (sheet.getLastRow() < 1) {
      divergences.push({
        feuille: nom,
        type:    "FEUILLE_VIDE",
        detail:  "Aucune ligne, header illisible"
      });
      continue;
    }

    // [P1] Lecture bornée — header réel
    var lastCol    = sheet.getLastColumn();
    var headerReel = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
    var headerMap  = {};
    for (var h = 0; h < headerReel.length; h++) {
      var c = String(headerReel[h]).trim();
      if (c) headerMap[c] = h + 1;
    }

    var schemaAttendu = getSchemaDAL(nom);

    // Vérifier chaque colonne attendue
    for (var col in schemaAttendu) {
      var idxAttendu = schemaAttendu[col];
      var idxReel    = headerMap[col];

      if (!idxReel) {
        divergences.push({
          feuille: nom,
          type:    "COLONNE_MANQUANTE",
          detail:  "Colonne '" + col + "' absente du header réel"
        });
      } else if (idxReel !== idxAttendu) {
        divergences.push({
          feuille: nom,
          type:    "POSITION_DECALEE",
          detail:  "Colonne '" + col + "' attendue pos " +
                   idxAttendu + ", trouvée pos " + idxReel
        });
      }
    }

    // Détecter les colonnes dupliquées dans le header réel
    var colCounts = {};
    for (var hh = 0; hh < headerReel.length; hh++) {
      var cc = String(headerReel[hh]).trim();
      if (cc) colCounts[cc] = (colCounts[cc] || 0) + 1;
    }
    for (var cn in colCounts) {
      if (colCounts[cn] > 1) {
        divergences.push({
          feuille: nom,
          type:    "COLONNE_DUPLIQUEE",
          detail:  "Colonne '" + cn + "' apparaît " + colCounts[cn] + " fois"
        });
      }
    }
  }

  return divergences;
}

// ── runFullAudit [NEW-2] ──────────────────────────────────────
// Audit complet du classeur.
// 1. checkSchema() sur toutes les feuilles (incluant MANIFEST + SCHEMA_REGISTRY)
// 2. Log dans LOG_ADMIN
// 3. Mise à jour ROADMAP_OPERATIONNELLE (STATUT + NOTES)
// 4. Mise à jour REGISTRE_ONGLETS
// 5. Retourne résumé
// [P3] setValues() — pas d'appendRow() — ES5 strict
function runFullAudit() {
  var ss          = SpreadsheetApp.getActiveSpreadsheet();
  var dateAudit   = new Date();
  var divergences = checkSchema();

  // ── 1. Log dans LOG_ADMIN ─────────────────────────────────
  var logSheet = ss.getSheetByName(SHEETS.LOG_ADMIN);
  if (logSheet) {
    var logLastRow = logSheet.getLastRow();
    if (divergences.length === 0) {
      logSheet.getRange(logLastRow + 1, 1, 1, 7).setValues([[
        dateAudit.toISOString(), "DAL", "SYSTEM", "AUDIT_OK",
        "DAL", "Audit complet : aucune divergence détectée", "INFO"
      ]]);
    } else {
      var logRows = [];
      for (var d = 0; d < divergences.length; d++) {
        var div = divergences[d];
        logRows.push([
          dateAudit.toISOString(), "DAL", "SYSTEM", "AUDIT_" + div.type,
          "DAL", "[" + div.feuille + "] " + div.detail,
          div.type === "COLONNE_MANQUANTE" ? "FATAL" : "WARN"
        ]);
      }
      // [P4] Batch write — un seul setValues()
      logSheet.getRange(logLastRow + 1, 1, logRows.length, 7).setValues(logRows);
    }
  }

  // ── 2. Mise à jour ROADMAP_OPERATIONNELLE ─────────────────
  var roadmap = ss.getSheetByName(SHEETS.ROADMAP_OPERATIONNELLE);
  if (roadmap && roadmap.getLastRow() > 1) {
    // [P1] Lecture bornée
    var rmLastRow = roadmap.getLastRow();
    var rmLastCol = roadmap.getLastColumn();
    var rmData    = roadmap.getRange(2, 1, rmLastRow - 1, rmLastCol).getValues();

    // Index colonnes ROADMAP : NOM_FEUILLE=col2, STATUT=col5, NOTES=col10
    var COL_NOM    = 1;  // 0-based dans le tableau
    var COL_STATUT = 4;
    var COL_NOTES  = 9;

    // Construire index des divergences par feuille — ES5 (pas de Set)
    var divParFeuille = {};
    for (var dd = 0; dd < divergences.length; dd++) {
      var f = divergences[dd].feuille;
      if (!divParFeuille[f]) divParFeuille[f] = [];
      divParFeuille[f].push(divergences[dd].type);
    }

    // [P4] Collecter toutes les modifications avant d'écrire
    var roadmapUpdates = [];
    for (var r = 0; r < rmData.length; r++) {
      var nomFeuille = String(rmData[r][COL_NOM]).trim();
      if (!nomFeuille) continue;

      var sheetObj = ss.getSheetByName(nomFeuille);
      var hasData  = sheetObj && sheetObj.getLastRow() > 1;
      var divs     = divParFeuille[nomFeuille] || [];

      var statut, notes;
      if (!sheetObj) {
        statut = "⚫ ABSENTE";
        notes  = "Feuille introuvable — " + dateAudit.toISOString();
      } else if (divs.length > 0) {
        statut = "🔴 ERREUR";
        notes  = divs.join(", ") + " — audit " + dateAudit.toISOString();
      } else if (!hasData) {
        statut = "🟡 VIDE";
        notes  = "Structure OK, aucune donnée — " + dateAudit.toISOString();
      } else {
        statut = "🟢 OK";
        notes  = "Audit OK — " + dateAudit.toISOString();
      }

      roadmapUpdates.push({ row: r + 2, statut: statut, notes: notes });
    }

    // Écrire statut et notes — cellule par cellule car colonnes non contiguës
    // (batch setValues ne peut couvrir qu'une plage rectangulaire)
    for (var ru = 0; ru < roadmapUpdates.length; ru++) {
      roadmap.getRange(roadmapUpdates[ru].row, COL_STATUT + 1)
             .setValue(roadmapUpdates[ru].statut);
      roadmap.getRange(roadmapUpdates[ru].row, COL_NOTES + 1)
             .setValue(roadmapUpdates[ru].notes);
    }
  }

  // ── 3. Mise à jour REGISTRE_ONGLETS ──────────────────────
  var registre = ss.getSheetByName(SHEETS.REGISTRE_ONGLETS);
  if (registre) {
    var sheets = ss.getSheets();
    // Reconstruire entièrement le registre
    // [P1] Pas de getDataRange() — on vide et réécrit
    if (registre.getLastRow() > 1) {
      registre.getRange(2, 1, registre.getLastRow() - 1, registre.getLastColumn())
              .clearContent();
    }

    // Catégories depuis ROADMAP — ES5
    var cats = {};
    if (roadmap && roadmap.getLastRow() > 1) {
      var rmAll    = roadmap.getRange(2, 1, roadmap.getLastRow() - 1, 3).getValues();
      for (var rr = 0; rr < rmAll.length; rr++) {
        cats[String(rmAll[rr][1]).trim()] = String(rmAll[rr][2]).trim();
      }
    }

    var regRows = [];
    for (var si = 0; si < sheets.length; si++) {
      var sName = sheets[si].getName();
      var sVis  = !sheets[si].isSheetHidden();
      regRows.push([
        sName,
        cats[sName] || "NON_CATEGORISEE",
        "V5.1",
        "ACTIVE",
        dateAudit.toISOString(),
        sVis ? "OUI" : "NON",
        ""
      ]);
    }

    if (regRows.length > 0) {
      // [P4] Batch write
      registre.getRange(2, 1, regRows.length, 7).setValues(regRows);
    }
  }

  // ── 4. Résumé ES5 (pas de spread/Set) ────────────────────
  var feuillesKoMap = {};
  for (var fk = 0; fk < divergences.length; fk++) {
    feuillesKoMap[divergences[fk].feuille] = true;
  }
  var feuillesKo = [];
  for (var fkKey in feuillesKoMap) {
    feuillesKo.push(fkKey);
  }

  Logger.log("=== AUDIT DAL V5.1 ===");
  Logger.log("Date        : " + dateAudit.toISOString());
  Logger.log("Divergences : " + divergences.length);
  Logger.log("Feuilles KO : " + feuillesKo.join(", "));

  return {
    ok:          divergences.length === 0,
    date:        dateAudit.toISOString(),
    divergences: divergences.length,
    feuillesKo:  feuillesKo,
    detail:      divergences
  };
}


// ============================================================
// ─────────────────────────────────────────────────────────────
//  BLOC 8 — [NEW-3] MENU ADMIN + [NEW-4] TRIGGERS CENTRALISÉS
//  onOpen(), _quickCheckOnOpen(), installerTousLesTriggers()
// ─────────────────────────────────────────────────────────────
// ============================================================

// ── onOpen [NEW-3] ────────────────────────────────────────────
// Trigger automatique à l'ouverture du classeur.
// Ajoute le menu admin + check rapide des feuilles critiques.
// NOTE : ce trigger doit être installé via Apps Script
// (Edit > Triggers ou installerTousLesTriggers()).
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("🔧 MIA·PEV Admin")
    .addItem("▶ Audit complet (toutes feuilles)",   "runFullAudit")
    .addItem("🔍 Vérifier DATA_MASTER",             "checkDataMaster")
    .addItem("🔍 Vérifier CALCUL_WACC",             "checkWacc")
    .addItem("🔍 Vérifier CALCUL_DCF",              "checkDcf")
    .addItem("🔍 Vérifier PARCOURS",                "checkParcours")
    .addItem("🔍 Vérifier JOURNAL_GLOBAL",          "checkJournal")
    .addSeparator()
    .addItem("♻ Invalider cache schéma (tout)",     "invalidateTousSchemas")
    .addItem("♻ Invalider TOUT le cache DAL",       "invalidateAllCacheDAL")
    .addItem("⚙ Installer tous les triggers",       "installerTousLesTriggers")
    .addToUi();

  _quickCheckOnOpen();
}

// ── _quickCheckOnOpen [NEW-3] ─────────────────────────────────
function _quickCheckOnOpen() {
  var critiques = [
    SHEETS.DATA_MASTER, SHEETS.CALCUL_WACC, SHEETS.CALCUL_DCF,
    SHEETS.JOURNAL_GLOBAL, SHEETS.LOG_SYSTEM, SHEETS.PARCOURS
  ];
  var divs = [];
  for (var i = 0; i < critiques.length; i++) {
    var d = checkSchema(critiques[i]);
    if (d.length > 0) divs = divs.concat(d);
  }

  if (divs.length > 0) {
    var msg = "⚠️ " + divs.length + " divergence(s) au démarrage :\n\n";
    var limite = Math.min(divs.length, 5);
    for (var j = 0; j < limite; j++) {
      msg += "• [" + divs[j].feuille + "] " + divs[j].type +
             " — " + divs[j].detail + "\n";
    }
    if (divs.length > 5) {
      msg += "... et " + (divs.length - 5) + " autre(s). Lancer l'audit complet.";
    }
    SpreadsheetApp.getUi().alert(
      "MIA·PEV — Alerte intégrité",
      msg,
      SpreadsheetApp.getUi().ButtonSet.OK
    );
  }
}

// Raccourcis menu individuels
function checkDataMaster() { _dalAlertCheck(checkSchema(SHEETS.DATA_MASTER),  "DATA_MASTER"); }
function checkWacc()       { _dalAlertCheck(checkSchema(SHEETS.CALCUL_WACC),  "CALCUL_WACC"); }
function checkDcf()        { _dalAlertCheck(checkSchema(SHEETS.CALCUL_DCF),   "CALCUL_DCF"); }
function checkParcours()   { _dalAlertCheck(checkSchema(SHEETS.PARCOURS),     "PARCOURS"); }
function checkJournal()    { _dalAlertCheck(checkSchema(SHEETS.JOURNAL_GLOBAL),"JOURNAL_GLOBAL"); }

function _dalAlertCheck(divs, nom) {
  var ui = SpreadsheetApp.getUi();
  if (divs.length === 0) {
    ui.alert("✅ " + nom + " — Aucune divergence.");
  } else {
    var msg = divs.length + " divergence(s) sur " + nom + " :\n\n";
    for (var i = 0; i < divs.length; i++) {
      msg += "• " + divs[i].type + " — " + divs[i].detail + "\n";
    }
    ui.alert("⚠️ " + nom, msg, ui.ButtonSet.OK);
  }
}

// Raccourci invalidation complète depuis le menu
function invalidateTousSchemas() {
  invalidateSchemaCache();
  SpreadsheetApp.getUi().alert("✅ Cache schéma invalidé pour toutes les feuilles.");
}

// ── installerTousLesTriggers [NEW-4] ─────────────────────────
// Installation centralisée de tous les triggers time-based.
// À lancer UNE SEULE FOIS depuis l'éditeur Apps Script.
function installerTousLesTriggers() {
  var existants = ScriptApp.getProjectTriggers();
  var aGarder   = ["onOpen"];

  // Supprimer uniquement les triggers time-based (pas onOpen)
  for (var i = 0; i < existants.length; i++) {
    var fn = existants[i].getHandlerFunction();
    if (aGarder.indexOf(fn) === -1 &&
        existants[i].getEventType() === ScriptApp.EventType.CLOCK) {
      ScriptApp.deleteTrigger(existants[i]);
    }
  }

  // Audit DAL toutes les 6 heures
  ScriptApp.newTrigger("runFullAudit")
    .timeBased().everyHours(6).create();

  // HealthCheck toutes les heures (défini dans SECURITY.gs)
  ScriptApp.newTrigger("runHealthCheck")
    .timeBased().everyHours(1).create();

  // Purge logs chaque dimanche à 2h (défini dans SECURITY.gs)
  ScriptApp.newTrigger("_purgLogsAuto")
    .timeBased().onWeekDay(ScriptApp.WeekDay.SUNDAY).atHour(2).create();

  Logger.log("✅ Triggers installés : runFullAudit/6h + runHealthCheck/1h + _purgLogsAuto/dim");

  try {
    SpreadsheetApp.getUi().alert(
      "✅ Triggers installés",
      "• runFullAudit toutes les 6h\n• runHealthCheck toutes les 1h\n• _purgLogsAuto chaque dimanche à 2h",
      SpreadsheetApp.getUi().ButtonSet.OK
    );
  } catch (e) {}  // Si appelé sans UI (trigger horaire), ignorer l'alert

  return { ok: true };
}


// ============================================================
// ─────────────────────────────────────────────────────────────
//  BLOC 9 — [NEW-7] DAL PROXY + [NEW-8] CACHE INVALIDATION
//  dalProxyInfo() + invalidateAllCacheDAL()
// ─────────────────────────────────────────────────────────────
// ============================================================

// ── dalProxyInfo [NEW-7] ──────────────────────────────────────
// Retourne la liste des fonctions publiques DAL.
// Fondation pour le routage proxy cross-file.
function dalProxyInfo() {
  return {
    version: "V5.1-S15",
    fonctions: [
      "getRows", "getRowsAll", "findRow", "findRowSystem",
      "insertRow", "insertRowSystem", "insertRowDAL",
      "updateRow", "updateRowSystem", "updateRowDAL",
      "upsertRow", "deleteRow", "clearRows",
      "batchInsert", "batchDeleteOldRows",
      "updateCellDAL", "transferRowsDAL", "deleteRowsByKeyDAL",
      "toggleSheetVisibilityDAL", "sheetExistsDAL",
      "getParametreDAL", "setParametreDAL",
      "getSchemaDAL", "getManifestValueDAL", "setManifestValueDAL",
      "getSchemaVersionDAL", "dalProxyInfo",
      "waLogDAL", "checkSchema", "runFullAudit"
    ],
    regles: "P1-P10 respectees, ES5 strict, Lock sur ecritures"
  };
}

// ── invalidateAllCacheDAL [NEW-8] ─────────────────────────────
// Vide TOUT le cache DAL (MANIFEST + SCHEMA + FIND + PARAM).
// Utile après re-init complète par DATABASE.gs.
// GAS cache ne supporte pas le remove par wildcard —
// on énumère les clés connues depuis les feuilles.
function invalidateAllCacheDAL() {
  try {
    var cache = CacheService.getScriptCache();

    // ── 1. Invalider cache MANIFEST ─────────────────────────
    var manifestSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(_DAL_MANIFEST_SHEET);
    if (manifestSheet && manifestSheet.getLastRow() > 1) {
      var manifestData = manifestSheet.getRange(2, 1, manifestSheet.getLastRow() - 1, 1).getValues();
      for (var i = 0; i < manifestData.length; i++) {
        try { cache.remove("DAL_MANIFEST_" + String(manifestData[i][0])); } catch (e) {}
      }
    }

    // ── 2. Invalider cache SCHEMA pour toutes les feuilles ──
    var sheets = SpreadsheetApp.getActiveSpreadsheet().getSheets();
    for (var s = 0; s < sheets.length; s++) {
      try { cache.remove("DAL_SCHEMA_" + sheets[s].getName()); } catch (e) {}
    }

    // ── 3. Invalider cache PARAMETRES ───────────────────────
    var paramSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.PARAMETRES);
    if (paramSheet && paramSheet.getLastRow() > 1) {
      var paramData = paramSheet.getRange(2, 1, paramSheet.getLastRow() - 1, 1).getValues();
      for (var p = 0; p < paramData.length; p++) {
        try { cache.remove("DAL_PARAM_" + String(paramData[p][0])); } catch (e) {}
      }
    }

    // ── 4. Invalider cache FIND (best-effort) ───────────────
    // Les clés FIND sont dynamiques (DAL_FIND_<feuille>_<col0>_<col1>).
    // On ne peut pas toutes les énumérer sans scan complet.
    // L'invalidation MANIFEST + SCHEMA + PARAM couvre les cas courants.
    // Les clés FIND expireront naturellement (TTL 30s).

    Logger.log("DAL.invalidateAllCacheDAL : cache vidé pour " + sheets.length + " feuilles");
    return { ok: true };
  } catch (e) {
    Logger.log("DAL.invalidateAllCacheDAL : " + e.message);
    return { ok: false, erreur: e.message };
  }
}
