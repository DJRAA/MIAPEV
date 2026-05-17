// ============================================================
// BATCH.gs — MIA·PEV V5.1 — Batch Operations
//
// Purpose: Centralize batch write operations for efficiency.
//          Reduces API calls by grouping writes into single
//          setValues() calls instead of per-row operations.
//
// Architecture:
//   - All batch functions respect DAL rules P1–P10
//   - Uses LockService for atomicity
//   - Batches are chunked by SYS.BATCH_TAILLE_MAX (100 rows)
//   - Sleep between chunks to respect API quotas
//   - Invalidates cache after each successful batch
//
// Dependencies:
//   - CONSTANTS.gs : SYS, SHEETS, ERR, GRAVITE, MODULES
//   - DAL.gs       : _dalGetSheet, _dalReadKeys, _dalCacheInvalidate,
//                    waLogDAL, batchInsert, clearRows
//   - CACHE.gs     : invalidateCachePattern (optional)
//
// ES5 STRICT — Zéro ES6 : pas de const/let/arrow/template/destructuring
// ============================================================


// ============================================================
// PUBLIC API
// ============================================================

// ── batchWriteRows — batch insert rows into a sheet ────────────
// Inserts all rows at once using setValues(). Respects BATCH_TAILLE_MAX.
// @param {string} nomFeuille      — target sheet name
// @param {string} userId          — user identifier (col 0)
// @param {string} codeEntreprise  — company code (col 1)
// @param {Array}  rowsArray       — array of row data arrays (without USER_ID/CODE prefix)
// @returns {Object}               — { ok, inserees, erreurs? }
function batchWriteRows(nomFeuille, userId, codeEntreprise, rowsArray) {
  try {
    // Validate inputs
    if (!nomFeuille || !userId || !codeEntreprise) {
      return { ok: false, inserees: 0, erreurs: "Paramètres manquants" };
    }
    if (!rowsArray || !rowsArray.length) {
      return { ok: true, inserees: 0 };
    }

    var tailleMax = (typeof SYS !== "undefined" && SYS.BATCH_TAILLE_MAX) || 100;
    var sleepMs   = (typeof SYS !== "undefined" && SYS.BATCH_SLEEP_MS) || 100;
    var totalInserees = 0;
    var erreurs = [];

    // Chunk the rows by BATCH_TAILLE_MAX
    for (var chunk = 0; chunk < rowsArray.length; chunk += tailleMax) {
      var chunkRows = rowsArray.slice(chunk, chunk + tailleMax);
      var result = _batchInsertChunk(nomFeuille, userId, codeEntreprise, chunkRows);

      if (result.ok) {
        totalInserees += result.inserees;
      } else {
        erreurs.push("Chunk " + Math.floor(chunk / tailleMax) + ": " + (result.erreur || "Erreur inconnue"));
      }

      // Sleep between chunks (not after last)
      if (chunk + tailleMax < rowsArray.length) {
        Utilities.sleep(sleepMs);
      }
    }

    // Invalidate caches
    _batchInvalidateCaches(nomFeuille, userId, codeEntreprise);

    // Log result
    _batchLog(userId, "BATCH_WRITE", nomFeuille,
              totalInserees + "/" + rowsArray.length + " lignes insérées",
              erreurs.length > 0 ? "WARN" : "INFO");

    if (erreurs.length > 0) {
      return {
        ok: false,
        inserees: totalInserees,
        erreurs: erreurs.join(" | "),
        code: (typeof ERR !== "undefined" && ERR.ERR_BATCH_PARTIAL) || "BATCH_PARTIAL"
      };
    }

    return { ok: true, inserees: totalInserees };

  } catch (e) {
    Logger.log("BATCH.batchWriteRows [" + nomFeuille + "] : " + e.message);
    return { ok: false, inserees: 0, erreurs: e.message };
  }
}


// ── batchUpdateRows — batch update existing rows ───────────────
// Updates rows at specific indices with new data.
// @param {string} nomFeuille      — target sheet name
// @param {string} userId          — user identifier
// @param {string} codeEntreprise  — company code
// @param {Array}  updates         — [{ rowIndex: number, rowData: Array }] (without USER_ID/CODE)
// @returns {Object}               — { ok, misesAJour, erreurs? }
function batchUpdateRows(nomFeuille, userId, codeEntreprise, updates) {
  try {
    if (!nomFeuille || !userId || !codeEntreprise) {
      return { ok: false, misesAJour: 0, erreurs: "Paramètres manquants" };
    }
    if (!updates || !updates.length) {
      return { ok: true, misesAJour: 0 };
    }

    var lock = LockService.getUserLock();
    try {
      if (!lock.tryLock((typeof SYS !== "undefined" && SYS.LOCK_TIMEOUT_MS) || 10000)) {
        return {
          ok: false,
          misesAJour: 0,
          erreurs: (typeof ERR !== "undefined" && ERR.ERR_LOCK_TIMEOUT) || "LOCK_TIMEOUT"
        };
      }

      var ss    = SpreadsheetApp.getActiveSpreadsheet();
      var sheet = ss.getSheetByName(nomFeuille);
      if (!sheet) {
        return { ok: false, misesAJour: 0, erreurs: "Feuille introuvable: " + nomFeuille };
      }

      var misesAJour = 0;
      var erreurs = [];

      // [P4] Batch writes — collect all writes, but since rowIndex varies,
      // we must do individual setValues (row positions differ)
      for (var i = 0; i < updates.length; i++) {
        try {
          var idx = updates[i].rowIndex;
          var data = updates[i].rowData;
          if (!idx || idx < 2 || !data) {
            erreurs.push("Ligne " + idx + " : index ou données invalides");
            continue;
          }

          var finalRow = [userId, codeEntreprise].concat(data);
          sheet.getRange(idx, 1, 1, finalRow.length).setValues([finalRow]);
          misesAJour++;
        } catch (re) {
          erreurs.push("Ligne " + (updates[i].rowIndex || "?") + " : " + re.message);
        }
      }

      // Invalidate caches
      if (typeof _dalCacheInvalidate === "function") {
        _dalCacheInvalidate(nomFeuille, userId, codeEntreprise);
      }
      _batchInvalidateCaches(nomFeuille, userId, codeEntreprise);

      // Log result
      _batchLog(userId, "BATCH_UPDATE", nomFeuille,
                misesAJour + "/" + updates.length + " lignes mises à jour",
                erreurs.length > 0 ? "WARN" : "INFO");

      if (erreurs.length > 0) {
        return { ok: false, misesAJour: misesAJour, erreurs: erreurs.join(" | ") };
      }
      return { ok: true, misesAJour: misesAJour };

    } finally {
      lock.releaseLock();
    }

  } catch (e) {
    Logger.log("BATCH.batchUpdateRows [" + nomFeuille + "] : " + e.message);
    return { ok: false, misesAJour: 0, erreurs: e.message };
  }
}


// ── batchDeleteRows — batch delete rows by index ───────────────
// Deletes rows from bottom to top (P2 rule).
// @param {string} nomFeuille    — target sheet name
// @param {Array}  rowIndexList  — array of row indices to delete (1-based)
// @returns {Object}             — { ok, supprimees, erreurs? }
function batchDeleteRows(nomFeuille, rowIndexList) {
  try {
    if (!nomFeuille) {
      return { ok: false, supprimees: 0, erreurs: "nomFeuille manquant" };
    }
    if (!rowIndexList || !rowIndexList.length) {
      return { ok: true, supprimees: 0 };
    }

    var lock = LockService.getScriptLock();
    try {
      if (!lock.tryLock((typeof SYS !== "undefined" && SYS.LOCK_TIMEOUT_MS) || 10000)) {
        return {
          ok: false,
          supprimees: 0,
          erreurs: (typeof ERR !== "undefined" && ERR.ERR_LOCK_TIMEOUT) || "LOCK_TIMEOUT"
        };
      }

      var ss    = SpreadsheetApp.getActiveSpreadsheet();
      var sheet = ss.getSheetByName(nomFeuille);
      if (!sheet) {
        return { ok: false, supprimees: 0, erreurs: "Feuille introuvable: " + nomFeuille };
      }

      // Sort indices descending for bottom-up deletion [P2]
      var sorted = rowIndexList.slice().sort(function(a, b) { return b - a; });
      var supprimees = 0;
      var sleepDelete = 50;

      for (var i = 0; i < sorted.length; i++) {
        try {
          if (sorted[i] >= 2) {
            sheet.deleteRow(sorted[i]);
            supprimees++;
            Utilities.sleep(sleepDelete);
          }
        } catch (de) {
          Logger.log("BATCH.batchDeleteRows deleteRow(" + sorted[i] + ") : " + de.message);
        }
      }

      _batchLog("", "BATCH_DELETE", nomFeuille,
                supprimees + "/" + rowIndexList.length + " lignes supprimées", "INFO");

      return { ok: true, supprimees: supprimees };

    } finally {
      lock.releaseLock();
    }

  } catch (e) {
    Logger.log("BATCH.batchDeleteRows [" + nomFeuille + "] : " + e.message);
    return { ok: false, supprimees: 0, erreurs: e.message };
  }
}


// ── batchUpsertRows — batch upsert (insert or update) ──────────
// For each row, checks if a matching row exists. If yes, updates it.
// If not, inserts a new row.
// @param {string} nomFeuille      — target sheet name
// @param {string} userId          — user identifier
// @param {string} codeEntreprise  — company code
// @param {Array}  rowsArray       — array of row data arrays
// @returns {Object}               — { ok, inserees, misesAJour, erreurs? }
function batchUpsertRows(nomFeuille, userId, codeEntreprise, rowsArray) {
  try {
    if (!nomFeuille || !userId || !codeEntreprise) {
      return { ok: false, inserees: 0, misesAJour: 0, erreurs: "Paramètres manquants" };
    }
    if (!rowsArray || !rowsArray.length) {
      return { ok: true, inserees: 0, misesAJour: 0 };
    }

    var lock = LockService.getUserLock();
    try {
      if (!lock.tryLock((typeof SYS !== "undefined" && SYS.LOCK_TIMEOUT_MS) || 10000)) {
        return {
          ok: false,
          inserees: 0,
          misesAJour: 0,
          erreurs: (typeof ERR !== "undefined" && ERR.ERR_LOCK_TIMEOUT) || "LOCK_TIMEOUT"
        };
      }

      var ss    = SpreadsheetApp.getActiveSpreadsheet();
      var sheet = ss.getSheetByName(nomFeuille);
      if (!sheet) {
        return { ok: false, inserees: 0, misesAJour: 0, erreurs: "Feuille introuvable" };
      }

      // Read existing keys to find matches
      var lastRow = sheet.getLastRow();
      var existingKeys = {};
      if (lastRow >= 2 && typeof _dalReadKeys === "function") {
        var keys = _dalReadKeys(sheet);
        for (var k = 0; k < keys.length; k++) {
          if (String(keys[k][0]) === String(userId) &&
              String(keys[k][1]) === String(codeEntreprise)) {
            existingKeys[String(userId) + "_" + String(codeEntreprise)] = k + 2;
          }
        }
      }

      var toInsert = [];
      var toUpdate = [];
      var matchKey = String(userId) + "_" + String(codeEntreprise);
      var existingRowIdx = existingKeys[matchKey] || null;

      // For upsert with same userId/codeEntreprise, if row exists, update first; rest insert
      for (var i = 0; i < rowsArray.length; i++) {
        if (i === 0 && existingRowIdx) {
          toUpdate.push({ rowIndex: existingRowIdx, rowData: rowsArray[i] });
        } else {
          toInsert.push(rowsArray[i]);
        }
      }

      // Process updates first
      var misesAJour = 0;
      for (var u = 0; u < toUpdate.length; u++) {
        var finalRow = [userId, codeEntreprise].concat(toUpdate[u].rowData);
        sheet.getRange(toUpdate[u].rowIndex, 1, 1, finalRow.length).setValues([finalRow]);
        misesAJour++;
      }

      // Process inserts as a batch
      var inserees = 0;
      if (toInsert.length > 0) {
        var finalRows = [];
        for (var j = 0; j < toInsert.length; j++) {
          finalRows.push([userId, codeEntreprise].concat(toInsert[j]));
        }
        var insertRow = sheet.getLastRow() + 1;
        sheet.getRange(insertRow, 1, finalRows.length, finalRows[0].length).setValues(finalRows);
        inserees = finalRows.length;
      }

      // Invalidate caches
      if (typeof _dalCacheInvalidate === "function") {
        _dalCacheInvalidate(nomFeuille, userId, codeEntreprise);
      }
      _batchInvalidateCaches(nomFeuille, userId, codeEntreprise);

      _batchLog(userId, "BATCH_UPSERT", nomFeuille,
                inserees + " insérées, " + misesAJour + " mises à jour", "INFO");

      return { ok: true, inserees: inserees, misesAJour: misesAJour };

    } finally {
      lock.releaseLock();
    }

  } catch (e) {
    Logger.log("BATCH.batchUpsertRows [" + nomFeuille + "] : " + e.message);
    return { ok: false, inserees: 0, misesAJour: 0, erreurs: e.message };
  }
}


// ── batchTransferRows — transfer ownership across sheets ────────
// Transfers all rows matching ancienUserId+codeEntreprise to nouvelUserId
// across multiple business sheets.
// @param {Array}  feuillesMetier   — array of sheet name keys or names
// @param {string} ancienUserId     — current owner user ID
// @param {string} codeEntreprise   — company code
// @param {string} nouvelUserId     — new owner user ID
// @returns {Object}                — { ok, transferees, erreurs? }
function batchTransferRows(feuillesMetier, ancienUserId, codeEntreprise, nouvelUserId) {
  try {
    if (!feuillesMetier || !feuillesMetier.length || !ancienUserId ||
        !codeEntreprise || !nouvelUserId) {
      return { ok: false, transferees: 0, erreurs: "Paramètres manquants" };
    }

    // Delegate to DAL.transferRowsDAL if available
    if (typeof transferRowsDAL === "function") {
      var result = transferRowsDAL(feuillesMetier, ancienUserId, codeEntreprise, nouvelUserId);
      _batchLog(ancienUserId, "BATCH_TRANSFER", feuillesMetier.length + " feuilles",
                "Vers " + nouvelUserId, result.ok ? "INFO" : "WARN");
      return result;
    }

    // Fallback implementation if DAL.transferRowsDAL not available
    var ss      = SpreadsheetApp.getActiveSpreadsheet();
    var erreurs = [];
    var totalTransferred = 0;

    for (var s = 0; s < feuillesMetier.length; s++) {
      var sheetName = (typeof SHEETS !== "undefined" && SHEETS[feuillesMetier[s]]) ||
                      feuillesMetier[s];
      var sheet = ss.getSheetByName(sheetName);
      if (!sheet) continue;

      var lock = LockService.getScriptLock();
      try {
        if (!lock.tryLock((typeof SYS !== "undefined" && SYS.LOCK_TIMEOUT_MS) || 10000)) {
          erreurs.push(sheetName + ": lock timeout");
          continue;
        }

        var lastRow = sheet.getLastRow();
        if (lastRow < 2) continue;

        var data = sheet.getRange(2, 1, lastRow - 1, 2).getValues();
        var rowsToUpdate = [];

        for (var r = 0; r < data.length; r++) {
          if (String(data[r][0]).trim() === String(ancienUserId).trim() &&
              String(data[r][1]).trim() === String(codeEntreprise).trim()) {
            rowsToUpdate.push(r + 2);
          }
        }

        for (var m = 0; m < rowsToUpdate.length; m++) {
          sheet.getRange(rowsToUpdate[m], 1).setValue(nouvelUserId);
          totalTransferred++;
        }

      } catch (fe) {
        Logger.log("BATCH.batchTransferRows [" + sheetName + "] : " + fe.message);
        erreurs.push(sheetName + ": " + fe.message);
      } finally {
        lock.releaseLock();
      }

      Utilities.sleep(50);
    }

    _batchLog(ancienUserId, "BATCH_TRANSFER", "MANUAL",
              totalTransferred + " lignes transférées vers " + nouvelUserId,
              erreurs.length > 0 ? "WARN" : "INFO");

    if (erreurs.length > 0) {
      return { ok: false, transferees: totalTransferred, erreurs: erreurs.join(" | ") };
    }
    return { ok: true, transferees: totalTransferred };

  } catch (e) {
    Logger.log("BATCH.batchTransferRows : " + e.message);
    return { ok: false, transferees: 0, erreurs: e.message };
  }
}


// ── batchClearAndWrite — clear existing data then write new ────
// Atomic operation: clears all rows for userId+codeEntreprise,
// then inserts new rows. Uses a single lock for both operations.
// @param {string} nomFeuille      — target sheet name
// @param {string} userId          — user identifier
// @param {string} codeEntreprise  — company code
// @param {Array}  rowsArray       — new row data arrays
// @returns {Object}               — { ok, supprimees, inserees, erreurs? }
function batchClearAndWrite(nomFeuille, userId, codeEntreprise, rowsArray) {
  try {
    if (!nomFeuille || !userId || !codeEntreprise) {
      return { ok: false, supprimees: 0, inserees: 0, erreurs: "Paramètres manquants" };
    }

    var lock = LockService.getScriptLock();
    try {
      if (!lock.tryLock((typeof SYS !== "undefined" && SYS.LOCK_TIMEOUT_MS) || 10000)) {
        return {
          ok: false,
          supprimees: 0,
          inserees: 0,
          erreurs: (typeof ERR !== "undefined" && ERR.ERR_LOCK_TIMEOUT) || "LOCK_TIMEOUT"
        };
      }

      var ss    = SpreadsheetApp.getActiveSpreadsheet();
      var sheet = ss.getSheetByName(nomFeuille);
      if (!sheet) {
        return { ok: false, supprimees: 0, inserees: 0, erreurs: "Feuille introuvable" };
      }

      // Step 1: Find and delete existing rows [P2] bas-en-haut
      var lastRow = sheet.getLastRow();
      var supprimees = 0;

      if (lastRow >= 2) {
        var keys = sheet.getRange(2, 1, lastRow - 1, 2).getValues();
        var toDelete = [];

        for (var i = 0; i < keys.length; i++) {
          if (String(keys[i][0]) === String(userId) &&
              String(keys[i][1]) === String(codeEntreprise)) {
            toDelete.push(i + 2);
          }
        }

        for (var j = toDelete.length - 1; j >= 0; j--) {
          sheet.deleteRow(toDelete[j]);
          supprimees++;
          Utilities.sleep(50);
        }
      }

      // Step 2: Insert new rows
      var inserees = 0;
      if (rowsArray && rowsArray.length > 0) {
        var finalRows = [];
        for (var r = 0; r < rowsArray.length; r++) {
          finalRows.push([userId, codeEntreprise].concat(rowsArray[r]));
        }

        var newRow = sheet.getLastRow() + 1;
        sheet.getRange(newRow, 1, finalRows.length, finalRows[0].length).setValues(finalRows);
        inserees = finalRows.length;
      }

      // Invalidate caches
      if (typeof _dalCacheInvalidate === "function") {
        _dalCacheInvalidate(nomFeuille, userId, codeEntreprise);
      }
      _batchInvalidateCaches(nomFeuille, userId, codeEntreprise);

      _batchLog(userId, "BATCH_CLEAR_WRITE", nomFeuille,
                supprimees + " supprimées, " + inserees + " insérées", "INFO");

      return { ok: true, supprimees: supprimees, inserees: inserees };

    } finally {
      lock.releaseLock();
    }

  } catch (e) {
    Logger.log("BATCH.batchClearAndWrite [" + nomFeuille + "] : " + e.message);
    return { ok: false, supprimees: 0, inserees: 0, erreurs: e.message };
  }
}


// ============================================================
// PRIVATE HELPERS
// ============================================================

// ── Insert a chunk of rows (called by batchWriteRows) ──────────
function _batchInsertChunk(nomFeuille, userId, codeEntreprise, chunkRows) {
  var lock = LockService.getUserLock();
  try {
    if (!lock.tryLock((typeof SYS !== "undefined" && SYS.LOCK_TIMEOUT_MS) || 10000)) {
      return {
        ok: false,
        inserees: 0,
        erreur: (typeof ERR !== "undefined" && ERR.ERR_LOCK_TIMEOUT) || "LOCK_TIMEOUT"
      };
    }

    var ss    = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(nomFeuille);
    if (!sheet) {
      return { ok: false, inserees: 0, erreur: "Feuille introuvable: " + nomFeuille };
    }

    // Build final rows with USER_ID + CODE prefix
    var finalRows = [];
    for (var i = 0; i < chunkRows.length; i++) {
      finalRows.push([userId, codeEntreprise].concat(chunkRows[i]));
    }

    // Write batch [P3] setValues [P8] lastRow in lock
    var lastRow = sheet.getLastRow();
    var nbCols  = finalRows[0].length;
    sheet.getRange(lastRow + 1, 1, finalRows.length, nbCols).setValues(finalRows);

    return { ok: true, inserees: finalRows.length };

  } catch (e) {
    Logger.log("BATCH._batchInsertChunk [" + nomFeuille + "] : " + e.message);
    return { ok: false, inserees: 0, erreur: e.message };
  } finally {
    lock.releaseLock();
  }
}


// ── Invalidate both DAL cache and local CACHE.gs ───────────────
function _batchInvalidateCaches(nomFeuille, userId, codeEntreprise) {
  try {
    // Invalidate DAL cache
    if (typeof _dalCacheInvalidate === "function") {
      _dalCacheInvalidate(nomFeuille, userId, codeEntreprise);
    }

    // Invalidate CACHE.gs in-memory cache
    if (typeof invalidateCachePattern === "function") {
      invalidateCachePattern("CACHE_G_" + nomFeuille + "_");
      invalidateCachePattern("CACHE_R_" + nomFeuille + "_");
    }

    // Invalidate CacheService script cache
    try {
      var cacheKey = "DAL_FIND_" + nomFeuille + "_" + String(userId) + "_" +
                     String(codeEntreprise);
      CacheService.getScriptCache().remove(cacheKey);
    } catch (ce) {
      // Ignore cache service errors
    }
  } catch (e) {
    Logger.log("BATCH._batchInvalidateCaches : " + e.message);
  }
}


// ── Centralized batch logging ──────────────────────────────────
function _batchLog(userId, action, target, detail, gravite) {
  try {
    var graviteVal = gravite || "INFO";
    var module = (typeof MODULES !== "undefined" && MODULES.DAL) || "DAL";

    if (typeof waLogDAL === "function") {
      waLogDAL(userId, "", action, module, target + " — " + detail, graviteVal);
    } else {
      Logger.log("BATCH " + action + " " + target + " : " + detail);
    }
  } catch (e) {
    Logger.log("BATCH._batchLog : " + e.message);
  }
}
