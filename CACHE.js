// ============================================================
// CACHE.gs — MIA·PEV V5.1 — Cache Layer with TTL
//
// Purpose: In-memory cache for DAL read operations with TTL expiration.
//          Reduces SpreadsheetApp API calls by 80-90%.
//
// Architecture:
//   - _dalCache : in-memory object { cacheKey: { value, timestamp, ttl } }
//   - Cache keys are namespaced by sheet + userId + codeEntreprise
//   - TTL in milliseconds; default from SYS.CACHE_TTL_ constants
//   - Works alongside CacheService.getScriptCache() (cross-request)
//     but this layer is for WITHIN-request deduplication
//
// Dependencies:
//   - CONSTANTS.gs : SYS, SHEETS, GRAVITE, MODULES
//   - DAL.gs       : getRows, waLogDAL
//
// ES5 STRICT — Zéro ES6 : pas de const/let/arrow/template/destructuring
// ============================================================


// ── In-memory cache store ──────────────────────────────────────
// Structure: { "CACHE_nomFeuille_userId_code": { value: ..., ts: ..., ttl: ... } }
var _dalCache = {};

// ── Cache statistics counters ──────────────────────────────────
var _cacheHits   = 0;
var _cacheMisses = 0;

// ── Default TTL constants (ms) — aligned with SYS from CONSTANTS.gs ──
var _CACHE_TTL_DEFAULT_MS  = 30000;   // 30 s — default TTL
var _CACHE_TTL_PARAMS_MS   = 60000;   // 60 s — parameters
var _CACHE_TTL_FIND_MS     = 30000;   // 30 s — findRow results
var _CACHE_TTL_SCHEMA_MS   = 120000;  // 120 s — schema
var _CACHE_TTL_SESSION_MS  = 1800000; // 30 min — session


// ============================================================
// PUBLIC API
// ============================================================

// ── getCache — retrieve cached value or null if expired ────────
// @param {string} cle  — cache key (e.g., "FICHE_ENTREPRISE_user1_ENT-001")
// @returns {*}         — cached value or null
function getCache(cle) {
  try {
    if (!cle || typeof cle !== "string") {
      return null;
    }

    var entry = _dalCache[cle];
    if (!entry) {
      _cacheMisses++;
      return null;
    }

    var now = Date.now();
    var age = now - entry.ts;

    // TTL expired — remove and return null
    if (age > entry.ttl) {
      delete _dalCache[cle];
      _cacheMisses++;
      return null;
    }

    _cacheHits++;
    return entry.value;

  } catch (e) {
    Logger.log("CACHE.getCache : " + e.message);
    return null;
  }
}


// ── setCache — store a value with TTL ──────────────────────────
// @param {string} cle      — cache key
// @param {*}      valeur   — value to cache (must be JSON-serializable for stats)
// @param {number} ttlMs    — TTL in milliseconds (optional, default 30s)
function setCache(cle, valeur, ttlMs) {
  try {
    if (!cle || typeof cle !== "string") {
      return;
    }

    var ttl = ttlMs;
    if (typeof ttl !== "number" || ttl <= 0) {
      // Use default from CONSTANTS if available, else local default
      if (typeof SYS !== "undefined" && SYS.CACHE_TTL_FIND_SEC) {
        ttl = SYS.CACHE_TTL_FIND_SEC * 1000;
      } else {
        ttl = _CACHE_TTL_DEFAULT_MS;
      }
    }

    _dalCache[cle] = {
      value: valeur,
      ts:    Date.now(),
      ttl:   ttl
    };

  } catch (e) {
    Logger.log("CACHE.setCache : " + e.message);
  }
}


// ── invalidateCache — remove a specific cache entry ────────────
// @param {string} cle — cache key to remove
// @returns {boolean}  — true if entry existed and was removed
function invalidateCache(cle) {
  try {
    if (!cle || typeof cle !== "string") {
      return false;
    }

    if (_dalCache.hasOwnProperty(cle)) {
      delete _dalCache[cle];
      return true;
    }
    return false;

  } catch (e) {
    Logger.log("CACHE.invalidateCache : " + e.message);
    return false;
  }
}


// ── invalidateCachePattern — remove entries matching a pattern ─
// @param {string} pattern — prefix pattern (e.g., "FICHE_" removes all FICHE_* keys)
// @returns {number}       — number of entries removed
function invalidateCachePattern(pattern) {
  try {
    if (!pattern || typeof pattern !== "string") {
      return 0;
    }

    var removed = 0;
    var keys = Object.keys(_dalCache);

    for (var i = 0; i < keys.length; i++) {
      if (keys[i].indexOf(pattern) === 0) {
        delete _dalCache[keys[i]];
        removed++;
      }
    }

    if (removed > 0) {
      Logger.log("CACHE.invalidateCachePattern : " + removed +
                 " entrées supprimées pour pattern '" + pattern + "'");
    }

    return removed;

  } catch (e) {
    Logger.log("CACHE.invalidateCachePattern : " + e.message);
    return 0;
  }
}


// ── invalidateAllCache — clear entire in-memory cache ──────────
// @returns {number} — number of entries that were in cache before clear
function invalidateAllCache() {
  try {
    var count = Object.keys(_dalCache).length;
    _dalCache = {};
    _cacheHits   = 0;
    _cacheMisses = 0;

    Logger.log("CACHE.invalidateAllCache : " + count + " entrées supprimées");
    return count;

  } catch (e) {
    Logger.log("CACHE.invalidateAllCache : " + e.message);
    _dalCache = {};
    return 0;
  }
}


// ── getCacheStats — diagnostic info about cache state ──────────
// @returns {Object} — { entries, hitRate, size, keys }
function getCacheStats() {
  try {
    var keys = Object.keys(_dalCache);
    var total = _cacheHits + _cacheMisses;
    var hitRate = total > 0 ? (_cacheHits / total * 100).toFixed(1) : "0.0";

    // Estimate memory size (rough: sum of JSON stringified values)
    var sizeBytes = 0;
    for (var i = 0; i < keys.length; i++) {
      try {
        sizeBytes += JSON.stringify(_dalCache[keys[i]]).length * 2; // UTF-16
      } catch (se) {
        sizeBytes += 100; // fallback estimate
      }
    }

    return {
      entries: keys.length,
      hitRate: parseFloat(hitRate),
      hits:    _cacheHits,
      misses:  _cacheMisses,
      sizeKB:  Math.round(sizeBytes / 1024),
      keys:    keys.slice(0, 50) // limit to first 50 for display
    };

  } catch (e) {
    Logger.log("CACHE.getCacheStats : " + e.message);
    return { entries: 0, hitRate: 0, hits: 0, misses: 0, sizeKB: 0, keys: [] };
  }
}


// ── warmCache — pre-load data for a sheet into cache ───────────
// Reads data via DAL.getRows and populates individual row caches.
// @param {string} nomFeuille      — sheet name (must exist in SHEETS)
// @param {string} userId          — user identifier
// @param {string} codeEntreprise  — company code
// @returns {Object}               — { ok, cached, erreur? }
function warmCache(nomFeuille, userId, codeEntreprise) {
  try {
    // Validate inputs
    if (!nomFeuille || !userId || !codeEntreprise) {
      return { ok: false, cached: 0, erreur: "Paramètres manquants" };
    }

    // Check if getRows is available (DAL.gs loaded)
    if (typeof getRows !== "function") {
      Logger.log("CACHE.warmCache : getRows non disponible");
      return { ok: false, cached: 0, erreur: "DAL non chargé" };
    }

    // Check if data is already cached
    var globalKey = _cacheKeyGlobal(nomFeuille, userId, codeEntreprise);
    if (getCache(globalKey) !== null) {
      return { ok: true, cached: 0, message: "Déjà en cache" };
    }

    // Fetch from DAL
    var result = getRows(nomFeuille, userId, codeEntreprise);
    if (!result.ok) {
      return { ok: false, cached: 0, erreur: result.erreur || "Erreur DAL" };
    }

    var rows = result.rows || [];
    var cachedCount = 0;

    // Cache the full result set
    setCache(globalKey, rows, _CACHE_TTL_FIND_MS);
    cachedCount++;

    // Cache individual rows by row key pattern
    for (var i = 0; i < rows.length; i++) {
      var row = rows[i];
      if (row && row.length >= 2) {
        var rowKey = _cacheKeyRow(nomFeuille, String(row[0]), String(row[1]));
        setCache(rowKey, { found: true, rowIndex: -1, data: row }, _CACHE_TTL_FIND_MS);
        cachedCount++;
      }
    }

    // Log the warming
    if (typeof waLogDAL === "function") {
      waLogDAL(
        userId, "", "CACHE_WARM", "CACHE",
        nomFeuille + " : " + rows.length + " lignes préchargées (" + cachedCount + " entrées cache)",
        typeof GRAVITE !== "undefined" ? GRAVITE.INFO : "INFO"
      );
    }

    return { ok: true, cached: cachedCount };

  } catch (e) {
    Logger.log("CACHE.warmCache [" + nomFeuille + "] : " + e.message);
    return { ok: false, cached: 0, erreur: e.message };
  }
}


// ============================================================
// PRIVATE HELPERS
// ============================================================

// ── Build global cache key for a sheet+user+code combo ─────────
function _cacheKeyGlobal(nomFeuille, userId, codeEntreprise) {
  return "CACHE_G_" + nomFeuille + "_" + String(userId) + "_" + String(codeEntreprise);
}

// ── Build row-level cache key ──────────────────────────────────
function _cacheKeyRow(nomFeuille, userId, codeEntreprise) {
  return "CACHE_R_" + nomFeuille + "_" + String(userId) + "_" + String(codeEntreprise);
}

// ── Purge expired entries (call periodically) ──────────────────
// @returns {number} — number of expired entries removed
function _purgeExpiredCache() {
  try {
    var keys = Object.keys(_dalCache);
    var now  = Date.now();
    var purged = 0;

    for (var i = 0; i < keys.length; i++) {
      var entry = _dalCache[keys[i]];
      if (entry && (now - entry.ts) > entry.ttl) {
        delete _dalCache[keys[i]];
        purged++;
      }
    }

    if (purged > 0) {
      Logger.log("CACHE._purgeExpiredCache : " + purged + " entrées expirées supprimées");
    }

    return purged;

  } catch (e) {
    Logger.log("CACHE._purgeExpiredCache : " + e.message);
    return 0;
  }
}

// ── Get cache key for parameter ────────────────────────────────
function _cacheKeyParam(cle) {
  return "CACHE_P_" + String(cle);
}
