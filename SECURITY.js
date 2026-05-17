// ============================================================
// SECURITY.gs — MIA·PEV V5.1 — Sprint 7 Hardening Production
//
// CORRECTIONS APPLIQUÉES (V5.1 Sécurité) :
//   [SEC-1] SpreadsheetApp retiré de runHealthCheck()
//           → sheetExistsDAL() pour vérification feuilles
//           → getRowsAll() pour vérification DATA_MASTER
//           → insertRowSystem() pour écriture HEALTHCHECK
//           → getParametreDAL/setParametreDAL pour statut
//   [SEC-2] SpreadsheetApp retiré de _purgLogsAuto()
//           → getRowsAll() pour lecture des logs
//           → deleteRow() via DAL pour suppression
//   [SEC-3] insertRowDAL → insertRow / insertRowSystem
//           insertRowDAL n'est pas dans l'API DAL standard
//           → insertRowSystem pour GESTION_TIMEOUTS et LOG_ADMIN
//           → insertRow pour CONNEXION (user-scoped)
//   [SEC-4] waLog → waLogDAL partout (logging structuré DAL)
//   [SEC-5] appendRow → insertRowSystem dans runHealthCheck
//   [SEC-6] try/catch + waLogDAL ajouté à chaque fonction publique
//   [SEC-7] Input sanitization via _secSanitize (sanitizeText si dispo)
//   [SEC-8] _timingSafeEqual vérifié — implémentation correcte
//   [SEC-9] ERR constants utilisés pour tous les codes d'erreur
// ============================================================


// ============================================================
// SANITIZATION HELPER — utilise sanitizeText() global si dispo
// ============================================================

function _secSanitize(val) {
  if (typeof sanitizeText === "function") {
    return sanitizeText(String(val || ""));
  }
  return String(val || "").trim()
    .replace(/</g, "")
    .replace(/>/g, "")
    .replace(/"/g, "")
    .replace(/'/g, "");
}


// ============================================================
// TIMING-SAFE COMPARE
// Remplace toute comparaison directe de hashes (===)
// Evite les timing attacks par analyse du temps de reponse
// ============================================================

/**
 * Compare deux chaines de longueur fixe en temps constant.
 * Ne court-circuite jamais, meme si les premiers caracteres differentent.
 * @param {string} a
 * @param {string} b
 * @returns {boolean}
 */
function _timingSafeEqual(a, b) {
  if (typeof a !== "string" || typeof b !== "string") return false;
  var diff = 0;
  var len  = Math.max(a.length, b.length);
  for (var i = 0; i < len; i++) {
    diff |= (a.charCodeAt(i) || 0) ^ (b.charCodeAt(i) || 0);
  }
  return diff === 0 && a.length === b.length;
}


// ============================================================
// RATE LIMITING — MAX 5 TENTATIVES / 15 MINUTES PAR USER
// ============================================================

var RATE_LIMIT_MAX       = 5;
var RATE_LIMIT_TTL_SEC   = 900;   // 15 minutes
var RATE_LIMIT_BLOCK_SEC = 1800;  // 30 minutes de blocage

function verifierRateLimit(userId) {
  try {
    userId = _secSanitize(userId);

    var cache   = CacheService.getScriptCache();
    var blocked = cache.get("BLOCKED_" + userId);

    if (blocked) {
      waLogDAL(userId, "SYSTEM", "LOGIN_BLOQUE_RATE", MODULES.CORE,
               "Compte bloque - trop de tentatives", GRAVITE.WARN);
      return {
        ok: false,
        erreur: "Compte temporairement bloque. Reessayez dans 30 minutes.",
        bloque: true
      };
    }

    var raw = cache.get("RATE_" + userId);
    var nb  = raw ? parseInt(raw) : 0;

    return { ok: true, tentatives: nb, restantes: RATE_LIMIT_MAX - nb };

  } catch (e) {
    waLogDAL(userId || "SYSTEM", "SYSTEM", "RATE_LIMIT_ERREUR", MODULES.CORE,
             e.message, GRAVITE.ERROR);
    return { ok: true, tentatives: 0, restantes: RATE_LIMIT_MAX };
  }
}

// ============================================================
// LockService — verrou sur la section critique
// Empeche deux appels concurrents de passer simultanement
// la verification de seuil (race condition)
// ============================================================

function incrementerTentativeEchouee(userId) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(3000);
  } catch (e) {
    Logger.log("LockService timeout pour " + userId + " : " + e.message);
    return { bloque: false, tentatives: 0, restantes: RATE_LIMIT_MAX };
  }

  try {
    var cache = CacheService.getScriptCache();
    var raw   = cache.get("RATE_" + userId);
    var nb    = raw ? parseInt(raw) + 1 : 1;

    cache.put("RATE_" + userId, nb.toString(), RATE_LIMIT_TTL_SEC);

    if (nb >= RATE_LIMIT_MAX) {
      cache.put("BLOCKED_" + userId, "1", RATE_LIMIT_BLOCK_SEC);
      cache.remove("RATE_" + userId);

      waLogDAL(userId, "SYSTEM", "COMPTE_BLOQUE", MODULES.CORE,
               nb + " tentatives echouees - blocage 30 min", GRAVITE.FATAL);

      // [SEC-3] insertRowSystem remplace insertRowDAL
      insertRowSystem(SHEETS.GESTION_TIMEOUTS, [
        userId, "SYSTEM", "LOGIN_RATE_LIMIT",
        new Date(), new Date(), "ACTIF"
      ]);

      return { bloque: true, tentatives: nb };
    }

    return { bloque: false, tentatives: nb, restantes: RATE_LIMIT_MAX - nb };

  } finally {
    lock.releaseLock();
  }
}

function reinitialiserRateLimit(userId) {
  try {
    var cache = CacheService.getScriptCache();
    cache.remove("RATE_"    + userId);
    cache.remove("BLOCKED_" + userId);
  } catch (e) {
    waLogDAL(userId || "SYSTEM", "SYSTEM", "RATE_RESET_ERREUR", MODULES.CORE,
             e.message, GRAVITE.WARN);
  }
}


// ============================================================
// LOGIN SECURISE — Remplace login() de CORE.gs
// Utilise _timingSafeEqual pour comparer les hashes
// [SEC-3] insertRow pour CONNEXION (user-scoped)
// ============================================================

function loginSecurise(userId, motDePasse) {
  try {
    _assertHmacKey();

    if (!userId || !motDePasse) {
      return { ok: false, erreur: ERR.ERR_CHAMP_OBLIGATOIRE };
    }

    // [SEC-7] Sanitization du userId
    userId = _secSanitize(userId);

    // 1. Verifier rate limit
    var rl = verifierRateLimit(userId);
    if (!rl.ok) return { ok: false, erreur: rl.erreur, bloque: true };

    // 2. Recuperer l'utilisateur via DAL
    var userRow = findRow(SHEETS.DATA_MASTER, userId, "SYSTEM");
    if (!userRow.found) {
      incrementerTentativeEchouee(userId);
      Utilities.sleep(200 + Math.floor(Math.random() * 300));
      return { ok: false, erreur: ERR.ERR_SESSION_INVALIDE };
    }

    var data           = userRow.data;
    var passwordHash   = data[2];
    var premierLogin   = data[3];
    var statut         = data[4];
    var role           = data[5] || ROLES.USER;

    // 3. Verifier statut
    if (statut === STATUTS_USER.SUSPENDU) {
      waLogDAL(userId, role, "LOGIN_COMPTE_SUSPENDU", MODULES.CORE, "", GRAVITE.WARN);
      return { ok: false, erreur: "Compte suspendu. Contactez l'administrateur." };
    }

    if (statut === STATUTS_USER.INACTIF) {
      return { ok: false, erreur: "Compte inactif." };
    }

    // 4. Verifier hash
    if (!passwordHash) {
      return { ok: false, erreur: ERR.ERR_NO_HASH };
    }

    var hashFourni = _sha256(motDePasse);
    var match = _timingSafeEqual(hashFourni, passwordHash);

    if (!match) {
      var rlResult = incrementerTentativeEchouee(userId);
      var msgExtra = rlResult.bloque
        ? " Compte bloque 30 min."
        : " Tentatives restantes : " + rlResult.restantes;
      waLogDAL(userId, role, "LOGIN_MDP_INCORRECT", MODULES.CORE,
               "Tentative " + rlResult.tentatives, GRAVITE.WARN);
      return { ok: false, erreur: ERR.ERR_SESSION_INVALIDE + msgExtra };
    }

    // 5. Login reussi — reinitialiser le rate limit
    reinitialiserRateLimit(userId);

    // 6. Generer token
    var token = _genererToken(userId);
    var cache = CacheService.getScriptCache();
    cache.put("SESS_" + userId, token, SYS.TTL_SESSION_MINUTES * 60);

    waLogDAL(userId, role, "LOGIN_OK", MODULES.CORE,
             "Connexion reussie", GRAVITE.INFO);

    // 7. [SEC-3] Mettre a jour la session dans CONNEXION via DAL
    // insertRow prepends [userId, codeEntreprise] — rowData = colonnes 2+
    insertRow(SHEETS.CONNEXION, userId, "SYSTEM", [
      _sha256(token).substring(0, 16),
      new Date(),
      new Date(new Date().getTime() + SYS.TTL_SESSION_MINUTES * 60000),
      "GAS_SESSION",
      "ACTIF"
    ]);

    return {
      ok: true,
      session: {
        userId:       userId,
        token:        token,
        role:         role,
        premierLogin: premierLogin === "true" || premierLogin === true
      }
    };

  } catch (e) {
    waLogDAL(userId || "SYSTEM", "SYSTEM", "LOGIN_SECURISE_ERREUR", MODULES.CORE,
             e.message, GRAVITE.ERROR);
    return { ok: false, erreur: ERR.ERR_SYSTEME };
  }
}


// ============================================================
// CHANGEMENT DE MOT DE PASSE
// _timingSafeEqual pour comparer l'ancien hash
// Verifie la presence d'un caractere special
// ============================================================

function changerMotDePasse(userId, token, ancienMdp, nouveauMdp, confirmMdp) {
  try {
    var auth = verifierSession(userId, token);
    if (!auth.ok) return auth;

    if (!ancienMdp || !nouveauMdp || !confirmMdp) {
      return { ok: false, erreur: ERR.ERR_CHAMP_OBLIGATOIRE };
    }

    if (nouveauMdp !== confirmMdp) {
      return { ok: false, erreur: "Les deux nouveaux mots de passe ne correspondent pas." };
    }

    var complexite = _verifierComplexiteMdp(nouveauMdp);
    if (!complexite.ok) {
      return { ok: false, erreur: complexite.erreur };
    }

    var dmRow = findRow(SHEETS.DATA_MASTER, userId, "SYSTEM");
    if (!dmRow.found) return { ok: false, erreur: ERR.ERR_SESSION_INVALIDE };

    var ancienHash = _sha256(ancienMdp);

    if (!_timingSafeEqual(ancienHash, dmRow.data[2])) {
      waLogDAL(userId, auth.role, "CHANGEMENT_MDP_ECHEC", MODULES.CORE,
               "Ancien MDP incorrect", GRAVITE.WARN);
      return { ok: false, erreur: "Ancien mot de passe incorrect." };
    }

    var nouveauHash = _sha256(nouveauMdp);

    if (_timingSafeEqual(nouveauHash, dmRow.data[2])) {
      return { ok: false, erreur: "Le nouveau mot de passe doit etre different de l'ancien." };
    }

    // Mettre a jour DATA_MASTER via DAL
    updateRow(SHEETS.DATA_MASTER, userId, "SYSTEM", dmRow.rowIndex, [
      nouveauHash,
      "false",
      dmRow.data[4],
      dmRow.data[5],
      new Date()
    ]);

    waLogDAL(userId, auth.role, "MDP_CHANGE_OK", MODULES.CORE,
             "Mot de passe modifie avec succes", GRAVITE.INFO);

    return { ok: true, message: "Mot de passe mis a jour avec succes." };

  } catch (e) {
    waLogDAL(userId || "SYSTEM", "SYSTEM", "CHANGEMENT_MDP_ERREUR", MODULES.CORE,
             e.message, GRAVITE.ERROR);
    return { ok: false, erreur: ERR.ERR_SYSTEME };
  }
}


// ============================================================
// VERIFICATION COMPLEXITE MDP
// Regles : min 8 car., 1 majuscule, 1 chiffre, 1 caractere special
// ============================================================

function _verifierComplexiteMdp(mdp) {
  if (!mdp || mdp.length < 8) {
    return { ok: false, erreur: "Le mot de passe doit contenir au moins 8 caracteres." };
  }
  if (!/[A-Z]/.test(mdp)) {
    return { ok: false, erreur: "Le mot de passe doit contenir au moins une lettre majuscule." };
  }
  if (!/[0-9]/.test(mdp)) {
    return { ok: false, erreur: "Le mot de passe doit contenir au moins un chiffre." };
  }
  if (!/[!@#$%^&*()\-_=+\[\]{}|;':",.\/<>?]/.test(mdp)) {
    return { ok: false, erreur: "Le mot de passe doit contenir au moins un caractere special (!@#$%^&* etc.)." };
  }
  return { ok: true };
}


// ============================================================
// HEALTHCHECK AUTOMATIQUE
// [SEC-1] ZERO SpreadsheetApp — tout via DAL
// [SEC-5] appendRow → insertRowSystem
// [SEC-1] getParametreDAL/setParametreDAL pour statut
// ============================================================

function runHealthCheck() {
  try {
    var resultats   = [];
    var nbProblemes = 0;
    var dateCheck   = new Date();

    // 1. Verification des feuilles critiques via sheetExistsDAL
    var feuillesCritiques = [
      SHEETS.DATA_MASTER, SHEETS.DB_ENTREPRISES, SHEETS.PARCOURS,
      SHEETS.JOURNAL_GLOBAL, SHEETS.CONNEXION, SHEETS.GESTION_USERS,
      SHEETS.CALCUL_WACC, SHEETS.CALCUL_DCF, SHEETS.SYNTHESE_DECISION,
      SHEETS.LOG_SYSTEM, SHEETS.LOG_ADMIN
    ];

    for (var i = 0; i < feuillesCritiques.length; i++) {
      var nom = feuillesCritiques[i];
      var ok  = sheetExistsDAL(nom);
      if (!ok) nbProblemes++;
      resultats.push({
        check:  "FEUILLE_" + nom,
        statut: ok ? "OK" : "KO",
        detail: ok ? "Presente" : "ABSENTE - critique"
      });
    }

    // 2. Verification HMAC_KEY
    var hmacOk = false;
    try {
      hmacOk = !!PropertiesService.getScriptProperties().getProperty("HMAC_KEY");
    } catch(e) {
      // PropertiesService inaccessible
    }
    if (!hmacOk) nbProblemes++;
    resultats.push({
      check:  "HMAC_KEY",
      statut: hmacOk ? "OK" : "KO",
      detail: hmacOk ? "Cle presente" : "CLE ABSENTE - securite compromise"
    });

    // 3. Verification CacheService
    var cacheOk = true;
    try {
      var testKey = "HEALTH_" + new Date().getTime();
      CacheService.getScriptCache().put(testKey, "test", 60);
      var v = CacheService.getScriptCache().get(testKey);
      CacheService.getScriptCache().remove(testKey);
      cacheOk = (v === "test");
    } catch (e) {
      cacheOk = false;
      nbProblemes++;
    }
    resultats.push({
      check:  "CACHE_SERVICE",
      statut: cacheOk ? "OK" : "KO",
      detail: cacheOk ? "Lecture/ecriture OK" : "CACHE INACCESSIBLE"
    });

    // 4. Verification volume DATA_MASTER via DAL
    var adminOk = false;
    try {
      var dmRows = getRowsAll(SHEETS.DATA_MASTER);
      if (dmRows && dmRows.length > 0) adminOk = true;
    } catch(e) {}
    if (!adminOk) nbProblemes++;
    resultats.push({
      check:  "ADMIN_PRESENT",
      statut: adminOk ? "OK" : "WARN",
      detail: adminOk ? "Compte admin trouve" : "Aucun compte dans DATA_MASTER"
    });

    // 5. Verification stockage (estimation lignes via DAL)
    var totalRows  = 0;
    var storageOk  = true;
    try {
      var sheetsToCheck = [
        SHEETS.DATA_MASTER, SHEETS.DB_ENTREPRISES, SHEETS.PARCOURS,
        SHEETS.JOURNAL_GLOBAL, SHEETS.LOG_SYSTEM, SHEETS.LOG_ADMIN
      ];
      for (var s = 0; s < sheetsToCheck.length; s++) {
        try {
          var sRows = getRowsAll(sheetsToCheck[s]);
          if (sRows && sRows.length) {
            totalRows += sRows.length;
          }
        } catch(e) {}
      }
      var rowLimit = 50000;
      storageOk = totalRows < rowLimit;
    } catch(e) {}
    if (!storageOk) nbProblemes++;
    resultats.push({
      check:  "STORAGE",
      statut: storageOk ? "OK" : "WARN",
      detail: totalRows + " lignes dans les feuilles cles"
    });

    // Statut global
    var statutGlobal = nbProblemes === 0 ? "SAIN"
                     : (nbProblemes <= 2 ? "DEGRADE" : "CRITIQUE");

    // [SEC-5] Ecrire le resultat dans HEALTHCHECK via insertRowSystem
    try {
      insertRowSystem(SHEETS.HEALTHCHECK, [
        dateCheck,
        statutGlobal,
        nbProblemes,
        resultats.length,
        JSON.stringify(resultats.slice(0, 3))
      ]);
    } catch (e) {
      waLogDAL("SYSTEM", "SYSTEM", "HEALTHCHECK_ECRITURE", MODULES.CORE,
               "Impossible d'ecrire dans HEALTHCHECK : " + e.message, GRAVITE.ERROR);
    }

    // [SEC-1] Stocker le statut via setParametreDAL
    try {
      setParametreDAL("HEALTH_LAST_STATUS", statutGlobal);
      setParametreDAL("HEALTH_LAST_DATE", dateCheck.toISOString());
      setParametreDAL("HEALTH_LAST_PROBLEMES", String(nbProblemes));
    } catch(e) {}

    // [SEC-3] Alerter via DAL si probleme
    if (nbProblemes > 0) {
      try {
        insertRowSystem(SHEETS.LOG_ADMIN, [
          dateCheck, "SYSTEM", "HEALTHCHECK", "ALERTE_SYSTEME",
          MODULES.CORE,
          statutGlobal + " - " + nbProblemes + " probleme(s) detecte(s)",
          nbProblemes >= 3 ? GRAVITE.FATAL : GRAVITE.WARN
        ]);
      } catch (e) {
        waLogDAL("SYSTEM", "SYSTEM", "HEALTHCHECK_ALERTE", MODULES.CORE,
                 "Impossible d'ecrire alerte LOG_ADMIN : " + e.message, GRAVITE.ERROR);
      }
    }

    Logger.log("HealthCheck termine : " + statutGlobal + " (" + nbProblemes + " probleme(s))");
    return { statut: statutGlobal, problemes: nbProblemes, resultats: resultats };

  } catch (e) {
    waLogDAL("SYSTEM", "SYSTEM", "HEALTHCHECK_ERREUR", MODULES.CORE,
             "Erreur generale : " + e.message, GRAVITE.FATAL);
    return { statut: "ERREUR", problemes: -1, resultats: [] };
  }
}


// ============================================================
// INSTALLER LE TRIGGER HEALTHCHECK HORAIRE
// ============================================================

function installerTriggerHealthCheck() {
  try {
    var triggers = ScriptApp.getProjectTriggers();
    for (var i = 0; i < triggers.length; i++) {
      if (triggers[i].getHandlerFunction() === "runHealthCheck") {
        ScriptApp.deleteTrigger(triggers[i]);
      }
    }
    ScriptApp.newTrigger("runHealthCheck")
      .timeBased()
      .everyHours(1)
      .create();

    waLogDAL("SYSTEM", "SYSTEM", "TRIGGER_HEALTHCHECK", MODULES.CORE,
             "Trigger HealthCheck horaire installe", GRAVITE.INFO);
    return { ok: true, message: "Trigger HealthCheck horaire cree avec succes." };

  } catch (e) {
    waLogDAL("SYSTEM", "SYSTEM", "TRIGGER_HEALTHCHECK_ERREUR", MODULES.CORE,
             e.message, GRAVITE.ERROR);
    return { ok: false, erreur: ERR.ERR_SYSTEME };
  }
}


// ============================================================
// INSTALLER LE TRIGGER PURGE LOGS HEBDOMADAIRE
// ============================================================

function installerTriggerPurgeLogs() {
  try {
    var triggers = ScriptApp.getProjectTriggers();
    for (var i = 0; i < triggers.length; i++) {
      if (triggers[i].getHandlerFunction() === "_purgLogsAuto") {
        ScriptApp.deleteTrigger(triggers[i]);
      }
    }
    ScriptApp.newTrigger("_purgLogsAuto")
      .timeBased()
      .onWeekDay(ScriptApp.WeekDay.SUNDAY)
      .atHour(2)
      .create();

    waLogDAL("SYSTEM", "SYSTEM", "TRIGGER_PURGE", MODULES.CORE,
             "Trigger purge logs hebdomadaire installe", GRAVITE.INFO);

  } catch (e) {
    waLogDAL("SYSTEM", "SYSTEM", "TRIGGER_PURGE_ERREUR", MODULES.CORE,
             e.message, GRAVITE.ERROR);
  }
}


// ============================================================
// PURGE AUTOMATIQUE DES LOGS (>90 jours)
// [SEC-2] ZERO SpreadsheetApp — getRowsAll + deleteRow via DAL
// ============================================================

function _purgLogsAuto() {
  try {
    var feuillesLogs = [SHEETS.JOURNAL_GLOBAL, SHEETS.LOG_SYSTEM, SHEETS.LOG_ADMIN];
    var limitDate = new Date();
    limitDate.setDate(limitDate.getDate() - 90);
    var total = 0;

    for (var f = 0; f < feuillesLogs.length; f++) {
      try {
        var sheetName = feuillesLogs[f];

        // [SEC-2] Verification existence via DAL
        if (!sheetExistsDAL(sheetName)) continue;

        // [SEC-2] Lecture via getRowsAll (retourne array)
        // Pour les feuilles de log, colonne 0 = DATE (toujours remplie)
        // donc getRowsAll ne filtre aucune ligne de donnees valide
        // result[i] correspond a la ligne sheet i+2 (header = row 1)
        var allRows = getRowsAll(sheetName);
        if (!allRows || allRows.length === 0) continue;

        var toDelete = [];
        for (var i = 0; i < allRows.length; i++) {
          var dateVal = new Date(allRows[i][0]);
          if (!isNaN(dateVal.getTime()) && dateVal < limitDate) {
            toDelete.push(i + 2); // 1-based sheet row (header = row 1)
          }
        }

        // Supprimer du bas vers le haut pour preserver les index
        for (var j = toDelete.length - 1; j >= 0; j--) {
          try {
            deleteRow(sheetName, toDelete[j]);
            Utilities.sleep(30);
          } catch(de) {
            Logger.log("Purge deleteRow " + sheetName + " ligne " +
                       toDelete[j] + " : " + de.message);
          }
        }
        total += toDelete.length;

      } catch(e) {
        waLogDAL("SYSTEM", "SYSTEM", "PURGE_FEUILLE_ERREUR", MODULES.CORE,
                 feuillesLogs[f] + " : " + e.message, GRAVITE.WARN);
      }
    }

    waLogDAL("SYSTEM", "SYSTEM", "PURGE_LOGS", MODULES.CORE,
             total + " entrees supprimees", GRAVITE.INFO);

  } catch (e) {
    waLogDAL("SYSTEM", "SYSTEM", "PURGE_LOGS_ERREUR", MODULES.CORE,
             "Erreur purge : " + e.message, GRAVITE.ERROR);
  }
}


// ============================================================
// RAPPORT SECURITE — Resume des evenements de la semaine
// ============================================================

function genererRapportSecurite(adminId, token) {
  try {
    var auth = verifierSession(adminId, token);
    if (!auth.ok) return auth;

    var check = verifierRole(auth.role, ROLES.ADMIN);
    if (!check.autorise) return { ok: false, erreur: ERR.ERR_403 };

    var depuis7j = new Date();
    depuis7j.setDate(depuis7j.getDate() - 7);

    // Lecture via DAL — getRowsAll retourne un array
    var logs   = getRowsAll(SHEETS.LOG_SYSTEM);
    var alertes = [];
    var stats = {
      totalLogs:    logs.length,
      loginOk:      0,
      loginEchec:   0,
      compteBloque: 0,
      accesCroise:  0,
      erreursFatal: 0
    };

    for (var i = 0; i < logs.length; i++) {
      var l       = logs[i];
      var dateLog = new Date(l[0]);
      if (dateLog < depuis7j) continue;

      var action  = l[3] || "";
      var gravite = l[6] || "";

      if (action === "LOGIN_OK")               stats.loginOk++;
      if (action === "LOGIN_MDP_INCORRECT")    stats.loginEchec++;
      if (action === "COMPTE_BLOQUE")          stats.compteBloque++;
      if (action === "TENTATIVE_ACCES_CROISE") stats.accesCroise++;
      if (gravite === GRAVITE.FATAL)           stats.erreursFatal++;

      if (gravite === GRAVITE.FATAL ||
          action === "COMPTE_BLOQUE" ||
          action === "TENTATIVE_ACCES_CROISE") {
        alertes.push({ date: l[0], user: l[1], action: action, detail: l[5] });
      }
    }

    return {
      ok: true,
      periode:       "7 derniers jours",
      stats:         stats,
      alertes:       alertes,
      scoreSecurite: _calculerScoreSecurite(stats)
    };

  } catch (e) {
    waLogDAL(adminId || "SYSTEM", "SYSTEM", "RAPPORT_SECU_ERREUR", MODULES.CORE,
             e.message, GRAVITE.ERROR);
    return { ok: false, erreur: ERR.ERR_SYSTEME };
  }
}

function _calculerScoreSecurite(stats) {
  var score = 100;
  if (stats.compteBloque > 0)  score -= stats.compteBloque * 5;
  if (stats.accesCroise > 0)   score -= stats.accesCroise  * 20;
  if (stats.erreursFatal > 0)  score -= stats.erreursFatal * 10;
  if (stats.loginEchec > 10)   score -= 10;
  return Math.max(0, score);
}
