// ============================================================
// CORE.gs — MIA·PEV V5.1 — CORRIGÉ
// Sécurité, sessions HMAC-SHA256, logs centralisés
//
// CORRECTIONS APPLIQUÉES V5.1 :
//   [V5.1-C1] _findUserInDataMaster() — SUPPRIMÉ SpreadsheetApp direct
//             → Remplacé par getRowsAll(SHEETS.DATA_MASTER) via DAL
//             → Conformité P10 : seul DAL.gs appelle SpreadsheetApp
//   [V5.1-C2] _waLogSafe() → DÉLÈGUE à waLogDAL()
//             → waLogDAL gère JOURNAL_GLOBAL + LOG_SYSTEM + LOG_ADMIN
//             → Plus d'appel direct à insertRowSystem() depuis CORE
//   [V5.1-C3] verifierIsolationUser() — ajout try/catch + waLogDAL
//   [V5.1-C4] login() — protection timing attack :
//             comparaison hash en temps constant via _constantTimeEqual
//   [V5.1-C5] verifierSession() — validation stricte du format token
//             + protection timing attack sur comparaison token
//   [V5.1-C6] _sha256() — charset UTF_8 déjà présent, vérifié
//   [V5.1-C7] _genererToken() — revu : entropie suffisante,
//             HMAC-SHA256 sur userId + timestamp + random
//   [V5.1-C8] Input sanitization — sanitizeText() appelé quand dispo
//   [V5.1-C9] doGet() / include() — try/catch avec waLogDAL
//   [V5.1-C10] Header comment listant toutes les corrections
// ============================================================


// ============================================================
// POINT D'ENTRÉE WEB APP
// ============================================================

function doGet(e) {
  try {
    _assertHmacKey();
    return HtmlService.createTemplateFromFile('App')
        .evaluate()
        .setTitle(SYS.NOM_APP)
        .addMetaTag('viewport', 'width=device-width, initial-scale=1')
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  } catch(err) {
    // [C5] Page d'erreur claire si HMAC absente
    var html = '<html><body style="font-family:Arial;padding:40px;">'
      + '<h2 style="color:#C62828;">MIA\u00B7PEV \u2014 Erreur de configuration</h2>'
      + '<p>La cl\u00e9 de s\u00e9curit\u00e9 HMAC_KEY n\'est pas configur\u00e9e.</p>'
      + '<p>Dans Apps Script : <strong>Projet \u2192 Propri\u00e9t\u00e9s \u2192 Script properties</strong></p>'
      + '<p>Ajoutez : <code>HMAC_KEY</code> avec une valeur secr\u00e8te longue.</p>'
      + '<hr><p style="color:#78909C;font-size:12px;">Erreur : ' + _escapeHtmlBasic(err.message) + '</p>'
      + '</body></html>';
    try {
      waLogDAL("SYSTEM", "SYSTEM", "DOGET_ERREUR", MODULES.CORE,
               err.message, GRAVITE.FATAL);
    } catch(logErr) {
      Logger.log("doGet waLogDAL fallback : " + logErr.message);
    }
    return HtmlService.createHtmlOutput(html).setTitle('MIA\u00B7PEV \u2014 Erreur');
  }
}


// ============================================================
// INCLUDE — Assemblage des composants HTML côté serveur
// ============================================================

function include(filename) {
  try {
    return HtmlService.createHtmlOutputFromFile(filename).getContent();
  } catch(e) {
    Logger.log("include() erreur pour '" + filename + "' : " + e.message);
    try {
      waLogDAL("SYSTEM", "SYSTEM", "INCLUDE_ERREUR", MODULES.CORE,
               filename + " : " + e.message, GRAVITE.WARN);
    } catch(logErr) {
      Logger.log("include waLogDAL fallback : " + logErr.message);
    }
    return '<!-- Fichier ' + _escapeHtmlBasic(filename) + ' introuvable -->';
  }
}


// ============================================================
// LOGIN — Authentification utilisateur
// [V5.1-C4] Protection timing attack sur comparaison hash
// [V5.1-C8] Input sanitization via sanitizeText()
// ============================================================

function login(userId, motDePasse) {
  try {
    _assertHmacKey();

    if (!userId || !motDePasse) {
      return { ok: false, erreur: ERR.ERR_CHAMP_OBLIGATOIRE };
    }

    // [V5.1-C8] Sanitization du userId
    if (typeof sanitizeText === 'function') {
      userId = sanitizeText(String(userId).trim());
    } else {
      userId = String(userId).trim();
    }

    // Récupérer la ligne utilisateur dans DATA_MASTER via DAL
    // DATA_MASTER : USER_ID(0) | CODE(1=SYSTEM) | PASSWORD_HASH(2) |
    //               PREMIER_LOGIN(3) | STATUT(4) | ROLE(5) | DATE_MAJ(6)
    var userRow = findRowSystem(SHEETS.DATA_MASTER, userId, "SYSTEM");

    if (!userRow || !userRow.found) {
      // Chercher aussi sans filtrer col1 (au cas où col1 n'est pas SYSTEM)
      userRow = _findUserInDataMaster(userId);
    }

    if (!userRow || !userRow.found) {
      // [V5.1-C4] Délai artificiel pour atténuer le timing leak
      _fakeHashCompare();
      Logger.log("login() : utilisateur introuvable \u2014 " + userId);
      return { ok: false, erreur: ERR.ERR_SESSION_INVALIDE };
    }

    var data              = userRow.data;
    var passwordHashStock = String(data[2] || "").trim();
    var premierLogin      = data[3];
    var statut            = String(data[4] || "").trim();
    var role              = String(data[5] || ROLES.USER).trim();

    // Vérifier que le compte est actif
    if (statut === STATUTS_USER.SUSPENDU || statut === STATUTS_USER.INACTIF) {
      _fakeHashCompare();
      return { ok: false, erreur: ERR.ERR_403 };
    }

    // Vérifier que le hash n'est pas vide
    if (!passwordHashStock) {
      Logger.log("login() : PASSWORD_HASH vide pour " + userId);
      return { ok: false, erreur: ERR.ERR_NO_HASH };
    }

    // Calculer le hash du mot de passe fourni
    var hashFourni = _sha256(motDePasse);

    // [V5.1-C4] Comparaison en temps constant pour prévenir les timing attacks
    if (!_constantTimeEqual(hashFourni, passwordHashStock)) {
      waLogDAL(userId, role, "LOGIN_ECHEC", MODULES.CORE,
               "Mot de passe incorrect", GRAVITE.WARN);
      return { ok: false, erreur: ERR.ERR_SESSION_INVALIDE };
    }

    // Générer le token HMAC
    var token = _genererToken(userId);

    // Stocker en CacheService (TTL = 30 min)
    var cache = CacheService.getScriptCache();
    cache.put("SESS_" + userId, token, SYS.TTL_SESSION_MINUTES * 60);

    waLogDAL(userId, role, "LOGIN_OK", MODULES.CORE,
             "Connexion r\u00e9ussie", GRAVITE.INFO);

    return {
      ok: true,
      session: {
        userId:       userId,
        token:        token,
        role:         role,
        premierLogin: (premierLogin === "true" || premierLogin === true)
      }
    };

  } catch (e) {
    Logger.log("login() erreur : " + e.message);
    try {
      waLogDAL(userId || "INCONNU", "SYSTEM", "LOGIN_ERREUR", MODULES.CORE,
               e.message, GRAVITE.ERROR);
    } catch(logErr) {
      Logger.log("login waLogDAL fallback : " + logErr.message);
    }
    return { ok: false, erreur: ERR.ERR_SYSTEME };
  }
}


// ============================================================
// LOGOUT — Invalidation de session
// ============================================================

function logout(userId, token) {
  try {
    // Invalider le cache de session
    CacheService.getScriptCache().remove("SESS_" + userId);
    waLogDAL(userId || "SYSTEM", "USER", "LOGOUT", MODULES.CORE,
             "D\u00e9connexion", GRAVITE.INFO);
    return { ok: true };
  } catch (e) {
    Logger.log("logout() erreur : " + e.message);
    try {
      waLogDAL(userId || "SYSTEM", "SYSTEM", "LOGOUT_ERREUR", MODULES.CORE,
               e.message, GRAVITE.WARN);
    } catch(logErr) {
      Logger.log("logout waLogDAL fallback : " + logErr.message);
    }
    return { ok: true }; // Toujours OK côté client
  }
}


// ============================================================
// VÉRIFICATION DE SESSION
// [V5.1-C5] Validation stricte du token + protection timing attack
// ============================================================

function verifierSession(userId, token) {
  try {
    if (!userId || !token) {
      return { ok: false, erreur: ERR.ERR_SESSION_INVALIDE };
    }

    // [V5.1-C5] Validation du format token : hex lowercase, 64 chars (SHA-256 HMAC)
    var sanitizedToken = String(token).trim();
    if (!/^[a-f0-9]{64}$/.test(sanitizedToken)) {
      return { ok: false, erreur: ERR.ERR_SESSION_INVALIDE };
    }

    var cache       = CacheService.getScriptCache();
    var cachedToken = cache.get("SESS_" + userId);

    // [V5.1-C5] Comparaison en temps constant pour prévenir les timing attacks
    if (!cachedToken || !_constantTimeEqual(sanitizedToken, String(cachedToken))) {
      return { ok: false, erreur: ERR.ERR_SESSION_INVALIDE };
    }

    // [C1] Renouveler le TTL à chaque vérification (sliding expiration)
    cache.put("SESS_" + userId, cachedToken, SYS.TTL_SESSION_MINUTES * 60);

    // Récupérer le rôle depuis DATA_MASTER via DAL
    var role = _getRoleFromDataMaster(userId);

    return { ok: true, role: role };

  } catch (e) {
    Logger.log("verifierSession() erreur : " + e.message);
    try {
      waLogDAL(userId || "INCONNU", "SYSTEM", "SESSION_ERREUR", MODULES.CORE,
               e.message, GRAVITE.ERROR);
    } catch(logErr) {
      Logger.log("verifierSession waLogDAL fallback : " + logErr.message);
    }
    return { ok: false, erreur: ERR.ERR_SYSTEME };
  }
}


// ============================================================
// VÉRIFICATION ISOLATION USER
// [V5.1-C3] Ajout try/catch + waLogDAL
// ============================================================

function verifierIsolationUser(sessionUserId, targetUserId) {
  try {
    if (!sessionUserId || !targetUserId) {
      return { ok: false, erreur: ERR.ERR_SESSION_INVALIDE };
    }

    // [V5.1-C8] Sanitization
    var sUser = (typeof sanitizeText === 'function')
      ? sanitizeText(String(sessionUserId).trim())
      : String(sessionUserId).trim();
    var tUser = (typeof sanitizeText === 'function')
      ? sanitizeText(String(targetUserId).trim())
      : String(targetUserId).trim();

    if (sUser !== tUser) {
      waLogDAL(
        sUser, "SYSTEM",
        "TENTATIVE_ACCES_CROISE", MODULES.CORE,
        "Tentative acc\u00e8s user: " + tUser,
        GRAVITE.FATAL
      );
      return { ok: false, erreur: ERR.ERR_403 };
    }
    return { ok: true };

  } catch (e) {
    Logger.log("verifierIsolationUser() erreur : " + e.message);
    try {
      waLogDAL(sessionUserId || "INCONNU", "SYSTEM", "ISOLATION_ERREUR",
               MODULES.CORE, e.message, GRAVITE.ERROR);
    } catch(logErr) {
      Logger.log("verifierIsolationUser waLogDAL fallback : " + logErr.message);
    }
    return { ok: false, erreur: ERR.ERR_SYSTEME };
  }
}


// ============================================================
// LOG CENTRALISÉ
// [V5.1-C2] Délègue à waLogDAL — plus d'appel direct à insertRowSystem
// waLogDAL gère : JOURNAL_GLOBAL (+ LOG_SYSTEM si ERROR/FATAL + LOG_ADMIN si module ADMIN)
// ============================================================

function waLog(userId, role, action, module, commentaire, gravite) {
  try {
    waLogDAL(userId, role, action, module, commentaire, gravite);
  } catch (e) {
    // Ne JAMAIS faire crasher l'appelant à cause d'un log
    Logger.log("[LOG FALLBACK] " + (gravite || "INFO") + " | " + (action || "") +
               " | " + (userId || "") + " | " + (commentaire || ""));
  }
}


// ============================================================
// HELPERS PRIVÉS
// ============================================================

// [V5.1-C1] Récupérer le rôle via DAL — sans SpreadsheetApp
function _getRoleFromDataMaster(userId) {
  try {
    var userRow = findRowSystem(SHEETS.DATA_MASTER, userId, "SYSTEM");
    if (userRow && userRow.found && userRow.data && userRow.data[5]) {
      return String(userRow.data[5]).trim();
    }
    // Chercher sans filtrer col1
    var userRow2 = _findUserInDataMaster(userId);
    if (userRow2 && userRow2.found && userRow2.data && userRow2.data[5]) {
      return String(userRow2.data[5]).trim();
    }
    return ROLES.USER;
  } catch(e) {
    Logger.log("_getRoleFromDataMaster erreur : " + e.message);
    return ROLES.USER;
  }
}

// [V5.1-C1] Recherche un utilisateur dans DATA_MASTER via DAL
// AVANT : utilisait SpreadsheetApp.getActiveSpreadsheet() directement
// MAINTENANT : utilise getRowsAll(SHEETS.DATA_MASTER) via DAL
// Conformité P10 : seul DAL.gs appelle SpreadsheetApp
function _findUserInDataMaster(userId) {
  try {
    if (!userId) return { found: false, rowIndex: -1, data: [] };

    var sanitizedUserId = (typeof sanitizeText === 'function')
      ? sanitizeText(String(userId).trim())
      : String(userId).trim();

    // [V5.1-C1] Lecture via DAL — plus de SpreadsheetApp direct
    var allRows = getRowsAll(SHEETS.DATA_MASTER);
    if (!allRows || allRows.length === 0) {
      return { found: false, rowIndex: -1, data: [] };
    }

    for (var i = 0; i < allRows.length; i++) {
      if (String(allRows[i][0] || "").trim() === sanitizedUserId) {
        return { found: true, rowIndex: i + 2, data: allRows[i] };
      }
    }
    return { found: false, rowIndex: -1, data: [] };
  } catch(e) {
    Logger.log("_findUserInDataMaster erreur : " + e.message);
    return { found: false, rowIndex: -1, data: [] };
  }
}

// Vérification HMAC_KEY
function _assertHmacKey() {
  var key = PropertiesService.getScriptProperties().getProperty('HMAC_KEY');
  if (!key) throw new Error(ERR.ERR_HMAC_ABSENT);
  return key;
}

// [V5.1-C7] Génération token HMAC-SHA256
// Entropie : userId + timestamp ms + Math.random() + HMAC key
function _genererToken(userId) {
  var key  = _assertHmacKey();
  var data = userId + "_" + new Date().getTime() + "_" + Math.random();
  var raw  = Utilities.computeHmacSha256Signature(data, key);
  return raw.map(function(b) {
    return ("0" + (b < 0 ? b + 256 : b).toString(16)).slice(-2);
  }).join("");
}

// [V5.1-C6] Hash SHA256 avec charset UTF_8
function _sha256(texte) {
  var raw = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    texte,
    Utilities.Charset.UTF_8
  );
  return raw.map(function(b) {
    return ("0" + (b < 0 ? b + 256 : b).toString(16)).slice(-2);
  }).join("");
}

// [V5.1-C4] Comparaison en temps constant — prévient les timing attacks
// Compare deux chaînes hex caractère par caractère, toujours en O(n)
function _constantTimeEqual(a, b) {
  if (!a || !b) return false;
  a = String(a);
  b = String(b);
  if (a.length !== b.length) return false;
  var result = 0;
  for (var i = 0; i < a.length; i++) {
    result |= a.charCodeAt(i) ^ b.charCodeAt(i);
  }
  return result === 0;
}

// [V5.1-C4] Simule une comparaison de hash pour atténuer les timing leaks
// quand l'utilisateur n'existe pas ou le compte est inactif
function _fakeHashCompare() {
  try {
    _sha256("__FAKE_COMPARE__" + new Date().getTime());
  } catch(e) {
    // Silencieux — ne jamais crasher
  }
}

// [V5.1-C8] Échappement HTML basique (fallback si sanitizeHtml indisponible)
function _escapeHtmlBasic(str) {
  if (!str) return "";
  return String(str)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}
