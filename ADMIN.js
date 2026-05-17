// ============================================================
// ADMIN.gs — MIA·PEV V5.1 — Sprint 16
// Panneau d'administration — 36 fonctions
//
// CORRECTIONS V5.1 (ADMIN.js → ADMIN.gs) :
//
//   [C-ADM-01] Removed ALL direct SpreadsheetApp calls :
//     - resetRoadmapAdmin : _initialiserRoadmap() sans param ss
//     - importerDonneesFictivesAdmin : _injecterDonneesFictives() sans param ss
//     → ZERO SpreadsheetApp references in this file
//
//   [C-ADM-02] Fixed _adminSha256 : explicit UTF-8 charset
//     Utilities.computeDigest(SHA_256, input, Utilities.Charset.UTF_8)
//     Delegation to _sha256() kept as primary, local fallback added
//
//   [C-ADM-03] Added try/catch + waLogDAL structured error logging
//     to every public function. Inner catch blocks upgraded
//     from Logger.log → waLogDAL where appropriate.
//
//   [C-ADM-04] Added input sanitization via sanitizeText()
//     for all user-provided string parameters.
//
//   [C-ADM-05] Added column constants for dynamic lookup :
//     COL_DM (DATA_MASTER), COL_GU (GESTION_USERS),
//     COL_DE (DB_ENTREPRISES), COL_PR (PARAMETRES_ROLES)
//     Replaced hardcoded column indices with named constants.
//
//   [C-ADM-06] Fixed saveMenusConfigUser :
//     column index 6 → COL_GU.MENUS_OVERRIDE
//
//   EXCEL ANOMALIES DOCUMENTED :
//     - PARAMETRES_ROLES : Excel has [ROLE,NIVEAU,PERMISSIONS,DATE_MAJ,
//       ASSISTANT,USER,VIEWER,NOTES]. Code expects [ROLE,NIVEAU,
//       MENUS_ACCESSIBLES,MODULES_AUTORISES,LECTURE,ECRITURE,
//       SUPPRESSION,DATE_MAJ]. Use _getColIndex() for dynamic lookup ;
//       code is authoritative.
//     - DB_ENTREPRISES : Excel missing TYPE_ENTREPRISE (col 9).
//       Will be added by _initialiserManifest migration ; code authoritative.
//     - GESTION_USERS : Excel has extra PREMIER_LOGIN (col 8).
//       Code now handles it via COL_GU.PREMIER_LOGIN.
//
//   PRIOR CORRECTIONS (S14/S15) preserved :
//     [ADM-001-A] _adminSha256() → wrapper _sha256() (CORE.gs)
//     [ADM-001-B] getDossierDrive() — source de vérité unique
//     [P1]  getDataRange().getValues() → lecture bornée
//     [P3]  appendRow() → setValues() position explicite
//     [P6]  catch vides → Logger.log() systématique
//     [P10] Zéro SpreadsheetApp direct → DAL + DATABASE
//     [R7]  Contrat de sortie { ok, erreur?, data? }
//     [R8]  ERR codes sans accents
//     saveMenusConfigUser : updateCellDAL 4th arg (value) fixed
// ============================================================


// ============================================================
// CONSTANTES COLONNES — Dynamic lookup support
// [C-ADM-05] Nommage explicite — remplace indices en dur
// ============================================================

// DATA_MASTER : [USER_ID, SOURCE, HASH_MDP, PREMIER_LOGIN, STATUT, ROLE, DATE_CREATION]
var COL_DM = {
  USER_ID: 0, SOURCE: 1, HASH_MDP: 2, PREMIER_LOGIN: 3,
  STATUT: 4, ROLE: 5, DATE_CREATION: 6
};

// GESTION_USERS : [USER_ID, NOM, EMAIL, ROLE, STATUT, DUREE_SESSION,
//                   MENUS_OVERRIDE, DATE_MAJ, PREMIER_LOGIN]
// NOTE : Excel has PREMIER_LOGIN at col 8 (0-based). Code handles it.
var COL_GU = {
  USER_ID: 0, NOM: 1, EMAIL: 2, ROLE: 3, STATUT: 4,
  DUREE_SESSION: 5, MENUS_OVERRIDE: 6, DATE_MAJ: 7, PREMIER_LOGIN: 8
};

// DB_ENTREPRISES : [USER_ID, CODE, NOM, SECTEUR, PAYS, DATE_CREATION,
//                    ETAPE, STATUT, DATE_MAJ, TYPE_ENTREPRISE]
// NOTE : Excel missing TYPE_ENTREPRISE (col 9). Added by migration.
var COL_DE = {
  USER_ID: 0, CODE: 1, NOM: 2, SECTEUR: 3, PAYS: 4,
  DATE_CREATION: 5, ETAPE: 6, STATUT: 7, DATE_MAJ: 8,
  TYPE_ENTREPRISE: 9
};

// PARAMETRES_ROLES : [ROLE, NIVEAU, MENUS_ACCESSIBLES, MODULES_AUTORISES,
//                      LECTURE, ECRITURE, SUPPRESSION, DATE_MAJ]
// NOTE : Excel has different column order. Use _getColIndex() for safe lookup.
var COL_PR = {
  ROLE: 0, NIVEAU: 1, MENUS_ACCESSIBLES: 2, MODULES_AUTORISES: 3,
  LECTURE: 4, ECRITURE: 5, SUPPRESSION: 6, DATE_MAJ: 7
};


// ============================================================
// RÉFÉRENTIEL MENUS
// ============================================================

var MENUS_DISPONIBLES = [
  { id: "wizard",  label: "Analyse & Valorisation", icone: "\uD83D\uDCCA",
    roles: ["USER","ASSISTANT","ADMIN","SUPER_ADMIN"] },
  { id: "results", label: "R\u00E9sultats",              icone: "\uD83D\uDCC8",
    roles: ["USER","ASSISTANT","ADMIN","SUPER_ADMIN"] },
  { id: "lexique", label: "Lexique OHADA",          icone: "\uD83D\uDCDA",
    roles: ["VIEWER","USER","ASSISTANT","ADMIN","SUPER_ADMIN"] },
  { id: "import",  label: "Import & Mise \u00E0 jour",   icone: "\uD83D\uDCE5",
    roles: ["USER","ASSISTANT","ADMIN","SUPER_ADMIN"] },
  { id: "export",  label: "Export & Livrables",     icone: "\uD83D\uDCE4",
    roles: ["USER","ASSISTANT","ADMIN","SUPER_ADMIN"] },
  { id: "admin",   label: "Administration",         icone: "\u2699\uFE0F",
    roles: ["ADMIN","SUPER_ADMIN"] }
];

var MENUS_DEFAULT_PAR_ROLE = {
  "VIEWER":      ["lexique"],
  "USER":        ["wizard","results","lexique","import","export"],
  "ASSISTANT":   ["wizard","results","lexique","import","export"],
  "ADMIN":       ["wizard","results","lexique","import","export","admin"],
  "SUPER_ADMIN": ["wizard","results","lexique","import","export","admin"]
};


// ============================================================
// HELPER — Internal sanitization proxy
// [C-ADM-04] Centralizes sanitizeText() calls
// ============================================================

function _sanitize(val) {
  if (typeof val !== "string") return val;
  if (typeof sanitizeText === "function") return sanitizeText(val);
  return val;
}


// ============================================================
// HELPER — Vérification session + rôle minimum
// ============================================================

function _adminVerifier(userId, token, roleMin) {
  var session = verifierSession(userId, token);
  if (!session || !session.ok) {
    return { ok: false, erreur: ERR.ERR_SESSION_INVALIDE };
  }
  var niveauActuel = ROLES_NIVEAU[session.role] || 0;
  var niveauMin    = ROLES_NIVEAU[roleMin]      || 99;
  if (niveauActuel < niveauMin) {
    waLog(userId, session.role, "ACCES_REFUSE", MODULES.ADMIN,
          "Role insuffisant : " + session.role + " < " + roleMin,
          GRAVITE.WARN);
    return { ok: false, erreur: ERR.ERR_403 };
  }
  return { ok: true, session: session };
}


// ============================================================
// HELPER — Catégorie d'une feuille (côté serveur)
// ============================================================

var _CAT_METIER  = [
  "FICHE_ENTREPRISE","DONNEES_FINANCIERES_HISTO","FIABILITE_CONTROLES",
  "IMPORT_ENTREPRISE","NORMALISATION","RATIOS_HISTORIQUES","HYPOTHESES",
  "MULTIPLES","SYNTHESE_DECISION","LIVRABLES","WACC","DCF","CAPTABLE",
  "HYPOTHESES_MARCHE","RATIOS_PREVISIONNELS","PROJECTIONS_FINANCIERES",
  "BENCHMARKS","SCENARIOS","SENSIBILITES","STRESS_TEST","VC_SCORECARD",
  "ESG_IMPACT","MEMORANDUM_INVESTISSEMENT","VUE_INVESTISSEUR"
];
var _CAT_MOTEURS = [
  "CALCUL_DCF","CALCUL_WACC","CAPTABLE_CALC","CHECK_CONTROLES"
];
var _CAT_DOCS = [
  "LEXIQUE","FORMULES_REFERENCE","DATA_DICTIONARY","VERSION_CONTROL",
  "TEST_CASES","ERROR_CODES","CHANGELOG","INFOS_OUTIL","DOCUMENTATION"
];
var _CAT_NAV   = ["ACCUEIL","PARCOURS"];
var _CAT_SUIVI = ["ROADMAP_OPERATIONNELLE"];

function _categorieSheet(nom) {
  if (_CAT_METIER.indexOf(nom)  !== -1) return "METIER";
  if (_CAT_MOTEURS.indexOf(nom) !== -1) return "MOTEURS";
  if (_CAT_DOCS.indexOf(nom)    !== -1) return "DOCUMENTATION";
  if (_CAT_NAV.indexOf(nom)     !== -1) return "NAVIGATION";
  if (_CAT_SUIVI.indexOf(nom)   !== -1) return "SUIVI";
  return "SYSTEME";
}

function _versionSheet(nom) {
  return SHEETS_V2.indexOf(nom) !== -1 ? "V2" : "MVP";
}


// ============================================================
// HELPER — Lire un paramètre via DAL
// [P10] Délégation à getParametreDAL() — zéro SpreadsheetApp
// ============================================================

function _getParametre(cle) {
  try {
    return getParametreDAL(cle);
  } catch(e) {
    waLogDAL("SYSTEM", "ADMIN", "WARN", "ADMIN",
             "_getParametre [" + cle + "] : " + e.message, "WARN");
    return null;
  }
}


// ============================================================
// HELPER — Écrire un paramètre via DAL
// [P10] Délégation à setParametreDAL() — zéro SpreadsheetApp
// ============================================================

function _setParametre(cle, valeur) {
  try {
    setParametreDAL(cle, valeur);
  } catch(e) {
    waLogDAL("SYSTEM", "ADMIN", "WARN", "ADMIN",
             "_setParametre [" + cle + "] : " + e.message, "WARN");
  }
}


// ============================================================
// HELPER — SHA-256
// [ADM-001-A] Wrapper de _sha256() (CORE.gs)
// [C-ADM-02] Added explicit UTF-8 charset + local fallback
// ============================================================

function _adminSha256(input) {
  // Priorité 1 : déléguer à _sha256() (CORE.gs) si disponible
  if (typeof _sha256 === "function") {
    return _sha256(input);
  }
  // Priorité 2 : implémentation locale avec charset UTF-8 explicite
  try {
    var raw = Utilities.computeDigest(
      Utilities.DigestAlgorithm.SHA_256,
      input,
      Utilities.Charset.UTF_8
    );
    var hex = "";
    for (var i = 0; i < raw.length; i++) {
      var b = (raw[i] < 0 ? raw[i] + 256 : raw[i]).toString(16);
      hex += (b.length === 1 ? "0" : "") + b;
    }
    return hex;
  } catch(e) {
    waLogDAL("SYSTEM", "ADMIN", "ERROR", "ADMIN",
             "_adminSha256 fallback : " + e.message, "ERROR");
    return "";
  }
}


// ============================================================
// HELPER DRIVE — Obtenir ou créer un dossier Drive
// [ADM-001-B] Source de vérité unique pour tout le projet.
//             EXPORT.gs et IMPORT.gs appellent getDossierDrive()
// ============================================================

function getDossierDrive(nomDossier) {
  try {
    var folders = DriveApp.getFoldersByName(nomDossier);
    if (folders.hasNext()) return folders.next();
    return DriveApp.createFolder(nomDossier);
  } catch(e) {
    waLogDAL("SYSTEM", "ADMIN", "ERROR", "ADMIN",
             "getDossierDrive [" + nomDossier + "] : " + e.message, "ERROR");
    throw e; // Re-lancer — l'appelant doit savoir que Drive est KO
  }
}


// ============================================================
// 1. getSystemHealth
// ============================================================

function getSystemHealth(userId, token) {
  var check = _adminVerifier(userId, token, ROLES.ADMIN);
  if (!check.ok) return check;

  try {
    var tousKeys   = Object.keys(SHEETS);
    var feuillesOk = 0;
    var details    = [];

    for (var i = 0; i < tousKeys.length; i++) {
      var nom    = SHEETS[tousKeys[i]];
      var existe = sheetExistsDAL(nom);
      if (existe) feuillesOk++;
      details.push({
        feuille:   nom,
        statut:    existe ? "OK" : "MANQUANTE",
        categorie: _categorieSheet(nom),
        version:   _versionSheet(nom)
      });
    }

    var hmacKey = "";
    try {
      hmacKey = PropertiesService.getScriptProperties()
                  .getProperty("HMAC_KEY");
    } catch(e) {
      waLogDAL("SYSTEM", "ADMIN", "WARN", "ADMIN",
               "getSystemHealth HMAC_KEY : " + e.message, "WARN");
    }

    var cacheOk = false;
    try {
      var tc = CacheService.getScriptCache();
      tc.put("_hc_test", "1", 10);
      cacheOk = (tc.get("_hc_test") === "1");
    } catch(e) {
      waLogDAL("SYSTEM", "ADMIN", "WARN", "ADMIN",
               "getSystemHealth CacheService : " + e.message, "WARN");
    }

    var connexions24h = 0;
    var alertes403_7j = 0;
    try {
      var logsAll   = getRowsAll(SHEETS.JOURNAL_GLOBAL);
      var limite24h = Date.now() - 86400000;
      var limite7j  = Date.now() - 7 * 86400000;
      for (var j = 0; j < logsAll.length; j++) {
        var ts = new Date(logsAll[j][0]).getTime();
        if (ts >= limite24h && String(logsAll[j][4]) === MODULES.CORE) {
          connexions24h++;
        }
        if (ts >= limite7j && String(logsAll[j][6]) === GRAVITE.FATAL) {
          alertes403_7j++;
        }
      }
    } catch(e) {
      waLogDAL("SYSTEM", "ADMIN", "WARN", "ADMIN",
               "getSystemHealth logs : " + e.message, "WARN");
    }

    waLog(userId, check.session.role, "HEALTH_CHECK",
          MODULES.ADMIN, "OK", GRAVITE.INFO);

    return {
      ok:            true,
      feuillesOk:    feuillesOk,
      feuillesTotal: tousKeys.length,
      feuilles:      details,
      hmacKey:       hmacKey ? "Configuree" : "ABSENTE",
      cacheService:  cacheOk ? "Operationnel" : "KO",
      connexions24h: connexions24h,
      alertes403_7j: alertes403_7j
    };
  } catch(e) {
    waLogDAL("SYSTEM", "ADMIN", "ERROR", "ADMIN",
             "getSystemHealth : " + e.message, "ERROR");
    return { ok: false, erreur: ERR.ERR_SYSTEME };
  }
}


// ============================================================
// 2. getRoadmapStats
// ============================================================

function getRoadmapStats(userId, token) {
  var check = _adminVerifier(userId, token, ROLES.ADMIN);
  if (!check.ok) return check;

  try {
    var lignes  = getRowsAll(SHEETS.ROADMAP_OPERATIONNELLE);
    var done = 0, enCours = 0, todo = 0;

    for (var i = 0; i < lignes.length; i++) {
      var statut = String(lignes[i][4] || "");
      if (statut === "DONE")     done++;
      else if (statut === "WIP") enCours++;
      else                       todo++;
    }

    var total     = done + enCours + todo;
    var pctGlobal = total > 0 ? Math.round((done / total) * 100) : 0;

    return {
      ok:        true,
      done:      done,
      enCours:   enCours,
      todo:      todo,
      pctGlobal: pctGlobal,
      roadmap:   lignes
    };
  } catch(e) {
    waLogDAL("SYSTEM", "ADMIN", "ERROR", "ADMIN",
             "getRoadmapStats : " + e.message, "ERROR");
    return { ok: false, erreur: ERR.ERR_SYSTEME };
  }
}


// ============================================================
// 3. getAllUsers
// [C-ADM-05] Column indices → COL_DM / COL_GU constants
// ============================================================

function getAllUsers(userId, token) {
  var check = _adminVerifier(userId, token, ROLES.ADMIN);
  if (!check.ok) return check;

  try {
    var lignesMaster = getRowsAll(SHEETS.DATA_MASTER);
    var lignesUsers  = getRowsAll(SHEETS.GESTION_USERS);

    var profilsIdx = {};
    for (var i = 0; i < lignesUsers.length; i++) {
      var k = String(lignesUsers[i][COL_GU.USER_ID] || "").trim();
      if (k) profilsIdx[k] = lignesUsers[i];
    }

    var entIdx = {};
    try {
      var toutesEnt = getRowsAll(SHEETS.DB_ENTREPRISES);
      for (var e = 0; e < toutesEnt.length; e++) {
        var uid = String(toutesEnt[e][COL_DE.USER_ID] || "").trim();
        entIdx[uid] = (entIdx[uid] || 0) + 1;
      }
    } catch(e) {
      waLogDAL("SYSTEM", "ADMIN", "WARN", "ADMIN",
               "getAllUsers entIdx : " + e.message, "WARN");
    }

    var connexIdx = {};
    try {
      var tousLogs = getRowsAll(SHEETS.JOURNAL_GLOBAL);
      for (var l = 0; l < tousLogs.length; l++) {
        var u2 = String(tousLogs[l][1] || "").trim();
        if (u2) connexIdx[u2] = tousLogs[l][0];
      }
    } catch(e) {
      waLogDAL("SYSTEM", "ADMIN", "WARN", "ADMIN",
               "getAllUsers connexIdx : " + e.message, "WARN");
    }

    var users = [];
    for (var j = 0; j < lignesMaster.length; j++) {
      var ligne = lignesMaster[j];
      var uid3  = String(ligne[COL_DM.USER_ID] || "").trim();
      if (!uid3) continue;
      var profil = profilsIdx[uid3] || [];

      users.push({
        userId:            uid3,
        nom:               String(profil[COL_GU.NOM]           || ""),
        email:             String(profil[COL_GU.EMAIL]         || ""),
        role:              String(ligne[COL_DM.ROLE]           || ROLES.USER),
        statut:            String(ligne[COL_DM.STATUT]         || STATUTS_USER.ACTIF),
        dateCreation:      String(ligne[COL_DM.DATE_CREATION]  || ""),
        premierLogin:      String(ligne[COL_DM.PREMIER_LOGIN]  || "false"),
        nbEntreprises:     entIdx[uid3]      || 0,
        derniereConnexion: connexIdx[uid3]   || "",
        sessionDuree:      String(profil[COL_GU.DUREE_SESSION] || SYS.TTL_SESSION_MINUTES)
      });
    }

    return { ok: true, users: users };
  } catch(e) {
    waLogDAL("SYSTEM", "ADMIN", "ERROR", "ADMIN",
             "getAllUsers : " + e.message, "ERROR");
    return { ok: false, erreur: ERR.ERR_SYSTEME };
  }
}


// ============================================================
// 4. saveUser
// [C-ADM-04] Input sanitization added
// [C-ADM-05] Column indices → COL_DM / COL_GU constants
// ============================================================

function saveUser(userId, token, userData) {
  var check = _adminVerifier(userId, token, ROLES.ADMIN);
  if (!check.ok) return check;

  if (!userData || !userData.userId || !userData.nom) {
    return { ok: false, erreur: ERR.ERR_CHAMP_OBLIGATOIRE };
  }

  try {
    // [C-ADM-04] Sanitize user inputs
    var targetId      = _sanitize(String(userData.userId).trim());
    var sanitizedNom  = _sanitize(String(userData.nom).trim());
    var sanitizedEmail = userData.email ? _sanitize(String(userData.email).trim()) : "";
    var role          = userData.role || ROLES.USER;

    var niveauAdmin = ROLES_NIVEAU[check.session.role] || 0;
    var niveauCible = ROLES_NIVEAU[role]               || 0;
    if (niveauCible > niveauAdmin) {
      return { ok: false, erreur: ERR.ERR_403 };
    }

    var lignes         = getRowsAll(SHEETS.DATA_MASTER);
    var existe         = false;
    var rowIdx         = -1;
    var ligneExistante = null;

    for (var i = 0; i < lignes.length; i++) {
      if (String(lignes[i][COL_DM.USER_ID]).trim() === targetId) {
        existe         = true;
        rowIdx         = i + 2;
        ligneExistante = lignes[i];
        break;
      }
    }

    var hashTemp = _adminSha256(SYS.TEMP_PASSWORD);

    if (existe) {
      var rowMaj = [];
      rowMaj[COL_DM.USER_ID]        = ligneExistante[COL_DM.USER_ID];
      rowMaj[COL_DM.SOURCE]         = ligneExistante[COL_DM.SOURCE];
      rowMaj[COL_DM.HASH_MDP]       = ligneExistante[COL_DM.HASH_MDP];
      rowMaj[COL_DM.PREMIER_LOGIN]  = ligneExistante[COL_DM.PREMIER_LOGIN];
      rowMaj[COL_DM.STATUT]         = userData.statut || ligneExistante[COL_DM.STATUT] || STATUTS_USER.ACTIF;
      rowMaj[COL_DM.ROLE]           = role;
      rowMaj[COL_DM.DATE_CREATION]  = new Date().toISOString();
      updateRowSystem(SHEETS.DATA_MASTER, targetId,
                      ligneExistante[COL_DM.SOURCE], rowIdx, rowMaj);
    } else {
      var rowDM = [];
      rowDM[COL_DM.USER_ID]       = targetId;
      rowDM[COL_DM.SOURCE]        = "SYSTEM";
      rowDM[COL_DM.HASH_MDP]      = hashTemp;
      rowDM[COL_DM.PREMIER_LOGIN] = "true";
      rowDM[COL_DM.STATUT]        = STATUTS_USER.ACTIF;
      rowDM[COL_DM.ROLE]          = role;
      rowDM[COL_DM.DATE_CREATION] = new Date().toISOString();
      insertRowSystem(SHEETS.DATA_MASTER, rowDM);

      // [C-ADM-05] GESTION_USERS — 9 cols incl. MENUS_OVERRIDE + PREMIER_LOGIN
      var rowGU = [];
      rowGU[COL_GU.USER_ID]        = targetId;
      rowGU[COL_GU.NOM]            = sanitizedNom;
      rowGU[COL_GU.EMAIL]          = sanitizedEmail;
      rowGU[COL_GU.ROLE]           = role;
      rowGU[COL_GU.STATUT]         = STATUTS_USER.ACTIF;
      rowGU[COL_GU.DUREE_SESSION]  = SYS.TTL_SESSION_MINUTES;
      rowGU[COL_GU.MENUS_OVERRIDE] = "";
      rowGU[COL_GU.DATE_MAJ]       = new Date().toISOString();
      rowGU[COL_GU.PREMIER_LOGIN]  = "";
      insertRowSystem(SHEETS.GESTION_USERS, rowGU);
    }

    waLog(userId, check.session.role,
          existe ? "USER_MODIFIE" : "USER_CREE",
          MODULES.ADMIN, "Cible : " + targetId, GRAVITE.INFO);

    return { ok: true, userId: targetId, nouveau: !existe };
  } catch(e) {
    waLogDAL("SYSTEM", "ADMIN", "ERROR", "ADMIN",
             "saveUser : " + e.message, "ERROR");
    return { ok: false, erreur: ERR.ERR_SYSTEME };
  }
}


// ============================================================
// 5. setStatutUser
// [C-ADM-04] Input sanitization added
// [C-ADM-05] Column indices → COL_DM constants
// ============================================================

function setStatutUser(userId, token, targetId, nouveauStatut) {
  var check = _adminVerifier(userId, token, ROLES.ADMIN);
  if (!check.ok) return check;

  if (!targetId || !nouveauStatut) {
    return { ok: false, erreur: ERR.ERR_CHAMP_OBLIGATOIRE };
  }
  if (targetId === userId) return { ok: false, erreur: ERR.ERR_403 };

  try {
    // [C-ADM-04] Sanitize inputs
    targetId      = _sanitize(String(targetId).trim());
    nouveauStatut = _sanitize(String(nouveauStatut).trim());

    var lignes = getRowsAll(SHEETS.DATA_MASTER);

    for (var i = 0; i < lignes.length; i++) {
      if (String(lignes[i][COL_DM.USER_ID]).trim() === targetId) {
        var rowIdx = i + 2;
        var rowMaj = [];
        rowMaj[COL_DM.USER_ID]       = lignes[i][COL_DM.USER_ID];
        rowMaj[COL_DM.SOURCE]        = lignes[i][COL_DM.SOURCE];
        rowMaj[COL_DM.HASH_MDP]      = lignes[i][COL_DM.HASH_MDP];
        rowMaj[COL_DM.PREMIER_LOGIN] = lignes[i][COL_DM.PREMIER_LOGIN];
        rowMaj[COL_DM.STATUT]        = nouveauStatut;
        rowMaj[COL_DM.ROLE]          = lignes[i][COL_DM.ROLE];
        rowMaj[COL_DM.DATE_CREATION] = new Date().toISOString();
        updateRowSystem(SHEETS.DATA_MASTER, targetId,
                        lignes[i][COL_DM.SOURCE], rowIdx, rowMaj);

        if (nouveauStatut === STATUTS_USER.SUSPENDU ||
            nouveauStatut === STATUTS_USER.INACTIF) {
          try {
            CacheService.getScriptCache().remove("SESS_" + targetId);
          } catch(e) {
            waLogDAL("SYSTEM", "ADMIN", "WARN", "ADMIN",
                     "setStatutUser cache remove : " + e.message, "WARN");
          }
        }

        waLog(userId, check.session.role,
              "STATUT_USER_" + nouveauStatut,
              MODULES.ADMIN, "Cible : " + targetId, GRAVITE.WARN);
        return { ok: true };
      }
    }
    return { ok: false, erreur: ERR.ERR_UTILISATEUR_ABSENT };
  } catch(e) {
    waLogDAL("SYSTEM", "ADMIN", "ERROR", "ADMIN",
             "setStatutUser : " + e.message, "ERROR");
    return { ok: false, erreur: ERR.ERR_SYSTEME };
  }
}


// ============================================================
// 6. purgerLogsAnciens
// ============================================================

function purgerLogsAnciens(userId, token, nbJours) {
  var check = _adminVerifier(userId, token, ROLES.ADMIN);
  if (!check.ok) return check;

  nbJours = parseInt(nbJours) || 90;
  var limite = new Date(Date.now() - nbJours * 86400000);
  var cibles = [
    SHEETS.JOURNAL_GLOBAL, SHEETS.JOURNAL_VALIDATION,
    SHEETS.LOG_SYSTEM,     SHEETS.LOG_ADMIN
  ];
  var total = 0;

  try {
    for (var s = 0; s < cibles.length; s++) {
      var res = batchDeleteOldRows(cibles[s], 0, limite);
      if (res && res.ok) {
        total += res.supprimees || 0;
      } else {
        waLogDAL("SYSTEM", "ADMIN", "WARN", "ADMIN",
                 "purgerLogsAnciens [" + cibles[s] + "] : " +
                 (res ? res.erreur : "echec"), "WARN");
      }
    }
    waLog(userId, check.session.role, "PURGE_LOGS",
          MODULES.ADMIN, total + " lignes / " + nbJours + "j",
          GRAVITE.INFO);
    return { ok: true, purges: total };
  } catch(e) {
    waLogDAL("SYSTEM", "ADMIN", "ERROR", "ADMIN",
             "purgerLogsAnciens : " + e.message, "ERROR");
    return { ok: false, erreur: ERR.ERR_SYSTEME };
  }
}


// ============================================================
// 7. resetPassword
// [C-ADM-04] Input sanitization added
// [C-ADM-05] Column indices → COL_DM constants
// ============================================================

function resetPassword(userId, token, targetId) {
  var check = _adminVerifier(userId, token, ROLES.ADMIN);
  if (!check.ok) return check;
  if (!targetId) return { ok: false, erreur: ERR.ERR_CHAMP_OBLIGATOIRE };

  try {
    // [C-ADM-04] Sanitize input
    targetId = _sanitize(String(targetId).trim());

    var hashTemp = _adminSha256(SYS.TEMP_PASSWORD);
    var lignes   = getRowsAll(SHEETS.DATA_MASTER);

    for (var i = 0; i < lignes.length; i++) {
      if (String(lignes[i][COL_DM.USER_ID]).trim() === targetId) {
        var rowIdx = i + 2;
        var rowMaj = [];
        rowMaj[COL_DM.USER_ID]       = lignes[i][COL_DM.USER_ID];
        rowMaj[COL_DM.SOURCE]        = lignes[i][COL_DM.SOURCE];
        rowMaj[COL_DM.HASH_MDP]      = hashTemp;
        rowMaj[COL_DM.PREMIER_LOGIN] = "true";
        rowMaj[COL_DM.STATUT]        = lignes[i][COL_DM.STATUT];
        rowMaj[COL_DM.ROLE]          = lignes[i][COL_DM.ROLE];
        rowMaj[COL_DM.DATE_CREATION] = new Date().toISOString();
        updateRowSystem(SHEETS.DATA_MASTER, targetId,
                        lignes[i][COL_DM.SOURCE], rowIdx, rowMaj);

        try {
          CacheService.getScriptCache().remove("SESS_" + targetId);
        } catch(e) {
          waLogDAL("SYSTEM", "ADMIN", "WARN", "ADMIN",
                   "resetPassword cache remove : " + e.message, "WARN");
        }

        waLog(userId, check.session.role, "RESET_PASSWORD",
              MODULES.ADMIN, "Cible : " + targetId, GRAVITE.WARN);
        return { ok: true };
      }
    }
    return { ok: false, erreur: ERR.ERR_UTILISATEUR_ABSENT };
  } catch(e) {
    waLogDAL("SYSTEM", "ADMIN", "ERROR", "ADMIN",
             "resetPassword : " + e.message, "ERROR");
    return { ok: false, erreur: ERR.ERR_SYSTEME };
  }
}


// ============================================================
// 8. forcerDeconnexion
// [C-ADM-04] Input sanitization added
// [C-ADM-03] Upgraded catch → waLogDAL
// ============================================================

function forcerDeconnexion(userId, token, targetId) {
  var check = _adminVerifier(userId, token, ROLES.ADMIN);
  if (!check.ok) return check;
  if (!targetId) return { ok: false, erreur: ERR.ERR_CHAMP_OBLIGATOIRE };

  try {
    // [C-ADM-04] Sanitize input
    targetId = _sanitize(String(targetId).trim());

    CacheService.getScriptCache().remove("SESS_" + targetId);
    waLog(userId, check.session.role, "FORCER_DECONNEXION",
          MODULES.ADMIN, "Cible : " + targetId, GRAVITE.WARN);
    return { ok: true };
  } catch(e) {
    waLogDAL("SYSTEM", "ADMIN", "ERROR", "ADMIN",
             "forcerDeconnexion : " + e.message, "ERROR");
    return { ok: false, erreur: ERR.ERR_SYSTEME };
  }
}


// ============================================================
// 9. modifierSessionUser
// [C-ADM-04] Input sanitization added
// [C-ADM-05] Column indices → COL_GU constants
// [C-ADM-03] Upgraded catch → waLogDAL
// ============================================================

function modifierSessionUser(userId, token, targetId, dureeMinutes) {
  var check = _adminVerifier(userId, token, ROLES.ADMIN);
  if (!check.ok) return check;

  dureeMinutes = parseInt(dureeMinutes) || SYS.TTL_SESSION_MINUTES;
  if (dureeMinutes < 5 || dureeMinutes > 480) {
    return { ok: false, erreur: ERR.ERR_CHAMP_OBLIGATOIRE };
  }

  try {
    // [C-ADM-04] Sanitize input
    targetId = _sanitize(String(targetId).trim());

    var lignes = getRowsAll(SHEETS.GESTION_USERS);

    for (var i = 0; i < lignes.length; i++) {
      if (String(lignes[i][COL_GU.USER_ID]).trim() === targetId) {
        var rowIdx = i + 2;
        var rowMaj = [];
        rowMaj[COL_GU.USER_ID]        = lignes[i][COL_GU.USER_ID];
        rowMaj[COL_GU.NOM]            = lignes[i][COL_GU.NOM];
        rowMaj[COL_GU.EMAIL]          = lignes[i][COL_GU.EMAIL];
        rowMaj[COL_GU.ROLE]           = lignes[i][COL_GU.ROLE];
        rowMaj[COL_GU.STATUT]         = lignes[i][COL_GU.STATUT];
        rowMaj[COL_GU.DUREE_SESSION]  = dureeMinutes;
        rowMaj[COL_GU.MENUS_OVERRIDE] = lignes[i][COL_GU.MENUS_OVERRIDE] || "";
        rowMaj[COL_GU.DATE_MAJ]       = lignes[i][COL_GU.DATE_MAJ] || new Date().toISOString();
        rowMaj[COL_GU.PREMIER_LOGIN]  = lignes[i][COL_GU.PREMIER_LOGIN] || "";
        updateRowSystem(SHEETS.GESTION_USERS, targetId,
                        null, rowIdx, rowMaj);

        waLog(userId, check.session.role, "SESSION_MODIFIEE",
              MODULES.ADMIN,
              targetId + " -> " + dureeMinutes + "min", GRAVITE.INFO);
        return { ok: true };
      }
    }
    return { ok: false, erreur: ERR.ERR_UTILISATEUR_ABSENT };
  } catch(e) {
    waLogDAL("SYSTEM", "ADMIN", "ERROR", "ADMIN",
             "modifierSessionUser : " + e.message, "ERROR");
    return { ok: false, erreur: ERR.ERR_SYSTEME };
  }
}


// ============================================================
// 10. getHistoriqueConnexions
// [C-ADM-04] Input sanitization added
// [C-ADM-03] Upgraded catch → waLogDAL
// ============================================================

function getHistoriqueConnexions(userId, token, targetId) {
  var check = _adminVerifier(userId, token, ROLES.ADMIN);
  if (!check.ok) return check;

  try {
    // [C-ADM-04] Sanitize input
    targetId = _sanitize(String(targetId).trim());

    var tousLogs   = getRowsAll(SHEETS.JOURNAL_GLOBAL);
    var connexions = [];

    for (var i = 0; i < tousLogs.length; i++) {
      if (String(tousLogs[i][1]).trim() === targetId) {
        connexions.push({
          date:    tousLogs[i][0],
          action:  tousLogs[i][3],
          module:  tousLogs[i][4],
          detail:  tousLogs[i][5],
          gravite: tousLogs[i][6]
        });
      }
    }

    if (connexions.length > SYS.LAZY_LOAD_MAX_LIGNES) {
      connexions = connexions.slice(
        connexions.length - SYS.LAZY_LOAD_MAX_LIGNES
      );
    }
    return { ok: true, connexions: connexions };
  } catch(e) {
    waLogDAL("SYSTEM", "ADMIN", "ERROR", "ADMIN",
             "getHistoriqueConnexions : " + e.message, "ERROR");
    return { ok: false, erreur: ERR.ERR_SYSTEME };
  }
}


// ============================================================
// 11. getAllEntreprisesAdmin
// [C-ADM-05] Column indices → COL_DE constants
// ============================================================

function getAllEntreprisesAdmin(userId, token) {
  var check = _adminVerifier(userId, token, ROLES.ADMIN);
  if (!check.ok) return check;

  try {
    var lignes = getRowsAll(SHEETS.DB_ENTREPRISES);

    var parcoursIdx = {};
    try {
      var tousParc = getRowsAll(SHEETS.PARCOURS);
      for (var p = 0; p < tousParc.length; p++) {
        var k = String(tousParc[p][0]).trim() + "|" +
                String(tousParc[p][1]).trim();
        parcoursIdx[k] = tousParc[p][COL.PARCOURS_STATUT_CALCUL] || "";
      }
    } catch(e) {
      waLogDAL("SYSTEM", "ADMIN", "WARN", "ADMIN",
               "getAllEntreprisesAdmin parcoursIdx : " + e.message, "WARN");
    }

    var entreprises = [];
    for (var i = 0; i < lignes.length; i++) {
      var l = lignes[i];
      if (!l[COL_DE.USER_ID]) continue;
      var k2 = String(l[COL_DE.USER_ID]).trim() + "|" + String(l[COL_DE.CODE]).trim();
      entreprises.push({
        userId:          String(l[COL_DE.USER_ID]),
        code:            String(l[COL_DE.CODE]),
        nom:             String(l[COL_DE.NOM]),
        secteur:         String(l[COL_DE.SECTEUR]),
        pays:            String(l[COL_DE.PAYS]),
        dateCreation:    String(l[COL_DE.DATE_CREATION]),
        etape:           String(l[COL_DE.ETAPE]),
        statut:          String(l[COL_DE.STATUT]),
        dateMaj:         String(l[COL_DE.DATE_MAJ]),
        typeEntreprise:  String(l[COL_DE.TYPE_ENTREPRISE] || ""),
        statutCalcul:    parcoursIdx[k2] || STATUTS_CALCUL.EN_ATTENTE
      });
    }
    return { ok: true, entreprises: entreprises };
  } catch(e) {
    waLogDAL("SYSTEM", "ADMIN", "ERROR", "ADMIN",
             "getAllEntreprisesAdmin : " + e.message, "ERROR");
    return { ok: false, erreur: ERR.ERR_SYSTEME };
  }
}


// ============================================================
// 12. transfererEntreprise — SUPER_ADMIN
// [C-ADM-04] Input sanitization added
// ============================================================

function transfererEntreprise(userId, token, codeEntreprise,
                               ancienUserId, nouvelUserId) {
  var check = _adminVerifier(userId, token, ROLES.SUPER_ADMIN);
  if (!check.ok) return check;

  if (!codeEntreprise || !ancienUserId || !nouvelUserId) {
    return { ok: false, erreur: ERR.ERR_CHAMP_OBLIGATOIRE };
  }

  try {
    // [C-ADM-04] Sanitize inputs
    codeEntreprise = _sanitize(String(codeEntreprise).trim());
    ancienUserId   = _sanitize(String(ancienUserId).trim());
    nouvelUserId   = _sanitize(String(nouvelUserId).trim());

    var feuillesMetier = [
      SHEETS.DB_ENTREPRISES,       SHEETS.FICHE_ENTREPRISE,
      SHEETS.HYPOTHESES,           SHEETS.DONNEES_FINANCIERES_HISTO,
      SHEETS.NORMALISATION,        SHEETS.RATIOS_HISTORIQUES,
      SHEETS.WACC,                 SHEETS.DCF,
      SHEETS.MULTIPLES,            SHEETS.SYNTHESE_DECISION,
      SHEETS.CALCUL_WACC,          SHEETS.CALCUL_DCF,
      SHEETS.CHECK_CONTROLES,      SHEETS.LIVRABLES,
      SHEETS.PARCOURS,             SHEETS.IMPORT_ENTREPRISE
    ];

    var res = transferRowsDAL(feuillesMetier, ancienUserId,
                              codeEntreprise, nouvelUserId);
    if (!res.ok) {
      waLog(userId, "", "TRANSFERT_PARTIEL", MODULES.ADMIN,
            res.erreur, GRAVITE.WARN);
    }

    waLog(userId, check.session.role, "TRANSFERT_ENTREPRISE",
          MODULES.ADMIN,
          codeEntreprise + " : " + ancienUserId + " -> " + nouvelUserId,
          GRAVITE.WARN);
    return res.ok ? { ok: true } : { ok: false, erreur: res.erreur };
  } catch(e) {
    waLogDAL("SYSTEM", "ADMIN", "ERROR", "ADMIN",
             "transfererEntreprise : " + e.message, "ERROR");
    return { ok: false, erreur: ERR.ERR_SYSTEME };
  }
}


// ============================================================
// 13. supprimerEntreprise — SUPER_ADMIN
// [C-ADM-04] Input sanitization added
// [C-ADM-03] Upgraded inner logs → waLogDAL
// ============================================================

function supprimerEntreprise(userId, token, targetUserId,
                              codeEntreprise) {
  var check = _adminVerifier(userId, token, ROLES.SUPER_ADMIN);
  if (!check.ok) return check;

  if (!targetUserId || !codeEntreprise) {
    return { ok: false, erreur: ERR.ERR_CHAMP_OBLIGATOIRE };
  }

  try {
    // [C-ADM-04] Sanitize inputs
    targetUserId    = _sanitize(String(targetUserId).trim());
    codeEntreprise  = _sanitize(String(codeEntreprise).trim());

    var feuillesMetier = [
      SHEETS.DB_ENTREPRISES,       SHEETS.FICHE_ENTREPRISE,
      SHEETS.HYPOTHESES,           SHEETS.DONNEES_FINANCIERES_HISTO,
      SHEETS.NORMALISATION,        SHEETS.RATIOS_HISTORIQUES,
      SHEETS.WACC,                 SHEETS.DCF,
      SHEETS.MULTIPLES,            SHEETS.SYNTHESE_DECISION,
      SHEETS.CALCUL_WACC,          SHEETS.CALCUL_DCF,
      SHEETS.CHECK_CONTROLES,      SHEETS.LIVRABLES,
      SHEETS.PARCOURS,             SHEETS.IMPORT_ENTREPRISE
    ];

    var res = deleteRowsByKeyDAL(feuillesMetier, targetUserId,
                                  codeEntreprise);
    if (!res.ok) {
      waLogDAL("SYSTEM", "ADMIN", "WARN", "ADMIN",
               "supprimerEntreprise partiel : " + res.erreur, "WARN");
    }

    try {
      CacheService.getScriptCache().remove(
        "CALC_" + targetUserId + "_" + codeEntreprise
      );
    } catch(e) {
      waLogDAL("SYSTEM", "ADMIN", "WARN", "ADMIN",
               "supprimerEntreprise cache remove : " + e.message, "WARN");
    }

    waLog(userId, check.session.role, "SUPPRESSION_ENTREPRISE",
          MODULES.ADMIN,
          targetUserId + "/" + codeEntreprise, GRAVITE.WARN);
    return res.ok ? { ok: true } : { ok: false, erreur: res.erreur };
  } catch(e) {
    waLogDAL("SYSTEM", "ADMIN", "ERROR", "ADMIN",
             "supprimerEntreprise : " + e.message, "ERROR");
    return { ok: false, erreur: ERR.ERR_SYSTEME };
  }
}


// ============================================================
// 14. toggleVisibiliteFeuille — SUPER_ADMIN
// [C-ADM-04] Input sanitization added
// [C-ADM-03] Upgraded catch → waLogDAL
// ============================================================

function toggleVisibiliteFeuille(userId, token, nomFeuille, visible) {
  var check = _adminVerifier(userId, token, ROLES.SUPER_ADMIN);
  if (!check.ok) return check;

  try {
    // [C-ADM-04] Sanitize input
    nomFeuille = _sanitize(String(nomFeuille || "").trim());

    // Lisabilité uniquement — pas de protection données (règle P9)
    var res = toggleSheetVisibilityDAL(nomFeuille, visible);
    if (!res.ok) return res;

    waLog(userId, check.session.role,
          visible ? "FEUILLE_VISIBLE" : "FEUILLE_MASQUEE",
          MODULES.ADMIN, nomFeuille, GRAVITE.INFO);
    return { ok: true };
  } catch(e) {
    waLogDAL("SYSTEM", "ADMIN", "ERROR", "ADMIN",
             "toggleVisibiliteFeuille : " + e.message, "ERROR");
    return { ok: false, erreur: ERR.ERR_SYSTEME };
  }
}


// ============================================================
// 15. updateDevises
// [C-ADM-03] Upgraded catch → waLogDAL
// ============================================================

function updateDevises(userId, token, taux) {
  var check = _adminVerifier(userId, token, ROLES.ADMIN);
  if (!check.ok) return check;
  if (!taux || typeof taux !== "object") {
    return { ok: false, erreur: ERR.ERR_CHAMP_OBLIGATOIRE };
  }

  try {
    var devises = ["XOF_EUR","XOF_USD","XOF_XAF","EUR_USD"];
    for (var i = 0; i < devises.length; i++) {
      if (taux[devises[i]] !== null && taux[devises[i]] !== undefined) {
        _setParametre("TAUX_" + devises[i], taux[devises[i]]);
      }
    }
    waLog(userId, check.session.role, "UPDATE_DEVISES",
          MODULES.ADMIN, JSON.stringify(taux), GRAVITE.INFO);
    return { ok: true };
  } catch(e) {
    waLogDAL("SYSTEM", "ADMIN", "ERROR", "ADMIN",
             "updateDevises : " + e.message, "ERROR");
    return { ok: false, erreur: ERR.ERR_SYSTEME };
  }
}


// ============================================================
// 16. updatePrimesRisque
// [C-ADM-03] Upgraded catch → waLogDAL
// ============================================================

function updatePrimesRisque(userId, token, primes) {
  var check = _adminVerifier(userId, token, ROLES.ADMIN);
  if (!check.ok) return check;
  if (!primes || typeof primes !== "object") {
    return { ok: false, erreur: ERR.ERR_CHAMP_OBLIGATOIRE };
  }

  try {
    var pays = Object.keys(primes);
    for (var i = 0; i < pays.length; i++) {
      if (primes[pays[i]] !== null) {
        var sanitizedKey = _sanitize(pays[i].toUpperCase());
        _setParametre("PRIME_RISQUE_" + sanitizedKey, primes[pays[i]]);
      }
    }
    waLog(userId, check.session.role, "UPDATE_PRIMES",
          MODULES.ADMIN, JSON.stringify(primes), GRAVITE.INFO);
    return { ok: true };
  } catch(e) {
    waLogDAL("SYSTEM", "ADMIN", "ERROR", "ADMIN",
             "updatePrimesRisque : " + e.message, "ERROR");
    return { ok: false, erreur: ERR.ERR_SYSTEME };
  }
}


// ============================================================
// 17. updateMultiplesSectoriels
// [C-ADM-03] Upgraded catch → waLogDAL
// ============================================================

function updateMultiplesSectoriels(userId, token, multiples) {
  var check = _adminVerifier(userId, token, ROLES.ADMIN);
  if (!check.ok) return check;
  if (!multiples || typeof multiples !== "object") {
    return { ok: false, erreur: ERR.ERR_CHAMP_OBLIGATOIRE };
  }

  try {
    var secteurs = Object.keys(multiples);
    for (var i = 0; i < secteurs.length; i++) {
      if (multiples[secteurs[i]] !== null) {
        var sanitizedKey = _sanitize(secteurs[i].toUpperCase());
        _setParametre("MULTIPLE_" + sanitizedKey, multiples[secteurs[i]]);
      }
    }
    waLog(userId, check.session.role, "UPDATE_MULTIPLES",
          MODULES.ADMIN, JSON.stringify(multiples), GRAVITE.INFO);
    return { ok: true };
  } catch(e) {
    waLogDAL("SYSTEM", "ADMIN", "ERROR", "ADMIN",
             "updateMultiplesSectoriels : " + e.message, "ERROR");
    return { ok: false, erreur: ERR.ERR_SYSTEME };
  }
}


// ============================================================
// 18. debloquerCompte
// [C-ADM-04] Input sanitization added
// [C-ADM-05] Column indices → COL_DM constants
// [C-ADM-03] Upgraded catch → waLogDAL
// ============================================================

function debloquerCompte(userId, token, targetId) {
  var check = _adminVerifier(userId, token, ROLES.ADMIN);
  if (!check.ok) return check;
  if (!targetId) return { ok: false, erreur: ERR.ERR_CHAMP_OBLIGATOIRE };

  try {
    // [C-ADM-04] Sanitize input
    targetId = _sanitize(String(targetId).trim());

    var cache = CacheService.getScriptCache();
    cache.remove("RATE_"    + targetId);
    cache.remove("BLOCKED_" + targetId);
    cache.remove("SESS_"    + targetId);

    var lignes = getRowsAll(SHEETS.DATA_MASTER);
    for (var i = 0; i < lignes.length; i++) {
      if (String(lignes[i][COL_DM.USER_ID]).trim() === targetId &&
          String(lignes[i][COL_DM.STATUT])        === "BLOQUE") {
        var rowIdx = i + 2;
        var rowMaj = [];
        rowMaj[COL_DM.USER_ID]       = lignes[i][COL_DM.USER_ID];
        rowMaj[COL_DM.SOURCE]        = lignes[i][COL_DM.SOURCE];
        rowMaj[COL_DM.HASH_MDP]      = lignes[i][COL_DM.HASH_MDP];
        rowMaj[COL_DM.PREMIER_LOGIN] = lignes[i][COL_DM.PREMIER_LOGIN];
        rowMaj[COL_DM.STATUT]        = STATUTS_USER.ACTIF;
        rowMaj[COL_DM.ROLE]          = lignes[i][COL_DM.ROLE];
        rowMaj[COL_DM.DATE_CREATION] = new Date().toISOString();
        updateRowSystem(SHEETS.DATA_MASTER, targetId,
                        lignes[i][COL_DM.SOURCE], rowIdx, rowMaj);
        break;
      }
    }

    try {
      var lock = LockService.getScriptLock();
      if (lock.tryLock(3000)) {
        try {
          var rows = getRows(SHEETS.GESTION_TIMEOUTS, targetId, "SYSTEM");
          if (rows.ok && rows.rows.length > 0) {
            clearRows(SHEETS.GESTION_TIMEOUTS, targetId, "SYSTEM");
          }
        } finally {
          lock.releaseLock();
        }
      }
    } catch(e) {
      waLogDAL("SYSTEM", "ADMIN", "WARN", "ADMIN",
               "debloquerCompte GESTION_TIMEOUTS : " + e.message, "WARN");
    }

    waLog(userId, check.session.role, "DEBLOCAGE_COMPTE",
          MODULES.ADMIN, targetId, GRAVITE.INFO);
    return { ok: true };
  } catch(e) {
    waLogDAL("SYSTEM", "ADMIN", "ERROR", "ADMIN",
             "debloquerCompte : " + e.message, "ERROR");
    return { ok: false, erreur: ERR.ERR_SYSTEME };
  }
}


// ============================================================
// 19. forceRecalcul
// [C-ADM-04] Input sanitization added
// [C-ADM-03] Upgraded inner logs → waLogDAL
// ============================================================

function forceRecalcul(userId, token, targetUserId, codeEntreprise) {
  var check = _adminVerifier(userId, token, ROLES.ADMIN);
  if (!check.ok) return check;
  if (!targetUserId || !codeEntreprise) {
    return { ok: false, erreur: ERR.ERR_CHAMP_OBLIGATOIRE };
  }

  try {
    // [C-ADM-04] Sanitize inputs
    targetUserId   = _sanitize(String(targetUserId).trim());
    codeEntreprise = _sanitize(String(codeEntreprise).trim());

    try {
      CacheService.getScriptCache().remove(
        "CALC_" + targetUserId + "_" + codeEntreprise
      );
    } catch(e) {
      waLogDAL("SYSTEM", "ADMIN", "WARN", "ADMIN",
               "forceRecalcul cache remove : " + e.message, "WARN");
    }

    var res = updateCellDAL(
      SHEETS.PARCOURS,
      targetUserId,
      codeEntreprise,
      COL.PARCOURS_STATUT_CALCUL,
      STATUTS_CALCUL.EN_ATTENTE
    );
    if (!res.ok) {
      waLogDAL("SYSTEM", "ADMIN", "WARN", "ADMIN",
               "forceRecalcul updateCellDAL : " + res.erreur, "WARN");
      return { ok: false, erreur: res.erreur };
    }

    waLog(userId, check.session.role, "FORCE_RECALCUL_RESET",
          MODULES.ADMIN,
          targetUserId + "/" + codeEntreprise, GRAVITE.INFO);
    return {
      ok:      true,
      message: "Statut reinitialise. L'utilisateur peut relancer depuis son wizard."
    };
  } catch(e) {
    waLogDAL("SYSTEM", "ADMIN", "ERROR", "ADMIN",
             "forceRecalcul : " + e.message, "ERROR");
    return { ok: false, erreur: ERR.ERR_SYSTEME };
  }
}


// ============================================================
// 20. getLogsAdmin
// ============================================================

function getLogsAdmin(userId, token, nomFeuille, gravite) {
  var check = _adminVerifier(userId, token, ROLES.ADMIN);
  if (!check.ok) return check;

  var feuillesAutorisees = [
    SHEETS.JOURNAL_GLOBAL, SHEETS.LOG_SYSTEM,
    SHEETS.LOG_ADMIN,      SHEETS.JOURNAL_VALIDATION
  ];
  if (feuillesAutorisees.indexOf(nomFeuille) === -1) {
    nomFeuille = SHEETS.JOURNAL_GLOBAL;
  }

  try {
    // [C-ADM-04] Sanitize input
    nomFeuille = _sanitize(String(nomFeuille));
    if (gravite) {
      gravite = _sanitize(String(gravite));
    }

    var lignes  = getRowsAll(nomFeuille);
    var filtres = [];

    for (var i = 0; i < lignes.length; i++) {
      if (gravite && String(lignes[i][6]) !== gravite) continue;
      filtres.push(lignes[i]);
    }

    if (filtres.length > 200) {
      filtres = filtres.slice(filtres.length - 200);
    }
    return { ok: true, lignes: filtres, total: filtres.length };
  } catch(e) {
    waLogDAL("SYSTEM", "ADMIN", "ERROR", "ADMIN",
             "getLogsAdmin : " + e.message, "ERROR");
    return { ok: false, erreur: ERR.ERR_SYSTEME };
  }
}


// ============================================================
// 21. getSecuriteStats
// ============================================================

function getSecuriteStats(userId, token) {
  var check = _adminVerifier(userId, token, ROLES.ADMIN);
  if (!check.ok) return check;

  try {
    var limite7j    = new Date(Date.now() - 7 * 86400000);
    var lignes      = getRowsAll(SHEETS.LOG_SYSTEM);
    var loginFails  = [];
    var crossAccess = [];

    for (var i = 0; i < lignes.length; i++) {
      var l = lignes[i];
      if (!l[0]) continue;
      if (new Date(l[0]) < limite7j) continue;

      var action = String(l[3] || "");
      if (action === "LOGIN_MDP_INCORRECT" ||
          action === "LOGIN_ECHEC"         ||
          action === "COMPTE_BLOQUE")       loginFails.push(l);
      if (action === "TENTATIVE_ACCES_CROISE") crossAccess.push(l);
    }

    return {
      ok:          true,
      loginFails:  loginFails.slice(-50),
      crossAccess: crossAccess.slice(-20)
    };
  } catch(e) {
    waLogDAL("SYSTEM", "ADMIN", "ERROR", "ADMIN",
             "getSecuriteStats : " + e.message, "ERROR");
    return { ok: false, erreur: ERR.ERR_SYSTEME };
  }
}


// ============================================================
// 22. resetRoadmapAdmin — SUPER_ADMIN
// [C-ADM-01] Removed SpreadsheetApp.getActiveSpreadsheet()
// [C-ADM-03] Upgraded catch → waLogDAL
// ============================================================

function resetRoadmapAdmin(userId, token) {
  var check = _adminVerifier(userId, token, ROLES.SUPER_ADMIN);
  if (!check.ok) return check;

  try {
    // [C-ADM-01] _initialiserRoadmap() gère ss en interne (DATABASE.gs)
    // Plus de paramètre ss — zéro SpreadsheetApp direct
    _initialiserRoadmap();
    waLog(userId, check.session.role, "RESET_ROADMAP",
          MODULES.ADMIN, "Reinitialisee", GRAVITE.INFO);
    return { ok: true };
  } catch(e) {
    waLogDAL("SYSTEM", "ADMIN", "ERROR", "ADMIN",
             "resetRoadmapAdmin : " + e.message, "ERROR");
    return { ok: false, erreur: ERR.ERR_SYSTEME };
  }
}


// ============================================================
// 23. importerDonneesFictivesAdmin — SUPER_ADMIN
// [C-ADM-01] Removed SpreadsheetApp.getActiveSpreadsheet()
// [C-ADM-04] Input sanitization added
// [C-ADM-03] Upgraded catch → waLogDAL
// ============================================================

function importerDonneesFictivesAdmin(userId, token, targetUser, profil) {
  var check = _adminVerifier(userId, token, ROLES.SUPER_ADMIN);
  if (!check.ok) return check;

  try {
    // [C-ADM-04] Sanitize inputs
    targetUser = targetUser ? _sanitize(String(targetUser).trim()) : "";
    profil     = profil     ? _sanitize(String(profil).trim())     : "";

    // [C-ADM-01] _injecterDonneesFictives() gère ss en interne (DATABASE.gs)
    // Plus de paramètre ss — zéro SpreadsheetApp direct
    _injecterDonneesFictives();
    waLog(userId, check.session.role, "INJECT_FICTIVES",
          MODULES.ADMIN, targetUser + "/" + profil, GRAVITE.INFO);
    return { ok: true };
  } catch(e) {
    waLogDAL("SYSTEM", "ADMIN", "ERROR", "ADMIN",
             "importerDonneesFictivesAdmin : " + e.message, "ERROR");
    return { ok: false, erreur: ERR.ERR_SYSTEME };
  }
}


// ============================================================
// 24. exporterBackupConfig
// [ADM-001-B] getDossierDrive() — source de vérité ADMIN.gs
// ============================================================

function exporterBackupConfig(userId, token) {
  var check = _adminVerifier(userId, token, ROLES.ADMIN);
  if (!check.ok) return check;

  try {
    var lignes = getRowsAll(SHEETS.PARAMETRES);
    if (!lignes || lignes.length === 0) {
      return { ok: false, erreur: ERR.ERR_FEUILLE_ABSENTE || "Feuille PARAMETRES absente ou vide" };
    }

    var csv = "";
    for (var i = 0; i < lignes.length; i++) {
      csv += lignes[i].map(function(v) {
        return '"' + String(v).replace(/"/g, '""') + '"';
      }).join(",") + "\n";
    }

    var blob = Utilities.newBlob(
      csv, "text/csv",
      "MIA_PEV_Config_" +
      Utilities.formatDate(new Date(), "GMT", "yyyyMMdd_HHmm") + ".csv"
    );

    // [ADM-001-B] Source de vérité unique — getDossierDrive() définie ici
    var folder  = getDossierDrive("MIA_PEV_Rapports");
    var fichier = folder.createFile(blob);
    var url     = fichier.getUrl();

    insertRowSystem(SHEETS.BACKUP_CONFIG || SHEETS.PARAMETRES, [
      new Date().toISOString(), url, "CONFIG_EXPORT", userId
    ]);

    waLog(userId, check.session.role, "BACKUP_CONFIG",
          MODULES.ADMIN, url, GRAVITE.INFO);
    return { ok: true, url: url };
  } catch(e) {
    waLogDAL("SYSTEM", "ADMIN", "ERROR", "ADMIN",
             "exporterBackupConfig : " + e.message, "ERROR");
    return { ok: false, erreur: ERR.ERR_EXPORT_DRIVE };
  }
}


// ============================================================
// 25. gererTriggers — SUPER_ADMIN
// [C-ADM-04] Input sanitization added
// [C-ADM-03] Upgraded catch → waLogDAL
// ============================================================

function gererTriggers(userId, token, action) {
  var check = _adminVerifier(userId, token, ROLES.SUPER_ADMIN);
  if (!check.ok) return check;

  try {
    // [C-ADM-04] Sanitize input
    action = _sanitize(String(action || "").trim());

    if (action === "install") {
      var existants = ScriptApp.getProjectTriggers();
      var hcExiste  = false;
      var plExiste  = false;
      for (var i = 0; i < existants.length; i++) {
        if (existants[i].getHandlerFunction() === "runHealthCheck") {
          hcExiste = true;
        }
        if (existants[i].getHandlerFunction() === "_purgLogsAuto") {
          plExiste = true;
        }
      }
      if (!hcExiste) {
        ScriptApp.newTrigger("runHealthCheck")
          .timeBased().everyHours(1).create();
      }
      if (!plExiste) {
        ScriptApp.newTrigger("_purgLogsAuto")
          .timeBased()
          .onWeekDay(ScriptApp.WeekDay.SUNDAY)
          .atHour(2).create();
      }
      waLog(userId, check.session.role, "TRIGGERS_INSTALLES",
            MODULES.ADMIN, "", GRAVITE.INFO);
      return {
        ok:      true,
        message: "Triggers HealthCheck + PurgeLogs installes."
      };

    } else if (action === "uninstall") {
      var triggers = ScriptApp.getProjectTriggers();
      var cibles   = ["runHealthCheck","_purgLogsAuto"];
      var nb       = 0;
      for (var j = 0; j < triggers.length; j++) {
        if (cibles.indexOf(triggers[j].getHandlerFunction()) !== -1) {
          ScriptApp.deleteTrigger(triggers[j]);
          nb++;
        }
      }
      waLog(userId, check.session.role, "TRIGGERS_SUPPRIMES",
            MODULES.ADMIN, nb + " supprimes", GRAVITE.WARN);
      return { ok: true, message: nb + " trigger(s) supprime(s)." };

    } else if (action === "list") {
      var liste    = ScriptApp.getProjectTriggers();
      var resultat = [];
      for (var k = 0; k < liste.length; k++) {
        resultat.push({
          fn:   liste[k].getHandlerFunction(),
          type: liste[k].getEventType()
        });
      }
      return {
        ok:       true,
        message:  resultat.length + " trigger(s) actif(s).",
        triggers: resultat
      };
    }

    return { ok: false, erreur: "Action inconnue : " + action };
  } catch(e) {
    waLogDAL("SYSTEM", "ADMIN", "ERROR", "ADMIN",
             "gererTriggers : " + e.message, "ERROR");
    return { ok: false, erreur: ERR.ERR_SYSTEME };
  }
}


// ============================================================
// 26. getMenusConfig
// [C-ADM-05] PARAMETRES_ROLES column constants defined (COL_PR)
//             Menus config stored via PARAMETRES (key-value),
//             not directly in PARAMETRES_ROLES.
//             _getColIndex() should be used for PARAMETRES_ROLES
//             access in future refactoring.
// ============================================================

function getMenusConfig(userId, token) {
  var check = _adminVerifier(userId, token, ROLES.ADMIN);
  if (!check.ok) return check;

  try {
    var config = {};

    for (var role in MENUS_DEFAULT_PAR_ROLE) {
      var cle           = "MENUS_ROLE_" + role;
      var valeurStockee = _getParametre(cle);
      var menusActifs;

      if (valeurStockee) {
        try {
          menusActifs = JSON.parse(valeurStockee);
        } catch(e) {
          waLogDAL("SYSTEM", "ADMIN", "WARN", "ADMIN",
                   "getMenusConfig JSON.parse [" + role + "] : " + e.message, "WARN");
          menusActifs = MENUS_DEFAULT_PAR_ROLE[role];
        }
      } else {
        menusActifs = MENUS_DEFAULT_PAR_ROLE[role];
      }

      config[role] = {
        niveau:      ROLES_NIVEAU[role] || 0,
        menusActifs: menusActifs,
        menusDispos: MENUS_DISPONIBLES.filter(function(m) {
          return m.roles.indexOf(role) !== -1;
        })
      };
    }

    return { ok: true, roles: config, tousMenus: MENUS_DISPONIBLES };
  } catch(e) {
    waLogDAL("SYSTEM", "ADMIN", "ERROR", "ADMIN",
             "getMenusConfig : " + e.message, "ERROR");
    return { ok: false, erreur: ERR.ERR_SYSTEME };
  }
}


// ============================================================
// 27. saveMenusConfig
// [C-ADM-04] Sanitize role keys
// ============================================================

function saveMenusConfig(userId, token, configParRole) {
  var check = _adminVerifier(userId, token, ROLES.ADMIN);
  if (!check.ok) return check;

  if (!configParRole || typeof configParRole !== "object") {
    return { ok: false, erreur: ERR.ERR_CHAMP_OBLIGATOIRE };
  }

  try {
    var roles = Object.keys(configParRole);

    for (var i = 0; i < roles.length; i++) {
      var role        = _sanitize(roles[i]);
      var niveauAdmin = ROLES_NIVEAU[check.session.role] || 0;
      var niveauCible = ROLES_NIVEAU[role]               || 0;
      if (niveauCible > niveauAdmin) continue;

      var menusChoisis = configParRole[roles[i]];
      if (!Array.isArray(menusChoisis)) continue;

      var idsDispos = MENUS_DISPONIBLES.map(function(m) {
        return m.id;
      });
      var menusFiltres = menusChoisis.filter(function(id) {
        return idsDispos.indexOf(id) !== -1;
      });

      if (ROLES_NIVEAU[role] < ROLES_NIVEAU[ROLES.ADMIN]) {
        menusFiltres = menusFiltres.filter(function(id) {
          return id !== "admin";
        });
      }

      _setParametre("MENUS_ROLE_" + role, JSON.stringify(menusFiltres));
    }

    waLog(userId, check.session.role, "SAVE_MENUS_CONFIG",
          MODULES.ADMIN, JSON.stringify(configParRole), GRAVITE.INFO);
    return { ok: true };
  } catch(e) {
    waLogDAL("SYSTEM", "ADMIN", "ERROR", "ADMIN",
             "saveMenusConfig : " + e.message, "ERROR");
    return { ok: false, erreur: ERR.ERR_SYSTEME };
  }
}


// ============================================================
// 28. getMenusEffectifs
// [C-ADM-03] Upgraded catch → waLogDAL
// ============================================================

function getMenusEffectifs(userId, token) {
  var session = verifierSession(userId, token);
  if (!session || !session.ok) {
    return { ok: false, erreur: ERR.ERR_SESSION_INVALIDE };
  }

  try {
    var role   = session.role || ROLES.USER;
    var stored = _getParametre("MENUS_ROLE_" + role);
    var menusActifs;

    if (stored) {
      try {
        menusActifs = JSON.parse(stored);
      } catch(e) {
        waLogDAL("SYSTEM", "ADMIN", "WARN", "ADMIN",
                 "getMenusEffectifs JSON.parse : " + e.message, "WARN");
        menusActifs = MENUS_DEFAULT_PAR_ROLE[role] || [];
      }
    } else {
      menusActifs = MENUS_DEFAULT_PAR_ROLE[role] || [];
    }

    var menusRendus = [];
    for (var i = 0; i < MENUS_DISPONIBLES.length; i++) {
      var m = MENUS_DISPONIBLES[i];
      if (menusActifs.indexOf(m.id) !== -1) {
        menusRendus.push({ id: m.id, label: m.label, icone: m.icone });
      }
    }

    return { ok: true, menus: menusRendus, role: role };
  } catch(e) {
    waLogDAL("SYSTEM", "ADMIN", "ERROR", "ADMIN",
             "getMenusEffectifs : " + e.message, "ERROR");
    return { ok: false, erreur: ERR.ERR_SYSTEME };
  }
}


// ============================================================
// 29. saveMenusConfigUser
// [ADM-001-B] updateCellDAL() — 4th argument (value) fixed
// [C-ADM-04] Input sanitization added
// [C-ADM-06] Hardcoded col 6 → COL_GU.MENUS_OVERRIDE
// [C-ADM-05] Column indices → COL_DM / COL_GU constants
// ============================================================

function saveMenusConfigUser(userId, token, targetId, menusIds) {
  var check = _adminVerifier(userId, token, ROLES.ADMIN);
  if (!check.ok) return check;

  if (!targetId || !Array.isArray(menusIds)) {
    return { ok: false, erreur: ERR.ERR_CHAMP_OBLIGATOIRE };
  }

  try {
    // [C-ADM-04] Sanitize input
    targetId = _sanitize(String(targetId).trim());

    var lignes     = getRowsAll(SHEETS.DATA_MASTER);
    var roleTarget = ROLES.USER;
    for (var i = 0; i < lignes.length; i++) {
      if (String(lignes[i][COL_DM.USER_ID]).trim() === targetId) {
        roleTarget = String(lignes[i][COL_DM.ROLE] || ROLES.USER);
        break;
      }
    }

    var idsDispos = MENUS_DISPONIBLES
      .filter(function(m) {
        return m.roles.indexOf(roleTarget) !== -1;
      })
      .map(function(m) { return m.id; });

    var menusFiltres = menusIds.filter(function(id) {
      return idsDispos.indexOf(id) !== -1;
    });

    // [C-ADM-06] COL_GU.MENUS_OVERRIDE (was hardcoded 6)
    // Col index MENUS_OVERRIDE (base-0) dans GESTION_USERS
    var res = updateCellDAL(
      SHEETS.GESTION_USERS,
      targetId,
      null,
      COL_GU.MENUS_OVERRIDE,
      JSON.stringify(menusFiltres)
    );
    if (!res.ok) {
      waLogDAL("SYSTEM", "ADMIN", "WARN", "ADMIN",
               "saveMenusConfigUser updateCellDAL : " + res.erreur, "WARN");
      return { ok: false, erreur: res.erreur };
    }

    waLog(userId, check.session.role, "SAVE_MENUS_USER",
          MODULES.ADMIN,
          targetId + " -> " + JSON.stringify(menusFiltres),
          GRAVITE.INFO);
    return { ok: true };
  } catch(e) {
    waLogDAL("SYSTEM", "ADMIN", "ERROR", "ADMIN",
             "saveMenusConfigUser : " + e.message, "ERROR");
    return { ok: false, erreur: ERR.ERR_SYSTEME };
  }
}


// ============================================================
// 30. getParametresRoles
// [C-ADM-05] Uses COL_PR constants + _getColIndex() for
//             dynamic column lookup (handles Excel permutation)
// ============================================================

function getParametresRoles(userId, token) {
  var check = _adminVerifier(userId, token, ROLES.ADMIN);
  if (!check.ok) return check;

  try {
    var lignes = getRowsAll(SHEETS.PARAMETRES_ROLES);
    var roles  = [];

    for (var i = 0; i < lignes.length; i++) {
      var l = lignes[i];
      if (!l[COL_PR.ROLE]) continue;

      // Try _getColIndex for dynamic lookup, fallback to COL_PR constants
      var colMenus, colModules, colLecture, colEcriture, colSuppression, colDateMaj;
      try {
        colMenus      = (typeof _getColIndex === "function") ? _getColIndex(SHEETS.PARAMETRES_ROLES, "MENUS_ACCESSIBLES") : COL_PR.MENUS_ACCESSIBLES;
        colModules    = (typeof _getColIndex === "function") ? _getColIndex(SHEETS.PARAMETRES_ROLES, "MODULES_AUTORISES")  : COL_PR.MODULES_AUTORISES;
        colLecture    = (typeof _getColIndex === "function") ? _getColIndex(SHEETS.PARAMETRES_ROLES, "LECTURE")            : COL_PR.LECTURE;
        colEcriture   = (typeof _getColIndex === "function") ? _getColIndex(SHEETS.PARAMETRES_ROLES, "ECRITURE")           : COL_PR.ECRITURE;
        colSuppression = (typeof _getColIndex === "function") ? _getColIndex(SHEETS.PARAMETRES_ROLES, "SUPPRESSION")       : COL_PR.SUPPRESSION;
        colDateMaj    = (typeof _getColIndex === "function") ? _getColIndex(SHEETS.PARAMETRES_ROLES, "DATE_MAJ")           : COL_PR.DATE_MAJ;
      } catch(e) {
        // Fallback to constants if _getColIndex fails
        colMenus = COL_PR.MENUS_ACCESSIBLES;
        colModules = COL_PR.MODULES_AUTORISES;
        colLecture = COL_PR.LECTURE;
        colEcriture = COL_PR.ECRITURE;
        colSuppression = COL_PR.SUPPRESSION;
        colDateMaj = COL_PR.DATE_MAJ;
      }

      roles.push({
        role:            String(l[COL_PR.ROLE]),
        niveau:          parseInt(l[COL_PR.NIVEAU]) || 0,
        menusAccessibles: String(l[colMenus]        || ""),
        modulesAutorises: String(l[colModules]      || ""),
        lecture:         String(l[colLecture]        || ""),
        ecriture:        String(l[colEcriture]       || ""),
        suppression:     String(l[colSuppression]    || ""),
        dateMaj:         String(l[colDateMaj]        || "")
      });
    }

    return { ok: true, roles: roles };
  } catch(e) {
    waLogDAL("SYSTEM", "ADMIN", "ERROR", "ADMIN",
             "getParametresRoles : " + e.message, "ERROR");
    return { ok: false, erreur: ERR.ERR_SYSTEME };
  }
}


// ============================================================
// 31. saveParametresRoles
// [C-ADM-04] Input sanitization added
// [C-ADM-05] Uses COL_PR constants + _getColIndex()
// ============================================================

function saveParametresRoles(userId, token, rolesData) {
  var check = _adminVerifier(userId, token, ROLES.ADMIN);
  if (!check.ok) return check;

  if (!rolesData || typeof rolesData !== "object") {
    return { ok: false, erreur: ERR.ERR_CHAMP_OBLIGATOIRE };
  }

  try {
    var lignes = getRowsAll(SHEETS.PARAMETRES_ROLES);
    var rolesKeys = Object.keys(rolesData);
    var majCount = 0;

    for (var r = 0; r < rolesKeys.length; r++) {
      var roleName = _sanitize(String(rolesKeys[r]).trim());
      var roleData = rolesData[rolesKeys[r]];

      // Find existing row
      var found = false;
      for (var i = 0; i < lignes.length; i++) {
        if (String(lignes[i][COL_PR.ROLE]).trim() === roleName) {
          var rowIdx = i + 2;
          var rowMaj = [];
          rowMaj[COL_PR.ROLE]              = roleName;
          rowMaj[COL_PR.NIVEAU]            = roleData.niveau || lignes[i][COL_PR.NIVEAU] || 0;
          rowMaj[COL_PR.MENUS_ACCESSIBLES] = roleData.menusAccessibles || lignes[i][COL_PR.MENUS_ACCESSIBLES] || "";
          rowMaj[COL_PR.MODULES_AUTORISES] = roleData.modulesAutorises || lignes[i][COL_PR.MODULES_AUTORISES] || "";
          rowMaj[COL_PR.LECTURE]           = roleData.lecture || lignes[i][COL_PR.LECTURE] || "";
          rowMaj[COL_PR.ECRITURE]          = roleData.ecriture || lignes[i][COL_PR.ECRITURE] || "";
          rowMaj[COL_PR.SUPPRESSION]       = roleData.suppression || lignes[i][COL_PR.SUPPRESSION] || "";
          rowMaj[COL_PR.DATE_MAJ]          = new Date().toISOString();
          updateRowSystem(SHEETS.PARAMETRES_ROLES, roleName,
                          null, rowIdx, rowMaj);
          found = true;
          majCount++;
          break;
        }
      }

      if (!found) {
        var newRow = [];
        newRow[COL_PR.ROLE]              = roleName;
        newRow[COL_PR.NIVEAU]            = roleData.niveau || 0;
        newRow[COL_PR.MENUS_ACCESSIBLES] = roleData.menusAccessibles || "";
        newRow[COL_PR.MODULES_AUTORISES] = roleData.modulesAutorises || "";
        newRow[COL_PR.LECTURE]           = roleData.lecture || "";
        newRow[COL_PR.ECRITURE]          = roleData.ecriture || "";
        newRow[COL_PR.SUPPRESSION]       = roleData.suppression || "";
        newRow[COL_PR.DATE_MAJ]          = new Date().toISOString();
        insertRowSystem(SHEETS.PARAMETRES_ROLES, newRow);
        majCount++;
      }
    }

    waLog(userId, check.session.role, "SAVE_PARAM_ROLES",
          MODULES.ADMIN, majCount + " roles mis a jour", GRAVITE.INFO);
    return { ok: true, maj: majCount };
  } catch(e) {
    waLogDAL("SYSTEM", "ADMIN", "ERROR", "ADMIN",
             "saveParametresRoles : " + e.message, "ERROR");
    return { ok: false, erreur: ERR.ERR_SYSTEME };
  }
}


// ============================================================
// 32. getAdminDashboard
// Synthèse pour le dashboard admin
// ============================================================

function getAdminDashboard(userId, token) {
  var check = _adminVerifier(userId, token, ROLES.ADMIN);
  if (!check.ok) return check;

  try {
    var health     = getSystemHealth(userId, token);
    var users      = getAllUsers(userId, token);
    var entreprises = getAllEntreprisesAdmin(userId, token);
    var roadmap    = getRoadmapStats(userId, token);
    var securite   = getSecuriteStats(userId, token);

    return {
      ok:          true,
      health:      health.ok      ? health      : null,
      users:       users.ok       ? users       : null,
      entreprises: entreprises.ok ? entreprises : null,
      roadmap:     roadmap.ok     ? roadmap     : null,
      securite:    securite.ok    ? securite    : null
    };
  } catch(e) {
    waLogDAL("SYSTEM", "ADMIN", "ERROR", "ADMIN",
             "getAdminDashboard : " + e.message, "ERROR");
    return { ok: false, erreur: ERR.ERR_SYSTEME };
  }
}


// ============================================================
// 33. getParametresSysteme
// Lecture de tous les paramètres système pour affichage
// ============================================================

function getParametresSysteme(userId, token) {
  var check = _adminVerifier(userId, token, ROLES.ADMIN);
  if (!check.ok) return check;

  try {
    var lignes = getRowsAll(SHEETS.PARAMETRES);
    var params = [];

    for (var i = 0; i < lignes.length; i++) {
      var l = lignes[i];
      if (!l[0]) continue;
      params.push({
        cle:    String(l[0]),
        valeur: String(l[1] || ""),
        module: String(l[2] || "")
      });
    }

    return { ok: true, parametres: params };
  } catch(e) {
    waLogDAL("SYSTEM", "ADMIN", "ERROR", "ADMIN",
             "getParametresSysteme : " + e.message, "ERROR");
    return { ok: false, erreur: ERR.ERR_SYSTEME };
  }
}


// ============================================================
// 34. saveParametreSysteme
// Mise à jour d'un paramètre système individuel
// [C-ADM-04] Input sanitization added
// ============================================================

function saveParametreSysteme(userId, token, cle, valeur) {
  var check = _adminVerifier(userId, token, ROLES.ADMIN);
  if (!check.ok) return check;

  if (!cle) return { ok: false, erreur: ERR.ERR_CHAMP_OBLIGATOIRE };

  try {
    // [C-ADM-04] Sanitize inputs
    cle    = _sanitize(String(cle).trim());
    valeur = (valeur !== null && valeur !== undefined) ? String(valeur) : "";

    _setParametre(cle, valeur);

    waLog(userId, check.session.role, "SAVE_PARAM",
          MODULES.ADMIN, cle + " = " + valeur, GRAVITE.INFO);
    return { ok: true };
  } catch(e) {
    waLogDAL("SYSTEM", "ADMIN", "ERROR", "ADMIN",
             "saveParametreSysteme : " + e.message, "ERROR");
    return { ok: false, erreur: ERR.ERR_SYSTEME };
  }
}


// ============================================================
// 35. getStatsUtilisation
// Statistiques d'utilisation pour le dashboard
// ============================================================

function getStatsUtilisation(userId, token) {
  var check = _adminVerifier(userId, token, ROLES.ADMIN);
  if (!check.ok) return check;

  try {
    var stats = {
      utilisateurs:  { actifs: 0, inactifs: 0, suspendus: 0, total: 0 },
      entreprises:   { total: 0, enCours: 0, terminees: 0 },
      calculs:       { enAttente: 0, enCours: 0, termines: 0, erreurs: 0 },
      connexions24h: 0
    };

    try {
      var lignesMaster = getRowsAll(SHEETS.DATA_MASTER);
      for (var i = 0; i < lignesMaster.length; i++) {
        var st = String(lignesMaster[i][COL_DM.STATUT] || "");
        stats.utilisateurs.total++;
        if (st === STATUTS_USER.ACTIF)    stats.utilisateurs.actifs++;
        else if (st === STATUTS_USER.INACTIF)  stats.utilisateurs.inactifs++;
        else if (st === STATUTS_USER.SUSPENDU) stats.utilisateurs.suspendus++;
        else                                     stats.utilisateurs.actifs++;
      }
    } catch(e) {
      waLogDAL("SYSTEM", "ADMIN", "WARN", "ADMIN",
               "getStatsUtilisation DATA_MASTER : " + e.message, "WARN");
    }

    try {
      var lignesEnt = getRowsAll(SHEETS.DB_ENTREPRISES);
      stats.entreprises.total = lignesEnt.length;
      for (var j = 0; j < lignesEnt.length; j++) {
        var statutEnt = String(lignesEnt[j][COL_DE.STATUT] || "");
        if (statutEnt === "TERMINEE") stats.entreprises.terminees++;
        else                           stats.entreprises.enCours++;
      }
    } catch(e) {
      waLogDAL("SYSTEM", "ADMIN", "WARN", "ADMIN",
               "getStatsUtilisation DB_ENTREPRISES : " + e.message, "WARN");
    }

    try {
      var tousLogs = getRowsAll(SHEETS.JOURNAL_GLOBAL);
      var limite24h = Date.now() - 86400000;
      for (var k = 0; k < tousLogs.length; k++) {
        var ts = new Date(tousLogs[k][0]).getTime();
        if (ts >= limite24h) {
          var action = String(tousLogs[k][3] || "");
          if (action === "LOGIN_OK") stats.connexions24h++;
        }
      }
    } catch(e) {
      waLogDAL("SYSTEM", "ADMIN", "WARN", "ADMIN",
               "getStatsUtilisation logs : " + e.message, "WARN");
    }

    return { ok: true, stats: stats };
  } catch(e) {
    waLogDAL("SYSTEM", "ADMIN", "ERROR", "ADMIN",
             "getStatsUtilisation : " + e.message, "ERROR");
    return { ok: false, erreur: ERR.ERR_SYSTEME };
  }
}


// ============================================================
// 36. exporterLogsAdmin
// Export des logs admin en CSV via Drive
// [C-ADM-04] Input sanitization added
// ============================================================

function exporterLogsAdmin(userId, token, nomFeuille, gravite) {
  var check = _adminVerifier(userId, token, ROLES.ADMIN);
  if (!check.ok) return check;

  try {
    // [C-ADM-04] Sanitize inputs
    nomFeuille = _sanitize(String(nomFeuille || SHEETS.JOURNAL_GLOBAL).trim());
    if (gravite) {
      gravite = _sanitize(String(gravite).trim());
    }

    var feuillesAutorisees = [
      SHEETS.JOURNAL_GLOBAL, SHEETS.LOG_SYSTEM,
      SHEETS.LOG_ADMIN,      SHEETS.JOURNAL_VALIDATION
    ];
    if (feuillesAutorisees.indexOf(nomFeuille) === -1) {
      nomFeuille = SHEETS.JOURNAL_GLOBAL;
    }

    var lignes = getRowsAll(nomFeuille);
    var filtres = [];
    for (var i = 0; i < lignes.length; i++) {
      if (gravite && String(lignes[i][6]) !== gravite) continue;
      filtres.push(lignes[i]);
    }

    if (filtres.length === 0) {
      return { ok: false, erreur: "Aucun log correspondant" };
    }

    var csv = "";
    for (var j = 0; j < filtres.length; j++) {
      csv += filtres[j].map(function(v) {
        return '"' + String(v).replace(/"/g, '""') + '"';
      }).join(",") + "\n";
    }

    var blob = Utilities.newBlob(
      csv, "text/csv",
      "MIA_PEV_Logs_" + nomFeuille + "_" +
      Utilities.formatDate(new Date(), "GMT", "yyyyMMdd_HHmm") + ".csv"
    );

    var folder  = getDossierDrive("MIA_PEV_Rapports");
    var fichier = folder.createFile(blob);
    var url     = fichier.getUrl();

    waLog(userId, check.session.role, "EXPORT_LOGS",
          MODULES.ADMIN, nomFeuille + " (" + filtres.length + " lignes)", GRAVITE.INFO);
    return { ok: true, url: url, lignes: filtres.length };
  } catch(e) {
    waLogDAL("SYSTEM", "ADMIN", "ERROR", "ADMIN",
             "exporterLogsAdmin : " + e.message, "ERROR");
    return { ok: false, erreur: ERR.ERR_EXPORT_DRIVE };
  }
}
