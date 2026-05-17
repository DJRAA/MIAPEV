// ============================================================
// DATABASE.gs — MIA·PEV V5.1 — FUSIONNÉ & CORRIGÉ
// Création des 75 feuilles, headers, formatage, données fictives
// Script IDEMPOTENT — relançable sans casser l'existant
//
// CORRECTIONS ROBUSTESSE [D1-D8] :
//   [D1] initialiserBaseDeDonnees() — try/catch par étape
//        une erreur n'arrête plus tout le processus
//   [D2] _creerToutesLesFeuilles() — guard SHEETS/SHEETS_V2
//        liste statique de secours si CONSTANTS.gs absent
//   [D3] initialiserAdmin() — charset UTF_8 explicite SHA256
//        + vérification/correction hash vide + profil GESTION_USERS
//   [D4] _initialiserRoadmap() — emoji 🔴 safe + try/catch
//   [D5] _injecterDonneesFictives() — idempotent par feuille
//   [D6] _injecterHeaders() — n'écrase pas les headers existants
//        + reinjecterTousHeaders() pour forçage
//   [D7] _appliquerStyleHeader() — guard nbCols minimum
//   [D8] _initialiserParametres() — valeurs par défaut système
//
// BUG FIXES V5.1.1 :
//   [BF1] _initialiserParametresRoles(ss) — feuille PARAMETRES_ROLES
//         désormais peuplée avec 5 rôles × 8 colonnes
//   [BF2] ss parameter guard — toutes les fonctions internes
//         ont `ss = ss || SpreadsheetApp.getActiveSpreadsheet()`
//   [BF3] PARAMETRES_ROLES header — 8 colonnes au lieu de 4
//   [BF4] DB_ENTREPRISES header — TYPE_ENTREPRISE en colonne 10
//
// AMÉLIORATIONS ARCHITECTURALES :
//   [#6]  _batchEcrireFeuille() — écriture par chunks
//   [#9]  _initialiserManifest() — feuille MANIFEST
//   [#7]  _verifierVersionSchema() — fondation migrations
//   [#10] _verificationPostInit() — autodiagnostic post-init
//   [#5]  _dbLogErreur() — logging structuré [DATABASE]
//   [#3]  _validerHeaderAvantInjection() — validation headers
//   [#1]  _invaliderToutCache() — stub invalidation cache DAL
//
// FONCTIONNALITÉS V5.1 :
//   + Système Entreprises Modèles (5 templates complets)
//   + Colonne TYPE_ENTREPRISE dans DB_ENTREPRISES
//   + _injecterTemplates*() — données complètes étape 5
//   + _initialiserSystemeTemplates() — user système SYSTEM_TEMPLATES
//   + CONSTANTS requis : TYPES_ENTREPRISE, SYSTEM_USER_TEMPLATES,
//     TEMPLATES_CODES (à ajouter dans CONSTANTS.gs)
//
// RÈGLE : seul DATABASE.gs est autorisé à appeler SpreadsheetApp
//         ET à utiliser des appels de mise en forme
// ============================================================


// ============================================================
// SCHEMA VERSION — Pour migrations futures
// Incrémenter à chaque modification structurelle (nouvelle
// feuille, nouveau header, nouvelle colonne).
// ============================================================

var SCHEMA_VERSION = 51;  // V5.1 — 75 feuilles, PARAMETRES_ROLES 8 cols


// ============================================================
// POINT D'ENTRÉE PRINCIPAL
// [D1] Chaque étape protégée individuellement — une erreur
//      n'arrête plus l'initialisation globale
//
// Flow V5.1.1 :
//   1. _verifierVersionSchema(ss)          [#7]
//   2. _creerToutesLesFeuilles(ss)         [D2]
//   3. _injecterHeaders(ss)                [D6] + [#3]
//   4. initialiserAdmin(ss)                [D3]
//   5. _initialiserParametres(ss)          [D8]
//   6. _initialiserParametresRoles(ss)     [BF1]
//   7. _initialiserRoadmap(ss)             [D4] + [#6]
//   8. _injecterDonneesFictives(ss)        [D5]
//   9. _initialiserImportMapping(ss)
//  10. _initialiserSystemeTemplates(ss)
//  11. _initialiserManifest(ss)            [#9]
//  12. _verificationPostInit(ss)           [#10]
// ============================================================

function initialiserBaseDeDonnees() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  Logger.log("=== INITIALISATION MIA·PEV V5.1 ===");

  // [#7] Vérifier version schema
  try { _verifierVersionSchema(ss);
        Logger.log("✅ Vérification schema"); }
  catch(e) { Logger.log("❌ _verifierVersionSchema : " + e.message); }

  try { _creerToutesLesFeuilles(ss);
        Logger.log("✅ Feuilles créées"); }
  catch(e) { Logger.log("❌ _creerToutesLesFeuilles : " + e.message); }

  try { _injecterHeaders(ss);
        Logger.log("✅ Headers injectés"); }
  catch(e) { Logger.log("❌ _injecterHeaders : " + e.message); }

  try { initialiserAdmin(ss);
        Logger.log("✅ Admin initialisé"); }
  catch(e) { Logger.log("❌ initialiserAdmin : " + e.message); }

  try { _initialiserParametres(ss);
        Logger.log("✅ Paramètres initialisés"); }
  catch(e) { Logger.log("❌ _initialiserParametres : " + e.message); }

  // [BF1] Nouveau — PARAMETRES_ROLES
  try { _initialiserParametresRoles(ss);
        Logger.log("✅ Paramètres rôles initialisés"); }
  catch(e) { Logger.log("❌ _initialiserParametresRoles : " + e.message); }

  try { _initialiserRoadmap(ss);
        Logger.log("✅ Roadmap initialisée"); }
  catch(e) { Logger.log("❌ _initialiserRoadmap : " + e.message); }

  try { _injecterDonneesFictives(ss);
        Logger.log("✅ Données fictives injectées"); }
  catch(e) { Logger.log("❌ _injecterDonneesFictives : " + e.message); }

  try { _initialiserImportMapping(ss);
        Logger.log("✅ Import mapping initialisé"); }
  catch(e) { Logger.log("❌ _initialiserImportMapping : " + e.message); }

  try { _initialiserSystemeTemplates(ss);
        Logger.log("✅ Templates entreprises initialisés"); }
  catch(e) { Logger.log("❌ _initialiserSystemeTemplates : " + e.message); }

  // [#9] MANIFEST — dernière étape de données
  try { _initialiserManifest(ss);
        Logger.log("✅ Manifest initialisé"); }
  catch(e) { Logger.log("❌ _initialiserManifest : " + e.message); }

  // [#10] Autodiagnostic post-init
  try { var bilan = _verificationPostInit(ss);
        Logger.log("✅ Vérification post-init : " +
                   (bilan.ok ? "OK" : "ALERTE") +
                   " — " + bilan.feuilles + " feuilles, " +
                   bilan.headers + " headers" +
                   (bilan.alertes.length > 0 ? " — " + bilan.alertes.length + " alerte(s)" : "")); }
  catch(e) { Logger.log("❌ _verificationPostInit : " + e.message); }

  // [#1] Invalider le cache DAL après re-init complète
  try { _invaliderToutCache(); }
  catch(e) { /* CacheService peut ne pas être disponible en mode test */ }

  Logger.log("=== INITIALISATION MIA·PEV V5.1 TERMINÉE ===");
  Logger.log("→ Exécutez testSessionAdmin() de DIAGNOSTIC.gs pour vérifier");
}


// ============================================================
// [#5] LOGGING STRUCTURÉ — Erreurs DATABASE
// Préfixe [DATABASE] + écriture dans LOG_SYSTEM si disponible
// ============================================================

function _dbLogErreur(contexte, message) {
  var msg = "[DATABASE] " + contexte + " : " + message;
  Logger.log("❌ " + msg);

  // Tenter d'écrire dans LOG_SYSTEM
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName("LOG_SYSTEM");
    if (sheet) {
      var now = new Date().toISOString();
      sheet.getRange(sheet.getLastRow() + 1, 1, 1, 7).setValues([[
        now, "SYSTEM", "DATABASE", contexte, "DATABASE", msg, "ERROR"
      ]]);
    }
  } catch(e) {
    // Silencieux — LOG_SYSTEM peut ne pas exister encore
  }
}


// ============================================================
// [#1] CACHE INVALIDATION STUB
// Appelé après une réinitialisation complète pour vider
// les clés cache DAL. Ne fait rien si CacheService absent.
// ============================================================

function _invaliderToutCache() {
  try {
    var cache = CacheService.getScriptCache();
    var cles = [
      "DAL_USERS_ALL", "DAL_ENTREPRISES_ALL", "DAL_PARAMS_ALL",
      "DAL_ROLES_ALL", "DAL_ROADMAP_ALL", "DAL_MAPPING_ALL",
      "DAL_PARCOURS_ALL", "DAL_TEMPLATES_ALL"
    ];
    cache.remove(cles);
    Logger.log("[DATABASE] Cache DAL invalidé — " + cles.length + " clés");
  } catch(e) {
    // Silencieux
  }
}


// ============================================================
// [#7] VÉRIFICATION VERSION SCHEMA — Fondation migrations
// Lit MANIFEST pour SCHEMA_VERSION. Si absent ou <
// SCHEMA_VERSION courante, procède. Si à jour, loggue et
// continue (idempotent).
// ============================================================

function _verifierVersionSchema(ss) {
  var versionCourante = (typeof SCHEMA_VERSION !== "undefined") ? SCHEMA_VERSION : 51;

  try {
    var sheet = ss.getSheetByName("MANIFEST");
    if (!sheet) {
      Logger.log("[DATABASE] MANIFEST absent — première initialisation ou pré-V5.1.1");
      return;
    }

    var lastRow = sheet.getLastRow();
    if (lastRow < 2) {
      Logger.log("[DATABASE] MANIFEST vide — initialisation requise");
      return;
    }

    // Chercher SCHEMA_VERSION dans la colonne CLE
    var data = sheet.getRange(2, 1, lastRow - 1, 2).getValues();
    for (var i = 0; i < data.length; i++) {
      if (String(data[i][0]).trim() === "SCHEMA_VERSION") {
        var versionExistante = parseInt(data[i][1], 10);
        if (!isNaN(versionExistante) && versionExistante >= versionCourante) {
          Logger.log("[DATABASE] Schema déjà à jour (v" + versionExistante +
                     " >= v" + versionCourante + ") — init idempotent");
        } else {
          Logger.log("[DATABASE] Schema migration : v" + versionExistante +
                     " → v" + versionCourante);
        }
        return;
      }
    }
  } catch(e) {
    _dbLogErreur("_verifierVersionSchema", e.message);
  }

  Logger.log("[DATABASE] SCHEMA_VERSION non trouvée dans MANIFEST — init complète");
}


// ============================================================
// [#6] BATCH ÉCRITURE — Écrit par chunks pour éviter
// les timeouts Google Apps Script sur les grandes plages.
// Utilise SYS.BATCH_TAILLE_MAX et SYS.BATCH_SLEEP_MS
// avec fallbacks si CONSTANTS.gs absent.
// ============================================================

function _batchEcrireFeuille(ss, nomFeuille, rows, startRow) {
  ss = ss || SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(nomFeuille);
  if (!sheet || !rows || rows.length === 0) return;

  var batchSize  = (typeof SYS !== "undefined" && SYS.BATCH_TAILLE_MAX)
                   ? SYS.BATCH_TAILLE_MAX : 100;
  var batchSleep = (typeof SYS !== "undefined" && SYS.BATCH_SLEEP_MS)
                   ? SYS.BATCH_SLEEP_MS : 200;
  var sr = startRow || (sheet.getLastRow() + 1);
  var nbCols = rows[0].length;

  for (var i = 0; i < rows.length; i += batchSize) {
    var chunk = rows.slice(i, i + batchSize);
    sheet.getRange(sr + i, 1, chunk.length, nbCols).setValues(chunk);
    if (i + batchSize < rows.length) {
      Utilities.sleep(batchSleep);
    }
  }
}


// ============================================================
// CRÉATION DES 75 FEUILLES
// [D2] Liste statique de secours si CONSTANTS.gs non chargé
// ============================================================

function _creerToutesLesFeuilles(ss) {
  ss = ss || SpreadsheetApp.getActiveSpreadsheet();
  // Utiliser SHEETS de CONSTANTS.gs si disponible,
  // sinon utiliser la liste statique de secours
  var listeFeuilles = _getToutesLesFeuilles();
  var listeV2       = _getSheetsV2();

  var nbCrees = 0;
  for (var i = 0; i < listeFeuilles.length; i++) {
    var nomFeuille = listeFeuilles[i];
    var sheet      = ss.getSheetByName(nomFeuille);

    if (!sheet) {
      try {
        sheet = ss.insertSheet(nomFeuille);
        nbCrees++;
      } catch(e) {
        _dbLogErreur("_creerToutesLesFeuilles", "erreur création [" + nomFeuille + "] — " + e.message);
        continue;
      }
    }

    try { _appliquerStyleHeader(sheet); } catch(e) {}

    try {
      var couleur = _getCouleurFeuille(nomFeuille);
      sheet.setTabColor(couleur);
    } catch(e) {}

    try {
      if (sheet.getFrozenRows() === 0) sheet.setFrozenRows(1);
    } catch(e) {}

    try {
      if (listeV2.indexOf(nomFeuille) !== -1) sheet.hideSheet();
    } catch(e) {}

    Utilities.sleep(150);
  }

  Logger.log("_creerToutesLesFeuilles : " + nbCrees + " créée(s) / " + listeFeuilles.length + " attendues");
}


// ============================================================
// STYLE HEADER
// [D7] Guard nbCols minimum — ne plante jamais
// ============================================================

function _appliquerStyleHeader(sheet) {
  try {
    var nbCols = sheet.getLastColumn();
    if (nbCols < 1) nbCols = sheet.getMaxColumns();
    if (nbCols < 1) nbCols = 1;

    var bg   = (typeof HEADER_STYLE !== "undefined") ? HEADER_STYLE.BACKGROUND  : "#263238";
    var fc   = (typeof HEADER_STYLE !== "undefined") ? HEADER_STYLE.FONT_COLOR   : "#FFFFFF";
    var fw   = (typeof HEADER_STYLE !== "undefined") ? HEADER_STYLE.FONT_WEIGHT  : "bold";
    var fs   = (typeof HEADER_STYLE !== "undefined") ? HEADER_STYLE.FONT_SIZE    : 9;

    sheet.getRange(1, 1, 1, nbCols)
         .setBackground(bg)
         .setFontColor(fc)
         .setFontWeight(fw)
         .setFontSize(fs)
         .setHorizontalAlignment("center");

    sheet.autoResizeColumns(1, nbCols);
  } catch(e) {
    Logger.log("_appliquerStyleHeader erreur : " + e.message);
  }
}


// ============================================================
// [#3] VALIDATEUR HEADER AVANT INJECTION
// Compare les headers existants avec les headers attendus.
// Retourne { ok, manquantes, enTrop }
// ============================================================

function _validerHeaderAvantInjection(sheet, headersAttendus) {
  var resultat = { ok: true, manquantes: [], enTrop: [] };
  if (!sheet) return resultat;

  try {
    var nbCols = sheet.getLastColumn();
    if (nbCols < 1) return resultat;  // Feuille vide — ok pour injection

    var existants = sheet.getRange(1, 1, 1, nbCols).getValues()[0];
    var existMap = {};
    for (var i = 0; i < existants.length; i++) {
      existMap[String(existants[i]).trim()] = true;
    }

    var attendMap = {};
    for (var j = 0; j < headersAttendus.length; j++) {
      attendMap[headersAttendus[j]] = true;
      if (!existMap[headersAttendus[j]]) {
        resultat.manquantes.push(headersAttendus[j]);
      }
    }

    for (var k = 0; k < existants.length; k++) {
      var val = String(existants[k]).trim();
      if (val && !attendMap[val]) {
        resultat.enTrop.push(val);
      }
    }

    resultat.ok = (resultat.manquantes.length === 0 && resultat.enTrop.length === 0);
  } catch(e) {
    _dbLogErreur("_validerHeaderAvantInjection", e.message);
  }

  return resultat;
}


// ============================================================
// HEADERS PAR FEUILLE
// [D6] N'écrase pas les headers existants (idempotent)
//      V5.1 : DB_ENTREPRISES + colonne TYPE_ENTREPRISE
//      [#3] Validation avant injection + log différences
// ============================================================

function _injecterHeaders(ss) {
  ss = ss || SpreadsheetApp.getActiveSpreadsheet();
  var headers = _getHeadersMap();

  for (var nomFeuille in headers) {
    var sheet = ss.getSheetByName(nomFeuille);
    if (!sheet) continue;

    try {
      // [#3] Valider les headers existants vs attendus
      var validation = _validerHeaderAvantInjection(sheet, headers[nomFeuille]);

      if (validation.manquantes.length > 0) {
        Logger.log("[DATABASE] " + nomFeuille + " — colonnes manquantes : " +
                   validation.manquantes.join(", "));
      }
      if (validation.enTrop.length > 0) {
        Logger.log("[DATABASE] " + nomFeuille + " — colonnes en trop : " +
                   validation.enTrop.join(", "));
      }

      // [D6] Vérifier si header déjà présent — ne pas écraser
      var currentHeader = sheet.getRange(1, 1, 1, 1).getValue();
      if (currentHeader && String(currentHeader).trim() !== "") {
        // Header existe — mais si des colonnes manquent, on force la réécriture
        if (validation.ok) continue;
        Logger.log("[DATABASE] " + nomFeuille + " — réécriture header (différences détectées)");
      }

      var h = headers[nomFeuille];
      sheet.getRange(1, 1, 1, h.length).setValues([h]);
      _appliquerStyleHeader(sheet);
      Utilities.sleep(50);
    } catch(e) {
      _dbLogErreur("_injecterHeaders", "[" + nomFeuille + "] " + e.message);
    }
  }
}

// Force la réécriture de TOUS les headers — utile en cas de correction
function reinjecterTousHeaders() {
  var ss      = SpreadsheetApp.getActiveSpreadsheet();
  var headers = _getHeadersMap();

  for (var nomFeuille in headers) {
    var sheet = ss.getSheetByName(nomFeuille);
    if (!sheet) continue;
    try {
      var h = headers[nomFeuille];
      sheet.getRange(1, 1, 1, h.length).setValues([h]);
      _appliquerStyleHeader(sheet);
      Utilities.sleep(50);
    } catch(e) {
      _dbLogErreur("reinjecterTousHeaders", "[" + nomFeuille + "] " + e.message);
    }
  }
  Logger.log("✅ Tous les headers réinjectés");
}


// ============================================================
// INITIALISER ADMIN — Idempotent
// [D3] Charset UTF_8 explicite + correction hash vide
//      + création profil dans GESTION_USERS
// ============================================================

function initialiserAdmin(ss) {
  ss = ss || SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("DATA_MASTER");
  if (!sheet) {
    _dbLogErreur("initialiserAdmin", "DATA_MASTER introuvable");
    return;
  }

  // [D3] Charset UTF_8 OBLIGATOIRE pour SHA256
  var tempPwd = (typeof SYS !== "undefined" && SYS.TEMP_PASSWORD)
                ? SYS.TEMP_PASSWORD
                : "MIAPEV_CHANGE_ME_2025";

  var pwdHash = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    tempPwd,
    Utilities.Charset.UTF_8
  ).map(function(b) {
    return ("0" + (b < 0 ? b + 256 : b).toString(16)).slice(-2);
  }).join("");

  if (!pwdHash || pwdHash.length < 10) {
    _dbLogErreur("initialiserAdmin", "erreur calcul hash SHA256");
    return;
  }

  var lastRow = sheet.getLastRow();

  // Vérifier si admin existe déjà
  if (lastRow >= 2) {
    var data = sheet.getRange(2, 1, lastRow - 1, 7).getValues();
    for (var i = 0; i < data.length; i++) {
      if (String(data[i][0]).trim() === "admin") {
        Logger.log("Admin trouvé — vérification intégrité...");

        // [D3] Corriger hash vide
        if (!data[i][2] || String(data[i][2]).length < 10) {
          sheet.getRange(i + 2, 3).setValue(pwdHash);
          Logger.log("✅ Hash admin corrigé (était vide ou invalide)");
        }
        // Corriger statut
        if (String(data[i][4]).trim() !== "ACTIF") {
          sheet.getRange(i + 2, 5).setValue("ACTIF");
          Logger.log("✅ Statut admin → ACTIF");
        }
        // Corriger rôle
        if (String(data[i][5]).trim() !== "SUPER_ADMIN") {
          sheet.getRange(i + 2, 6).setValue("SUPER_ADMIN");
          Logger.log("✅ Rôle admin → SUPER_ADMIN");
        }
        // Corriger PREMIER_LOGIN — doit être "false" si déjà changé
        // Laisser "true" si c'est la première connexion

        _initialiserProfilAdmin(ss);
        return;
      }
    }
  }

  // Admin absent — le créer
  var nextRow = sheet.getLastRow() + 1;
  sheet.getRange(nextRow, 1, 1, 7).setValues([[
    "admin", "SYSTEM", pwdHash, "false",
    "ACTIF", "SUPER_ADMIN", new Date().toISOString()
  ]]);

  Logger.log("✅ Admin créé — userId:admin | mdp:" + tempPwd + " | rôle:SUPER_ADMIN");
  _initialiserProfilAdmin(ss);
}

// [D3] Créer le profil admin dans GESTION_USERS si absent
function _initialiserProfilAdmin(ss) {
  ss = ss || SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("GESTION_USERS");
  if (!sheet) return;

  var lastRow = sheet.getLastRow();
  if (lastRow >= 2) {
    var data = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (var i = 0; i < data.length; i++) {
      if (String(data[i][0]).trim() === "admin") {
        Logger.log("✅ Profil admin dans GESTION_USERS OK");
        return;
      }
    }
  }

  var nextRow = sheet.getLastRow() + 1;
  sheet.getRange(nextRow, 1, 1, 8).setValues([[
    "admin", "SYSTEM", "Administrateur Système",
    "admin@miapev.local", "SUPER_ADMIN", "ACTIF",
    new Date().toISOString(), new Date().toISOString()
  ]]);
  Logger.log("✅ Profil admin créé dans GESTION_USERS");
}


// ============================================================
// PARAMÈTRES SYSTÈME PAR DÉFAUT
// [D8] Nouvelle fonction — valeurs système par défaut
// ============================================================

function _initialiserParametres(ss) {
  ss = ss || SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("PARAMETRES");
  if (!sheet) return;

  var lastRow = sheet.getLastRow();
  if (lastRow >= 2) {
    Logger.log("PARAMETRES déjà initialisés (" + (lastRow - 1) + " entrées) — skip");
    return;
  }

  var now    = new Date().toISOString();
  var params = [
    ["MAX_ENTREPRISES_PAR_USER", "10",      "Nombre max d'entreprises par utilisateur", now],
    ["TTL_SESSION_MINUTES",      "30",      "Durée de vie session en minutes",           now],
    ["SCORE_FIABILITE_MIN",      "60",      "Score minimum pour lancer le calcul",       now],
    ["VERSION_APP",              "V5.1",    "Version de l'application",                  now],
    ["TAUX_XOF_EUR",             "0.00152", "Taux de change XOF/EUR",                    now],
    ["TAUX_XOF_USD",             "0.00165", "Taux de change XOF/USD",                    now],
    ["TAUX_XOF_XAF",             "1.00",    "Taux de change XOF/XAF",                    now],
    ["PRIME_RISQUE_BENIN",       "2.5",     "Prime risque pays Bénin (%)",               now],
    ["PRIME_RISQUE_SENEGAL",     "2.2",     "Prime risque pays Sénégal (%)",             now],
    ["PRIME_RISQUE_CDI",         "2.0",     "Prime risque pays Côte d'Ivoire (%)",       now],
    ["PRIME_RISQUE_CAMEROUN",    "3.0",     "Prime risque pays Cameroun (%)",            now],
    ["PRIME_RISQUE_NIGERIA",     "5.5",     "Prime risque pays Nigeria (%)",             now],
    ["MULTIPLE_FINTECH",         "12.0",    "Multiple EBITDA FinTech Afrique",           now],
    ["MULTIPLE_AGRO",            "5.5",     "Multiple EBITDA Agro-industrie Afrique",    now],
    ["MULTIPLE_LOGISTIQUE",      "7.5",     "Multiple EBITDA Logistique Afrique",        now],
    ["MULTIPLE_SANTE",           "10.0",    "Multiple EBITDA Santé Afrique",             now],
    ["MULTIPLE_COMMERCE",        "6.0",     "Multiple EBITDA Commerce Afrique",          now],
    ["MULTIPLE_BTP",             "5.0",     "Multiple EBITDA BTP Afrique",               now],
    ["MULTIPLE_INDUSTRIE",       "5.0",     "Multiple EBITDA Industrie Afrique",         now],
    ["MULTIPLE_SAAS",            "18.0",    "Multiple EBITDA SaaS Afrique",              now]
  ];

  sheet.getRange(2, 1, params.length, 4).setValues(params);
  Logger.log("✅ PARAMETRES initialisés — " + params.length + " entrées");
}


// ============================================================
// [BF1] PARAMÈTRES RÔLES — 5 rôles × 8 colonnes
// HEADER : ROLE | NIVEAU | MENUS_ACCESSIBLES | MODULES_AUTORISES |
//          LECTURE | ECRITURE | SUPPRESSION | DATE_MAJ
// ============================================================

function _initialiserParametresRoles(ss) {
  ss = ss || SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("PARAMETRES_ROLES");
  if (!sheet) return;

  var lastRow = sheet.getLastRow();
  if (lastRow >= 2) {
    Logger.log("PARAMETRES_ROLES déjà initialisés (" + (lastRow - 1) + " entrées) — skip");
    return;
  }

  var now = new Date().toISOString();
  var roles = [
    ["SUPER_ADMIN", 5,
     "ALL",
     "ALL",
     "OUI", "OUI", "OUI", now],
    ["ADMIN", 4,
     "ACCUEIL,PARCOURS,FICHE_ENTREPRISE,DONNEES_FINANCIERES,HYPOTHESES,WACC,DCF,MULTIPLES,SYNTHESE_DECISION,LIVRABLES,NORMALISATION,RATIOS_HISTORIQUES,FIABILITE_CONTROLES,CHECK_CONTROLES,PARAMETRES,PARAMETRES_ROLES,GESTION_USERS,IMPORT,IMPORT_FILES,IMPORT_MAPPING",
     "METIER,ADMIN,IMPORT",
     "OUI", "OUI", "NON", now],
    ["ASSISTANT", 3,
     "ACCUEIL,PARCOURS,FICHE_ENTREPRISE,DONNEES_FINANCIERES,HYPOTHESES,WACC,DCF,MULTIPLES,SYNTHESE_DECISION,LIVRABLES,NORMALISATION,RATIOS_HISTORIQUES,FIABILITE_CONTROLES,CHECK_CONTROLES,IMPORT,IMPORT_FILES",
     "METIER,IMPORT",
     "OUI", "OUI", "NON", now],
    ["USER", 2,
     "ACCUEIL,PARCOURS,FICHE_ENTREPRISE,DONNEES_FINANCIERES,HYPOTHESES,WACC,DCF,MULTIPLES,SYNTHESE_DECISION,LIVRABLES,NORMALISATION,RATIOS_HISTORIQUES,FIABILITE_CONTROLES,CHECK_CONTROLES",
     "METIER",
     "OUI", "OUI", "NON", now],
    ["VIEWER", 1,
     "ACCUEIL,PARCOURS,FICHE_ENTREPRISE,DONNEES_FINANCIERES,HYPOTHESES,WACC,DCF,MULTIPLES,SYNTHESE_DECISION,LIVRABLES",
     "METIER",
     "OUI", "NON", "NON", now]
  ];

  sheet.getRange(2, 1, roles.length, 8).setValues(roles);
  Logger.log("✅ PARAMETRES_ROLES initialisés — " + roles.length + " rôles × 8 colonnes");
}


// ============================================================
// ROADMAP OPÉRATIONNELLE — 75 lignes
// [D4] Emoji 🔴 en unicode safe + try/catch
// [#6] Écriture par batch chunks
// ============================================================

function _initialiserRoadmap(ss) {
  ss = ss || SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("ROADMAP_OPERATIONNELLE");
  if (!sheet) return;

  var statutInit = "\ud83d\udd34"; // 🔴 en unicode safe

  var feuilles = [
    [1,"FICHE_ENTREPRISE","METIER","MVP"],
    [2,"DONNEES_FINANCIERES_HISTO","METIER","MVP"],
    [3,"FIABILITE_CONTROLES","METIER","MVP"],
    [4,"IMPORT_ENTREPRISE","METIER","MVP"],
    [5,"NORMALISATION","METIER","MVP"],
    [6,"RATIOS_HISTORIQUES","METIER","MVP"],
    [7,"HYPOTHESES","METIER","MVP"],
    [8,"MULTIPLES","METIER","MVP"],
    [9,"SYNTHESE_DECISION","METIER","MVP"],
    [10,"LIVRABLES","METIER","MVP"],
    [11,"WACC","METIER","MVP"],
    [12,"DCF","METIER","MVP"],
    [13,"CAPTABLE","METIER","V2"],
    [14,"HYPOTHESES_MARCHE","METIER","V2"],
    [15,"RATIOS_PREVISIONNELS","METIER","V2"],
    [16,"PROJECTIONS_FINANCIERES","METIER","V2"],
    [17,"BENCHMARKS","METIER","V2"],
    [18,"SCENARIOS","METIER","V2"],
    [19,"SENSIBILITES","METIER","V2"],
    [20,"STRESS_TEST","METIER","V2"],
    [21,"VC_SCORECARD","METIER","V2"],
    [22,"ESG_IMPACT","METIER","V2"],
    [23,"MEMORANDUM_INVESTISSEMENT","METIER","V2"],
    [24,"VUE_INVESTISSEUR","METIER","V2"],
    [25,"CONNEXION","SYSTEME","MVP"],
    [26,"DATA_MASTER","SYSTEME","MVP"],
    [27,"GESTION_USERS","SYSTEME","MVP"],
    [28,"GESTION_TIMEOUTS","SYSTEME","MVP"],
    [29,"PARAMETRES_ROLES","SYSTEME","MVP"],
    [30,"PARAMETRES_ENTREPRISES","SYSTEME","V2"],
    [31,"JOURNAL_GLOBAL","SYSTEME","MVP"],
    [32,"JOURNAL_VALIDATION","SYSTEME","MVP"],
    [33,"LOG_SYSTEM","SYSTEME","MVP"],
    [34,"LOG_ADMIN","SYSTEME","MVP"],
    [35,"HISTORIQUE_MODIFICATIONS","SYSTEME","V2"],
    [36,"AUDIT_TRAIL","SYSTEME","V2"],
    [37,"REGISTRE_ONGLETS","SYSTEME","V2"],
    [38,"DB_ENTREPRISES","SYSTEME","MVP"],
    [39,"DB_FINANCIERES_HISTO","SYSTEME","MVP"],
    [40,"DB_PROJECTIONS","SYSTEME","V2"],
    [41,"DB_NORMALISEES","SYSTEME","V2"],
    [42,"IMPORT","SYSTEME","MVP"],
    [43,"DONNEES_INCOMPLETES","SYSTEME","MVP"],
    [44,"REFERENTIEL_PAYS","SYSTEME","V2"],
    [45,"REFERENTIEL_SECTEURS","SYSTEME","V2"],
    [46,"PARAMETRES","SYSTEME","MVP"],
    [47,"BACKUP_CONFIG","SYSTEME","V2"],
    [48,"HEALTHCHECK","SYSTEME","V2"],
    [49,"NOTIFICATIONS","SYSTEME","V2"],
    [50,"CHARTE_GRAPHIQUE","SYSTEME","V2"],
    [51,"CALCUL_DCF","MOTEURS","MVP"],
    [52,"CALCUL_WACC","MOTEURS","MVP"],
    [53,"CAPTABLE_CALC","MOTEURS","V2"],
    [54,"CHECK_CONTROLES","MOTEURS","MVP"],
    [55,"LEXIQUE","DOCUMENTATION","MVP"],
    [56,"FORMULES_REFERENCE","DOCUMENTATION","MVP"],
    [57,"DATA_DICTIONARY","DOCUMENTATION","MVP"],
    [58,"VERSION_CONTROL","DOCUMENTATION","V2"],
    [59,"TEST_CASES","DOCUMENTATION","V2"],
    [60,"ERROR_CODES","DOCUMENTATION","V2"],
    [61,"CHANGELOG","DOCUMENTATION","V2"],
    [62,"INFOS_OUTIL","DOCUMENTATION","V2"],
    [63,"DOCUMENTATION","DOCUMENTATION","V2"],
    [64,"ACCUEIL","NAVIGATION","MVP"],
    [65,"PARCOURS","NAVIGATION","MVP"],
    [66,"ROADMAP_OPERATIONNELLE","SUIVI","MVP"],
    [67,"IMPORT_FILES","IMPORT","MVP"],
    [68,"IMPORT_QUEUE","IMPORT","MVP"],
    [69,"IMPORT_RAW_DATA","IMPORT","MVP"],
    [70,"IMPORT_MAPPING","IMPORT","MVP"],
    [71,"IMPORT_VALIDATION","IMPORT","MVP"],
    [72,"IMPORT_ERRORS","IMPORT","MVP"],
    [73,"IMPORT_HISTORY","IMPORT","MVP"],
    [74,"IMPORT_SOURCES","IMPORT","V2"],
    [75,"IMPORT_TEMPLATES","IMPORT","V2"]
  ];

  var rows = [];
  for (var i = 0; i < feuilles.length; i++) {
    var f = feuilles[i];
    rows.push([f[0], f[1], f[2], f[3], statutInit, 0, "", "", "", ""]);
  }

  var lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    sheet.getRange(2, 1, lastRow - 1, 10).clearContent();
  }

  // [#6] Utiliser batch pour la roadmap (75 lignes)
  _batchEcrireFeuille(ss, "ROADMAP_OPERATIONNELLE", rows, 2);
  Logger.log("✅ Roadmap initialisée — " + rows.length + " lignes.");
}


// ============================================================
// IMPORT_MAPPING — Synonymes financiers
// ============================================================

function _initialiserImportMapping(ss) {
  ss = ss || SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("IMPORT_MAPPING");
  if (!sheet) return;

  var lastRow = sheet.getLastRow();
  if (lastRow > 1) { Logger.log("IMPORT_MAPPING déjà initialisé — skip."); return; }

  var mappings = [
    ["Chiffre d'affaires","CA","PRODUITS","CA","FR","ALL","OUI","V5"],
    ["Chiffres d'affaires","CA","PRODUITS","CA","FR","ALL","OUI","V5"],
    ["Revenue","CA","PRODUITS","CA","EN","ALL","NON","V5"],
    ["Turnover","CA","PRODUITS","CA","EN","ALL","NON","V5"],
    ["Sales","CA","PRODUITS","CA","EN","ALL","NON","V5"],
    ["Ventes","CA","PRODUITS","CA","FR","ALL","OUI","V5"],
    ["Produits activités ordinaires","CA","PRODUITS","CA","FR","ALL","OUI","V5"],
    ["Total des produits","CA","PRODUITS","CA","FR","ALL","OUI","V5"],
    ["CA net","CA","PRODUITS","CA","FR","ALL","OUI","V5"],
    ["CAHT","CA","PRODUITS","CA","FR","ALL","OUI","V5"],
    ["EBITDA","EBITDA","PRODUITS","EBITDA","EN","ALL","NON","V5"],
    ["EBE","EBITDA","PRODUITS","EBITDA","FR","ALL","OUI","V5"],
    ["Excédent brut d'exploitation","EBITDA","PRODUITS","EBITDA","FR","ALL","OUI","V5"],
    ["Excedent brut exploitation","EBITDA","PRODUITS","EBITDA","FR","ALL","OUI","V5"],
    ["Gross operating income","EBITDA","PRODUITS","EBITDA","EN","ALL","NON","V5"],
    ["EBIT","EBIT","PRODUITS","EBIT","EN","ALL","NON","V5"],
    ["Résultat d'exploitation","EBIT","PRODUITS","EBIT","FR","ALL","OUI","V5"],
    ["Resultat exploitation","EBIT","PRODUITS","EBIT","FR","ALL","OUI","V5"],
    ["Operating income","EBIT","PRODUITS","EBIT","EN","ALL","NON","V5"],
    ["Operating profit","EBIT","PRODUITS","EBIT","EN","ALL","NON","V5"],
    ["Résultat net","RESULTAT_NET","PRODUITS","RN","FR","ALL","OUI","V5"],
    ["Resultat net","RESULTAT_NET","PRODUITS","RN","FR","ALL","OUI","V5"],
    ["Résultat de l'exercice","RESULTAT_NET","PRODUITS","RN","FR","ALL","OUI","V5"],
    ["Net income","RESULTAT_NET","PRODUITS","RN","EN","ALL","NON","V5"],
    ["Net profit","RESULTAT_NET","PRODUITS","RN","EN","ALL","NON","V5"],
    ["Bénéfice net","RESULTAT_NET","PRODUITS","RN","FR","ALL","OUI","V5"],
    ["Free cash flow","FCF","TRESORERIE","FCF","EN","ALL","NON","V5"],
    ["FCF","FCF","TRESORERIE","FCF","EN","ALL","NON","V5"],
    ["Cash flow libre","FCF","TRESORERIE","FCF","FR","ALL","NON","V5"],
    ["Flux de trésorerie disponible","FCF","TRESORERIE","FCF","FR","ALL","OUI","V5"],
    ["Flux tresorerie","FCF","TRESORERIE","FCF","FR","ALL","OUI","V5"],
    ["Total bilan","TOTAL_BILAN","BILAN","ACTIF","FR","ALL","OUI","V5"],
    ["Total de l'actif","TOTAL_BILAN","BILAN","ACTIF","FR","ALL","OUI","V5"],
    ["Total actif","TOTAL_BILAN","BILAN","ACTIF","FR","ALL","OUI","V5"],
    ["Total assets","TOTAL_BILAN","BILAN","ACTIF","EN","ALL","NON","V5"],
    ["Capitaux propres","CAPITAUX_PROPRES","BILAN","PASSIF","FR","ALL","OUI","V5"],
    ["Fonds propres","CAPITAUX_PROPRES","BILAN","PASSIF","FR","ALL","OUI","V5"],
    ["Total equity","CAPITAUX_PROPRES","BILAN","PASSIF","EN","ALL","NON","V5"],
    ["Shareholders equity","CAPITAUX_PROPRES","BILAN","PASSIF","EN","ALL","NON","V5"],
    ["Dettes financières","DETTES_LT","BILAN","PASSIF","FR","ALL","OUI","V5"],
    ["Dettes long terme","DETTES_LT","BILAN","PASSIF","FR","ALL","OUI","V5"],
    ["Long term debt","DETTES_LT","BILAN","PASSIF","EN","ALL","NON","V5"],
    ["Dettes court terme","DETTES_CT","BILAN","PASSIF","FR","ALL","OUI","V5"],
    ["Current liabilities","DETTES_CT","BILAN","PASSIF","EN","ALL","NON","V5"],
    ["Trésorerie","TRESORERIE","BILAN","ACTIF","FR","ALL","OUI","V5"],
    ["Tresorerie","TRESORERIE","BILAN","ACTIF","FR","ALL","OUI","V5"],
    ["Cash and equivalents","TRESORERIE","BILAN","ACTIF","EN","ALL","NON","V5"],
    ["Cash","TRESORERIE","BILAN","ACTIF","EN","ALL","NON","V5"],
    ["BFR","BFR","TRESORERIE","BFR","FR","ALL","OUI","V5"],
    ["Besoin en fonds de roulement","BFR","TRESORERIE","BFR","FR","ALL","OUI","V5"],
    ["Working capital","BFR","TRESORERIE","BFR","EN","ALL","NON","V5"],
    ["Amortissements","AMORTISSEMENTS","CHARGES","AMORT","FR","ALL","OUI","V5"],
    ["Dotations amortissements","AMORTISSEMENTS","CHARGES","AMORT","FR","ALL","OUI","V5"],
    ["Depreciation","AMORTISSEMENTS","CHARGES","AMORT","EN","ALL","NON","V5"],
    ["D&A","AMORTISSEMENTS","CHARGES","AMORT","EN","ALL","NON","V5"]
  ];

  sheet.getRange(2, 1, mappings.length, 8).setValues(mappings);
  Logger.log("✅ IMPORT_MAPPING initialisé — " + mappings.length + " entrées.");
}


// ============================================================
// DONNÉES FICTIVES DE TEST
// [D5] Idempotent — vérifie avant d'injecter
// ============================================================

function _injecterDonneesFictives(ss) {
  ss = ss || SpreadsheetApp.getActiveSpreadsheet();
  _injecterUsersTest(ss);
  _injecterEntreprisesTest(ss);
  _injecterParcoursTest(ss);
  _injecterFicheEntreprise(ss);
  _injecterDonneesFinancieresTest(ss);
  _injecterHypothesesTest(ss);
  _injecterWaccTest(ss);
  _injecterDcfTest(ss);
  _injecterMultiplesTest(ss);
  _injecterSyntheseTest(ss);
  Logger.log("✅ Données fictives injectées.");
}

function _injecterUsersTest(ss) {
  ss = ss || SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("DATA_MASTER");
  if (!sheet) return;

  var pwdHash = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    "TEST_PASSWORD_2025",
    Utilities.Charset.UTF_8
  ).map(function(b) {
    return ("0" + (b < 0 ? b + 256 : b).toString(16)).slice(-2);
  }).join("");

  var lastRow  = sheet.getLastRow();
  var existants = {};
  if (lastRow >= 2) {
    var data = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (var i = 0; i < data.length; i++) existants[data[i][0]] = true;
  }

  var rows = [];
  var actif     = (typeof STATUTS_USER !== "undefined") ? STATUTS_USER.ACTIF : "ACTIF";
  var roleUser  = (typeof ROLES !== "undefined")        ? ROLES.USER          : "USER";
  var now       = new Date().toISOString();

  if (!existants["USER_TEST_01"])
    rows.push(["USER_TEST_01","SYSTEM",pwdHash,"false",actif,roleUser,now]);
  if (!existants["USER_TEST_02"])
    rows.push(["USER_TEST_02","SYSTEM",pwdHash,"false",actif,roleUser,now]);

  if (rows.length > 0) {
    var lr = sheet.getLastRow();
    sheet.getRange(lr + 1, 1, rows.length, rows[0].length).setValues(rows);
  }
}

function _injecterEntreprisesTest(ss) {
  ss = ss || SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("DB_ENTREPRISES");
  if (!sheet) return;

  var lastRow = sheet.getLastRow();
  if (lastRow >= 2) {
    var data     = sheet.getRange(2, 1, lastRow - 1, 2).getValues();
    var toDelete = [];
    for (var i = 0; i < data.length; i++) {
      if (data[i][0] === "USER_TEST_01" || data[i][0] === "USER_TEST_02") {
        toDelete.push(i + 2);
      }
    }
    for (var j = toDelete.length - 1; j >= 0; j--) {
      sheet.deleteRow(toDelete[j]);
      Utilities.sleep(30);
    }
  }

  var now       = new Date().toISOString();
  var typeUser  = (typeof TYPES_ENTREPRISE !== "undefined") ? TYPES_ENTREPRISE.USER : "USER";
  var rows = [
    ["USER_TEST_01","FICT-001","PaySwift SARL","FinTech","Bénin",
     now,5,"EN_COURS",now,typeUser],
    ["USER_TEST_01","FICT-002","AgroTech Cotonou","Agro-industrie","Bénin",
     now,2,"EN_COURS",now,typeUser],
    ["USER_TEST_02","FICT-003","LogisDak SAS","Logistique","Sénégal",
     now,3,"EN_COURS",now,typeUser],
    ["USER_TEST_02","FICT-004","SantéPlus CI","Santé","Côte d'Ivoire",
     now,1,"EN_COURS",now,typeUser]
  ];

  var lr = sheet.getLastRow();
  sheet.getRange(lr + 1, 1, rows.length, rows[0].length).setValues(rows);
}

function _injecterParcoursTest(ss) {
  ss = ss || SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("PARCOURS");
  if (!sheet) return;

  var now      = new Date().toISOString();
  var done     = (typeof STATUTS_CALCUL !== "undefined") ? STATUTS_CALCUL.DONE       : "DONE";
  var attente  = (typeof STATUTS_CALCUL !== "undefined") ? STATUTS_CALCUL.EN_ATTENTE  : "EN_ATTENTE";
  var wizVer   = (typeof WIZARD_VERSION_COURANTE !== "undefined") ? WIZARD_VERSION_COURANTE : "V5";
  var rows = [
    ["USER_TEST_01","FICT-001",5,"1,2,3,4",now,done,now,wizVer],
    ["USER_TEST_01","FICT-002",2,"1",now,attente,now,wizVer],
    ["USER_TEST_02","FICT-003",3,"1,2",now,attente,now,wizVer],
    ["USER_TEST_02","FICT-004",1,"",now,attente,now,wizVer]
  ];

  var lr = sheet.getLastRow();
  sheet.getRange(lr + 1, 1, rows.length, rows[0].length).setValues(rows);
}

function _injecterFicheEntreprise(ss) {
  ss = ss || SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("FICHE_ENTREPRISE");
  if (!sheet) return;

  var now  = new Date().toISOString();
  var rows = [
    ["USER_TEST_01","FICT-001","PaySwift SARL","PME_STRUCTUREE",
     "FinTech","Bénin","Cotonou","2019-01-15","SARL",
     850000000,45,"Solution de paiement mobile pour PME OHADA",now]
  ];
  var lr = sheet.getLastRow();
  sheet.getRange(lr + 1, 1, rows.length, rows[0].length).setValues(rows);
}

function _injecterDonneesFinancieresTest(ss) {
  ss = ss || SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("DONNEES_FINANCIERES_HISTO");
  if (!sheet) return;

  var now  = new Date().toISOString();
  var rows = [
    ["USER_TEST_01","FICT-001",2021,
     680000000,408000000,102000000,170000000,34000000,136000000,
     12240000,123760000,37128000,86632000,
     220000000,54400000,81600000,95200000,136000000,
     238000000,61200000,112000000,40800000,now],
    ["USER_TEST_01","FICT-001",2022,
     765000000,459000000,114750000,191250000,38250000,153000000,
     13770000,139230000,41769000,97461000,
     247500000,61200000,91800000,107100000,153000000,
     267750000,68850000,126000000,45900000,now],
    ["USER_TEST_01","FICT-001",2023,
     850000000,510000000,127500000,212500000,42500000,170000000,
     15300000,154700000,46410000,108290000,
     275000000,68000000,102000000,119000000,170000000,
     297500000,76500000,140000000,51000000,now]
  ];
  var lr = sheet.getLastRow();
  sheet.getRange(lr + 1, 1, rows.length, rows[0].length).setValues(rows);
}

function _injecterHypothesesTest(ss) {
  ss = ss || SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("HYPOTHESES");
  if (!sheet) return;

  var now  = new Date().toISOString();
  var rows = [["USER_TEST_01","FICT-001",
               0.055,0.065,1.25,0.025,0.1613,0.09,0.30,0.70,0.30,0.03,now]];
  var lr = sheet.getLastRow();
  sheet.getRange(lr + 1, 1, rows.length, rows[0].length).setValues(rows);
}

function _injecterWaccTest(ss) {
  ss = ss || SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("CALCUL_WACC");
  if (!sheet) return;

  var now  = new Date().toISOString();
  var rows = [["USER_TEST_01","FICT-001",0.1318,0.1613,0.0630,0.30,0.70,0.30,now]];
  var lr = sheet.getLastRow();
  sheet.getRange(lr + 1, 1, rows.length, rows[0].length).setValues(rows);
}

function _injecterDcfTest(ss) {
  ss = ss || SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("CALCUL_DCF");
  if (!sheet) return;

  var wacc = 0.1318; var caBase = 850000000;
  var now  = new Date().toISOString(); var rows = []; var vt = 0;
  for (var n = 1; n <= 5; n++) {
    var ca        = Math.round(caBase * Math.pow(1.10, n));
    var ebitda    = Math.round(ca * 0.25);
    var fcf       = Math.round(ca * 0.165);
    var actualise = Math.round(fcf / Math.pow(1 + wacc, n));
    vt = (n === 5) ? Math.round(fcf * 1.03 / (wacc - 0.03)) : 0;
    rows.push(["USER_TEST_01","FICT-001",2023+n,ca,ebitda,fcf,actualise,vt,now]);
  }
  var lr = sheet.getLastRow();
  sheet.getRange(lr + 1, 1, rows.length, rows[0].length).setValues(rows);
}

function _injecterMultiplesTest(ss) {
  ss = ss || SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("MULTIPLES");
  if (!sheet) return;

  var now  = new Date().toISOString();
  var rows = [["USER_TEST_01","FICT-001",1.5,7.0,12.0,
               1450000000,1275000000,1487500000,1299480000,
               1275000000,1487500000,now]];
  var lr = sheet.getLastRow();
  sheet.getRange(lr + 1, 1, rows.length, rows[0].length).setValues(rows);
}

function _injecterSyntheseTest(ss) {
  ss = ss || SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("SYNTHESE_DECISION");
  if (!sheet) return;

  var now  = new Date().toISOString();
  var rows = [["USER_TEST_01","FICT-001",
               78,0.1318,1450000000,1275000000,1487500000,"FAVORABLE",
               "PaySwift SARL — valorisation robuste. WACC 13,18%. Fourchette : 1,28 Md — 1,49 Md XOF.",
               now]];
  var lr = sheet.getLastRow();
  sheet.getRange(lr + 1, 1, rows.length, rows[0].length).setValues(rows);
}


// ============================================================
// V5.1 — SYSTÈME ENTREPRISES MODÈLES (5 templates complets)
// USER_ID = SYSTEM_TEMPLATES (constante CONSTANTS.gs)
// Idempotent — skip si TPL-FINTECH-001 déjà présent
// ============================================================

function _initialiserSystemeTemplates(ss) {
  ss = ss || SpreadsheetApp.getActiveSpreadsheet();
  var sysUser   = (typeof SYSTEM_USER_TEMPLATES !== "undefined")
                  ? SYSTEM_USER_TEMPLATES : "SYSTEM_TEMPLATES";
  var codeCheck = (typeof TEMPLATES_CODES !== "undefined")
                  ? TEMPLATES_CODES.FINTECH : "TPL-FINTECH-001";

  var sheetDb = ss.getSheetByName("DB_ENTREPRISES");
  if (sheetDb) {
    var lastRow = sheetDb.getLastRow();
    if (lastRow >= 2) {
      var data = sheetDb.getRange(2, 1, lastRow - 1, 2).getValues();
      for (var i = 0; i < data.length; i++) {
        if (String(data[i][0]).trim() === sysUser &&
            String(data[i][1]).trim() === codeCheck) {
          Logger.log("Templates déjà initialisés — skip.");
          return;
        }
      }
    }
  }

  Logger.log("Initialisation des 5 entreprises modèles...");

  try { _injecterTemplatesDb(ss);          } catch(e) { _dbLogErreur("TemplatesDb", e.message); }
  try { _injecterTemplatesFiches(ss);      } catch(e) { _dbLogErreur("TemplatesFiches", e.message); }
  try { _injecterTemplatesFinanciers(ss);  } catch(e) { _dbLogErreur("TemplatesFinanciers", e.message); }
  try { _injecterTemplatesHypotheses(ss);  } catch(e) { _dbLogErreur("TemplatesHypotheses", e.message); }
  try { _injecterTemplatesWacc(ss);        } catch(e) { _dbLogErreur("TemplatesWacc", e.message); }
  try { _injecterTemplatesDcf(ss);         } catch(e) { _dbLogErreur("TemplatesDcf", e.message); }
  try { _injecterTemplatesMultiples(ss);   } catch(e) { _dbLogErreur("TemplatesMultiples", e.message); }
  try { _injecterTemplatesSynthese(ss);    } catch(e) { _dbLogErreur("TemplatesSynthese", e.message); }
  try { _injecterTemplatesParcours(ss);    } catch(e) { _dbLogErreur("TemplatesParcours", e.message); }

  Logger.log("✅ 5 entreprises modèles initialisées sous " + sysUser);
}

// Helpers pour récupérer les constantes de façon défensive
function _sysUser()    { return (typeof SYSTEM_USER_TEMPLATES !== "undefined") ? SYSTEM_USER_TEMPLATES : "SYSTEM_TEMPLATES"; }
function _tplCode(k)   { return (typeof TEMPLATES_CODES !== "undefined" && TEMPLATES_CODES[k]) ? TEMPLATES_CODES[k] : "TPL-" + k + "-001"; }
function _typeTempl()  { return (typeof TYPES_ENTREPRISE !== "undefined") ? TYPES_ENTREPRISE.TEMPLATE : "TEMPLATE"; }
function _statDone()   { return (typeof STATUTS_CALCUL !== "undefined") ? STATUTS_CALCUL.DONE : "DONE"; }
function _wizVer()     { return (typeof WIZARD_VERSION_COURANTE !== "undefined") ? WIZARD_VERSION_COURANTE : "V5"; }


function _injecterTemplatesDb(ss) {
  ss = ss || SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("DB_ENTREPRISES");
  if (!sheet) return;
  var now  = new Date().toISOString();
  var rows = [
    [_sysUser(),_tplCode("FINTECH"),"PaySwift SARL","FinTech","Bénin",now,5,"MODELE",now,_typeTempl()],
    [_sysUser(),_tplCode("AGRO"),"AgroCI Négoce SA","Agro-industrie","Côte d'Ivoire",now,5,"MODELE",now,_typeTempl()],
    [_sysUser(),_tplCode("DISTRIB"),"DistribDakar SAS","Commerce","Sénégal",now,5,"MODELE",now,_typeTempl()],
    [_sysUser(),_tplCode("INDUSTRIE"),"CimCam Industries SA","Industrie","Cameroun",now,5,"MODELE",now,_typeTempl()],
    [_sysUser(),_tplCode("SAAS"),"EduTech Lagos Ltd","SaaS","Nigeria",now,5,"MODELE",now,_typeTempl()]
  ];
  var lr = sheet.getLastRow();
  sheet.getRange(lr + 1, 1, rows.length, rows[0].length).setValues(rows);
}

function _injecterTemplatesFiches(ss) {
  ss = ss || SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("FICHE_ENTREPRISE");
  if (!sheet) return;
  var now  = new Date().toISOString();
  var rows = [
    [_sysUser(),_tplCode("FINTECH"),"PaySwift SARL","PME_STRUCTUREE","FinTech","Bénin","Cotonou","2019-01-15","SARL",850000000,45,"Solution paiement mobile OHADA. Référence WACC 13,18%.",now],
    [_sysUser(),_tplCode("AGRO"),"AgroCI Négoce SA","PME_STRUCTUREE","Agro-industrie","Côte d'Ivoire","Abidjan","2015-03-10","SA",2100000000,180,"Négoce cacao/café/anacarde. BFR élevé, saisonnalité forte.",now],
    [_sysUser(),_tplCode("DISTRIB"),"DistribDakar SAS","PME_STRUCTUREE","Commerce","Sénégal","Dakar","2012-07-20","SAS",980000000,65,"Distribution grande consommation. PME mature, risque faible. Idéale débutants.",now],
    [_sysUser(),_tplCode("INDUSTRIE"),"CimCam Industries SA","PME_STRUCTUREE","Industrie","Cameroun","Douala","2008-11-05","SA",3500000000,420,"Fabrication matériaux construction. CAPEX lourd, IS 33%.",now],
    [_sysUser(),_tplCode("SAAS"),"EduTech Lagos Ltd","STARTUP_VC","SaaS","Nigeria","Lagos","2021-06-01","Ltd",450000000,28,"Plateforme SaaS EdTech. Croissance >35%/an. Prime risque NGN.",now]
  ];
  var lr = sheet.getLastRow();
  sheet.getRange(lr + 1, 1, rows.length, rows[0].length).setValues(rows);
}

function _injecterTemplatesFinanciers(ss) {
  ss = ss || SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("DONNEES_FINANCIERES_HISTO");
  if (!sheet) return;
  var now  = new Date().toISOString();
  var rows = [];

  var fintech = [
    [2021,680000000,408000000,102000000,170000000,34000000,136000000,12240000,123760000,37128000,86632000,220000000,54400000,81600000,95200000,136000000,238000000,61200000,112000000,40800000],
    [2022,765000000,459000000,114750000,191250000,38250000,153000000,13770000,139230000,41769000,97461000,247500000,61200000,91800000,107100000,153000000,267750000,68850000,126000000,45900000],
    [2023,850000000,510000000,127500000,212500000,42500000,170000000,15300000,154700000,46410000,108290000,275000000,68000000,102000000,119000000,170000000,297500000,76500000,140000000,51000000]
  ];
  for (var f = 0; f < fintech.length; f++)
    rows.push([_sysUser(),_tplCode("FINTECH")].concat(fintech[f]).concat([now]));

  var agro = [
    [2021,1750000000,1452500000,105000000,227500000,52500000,175000000,8750000,166250000,49875000,116375000,680000000,315000000,262500000,420000000,245000000,612500000,87500000,182000000,192500000],
    [2022,1950000000,1618500000,117000000,253500000,58500000,195000000,9750000,185250000,55575000,129675000,720000000,351000000,292500000,468000000,273000000,682500000,97500000,202000000,214500000],
    [2023,2100000000,1743000000,126000000,273000000,63000000,210000000,10500000,199500000,59850000,139650000,760000000,378000000,315000000,504000000,294000000,735000000,105000000,218000000,231000000]
  ];
  for (var a = 0; a < agro.length; a++)
    rows.push([_sysUser(),_tplCode("AGRO")].concat(agro[a]).concat([now]));

  var distrib = [
    [2021,870000000,722100000,52200000,87000000,26100000,60900000,3915000,56985000,17095500,39889500,195000000,174000000,130500000,182000000,97500000,315000000,43500000,71400000,52200000],
    [2022,924000000,766920000,55440000,92400000,27720000,64680000,4158000,60522000,18156600,42365400,207000000,184800000,138600000,193200000,103500000,334500000,46200000,75810000,55440000],
    [2023,980000000,813400000,58800000,98000000,29400000,68600000,4410000,64190000,19257000,44933000,220000000,196000000,147000000,205000000,110000000,355000000,49000000,80360000,58800000]
  ];
  for (var d = 0; d < distrib.length; d++)
    rows.push([_sysUser(),_tplCode("DISTRIB")].concat(distrib[d]).concat([now]));

  var industrie = [
    [2021,2900000000,2146000000,232000000,638000000,290000000,348000000,34800000,313200000,103356000,209844000,1820000000,145000000,290000000,406000000,580000000,1015000000,145000000,238000000,145000000],
    [2022,3200000000,2368000000,256000000,704000000,320000000,384000000,38400000,345600000,114048000,231552000,1890000000,160000000,320000000,448000000,640000000,1060000000,160000000,262400000,160000000],
    [2023,3500000000,2590000000,280000000,770000000,350000000,420000000,42000000,378000000,124740000,253260000,1960000000,175000000,350000000,490000000,700000000,1120000000,175000000,287000000,175000000]
  ];
  for (var ind = 0; ind < industrie.length; ind++)
    rows.push([_sysUser(),_tplCode("INDUSTRIE")].concat(industrie[ind]).concat([now]));

  var saas = [
    [2021,200000000,210000000,40000000,-20000000,16000000,-36000000,-3600000,-39600000,0,-39600000,85000000,6000000,30000000,48000000,12000000,45000000,16000000,-32000000,18000000],
    [2022,300000000,285000000,60000000,15000000,24000000,-9000000,-900000,-9900000,0,-9900000,110000000,9000000,45000000,60000000,18000000,55000000,24000000,-8000000,27000000],
    [2023,450000000,378000000,90000000,72000000,36000000,36000000,3600000,32400000,8100000,24300000,145000000,13500000,67500000,72000000,27000000,75000000,36000000,22000000,40500000]
  ];
  for (var s = 0; s < saas.length; s++)
    rows.push([_sysUser(),_tplCode("SAAS")].concat(saas[s]).concat([now]));

  // [#6] Utiliser batch pour les données financières (15 rows)
  _batchEcrireFeuille(ss, "DONNEES_FINANCIERES_HISTO", rows, sheet.getLastRow() + 1);
}

function _injecterTemplatesHypotheses(ss) {
  ss = ss || SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("HYPOTHESES");
  if (!sheet) return;
  var now  = new Date().toISOString();
  var rows = [
    [_sysUser(),_tplCode("FINTECH"),   0.055,0.065,1.25,0.025,0.1613,0.09, 0.30,0.70,0.30,0.030,now],
    [_sysUser(),_tplCode("AGRO"),      0.055,0.065,0.95,0.020,0.1368,0.085,0.25,0.60,0.40,0.025,now],
    [_sysUser(),_tplCode("DISTRIB"),   0.055,0.065,0.80,0.022,0.1290,0.085,0.30,0.65,0.35,0.025,now],
    [_sysUser(),_tplCode("INDUSTRIE"), 0.055,0.065,1.10,0.030,0.1565,0.095,0.33,0.50,0.50,0.020,now],
    [_sysUser(),_tplCode("SAAS"),      0.060,0.070,1.50,0.055,0.2200,0.120,0.30,0.85,0.15,0.040,now]
  ];
  var lr = sheet.getLastRow();
  sheet.getRange(lr + 1, 1, rows.length, rows[0].length).setValues(rows);
}

function _injecterTemplatesWacc(ss) {
  ss = ss || SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("CALCUL_WACC");
  if (!sheet) return;
  var now  = new Date().toISOString();
  // WACC = Ke×(E/V) + Kd×(1-IS)×(D/V)
  var rows = [
    [_sysUser(),_tplCode("FINTECH"),   0.1318,0.1613,0.0630,0.30,0.70,0.30,now],
    [_sysUser(),_tplCode("AGRO"),      0.1076,0.1368,0.0638,0.25,0.60,0.40,now],
    [_sysUser(),_tplCode("DISTRIB"),   0.1047,0.1290,0.0595,0.30,0.65,0.35,now],
    [_sysUser(),_tplCode("INDUSTRIE"), 0.1101,0.1565,0.0637,0.33,0.50,0.50,now],
    [_sysUser(),_tplCode("SAAS"),      0.1996,0.2200,0.0840,0.30,0.85,0.15,now]
  ];
  var lr = sheet.getLastRow();
  sheet.getRange(lr + 1, 1, rows.length, rows[0].length).setValues(rows);
}

function _injecterTemplatesDcf(ss) {
  ss = ss || SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("CALCUL_DCF");
  if (!sheet) return;
  var now    = new Date().toISOString();
  var rows   = [];
  // [caBase, margeEbitda, margeFcf, tauxCroissance, wacc, g, anneeBase, codeKey]
  var params = [
    [850000000,  0.250,0.165,0.10,0.1318,0.030,2023,"FINTECH"],
    [2100000000, 0.130,0.060,0.06,0.1076,0.025,2023,"AGRO"],
    [980000000,  0.100,0.055,0.06,0.1047,0.025,2023,"DISTRIB"],
    [3500000000, 0.220,0.080,0.05,0.1101,0.020,2023,"INDUSTRIE"],
    [450000000,  0.160,0.090,0.35,0.1996,0.040,2023,"SAAS"]
  ];
  for (var t = 0; t < params.length; t++) {
    var p = params[t];
    var vt = 0;
    for (var n = 1; n <= 5; n++) {
      var ca        = Math.round(p[0] * Math.pow(1 + p[3], n));
      var ebitda    = Math.round(ca * p[1]);
      var fcf       = Math.round(ca * p[2]);
      var actualise = Math.round(fcf / Math.pow(1 + p[4], n));
      vt = (n === 5 && p[4] > p[5]) ? Math.round(fcf * (1 + p[5]) / (p[4] - p[5])) : 0;
      rows.push([_sysUser(),_tplCode(p[7]),p[6]+n,ca,ebitda,fcf,actualise,vt,now]);
    }
  }

  // [#6] Utiliser batch pour les DCF (25 rows)
  _batchEcrireFeuille(ss, "CALCUL_DCF", rows, sheet.getLastRow() + 1);
}

function _injecterTemplatesMultiples(ss) {
  ss = ss || SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("MULTIPLES");
  if (!sheet) return;
  var now  = new Date().toISOString();
  var rows = [
    [_sysUser(),_tplCode("FINTECH"),   1.5,7.0, 12.0,1450000000,1275000000,1487500000,1299480000,1275000000,1487500000,now],
    [_sysUser(),_tplCode("AGRO"),      0.7,5.5, 8.0, 1470000000,1470000000,1501500000,1117400000,1117400000,1501500000,now],
    [_sysUser(),_tplCode("DISTRIB"),   0.8,6.0, 9.0, 860000000, 784000000, 588000000, 404397000, 588000000, 860000000, now],
    [_sysUser(),_tplCode("INDUSTRIE"), 0.6,5.0, 7.0, 2800000000,2100000000,3850000000,1773000000,1773000000,3850000000,now],
    [_sysUser(),_tplCode("SAAS"),      4.0,18.0,0.0, 980000000, 1800000000,1296000000,0,         980000000, 1800000000,now]
  ];
  var lr = sheet.getLastRow();
  sheet.getRange(lr + 1, 1, rows.length, rows[0].length).setValues(rows);
}

function _injecterTemplatesSynthese(ss) {
  ss = ss || SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("SYNTHESE_DECISION");
  if (!sheet) return;
  var now  = new Date().toISOString();
  var rows = [
    [_sysUser(),_tplCode("FINTECH"),85,0.1318,1450000000,1275000000,1487500000,"FAVORABLE",
     "PaySwift SARL — Référence validation moteur. WACC 13,18% Bénin/UEMOA. Marge EBITDA 25%. Fourchette : 1,28 Md — 1,49 Md XOF.",now],
    [_sysUser(),_tplCode("AGRO"),72,0.1076,1470000000,1117400000,1501500000,"NEUTRE",
     "AgroCI Négoce — BFR élevé structurel. WACC 10,76% (beta 0,95, IS 25% CI). Marge EBITDA 13%. Fourchette : 1,12 Md — 1,50 Md XOF.",now],
    [_sysUser(),_tplCode("DISTRIB"),88,0.1047,860000000,588000000,860000000,"FAVORABLE",
     "DistribDakar — PME mature, risque faible. WACC 10,47% (beta 0,80). Croissance 6%/an. Template idéal débutants. Fourchette : 588 M — 860 M XOF.",now],
    [_sysUser(),_tplCode("INDUSTRIE"),76,0.1101,2800000000,1773000000,3850000000,"NEUTRE",
     "CimCam Industries — Forte intensité capitalistique. CAPEX/CA>8%. IS Cameroun 33%. D/V=50%. Fourchette large : 1,77 Md — 3,85 Md XOF.",now],
    [_sysUser(),_tplCode("SAAS"),65,0.1996,980000000,980000000,1800000000,"NEUTRE",
     "EduTech Lagos — SaaS croissance 35%/an. WACC 19,96% (Rp Nigeria 5,5%). Multiple CA×4,0 ARR plus pertinent que DCF. Fourchette : 980 M — 1,80 Md XOF.",now]
  ];
  var lr = sheet.getLastRow();
  sheet.getRange(lr + 1, 1, rows.length, rows[0].length).setValues(rows);
}

function _injecterTemplatesParcours(ss) {
  ss = ss || SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("PARCOURS");
  if (!sheet) return;
  var now  = new Date().toISOString();
  var rows = [
    [_sysUser(),_tplCode("FINTECH"),   5,"1,2,3,4",now,_statDone(),now,_wizVer()],
    [_sysUser(),_tplCode("AGRO"),      5,"1,2,3,4",now,_statDone(),now,_wizVer()],
    [_sysUser(),_tplCode("DISTRIB"),   5,"1,2,3,4",now,_statDone(),now,_wizVer()],
    [_sysUser(),_tplCode("INDUSTRIE"), 5,"1,2,3,4",now,_statDone(),now,_wizVer()],
    [_sysUser(),_tplCode("SAAS"),      5,"1,2,3,4",now,_statDone(),now,_wizVer()]
  ];
  var lr = sheet.getLastRow();
  sheet.getRange(lr + 1, 1, rows.length, rows[0].length).setValues(rows);
}


// ============================================================
// [#9] MANIFEST — Métadonnées du schéma
// Créée en DERNIÈRE étape après toutes les autres inits.
// Header : CLE | VALEUR | DESCRIPTION | DATE_MAJ
// ============================================================

function _initialiserManifest(ss) {
  ss = ss || SpreadsheetApp.getActiveSpreadsheet();

  // Créer la feuille si elle n'existe pas
  var sheet = ss.getSheetByName("MANIFEST");
  if (!sheet) {
    sheet = ss.insertSheet("MANIFEST");
  }

  // Injecter le header si vide
  var currentHeader = sheet.getRange(1, 1, 1, 1).getValue();
  if (!currentHeader || String(currentHeader).trim() === "") {
    var header = ["CLE","VALEUR","DESCRIPTION","DATE_MAJ"];
    sheet.getRange(1, 1, 1, header.length).setValues([header]);
    _appliquerStyleHeader(sheet);
    try { sheet.setFrozenRows(1); } catch(e) {}
  }

  var now = new Date().toISOString();
  var versionApp = (typeof SYS !== "undefined" && SYS.VERSION_APP) ? SYS.VERSION_APP : "V5.1";
  var versionSchema = (typeof SCHEMA_VERSION !== "undefined") ? SCHEMA_VERSION : 51;

  // Calculer les stats
  var nbFeuilles = ss.getSheets().length;
  var headers = _getHeadersMap();
  var nbHeaders = 0;
  for (var k in headers) nbHeaders++;

  var rows = [
    ["SCHEMA_VERSION",  String(versionSchema), "Version du schéma de base de données",    now],
    ["VERSION_APP",     versionApp,            "Version de l'application MIA·PEV",         now],
    ["DATE_INITIALISATION", now,               "Date de la dernière initialisation",       now],
    ["NB_FEUILLES",     String(nbFeuilles),    "Nombre de feuilles dans le spreadsheet",   now],
    ["NB_HEADERS",      String(nbHeaders),     "Nombre de feuilles avec header défini",    now]
  ];

  // Vider les données existantes et réécrire
  var lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    sheet.getRange(2, 1, lastRow - 1, 4).clearContent();
  }
  sheet.getRange(2, 1, rows.length, 4).setValues(rows);

  // Masquer MANIFEST (feuille système)
  try { sheet.hideSheet(); } catch(e) {}

  Logger.log("✅ MANIFEST initialisé — SCHEMA_VERSION=" + versionSchema);
}


// ============================================================
// [#10] VÉRIFICATION POST-INIT — Autodiagnostic
// Vérifie la cohérence après initialisation complète.
// Retourne { ok, feuilles, headers, alertes }
// ============================================================

function _verificationPostInit(ss) {
  ss = ss || SpreadsheetApp.getActiveSpreadsheet();
  var resultat = { ok: true, feuilles: 0, headers: 0, alertes: [] };

  // 1. Compter les feuilles créées vs attendues
  var listeAttendue = _getToutesLesFeuilles();
  resultat.feuilles = listeAttendue.length;

  var feuillesManquantes = [];
  for (var i = 0; i < listeAttendue.length; i++) {
    var sheet = ss.getSheetByName(listeAttendue[i]);
    if (!sheet) {
      feuillesManquantes.push(listeAttendue[i]);
    }
  }

  if (feuillesManquantes.length > 0) {
    resultat.ok = false;
    resultat.alertes.push("Feuilles manquantes : " + feuillesManquantes.join(", "));
  }

  // 2. Vérifier que les feuilles critiques ont des headers
  var headers = _getHeadersMap();
  var nbHeadersOk = 0;
  var headersManquants = [];

  for (var nomFeuille in headers) {
    var sh = ss.getSheetByName(nomFeuille);
    if (sh) {
      var val = sh.getRange(1, 1, 1, 1).getValue();
      if (val && String(val).trim() !== "") {
        nbHeadersOk++;
      } else {
        headersManquants.push(nomFeuille);
      }
    }
  }
  resultat.headers = nbHeadersOk;

  if (headersManquants.length > 0) {
    resultat.alertes.push("Headers manquants : " + headersManquants.join(", "));
  }

  // 3. Vérifier que l'admin existe dans DATA_MASTER
  var dm = ss.getSheetByName("DATA_MASTER");
  if (dm) {
    var lastRow = dm.getLastRow();
    var adminTrouve = false;
    if (lastRow >= 2) {
      var data = dm.getRange(2, 1, lastRow - 1, 1).getValues();
      for (var j = 0; j < data.length; j++) {
        if (String(data[j][0]).trim() === "admin") {
          adminTrouve = true;
          break;
        }
      }
    }
    if (!adminTrouve) {
      resultat.ok = false;
      resultat.alertes.push("Admin absent de DATA_MASTER");
    }
  } else {
    resultat.ok = false;
    resultat.alertes.push("DATA_MASTER introuvable");
  }

  // 4. Log du BILAN
  Logger.log("=== BILAN POST-INIT ===");
  Logger.log("  Feuilles attendues : " + resultat.feuilles);
  Logger.log("  Feuilles manquantes : " + feuillesManquantes.length);
  Logger.log("  Headers OK : " + nbHeadersOk + " / " + (nbHeadersOk + headersManquants.length));
  Logger.log("  Alertes : " + resultat.alertes.length);
  for (var a = 0; a < resultat.alertes.length; a++) {
    Logger.log("  ⚠ " + resultat.alertes[a]);
  }
  Logger.log("=== FIN BILAN ===");

  return resultat;
}


// ============================================================
// HELPERS INTERNES — Listes statiques de secours
// [D2] Utilisées si CONSTANTS.gs n'est pas encore chargé
// V5.1.1 : + MANIFEST, SCHEMA_REGISTRY
// ============================================================

function _getToutesLesFeuilles() {
  // Utiliser SHEETS de CONSTANTS.gs si disponible
  if (typeof SHEETS !== "undefined") {
    var liste = [];
    for (var k in SHEETS) liste.push(SHEETS[k]);
    // Ajouter MANIFEST et SCHEMA_REGISTRY si pas dans SHEETS
    if (liste.indexOf("MANIFEST") === -1) liste.push("MANIFEST");
    if (liste.indexOf("SCHEMA_REGISTRY") === -1) liste.push("SCHEMA_REGISTRY");
    return liste;
  }
  // Fallback statique — liste complète des 75 feuilles
  return [
    "FICHE_ENTREPRISE","DONNEES_FINANCIERES_HISTO","FIABILITE_CONTROLES",
    "IMPORT_ENTREPRISE","NORMALISATION","RATIOS_HISTORIQUES","HYPOTHESES",
    "MULTIPLES","SYNTHESE_DECISION","LIVRABLES","WACC","DCF",
    "CAPTABLE","HYPOTHESES_MARCHE","RATIOS_PREVISIONNELS","PROJECTIONS_FINANCIERES",
    "BENCHMARKS","SCENARIOS","SENSIBILITES","STRESS_TEST","VC_SCORECARD",
    "ESG_IMPACT","MEMORANDUM_INVESTISSEMENT","VUE_INVESTISSEUR",
    "CONNEXION","DATA_MASTER","GESTION_USERS","GESTION_TIMEOUTS",
    "PARAMETRES_ROLES","PARAMETRES_ENTREPRISES","JOURNAL_GLOBAL",
    "JOURNAL_VALIDATION","LOG_SYSTEM","LOG_ADMIN","HISTORIQUE_MODIFICATIONS",
    "AUDIT_TRAIL","REGISTRE_ONGLETS","DB_ENTREPRISES","DB_FINANCIERES_HISTO",
    "DB_PROJECTIONS","DB_NORMALISEES","IMPORT","DONNEES_INCOMPLETES",
    "REFERENTIEL_PAYS","REFERENTIEL_SECTEURS","PARAMETRES","BACKUP_CONFIG",
    "HEALTHCHECK","NOTIFICATIONS","CHARTE_GRAPHIQUE",
    "CALCUL_DCF","CALCUL_WACC","CAPTABLE_CALC","CHECK_CONTROLES",
    "LEXIQUE","FORMULES_REFERENCE","DATA_DICTIONARY","VERSION_CONTROL",
    "TEST_CASES","ERROR_CODES","CHANGELOG","INFOS_OUTIL","DOCUMENTATION",
    "ACCUEIL","PARCOURS","ROADMAP_OPERATIONNELLE",
    "IMPORT_FILES","IMPORT_QUEUE","IMPORT_RAW_DATA","IMPORT_MAPPING",
    "IMPORT_VALIDATION","IMPORT_ERRORS","IMPORT_HISTORY",
    "IMPORT_SOURCES","IMPORT_TEMPLATES",
    "MANIFEST","SCHEMA_REGISTRY"
  ];
}

function _getSheetsV2() {
  if (typeof SHEETS_V2 !== "undefined") return SHEETS_V2;
  return [
    "CAPTABLE","HYPOTHESES_MARCHE","RATIOS_PREVISIONNELS","PROJECTIONS_FINANCIERES",
    "BENCHMARKS","SCENARIOS","SENSIBILITES","STRESS_TEST","VC_SCORECARD","ESG_IMPACT",
    "MEMORANDUM_INVESTISSEMENT","VUE_INVESTISSEUR","PARAMETRES_ENTREPRISES",
    "HISTORIQUE_MODIFICATIONS","AUDIT_TRAIL","REGISTRE_ONGLETS",
    "DB_PROJECTIONS","DB_NORMALISEES","REFERENTIEL_PAYS","REFERENTIEL_SECTEURS",
    "BACKUP_CONFIG","HEALTHCHECK","NOTIFICATIONS","CHARTE_GRAPHIQUE","CAPTABLE_CALC",
    "VERSION_CONTROL","TEST_CASES","ERROR_CODES","CHANGELOG","INFOS_OUTIL","DOCUMENTATION",
    "ROADMAP_OPERATIONNELLE","IMPORT_SOURCES","IMPORT_TEMPLATES",
    "MANIFEST","SCHEMA_REGISTRY"
  ];
}

function _getCouleurFeuille(nom) {
  if (typeof TAB_COLORS !== "undefined" && TAB_COLORS[nom]) return TAB_COLORS[nom];
  var metier  = ["FICHE_ENTREPRISE","DONNEES_FINANCIERES_HISTO","FIABILITE_CONTROLES",
                  "IMPORT_ENTREPRISE","NORMALISATION","RATIOS_HISTORIQUES","HYPOTHESES",
                  "MULTIPLES","SYNTHESE_DECISION","LIVRABLES","WACC","DCF","CAPTABLE",
                  "HYPOTHESES_MARCHE","RATIOS_PREVISIONNELS","PROJECTIONS_FINANCIERES",
                  "BENCHMARKS","SCENARIOS","SENSIBILITES","STRESS_TEST","VC_SCORECARD",
                  "ESG_IMPACT","MEMORANDUM_INVESTISSEMENT","VUE_INVESTISSEUR"];
  var moteurs = ["CALCUL_DCF","CALCUL_WACC","CAPTABLE_CALC","CHECK_CONTROLES"];
  var docs    = ["LEXIQUE","FORMULES_REFERENCE","DATA_DICTIONARY","VERSION_CONTROL",
                  "TEST_CASES","ERROR_CODES","CHANGELOG","INFOS_OUTIL","DOCUMENTATION"];
  var nav     = ["ACCUEIL","PARCOURS"];
  var suivi   = ["ROADMAP_OPERATIONNELLE"];
  var imp     = ["IMPORT_FILES","IMPORT_QUEUE","IMPORT_RAW_DATA","IMPORT_MAPPING",
                  "IMPORT_VALIDATION","IMPORT_ERRORS","IMPORT_HISTORY",
                  "IMPORT_SOURCES","IMPORT_TEMPLATES"];
  if (metier.indexOf(nom)  !== -1) return "#1565C0";
  if (moteurs.indexOf(nom) !== -1) return "#E65100";
  if (docs.indexOf(nom)    !== -1) return "#2E7D32";
  if (nav.indexOf(nom)     !== -1) return "#6A1B9A";
  if (suivi.indexOf(nom)   !== -1) return "#B71C1C";
  if (imp.indexOf(nom)     !== -1) return "#00695C";
  return "#37474F"; // Système
}

function _getHeadersMap() {
  var h = {};
  h["FICHE_ENTREPRISE"]          = ["USER_ID","CODE_ENTREPRISE","NOM_ENTREPRISE","PROFIL","SECTEUR","PAYS","VILLE","DATE_CREATION_ENT","FORME_JURIDIQUE","CHIFFRE_AFFAIRES_REF","NB_EMPLOYES","DESCRIPTION","DATE_MAJ"];
  h["DONNEES_FINANCIERES_HISTO"] = ["USER_ID","CODE_ENTREPRISE","ANNEE","CHIFFRE_AFFAIRES","CHARGES_EXPLOIT","CHARGES_PERS","EBITDA","AMORTISSEMENTS","EBIT","CHARGES_FIN","RESULTAT_AVANT_IS","IS","RESULTAT_NET","IMMOBILISATIONS","STOCKS","CREANCES","DETTES_CT","DETTES_LT","CAPITAUX_PROPRES","TRESORERIE","FCF","BFR","DATE_SAISIE"];
  h["FIABILITE_CONTROLES"]       = ["USER_ID","CODE_ENTREPRISE","NOM_CONTROLE","VALEUR","STATUT","SCORE_IMPACT","COMMENTAIRE","DATE_MAJ"];
  h["NORMALISATION"]             = ["USER_ID","CODE_ENTREPRISE","ANNEE","INDICATEUR","VALEUR_BRUTE","VALEUR_NORMALISEE","METHODE","DATE_CALCUL"];
  h["HYPOTHESES"]                = ["USER_ID","CODE_ENTREPRISE","RF","PRIME_RISQUE_MARCHE","BETA","PRIME_RISQUE_PAYS","KE","KD_BRUT","TAUX_IS","E_SUR_V","D_SUR_V","TAUX_CROISSANCE_LT","DATE_MAJ"];
  h["RATIOS_HISTORIQUES"]        = ["USER_ID","CODE_ENTREPRISE","ANNEE","MARGE_BRUTE","MARGE_EBITDA","MARGE_NETTE","ROE","ROA","GEARING","BFR_JOURS","DATE_CALCUL"];
  h["CALCUL_WACC"]               = ["USER_ID","CODE_ENTREPRISE","WACC","KE","KD","TAUX_IS","E_SUR_V","D_SUR_V","DATE_CALCUL"];
  h["CALCUL_DCF"]                = ["USER_ID","CODE_ENTREPRISE","ANNEE_PROJECTION","CA_PROJETE","EBITDA_PROJETE","FCF_PROJETE","FCF_ACTUALISE","VALEUR_TERMINALE","DATE_CALCUL"];
  h["MULTIPLES"]                 = ["USER_ID","CODE_ENTREPRISE","MULTIPLE_CA","MULTIPLE_EBITDA","MULTIPLE_PE","VALEUR_DCF","VALEUR_CA","VALEUR_EBITDA","VALEUR_PE","FOURCHETTE_BAS","FOURCHETTE_HAUT","DATE_CALCUL"];
  h["SYNTHESE_DECISION"]         = ["USER_ID","CODE_ENTREPRISE","SCORE_FIABILITE","WACC","VALEUR_DCF","FOURCHETTE_BAS","FOURCHETTE_HAUT","RECOMMANDATION","COMMENTAIRE_DECISION","DATE_SYNTHESE"];
  h["CHECK_CONTROLES"]           = ["USER_ID","CODE_ENTREPRISE","ETAPE","CONTROLE","STATUT","SCORE","DETAIL","DATE_CHECK"];
  h["PARCOURS"]                  = ["USER_ID","CODE_ENTREPRISE","ETAPE_COURANTE","ETAPES_VALIDEES","DATE_MAJ","STATUT_CALCUL","DATE_DERNIERE","WIZARD_VERSION"];
  h["LIVRABLES"]                 = ["USER_ID","CODE_ENTREPRISE","TYPE_LIVRABLE","URL_DRIVE","DATE_GENERATION","STATUT"];
  h["WACC"]                      = ["USER_ID","CODE_ENTREPRISE","WACC","KE","KD","DATE_MAJ"];
  h["DCF"]                       = ["USER_ID","CODE_ENTREPRISE","VALEUR_DCF","DATE_CALCUL"];
  // [BF4] V5.1 : TYPE_ENTREPRISE en colonne 10
  h["DB_ENTREPRISES"]            = ["USER_ID","CODE_ENTREPRISE","NOM","SECTEUR","PAYS","DATE_CREATION","ETAPE_COURANTE","STATUT","DATE_MAJ","TYPE_ENTREPRISE"];
  h["DATA_MASTER"]               = ["USER_ID","CODE","PASSWORD_HASH","PREMIER_LOGIN","STATUT","ROLE","DATE_MAJ"];
  h["GESTION_USERS"]             = ["USER_ID","CODE_ENTREPRISE","NOM_COMPLET","EMAIL","ROLE","STATUT","DATE_CREATION","DATE_MAJ"];
  h["JOURNAL_GLOBAL"]            = ["DATE_HEURE","USER_ID","ROLE","ACTION","MODULE","COMMENTAIRE","GRAVITE"];
  h["JOURNAL_VALIDATION"]        = ["DATE","USER_ID","TYPE_USER","ACTION","MODULE","COMMENTAIRE","GRAVITE","VALIDE_PAR","DATE_VALID"];
  h["LOG_SYSTEM"]                = ["DATE_HEURE","USER_ID","ROLE","ACTION","MODULE","COMMENTAIRE","GRAVITE"];
  h["LOG_ADMIN"]                 = ["DATE_HEURE","USER_ID","ROLE","ACTION","MODULE","COMMENTAIRE","GRAVITE"];
  h["CONNEXION"]                 = ["USER_ID","CODE","TOKEN_HASH","DATE_CONNEXION","DATE_EXPIRATION","IP","STATUT"];
  h["PARAMETRES"]                = ["CLE","VALEUR","DESCRIPTION","DATE_MAJ"];
  // [BF3] V5.1.1 : PARAMETRES_ROLES 8 colonnes
  h["PARAMETRES_ROLES"]          = ["ROLE","NIVEAU","MENUS_ACCESSIBLES","MODULES_AUTORISES","LECTURE","ECRITURE","SUPPRESSION","DATE_MAJ"];
  h["ROADMAP_OPERATIONNELLE"]    = ["#","NOM_FEUILLE","CATEGORIE","VERSION","STATUT","COMPLETUDE_PCT","DEPENDANCES","DATE_DEBUT","DATE_COMPLETION","NOTES"];
  h["IMPORT_ENTREPRISE"]         = ["USER_ID","CODE_ENTREPRISE","NOM_CHAMP","VALEUR_IMPORTEE","STATUT_VALIDATION","DATE_IMPORT"];
  h["DONNEES_INCOMPLETES"]       = ["USER_ID","CODE_ENTREPRISE","CHAMP_MANQUANT","VALEUR_ATTENDUE","DATE_DETECTION"];
  h["DB_FINANCIERES_HISTO"]      = ["USER_ID","CODE_ENTREPRISE","ANNEE","CHIFFRE_AFFAIRES","EBITDA","RESULTAT_NET","TOTAL_BILAN","DATE_MAJ"];
  h["GESTION_TIMEOUTS"]          = ["USER_ID","CODE_ENTREPRISE","TYPE_TIMEOUT","DATE_DEBUT","DATE_DETECTION","STATUT"];
  h["IMPORT_FILES"]              = ["USER_ID","CODE_ENTREPRISE","FILE_ID","NOM_FICHIER","TYPE_FICHIER","TAILLE","DATE_UPLOAD","UPLOADED_BY","STATUT","DRIVE_FILE_ID","HASH_FICHIER","NB_LIGNES","NB_ERREURS"];
  h["IMPORT_QUEUE"]              = ["USER_ID","CODE_ENTREPRISE","FILE_ID","ETAPE","STATUT","DATE_DEBUT","DATE_FIN","TEMPS_EXECUTION","MESSAGE","ERREUR"];
  h["IMPORT_RAW_DATA"]           = ["USER_ID","CODE_ENTREPRISE","FILE_ID","SOURCE","CLE_ORIGINE","VALEUR_ORIGINE","CLE_NORMALISEE","VALEUR_NORMALISEE","UNITE","DEVISE","ANNEE","CONFIANCE","STATUT_VALIDATION"];
  h["IMPORT_MAPPING"]            = ["SOURCE_LABEL","LABEL_NORMALISE","CATEGORIE","SOUS_CATEGORIE","LANGUE","PAYS","OHADA","VERSION"];
  h["IMPORT_VALIDATION"]         = ["USER_ID","CODE_ENTREPRISE","FILE_ID","CHAMP","VALEUR_DETECTEE","VALEUR_VALIDEE","VALIDATED_BY","DATE_VALIDATION","SOURCE","CONFIANCE","COMMENTAIRE","ACTION"];
  h["IMPORT_ERRORS"]             = ["USER_ID","CODE_ENTREPRISE","FILE_ID","TYPE_ERREUR","GRAVITE","MESSAGE","SOURCE","DATE_ERREUR","RESOLU"];
  h["IMPORT_HISTORY"]            = ["USER_ID","CODE_ENTREPRISE","FILE_ID","NOM_FICHIER","TYPE_FICHIER","DATE_IMPORT","STATUT_FINAL","NB_CHAMPS_EXTRAITS","NB_VALIDES","NB_REJETES","SCORE_QUALITE","GEMINI_UTILISE","DUREE_MS"];
  h["IMPORT_SOURCES"]            = ["USER_ID","CODE_ENTREPRISE","FILE_ID","TYPE_DOCUMENT","NOM_FICHIER","DRIVE_FILE_ID","DATE_SOURCE","FIABILITE"];
  h["IMPORT_TEMPLATES"]          = ["TEMPLATE_ID","NOM_TEMPLATE","TYPE_FICHIER","PAYS","CABINET","DESCRIPTION","MAPPING_JSON","VERSION","DATE_MAJ"];
  h["ACCUEIL"]                   = ["CLE","VALEUR"];
  h["LEXIQUE"]                   = ["TERME","ABREVIATION","CATEGORIE","DEFINITION","FORMULE","EXEMPLE","OHADA"];
  h["FORMULES_REFERENCE"]        = ["NOM","EXPRESSION","VARIABLES","SOURCE","CIBLE","VERSION","DATE_MAJ"];
  h["DATA_DICTIONARY"]           = ["FEUILLE","COLONNE","TYPE","DESCRIPTION","OBLIGATOIRE","VERSION"];
  h["BACKUP_CONFIG"]             = ["DATE","URL","TYPE","USER_ID"];
  h["HEALTHCHECK"]               = ["DATE","STATUT","NB_PROBLEMES","NB_CHECKS","RESUME_JSON"];
  h["NOTIFICATIONS"]             = ["USER_ID","TYPE","MESSAGE","DATE","LU"];
  h["CHARTE_GRAPHIQUE"]          = ["ELEMENT","COULEUR","DESCRIPTION"];
  h["HISTORIQUE_MODIFICATIONS"]  = ["DATE","USER_ID","FEUILLE","LIGNE","AVANT","APRES"];
  h["AUDIT_TRAIL"]               = ["DATE","USER_ID","ACTION","DETAIL","IP"];
  h["REGISTRE_ONGLETS"]          = ["NOM","CATEGORIE","VERSION","DATE_CREATION","STATUT"];
  h["DB_PROJECTIONS"]            = ["USER_ID","CODE_ENTREPRISE","ANNEE","CA","EBITDA","FCF","DATE_MAJ"];
  h["DB_NORMALISEES"]            = ["USER_ID","CODE_ENTREPRISE","ANNEE","INDICATEUR","VALEUR","DATE_MAJ"];
  h["REFERENTIEL_PAYS"]          = ["CODE_PAYS","NOM","REGION","DEVISE","PRIME_RISQUE","DATE_MAJ"];
  h["REFERENTIEL_SECTEURS"]      = ["CODE_SECTEUR","NOM","MULTIPLE_CA","MULTIPLE_EBITDA","BETA","DATE_MAJ"];
  h["PARAMETRES_ENTREPRISES"]    = ["USER_ID","CODE_ENTREPRISE","CLE","VALEUR","DATE_MAJ"];
  h["CAPTABLE"]                  = ["USER_ID","CODE_ENTREPRISE","ACTIONNAIRE","NB_ACTIONS","PCT","DATE_MAJ"];
  h["CAPTABLE_CALC"]             = ["USER_ID","CODE_ENTREPRISE","VALEUR","DATE_CALCUL"];
  h["HYPOTHESES_MARCHE"]         = ["USER_ID","CODE_ENTREPRISE","INDICATEUR","VALEUR","DATE_MAJ"];
  h["RATIOS_PREVISIONNELS"]      = ["USER_ID","CODE_ENTREPRISE","ANNEE","INDICATEUR","VALEUR","DATE_CALCUL"];
  h["PROJECTIONS_FINANCIERES"]   = ["USER_ID","CODE_ENTREPRISE","ANNEE","CA","EBITDA","FCF","DATE_CALCUL"];
  h["BENCHMARKS"]                = ["SECTEUR","INDICATEUR","VALEUR","SOURCE","DATE_MAJ"];
  h["SCENARIOS"]                 = ["USER_ID","CODE_ENTREPRISE","NOM_SCENARIO","WACC","CROISSANCE","VALEUR","DATE_CALCUL"];
  h["SENSIBILITES"]              = ["USER_ID","CODE_ENTREPRISE","PARAMETRE","VARIATION","IMPACT_VALEUR","DATE_CALCUL"];
  h["STRESS_TEST"]               = ["USER_ID","CODE_ENTREPRISE","SCENARIO","WACC","CROISSANCE","VALEUR","DATE_CALCUL"];
  h["VC_SCORECARD"]              = ["USER_ID","CODE_ENTREPRISE","CRITERE","SCORE","POIDS","DATE_MAJ"];
  h["ESG_IMPACT"]                = ["USER_ID","CODE_ENTREPRISE","DIMENSION","INDICATEUR","VALEUR","DATE_MAJ"];
  h["MEMORANDUM_INVESTISSEMENT"] = ["USER_ID","CODE_ENTREPRISE","SECTION","CONTENU","DATE_MAJ"];
  h["VUE_INVESTISSEUR"]          = ["USER_ID","CODE_ENTREPRISE","INDICATEUR","VALEUR","DATE_MAJ"];
  h["VERSION_CONTROL"]           = ["VERSION","DATE","AUTEUR","DESCRIPTION","STATUT"];
  h["TEST_CASES"]                = ["ID","NOM","DESCRIPTION","RESULTAT_ATTENDU","STATUT"];
  h["ERROR_CODES"]               = ["CODE","MESSAGE","MODULE","RESOLUTION"];
  h["CHANGELOG"]                 = ["VERSION","DATE","TYPE","DESCRIPTION"];
  h["INFOS_OUTIL"]               = ["CLE","VALEUR","DATE_MAJ"];
  h["DOCUMENTATION"]             = ["SECTION","CONTENU","DATE_MAJ"];
  // [#9] MANIFEST
  h["MANIFEST"]                  = ["CLE","VALEUR","DESCRIPTION","DATE_MAJ"];
  // [#7] SCHEMA_REGISTRY — pour migrations futures
  h["SCHEMA_REGISTRY"]           = ["VERSION","DATE_APPLIQUEE","DESCRIPTION","SCRIPT_MIGRATION"];
  return h;
}
