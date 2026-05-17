// ============================================================
// DIAGNOSTIC.gs — MIA·PEV V5.1
// Script de diagnostic et réparation complète
// USAGE : Exécuter les fonctions dans cet ordre depuis
//         l'éditeur Apps Script :
//   1. diagnosticComplet()     → voir les problèmes
//   2. reparerTout()           → corriger tout automatiquement
//   3. diagnosticComplet()     → vérifier que tout est OK
//   4. diagnosticAvance()      → checks approfondis V5.1
// ============================================================


// ============================================================
// 1. DIAGNOSTIC COMPLET — Affiche tous les problèmes dans les logs
// ============================================================

function diagnosticComplet() {
  var rapport = [];
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  Logger.log("=== DIAGNOSTIC MIA·PEV V5.1 ===");

  // --- Test HMAC_KEY ---
  var hmac = PropertiesService.getScriptProperties().getProperty("HMAC_KEY");
  if (hmac) {
    Logger.log("✅ HMAC_KEY configurée : " + hmac.substring(0, 8) + "...");
  } else {
    _diagLog("[DIAGNOSTIC] ❌ HMAC_KEY ABSENTE — l'app ne peut pas fonctionner !", "ERROR");
    rapport.push("HMAC_KEY absente");
  }

  // --- Test feuilles critiques ---
  var feuillesCritiques = [
    "DATA_MASTER", "GESTION_USERS", "DB_ENTREPRISES", "PARCOURS",
    "JOURNAL_GLOBAL", "LOG_SYSTEM", "LOG_ADMIN", "JOURNAL_VALIDATION",
    "CALCUL_WACC", "CALCUL_DCF", "SYNTHESE_DECISION", "FICHE_ENTREPRISE",
    "DONNEES_FINANCIERES_HISTO", "HYPOTHESES", "NORMALISATION",
    "RATIOS_HISTORIQUES", "MULTIPLES", "CHECK_CONTROLES", "LIVRABLES",
    "PARAMETRES", "ROADMAP_OPERATIONNELLE", "CONNEXION", "GESTION_TIMEOUTS",
    "PARAMETRES_ROLES", "IMPORT", "DONNEES_INCOMPLETES", "FIABILITE_CONTROLES",
    "IMPORT_ENTREPRISE", "WACC", "DCF", "ACCUEIL",
    "MANIFEST", "SCHEMA_REGISTRY"
  ];

  var feuillesManquantes = [];
  for (var i = 0; i < feuillesCritiques.length; i++) {
    var f = ss.getSheetByName(feuillesCritiques[i]);
    if (!f) {
      feuillesManquantes.push(feuillesCritiques[i]);
      _diagLog("[DIAGNOSTIC] ❌ Feuille manquante : " + feuillesCritiques[i], "ERROR");
      rapport.push("Feuille manquante : " + feuillesCritiques[i]);
    } else {
      Logger.log("✅ Feuille OK : " + feuillesCritiques[i] + " (" + f.getLastRow() + " lignes)");
    }
  }

  // --- Test DATA_MASTER ---
  var dm = ss.getSheetByName("DATA_MASTER");
  if (dm) {
    var lastRow = dm.getLastRow();
    Logger.log("DATA_MASTER : " + lastRow + " lignes (dont header)");
    if (lastRow >= 2) {
      var data = dm.getRange(2, 1, lastRow - 1, 7).getValues();
      for (var j = 0; j < data.length; j++) {
        // [FIX-DM1] Détection format pre-V5 : si col[2] n'est pas une string,
        // la ligne est au format ancien (sans colonne CODE) → colonnes décalées
        var isOldFormat = false;
        var col2type = typeof data[j][2];
        if (col2type !== "string") {
          // Pre-V5 : col[1]=hash, col[2]=boolean(PREMIER_LOGIN), pas de CODE
          isOldFormat = true;
          _diagLog("[DIAGNOSTIC] ⚠️ DATA_MASTER ligne " + (j+2) + " : user '" + data[j][0] +
                   "' au format pre-V5 (col décalées) — exécuter initialiserBaseDeDonnees() pour migrer", "WARN");
          rapport.push("DATA_MASTER user '" + data[j][0] + "' format pre-V5 — migration requise");
        }
        var hashDisplay = "???";
        if (data[j][2] && typeof data[j][2] === "string") {
          hashDisplay = data[j][2].substring(0,8) + "...";
        } else if (isOldFormat) {
          hashDisplay = "DÉCALÉ(format pre-V5)";
        } else {
          hashDisplay = "VIDE!";
        }
        Logger.log("  Ligne " + (j+2) + " : userId=" + data[j][0] +
                   " | code=" + data[j][1] +
                   " | hash=" + hashDisplay +
                   " | statut=" + data[j][4] +
                   " | role=" + data[j][5]);
        if (!data[j][2] || typeof data[j][2] !== "string") {
          _diagLog("[DIAGNOSTIC] ❌ Hash invalide pour user: " + data[j][0] + " (type=" + col2type + ")", "ERROR");
          rapport.push("Hash invalide pour user: " + data[j][0]);
        }
      }
    } else {
      _diagLog("[DIAGNOSTIC] ❌ DATA_MASTER vide — aucun utilisateur !", "ERROR");
      rapport.push("DATA_MASTER vide");
    }
  }

  // --- Test intégrité headers (feuilles critiques) ---
  var defs = _getToutesFeuillesDefs();
  var defsMap = {};
  for (var d = 0; d < defs.length; d++) {
    defsMap[defs[d].nom] = defs[d].header;
  }
  var headerErrors = 0;
  for (var h = 0; h < feuillesCritiques.length; h++) {
    var nomFeuille = feuillesCritiques[h];
    var expected = defsMap[nomFeuille];
    if (!expected) continue;
    var feuille = ss.getSheetByName(nomFeuille);
    if (!feuille) continue;
    var lastCol = feuille.getLastColumn();
    var colCount = Math.max(lastCol, expected.length);
    if (colCount === 0) continue;
    var actualHeader = feuille.getRange(1, 1, 1, colCount).getValues()[0];
    var mismatches = [];
    for (var c = 0; c < expected.length; c++) {
      var actualVal = c < actualHeader.length ? String(actualHeader[c]) : "";
      if (actualVal !== String(expected[c])) {
        mismatches.push("col" + (c+1) + ": '" + actualVal + "' → '" + expected[c] + "'");
      }
    }
    if (lastCol < expected.length) {
      mismatches.push(lastCol + " cols au lieu de " + expected.length + " — colonnes manquantes");
    }
    if (mismatches.length > 0) {
      _diagLog("[DIAGNOSTIC] ⚠️ Header " + nomFeuille + " : " + mismatches.join("; "), "WARN");
      rapport.push("Header " + nomFeuille + " incorrect");
      headerErrors++;
    }
  }
  if (headerErrors === 0) {
    Logger.log("✅ Intégrité headers : toutes les feuilles critiques sont conformes");
  }

  // --- Test PARAMETRES_ROLES peuplé ---
  var prSheet = ss.getSheetByName("PARAMETRES_ROLES");
  if (prSheet) {
    var prLastRow = prSheet.getLastRow();
    if (prLastRow < 6) {
      _diagLog("[DIAGNOSTIC] ❌ PARAMETRES_ROLES insuffisant : " + (prLastRow - 1) + " ligne(s) de données (min 5 requis)", "ERROR");
      rapport.push("PARAMETRES_ROLES insuffisant (" + (prLastRow - 1) + " lignes)");
    } else {
      Logger.log("✅ PARAMETRES_ROLES peuplé : " + (prLastRow - 1) + " rôles");
    }
  }

  // --- Test Template system (TYPE_ENTREPRISE dans DB_ENTREPRISES) ---
  var dbSheet = ss.getSheetByName("DB_ENTREPRISES");
  if (dbSheet && dbSheet.getLastRow() >= 2) {
    var dbLastCol = dbSheet.getLastColumn();
    var dbHeader = dbSheet.getRange(1, 1, 1, dbLastCol).getValues()[0];
    var typeColIdx = -1;
    for (var tc = 0; tc < dbHeader.length; tc++) {
      if (String(dbHeader[tc]) === "TYPE_ENTREPRISE") {
        typeColIdx = tc;
        break;
      }
    }
    if (typeColIdx === -1) {
      _diagLog("[DIAGNOSTIC] ❌ DB_ENTREPRISES : colonne TYPE_ENTREPRISE absente", "ERROR");
      rapport.push("DB_ENTREPRISES manque TYPE_ENTREPRISE");
    } else {
      var dbData = dbSheet.getRange(2, typeColIdx + 1, dbSheet.getLastRow() - 1, 1).getValues();
      var hasTemplate = false;
      for (var td = 0; td < dbData.length; td++) {
        if (String(dbData[td][0]) === "TEMPLATE") {
          hasTemplate = true;
          break;
        }
      }
      if (hasTemplate) {
        Logger.log("✅ Template system : entrées TEMPLATE présentes dans DB_ENTREPRISES");
      } else {
        _diagLog("[DIAGNOSTIC] ⚠️ Aucune entrée TEMPLATE dans DB_ENTREPRISES — les modèles ne sont pas installés", "WARN");
        rapport.push("Aucun TEMPLATE dans DB_ENTREPRISES");
      }
    }
  }

  // --- Test MANIFEST version ---
  var manifestSheet = ss.getSheetByName("MANIFEST");
  if (manifestSheet && manifestSheet.getLastRow() >= 2) {
    var manifestData = manifestSheet.getRange(2, 1, manifestSheet.getLastRow() - 1, 2).getValues();
    var schemaVersion = null;
    for (var m = 0; m < manifestData.length; m++) {
      if (String(manifestData[m][0]) === "SCHEMA_VERSION") {
        schemaVersion = String(manifestData[m][1]);
        break;
      }
    }
    if (!schemaVersion) {
      _diagLog("[DIAGNOSTIC] ❌ MANIFEST : SCHEMA_VERSION absent", "ERROR");
      rapport.push("MANIFEST manque SCHEMA_VERSION");
    } else if (schemaVersion !== "V5.1") {
      _diagLog("[DIAGNOSTIC] ⚠️ MANIFEST SCHEMA_VERSION = " + schemaVersion + " (V5.1 attendu) — migration requise", "WARN");
      rapport.push("MANIFEST SCHEMA_VERSION obsolète: " + schemaVersion);
    } else {
      Logger.log("✅ MANIFEST SCHEMA_VERSION = V5.1 (à jour)");
    }
  }

  // --- Test SCHEMA_REGISTRY ---
  var srSheet = ss.getSheetByName("SCHEMA_REGISTRY");
  if (srSheet) {
    if (srSheet.getLastRow() < 2) {
      _diagLog("[DIAGNOSTIC] ⚠️ SCHEMA_REGISTRY vide — exécutez reparerTout() pour peupler", "WARN");
      rapport.push("SCHEMA_REGISTRY vide");
    } else {
      Logger.log("✅ SCHEMA_REGISTRY peuplé : " + (srSheet.getLastRow() - 1) + " entrées");
    }
  }

  // --- Test CacheService ---
  try {
    var cache = CacheService.getScriptCache();
    cache.put("_diag_test", "OK", 30);
    var val = cache.get("_diag_test");
    cache.remove("_diag_test");
    Logger.log(val === "OK" ? "✅ CacheService fonctionnel" : "❌ CacheService KO");
  } catch(e) {
    _diagLog("[DIAGNOSTIC] ❌ CacheService erreur : " + e.message, "ERROR");
    rapport.push("CacheService KO");
  }

  // --- Résumé ---
  if (rapport.length === 0) {
    Logger.log("=== DIAGNOSTIC OK — Aucun problème critique ===");
    Logger.log("Si l'admin ne fonctionne pas, exécutez testSessionAdmin()");
  } else {
    Logger.log("=== " + rapport.length + " PROBLÈME(S) TROUVÉ(S) ===");
    Logger.log("Exécutez reparerTout() pour corriger automatiquement");
    for (var k = 0; k < rapport.length; k++) {
      Logger.log("  → " + rapport[k]);
    }
  }
}


// ============================================================
// 2. DIAGNOSTIC AVANCÉ — Checks approfondis V5.1
// ============================================================

function diagnosticAvance() {
  var rapport = [];
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  Logger.log("=== DIAGNOSTIC AVANCÉ MIA·PEV V5.1 ===");

  var defs = _getToutesFeuillesDefs();
  var defsMap = {};
  for (var d = 0; d < defs.length; d++) {
    defsMap[defs[d].nom] = defs[d].header;
  }

  // --- 1. Intégrité headers TOUTES les feuilles ---
  Logger.log("--- Vérification headers de toutes les feuilles ---");
  var headerOk = 0;
  var headerKo = 0;
  for (var i = 0; i < defs.length; i++) {
    var def = defs[i];
    var sheet = ss.getSheetByName(def.nom);
    if (!sheet) {
      _diagLog("[DIAGNOSTIC] ❌ Feuille absente : " + def.nom, "ERROR");
      rapport.push("Feuille absente : " + def.nom);
      headerKo++;
      continue;
    }
    var lastCol = sheet.getLastColumn();
    var colCount = Math.max(lastCol, def.header.length);
    if (colCount === 0) continue;
    var actualHeader = sheet.getRange(1, 1, 1, colCount).getValues()[0];
    var mismatches = [];
    for (var c = 0; c < def.header.length; c++) {
      var actualVal = c < actualHeader.length ? String(actualHeader[c]) : "";
      if (actualVal !== String(def.header[c])) {
        mismatches.push("col" + (c+1) + ": '" + actualVal + "' → '" + def.header[c] + "'");
      }
    }
    if (lastCol < def.header.length) {
      mismatches.push(lastCol + " cols au lieu de " + def.header.length);
    }
    if (mismatches.length > 0) {
      _diagLog("[DIAGNOSTIC] ⚠️ Header " + def.nom + " : " + mismatches.join("; "), "WARN");
      rapport.push("Header " + def.nom + " incorrect");
      headerKo++;
    } else {
      headerOk++;
    }
  }
  Logger.log("Headers : " + headerOk + " OK, " + headerKo + " problème(s)");

  // --- 2. PARAMETRES_ROLES — vérifier que les 5 rôles sont présents ---
  Logger.log("--- Vérification PARAMETRES_ROLES ---");
  var prSheet = ss.getSheetByName("PARAMETRES_ROLES");
  if (prSheet && prSheet.getLastRow() >= 2) {
    var expectedRoles = ["SUPER_ADMIN", "ADMIN", "ASSISTANT", "USER", "VIEWER"];
    var prData = prSheet.getRange(2, 1, prSheet.getLastRow() - 1, 1).getValues();
    var foundRoles = {};
    for (var pr = 0; pr < prData.length; pr++) {
      foundRoles[String(prData[pr][0])] = true;
    }
    for (var er = 0; er < expectedRoles.length; er++) {
      if (!foundRoles[expectedRoles[er]]) {
        _diagLog("[DIAGNOSTIC] ❌ Rôle manquant dans PARAMETRES_ROLES : " + expectedRoles[er], "ERROR");
        rapport.push("Rôle manquant : " + expectedRoles[er]);
      }
    }
    Logger.log("Rôles PARAMETRES_ROLES : " + Object.keys(foundRoles).length + "/5 trouvés");
  } else {
    _diagLog("[DIAGNOSTIC] ❌ PARAMETRES_ROLES vide ou absent", "ERROR");
    rapport.push("PARAMETRES_ROLES vide ou absent");
  }

  // --- 3. Template system — vérifier chaque template ---
  Logger.log("--- Vérification système de templates ---");
  var dbSheet = ss.getSheetByName("DB_ENTREPRISES");
  if (dbSheet && dbSheet.getLastRow() >= 2) {
    var dbLastCol = dbSheet.getLastColumn();
    var dbHeader = dbSheet.getRange(1, 1, 1, dbLastCol).getValues()[0];
    var codeColIdx = -1;
    var typeColIdx = -1;
    var userIdColIdx = -1;
    for (var tc = 0; tc < dbHeader.length; tc++) {
      if (String(dbHeader[tc]) === "CODE_ENTREPRISE") codeColIdx = tc;
      if (String(dbHeader[tc]) === "TYPE_ENTREPRISE") typeColIdx = tc;
      if (String(dbHeader[tc]) === "USER_ID") userIdColIdx = tc;
    }
    if (typeColIdx === -1) {
      _diagLog("[DIAGNOSTIC] ❌ DB_ENTREPRISES : colonne TYPE_ENTREPRISE absente", "ERROR");
      rapport.push("DB_ENTREPRISES manque TYPE_ENTREPRISE");
    } else {
      var dbData = dbSheet.getRange(2, 1, dbSheet.getLastRow() - 1, dbLastCol).getValues();
      var templateCount = 0;
      var templateCodes = [];
      for (var td = 0; td < dbData.length; td++) {
        if (String(dbData[td][typeColIdx]) === "TEMPLATE") {
          templateCount++;
          if (codeColIdx >= 0) {
            templateCodes.push(String(dbData[td][codeColIdx]));
          }
        }
      }
      Logger.log("Templates dans DB_ENTREPRISES : " + templateCount + " trouvé(s)");
      if (templateCodes.length > 0) {
        Logger.log("  Codes templates : " + templateCodes.join(", "));
      }
      if (templateCount < 5) {
        _diagLog("[DIAGNOSTIC] ⚠️ Seulement " + templateCount + " template(s) — 5 attendus (FINTECH, AGRO, DISTRIB, INDUSTRIE, SAAS)", "WARN");
        rapport.push("Templates insuffisants: " + templateCount + "/5");
      }
    }
  }

  // --- 4. MANIFEST version vs SYS.VERSION_APP ---
  Logger.log("--- Vérification version MANIFEST ---");
  var manifestSheet = ss.getSheetByName("MANIFEST");
  if (manifestSheet && manifestSheet.getLastRow() >= 2) {
    var manifestData = manifestSheet.getRange(2, 1, manifestSheet.getLastRow() - 1, 2).getValues();
    var schemaVersion = null;
    var versionApp = null;
    for (var m = 0; m < manifestData.length; m++) {
      if (String(manifestData[m][0]) === "SCHEMA_VERSION") schemaVersion = String(manifestData[m][1]);
      if (String(manifestData[m][0]) === "VERSION_APP") versionApp = String(manifestData[m][1]);
    }
    var expectedVersion = (typeof SYS !== "undefined" && SYS.VERSION_APP) ? SYS.VERSION_APP : "V5.1";
    if (schemaVersion && schemaVersion !== expectedVersion) {
      _diagLog("[DIAGNOSTIC] ⚠️ MANIFEST SCHEMA_VERSION = " + schemaVersion + " ≠ " + expectedVersion + " — migration requise", "WARN");
      rapport.push("SCHEMA_VERSION obsolète: " + schemaVersion);
    } else if (schemaVersion === expectedVersion) {
      Logger.log("✅ MANIFEST SCHEMA_VERSION à jour (" + expectedVersion + ")");
    }
    if (versionApp && versionApp !== expectedVersion) {
      _diagLog("[DIAGNOSTIC] ⚠️ MANIFEST VERSION_APP = " + versionApp + " ≠ " + expectedVersion, "WARN");
      rapport.push("MANIFEST VERSION_APP obsolète: " + versionApp);
    }
  } else {
    _diagLog("[DIAGNOSTIC] ❌ MANIFEST vide ou absent", "ERROR");
    rapport.push("MANIFEST vide ou absent");
  }

  // --- 5. SCHEMA_REGISTRY complétude ---
  Logger.log("--- Vérification SCHEMA_REGISTRY ---");
  var srSheet = ss.getSheetByName("SCHEMA_REGISTRY");
  if (srSheet && srSheet.getLastRow() >= 2) {
    var srData = srSheet.getRange(2, 1, srSheet.getLastRow() - 1, 3).getValues();
    var registeredSheets = {};
    for (var sr = 0; sr < srData.length; sr++) {
      registeredSheets[String(srData[sr][0])] = true;
    }
    var missingRegistry = 0;
    for (var di = 0; di < defs.length; di++) {
      if (!registeredSheets[defs[di].nom]) {
        missingRegistry++;
        if (missingRegistry <= 5) {
          _diagLog("[DIAGNOSTIC] ⚠️ Feuille non référencée dans SCHEMA_REGISTRY : " + defs[di].nom, "WARN");
        }
      }
    }
    if (missingRegistry > 5) {
      _diagLog("[DIAGNOSTIC] ⚠️ ... et " + (missingRegistry - 5) + " autre(s) feuille(s) non référencée(s)", "WARN");
    }
    if (missingRegistry === 0) {
      Logger.log("✅ SCHEMA_REGISTRY complet : " + Object.keys(registeredSheets).length + " feuilles référencées");
    } else {
      rapport.push("SCHEMA_REGISTRY incomplet: " + missingRegistry + " feuille(s) manquante(s)");
    }
  } else {
    _diagLog("[DIAGNOSTIC] ❌ SCHEMA_REGISTRY vide ou absent", "ERROR");
    rapport.push("SCHEMA_REGISTRY vide ou absent");
  }

  // --- 6. Vérification version schema (migration) ---
  _verifierVersionSchemaDiag(ss);

  // --- Résumé ---
  Logger.log("=== DIAGNOSTIC AVANCÉ : " + rapport.length + " PROBLÈME(S) ===");
  if (rapport.length > 0) {
    for (var k = 0; k < rapport.length; k++) {
      Logger.log("  → " + rapport[k]);
    }
  } else {
    Logger.log("✅ Tous les checks avancés sont OK");
  }
}


// ============================================================
// 3. RÉPARER TOUT — Crée les feuilles manquantes + admin + config
// ============================================================

function reparerTout() {
  Logger.log("=== RÉPARATION MIA·PEV V5.1 ===");

  var ss = SpreadsheetApp.getActiveSpreadsheet();

  // Étape 1 : Créer les feuilles manquantes et réparer headers
  _creerFeuillesManquantes(ss);

  // Étape 2 : Vérifier/créer l'admin
  _verifierOuCreerAdmin(ss);

  // Étape 3 : Initialiser la roadmap si vide
  _verifierRoadmap(ss);

  // Étape 4 : Initialiser PARAMETRES si vide
  _verifierParametres(ss);

  // Étape 5 : Initialiser PARAMETRES_ROLES si vide ou obsolète
  _verifierParametresRoles(ss);

  // Étape 6 : Initialiser MANIFEST et SCHEMA_REGISTRY
  _verifierManifest(ss);

  Logger.log("=== RÉPARATION TERMINÉE ===");
  Logger.log("Exécutez diagnosticComplet() pour vérifier");
  Logger.log("Puis testSessionAdmin() pour tester le login");
}


// ============================================================
// 4. TEST SESSION — Simule un login admin et vérifie la session
// ============================================================

function testSessionAdmin() {
  Logger.log("=== TEST SESSION ADMIN ===");

  // Test login
  var result = login("admin", "MIAPEV_CHANGE_ME_2025");
  Logger.log("Login résultat : " + JSON.stringify(result));

  if (!result || !result.ok) {
    _diagLog("[DIAGNOSTIC] ❌ Login échoué : " + (result ? result.erreur : "null"), "ERROR");
    Logger.log("→ Vérifiez que reparerTout() a bien été exécuté");
    return;
  }

  Logger.log("✅ Login OK — token=" + result.session.token.substring(0, 16) + "...");
  Logger.log("   role=" + result.session.role);

  // Test verifierSession
  var sess = verifierSession("admin", result.session.token);
  Logger.log("verifierSession : " + JSON.stringify(sess));

  if (sess && sess.ok) {
    Logger.log("✅ Session valide — role=" + sess.role);
  } else {
    _diagLog("[DIAGNOSTIC] ❌ Session invalide — " + (sess ? sess.erreur : "null"), "ERROR");
  }

  // Test getSystemHealth
  var health = getSystemHealth("admin", result.session.token);
  if (health && health.ok) {
    Logger.log("✅ getSystemHealth OK — " + health.feuillesOk + "/" + health.feuillesTotal + " feuilles");
  } else {
    _diagLog("[DIAGNOSTIC] ❌ getSystemHealth KO — " + (health ? health.erreur : "null"), "ERROR");
  }

  // Test getAllUsers
  var users = getAllUsers("admin", result.session.token);
  if (users && users.ok) {
    Logger.log("✅ getAllUsers OK — " + users.users.length + " utilisateur(s)");
  } else {
    _diagLog("[DIAGNOSTIC] ❌ getAllUsers KO — " + (users ? users.erreur : "null"), "ERROR");
  }

  // Test getRoadmapStats
  var roadmap = getRoadmapStats("admin", result.session.token);
  if (roadmap && roadmap.ok) {
    Logger.log("✅ getRoadmapStats OK — " + roadmap.todo + " à faire");
  } else {
    _diagLog("[DIAGNOSTIC] ❌ getRoadmapStats KO — " + (roadmap ? roadmap.erreur : "null"), "ERROR");
  }

  Logger.log("=== FIN TEST SESSION ===");
  Logger.log("Si tout est OK, rechargez l'application web et reconnectez-vous");
}


// ============================================================
// 5. RESET SESSION — Force une nouvelle session admin
//    Utilisez ceci si vous êtes bloqué en session invalide
// ============================================================

function resetSessionAdmin() {
  Logger.log("=== RESET SESSION ADMIN ===");
  try {
    var cache = CacheService.getScriptCache();
    cache.remove("SESS_admin");
    Logger.log("✅ Session admin supprimée du cache");
    Logger.log("→ Reconnectez-vous depuis l'interface web");
  } catch(e) {
    _diagLog("[DIAGNOSTIC] ❌ Erreur reset : " + e.message, "ERROR");
  }
}


// ============================================================
// HELPERS PRIVÉS
// ============================================================

// -------------------------------------------------------
// _diagLog — Journalisation structurée avec waLogDAL si disponible
// -------------------------------------------------------
function _diagLog(message, gravite) {
  Logger.log(message);
  try {
    if (typeof waLogDAL === "function") {
      waLogDAL("DIAGNOSTIC", message, gravite || "INFO");
    }
  } catch(e) {
    /* waLogDAL peut ne pas être disponible */
  }
}


// -------------------------------------------------------
// _getToutesFeuillesDefs — Source unique de vérité pour les 77 feuilles
// -------------------------------------------------------
function _getToutesFeuillesDefs() {
  return [
    // MVP critiques
    { nom: "DATA_MASTER",               header: ["USER_ID","CODE","PASSWORD_HASH","PREMIER_LOGIN","STATUT","ROLE","DATE_MAJ"] },
    { nom: "GESTION_USERS",             header: ["USER_ID","CODE_ENTREPRISE","NOM_COMPLET","EMAIL","ROLE","STATUT","DATE_CREATION","DATE_MAJ"] },
    { nom: "DB_ENTREPRISES",            header: ["USER_ID","CODE_ENTREPRISE","NOM","SECTEUR","PAYS","DATE_CREATION","ETAPE_COURANTE","STATUT","DATE_MAJ","TYPE_ENTREPRISE"] },
    { nom: "PARCOURS",                  header: ["USER_ID","CODE_ENTREPRISE","ETAPE_COURANTE","ETAPES_VALIDEES","DATE_MAJ","STATUT_CALCUL","DATE_DERNIERE","WIZARD_VERSION"] },
    { nom: "FICHE_ENTREPRISE",          header: ["USER_ID","CODE_ENTREPRISE","NOM_ENTREPRISE","PROFIL","SECTEUR","PAYS","VILLE","DATE_CREATION_ENT","FORME_JURIDIQUE","CHIFFRE_AFFAIRES_REF","NB_EMPLOYES","DESCRIPTION","DATE_MAJ"] },
    { nom: "DONNEES_FINANCIERES_HISTO", header: ["USER_ID","CODE_ENTREPRISE","ANNEE","CHIFFRE_AFFAIRES","CHARGES_EXPLOIT","CHARGES_PERS","EBITDA","AMORTISSEMENTS","EBIT","CHARGES_FIN","RESULTAT_AVANT_IS","IS","RESULTAT_NET","IMMOBILISATIONS","STOCKS","CREANCES","DETTES_CT","DETTES_LT","CAPITAUX_PROPRES","TRESORERIE","FCF","BFR","DATE_SAISIE"] },
    { nom: "HYPOTHESES",                header: ["USER_ID","CODE_ENTREPRISE","RF","PRIME_RISQUE_MARCHE","BETA","PRIME_RISQUE_PAYS","KE","KD_BRUT","TAUX_IS","E_SUR_V","D_SUR_V","TAUX_CROISSANCE_LT","DATE_MAJ"] },
    { nom: "NORMALISATION",             header: ["USER_ID","CODE_ENTREPRISE","ANNEE","INDICATEUR","VALEUR_BRUTE","VALEUR_NORMALISEE","METHODE","DATE_CALCUL"] },
    { nom: "RATIOS_HISTORIQUES",        header: ["USER_ID","CODE_ENTREPRISE","ANNEE","MARGE_BRUTE","MARGE_EBITDA","MARGE_NETTE","ROE","ROA","GEARING","BFR_JOURS","DATE_CALCUL"] },
    { nom: "CALCUL_WACC",               header: ["USER_ID","CODE_ENTREPRISE","WACC","KE","KD","TAUX_IS","E_SUR_V","D_SUR_V","DATE_CALCUL"] },
    { nom: "CALCUL_DCF",                header: ["USER_ID","CODE_ENTREPRISE","ANNEE_PROJECTION","CA_PROJETE","EBITDA_PROJETE","FCF_PROJETE","FCF_ACTUALISE","VALEUR_TERMINALE","DATE_CALCUL"] },
    { nom: "MULTIPLES",                 header: ["USER_ID","CODE_ENTREPRISE","MULTIPLE_CA","MULTIPLE_EBITDA","MULTIPLE_PE","VALEUR_DCF","VALEUR_CA","VALEUR_EBITDA","VALEUR_PE","FOURCHETTE_BAS","FOURCHETTE_HAUT","DATE_CALCUL"] },
    { nom: "SYNTHESE_DECISION",         header: ["USER_ID","CODE_ENTREPRISE","SCORE_FIABILITE","WACC","VALEUR_DCF","FOURCHETTE_BAS","FOURCHETTE_HAUT","RECOMMANDATION","COMMENTAIRE_DECISION","DATE_SYNTHESE"] },
    { nom: "CHECK_CONTROLES",           header: ["USER_ID","CODE_ENTREPRISE","ETAPE","CONTROLE","STATUT","SCORE","DETAIL","DATE_CHECK"] },
    { nom: "FIABILITE_CONTROLES",       header: ["USER_ID","CODE_ENTREPRISE","NOM_CONTROLE","VALEUR","STATUT","SCORE_IMPACT","COMMENTAIRE","DATE_MAJ"] },
    { nom: "IMPORT_ENTREPRISE",         header: ["USER_ID","CODE_ENTREPRISE","NOM_CHAMP","VALEUR_IMPORTEE","STATUT_VALIDATION","DATE_IMPORT"] },
    { nom: "DONNEES_INCOMPLETES",       header: ["USER_ID","CODE_ENTREPRISE","CHAMP_MANQUANT","VALEUR_ATTENDUE","DATE_DETECTION"] },
    { nom: "LIVRABLES",                 header: ["USER_ID","CODE_ENTREPRISE","TYPE_LIVRABLE","URL_DRIVE","DATE_GENERATION","STATUT"] },
    { nom: "WACC",                      header: ["USER_ID","CODE_ENTREPRISE","WACC","KE","KD","DATE_MAJ"] },
    { nom: "DCF",                       header: ["USER_ID","CODE_ENTREPRISE","VALEUR_DCF","DATE_CALCUL"] },
    // Système
    { nom: "JOURNAL_GLOBAL",            header: ["DATE_HEURE","USER_ID","ROLE","ACTION","MODULE","COMMENTAIRE","GRAVITE"] },
    { nom: "JOURNAL_VALIDATION",        header: ["DATE","USER_ID","TYPE_USER","ACTION","MODULE","COMMENTAIRE","GRAVITE","VALIDE_PAR","DATE_VALID"] },
    { nom: "LOG_SYSTEM",                header: ["DATE_HEURE","USER_ID","ROLE","ACTION","MODULE","COMMENTAIRE","GRAVITE"] },
    { nom: "LOG_ADMIN",                 header: ["DATE_HEURE","USER_ID","ROLE","ACTION","MODULE","COMMENTAIRE","GRAVITE"] },
    { nom: "CONNEXION",                 header: ["USER_ID","CODE","TOKEN_HASH","DATE_CONNEXION","DATE_EXPIRATION","IP","STATUT"] },
    { nom: "PARAMETRES",                header: ["CLE","VALEUR","DESCRIPTION","DATE_MAJ"] },
    { nom: "PARAMETRES_ROLES",          header: ["ROLE","NIVEAU","MENUS_ACCESSIBLES","MODULES_AUTORISES","LECTURE","ECRITURE","SUPPRESSION","DATE_MAJ"] },
    { nom: "GESTION_TIMEOUTS",          header: ["USER_ID","CODE_ENTREPRISE","TYPE_TIMEOUT","DATE_DEBUT","DATE_DETECTION","STATUT"] },
    { nom: "DB_FINANCIERES_HISTO",      header: ["USER_ID","CODE_ENTREPRISE","ANNEE","CHIFFRE_AFFAIRES","EBITDA","RESULTAT_NET","TOTAL_BILAN","DATE_MAJ"] },
    { nom: "IMPORT",                    header: ["USER_ID","CODE_ENTREPRISE","NOM_FICHIER","TYPE","DATE_IMPORT","STATUT"] },
    { nom: "ROADMAP_OPERATIONNELLE",    header: ["#","NOM_FEUILLE","CATEGORIE","VERSION","STATUT","COMPLETUDE_PCT","DEPENDANCES","DATE_DEBUT","DATE_COMPLETION","NOTES"] },
    { nom: "ACCUEIL",                   header: ["CLE","VALEUR"] },
    // Moteurs
    { nom: "CAPTABLE",                  header: ["USER_ID","CODE_ENTREPRISE","ACTIONNAIRE","NB_ACTIONS","PCT","DATE_MAJ"] },
    { nom: "CAPTABLE_CALC",             header: ["USER_ID","CODE_ENTREPRISE","VALEUR","DATE_CALCUL"] },
    { nom: "HYPOTHESES_MARCHE",         header: ["USER_ID","CODE_ENTREPRISE","INDICATEUR","VALEUR","DATE_MAJ"] },
    { nom: "RATIOS_PREVISIONNELS",      header: ["USER_ID","CODE_ENTREPRISE","ANNEE","INDICATEUR","VALEUR","DATE_CALCUL"] },
    { nom: "PROJECTIONS_FINANCIERES",   header: ["USER_ID","CODE_ENTREPRISE","ANNEE","CA","EBITDA","FCF","DATE_CALCUL"] },
    { nom: "BENCHMARKS",                header: ["SECTEUR","INDICATEUR","VALEUR","SOURCE","DATE_MAJ"] },
    { nom: "SCENARIOS",                 header: ["USER_ID","CODE_ENTREPRISE","NOM_SCENARIO","WACC","CROISSANCE","VALEUR","DATE_CALCUL"] },
    { nom: "SENSIBILITES",              header: ["USER_ID","CODE_ENTREPRISE","PARAMETRE","VARIATION","IMPACT_VALEUR","DATE_CALCUL"] },
    { nom: "STRESS_TEST",               header: ["USER_ID","CODE_ENTREPRISE","SCENARIO","WACC","CROISSANCE","VALEUR","DATE_CALCUL"] },
    { nom: "VC_SCORECARD",              header: ["USER_ID","CODE_ENTREPRISE","CRITERE","SCORE","POIDS","DATE_MAJ"] },
    { nom: "ESG_IMPACT",                header: ["USER_ID","CODE_ENTREPRISE","DIMENSION","INDICATEUR","VALEUR","DATE_MAJ"] },
    { nom: "MEMORANDUM_INVESTISSEMENT", header: ["USER_ID","CODE_ENTREPRISE","SECTION","CONTENU","DATE_MAJ"] },
    { nom: "VUE_INVESTISSEUR",          header: ["USER_ID","CODE_ENTREPRISE","INDICATEUR","VALEUR","DATE_MAJ"] },
    // Documentation
    { nom: "LEXIQUE",                   header: ["TERME","ABREVIATION","CATEGORIE","DEFINITION","FORMULE","EXEMPLE","OHADA"] },
    { nom: "FORMULES_REFERENCE",        header: ["NOM","EXPRESSION","VARIABLES","SOURCE","CIBLE","VERSION","DATE_MAJ"] },
    { nom: "DATA_DICTIONARY",           header: ["FEUILLE","COLONNE","TYPE","DESCRIPTION","OBLIGATOIRE","VERSION"] },
    { nom: "VERSION_CONTROL",           header: ["VERSION","DATE","AUTEUR","DESCRIPTION","STATUT"] },
    { nom: "TEST_CASES",                header: ["ID","NOM","DESCRIPTION","RESULTAT_ATTENDU","STATUT"] },
    { nom: "ERROR_CODES",               header: ["CODE","MESSAGE","MODULE","RESOLUTION"] },
    { nom: "CHANGELOG",                 header: ["VERSION","DATE","TYPE","DESCRIPTION"] },
    { nom: "INFOS_OUTIL",               header: ["CLE","VALEUR","DATE_MAJ"] },
    { nom: "DOCUMENTATION",             header: ["SECTION","CONTENU","DATE_MAJ"] },
    // Config
    { nom: "BACKUP_CONFIG",             header: ["DATE","URL","TYPE","USER_ID"] },
    { nom: "HEALTHCHECK",               header: ["DATE","STATUT","NB_PROBLEMES","NB_CHECKS","RESUME_JSON"] },
    { nom: "NOTIFICATIONS",             header: ["USER_ID","TYPE","MESSAGE","DATE","LU"] },
    { nom: "CHARTE_GRAPHIQUE",          header: ["ELEMENT","COULEUR","DESCRIPTION"] },
    { nom: "HISTORIQUE_MODIFICATIONS",  header: ["DATE","USER_ID","FEUILLE","LIGNE","AVANT","APRES"] },
    { nom: "AUDIT_TRAIL",               header: ["DATE","USER_ID","ACTION","DETAIL","IP"] },
    { nom: "REGISTRE_ONGLETS",          header: ["NOM","CATEGORIE","VERSION","DATE_CREATION","STATUT"] },
    { nom: "DB_PROJECTIONS",            header: ["USER_ID","CODE_ENTREPRISE","ANNEE","CA","EBITDA","FCF","DATE_MAJ"] },
    { nom: "DB_NORMALISEES",            header: ["USER_ID","CODE_ENTREPRISE","ANNEE","INDICATEUR","VALEUR","DATE_MAJ"] },
    { nom: "REFERENTIEL_PAYS",          header: ["CODE_PAYS","NOM","REGION","DEVISE","PRIME_RISQUE","DATE_MAJ"] },
    { nom: "REFERENTIEL_SECTEURS",      header: ["CODE_SECTEUR","NOM","MULTIPLE_CA","MULTIPLE_EBITDA","BETA","DATE_MAJ"] },
    { nom: "PARAMETRES_ENTREPRISES",    header: ["USER_ID","CODE_ENTREPRISE","CLE","VALEUR","DATE_MAJ"] },
    // Import intelligent
    { nom: "IMPORT_FILES",              header: ["USER_ID","CODE_ENTREPRISE","FILE_ID","NOM_FICHIER","TYPE_FICHIER","TAILLE","DATE_UPLOAD","UPLOADED_BY","STATUT","DRIVE_FILE_ID","HASH_FICHIER","NB_LIGNES","NB_ERREURS"] },
    { nom: "IMPORT_QUEUE",              header: ["USER_ID","CODE_ENTREPRISE","FILE_ID","ETAPE","STATUT","DATE_DEBUT","DATE_FIN","TEMPS_EXECUTION","MESSAGE","ERREUR"] },
    { nom: "IMPORT_RAW_DATA",           header: ["USER_ID","CODE_ENTREPRISE","FILE_ID","SOURCE","CLE_ORIGINE","VALEUR_ORIGINE","CLE_NORMALISEE","VALEUR_NORMALISEE","UNITE","DEVISE","ANNEE","CONFIANCE","STATUT_VALIDATION"] },
    { nom: "IMPORT_MAPPING",            header: ["SOURCE_LABEL","LABEL_NORMALISE","CATEGORIE","SOUS_CATEGORIE","LANGUE","PAYS","OHADA","VERSION"] },
    { nom: "IMPORT_VALIDATION",         header: ["USER_ID","CODE_ENTREPRISE","FILE_ID","CHAMP","VALEUR_DETECTEE","VALEUR_VALIDEE","VALIDATED_BY","DATE_VALIDATION","SOURCE","CONFIANCE","COMMENTAIRE","ACTION"] },
    { nom: "IMPORT_ERRORS",             header: ["USER_ID","CODE_ENTREPRISE","FILE_ID","TYPE_ERREUR","GRAVITE","MESSAGE","SOURCE","DATE_ERREUR","RESOLU"] },
    { nom: "IMPORT_HISTORY",            header: ["USER_ID","CODE_ENTREPRISE","FILE_ID","NOM_FICHIER","TYPE_FICHIER","DATE_IMPORT","STATUT_FINAL","NB_CHAMPS_EXTRAITS","NB_VALIDES","NB_REJETES","SCORE_QUALITE","GEMINI_UTILISE","DUREE_MS"] },
    { nom: "IMPORT_SOURCES",            header: ["USER_ID","CODE_ENTREPRISE","FILE_ID","TYPE_DOCUMENT","NOM_FICHIER","DRIVE_FILE_ID","DATE_SOURCE","FIABILITE"] },
    { nom: "IMPORT_TEMPLATES",          header: ["TEMPLATE_ID","NOM_TEMPLATE","TYPE_FICHIER","PAYS","CABINET","DESCRIPTION","MAPPING_JSON","VERSION","DATE_MAJ"] },
    // Manifest & Schema — V5.1
    { nom: "MANIFEST",                  header: ["CLE","VALEUR","DESCRIPTION","DATE_MAJ"] },
    { nom: "SCHEMA_REGISTRY",           header: ["NOM_FEUILLE","COL_INDEX","NOM_COLONNE"] }
  ];
}


// -------------------------------------------------------
// _creerFeuillesManquantes — Crée les feuilles absentes + répare headers
// -------------------------------------------------------
function _creerFeuillesManquantes(ss) {
  var toutesFeuilles = _getToutesFeuillesDefs();
  var nbCrees = 0;
  var nbReparations = 0;

  for (var i = 0; i < toutesFeuilles.length; i++) {
    var def = toutesFeuilles[i];
    var sheet = ss.getSheetByName(def.nom);
    if (!sheet) {
      // Créer la feuille
      sheet = ss.insertSheet(def.nom);
      sheet.getRange(1, 1, 1, def.header.length).setValues([def.header]);
      sheet.getRange(1, 1, 1, def.header.length)
           .setBackground("#263238")
           .setFontColor("#FFFFFF")
           .setFontWeight("bold")
           .setFontSize(9);
      sheet.setFrozenRows(1);
      nbCrees++;
      Logger.log("[DIAGNOSTIC] ✅ Feuille créée : " + def.nom);
      Utilities.sleep(150);
    } else {
      // Vérifier et réparer les headers si nécessaire
      var lastCol = sheet.getLastColumn();
      var needsRepair = false;

      // Ajouter les colonnes manquantes à la fin
      if (lastCol < def.header.length) {
        for (var j = lastCol; j < def.header.length; j++) {
          sheet.getRange(1, j + 1).setValue(def.header[j]);
          sheet.getRange(1, j + 1)
               .setBackground("#263238")
               .setFontColor("#FFFFFF")
               .setFontWeight("bold")
               .setFontSize(9);
        }
        needsRepair = true;
        Logger.log("[DIAGNOSTIC] ✅ Headers réparés : " + def.nom + " (+" + (def.header.length - lastCol) + " colonne(s) ajoutée(s))");
      }

      // Corriger les en-têtes existants qui ne correspondent pas
      if (lastCol >= def.header.length) {
        var currentHeader = sheet.getRange(1, 1, 1, def.header.length).getValues()[0];
        var mismatchFound = false;
        for (var c = 0; c < def.header.length; c++) {
          if (String(currentHeader[c]) !== String(def.header[c])) {
            sheet.getRange(1, c + 1).setValue(def.header[c]);
            sheet.getRange(1, c + 1)
                 .setBackground("#263238")
                 .setFontColor("#FFFFFF")
                 .setFontWeight("bold")
                 .setFontSize(9);
            mismatchFound = true;
          }
        }
        if (mismatchFound && !needsRepair) {
          needsRepair = true;
          Logger.log("[DIAGNOSTIC] ✅ Headers corrigés : " + def.nom);
        }
      }

      if (needsRepair) {
        nbReparations++;
      }
    }
  }
  Logger.log("[DIAGNOSTIC] " + nbCrees + " feuille(s) créée(s), " + nbReparations + " header(s) réparé(s)");
}


// -------------------------------------------------------
// _verifierOuCreerAdmin — Crée le compte admin dans DATA_MASTER
// -------------------------------------------------------
function _verifierOuCreerAdmin(ss) {
  var sheet = ss.getSheetByName("DATA_MASTER");
  if (!sheet) {
    _diagLog("[DIAGNOSTIC] ❌ DATA_MASTER toujours absente après création — problème grave", "ERROR");
    return;
  }

  // Calculer le hash du mot de passe par défaut
  var pwdHash = _diagSha256("MIAPEV_CHANGE_ME_2025");

  // Vérifier si admin existe déjà
  var lastRow = sheet.getLastRow();
  if (lastRow >= 2) {
    var data = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (var i = 0; i < data.length; i++) {
      if (String(data[i][0]).trim() === "admin") {
        Logger.log("✅ Compte admin existe déjà");

        // Vérifier que le hash est correct
        var row = sheet.getRange(i + 2, 1, 1, 7).getValues()[0];
        if (!row[2]) {
          // Hash vide — le remettre
          sheet.getRange(i + 2, 3).setValue(pwdHash);
          Logger.log("✅ Hash admin corrigé (était vide)");
        }
        if (row[4] !== "ACTIF") {
          sheet.getRange(i + 2, 5).setValue("ACTIF");
          Logger.log("✅ Statut admin corrigé → ACTIF");
        }
        if (row[5] !== "SUPER_ADMIN" && row[5] !== "ADMIN") {
          sheet.getRange(i + 2, 6).setValue("SUPER_ADMIN");
          Logger.log("✅ Rôle admin corrigé → SUPER_ADMIN");
        }
        _verifierOuCreerAdminProfil(ss);
        return;
      }
    }
  }

  // Admin absent — le créer
  var nextRow = sheet.getLastRow() + 1;
  sheet.getRange(nextRow, 1, 1, 7).setValues([[
    "admin",
    "SYSTEM",
    pwdHash,
    "false",
    "ACTIF",
    "SUPER_ADMIN",
    new Date().toISOString()
  ]]);
  Logger.log("✅ Compte admin créé avec succès");
  Logger.log("   userId: admin");
  Logger.log("   Mot de passe: MIAPEV_CHANGE_ME_2025");
  Logger.log("   Rôle: SUPER_ADMIN");

  _verifierOuCreerAdminProfil(ss);
}


// -------------------------------------------------------
// _verifierOuCreerAdminProfil — Crée le profil admin dans GESTION_USERS
// -------------------------------------------------------
function _verifierOuCreerAdminProfil(ss) {
  var sheet = ss.getSheetByName("GESTION_USERS");
  if (!sheet) return;

  var lastRow = sheet.getLastRow();
  if (lastRow >= 2) {
    var data = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (var i = 0; i < data.length; i++) {
      if (String(data[i][0]).trim() === "admin") {
        Logger.log("✅ Profil admin dans GESTION_USERS existe");
        return;
      }
    }
  }

  var nextRow = sheet.getLastRow() + 1;
  sheet.getRange(nextRow, 1, 1, 8).setValues([[
    "admin",
    "SYSTEM",
    "Administrateur Système",
    "admin@miapev.local",
    "SUPER_ADMIN",
    "ACTIF",
    new Date().toISOString(),
    new Date().toISOString()
  ]]);
  Logger.log("✅ Profil admin créé dans GESTION_USERS");
}


// -------------------------------------------------------
// _verifierRoadmap — Initialise la roadmap opérationnelle
// -------------------------------------------------------
function _verifierRoadmap(ss) {
  var sheet = ss.getSheetByName("ROADMAP_OPERATIONNELLE");
  if (!sheet) return;

  var lastRow = sheet.getLastRow();
  if (lastRow >= 2) {
    Logger.log("✅ ROADMAP_OPERATIONNELLE déjà remplie (" + (lastRow - 1) + " lignes)");
    return;
  }

  // Remplir la roadmap minimale
  var feuilles = [
    [1,"DATA_MASTER","SYSTÈME","MVP"],
    [2,"GESTION_USERS","SYSTÈME","MVP"],
    [3,"DB_ENTREPRISES","SYSTÈME","MVP"],
    [4,"PARCOURS","NAVIGATION","MVP"],
    [5,"JOURNAL_GLOBAL","SYSTÈME","MVP"],
    [6,"LOG_SYSTEM","SYSTÈME","MVP"],
    [7,"LOG_ADMIN","SYSTÈME","MVP"],
    [8,"CONNEXION","SYSTÈME","MVP"],
    [9,"PARAMETRES","SYSTÈME","MVP"],
    [10,"ROADMAP_OPERATIONNELLE","SUIVI","MVP"],
    [11,"FICHE_ENTREPRISE","MÉTIER","MVP"],
    [12,"DONNEES_FINANCIERES_HISTO","MÉTIER","MVP"],
    [13,"HYPOTHESES","MÉTIER","MVP"],
    [14,"NORMALISATION","MÉTIER","MVP"],
    [15,"RATIOS_HISTORIQUES","MÉTIER","MVP"],
    [16,"CALCUL_WACC","MOTEURS","MVP"],
    [17,"CALCUL_DCF","MOTEURS","MVP"],
    [18,"CHECK_CONTROLES","MOTEURS","MVP"],
    [19,"MULTIPLES","MÉTIER","MVP"],
    [20,"SYNTHESE_DECISION","MÉTIER","MVP"],
    [21,"LIVRABLES","MÉTIER","MVP"],
    [22,"FIABILITE_CONTROLES","MÉTIER","MVP"],
    [23,"IMPORT_ENTREPRISE","MÉTIER","MVP"],
    [24,"DONNEES_INCOMPLETES","SYSTÈME","MVP"],
    [25,"IMPORT","SYSTÈME","MVP"],
    [26,"LEXIQUE","DOCUMENTATION","MVP"],
    [27,"FORMULES_REFERENCE","DOCUMENTATION","MVP"],
    [28,"DATA_DICTIONARY","DOCUMENTATION","MVP"],
    [29,"ACCUEIL","NAVIGATION","MVP"],
    [30,"WACC","MÉTIER","MVP"],
    [31,"DCF","MÉTIER","MVP"],
    [32,"GESTION_TIMEOUTS","SYSTÈME","MVP"],
    [33,"PARAMETRES_ROLES","SYSTÈME","MVP"],
    [34,"DB_FINANCIERES_HISTO","SYSTÈME","MVP"],
    [35,"JOURNAL_VALIDATION","SYSTÈME","MVP"]
  ];

  var rows = [];
  for (var i = 0; i < feuilles.length; i++) {
    var f = feuilles[i];
    rows.push([f[0], f[1], f[2], f[3], "🔴", 0, "", "", "", ""]);
  }
  sheet.getRange(2, 1, rows.length, 10).setValues(rows);
  Logger.log("✅ ROADMAP_OPERATIONNELLE initialisée avec " + rows.length + " lignes");
}


// -------------------------------------------------------
// _verifierParametres — Initialise PARAMETRES + corrige VERSION_APP
// -------------------------------------------------------
function _verifierParametres(ss) {
  var sheet = ss.getSheetByName("PARAMETRES");
  if (!sheet) return;

  var lastRow = sheet.getLastRow();

  // Si vide, initialiser avec tous les paramètres
  if (lastRow < 2) {
    var params = [
      ["MAX_ENTREPRISES_PAR_USER", "10", "Nombre max d'entreprises par utilisateur", new Date().toISOString()],
      ["TTL_SESSION_MINUTES", "30", "Durée de vie d'une session en minutes", new Date().toISOString()],
      ["SCORE_FIABILITE_MIN", "60", "Score minimum pour lancer le calcul", new Date().toISOString()],
      ["VERSION_APP", "V5.1", "Version de l'application", new Date().toISOString()],
      ["TAUX_XOF_EUR", "0.00152", "Taux de change XOF/EUR", new Date().toISOString()],
      ["PRIME_RISQUE_BENIN", "2.5", "Prime de risque pays Bénin (%)", new Date().toISOString()],
      ["PRIME_RISQUE_SENEGAL", "2.2", "Prime de risque pays Sénégal (%)", new Date().toISOString()],
      ["PRIME_RISQUE_CDI", "2.0", "Prime de risque pays Côte d'Ivoire (%)", new Date().toISOString()]
    ];

    sheet.getRange(2, 1, params.length, 4).setValues(params);
    Logger.log("✅ PARAMETRES initialisés avec " + params.length + " entrées");
    return;
  }

  // Vérifier et mettre à jour VERSION_APP si obsolète
  var data = sheet.getRange(2, 1, lastRow - 1, 4).getValues();
  for (var i = 0; i < data.length; i++) {
    if (String(data[i][0]) === "VERSION_APP" && String(data[i][1]) !== "V5.1") {
      var oldVersion = String(data[i][1]);
      sheet.getRange(i + 2, 2).setValue("V5.1");
      sheet.getRange(i + 2, 4).setValue(new Date().toISOString());
      _diagLog("[DIAGNOSTIC] ✅ VERSION_APP mis à jour : " + oldVersion + " → V5.1", "WARN");
    }
  }

  Logger.log("✅ PARAMETRES déjà initialisés");
}


// -------------------------------------------------------
// _verifierParametresRoles — Initialise PARAMETRES_ROLES (V5.1 — 8 colonnes)
// -------------------------------------------------------
function _verifierParametresRoles(ss) {
  var sheet = ss.getSheetByName("PARAMETRES_ROLES");
  if (!sheet) return;

  var lastCol = sheet.getLastColumn();
  var lastRow = sheet.getLastRow();

  // Migration : ancien format 4 colonnes → nouveau format 8 colonnes
  if (lastCol <= 4 && lastRow >= 1) {
    var oldHeader = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
    // Vérifier si c'est l'ancien format avec PERMISSIONS
    if (lastCol === 4 && String(oldHeader[2]) === "PERMISSIONS") {
      // Mise à jour du header vers 8 colonnes
      var newHeader = ["ROLE","NIVEAU","MENUS_ACCESSIBLES","MODULES_AUTORISES","LECTURE","ECRITURE","SUPPRESSION","DATE_MAJ"];
      sheet.getRange(1, 1, 1, 8).setValues([newHeader]);
      sheet.getRange(1, 1, 1, 8)
           .setBackground("#263238")
           .setFontColor("#FFFFFF")
           .setFontWeight("bold")
           .setFontSize(9);

      // Effacer les anciennes données et re-seeder
      if (lastRow >= 2) {
        sheet.getRange(2, 1, lastRow - 1, Math.max(lastCol, 8)).clearContent();
      }
      _seedParametresRoles(sheet);
      _diagLog("[DIAGNOSTIC] ✅ PARAMETRES_ROLES migré de 4 → 8 colonnes", "WARN");
      return;
    }
  }

  // Si données vides, seed
  if (lastRow < 2) {
    _seedParametresRoles(sheet);
    return;
  }

  // Vérifier que les 5 rôles sont présents
  var expectedRoles = ["SUPER_ADMIN", "ADMIN", "ASSISTANT", "USER", "VIEWER"];
  var data = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  var foundRoles = {};
  for (var i = 0; i < data.length; i++) {
    foundRoles[String(data[i][0])] = true;
  }
  var missingRoles = [];
  for (var j = 0; j < expectedRoles.length; j++) {
    if (!foundRoles[expectedRoles[j]]) {
      missingRoles.push(expectedRoles[j]);
    }
  }
  if (missingRoles.length > 0) {
    // Ajouter les rôles manquants
    var now = new Date().toISOString();
    var newRows = [];
    for (var k = 0; k < missingRoles.length; k++) {
      newRows.push(_buildRoleRow(missingRoles[k], now));
    }
    var nextRow = sheet.getLastRow() + 1;
    sheet.getRange(nextRow, 1, newRows.length, 8).setValues(newRows);
    _diagLog("[DIAGNOSTIC] ✅ Rôles ajoutés dans PARAMETRES_ROLES : " + missingRoles.join(", "), "WARN");
  } else {
    Logger.log("✅ PARAMETRES_ROLES déjà initialisé (" + (lastRow - 1) + " lignes)");
  }
}


// -------------------------------------------------------
// _seedParametresRoles — Insère les 5 rôles par défaut
// -------------------------------------------------------
function _seedParametresRoles(sheet) {
  var now = new Date().toISOString();
  var rows = [
    _buildRoleRow("SUPER_ADMIN", now),
    _buildRoleRow("ADMIN", now),
    _buildRoleRow("ASSISTANT", now),
    _buildRoleRow("USER", now),
    _buildRoleRow("VIEWER", now)
  ];
  sheet.getRange(2, 1, rows.length, 8).setValues(rows);
  Logger.log("✅ PARAMETRES_ROLES initialisé avec 5 rôles");
}


// -------------------------------------------------------
// _buildRoleRow — Construit une ligne de rôle pour PARAMETRES_ROLES
// -------------------------------------------------------
function _buildRoleRow(role, dateMaj) {
  var row;
  switch (role) {
    case "SUPER_ADMIN":
      row = ["SUPER_ADMIN", 5, "TOUS", "TOUS", "OUI", "OUI", "OUI", dateMaj];
      break;
    case "ADMIN":
      row = ["ADMIN", 4, "ACCUEIL,ENTREPRISES,CALCULS,PARAMETRES,UTILISATEURS,ROADMAP,IMPORT", "METIER,ADMIN,EXPORT,DAL,WIZARD,CORE,IMPORT,TEMPLATE", "OUI", "OUI", "OUI", dateMaj];
      break;
    case "ASSISTANT":
      row = ["ASSISTANT", 3, "ACCUEIL,ENTREPRISES,CALCULS,IMPORT", "METIER,IMPORT,WIZARD", "OUI", "OUI", "NON", dateMaj];
      break;
    case "USER":
      row = ["USER", 2, "ACCUEIL,ENTREPRISES,CALCULS", "METIER,WIZARD,IMPORT", "OUI", "OUI", "NON", dateMaj];
      break;
    case "VIEWER":
      row = ["VIEWER", 1, "ACCUEIL,ENTREPRISES", "METIER", "OUI", "NON", "NON", dateMaj];
      break;
    default:
      row = [role, 0, "", "", "NON", "NON", "NON", dateMaj];
  }
  return row;
}


// -------------------------------------------------------
// _verifierManifest — Initialise MANIFEST + SCHEMA_REGISTRY (V5.1)
// -------------------------------------------------------
function _verifierManifest(ss) {
  var now = new Date().toISOString();

  // --- MANIFEST ---
  var manifestSheet = ss.getSheetByName("MANIFEST");
  if (manifestSheet) {
    var mLastRow = manifestSheet.getLastRow();
    var hasSchemaVersion = false;
    var hasVersionApp = false;

    if (mLastRow >= 2) {
      var mData = manifestSheet.getRange(2, 1, mLastRow - 1, 2).getValues();
      for (var i = 0; i < mData.length; i++) {
        if (String(mData[i][0]) === "SCHEMA_VERSION") hasSchemaVersion = true;
        if (String(mData[i][0]) === "VERSION_APP") hasVersionApp = true;
      }
    }

    var entries = [];
    if (!hasSchemaVersion) {
      entries.push(["SCHEMA_VERSION", "V5.1", "Version du schéma de base de données", now]);
    }
    if (!hasVersionApp) {
      entries.push(["VERSION_APP", "V5.1", "Version de l'application MIA·PEV", now]);
    }
    if (!hasSchemaVersion || !hasVersionApp) {
      // Vérifier aussi NB_FEUILLES
      var hasNbFeuilles = false;
      if (mLastRow >= 2) {
        var mData2 = manifestSheet.getRange(2, 1, mLastRow - 1, 1).getValues();
        for (var j = 0; j < mData2.length; j++) {
          if (String(mData2[j][0]) === "NB_FEUILLES") hasNbFeuilles = true;
        }
      }
      if (!hasNbFeuilles) {
        entries.push(["NB_FEUILLES", String(_getToutesFeuillesDefs().length), "Nombre total de feuilles dans le classeur", now]);
      }
      var nextRow = manifestSheet.getLastRow() + 1;
      manifestSheet.getRange(nextRow, 1, entries.length, 4).setValues(entries);
      Logger.log("✅ MANIFEST complété avec " + entries.length + " entrée(s)");
    } else {
      // Mettre à jour SCHEMA_VERSION si obsolète
      if (mLastRow >= 2) {
        var mData3 = manifestSheet.getRange(2, 1, mLastRow - 1, 4).getValues();
        for (var k = 0; k < mData3.length; k++) {
          if (String(mData3[k][0]) === "SCHEMA_VERSION" && String(mData3[k][1]) !== "V5.1") {
            manifestSheet.getRange(k + 2, 2).setValue("V5.1");
            manifestSheet.getRange(k + 2, 4).setValue(now);
            _diagLog("[DIAGNOSTIC] ✅ MANIFEST SCHEMA_VERSION mis à jour → V5.1", "WARN");
          }
          if (String(mData3[k][0]) === "VERSION_APP" && String(mData3[k][1]) !== "V5.1") {
            manifestSheet.getRange(k + 2, 2).setValue("V5.1");
            manifestSheet.getRange(k + 2, 4).setValue(now);
            _diagLog("[DIAGNOSTIC] ✅ MANIFEST VERSION_APP mis à jour → V5.1", "WARN");
          }
        }
      }
      Logger.log("✅ MANIFEST déjà initialisé");
    }
  }

  // --- SCHEMA_REGISTRY ---
  var srSheet = ss.getSheetByName("SCHEMA_REGISTRY");
  if (srSheet) {
    var srLastRow = srSheet.getLastRow();
    if (srLastRow < 2) {
      // Peupler le SCHEMA_REGISTRY à partir des définitions
      var defs = _getToutesFeuillesDefs();
      var rows = [];
      for (var d = 0; d < defs.length; d++) {
        for (var c = 0; c < defs[d].header.length; c++) {
          rows.push([defs[d].nom, c, defs[d].header[c]]);
        }
      }
      if (rows.length > 0) {
        srSheet.getRange(2, 1, rows.length, 3).setValues(rows);
        Logger.log("✅ SCHEMA_REGISTRY peuplé avec " + rows.length + " entrées (" + defs.length + " feuilles)");
      }
    } else {
      Logger.log("✅ SCHEMA_REGISTRY déjà peuplé (" + (srLastRow - 1) + " entrées)");
    }
  }
}


// -------------------------------------------------------
// _verifierVersionSchemaDiag — Vérifie si une migration est requise
// -------------------------------------------------------
function _verifierVersionSchemaDiag(ss) {
  var manifestSheet = ss.getSheetByName("MANIFEST");
  if (!manifestSheet || manifestSheet.getLastRow() < 2) {
    _diagLog("[DIAGNOSTIC] ⚠️ MANIFEST absent ou vide — impossible de vérifier la version du schéma", "WARN");
    return;
  }

  var expectedVersion = "V5.1";
  if (typeof SYS !== "undefined" && SYS.VERSION_APP) {
    expectedVersion = SYS.VERSION_APP;
  }

  var mData = manifestSheet.getRange(2, 1, manifestSheet.getLastRow() - 1, 2).getValues();
  var schemaVersion = null;
  for (var i = 0; i < mData.length; i++) {
    if (String(mData[i][0]) === "SCHEMA_VERSION") {
      schemaVersion = String(mData[i][1]);
      break;
    }
  }

  if (!schemaVersion) {
    _diagLog("[DIAGNOSTIC] ❌ SCHEMA_VERSION absent du MANIFEST — exécutez reparerTout()", "ERROR");
  } else if (schemaVersion !== expectedVersion) {
    _diagLog("[DIAGNOSTIC] ⚠️ Migration requise : SCHEMA_VERSION = " + schemaVersion + " → " + expectedVersion, "WARN");
    _diagLog("[DIAGNOSTIC]   Exécutez reparerTout() pour mettre à jour le schéma", "WARN");
  } else {
    Logger.log("✅ Version schéma à jour : " + expectedVersion);
  }
}


// -------------------------------------------------------
// _diagSha256 — Calcul de hash SHA-256 (Google Apps Script)
// -------------------------------------------------------
function _diagSha256(input) {
  var bytes = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    input,
    Utilities.Charset.UTF_8
  );
  var hash = "";
  for (var i = 0; i < bytes.length; i++) {
    var b = bytes[i];
    if (b < 0) b += 256;
    var hex = b.toString(16);
    hash += (hex.length === 1 ? "0" : "") + hex;
  }
  return hash;
}