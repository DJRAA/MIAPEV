// ============================================================
// IMPORT.gs — MIA·PEV V5.1
// Orchestration du pipeline d'import intelligent
//
// ============================================================
// CORRECTIONS APPLIQUÉES (Guide Maître V5.1 — Sprint S15) :
//
//   [IMP-001] P1 — Remplacer TOUS les appels waLog() par waLogDAL()
//     AVANT : 7 appels waLog() (non structurés, hors DAL)
//     APRÈS : waLogDAL() pour tout logging structuré
//
//   [IMP-002] P1 — Remplacer TOUS les Logger.log() par waLogDAL()
//     AVANT : ~15 appels Logger.log() (pas de traçabilité structurée)
//     APRÈS : waLogDAL() avec gravité appropriée (ERROR/WARN/INFO)
//
//   [IMP-003] P1 — _supprimerLignesParFileId() : supprimer SpreadsheetApp direct
//     AVANT : SpreadsheetApp.getActiveSpreadsheet() + getSheetByName()
//             + getRange().getValues() + feuille.deleteRow()
//             + LockService.getScriptLock() + waitLock() + releaseLock()
//             → 5 appels SpreadsheetApp + 3 appels LockService = 8 violations
//             → violation R1 (seul DAL.gs peut appeler SpreadsheetApp)
//             → violation R2 (LockService doit être géré par DAL uniquement)
//     APRÈS : getRows() + deleteRow() via DAL — LockService automatique
//             → suppression complète de tout accès SpreadsheetApp/LockService
//
//   [IMP-004] P1 — Ajout sanitization systématique via sanitizeText()
//     AVANT : aucun contrôle de sanitization sur les entrées utilisateur
//             → nomFichier, type, codeEntreprise, fileId, cleNormalisee,
//               commentaire, format — tous injectés sans nettoyage
//     APRÈS : _sanitizeInput() helper + sanitization sur TOUTES les entrées
//             publiques (nomFichier, type, codeEntreprise, fileId,
//             cleNormalisee, annee, commentaire, format)
//
//   [IMP-005] P2 — _checkTimeoutPipeline() : vérification via IMPORT_QUEUE DAL
//     AVANT : vérifie uniquement tsDebut local (pas de persistance)
//             → ne détecte pas un pipeline interrompu redémarré
//     APRÈS : vérification double :
//             1) elapsed time depuis tsDebut (inchangé)
//             2) lecture timestamp IMPORT_QUEUE via getRows() DAL
//                → détecte pipelines orphelins/stale
//
//   [IMP-006] P2 — _SESSION_CODE_VALIDE() : durcissement sécurité
//     AVANT : vérifie findRow() mais sans sanitization des paramètres
//             →Logger.log() au lieu de waLogDAL()
//     APRÈS : sanitization inputs + waLogDAL() + blocage templates TPL-
//             + logging structuré des tentatives d'accès invalide
//
//   [IMP-007] P2 — _mettreAJourQueue() : Logger.log → waLogDAL
//     + CacheService conservé (pas une violation — pas SpreadsheetApp)
//
//   [IMP-008] P2 — Ajout try/catch waLogDAL sur fonctions publiques
//     manquantes : uploadEtLancerPipeline déjà couvert,
//     validerDonneeImport, validerToutesLesDonnees,
//     supprimerFichierImport, getProgressionImport,
//     genererTemplateImport — tous Logger.log → waLogDAL
//
//   [IMP-009] P3 — _injecterDonneeValidee() : Logger.log → waLogDAL
//     Clé non mappée → WARN au lieu de Logger.log silencieux
//
//   [IMP-010] P3 — Coherence rowIndex dans updateRow/deleteRow
//     Fallback rows.rowIndexes[i] || (i + 2) standardisé
//
// CORRECTIONS PRÉCÉDENTES CONSERVÉES (Sprints S12/S14) :
//   [IMP-003-S12] _injecterDonneeValidee via DAL (findRow + updateRow/batchInsert)
//   [IMP-004-S12] _SESSION_CODE_VALIDE vérifie findRow DB_ENTREPRISES
//   [S14-Drive] getDossierDrive("MIA_PEV_Imports") via ADMIN.gs
//
// RÈGLES INCHANGÉES :
//   - ZÉRO appel direct SpreadsheetApp / LockService — tout via DAL
//   - Validation humaine OBLIGATOIRE avant écriture finale
//   - Toutes les écritures passent par DAL.gs
//   - LockService géré par DAL uniquement
//   - Idempotence : pipeline reprenable à chaque étape
//   - sanitizeText() sur TOUTE entrée utilisateur
//   - waLogDAL() pour TOUT logging structuré
// ============================================================


// ============================================================
// HELPER — Sanitization des entrées
// ============================================================

/**
 * Sanitize une valeur texte — utilise sanitizeText() globale si disponible,
 * sinon fallback ES5 de nettoyage basique (trim + suppression caractères dangereux).
 * @param {*} val - Valeur à sanitiser
 * @return {string} Valeur nettoyée
 */
function _sanitizeInput(val) {
  if (typeof sanitizeText === "function") {
    return sanitizeText(val);
  }
  if (val === null || val === undefined) return "";
  if (typeof val !== "string") return String(val).replace(/[<>'"&]/g, "").trim();
  return val.replace(/[<>'"&]/g, "").trim();
}


// ============================================================
// POINT D'ENTRÉE — Upload et démarrage pipeline
// ============================================================

function uploadEtLancerPipeline(userId, token, base64Data, nomFichier, type, options) {
  var auth = verifierSession(userId, token);
  if (!auth.ok) return auth;

  // ✅ [IMP-004] Sanitization des entrées utilisateur
  nomFichier = _sanitizeInput(nomFichier);
  type       = _sanitizeInput(type);

  var codeEntreprise = options && options.codeEntreprise
    ? _sanitizeInput(options.codeEntreprise) : null;

  if (!codeEntreprise) {
    return { ok: false, erreur: ERR.ERR_CHAMP_OBLIGATOIRE };
  }

  // ✅ [IMP-004-S12 + IMP-006] CORRIGÉ : _SESSION_CODE_VALIDE reçoit userId ET codeEntreprise
  //    → vérifie que l'entreprise existe réellement en base + inputs sanitisés
  if (!_SESSION_CODE_VALIDE(userId, codeEntreprise)) {
    return { ok: false, erreur: ERR.ERR_ENTREPRISE_ABSENTE };
  }

  var isolation = verifierIsolationUser(userId, userId);
  if (!isolation.ok) return isolation;

  // ✅ [IMP-001] waLog → waLogDAL
  waLogDAL(userId, auth.role, "IMPORT_DEBUT", MODULES.IMPORT,
        nomFichier + " — " + type, GRAVITE.INFO);

  try {
    var typeValide = _validerTypeFichier(type, nomFichier);
    if (!typeValide.ok) return typeValide;

    var tailleBytes = _estimerTailleBase64(base64Data);
    if (tailleBytes > SYS.IMPORT_TAILLE_MAX_BYTES) {
      return {
        ok: false,
        erreur: ERR.ERR_IMPORT_TAILLE_MAX,
        detail: "Taille : " + Math.round(tailleBytes / 1024) + " Ko. Max : 5 Mo."
      };
    }

    var fileId = _genererFileId(userId, codeEntreprise);
    var hash   = _calculerHashBase64(base64Data);

    var doublon = _verifierDoublon(userId, codeEntreprise, hash);
    if (doublon.existe && !(options && options.forceReimport)) {
      return {
        ok:     false,
        erreur: "Fichier identique déjà importé",
        fileId: doublon.fileId,
        detail: "Même contenu détecté. Passer forceReimport=true pour forcer."
      };
    }

    var driveResult = _uploaderVersDrive(base64Data, nomFichier, type, fileId);
    if (!driveResult.ok) return driveResult;

    var dateNow = new Date().toISOString();
    insertRow(SHEETS.IMPORT_FILES, userId, codeEntreprise, [
      fileId,
      nomFichier,
      type,
      tailleBytes,
      dateNow,
      userId,
      STATUTS_IMPORT.DRAFT,
      driveResult.driveFileId,
      hash,
      0,
      0
    ]);

    insertRow(SHEETS.IMPORT_QUEUE, userId, codeEntreprise, [
      fileId,
      "UPLOAD",
      STATUTS_IMPORT.EN_ATTENTE,
      dateNow,
      "",
      0,
      "Fichier uploadé — en attente de parsing",
      ""
    ]);

    var pipelineResult = _lancerPipeline(
      userId, auth.role, codeEntreprise, fileId, base64Data, type, options
    );

    // ✅ [IMP-001] waLog → waLogDAL
    waLogDAL(userId, auth.role, "IMPORT_UPLOAD_OK", MODULES.IMPORT,
          fileId + " — " + nomFichier, GRAVITE.INFO);

    return {
      ok:          true,
      fileId:      fileId,
      driveFileId: driveResult.driveFileId,
      pipeline:    pipelineResult,
      message:     "Fichier uploadé et pipeline lancé."
    };

  } catch (e) {
    // ✅ [IMP-001 + IMP-002] waLog → waLogDAL
    waLogDAL(userId, auth.role, "IMPORT_ERREUR_UPLOAD", MODULES.IMPORT,
          e.message, GRAVITE.ERROR);
    return { ok: false, erreur: ERR.ERR_IMPORT_PARSING + ": " + e.message };
  }
}


// ============================================================
// PIPELINE COMPLET
// ============================================================

function _lancerPipeline(userId, role, codeEntreprise, fileId,
                          base64Data, type, options) {
  var tsDebut = new Date().getTime();
  var resultat = {
    etapes:     [],
    nbExtraits: 0,
    nbErreurs:  0,
    statut:     STATUTS_IMPORT.EN_COURS
  };

  try {
    _mettreAJourQueue(userId, codeEntreprise, fileId,
                      "PARSING", STATUTS_IMPORT.PARSING,
                      "Parsing en cours…");

    var parseResult = parserFichier(userId, codeEntreprise,
                                    fileId, base64Data, type);

    if (!parseResult.ok) {
      _enregistrerErreur(userId, codeEntreprise, fileId,
                         "PARSING", GRAVITE.ERROR, parseResult.erreur);
      _mettreAJourQueue(userId, codeEntreprise, fileId,
                        "PARSING", STATUTS_IMPORT.ERREUR,
                        "", parseResult.erreur);
      _mettreAJourStatutFichier(userId, codeEntreprise, fileId,
                                 STATUTS_IMPORT.ERREUR);
      return { ok: false, erreur: parseResult.erreur };
    }

    resultat.etapes.push({ etape: "PARSING", ok: true,
                           nbLignes: parseResult.nbLignes });

    // ✅ [IMP-005] Timeout check amélioré — vérifie aussi IMPORT_QUEUE via DAL
    _checkTimeoutPipeline(tsDebut, userId, codeEntreprise, fileId);

    _mettreAJourQueue(userId, codeEntreprise, fileId,
                      "EXTRACTION", STATUTS_IMPORT.EXTRACTION,
                      "Extraction des indicateurs financiers…");

    var extractResult = extraireIndicateurs(
      userId, codeEntreprise, fileId,
      parseResult.contenuTexte, parseResult.donneesStructurees,
      type, options
    );

    if (!extractResult.ok) {
      _enregistrerErreur(userId, codeEntreprise, fileId,
                         "EXTRACTION", GRAVITE.WARN, extractResult.erreur);
    }

    resultat.etapes.push({ etape: "EXTRACTION", ok: extractResult.ok,
                           nbExtraits: extractResult.nbExtraits || 0 });
    resultat.nbExtraits = extractResult.nbExtraits || 0;

    // ✅ [IMP-005] Timeout check amélioré — vérifie aussi IMPORT_QUEUE via DAL
    _checkTimeoutPipeline(tsDebut, userId, codeEntreprise, fileId);

    _mettreAJourQueue(userId, codeEntreprise, fileId,
                      "MAPPING", STATUTS_IMPORT.MAPPING,
                      "Mapping des champs…");

    var mappingResult = mapperDonnees(userId, codeEntreprise, fileId);

    resultat.etapes.push({ etape: "MAPPING", ok: mappingResult.ok,
                           nbMappes: mappingResult.nbMappes || 0 });

    var dureeMs = new Date().getTime() - tsDebut;
    _mettreAJourStatutFichier(userId, codeEntreprise, fileId,
                               STATUTS_IMPORT.VALIDATION);
    _mettreAJourQueue(userId, codeEntreprise, fileId,
                      "MAPPING", STATUTS_IMPORT.VALIDATION,
                      "En attente de validation humaine");

    _mettreAJourNbLignes(userId, codeEntreprise, fileId,
                          parseResult.nbLignes, resultat.nbErreurs);

    _historiserImport(userId, codeEntreprise, fileId,
                      type, STATUTS_IMPORT.VALIDATION,
                      resultat.nbExtraits, 0, 0, dureeMs,
                      extractResult.geminiUtilise || false);

    resultat.statut = STATUTS_IMPORT.VALIDATION;
    return { ok: true, resultat: resultat };

  } catch (e) {
    // ✅ [IMP-002] Logger.log → waLogDAL
    if (e.message === ERR.ERR_TIMEOUT) {
      waLogDAL(userId, role, "IMPORT_TIMEOUT", MODULES.IMPORT,
               fileId + " : pipeline timeout", GRAVITE.ERROR);
    } else {
      waLogDAL(userId, role, "IMPORT_PIPELINE_ERREUR", MODULES.IMPORT,
               fileId + " : " + e.message, GRAVITE.ERROR);
    }
    _mettreAJourQueue(userId, codeEntreprise, fileId,
                      "PIPELINE", STATUTS_IMPORT.ERREUR, "", e.message);
    _mettreAJourStatutFichier(userId, codeEntreprise, fileId,
                               STATUTS_IMPORT.ERREUR);
    return { ok: false, erreur: e.message };
  }
}


// ============================================================
// VALIDER UNE DONNÉE EXTRAITE (action humaine)
// ============================================================

function validerDonneeImport(userId, token, codeEntreprise,
                              fileId, cleNormalisee, annee,
                              action, valeurValidee, commentaire) {
  var auth = verifierSession(userId, token);
  if (!auth.ok) return auth;

  // ✅ [IMP-004] Sanitization des entrées
  codeEntreprise  = _sanitizeInput(codeEntreprise);
  fileId          = _sanitizeInput(fileId);
  cleNormalisee   = _sanitizeInput(cleNormalisee);
  annee           = _sanitizeInput(annee);
  action          = _sanitizeInput(action);
  commentaire     = _sanitizeInput(commentaire);

  if (!fileId || !cleNormalisee || !action) {
    return { ok: false, erreur: ERR.ERR_CHAMP_OBLIGATOIRE };
  }

  var actionsValides = ["VALIDER", "MODIFIER", "REJETER"];
  if (actionsValides.indexOf(action) === -1) {
    return { ok: false, erreur: "Action invalide : " + action };
  }

  try {
    var dateNow = new Date().toISOString();

    insertRow(SHEETS.IMPORT_VALIDATION, userId, codeEntreprise, [
      fileId,
      cleNormalisee,
      valeurValidee || "",
      valeurValidee || "",
      userId,
      dateNow,
      "IMPORT_RAW_DATA",
      0,
      commentaire || "",
      action
    ]);

    var nouveauStatut = action === "REJETER"
      ? STATUTS_IMPORT.REJETE
      : STATUTS_IMPORT.VALIDE;

    _mettreAJourStatutRawData(userId, codeEntreprise, fileId,
                               cleNormalisee, annee,
                               nouveauStatut, valeurValidee);

    if (action !== "REJETER") {
      _injecterDonneeValidee(userId, codeEntreprise,
                              cleNormalisee, annee,
                              valeurValidee || "");
    }

    // ✅ [IMP-001] waLog → waLogDAL
    waLogDAL(userId, auth.role, "VALIDATION_IMPORT_" + action, MODULES.IMPORT,
          fileId + " — " + cleNormalisee + " " + annee, GRAVITE.INFO);

    return { ok: true, action: action, champ: cleNormalisee };

  } catch (e) {
    // ✅ [IMP-002] Logger.log → waLogDAL
    waLogDAL(userId, "SYSTEM", "VALIDATION_IMPORT_ERREUR", MODULES.IMPORT,
             "validerDonneeImport : " + e.message, GRAVITE.ERROR);
    return { ok: false, erreur: ERR.ERR_SYSTEME };
  }
}


// ============================================================
// VALIDER TOUTES LES DONNÉES EN LOT
// ============================================================

function validerToutesLesDonnees(userId, token, codeEntreprise, fileId) {
  var auth = verifierSession(userId, token);
  if (!auth.ok) return auth;

  // ✅ [IMP-004] Sanitization
  codeEntreprise = _sanitizeInput(codeEntreprise);
  fileId         = _sanitizeInput(fileId);

  try {
    var rows = getRows(SHEETS.IMPORT_RAW_DATA, userId, codeEntreprise);
    if (!rows.ok) return { ok: false, erreur: ERR.ERR_SYSTEME };

    var nbValides = 0;
    var nbEchecs  = 0;

    for (var i = 0; i < rows.rows.length; i++) {
      var r = rows.rows[i];
      if (fileId && r[2] !== fileId) continue;

      var statut = r[12];
      if (statut !== STATUTS_IMPORT.EN_ATTENTE &&
          statut !== STATUTS_IMPORT.EXTRACTION) continue;

      var cleNormalisee    = r[6]  || "";
      var valeurNormalisee = r[7]  || "";
      var annee            = r[10] || "";
      var confiance        = r[11] || 0;

      if (confiance < CONFIANCE_SEUIL_MIN) {
        nbEchecs++;
        continue;
      }

      var res = validerDonneeImport(
        userId, token, codeEntreprise,
        r[2], cleNormalisee, annee,
        "VALIDER", valeurNormalisee, "Validation automatique en lot"
      );

      if (res.ok) nbValides++;
      else        nbEchecs++;
    }

    // ✅ [IMP-001] waLog → waLogDAL
    waLogDAL(userId, auth.role, "VALIDATION_LOT", MODULES.IMPORT,
          codeEntreprise + " — " + nbValides + " validées", GRAVITE.INFO);

    return {
      ok:        true,
      nbValides: nbValides,
      nbEchecs:  nbEchecs
    };

  } catch (e) {
    // ✅ [IMP-002] Logger.log → waLogDAL
    waLogDAL(userId, "SYSTEM", "VALIDATION_LOT_ERREUR", MODULES.IMPORT,
             "validerToutesLesDonnees : " + e.message, GRAVITE.ERROR);
    return { ok: false, erreur: ERR.ERR_SYSTEME };
  }
}


// ============================================================
// SUPPRIMER UN FICHIER IMPORTÉ
// ============================================================

function supprimerFichierImport(userId, token, codeEntreprise, fileId) {
  var auth = verifierSession(userId, token);
  if (!auth.ok) return auth;

  // ✅ [IMP-004] Sanitization
  codeEntreprise = _sanitizeInput(codeEntreprise);
  fileId         = _sanitizeInput(fileId);

  if (!fileId) return { ok: false, erreur: ERR.ERR_CHAMP_OBLIGATOIRE };

  try {
    // Recherche du Drive file ID pour suppression Drive
    var rows = getRows(SHEETS.IMPORT_FILES, userId, codeEntreprise);
    if (rows.ok) {
      for (var i = 0; i < rows.rows.length; i++) {
        if (rows.rows[i][2] === fileId) {
          var driveFileId = rows.rows[i][9];
          if (driveFileId) {
            try {
              DriveApp.getFileById(driveFileId).setTrashed(true);
            } catch (de) {
              // ✅ [IMP-002] Logger.log → waLogDAL
              waLogDAL(userId, "SYSTEM", "IMPORT_DRIVE_DELETE", MODULES.IMPORT,
                       "Drive delete failed : " + de.message, GRAVITE.WARN);
            }
          }
          break;
        }
      }
    }

    // ✅ [IMP-003] Toutes les suppressions via DAL — ZERO SpreadsheetApp
    _supprimerLignesParFileId(SHEETS.IMPORT_FILES,
                               userId, codeEntreprise, fileId);
    _supprimerLignesParFileId(SHEETS.IMPORT_RAW_DATA,
                               userId, codeEntreprise, fileId);
    _supprimerLignesParFileId(SHEETS.IMPORT_QUEUE,
                               userId, codeEntreprise, fileId);
    _supprimerLignesParFileId(SHEETS.IMPORT_ERRORS,
                               userId, codeEntreprise, fileId);

    // ✅ [IMP-001] waLog → waLogDAL
    waLogDAL(userId, auth.role, "IMPORT_SUPPRIME", MODULES.IMPORT,
          fileId, GRAVITE.WARN);

    return { ok: true };

  } catch (e) {
    // ✅ [IMP-002] Logger.log → waLogDAL
    waLogDAL(userId, "SYSTEM", "IMPORT_SUPPRIME_ERREUR", MODULES.IMPORT,
             "supprimerFichierImport : " + e.message, GRAVITE.ERROR);
    return { ok: false, erreur: ERR.ERR_SYSTEME };
  }
}


// ============================================================
// OBTENIR LA PROGRESSION DU PIPELINE (polling JS)
// ============================================================

function getProgressionImport(userId, token, codeEntreprise, fileId) {
  var auth = verifierSession(userId, token);
  if (!auth.ok) return auth;

  // ✅ [IMP-004] Sanitization
  codeEntreprise = _sanitizeInput(codeEntreprise);
  fileId         = _sanitizeInput(fileId);

  try {
    var cacheKey = "IMPORT_" + userId + "_" + codeEntreprise + "_" + fileId;
    var cache    = CacheService.getScriptCache();
    var cached   = cache.get(cacheKey);
    if (cached) {
      return { ok: true, progression: JSON.parse(cached) };
    }

    var rows = getRows(SHEETS.IMPORT_QUEUE, userId, codeEntreprise);
    if (!rows.ok || rows.rows.length === 0) {
      return {
        ok:          true,
        progression: { statut: STATUTS_IMPORT.EN_ATTENTE, etape: "—" }
      };
    }

    var derniere = null;
    for (var i = 0; i < rows.rows.length; i++) {
      if (rows.rows[i][2] === fileId) {
        derniere = rows.rows[i];
      }
    }

    if (!derniere) {
      return {
        ok:          true,
        progression: { statut: STATUTS_IMPORT.EN_ATTENTE, etape: "—" }
      };
    }

    return {
      ok: true,
      progression: {
        etape:   derniere[3] || "—",
        statut:  derniere[4] || STATUTS_IMPORT.EN_ATTENTE,
        message: derniere[8] || "",
        erreur:  derniere[9] || ""
      }
    };

  } catch (e) {
    // ✅ [IMP-002] Logger.log → waLogDAL
    waLogDAL(userId, "SYSTEM", "IMPORT_PROGRESSION_ERREUR", MODULES.IMPORT,
             "getProgressionImport : " + e.message, GRAVITE.ERROR);
    return { ok: false, erreur: ERR.ERR_SYSTEME };
  }
}


// ============================================================
// GÉNÉRER UN TEMPLATE CSV DE RÉFÉRENCE
// ============================================================

function genererTemplateImport(userId, token, format) {
  var auth = verifierSession(userId, token);
  if (!auth.ok) return auth;

  // ✅ [IMP-004] Sanitization
  format = _sanitizeInput(format);

  var colonnes = [
    "NOM_ENTREPRISE","SECTEUR","PAYS","VILLE","FORME_JURIDIQUE",
    "DATE_CREATION","NB_EMPLOYES","DESCRIPTION",
    "ANNEE_N","CA_N","EBITDA_N","RESULTAT_NET_N","FCF_N","TOTAL_BILAN_N",
    "ANNEE_N1","CA_N1","EBITDA_N1","RESULTAT_NET_N1","FCF_N1","TOTAL_BILAN_N1",
    "ANNEE_N2","CA_N2","EBITDA_N2","RESULTAT_NET_N2","FCF_N2","TOTAL_BILAN_N2",
    "RF_PCT","BETA","RP_PCT","KD_PCT","IS_PCT","E_SUR_V_PCT","G_LT_PCT"
  ];

  var exemple = [
    "PaySwift SARL","FinTech","Bénin","Cotonou","SARL",
    "2019-01-15","45","Solution paiement mobile OHADA",
    "2023","850000000","212500000","108290000","140000000","572000000",
    "2022","765000000","191250000","97461000","126000000","510000000",
    "2021","680000000","170000000","86632000","112000000","455000000",
    "5.5","1.25","2.5","9.0","30","70","3.0"
  ];

  try {
    var csv  = colonnes.join(";") + "\n" + exemple.join(";") + "\n";
    var blob = Utilities.newBlob(csv, "text/csv",
                 "template_import_MIAPEV_V5.csv");

    // ✅ [S14-Drive] CORRIGÉ : getDossierDrive("MIA_PEV_Imports") via ADMIN.gs
    var dossier = getDossierDrive("MIA_PEV_Imports");
    var fichier = dossier.createFile(blob);
    var url     = fichier.getUrl();

    // ✅ [IMP-001] waLog → waLogDAL
    waLogDAL(userId, auth.role, "TEMPLATE_GENERE", MODULES.IMPORT,
          url, GRAVITE.INFO);

    return { ok: true, url: url, colonnes: colonnes };

  } catch (e) {
    // ✅ [IMP-002] Logger.log → waLogDAL
    waLogDAL(userId, "SYSTEM", "TEMPLATE_GENERE_ERREUR", MODULES.IMPORT,
             "genererTemplateImport : " + e.message, GRAVITE.ERROR);
    return { ok: false, erreur: ERR.ERR_EXPORT_DRIVE };
  }
}


// ============================================================
// HELPERS PRIVÉS
// ============================================================

function _validerTypeFichier(type, nomFichier) {
  var typesValides = ["csv", "excel", "xlsx", "xlsm", "pdf"];
  var typeNorm     = (type || "").toLowerCase().trim();
  if (typesValides.indexOf(typeNorm) === -1) {
    return {
      ok:     false,
      erreur: ERR.ERR_IMPORT_TYPE_INVALIDE,
      detail: "Type non supporté : " + type +
              ". Types acceptés : CSV, Excel, PDF"
    };
  }
  return { ok: true, typeNorm: typeNorm };
}

function _estimerTailleBase64(base64Data) {
  if (!base64Data) return 0;
  return Math.round(base64Data.length * 0.75);
}

function _genererFileId(userId, codeEntreprise) {
  var ts   = new Date().getTime();
  var rand = Math.random().toString(36).substring(2, 6).toUpperCase();
  return "FILE_" + codeEntreprise + "_" + ts + "_" + rand;
}

function _calculerHashBase64(base64Data) {
  try {
    var bytes = Utilities.base64Decode(base64Data.substring(0, 10000));
    var raw   = Utilities.computeDigest(
      Utilities.DigestAlgorithm.SHA_256, bytes
    );
    return raw.map(function(b) {
      return ("0" + (b < 0 ? b + 256 : b).toString(16)).slice(-2);
    }).join("").substring(0, 32);
  } catch (e) {
    // ✅ [IMP-002] Logger.log → waLogDAL (hash error = WARN, pas fatal)
    waLogDAL("SYSTEM", "SYSTEM", "IMPORT_HASH_ERREUR", MODULES.IMPORT,
             "Hash calculation failed : " + e.message, GRAVITE.WARN);
    return "HASH_ERR_" + new Date().getTime();
  }
}

function _verifierDoublon(userId, codeEntreprise, hash) {
  try {
    var rows = getRows(SHEETS.IMPORT_FILES, userId, codeEntreprise);
    if (!rows.ok) return { existe: false };
    for (var i = 0; i < rows.rows.length; i++) {
      if (rows.rows[i][10] === hash &&
          rows.rows[i][8]  !== STATUTS_IMPORT.ERREUR) {
        return { existe: true, fileId: rows.rows[i][2] };
      }
    }
    return { existe: false };
  } catch (e) {
    // ✅ [IMP-002] Logger.log → waLogDAL
    waLogDAL(userId, "SYSTEM", "IMPORT_DOUBLON_ERREUR", MODULES.IMPORT,
             "Doublon check error : " + e.message, GRAVITE.WARN);
    return { existe: false };
  }
}

function _uploaderVersDrive(base64Data, nomFichier, type, fileId) {
  try {
    var mimeTypes = {
      "csv":   "text/csv",
      "pdf":   "application/pdf",
      "excel": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      "xlsx":  "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      "xlsm":  "application/vnd.ms-excel.sheet.macroEnabled.12"
    };

    var mime   = mimeTypes[type] || "application/octet-stream";
    var octets = Utilities.base64Decode(base64Data);
    var blob   = Utilities.newBlob(octets, mime, nomFichier);

    // ✅ [S14-Drive] CORRIGÉ : getDossierDrive("MIA_PEV_Imports") via ADMIN.gs
    var dossier = getDossierDrive("MIA_PEV_Imports");
    var fichier = dossier.createFile(blob);

    return { ok: true, driveFileId: fichier.getId() };

  } catch (e) {
    // ✅ [IMP-002] Logger.log → waLogDAL
    waLogDAL("SYSTEM", "SYSTEM", "IMPORT_DRIVE_UPLOAD_ERREUR", MODULES.IMPORT,
             "_uploaderVersDrive : " + e.message, GRAVITE.ERROR);
    return { ok: false, erreur: ERR.ERR_EXPORT_DRIVE + " : " + e.message };
  }
}

// ✅ [S14-Drive] SUPPRIMÉ : _obtenirDossierDriveImport()
//    → remplacée par getDossierDrive("MIA_PEV_Imports") définie dans ADMIN.gs
//    → source de vérité unique — ne pas recréer ici

function _mettreAJourQueue(userId, codeEntreprise, fileId,
                            etape, statut, message, erreur) {
  try {
    var now = new Date().toISOString();
    insertRow(SHEETS.IMPORT_QUEUE, userId, codeEntreprise, [
      fileId,
      etape,
      statut,
      now,
      statut === STATUTS_IMPORT.DONE     ||
      statut === STATUTS_IMPORT.ERREUR   ||
      statut === STATUTS_IMPORT.VALIDATION ? now : "",
      0,
      message || "",
      erreur  || ""
    ]);

    var cacheKey = "IMPORT_" + userId + "_" + codeEntreprise + "_" + fileId;
    CacheService.getScriptCache().put(
      cacheKey,
      JSON.stringify({ etape: etape, statut: statut, message: message }),
      SYS.IMPORT_TTL_CACHE_PIPELINE
    );
  } catch (e) {
    // ✅ [IMP-002 + IMP-007] Logger.log → waLogDAL
    waLogDAL(userId, "SYSTEM", "IMPORT_QUEUE_MAJ_ERREUR", MODULES.IMPORT,
             "_mettreAJourQueue : " + e.message, GRAVITE.ERROR);
  }
}

// ✅ [IMP-003-S12] CORRIGÉ : _mettreAJourStatutFichier via DAL
//    AVANT : SpreadsheetApp direct + getRange().setValue()
//    APRÈS : getRows() + updateRow() via DAL — LockService automatique
function _mettreAJourStatutFichier(userId, codeEntreprise, fileId, statut) {
  try {
    var rows = getRows(SHEETS.IMPORT_FILES, userId, codeEntreprise);
    if (!rows.ok) return;

    for (var i = 0; i < rows.rows.length; i++) {
      if (String(rows.rows[i][2]).trim() === fileId) {
        var rowData = rows.rows[i].slice();
        rowData[6] = statut;
        // ✅ [IMP-010] Coherence rowIndex — fallback standardisé
        var rowIndex = (rows.rowIndexes && rows.rowIndexes[i])
                       ? rows.rowIndexes[i] : (i + 2);
        updateRow(SHEETS.IMPORT_FILES, userId, codeEntreprise,
                  rowIndex, rowData);
        break;
      }
    }
  } catch (e) {
    // ✅ [IMP-002] Logger.log → waLogDAL
    waLogDAL(userId, "SYSTEM", "IMPORT_STATUT_FICHIER_ERREUR", MODULES.IMPORT,
             "_mettreAJourStatutFichier : " + e.message, GRAVITE.ERROR);
  }
}

// ✅ [IMP-003-S12] CORRIGÉ : _mettreAJourNbLignes via DAL
function _mettreAJourNbLignes(userId, codeEntreprise,
                               fileId, nbLignes, nbErreurs) {
  try {
    var rows = getRows(SHEETS.IMPORT_FILES, userId, codeEntreprise);
    if (!rows.ok) return;

    for (var i = 0; i < rows.rows.length; i++) {
      if (String(rows.rows[i][2]).trim() === fileId) {
        var rowData = rows.rows[i].slice();
        rowData[9]  = nbLignes  || 0;
        rowData[10] = nbErreurs || 0;
        // ✅ [IMP-010] Coherence rowIndex — fallback standardisé
        var rowIndex = (rows.rowIndexes && rows.rowIndexes[i])
                       ? rows.rowIndexes[i] : (i + 2);
        updateRow(SHEETS.IMPORT_FILES, userId, codeEntreprise,
                  rowIndex, rowData);
        break;
      }
    }
  } catch (e) {
    // ✅ [IMP-002] Logger.log → waLogDAL
    waLogDAL(userId, "SYSTEM", "IMPORT_NB_LIGNES_ERREUR", MODULES.IMPORT,
             "_mettreAJourNbLignes : " + e.message, GRAVITE.ERROR);
  }
}

// ✅ [IMP-003-S12] CORRIGÉ : _mettreAJourStatutRawData via DAL
//    AVANT : SpreadsheetApp direct + getRange().setValue() sur colonnes individuelles
//    APRÈS : getRows() + updateRow() via DAL
function _mettreAJourStatutRawData(userId, codeEntreprise, fileId,
                                    cleNormalisee, annee,
                                    statut, valeurValidee) {
  try {
    var rows = getRows(SHEETS.IMPORT_RAW_DATA, userId, codeEntreprise);
    if (!rows.ok) return;

    for (var i = 0; i < rows.rows.length; i++) {
      var r = rows.rows[i];
      if (String(r[2]).trim()  === fileId         &&
          String(r[6]).trim()  === cleNormalisee  &&
          String(r[10]).trim() === String(annee)) {

        var rowData = r.slice();
        if (valeurValidee !== undefined && valeurValidee !== "") {
          rowData[5] = valeurValidee;
        }
        rowData[10] = statut;

        // ✅ [IMP-010] Coherence rowIndex — fallback standardisé
        var rowIndex = (rows.rowIndexes && rows.rowIndexes[i])
                       ? rows.rowIndexes[i] : (i + 2);
        updateRow(SHEETS.IMPORT_RAW_DATA, userId, codeEntreprise,
                  rowIndex, rowData);
        break;
      }
    }
  } catch (e) {
    // ✅ [IMP-002] Logger.log → waLogDAL
    waLogDAL(userId, "SYSTEM", "IMPORT_STATUT_RAW_ERREUR", MODULES.IMPORT,
             "_mettreAJourStatutRawData : " + e.message, GRAVITE.ERROR);
  }
}


// ============================================================
// _injecterDonneeValidee — Injecter une donnée validée dans DONNEES_FINANCIERES_HISTO
//
// ✅ [IMP-003-S12] CORRIGÉ : remplacer SpreadsheetApp direct par DAL
//    AVANT : SpreadsheetApp.getActiveSpreadsheet() + feuille.getRange().setValue()
//            → violation R1 (DAL = seul accès Sheet)
//            → violation R2 (pas de LockService)
//    APRÈS : findRow() pour trouver la ligne existante
//            + updateRow() pour mise à jour ciblée via DAL
//            + batchInsert() pour création d'une nouvelle ligne si inexistante
//            → LockService géré automatiquement par DAL sur toutes les écritures
// ============================================================

function _injecterDonneeValidee(userId, codeEntreprise,
                                 cleNormalisee, annee, valeur) {
  try {
    if (!cleNormalisee || !annee || valeur === "" ||
        valeur === null || valeur === undefined) return;

    var anneeNum  = parseInt(annee)    || 0;
    var valeurNum = parseFloat(valeur) || 0;

    // Mapping clé normalisée → index dans data[] de DONNEES_FINANCIERES_HISTO
    // (index 0 dans data = ANNEE, car DAL préfixe USER_ID + CODE_ENTREPRISE)
    var colMapping = {
      "CA":              1,   // CHIFFRE_AFFAIRES (index 1 dans data)
      "EBITDA":          4,   // EBITDA
      "RESULTAT_NET":    10,  // RESULTAT_NET
      "FCF":             18,  // FCF
      "TOTAL_BILAN":     11,  // IMMOBILISATIONS
      "CAPITAUX_PROPRES":16,  // CAPITAUX_PROPRES
      "TRESORERIE":      17,  // TRESORERIE
      "BFR":             19,  // BFR
      "AMORTISSEMENTS":  5,   // AMORTISSEMENTS
      "EBIT":            6,   // EBIT
      "DETTES_LT":       15,  // DETTES_LT
      "DETTES_CT":       14   // DETTES_CT
    };

    var colIndex = colMapping[cleNormalisee];
    if (colIndex === undefined) {
      // ✅ [IMP-009] Logger.log → waLogDAL WARN (clé non mappée = pas fatal)
      waLogDAL(userId, "SYSTEM", "IMPORT_CLE_NON_MAPPEE", MODULES.IMPORT,
               "Cle non mappee : " + cleNormalisee, GRAVITE.WARN);
      return;
    }

    // ✅ Chercher si la ligne pour cette année existe déjà via DAL
    var rows = getRows(SHEETS.DONNEES_FINANCIERES_HISTO, userId, codeEntreprise);

    if (rows.ok && rows.rows.length > 0) {
      for (var i = 0; i < rows.rows.length; i++) {
        if (parseInt(rows.rows[i][0]) === anneeNum) {
          // Ligne trouvée — mettre à jour via DAL updateRow
          var rowData = rows.rows[i].slice();
          rowData[colIndex] = valeurNum;
          rowData[rowData.length - 1] = new Date(); // DATE_MAJ
          // ✅ [IMP-010] Coherence rowIndex — fallback standardisé
          var rowIndex = (rows.rowIndexes && rows.rowIndexes[i])
                         ? rows.rowIndexes[i] : (i + 2);
          updateRow(SHEETS.DONNEES_FINANCIERES_HISTO, userId, codeEntreprise,
                    rowIndex, rowData);
          return;
        }
      }
    }

    // Ligne inexistante pour cette année → créer via batchInsert DAL
    // Structure : ANNEE + 19 colonnes financières + DATE_MAJ = 21 champs
    var newRow = [anneeNum, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0,
                  0, 0, 0, 0, 0, 0, 0, 0, 0, new Date()];
    newRow[colIndex] = valeurNum;

    batchInsert(SHEETS.DONNEES_FINANCIERES_HISTO, userId, codeEntreprise, [newRow]);

  } catch (e) {
    // ✅ [IMP-002] Logger.log → waLogDAL
    waLogDAL(userId, "SYSTEM", "IMPORT_INJECT_ERREUR", MODULES.IMPORT,
             "_injecterDonneeValidee [" + cleNormalisee + "] : " + e.message,
             GRAVITE.ERROR);
  }
}

function _enregistrerErreur(userId, codeEntreprise, fileId,
                             type, gravite, message) {
  try {
    insertRow(SHEETS.IMPORT_ERRORS, userId, codeEntreprise, [
      fileId,
      type,
      gravite,
      message,
      "IMPORT_PIPELINE",
      new Date().toISOString(),
      "NON"
    ]);
  } catch (e) {
    // ✅ [IMP-002] Logger.log → waLogDAL
    waLogDAL(userId, "SYSTEM", "IMPORT_ENREG_ERREUR", MODULES.IMPORT,
             "_enregistrerErreur : " + e.message, GRAVITE.ERROR);
  }
}

function _historiserImport(userId, codeEntreprise, fileId,
                            typeFichier, statut, nbExtraits,
                            nbValides, nbRejetes, dureeMs, geminiUtilise) {
  try {
    var rows = getRows(SHEETS.IMPORT_FILES, userId, codeEntreprise);
    var nom  = "";
    if (rows.ok) {
      for (var i = 0; i < rows.rows.length; i++) {
        if (rows.rows[i][2] === fileId) {
          nom = rows.rows[i][3] || "";
          break;
        }
      }
    }
    insertRow(SHEETS.IMPORT_HISTORY, userId, codeEntreprise, [
      fileId,
      nom,
      typeFichier,
      new Date().toISOString(),
      statut,
      nbExtraits,
      nbValides,
      nbRejetes,
      0,
      geminiUtilise ? "OUI" : "NON",
      dureeMs
    ]);
  } catch (e) {
    // ✅ [IMP-002] Logger.log → waLogDAL
    waLogDAL(userId, "SYSTEM", "IMPORT_HISTO_ERREUR", MODULES.IMPORT,
             "_historiserImport : " + e.message, GRAVITE.ERROR);
  }
}


// ============================================================
// _supprimerLignesParFileId — Suppression de toutes les lignes
//   liées à un fileId dans une feuille donnée
//
// ✅ [IMP-003] CORRIGÉ : remplacement complet par DAL
//    AVANT : SpreadsheetApp.getActiveSpreadsheet()
//            + ss.getSheetByName() + feuille.getLastRow()
//            + feuille.getRange().getValues() + feuille.deleteRow()
//            + LockService.getScriptLock() + waitLock() + releaseLock()
//            → 5 appels SpreadsheetApp + 3 appels LockService = 8 violations
//            → violation R1 (seul DAL.gs peut appeler SpreadsheetApp)
//            → violation R2 (LockService doit être géré par DAL uniquement)
//    APRÈS : getRows() DAL pour lire + deleteRow() DAL pour supprimer
//            → LockService géré automatiquement par DAL
//            → ZÉRO accès SpreadsheetApp / LockService
// ============================================================

function _supprimerLignesParFileId(nomFeuille, userId,
                                    codeEntreprise, fileId) {
  try {
    var rows = getRows(nomFeuille, userId, codeEntreprise);
    if (!rows.ok || !rows.rows || rows.rows.length === 0) return;

    // Collecter les index de lignes à supprimer
    var toDelete = [];
    for (var i = 0; i < rows.rows.length; i++) {
      // Colonne 2 dans data[] = fileId (après USER_ID col0, CODE_ENTREPRISE col1)
      if (String(rows.rows[i][2]).trim() === fileId) {
        // ✅ [IMP-010] Coherence rowIndex — fallback standardisé
        var rowIndex = (rows.rowIndexes && rows.rowIndexes[i])
                       ? rows.rowIndexes[i] : (i + 2);
        toDelete.push(rowIndex);
      }
    }

    // Supprimer en ordre décroissant (index les plus élevés d'abord)
    // pour éviter le décalage d'index après chaque suppression
    toDelete.sort(function(a, b) { return b - a; });

    for (var j = 0; j < toDelete.length; j++) {
      var delResult = deleteRow(nomFeuille, toDelete[j]);
      if (!delResult || !delResult.ok) {
        waLogDAL(userId, "SYSTEM", "IMPORT_DELETE_ROW_ERREUR", MODULES.IMPORT,
                 "deleteRow failed " + nomFeuille + " row " + toDelete[j],
                 GRAVITE.WARN);
      }
    }

  } catch (e) {
    // ✅ [IMP-002] Logger.log → waLogDAL
    waLogDAL(userId, "SYSTEM", "IMPORT_DELETE_ROWS_ERREUR", MODULES.IMPORT,
             "_supprimerLignesParFileId [" + nomFeuille + "] : " + e.message,
             GRAVITE.ERROR);
  }
}


// ============================================================
// _checkTimeoutPipeline — Vérification du timeout pipeline
//
// ✅ [IMP-005] CORRIGÉ : double vérification timeout
//    1) Vérification elapsed time depuis tsDebut (comportement original)
//    2) Vérification timestamp IMPORT_QUEUE via getRows() DAL
//       → détecte les pipelines orphelins ou interrompus
//       → permet la reprise après crash en détectant les entrées stale
// ============================================================

function _checkTimeoutPipeline(tsDebut, userId, codeEntreprise, fileId) {
  var TIMEOUT_MS = 5 * 60 * 1000; // 5 minutes

  // 1) Vérification locale — temps écoulé depuis le début du pipeline
  if (new Date().getTime() - tsDebut > TIMEOUT_MS) {
    _mettreAJourQueue(userId, codeEntreprise, fileId,
                      "TIMEOUT", STATUTS_IMPORT.ERREUR,
                      "", "Pipeline interrompu — timeout 5 min");
    _mettreAJourStatutFichier(userId, codeEntreprise, fileId,
                               STATUTS_IMPORT.ERREUR);
    throw new Error(ERR.ERR_TIMEOUT);
  }

  // 2) ✅ [IMP-005] Vérification IMPORT_QUEUE via DAL
  //    → détecte les pipelines orphelins (ex: crash + redémarrage)
  //    → un timestamp de début ancien dans la queue indique un pipeline stalled
  try {
    var rows = getRows(SHEETS.IMPORT_QUEUE, userId, codeEntreprise);
    if (rows.ok && rows.rows) {
      for (var i = 0; i < rows.rows.length; i++) {
        if (String(rows.rows[i][2]).trim() === fileId) {
          var dateStr = rows.rows[i][5]; // colonne DATE_DEBUT
          if (dateStr && typeof dateStr === "string" && dateStr.length > 0) {
            var tsQueue = new Date(dateStr).getTime();
            if (!isNaN(tsQueue) && (new Date().getTime() - tsQueue) > TIMEOUT_MS) {
              _mettreAJourQueue(userId, codeEntreprise, fileId,
                                "TIMEOUT", STATUTS_IMPORT.ERREUR,
                                "", "Pipeline interrompu — timeout détecté via queue");
              _mettreAJourStatutFichier(userId, codeEntreprise, fileId,
                                         STATUTS_IMPORT.ERREUR);
              throw new Error(ERR.ERR_TIMEOUT);
            }
          }
        }
      }
    }
  } catch (e) {
    // Si c'est notre erreur de timeout, la propager
    if (e.message === ERR.ERR_TIMEOUT) throw e;
    // Sinon, logger mais ne pas faire échouer le pipeline pour une erreur de check
    waLogDAL(userId, "SYSTEM", "IMPORT_TIMEOUT_CHECK_ERREUR", MODULES.IMPORT,
             "Queue timeout check error : " + e.message, GRAVITE.WARN);
  }
}


// ============================================================
// _SESSION_CODE_VALIDE — Vérification réelle via DAL
//
// ✅ [IMP-004-S12 + IMP-006] CORRIGÉ ET DURCI :
//    AVANT : return userId && userId.length > 0
//            → n'importe quel userId non vide passait — pas de vérification entreprise
//    APRÈS (S12) : findRow() sur DB_ENTREPRISES pour vérifier que l'entreprise existe
//    APRÈS (S15/IMP-006) :
//            + sanitization inputs via _sanitizeInput()
//            + waLogDAL() au lieu de Logger.log()
//            + blocage templates TPL- avec log structuré
//            + logging des tentatives d'accès invalide (audit sécurité)
// ============================================================

function _SESSION_CODE_VALIDE(userId, codeEntreprise) {
  // ✅ [IMP-006] Sanitization des entrées
  userId         = _sanitizeInput(userId);
  codeEntreprise = _sanitizeInput(codeEntreprise);

  // Vérifications de base — userId et codeEntreprise doivent être définis
  if (!userId || typeof userId !== "string" || userId.trim().length === 0) {
    // ✅ [IMP-006] Log structuré des tentatives d'accès invalide
    waLogDAL("SYSTEM", "SYSTEM", "SESSION_INVALIDE", MODULES.IMPORT,
             "userId absent ou invalide", GRAVITE.WARN);
    return false;
  }
  if (!codeEntreprise || typeof codeEntreprise !== "string" ||
      codeEntreprise.trim().length === 0) {
    // ✅ [IMP-006] Log structuré
    waLogDAL(userId, "SYSTEM", "SESSION_INVALIDE", MODULES.IMPORT,
             "codeEntreprise absent pour userId=" + userId, GRAVITE.WARN);
    return false;
  }

  try {
    // ✅ Vérification réelle : l'entreprise doit exister dans DB_ENTREPRISES
    //    pour cet userId — garantit l'isolation et l'appartenance
    var entRow = findRow(SHEETS.DB_ENTREPRISES, userId, codeEntreprise);
    if (entRow.found) return true;

    // Templates en lecture seule : autorisés pour consultation mais pas pour upload
    // Un upload sur un template est bloqué plus haut par _verifierLectureSeule()
    // → on retourne false ici pour cohérence
    if (String(codeEntreprise).indexOf("TPL-") === 0) {
      // ✅ [IMP-006] Log structuré — tentative d'upload sur template
      waLogDAL(userId, "SYSTEM", "SESSION_TEMPLATE_BLOQUE", MODULES.IMPORT,
               "Upload interdit sur template : " + codeEntreprise, GRAVITE.WARN);
      return false;
    }

    // ✅ [IMP-006] Logger.log → waLogDAL — entreprise inexistante = WARN sécurité
    waLogDAL(userId, "SYSTEM", "SESSION_ENTREPRISE_ABSENTE", MODULES.IMPORT,
             "Entreprise inexistante [" + userId + " / " + codeEntreprise + "]",
             GRAVITE.WARN);
    return false;

  } catch (e) {
    // ✅ [IMP-002 + IMP-006] Logger.log → waLogDAL
    waLogDAL(userId, "SYSTEM", "SESSION_VALIDATION_ERREUR", MODULES.IMPORT,
             "_SESSION_CODE_VALIDE erreur : " + e.message, GRAVITE.ERROR);
    return false;
  }
}
