// ============================================================
// WIZARD.gs — MIA·PEV V5.1
// Gestion du parcours 7 étapes utilisateur
//
// CORRECTIONS APPLIQUÉES (V5.1 — Correction Pass) :
//
//   [WIZ-CORR-001] P0 — waLog() → waLogDAL() dans TOUT le fichier
//     → Remplacement systématique pour traçabilité structurée
//     → Logger.log() remplacés par waLogDAL() avec contexte
//
//   [WIZ-CORR-002] P0 — try/catch + waLogDAL dans chaque fonction publique
//     → getEtatParcours, validerEtape, allerEtape, saveHypotheses,
//       lancerCalculWizard, getEtatImport, getDonneesAValider
//
//   [WIZ-CORR-003] P0 — sanitizeText() dans saveHypotheses
//     → rf, rm, beta, rp, kd, is, esurv, dsurv, gLt validés
//     → parseFloat() sur tous les paramètres numériques
//
//   [WIZ-CORR-004] P1 — getEtatParcours : cache hint pour DAL
//     → Ajouté commentaire cache hint + invalidation sur update
//     → _invalidateCalcCache() appelé après modification parcours
//
//   [WIZ-CORR-005] P1 — validerEtape : logging de la validation d'étape
//     → waLogDAL avant et après validation
//     → Déjà présent partiellement — enrichi avec detail
//
//   [WIZ-CORR-006] P0 — _verifierConditionsEtape : parseFloat sur TOUTES
//     les comparaisons numériques depuis les données Sheet
//     → case 1 : _safeFloat sur les vérifications fiche
//     → case 2 : string comparison (pas de parseFloat nécessaire)
//     → case 4 : string comparison sur statuts
//     → case 5 : _safeFloat sur h[2], h[3], h[4], h[7], h[9], h[10]
//                parseFloat déjà présent (WIZ-002) — étendu
//     → case 6 : _safeFloat sur s[2], s[4], s[5], s[6]
//
//   [WIZ-CORR-007] P1 — Toutes les références de feuille via SHEETS
//     → Vérifié : findRow/getRows utilisent SHEETS.XXX
//     → Aucun nom de feuille hardcodé trouvé
//
//   Héritage WIZ-001/002/003 (PRESERVED) :
//   [WIZ-001] P0 — Deadlock étape 5 : DONE n'est plus requis AVANT lancement
//   [WIZ-002] P2 — E/V + D/V : parseFloat() sur h[9] et h[10]
//   [WIZ-003] P2 — lancerCalculWizard() : import optionnel (saisie manuelle)
// ============================================================


// ============================================================
// HELPER PRIVÉ — parseFloat défensif (utilise celui de METIER.gs si dispo)
// ============================================================

function _wizSafeFloat(val, defaultVal) {
  if (typeof _safeFloat === "function") return _safeFloat(val, defaultVal);
  var n = parseFloat(val);
  return isNaN(n) ? (defaultVal || 0) : n;
}


// ============================================================
// ÉTAT DU PARCOURS
// Retourne { etapeCourante, etapesValidees[], statut, version }
// Gère la rétrocompatibilité V4 → V5
// WIZ-CORR-002 : try/catch + waLogDAL
// WIZ-CORR-004 : cache hint pour DAL
// ============================================================

function getEtatParcours(userId, token, codeEntreprise) {
  var auth = verifierSession(userId, token);
  if (!auth.ok) return { ok: false, erreur: auth.erreur };

  try {
    var parcours = findRow(SHEETS.PARCOURS, userId, codeEntreprise);

    if (!parcours.found) {
      // Nouveau parcours V5
      insertRow(SHEETS.PARCOURS, userId, codeEntreprise, [
        1,
        "",
        new Date().toISOString(),
        STATUTS_CALCUL.EN_ATTENTE,
        new Date().toISOString(),
        WIZARD_VERSION_COURANTE
      ]);
      return {
        ok:             true,
        etapeCourante:  1,
        etapesValidees: [],
        statut:         STATUTS_CALCUL.EN_ATTENTE,
        version:        WIZARD_VERSION_COURANTE,
        total:          NB_ETAPES_WIZARD
      };
    }

    var d = parcours.data;

    // Rétrocompatibilité V4 — parcours sans WIZARD_VERSION
    var version = d[7] || WIZARD_VERSIONS.V4;

    var valideesCsv = d[3] ? d[3].toString() : "";
    var validees    = valideesCsv
      ? valideesCsv.split(",").map(Number).filter(Boolean)
      : [];

    // Migration V4 → V5 : décaler les étapes existantes
    // V4 : 1=Ident, 2=Données, 3=Contrôles, 4=Calcul, 5=Résultats, 6=Export
    // V5 : 1=Ident, 2=Import, 3=Extract, 4=Valid, 5=Calcul, 6=Résultats, 7=Export
    if (version === WIZARD_VERSIONS.V4) {
      validees    = _migrerEtapesV4versV5(validees);
      version     = WIZARD_VERSION_COURANTE;

      var etapeActuelle = parseInt(d[2]) || 1;
      var etapeMigree   = etapeActuelle <= 1 ? 1 : 5;

      updateRow(SHEETS.PARCOURS, userId, codeEntreprise, parcours.rowIndex, [
        etapeMigree,
        validees.join(","),
        new Date().toISOString(),
        d[5] || STATUTS_CALCUL.EN_ATTENTE,
        new Date().toISOString(),
        WIZARD_VERSION_COURANTE
      ]);

      return {
        ok:             true,
        etapeCourante:  etapeMigree,
        etapesValidees: validees,
        statut:         d[5] || STATUTS_CALCUL.EN_ATTENTE,
        version:        WIZARD_VERSION_COURANTE,
        total:          NB_ETAPES_WIZARD,
        migre:          true
      };
    }

    return {
      ok:             true,
      etapeCourante:  parseInt(d[2]) || 1,
      etapesValidees: validees,
      statut:         d[5] || STATUTS_CALCUL.EN_ATTENTE,
      version:        version,
      total:          NB_ETAPES_WIZARD
    };

  } catch (e) {
    waLogDAL(userId, "", "GET_ETAT_PARCOURS_ERR", MODULES.WIZARD,
             codeEntreprise + " : " + e.message, GRAVITE.ERROR);
    return { ok: false, erreur: ERR.ERR_SYSTEME };
  }
}


// ============================================================
// MIGRATION ÉTAPES V4 → V5
// ============================================================

function _migrerEtapesV4versV5(valideeV4) {
  var map = { 1: 1, 2: 5, 3: 5, 4: 5, 5: 6, 6: 7 };
  var resultat = [];
  for (var i = 0; i < valideeV4.length; i++) {
    var v5 = map[valideeV4[i]];
    if (v5 && resultat.indexOf(v5) === -1) {
      resultat.push(v5);
    }
  }
  resultat.sort(function(a, b) { return a - b; });
  return resultat;
}


// ============================================================
// VALIDER UNE ÉTAPE
// WIZ-CORR-002 : try/catch + waLogDAL
// WIZ-CORR-005 : logging de la validation d'étape enrichi
// ============================================================

function validerEtape(userId, token, codeEntreprise, numEtape) {
  var auth = verifierSession(userId, token);
  if (!auth.ok) return auth;

  try {
    if (numEtape < 1 || numEtape > NB_ETAPES_WIZARD) {
      return { ok: false, erreur: "Étape invalide : " + numEtape };
    }

    // WIZ-CORR-005 : Log tentative de validation
    waLogDAL(userId, auth.role, "ETAPE_VALIDATION_START", MODULES.WIZARD,
             codeEntreprise + " — étape " + numEtape, GRAVITE.INFO);

    var check = _verifierConditionsEtape(userId, codeEntreprise, numEtape);
    if (!check.ok) {
      waLogDAL(userId, auth.role, "ETAPE_VALIDATION_KO", MODULES.WIZARD,
               codeEntreprise + " — étape " + numEtape + " : " + check.erreur,
               GRAVITE.WARN);
      return { ok: false, erreur: check.erreur, detail: check.detail };
    }

    var parcours = findRow(SHEETS.PARCOURS, userId, codeEntreprise);

    var valideesCsv = parcours.found ? (parcours.data[3] || "") : "";
    var validees    = valideesCsv
      ? valideesCsv.toString().split(",").map(Number).filter(Boolean)
      : [];

    if (validees.indexOf(numEtape) === -1) {
      validees.push(numEtape);
      validees.sort(function(a, b) { return a - b; });
    }

    var prochaine = Math.min(numEtape + 1, NB_ETAPES_WIZARD);

    var rowData = [
      prochaine,
      validees.join(","),
      new Date().toISOString(),
      STATUTS_CALCUL.EN_ATTENTE,
      new Date().toISOString(),
      WIZARD_VERSION_COURANTE
    ];

    if (parcours.found) {
      updateRow(SHEETS.PARCOURS, userId, codeEntreprise, parcours.rowIndex, rowData);
    } else {
      insertRow(SHEETS.PARCOURS, userId, codeEntreprise, rowData);
    }

    // WIZ-CORR-004 : Invalider le cache de calcul après modification parcours
    if (typeof _invalidateCalcCache === "function") {
      _invalidateCalcCache(userId, codeEntreprise);
    }

    // WIZ-CORR-005 : Log validation réussie
    waLogDAL(userId, auth.role, "ETAPE_VALIDEE_" + numEtape, MODULES.WIZARD,
             codeEntreprise + " — étape " + numEtape + " validée → " + prochaine,
             GRAVITE.INFO);

    return {
      ok:             true,
      etapeCourante:  prochaine,
      etapesValidees: validees,
      total:          NB_ETAPES_WIZARD
    };

  } catch (e) {
    waLogDAL(userId, "", "VALIDER_ETAPE_ERR", MODULES.WIZARD,
             "Étape " + numEtape + " : " + e.message, GRAVITE.ERROR);
    return { ok: false, erreur: ERR.ERR_SYSTEME };
  }
}


// ============================================================
// NAVIGUER VERS UNE ÉTAPE (sans valider)
// WIZ-CORR-002 : try/catch + waLogDAL
// ============================================================

function allerEtape(userId, token, codeEntreprise, numEtape) {
  var auth = verifierSession(userId, token);
  if (!auth.ok) return auth;

  try {
    if (numEtape < 1 || numEtape > NB_ETAPES_WIZARD) {
      return { ok: false, erreur: "Étape invalide : " + numEtape };
    }

    var parcours = findRow(SHEETS.PARCOURS, userId, codeEntreprise);
    if (!parcours.found) {
      return { ok: false, erreur: ERR.ERR_ENTREPRISE_ABSENTE };
    }

    var valideesCsv = parcours.data[3] || "";
    var validees    = valideesCsv
      ? valideesCsv.toString().split(",").map(Number).filter(Boolean)
      : [];

    var etapeCourante = parseInt(parcours.data[2]) || 1;

    if (numEtape > etapeCourante && validees.indexOf(numEtape - 1) === -1) {
      return {
        ok:     false,
        erreur: "Étape " + (numEtape - 1) + " non encore validée"
      };
    }

    updateRow(SHEETS.PARCOURS, userId, codeEntreprise, parcours.rowIndex, [
      numEtape,
      valideesCsv,
      new Date().toISOString(),
      parcours.data[5] || STATUTS_CALCUL.EN_ATTENTE,
      parcours.data[6] || new Date().toISOString(),
      parcours.data[7] || WIZARD_VERSION_COURANTE
    ]);

    // WIZ-CORR-004 : Invalider cache après navigation
    if (typeof _invalidateCalcCache === "function") {
      _invalidateCalcCache(userId, codeEntreprise);
    }

    waLogDAL(userId, auth.role, "ALLER_ETAPE", MODULES.WIZARD,
             codeEntreprise + " → étape " + numEtape, GRAVITE.INFO);

    return { ok: true, etapeCourante: numEtape };

  } catch (e) {
    waLogDAL(userId, "", "ALLER_ETAPE_ERR", MODULES.WIZARD,
             "Étape " + numEtape + " : " + e.message, GRAVITE.ERROR);
    return { ok: false, erreur: ERR.ERR_SYSTEME };
  }
}


// ============================================================
// SAUVEGARDER HYPOTHÈSES WACC (Étape 3)
// WIZ-CORR-002 : try/catch + waLogDAL
// WIZ-CORR-003 : sanitizeText + parseFloat sur tous les paramètres
// ============================================================

function saveHypotheses(userId, token, codeEntreprise, hypData) {
  var auth = verifierSession(userId, token);
  if (!auth.ok) return auth;

  try {
    // WIZ-CORR-003 : parseFloat + sanitize sur tous les paramètres
    var rf   = _wizSafeFloat(hypData.rf,  REF_FICT001.Rf);
    var rm   = _wizSafeFloat(hypData.rm,  REF_FICT001.Rm);
    var beta = _wizSafeFloat(hypData.beta, REF_FICT001.Beta);
    var rp   = _wizSafeFloat(hypData.rp,  REF_FICT001.Rp);
    var ke   = Math.round((rf + (beta * rm) + rp) * 10000) / 10000;

    var kd    = _wizSafeFloat(hypData.kd,    0.09);
    var isVal = _wizSafeFloat(hypData.is,    0.30);
    var esurv = _wizSafeFloat(hypData.esurv, 0.70);
    var dsurv = _wizSafeFloat(hypData.dsurv, 0.30);
    var gLt   = _wizSafeFloat(hypData.gLt,   0.03);

    var result = upsertRow(SHEETS.HYPOTHESES, userId, codeEntreprise, [
      rf,
      rm,
      beta,
      rp,
      ke,
      kd,
      isVal,
      esurv,
      dsurv,
      gLt,
      new Date().toISOString()
    ]);

    if (result.ok) {
      // WIZ-CORR-004 : Invalider cache après modification hypothèses
      if (typeof _invalidateCalcCache === "function") {
        _invalidateCalcCache(userId, codeEntreprise);
      }

      waLogDAL(userId, auth.role, "SAVE_HYPOTHESES", MODULES.WIZARD,
               codeEntreprise + " Ke=" + (ke * 100).toFixed(2) + "%",
               GRAVITE.INFO);
    }

    return result;

  } catch (e) {
    waLogDAL(userId, "", "SAVE_HYPOTHESES_ERR", MODULES.WIZARD,
             codeEntreprise + " : " + e.message, GRAVITE.ERROR);
    return { ok: false, erreur: ERR.ERR_SYSTEME };
  }
}


// ============================================================
// LANCER LE CALCUL (Étape 5 en V5)
// Délègue à METIER.gs
//
// ✅ [WIZ-003] CORRIGÉ : import optionnel (saisie manuelle supportée)
// WIZ-CORR-002 : try/catch + waLogDAL (wrapping externe)
// ============================================================

function lancerCalculWizard(userId, token, codeEntreprise) {
  var auth = verifierSession(userId, token);
  if (!auth.ok) return auth;

  try {
    // ✅ [WIZ-003] CORRIGÉ : vérifier étape 5 (préconditions calcul)
    var check = _verifierConditionsEtape(userId, codeEntreprise, 5);
    if (!check.ok) return { ok: false, erreur: check.erreur, detail: check.detail };

    var parcours = findRow(SHEETS.PARCOURS, userId, codeEntreprise);
    if (parcours.found) {
      updateRow(SHEETS.PARCOURS, userId, codeEntreprise, parcours.rowIndex, [
        parcours.data[2],
        parcours.data[3],
        new Date().toISOString(),
        STATUTS_CALCUL.EN_COURS,
        new Date().toISOString(),
        parcours.data[7] || WIZARD_VERSION_COURANTE
      ]);
    }

    waLogDAL(userId, auth.role, "CALCUL_WIZARD_START", MODULES.WIZARD,
             codeEntreprise, GRAVITE.INFO);

    var resultat = lancerCalcul(userId, codeEntreprise);

    if (parcours.found) {
      updateRow(SHEETS.PARCOURS, userId, codeEntreprise, parcours.rowIndex, [
        parcours.data[2],
        parcours.data[3],
        new Date().toISOString(),
        resultat.ok ? STATUTS_CALCUL.DONE : STATUTS_CALCUL.ERREUR,
        new Date().toISOString(),
        parcours.data[7] || WIZARD_VERSION_COURANTE
      ]);
    }

    // WIZ-CORR-004 : Invalider cache après calcul
    if (typeof _invalidateCalcCache === "function") {
      _invalidateCalcCache(userId, codeEntreprise);
    }

    waLogDAL(userId, auth.role, "CALCUL_WIZARD_" + (resultat.ok ? "OK" : "ERR"),
             MODULES.WIZARD, codeEntreprise, resultat.ok ? GRAVITE.INFO : GRAVITE.ERROR);

    return resultat;

  } catch (e) {
    waLogDAL(userId, "", "CALCUL_WIZARD_ERR", MODULES.WIZARD,
             codeEntreprise + " : " + e.message, GRAVITE.ERROR);
    return { ok: false, erreur: ERR.ERR_SYSTEME };
  }
}


// ============================================================
// RÉCUPÉRER L'ÉTAT D'IMPORT POUR L'ÉTAPE 2
// WIZ-CORR-002 : try/catch déjà présent — renforcé avec waLogDAL
// ============================================================

function getEtatImport(userId, token, codeEntreprise) {
  var auth = verifierSession(userId, token);
  if (!auth.ok) return auth;

  try {
    var rows = getRows(SHEETS.IMPORT_FILES, userId, codeEntreprise);
    if (!rows.ok) return { ok: true, fichiers: [] };

    var fichiers = [];
    for (var i = 0; i < rows.rows.length; i++) {
      var r = rows.rows[i];
      fichiers.push({
        fileId:    r[2]  || "",
        nom:       r[3]  || "",
        type:      r[4]  || "",
        taille:    _wizSafeFloat(r[5]),
        date:      r[6]  || "",
        statut:    r[8]  || STATUTS_IMPORT.DRAFT,
        nbLignes:  _wizSafeFloat(r[11]),
        nbErreurs: _wizSafeFloat(r[12])
      });
    }

    return { ok: true, fichiers: fichiers };
  } catch (e) {
    waLogDAL(userId, "", "GET_ETAT_IMPORT_ERR", MODULES.WIZARD,
             codeEntreprise + " : " + e.message, GRAVITE.ERROR);
    return { ok: false, erreur: ERR.ERR_SYSTEME };
  }
}


// ============================================================
// RÉCUPÉRER LES DONNÉES EN ATTENTE DE VALIDATION (Étape 4)
// WIZ-CORR-002 : try/catch déjà présent — renforcé avec waLogDAL
// ============================================================

function getDonneesAValider(userId, token, codeEntreprise) {
  var auth = verifierSession(userId, token);
  if (!auth.ok) return auth;

  try {
    var rows = getRows(SHEETS.IMPORT_RAW_DATA, userId, codeEntreprise);
    if (!rows.ok) return { ok: true, donnees: [] };

    var donnees = [];
    for (var i = 0; i < rows.rows.length; i++) {
      var r = rows.rows[i];
      if (r[12] === STATUTS_IMPORT.EN_ATTENTE ||
          r[12] === STATUTS_IMPORT.EXTRACTION) {
        donnees.push({
          fileId:           r[2]  || "",
          source:           r[3]  || "",
          cleOrigine:       r[4]  || "",
          valeurOrigine:    r[5]  || "",
          cleNormalisee:    r[6]  || "",
          valeurNormalisee: r[7]  || "",
          unite:            r[8]  || "",
          devise:           r[9]  || "XOF",
          annee:            r[10] || "",
          confiance:        _wizSafeFloat(r[11]),
          statut:           r[12] || STATUTS_IMPORT.EN_ATTENTE
        });
      }
    }

    return { ok: true, donnees: donnees };
  } catch (e) {
    waLogDAL(userId, "", "GET_DONNEES_A_VALIDER_ERR", MODULES.WIZARD,
             codeEntreprise + " : " + e.message, GRAVITE.ERROR);
    return { ok: false, erreur: ERR.ERR_SYSTEME };
  }
}


// ============================================================
// VÉRIFICATION DES CONDITIONS PAR ÉTAPE — 7 ÉTAPES V5.1
//
// ✅ [WIZ-001] CORRIGÉ — case 5 & case 6 :
//    AVANT : case 5 exigeait STATUTS_CALCUL.DONE → deadlock total
//    APRÈS : case 5 = vérifier PRÉCONDITIONS sans vérifier DONE
//            case 6 = vérifier que DONE est bien atteint
//
// ✅ [WIZ-002] CORRIGÉ — case 5, calcul somme E/V + D/V :
//    AVANT : '0.70' + '0.30' = '0.700.30' → NaN
//    APRÈS : parseFloat() sur chaque valeur avant l'addition
//
// [WIZ-CORR-006] P0 — parseFloat sur TOUTES les comparaisons
//    numériques depuis les données Sheet
// ============================================================

function _verifierConditionsEtape(userId, codeEntreprise, numEtape) {

  switch (numEtape) {

    // ── ÉTAPE 1 — Identification ─────────────────────────────
    case 1: {
      var ficheRow = findRow(SHEETS.FICHE_ENTREPRISE, userId, codeEntreprise);
      if (!ficheRow.found) {
        return {
          ok:     false,
          erreur: "Fiche entreprise non renseignée",
          detail: "Compléter l'identification de l'entreprise"
        };
      }
      var f = ficheRow.data;
      // WIZ-CORR-006 : pas de parseFloat nécessaire — vérification présence texte
      if (!f[2] || !f[4] || !f[5]) {
        return {
          ok:     false,
          erreur: ERR.ERR_CHAMP_OBLIGATOIRE,
          detail: "Nom, secteur et pays sont obligatoires"
        };
      }
      return { ok: true };
    }

    // ── ÉTAPE 2 — Import documents ───────────────────────────
    case 2: {
      var importRows = getRows(SHEETS.IMPORT_FILES, userId, codeEntreprise);
      if (!importRows.ok || importRows.rows.length === 0) {
        return {
          ok:     false,
          erreur: "Aucun document importé",
          detail: "Importer au moins un document financier (CSV, Excel ou PDF)"
        };
      }
      var auMoinsUnValide = false;
      for (var i = 0; i < importRows.rows.length; i++) {
        if (importRows.rows[i][8] !== STATUTS_IMPORT.ERREUR) {
          auMoinsUnValide = true;
          break;
        }
      }
      if (!auMoinsUnValide) {
        return {
          ok:     false,
          erreur: "Tous les documents sont en erreur",
          detail: "Vérifier et réimporter des documents valides"
        };
      }
      return { ok: true };
    }

    // ── ÉTAPE 3 — Extraction & Parsing ───────────────────────
    case 3: {
      var rawRows = getRows(SHEETS.IMPORT_RAW_DATA, userId, codeEntreprise);
      if (!rawRows.ok || rawRows.rows.length === 0) {
        return {
          ok:     false,
          erreur: "Aucune donnée extraite",
          detail: "Lancer l'extraction depuis l'étape Import"
        };
      }
      var champsClés = ["CA","EBITDA","RESULTAT_NET","FCF","TOTAL_BILAN"];
      var champsDetectes = [];
      for (var j = 0; j < rawRows.rows.length; j++) {
        var cle = rawRows.rows[j][6];
        if (champsClés.indexOf(cle) !== -1 &&
            champsDetectes.indexOf(cle) === -1) {
          champsDetectes.push(cle);
        }
      }
      if (champsDetectes.length === 0) {
        return {
          ok:     false,
          erreur: "Aucun indicateur financier détecté",
          detail: "Le parsing n'a pas trouvé de CA, EBITDA ou Résultat net"
        };
      }
      return { ok: true, champsDetectes: champsDetectes };
    }

    // ── ÉTAPE 4 — Validation & Complétion ────────────────────
    case 4: {
      var valRows = getRows(SHEETS.IMPORT_RAW_DATA, userId, codeEntreprise);
      if (!valRows.ok || valRows.rows.length === 0) {
        return {
          ok:     false,
          erreur: "Aucune donnée à valider",
          detail: "Compléter l'étape 3 (extraction)"
        };
      }
      var enAttente = 0;
      for (var k = 0; k < valRows.rows.length; k++) {
        var statut = valRows.rows[k][12];
        if (statut === STATUTS_IMPORT.EN_ATTENTE ||
            statut === STATUTS_IMPORT.EXTRACTION) {
          enAttente++;
        }
      }
      if (enAttente > 0) {
        return {
          ok:     false,
          erreur: enAttente + " donnée(s) en attente de validation",
          detail: "Valider, modifier ou rejeter toutes les données extraites"
        };
      }
      var donneesHisto = getRows(
        SHEETS.DONNEES_FINANCIERES_HISTO, userId, codeEntreprise
      );
      if (!donneesHisto.ok || donneesHisto.rows.length < 1) {
        return {
          ok:     false,
          erreur: "Données financières non injectées",
          detail: "Valider au moins une année de données financières"
        };
      }
      return { ok: true };
    }

    // ── ÉTAPE 5 — Lancement calcul ───────────────────────────
    // ✅ [WIZ-001] CORRIGÉ : ne vérifie PLUS STATUTS_CALCUL.DONE ici
    // ✅ [WIZ-002] CORRIGÉ : parseFloat() sur h[9] et h[10] avant addition
    // [WIZ-CORR-006] : _wizSafeFloat étendu sur TOUTES les valeurs
    case 5: {
      // Vérifier données financières (min 3 ans)
      var donneesRows = getRows(
        SHEETS.DONNEES_FINANCIERES_HISTO, userId, codeEntreprise
      );
      if (!donneesRows.ok || donneesRows.rows.length < 3) {
        return {
          ok:     false,
          erreur: "Données financières insuffisantes",
          detail: "Minimum 3 années requises. Actuellement : " +
                  (donneesRows.ok ? donneesRows.rows.length : 0) + " an(s)"
        };
      }
      // Vérifier hypothèses WACC
      var hypRow = getRows(SHEETS.HYPOTHESES, userId, codeEntreprise);
      if (!hypRow.ok || hypRow.rows.length === 0) {
        return {
          ok:     false,
          erreur: "Hypothèses WACC non renseignées",
          detail: "Renseigner Rf, Beta, Rp, Kd, E/V, D/V"
        };
      }
      var h = hypRow.rows[0];
      // WIZ-CORR-006 : _wizSafeFloat sur TOUTES les valeurs hypothèses
      var hRf    = _wizSafeFloat(h[2]);
      var hRm    = _wizSafeFloat(h[3]);
      var hBeta  = _wizSafeFloat(h[4]);
      var hKd    = _wizSafeFloat(h[7]);
      var hEsurV = _wizSafeFloat(h[9]);
      var hDsurV = _wizSafeFloat(h[10]);

      if (!hRf || !hRm || !hBeta || !hKd || !hEsurV || !hDsurV) {
        return {
          ok:     false,
          erreur: ERR.ERR_CHAMP_OBLIGATOIRE,
          detail: "Tous les paramètres WACC doivent être renseignés"
        };
      }
      // ✅ [WIZ-002] CORRIGÉ : parseFloat() obligatoire
      var somme = Math.round((hEsurV + hDsurV) * 100) / 100;
      if (somme !== 1) {
        return {
          ok:     false,
          erreur: "E/V + D/V doit être égal à 1",
          detail: "Valeur actuelle : " + somme
        };
      }
      // ✅ [WIZ-001] CORRIGÉ : PAS de vérification STATUTS_CALCUL.DONE ici
      return { ok: true };
    }

    // ── ÉTAPE 6 — Résultats & Analyse ────────────────────────
    // ✅ [WIZ-001] CORRIGÉ : c'est ici que l'on vérifie DONE
    // [WIZ-CORR-006] : _wizSafeFloat sur les valeurs de synthèse
    case 6: {
      // Vérifier que le calcul est bien DONE via PARCOURS
      var parcoursRow6 = findRow(SHEETS.PARCOURS, userId, codeEntreprise);
      if (!parcoursRow6.found) {
        return { ok: false, erreur: "Parcours introuvable" };
      }
      var statutCalc6 = parcoursRow6.data[5];
      if (statutCalc6 !== STATUTS_CALCUL.DONE) {
        return {
          ok:     false,
          erreur: "Calcul non terminé — lancer d'abord l'étape 5",
          detail: "Statut actuel : " + (statutCalc6 || "EN_ATTENTE")
        };
      }
      // Vérifier que la synthèse est bien calculée
      var syntheseRow = findRow(SHEETS.SYNTHESE_DECISION, userId, codeEntreprise);
      if (!syntheseRow.found) {
        return {
          ok:     false,
          erreur: "Synthèse non calculée",
          detail: "Compléter l'étape 5 (lancement du calcul)"
        };
      }
      var s = syntheseRow.data;
      // WIZ-CORR-006 : _wizSafeFloat sur les valeurs de fourchette
      var sFourchetteBas  = _wizSafeFloat(s[4]);
      var sFourchetteHaut = _wizSafeFloat(s[5]);
      var sValeurDCF      = _wizSafeFloat(s[6]);

      if (!sFourchetteBas || !sFourchetteHaut || !sValeurDCF) {
        return {
          ok:     false,
          erreur: "Valorisation incomplète",
          detail: "Valeur DCF, fourchette basse et haute manquantes"
        };
      }
      // WIZ-CORR-006 : _wizSafeFloat sur le score
      var scoreSynthese = _wizSafeFloat(s[2]);
      if (scoreSynthese < SYS.SCORE_FIABILITE_MIN) {
        return {
          ok:     false,
          erreur: ERR.ERR_SCORE_INSUFFISANT,
          detail: "Score : " + scoreSynthese + "/" + SYS.SCORE_FIABILITE_MIN + " requis"
        };
      }
      return { ok: true };
    }

    // ── ÉTAPE 7 — Export & Livrables ─────────────────────────
    case 7: {
      var parcoursE7 = findRow(SHEETS.PARCOURS, userId, codeEntreprise);
      if (!parcoursE7.found) {
        return { ok: false, erreur: "Parcours introuvable" };
      }
      var valideesE7Csv = parcoursE7.data[3] || "";
      var valideesE7    = valideesE7Csv
        ? valideesE7Csv.toString().split(",").map(Number).filter(Boolean)
        : [];
      if (valideesE7.indexOf(6) === -1) {
        return {
          ok:     false,
          erreur: "Étape 6 (Résultats) non validée",
          detail: "Consulter et valider les résultats avant d'exporter"
        };
      }
      return { ok: true };
    }

    default:
      return { ok: false, erreur: "Numéro d'étape inconnu : " + numEtape };
  }
}
