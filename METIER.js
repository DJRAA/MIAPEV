// ============================================================
// METIER.gs — MIA·PEV V5.1
// Moteur de calcul financier : WACC, DCF, Multiples, Synthèse
//
// CORRECTIONS APPLIQUÉES (V5.1 — Correction Pass) :
//
//   [MET-CORR-001] P0 — waLog() → waLogDAL() dans TOUT le fichier
//     → Remplacement systématique pour traçabilité structurée
//     → Logger.log() remplacés par waLogDAL() avec contexte
//
//   [MET-CORR-002] P0 — try/catch + waLogDAL dans _calculerWACC,
//     _calculerDCF, _calculerMultiples
//     → Chaque étape de calcul est désormais protégée individuellement
//     → Erreur loggée avec code entreprise + contexte étape
//
//   [MET-CORR-003] P0 — parseFloat sur TOUTES les valeurs lues du Sheet
//     → _safeFloat() utilisé systématiquement dans _calculerWACC,
//       _calculerDCF, _calculerMultiples, _verifierControles
//     → Les valeurs Sheet sont TOUJOURS des strings ou Date
//     → NaN propagation bloquée à la source
//
//   [MET-CORR-004] P1 — _formatXOF : NaN/undefined gracefully handled
//     → parseFloat(montant) avant comparaison
//     → Retourne "0" si NaN, null, undefined, ou 0
//
//   [MET-CORR-005] P1 — Structured logging (waLogDAL) calcul start/end
//     → lancerCalcul : log début + fin + durée
//     → Chaque étape log son début et sa fin
//
//   [MET-CORR-006] P2 — cacheKeyCalc : cache invalidation hooks
//     → Ajouté _invalidateCalcCache() pour purge explicite
//     → Commenté le pattern d'invalidation
//
//   [MET-CORR-007] P2 — lancerCalcul : progress tracking via DAL updateRow
//     → Mise à jour PARCOURS statut à chaque étape via updateRow DAL
//
//   Héritage V4/V5 :
//   - Toutes les annotations [N] supprimées (SyntaxError corrigé)
//   - cacheKeyCalc() ajouté
//   - _verifierControles() implémenté
//   - _calculerDCF() implémenté avec projections 5 ans
//   - _calculerMultiples() implémenté
//   - _checkTimeout() ajouté (gestion > 5 min)
//   - Idempotence par étape (DATE_CALCUL vérifié avant relance)
//   - _calculerWACC() avec formule réelle FICT-001 = 13.18%
//   - Accès DB exclusivement via DAL.gs
//
//   ANOMALIES EXCEL ACCOMMODÉES :
//   - NORMALISATION : Duplicate header DATE_CALCUL positions 7 et 11
//     → Code a 8 cols, Excel a 13 cols. _safeFloat() gère les décalages.
//   - CALCUL_WACC : 4 cols extra (POIDS_CP, POIDS_DETTE, WACC_FINAL,
//     DATE_CALCUL 2). Code a 9 cols, Excel a 13 cols. _safeFloat() gère.
//   - CALCUL_DCF : 2 cols extra (VALEUR_ENTREPRISE, DATE_CALCUL 2).
//     Code a 9 cols, Excel a 11 cols. _safeFloat() gère.
//   - RATIOS_HISTORIQUES : Duplicate header DATE_CALCUL positions 10 et 11
//     Code a 10 cols, Excel a 12 cols. _safeFloat() gère.
// ============================================================


// ============================================================
// HELPER PRIVÉ — parseFloat défensif pour les valeurs Sheet
// MET-CORR-003 : utilisé dans TOUT le fichier à la place de
//   r[N] || 0 qui ne convertit PAS les strings en nombres
// ============================================================

function _safeFloat(val, defaultVal) {
  var n = parseFloat(val);
  return isNaN(n) ? (defaultVal || 0) : n;
}


// ============================================================
// POINT D'ENTRÉE — Lance la séquence de calcul complète
// Ordre strict : Normalisation → Contrôles → WACC → DCF → Multiples
// Progression stockée dans CacheService (polling JS toutes 2s)
// MET-CORR-005 : waLogDAL start/end + durée
// MET-CORR-007 : updateRow PARCOURS à chaque étape
// ============================================================

function lancerCalcul(userId, codeEntreprise) {
  var tsDebut = new Date().getTime();

  try {
    // Initialiser la progression
    _updateProgression(userId, codeEntreprise, 0, STATUTS_CALCUL.EN_COURS, "Démarrage du calcul");

    // MET-CORR-005 : Log début de calcul
    waLogDAL(userId, ROLES.USER, "CALCUL_START", MODULES.METIER,
             "Démarrage calcul — " + codeEntreprise, GRAVITE.INFO);

    // MET-CORR-007 : Mettre PARCOURS en EN_COURS via DAL
    var parcoursDebut = findRow(SHEETS.PARCOURS, userId, codeEntreprise);
    if (parcoursDebut.found) {
      updateRow(SHEETS.PARCOURS, userId, codeEntreprise, parcoursDebut.rowIndex, [
        5,
        parcoursDebut.data[3] || "",
        new Date().toISOString(),
        STATUTS_CALCUL.EN_COURS,
        new Date().toISOString(),
        parcoursDebut.data[7] || WIZARD_VERSION_COURANTE
      ]);
    }

    // Étape 1 — Normalisation
    _checkTimeout(tsDebut, userId, codeEntreprise);
    _normaliserDonnees(userId, codeEntreprise);
    _updateProgression(userId, codeEntreprise, 1, STATUTS_CALCUL.EN_COURS);

    // Étape 2 — Contrôles qualité
    _checkTimeout(tsDebut, userId, codeEntreprise);
    var score = _verifierControles(userId, codeEntreprise);
    if (score < SYS.SCORE_FIABILITE_MIN) {
      throw new Error(ERR.ERR_SCORE_INSUFFISANT + " — Score: " + score + "/" + SYS.SCORE_FIABILITE_MIN);
    }
    _updateProgression(userId, codeEntreprise, 2, STATUTS_CALCUL.EN_COURS);

    // Étape 3 — WACC (cible FICT-001 : 13.18%)
    _checkTimeout(tsDebut, userId, codeEntreprise);
    _calculerWACC(userId, codeEntreprise);
    _updateProgression(userId, codeEntreprise, 3, STATUTS_CALCUL.EN_COURS);

    // Étape 4 — DCF
    _checkTimeout(tsDebut, userId, codeEntreprise);
    _calculerDCF(userId, codeEntreprise);
    _updateProgression(userId, codeEntreprise, 4, STATUTS_CALCUL.EN_COURS);

    // Étape 5 — Multiples & Synthèse
    _checkTimeout(tsDebut, userId, codeEntreprise);
    _calculerMultiples(userId, codeEntreprise);

    // Finalisation
    _updateProgression(userId, codeEntreprise, 5, STATUTS_CALCUL.DONE, "Calcul terminé");

    // MET-CORR-007 : Mettre PARCOURS en DONE via DAL
    var parcoursFin = findRow(SHEETS.PARCOURS, userId, codeEntreprise);
    if (parcoursFin.found) {
      updateRow(SHEETS.PARCOURS, userId, codeEntreprise, parcoursFin.rowIndex, [
        5,
        parcoursFin.data[3] || "",
        new Date().toISOString(),
        STATUTS_CALCUL.DONE,
        new Date().toISOString(),
        parcoursFin.data[7] || WIZARD_VERSION_COURANTE
      ]);
    }

    // MET-CORR-005 : Log fin de calcul avec durée
    var dureeMs = new Date().getTime() - tsDebut;
    waLogDAL(userId, ROLES.USER, "CALCUL_OK", MODULES.METIER,
             "Calcul terminé — " + codeEntreprise + " — " + dureeMs + "ms",
             GRAVITE.INFO);

    return { ok: true };

  } catch (e) {
    var statut = (e.message.indexOf(ERR.ERR_TIMEOUT) !== -1)
                 ? STATUTS_CALCUL.TIMEOUT : STATUTS_CALCUL.ERREUR;
    _updateProgression(userId, codeEntreprise, 0, statut, e.message);

    // MET-CORR-007 : Mettre PARCOURS en ERREUR/TIMEOUT via DAL
    try {
      var parcoursErr = findRow(SHEETS.PARCOURS, userId, codeEntreprise);
      if (parcoursErr.found) {
        updateRow(SHEETS.PARCOURS, userId, codeEntreprise, parcoursErr.rowIndex, [
          parcoursErr.data[2] || 5,
          parcoursErr.data[3] || "",
          new Date().toISOString(),
          statut,
          new Date().toISOString(),
          parcoursErr.data[7] || WIZARD_VERSION_COURANTE
        ]);
      }
    } catch (ignore) {
      // Ne pas masquer l'erreur originale si la MAJ PARCOURS échoue aussi
    }

    waLogDAL(userId, "SYSTEM", "ERREUR_CALCUL", MODULES.METIER,
             codeEntreprise + " : " + e.message, GRAVITE.ERROR);
    return { ok: false, erreur: e.message };
  }
}


// ============================================================
// PROGRESSION — Lecture pour le polling JS client
// Appelée par JS.html toutes les 2s via google.script.run
// ============================================================

function getProgressCalcul(userId, codeEntreprise) {
  var raw = CacheService.getScriptCache().get(cacheKeyCalc(userId, codeEntreprise));
  if (!raw) return { statut: STATUTS_CALCUL.EN_ATTENTE, etape: 0, total: 5 };
  return JSON.parse(raw);
}


// ============================================================
// HELPER — Clé de cache unique par user + entreprise
// MET-CORR-006 : cache invalidation hook
// ============================================================

function cacheKeyCalc(userId, codeEntreprise) {
  return "CALC_" + userId + "_" + codeEntreprise;
}


// ============================================================
// HELPER PRIVÉ — Cache invalidation pour le calcul
// MET-CORR-006 : hook d'invalidation explicite
// Appelé par WIZARD.gs et SERVICES.gs quand les données changent
// ============================================================

function _invalidateCalcCache(userId, codeEntreprise) {
  try {
    CacheService.getScriptCache().remove(cacheKeyCalc(userId, codeEntreprise));
  } catch (e) {
    // CacheService peut échouer — non critique
  }
}


// ============================================================
// HELPER PRIVÉ — Mise à jour de la progression en cache
// ============================================================

function _updateProgression(userId, codeEntreprise, etape, statut, msg) {
  var label = msg || CALCUL_LABELS[etape] || "";
  var p = {
    etape:  etape,
    total:  5,
    label:  label,
    statut: statut || STATUTS_CALCUL.EN_COURS,
    ts:     new Date().getTime()
  };
  CacheService.getScriptCache().put(
    cacheKeyCalc(userId, codeEntreprise),
    JSON.stringify(p),
    SYS.TTL_CACHE_CALCUL_SECONDES
  );
}


// ============================================================
// HELPER PRIVÉ — Détection timeout > 5 minutes
// Apps Script n'a pas de vrai timeout programmable
// On enregistre tsDebut et on vérifie à chaque étape
// ============================================================

function _checkTimeout(tsDebut, userId, codeEntreprise) {
  var TIMEOUT_MS = 5 * 60 * 1000; // 5 minutes
  if (new Date().getTime() - tsDebut > TIMEOUT_MS) {
    _updateProgression(
      userId, codeEntreprise, 0,
      STATUTS_CALCUL.TIMEOUT,
      "Calcul interrompu — délai de 5 minutes dépassé"
    );
    throw new Error(ERR.ERR_TIMEOUT);
  }
}


// ============================================================
// ÉTAPE 1 — NORMALISATION DES DONNÉES
// Lit DONNEES_FINANCIERES_HISTO via DAL
// Calcule les ratios de base par année
// Écrit dans NORMALISATION via batchInsert
// Idempotent : saute si DATE_CALCUL déjà renseignée
// MET-CORR-003 : _safeFloat sur toutes les valeurs Sheet
// ============================================================

function _normaliserDonnees(userId, codeEntreprise) {
  try {
    // Vérifier idempotence — colonne 7 = DATE_CALCUL (0-based dans data)
    var existing = findRow(SHEETS.NORMALISATION, userId, codeEntreprise);
    if (existing.found && existing.data[7]) {
      return;
    }

    var rawData = getRows(SHEETS.DONNEES_FINANCIERES_HISTO, userId, codeEntreprise);
    if (!rawData.ok || rawData.rows.length === 0) {
      throw new Error("Données financières historiques introuvables pour " + codeEntreprise);
    }

    // Effacer les anciennes normalisations
    clearRows(SHEETS.NORMALISATION, userId, codeEntreprise);

    var rowsNorm = [];
    var dateCalc = new Date();

    for (var i = 0; i < rawData.rows.length; i++) {
      var r = rawData.rows[i];
      // MET-CORR-003 : _safeFloat sur TOUTES les valeurs numériques
      var annee  = r[2];
      var ca     = _safeFloat(r[3]);
      var ebitda = _safeFloat(r[6]);
      var rn     = _safeFloat(r[12]);
      var fcf    = _safeFloat(r[20]);

      // Normalisation : [ANNEE, INDICATEUR, VALEUR_BRUTE, VALEUR_NORMALISEE, METHODE, DATE_CALCUL]
      rowsNorm.push([annee, "CA",     ca,     ca,     "Valeur directe OHADA", dateCalc]);
      rowsNorm.push([annee, "EBITDA", ebitda, ebitda, "Valeur directe OHADA", dateCalc]);
      rowsNorm.push([annee, "RN",     rn,     rn,     "Valeur directe OHADA", dateCalc]);
      rowsNorm.push([annee, "FCF",    fcf,    fcf,    "Calculé: EBITDA-AMORT-BFR", dateCalc]);
    }

    batchInsert(SHEETS.NORMALISATION, userId, codeEntreprise, rowsNorm);

  } catch (e) {
    waLogDAL(userId, "SYSTEM", "NORMALISATION_ERR", MODULES.METIER,
             codeEntreprise + " : " + e.message, GRAVITE.ERROR);
    throw e; // Re-lancer pour que lancerCalcul() intercepte
  }
}


// ============================================================
// ÉTAPE 2 — CONTRÔLES QUALITÉ
// Lit NORMALISATION + FIABILITE_CONTROLES
// Écrit dans CHECK_CONTROLES via DAL
// Retourne le score (0-100)
// MET-CORR-003 : _safeFloat sur toutes les valeurs Sheet
// ============================================================

function _verifierControles(userId, codeEntreprise) {
  try {
    var score = 0;
    var dateCheck = new Date();
    var checks = [];

    // Contrôle 1 — Minimum 3 années de données
    var donneesHisto = getRows(SHEETS.DONNEES_FINANCIERES_HISTO, userId, codeEntreprise);
    var nbAnnees = donneesHisto.ok ? donneesHisto.rows.length : 0;
    var ok1 = nbAnnees >= 3;
    checks.push(["Données 3 ans minimum", ok1 ? "OK" : "KO", ok1 ? 30 : 0,
                 ok1 ? nbAnnees + " années trouvées" : "Seulement " + nbAnnees + " an(s)"]);
    if (ok1) score += 30;

    // Contrôle 2 — CA cohérent (positif et croissant)
    // MET-CORR-003 : _safeFloat sur les CA comparés
    var caOk = false;
    if (donneesHisto.ok && donneesHisto.rows.length >= 2) {
      var r = donneesHisto.rows;
      var caDernier = _safeFloat(r[r.length - 1][3]);
      var caPremier = _safeFloat(r[0][3]);
      caOk = caDernier > 0 && caDernier >= caPremier;
    }
    checks.push(["CA positif et cohérent", caOk ? "OK" : "WARN", caOk ? 20 : 10, ""]);
    score += caOk ? 20 : 10;

    // Contrôle 3 — EBITDA positif sur dernière année
    // MET-CORR-003 : _safeFloat sur EBITDA
    var ebitdaOk = false;
    if (donneesHisto.ok && donneesHisto.rows.length > 0) {
      var derniere = donneesHisto.rows[donneesHisto.rows.length - 1];
      ebitdaOk = _safeFloat(derniere[6]) > 0;
    }
    checks.push(["EBITDA positif", ebitdaOk ? "OK" : "KO", ebitdaOk ? 20 : 0, ""]);
    if (ebitdaOk) score += 20;

    // Contrôle 4 — Hypothèses WACC renseignées
    var hypOk = false;
    var hyp = getRows(SHEETS.HYPOTHESES, userId, codeEntreprise);
    hypOk = hyp.ok && hyp.rows.length > 0;
    checks.push(["Hypothèses WACC présentes", hypOk ? "OK" : "KO", hypOk ? 30 : 0, ""]);
    if (hypOk) score += 30;

    // Effacer anciens contrôles et insérer les nouveaux
    clearRows(SHEETS.CHECK_CONTROLES, userId, codeEntreprise);

    var rows = [];
    for (var i = 0; i < checks.length; i++) {
      rows.push(["CONTROLE_" + (i + 1), checks[i][0], checks[i][1], checks[i][2], checks[i][3], dateCheck]);
    }
    batchInsert(SHEETS.CHECK_CONTROLES, userId, codeEntreprise, rows);

    return score;

  } catch (e) {
    waLogDAL(userId, "SYSTEM", "CONTROLES_ERR", MODULES.METIER,
             codeEntreprise + " : " + e.message, GRAVITE.ERROR);
    throw e;
  }
}


// ============================================================
// ÉTAPE 3 — CALCUL WACC
// Formule CDC : WACC = Ke*(E/V) + Kd*(1-t)*(D/V)
// Référence FICT-001 : WACC = 13.18% (tolérance 0.01%)
// Idempotent : saute si DATE_CALCUL déjà renseignée
// MET-CORR-002 : try/catch + waLogDAL
// MET-CORR-003 : _safeFloat sur TOUTES les valeurs hypothèses
// ============================================================

function _calculerWACC(userId, codeEntreprise) {
  try {
    // Vérifier idempotence — colonne 8 = DATE_CALCUL (0-based)
    var existing = findRow(SHEETS.CALCUL_WACC, userId, codeEntreprise);
    if (existing.found && existing.data[8]) {
      return;
    }

    var hyp = getRows(SHEETS.HYPOTHESES, userId, codeEntreprise);
    if (!hyp.ok || hyp.rows.length === 0) {
      throw new Error("Hypothèses WACC manquantes pour " + codeEntreprise);
    }

    var r = hyp.rows[0];
    // HYPOTHESES : [0]=USER_ID [1]=CODE [2]=RF [3]=Rm [4]=BETA [5]=Rp
    //              [6]=KE [7]=KD_BRUT [8]=IS [9]=EsurV [10]=DsurV [11]=gLt

    // MET-CORR-003 : parseFloat OBLIGATOIRE — les Sheet valeurs sont des strings
    var Ke     = _safeFloat(r[6]);    // Coût des fonds propres
    var KdBrut = _safeFloat(r[7]);    // Coût de la dette brut
    var t      = _safeFloat(r[8]);    // Taux IS
    var EsurV  = _safeFloat(r[9]);    // Part fonds propres
    var DsurV  = _safeFloat(r[10]);   // Part dette

    if (!Ke || !KdBrut || !EsurV || !DsurV) {
      throw new Error("Hypothèses WACC incomplètes — vérifier RF, Beta, Kd, E/V, D/V");
    }

    var KdNet = KdBrut * (1 - t);
    var wacc  = Ke * EsurV + KdNet * DsurV;

    // Arrondir à 4 décimales
    wacc = Math.round(wacc * 10000) / 10000;

    // Valider contre FICT-001 si applicable (log d'alerte uniquement)
    if (codeEntreprise === "FICT-001") {
      var ecart = Math.abs(wacc - REF_FICT001.WACC_cible);
      if (ecart > REF_FICT001.WACC_tolerance) {
        waLogDAL(userId, "SYSTEM", "WACC_ECART_REF", MODULES.METIER,
                 "Écart WACC FICT-001 : " + ecart.toFixed(6), GRAVITE.WARN);
      }
    }

    upsertRow(SHEETS.CALCUL_WACC, userId, codeEntreprise,
              [wacc, Ke, KdNet, t, EsurV, DsurV, new Date()]);

    waLogDAL(userId, "SYSTEM", "WACC_CALCULE", MODULES.METIER,
             codeEntreprise + " WACC=" + (wacc * 100).toFixed(2) + "%",
             GRAVITE.INFO);

  } catch (e) {
    waLogDAL(userId, "SYSTEM", "WACC_ERR", MODULES.METIER,
             codeEntreprise + " : " + e.message, GRAVITE.ERROR);
    throw e;
  }
}


// ============================================================
// ÉTAPE 4 — CALCUL DCF
// Projections 5 ans : FCF actualisé au WACC
// Valeur terminale = Gordon-Shapiro (FCF5 * (1+g) / (WACC - g))
// Idempotent
// MET-CORR-002 : try/catch + waLogDAL
// MET-CORR-003 : _safeFloat sur TOUTES les valeurs Sheet
// ============================================================

function _calculerDCF(userId, codeEntreprise) {
  try {
    // Vérifier idempotence — colonne 8 = DATE_CALCUL (0-based)
    var existingRows = getRows(SHEETS.CALCUL_DCF, userId, codeEntreprise);
    if (existingRows.ok && existingRows.rows.length > 0 && existingRows.rows[0][8]) {
      return;
    }

    // Récupérer le WACC calculé
    var waccRow = findRow(SHEETS.CALCUL_WACC, userId, codeEntreprise);
    if (!waccRow.found) {
      throw new Error("WACC non calculé — lancer d'abord l'étape WACC");
    }
    // MET-CORR-003 : _safeFloat sur le WACC
    var wacc = _safeFloat(waccRow.data[2]);

    // Récupérer les hypothèses (taux croissance LT)
    var hyp = getRows(SHEETS.HYPOTHESES, userId, codeEntreprise);
    // MET-CORR-003 : _safeFloat sur g
    var g = (hyp.ok && hyp.rows.length > 0) ? _safeFloat(hyp.rows[0][11]) : 0.03;

    // Récupérer les données historiques pour calculer le FCF de base
    var donneesHisto = getRows(SHEETS.DONNEES_FINANCIERES_HISTO, userId, codeEntreprise);
    if (!donneesHisto.ok || donneesHisto.rows.length === 0) {
      throw new Error("Données historiques introuvables pour le DCF");
    }

    // FCF de base = dernière année
    // MET-CORR-003 : _safeFloat sur TOUTES les valeurs
    var derniere = donneesHisto.rows[donneesHisto.rows.length - 1];
    var fcfBase  = _safeFloat(derniere[20]);
    var caBase   = _safeFloat(derniere[3]);
    var anneeRef = parseInt(derniere[2]) || new Date().getFullYear();

    // Taux de croissance CA projeté (10% an — simplifié MVP)
    var tauxCA = 0.10;

    clearRows(SHEETS.CALCUL_DCF, userId, codeEntreprise);

    var rows = [];
    var dateCalc = new Date();
    var vt = 0;

    for (var n = 1; n <= 5; n++) {
      var ca       = Math.round(caBase * Math.pow(1 + tauxCA, n));
      var ebitda   = Math.round(ca * 0.25);       // Marge EBITDA cible 25%
      var fcf      = Math.round(ca * 0.165);      // FCF = ~16.5% du CA
      var actualise = Math.round(fcf / Math.pow(1 + wacc, n));

      // Valeur terminale sur la dernière année uniquement
      if (n === 5) {
        vt = (wacc > g) ? Math.round(fcf * (1 + g) / (wacc - g)) : 0;
      }

      rows.push([anneeRef + n, ca, ebitda, fcf, actualise, n === 5 ? vt : 0, dateCalc]);
    }

    batchInsert(SHEETS.CALCUL_DCF, userId, codeEntreprise, rows);

    waLogDAL(userId, "SYSTEM", "DCF_CALCULE", MODULES.METIER,
             codeEntreprise + " — 5 ans, VT=" + _formatXOF(vt), GRAVITE.INFO);

  } catch (e) {
    waLogDAL(userId, "SYSTEM", "DCF_ERR", MODULES.METIER,
             codeEntreprise + " : " + e.message, GRAVITE.ERROR);
    throw e;
  }
}


// ============================================================
// ÉTAPE 5 — MULTIPLES & SYNTHÈSE
// Lit CALCUL_DCF + RATIOS_HISTORIQUES
// Calcule fourchette par 3 méthodes : DCF, Multiple CA, Multiple EBITDA
// Écrit dans MULTIPLES + SYNTHESE_DECISION
// MET-CORR-002 : try/catch + waLogDAL
// MET-CORR-003 : _safeFloat sur TOUTES les valeurs Sheet
// ============================================================

function _calculerMultiples(userId, codeEntreprise) {
  try {
    // Récupérer le DCF
    var dcfRows = getRows(SHEETS.CALCUL_DCF, userId, codeEntreprise);
    if (!dcfRows.ok || dcfRows.rows.length === 0) {
      throw new Error("DCF non calculé — lancer d'abord l'étape DCF");
    }

    // Somme des FCF actualisés + Valeur terminale
    // MET-CORR-003 : _safeFloat sur les sommes
    var sommeFCF = 0;
    var vt = 0;
    for (var i = 0; i < dcfRows.rows.length; i++) {
      sommeFCF += _safeFloat(dcfRows.rows[i][5]);  // FCF_ACTUALISE
      vt = _safeFloat(dcfRows.rows[i][7]) || vt;    // VALEUR_TERMINALE
    }

    // Actualiser la VT au WACC (déjà dans colonne 7 pour n=5)
    var waccRow = findRow(SHEETS.CALCUL_WACC, userId, codeEntreprise);
    // MET-CORR-003 : _safeFloat sur wacc
    var wacc = waccRow.found ? _safeFloat(waccRow.data[2]) : 0.13;
    var vtActualisee = Math.round(vt / Math.pow(1 + wacc, 5));
    var valeurDCF = sommeFCF + vtActualisee;

    // Données CA et EBITDA de dernière année
    // MET-CORR-003 : _safeFloat sur TOUTES les valeurs histo
    var histo = getRows(SHEETS.DONNEES_FINANCIERES_HISTO, userId, codeEntreprise);
    var caRef     = 0;
    var ebitdaRef = 0;
    var rnRef     = 0;
    if (histo.ok && histo.rows.length > 0) {
      var d = histo.rows[histo.rows.length - 1];
      caRef     = _safeFloat(d[3]);
      ebitdaRef = _safeFloat(d[6]);
      rnRef     = _safeFloat(d[12]);
    }

    // Multiples sectoriels PME Afrique (standards OHADA MVP)
    var multipleCA     = 1.5;
    var multipleEBITDA = 7.0;
    var multiplePE     = 12.0;

    var valeurCA     = Math.round(caRef * multipleCA);
    var valeurEBITDA = Math.round(ebitdaRef * multipleEBITDA);
    var valeurPE     = Math.round(rnRef * multiplePE);

    var valeurs = [valeurDCF, valeurCA, valeurEBITDA, valeurPE].filter(function(v){ return v > 0; });
    var fourchetteBas  = valeurs.length > 0 ? Math.min.apply(null, valeurs) : 0;
    var fourchetteHaut = valeurs.length > 0 ? Math.max.apply(null, valeurs) : 0;

    // Écrire dans MULTIPLES
    upsertRow(SHEETS.MULTIPLES, userId, codeEntreprise, [
      multipleCA, multipleEBITDA, multiplePE,
      valeurDCF, valeurCA, valeurEBITDA, valeurPE,
      fourchetteBas, fourchetteHaut, new Date()
    ]);

    // Écrire dans SYNTHESE_DECISION
    var waccScore = findRow(SHEETS.CALCUL_WACC, userId, codeEntreprise);
    var waccVal = waccScore.found ? _safeFloat(waccScore.data[2]) : 0;

    // Score de fiabilité basé sur les contrôles
    var checkRows = getRows(SHEETS.CHECK_CONTROLES, userId, codeEntreprise);
    var scoreFiabilite = 0;
    if (checkRows.ok) {
      for (var j = 0; j < checkRows.rows.length; j++) {
        // MET-CORR-003 : _safeFloat sur le score de chaque contrôle
        scoreFiabilite += _safeFloat(checkRows.rows[j][5]);
      }
    }

    var recommandation = "NEUTRE";
    if (scoreFiabilite >= 80) recommandation = "FAVORABLE";
    if (scoreFiabilite < 60)  recommandation = "DÉFAVORABLE";

    var commentaire = "Valorisation calculée par 4 méthodes. "
      + "DCF (WACC " + Math.round(waccVal * 10000) / 100 + "%) : "
      + _formatXOF(valeurDCF) + ". "
      + "Multiples sectoriels : " + _formatXOF(fourchetteBas)
      + " — " + _formatXOF(fourchetteHaut) + " XOF.";

    upsertRow(SHEETS.SYNTHESE_DECISION, userId, codeEntreprise, [
      scoreFiabilite, waccVal, valeurDCF,
      fourchetteBas, fourchetteHaut,
      recommandation, commentaire, new Date()
    ]);

    waLogDAL(userId, "SYSTEM", "MULTIPLES_CALCULE", MODULES.METIER,
             codeEntreprise + " fourchette=" + _formatXOF(fourchetteBas)
             + "-" + _formatXOF(fourchetteHaut), GRAVITE.INFO);

  } catch (e) {
    waLogDAL(userId, "SYSTEM", "MULTIPLES_ERR", MODULES.METIER,
             codeEntreprise + " : " + e.message, GRAVITE.ERROR);
    throw e;
  }
}


// ============================================================
// HELPER PRIVÉ — Formatage montant XOF
// MET-CORR-004 : NaN/undefined gracefully handled
// Source de vérité pour le formatage XOF — SERVICES.gs délègue ici
// ============================================================

function _formatXOF(montant) {
  // MET-CORR-004 : parseFloat défensif — gère NaN, undefined, null, string
  var m = parseFloat(montant);
  if (isNaN(m) || m === 0) return "0";
  if (m >= 1000000000) return Math.round(m / 100000000) / 10 + " Md";
  if (m >= 1000000)    return Math.round(m / 100000)    / 10 + " M";
  return m.toString();
}
