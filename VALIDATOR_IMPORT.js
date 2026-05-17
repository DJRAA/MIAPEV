// ============================================================
// VALIDATOR_IMPORT.gs — MIA·PEV V5.1 — CORRIGÉ
// Contrôles cohérence, scoring qualité, rapport validation
// Flux : IMPORT_RAW_DATA → contrôles → IMPORT_VALIDATION
//
// CORRECTIONS V5.1 :
//   [V5.1-V1] Try/catch + waLogDAL dans chaque fonction publique :
//             lancerControlesValidation, verifierPretPourCalcul
//   [V5.1-V2] parseFloat() systématique avant toute comparaison
//             numérique dans les contrôles individuels
//   [V5.1-V3] _calculerScoreQualite() — protection division par zéro,
//             NaN, score négatif ; total divisé par poids max (100)
//             au lieu de somme directe
//   [V5.1-V4] _genererRecommandations() — guard sur données manquantes,
//             recos vides si controles vide ou undefined
//   [V5.1-V5] _controleCACoherent — parseFloat() sur valeurs CA
//   [V5.1-V6] _controleMarcheEBITDA — parseFloat() sur CA et EBITDA
//   [V5.1-V7] _controleValeursCritiques — parseFloat() avant comparaison à 0
//   [V5.1-V8] _grouperParAnnee — parseFloat() sur valeurNormalisee
//
// CORRECTIONS HÉRITÉES (Guide Maître Fusion) :
//   [VAL-001] guard CONFIANCE_SEUIL_MIN — fallback sur 40
//   [VAL-002] constantes COL_RAW_DATA centralisées en tête de fichier
// ============================================================


// ============================================================
// CONSTANTES COLONNES IMPORT_RAW_DATA [VAL-002]
// Indices base-0 après USER_ID et CODE_ENTREPRISE (colonnes 0-1)
// Colonne 0 = USER_ID, 1 = CODE_ENTREPRISE (gérés par DAL)
// Les colonnes suivantes correspondent aux données métier :
//   r[2]  = FILE_ID
//   r[3]  = SOURCE
//   r[4]  = CLE_ORIGINE
//   r[5]  = VALEUR_ORIGINE
//   r[6]  = CLE_NORMALISEE
//   r[7]  = VALEUR_NORMALISEE
//   r[8]  = UNITE
//   r[9]  = DEVISE
//   r[10] = ANNEE
//   r[11] = CONFIANCE
//   r[12] = STATUT_VALIDATION
// ============================================================

var COL_RAW = {
  FILE_ID:            2,
  SOURCE:             3,
  CLE_ORIGINE:        4,
  VALEUR_ORIGINE:     5,
  CLE_NORMALISEE:     6,
  VALEUR_NORMALISEE:  7,
  UNITE:              8,
  DEVISE:             9,
  ANNEE:              10,
  CONFIANCE:          11,
  STATUT_VALIDATION:  12
};

// [VAL-001] Seuil minimum confiance avec fallback défensif
var _CONFIANCE_SEUIL_MIN = (typeof CONFIANCE_SEUIL_MIN !== "undefined")
  ? CONFIANCE_SEUIL_MIN
  : 40;

// Score Gemini minimum avec fallback défensif
var _CONFIANCE_GEMINI = (typeof CONFIANCE !== "undefined" && CONFIANCE.GEMINI)
  ? CONFIANCE.GEMINI
  : 75;


// ============================================================
// POINT D'ENTRÉE — Lancer tous les contrôles
// [V5.1-V1] Try/catch + waLogDAL
// ============================================================

function lancerControlesValidation(userId, token,
                                    codeEntreprise, fileId) {
  var auth = verifierSession(userId, token);
  if (!auth.ok) return auth;

  try {
    var rapport = {
      fileId:          fileId,
      scoreQualite:    0,
      controles:       [],
      alertes:         [],
      blocants:        [],
      recommandations: []
    };

    // 1. Charger les données brutes mappées via DAL
    var rows = _lireRawDataValides(userId, codeEntreprise, fileId);
    if (rows.length === 0) {
      return {
        ok:     false,
        erreur: "Aucune donnee extraite a controler"
      };
    }

    // 2. Grouper par année
    var parAnnee = _grouperParAnnee(rows);
    var annees   = Object.keys(parAnnee).sort();

    // 3–10. Contrôles individuels
    var c1 = _controleNbAnnees(annees);
    rapport.controles.push(c1);
    if (!c1.ok) rapport.blocants.push(c1.message);

    var c2 = _controleChampsObligatoires(parAnnee, annees);
    rapport.controles.push(c2);
    if (!c2.ok) rapport.alertes.push(c2.message);

    var c3 = _controleCACoherent(parAnnee, annees);
    rapport.controles.push(c3);
    if (!c3.ok) rapport.alertes.push(c3.message);

    var c4 = _controleMarcheEBITDA(parAnnee, annees);
    rapport.controles.push(c4);
    if (!c4.ok) rapport.alertes.push(c4.message);

    var c5 = _controleValeursCritiques(parAnnee, annees);
    rapport.controles.push(c5);
    if (!c5.ok) rapport.alertes.push(c5.message);

    var c6 = _controleScoreConfiance(rows);
    rapport.controles.push(c6);
    if (!c6.ok) rapport.alertes.push(c6.message);

    var c7 = _controleDevise(rows);
    rapport.controles.push(c7);
    if (!c7.ok) rapport.alertes.push(c7.message);

    var c8 = _controleErreursPipeline(userId, codeEntreprise, fileId);
    rapport.controles.push(c8);
    if (!c8.ok) rapport.alertes.push(c8.message);

    // 11–13. Score, recommandations, enregistrement
    rapport.scoreQualite    = _calculerScoreQualite(rapport.controles);
    rapport.recommandations = _genererRecommandations(
      rapport.controles, parAnnee, annees
    );

    _enregistrerRapportValidation(userId, codeEntreprise,
                                   fileId, rapport);

    waLogDAL(userId, auth.role, "CONTROLES_OK", MODULES.IMPORT,
             fileId + " \u2014 score " + rapport.scoreQualite, GRAVITE.INFO);

    return { ok: true, rapport: rapport };

  } catch(e) {
    Logger.log("VALIDATOR.lancerControlesValidation : " + e.message);
    try {
      waLogDAL(userId || "INCONNU", auth ? auth.role : "SYSTEM",
               "CONTROLES_ERREUR", MODULES.IMPORT,
               e.message, GRAVITE.ERROR);
    } catch(logErr) {
      Logger.log("lancerControlesValidation waLogDAL fallback : " + logErr.message);
    }
    return {
      ok:     false,
      erreur: ERR.ERR_SYSTEME + " : " + e.message
    };
  }
}


// ============================================================
// VÉRIFIER SI LES DONNÉES SONT PRÊTES POUR LE CALCUL
// [V5.1-V1] Try/catch + waLogDAL
// ============================================================

function verifierPretPourCalcul(userId, codeEntreprise) {
  try {
    var donneesHisto = getRows(
      SHEETS.DONNEES_FINANCIERES_HISTO, userId, codeEntreprise
    );

    if (!donneesHisto.ok || donneesHisto.rows.length < 3) {
      return {
        ok:       false,
        erreur:   "Minimum 3 annees de donnees validees requises",
        nbAnnees: donneesHisto.ok ? donneesHisto.rows.length : 0
      };
    }

    var anneeSansCA = [];
    for (var i = 0; i < donneesHisto.rows.length; i++) {
      var r  = donneesHisto.rows[i];
      // [V5.1-V2] parseFloat() avant comparaison numérique
      var ca = parseFloat(r[3]) || 0;
      if (ca === 0) anneeSansCA.push(r[2]);
    }

    if (anneeSansCA.length > 0) {
      return {
        ok:     false,
        erreur: "CA manquant pour les annees : " + anneeSansCA.join(", ")
      };
    }

    return { ok: true, nbAnnees: donneesHisto.rows.length };

  } catch(e) {
    Logger.log("VALIDATOR.verifierPretPourCalcul : " + e.message);
    try {
      waLogDAL(userId || "INCONNU", "SYSTEM", "PRET_CALCUL_ERREUR",
               MODULES.IMPORT, e.message, GRAVITE.ERROR);
    } catch(logErr) {
      Logger.log("verifierPretPourCalcul waLogDAL fallback : " + logErr.message);
    }
    return { ok: false, erreur: ERR.ERR_SYSTEME };
  }
}


// ============================================================
// CONTRÔLES INDIVIDUELS
// ============================================================

function _controleNbAnnees(annees) {
  var nb = annees.filter(function(a) {
    return a !== "INCONNU" && a !== "?";
  }).length;

  return {
    id:      "C1",
    label:   "Nombre d'annees historiques",
    ok:      nb >= 3,
    score:   nb >= 3 ? 30 : (nb >= 2 ? 15 : 0),
    poids:   30,
    message: nb >= 3
      ? nb + " annees detectees \u2014 conforme (min. 3)"
      : "Seulement " + nb + " annee(s) \u2014 minimum 3 requis",
    detail:  "Annees : " + annees.join(", ")
  };
}

function _controleChampsObligatoires(parAnnee, annees) {
  var champsRequis    = ["CA", "EBITDA", "RESULTAT_NET"];
  var champsManquants = [];

  for (var i = 0; i < annees.length; i++) {
    var an   = annees[i];
    var vals = parAnnee[an] || {};
    for (var j = 0; j < champsRequis.length; j++) {
      var champ = champsRequis[j];
      // [V5.1-V2] parseFloat() pour vérifier que la valeur est numérique
      var val = parseFloat(vals[champ]);
      if (!vals[champ] || isNaN(val) || val === 0) {
        champsManquants.push(champ + " " + an);
      }
    }
  }

  return {
    id:    "C2",
    label: "Champs obligatoires presents",
    ok:    champsManquants.length === 0,
    score: champsManquants.length === 0
      ? 25
      : Math.max(0, 25 - champsManquants.length * 5),
    poids:   25,
    message: champsManquants.length === 0
      ? "CA, EBITDA, Resultat net presents pour toutes les annees"
      : "Champs manquants : " + champsManquants.join(", "),
    detail:  champsManquants.join(" | ")
  };
}

// [V5.1-V5] parseFloat() sur les valeurs CA
function _controleCACoherent(parAnnee, annees) {
  var anneesFiltr = annees.filter(function(a) {
    return a !== "INCONNU" && parAnnee[a] && parseFloat(parAnnee[a]["CA"]) > 0;
  }).sort();

  if (anneesFiltr.length < 2) {
    return {
      id: "C3", label: "Coherence CA",
      ok: true, score: 10, poids: 10,
      message: "Donnees insuffisantes pour controle tendance",
      detail: ""
    };
  }

  var baissesMajeures = [];
  for (var i = 1; i < anneesFiltr.length; i++) {
    var caPrec = parseFloat(parAnnee[anneesFiltr[i-1]]["CA"]) || 0;
    var caActu = parseFloat(parAnnee[anneesFiltr[i]]["CA"])   || 0;
    if (caPrec > 0) {
      var variation = (caActu - caPrec) / caPrec;
      if (variation < -0.5) {
        baissesMajeures.push(
          anneesFiltr[i] + " (" + Math.round(variation * 100) + "%)"
        );
      }
    }
  }

  return {
    id:      "C3",
    label:   "Coherence tendance CA",
    ok:      baissesMajeures.length === 0,
    score:   baissesMajeures.length === 0 ? 10 : 5,
    poids:   10,
    message: baissesMajeures.length === 0
      ? "Tendance CA coherente"
      : "Baisses majeures detectees : " + baissesMajeures.join(", "),
    detail:  baissesMajeures.join(" | ")
  };
}

// [V5.1-V6] parseFloat() sur CA et EBITDA
function _controleMarcheEBITDA(parAnnee, annees) {
  var anomalies = [];

  for (var i = 0; i < annees.length; i++) {
    var an     = annees[i];
    var vals   = parAnnee[an] || {};
    var ca     = parseFloat(vals["CA"])     || 0;
    var ebitda = parseFloat(vals["EBITDA"]) || 0;

    if (ca > 0 && ebitda !== 0) {
      var marge = ebitda / ca;
      if (marge > 0.8) {
        anomalies.push(an + " : marge EBITDA " +
          Math.round(marge * 100) + "% \u2014 trop elevee");
      }
      if (marge < 0) {
        anomalies.push(an + " : EBITDA negatif");
      }
    }
  }

  return {
    id:      "C4",
    label:   "Marges EBITDA raisonnables",
    ok:      anomalies.length === 0,
    score:   anomalies.length === 0 ? 10 : 0,
    poids:   10,
    message: anomalies.length === 0
      ? "Marges EBITDA dans les normes"
      : anomalies.join(", "),
    detail:  anomalies.join(" | ")
  };
}

// [V5.1-V7] parseFloat() avant comparaison à 0
function _controleValeursCritiques(parAnnee, annees) {
  var valNulles = [];

  for (var i = 0; i < annees.length; i++) {
    var an   = annees[i];
    var vals = parAnnee[an] || {};
    var caVal = parseFloat(vals["CA"]);
    if (!vals["CA"] || isNaN(caVal) || caVal === 0) {
      valNulles.push("CA " + an);
    }
  }

  return {
    id:      "C5",
    label:   "Valeurs critiques non nulles",
    ok:      valNulles.length === 0,
    score:   valNulles.length === 0 ? 10 : 0,
    poids:   10,
    message: valNulles.length === 0
      ? "Aucune valeur critique nulle"
      : "Valeurs nulles : " + valNulles.join(", "),
    detail:  valNulles.join(" | ")
  };
}

// [VAL-001] Guard sur CONFIANCE_SEUIL_MIN et CONFIANCE.GEMINI
function _controleScoreConfiance(rows) {
  if (!rows || rows.length === 0) {
    return {
      id: "C6", label: "Score confiance moyen",
      ok: false, score: 0, poids: 10,
      message: "Aucune donnee", detail: ""
    };
  }

  var total = 0;
  for (var i = 0; i < rows.length; i++) {
    // [V5.1-V2] parseFloat() sur la confiance
    total += parseFloat(rows[i].confiance) || 0;
  }
  var moyenne = Math.round(total / rows.length);

  // [VAL-001] Utilisation des constantes guardées
  var seuil   = _CONFIANCE_SEUIL_MIN;
  var seuil75 = _CONFIANCE_GEMINI;

  return {
    id:    "C6",
    label: "Score confiance moyen extraction",
    ok:    moyenne >= seuil,
    score: moyenne >= seuil75 ? 10 : (moyenne >= seuil ? 5 : 0),
    poids: 10,
    message: "Score moyen : " + moyenne + "% " +
             (moyenne >= seuil75 ? "(Excellent)" :
              moyenne >= seuil ? "(Correct)" :
              "(Faible \u2014 verifier manuellement)"),
    detail: "Base sur " + rows.length + " valeur(s)"
  };
}

function _controleDevise(rows) {
  var devises = {};
  for (var i = 0; i < rows.length; i++) {
    var d    = rows[i].devise || "XOF";
    devises[d] = (devises[d] || 0) + 1;
  }

  var nbDevises = Object.keys(devises).length;
  var devStr    = Object.keys(devises).join(", ");

  return {
    id:      "C7",
    label:   "Coherence devise",
    ok:      nbDevises === 1,
    score:   nbDevises === 1 ? 5 : 0,
    poids:   5,
    message: nbDevises === 1
      ? "Devise unique : " + devStr
      : "Devises mixtes detectees : " + devStr,
    detail:  devStr
  };
}

function _controleErreursPipeline(userId, codeEntreprise, fileId) {
  try {
    var rows             = getRows(SHEETS.IMPORT_ERRORS,
                                   userId, codeEntreprise);
    var erreursCritiques = 0;

    if (rows.ok) {
      for (var i = 0; i < rows.rows.length; i++) {
        var r = rows.rows[i];
        // [VAL-002] Utilisation de COL_RAW.FILE_ID au lieu du magic number
        if (String(r[COL_RAW.FILE_ID] || "").trim() === fileId &&
            r[3] === GRAVITE.ERROR &&
            r[8] !== "OUI") {
          erreursCritiques++;
        }
      }
    }

    return {
      id:      "C8",
      label:   "Erreurs pipeline",
      ok:      erreursCritiques === 0,
      score:   erreursCritiques === 0 ? 0 : -10,
      poids:   0,
      message: erreursCritiques === 0
        ? "Aucune erreur critique pipeline"
        : erreursCritiques + " erreur(s) critique(s) \u2014 verifier les logs",
      detail:  ""
    };
  } catch(e) {
    Logger.log("VALIDATOR._controleErreursPipeline : " + e.message);
    return {
      id: "C8", label: "Erreurs pipeline",
      ok: true, score: 0, poids: 0,
      message: "Controle non effectue", detail: e.message
    };
  }
}


// ============================================================
// CALCUL SCORE QUALITÉ GLOBAL (0-100)
// [V5.1-V3] Protection division par zéro, NaN, score négatif
// ============================================================

function _calculerScoreQualite(controles) {
  if (!controles || controles.length === 0) return 0;

  var scoreTotal  = 0;
  var poidsTotal  = 0;

  for (var i = 0; i < controles.length; i++) {
    var c = controles[i];
    var score = parseFloat(c.score) || 0;
    var poids = parseFloat(c.poids) || 0;

    // Ignorer les contrôles avec poids 0 (ex: C8 erreurs pipeline)
    if (poids > 0) {
      scoreTotal += score;
      poidsTotal += poids;
    }
  }

  // [V5.1-V3] Protection division par zéro
  if (poidsTotal === 0) return 0;

  // Normaliser sur 100 (le poids total théorique est 100)
  var scoreFinal = (scoreTotal / poidsTotal) * 100;

  // [V5.1-V3] NaN protection + bornage [0, 100]
  if (isNaN(scoreFinal) || !isFinite(scoreFinal)) return 0;

  return Math.max(0, Math.min(100, Math.round(scoreFinal)));
}


// ============================================================
// RECOMMANDATIONS AUTOMATIQUES
// [V5.1-V4] Guard sur données manquantes
// ============================================================

function _genererRecommandations(controles, parAnnee, annees) {
  var recs = [];

  // [V5.1-V4] Guard si controles vide ou undefined
  if (!controles || controles.length === 0) return recs;

  for (var i = 0; i < controles.length; i++) {
    var c = controles[i];
    if (!c || c.ok) continue;

    if (c.id === "C1") {
      recs.push({
        priorite: "HAUTE",
        action:   "Importer des donnees pour au moins 3 exercices",
        champ:    "Donnees historiques"
      });
    }
    if (c.id === "C2") {
      recs.push({
        priorite: "HAUTE",
        action:   "Completer manuellement : " + (c.detail || "champs manquants"),
        champ:    "Champs obligatoires"
      });
    }
    if (c.id === "C3") {
      recs.push({
        priorite: "MOYENNE",
        action:   "Verifier les annees avec forte baisse de CA",
        champ:    "CA"
      });
    }
    if (c.id === "C4") {
      recs.push({
        priorite: "HAUTE",
        action:   "Verifier les marges EBITDA \u2014 valeurs anormales",
        champ:    "EBITDA"
      });
    }
    if (c.id === "C5") {
      recs.push({
        priorite: "HAUTE",
        action:   "Valeurs critiques nulles detectees \u2014 completer les donnees CA",
        champ:    "CA"
      });
    }
    if (c.id === "C6") {
      recs.push({
        priorite: "MOYENNE",
        action:   "Score confiance faible \u2014 valider manuellement chaque valeur",
        champ:    "Confiance extraction"
      });
    }
    if (c.id === "C7") {
      recs.push({
        priorite: "MOYENNE",
        action:   "Normaliser toutes les valeurs en XOF",
        champ:    "Devise"
      });
    }
    if (c.id === "C8") {
      recs.push({
        priorite: "HAUTE",
        action:   "Corriger les erreurs critiques du pipeline d'import",
        champ:    "Pipeline"
      });
    }
  }

  return recs;
}


// ============================================================
// HELPERS PRIVÉS
// [VAL-002] Utilisation de COL_RAW au lieu de magic numbers
// ============================================================

function _lireRawDataValides(userId, codeEntreprise, fileId) {
  var resultat = [];
  try {
    // Lecture via DAL
    var rows = getRows(SHEETS.IMPORT_RAW_DATA, userId, codeEntreprise);
    if (!rows.ok) return resultat;

    for (var i = 0; i < rows.rows.length; i++) {
      var r = rows.rows[i];
      // [VAL-002] COL_RAW remplace les indices littéraux
      if (fileId &&
          String(r[COL_RAW.FILE_ID] || "").trim() !== fileId) {
        continue;
      }
      resultat.push({
        fileId:           r[COL_RAW.FILE_ID]           || "",
        cleNormalisee:    r[COL_RAW.CLE_NORMALISEE]    || "",
        valeurNormalisee: r[COL_RAW.VALEUR_NORMALISEE] || 0,
        devise:           r[COL_RAW.DEVISE]            || "XOF",
        annee:            r[COL_RAW.ANNEE]             || "",
        confiance:        parseFloat(r[COL_RAW.CONFIANCE]) || 0,
        statut:           r[COL_RAW.STATUT_VALIDATION] || ""
      });
    }
  } catch(e) {
    Logger.log("VALIDATOR._lireRawDataValides : " + e.message);
    try {
      waLogDAL(userId || "INCONNU", "SYSTEM", "LIRE_RAW_DATA_ERREUR",
               MODULES.IMPORT, e.message, GRAVITE.ERROR);
    } catch(logErr) {
      Logger.log("_lireRawDataValides waLogDAL fallback : " + logErr.message);
    }
  }
  return resultat;
}

// [V5.1-V8] parseFloat() sur valeurNormalisee
function _grouperParAnnee(rows) {
  var parAnnee = {};
  if (!rows || rows.length === 0) return parAnnee;

  for (var i = 0; i < rows.length; i++) {
    var r   = rows[i];
    var an  = r.annee || "INCONNU";
    var cle = r.cleNormalisee;
    // [V5.1-V8] parseFloat() sur valeurNormalisee
    var val = parseFloat(r.valeurNormalisee) || 0;
    if (!parAnnee[an]) parAnnee[an] = {};
    if (cle && val !== 0) parAnnee[an][cle] = val;
  }
  return parAnnee;
}

function _enregistrerRapportValidation(userId, codeEntreprise,
                                        fileId, rapport) {
  try {
    // Écriture via DAL
    insertRow(SHEETS.IMPORT_VALIDATION, userId, codeEntreprise, [
      fileId,
      "RAPPORT_QUALITE",
      rapport.scoreQualite,
      rapport.scoreQualite,
      userId,
      new Date().toISOString(),
      "VALIDATOR_IMPORT",
      rapport.scoreQualite,
      rapport.blocants.join(" | "),
      "RAPPORT"
    ]);
  } catch(e) {
    Logger.log("VALIDATOR._enregistrerRapportValidation : " + e.message);
    try {
      waLogDAL(userId || "INCONNU", "SYSTEM", "ENREG_RAPPORT_ERREUR",
               MODULES.IMPORT, e.message, GRAVITE.ERROR);
    } catch(logErr) {
      Logger.log("_enregistrerRapportValidation waLogDAL fallback : " + logErr.message);
    }
  }
}
