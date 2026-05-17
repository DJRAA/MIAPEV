// ============================================================
// VALIDATOR.gs — MIA·PEV V5.1 — Business Validation
//
// Purpose: Centralized business rule validation used by WIZARD,
//          IMPORT, METIER, and all data-entry entry points.
//          Every validation function returns a standardized result:
//          { valide: boolean, erreurs: Array<{champ, message}> }
//
// Architecture:
//   - Pure functions — no side effects, no DAL calls
//   - Each validator returns { valide, erreurs }
//   - _erreurValidation() builds standardized error objects
//   - Validators can be composed (call other validators)
//
// Dependencies:
//   - CONSTANTS.gs : ROLES, ERR, SYS, TYPES_ENTREPRISE
//
// ES5 STRICT — Zéro ES6 : pas de const/let/arrow/template/destructuring
// ============================================================


// ============================================================
// ACCEPTED CURRENCIES (WAEMU + international)
// ============================================================

var _DEVISES_ACCEPTEES = [
  "XOF", "EUR", "USD", "GBP", "XAF", "MAD", "NGN", "GHS",
  "GNF", "SLL", "LRD", "CDF", "KES", "ZAR", "CHF", "JPY",
  "CNY", "INR", "BRL", "CAD", "AUD"
];

// ── Email regex pattern (RFC 5322 simplified) ─────────────────
var _EMAIL_PATTERN = /^[a-zA-Z0-9.!#$%&'*+\/=?^_`{|}~-]+@[a-zA-Z0-9](?:[a-zA-Z0-9-]{0,61}[a-zA-Z0-9])?(?:\.[a-zA-Z0-9](?:[a-zA-Z0-9-]{0,61}[a-zA-Z0-9])?)*$/;


// ============================================================
// PUBLIC API
// ============================================================

// ── validerFicheEntreprise — validate company identification ───
// @param {Object} ficheData — { nom, secteur, pays, forme, codeEntreprise, ... }
// @returns {Object}         — { valide: boolean, erreurs: Array }
function validerFicheEntreprise(ficheData) {
  var erreurs = [];

  try {
    if (!ficheData || typeof ficheData !== "object") {
      return { valide: false, erreurs: [_erreurValidation("ficheData", "Données fiche absentes ou invalides")] };
    }

    // Nom de l'entreprise — obligatoire, 2-100 caractères
    var nom = ficheData.nom || ficheData.NOM || "";
    if (!nom || String(nom).trim().length < 2) {
      erreurs.push(_erreurValidation("nom", "Le nom de l'entreprise est obligatoire (min. 2 caractères)"));
    } else if (String(nom).trim().length > 100) {
      erreurs.push(_erreurValidation("nom", "Le nom ne doit pas dépasser 100 caractères"));
    }

    // Secteur d'activité — obligatoire
    var secteur = ficheData.secteur || ficheData.SECTEUR || "";
    if (!secteur || String(secteur).trim() === "") {
      erreurs.push(_erreurValidation("secteur", "Le secteur d'activité est obligatoire"));
    }

    // Pays — obligatoire
    var pays = ficheData.pays || ficheData.PAYS || "";
    if (!pays || String(pays).trim() === "") {
      erreurs.push(_erreurValidation("pays", "Le pays est obligatoire"));
    }

    // Code entreprise — format alphanumérique + tirets
    var code = ficheData.codeEntreprise || ficheData.CODE_ENTREPRISE || "";
    if (code) {
      var codeValidation = validerCodeEntreprise(code);
      if (!codeValidation.valide) {
        erreurs = erreurs.concat(codeValidation.erreurs);
      }
    }

    // Forme juridique — optionnelle mais si présente, vérifier la longueur
    var forme = ficheData.forme || ficheData.FORME_JURIDIQUE || "";
    if (forme && String(forme).trim().length > 80) {
      erreurs.push(_erreurValidation("forme", "La forme juridique ne doit pas dépasser 80 caractères"));
    }

    // Date de création — si présente, vérifier le format
    var dateCreation = ficheData.dateCreation || ficheData.DATE_CREATION || "";
    if (dateCreation) {
      var d = new Date(dateCreation);
      if (isNaN(d.getTime())) {
        erreurs.push(_erreurValidation("dateCreation", "Format de date invalide"));
      } else if (d > new Date()) {
        erreurs.push(_erreurValidation("dateCreation", "La date de création ne peut pas être dans le futur"));
      }
    }

    // Type entreprise — si présent, vérifier contre TYPES_ENTREPRISE
    var type = ficheData.type || ficheData.TYPE_ENTREPRISE || "";
    if (type && typeof TYPES_ENTREPRISE !== "undefined") {
      var typesValides = [];
      var key;
      for (key in TYPES_ENTREPRISE) {
        if (TYPES_ENTREPRISE.hasOwnProperty(key)) {
          typesValides.push(TYPES_ENTREPRISE[key]);
        }
      }
      if (typesValides.indexOf(type) === -1) {
        erreurs.push(_erreurValidation("type", "Type d'entreprise invalide: " + type));
      }
    }

  } catch (e) {
    Logger.log("VALIDATOR.validerFicheEntreprise : " + e.message);
    erreurs.push(_erreurValidation("_system", "Erreur de validation: " + e.message));
  }

  return { valide: erreurs.length === 0, erreurs: erreurs };
}


// ── validerDonneesFinancieres — validate financial data ────────
// @param {Object} donnees — { annees: Array, chiffreAffaire: Array, ebitda: Array, ... }
// @returns {Object}       — { valide: boolean, erreurs: Array }
function validerDonneesFinancieres(donnees) {
  var erreurs = [];

  try {
    if (!donnees || typeof donnees !== "object") {
      return { valide: false, erreurs: [_erreurValidation("donnees", "Données financières absentes ou invalides")] };
    }

    // Minimum 3 years of data required
    var annees = donnees.annees || donnees.ANNEES || [];
    if (!annees || annees.length < 3) {
      erreurs.push(_erreurValidation("annees", "Minimum 3 années de données financières requises"));
    }

    // Validate years are sequential
    if (annees && annees.length >= 2) {
      for (var a = 1; a < annees.length; a++) {
        var prevYear = parseInt(annees[a - 1]);
        var currYear = parseInt(annees[a]);
        if (isNaN(prevYear) || isNaN(currYear)) {
          erreurs.push(_erreurValidation("annees", "Année invalide à l'index " + a));
          break;
        }
        if (currYear <= prevYear) {
          erreurs.push(_erreurValidation("annees", "Les années doivent être en ordre croissant"));
          break;
        }
      }
    }

    // Validate numeric fields — check for NaN and coherence
    var numericFields = [
      { key: "chiffreAffaire", altKey: "CA", label: "Chiffre d'affaires" },
      { key: "ebitda",         altKey: "EBITDA", label: "EBITDA" },
      { key: "resultatNet",    altKey: "RESULTAT_NET", label: "Résultat net" },
      { key: "totalBilan",     altKey: "TOTAL_BILAN", label: "Total bilan" },
      { key: "dettesLT",       altKey: "DETTES_LT", label: "Dettes long terme" },
      { key: "capitauxPropres", altKey: "CAPITAUX_PROPRES", label: "Capitaux propres" }
    ];

    for (var f = 0; f < numericFields.length; f++) {
      var field = numericFields[f];
      var values = donnees[field.key] || donnees[field.altKey];
      if (values && Array.isArray(values)) {
        for (var v = 0; v < values.length; v++) {
          var num = parseFloat(values[v]);
          if (values[v] !== "" && values[v] !== null && values[v] !== undefined && isNaN(num)) {
            erreurs.push(_erreurValidation(
              field.key,
              field.label + " : valeur non numérique à l'année " + (v + 1)
            ));
          }
        }
      }
    }

    // Coherence check: Chiffre d'affaires should be positive for established companies
    var ca = donnees.chiffreAffaire || donnees.CA || [];
    var allCaNegative = true;
    for (var c = 0; c < ca.length; c++) {
      if (parseFloat(ca[c]) > 0) {
        allCaNegative = false;
        break;
      }
    }
    if (ca.length > 0 && allCaNegative) {
      erreurs.push(_erreurValidation("chiffreAffaire", "Le chiffre d'affaires ne devrait pas être négatif pour toutes les années"));
    }

    // Coherence check: Capitaux propres should not all be negative
    var cp = donnees.capitauxPropres || donnees.CAPITAUX_PROPRES || [];
    var allCpNegative = true;
    for (var p = 0; p < cp.length; p++) {
      if (parseFloat(cp[p]) > 0) {
        allCpNegative = false;
        break;
      }
    }
    if (cp.length > 0 && allCpNegative) {
      erreurs.push(_erreurValidation("capitauxPropres", "Les capitaux propres ne devraient pas être tous négatifs"));
    }

    // Verify array lengths match number of years
    if (annees && annees.length > 0) {
      var arraysToCheck = [ca, cp,
        donnees.ebitda || donnees.EBITDA || [],
        donnees.resultatNet || donnees.RESULTAT_NET || []
      ];
      for (var ar = 0; ar < arraysToCheck.length; ar++) {
        if (arraysToCheck[ar] && arraysToCheck[ar].length > 0 &&
            arraysToCheck[ar].length !== annees.length) {
          erreurs.push(_erreurValidation(
            "donnees",
            "Les séries de données doivent avoir la même longueur que les années (" +
            annees.length + " attendues)"
          ));
          break;
        }
      }
    }

  } catch (e) {
    Logger.log("VALIDATOR.validerDonneesFinancieres : " + e.message);
    erreurs.push(_erreurValidation("_system", "Erreur de validation: " + e.message));
  }

  return { valide: erreurs.length === 0, erreurs: erreurs };
}


// ── validerHypotheses — validate WACC assumptions ──────────────
// @param {Object} hypotheses — { Rf, Rm, Beta, Rp, EsurV, DsurV, Kd_brut, IS, ... }
// @returns {Object}          — { valide: boolean, erreurs: Array }
function validerHypotheses(hypotheses) {
  var erreurs = [];

  try {
    if (!hypotheses || typeof hypotheses !== "object") {
      return { valide: false, erreurs: [_erreurValidation("hypotheses", "Données hypothèses absentes ou invalides")] };
    }

    // Rf (Risk-free rate) — must be positive and reasonable (< 20%)
    var Rf = parseFloat(hypotheses.Rf);
    if (isNaN(Rf)) {
      erreurs.push(_erreurValidation("Rf", "Le taux sans risque (Rf) doit être numérique"));
    } else if (Rf < 0) {
      erreurs.push(_erreurValidation("Rf", "Le taux sans risque ne peut pas être négatif"));
    } else if (Rf > 0.20) {
      erreurs.push(_erreurValidation("Rf", "Le taux sans risque semble anormalement élevé (> 20%)"));
    }

    // Rm (Market return) — must be positive
    var Rm = parseFloat(hypotheses.Rm);
    if (isNaN(Rm)) {
      erreurs.push(_erreurValidation("Rm", "Le rendement du marché (Rm) doit être numérique"));
    } else if (Rm < 0) {
      erreurs.push(_erreurValidation("Rm", "Le rendement du marché ne peut pas être négatif"));
    }

    // Beta — must be positive and reasonable (0.1 - 3.0)
    var beta = parseFloat(hypotheses.Beta || hypotheses.beta);
    if (isNaN(beta)) {
      erreurs.push(_erreurValidation("Beta", "Le bêta doit être numérique"));
    } else if (beta <= 0) {
      erreurs.push(_erreurValidation("Beta", "Le bêta doit être strictement positif"));
    } else if (beta > 3.0) {
      erreurs.push(_erreurValidation("Beta", "Le bêta semble anormalement élevé (> 3.0)"));
    }

    // Rp (Risk premium) — must be >= 0
    var Rp = parseFloat(hypotheses.Rp);
    if (isNaN(Rp)) {
      erreurs.push(_erreurValidation("Rp", "La prime de risque (Rp) doit être numérique"));
    } else if (Rp < 0) {
      erreurs.push(_erreurValidation("Rp", "La prime de risque ne peut pas être négative"));
    }

    // E/V + D/V = 1 (capital structure coherence)
    var EsurV = parseFloat(hypotheses.EsurV || hypotheses.E_V);
    var DsurV = parseFloat(hypotheses.DsurV || hypotheses.D_V);
    if (!isNaN(EsurV) && !isNaN(DsurV)) {
      var somme = EsurV + DsurV;
      if (Math.abs(somme - 1.0) > 0.01) {
        erreurs.push(_erreurValidation("EsurV_DsurV",
          "La somme E/V + D/V doit être égale à 1 (actuel: " + somme.toFixed(4) + ")"));
      }
      if (EsurV < 0 || DsurV < 0) {
        erreurs.push(_erreurValidation("EsurV_DsurV", "E/V et D/V doivent être positifs"));
      }
      if (EsurV > 1 || DsurV > 1) {
        erreurs.push(_erreurValidation("EsurV_DsurV", "E/V et D/V ne peuvent pas dépasser 1"));
      }
    } else {
      if (isNaN(EsurV)) {
        erreurs.push(_erreurValidation("EsurV", "E/V doit être numérique"));
      }
      if (isNaN(DsurV)) {
        erreurs.push(_erreurValidation("DsurV", "D/V doit être numérique"));
      }
    }

    // Kd_brut (Cost of debt) — must be positive
    var Kd = parseFloat(hypotheses.Kd_brut || hypotheses.Kd);
    if (isNaN(Kd)) {
      erreurs.push(_erreurValidation("Kd_brut", "Le coût de la dette (Kd) doit être numérique"));
    } else if (Kd < 0) {
      erreurs.push(_erreurValidation("Kd_brut", "Le coût de la dette ne peut pas être négatif"));
    }

    // IS (Tax rate) — must be between 0 and 1 (or 0% and 100%)
    var IS = parseFloat(hypotheses.IS || hypotheses.is);
    if (isNaN(IS)) {
      erreurs.push(_erreurValidation("IS", "Le taux d'IS doit être numérique"));
    } else if (IS < 0) {
      erreurs.push(_erreurValidation("IS", "Le taux d'IS ne peut pas être négatif"));
    } else if (IS > 1 && IS <= 100) {
      // Likely entered as percentage, convert
      hypotheses.IS = IS / 100;
    } else if (IS > 1) {
      erreurs.push(_erreurValidation("IS", "Le taux d'IS doit être entre 0 et 1 (ou 0% et 100%)"));
    }

    // Cross-check: Rm should typically be > Rf
    if (!isNaN(Rf) && !isNaN(Rm) && Rm < Rf) {
      erreurs.push(_erreurValidation("Rm", "Le rendement du marché devrait être supérieur au taux sans risque"));
    }

  } catch (e) {
    Logger.log("VALIDATOR.validerHypotheses : " + e.message);
    erreurs.push(_erreurValidation("_system", "Erreur de validation: " + e.message));
  }

  return { valide: erreurs.length === 0, erreurs: erreurs };
}


// ── validerResultatsCalcul — validate calculation outputs ──────
// @param {Object} resultats — { wacc, dcf, ve, evEbitda, ... }
// @returns {Object}         — { valide: boolean, erreurs: Array }
function validerResultatsCalcul(resultats) {
  var erreurs = [];

  try {
    if (!resultats || typeof resultats !== "object") {
      return { valide: false, erreurs: [_erreurValidation("resultats", "Résultats de calcul absents ou invalides")] };
    }

    // WACC — must be between 0% and 50%
    var wacc = parseFloat(resultats.wacc || resultats.WACC);
    if (isNaN(wacc)) {
      erreurs.push(_erreurValidation("wacc", "Le WACC calculé n'est pas numérique"));
    } else if (wacc < 0) {
      erreurs.push(_erreurValidation("wacc", "Le WACC ne peut pas être négatif"));
    } else if (wacc > 0.50) {
      erreurs.push(_erreurValidation("wacc", "Le WACC semble anormalement élevé (> 50%)"));
    }

    // DCF / VE — if present, must be a number
    var dcf = resultats.dcf || resultats.DCF || resultats.VE;
    if (dcf !== undefined && dcf !== null && dcf !== "") {
      if (isNaN(parseFloat(dcf))) {
        erreurs.push(_erreurValidation("dcf", "La valorisation DCF n'est pas numérique"));
      }
    }

    // Score fiabilité — must be between 0 and 100
    var score = resultats.scoreFiabilite || resultats.SCORE_FIABILITE;
    if (score !== undefined && score !== null) {
      var s = parseFloat(score);
      if (isNaN(s)) {
        erreurs.push(_erreurValidation("scoreFiabilite", "Le score de fiabilité n'est pas numérique"));
      } else if (s < 0 || s > 100) {
        erreurs.push(_erreurValidation("scoreFiabilite", "Le score de fiabilité doit être entre 0 et 100"));
      } else if (s < (typeof SYS !== "undefined" ? SYS.SCORE_FIABILITE_MIN : 60)) {
        erreurs.push(_erreurValidation("scoreFiabilite",
          "Score de fiabilité insuffisant (" + s + " < " +
          (typeof SYS !== "undefined" ? SYS.SCORE_FIABILITE_MIN : 60) + ")"));
      }
    }

    // Statut calcul — if present, must be a valid status
    var statut = resultats.statut || resultats.STATUT;
    if (statut && typeof STATUTS_CALCUL !== "undefined") {
      var statutsValides = [];
      var sk;
      for (sk in STATUTS_CALCUL) {
        if (STATUTS_CALCUL.hasOwnProperty(sk)) statutsValides.push(STATUTS_CALCUL[sk]);
      }
      if (statutsValides.indexOf(statut) === -1) {
        erreurs.push(_erreurValidation("statut", "Statut de calcul invalide: " + statut));
      }
    }

  } catch (e) {
    Logger.log("VALIDATOR.validerResultatsCalcul : " + e.message);
    erreurs.push(_erreurValidation("_system", "Erreur de validation: " + e.message));
  }

  return { valide: erreurs.length === 0, erreurs: erreurs };
}


// ── validerImportDonnees — validate import data format ─────────
// @param {Object} donnees — { type, fileName, lignes, mapping, ... }
// @returns {Object}       — { valide: boolean, erreurs: Array }
function validerImportDonnees(donnees) {
  var erreurs = [];

  try {
    if (!donnees || typeof donnees !== "object") {
      return { valide: false, erreurs: [_erreurValidation("donnees", "Données d'import absentes")] };
    }

    // File type — must be supported
    var type = donnees.type || donnees.TYPE || "";
    var typesValides = ["xlsx", "xls", "csv", "pdf"];
    if (type && typesValides.indexOf(String(type).toLowerCase()) === -1) {
      erreurs.push(_erreurValidation("type", "Type de fichier non supporté: " + type));
    }

    // File size — check against limit
    var taille = donnees.taille || donnees.TAILLE || 0;
    var tailleMax = (typeof SYS !== "undefined" && SYS.IMPORT_TAILLE_MAX_BYTES) || 5242880;
    if (taille && parseInt(taille) > tailleMax) {
      erreurs.push(_erreurValidation("taille",
        "Fichier trop volumineux (" + Math.round(parseInt(taille) / 1048576) +
        " Mo > " + Math.round(tailleMax / 1048576) + " Mo)"));
    }

    // Number of lines — check against limit
    var lignes = donnees.lignes || donnees.LIGNES || [];
    var lignesMax = (typeof SYS !== "undefined" && SYS.IMPORT_LIGNES_MAX_XLSX) || 500;
    if (lignes && lignes.length > lignesMax) {
      erreurs.push(_erreurValidation("lignes",
        "Trop de lignes (" + lignes.length + " > " + lignesMax + ")"));
    }

    // Mapping — if present, must be an object with at least one entry
    var mapping = donnees.mapping || donnees.MAPPING;
    if (mapping !== undefined) {
      if (!mapping || typeof mapping !== "object" || Object.keys(mapping).length === 0) {
        erreurs.push(_erreurValidation("mapping", "Le mapping de colonnes est vide ou invalide"));
      }
    }

    // Statut import — if present, must be valid
    var statut = donnees.statut || donnees.STATUT;
    if (statut && typeof STATUTS_IMPORT !== "undefined") {
      var importStatuts = [];
      var ik;
      for (ik in STATUTS_IMPORT) {
        if (STATUTS_IMPORT.hasOwnProperty(ik)) importStatuts.push(STATUTS_IMPORT[ik]);
      }
      if (importStatuts.indexOf(statut) === -1) {
        erreurs.push(_erreurValidation("statut", "Statut d'import invalide: " + statut));
      }
    }

  } catch (e) {
    Logger.log("VALIDATOR.validerImportDonnees : " + e.message);
    erreurs.push(_erreurValidation("_system", "Erreur de validation: " + e.message));
  }

  return { valide: erreurs.length === 0, erreurs: erreurs };
}


// ── validerEmail — email format check ──────────────────────────
// @param {string} email — email address to validate
// @returns {Object}     — { valide: boolean, erreurs: Array, normalise?: string }
function validerEmail(email) {
  var erreurs = [];

  try {
    if (!email || typeof email !== "string") {
      return { valide: false, erreurs: [_erreurValidation("email", "Adresse email absente ou invalide")] };
    }

    var cleaned = email.trim().toLowerCase();

    if (cleaned.length < 5) {
      erreurs.push(_erreurValidation("email", "Adresse email trop courte"));
    } else if (cleaned.length > 254) {
      erreurs.push(_erreurValidation("email", "Adresse email trop longue"));
    } else if (!_EMAIL_PATTERN.test(cleaned)) {
      erreurs.push(_erreurValidation("email", "Format d'email invalide"));
    }

    return {
      valide: erreurs.length === 0,
      erreurs: erreurs,
      normalise: erreurs.length === 0 ? cleaned : null
    };

  } catch (e) {
    Logger.log("VALIDATOR.validerEmail : " + e.message);
    return { valide: false, erreurs: [_erreurValidation("email", "Erreur de validation")] };
  }
}


// ── validerRole — check role exists in ROLES ───────────────────
// @param {string} role — role string to validate
// @returns {Object}    — { valide: boolean, erreurs: Array }
function validerRole(role) {
  var erreurs = [];

  try {
    if (!role || typeof role !== "string") {
      return { valide: false, erreurs: [_erreurValidation("role", "Rôle absent ou invalide")] };
    }

    var rolesDisponibles = [];
    if (typeof ROLES !== "undefined") {
      var k;
      for (k in ROLES) {
        if (ROLES.hasOwnProperty(k)) rolesDisponibles.push(ROLES[k]);
      }
    } else {
      rolesDisponibles = ["SUPER_ADMIN", "ADMIN", "ASSISTANT", "USER", "VIEWER"];
    }

    if (rolesDisponibles.indexOf(role) === -1) {
      erreurs.push(_erreurValidation("role",
        "Rôle invalide: '" + role + "'. Rôles autorisés: " + rolesDisponibles.join(", ")));
    }

  } catch (e) {
    Logger.log("VALIDATOR.validerRole : " + e.message);
    erreurs.push(_erreurValidation("role", "Erreur de validation"));
  }

  return { valide: erreurs.length === 0, erreurs: erreurs };
}


// ── validerMontant — validate numeric amount ───────────────────
// @param {*} montant     — value to validate
// @param {number} min    — minimum value (optional, default 0)
// @param {number} max    — maximum value (optional, default 1e15)
// @returns {Object}      — { valide: boolean, erreurs: Array, valeur?: number }
function validerMontant(montant, min, max) {
  var erreurs = [];

  try {
    if (montant === null || montant === undefined || montant === "") {
      return { valide: false, erreurs: [_erreurValidation("montant", "Montant absent")] };
    }

    var num = parseFloat(montant);
    var minVal = (typeof min === "number") ? min : 0;
    var maxVal = (typeof max === "number") ? max : 1e15;

    if (isNaN(num)) {
      erreurs.push(_erreurValidation("montant", "Le montant doit être numérique (valeur: '" + montant + "')"));
    } else if (num < minVal) {
      erreurs.push(_erreurValidation("montant", "Le montant doit être >= " + minVal));
    } else if (num > maxVal) {
      erreurs.push(_erreurValidation("montant", "Le montant semble anormalement élevé (> " + maxVal + ")"));
    }

    return {
      valide: erreurs.length === 0,
      erreurs: erreurs,
      valeur: erreurs.length === 0 ? num : null
    };

  } catch (e) {
    Logger.log("VALIDATOR.validerMontant : " + e.message);
    return { valide: false, erreurs: [_erreurValidation("montant", "Erreur de validation")] };
  }
}


// ── validerDevise — check against accepted currencies ───────────
// @param {string} devise — currency code to validate
// @returns {Object}      — { valide: boolean, erreurs: Array }
function validerDevise(devise) {
  var erreurs = [];

  try {
    if (!devise || typeof devise !== "string") {
      return { valide: false, erreurs: [_erreurValidation("devise", "Devise absente")] };
    }

    var code = devise.trim().toUpperCase();
    if (code.length !== 3) {
      erreurs.push(_erreurValidation("devise", "Code devise invalide (3 caractères requis)"));
    } else if (_DEVISES_ACCEPTEES.indexOf(code) === -1) {
      erreurs.push(_erreurValidation("devise",
        "Devise non supportée: '" + code + "'. Devises acceptées: " +
        _DEVISES_ACCEPTEES.join(", ")));
    }

  } catch (e) {
    Logger.log("VALIDATOR.validerDevise : " + e.message);
    erreurs.push(_erreurValidation("devise", "Erreur de validation"));
  }

  return { valide: erreurs.length === 0, erreurs: erreurs };
}


// ── validerCodeEntreprise — validate code format ───────────────
// @param {string} code — company code to validate
// @returns {Object}    — { valide: boolean, erreurs: Array }
function validerCodeEntreprise(code) {
  var erreurs = [];

  try {
    if (!code || typeof code !== "string") {
      return { valide: false, erreurs: [_erreurValidation("codeEntreprise", "Code entreprise absent")] };
    }

    var trimmed = code.trim();

    if (trimmed.length < 2) {
      erreurs.push(_erreurValidation("codeEntreprise", "Le code entreprise doit contenir au moins 2 caractères"));
    } else if (trimmed.length > 50) {
      erreurs.push(_erreurValidation("codeEntreprise", "Le code entreprise ne doit pas dépasser 50 caractères"));
    }

    // Alphanumeric + hyphens + underscores only
    var pattern = /^[A-Za-z0-9_-]+$/;
    if (!pattern.test(trimmed)) {
      erreurs.push(_erreurValidation("codeEntreprise",
        "Le code entreprise ne doit contenir que des lettres, chiffres, tirets et underscores"));
    }

    // Must start with a letter or number (not a hyphen)
    if (trimmed.length > 0 && /^[_-]/.test(trimmed)) {
      erreurs.push(_erreurValidation("codeEntreprise", "Le code entreprise doit commencer par une lettre ou un chiffre"));
    }

  } catch (e) {
    Logger.log("VALIDATOR.validerCodeEntreprise : " + e.message);
    erreurs.push(_erreurValidation("codeEntreprise", "Erreur de validation"));
  }

  return { valide: erreurs.length === 0, erreurs: erreurs };
}


// ============================================================
// PRIVATE HELPERS
// ============================================================

// ── _erreurValidation — build standardized error object ────────
// @param {string} champ   — field name that failed validation
// @param {string} message — human-readable error message
// @returns {Object}       — { champ, message, code, timestamp }
function _erreurValidation(champ, message) {
  return {
    champ:     champ || "",
    message:   message || "Erreur de validation",
    code:      (typeof ERR !== "undefined" && ERR.ERR_CHAMP_OBLIGATOIRE) || "VALIDATION_ERROR",
    timestamp: new Date().toISOString()
  };
}
