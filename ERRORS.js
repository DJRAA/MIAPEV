// ============================================================
// ERRORS.gs — MIA·PEV V5.1 — Structured Error Codes Registry
//
// Purpose: Complete error code registry with categories, messages,
//          resolutions, and severity. Extends the ERR object from
//          CONSTANTS.gs with structured metadata for each error.
//
// Architecture:
//   - ERRORS_REGISTRY : master registry { CODE: { code, category,
//     message, resolution, severity } }
//   - Categories: AUTH, DATA, CALCUL, IMPORT, EXPORT, SYSTEM,
//     TEMPLATE, MIGRATION, VALIDATION
//   - getErrorInfo(code)     → full error object
//   - formatUserError(code)  → user-friendly message
//   - formatLogError(code, detail) → log-friendly message
//   - getErrorsByCategory(category) → all errors in a category
//
// Dependencies:
//   - CONSTANTS.gs : ERR, GRAVITE (for severity levels)
//
// ES5 STRICT — Zéro ES6 : pas de const/let/arrow/template/destructuring
// ============================================================


// ============================================================
// ERROR CATEGORIES
// ============================================================

var ERROR_CATEGORIES = {
  AUTH:       "AUTH",       // Authentication & authorization
  DATA:       "DATA",       // Data integrity & access
  CALCUL:     "CALCUL",     // Calculation engine
  IMPORT:     "IMPORT",     // Import pipeline
  EXPORT:     "EXPORT",     // Export & report generation
  SYSTEM:     "SYSTEM",     // Infrastructure & triggers
  TEMPLATE:   "TEMPLATE",   // Enterprise templates
  MIGRATION:  "MIGRATION",  // Schema migration
  VALIDATION: "VALIDATION", // Input validation
  BATCH:      "BATCH"       // Batch operations
};


// ============================================================
// ERRORS REGISTRY — 40 error codes
// ============================================================

var ERRORS_REGISTRY = {

  // ── AUTH (8) ───────────────────────────────────────────────
  "ERR_AUTH_INVALID": {
    code:        "ERR_AUTH_INVALID",
    category:    "AUTH",
    message:     "Session invalide ou expirée",
    resolution:  "Reconnectez-vous à l'application",
    severity:    "ERROR"
  },
  "ERR_AUTH_FORBIDDEN": {
    code:        "ERR_AUTH_FORBIDDEN",
    category:    "AUTH",
    message:     "Accès interdit — permissions insuffisantes",
    resolution:  "Contactez un administrateur pour obtenir les droits nécessaires",
    severity:    "ERROR"
  },
  "ERR_AUTH_HMAC_MISSING": {
    code:        "ERR_AUTH_HMAC_MISSING",
    category:    "AUTH",
    message:     "Clé de sécurité HMAC absente",
    resolution:  "Vérifiez la configuration de sécurité dans PARAMETRES",
    severity:    "ERROR"
  },
  "ERR_AUTH_HMAC_KEY_ABSENT": {
    code:        "ERR_AUTH_HMAC_KEY_ABSENT",
    category:    "AUTH",
    message:     "Clé HMAC non configurée dans le système",
    resolution:  "Un administrateur doit configurer la clé HMAC dans PARAMETRES",
    severity:    "FATAL"
  },
  "ERR_AUTH_ROLE_INVALID": {
    code:        "ERR_AUTH_ROLE_INVALID",
    category:    "AUTH",
    message:     "Rôle utilisateur invalide",
    resolution:  "Vérifiez l'assignation du rôle dans GESTION_USERS",
    severity:    "ERROR"
  },
  "ERR_AUTH_USER_SUSPENDED": {
    code:        "ERR_AUTH_USER_SUSPENDED",
    category:    "AUTH",
    message:     "Compte utilisateur suspendu",
    resolution:  "Contactez un administrateur pour réactiver le compte",
    severity:    "ERROR"
  },
  "ERR_AUTH_SESSION_TIMEOUT": {
    code:        "ERR_AUTH_SESSION_TIMEOUT",
    category:    "AUTH",
    message:     "Session expirée — durée d'inactivité dépassée",
    resolution:  "Reconnectez-vous pour continuer",
    severity:    "WARN"
  },
  "ERR_AUTH_403": {
    code:        "ERR_AUTH_403",
    category:    "AUTH",
    message:     "Accès interdit (403)",
    resolution:  "Vérifiez vos droits d'accès avec un administrateur",
    severity:    "ERROR"
  },

  // ── DATA (8) ───────────────────────────────────────────────
  "ERR_DATA_SHEET_NOT_FOUND": {
    code:        "ERR_DATA_SHEET_NOT_FOUND",
    category:    "DATA",
    message:     "Feuille de données introuvable",
    resolution:  "Vérifiez que la feuille existe dans le spreadsheet",
    severity:    "ERROR"
  },
  "ERR_DATA_ROW_NOT_FOUND": {
    code:        "ERR_DATA_ROW_NOT_FOUND",
    category:    "DATA",
    message:     "Ligne de données introuvable",
    resolution:  "Vérifiez l'identifiant de l'entreprise et réessayez",
    severity:    "WARN"
  },
  "ERR_DATA_FIELD_REQUIRED": {
    code:        "ERR_DATA_FIELD_REQUIRED",
    category:    "DATA",
    message:     "Champ obligatoire manquant",
    resolution:  "Complétez tous les champs obligatoires avant de continuer",
    severity:    "WARN"
  },
  "ERR_DATA_TYPE_MISMATCH": {
    code:        "ERR_DATA_TYPE_MISMATCH",
    category:    "DATA",
    message:     "Type de données inattendu",
    resolution:  "Vérifiez le format des données saisies",
    severity:    "WARN"
  },
  "ERR_DATA_DUPLICATE_KEY": {
    code:        "ERR_DATA_DUPLICATE_KEY",
    category:    "DATA",
    message:     "Clé dupliquée — l'enregistrement existe déjà",
    resolution:  "Utilisez la fonction de mise à jour au lieu de création",
    severity:    "WARN"
  },
  "ERR_DATA_LOCK_TIMEOUT": {
    code:        "ERR_DATA_LOCK_TIMEOUT",
    category:    "DATA",
    message:     "Serveur occupé — veuillez réessayer",
    resolution:  "Attendez quelques secondes puis réessayez l'opération",
    severity:    "WARN"
  },
  "ERR_DATA_ENTERPRISE_NOT_FOUND": {
    code:        "ERR_DATA_ENTERPRISE_NOT_FOUND",
    category:    "DATA",
    message:     "Entreprise introuvable dans la base",
    resolution:  "Vérifiez le code entreprise ou créez une nouvelle fiche",
    severity:    "WARN"
  },
  "ERR_DATA_QUOTA_EXCEEDED": {
    code:        "ERR_DATA_QUOTA_EXCEEDED",
    category:    "DATA",
    message:     "Quota d'entreprises atteint pour cet utilisateur",
    resolution:  "Supprimez une entreprise existante ou demandez une augmentation de quota",
    severity:    "WARN"
  },

  // ── CALCUL (5) ─────────────────────────────────────────────
  "ERR_CALCUL_WACC_INVALID": {
    code:        "ERR_CALCUL_WACC_INVALID",
    category:    "CALCUL",
    message:     "Résultat WACC invalide (NaN ou hors plage)",
    resolution:  "Vérifiez les hypothèses : E/V + D/V = 1, taux positifs, bêta > 0",
    severity:    "ERROR"
  },
  "ERR_CALCUL_DCF_DIVERGENCE": {
    code:        "ERR_CALCUL_DCF_DIVERGENCE",
    category:    "CALCUL",
    message:     "Le calcul DCF ne converge pas",
    resolution:  "Vérifiez la cohérence des FCF projetés et le taux d'actualisation",
    severity:    "ERROR"
  },
  "ERR_CALCUL_SCORE_INSUFFISANT": {
    code:        "ERR_CALCUL_SCORE_INSUFFISANT",
    category:    "CALCUL",
    message:     "Score de fiabilité insuffisant pour lancer le calcul",
    resolution:  "Complétez les données manquantes et relancez les contrôles",
    severity:    "WARN"
  },
  "ERR_CALCUL_TIMEOUT": {
    code:        "ERR_CALCUL_TIMEOUT",
    category:    "CALCUL",
    message:     "Le calcul a dépassé le temps maximum autorisé",
    resolution:  "Simplifiez les données ou contactez le support",
    severity:    "ERROR"
  },
  "ERR_CALCUL_MISSING_INPUT": {
    code:        "ERR_CALCUL_MISSING_INPUT",
    category:    "CALCUL",
    message:     "Données d'entrée manquantes pour le calcul",
    resolution:  "Complétez les données financières et les hypothèses",
    severity:    "WARN"
  },

  // ── IMPORT (6) ─────────────────────────────────────────────
  "ERR_IMPORT_FILE_TYPE": {
    code:        "ERR_IMPORT_FILE_TYPE",
    category:    "IMPORT",
    message:     "Type de fichier non supporté",
    resolution:  "Utilisez un fichier .xlsx, .xls, .csv ou .pdf",
    severity:    "ERROR"
  },
  "ERR_IMPORT_FILE_SIZE": {
    code:        "ERR_IMPORT_FILE_SIZE",
    category:    "IMPORT",
    message:     "Fichier trop volumineux",
    resolution:  "Réduisez la taille du fichier (max 5 Mo)",
    severity:    "ERROR"
  },
  "ERR_IMPORT_FILE_EMPTY": {
    code:        "ERR_IMPORT_FILE_EMPTY",
    category:    "IMPORT",
    message:     "Fichier vide ou illisible",
    resolution:  "Vérifiez que le fichier contient des données exploitables",
    severity:    "ERROR"
  },
  "ERR_IMPORT_PARSING": {
    code:        "ERR_IMPORT_PARSING",
    category:    "IMPORT",
    message:     "Erreur lors de l'analyse du fichier",
    resolution:  "Vérifiez le format du fichier et réessayez",
    severity:    "ERROR"
  },
  "ERR_IMPORT_GEMINI_API": {
    code:        "ERR_IMPORT_GEMINI_API",
    category:    "IMPORT",
    message:     "Erreur lors de l'appel à l'API Gemini",
    resolution:  "Vérifiez la connexion internet et la clé API Gemini",
    severity:    "ERROR"
  },
  "ERR_IMPORT_VALIDATION": {
    code:        "ERR_IMPORT_VALIDATION",
    category:    "IMPORT",
    message:     "Données importées nécessitant une validation manuelle",
    resolution:  "Vérifiez et corrigez les données dans l'étape Validation",
    severity:    "WARN"
  },

  // ── EXPORT (3) ─────────────────────────────────────────────
  "ERR_EXPORT_DRIVE": {
    code:        "ERR_EXPORT_DRIVE",
    category:    "EXPORT",
    message:     "Erreur lors de l'export vers Google Drive",
    resolution:  "Vérifiez les permissions Drive et l'espace disponible",
    severity:    "ERROR"
  },
  "ERR_EXPORT_PDF": {
    code:        "ERR_EXPORT_PDF",
    category:    "EXPORT",
    message:     "Erreur lors de la génération du PDF",
    resolution:  "Vérifiez que les données sont complètes et réessayez",
    severity:    "ERROR"
  },
  "ERR_EXPORT_NO_DATA": {
    code:        "ERR_EXPORT_NO_DATA",
    category:    "EXPORT",
    message:     "Aucune donnée à exporter",
    resolution:   "Complétez l'évaluation avant d'exporter",
    severity:    "WARN"
  },

  // ── SYSTEM (4) ─────────────────────────────────────────────
  "ERR_SYSTEM_GENERAL": {
    code:        "ERR_SYSTEM_GENERAL",
    category:    "SYSTEM",
    message:     "Erreur système inattendue",
    resolution:  "Réessayez l'opération. Si le problème persiste, contactez le support",
    severity:    "ERROR"
  },
  "ERR_SYSTEM_TRIGGER_DUPLICATE": {
    code:        "ERR_SYSTEM_TRIGGER_DUPLICATE",
    category:    "SYSTEM",
    message:     "Trigger dupliqué détecté et supprimé",
    resolution:  "Aucune action requise — nettoyage automatique",
    severity:    "WARN"
  },
  "ERR_SYSTEM_CACHE_CORRUPT": {
    code:        "ERR_SYSTEM_CACHE_CORRUPT",
    category:    "SYSTEM",
    message:     "Cache corrompu — invalidation automatique",
    resolution:  "Aucune action requise — le cache a été réinitialisé",
    severity:    "WARN"
  },
  "ERR_SYSTEM_QUOTA_API": {
    code:        "ERR_SYSTEM_QUOTA_API",
    category:    "SYSTEM",
    message:     "Quota API Google Apps Script atteint",
    resolution:  "Attendez quelques minutes avant de réessayer",
    severity:    "WARN"
  },

  // ── TEMPLATE (3) ───────────────────────────────────────────
  "ERR_TEMPLATE_NOT_FOUND": {
    code:        "ERR_TEMPLATE_NOT_FOUND",
    category:    "TEMPLATE",
    message:     "Template d'entreprise introuvable",
    resolution:  "Vérifiez le code template et réessayez",
    severity:    "ERROR"
  },
  "ERR_TEMPLATE_READ_ONLY": {
    code:        "ERR_TEMPLATE_READ_ONLY",
    category:    "TEMPLATE",
    message:     "Modification interdite sur un template système",
    resolution:  "Dupliquez le template pour créer votre propre copie",
    severity:    "ERROR"
  },
  "ERR_TEMPLATE_DUPLICATE_ERROR": {
    code:        "ERR_TEMPLATE_DUPLICATE_ERROR",
    category:    "TEMPLATE",
    message:     "Erreur lors de la duplication du template",
    resolution:  "Vérifiez votre quota d'entreprises et réessayez",
    severity:    "ERROR"
  },

  // ── MIGRATION (3) ──────────────────────────────────────────
  "ERR_MIGRATION_REQUIRED": {
    code:        "ERR_MIGRATION_REQUIRED",
    category:    "MIGRATION",
    message:     "Migration de schéma requise",
    resolution:  "Exécutez executerMigrations() pour mettre à jour le schéma",
    severity:    "ERROR"
  },
  "ERR_MIGRATION_FAILED": {
    code:        "ERR_MIGRATION_FAILED",
    category:    "MIGRATION",
    message:     "Échec de la migration de schéma",
    resolution:  "Vérifiez les logs LOG_SYSTEM et contactez le support",
    severity:    "FATAL"
  },
  "ERR_MIGRATION_SCHEMA_MISMATCH": {
    code:        "ERR_MIGRATION_SCHEMA_MISMATCH",
    category:    "MIGRATION",
    message:     "Incohérence détectée entre le schéma attendu et le schéma réel",
    resolution:  "Exécutez runFullAudit() pour diagnostiquer, puis executerMigrations()",
    severity:    "ERROR"
  },

  // ── VALIDATION (3) ─────────────────────────────────────────
  "ERR_VALIDATION_INPUT": {
    code:        "ERR_VALIDATION_INPUT",
    category:    "VALIDATION",
    message:     "Données saisies invalides",
    resolution:  "Corrigez les erreurs signalées et réessayez",
    severity:    "WARN"
  },
  "ERR_VALIDATION_XSS": {
    code:        "ERR_VALIDATION_XSS",
    category:    "VALIDATION",
    message:     "Contenu potentiellement dangereux détecté",
    resolution:  "Supprimez les balises HTML ou caractères spéciaux",
    severity:    "ERROR"
  },
  "ERR_VALIDATION_FORMAT": {
    code:        "ERR_VALIDATION_FORMAT",
    category:    "VALIDATION",
    message:     "Format de données incorrect",
    resolution:  "Respectez le format attendu (date, numérique, email, etc.)",
    severity:    "WARN"
  },

  // ── BATCH (2) ──────────────────────────────────────────────
  "ERR_BATCH_PARTIAL_WRITE": {
    code:        "ERR_BATCH_PARTIAL_WRITE",
    category:    "BATCH",
    message:     "Écriture partielle — certaines lignes n'ont pas été enregistrées",
    resolution:  "Vérifiez les logs et relancez l'opération pour les lignes en erreur",
    severity:    "WARN"
  },
  "ERR_BATCH_SIZE_EXCEEDED": {
    code:        "ERR_BATCH_SIZE_EXCEEDED",
    category:    "BATCH",
    message:     "Taille de lot dépassant la limite autorisée",
    resolution:  "Divisez l'opération en lots plus petits (max 100 lignes)",
    severity:    "WARN"
  }
};


// ============================================================
// PUBLIC API
// ============================================================

// ── getErrorInfo — returns full error object for a code ────────
// @param {string} code — error code (e.g., "ERR_AUTH_INVALID")
// @returns {Object}    — { code, category, message, resolution, severity } or null
function getErrorInfo(code) {
  try {
    if (!code || typeof code !== "string") {
      return null;
    }

    // Look up in registry
    if (ERRORS_REGISTRY[code]) {
      return ERRORS_REGISTRY[code];
    }

    // Fallback: try to match against ERR constants from CONSTANTS.gs
    if (typeof ERR !== "undefined" && ERR[code]) {
      return {
        code:        code,
        category:    "SYSTEM",
        message:     ERR[code],
        resolution:  "Consultez la documentation ou contactez le support",
        severity:    "ERROR"
      };
    }

    // Unknown error code
    return {
      code:        code,
      category:    "SYSTEM",
      message:     "Erreur inconnue: " + code,
      resolution:  "Contactez le support technique",
      severity:    "ERROR"
    };

  } catch (e) {
    Logger.log("ERRORS.getErrorInfo : " + e.message);
    return null;
  }
}


// ── formatUserError — returns user-friendly message ────────────
// @param {string} code — error code
// @returns {string}    — formatted message for user display
function formatUserError(code) {
  try {
    var info = getErrorInfo(code);
    if (!info) {
      return "Une erreur inattendue s'est produite. Veuillez réessayer.";
    }

    // User-friendly format: message + resolution
    var result = info.message;
    if (info.resolution && info.resolution !== "") {
      result += ". " + info.resolution;
    }

    return result;

  } catch (e) {
    Logger.log("ERRORS.formatUserError : " + e.message);
    return "Une erreur inattendue s'est produite.";
  }
}


// ── formatLogError — returns log-friendly message ──────────────
// @param {string} code   — error code
// @param {string} detail — additional detail (optional)
// @returns {string}      — formatted message for logging
function formatLogError(code, detail) {
  try {
    var info = getErrorInfo(code);
    if (!info) {
      return "[UNKNOWN] " + code + (detail ? " — " + detail : "");
    }

    var result = "[" + info.category + "] " + info.code + " : " + info.message;
    if (detail && String(detail).trim() !== "") {
      result += " — " + detail;
    }

    return result;

  } catch (e) {
    Logger.log("ERRORS.formatLogError : " + e.message);
    return "[SYSTEM] " + code;
  }
}


// ── getErrorsByCategory — returns all errors in a category ─────
// @param {string} category — category name (e.g., "AUTH", "DATA")
// @returns {Array}         — array of error objects
function getErrorsByCategory(category) {
  var results = [];

  try {
    if (!category || typeof category !== "string") {
      return results;
    }

    var keys = Object.keys(ERRORS_REGISTRY);
    for (var i = 0; i < keys.length; i++) {
      var errObj = ERRORS_REGISTRY[keys[i]];
      if (errObj.category === category) {
        results.push(errObj);
      }
    }

    // Sort by severity: FATAL first, then ERROR, then WARN, then INFO
    var severityOrder = { "FATAL": 0, "ERROR": 1, "WARN": 2, "INFO": 3 };
    results.sort(function(a, b) {
      return (severityOrder[a.severity] || 4) - (severityOrder[b.severity] || 4);
    });

  } catch (e) {
    Logger.log("ERRORS.getErrorsByCategory : " + e.message);
  }

  return results;
}


// ── getAllErrorCodes — returns all registered error codes ──────
// @returns {Array} — array of error code strings
function getAllErrorCodes() {
  try {
    return Object.keys(ERRORS_REGISTRY);
  } catch (e) {
    Logger.log("ERRORS.getAllErrorCodes : " + e.message);
    return [];
  }
}


// ── getErrorsBySeverity — returns all errors of a severity ─────
// @param {string} severity — severity level ("ERROR", "WARN", "FATAL", "INFO")
// @returns {Array}         — array of error objects
function getErrorsBySeverity(severity) {
  var results = [];

  try {
    if (!severity || typeof severity !== "string") {
      return results;
    }

    var keys = Object.keys(ERRORS_REGISTRY);
    for (var i = 0; i < keys.length; i++) {
      var errObj = ERRORS_REGISTRY[keys[i]];
      if (errObj.severity === severity) {
        results.push(errObj);
      }
    }

  } catch (e) {
    Logger.log("ERRORS.getErrorsBySeverity : " + e.message);
  }

  return results;
}
