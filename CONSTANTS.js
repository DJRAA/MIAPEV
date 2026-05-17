// ============================================================
// CONSTANTS.gs — MIA·PEV V5.1
// Fondation absolue — chargé EN PREMIER avant tout autre fichier
// Zéro chaîne hardcodée ailleurs dans le projet
// V5   : +9 feuilles import, wizard 7 étapes, Gemini, pipeline import
// V5.1 : +Système Entreprises Modèles (TEMPLATES)
//        +SYSTEM_USER_TEMPLATES, TYPES_ENTREPRISE, TEMPLATES_CODES
//        +TEMPLATES_META (descriptions pédagogiques)
//        +ERR_TEMPLATE_*, MODULES.TEMPLATE
//        +TAB_COLORS pour DB_ENTREPRISES_TEMPLATES
//        +MANIFEST, SCHEMA_REGISTRY (2 feuilles système)
//        +Cache TTL, Batch, Migration, Schema version
//        +ERR_SCHEMA_*, ERR_MIGRATION_*, ERR_BATCH_*, ERR_MANIFEST_*
// ============================================================


// ============================================================
// 1. NOMS DES FEUILLES (75 feuilles — MVP + V2)
// ============================================================

var SHEETS = {

  // ── MÉTIER MVP (12) ────────────────────────────────────────
  FICHE_ENTREPRISE:          "FICHE_ENTREPRISE",
  DONNEES_FINANCIERES_HISTO: "DONNEES_FINANCIERES_HISTO",
  FIABILITE_CONTROLES:       "FIABILITE_CONTROLES",
  IMPORT_ENTREPRISE:         "IMPORT_ENTREPRISE",
  NORMALISATION:             "NORMALISATION",
  RATIOS_HISTORIQUES:        "RATIOS_HISTORIQUES",
  HYPOTHESES:                "HYPOTHESES",
  MULTIPLES:                 "MULTIPLES",
  SYNTHESE_DECISION:         "SYNTHESE_DECISION",
  LIVRABLES:                 "LIVRABLES",
  WACC:                      "WACC",
  DCF:                       "DCF",

  // ── MÉTIER V2 (12) ─────────────────────────────────────────
  CAPTABLE:                  "CAPTABLE",
  HYPOTHESES_MARCHE:         "HYPOTHESES_MARCHE",
  RATIOS_PREVISIONNELS:      "RATIOS_PREVISIONNELS",
  PROJECTIONS_FINANCIERES:   "PROJECTIONS_FINANCIERES",
  BENCHMARKS:                "BENCHMARKS",
  SCENARIOS:                 "SCENARIOS",
  SENSIBILITES:              "SENSIBILITES",
  STRESS_TEST:               "STRESS_TEST",
  VC_SCORECARD:              "VC_SCORECARD",
  ESG_IMPACT:                "ESG_IMPACT",
  MEMORANDUM_INVESTISSEMENT: "MEMORANDUM_INVESTISSEMENT",
  VUE_INVESTISSEUR:          "VUE_INVESTISSEUR",

  // ── SYSTÈME SÉCURITÉ (6) ───────────────────────────────────
  CONNEXION:                 "CONNEXION",
  DATA_MASTER:               "DATA_MASTER",
  GESTION_USERS:             "GESTION_USERS",
  GESTION_TIMEOUTS:          "GESTION_TIMEOUTS",
  PARAMETRES_ROLES:          "PARAMETRES_ROLES",
  PARAMETRES_ENTREPRISES:    "PARAMETRES_ENTREPRISES",

  // ── SYSTÈME AUDIT & LOGS (7) ───────────────────────────────
  JOURNAL_GLOBAL:            "JOURNAL_GLOBAL",
  JOURNAL_VALIDATION:        "JOURNAL_VALIDATION",
  LOG_SYSTEM:                "LOG_SYSTEM",
  LOG_ADMIN:                 "LOG_ADMIN",
  HISTORIQUE_MODIFICATIONS:  "HISTORIQUE_MODIFICATIONS",
  AUDIT_TRAIL:               "AUDIT_TRAIL",
  REGISTRE_ONGLETS:          "REGISTRE_ONGLETS",

  // ── SYSTÈME BASE DE DONNÉES (6) ────────────────────────────
  DB_ENTREPRISES:            "DB_ENTREPRISES",
  DB_FINANCIERES_HISTO:      "DB_FINANCIERES_HISTO",
  DB_PROJECTIONS:            "DB_PROJECTIONS",
  DB_NORMALISEES:            "DB_NORMALISEES",
  IMPORT:                    "IMPORT",
  DONNEES_INCOMPLETES:       "DONNEES_INCOMPLETES",

  // ── SYSTÈME RÉFÉRENTIELS (2) ───────────────────────────────
  REFERENTIEL_PAYS:          "REFERENTIEL_PAYS",
  REFERENTIEL_SECTEURS:      "REFERENTIEL_SECTEURS",

  // ── SYSTÈME CONFIGURATION (5) ──────────────────────────────
  PARAMETRES:                "PARAMETRES",
  BACKUP_CONFIG:             "BACKUP_CONFIG",
  HEALTHCHECK:               "HEALTHCHECK",
  NOTIFICATIONS:             "NOTIFICATIONS",
  CHARTE_GRAPHIQUE:          "CHARTE_GRAPHIQUE",

  // ── SYSTÈME MANIFEST & SCHÉMA (2) — V5.1 ──────────────────
  MANIFEST:                  "MANIFEST",
  SCHEMA_REGISTRY:           "SCHEMA_REGISTRY",

  // ── MOTEURS (4) ────────────────────────────────────────────
  CALCUL_DCF:                "CALCUL_DCF",
  CALCUL_WACC:               "CALCUL_WACC",
  CAPTABLE_CALC:             "CAPTABLE_CALC",
  CHECK_CONTROLES:           "CHECK_CONTROLES",

  // ── DOCUMENTATION (9) ──────────────────────────────────────
  LEXIQUE:                   "LEXIQUE",
  FORMULES_REFERENCE:        "FORMULES_REFERENCE",
  DATA_DICTIONARY:           "DATA_DICTIONARY",
  VERSION_CONTROL:           "VERSION_CONTROL",
  TEST_CASES:                "TEST_CASES",
  ERROR_CODES:               "ERROR_CODES",
  CHANGELOG:                 "CHANGELOG",
  INFOS_OUTIL:               "INFOS_OUTIL",
  DOCUMENTATION:             "DOCUMENTATION",

  // ── NAVIGATION / SUIVI (3) ─────────────────────────────────
  ACCUEIL:                   "ACCUEIL",
  PARCOURS:                  "PARCOURS",
  ROADMAP_OPERATIONNELLE:    "ROADMAP_OPERATIONNELLE",

  // ── IMPORT INTELLIGENT (9) — V5 ───────────────────────────
  IMPORT_FILES:              "IMPORT_FILES",
  IMPORT_QUEUE:              "IMPORT_QUEUE",
  IMPORT_RAW_DATA:           "IMPORT_RAW_DATA",
  IMPORT_MAPPING:            "IMPORT_MAPPING",
  IMPORT_VALIDATION:         "IMPORT_VALIDATION",
  IMPORT_ERRORS:             "IMPORT_ERRORS",
  IMPORT_HISTORY:            "IMPORT_HISTORY",
  IMPORT_SOURCES:            "IMPORT_SOURCES",
  IMPORT_TEMPLATES:          "IMPORT_TEMPLATES"
};


// ============================================================
// 2. FEUILLES V2 — masquées jusqu'à la mise à jour V2
// ============================================================

var SHEETS_V2 = [
  "CAPTABLE",
  "HYPOTHESES_MARCHE",
  "RATIOS_PREVISIONNELS",
  "PROJECTIONS_FINANCIERES",
  "BENCHMARKS",
  "SCENARIOS",
  "SENSIBILITES",
  "STRESS_TEST",
  "VC_SCORECARD",
  "ESG_IMPACT",
  "MEMORANDUM_INVESTISSEMENT",
  "VUE_INVESTISSEUR",
  "PARAMETRES_ENTREPRISES",
  "HISTORIQUE_MODIFICATIONS",
  "AUDIT_TRAIL",
  "REGISTRE_ONGLETS",
  "DB_PROJECTIONS",
  "DB_NORMALISEES",
  "REFERENTIEL_PAYS",
  "REFERENTIEL_SECTEURS",
  "BACKUP_CONFIG",
  "HEALTHCHECK",
  "NOTIFICATIONS",
  "CHARTE_GRAPHIQUE",
  "CAPTABLE_CALC",
  "VERSION_CONTROL",
  "TEST_CASES",
  "ERROR_CODES",
  "CHANGELOG",
  "INFOS_OUTIL",
  "DOCUMENTATION",
  "ROADMAP_OPERATIONNELLE",
  "IMPORT_SOURCES",
  "IMPORT_TEMPLATES",
  "MANIFEST",
  "SCHEMA_REGISTRY"
];


// ============================================================
// 3. COULEURS D'ONGLETS PAR FEUILLE
// ============================================================

var TAB_COLORS = {

  // MÉTIER MVP
  "FICHE_ENTREPRISE":          "#1565C0",
  "DONNEES_FINANCIERES_HISTO": "#1565C0",
  "FIABILITE_CONTROLES":       "#1565C0",
  "IMPORT_ENTREPRISE":         "#1565C0",
  "NORMALISATION":             "#1565C0",
  "RATIOS_HISTORIQUES":        "#1565C0",
  "HYPOTHESES":                "#1565C0",
  "MULTIPLES":                 "#1565C0",
  "SYNTHESE_DECISION":         "#1565C0",
  "LIVRABLES":                 "#1565C0",
  "WACC":                      "#1565C0",
  "DCF":                       "#1565C0",

  // MÉTIER V2
  "CAPTABLE":                  "#1565C0",
  "HYPOTHESES_MARCHE":         "#1565C0",
  "RATIOS_PREVISIONNELS":      "#1565C0",
  "PROJECTIONS_FINANCIERES":   "#1565C0",
  "BENCHMARKS":                "#1565C0",
  "SCENARIOS":                 "#1565C0",
  "SENSIBILITES":              "#1565C0",
  "STRESS_TEST":               "#1565C0",
  "VC_SCORECARD":              "#1565C0",
  "ESG_IMPACT":                "#1565C0",
  "MEMORANDUM_INVESTISSEMENT": "#1565C0",
  "VUE_INVESTISSEUR":          "#1565C0",

  // SYSTÈME
  "CONNEXION":                 "#37474F",
  "DATA_MASTER":               "#37474F",
  "GESTION_USERS":             "#37474F",
  "GESTION_TIMEOUTS":          "#37474F",
  "PARAMETRES_ROLES":          "#37474F",
  "PARAMETRES_ENTREPRISES":    "#37474F",
  "JOURNAL_GLOBAL":            "#37474F",
  "JOURNAL_VALIDATION":        "#37474F",
  "LOG_SYSTEM":                "#37474F",
  "LOG_ADMIN":                 "#37474F",
  "HISTORIQUE_MODIFICATIONS":  "#37474F",
  "AUDIT_TRAIL":               "#37474F",
  "REGISTRE_ONGLETS":          "#37474F",
  "DB_ENTREPRISES":            "#37474F",
  "DB_FINANCIERES_HISTO":      "#37474F",
  "DB_PROJECTIONS":            "#37474F",
  "DB_NORMALISEES":            "#37474F",
  "IMPORT":                    "#37474F",
  "DONNEES_INCOMPLETES":       "#37474F",
  "REFERENTIEL_PAYS":          "#37474F",
  "REFERENTIEL_SECTEURS":      "#37474F",
  "PARAMETRES":                "#37474F",
  "BACKUP_CONFIG":             "#37474F",
  "HEALTHCHECK":               "#37474F",
  "NOTIFICATIONS":             "#37474F",
  "CHARTE_GRAPHIQUE":          "#37474F",
  "MANIFEST":                  "#37474F",
  "SCHEMA_REGISTRY":           "#37474F",

  // MOTEURS
  "CALCUL_DCF":                "#E65100",
  "CALCUL_WACC":               "#E65100",
  "CAPTABLE_CALC":             "#E65100",
  "CHECK_CONTROLES":           "#E65100",

  // DOCUMENTATION
  "LEXIQUE":                   "#2E7D32",
  "FORMULES_REFERENCE":        "#2E7D32",
  "DATA_DICTIONARY":           "#2E7D32",
  "VERSION_CONTROL":           "#2E7D32",
  "TEST_CASES":                "#2E7D32",
  "ERROR_CODES":               "#2E7D32",
  "CHANGELOG":                 "#2E7D32",
  "INFOS_OUTIL":               "#2E7D32",
  "DOCUMENTATION":             "#2E7D32",

  // NAVIGATION
  "ACCUEIL":                   "#6A1B9A",
  "PARCOURS":                  "#6A1B9A",

  // SUIVI
  "ROADMAP_OPERATIONNELLE":    "#B71C1C",

  // IMPORT INTELLIGENT — V5
  "IMPORT_FILES":              "#00695C",
  "IMPORT_QUEUE":              "#00695C",
  "IMPORT_RAW_DATA":           "#00695C",
  "IMPORT_MAPPING":            "#00695C",
  "IMPORT_VALIDATION":         "#00695C",
  "IMPORT_ERRORS":             "#00695C",
  "IMPORT_HISTORY":            "#00695C",
  "IMPORT_SOURCES":            "#00695C",
  "IMPORT_TEMPLATES":          "#00695C"
};


// ============================================================
// 4. PARAMÈTRES SYSTÈME
// ============================================================

var SYS = {
  NOM_APP:                      "MIA·PEV V5",
  MAX_ENTREPRISES_PAR_USER:     10,
  TTL_SESSION_MINUTES:          30,
  LAZY_LOAD_MAX_LIGNES:         50,
  LOCK_TIMEOUT_MS:              10000,
  SCORE_FIABILITE_MIN:          60,
  SLEEP_CREATION_FEUILLE_MS:    200,
  TTL_CACHE_CALCUL_SECONDES:    600,
  POLL_INTERVAL_MS:             2000,
  VERSION_APP:                  "V5.1",
  TEMP_PASSWORD:                "MIAPEV_CHANGE_ME_2025",

  // Import intelligent
  IMPORT_TAILLE_MAX_BYTES:      5242880,
  IMPORT_LIGNES_MAX_XLSX:       500,
  IMPORT_TTL_CACHE_PIPELINE:    300,
  IMPORT_GEMINI_TIMEOUT_MS:     25000,

  // Gemini API
  GEMINI_API_URL:   "https://generativelanguage.googleapis.com/v1beta/models/gemini-1.5-flash:generateContent",
  GEMINI_MAX_TOKENS: 2048,

  // Entreprises Modèles — V5.1
  // Nombre maximum de templates simultanément actifs dans le système
  MAX_TEMPLATES_SYSTEME:        10,
  // TTL cache liste templates (évite relecture Sheet à chaque ouverture sidebar)
  TTL_CACHE_TEMPLATES_SECONDES: 300,

  // Opérations par lot (Batch) — V5.1
  BATCH_TAILLE_MAX:             100,          // Max rows per batch write
  BATCH_SLEEP_MS:               100,          // Sleep between batches
  BATCH_INIT_TIMEOUT_MS:        300000,       // 5 min max for full init

  // Cache TTL — V5.1
  CACHE_TTL_PARAMS_SEC:         60,           // DAL parameter cache
  CACHE_TTL_FIND_SEC:           30,           // DAL findRow cache
  CACHE_TTL_SCHEMA_SEC:         120,          // DAL schema cache
  CACHE_TTL_SESSION_SEC:        1800          // Session cache (30 min)
};


// ============================================================
// 5. RÔLES ET NIVEAUX D'ACCÈS
// ============================================================

var ROLES = {
  SUPER_ADMIN: "SUPER_ADMIN",
  ADMIN:       "ADMIN",
  ASSISTANT:   "ASSISTANT",
  USER:        "USER",
  VIEWER:      "VIEWER"
};

var ROLES_NIVEAU = {
  "SUPER_ADMIN": 5,
  "ADMIN":       4,
  "ASSISTANT":   3,
  "USER":        2,
  "VIEWER":      1
};


// ============================================================
// 6. STATUTS UTILISATEUR
// ============================================================

var STATUTS_USER = {
  ACTIF:    "ACTIF",
  INACTIF:  "INACTIF",
  SUSPENDU: "SUSPENDU"
};


// ============================================================
// 7. STATUTS DU MOTEUR DE CALCUL
// ============================================================

var STATUTS_CALCUL = {
  EN_ATTENTE: "EN_ATTENTE",
  EN_COURS:   "EN_COURS",
  DONE:       "DONE",
  ERREUR:     "ERREUR",
  TIMEOUT:    "TIMEOUT"
};


// ============================================================
// 8. STATUTS PIPELINE IMPORT — V5
// ============================================================

var STATUTS_IMPORT = {
  DRAFT:      "DRAFT",
  EN_ATTENTE: "EN_ATTENTE",
  PARSING:    "PARSING",
  EXTRACTION: "EXTRACTION",
  MAPPING:    "MAPPING",
  VALIDATION: "VALIDATION",
  VALIDE:     "VALIDE",
  REJETE:     "REJETE",
  DONE:       "DONE",
  ERREUR:     "ERREUR"
};


// ============================================================
// 9. SCORES DE CONFIANCE EXTRACTION — V5
// ============================================================

var CONFIANCE = {
  EXACTE:   100,
  GEMINI:    75,
  SYNONYME:  85,
  PARTIEL:   60,
  REGEX:     40,
  INCONNUE:   0
};

var CONFIANCE_SEUIL_MIN = 40;


// ============================================================
// 10. LABELS DES ÉTAPES DU MOTEUR DE CALCUL (5 étapes)
// ============================================================

var CALCUL_LABELS = {
  1: "Normalisation des données",
  2: "Contrôles qualité",
  3: "Calcul du WACC",
  4: "Calcul DCF",
  5: "Multiples & Synthèse"
};


// ============================================================
// 11. WIZARD — 7 ÉTAPES — V5
// ============================================================

var NB_ETAPES_WIZARD = 7;

var ETAPES_LABELS = {
  1: "Identification de l'entreprise",
  2: "Import documents",
  3: "Extraction & Parsing",
  4: "Validation & Complétion",
  5: "Lancement du calcul",
  6: "Résultats & Analyse",
  7: "Export & Livrables"
};


// ============================================================
// 12. INDEX DE COLONNES — FEUILLE PARCOURS
// ============================================================

var COL = {
  PARCOURS_USER_ID:          0,
  PARCOURS_CODE_ENTREPRISE:  1,
  PARCOURS_ETAPE_COURANTE:   2,
  PARCOURS_ETAPES_VALIDEES:  3,
  PARCOURS_DATE_MAJ:         4,
  PARCOURS_STATUT_CALCUL:    5,
  PARCOURS_DATE_DERNIERE:    6,
  PARCOURS_WIZARD_VERSION:   7
};


// ============================================================
// 13. MODULES (pour waLog et traçabilité)
// ============================================================

var MODULES = {
  METIER:    "METIER",
  ADMIN:     "ADMIN",
  EXPORT:    "EXPORT",
  DAL:       "DAL",
  WIZARD:    "WIZARD",
  CORE:      "CORE",
  IMPORT:    "IMPORT",
  TEMPLATE:  "TEMPLATE",    // V5.1 — actions sur entreprises modèles
  MANIFEST:  "MANIFEST",    // V5.1 — gestion manifest & schéma
  MIGRATION: "MIGRATION"    // V5.1 — migrations de schéma BDD
};


// ============================================================
// 14. NIVEAUX DE GRAVITÉ
// ============================================================

var GRAVITE = {
  INFO:  "INFO",
  WARN:  "WARN",
  ERROR: "ERROR",
  FATAL: "FATAL"
};


// ============================================================
// 15. STYLE DES HEADERS DE FEUILLES
// ============================================================

var HEADER_STYLE = {
  BACKGROUND:  "#263238",
  FONT_COLOR:  "#FFFFFF",
  FONT_WEIGHT: "bold",
  FONT_SIZE:   9
};


// ============================================================
// 16. CODES ERREURS
// ============================================================

var ERR = {
  // Accès et sécurité
  ERR_403:                    "ACCÈS_INTERDIT_403",
  ERR_SESSION_INVALIDE:       "SESSION_INVALIDE",
  ERR_HMAC_ABSENT:            "CLÉ_SÉCURITÉ_MANQUANTE",
  ERR_NO_HASH:                "HMAC_KEY_ABSENTE",

  // Système
  ERR_LOCK_TIMEOUT:           "SERVEUR_OCCUPÉ_RÉESSAYER",
  ERR_SYSTEME:                "ERREUR_SYSTEME",
  ERR_TIMEOUT:                "CALCUL_TIMEOUT",

  // Métier
  ERR_SCORE_INSUFFISANT:      "SCORE_FIABILITE_INSUFFISANT",
  ERR_CHAMP_OBLIGATOIRE:      "CHAMP_OBLIGATOIRE_MANQUANT",
  ERR_ENTREPRISE_ABSENTE:     "ENTREPRISE_INTROUVABLE",

  // Export
  ERR_EXPORT_DRIVE:           "ERREUR_EXPORT_DRIVE",

  // Import — V5
  ERR_IMPORT_TYPE_INVALIDE:   "IMPORT_TYPE_FICHIER_NON_SUPPORTE",
  ERR_IMPORT_TAILLE_MAX:      "IMPORT_FICHIER_TROP_VOLUMINEUX",
  ERR_IMPORT_VIDE:            "IMPORT_FICHIER_VIDE_OU_ILLISIBLE",
  ERR_IMPORT_PARSING:         "IMPORT_ERREUR_PARSING",
  ERR_IMPORT_GEMINI:          "IMPORT_ERREUR_APPEL_GEMINI",
  ERR_IMPORT_VALIDATION:      "IMPORT_VALIDATION_REQUISE",
  ERR_IMPORT_FILE_ID:         "IMPORT_FILE_ID_INTROUVABLE",

  // Templates Entreprises Modèles — V5.1
  ERR_TEMPLATE_INTROUVABLE:   "TEMPLATE_INTROUVABLE",
  ERR_TEMPLATE_LECTURE_SEULE: "TEMPLATE_MODIFICATION_INTERDITE",
  ERR_TEMPLATE_QUOTA_USER:    "QUOTA_ENTREPRISES_USER_ATTEINT",
  ERR_TEMPLATE_DUPLICATION:   "ERREUR_DUPLICATION_TEMPLATE",

  // Schéma & Migration — V5.1
  ERR_SCHEMA_MISMATCH:        "SCHEMA_INCOHERENT",
  ERR_MIGRATION_REQUIRED:     "MIGRATION_REQUISE",
  ERR_BATCH_PARTIAL:          "BATCH_ECRITURE_PARTIELLE",
  ERR_MANIFEST_ABSENT:        "MANIFEST_INTROUVABLE"
};


// ============================================================
// 17. VERSION WIZARD — rétrocompatibilité
// ============================================================

var WIZARD_VERSIONS = {
  V4: "V4",
  V5: "V5"
};

var WIZARD_VERSION_COURANTE = WIZARD_VERSIONS.V5;


// ============================================================
// 18. DONNÉES DE RÉFÉRENCE FICT-001 (validation moteur)
// ============================================================

var REF_FICT001 = {
  Rf:             0.055,
  Rm:             0.065,
  Beta:           1.25,
  Rp:             0.025,
  Ke:             0.1613,
  Kd_brut:        0.09,
  IS_Benin:       0.30,
  Kd_net:         0.063,
  EsurV:          0.70,
  DsurV:          0.30,
  WACC_cible:     0.1318,
  WACC_tolerance: 0.0001
};


// ============================================================
// 19. SYSTÈME ENTREPRISES MODÈLES — V5.1
// ============================================================

// ── User système propriétaire de tous les templates ──────────
// Ce userId n'existe jamais dans DATA_MASTER (pas de login possible).
// Il est utilisé uniquement comme clé USER_ID dans les feuilles
// métier pour isoler les données templates des données utilisateur.
// Toute tentative de login avec cet ID est bloquée par CORE.gs.
var SYSTEM_USER_TEMPLATES = "SYSTEM_TEMPLATES";

// ── Types d'entreprises ──────────────────────────────────────
// Stocké dans la colonne TYPE_ENTREPRISE de DB_ENTREPRISES.
// Permet de filtrer côté sidebar et de bloquer les écritures
// sur les templates en lecture seule.
var TYPES_ENTREPRISE = {
  USER:     "USER",       // entreprise réelle créée par un user
  TEMPLATE: "TEMPLATE",  // modèle système — lecture seule
  DEMO:     "DEMO"       // démonstration commerciale — lecture seule
};

// ── Codes des 5 templates officiels ─────────────────────────
// Préfixe TPL- distingue visuellement des codes ENT_ utilisateur.
// Ces codes sont les clés primaires CODE_ENTREPRISE dans toutes
// les feuilles métier sous USER_ID = SYSTEM_TEMPLATES.
var TEMPLATES_CODES = {
  FINTECH:   "TPL-FINTECH-001",   // FinTech UEMOA — référence WACC 13.18%
  AGRO:      "TPL-AGRO-001",      // Agro-industrie Côte d'Ivoire
  DISTRIB:   "TPL-DISTRIB-001",   // Commerce / Distribution Sénégal
  INDUSTRIE: "TPL-INDUSTRIE-001", // Industrie lourde Cameroun
  SAAS:      "TPL-SAAS-001"       // SaaS / EdTech croissance forte
};

// ── Métadonnées pédagogiques des templates ───────────────────
// Utilisées par la sidebar et la vue aperçu pour informer
// l'utilisateur sur le contexte et les apprentissages clés
// de chaque template avant duplication ou consultation.
var TEMPLATES_META = {

  "TPL-FINTECH-001": {
    nom:        "PaySwift SARL",
    secteur:    "FinTech",
    pays:       "Bénin",
    icone:      "💳",
    badge:      "Référence WACC",
    resume:     "PME FinTech structurée, croissance 10%/an. " +
                "Données complètes jusqu'à l'étape 5. " +
                "Référence de validation du moteur : WACC = 13,18%.",
    points_cles: [
      "WACC calibré UEMOA — Rf=5,5% · β=1,25 · Rp=2,5%",
      "FCF positif dès l'an 1 — marge EBITDA 25%",
      "Structure financière équilibrée E/V=70% D/V=30%",
      "Valorisation DCF convergente avec multiples sectoriels"
    ],
    difficulte: "Intermédiaire",
    etape_max:  5
  },

  "TPL-AGRO-001": {
    nom:        "AgroCI Négoce SA",
    secteur:    "Agro-industrie",
    pays:       "Côte d'Ivoire",
    icone:      "🌾",
    badge:      "BFR élevé",
    resume:     "Négoce agricole avec BFR structurellement élevé. " +
                "Illustre la tension trésorerie / rentabilité " +
                "typique des PME agro-industrielles OHADA.",
    points_cles: [
      "BFR > 60 jours CA — financement cycle d'exploitation",
      "Marge EBITDA faible (12-15%) compensée par volume",
      "Saisonnalité forte — FCF négatif T1/T3",
      "Gearing modéré — dette CT dominante"
    ],
    difficulte: "Avancé",
    etape_max:  5
  },

  "TPL-DISTRIB-001": {
    nom:        "DistribDakar SAS",
    secteur:    "Commerce · Distribution",
    pays:       "Sénégal",
    icone:      "🏪",
    badge:      "PME mature",
    resume:     "PME de distribution mature, profil de risque faible. " +
                "Idéale pour découvrir l'outil avec des données " +
                "simples et des résultats stables.",
    points_cles: [
      "Croissance stable 6%/an — pas de rupture de modèle",
      "Structure bilan saine — fonds propres positifs",
      "Multiple CA = approche principale de valorisation",
      "Score fiabilité > 85 — données complètes 3 ans"
    ],
    difficulte: "Débutant",
    etape_max:  5
  },

  "TPL-INDUSTRIE-001": {
    nom:        "CimCam Industries SA",
    secteur:    "Industrie · BTP",
    pays:       "Cameroun",
    icone:      "🏭",
    badge:      "CAPEX lourd",
    resume:     "Entreprise industrielle à forte intensité capitalistique. " +
                "Met en évidence l'impact des CAPEX sur le FCF " +
                "et le rôle de la dette LT dans le financement.",
    points_cles: [
      "CAPEX/CA > 8% — investissements lourds récurrents",
      "Amortissements significatifs — EBITDA ≠ Cash",
      "Dette LT dominante — Kd impactant le WACC",
      "IS Cameroun 33% — fiscalité plus lourde"
    ],
    difficulte: "Avancé",
    etape_max:  5
  },

  "TPL-SAAS-001": {
    nom:        "EduTech Lagos Ltd",
    secteur:    "SaaS · Éducation",
    pays:       "Nigeria",
    icone:      "🚀",
    badge:      "Croissance forte",
    resume:     "Startup SaaS à forte croissance, résultat net négatif " +
                "les 2 premières années. Illustre la valorisation " +
                "par les revenus récurrents (ARR) et les multiples VC.",
    points_cles: [
      "Croissance CA > 35%/an — phase d'acquisition",
      "Cash-burn les années 1-2 — FCF négatif",
      "Valorisation par multiple ARR — pas DCF classique",
      "Prime risque Nigeria (NGN) — impact Rp sur WACC"
    ],
    difficulte: "Expert",
    etape_max:  5
  }
};

// ── Feuilles métier à copier lors d'une duplication ─────────
// Liste exhaustive des feuilles concernées par dupliquerTemplate().
// Toute nouvelle feuille métier ajoutée au projet doit être
// référencée ici pour être incluse dans la duplication.
// Ordre : du plus simple au plus dépendant (pas d'impact réel
// mais aide à la lisibilité des logs).
var TEMPLATES_FEUILLES_METIER = [
  "FICHE_ENTREPRISE",
  "DONNEES_FINANCIERES_HISTO",
  "HYPOTHESES",
  "NORMALISATION",
  "RATIOS_HISTORIQUES",
  "FIABILITE_CONTROLES",
  "CHECK_CONTROLES",
  "CALCUL_WACC",
  "CALCUL_DCF",
  "MULTIPLES",
  "SYNTHESE_DECISION",
  "PARCOURS"
];

// ── Permissions par rôle sur les templates ───────────────────
// VIEWER      : aperçu lecture seule uniquement
// USER        : aperçu + duplication
// ASSISTANT   : aperçu + duplication
// ADMIN       : aperçu + duplication + gestion admin
// SUPER_ADMIN : tout — y compris création / suppression template
var TEMPLATES_PERMISSIONS = {
  APERCU:      ["VIEWER", "USER", "ASSISTANT", "ADMIN", "SUPER_ADMIN"],
  DUPLIQUER:   ["USER", "ASSISTANT", "ADMIN", "SUPER_ADMIN"],
  GERER:       ["ADMIN", "SUPER_ADMIN"],
  CREER:       ["SUPER_ADMIN"],
  SUPPRIMER:   ["SUPER_ADMIN"]
};


// ============================================================
// 20. SCHÉMA & MIGRATION — V5.1
// ============================================================

// ── Version courante du schéma de la base de données ────────
// Utilisée par MIGRATIONS.gs pour détecter les écarts entre
// le schéma attendu par le code et celui effectif dans le
// spreadsheet. Toute modification structurelle (ajout/suppression
// de colonne, nouvelle feuille) nécessite un incrément.
var SCHEMA_VERSION = "5.1.0";

// ── Feuille contenant le manifeste du schéma ────────────────
// La feuille MANIFEST enregistre la version du schéma, la date
// de dernière migration et l'historique des changements.
var SCHEMA_VERSION_SHEET = "MANIFEST";

// ── Timeout du verrou de migration ──────────────────────────
// Durée maximale pendant laquelle un lock de migration est
// maintenu. Empêche deux migrations concurrentes de se
// chevaucher en cas d'exécution simultanée (déclencheurs).
var MIGRATION_LOCK_TIMEOUT_MS = 30000;  // 30 s
