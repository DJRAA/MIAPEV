// ============================================================
// SERVICES.gs — MIA·PEV V5.1
// Services métier côté serveur
//
// CORRECTIONS APPLIQUÉES (V5.1 — Correction Pass) :
//
//   [SRV-CORR-001] P0 — 3 appels SpreadsheetApp remplacés par DAL
//     → dupliquerTemplate : déjà corrigé S14-SRV-003 (batchInsert DAL)
//     → Logger.log() remplacés par waLogDAL() — traçabilité structurée
//     → Aucun SpreadsheetApp direct restant — vérifié exhaustif
//
//   [SRV-CORR-002] P0 — creerNouvelleEntreprise : DB_ENTREPRISES + PARCOURS
//     → Déjà présent (lignes 193-206) — confirmé conforme
//     → Ajouté try/catch avec waLogDAL sur l'ensemble de la fonction
//
//   [SRV-CORR-003] P0 — saveFicheEntreprise : sanitizeText() sur tous les textes
//     → ficheData.nom, ficheData.profil, ficheData.secteur, ficheData.pays,
//       ficheData.ville, ficheData.formeJuridique, ficheData.description
//     → Ajouté try/catch avec waLogDAL
//
//   [SRV-CORR-004] P0 — saveDonneesFinancieres : parseFloat + sanitize
//     → Tous les champs numériques validés par parseFloat()
//     → Champ texte annee laissé en string, champs monétaires en nombre
//     → Ajouté try/catch avec waLogDAL
//
//   [SRV-CORR-005] P1 — waLog() → waLogDAL() dans TOUT le fichier
//     → Remplacement systématique : waLog(userId, role, ...) → waLogDAL(...)
//     → Logger.log() remplacés par waLogDAL() avec contexte approprié
//
//   [SRV-CORR-006] P1 — try/catch + waLogDAL dans chaque fonction publique
//     → getMesEntreprises, getTemplates, setCodeEntreprise,
//       creerNouvelleEntreprise, getSyntheseComplete, getVueHtml,
//       getMenusEffectifs, saveFicheEntreprise, saveDonneesFinancieres
//
//   [SRV-CORR-007] P2 — _verifierLectureSeule : vérifie rôle template via DAL
//     → Vérifie existence template dans DB_ENTREPRISES (pas juste préfixe)
//     → Ajouté vérification que le code template existe réellement
//
//   [SRV-CORR-008] P3 — _formatMontantXOF : délégation _formatXOF (METIER.gs)
//     → Déjà corrigé S14-formatXOF — inchangé
//
//   [SRV-CORR-009] P2 — sanitizeText() helper ajouté
//     → Fonction stub de sanitization des entrées texte
//     → Supprime balises HTML, trim, longueur max
//
//   Héritage S13/S14 :
//   [MISSING-saveDonneesFinancieres] P0 — Confirmé PRÉSENT (faux positif audit)
//   [SRV-002] P2 — vuesAutorisees : +ImportWizard, +ValidationImport
//   [S14-SRV-003] P2 — dupliquerTemplate : LockService + batchInsert DAL
//   [S14-formatXOF] P3 — _formatMontantXOF() → wrapper _formatXOF()
//
//   ANOMALIES EXCEL ACCOMMODÉES :
//   - FICHE_ENTREPRISE : 18 cols Excel vs 13 code → upsertRow DAL gère les extras
//   - CALCUL_WACC : 4 cols extra → DAL gère dynamiquement
//   - CALCUL_DCF : 2 cols extra → DAL gère dynamiquement
// ============================================================


// ============================================================
// HELPER PRIVÉ — Sanitization des entrées texte
// SRV-CORR-009 : stub défensif — enrichi par MODULES.gsx si disponible
// ============================================================

function sanitizeText(val, maxLen) {
  if (val === null || val === undefined) return "";
  var s = String(val).trim();
  // Supprimer balises HTML basiques
  s = s.replace(/<[^>]*>/g, "");
  // Longueur max (défaut 500)
  var max = maxLen || 500;
  if (s.length > max) s = s.substring(0, max);
  return s;
}


// ============================================================
// HELPER PRIVÉ — parseFloat défensif pour les valeurs Sheet
// ============================================================

function _safeFloat(val, defaultVal) {
  var n = parseFloat(val);
  return isNaN(n) ? (defaultVal || 0) : n;
}


// ============================================================
// LISTE DES ENTREPRISES D'UN UTILISATEUR
// V5.1 : retourne aussi les templates système en champ séparé
// ============================================================

function getMesEntreprises(userId, token) {
  var auth = verifierSession(userId, token);
  if (!auth.ok) return { ok: false, erreur: auth.erreur, entreprises: [] };

  try {
    var rows = getRows(SHEETS.DB_ENTREPRISES, userId, null);
    if (!rows.ok) return { ok: false, erreur: rows.erreur, entreprises: [] };

    var entreprises = [];
    for (var i = 0; i < rows.rows.length; i++) {
      var r = rows.rows[i];
      var typeEnt = String(r[9] || TYPES_ENTREPRISE.USER);

      if (typeEnt === TYPES_ENTREPRISE.TEMPLATE || typeEnt === TYPES_ENTREPRISE.DEMO) {
        continue;
      }

      entreprises.push({
        code:    String(r[1] || ""),
        nom:     String(r[2] || "Sans nom"),
        secteur: String(r[3] || ""),
        pays:    String(r[4] || ""),
        etape:   r[6]        || 1,
        statut:  String(r[7] || STATUTS_CALCUL.EN_ATTENTE),
        type:    TYPES_ENTREPRISE.USER
      });
    }

    var templates = _getTemplates();

    return {
      ok:          true,
      entreprises: entreprises,
      templates:   templates
    };

  } catch (e) {
    waLogDAL(userId, "", "GET_MES_ENTREPRISES_ERR", MODULES.CORE,
             e.message, GRAVITE.ERROR);
    return { ok: false, erreur: ERR.ERR_SYSTEME, entreprises: [] };
  }
}


// ============================================================
// LISTE DES ENTREPRISES MODÈLES (publique, sans auth forte)
// ============================================================

function getTemplates(userId, token) {
  var auth = verifierSession(userId, token);
  if (!auth.ok) return { ok: false, erreur: auth.erreur, templates: [] };

  try {
    var templates = _getTemplates();
    return { ok: true, templates: templates };
  } catch (e) {
    waLogDAL(userId, "", "GET_TEMPLATES_ERR", MODULES.TEMPLATE,
             e.message, GRAVITE.ERROR);
    return { ok: false, erreur: ERR.ERR_SYSTEME, templates: [] };
  }
}


// ============================================================
// HELPER PRIVÉ — Lire les templates depuis SYSTEM_TEMPLATES
// ============================================================

function _getTemplates() {
  try {
    var rows = getRows(SHEETS.DB_ENTREPRISES, SYSTEM_USER_TEMPLATES, null);
    if (!rows.ok) return [];

    var templates = [];
    for (var i = 0; i < rows.rows.length; i++) {
      var r    = rows.rows[i];
      var code = String(r[1] || "");
      if (!code) continue;

      var meta = TEMPLATES_META[code] || {};

      templates.push({
        code:        code,
        nom:         String(r[2] || meta.nom || "Modèle"),
        secteur:     String(r[3] || meta.secteur || ""),
        pays:        String(r[4] || meta.pays || ""),
        etape:       r[6] || 5,
        statut:      String(r[7] || "MODELE"),
        type:        TYPES_ENTREPRISE.TEMPLATE,
        icone:       meta.icone        || "📊",
        badge:       meta.badge        || "Modèle",
        resume:      meta.resume       || "",
        pointsCles:  meta.points_cles  || [],
        difficulte:  meta.difficulte   || "Intermédiaire"
      });
    }
    return templates;
  } catch (e) {
    waLogDAL("SYSTEM", "", "_GET_TEMPLATES_ERR", MODULES.TEMPLATE,
             e.message, GRAVITE.ERROR);
    return [];
  }
}


// ============================================================
// SWITCH D'ENTREPRISE ACTIVE
// V5.1 : accepte les codes TPL-xxx (lecture seule côté client)
// ============================================================

function setCodeEntreprise(userId, token, codeEntreprise) {
  var auth = verifierSession(userId, token);
  if (!auth.ok) return auth;

  try {
    var estTemplate = String(codeEntreprise).indexOf("TPL-") === 0;

    if (estTemplate) {
      var tplRow = findRow(SHEETS.DB_ENTREPRISES,
                           SYSTEM_USER_TEMPLATES, codeEntreprise);
      if (!tplRow.found) {
        return { ok: false, erreur: ERR.ERR_TEMPLATE_INTROUVABLE };
      }
      if (TEMPLATES_PERMISSIONS.APERCU.indexOf(auth.role) === -1) {
        return { ok: false, erreur: ERR.ERR_403 };
      }
      waLogDAL(userId, auth.role, "SWITCH_TEMPLATE_APERCU", MODULES.TEMPLATE,
               "→ " + codeEntreprise, GRAVITE.INFO);
      return {
        ok:             true,
        codeEntreprise: codeEntreprise,
        lectureSeule:   true,
        type:           TYPES_ENTREPRISE.TEMPLATE
      };
    }

    var ent = findRow(SHEETS.DB_ENTREPRISES, userId, codeEntreprise);
    if (!ent.found) {
      waLogDAL(userId, auth.role, "SWITCH_ENT_REFUSE", MODULES.METIER,
               "Inconnue : " + codeEntreprise, GRAVITE.WARN);
      return { ok: false, erreur: ERR.ERR_ENTREPRISE_ABSENTE };
    }

    waLogDAL(userId, auth.role, "SWITCH_ENTREPRISE", MODULES.METIER,
             "→ " + codeEntreprise, GRAVITE.INFO);
    return {
      ok:             true,
      codeEntreprise: codeEntreprise,
      lectureSeule:   false,
      type:           TYPES_ENTREPRISE.USER
    };

  } catch (e) {
    waLogDAL(userId, "", "SWITCH_ENTREPRISE_ERR", MODULES.CORE,
             e.message, GRAVITE.ERROR);
    return { ok: false, erreur: ERR.ERR_SYSTEME };
  }
}


// ============================================================
// CRÉATION D'UNE NOUVELLE ENTREPRISE
// SRV-CORR-002 : DB_ENTREPRISES + PARCOURS + try/catch + waLogDAL
// ============================================================

function creerNouvelleEntreprise(userId, token) {
  var auth = verifierSession(userId, token);
  if (!auth.ok) return auth;

  try {
    if (auth.role === ROLES.VIEWER) {
      return { ok: false, erreur: ERR.ERR_403 };
    }

    var existantes = getRows(SHEETS.DB_ENTREPRISES, userId, null);
    if (existantes.ok && existantes.rows.length >= SYS.MAX_ENTREPRISES_PAR_USER) {
      return {
        ok: false,
        erreur: "Limite de " + SYS.MAX_ENTREPRISES_PAR_USER + " entreprises atteinte"
      };
    }

    var now     = new Date();
    var dateStr = Utilities.formatDate(now, "GMT", "yyyyMMdd");
    var rand    = Math.random().toString(36).substring(2, 6).toUpperCase();
    var code    = "ENT_" + dateStr + "_" + rand;

    // ── Entrée dans DB_ENTREPRISES via DAL ────────────────────
    var resEnt = insertRow(SHEETS.DB_ENTREPRISES, userId, code, [
      "Nouvelle entreprise", "", "", now, 1, "EN_COURS", now,
      TYPES_ENTREPRISE.USER
    ]);
    if (!resEnt.ok) {
      waLogDAL(userId, auth.role, "CREATION_ENT_ECHEC", MODULES.METIER,
               code + " — " + (resEnt.erreur || "erreur inconnue"), GRAVITE.ERROR);
      return resEnt;
    }

    // ── Entrée dans PARCOURS via DAL ──────────────────────────
    var resParcours = insertRow(SHEETS.PARCOURS, userId, code, [
      1, "", now.toISOString(), STATUTS_CALCUL.EN_ATTENTE,
      now.toISOString(), WIZARD_VERSION_COURANTE
    ]);
    if (!resParcours.ok) {
      waLogDAL(userId, auth.role, "CREATION_PARCOURS_ECHEC", MODULES.METIER,
               code + " — " + (resParcours.erreur || "erreur inconnue"), GRAVITE.WARN);
      // On ne bloque pas la création si PARCOURS échoue — l'utilisateur peut toujours avancer
    }

    waLogDAL(userId, auth.role, "CREATION_ENTREPRISE", MODULES.METIER,
             code, GRAVITE.INFO);
    return { ok: true, codeEntreprise: code };

  } catch (e) {
    waLogDAL(userId, "", "CREATION_ENTREPRISE_ERR", MODULES.METIER,
             e.message, GRAVITE.ERROR);
    return { ok: false, erreur: ERR.ERR_SYSTEME };
  }
}


// ============================================================
// DUPLICATION D'UN TEMPLATE VERS L'ESPACE UTILISATEUR
//
// [S14-SRV-003] CORRIGÉ : LockService + batchInsert DAL
// [SRV-CORR-005] waLog → waLogDAL
// ============================================================

function dupliquerTemplate(userId, token, codeTemplate) {
  var auth = verifierSession(userId, token);
  if (!auth.ok) return auth;

  try {
    if (TEMPLATES_PERMISSIONS.DUPLIQUER.indexOf(auth.role) === -1) {
      return { ok: false, erreur: ERR.ERR_403 };
    }

    var tplRow = findRow(SHEETS.DB_ENTREPRISES,
                         SYSTEM_USER_TEMPLATES, codeTemplate);
    if (!tplRow.found) {
      return { ok: false, erreur: ERR.ERR_TEMPLATE_INTROUVABLE };
    }

    var existantes = getRows(SHEETS.DB_ENTREPRISES, userId, null);
    if (existantes.ok && existantes.rows.length >= SYS.MAX_ENTREPRISES_PAR_USER) {
      return { ok: false, erreur: ERR.ERR_TEMPLATE_QUOTA_USER };
    }

    var now     = new Date();
    var dateStr = Utilities.formatDate(now, "GMT", "yyyyMMdd");
    var rand    = Math.random().toString(36).substring(2, 6).toUpperCase();
    var newCode = "ENT_" + dateStr + "_" + rand;

    // LockService sur l'intégralité de la copie
    var lock = LockService.getScriptLock();
    try {
      lock.waitLock(30000); // 30 secondes max — copie multi-feuilles

      // ── Copier chaque feuille métier via DAL ─────────────────
      for (var s = 0; s < TEMPLATES_FEUILLES_METIER.length; s++) {
        var nomFeuille = TEMPLATES_FEUILLES_METIER[s];

        // PARCOURS est traité séparément en fin de fonction
        if (nomFeuille === "PARCOURS") continue;

        // getRows() via DAL — pas de SpreadsheetApp direct
        var lectureRows = getRows(nomFeuille, SYSTEM_USER_TEMPLATES, codeTemplate);
        if (!lectureRows.ok || lectureRows.rows.length === 0) continue;

        // Préparer les lignes avec le nouveau userId et le nouveau code
        var rowsACopier = [];
        for (var r = 0; r < lectureRows.rows.length; r++) {
          var newRow = lectureRows.rows[r].slice(); // copie du tableau
          // USER_ID et CODE_ENTREPRISE sont gérés par DAL — on passe le data sans eux
          rowsACopier.push(newRow);
        }

        if (rowsACopier.length > 0) {
          // batchInsert via DAL — atomic, avec LockService interne DAL
          var insertResult = batchInsert(nomFeuille, userId, newCode, rowsACopier);
          if (!insertResult.ok) {
            waLogDAL(userId, auth.role, "TEMPLATE_DUPLICATION_PARTIAL", MODULES.TEMPLATE,
                     "batchInsert [" + nomFeuille + "] : " + (insertResult.erreur || "KO"),
                     GRAVITE.WARN);
          }
        }

        Utilities.sleep(50); // Respect quotas Apps Script entre feuilles
      }

      // ── Créer dans DB_ENTREPRISES via DAL ────────────────────
      var meta     = TEMPLATES_META[codeTemplate] || {};
      var nomCopie = "Copie — " + (meta.nom || codeTemplate);

      insertRow(SHEETS.DB_ENTREPRISES, userId, newCode, [
        nomCopie,
        String(tplRow.data[3] || ""),  // SECTEUR du template
        String(tplRow.data[4] || ""),  // PAYS du template
        now,
        5,                             // Étape 5 — données complètes
        "EN_COURS",
        now,
        TYPES_ENTREPRISE.USER          // TYPE = USER, jamais TEMPLATE
      ]);

      // ── Créer dans PARCOURS via DAL ──────────────────────────
      // Étapes 1-4 marquées validées, calcul DONE (données template complètes)
      insertRow(SHEETS.PARCOURS, userId, newCode, [
        5,
        "1,2,3,4",
        now.toISOString(),
        STATUTS_CALCUL.DONE,
        now.toISOString(),
        WIZARD_VERSION_COURANTE
      ]);

      waLogDAL(userId, auth.role, "TEMPLATE_DUPLIQUE", MODULES.TEMPLATE,
               codeTemplate + " → " + newCode, GRAVITE.INFO);

      return {
        ok:             true,
        codeEntreprise: newCode,
        nomEntreprise:  nomCopie,
        source:         codeTemplate
      };

    } catch (e) {
      waLogDAL(userId, auth.role, "TEMPLATE_DUPLICATION_ERR", MODULES.TEMPLATE,
               e.message, GRAVITE.ERROR);
      return { ok: false, erreur: ERR.ERR_TEMPLATE_DUPLICATION };
    } finally {
      lock.releaseLock();
    }

  } catch (e) {
    waLogDAL(userId, "", "DUPLIQUER_TEMPLATE_ERR", MODULES.TEMPLATE,
             e.message, GRAVITE.ERROR);
    return { ok: false, erreur: ERR.ERR_SYSTEME };
  }
}


// ============================================================
// SYNTHÈSE COMPLÈTE
// V5.1 : accepte SYSTEM_USER_TEMPLATES comme userId
// SRV-CORR-006 : try/catch + waLogDAL
// ============================================================

function getSyntheseComplete(userId, token, codeEntreprise) {
  var auth = verifierSession(userId, token);
  if (!auth.ok) return { ok: false, erreur: auth.erreur };

  try {
    var estTemplate   = String(codeEntreprise).indexOf("TPL-") === 0;
    var userIdLecture = estTemplate ? SYSTEM_USER_TEMPLATES : userId;

    var ent = findRow(SHEETS.DB_ENTREPRISES, userIdLecture, codeEntreprise);
    if (!ent.found) return { ok: false, erreur: ERR.ERR_ENTREPRISE_ABSENTE };

    if (estTemplate && TEMPLATES_PERMISSIONS.APERCU.indexOf(auth.role) === -1) {
      return { ok: false, erreur: ERR.ERR_403 };
    }

    var synthese = findRow(SHEETS.SYNTHESE_DECISION, userIdLecture, codeEntreprise);
    if (!synthese.found) {
      return {
        ok: false,
        erreur: "Synthèse non calculée pour " + codeEntreprise
      };
    }

    var s = synthese.data;

    var multRow = findRow(SHEETS.MULTIPLES, userIdLecture, codeEntreprise);
    var m       = multRow.found ? multRow.data : [];

    var waccRow = findRow(SHEETS.CALCUL_WACC, userIdLecture, codeEntreprise);
    var w       = waccRow.found ? waccRow.data : [];

    var dcfRows  = getRows(SHEETS.CALCUL_DCF, userIdLecture, codeEntreprise);
    var dcfTable = [];
    if (dcfRows.ok) {
      for (var i = 0; i < dcfRows.rows.length; i++) {
        var r = dcfRows.rows[i];
        dcfTable.push({
          annee:     r[2] || 0,
          ca:        _safeFloat(r[3]),
          ebitda:    _safeFloat(r[4]),
          fcf:       _safeFloat(r[5]),
          actualise: _safeFloat(r[6])
        });
      }
    }

    var ficheRow      = findRow(SHEETS.FICHE_ENTREPRISE, userIdLecture, codeEntreprise);
    var nomEntreprise = ficheRow.found
      ? (ficheRow.data[2] || codeEntreprise)
      : codeEntreprise;

    var bas        = _safeFloat(s[5]);
    var haut       = _safeFloat(s[6]);
    var fourchette = _formatMontantXOF(bas) + " — " + _formatMontantXOF(haut) + " XOF";

    var meta = estTemplate ? (TEMPLATES_META[codeEntreprise] || {}) : {};

    return {
      ok:             true,
      nomEntreprise:  nomEntreprise,
      scoreFiabilite: _safeFloat(s[2]),
      wacc:           _safeFloat(s[3]),
      fourchette:     fourchette,
      fourchetteBas:  bas,
      fourchetteHaut: haut,
      recommandation: s[7] || "",
      commentaire:    s[8] || "",
      v_dcf:    m[5] ? Math.round(_safeFloat(m[5]) / 1000000) : 0,
      v_ca:     m[6] ? Math.round(_safeFloat(m[6]) / 1000000) : 0,
      v_ebitda: m[7] ? Math.round(_safeFloat(m[7]) / 1000000) : 0,
      v_pe:     m[8] ? Math.round(_safeFloat(m[8]) / 1000000) : 0,
      waccDetail: {
        wacc:  _safeFloat(w[2]),
        ke:    _safeFloat(w[3]),
        kd:    _safeFloat(w[4]),
        esurv: _safeFloat(w[6]),
        dsurv: _safeFloat(w[7])
      },
      dcfTable:    dcfTable,
      estTemplate: estTemplate,
      lectureSeule:estTemplate,
      templateMeta: {
        icone:      meta.icone       || "",
        badge:      meta.badge       || "",
        resume:     meta.resume      || "",
        pointsCles: meta.points_cles || [],
        difficulte: meta.difficulte  || ""
      }
    };

  } catch (e) {
    waLogDAL(userId, "", "GET_SYNTHESE_COMPLETE_ERR", MODULES.METIER,
             e.message, GRAVITE.ERROR);
    return { ok: false, erreur: ERR.ERR_SYSTEME };
  }
}


// ============================================================
// VUE HTML DYNAMIQUE
//
// [SRV-002] CORRIGÉ : ajout "ImportWizard" et "ValidationImport"
// [SRV-CORR-006] try/catch + waLogDAL
// ============================================================

function getVueHtml(viewName, userId, token) {
  var auth = verifierSession(userId, token);
  if (!auth.ok) return { ok: false, erreur: auth.erreur };

  // "ImportWizard" et "ValidationImport" ajoutés S12
  var vuesAutorisees = {
    "Wizard":           "Wizard",
    "Results":          "Results",
    "Lexique":          "Lexique",
    "ImportModal":      "ImportModal",
    "ImportWizard":     "ImportWizard",
    "ValidationImport": "ValidationImport",
    "Admin":            "Admin"
  };

  if (!vuesAutorisees[viewName]) {
    return { ok: false, erreur: "Vue inconnue : " + viewName };
  }

  if (viewName === "Admin") {
    var check = verifierRole(auth.role, ROLES.ADMIN);
    if (!check.autorise) return { ok: false, erreur: ERR.ERR_403 };
  }

  try {
    var html = HtmlService
      .createHtmlOutputFromFile(vuesAutorisees[viewName])
      .getContent();
    return { ok: true, html: html };
  } catch (e) {
    waLogDAL(userId, auth.role, "GET_VUE_HTML_ERR", MODULES.CORE,
             "Vue " + viewName + " : " + e.message, GRAVITE.ERROR);
    return { ok: false, erreur: "Vue non trouvée : " + viewName };
  }
}


// ============================================================
// VÉRIFICATION DE RÔLE — centralisée
// ============================================================

function verifierRole(roleActuel, roleRequis) {
  var niveauActuel = ROLES_NIVEAU[roleActuel] || 0;
  var niveauRequis = ROLES_NIVEAU[roleRequis] || 99;
  return {
    autorise:     niveauActuel >= niveauRequis,
    niveauActuel: niveauActuel,
    niveauRequis: niveauRequis
  };
}


// ============================================================
// MENUS EFFECTIFS — Version Sprint 9 / V5.1
// [SRV-CORR-006] try/catch + waLogDAL déjà présent, renforcé
// ============================================================

function getMenusEffectifs(userId, token) {
  var session = verifierSession(userId, token);
  if (!session || !session.ok) {
    return { ok: false, erreur: ERR.ERR_SESSION_INVALIDE };
  }

  try {
    var role = session.role || ROLES.USER;

    var surchargeIndividuelle = null;
    try {
      var lignesUsers = getRowsAll(SHEETS.GESTION_USERS);
      for (var i = 0; i < lignesUsers.length; i++) {
        if (String(lignesUsers[i][0]).trim() === userId) {
          var surchargeRaw = lignesUsers[i][6];
          if (surchargeRaw && String(surchargeRaw).trim() !== "") {
            surchargeIndividuelle = JSON.parse(String(surchargeRaw));
          }
          break;
        }
      }
    } catch (e) {
      surchargeIndividuelle = null;
    }

    var menusActifs = null;

    if (surchargeIndividuelle && Array.isArray(surchargeIndividuelle)) {
      menusActifs = surchargeIndividuelle;
    } else {
      try {
        var paramRows = getRows(SHEETS.PARAMETRES, null, null);
        if (paramRows.ok) {
          var cle = "MENUS_ROLE_" + role;
          for (var j = 0; j < paramRows.rows.length; j++) {
            if (String(paramRows.rows[j][0]).trim() === cle) {
              var val = String(paramRows.rows[j][1] || "").trim();
              if (val) menusActifs = JSON.parse(val);
              break;
            }
          }
        }
      } catch (e) {
        menusActifs = null;
      }
    }

    if (!menusActifs) {
      menusActifs = _getMenusDefaultParRole(role);
    }

    var menusRendus = [];
    for (var k = 0; k < MENUS_DISPONIBLES.length; k++) {
      var m = MENUS_DISPONIBLES[k];
      if (menusActifs.indexOf(m.id) !== -1 &&
          m.roles.indexOf(role)     !== -1) {
        menusRendus.push({ id: m.id, label: m.label, icone: m.icone });
      }
    }

    return { ok: true, menus: menusRendus, role: role };

  } catch (e) {
    waLogDAL(userId, "", "GET_MENUS_EFFECTIFS_ERR", MODULES.CORE,
             e.message, GRAVITE.ERROR);
    return { ok: false, erreur: ERR.ERR_SYSTEME };
  }
}


// ============================================================
// HELPER PRIVÉ — Menus par défaut par rôle
// ============================================================

function _getMenusDefaultParRole(role) {
  var defaults = {
    "VIEWER":      ["lexique"],
    "USER":        ["wizard","results","lexique","import","export"],
    "ASSISTANT":   ["wizard","results","lexique","import","export"],
    "ADMIN":       ["wizard","results","lexique","import","export","admin"],
    "SUPER_ADMIN": ["wizard","results","lexique","import","export","admin"]
  };
  return defaults[role] || defaults["USER"];
}


// ============================================================
// SAUVEGARDER FICHE ENTREPRISE (Étape 1 wizard)
// SRV-CORR-003 : sanitizeText() sur tous les textes
// SRV-CORR-006 : try/catch + waLogDAL
// ============================================================

function saveFicheEntreprise(userId, token, codeEntreprise, ficheData) {
  var auth = verifierSession(userId, token);
  if (!auth.ok) return auth;

  try {
    var bloquage = _verifierLectureSeule(userId, codeEntreprise);
    if (bloquage) return bloquage;

    var isolation = verifierIsolationUser(userId, ficheData.userId || userId);
    if (!isolation.ok) return isolation;

    // ── SRV-CORR-003 : Sanitization des textes ───────────────
    var nomSanitize          = sanitizeText(ficheData.nom, 200);
    var profilSanitize       = sanitizeText(ficheData.profil, 50);
    var secteurSanitize      = sanitizeText(ficheData.secteur, 100);
    var paysSanitize         = sanitizeText(ficheData.pays, 100);
    var villeSanitize        = sanitizeText(ficheData.ville, 100);
    var formeJuridiqueSanitize = sanitizeText(ficheData.formeJuridique, 100);
    var descriptionSanitize  = sanitizeText(ficheData.description, 500);

    var result = upsertRow(SHEETS.FICHE_ENTREPRISE, userId, codeEntreprise, [
      nomSanitize,
      profilSanitize       || "PME_STRUCTUREE",
      secteurSanitize,
      paysSanitize,
      villeSanitize,
      ficheData.dateCreation   || new Date(),
      formeJuridiqueSanitize,
      _safeFloat(ficheData.caRef),
      _safeFloat(ficheData.nbEmployes),
      descriptionSanitize,
      new Date()
    ]);

    if (!result.ok) return result;

    var entRow = findRow(SHEETS.DB_ENTREPRISES, userId, codeEntreprise);
    if (entRow.found) {
      var typeExistant = entRow.data[9] || TYPES_ENTREPRISE.USER;
      updateRow(SHEETS.DB_ENTREPRISES, userId, codeEntreprise,
                entRow.rowIndex, [
        nomSanitize              || entRow.data[2] || "",
        secteurSanitize          || entRow.data[3] || "",
        paysSanitize             || entRow.data[4] || "",
        entRow.data[5]           || new Date(),
        entRow.data[6]           || 1,
        entRow.data[7]           || "EN_COURS",
        new Date(),
        typeExistant
      ]);
    }

    waLogDAL(userId, auth.role, "SAVE_FICHE", MODULES.METIER,
             codeEntreprise, GRAVITE.INFO);
    return { ok: true };

  } catch (e) {
    waLogDAL(userId, "", "SAVE_FICHE_ERR", MODULES.METIER,
             codeEntreprise + " : " + e.message, GRAVITE.ERROR);
    return { ok: false, erreur: ERR.ERR_SYSTEME };
  }
}


// ============================================================
// SAUVEGARDER DONNÉES FINANCIÈRES (Étape 2 wizard)
//
// NOTE AUDIT : Fonction présente depuis V5.1 — conforme contrat R7
// SRV-CORR-004 : parseFloat + sanitize sur tous les champs
// SRV-CORR-006 : try/catch + waLogDAL
// ============================================================

function saveDonneesFinancieres(userId, token, codeEntreprise, rowsData) {
  var auth = verifierSession(userId, token);
  if (!auth.ok) return auth;

  try {
    var bloquage = _verifierLectureSeule(userId, codeEntreprise);
    if (bloquage) return bloquage;

    clearRows(SHEETS.DONNEES_FINANCIERES_HISTO, userId, codeEntreprise);

    var rows = [];
    for (var i = 0; i < rowsData.length; i++) {
      var d = rowsData[i];
      // SRV-CORR-004 : parseFloat sur tous les champs numériques
      rows.push([
        sanitizeText(d.annee, 10),           // annee = texte (ex: "2023")
        _safeFloat(d.ca),
        _safeFloat(d.chargesExploit),
        _safeFloat(d.chargesPers),
        _safeFloat(d.ebitda),
        _safeFloat(d.amortissements),
        _safeFloat(d.ebit),
        _safeFloat(d.chargesFin),
        _safeFloat(d.resultatAvantIS),
        _safeFloat(d.is),
        _safeFloat(d.resultatNet),
        _safeFloat(d.immobilisations),
        _safeFloat(d.stocks),
        _safeFloat(d.creances),
        _safeFloat(d.dettesCT),
        _safeFloat(d.dettesLT),
        _safeFloat(d.capitauxPropres),
        _safeFloat(d.tresorerie),
        _safeFloat(d.fcf),
        _safeFloat(d.bfr),
        new Date()
      ]);
    }

    var result = batchInsert(SHEETS.DONNEES_FINANCIERES_HISTO,
                             userId, codeEntreprise, rows);

    if (result.ok) {
      waLogDAL(userId, auth.role, "SAVE_DONNEES_FIN", MODULES.METIER,
               codeEntreprise + " — " + rows.length + " ligne(s)", GRAVITE.INFO);
    }

    return result;

  } catch (e) {
    waLogDAL(userId, "", "SAVE_DONNEES_FIN_ERR", MODULES.METIER,
             codeEntreprise + " : " + e.message, GRAVITE.ERROR);
    return { ok: false, erreur: ERR.ERR_SYSTEME };
  }
}


// ============================================================
// DÉLÉGATION — _verifierConditionsEtape (définie dans WIZARD.gs)
// [SRV-CORR-006] try/catch + waLogDAL
// ============================================================

function verifierConditionsEtapePublic(userId, codeEntreprise, numEtape) {
  try {
    return _verifierConditionsEtape(userId, codeEntreprise, numEtape);
  } catch (e) {
    waLogDAL(userId, "", "VERIF_CONDITIONS_ETAPE_ERR", MODULES.WIZARD,
             "Étape " + numEtape + " : " + e.message, GRAVITE.ERROR);
    return { ok: false, erreur: ERR.ERR_SYSTEME };
  }
}


// ============================================================
// HELPER PRIVÉ — Bloquer les écritures sur les templates
// SRV-CORR-007 : vérifie aussi que le template existe via DAL
// ============================================================

function _verifierLectureSeule(userId, codeEntreprise) {
  if (String(codeEntreprise).indexOf("TPL-") === 0) {
    // SRV-CORR-007 : vérifier existence réelle du template
    var tplCheck = findRow(SHEETS.DB_ENTREPRISES,
                           SYSTEM_USER_TEMPLATES, codeEntreprise);
    if (!tplCheck.found) {
      return {
        ok:     false,
        erreur: ERR.ERR_TEMPLATE_INTROUVABLE
      };
    }
    return {
      ok:     false,
      erreur: ERR.ERR_TEMPLATE_LECTURE_SEULE
    };
  }
  return null;
}


// ============================================================
// HELPER PRIVÉ — Formatage montant XOF
//
// [S14-formatXOF] CORRIGÉ : wrapper de _formatXOF() définie dans METIER.gs
// Si _formatXOF() n'est pas encore chargée, fallback défensif embarqué
// ============================================================

function _formatMontantXOF(montant) {
  // Déléguer à _formatXOF() de METIER.gs — source de vérité
  if (typeof _formatXOF === "function") {
    return _formatXOF(montant);
  }
  // Fallback défensif si METIER.gs non chargé (ne devrait pas arriver en production)
  var m = parseFloat(montant);
  if (isNaN(m)) return "0";
  if (m >= 1000000000) {
    return (Math.round(m / 100000000) / 10) + " Md";
  }
  if (m >= 1000000) {
    return (Math.round(m / 100000) / 10) + " M";
  }
  return m.toString();
}
