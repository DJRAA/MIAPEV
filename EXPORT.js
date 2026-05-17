// ============================================================
// EXPORT.gs — MIA·PEV V5.1 — CORRIGÉ
// Génération PDF multi-sections + enregistrement Drive + LIVRABLES
//
// CORRECTIONS APPLIQUÉES V5.1 :
//   [V5.1-E1] XSS PREVENTION — Toutes les valeurs insérées dans
//             le HTML sont échappées via _safeHtml() qui utilise
//             sanitizeHtml() si disponible, sinon escapeHtml() local
//   [V5.1-E2] Fonction escapeHtml() locale ajoutée comme fallback
//             protection XSS même si sanitizeHtml n'est pas chargé
//   [V5.1-E3] Try/catch + waLogDAL dans chaque fonction publique :
//             genererRapportComplet, genererSectionPDF, getLivrables
//   [V5.1-E4] _pct() — gestion NaN/undefined : retourne "0%" si
//             la valeur n'est pas un nombre fini
//   [V5.1-E5] _m() — gestion NaN/undefined : retourne "0" si
//             la valeur n'est pas un nombre fini
//   [V5.1-E6] _badgeReco() — sanitization de l'entrée reco via
//             _safeHtml() pour prévenir l'injection HTML
//   [V5.1-E7] Toutes les lectures de données passent par DAL —
//             vérifié, aucun SpreadsheetApp direct
//
// CORRECTIONS HÉRITÉES (Sprint S12/S14) :
//   [E-001] P0 — Typo "ynthese" → "synthese"
//   [E-002] P0 — Typo "ssynthese" + token manquant → "synthese" + token
//   [S14]   P2 — _obtenirDossierDrive() → getDossierDrive("MIA_PEV_Rapports")
// ============================================================


// ============================================================
// XSS PREVENTION — Helpers de sanitization HTML
// [V5.1-E1] [V5.1-E2]
// ============================================================

// Échappement HTML local — fallback si sanitizeHtml n'existe pas
function escapeHtml(val) {
  if (val === null || val === undefined) return "";
  var str = String(val);
  return str
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

// Sanitization sécurisée — utilise sanitizeHtml() si disponible
// sinon fallback sur escapeHtml() local
function _safeHtml(val) {
  if (val === null || val === undefined) return "";
  if (typeof sanitizeHtml === 'function') {
    return sanitizeHtml(val);
  }
  return escapeHtml(val);
}


// ============================================================
// POINT D'ENTRÉE — Générer et exporter le rapport complet
// Appelé par ExportTemplate.html ou Wizard.html étape 6
// Retourne l'URL Drive du PDF généré
// ============================================================

function genererRapportComplet(userId, token, codeEntreprise) {
  var auth = verifierSession(userId, token);
  if (!auth.ok) return auth;

  // Vérifier conditions étape 6
  var conditionsEtape6 = _verifierConditionsEtape(userId, codeEntreprise, 6);
  if (!conditionsEtape6.ok) return conditionsEtape6;

  try {
    // Charger toutes les données nécessaires
    var synthese = getSyntheseComplete(userId, token, codeEntreprise);
    if (!synthese.ok) return synthese;

    // Construire le HTML du rapport
    var htmlRapport = _construireHtmlRapport(synthese, codeEntreprise);

    // Convertir en PDF via Blob
    var blob = Utilities.newBlob(htmlRapport, "text/html", "rapport_" + codeEntreprise + ".html")
                         .getAs("application/pdf");
    blob.setName("MIA_PEV_" + codeEntreprise + "_" + _dateTag() + ".pdf");

    // [S14] getDossierDrive() est définie dans ADMIN.gs — source de vérité unique
    var folder = getDossierDrive("MIA_PEV_Rapports");
    var fichier = folder.createFile(blob);
    var url = fichier.getUrl();

    // Enregistrer l'URL dans LIVRABLES via DAL
    // LIVRABLES : TYPE_LIVRABLE | URL_DRIVE | DATE_GENERATION | STATUT
    upsertRow(SHEETS.LIVRABLES, userId, codeEntreprise, [
      "RAPPORT_VALORISATION",
      url,
      new Date(),
      "GENERE"
    ]);

    waLogDAL(userId, auth.role, "EXPORT_PDF_OK", MODULES.EXPORT,
             codeEntreprise + " \u2014 " + url, GRAVITE.INFO);

    return { ok: true, url: url, nom: blob.getName() };

  } catch (e) {
    try {
      waLogDAL(userId, auth.role, "EXPORT_PDF_ERREUR", MODULES.EXPORT,
               e.message, GRAVITE.ERROR);
    } catch(logErr) {
      Logger.log("genererRapportComplet waLogDAL fallback : " + logErr.message);
    }
    return { ok: false, erreur: ERR.ERR_EXPORT_DRIVE + ": " + e.message };
  }
}


// ============================================================
// EXPORT SECTION UNIQUE
// Permet d'exporter une section isolée (ex: DCF seul)
// sections disponibles : "dcf", "wacc", "multiples", "synthese", "fiche"
// ============================================================

function genererSectionPDF(userId, token, codeEntreprise, section) {
  var auth = verifierSession(userId, token);
  if (!auth.ok) return auth;

  var sections = ["dcf", "wacc", "multiples", "synthese", "fiche"];
  // [V5.1-E1] Sanitization du paramètre section
  var safeSection = String(section || "").toLowerCase().trim();
  if (sections.indexOf(safeSection) === -1) {
    return { ok: false, erreur: "Section inconnue: " + _safeHtml(section) };
  }

  try {
    var synthese = getSyntheseComplete(userId, token, codeEntreprise);
    if (!synthese.ok) return synthese;

    var htmlSection = _construireSection(safeSection, synthese);

    var blob = Utilities.newBlob(htmlSection, "text/html")
                         .getAs("application/pdf");
    blob.setName("MIA_PEV_" + safeSection.toUpperCase() + "_" + codeEntreprise + "_" + _dateTag() + ".pdf");

    // [S14] getDossierDrive() définie dans ADMIN.gs
    var folder = getDossierDrive("MIA_PEV_Rapports");
    var fichier = folder.createFile(blob);
    var url = fichier.getUrl();

    upsertRow(SHEETS.LIVRABLES, userId, codeEntreprise, [
      "SECTION_" + safeSection.toUpperCase(),
      url,
      new Date(),
      "GENERE"
    ]);

    waLogDAL(userId, auth.role, "EXPORT_SECTION_OK", MODULES.EXPORT,
             safeSection + " " + codeEntreprise + " \u2014 " + url, GRAVITE.INFO);

    return { ok: true, url: url };

  } catch (e) {
    try {
      waLogDAL(userId, auth.role, "EXPORT_SECTION_ERREUR", MODULES.EXPORT,
               e.message, GRAVITE.ERROR);
    } catch(logErr) {
      Logger.log("genererSectionPDF waLogDAL fallback : " + logErr.message);
    }
    return { ok: false, erreur: ERR.ERR_EXPORT_DRIVE + ": " + e.message };
  }
}


// ============================================================
// LISTE DES LIVRABLES D'UNE ENTREPRISE
// ============================================================

function getLivrables(userId, token, codeEntreprise) {
  var auth = verifierSession(userId, token);
  if (!auth.ok) return auth;

  try {
    // Lecture via DAL
    var rows = getRows(SHEETS.LIVRABLES, userId, codeEntreprise);
    if (!rows.ok) return { ok: false, erreur: rows.erreur || ERR.ERR_SYSTEME, livrables: [] };

    // LIVRABLES : USER_ID(0)|CODE(1)|TYPE(2)|URL(3)|DATE(4)|STATUT(5)
    var livrables = [];
    for (var i = 0; i < rows.rows.length; i++) {
      var r = rows.rows[i];
      livrables.push({
        type:   _safeHtml(r[2] || ""),    // [V5.1-E1] XSS protection
        url:    String(r[3] || ""),       // URL — ne pas échapper (utilisée comme lien)
        date:   _safeHtml(r[4] || ""),    // [V5.1-E1] XSS protection
        statut: _safeHtml(r[5] || "")     // [V5.1-E1] XSS protection
      });
    }

    return { ok: true, livrables: livrables };

  } catch (e) {
    try {
      waLogDAL(userId, auth.role, "GET_LIVRABLES_ERREUR", MODULES.EXPORT,
               e.message, GRAVITE.ERROR);
    } catch(logErr) {
      Logger.log("getLivrables waLogDAL fallback : " + logErr.message);
    }
    return { ok: false, erreur: ERR.ERR_SYSTEME, livrables: [] };
  }
}


// ============================================================
// CONSTRUCTION HTML DU RAPPORT COMPLET
// Compatible conversion PDF Google (pas de CSS externe)
// Sections : entête + fiche + WACC + DCF + multiples + synthèse
// [V5.1-E1] Toutes les valeurs dynamiques passent par _safeHtml()
// ============================================================

function _construireHtmlRapport(synthese, codeEntreprise) {
  var sections = [
    _sectionEntete(synthese, codeEntreprise),
    _sectionFiche(synthese),
    _sectionWacc(synthese),
    _sectionDCF(synthese),
    _sectionMultiples(synthese),
    _sectionSynthese(synthese)
  ];

  return "<!DOCTYPE html><html><head><meta charset='UTF-8'>"
    + "<style>"
    + "body{font-family:Arial,sans-serif;margin:20px;color:#263238;font-size:11px;}"
    + "h1{color:#1565C0;font-size:18px;border-bottom:2px solid #1565C0;padding-bottom:6px;}"
    + "h2{color:#263238;font-size:13px;margin-top:20px;border-left:4px solid #1565C0;padding-left:8px;}"
    + "table{width:100%;border-collapse:collapse;margin:10px 0;}"
    + "th{background:#263238;color:#fff;padding:6px;text-align:left;font-size:10px;}"
    + "td{padding:5px 6px;border-bottom:1px solid #eee;font-size:10px;}"
    + "tr:nth-child(even){background:#F5F7FA;}"
    + ".badge-fav{background:#27AE60;color:#fff;padding:3px 10px;border-radius:3px;font-weight:bold;}"
    + ".badge-neut{background:#F39C12;color:#fff;padding:3px 10px;border-radius:3px;}"
    + ".badge-def{background:#E74C3C;color:#fff;padding:3px 10px;border-radius:3px;}"
    + ".fourchette{font-size:16px;font-weight:bold;color:#1565C0;text-align:center;margin:15px 0;}"
    + ".footer{margin-top:30px;font-size:9px;color:#888;border-top:1px solid #eee;padding-top:8px;}"
    + "</style></head><body>"
    + sections.join("")
    + "<div class='footer'>G\u00e9n\u00e9r\u00e9 par " + _safeHtml(SYS.NOM_APP)
    + " le " + Utilities.formatDate(new Date(), "GMT", "dd/MM/yyyy HH:mm")
    + " \u2014 Confidentiel</div>"
    + "</body></html>";
}


// ── SECTIONS INDIVIDUELLES ────────────────────────────────────

function _sectionEntete(synthese, code) {
  return "<h1>MIA\u00B7PEV \u2014 Rapport de Valorisation</h1>"
    + "<table><tr><td><b>Entreprise</b></td><td>" + _safeHtml(synthese.nomEntreprise) + "</td>"
    + "<td><b>Code</b></td><td>" + _safeHtml(code) + "</td>"
    + "<td><b>Date</b></td><td>" + Utilities.formatDate(new Date(),"GMT","dd/MM/yyyy") + "</td></tr>"
    + "<tr><td><b>Score fiabilit\u00e9</b></td><td>" + _safeHtml(synthese.scoreFiabilite) + "/100</td>"
    + "<td><b>Recommandation</b></td><td>"
    + _badgeReco(synthese.recommandation) + "</td><td></td><td></td></tr></table>";
}

function _sectionFiche(synthese) {
  return "<h2>1. Identification</h2>"
    + "<p>" + _safeHtml(synthese.commentaire || "") + "</p>";
}

function _sectionWacc(synthese) {
  var w = synthese.waccDetail || {};
  return "<h2>2. Co\u00fbt Moyen Pond\u00e9r\u00e9 du Capital (WACC)</h2>"
    + "<table><tr><th>Param\u00e8tre</th><th>Valeur</th></tr>"
    + "<tr><td>WACC</td><td><b>" + _pct(w.wacc) + "</b></td></tr>"
    + "<tr><td>Co\u00fbt des fonds propres (Ke)</td><td>" + _pct(w.ke) + "</td></tr>"
    + "<tr><td>Co\u00fbt de la dette net IS (Kd)</td><td>" + _pct(w.kd) + "</td></tr>"
    + "<tr><td>Structure : E/V</td><td>" + _pct(w.esurv) + "</td></tr>"
    + "<tr><td>Structure : D/V</td><td>" + _pct(w.dsurv) + "</td></tr>"
    + "</table>";
}

function _sectionDCF(synthese) {
  var html = "<h2>3. Valorisation DCF (5 ans)</h2>"
    + "<table><tr><th>Ann\u00e9e</th><th>CA (M XOF)</th><th>EBITDA (M XOF)</th>"
    + "<th>FCF (M XOF)</th><th>FCF Actualis\u00e9 (M XOF)</th></tr>";

  var table = synthese.dcfTable || [];
  for (var i = 0; i < table.length; i++) {
    var r = table[i];
    html += "<tr><td>" + _safeHtml(r.annee) + "</td>"
      + "<td>" + _m(r.ca) + "</td>"
      + "<td>" + _m(r.ebitda) + "</td>"
      + "<td>" + _m(r.fcf) + "</td>"
      + "<td>" + _m(r.actualise) + "</td></tr>";
  }
  html += "<tr><td colspan='4'><b>Valeur DCF totale</b></td>"
    + "<td><b>" + _m(synthese.v_dcf * 1000000) + "</b></td></tr></table>";
  return html;
}

function _sectionMultiples(synthese) {
  return "<h2>4. Valorisation par les Multiples</h2>"
    + "<table><tr><th>M\u00e9thode</th><th>Valeur (M XOF)</th></tr>"
    + "<tr><td>Multiple CA (\u00d71,5)</td><td>" + _safeHtml(synthese.v_ca) + " M</td></tr>"
    + "<tr><td>Multiple EBITDA (\u00d77,0)</td><td>" + _safeHtml(synthese.v_ebitda) + " M</td></tr>"
    + "<tr><td>Multiple P/E (\u00d712,0)</td><td>" + _safeHtml(synthese.v_pe) + " M</td></tr>"
    + "</table>";
}

function _sectionSynthese(synthese) {
  return "<h2>5. Synth\u00e8se & Fourchette de Valorisation</h2>"
    + "<div class='fourchette'>" + _safeHtml(synthese.fourchette) + "</div>"
    + "<p><b>Recommandation :</b> " + _badgeReco(synthese.recommandation) + "</p>"
    + "<p>" + _safeHtml(synthese.commentaire || "") + "</p>";
}

function _construireSection(section, synthese) {
  var fns = {
    dcf:      function() { return _sectionDCF(synthese); },
    wacc:     function() { return _sectionWacc(synthese); },
    multiples:function() { return _sectionMultiples(synthese); },
    synthese: function() { return _sectionSynthese(synthese); },
    fiche:    function() { return _sectionFiche(synthese); }
  };
  var body = fns[section] ? fns[section]() : "<p>Section inconnue</p>";
  return "<!DOCTYPE html><html><head><meta charset='UTF-8'>"
    + "<style>body{font-family:Arial,sans-serif;margin:20px;color:#263238;font-size:11px;}"
    + "h2{color:#263238;font-size:13px;border-left:4px solid #1565C0;padding-left:8px;}"
    + "table{width:100%;border-collapse:collapse;}th{background:#263238;color:#fff;padding:6px;}"
    + "td{padding:5px;border-bottom:1px solid #eee;}</style></head><body>"
    + body + "</body></html>";
}


// ── HELPERS ──────────────────────────────────────────────────

function _dateTag() {
  return Utilities.formatDate(new Date(), "GMT", "yyyyMMdd_HHmm");
}

// [V5.1-E4] Gestion NaN/undefined — retourne "0%" si valeur non finie
function _pct(v) {
  if (v === null || v === undefined || isNaN(v) || !isFinite(v)) return "0%";
  return (Math.round(v * 10000) / 100) + "%";
}

// [V5.1-E5] Gestion NaN/undefined — retourne "0" si valeur non finie
function _m(v) {
  if (v === null || v === undefined || isNaN(v) || !isFinite(v)) return "0";
  return (Math.round(v / 100000) / 10).toString();
}

// [V5.1-E6] Badge recommandation — sanitization de l'entrée
function _badgeReco(reco) {
  var safeReco = String(reco || "").trim();
  if (safeReco === "FAVORABLE")  return "<span class='badge-fav'>FAVORABLE</span>";
  if (safeReco === "D\u00c9FAVORABLE" || safeReco === "DÉFAVORABLE") {
    return "<span class='badge-def'>D\u00c9FAVORABLE</span>";
  }
  // Pour toute autre valeur, l'afficher de manière sécurisée
  if (safeReco && safeReco !== "NEUTRE") {
    return "<span class='badge-neut'>" + _safeHtml(safeReco) + "</span>";
  }
  return "<span class='badge-neut'>NEUTRE</span>";
}
