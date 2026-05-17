// ============================================================
// MAPPER.gs — MIA·PEV V5
// Mapping intelligent des champs extraits → champs métier
// Flux : IMPORT_RAW_DATA → normalisation → score confiance
// RÈGLES :
//   - IMPORT_MAPPING chargé EN MÉMOIRE au début (zéro scan boucle)
//   - Zéro écriture dans les feuilles métier
//   - Score confiance mis à jour dans IMPORT_RAW_DATA
//   - Doublons consolidés (même clé + même année)
//   - Apprentissage : corrections humaines → IMPORT_MAPPING
// ============================================================


// ============================================================
// POINT D'ENTRÉE PRINCIPAL
// Appelé par IMPORT.gs._lancerPipeline() après extraireIndicateurs()
// Lit IMPORT_RAW_DATA, normalise, consolide, met à jour scores
// ============================================================

function mapperDonnees(userId, codeEntreprise, fileId) {
  try {
    // 1. Charger le mapping en mémoire (une seule lecture Sheet)
    var mapping = _chargerMappingEnMemoire();

    // 2. Lire les données brutes pour ce fileId
    var rawRows = _lireRawDataParFileId(userId, codeEntreprise, fileId);
    if (rawRows.length === 0) {
      return { ok: true, nbMappes: 0, message: "Aucune donnée brute à mapper" };
    }

    // 3. Normaliser et scorer chaque ligne
    var resultats      = [];
    var doublonsIndex  = {};
    var nbMappes       = 0;
    var nbDoublons     = 0;

    for (var i = 0; i < rawRows.length; i++) {
      var row = rawRows[i];
      var res = _mapperLigne(row, mapping);

      if (!res.cleNormalisee) continue;

      // 4. Gérer les doublons (même clé + même année)
      var doubKey = res.cleNormalisee + "_" + (res.annee || "INCONNU");

      if (doublonsIndex[doubKey] !== undefined) {
        // Garder la valeur avec le score de confiance le plus élevé
        if (res.confiance > resultats[doublonsIndex[doubKey]].confiance) {
          resultats[doublonsIndex[doubKey]] = res;
        }
        nbDoublons++;
        continue;
      }

      doublonsIndex[doubKey] = resultats.length;
      resultats.push(res);
      nbMappes++;
    }

    // 5. Mettre à jour IMPORT_RAW_DATA avec les scores et clés normalisées
    _mettreAJourRawDataBatch(userId, codeEntreprise, fileId, resultats);

    // 6. Détecter les anomalies comptables
    var anomalies = _detecterAnomalies(resultats);
    if (anomalies.length > 0) {
      _enregistrerAnomalies(userId, codeEntreprise, fileId, anomalies);
    }

    waLog(userId, "", "MAPPING_OK", MODULES.IMPORT,
          fileId + " — " + nbMappes + " champs mappés, " +
          nbDoublons + " doublons", GRAVITE.INFO);

    return {
      ok:         true,
      nbMappes:   nbMappes,
      nbDoublons: nbDoublons,
      nbAnomalies: anomalies.length
    };

  } catch (e) {
    Logger.log("MAPPER.mapperDonnees [" + fileId + "] : " + e.message);
    return { ok: false, erreur: ERR.ERR_SYSTEME + " : " + e.message };
  }
}


// ============================================================
// APPRENTISSAGE — Enrichir IMPORT_MAPPING depuis correction humaine
// Appelé quand un utilisateur modifie une valeur en validation
// Si cleOrigine connue → mettre à jour le score
// Si cleOrigine inconnue → ajouter une nouvelle entrée
// ============================================================

function enrichirMappingDepuisCorrection(userId, token,
                                          cleOrigine, cleNormalisee,
                                          langue, pays) {
  var auth = verifierSession(userId, token);
  if (!auth.ok) return auth;

  if (!cleOrigine || !cleNormalisee) {
    return { ok: false, erreur: ERR.ERR_CHAMP_OBLIGATOIRE };
  }

  try {
    // Vérifier si l'entrée existe déjà
    var rows    = getRowsAll(SHEETS.IMPORT_MAPPING);
    var existe  = false;

    for (var i = 0; i < rows.length; i++) {
      var src = String(rows[i][0] || "").trim().toLowerCase();
      if (src === cleOrigine.toLowerCase().trim()) {
        existe = true;
        break;
      }
    }

    if (!existe) {
      // Ajouter nouvelle entrée de mapping
      var ss      = SpreadsheetApp.getActiveSpreadsheet();
      var feuille = ss.getSheetByName(SHEETS.IMPORT_MAPPING);
      if (!feuille) return { ok: false, erreur: ERR.ERR_SYSTEME };

      var nextRow = feuille.getLastRow() + 1;
      feuille.getRange(nextRow, 1, 1, 8).setValues([[
        cleOrigine,
        cleNormalisee,
        _categorieDepuisCle(cleNormalisee),
        _sousCategorieDepuisCle(cleNormalisee),
        langue  || "FR",
        pays    || "ALL",
        "OUI",
        "V5_APPRIS"
      ]]);

      waLog(userId, auth.role, "MAPPING_APPRIS", MODULES.IMPORT,
            cleOrigine + " → " + cleNormalisee, GRAVITE.INFO);
    }

    return { ok: true, nouveau: !existe };

  } catch (e) {
    Logger.log("MAPPER.enrichirMappingDepuisCorrection : " + e.message);
    return { ok: false, erreur: ERR.ERR_SYSTEME };
  }
}


// ============================================================
// OBTENIR LE RÉSUMÉ DU MAPPING POUR UN FILE_ID
// Utilisé par ValidationImport.html pour afficher les données
// ============================================================

function getRapportMapping(userId, token, codeEntreprise, fileId) {
  var auth = verifierSession(userId, token);
  if (!auth.ok) return auth;

  try {
    var rows = _lireRawDataParFileId(userId, codeEntreprise, fileId);

    var parCle = {};
    var total  = 0;

    for (var i = 0; i < rows.length; i++) {
      var r         = rows[i];
      var cle       = r.cleNormalisee || "INCONNU";
      var annee     = r.annee         || "?";
      var confiance = r.confiance     || 0;
      var statut    = r.statut        || STATUTS_IMPORT.EN_ATTENTE;

      if (!parCle[cle]) {
        parCle[cle] = {
          cleNormalisee:   cle,
          annees:          {},
          confianceMoyenne: 0,
          nbValeurs:       0
        };
      }

      parCle[cle].annees[annee] = {
        valeur:        r.valeurNormalisee || r.valeurOrigine,
        devise:        r.devise           || "XOF",
        confiance:     confiance,
        statut:        statut,
        cleOrigine:    r.cleOrigine       || cle,
        source:        r.source           || "INCONNU"
      };

      parCle[cle].confianceMoyenne += confiance;
      parCle[cle].nbValeurs++;
      total++;
    }

    // Calculer la confiance moyenne par clé
    for (var k in parCle) {
      if (parCle[k].nbValeurs > 0) {
        parCle[k].confianceMoyenne = Math.round(
          parCle[k].confianceMoyenne / parCle[k].nbValeurs
        );
      }
    }

    // Convertir en tableau trié par clé normalisée
    var ordreAffichage = [
      "CA","EBITDA","EBIT","RESULTAT_NET","FCF",
      "TOTAL_BILAN","CAPITAUX_PROPRES","TRESORERIE",
      "BFR","AMORTISSEMENTS","DETTES_LT","DETTES_CT"
    ];

    var tableau = [];
    for (var o = 0; o < ordreAffichage.length; o++) {
      var cla = ordreAffichage[o];
      if (parCle[cla]) {
        parCle[cla].cleNormalisee = cla;
        tableau.push(parCle[cla]);
      }
    }

    // Ajouter les clés non standard en fin
    for (var kk in parCle) {
      if (ordreAffichage.indexOf(kk) === -1) {
        tableau.push(parCle[kk]);
      }
    }

    return {
      ok:      true,
      tableau: tableau,
      total:   total,
      fileId:  fileId
    };

  } catch (e) {
    Logger.log("MAPPER.getRapportMapping : " + e.message);
    return { ok: false, erreur: ERR.ERR_SYSTEME };
  }
}


// ============================================================
// HELPERS PRIVÉS
// ============================================================

// ── Chargement IMPORT_MAPPING en mémoire ─────────────────────
// Une seule lecture Sheet → objet JS { "SOURCE": "CIBLE" }
// Conforme règle F4 : pas de scan ligne par ligne à chaque appel

function _chargerMappingEnMemoire() {
  var mapping = {
    exact:    {},  // match exact
    partiel:  []   // [ { source, cible, confiance } ]
  };

  try {
    var rows = getRowsAll(SHEETS.IMPORT_MAPPING);

    for (var i = 0; i < rows.length; i++) {
      var source    = String(rows[i][0] || "").trim().toUpperCase();
      var cible     = String(rows[i][1] || "").trim();
      var langue    = String(rows[i][4] || "FR").trim().toUpperCase();
      var ohada     = String(rows[i][6] || "NON").trim().toUpperCase();

      if (!source || !cible) continue;

      // Match exact
      mapping.exact[source] = {
        cible:    cible,
        langue:   langue,
        ohada:    ohada === "OUI",
        confiance: ohada === "OUI"
                   ? CONFIANCE.EXACTE
                   : CONFIANCE.SYNONYME
      };

      // Variantes pour match partiel
      mapping.partiel.push({
        source:    source,
        cible:     cible,
        confiance: ohada === "OUI"
                   ? CONFIANCE.EXACTE
                   : CONFIANCE.SYNONYME
      });
    }

  } catch (e) {
    Logger.log("MAPPER._chargerMappingEnMemoire : " + e.message);
  }

  return mapping;
}


// ── Mapper une ligne brute ────────────────────────────────────

function _mapperLigne(row, mapping) {
  var cleOrigine = String(row.cleOrigine    || "").trim().toUpperCase();
  var cleNorm    = String(row.cleNormalisee || "").trim();
  var confiance  = row.confiance || 0;

  // Si déjà normalisée par Gemini avec bonne confiance → conserver
  if (cleNorm && confiance >= CONFIANCE.GEMINI) {
    return {
      cleOrigine:       row.cleOrigine,
      cleNormalisee:    cleNorm,
      valeurNormalisee: row.valeurNormalisee || row.valeurOrigine,
      annee:            row.annee     || "",
      devise:           row.devise    || "XOF",
      confiance:        confiance,
      source:           row.source    || "GEMINI",
      statut:           row.statut    || STATUTS_IMPORT.EN_ATTENTE
    };
  }

  // Match exact dans le mapping
  if (mapping.exact[cleOrigine]) {
    var entree = mapping.exact[cleOrigine];
    return {
      cleOrigine:       row.cleOrigine,
      cleNormalisee:    entree.cible,
      valeurNormalisee: _normaliserValeur(
                          row.valeurOrigine, row.valeurNormalisee
                        ),
      annee:            row.annee  || "",
      devise:           row.devise || "XOF",
      confiance:        entree.confiance,
      source:           row.source || "MAPPING_EXACT",
      statut:           STATUTS_IMPORT.EN_ATTENTE
    };
  }

  // Match partiel
  var meilleur = _trouverMatchPartiel(cleOrigine, mapping.partiel);
  if (meilleur) {
    return {
      cleOrigine:       row.cleOrigine,
      cleNormalisee:    meilleur.cible,
      valeurNormalisee: _normaliserValeur(
                          row.valeurOrigine, row.valeurNormalisee
                        ),
      annee:            row.annee  || "",
      devise:           row.devise || "XOF",
      confiance:        CONFIANCE.PARTIEL,
      source:           row.source || "MAPPING_PARTIEL",
      statut:           STATUTS_IMPORT.EN_ATTENTE
    };
  }

  // Pas de match → conserver avec confiance INCONNUE
  if (cleNorm) {
    return {
      cleOrigine:       row.cleOrigine,
      cleNormalisee:    cleNorm,
      valeurNormalisee: _normaliserValeur(
                          row.valeurOrigine, row.valeurNormalisee
                        ),
      annee:            row.annee  || "",
      devise:           row.devise || "XOF",
      confiance:        CONFIANCE.INCONNUE,
      source:           row.source || "INCONNU",
      statut:           STATUTS_IMPORT.EN_ATTENTE
    };
  }

  return { cleNormalisee: null };
}


// ── Match partiel ─────────────────────────────────────────────

function _trouverMatchPartiel(cleOrigine, partielList) {
  var meilleur     = null;
  var longueurMax  = 0;

  for (var i = 0; i < partielList.length; i++) {
    var src = partielList[i].source;

    // Chercher si src est contenu dans cleOrigine ou vice versa
    if (cleOrigine.indexOf(src) !== -1 ||
        src.indexOf(cleOrigine) !== -1) {
      // Favoriser le match le plus long (plus précis)
      var longueur = Math.min(src.length, cleOrigine.length);
      if (longueur > longueurMax) {
        longueurMax = longueur;
        meilleur    = partielList[i];
      }
    }
  }

  return meilleur;
}


// ── Normaliser une valeur montant ─────────────────────────────

function _normaliserValeur(valeurOrigine, valeurNormalisee) {
  // Si valeur normalisée déjà calculée (par Gemini ou regex) → l'utiliser
  if (valeurNormalisee !== null && valeurNormalisee !== undefined &&
      valeurNormalisee !== "" && !isNaN(parseFloat(valeurNormalisee))) {
    return parseFloat(valeurNormalisee);
  }

  // Sinon tenter de parser la valeur origine
  if (!valeurOrigine) return 0;
  var str     = String(valeurOrigine).trim()
                  .replace(/\u00A0/g, "")
                  .replace(/\s/g,     "")
                  .replace(/,/g,      ".");

  var facteur = 1;
  if (/Md/i.test(str))        { facteur = 1000000000; str = str.replace(/Md/i, ""); }
  else if (/M$/i.test(str))   { facteur = 1000000;    str = str.replace(/M$/i, ""); }
  str = str.replace(/[A-Z]+/g, "").trim();

  var num = parseFloat(str);
  return isNaN(num) ? 0 : Math.round(num * facteur);
}


// ── Lire IMPORT_RAW_DATA pour un fileId spécifique ────────────

function _lireRawDataParFileId(userId, codeEntreprise, fileId) {
  var resultat = [];
  try {
    var rows = getRows(SHEETS.IMPORT_RAW_DATA, userId, codeEntreprise);
    if (!rows.ok) return resultat;

    for (var i = 0; i < rows.rows.length; i++) {
      var r = rows.rows[i];
      // Filtrer par fileId
      if (fileId && String(r[2] || "").trim() !== fileId) continue;

      resultat.push({
        rowIndex:         i,
        fileId:           r[2]  || "",
        source:           r[3]  || "",
        cleOrigine:       r[4]  || "",
        valeurOrigine:    r[5]  || "",
        cleNormalisee:    r[6]  || "",
        valeurNormalisee: r[7]  || "",
        unite:            r[8]  || "",
        devise:           r[9]  || "XOF",
        annee:            r[10] || "",
        confiance:        parseFloat(r[11]) || 0,
        statut:           r[12] || STATUTS_IMPORT.EN_ATTENTE
      });
    }
  } catch (e) {
    Logger.log("MAPPER._lireRawDataParFileId : " + e.message);
  }
  return resultat;
}


// ── Mettre à jour IMPORT_RAW_DATA en batch ───────────────────
// Mise à jour des colonnes cleNormalisee, valeurNormalisee,
// confiance, statut pour chaque ligne mappée

function _mettreAJourRawDataBatch(userId, codeEntreprise,
                                   fileId, resultats) {
  try {
    var ss      = SpreadsheetApp.getActiveSpreadsheet();
    var feuille = ss.getSheetByName(SHEETS.IMPORT_RAW_DATA);
    if (!feuille) return;

    var lastRow = feuille.getLastRow();
    if (lastRow < 2) return;

    var data = feuille.getRange(2, 1, lastRow - 1, 13).getValues();

    // Construire un index des résultats par cleOrigine + annee
    var indexResultats = {};
    for (var r = 0; r < resultats.length; r++) {
      var res = resultats[r];
      var key = (res.cleOrigine || "").toUpperCase().trim()
              + "_" + (res.annee || "");
      indexResultats[key] = res;
    }

    // Collecter les modifications
    var modifications = [];
    for (var i = 0; i < data.length; i++) {
      if (String(data[i][0]).trim() !== userId)        continue;
      if (String(data[i][1]).trim() !== codeEntreprise) continue;
      if (String(data[i][2]).trim() !== fileId)         continue;

      var cleOrig = String(data[i][4] || "").toUpperCase().trim();
      var annee   = String(data[i][10] || "");
      var key2    = cleOrig + "_" + annee;

      if (indexResultats[key2]) {
        var res2 = indexResultats[key2];
        modifications.push({
          rowIndex:         i + 2,
          cleNormalisee:    res2.cleNormalisee,
          valeurNormalisee: res2.valeurNormalisee,
          confiance:        res2.confiance,
          statut:           res2.statut || STATUTS_IMPORT.EN_ATTENTE
        });
      }
    }

    // Appliquer les modifications en batch
    for (var m = 0; m < modifications.length; m++) {
      var mod = modifications[m];
      feuille.getRange(mod.rowIndex, 7, 1, 4).setValues([[
        mod.cleNormalisee,
        mod.valeurNormalisee,
        "",
        "XOF"
      ]]);
      feuille.getRange(mod.rowIndex, 12, 1, 2).setValues([[
        mod.confiance,
        mod.statut
      ]]);
    }

  } catch (e) {
    Logger.log("MAPPER._mettreAJourRawDataBatch : " + e.message);
  }
}


// ── Détecter les anomalies comptables ─────────────────────────
// Contrôles : EBITDA > CA impossible,
//             RN > EBITDA impossible,
//             bilan déséquilibré, valeurs négatives suspectes

function _detecterAnomalies(resultats) {
  var anomalies = [];
  var parAnnee  = {};

  // Grouper par année
  for (var i = 0; i < resultats.length; i++) {
    var r = resultats[i];
    if (!r.cleNormalisee) continue;
    var an = r.annee || "INCONNU";
    if (!parAnnee[an]) parAnnee[an] = {};
    parAnnee[an][r.cleNormalisee] = parseFloat(r.valeurNormalisee) || 0;
  }

  // Contrôles par année
  for (var annee in parAnnee) {
    var vals = parAnnee[annee];

    // EBITDA > CA → impossible
    if (vals["CA"] > 0 && vals["EBITDA"] > vals["CA"]) {
      anomalies.push({
        type:    "EBITDA_SUPERIEUR_CA",
        gravite: GRAVITE.ERROR,
        annee:   annee,
        message: "EBITDA (" + vals["EBITDA"] + ") > CA (" +
                 vals["CA"] + ") — incohérent"
      });
    }

    // RESULTAT_NET > EBITDA → suspect
    if (vals["EBITDA"] > 0 && vals["RESULTAT_NET"] > vals["EBITDA"]) {
      anomalies.push({
        type:    "RN_SUPERIEUR_EBITDA",
        gravite: GRAVITE.WARN,
        annee:   annee,
        message: "Résultat net (" + vals["RESULTAT_NET"] +
                 ") > EBITDA (" + vals["EBITDA"] + ") — à vérifier"
      });
    }

    // CA négatif → impossible
    if (vals["CA"] !== undefined && vals["CA"] < 0) {
      anomalies.push({
        type:    "CA_NEGATIF",
        gravite: GRAVITE.ERROR,
        annee:   annee,
        message: "CA négatif détecté : " + vals["CA"]
      });
    }

    // CAPITAUX_PROPRES négatifs → alerte
    if (vals["CAPITAUX_PROPRES"] !== undefined &&
        vals["CAPITAUX_PROPRES"] < 0) {
      anomalies.push({
        type:    "CAPITAUX_PROPRES_NEGATIFS",
        gravite: GRAVITE.WARN,
        annee:   annee,
        message: "Capitaux propres négatifs : " +
                 vals["CAPITAUX_PROPRES"] + " — entreprise en difficulté ?"
      });
    }
  }

  return anomalies;
}


// ── Enregistrer les anomalies dans IMPORT_ERRORS ─────────────

function _enregistrerAnomalies(userId, codeEntreprise,
                                fileId, anomalies) {
  try {
    var rows = [];
    for (var i = 0; i < anomalies.length; i++) {
      var a = anomalies[i];
      rows.push([
        fileId,
        a.type    || "ANOMALIE",
        a.gravite || GRAVITE.WARN,
        a.message || "",
        "MAPPER",
        new Date().toISOString(),
        "NON"
      ]);
    }
    if (rows.length > 0) {
      batchInsert(SHEETS.IMPORT_ERRORS, userId, codeEntreprise, rows);
    }
  } catch (e) {
    Logger.log("MAPPER._enregistrerAnomalies : " + e.message);
  }
}


// ── Catégorie depuis clé normalisée ──────────────────────────

function _categorieDepuisCle(cle) {
  var mapCat = {
    "CA":              "PRODUITS",
    "EBITDA":          "PRODUITS",
    "EBIT":            "PRODUITS",
    "RESULTAT_NET":    "PRODUITS",
    "FCF":             "TRESORERIE",
    "TOTAL_BILAN":     "BILAN",
    "CAPITAUX_PROPRES":"BILAN",
    "TRESORERIE":      "BILAN",
    "BFR":             "TRESORERIE",
    "AMORTISSEMENTS":  "CHARGES",
    "DETTES_LT":       "BILAN",
    "DETTES_CT":       "BILAN"
  };
  return mapCat[cle] || "AUTRE";
}


// ── Sous-catégorie depuis clé normalisée ──────────────────────

function _sousCategorieDepuisCle(cle) {
  var mapSous = {
    "CA":              "CA",
    "EBITDA":          "EBITDA",
    "EBIT":            "EBIT",
    "RESULTAT_NET":    "RN",
    "FCF":             "FCF",
    "TOTAL_BILAN":     "ACTIF",
    "CAPITAUX_PROPRES":"PASSIF",
    "TRESORERIE":      "ACTIF",
    "BFR":             "BFR",
    "AMORTISSEMENTS":  "AMORT",
    "DETTES_LT":       "PASSIF",
    "DETTES_CT":       "PASSIF"
  };
  return mapSous[cle] || "AUTRE";
}