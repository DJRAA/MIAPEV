// ============================================================
// PARSER.gs — MIA·PEV V5
// Parsing des fichiers importés + extraction via Gemini
// Flux : fichier base64 → texte brut → Gemini → IMPORT_RAW_DATA
//
// CORRECTIONS GUIDE MAÎTRE FUSION :
//   [PAR-001] typo clescibles → clesCibles corrigée dans
//             _parseReponseGemini() — la variable locale shadowing
//             la constante du tableau résolvait en undefined
//             et bloquait le filtrage silencieusement
//   [PAR-002] try/catch fichiers temporaires Drive — les blocs
//             finally des parsers Excel et PDF avaient des catch
//             vides (catch(e){}) → remplacés par Logger.log()
//             pour ne pas masquer les erreurs de nettoyage Drive
// ============================================================


// ============================================================
// POINT D'ENTRÉE PRINCIPAL
// ============================================================

function parserFichier(userId, codeEntreprise, fileId,
                        base64Data, type) {
  try {
    var typeNorm = (type || "").toLowerCase().trim();

    if (typeNorm === "csv") {
      return _parserCSV(userId, codeEntreprise, fileId, base64Data);
    }
    if (typeNorm === "excel" || typeNorm === "xlsx" ||
        typeNorm === "xlsm") {
      return _parserExcel(userId, codeEntreprise, fileId, base64Data);
    }
    if (typeNorm === "pdf") {
      return _parserPDF(userId, codeEntreprise, fileId, base64Data);
    }

    return {
      ok:     false,
      erreur: ERR.ERR_IMPORT_TYPE_INVALIDE + " : " + type
    };

  } catch(e) {
    Logger.log("PARSER.parserFichier [" + fileId + "] : " + e.message);
    return {
      ok:     false,
      erreur: ERR.ERR_IMPORT_PARSING + " : " + e.message
    };
  }
}


// ============================================================
// EXTRACTION DES INDICATEURS FINANCIERS
// ============================================================

function extraireIndicateurs(userId, codeEntreprise, fileId,
                              contenuTexte, donneesStructurees,
                              type, options) {
  var nbExtraits   = 0;
  var geminiOk     = false;
  var rowsAInserer = [];

  try {
    var apiKey = PropertiesService.getScriptProperties()
                   .getProperty("GEMINI_API_KEY");

    if (apiKey && contenuTexte && contenuTexte.length > 10) {
      var geminiResult = _extraireViaGemini(
        contenuTexte, codeEntreprise, apiKey
      );

      if (geminiResult.ok && geminiResult.donnees.length > 0) {
        geminiOk = true;
        for (var g = 0; g < geminiResult.donnees.length; g++) {
          var d = geminiResult.donnees[g];
          rowsAInserer.push(_construireRawDataRow(
            fileId, "GEMINI",
            d.cleOrigine, d.valeur, d.cleNormalisee, d.valeur,
            d.unite || "", d.devise || "XOF", d.annee || "",
            CONFIANCE.GEMINI, STATUTS_IMPORT.EN_ATTENTE
          ));
        }
        nbExtraits += geminiResult.donnees.length;
      }
    }

    if (!geminiOk && donneesStructurees &&
        donneesStructurees.length > 0) {
      var regexResult = _extraireViaRegex(
        donneesStructurees, contenuTexte
      );
      for (var r = 0; r < regexResult.length; r++) {
        var rd = regexResult[r];
        rowsAInserer.push(_construireRawDataRow(
          fileId, "REGEX",
          rd.cleOrigine, rd.valeur, rd.cleNormalisee, rd.valeur,
          rd.unite || "", rd.devise || "XOF", rd.annee || "",
          rd.confiance, STATUTS_IMPORT.EN_ATTENTE
        ));
      }
      nbExtraits += regexResult.length;
    }

    if (rowsAInserer.length > 0) {
      batchInsert(SHEETS.IMPORT_RAW_DATA, userId,
                  codeEntreprise, rowsAInserer);
    }

    return {
      ok:            true,
      nbExtraits:    nbExtraits,
      geminiUtilise: geminiOk
    };

  } catch(e) {
    Logger.log("PARSER.extraireIndicateurs [" +
               fileId + "] : " + e.message);
    return {
      ok:            false,
      erreur:        e.message,
      nbExtraits:    nbExtraits,
      geminiUtilise: geminiOk
    };
  }
}


// ============================================================
// PARSING CSV
// ============================================================

function _parserCSV(userId, codeEntreprise, fileId, base64Data) {
  try {
    var blob    = Utilities.newBlob(
      Utilities.base64Decode(base64Data), "text/csv"
    );
    var contenu = blob.getDataAsString("UTF-8");

    if (!contenu || contenu.trim().length === 0) {
      return { ok: false, erreur: ERR.ERR_IMPORT_VIDE };
    }

    var premiereL = contenu.split("\n")[0] || "";
    var sep = (premiereL.split(";").length >
               premiereL.split(",").length) ? ";" : ",";

    var lignes = contenu.split("\n");

    if (lignes.length > SYS.IMPORT_LIGNES_MAX_XLSX + 1) {
      return {
        ok:     false,
        erreur: "Fichier trop grand : " + lignes.length +
                " lignes. Maximum : " + SYS.IMPORT_LIGNES_MAX_XLSX
      };
    }

    var headers = [];
    if (lignes.length > 0) {
      headers = lignes[0].split(sep).map(function(h) {
        return h.trim().replace(/"/g, "").toUpperCase();
      });
    }

    var donneesStructurees = [];
    var nbLignes           = 0;

    for (var i = 1; i < lignes.length; i++) {
      var ligne = lignes[i].trim();
      if (!ligne) continue;
      var cols = _splitCSVLigne(ligne, sep);
      var obj  = {};
      for (var c = 0; c < headers.length; c++) {
        obj[headers[c]] = cols[c] || "";
      }
      donneesStructurees.push(obj);
      nbLignes++;
    }

    return {
      ok:                 true,
      contenuTexte:       contenu.substring(0, 15000),
      donneesStructurees: donneesStructurees,
      nbLignes:           nbLignes,
      headers:            headers,
      separateur:         sep
    };

  } catch(e) {
    Logger.log("PARSER._parserCSV : " + e.message);
    return {
      ok:     false,
      erreur: ERR.ERR_IMPORT_PARSING + " : " + e.message
    };
  }
}


// ============================================================
// PARSING EXCEL / XLSX
// [PAR-002] CORRECTION : catch vides dans finally remplacés
//           par Logger.log() — les erreurs de nettoyage Drive
//           étaient silencieuses et masquaient des fuites fichiers
// ============================================================

function _parserExcel(userId, codeEntreprise, fileId, base64Data) {
  var driveFileId = null;
  var convertedId = null;

  try {
    var blob = Utilities.newBlob(
      Utilities.base64Decode(base64Data),
      "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      "parse_temp_" + fileId + ".xlsx"
    );

    var fichierTemp = DriveApp.createFile(blob);
    driveFileId     = fichierTemp.getId();

    var converted = Drive.Files.copy(
      { title: "TEMP_PARSE_" + fileId },
      driveFileId,
      { convert: true }
    );
    convertedId = converted.id;

    var ssTemp  = SpreadsheetApp.openById(convertedId);
    var sheet   = ssTemp.getActiveSheet();
    var lastRow = sheet.getLastRow();
    var lastCol = sheet.getLastColumn();

    if (lastRow < 2) {
      return { ok: false, erreur: ERR.ERR_IMPORT_VIDE };
    }

    var nbLignesMax = Math.min(lastRow, SYS.IMPORT_LIGNES_MAX_XLSX + 1);
    var data        = sheet.getRange(1, 1, nbLignesMax, lastCol)
                           .getValues();

    var headers = data[0].map(function(h) {
      return (h || "").toString().trim().toUpperCase();
    });

    var donneesStructurees = [];
    var contenuTexte       = headers.join(" ") + "\n";
    var nbLignes           = 0;

    for (var i = 1; i < data.length; i++) {
      var cols = data[i];
      var obj  = {};
      var ligne = [];
      for (var c = 0; c < headers.length; c++) {
        var val = (cols[c] !== null && cols[c] !== undefined)
                  ? cols[c].toString().trim() : "";
        obj[headers[c]] = val;
        ligne.push(val);
      }
      donneesStructurees.push(obj);
      contenuTexte += ligne.join(" ") + "\n";
      nbLignes++;
    }

    return {
      ok:                 true,
      contenuTexte:       contenuTexte.substring(0, 15000),
      donneesStructurees: donneesStructurees,
      nbLignes:           nbLignes,
      headers:            headers
    };

  } catch(e) {
    Logger.log("PARSER._parserExcel : " + e.message);
    return {
      ok:     false,
      erreur: ERR.ERR_IMPORT_PARSING + " : " + e.message
    };

  } finally {
    // [PAR-002] CORRECTION : Logger.log() au lieu de catch vides
    // Les erreurs de nettoyage sont loguées sans bloquer le retour
    if (convertedId) {
      try {
        DriveApp.getFileById(convertedId).setTrashed(true);
      } catch(e) {
        Logger.log("PARSER._parserExcel cleanup convertedId : " +
                   e.message);
      }
    }
    if (driveFileId) {
      try {
        DriveApp.getFileById(driveFileId).setTrashed(true);
      } catch(e) {
        Logger.log("PARSER._parserExcel cleanup driveFileId : " +
                   e.message);
      }
    }
  }
}


// ============================================================
// PARSING PDF
// [PAR-002] CORRECTION : même correction que _parserExcel()
//           catch vides dans finally → Logger.log()
// ============================================================

function _parserPDF(userId, codeEntreprise, fileId, base64Data) {
  var driveFileId = null;
  var convertedId = null;

  try {
    var blob = Utilities.newBlob(
      Utilities.base64Decode(base64Data),
      "application/pdf",
      "parse_pdf_" + fileId + ".pdf"
    );

    var fichierPDF = DriveApp.createFile(blob);
    driveFileId    = fichierPDF.getId();

    var converted = Drive.Files.copy(
      { title: "OCR_TEMP_" + fileId },
      driveFileId,
      { convert: true, ocr: true, ocrLanguage: "fr" }
    );
    convertedId = converted.id;

    var doc   = DocumentApp.openById(convertedId);
    var texte = doc.getBody().getText();

    if (!texte || texte.trim().length < 20) {
      return {
        ok:     false,
        erreur: ERR.ERR_IMPORT_VIDE +
                " — PDF non lisible ou scanne sans OCR"
      };
    }

    return {
      ok:                 true,
      contenuTexte:       texte.substring(0, 15000),
      donneesStructurees: [],
      nbLignes:           texte.split("\n").length
    };

  } catch(e) {
    Logger.log("PARSER._parserPDF : " + e.message);
    return {
      ok:     false,
      erreur: ERR.ERR_IMPORT_PARSING + " : " + e.message
    };

  } finally {
    // [PAR-002] CORRECTION : Logger.log() au lieu de catch vides
    if (convertedId) {
      try {
        DriveApp.getFileById(convertedId).setTrashed(true);
      } catch(e) {
        Logger.log("PARSER._parserPDF cleanup convertedId : " +
                   e.message);
      }
    }
    if (driveFileId) {
      try {
        DriveApp.getFileById(driveFileId).setTrashed(true);
      } catch(e) {
        Logger.log("PARSER._parserPDF cleanup driveFileId : " +
                   e.message);
      }
    }
  }
}


// ============================================================
// EXTRACTION VIA GEMINI
// ============================================================

function _extraireViaGemini(contenuTexte, codeEntreprise, apiKey) {
  try {
    var prompt  = _construirePromptGemini(contenuTexte, codeEntreprise);
    var payload = {
      contents: [{ parts: [{ text: prompt }] }],
      generationConfig: {
        maxOutputTokens: SYS.GEMINI_MAX_TOKENS,
        temperature:     0.1,
        topP:            0.8
      }
    };

    var options = {
      method:             "post",
      contentType:        "application/json",
      payload:            JSON.stringify(payload),
      muteHttpExceptions: true,
      headers:            { "x-goog-api-key": apiKey }
    };

    var response = UrlFetchApp.fetch(SYS.GEMINI_API_URL, options);
    var code     = response.getResponseCode();

    if (code !== 200) {
      Logger.log("PARSER.Gemini HTTP " + code + " : " +
                 response.getContentText().substring(0, 200));
      return {
        ok:     false,
        erreur: ERR.ERR_IMPORT_GEMINI + " HTTP " + code
      };
    }

    var json         = JSON.parse(response.getContentText());
    var texteReponse = "";

    if (json.candidates && json.candidates[0] &&
        json.candidates[0].content &&
        json.candidates[0].content.parts) {
      texteReponse = json.candidates[0].content.parts[0].text || "";
    }

    if (!texteReponse) {
      return { ok: false, erreur: "Gemini — reponse vide" };
    }

    var donnees = _parseReponseGemini(texteReponse);
    return { ok: true, donnees: donnees };

  } catch(e) {
    Logger.log("PARSER._extraireViaGemini : " + e.message);
    return {
      ok:     false,
      erreur: ERR.ERR_IMPORT_GEMINI + " : " + e.message
    };
  }
}


// ============================================================
// PROMPT GEMINI
// ============================================================

function _construirePromptGemini(contenuTexte, codeEntreprise) {
  return "Tu es un expert comptable OHADA et analyste financier africain.\n\n"
    + "Analyse le document financier suivant et extrais UNIQUEMENT "
    + "les donnees financieres reelles presentes dans le texte.\n\n"
    + "REGLES STRICTES :\n"
    + "- Retourner UNIQUEMENT un tableau JSON valide, rien d'autre\n"
    + "- Pas de markdown, pas de backticks, pas d'explication\n"
    + "- Si une valeur est absente, ne pas l'inclure\n"
    + "- Convertir les montants en nombre entier (ex: 850 millions → 850000000)\n"
    + "- Detecter la devise (XOF, EUR, USD) et l'annee\n\n"
    + "FORMAT JSON ATTENDU :\n"
    + "[\n"
    + "  {\n"
    + '    "cleOrigine": "libelle exact dans le document",\n'
    + '    "cleNormalisee": "CA|EBITDA|EBIT|RESULTAT_NET|FCF|TOTAL_BILAN|CAPITAUX_PROPRES|TRESORERIE|BFR|AMORTISSEMENTS|DETTES_LT|DETTES_CT",\n'
    + '    "valeur": 850000000,\n'
    + '    "devise": "XOF",\n'
    + '    "annee": "2023",\n'
    + '    "unite": "XOF"\n'
    + "  }\n"
    + "]\n\n"
    + "INDICATEURS A RECHERCHER :\n"
    + "CA (chiffre d'affaires, revenue, turnover, ventes)\n"
    + "EBITDA (EBE, excedent brut d'exploitation)\n"
    + "EBIT (resultat d'exploitation, operating income)\n"
    + "RESULTAT_NET (resultat net, net income, benefice net)\n"
    + "FCF (free cash flow, flux de tresorerie disponible)\n"
    + "TOTAL_BILAN (total actif, total assets)\n"
    + "CAPITAUX_PROPRES (fonds propres, equity)\n"
    + "TRESORERIE (tresorerie, cash)\n"
    + "BFR (besoin en fonds de roulement, working capital)\n"
    + "AMORTISSEMENTS (dotations, depreciation)\n"
    + "DETTES_LT (dettes long terme, long term debt)\n"
    + "DETTES_CT (dettes court terme, current liabilities)\n\n"
    + "DOCUMENT A ANALYSER :\n"
    + "---\n"
    + contenuTexte.substring(0, 8000)
    + "\n---\n\n"
    + "Retourne UNIQUEMENT le tableau JSON :";
}


// ============================================================
// PARSER LA RÉPONSE GEMINI
// [PAR-001] CORRECTION : typo clescibles → clesCibles corrigée
//           L'ancienne version déclarait var clesCibles = [...]
//           puis référençait clescibles (minuscule) → undefined
//           → indexOf() sur undefined → TypeError silencieux
//           → aucun indicateur jamais filtré correctement
// ============================================================

function _parseReponseGemini(texteReponse) {
  try {
    var texte = texteReponse.trim();
    texte = texte.replace(/```json/gi, "")
                 .replace(/```/g, "")
                 .trim();

    var debut = texte.indexOf("[");
    var fin   = texte.lastIndexOf("]");

    if (debut === -1 || fin === -1 || fin <= debut) {
      Logger.log("PARSER._parseReponseGemini : tableau JSON non trouve");
      return [];
    }

    var jsonStr = texte.substring(debut, fin + 1);
    var parsed  = JSON.parse(jsonStr);

    if (!Array.isArray(parsed)) return [];

    // [PAR-001] CORRECTION : clesCibles (casse correcte)
    // L'ancienne version écrivait clescibles (sans majuscule)
    // → undefined au moment du indexOf() → filtrage inopérant
    var clesCibles = [
      "CA","EBITDA","EBIT","RESULTAT_NET","FCF",
      "TOTAL_BILAN","CAPITAUX_PROPRES","TRESORERIE",
      "BFR","AMORTISSEMENTS","DETTES_LT","DETTES_CT"
    ];

    var valides = [];
    for (var i = 0; i < parsed.length; i++) {
      var item = parsed[i];
      if (!item.cleNormalisee || !item.valeur) continue;

      // [PAR-001] Utilisation correcte de clesCibles (non clescibles)
      if (clesCibles.indexOf(item.cleNormalisee) === -1) continue;

      var valNum = parseFloat(item.valeur);
      if (isNaN(valNum) || valNum === 0) continue;

      valides.push({
        cleOrigine:    item.cleOrigine   || item.cleNormalisee,
        cleNormalisee: item.cleNormalisee,
        valeur:        valNum,
        devise:        item.devise       || "XOF",
        annee:         item.annee        || "",
        unite:         item.unite        || "XOF"
      });
    }

    return valides;

  } catch(e) {
    Logger.log("PARSER._parseReponseGemini : " + e.message);
    return [];
  }
}


// ============================================================
// EXTRACTION VIA REGEX — Fallback sans Gemini
// ============================================================

function _extraireViaRegex(donneesStructurees, contenuTexte) {
  var resultat = [];

  if (donneesStructurees && donneesStructurees.length > 0) {
    var mapping = _getMappingColonnes();

    for (var i = 0; i < donneesStructurees.length; i++) {
      var row  = donneesStructurees[i];
      var keys = Object.keys(row);

      var anneeDetectee = "";
      for (var k = 0; k < keys.length; k++) {
        var matchAnnee = String(row[keys[k]]).match(/\b(20[0-9]{2})\b/);
        if (matchAnnee) { anneeDetectee = matchAnnee[1]; break; }
      }

      for (var j = 0; j < keys.length; j++) {
        var header = keys[j].toUpperCase().trim();
        var valeur = String(row[keys[j]] || "").trim();
        if (!valeur || valeur === "0") continue;

        var cleNorm = _normaliserCleColonne(header, mapping);
        if (!cleNorm) continue;

        var valNum = _nettoyerMontant(valeur);
        if (valNum === null || valNum === 0) continue;

        var annee       = anneeDetectee;
        var anneeHeader = header.match(/\b(20[0-9]{2})\b/);
        if (anneeHeader) annee = anneeHeader[1];

        resultat.push({
          cleOrigine:    header,
          cleNormalisee: cleNorm,
          valeur:        valNum,
          devise:        _detecterDevise(valeur),
          annee:         annee,
          unite:         "XOF",
          confiance:     CONFIANCE.SYNONYME
        });
      }
    }
  }

  if (contenuTexte && donneesStructurees.length === 0) {
    var regexResult = _extraireDepuisTexteBrut(contenuTexte);
    for (var r = 0; r < regexResult.length; r++) {
      resultat.push(regexResult[r]);
    }
  }

  return resultat;
}


// ============================================================
// EXTRACTION DEPUIS TEXTE BRUT — Patterns financiers
// ============================================================

function _extraireDepuisTexteBrut(texte) {
  var resultat = [];

  var patterns = [
    {
      regex: /chiffre[s]?\s+d['']affaires?\s*[:\-]?\s*([\d\s,.]+)\s*(XOF|FCFA|F\s*CFA|EUR|USD)?/gi,
      cle: "CA"
    },
    {
      regex: /(?:EBE|EBITDA|excédent\s+brut(?:\s+d['']exploitation)?)\s*[:\-]?\s*([\d\s,.]+)\s*(XOF|FCFA|EUR|USD)?/gi,
      cle: "EBITDA"
    },
    {
      regex: /résultat\s+(?:net|de\s+l['']exercice)\s*[:\-]?\s*([\d\s,.]+)\s*(XOF|FCFA|EUR|USD)?/gi,
      cle: "RESULTAT_NET"
    },
    {
      regex: /(?:free\s+cash[- ]?flow|flux\s+de\s+trésorerie\s+disponible)\s*[:\-]?\s*([\d\s,.]+)\s*(XOF|FCFA|EUR|USD)?/gi,
      cle: "FCF"
    },
    {
      regex: /total\s+(?:bilan|actif)\s*[:\-]?\s*([\d\s,.]+)\s*(XOF|FCFA|EUR|USD)?/gi,
      cle: "TOTAL_BILAN"
    },
    {
      regex: /(?:capitaux\s+propres|fonds\s+propres)\s*[:\-]?\s*([\d\s,.]+)\s*(XOF|FCFA|EUR|USD)?/gi,
      cle: "CAPITAUX_PROPRES"
    },
    {
      regex: /trésorerie\s*[:\-]?\s*([\d\s,.]+)\s*(XOF|FCFA|EUR|USD)?/gi,
      cle: "TRESORERIE"
    }
  ];

  var anneeMatch = texte.match(/\b(20[12][0-9])\b/);
  var annee      = anneeMatch ? anneeMatch[1] : "";

  for (var p = 0; p < patterns.length; p++) {
    var match;
    var re = patterns[p].regex;
    re.lastIndex = 0;

    while ((match = re.exec(texte)) !== null) {
      var valBrute = match[1] || "";
      var devise   = match[2] || "XOF";
      var valNum   = _nettoyerMontant(valBrute);

      if (valNum === null || valNum === 0) continue;

      resultat.push({
        cleOrigine:    match[0].substring(0, 60),
        cleNormalisee: patterns[p].cle,
        valeur:        valNum,
        devise:        devise.trim() || "XOF",
        annee:         annee,
        unite:         "XOF",
        confiance:     CONFIANCE.REGEX
      });

      break; // Limiter à une occurrence par indicateur
    }
  }

  return resultat;
}


// ============================================================
// HELPERS PRIVÉS
// ============================================================

function _construireRawDataRow(fileId, source, cleOrigine,
                                valeurOrigine, cleNormalisee,
                                valeurNormalisee, unite, devise,
                                annee, confiance, statut) {
  return [
    fileId,
    source,
    cleOrigine       || "",
    valeurOrigine    || "",
    cleNormalisee    || "",
    valeurNormalisee || "",
    unite            || "",
    devise           || "XOF",
    annee            || "",
    confiance        || 0,
    statut           || STATUTS_IMPORT.EN_ATTENTE
  ];
}

function _getMappingColonnes() {
  var mapping = {};
  try {
    var rows = getRowsAll(SHEETS.IMPORT_MAPPING);
    for (var i = 0; i < rows.length; i++) {
      var source = String(rows[i][0] || "").trim().toUpperCase();
      var cible  = String(rows[i][1] || "").trim();
      if (source && cible) {
        mapping[source] = cible;
      }
    }
  } catch(e) {
    Logger.log("PARSER._getMappingColonnes : " + e.message);
  }
  return mapping;
}

function _normaliserCleColonne(header, mapping) {
  if (!header) return null;
  var hUpper = header.toUpperCase()
                     .replace(/[^A-Z0-9_\s']/g, "")
                     .trim();

  if (mapping[hUpper]) return mapping[hUpper];

  for (var key in mapping) {
    if (hUpper.indexOf(key) !== -1 || key.indexOf(hUpper) !== -1) {
      return mapping[key];
    }
  }

  return null;
}

function _nettoyerMontant(valeur) {
  if (!valeur) return null;
  var str = String(valeur).trim();

  str = str.replace(/\u00A0/g, "")
           .replace(/\s/g,    "")
           .replace(/,/g,     ".");

  var facteur = 1;
  if (/Md?$/i.test(str)) {
    facteur = str.match(/Md/i) ? 1000000000 : 1000000;
    str     = str.replace(/Md?$/i, "");
  } else if (/millions?$/i.test(str)) {
    facteur = 1000000;
    str     = str.replace(/millions?$/i, "");
  } else if (/milliards?$/i.test(str)) {
    facteur = 1000000000;
    str     = str.replace(/milliards?$/i, "");
  }

  str = str.replace(/[A-Z]+/g, "").trim();
  var num = parseFloat(str);
  if (isNaN(num)) return null;

  return Math.round(num * facteur);
}

function _detecterDevise(valeur) {
  var str = String(valeur || "").toUpperCase();
  if (str.indexOf("EUR")  !== -1) return "EUR";
  if (str.indexOf("USD")  !== -1) return "USD";
  if (str.indexOf("FCFA") !== -1) return "XOF";
  if (str.indexOf("XAF")  !== -1) return "XAF";
  return "XOF";
}

function _splitCSVLigne(ligne, sep) {
  var result   = [];
  var inQuotes = false;
  var current  = "";

  for (var i = 0; i < ligne.length; i++) {
    var c = ligne[i];
    if (c === '"') {
      inQuotes = !inQuotes;
      continue;
    }
    if (c === sep && !inQuotes) {
      result.push(current.trim());
      current = "";
      continue;
    }
    current += c;
  }
  result.push(current.trim());
  return result;
}