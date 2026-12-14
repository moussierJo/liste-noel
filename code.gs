function doGet(e) {
  const donnees = getToutLeFichier();
  return ContentService.createTextOutput(JSON.stringify(donnees))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  const payload = JSON.parse(e.postData.contents);
  let resultat;

  if (payload.action === "update") {
    resultat = updateCadeau(payload.ligne, payload.acheteur, payload.achete);
  } else if (payload.action === "ajouter") {
    resultat = ajouterCadeau(payload.dest, payload.article, payload.prix, payload.lieu, payload.lien, payload.desc);
  } else if (payload.action === "supprimer") {
    resultat = supprimerCadeau(payload.ligne);
  } else if (payload.action === "modifier") {
    resultat = modifierCadeau(payload.ligne, payload.dest, payload.article, payload.prix, payload.lieu, payload.lien, payload.desc);
  }

  return ContentService.createTextOutput(JSON.stringify(resultat))
    .setMimeType(ContentService.MimeType.JSON);
}

function parserContributions(str) {
  const map = {};
  if (!str) return map;
  String(str).split(",").forEach(p => {
    const m = p.trim().match(/^(.+?)\s*\(\s*([\d.,]+)\s*€?\s*\)$/);
    if (m) map[m[1].trim()] = parseFloat(m[2].replace(",", ".")) || 0;
  });
  return map;
}

function getToutLeFichier() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const fSource = ss.getSheetByName("Source");
  if (!fSource) throw new Error("L'onglet 'Source' est introuvable.");
  const data = fSource.getDataRange().getValues();
  const setDest = new Set();
  const cadeaux = [];

  for (let i = 1; i < data.length; i++) {
    const dest = String(data[i][0] || "").trim();
    const art = String(data[i][1] || "").trim();
    if (!dest && !art) continue;
    if (dest) setDest.add(dest);

    const lienBrut = String(data[i][6] || "").trim();
    const urlValide = lienBrut ? (/^https?:\/\//i.test(lienBrut) ? lienBrut : "https://" + lienBrut) : "";
    const domaine = urlValide ? urlValide.replace(/^https?:\/\//i, "").replace(/^www\./i, "").split("/")[0].split("?")[0] : "";
    const prixNum = parseFloat(String(data[i][4]).replace(",", ".")) || 0;
    const offertPar = String(data[i][3] || "").trim();
    const contribs = parserContributions(offertPar);

    cadeaux.push({
      ligneSource: i + 1,
      destinataire: dest,
      article: art,
      achete: Boolean(data[i][2]),
      offertPar: offertPar,
      estGroupe: Object.keys(contribs).length > 0,
      contribs: contribs,
      prix: data[i][4] !== "" ? data[i][4] + " €" : "",
      prixNum: prixNum,
      lieu: data[i][5] || "",
      url: urlValide,
      domaine: domaine,
      description: data[i][7] || ""
    });
  }

  let acheteurs = [];
  const regle = fSource.getRange("D2").getDataValidation();
  if (regle) {
    const type = regle.getCriteriaType();
    const args = regle.getCriteriaValues();
    if (type === SpreadsheetApp.DataValidationCriteria.VALUE_IN_LIST) acheteurs = args[0];
    else if (type === SpreadsheetApp.DataValidationCriteria.VALUE_IN_RANGE) acheteurs = args[0].getValues().flat().filter(String);
  }
  return { destinataires: Array.from(setDest), acheteurs: acheteurs, cadeaux: cadeaux };
}
function updateCadeau(ligneSource, offertPar, achete) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const fSource = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Source");
    fSource.getRange(ligneSource, 3, 1, 2).setValues([[Boolean(achete), offertPar]]);
    return getToutLeFichier();
  } finally {
    lock.releaseLock();
  }
}

function ajouterCadeau(destinataire, article, prix, lieu, lien, description) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const fSource = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Source");
    const data = fSource.getDataRange().getValues();
    let derniereLigneReelle = 1;
    for (let i = data.length - 1; i >= 1; i--) {
      if (String(data[i][0]).trim() !== "" || String(data[i][1]).trim() !== "") {
        derniereLigneReelle = i + 1;
        break;
      }
    }
    const nouvelleLigne = derniereLigneReelle + 1;
    const prixPropre = prix !== "" ? parseFloat(String(prix).replace(",", ".")) : "";

    fSource.getRange(nouvelleLigne, 1, 1, 8).setValues([[
      String(destinataire).trim(),
      String(article).trim(),
      false,
      "",
      isNaN(prixPropre) ? "" : prixPropre,
      String(lieu).trim(),
      String(lien).trim(),
      String(description).trim()
    ]]);
    fSource.getRange(nouvelleLigne, 3).insertCheckboxes();
    return getToutLeFichier();
  } finally {
    lock.releaseLock();
  }
}

function supprimerCadeau(ligneSource) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const fSource = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Source");
    fSource.deleteRow(ligneSource);
    return getToutLeFichier();
  } finally {
    lock.releaseLock();
  }
}
function modifierCadeau(ligneSource, destinataire, article, prix, lieu, lien, description) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const fSource = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Source");
    const etatActuel = fSource.getRange(ligneSource, 3, 1, 2).getValues()[0];
    if (etatActuel[0] === true || String(etatActuel[1] || "").trim() !== "") {
      throw new Error("Ce cadeau est déjà réservé ou acheté : modification impossible.");
    }

    const prixPropre = prix !== "" ? parseFloat(String(prix).replace(",", ".")) : "";

    fSource.getRange(ligneSource, 1, 1, 2).setValues([[
      String(destinataire).trim(),
      String(article).trim()
    ]]);

    fSource.getRange(ligneSource, 5, 1, 4).setValues([[
      isNaN(prixPropre) ? "" : prixPropre,
      String(lieu).trim(),
      String(lien).trim(),
      String(description).trim()
    ]]);

    return getToutLeFichier();
  } finally {
    lock.releaseLock();
  }
}
