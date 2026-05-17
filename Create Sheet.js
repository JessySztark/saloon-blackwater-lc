function onCloseSaleSheet(name){ // Ferme le feuillet portant le nom porté en paramètre (name) (pour la fermeture d'une session d'un tableau individuel)
  const dd = SpreadsheetApp.getActive();
  var newName = name.toString().replace(" ", "-");
  const sheet = dd.getSheetByName(newName);
  dd.deleteSheet(sheet);
}

function duplicateSpreadsheet() {
  let ui = SpreadsheetApp.getUi();
  var source = SpreadsheetApp.getActiveSpreadsheet();
  var file = DriveApp.getFileById(source.getId());
  
  try{
    if(checkPassword()){
      var copy = file.makeCopy(`Saloon de Blackwater Semaine ${getNextWeekNumber()} (1902)`);
      ui.alert(`${copy.getUrl()}`)
    }
      
  }
  catch(err){
    ui.alert(`duplicateSpreadSheet : impossible de créer une copie : ${err}`)
  }
}


function onOpenSaleSheet(name) { // Ouvre le feuillet portant le nom d'un employé porté en paramètre (name) (pour l'ouverture d'une session d'un tableau individuel)
let ui = SpreadsheetApp.getUi();
  try{
    var newName = name.toString().replace(" ", "-");
    var activeSpreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    var yourNewSheet = activeSpreadsheet.getSheetByName(newName);

    if (yourNewSheet != null) {
      activeSpreadsheet.deleteSheet(yourNewSheet);
    }
    yourNewSheet = activeSpreadsheet.insertSheet();
    yourNewSheet.setName(newName);

    var sheet = SpreadsheetApp.getActive().getSheetByName(newName);

    const props = PropertiesService.getScriptProperties().getProperties();

    activeSpreadsheet.setFrozenRows(5);

    // [-----------[Tableau Ventes]-----------]

    // Dessine le tableau des ventes individuelles
    sheet.getRange(`${props.TABLEAU_VENTE_IND_TITRE_RANGE}`).merge().setValue(`${props.TABLEAU_VENTE_IND_TITRE_LIBELLE + name}`)
      .setHorizontalAlignment("center")
      .setVerticalAlignment("middle")
      .setBackground(`${props.TABLEAU_VENTE_IND_TITRE_COULEUR}`)
      .setFontColor(`${props.COULEUR_NOIRE}`)
      .setFontFamily(`${props.TABLEAU_VENTE_IND_TITRE_POLICE}`)
      .setFontWeight(`${props.POLICE_ARIAL_TYPE}`)
      .setFontSize(props.POLICE_TAILLE_GRANDE);

    sheet.getRange(`${props.TABLEAU_VENTE_IND_REVENUS_RANGE}`).merge().setValue(`${props.TABLEAU_VENTE_IND_REVENUS_LIBELLE}`)
      .setHorizontalAlignment("center")
      .setVerticalAlignment("middle")
      .setBackground(`${props.TABLEAU_VENTE_IND_REVENUS_COULEUR}`)
      .setFontColor(`${props.TABLEAU_VENTE_IND_LIGNE_5_COULEUR_TEXTE}`)
      .setFontFamily(`${props.POLICE_ARIAL}`)
      .setFontWeight(`${props.POLICE_ARIAL_TYPE}`)
      .setFontSize(props.POLICE_TAILLE_GRANDE);

    sheet.getRange(`${props.TABLEAU_VENTE_IND_TOTAL_RANGE}`).merge().setValue(`${props.TABLEAU_VENTE_IND_TOTAL_LIBELLE}`)
      .setHorizontalAlignment("right")
      .setVerticalAlignment("middle")
      .setBackground(`${props.TABLEAU_VENTE_IND_TOTAL_COULEUR}`)
      .setFontColor(`${props.TABLEAU_VENTE_IND_LIGNE_5_COULEUR_TEXTE}`)
      .setFontFamily(`${props.POLICE_ARIAL}`)
      .setFontWeight(`${props.POLICE_ARIAL_TYPE}`)
      .setFontSize(props.POLICE_TAILLE_GRANDE);

    sheet.getRange(`${props.TABLEAU_VENTE_IND_TOTAL_MONTANT_RANGE}`).setValue(`${props.TABLEAU_VENTE_IND_TOTAL_MONTANT_LIBELLE}`)
      .setHorizontalAlignment("right")
      .setVerticalAlignment("middle")
      .setBackground(`${props.TABLEAU_VENTE_IND_TOTAL_MONTANT_COULEUR}`)
      .setFontColor(`${props.TABLEAU_VENTE_IND_LIGNE_5_COULEUR_TEXTE}`)
      .setFontFamily(`${props.POLICE_ARIAL}`)
      .setFontWeight(`${props.POLICE_ARIAL_TYPE}`)
      .setFontSize(props.POLICE_TAILLE_GRANDE);

    // Ajoute les headers
    sheet.getRange(`${props.TABLEAU_VENTE_IND_SOUS_TITRE_RANGE}`).setValues([[
      `${props.TABLEAU_VENTE_IND_DATE_LIBELLE}`,
      `${props.TABLEAU_VENTE_IND_PRODUIT_LIBELLE}`,
      `${props.TABLEAU_VENTE_IND_VENDU_PAR_LIBELLE}`,
      `${props.TABLEAU_VENTE_IND_DESCRIPTION_LIBELLE}`,
      `${props.TABLEAU_VENTE_IND_CLIENT_LIBELLE}`,
      `${props.TABLEAU_VENTE_IND_REMISE_LIBELLE}`,
      `${props.TABLEAU_VENTE_IND_MONTANT_UNITAIRE_LIBELLE}`,
      `${props.TABLEAU_VENTE_IND_QUANTITE_LIBELLE}`,
      `${props.TABLEAU_VENTE_IND_MONTANT_TOTAL_LIBELLE}`
    ]]);
    sheet.getRange(`${props.TABLEAU_VENTE_IND_SOUS_TITRE_RANGE}`)
    .setHorizontalAlignment("center")
    .setVerticalAlignment("middle")
    .setFontFamily(`${props.POLICE_ARIAL}`)
    .setFontWeight(`${props.POLICE_ARIAL_TYPE}`)
    .setFontSize(props.POLICE_TAILLE_MOYENNE);

    sheet.getRange(`${props.TABLEAU_VENTE_IND_MONTANT_UNITAIRE_RANGE}:${props.TABLEAU_VENTE_IND_MONTANT_TOTAL_RANGE}`).setFontSize(props.POLICE_TAILLE_PETITE);

    sheet.setColumnWidth(1,20);
    sheet.setColumnWidth(2,121);
    sheet.setColumnWidth(3,309);
    sheet.setColumnWidth(4,221);
    sheet.setColumnWidth(5,207);
    sheet.setColumnWidth(6,173);
    sheet.setColumnWidth(7,153);
    sheet.setColumnWidth(8,100);
    sheet.setColumnWidth(9,100);
    sheet.setColumnWidth(10,100);
    sheet.setColumnWidth(11,1);
    sheet.setColumnWidth(12, 50);

    sheet.setRowHeight(1,10);
    sheet.setRowHeight(4,40);

    // sheet.getRange(`${props.RANGE_TABLEAU_VENTE_A_MERGER}`).merge();

    sheet.getRange(`${props.RANGE_TABLEAU_VENTE_A_MERGER_COLONNE_K}`).merge();

    sheet.getRange(`${props.RANGE_VENTE_ID}`).setBackground(`${props.COULEUR_BLANCHE}`).setFontColor(`${props.COULEUR_BLANCHE}`).setFontSize(props.POLICE_TAILLE_ID);

    sheet.getRange(`${props.TABLEAU_VENTE_IND_DATE_RANGE}`).setBackground(`${props.TABLEAU_VENTE_IND_DATE_COULEUR}`);
    sheet.getRange(`${props.TABLEAU_VENTE_IND_PRODUIT_RANGE}`).setBackground(`${props.TABLEAU_VENTE_IND_PRODUIT_COULEUR}`);
    sheet.getRange(`${props.TABLEAU_VENTE_IND_VENDU_PAR_RANGE}`).setBackground(`${props.TABLEAU_VENTE_IND_VENDU_PAR_COULEUR}`);
    sheet.getRange(`${props.TABLEAU_VENTE_IND_DESCRIPTION_RANGE}`).setBackground(`${props.TABLEAU_VENTE_IND_DESCRIPTION_COULEUR}`);
    sheet.getRange(`${props.TABLEAU_VENTE_IND_CLIENT_RANGE}`).setBackground(`${props.TABLEAU_VENTE_IND_CLIENT_COULEUR}`);
    sheet.getRange(`${props.TABLEAU_VENTE_IND_REMISE_RANGE}`).setBackground(`${props.TABLEAU_VENTE_IND_REMISE_COULEUR}`);
    sheet.getRange(`${props.TABLEAU_VENTE_IND_MONTANT_UNITAIRE_RANGE}`).setBackground(`${props.TABLEAU_VENTE_IND_MONTANT_UNITAIRE_COULEUR}`);
    sheet.getRange(`${props.TABLEAU_VENTE_IND_QUANTITE_RANGE}`).setBackground(`${props.TABLEAU_VENTE_IND_QUANTITE_COULEUR}`);
    sheet.getRange(`${props.TABLEAU_VENTE_IND_MONTANT_TOTAL_RANGE}`).setBackground(`${props.TABLEAU_VENTE_IND_MONTANT_TOTAL_COULEUR}`);

    sheet.getRange(`${props.TABLEAU_VENTE_IND_SOUS_TITRE_COULEUR_BLANCHES_RANGE}`).setFontColor(`${props.TABLEAU_VENTE_IND_LIGNE_5_COULEUR_TEXTE}`);
    sheet.getRange(`${props.TABLEAU_VENTE_IND_SOUS_TITRE_COULEUR_NOIRES_RANGE}`).setFontColor(`${props.COULEUR_NOIRE}`);

    // Défini le centrage des textes au milieu + en font Arial + bold pour tout le tableau

    sheet.getRange(`${props.RANGE_VENTE_TABLEAU_SANS_ID}`)
    .setHorizontalAlignment("center")
    .setVerticalAlignment("middle")
    .setFontSize(props.POLICE_TAILLE_MOYENNE)
    .setFontFamily(`${props.POLICE_ARIAL}`)
    .setFontWeight(`${props.POLICE_ARIAL_TYPE}`);

    // Ajoute le format des $ sur les colonnes correspondantes

    sheet.getRange(`${props.RANGE_VENTE_TABLEAU_MONTANT_UNITAIRE}`).setNumberFormat(`${props.FORMAT_DOLLARS}`);
    sheet.getRange(`${props.RANGE_VENTE_TABLEAU_MONTANT_TOTAL}`).setNumberFormat(`${props.FORMAT_DOLLARS}`);

    sheet.getRange(`${props.TABLEAU_VENTE_IND_MONTANT_GLOBAL_RANGE}`)
    .setNumberFormat(`${props.FORMAT_DOLLARS}`)
    .setHorizontalAlignment("center")
    .setVerticalAlignment("middle");

    // Bordures (parameters : top, left, bottom, right, vertical, horizontal, color, style)
    sheet.getRange("B2:J3").setBorder(true, true, true, true, null, null, `${props.COULEUR_NOIRE}`, SpreadsheetApp.BorderStyle.SOLID_THICK);

    sheet.getRange("B4:J106").setBorder(null, null, null, null, true, true, `${props.COULEUR_NOIRE}`, SpreadsheetApp.BorderStyle.SOLID);
     
    sheet.getRange("C5:I106").setBorder(false, false, false, false, true, true, `${props.COULEUR_NOIRE}`, SpreadsheetApp.BorderStyle.SOLID);
    sheet.getRange("B4:G106").setBorder(true, false, null, null, null, null, `${props.COULEUR_NOIRE}`, SpreadsheetApp.BorderStyle.SOLID_THICK);
    sheet.getRange("B5:B106").setBorder(null, true, true, true, null, null, `${props.COULEUR_NOIRE}`, SpreadsheetApp.BorderStyle.SOLID_THICK);
    sheet.getRange("C5:C106").setBorder(null, true, true, true, null, null, `${props.COULEUR_NOIRE}`, SpreadsheetApp.BorderStyle.SOLID_THICK);
    sheet.getRange("D5:D106").setBorder(null, true, true, true, null, null, `${props.COULEUR_NOIRE}`, SpreadsheetApp.BorderStyle.SOLID_THICK);
    sheet.getRange("J4:J106").setBorder(null, true, true, true, null, null, `${props.COULEUR_NOIRE}`, SpreadsheetApp.BorderStyle.SOLID_THICK);
    sheet.getRange("H5:J106").setBorder(null, true, true, true, null, null, `${props.COULEUR_NOIRE}`, SpreadsheetApp.BorderStyle.SOLID_THICK);
    
    
    sheet.getRange("B6:J106").setBorder(true, true, true, true, null, null, `${props.COULEUR_NOIRE}`, SpreadsheetApp.BorderStyle.SOLID_THICK);
    sheet.getRange("B4:J4").setBorder(true, false, null, null, null, null, `${props.COULEUR_NOIRE}`, SpreadsheetApp.BorderStyle.SOLID_THICK);
    sheet.getRange("B4:G106").setBorder(true, true, true, true, null, null, `${props.COULEUR_NOIRE}`, SpreadsheetApp.BorderStyle.SOLID_THICK);
    sheet.getRange("H4:J106").setBorder(true, true, true, true, null, null, `${props.COULEUR_NOIRE}`, SpreadsheetApp.BorderStyle.SOLID_THICK);
    sheet.getRange("C5:D106").setBorder(null, null, true, true, null, null, `${props.COULEUR_NOIRE}`, SpreadsheetApp.BorderStyle.SOLID_THICK);


    // Ajout des règles de validation des données
    const dataSheet = activeSpreadsheet.getSheetByName(props.NOM_FEUILLET_DATA);

    const productsVenteRange = sheet.getRange(props.RANGE_TABLEAU_VENTE_COLONNE_PRODUIT);
    const productsVenteRule = SpreadsheetApp.newDataValidation().requireValueInRange(dataSheet.getRange(props.RANGE_DATA_PRODUIT_NOM)).build();
    productsVenteRange.setDataValidation(productsVenteRule);

    const registreSheet = activeSpreadsheet.getSheetByName(props.NOM_FEUILLET_REGISTRE);
    const resourcesData = registreSheet.getRange(props.RANGE_REGISTRE_NOM);

    const registreVenteRange = sheet.getRange(props.RANGE_TABLEAU_VENTE_COLONNE_NOM);
    const registreVenteRule = SpreadsheetApp.newDataValidation().requireValueInRange(resourcesData).build();
    registreVenteRange.setDataValidation(registreVenteRule);

    const remiseData = [`${props.TABLEAU_VENTE_NOM_PARTENARIAT}`];
    const remiseVenteRange = sheet.getRange(props.RANGE_TABLEAU_VENTE_COLONNE_REMISE);
    const remiseVenteRule = SpreadsheetApp.newDataValidation().requireValueInList(remiseData).build();
    remiseVenteRange.setDataValidation(remiseVenteRule);

    sheet
    .getRange(props.RANGE_VENTE_TABLEAU_MONTANT_TOTAL)
    .setFormulaR1C1(`=IF(RC[-3]="${props.TABLEAU_VENTE_NOM_PARTENARIAT}", RC[-2]*RC[-1]*${Number(props.TABLEAU_VENTE_MONTANT_PARTENARIAT)}, RC[-2]*RC[-1])`);

    sheet.getRange(`${props.TABLEAU_VENTE_IND_TOTAL_MONTANT_RANGE}`).setFormula(`=SUM(${props.RANGE_VENTE_TABLEAU_MONTANT_TOTAL})`);

    sheet
    .getRange(props.RANGE_VENTE_TABLEAU_MONTANT_UNITAIRE)
    .setFormula(`=IFERROR(VLOOKUP(RC[-5];DATA!${props.RANGE_DATA_PRODUIT};2;FALSE);0)`);


    // [-----------[Tableau Sorties]-----------]

    // Dessine le tableau des sorties individuelles
    sheet.getRange(`${props.TABLEAU_SORTIE_IND_TITRE_RANGE}`).merge().setValue(`${props.TABLEAU_SORTIE_IND_TITRE_LIBELLE + name}`)
      .setHorizontalAlignment("center")
      .setVerticalAlignment("middle")
      .setBackground(`${props.TABLEAU_VENTE_IND_TITRE_COULEUR}`)
      .setFontColor(`${props.COULEUR_NOIRE}`)
      .setFontFamily(`${props.TABLEAU_VENTE_IND_TITRE_POLICE}`)
      .setFontWeight(`${props.POLICE_ARIAL_TYPE}`)
      .setFontSize(props.POLICE_TAILLE_GRANDE);

    sheet.getRange(`${props.TABLEAU_SORTIE_IND_SOUS_TITRE_MONTANT_DEDUCTIBLE_RANGE}`).merge().setValue(`${props.TABLEAU_SORTIE_IND_SOUS_TITRE_MONTANT_DEDUCTIBLE_LIBELLE}`)
      .setHorizontalAlignment("center")
      .setVerticalAlignment("middle")
      .setBackground(`${props.TABLEAU_VENTE_IND_REVENUS_COULEUR}`)
      .setFontColor(`${props.TABLEAU_VENTE_IND_LIGNE_5_COULEUR_TEXTE}`)
      .setFontFamily(`${props.POLICE_ARIAL}`)
      .setFontWeight(`${props.POLICE_ARIAL_TYPE}`)
      .setFontSize(props.POLICE_TAILLE_MOYENNE);

    sheet.getRange(`${props.TABLEAU_SORTIE_IND_SOUS_TITRE_TOTAL_RANGE}`).merge().setValue(`${props.TABLEAU_VENTE_IND_TOTAL_LIBELLE}`)
      .setHorizontalAlignment("right")
      .setVerticalAlignment("middle")
      .setBackground(`${props.TABLEAU_VENTE_IND_TOTAL_COULEUR}`)
      .setFontColor(`${props.TABLEAU_VENTE_IND_LIGNE_5_COULEUR_TEXTE}`)
      .setFontFamily(`${props.POLICE_ARIAL}`)
      .setFontWeight(`${props.POLICE_ARIAL_TYPE}`)
      .setFontSize(props.POLICE_TAILLE_GRANDE);

    sheet.getRange(Number.parseInt(props.TABLEAU_SORTIE_IND_LIGNE_SOUS_TITRES), Number.parseInt(props.TABLEAU_SORTIE_IND_COLONNE_MONTANT_TOTAL)).setValue(`${props.TABLEAU_VENTE_IND_TOTAL_MONTANT_LIBELLE}`)
      .setHorizontalAlignment("right")
      .setVerticalAlignment("middle")
      .setBackground(`${props.TABLEAU_VENTE_IND_TOTAL_MONTANT_COULEUR}`)
      .setFontColor(`${props.TABLEAU_VENTE_IND_LIGNE_5_COULEUR_TEXTE}`)
      .setFontFamily(`${props.POLICE_ARIAL}`)
      .setFontWeight(`${props.POLICE_ARIAL_TYPE}`)
      .setFontSize(props.POLICE_TAILLE_GRANDE);

    // Ajoute les headers
    sheet.getRange(`${props.TABLEAU_SORTIE_IND_LIGNE_SOUS_SOUS_TITRES_RANGE}`).setValues([[
      `${props.TABLEAU_VENTE_IND_DATE_LIBELLE}`,
      `${props.TABLEAU_VENTE_IND_PRODUIT_LIBELLE}`,
      `${props.TABLEAU_SORTIE_IND_SORTIE_PAR_LIBELLE}`,
      `${props.TABLEAU_VENTE_IND_DESCRIPTION_LIBELLE}`,
      `${props.TABLEAU_VENTE_IND_MONTANT_UNITAIRE_LIBELLE}`,
      `${props.TABLEAU_VENTE_IND_QUANTITE_LIBELLE}`,
      `${props.TABLEAU_VENTE_IND_MONTANT_TOTAL_LIBELLE}`
    ]]);
    sheet.getRange(`${props.TABLEAU_SORTIE_IND_LIGNE_SOUS_SOUS_TITRES_RANGE}`)
    .setHorizontalAlignment("center")
    .setVerticalAlignment("middle")
    .setFontFamily(`${props.POLICE_ARIAL}`)
    .setFontWeight(`${props.POLICE_ARIAL_TYPE}`)
    .setFontSize(props.POLICE_TAILLE_MOYENNE);

    sheet.getRange(
      Number.parseInt(props.TABLEAU_SORTIE_IND_LIGNE_SOUS_SOUS_TITRES),
      Number.parseInt(props.TABLEAU_SORTIE_IND_COLONNE_MONTANT_UNITAIRE),
      1,
      Number.parseInt(props.TABLEAU_SORTIE_IND_COLONNE_MONTANT_TOTAL - props.TABLEAU_SORTIE_IND_COLONNE_MONTANT_UNITAIRE+1))
      .setFontSize(props.POLICE_TAILLE_PETITE);

    sheet.setColumnWidth(13,131);
    sheet.setColumnWidth(14,300);
    sheet.setColumnWidth(15,218);
    sheet.setColumnWidth(16,250);
    sheet.setColumnWidth(17,100);
    sheet.setColumnWidth(18,100);
    sheet.setColumnWidth(19,97);
    sheet.setColumnWidth(20,1);
    sheet.setColumnWidth(21, 50);

    
    // Ajoute les couleurs des headers
    sheet.getRange(`${props.RANGE_TABLEAU_BORDURE_GRISE_GAUCHE}`).setBackground(`${props.COULEUR_GRISE}`);
    sheet.getRange(`${props.RANGE_TABLEAU_BORDURE_GRISE_HAUT}`).setBackground(`${props.COULEUR_GRISE}`);
    sheet.getRange(`${props.RANGE_TABLEAU_BORDURE_GRISE_DROITE}`).setBackground(`${props.COULEUR_GRISE}`);
    sheet.getRange(`${props.RANGE_TABLEAU_BORDURE_GRISE_BAS}`).setBackground(`${props.COULEUR_GRISE}`);

    sheet.getRange(`${props.RANGE_TABLEAU_SORTIE_A_MERGER_COLONNE_T}`).merge();

    sheet.getRange(`${props.RANGE_SORTIE_TALEAU_ID}`).setBackground(`${props.COULEUR_BLANCHE}`).setFontColor(`${props.COULEUR_BLANCHE}`).setFontSize(props.POLICE_TAILLE_ID);

    sheet.getRange(Number.parseInt(props.TABLEAU_SORTIE_IND_LIGNE_SOUS_SOUS_TITRES),Number.parseInt(props.TABLEAU_SORTIE_IND_COLONNE_DATE)).setBackground(`${props.TABLEAU_VENTE_IND_DATE_COULEUR}`);
    sheet.getRange(Number.parseInt(props.TABLEAU_SORTIE_IND_LIGNE_SOUS_SOUS_TITRES),Number.parseInt(props.TABLEAU_SORTIE_IND_COLONNE_PRODUIT)).setBackground(`${props.TABLEAU_VENTE_IND_PRODUIT_COULEUR}`);
    sheet.getRange(Number.parseInt(props.TABLEAU_SORTIE_IND_LIGNE_SOUS_SOUS_TITRES),Number.parseInt(props.TABLEAU_SORTIE_IND_COLONNE_SORTIE_PAR)).setBackground(`${props.TABLEAU_VENTE_IND_VENDU_PAR_COULEUR}`);
    sheet.getRange(Number.parseInt(props.TABLEAU_SORTIE_IND_LIGNE_SOUS_SOUS_TITRES),Number.parseInt(props.TABLEAU_SORTIE_IND_COLONNE_DESCRIPTION)).setBackground(`${props.TABLEAU_VENTE_IND_DESCRIPTION_COULEUR}`);
    sheet.getRange(Number.parseInt(props.TABLEAU_SORTIE_IND_LIGNE_SOUS_SOUS_TITRES),Number.parseInt(props.TABLEAU_SORTIE_IND_COLONNE_MONTANT_UNITAIRE)).setBackground(`${props.TABLEAU_VENTE_IND_MONTANT_UNITAIRE_COULEUR}`);
    sheet.getRange(Number.parseInt(props.TABLEAU_SORTIE_IND_LIGNE_SOUS_SOUS_TITRES),Number.parseInt(props.TABLEAU_SORTIE_IND_COLONNE_QUANTITE)).setBackground(`${props.TABLEAU_VENTE_IND_QUANTITE_COULEUR}`);
    sheet.getRange(Number.parseInt(props.TABLEAU_SORTIE_IND_LIGNE_SOUS_SOUS_TITRES),Number.parseInt(props.TABLEAU_SORTIE_IND_COLONNE_MONTANT_TOTAL)).setBackground(`${props.TABLEAU_VENTE_IND_MONTANT_TOTAL_COULEUR}`);
    sheet.getRange(`${props.TABLEAU_SORTIE_IND_SOUS_TITRE_COULEUR_BLANCHES_RANGE}`).setFontColor(`${props.TABLEAU_VENTE_IND_LIGNE_5_COULEUR_TEXTE}`);
    sheet.getRange(`${props.TABLEAU_SORTIE_IND_SOUS_TITRE_COULEUR_NOIRES_RANGE}`).setFontColor(`${props.COULEUR_NOIRE}`);

    // Défini le centrage des textes au milieu + en font Arial + bold pour tout le tableau

    sheet.getRange(`${props.RANGE_SORTIE_TABLEAU_SANS_ID}`)
    .setHorizontalAlignment("center")
    .setVerticalAlignment("middle")
    .setFontSize(props.POLICE_TAILLE_MOYENNE)
    .setFontFamily(`${props.POLICE_ARIAL}`)
    .setFontWeight(`${props.POLICE_ARIAL_TYPE}`);

    // Bordures (parameters : top, left, bottom, right, vertical, horizontal, color, style)
    sheet.getRange("M2:S3").setBorder(true, true, true, true, null, null, `${props.COULEUR_NOIRE}`, SpreadsheetApp.BorderStyle.SOLID_THICK);

    sheet.getRange("M4:S26").setBorder(null, null, null, null, true, true, `${props.COULEUR_NOIRE}`, SpreadsheetApp.BorderStyle.SOLID);
     
    sheet.getRange("M4:S26").setBorder(false, false, false, false, true, true, `${props.COULEUR_NOIRE}`, SpreadsheetApp.BorderStyle.SOLID);
    sheet.getRange("M4:P26").setBorder(true, false, null, null, null, null, `${props.COULEUR_NOIRE}`, SpreadsheetApp.BorderStyle.SOLID_THICK);
    sheet.getRange("M5:M26").setBorder(null, true, true, true, null, null, `${props.COULEUR_NOIRE}`, SpreadsheetApp.BorderStyle.SOLID_THICK);
    sheet.getRange("N5:N26").setBorder(null, true, true, true, null, null, `${props.COULEUR_NOIRE}`, SpreadsheetApp.BorderStyle.SOLID_THICK);
    sheet.getRange("O5:O26").setBorder(null, true, true, true, null, null, `${props.COULEUR_NOIRE}`, SpreadsheetApp.BorderStyle.SOLID_THICK);
    sheet.getRange("S4:S26").setBorder(null, true, true, true, null, null, `${props.COULEUR_NOIRE}`, SpreadsheetApp.BorderStyle.SOLID_THICK);
    sheet.getRange("Q5:S26").setBorder(null, true, true, true, null, null, `${props.COULEUR_NOIRE}`, SpreadsheetApp.BorderStyle.SOLID_THICK);
    
    sheet.getRange("M4:S4").setBorder(true, false, null, null, null, null, `${props.COULEUR_NOIRE}`, SpreadsheetApp.BorderStyle.SOLID_THICK);
    sheet.getRange("M4:P26").setBorder(true, true, true, true, null, null, `${props.COULEUR_NOIRE}`, SpreadsheetApp.BorderStyle.SOLID_THICK);
    sheet.getRange("Q4:S26").setBorder(true, true, true, true, null, null, `${props.COULEUR_NOIRE}`, SpreadsheetApp.BorderStyle.SOLID_THICK);

    // Ajout des règles de validation des données

    const productsSortieRange = sheet.getRange(props.RANGE_TABLEAU_SORTIE_COLONNE_PRODUIT);
    const productsSortieRule = SpreadsheetApp.newDataValidation().requireValueInRange(dataSheet.getRange(props.RANGE_DATA_PRODUIT_NOM)).build();
    productsSortieRange.setDataValidation(productsSortieRule);

    const registreSortieRange = sheet.getRange(props.RANGE_TABLEAU_SORTIE_COLONNE_NOM);
    const registreSortieRule = SpreadsheetApp.newDataValidation().requireValueInRange(resourcesData).build();
    registreSortieRange.setDataValidation(registreSortieRule);

    sheet.getRange(props.RANGE_SORTIE_TABLEAU_MONTANT_TOTAL).setFormulaR1C1("=RC[-2]*RC[-1]");

    sheet
    .getRange(props.RANGE_TABLEAU_SORTIE_COLONNE_MONTANT_UNITAIRE)
    .setFormula(`=IFERROR(VLOOKUP(RC[-3];DATA!${props.RANGE_DATA_PRODUIT};2;FALSE);0)`);

    sheet.getRange(`${props.TABLEAU_SORTIE_IND_TOTAL_MONTANT_RANGE}`).setFormula(`=SUM(${props.RANGE_SORTIE_TABLEAU_MONTANT_TOTAL})`);

    // Ajoute le format des $ sur les colonnes correspondantes

    sheet.getRange(`${props.RANGE_SORTIE_TABLEAU_MONTANT_UNITAIRE}`).setNumberFormat(`${props.FORMAT_DOLLARS}`);
    sheet.getRange(`${props.RANGE_SORTIE_TABLEAU_MONTANT_TOTAL}`).setNumberFormat(`${props.FORMAT_DOLLARS}`);

    sheet.getRange(`${props.RANGE_SORTIE_TABLEAU_MONTANT_TOTAL}`)
    .setNumberFormat(`${props.FORMAT_DOLLARS}`)
    .setHorizontalAlignment("center")
    .setVerticalAlignment("middle");


    // [-----------[Tableau Commandes]-----------]

    sheet.getRange(`${props.COMMANDES_IND_LIGNE_TITRE_RANGE}`).merge().setValue(`${props.NOM_FEUILLET_COMMANDES + " " + name}`)
      .setHorizontalAlignment("center")
      .setVerticalAlignment("middle")
      .setBackground(`${props.TABLEAU_VENTE_IND_TITRE_COULEUR}`)
      .setFontColor(`${props.COULEUR_NOIRE}`)
      .setFontFamily(`${props.TABLEAU_VENTE_IND_TITRE_POLICE}`)
      .setFontWeight(`${props.POLICE_ARIAL_TYPE}`)
      .setFontSize(props.POLICE_TAILLE_GRANDE);

    sheet.getRange(Number.parseInt(props.COMMANDES_IND_LIGNE_SOUS_TITRE), Number.parseInt(props.COMMANDES_IND_COLONNE_ENTREPRISE)).setValue(`${props.COMMANDES_IND_LIGNE_SOUS_TITRE_ENTREPRISE_LIBELLE}`)
      .setHorizontalAlignment("center")
      .setVerticalAlignment("middle")
      .setBackground(`${props.TABLEAU_VENTE_IND_DATE_COULEUR}`)
      .setFontColor(`${props.COULEUR_BLANCHE}`)
      .setFontFamily(`${props.POLICE_ARIAL}`)
      .setFontWeight(`${props.POLICE_ARIAL_TYPE}`)
      .setFontSize(props.POLICE_TAILLE_MOYENNE);

    sheet.getRange(Number.parseInt(props.COMMANDES_IND_LIGNE_SOUS_TITRE), Number.parseInt(props.COMMANDES_IND_COLONNE_PRODUIT)).setValue(`${props.COMMANDES_IND_LIGNE_SOUS_TITRE_PRODUIT_LIBELLE}`)
      .setHorizontalAlignment("center")
      .setVerticalAlignment("middle")
      .setBackground(`${props.TABLEAU_VENTE_IND_PRODUIT_COULEUR}`)
      .setFontColor(`${props.COULEUR_BLANCHE}`)
      .setFontFamily(`${props.POLICE_ARIAL}`)
      .setFontWeight(`${props.POLICE_ARIAL_TYPE}`)
      .setFontSize(props.POLICE_TAILLE_MOYENNE);

    sheet.getRange(Number.parseInt(props.COMMANDES_IND_LIGNE_SOUS_TITRE), Number.parseInt(props.COMMANDES_IND_COLONNE_DATE_COMMANDE)).setValue(`${props.COMMANDES_IND_LIGNE_SOUS_TITRE_DATE_LIBELLE}`)
      .setHorizontalAlignment("center")
      .setVerticalAlignment("middle")
      .setBackground(`${props.TABLEAU_VENTE_IND_VENDU_PAR_COULEUR}`)
      .setFontColor(`${props.COULEUR_BLANCHE}`)
      .setFontFamily(`${props.POLICE_ARIAL}`)
      .setFontWeight(`${props.POLICE_ARIAL_TYPE}`)
      .setFontSize(props.POLICE_TAILLE_MOYENNE);

    sheet.getRange(Number.parseInt(props.COMMANDES_IND_LIGNE_SOUS_TITRE), Number.parseInt(props.COMMANDES_IND_COLONNE_MONTANT)).setValue(`${props.COMMANDES_IND_LIGNE_SOUS_TITRE_MONTANT_LIBELLE}`)
      .setHorizontalAlignment("center")
      .setVerticalAlignment("middle")
      .setBackground(`${props.TABLEAU_VENTE_IND_DESCRIPTION_COULEUR}`)
      .setFontColor(`${props.COULEUR_BLANCHE}`)
      .setFontFamily(`${props.POLICE_ARIAL}`)
      .setFontWeight(`${props.POLICE_ARIAL_TYPE}`)
      .setFontSize(props.POLICE_TAILLE_MOYENNE);

    sheet.getRange(Number.parseInt(props.COMMANDES_IND_LIGNE_SOUS_TITRE), Number.parseInt(props.COMMANDES_IND_COLONNE_CHECKBOX_RECUE)).setValue(`${props.COMMANDES_IND_LIGNE_SOUS_TITRE_RECEPTION_LIBELLE}`)
      .setHorizontalAlignment("center")
      .setVerticalAlignment("middle")
      .setBackground(`${props.TABLEAU_VENTE_IND_MONTANT_UNITAIRE_COULEUR}`)
      .setFontColor(`${props.COULEUR_NOIRE}`)
      .setFontFamily(`${props.POLICE_ARIAL}`)
      .setFontWeight(`${props.POLICE_ARIAL_TYPE}`)
      .setFontSize(props.POLICE_TAILLE_MOYENNE);

    sheet.getRange(Number.parseInt(props.COMMANDES_IND_LIGNE_SOUS_TITRE), Number.parseInt(props.COMMANDES_IND_COLONNE_CHECKBOX_MODIFIER)).setValue(`${props.COMMANDES_IND_LIGNE_SOUS_TITRE_MODIFICATION_LIBELLE}`)
      .setHorizontalAlignment("center")
      .setVerticalAlignment("middle")
      .setBackground(`${props.TABLEAU_VENTE_IND_QUANTITE_COULEUR}`)
      .setFontColor(`${props.COULEUR_NOIRE}`)
      .setFontFamily(`${props.POLICE_ARIAL}`)
      .setFontWeight(`${props.POLICE_ARIAL_TYPE}`)
      .setFontSize(props.POLICE_TAILLE_MOYENNE);

    sheet.getRange(Number.parseInt(props.COMMANDES_IND_LIGNE_SOUS_TITRE), Number.parseInt(props.COMMANDES_IND_COLONNE_CHECKBOX_PAYEE)).setValue(`${props.COMMANDES_IND_LIGNE_SOUS_TITRE_PAYEE_LIBELLE}`)
      .setHorizontalAlignment("center")
      .setVerticalAlignment("middle")
      .setBackground(`${props.TABLEAU_VENTE_IND_MONTANT_TOTAL_COULEUR}`)
      .setFontColor(`${props.COULEUR_NOIRE}`)
      .setFontFamily(`${props.POLICE_ARIAL}`)
      .setFontWeight(`${props.POLICE_ARIAL_TYPE}`)
      .setFontSize(props.POLICE_TAILLE_MOYENNE);

    const nameSheetDeliveries = props.NOM_FEUILLET_COMMANDES;
    var deliveriesSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(nameSheetDeliveries);

    var deliveriesInProgressProductTable = deliveriesSheet.getRange(props.COMMANDES_GLOBALES_TABLEAU_RANGE);
    let dataCompaniesDeliveries = [];

    var deliveriesProductsLabelsRange = deliveriesSheet.getRange(
      Number.parseInt(props.COMMANDES_GLOBALES_PREMIERE_LIGNE_TABLEAU_PRODUIT),
      Number.parseInt(props.COMMANDES_GLOBALES_COLONNE_NOM_PRODUIT),
      Number.parseInt(props.COMMANDES_GLOBALES_DERNIERE_LIGNE_TABLEAU_PRODUIT)-Number.parseInt(props.COMMANDES_GLOBALES_PREMIERE_LIGNE_TABLEAU_PRODUIT)+1,
      1
    );

    let dataDeliveriesProductsRange = deliveriesProductsLabelsRange.getValues();

    let rowCompanyNameRowNum = Number.parseInt(props.COMMANDES_GLOBALES_LIGNE_ID)-Number.parseInt(props.COMMANDES_GLOBALES_LIGNE_DATE_COMMANDE)+1;
    let deliveriesColumnsRangeNumber = Number.parseInt(props.COMMANDES_GLOBALES_DERNIERE_COLONNE)-Number.parseInt(props.COMMANDES_GLOBALES_PREMIERE_COLONNE)+1;

    var deliveriesInProgressCompanyRange = deliveriesSheet.getRange(
      Number.parseInt(props.COMMANDES_GLOBALES_LIGNE_DATE_COMMANDE), 
      Number.parseInt(props.COMMANDES_GLOBALES_PREMIERE_COLONNE), 
      rowCompanyNameRowNum,
      deliveriesColumnsRangeNumber
    );


    dataCompany = deliveriesInProgressCompanyRange.getValues();
    dataProductByCompany = deliveriesInProgressProductTable.getValues();

    try{
      var deliveriesToInsert = [];

      for(let i = 0; i < deliveriesInProgressCompanyRange.getNumColumns(); i++){
        var dateDelivery = dataCompany[0][i];
        var checkboxDelivered = dataCompany[2][i];
        var checkboxBought = dataCompany[3][i];
        var company = dataCompany[4][i];
        var amountDelivery = dataCompany[5][i];
        var idDelivery = dataCompany[6][i];

        if(company && (!checkboxDelivered || !checkboxBought)){
          deliveriesToInsert.push([dateDelivery,checkboxDelivered, checkboxBought, company, amountDelivery, idDelivery, i]);
        }
      }

      for(let k= 0; k < deliveriesToInsert.length; k++){
        var dateDelivery = deliveriesToInsert[k][0];
        var checkboxDelivered = deliveriesToInsert[k][1];
        var checkboxBought = deliveriesToInsert[k][2];
        var company = deliveriesToInsert[k][3];
        var amountDelivery = deliveriesToInsert[k][4];
        var idDelivery = deliveriesToInsert[k][5];
        var numRowDelivery = deliveriesToInsert[k][6]; 

        var productForCompanies = [];

        sheet.getRange(
          Number.parseInt(props.COMMANDES_IND_PREMIERE_LIGNE_TABLEAU)+k,
          Number.parseInt(props.COMMANDES_IND_COLONNE_ENTREPRISE),
        ).setValue(company);

        sheet.getRange(
          Number.parseInt(props.COMMANDES_IND_PREMIERE_LIGNE_TABLEAU)+k,
          Number.parseInt(props.COMMANDES_IND_COLONNE_CHECKBOX_RECUE),
          1,
          Number.parseInt(props.COMMANDES_IND_COLONNE_CHECKBOX_PAYEE) - Number.parseInt(props.COMMANDES_IND_COLONNE_CHECKBOX_RECUE) + 1 
        ).insertCheckboxes();

        if(checkboxBought){
          sheet.getRange(
            Number.parseInt(props.COMMANDES_IND_PREMIERE_LIGNE_TABLEAU)+k,
            Number.parseInt(props.COMMANDES_IND_COLONNE_CHECKBOX_PAYEE),
          ).check();
        }

        if(checkboxDelivered){
          sheet.getRange(
            Number.parseInt(props.COMMANDES_IND_PREMIERE_LIGNE_TABLEAU)+k,
            Number.parseInt(props.COMMANDES_IND_COLONNE_CHECKBOX_RECUE),
          ).check();
        }

        var product;
        for(let j = 0; j < deliveriesInProgressProductTable.getNumRows(); j++){
          product = dataProductByCompany[j][numRowDelivery];
          if(product){
            productForCompanies.push([dataDeliveriesProductsRange[j][0], product]);
          }
        }
        dataCompaniesDeliveries.push([company, productForCompanies]);
        let displayString = productForCompanies
          .map(p => `${p[0]} : ${p[1]}`)
          .join(" | ");

        sheet.getRange(Number.parseInt(props.COMMANDES_IND_PREMIERE_LIGNE_TABLEAU)+k, Number.parseInt(props.COMMANDES_IND_COLONNE_PRODUIT))
          .merge()
          .setHorizontalAlignment("center")
          .setVerticalAlignment("middle")
          .setValue(`${displayString}`);

        sheet.getRange(
          Number.parseInt(props.COMMANDES_IND_PREMIERE_LIGNE_TABLEAU)+k,
          Number.parseInt(props.COMMANDES_IND_COLONNE_DATE_COMMANDE)
        ).setValue(dateDelivery);

        sheet.getRange(
          Number.parseInt(props.COMMANDES_IND_PREMIERE_LIGNE_TABLEAU)+k,
          Number.parseInt(props.COMMANDES_IND_COLONNE_MONTANT)
        )
        .setValue(amountDelivery)
        .setNumberFormat(`${props.FORMAT_DOLLARS}`)
        .setHorizontalAlignment("center")
        .setVerticalAlignment("middle");
        
        sheet.getRange(
          Number.parseInt(props.COMMANDES_IND_PREMIERE_LIGNE_TABLEAU)+k,
          Number.parseInt(props.COMMANDES_IND_COLONNE_ID)
        ).setValue(idDelivery);
      }

      sheet.getRange("M30:S32").setBorder(true, true, true, true, null, null, `${props.COULEUR_NOIRE}`, SpreadsheetApp.BorderStyle.SOLID_THICK);

      sheet.getRange("M30:S59").setBorder(null, null, null, null, true, true, `${props.COULEUR_NOIRE}`, SpreadsheetApp.BorderStyle.SOLID);

      sheet.getRange("M33:P59").setBorder(false, false, false, false, false, true, `${props.COULEUR_NOIRE}`, SpreadsheetApp.BorderStyle.SOLID);
      sheet.getRange("M32:M59").setBorder(null, true, true, true, null, null, `${props.COULEUR_NOIRE}`, SpreadsheetApp.BorderStyle.SOLID_THICK);
      sheet.getRange("N32:N59").setBorder(null, true, true, true, null, null, `${props.COULEUR_NOIRE}`, SpreadsheetApp.BorderStyle.SOLID_THICK);
      sheet.getRange("O32:O59").setBorder(null, true, true, true, null, null, `${props.COULEUR_NOIRE}`, SpreadsheetApp.BorderStyle.SOLID_THICK);
      sheet.getRange("P32:P59").setBorder(null, true, true, true, null, null, `${props.COULEUR_NOIRE}`, SpreadsheetApp.BorderStyle.SOLID_THICK);
      sheet.getRange("Q33:S59").setBorder(null, true, true, true, null, null, `${props.COULEUR_NOIRE}`, SpreadsheetApp.BorderStyle.SOLID_THICK);
      sheet.getRange("M32:P59").setBorder(true, true, true, true, null, null, `${props.COULEUR_NOIRE}`, SpreadsheetApp.BorderStyle.SOLID_THICK);
      sheet.getRange("Q32:S59").setBorder(true, true, true, true, null, null, `${props.COULEUR_NOIRE}`, SpreadsheetApp.BorderStyle.SOLID_THICK);
    }
    catch(err){
      ui.alert(`onOpenSaleSheet : Impossible de récupérer les données du tableau commande : ${err}`);
    }
  }
  catch(err){
    ui.alert(`${err}`);
  }
}