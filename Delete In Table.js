function deleteSelectedLinesFromTable(
    sheetName, 
    table, 
    nameSheetToDelete, 
    idColumn, 
    firstCell, 
    a1NotationIDColumn, 
    checkboxColumn, 
    dateColumn, 
    quantityColumn, 
    lastColumnOfDescriptionFromDateColumn,
    globalTableRange,
    globalDateColumn, 
    globalQuantityColumn, 
    globalIDColumn,
    firstRow
  ){
  var activeSpreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = activeSpreadsheet.getSheetByName(sheetName);
  let ui = SpreadsheetApp.getUi();

  let rowsSelected;

  let lastRowInTable = getLastRowEnteredInATable(sheetName, table, idColumn, dateColumn, firstRow);
  try{
    rowsSelected = processRowsSelected(sheetName, `${firstCell}:${a1NotationIDColumn}${Number(lastRowInTable)}`, checkboxColumn, dateColumn);
  }
  catch(err){
    ui.alert(`deleteSelectedLinesFromTable : Impossible de sélectionner des lignes. Réessayer, en vous assurant que des lignes soient bien sélectionnées : ${err}`);
  }
  
  try{
    for (let i = 0; i < rowsSelected.length; i++) {
      const { row, data } = rowsSelected[i];
    
      sheet.getRange(row, dateColumn, 1, lastColumnOfDescriptionFromDateColumn)
        .clearContent()
        .setBackground("#ffffff");
    
      sheet.getRange(row,quantityColumn)
        .clearContent()
        .setBackground("#ffffff");
    
      let id = data[idColumn-dateColumn];
      deleteLineInGlobalTable(nameSheetToDelete, id, globalTableRange, idColumn, dateColumn, globalDateColumn, globalQuantityColumn, globalIDColumn, lastColumnOfDescriptionFromDateColumn);
    
      sheet.getRange(row, idColumn).clearContent().setBackground("#ffffff");
    
      let checkboxCell = sheet.getRange(row, checkboxColumn);
      checkboxCell.removeCheckboxes();
      checkboxCell.setBackground("#ffffff");
    }
  }
  catch(err){
    ui.alert(`deleteSelectedLinesFromTable : Impossible de supprimer une ou plusieurs lignes. Réessayer, en vous assurant que des lignes soient bien sélectionnées : ${err}`);
  }
}



function launchUIDeleteSale(){
  let ui = SpreadsheetApp.getUi();
  const props = PropertiesService.getScriptProperties().getProperties();
  try{
    var sheetName = launchUIAction();
    const nameSheetSale = props.NOM_FEUILLET_VENTE;
    const idSale = Number.parseInt(props.TABLEAU_VENTE_COLONNE_ID);
    deleteSelectedLinesFromTable(
      sheetName, 
      props.RANGE_VENTE_TABLEAU, 
      nameSheetSale, 
      idSale, 
      `${props.TABLEAU_VENTE_PREMIERE_CELLULE}`, 
      `${props.TABLEAU_VENTE_COLONNE_ANOTATION_ID}`,
      Number(props.TABLEAU_VENTE_COLONNE_CHECKBOX), 
      Number(props.TABLEAU_VENTE_COLONNE_DATE),
      Number(props.TABLEAU_VENTE_COLONNE_QUANTITE),
      6,
      props.RANGE_TABLEAU_VENTES_GLOBALES,
      Number(props.TABLEAU_VENTE_COLONNE_DATE),
      Number(props.TABLEAU_VENTE_COLONNE_QUANTITE),
      Number(props.TABLEAU_VENTE_COLONNE_ID),
      Number.parseInt(props.TABLEAU_VENTE_PREMIERE_LIGNE)
    );
  }catch(err){
    ui.alert(`launchUIDelete : Nom introuvable, réessayer : ${err}`);
  }
}

function launchUIDeleteSortie(){
  let ui = SpreadsheetApp.getUi();
  const props = PropertiesService.getScriptProperties().getProperties();
  try{
    var sheetName = launchUIAction();
    const nameSheetSortie = props.NOM_FEUILLET_SORTIE;
    const idSortie = Number.parseInt(props.TABLEAU_SORTIE_IND_COLONNE_ID);
    deleteSelectedLinesFromTable(
      sheetName, 
      props.TABLEAU_SORTIE_IND_RANGE, 
      nameSheetSortie, 
      idSortie, 
      props.TABLEAU_SORTIE_IND_PREMIERE_CELLULE, 
      props.TABLEAU_SORTIES_GLOBALES_ANOTATION_ID,
      Number.parseInt(props.TABLEAU_SORTIE_IND_COLONNE_CHECKBOX), 
      Number.parseInt(props.TABLEAU_SORTIE_IND_COLONNE_DATE),
      Number.parseInt(props.TABLEAU_SORTIE_IND_COLONNE_QUANTITE),
      4,
      props.TABLEAU_SORTIES_GLOBALES_RANGE,
      Number.parseInt(props.TABLEAU_SORTIES_GLOBALES_COLONNE_DATE),
      Number.parseInt(props.TABLEAU_SORTIES_GLOBALES_COLONNE_QUANTITE),
      Number.parseInt(props.TABLEAU_SORTIES_GLOBALES_COLONNE_ID),
      Number.parseInt(props.TABLEAU_SORTIES_GLOBALES_PREMIERE_LIGNE)
    );
  }catch(err){
    ui.alert(`launchUIDelete : Nom introuvable, réessayer : ${err}`);
  }
}



function deleteLineInGlobalTable(sheetName, id, globalTableRange, idColumn, dateColumn, globalDateColumn, globalQuantityColumn, globalIDColumn, lastColumnOfDescriptionFromDateColumn) {
  let ui = SpreadsheetApp.getUi();
  const props = PropertiesService.getScriptProperties().getProperties();

  const firstRowIncluded = Number(props.TABLEAU_VENTE_PREMIERE_LIGNE_INCLUSE);

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
  const dataTable = sheet.getRange(globalTableRange);
  const dataValues = dataTable.getValues();

  try{
    for (let i = 0; i < dataValues.length; i++) {
      if (dataValues[i][idColumn - dateColumn] === id) {
        sheet.getRange(i + firstRowIncluded, globalDateColumn, 1, lastColumnOfDescriptionFromDateColumn).clearContent();
        sheet.getRange(i + firstRowIncluded, globalQuantityColumn).clearContent();
        sheet.getRange(i + firstRowIncluded, globalIDColumn).clearContent();
        break;
      }
    }
  }
  catch(err){
    ui.alert(`deleteLineInGlobalTable : Impossible de supprimer la (ou les) ligne(s) dans le tableau global : ${err}`)
  }
}



function clearTables(){
  let ui = SpreadsheetApp.getUi();
  const props = PropertiesService.getScriptProperties().getProperties();

  var activeSpreadsheet = SpreadsheetApp.getActiveSpreadsheet();

  var deliveriesSheet;
  var buySheet;
  var salesSheet;
  var exitsSheet;
  var workingHoursSheet;
  var recapitulatifSheet;

  try{
    deliveriesSheet = activeSpreadsheet.getSheetByName(props.NOM_FEUILLET_COMMANDES);
    buySheet = activeSpreadsheet.getSheetByName(props.NOM_FEUILLET_ACHAT);
    salesSheet = activeSpreadsheet.getSheetByName(props.NOM_FEUILLET_VENTE);
    exitsSheet = activeSpreadsheet.getSheetByName(props.NOM_FEUILLET_SORTIE);
    workingHoursSheet = activeSpreadsheet.getSheetByName(props.NOM_FEUILLET_HEURE);
    recapitulatifSheet = activeSpreadsheet.getSheetByName(props.NOM_FEUILLET_RECAPITULATIF);
  }
  catch(err){
    ui.alert(`clearTables : Impossible de récupérer les feuillets : ${err}`);
  }

  

  var lastRowSales;
  var lastRowExits;
  var lastRowWorkingHours;
  var lastRowBuys;

  try{
    if(checkPassword()){
      try{
        // --------Ventes Globales--------
        var lastRowSales = 0;

        try{
          lastRowSales = getLastRowEnteredInATable(
            props.NOM_FEUILLET_VENTE,
            props.RANGE_TABLEAU_VENTES_GLOBALES, 
            Number.parseInt(props.TABLEAU_VENTE_COLONNE_ID), 
            Number.parseInt(props.TABLEAU_VENTE_COLONNE_DATE),
            Number.parseInt(props.TABLEAU_SORTIES_GLOBALES_PREMIERE_LIGNE)
          );

          if(lastRowSales === null)
            lastRowSales = 0;
        }
        catch(err){
          ui.alert(`clearTables : Impossible de récupérer la dernière ligne du tableau des Ventes Globales : ${err}`)
        }
        if(lastRowSales !==0){
          var firstDataRangeSale = salesSheet.getRange(
            Number.parseInt(props.TABLEAU_VENTE_PREMIERE_LIGNE_INCLUSE), 
            Number.parseInt(props.TABLEAU_VENTE_COLONNE_DATE),
            Number.parseInt(lastRowSales),
            Number.parseInt(props.TABLEAU_VENTE_COLONNE_REMISE)-Number.parseInt(props.TABLEAU_VENTE_COLONNE_DATE)+1
          ).clearContent();

          var quantitiesDataRangeSale = salesSheet.getRange(
            Number.parseInt(props.TABLEAU_VENTE_PREMIERE_LIGNE_INCLUSE), 
            Number.parseInt(props.TABLEAU_VENTE_COLONNE_QUANTITE),
            Number.parseInt(lastRowSales),
            1
          ).clearContent();

          var idsDataRangeSale = salesSheet.getRange(
            Number.parseInt(props.TABLEAU_VENTE_PREMIERE_LIGNE_INCLUSE), 
            Number.parseInt(props.TABLEAU_VENTE_COLONNE_ID),
            Number.parseInt(lastRowSales),
            1
          ).clearContent();
        }

        // --- Exportations ---

        salesSheet.getRange(props.RANGE_TABLEAU_EXPORTATIONS_PRODUIT).clearContent();
        salesSheet.getRange(props.RANGE_TABLEAU_EXPORTATIONS_QUANTITE).clearContent();
      }
      catch(err){
        ui.alert(`clearTables : Impossible de supprimer les données du tableau des Ventes Globales : ${err}`)
      }
      
      try{
        // --------Heure de travail--------

        var dataRangeWorkingHours = workingHoursSheet.getRange(props.HEURE_DE_TRAVAIL_TABLEAU_RANGE).clearContent().removeCheckboxes();
      }
      catch(err){
        ui.alert(`clearTables : Impossible de supprimer les données du tableau des Heures de Travail : ${err}`)
      }


      try{
        // --------Achats--------

        var lastRowBuysDeductible, lastRowBuysNonDeductible = 0;

        try{
          lastRowBuysDeductible = getLastRowEnteredInATable(
            props.NOM_FEUILLET_ACHAT, 
            props.ACHAT_TABLEAU_DEDUCTIBLE_RANGE, 
            Number.parseInt(props.ACHAT_TABLEAU_DEDUCTIBLE_COLONNE_ID_PRODUCT), 
            Number.parseInt(props.ACHAT_TABLEAU_DEDUCTIBLE_COLONNE_DATE),
            Number.parseInt(props.ACHAT_TABLEAU_DEDUCTIBLE_PREMIERE_LIGNE)
          );

          lastRowBuysNonDeductible = getLastRowEnteredInATable(
            props.NOM_FEUILLET_ACHAT, 
            props.ACHAT_TABLEAU_NON_DEDUCTIBLE_RANGE, 
            Number.parseInt(props.ACHAT_TABLEAU_NON_DEDUCTIBLE_COLONNE_ID), 
            Number.parseInt(props.ACHAT_TABLEAU_NON_DEDUCTIBLE_COLONNE_DATE),
            Number.parseInt(props.ACHAT_TABLEAU_DEDUCTIBLE_PREMIERE_LIGNE)
          );

          if(lastRowBuysDeductible === null)
            lastRowBuysDeductible = 0

          if(lastRowBuysNonDeductible === null)
            lastRowBuysNonDeductible = 0
        }
        catch(err){
          ui.alert(`clearTables : Impossible de récupérer la dernière ligne du tableau des Achats : ${err}`)
        }

        // Déductibles

        if(lastRowBuysDeductible !== 0){
          var firstDataRangeBuysDeductible = buySheet.getRange(
            Number.parseInt(props.TABLEAU_VENTE_PREMIERE_LIGNE_INCLUSE),
            Number.parseInt(props.ACHAT_TABLEAU_DEDUCTIBLE_COLONNE_DATE),
            lastRowBuysDeductible,
            Number.parseInt(props.ACHAT_TABLEAU_DEDUCTIBLE_COLONNE_PRODUIT)-Number.parseInt(props.ACHAT_TABLEAU_DEDUCTIBLE_COLONNE_DATE)+1
          ).clearContent();

          var quantitiesDataRangeBuysDeductible = buySheet.getRange(
            Number.parseInt(props.TABLEAU_VENTE_PREMIERE_LIGNE_INCLUSE),
            Number.parseInt(props.ACHAT_TABLEAU_DEDUCTIBLE_COLONNE_QUANTITE),
            lastRowBuysDeductible,
            1
          ).clearContent();

          var idsDataRangeBuysDeductible = buySheet.getRange(
            Number.parseInt(props.TABLEAU_VENTE_PREMIERE_LIGNE_INCLUSE),
            Number.parseInt(props.ACHAT_TABLEAU_DEDUCTIBLE_COLONNE_ID_PRODUCT),
            lastRowBuysDeductible,
            2
          ).clearContent();
        }

        if(lastRowBuysNonDeductible !== 0){
          // Non Déductibles

          var firstDataRangeBuysNonDeductible = buySheet.getRange(
            Number.parseInt(props.TABLEAU_VENTE_PREMIERE_LIGNE_INCLUSE),
            Number.parseInt(props.ACHAT_TABLEAU_NON_DEDUCTIBLE_COLONNE_DATE),
            lastRowBuysNonDeductible,
            Number.parseInt(props.ACHAT_TABLEAU_NON_DEDUCTIBLE_COLONNE_PRODUIT)-Number.parseInt(props.ACHAT_TABLEAU_NON_DEDUCTIBLE_COLONNE_DATE)+1
          ).clearContent();

          var quantitiesDataRangeBuysNonDeductible = buySheet.getRange(
            Number.parseInt(props.TABLEAU_VENTE_PREMIERE_LIGNE_INCLUSE),
            Number.parseInt(props.ACHAT_TABLEAU_NON_DEDUCTIBLE_COLONNE_QUANTITE),
            lastRowBuysNonDeductible,
            1
          ).clearContent();

          var idsDataRangeBuysNonDeductible = buySheet.getRange(
            Number.parseInt(props.TABLEAU_VENTE_PREMIERE_LIGNE_INCLUSE),
            Number.parseInt(props.ACHAT_TABLEAU_NON_DEDUCTIBLE_COLONNE_ID),
            lastRowBuysNonDeductible,
            1
          ).clearContent();
        }
      }
      catch(err){
        ui.alert(`clearTables : Impossible de supprimer les données du tableau des Achats : ${err}`)
      }
      
      try{
        // --------Commandes--------
        var deliveriesProductRange = deliveriesSheet.getRange(props.COMMANDES_GLOBALES_TABLEAU_RANGE);

        var deliveriesCompaniesRange = deliveriesSheet.getRange(
          Number.parseInt(props.COMMANDES_GLOBALES_LIGNE_DATE_COMMANDE),
          Number.parseInt(props.COMMANDES_GLOBALES_PREMIERE_COLONNE),
          Number.parseInt(props.COMMANDES_GLOBALES_LIGNE_ID) - Number.parseInt(props.COMMANDES_GLOBALES_LIGNE_DATE_COMMANDE) + 1,
          Number.parseInt(props.COMMANDES_GLOBALES_DERNIERE_COLONNE) - Number.parseInt(props.COMMANDES_GLOBALES_PREMIERE_COLONNE) + 1
        );

        var deliveriesCompaniesData = deliveriesCompaniesRange.getValues();
        var deliveriesProductData = deliveriesProductRange.getValues();

        var deliveriesToKeep = [];

        for(let i = 0; i < deliveriesCompaniesRange.getNumColumns(); i++){
          let columnDataCompanies = deliveriesCompaniesData.map(row => row[i]);
          let columnDataProducts = deliveriesProductData.map(row => row[i]);
          
          let reception = columnDataCompanies[2];
          let payee = columnDataCompanies[3];
          let id = columnDataCompanies[6];

          if((!reception || !payee) && id){
            deliveriesToKeep.push({columnDataCompanies, columnDataProducts});
          }
        }

        deliveriesCompaniesRange.uncheck().clearContent();
        deliveriesProductRange.clearContent();

        ui.alert(`${Object.values(deliveriesToKeep)}`)
        for(let j = 0; j < Object.values(deliveriesToKeep).length; j++){
          let outputCompanies = Object.values(deliveriesToKeep)[j][0];
          let outputProducts = deliveriesToKeep[j][1];
          ui.alert(`${outputCompanies} : ${outputProducts}`)
          if (outputCompanies.length > 0) {
            deliveriesSheet.getRange(
              Number.parseInt(props.COMMANDES_GLOBALES_LIGNE_DATE_COMMANDE),
              Number.parseInt(props.COMMANDES_GLOBALES_PREMIERE_COLONNE),
              outputCompanies[0].length,
              outputCompanies.length
            ).setValues(
              transpose(outputCompanies)
            );
          }

          if(outputProducts.length > 0){
            deliveriesSheet.getRange(
              Number.parseInt(props.COMMANDES_GLOBALES_PREMIERE_LIGNE_TABLEAU_PRODUIT),
              Number.parseInt(props.COMMANDES_GLOBALES_PREMIERE_COLONNE),
              outputProducts[0].length,
              outputProducts.length
            ).setValues(
              transpose(outputProducts)
            )
          }
        }
      }
      catch(err){
        ui.alert(`clearTables : Impossible de supprimer les données du tableau des Commandes : ${err}`)
      }



      try{
        // --------Sorties--------
        var lastRowExits = 0;

        try{
          lastRowExits = getLastRowEnteredInATable(
            props.NOM_FEUILLET_SORTIE, 
            props.TABLEAU_SORTIES_GLOBALES_RANGE, 
            Number.parseInt(props.TABLEAU_SORTIES_GLOBALES_COLONNE_ID), 
            Number.parseInt(props.TABLEAU_SORTIES_GLOBALES_COLONNE_DATE),
            Number.parseInt(props.TABLEAU_SORTIES_GLOBALES_PREMIERE_LIGNE)
          );
          if(lastRowExits === null)
            lastRowExits = 0;
        }
        catch(err){
          ui.alert(`clearTables : Impossible de récupérer la dernière ligne du tableau des Sorties : ${err}`)
        }

        if(lastRowExits !== 0){
          var firstDataRangeExits = exitsSheet.getRange(
            Number.parseInt(props.TABLEAU_VENTE_PREMIERE_LIGNE_INCLUSE), 
            Number.parseInt(props.TABLEAU_SORTIES_GLOBALES_COLONNE_DATE),
            lastRowExits,
            Number.parseInt(props.TABLEAU_SORTIES_GLOBALES_COLONNE_DESCRIPTION)-Number.parseInt(props.TABLEAU_SORTIES_GLOBALES_COLONNE_DATE)+1
          ).clearContent();

          var quantitiesDataRangeExits = exitsSheet.getRange(
            Number.parseInt(props.TABLEAU_VENTE_PREMIERE_LIGNE_INCLUSE), 
            Number.parseInt(props.TABLEAU_SORTIES_GLOBALES_COLONNE_QUANTITE),
            lastRowExits,
            1
          ).clearContent();

          var idsDataRangeExits = exitsSheet.getRange(
            Number.parseInt(props.TABLEAU_VENTE_PREMIERE_LIGNE_INCLUSE), 
            Number.parseInt(props.TABLEAU_SORTIES_GLOBALES_COLONNE_ID),
            lastRowExits,
            1
          ).clearContent();
        }
      }
      catch(err){
        ui.alert(`clearTables : Impossible de supprimer les données des tableaux des Sorties : ${err}`)
      }

      try{
        // --------Récapitulatif--------

      }
      catch(err){
         ui.alert(`clearTables : Impossible de supprimer les données des tableaux du Récapitulatif : ${err}`)
      }
    }
  }
  catch(err){
    ui.alert(`clearTable : Impossible de supprimer les tableaux : ${err}`);
  }
}

function transpose(matrix) {
  return matrix[0].map((_, colIndex) => matrix.map(row => row[colIndex]));
}

function removeDelivery(){
  
}