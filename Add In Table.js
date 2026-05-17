function addEntryLineToGlobalTable(sheetName, tableRange, lineAsArray, id, idColumn, firstColumn, firstRow){
  let ui = SpreadsheetApp.getUi();
  let firstEmptyRow;
  try{
    firstEmptyRow = getLastRowEnteredInATable(
      sheetName, 
      tableRange, 
      idColumn, 
      firstColumn, 
      firstRow)+1;
  }
  catch(err){
    ui.alert(`addEntryLineToGlobalTable : Impossible de chercher la dernière ligne référencée : ${err}`)
  }

  // On envoie la ligne passée en paramètres (lineAsArray) dans le tableau de ventes globales
  var activeSpreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const tableToInsertLineSheet = activeSpreadsheet.getSheetByName(sheetName);

  try{
    for(let j = 0; j < lineAsArray.length; j++){
      tableToInsertLineSheet.getRange(firstEmptyRow, lineAsArray[j][1]).setValue(lineAsArray[j][0]);
    }
    tableToInsertLineSheet.getRange(firstEmptyRow, idColumn).setValue(id);
  }
  catch(err){
    ui.alert(`addEntryLineToGlobalTable : Impossible d'ajouter la ligne ${lineAsArray} au tableau ${sheetName} : ${err}`);
  }
}


function updateEntryLineToGlobalTable(sheetName, lineAsArray, id, globalIDColumn){
  let ui = SpreadsheetApp.getUi();
  const props = PropertiesService.getScriptProperties().getProperties();

  const firstRowIncluded = Number(props.TABLEAU_VENTE_PREMIERE_LIGNE_INCLUSE);

  // On recherche la ligne passée en paramètres (lineAsArray) dans le tableau de ventes globales

  var activeSpreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const globalSheet = activeSpreadsheet.getSheetByName(sheetName);
  let ids;

  try{
    ids = globalSheet.getRange(globalIDColumn).getValues();
  }
  catch(err){
    ui.alert(`updateEntryLineToGlobalTable : Impossible de récupérer la colonne des IDs : ${err}`);
  }
  
  try{
    for (let i = 0; i < ids.length; i++) {
      if (ids[i][0] === id) {
        for(let j = 0; j < lineAsArray.length; j++){
          const parametersExisting = globalSheet.getRange(i+firstRowIncluded,lineAsArray[j][1]);
          if(!(parametersExisting.getValue() === lineAsArray[j][0]))
            globalSheet.getRange(i+firstRowIncluded,lineAsArray[j][1]).setValue(lineAsArray[j][0]);
            
        } 
      }
    }
  }
  catch(err){
    ui.alert(`updateEntryLineToGlobalTable : Impossible d'éditer la ligne : ${err}`);
  }
}

function validateDeliveredORPaidDelivery(sheet, row, nameSheetDeliveries, rowCheckboxToCheck, col, booleanCheck){
  let ui = SpreadsheetApp.getUi();
  const props = PropertiesService.getScriptProperties().getProperties();
  try{
    var idOfDelivery = sheet.getRange(row, Number(props.COMMANDES_IND_COLONNE_ID)).getValue();
  }
  catch(err){
    ui.alert(`validateDeliveredORPaidDelivery : Impossible de récupérer l'ID dans le tableau de commande ind. : ${err}`)
  }

  try{
    var deliveriesSpreadSheet = SpreadsheetApp.getActiveSpreadsheet();
    var deliveriesSheet = deliveriesSpreadSheet.getSheetByName(nameSheetDeliveries);
  }
  catch(err){
    ui.alert(`validateDeliveredORPaidDelivery : Impossible de trouver le feuillet ${nameSheetDeliveries} <-- (devrait être : Commandes) : ${err}`)
  }

  try{
    var deliveriesIDsRange = deliveriesSheet.getRange(
      Number.parseInt(props.COMMANDES_GLOBALES_LIGNE_ID),
      Number.parseInt(props.COMMANDES_GLOBALES_PREMIERE_COLONNE),
      1,
      Number.parseInt(props.COMMANDES_GLOBALES_DERNIERE_COLONNE)-Number.parseInt(props.COMMANDES_GLOBALES_PREMIERE_COLONNE)+1
    );
  }
  catch(err){
    ui.alert(`validateDeliveredORPaidDelivery : Impossible de récupérer tous les IDs du tableau des Commandes Globales : ${err}`)
  }

  try{
    var checkboxID;
    var deliveriesIDsData = deliveriesIDsRange.getValues();

    var allSheets = SpreadsheetApp.getActiveSpreadsheet().getSheets();

    for(let j = 0; j < deliveriesIDsRange.getNumColumns(); j++){
      if(deliveriesIDsData[0][j] === idOfDelivery){
        checkboxID = deliveriesSheet.getRange(rowCheckboxToCheck, j+Number.parseInt(props.COMMANDES_GLOBALES_PREMIERE_COLONNE));
        if(booleanCheck)
          checkboxID.check();
        else
          checkboxID.uncheck();
        
        for (const sheet of allSheets) {
          var sheetName = sheet.getSheetName();
          try{
            if(sheetName.includes("-")){
              if(booleanCheck)
                sheet.getRange(row, col).check();
              else
                sheet.getRange(row, col).uncheck();
            }
          }
          catch(err){
            ui.alert(`validateDeliveredORPaidDelivery : Impossible de cocher les cases dans la feuille ${sheetName} : ${err}`)
          }
        }
      }
    }
  }
  catch(err){
    ui.alert(`validateDeliveredORPaidDelivery : Impossible de changer la valeur de la checkbox dans le tableau des Commandes Globales : ${err}`)
  }
}

function generateID() { 
  return Utilities.getUuid().slice(0,12);
}


function addDelivery(){
  let ui = SpreadsheetApp.getUi();
  const props = PropertiesService.getScriptProperties().getProperties();

  let sheetDATA;
  let rangeDATA;
  let rangeDATAValues;

  try{
    var spreadsheetDATA = SpreadsheetApp.getActiveSpreadsheet();
    sheetDATA = spreadsheetDATA.getSheetByName(props.NOM_FEUILLET_DATA);
  }
  catch(err){
    ui.alert(`addDelivery : Impossible de récupérer le feuillet DATA. Reçu : ${props.NOM_FEUILLET_DATA} : ${err}`)
  }

  try{
    rangeDATA = sheetDATA.getRange(props.RANGE_DATA_ACHAT);
    rangeDATAValues = rangeDATA.getValues();
  }
  catch(err){
    ui.alert(`addDelivery : Impossible de récupérer le tableau des données : ${err}`)
  }

  let orders = {};

  try{
    for(let i = 0; i < rangeDATA.getNumRows(); i++){
    
      let article = rangeDATAValues[i][0];
      let supplier = rangeDATAValues[i][1];
      let amount = rangeDATAValues[i][2];

      if(!orders[supplier]){
        orders[supplier] = [];
      }

      orders[supplier].push({
        article: article,
        amount: amount
      });
    }
  }
  catch(err){
    ui.alert(`addDelivery : Impossible de récupérer les données vers la feuille html : ${err}`)
  }

  try{
    const template = HtmlService.createTemplateFromFile('deliveryForm');
    template.orders = orders;
    const html = template.evaluate()
        .setWidth(600)
        .setHeight(800);

    ui.showModalDialog(html, 'Ajouter une commande');
  }
  catch(err){
    ui.alert(`addDelivery : Impossible d'afficher le formulaire HTML : ${err}`)
  }
}


function onlyUnique(value, index, array) {
  return array.indexOf(value) === index;
}