function a1ToRowCol(a1Notation) {
  const match = a1Notation.match(/([A-Z]+)(\d+)/);
  if (!match) throw new Error("Invalid A1 notation");
  const colLetters = match[1];
  const row = parseInt(match[2], 10);

  let col = 0;
  for (let i = 0; i < colLetters.length; i++) {
    col *= 26;
    col += colLetters.charCodeAt(i) - 64; // 'A' -> 1
  }
  return { row, col };
}

function getLastRowEnteredInATable(sheetName, tableRange, idColumn, firstColumn, firstRow){
  var activeSpreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = activeSpreadsheet.getSheetByName(sheetName);
  let ui = SpreadsheetApp.getUi();
  let table;

  try{
    const range = sheet.getRange(tableRange);
    const startCol = range.getColumn();
    table = sheet.getRange(tableRange).getValues();
    for(let r = 0; r < range.getNumRows(); r++){
      let id = table[r][idColumn-startCol];
      if(!id)
        return r+firstRow-1;
    }
  }
  catch(err){
    ui.alert(`getLastRowEnteredInATable : Impossible de scanner le tableau dans ${sheetName} ${tableRange} : ${err}`);
  }
  return sheet.getRange(tableRange).getRow() + firstRow - 1;
}

function processRowsSelected(sheetName, tableRange, checkboxColumn, dateColumn){
  var activeSpreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = activeSpreadsheet.getSheetByName(sheetName);
  let ui = SpreadsheetApp.getUi();
  let rowsToProcess = [];
  let range;
  let startRow = 0;

  try{
    range = sheet.getRange(tableRange);
    startRow = range.getRow();
  }
  catch(err){
    ui.alert(`processRowsSelected : Impossible de récupérer le tableau ou la sheet : ${err}`);
  }
 
  try{
    for(let r = 0; r < range.getNumRows(); r++){
      const actualRow = startRow + r;
      if(sheet.getRange(actualRow, checkboxColumn).isChecked()){
        rowsToProcess.push({
          row: actualRow,
          data: sheet.getRange(
            actualRow,
            dateColumn,
            1,
            checkboxColumn
          ).getValues()[0]
        });
      }
    }
  }
  catch(err){
    ui.alert(`processRowsSelected : Impossible de récupérer une ligne du tableau : ${err}`);
  }
  
  return rowsToProcess;
}


function checkIsNecessaryInfoToLaunchEntryLine(sheet, row, data, sizeRow){
  let ui = SpreadsheetApp.getUi();
  const props = PropertiesService.getScriptProperties().getProperties();

  let rowData = data[0];

  let checkboxColumn;
  let existingID;
  let entryLineToAdd = [];
  let idCell;
  let id;

  try{
    if(sizeRow !== 10 && sizeRow !== 8) return;
  }
  catch(err){
    ui.alert(`checkIsNecessaryInfoToLaunchEntryLine : Erreur, mauvaise sizeRow : ${err}`);
  }
  
  try{
    if(sizeRow ===10){
      try{
        // On check s'il y a toutes les informations nécessaires (produit, nom, quantité) pour envoyer la ligne d'un tableau individuel de ventes dans le tableau de ventes globales
        if(!rowData[1].toString().length > 0 || !rowData[2].toString().length > 0 || !rowData[7].toString().length > 0) return;
      }
      catch(err){
        ui.alert(`checkIsNecessaryInfoToLaunchEntryLine : Erreur, pas assez d'informations dans vente pour envoyer : ${err}`);
      }

      // On ajoute la ligne dans un tableau
      entryLineToAdd = [
        [rowData[0], Number(props.TABLEAU_VENTE_COLONNE_DATE)],
        [rowData[1], Number(props.TABLEAU_VENTE_COLONNE_PRODUIT)],
        [rowData[2],  Number(props.TABLEAU_VENTE_COLONNE_NOM)],
        [rowData[3], Number(props.TABLEAU_VENTE_COLONNE_DESCRIPTION)], 
        [rowData[4], Number(props.TABLEAU_VENTE_COLONNE_CLIENT)],
        [rowData[5], Number(props.TABLEAU_VENTE_COLONNE_REMISE)],
        [rowData[7], Number(props.TABLEAU_VENTE_COLONNE_QUANTITE)]
      ];

      try{
        idCell = sheet.getRange(row, Number(props.TABLEAU_VENTE_COLONNE_ID));
      }
      catch(err){
        ui.alert(`checkIsNecessaryInfoToLaunchEntryLine : Erreur, impossible de récupérer l'ID de la ligne du tableau vente : ${err}`);
      }
      
      id = rowData[9];
    }
    else{
      try{
        // On check s'il y a toutes les informations nécessaires (produit, nom, quantité) pour envoyer la ligne d'un tableau individuel de sorties dans le tableau des sorties
        if(!rowData[1].toString().length > 0 || !rowData[2].toString().length > 0 || !rowData[5].toString().length > 0) return;
      }
      catch(err){
        ui.alert(`checkIsNecessaryInfoToLaunchEntryLine : Erreur, pas assez d'informations dans sortie pour envoyer : ${err}`);
      }
      
      // On ajoute la ligne dans un tableau
      entryLineToAdd = [
        [rowData[0], Number.parseInt(props.TABLEAU_SORTIES_GLOBALES_COLONNE_DATE)],
        [rowData[1], Number.parseInt(props.TABLEAU_SORTIES_GLOBALES_COLONNE_PRODUIT)],
        [rowData[2], Number.parseInt(props.TABLEAU_SORTIES_GLOBALES_COLONNE_SORTIE_PAR)],
        [rowData[3], Number.parseInt(props.TABLEAU_SORTIES_GLOBALES_COLONNE_DESCRIPTION)], 
        [rowData[5], Number.parseInt(props.TABLEAU_SORTIES_GLOBALES_COLONNE_QUANTITE)]
      ];
      try{
        idCell = sheet.getRange(row, Number.parseInt(props.TABLEAU_SORTIE_IND_COLONNE_ID));
      }
      catch(err){
        ui.alert(`checkIsNecessaryInfoToLaunchEntryLine : Erreur, impossible de récupérer l'ID de la ligne du tableau sortie : ${err}`);
      }
      id = rowData[7];
    }
  }
  catch(err){
    ui.alert(`checkIsNecessaryInfoToLaunchEntryLine : Erreur, impossible d'entrer la ligne dans entryLineToAdd : ${err}`);
  }
  
  try{
    // On check dans la colonne 'K' pour un ID. S'il y en a pas, on en créer un à 12 chiffres/lettres. s'il y en a un, on le récupère et on l'envoie dans le tableau des ventes globales
    if (!id.length > 0) {
      let id = generateID();
      idCell.setValue(id);
      if(sizeRow === 10){
        addEntryLineToGlobalTable(
          props.NOM_FEUILLET_VENTE, 
          props.RANGE_TABLEAU_VENTES_GLOBALES, 
          entryLineToAdd, 
          id, 
          Number.parseInt(props.TABLEAU_VENTE_COLONNE_ID), 
          Number.parseInt(props.TABLEAU_VENTE_COLONNE_DATE),
          Number.parseInt(props.TABLEAU_VENTE_PREMIERE_LIGNE)
        );
        checkboxColumn = Number(props.TABLEAU_VENTE_COLONNE_CHECKBOX);
      }
      else{
        addEntryLineToGlobalTable(
          props.NOM_FEUILLET_SORTIE, 
          props.TABLEAU_SORTIES_GLOBALES_RANGE, 
          entryLineToAdd, 
          id, 
          Number.parseInt(props.TABLEAU_SORTIES_GLOBALES_COLONNE_ID), 
          Number.parseInt(props.TABLEAU_SORTIES_GLOBALES_COLONNE_DATE),
          Number.parseInt(props.TABLEAU_SORTIES_GLOBALES_PREMIERE_LIGNE)
        );
        checkboxColumn = Number(props.TABLEAU_SORTIE_IND_COLONNE_CHECKBOX);
      }

      sheet.getRange(row, checkboxColumn).insertCheckboxes().setValue(false);
    }
    else{
      if(sizeRow ===10){
        existingID = sheet.getRange(row, Number.parseInt(props.TABLEAU_VENTE_COLONNE_ID)).getValue();
        updateEntryLineToGlobalTable(props.NOM_FEUILLET_VENTE,entryLineToAdd, existingID, props.RANGE_VENTES_GLOBALES_ID);
      }
      else{
        existingID = sheet.getRange(row, Number.parseInt(props.TABLEAU_SORTIE_IND_COLONNE_ID)).getValue();
        updateEntryLineToGlobalTable(props.NOM_FEUILLET_SORTIE,entryLineToAdd, existingID, props.RANGE_SORTIES_GLOBALES_ID);
      }
    }
  }
  catch(err){
    ui.alert(`checkIsNecessaryInfoToLaunchEntryLine : Erreur, impossible de créer un ID, ou d'ajouter la ligne dans le tableau global : ${err}`);
  }
}



function checkIfEveryLineOfIndividualTableIsInGlobalTable(
  senderSheet,
  senderDataRange,
  recipientSheet,
  recipientDataRange,
  senderIdColIndex,
  recipientIdColIndex
){
  const senderValues = senderSheet.getRange(senderDataRange).getValues();
  const recipientRange = recipientSheet.getRange(recipientDataRange);
  const recipientValues = recipientRange.getValues();

  const recipientIDs = new Set();
  recipientValues.forEach(row => {
    const id = row[recipientIdColIndex];
    if (id) recipientIDs.add(id);
  });


  const rowsToInsert = [];

  senderValues.forEach(row => {
    const id = row[senderIdColIndex];
    if (!id) return;
    if (!recipientIDs.has(id)) {
      rowsToInsert.push(row);
      recipientIDs.add(id);
    }
  });

  if (rowsToInsert.length === 0) return;


  let insertIndex = recipientValues.findIndex(row => !row[recipientIdColIndex]);

  if (insertIndex === -1) {
    insertIndex = recipientValues.length;
  }


  recipientSheet
    .getRange(
      recipientRange.getRow() + insertIndex,
      recipientRange.getColumn(),
      rowsToInsert.length,
      rowsToInsert[0].length
    )
    .setValues(rowsToInsert);
}

function SOMMESI(rangeNom, nom, rangeHeure) {
  const properties = PropertiesService.getScriptProperties();
  const props = properties.getProperties();
  nom = (Array.isArray(nom) ? nom[0][0] : nom).trim();
  const patrons = String(props.PATRONS)
    .split("|")
    .map(p => p.trim());

  nom = String(nom).trim();

  if (patrons.includes(nom) && props.EN_REUNION) {
    let randomHour = getRandomInt(25, 40);
    let randomMinute = getRandomInt(0, 59);

    if(!properties.getProperty(`heure-${(nom.split(" ")[0]).toLowerCase()}`)){
      properties.setProperty(`heure-${(nom.split(" ")[0]).toLowerCase()}`, `${String(randomHour).padStart(2,"0")}:${String(randomMinute).padStart(2,"0")}`);
    }
    
    return properties.getProperty(`heure-${(nom.split(" ")[0]).toLowerCase()}`);
  }
  else if(nom.length > 0){
    let totalMinutes = 0;

    for(let i = 0; i < rangeNom.length; i++){
      let nameCell = String(rangeNom[i][0]).trim();
      let hourCell = rangeHeure[i][0];

      if(nameCell === nom.trim()){
        hours = hourCell.getHours();

        minutes = hourCell.getMinutes();

        totalMinutes += hours * 60 + minutes;
      }
    }

    const finalHours = Math.floor(totalMinutes / 60);
    const finalMinutes = totalMinutes % 60;

    return `${String(finalHours).padStart(2,"0")}:${String(finalMinutes).padStart(2,"0")}`;
  }
  else return "00:00";
}

function changeReunion(name, hour) {
  PropertiesService.getScriptProperties().setProperty(`heure-${name}`, `${hour}`);
}

function getRandomInt(min, max) {
  min = Math.ceil(min);
  max = Math.floor(max);
  return Math.floor(Math.random() * (max - min)) + min;
}

function getTotalForEachEmployee(){
  const props = PropertiesService.getScriptProperties().getProperties();

  const ui = SpreadsheetApp.getUi();

  const activeSheet = SpreadsheetApp.getActiveSpreadsheet();
  const salesSheet = activeSheet.getSheetByName(props.NOM_FEUILLET_VENTE);

  const tableRange = salesSheet.getRange(props.RANGE_TABLEAU_VENTES_GLOBALES_SANS_ID);

  let roveil = "Roveil Minrosa";
  let cal = "Cal Grett";
  let louise = "Louise Martinez";
  let regis = "Régis Montout";
  let thomas = "Thomas Whyat";
  let thor = "Thor Jarlsson";
  let adriana = "Adriana Guzman";
  let jake = "Jake Martins";
  let nannunq = "Nannunq Uaq";

  let sumRoveil = 0, 
  sumCal = 0, 
  sumLouise = 0, 
  sumRegis = 0, 
  sumThomas = 0, 
  sumThor = 0, 
  sumAdriana = 0,
  sumJake = 0,
  sumNannunq = 0;


  try{
    for(let i = 0; i < tableRange.getNumRows(); i++){
      const data = tableRange.getValues();
      if(data[i][2] == roveil)
        sumRoveil += Number(data[i][8]);

      else if(data[i][2] == cal)
        sumCal += Number(data[i][8]);

      else if(data[i][2] == louise)
        sumLouise += Number(data[i][8]);

      else if(data[i][2] == regis)
        sumRegis += Number(data[i][8]);

      else if(data[i][2] == thomas)
        sumThomas += Number(data[i][8]);

      else if(data[i][2] == thor)
        sumThor += Number(data[i][8]);

      else if(data[i][2] == adriana)
        sumAdriana += Number(data[i][8]);

      else if(data[i][2] == jake)
        sumJake += Number(data[i][8]);

      else if(data[i][2] == nannunq)
        sumNannunq += Number(data[i][8]);
    }
  }
  catch(err){
    ui.alert(`getTotalForEachEmployee : ${err}`);
  }

  ui.alert(`
  Montant des ventes par employé :
  Louise : $${Number.parseFloat(sumLouise).toFixed(2)},
  Cal : $${Number.parseFloat(sumCal).toFixed(2)},
  Roveil : $${Number.parseFloat(sumRoveil).toFixed(2)},
  Régis : $${Number.parseFloat(sumRegis).toFixed(2)},
  Thomas : $${Number.parseFloat(sumThomas).toFixed(2)},
  Thor : $${Number.parseFloat(sumThor).toFixed(2)},
  Adriana : $${Number.parseFloat(sumAdriana).toFixed(2)},
  Jake : $${Number.parseFloat(sumJake).toFixed(2)},
  Nannunq : $${Number.parseFloat(sumNannunq).toFixed(2)},
  `);

}

function getEveryRoleThatCanDeliver(){
  const props = PropertiesService.getScriptProperties().getProperties();
  const ui = SpreadsheetApp.getUi();

  var registreSheet;
  var allEmployeeThatHaveAccess = [];

  try{
     var activeSpreadsheet = SpreadsheetApp.getActiveSpreadsheet();
     registreSheet = activeSpreadsheet.getSheetByName(props.NOM_FEUILLET_REGISTRE);
  }
  catch(err){
    ui.alert(`getEveryRoleThatCanDeliver : Impossible de récupérer le feuillet ${registreSheet} (Registre) ${err}`)
  }

  try{
    var allRolesThatCanDeliver = props.EMPLOYES_POUVANT_COMMANDER;
    var allRoles = [];
    allRolesThatCanDeliver = allRolesThatCanDeliver.split("|").map(item =>{
      allRoles.push(item);
    });
    var registreRange = registreSheet.getRange(props.RANGE_REGISTRE);
    var registreData = registreRange.getValues();
    for(let i = 0; i < registreRange.getNumRows(); i++){
      var dataRow = registreData[i];
      var role = dataRow[2];
      var employee = dataRow[0];
      for(let j = 0; j < allRoles.length; j++){
        if(role === allRoles[j]){
          allEmployeeThatHaveAccess.push(employee.replace(" ", "-"))
        }
      }
    }
  }
  catch(err){
    ui.alert(`getEveryRoleThatCanDeliver : Impossible de récupérer les rôles ayant accès aux commandes ${err}`)
  }

  return allEmployeeThatHaveAccess;
}