function sumUpLinesSelected(sheetName, table, idColumn, firstCell, a1NotationIDColumn, checkboxColumn, dateColumn, totalAmountColumn, firstRow){
  let ui = SpreadsheetApp.getUi();
  var activeSpreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = activeSpreadsheet.getSheetByName(sheetName);
  let rowsSelected;

  let lastCellInTable = getLastRowEnteredInATable(sheetName, table, idColumn, dateColumn, firstRow);
  try{
    rowsSelected = processRowsSelected(sheetName, `${firstCell}:${a1NotationIDColumn}${Number(lastCellInTable)}`, checkboxColumn, dateColumn);
  }
  catch(err){
    ui.alert(`sumUpLinesSelected : Impossible de sélectionner des lignes. Réessayer, en vous assurant que des lignes soient bien sélectionnées : ${err}`);
  }

  let sum = 0;
  try{
    for(let i = 0; i < rowsSelected.length; i++){
      ui.alert(`${rowsSelected[i]} : ${rowsSelected[i]["data"]} : ${rowsSelected[i]["data"][totalAmountColumn]} : ${totalAmountColumn}`)
      sum += Number(rowsSelected[i]["data"][totalAmountColumn-dateColumn]);
    }
  }
  catch(err){
    ui.alert(`sumUpLinesSelected : Impossible de calculer : ${err}`);
  }
  ui.alert(`Montant : $${sum}`);
}

function launchUIAddUpSale(){
  let ui = SpreadsheetApp.getUi();
  const props = PropertiesService.getScriptProperties().getProperties();
  try{
    var sheetName = launchUIAction();
    sumUpLinesSelected(
      sheetName, 
      props.RANGE_VENTE_TABLEAU,
      Number(props.TABLEAU_VENTE_COLONNE_ID),
      `${props.TABLEAU_VENTE_PREMIERE_CELLULE}`, 
      `${props.TABLEAU_VENTE_COLONNE_ANOTATION_ID}`, 
      Number(props.TABLEAU_VENTE_COLONNE_CHECKBOX),
      Number(props.TABLEAU_VENTE_COLONNE_DATE),
      Number(props.TABLEAU_VENTE_DERNIERE_COLONNE_INCLUSE),
      Number.parseInt(props.TABLEAU_VENTE_PREMIERE_LIGNE)
    );
  }catch(err){
    ui.alert(`launchUIAddUp : Nom introuvable, réessayer : ${err}`);
  }
}

function launchUIAddUpSortie(){
  let ui = SpreadsheetApp.getUi();
  const props = PropertiesService.getScriptProperties().getProperties();
  try{
    var sheetName = launchUIAction();
    sumUpLinesSelected(
      sheetName,
      `${props.TABLEAU_SORTIE_IND_RANGE}`,
      Number.parseInt(props.TABLEAU_SORTIE_IND_COLONNE_ID),
      `${props.TABLEAU_SORTIE_IND_PREMIERE_CELLULE}`, 
      `${props.TABLEAU_SORTIE_IND_ANOTATION_ID}`, 
      Number.parseInt(props.TABLEAU_SORTIE_IND_COLONNE_CHECKBOX),
      Number.parseInt(props.TABLEAU_SORTIE_IND_COLONNE_DATE),
      Number.parseInt(props.TABLEAU_SORTIE_IND_COLONNE_MONTANT_TOTAL),
      Number.parseInt(props.TABLEAU_SORTIES_GLOBALES_PREMIERE_LIGNE)
    );
  }catch(err){
    ui.alert(`launchUIAddUp : Nom introuvable, réessayer : ${err}`);
  }
}

function modifyDelivery(){

}