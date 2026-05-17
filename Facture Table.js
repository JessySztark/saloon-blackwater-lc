function makeBillFormForLinesSelected(sheetName, table, idColumn, firstCell, a1NotationIDColumn, checkboxColumn, dateColumn, firstRow){
  const props = PropertiesService.getScriptProperties().getProperties();
  var activeSpreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = activeSpreadsheet.getSheetByName(sheetName);
  let ui = SpreadsheetApp.getUi();
  let rowsSelected;
  let products = [];
  let remise = false;

  let lastCellInTable = getLastRowEnteredInATable(sheetName, table, idColumn, dateColumn, firstRow);
  try{
    rowsSelected = processRowsSelected(sheetName, `${firstCell}:${a1NotationIDColumn}${Number(lastCellInTable)}`, checkboxColumn, dateColumn);
  }
  catch(err){
    ui.alert(`makeBillFormForLinesSelected : Impossible de sélectionner des lignes. Réessayer, en vous assurant que des lignes soient bien sélectionnées : ${err}`);
  }
  
  try{
    let rowData;
    for(let i = 0; i < rowsSelected.length; i++){
      rowData = rowsSelected[i]["data"]; 
      const hasRemise = rowData[5] === props.TABLEAU_VENTE_NOM_PARTENARIAT;
      if(hasRemise) remise = true;

      products.push({
        name: rowData[1],
        quantity: rowData[7],
        remise: {
          isit: remise,
          amount: Number(props.TABLEAU_VENTE_MONTANT_PARTENARIAT)
        },
        price: rowData[6]
      });
    }
  }
  catch(err){
    ui.alert(`makeBillFormForLinesSelected : Impossible d'envoyer des produits dans la PropertyServices : ${err}`);
  }
  
  try{
    PropertiesService.getUserProperties().setProperty('productsData', JSON.stringify({
      products: products,
      employee: sheet.getName().split("-").join(" "),
      remise: remise,
      pourcentimposable: Number(props.POURCENTAGE_IMPOSITION)
    }));
  }
  catch(err){
    ui.alert(`makeBillFormForLinesSelected : Impossible d'envoyer l'employé, la remise et le pourcentage imposable dans la PropertyServices : ${err}`);
  }

  try{
    const html = HtmlService.createHtmlOutputFromFile('CustomerForm')
      .setWidth(400)
      .setHeight(700);
    SpreadsheetApp.getUi().showModalDialog(html, 'Information du client');
  }
  catch(err){
    ui.alert(`makeBillFormForLinesSelected : Impossible d'afficher le formulaire HTML pour le client : ${err}`)
  }
}

function drawBillImage(){
  let ui = SpreadsheetApp.getUi();
  const props = PropertiesService.getScriptProperties();
  try{
    const url = props.getProperty('billURL');
  
    const template = HtmlService.createTemplateFromFile('drawBill');
    template.url = url;
  
    const html = template.evaluate()
      .setWidth(400)
      .setHeight(700);
  
    SpreadsheetApp.getUi().showModalDialog(html, 'Facture');
  }
  catch(err){
    ui.alert(`drawBillImage : Impossible d'afficher l'image de facture : ${err}`)
  }

}



function launchUIFactureSale(){
  let ui = SpreadsheetApp.getUi();
  const props = PropertiesService.getScriptProperties().getProperties();
  try{
    var sheetName = launchUIAction();
    makeBillFormForLinesSelected(
      sheetName, 
      props.RANGE_VENTE_TABLEAU, 
      Number(props.TABLEAU_VENTE_COLONNE_ID), 
      `${props.TABLEAU_VENTE_PREMIERE_CELLULE}`, 
      `${props.TABLEAU_VENTE_COLONNE_ANOTATION_ID}`,
      Number(props.TABLEAU_VENTE_COLONNE_CHECKBOX), 
      Number(props.TABLEAU_VENTE_COLONNE_DATE),
      Number.parseInt(props.TABLEAU_VENTE_PREMIERE_LIGNE)
    );
  }catch(err){
    ui.alert(`launchUIFacture : Nom introuvable, réessayer : ${err}`);
  }
}

