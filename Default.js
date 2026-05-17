function onEdit(e) { // fonction qui se lance à l'édition d'une case (e)
  try{
    if (!e || !e.range) {
      return;
    }

    let range = e.range; // Fourchette de cellules (exemple : si on prend A1:B2)

    let col = range.getColumn();
    let row = range.getRow();
    let sheet = e.range.getSheet();
    let sheetName = sheet.getName();

    const props = PropertiesService.getScriptProperties().getProperties();
    let ui = SpreadsheetApp.getUi();

    const firstRowExcluded = Number(props.TABLEAU_VENTE_PREMIERE_LIGNE_EXCLUE);

    const nameSheetSale = props.NOM_FEUILLET_VENTE;
    const nameSheetPurchase = props.NOM_FEUILLET_ACHAT;
    const nameSheetExit = props.NOM_FEUILLET_SORTIE;
    const nameSheetDeliveries = props.NOM_FEUILLET_COMMANDES;

    const firstColumnExcludedSales = Number(props.TABLEAU_VENTE_PREMIERE_COLONNE_EXCLUE);
    const lastColumnSales = Number(props.TABLEAU_VENTE_DERNIERE_COLONNE_INCLUSE);

    const dateColumnSales = Number(props.TABLEAU_VENTE_COLONNE_DATE);
    const productColumnSales = Number(props.TABLEAU_VENTE_COLONNE_PRODUIT);
    const nameColumnSales = Number(props.TABLEAU_VENTE_COLONNE_NOM);
    const quantityColumnSales = Number(props.TABLEAU_VENTE_COLONNE_QUANTITE);
    const checkboxColumnSales = Number(props.TABLEAU_VENTE_COLONNE_CHECKBOX);

    const dateColumnSorties = Number.parseInt(props.TABLEAU_SORTIE_IND_COLONNE_DATE);
    const productColumnSorties = Number.parseInt(props.TABLEAU_SORTIE_IND_COLONNE_PRODUIT);
    const nameColumnSorties = Number.parseInt(props.TABLEAU_SORTIE_IND_COLONNE_SORTIE_PAR);
    const quantityColumnSorties = Number.parseInt(props.TABLEAU_SORTIE_IND_COLONNE_QUANTITE);
    const checkboxColumnSorties = Number.parseInt(props.TABLEAU_SORTIE_IND_COLONNE_CHECKBOX);

    const checkboxDeliveredColumn = Number.parseInt(props.COMMANDES_IND_COLONNE_CHECKBOX_RECUE);
    const checkboxModifyDeliveryColumn = Number.parseInt(props.COMMANDES_IND_COLONNE_CHECKBOX_MODIFIER);
    const checkboxBoughtColumn = Number.parseInt(props.COMMANDES_IND_COLONNE_CHECKBOX_PAYEE);

    const isIndividual = sheetName.includes("-");
    const isMainSheet = new Set([nameSheetSale, nameSheetPurchase, nameSheetExit]).has(sheetName);

    if(sheetName === nameSheetDeliveries){
      if(col < props.COMMANDES_GLOBALES_PREMIERE_COLONNE) return;
      if(col > props.COMMANDES_GLOBALES_DERNIERE_COLONNE) return;
      if(!e.value) return;
      
      if(row === Number.parseInt(props.COMMANDES_GLOBALES_LIGNE_CHECKBOX_RECEPTION)){
        let timestamp = getOnlyDayDate();
        sheet.getRange(Number.parseInt(props.COMMANDES_GLOBALES_LIGNE_DATE_RECEPTION), col).setValue(timestamp);
      }

      if(row === Number.parseInt(props.COMMANDES_GLOBALES_LIGNE_NOM_ENTREPRISE)){
        let timestamp = getOnlyDayDate();
        let timeCell = sheet.getRange(Number.parseInt(props.COMMANDES_GLOBALES_LIGNE_DATE_COMMANDE), col);
        if(timeCell.isBlank())
          timeCell.setValue(timestamp);
        else
          timeCell.clearContent();
        let id = generateID();
        let idCell = sheet.getRange(Number.parseInt(props.COMMANDES_GLOBALES_LIGNE_ID), col);
        if(idCell.isBlank())
          idCell.setValue(id);
        else
          idCell.clearContent();
      }
    }

    if(isIndividual || isMainSheet){
      if(row < firstRowExcluded) return;
      // Applique la date automatiquement dans les pages "Achat" et "Vente" et toutes les pages de ventes individuelles au bon endroit
      if(
        (
          firstColumnExcludedSales < col 
          && 
          col <= lastColumnSales
        )
        &&
        (
          Number.parseInt(props.TABLEAU_VENTE_IND_PREMIERE_LIGNE) <= row
          &&
          row <= Number.parseInt(props.TABLEAU_VENTE_IND_DERNIERE_LIGNE)
        )
      ){
        let timestamp = getOnlyDayDate();
        sheet.getRange(row, dateColumnSales).setValue(timestamp);
      }

      if(
        (
          productColumnSorties <= col 
          && 
          col <= quantityColumnSorties
        ) 
        && 
        (
          Number.parseInt(props.TABLEAU_SORTIE_IND_PREMIERE_LIGNE) <= row 
          && 
          row <= Number.parseInt(props.TABLEAU_SORTIE_IND_DERNIERE_LIGNE)
        )
      ){
        let timestamp = getOnlyDayDate();
        sheet.getRange(row, dateColumnSorties).setValue(timestamp);
      }
    }

    const nameSheetHeures = props.NOM_FEUILLET_HEURE;
    const nameColumnHours = Number(props.TABLEAU_HEURE_DE_TRAVAIL_COLONNE_NOM);
    const dateColumnHours = Number(props.TABLEAU_HEURE_DE_TRAVAIL_COLONNE_DATE);
    const entryCheckboxColumnHours = Number(props.TABLEAU_HEURE_DE_TRAVAIL_COLONNE_ENTREE_CHECKBOX);
    const exitCheckboxColumnHours = Number(props.TABLEAU_HEURE_DE_TRAVAIL_COLONNE_SORTIE_CHECKBOX);
    
    if(sheetName === nameSheetHeures){
      // Applique la date automatiquement dans la page "Heures de travail"
      let entryCell = sheet.getRange(row, entryCheckboxColumnHours);
      let exitCell = sheet.getRange(row, exitCheckboxColumnHours);
      if(col === nameColumnHours && e.value) {
        sheet.getRange(row, dateColumnHours).setValue(getOnlyDayDate());
        entryCell.insertCheckboxes();
        exitCell.insertCheckboxes();
        // Case à cocher pour ajouter automatiquement l'heure d'arrivée
      }
      else if(col === nameColumnHours && !e.value){
        sheet.getRange(row,dateColumnHours,1,3).clearContent();
        entryCell.removeCheckboxes();
        exitCell.removeCheckboxes();
        // Case à cocher pour ajouter automatiquement l'heure de sortie
      }
      
      // Si les cases sont cochées, on ajoute l'heure
      if (col === entryCheckboxColumnHours){
        if(e.value === "TRUE"){ 
          sheet.getRange(row,col).setValue(getHoursAndMinutes())
          onOpenSaleSheet(sheet.getRange(row, nameColumnHours).getValue());
        };
      }

      if (col === exitCheckboxColumnHours){
        if(e.value === "TRUE"){ 
          sheet.getRange(row,col).setValue(getHoursAndMinutes())
          let individualTableSheetName = sheet.getRange(row, nameColumnHours).getValue().toString().replace(" ", "-");
          let individualTableSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(individualTableSheetName);
          let globalSalesSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(props.NOM_FEUILLET_VENTE);
          checkIfEveryLineOfIndividualTableIsInGlobalTable(individualTableSheet,`${props.RANGE_VENTE_TABLEAU}`,globalSalesSheet,`${props.RANGE_TABLEAU_VENTES_GLOBALES}`,9,9);
          onCloseSaleSheet(sheet.getRange(row, nameColumnHours).getValue());
        };
      }
      
    }

    const firstRowIncluded = Number(props.TABLEAU_VENTE_PREMIERE_LIGNE_INCLUSE);

    const nameSheetResources = props.NOM_FEUILLET_REGISTRE;
    const rangeNameResources = props.RANGE_REGISTRE_NOM;

    if (isIndividual){
      // Ajoute la formule de dropdown sur les produits dans le tableau de vente individuel
      var name = sheetName.split("-").join(" ");
      let rowData;
      let productColumn, nameColumn, dateColumn;
      var sizeRow = 0;
      
      if(e.value){
        if(
          (
            (
              Number.parseInt(props.TABLEAU_VENTE_IND_PREMIERE_LIGNE) <= row 
              && 
              row <= Number.parseInt(props.TABLEAU_VENTE_IND_DERNIERE_LIGNE)
            )
            &&
            (
              Number.parseInt(props.TABLEAU_VENTE_COLONNE_DATE) <= col 
              && 
              col <= Number.parseInt(props.TABLEAU_VENTE_COLONNE_CHECKBOX)
            )
          ) ||
          (
            (
              Number.parseInt(props.TABLEAU_SORTIE_IND_PREMIERE_LIGNE) <= row 
              && 
              row <= Number.parseInt(props.TABLEAU_SORTIE_IND_DERNIERE_LIGNE)
            )
            &&
            (
              Number.parseInt(props.TABLEAU_SORTIE_IND_COLONNE_DATE) <= col 
              && 
              col <= Number.parseInt(props.TABLEAU_SORTIE_IND_COLONNE_CHECKBOX)
            )
          )
        ){
          if(dateColumnSales <= col && col <= quantityColumnSales){
            productColumn = productColumnSales;
            nameColumn = nameColumnSales;
            dateColumn = dateColumnSales;
            sizeRow = 10;
          }
          else if(dateColumnSorties <= col && col <= quantityColumnSorties){
            productColumn = productColumnSorties;
            nameColumn = nameColumnSorties;
            dateColumn = dateColumnSorties;
            sizeRow = 8;
          }
          if(col === productColumnSales || col === productColumnSorties){
            sheet.getRange(row,nameColumn).setValue(name);
          }
        
          const cache = CacheService.getScriptCache();
          let cached = cache.get(nameSheetResources);
          let namesData, namesColorData;

          if (cached) {
            const parsed = JSON.parse(cached);
            namesData = parsed.names;
            namesColorData = parsed.colors;
          } else {
            const registreSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(nameSheetResources);
            const data = registreSheet.getRange(rangeNameResources);

            namesData = data.getValues();
            namesColorData = data.getBackgrounds();

            cache.put(nameSheetResources, JSON.stringify({
              names: namesData,
              colors: namesColorData
            }), 300);
          }
          // Pour chaque employé inscrit dans les registres, on récupère le nom et la couleur. 
          // Dans le tableau individuel, si l'employé inscrit est aussi inscrit dans les registres, on applique sa couleur
          const employee = sheet.getRange(row, nameColumn).getValue();
          const map = new Map(namesData.map((r, i) => [r[0], namesColorData[i][0]]));
          const color = map.get(employee);
          sheet.getRange(row,dateColumn,1,sizeRow).setBackground(color);

          rowData = sheet.getRange(row, dateColumn, 1, sizeRow).getValues();

          checkIsNecessaryInfoToLaunchEntryLine(sheet, row, rowData, sizeRow);

          if((col === checkboxColumnSales && e.value === "TRUE") || (col === checkboxColumnSorties && e.value === "TRUE")){
            sheet.getRange(row, col).setBackground("#70B7FA");
          }
          else if((col === checkboxColumnSales && e.value === "FALSE") || (col === checkboxColumnSorties && e.value === "FALSE")){
            sheet.getRange(row, checkboxColumnSales).setBackground("#ffffff");
          }
        }
        // ---Commandes---
        if(
          (
            Number.parseInt(props.COMMANDES_IND_PREMIERE_LIGNE_TABLEAU) <= row 
            && 
            row <= Number.parseInt(props.COMMANDES_IND_DERNIERE_LIGNE_TABLEAU)
          )
          && e.value === "TRUE"
        ){
          try{
            let timestamp = getOnlyDayDate();
            if(col === checkboxDeliveredColumn){
              validateDeliveredORPaidDelivery(sheet, row, nameSheetDeliveries, Number.parseInt(props.COMMANDES_GLOBALES_LIGNE_CHECKBOX_RECEPTION), col, true);
              SpreadsheetApp.getActiveSpreadsheet().getSheetByName(nameSheetDeliveries).getRange(Number.parseInt(props.COMMANDES_GLOBALES_LIGNE_DATE_RECEPTION), col).setValue(timestamp);
            }
            else if(col === checkboxBoughtColumn){
              validateDeliveredORPaidDelivery(sheet, row, nameSheetDeliveries, Number.parseInt(props.COMMANDES_GLOBALES_LIGNE_CHECKBOX_PAYEE), col, true);
            }

            if(sheet.getRange(row, checkboxDeliveredColumn).getValue() === true && sheet.getRange(row, checkboxBoughtColumn).getValue() === true){
              
              // Remplacer tout ça par "addEntryLineToGlobalTable" call vvvvvvvv 
              
              var lastRowOfPurchaseTable = getLastRowEnteredInATable(
                nameSheetPurchase, 
                props.ACHAT_TABLEAU_DEDUCTIBLE_RANGE, 
                Number.parseInt(props.ACHAT_TABLEAU_DEDUCTIBLE_COLONNE_ID_PRODUCT), 
                Number.parseInt(props.ACHAT_TABLEAU_DEDUCTIBLE_COLONNE_DATE),
                Number.parseInt(props.ACHAT_TABLEAU_DEDUCTIBLE_PREMIERE_LIGNE)
              );

              var activePurchaseSheet = SpreadsheetApp.getActiveSpreadsheet();
              var purchaseSheet = activePurchaseSheet.getSheetByName(nameSheetPurchase);

              let productStr = sheet.getRange(row, Number.parseInt(props.COMMANDES_IND_COLONNE_PRODUIT)).getValue();
              const products = productStr.split("|").map(item => {
                const [name, value] = item.split(":");
                return {
                  date : getOnlyDayDate(),
                  name: name.trim(),
                  value : Number(value.trim())
                };
              })
              let idOfDelivery = sheet.getRange(row, Number.parseInt(props.COMMANDES_IND_COLONNE_ID)).getValue();

              for(let i = 0; i < products.length; i++){
                let rowIndex = lastRowOfPurchaseTable+1+i;
                // À améliorer
                purchaseSheet.getRange(
                  rowIndex,
                  Number.parseInt(props.ACHAT_TABLEAU_DEDUCTIBLE_COLONNE_DATE)
                ).setValue(products[i].date);

                purchaseSheet.getRange(
                  rowIndex,
                  Number.parseInt(props.ACHAT_TABLEAU_DEDUCTIBLE_COLONNE_PRODUIT)
                ).setValue(products[i].name);

                purchaseSheet.getRange(
                  rowIndex,
                  Number.parseInt(props.ACHAT_TABLEAU_DEDUCTIBLE_COLONNE_QUANTITE)
                ).setValue(products[i].value);

                purchaseSheet.getRange(
                  rowIndex,
                  Number.parseInt(props.ACHAT_TABLEAU_DEDUCTIBLE_COLONNE_QUANTITE)
                ).setValue(products[i].value);

                purchaseSheet.getRange(
                  rowIndex,
                  Number.parseInt(props.ACHAT_TABLEAU_DEDUCTIBLE_COLONNE_ID_PRODUCT)
                ).setValue(generateID());

                purchaseSheet.getRange(
                  rowIndex,
                  Number.parseInt(props.ACHAT_TABLEAU_DEDUCTIBLE_COLONNE_ID_DELIVERY)
                ).setValue(idOfDelivery);
              }
            }
          }
          catch(err){
            ui.alert(`${err}`);
          }
        }
        if(
          (
            Number.parseInt(props.COMMANDES_IND_PREMIERE_LIGNE_TABLEAU) <= row 
            && 
            row <= Number.parseInt(props.COMMANDES_IND_DERNIERE_LIGNE_TABLEAU)
          )
          && e.value === "FALSE"
        ){
          try{
            let timestamp = getOnlyDayDate();
            if(col === checkboxDeliveredColumn){
              validateDeliveredORPaidDelivery(sheet, row, nameSheetDeliveries, Number.parseInt(props.COMMANDES_GLOBALES_LIGNE_CHECKBOX_RECEPTION), col, false);
              SpreadsheetApp.getActiveSpreadsheet().getSheetByName(nameSheetDeliveries).getRange(Number.parseInt(props.COMMANDES_GLOBALES_LIGNE_DATE_RECEPTION), col).setValue(timestamp);
            }
            else if(col === checkboxBoughtColumn){
              validateDeliveredORPaidDelivery(sheet, row, nameSheetDeliveries, Number.parseInt(props.COMMANDES_GLOBALES_LIGNE_CHECKBOX_PAYEE), col, false);
              //clearLineOfDelivery(sheet, row, Number.parseInt(props.COMMANDES_IND_COLONNE_ENTREPRISE), Number.parseInt(props.COMMANDES_IND_COLONNE_ID));
            }
          }
          catch(err){
            ui.alert(`${err}`);
          }
        }
      }
    }
  }
  catch(error){
    ui.alert(`onEdit : ${err}`)
  }
}

function onOpen(e){
  initPropertyServicesVariables();
  let ui = SpreadsheetApp.getUi();

  var employeesAllowed = getEveryRoleThatCanDeliver();

  ui.createMenu('Vente')
  .addItem('Additionner les lignes sélectionnées', 'launchUIAddUpSale')
  .addSeparator()
  .addItem('Supprimer les lignes sélectionnées', 'launchUIDeleteSale')
  .addSeparator()
  .addItem('Faire une facture', 'launchUIFactureSale')
  .addToUi();

  ui.createMenu('Sortie')
  .addItem('Additionner les lignes sélectionnées', 'launchUIAddUpSortie')
  .addSeparator()
  .addItem('Supprimer les lignes sélectionnées', 'launchUIDeleteSortie')
  .addToUi();

  ui.createMenu('Commandes')
  .addItem('Ajouter une commande', 'addDelivery')
  .addSeparator()
  .addItem('Retirer une commande', 'removeDelivery')
  .addSeparator()
  .addItem('Modifier une commande', 'modifyDelivery')
  .addToUi();

  ui.createMenu('Administration')
  .addSubMenu(
    SpreadsheetApp.getUi()
    .createMenu('Gérer les employés')
    .addItem('Ajouter un employé', 'addEmployee')
    .addSeparator()
    .addItem('Retirer un employé', 'deleteEmployee')
  )
  .addSubMenu(
    SpreadsheetApp.getUi()
    .createMenu('Fin de semaine')
    .addItem('Dupliquer le document', 'duplicateSpreadsheet')
    .addSeparator()
    .addItem('Renouvellement du document', 'recreateDoc')
    .addSeparator()
    .addItem('Lancer une réunion', 'changePropertyService')
  )
  .addSeparator()
  .addItem('Changer le mot de passe', 'changePassword')
  .addToUi();
  

  ui.createMenu('Commandes')
    .addItem("Ajouter une commande", "addDelivery")
    .addToUi();
}

function launchUIAction(){
  let ui = SpreadsheetApp.getUi();
  try{
    let response = ui.prompt("Quel employé ? (format : Prénom Nom)").getResponseText();
    const parts = response.trim().split(" ");
    const firstname = parts[0]
      ? parts[0].charAt(0).toUpperCase() + parts[0].slice(1)
      : "";
    const lastname = parts[1]
      ? parts[1].charAt(0).toUpperCase() + parts[1].slice(1)
      : "";

    const thirdName = parts[2]
      ? parts[2].charAt(0).toUpperCase() + parts[2].slice(1)
      : "";
    const sheetName = [firstname, lastname, thirdName]
      .filter(Boolean)
      .join("-");
    return sheetName;
  }
  catch(err){
    ui.alert(`launchUIAction : Nom introuvable : ${err}`);
  }
}

function recreateDoc(){
  let ui = SpreadsheetApp.getUi();
  if(checkPassword()){
      try{
        clearTables();
        changeDaysRecapitulatif();
      }
      catch(err){
        ui.alert(`recreateDoc : Erreur impossible de vider le document, ou changer les dates : ${err}`)
      }
  }
}

function changePropertyService(){
  let ui = SpreadsheetApp.getUi();
  let name = ui.prompt("Nom : ").getResponseText();
  let hour = ui.prompt("Heure (hh:mm format) : ").getResponseText();

  changeReunion(name, hour);
}

function changeDaysRecapitulatif(){
  const props = PropertiesService.getScriptProperties().getProperties();
  let ui = SpreadsheetApp.getUi();

  let recapitulatifSheetName = props.NOM_FEUILLET_RECAPITULATIF;

  var activeSpreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var sheetRecapitulatif = activeSpreadsheet.getSheetByName(recapitulatifSheetName);

  sheetRecapitulatif.getRange(props.LIBELLE_TITRE_CELLULE_RECAPITULATIF).setValue(props.LIBELLE_TITRE_RECAPITULATIF + " " + getNextWeekNumber() + "- du " + getOnlyDayDate() + " au " + getNextSundayDate());

  var tableDeductibleExpansesRange = sheetRecapitulatif.getRange(
    Number.parseInt(props.TABLEAU_DEPENSES_DEDUCTIBLES_RECAPITULATIF_PREMIERE_LIGNE),
    Number.parseInt(props.TABLEAU_DEPENSES_DEDUCTIBLES_RECAPITULATIF_COLONNE_DATE),
    Number.parseInt(props.TABLEAU_DEPENSES_DEDUCTIBLES_RECAPITULATIF_DERNIERE_LIGNE)-Number.parseInt(props.TABLEAU_DEPENSES_DEDUCTIBLES_RECAPITULATIF_PREMIERE_LIGNE)+1,
    Number.parseInt(props.TABLEAU_DEPENSES_DEDUCTIBLES_RECAPITULATIF_COLONNE_MONTANT)-Number.parseInt(props.TABLEAU_DEPENSES_DEDUCTIBLES_RECAPITULATIF_COLONNE_DATE)+1
  );
  var tableDeductibleExpansesValues = tableDeductibleExpansesRange.getValues();

  for(let i = 0; i < tableDeductibleExpansesRange.getNumRows(); i++){
    var rowData = tableDeductibleExpansesValues[i];
    if(!tableDeductibleExpansesValues[0][i])
      break;
    sheetRecapitulatif.getRange(Number.parseInt(props.TABLEAU_DEPENSES_DEDUCTIBLES_RECAPITULATIF_PREMIERE_LIGNE)+i,Number.parseInt(props.TABLEAU_DEPENSES_DEDUCTIBLES_RECAPITULATIF_COLONNE_DATE)).setValue(getNextSundayDate());
  }

  var tableNonDeductibleExpansesRange = sheetRecapitulatif.getRange(
    Number.parseInt(props.TABLEAU_DEPENSES_NON_DEDUCTIBLES_RECAPITULATIF_PREMIERE_LIGNE),
    Number.parseInt(props.TABLEAU_DEPENSES_NON_DEDUCTIBLES_RECAPITULATIF_COLONNE_DATE),
    Number.parseInt(props.TABLEAU_DEPENSES_NON_DEDUCTIBLES_RECAPITULATIF_DERNIERE_LIGNE)-Number.parseInt(props.TABLEAU_DEPENSES_NON_DEDUCTIBLES_RECAPITULATIF_PREMIERE_LIGNE)+1,
    Number.parseInt(props.TABLEAU_DEPENSES_NON_DEDUCTIBLES_RECAPITULATIF_COLONNE_MONTANT)-Number.parseInt(props.TABLEAU_DEPENSES_NON_DEDUCTIBLES_RECAPITULATIF_COLONNE_DATE)+1
  );
  var tableNonDeductibleExpansesValues = tableNonDeductibleExpansesRange.getValues();

  for(let i = 0; i < tableNonDeductibleExpansesRange.getNumRows(); i++){
    var rowData = tableNonDeductibleExpansesValues[i];
    if(!tableNonDeductibleExpansesValues[0][i])
      break;
    sheetRecapitulatif.getRange(Number.parseInt(props.TABLEAU_DEPENSES_NON_DEDUCTIBLES_RECAPITULATIF_PREMIERE_LIGNE)+i,Number.parseInt(props.TABLEAU_DEPENSES_NON_DEDUCTIBLES_RECAPITULATIF_COLONNE_DATE)).setValue(getNextSundayDate());
  }
}
