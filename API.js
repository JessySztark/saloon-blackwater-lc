function sendToAPI(data){
  const props = PropertiesService.getScriptProperties().getProperties();
  let ui = SpreadsheetApp.getUi();
  var apiURL = props.API_POST;

  var options = {
    method: 'post',
    contentType: 'application/json',
    payload : data
  };

  try{
    var response = UrlFetchApp.fetch(apiURL, options);
    var res = JSON.parse(response.getContentText());
    var urlOfImage = props.API + res['filePath'];
    PropertiesService.getScriptProperties().setProperty("billURL",urlOfImage);
    drawBillImage();
  }
  catch(err){
    ui.alert(`sendToAPI : Impossible de contacter l'API : ${err}`);
  }
}

function submitCustomerForm(formData){
  // formData = {civilite, firstname, lastname, companyname, companybusiness, town}
  let ui = SpreadsheetApp.getUi();
  
  const tempData = JSON.parse(PropertiesService.getUserProperties().getProperty('productsData'));
  
  const dataToSend = {
    ...tempData,
    customer: formData
  };

  PropertiesService.getUserProperties().deleteProperty('productsData');

  try{
    sendToAPI(JSON.stringify(dataToSend, null, 2));
  }
  catch(err){
    ui.alert(`submitCustomerForm : Impossible de contacter l'API : ${err}`)
  }
}