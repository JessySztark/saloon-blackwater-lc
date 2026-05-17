// Créer un nouveau mot de passe
function checkPassword(){
  let ui = SpreadsheetApp.getUi();
  const props = PropertiesService.getScriptProperties().getProperties();
  var apiURL = props.API_POST_PWD_CHECK;

  var password = ui.prompt('Sécurité', 'Mot de passe actuel : ', ui.ButtonSet.OK_CANCEL).getResponseText();
  var data = { "password" : password };

  var options = {
    method: 'post',
    contentType: 'application/json',
    payload : JSON.stringify(data)
  };

  try{
    var response = UrlFetchApp.fetch(apiURL, options);
    if (response.getResponseCode() === 200)
      return true;
    else
      return false;
  }
  catch(err){
    ui.alert(`Mot de passe incorrect.`);
  }
}

// Créer un nouveau mot de passe
function changePassword(){
  let ui = SpreadsheetApp.getUi();
  const props = PropertiesService.getScriptProperties().getProperties();
  var apiURL = props.API_POST_PWD_CHANGE;

  var check = checkPassword();

  try{
    if(check){
      var newPassword = ui.prompt('Sécurité', 'Nouveau mot de passe : ', ui.ButtonSet.OK_CANCEL).getResponseText();

      var data = { "password" : newPassword };

      var options = {
        method: 'post',
        contentType: 'application/json',
        payload : JSON.stringify(data)
      };

      var response = UrlFetchApp.fetch(apiURL, options);
      ui.alert(`${response}`);
    }
  }
  catch(err){
    ui.alert(`changePassword : Impossible de contacter l'API : ${err}`);
  }
}