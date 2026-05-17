function getFullDate(){ // Récupère la date à l'instant T (format 01/01/1902 10:32)
  const props = PropertiesService.getScriptProperties().getProperties();
  const gap = Number(props.GAP_DATE);
  const now = new Date();
  const fakeYear = now.getFullYear() - gap;

  return Utilities.formatDate(
    new Date(fakeYear, now.getMonth(), now.getDate(), now.getHours(), now.getMinutes()),
    `${props.GMT}`,
    `${props.DATE_JOURS_MOIS_ANNEE_HEURES_MINUTES}`
  );
}

function getOnlyDayDate() { // Récupère la date à l'instant T (format 01/01/1902)
  const props = PropertiesService.getScriptProperties().getProperties();
  const gap = Number(props.GAP_DATE);
  const now = new Date();
  const fakeYear = now.getFullYear() - gap;

  return Utilities.formatDate(
    new Date(fakeYear, now.getMonth(), now.getDate()),
    `${props.GMT}`,
    `${props.DATE_JOURS_MOIS_ANNEE}`
  );
}

function getNextSundayDate() { // Récupère la date du prochain dimanche (format 01/01/1902)
  let ui = SpreadsheetApp.getUi();
  const props = PropertiesService.getScriptProperties().getProperties();
  try{
    const gap = Number(props.GAP_DATE);
    const now = new Date();
    const fakeYear = now.getFullYear() - gap;

    const nextSundayModulo = getDayOfTheWeekModulo(0, now);

    const nextSunday = new Date(
      fakeYear, 
      now.getMonth(), 
      now.getDate() + nextSundayModulo
    );

    const nextSundayDate = Utilities.formatDate(
      nextSunday,
      `${props.GMT}`,
      `${props.DATE_JOURS_MOIS_ANNEE}`
    );

    return nextSundayDate;
  }
  catch(err){
    ui.alert(`getNextSundayDate : Impossible de récupérer la date du prochain dimanche : ${err}`)
  }
}

function getDayOfTheWeekModulo(day, date){
  let ui = SpreadsheetApp.getUi();
  try{
    const currentDate = (date instanceof Date) ? new Date(date) : new Date();
    // day in modulo format (Sunday = 0, Monday = 1, Tuesday = 2, ..., Saturday = 6)

    let daysToNextDayEntered = 0;

    if(day < currentDate.getDay()) 
      daysToNextDayEntered = (day - currentDate.getDay() + 7) % 7 || 7;
    else 
      daysToNextDayEntered = (day - currentDate.getDay()) % 7 || 7;

    return daysToNextDayEntered;
  }
  catch(err){
    ui.alert(`getDayOfTheWeekModulo : Impossible de récupérer le modulo du jour sélectionné : ${err}`)
  }
}

function getHoursAndMinutes(){
  const props = PropertiesService.getScriptProperties().getProperties();
  const gap = Number(props.GAP_DATE);
  const now = new Date();
  const fakeYear = now.getFullYear() - gap;
  
  return Utilities.formatDate(
    new Date(fakeYear, now.getMonth(), now.getDate(), now.getHours(), now.getMinutes()),
    `${props.GMT}`,
    `${props.DATE_HEURES_MINUTES}`
  );
}

function getNextWeekNumber(date) {
  let ui = SpreadsheetApp.getUi();
  try{
    const currentDate = (date instanceof Date) ? new Date(date) : new Date();

    const d = new Date(Date.UTC(
      currentDate.getFullYear(),
      currentDate.getMonth(),
      currentDate.getDate()
    ));

    const dayNum = d.getUTCDay() || 7;

    d.setUTCDate(d.getUTCDate() + 4 -dayNum);

    const yearStart = new Date(Date.UTC(d.getUTCFullYear(),0,1));

    const weekNum = Math.ceil(
      ((d - yearStart) / (24 * 3600 * 1000) +1)/7
    );
    return weekNum+1;
  }
  catch(err){
    ui.alert(`getDateWeek : Impossible de récupérer le numéro de la semaine souhaitée : ${err}`);
  }
}