function retrieveAdminLogs() 
{
  var userKey = 'all';
  var applicationName = 'admin';
  var optionalArgs = {
    maxResults: 100
  };
  var response = AdminReports.Activities.list(userKey, applicationName, optionalArgs);
  var activities = response.items;
  var orgSheet = SpreadsheetApp.openById(MASTER_SHEET_ID).getSheetByName("UsersOrgs")
  var orgs = orgSheet.getDataRange().getValues();
  var users = getCol(orgs, 0);
  var status, activity, events, org, adminOrg, name, position, result = [["","email","type","name","Parameter name","Parameter value","Org","time","IP Address"]];
  for (var i=0; i< activities.length; i++)
  {
    activity = activities[i];
    for (var j=0; j<activity.events.length; j++)
    {  
      org = "";
      status = "";
      if (activity.events[j].parameters[0].name == "USER_EMAIL") 
      {
        name = activity.events[j].parameters[0].value
        position = users.indexOf(name);
        if (position > -1) {org = orgs[position][2];}
        position = users.indexOf(activity.actor.email);
        if (position > -1 && org !="") 
        {
          adminOrg = orgs[position][2];
          if (adminOrg == org)
          {
            status = "APPROVED";
          } else {
            status = "INVALID";
          }
        } else {
          status = "UNKNOWN"; 
        }
      }
      result.push([status,activity.actor.email, activity.events[j].type, activity.events[j].name, activity.events[j].parameters[0].name, activity.events[j].parameters[0].value, org,activity.id.time, activity.ipAddress]);
    }  
  }
  var sheet = SpreadsheetApp.openById(MASTER_SHEET_ID).getSheetByName("Audit");
  if (!sheet) 
  {
    sheet = createSheet('Audit');
  }
  sheet.clearContents();
  sheet.getRange(1, 1, result.length, result[0].length).setValues(result);
  var debug = true;
  //AdminReports.Activities.list(userKey, applicationName, optionalArgs)
  //AdminReports.Activities.watch(resource, userKey, applicationName, optionalArgs)
}