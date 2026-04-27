function getAdmins() 
{
  var pageToken1, pageToken2;
  var admins = [["login","type","suspended","suspensionReason","lastlogin","2 SV enforced", "2sv enabled"]];
  var llDate;
  var sheet = SpreadsheetApp.openById(MASTER_SHEET_ID).getSheetByName('Admins');
  do 
  {
    var response1 = AdminDirectory.Users.list({ customer: CUST_ID,
                                               query: "isAdmin=true",
                                               pageToken: pageToken1
                                              });
    var users = response1.users;
    for (var i = 0; i < users.length; i++) 
    {
      var user = users[i];
      dateParts = user.lastLoginTime.split("T")[0].split("-");
      llDate = new Date(dateParts[0],dateParts[1]-1,dateParts[2]);
      admins.push([user.primaryEmail,"SuperAdmin",user.suspended,user.suspensionReason,llDate,user.isEnforcedIn2Sv,user.isEnrolledIn2Sv]);
    }
    pageToken1 = response1.nextPageToken;
  } while (pageToken1);
  do 
  {
    var response2 = AdminDirectory.Users.list({ customer: CUST_ID,
                                               query: "isDelegatedAdmin=true",
                                               pageToken: pageToken2
                                              });
    var users = response2.users;
    if (users)
    {
      for (var i = 0; i < users.length; i++) 
      {
        var user = users[i];
        dateParts = user.lastLoginTime.split("T")[0].split("-");
        llDate = new Date(dateParts[0],dateParts[1]-1,dateParts[2]);
        admins.push([user.primaryEmail,"Delegated",user.suspended,user.suspensionReason,llDate,user.isEnforcedIn2Sv,user.isEnrolledIn2Sv]);
      }
    }  
    pageToken2 = response2.nextPageToken;
  } while (pageToken2);
  if (!sheet) 
  {
    sheet = createSheet('Admins');
  }
  sheet.clearContents();
  sheet.getRange(1, 1, admins.length, admins[0].length).setValues(admins);
  var debug = true; 
}

function getUsersUsageReport() 
{
  var reportDate = new Date(Date.now() - 7 * 24 * 60 * 60 * 1000);
  var dateSTR = reportDate.toISOString().split('T')[0];
  var output = [];
  var sheet = SpreadsheetApp.openById(MASTER_SHEET_ID).getSheetByName('User Usage');
  var report = AdminReports.UserUsageReport.get("all", dateSTR);
  var headers = report.usageReports[0].parameters.map(function(parameter) {
    return parameter.name;
  });
  output.push(headers);  
  var rows = report.usageReports[0].parameters;
  for (var i = 0; i < rows.length; i++) {
    var row = rows[i];
    var values = row.values.map(function(value) {
      return value.stringValue || value.integerValue || value.boolValue || '';
    });
    output.push(values);  
  }
  if (!sheet) 
  {
    sheet = createSheet('User Usage');
  }
  sheet.clearContents();
  sheet.getRange(1, 1, output.length, output[0].length).setValues(output);
}

function listAdminRoles()
{
  var pageToken, items, response;
  var sheet = SpreadsheetApp.openById(MASTER_SHEET_ID).getSheetByName('Admin Roles');
  var roles =[["Role Name","Role ID","Role Description","Is SuperAdmin Role","Is SystemRole"]];
  do 
  {
    response = AdminDirectory.Roles.list(CUST_ID,{pageToken:pageToken});
    items = response.items;
    for (var i = 0; i < items.length; i++) 
    {
      roles.push([items[i].roleName,items[i].roleId,items[i].roleDescription,items[i].isSuperAdminRole,items[i].isSystemRole]);
    }  
    pageToken = response.nextPageToken;
  } while (pageToken);   
  if (!sheet) 
  {
    sheet = createSheet('Admin Roles');
  }
  sheet.clearContents();
  sheet.getRange(1, 1, roles.length, roles[0].length).setValues(roles);
  return roles;
}

function listRoleAssigments()
{
  var pageToken, items, response;
  var sheet = SpreadsheetApp.openById(MASTER_SHEET_ID).getSheetByName('Admin Assigments');
  var adminRoles = listAdminRoles();
  var adminRolesIDs = getCol(adminRoles,1);
  var pos, adminRole, userEmail;
  var response = AdminDirectory.RoleAssignments.list(CUST_ID);
  var roleAssigments =[["Login","Admin Role","Scope of Role","Org Unit ID","Is SuperAdmin","Is SystemRole"]];
  do 
  {
    response = AdminDirectory.RoleAssignments.list(CUST_ID,{pageToken:pageToken});
  items = response.items;
    for (var i = 0; i < items.length; i++) 
    {
      if (items[i].assigneeType == "user")
      {
        try 
        {
          userEmail = AdminDirectory.Users.get(items[i].assignedTo).primaryEmail;
          pos = adminRolesIDs.indexOf(items[i].roleId);
          if (pos >-1)
          {
            adminRole = adminRoles[pos][0];
            if (adminRole == "_SEED_ADMIN_ROLE") {adminRole = "SuperAdmin";}
            if (items[i].scopeType == "CUSTOMER") {items[i].scopeType = "DOMAIN";}
            roleAssigments.push([userEmail, adminRole, items[i].scopeType,items[i].orgUnitId,adminRoles[pos][3],adminRoles[pos][4]]);
          } else {
            if (items[i].scopeType == "CUSTOMER") {items[i].scopeType = "DOMAIN";}
            roleAssigments.push([userEmail, items[i].roleId , items[i].scopeType,items[i].orgUnitId,"",""]);
          }
        } catch(err) {
          if (items[i].scopeType == "CUSTOMER") {items[i].scopeType = "DOMAIN";}
          roleAssigments.push([items[i].assignedTo, items[i].roleId , items[i].scopeType,items[i].orgUnitId,"",""]);
        }    
      }  
    }  
    pageToken = response.nextPageToken;
  } while (pageToken);   
  if (!sheet) 
  {
    sheet = createSheet('Admin Assigments');
  }
  sheet.clearContents();
  sheet.getRange(1, 1, roleAssigments.length, roleAssigments[0].length).setValues(roleAssigments);
  var debug = true;
}


