
function listGroups()
{
  console.log('start')
  var destSheet =  SpreadsheetApp.openById(MASTER_SHEET_ID).getSheetByName("Groups")
  var page;
  var pageToken; var rep = [];
  rep.push(['Issue','Processed','Email','Name','Description','whoCanJoin','whoCanViewMembership','whoCanViewGroup','allowExternalMembers','whoCanPostMessage','allowWebPosting','isArchived','archiveOnly','messageModerationLevel','spamModerationLevel','replyTo','showInGroupDirectory','membersCanPostAsTheGroup','includeInGlobalAddressList','whoCanLeaveGroup','whoCanContactOwner','whoCanModerateMembers','whoCanModerateContent','whoCanAssistContent','enableCollaborativeInbox','whoCanDiscoverGroup','Issue ?']); 
  var numGroups=0;
  do 
  {
    page = AdminDirectory.Groups.list({pageToken:pageToken,customer:'my_customer',orderBy:'email',sortOrder:'ASCENDING'})
    if (page.groups && page.groups.length > 0) 
    {
      for (var i = 0; i < page.groups.length; i++) 
      {
        var group = page.groups[i];
        rep.push(["","",group.email,group.name,group.description,"","","","","","","","","","","","","","","","","","","","","",""]);
      }
    } else {
      console.log('No groups found.');
    }
    numGroups = numGroups + page.groups.length;
    pageToken = page.nextPageToken;
    console.log("Processed "+numGroups);
  } while (pageToken);
  if (!destSheet) 
  {
    destSheet = createSheet('Groups');
  }
  destSheet.clearContents();
  destSheet.getRange(1,1,rep.length,rep[0].length).setValues(rep);
}

function setGroupSettings(groupID, newSettings)
{
  var settings = getSettingsGroup(groupID);
  settings.whoCanJoin=newSettings[5]; //5
  settings.whoCanViewMembership=newSettings[6]; //6
  settings.whoCanViewGroup=newSettings[7]; //7
  settings.allowExternalMembers=newSettings[8]; //8
  settings.whoCanPostMessage=newSettings[9]; //9
  settings.allowWebPosting=newSettings[10]; //10
  settings.isArchived=newSettings[11]; //11
  settings.archiveOnly=newSettings[12]; //12
  settings.messageModerationLevel=newSettings[13]; //13
  settings.spamModerationLevel=newSettings[14]; //14
  settings.replyTo=newSettings[15]; //15
  settings.showInGroupDirectory=newSettings[16]; //16
  settings.membersCanPostAsTheGroup=newSettings[17]; //17
  settings.includeInGlobalAddressList=newSettings[18]; //18
  settings.whoCanLeaveGroup=newSettings[19]; //19
  settings.whoCanContactOwner=newSettings[20]; //20
  settings.whoCanModerateMembers=newSettings[21]; //21
  settings.whoCanModerateContent=newSettings[22]; //22
  settings.whoCanAssistContent=newSettings[23]; //23
  settings.enableCollaborativeInbox=newSettings[24]; //24
  settings.whoCanDiscoverGroup=newSettings[25]; //25
  AdminGroupsSettings.Groups.patch(settings,groupID);
  var debug = true;
}

function removeGroup(groupID)
{
  //groupID = 'gd_2200035_lezer@dev.gcompany.nl';
  var result = AdminDirectory.Groups.remove(groupID);
  return result;
}

function updateGroupSettings()
{
var destSheet =  SpreadsheetApp.openById(MASTER_SHEET_ID).getSheetByName("Groups");
  var groups = destSheet.getDataRange().getValues();
  var email, group, settings;
  for (var i=1; i<groups.length;i++)
  {
    email = groups[i][2];
    if (groups[i][0] == "Update")
    {
      setGroupSettings(email, groups[i]);
      groups[i][0] = "";
      groups[i][1] = "UPDATED";
      destSheet.getRange(i+1,1,1,groups[i].length).setValues([groups[i]]);
    } 
    if (groups[i][0] == "Delete")
    {
      removeGroup(email);
      destSheet.getRange(i+1,1).setValue("");
      destSheet.getRange(i+1,2).setValue("DELETED");
    }
  }     
}


function checkGroupsSettings() 
{
  var destSheet =  SpreadsheetApp.openById(MASTER_SHEET_ID).getSheetByName("Groups");
  var groups = destSheet.getDataRange().getValues();
  var email, group, settings;
  for (var i=1; i<groups.length;i++)
  {
    if (groups[i][0] == "")
    {
      email = groups[i][2];
      console.log("Processing group "+email);
      settings = getSettingsGroup(email);  
      groups[i][1] = "DONE";
      groups[i][5] = settings.whoCanJoin;
      groups[i][6] = settings.whoCanViewMembership;
      groups[i][7] = settings.whoCanViewGroup;
      groups[i][8] = settings.allowExternalMembers;
      groups[i][9] = settings.whoCanPostMessage;
      groups[i][10] = settings.allowWebPosting;
      groups[i][11] = settings.isArchived;
      groups[i][12] = settings.archiveOnly;
      groups[i][13] = settings.messageModerationLevel;
      groups[i][14] = settings.spamModerationLevel;
      groups[i][15] = settings.replyTo;
      groups[i][16] = settings.showInGroupDirectory;
      groups[i][17] = settings.membersCanPostAsTheGroup;
      groups[i][18] = settings.includeInGlobalAddressList;
      groups[i][19] = settings.whoCanLeaveGroup;
      groups[i][20] = settings.whoCanContactOwner;
      groups[i][21] = settings.whoCanModerateMembers;
      groups[i][22] = settings.whoCanModerateContent;
      groups[i][23] = settings.whoCanAssistContent;
      groups[i][24] = settings.enableCollaborativeInbox;
      groups[i][25] = settings.whoCanDiscoverGroup;
      groups[i][0] = hasIssue(settings);
      destSheet.getRange(i+1,1,1,groups[i].length).setValues([groups[i]]);
    }    
  } 
  var debug = true;
}

function hasIssue(settings)
{
  var issue = ""
  if (settings.whoCanJoin == "ANYONE_CAN_JOIN" || settings.whoCanJoin == "ALL_IN_DOMAIN_CAN_JOIN")
  {
    issue = issue + "Group can be joined by anyone or anyone in the domain\n";
  }
  if (settings.whoCanPostMessage == 'ANYONE_CAN_POST')
  {
    issue = issue + "Group is external\n";
  }
  if (settings.whoCanViewGroup == 'ANYONE_CAN_VIEW' || settings.isArchived == true) 
  {
    issue = issue + "Group has archive and everyone can see the content\n";
  }
  if (settings.spamModerationLevel == "ALLOW" || settings.whoCanPostMessage == 'ANYONE_CAN_POST')
  {
    issue = issue + "Group is external and has no SPAM moderation\n";
  }
  if (settings.whoCanLeaveGroup == "ALL_MEMBERS_CAN_LEAVE")
  {
    issue = issue + "Anybody can leave the group, risk if used for policies/security\n";
  }
  return issue
}

function getSettingsGroup(email)
{
  return AdminGroupsSettings.Groups.get(email)
}