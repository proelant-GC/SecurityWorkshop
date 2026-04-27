
function createSheet(sheetName) 
{
  const newSheet = SpreadsheetApp.openById(MASTER_SHEET_ID).insertSheet(sheetName); 
  return newSheet
}

function main()
{
  listDomains();
  getAdmins();
  listRoleAssigments();
  listGroups();
  checkGroupsSettings(); 
}