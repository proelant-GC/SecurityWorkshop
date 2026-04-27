const DOMAIN = 'driegasthuizengroep.nl'
//const DOMAIN = 'xebia.com'
const CUST_ID = "C01f43tcc";
//const CUST_ID = "C03vplepx"; //Xebia.com
const MASTER_SHEET_ID = "1LGI55-ER3Er3zYGmJaLlvGqeVoDIgsf0XQ47-2RLeUw";
const DKIM_PREFIX = 'google'
const DATA_SHEET_NAME = 'ChromeDevices';
const LOG_STR = 'Logs';

// ==========================================
// PERFORMANCE CONSTANTS
// ==========================================
const START_TIME = new Date().getTime();
const MAX_RUNTIME_MS = 25 * 60 * 1000; // 25-minute safety buffer

// ==========================================
// MENU UI
// ==========================================
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('⚙️ Security Checks')
    .addItem('Check Domains', 'listDomains')
    .addItem('List Admins', 'getAdmins')
    .addItem('Check Admin Roles', 'listRoleAssigments')
    .addItem('List Groups', 'listGroups')
    .addItem('Check Group Settings', 'checkGroupsSettings')
    .addSeparator
    .addItem('Sync Chrome Devices', 'syncChromeDevices')
    .addToUi();
}

//
// Procedure Sec Workshop
//
// 1. Kopieer script naar omgeving klant 
// 2. Autoriseer script 
// 3. Maak kopie Security workshop sheet in map op shared drive collab & deel met account die we gebruiken bij klant
// 4. Pas de parameters aan :
//    a. MASTER_SHEET_ID aan naar bovenstaande createSheet in parameters hierboven
//    b. DOMAIN 
//    c. CUST_ID aan hierboven 
// 5. Download manueel deze rapporten 
//    a. Directory --> Users --> Download Users 
//       Naar Google Sheets met all user info columns 
//       kopieer alle info naar de sec sheet tab : Users        
//    b. Reporting --> Reports --> User Reports --> Accounts 
//       download knop, all columns naar Google Sheets
//       kopieer alle info naar de sec sheet tab : User Report 
//    c. Security --> API Controls --> Domain-Wide Delegation (https://admin.google.com/ac/owl/domainwidedelegation)
//       download client info, download de CSV
//       kopieer alle info naar de sec sheet tab : DWD 
//    d. Security --> API Controls --> App Access Control (https://admin.google.com/ac/owl/list?tab=apps)
//       Accessed app, Download list, Google Sheets 
//       kopieer alle info naar de sec sheet tab : Apps
// 6. Laat scripts lopen 
//    a. listDomains
//    b. getAdmins
//    c. listRoleAssignments
//    d. listGroups
//    e. checkGroupsSettings
//    f. 
// 7. Stuur de open vragen naar de klant 
// 8. Vul alle vragen in tab 'Google Workspace Security Settings' in
//    a. Kijk hoeveel admins er zijn, de 2sv en lastlogins ervan 
//    b. Groepen nakijken op 
//    c. gebruikers nakijken op 2sv en last login
//    d. 
//    e.
//    f. 
// 9. Vul de recommendations in