// root orgID : id:00gjdgxs0k4ovpd


function listRootOrgID()
{
  var response = AdminDirectory.Orgunits.list(CUST_ID);
  var orgs = response.organizationUnits; 
  var rootOrgID,rootOrgIDSTR;
  for (var i=0; i<orgs.length; i++)
  {
    if (orgs[i].parentOrgUnitPath == '/')
    {
      rootOrgIDSTR = orgs[i].parentOrgUnitId;
    }
  }
  console.log(rootOrgIDSTR);
  rootOrgID = rootOrgIDSTR.split(':')[1];
  console.log(rootOrgID);
  return rootOrgID;
}



function listAllPolicies() 
{
  // Build the API request URL.
  let url = 'https://cloudidentity.googleapis.com/v1beta1/policies';
  const spreadsheet = SpreadsheetApp.openById(MASTER_SHEET_ID);
  const sheet = spreadsheet.getSheetByName('Policies');
  // Build the request parameters.
  let params = {
    'pageSize': 100 // Fetch policies in batches of 100
  };
  let policies = [];
  let rowCounter = 0;
  var pageToken;
  do 
  {
    // Make the API request using UrlFetchApp.
    let options = { method: 'GET',
                    headers: {'Authorization': 'Bearer ' + ScriptApp.getOAuthToken()}, // Get the OAuth token},
                    pageSize : 100,
                    pageToken : pageToken,
                    filter :  "entity.org_units.exists(orgUnit, orgUnit.org_unit_id == orgUnitId('{00gjdgxs0k4ovpd}'))" ,
                    muteHttpExceptions: true
                  };
    let response = UrlFetchApp.fetch(url, options);
    // Parse the JSON response.
    let data = JSON.parse(response.getContentText());
    // Extract the policies from the response.
    policies = policies.concat(data.policies || []);
    // Get the next page token.
     if (policies.length >= 500) 
      {
        writePoliciesToSheet(sheet, policies);
        policies = []; // Reset the array
        //rowCounter += 500; 
      }
    pageToken = data.nextPageToken;
    rowCounter += data.policies.length;
    console.log('retrieved '+rowCounter+' policies');
    console.log('PageToken : '+pageToken);
  } while (pageToken);
  // Process the retrieved policies (e.g., log them).
  Logger.log('Retrieved policies:');
  policies.forEach(policy => {
    Logger.log(policy);
  });
}

function fetchAndWritePoliciesWithOUFilter() {
  const destSS = SpreadsheetApp.openById(MASTER_SHEET_ID);
  const adminSheet = destSS.getSheetByName('ADMIN');
  const systemSheet = destSS.getSheetByName('SYSTEM');
  const grpSheet = destSS.getSheetByName('GRP');
  const sheet = destSS.getSheetByName('Data');
  sheet.clear(); // Maak de sheet leeg voor nieuwe data

  const baseUrl = 'https://cloudidentity.googleapis.com/v1beta1/policies';
  const headers = {
    Authorization: `Bearer ${ScriptApp.getOAuthToken()}`,
  };

  // Specificeer hier de orgUnit waarvoor je wilt filteren
  const filterOrgUnit = 'orgUnits/00gjdgxs0k4ovpd';

  let nextPageToken = null;
  let allPolicies = [];
  let headerSet = new Set();
  let totalPolicies = 0;

  do {
    const url = nextPageToken
      ? `${baseUrl}?pageSize=100&pageToken=${nextPageToken}`
      : `${baseUrl}?pageSize=100`;

    const response = UrlFetchApp.fetch(url, { headers, method: 'GET' });
    const result = JSON.parse(response.getContentText());
    const policies = result.policies || [];
    nextPageToken = result.nextPageToken || null;

    Logger.log(`Aantal policies opgehaald in deze pagina: ${policies.length}`);
    Logger.log(`Volgende pagina token: ${nextPageToken || 'Geen'}`);

    policies
      .filter((policy) => policy.policyQuery && policy.policyQuery.orgUnit === filterOrgUnit)
      .forEach((policy) => {
        const flatPolicy = flattenObject(policy);
        allPolicies.push(flatPolicy); // Voeg policy toe aan array
        Object.keys(flatPolicy).forEach((key) => headerSet.add(key)); // Verzamel alle unieke headers
      });

    totalPolicies += policies.length;
  } while (nextPageToken);

  Logger.log(`Totaal aantal opgehaalde policies: ${totalPolicies}`);
  Logger.log(`Totaal aantal gefilterde policies: ${allPolicies.length}`);

  // Zet headers en data naar de sheet
  const headersArray = Array.from(headerSet); // Zet header set om naar array
  sheet.appendRow(headersArray); // Schrijf headers
  const data = allPolicies.map((policy) =>
  headersArray.map((header) => policy[header] !== undefined && policy[header] !== null ? policy[header] : 'N/A')
);
  var row,systemData=[headersArray],adminData=[headersArray],grpData=[headersArray];
  for (var j=0;j<data.length;j++)
  {
    row = data[j];
    if (row[16]=="SYSTEM")
    {
      systemData.push(row);
    } else {
      if (row[2].indexOf('entity.groups.exists')>-1)
      {
        grpData.push(row);
      } else {
        adminData.push(row);
      }
    }
  }
  adminSheet.getRange(1,1,adminData.length,adminData[0].length).setValues(adminData);
  systemSheet.getRange(1,1,systemData.length,systemData[0].length).setValues(systemData);
  grpSheet.getRange(1,1,grpData.length,grpData[0].length).setValues(grpData);

  sheet.getRange(2, 1, data.length, headersArray.length).setValues(data); // Schrijf alle data in één keer

  Logger.log(`Totaal aantal policies geschreven naar sheet: ${allPolicies.length}`);
}

/**
 * Hulpfunctie om geneste objecten plat te maken
 */
function flattenObject(obj, parent = '', res = {}) {
  for (let key in obj) {
    const propName = parent ? `${parent}.${key}` : key;
    if (typeof obj[key] === 'object' && obj[key] !== null && !Array.isArray(obj[key])) {
      flattenObject(obj[key], propName, res);
    } else {
      res[propName] = obj[key];
    }
  }
  return res;
}

function getSetting(setting)
{
  var setting = "policies/aga63mgob245vtwreojnvrfpuefao";
  let baseurl = 'https://cloudidentity.googleapis.com/v1beta1/';
  let url = baseurl+setting;
  let options = { method: 'GET',
                  headers: {'Authorization': 'Bearer ' + ScriptApp.getOAuthToken()}, // Get the OAuth token},
                  muteHttpExceptions: true
                };
  let response = UrlFetchApp.fetch(url, options);
  let data = JSON.parse(response.getContentText());
  if(data.error)
  {
    console.error(data.error.code+" "+data.error.message);
    setting = [["Error",setting,data.error.message]];
  } else {
    console.log(data.setting.type);
    //var setting = [data.setting.type.toString(),formatJSONForGoogleSheet(data.setting.value)]
    var setting = formatJSON2Arr(data.setting.value,data.setting.type);
    console.log(data.setting.value);
  }  
  return setting;
  var debug = true;                 
}  

function formatJSONForGoogleSheet(jsonObject) {
  let formattedString = "";
  for (const key in jsonObject) {
    formattedString += `${key}: ${jsonObject[key]}\n`;
  }
  return formattedString;
}

function formatJSON2Arr(jsonObject,setting) 
{
  let array = [];
  var settingName = setting.split('/')[1];
  for (const key in jsonObject) 
  {
    array.push([settingName,key,jsonObject[key]]);
  }
  return array;
}


function getAllAdminSettings()
{
  const destSS = SpreadsheetApp.openById(MASTER_SHEET_ID);
  const sourceSheet = destSS.getSheetByName('ADMIN');
  const destSheet = destSS.getSheetByName('Policies');
  const adminPolicies = sourceSheet.getDataRange().getValues();
  var policyName, policies=[["Name","Setting","Value"]], setting; 
  for (var i=1;i<adminPolicies.length;i++)
  {
    policyName=adminPolicies[i][0];
    setting = getSetting(policyName);
    //policies.push(setting); 
    policies = policies.concat(setting);
  }
  destSheet.getRange(1,1,policies.length,policies[0].length).setValues(policies);
  var debug = true; 
}
