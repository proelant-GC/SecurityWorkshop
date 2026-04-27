function getCol(arr, col)
{
  var column = [],val;
  for(var i=0; i<arr.length; i++)
  {
    val = arr[i][col];
    column.push(val);
  }
  return column;
}

function sheetTemplate()
{
  // change the name of the sheet/tab
  // push the data to array called result
  const sheetName = "Shared Mailboxes";
  var result =[];
  var sheet = SpreadsheetApp.openById(MASTER_SHEET_ID).getSheetByName(sheetName);
  if (!sheet) 
  {
    sheet = createSheet(sheetName);
  }


  
  sheet.clearContents();
  sheet.getRange(1, 1, result.length, result[0].length).setValues(result);
}

function listUserSharedDrives() 
{
  const sharedDrives = [];
  let pageToken; // Variable to store the pagination token
  do {
    const options = {
      pageSize: 100,  // Fetch up to 100 drives per page (adjust as needed)
      pageToken: pageToken, 
      useDomainAdminAccess: false // (Optional) If impersonating admin
    };
    const response = Drive.Drives.list(options);
    if (response.drives) {
      response.drives.forEach(drive => {
        sharedDrives.push(drive.name);
      });
    }
    pageToken = response.nextPageToken; // Update the page token
  } while (pageToken);
  sharedDrives.sort();
  return sharedDrives;
}

// File: 2. Helpers

/**
 * Enterprise Logging System
 * Ensures all operations and failures are recorded outside of Apps Script execution logs.
 */
function logMessage(message) {
  const ss = SpreadsheetApp.openById(MASTER_SHEET_ID);
  let logSheet = ss.getSheetByName(LOG_STR);
  
  if (!logSheet) {
    logSheet = ss.insertSheet(LOG_STR);
    logSheet.appendRow(["Timestamp", "Message"]);
    logSheet.getRange("A1:B1").setFontWeight("bold");
  }
  
  logSheet.appendRow([new Date(), message]);
}

/**
 * Converts an ISO 8601 string into a native Google Apps Script Date object.
 * Google Sheets will automatically recognize and format this as a true Date/Time.
 */
function formatIsoDate(isoString) {
  if (!isoString) return '';
  return new Date(isoString); 
}

/**
 * Extracts the major OS version (Milestone) and converts it to a number for proper sorting.
 */
function getMilestone(osVersion) {
  if (!osVersion) return '';
  // Split by the dot and parse the first segment into an integer
  const majorVersion = parseInt(osVersion.split('.')[0], 10);
  // Return empty string if it's not a valid number, otherwise return the integer
  return isNaN(majorVersion) ? '' : majorVersion;
}

/**
 * Extracts emails from the recentUsers array, limits to the last 3 entries, 
 * and formats them into a newline-separated string.
 */
function formatRecentUsers(usersArray) {
  if (!usersArray || !Array.isArray(usersArray) || usersArray.length === 0) return '';
  return usersArray.slice(-3).map(user => user.email || 'unknown').join('\n');
}

/**
 * Parses active time ranges, limits to the last 3 entries, converts ms to mins, 
 * and formats them into a readable multi-line string.
 */
function formatActiveTimeRanges(rangesArray) {
  if (!rangesArray || !Array.isArray(rangesArray) || rangesArray.length === 0) return '';
  
  // Extract up to the last 3 items in the array
  const lastThreeRanges = rangesArray.slice(-3);
  
  // Map over the items to format them into the requested string structure
  const formattedStrings = lastThreeRanges.map(entry => {
    // Convert ms to mins (fallback to 0 if missing)
    const mins = entry.activeTime ? Math.round(entry.activeTime / 60000) : 0;
    const dateStr = entry.date || 'Unknown';
    
    return `activetime : ${mins} min\ndate : ${dateStr}`;
  });
  
  // Join the formatted blocks with two newlines to separate them clearly in the cell
  return formattedStrings.join('\n\n');
}

/**
 * Parses the OS update status object into a clean, multi-line string 
 * formatted as key: value without quotes.
 */
function formatOsUpdateStatus(statusObj) {
  if (!statusObj || typeof statusObj !== 'object') return '';
  
  // Iterate through all key-value pairs in the object
  const formattedDetails = Object.entries(statusObj).map(([key, value]) => {
    // Ensure null or undefined values are handled gracefully as empty strings
    const safeValue = (value !== null && value !== undefined) ? value : '';
    return `${key}: ${safeValue}`;
  });
  
  // Join each pair with a newline character
  return formattedDetails.join('\n');
}