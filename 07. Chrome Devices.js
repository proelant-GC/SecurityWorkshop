// File: 1. Main

function syncChromeDevices() {
  const props = PropertiesService.getScriptProperties();
  const ss = SpreadsheetApp.openById(MASTER_SHEET_ID);
  
  // Ensure sheets exist
  let sheet = ss.getSheetByName(DATA_SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(DATA_SHEET_NAME);
  
  // Check for an existing page token (resuming from a previous timeout)
  let pageToken = props.getProperty('CHROME_PAGE_TOKEN') || null;
  
  // If no token exists, this is a fresh run. Clear old data and set headers.
  if (!pageToken) {
    sheet.clear();
    const headers = [
      "deviceId", "serialNumber", "status", "lastSync", "supportEndDate",
      "annotatedUser", "annotatedLocation", "model", "osVersion", "Milestone",
      "platformVersion", "firmwareVersion", "recentUsers", "activeTimeRanges", 
      "annotatedAssetId", "manufactureDate", "orgUnitPath", 
      "osUpdateStatus", "autoUpdateThrough", "extendedSupportEligible", 
      "extendedSupportStart", "extendedSupportEnabled"
    ];
    sheet.appendRow(headers);
    logMessage("Started Chrome Device sync (Fresh Run).");
  } else {
    logMessage("Resuming Chrome Device sync from previous checkpoint.");
  }

  try {
    do {
      // 1. Check-pointing System: Prevent Execution Timeout
      if ((new Date().getTime() - START_TIME) > MAX_RUNTIME_MS) {
        props.setProperty('CHROME_PAGE_TOKEN', pageToken);
        logMessage("Approaching timeout limit. Checkpoint saved. Run the script again to continue.");
        return; 
      }

      // 2. Fetch from Workspace Directory
      let response = AdminDirectory.Chromeosdevices.list('my_customer', {
        pageToken: pageToken,
        maxResults: 200 // Max allowed per page to reduce API calls
      });

      let devices = response.chromeosdevices || [];
      
      // 3. Process Batch
      if (devices.length > 0) {
        let rows = devices.map(d => [
          d.deviceId || '',
          d.serialNumber || '',
          d.status || '',
          formatIsoDate(d.lastSync), // Converted to native Date object
          d.supportEndDate || '',
          d.annotatedUser || '',
          d.annotatedLocation || '',
          d.model || '',
          d.osVersion || '',
          getMilestone(d.osVersion), 
          d.platformVersion || '',
          d.firmwareVersion || '',
          formatRecentUsers(d.recentUsers),
          formatActiveTimeRanges(d.activeTimeRanges),
          d.annotatedAssetId || '',
          d.manufactureDate || '',
          d.orgUnitPath || '',
          formatOsUpdateStatus(d.osUpdateStatus),
          d.autoUpdateThrough || '',
          d.extendedSupportEligible === true,
          d.extendedSupportStart || '',
          d.extendedSupportEnabled === true
        ]);

        // 4. Batch Write for Performance
        sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
      }

      // Update token for next iteration
      pageToken = response.nextPageToken;

    } while (pageToken);

    // 5. Cleanup on Completion
    props.deleteProperty('CHROME_PAGE_TOKEN');
    logMessage("Chrome Device sync completed successfully.");

  } catch (e) {
    logMessage("ERROR: " + e.message + "\nStack: " + e.stack);
  }
}