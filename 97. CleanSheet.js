function CleanSecSettings() 
{
  var spreadsheet = SpreadsheetApp.openById(MASTER_SHEET_ID).getSheetByName('Google Workspace Security Settings');
  spreadsheet.getRangeList(['G3:G13', 'G15:G24']).activate();
  spreadsheet.setCurrentCell(spreadsheet.getRange('G24'));
  spreadsheet.getActiveRangeList().clear({contentsOnly: true, skipFilteredRows: true})
  .setBackground(null);
  spreadsheet.getRange('G50:G51').activate();
  spreadsheet.getActiveRangeList().clear({contentsOnly: true, skipFilteredRows: true})
  .setBackground(null);
  spreadsheet.getRangeList(['G64:G67', 'G55:G60']).activate()
  .clear({contentsOnly: true, skipFilteredRows: true})
  .setBackground(null);
  spreadsheet.getRange('G71:G110').activate();
  spreadsheet.setCurrentCell(spreadsheet.getRange('G110'));
  spreadsheet.getActiveRangeList().clear({contentsOnly: true, skipFilteredRows: true})
  .setBackground(null);
  spreadsheet.getRange('G114:G138').activate();
  spreadsheet.getActiveRangeList().clear({contentsOnly: true, skipFilteredRows: true})
  .setBackground(null);
  spreadsheet.getRange('G142:G163').activate();
  spreadsheet.getActiveRangeList().clear({contentsOnly: true, skipFilteredRows: true})
  .setBackground(null);
  spreadsheet.getRange('G167:G187').activate();
  spreadsheet.getActiveRangeList().setBackground(null)
  .clear({contentsOnly: true, skipFilteredRows: true});
  spreadsheet.getRange('G191:G205').activate();
  spreadsheet.getActiveRangeList().clear({contentsOnly: true, skipFilteredRows: true})
  .setBackground(null);
  spreadsheet.getRange('G209:G219').activate();
  spreadsheet.getActiveRangeList().clear({contentsOnly: true, skipFilteredRows: true})
  .setBackground(null);
  spreadsheet.getRange('G222:G229').activate();
  spreadsheet.getActiveRangeList().setBackground(null)
  .clear({contentsOnly: true, skipFilteredRows: true});
};