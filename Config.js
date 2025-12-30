const SHEETS = {
  USERS: "USERS",
  ACTIVITY_SUMMARY: "ACTIVITY_SUMMARY",
  ACTIVITY_DAILY: "ACTIVITY_DAILY"
};

function getSheetNameMap_() {
  const props = PropertiesService.getScriptProperties();

  return {
    [SHEETS.USERS]: props.getProperty("SHEET_USERS") || "Users",
    [SHEETS.ACTIVITY_SUMMARY]: props.getProperty("SHEET_ACTIVITY_SUMMARY") || "Activity_Summary",
    [SHEETS.ACTIVITY_DAILY]: props.getProperty("SHEET_ACTIVITY_DAILY") || "Activity_Daily",
    [SHEETS.ACTIVITY_WEEKLY_TRENDS]: props.getProperty("SHEETS_ACTIVITY_WEEKLY_TRENDS") || "Activity_Weekly_Trends"
  };
}

function getSheet_(sheetKey) {
  const sheetMap = getSheetNameMap_();
  const sheetName = sheetMap[sheetKey];

  if (!sheetName) {
    throw new Error(`Unknown sheet key: ${sheetKey}`);
  }

  const sheet = SpreadsheetApp
    .getActiveSpreadsheet()
    .getSheetByName(sheetName);

  if (!sheet) {
    throw new Error(`Sheet not found: ${sheetName}`);
  }

  return sheet;
}
