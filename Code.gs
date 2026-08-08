const SHEET_ID = "1wu8q78zrmnFMRwNnLoc1gY2OCpawAH--Go1ZzRHxprItNXAu0lJfT1fu";

function doGet() {
  return HtmlService.createHtmlOutputFromFile("Index")
    .setTitle("Nutrition Hub")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getMealPlan() {
  const sheet = SpreadsheetApp.openById(SHEET_ID).getSheetByName("Nutrition Hub");

  const data = sheet.getDataRange().getValues();

  return data;
}