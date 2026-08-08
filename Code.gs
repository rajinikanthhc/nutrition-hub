function doGet() {
  return HtmlService.createHtmlOutputFromFile("Index")
    .setTitle("Nutrition Hub");
}

function getMealPlan() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet()
    .getSheetByName("Nutrition Hub");

  return sheet.getDataRange().getValues();
}

function getRecipes() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet()
    .getSheetByName("Recipes");

  const data = sheet.getDataRange().getValues();

  const recipes = {};

  for (let i = 1; i < data.length; i++) {
    const name = String(data[i][0]).trim();

    if (name) {
      recipes[name.toLowerCase()] = {
        name: name,
        ingredients: data[i][1],
        procedure: data[i][2],
        notes: data[i][3],
        calories: Number(data[i][4]) || 0
      };
    }
  }

  return recipes;
}