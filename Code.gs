function doGet() {

  return HtmlService
    .createTemplateFromFile("Index")
    .evaluate()
    .setTitle("Nutrition Hub")
    .setXFrameOptionsMode(
      HtmlService.XFrameOptionsMode.ALLOWALL
    );

}


/* ================================
   INCLUDE HTML FILES
================================ */

function include(filename) {

  return HtmlService
    .createHtmlOutputFromFile(filename)
    .getContent();

}


/* ================================
   GET SPREADSHEET URL
================================ */

function getSpreadsheetUrl() {

  return SpreadsheetApp
    .getActiveSpreadsheet()
    .getUrl();

}


/* ================================
   GET MEAL PLAN
================================ */

function getMealPlan() {

  const sheet = SpreadsheetApp
    .getActiveSpreadsheet()
    .getSheetByName("Nutrition Hub");

  return sheet
    .getDataRange()
    .getValues();

}


/* ================================
   GET RECIPES
================================ */

function getRecipes() {

  const sheet = SpreadsheetApp
    .getActiveSpreadsheet()
    .getSheetByName("Recipes");

  const data = sheet
    .getDataRange()
    .getValues();

  const recipes = {};

  for (let i = 1; i < data.length; i++) {

    const id =
      String(data[i][0] || "").trim();

    const name =
      String(data[i][1] || "").trim();

    if (name) {

      recipes[name.toLowerCase()] = {

        id: id,

        name: name,

        ingredients:
          String(data[i][2] || ""),

        procedure:
          String(data[i][3] || ""),

        notes:
          String(data[i][4] || ""),

        calories:
          Number(data[i][5]) || 0

      };

    }

  }

  return recipes;

}


/* ================================
   SAVE MEAL PLAN
================================ */

function saveMealPlan(
  rowNumber,
  breakfast,
  lunch,
  dinner
) {

  const sheet = SpreadsheetApp
    .getActiveSpreadsheet()
    .getSheetByName("Nutrition Hub");

  sheet
    .getRange(rowNumber, 2, 1, 3)
    .setValues([
      [
        breakfast,
        lunch,
        dinner
      ]
    ]);

  return true;

}


/* ================================
   UPDATE RECIPE
   RECIPE ID CANNOT BE CHANGED
================================ */

function updateRecipe(
  recipeId,
  recipeName,
  ingredients,
  procedure,
  notes,
  calories
) {

  const sheet = SpreadsheetApp
    .getActiveSpreadsheet()
    .getSheetByName("Recipes");

  const data =
    sheet.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {

    const existingId =
      String(data[i][0] || "")
        .trim()
        .toLowerCase();

    if (
      existingId ===
      String(recipeId)
        .trim()
        .toLowerCase()
    ) {

      sheet
        .getRange(i + 1, 2, 1, 5)
        .setValues([[
          recipeName,
          ingredients,
          procedure,
          notes,
          Number(calories) || 0
        ]]);

      return true;

    }

  }

  return false;

}


/* ================================
   ADD NEW RECIPE
   LOWEST AVAILABLE ID
================================ */

function addRecipe(
  recipeName,
  ingredients,
  procedure,
  notes,
  calories
) {

  const sheet = SpreadsheetApp
    .getActiveSpreadsheet()
    .getSheetByName("Recipes");

  const data =
    sheet.getDataRange().getValues();

  const usedIds = {};


  /* Collect existing IDs */

  for (let i = 1; i < data.length; i++) {

    const id =
      String(data[i][0] || "")
        .trim()
        .toUpperCase();

    if (id) {

      usedIds[id] = true;

    }

  }


  /* Find lowest available ID */

  let number = 1;

  while (
    usedIds[
      "RE" +
      String(number).padStart(3, "0")
    ]
  ) {

    number++;

  }


  /* Create new ID */

  const newId =
    "RE" +
    String(number).padStart(3, "0");


  /* Add recipe */

  sheet.appendRow([

    newId,

    recipeName,

    ingredients,

    procedure,

    notes,

    Number(calories) || 0

  ]);


  return newId;

}