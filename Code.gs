/**
 * ============================================================================
 * MELT & SCRAMBLE: GOOEY CHEESE WORD PUZZLE & GRILLED CHEESE LAB
 * Google Apps Script Backend (Code.gs)
 * ============================================================================
 */

// ============================================================================
// END-OF-APRIL LOCK SWITCH
// Flip LOCK_WITH_CONSTRUCTION to true at the end of April to lock the app
// and display construction.html instead of index.html.
// (Optional: set AUTO_LOCK_AFTER_APRIL = true to auto-lock starting May 1.)
// ============================================================================
var LOCK_WITH_CONSTRUCTION = false;
var AUTO_LOCK_AFTER_APRIL = false;

function isAppLocked_() {
  if (LOCK_WITH_CONSTRUCTION) return true;
  if (AUTO_LOCK_AFTER_APRIL) {
    var now = new Date();
    // Month is 0-indexed (3 = April, 4 = May+)
    if (now.getMonth() >= 4) return true;
  }
  return false;
}

function getActiveHtmlFile_() {
  return isAppLocked_() ? 'construction' : 'index';
}

// Safely loads the active HTML file (index.html or construction.html when locked)
function getHtmlOutput_() {
  return HtmlService.createHtmlOutputFromFile(getActiveHtmlFile_());
}

// Serves index.html (or construction.html when locked / ?page=construction) as Web App
function doGet(e) {
  var previewConstruction = e && e.parameter && e.parameter.page === 'construction';
  var fileName = previewConstruction ? 'construction' : getActiveHtmlFile_();
  var pageTitle = fileName === 'construction'
    ? 'Melt & Scramble — Hope You Enjoyed Your Snack!'
    : 'Melt & Scramble: Gooey Cheese Puzzle & Builder';

  return HtmlService.createHtmlOutputFromFile(fileName)
    .setTitle(pageTitle)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// Adds a custom menu directly inside Google Sheets for 1-click access
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('🧀 Cheese Scramble')
    .addItem('Open Word Scramble & Builder', 'openAppModal')
    .addItem('Initialize Sheet 2 & Sheet 3', 'setupSpreadsheet')
    .addToUi();
}

// Opens the active app (or construction.html when locked) inside a modal dialog in Google Sheets
function openAppModal() {
  var fileName = getActiveHtmlFile_();
  var dialogTitle = fileName === 'construction'
    ? '🏡 Melt & Scramble — Snack Break'
    : '🧀 Melt & Scramble';
  const html = HtmlService.createHtmlOutputFromFile(fileName)
    .setWidth(1100)
    .setHeight(750);
  SpreadsheetApp.getUi().showModalDialog(html, dialogTitle);
}

// Ensures Sheet 2 (Leaderboard) and Sheet 3 (Hall of Fame) exist with styled headers
function setupSpreadsheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) return;
  
  // Sheet 2: Leaderboard (stores Word Scramble scores)
  let lbSheet = ss.getSheetByName("Leaderboard");
  if (!lbSheet) {
    lbSheet = ss.insertSheet("Leaderboard");
    lbSheet.appendRow(["Rank", "Player Name", "Score", "Time (seconds)", "Puzzles Completed", "Accuracy %", "Date Created"]);
    lbSheet.getRange(1, 1, 1, 7).setFontWeight("bold").setBackground("#FEF3C7");
  }
  
  // Sheet 3: Hall of Fame (stores Grilled Cheese recipes and star ratings)
  let rcSheet = ss.getSheetByName("Hall of Fame");
  if (!rcSheet) {
    rcSheet = ss.insertSheet("Hall of Fame");
    rcSheet.appendRow([
      "Title", "Creator", "Bread", "Cheeses", "Gourmet Fillings", 
      "Toast Level", "Butter Style", "Star Rating", "Ratings Count", "Date Created"
    ]);
    rcSheet.getRange(1, 1, 1, 10).setFontWeight("bold").setBackground("#FEF3C7");
  }
}

// Formats Sheet Date objects or GMT strings cleanly (e.g. "Nov 10, 2026")
function formatSheetDate_(val) {
  if (!val) return "";
  var months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
  try {
    if (Object.prototype.toString.call(val) === "[object Date]" && !isNaN(val.getTime())) {
      var tz = Session.getScriptTimeZone() || "America/New_York";
      return Utilities.formatDate(val, tz, "MMM d, yyyy");
    }
    var s = String(val).trim();
    var isoMatch = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
    if (isoMatch) {
      var mIdx = parseInt(isoMatch[2], 10) - 1;
      var dayNum = parseInt(isoMatch[3], 10);
      return (months[mIdx] || isoMatch[2]) + " " + dayNum + ", " + isoMatch[1];
    }
    var parsed = new Date(s);
    if (!isNaN(parsed.getTime())) {
      return months[parsed.getMonth()] + " " + parsed.getDate() + ", " + parsed.getFullYear();
    }
    return s;
  } catch (e) {
    return String(val);
  }
}

// Normalizes Accuracy so Google Sheets percentage decimals (e.g. 0.94 or 1) become 94 or 100
function normalizeAccuracy_(val) {
  if (val === "" || val === null || val === undefined) return 100;
  var num = Number(String(val).replace("%", "").trim());
  if (isNaN(num)) return 100;
  if (num > 0 && num <= 1) return Math.round(num * 100);
  return Math.round(num);
}

// Retrieves data from Sheet 2 and Sheet 3
function getSheetData() {
  setupSpreadsheet();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) return { leaderboard: [], recipes: [] };
  
  // 1. Read Sheet 2: Leaderboard
  const leaderboard = [];
  const lbSheet = ss.getSheetByName("Leaderboard");
  if (lbSheet && lbSheet.getLastRow() > 1) {
    const lbRows = lbSheet.getDataRange().getValues();
    const rawHeaders = lbRows[0].map(function(h) { return String(h).trim().toLowerCase(); });
    
    let colRank = rawHeaders.findIndex(function(h) { return h === "rank" || h === "id"; });
    let colName = rawHeaders.findIndex(function(h) { return h.includes("player") || h.includes("name"); });
    let colScore = rawHeaders.findIndex(function(h) { return h.includes("score"); });
    let colTime = rawHeaders.findIndex(function(h) { return h.includes("time"); });
    let colCompleted = rawHeaders.findIndex(function(h) { return h.includes("puzzle") || h.includes("completed"); });
    let colAccuracy = rawHeaders.findIndex(function(h) { return h.includes("accuracy"); });
    let colDate = rawHeaders.findIndex(function(h) { return h.includes("date"); });
    
    // Fallbacks if headers differ
    if (colRank === -1) colRank = 0;
    if (colName === -1) colName = 1;
    if (colScore === -1) colScore = 2;
    if (colTime === -1) colTime = 3;
    if (colCompleted === -1) colCompleted = 4;
    if (colAccuracy === -1) colAccuracy = 5;
    if (colDate === -1) colDate = 6;

    for (let i = 1; i < lbRows.length; i++) {
      const row = lbRows[i];
      if (row[colName] || row[colRank]) {
        const timeVal = Number(row[colTime]) || 0;
        leaderboard.push({
          id: String(row[colRank] || i),
          name: String(row[colName] || "Anonymous"),
          score: Number(row[colScore]) || 0,
          time: timeVal,
          timeTaken: timeVal,
          puzzlesCompleted: Number(row[colCompleted]) || 5,
          accuracy: normalizeAccuracy_(row[colAccuracy]),
          date: formatSheetDate_(row[colDate])
        });
      }
    }
  }
  
  // 2. Read Sheet 3: Hall of Fame Recipes
  const recipes = [];
  const rcSheet = ss.getSheetByName("Hall of Fame");
  if (rcSheet && rcSheet.getLastRow() > 1) {
    const rcRows = rcSheet.getDataRange().getValues();
    const rawHeaders = rcRows[0].map(function(h) { return String(h).trim().toLowerCase(); });
    
    let colId = rawHeaders.findIndex(function(h) { return h === "recipe id" || h === "id"; });
    let colTitle = rawHeaders.findIndex(function(h) { return h.includes("title") || h.includes("recipe"); });
    let colCreator = rawHeaders.findIndex(function(h) { return h.includes("creator") || h.includes("chef") || h.includes("author"); });
    let colBread = rawHeaders.findIndex(function(h) { return h.includes("bread") || h.includes("carb"); });
    let colCheeses = rawHeaders.findIndex(function(h) { return h.includes("cheese"); });
    let colFillings = rawHeaders.findIndex(function(h) { return h.includes("filling") || h.includes("extra"); });
    let colToast = rawHeaders.findIndex(function(h) { return h.includes("toast"); });
    let colButter = rawHeaders.findIndex(function(h) { return h.includes("butter"); });
    let colRating = rawHeaders.findIndex(function(h) { return (h.includes("star") || h.includes("rating")) && !h.includes("count"); });
    let colCount = rawHeaders.findIndex(function(h) { return h.includes("count") || h.includes("vote"); });
    let colDate = rawHeaders.findIndex(function(h) { return h.includes("date"); });

    // Fallbacks if headers are missing
    if (colTitle === -1) colTitle = (colId === 0) ? 1 : 0;
    if (colCreator === -1) colCreator = (colId === 0) ? 2 : 1;
    if (colBread === -1) colBread = (colId === 0) ? 3 : 2;
    if (colCheeses === -1) colCheeses = (colId === 0) ? 4 : 3;
    if (colFillings === -1) colFillings = (colId === 0) ? 5 : 4;
    if (colToast === -1) colToast = (colId === 0) ? 6 : 5;
    if (colButter === -1) colButter = (colId === 0) ? 7 : 6;
    if (colRating === -1) colRating = (colId === 0) ? 8 : 7;
    if (colCount === -1) colCount = (colId === 0) ? 9 : 8;
    if (colDate === -1) colDate = (colId === 0) ? 10 : 9;

    for (let j = 1; j < rcRows.length; j++) {
      const r = rcRows[j];
      const titleVal = String(r[colTitle] || "").trim();
      if (!titleVal) continue;
      
      const idVal = (colId !== -1 && r[colId]) ? String(r[colId]) : ("recipe-" + j);
      const cheesesVal = String(r[colCheeses] || "").split(/[,;]\s*/).map(function(s) { return s.trim(); }).filter(Boolean);
      const fillingsVal = String(r[colFillings] || "").split(/[,;]\s*/).map(function(s) { return s.trim(); }).filter(Boolean);
      
      recipes.push({
        id: idVal,
        title: titleVal,
        name: titleVal,
        creator: String(r[colCreator] || "Anonymous Chef"),
        bread: String(r[colBread] || "sourdough"),
        carb: String(r[colBread] || "sourdough"),
        cheeses: cheesesVal,
        fillings: fillingsVal,
        extras: fillingsVal,
        toastLevel: Number(r[colToast]) || 4,
        toast: Number(r[colToast]) || 4,
        butterStyle: String(r[colButter] || "salted-butter"),
        butter: String(r[colButter] || "salted-butter"),
        rating: Number(r[colRating]) || 5.0,
        ratingsCount: Number(r[colCount]) || 1,
        votesCount: Number(r[colCount]) || 1,
        createdAt: formatSheetDate_(r[colDate])
      });
    }
  }
  
  return {
    leaderboard: leaderboard,
    recipes: recipes
  };
}

// Appends a new player score to Sheet 2: Leaderboard
function saveScore(entry) {
  if (!entry) {
    Logger.log("saveScore called without arguments.");
    return { status: "error", message: "No entry provided" };
  }
  setupSpreadsheet();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) return { status: "no_sheet" };
  const lbSheet = ss.getSheetByName("Leaderboard");
  if (!lbSheet) return { status: "no_sheet" };

  const lastCol = Math.max(lbSheet.getLastColumn(), 7);
  const rawHeaders = lbSheet.getRange(1, 1, 1, lastCol).getValues()[0].map(function(h) {
    return String(h).trim().toLowerCase();
  });

  const timeVal = Number(entry.timeTaken !== undefined ? entry.timeTaken : entry.time) || 0;
  const accVal = normalizeAccuracy_(entry.accuracy);
  const dateStr = formatSheetDate_(entry.date || new Date());

  const row = [];
  let accColIdx = -1;
  rawHeaders.forEach(function(h, idx) {
    if (h.includes("rank") || h === "id") {
      row.push(lbSheet.getLastRow());
    } else if (h.includes("player") || h.includes("name")) {
      row.push(entry.name || "Anonymous");
    } else if (h.includes("score")) {
      row.push(Number(entry.score) || 0);
    } else if (h.includes("time")) {
      row.push(timeVal);
    } else if (h.includes("puzzle") || h.includes("completed")) {
      row.push(Number(entry.puzzlesCompleted || entry.completed) || 5);
    } else if (h.includes("accuracy")) {
      accColIdx = idx + 1;
      row.push(accVal);
    } else if (h.includes("date")) {
      row.push(dateStr);
    } else {
      row.push("");
    }
  });

  lbSheet.appendRow(row);
  if (accColIdx > 0) {
    lbSheet.getRange(lbSheet.getLastRow(), accColIdx).setNumberFormat("0");
  }
  return { status: "success" };
}

// Appends a new sandwich recipe to Sheet 3: Hall of Fame (Dynamically aligned to Sheet headers!)
function saveRecipe(recipe) {
  if (!recipe) {
    Logger.log("saveRecipe called without arguments.");
    return { status: "error", message: "No recipe provided" };
  }
  setupSpreadsheet();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) return { status: "no_sheet" };
  const rcSheet = ss.getSheetByName("Hall of Fame");
  if (!rcSheet) return { status: "no_sheet" };

  const lastCol = Math.max(rcSheet.getLastColumn(), 10);
  const rawHeaders = rcSheet.getRange(1, 1, 1, lastCol).getValues()[0].map(function(h) {
    return String(h).trim().toLowerCase();
  });

  const row = [];
  rawHeaders.forEach(function(h, idx) {
    if (h === "recipe id" || h === "id") {
      row.push(recipe.id || Utilities.getUuid());
    } else if (h.includes("title") || h.includes("recipe")) {
      row.push(recipe.title || recipe.name || "Untitled Melt");
    } else if (h.includes("creator") || h.includes("chef") || h.includes("author")) {
      row.push(recipe.creator || "Anonymous Chef");
    } else if (h.includes("bread") || h.includes("carb")) {
      row.push(recipe.bread || recipe.carb || "White Bread");
    } else if (h.includes("cheese")) {
      const cheesesArr = Array.isArray(recipe.cheeses) ? recipe.cheeses : [recipe.cheeses];
      row.push(cheesesArr.filter(Boolean).join("; "));
    } else if (h.includes("filling") || h.includes("extra")) {
      const fillingsArr = Array.isArray(recipe.fillings || recipe.extras) ? (recipe.fillings || recipe.extras) : [];
      row.push(fillingsArr.filter(Boolean).join("; "));
    } else if (h.includes("toast")) {
      row.push(Number(recipe.toastLevel || recipe.toast || 4));
    } else if (h.includes("butter")) {
      row.push(recipe.butterStyle || recipe.butter || "salted-butter");
    } else if (h.includes("star") || (h.includes("rating") && !h.includes("count"))) {
      row.push(Number(recipe.rating || 5.0));
    } else if (h.includes("count") || h.includes("votes")) {
      row.push(Number(recipe.ratingsCount || recipe.votesCount || 1));
    } else if (h.includes("date")) {
      row.push(recipe.createdAt || recipe.date || new Date().toISOString().split("T")[0]);
    } else {
      row.push("");
    }
  });

  rcSheet.appendRow(row);
  return { status: "success" };
}

// Updates star rating and ratings count in Sheet 3: Hall of Fame
function rateRecipe(recipeIdOrTitle, starRating) {
  if (!recipeIdOrTitle) {
    Logger.log("rateRecipe called without identifier.");
    return { status: "error", message: "No recipe identifier provided" };
  }
  setupSpreadsheet();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) return { status: "no_sheet" };
  const rcSheet = ss.getSheetByName("Hall of Fame");
  if (!rcSheet || rcSheet.getLastRow() <= 1) return { status: "not_found" };

  const data = rcSheet.getDataRange().getValues();
  const rawHeaders = data[0].map(function(h) { return String(h).trim().toLowerCase(); });

  let colId = rawHeaders.findIndex(function(h) { return h === "recipe id" || h === "id"; });
  let colTitle = rawHeaders.findIndex(function(h) { return h.includes("title") || h.includes("recipe"); });
  if (colTitle === -1) colTitle = (colId === 0) ? 1 : 0;
  let colRating = rawHeaders.findIndex(function(h) { return (h.includes("star") || h.includes("rating")) && !h.includes("count"); });
  if (colRating === -1) colRating = (colId === 0) ? 8 : 7;
  let colCount = rawHeaders.findIndex(function(h) { return h.includes("count") || h.includes("vote"); });
  if (colCount === -1) colCount = (colId === 0) ? 9 : 8;

  const target = String(recipeIdOrTitle).trim().toLowerCase();
  for (let rIdx = 1; rIdx < data.length; rIdx++) {
    const rowId = (colId !== -1) ? String(data[rIdx][colId]).trim().toLowerCase() : "";
    const rowTitle = String(data[rIdx][colTitle]).trim().toLowerCase();

    if ((rowId && rowId === target) || (rowTitle && rowTitle === target)) {
      const currentRating = Number(data[rIdx][colRating]) || 5.0;
      const currentCount = Number(data[rIdx][colCount]) || 1;
      const newCount = currentCount + 1;
      const newRating = Number(((currentRating * currentCount + Number(starRating || 5)) / newCount).toFixed(1));

      rcSheet.getRange(rIdx + 1, colRating + 1).setValue(newRating);
      rcSheet.getRange(rIdx + 1, colCount + 1).setValue(newCount);
      return { status: "success", rating: newRating, count: newCount };
    }
  }
  return { status: "not_found" };
}
