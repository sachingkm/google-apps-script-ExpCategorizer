/**
 * @google.script.run
 */
/**
 * Efficiently categorizes financial data based on a set of rules.
 * This script is optimized to prevent timeouts on large datasets.
 *
 * @google.script.run
 */
function categorizeData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const detailsSheet = ss.getSheetByName("Details");
  const categoryRulesSheet = ss.getSheetByName("Category Rules");
  const timeZone = ss.getSpreadsheetTimeZone(); // Use spreadsheet's timezone for consistency

  // --- 1. BATCH READ ---
  // Read all data from sheets into memory at once to minimize API calls.
  const detailsRange = detailsSheet.getDataRange();
  const detailsData = detailsRange.getValues();
  // Skip header row for rules
  const rulesData = categoryRulesSheet.getRange(2, 1, categoryRulesSheet.getLastRow() - 1, 3).getValues();

  // --- 2. PRE-PROCESS & INDEX ---
  // Create a map of rows that need categorization.
  // The key is the row index (in detailsData), and the value is the description.
  // This is much faster for lookups and deletions than filtering an array repeatedly.
  const uncategorizedRows = new Map();
  const detailsHeader = detailsData[0].map(h => h.toString().trim());
  const categoryColIdx = detailsHeader.indexOf("Category");
  const descriptionColIdx = detailsHeader.indexOf("Description");
  const dateColIdx = detailsHeader.indexOf("Date");
  const incomeExpenseColIdx = detailsHeader.indexOf("Income/Expense");
  const yearMonthColIdx = detailsHeader.indexOf("Year-Month");
  const monthYearColIdx = detailsHeader.indexOf("Month-Year");
  const yearColIdx = detailsHeader.indexOf("Year");

  if (categoryColIdx === -1 || descriptionColIdx === -1 || dateColIdx === -1) {
    SpreadsheetApp.getUi().alert("Error: Could not find required columns (e.g., 'Category', 'Description', 'Date') in the 'Details' sheet. Please check the headers.");
    return;
  }
  
  // Start from row 1 to skip header
  for (let i = 1; i < detailsData.length; i++) {
    // Check if category is empty and description is not
    if (detailsData[i][categoryColIdx] === "" && detailsData[i][descriptionColIdx] !== "") {
      uncategorizedRows.set(i, detailsData[i][descriptionColIdx].toString().toUpperCase());
    }
  }

  const initialCount = uncategorizedRows.size;
  if (initialCount === 0) {
    Logger.log("No rows to categorize.");
    SpreadsheetApp.getUi().alert("All rows are already categorized.");
    return;
  }
  Logger.log(`Found ${initialCount} rows to categorize.`);

  // --- 3. CORE LOGIC: APPLY RULES EFFICIENTLY ---
  // For each rule, iterate through the *remaining* uncategorized rows.
  rulesData.forEach(ruleRow => {
    const stringToMatch = ruleRow[0].toString().toUpperCase();
    const categoryToAssign = ruleRow[1];
    const incomeToAssign = ruleRow[2] || "Expense"; // Default to "Expense" if blank

    // If there are no more rows to categorize, we can stop checking rules.
    if (uncategorizedRows.size === 0) {
      return;
    }
    
    // If the rule is invalid, skip it.
    if (!stringToMatch || !categoryToAssign) {
      return;
    }

    const categorizedInThisPass = [];

    // Iterate over the map of uncategorized rows
    for (const [rowIndex, description] of uncategorizedRows.entries()) {
      if (description.includes(stringToMatch)) {
        // A match is found, so we update the main data array
        const rowToUpdate = detailsData[rowIndex];
        
        rowToUpdate[categoryColIdx] = categoryToAssign;
        rowToUpdate[incomeExpenseColIdx] = incomeToAssign;

        // Process dates only when a category is assigned
        const dateValue = new Date(rowToUpdate[dateColIdx]);
        if (!isNaN(dateValue.getTime())) {
            rowToUpdate[yearMonthColIdx] = Utilities.formatDate(dateValue, timeZone, "yyyy-MM");
            rowToUpdate[monthYearColIdx] = Utilities.formatDate(dateValue, timeZone, "MM-yyyy");
            rowToUpdate[yearColIdx] = Utilities.formatDate(dateValue, timeZone, "yyyy");
        }
        
        // Add the index to a list to be removed from the map later.
        // We don't remove from the map while iterating over it.
        categorizedInThisPass.push(rowIndex);
      }
    }

    // Now, remove the newly categorized rows from the map so we don't check them again.
    categorizedInThisPass.forEach(rowIndex => {
      uncategorizedRows.delete(rowIndex);
    });
  });

  // --- 4. BATCH WRITE ---
  // Write the entire updated data array back to the sheet in a single call.
  if (initialCount > uncategorizedRows.size) {
    detailsRange.setValues(detailsData);
    const categorizedCount = initialCount - uncategorizedRows.size;
    Logger.log(`Successfully categorized ${categorizedCount} rows. ${uncategorizedRows.size} rows remain uncategorized.`);
    SpreadsheetApp.getUi().alert(`Categorization complete. Updated ${categorizedCount} rows.`);
  } else {
    Logger.log("No new categories were assigned.");
    SpreadsheetApp.getUi().alert("No matching rules found for the uncategorized rows.");
  }
}

/*
function categorizeData() {
  // get the necessary sheets
  const detailsSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Details");
  const categoryRulesSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Category Rules");

  // select rows in Details sheet where Category column has no value
  const detailsData = detailsSheet.getDataRange().getValues();
  let emptyCategoryRows = [];

  // Collect rows with empty Category column (batch processing)
  for (let i = 0; i < detailsData.length; i++) {
    if (detailsData[i][4] === "") { // assuming Category column is fifth column (index 4)
      emptyCategoryRows.push(i);
    }
  }

  console.log(`Found ${emptyCategoryRows.length} rows with empty Category column`);

  // loop through emptyCategoryRows
  const categoryRulesData = categoryRulesSheet.getDataRange().getValues();
  emptyCategoryRows.forEach(rowIndex => {
    const emptyCategoryRow = detailsData[rowIndex];
    const description = emptyCategoryRow[2].toUpperCase(); // assuming Description column is third column (index 2)

    let dateValue = emptyCategoryRow[1];
    if (!(dateValue instanceof Date)) {
      dateValue = new Date(dateValue);
      if (isNaN(dateValue.getTime())) {
        console.error(`Invalid date at row ${rowIndex + 1}`);
        return; // Skip processing this row if the date is invalid
      }
    }

    const timeZone = Session.getScriptTimeZone(); // Get the current script's time zone
    const yearValue = Utilities.formatDate(dateValue, timeZone, "yyyy"); // Get year as "YYYY" format
    const yearMonthValue = Utilities.formatDate(dateValue, timeZone, "yyyy-MM"); // Get year and month as "YYYY-MM" format
    const monthYearValue = Utilities.formatDate(dateValue, timeZone, "MM-yyyy"); // Get month and year as "MM-YYYY" format

    console.log(`Checking row ${rowIndex} with description "${description}"`);
    
    // loop through rows in Category Rules sheet
    for (let i = 1; i < categoryRulesData.length; i++) { // assuming first row is header row
      const ruleRow = categoryRulesData[i];
      const stringToMatch = ruleRow[0].toUpperCase(); // assuming String Contains column is first column (index 0)
      const categoryToAssign = ruleRow[1]; // assuming Then Category column is second column (index 1)
      const incomeToAssign = ruleRow[2]; // assuming Income/Expense column is third column (index 2)

      console.log(`Checking rule: stringToMatch="${stringToMatch}", categoryToAssign="${categoryToAssign}"`);

      // check if description contains string to match
      if (description.includes(stringToMatch)) {
        console.log(`Match found, assigning category "${categoryToAssign}"`);
        // assign category
        emptyCategoryRow[4] = categoryToAssign; // assuming Category column is fifth column (index 4)
        emptyCategoryRow[5] = (incomeToAssign === "") ? "Expense" : incomeToAssign; // assuming Income/Expense column is sixth column (index 5)
        emptyCategoryRow[7] = yearMonthValue; // assuming Year-Month column is eighth column (index 7)
        emptyCategoryRow[8] = monthYearValue; // assuming Month-Year column is ninth column (index 8)
        emptyCategoryRow[9] = yearValue; // assuming Year column is tenth column (index 9)
        break; // no need to check further rules
      } else {
        console.log(`No match found for rule`);
      }
    }
  });

  // update Details sheet with new category values
  detailsSheet.getRange(1, 1, detailsData.length, detailsData[0].length).setValues(detailsData);
  console.log(`Updated Details sheet with new category values`);
}
*/

/*
function categorizeData() {
  // get the necessary sheets
  const detailsSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Details");
  const categoryRulesSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Category Rules");

  // select rows in Details sheet where Category column has no value
  const detailsData = detailsSheet.getDataRange().getValues();
  const emptyCategoryRows = detailsData.filter(row => row[4] === ""); // assuming Category column is fifth column (index 4) --I want to filter by month for emptiness but later change it back to index of 4
//  console.log(`Found ${emptyCategoryRows.length} rows with empty Category column`);

  // loop through emptyCategoryRows
  emptyCategoryRows.forEach(emptyCategoryRow => {
    const description = emptyCategoryRow[2].toUpperCase(); // assuming Description column is third column (index 2)
    var dateValue = emptyCategoryRow[1]; // Get date value from first column in active row
    var timeZone = Session.getScriptTimeZone(); // Get the current script's time zone
    var yearValue = Utilities.formatDate(dateValue, timeZone, "yyyy"); // Get year as "YYYY" format with Pacific Time offset
    var yearMonthValue = Utilities.formatDate(dateValue, timeZone, "yyyy-MM"); // Get year and month as "YYYY-MM" format with Pacific Time offset
    var monthYearValue = Utilities.formatDate(dateValue, timeZone, "MM-yyyy"); // Get month and year as "MM-YYYY" format with Pacific Time offset

//    console.log(`Checking row ${emptyCategoryRow[0]} with description "${description}"`);
//    console.log(`Checking row ${emptyCategoryRow[1]} with year value "${yearValue}"`);
//    console.log(`Checking row ${emptyCategoryRow[1]} with year month "${yearMonthValue}"`);
//    console.log(`Checking row ${emptyCategoryRow[1]} with month year "${monthYearValue}"`);

    // loop through rows in Category Rules sheet
    const categoryRulesData = categoryRulesSheet.getDataRange().getValues();
    for (let i = 1; i < categoryRulesData.length; i++) { // assuming first row is header row
      const ruleRow = categoryRulesData[i];
      const stringToMatch = ruleRow[0].toUpperCase(); // assuming String Contains column is first column (index 0)
      const categoryToAssign = ruleRow[1]; // assuming Then Category column is second column (index 1)
    //  console.log(`Checking rule: stringToMatch="${stringToMatch}", categoryToAssign="${categoryToAssign}"`);
      const incomeToAssign = ruleRow[2]; // assuming Then Category column is second column (index 1)
    //  console.log(`Checking rule: stringToMatch="${stringToMatch}", categoryToAssign="${categoryToAssign}"`);
      // check if description contains string to match
      if (description.includes(stringToMatch)) {
      //  console.log(`Match found, assigning category "${categoryToAssign}"`);
        // check if category already assigned in Details sheet
        if (emptyCategoryRow[4] === "") { // assuming Category column is fifth column (index 4)
          // assign category
          emptyCategoryRow[4] = categoryToAssign; // assuming Category column is fifth column (index 4)
        //  console.log(`Category "${categoryToAssign}" assigned to row ${emptyCategoryRow[0]}`);
          emptyCategoryRow[5] = (incomeToAssign === "") ? "Expense" : incomeToAssign; // assuming Category column is sixth column (index 5)
        //  console.log(`Category "${categoryToAssign}" assigned to row ${emptyCategoryRow[5]}`);
          emptyCategoryRow[7] = yearMonthValue; // assuming Category column is fifth column (index 7)
        //  console.log(`yearMonthValue "${yearMonthValue}" assigned to row ${emptyCategoryRow[0]}`);
          emptyCategoryRow[8] = monthYearValue; // assuming Category column is fifth column (index 9)
        //  console.log(`yearValue "${yearValue}" assigned to row ${emptyCategoryRow[0]}`);
          emptyCategoryRow[9] = yearValue; // assuming Category column is fifth column (index 8)
        //  console.log(`monthYearValue "${yearMonthValue}" assigned to row ${emptyCategoryRow[0]}`);
  
        }
        break; // no need to check further rules
      } else {
      //  console.log(`No match found for rule`);
      }
    }
  });

  // update Details sheet with new category values
  detailsSheet.getDataRange().setValues(detailsData);
 // console.log(`Updated Details sheet with new category values`);
}
*/
