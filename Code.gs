function sortNamesByLastNameIsolated() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();

  var startRow = 2;
  var numRows = sheet.getLastRow() - startRow + 1;

  var nameRange = sheet.getRange(startRow, 1, numRows, 1);
  var fullNames = nameRange.getValues();

  // Sort the list of full names based on the last name component, handling empty cells
  fullNames.sort(function(a, b) {
    // Ensure 'a' and 'b' contain strings before trying to split them
    var nameA = String(a).trim();
    var nameB = String(b).trim();

    // Handle empty rows during sort: push empty entries to the bottom
    if (nameA === "") return 1;
    if (nameB === "") return -1;
    if (nameA === "" && nameB === "") return 0;

    // Extract last names for comparison
    var lastNameA = nameA.split(' ').pop().toLowerCase();
    var lastNameB = nameB.split(' ').pop().toLowerCase();

    if (lastNameA < lastNameB) return -1;
    if (lastNameA > lastNameB) return 1;
    return 0;
  });

  // Clear ONLY Column A
  nameRange.clearContent();

  // Write the sorted full names back to Column A
  nameRange.setValues(fullNames);

  SpreadsheetApp.getUi().alert('Data sorted successfully!');

}

function sortDataByLastName() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  var range = sheet.getRange("A2:B" + sheet.getLastRow());

  // Sorts the data. The '1' indicates sorting by the first column in the defined range (Column A).
  range.sort({column: 1, ascending: true});

  SpreadsheetApp.getUi().alert('Data Sorted Successfully!');
}

function generateCommaList() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  
  var lastRow = sheet.getLastRow();
  
  if (lastRow < 2) {
    SpreadsheetApp.getUi().alert('No names found in Column B to process.');
    return;
  }
  
  var nameRange = sheet.getRange("B2:B" + lastRow);
  
  var namesArray = nameRange.getValues();
  
  var namesList = [];
  for (var i = 0; i < namesArray.length; i++) {
    var name = namesArray[i][0];
    // Ensures the name is not null, undefined, or an empty string
    if (name && String(name).trim() !== "") {
      namesList.push(String(name).trim());
    }
  }

  var commaSeparatedNames = namesList.join(', ');
  
  sheet.getRange("G1").setValue(commaSeparatedNames);

  SpreadsheetApp.getUi().alert('Comma list generated successfully in G1!');
}

function generateCommaList2() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  
  var lastRow = sheet.getLastRow();
  
  if (lastRow < 2) {
    SpreadsheetApp.getUi().alert('No names found in Column A to process.');
    return;
  }
  
  var nameRange = sheet.getRange("A2:A" + lastRow);
  
  var namesArray = nameRange.getValues();
  
  var namesList = [];
  for (var i = 0; i < namesArray.length; i++) {
    var name = namesArray[i][0];
    // Ensures the name is not null, undefined, or an empty string
    if (name && String(name).trim() !== "") {
      namesList.push(String(name).trim());
    }
  }

  var commaSeparatedNames = namesList.join(', ');
  
  sheet.getRange("G1").setValue(commaSeparatedNames);

  SpreadsheetApp.getUi().alert('Comma list generated successfully in G1!');
}
