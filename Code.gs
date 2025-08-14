// The ID of the Google Sheet that will act as our database.
// Please replace this with the actual ID of your Google Sheet.
const SPREADSHEET_ID = "YOUR_SPREADSHEET_ID_HERE";

// Names of the individual sheets within the spreadsheet.
const DONORS_SHEET_NAME = "Donors";
const DONATIONS_SHEET_NAME = "Donations";
const LOG_SHEET_NAME = "Log";

// --- Main Web App Functions ---

/**
 * Serves the main HTML page of the web application.
 * This is the entry point when a user visits the app's URL.
 */
function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('Index')
      .setTitle('Donation Tracker')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT);
}

/**
 * Includes the content of other HTML files into the main template.
 * This allows for modular and organized HTML, CSS, and JavaScript.
 * @param {string} filename The name of the file to include.
 * @return {string} The content of the requested file.
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

// --- Utility Functions ---

/**
 * Gets a specific sheet by its name from the active spreadsheet.
 * @param {string} sheetName The name of the sheet to retrieve.
 * @return {Sheet} The Google Sheet object.
 */
function getSheet(sheetName) {
  try {
    const spreadsheet = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = spreadsheet.getSheetByName(sheetName);
    if (!sheet) {
      // If sheet doesn't exist, create it with default headers
      return createSheetWithHeaders(spreadsheet, sheetName);
    }
    return sheet;
  } catch (e) {
    // If SPREADSHEET_ID is invalid or other access error
    throw new Error("Could not access the spreadsheet. Please check if SPREADSHEET_ID is correct and you have access rights.");
  }
}

/**
 * Creates a new sheet with predefined headers if it doesn't exist.
 * @param {Spreadsheet} spreadsheet The spreadsheet object.
 * @param {string} sheetName The name of the sheet to create.
 * @return {Sheet} The newly created sheet.
 */
function createSheetWithHeaders(spreadsheet, sheetName) {
    const newSheet = spreadsheet.insertSheet(sheetName);
    let headers = [];
    if (sheetName === DONORS_SHEET_NAME) {
        headers = ["Donor ID", "Donor Name", "Area Code", "District", "Village/Town", "Phone No", "WhatsApp No", "Email"];
    } else if (sheetName === DONATIONS_SHEET_NAME) {
        headers = ["Donation ID", "Donor ID", "Donation Amount", "Collector Name", "Donation Date", "Recorded By"];
    } else if (sheetName === LOG_SHEET_NAME) {
        headers = ["Timestamp", "User", "Action", "Details"];
    }
    if (headers.length > 0) {
        newSheet.appendRow(headers);
    }
    return newSheet;
}


/**
 * Logs an action to the Log sheet for auditing purposes.
 * @param {string} action The action performed (e.g., "ADD_DONOR").
 * @param {string} details A description of the action.
 */
function logAction(action, details) {
  try {
    const logSheet = getSheet(LOG_SHEET_NAME);
    const user = Session.getActiveUser().getEmail();
    const timestamp = new Date();
    logSheet.appendRow([timestamp, user, action, details]);
  } catch(e) {
    console.error("Failed to log action: " + e.message);
  }
}


// --- Donor Management Functions ---

/**
 * Retrieves all donors from the Donors sheet.
 * @return {Array<Object>} An array of donor objects.
 */
function getDonors() {
  const donorsSheet = getSheet(DONORS_SHEET_NAME);
  if (donorsSheet.getLastRow() < 2) return []; // No data
  const data = donorsSheet.getDataRange().getValues();
  const headers = data.shift();

  const donors = data.map(row => {
    let donor = {};
    headers.forEach((header, i) => {
      // Ensure we don't try to access an index that doesn't exist
      donor[header] = row[i] !== undefined ? row[i] : "";
    });
    return donor;
  });

  return donors;
}

/**
 * Searches for donors by ID or name.
 * @param {string} searchId The ID to search for.
 * @param {string} searchName The name to search for.
 * @return {Array<Object>} An array of matching donor objects.
 */
function searchDonors(searchId, searchName) {
  const allDonors = getDonors();
  let filteredDonors = allDonors;

  if (searchId) {
    filteredDonors = filteredDonors.filter(donor => donor['Donor ID'] && donor['Donor ID'].toString().trim() === searchId.trim());
  }

  if (searchName) {
    filteredDonors = filteredDonors.filter(donor => donor['Donor Name'] && donor['Donor Name'].toLowerCase().includes(searchName.toLowerCase()));
  }

  return filteredDonors;
}


/**
 * Adds a new donor to the Donors sheet.
 * @param {Object} donor The donor object to add.
 * @return {Object} A success or error message.
 */
function addDonor(donor) {
  try {
    const donorsSheet = getSheet(DONORS_SHEET_NAME);
    const headers = donorsSheet.getRange(1, 1, 1, donorsSheet.getLastColumn()).getValues()[0];

    const newId = "D" + new Date().getTime();
    donor['Donor ID'] = newId;

    const newRow = headers.map(header => donor[header] || "");

    donorsSheet.appendRow(newRow);
    logAction("ADD_DONOR", `Added new donor: ${donor['Donor Name']} (ID: ${newId})`);
    return { status: "success", message: "Donor added successfully!", donor: donor };
  } catch (e) {
    logAction("ERROR", `Failed to add donor: ${e.message}`);
    return { status: "error", message: `Failed to add donor: ${e.message}` };
  }
}

/**
 * Updates an existing donor's information.
 * @param {Object} donor The donor object with updated information.
 * @return {Object} A success or error message.
 */
function updateDonor(donor) {
  try {
    const donorsSheet = getSheet(DONORS_SHEET_NAME);
    const data = donorsSheet.getDataRange().getValues();
    const headers = data[0];
    const donorIdCol = headers.indexOf('Donor ID');
    if (donorIdCol === -1) throw new Error("'Donor ID' column not found.");

    let rowIndex = -1;
    for (let i = 1; i < data.length; i++) {
      if (data[i][donorIdCol] && data[i][donorIdCol].toString() === donor['Donor ID'].toString()) {
        rowIndex = i;
        break;
      }
    }

    if (rowIndex === -1) throw new Error("Donor not found.");

    const newRow = headers.map(header => donor[header] || "");
    donorsSheet.getRange(rowIndex + 1, 1, 1, newRow.length).setValues([newRow]);

    logAction("UPDATE_DONOR", `Updated donor: ${donor['Donor Name']} (ID: ${donor['Donor ID']})`);
    return { status: "success", message: "Donor updated successfully!", donor: donor };
  } catch (e) {
    logAction("ERROR", `Failed to update donor: ${e.message}`);
    return { status: "error", message: `Failed to update donor: ${e.message}` };
  }
}


/**
 * Deletes a donor from the Donors sheet.
 * @param {string} donorId The ID of the donor to delete.
 * @return {Object} A success or error message.
 */
function deleteDonor(donorId) {
  try {
    const donorsSheet = getSheet(DONORS_SHEET_NAME);
    const data = donorsSheet.getDataRange().getValues();
    const donorIdCol = data[0].indexOf('Donor ID');
    if (donorIdCol === -1) throw new Error("'Donor ID' column not found.");

    let rowIndex = -1;
    for (let i = 1; i < data.length; i++) {
      if (data[i][donorIdCol] && data[i][donorIdCol].toString() === donorId.toString()) {
        rowIndex = i;
        break;
      }
    }

    if (rowIndex === -1) throw new Error("Donor not found.");

    const donorName = data[rowIndex][data[0].indexOf('Donor Name')];
    donorsSheet.deleteRow(rowIndex + 1);

    logAction("DELETE_DONOR", `Deleted donor: ${donorName} (ID: ${donorId})`);
    return { status: "success", message: "Donor deleted successfully!" };
  } catch (e) {
    logAction("ERROR", `Failed to delete donor: ${e.message}`);
    return { status: "error", message: `Failed to delete donor: ${e.message}` };
  }
}


// --- Donation Management Functions ---

/**
 * Adds a new donation record to the Donations sheet.
 * @param {Object} donation The donation object to add.
 * @return {Object} A success or error message.
 */
function addDonation(donation) {
  try {
    const donationsSheet = getSheet(DONATIONS_SHEET_NAME);

    const newId = "T" + new Date().getTime(); // T for Transaction
    const timestamp = new Date();

    donationsSheet.appendRow([
      newId,
      donation.donorId,
      donation.amount,
      donation.collectorName,
      timestamp,
      Session.getActiveUser().getEmail()
    ]);

    logAction("ADD_DONATION", `Added donation of ${donation.amount} for Donor ID: ${donation.donorId}`);
    return { status: "success", message: "Donation recorded successfully!" };
  } catch (e) {
    logAction("ERROR", `Failed to record donation: ${e.message}`);
    return { status: "error", message: `Failed to record donation: ${e.message}` };
  }
}


/**
 * Retrieves all donation records from the Donations sheet.
 * @return {Array<Object>} An array of donation objects.
 */
function getDonations() {
  const donationsSheet = getSheet(DONATIONS_SHEET_NAME);
  if (donationsSheet.getLastRow() < 2) return []; // No data
  const data = donationsSheet.getDataRange().getValues();
  const headers = data.shift();

  // For enriching donation data with donor names
  const donors = getDonors();
  const donorNameMap = donors.reduce((map, donor) => {
      map[donor['Donor ID']] = donor['Donor Name'];
      return map;
  }, {});

  const donations = data.map(row => {
    let donation = {};
    headers.forEach((header, i) => {
      donation[header] = row[i] !== undefined ? row[i] : "";
    });
    // Add donor name for easier display in the UI
    donation['Donor Name'] = donorNameMap[donation['Donor ID']] || 'Unknown Donor';
    return donation;
  });

  return donations.sort((a, b) => new Date(b['Donation Date']) - new Date(a['Donation Date'])); // Sort by most recent
}

/**
 * Updates an existing donation record.
 * @param {Object} donation The donation object with updated info.
 * @return {Object} A success or error message.
 */
function updateDonation(donation) {
  try {
    const sheet = getSheet(DONATIONS_SHEET_NAME);
    const data = sheet.getDataRange().getValues();
    const headers = data[0];
    const idCol = headers.indexOf('Donation ID');
    if (idCol === -1) throw new Error("'Donation ID' column not found.");

    let rowIndex = -1;
    for (let i = 1; i < data.length; i++) {
      if (data[i][idCol] && data[i][idCol].toString() === donation['Donation ID'].toString()) {
        rowIndex = i;
        break;
      }
    }

    if (rowIndex === -1) throw new Error("Donation record not found.");

    // Reconstruct the row to ensure column order is correct
    const newRow = headers.map(header => donation[header] || "");
    sheet.getRange(rowIndex + 1, 1, 1, newRow.length).setValues([newRow]);

    logAction("UPDATE_DONATION", `Updated donation ID: ${donation['Donation ID']}`);
    return { status: "success", message: "Donation updated successfully!" };
  } catch (e) {
    logAction("ERROR", `Failed to update donation: ${e.message}`);
    return { status: "error", message: `Failed to update donation: ${e.message}` };
  }
}

/**
 * Deletes a donation record from the Donations sheet.
 * @param {string} donationId The ID of the donation to delete.
 * @return {Object} A success or error message.
 */
function deleteDonation(donationId) {
  try {
    const sheet = getSheet(DONATIONS_SHEET_NAME);
    const data = sheet.getDataRange().getValues();
    const idCol = data[0].indexOf('Donation ID');
    if (idCol === -1) throw new Error("'Donation ID' column not found.");

    let rowIndex = -1;
    for (let i = 1; i < data.length; i++) {
      if (data[i][idCol] && data[i][idCol].toString() === donationId.toString()) {
        rowIndex = i;
        break;
      }
    }

    if (rowIndex === -1) throw new Error("Donation record not found.");

    sheet.deleteRow(rowIndex + 1);

    logAction("DELETE_DONATION", `Deleted donation ID: ${donationId}`);
    return { status: "success", message: "Donation deleted successfully!" };
  } catch (e) {
    logAction("ERROR", `Failed to delete donation: ${e.message}`);
    return { status: "error", message: `Failed to delete donation: ${e.message}` };
  }
}
