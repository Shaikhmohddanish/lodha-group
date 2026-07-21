// ============================================================
// Google Apps Script - Form to Google Sheet + Email Notification
// ============================================================
// 
// SETUP INSTRUCTIONS:
// 1. Open your Google Sheet: https://docs.google.com/spreadsheets/d/1D8L7KIrgjKIIAi3C6SweSiTf2fy0Wm9DjMyAvuX8TVY/edit
// 2. Make sure you have a sheet tab named "responses" (rename "Sheet1" to "responses")
// 3. Add these headers in Row 1 of the "responses" sheet:
//    A1: Timestamp | B1: name | C1: email | D1: mobile | E1: country_code | F1: project | G1: utm_source | H1: utm_medium | I1: utm_campaign | J1: device | K1: city | L1: ip
// 4. Go to Extensions > Apps Script
// 5. Delete any existing code and paste this entire file
// 6. Click Deploy > New Deployment
// 7. Select Type: "Web app"
// 8. Set "Execute as": "Me"
// 9. Set "Who has access": "Anyone"
// 10. Click Deploy and copy the Web App URL
// 11. Paste that URL in index.html where it says GOOGLE_SCRIPT_URL
//     (Replace 'https://script.google.com/macros/s/AKfycbwYourScriptIdHere/exec' with your actual URL)
// ============================================================

var TO_ADDRESS = "skmohddanish@gmail.com";

// Format HTML email body
function formatMailBody(data, order) {
  let html = "<h3>New Form Submission:</h3>";
  const fields = order ? JSON.parse(order) : Object.keys(data);

  fields.forEach(key => {
    if (!["formDataNameOrder", "formGoogleSheetName", "formGoogleSendEmail", "honeypot"].includes(key)) {
      html += `<p><strong>${key}:</strong> ${sanitizeInput(data[key])}</p>`;
    }
  });

  // Add the Google Sheet link
  html += `<p><strong>View all submissions here:</strong> <a href="https://docs.google.com/spreadsheets/d/1D8L7KIrgjKIIAi3C6SweSiTf2fy0Wm9DjMyAvuX8TVY/edit?gid=0#gid=0" target="_blank">Google Sheet</a></p>`;

  return html;
}

// Sanitize user input
function sanitizeInput(input) {
  return HtmlService.createHtmlOutput(" ").appendUntrusted(input).getContent();
}

// Main POST handler
function doPost(e) {
  try {
    const params = e.parameters;
    const to = TO_ADDRESS;
    const order = params.formDataNameOrder;

    // Send email
    if (to) {
      MailApp.sendEmail({
        to: to,
        subject: "New Form Submission - Lodha Hanging Gardens",
        htmlBody: formatMailBody(params, order)
      });
    }

    // Save to Sheet
    saveToSheet(e);

    return ContentService.createTextOutput(
      JSON.stringify({ result: "success", data: params })
    ).setMimeType(ContentService.MimeType.JSON);

  } catch (error) {
    Logger.log(error);
    return ContentService.createTextOutput(
      JSON.stringify({ result: "error", error: error.message })
    ).setMimeType(ContentService.MimeType.JSON);
  }
}

// Save submission to Google Sheet
function saveToSheet(e) {
  const sheetName = e.parameters.formGoogleSheetName || "responses";
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
  
  if (!sheet) {
    Logger.log("Sheet '" + sheetName + "' not found. Creating it...");
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const newSheet = ss.insertSheet(sheetName);
    // Set default headers
    newSheet.getRange(1, 1, 1, 12).setValues([["Timestamp", "name", "email", "mobile", "country_code", "project", "utm_source", "utm_medium", "utm_campaign", "device", "city", "ip"]]);
    saveToSheetHelper(newSheet, e.parameters);
    return;
  }
  
  saveToSheetHelper(sheet, e.parameters);
}

function saveToSheetHelper(sheet, params) {
  const formData = getRelevantFields(params);
  let headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];

  // If headers are empty, set default ones
  if (headers.length === 0 || (headers.length === 1 && headers[0] === "")) {
    headers = ["Timestamp", "name", "email", "mobile", "country_code", "project", "utm_source", "utm_medium", "utm_campaign", "device", "city", "ip"];
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  }

  // Add missing headers
  Object.keys(formData).forEach(key => {
    if (!headers.includes(key)) {
      headers.push(key);
    }
  });

  // Update headers in sheet
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);

  // Prepare row data in order of headers
  const row = [new Date()];
  for (let i = 1; i < headers.length; i++) {
    const key = headers[i];
    const value = formData[key];
    row.push(Array.isArray(value) ? value.join(", ") : (value || ""));
  }

  // Append row
  sheet.appendRow(row);
}

// Filter and extract only relevant user fields
function getRelevantFields(data) {
  const skipKeys = ["formDataNameOrder", "formGoogleSheetName", "formGoogleSendEmail", "honeypot"];
  const result = {};
  Object.keys(data).forEach(key => {
    if (!skipKeys.includes(key)) {
      result[key] = data[key];
    }
  });
  return result;
}
