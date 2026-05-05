/**
 * Standalone Google Apps Script
 * Target: "Prior Auth AI — Master DB"
 * Task: CREATE or RECREATE exactly 3 sheets.
 */
function createSheetsTab2() {
  var targetName = "Prior Auth AI — Master DB";
  var ss;

  // Attempt to use the active spreadsheet if script is bound
  try {
    ss = SpreadsheetApp.getActiveSpreadsheet();
  } catch (e) {}

  // Fallback to finding the spreadsheet by name if standalone
  if (!ss) {
    var files = DriveApp.getFilesByName(targetName);
    if (files.hasNext()) {
      ss = SpreadsheetApp.open(files.next());
    } else {
      throw new Error('Spreadsheet "' + targetName + '" not found in Google Drive.');
    }
  }

  var sheetsConfig = [
    {
      name: "Patient_Auth_Request",
      color: "#FF0000", // Red
      headers: [
        "Request_ID", "Patient_Name", "DOB", "Gender", "Aadhaar_Last4", "ABHA_ID",
        "PMJAY_Beneficiary_ID", "Insurance_Type", "Policy_Number", "TPA_Name",
        "Insurer_Name", "Treating_Physician_HPR", "Hospital_HFR_ID", "Primary_ICD10",
        "Secondary_ICD10", "CPT_Code", "HBP_Package_Code", "Requested_Amount_INR",
        "Clinical_Justification", "Request_Date", "Urgency_Flag", "AI_Approval_Score",
        "Submission_Portal", "NHCX_Transaction_ID", "DPDP_Consent", "Submission_Channel",
        "Urgency_2hr_Flag", "Admission_Type", "Medico_Legal_Case_Flag",
        "Authentication_Consent_Flag", "Implant_Barcode", "Implant_Invoice_Number",
        "Enhancement_Flag", "Enhancement_Reason", "Pre_Op_Evidence_Uploaded_Flag",
        "Multiple_Procedure_Adj_Factor", "eRUPI_Eligible_Flag", "eRUPI_Voucher_Amount",
        "Discharge_Type"
      ],
      dropdowns: {
        4: ["M", "F", "Other"], // Col D
        8: ["PMJAY", "CGHS", "ECHS", "Private", "State", "ESI"], // Col H
        21: ["Routine", "Urgent", "Emergency"], // Col U
        23: ["NHA TMS", "TPA Portal", "CGHS Portal", "NHCX"], // Col W
        25: ["Yes", "No"], // Col Y
        26: ["NHCX", "PMJAY-TMS", "CGHS-Portal", "TPA-Portal"], // Col Z
        27: ["Yes", "No"], // Col AA
        28: ["Planned", "Emergency"], // Col AB
        29: ["Yes", "No"], // Col AC
        30: ["Yes", "No"], // Col AD
        33: ["Yes", "No"], // Col AG
        35: ["Yes", "No"], // Col AI
        37: ["Yes", "No"], // Col AK
        39: ["Normal", "LAMA", "DAMA", "Death"] // Col AM
      }
    },
    {
      name: "Insurer_TPA_Master",
      color: "#800080", // Purple
      headers: [
        "Payer_ID", "Payer_Name", "Payer_Type", "TPA_Associated", "Auth_Portal_URL",
        "TAT_Routine_Days", "TAT_Emergency_Hours", "Auth_Form_Format",
        "Denial_Appeal_Window_Days", "IRDAI_Reg_Number", "Contact_Auth_Team",
        "Common_Denial_Codes", "PPN_Network", "Approval_Rate_Avg", "NHCX_Integrated",
        "TAT_1hr_Compliant", "Settlement_15day", "Bima_Bharosa_CMS_Integrated",
        "GRO_Contact_Email", "GIPSA_Package_Applicable", "TAT_3hr_Discharge_Compliant"
      ],
      dropdowns: {
        3: ["Govt", "PSU", "Private", "TPA"], // Col C
        8: ["PDF", "Portal", "API", "Email"], // Col H
        13: ["Yes", "No"], // Col M
        15: ["Yes", "No"], // Col O
        16: ["Yes", "No"], // Col P
        17: ["Yes", "No"], // Col Q
        18: ["Yes", "No"], // Col R
        20: ["Yes", "No"], // Col T
        21: ["Yes", "No"]  // Col U
      }
    },
    {
      name: "Auth_Tracker",
      color: "#CCAA00", // Gold/Yellow
      headers: [
        "Request_ID", "Patient_Name", "Payer_Name", "Submission_Date",
        "Expected_Decision_Date", "Current_Status", "Auth_Number", "Approved_Amount_INR",
        "Auth_Valid_From", "Auth_Valid_To", "Denial_Reason_Code", "Denial_Reason_Text",
        "Appeal_Filed", "Appeal_Outcome", "Follow_Up_Due_Date", "Assigned_To", "Notes",
        "TAT_SLA_Met", "TAT_1hr_Met", "TAT_15day_Met", "Auto_Approve_Flag",
        "Interest_Penalty_INR", "NHCX_TX_ID", "Discharge_Request_Time",
        "Discharge_Auth_Time", "TAT_3hr_Discharge_Met", "Insurer_Delay_Penalty_INR",
        "Query_Raised_Date", "Query_Response_Date", "Policy_Duration_Months",
        "Grievance_GRO_Filed_Date", "Ombudsman_Penalty_INR"
      ],
      dropdowns: {
        6: ["Submitted", "Pending Info", "Approved", "Denied", "Appeal"], // Col F
        13: ["Yes", "No", "In Progress"], // Col M
        14: ["Won", "Lost", "Pending"], // Col N
        18: ["Yes", "No"], // Col R
        19: ["Yes", "No"], // Col S
        20: ["Yes", "No"], // Col T
        21: ["Yes", "No"], // Col U
        26: ["Yes", "No"]  // Col Z
      },
      formulas: {
        5: '=IF(D2<>"", D2+VLOOKUP(C2,Insurer_TPA_Master!B:F,5,0), "")', // Col E
        15: '=IF(D2<>"", D2+2, "")' // Col O
      }
    }
  ];

  sheetsConfig.forEach(function(config) {
    var existingSheet = ss.getSheetByName(config.name);

    // Create new sheet with temp name to avoid 'cannot delete last sheet' error
    // if this script is run on a spreadsheet holding ONLY the target sheet.
    var sheet = ss.insertSheet(config.name + "_temp");

    if (existingSheet) {
      ss.deleteSheet(existingSheet);
    }
    sheet.setName(config.name);

    // Adjust total rows to exactly 1000
    var maxRows = sheet.getMaxRows();
    if (maxRows < 1000) {
      sheet.insertRowsAfter(maxRows, 1000 - maxRows);
    } else if (maxRows > 1000) {
      sheet.deleteRows(1001, maxRows - 1000);
    }

    // Adjust total columns exactly to header length
    var maxCols = sheet.getMaxColumns();
    var targetCols = config.headers.length;
    if (maxCols < targetCols) {
      sheet.insertColumnsAfter(maxCols, targetCols - maxCols);
    } else if (maxCols > targetCols) {
      sheet.deleteColumns(targetCols + 1, maxCols - targetCols);
    }

    // 1. Set tab color
    sheet.setTabColor(config.color);

    // 2. Set headers
    sheet.getRange(1, 1, 1, targetCols).setValues([config.headers]);

    // 3. Header formatting
    sheet.getRange(1, 1, 1, targetCols)
      .setFontWeight("bold")
      .setBackground("#1a1a2e")
      .setFontColor("#FFFFFF");

    // 4. Freeze Row 1
    sheet.setFrozenRows(1);

    // 5. Alternating rows formatting (Rows 2-1000)
    var dataRange = sheet.getRange(2, 1, 999, targetCols);
    var banding = dataRange.applyRowBanding(SpreadsheetApp.BandingTheme.LIGHT_GREY, false, false);
    banding.setFirstRowColor("#ffffff").setSecondRowColor("#f8f9fa");

    // 6. Set Dropdowns for rows 2-1000
    if (config.dropdowns) {
      for (var colIndex in config.dropdowns) {
        var rule = SpreadsheetApp.newDataValidation()
          .requireValueInList(config.dropdowns[colIndex], true)
          .build();
        sheet.getRange(2, parseInt(colIndex), 999, 1).setDataValidation(rule);
      }
    }

    // 7. Set Formulas for rows 2-1000
    if (config.formulas) {
      for (var colIndex in config.formulas) {
        // Apps Script automatically adjusts relative cell references (like D2->D3) down the column
        sheet.getRange(2, parseInt(colIndex), 999, 1).setFormula(config.formulas[colIndex]);
      }
    }

    // 8. Auto-resize all columns to fit the content perfectly
    for (var i = 1; i <= targetCols; i++) {
      sheet.autoResizeColumn(i);
    }
  });
}
