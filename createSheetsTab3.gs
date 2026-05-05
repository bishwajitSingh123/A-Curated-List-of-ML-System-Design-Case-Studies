function createSheetsTab3() {
  var targetSpreadsheetName = "Prior Auth AI — Master DB";
  var ss;

  try {
    ss = SpreadsheetApp.getActiveSpreadsheet();
  } catch (e) {
    // We are likely not bound to a spreadsheet
  }

  if (!ss || ss.getName() !== targetSpreadsheetName) {
    var files = DriveApp.getFilesByName(targetSpreadsheetName);
    if (files.hasNext()) {
      ss = SpreadsheetApp.open(files.next());
    } else {
      ss = SpreadsheetApp.create(targetSpreadsheetName);
    }
  }

  var sheetsConfig = [
    {
      name: "Doc_Checklist",
      color: "#008080",
      headers: [
        "Doc_ID", "Document_Name", "Document_Type", "Required_For_CPT",
        "Required_For_HBP", "Required_For_Payer", "Mandatory_Optional", "Max_Age_Days",
        "Format_Accepted", "AI_Verify_Possible", "Denial_If_Missing", "India_Specific_Doc",
        "Requires_Video_Evidence", "Requires_Geotagging", "On_Bed_Photo_Required",
        "Requires_Barcode_Or_Pouch", "Requires_Physical_Seal_Signature"
      ],
      dropdowns: [
        { col: 3, values: ["Clinical", "Administrative", "ID", "Financial"] },
        { col: 7, values: ["Mandatory", "Optional", "Conditional"] },
        { col: 9, values: ["PDF", "JPEG", "DICOM", "Original"] },
        { col: 10, values: ["Yes", "No"] },
        { col: 11, values: ["Yes", "No"] },
        { col: 13, values: ["Yes", "No"] },
        { col: 14, values: ["Yes", "No"] },
        { col: 15, values: ["Yes", "No"] },
        { col: 16, values: ["Yes", "No"] },
        { col: 17, values: ["Yes", "No"] }
      ],
      formulas: []
    },
    {
      name: "pa_gaps",
      color: "#FF6B6B",
      headers: [
        "gap_id", "request_id", "criterion_name", "required_value", "found_value",
        "gap_type", "resolved_at", "STG_Deviation_Flag", "Diagnosis_Correlation_Mismatch",
        "Missing_Verifiable_Report_ID", "Missing_Clinical_Photograph",
        "Costly_Consumable_Justification", "Prior_Medical_Mgmt_Failure"
      ],
      dropdowns: [
        { col: 6, values: ["missing", "insufficient", "wrong_format"] },
        { col: 8, values: ["Yes", "No"] },
        { col: 9, values: ["Yes", "No"] },
        { col: 10, values: ["Yes", "No"] },
        { col: 11, values: ["Yes", "No"] },
        { col: 12, values: ["Yes", "No"] },
        { col: 13, values: ["Yes", "No"] }
      ],
      formulas: []
    },
    {
      name: "sla_tracking",
      color: "#FFD93D",
      headers: [
        "sla_id", "request_id", "created_at", "deadline_at", "case_type", "breached",
        "escalated_at", "alert_sent_at", "PreAuth_Sanction_Deadline_12hr",
        "ETI_Doc_Deadline_72hr", "Claim_Payment_Deadline_15d",
        "EIR_Intimation_Deadline_48hr", "Referral_Expiry_Date",
        "Submission_Delay_Days", "Waiver_Authority_Assigned"
      ],
      dropdowns: [
        { col: 5, values: ["Urgent_1hr", "Urgent_72hr", "Standard_7day", "Emergency_3hr"] },
        { col: 6, values: ["Yes", "No"] },
        { col: 15, values: ["RC_Director", "Cent_Org", "Station_Commander", "NA"] }
      ],
      formulas: [
        { col: 4, formulaStr: '=IF(B{ROW}<>"", IF(E{ROW}="Urgent_1hr", C{ROW}+(1/24), IF(E{ROW}="Emergency_3hr", C{ROW}+(3/24), IF(E{ROW}="Urgent_72hr", C{ROW}+3, C{ROW}+7))), "")' }
      ]
    },
    {
      name: "audit_log",
      color: "#95E1D3",
      headers: [
        "log_id", "request_id", "agent_id", "action_type", "input_summary",
        "output_summary", "tokens_used", "latency_ms", "timestamp", "error_flag",
        "ABDM_Transaction_ID", "Consent_Artefact_ID", "Care_Context_Reference",
        "Data_Push_URL", "Encryption_Nonce_Key", "Emergency_Intimation_Number",
        "Referral_ID"
      ],
      dropdowns: [
        { col: 3, values: ["A1_Intake", "A2_Policy", "A3_Extractor", "A4_Gap", "A6_Appeal", "Supervisor"] },
        { col: 4, values: ["EXTRACT", "VALIDATE", "GAP_CHECK", "SUBMIT", "ESCALATE", "APPEAL"] },
        { col: 10, values: ["Yes", "No"] }
      ],
      formulas: []
    }
  ];

  for (var i = 0; i < sheetsConfig.length; i++) {
    var config = sheetsConfig[i];
    var sheet = ss.getSheetByName(config.name);

    if (!sheet) {
      sheet = ss.insertSheet(config.name);
    } else {
      sheet.clear();
      sheet.getDataRange().clearDataValidations();
    }

    // Ensure we have exactly 1000 rows
    if (sheet.getMaxRows() < 1000) {
      sheet.insertRowsAfter(sheet.getMaxRows(), 1000 - sheet.getMaxRows());
    } else if (sheet.getMaxRows() > 1000) {
      sheet.deleteRows(1001, sheet.getMaxRows() - 1000);
    }

    // Ensure correct column count for headers
    if (sheet.getMaxColumns() < config.headers.length) {
      sheet.insertColumnsAfter(sheet.getMaxColumns(), config.headers.length - sheet.getMaxColumns());
    } else if (sheet.getMaxColumns() > config.headers.length) {
      sheet.deleteColumns(config.headers.length + 1, sheet.getMaxColumns() - config.headers.length);
    }

    // Tab Color
    sheet.setTabColor(config.color);

    // Set Headers
    var headerRange = sheet.getRange(1, 1, 1, config.headers.length);
    headerRange.setValues([config.headers]);

    // Format Row 1
    headerRange.setFontWeight("bold");
    headerRange.setBackground("#1a1a2e");
    headerRange.setFontColor("#FFFFFF");
    sheet.setFrozenRows(1);

    // Alternating rows 2-1000: white + #f8f9fa
    var numCols = config.headers.length;
    var backgrounds = [];
    for (var r = 2; r <= 1000; r++) {
      var color = (r % 2 === 0) ? "#ffffff" : "#f8f9fa";
      backgrounds.push(new Array(numCols).fill(color));
    }
    sheet.getRange(2, 1, 999, numCols).setBackgrounds(backgrounds);

    // Add Dropdowns
    for (var j = 0; j < config.dropdowns.length; j++) {
      var dd = config.dropdowns[j];
      var rule = SpreadsheetApp.newDataValidation().requireValueInList(dd.values, true).build();
      sheet.getRange(2, dd.col, 999, 1).setDataValidation(rule);
    }

    // Add Formulas
    for (var k = 0; k < config.formulas.length; k++) {
      var formConfig = config.formulas[k];
      var formulas = [];
      for (var r = 2; r <= 1000; r++) {
        var rowFormula = formConfig.formulaStr.replace(/{ROW}/g, r);
        formulas.push([rowFormula]);
      }
      sheet.getRange(2, formConfig.col, 999, 1).setFormulas(formulas);
    }

    // Auto-resize all columns
    SpreadsheetApp.flush();
    for (var col = 1; col <= config.headers.length; col++) {
      sheet.autoResizeColumn(col);
    }
  }
}
