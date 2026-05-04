function setupPriorAuthMasterDB() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.rename("Prior Auth AI — Master DB");

  var sheetConfigs = [
    {
      name: "CPT_Master",
      tabColor: "#0000FF", // Blue
      headers: ["CPT_Code", "Procedure_Name", "Body_Part", "HBP_Package_Code", "Specialty", "Min_PT_Weeks", "Medication_Required", "Auth_Duration_Days", "Common_ICD10", "Denial_Risk", "CGHS_Approved", "PMJAY_Covered", "Typical_Cost_INR", "TAT_Days", "AI_Denial_Reason", "Appeal_Success_Rate", "ABDM_Code_Mapped", "HBP_Version"],
      validations: [
        {col: 10, values: ["High", "Med", "Low"]}, // J
        {col: 11, values: ["Yes", "No", "Conditional"]}, // K
        {col: 12, values: ["Yes", "No", "Partial"]}, // L
        {col: 17, values: ["Yes", "No"]} // Q
      ]
    },
    {
      name: "PMJAY_HBP",
      tabColor: "#00FF00", // Green
      headers: ["HBP_Package_Code", "Package_Name", "Specialty", "Sub_Specialty", "Package_Amount_INR", "Implant_Cost_Separate", "Stay_Days_Included", "Pre_Auth_Required", "Empanelment_Level", "Required_Documents", "Mandatory_ICD10", "Portal_Submission_Code", "State_Scheme_Equiv", "Denial_Pattern", "Approval_Rate_Percent"],
      validations: [
        {col: 6, values: ["Yes", "No", "Capped"]}, // F
        {col: 8, values: ["Mandatory", "Optional", "Emergency"]}, // H
        {col: 9, values: ["L1", "L2", "L3"]} // I
      ]
    },
    {
      name: "ICD10_India",
      tabColor: "#FFA500", // Orange
      headers: ["ICD10_Code", "Disease_Name_EN", "Disease_Hindi", "Disease_Local_Name", "Common_Procedure_CPT", "PMJAY_HBP_Code", "Step_Therapy_Required", "Conservative_Weeks", "Prevalence_India", "Typical_Onset_Age", "Comorbidity_Flag", "Emergency_Protocol", "NCD_Flag"],
      validations: [
        {col: 7, values: ["Yes", "No"]}, // G
        {col: 9, values: ["High", "Medium", "Low"]}, // I
        {col: 11, values: ["DM", "HTN", "CKD", "None"]}, // K
        {col: 12, values: ["Yes", "No"]}, // L
        {col: 13, values: ["Yes", "No"]} // M
      ]
    },
    {
      name: "Patient_Auth_Request",
      tabColor: "#FF0000", // Red
      headers: ["Request_ID", "Patient_Name", "DOB", "Gender", "Aadhaar_Last4", "ABHA_ID", "PMJAY_Beneficiary_ID", "Insurance_Type", "Policy_Number", "TPA_Name", "Insurer_Name", "Treating_Physician_HPR", "Hospital_HFR_ID", "Primary_ICD10", "Secondary_ICD10", "CPT_Code", "HBP_Package_Code", "Requested_Amount_INR", "Clinical_Justification", "Request_Date", "Urgency_Flag", "AI_Approval_Score", "Submission_Portal", "NHCX_Transaction_ID", "DPDP_Consent", "Submission_Channel", "Urgency_2hr_Flag"],
      validations: [
        {col: 4, values: ["M", "F", "Other"]}, // D
        {col: 8, values: ["PMJAY", "CGHS", "ECHS", "Private", "State", "ESI"]}, // H
        {col: 21, values: ["Routine", "Urgent", "Emergency"]}, // U
        {col: 23, values: ["NHA TMS", "TPA Portal", "CGHS Portal", "NHCX"]}, // W
        {col: 25, values: ["Yes", "No"]}, // Y
        {col: 26, values: ["NHCX", "PMJAY-TMS", "CGHS-Portal", "TPA-Portal"]}, // Z
        {col: 27, values: ["Yes", "No"]} // AA
      ]
    },
    {
      name: "Insurer_TPA_Master",
      tabColor: "#800080", // Purple
      headers: ["Payer_ID", "Payer_Name", "Payer_Type", "TPA_Associated", "Auth_Portal_URL", "TAT_Routine_Days", "TAT_Emergency_Hours", "Auth_Form_Format", "Denial_Appeal_Window_Days", "IRDAI_Reg_Number", "Contact_Auth_Team", "Common_Denial_Codes", "PPN_Network", "Approval_Rate_Avg", "NHCX_Integrated", "TAT_1hr_Compliant", "Settlement_15day"],
      validations: [
        {col: 3, values: ["Govt", "PSU", "Private", "TPA"]}, // C
        {col: 8, values: ["PDF", "Portal", "API", "Email"]}, // H
        {col: 13, values: ["Yes", "No"]}, // M
        {col: 15, values: ["Yes", "No"]}, // O
        {col: 16, values: ["Yes", "No"]}, // P
        {col: 17, values: ["Yes", "No"]} // Q
      ]
    },
    {
      name: "Auth_Tracker",
      tabColor: "#FFFF00", // Yellow
      headers: ["Request_ID", "Patient_Name", "Payer_Name", "Submission_Date", "Expected_Decision_Date", "Current_Status", "Auth_Number", "Approved_Amount_INR", "Auth_Valid_From", "Auth_Valid_To", "Denial_Reason_Code", "Denial_Reason_Text", "Appeal_Filed", "Appeal_Outcome", "Follow_Up_Due_Date", "Assigned_To", "Notes", "TAT_SLA_Met", "TAT_1hr_Met", "TAT_15day_Met", "Auto_Approve_Flag", "Interest_Penalty_INR", "NHCX_TX_ID"],
      validations: [
        {col: 6, values: ["Submitted", "Pending Info", "Approved", "Denied", "Appeal"]}, // F
        {col: 13, values: ["Yes", "No", "In Progress"]}, // M
        {col: 14, values: ["Won", "Lost", "Pending"]}, // N
        {col: 18, values: ["Yes", "No"]}, // R
        {col: 19, values: ["Yes", "No"]}, // S
        {col: 20, values: ["Yes", "No"]}, // T
        {col: 21, values: ["Yes", "No"]} // U
      ],
      formulas: [
        {col: 5, formula: '=IF(D2<>"", D2 + VLOOKUP(C2, Insurer_TPA_Master!B:F, 5, 0), "")'}, // E
        {col: 15, formula: '=IF(D2<>"", D2+2, "")'} // O
      ]
    },
    {
      name: "Doc_Checklist",
      tabColor: "#008080", // Teal
      headers: ["Doc_ID", "Document_Name", "Document_Type", "Required_For_CPT", "Required_For_HBP", "Required_For_Payer", "Mandatory_Optional", "Max_Age_Days", "Format_Accepted", "AI_Verify_Possible", "Denial_If_Missing", "India_Specific_Doc"],
      validations: [
        {col: 3, values: ["Clinical", "Administrative", "ID", "Financial"]}, // C
        {col: 7, values: ["Mandatory", "Optional", "Conditional"]}, // G
        {col: 10, values: ["Yes", "No"]}, // J
        {col: 11, values: ["Yes", "No"]} // K
      ]
    },
    {
      name: "pa_gaps",
      tabColor: "#FF6B6B", // Coral
      headers: ["gap_id", "request_id", "criterion_name", "required_value", "found_value", "gap_type", "resolved_at"],
      validations: [
        {col: 6, values: ["missing", "insufficient", "wrong_format"]} // Col F (gap_type)
      ]
    },
    {
      name: "sla_tracking",
      tabColor: "#FFD93D", // Yellow-Orange
      headers: ["sla_id", "request_id", "created_at", "deadline_at", "case_type", "breached", "escalated_at", "alert_sent_at"],
      validations: [
        {col: 5, values: ["Urgent_1hr", "Urgent_72hr", "Standard_7day", "Emergency_3hr"]}, // Col E (case_type)
        {col: 6, values: ["Yes", "No"]} // Col F (breached)
      ],
      formulas: [
        {col: 4, formula: '=IF(B2<>"", IF(E2="Urgent_1hr", C2+(1/24), IF(E2="Emergency_3hr", C2+(3/24), IF(E2="Urgent_72hr", C2+3, C2+7))), "")'} // Col D (deadline_at)
      ]
    },
    {
      name: "audit_log",
      tabColor: "#95E1D3", // Mint
      headers: ["log_id", "request_id", "agent_id", "action_type", "input_summary", "output_summary", "tokens_used", "latency_ms", "timestamp", "error_flag"],
      validations: [
        // Note: The prompt mentioned Col D for agent_id, but it is the 3rd header (Col C). Applied to Col C.
        {col: 3, values: ["A1_Intake", "A2_Policy", "A3_Extractor", "A4_Gap", "A6_Appeal", "Supervisor"]},
        {col: 10, values: ["Yes", "No"]} // Col J (error_flag)
      ]
    }
  ];

  sheetConfigs.forEach(function(config) {
    var sheet = ss.getSheetByName(config.name);
    if (!sheet) {
      sheet = ss.insertSheet(config.name);
    } else {
      sheet.clear();
    }

    // Set Sheet Tab Color
    sheet.setTabColor(config.tabColor);

    // Set Headers
    var headerRange = sheet.getRange(1, 1, 1, config.headers.length);
    headerRange.setValues([config.headers]);

    // Format Headers (Bold, Dark Navy, White text, Freeze)
    headerRange.setFontWeight("bold");
    headerRange.setBackground("#1a1a2e");
    headerRange.setFontColor("#ffffff");
    sheet.setFrozenRows(1);

    // Apply Data Validations (applies to 1000 rows)
    if (config.validations) {
      config.validations.forEach(function(val) {
        var rule = SpreadsheetApp.newDataValidation().requireValueInList(val.values, true).build();
        sheet.getRange(2, val.col, 1000, 1).setDataValidation(rule);
      });
    }

    // Apply Formulas (applies to 1000 rows)
    if (config.formulas) {
      config.formulas.forEach(function(form) {
        sheet.getRange(2, form.col, 1000, 1).setFormula(form.formula);
      });
    }

    // Apply Alternating Colors (#f8f9fa and white) for rows 2 to 1000
    var backgrounds = [];
    var maxCols = config.headers.length;
    for (var r = 0; r < 1000; r++) {
      var rowColor = r % 2 === 0 ? "#ffffff" : "#f8f9fa";
      var rowBackgrounds = [];
      for (var c = 0; c < maxCols; c++) {
        rowBackgrounds.push(rowColor);
      }
      backgrounds.push(rowBackgrounds);
    }
    sheet.getRange(2, 1, 1000, maxCols).setBackgrounds(backgrounds);

    // Auto-resize columns to fit content
    for (var c = 1; c <= maxCols; c++) {
      sheet.autoResizeColumn(c);
    }
  });

  // Delete the default "Sheet1" if it exists and wasn't renamed
  var defaultSheet = ss.getSheetByName("Sheet1");
  if (defaultSheet && ss.getSheets().length > 1) {
    ss.deleteSheet(defaultSheet);
  }

  // Move CPT_Master to the very first position
  var cptMasterSheet = ss.getSheetByName("CPT_Master");
  if (cptMasterSheet) {
    ss.setActiveSheet(cptMasterSheet);
    ss.moveActiveSheet(1);
  }
}
