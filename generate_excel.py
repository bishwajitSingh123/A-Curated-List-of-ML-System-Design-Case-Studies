import pandas as pd
import re
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter

# Define configuration based on the provided Google Apps Script code
sheet_configs = [
    {
        "name": "CPT_Master",
        "tabColor": "0000FF",
        "headers": ["CPT_Code", "Procedure_Name", "Body_Part", "HBP_Package_Code", "Specialty", "Min_PT_Weeks", "Medication_Required", "Auth_Duration_Days", "Common_ICD10", "Denial_Risk", "CGHS_Approved", "PMJAY_Covered", "Typical_Cost_INR", "TAT_Days", "AI_Denial_Reason", "Appeal_Success_Rate", "ABDM_Code_Mapped", "HBP_Version"],
        "validations": [
            {"col": 10, "values": ["High", "Med", "Low"]},
            {"col": 11, "values": ["Yes", "No", "Conditional"]},
            {"col": 12, "values": ["Yes", "No", "Partial"]},
            {"col": 17, "values": ["Yes", "No"]}
        ]
    },
    {
        "name": "PMJAY_HBP",
        "tabColor": "00FF00",
        "headers": ["HBP_Package_Code", "Package_Name", "Specialty", "Sub_Specialty", "Package_Amount_INR", "Implant_Cost_Separate", "Stay_Days_Included", "Pre_Auth_Required", "Empanelment_Level", "Required_Documents", "Mandatory_ICD10", "Portal_Submission_Code", "State_Scheme_Equiv", "Denial_Pattern", "Approval_Rate_Percent"],
        "validations": [
            {"col": 6, "values": ["Yes", "No", "Capped"]},
            {"col": 8, "values": ["Mandatory", "Optional", "Emergency"]},
            {"col": 9, "values": ["L1", "L2", "L3"]}
        ]
    },
    {
        "name": "ICD10_India",
        "tabColor": "FFA500",
        "headers": ["ICD10_Code", "Disease_Name_EN", "Disease_Hindi", "Disease_Local_Name", "Common_Procedure_CPT", "PMJAY_HBP_Code", "Step_Therapy_Required", "Conservative_Weeks", "Prevalence_India", "Typical_Onset_Age", "Comorbidity_Flag", "Emergency_Protocol", "NCD_Flag"],
        "validations": [
            {"col": 7, "values": ["Yes", "No"]},
            {"col": 9, "values": ["High", "Medium", "Low"]},
            {"col": 11, "values": ["DM", "HTN", "CKD", "None"]},
            {"col": 12, "values": ["Yes", "No"]},
            {"col": 13, "values": ["Yes", "No"]}
        ]
    },
    {
        "name": "Patient_Auth_Request",
        "tabColor": "FF0000",
        "headers": ["Request_ID", "Patient_Name", "DOB", "Gender", "Aadhaar_Last4", "ABHA_ID", "PMJAY_Beneficiary_ID", "Insurance_Type", "Policy_Number", "TPA_Name", "Insurer_Name", "Treating_Physician_HPR", "Hospital_HFR_ID", "Primary_ICD10", "Secondary_ICD10", "CPT_Code", "HBP_Package_Code", "Requested_Amount_INR", "Clinical_Justification", "Request_Date", "Urgency_Flag", "AI_Approval_Score", "Submission_Portal", "NHCX_Transaction_ID", "DPDP_Consent", "Submission_Channel", "Urgency_2hr_Flag"],
        "validations": [
            {"col": 4, "values": ["M", "F", "Other"]},
            {"col": 8, "values": ["PMJAY", "CGHS", "ECHS", "Private", "State", "ESI"]},
            {"col": 21, "values": ["Routine", "Urgent", "Emergency"]},
            {"col": 23, "values": ["NHA TMS", "TPA Portal", "CGHS Portal", "NHCX"]},
            {"col": 25, "values": ["Yes", "No"]},
            {"col": 26, "values": ["NHCX", "PMJAY-TMS", "CGHS-Portal", "TPA-Portal"]},
            {"col": 27, "values": ["Yes", "No"]}
        ]
    },
    {
        "name": "Insurer_TPA_Master",
        "tabColor": "800080",
        "headers": ["Payer_ID", "Payer_Name", "Payer_Type", "TPA_Associated", "Auth_Portal_URL", "TAT_Routine_Days", "TAT_Emergency_Hours", "Auth_Form_Format", "Denial_Appeal_Window_Days", "IRDAI_Reg_Number", "Contact_Auth_Team", "Common_Denial_Codes", "PPN_Network", "Approval_Rate_Avg", "NHCX_Integrated", "TAT_1hr_Compliant", "Settlement_15day"],
        "validations": [
            {"col": 3, "values": ["Govt", "PSU", "Private", "TPA"]},
            {"col": 8, "values": ["PDF", "Portal", "API", "Email"]},
            {"col": 13, "values": ["Yes", "No"]},
            {"col": 15, "values": ["Yes", "No"]},
            {"col": 16, "values": ["Yes", "No"]},
            {"col": 17, "values": ["Yes", "No"]}
        ]
    },
    {
        "name": "Auth_Tracker",
        "tabColor": "FFFF00",
        "headers": ["Request_ID", "Patient_Name", "Payer_Name", "Submission_Date", "Expected_Decision_Date", "Current_Status", "Auth_Number", "Approved_Amount_INR", "Auth_Valid_From", "Auth_Valid_To", "Denial_Reason_Code", "Denial_Reason_Text", "Appeal_Filed", "Appeal_Outcome", "Follow_Up_Due_Date", "Assigned_To", "Notes", "TAT_SLA_Met", "TAT_1hr_Met", "TAT_15day_Met", "Auto_Approve_Flag", "Interest_Penalty_INR", "NHCX_TX_ID"],
        "validations": [
            {"col": 6, "values": ["Submitted", "Pending Info", "Approved", "Denied", "Appeal"]},
            {"col": 13, "values": ["Yes", "No", "In Progress"]},
            {"col": 14, "values": ["Won", "Lost", "Pending"]},
            {"col": 18, "values": ["Yes", "No"]},
            {"col": 19, "values": ["Yes", "No"]},
            {"col": 20, "values": ["Yes", "No"]},
            {"col": 21, "values": ["Yes", "No"]}
        ],
        "formulas": [
            {"col": 5, "formula": '=IF(D2<>"", D2 + VLOOKUP(C2, Insurer_TPA_Master!B:F, 5, 0), "")'},
            {"col": 15, "formula": '=IF(D2<>"", D2+2, "")'}
        ]
    },
    {
        "name": "Doc_Checklist",
        "tabColor": "008080",
        "headers": ["Doc_ID", "Document_Name", "Document_Type", "Required_For_CPT", "Required_For_HBP", "Required_For_Payer", "Mandatory_Optional", "Max_Age_Days", "Format_Accepted", "AI_Verify_Possible", "Denial_If_Missing", "India_Specific_Doc"],
        "validations": [
            {"col": 3, "values": ["Clinical", "Administrative", "ID", "Financial"]},
            {"col": 7, "values": ["Mandatory", "Optional", "Conditional"]},
            {"col": 10, "values": ["Yes", "No"]},
            {"col": 11, "values": ["Yes", "No"]}
        ]
    },
    {
        "name": "pa_gaps",
        "tabColor": "FF6B6B",
        "headers": ["gap_id", "request_id", "criterion_name", "required_value", "found_value", "gap_type", "resolved_at"],
        "validations": [
            {"col": 6, "values": ["missing", "insufficient", "wrong_format"]}
        ]
    },
    {
        "name": "sla_tracking",
        "tabColor": "FFD93D",
        "headers": ["sla_id", "request_id", "created_at", "deadline_at", "case_type", "breached", "escalated_at", "alert_sent_at"],
        "validations": [
            {"col": 5, "values": ["Urgent_1hr", "Urgent_72hr", "Standard_7day", "Emergency_3hr"]},
            {"col": 6, "values": ["Yes", "No"]}
        ],
        "formulas": [
            {"col": 4, "formula": '=IF(B2<>"", IF(E2="Urgent_1hr", C2+(1/24), IF(E2="Emergency_3hr", C2+(3/24), IF(E2="Urgent_72hr", C2+3, C2+7))), "")'}
        ]
    },
    {
        "name": "audit_log",
        "tabColor": "95E1D3",
        "headers": ["log_id", "request_id", "agent_id", "action_type", "input_summary", "output_summary", "tokens_used", "latency_ms", "timestamp", "error_flag"],
        "validations": [
            {"col": 3, "values": ["A1_Intake", "A2_Policy", "A3_Extractor", "A4_Gap", "A6_Appeal", "Supervisor"]},
            {"col": 10, "values": ["Yes", "No"]}
        ]
    }
]

wb = Workbook()
# Remove default sheet
if "Sheet" in wb.sheetnames:
    std = wb["Sheet"]
    wb.remove(std)

header_fill = PatternFill(start_color="1A1A2E", end_color="1A1A2E", fill_type="solid")
header_font = Font(color="FFFFFF", bold=True)
row_alt_fill = PatternFill(start_color="F8F9FA", end_color="F8F9FA", fill_type="solid")
row_white_fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")

for config in sheet_configs:
    ws = wb.create_sheet(title=config["name"])
    ws.sheet_properties.tabColor = config["tabColor"]

    # Headers
    for col_idx, header in enumerate(config["headers"], start=1):
        cell = ws.cell(row=1, column=col_idx)
        cell.value = header
        cell.fill = header_fill
        cell.font = header_font

        # Auto-resize col width roughly
        ws.column_dimensions[get_column_letter(col_idx)].width = max(len(header) + 2, 12)

    ws.freeze_panes = "A2"

    # Validation
    if "validations" in config:
        for val in config["validations"]:
            col_letter = get_column_letter(val["col"])
            formula_str = '"' + ','.join(val["values"]) + '"'
            dv = DataValidation(type="list", formula1=formula_str, allow_blank=True)
            # Add to worksheet
            ws.add_data_validation(dv)
            # Add range to validation
            dv.add(f'{col_letter}2:{col_letter}1000')

    # Formulas
    if "formulas" in config:
        for form in config["formulas"]:
            for r in range(2, 1001):
                # Use regex to ONLY replace "2" if it's attached to a column letter (e.g. D2, C2, E2)
                # This ensures constants like 1/24 or text like 'Urgent_72hr' or 'Emergency_3hr' stay intact.
                # \b[A-Z]+2\b would strictly match things like D2 or AB2 but might not catch everything.
                # The prompt reviewer suggested: re.sub(r'([A-Z]+)2\b', r'\g<1>' + str(r), form["formula"])
                updated_formula = re.sub(r'([A-Z]+)2\b', r'\g<1>' + str(r), form["formula"])
                ws.cell(row=r, column=form["col"]).value = updated_formula

    # Alternating row colors
    for r in range(2, 1001):
        fill = row_white_fill if r % 2 == 0 else row_alt_fill
        for c in range(1, len(config["headers"]) + 1):
            if c not in [f.get("col") for f in config.get("formulas", [])]:
                ws.cell(row=r, column=c).fill = fill

# Reorder to ensure CPT_Master is first (it is already first due to insertion order)
wb.save("Prior_Auth_AI_Master_DB.xlsx")
print("Successfully generated Prior_Auth_AI_Master_DB.xlsx")
