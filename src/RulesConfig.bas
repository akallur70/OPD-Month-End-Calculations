Attribute VB_Name = "RulesConfig"
Option Explicit

' =====================================================
' RULESCONFIG.BAS
'
' Single source of truth for all business rules,
' sheet names, column indices, and string constants.
'
' HOW TO USE:
'   To change a sheet name, column position, or
'   service name string -> edit ONLY this file.
'   Never hardcode these values in CoreProcessing,
'   SharedUtils, or MenuAndUI.
'
' No sheet interaction. No dependencies on other modules.
' =====================================================


' =====================================================
' SECTION 1 - SHEET NAMES
'
' Upload targets:
'   SHEET_DSD      — DSD file uploaded by user
'   SHEET_CUSTOM   — Custom (OP data) file uploaded by user
'
' Processing output:
'   SHEET_OTHERS   — renamed from Interim
'                     (formerly FinalCleanOPD)
'
' Review sheets (built by Create Review Sheets):
'   SHEET_XRAY, SHEET_2DECHO, SHEET_ECG
' =====================================================

Public Const SHEET_DSD              As String = "DSD"
Public Const SHEET_CUSTOM           As String = "Custom"
Public Const SHEET_OTHERS           As String = "Others"       ' renamed from Interim
Public Const SHEET_PROCEDURES       As String = "Procedures"   ' new review sheet

' Base names for date-stamped sheets (actual name = base & " D1-D2")
Public Const SHEET_DATA_BASE        As String = "Data"         ' renamed from Weekly
Public Const SHEET_FINAL_BASE       As String = "Final"        ' renamed from Monthly

' Review sheets (created by Create Review Sheets)
Public Const SHEET_XRAY             As String = "X-Ray"
Public Const SHEET_2DECHO           As String = "2DEcho+TMT"
Public Const SHEET_ECG              As String = "ECG"

' Vaccine sheets
Public Const SHEET_VACCINE_DATA     As String = "Vaccine Data"   ' uploaded vaccine file
Public Const SHEET_VACCINE_BASE     As String = "Vaccine"        ' base name for date-stamped output

' Legacy fallback names (used if date range cannot be determined)
Public Const SHEET_WEEKLY           As String = "Data"
Public Const SHEET_MONTHLY          As String = "Final"


' =====================================================
' SECTION 2 - SOURCE SHEET (Custom) COLUMN INDICES
'
' These map to columns in the uploaded "Custom" sheet.
' If the Custom sheet gains or loses a column, only
' update the affected constant here.
'
' Column letter -> index reference (as seen in Custom):
'   A=1  B=2  C=3  D=4  E=5  F=6  G=7  H=8
'   I=9  J=10 K=11 L=12 M=13 N=14 O=15 P=16
'   Q=17 R=18 S=19 T=20 U=21 V=22 W=23
' =====================================================

' Source Custom columns read by CreateFinalCleanOPD
Public Const SRC_FACILITY           As Long = 4    ' D - Facility
Public Const SRC_BILLNO             As Long = 5    ' E - BillNo
Public Const SRC_UHID               As Long = 7    ' G - UHID
Public Const SRC_PATIENTNAME        As Long = 8    ' H - PatientName
Public Const SRC_DATETIME           As Long = 9    ' I - BillingDate+Time (combined)
Public Const SRC_DEPARTMENT         As Long = 10   ' J - DepartmentName
Public Const SRC_SUBDEPARTMENT      As Long = 11   ' K - SubDepartmentName
Public Const SRC_SERVICENAME        As Long = 12   ' L - ServiceName
Public Const SRC_ITEMNAME           As Long = 13   ' M - ItemName
Public Const SRC_PERFORMINGDOCTOR   As Long = 18   ' R - PerformingDoctorName (fallback)
Public Const SRC_GROSSAMOUNT        As Long = 20   ' T - GrossAmount
Public Const SRC_DISCOUNTAMOUNT     As Long = 21   ' U - DiscountAmount
Public Const SRC_NETAMOUNT          As Long = 22   ' V - NetAmount
Public Const SRC_PROCEDUREDOCTOR    As Long = 23   ' W - ProcedureDoctor (preferred)


' =====================================================
' SECTION 3 - OTHERS SHEET COLUMN INDICES
'
' These map to columns in the output "Others" sheet.
' Col 1 is Sr.No (sequential row number).
' =====================================================

Public Const CST_SRNO               As Long = 1    ' A - Sr.No  (was Facility)
Public Const CST_BILLNO             As Long = 2    ' B - BillNo
Public Const CST_UHID               As Long = 3    ' C - UHID
Public Const CST_PATIENTNAME        As Long = 4    ' D - PatientName
Public Const CST_BILLINGDATE        As Long = 5    ' E - BillingDate
Public Const CST_TIME               As Long = 6    ' F - Time
Public Const CST_DEPARTMENT         As Long = 7    ' G - DepartmentName
Public Const CST_SUBDEPARTMENT      As Long = 8    ' H - SubDepartmentName
Public Const CST_SERVICENAME        As Long = 9    ' I - ServiceName
Public Const CST_ITEMNAME           As Long = 10   ' J - ItemName
Public Const CST_PERFORMINGDOCTOR   As Long = 11   ' K - Performing Doctor
Public Const CST_GROSSAMOUNT        As Long = 12   ' L - GrossAmount
Public Const CST_DISCOUNTAMOUNT     As Long = 13   ' M - DiscountAmount
Public Const CST_NETAMOUNT          As Long = 14   ' N - NetAmount

' Total number of columns in the Interim sheet
Public Const CST_COLS               As Long = 14


' =====================================================
' SECTION 3b - FINAL SHEET COLUMN INDICES
'
' The Final sheet has 11 columns in this order:
'   Sr.No | BillingDate | BillNo | UHID | PatientName |
'   DepartmentName | SubDepartmentName | ServiceName |
'   ItemName | Performing Doctor | NetAmount
' =====================================================

Public Const FNL_SRNO               As Long = 1    ' A - Sr.No
Public Const FNL_BILLINGDATE        As Long = 2    ' B - BillingDate
Public Const FNL_BILLNO             As Long = 3    ' C - BillNo
Public Const FNL_UHID               As Long = 4    ' D - UHID
Public Const FNL_PATIENTNAME        As Long = 5    ' E - PatientName
Public Const FNL_DEPARTMENT         As Long = 6    ' F - DepartmentName
Public Const FNL_SUBDEPARTMENT      As Long = 7    ' G - SubDepartmentName
Public Const FNL_SERVICENAME        As Long = 8    ' H - ServiceName
Public Const FNL_ITEMNAME           As Long = 9    ' I - ItemName
Public Const FNL_PERFORMINGDOCTOR   As Long = 10   ' J - Performing Doctor
Public Const FNL_NETAMOUNT          As Long = 11   ' K - NetAmount

' Total number of columns in the Final sheet
Public Const FNL_COLS               As Long = 11


' =====================================================
' SECTION 3c - VACCINE DATA SHEET COLUMN INDICES
'
' These map to columns in the uploaded "Vaccine Data" sheet.
' Column letter -> index reference:
'   A=1  B=2  C=3  ...  G=7  H=8  P=16  W=23  AD=30
' =====================================================

Public Const VAC_DATETIME           As Long = 1    ' A  - Date+Time (e.g. 01/04/2026 11:13)
Public Const VAC_UHID               As Long = 2    ' B  - UHID
Public Const VAC_PATIENTNAME        As Long = 3    ' C  - Patient Name
Public Const VAC_ITEMNAME           As Long = 7    ' G  - ItemName
Public Const VAC_SUBDEPARTMENT      As Long = 7    ' G  - SubDepartment (same col as ItemName — kept for clarity; see mapping)
Public Const VAC_SERVICENAME        As Long = 8    ' H  - ServiceName (source; overridden to "Vaccinations" in output)
Public Const VAC_PTR_AMOUNT         As Long = 16   ' P  - PTR Amount  -> PurchasePrice in output
Public Const VAC_MRP_AMOUNT         As Long = 23   ' W  - MRPAmount   -> NetAmount in output
Public Const VAC_BILLSTATUS         As Long = 25   ' Y  - BillStatus  -> BillNo in output
Public Const VAC_ORDERDOCTOR        As Long = 30   ' AD - OrderDoctor -> PerformingDoctor in output


' =====================================================
' SECTION 3d - VACCINE OUTPUT SHEET COLUMN INDICES
'
' The Vaccine D1-D2 sheet has 12 columns:
'   Sr.No | BillingDate | BillNo | UHID | PatientName |
'   DepartmentName | SubDepartmentName | ServiceName |
'   ItemName | Performing Doctor | NetAmount | PurchasePrice
' =====================================================

Public Const VACOUT_SRNO            As Long = 1    ' A  - Sr.No
Public Const VACOUT_BILLINGDATE     As Long = 2    ' B  - BillingDate
Public Const VACOUT_BILLNO          As Long = 3    ' C  - BillNo
Public Const VACOUT_UHID            As Long = 4    ' D  - UHID
Public Const VACOUT_PATIENTNAME     As Long = 5    ' E  - PatientName
Public Const VACOUT_DEPARTMENT      As Long = 6    ' F  - DepartmentName (hardcoded "Pediatrics")
Public Const VACOUT_SUBDEPARTMENT   As Long = 7    ' G  - SubDepartmentName (blank)
Public Const VACOUT_SERVICENAME     As Long = 8    ' H  - ServiceName (hardcoded "Vaccinations")
Public Const VACOUT_ITEMNAME        As Long = 9    ' I  - ItemName
Public Const VACOUT_PERFORMINGDOCTOR As Long = 10  ' J  - Performing Doctor
Public Const VACOUT_NETAMOUNT       As Long = 11   ' K  - NetAmount (from MRPAmount)
Public Const VACOUT_PURCHASEPRICE   As Long = 12   ' L  - PurchasePrice (from PTR Amount)

' Total columns in Vaccine output sheet
Public Const VACOUT_COLS            As Long = 12

' Hardcoded values written to every Vaccine output row
Public Const VAC_DEPT_HARDCODE      As String = "Pediatrics"
Public Const VAC_SVC_HARDCODE       As String = "Vaccinations"

' Doctor value excluded from Vaccine output (in addition to GetExcludedDoctors)
Public Const VAC_EXCLUDE_DOCTOR     As String = "Dr.INHOUSE"


' =====================================================
' SECTION 4 - SERVICE NAME STRINGS
'
' All ServiceName values used in processing logic.
' Always compare against Trim(...) of the cell —
' these are stored as-is (mixed case).
' =====================================================

Public Const SVC_OP_CONSULTATIONS   As String = "OP Consultations"
Public Const SVC_DUE_DISCOUNT       As String = "Due settlement discount"

' Additional ServiceName values filtered OUT for Procedures sheet
Public Const SVC_RADIOLOGY          As String = "Radiology Services"


' =====================================================
' SECTION 4b - DEPARTMENT NAME STRINGS
' =====================================================

Public Const DEPT_PHYSIOTHERAPY     As String = "Physiotherapy"


' =====================================================
' SECTION 4c - INTERIM SHEET ITEM NAME MATCH VALUES
'
' ITEM_XRAY_KEYWORD  — substring match (case-insensitive)
' ITEM_2DECHO        — exact match (case-insensitive)
' ITEM_ECG           — exact match (case-insensitive)
' INTERIM_INHOUSE_COLOR — RGB for INHOUSE row highlight
' =====================================================

Public Const ITEM_XRAY_KEYWORD      As String = "X-Ray"
Public Const ITEM_2DECHO            As String = "2D Echo"
Public Const ITEM_ECG               As String = "ECG"
Public Const ITEM_TMT               As String = "STRESS TEST / TMT"   ' routes to 2DEcho+TMT sheet


' =====================================================
' SECTION 4d - WEEKLY SHEET AGGREGATION RULES
'
' Service / Department / SubDepartment strings used
' when summing NetAmount for each Weekly sheet row.
' =====================================================

Public Const WKL_SVC_CONSULTATION   As String = "OP Consultations"
Public Const WKL_DEPT_PATHOLOGY     As String = "Pathology"
Public Const WKL_DEPT_RADIOLOGY     As String = "Radiology"
Public Const WKL_SUBDEPT_USG        As String = "USG"
Public Const WKL_SUBDEPT_CARDIOLOGY As String = "Cardiology"
Public Const WKL_SUBDEPT_XRAY       As String = "X-RAY"

' Additional ServiceName values counted as consultations in the Data sheet
Public Const WKL_SVC_OPD_CHARGES    As String = "OPD Charges"
Public Const WKL_SVC_OTHER_CHARGES  As String = "Other Charges"
Public Const WKL_SVC_PROC_CHARGES   As String = "Procedure Charges"
Public Const WKL_SVC_RADIOLOGY      As String = "Radiology Services"

' Walk In Health Check ItemName keywords (substring match, case-insensitive)
Public Const WKL_SVC_AGCARE         As String = "AG Care"
Public Const WKL_SVC_AGWOMEN        As String = "AG WOMEN"
Public Const WKL_SVC_VITALIFE       As String = "Vitalife"

' Doctor name excluded from Data sheet doctor list
Public Const WKL_EXCLUDE_DOCTOR     As String = "AG-Doctor"


' =====================================================
' SECTION 4e - SHEET TAB COLOURS
' =====================================================

Public Const TAB_COLOR_CUSTOM       As Long = 11489280  ' RGB(0, 176, 240)   sky blue
Public Const TAB_COLOR_REVIEW       As Long = 5296274   ' RGB(146, 208, 80)  green
Public Const TAB_COLOR_FINAL        As Long = 15773696  ' RGB(0, 112, 192)   mid blue
Public Const TAB_COLOR_DATA         As Long = 6723891   ' RGB(255, 153, 51)  light orange


' =====================================================
' SECTION 5 - BILLNO CLEANUP RULES
' =====================================================

' Prefix stripped from BillNo by RemoveLeadingAsterisks
Public Const BILLNO_STRIP_PREFIX    As String = "**"


' =====================================================
' SECTION 6 - EXCLUDED DOCTOR VALUES
'
' Doctor names treated as blank / not a real doctor.
' Used by UpdateDueSettlementDoctors to decide
' whether a row has a valid performing doctor assigned.
' =====================================================

Public Function GetExcludedDoctors() As Variant
    GetExcludedDoctors = Array("INHOUSE", "IN-HOUSE")
End Function


