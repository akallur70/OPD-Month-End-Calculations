Attribute VB_Name = "CoreProcessing"
Option Explicit

' =====================================================
' COREPROCESSING.BAS
'
' All data transformation and cleaning subs.
' These run in sequence via RunAll (MenuAndUI.bas).
'
' Processing pipeline:
'   1. CreateCustomSheet          — reshape Data -> Custom
'   2. RemoveLeadingAsterisks     — clean BillNo
'   3. CopyDoctor_OP_To_DueDiscount — propagate OP doc
'   4. UpdateDueSettlementDoctors — fill blanks by group
'
' Dependencies: RulesConfig.bas, SharedUtils.bas
' =====================================================


' =====================================================
' STEP 1: CREATE FINALCLEANOPD SHEET
'
' Reads the uploaded "Custom" sheet into a Variant array
' and writes the reshaped "FinalCleanOPD" sheet in one
' block write.
'
' Source:  SHEET_CUSTOM      ("Custom"       — uploaded file)
' Output:  SHEET_OTHERS ("FinalCleanOPD" — processed)
'
' Column mapping (Custom -> FinalCleanOPD):
'   D(4)  -> A(1)  Facility
'   E(5)  -> B(2)  BillNo
'   G(7)  -> C(3)  UHID
'   H(8)  -> D(4)  PatientName
'   I(9)  -> E(5)  BillingDate  (date part of datetime)
'   I(9)  -> F(6)  Time         (time part of datetime)
'   J(10) -> G(7)  DepartmentName
'   K(11) -> H(8)  SubDepartmentName
'   L(12) -> I(9)  ServiceName
'   M(13) -> J(10) ItemName
'   W(23) -> K(11) Performing Doctor  (if not blank)
'   R(18) -> K(11) Performing Doctor  (fallback)
'   T(20) -> L(12) GrossAmount
'   U(21) -> M(13) DiscountAmount
'   V(22) -> N(14) NetAmount
'
' OPTIMISATION: entire Custom sheet read into srcArr once.
' Output built row-by-row into outArr, then written to
' FinalCleanOPD in a single Range.Value assignment.
' =====================================================
Sub CreateFinalCleanOPD()

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    Dim wsSrc    As Worksheet   ' Custom (source)
    Dim wsDest   As Worksheet   ' FinalCleanOPD (output)

    On Error Resume Next
    Set wsSrc = ThisWorkbook.Sheets(SHEET_CUSTOM)
    On Error GoTo 0

    If wsSrc Is Nothing Then
        MsgBox "Sheet '" & SHEET_CUSTOM & "' not found." & vbNewLine & _
               "Please upload the Custom file first.", vbExclamation, "Do Interim File"
        GoTo CreateCleanup
    End If

    ' ---- Delete and recreate FinalCleanOPD sheet ----
    On Error Resume Next
    Application.DisplayAlerts = False
    ThisWorkbook.Sheets(SHEET_OTHERS).Delete
    Application.DisplayAlerts = True
    On Error GoTo 0

    Set wsDest = ThisWorkbook.Sheets.Add
    wsDest.Name = SHEET_OTHERS

    ' ---- Read Custom into array — single COM call ----
    Dim lastRow As Long
    lastRow = FindLastRow(wsSrc, 1)   ' col A

    If lastRow < 2 Then
        MsgBox "No data rows found in '" & SHEET_CUSTOM & "'.", vbInformation, "Do Interim File"
        GoTo CreateCleanup
    End If

    ' Determine last column needed (SRC_PROCEDUREDOCTOR = 23 = W)
    Dim srcArr As Variant
    srcArr = wsSrc.Range(wsSrc.Cells(1, 1), wsSrc.Cells(lastRow, SRC_PROCEDUREDOCTOR)).Value

    ' ---- Build output array ----
    ' Row 1 = headers, rows 2..lastRow = data
    Dim outArr As Variant
    ReDim outArr(1 To lastRow, 1 To CST_COLS)

    ' Write headers into row 1
    outArr(1, CST_SRNO) = "Sr.No"
    outArr(1, CST_BILLNO) = "BillNo"
    outArr(1, CST_UHID) = "UHID"
    outArr(1, CST_PATIENTNAME) = "PatientName"
    outArr(1, CST_BILLINGDATE) = "BillingDate"
    outArr(1, CST_TIME) = "Time"
    outArr(1, CST_DEPARTMENT) = "DepartmentName"
    outArr(1, CST_SUBDEPARTMENT) = "SubDepartmentName"
    outArr(1, CST_SERVICENAME) = "ServiceName"
    outArr(1, CST_ITEMNAME) = "ItemName"
    outArr(1, CST_PERFORMINGDOCTOR) = "Performing Doctor"
    outArr(1, CST_GROSSAMOUNT) = "GrossAmount"
    outArr(1, CST_DISCOUNTAMOUNT) = "DiscountAmount"
    outArr(1, CST_NETAMOUNT) = "NetAmount"

    ' Write data rows
    Dim r As Long
    Dim dataRow As Long: dataRow = 0   ' counter for Sr.No
    For r = 2 To lastRow

        dataRow = dataRow + 1
        outArr(r, CST_SRNO) = dataRow   ' Sr.No — sequential
        outArr(r, CST_BILLNO) = srcArr(r, SRC_BILLNO)
        outArr(r, CST_UHID) = srcArr(r, SRC_UHID)
        outArr(r, CST_PATIENTNAME) = srcArr(r, SRC_PATIENTNAME)

        ' Split the combined datetime into date and time parts.
        ' The source value may arrive as a string ("07/04/2026 20:05"),
        ' a real Excel date-serial Double, or an already-split Date.
        ' CDate handles all three cases correctly; Val() only works for
        ' numeric serials and was returning 7 for string-form dates.
        Dim dtVal  As Date
        Dim rawDT  As Variant: rawDT = srcArr(r, SRC_DATETIME)
        If IsDate(rawDT) Then
            dtVal = CDate(rawDT)
        ElseIf IsNumeric(rawDT) Then
            dtVal = CDate(CDbl(rawDT))
        Else
            dtVal = CDate(0)   ' fallback: leaves cell as 00-01-1900 00:00
        End If
        outArr(r, CST_BILLINGDATE) = Int(CDbl(dtVal))   ' date serial only
        outArr(r, CST_TIME) = CDbl(dtVal) - Int(CDbl(dtVal))          ' fractional day

        outArr(r, CST_DEPARTMENT) = srcArr(r, SRC_DEPARTMENT)
        outArr(r, CST_SUBDEPARTMENT) = srcArr(r, SRC_SUBDEPARTMENT)
        outArr(r, CST_SERVICENAME) = srcArr(r, SRC_SERVICENAME)
        outArr(r, CST_ITEMNAME) = srcArr(r, SRC_ITEMNAME)

        ' Performing Doctor: prefer ProcedureDoctor (W); fall back to PerformingDoctorName (R)
        If Trim(CStr(srcArr(r, SRC_PROCEDUREDOCTOR))) <> "" Then
            outArr(r, CST_PERFORMINGDOCTOR) = srcArr(r, SRC_PROCEDUREDOCTOR)
        Else
            outArr(r, CST_PERFORMINGDOCTOR) = srcArr(r, SRC_PERFORMINGDOCTOR)
        End If

        outArr(r, CST_GROSSAMOUNT) = srcArr(r, SRC_GROSSAMOUNT)
        outArr(r, CST_DISCOUNTAMOUNT) = srcArr(r, SRC_DISCOUNTAMOUNT)
        outArr(r, CST_NETAMOUNT) = srcArr(r, SRC_NETAMOUNT)

    Next r

    ' ---- Write output array to FinalCleanOPD sheet — single COM call ----
    wsDest.Range(wsDest.Cells(1, 1), wsDest.Cells(lastRow, CST_COLS)).Value = outArr

    ' ---- Formatting (only these need individual calls) ----
    wsDest.Columns(CST_BILLINGDATE).NumberFormat = "dd-mm-yyyy"
    wsDest.Columns(CST_TIME).NumberFormat = "hh:mm"
    wsDest.Columns.AutoFit
    wsDest.Tab.Color = TAB_COLOR_REVIEW   ' Others sheet — same green as other review sheets

    ' Colour the Custom source sheet tab
    wsSrc.Tab.Color = TAB_COLOR_CUSTOM

CreateCleanup:
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    Application.EnableEvents = True

End Sub


' =====================================================
' STEP 2: REMOVE LEADING ASTERISKS
'
' Strips the leading "**" prefix from BillNo values
' in the Custom sheet (col B).
'
' OPTIMISATION: reads col B into array, processes in
' memory, writes back in one block.
' =====================================================
Sub RemoveLeadingAsterisks()

    Dim wsCustom As Worksheet

    On Error Resume Next
    Set wsCustom = ThisWorkbook.Sheets(SHEET_OTHERS)
    On Error GoTo 0

    If wsCustom Is Nothing Then
        MsgBox "Sheet '" & SHEET_OTHERS & "' not found. Run Step 1 first.", _
               vbExclamation, "Remove Asterisks"
        Exit Sub
    End If

    Dim lastRow As Long: lastRow = FindLastRow(wsCustom, CST_BILLNO)
    If lastRow < 2 Then Exit Sub

    ' Read BillNo column into array
    Dim billArr As Variant
    billArr = wsCustom.Range(wsCustom.Cells(1, CST_BILLNO), _
                             wsCustom.Cells(lastRow, CST_BILLNO)).Value

    Dim i As Long
    Dim prefixLen As Long: prefixLen = Len(BILLNO_STRIP_PREFIX)
    Dim changed As Boolean: changed = False

    For i = 2 To lastRow   ' skip header row
        If Left(CStr(billArr(i, 1)), prefixLen) = BILLNO_STRIP_PREFIX Then
            billArr(i, 1) = Mid(CStr(billArr(i, 1)), prefixLen + 1)
            changed = True
        End If
    Next i

    ' Write back only if something changed
    If changed Then
        wsCustom.Range(wsCustom.Cells(1, CST_BILLNO), _
                       wsCustom.Cells(lastRow, CST_BILLNO)).Value = billArr
    End If

End Sub


' =====================================================
' STEP 3: COPY DOCTOR FROM OP CONSULTATIONS TO
'         DUE SETTLEMENT DISCOUNT ROWS
'
' For each OP Consultations row with NetAmount > 0,
' finds the matching Due Settlement Discount row where:
'   - PatientName matches (case-insensitive)
'   - Abs(opAmount + dueAmount) < 0.01  (equal and opposite)
' Then copies the doctor name across.
'
' OPTIMISATION: original was O(n²) with per-cell reads.
' Refactored to:
'   - Read Custom sheet into array once
'   - Build a dict of Due Discount rows keyed by
'     UCase(PatientName) for O(1) lookups
'   - Single pass through OP Consultation rows
' =====================================================
Sub CopyDoctor_OP_To_DueDiscount()

    Dim wsCustom As Worksheet

    On Error Resume Next
    Set wsCustom = ThisWorkbook.Sheets(SHEET_OTHERS)
    On Error GoTo 0

    If wsCustom Is Nothing Then
        MsgBox "Sheet '" & SHEET_OTHERS & "' not found. Run Step 1 first.", _
               vbExclamation, "Copy Doctor"
        Exit Sub
    End If

    Dim lastRow As Long: lastRow = FindLastRow(wsCustom, CST_PATIENTNAME)
    If lastRow < 2 Then Exit Sub

    ' Read entire Custom sheet into array
    Dim cArr As Variant
    cArr = ReadSheetToArray(wsCustom, lastRow, CST_COLS)

    ' ---- PASS 1: Index Due Settlement Discount rows by UCase(PatientName) ----
    ' Each patient may have multiple due discount rows, so store as Collection per key
    Dim dictDue As Object
    Set dictDue = CreateObject("Scripting.Dictionary")
    dictDue.CompareMode = 1   ' case-insensitive keys

    Dim i As Long
    For i = 2 To lastRow
        If GetServiceName(cArr, i) = SVC_DUE_DISCOUNT Then
            Dim duePatKey As String
            duePatKey = Trim(CStr(cArr(i, CST_PATIENTNAME)))
            If Not dictDue.exists(duePatKey) Then
                Dim newDueCol As Collection: Set newDueCol = New Collection
                dictDue.Add duePatKey, newDueCol
            End If
            dictDue(duePatKey).Add i
        End If
    Next i

    ' ---- PASS 2: Walk OP Consultation rows and match ----
    Dim updCount As Long: updCount = 0
    For i = 2 To lastRow

        If GetServiceName(cArr, i) = SVC_OP_CONSULTATIONS Then

            Dim opAmt As Double: opAmt = Val(cArr(i, CST_NETAMOUNT))
            If opAmt <= 0 Then GoTo NextOPRow

            Dim opPat    As String: opPat = Trim(CStr(cArr(i, CST_PATIENTNAME)))
            Dim opDoc    As String: opDoc = Trim(CStr(cArr(i, CST_PERFORMINGDOCTOR)))

            If Not dictDue.exists(opPat) Then GoTo NextOPRow

            Dim dueRows As Collection: Set dueRows = dictDue(opPat)
            Dim dIdx As Variant
            For Each dIdx In dueRows
                Dim dueAmt As Double: dueAmt = Val(cArr(CLng(dIdx), CST_NETAMOUNT))
                ' Equal and opposite amounts = same transaction
                If Abs(opAmt + dueAmt) < 0.01 Then
                    wsCustom.Cells(CLng(dIdx), CST_PERFORMINGDOCTOR).Value = opDoc
                    updCount = updCount + 1
                End If
            Next dIdx
        End If
NextOPRow:
    Next i

End Sub


' =====================================================
' STEP 4: UPDATE DUE SETTLEMENT DOCTORS
'
' Groups all Custom rows by composite key
' (BillNo|UHID|PatientName|Time). Within each group,
' collects all unique valid (non-excluded) performing
' doctors. If exactly one unique doctor exists in the
' group, writes that doctor to any Due Settlement
' Discount rows that currently have blank or excluded
' doctor values.
'
' OPTIMISATION: original read cells individually.
' Refactored to read sheet into array once, collect
' row indices via dict, write back only changed cells.
' =====================================================
Sub UpdateDueSettlementDoctors()

    Dim wsCustom As Worksheet

    On Error Resume Next
    Set wsCustom = ThisWorkbook.Sheets(SHEET_OTHERS)
    On Error GoTo 0

    If wsCustom Is Nothing Then
        MsgBox "Sheet '" & SHEET_OTHERS & "' not found. Run Step 1 first.", _
               vbExclamation, "Update Due Doctors"
        Exit Sub
    End If

    Dim lastRow As Long: lastRow = FindLastRow(wsCustom, CST_BILLNO)
    If lastRow < 2 Then Exit Sub

    ' Read entire Custom sheet into array — single COM call
    Dim cArr As Variant
    cArr = ReadSheetToArray(wsCustom, lastRow, CST_COLS)

    ' ---- STEP 1: Group row indices by composite key ----
    Dim dictGroups As Object
    Set dictGroups = CreateObject("Scripting.Dictionary")

    Dim i As Long
    For i = 2 To lastRow
        Dim gKey As String: gKey = BuildGroupKey(cArr, i)
        If Not dictGroups.exists(gKey) Then
            Dim newGrp As Collection: Set newGrp = New Collection
            dictGroups.Add gKey, newGrp
        End If
        dictGroups(gKey).Add i
    Next i

    ' ---- STEP 2 + 3: Process each group ----
    Dim updCount As Long: updCount = 0
    Dim gKeyVar As Variant

    For Each gKeyVar In dictGroups.Keys

        Dim rowList As Collection: Set rowList = dictGroups(gKeyVar)

        ' Collect unique valid doctors in this group
        Dim dictDocs As Object
        Set dictDocs = CreateObject("Scripting.Dictionary")
        dictDocs.CompareMode = 1   ' case-insensitive

        Dim rIdx As Variant
        For Each rIdx In rowList
            Dim doc As String: doc = GetPerformingDoctor(cArr, CLng(rIdx))
            If Not IsExcludedDoctor(doc) Then
                If Not dictDocs.exists(UCase(doc)) Then
                    dictDocs.Add UCase(doc), doc   ' key=upper, value=original case
                End If
            End If
        Next rIdx

        ' Only act when exactly one unique valid doctor found in the group
        If dictDocs.Count = 1 Then

            Dim fillDoc As String: fillDoc = dictDocs.Items()(0)

            For Each rIdx In rowList
                If GetServiceName(cArr, CLng(rIdx)) = SVC_DUE_DISCOUNT Then
                    Dim curDoc As String: curDoc = GetPerformingDoctor(cArr, CLng(rIdx))
                    If IsExcludedDoctor(curDoc) Then
                        wsCustom.Cells(CLng(rIdx), CST_PERFORMINGDOCTOR).Value = fillDoc
                        updCount = updCount + 1
                    End If
                End If
            Next rIdx

        End If

    Next gKeyVar

End Sub


' =====================================================
' STEP 5: FIX INHOUSE DOCTORS FOR PHYSIOTHERAPY
'
' For each UHID+BillNo group where DepartmentName is
' Physiotherapy (case-insensitive) AND there are
' multiple ItemName entries:
'   - Collect the valid (non-excluded) doctor name
'     from any row in that group.
'   - If exactly one valid doctor exists, overwrite
'     any INHOUSE / IN-HOUSE / blank rows in that
'     group with the valid doctor name.
'
' OPTIMISATION: single array read, dict grouping,
' targeted cell writes only for changed rows.
' =====================================================
Sub FixPhysioInhouseDoctors()

    Dim wsCustom As Worksheet

    On Error Resume Next
    Set wsCustom = ThisWorkbook.Sheets(SHEET_OTHERS)
    On Error GoTo 0

    If wsCustom Is Nothing Then
        MsgBox "Sheet '" & SHEET_OTHERS & "' not found. Run Step 1 first.", _
               vbExclamation, "Fix Physio INHOUSE Doctors"
        Exit Sub
    End If

    Dim lastRow As Long: lastRow = FindLastRow(wsCustom, CST_BILLNO)
    If lastRow < 2 Then Exit Sub

    ' Read entire FinalCleanOPD sheet into array — single COM call
    Dim cArr As Variant
    cArr = ReadSheetToArray(wsCustom, lastRow, CST_COLS)

    ' ---- PASS 1: Group row indices by UHID+BillNo,
    '              but only for Physiotherapy rows ----
    Dim dictGroups As Object
    Set dictGroups = CreateObject("Scripting.Dictionary")
    dictGroups.CompareMode = 1   ' case-insensitive keys

    Dim i As Long
    For i = 2 To lastRow
        Dim dept As String: dept = Trim(CStr(cArr(i, CST_DEPARTMENT)))
        If UCase(dept) = UCase(DEPT_PHYSIOTHERAPY) Then
            Dim gKey As String
            gKey = Trim(CStr(cArr(i, CST_UHID))) & "|" & _
                   Trim(CStr(cArr(i, CST_BILLNO)))
            If Not dictGroups.exists(gKey) Then
                Dim newGrp As Collection: Set newGrp = New Collection
                dictGroups.Add gKey, newGrp
            End If
            dictGroups(gKey).Add i
        End If
    Next i

    ' ---- PASS 2: For each group with multiple ItemNames,
    '              find the single valid doctor and fix ----
    Dim updCount As Long: updCount = 0
    Dim gKeyVar  As Variant

    For Each gKeyVar In dictGroups.Keys

        Dim rowList As Collection: Set rowList = dictGroups(gKeyVar)

        ' Need at least 2 rows (multiple ItemName entries)
        If rowList.Count < 2 Then GoTo NextGroup

        ' Collect unique ItemNames and unique valid doctors
        Dim dictItems As Object
        Set dictItems = CreateObject("Scripting.Dictionary")
        dictItems.CompareMode = 1

        Dim dictDocs As Object
        Set dictDocs = CreateObject("Scripting.Dictionary")
        dictDocs.CompareMode = 1

        Dim rIdx As Variant
        For Each rIdx In rowList
            Dim itemName As String
            itemName = Trim(CStr(cArr(CLng(rIdx), CST_ITEMNAME)))
            If itemName <> "" Then
                If Not dictItems.exists(itemName) Then dictItems.Add itemName, 1
            End If

            Dim doc As String: doc = GetPerformingDoctor(cArr, CLng(rIdx))
            If Not IsExcludedDoctor(doc) Then
                If Not dictDocs.exists(UCase(doc)) Then
                    dictDocs.Add UCase(doc), doc
                End If
            End If
        Next rIdx

        ' Must have multiple distinct ItemNames AND exactly one valid doctor
        If dictItems.Count < 2 Then GoTo NextGroup
        If dictDocs.Count <> 1 Then GoTo NextGroup

        Dim fillDoc As String: fillDoc = dictDocs.Items()(0)

        ' Write valid doctor to any excluded/blank rows in this group
        For Each rIdx In rowList
            Dim curDoc As String: curDoc = GetPerformingDoctor(cArr, CLng(rIdx))
            If IsExcludedDoctor(curDoc) Then
                wsCustom.Cells(CLng(rIdx), CST_PERFORMINGDOCTOR).Value = fillDoc
                updCount = updCount + 1
            End If
        Next rIdx

NextGroup:
    Next gKeyVar

End Sub


' =====================================================
' INTERIM: CREATE X-RAY, 2D ECHO AND ECG SHEETS
'
' Reads FinalCleanOPD and populates three sheets:
'   SHEET_XRAY    — rows where ItemName contains "X-ray"
'   SHEET_2DECHO  — rows where ItemName = "2D Echo" (exact)
'   SHEET_ECG     — rows where ItemName = "ECG" (exact)
'
' Each sheet gets:
'   Sr.No | BillNo | UHID | PatientName | BillingDate |
'   Time  | DepartmentName | SubDepartmentName |
'   ServiceName | ItemName | Performing Doctor |
'   GrossAmount | DiscountAmount | NetAmount
'
' Deduplication: unique UHID+BillNo+ItemName rows only.
' Source rows are NOT deleted from FinalCleanOPD.
' Rows where Performing Doctor is INHOUSE/IN-HOUSE are
' highlighted in light brown (RGB 210, 180, 140).
'
' OPTIMISATION: single array read from FinalCleanOPD,
' three output arrays built in memory, bulk writes,
' then one formatting pass per sheet.
' =====================================================
Sub CreateInterimSheets()

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    Dim wsSrc As Worksheet
    On Error Resume Next
    Set wsSrc = ThisWorkbook.Sheets(SHEET_OTHERS)
    On Error GoTo 0

    If wsSrc Is Nothing Then
        MsgBox "Sheet '" & SHEET_OTHERS & "' not found." & vbNewLine & _
               "Please run Do Interim File first.", _
               vbExclamation, "Create Review Sheets"
        GoTo InterimCleanup
    End If

    Dim lastRow As Long: lastRow = FindLastRow(wsSrc, CST_BILLNO)
    If lastRow < 2 Then
        MsgBox "No data found in '" & SHEET_OTHERS & "'.", _
               vbInformation, "Create Review Sheets"
        GoTo InterimCleanup
    End If

    ' Read entire Interim sheet into array — single COM call
    Dim srcArr As Variant
    srcArr = ReadSheetToArray(wsSrc, lastRow, CST_COLS)

    ' ---- Collect matching rows ----
    ' All five write collections collect EVERY matching row with no deduplication.
    ' Deduplication was previously applied on UHID+BillNo+ItemName but that
    ' incorrectly dropped legitimate duplicate lines (e.g. charge + reversal +
    ' re-charge for the same item on the same bill). Every matching row must be
    ' written so that the five sheets' NetAmount total equals Custom's total.

    Dim colXRay   As New Collection
    Dim col2DEcho As New Collection
    Dim colECG    As New Collection
    Dim colProc   As New Collection

    ' Separate delete collections are no longer needed — the write collections
    ' already hold every matching row, so we use them directly for deletion too.

    Dim i As Long
    For i = 2 To lastRow

        Dim itemNm  As String: itemNm = Trim(CStr(srcArr(i, CST_ITEMNAME)))
        Dim svcNm   As String: svcNm = Trim(CStr(srcArr(i, CST_SERVICENAME)))
        Dim deptNm  As String: deptNm = Trim(CStr(srcArr(i, CST_DEPARTMENT)))
        Dim docNm   As String: docNm = Trim(CStr(srcArr(i, CST_PERFORMINGDOCTOR)))

        ' ---- X-Ray: ItemName contains "x-ray" (case-insensitive) ----
        Dim isXRayRow As Boolean
        isXRayRow = InStr(1, itemNm, ITEM_XRAY_KEYWORD, vbTextCompare) > 0
        If isXRayRow Then colXRay.Add i

        ' ---- 2D Echo: "2D Echo" exact match OR "STRESS TEST / TMT" exact match ----
        Dim is2DEchoRow As Boolean
        is2DEchoRow = (UCase(itemNm) = UCase(ITEM_2DECHO)) Or _
                      (UCase(itemNm) = UCase(ITEM_TMT))
        If is2DEchoRow Then col2DEcho.Add i

        ' ---- ECG: exact match ----
        Dim isECGRow As Boolean
        isECGRow = (UCase(itemNm) = UCase(ITEM_ECG))
        If isECGRow Then colECG.Add i

        ' ---- Procedures: passes all four filters and not already a review item ----
        If Not isXRayRow And Not is2DEchoRow And Not isECGRow Then
            Dim docOK As Boolean
            docOK = Not IsExcludedDoctor(docNm) And _
                    UCase(docNm) <> UCase(WKL_EXCLUDE_DOCTOR) And _
                    docNm <> ""

            Dim svcOK As Boolean
            svcOK = UCase(svcNm) <> UCase(SVC_DUE_DISCOUNT) And _
                    UCase(svcNm) <> UCase(SVC_RADIOLOGY) And _
                    UCase(svcNm) <> UCase(SVC_OP_CONSULTATIONS)

            Dim deptOK As Boolean
            deptOK = UCase(deptNm) <> UCase(DEPT_PHYSIOTHERAPY)

            If docOK And svcOK And deptOK Then colProc.Add i
        End If

    Next i

    ' ---- Write each review sheet ----
    WriteInterimSheet SHEET_XRAY, colXRay, srcArr
    WriteInterimSheet SHEET_2DECHO, col2DEcho, srcArr
    WriteInterimSheet SHEET_ECG, colECG, srcArr
    WriteInterimSheet SHEET_PROCEDURES, colProc, srcArr

    ' ---- Delete ALL matched rows from Others sheet ----
    ' Union of all four write collections (every matching row, already no dedup).
    Dim dictDelRows As Object
    Set dictDelRows = CreateObject("Scripting.Dictionary")

    Dim rIdx As Variant
    For Each rIdx In colXRay
        If Not dictDelRows.exists(CLng(rIdx)) Then dictDelRows.Add CLng(rIdx), 1
    Next rIdx
    For Each rIdx In col2DEcho
        If Not dictDelRows.exists(CLng(rIdx)) Then dictDelRows.Add CLng(rIdx), 1
    Next rIdx
    For Each rIdx In colECG
        If Not dictDelRows.exists(CLng(rIdx)) Then dictDelRows.Add CLng(rIdx), 1
    Next rIdx
    For Each rIdx In colProc
        If Not dictDelRows.exists(CLng(rIdx)) Then dictDelRows.Add CLng(rIdx), 1
    Next rIdx

    If dictDelRows.Count > 0 Then
        ' Sort row numbers descending so deletion doesn't shift indices
        Dim delKeys() As Variant: delKeys = dictDelRows.Keys
        Dim n As Long: n = dictDelRows.Count

        ' Bubble sort descending
        Dim a As Long, b As Long, tmpDel As Variant
        For a = 0 To n - 2
            For b = 0 To n - a - 2
                If CLng(delKeys(b)) < CLng(delKeys(b + 1)) Then
                    tmpDel = delKeys(b): delKeys(b) = delKeys(b + 1): delKeys(b + 1) = tmpDel
                End If
            Next b
        Next a

        ' Delete rows one by one, bottom-up
        For a = 0 To n - 1
            wsSrc.Rows(CLng(delKeys(a))).Delete
        Next a
    End If

InterimCleanup:
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    Application.EnableEvents = True

End Sub


' =====================================================
' PRIVATE HELPER: WRITE ONE REVIEW SHEET
'
' Column order (14 cols):
'   1  Sr.No
'   2  BillNo
'   3  UHID
'   4  PatientName
'   5  DepartmentName
'   6  SubDepartmentName
'   7  ServiceName
'   8  ItemName
'   9  Performing Doctor   <- data validation dropdown added here
'   10 BillingDate         <- moved after Performing Doctor
'   11 Time                <- moved after BillingDate
'   12 GrossAmount
'   13 DiscountAmount
'   14 NetAmount
'
' Post-write:
'   - Date/Time formatting on cols 10/11
'   - AutoFit all columns
'   - INHOUSE rows highlighted light brown
'   - Data validation dropdown on Performing Doctor column (col 9):
'     list = "INHOUSE" + all unique non-excluded doctor values
'     found in the data, sorted A-Z, INHOUSE always first
' =====================================================
Private Sub WriteInterimSheet(ByVal sheetName As String, _
                               ByVal rowColl As Collection, _
                               ByVal srcArr As Variant)

    ' Delete existing sheet
    Application.DisplayAlerts = False
    On Error Resume Next
    ThisWorkbook.Sheets(sheetName).Delete
    On Error GoTo 0
    Application.DisplayAlerts = True

    ' Create fresh sheet
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets.Add
    ws.Name = sheetName

    Dim rowCount As Long: rowCount = rowColl.Count

    ' ---- Build output array: 1 header row + data rows, 14 columns ----
    ' Column mapping differs from headers() array (which used old order).
    ' We write directly with the new column positions here.
    Dim outArr As Variant
    ReDim outArr(1 To rowCount + 1, 1 To 14)

    ' Headers — new order
    outArr(1, 1) = "Sr.No"
    outArr(1, 2) = "BillNo"
    outArr(1, 3) = "UHID"
    outArr(1, 4) = "PatientName"
    outArr(1, 5) = "DepartmentName"
    outArr(1, 6) = "SubDepartmentName"
    outArr(1, 7) = "ServiceName"
    outArr(1, 8) = "ItemName"
    outArr(1, 9) = "Performing Doctor"
    outArr(1, 10) = "BillingDate"
    outArr(1, 11) = "Time"
    outArr(1, 12) = "GrossAmount"
    outArr(1, 13) = "DiscountAmount"
    outArr(1, 14) = "NetAmount"

    ' Data rows
    Dim outRow As Long: outRow = 2
    Dim rIdx   As Variant
    For Each rIdx In rowColl
        Dim r As Long: r = CLng(rIdx)
        outArr(outRow, 1) = outRow - 1                           ' Sr.No
        outArr(outRow, 2) = srcArr(r, CST_BILLNO)
        outArr(outRow, 3) = srcArr(r, CST_UHID)
        outArr(outRow, 4) = srcArr(r, CST_PATIENTNAME)
        outArr(outRow, 5) = srcArr(r, CST_DEPARTMENT)
        outArr(outRow, 6) = srcArr(r, CST_SUBDEPARTMENT)
        outArr(outRow, 7) = srcArr(r, CST_SERVICENAME)
        outArr(outRow, 8) = srcArr(r, CST_ITEMNAME)
        outArr(outRow, 9) = srcArr(r, CST_PERFORMINGDOCTOR)      ' Performing Doctor
        outArr(outRow, 10) = srcArr(r, CST_BILLINGDATE)          ' BillingDate (moved)
        outArr(outRow, 11) = srcArr(r, CST_TIME)                 ' Time (moved)
        outArr(outRow, 12) = srcArr(r, CST_GROSSAMOUNT)
        outArr(outRow, 13) = srcArr(r, CST_DISCOUNTAMOUNT)
        outArr(outRow, 14) = srcArr(r, CST_NETAMOUNT)
        outRow = outRow + 1
    Next rIdx

    ' Bulk write to sheet
    ws.Range(ws.Cells(1, 1), ws.Cells(rowCount + 1, 14)).Value = outArr

    ' ---- Formatting ----
    ws.Columns(10).NumberFormat = "dd-mm-yyyy"   ' BillingDate (now col 10)
    ws.Columns(11).NumberFormat = "hh:mm"         ' Time (now col 11)
    ws.Columns.AutoFit

    ' ---- Highlight INHOUSE rows in light brown ----
    Dim highlightColor As Long: highlightColor = RGB(210, 180, 140)
    Dim dr As Long
    For dr = 2 To rowCount + 1
        Dim docVal As String: docVal = Trim(CStr(outArr(dr, 9)))  ' col 9 = Performing Doctor
        If IsExcludedDoctor(docVal) And docVal <> "" Then
            ws.Rows(dr).Interior.Color = highlightColor
        End If
    Next dr

    ' ---- Data validation dropdown on Performing Doctor column (col 9) ----
    ' Step 1: collect all unique non-excluded doctor values from this sheet's data
    Dim dictDocs As Object
    Set dictDocs = CreateObject("Scripting.Dictionary")
    dictDocs.CompareMode = 1   ' case-insensitive

    For dr = 2 To rowCount + 1
        Dim dv As String: dv = Trim(CStr(outArr(dr, 9)))
        If Not IsExcludedDoctor(dv) And dv <> "" Then
            If Not dictDocs.exists(UCase(dv)) Then
                dictDocs.Add UCase(dv), dv   ' key=upper, value=original case
            End If
        End If
    Next dr

    ' Step 2: sort doctor names A-Z
    Dim docKeys  As Variant: docKeys = dictDocs.Keys
    Dim docVals  As Variant: docVals = dictDocs.Items
    Dim nDocs    As Long:    nDocs = dictDocs.Count

    If nDocs > 1 Then
        ' Simple bubble sort on keys (doctor names are few)
        Dim ii As Long, jj As Long, tmpK As Variant, tmpV As Variant
        For ii = 0 To nDocs - 2
            For jj = 0 To nDocs - ii - 2
                If docKeys(jj) > docKeys(jj + 1) Then
                    tmpK = docKeys(jj):     docKeys(jj) = docKeys(jj + 1):     docKeys(jj + 1) = tmpK
                    tmpV = docVals(jj):     docVals(jj) = docVals(jj + 1):     docVals(jj + 1) = tmpV
                End If
            Next jj
        Next ii
    End If

    ' Step 3: build comma-separated list string — INHOUSE first, then sorted doctors
    ' Excel data validation list is limited to 255 chars; we truncate gracefully.
    Dim listStr As String: listStr = "INHOUSE"
    Dim di As Long
    For di = 0 To nDocs - 1
        Dim candidate As String: candidate = CStr(docVals(di))
        Dim appendStr As String: appendStr = "," & candidate
        If Len(listStr) + Len(appendStr) <= 255 Then
            listStr = listStr & appendStr
        Else
            Exit For   ' stop adding if we'd exceed Excel's 255-char limit
        End If
    Next di

    ' Step 4: apply validation to data rows in col 9 (skip header row 1)
    If rowCount > 0 Then
        With ws.Range(ws.Cells(2, 9), ws.Cells(rowCount + 1, 9)).Validation
            .Delete
            .Add Type:=xlValidateList, AlertStyle:=xlValidAlertInformation, _
                 Operator:=xlBetween, Formula1:=listStr
            .IgnoreBlank = True
            .InCellDropdown = True
            .ShowInput = False
            .ShowError = False        ' allow free-text entry beyond the list
        End With
    End If

    ' ---- Tab colour — all review sheets share the same green ----
    ws.Tab.Color = TAB_COLOR_REVIEW

End Sub


' =====================================================
' CREATE FINAL SHEET
'
' Builds the "Final" sheet by combining:
'   (A) All rows from ECG, 2D Echo and X-Ray sheets
'       (the review sheets).
'   (B) All rows from the Interim sheet whose
'       UHID+BillNo+ItemName does NOT appear in any
'       review sheet (i.e. non-review Interim rows).
'
' Rows are grouped by BillNo+UHID. Within each group,
' Interim rows come first, then review-sheet rows.
' BillingDate is taken from the row itself; as it is
' common for the same BillNo+UHID, the sort ensures
' the group is contiguous.
'
' Output columns (11):
'   Sr.No | BillingDate | BillNo | UHID | PatientName |
'   DepartmentName | SubDepartmentName | ServiceName |
'   ItemName | Performing Doctor | NetAmount
'
' Review sheet column layout (different from Interim):
'   1=Sr.No  2=BillNo  3=UHID  4=PatientName
'   5=Dept   6=SubDept 7=ServiceName  8=ItemName
'   9=PerfDoc 10=BillingDate 11=Time
'   12=Gross  13=Discount  14=Net
' =====================================================
Sub CreateFinalSheet()

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    ' ---- Verify all required source sheets exist ----
    Dim wsInterim As Worksheet
    Dim wsXRay    As Worksheet
    Dim ws2DEcho  As Worksheet
    Dim wsECG     As Worksheet
    Dim wsProc    As Worksheet

    On Error Resume Next
    Set wsInterim = ThisWorkbook.Sheets(SHEET_OTHERS)
    Set wsXRay = ThisWorkbook.Sheets(SHEET_XRAY)
    Set ws2DEcho = ThisWorkbook.Sheets(SHEET_2DECHO)
    Set wsECG = ThisWorkbook.Sheets(SHEET_ECG)
    Set wsProc = ThisWorkbook.Sheets(SHEET_PROCEDURES)
    On Error GoTo 0

    If wsInterim Is Nothing Then
        MsgBox "Sheet '" & SHEET_OTHERS & "' not found. Run Create Review Sheets first.", _
               vbExclamation, "Create Final Sheet"
        GoTo FinalCleanup
    End If
    If wsXRay Is Nothing Or ws2DEcho Is Nothing Or wsECG Is Nothing Or wsProc Is Nothing Then
        MsgBox "One or more review sheets (X-Ray, 2D Echo, ECG, Procedures) not found." & vbNewLine & _
               "Run Create Review Sheets first.", _
               vbExclamation, "Create Final Sheet"
        GoTo FinalCleanup
    End If

    ' ---- Read all source sheets into arrays ----
    Dim intLastRow  As Long: intLastRow = FindLastRow(wsInterim, CST_BILLNO)
    Dim xrLastRow   As Long: xrLastRow = FindLastRow(wsXRay, 2)
    Dim echoLastRow As Long: echoLastRow = FindLastRow(ws2DEcho, 2)
    Dim ecgLastRow  As Long: ecgLastRow = FindLastRow(wsECG, 2)
    Dim procLastRow As Long: procLastRow = FindLastRow(wsProc, 2)

    Dim intArr  As Variant: intArr = ReadSheetToArray(wsInterim, IIf(intLastRow >= 2, intLastRow, 2), CST_COLS)
    Dim xrArr   As Variant: xrArr = ReadSheetToArray(wsXRay, IIf(xrLastRow >= 2, xrLastRow, 2), 14)
    Dim echoArr As Variant: echoArr = ReadSheetToArray(ws2DEcho, IIf(echoLastRow >= 2, echoLastRow, 2), 14)
    Dim ecgArr  As Variant: ecgArr = ReadSheetToArray(wsECG, IIf(ecgLastRow >= 2, ecgLastRow, 2), 14)
    Dim procArr As Variant: procArr = ReadSheetToArray(wsProc, IIf(procLastRow >= 2, procLastRow, 2), 14)

    ' ---- STEP 1: Build exclusion set from all review sheets ----
    ' Key = UHID | BillNo | UCase(ItemName)
    ' Review layout: col2=BillNo, col3=UHID, col8=ItemName
    Dim dictExclude As Object
    Set dictExclude = CreateObject("Scripting.Dictionary")
    dictExclude.CompareMode = 1

    Dim r As Long
    Dim exKey As String

    If xrLastRow >= 2 Then
        For r = 2 To xrLastRow
            exKey = Trim(CStr(xrArr(r, 3))) & "|" & Trim(CStr(xrArr(r, 2))) & "|" & UCase(Trim(CStr(xrArr(r, 8))))
            If Not dictExclude.exists(exKey) Then dictExclude.Add exKey, 1
        Next r
    End If
    If echoLastRow >= 2 Then
        For r = 2 To echoLastRow
            exKey = Trim(CStr(echoArr(r, 3))) & "|" & Trim(CStr(echoArr(r, 2))) & "|" & UCase(Trim(CStr(echoArr(r, 8))))
            If Not dictExclude.exists(exKey) Then dictExclude.Add exKey, 1
        Next r
    End If
    If ecgLastRow >= 2 Then
        For r = 2 To ecgLastRow
            exKey = Trim(CStr(ecgArr(r, 3))) & "|" & Trim(CStr(ecgArr(r, 2))) & "|" & UCase(Trim(CStr(ecgArr(r, 8))))
            If Not dictExclude.exists(exKey) Then dictExclude.Add exKey, 1
        Next r
    End If
    If procLastRow >= 2 Then
        For r = 2 To procLastRow
            exKey = Trim(CStr(procArr(r, 3))) & "|" & Trim(CStr(procArr(r, 2))) & "|" & UCase(Trim(CStr(procArr(r, 8))))
            If Not dictExclude.exists(exKey) Then dictExclude.Add exKey, 1
        Next r
    End If

    ' ---- STEP 2: Collect all rows into pool ----
    ' pool cols 1-11 = Final output values
    ' pool col 12    = groupKey (BillNo|UHID) for sorting
    ' pool col 13    = sourceTag: 0=Others, 1=Review (Others rows sort first within group)
    Dim maxRows As Long
    maxRows = (IIf(intLastRow > 1, intLastRow - 1, 0)) + _
              (IIf(xrLastRow > 1, xrLastRow - 1, 0)) + _
              (IIf(echoLastRow > 1, echoLastRow - 1, 0)) + _
              (IIf(ecgLastRow > 1, ecgLastRow - 1, 0)) + _
              (IIf(procLastRow > 1, procLastRow - 1, 0))

    If maxRows < 1 Then
        MsgBox "No data rows found across source sheets.", vbInformation, "Create Final Sheet"
        GoTo FinalCleanup
    End If

    Dim pool() As Variant
    ReDim pool(1 To maxRows, 1 To 13)
    Dim poolRow As Long: poolRow = 0

    ' Add non-excluded Interim rows
    If intLastRow >= 2 Then
        For r = 2 To intLastRow
            Dim intKey As String
            intKey = Trim(CStr(intArr(r, CST_UHID))) & "|" & _
                     Trim(CStr(intArr(r, CST_BILLNO))) & "|" & _
                     UCase(Trim(CStr(intArr(r, CST_ITEMNAME))))
            If Not dictExclude.exists(intKey) Then
                poolRow = poolRow + 1
                pool(poolRow, FNL_SRNO) = 0
                pool(poolRow, FNL_BILLINGDATE) = intArr(r, CST_BILLINGDATE)
                pool(poolRow, FNL_BILLNO) = intArr(r, CST_BILLNO)
                pool(poolRow, FNL_UHID) = intArr(r, CST_UHID)
                pool(poolRow, FNL_PATIENTNAME) = intArr(r, CST_PATIENTNAME)
                pool(poolRow, FNL_DEPARTMENT) = intArr(r, CST_DEPARTMENT)
                pool(poolRow, FNL_SUBDEPARTMENT) = intArr(r, CST_SUBDEPARTMENT)
                pool(poolRow, FNL_SERVICENAME) = intArr(r, CST_SERVICENAME)
                pool(poolRow, FNL_ITEMNAME) = intArr(r, CST_ITEMNAME)
                pool(poolRow, FNL_PERFORMINGDOCTOR) = intArr(r, CST_PERFORMINGDOCTOR)
                pool(poolRow, FNL_NETAMOUNT) = intArr(r, CST_NETAMOUNT)
                pool(poolRow, 12) = Trim(CStr(intArr(r, CST_BILLNO))) & "|" & Trim(CStr(intArr(r, CST_UHID)))
                pool(poolRow, 13) = 0
            End If
        Next r
    End If

    ' Add all review-sheet rows
    ' Review layout: col2=BillNo col3=UHID col4=PatName col5=Dept col6=SubDept
    '                col7=ServiceName col8=ItemName col9=PerfDoc col10=BillingDate col14=Net
    Dim revPass As Long
    Dim revArr  As Variant
    Dim revLast As Long

    For revPass = 1 To 4
        Select Case revPass
            Case 1: revArr = xrArr:   revLast = xrLastRow
            Case 2: revArr = echoArr: revLast = echoLastRow
            Case 3: revArr = ecgArr:  revLast = ecgLastRow
            Case 4: revArr = procArr: revLast = procLastRow
        End Select
        If revLast >= 2 Then
            For r = 2 To revLast
                poolRow = poolRow + 1
                pool(poolRow, FNL_SRNO) = 0
                pool(poolRow, FNL_BILLINGDATE) = revArr(r, 10)
                pool(poolRow, FNL_BILLNO) = revArr(r, 2)
                pool(poolRow, FNL_UHID) = revArr(r, 3)
                pool(poolRow, FNL_PATIENTNAME) = revArr(r, 4)
                pool(poolRow, FNL_DEPARTMENT) = revArr(r, 5)
                pool(poolRow, FNL_SUBDEPARTMENT) = revArr(r, 6)
                pool(poolRow, FNL_SERVICENAME) = revArr(r, 7)
                pool(poolRow, FNL_ITEMNAME) = revArr(r, 8)
                pool(poolRow, FNL_PERFORMINGDOCTOR) = revArr(r, 9)
                pool(poolRow, FNL_NETAMOUNT) = revArr(r, 14)
                pool(poolRow, 12) = Trim(CStr(revArr(r, 2))) & "|" & Trim(CStr(revArr(r, 3)))
                pool(poolRow, 13) = 1
            Next r
        End If
    Next revPass

    Dim totalRows As Long: totalRows = poolRow
    If totalRows = 0 Then
        MsgBox "No rows to write to Final sheet.", vbInformation, "Create Final Sheet"
        GoTo FinalCleanup
    End If

    ' ---- STEP 3: Stable insertion sort by groupKey then sourceTag ----
    Dim ii As Long, jj As Long, cc As Long
    Dim tmpRow(1 To 13) As Variant
    Dim cmpA As String, cmpB As String

    For ii = 2 To totalRows
        For cc = 1 To 13: tmpRow(cc) = pool(ii, cc): Next cc
        jj = ii - 1
        cmpA = CStr(tmpRow(12)) & Chr(1) & CStr(tmpRow(13))
        Do While jj >= 1
            cmpB = CStr(pool(jj, 12)) & Chr(1) & CStr(pool(jj, 13))
            If cmpB <= cmpA Then Exit Do
            For cc = 1 To 13: pool(jj + 1, cc) = pool(jj, cc): Next cc
            jj = jj - 1
        Loop
        For cc = 1 To 13: pool(jj + 1, cc) = tmpRow(cc): Next cc
    Next ii

    ' ---- STEP 4: Build output array with Sr.No ----
    Dim outArr As Variant
    ReDim outArr(1 To totalRows + 1, 1 To FNL_COLS)

    outArr(1, FNL_SRNO) = "Sr.No"
    outArr(1, FNL_BILLINGDATE) = "BillingDate"
    outArr(1, FNL_BILLNO) = "BillNo"
    outArr(1, FNL_UHID) = "UHID"
    outArr(1, FNL_PATIENTNAME) = "PatientName"
    outArr(1, FNL_DEPARTMENT) = "DepartmentName"
    outArr(1, FNL_SUBDEPARTMENT) = "SubDepartmentName"
    outArr(1, FNL_SERVICENAME) = "ServiceName"
    outArr(1, FNL_ITEMNAME) = "ItemName"
    outArr(1, FNL_PERFORMINGDOCTOR) = "Performing Doctor"
    outArr(1, FNL_NETAMOUNT) = "NetAmount"

    Dim outRow As Long: outRow = 1
    For ii = 1 To totalRows
        outRow = outRow + 1
        outArr(outRow, FNL_SRNO) = outRow - 1
        outArr(outRow, FNL_BILLINGDATE) = pool(ii, FNL_BILLINGDATE)
        outArr(outRow, FNL_BILLNO) = pool(ii, FNL_BILLNO)
        outArr(outRow, FNL_UHID) = pool(ii, FNL_UHID)
        outArr(outRow, FNL_PATIENTNAME) = pool(ii, FNL_PATIENTNAME)
        outArr(outRow, FNL_DEPARTMENT) = pool(ii, FNL_DEPARTMENT)
        outArr(outRow, FNL_SUBDEPARTMENT) = pool(ii, FNL_SUBDEPARTMENT)
        outArr(outRow, FNL_SERVICENAME) = pool(ii, FNL_SERVICENAME)
        outArr(outRow, FNL_ITEMNAME) = pool(ii, FNL_ITEMNAME)
        outArr(outRow, FNL_PERFORMINGDOCTOR) = pool(ii, FNL_PERFORMINGDOCTOR)
        outArr(outRow, FNL_NETAMOUNT) = Round(pool(ii, FNL_NETAMOUNT), 0)
    Next ii

    ' ---- STEP 5: Write to Monthly sheet ----
    ' Build sheet name "Monthly D1-D2" from Custom date range
    Dim dateRange   As String: dateRange = GetCustomDateRange()
    Dim monthlyName As String
    If dateRange <> "" Then
        monthlyName = "Final " & dateRange
    Else
        monthlyName = SHEET_FINAL_BASE
    End If

    ' Delete any existing sheet whose name starts with "Final"
    Application.DisplayAlerts = False
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Sheets
        If Left(ws.Name, 5) = "Final" Then ws.Delete
    Next ws
    Application.DisplayAlerts = True

    Dim wsFinal As Worksheet
    Set wsFinal = ThisWorkbook.Sheets.Add
    wsFinal.Name = monthlyName

    wsFinal.Range(wsFinal.Cells(1, 1), wsFinal.Cells(totalRows + 1, FNL_COLS)).Value = outArr
    wsFinal.Columns(FNL_BILLINGDATE).NumberFormat = "dd-mm-yyyy"

    ' ---- Round NetAmount to zero decimals ----
    wsFinal.Columns(FNL_NETAMOUNT).NumberFormat = "#,##0"

    ' ---- Column widths ----
    wsFinal.Columns(FNL_SRNO).ColumnWidth = 4
    wsFinal.Columns(FNL_BILLINGDATE).ColumnWidth = 12
    wsFinal.Columns(FNL_BILLNO).ColumnWidth = 12
    wsFinal.Columns(FNL_UHID).ColumnWidth = 12
    wsFinal.Columns(FNL_PATIENTNAME).ColumnWidth = 23
    wsFinal.Columns(FNL_DEPARTMENT).ColumnWidth = 15
    wsFinal.Columns(FNL_SUBDEPARTMENT).ColumnWidth = 18
    wsFinal.Columns(FNL_SERVICENAME).ColumnWidth = 18
    wsFinal.Columns(FNL_ITEMNAME).ColumnWidth = 25
    wsFinal.Columns(FNL_PERFORMINGDOCTOR).ColumnWidth = 18
    wsFinal.Columns(FNL_NETAMOUNT).ColumnWidth = 15

    ' ---- Header row formatting — scoped to cols A:K only ----
    With wsFinal.Range(wsFinal.Cells(1, 1), wsFinal.Cells(1, FNL_COLS))
        .Interior.Color = RGB(31, 73, 125)         ' dark navy blue
        .Font.Color = RGB(255, 255, 255)           ' white text
        .Font.Bold = True
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With
    wsFinal.Rows(1).RowHeight = 18

    ' ---- Group shading by BillNo+UHID — scoped to cols A:K only ----
    ' Alternate between white and light steel blue per group.
    ' pool() col 12 holds the groupKey for each data row in order.
    Dim grpColor    As Long
    Dim lastGrpKey  As String: lastGrpKey = ""
    Dim colorToggle As Boolean: colorToggle = False
    Dim COLOR_A     As Long: COLOR_A = RGB(255, 255, 255)   ' white
    Dim COLOR_B     As Long: COLOR_B = RGB(218, 232, 252)   ' light steel blue

    Dim dr As Long
    For dr = 1 To totalRows
        Dim thisKey As String: thisKey = CStr(pool(dr, 12))
        If thisKey <> lastGrpKey Then
            colorToggle = Not colorToggle
            lastGrpKey = thisKey
        End If
        grpColor = IIf(colorToggle, COLOR_A, COLOR_B)
        ' Apply colour only to cols A:K, not the whole row
        wsFinal.Range(wsFinal.Cells(dr + 1, 1), _
                      wsFinal.Cells(dr + 1, FNL_COLS)).Interior.Color = grpColor
    Next dr

    ' ---- Subtle grid borders on the data range (cols A:K) ----
    ' Inside lines: thin, light grey. Outside border: thin, medium grey.
    Dim dataRng As Range
    Set dataRng = wsFinal.Range(wsFinal.Cells(1, 1), wsFinal.Cells(totalRows + 1, FNL_COLS))

    ' Inside horizontal and vertical lines — light grey, thin
    With dataRng.Borders(xlInsideHorizontal)
        .LineStyle = xlContinuous
        .Weight = xlThin
        .Color = RGB(198, 198, 198)
    End With
    With dataRng.Borders(xlInsideVertical)
        .LineStyle = xlContinuous
        .Weight = xlThin
        .Color = RGB(198, 198, 198)
    End With

    ' Outer border — slightly darker grey, thin
    With dataRng.Borders(xlEdgeTop)
        .LineStyle = xlContinuous: .Weight = xlThin: .Color = RGB(150, 150, 150)
    End With
    With dataRng.Borders(xlEdgeBottom)
        .LineStyle = xlContinuous: .Weight = xlThin: .Color = RGB(150, 150, 150)
    End With
    With dataRng.Borders(xlEdgeLeft)
        .LineStyle = xlContinuous: .Weight = xlThin: .Color = RGB(150, 150, 150)
    End With
    With dataRng.Borders(xlEdgeRight)
        .LineStyle = xlContinuous: .Weight = xlThin: .Color = RGB(150, 150, 150)
    End With

    ' ---- Freeze row 1 only (no column freeze) ----
    wsFinal.Activate
    wsFinal.Cells(2, 1).Select
    ActiveWindow.FreezePanes = True

    wsFinal.Tab.Color = TAB_COLOR_FINAL

FinalCleanup:
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    Application.EnableEvents = True

End Sub


' =====================================================
' CREATE VACCINE SHEET
'
' Builds a "Vaccine D1-D2" sheet from the "Vaccine Data"
' sheet uploaded by the user.
'
' Source sheet  : SHEET_VACCINE_DATA ("Vaccine Data")
' Output sheet  : SHEET_VACCINE_BASE & " D1-D2"
'
' Column mapping (Vaccine Data -> Vaccine D1-D2):
'   A(1)  date-part only  -> B(2)  BillingDate
'   Y(25) BillStatus      -> C(3)  BillNo
'   B(2)  UHID            -> D(4)  UHID
'   C(3)  PatientName     -> E(5)  PatientName
'   (hardcoded)           -> F(6)  DepartmentName = "Pediatrics"
'   (blank)               -> G(7)  SubDepartmentName
'   (hardcoded)           -> H(8)  ServiceName    = "Vaccinations"
'   G(7)  ItemName        -> I(9)  ItemName
'   AD(30) OrderDoctor    -> J(10) Performing Doctor
'   W(23) MRPAmount       -> K(11) NetAmount
'   P(16) PTR Amount      -> L(12) PurchasePrice
'
' Exclusion rule:
'   Rows where OrderDoctor (col AD) is blank OR matches
'   VAC_EXCLUDE_DOCTOR ("Dr.INHOUSE") are skipped.
'
' Date range D1-D2 is derived from the BillingDate column
' of the Vaccine Data sheet (col A), mirroring how
' GetCustomDateRange works for the OPD pipeline.
'
' Post-write formatting:
'   - BillingDate column formatted dd-mm-yyyy
'   - NetAmount and PurchasePrice formatted #,##0
'   - Column widths set to match Final sheet style
'   - Header row: navy blue background, white bold text
'   - Alternating group shading by BillNo+UHID
'   - Subtle grid borders
'   - Tab colour: TAB_COLOR_FINAL (mid blue)
' =====================================================
Sub CreateVaccineSheet()

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    ' ---- Locate source sheet ----
    Dim wsSrc As Worksheet
    On Error Resume Next
    Set wsSrc = ThisWorkbook.Sheets(SHEET_VACCINE_DATA)
    On Error GoTo 0

    If wsSrc Is Nothing Then
        MsgBox "Sheet '" & SHEET_VACCINE_DATA & "' not found." & vbNewLine & _
               "Please upload the Vaccine file first.", _
               vbExclamation, "Create Vaccine Sheet"
        GoTo VaccineCleanup
    End If

    ' ---- Find last row (anchor on col A — datetime column) ----
    Dim lastRow As Long: lastRow = FindLastRow(wsSrc, VAC_DATETIME)
    If lastRow < 2 Then
        MsgBox "No data found in '" & SHEET_VACCINE_DATA & "'.", _
               vbInformation, "Create Vaccine Sheet"
        GoTo VaccineCleanup
    End If

    ' ---- Read source into array (need up to col AD = 30) ----
    Dim srcArr As Variant
    srcArr = wsSrc.Range(wsSrc.Cells(1, 1), wsSrc.Cells(lastRow, VAC_ORDERDOCTOR)).Value

    ' ---- First pass: determine date range from col A ----
    Dim minDay As Long: minDay = 0
    Dim maxDay As Long: maxDay = 0
    Dim i As Long

    For i = 2 To lastRow
        Dim rawDT As Variant: rawDT = srcArr(i, VAC_DATETIME)
        Dim dtV   As Date
        If IsDate(rawDT) Then
            dtV = CDate(rawDT)
        ElseIf IsNumeric(rawDT) Then
            If CDbl(rawDT) <= 0 Then GoTo NextDTScan
            dtV = CDate(CDbl(rawDT))
        Else
            GoTo NextDTScan
        End If
        Dim dayNum As Long: dayNum = Day(dtV)
        If minDay = 0 Or dayNum < minDay Then minDay = dayNum
        If dayNum > maxDay Then maxDay = dayNum
NextDTScan:
    Next i

    Dim dateRange  As String
    If minDay > 0 Then
        If minDay = maxDay Then
            dateRange = CStr(minDay)
        Else
            dateRange = CStr(minDay) & "-" & CStr(maxDay)
        End If
    End If

    Dim vacName As String
    vacName = IIf(dateRange <> "", SHEET_VACCINE_BASE & " " & dateRange, SHEET_VACCINE_BASE)

    ' ---- Second pass: collect qualifying rows ----
    ' Exclude rows where OrderDoctor is blank or = VAC_EXCLUDE_DOCTOR
    Dim colRows As New Collection

    For i = 2 To lastRow
        Dim orderDoc As String
        orderDoc = Trim(CStr(srcArr(i, VAC_ORDERDOCTOR)))
        ' Skip blank or Dr.INHOUSE
        If orderDoc = "" Then GoTo NextSrcRow
        If UCase(orderDoc) = UCase(VAC_EXCLUDE_DOCTOR) Then GoTo NextSrcRow
        colRows.Add i
NextSrcRow:
    Next i

    Dim rowCount As Long: rowCount = colRows.Count
    If rowCount = 0 Then
        MsgBox "No qualifying rows found in '" & SHEET_VACCINE_DATA & "'." & vbNewLine & _
               "(All rows had blank or Dr.INHOUSE as OrderDoctor.)", _
               vbInformation, "Create Vaccine Sheet"
        GoTo VaccineCleanup
    End If

    ' ---- Build output array ----
    Dim outArr As Variant
    ReDim outArr(1 To rowCount + 1, 1 To VACOUT_COLS)

    ' Headers
    outArr(1, VACOUT_SRNO) = "Sr.No"
    outArr(1, VACOUT_BILLINGDATE) = "BillingDate"
    outArr(1, VACOUT_BILLNO) = "BillNo"
    outArr(1, VACOUT_UHID) = "UHID"
    outArr(1, VACOUT_PATIENTNAME) = "PatientName"
    outArr(1, VACOUT_DEPARTMENT) = "DepartmentName"
    outArr(1, VACOUT_SUBDEPARTMENT) = "SubDepartmentName"
    outArr(1, VACOUT_SERVICENAME) = "ServiceName"
    outArr(1, VACOUT_ITEMNAME) = "ItemName"
    outArr(1, VACOUT_PERFORMINGDOCTOR) = "Performing Doctor"
    outArr(1, VACOUT_NETAMOUNT) = "NetAmount"
    outArr(1, VACOUT_PURCHASEPRICE) = "PurchasePrice"

    ' Data rows
    Dim outRow As Long: outRow = 2
    Dim rIdx   As Variant
    For Each rIdx In colRows
        Dim r As Long: r = CLng(rIdx)

        ' Parse BillingDate: date part only from col A datetime
        Dim rawDate As Variant: rawDate = srcArr(r, VAC_DATETIME)
        Dim dtDate  As Date
        If IsDate(rawDate) Then
            dtDate = CDate(rawDate)
        ElseIf IsNumeric(rawDate) Then
            dtDate = CDate(CDbl(rawDate))
        Else
            dtDate = CDate(0)
        End If
        Dim datePart As Long: datePart = Int(CDbl(dtDate))   ' date serial, no time

        outArr(outRow, VACOUT_SRNO) = outRow - 1
        outArr(outRow, VACOUT_BILLINGDATE) = datePart
        outArr(outRow, VACOUT_BILLNO) = srcArr(r, VAC_BILLSTATUS)
        outArr(outRow, VACOUT_UHID) = srcArr(r, VAC_UHID)
        outArr(outRow, VACOUT_PATIENTNAME) = srcArr(r, VAC_PATIENTNAME)
        outArr(outRow, VACOUT_DEPARTMENT) = VAC_DEPT_HARDCODE            ' "Pediatrics"
        outArr(outRow, VACOUT_SUBDEPARTMENT) = ""                        ' blank
        outArr(outRow, VACOUT_SERVICENAME) = VAC_SVC_HARDCODE            ' "Vaccinations"
        outArr(outRow, VACOUT_ITEMNAME) = srcArr(r, VAC_ITEMNAME)
        outArr(outRow, VACOUT_PERFORMINGDOCTOR) = srcArr(r, VAC_ORDERDOCTOR)
        outArr(outRow, VACOUT_NETAMOUNT) = Val(CStr(srcArr(r, VAC_MRP_AMOUNT)))
        outArr(outRow, VACOUT_PURCHASEPRICE) = Val(CStr(srcArr(r, VAC_PTR_AMOUNT)))

        outRow = outRow + 1
    Next rIdx

    ' ---- Delete any existing Vaccine sheet ----
    Application.DisplayAlerts = False
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Sheets
        If Left(ws.Name, 7) = "Vaccine" And ws.Name <> SHEET_VACCINE_DATA Then ws.Delete
    Next ws
    Application.DisplayAlerts = True

    ' ---- Create output sheet ----
    Dim wsVac As Worksheet
    Set wsVac = ThisWorkbook.Sheets.Add
    wsVac.Name = vacName

    ' Bulk write
    wsVac.Range(wsVac.Cells(1, 1), wsVac.Cells(rowCount + 1, VACOUT_COLS)).Value = outArr

    ' ---- Number formats ----
    wsVac.Columns(VACOUT_BILLINGDATE).NumberFormat = "dd-mm-yyyy"
    wsVac.Columns(VACOUT_NETAMOUNT).NumberFormat = "#,##0"
    wsVac.Columns(VACOUT_PURCHASEPRICE).NumberFormat = "#,##0"

    ' ---- Column widths ----
    wsVac.Columns(VACOUT_SRNO).ColumnWidth = 4
    wsVac.Columns(VACOUT_BILLINGDATE).ColumnWidth = 12
    wsVac.Columns(VACOUT_BILLNO).ColumnWidth = 12
    wsVac.Columns(VACOUT_UHID).ColumnWidth = 12
    wsVac.Columns(VACOUT_PATIENTNAME).ColumnWidth = 23
    wsVac.Columns(VACOUT_DEPARTMENT).ColumnWidth = 12
    wsVac.Columns(VACOUT_SUBDEPARTMENT).ColumnWidth = 18
    wsVac.Columns(VACOUT_SERVICENAME).ColumnWidth = 14
    wsVac.Columns(VACOUT_ITEMNAME).ColumnWidth = 25
    wsVac.Columns(VACOUT_PERFORMINGDOCTOR).ColumnWidth = 18
    wsVac.Columns(VACOUT_NETAMOUNT).ColumnWidth = 13
    wsVac.Columns(VACOUT_PURCHASEPRICE).ColumnWidth = 14

    ' ---- Header row formatting ----
    With wsVac.Range(wsVac.Cells(1, 1), wsVac.Cells(1, VACOUT_COLS))
        .Interior.Color = RGB(31, 73, 125)
        .Font.Color = RGB(255, 255, 255)
        .Font.Bold = True
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With
    wsVac.Rows(1).RowHeight = 18

    ' ---- Alternating group shading by BillNo+UHID ----
    Dim lastGrpKey  As String:  lastGrpKey = ""
    Dim colorToggle As Boolean: colorToggle = False
    Dim COLOR_A     As Long:    COLOR_A = RGB(255, 255, 255)
    Dim COLOR_B     As Long:    COLOR_B = RGB(218, 232, 252)

    Dim dr As Long
    For dr = 2 To rowCount + 1
        Dim grpKey As String
        grpKey = Trim(CStr(outArr(dr, VACOUT_BILLNO))) & "|" & _
                 Trim(CStr(outArr(dr, VACOUT_UHID)))
        If grpKey <> lastGrpKey Then
            colorToggle = Not colorToggle
            lastGrpKey = grpKey
        End If
        wsVac.Range(wsVac.Cells(dr, 1), wsVac.Cells(dr, VACOUT_COLS)).Interior.Color = _
            IIf(colorToggle, COLOR_A, COLOR_B)
    Next dr

    ' ---- Grid borders ----
    Dim dataRng As Range
    Set dataRng = wsVac.Range(wsVac.Cells(1, 1), wsVac.Cells(rowCount + 1, VACOUT_COLS))
    With dataRng.Borders(xlInsideHorizontal)
        .LineStyle = xlContinuous: .Weight = xlThin: .Color = RGB(198, 198, 198)
    End With
    With dataRng.Borders(xlInsideVertical)
        .LineStyle = xlContinuous: .Weight = xlThin: .Color = RGB(198, 198, 198)
    End With
    With dataRng.Borders(xlEdgeTop)
        .LineStyle = xlContinuous: .Weight = xlThin: .Color = RGB(150, 150, 150)
    End With
    With dataRng.Borders(xlEdgeBottom)
        .LineStyle = xlContinuous: .Weight = xlThin: .Color = RGB(150, 150, 150)
    End With
    With dataRng.Borders(xlEdgeLeft)
        .LineStyle = xlContinuous: .Weight = xlThin: .Color = RGB(150, 150, 150)
    End With
    With dataRng.Borders(xlEdgeRight)
        .LineStyle = xlContinuous: .Weight = xlThin: .Color = RGB(150, 150, 150)
    End With

    ' ---- Freeze row 1 ----
    wsVac.Activate
    wsVac.Cells(2, 1).Select
    ActiveWindow.FreezePanes = True

    ' ---- Tab colour ----
    wsVac.Tab.Color = TAB_COLOR_FINAL

VaccineCleanup:
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    Application.EnableEvents = True

End Sub



'
' Builds a summary "Data" sheet from the Others sheet.
' Three columns: Sr.No | Description | Amount
'
' Fixed rows (in order):
'   Total Revenues          — sum of all NetAmount
'   OPD Charges             — (blank for now)
'   Consultation            — sum where ServiceName = "OP Consultations"
'   Diagnostics (ECG)       — sum where ItemName = "ECG"
'   Injection               — (blank)
'   Procedure Charges       — (blank)
'   Pathology               — sum where DepartmentName = "Pathology"
'   Physiotherapy           — sum where DepartmentName = "Physiotherapy"
'   Sonography              — sum where Dept = "Radiology" AND SubDept = "USG"
'   2D Echo / TMT           — sum where Dept = "Radiology" AND SubDept = "Cardiology" or "CARDIOLOGY"
'   Vaccinations            — (blank)
'   Walk In Health Check    — (blank)
'   X-Ray                   — sum where Dept = "Radiology" AND SubDept = "X-RAY"
'   Pharmacy                — (blank)
'   Total Walk In's         — (blank)
'   Consultation Walk In's  — (blank)
'   Laboratory Walk In's    — (blank)
'
' Source for most aggregations: SHEET_OTHERS
' Source for Sonography, 2D Echo/TMT, X-Ray: the three
' review sheets (SHEET_2DECHO, SHEET_ECG, SHEET_XRAY),
' whose NetAmount is in col 14 and ItemName in col 8.
' Output: SHEET_DATA_BASE (deleted and recreated each run)
' =====================================================
' CREATE DATA SHEET  (called CreateWeeklySheet internally)
'
' Reads the Final "D1-D2" sheet and builds a summary
' Data sheet. Single pass through Final cols:
'   FNL_BILLNO(3) FNL_UHID(4) FNL_DEPARTMENT(6)
'   FNL_SUBDEPARTMENT(7) FNL_SERVICENAME(8)
'   FNL_ITEMNAME(9) FNL_PERFORMINGDOCTOR(10)
'   FNL_NETAMOUNT(11)
'
' Consultation = ServiceName in:
'   OP Consultations | OPD Charges | Other Charges |
'   Procedure Charges | Radiology Services
' =====================================================
Sub CreateWeeklySheet()

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    ' ---- Find the Final sheet (name starts with "Final ") ----
    Dim wsFinalSrc As Worksheet
    Dim wsLoop     As Worksheet
    For Each wsLoop In ThisWorkbook.Sheets
        If Left(wsLoop.Name, 6) = "Final " Then
            Set wsFinalSrc = wsLoop
            Exit For
        End If
    Next wsLoop

    If wsFinalSrc Is Nothing Then
        MsgBox "No 'Final' sheet found (expected 'Final D1-D2')." & vbNewLine & _
               "Please run Create Final Sheet first.", _
               vbExclamation, "Create Data Sheet"
        GoTo WeeklyCleanup
    End If

    Dim lastRow As Long: lastRow = FindLastRow(wsFinalSrc, FNL_BILLNO)
    If lastRow < 2 Then
        MsgBox "No data found in '" & wsFinalSrc.Name & "'.", _
               vbInformation, "Create Data Sheet"
        GoTo WeeklyCleanup
    End If

    Dim srcArr As Variant
    srcArr = ReadSheetToArray(wsFinalSrc, lastRow, FNL_COLS)

    ' ---- Single pass: accumulate all sums and collect doctors ----
    Dim sumTotal        As Double
    Dim sumConsultation As Double
    Dim sumECG          As Double
    Dim sumPathology    As Double
    Dim sumPhysio       As Double
    Dim sumSonography   As Double
    Dim sum2DEcho       As Double
    Dim sumXRay         As Double
    Dim sumWalkInHealthCheck As Double

    Dim dictDocs As Object
    Set dictDocs = CreateObject("Scripting.Dictionary")
    dictDocs.CompareMode = 1

    Dim dictDocBill As Object
    Set dictDocBill = CreateObject("Scripting.Dictionary")
    dictDocBill.CompareMode = 1

    ' Walk-In count dictionaries (keyed on unique identifiers)
    ' dictAllUHID    : key = UHID            → Total Walk In's
    ' dictLabUHID    : key = UHID            → Laboratory Walk In's (Pathology only)
    ' dictConsultUHID: key = UHID|UCase(Doc) → Consultation Walk In's
    '                  (ItemName = "OP Consultations", valid doctor only)
    Dim dictAllUHID     As Object: Set dictAllUHID = CreateObject("Scripting.Dictionary")
    Dim dictLabUHID     As Object: Set dictLabUHID = CreateObject("Scripting.Dictionary")
    Dim dictConsultUHID As Object: Set dictConsultUHID = CreateObject("Scripting.Dictionary")
    dictAllUHID.CompareMode = 1
    dictLabUHID.CompareMode = 1
    dictConsultUHID.CompareMode = 1

    ' Deduplication dictionaries for amounts that can appear in both
    ' Others and Procedures sections of the Final sheet.
    ' Key = BillNo|UHID|UCase(ItemName)|Round(NetAmount,0)
    ' Pathology and Walk In Health Check rows can be routed to Procedures
    ' AND remain in Others, causing them to appear twice in Final.
    Dim dictPathDedup   As Object: Set dictPathDedup = CreateObject("Scripting.Dictionary")
    Dim dictWalkDedup   As Object: Set dictWalkDedup = CreateObject("Scripting.Dictionary")
    dictPathDedup.CompareMode = 1
    dictWalkDedup.CompareMode = 1

    Dim i As Long
    For i = 2 To lastRow

        Dim netAmt  As Double: netAmt = Val(CStr(srcArr(i, FNL_NETAMOUNT)))
        Dim dept    As String: dept = Trim(CStr(srcArr(i, FNL_DEPARTMENT)))
        Dim subDept As String: subDept = Trim(CStr(srcArr(i, FNL_SUBDEPARTMENT)))
        Dim svcName As String: svcName = Trim(CStr(srcArr(i, FNL_SERVICENAME)))
        Dim itmName As String: itmName = Trim(CStr(srcArr(i, FNL_ITEMNAME)))
        Dim perfDoc As String: perfDoc = Trim(CStr(srcArr(i, FNL_PERFORMINGDOCTOR)))
        Dim uhid    As String: uhid = Trim(CStr(srcArr(i, FNL_UHID)))
        Dim billNo  As String: billNo = Trim(CStr(srcArr(i, FNL_BILLNO)))

        sumTotal = sumTotal + netAmt

        ' Consultation (Sr.No 3) — ServiceName = "OP Consultations" only
        Dim isConsult As Boolean
        isConsult = (UCase(svcName) = UCase(WKL_SVC_CONSULTATION))
        If isConsult Then sumConsultation = sumConsultation + netAmt

        ' Diagnostics (ECG)
        If UCase(itmName) = UCase(ITEM_ECG) Then sumECG = sumECG + netAmt

        ' Walk In Health Check flag — computed once, used to exclude from Pathology
        ' Covers AG Care, AG WOMEN and Vitalife (all case-insensitive substring)
        Dim isWalkIn As Boolean
        isWalkIn = InStr(1, itmName, WKL_SVC_AGCARE, vbTextCompare) > 0 Or _
                   InStr(1, itmName, WKL_SVC_AGWOMEN, vbTextCompare) > 0 Or _
                   InStr(1, itmName, WKL_SVC_VITALIFE, vbTextCompare) > 0

        ' Pathology — DepartmentName = Pathology, but exclude Walk In Health Check
        ' items (AG Care, AG Women, Vitalife) which also sit in Pathology dept
        ' Deduped to prevent double-counting across Others and Procedures in Final
        If UCase(dept) = UCase(WKL_DEPT_PATHOLOGY) And Not isWalkIn Then
            Dim pathKey As String
            pathKey = billNo & "|" & uhid & "|" & UCase(itmName) & "|" & CStr(CLng(Round(netAmt, 0)))
            If Not dictPathDedup.exists(pathKey) Then
                dictPathDedup.Add pathKey, 1
                sumPathology = sumPathology + netAmt
            End If
        End If

        ' Physiotherapy
        If UCase(dept) = UCase(DEPT_PHYSIOTHERAPY) Then sumPhysio = sumPhysio + netAmt

        ' Radiology sub-departments
        If UCase(dept) = UCase(WKL_DEPT_RADIOLOGY) Then
            If UCase(subDept) = UCase(WKL_SUBDEPT_USG) Then sumSonography = sumSonography + netAmt
            If UCase(subDept) = UCase(WKL_SUBDEPT_CARDIOLOGY) Then sum2DEcho = sum2DEcho + netAmt
            If UCase(subDept) = UCase(WKL_SUBDEPT_XRAY) Then sumXRay = sumXRay + netAmt
        End If

        ' X-Ray by ItemName (for rows not already caught by Radiology/SubDept)
        If InStr(1, itmName, ITEM_XRAY_KEYWORD, vbTextCompare) > 0 Then
            If UCase(dept) <> UCase(WKL_DEPT_RADIOLOGY) Then sumXRay = sumXRay + netAmt
        End If

        ' Walk In Health Check (Sr.No 12) — isWalkIn already computed above
        ' Deduped to prevent double-counting across Others and Procedures in Final
        If isWalkIn Then
            Dim walkKey As String
            walkKey = billNo & "|" & uhid & "|" & UCase(itmName) & "|" & CStr(CLng(Round(netAmt, 0)))
            If Not dictWalkDedup.exists(walkKey) Then
                dictWalkDedup.Add walkKey, 1
                sumWalkInHealthCheck = sumWalkInHealthCheck + netAmt
            End If
        End If

        ' Collect valid doctors
        If Not IsExcludedDoctor(perfDoc) And UCase(perfDoc) <> UCase(WKL_EXCLUDE_DOCTOR) Then
            If Not dictDocs.exists(UCase(perfDoc)) Then dictDocs.Add UCase(perfDoc), perfDoc
        End If

        ' Per-doctor UHID+BillNo tracking — ALL rows, no ServiceName filter
        ' Exclude AG-Doctor, INHOUSE, IN-HOUSE and blank doctors only
        If Not IsExcludedDoctor(perfDoc) And _
           UCase(perfDoc) <> UCase(WKL_EXCLUDE_DOCTOR) Then
            Dim docKey  As String: docKey = UCase(perfDoc)
            Dim billKey As String: billKey = uhid & "|" & billNo
            If Not dictDocBill.exists(docKey) Then
                Dim innerDict As Object
                Set innerDict = CreateObject("Scripting.Dictionary")
                innerDict.CompareMode = 1
                dictDocBill.Add docKey, innerDict
            End If
            If dictDocBill(docKey).exists(billKey) Then
                dictDocBill(docKey)(billKey) = dictDocBill(docKey)(billKey) + netAmt
            Else
                dictDocBill(docKey).Add billKey, netAmt
            End If
        End If

        ' ---- Walk-In counts (from Final sheet) ----
        ' Total Walk In's: count unique UHIDs across all rows
        If uhid <> "" Then
            If Not dictAllUHID.exists(uhid) Then dictAllUHID.Add uhid, 1
        End If

        ' Laboratory Walk In's: unique UHIDs where DepartmentName = Pathology
        If UCase(dept) = UCase(WKL_DEPT_PATHOLOGY) And uhid <> "" Then
            If Not dictLabUHID.exists(uhid) Then dictLabUHID.Add uhid, 1
        End If

        ' Consultation Walk In's: unique UHID+Doctor where ServiceName = "OP Consultations"
        ' Fixed: was incorrectly matching on ItemName — now correctly uses ServiceName
        ' Exclude AG-Doctor and INHOUSE/blank
        If UCase(svcName) = UCase(WKL_SVC_CONSULTATION) And uhid <> "" And _
           Not IsExcludedDoctor(perfDoc) And _
           UCase(perfDoc) <> UCase(WKL_EXCLUDE_DOCTOR) Then
            Dim consultKey As String: consultKey = uhid & "|" & UCase(perfDoc)
            If Not dictConsultUHID.exists(consultKey) Then dictConsultUHID.Add consultKey, 1
        End If

    Next i

    ' ---- Sort doctors A-Z ----
    Dim docKeys As Variant: docKeys = dictDocs.Keys
    Dim docVals As Variant: docVals = dictDocs.Items
    Dim nDocs   As Long:    nDocs = dictDocs.Count

    If nDocs > 1 Then
        Dim di As Long, dj As Long
        Dim tmpK As Variant, tmpV As Variant
        For di = 0 To nDocs - 2
            For dj = 0 To nDocs - di - 2
                If docKeys(dj) > docKeys(dj + 1) Then
                    tmpK = docKeys(dj): docKeys(dj) = docKeys(dj + 1): docKeys(dj + 1) = tmpK
                    tmpV = docVals(dj): docVals(dj) = docVals(dj + 1): docVals(dj + 1) = tmpV
                End If
            Next dj
        Next di
    End If

    ' ---- Per-doctor UHID counts ----
    Dim docCounts() As Long
    ReDim docCounts(0 To nDocs - 1)
    For di = 0 To nDocs - 1
        Dim dKey As String: dKey = CStr(docKeys(di))
        Dim cnt  As Long:   cnt = 0
        If dictDocBill.exists(dKey) Then
            Dim bd As Variant
            For Each bd In dictDocBill(dKey).Items
                If CDbl(bd) > 0 Then cnt = cnt + 1
            Next bd
        End If
        docCounts(di) = cnt
    Next di

    ' ---- Fixed rows ----
    Const BLANK As String = ""
    Dim fixedDescs(1 To 17) As String
    Dim fixedAmts(1 To 17)  As Variant

    fixedDescs(1) = "Total Revenues":          fixedAmts(1) = Round(sumTotal, 0)
    fixedDescs(2) = "OPD Charges":             fixedAmts(2) = BLANK
    fixedDescs(3) = "Consultation":            fixedAmts(3) = Round(sumConsultation, 0)
    fixedDescs(4) = "Diagnostics (ECG)":       fixedAmts(4) = Round(sumECG, 0)
    fixedDescs(5) = "Injection":               fixedAmts(5) = BLANK
    fixedDescs(6) = "Procedure Charges":       fixedAmts(6) = BLANK
    fixedDescs(7) = "Pathology":               fixedAmts(7) = Round(sumPathology, 0)
    fixedDescs(8) = "Physiotherapy":           fixedAmts(8) = Round(sumPhysio, 0)
    fixedDescs(9) = "Sonography":              fixedAmts(9) = Round(sumSonography, 0)
    fixedDescs(10) = "2D Echo / TMT":          fixedAmts(10) = Round(sum2DEcho, 0)
    fixedDescs(11) = "Vaccinations":           fixedAmts(11) = BLANK
    fixedDescs(12) = "Walk In Health Check":   fixedAmts(12) = Round(sumWalkInHealthCheck, 0)
    fixedDescs(13) = "X-Ray":                  fixedAmts(13) = Round(sumXRay, 0)
    fixedDescs(14) = "Pharmacy":               fixedAmts(14) = BLANK
    fixedDescs(15) = "Total Walk In's":        fixedAmts(15) = dictAllUHID.Count
    fixedDescs(16) = "Consultation Walk In's": fixedAmts(16) = dictConsultUHID.Count
    fixedDescs(17) = "Laboratory Walk In's":   fixedAmts(17) = dictLabUHID.Count

    Dim FIXED_ROWS   As Long: FIXED_ROWS = 17
    Dim totalOutRows As Long: totalOutRows = FIXED_ROWS + nDocs

    Dim outArr As Variant
    ReDim outArr(1 To totalOutRows + 1, 1 To 3)
    outArr(1, 1) = "Sr.No": outArr(1, 2) = "Description": outArr(1, 3) = "Amount"

    Dim outRow As Long: outRow = 1
    Dim r As Long
    For r = 1 To FIXED_ROWS
        outRow = outRow + 1
        outArr(outRow, 1) = outRow - 1
        outArr(outRow, 2) = fixedDescs(r)
        outArr(outRow, 3) = fixedAmts(r)
    Next r
    For di = 0 To nDocs - 1
        outRow = outRow + 1
        outArr(outRow, 1) = outRow - 1
        outArr(outRow, 2) = CStr(docVals(di))
        outArr(outRow, 3) = IIf(docCounts(di) > 0, docCounts(di), BLANK)
    Next di

    ' ---- Create Data sheet ----
    Dim dateRange  As String: dateRange = GetCustomDateRange()
    Dim weeklyName As String: weeklyName = IIf(dateRange <> "", "Data " & dateRange, SHEET_WEEKLY)

    Application.DisplayAlerts = False
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Sheets
        If Left(ws.Name, 4) = "Data" Then ws.Delete
    Next ws
    Application.DisplayAlerts = True

    Dim wsData As Worksheet
    Set wsData = ThisWorkbook.Sheets.Add
    wsData.Name = weeklyName
    wsData.Range(wsData.Cells(1, 1), wsData.Cells(totalOutRows + 1, 3)).Value = outArr

    ' Number formats
    ' Rows 2-15: currency amounts (Sr.No 1-14, includes Walk In Health Check)
    wsData.Range(wsData.Cells(2, 3), wsData.Cells(15, 3)).NumberFormat = "#,##0"
    ' Rows 16-18: plain integer counts (Sr.No 15-17 Walk-In counts)
    wsData.Range(wsData.Cells(16, 3), wsData.Cells(FIXED_ROWS + 1, 3)).NumberFormat = "0"
    ' Doctor count rows: plain integer
    If nDocs > 0 Then
        wsData.Range(wsData.Cells(FIXED_ROWS + 2, 3), wsData.Cells(totalOutRows + 1, 3)).NumberFormat = "0"
    End If

    ' Column widths
    wsData.Columns(1).ColumnWidth = 6
    wsData.Columns(2).ColumnWidth = 28
    wsData.Columns(3).ColumnWidth = 16

    ' Header
    With wsData.Range("A1:C1")
        .Interior.Color = RGB(31, 73, 125): .Font.Color = RGB(255, 255, 255)
        .Font.Bold = True: .HorizontalAlignment = xlCenter
    End With
    wsData.Rows(1).RowHeight = 18

    ' Zone colouring
    wsData.Range(wsData.Cells(2, 1), wsData.Cells(15, 3)).Interior.Color = RGB(255, 251, 235)
    wsData.Range("A2:C2").Font.Bold = True
    wsData.Range(wsData.Cells(16, 1), wsData.Cells(18, 3)).Interior.Color = RGB(219, 234, 254)
    If nDocs > 0 Then
        wsData.Range(wsData.Cells(19, 1), wsData.Cells(totalOutRows + 1, 3)).Interior.Color = RGB(220, 237, 220)
    End If

    ' Borders
    Dim dataRng As Range
    Set dataRng = wsData.Range(wsData.Cells(1, 1), wsData.Cells(totalOutRows + 1, 3))
    With dataRng.Borders(xlInsideHorizontal)
        .LineStyle = xlContinuous: .Weight = xlThin: .Color = RGB(198, 198, 198)
    End With
    With dataRng.Borders(xlInsideVertical)
        .LineStyle = xlContinuous: .Weight = xlThin: .Color = RGB(198, 198, 198)
    End With
    With dataRng.Borders(xlEdgeTop)
        .LineStyle = xlContinuous: .Weight = xlThin: .Color = RGB(150, 150, 150)
    End With
    With dataRng.Borders(xlEdgeBottom)
        .LineStyle = xlContinuous: .Weight = xlThin: .Color = RGB(150, 150, 150)
    End With
    With dataRng.Borders(xlEdgeLeft)
        .LineStyle = xlContinuous: .Weight = xlThin: .Color = RGB(150, 150, 150)
    End With
    With dataRng.Borders(xlEdgeRight)
        .LineStyle = xlContinuous: .Weight = xlThin: .Color = RGB(150, 150, 150)
    End With

    ' Freeze and tab colour
    wsData.Activate
    wsData.Cells(2, 1).Select
    ActiveWindow.FreezePanes = True
    wsData.Tab.Color = TAB_COLOR_DATA

WeeklyCleanup:
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    Application.EnableEvents = True

End Sub
