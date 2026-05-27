Attribute VB_Name = "MenuAndUI"
Option Explicit

' =====================================================
' MENUANDUI.BAS
'
' Pipeline orchestrator, file upload infrastructure,
' and right-click context menu (top + bottom).
'
' Menu structure (mirrored top and bottom):
'   OPD Tools
'     ├── Upload Custom
'     ├── Upload Vaccine
'     ├── ─────────────
'     ├── Create Review Sheets
'     ├── Create Final Sheet   (sheet named "Final D1-D2")
'     ├── Create Vaccine       (sheet named "Vaccine D1-D2")
'     └── Create Data Sheet    (sheet named "Data D1-D2")
'
' Wiring — paste into ThisWorkbook module:
'
'   Private Sub Workbook_Open()
'       Call CreateOPDMenu
'   End Sub
'
'   Private Sub Workbook_BeforeClose(Cancel As Boolean)
'       Call RemoveOPDMenu
'   End Sub
'
'   Private Sub Workbook_SheetBeforeRightClick( _
'       ByVal Sh As Object, ByVal Target As Range, Cancel As Boolean)
'       Call CreateOPDMenu
'   End Sub
'
' Dependencies: RulesConfig.bas, CoreProcessing.bas
' =====================================================


' =====================================================
' SECTION 1 - PIPELINE ORCHESTRATORS
' =====================================================

' Create Review Sheets — runs the full cleaning pipeline
' (Others sheet + Procedures, X-Ray, 2D Echo, ECG sheets)
Sub RunReviewSheets()

    Application.ScreenUpdating = False

    Call CreateFinalCleanOPD
    Call RemoveLeadingAsterisks
    Call CopyDoctor_OP_To_DueDiscount
    Call UpdateDueSettlementDoctors
    Call FixPhysioInhouseDoctors
    Call CreateInterimSheets

    Application.ScreenUpdating = True

End Sub


' Create Final Sheet — combines Others + all review sheets
' grouped by BillNo+UHID. Sheet named "Final D1-D2".
Sub RunFinalSheet()

    Application.ScreenUpdating = False
    Call CreateFinalSheet
    Application.ScreenUpdating = True

End Sub


' Create Data Sheet — builds the summary Data sheet.
' Sheet named "Data D1-D2".
Sub RunDataSheet()

    Application.ScreenUpdating = False
    Call CreateWeeklySheet
    Application.ScreenUpdating = True

End Sub


' Create Vaccine Sheet — builds the Vaccine D1-D2 sheet.
' Sheet named "Vaccine D1-D2".
Sub RunVaccineSheet()

    Application.ScreenUpdating = False
    Call CreateVaccineSheet
    Application.ScreenUpdating = True

End Sub


' =====================================================
' SECTION 2 - MENU ACTION WRAPPERS
' Plain no-argument Subs — required by OnAction.
' =====================================================

Sub MenuUploadCustom():  UploadFileToSheet SHEET_CUSTOM:   End Sub
Sub MenuUploadVaccine():  UploadFileToSheet SHEET_VACCINE_DATA: End Sub
Sub MenuRunReview():    Call RunReviewSheets:                End Sub
Sub MenuRunFinal():     Call RunFinalSheet:                  End Sub
Sub MenuRunVaccine():   Call RunVaccineSheet:                End Sub
Sub MenuRunData():      Call RunDataSheet:                   End Sub


' =====================================================
' SECTION 3 - UPLOAD SINGLE FILE
'
' Opens a file-browse dialog pre-labelled for the
' target sheet. Accepts .xlsx, .xls, .csv.
' Creates the named sheet if it does not exist.
' =====================================================
Sub UploadFileToSheet(targetSheetName As String)

    Dim filePath As String
    filePath = Application.GetOpenFilename( _
        FileFilter:="Data Files (*.xlsx;*.xls;*.csv),*.xlsx;*.xls;*.csv", _
        Title:="Select file to load into [" & targetSheetName & "]", _
        MultiSelect:=False)

    If filePath = "False" Or filePath = "" Then
        MsgBox "No file selected. Upload cancelled.", vbExclamation, "Upload Cancelled"
        Exit Sub
    End If

    Application.ScreenUpdating = False
    Application.EnableEvents = False

    Dim rowsLoaded As Long
    rowsLoaded = LoadFileIntoSheet(filePath, targetSheetName)

    Application.ScreenUpdating = True
    Application.EnableEvents = True

    If rowsLoaded > 0 Then
        ' Post-upload setup for Vaccine Data sheet
        If targetSheetName = SHEET_VACCINE_DATA Then
            Dim wsVac As Worksheet
            On Error Resume Next
            Set wsVac = ThisWorkbook.Sheets(SHEET_VACCINE_DATA)
            On Error GoTo 0
            If Not wsVac Is Nothing Then Call ApplyVaccineDataValidation(wsVac)
        End If

        MsgBox "Successfully loaded " & rowsLoaded & " data row(s) into [" & _
               targetSheetName & "].", vbInformation, "Upload Complete"
    Else
        MsgBox "Upload failed or file was empty.", vbExclamation, "Upload Failed"
    End If

End Sub


' =====================================================
' SECTION 4 - INTERNAL: LOAD ONE FILE INTO NAMED SHEET
' Shared by UploadFileToSheet. Returns data rows loaded
' (header excluded), or 0 on failure / empty file.
' =====================================================
Private Function LoadFileIntoSheet(ByVal filePath As String, _
                                    ByVal targetSheetName As String) As Long

    Dim wbSource As Workbook
    Dim wsSource As Worksheet
    Dim wsTarget As Worksheet
    Dim lastRow  As Long
    Dim lastCol  As Long
    Dim fileExt  As String

    On Error GoTo LoadError

    fileExt = LCase(Right(filePath, 4))
    If fileExt = ".csv" Then
        Workbooks.Open fileName:=filePath, Format:=6, Delimiter:=",", Local:=True
    Else
        Workbooks.Open fileName:=filePath
    End If

    Set wbSource = ActiveWorkbook
    Set wsSource = wbSource.Sheets(1)
    lastRow = wsSource.Cells(wsSource.Rows.Count, 1).End(xlUp).Row
    lastCol = wsSource.Cells(1, wsSource.Columns.Count).End(xlToLeft).Column

    If lastRow < 2 Then
        wbSource.Close SaveChanges:=False
        LoadFileIntoSheet = 0
        Exit Function
    End If

    On Error Resume Next
    Set wsTarget = ThisWorkbook.Sheets(targetSheetName)
    On Error GoTo LoadError

    If wsTarget Is Nothing Then
        Set wsTarget = ThisWorkbook.Sheets.Add
        wsTarget.Name = targetSheetName
    End If

    wsTarget.Cells.ClearContents
    wsTarget.Cells.ClearFormats
    wsSource.Range(wsSource.Cells(1, 1), wsSource.Cells(lastRow, lastCol)).Copy
    wsTarget.Cells(1, 1).PasteSpecial Paste:=xlPasteValues
    wsTarget.Cells(1, 1).PasteSpecial Paste:=xlPasteFormats
    Application.CutCopyMode = False
    wbSource.Close SaveChanges:=False
    wsTarget.Columns.AutoFit

    ' Apply tab colour based on which sheet was loaded
    Select Case targetSheetName
        Case SHEET_CUSTOM:       wsTarget.Tab.Color = TAB_COLOR_CUSTOM
        Case SHEET_VACCINE_DATA: wsTarget.Tab.Color = TAB_COLOR_REVIEW
    End Select

    LoadFileIntoSheet = lastRow - 1
    Exit Function

LoadError:
    If Not wbSource Is Nothing Then
        On Error Resume Next: wbSource.Close SaveChanges:=False
    End If
    LoadFileIntoSheet = 0

End Function


' =====================================================
' SECTION 5 - VACCINE DATA SHEET POST-UPLOAD SETUP
'
' Called automatically after uploading to Vaccine Data.
' Applies a data-validation dropdown on column AD (col 30)
' — the OrderDoctor column — listing all unique non-blank,
' non-excluded doctor values found in that column,
' with "Dr.INHOUSE" always first.
' =====================================================
Private Sub ApplyVaccineDataValidation(ws As Worksheet)

    Dim lastRow As Long: lastRow = FindLastRow(ws, VAC_ORDERDOCTOR)
    If lastRow < 2 Then Exit Sub

    ' Collect unique doctor values from col AD
    Dim dictDocs As Object
    Set dictDocs = CreateObject("Scripting.Dictionary")
    dictDocs.CompareMode = 1

    Dim i As Long
    For i = 2 To lastRow
        Dim dv As String: dv = Trim(CStr(ws.Cells(i, VAC_ORDERDOCTOR).Value))
        If dv <> "" And UCase(dv) <> UCase(VAC_EXCLUDE_DOCTOR) Then
            If Not dictDocs.exists(UCase(dv)) Then
                dictDocs.Add UCase(dv), dv
            End If
        End If
    Next i

    ' Sort A-Z
    Dim docKeys As Variant: docKeys = dictDocs.Keys
    Dim docVals As Variant: docVals = dictDocs.Items
    Dim nDocs   As Long:    nDocs = dictDocs.Count

    If nDocs > 1 Then
        Dim ii As Long, jj As Long, tmpK As Variant, tmpV As Variant
        For ii = 0 To nDocs - 2
            For jj = 0 To nDocs - ii - 2
                If docKeys(jj) > docKeys(jj + 1) Then
                    tmpK = docKeys(jj): docKeys(jj) = docKeys(jj + 1): docKeys(jj + 1) = tmpK
                    tmpV = docVals(jj): docVals(jj) = docVals(jj + 1): docVals(jj + 1) = tmpV
                End If
            Next jj
        Next ii
    End If

    ' Build comma-separated list: Dr.INHOUSE always first
    Dim listStr As String: listStr = VAC_EXCLUDE_DOCTOR
    Dim di As Long
    For di = 0 To nDocs - 1
        Dim candidate As String: candidate = CStr(docVals(di))
        Dim appendStr As String: appendStr = "," & candidate
        If Len(listStr) + Len(appendStr) <= 255 Then
            listStr = listStr & appendStr
        Else
            Exit For
        End If
    Next di

    ' Apply validation to col AD data rows
    With ws.Range(ws.Cells(2, VAC_ORDERDOCTOR), ws.Cells(lastRow, VAC_ORDERDOCTOR)).Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertInformation, _
             Operator:=xlBetween, Formula1:=listStr
        .IgnoreBlank = True
        .InCellDropdown = True
        .ShowInput = False
        .ShowError = False
    End With

End Sub


' =====================================================
' SECTION 6 - RIGHT-CLICK MENU
'
' Builds "OPD Tools" at top (Before:=1) and bottom
' (appended) of the Cell right-click menu. Both entries
' share tag "OPDToolsMenu" so RemoveOPDMenu cleans both
' in one pass.
'
' Called from Workbook_Open AND Workbook_SheetBeforeRightClick
' so the menu is always present even after Excel resets it.
' =====================================================
Sub CreateOPDMenu()

    Call RemoveOPDMenu

    Dim ctxMenu As CommandBar
    Set ctxMenu = Application.CommandBars("Cell")

    Dim btn     As CommandBarButton

    ' --------------------------------------------------
    ' TOP  (Before:=1 pins it at the very top)
    ' --------------------------------------------------
    Dim topMenu As CommandBarPopup
    Set topMenu = ctxMenu.Controls.Add( _
        Type:=msoControlPopup, Before:=1, Temporary:=True)
    topMenu.Caption = "OPD Tools"
    topMenu.tag = "OPDToolsMenu"
    topMenu.BeginGroup = False

    ' Upload Custom — single top-level button, no submenu needed
    Set btn = topMenu.Controls.Add(Type:=msoControlButton, Temporary:=True)
    btn.Caption = "Upload Custom": btn.FaceId = 1037: btn.OnAction = "MenuUploadCustom"

    ' Upload Vaccine — second upload button
    Set btn = topMenu.Controls.Add(Type:=msoControlButton, Temporary:=True)
    btn.Caption = "Upload Vaccine": btn.FaceId = 1037: btn.OnAction = "MenuUploadVaccine"

    ' Action buttons
    Set btn = topMenu.Controls.Add(Type:=msoControlButton, Temporary:=True)
    btn.Caption = "Create Review Sheets": btn.FaceId = 186:  btn.BeginGroup = True: btn.OnAction = "MenuRunReview"

    Set btn = topMenu.Controls.Add(Type:=msoControlButton, Temporary:=True)
    btn.Caption = "Create Final Sheet":   btn.FaceId = 1823: btn.OnAction = "MenuRunFinal"

    Set btn = topMenu.Controls.Add(Type:=msoControlButton, Temporary:=True)
    btn.Caption = "Create Vaccine":       btn.FaceId = 1823: btn.OnAction = "MenuRunVaccine"

    Set btn = topMenu.Controls.Add(Type:=msoControlButton, Temporary:=True)
    btn.Caption = "Create Data Sheet":    btn.FaceId = 1823: btn.OnAction = "MenuRunData"

    ' --------------------------------------------------
    ' BOTTOM  (no Before: = appended at end)
    ' --------------------------------------------------
    Dim botMenu As CommandBarPopup
    Set botMenu = ctxMenu.Controls.Add(Type:=msoControlPopup, Temporary:=True)
    botMenu.Caption = "OPD Tools"
    botMenu.tag = "OPDToolsMenu"
    botMenu.BeginGroup = True

    ' Upload Custom — single top-level button, no submenu needed
    Set btn = botMenu.Controls.Add(Type:=msoControlButton, Temporary:=True)
    btn.Caption = "Upload Custom": btn.FaceId = 1037: btn.OnAction = "MenuUploadCustom"

    ' Upload Vaccine — second upload button
    Set btn = botMenu.Controls.Add(Type:=msoControlButton, Temporary:=True)
    btn.Caption = "Upload Vaccine": btn.FaceId = 1037: btn.OnAction = "MenuUploadVaccine"

    ' Action buttons (duplicate)
    Set btn = botMenu.Controls.Add(Type:=msoControlButton, Temporary:=True)
    btn.Caption = "Create Review Sheets": btn.FaceId = 186:  btn.BeginGroup = True: btn.OnAction = "MenuRunReview"

    Set btn = botMenu.Controls.Add(Type:=msoControlButton, Temporary:=True)
    btn.Caption = "Create Final Sheet":   btn.FaceId = 1823: btn.OnAction = "MenuRunFinal"

    Set btn = botMenu.Controls.Add(Type:=msoControlButton, Temporary:=True)
    btn.Caption = "Create Vaccine":       btn.FaceId = 1823: btn.OnAction = "MenuRunVaccine"

    Set btn = botMenu.Controls.Add(Type:=msoControlButton, Temporary:=True)
    btn.Caption = "Create Data Sheet":    btn.FaceId = 1823: btn.OnAction = "MenuRunData"

End Sub


Sub RemoveOPDMenu()
    Dim ctrl As CommandBarControl
    On Error Resume Next
    For Each ctrl In Application.CommandBars("Cell").Controls
        If ctrl.tag = "OPDToolsMenu" Then ctrl.Delete
    Next ctrl
    On Error GoTo 0
End Sub
