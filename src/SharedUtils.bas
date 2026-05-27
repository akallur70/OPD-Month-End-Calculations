Attribute VB_Name = "SharedUtils"
Option Explicit

' =====================================================
' SHAREDUTILS.BAS
'
' Shared helper functions used across the project.
' No direct sheet writes here — pure utility functions
' that take data in and return results.
'
' Dependencies: RulesConfig.bas
' =====================================================


' =====================================================
' HELPER: IS EXCLUDED DOCTOR
'
' Returns True if the doctor name is blank or matches
' one of the excluded values defined in RulesConfig.
' Case-insensitive comparison.
' =====================================================
Public Function IsExcludedDoctor(docName As String) As Boolean
    Dim excluded As Variant
    excluded = GetExcludedDoctors()

    Dim trimmed As String: trimmed = Trim(docName)
    If trimmed = "" Then
        IsExcludedDoctor = True
        Exit Function
    End If

    Dim ex As Variant
    For Each ex In excluded
        If UCase(trimmed) = UCase(CStr(ex)) Then
            IsExcludedDoctor = True
            Exit Function
        End If
    Next ex

    IsExcludedDoctor = False
End Function


' =====================================================
' HELPER: BUILD GROUP KEY
'
' Builds a composite key string from selected columns
' of a Variant array row. Used for grouping rows in
' UpdateDueSettlementDoctors.
'
' key = BillNo|UHID|PatientName|Time
' =====================================================
Public Function BuildGroupKey(srcArr As Variant, ByVal rowIdx As Long) As String
    BuildGroupKey = Trim(CStr(srcArr(rowIdx, CST_BILLNO))) & "|" & _
                   Trim(CStr(srcArr(rowIdx, CST_UHID))) & "|" & _
                   Trim(CStr(srcArr(rowIdx, CST_PATIENTNAME))) & "|" & _
                   Trim(CStr(srcArr(rowIdx, CST_TIME)))
End Function


' =====================================================
' HELPER: GET SERVICE NAME
'
' Returns the trimmed ServiceName for a row in the
' Custom sheet array. Avoids repeated Trim/CStr inline.
' =====================================================
Public Function GetServiceName(srcArr As Variant, ByVal rowIdx As Long) As String
    GetServiceName = Trim(CStr(srcArr(rowIdx, CST_SERVICENAME)))
End Function


' =====================================================
' HELPER: GET PERFORMING DOCTOR
'
' Returns the trimmed Performing Doctor for a row
' in the Custom sheet array.
' =====================================================
Public Function GetPerformingDoctor(srcArr As Variant, ByVal rowIdx As Long) As String
    GetPerformingDoctor = Trim(CStr(srcArr(rowIdx, CST_PERFORMINGDOCTOR)))
End Function


' =====================================================
' HELPER: READ SHEET INTO ARRAY
'
' Reads a worksheet's used range into a Variant array
' for fast array-based processing.
' Returns a 1-based 2D array (row, col).
' =====================================================
Public Function ReadSheetToArray(ws As Worksheet, lastRow As Long, lastCol As Long) As Variant
    ReadSheetToArray = ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, lastCol)).Value
End Function


' =====================================================
' HELPER: FIND LAST ROW
'
' Returns the last used row in the given column of ws.
' =====================================================
Public Function FindLastRow(ws As Worksheet, colIndex As Long) As Long
    FindLastRow = ws.Cells(ws.Rows.Count, colIndex).End(xlUp).Row
End Function


' =====================================================
' HELPER: GET CUSTOM DATE RANGE
'
' Reads the BillingDateTime column (SRC_DATETIME = col I)
' from the Custom sheet and returns the earliest and
' latest day numbers as a formatted string "D1-D2".
' Used to name the Weekly and Monthly sheets.
'
' Returns "": empty string if Custom sheet not found
' or has no data rows.
' =====================================================
Public Function GetCustomDateRange() As String

    GetCustomDateRange = ""

    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets(SHEET_CUSTOM)
    On Error GoTo 0
    If ws Is Nothing Then Exit Function

    Dim lastRow As Long: lastRow = FindLastRow(ws, SRC_DATETIME)
    If lastRow < 2 Then Exit Function

    Dim minDay As Long: minDay = 0
    Dim maxDay As Long: maxDay = 0
    Dim i As Long

    For i = 2 To lastRow
        Dim raw As Variant: raw = ws.Cells(i, SRC_DATETIME).Value
        Dim dt  As Date

        If IsDate(raw) Then
            dt = CDate(raw)
        ElseIf IsNumeric(raw) Then
            If CDbl(raw) <= 0 Then GoTo NextDTRow
            dt = CDate(CDbl(raw))
        Else
            GoTo NextDTRow
        End If

        Dim dayNum As Long: dayNum = Day(dt)
        If minDay = 0 Or dayNum < minDay Then minDay = dayNum
        If dayNum > maxDay Then maxDay = dayNum

NextDTRow:
    Next i

    If minDay > 0 Then
        If minDay = maxDay Then
            GetCustomDateRange = CStr(minDay)
        Else
            GetCustomDateRange = CStr(minDay) & "-" & CStr(maxDay)
        End If
    End If

End Function
