============================================================
'  05_ProcessCallOff
'  Builds the raw call-off, matches against PA and sorts it.
' ============================================================
Option Explicit

Sub CheckCallOffPUnits()
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim sheetNames As Variant
    Dim sheetName As Variant
    Dim dataExists As Boolean
    Dim response As VbMsgBoxResult

    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationAutomatic

    sheetNames = Array(SH_VENDOR_DEMAND_1, SH_VENDOR_DEMAND_2, SH_VENDOR_DEMAND_3)
    dataExists = False
    For Each sheetName In sheetNames
        Set ws = GetSheet(CStr(sheetName))
        If Application.WorksheetFunction.CountA(ws.Rows(4)) > 0 Then
            dataExists = True
            Exit For
        End If
    Next sheetName

    If dataExists Then
        response = MsgBox("There's data in the vendor demand sheets. Do you want to clear it?", _
                          vbYesNo + vbExclamation, "Warning")
        If response = vbYes Then
            For Each sheetName In sheetNames
                Set ws = GetSheet(CStr(sheetName))
                ws.Range("A4:Z10000").ClearContents
            Next sheetName
        End If
    End If

    Set ws = GetSheet(SH_RAW_CALL_OFF)
    lastRow = ws.Cells(ws.Rows.Count, "B").End(xlUp).Row

    ' Call-off type
    ws.Range("A4").Formula = "=IF(B4<>"""", ""Raw"", """")"
    ws.Range("A4").AutoFill Destination:=ws.Range("A4:A" & lastRow)

    ' Total demand of this and next month
    ws.Range("I4").Formula = "=SUM(G4:H4)"
    ws.Range("I4").AutoFill Destination:=ws.Range("I4:I" & lastRow)

    ' P units if no call-off is made this week
    ws.Range("K4").Formula = "=F4/I4"
    ws.Range("K4").AutoFill Destination:=ws.Range("K4:K" & lastRow)

    ' Defer unless inventory cover falls below threshold
    ws.Range("L4").Formula = "=IF(K4<0.85,J4, ""Savings"")"
    ws.Range("L4:L" & lastRow).FillDown

    ' Item warning lookup
    ws.Range("N4").Formula = "=IF(B4="""","""",TEXTJOIN(""  ;  "",TRUE,O4:P4))"
    ws.Range("O4").Formula = "=IF(D4="""","""",XLOOKUP(D4,Considerations!A:A,Considerations!D:D,""""))"
    ws.Range("P4").Formula = "=IF(SUMPRODUCT(--ISNUMBER(SEARCH(Considerations!C$4:C$500, E4)) * (Considerations!C$4:C$500<>""""))>0, ""limited or seasonal item, check with planner"", """")"
    ws.Range("N4:P4").AutoFill Destination:=ws.Range("N4:P" & lastRow)

    ws.Range("A4:A" & lastRow).Value = ws.Range("A4:A" & lastRow).Value
    ws.Range("I4:I" & lastRow).Value = ws.Range("I4:I" & lastRow).Value
    ws.Range("K4:K" & lastRow).Value = ws.Range("K4:K" & lastRow).Value
    ws.Range("L4:L" & lastRow).Value = ws.Range("L4:L" & lastRow).Value
    ws.Range("N4:P" & lastRow).Value = ws.Range("N4:P" & lastRow).Value

    Application.ScreenUpdating = True
End Sub

Sub MatchCallOffQtyToPA()
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    Dim ws As Worksheet
    Set ws = GetSheet(SH_CALL_MATCH_PA)

    ws.Range("B:O").ClearContents

    ' PA block
    GetSheet(SH_EXTRACT_PA).Range("G:L").Copy
    ws.Range("B1").PasteSpecial Paste:=xlPasteValues
    Application.CutCopyMode = False

    ' Call-off block
    GetSheet(SH_RAW_CALL_OFF).Range("B:F").Copy
    ws.Range("J1").PasteSpecial Paste:=xlPasteValues
    Application.CutCopyMode = False

    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, "G").End(xlUp).Row

    With ws.Range("H2:H" & lastRow)
        .Formula = "=IF(COUNTIF(L:L,E2),MAX(MIN(SUMIF(L:L,E2,N:N)-SUMIF($E$1:E1,E2,$G$1:G1),G2),0), ""N"")"
        .Value = .Value
    End With

    ws.Activate

    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
End Sub

Sub ToSortedCallOff()
    Dim wsSource As Worksheet
    Dim wsDest As Worksheet
    Dim lastRow As Long

    Set wsSource = GetSheet(SH_CALL_MATCH_PA)
    Set wsDest = GetSheet(SH_SORTED_CALL_OFF)

    Application.ScreenUpdating = False

    wsDest.Range("B:M").ClearContents

    wsSource.Range("C:H").Copy
    wsDest.Range("B1").PasteSpecial Paste:=xlPasteValues
    Application.CutCopyMode = False

    wsDest.AutoFilterMode = False
    lastRow = wsDest.Cells(wsDest.Rows.Count, "B").End(xlUp).Row

    ' Drop deferred ("0") and unmatched ("N") lines
    With wsDest.Range("B1:G" & lastRow)
        .AutoFilter Field:=6, Criteria1:="0", Operator:=xlOr, Criteria2:="N"
        On Error Resume Next
        .Offset(1, 0).SpecialCells(xlCellTypeVisible).EntireRow.Delete
        On Error GoTo 0
    End With

    wsDest.AutoFilterMode = False

    With wsDest.Sort
        .SortFields.Clear
        .SortFields.Add Key:=wsDest.Range("B2"), Order:=xlAscending
        .SortFields.Add Key:=wsDest.Range("C2"), Order:=xlAscending
        .SortFields.Add Key:=wsDest.Range("D2"), Order:=xlAscending
        .SetRange wsDest.Range("B1:G" & wsDest.UsedRange.Rows.Count)
        .Header = xlYes
        .MatchCase = False
        .Orientation = xlTopToBottom
        .Apply
    End With

    wsDest.Range("B1:G1").AutoFilter
    wsDest.Activate

    Application.ScreenUpdating = True
End Sub