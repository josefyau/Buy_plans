============================================================
'  08_ReleasePO
'  Builds the release list and the final form for distribution.
' ============================================================
Option Explicit

Sub CalculateLineAdjustedCallOffQty()
    Application.CutCopyMode = False
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationAutomatic

    Dim ws As Worksheet
    Set ws = GetSheet(SH_RELEASE_PO)

    ws.Range("A4:O10000").ClearContents

    ws.Range("A4").Formula2 = "=SORT(FILTER(FILTER(Call_Match_PA!$A$4:K$400,ISNUMBER(Call_Match_PA!J$4:J$400)*(Call_Match_PA!J$4:J$400<>0)),{1,1,1,1,1,0,0,0,0,1,1}), {2,3,4}, {1,1,1})"

    Dim lastrowReleasePO As Long
    lastrowReleasePO = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row

    ' Pack-size lookup
    ws.Range("H4").Formula = "=XLOOKUP(D4, pack_size!A:A, pack_size!E:E, ""not found"")"
    ws.Range("H4:H" & lastrowReleasePO).FillDown

    ' Line adjusted call-off qty (round up to pack size for selected PAs)
    ws.Range("I4").Formula = "=IF(AND(OR(A4=1471921,A4=1229302,A4=1221930),G4=""-""),CEILING(F4,H4),F4)"
    ws.Range("I4:I" & lastrowReleasePO).FillDown

    ws.Range("L4").Formula = "=TEXTJOIN(""  ;  "", TRUE, M4:O4)"
    ws.Range("L4:L" & lastrowReleasePO).FillDown

    ws.Range("M4").Formula = "=XLOOKUP(D4, Considerations!A:A, Considerations!D:D, """")"
    ws.Range("M4:M" & lastrowReleasePO).FillDown

    ws.Range("N4").Formula = "=XLOOKUP(C4, Considerations!B:B, Considerations!D:D, """")"
    ws.Range("N4:N" & lastrowReleasePO).FillDown

    ws.Range("O4").Formula = "=IF(SUMPRODUCT(--ISNUMBER(SEARCH(Considerations!C$4:C$200, E4)) * (Considerations!C$4:C$200<>""""))>0, ""limited demand, check with planner"", """")"
    ws.Range("O4:O" & lastrowReleasePO).FillDown

    With ws.Range("A4:O" & lastrowReleasePO)
        .Value = .Value
    End With

    Application.ScreenUpdating = True
End Sub

Sub CopyToFinalForm()
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    Dim wsRelease As Worksheet
    Dim wsFinal As Worksheet
    Set wsRelease = GetSheet(SH_RELEASE_PO)
    Set wsFinal = GetSheet(SH_FINAL_FORM)

    wsFinal.Range("A4:P1000").ClearContents

    Dim lastRowRelease As Long
    lastRowRelease = wsRelease.Cells(wsRelease.Rows.Count, "C").End(xlUp).Row

    wsFinal.Range("B4:B" & lastRowRelease).Value = wsRelease.Range("C4:C" & lastRowRelease).Value
    wsFinal.Range("C4:C" & lastRowRelease).Value = wsRelease.Range("J4:J" & lastRowRelease).Value
    wsFinal.Range("D4:D" & lastRowRelease).Value = wsRelease.Range("B4:B" & lastRowRelease).Value
    wsFinal.Range("E4:E" & lastRowRelease).Value = wsRelease.Range("D4:D" & lastRowRelease).Value
    wsFinal.Range("F4:F" & lastRowRelease).Value = wsRelease.Range("E4:E" & lastRowRelease).Value
    wsFinal.Range("G4:G" & lastRowRelease).Value = wsRelease.Range("I4:I" & lastRowRelease).Value
    wsFinal.Range("I4:I" & lastRowRelease).Value = wsRelease.Range("G4:G" & lastRowRelease).Value

    Dim lastRowFinal As Long
    lastRowFinal = wsFinal.Cells(wsFinal.Rows.Count, "B").End(xlUp).Row

    Application.Calculation = xlCalculationAutomatic

    wsFinal.Range("A4").Formula = "=TODAY()"
    wsFinal.Range("A4:A" & lastRowRelease).FillDown
    wsFinal.Range("A4:A" & lastRowRelease).Value = wsFinal.Range("A4:A" & lastRowRelease).Value

    With wsFinal.Range("A4:I" & lastRowFinal)
        .Sort Key1:=.Columns(4), Order1:=xlAscending, _
              Key2:=.Columns(5), Order2:=xlAscending, _
              Orientation:=xlTopToBottom, Header:=xlNo
    End With

    wsFinal.Cells.FormatConditions.Delete

    With wsFinal.Range("A4:I" & lastRowRelease)
        Dim condFormat As FormatCondition
        Set condFormat = .FormatConditions.Add(Type:=xlExpression, Formula1:="=$D4<>$D5")
        With condFormat.Borders(xlBottom)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .Color = RGB(0, 0, 0)
        End With
    End With

    Application.ScreenUpdating = True
End Sub

Sub FinalCost()
    Dim ws As Worksheet
    Dim lastRow As Long

    Set ws = GetSheet(SH_FINAL_FORM)

    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationAutomatic

    ws.Range("P4:P1000").ClearContents
    ws.Range("P4").Formula = "=IFERROR(XLOOKUP(E4,'[Planning file_PKG.xlsb]Purchase price'!$I:$I,'[Planning file_PKG.xlsb]Purchase price'!$C:$C,""not found"")*G4,"""")"

    lastRow = ws.Cells(ws.Rows.Count, "B").End(xlUp).Row

    If lastRow >= 4 Then
        ws.Range("P4:P" & lastRow).FillDown
    End If

    With ws.Range("P4:P" & lastRow)
        .Value = .Value
    End With

    Application.ScreenUpdating = True
End Sub

Sub FillNextMondayAndWarn()
    Dim wsFinalForm As Worksheet
    Dim lastRowFinalForm As Long
    Dim warningCell As Range

    Application.ScreenUpdating = False
    Application.CutCopyMode = False
    Application.Calculation = xlCalculationAutomatic

    Set wsFinalForm = GetSheet(SH_FINAL_FORM)
    lastRowFinalForm = wsFinalForm.Cells(wsFinalForm.Rows.Count, "E").End(xlUp).Row

    With wsFinalForm
        .Range("H4:H10000").ClearContents
        .Range("H4:H" & lastRowFinalForm).Formula = "=A4+(7-WEEKDAY(A4, 3))"
        .Range("H4:H" & lastRowFinalForm).Calculate
    End With

    wsFinalForm.Range("H4:H" & lastRowFinalForm).Value = wsFinalForm.Range("H4:H" & lastRowFinalForm).Value

    Set warningCell = wsFinalForm.Cells(lastRowFinalForm + 2, "H")
    warningCell.Value = "CHANGE DELIVERY DATE: holidays & other issues"

    Application.ScreenUpdating = True

    MsgBox "CHANGE DELIVERY DATE: holidays & other issues", vbInformation
End Sub