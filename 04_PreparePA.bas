============================================================
'  04_PreparePA
'  Cleans, splits, sorts and prices the purchase agreement data.
' ============================================================
Option Explicit

Sub ExtractAndSortPA()
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationAutomatic

    Dim ws As Worksheet
    Set ws = GetSheet(SH_EXTRACT_PA)

    If IsEmpty(ws.Range("G4").Value) Then
        MsgBox "PA already extracted and sorted.", vbInformation
        Application.ScreenUpdating = True
        Exit Sub
    End If

    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, "C").End(xlUp).Row

    ' Extract vendor code and vendor name
    ws.Range("A4:A" & lastRow).Formula = "=LEFT(G4, 7)"
    ws.Range("B4:B" & lastRow).Formula = "=MID(G4, FIND("" - "", G4) + 3, LEN(G4))"
    ws.Range("A4:B" & lastRow).Value = ws.Range("A4:B" & lastRow).Value

    ws.Range("G4:K" & lastRow).ClearContents

    ' Helper key to sort by item and description
    ws.Range("K4:K" & lastRow).Formula = "=C4 & ""|"" & D4"
    ws.Range("K4:K" & lastRow).Value = ws.Range("K4:K" & lastRow).Value

    With ws.Sort
        .SortFields.Clear
        .SortFields.Add Key:=ws.Range("K4:K" & lastRow), Order:=xlAscending, DataOption:=xlSortNormal
        .SetRange ws.Range("A4:K" & lastRow)
        .Header = xlNo
        .MatchCase = False
        .Orientation = xlTopToBottom
        .SortMethod = xlPinYin
        .Apply
    End With

    ws.Range("K4:K" & lastRow).ClearContents

    Application.ScreenUpdating = True
End Sub

Sub SplitVendorInfo()
    Dim ws As Worksheet
    Set ws = GetSheet(SH_EXTRACT_PA)

    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row

    With ws
        .Range("F3:F" & lastRow).Formula = "=LEFT(A3, FIND("" - "", A3) - 1)"
        .Range("G3:G" & lastRow).Formula = "=MID(A3, FIND("" - "", A3) + 3, LEN(A3))"
        .Range("F3:F" & lastRow).Value = .Range("F3:F" & lastRow).Value
        .Range("G3:G" & lastRow).Value = .Range("G3:G" & lastRow).Value
    End With
End Sub

Sub PullPriceInPA()
    Application.ScreenUpdating = False

    Dim ws As Worksheet
    Set ws = GetSheet(SH_EXTRACT_PA)
    ws.Range("G4:I10000").ClearContents

    Dim sourcePath As String
    sourcePath = GetSheet(SH_DIRECTORY).Range("B2").Value

    Dim sourceWorkbook As Workbook, wb As Workbook
    Dim isSourceOpen As Boolean
    isSourceOpen = False
    For Each wb In Application.Workbooks
        If wb.FullName = sourcePath Then
            Set sourceWorkbook = wb
            isSourceOpen = True
            Exit For
        End If
    Next wb
    If Not isSourceOpen Then Set sourceWorkbook = Workbooks.Open(sourcePath)

    ws.Range("G4").FormulaArray = _
        "=INDEX('[Planning file_PKG.xlsb]Purchase price'!$E$9:$E$5000,MATCH(1,('[Planning file_PKG.xlsb]Purchase price'!$G$9:$G$5000=A4)*('[Planning file_PKG.xlsb]Purchase price'!$I$9:$I$5000=D4),0))"
    ws.Range("H4").FormulaArray = _
        "=INDEX('[Planning file_PKG.xlsb]Purchase price'!$B$9:$B$5000,MATCH(1,('[Planning file_PKG.xlsb]Purchase price'!$G$9:$G$5000=A4)*('[Planning file_PKG.xlsb]Purchase price'!$I$9:$I$5000=D4),0))"
    ws.Range("I4").FormulaArray = _
        "=INDEX('[Planning file_PKG.xlsb]Purchase price'!$C$9:$C$5000,MATCH(1,('[Planning file_PKG.xlsb]Purchase price'!$G$9:$G$5000=A4)*('[Planning file_PKG.xlsb]Purchase price'!$I$9:$I$5000=D4),0))"

    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, "C").End(xlUp).Row

    ws.Range("G4:G" & lastRow).FillDown
    ws.Range("H4:H" & lastRow).FillDown
    ws.Range("I4:I" & lastRow).FillDown
    ws.Range("G4:I" & lastRow).Value = ws.Range("G4:I" & lastRow).Value

    ws.Activate
    Application.ScreenUpdating = True
End Sub