============================================================
'  03_ImportSourceData
'  Imports purchase agreements (ERP export) and the raw call-off.
' ============================================================
Option Explicit

Sub GetPA()
    Application.ScreenUpdating = False

    Dim sourceFilePath As String
    sourceFilePath = GetSheet(SH_DIRECTORY).Range("B1").Value

    If Dir(sourceFilePath) = "" Then
        MsgBox "File not found.", vbExclamation
        Application.ScreenUpdating = True
        Exit Sub
    End If

    Dim sourceWorkbook As Workbook
    Set sourceWorkbook = Workbooks.Open(sourceFilePath)
    Dim sourceSheet As Worksheet
    Set sourceSheet = sourceWorkbook.Sheets(1)

    Dim destinationSheet As Worksheet
    Set destinationSheet = GetSheet(SH_EXTRACT_PA)

    destinationSheet.Range("A4:AK" & destinationSheet.Rows.Count).ClearContents
    destinationSheet.AutoFilterMode = False
    destinationSheet.Rows(3).AutoFilter

    sourceSheet.AutoFilterMode = False
    sourceSheet.Rows(1).AutoFilter

    ' Remove lines with zero or blank remaining quantity (column AB)
    sourceSheet.Range("A1:AK1").AutoFilter Field:=28, Criteria1:="0", Operator:=xlOr, Criteria2:="="
    On Error Resume Next
    sourceSheet.Range("A2:AK" & sourceSheet.Rows.Count).SpecialCells(xlCellTypeVisible).EntireRow.Delete
    On Error GoTo 0

    sourceSheet.AutoFilterMode = False
    sourceSheet.Rows(1).AutoFilter

    ' Remove lines with negative remaining quantity (column AB)
    sourceSheet.Range("A1:AK1").AutoFilter Field:=28, Criteria1:="<0", Operator:=xlOr
    On Error Resume Next
    sourceSheet.Range("A2:AK" & sourceSheet.Rows.Count).SpecialCells(xlCellTypeVisible).EntireRow.Delete
    On Error GoTo 0

    sourceSheet.AutoFilterMode = False
    sourceSheet.Rows(1).AutoFilter

    sourceSheet.Range("B:B, D:T, W:AA, AC:AK").Delete Shift:=xlToLeft

    ' PA, item code, item description, remaining qty
    sourceSheet.Range("B2:E10000").Copy
    destinationSheet.Range("C4").PasteSpecial Paste:=xlPasteValues
    Application.CutCopyMode = False

    ' Composite vendor code and vendor name
    sourceSheet.Range("A2:A10000").Copy
    destinationSheet.Range("G4").PasteSpecial Paste:=xlPasteValues
    Application.CutCopyMode = False

    sourceWorkbook.Close SaveChanges:=False

    Application.ScreenUpdating = True
End Sub

Sub GetRawCallOff()
    Dim sourceFilePath As String
    Dim sourceWorkbook As Workbook
    Dim sourceSheet As Worksheet
    Dim destSheet As Worksheet

    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Application.CutCopyMode = False

    sourceFilePath = GetSheet(SH_DIRECTORY).Range("B2").Value
    Set sourceWorkbook = Workbooks.Open(sourceFilePath, ReadOnly:=True)
    Set sourceSheet = sourceWorkbook.Sheets("PKG (CALL OFF)")

    With sourceSheet
        .AutoFilterMode = False
        .Rows(6).AutoFilter
        .AutoFilter.Range.AutoFilter Field:=45, Criteria1:="<>0", Operator:=xlAnd, Criteria2:="<>"
    End With

    Set destSheet = GetSheet(SH_RAW_CALL_OFF)
    destSheet.Range("A4:M10000").ClearContents

    With sourceSheet
        .Columns("C:D").Hidden = False
        .Columns("I:J").Hidden = False
        .Columns("AG:AG").Hidden = False
        .Columns("AO:AO").Hidden = False
        .Columns("AQ:AQ").Hidden = False
        .Columns("BB:BB").Hidden = False
        .Columns("AT:AT").Hidden = False
    End With

    ' Vendor code, vendor name, item, item description, SOH+GIT,
    ' current month demand, next month demand
    Union(sourceSheet.Range("C7:D" & sourceSheet.Rows.Count), _
          sourceSheet.Range("I7:J" & sourceSheet.Rows.Count), _
          sourceSheet.Range("AO7:AO" & sourceSheet.Rows.Count), _
          sourceSheet.Range("AQ7:AQ" & sourceSheet.Rows.Count), _
          sourceSheet.Range("BB7:BB" & sourceSheet.Rows.Count)).SpecialCells(xlCellTypeVisible).Copy
    destSheet.Range("B4").PasteSpecial Paste:=xlPasteValues
    Application.CutCopyMode = False

    ' Adjusted qty
    sourceSheet.Range("AT7:AT" & sourceSheet.Rows.Count).SpecialCells(xlCellTypeVisible).Copy
    destSheet.Range("J4").PasteSpecial Paste:=xlPasteValues
    Application.CutCopyMode = False

    With destSheet.Sort
        .SortFields.Clear
        .SortFields.Add Key:=destSheet.Range("C4:C10000"), Order:=xlAscending
        .SortFields.Add Key:=destSheet.Range("D4:D10000"), Order:=xlAscending
        .SetRange destSheet.Range("A4:M10000")
        .Header = xlNo
        .Apply
    End With

    destSheet.Activate

    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
End Sub