============================================================
'  06_VendorDemand
'  Pulls a single vendor's multi-month demand for review.
'  One worker handles all three vendor slots.
' ============================================================
Option Explicit

Private Sub ImportVendorDemand(ByVal destRef As String, ByVal vendorLabel As String)
    Dim srcWorkbook As Workbook
    Dim srcSheet As Worksheet
    Dim destSheet As Worksheet
    Dim filePath As String
    Dim lastRowSrc As Long, lastRowDest As Long
    Dim vendorCell As Range

    Set destSheet = GetSheet(destRef)
    filePath = GetSheet(SH_DIRECTORY).Range("B2").Value

    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    On Error Resume Next
    Set srcWorkbook = Workbooks(PLANNING_WORKBOOK)
    On Error GoTo 0
    If srcWorkbook Is Nothing Then Set srcWorkbook = Workbooks.Open(filePath)

    Set srcSheet = srcWorkbook.Sheets("PKG (CALL OFF)")
    lastRowSrc = srcSheet.Cells(srcSheet.Rows.Count, "D").End(xlUp).Row

    srcSheet.AutoFilterMode = False
    srcSheet.Rows(6).AutoFilter

    Set vendorCell = srcSheet.Range("D7:D" & lastRowSrc).Find( _
        What:=destSheet.Range("B1").Value, LookIn:=xlValues, LookAt:=xlWhole)

    If vendorCell Is Nothing Then
        MsgBox "Vendor not found!", vbExclamation
        GoTo CleanExit
    End If

    On Error Resume Next
    With srcSheet
        .Columns("C:D").Hidden = False
        .Columns("I:J").Hidden = False
        .Columns("O:O").Hidden = False
        .Columns("AG:AG").Hidden = False
        .Columns("AO:AO").Hidden = False
        .Columns("AQ:AQ").Hidden = False
        .Columns("AT:AT").Hidden = False
        .Columns("BB:BB").Hidden = False
        .Columns("BO:BO").Hidden = False
        .Columns("CB:CB").Hidden = False
        .Columns("CO:CO").Hidden = False
    End With
    On Error GoTo 0

    With srcSheet
        .AutoFilterMode = False
        .Rows(6).AutoFilter
        .AutoFilter.Range.AutoFilter Field:=3, Criteria1:=destSheet.Range("B1").Value
    End With

    Union(srcSheet.Range("C7:D" & lastRowSrc), _
          srcSheet.Range("I7:J" & lastRowSrc), _
          srcSheet.Range("O7:O" & lastRowSrc), _
          srcSheet.Range("AG7:AG" & lastRowSrc), _
          srcSheet.Range("AO7:AO" & lastRowSrc), _
          srcSheet.Range("AQ7:AQ" & lastRowSrc), _
          srcSheet.Range("BB7:BB" & lastRowSrc), _
          srcSheet.Range("BO7:BO" & lastRowSrc), _
          srcSheet.Range("CB7:CB" & lastRowSrc), _
          srcSheet.Range("CO7:CO" & lastRowSrc)).SpecialCells(xlCellTypeVisible).Copy
    destSheet.Range("B4").PasteSpecial Paste:=xlPasteValues
    Application.CutCopyMode = False

    srcSheet.Range("AT7:AT" & lastRowSrc).SpecialCells(xlCellTypeVisible).Copy
    destSheet.Range("O4").PasteSpecial Paste:=xlPasteValues
    Application.CutCopyMode = False

    lastRowDest = destSheet.Cells(destSheet.Rows.Count, "D").End(xlUp).Row
    Application.Calculation = xlCalculationAutomatic

    destSheet.Range("A4").Formula = "=IF(B4<>"""", """ & vendorLabel & """, """")"
    destSheet.Range("A4:A" & lastRowDest).FillDown

    destSheet.Range("N4").Formula = "=SUM(I4,J4)"
    destSheet.Range("N4:N" & lastRowDest).FillDown

    destSheet.Range("P4").Formula = "=IF(O4=0, F4, O4)"
    destSheet.Range("P4:P" & lastRowDest).FillDown

    destSheet.Range("Q4").Formula = "=H4/SUM(I4:J4)"
    destSheet.Range("Q4:Q" & lastRowDest).FillDown

    destSheet.Range("R4").Formula = "=SUM(H4,P4)/SUM(I4:J4)"
    destSheet.Range("R4:R" & lastRowDest).FillDown

    destSheet.Range("T4").Formula = "=XLOOKUP(D4,'[Planning file_PKG.xlsb]Purchase price'!$I:$I, '[Planning file_PKG.xlsb]Purchase price'!$B:$B, ""not found"")"
    destSheet.Range("T4:T" & lastRowDest).FillDown

    destSheet.Range("U4").Formula = "=XLOOKUP(D4,'[Planning file_PKG.xlsb]Purchase price'!$I:$I, '[Planning file_PKG.xlsb]Purchase price'!$E:$E, ""not found"")"
    destSheet.Range("U4:U" & lastRowDest).FillDown

    destSheet.Range("V4").Formula = "=IFERROR(T4*P4, """")"
    destSheet.Range("V4:V" & lastRowDest).FillDown

    destSheet.Range("W4").Formula = "=IF(B4="""","""",TEXTJOIN(""  ;  "",TRUE,X4:Y4))"
    destSheet.Range("W4:W" & lastRowDest).FillDown

    destSheet.Range("X4").Formula = "=IF(D4="""","""",XLOOKUP(D4,Considerations!A:A,Considerations!D:D,""""))"
    destSheet.Range("X4:X" & lastRowDest).FillDown

    destSheet.Range("Y4").Formula = "=IF(SUMPRODUCT(--ISNUMBER(SEARCH(Considerations!C$4:C$500, E4)) * (Considerations!C$4:C$500<>""""))>0, ""limited or seasonal item, check with planner"", """")"
    destSheet.Range("Y4:Y" & lastRowDest).FillDown

    destSheet.Range("A4:A" & lastRowDest).Value = destSheet.Range("A4:A" & lastRowDest).Value
    destSheet.Range("N4:N" & lastRowDest).Value = destSheet.Range("N4:N" & lastRowDest).Value
    destSheet.Range("P4:P" & lastRowDest).Value = destSheet.Range("P4:P" & lastRowDest).Value
    destSheet.Range("Q4:Q" & lastRowDest).Value = destSheet.Range("Q4:Q" & lastRowDest).Value
    destSheet.Range("T4:T" & lastRowDest).Value = destSheet.Range("T4:T" & lastRowDest).Value
    destSheet.Range("U4:U" & lastRowDest).Value = destSheet.Range("U4:U" & lastRowDest).Value
    destSheet.Range("W4:W" & lastRowDest).Value = destSheet.Range("W4:W" & lastRowDest).Value
    destSheet.Range("X4:X" & lastRowDest).Value = destSheet.Range("X4:X" & lastRowDest).Value
    destSheet.Range("Y4:Y" & lastRowDest).Value = destSheet.Range("Y4:Y" & lastRowDest).Value

    Application.Goto destSheet.Range("P4")

CleanExit:
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
End Sub

Sub GetVendor4MonthsDemand1()
    ImportVendorDemand SH_VENDOR_DEMAND_1, "Vendor1"
End Sub

Sub GetVendor4MonthsDemand2()
    ImportVendorDemand SH_VENDOR_DEMAND_2, "Vendor2"
End Sub

Sub GetVendor4MonthsDemand3()
    ImportVendorDemand SH_VENDOR_DEMAND_3, "Vendor3"
End Sub