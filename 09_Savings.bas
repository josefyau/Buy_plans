============================================================
'  09_Savings
'  Assembles the savings sheet and computes deferred-call savings.
' ============================================================
Option Explicit

Sub CalculateRawCallOffTriggeredLineAmount()
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationAutomatic

    Dim ws As Worksheet
    Dim lastRowRawCallOff As Long

    Set ws = GetSheet(SH_RAW_CALL_OFF)
    lastRowRawCallOff = ws.Cells(ws.Rows.Count, "B").End(xlUp).Row

    ws.Range("Q4:Q10000").ClearContents
    ws.Range("Q4").Formula = "=IFERROR(XLOOKUP(D4,'[Planning file_PKG.xlsb]Purchase price'!$I:$I, '[Planning file_PKG.xlsb]Purchase price'!$C:$C, ""not found"")*J4, ""not found"")"
    ws.Range("Q4").AutoFill Destination:=ws.Range("Q4:Q" & lastRowRawCallOff)
    ws.Range("Q4:Q" & lastRowRawCallOff).Value = ws.Range("Q4:Q" & lastRowRawCallOff).Value

    GetSheet(SH_CALLOFF_SAVINGS).Activate

    Application.ScreenUpdating = True
End Sub

Sub GetBatchSavings()
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationAutomatic

    Dim wsRawCallOffSource As Worksheet
    Dim wsCallOffBatchSavingsDest As Worksheet
    Dim wsCheckVendorDemand1 As Worksheet
    Dim wsCheckVendorDemand2 As Worksheet
    Dim wsCheckVendorDemand3 As Worksheet

    Set wsRawCallOffSource = GetSheet(SH_RAW_CALL_OFF)
    Set wsCallOffBatchSavingsDest = GetSheet(SH_CALLOFF_SAVINGS)
    Set wsCheckVendorDemand1 = GetSheet(SH_VENDOR_DEMAND_1)
    Set wsCheckVendorDemand2 = GetSheet(SH_VENDOR_DEMAND_2)
    Set wsCheckVendorDemand3 = GetSheet(SH_VENDOR_DEMAND_3)

    With wsCallOffBatchSavingsDest
        .Cells.EntireRow.Hidden = False
        .Cells.EntireColumn.Hidden = False
        .AutoFilterMode = False
        .Range("A4:T10000").ClearContents
    End With

    Dim lastrowRawCallOffBatch As Long
    lastrowRawCallOffBatch = wsRawCallOffSource.Cells(wsRawCallOffSource.Rows.Count, "B").End(xlUp).Row

    wsRawCallOffSource.Range("A4:L" & lastrowRawCallOffBatch).Copy
    wsCallOffBatchSavingsDest.Range("A4").PasteSpecial Paste:=xlPasteValues
    Application.CutCopyMode = False

    Dim dataAdded As Boolean
    dataAdded = False
    dataAdded = ProcessVendorDemand(wsCheckVendorDemand1, wsCallOffBatchSavingsDest) Or dataAdded
    dataAdded = ProcessVendorDemand(wsCheckVendorDemand2, wsCallOffBatchSavingsDest) Or dataAdded
    dataAdded = ProcessVendorDemand(wsCheckVendorDemand3, wsCallOffBatchSavingsDest) Or dataAdded

    If dataAdded Then
        Dim lastrowCallOffSavingsPasteFinal As Long
        lastrowCallOffSavingsPasteFinal = wsCallOffBatchSavingsDest.Cells(wsCallOffBatchSavingsDest.Rows.Count, "B").End(xlUp).Row
        Dim lastrowCallOffSavingsPasteRaw As Long
        lastrowCallOffSavingsPasteRaw = wsCallOffBatchSavingsDest.Cells(wsCallOffBatchSavingsDest.Rows.Count, "J").End(xlUp).Row
        wsCallOffBatchSavingsDest.Range("J" & lastrowCallOffSavingsPasteRaw + 1 & ":J" & lastrowCallOffSavingsPasteFinal).Value = 0
        wsCallOffBatchSavingsDest.Range("I" & lastrowCallOffSavingsPasteRaw + 1 & ":I" & lastrowCallOffSavingsPasteFinal).Value = "-"
        wsCallOffBatchSavingsDest.Range("K" & lastrowCallOffSavingsPasteRaw + 1 & ":K" & lastrowCallOffSavingsPasteFinal).Value = "-"
    End If

    Application.ScreenUpdating = True
End Sub

Private Function ProcessVendorDemand(wsCheckVendorDemand As Worksheet, _
                                     wsCallOffBatchSavingsDest As Worksheet) As Boolean
    If Application.WorksheetFunction.CountA(wsCheckVendorDemand.Rows(4)) > 0 Then
        Dim lastrowCheckVendordemand As Long
        lastrowCheckVendordemand = wsCheckVendorDemand.Cells(wsCheckVendorDemand.Rows.Count, "B").End(xlUp).Row
        Dim lastrowCallOffSavingsPasteRaw As Long
        lastrowCallOffSavingsPasteRaw = wsCallOffBatchSavingsDest.Cells(wsCallOffBatchSavingsDest.Rows.Count, "B").End(xlUp).Row

        ' Vendor and item information
        wsCheckVendorDemand.Range("A4:E" & lastrowCheckVendordemand).Copy
        wsCallOffBatchSavingsDest.Cells(lastrowCallOffSavingsPasteRaw + 1, 1).PasteSpecial Paste:=xlPasteValues
        Application.CutCopyMode = False

        ' Stock level
        wsCheckVendorDemand.Range("H4:J" & lastrowCheckVendordemand).Copy
        wsCallOffBatchSavingsDest.Cells(lastrowCallOffSavingsPasteRaw + 1, 6).PasteSpecial Paste:=xlPasteValues
        Application.CutCopyMode = False

        ' Decision quantity
        wsCheckVendorDemand.Range("S4:S" & lastrowCheckVendordemand).Copy
        wsCallOffBatchSavingsDest.Cells(lastrowCallOffSavingsPasteRaw + 1, 12).PasteSpecial Paste:=xlPasteValues
        Application.CutCopyMode = False

        ProcessVendorDemand = True
    Else
        ProcessVendorDemand = False
    End If
End Function

Sub CalculateSavings()
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationAutomatic

    Dim wsCallOffBatchSavingsDest As Worksheet
    Dim wsDirectory As Worksheet
    Dim planningFilePath As String
    Dim wbPlanning As Workbook

    Set wsCallOffBatchSavingsDest = GetSheet(SH_CALLOFF_SAVINGS)
    Set wsDirectory = GetSheet(SH_DIRECTORY)

    On Error Resume Next
    Set wbPlanning = Workbooks(PLANNING_WORKBOOK)
    On Error GoTo 0

    If wbPlanning Is Nothing Then
        planningFilePath = wsDirectory.Range("B2").Value
        On Error Resume Next
        Set wbPlanning = Workbooks.Open(planningFilePath)
        On Error GoTo 0
        If wbPlanning Is Nothing Then
            MsgBox "Can't find Planning file to look up prices. Check the directory sheet.", vbExclamation
            Application.ScreenUpdating = True
            Exit Sub
        End If
    End If

    Dim lastrowCallOffBatchSavings As Long
    lastrowCallOffBatchSavings = wsCallOffBatchSavingsDest.Cells(wsCallOffBatchSavingsDest.Rows.Count, "B").End(xlUp).Row

    With wsCallOffBatchSavingsDest
        .Range("M4:M" & lastrowCallOffBatchSavings).Formula = "=TODAY()"
        .Range("N4:N" & lastrowCallOffBatchSavings).Formula = _
            "=IFERROR(IF(A4=""Raw"", XLOOKUP(D4,'[Planning file_PKG.xlsb]Purchase price'!$I:$I,'[Planning file_PKG.xlsb]Purchase price'!$C:$C,0)*J4, XLOOKUP(D4,'[Planning file_PKG.xlsb]Purchase price'!$I:$I,'[Planning file_PKG.xlsb]Purchase price'!$C:$C,0)*L4), ""ERROR"")"
        .Range("O4:O" & lastrowCallOffBatchSavings).Formula = "=IF(J4=0, 0, SUMIFS($N$4:$N$500, $A$4:$A$500, ""Raw""))"
        .Range("P4:P" & lastrowCallOffBatchSavings).Formula = "=IF(J4=0, 0, SUMIFS($N$4:$N$500, $L$4:$L$500, ""Savings""))"
        .Range("Q4:Q" & lastrowCallOffBatchSavings).Formula = "=IFERROR(IF(J4=0, 0, P4/O4), ""ERROR"")"
    End With

    With wsCallOffBatchSavingsDest
        .Range("M4:Q" & lastrowCallOffBatchSavings).Value = .Range("M4:Q" & lastrowCallOffBatchSavings).Value
    End With

    Dim rng As Range, cell As Range
    Set rng = wsCallOffBatchSavingsDest.Range("N4:Q" & lastrowCallOffBatchSavings)
    For Each cell In rng
        If Not IsNumeric(cell.Value) Then
            MsgBox "Error in price calculations. Check!", vbExclamation
            Exit For
        End If
    Next cell

    wsCallOffBatchSavingsDest.Range("A3:Q3").AutoFilter
    wsCallOffBatchSavingsDest.Activate

    Application.ScreenUpdating = True
End Sub

Sub TotalSavings()
    Dim ws As Worksheet
    Dim lastrowCallOffBatchSavings As Long
    Dim errorFound As Boolean
    Dim cell As Range

    Set ws = GetSheet(SH_CALLOFF_SAVINGS)

    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationAutomatic

    ws.Range("M4:S500").ClearContents

    ws.Range("M4").Formula2 = "=XLOOKUP(D4,'[Planning file_PKG.xlsb]Purchase price'!$I:$I, '[Planning file_PKG.xlsb]Purchase price'!$C:$C, ""not found"") * J4"
    ws.Range("N4").Formula2 = "=TODAY()"

    lastrowCallOffBatchSavings = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row

    If lastrowCallOffBatchSavings >= 4 Then
        ws.Range("M4:M" & lastrowCallOffBatchSavings).FillDown
        ws.Range("N4:N" & lastrowCallOffBatchSavings).FillDown
    End If

    With ws.Range("M4:M" & lastrowCallOffBatchSavings)
        .Value = .Value
    End With

    ws.Range("O4:O" & lastrowCallOffBatchSavings).Formula = "=SUM(Raw_Call_Off!$Q$4:$Q$500)"
    ws.Range("P4:P" & lastrowCallOffBatchSavings).Formula = "=SUM($M$4:$M$500)"
    ws.Range("Q4:Q" & lastrowCallOffBatchSavings).Formula = "=IFERROR(P4/O4, ""ERROR"")"

    With ws.Range("O4:Q" & lastrowCallOffBatchSavings)
        .Value = .Value
    End With

    errorFound = False
    For Each cell In ws.Range("Q4:Q" & lastrowCallOffBatchSavings)
        If cell.Value = "ERROR" Then
            errorFound = True
            Exit For
        End If
    Next cell

    If errorFound Then
        MsgBox "Error in savings calculation! Check!", vbExclamation
    End If

    Application.ScreenUpdating = True
End Sub

Sub CopyWeeklyCallOffSavingsToMaster()
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    Dim wsWklyCallOffSavings As Worksheet
    Set wsWklyCallOffSavings = GetSheet(SH_CALLOFF_SAVINGS)

    Dim wsMsterCallOffSavingsRec As Worksheet
    Set wsMsterCallOffSavingsRec = GetSheet(SH_SAVINGS_RECORD)

    Dim lastrowWklyCallOffSavings As Long
    lastrowWklyCallOffSavings = wsWklyCallOffSavings.Cells(wsWklyCallOffSavings.Rows.Count, "B").End(xlUp).Row

    Dim firstrowMsterCallOffSavingsRec As Long
    firstrowMsterCallOffSavingsRec = wsMsterCallOffSavingsRec.Cells(wsMsterCallOffSavingsRec.Rows.Count, "B").End(xlUp).Row + 1

    wsWklyCallOffSavings.Range("A4:Q" & lastrowWklyCallOffSavings).Copy
    wsMsterCallOffSavingsRec.Range("A" & firstrowMsterCallOffSavingsRec).PasteSpecial Paste:=xlPasteValues
    Application.CutCopyMode = False

    GetSheet(SH_EXTRACT_PA).Activate

    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
End Sub