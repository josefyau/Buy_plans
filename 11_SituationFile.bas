============================================================
'  11_SituationFile
'  Appends emailed call-offs to the goods-in-transit file.
' ============================================================
Option Explicit

Sub OpenSituationFileInCallOffer()
    Application.ScreenUpdating = False

    Dim folderPath As String
    folderPath = GetSheet(SH_DIRECTORY).Range("B6").Value
    If Right(folderPath, 1) <> "\" Then folderPath = folderPath & "\"

    Dim fileName As String
    Dim mostRecentFile As String
    Dim mostRecentDate As Date
    mostRecentDate = 0

    fileName = Dir(folderPath & "*.xlsb")
    Do While fileName <> ""
        Dim fileDate As Date
        fileDate = FileDateTime(folderPath & fileName)
        If fileDate > mostRecentDate Then
            mostRecentDate = fileDate
            mostRecentFile = fileName
        End If
        fileName = Dir()
    Loop

    If mostRecentFile <> "" Then
        On Error Resume Next
        Dim wb As Workbook
        Set wb = Workbooks.Open(folderPath & mostRecentFile)
        If Err.Number <> 0 Then
            MsgBox "Situation File in use.", vbExclamation
            Err.Clear
        End If
        On Error GoTo 0
    End If

    If Not wb Is Nothing Then wb.Sheets(SH_SITUATION_LOCAL_PKG).Activate

    Application.ScreenUpdating = True
End Sub

Sub CopyEmailedCallOffToGIT()
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    Dim wsSource As Worksheet
    Set wsSource = GetSheet(SH_EMAIL_TO_SITUATION)

    Dim wsDest As Worksheet
    Dim wb As Workbook
    For Each wb In Application.Workbooks
        If InStr(1, wb.Name, SITUATION_FILE_TOKEN, vbTextCompare) > 0 Then
            Set wsDest = wb.Sheets(SH_SITUATION_LOCAL_PKG)
            Exit For
        End If
    Next wb

    If wsDest Is Nothing Then
        MsgBox "Situation File is not open.", vbExclamation
        Application.ScreenUpdating = True
        Application.Calculation = xlCalculationAutomatic
        Exit Sub
    End If

    Dim LastRowCallOfferToGIT As Long
    LastRowCallOfferToGIT = wsSource.Cells(wsSource.Rows.Count, "B").End(xlUp).Row

    Dim FirstEmptyRowGIT As Long
    FirstEmptyRowGIT = wsDest.Cells(wsDest.Rows.Count, "B").End(xlUp).Row + 1

    wsSource.Range("A4:P" & LastRowCallOfferToGIT).Copy
    wsDest.Range("A" & FirstEmptyRowGIT).PasteSpecial Paste:=xlPasteValues
    Application.CutCopyMode = False

    wsSource.Range("O4:W" & LastRowCallOfferToGIT).Copy
    wsDest.Range("O" & FirstEmptyRowGIT).PasteSpecial Paste:=xlPasteValues
    Application.CutCopyMode = False

    Dim LastRowGITdata As Long
    LastRowGITdata = wsDest.Cells(wsDest.Rows.Count, "B").End(xlUp).Row

    Dim LastRowGITformula As Long
    LastRowGITformula = wsDest.Cells(wsDest.Rows.Count, "K").End(xlUp).Row

    If LastRowGITdata > FirstEmptyRowGIT Then
        wsDest.Range("K" & LastRowGITformula & ":K" & LastRowGITdata).FillDown
        wsDest.Range("L" & LastRowGITformula & ":L" & LastRowGITdata).FillDown
    End If

    wsDest.Activate

    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
End Sub