' ============================================================
'  10_Email
'  Renders the call-off table to HTML and drafts the email.
' ============================================================
Option Explicit

Function ConvertRangeToHTML(rng As Range) As String
    Dim htmlBody As String
    Dim cell As Range
    Dim rw As Range
    Dim rowIndex As Integer

    htmlBody = "<table border='1' style='border-collapse: collapse; border-spacing: 0; font-family: Segoe UI Light; font-size: 15px; border: 1px solid rgb(100, 100, 100);'>"

    htmlBody = htmlBody & "<tr style='background-color: rgb(217, 217, 217);'>"
    For Each cell In rng.Rows(1).Cells
        htmlBody = htmlBody & "<th style='padding: 8px 10px; border: 1px solid rgb(100, 100, 100); font-weight: bold;'>" & cell.Value & "</th>"
    Next cell
    htmlBody = htmlBody & "</tr>"

    rowIndex = 0
    For Each rw In rng.Offset(1, 0).Resize(rng.Rows.Count - 1).Rows
        rowIndex = rowIndex + 1
        If rowIndex Mod 2 = 1 Then
            htmlBody = htmlBody & "<tr>"
        Else
            htmlBody = htmlBody & "<tr style='background-color: rgb(242, 242, 242);'>"
        End If
        For Each cell In rw.Cells
            htmlBody = htmlBody & "<td style='padding: 8px 10px; border: 1px solid rgb(100, 100, 100);'>" & cell.Text & "</td>"
        Next cell
        htmlBody = htmlBody & "</tr>"
    Next rw
    htmlBody = htmlBody & "</table>"

    ConvertRangeToHTML = htmlBody
End Function

Sub SendCallOffEmail()
    Dim outlookApp As Object, mail As Object
    Dim toAddress As String, ccAddress As String, subjectText As String
    Dim bodyText As String, htmlTable As String, finalHTML As String
    Dim lastRow As Long, tableRange As Range
    Dim ws As Worksheet

    Set outlookApp = CreateObject("Outlook.Application")
    Set mail = outlookApp.CreateItem(0)

    Set ws = GetSheet(SH_SEND_EMAIL)
    With ws
        toAddress = .Range("A2").Value
        ccAddress = .Range("A3").Value
        subjectText = .Range("A4").Value
        bodyText = "<p style='font-family: Segoe UI Light;'>" & .Range("A6").Value & "</p>" & _
                   "<p style='font-family: Segoe UI Light;'>" & .Range("A7").Value & "</p>"

        lastRow = .Cells(.Rows.Count, "B").End(xlUp).Row
        Set tableRange = .Range("A8:I" & lastRow)
        htmlTable = ConvertRangeToHTML(tableRange)
    End With

    finalHTML = bodyText & "<br/>" & htmlTable

    With mail
        .To = toAddress
        .CC = ccAddress
        .Subject = subjectText
        .HTMLBody = finalHTML
        .Display
    End With

    Set mail = Nothing
    Set outlookApp = Nothing
End Sub

Sub GotoSendEmail()
    Dim wsPaste As Worksheet, wsFinal As Worksheet, wsEmail As Worksheet
    Set wsPaste = GetSheet(SH_PASTE_PO)
    Set wsFinal = GetSheet(SH_FINAL_FORM)
    Set wsEmail = GetSheet(SH_SEND_EMAIL)

    wsFinal.Range("A2:H500").ClearContents

    wsPaste.Range("A2", wsPaste.Range("A2").End(xlDown).End(xlToRight)).Copy
    wsFinal.Range("A2").PasteSpecial Paste:=xlPasteValues
    Application.CutCopyMode = False

    wsFinal.Range("D2").Copy
    wsEmail.Range("B1").PasteSpecial Paste:=xlPasteValues
    Application.CutCopyMode = False

    wsEmail.Activate
End Sub