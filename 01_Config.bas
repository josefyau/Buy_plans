============================================================
'  01_Config
'  Central worksheet references and shared lookup helper.
' ============================================================
Option Explicit

' --- Worksheet references (tab names) ---
Public Const SH_DIRECTORY As String = "directory"
Public Const SH_EXTRACT_PA As String = "Extract_PA"
Public Const SH_RAW_CALL_OFF As String = "Raw_Call_Off"
Public Const SH_CALL_MATCH_PA As String = "Call_Match_PA"
Public Const SH_SORTED_CALL_OFF As String = "Sorted_Call_Off"
Public Const SH_VENDOR_DEMAND_1 As String = "Check_vendor_demand1"
Public Const SH_VENDOR_DEMAND_2 As String = "Check_vendor_demand2"
Public Const SH_VENDOR_DEMAND_3 As String = "Check_vendor_demand3"
Public Const SH_CONSIDERATIONS As String = "Considerations"
Public Const SH_COMBINED_CALL_OFF As String = "Combined_Call_Off"
Public Const SH_RELEASE_PO As String = "Release_PO"
Public Const SH_FINAL_FORM As String = "final_form"
Public Const SH_CALLOFF_SAVINGS As String = "CallOff_Savings"
Public Const SH_SAVINGS_RECORD As String = "Savings_Record"
Public Const SH_SEND_EMAIL As String = "Send_Email"
Public Const SH_VENDOR_INFO As String = "vendor info"
Public Const SH_PACK_SIZE As String = "pack_size"
Public Const SH_EMAIL_TO_SITUATION As String = "Email_to_SituationFile"
Public Const SH_PASTE_PO As String = "PastePO"

' --- External references ---
Public Const PLANNING_WORKBOOK As String = "Planning file_PKG.xlsb"
Public Const SITUATION_FILE_TOKEN As String = "situation file"
Public Const SH_SITUATION_LOCAL_PKG As String = "Local packaging"

' Resolve a worksheet by CodeName first (survives a tab rename),
' then by the visible tab name.
Public Function GetSheet(ByVal sheetRef As String) As Worksheet
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        If StrComp(ws.CodeName, sheetRef, vbTextCompare) = 0 Then
            Set GetSheet = ws
            Exit Function
        End If
    Next ws
    For Each ws In ThisWorkbook.Worksheets
        If StrComp(ws.Name, sheetRef, vbTextCompare) = 0 Then
            Set GetSheet = ws
            Exit Function
        End If
    Next ws
    Err.Raise vbObjectError + 513, "GetSheet", "Worksheet not found: " & sheetRef
End Function