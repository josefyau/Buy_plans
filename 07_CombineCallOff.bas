============================================================
'  07_CombineCallOff
'  Stacks raw and by-vendor call-offs into one list.
' ============================================================
Option Explicit

Sub CombineCallOff()
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationAutomatic

    With GetSheet(SH_COMBINED_CALL_OFF)
        .Range("A4:I1000").ClearContents
        .Range("A4").Formula2 = "=Sort(LET(RawCallOffData, IFERROR(FILTER(FILTER(Raw_Call_Off!$A$4:$L$500, ISNUMBER(Raw_Call_Off!L4:L500)), {1,1,1,1,1,0,0,0,0,0,0,1}), """"), VendorData1, IFERROR(FILTER(FILTER(Check_vendor_demand1!$A$4:$S$300, Check_vendor_demand1!S4:S300), {1,1,1,1,1,0,0,0,0,0,0,0,0,0,0,0,0,0,1}), """"), VendorData2, IFERROR(FILTER(FILTER(Check_vendor_demand2!$A$4:$S$300, Check_vendor_demand2!S4:S300), {1,1,1,1,1,0,0,0,0,0,0,0,0,0,0,0,0,0,1}), """"), VendorData3, IFERROR(FILTER(FILTER(Check_vendor_demand3!$A$4:$S$300, Check_vendor_demand3!S4:S300), {1,1,1,1,1,0,0,0,0,0,0,0,0,0,0,0,0,0,1}), """"), combinedData, VSTACK(RawCallOffData, VendorData1, VendorData2, VendorData3), FILTER(combinedData, INDEX(combinedData, 0, 1) <> """")),{1,3,4},{1,1,1})"
        .Range("A4:F1000").Value = .Range("A4:F1000").Value
        .Range("G4").Formula = "=TEXTJOIN("" ; "", TRUE, H4:I4)"
        .Range("H4").Formula = "=XLOOKUP(D4, Considerations!A:A, Considerations!D:D, """")"
        .Range("I4").Formula = "=IF(SUMPRODUCT(--ISNUMBER(SEARCH(Considerations!C$4:C$500, E4)) * (Considerations!C$4:C$500<>""""))>0, ""limited or seasonal item, check with planner"", """")"

        Dim LastRowCombinedCallOff As Long
        LastRowCombinedCallOff = .Cells(.Rows.Count, "A").End(xlUp).Row
        .Range("G4:I4").AutoFill Destination:=.Range("G4:I" & LastRowCombinedCallOff)
        .Range("G4:I" & LastRowCombinedCallOff).Value = .Range("G4:I" & LastRowCombinedCallOff).Value
    End With

    GetSheet(SH_RELEASE_PO).Range("G4:G10000").ClearContents

    Application.ScreenUpdating = True
End Sub