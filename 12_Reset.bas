============================================================
'  12_Reset
'  Clears the working sheets between runs.
' ============================================================
Option Explicit

Sub CLEARRawcallOff()
    Application.ScreenUpdating = False

    With GetSheet(SH_RAW_CALL_OFF)
        .AutoFilterMode = False
        .Range("A4:P10000").ClearContents
        .Rows(3).AutoFilter
    End With

    Application.CutCopyMode = False
    Application.ScreenUpdating = True
End Sub

Private Sub ClearVendorDemand(ByVal destRef As String)
    Dim ws As Worksheet
    Set ws = GetSheet(destRef)

    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    ws.AutoFilterMode = False
    ws.Rows.Hidden = False
    ws.Range("B1").ClearContents
    ws.Range("A4:Y500").ClearContents
    ws.Rows(3).AutoFilter

    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
End Sub

Sub CLEARCheckVendorDemand1()
    ClearVendorDemand SH_VENDOR_DEMAND_1
End Sub

Sub CLEARCheckVendorDemand2()
    ClearVendorDemand SH_VENDOR_DEMAND_2
End Sub

Sub CLEARCheckVendorDemand3()
    ClearVendorDemand SH_VENDOR_DEMAND_3
End Sub