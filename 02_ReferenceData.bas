============================================================
'  02_ReferenceData
'  Pulls vendor, considerations and pack-size lookups in.
' ============================================================
Option Explicit

Sub GetVendorInfoToCallOffer()
    Application.ScreenUpdating = False

    GetSheet(SH_VENDOR_INFO).Range("A3:U1000").ClearContents

    Dim wbPath As String, wb As Workbook
    wbPath = GetSheet(SH_DIRECTORY).Range("B4").Value
    Set wb = Workbooks.Open(wbPath)

    wb.Sheets("vendor contact").Range("C1:U1000").Copy
    GetSheet(SH_VENDOR_INFO).Range("A3").PasteSpecial Paste:=xlPasteValues

    Application.CutCopyMode = False
    wb.Close SaveChanges:=False

    Application.ScreenUpdating = True
End Sub

Sub GetConsiderationsToCallOffer()
    Application.ScreenUpdating = False

    GetSheet(SH_CONSIDERATIONS).Range("A3:U1000").ClearContents

    Dim wbPath As String, wb As Workbook
    wbPath = GetSheet(SH_DIRECTORY).Range("B5").Value
    Set wb = Workbooks.Open(wbPath)

    wb.Sheets("Sheet1").Range("A1:U1000").Copy
    GetSheet(SH_CONSIDERATIONS).Range("A3").PasteSpecial Paste:=xlPasteValues

    Application.CutCopyMode = False
    wb.Close SaveChanges:=False

    Application.ScreenUpdating = True
End Sub

Sub GetPackSizeToCallOffer()
    Application.ScreenUpdating = False

    GetSheet(SH_PACK_SIZE).Range("A3:F10000").ClearContents

    Dim wbPath As String, wb As Workbook
    wbPath = GetSheet(SH_DIRECTORY).Range("B2").Value
    Set wb = Workbooks.Open(wbPath)

    wb.Sheets("PKG Master").Range("A1:F1000").Copy
    GetSheet(SH_PACK_SIZE).Range("A3").PasteSpecial Paste:=xlPasteValues

    Application.CutCopyMode = False

    Application.ScreenUpdating = True
End Sub

Sub UpdateVendorinfoandConsiderations()
    Application.ScreenUpdating = False

    Call GetVendorInfoToCallOffer
    Call GetConsiderationsToCallOffer
    Call GetPackSizeToCallOffer

    GetSheet(SH_RAW_CALL_OFF).Activate

    Application.ScreenUpdating = True
End Sub