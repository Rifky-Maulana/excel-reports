Option Explicit

Private Sub Workbook_Open()
    ProtectAll
    ThisWorkbook.Worksheets("Entry").Activate
    RefreshMine
End Sub
