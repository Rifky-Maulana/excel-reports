Option Explicit

Private Sub Workbook_Open()
    ProtectAll
    Application.EnableEvents = False
    ThisWorkbook.Worksheets("Dashboard").Range("C3").Value = ProdDateOf(Now)
    Application.EnableEvents = True
    On Error Resume Next
    RefreshLists
    RefreshSpkSheet
    RefreshDashboard True
    On Error GoTo 0
    ThisWorkbook.Worksheets("Dashboard").Activate
    StartAuto
End Sub

Private Sub Workbook_BeforeClose(Cancel As Boolean)
    StopAuto
End Sub

' Printing a list prints the rows it has, not the empty ones under it.
Private Sub Workbook_BeforePrint(Cancel As Boolean)
    Dim ws As Worksheet, cols As Long, last As Long
    Set ws = ActiveSheet
    Select Case ws.Name
        Case "SPK": cols = 12
        Case "Search": cols = 14
        Case Else: Exit Sub
    End Select
    last = Application.WorksheetFunction.Max(6, ws.Cells(ws.Rows.Count, 2).End(xlUp).Row)
    ws.PageSetup.PrintArea = ws.Range(ws.Cells(2, 2), ws.Cells(last, cols)).Address
End Sub

' Changing the date, the SPK filter or the month redraws that sheet straight away.
Private Sub Workbook_SheetChange(ByVal Sh As Object, ByVal Target As Range)
    If Target.CountLarge > 1 Or Target.Address <> "$C$3" Then Exit Sub
    Application.EnableEvents = False
    Select Case Sh.Name
        Case "Dashboard": RefreshDashboard True
        Case "SPK": RefreshSpkSheet
        Case "Monthly": BuildMonthly
    End Select
    Application.EnableEvents = True
End Sub
