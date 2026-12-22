Attribute VB_Name = "modLists"
' Fills the hidden Lists sheet that the dropdowns on Search, SPK and Monthly read from.
Option Explicit

Public Sub RefreshLists()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("Lists")
    ws.Cells.ClearContents
    PutList ws, 1, "lstLines", "All", GetRows("SELECT LineID FROM Lines ORDER BY SortNo")
    PutList ws, 2, "lstProducts", "All", GetRows("SELECT ProductCode FROM Products ORDER BY ProductCode")
    PutList ws, 3, "lstOperators", "All", GetRows("SELECT OperatorName FROM Operators ORDER BY OperatorName")
    PutList ws, 4, "lstSpk", "All", GetRows("SELECT SPKNo FROM WorkOrders ORDER BY IssuedAt DESC")
    PutList ws, 5, "lstReasons", "All", GetRows("SELECT Reason FROM Reasons ORDER BY Kind DESC, SortNo")
    PutList ws, 6, "lstShifts", "All", Array2D(Array(1, 2, 3))
    PutList ws, 7, "lstMonths", "", GetRows("SELECT DISTINCT Format(ProdDate, 'yyyy-mm') FROM Entries ORDER BY 1 DESC")
    PutList ws, 8, "lstStatus", "", Array2D(Array("Open", "Done", "Closed", "All"))
End Sub

Private Sub PutList(ByVal ws As Worksheet, ByVal col As Long, ByVal name As String, ByVal first As String, ByVal rows As Variant)
    Dim n As Long, start As Long
    start = 1
    If first <> "" Then ws.Cells(1, col).Value = first: start = 2
    If Not IsEmpty(rows) Then
        n = UBound(rows)
        ws.Cells(start, col).Resize(n, 1).NumberFormat = "@"
        ws.Cells(start, col).Resize(n, 1).Value = Application.Index(rows, 0, 1)
        If n = 1 Then ws.Cells(start, col).Value = rows(1, 1)
    End If
    n = Application.WorksheetFunction.Max(1, ws.Cells(ws.Rows.Count, col).End(xlUp).Row)
    On Error Resume Next
    ThisWorkbook.Names(name).Delete
    On Error GoTo 0
    ThisWorkbook.Names.Add name:=name, RefersTo:="=Lists!" & ws.Range(ws.Cells(1, col), ws.Cells(n, col)).Address
End Sub

Private Function Array2D(ByVal v As Variant) As Variant
    Dim out() As Variant, i As Long
    ReDim out(1 To UBound(v) + 1, 1 To 1)
    For i = 0 To UBound(v): out(i + 1, 1) = v(i): Next i
    Array2D = out
End Function

' Puts a dropdown on a cell from one of the named lists.
Public Sub Dropdown(ByVal cell As Range, ByVal listName As String)
    With cell.Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:="=" & listName
        .IgnoreBlank = True
        .InCellDropdown = True
    End With
End Sub
