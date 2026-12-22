Attribute VB_Name = "modOperator"
' Operator workbook: opens the entry form, lists what this PC sent, and cancels the last entry within 5 minutes.
Option Explicit

Public Const UNDO_MINUTES As Long = 5
Private Const FIRST_ROW As Long = 10
Private Const ROWS_SHOWN As Long = 12

Public Sub NewEntry()
    frmEntry.Show
End Sub

Public Sub RefreshMine()
    Dim ws As Worksheet, rows As Variant, r As Long, out() As Variant, ok As Boolean
    Set ws = ThisWorkbook.Worksheets("Entry")
    Application.ScreenUpdating = False
    ws.Range(ws.Cells(FIRST_ROW, 2), ws.Cells(FIRST_ROW + ROWS_SHOWN - 1, 10)).ClearContents
    ws.Range(ws.Cells(FIRST_ROW, 2), ws.Cells(FIRST_ROW + ROWS_SHOWN - 1, 10)).Font.Color = C_TEXT

    On Error GoTo Offline
    rows = GetRows("SELECT TOP " & ROWS_SHOWN & " EnteredAt, LineID, OperatorName, SPKNo, ProductCode, QtyGood, QtyReject, DowntimeMin, Cancelled " & _
                   "FROM Entries WHERE PC = ? ORDER BY EntryID DESC", PcName())
    ok = True
    On Error GoTo 0

    If Not IsEmpty(rows) Then
        ReDim out(1 To UBound(rows), 1 To 9)
        For r = 1 To UBound(rows)
            out(r, 1) = rows(r, 1)
            out(r, 2) = rows(r, 2)
            out(r, 3) = rows(r, 3)
            out(r, 4) = rows(r, 4)
            out(r, 5) = rows(r, 5)
            out(r, 6) = rows(r, 6)
            out(r, 7) = rows(r, 7)
            out(r, 8) = rows(r, 8)
            out(r, 9) = IIf(rows(r, 9), "Cancelled", "Sent")
        Next r
        ws.Cells(FIRST_ROW, 2).Resize(UBound(rows), 9).Value = out
        For r = 1 To UBound(rows)
            If rows(r, 9) Then ws.Range(ws.Cells(FIRST_ROW + r - 1, 2), ws.Cells(FIRST_ROW + r - 1, 10)).Font.Color = C_MUTED
        Next r
    End If

Done:
    With ws.Range("B23")
        If ok Then
            .Value = "Connected to " & DB_FILE
            .Font.Color = C_MUTED
        Else
            .Value = ChrW(9650) & " Can't reach " & DB_FILE & ". Keep it in the same folder as this file."
            .Font.Color = C_WARN
        End If
    End With
    Application.ScreenUpdating = True
    Exit Sub
Offline:
    ok = False
    Resume Done
End Sub

Public Sub UndoLast()
    Dim r As Variant
    On Error GoTo Fail
    r = GetRows("SELECT TOP 1 EntryID, EnteredAt, LineID, QtyGood, SPKNo FROM Entries WHERE PC = ? AND Cancelled = False ORDER BY EntryID DESC", PcName())
    If IsEmpty(r) Then
        MsgBox "Nothing to undo.", vbInformation, "Undo"
        Exit Sub
    End If
    If Now - r(1, 2) > TimeSerial(0, UNDO_MINUTES, 0) Then
        MsgBox "The last entry was sent more than " & UNDO_MINUTES & " minutes ago. Ask PPIC to correct it.", vbInformation, "Undo"
        Exit Sub
    End If
    If MsgBox("Cancel the entry sent at " & Format(r(1, 2), "hh:mm") & "?" & vbLf & r(1, 3) & " · " & r(1, 5) & " · " & _
              Format(r(1, 4), "#,##0") & " good", vbQuestion + vbYesNo, "Undo") = vbNo Then Exit Sub
    RunSql "UPDATE Entries SET Cancelled = True WHERE EntryID = ?", CLng(r(1, 1))
    UpdateSpkStatus r(1, 5)
    RefreshMine
    Exit Sub
Fail:
    ShowError "Couldn't cancel the entry."
End Sub
