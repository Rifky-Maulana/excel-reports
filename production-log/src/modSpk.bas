Attribute VB_Name = "modSpk"
' Work order (SPK) progress, shared by both workbooks.
' Status: Open (being made), Done (target reached), Closed (closed early by PPIC).
Option Explicit

Public Function SpkDone(ByVal spk As String) As Long
    SpkDone = NzNum(GetValue("SELECT SUM(QtyGood) FROM Entries WHERE SPKNo = ? AND Cancelled = False", 0, spk))
End Function

' Marks an SPK Done when its target is reached, and opens it again if an entry is cancelled.
Public Sub UpdateSpkStatus(ByVal spk As String)
    Dim info As Variant, target As Long, status As String, done As Long
    info = GetRows("SELECT TargetQty, Status FROM WorkOrders WHERE SPKNo = ?", spk)
    If IsEmpty(info) Then Exit Sub
    target = info(1, 1): status = info(1, 2)
    If status = "Closed" Then Exit Sub
    done = SpkDone(spk)
    If done >= target And status <> "Done" Then
        RunSql "UPDATE WorkOrders SET Status = 'Done', ClosedAt = ? WHERE SPKNo = ?", Now, spk
    ElseIf done < target And status = "Done" Then
        RunSql "UPDATE WorkOrders SET Status = 'Open', ClosedAt = Null WHERE SPKNo = ?", spk
    End If
End Sub
