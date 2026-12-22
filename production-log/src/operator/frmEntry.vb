' Entry form: the operator picks line, name and SPK, types the quantities and presses Send.
Option Explicit

Private loading As Boolean
Private spkLeft As Long

Private Sub UserForm_Initialize()
    Dim rows As Variant, i As Long
    loading = True
    On Error GoTo Fail
    rows = GetRows("SELECT LineID FROM Lines ORDER BY SortNo")
    For i = 1 To UBound(rows): cboLine.AddItem rows(i, 1): Next i
    For i = 1 To 3: cboShift.AddItem CStr(i): Next i
    cboShift.Value = CStr(ShiftOf(Now))
    lblDate.Caption = Format(ProdDateOf(Now), "d mmm yyyy")
    rows = GetRows("SELECT Reason FROM Reasons WHERE Kind = 'Reject' ORDER BY SortNo")
    For i = 1 To UBound(rows): cboRejectReason.AddItem rows(i, 1): Next i
    rows = GetRows("SELECT Reason FROM Reasons WHERE Kind = 'Downtime' ORDER BY SortNo")
    For i = 1 To UBound(rows): cboDowntimeReason.AddItem rows(i, 1): Next i
    loading = False

    On Error Resume Next
    cboLine.Value = GetSetting("ProductionLog", "Entry", "Line", "")
    cboOperator.Value = GetSetting("ProductionLog", "Entry", "Operator", "")
    On Error GoTo 0
    SetReasonState
    Exit Sub
Fail:
    loading = False
    ShowError "Can't read the data file."
End Sub

Private Sub UserForm_Activate()
    If cboLine.ListIndex < 0 Then cboLine.SetFocus Else txtGood.SetFocus
End Sub

Private Sub cboLine_Change()
    If loading Then Exit Sub
    LoadOperators
    LoadSpk ""
End Sub

Private Sub cboShift_Change()
    If loading Then Exit Sub
    LoadOperators
End Sub

Private Sub LoadOperators()
    Dim rows As Variant, i As Long, keep As String, onShift As String
    keep = cboOperator.Value
    cboOperator.Clear
    If cboLine.ListIndex < 0 Then Exit Sub
    rows = GetRows("SELECT OperatorName, Shift FROM Operators WHERE Active = True ORDER BY (LineID <> ?), Shift, OperatorName", cboLine.Value)
    If IsEmpty(rows) Then Exit Sub
    For i = 1 To UBound(rows)
        cboOperator.AddItem rows(i, 1)
        If onShift = "" And CStr(rows(i, 2)) = cboShift.Value Then onShift = rows(i, 1)
    Next i
    On Error Resume Next
    If keep <> "" Then cboOperator.Value = keep
    If cboOperator.ListIndex < 0 And onShift <> "" Then cboOperator.Value = onShift
End Sub

Private Sub LoadSpk(ByVal keep As String)
    Dim rows As Variant, i As Long
    cboSPK.Clear
    lblProduct.Caption = ""
    lblSpkInfo.Caption = ""
    If cboLine.ListIndex < 0 Then Exit Sub
    rows = GetRows("SELECT w.SPKNo, p.ProductName FROM WorkOrders w INNER JOIN Products p ON w.ProductCode = p.ProductCode " & _
                   "WHERE w.LineID = ? AND w.Status = 'Open' ORDER BY w.IssuedAt", cboLine.Value)
    If IsEmpty(rows) Then
        lblSpkInfo.Caption = "No open SPK for this line. Ask PPIC."
        Exit Sub
    End If
    For i = 1 To UBound(rows)
        cboSPK.AddItem rows(i, 1)
        cboSPK.List(cboSPK.ListCount - 1, 1) = rows(i, 2)
    Next i
    On Error Resume Next
    If keep <> "" Then cboSPK.Value = keep
    On Error GoTo 0
    If cboSPK.ListIndex < 0 Then cboSPK.ListIndex = 0
End Sub

Private Sub cboSPK_Change()
    Dim info As Variant, done As Long
    lblProduct.Caption = ""
    lblSpkInfo.Caption = ""
    If cboSPK.ListIndex < 0 Then Exit Sub
    info = GetRows("SELECT p.ProductName, w.TargetQty, p.Unit FROM WorkOrders w INNER JOIN Products p ON w.ProductCode = p.ProductCode " & _
                   "WHERE w.SPKNo = ?", cboSPK.Value)
    If IsEmpty(info) Then Exit Sub
    done = SpkDone(cboSPK.Value)
    spkLeft = info(1, 2) - done
    lblProduct.Caption = info(1, 1)
    lblSpkInfo.Caption = Format(done, "#,##0") & " of " & Format(info(1, 2), "#,##0") & " " & info(1, 3) & " done  ·  " & _
                         Format(IIf(spkLeft > 0, spkLeft, 0), "#,##0") & " left"
End Sub

Private Sub DigitsOnly(ByVal KeyAscii As MSForms.ReturnInteger)
    If KeyAscii < 48 Or KeyAscii > 57 Then KeyAscii = 0
End Sub

Private Sub txtGood_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger): DigitsOnly KeyAscii: End Sub
Private Sub txtReject_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger): DigitsOnly KeyAscii: End Sub
Private Sub txtDowntime_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger): DigitsOnly KeyAscii: End Sub
Private Sub txtReject_Change(): SetReasonState: End Sub
Private Sub txtDowntime_Change(): SetReasonState: End Sub

' A reason is only asked for when there is something to explain.
Private Sub SetReasonState()
    cboRejectReason.Enabled = Val(txtReject.Text) > 0
    cboDowntimeReason.Enabled = Val(txtDowntime.Text) > 0
    If Not cboRejectReason.Enabled Then cboRejectReason.ListIndex = -1
    If Not cboDowntimeReason.Enabled Then cboDowntimeReason.ListIndex = -1
    cboRejectReason.BackColor = IIf(cboRejectReason.Enabled, C_INPUT, C_BAND)
    cboDowntimeReason.BackColor = IIf(cboDowntimeReason.Enabled, C_INPUT, C_BAND)
End Sub

Private Sub Warn(ByVal message As String, ByVal ctl As Object)
    lblStatus.ForeColor = C_WARN
    lblStatus.Caption = ChrW(9650) & " " & message
    On Error Resume Next
    ctl.SetFocus
End Sub

Private Sub btnSend_Click()
    Dim good As Long, rej As Long, dtm As Long, t As Date, pd As Date, shift As Integer, spk As String
    lblStatus.Caption = ""
    If cboLine.ListIndex < 0 Then Warn "Choose the line.", cboLine: Exit Sub
    If cboOperator.ListIndex < 0 Then Warn "Choose your name.", cboOperator: Exit Sub
    If cboShift.ListIndex < 0 Then Warn "Choose the shift.", cboShift: Exit Sub
    If cboSPK.ListIndex < 0 Then Warn "Choose the SPK.", cboSPK: Exit Sub
    good = Val(txtGood.Text): rej = Val(txtReject.Text): dtm = Val(txtDowntime.Text)
    If good = 0 And rej = 0 And dtm = 0 Then Warn "Type the good quantity.", txtGood: Exit Sub
    If rej > 0 And cboRejectReason.ListIndex < 0 Then Warn "Choose the reject reason.", cboRejectReason: Exit Sub
    If dtm > 0 And cboDowntimeReason.ListIndex < 0 Then Warn "Choose the downtime reason.", cboDowntimeReason: Exit Sub
    If dtm > 480 Then Warn "Downtime can't be longer than a shift (480 min).", txtDowntime: Exit Sub
    If good > spkLeft Then
        If MsgBox("That is more than this SPK has left (" & Format(IIf(spkLeft > 0, spkLeft, 0), "#,##0") & "). Send anyway?", _
                  vbQuestion + vbYesNo, "Check the quantity") = vbNo Then Exit Sub
    End If

    t = Now
    shift = CInt(cboShift.Value)
    pd = ProdDateOf(t)
    If ShiftStart(pd, shift) > t Then pd = pd - 1     ' a late entry for an earlier shift
    spk = cboSPK.Value

    On Error GoTo Fail
    RunSql "INSERT INTO Entries (EnteredAt, ProdDate, Shift, LineID, OperatorName, SPKNo, ProductCode, QtyGood, QtyReject, " & _
           "RejectReason, DowntimeMin, DowntimeReason, [Note], Cancelled, PC) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, False, ?)", _
           t, pd, shift, cboLine.Value, cboOperator.Value, spk, GetValue("SELECT ProductCode FROM WorkOrders WHERE SPKNo = ?", "", spk), _
           good, rej, IIf(rej > 0, cboRejectReason.Value, Null), dtm, IIf(dtm > 0, cboDowntimeReason.Value, Null), _
           IIf(Trim$(txtNote.Text) = "", Null, Trim$(txtNote.Text)), PcName()
    UpdateSpkStatus spk
    On Error GoTo 0

    SaveSetting "ProductionLog", "Entry", "Line", cboLine.Value
    SaveSetting "ProductionLog", "Entry", "Operator", cboOperator.Value
    lblStatus.ForeColor = C_GOOD
    lblStatus.Caption = "Sent " & ChrW(10003) & "  " & Format(t, "hh:mm") & "  ·  " & Format(good, "#,##0") & " good"
    txtGood.Text = "": txtReject.Text = "": txtDowntime.Text = "": txtNote.Text = ""
    LoadSpk spk
    RefreshMine
    txtGood.SetFocus
    Exit Sub
Fail:
    lblStatus.ForeColor = C_WARN
    lblStatus.Caption = ChrW(9650) & " Not sent: " & Err.Description
End Sub

Private Sub btnClose_Click()
    Unload Me
End Sub
