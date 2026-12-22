' New SPK form: PPIC picks the line and product, types the target and due date, and saves.
Option Explicit

Private Sub UserForm_Initialize()
    Dim rows As Variant, i As Long
    On Error GoTo Fail
    rows = GetRows("SELECT LineID FROM Lines ORDER BY SortNo")
    For i = 1 To UBound(rows): cboLine.AddItem rows(i, 1): Next i
    rows = GetRows("SELECT ProductCode, ProductName FROM Products ORDER BY ProductCode")
    For i = 1 To UBound(rows)
        cboProduct.AddItem rows(i, 1)
        cboProduct.List(cboProduct.ListCount - 1, 1) = rows(i, 2)
    Next i
    lblNo.Caption = NextSpkNo()
    txtDue.Text = Format(Date + 7, "d mmm yyyy")
    Exit Sub
Fail:
    ShowError "Can't read the data file."
End Sub

Private Sub txtTarget_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    If KeyAscii < 48 Or KeyAscii > 57 Then KeyAscii = 0
End Sub

Private Sub cboProduct_Change()
    If cboProduct.ListIndex >= 0 Then lblProduct.Caption = cboProduct.List(cboProduct.ListIndex, 1) Else lblProduct.Caption = ""
End Sub

Private Sub Warn(ByVal message As String, ByVal ctl As Object)
    lblStatus.ForeColor = C_WARN
    lblStatus.Caption = ChrW(9650) & " " & message
    On Error Resume Next
    ctl.SetFocus
End Sub

Private Sub btnSave_Click()
    Dim spk As String, due As Date
    If cboLine.ListIndex < 0 Then Warn "Choose the line.", cboLine: Exit Sub
    If cboProduct.ListIndex < 0 Then Warn "Choose the product.", cboProduct: Exit Sub
    If Val(txtTarget.Text) <= 0 Then Warn "Type the target quantity.", txtTarget: Exit Sub
    If Not IsDate(txtDue.Text) Then Warn "Type the due date, e.g. " & Format(Date + 7, "d mmm yyyy") & ".", txtDue: Exit Sub
    due = CDate(txtDue.Text)
    If due < Date Then Warn "The due date is in the past.", txtDue: Exit Sub

    On Error GoTo Fail
    spk = NextSpkNo()
    RunSql "INSERT INTO WorkOrders (SPKNo, IssuedAt, LineID, ProductCode, TargetQty, DueDate, Status, IssuedBy, Notes) " & _
           "VALUES (?, ?, ?, ?, ?, ?, 'Open', ?, ?)", spk, Now, cboLine.Value, cboProduct.Value, CLng(Val(txtTarget.Text)), due, _
           Application.UserName, IIf(Trim$(txtNote.Text) = "", Null, Trim$(txtNote.Text))
    On Error GoTo 0
    Me.Hide
    RefreshLists
    RefreshSpkSheet
    If MsgBox(spk & " saved. Operators on " & cboLine.Value & " can pick it now." & vbLf & vbLf & "Make the PDF to print?", _
              vbQuestion + vbYesNo, "New SPK") = vbYes Then PrintSpk spk
    Unload Me
    Exit Sub
Fail:
    Warn "Not saved: " & Err.Description, btnSave
End Sub

Private Sub btnCancel_Click()
    Unload Me
End Sub
