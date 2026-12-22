Attribute VB_Name = "modDb"
' Talks to "Production data.accdb", which sits in the same folder as this workbook.
' Every call opens a short connection and closes it again, so several PCs can work on the file at once.
Option Explicit

Public Const DB_FILE As String = "Production data.accdb"
Private Const PROVIDER As String = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source="

Public Function DbPath() As String
    DbPath = ThisWorkbook.Path & Application.PathSeparator & DB_FILE
End Function

Public Function OpenDb(Optional ByVal path As String = "") As Object
    If path = "" Then path = DbPath()
    If Dir(path) = "" Then Err.Raise vbObjectError + 513, "modDb", "Can't find """ & DB_FILE & """ next to this file."
    Dim cn As Object
    Set cn = CreateObject("ADODB.Connection")
    cn.Open PROVIDER & path & ";"
    Set OpenDb = cn
End Function

' Runs INSERT / UPDATE / DELETE with ? placeholders. Returns the number of rows changed.
Public Function RunSql(ByVal sql As String, ParamArray args() As Variant) As Long
    Dim cn As Object, cmd As Object, n As Long
    Set cn = OpenDb()
    Set cmd = MakeCommand(cn, sql, args)
    cmd.Execute n
    cn.Close
    RunSql = n
End Function

' Runs a SELECT with ? placeholders. Returns a 1-based 2D array (rows, columns), or Empty when there are no rows.
Public Function GetRows(ByVal sql As String, ParamArray args() As Variant) As Variant
    GetRows = GetRowsList(sql, args)
End Function

' The same as GetRows, with the values in one array (for queries built on the fly).
Public Function GetRowsList(ByVal sql As String, ByVal args As Variant) As Variant
    Dim cn As Object, rs As Object, raw As Variant
    Set cn = OpenDb()
    Set rs = MakeCommand(cn, sql, args).Execute
    If Not rs.EOF Then raw = rs.GetRows
    rs.Close
    cn.Close
    If IsEmpty(raw) Then
        GetRowsList = Empty
    Else
        GetRowsList = Flip(raw)
    End If
End Function

' First column of the first row, or the fallback when there is none.
Public Function GetValue(ByVal sql As String, ByVal fallback As Variant, ParamArray args() As Variant) As Variant
    Dim cn As Object, rs As Object
    Set cn = OpenDb()
    Set rs = MakeCommand(cn, sql, args).Execute
    If rs.EOF Then
        GetValue = fallback
    ElseIf IsNull(rs.Fields(0).Value) Then
        GetValue = fallback
    Else
        GetValue = rs.Fields(0).Value
    End If
    rs.Close
    cn.Close
End Function

Public Function MakeCommand(ByVal cn As Object, ByVal sql As String, ByVal args As Variant) As Object
    Dim cmd As Object, i As Long, v As Variant
    Set cmd = CreateObject("ADODB.Command")
    Set cmd.ActiveConnection = cn
    cmd.CommandText = sql
    For i = LBound(args) To UBound(args)
        v = args(i)
        Select Case VarType(v)
            Case vbDate: cmd.Parameters.Append cmd.CreateParameter("p" & i, 7, 1, , v)            ' adDate
            Case vbBoolean: cmd.Parameters.Append cmd.CreateParameter("p" & i, 11, 1, , v)        ' adBoolean
            Case vbInteger, vbLong, vbByte: cmd.Parameters.Append cmd.CreateParameter("p" & i, 3, 1, , v) ' adInteger
            Case vbSingle, vbDouble, vbCurrency: cmd.Parameters.Append cmd.CreateParameter("p" & i, 5, 1, , v) ' adDouble
            Case vbNull, vbEmpty: cmd.Parameters.Append cmd.CreateParameter("p" & i, 202, 1, 255, Null)
            Case Else: cmd.Parameters.Append cmd.CreateParameter("p" & i, 202, 1, 255, CStr(v))   ' adVarWChar
        End Select
    Next i
    Set MakeCommand = cmd
End Function

' ADO's GetRows gives (column, row), 0-based; sheets want (row, column), 1-based.
Private Function Flip(ByVal raw As Variant) As Variant
    Dim r As Long, c As Long, out() As Variant
    ReDim out(1 To UBound(raw, 2) + 1, 1 To UBound(raw, 1) + 1)
    For r = 0 To UBound(raw, 2)
        For c = 0 To UBound(raw, 1)
            out(r + 1, c + 1) = raw(c, r)
        Next c
    Next r
    Flip = out
End Function
