Attribute VB_Name = "modShared"
' Shifts, colours and small helpers used by both workbooks.
Option Explicit

' Colours from DESIGN.md, as Excel RGB values.
Public Const C_TEXT As Long = 3615007      ' #1F2937
Public Const C_MUTED As Long = 9139300     ' #64748B
Public Const C_ACCENT As Long = 12541727   ' #1F5FBF
Public Const C_INPUT As Long = 16774895    ' #EFF6FF
Public Const C_BAND As Long = 16579320     ' #F8FAFC
Public Const C_LINE As Long = 15460325     ' #E5E7EB
Public Const C_WARN As Long = 1842361      ' #B91C1C
Public Const C_WARN_SOFT As Long = 14869246 ' #FEE2E2
Public Const C_GOOD As Long = 4029205      ' #157B3D
Public Const C_GOOD_SOFT As Long = 15203548 ' #DCFCE7
Public Const C_NEW As Long = 15660287      ' #FFF4EE (soft highlight for new rows)

' Shift 1 07:00-15:00, shift 2 15:00-23:00, shift 3 23:00-07:00.
Public Function ShiftOf(ByVal t As Date) As Integer
    Dim h As Double
    h = (t - Int(t)) * 24
    If h >= 7 And h < 15 Then
        ShiftOf = 1
    ElseIf h >= 15 And h < 23 Then
        ShiftOf = 2
    Else
        ShiftOf = 3
    End If
End Function

' The production day a moment belongs to: the night shift after midnight counts for the day before.
Public Function ProdDateOf(ByVal t As Date) As Date
    If (t - Int(t)) * 24 < 7 Then
        ProdDateOf = Int(t) - 1
    Else
        ProdDateOf = Int(t)
    End If
End Function

Public Function ShiftStart(ByVal prodDate As Date, ByVal shift As Integer) As Date
    ShiftStart = prodDate + TimeSerial(7 + (shift - 1) * 8, 0, 0)
End Function

Public Function PcName() As String
    PcName = Environ$("COMPUTERNAME")
End Function

Public Function NzNum(ByVal v As Variant) As Double
    If IsNull(v) Or IsEmpty(v) Then
        NzNum = 0
    ElseIf IsNumeric(v) Then
        NzNum = CDbl(v)
    Else
        NzNum = 0
    End If
End Function

Public Function NzText(ByVal v As Variant) As String
    If IsNull(v) Or IsEmpty(v) Then NzText = "" Else NzText = CStr(v)
End Function

' Folder for exported PDFs and workbooks, next to this file.
Public Function ExportFolder() As String
    Dim p As String
    p = ThisWorkbook.Path & Application.PathSeparator & "Exports"
    If Dir(p, vbDirectory) = "" Then MkDir p
    ExportFolder = p
End Function

' Lets macros write to protected sheets while users can't break them by accident.
Public Sub ProtectAll()
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        If ws.Name <> "Tutorial" Then
            ws.Protect UserInterfaceOnly:=True, AllowFiltering:=True, AllowSorting:=True
        End If
    Next ws
End Sub

Public Sub ShowError(ByVal what As String)
    MsgBox what & vbLf & vbLf & Err.Description, vbExclamation, "Production log"
End Sub
