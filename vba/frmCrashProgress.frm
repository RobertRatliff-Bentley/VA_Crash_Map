VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmCrashProgress 
   Caption         =   "Virginia Roadway Crash Map"
   ClientHeight    =   2400
   ClientLeft      =   110
   ClientTop       =   450
   ClientWidth     =   7620
   OleObjectBlob   =   "frmCrashProgress.frx":0000
   StartUpPosition =   2  'CenterScreen
End
Attribute VB_Name = "frmCrashProgress"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
' Virginia Roadway Crash Map (VBA) - progress window (modeless while the map is built)

Private mPct As Double

Public Sub Setup(ByVal title As String)
    Me.Caption = title
    mPct = 0
    lblStep.Caption = "Starting..."
    Paint
End Sub

' pct 0-100 moves the bar; -1 keeps its position (the bar never moves backwards).
Public Sub SetProgress(ByVal msg As String, ByVal pct As Double)
    If pct > 100 Then pct = 100
    If pct > mPct Then mPct = pct
    lblStep.Caption = msg
    Paint
End Sub

Private Sub Paint()
    Dim w As Double
    w = (lblBack.width - 2) * mPct / 100
    lblBar.Visible = (w >= 1)
    If w >= 1 Then lblBar.width = w
    lblPct.Caption = Format$(mPct, "0") & "%"
    btnCancel.Enabled = gCancelEnabled And Not gCancelRequested
    lblHint.Caption = IIf(gCancelEnabled, "Click Cancel or hold Esc to stop.", "Saving - this step cannot be cancelled.")
    Me.Repaint
End Sub

Private Sub btnCancel_Click()
    gCancelRequested = True
    btnCancel.Enabled = False
    lblStep.Caption = "Cancelling after the current step..."
    Me.Repaint
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then
        Cancel = True
        If gCancelEnabled Then btnCancel_Click
    End If
End Sub

