VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmCrashMP 
   Caption         =   "Virginia Roadway Crash Map - Mileposts"
   ClientHeight    =   5440
   ClientLeft      =   110
   ClientTop       =   450
   ClientWidth     =   9180.001
   OleObjectBlob   =   "frmCrashMP.frx":0000
   StartUpPosition =   2  'CenterScreen
End
Attribute VB_Name = "frmCrashMP"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
' Virginia Roadway Crash Map (VBA) - LRS milepost range

Public Accepted As Boolean
Private mLo As Double, mHi As Double

Public Sub Setup(ByVal prompt As String, ByVal lo As Double, ByVal hi As Double)
    Me.Caption = AppTitle() & " - Mileposts"
    mLo = lo: mHi = hi
    lblPrompt.Caption = prompt
    txtFrom.text = Fx(lo, 2)
    txtTo.text = Fx(hi, 2)
    lblStatus.Caption = ""
    Accepted = False
End Sub

Public Property Get FromText() As String
    FromText = txtFrom.text
End Property

Public Property Get ToText() As String
    ToText = txtTo.text
End Property

Private Sub btnUse_Click()
    Dim msg As String
    msg = CheckMilepostRange(txtFrom.text, txtTo.text, mLo, mHi)
    If Len(msg) > 0 Then
        lblStatus.Caption = msg
        Exit Sub
    End If
    Accepted = True
    Me.Hide
End Sub

Private Sub btnFull_Click()
    txtFrom.text = ""
    txtTo.text = ""
    Accepted = True
    Me.Hide
End Sub

Private Sub btnCancel_Click()
    Accepted = False
    Me.Hide
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then
        Cancel = True
        Accepted = False
        Me.Hide
    End If
End Sub

