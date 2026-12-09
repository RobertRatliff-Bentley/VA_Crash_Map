VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmCrashPick 
   Caption         =   "Virginia Roadway Crash Map"
   ClientHeight    =   6040
   ClientLeft      =   110
   ClientTop       =   450
   ClientWidth     =   10980
   OleObjectBlob   =   "frmCrashPick.frx":0000
   StartUpPosition =   2  'CenterScreen
End
Attribute VB_Name = "frmCrashPick"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
' Virginia Roadway Crash Map (VBA) - list picker (routes / counties)

Public Accepted As Boolean
Private mSelected As Collection

Public Sub Setup(ByVal prompt As String, ByVal items As Collection, ByVal multi As Boolean)
    Dim v As Variant
    Me.Caption = AppTitle()
    lblPrompt.Caption = prompt
    lstItems.Clear
    lstItems.MultiSelect = IIf(multi, fmMultiSelectExtended, fmMultiSelectSingle)
    For Each v In items
        lstItems.AddItem CStr(v)
    Next
    If lstItems.ListCount > 0 Then
        If multi Then lstItems.selected(0) = True Else lstItems.ListIndex = 0
    End If
    Set mSelected = New Collection
    Accepted = False
End Sub

' 1-based indices of the chosen items.
Public Property Get Picked() As Collection
    Set Picked = mSelected
End Property

Private Sub btnOK_Click()
    Dim i As Long
    Set mSelected = New Collection
    For i = 0 To lstItems.ListCount - 1
        If lstItems.selected(i) Then mSelected.Add i + 1
    Next
    If mSelected.Count = 0 Then Exit Sub
    Accepted = True
    Me.Hide
End Sub

Private Sub lstItems_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    btnOK_Click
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

