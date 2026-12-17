VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmCrashMap 
   Caption         =   "Virginia Roadway Crash Map"
   ClientHeight    =   8220.001
   ClientLeft      =   110
   ClientTop       =   450
   ClientWidth     =   9500.001
   OleObjectBlob   =   "frmCrashMap.frx":0000
   StartUpPosition =   2  'CenterScreen
End
Attribute VB_Name = "frmCrashMap"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
' Virginia Roadway Crash Map (VBA) - options form

Public Accepted As Boolean
Private mOptions As Object
Private mLoadedCounty As String
Private mShown As Boolean
Private mRoutes As Collection           ' every listed route of the loaded county
Private mBusy As Boolean                ' the Road box is being changed by code
Private mLoading As Boolean             ' a county's route list is being downloaded
Private mChkCollision As MSForms.CheckBox
Private mChkMilepost As MSForms.CheckBox
Private mCboMpStep As MSForms.ComboBox

Private Sub ShowInfo(ByVal msg As String, Optional ByVal isError As Boolean = False)
    lblStatus.ForeColor = IIf(isError, RGB(176, 0, 32), RGB(70, 70, 70))
    lblStatus.Caption = msg
End Sub

Private Function SearchKey(ByVal s As String) As String
    SearchKey = Replace(Replace(UCase$(Trim$(s)), "-", ""), " ", "")
End Function

' Show the routes whose name contains the search text ("58", "us58" and "US-58" all find US-58).
Private Sub FillRoads(ByVal search As String)
    Dim v As Variant, key As String
    key = SearchKey(search)
    mBusy = True
    cboRoad.Clear
    If Not mRoutes Is Nothing Then
        For Each v In mRoutes
            If Len(key) = 0 Or InStr(SearchKey(CStr(v)), key) > 0 Then cboRoad.AddItem CStr(v)
        Next
    End If
    mBusy = False
End Sub

' Typing in Road searches the county's route list.
Private Sub cboRoad_Change()
    Dim typed As String
    If mBusy Or mRoutes Is Nothing Then Exit Sub
    If cboRoad.ListIndex >= 0 Then
        ' an entry was picked from the list (its text is then exactly that entry)
        If cboRoad.list(cboRoad.ListIndex) = cboRoad.text Then
            PrefetchRoute mLoadedCounty, cboRoad.text       ' start downloading this route now
            Exit Sub
        End If
    End If
    typed = cboRoad.text
    FillRoads typed
    mBusy = True
    cboRoad.text = typed
    cboRoad.SelStart = Len(typed)
    mBusy = False
    If Len(Trim$(typed)) = 0 Then
        ShowInfo mRoutes.Count & " VDOT LRS routes in " & mLoadedCounty & " County. Type in Road to search them."
    ElseIf cboRoad.ListCount = 0 Then
        ShowInfo "No listed route contains '" & typed & "'. It will be looked up as a route number or street name."
    Else
        ShowInfo cboRoad.ListCount & " of " & mRoutes.Count & " routes contain '" & typed & "'. Pick one from the list."
        If mShown Then
            On Error Resume Next
            cboRoad.DropDown
        End If
    End If
End Sub

' Fill the Road list with every VDOT LRS route in the chosen county.
Private Sub LoadRoutes(ByVal keepRoad As Boolean)
    Dim county As String, i As Long, found As Boolean, items As Collection, v As Variant, road As String
    county = Trim$(cboCounty.text)
    For i = 0 To cboCounty.ListCount - 1
        If StrComp(cboCounty.list(i), county, vbTextCompare) = 0 Then
            county = cboCounty.list(i)
            found = True
            Exit For
        End If
    Next
    If Not found Or StrComp(county, mLoadedCounty, vbTextCompare) = 0 Then Exit Sub
    If mLoading Then Exit Sub                           ' the list for another county is still arriving
    mLoading = True
    road = cboRoad.text
    ShowInfo "Loading the VDOT LRS routes in " & county & " County..."
    Me.Repaint
    On Error GoTo Failed
    Set items = CountyRouteList(county)
    Set mRoutes = items
    mLoadedCounty = county
    FillRoads ""
    mBusy = True
    If keepRoad Then cboRoad.text = road Else cboRoad.text = ""
    mBusy = False
    ShowInfo items.Count & " VDOT LRS routes in " & county & " County. Type in Road to search them, or pick one from the list."
    mLoading = False
    If keepRoad Then PrefetchRoute county, cboRoad.text ' the remembered road, when it is a listed route
    LoadRoutes False                                    ' the county may have been changed meanwhile
    Exit Sub
Failed:
    mLoading = False
    mBusy = False
    mLoadedCounty = ""
    ShowInfo "The route list could not be loaded (" & Err.description & "). Type a route number or street name instead.", True
End Sub

Private Sub cboCounty_Click()
    If mShown Then LoadRoutes False
End Sub

Private Sub cboCounty_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If mShown Then LoadRoutes False
End Sub

Private Sub UserForm_Activate()
    If Not mShown Then
        mShown = True
        LoadRoutes True
    End If
End Sub

' The "Label collision type on crashes" check box. It is created here when the form
' design does not already contain one, moving the controls below it down to make room.
Private Sub EnsureCollisionBox()
    Dim c As MSForms.Control
    Dim limit As Single, shift As Single
    If Not mChkCollision Is Nothing Then Exit Sub
    On Error Resume Next
    Set mChkCollision = Me.Controls("chkCollision")
    On Error GoTo 0
    If Not mChkCollision Is Nothing Then Exit Sub
    limit = lblSecOutput.Top
    shift = chkLabels.Top + 18 + 16 + 10 - limit
    If shift > 0 Then
        For Each c In Me.Controls
            If c.Top >= limit Then c.Top = c.Top + shift
        Next
        Me.Height = Me.Height + shift
    End If
    Set mChkCollision = Me.Controls.Add("Forms.CheckBox.1", "chkCollision", True)
    With mChkCollision
        .Left = chkLabels.Left
        .Top = chkLabels.Top + 18
        .Width = 215
        .Height = 16
        .Caption = "Label collision type on crashes"
    End With
End Sub

' The "Label mileposts on map, every (miles):" check box and its interval list, created below
' the collision check box when the form design does not already contain them.
Private Sub EnsureMilepostBox()
    Dim c As MSForms.Control, limit As Single, shift As Single, v As Variant
    If Not mChkMilepost Is Nothing Then Exit Sub
    On Error Resume Next
    Set mChkMilepost = Me.Controls("chkMileposts")
    Set mCboMpStep = Me.Controls("cboMpStep")
    On Error GoTo 0
    If Not mChkMilepost Is Nothing And Not mCboMpStep Is Nothing Then Exit Sub
    limit = lblSecOutput.Top
    shift = mChkCollision.Top + 18 + 18 + 10 - limit
    If shift > 0 Then
        For Each c In Me.Controls
            If c.Top >= limit Then c.Top = c.Top + shift
        Next
        Me.Height = Me.Height + shift
    End If
    If mChkMilepost Is Nothing Then Set mChkMilepost = Me.Controls.Add("Forms.CheckBox.1", "chkMileposts", True)
    With mChkMilepost
        .Left = mChkCollision.Left
        .Top = mChkCollision.Top + 18
        .Width = 190
        .Height = 16
        .Caption = "Label mileposts on map, every (miles):"
    End With
    If mCboMpStep Is Nothing Then Set mCboMpStep = Me.Controls.Add("Forms.ComboBox.1", "cboMpStep", True)
    With mCboMpStep
        .Left = mChkMilepost.Left + mChkMilepost.Width + 4
        .Top = mChkMilepost.Top - 1
        .Width = 48
        .Height = 18
        .Clear
        For Each v In Array("0.5", "1", "2", "5", "10")
            .AddItem CStr(v)
        Next
    End With
End Sub

Public Sub Setup(ByVal counties As Variant, ByVal defaults As Object, ByVal info As String)
    Dim c As Variant
    Me.Caption = AppTitle()
    lblSub.Caption = CREATED_BY & "   |   Version " & APP_VERSION & " (" & APP_EDITION & ")   |   Build " & BUILD_DATE
    lblInfo.Caption = info
    cboCounty.Clear
    For Each c In counties
        cboCounty.AddItem CStr(c)
    Next
    cboCounty.text = CStr(defaults("county"))
    Set mRoutes = Nothing
    mBusy = True
    cboRoad.Clear
    cboRoad.text = CStr(defaults("road"))
    mBusy = False
    mLoadedCounty = ""
    mShown = False
    txtYears.text = CStr(defaults("years"))
    txtMarker.text = ValText(defaults("marker_ft"))
    txtText.text = ValText(defaults("text_ft"))
    chkTable.value = CBool(defaults("table"))
    chkColor.value = CBool(defaults("color"))
    chkLabels.value = CBool(defaults("label_intersections"))
    chkReplace.value = CBool(defaults("replace"))
    EnsureCollisionBox
    mChkCollision.Value = CBool(defaults("label_collision"))
    EnsureMilepostBox
    mChkMilepost.Value = CBool(defaults("label_mileposts"))
    mCboMpStep.text = NumText(CDbl(defaults("milepost_interval")))
    txtOutput.text = CStr(defaults("output_dir"))
    lblStatus.Caption = ""
    Accepted = False
    LoadLogo
End Sub

Public Property Get Options() As Object
    Set Options = mOptions
End Property

Private Sub LoadLogo()
    Dim path As String
    On Error Resume Next
    path = LogoFile()
    If Len(path) > 0 Then
        imgLogo.Picture = LoadPicture(path)
    Else
        imgLogo.Visible = False
    End If
    If Err.number <> 0 Then imgLogo.Visible = False
    Err.Clear
End Sub

Private Function Collect() As Object
    Dim o As Object
    Set o = NewDict()
    o("county") = cboCounty.text
    o("road") = cboRoad.text
    o("years") = txtYears.text
    o("marker_ft") = txtMarker.text
    o("text_ft") = txtText.text
    o("table") = CBool(chkTable.value)
    o("color") = CBool(chkColor.value)
    o("label_intersections") = CBool(chkLabels.value)
    o("replace") = CBool(chkReplace.value)
    o("label_collision") = CBool(mChkCollision.Value)
    o("label_mileposts") = CBool(mChkMilepost.Value)
    o("milepost_interval") = mCboMpStep.text
    o("output_dir") = txtOutput.text
    Set Collect = o
End Function

Private Sub btnCreate_Click()
    Dim o As Object, msg As String
    If mLoading Then
        ShowInfo "Still loading the county's route list - try again in a moment."
        Exit Sub
    End If
    Set o = Collect()
    msg = CheckOptions(o)
    If Len(msg) > 0 Then
        ShowInfo msg, True
        Exit Sub
    End If
    Set mOptions = o
    Accepted = True
    Me.Hide
End Sub

Private Sub btnCancel_Click()
    Accepted = False
    Me.Hide
End Sub

Private Sub btnReset_Click()
    txtMarker.text = ValText(DEFAULT_MARKER_FT)
    txtText.text = ValText(DEFAULT_TEXT_FT)
End Sub

Private Sub btnBrowse_Click()
    Dim folder As String
    folder = BrowseFolder("Choose the export folder for the crash-map GIS package")
    If Len(folder) > 0 Then txtOutput.text = folder
End Sub

Private Sub btnKml_Click()
    Dim folder As String
    folder = BrowseFolder("Choose a crash-map run folder (run_...) or export folder")
    If Len(folder) = 0 Then Exit Sub
    lblStatus.Caption = ""
    CreateKmlInteractive folder
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then
        Cancel = True
        Accepted = False
        Me.Hide
    End If
End Sub

