Attribute VB_Name = "modCrashMap"
Option Explicit
Option Private Module   ' nothing in this module is listed as a macro; modCrashRun holds the one that is
' =====================================================================
' Virginia Roadway Crash Map for MicroStation (VBA edition)
' Created By: Robert Ratliff
'
' VBA port of VA_Crash_Map_MicroStation.py.  Run with:
'     vba run [VACrashMap]VA_Crash_Map
'
' Workflow
'   1. Pick county, road, years, appearance and export folder in one form
'   2. Query the VDOT / Virginia Roads ArcGIS services (county outline, LRS
'      route, intersections, crashes), verify schemas and record counts
'   3. Show the route's LRS milepost range in the county and let the user
'      limit the map to a From/To milepost range
'   4. Reproject with MicroStation's GCS engine and draw the county outline,
'      roadway, solid crash markers colored by severity (with the
'      "VA_Crash_Map > Crash" Item Type) and labeled intersection triangles
'   5. Draw the summary table / legend and a second table of crashes by
'      collision type, mark the begin / end mileposts of the mapped section
'      with labeled diamonds, fit the view, save the DGN
'   6. Write a run folder: GeoJSON layers, crash CSV, manifest, report, and
'      optionally Google Earth KML (one .kml per layer plus crash_map.kml)
'
' Macros
'   VA_Crash_Map          the form-driven map; a progress window shows the bar,
'                         percent and current step (Cancel button or hold Esc stops)
'   VA_Crash_Map_KML      KML for an earlier run folder
'   VA_Crash_Map_Preset   unattended run from a key=value preset file
'
' Requirements: MicroStation CONNECT / 2023 / 2024 / 2025 / 2026 (or OpenRoads
' Designer), internet access, and a geographic coordinate system assigned to
' the active model.  No VBA references beyond the defaults are needed.
'
' Only elements listed in this tool's run manifests are replaced; other
' elements on the crash-map levels are preserved.  The run folder is
' compatible with the Python version (same manifest and GeoJSON layout), so
' either tool recognizes the other's output and the Python "Create
' shapefiles" button works on folders written by this macro.
' =====================================================================

Public Const APP_NAME As String = "Virginia Roadway Crash Map"
Public Const APP_VERSION As String = "2.13.1"
Public Const APP_EDITION As String = "VBA"
Public Const BUILD_DATE As String = "2026-12-17"
Public Const CREATED_BY As String = "Created By: Robert Ratliff"

Private Const AGOL As String = "https://services.arcgis.com/p5v98VHDX9Atv3l7/arcgis/rest/services"
Private Const URL_JURIS As String = AGOL & "/VA_Jurisdictions/FeatureServer/0"
Private Const URL_ROUTES As String = AGOL & "/VDOT_Routes/FeatureServer/0"
Private Const URL_INTERSECTIONS As String = AGOL & "/LRS_Road_Intersections/FeatureServer/0"
Private Const URL_ROUTE_EDGES As String = AGOL & "/LRS_Edge_Rte_Overlap/FeatureServer/0"
Private Const URL_CRASH_CURRENT As String = AGOL & "/Full_Crash/FeatureServer/0"
Private Const URL_CRASH_HISTORY As String = AGOL & "/CrashData/FeatureServer/0"
Private Const PORTAL As String = "https://www.virginiaroads.org/search?groupIds=aef4d1831da7425aad16504337ce7142"
Private Const INTERSECTION_DESCRIPTION As String = "RTE_ALL_INTERSECTION_DSC"
Private Const INTERSECTION_TOLERANCE_M As Double = 30#
Private Const CRASH_MILEPOST_FIELD As String = "RNS_MP"
Private Const MP_TOLERANCE As Double = 0.005
Private Const GENERATOR_ID As String = "VA_Crash_Map_MicroStation_v2"
Private Const ROUTE_FIELDS As String = "RTE_NM,RTE_COMMON_NM,RTE_JURIS_CD,RTE_STREET_NM,RTE_OPPOSITE_DIRECTION_RTE_NM,RTE_DIRECTION_CD,RTE_RAMP_CD"
Private Const METERS_PER_FOOT As Double = 0.3048
Public Const DEFAULT_MARKER_FT As Double = 50#
Public Const DEFAULT_TEXT_FT As Double = 130#
Public Const THEME_DARK As String = "Dark CAD"
Public Const THEME_LIGHT As String = "Light / print"

Private Const LVL_COUNTY As String = "VA_Crash_County_Boundary"
Private Const LVL_ROAD As String = "VA_Crash_Roadway"
Private Const LVL_CRASH As String = "VA_Crash_Points"
Private Const LVL_INT As String = "VA_Crash_Intersections"
Private Const LVL_INT_LABEL As String = "VA_Crash_Intersection_Labels"
Private Const LVL_COLLISION As String = "VA_Crash_Collision_Labels"
Private Const LVL_MILEPOST As String = "VA_Crash_Mileposts"
Private Const LVL_MP_LABEL As String = "VA_Crash_Milepost_Labels"
Private Const CRASH_DISCLAIMER As String = "The crash information was provided through the GIS from Traffic Engineering. " & _
    "This data may not be up to date. Please consult with your traffic engineering on these crashes."
Public Const DEFAULT_MILEPOST_INTERVAL As Double = 0.5
Private Const MILEPOST_TEXT_SCALE As Double = 0.5   ' panel digit height / annotation height
Private Const LVL_LEGEND As String = "VA_Crash_Legend"
Private Const LVL_TABLE As String = "VA_Crash_Summary_Table"

' ---------------------------------------------------------------- run state
Private mOpt As Object                     ' options
Private mUnattended As Boolean
Private mCounties As Collection         ' attribute dictionaries
Private mJurisMeta As Object
Private mCounty As Object, mCode As String, mCountyName As String
Private mRings As Collection
Private mGroups As Object, mKeys As Collection
Private mRteNames As Collection, mRoadLabel As String, mRoadIn As String
Private mLrs As Object, mMpApplied As Boolean, mMpFrom As Double, mMpTo As Double, mMpLabel As String
Private mInts As Collection, mIntSource As Object
Private mLayers As Collection, mYears As Collection, mYearsTxt As String, mSnaps As String
Private mCrashes As Collection, mValid As Collection, mNoGeom As Long, mOutside As Long
Private mDupCount As Long, mFilters As Object, mConflicts As Collection
Private mCounts As Object, mByYear As Object, mUnknown As Object, mTotal As Long
Private mPartial As Collection
Private mLocations As Object, mCoincident As Long
Private mDgnPath As String, mOutputRoot As String, mRunDir As String, mReportPath As String
Private mSummary As String
Private mRingCache As Object            ' JURIS_CODE -> county rings
Private mRouteMeta As Object
Private mRouteChoices As Object         ' Road list text -> Array(base key, RTE_NM array, short label)
Private mRouteChoicesCode As String     ' JURIS_CODE the Road list was built for
Private mFromList As Boolean            ' the road was picked from the county's route list
Private mSharedEdges As Collection      ' selected-route edges that run on another (master) route
Private mSharedPaths As Collection, mSharedWhere As String, mSharedInfo As Object, mSharedCrashes As Long
Private mSharedClauses As Collection    ' one crash filter per shared section (queried separately: an OR is slow on the server)
Private mYearCache As Object, mYearTime As Object   ' available crash years per layer (kept a few minutes)
Private mEdgeEnds As Object             ' RTE_NM -> Array(low MP, lon, lat, high MP, lon, lat) of the mapped edges
Private mMileEnds As Variant            ' Empty, or Array(RTE_NM, begin MP, lon, lat, end MP, lon, lat)
Private mMileIds As Collection          ' element IDs of the begin / end mile markers
Private mEdgePaths As Object            ' RTE_NM -> Collection of mapped M-aware edge paths
Private mMpLabels As Collection         ' Array(MP, lon, lat, dx, dy) of each milepost label (dx, dy toward increasing MP)
Private mMpLabelIds As Collection       ' element IDs of the milepost label panels
Private mDomains As Object              ' layer name -> coded-value domains
Private mCollisionCounts As Object      ' collision type -> crashes
Private dCollision As Boolean           ' label each crash with its collision type

' drawing layout
Private dRadius As Double, dH As Double, dLight As Boolean, dGap As Double
Private dX0 As Double, dY As Double, dAnnotWidth As Double, dAnnotRight As Double
Private dRoadRgb As Long, dIntRgb As Long, dAuxRgb As Long, dCountyRgb As Long
Private dWantTable As Boolean, dWantColor As Boolean, dLabels As Boolean
Private dTableItems As Long
Private fXmin As Double, fXmax As Double, fYmin As Double, fYmax As Double, fHave As Boolean

' =====================================================================
' entry points
' =====================================================================
' Started by the listed macro VA_Crash_Map (module modCrashRun).
Public Sub CrashMapMain()
    Dim opts As Object, ok As Boolean
    mUnattended = False
    LogReset
    On Error GoTo Failed
    DgnInit
    mDgnPath = ActiveDesignFile.FullName
    LogMsg AppTitle() & " (build " & BUILD_DATE & ") | " & CREATED_BY
    Status "Loading Virginia counties..."
    LoadCounties
    Set opts = CollectOptions()
    If opts Is Nothing Then
        Status "Cancelled."
        Exit Sub
    End If
    Set mOpt = opts
    ok = RunMap()
    If ok Then FinishInteractive
    Exit Sub
Failed:
    ReportFailure Err.number, Err.description
End Sub

' Unattended run:  vba run [VACrashMap]VA_Crash_Map_Preset C:\path\preset.txt
' The file holds key=value lines (county, road, years, marker_ft, text_ft, theme, table, color,
' label_intersections, replace, output_dir, route, mp_from, mp_to, kml).  A result file
' "<preset>.result.txt" is written next to it; no dialogs are shown.
Public Sub VA_Crash_Map_Preset()
    Dim path As String, opts As Object, ok As Boolean, result As String, n As Long, d As String
    path = Trim$(KeyinArguments)
    If Left$(path, 1) = """" Then path = Mid$(path, 2, Len(path) - 2)
    mUnattended = True
    LogReset
    On Error GoTo Failed
    If Not FileExists(path) Then Fail "Preset file not found: " & path
    Set opts = ReadPreset(path)
    DgnInit
    mDgnPath = ActiveDesignFile.FullName
    LogMsg AppTitle() & " (build " & BUILD_DATE & ") | " & CREATED_BY & " | unattended preset " & path
    LoadCounties
    ValidateOptions opts, DefaultOutputDir()
    Set mOpt = opts
    ok = RunMap()
    If ok Then
        result = "OK" & vbCrLf & mSummary & vbCrLf & "RUN_DIR=" & mRunDir
        If OptBool(mOpt, "kml", False) Then result = result & vbCrLf & "KML=" & ExportKml(mRunDir)
    Else
        result = "ERROR" & vbCrLf & mSummary
    End If
    WriteResult path, result
    Exit Sub
Failed:
    n = Err.number: d = Err.description
    EndDrawing
    On Error Resume Next
    WriteResult path, "ERROR" & vbCrLf & d & vbCrLf & LogText()
End Sub

' Google Earth KML for a run folder:  vba run [VACrashMap]VA_Crash_Map_KML [folder]
Public Sub VA_Crash_Map_KML()
    Dim folder As String
    mUnattended = False
    LogReset
    folder = Trim$(KeyinArguments)
    If Left$(folder, 1) = """" Then folder = Mid$(folder, 2, Len(folder) - 2)
    If Len(folder) = 0 Then folder = BrowseFolder("Choose a crash-map run folder (run_...) or export folder")
    If Len(folder) = 0 Then Exit Sub
    CreateKmlInteractive folder
End Sub

Public Function AppTitle() As String
    AppTitle = APP_NAME & " v" & APP_VERSION & " (" & APP_EDITION & ")"
End Function

Private Sub WriteResult(ByVal presetPath As String, ByVal text As String)
    On Error Resume Next
    WriteTextFile presetPath & ".result.txt", text
End Sub

Private Function LogText() As String
    Dim v As Variant, s As String
    If gLog Is Nothing Then Exit Function
    For Each v In gLog
        s = s & v & vbCrLf
    Next
    LogText = s
End Function

Private Sub ReportFailure(ByVal number As Long, ByVal description As String)
    EndDrawing
    If number = ERR_CANCEL Then
        Status "Cancelled: " & description
        Exit Sub
    End If
    LogMsg "ERROR: " & description
    Status "Failed - " & description
    If Not mUnattended Then MsgBox description, vbExclamation, AppTitle()
End Sub

' Progress window (bar, percent, current step, Cancel) shown while the map is built.
Private Sub ProgressOpen()
    On Error GoTo Unavailable
    Set gProgress = NewForm("frmCrashProgress")
    If gProgress Is Nothing Then Exit Sub
    gProgress.Setup AppTitle()
    gProgress.Show vbModeless
    DoEvents
    Exit Sub
Unavailable:
    Set gProgress = Nothing
End Sub

Private Sub ProgressClose()
    On Error Resume Next
    If Not gProgress Is Nothing Then Unload gProgress
    Set gProgress = Nothing
End Sub

' Runs the whole map; returns False (after cleaning up) when it fails or is cancelled.
Private Function RunMap() As Boolean
    Dim n As Long, d As String
    On Error GoTo Failed
    mRunDir = "": mReportPath = "": mSummary = ""
    gCancelRequested = False
    gCancelEnabled = Not mUnattended Or OptBool(mOpt, "progress", False)
    If gCancelEnabled Then
        ProgressOpen
        Status "Starting...", 2
    End If
    PrefetchLayers
    mOutputRoot = PrepareOutputDir(CStr(mOpt("output_dir")))
    LogMsg "DGN: " & mDgnPath & " | model: " & gModel.name & " | 3D: " & gModel.Is3D & " | units: " & MasterUnitLabel()
    LogMsg "DGN GCS: " & GcsLabel()
    LogMsg "Export folder: " & mOutputRoot
    ResolveCounty
    ResolveRoute
    ResolveMileposts
    LoadIntersections
    ResolveSharedSections
    RequireRoadGeometry
    ResolveMileEnds
    ResolveMilepostLabels
    ResolveYears
    DownloadCrashes
    Summarize
    DrawAndExport
    gCancelEnabled = False
    ProgressClose
    RunMap = True
    Exit Function
Failed:
    n = Err.number: d = Err.description
    gCancelEnabled = False
    ProgressClose
    EndDrawing
    On Error Resume Next
    RollbackCreated
    On Error GoTo 0
    mSummary = d
    ReportFailure n, d
    RunMap = False
End Function

' =====================================================================
' options
' =====================================================================
Public Function DefaultOutputDir() As String
    Dim p1 As Long, p2 As Long, folder As String, base As String
    p1 = InStrRev(mDgnPath, "\")
    folder = Left$(mDgnPath, p1)
    base = Mid$(mDgnPath, p1 + 1)
    p2 = InStrRev(base, ".")
    If p2 > 1 Then base = Left$(base, p2 - 1)
    DefaultOutputDir = folder & base & "_VA_CrashGIS"
End Function

Public Function DefaultOptions() As Object
    Dim o As Object
    Set o = NewDict()
    o("county") = "": o("road") = "": o("years") = "all"
    o("marker_ft") = DEFAULT_MARKER_FT: o("text_ft") = DEFAULT_TEXT_FT
    o("theme") = THEME_DARK
    ' Form defaults: collision labels on, intersection labels off.
    o("table") = True: o("color") = True: o("label_intersections") = False: o("replace") = True
    o("label_collision") = True
    o("label_mileposts") = True: o("milepost_interval") = DEFAULT_MILEPOST_INTERVAL
    o("output_dir") = DefaultOutputDir()
    Set DefaultOptions = o
End Function

Public Function TryNumber(ByVal text As String, ByRef value As Double) As Boolean
    Dim i As Long, ch As String, dots As Long, digits As Long
    text = Trim$(text)
    If Len(text) = 0 Then Exit Function
    For i = 1 To Len(text)
        ch = Mid$(text, i, 1)
        If ch >= "0" And ch <= "9" Then
            digits = digits + 1
        ElseIf ch = "." Then
            dots = dots + 1
        ElseIf (ch = "-" Or ch = "+") And i = 1 Then
        Else
            Exit Function
        End If
    Next
    If digits = 0 Or dots > 1 Then Exit Function
    value = Val(text)
    TryNumber = True
End Function

Private Function OptText(ByVal o As Object, ByVal key As String, Optional ByVal dflt As String = "") As String
    If o.Exists(key) Then OptText = Trim$(ValText(o(key))) Else OptText = dflt
End Function

Private Function OptBool(ByVal o As Object, ByVal key As String, ByVal dflt As Boolean) As Boolean
    Dim s As String
    OptBool = dflt
    If Not o.Exists(key) Then Exit Function
    If VarType(o(key)) = vbBoolean Then OptBool = o(key): Exit Function
    s = LCase$(Trim$(ValText(o(key))))
    Select Case s
        Case "true", "1", "yes", "y", "on": OptBool = True
        Case "false", "0", "no", "n", "off": OptBool = False
        Case "": OptBool = dflt
        Case Else: Fail key & " must be True or False."
    End Select
End Function

' Normalizes an options dictionary in place; raises a readable error for bad input.
Public Sub ValidateOptions(ByVal o As Object, ByVal defaultOutput As String)
    Dim key As Variant, d As Double, s As String, dflt As Double, label As String
    For Each key In Array("county", "road")
        o(key) = OptText(o, CStr(key))
        If Len(o(key)) = 0 Then Fail "Enter a " & key & " before creating the map."
    Next
    o("years") = OptText(o, "years", "all")
    If Len(o("years")) = 0 Then o("years") = "all"
    ParseYears CStr(o("years")), Nothing
    For Each key In Array("marker_ft", "text_ft")
        dflt = IIf(key = "marker_ft", DEFAULT_MARKER_FT, DEFAULT_TEXT_FT)
        label = IIf(key = "marker_ft", "Marker radius", "Annotation height")
        s = OptText(o, CStr(key))
        If Len(s) = 0 Then
            d = dflt
        ElseIf Not TryNumber(s, d) Then
            Fail label & " must be a positive number in feet."
        End If
        If d <= 0 Then Fail label & " must be greater than zero."
        o(key) = d
    Next
    For Each key In Array("table", "color", "replace", "label_intersections", "label_mileposts")
        o(key) = OptBool(o, CStr(key), True)
    Next
    o("label_collision") = OptBool(o, "label_collision", False)
    s = OptText(o, "milepost_interval")
    If Len(s) = 0 Then
        d = DEFAULT_MILEPOST_INTERVAL
    ElseIf Not TryNumber(s, d) Then
        Fail "Milepost label interval must be a positive number of miles."
    End If
    If d < 0.1 Then Fail "Milepost label interval must be at least 0.1 mile."
    o("milepost_interval") = d
    s = OptText(o, "theme", THEME_DARK)
    If LCase$(Left$(s, 5)) = "light" Then s = THEME_LIGHT Else s = THEME_DARK
    o("theme") = s
    s = OptText(o, "output_dir")
    If Len(s) = 0 Then s = defaultOutput
    If Left$(s, 1) = """" And Right$(s, 1) = """" And Len(s) > 1 Then s = Mid$(s, 2, Len(s) - 2)
    o("output_dir") = s
    For Each key In Array("mp_from", "mp_to")
        s = OptText(o, CStr(key))
        If Len(s) > 0 Then
            If Not TryNumber(s, d) Then Fail key & " must be a milepost number or blank."
        End If
        o(key) = s
    Next
End Sub

' Used by the form: "" when the options are valid, otherwise the message to show.
Public Function CheckOptions(ByVal o As Object) As String
    On Error GoTo Bad
    ValidateOptions o, DefaultOutputDir()
    PrepareOutputDir CStr(o("output_dir"))
    Exit Function
Bad:
    CheckOptions = Err.description
End Function

Private Function PrepareOutputDir(ByVal path As String) As String
    Dim probe As String, f As Integer
    path = Trim$(path)
    If Len(path) < 3 Then Fail "Choose an export folder."
    If Right$(path, 1) = "\" And Len(path) > 3 Then path = Left$(path, Len(path) - 1)
    On Error GoTo Bad
    EnsureFolder path
    probe = path & "\.va-crash-write-test.tmp"
    f = FreeFile
    Open probe For Output As #f
    Close #f
    Kill probe
    PrepareOutputDir = path
    Exit Function
Bad:
    Fail "The export folder cannot be created or written: " & path & " (" & Err.description & ")"
End Function

Private Function ReadPreset(ByVal path As String) As Object
    Dim o As Object, lines() As String, i As Long, ln As String, p1 As Long
    Set o = NewDict()
    lines = Split(Replace(ReadTextFile(path), vbCr, ""), vbLf)
    For i = LBound(lines) To UBound(lines)
        ln = Trim$(lines(i))
        If Len(ln) > 0 And Left$(ln, 1) <> "#" And Left$(ln, 1) <> "'" Then
            p1 = InStr(ln, "=")
            If p1 > 1 Then o(LCase$(Trim$(Left$(ln, p1 - 1)))) = Trim$(Mid$(ln, p1 + 1))
        End If
    Next
    Set ReadPreset = o
End Function

' Years: "all", "2021-2023" or "2021, 2023".  available = Nothing only checks the syntax.
Private Function ParseYears(ByVal text As String, ByVal available As Collection) As Collection
    Dim out As New Collection, s As String, parts() As String, i As Long, a As Long, b As Long
    Dim wanted As Object, k As Variant, missing As String, have As Object, v As Variant
    s = LCase$(Replace(Trim$(text), " ", ""))
    If s = "all" Then
        If Not available Is Nothing Then Set out = available
        Set ParseYears = out
        Exit Function
    End If
    Set wanted = NewDict()
    If InStr(s, "-") > 0 Then
        parts = Split(s, "-")
        If UBound(parts) <> 1 Then Fail "Use 'all', a four-digit year range, or comma-separated years."
        If Not IsYear(parts(0)) Or Not IsYear(parts(1)) Then Fail "Use 'all', a four-digit year range, or comma-separated years."
        a = CLng(parts(0)): b = CLng(parts(1))
        If a > b Then Fail "The start year must not be after the end year."
        For i = a To b
            wanted(Format$(i, "0000")) = i
        Next
    Else
        parts = Split(s, ",")
        For i = LBound(parts) To UBound(parts)
            If Not IsYear(parts(i)) Then Fail "Use 'all', a four-digit year range, or comma-separated years."
            wanted(parts(i)) = CLng(parts(i))
        Next
    End If
    If wanted.Count = 0 Then Fail "Use 'all', a four-digit year range, or comma-separated years."
    If Not available Is Nothing Then
        Set have = NewDict()
        For Each v In available
            have(Format$(v, "0000")) = True
        Next
        For Each k In SortedKeys(wanted)
            If Not have.Exists(CStr(k)) Then missing = missing & IIf(Len(missing) > 0, ", ", "") & k
        Next
        If Len(missing) > 0 Then Fail "Requested years unavailable: " & missing & ". Available: " & JoinColl(available, ", ") & "."
    End If
    For Each k In SortedKeys(wanted)
        out.Add CLng(wanted(k))
    Next
    Set ParseYears = out
End Function

Private Function IsYear(ByVal s As String) As Boolean
    Dim i As Long
    If Len(s) <> 4 Then Exit Function
    For i = 1 To 4
        If Mid$(s, i, 1) < "0" Or Mid$(s, i, 1) > "9" Then Exit Function
    Next
    IsYear = True
End Function

' =====================================================================
' user interface (forms when present in the project, simple prompts otherwise)
' =====================================================================
Private Function NewForm(ByVal name As String) As Object
    On Error Resume Next
    Set NewForm = VBA.UserForms.Add(name)
    If Err.number <> 0 Then Set NewForm = Nothing: Err.Clear
End Function

Public Function CountyNames() As Variant
    Dim d As Object, c As Variant
    Set d = NewDict()
    For Each c In mCounties
        d(JText(c, "NAME")) = True
    Next
    CountyNames = SortedKeys(d)
End Function

Private Function RememberedKeys() As Variant
    ' County and road are remembered; years are not (the form always starts with "all").
    ' The two label check boxes are not remembered either: they always start at their defaults.
    RememberedKeys = Array("county", "road", "marker_ft", "text_ft", "table", "color", "replace")
End Function

' The form opens with the inputs of the last map (stored per Windows user).
Private Sub ApplyRemembered(ByVal o As Object)
    Dim k As Variant, s As String
    On Error Resume Next
    For Each k In RememberedKeys()
        s = GetSetting("VACrashMap", "LastRun", CStr(k), "")
        If Len(s) > 0 Then
            If VarType(o(k)) = vbBoolean Then o(k) = (LCase$(s) = "true") Else o(k) = s
        End If
    Next
End Sub

Private Sub Remember(ByVal o As Object)
    Dim k As Variant
    On Error Resume Next
    For Each k In RememberedKeys()
        SaveSetting "VACrashMap", "LastRun", CStr(k), ValText(o(k))
    Next
End Sub

Private Function CollectOptions() As Object
    Dim frm As Object, o As Object, info As String, msg As String, s As String, defaults As Object
    info = "Target: " & Mid$(mDgnPath, InStrRev(mDgnPath, "\") + 1) & "  |  model: " & gModel.name & "  |  " & GcsLabel()
    Set defaults = DefaultOptions()
    ApplyRemembered defaults
    Set frm = NewForm("frmCrashMap")
    If Not frm Is Nothing Then
        frm.Setup CountyNames(), defaults, info
        frm.Show vbModal
        If frm.Accepted Then
            Set CollectOptions = frm.Options
            Remember frm.Options
        End If
        Unload frm
        Exit Function
    End If
    ' ---- prompt fallback (module imported without the forms)
    Set o = defaults
    Do
        s = InputBox(info & vbCrLf & vbCrLf & "Virginia county:", AppTitle(), CStr(o("county")))
        If Len(s) = 0 Then Exit Function
        o("county") = s
        s = InputBox("Road (route number such as 72, or a street name):", AppTitle(), CStr(o("road")))
        If Len(s) = 0 Then Exit Function
        o("road") = s
        s = InputBox("Years ('all', 2021-2023 or 2021, 2023):", AppTitle(), CStr(o("years")))
        If Len(s) = 0 Then Exit Function
        o("years") = s
        s = InputBox("Crash marker radius (feet):", AppTitle(), ValText(o("marker_ft")))
        If Len(s) = 0 Then Exit Function
        o("marker_ft") = s
        s = InputBox("Annotation text height (feet):", AppTitle(), ValText(o("text_ft")))
        If Len(s) = 0 Then Exit Function
        o("text_ft") = s
        o("table") = (MsgBox("Draw the crash summary table?", vbYesNo + vbQuestion, AppTitle()) = vbYes)
        o("color") = (MsgBox("Color the crash markers by severity?", vbYesNo + vbQuestion, AppTitle()) = vbYes)
        o("label_intersections") = (MsgBox("Label the intersections?", vbYesNo + vbQuestion, AppTitle()) = vbYes)
        o("label_collision") = (MsgBox("Label each crash with its collision type?", vbYesNo + vbQuestion, AppTitle()) = vbYes)
        o("label_mileposts") = (MsgBox("Label mileposts on the map?", vbYesNo + vbQuestion, AppTitle()) = vbYes)
        If o("label_mileposts") Then o("milepost_interval") = InputBox("Milepost label interval (miles):", AppTitle(), "0.5")
        s = InputBox("Export folder:", AppTitle(), CStr(o("output_dir")))
        If Len(s) = 0 Then Exit Function
        o("output_dir") = s
        msg = CheckOptions(o)
        If Len(msg) = 0 Then Exit Do
        MsgBox msg, vbExclamation, AppTitle()
    Loop
    Remember o
    Set CollectOptions = o
End Function

Private Function AskYesNo(ByVal question As String) As Boolean
    If mUnattended Then AskYesNo = True: Exit Function
    AskYesNo = (MsgBox(question, vbYesNo + vbQuestion, AppTitle()) = vbYes)
End Function

' Returns the selected 1-based indices; raises ERR_CANCEL when nothing is chosen.
Private Function ChooseItems(ByVal question As String, ByVal items As Collection, ByVal multi As Boolean) As Collection
    Dim frm As Object, out As New Collection, s As String, parts() As String, i As Long, n As Long, listing As String, v As Variant
    Set frm = NewForm("frmCrashPick")
    If Not frm Is Nothing Then
        frm.Setup question, items, multi
        frm.Show vbModal
        If frm.Accepted Then Set out = frm.Picked
        Unload frm
    Else
        i = 0
        For Each v In items
            i = i + 1
            If Len(listing) < 700 Then listing = listing & "[" & i & "] " & Left$(CStr(v), 80) & vbCrLf
        Next
        s = InputBox(question & vbCrLf & vbCrLf & listing & vbCrLf & IIf(multi, "Enter the numbers, separated by commas:", "Enter one number:"), AppTitle(), "1")
        parts = Split(Replace(s, " ", ""), ",")
        For i = LBound(parts) To UBound(parts)
            n = CLng(Val(parts(i)))
            If n >= 1 And n <= items.Count Then out.Add n
        Next
    End If
    If out.Count = 0 Then Err.Raise ERR_CANCEL, "VA Crash Map", "no selection was made."
    Set ChooseItems = out
End Function

' Blank text means the start / end of the route's LRS range in the county.
Private Sub ParseMilepostRange(ByVal FromText As String, ByVal ToText As String, ByVal lo As Double, ByVal hi As Double, _
                               ByRef a As Double, ByRef b As Double)
    a = lo: b = hi
    If Len(Trim$(FromText)) > 0 Then
        If Not TryNumber(FromText, a) Then Fail "From milepost must be a number (route range MP " & Fx(lo, 2) & " - " & Fx(hi, 2) & ")."
    End If
    If Len(Trim$(ToText)) > 0 Then
        If Not TryNumber(ToText, b) Then Fail "To milepost must be a number (route range MP " & Fx(lo, 2) & " - " & Fx(hi, 2) & ")."
    End If
    If a > b Then Fail "From milepost " & Fx(a, 2) & " is greater than To milepost " & Fx(b, 2) & "."
    If b < lo - MP_TOLERANCE Or a > hi + MP_TOLERANCE Then
        Fail "MP " & Fx(a, 2) & " - " & Fx(b, 2) & " is outside the route's LRS range MP " & Fx(lo, 2) & " - " & Fx(hi, 2) & " in this county."
    End If
    If a < lo Then a = lo
    If b > hi Then b = hi
End Sub

' Used by the milepost form: "" when valid.
Public Function CheckMilepostRange(ByVal FromText As String, ByVal ToText As String, ByVal lo As Double, ByVal hi As Double) As String
    Dim a As Double, b As Double
    On Error GoTo Bad
    ParseMilepostRange FromText, ToText, lo, hi, a, b
    Exit Function
Bad:
    CheckMilepostRange = Err.description
End Function

Private Sub AskMilepostRange(ByVal question As String, ByVal lo As Double, ByVal hi As Double, ByRef a As Double, ByRef b As Double)
    Dim frm As Object, s1 As String, s2 As String, msg As String
    Set frm = NewForm("frmCrashMP")
    If Not frm Is Nothing Then
        frm.Setup question, lo, hi
        frm.Show vbModal
        If Not frm.Accepted Then
            Unload frm
            Err.Raise ERR_CANCEL, "VA Crash Map", "milepost range not chosen."
        End If
        s1 = frm.FromText: s2 = frm.ToText
        Unload frm
        ParseMilepostRange s1, s2, lo, hi, a, b
        Exit Sub
    End If
    Do
        s1 = InputBox(question & vbCrLf & vbCrLf & "FROM milepost:", AppTitle() & " - Mileposts", Fx(lo, 2))
        If Len(s1) = 0 Then Err.Raise ERR_CANCEL, "VA Crash Map", "milepost range not chosen."
        s2 = InputBox(question & vbCrLf & vbCrLf & "TO milepost:", AppTitle() & " - Mileposts", Fx(hi, 2))
        If Len(s2) = 0 Then Err.Raise ERR_CANCEL, "VA Crash Map", "milepost range not chosen."
        msg = CheckMilepostRange(s1, s2, lo, hi)
        If Len(msg) = 0 Then Exit Do
        MsgBox msg, vbExclamation, AppTitle()
    Loop
    ParseMilepostRange s1, s2, lo, hi, a, b
End Sub

Public Function BrowseFolder(ByVal title As String) As String
    Dim sh As Object, f As Object
    On Error Resume Next
    Set sh = CreateObject("Shell.Application")
    Set f = sh.BrowseForFolder(0, title, &H51)
    If Not f Is Nothing Then BrowseFolder = f.Self.path
End Function

Private Sub FinishInteractive()
    Dim msg As String, r As VbMsgBoxResult, kml As String
    msg = mSummary & vbCrLf & vbCrLf & "Full report and GIS package:" & vbCrLf & mRunDir & vbCrLf & vbCrLf & _
          "Create Google Earth KML files (drawing colors) for this map now?"
    r = MsgBox(msg, vbYesNoCancel + vbInformation, AppTitle())
    If r = vbYes Then
        kml = CreateKmlInteractive(mRunDir)
    End If
    If r <> vbCancel Then
        If MsgBox("Open the export folder?", vbYesNo + vbQuestion, AppTitle()) = vbYes Then
            On Error Resume Next
            Shell "explorer.exe """ & IIf(Len(kml) > 0, kml, mRunDir) & """", vbNormalFocus
        End If
    End If
End Sub

' =====================================================================
' county
' =====================================================================
' (A Function so it is not listed as a runnable macro.)
Public Function LoadCounties() As Long
    Dim feats As Collection, f As Variant
    Set mJurisMeta = LayerMeta(URL_JURIS)
    RequireFields mJurisMeta, Array("NAME", "NAMELSAD", "JURISTYPE", "JURIS_CODE", "STCOFIPS"), "Jurisdiction layer"
    Set feats = QueryAll(URL_JURIS, mJurisMeta, "JURISTYPE='CO'", "NAME,NAMELSAD,JURIS_CODE,STCOFIPS", False)
    Set mCounties = New Collection
    For Each f In feats
        mCounties.Add f("attributes")
    Next
    If mCounties.Count = 0 Then Fail "The Virginia jurisdiction layer returned no counties."
    LoadCounties = mCounties.Count
End Function

Private Sub ResolveCounty()
    Dim key As String, cands As New Collection, exact As New Collection, c As Variant, labels As New Collection
    Dim feats As Collection, f As Variant, g As Object, r As Variant, ring As Variant, n As Long
    Status "Resolving county and route...", 5
    key = Trim$(Replace(UCase$(CStr(mOpt("county"))), " COUNTY", ""))
    For Each c In mCounties
        If InStr(UCase$(JText(c, "NAME")), key) > 0 Then cands.Add c
        If UCase$(JText(c, "NAME")) = key Then exact.Add c
    Next
    If cands.Count = 0 Then Fail "No Virginia county matched '" & mOpt("county") & "'."
    If exact.Count = 1 Then Set cands = exact
    If cands.Count > 1 Then
        If mUnattended Then Fail "Several counties matched '" & mOpt("county") & "'; use the exact county name."
        For Each c In cands
            labels.Add JText(c, "NAMELSAD") & " (VDOT code " & JText(c, "JURIS_CODE") & ", FIPS " & JText(c, "STCOFIPS") & ")"
        Next
        Set mCounty = cands(ChooseItems("Several counties matched. Select one:", labels, False)(1))
    Else
        Set mCounty = cands(1)
    End If
    mCode = Right$("000" & JText(mCounty, "JURIS_CODE"), 3)
    If Len(JText(mCounty, "JURIS_CODE")) > 3 Then mCode = JText(mCounty, "JURIS_CODE")
    mCountyName = JText(mCounty, "NAMELSAD")
    LogMsg "County: " & mCountyName & " | VDOT jurisdiction code " & mCode & " | FIPS " & JText(mCounty, "STCOFIPS")
    Set mRings = CountyRings(mCounty)
    SetCounty mRings
End Sub

' County polygon rings (cached per county: the form's route list and the map both need them).
Private Function CountyRings(ByVal county As Object) As Collection
    Dim feats As Collection, f As Variant, g As Object, r As Variant, ring As Variant, rings As New Collection, code As String
    code = JText(county, "JURIS_CODE")
    If mRingCache Is Nothing Then Set mRingCache = NewDict()
    If mRingCache.Exists(code) Then
        Set CountyRings = mRingCache(code)
        Exit Function
    End If
    Set feats = QueryAll(URL_JURIS, mJurisMeta, "JURISTYPE='CO' AND JURIS_CODE=" & SqlStr(code), "NAME", True)
    For Each f In feats
        Set g = JO(f, "geometry")
        If Not g Is Nothing Then
            If Not JO(g, "rings") Is Nothing Then
                For Each r In JO(g, "rings")
                    ring = CloseRing(PathFromJson(r))
                    If PathCount(ring) < 4 Then Fail "County boundary contains an invalid ring."
                    rings.Add ring
                Next
            End If
        End If
    Next
    If rings.Count = 0 Then Fail "County boundary has no polygon rings."
    Set mRingCache(code) = rings
    Set CountyRings = rings
End Function

' =====================================================================
' county route list (fills the form's Road box as soon as a county is picked)
' =====================================================================
Private Function RouteClassRank(ByVal cls As String) As Long
    Select Case cls
        Case "IS", "I": RouteClassRank = 0
        Case "US": RouteClassRank = 1
        Case "SR", "VA": RouteClassRank = 2
        Case "SC": RouteClassRank = 3
        Case Else: RouteClassRank = 4
    End Select
End Function

' "R-VA   US00058" / "R-VA095SC00700" -> class and number of an LRS base route name.
Private Function ParseBaseName(ByVal base As String, ByRef cls As String, ByRef num As String) As Boolean
    Dim s As String, i As Long, j As Long
    s = UCase$(base)
    If Left$(s, 4) <> "R-VA" Or Len(s) < 9 Then Exit Function
    i = 8
    Do While i <= Len(s)
        If Not IsLetter(Mid$(s, i, 1)) Then Exit Do
        i = i + 1
    Loop
    If i = 8 Or i - 8 > 4 Then Exit Function
    j = i
    Do While j <= Len(s)
        If Not IsDigit(Mid$(s, j, 1)) Then Exit Do
        j = j + 1
    Loop
    If j = i Or j <= Len(s) Then Exit Function
    cls = Mid$(s, 8, i - 8)
    num = NumText(Val(Mid$(s, i, j - i)))
    ParseBaseName = True
End Function

' Generalized county polygon as an ArcGIS spatial filter (at most ~1500 vertices per ring).
Private Function CountyPolygonFilter(ByVal rings As Collection) As Object
    Dim d As Object, r As Variant, n As Long, i As Long, stepBy As Long, firstRing As Boolean
    SbReset
    SbAdd "{""rings"":["
    firstRing = True
    For Each r In rings
        n = PathCount(r)
        stepBy = (n \ 1500) + 1
        If Not firstRing Then SbAdd ","
        firstRing = False
        SbAdd "["
        For i = 0 To n - 2 Step stepBy
            SbAdd "[" & Fx(r(i, 0), 6) & "," & Fx(r(i, 1), 6) & "],"
        Next
        SbAdd "[" & Fx(r(0, 0), 6) & "," & Fx(r(0, 1), 6) & "]]"
    Next
    SbAdd "],""spatialReference"":{""wkid"":4326}}"
    Set d = NewDict()
    d("geometry") = SbText()
    d("geometryType") = "esriGeometryPolygon"
    d("inSR") = "4326"
    d("spatialRel") = "esriSpatialRelIntersects"
    Set CountyPolygonFilter = d
End Function

' Every VDOT LRS route in the county (ramps excluded), as sorted display texts for the Road box:
' interstates, US routes, state routes, then secondary routes by number.
Public Function CountyRouteList(ByVal countyName As String) As Collection
    Dim out As New Collection, c As Variant, county As Object, code As String, rings As Collection, pass As Long
    Dim feats As Collection, f As Variant, a As Object, name As String, base As String, grp As Object, groups As Object
    Dim k As Variant, v As Variant, cls As String, num As String, shortLabel As String, street As String, display As String
    Dim sortKeys As Object, rank As Long, numVal As Double, where As String
    Set CountyRouteList = out
    If mCounties Is Nothing Then Exit Function
    For Each c In mCounties
        If StrComp(JText(c, "NAME"), Trim$(countyName), vbTextCompare) = 0 Then Set county = c
    Next
    If county Is Nothing Then Exit Function
    code = Right$("000" & JText(county, "JURIS_CODE"), 3)
    Set rings = CountyRings(county)
    If mRouteMeta Is Nothing Then Set mRouteMeta = LayerMeta(URL_ROUTES)
    Set groups = NewDict()
    For pass = 1 To 2
        If pass = 1 Then
            ' routes owned by the county (secondary system)
            Set feats = QueryAll(URL_ROUTES, mRouteMeta, "RTE_JURIS_CD=" & SqlStr(code), _
                                 "RTE_NM,RTE_COMMON_NM,RTE_STREET_NM,RTE_OPPOSITE_DIRECTION_RTE_NM", False)
        Else
            ' statewide routes (interstate / primary) that pass through the county
            where = "(RTE_JURIS_CD IS NULL OR RTE_JURIS_CD='' OR RTE_JURIS_CD='000')"
            Set feats = QueryAll(URL_ROUTES, mRouteMeta, where, _
                                 "RTE_NM,RTE_COMMON_NM,RTE_STREET_NM,RTE_OPPOSITE_DIRECTION_RTE_NM", False, CountyPolygonFilter(rings))
        End If
        For Each f In feats
            Set a = f("attributes")
            name = JText(a, "RTE_NM")
            If Len(name) > 0 And InStr(1, name, "RMP", vbTextCompare) = 0 Then
                base = Trim$(name)
                Select Case Right$(base, 2)
                    Case "NB", "SB", "EB", "WB": base = Left$(base, Len(base) - 2)
                End Select
                If Not groups.Exists(base) Then
                    Set grp = NewDict()
                    Set grp("names") = NewDict(): Set grp("common") = NewDict(): Set grp("street") = NewDict()
                    Set groups(base) = grp
                End If
                Set grp = groups(base)
                grp("names")(name) = True
                If Len(JText(a, "RTE_OPPOSITE_DIRECTION_RTE_NM")) > 0 Then grp("names")(JText(a, "RTE_OPPOSITE_DIRECTION_RTE_NM")) = True
                If Len(JText(a, "RTE_COMMON_NM")) > 0 Then grp("common")(JText(a, "RTE_COMMON_NM")) = True
                If Len(JText(a, "RTE_STREET_NM")) > 0 Then grp("street")(JText(a, "RTE_STREET_NM")) = True
            End If
        Next
        DoEvents
    Next
    If groups.Count > 0 Then WarmCounty rings, JText(county, "JURIS_CODE"), groups(groups.Keys()(0))("names").Keys
    Set mRouteChoices = NewDict()
    mRouteChoicesCode = JText(county, "JURIS_CODE")
    Set sortKeys = NewDict()
    For Each k In groups.Keys
        Set grp = groups(k)
        shortLabel = "": rank = 5: numVal = 0
        For Each v In SortedKeys(grp("common"))
            If ParseNumberedName(CStr(v), cls, num) Then
                shortLabel = cls & "-" & num
                rank = RouteClassRank(cls): numVal = Val(num)
                Exit For
            End If
        Next
        If Len(shortLabel) = 0 Then
            If ParseBaseName(CStr(k), cls, num) Then
                shortLabel = cls & "-" & num
                rank = RouteClassRank(cls): numVal = Val(num)
            ElseIf grp("common").Count > 0 Then
                shortLabel = StripParenSuffix(CStr(SortedKeys(grp("common"))(0)))
            Else
                shortLabel = CollapseSpaces(CStr(k))
            End If
        End If
        street = Left$(JoinKeys(grp("street"), "; "), 48)
        display = shortLabel
        If Len(street) > 0 And StrComp(street, shortLabel, vbTextCompare) <> 0 Then display = display & "  -  " & street
        If mRouteChoices.Exists(display) Then display = display & "  [" & CollapseSpaces(CStr(k)) & "]"
        mRouteChoices(display) = Array(CStr(k), SortedKeys(grp("names")), shortLabel)
        sortKeys(rank & Format$(numVal, "0000000") & UCase$(display)) = display
    Next
    For Each k In SortedKeys(sortKeys)
        out.Add CStr(sortKeys(k))
    Next
End Function

Private Function CloseRing(ByVal ring As Variant) As Variant
    Dim n As Long, a() As Double, i As Long
    n = PathCount(ring)
    If n < 3 Then CloseRing = ring: Exit Function
    If ring(0, 0) = ring(n - 1, 0) And ring(0, 1) = ring(n - 1, 1) Then CloseRing = ring: Exit Function
    ReDim a(0 To n, 0 To 2)
    For i = 0 To n - 1
        a(i, 0) = ring(i, 0): a(i, 1) = ring(i, 1): a(i, 2) = ring(i, 2)
    Next
    a(n, 0) = ring(0, 0): a(n, 1) = ring(0, 1): a(n, 2) = ring(0, 2)
    CloseRing = a
End Function

Private Function EnvelopeExtra(ByVal xmin As Double, ByVal ymin As Double, ByVal xmax As Double, ByVal ymax As Double, _
                               ByVal withM As Boolean) As Object
    Dim d As Object
    Set d = NewDict()
    d("geometry") = "{""xmin"":" & NumText(xmin) & ",""ymin"":" & NumText(ymin) & ",""xmax"":" & NumText(xmax) & _
                    ",""ymax"":" & NumText(ymax) & ",""spatialReference"":{""wkid"":4326}}"
    d("geometryType") = "esriGeometryEnvelope"
    d("inSR") = "4326"
    d("spatialRel") = "esriSpatialRelIntersects"
    If withM Then d("returnM") = "true"
    Set EnvelopeExtra = d
End Function

Private Function SpatialExtra(Optional ByVal withM As Boolean = False) As Object
    Set SpatialExtra = EnvelopeExtra(cxmin, cymin, cxmax, cymax, withM)
End Function

Private Sub RingsBox(ByVal rings As Collection, ByRef xmin As Double, ByRef ymin As Double, ByRef xmax As Double, ByRef ymax As Double)
    Dim r As Variant, i As Long
    xmin = 1E+300: ymin = 1E+300: xmax = -1E+300: ymax = -1E+300
    For Each r In rings
        For i = 0 To PathCount(r) - 1
            If r(i, 0) < xmin Then xmin = r(i, 0)
            If r(i, 0) > xmax Then xmax = r(i, 0)
            If r(i, 1) < ymin Then ymin = r(i, 1)
            If r(i, 1) > ymax Then ymax = r(i, 1)
        Next
    Next
End Sub

' Called by the form when a route is picked from the Road list: its geometry and its LRS edges are
' requested right away, so they are usually already here when Create Map is clicked.
Public Function PrefetchRoute(ByVal countyName As String, ByVal roadText As String) As Boolean
    Dim choice As Variant, v As Variant, listed As String, c As Variant, county As Object, names As New Collection
    Dim xmin As Double, ymin As Double, xmax As Double, ymax As Double, extra As Object, emeta As Object
    On Error Resume Next
    If mRouteChoices Is Nothing Or mCounties Is Nothing Then Exit Function
    If Not mRouteChoices.Exists(roadText) Then Exit Function
    For Each c In mCounties
        If StrComp(JText(c, "NAME"), Trim$(countyName), vbTextCompare) = 0 Then Set county = c
    Next
    If county Is Nothing Then Exit Function
    If JText(county, "JURIS_CODE") <> mRouteChoicesCode Then Exit Function
    RingsBox CountyRings(county), xmin, ymin, xmax, ymax
    choice = mRouteChoices(roadText)
    For Each v In choice(1)
        listed = listed & IIf(Len(listed) > 0, ",", "") & SqlStr(CStr(v))
        names.Add CStr(v)
    Next
    Set extra = EnvelopeExtra(xmin, ymin, xmax, ymax, True)
    QueryPrefetch URL_ROUTES, LayerMeta(URL_ROUTES), "RTE_NM IN (" & listed & ")", ROUTE_FIELDS, True, extra
    Set emeta = LayerMeta(URL_ROUTE_EDGES)
    If Not emeta Is Nothing And names.Count <= 50 Then
        QueryPrefetch URL_ROUTE_EDGES, emeta, "RTE_NM IN (" & InList(names, 1, names.Count, True) & ")", EdgeFields(emeta), True, extra
    End If
    PrefetchRoute = (Err.number = 0)
End Function

' The first request to VDOT's route-edge layer in a county takes the server 20-50 seconds; later
' ones take about one.  This sends that first request in the background as soon as the county is
' known (while the form is still being filled in), so the map itself does not wait for it.
Private Sub WarmCounty(ByVal rings As Collection, ByVal code As String, ByVal names As Variant)
    Dim xmin As Double, ymin As Double, xmax As Double, ymax As Double, p As Object, v As Variant, listed As String
    On Error Resume Next
    RingsBox rings, xmin, ymin, xmax, ymax
    For Each v In names
        listed = listed & IIf(Len(listed) > 0, ",", "") & SqlStr(CStr(v))
    Next
    Set p = EnvelopeExtra(xmin, ymin, xmax, ymax, True)
    p("where") = "RTE_NM IN (" & listed & ")"
    p("outFields") = "RTE_NM"
    p("returnGeometry") = "true"
    p("outSR") = "4326"
    HttpWarm "edges|" & code, URL_ROUTE_EDGES & "/query", p
End Sub

Private Function EdgeFields(ByVal meta As Object) As String
    EdgeFields = "RTE_NM,FROM_INTERSECTION_ID,TO_INTERSECTION_ID,STREET_NM"
    If meta("_fields").Exists("MASTER_RTE_NM") And meta("_fields").Exists("TRANSPORT_EDGE_ID") Then EdgeFields = EdgeFields & ",MASTER_RTE_NM,TRANSPORT_EDGE_ID"
End Function

' Start the selected route's edge download now; it runs while the milepost window is open.
Private Sub PrefetchEdges()
    Dim meta As Object, i As Long, last As Long
    On Error Resume Next
    Set meta = LayerMeta(URL_ROUTE_EDGES)
    If meta Is Nothing Then Exit Sub
    i = 1
    Do While i <= mRteNames.Count
        last = i + 49
        If last > mRteNames.Count Then last = mRteNames.Count
        QueryPrefetch URL_ROUTE_EDGES, meta, "RTE_NM IN (" & InList(mRteNames, i, last, True) & ")", EdgeFields(meta), True, SpatialExtra(True)
        i = last + 1
    Loop
End Sub

' =====================================================================
' route
' =====================================================================
' "700", "Rt. 700", "SR-72", "I 81" -> route number; -1 when the input is a street name.
Private Function RouteNumber(ByVal text As String) As Long
    Dim s As String, pre As Variant, rest As String, i As Long, ok As Boolean
    RouteNumber = -1
    s = UCase$(Trim$(text))
    For Each pre In Array("ROUTE", "RTE", "RT", "SR", "SC", "VA", "US", "I", "")
        If Left$(s, Len(pre)) = pre Then
            rest = Mid$(s, Len(pre) + 1)
            Do While Len(rest) > 0
                Select Case Left$(rest, 1)
                    Case " ", "-", ".", vbTab: rest = Mid$(rest, 2)
                    Case Else: Exit Do
                End Select
            Loop
            ok = (Len(rest) > 0 And Len(rest) <= 6)
            For i = 1 To Len(rest)
                If Mid$(rest, i, 1) < "0" Or Mid$(rest, i, 1) > "9" Then ok = False: Exit For
            Next
            If ok Then RouteNumber = CLng(rest): Exit Function
        End If
    Next
End Function

Private Sub ResolveRoute()
    Dim rm As Object, where As String, nm As String, num As Long, feats As Collection, f As Variant
    Dim a As Object, g As Object, raw As Collection, clipped As Collection, pth As Variant, base As String, name As String
    Dim grp As Object, lo As Double, hi As Double, old As Variant, k As Variant, labels As Collection, sel As Collection
    Dim Picked As Collection, v As Variant, names As Object, commons As Object, want As String, choice As Variant, listed As String
    mRoadIn = CStr(mOpt("road"))
    mFromList = False
    Set rm = LayerMeta(URL_ROUTES)
    RequireFields rm, Array("RTE_NBR", "RTE_NM", "RTE_COMMON_NM", "RTE_JURIS_CD", "RTE_STREET_NM", _
                            "RTE_OPPOSITE_DIRECTION_RTE_NM", "RTE_DIRECTION_CD", "RTE_RAMP_CD"), "Route layer"
    If Not mRouteChoices Is Nothing Then
        If mRouteChoices.Exists(mRoadIn) And mRouteChoicesCode = JText(mCounty, "JURIS_CODE") Then
            ' picked from the county's route list: use exactly that LRS route
            choice = mRouteChoices(mRoadIn)
            For Each v In choice(1)
                listed = listed & IIf(Len(listed) > 0, ",", "") & SqlStr(CStr(v))
            Next
            where = "RTE_NM IN (" & listed & ")"
            mRoadIn = CStr(choice(2))
            mFromList = True
        End If
    End If
    num = RouteNumber(mRoadIn)
    If mFromList Then
        ' where is already set
    ElseIf num >= 0 Then
        where = "RTE_NBR=" & num
    Else
        nm = UCase$(Trim$(mRoadIn))
        where = "(UPPER(RTE_STREET_NM) LIKE " & SqlStr("%" & nm & "%") & " OR UPPER(RTE_COMMON_NM) LIKE " & SqlStr("%" & nm & "%") & ")"
    End If
    If Not mFromList Then
        where = where & " AND (RTE_JURIS_CD=" & SqlStr(mCode) & " OR RTE_JURIS_CD IS NULL OR RTE_JURIS_CD='' OR RTE_JURIS_CD='000')"
    End If
    Status "Finding VDOT LRS route '" & mRoadIn & "'...", 10
    Set feats = QueryAll(URL_ROUTES, rm, where, ROUTE_FIELDS, True, SpatialExtra(True))
    Set mGroups = NewDict()
    For Each f In feats
        Set a = f("attributes")
        Set g = JO(f, "geometry")
        Set raw = New Collection
        If Not g Is Nothing Then
            If Not JO(g, "paths") Is Nothing Then
                For Each pth In JO(g, "paths")
                    If pth.Count >= 2 Then raw.Add PathFromJson(pth)
                Next
            End If
        End If
        Set clipped = ClipPathsToCounty(raw)
        If clipped.Count > 0 Then
            name = JText(a, "RTE_NM")
            If Len(name) = 0 Then Fail "Route feature is missing RTE_NM."
            base = Trim$(name)
            Select Case Right$(base, 2)
                Case "NB", "SB", "EB", "WB": base = Left$(base, Len(base) - 2)
            End Select
            If Not mGroups.Exists(base) Then
                Set grp = NewDict()
                Set grp("names") = NewDict(): Set grp("common") = NewDict(): Set grp("street") = NewDict()
                Set grp("paths") = New Collection: Set grp("raw") = New Collection: Set grp("measures") = NewDict()
                Set mGroups(base) = grp
            End If
            Set grp = mGroups(base)
            grp("names")(name) = True
            If Len(JText(a, "RTE_OPPOSITE_DIRECTION_RTE_NM")) > 0 Then grp("names")(JText(a, "RTE_OPPOSITE_DIRECTION_RTE_NM")) = True
            grp("common")(JText(a, "RTE_COMMON_NM")) = True
            If Len(JText(a, "RTE_STREET_NM")) > 0 Then grp("street")(JText(a, "RTE_STREET_NM")) = True
            For Each pth In clipped
                grp("paths").Add pth
            Next
            For Each pth In raw
                grp("raw").Add pth
            Next
            If PathMeasureRange(raw, lo, hi) Then
                If grp("measures").Exists(name) Then
                    old = grp("measures")(name)
                    If old(0) < lo Then lo = old(0)
                    If old(1) > hi Then hi = old(1)
                End If
                grp("measures")(name) = Array(lo, hi)
            End If
        End If
        DoEvents
    Next
    If mGroups.Count = 0 Then Fail "No VDOT LRS route matching '" & mRoadIn & "' was found inside " & mCountyName & "."

    Set mKeys = New Collection
    If mGroups.Count > 1 Then
        Set labels = New Collection
        Set Picked = New Collection
        For Each k In SortedKeys(mGroups)
            Picked.Add CStr(k)
            labels.Add CollapseSpaces(CStr(k)) & " | " & Left$(JoinKeys(mGroups(k)("common"), "; "), 60) & " | " & _
                       Left$(JoinKeys(mGroups(k)("street"), "; "), 50)
        Next
        If mUnattended Then
            want = UCase$(OptText(mOpt, "route"))
            If Len(want) = 0 Then Fail "'" & mRoadIn & "' matched several VDOT routes; add route=<text> to the preset. Matches: " & JoinColl(labels, " ; ")
            For Each v In Picked
                If InStr(UCase$(CStr(v)), want) > 0 Or InStr(UCase$(JoinKeys(mGroups(CStr(v))("common"), "; ")), want) > 0 Then mKeys.Add CStr(v)
            Next
            If mKeys.Count = 0 Then Fail "Preset route '" & want & "' matched none of: " & JoinColl(labels, " ; ")
        Else
            Set sel = ChooseItems("'" & mRoadIn & "' matched several VDOT routes in " & mCountyName & _
                                  ". Select the intended route(s) (Ctrl/Shift for multiple):", labels, True)
            For Each v In sel
                mKeys.Add Picked(CLng(v))
            Next
        End If
    Else
        k = mGroups.Keys()(0)
        If Not mFromList Then
            If Not AskYesNo("Use VDOT route " & CollapseSpaces(CStr(k)) & " (" & JoinKeys(mGroups(k)("common"), "; ") & ") in " & mCountyName & "?") Then
                Err.Raise ERR_CANCEL, "VA Crash Map", "route not confirmed."
            End If
        End If
        mKeys.Add CStr(k)
    End If
    Set names = NewDict(): Set commons = NewDict()
    For Each k In mKeys
        For Each v In mGroups(k)("names").Keys
            names(CStr(v)) = True
        Next
        For Each v In mGroups(k)("common").Keys
            If Len(CStr(v)) > 0 Then commons(CStr(v)) = True
        Next
    Next
    Set mRteNames = New Collection
    For Each v In SortedKeys(names)
        mRteNames.Add CStr(v)
    Next
    mRoadLabel = JoinKeys(commons, "; ")
    If Len(mRoadLabel) = 0 Then mRoadLabel = mRoadIn
    LogMsg "Route(s): " & mRoadLabel & " | RTE_NM filter: " & JoinColl(mRteNames, ", ")
    PrefetchEdges
End Sub

' =====================================================================
' mileposts (VDOT LRS measures of the selected route inside the county)
' =====================================================================
Private Sub ResolveMileposts()
    Dim k As Variant, v As Variant, r As Variant, lo As Double, hi As Double, first As Boolean, lines As String
    Dim a As Double, b As Double, anyPath As Boolean, m As Collection
    Set mLrs = NewDict()
    For Each k In mKeys
        For Each v In mGroups(k)("measures").Keys
            mLrs(CStr(v)) = mGroups(k)("measures")(v)
        Next
    Next
    mMpApplied = False
    mMpLabel = "All mileposts"
    If mLrs.Count = 0 Then
        WarnMsg "The selected VDOT route has no LRS measures; the full route in the county is mapped."
        Exit Sub
    End If
    first = True
    For Each v In SortedKeys(mLrs)
        r = mLrs(v)
        If first Then
            lo = r(0): hi = r(1): first = False
        Else
            If r(0) < lo Then lo = r(0)
            If r(1) > hi Then hi = r(1)
        End If
        lines = lines & IIf(Len(lines) > 0, vbCrLf, "") & CollapseSpaces(CStr(v)) & ": MP " & Fx(r(0), 2) & " - " & Fx(r(1), 2)
    Next
    LogMsg "VDOT LRS mileposts in " & mCountyName & ": " & Replace(lines, vbCrLf, "; ")
    If mUnattended Then
        ParseMilepostRange OptText(mOpt, "mp_from"), OptText(mOpt, "mp_to"), lo, hi, a, b
    Else
        AskMilepostRange "VDOT LRS mileposts for " & mRoadLabel & " in " & mCountyName & ":" & vbCrLf & vbCrLf & lines & vbCrLf & vbCrLf & _
                         "Enter the milepost range to map (defaults are the full route in the county).", lo, hi, a, b
    End If
    If a > lo + MP_TOLERANCE Or b < hi - MP_TOLERANCE Then
        mMpApplied = True: mMpFrom = a: mMpTo = b
        mMpLabel = "MP " & Fx(a, 2) & " - " & Fx(b, 2)
        For Each k In mKeys
            Set m = ClipPathsToCounty(ClipPathsToMeasures(mGroups(k)("raw"), a, b))
            Set mGroups(k)("paths") = m
            If m.Count > 0 Then anyPath = True
        Next
        ' (a range that lies wholly on a shared road section is checked later, in RequireRoadGeometry)
    Else
        mMpLabel = "All mileposts (MP " & Fx(lo, 2) & " - " & Fx(hi, 2) & ")"
    End If
    LogMsg "Milepost range: " & mMpLabel
End Sub

Private Function MilepostWhere() As String
    If Not mMpApplied Then Exit Function
    MilepostWhere = CRASH_MILEPOST_FIELD & " >= " & Fx(mMpFrom - MP_TOLERANCE, 4) & " AND " & _
                    CRASH_MILEPOST_FIELD & " <= " & Fx(mMpTo + MP_TOLERANCE, 4)
End Function

' =====================================================================
' intersections
' =====================================================================
Private Function IsLetter(ByVal ch As String) As Boolean
    IsLetter = (ch >= "A" And ch <= "Z")
End Function

Private Function IsDigit(ByVal ch As String) As Boolean
    IsDigit = (ch >= "0" And ch <= "9")
End Function

Private Function IsDir(ByVal ch As String) As Boolean
    IsDir = (ch = "N" Or ch = "E" Or ch = "S" Or ch = "W")
End Function

' "SR-72N (Scott Cnty)" -> class SR, number 72.  Mirrors ^([A-Z]{1,4})-0*(\d+)([NESW](/[NESW])?)?(\s|\(|$)
Private Function ParseNumberedName(ByVal name As String, ByRef cls As String, ByRef num As String) As Boolean
    Dim s As String, i As Long, j As Long
    s = UCase$(Trim$(name))
    i = 1
    Do While i <= Len(s) And i <= 5
        If Not IsLetter(Mid$(s, i, 1)) Then Exit Do
        i = i + 1
    Loop
    If i < 2 Or i > 5 Then Exit Function
    If Mid$(s, i, 1) <> "-" Then Exit Function
    cls = Left$(s, i - 1)
    j = i + 1
    Do While j <= Len(s)
        If Not IsDigit(Mid$(s, j, 1)) Then Exit Do
        j = j + 1
    Loop
    If j = i + 1 Then Exit Function
    num = NumText(Val(Mid$(s, i + 1, j - i - 1)))
    If IsDir(Mid$(s, j, 1)) Then
        j = j + 1
        If Mid$(s, j, 1) = "/" And IsDir(Mid$(s, j + 1, 1)) Then j = j + 2
    End If
    If j > Len(s) Then
        ParseNumberedName = True
    Else
        ParseNumberedName = (Mid$(s, j, 1) = " " Or Mid$(s, j, 1) = "(" Or Mid$(s, j, 1) = vbTab)
    End If
End Function

' "R-VA095SC00700NB" -> class SC, number 700.  Mirrors R-VA\d{3}([A-Z]{1,4}?)(\d+)(NB|SB|EB|WB)?
Private Function ParseLrsName(ByVal name As String, ByRef cls As String, ByRef num As String) As Boolean
    Dim s As String, i As Long, j As Long, rest As String
    s = UCase$(name)
    If Left$(s, 4) <> "R-VA" Then Exit Function
    For i = 5 To 7
        If Not IsDigit(Mid$(s, i, 1)) Then Exit Function
    Next
    i = 8
    Do While i <= Len(s)
        If Not IsLetter(Mid$(s, i, 1)) Then Exit Do
        i = i + 1
    Loop
    If i - 8 < 1 Or i - 8 > 4 Then
        ' The class may absorb a direction suffix only when digits precede it, so re-scan below.
        If i - 8 < 1 Then Exit Function
    End If
    j = i
    Do While j <= Len(s)
        If Not IsDigit(Mid$(s, j, 1)) Then Exit Do
        j = j + 1
    Loop
    If j = i Or i - 8 > 4 Then Exit Function
    rest = Mid$(s, j)
    Select Case rest
        Case "", "NB", "SB", "EB", "WB"
        Case Else: Exit Function
    End Select
    cls = Mid$(s, 8, i - 8)
    num = NumText(Val(Mid$(s, i, j - i)))
    ParseLrsName = True
End Function

Private Function StripParenSuffix(ByVal s As String) As String
    Dim p1 As Long
    s = Trim$(s)
    If Right$(s, 1) = ")" Then
        p1 = InStrRev(s, "(")
        If p1 > 0 Then
            If InStr(Mid$(s, p1 + 1, Len(s) - p1 - 1), ")") = 0 Then s = Trim$(Left$(s, p1 - 1))
        End If
    End If
    StripParenSuffix = s
End Function

Private Function StripPrNp(ByVal s As String) As String
    Dim suf As Variant, n As Long
    For Each suf In Array("PR/NP", "NP", "PR")
        n = Len(suf)
        If Len(s) > n Then
            If UCase$(Right$(s, n)) = suf And (Mid$(s, Len(s) - n, 1) = " " Or Mid$(s, Len(s) - n, 1) = vbTab) Then
                StripPrNp = Trim$(Left$(s, Len(s) - n))
                Exit Function
            End If
        End If
    Next
    StripPrNp = s
End Function

' "Rich Valley Rd PR/NP (Washington Cnty)" and "Rich Valley RD" -> "RICH VALLEY RD"
Private Function StreetKey(ByVal name As String) As String
    StreetKey = UCase$(CollapseSpaces(StripPrNp(StripParenSuffix(name))))
End Function

' aliases: Dictionary alias -> True;  numbered: the subset that are CLASS-NUMBER aliases.
Private Sub IntersectionAliases(ByRef aliases As Object, ByRef numbered As Object)
    Dim k As Variant, grp As Object, nums As Object, named As Object, v As Variant, cls As String, num As String, nm As String
    Set aliases = NewDict(): Set numbered = NewDict()
    For Each k In mKeys
        Set grp = mGroups(k)
        Set nums = NewDict(): Set named = NewDict()
        For Each v In grp("common").Keys
            If ParseNumberedName(CStr(v), cls, num) Then
                nums(cls & "-" & num) = True
            Else
                nm = StripPrNp(StripParenSuffix(CStr(v)))
                If Len(nm) > 0 Then named(UCase$(nm)) = True
            End If
        Next
        For Each v In grp("names").Keys
            If ParseLrsName(CStr(v), cls, num) Then nums(cls & "-" & num) = True
        Next
        For Each v In grp("street").Keys
            If Len(Trim$(CStr(v))) > 0 Then named(UCase$(Trim$(CStr(v)))) = True
        Next
        If nums.Count > 0 Then
            For Each v In nums.Keys
                aliases(CStr(v)) = True: numbered(CStr(v)) = True
            Next
        ElseIf named.Count > 0 Then
            For Each v In named.Keys
                aliases(CStr(v)) = True
            Next
        Else
            Fail "Selected route " & k & " has no usable VDOT intersection identifiers."
        End If
    Next
End Sub

Private Function IsWordChar(ByVal ch As String) As Boolean
    If Len(ch) = 0 Then Exit Function
    ch = UCase$(ch)
    IsWordChar = IsLetter(ch) Or IsDigit(ch) Or ch = "_"
End Function

Private Function IntersectionMatches(ByVal description As String, ByVal aliases As Object, ByVal numbered As Object) As Boolean
    Dim a As Variant, d As String, cls As String, num As String, p1 As Long, i As Long, j As Long, prev As String, nxt As String, al As String
    d = UCase$(description)
    For Each a In aliases.Keys
        al = CStr(a)
        If numbered.Exists(al) Then
            cls = Left$(al, InStr(al, "-") - 1): num = Mid$(al, InStr(al, "-") + 1)
            p1 = InStr(1, d, cls & "-")
            Do While p1 > 0
                prev = ""
                If p1 > 1 Then prev = Mid$(d, p1 - 1, 1)
                If Not (IsLetter(prev) Or IsDigit(prev) Or prev = "-") Then
                    i = p1 + Len(cls) + 1
                    j = i
                    Do While j <= Len(d)
                        If Not IsDigit(Mid$(d, j, 1)) Then Exit Do
                        j = j + 1
                    Loop
                    If j > i Then
                        If NumText(Val(Mid$(d, i, j - i))) = num Then
                            If IsDir(Mid$(d, j, 1)) Then
                                j = j + 1
                                If Mid$(d, j, 1) = "/" And IsDir(Mid$(d, j + 1, 1)) Then j = j + 2
                            End If
                            nxt = Mid$(d, j, 1)
                            If Not (IsLetter(nxt) Or IsDigit(nxt) Or nxt = "/") Then
                                IntersectionMatches = True
                                Exit Function
                            End If
                        End If
                    End If
                End If
                p1 = InStr(p1 + 1, d, cls & "-")
            Loop
        Else
            p1 = InStr(1, d, al)
            Do While p1 > 0
                prev = "": nxt = ""
                If p1 > 1 Then prev = Mid$(d, p1 - 1, 1)
                nxt = Mid$(d, p1 + Len(al), 1)
                If Not IsWordChar(prev) And Not IsWordChar(nxt) Then
                    IntersectionMatches = True
                    Exit Function
                End If
                p1 = InStr(p1 + 1, d, al)
            Loop
        End If
    Next
End Function

' Split a VDOT description into a note, the selected route's names and the connecting routes.
Private Sub SplitIntersectionRoutes(ByVal description As String, ByVal aliases As Object, ByVal numbered As Object, ByVal ownStreets As Object, _
                                    ByRef note As String, ByRef selected As Collection, ByRef connecting As Collection)
    Dim text As String, p1 As Long, i As Long, depth As Long, ch As String, current As String, parts As New Collection, part As Variant
    text = Trim$(description)
    note = ""
    p1 = InStrRev(text, ";")
    If p1 > 0 Then
        note = Trim$(Left$(text, p1 - 1))
        text = Trim$(Mid$(text, p1 + 1))
    End If
    For i = 1 To Len(text)
        ch = Mid$(text, i, 1)
        If ch = "(" Then depth = depth + 1
        If ch = ")" Then depth = depth - 1
        If ch = "," And depth <= 0 Then
            parts.Add Trim$(current)
            current = ""
        Else
            current = current & ch
        End If
    Next
    parts.Add Trim$(current)
    Set selected = New Collection: Set connecting = New Collection
    For Each part In parts
        If Len(part) > 0 Then
            If IntersectionMatches(CStr(part), aliases, numbered) Or ownStreets.Exists(StreetKey(CStr(part))) Then
                selected.Add CStr(part)
            Else
                connecting.Add CStr(part)
            End If
        End If
    Next
End Sub

Private Function InList(ByVal values As Collection, ByVal first As Long, ByVal last As Long, ByVal quoted As Boolean) As String
    Dim i As Long, s As String
    For i = first To last
        If i > first Then s = s & ","
        If quoted Then s = s & SqlStr(CStr(values(i))) Else s = s & CStr(values(i))
    Next
    InList = s
End Function

' Junction IDs and own street names on the selected route's LRS edges (clipped to the milepost range).
Private Function RouteJunctions(ByRef streets As Object, ByRef edgePaths As Collection, ByRef edgeCount As Long) As Object
    Dim meta As Object, names As Object, list As New Collection, k As Variant, v As Variant, i As Long, last As Long
    Dim feats As Collection, f As Variant, a As Object, g As Object, raw As Collection, pth As Variant, fld As Variant
    Dim junctions As Object, hasMaster As Boolean, fields As String, master As String, inside As Collection, rec As Object
    Set junctions = NewDict(): Set streets = NewDict(): Set edgePaths = New Collection: edgeCount = 0
    Set mSharedEdges = New Collection
    Set mEdgeEnds = NewDict()
    Set mEdgePaths = NewDict()
    Set meta = LayerMeta(URL_ROUTE_EDGES)
    RequireFields meta, Array("RTE_NM", "FROM_INTERSECTION_ID", "TO_INTERSECTION_ID", "STREET_NM"), "VDOT route edge layer"
    hasMaster = meta("_fields").Exists("MASTER_RTE_NM") And meta("_fields").Exists("TRANSPORT_EDGE_ID")
    fields = EdgeFields(meta)
    Set names = NewDict()
    For Each k In mKeys
        For Each v In mGroups(k)("names").Keys
            If Len(CStr(v)) > 0 Then names(CStr(v)) = True
        Next
    Next
    For Each v In SortedKeys(names)
        list.Add CStr(v)
    Next
    i = 1
    Do While i <= list.Count
        last = i + 49
        If last > list.Count Then last = list.Count
        Set feats = QueryAll(URL_ROUTE_EDGES, meta, "RTE_NM IN (" & InList(list, i, last, True) & ")", fields, True, SpatialExtra(True))
        For Each f In feats
            Set a = f("attributes")
            Set g = JO(f, "geometry")
            Set raw = New Collection
            If Not g Is Nothing Then
                If Not JO(g, "paths") Is Nothing Then
                    For Each pth In JO(g, "paths")
                        If pth.Count >= 2 Then raw.Add PathFromJson(pth)
                    Next
                End If
            End If
            If mMpApplied Then Set raw = ClipPathsToMeasures(raw, mMpFrom, mMpTo)
            If Not (mMpApplied And raw.Count = 0) Then
                edgeCount = edgeCount + 1
                For Each pth In raw
                    edgePaths.Add pth
                Next
                For Each fld In Array("FROM_INTERSECTION_ID", "TO_INTERSECTION_ID")
                    If IsNum(JV(a, CStr(fld))) Then junctions(NumText(CDbl(JV(a, CStr(fld))))) = True
                Next
                If Len(JText(a, "STREET_NM")) > 0 Then streets(StreetKey(JText(a, "STREET_NM"))) = True
                TrackEdgeEnds JText(a, "RTE_NM"), raw
                ' A section where the selected route runs on another route's roadway (e.g. US-58 on US-23):
                ' VDOT stores that line and its crashes under the other ("master") route.
                If hasMaster Then
                    master = JText(a, "MASTER_RTE_NM")
                    If Len(master) > 0 And Not names.Exists(master) And IsNum(JV(a, "TRANSPORT_EDGE_ID")) Then
                        Set inside = ClipPathsToCounty(raw)
                        If inside.Count > 0 Then
                            Set rec = NewDict()
                            rec("edge") = NumText(CDbl(JV(a, "TRANSPORT_EDGE_ID")))
                            rec("master") = master
                            Set rec("paths") = inside
                            mSharedEdges.Add rec
                        End If
                    End If
                End If
            End If
        Next
        i = last + 1
    Loop
    Set RouteJunctions = junctions
End Function

' Road sections the selected route shares with another route: find the other route's mileposts for
' those sections so the road can be drawn and its crashes (coded to the other route) can be counted.
Private Sub ResolveSharedSections()
    Dim meta As Object, ids As Object, masters As Object, rec As Variant, idList As New Collection, masterList As New Collection
    Dim v As Variant, i As Long, last As Long, feats As Collection, f As Variant, a As Object, g As Object, pth As Variant
    Dim geom As Object, key As String, drawn As Object, intervals As Object, n As Long, ma As Double, mb As Double, sw As Double
    Dim list As Collection, arr() As Double, cnt As Long, j As Long, lo As Double, hi As Double, info As String, missing As Long
    Dim t0 As Double, t1 As Double
    Set mSharedPaths = New Collection: mSharedWhere = "": Set mSharedInfo = NewDict(): mSharedCrashes = 0
    Set mSharedClauses = New Collection
    If mSharedEdges Is Nothing Then Exit Sub
    If mSharedEdges.Count = 0 Then Exit Sub
    Status "Resolving road sections shared with other routes...", 36
    Set ids = NewDict(): Set masters = NewDict()
    For Each rec In mSharedEdges
        ids(CStr(rec("edge"))) = True
        masters(CStr(rec("master"))) = True
    Next
    For Each v In SortedKeys(ids)
        idList.Add CStr(v)
    Next
    For Each v In SortedKeys(masters)
        masterList.Add CStr(v)
    Next
    Set meta = LayerMeta(URL_ROUTE_EDGES)
    Set geom = NewDict()
    i = 1
    Do While i <= idList.Count
        last = i + 149
        If last > idList.Count Then last = idList.Count
        Set feats = QueryAll(URL_ROUTE_EDGES, meta, "TRANSPORT_EDGE_ID IN (" & InList(idList, i, last, False) & ") AND RTE_NM IN (" & _
                             InList(masterList, 1, masterList.Count, True) & ")", "RTE_NM,TRANSPORT_EDGE_ID", True, SpatialExtra(True))
        For Each f In feats
            Set a = f("attributes")
            Set g = JO(f, "geometry")
            If Not g Is Nothing And IsNum(JV(a, "TRANSPORT_EDGE_ID")) Then
                If Not JO(g, "paths") Is Nothing Then
                    key = JText(a, "RTE_NM") & "|" & NumText(CDbl(JV(a, "TRANSPORT_EDGE_ID")))
                    If Not geom.Exists(key) Then Set geom(key) = New Collection
                    For Each pth In JO(g, "paths")
                        If pth.Count >= 2 Then geom(key).Add PathFromJson(pth)
                    Next
                End If
            End If
        Next
        i = last + 1
    Loop
    Set drawn = NewDict(): Set intervals = NewDict()
    For Each rec In mSharedEdges
        key = rec("master") & "|" & rec("edge")
        If Not drawn.Exists(CStr(rec("edge"))) Then
            drawn(CStr(rec("edge"))) = True
            For Each pth In rec("paths")
                mSharedPaths.Add pth
            Next
        End If
        If geom.Exists(key) Then
            For Each pth In rec("paths")
                n = PathCount(pth)
                If MeasureNear(geom(key), pth(0, 0), pth(0, 1), ma) And MeasureNear(geom(key), pth(n - 1, 0), pth(n - 1, 1), mb) Then
                    If ma > mb Then sw = ma: ma = mb: mb = sw
                    If Not intervals.Exists(CStr(rec("master"))) Then Set intervals(CStr(rec("master"))) = New Collection
                    intervals(CStr(rec("master"))).Add Array(ma, mb)
                Else
                    missing = missing + 1
                End If
            Next
        Else
            missing = missing + 1
        End If
    Next
    ' merge each master route's intervals into continuous milepost ranges
    For Each v In SortedKeys(intervals)
        Set list = intervals(v)
        cnt = list.Count
        ReDim arr(1 To cnt, 0 To 1)
        For i = 1 To cnt
            arr(i, 0) = list(i)(0): arr(i, 1) = list(i)(1)
        Next
        For i = 2 To cnt
            t0 = arr(i, 0): t1 = arr(i, 1): j = i - 1
            Do While j >= 1
                If arr(j, 0) <= t0 Then Exit Do
                arr(j + 1, 0) = arr(j, 0): arr(j + 1, 1) = arr(j, 1): j = j - 1
            Loop
            arr(j + 1, 0) = t0: arr(j + 1, 1) = t1
        Next
        info = ""
        lo = arr(1, 0): hi = arr(1, 1)
        For i = 2 To cnt + 1
            If i <= cnt Then
                If arr(i, 0) <= hi + 0.02 Then
                    If arr(i, 1) > hi Then hi = arr(i, 1)
                    GoTo NextInterval
                End If
            End If
            mSharedClauses.Add "RTE_NM=" & SqlStr(CStr(v)) & " AND " & CRASH_MILEPOST_FIELD & " >= " & Fx(lo - MP_TOLERANCE, 4) & _
                               " AND " & CRASH_MILEPOST_FIELD & " <= " & Fx(hi + MP_TOLERANCE, 4)
            mSharedWhere = mSharedWhere & " OR (" & mSharedClauses(mSharedClauses.Count) & ")"
            info = info & IIf(Len(info) > 0, ", ", "") & "MP " & Fx(lo, 2) & " - " & Fx(hi, 2)
            If i <= cnt Then lo = arr(i, 0): hi = arr(i, 1)
NextInterval:
        Next
        mSharedInfo(CollapseSpaces(CStr(v))) = info
        LogMsg "Shared road section: selected route runs on " & CollapseSpaces(CStr(v)) & " (" & info & "); its crashes there are included."
    Next
    If missing > 0 Then WarnMsg missing & " shared road pieces could not be matched to the other route's mileposts; crashes there are not counted."
End Sub

' Lowest and highest milepost (with their positions) seen on each route direction's mapped edges.
' Edge geometry carries the selected route's own measures, including on shared road sections.
Private Sub TrackEdgeEnds(ByVal name As String, ByVal paths As Collection)
    Dim pth As Variant, i As Long, e As Variant, m As Double
    If Len(name) = 0 Then Exit Sub
    If Not mEdgePaths Is Nothing Then
        If Not mEdgePaths.Exists(name) Then Set mEdgePaths(name) = New Collection
        For Each pth In paths
            mEdgePaths(name).Add pth
        Next
    End If
    For Each pth In paths
        For i = 0 To PathCount(pth) - 1
            m = pth(i, 2)
            If m <> NO_M Then
                If InCounty(pth(i, 0), pth(i, 1)) Then
                    If Not mEdgeEnds.Exists(name) Then
                        mEdgeEnds(name) = Array(m, pth(i, 0), pth(i, 1), m, pth(i, 0), pth(i, 1))
                    Else
                        e = mEdgeEnds(name)
                        If m < e(0) Then e(0) = m: e(1) = pth(i, 0): e(2) = pth(i, 1)
                        If m > e(3) Then e(3) = m: e(4) = pth(i, 0): e(5) = pth(i, 1)
                        mEdgeEnds(name) = e
                    End If
                End If
            End If
        Next
    Next
End Sub

' Begin and end of the mapped section: the route direction with the longest milepost span
' (ramps and the opposite direction have their own, separate measures).
Private Sub ResolveMileEnds()
    Dim k As Variant, e As Variant, take As Boolean
    mMileEnds = Empty
    If mEdgeEnds Is Nothing Then Exit Sub
    For Each k In SortedKeys(mEdgeEnds)
        e = mEdgeEnds(k)
        If e(3) - e(0) > 0.000000001 Then
            If IsEmpty(mMileEnds) Then
                take = True
            Else
                take = (e(3) - e(0) > mMileEnds(4) - mMileEnds(1))
            End If
            If take Then mMileEnds = Array(CStr(k), e(0), e(1), e(2), e(3), e(4), e(5))
        End If
    Next
    If IsEmpty(mMileEnds) Then
        LogMsg "Mile markers: not drawn (no LRS edge measures for the selected route)."
    Else
        LogMsg "Mile markers: " & CollapseSpaces(CStr(mMileEnds(0))) & " begin MP " & Fx(mMileEnds(1), 2) & ", end MP " & Fx(mMileEnds(4), 2)
    End If
End Sub

' Every milepost_interval miles of the main route direction, located by interpolating the LRS
' M-values (same method as Vdot Milepost Labeler.py). Tangent points toward increasing milepost.
Private Sub ResolveMilepostLabels()
    Dim pth As Variant, i As Long, n As Long, m0 As Double, m1 As Double, lo As Double, hi As Double
    Dim stp As Double, mp As Double, t As Double, x As Double, y As Double, dirSign As Double
    Dim k As String, seen As Object, nFirst As Long, nLast As Long, items As Collection
    Set mMpLabels = New Collection
    If Not mOpt("label_mileposts") Then Exit Sub
    If IsEmpty(mMileEnds) Or mEdgePaths Is Nothing Then
        WarnMsg "Milepost labels skipped: the selected route has no LRS milepost measures."
        Exit Sub
    End If
    If Not mEdgePaths.Exists(CStr(mMileEnds(0))) Then Exit Sub
    stp = mOpt("milepost_interval")
    Set seen = NewDict()
    Set items = New Collection
    For Each pth In mEdgePaths(CStr(mMileEnds(0)))
        For i = 0 To PathCount(pth) - 2
            m0 = pth(i, 2): m1 = pth(i + 1, 2)
            If m0 <> NO_M And m1 <> NO_M And Abs(m1 - m0) >= 0.000000000001 Then
                lo = m0: hi = m1
                If lo > hi Then lo = m1: hi = m0
                If lo < mMileEnds(1) - 0.000000001 Then lo = mMileEnds(1) - 0.000000001
                If hi > mMileEnds(4) + 0.000000001 Then hi = mMileEnds(4) + 0.000000001
                If lo <= hi Then
                    dirSign = IIf(m1 > m0, 1#, -1#)
                    nFirst = -Int(-(lo / stp - 0.000000001))      ' ceiling
                    nLast = Int(hi / stp + 0.000000001)           ' floor
                    For n = nFirst To nLast
                        mp = Round(n * stp, 6)
                        t = (mp - m0) / (m1 - m0)
                        If t < 0 Then t = 0
                        If t > 1 Then t = 1
                        x = pth(i, 0) + t * (pth(i + 1, 0) - pth(i, 0))
                        y = pth(i, 1) + t * (pth(i + 1, 1) - pth(i, 1))
                        k = Fx(mp, 6) & "|" & Fx(x, 7) & "|" & Fx(y, 7)
                        If Not seen.Exists(k) Then
                            seen(k) = True
                            If InCounty(x, y) Then
                                items.Add Array(mp, x, y, dirSign * (pth(i + 1, 0) - pth(i, 0)), dirSign * (pth(i + 1, 1) - pth(i, 1)))
                            End If
                        End If
                    Next
                End If
            End If
        Next
    Next
    ' sort by milepost (simple insertion; a county has at most a few hundred labels)
    Dim v As Variant, j As Long, placed As Boolean
    For Each v In items
        placed = False
        For j = 1 To mMpLabels.Count
            If v(0) < mMpLabels(j)(0) Then mMpLabels.Add v, Before:=j: placed = True: Exit For
        Next
        If Not placed Then mMpLabels.Add v
    Next
    LogMsg "Milepost labels: " & mMpLabels.Count & " every " & NumText(stp) & " mi"
End Sub

' Green VDOT-style milepost panel left of increasing milepost (modeled on Vdot Milepost Labeler.py):
' "MILE", the whole-mile digits stacked, a white divider and ".5" for half miles, and a leader tick.
Private Sub DrawMilepostPanel(ByVal mp As Double, ByRef anchor As Point3d, ByVal ux As Double, ByVal uy As Double, _
                              ByVal t As Double, ByVal lv As Level, ByVal ids As Collection)
    Const PI As Double = 3.14159265358979
    Dim whole As Long, frac As Double, digits As String, fracText As String, gap As Double, wid As Double
    Dim mileH As Double, fracH As Double, hgt As Double, nx As Double, ny As Double, edge As Double, ex As Double, ey As Double
    Dim cx As Double, cy As Double, lft As Double, rgt As Double, tp As Double, bt As Double, r As Double
    Dim pts(0 To 16) As Point3d, c As Long, q As Long, kk As Long, ang As Double, ox As Double, oy As Double
    Dim y As Double, i As Long, panelRgb As Long, white As Long, v As Variant, a As Point3d, b As Point3d
    panelRgb = RGB(0, 100, 55): white = RGB(255, 255, 255)
    whole = Int(mp + 0.000000001)
    frac = mp - whole
    digits = CStr(whole)
    If frac > 0.000001 Then
        fracText = Format$(frac, "0.00")
        Do While Right$(fracText, 1) = "0"
            fracText = Left$(fracText, Len(fracText) - 1)
        Loop
        If Left$(fracText, 1) = "0" Then fracText = Mid$(fracText, 2)
    End If
    gap = t * 0.25: wid = t * 2.6: mileH = t * 0.55: fracH = t * 0.8
    hgt = t * 0.5 + mileH + gap + Len(digits) * t + (Len(digits) - 1) * gap + t * 0.5
    If Len(fracText) > 0 Then hgt = hgt + gap * 2 + fracH
    nx = -uy: ny = ux
    ex = 1E+300: ey = 1E+300
    If Abs(nx) > 0.000000001 Then ex = wid / 2 / Abs(nx)
    If Abs(ny) > 0.000000001 Then ey = hgt / 2 / Abs(ny)
    edge = IIf(ex < ey, ex, ey)
    cx = anchor.X + nx * (t * 1.5 + edge): cy = anchor.Y + ny * (t * 1.5 + edge)
    lft = cx - wid / 2: rgt = cx + wid / 2: tp = cy + hgt / 2: bt = cy - hgt / 2
    r = wid * 0.12
    If t * 0.5 < r Then r = t * 0.5
    ' leader tick from the road to the panel edge
    a = Point3dFromXY(anchor.X + nx * t * 0.3, anchor.Y + ny * t * 0.3)
    b = Point3dFromXY(cx - nx * edge, cy - ny * edge)
    ids.Add AddLine(a, b, lv, panelRgb, 2)
    ' rounded rectangle outline (4 corner arcs, 4 points each)
    c = 0
    For q = 0 To 3
        Select Case q
            Case 0: ox = rgt - r: oy = tp - r
            Case 1: ox = lft + r: oy = tp - r
            Case 2: ox = lft + r: oy = bt + r
            Case 3: ox = rgt - r: oy = bt + r
        End Select
        For kk = 0 To 3
            ang = (q * 90 + kk * 30) * PI / 180
            pts(c) = Point3dFromXY(ox + r * Cos(ang), oy + r * Sin(ang))
            c = c + 1
        Next
    Next
    pts(16) = pts(0)
    ids.Add AddFilledShape(pts, lv, panelRgb)
    For Each v In AddLineString(pts, 17, lv, white, 2)
        ids.Add v
    Next
    ' text, centered
    y = tp - t * 0.5
    ids.Add AddText("MILE", cx - MeasureText("MILE", mileH) / 2, y, mileH, lv, white)
    y = y - mileH - gap
    For i = 1 To Len(digits)
        ids.Add AddText(Mid$(digits, i, 1), cx - MeasureText(Mid$(digits, i, 1), t) / 2, y, t, lv, white)
        y = y - t - gap
    Next
    If Len(fracText) > 0 Then
        a = Point3dFromXY(lft + wid * 0.15, y): b = Point3dFromXY(rgt - wid * 0.15, y)
        ids.Add AddLine(a, b, lv, white, 2)
        y = y - gap
        ids.Add AddText(fracText, cx - MeasureText(fracText, fracH) / 2, y, fracH, lv, white)
    End If
End Sub

' "10. Deer" -> "Deer"; coded values are decoded; blank -> "Not reported".
Private Function CollisionLabel(ByVal c As Object, ByVal domains As Object) As String
    Dim s As String, dom As Object, i As Long
    s = Trim$(ValText(JV(c("attrs"), "COLLISION_TYPE")))
    If Len(s) > 0 And Not domains Is Nothing Then
        If domains.Exists(CStr(c("layer"))) Then
            Set dom = domains(CStr(c("layer")))
            If dom.Exists("COLLISION_TYPE") Then
                If dom("COLLISION_TYPE").Exists(s) Then s = Trim$(CStr(dom("COLLISION_TYPE")(s)))
            End If
        End If
    End If
    i = 1
    Do While i <= Len(s)
        If Not IsDigit(Mid$(s, i, 1)) Then Exit Do
        i = i + 1
    Loop
    If i > 1 And i <= Len(s) Then
        If InStr(".-:", Mid$(s, i, 1)) > 0 Then s = Trim$(Mid$(s, i + 1))
    End If
    If Len(s) = 0 Then s = "Not reported"
    CollisionLabel = s
End Function

' Collision types at one marker: the drawn (most severe) crash first, at most three.
Private Function LocationCollisionText(ByVal records As Collection, ByVal best As Object) As String
    Dim seen As Object, c As Variant, s As String, out As String, n As Long
    Set seen = NewDict()
    out = CollisionLabel(best, mDomains)
    seen(out) = True
    n = 1
    For Each c In records
        s = CollisionLabel(c, mDomains)
        If Not seen.Exists(s) Then
            seen(s) = True
            n = n + 1
            If n <= 3 Then out = out & " / " & s
        End If
    Next
    If n > 3 Then out = out & " ..."
    LocationCollisionText = out
End Function

' Second table: crashes by collision type, most frequent first.
Private Sub DrawCollisionTable(ByVal lv As Level)
    Dim n As Long, names() As String, counts() As Long, k As Variant, i As Long, j As Long, tn As String, tc As Long
    Dim cells() As String, widths(0 To 2) As Double, colx(0 To 3) As Double, r As Long, c As Long, w As Double
    Dim pad As Double, rowH As Double, top As Double, tx As Double, nrows As Long, yy As Double
    n = mCollisionCounts.Count
    dY = dY - dGap * 2
    dTableItems = dTableItems + WrappedText("CRASHES BY COLLISION TYPE", dX0, dY, dH * 1.3, lv, dAnnotWidth, gTextRgb)
    dTableItems = dTableItems + WrappedText("Mileposts: " & mMpLabel & "  |  Years: " & mYearsTxt, dX0, dY, dH, lv, dAnnotWidth, gTextRgb)
    dY = dY - dGap
    nrows = n + 2
    ReDim cells(0 To nrows - 1, 0 To 2)
    cells(0, 0) = "Collision type": cells(0, 1) = "Crashes": cells(0, 2) = "Percent"
    If n > 0 Then
        ReDim names(1 To n), counts(1 To n)
        i = 0
        For Each k In mCollisionCounts.Keys
            i = i + 1
            names(i) = CStr(k): counts(i) = CLng(mCollisionCounts(k))
        Next
        For i = 2 To n                                   ' most frequent first, then by name
            tn = names(i): tc = counts(i): j = i - 1
            Do While j >= 1
                If counts(j) > tc Then Exit Do
                If counts(j) = tc And StrComp(names(j), tn, vbTextCompare) <= 0 Then Exit Do
                names(j + 1) = names(j): counts(j + 1) = counts(j): j = j - 1
            Loop
            names(j + 1) = tn: counts(j + 1) = tc
        Next
        For i = 1 To n
            cells(i, 0) = names(i): cells(i, 1) = CStr(counts(i))
            If mTotal > 0 Then cells(i, 2) = Fx(100# * counts(i) / mTotal, 1) & "%"
        Next
    End If
    cells(nrows - 1, 0) = "TOTAL CRASHES": cells(nrows - 1, 1) = CStr(mTotal)
    If mTotal > 0 Then cells(nrows - 1, 2) = "100.0%"
    For c = 0 To 2
        For r = 0 To nrows - 1
            If Len(cells(r, c)) > 0 Then
                w = MeasureText(cells(r, c), dH)
                If w > widths(c) Then widths(c) = w
            End If
        Next
    Next
    pad = dH * 0.6
    colx(0) = dX0
    For c = 0 To 2
        colx(c + 1) = colx(c) + widths(c) + 2 * pad
    Next
    dAnnotRight = Max2(dAnnotRight, colx(3))
    rowH = dH + 2 * pad
    top = dY
    For r = 0 To nrows - 1
        For c = 0 To 2
            If Len(cells(r, c)) > 0 Then
                If c = 0 Then tx = colx(0) + pad Else tx = colx(c + 1) - pad - MeasureText(cells(r, c), dH)
                AddText cells(r, c), tx, dY - pad, dH, lv, gTextRgb
                dTableItems = dTableItems + 1
            End If
        Next
        dY = dY - rowH
    Next
    For i = 0 To nrows
        yy = top - i * rowH
        AddLine XY(colx(0), yy), XY(colx(3), yy), lv, dAuxRgb, 0
    Next
    dY = dY - dGap * 2
    dTableItems = dTableItems + WrappedText(CRASH_DISCLAIMER, dX0, dY, dH, lv, Max2(dAnnotWidth, colx(3) - dX0), RGB(255, 0, 0))
End Sub

    Private Function ReturnMOnly() As Object
    Dim d As Object
    Set d = NewDict()
    d("returnM") = "true"
    Set ReturnMOnly = d
End Function

Private Function SharedSummary() As String
    Dim k As Variant, s As String
    For Each k In SortedKeys(mSharedInfo)
        s = s & IIf(Len(s) > 0, "; ", "") & k & " (" & mSharedInfo(k) & ")"
    Next
    SharedSummary = s
End Function

' The milepost range may lie entirely on a shared section, so this check waits until those are known.
Private Sub RequireRoadGeometry()
    Dim k As Variant
    For Each k In mKeys
        If mGroups(k)("paths").Count > 0 Then Exit Sub
    Next
    If mSharedPaths.Count > 0 Then Exit Sub
    Fail "No part of " & mRoadLabel & " lies between " & mMpLabel & " in " & mCountyName & "."
End Sub

Private Sub LoadIntersections()
    Dim meta As Object, aliases As Object, numbered As Object, ownStreets As Object, k As Variant, v As Variant
    Dim junctions As Object, edgeStreets As Object, edgePaths As Collection, edgeCount As Long, method As String, whereTxt As String
    Dim feats As New Collection, part As Collection, f As Variant, ids As New Collection, i As Long, last As Long
    Dim paths As New Collection, pth As Variant, qc As Object, seen As Object, a As Object, g As Object, desc As String
    Dim x As Variant, y As Variant, dist As Double, ident As String, key As String, rec As Object
    Dim note As String, selected As Collection, connecting As Collection, terms As String, al As String, p1 As Long, n As Long
    Dim connectingNames As Object, problem As String
    Status "Loading VDOT route intersections...", 20
    Set meta = LayerMeta(URL_INTERSECTIONS)
    RequireFields meta, Array("INTERSECTION_ID", INTERSECTION_DESCRIPTION), "VDOT intersection layer"
    If JText(meta, "geometryType") <> "esriGeometryPoint" Then Fail "VDOT intersection layer is no longer a point layer."
    IntersectionAliases aliases, numbered
    Set ownStreets = NewDict()
    For Each k In mKeys
        For Each v In mGroups(k)("street").Keys
            If Len(StreetKey(CStr(v))) > 0 Then ownStreets(StreetKey(CStr(v))) = True
        Next
    Next
    Set junctions = Nothing
    Set edgePaths = New Collection
    Status "Finding every junction on the selected route (VDOT LRS edges)...", 24
    On Error Resume Next
    Set junctions = RouteJunctions(edgeStreets, edgePaths, edgeCount)
    If Err.number = ERR_CANCEL Then
        problem = Err.description
        On Error GoTo 0
        Err.Raise ERR_CANCEL, "VA Crash Map", problem
    ElseIf Err.number <> 0 Then
        problem = Err.description
        Set junctions = Nothing
    ElseIf junctions.Count = 0 Then
        problem = "no route edges found in the county"
        Set junctions = Nothing
    End If
    Err.Clear
    On Error GoTo 0
    If junctions Is Nothing Then
        Set edgePaths = New Collection
        Set mSharedEdges = New Collection
        Set mEdgeEnds = NewDict()
        Set mEdgePaths = NewDict()
        WarnMsg "VDOT route-edge lookup unavailable (" & problem & "); using description matching, which can " & _
                "miss junctions whose VDOT description omits the selected route."
    Else
        For Each v In edgeStreets.Keys
            ownStreets(CStr(v)) = True
        Next
        LogMsg "VDOT route edges: " & edgeCount & "; junctions on route: " & junctions.Count & "; route street names: " & JoinKeys(edgeStreets, "; ")
    End If

    If Not junctions Is Nothing Then
        method = "route_edges"
        whereTxt = "INTERSECTION_ID IN (<" & junctions.Count & " junction IDs from " & URL_ROUTE_EDGES & ">)"
        For Each v In SortedKeys(junctions)
            ids.Add CStr(v)
        Next
        i = 1
        Do While i <= ids.Count
            last = i + 399
            If last > ids.Count Then last = ids.Count
            Set part = QueryAll(URL_INTERSECTIONS, meta, "INTERSECTION_ID IN (" & InList(ids, i, last, False) & ")", "*", True, SpatialExtra())
            For Each f In part
                feats.Add f
            Next
            i = last + 1
        Loop
    Else
        method = "description_match"
        For Each v In SortedKeys(aliases)
            al = CStr(v)
            If numbered.Exists(al) Then
                p1 = InStrRev(al, "-")
                al = Left$(al, p1) & "%" & Mid$(al, p1 + 1)
            End If
            terms = terms & IIf(Len(terms) > 0, " OR ", "") & "UPPER(" & INTERSECTION_DESCRIPTION & ") LIKE " & SqlStr("%" & al & "%")
        Next
        whereTxt = "(" & terms & ")"
        Set feats = QueryAll(URL_INTERSECTIONS, meta, whereTxt, "*", True, SpatialExtra())
    End If

    For Each k In mKeys
        For Each pth In mGroups(k)("paths")
            paths.Add pth
        Next
    Next
    For Each pth In edgePaths
        paths.Add pth
    Next
    Set qc = NewDict()
    qc("candidates") = feats.Count: qc("description_mismatch") = 0: qc("off_route") = 0
    qc("invalid_geometry") = 0: qc("missing_description") = 0: qc("duplicates") = 0: qc("outside_county") = 0
    Set seen = NewDict()
    Set mInts = New Collection
    Set connectingNames = NewDict()
    n = 0
    For Each f In feats
        n = n + 1
        If n Mod 100 = 1 Then Status "Checking intersection locations: " & n & " / " & feats.Count, 28 + 6 * n / feats.Count
        Set a = f("attributes")
        desc = Trim$(JText(a, INTERSECTION_DESCRIPTION))
        Set g = JO(f, "geometry")
        x = JV(g, "x"): y = JV(g, "y")
        If Len(desc) = 0 Then
            qc("missing_description") = qc("missing_description") + 1
        ElseIf method = "description_match" And Not IntersectionMatches(desc, aliases, numbered) Then
            qc("description_mismatch") = qc("description_mismatch") + 1
        ElseIf Not ValidLonLat(x, y) Then
            qc("invalid_geometry") = qc("invalid_geometry") + 1
        ElseIf Not InCounty(x, y) Then
            qc("outside_county") = qc("outside_county") + 1
        Else
            dist = DistanceToPathsM(x, y, paths)
            If dist > INTERSECTION_TOLERANCE_M Then
                qc("off_route") = qc("off_route") + 1
            Else
                ident = ValText(JV(a, "INTERSECTION_ID"))
                If Len(ident) = 0 Then ident = ValText(JV(a, JText(meta, "objectIdField")))
                key = ident & "|" & NumText(x) & "|" & NumText(y)
                If seen.Exists(key) Then
                    qc("duplicates") = qc("duplicates") + 1
                Else
                    seen(key) = True
                    SplitIntersectionRoutes desc, aliases, numbered, ownStreets, note, selected, connecting
                    Set rec = NewDict()
                    rec("key") = key: Set rec("attrs") = a: rec("description") = desc
                    rec("note") = note: Set rec("selected") = selected: Set rec("connecting") = connecting
                    rec("x") = CDbl(x): rec("y") = CDbl(y): rec("distance_m") = dist
                    mInts.Add rec
                    For Each v In connecting
                        connectingNames(CStr(v)) = True
                    Next
                End If
            End If
        End If
    Next
    If qc("invalid_geometry") > 0 Or qc("missing_description") > 0 Then
        WarnMsg "Intersection records excluded for invalid geometry: " & qc("invalid_geometry") & "; missing descriptions: " & qc("missing_description") & "."
    End If
    If mInts.Count = 0 Then WarnMsg "No VDOT intersections were found on the selected route within " & Fx(INTERSECTION_TOLERANCE_M, 0) & " meters."
    LogMsg "VDOT intersections (" & method & "): " & mInts.Count & " mapped; " & feats.Count & " candidates; " & qc("off_route") & _
           " beyond " & Fx(INTERSECTION_TOLERANCE_M, 0) & "-meter route tolerance; " & connectingNames.Count & " connecting route names."
    Set mIntSource = NewDict()
    mIntSource("url") = URL_INTERSECTIONS
    mIntSource("description_field") = INTERSECTION_DESCRIPTION
    mIntSource("snapshot_lastEditDate") = EpochMsToDate(JV(JO(meta, "editingInfo"), "lastEditDate"))
    mIntSource("route_aliases") = SortedKeys(aliases)
    mIntSource("route_tolerance_m") = INTERSECTION_TOLERANCE_M
    mIntSource("method") = method
    mIntSource("route_edges_url") = URL_ROUTE_EDGES
    mIntSource("route_street_names") = SortedKeys(ownStreets)
    mIntSource("filter") = whereTxt
    Set mIntSource("qc") = qc
    mIntSource("count") = mInts.Count
End Sub

' =====================================================================
' crash years and download
' =====================================================================
' Years with crash records, as one grouped count (the distinct-values form of this question takes
' the VDOT service 10-25 seconds; this takes about one).
Private Function YearsParams() As Object
    Dim p As Object
    Set p = NewDict()
    p("where") = "CRASH_YEAR IS NOT NULL"
    p("groupByFieldsForStatistics") = "CRASH_YEAR"
    p("outStatistics") = "[{""statisticType"":""count"",""onStatisticField"":""CRASH_YEAR"",""outStatisticFieldName"":""N""}]"
    Set YearsParams = p
End Function

Private Function YearsCached(ByVal url As String) As Boolean
    If mYearCache Is Nothing Then Set mYearCache = NewDict(): Set mYearTime = NewDict()
    If mYearCache.Exists(url) Then YearsCached = ((Now - mYearTime(url)) * 1440 < 20)
End Function

' Start every request that does not depend on the user's later answers, so they run at the same
' time as the county / route lookups instead of one after another.
Private Sub PrefetchLayers()
    Dim u As Variant
    For Each u In Array(URL_ROUTES, URL_ROUTE_EDGES, URL_INTERSECTIONS, URL_CRASH_CURRENT, URL_CRASH_HISTORY)
        PrefetchMeta CStr(u)
    Next
    For Each u In Array(URL_CRASH_CURRENT, URL_CRASH_HISTORY)
        If Not YearsCached(CStr(u)) Then HttpPrefetch CStr(u) & "/query", YearsParams()
    Next
End Sub

Private Sub ResolveYears()
    Dim defs As Variant, d As Variant, m As Object, st As Object, p As Object, f As Variant, ys As Object, lay As Object
    Dim missing As String, fld As Variant, allYears As Object, k As Variant, sr As Object, msg As String
    Dim avail As Collection, y As Long, ymin As Long, ymax As Long, s As String
    Status "Checking crash schemas and available years...", 42
    Set mLayers = New Collection
    Set allYears = NewDict()
    defs = Array(Array("Full_Crash (current)", URL_CRASH_CURRENT), Array("CrashData (historical)", URL_CRASH_HISTORY))
    For Each d In defs
        Set m = LayerMeta(CStr(d(1)))
        missing = ""
        For Each fld In Array("DOCUMENT_NBR", "CRASH_YEAR", "CRASH_SEVERITY", "PHYSICAL_JURIS", "RTE_NM")
            If Not m("_fields").Exists(CStr(fld)) Then missing = missing & " " & fld
        Next
        If Len(missing) > 0 Then Fail d(0) & " is missing fields" & missing & "; refusing a silently incomplete analysis."
        If YearsCached(CStr(d(1))) Then
            Set st = mYearCache(CStr(d(1)))
        Else
            Set st = HttpJson(CStr(d(1)) & "/query", YearsParams())
            Set mYearCache(CStr(d(1))) = st
            mYearTime(CStr(d(1))) = Now
        End If
        If JO(st, "features") Is Nothing Then Fail "Unable to enumerate available years from " & d(0)
        Set ys = NewDict()
        For Each f In JO(st, "features")
            y = CLng(Val(ValText(JV(f("attributes"), "CRASH_YEAR"))))
            If y > 0 Then ys(Format$(y, "0000")) = y
        Next
        If ys.Count = 0 Then
            WarnMsg d(0) & " has no dated records and will not contribute crashes."
        Else
            Set lay = NewDict()
            lay("name") = CStr(d(0)): lay("url") = CStr(d(1)): Set lay("meta") = m: Set lay("years") = ys
            ymin = 9999: ymax = 0
            For Each k In ys.Keys
                If ys(k) < ymin Then ymin = ys(k)
                If ys(k) > ymax Then ymax = ys(k)
                allYears(CStr(k)) = ys(k)
            Next
            lay("ymin") = ymin: lay("ymax") = ymax
            lay("snapshot") = EpochMsToDate(JV(JO(m, "editingInfo"), "lastEditDate"))
            Set sr = JO(JO(m, "extent"), "spatialReference")
            lay("epsg") = JV(sr, "latestWkid")
            If IsNull(lay("epsg")) Then lay("epsg") = JV(sr, "wkid")
            mLayers.Add lay
            LogMsg d(0) & ": years " & ymin & "-" & ymax & ", snapshot " & lay("snapshot") & ", SR EPSG:" & ValText(lay("epsg"))
        End If
    Next
    If mLayers.Count = 0 Then Fail "No usable crash layers with dated records are available."
    Set avail = New Collection
    For Each k In SortedKeys(allYears)
        avail.Add CLng(allYears(k))
    Next
    Do
        msg = ""
        On Error Resume Next
        Set mYears = ParseYears(CStr(mOpt("years")), avail)
        If Err.number <> 0 Then msg = Err.description
        Err.Clear
        On Error GoTo 0
        If Len(msg) = 0 Then Exit Do
        If mUnattended Then Fail msg
        s = InputBox(msg & vbCrLf & vbCrLf & "Enter corrected years or 'all'.", AppTitle(), "all")
        If Len(s) = 0 Then Err.Raise ERR_CANCEL, "VA Crash Map", "years not chosen."
        mOpt("years") = s
    Loop
    If mYears.Count = 0 Then Fail "No crash years are available."
    mYearsTxt = YearsLabel(mYears)
    LogMsg "Verified service years: " & JoinColl(avail, ", ") & "; requested: " & JoinColl(mYears, ", ")
    mSnaps = ""
    For Each d In mLayers
        mSnaps = mSnaps & IIf(Len(mSnaps) > 0, "; ", "") & d("name") & " " & d("snapshot")
    Next
End Sub

Private Function YearsLabel(ByVal ys As Collection) As String
    Dim i As Long, contiguous As Boolean
    If ys.Count = 1 Then YearsLabel = CStr(ys(1)): Exit Function
    contiguous = True
    For i = 2 To ys.Count
        If ys(i) <> ys(i - 1) + 1 Then contiguous = False
    Next
    If contiguous Then YearsLabel = ys(1) & "-" & ys(ys.Count) Else YearsLabel = JoinColl(ys, ", ")
End Function

' (code, label) from a raw CRASH_SEVERITY value and the layer's coded-value domain.
Private Sub DecodeSeverity(ByVal v As Variant, ByVal dom As Object, ByRef code As String, ByRef label As String)
    Dim raw As String, s As String, k As Variant
    code = "U": label = ""
    If IsBlank(v) And Not IsNum(v) Then Exit Sub
    raw = Trim$(ValText(v))
    label = raw
    If dom.Exists(raw) Then label = CStr(dom(raw))
    s = Replace(UCase$(label), " ", "")
    Select Case UCase$(raw)
        Case "K", "A", "B", "C", "O": code = UCase$(raw): Exit Sub
    End Select
    If Left$(s, 3) = "PDO" Or Left$(s, 2) = "O." Or Left$(s, 14) = "PROPERTYDAMAGE" Then code = "O": Exit Sub
    For Each k In Array("K", "A", "B", "C")
        If Left$(s, 2) = k & "." Then code = CStr(k): Exit Sub
    Next
    Select Case s
        Case "FATAL", "FATALCRASH", "FATALINJURY": code = "K"
        Case "SEVEREINJURY", "SERIOUSINJURY", "SUSPECTEDSERIOUSINJURY": code = "A"
        Case "VISIBLEINJURY", "MINORINJURY", "SUSPECTEDMINORINJURY": code = "B"
        Case "NONVISIBLEINJURY", "POSSIBLEINJURY": code = "C"
        Case "PROPERTYDAMAGEONLY", "NOAPPARENTINJURY": code = "O"
    End Select
End Sub

' {field: {code: description}} for every coded-value domain in a layer.
Private Function CodedDomains(ByVal meta As Object) As Object
    Dim out As Object, name As Variant, f As Object, dom As Object, cvs As Object, cv As Variant, d As Object
    Set out = NewDict()
    For Each name In meta("_fields").Keys
        Set f = meta("_fields")(name)
        Set dom = JO(f, "domain")
        If Not dom Is Nothing Then
            Set cvs = JO(dom, "codedValues")
            If Not cvs Is Nothing Then
                Set d = NewDict()
                For Each cv In cvs
                    d(Trim$(ValText(JV(cv, "code")))) = ValText(JV(cv, "name"))
                Next
                If d.Count > 0 Then Set out(CStr(name)) = d
            End If
        End If
    Next
    Set CodedDomains = out
End Function

Private Sub DownloadCrashes()
    Dim lay As Variant, m As Object, lys As New Collection, v As Variant, rteIn As String, jw As String, yw As String, selNames As Object
    Dim where As String, pjStr As Boolean, yrStr As Boolean, doms As Object, codes As String, cv As Variant, cvs As Object
    Dim feats As Collection, parts As Collection, rteMain As String, pass As Long, f As Variant, a As Object, g As Object, doc As Variant, key As String, code As String, label As String
    Dim rec As Object, old As Object, byDoc As Object, sevDom As Object, n As Long, yv As Variant, i As Long, conflict As Object, oidField As String
    Status "Downloading and checking crash records...", 48
    Set mCrashes = New Collection
    Set byDoc = NewDict()
    Set mFilters = NewDict()
    Set mConflicts = New Collection
    mDupCount = 0
    rteIn = "RTE_NM IN (" & InList(mRteNames, 1, mRteNames.Count, True) & ")"
    If mMpApplied Then rteIn = rteIn & " AND " & MilepostWhere()
    ' crashes on shared road sections are coded to the other route, with that route's mileposts
    rteMain = rteIn
    If Len(mSharedWhere) > 0 Then rteIn = "((" & rteIn & ")" & mSharedWhere & ")"
    Set selNames = NewDict()
    For Each v In mRteNames
        selNames(CStr(v)) = True
    Next
    ' Pass 1 sends every layer's requests so they run at the same time; pass 2 collects the answers.
    For pass = 1 To 2
    For Each lay In mLayers
        Set m = lay("meta")
        Set lys = New Collection
        For Each v In mYears
            If lay("years").Exists(Format$(v, "0000")) Then lys.Add v
        Next
        If lys.Count > 0 Then
            If (mMpApplied Or Len(mSharedWhere) > 0) And Not m("_fields").Exists(CRASH_MILEPOST_FIELD) Then
                Fail lay("name") & " has no " & CRASH_MILEPOST_FIELD & " field; it cannot be filtered by milepost."
            End If
            pjStr = FieldIsString(m, "PHYSICAL_JURIS")
            yrStr = FieldIsString(m, "CRASH_YEAR")
            Set doms = CodedDomains(m)
            Set lay("domains") = doms
            If doms.Exists("PHYSICAL_JURIS") Then
                codes = ""
                Set cvs = JO(JO(m("_fields")("PHYSICAL_JURIS"), "domain"), "codedValues")
                For Each cv In cvs
                    If Left$(ValText(JV(cv, "name")), Len(mCode) + 1) = mCode & "." Then
                        codes = codes & IIf(Len(codes) > 0, ",", "") & IIf(pjStr, SqlStr(ValText(JV(cv, "code"))), ValText(JV(cv, "code")))
                    End If
                Next
                If Len(codes) = 0 Then Fail "County code " & mCode & " is not in the " & lay("name") & " PHYSICAL_JURIS domain."
                jw = "PHYSICAL_JURIS IN (" & codes & ")"
            ElseIf pjStr Then
                jw = "PHYSICAL_JURIS LIKE " & SqlStr(mCode & ".%")
            Else
                jw = "PHYSICAL_JURIS=" & CLng(Val(mCode))
            End If
            yw = ""
            For Each v In lys
                yw = yw & IIf(Len(yw) > 0, ",", "") & IIf(yrStr, SqlStr(CStr(v)), CStr(v))
            Next
            yw = "CRASH_YEAR IN (" & yw & ")"
            where = jw & " AND " & rteIn & " AND " & yw
            mFilters(CStr(lay("name"))) = where
            Set sevDom = NewDict()
            If doms.Exists("CRASH_SEVERITY") Then Set sevDom = doms("CRASH_SEVERITY")
            oidField = JText(m, "objectIdField")
            ' The selected route and each shared section are asked for separately, all at once.
            Set parts = New Collection
            parts.Add jw & " AND " & rteMain & " AND " & yw
            For Each v In mSharedClauses
                parts.Add jw & " AND " & v & " AND " & yw
            Next
            If pass = 1 Then
                For Each v In parts
                    QueryPrefetch CStr(lay("url")), m, CStr(v), "*", True
                Next
                GoTo NextLayer
            End If
            Status "Downloading crashes from " & lay("name") & "...", 50
            Set feats = New Collection
            For Each v In parts
                For Each f In QueryAll(CStr(lay("url")), m, CStr(v), "*", True)
                    feats.Add f
                Next
            Next
            LogMsg lay("name") & ": " & feats.Count & " records  [" & where & "]"
            n = 0
            For Each f In feats
                n = n + 1
                If n Mod 500 = 0 Then Status "Checking crash records: " & n & " / " & feats.Count, 55
                Set a = f("attributes")
                Set g = JO(f, "geometry")
                doc = JV(a, "DOCUMENT_NBR")
                If IsBlank(doc) Or Trim$(ValText(doc)) = "0" Then
                    If Len(ValText(JV(a, oidField))) = 0 Then Fail "Crash has neither DOCUMENT_NBR nor an object ID."
                    key = "OID|" & lay("name") & "|" & ValText(JV(a, oidField))
                Else
                    key = "DOC|" & Trim$(ValText(doc))
                End If
                DecodeSeverity JV(a, "CRASH_SEVERITY"), sevDom, code, label
                Set rec = NewDict()
                rec("key") = key: rec("layer") = CStr(lay("name"))
                rec("x") = JV(g, "x"): rec("y") = JV(g, "y")
                yv = JV(a, "CRASH_YEAR")
                If IsBlank(yv) And Not IsNum(yv) Then rec("year") = Null Else rec("year") = CLng(Val(ValText(yv)))
                rec("sev") = code: rec("sev_src") = JV(a, "CRASH_SEVERITY"): rec("sev_label") = label
                Set rec("attrs") = a
                rec("geometry_source_layer") = CStr(lay("name"))
                rec("shared") = Not selNames.Exists(JText(a, "RTE_NM"))
                If byDoc.Exists(key) Then
                    mDupCount = mDupCount + 1
                    Set old = byDoc(key)
                    If ValText(old("year")) <> ValText(rec("year")) Or old("sev") <> rec("sev") Or _
                       ValText(old("x")) <> ValText(rec("x")) Or ValText(old("y")) <> ValText(rec("y")) Then
                        Set conflict = NewDict()
                        conflict("document_key") = key: conflict("kept_layer") = old("layer"): conflict("other_layer") = CStr(lay("name"))
                        conflict("kept_year") = old("year"): conflict("other_year") = rec("year")
                        conflict("kept_severity") = old("sev"): conflict("other_severity") = rec("sev")
                        mConflicts.Add conflict
                    End If
                    If Not ValidLonLat(old("x"), old("y")) And ValidLonLat(rec("x"), rec("y")) Then
                        ' Preserve preferred-source attributes; only repair missing geometry.
                        old("x") = rec("x"): old("y") = rec("y")
                        old("geometry_source_layer") = CStr(lay("name"))
                    End If
                Else
                    Set byDoc(key) = rec
                    mCrashes.Add rec
                End If
            Next
NextLayer:
        End If
    Next
    Next
    If mConflicts.Count > 0 Then WarnMsg mConflicts.Count & " conflicting duplicate records; preferred-source values retained. See manifest."
    LogMsg "Unique crashes: " & mCrashes.Count & " | duplicates removed (DOCUMENT_NBR): " & mDupCount
End Sub

Private Function SevOrder() As Variant
    SevOrder = Array("K", "A", "B", "C", "O", "U")
End Function

Private Function SevLabel(ByVal s As String) As String
    Select Case s
        Case "K": SevLabel = "Fatal"
        Case "A": SevLabel = "Severe injury"
        Case "B": SevLabel = "Visible injury"
        Case "C": SevLabel = "Nonvisible injury"
        Case "O": SevLabel = "Property damage only"
        Case Else: SevLabel = "Unknown / unmapped"
    End Select
End Function

Private Function SevColorName(ByVal s As String) As String
    Select Case s
        Case "K": SevColorName = "Red"
        Case "A": SevColorName = "Orange"
        Case "B": SevColorName = "Yellow"
        Case "C": SevColorName = "Blue"
        Case "O": SevColorName = "Gray"
        Case Else: SevColorName = "Magenta"
    End Select
End Function

Private Function SevRgb(ByVal s As String, ByVal light As Boolean) As Long
    Select Case s
        Case "K": SevRgb = RGB(230, 0, 0)
        Case "A": SevRgb = RGB(255, 140, 0)
        Case "B": SevRgb = IIf(light, RGB(145, 110, 0), RGB(235, 200, 0))
        Case "C": SevRgb = IIf(light, RGB(20, 75, 180), RGB(30, 100, 255))
        Case "O": SevRgb = IIf(light, RGB(85, 85, 85), RGB(150, 150, 150))
        Case Else: SevRgb = RGB(255, 0, 255)
    End Select
End Function

' Draw order: least severe first so the most severe marker ends up on top.
Private Function SevRank(ByVal s As String) As Long
    Select Case s
        Case "O": SevRank = 0
        Case "U": SevRank = 1
        Case "C": SevRank = 2
        Case "B": SevRank = 3
        Case "A": SevRank = 4
        Case "K": SevRank = 5
    End Select
End Function

Private Sub Summarize()
    Dim c As Variant, s As Variant, yk As String, lay As Variant, thisYear As Long, sum As Long, k As Variant
    Set mCounts = NewDict(): Set mByYear = NewDict(): Set mUnknown = NewDict()
    Set mValid = New Collection: Set mPartial = New Collection
    mNoGeom = 0: mOutside = 0: mSharedCrashes = 0
    For Each s In SevOrder()
        mCounts(CStr(s)) = 0
    Next
    For Each c In mCrashes
        mCounts(c("sev")) = mCounts(c("sev")) + 1
        If IsNull(c("year")) Then yk = "unknown" Else yk = CStr(c("year"))
        If Not mByYear.Exists(yk) Then
            Set mByYear(yk) = NewDict()
            For Each s In SevOrder()
                mByYear(yk)(CStr(s)) = 0
            Next
        End If
        mByYear(yk)(c("sev")) = mByYear(yk)(c("sev")) + 1
        If c("sev") = "U" Then mUnknown(ValText(c("sev_src"))) = mUnknown(ValText(c("sev_src"))) + 1
        If c("shared") Then mSharedCrashes = mSharedCrashes + 1
        If ValidLonLat(c("x"), c("y")) Then
            mValid.Add c
            If Not InCounty(c("x"), c("y")) Then mOutside = mOutside + 1
        Else
            mNoGeom = mNoGeom + 1
        End If
    Next
    mTotal = 0
    For Each s In SevOrder()
        mTotal = mTotal + mCounts(CStr(s))
    Next
    For Each k In mByYear.Keys
        For Each s In SevOrder()
            sum = sum + mByYear(k)(CStr(s))
        Next
    Next
    If mTotal <> mCrashes.Count Or mTotal <> sum Then Fail "Crash summary totals do not reconcile."
    If mNoGeom > 0 Then WarnMsg mNoGeom & " crashes have missing/invalid coordinates; counted but not mapped."
    If mCounts("U") > 0 Then WarnMsg mCounts("U") & " crashes have unknown/unmapped severity values: " & JoinKeys(mUnknown, ", ") & "."
    thisYear = Year(Date)
    For Each lay In mLayers
        If YearWanted(lay("ymax")) Then
            If lay("ymax") >= thisYear Then
                mPartial.Add lay("ymax") & " is partial/preliminary (year in progress; snapshot " & lay("snapshot") & ")"
            ElseIf lay("ymax") = thisYear - 1 Then
                mPartial.Add lay("ymax") & " may be preliminary (recent year)"
            End If
        End If
    Next
End Sub

Private Function YearWanted(ByVal y As Long) As Boolean
    Dim v As Variant
    For Each v In mYears
        If v = y Then YearWanted = True: Exit Function
    Next
End Function

' =====================================================================
' drawing
' =====================================================================
Private Function Max2(ByVal a As Double, ByVal b As Double) As Double
    If a > b Then Max2 = a Else Max2 = b
End Function

Private Function Min2(ByVal a As Double, ByVal b As Double) As Double
    If a < b Then Min2 = a Else Min2 = b
End Function

Private Function PathToPoints(ByVal pth As Variant, ByRef pts() As Point3d) As Long
    Dim n As Long, i As Long
    n = PathCount(pth)
    If n = 0 Then Exit Function
    ReDim pts(0 To n - 1)
    For i = 0 To n - 1
        pts(i) = ToMU(pth(i, 0), pth(i, 1))
    Next
    PathToPoints = n
End Function

Private Function XY(ByVal x As Double, ByVal y As Double) As Point3d
    XY.x = x: XY.y = y: XY.Z = 0
End Function

' Label lines for one intersection: connecting routes first (yellow), then the selected route / note.
Private Function IntersectionLabelLines(ByVal rec As Object) As Collection
    Dim lines As New Collection, v As Variant, ln As Variant, tail As String
    For Each v In rec("connecting")
        For Each ln In WrapLines(CStr(v), dH, dH * 26)
            lines.Add Array(CStr(ln), "connecting")
        Next
    Next
    tail = JoinColl(rec("selected"), ", ")
    If Len(rec("note")) > 0 Then
        If Len(tail) > 0 Then tail = rec("note") & "; " & tail Else tail = rec("note")
    End If
    If Len(tail) > 0 Then
        For Each ln In WrapLines(tail, dH, dH * 26)
            lines.Add Array(CStr(ln), "route")
        Next
    End If
    If lines.Count = 0 Then
        For Each ln In WrapLines(CStr(rec("description")), dH, dH * 26)
            lines.Add Array(CStr(ln), "route")
        Next
    End If
    Set IntersectionLabelLines = lines
End Function

' Reserve measured text boxes away from markers, earlier labels and the table.
Private Sub PlanIntersectionLabels()
    Dim n As Long, i As Long, j As Long, order() As Long, t As Long, rec As Object, c As Variant
    Dim ox0() As Double, oy0() As Double, ox1() As Double, oy1() As Double, oc As Long, cap As Long
    Dim padding As Double, lines As Collection, ln As Variant, width As Double, height As Double, w As Double
    Dim rightX As Double, leftX As Double, top As Double, x As Double, placed As Boolean, tries As Long, pass As Long
    Dim bx0 As Double, by0 As Double, bx1 As Double, by1 As Double, clash As Boolean, useRight As Boolean
    n = mInts.Count
    If n = 0 Then Exit Sub
    padding = dH * 0.3
    cap = n * 2 + mValid.Count + 8
    ReDim ox0(0 To cap), oy0(0 To cap), ox1(0 To cap), oy1(0 To cap)
    For Each c In mInts
        ox0(oc) = c("mx") - dRadius * 1.5: oy0(oc) = c("my") - dRadius * 1.5
        ox1(oc) = c("mx") + dRadius * 1.5: oy1(oc) = c("my") + dRadius * 1.5
        oc = oc + 1
    Next
    For Each c In mValid
        ox0(oc) = c("mx") - dRadius * 1.5: oy0(oc) = c("my") - dRadius * 1.5
        ox1(oc) = c("mx") + dRadius * 1.5: oy1(oc) = c("my") + dRadius * 1.5
        oc = oc + 1
    Next
    ' order: top to bottom, then left to right
    ReDim order(1 To n)
    For i = 1 To n
        order(i) = i
    Next
    For i = 2 To n
        t = order(i): j = i - 1
        Do While j >= 1
            If mInts(order(j))("my") > mInts(t)("my") Then Exit Do
            If mInts(order(j))("my") = mInts(t)("my") And mInts(order(j))("mx") <= mInts(t)("mx") Then Exit Do
            order(j + 1) = order(j): j = j - 1
        Loop
        order(j + 1) = t
    Next
    For i = 1 To n
        Set rec = mInts(order(i))
        Set lines = IntersectionLabelLines(rec)
        width = 0
        For Each ln In lines
            w = MeasureText(CStr(ln(0)), dH)
            If w > width Then width = w
        Next
        height = lines.Count * dH + dH * 0.5 * (lines.Count - 1)
        rightX = rec("mx") + dRadius * 2 + dH
        leftX = rec("mx") - dRadius * 2 - dH - width
        useRight = (rightX + width < dX0 - padding)
        top = rec("my") + height / 2
        placed = False: tries = 0
        Do
            For pass = 1 To 2
                If pass = 1 And Not useRight Then
                    ' the right side would run into the table
                Else
                    x = IIf(pass = 1, rightX, leftX)
                    bx0 = x: by0 = top - height: bx1 = x + width: by1 = top
                    clash = False
                    For j = 0 To oc - 1
                        If bx0 < ox1(j) + padding And bx1 > ox0(j) - padding And by0 < oy1(j) + padding And by1 > oy0(j) - padding Then
                            clash = True: Exit For
                        End If
                    Next
                    If Not clash Then placed = True: Exit For
                End If
            Next
            If placed Then Exit Do
            top = top + height + dH
            tries = tries + 1
        Loop While tries < 2000
        ox0(oc) = bx0: oy0(oc) = by0: ox1(oc) = bx1: oy1(oc) = by1
        oc = oc + 1
        Set rec("lines") = lines
        rec("bx0") = bx0: rec("by0") = by0: rec("bx1") = bx1: rec("by1") = by1
        rec("lx") = IIf(x > rec("mx"), bx0, bx1)
        rec("ly") = (by0 + by1) / 2
    Next
End Sub

' Item Type values for one marker: the drawn (highest-severity) crash plus location totals.
Private Function CrashItemValues(ByVal records As Collection, ByVal rep As Object, ByVal domains As Object) As Object
    Dim out As Object, def As Variant, a As Object, v As Variant, fld As String, s As String, t As Long, r As Variant
    Dim dom As Object, cnt As Object, k As Variant, docs As String, counts As String
    Set out = NewDict()
    Set a = rep("attrs")
    Set dom = NewDict()
    If domains.Exists(CStr(rep("layer"))) Then Set dom = domains(CStr(rep("layer")))
    For Each def In CrashItemProperties()
        fld = CStr(def(2))
        If Len(fld) > 0 Then
            v = JV(a, fld)
            If Not (IsBlank(v) And Not IsNum(v)) Then
                If fld = "CRASH_DT" And IsNum(v) Then
                    out(CStr(def(0))) = EpochMsToDate(v)
                ElseIf fld = "CRASH_MILITARY_TM" Then
                    s = ValText(v)
                    If IsNumeric(s) Then
                        t = CLng(Val(s))
                        If t >= 0 And t < 2400 And (t Mod 100) < 60 Then s = Format$(t \ 100, "00") & ":" & Format$(t Mod 100, "00")
                    End If
                    out(CStr(def(0))) = s
                ElseIf def(1) = "I" Then
                    If IsNumeric(ValText(v)) Then out(CStr(def(0))) = CLng(Val(ValText(v)))
                ElseIf def(1) = "D" Then
                    If IsNumeric(ValText(v)) Then out(CStr(def(0))) = CDbl(Val(ValText(v)))
                Else
                    s = Trim$(ValText(v))
                    If dom.Exists(fld) Then
                        If dom(fld).Exists(s) Then s = CStr(dom(fld)(s))
                    End If
                    out(CStr(def(0))) = s
                End If
            End If
        End If
    Next
    out("Severity") = CStr(rep("sev"))
    If Len(rep("sev_label")) > 0 Then out("SeverityDescription") = CStr(rep("sev_label"))
    If ValidLonLat(rep("x"), rep("y")) Then
        out("Latitude") = CDbl(rep("y")): out("Longitude") = CDbl(rep("x"))
    End If
    Set cnt = NewDict()
    For Each r In records
        cnt(r("sev")) = cnt(r("sev")) + 1
        s = ValText(JV(r("attrs"), "DOCUMENT_NBR"))
        If Len(s) > 0 Then docs = docs & IIf(Len(docs) > 0, ", ", "") & s
    Next
    out("CrashesAtLocation") = CLng(records.Count)
    For Each k In SevOrder()
        If cnt.Exists(CStr(k)) Then counts = counts & IIf(Len(counts) > 0, ", ", "") & k & ":" & cnt(CStr(k))
    Next
    out("LocationSeverityCounts") = counts
    out("DocumentNumbers") = Left$(docs, 1000)
    out("SourceLayer") = CStr(rep("layer"))
    Set CrashItemValues = out
End Function

' Legend / summary table at the right of the map (column widths from measured text).
Private Sub DrawTable(ByVal lv As Level, ByVal includeCounts As Boolean)
    Dim title As New Collection, t As Variant, i As Long, ncols As Long, nrows As Long, r As Long, c As Long
    Dim cells() As String, rowKey() As String, hdr() As String, widths() As Double, colx() As Double
    Dim pad As Double, rowH As Double, top As Double, tx As Double, w As Double, s As Variant, sx As Double, yy As Double
    Dim notes As New Collection, countCol As Long, colorCol As Long
    title.Add IIf(includeCounts, "VIRGINIA ROADWAY CRASH SUMMARY", "CRASH SEVERITY LEGEND")
    title.Add CREATED_BY & "  |  Version " & APP_VERSION & " (" & APP_EDITION & ")  |  Build " & BUILD_DATE
    title.Add "County: " & mCountyName & " (VDOT " & mCode & ")"
    title.Add "Road: " & mRoadLabel
    title.Add "Mileposts: " & mMpLabel
    title.Add "VDOT RTE_NM: " & JoinColl(mRteNames, ", ")
    title.Add "Years: " & mYearsTxt
    title.Add "VDOT crash data last updated: " & mSnaps
    i = 0
    For Each t In title
        dTableItems = dTableItems + WrappedText(CStr(t), dX0, dY, dH * IIf(i = 0, 1.3, 1), lv, dAnnotWidth, gTextRgb)
        i = i + 1
    Next
    dY = dY - dGap
    countCol = -1: colorCol = -1
    ncols = 2
    If includeCounts Then countCol = ncols: ncols = ncols + 1
    If dWantColor Then colorCol = ncols: ncols = ncols + 1
    nrows = 1 + 6 + IIf(includeCounts, 1, 0) + IIf(mInts.Count > 0, 1, 0)
    ReDim cells(0 To nrows - 1, 0 To ncols - 1), rowKey(0 To nrows - 1)
    cells(0, 0) = "Code": cells(0, 1) = "Severity"
    If countCol >= 0 Then cells(0, countCol) = "Crashes"
    If colorCol >= 0 Then cells(0, colorCol) = "Color"
    r = 1
    For Each s In SevOrder()
        rowKey(r) = CStr(s)
        cells(r, 0) = IIf(s = "U", "?", CStr(s)): cells(r, 1) = SevLabel(CStr(s))
        If countCol >= 0 Then cells(r, countCol) = CStr(mCounts(CStr(s)))
        If colorCol >= 0 Then cells(r, colorCol) = SevColorName(CStr(s))
        r = r + 1
    Next
    If includeCounts Then
        rowKey(r) = "TOTAL"
        cells(r, 1) = "TOTAL CRASHES": cells(r, countCol) = CStr(mTotal)
        r = r + 1
    End If
    If mInts.Count > 0 And dLabels Then
        rowKey(r) = "INT"
        cells(r, 1) = "VDOT intersection"
        If countCol >= 0 Then cells(r, countCol) = CStr(mInts.Count)
        If colorCol >= 0 Then cells(r, colorCol) = IIf(dLight, "Teal", "Cyan")
        r = r + 1
    End If
    ReDim widths(0 To ncols - 1), colx(0 To ncols)
    For c = 0 To ncols - 1
        For r = 0 To nrows - 1
            If Len(cells(r, c)) > 0 Then
                w = MeasureText(cells(r, c), dH)
                If w > widths(c) Then widths(c) = w
            End If
        Next
    Next
    If colorCol >= 0 Then widths(colorCol) = widths(colorCol) + dH * 2
    pad = dH * 0.6
    colx(0) = dX0
    For c = 0 To ncols - 1
        colx(c + 1) = colx(c) + widths(c) + 2 * pad
    Next
    dAnnotRight = Max2(dAnnotRight, Max2(colx(ncols), dX0 + dAnnotWidth))
    rowH = dH + 2 * pad
    top = dY
    For r = 0 To nrows - 1
        For c = 0 To ncols - 1
            If Len(cells(r, c)) > 0 Then
                tx = colx(c) + pad
                If c = colorCol And Len(rowKey(r)) > 0 And rowKey(r) <> "TOTAL" Then tx = tx + dH * 2
                If c = countCol Then tx = colx(c + 1) - pad - MeasureText(cells(r, c), dH)
                AddText cells(r, c), tx, dY - pad, dH, lv, gTextRgb
                dTableItems = dTableItems + 1
            End If
        Next
        If rowKey(r) = "INT" Then
            ' Same filled triangle as the map: in the color column if present, else the Code column.
            If colorCol >= 0 Then sx = colx(colorCol) + pad + dH * 0.7 Else sx = (colx(0) + colx(1)) / 2
            AddTriangle XY(sx, dY - rowH / 2), dH * 0.55, lv, dIntRgb
        ElseIf colorCol >= 0 And Len(rowKey(r)) > 0 And rowKey(r) <> "TOTAL" Then
            AddCircle XY(colx(colorCol) + pad + dH * 0.7, dY - rowH / 2), dH * 0.45, lv, SevRgb(rowKey(r), dLight), True
        End If
        dY = dY - rowH
    Next
    For i = 0 To nrows
        yy = top - i * rowH
        AddLine XY(colx(0), yy), XY(colx(ncols), yy), lv, dAuxRgb, 0
    Next
    dY = dY - dGap * 2
    If includeCounts Then
        notes.Add "Counts are crashes (unique DOCUMENT_NBR), not persons injured or killed."
        notes.Add "Total crashes: " & mTotal & ". Mapped crashes: " & mValid.Count & ". Marker locations: " & mLocations.Count & "."
        If mCounts("U") > 0 Then notes.Add "Unknown/unmapped severity values: " & mCounts("U") & " (" & JoinKeys(mUnknown, ", ") & ")."
        notes.Add "Selection: VDOT route attribution (RTE_NM) + PHYSICAL_JURIS = " & mCode & "."
        If mSharedInfo.Count > 0 Then
            notes.Add "Includes " & mSharedCrashes & " crashes on road sections shared with " & SharedSummary() & _
                      " (VDOT codes those crashes to that route)."
        End If
    End If
    For Each t In mPartial
        notes.Add CStr(t)
    Next
    If mCoincident > 0 Then notes.Add "Numbered rings indicate coincident crashes; marker color shows highest severity at that location."
    If dWantColor Then notes.Add "Solid circular markers are colored by severity."
    If dLabels Then notes.Add "Triangles: " & mInts.Count & " current VDOT route intersections; connecting routes labeled in yellow."
    If Not IsEmpty(mMileEnds) Then
        notes.Add "Diamonds: BEGIN MP " & Fx(mMileEnds(1), 2) & " (green) and END MP " & Fx(mMileEnds(4), 2) & _
                  " (red) of the mapped section, " & CollapseSpaces(CStr(mMileEnds(0))) & "."
    End If
    If dCollision Then notes.Add "Crash labels show the collision type (level " & LVL_COLLISION & ")."
    If Not mMpLabels Is Nothing Then
        If mMpLabels.Count > 0 Then notes.Add "Green panels: mileposts every " & NumText(mOpt("milepost_interval")) & _
                                              " mi (level " & LVL_MP_LABEL & ")."
    End If
    notes.Add "Source: VDOT / Virginia Roads (virginiaroads.org)."
    notes.Add "Map generated " & Format$(Date, "yyyy-mm-dd") & "."
    For Each t In notes
        dTableItems = dTableItems + WrappedText(CStr(t), dX0, dY, dH * 0.8, lv, dAnnotWidth, gTextRgb)
    Next
End Sub

' Element IDs listed by earlier run manifests for this DGN and model (Python or VBA runs).
Private Function PreviousIds(ByVal root As String, ByVal dgnPath As String, ByVal modelName As String) As Object
    Dim owned As Object, files As New Collection, folders As New Collection, name As String, f As Variant, v As Variant
    Dim m As Object, ids As Object
    Set owned = NewDict()
    Set PreviousIds = owned
    If Not FolderExists(root) Then Exit Function
    name = Dir$(root & "\manifest_*.json")
    Do While Len(name) > 0
        files.Add root & "\" & name
        name = Dir$()
    Loop
    name = Dir$(root & "\run_*", vbDirectory)
    Do While Len(name) > 0
        If FolderExists(root & "\" & name) Then folders.Add root & "\" & name
        name = Dir$()
    Loop
    For Each f In folders
        name = Dir$(f & "\manifest_*.json")
        Do While Len(name) > 0
            files.Add f & "\" & name
            name = Dir$()
        Loop
    Next
    For Each f In files
        Set m = Nothing
        On Error Resume Next
        Set m = JsonParse(ReadTextFile(CStr(f)))
        If Err.number <> 0 Then
            WarnMsg "Cannot read ownership manifest " & f & "; its elements will not be replaced: " & Err.description
            Err.Clear
        End If
        On Error GoTo 0
        If Not m Is Nothing Then
            If JText(m, "generator") = GENERATOR_ID And StrComp(JText(m, "dgn"), dgnPath, vbTextCompare) = 0 And _
               JText(m, "model") = modelName And JText(m, "status") <> "rolled_back" Then
                Set ids = JO(m, "element_ids")
                If Not ids Is Nothing Then
                    For Each v In ids
                        owned(ValText(v)) = True
                    Next
                End If
            End If
        End If
    Next
End Function

Private Sub DrawAndExport()
    Dim k As Variant, pth As Variant, c As Variant, rec As Object, pt As Point3d, pts() As Point3d, n As Long, i As Long
    Dim cxmin As Double, cxmax As Double, cymin As Double, cymax As Double, span As Double
    Dim bx0 As Double, by0 As Double, bx1 As Double, by1 As Double
    Dim roadMU As New Collection, a() As Double
    Dim lvl As Object, runLevels As New Collection, lv As Level, created As Boolean, defs As Variant, d As Variant, needed As Boolean
    Dim owned As Object, allExisting As Collection, existing As New Collection, untracked As Long, e As Variant
    Dim ids As Object, v As Variant, locKey As String, buckets(0 To 5) As Collection, rank As Long, best As Object
    Dim records As Collection, rgbValue As Long, ele As Element, eid As String, lineKind As Variant, topY As Double
    Dim domains As Object, lay As Variant, labelIds As Collection, before As Long, removed As Long, viewMsg As String
    Dim tag As String, runId As String, routeTag As String, manifest As Object, rep As Collection, yearsTag As String, maxRoute As Long

    Status "Preparing coordinates and map layout...", 60
    BeginDrawing
    dWantTable = mOpt("table"): dWantColor = mOpt("color"): dLabels = mOpt("label_intersections")
    dCollision = mOpt("label_collision")
    Set mMileIds = New Collection
    Set mMpLabelIds = New Collection
    If mMpLabels Is Nothing Then Set mMpLabels = New Collection
    dLight = (mOpt("theme") = THEME_LIGHT)
    dRadius = mOpt("marker_ft") * METERS_PER_FOOT * gMuPerMeter
    dH = mOpt("text_ft") * METERS_PER_FOOT * gMuPerMeter
    gTextRgb = RGB(255, 255, 255)
    dAuxRgb = IIf(dLight, RGB(130, 130, 130), RGB(150, 150, 150))
    dRoadRgb = IIf(dLight, RGB(0, 110, 85), RGB(40, 190, 150))
    dIntRgb = IIf(dLight, RGB(0, 100, 130), RGB(0, 230, 220))
    dCountyRgb = RGB(110, 110, 110)
    dTableItems = 0
    fHave = False

    ' ---- preflight every transform before anything is drawn
    For Each k In mKeys
        For Each pth In mGroups(k)("paths")
            n = PathToPoints(pth, pts)
            If n >= 2 Then
                ReDim a(0 To n - 1, 0 To 1)
                For i = 0 To n - 1
                    a(i, 0) = pts(i).x: a(i, 1) = pts(i).y
                    Focus pts(i).x, pts(i).y
                Next
                roadMU.Add a
            End If
        Next
    Next
    For Each pth In mSharedPaths
        n = PathToPoints(pth, pts)
        If n >= 2 Then
            ReDim a(0 To n - 1, 0 To 1)
            For i = 0 To n - 1
                a(i, 0) = pts(i).x: a(i, 1) = pts(i).y
                Focus pts(i).x, pts(i).y
            Next
            roadMU.Add a
        End If
    Next
    n = 0
    For Each c In mValid
        n = n + 1
        If n Mod 200 = 1 Then Status "Preparing crash coordinates: " & n & " / " & mValid.Count, 60 + 5 * n / mValid.Count
        pt = ToMU(c("x"), c("y"))
        c("mx") = pt.x: c("my") = pt.y
        Focus pt.x, pt.y
    Next
    For Each c In mInts
        pt = ToMU(c("x"), c("y"))
        c("mx") = pt.x: c("my") = pt.y
        Focus pt.x, pt.y
    Next
    If Not fHave Then Fail "No roadway geometry is available for the generated map."
    cxmin = fXmin: cxmax = fXmax: cymin = fYmin: cymax = fYmax
    span = Max2(Max2(cxmax - cxmin, cymax - cymin), Max2(dRadius * 20, dH * 10))
    dGap = dH * 0.6
    dX0 = cxmax + Max2(span * 0.05, dRadius * 3)
    dY = cymax
    dAnnotWidth = Max2(dH * 30, span * 0.35)
    dAnnotRight = dX0
    If dLabels Then PlanIntersectionLabels

    ' ---- levels and existing output
    Set lvl = NewDict()
    defs = Array(Array("county", LVL_COUNTY, True), Array("road", LVL_ROAD, True), Array("crash", LVL_CRASH, True), _
                 Array("intersection", LVL_INT, dLabels), Array("intersection_label", LVL_INT_LABEL, dLabels), _
                 Array("collision_label", LVL_COLLISION, dCollision), Array("milepost", LVL_MILEPOST, Not IsEmpty(mMileEnds)), _
                                  Array("milepost_label", LVL_MP_LABEL, mMpLabels.Count > 0), _
                 Array("legend", LVL_LEGEND, dWantColor And Not dWantTable), Array("table", LVL_TABLE, dWantTable))
    For Each d In defs
        needed = d(2)
        If needed Then
            Set lv = GetLevel(CStr(d(1)), created)
            LogMsg "Level " & d(1) & ": " & IIf(created, "created", "reused")
        Else
            Set lv = FindLevel(CStr(d(1)))
        End If
        If Not lv Is Nothing Then
            Set lvl(CStr(d(0))) = lv
            runLevels.Add lv
        End If
    Next
    Set owned = PreviousIds(mOutputRoot, mDgnPath, gModel.name)
    Set allExisting = ElementsOnLevels(runLevels)
    For Each e In allExisting
        If owned.Exists(ElementIdText(e)) Then
            If mOpt("replace") Then existing.Add e
        Else
            untracked = untracked + 1
        End If
    Next
    If untracked > 0 Then WarnMsg untracked & " untracked/legacy elements on map levels will be preserved."
    If existing.Count > 0 Then
        If Not AskYesNo("Replace " & existing.Count & " elements identified by previous run manifests?" & vbCrLf & _
                        "New output will be prepared and saved first. Legacy elements are preserved.") Then
            Err.Raise ERR_CANCEL, "VA Crash Map", "existing crash-map elements were kept."
        End If
    End If

    ' ---- county and roadway
    Status "Drawing county and selected roadway...", 66
    Set ids = NewDict()
    For Each k In Array("county", "road", "crash", "intersection", "intersection_label", "collision_label", "milepost", "milepost_label")
        Set ids(CStr(k)) = New Collection
    Next
    For Each pth In mRings
        n = PathToPoints(pth, pts)
        For Each v In AddLineString(pts, n, lvl("county"), dCountyRgb, 1, True)
            ids("county").Add v
        Next
        DoEvents
    Next
    For Each pth In roadMU
        n = UBound(pth, 1) + 1
        ReDim pts(0 To n - 1)
        For i = 0 To n - 1
            pts(i).x = pth(i, 0): pts(i).y = pth(i, 1): pts(i).Z = 0
        Next
        For Each v In AddLineString(pts, n, lvl("road"), dRoadRgb, 4)
            ids("road").Add v
        Next
    Next

    ' ---- crash markers (most severe drawn last, on top)
    Set domains = NewDict()
    For Each lay In mLayers
        If lay.Exists("domains") Then Set domains(CStr(lay("name"))) = lay("domains")
    Next
    Set mDomains = domains
    Set mCollisionCounts = NewDict()
    For Each c In mCrashes
        locKey = CollisionLabel(c, mDomains)
        mCollisionCounts(locKey) = mCollisionCounts(locKey) + 1
    Next
    Set mLocations = NewDict()
    For Each c In mValid
        locKey = NumText(c("x")) & "|" & NumText(c("y"))
        If Not mLocations.Exists(locKey) Then Set mLocations(locKey) = New Collection
        mLocations(locKey).Add c
    Next
    For i = 0 To 5
        Set buckets(i) = New Collection
    Next
    mCoincident = 0
    For Each k In mLocations.Keys
        rank = 0
        For Each c In mLocations(k)
            If SevRank(c("sev")) > rank Then rank = SevRank(c("sev"))
        Next
        buckets(rank).Add k
        If mLocations(k).Count > 1 Then mCoincident = mCoincident + 1
    Next
    n = 0
    For rank = 0 To 5
        For Each k In buckets(rank)
            n = n + 1
            If n Mod 100 = 1 Then Status "Drawing crash locations: " & n & " / " & mLocations.Count, 70 + 10 * n / mLocations.Count
            Set records = mLocations(k)
            Set best = Nothing
            For Each c In records
                If best Is Nothing Then
                    Set best = c
                ElseIf SevRank(c("sev")) > SevRank(best("sev")) Then
                    Set best = c
                End If
            Next
            rgbValue = IIf(dWantColor, SevRgb(best("sev"), dLight), IIf(dLight, RGB(0, 100, 140), RGB(0, 200, 255)))
            pt = XY(best("mx"), best("my"))
            Set ele = AddCircle(pt, dRadius, lvl("crash"), rgbValue, True)
            eid = ElementIdText(ele)
            AttachCrashItem ele, CrashItemValues(records, best, domains)
            ids("crash").Add eid
            For Each c In records
                c("element_id") = eid: c("map_sev") = best("sev"): c("map_rgb") = rgbValue
            Next
            If records.Count > 1 Then
                AddCircle pt, dRadius * 1.4, lvl("crash"), rgbValue, False
                AddText CStr(records.Count), pt.x + dRadius * 1.7, pt.y + dRadius, dRadius * 1.2, lvl("crash"), gTextRgb
            End If
            If dCollision Then
                ids("collision_label").Add AddText(LocationCollisionText(records, best), pt.x + dRadius * 1.7, pt.y - dRadius * 0.4, _
                                                   dH * 0.5, lvl("collision_label"), rgbValue)
            End If
        Next
    Next
    If mCoincident > 0 Then LogMsg mCoincident & " coincident crash locations use a count label and the highest-severity color."

    ' ---- intersections (drawn only when "Label intersections" is checked; always exported)
    If dLabels Then
        Status "Drawing intersection triangles and VDOT descriptions...", 80
    Else
        LogMsg "Intersections are not drawn (Label intersections is unchecked); they are still exported."
    End If
    n = 0
    For Each c In mInts
        n = n + 1
        c("element_id") = Null
        Set labelIds = New Collection
        If dLabels Then
            If n Mod 50 = 1 Then Status "Drawing intersections: " & n & " / " & mInts.Count, 80 + 8 * n / mInts.Count
            pt = XY(c("mx"), c("my"))
            c("element_id") = AddTriangle(pt, dRadius, lvl("intersection"), dIntRgb)
            ids("intersection").Add c("element_id")
            labelIds.Add AddLine(pt, XY(c("lx"), c("ly")), lvl("intersection_label"), dIntRgb, 0)
            topY = c("by1")
            For Each lineKind In c("lines")
                If lineKind(1) = "connecting" Then
                    rgbValue = IIf(dLight, RGB(190, 140, 0), RGB(255, 255, 0))
                Else
                    rgbValue = IIf(dLight, RGB(30, 30, 30), RGB(255, 255, 255))
                End If
                labelIds.Add AddText(CStr(lineKind(0)), c("bx0"), topY, dH, lvl("intersection_label"), rgbValue)
                topY = topY - dH * 1.5
            Next
            For Each v In labelIds
                ids("intersection_label").Add v
            Next
        End If
        Set c("label_element_ids") = labelIds
    Next

    ' ---- begin / end mile markers of the mapped section (green / red diamonds)
    If Not IsEmpty(mMileEnds) Then
        For i = 0 To 1
            pt = ToMU(mMileEnds(2 + i * 3), mMileEnds(3 + i * 3))
            rgbValue = IIf(i = 0, IIf(dLight, RGB(0, 130, 50), RGB(0, 200, 80)), IIf(dLight, RGB(190, 0, 0), RGB(255, 70, 70)))
            mMileIds.Add AddDiamond(pt, dRadius * 1.6, lvl("milepost"), rgbValue)
            mMileIds.Add AddText(IIf(i = 0, "BEGIN MP ", "END MP ") & Fx(mMileEnds(1 + i * 3), 2), pt.x + dRadius * 2.2, _
                                 pt.y + dRadius * 2.2 + dH, dH, lvl("milepost"), rgbValue)
        Next
        For Each v In mMileIds
            ids("milepost").Add v
        Next
    End If

    ' ---- milepost label panels along the route (VDOT green sign style)
    If mMpLabels.Count > 0 Then
        Dim mpl As Variant, ahead As Point3d, ux As Double, uy As Double, ul As Double, mpIds As Collection
        Status "Drawing milepost labels...", 80
        For Each mpl In mMpLabels
            ul = Sqr(mpl(3) * mpl(3) + mpl(4) * mpl(4))
            If ul > 0 Then
                pt = ToMU(mpl(1), mpl(2))
                ahead = ToMU(mpl(1) + mpl(3) / ul * 0.0001, mpl(2) + mpl(4) / ul * 0.0001)
                ux = ahead.x - pt.x: uy = ahead.y - pt.y
                ul = Sqr(ux * ux + uy * uy)
                If ul > 0 Then
                    Set mpIds = New Collection
                    DrawMilepostPanel mpl(0), pt, ux / ul, uy / ul, dH * MILEPOST_TEXT_SCALE, lvl("milepost_label"), mpIds
                    mMpLabelIds.Add Array(mpl(0), mpl(1), mpl(2), CollToArray(mpIds))
                    For Each v In mpIds
                        ids("milepost_label").Add v
                    Next
                End If
            End If
            DoEvents
        Next
    End If

    ' ---- legend / tables
    If dWantTable Then
        DrawTable lvl("table"), True
        DrawCollisionTable lvl("table")
    ElseIf dWantColor Then
        DrawTable lvl("legend"), False
    End If

    ' ---- GIS package, save, replace previous output
    Status "Writing GIS exports and verification report...", 90
    Randomize
    runId = Format$(Now, "yyyymmdd_hhnnss") & "_" & LCase$(Right$("0000" & Hex$(CLng(Rnd() * 65535)), 4) & Right$("0000" & Hex$(CLng(Rnd() * 65535)), 4))
    For Each k In mKeys
        routeTag = routeTag & IIf(Len(routeTag) > 0, "_", "") & k
    Next
    ' Keep the longest path (<run>\kml\intersections_<tag>.geojson; the tag appears twice) under Windows' 260 characters.
    yearsTag = Left$(Replace(mYearsTxt, ", ", "_"), 24)
    maxRoute = (235 - Len(mOutputRoot) - 37) \ 2 - (Len(mCode) + 3 + Len(yearsTag) + Len(runId))
    If maxRoute > 40 Then maxRoute = 40
    If maxRoute < 6 Then maxRoute = 6
    routeTag = Left$(SafeName(routeTag), maxRoute)
    tag = mCode & "_" & routeTag & "_" & yearsTag & "_" & runId
    mRunDir = mOutputRoot & "\run_" & tag
    EnsureFolder mRunDir
    Set manifest = WritePackage(tag, runId, ids, existing)
    Set rep = BuildReport(ids, allExisting.Count, untracked)
    mReportPath = mRunDir & "\report_" & tag & ".txt"
    WriteTextFile mReportPath, JoinColl(rep, vbCrLf) & vbCrLf & vbCrLf & "STATUS: STAGED - replacement and final save have not completed." & _
                               vbCrLf & vbCrLf & "LOG:" & vbCrLf & LogText()

    gCancelEnabled = False                 ' no cancelling once the save / replacement starts
    Status "Saving new geometry; previous output is still retained...", 94
    ActiveDesignFile.Save
    manifest("status") = "new_saved_previous_retained"
    WriteTextFile mRunDir & "\manifest_" & tag & ".json", JsonText(manifest)
    Status "Replacing prior owned output and completing save...", 97
    If existing.Count > 0 Then removed = RemoveElements(existing)
    bx0 = cxmin - dRadius * 3: by0 = Min2(cymin, dY)
    bx1 = Max2(cxmax + dRadius * 5, dAnnotRight): by1 = cymax + dH * 2
    If gBoundsSet Then
        bx0 = Min2(bx0, gXmin): by0 = Min2(by0, gYmin): bx1 = Max2(bx1, gXmax): by1 = Max2(by1, gYmax)
    End If
    viewMsg = FitView(bx0, by0, bx1, by1)
    EndDrawing
    ActiveDesignFile.Save
    rep.Add "Previous owned elements removed: " & removed & ". Legacy elements preserved: " & untracked & "."
    rep.Add "Design saved: YES. " & viewMsg
    manifest("status") = IIf(gWarn.Count > 0, "complete_with_warnings", "complete")
    manifest("warnings") = CollToArray(gWarn)
    manifest("removed_previous_elements") = removed
    manifest("save_confirmed") = True
    manifest("view") = viewMsg
    WriteTextFile mRunDir & "\manifest_" & tag & ".json", JsonText(manifest)
    WriteTextFile mReportPath, JoinColl(rep, vbCrLf) & vbCrLf & vbCrLf & "WARNINGS:" & vbCrLf & JoinColl(gWarn, vbCrLf) & _
                               vbCrLf & vbCrLf & "LOG:" & vbCrLf & LogText()
    Set gCreated = New Collection          ' committed: nothing left to roll back
    mSummary = "Complete" & IIf(gWarn.Count > 0, " with warnings", "") & vbCrLf & vbCrLf & _
               "Total crashes: " & mTotal & vbCrLf & "Mapped crashes: " & mValid.Count & vbCrLf & _
               "Marker locations: " & mLocations.Count & vbCrLf & _
               "VDOT intersections: " & mInts.Count & " (labels " & IIf(dLabels, "on", "off") & ")" & vbCrLf & _
               "Mileposts: " & mMpLabel & vbCrLf & "Warnings: " & gWarn.Count
    Status "Complete" & IIf(gWarn.Count > 0, " with warnings", "") & ": " & mValid.Count & " mapped crashes at " & _
           mLocations.Count & " locations; " & mInts.Count & " intersections.", 100
End Sub

' Track the road / crash / intersection extent that drives the annotation placement.
Private Sub Focus(ByVal x As Double, ByVal y As Double)
    If Not fHave Then
        fXmin = x: fXmax = x: fYmin = y: fYmax = y: fHave = True
    Else
        If x < fXmin Then fXmin = x
        If x > fXmax Then fXmax = x
        If y < fYmin Then fYmin = y
        If y > fYmax Then fYmax = y
    End If
End Sub

Private Function SafeName(ByVal s As String) As String
    Dim i As Long, ch As String, out As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If (ch >= "A" And ch <= "Z") Or (ch >= "a" And ch <= "z") Or (ch >= "0" And ch <= "9") Or ch = "_" Or ch = "-" Then
            out = out & ch
        Else
            out = out & "_"
        End If
    Next
    SafeName = out
End Function

Private Function CollToArray(ByVal c As Collection) As Variant
    Dim a() As Variant, i As Long
    If c.Count = 0 Then CollToArray = Array(): Exit Function
    ReDim a(0 To c.Count - 1)
    For i = 1 To c.Count
        a(i - 1) = c(i)
    Next
    CollToArray = a
End Function

' =====================================================================
' GIS package: GeoJSON layers, crash CSV, manifest
' =====================================================================
Private Sub AddColorProps(ByVal props As Object, ByVal rgbValue As Long, ByVal name As String)
    props("_MAP_COLOR") = name
    props("_MAP_R") = rgbValue And 255
    props("_MAP_G") = (rgbValue \ 256) And 255
    props("_MAP_B") = (rgbValue \ 65536) And 255
    props("_MAP_HEX") = RgbHex(rgbValue)
End Sub

Private Function CopyDict(ByVal src As Object) As Object
    Dim d As Object, k As Variant
    Set d = NewDict()
    For Each k In src.Keys
        If IsObject(src(k)) Then Set d(k) = src(k) Else d(k) = src(k)
    Next
    Set CopyDict = d
End Function

Private Sub SbCoords(ByVal pth As Variant, Optional ByVal reversed As Boolean = False)
    Dim n As Long, i As Long, j As Long
    n = PathCount(pth)
    SbAdd "["
    For i = 0 To n - 1
        If reversed Then j = n - 1 - i Else j = i
        If i > 0 Then SbAdd ","
        SbAdd "[" & NumText(pth(j, 0)) & "," & NumText(pth(j, 1)) & "]"
    Next
    SbAdd "]"
End Sub

Private Function RingArea(ByVal ring As Variant) As Double
    Dim n As Long, i As Long, s As Double, x0 As Double, y0 As Double
    n = PathCount(ring)
    If n < 3 Then Exit Function
    x0 = ring(0, 0): y0 = ring(0, 1)
    For i = 0 To n - 2
        s = s + (ring(i, 0) - x0) * (ring(i + 1, 1) - y0) - (ring(i + 1, 0) - x0) * (ring(i, 1) - y0)
    Next
    RingArea = s / 2
End Function

Private Function PointInRing(ByVal x As Double, ByVal y As Double, ByVal ring As Variant) As Boolean
    Dim n As Long, i As Long, inside As Boolean
    n = PathCount(ring)
    For i = 0 To n - 2
        If (ring(i, 1) > y) <> (ring(i + 1, 1) > y) Then
            If x < (ring(i + 1, 0) - ring(i, 0)) * (y - ring(i, 1)) / (ring(i + 1, 1) - ring(i, 1)) + ring(i, 0) Then inside = Not inside
        End If
    Next
    PointInRing = inside
End Function

' County rings as a GeoJSON Polygon / MultiPolygon (RFC 7946: exteriors CCW, holes CW).
Private Sub SbCountyGeometry()
    Dim n As Long, i As Long, j As Long, areas() As Double, depth() As Long, parent() As Long, best As Double
    Dim rings() As Variant, firstPoly As Boolean, firstRing As Boolean, exteriors As Long, d As Long, p As Long
    n = mRings.Count
    ReDim rings(1 To n), areas(1 To n), depth(1 To n), parent(1 To n)
    For i = 1 To n
        rings(i) = mRings(i)
        areas(i) = RingArea(rings(i))
    Next
    ' parent = smallest larger ring that contains this ring's first vertex
    For i = 1 To n
        parent(i) = 0: best = 0
        For j = 1 To n
            If j <> i And Abs(areas(j)) > Abs(areas(i)) Then
                If PointInRing(rings(i)(0, 0), rings(i)(0, 1), rings(j)) Then
                    If parent(i) = 0 Or Abs(areas(j)) < best Then parent(i) = j: best = Abs(areas(j))
                End If
            End If
        Next
    Next
    For i = 1 To n
        d = 0: p = parent(i)
        Do While p <> 0 And d < n
            d = d + 1: p = parent(p)
        Loop
        depth(i) = d
        If d Mod 2 = 0 Then exteriors = exteriors + 1
    Next
    If exteriors = 1 Then SbAdd "{""type"":""Polygon"",""coordinates"":" Else SbAdd "{""type"":""MultiPolygon"",""coordinates"":["
    firstPoly = True
    For i = 1 To n
        If depth(i) Mod 2 = 0 Then
            If Not firstPoly Then SbAdd ","
            firstPoly = False
            SbAdd "["
            SbCoords rings(i), (areas(i) < 0)                      ' exterior: counter-clockwise
            For j = 1 To n
                If depth(j) Mod 2 = 1 And parent(j) = i Then
                    SbAdd ","
                    SbCoords rings(j), (areas(j) > 0)              ' hole: clockwise
                End If
            Next
            SbAdd "]"
        End If
    Next
    If exteriors = 1 Then SbAdd "}" Else SbAdd "]}"
End Sub

Private Function CsvCell(ByVal v As Variant) As String
    Dim s As String
    s = ValText(v)
    If InStr(s, ",") > 0 Or InStr(s, """") > 0 Or InStr(s, vbCr) > 0 Or InStr(s, vbLf) > 0 Then s = """" & Replace(s, """", """""") & """"
    CsvCell = s
End Function

Private Function WritePackage(ByVal tag As String, ByVal runId As String, ByVal ids As Object, ByVal existing As Collection) As Object
    Dim props As Object, k As Variant, first As Boolean, pth As Variant, c As Variant, firstPath As Boolean
    Dim fields As Object, names As Variant, v As Variant, line As String, m As Object, d As Object, lay As Variant
    Dim elementIds As New Collection, prev As New Collection, e As Variant, colors As Object, s As Variant, yrs As Variant
    Dim lrs As Object, byYear As Object, labelArr As Variant

    ' ---- county
    SbReset
    SbAdd "{""type"":""FeatureCollection"",""features"":[{""type"":""Feature"",""properties"":"
    Set props = CopyDict(mCounty)
    AddColorProps props, dCountyRgb, "Gray dashed"
    JsonWrite props
    SbAdd ",""geometry"":"
    SbCountyGeometry
    SbAdd "}]}"
    WriteTextFile mRunDir & "\county_" & tag & ".geojson", SbText()

    ' ---- road
    SbReset
    SbAdd "{""type"":""FeatureCollection"",""features"":["
    first = True
    For Each k In mKeys
        If Not first Then SbAdd ","
        first = False
        Set props = NewDict()
        props("RTE_BASE") = CStr(k)
        props("RTE_NM") = SortedKeys(mGroups(k)("names"))
        AddColorProps props, dRoadRgb, "Green"
        SbAdd "{""type"":""Feature"",""properties"":"
        JsonWrite props
        SbAdd ",""geometry"":{""type"":""MultiLineString"",""coordinates"":["
        firstPath = True
        For Each pth In mGroups(k)("paths")
            If Not firstPath Then SbAdd ","
            firstPath = False
            SbCoords pth
        Next
        SbAdd "]}}"
    Next
    If mSharedPaths.Count > 0 Then
        ' road sections the selected route shares with (and VDOT stores under) another route
        If Not first Then SbAdd ","
        Set props = NewDict()
        props("RTE_BASE") = "Shared road section"
        props("RTE_NM") = SortedKeys(mSharedInfo)
        props("_SHARED") = True
        AddColorProps props, dRoadRgb, "Green"
        SbAdd "{""type"":""Feature"",""properties"":"
        JsonWrite props
        SbAdd ",""geometry"":{""type"":""MultiLineString"",""coordinates"":["
        firstPath = True
        For Each pth In mSharedPaths
            If Not firstPath Then SbAdd ","
            firstPath = False
            SbCoords pth
        Next
        SbAdd "]}}"
    End If
    SbAdd "]}"
    WriteTextFile mRunDir & "\road_" & tag & ".geojson", SbText()

    ' ---- intersections
    SbReset
    SbAdd "{""type"":""FeatureCollection"",""features"":["
    first = True
    For Each c In mInts
        If Not first Then SbAdd ","
        first = False
        Set props = CopyDict(c("attrs"))
        props("_COORD_EPSG") = 4326
        props("_DGN_ELEMENT_ID") = c("element_id")
        props("_DGN_LABEL_ELEMENT_IDS") = CollToArray(c("label_element_ids"))
        props("_ROUTE_DISTANCE_M") = c("distance_m")
        props("_CONNECTING_ROUTES") = JoinColl(c("connecting"), "; ")
        props("_SELECTED_ROUTES") = JoinColl(c("selected"), "; ")
        props("_NOTE") = c("note")
        AddColorProps props, dIntRgb, IIf(dLight, "Teal", "Cyan")
        SbAdd "{""type"":""Feature"",""properties"":"
        JsonWrite props
        SbAdd ",""geometry"":{""type"":""Point"",""coordinates"":[" & NumText(c("x")) & "," & NumText(c("y")) & "]}}"
    Next
    SbAdd "]}"
    WriteTextFile mRunDir & "\intersections_" & tag & ".geojson", SbText()

    ' ---- crashes (GeoJSON + CSV)
    Set fields = NewDict()
    SbReset
    SbAdd "{""type"":""FeatureCollection"",""features"":["
    first = True
    For Each c In mCrashes
        If Not first Then SbAdd ","
        first = False
        Set props = CopyDict(c("attrs"))
        For Each k In c("attrs").Keys
            fields(CStr(k)) = True
        Next
        props("_SOURCE_LAYER") = c("layer")
        props("_SEV_NORM") = c("sev")
        props("_COORD_EPSG") = 4326
        If c.Exists("element_id") Then props("_DGN_ELEMENT_ID") = c("element_id") Else props("_DGN_ELEMENT_ID") = Null
        props("_GEOMETRY_SOURCE_LAYER") = c("geometry_source_layer")
        If c.Exists("map_sev") Then
            AddColorProps props, c("map_rgb"), IIf(dWantColor, SevColorName(c("map_sev")), "Single color")
            props("_MAP_SEV") = c("map_sev")
            props("_MAP_LABEL") = c("map_sev") & " - " & SevLabel(c("map_sev"))
        End If
        SbAdd "{""type"":""Feature"",""properties"":"
        JsonWrite props
        If ValidLonLat(c("x"), c("y")) Then
            SbAdd ",""geometry"":{""type"":""Point"",""coordinates"":[" & NumText(c("x")) & "," & NumText(c("y")) & "]}}"
        Else
            SbAdd ",""geometry"":null}"
        End If
    Next
    SbAdd "]}"
    WriteTextFile mRunDir & "\crashes_" & tag & ".geojson", SbText()

    names = SortedKeys(fields)
    SbReset
    line = "_DGN_ELEMENT_ID,_SOURCE_LAYER,_SEV_NORM,_COORD_EPSG,_X,_Y"
    For Each v In names
        line = line & "," & CsvCell(v)
    Next
    SbAdd line & vbCrLf
    For Each c In mCrashes
        If c.Exists("element_id") Then line = CsvCell(c("element_id")) Else line = ""
        line = line & "," & CsvCell(c("layer")) & "," & c("sev") & ",4326," & CsvCell(c("x")) & "," & CsvCell(c("y"))
        SbAdd line
        For Each v In names
            SbAdd "," & CsvCell(JV(c("attrs"), CStr(v)))
        Next
        SbAdd vbCrLf
    Next
    WriteTextFile mRunDir & "\crashes_" & tag & ".csv", SbText()

    ' ---- manifest (same layout as the Python version, so either tool recognizes the run)
    For Each e In gCreated
        elementIds.Add ElementIdText(e)
    Next
    For Each e In existing
        prev.Add ElementIdText(e)
    Next
    Set m = NewDict()
    m("generator") = GENERATOR_ID
    m("generator_host") = "MicroStation VBA"
    m("app_version") = APP_VERSION
    m("app_edition") = APP_EDITION
    m("build_date") = BUILD_DATE
    m("created_by") = Trim$(Mid$(CREATED_BY, InStr(CREATED_BY, ":") + 1))
    m("run_id") = runId
    m("status") = "staged"
    m("element_ids") = CollToArray(elementIds)
    m("previous_element_ids") = CollToArray(prev)
    m("created") = Format$(Now, "yyyy-mm-dd\Thh:nn:ss")
    m("dgn") = mDgnPath
    m("model") = gModel.name
    m("dgn_gcs") = GcsLabel()
    Set d = NewDict()
    d("name") = "MicroStation VBA": d("version") = Application.Version
    Set m("host") = d
    Set d = NewDict()
    d("name") = mCountyName: d("vdot_code") = mCode: d("fips") = JText(mCounty, "STCOFIPS")
    Set m("county") = d
    m("road_input") = mRoadIn
    m("routes") = CollToArray(mKeys)
    m("rte_nm_filter") = CollToArray(mRteNames)
    m("years") = CollToArray(mYears)
    Set d = NewDict()
    d("applied") = mMpApplied: d("label") = mMpLabel
    If mMpApplied Then
        d("from") = mMpFrom: d("to") = mMpTo
    Else
        d("from") = Null: d("to") = Null
    End If
    d("crash_field") = CRASH_MILEPOST_FIELD: d("tolerance") = MP_TOLERANCE
    Set lrs = NewDict()
    For Each k In SortedKeys(mLrs)
        lrs(CStr(k)) = mLrs(k)
    Next
    Set d("lrs_ranges_in_county") = lrs
    Set m("mileposts") = d
    Set m("collision_types") = mCollisionCounts
    m("collision_labels") = dCollision
    If IsEmpty(mMileEnds) Then
        m("mile_markers") = Array()
    Else
        Set d = NewDict()
        d("route") = CStr(mMileEnds(0))
        d("begin_milepost") = mMileEnds(1): d("begin_x") = mMileEnds(2): d("begin_y") = mMileEnds(3)
        d("end_milepost") = mMileEnds(4): d("end_x") = mMileEnds(5): d("end_y") = mMileEnds(6)
        d("element_ids") = CollToArray(mMileIds)
        Set m("mile_markers") = d
    End If
    m("milepost_interval_mi") = mOpt("milepost_interval")
    Dim mpLab As Collection, mpv As Variant
    Set mpLab = New Collection
    For Each mpv In mMpLabelIds
        Set d = NewDict()
        d("milepost") = mpv(0): d("x") = mpv(1): d("y") = mpv(2): d("element_ids") = mpv(3)
        mpLab.Add d
    Next
    Set m("milepost_labels") = mpLab
    Set m("shared_sections") = mSharedInfo
    m("shared_crashes") = mSharedCrashes
    Set d = NewDict()
    For Each lay In mLayers
        Set props = NewDict()
        props("url") = lay("url"): props("snapshot_lastEditDate") = lay("snapshot"): props("native_epsg") = lay("epsg")
        yrs = SortedKeys(lay("years"))
        props("years_available") = YearsArray(lay("years"))
        Set d(CStr(lay("name"))) = props
    Next
    Set m("sources") = d
    m("boundary_source") = URL_JURIS: m("route_source") = URL_ROUTES: m("portal") = PORTAL
    Set d = CopyDict(mIntSource)
    d("labels_enabled") = dLabels
    Set m("intersections") = d
    Set m("filters") = mFilters
    Set m("counts") = mCounts
    m("total") = mTotal
    Set byYear = NewDict()
    For Each k In SortedKeys(mByYear)
        Set byYear(CStr(k)) = mByYear(k)
    Next
    Set m("counts_by_year") = byYear
    m("duplicates_removed") = mDupCount
    m("no_geometry") = mNoGeom
    Set m("duplicate_conflicts") = mConflicts
    m("mapped_crashes") = mValid.Count
    m("marker_locations") = mLocations.Count
    m("coincident_locations") = mCoincident
    m("coordinate_epsg") = 4326
    Set d = NewDict()
    d("marker_radius_ft") = mOpt("marker_ft"): d("text_height_ft") = mOpt("text_ft"): d("theme") = mOpt("theme")
    d("table_text_rgb") = Array(255, 255, 255): d("marker_style") = "solid circle"
    Set m("appearance") = d
    Set d = NewDict()
    Set colors = NewDict()
    If dWantColor Then
        For Each s In SevOrder()
            colors(CStr(s)) = RgbHex(SevRgb(CStr(s), dLight))
        Next
    Else
        colors("all") = RgbHex(IIf(dLight, RGB(0, 100, 140), RGB(0, 200, 255)))
    End If
    Set d("crash_colors") = colors
    d("road") = RgbHex(dRoadRgb): d("county") = RgbHex(dCountyRgb): d("intersection") = RgbHex(dIntRgb)
    d("rule") = "Each crash takes the color of its drawn marker: the highest severity at its location."
    Set m("symbology") = d
    Set d = NewDict()
    d("library") = CRASH_ITEM_LIBRARY: d("item_type") = CRASH_ITEM_TYPE
    d("markers_tagged") = gItemsAttached: d("failures") = gItemFailures
    Set m("item_type") = d
    m("qc_outside_county_polygon") = mOutside
    Set d = NewDict()
    d("county") = LVL_COUNTY: d("road") = LVL_ROAD: d("crash") = LVL_CRASH: d("intersection") = LVL_INT
    d("intersection_label") = LVL_INT_LABEL: d("legend") = LVL_LEGEND: d("table") = LVL_TABLE
    d("collision_label") = LVL_COLLISION: d("milepost") = LVL_MILEPOST: d("milepost_label") = LVL_MP_LABEL
    Set m("levels") = d
    m("table") = dWantTable: m("colorized") = dWantColor
    m("field_name_mapping") = "GeoJSON/CSV keep full source field names (no shapefile truncation)."
    m("note") = "Dated VDOT snapshot. Coincident crashes share a marker ID; color shows highest severity."
    m("warnings") = CollToArray(gWarn)
    m("package") = mRunDir
    WriteTextFile mRunDir & "\manifest_" & tag & ".json", JsonText(m)
    Set WritePackage = m
End Function

Private Function YearsArray(ByVal ys As Object) As Variant
    Dim a() As Variant, i As Long, k As Variant
    If ys.Count = 0 Then YearsArray = Array(): Exit Function
    ReDim a(0 To ys.Count - 1)
    For Each k In SortedKeys(ys)
        a(i) = CLng(ys(k)): i = i + 1
    Next
    YearsArray = a
End Function

Private Function BuildReport(ByVal ids As Object, ByVal onLevelsBefore As Long, ByVal untracked As Long) As Collection
    Dim rep As New Collection, k As Variant, s As Variant, line As String, sum As Long, v As Variant
    rep.Add UCase$(APP_NAME) & " v" & APP_VERSION & " (" & APP_EDITION & ") - REPORT (" & Format$(Now, "yyyy-mm-dd\Thh:nn:ss") & ")"
    rep.Add CREATED_BY & "  |  Build " & BUILD_DATE
    rep.Add "DGN: " & mDgnPath & "  | model: " & gModel.name
    rep.Add "DGN GCS: " & GcsLabel() & " | units: " & MasterUnitLabel()
    rep.Add "Host: MicroStation " & Application.Version & " (VBA)"
    rep.Add "Transform: all service geometry requested in EPSG:4326 -> DGN GCS via MicroStation " & _
            "(LatLongFromLatLong + MasterUnitsFromLatLong). GeoJSON/CSV coordinate EPSG:4326."
    rep.Add "County: " & mCountyName & " (VDOT code " & mCode & ", FIPS " & JText(mCounty, "STCOFIPS") & ")"
    rep.Add "Road: " & mRoadLabel & " | RTE_NM: " & JoinColl(mRteNames, ", ")
    rep.Add "Mileposts: " & mMpLabel & IIf(mMpApplied, " (crash " & CRASH_MILEPOST_FIELD & " filter, +/- " & Fx(MP_TOLERANCE, 3) & " mi)", "")
    If mSharedInfo.Count > 0 Then
        rep.Add "Shared road sections (the selected route runs on another route; VDOT stores the line and its crashes under that route): " & _
                SharedSummary() & ". Crashes included from those sections: " & mSharedCrashes & "."
    End If
    rep.Add "Intersections: " & mInts.Count & " current VDOT GIS junctions, " & _
            IIf(dLabels, "solid triangles; " & INTERSECTION_DESCRIPTION & " labels; connecting routes in yellow", _
                "not drawn (intersection labels unchecked); exported only") & "."
    rep.Add "Intersection source: " & URL_INTERSECTIONS & " | snapshot: " & mIntSource("snapshot_lastEditDate") & " | method: " & _
            mIntSource("method") & " + " & Fx(INTERSECTION_TOLERANCE_M, 0) & "-meter route tolerance; not filtered by crash years."
    rep.Add "Years: " & mYearsTxt
    For Each k In mFilters.Keys
        rep.Add "Filter [" & k & "]: " & mFilters(k)
    Next
    rep.Add "Sources: " & mSnaps & " | " & PORTAL
    rep.Add "Total crashes: " & mTotal & " | mapped: " & mValid.Count & " | marker locations: " & mLocations.Count & _
            " | coincident locations: " & mCoincident & " | without coordinates: " & mNoGeom & " | duplicates removed: " & mDupCount
    line = ""
    For Each s In SevOrder()
        line = line & IIf(Len(line) > 0, ", ", "") & s & "=" & mCounts(CStr(s))
    Next
    rep.Add "By severity: " & line
    rep.Add "By year:"
    For Each k In SortedKeys(mByYear)
        line = "": sum = 0
        For Each s In SevOrder()
            line = line & IIf(Len(line) > 0, ", ", "") & s & "=" & mByYear(k)(CStr(s))
            sum = sum + mByYear(k)(CStr(s))
        Next
        rep.Add "  " & k & ": " & line & " (total " & sum & ")"
    Next
    If mUnknown.Count > 0 Then rep.Add "Unknown/unmapped severity values: " & JoinKeys(mUnknown, ", ")
    line = ""
    For Each k In SortedKeys(mCollisionCounts)
        line = line & IIf(Len(line) > 0, "; ", "") & k & "=" & mCollisionCounts(k)
    Next
    rep.Add "By collision type: " & line
    If Not IsEmpty(mMileEnds) Then
        rep.Add "Mile markers (" & CollapseSpaces(CStr(mMileEnds(0))) & "): BEGIN MP " & Fx(mMileEnds(1), 2) & "; END MP " & Fx(mMileEnds(4), 2) & "."
        If Not mMpLabelIds Is Nothing Then
            If mMpLabelIds.Count > 0 Then rep.Add "Milepost labels: " & mMpLabelIds.Count & " (every " & NumText(mOpt("milepost_interval")) & " mi)."
        End If
    End If
    rep.Add "Collision type labels on crashes: " & IIf(dCollision, "on", "off")
    rep.Add "QC: " & mOutside & " selected crashes plot outside the county polygon (positional discrepancy; still included " & _
            "because selection is by VDOT attribution)."
    line = ""
    For Each k In ids.Keys
        line = line & IIf(Len(line) > 0, ", ", "") & k & "=" & ids(k).Count
    Next
    rep.Add "Elements created: " & gCreated.Count & " (" & line & ") | pre-existing elements on crash-map levels: " & onLevelsBefore & _
            " | text/table items: " & dTableItems
    rep.Add "Crash Item Type " & CRASH_ITEM_LIBRARY & ":" & CRASH_ITEM_TYPE & " attached to " & gItemsAttached & " of " & mLocations.Count & " crash markers."
    rep.Add "Table: " & dWantTable & " | Colorized: " & dWantColor
    For Each v In mPartial
        rep.Add "Note: " & v
    Next
    rep.Add "Sizes: marker radius " & Fx(mOpt("marker_ft"), 2) & " feet; text height " & Fx(mOpt("text_ft"), 2) & " feet. Theme: " & _
            mOpt("theme") & ". Table text: white."
    rep.Add "Companion package: " & mRunDir
    rep.Add "Limitations: full crash attributes are in the companion GeoJSON/CSV keyed by element ID; route geometry is " & _
            "clipped to the county for display only."
    Set BuildReport = rep
End Function

' =====================================================================
' Google Earth KML (WGS84, drawing colors) from a run folder's GeoJSON
' =====================================================================
Private Function XmlEscape(ByVal s As String) As String
    If InStr(s, "&") > 0 Then s = Replace(s, "&", "&amp;")
    If InStr(s, "<") > 0 Then s = Replace(s, "<", "&lt;")
    If InStr(s, ">") > 0 Then s = Replace(s, ">", "&gt;")
    XmlEscape = s
End Function

Private Function LayerKind(ByVal base As String) As String
    Dim k As Variant
    For Each k In Array("intersections", "crashes", "road", "county")
        If LCase$(Left$(base, Len(k) + 1)) = k & "_" Then LayerKind = CStr(k): Exit Function
    Next
End Function

Private Function LayerTitle(ByVal kind As String, ByVal base As String) As String
    Select Case kind
        Case "intersections": LayerTitle = "VDOT intersections"
        Case "crashes": LayerTitle = "Crashes"
        Case "road": LayerTitle = "Selected route"
        Case "county": LayerTitle = "County boundary"
        Case Else: LayerTitle = base
    End Select
End Function

' "#RRGGBB" -> KML "aabbggrr"
Private Function KmlColor(ByVal hexRgb As String) As String
    Dim h As String, i As Long, ok As Boolean
    h = hexRgb
    If Left$(h, 1) = "#" Then h = Mid$(h, 2)
    ok = (Len(h) = 6)
    For i = 1 To Len(h)
        If InStr("0123456789ABCDEFabcdef", Mid$(h, i, 1)) = 0 Then ok = False
    Next
    If Not ok Then h = "969696"
    KmlColor = LCase$("ff" & Mid$(h, 5, 2) & Mid$(h, 3, 2) & Mid$(h, 1, 2))
End Function

Private Function KmlCoordText(ByVal seq As Object) As String
    Dim a() As String, i As Long, p As Variant
    If seq Is Nothing Then Exit Function
    If seq.Count = 0 Then Exit Function
    ReDim a(0 To seq.Count - 1)
    For Each p In seq
        a(i) = Fx(p(1), 8) & "," & Fx(p(2), 8) & ",0"
        i = i + 1
    Next
    KmlCoordText = Join(a, " ")
End Function

Private Function KmlLine(ByVal seq As Object) As String
    If seq.Count < 2 Then Exit Function
    KmlLine = "<LineString><tessellate>1</tessellate><coordinates>" & KmlCoordText(seq) & "</coordinates></LineString>"
End Function

Private Function KmlPolygon(ByVal rings As Object) As String
    Dim r As Variant, out As String, first As Boolean
    first = True
    For Each r In rings
        If r.Count >= 4 Then
            If first Then
                out = "<Polygon><tessellate>1</tessellate><outerBoundaryIs><LinearRing><coordinates>" & KmlCoordText(r) & _
                      "</coordinates></LinearRing></outerBoundaryIs>"
                first = False
            Else
                out = out & "<innerBoundaryIs><LinearRing><coordinates>" & KmlCoordText(r) & "</coordinates></LinearRing></innerBoundaryIs>"
            End If
        End If
    Next
    If Len(out) > 0 Then out = out & "</Polygon>"
    KmlPolygon = out
End Function

Private Function KmlMulti(ByVal parts As Collection) As String
    If parts.Count = 0 Then Exit Function
    If parts.Count = 1 Then KmlMulti = parts(1) Else KmlMulti = "<MultiGeometry>" & JoinColl(parts, "") & "</MultiGeometry>"
End Function

' GeoJSON geometry (lon/lat) -> KML geometry XML; "" for empty or malformed geometry.
Private Function KmlGeometry(ByVal geometry As Object) As String
    Dim kind As String, coords As Object, parts As New Collection, c As Variant, s As String, one As Collection
    If geometry Is Nothing Then Exit Function
    On Error GoTo Bad
    kind = JText(geometry, "type")
    Set coords = JO(geometry, "coordinates")
    If coords Is Nothing Then Exit Function
    Select Case kind
        Case "Point"
            Set one = New Collection
            one.Add coords
            KmlGeometry = "<Point><coordinates>" & KmlCoordText(one) & "</coordinates></Point>"
        Case "LineString"
            KmlGeometry = KmlLine(coords)
        Case "MultiLineString"
            For Each c In coords
                s = KmlLine(c)
                If Len(s) > 0 Then parts.Add s
            Next
            KmlGeometry = KmlMulti(parts)
        Case "Polygon"
            KmlGeometry = KmlPolygon(coords)
        Case "MultiPolygon"
            For Each c In coords
                s = KmlPolygon(c)
                If Len(s) > 0 Then parts.Add s
            Next
            KmlGeometry = KmlMulti(parts)
    End Select
    Exit Function
Bad:
    KmlGeometry = ""
End Function

Private Function KmlValue(ByVal key As String, ByVal props As Object) As String
    Dim v As Variant
    If Not props.Exists(key) Then Exit Function
    If IsObject(props(key)) Then
        If props(key) Is Nothing Then Exit Function
        If TypeName(props(key)) = "Collection" Then
            KmlValue = JoinValues(props(key), "; ")
        Else
            KmlValue = JsonText(props(key))
        End If
        Exit Function
    End If
    v = props(key)
    If key = "CRASH_DT" And IsNum(v) Then
        KmlValue = EpochMsToDate(v)
    Else
        KmlValue = ValText(v)
    End If
End Function

Private Function JoinValues(ByVal c As Object, ByVal sep As String) As String
    Dim v As Variant, s As String
    For Each v In c
        If Not IsObject(v) Then
            If Len(s) > 0 Then s = s & sep
            s = s & ValText(v)
        End If
    Next
    JoinValues = s
End Function

Private Function KmlHidden(ByVal key As String) As Boolean
    If Left$(key, 1) <> "_" Then Exit Function
    Select Case key
        Case "_COORD_EPSG", "_MAP_R", "_MAP_G", "_MAP_B", "_MAP_HEX", "_MAP_SEV", "_SEV_NORM"
            KmlHidden = True
        Case Else
            KmlHidden = (Left$(key, 5) = "_DGN_" Or Left$(key, 16) = "_GEOMETRY_SOURCE")
    End Select
End Function

Private Function KmlDescription(ByVal props As Object) As String
    Dim plain As Object, internal As Object, k As Variant, rows As String, pass As Long, value As String, label As String
    Set plain = NewDict(): Set internal = NewDict()
    For Each k In props.Keys
        If Left$(CStr(k), 1) = "_" Then internal(CStr(k)) = True Else plain(CStr(k)) = True
    Next
    For pass = 1 To 2
        For Each k In SortedKeys(IIf(pass = 1, plain, internal))
            If Not KmlHidden(CStr(k)) Then
                value = KmlValue(CStr(k), props)
                If Len(value) > 0 Then
                    label = CStr(k)
                    Do While Left$(label, 1) = "_"
                        label = Mid$(label, 2)
                    Loop
                    rows = rows & "<tr><td><b>" & XmlEscape(label) & "</b></td><td>" & XmlEscape(value) & "</td></tr>"
                End If
            End If
        Next
    Next
    KmlDescription = "<table border=""1"" cellpadding=""2"" cellspacing=""0"">" & rows & "</table>"
End Function

Private Function KmlPlacemarkName(ByVal kind As String, ByVal props As Object) As String
    Dim label As String, s As String
    Select Case kind
        Case "crashes"
            label = KmlValue("_MAP_LABEL", props)
            If Len(label) = 0 Then label = KmlValue("_SEV_NORM", props)
            s = Trim$("Crash " & KmlValue("DOCUMENT_NBR", props))
            If Len(label) > 0 Then s = s & " (" & label & ")"
        Case "intersections"
            s = KmlValue(INTERSECTION_DESCRIPTION, props)
            If Len(s) = 0 Then s = "Intersection " & KmlValue("INTERSECTION_ID", props)
        Case "road"
            s = KmlValue("RTE_NM", props)
            If Len(s) = 0 Then s = KmlValue("RTE_BASE", props)
            If Len(s) = 0 Then s = "Route"
        Case "county"
            s = KmlValue("NAMELSAD", props)
            If Len(s) = 0 Then s = KmlValue("NAME", props)
            If Len(s) = 0 Then s = "County boundary"
    End Select
    KmlPlacemarkName = s
End Function

Private Function KmlStyle(ByVal kind As String, ByVal hexRgb As String, ByVal labels As Boolean, ByRef sid As String) As String
    Dim color As String, body As String, h As String
    h = hexRgb
    If Left$(h, 1) = "#" Then h = Mid$(h, 2)
    If Len(h) = 0 Then h = "default"
    sid = IIf(Len(kind) > 0, kind, "layer") & "_" & h
    color = KmlColor(hexRgb)
    Select Case kind
        Case "crashes"
            body = "<IconStyle><color>" & color & "</color><scale>0.8</scale><Icon><href>" & _
                   "http://maps.google.com/mapfiles/kml/shapes/placemark_circle.png</href></Icon></IconStyle>" & _
                   "<LabelStyle><scale>0</scale></LabelStyle>"
        Case "intersections"
            body = "<IconStyle><color>" & color & "</color><scale>1.0</scale><Icon><href>" & _
                   "http://maps.google.com/mapfiles/kml/shapes/triangle.png</href></Icon></IconStyle>" & _
                   "<LabelStyle><scale>" & IIf(labels, "0.8", "0") & "</scale></LabelStyle>"
        Case "county"
            body = "<LineStyle><color>" & color & "</color><width>2</width></LineStyle>" & _
                   "<PolyStyle><fill>0</fill><outline>1</outline></PolyStyle>"
        Case Else
            body = "<LineStyle><color>" & color & "</color><width>4</width></LineStyle>"
    End Select
    KmlStyle = "<Style id=""" & sid & """>" & body & "</Style>"
End Function

Private Function KmlDocument(ByVal name As String, ByVal description As String, ByVal styles As String, ByVal folders As String) As String
    KmlDocument = "<?xml version=""1.0"" encoding=""UTF-8""?>" & vbLf & _
                  "<kml xmlns=""http://www.opengis.net/kml/2.2""><Document><name>" & XmlEscape(name) & "</name><open>1</open>" & _
                  "<description>" & XmlEscape(description) & "</description>" & styles & folders & "</Document></kml>" & vbLf
End Function

Private Function IsIsoDate(ByVal s As String) As Boolean
    IsIsoDate = (s Like "####-##-##")
End Function

' The newest folder (itself, or a run_* child) that holds crash-map GeoJSON; "" when none.
Public Function LatestRunDir(ByVal folder As String) As String
    Dim name As String, best As String, bestTime As Date, t As Date, candidate As String
    If Right$(folder, 1) = "\" Then folder = Left$(folder, Len(folder) - 1)
    If Not FolderExists(folder) Then Exit Function
    If Len(Dir$(folder & "\*.geojson")) > 0 Then LatestRunDir = folder: Exit Function
    name = Dir$(folder & "\run_*", vbDirectory)
    Do While Len(name) > 0
        candidate = folder & "\" & name
        If FolderExists(candidate) Then
            t = FileDateTime(candidate)
            If Len(best) = 0 Or t > bestTime Then best = candidate: bestTime = t
        End If
        name = Dir$()
    Loop
    If Len(best) > 0 Then
        If Len(Dir$(best & "\*.geojson")) > 0 Then LatestRunDir = best
    End If
End Function

' Writes <run>\kml\<layer>.kml and crash_map.kml (all layers). Returns the kml folder.
Public Function ExportKml(ByVal runDir As String) As String
    Dim files As New Collection, name As String, f As Variant, manifest As Object, labels As Boolean, title As String, about As String
    Dim yrs As Object, yearsTxt As String, mp As Object, target As String, data As Object, base As String, kind As String
    Dim feats As Object, feat As Variant, props As Object, geom As String, sid As String, styleXml As String, styles As Object
    Dim marks As String, when As String, folderXml As String, layerStyles As String, k As Variant, n As Long, skipped As Long
    Dim allStyles As Object, folderByKind As Object, stylesByKind As Object, summary As String, part As String, v As Variant
    If Right$(runDir, 1) = "\" Then runDir = Left$(runDir, Len(runDir) - 1)
    name = Dir$(runDir & "\*.geojson")
    Do While Len(name) > 0
        files.Add name
        name = Dir$()
    Loop
    If files.Count = 0 Then Fail "No crash-map GeoJSON exports were found in " & runDir & "."
    Set manifest = NewDict()
    name = Dir$(runDir & "\manifest_*.json")
    If Len(name) > 0 Then
        On Error Resume Next
        Set manifest = JsonParse(ReadTextFile(runDir & "\" & name))
        If Err.number <> 0 Then Set manifest = NewDict(): Err.Clear
        On Error GoTo 0
    End If
    labels = True
    If Not JO(manifest, "intersections") Is Nothing Then
        If JV(JO(manifest, "intersections"), "labels_enabled") = False Then labels = False
    End If
    Set yrs = JO(manifest, "years")
    If Not yrs Is Nothing Then
        If yrs.Count > 1 Then
            yearsTxt = ValText(yrs(1)) & "-" & ValText(yrs(yrs.Count))
        ElseIf yrs.Count = 1 Then
            yearsTxt = ValText(yrs(1))
        End If
    End If
    title = "Virginia Crash Map"
    For Each v In Array(JText(JO(manifest, "county"), "name"), JText(manifest, "road_input"))
        If Len(v) > 0 Then title = title & " - " & v
    Next
    Set mp = JO(manifest, "mileposts")
    If JV(mp, "applied") = True Then title = title & " - " & JText(mp, "label")
    If Len(yearsTxt) > 0 Then title = title & " - " & yearsTxt
    about = title & " | " & CREATED_BY & " | Version " & IIf(Len(JText(manifest, "app_version")) > 0, JText(manifest, "app_version"), APP_VERSION) & _
            " | Build " & IIf(Len(JText(manifest, "build_date")) > 0, JText(manifest, "build_date"), BUILD_DATE) & _
            " | Run " & IIf(Len(JText(manifest, "run_id")) > 0, JText(manifest, "run_id"), Mid$(runDir, InStrRev(runDir, "\") + 1)) & _
            " | WGS84 (EPSG:4326). Colors match the DGN drawing."
    target = runDir & "\kml"
    EnsureFolder target
    Set allStyles = NewDict(): Set folderByKind = NewDict(): Set stylesByKind = NewDict()
    For Each f In files
        Status "Writing KML: " & f
        Set data = JsonParse(ReadTextFile(runDir & "\" & f))
        base = Left$(CStr(f), InStrRev(CStr(f), ".") - 1)
        kind = LayerKind(base)
        Set feats = JO(data, "features")
        Set styles = NewDict()
        n = 0: skipped = 0
        SbReset
        If Not feats Is Nothing Then
            For Each feat In feats
                Set props = JO(feat, "properties")
                If props Is Nothing Then Set props = NewDict()
                geom = KmlGeometry(JO(feat, "geometry"))
                If Len(geom) = 0 Then
                    skipped = skipped + 1
                Else
                    styleXml = KmlStyle(kind, KmlValue("_MAP_HEX", props), labels, sid)
                    styles(sid) = styleXml
                    when = ""
                    If kind = "crashes" Then when = KmlValue("CRASH_DT", props)
                    part = KmlDescription(props)
                    SbAdd "<Placemark><name>" & XmlEscape(KmlPlacemarkName(kind, props)) & "</name>"
                    If IsIsoDate(when) Then SbAdd "<TimeStamp><when>" & when & "</when></TimeStamp>"
                    SbAdd "<styleUrl>#" & sid & "</styleUrl><description>" & XmlEscape(part) & "</description>"
                    SbAdd geom
                    SbAdd "</Placemark>"
                    n = n + 1
                End If
            Next
        End If
        marks = SbText()
        folderXml = "<Folder><name>" & XmlEscape(LayerTitle(kind, base)) & "</name><open>0</open>" & marks & "</Folder>"
        layerStyles = ""
        If Len(kind) = 0 Then kind = base
        If Not stylesByKind.Exists(kind) Then Set stylesByKind(kind) = NewDict()
        For Each k In styles.Keys
            layerStyles = layerStyles & styles(k)
            stylesByKind(kind)(CStr(k)) = styles(k)
        Next
        WriteTextFile target & "\" & base & ".kml", KmlDocument(title & " - " & LayerTitle(LayerKind(base), base), about, layerStyles, folderXml)
        folderByKind(kind) = folderByKind(kind) & folderXml
        summary = summary & vbCrLf & "  " & base & ".kml: " & n & " features" & IIf(skipped > 0, " (" & skipped & " without geometry)", "")
        DoEvents
    Next
    ' later folders draw on top: county, road, crashes, intersections (styles in the same order)
    folderXml = "": layerStyles = ""
    For Each k In folderByKind.Keys
        If LayerKind(CStr(k) & "_") = "" Then
            folderXml = folderXml & folderByKind(k)
            For Each v In stylesByKind(k).Keys
                If Not allStyles.Exists(CStr(v)) Then allStyles(CStr(v)) = True: layerStyles = layerStyles & stylesByKind(k)(v)
            Next
        End If
    Next
    For Each k In Array("county", "road", "crashes", "intersections")
        If folderByKind.Exists(CStr(k)) Then
            folderXml = folderXml & folderByKind(CStr(k))
            For Each v In stylesByKind(CStr(k)).Keys
                If Not allStyles.Exists(CStr(v)) Then allStyles(CStr(v)) = True: layerStyles = layerStyles & stylesByKind(CStr(k))(v)
            Next
        End If
    Next
    WriteTextFile target & "\crash_map.kml", KmlDocument(title, about, layerStyles, folderXml)
    LogMsg "KML created in " & target & " (open crash_map.kml in Google Earth for all layers):" & summary
    ExportKml = target
End Function

' KML for a run folder (or the newest run in an export folder), with a message. Returns the kml folder or "".
Public Function CreateKmlInteractive(ByVal folder As String) As String
    Dim runDir As String, target As String
    On Error GoTo Failed
    runDir = LatestRunDir(folder)
    If Len(runDir) = 0 Then Fail "No crash-map GIS exports (GeoJSON) were found in " & folder & "."
    target = ExportKml(runDir)
    Status "KML created in " & target
    If Not mUnattended Then
        MsgBox "Google Earth KML files were created in:" & vbCrLf & target & vbCrLf & vbCrLf & _
               "Open crash_map.kml to see every layer with the drawing colors.", vbInformation, AppTitle()
    End If
    CreateKmlInteractive = target
    Exit Function
Failed:
    If Not mUnattended Then MsgBox "KML export failed: " & Err.description, vbExclamation, AppTitle()
    Status "KML export failed: " & Err.description
End Function

