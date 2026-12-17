Attribute VB_Name = "modCrashDraw"
Option Explicit
Option Private Module
' =====================================================================
' Virginia Roadway Crash Map (VBA) - MicroStation drawing helpers
' =====================================================================

Public Const CRASH_ITEM_LIBRARY As String = "VA_Crash_Map"
Public Const CRASH_ITEM_TYPE As String = "Crash"

Public gModel As ModelReference
Public gGcs As GeographicCoordinateSystem
Public gLL84 As GeographicCoordinateSystem
Public gMuPerMeter As Double            ' master units per meter
Public gCreated As Collection           ' every element added by this run
Public gItemsAttached As Long
Public gItemFailures As Long
Public gTextRgb As Long                 ' RGB() of table / legend text
Public gBoundsSet As Boolean
Public gXmin As Double, gYmin As Double, gXmax As Double, gYmax As Double

Private mColors As Object               ' RGB long -> internal color
Private mWidths As Object               ' "h|text" -> measured width
Private mFont As Font
Private mFontChecked As Boolean
Private mAnnotWas As Boolean, mAnnotSaved As Boolean
Private mItemType As ItemType
Private mItemLib As ItemTypeLibrary
Private mItemTried As Boolean
Private mDashStyle As LineStyle

' ---------------------------------------------------------------- session
Public Sub DgnInit()
    Dim mu As MeasurementUnit
    Set gModel = ActiveModelReference
    If gModel Is Nothing Then Fail "No active model. Open a DGN file first."
    If gModel.IsReadOnly Then Fail "The active DGN is read-only; the crash map cannot be drawn."
    Set gGcs = Nothing
    On Error Resume Next
    Set gGcs = gModel.GetGCS(True)
    On Error GoTo 0
    If gGcs Is Nothing Then
        Fail "The active model has no geographic coordinate system." & vbCrLf & _
             "Assign the correct GCS (Utilities > Geographic Coordinate System) and re-run." & vbCrLf & _
             "This macro will not guess a coordinate system."
    End If
    Set gLL84 = Application.CreateGCSFromKeyName("LL84")
    If gLL84 Is Nothing Then Fail "MicroStation's WGS84 (LL84) coordinate system is unavailable."
    mu = gModel.MasterUnit
    If mu.UnitsPerBaseDenominator = 0 Or mu.UnitsPerBaseNumerator <= 0 Then Fail "The active model has invalid master units."
    gMuPerMeter = mu.UnitsPerBaseNumerator / mu.UnitsPerBaseDenominator
    Set gCreated = New Collection
    Set mColors = NewDict()
    Set mWidths = NewDict()
    Set mFont = Nothing: mFontChecked = False
    Set mItemType = Nothing: Set mItemLib = Nothing: mItemTried = False
    Set mDashStyle = Nothing
    gItemsAttached = 0: gItemFailures = 0
    gBoundsSet = False
    gTextRgb = RGB(255, 255, 255)
End Sub

' Text is placed at true model size: annotation scale is switched off while drawing.
Public Sub BeginDrawing()
    On Error Resume Next
    mAnnotWas = ActiveSettings.AnnotationScaleEnabled
    If Err.number = 0 Then
        mAnnotSaved = True
        ActiveSettings.AnnotationScaleEnabled = False
    End If
    Err.Clear
End Sub

Public Sub EndDrawing()
    On Error Resume Next
    If mAnnotSaved Then ActiveSettings.AnnotationScaleEnabled = mAnnotWas
    mAnnotSaved = False
    Err.Clear
End Sub

Public Function GcsLabel() As String
    On Error Resume Next
    GcsLabel = gGcs.name & " | " & gGcs.description
End Function

Public Function MasterUnitLabel() As String
    Dim mu As MeasurementUnit
    mu = gModel.MasterUnit
    MasterUnitLabel = mu.label
End Function

' WGS84 longitude/latitude -> master units, through MicroStation's GCS engine (datum shift included).
Public Function ToMU(ByVal lon As Double, ByVal lat As Double) As Point3d
    Dim g As GeoPoint3D, p As Point3d
    g.Longitude = lon: g.Latitude = lat: g.Elevation = 0
    g = gLL84.LatLongFromLatLong(g, gGcs)
    p = gGcs.MasterUnitsFromLatLong(g)
    p.Z = 0
    ToMU = p
End Function

Public Function ElementIdText(ByVal ele As Element) As String
    ElementIdText = DLongToString(ele.id)
End Function

' ---------------------------------------------------------------- levels / colors
Public Function GetLevel(ByVal name As String, ByRef created As Boolean) As Level
    Dim lv As Level
    Set lv = ActiveDesignFile.levels.Find(name)
    created = False
    If lv Is Nothing Then
        Set lv = ActiveDesignFile.AddNewLevel(name)
        ActiveDesignFile.levels.Rewrite
        created = True
    End If
    Set GetLevel = lv
End Function

Public Function FindLevel(ByVal name As String) As Level
    Set FindLevel = ActiveDesignFile.levels.Find(name)
End Function

Public Function ColorOf(ByVal rgbValue As Long) As Long
    Dim k As String
    k = CStr(rgbValue)
    If Not mColors.Exists(k) Then mColors(k) = gModel.InternalColorFromRGBColor(rgbValue)
    ColorOf = mColors(k)
End Function

Public Function RgbHex(ByVal rgbValue As Long) As String
    RgbHex = "#" & Right$("0" & Hex$(rgbValue And 255), 2) & Right$("0" & Hex$((rgbValue \ 256) And 255), 2) & _
             Right$("0" & Hex$((rgbValue \ 65536) And 255), 2)
End Function

' ---------------------------------------------------------------- element creation
Private Sub Track(ByVal x As Double, ByVal y As Double)
    If Not gBoundsSet Then
        gXmin = x: gXmax = x: gYmin = y: gYmax = y
        gBoundsSet = True
    Else
        If x < gXmin Then gXmin = x
        If x > gXmax Then gXmax = x
        If y < gYmin Then gYmin = y
        If y > gYmax Then gYmax = y
    End If
End Sub

Private Function Finish(ByVal ele As Element, ByVal lv As Level, ByVal rgbValue As Long, ByVal weight As Long) As String
    Set ele.Level = lv
    ele.color = ColorOf(rgbValue)
    ele.LineWeight = weight
    gModel.AddElement ele
    gCreated.Add ele
    Finish = ElementIdText(ele)
End Function

' Line string(s); long paths are split below MicroStation's vertex limit. Returns the element IDs.
Public Function AddLineString(ByRef pts() As Point3d, ByVal n As Long, ByVal lv As Level, ByVal rgbValue As Long, _
                              ByVal weight As Long, Optional ByVal dashed As Boolean = False) As Collection
    Const CHUNK As Long = 4900
    Dim ids As New Collection, i As Long, m As Long, j As Long, part() As Point3d, ele As LineElement
    i = 0
    Do While i < n - 1
        m = n - i
        If m > CHUNK + 1 Then m = CHUNK + 1
        ReDim part(0 To m - 1)
        For j = 0 To m - 1
            part(j) = pts(i + j)
        Next
        Set ele = CreateLineElement1(Nothing, part)
        If dashed Then
            If mDashStyle Is Nothing Then
                On Error Resume Next
                Set mDashStyle = ActiveDesignFile.LineStyles.Find("2")
                On Error GoTo 0
            End If
            If Not mDashStyle Is Nothing Then Set ele.LineStyle = mDashStyle
        End If
        ids.Add Finish(ele, lv, rgbValue, weight)
        i = i + CHUNK
    Loop
    Set AddLineString = ids
End Function

Public Function AddLine(ByRef a As Point3d, ByRef b As Point3d, ByVal lv As Level, ByVal rgbValue As Long, ByVal weight As Long) As String
    Dim ele As LineElement
    Set ele = CreateLineElement2(Nothing, a, b)
    AddLine = Finish(ele, lv, rgbValue, weight)
End Function

Public Function AddCircle(ByRef center As Point3d, ByVal radius As Double, ByVal lv As Level, ByVal rgbValue As Long, _
                          ByVal filled As Boolean) As Element
    Dim ele As EllipseElement
    Set ele = CreateEllipseElement2(Nothing, center, radius, radius, Matrix3dIdentity, IIf(filled, msdFillModeFilled, msdFillModeNotFilled))
    If filled Then ele.FillColor = ColorOf(rgbValue)
    Finish ele, lv, rgbValue, 1
    Set AddCircle = ele
End Function

Public Function AddTriangle(ByRef center As Point3d, ByVal radius As Double, ByVal lv As Level, ByVal rgbValue As Long) As String
    Const PI As Double = 3.14159265358979
    Dim pts(0 To 3) As Point3d, i As Long, ang As Double, ele As ShapeElement
    For i = 0 To 3
        ang = PI / 2 + 2 * PI * (i Mod 3) / 3
        pts(i).x = center.x + radius * Cos(ang)
        pts(i).y = center.y + radius * Sin(ang)
        pts(i).Z = 0
    Next
    Set ele = CreateShapeElement1(Nothing, pts, msdFillModeFilled)
    ele.FillColor = ColorOf(rgbValue)
    AddTriangle = Finish(ele, lv, rgbValue, 1)
End Function

' Filled diamond (begin / end mile markers).
Public Function AddDiamond(ByRef center As Point3d, ByVal radius As Double, ByVal lv As Level, ByVal rgbValue As Long) As String
    Dim pts(0 To 4) As Point3d, ele As ShapeElement
    pts(0).X = center.X + radius: pts(0).Y = center.Y
    pts(1).X = center.X: pts(1).Y = center.Y + radius
    pts(2).X = center.X - radius: pts(2).Y = center.Y
    pts(3).X = center.X: pts(3).Y = center.Y - radius
    pts(4) = pts(0)
    Set ele = CreateShapeElement1(Nothing, pts, msdFillModeFilled)
    ele.FillColor = ColorOf(rgbValue)
    AddDiamond = Finish(ele, lv, rgbValue, 1)
End Function

' Filled closed shape through the given points (milepost label panel); its extent is tracked for fit view.
Public Function AddFilledShape(ByRef pts() As Point3d, ByVal lv As Level, ByVal rgbValue As Long) As String
    Dim ele As ShapeElement, i As Long
    Set ele = CreateShapeElement1(Nothing, pts, msdFillModeFilled)
    ele.FillColor = ColorOf(rgbValue)
    For i = LBound(pts) To UBound(pts)
        Track pts(i).X, pts(i).Y
    Next
    AddFilledShape = Finish(ele, lv, rgbValue, 1)
End Function

' ---------------------------------------------------------------- text
Private Function NewText(ByVal s As String, ByVal x As Double, ByVal y As Double, ByVal h As Double) As TextElement
    Dim t As TextElement
    Set t = CreateTextElement1(Nothing, s, Point3dFromXY(x, y), Matrix3dIdentity)
    If Not mFontChecked Then
        mFontChecked = True
        On Error Resume Next
        Set mFont = ActiveDesignFile.Fonts.Find(msdFontTypeWindowsTrueType, "Arial")
        On Error GoTo 0
    End If
    If Not mFont Is Nothing Then Set t.TextStyle.Font = mFont
    t.TextStyle.height = h
    t.TextStyle.width = h
    t.TextStyle.Justification = msdTextJustificationLeftTop
    Set NewText = t
End Function

Public Function MeasureText(ByVal s As String, ByVal h As Double) As Double
    Dim k As String, t As TextElement, r As Range3d
    If Len(s) = 0 Then Exit Function
    k = Fx(h, 4) & "|" & s
    If Not mWidths.Exists(k) Then
        Set t = NewText(s, 0, 0, h)
        r = t.Range
        mWidths(k) = r.High.x - r.Low.x
    End If
    MeasureText = mWidths(k)
End Function

' Place one line of text with its top-left corner at (xLeft, yTop). Returns the element ID.
Public Function AddText(ByVal s As String, ByVal xLeft As Double, ByVal yTop As Double, ByVal h As Double, _
                        ByVal lv As Level, ByVal rgbValue As Long) As String
    Dim t As TextElement, r As Range3d
    Set t = NewText(s, xLeft, yTop, h)
    r = t.Range
    ' Align the measured left edge with xLeft, exactly like the Python version.
    If Abs(r.Low.x - xLeft) > h * 0.001 Then t.Move Point3dFromXY(xLeft - r.Low.x, 0)
    AddText = Finish(t, lv, rgbValue, 0)
    Track xLeft, yTop
    Track xLeft + MeasureText(s, h), yTop - h
End Function

Public Function WrapLines(ByVal text As String, ByVal h As Double, ByVal maxWidth As Double) As Collection
    Dim lines As New Collection, words() As String, i As Long, current As String, candidate As String, cut As Long
    words = Split(CollapseSpaces(text), " ")
    For i = LBound(words) To UBound(words)
        If Len(words(i)) > 0 Then
            candidate = Trim$(current & " " & words(i))
            If Len(current) > 0 And MeasureText(candidate, h) > maxWidth Then
                lines.Add current
                current = words(i)
            Else
                current = candidate
            End If
            Do While Len(current) > 1 And MeasureText(current, h) > maxWidth
                cut = Len(current) - 1
                Do While cut > 1 And MeasureText(Left$(current, cut), h) > maxWidth
                    cut = cut - 1
                Loop
                lines.Add Left$(current, cut)
                current = Mid$(current, cut + 1)
            Loop
        End If
    Next
    If Len(current) > 0 Then lines.Add current
    Set WrapLines = lines
End Function

' Wrapped paragraph starting at y; y is moved below the paragraph. Returns the number of lines.
Public Function WrappedText(ByVal text As String, ByVal x As Double, ByRef y As Double, ByVal h As Double, _
                            ByVal lv As Level, ByVal maxWidth As Double, ByVal rgbValue As Long) As Long
    Dim ln As Variant, lines As Collection
    Set lines = WrapLines(text, h, maxWidth)
    For Each ln In lines
        AddText CStr(ln), x, y, h, lv, rgbValue
        y = y - h * 1.5
    Next
    WrappedText = lines.Count
End Function

' ---------------------------------------------------------------- existing output
' Elements on the given levels: Collection of Element.
Public Function ElementsOnLevels(ByVal levels As Collection) As Collection
    Dim out As New Collection, sc As ElementScanCriteria, ee As ElementEnumerator, lv As Variant
    Set ElementsOnLevels = out
    If levels.Count = 0 Then Exit Function
    Set sc = New ElementScanCriteria
    sc.ExcludeAllLevels
    For Each lv In levels
        sc.IncludeLevel lv
    Next
    Set ee = gModel.GraphicalElementCache.Scan(sc)
    Do While ee.MoveNext
        out.Add ee.current
    Loop
End Function

Public Function RemoveElements(ByVal elements As Collection) As Long
    Dim e As Variant, n As Long
    For Each e In elements
        On Error Resume Next
        gModel.RemoveElement e
        If Err.number = 0 Then n = n + 1
        Err.Clear
        On Error GoTo 0
    Next
    RemoveElements = n
End Function

' Undo a failed run: remove everything this run added.
Public Sub RollbackCreated()
    If gCreated Is Nothing Then Exit Sub
    RemoveElements gCreated
    Set gCreated = New Collection
End Sub

' ---------------------------------------------------------------- view
Public Function FitView(ByVal xmin As Double, ByVal ymin As Double, ByVal xmax As Double, ByVal ymax As Double) As String
    Dim v As View, i As Long, idx As Long, ext As Point3d, org As Point3d
    Dim w As Double, h As Double, aspect As Double, cx As Double, cy As Double
    On Error Resume Next
    idx = CommandState.LastView.Index
    If Err.number <> 0 Then idx = 0: Err.Clear
    On Error GoTo 0
    If idx >= 1 And idx <= 8 Then
        If Not ActiveDesignFile.Views(idx).IsOpen Then idx = 0
    End If
    If idx < 1 Or idx > 8 Then
        For i = 1 To 8
            If ActiveDesignFile.Views(i).IsOpen Then idx = i: Exit For
        Next
    End If
    If idx < 1 Or idx > 8 Then FitView = "No open view to fit.": Exit Function
    Set v = ActiveDesignFile.Views(idx)
    ext = v.Extents
    org = v.Origin
    If ext.x <= 0 Or ext.y <= 0 Then FitView = "The view has invalid extents.": Exit Function
    aspect = ext.x / ext.y
    w = (xmax - xmin) * 1.08: h = (ymax - ymin) * 1.08
    If w <= 0 Or h <= 0 Then FitView = "Nothing to fit.": Exit Function
    If w / h > aspect Then h = w / aspect Else w = h * aspect
    cx = (xmin + xmax) / 2: cy = (ymin + ymax) / 2
    org.x = cx - w / 2: org.y = cy - h / 2
    ext.x = w: ext.y = h
    v.Origin = org
    v.Extents = ext
    v.Redraw
    FitView = "View " & idx & " fitted to the roadway, crashes and annotation."
End Function

' ---------------------------------------------------------------- Item Type
' Property list: name, kind (S string / I integer / D double), crash source field ("" = computed).
Public Function CrashItemProperties() As Variant
    CrashItemProperties = Array( _
        Array("DocumentNumber", "S", "DOCUMENT_NBR"), Array("CrashDate", "S", "CRASH_DT"), _
        Array("CrashTime", "S", "CRASH_MILITARY_TM"), Array("CrashYear", "I", "CRASH_YEAR"), _
        Array("Severity", "S", ""), Array("SeverityDescription", "S", ""), _
        Array("CollisionType", "S", "COLLISION_TYPE"), Array("Killed", "I", "K_PEOPLE"), _
        Array("SeriousInjuries", "I", "A_PEOPLE"), Array("MinorInjuries", "I", "B_PEOPLE"), _
        Array("PossibleInjuries", "I", "C_PEOPLE"), Array("PersonsInjured", "I", "PERSONS_INJURED"), _
        Array("PedestriansKilled", "I", "PEDESTRIANS_KILLED"), Array("PedestriansInjured", "I", "PEDESTRIANS_INJURED"), _
        Array("VehicleCount", "I", "VEH_COUNT"), Array("WeatherCondition", "S", "WEATHER_CONDITION"), _
        Array("LightCondition", "S", "LIGHT_CONDITION"), Array("SurfaceCondition", "S", "ROADWAY_SURFACE_COND"), _
        Array("RelationToRoadway", "S", "RELATION_TO_ROADWAY"), Array("IntersectionType", "S", "INTERSECTION_TYPE"), _
        Array("FirstHarmfulEvent", "S", "FIRST_HARMFUL_EVENT"), Array("WorkZone", "S", "WORK_ZONE_RELATED"), _
        Array("Alcohol", "S", "ALCOHOL_NOTALCOHOL"), Array("Speed", "S", "SPEED_NOTSPEED"), _
        Array("Distracted", "S", "DISTRACTED_NOTDISTRACTED"), Array("Pedestrian", "S", "PED_NONPED"), _
        Array("Bicycle", "S", "BIKE_NONBIKE"), Array("Route", "S", "RTE_NM"), _
        Array("StreetName", "S", "ROUTE_OR_STREET_NM"), Array("Milepost", "D", "RNS_MP"), _
        Array("Latitude", "D", ""), Array("Longitude", "D", ""), _
        Array("CrashesAtLocation", "I", ""), Array("LocationSeverityCounts", "S", ""), _
        Array("DocumentNumbers", "S", ""), Array("SourceLayer", "S", ""))
End Function

' Finds or creates the VA_Crash_Map > Crash Item Type. Nothing when unavailable (a warning is logged once).
Public Function CrashItemType() As ItemType
    Dim libs As ItemTypeLibraries, def As Variant, prop As ItemTypeProperty, kind As ItemTypePropertyType
    If mItemTried Then
        Set CrashItemType = mItemType
        Exit Function
    End If
    mItemTried = True
    On Error GoTo Unavailable
    Set libs = New ItemTypeLibraries
    Set mItemLib = libs.FindByName(CRASH_ITEM_LIBRARY)
    If mItemLib Is Nothing Then Set mItemLib = libs.CreateLib(CRASH_ITEM_LIBRARY, False)
    If mItemLib Is Nothing Then Err.Raise ERR_CRASH, , "the Item Type library could not be created"
    ' GetItemTypeByName raises (instead of returning Nothing) when the library has no such type yet.
    Set mItemType = Nothing
    On Error Resume Next
    Set mItemType = mItemLib.GetItemTypeByName(CRASH_ITEM_TYPE)
    Err.Clear
    On Error GoTo Unavailable
    If mItemType Is Nothing Then
        Set mItemType = mItemLib.AddItemType(CRASH_ITEM_TYPE)
        For Each def In CrashItemProperties()
            Select Case def(1)
                Case "I": kind = ItemPropertyTypeInteger
                Case "D": kind = ItemPropertyTypeDouble
                Case Else: kind = ItemPropertyTypeString
            End Select
            Set prop = mItemType.AddProperty(CStr(def(0)), kind)
        Next
        mItemLib.Write
        Set mItemLib = libs.FindByName(CRASH_ITEM_LIBRARY)
        Set mItemType = mItemLib.GetItemTypeByName(CRASH_ITEM_TYPE)
    End If
    If mItemType Is Nothing Then Err.Raise ERR_CRASH, , "the Item Type could not be created"
    LogMsg "Crash Item Type: " & CRASH_ITEM_LIBRARY & ":" & CRASH_ITEM_TYPE
    Set CrashItemType = mItemType
    Exit Function
Unavailable:
    WarnMsg "Crash Item Type unavailable; markers are drawn without crash properties: " & Err.description
    Set mItemType = Nothing
    Set CrashItemType = Nothing
End Function

' Attach the crash item to a marker that is already in the model. values: property name -> value.
Public Sub AttachCrashItem(ByVal ele As Element, ByVal values As Object)
    Dim it As ItemType, h As ItemTypePropertyHandler, k As Variant
    Set it = CrashItemType()
    If it Is Nothing Then Exit Sub
    On Error GoTo Failed
    Set h = it.AttachItem(ele)
    If h Is Nothing Then Err.Raise ERR_CRASH, , "AttachItem returned nothing"
    For Each k In values.Keys
        h.SetPropertyValue CStr(k), values(k)
    Next
    gItemsAttached = gItemsAttached + 1
    Exit Sub
Failed:
    gItemFailures = gItemFailures + 1
    If gItemFailures = 1 Then WarnMsg "Crash Item Type could not be attached to a marker: " & Err.description
End Sub
