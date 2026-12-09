Attribute VB_Name = "modCrashLib"
Option Explicit
Option Private Module
' =====================================================================
' Virginia Roadway Crash Map (VBA) - support library
' JSON, HTTP / ArcGIS REST, geometry and text-file helpers.
' No references are required: Scripting.Dictionary, MSXML2.XMLHTTP and
' ADODB.Stream are created late-bound.
' =====================================================================

Public Const ERR_CRASH As Long = vbObjectError + 700     ' expected / validation error
Public Const ERR_CANCEL As Long = vbObjectError + 701    ' user cancelled
Public Const NO_M As Double = -1E+300                    ' vertex without an LRS measure

Public gLog As Collection
Public gWarn As Collection
Public gCancelEnabled As Boolean                         ' Esc / Cancel stop the run while True (before the save)
Public gCancelRequested As Boolean                       ' Cancel was clicked on the progress window
Public gProgress As Object                               ' progress window (frmCrashProgress) while a map is built

#If VBA7 Then
Private Declare PtrSafe Function GetAsyncKeyState Lib "user32" (ByVal vKey As Long) As Integer
Private Declare PtrSafe Function GetForegroundWindow Lib "user32" () As LongPtr
Private Declare PtrSafe Function GetWindowThreadProcessId Lib "user32" (ByVal hWnd As LongPtr, ByRef processId As Long) As Long
Private Declare PtrSafe Function GetCurrentProcessId Lib "kernel32" () As Long
Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal milliseconds As Long)
#Else
Private Declare Function GetAsyncKeyState Lib "user32" (ByVal vKey As Long) As Integer
Private Declare Function GetForegroundWindow Lib "user32" () As Long
Private Declare Function GetWindowThreadProcessId Lib "user32" (ByVal hWnd As Long, ByRef processId As Long) As Long
Private Declare Function GetCurrentProcessId Lib "kernel32" () As Long
Private Declare Sub Sleep Lib "kernel32" (ByVal milliseconds As Long)
#End If

Private Const HTTP_TIMEOUT As Double = 75                ' seconds without a response before a request is retried
Private Const META_CACHE_MINUTES As Double = 20
Private Const PENDING_MINUTES As Double = 5               ' how long an answer requested ahead of time stays usable
Private mPending As Object, mPendingTime As Object       ' requests already sent (url|body -> XMLHTTP)
Private mWarm As Object                                  ' warm-up requests (key -> XMLHTTP)
Private mMeta As Object, mMetaTime As Object             ' layer metadata cache

Private mTxt As String, mBytes() As Byte, mPos As Long, mLen As Long
Private sbParts() As String, sbCount As Long

' county polygon edges (all rings), used for point-in-polygon and clipping
Private cX1() As Double, cY1() As Double, cX2() As Double, cY2() As Double, cN As Long
Public cxmin As Double, cymin As Double, cxmax As Double, cymax As Double

' ---------------------------------------------------------------- log
Public Sub LogReset()
    Set gLog = New Collection
    Set gWarn = New Collection
End Sub

Public Sub LogMsg(ByVal s As String)
    If gLog Is Nothing Then LogReset
    gLog.Add Format$(Now, "hh:nn:ss") & "  " & s
End Sub

Public Sub WarnMsg(ByVal s As String)
    If gWarn Is Nothing Then LogReset
    gWarn.Add s
    LogMsg "WARNING: " & s
End Sub

Public Sub Fail(ByVal msg As String)
    Err.Raise ERR_CRASH, "VA Crash Map", msg
End Sub

Private Function EscDown() As Boolean
    Dim pid As Long
    If (GetAsyncKeyState(vbKeyEscape) And &H8000) = 0 Then Exit Function
    GetWindowThreadProcessId GetForegroundWindow(), pid
    EscDown = (pid = GetCurrentProcessId())
End Function

' Raises ERR_CANCEL when Cancel was clicked on the progress window, or Esc is held down while
' MicroStation is the active application.
Public Sub CheckCancel()
    If Not gCancelEnabled Then Exit Sub
    If gCancelRequested Then
        gCancelEnabled = False
        Err.Raise ERR_CANCEL, "VA Crash Map", "Cancel was clicked."
    End If
    If Not EscDown() Then Exit Sub
    gCancelEnabled = False
    Err.Raise ERR_CANCEL, "VA Crash Map", "Esc was pressed."
End Sub

' Status-bar message; pct (0-100) also moves the progress window's bar (-1 keeps its position).
Public Sub Status(ByVal msg As String, Optional ByVal pct As Double = -1)
    On Error Resume Next
    ShowStatus "VA Crash Map: " & msg
    If Not gProgress Is Nothing Then gProgress.SetProgress msg, pct
    DoEvents
    On Error GoTo 0
    CheckCancel
End Sub

Public Sub Pause(ByVal seconds As Double)
    Dim t0 As Double: t0 = Timer
    Do
        DoEvents
        If Timer < t0 Then Exit Do           ' midnight rollover
    Loop While Timer - t0 < seconds
End Sub

' ---------------------------------------------------------------- small helpers
Public Function NewDict() As Object
    Set NewDict = CreateObject("Scripting.Dictionary")
End Function

Public Function SqlStr(ByVal s As String) As String
    SqlStr = "'" & Replace(s, "'", "''") & "'"
End Function

' Locale-independent number text (always a period, never a leading ".").
Public Function NumText(ByVal d As Double) As String
    Dim s As String
    If d = Fix(d) And Abs(d) < 1E+15 Then
        NumText = Format$(d, "0")
        Exit Function
    End If
    s = Trim$(Str$(d))
    If InStr(s, "E-") > 0 And Abs(d) >= 0.000000000001 Then
        ' small values in plain decimal notation (as Python writes them), not 2.65E-04
        s = Replace(Format$(d, "0.##############################"), ",", ".")
        If Right$(s, 1) = "." Then s = Left$(s, Len(s) - 1)
    End If
    If Left$(s, 1) = "." Then s = "0" & s
    If Left$(s, 2) = "-." Then s = "-0" & Mid$(s, 2)
    NumText = s
End Function

Public Function Fx(ByVal d As Double, ByVal decimals As Long) As String
    Dim s As String
    If decimals <= 0 Then
        s = Format$(d, "0")
    Else
        s = Format$(d, "0." & String$(decimals, "0"))
    End If
    Fx = Replace(s, ",", ".")
End Function

Public Function IsNum(ByVal v As Variant) As Boolean
    Select Case VarType(v)
        Case vbDouble, vbSingle, vbLong, vbInteger, vbCurrency, vbDecimal, vbByte
            IsNum = True
#If Win64 Then
        Case vbLongLong
            IsNum = True
#End If
    End Select
End Function

Public Function IsBlank(ByVal v As Variant) As Boolean
    If IsObject(v) Then Exit Function
    If IsNull(v) Or IsEmpty(v) Then
        IsBlank = True
    ElseIf VarType(v) = vbString Then
        IsBlank = (Len(Trim$(v)) = 0)
    End If
End Function

' Value as text: integers without decimals, Null/Empty as "".
Public Function ValText(ByVal v As Variant) As String
    If IsObject(v) Then Exit Function
    If IsNull(v) Or IsEmpty(v) Then Exit Function
    Select Case VarType(v)
        Case vbString: ValText = v
        Case vbBoolean: ValText = IIf(v, "true", "false")
        Case Else
            If IsNum(v) Then ValText = NumText(CDbl(v)) Else ValText = CStr(v)
    End Select
End Function

Public Function SortedKeys(ByVal d As Object) As Variant
    Dim a As Variant, i As Long, j As Long, t As Variant
    If d.Count = 0 Then SortedKeys = Array(): Exit Function
    a = d.Keys
    For i = LBound(a) + 1 To UBound(a)
        t = a(i): j = i - 1
        Do While j >= LBound(a)
            If StrComp(CStr(a(j)), CStr(t), vbBinaryCompare) <= 0 Then Exit Do
            a(j + 1) = a(j): j = j - 1
        Loop
        a(j + 1) = t
    Next
    SortedKeys = a
End Function

Public Function JoinKeys(ByVal d As Object, ByVal sep As String, Optional ByVal skipBlank As Boolean = False) As String
    Dim k As Variant, s As String
    For Each k In SortedKeys(d)
        If Not (skipBlank And Len(CStr(k)) = 0) Then
            If Len(s) > 0 Then s = s & sep
            s = s & CStr(k)
        End If
    Next
    JoinKeys = s
End Function

Public Function JoinColl(ByVal c As Collection, ByVal sep As String) As String
    Dim v As Variant, s As String, first As Boolean
    first = True
    For Each v In c
        If Not first Then s = s & sep
        s = s & CStr(v): first = False
    Next
    JoinColl = s
End Function

Public Function CollapseSpaces(ByVal s As String) As String
    s = Trim$(s)
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    CollapseSpaces = s
End Function

' ---------------------------------------------------------------- string builder
Public Sub SbReset()
    ReDim sbParts(0 To 1023)
    sbCount = 0
End Sub

Public Sub SbAdd(ByVal s As String)
    If sbCount > UBound(sbParts) Then ReDim Preserve sbParts(0 To sbCount * 2 + 1)
    sbParts(sbCount) = s
    sbCount = sbCount + 1
End Sub

Public Function SbText() As String
    If sbCount = 0 Then Exit Function
    ReDim Preserve sbParts(0 To sbCount - 1)
    SbText = Join(sbParts, "")
    SbReset
End Function

' ---------------------------------------------------------------- JSON parse
Public Function JsonParse(ByVal text As String) As Variant
    Dim v As Variant
    mTxt = text: mLen = Len(text): mPos = 1
    If mLen = 0 Then Fail "Empty JSON text."
    mBytes = text
    JsonValue v
    Erase mBytes: mTxt = ""
    If IsObject(v) Then Set JsonParse = v Else JsonParse = v
End Function

Private Sub JErr(ByVal expected As String)
    Dim around As String
    around = Mid$(mTxt, IIf(mPos > 20, mPos - 20, 1), 60)
    Erase mBytes: mTxt = ""
    Fail "Invalid JSON: expected " & expected & " at character " & mPos & " near: " & around
End Sub

Private Function JC() As Long
    If mPos > mLen Then
        JC = -1
    Else
        JC = mBytes(mPos + mPos - 2) Or (CLng(mBytes(mPos + mPos - 1)) * 256&)
    End If
End Function

Private Sub JSkip()
    Dim c As Long
    Do While mPos <= mLen
        If mBytes(mPos + mPos - 1) <> 0 Then Exit Do
        c = mBytes(mPos + mPos - 2)
        If c = 32 Or c = 10 Or c = 13 Or c = 9 Then mPos = mPos + 1 Else Exit Do
    Loop
End Sub

Private Sub JWord(ByVal word As String)
    If Mid$(mTxt, mPos, Len(word)) <> word Then JErr word
    mPos = mPos + Len(word)
End Sub

Private Sub JsonValue(ByRef v As Variant)
    JSkip
    Select Case JC()
        Case 123: Set v = JsonObject()
        Case 91: Set v = JsonArray()
        Case 34: v = JsonString()
        Case 116: JWord "true": v = True
        Case 102: JWord "false": v = False
        Case 110: JWord "null": v = Null
        Case 78: JWord "NaN": v = Null
        Case Else: v = JsonNumber()
    End Select
End Sub

Private Function JsonObject() As Object
    Dim d As Object, k As String, v As Variant
    Set d = CreateObject("Scripting.Dictionary")
    mPos = mPos + 1
    JSkip
    If JC() = 125 Then
        mPos = mPos + 1
        Set JsonObject = d
        Exit Function
    End If
    Do
        JSkip
        If JC() <> 34 Then JErr "an object key"
        k = JsonString()
        JSkip
        If JC() <> 58 Then JErr "':'"
        mPos = mPos + 1
        JsonValue v
        If IsObject(v) Then Set d(k) = v Else d(k) = v
        JSkip
        Select Case JC()
            Case 44: mPos = mPos + 1
            Case 125: mPos = mPos + 1: Exit Do
            Case Else: JErr "',' or '}'"
        End Select
    Loop
    Set JsonObject = d
End Function

Private Function JsonArray() As Collection
    Dim c As New Collection, v As Variant
    mPos = mPos + 1
    JSkip
    If JC() = 93 Then
        mPos = mPos + 1
        Set JsonArray = c
        Exit Function
    End If
    Do
        JsonValue v
        c.Add v
        JSkip
        Select Case JC()
            Case 44: mPos = mPos + 1
            Case 93: mPos = mPos + 1: Exit Do
            Case Else: JErr "',' or ']'"
        End Select
    Loop
    Set JsonArray = c
End Function

Private Function JsonString() As String
    Dim st As Long, c As Long, hasEsc As Boolean, s As String
    mPos = mPos + 1
    st = mPos
    Do
        If mPos > mLen Then JErr "the end of a string"
        If mBytes(mPos + mPos - 1) = 0 Then
            c = mBytes(mPos + mPos - 2)
            If c = 34 Then Exit Do
            If c = 92 Then hasEsc = True: mPos = mPos + 1
        End If
        mPos = mPos + 1
    Loop
    s = Mid$(mTxt, st, mPos - st)
    mPos = mPos + 1
    If hasEsc Then s = JUnescape(s)
    JsonString = s
End Function

Private Function JUnescape(ByVal s As String) As String
    Dim i As Long, p As Long, out As String, ch As String
    i = 1
    Do
        p = InStr(i, s, "\")
        If p = 0 Or p >= Len(s) Then
            out = out & Mid$(s, i)
            Exit Do
        End If
        out = out & Mid$(s, i, p - i)
        ch = Mid$(s, p + 1, 1)
        Select Case ch
            Case "n": out = out & vbLf
            Case "r": out = out & vbCr
            Case "t": out = out & vbTab
            Case "b": out = out & Chr$(8)
            Case "f": out = out & Chr$(12)
            Case "u"
                out = out & ChrW$(CLng("&H" & Mid$(s, p + 2, 4)))
                p = p + 4
            Case Else: out = out & ch
        End Select
        i = p + 2
    Loop While i <= Len(s)
    JUnescape = out
End Function

Private Function JsonNumber() As Double
    Dim st As Long, c As Long
    st = mPos
    Do While mPos <= mLen
        c = mBytes(mPos + mPos - 2)
        If (c >= 48 And c <= 57) Or c = 45 Or c = 43 Or c = 46 Or c = 101 Or c = 69 Then
            mPos = mPos + 1
        Else
            Exit Do
        End If
    Loop
    If mPos = st Then JErr "a value"
    JsonNumber = Val(Mid$(mTxt, st, mPos - st))
End Function

' ---------------------------------------------------------------- JSON access
Public Function JHas(ByVal d As Object, ByVal k As String) As Boolean
    If d Is Nothing Then Exit Function
    If Not d.Exists(k) Then Exit Function
    If IsObject(d(k)) Then JHas = True Else JHas = Not IsNull(d(k))
End Function

' Scalar value; Null when absent or when the member is an object/array.
Public Function JV(ByVal d As Object, ByVal k As String) As Variant
    JV = Null
    If d Is Nothing Then Exit Function
    If Not d.Exists(k) Then Exit Function
    If IsObject(d(k)) Then Exit Function
    JV = d(k)
End Function

' Object or array member; Nothing when absent / null / scalar.
Public Function JO(ByVal d As Object, ByVal k As String) As Object
    If d Is Nothing Then Exit Function
    If Not d.Exists(k) Then Exit Function
    If IsObject(d(k)) Then Set JO = d(k)
End Function

Public Function JText(ByVal d As Object, ByVal k As String) As String
    JText = ValText(JV(d, k))
End Function

' ---------------------------------------------------------------- JSON write
Public Function JsonQuote(ByVal s As String) As String
    Dim i As Long, c As Long, out As String, needs As Boolean
    For i = 1 To Len(s)
        c = AscW(Mid$(s, i, 1)) And &HFFFF&
        If c < 32 Or c = 34 Or c = 92 Or c > 126 Then needs = True: Exit For
    Next
    If Not needs Then JsonQuote = """" & s & """": Exit Function
    out = """"
    For i = 1 To Len(s)
        c = AscW(Mid$(s, i, 1)) And &HFFFF&
        Select Case c
            Case 34: out = out & "\"""
            Case 92: out = out & "\\"
            Case 10: out = out & "\n"
            Case 13: out = out & "\r"
            Case 9: out = out & "\t"
            Case Is < 32, Is > 126: out = out & "\u" & Right$("000" & Hex$(c), 4)
            Case Else: out = out & ChrW$(c)
        End Select
    Next
    JsonQuote = out & """"
End Function

' Appends JSON for Dictionary / Collection / array / scalar to the string builder.
Public Sub JsonWrite(ByVal v As Variant)
    Dim k As Variant, item As Variant, first As Boolean, i As Long
    first = True
    If IsObject(v) Then
        If v Is Nothing Then
            SbAdd "null"
        ElseIf TypeName(v) = "Dictionary" Then
            SbAdd "{"
            For Each k In v.Keys
                If Not first Then SbAdd ","
                first = False
                SbAdd JsonQuote(CStr(k)) & ":"
                If IsObject(v(k)) Then JsonWrite v(k) Else JsonWrite v(k)
            Next
            SbAdd "}"
        Else
            SbAdd "["
            For Each item In v
                If Not first Then SbAdd ","
                first = False
                JsonWrite item
            Next
            SbAdd "]"
        End If
    ElseIf IsArray(v) Then
        SbAdd "["
        If ArrayCount(v) > 0 Then
            For i = LBound(v) To UBound(v)
                If i > LBound(v) Then SbAdd ","
                JsonWrite v(i)
            Next
        End If
        SbAdd "]"
    ElseIf IsNull(v) Or IsEmpty(v) Then
        SbAdd "null"
    ElseIf VarType(v) = vbString Then
        SbAdd JsonQuote(v)
    ElseIf VarType(v) = vbBoolean Then
        SbAdd IIf(v, "true", "false")
    ElseIf IsNum(v) Then
        SbAdd NumText(CDbl(v))
    Else
        SbAdd JsonQuote(CStr(v))
    End If
End Sub

Public Function ArrayCount(ByVal v As Variant) As Long
    On Error Resume Next
    ArrayCount = UBound(v) - LBound(v) + 1
    If Err.number <> 0 Then ArrayCount = 0: Err.Clear
End Function

Public Function JsonText(ByVal v As Variant) As String
    SbReset
    JsonWrite v
    JsonText = SbText()
End Function

' ---------------------------------------------------------------- files
' UTF-8 without a byte-order mark (the Python tools read these files as plain UTF-8).
Public Sub WriteTextFile(ByVal path As String, ByVal text As String)
    Dim st As Object, bin As Object
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2
    st.Charset = "utf-8"
    st.Open
    st.WriteText text
    st.Position = 0
    st.Type = 1
    st.Position = 3
    Set bin = CreateObject("ADODB.Stream")
    bin.Type = 1
    bin.Open
    st.CopyTo bin
    bin.SaveToFile path, 2
    bin.Close
    st.Close
End Sub

Public Function ReadTextFile(ByVal path As String) As String
    Dim st As Object
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2
    st.Charset = "utf-8"
    st.Open
    st.LoadFromFile path
    ReadTextFile = st.ReadText
    st.Close
End Function

Public Function FolderExists(ByVal path As String) As Boolean
    On Error Resume Next
    FolderExists = (Len(path) > 0) And ((GetAttr(path) And vbDirectory) = vbDirectory)
    If Err.number <> 0 Then FolderExists = False: Err.Clear
End Function

Public Function FileExists(ByVal path As String) As Boolean
    On Error Resume Next
    FileExists = (Len(path) > 0) And ((GetAttr(path) And vbDirectory) = 0)
    If Err.number <> 0 Then FileExists = False: Err.Clear
End Function

Public Sub EnsureFolder(ByVal path As String)
    Dim parent As String, p As Long
    If Right$(path, 1) = "\" Then path = Left$(path, Len(path) - 1)
    If Len(path) = 0 Or FolderExists(path) Then Exit Sub
    p = InStrRev(path, "\")
    If p > 3 Then
        parent = Left$(path, p - 1)
        If Not FolderExists(parent) Then EnsureFolder parent
    End If
    MkDir path
End Sub

' ---------------------------------------------------------------- HTTP / ArcGIS
Public Function UrlEncode(ByVal s As String) As String
    Dim i As Long, c As Long, out() As String, ch As String
    If Len(s) = 0 Then Exit Function
    ReDim out(1 To Len(s))
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        c = AscW(ch) And &HFFFF&
        Select Case c
            Case 48 To 57, 65 To 90, 97 To 122, 45, 46, 95, 126
                out(i) = ch
            Case 32
                out(i) = "+"
            Case Is < 128
                out(i) = "%" & Right$("0" & Hex$(c), 2)
            Case Is < 2048
                out(i) = "%" & Hex$(192 Or (c \ 64)) & "%" & Hex$(128 Or (c And 63))
            Case Else
                out(i) = "%" & Hex$(224 Or (c \ 4096)) & "%" & Hex$(128 Or ((c \ 64) And 63)) & "%" & Hex$(128 Or (c And 63))
        End Select
    Next
    UrlEncode = Join(out, "")
End Function

Private Function HttpBody(ByVal params As Object) As String
    Dim body As String, k As Variant
    body = "f=json"
    If Not params Is Nothing Then
        For Each k In params.Keys
            body = body & "&" & UrlEncode(CStr(k)) & "=" & UrlEncode(CStr(params(k)))
        Next
    End If
    HttpBody = body
End Function

' Sends the request without waiting for the answer.
Private Function HttpStart(ByVal url As String, ByVal body As String) As Object
    Dim http As Object
    Set http = CreateObject("MSXML2.XMLHTTP.6.0")
    http.Open "POST", url, True
    http.setRequestHeader "Content-Type", "application/x-www-form-urlencoded"
    http.send body
    Set HttpStart = http
End Function

' Start a request now so several can run at the same time; a later HttpJson with the same
' url and parameters picks up its answer.
Public Sub HttpPrefetch(ByVal url As String, Optional ByVal params As Object = Nothing)
    Dim body As String, key As String, http As Object, k As Variant
    On Error Resume Next
    If mPending Is Nothing Then Set mPending = NewDict(): Set mPendingTime = NewDict()
    For Each k In mPending.Keys                          ' forget answers nobody collected
        If (Now - mPendingTime(k)) * 1440 > PENDING_MINUTES Then
            mPending(k).abort
            mPending.Remove k
            mPendingTime.Remove k
        End If
    Next
    body = HttpBody(params)
    key = url & "|" & body
    If mPending.Exists(key) Then Exit Sub
    Set http = HttpStart(url, body)
    If Err.number = 0 And Not http Is Nothing Then
        Set mPending(key) = http
        mPendingTime(key) = Now
    End If
    Err.Clear
End Sub

' Drop requests that were started but never collected.
Public Sub HttpReset()
    Dim k As Variant
    On Error Resume Next
    If Not mPending Is Nothing Then
        For Each k In mPending.Keys
            mPending(k).abort
        Next
    End If
    Set mPending = NewDict()
    Set mPendingTime = NewDict()
End Sub

' Fire a request whose answer is not needed: it makes the VDOT server load a county's records so
' the real request that follows is answered quickly.  One per key; it is left to finish on its own.
Public Sub HttpWarm(ByVal key As String, ByVal url As String, ByVal params As Object)
    Dim http As Object
    On Error Resume Next
    If mWarm Is Nothing Then Set mWarm = NewDict()
    If mWarm.Exists(key) Then Exit Sub
    Set http = HttpStart(url, HttpBody(params))
    If Err.number = 0 And Not http Is Nothing Then Set mWarm(key) = http
    Err.Clear
End Sub

' POST a form to an ArcGIS REST endpoint and return the parsed JSON object.
' The request runs in the background so the progress window stays responsive and Cancel works;
' a request without a response after HTTP_TIMEOUT seconds is abandoned and sent again.
' Transient failures (network, 408/429/5xx) are retried with a growing delay.
Public Function HttpJson(ByVal url As String, Optional ByVal params As Object = Nothing) As Object
    Dim body As String, key As String, attempt As Long, http As Object, t0 As Double, elapsed As Double
    Dim statusCode As Long, text As String, problem As String, j As Object, e As Object, code As Long
    body = HttpBody(params)
    key = url & "|" & body
    For attempt = 1 To 4
        problem = "": statusCode = 0: text = "": elapsed = 0
        Set http = Nothing
        t0 = Timer
        On Error Resume Next
        If attempt = 1 And Not mPending Is Nothing Then
            If mPending.Exists(key) Then
                If (Now - mPendingTime(key)) * 1440 <= PENDING_MINUTES Then Set http = mPending(key)
                mPending.Remove key
                mPendingTime.Remove key
            End If
        End If
        If http Is Nothing Then Set http = HttpStart(url, body)
        If Err.number <> 0 Then
            problem = Err.description
            Err.Clear
        End If
        On Error GoTo 0
        If Len(problem) = 0 Then
            Do While http.readyState <> 4
                DoEvents
                Sleep 10
                If gCancelEnabled Then
                    If gCancelRequested Or EscDown() Then
                        http.abort
                        CheckCancel
                    End If
                End If
                elapsed = Timer - t0
                If elapsed < 0 Then elapsed = elapsed + 86400
                If elapsed > HTTP_TIMEOUT Then
                    problem = "no response after " & HTTP_TIMEOUT & " seconds"
                    Exit Do
                End If
            Loop
            On Error Resume Next
            If Len(problem) > 0 Then
                http.abort
            Else
                statusCode = http.Status
                text = http.responseText
                If Err.number <> 0 Then problem = Err.description
            End If
            Err.Clear
            On Error GoTo 0
        End If
        Set http = Nothing
        If elapsed > 8 Then LogMsg "Slow VDOT response (" & Fx(elapsed, 1) & " s): " & Mid$(url, InStr(url, "/services/") + 10)
        If Len(problem) = 0 Then
            If statusCode = 200 And Len(text) > 0 Then
                Set j = JsonParse(text)
                If Not j.Exists("error") Then
                    Set HttpJson = j
                    Exit Function
                End If
                Set e = JO(j, "error")
                code = 0
                If IsNum(JV(e, "code")) Then code = CLng(JV(e, "code"))
                problem = "ArcGIS error " & code & ": " & JText(e, "message")
                If Not e Is Nothing Then
                    If Not JO(e, "details") Is Nothing Then problem = problem & " " & JoinColl(JO(e, "details"), " ")
                End If
                ' ArcGIS Online reports overload/time-outs as a generic 400 "Unable to perform query".
                If Not (code = 429 Or code = 500 Or code = 502 Or code = 503 Or code = 504 Or _
                        (code = 400 And InStr(1, problem, "Unable to perform query", vbTextCompare) > 0 And attempt < 3)) Then
                    LogMsg "Rejected request to " & url & ": " & Left$(body, 900)
                    Fail "ArcGIS rejected " & url & ": " & problem
                End If
            Else
                problem = "HTTP " & statusCode
                Select Case statusCode
                    Case 0, 408, 429, 500, 502, 503, 504, 200
                    Case Else: Fail "HTTP " & statusCode & " from " & url
                End Select
            End If
        End If
        If attempt < 4 Then
            LogMsg "Network retry " & attempt & " (" & problem & ")"
            Status "VDOT service is busy - retrying (" & attempt & " of 3)..."
            Pause attempt
        End If
    Next
    Fail "Request failed after 4 tries: " & url & " (" & problem & "). Check the internet connection."
End Function

Private Function MetaCached(ByVal url As String) As Boolean
    If mMeta Is Nothing Then Set mMeta = NewDict(): Set mMetaTime = NewDict()
    If mMeta.Exists(url) Then MetaCached = ((Now - mMetaTime(url)) * 1440 < META_CACHE_MINUTES)
End Function

' Ask for a layer's description ahead of time (no effect when it is already known).
Public Sub PrefetchMeta(ByVal url As String)
    If Not MetaCached(url) Then HttpPrefetch url
End Sub

' Layer description (fields, limits). Kept for a few minutes so repeat runs do not ask again.
Public Function LayerMeta(ByVal url As String) As Object
    Dim m As Object, fields As Object, f As Variant, c As Object
    If MetaCached(url) Then
        Set LayerMeta = mMeta(url)
        Exit Function
    End If
    Set m = HttpJson(url)
    Set fields = NewDict()
    Set c = JO(m, "fields")
    If Not c Is Nothing Then
        For Each f In c
            Set fields(CStr(f("name"))) = f
        Next
    End If
    Set m("_fields") = fields
    Set mMeta(url) = m
    mMetaTime(url) = Now
    Set LayerMeta = m
End Function

Public Sub RequireFields(ByVal meta As Object, ByVal names As Variant, ByVal description As String)
    Dim n As Variant, missing As String
    For Each n In names
        If Not meta("_fields").Exists(CStr(n)) Then missing = missing & IIf(Len(missing) > 0, ", ", "") & n
    Next
    If Len(missing) > 0 Then Fail description & " is missing required fields: " & missing
End Sub

Public Function FieldIsString(ByVal meta As Object, ByVal name As String) As Boolean
    FieldIsString = InStr(1, JText(meta("_fields")(name), "type"), "String", vbTextCompare) > 0
End Function

Private Function MergeParams(ByVal base As Object, ByVal extra As Object) As Object
    Dim k As Variant
    If Not extra Is Nothing Then
        For Each k In extra.Keys
            base(CStr(k)) = extra(k)
        Next
    End If
    Set MergeParams = base
End Function

Public Function QueryCount(ByVal url As String, ByVal where As String, Optional ByVal extra As Object = Nothing) As Long
    Dim p As Object, r As Object
    Set p = NewDict()
    p("where") = where
    p("returnCountOnly") = "true"
    Set r = HttpJson(url & "/query", MergeParams(p, extra))
    If Not r.Exists("count") Then Fail "Missing count in ArcGIS response from " & url
    QueryCount = CLng(r("count"))
End Function

Private Function Exceeded(ByVal j As Object) As Boolean
    Dim v As Variant
    v = JV(j, "exceededTransferLimit")
    If VarType(v) = vbBoolean Then Exceeded = v
End Function

Private Function BaseQuery(ByVal outFields As String, ByVal wantGeometry As Boolean) As Object
    Dim p As Object
    Set p = NewDict()
    p("outFields") = outFields
    p("returnGeometry") = IIf(wantGeometry, "true", "false")
    If wantGeometry Then p("outSR") = "4326"
    Set BaseQuery = p
End Function

' Parameters of the first (usually only) request of QueryAll; outFields gains the object-ID field.
Private Function FirstQuery(ByVal meta As Object, ByVal where As String, ByRef outFields As String, ByVal wantGeometry As Boolean, _
                            ByVal extra As Object, ByVal url As String) As Object
    Dim oid As String, p As Object
    oid = JText(meta, "objectIdField")
    If Len(oid) = 0 Then Fail "Layer has no objectIdField: " & url
    If outFields <> "*" And InStr(1, "," & outFields & ",", "," & oid & ",", vbTextCompare) = 0 Then outFields = outFields & "," & oid
    Set p = BaseQuery(outFields, wantGeometry)
    p("where") = where
    Set FirstQuery = MergeParams(p, extra)
End Function

' Send a QueryAll request now, in the background; the matching QueryAll call picks up the answer.
Public Sub QueryPrefetch(ByVal url As String, ByVal meta As Object, ByVal where As String, ByVal outFields As String, _
                         ByVal wantGeometry As Boolean, Optional ByVal extra As Object = Nothing)
    On Error Resume Next
    HttpPrefetch url & "/query", FirstQuery(meta, where, outFields, wantGeometry, extra, url)
End Sub

' Every record that matches (WGS84 geometry).  Most results fit in one request.  When the service
' reports more records than it will send at once, the complete object-ID list is fetched and the
' records are downloaded in blocks, four requests at a time; every ID must come back exactly once.
Public Function QueryAll(ByVal url As String, ByVal meta As Object, ByVal where As String, ByVal outFields As String, _
                         ByVal wantGeometry As Boolean, Optional ByVal extra As Object = Nothing) As Collection
    Dim feats As New Collection, oid As String, block As Long, p As Object, j As Object, seen As Object
    Dim ids As Object, reqs As New Collection, v As Variant, i As Long, n As Long, list As String, g As Long, k As Long, last As Long
    Set QueryAll = feats
    Set seen = NewDict()
    Set j = HttpJson(url & "/query", FirstQuery(meta, where, outFields, wantGeometry, extra, url))
    oid = JText(meta, "objectIdField")
    If Not Exceeded(j) Then
        AddBatch feats, seen, j, oid, wantGeometry, url
        Exit Function
    End If
    Set p = NewDict()
    p("where") = where
    p("returnIdsOnly") = "true"
    Set j = HttpJson(url & "/query", MergeParams(p, extra))
    Set ids = JO(j, "objectIds")
    If ids Is Nothing Then Fail "Missing object-ID list in ArcGIS response from " & url
    block = 400
    If IsNum(JV(meta, "maxRecordCount")) Then
        If CLng(JV(meta, "maxRecordCount")) < block Then block = CLng(JV(meta, "maxRecordCount"))
    End If
    If block < 1 Then block = 1
    For Each v In ids
        list = list & IIf(n > 0, ",", "") & NumText(CDbl(v))
        n = n + 1
        If n = block Then GoSub AddRequest
    Next
    If n > 0 Then GoSub AddRequest
    For g = 1 To reqs.Count Step 4
        last = g + 3
        If last > reqs.Count Then last = reqs.Count
        For k = g To last
            HttpPrefetch url & "/query", reqs(k)
        Next
        For k = g To last
            Set j = HttpJson(url & "/query", reqs(k))
            If Exceeded(j) Then Fail "Incomplete object-ID block from " & url
            AddBatch feats, seen, j, oid, wantGeometry, url
        Next
        If reqs.Count > 4 Then Status "Downloading records: " & feats.Count & " / " & ids.Count
    Next
    If feats.Count <> ids.Count Then Fail "Incomplete download from " & url & ": got " & feats.Count & " of " & ids.Count
    Exit Function
AddRequest:
    Set p = BaseQuery(outFields, wantGeometry)
    p("objectIds") = list
    If Not extra Is Nothing Then
        If extra.Exists("returnM") Then p("returnM") = extra("returnM")
    End If
    reqs.Add p
    list = "": n = 0
    Return
End Function

' Check one response (spatial reference, unique object IDs) and append its records.
Private Sub AddBatch(ByVal feats As Collection, ByVal seen As Object, ByVal j As Object, ByVal oid As String, _
                     ByVal wantGeometry As Boolean, ByVal url As String)
    Dim batch As Object, f As Variant, id As String, sr As Object, wk As Variant
        Set batch = JO(j, "features")
        If batch Is Nothing Then Fail "Missing features in ArcGIS response from " & url
        If wantGeometry And batch.Count > 0 Then
            Set sr = JO(j, "spatialReference")
            wk = JV(sr, "latestWkid")
            If IsNull(wk) Then wk = JV(sr, "wkid")
            If IsNull(wk) Then
                If HasAnyGeometry(batch) Then Fail "Service returned no spatial reference: " & url
            ElseIf CLng(wk) <> 4326 Then
                If HasAnyGeometry(batch) Then Fail "Requested EPSG:4326 but the service returned " & wk & ": " & url
            End If
        End If
        For Each f In batch
            id = ValText(JV(f("attributes"), oid))
            If Len(id) = 0 Or seen.Exists(id) Then Fail "Repeated/missing object IDs in the response from " & url
            seen(id) = True
            feats.Add f
        Next
End Sub

Private Function HasAnyGeometry(ByVal batch As Object) As Boolean
    Dim f As Variant
    For Each f In batch
        If Not JO(f, "geometry") Is Nothing Then HasAnyGeometry = True: Exit Function
    Next
End Function

Public Function EpochMsToDate(ByVal ms As Variant) As String
    EpochMsToDate = "unknown"
    If Not IsNum(ms) Then Exit Function
    If CDbl(ms) <= 0 Then Exit Function
    On Error Resume Next
    EpochMsToDate = Format$(DateSerial(1970, 1, 1) + CDbl(ms) / 86400000#, "yyyy-mm-dd")
End Function

' ---------------------------------------------------------------- geometry
' A path/ring is a Variant holding a 2-D Double array (0..n-1, 0..2) = x, y, m.
Public Function PathFromJson(ByVal pts As Object) As Variant
    Dim a() As Double, i As Long, p As Variant, n As Long
    n = pts.Count
    If n = 0 Then PathFromJson = Empty: Exit Function
    ReDim a(0 To n - 1, 0 To 2)
    i = 0
    For Each p In pts
        If p.Count < 2 Then Fail "Geometry vertex without coordinates."
        If Not IsNum(p(1)) Or Not IsNum(p(2)) Then Fail "Geometry contains non-numeric coordinates."
        a(i, 0) = p(1)
        a(i, 1) = p(2)
        a(i, 2) = NO_M
        If p.Count >= 3 Then
            If IsNum(p(3)) Then a(i, 2) = p(3)
        End If
        i = i + 1
    Next
    PathFromJson = a
End Function

Public Function PathCount(ByVal p As Variant) As Long
    If IsEmpty(p) Then Exit Function
    PathCount = UBound(p, 1) + 1
End Function

Public Sub SetCounty(ByVal rings As Collection)
    Dim r As Variant, n As Long, i As Long, total As Long
    For Each r In rings
        total = total + PathCount(r)
    Next
    If total < 3 Then Fail "County boundary has no polygon rings."
    ReDim cX1(0 To total), cY1(0 To total), cX2(0 To total), cY2(0 To total)
    cN = 0
    cxmin = 1E+300: cymin = 1E+300: cxmax = -1E+300: cymax = -1E+300
    For Each r In rings
        n = PathCount(r)
        For i = 0 To n - 1
            If r(i, 0) < cxmin Then cxmin = r(i, 0)
            If r(i, 0) > cxmax Then cxmax = r(i, 0)
            If r(i, 1) < cymin Then cymin = r(i, 1)
            If r(i, 1) > cymax Then cymax = r(i, 1)
            If i < n - 1 Then
                cX1(cN) = r(i, 0): cY1(cN) = r(i, 1): cX2(cN) = r(i + 1, 0): cY2(cN) = r(i + 1, 1)
                cN = cN + 1
            End If
        Next
        ' close an unclosed ring
        If n > 2 Then
            If r(0, 0) <> r(n - 1, 0) Or r(0, 1) <> r(n - 1, 1) Then
                cX1(cN) = r(n - 1, 0): cY1(cN) = r(n - 1, 1): cX2(cN) = r(0, 0): cY2(cN) = r(0, 1)
                cN = cN + 1
            End If
        End If
    Next
End Sub

' Even-odd rule across every ring (holes are handled naturally).
Public Function InCounty(ByVal x As Double, ByVal y As Double) As Boolean
    Dim i As Long, inside As Boolean
    If x < cxmin Or x > cxmax Or y < cymin Or y > cymax Then Exit Function
    For i = 0 To cN - 1
        If (cY1(i) > y) <> (cY2(i) > y) Then
            If x < (cX2(i) - cX1(i)) * (y - cY1(i)) / (cY2(i) - cY1(i)) + cX1(i) Then inside = Not inside
        End If
    Next
    InCounty = inside
End Function

' Parameter (0..1) along segment P->Q where it crosses the county boundary:
' the first crossing when leaving, the last crossing when entering.
Private Function CountyCrossing(ByVal px As Double, ByVal py As Double, ByVal qx As Double, ByVal qy As Double, _
                                ByVal leaving As Boolean) As Double
    Dim i As Long, dx As Double, dY As Double, ex As Double, ey As Double, den As Double
    Dim t As Double, u As Double, best As Double, found As Boolean
    Dim sxMin As Double, sxMax As Double, syMin As Double, syMax As Double
    dx = qx - px: dY = qy - py
    If px < qx Then sxMin = px: sxMax = qx Else sxMin = qx: sxMax = px
    If py < qy Then syMin = py: syMax = qy Else syMin = qy: syMax = py
    For i = 0 To cN - 1
        If Not ((cX1(i) < sxMin And cX2(i) < sxMin) Or (cX1(i) > sxMax And cX2(i) > sxMax) Or _
                (cY1(i) < syMin And cY2(i) < syMin) Or (cY1(i) > syMax And cY2(i) > syMax)) Then
            ex = cX2(i) - cX1(i): ey = cY2(i) - cY1(i)
            den = dx * ey - dY * ex
            If Abs(den) > 1E-18 Then
                t = ((cX1(i) - px) * ey - (cY1(i) - py) * ex) / den
                u = ((cX1(i) - px) * dY - (cY1(i) - py) * dx) / den
                If t >= 0 And t <= 1 And u >= 0 And u <= 1 Then
                    If Not found Then
                        best = t: found = True
                    ElseIf leaving And t < best Then
                        best = t
                    ElseIf (Not leaving) And t > best Then
                        best = t
                    End If
                End If
            End If
        End If
    Next
    If found Then CountyCrossing = best Else CountyCrossing = IIf(leaving, 1#, 0#)
End Function

Private Sub RunAdd(ByRef run() As Double, ByRef rn As Long, ByVal x As Double, ByVal y As Double, ByVal m As Double)
    If rn > 0 Then
        If Abs(run(rn - 1, 0) - x) < 0.000000000001 And Abs(run(rn - 1, 1) - y) < 0.000000000001 Then Exit Sub
    End If
    If rn > UBound(run, 1) Then Exit Sub
    run(rn, 0) = x: run(rn, 1) = y: run(rn, 2) = m
    rn = rn + 1
End Sub

Private Sub RunFlush(ByVal out As Collection, ByRef run() As Double, ByRef rn As Long)
    Dim a() As Double, i As Long
    If rn >= 2 Then
        ReDim a(0 To rn - 1, 0 To 2)
        For i = 0 To rn - 1
            a(i, 0) = run(i, 0): a(i, 1) = run(i, 1): a(i, 2) = run(i, 2)
        Next
        out.Add a
    End If
    rn = 0
End Sub

Private Function Lerp(ByVal a As Double, ByVal b As Double, ByVal t As Double) As Double
    Lerp = a + (b - a) * t
End Function

Private Function LerpM(ByVal a As Double, ByVal b As Double, ByVal t As Double) As Double
    If a = NO_M Or b = NO_M Then LerpM = NO_M Else LerpM = a + (b - a) * t
End Function

' Keep the parts of each path that lie inside the county (display clipping).
Public Function ClipPathsToCounty(ByVal paths As Collection) As Collection
    Dim out As New Collection, p As Variant, n As Long, i As Long, t As Double
    Dim ins() As Boolean, run() As Double, rn As Long
    For Each p In paths
        n = PathCount(p)
        If n >= 2 Then
            ReDim ins(0 To n - 1)
            For i = 0 To n - 1
                ins(i) = InCounty(p(i, 0), p(i, 1))
            Next
            ReDim run(0 To n + 2, 0 To 2)
            rn = 0
            For i = 0 To n - 2
                If ins(i) And ins(i + 1) Then
                    If rn = 0 Then RunAdd run, rn, p(i, 0), p(i, 1), p(i, 2)
                    RunAdd run, rn, p(i + 1, 0), p(i + 1, 1), p(i + 1, 2)
                ElseIf ins(i) Then
                    If rn = 0 Then RunAdd run, rn, p(i, 0), p(i, 1), p(i, 2)
                    t = CountyCrossing(p(i, 0), p(i, 1), p(i + 1, 0), p(i + 1, 1), True)
                    RunAdd run, rn, Lerp(p(i, 0), p(i + 1, 0), t), Lerp(p(i, 1), p(i + 1, 1), t), LerpM(p(i, 2), p(i + 1, 2), t)
                    RunFlush out, run, rn
                ElseIf ins(i + 1) Then
                    RunFlush out, run, rn
                    t = CountyCrossing(p(i, 0), p(i, 1), p(i + 1, 0), p(i + 1, 1), False)
                    RunAdd run, rn, Lerp(p(i, 0), p(i + 1, 0), t), Lerp(p(i, 1), p(i + 1, 1), t), LerpM(p(i, 2), p(i + 1, 2), t)
                    RunAdd run, rn, p(i + 1, 0), p(i + 1, 1), p(i + 1, 2)
                Else
                    RunFlush out, run, rn
                End If
            Next
            RunFlush out, run, rn
        End If
    Next
    Set ClipPathsToCounty = out
End Function

' (min, max) LRS milepost of the vertices inside the county; False without M values.
Public Function PathMeasureRange(ByVal paths As Collection, ByRef lo As Double, ByRef hi As Double) As Boolean
    Dim p As Variant, i As Long, found As Boolean, m As Double
    For Each p In paths
        For i = 0 To PathCount(p) - 1
            m = p(i, 2)
            If m <> NO_M Then
                If InCounty(p(i, 0), p(i, 1)) Then
                    If Not found Then
                        lo = m: hi = m: found = True
                    Else
                        If m < lo Then lo = m
                        If m > hi Then hi = m
                    End If
                End If
            End If
        Next
    Next
    PathMeasureRange = found
End Function

' Keep only the parts of M-aware paths between two mileposts (interpolated).
Public Function ClipPathsToMeasures(ByVal paths As Collection, ByVal lo As Double, ByVal hi As Double) As Collection
    Dim out As New Collection, p As Variant, n As Long, i As Long, ok As Boolean
    Dim run() As Double, rn As Long, m0 As Double, m1 As Double, t1 As Double, t2 As Double, sw As Double
    Dim hasSpan As Boolean
    For Each p In paths
        n = PathCount(p)
        ok = (n >= 2)
        For i = 0 To n - 1
            If p(i, 2) = NO_M Then ok = False: Exit For
        Next
        If ok Then
            ReDim run(0 To 2 * n + 2, 0 To 2)
            rn = 0
            For i = 0 To n - 2
                m0 = p(i, 2): m1 = p(i + 1, 2)
                hasSpan = False
                If Abs(m1 - m0) < 0.000000000001 Then
                    If m0 >= lo - 0.000000001 And m0 <= hi + 0.000000001 Then t1 = 0: t2 = 1: hasSpan = True
                Else
                    t1 = (lo - m0) / (m1 - m0): t2 = (hi - m0) / (m1 - m0)
                    If t1 > t2 Then sw = t1: t1 = t2: t2 = sw
                    If t1 < 0 Then t1 = 0
                    If t2 > 1 Then t2 = 1
                    hasSpan = (t2 - t1 >= 0.000000000001)
                End If
                If Not hasSpan Then
                    RunFlush out, run, rn
                Else
                    If rn > 0 Then
                        If Abs(run(rn - 1, 0) - Lerp(p(i, 0), p(i + 1, 0), t1)) > 0.0000000001 Or _
                           Abs(run(rn - 1, 1) - Lerp(p(i, 1), p(i + 1, 1), t1)) > 0.0000000001 Then RunFlush out, run, rn
                    End If
                    RunAdd run, rn, Lerp(p(i, 0), p(i + 1, 0), t1), Lerp(p(i, 1), p(i + 1, 1), t1), Lerp(m0, m1, t1)
                    RunAdd run, rn, Lerp(p(i, 0), p(i + 1, 0), t2), Lerp(p(i, 1), p(i + 1, 1), t2), Lerp(m0, m1, t2)
                    If t2 < 1 Then RunFlush out, run, rn
                End If
            Next
            RunFlush out, run, rn
        End If
    Next
    Set ClipPathsToMeasures = out
End Function

' Local equirectangular distance in meters (QC only).
Public Function DistanceToPathsM(ByVal x As Double, ByVal y As Double, ByVal paths As Collection) As Double
    Const k As Double = 111195.08                ' meters per degree on a 6371008.8 m sphere
    Dim p As Variant, i As Long, n As Long, sx As Double, best As Double
    Dim ax As Double, ay As Double, bx As Double, by As Double, vx As Double, vy As Double, sq As Double, t As Double
    Dim cx As Double, cy As Double, d As Double
    sx = Cos(y * 3.14159265358979 / 180#) * k
    best = 1E+300
    For Each p In paths
        n = PathCount(p)
        For i = 0 To n - 2
            ax = (p(i, 0) - x) * sx: ay = (p(i, 1) - y) * k
            bx = (p(i + 1, 0) - x) * sx: by = (p(i + 1, 1) - y) * k
            vx = bx - ax: vy = by - ay
            sq = vx * vx + vy * vy
            If sq > 0 Then
                t = -(ax * vx + ay * vy) / sq
                If t < 0 Then t = 0
                If t > 1 Then t = 1
            Else
                t = 0
            End If
            cx = ax + t * vx: cy = ay + t * vy
            d = cx * cx + cy * cy
            If d < best Then best = d
        Next
    Next
    If best = 1E+300 Then DistanceToPathsM = 1E+300 Else DistanceToPathsM = Sqr(best)
End Function

' LRS measure at the point of the M-aware paths nearest to (x, y); False when the paths carry no measures.
Public Function MeasureNear(ByVal paths As Collection, ByVal x As Double, ByVal y As Double, ByRef m As Double) As Boolean
    Dim p As Variant, i As Long, n As Long, best As Double, found As Boolean
    Dim ax As Double, ay As Double, vx As Double, vy As Double, sq As Double, t As Double, d As Double, sx As Double
    sx = Cos(y * 3.14159265358979 / 180#)
    For Each p In paths
        n = PathCount(p)
        For i = 0 To n - 2
            If p(i, 2) <> NO_M And p(i + 1, 2) <> NO_M Then
                ax = (p(i, 0) - x) * sx: ay = p(i, 1) - y
                vx = (p(i + 1, 0) - p(i, 0)) * sx: vy = p(i + 1, 1) - p(i, 1)
                sq = vx * vx + vy * vy
                If sq > 0 Then
                    t = -(ax * vx + ay * vy) / sq
                    If t < 0 Then t = 0
                    If t > 1 Then t = 1
                Else
                    t = 0
                End If
                d = (ax + t * vx) * (ax + t * vx) + (ay + t * vy) * (ay + t * vy)
                If Not found Or d < best Then
                    best = d: found = True
                    m = p(i, 2) + (p(i + 1, 2) - p(i, 2)) * t
                End If
            End If
        Next
    Next
    MeasureNear = found
End Function

Public Function ValidLonLat(ByVal x As Variant, ByVal y As Variant) As Boolean
    If Not IsNum(x) Or Not IsNum(y) Then Exit Function
    ValidLonLat = (x >= -180 And x <= 180 And y >= -90 And y <= 90)
End Function
