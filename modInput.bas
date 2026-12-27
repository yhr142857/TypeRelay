Attribute VB_Name = "modInput"
Option Explicit

' Win32 INPUT is 28 bytes in a 32-bit VB6 process, including union padding.
Private Type KeyPacket
    kind As Long
    vk As Integer
    scan As Integer
    flags As Long
    stamp As Long
    extra As Long
    pad1 As Long
    pad2 As Long
End Type

Private Type GuiInfo
    cbSize As Long
    flags As Long
    active As Long
    focus As Long
    capture As Long
    menuOwner As Long
    moving As Long
    caret As Long
    rc(0 To 3) As Long
End Type

Private Declare Function SendInput Lib "user32" (ByVal packetCount As Long, firstPacket As KeyPacket, ByVal packetSize As Long) As Long
Private Declare Function GetForegroundWindow Lib "user32" () As Long
Private Declare Function GetWindowThreadProcessId Lib "user32" (ByVal hwnd As Long, pid As Long) As Long
Private Declare Function GetGUIThreadInfo Lib "user32" (ByVal tid As Long, info As GuiInfo) As Long
Private Declare Function GetCurrentProcessId Lib "kernel32" () As Long
Private Declare Function GetAsyncKeyState Lib "user32" (ByVal vk As Long) As Integer
Private Declare Function RegisterHotKey Lib "user32" (ByVal hwnd As Long, ByVal id As Long, ByVal modifiers As Long, ByVal vk As Long) As Long
Private Declare Function UnregisterHotKey Lib "user32" (ByVal hwnd As Long, ByVal id As Long) As Long
Private Declare Function OpenProcess Lib "kernel32" (ByVal accessMask As Long, ByVal inherit As Long, ByVal pid As Long) As Long
Private Declare Function OpenProcessToken Lib "advapi32" (ByVal proc As Long, ByVal accessMask As Long, token As Long) As Long
Private Declare Function GetTokenInformation Lib "advapi32" (ByVal token As Long, ByVal what As Long, buf As Long, ByVal cb As Long, needed As Long) As Long
Private Declare Function GetSidSubAuthority Lib "advapi32" (ByVal sid As Long, ByVal index As Long) As Long
Private Declare Sub CopyLong Lib "kernel32" Alias "RtlMoveMemory" (dest As Long, ByVal ptr As Long, ByVal cb As Long)
Private Declare Function CloseHandle Lib "kernel32" (ByVal handle As Long) As Long
Private Declare Function GetTickCount Lib "kernel32" () As Long

Private targetWindow As Long, targetFocus As Long, targetPid As Long
Private hotWindow As Long
Private keySender As Object
Private Const KEY_UP As Long = 2
Private Const KEY_UNICODE As Long = 4

Public Function TickMs() As Double
    TickMs = CDbl(GetTickCount())
    If TickMs < 0 Then TickMs = TickMs + 4294967296#
End Function

Public Function Elapsed(ByVal t As Double, ByVal prev As Double) As Double
    Elapsed = t - prev
    If Elapsed < 0 Then Elapsed = Elapsed + 4294967296#
End Function

Public Function KeyDownNow(ByVal key As Long) As Boolean
    KeyDownNow = (GetAsyncKeyState(key) < 0)
End Function

Public Function HotPressed(ByVal key As Long) As Boolean
    ' Also recognize a complete tap between timer ticks when Windows reports it.
    HotPressed = ((GetAsyncKeyState(key) And &H8001) <> 0)
End Function

Public Function ModifiersDown() As Boolean
    ModifiersDown = KeyDownNow(16) Or KeyDownNow(17) Or KeyDownNow(18) Or KeyDownNow(91) Or KeyDownNow(92)
End Function

Public Function ReserveKeys(ByVal windowHandle As Long) As Boolean
    If RegisterHotKey(windowHandle, 81, 0, vbKeyF8) = 0 Then Exit Function
    If RegisterHotKey(windowHandle, 82, 0, vbKeyF9) = 0 Then
        UnregisterHotKey windowHandle, 81
        Exit Function
    End If
    GetAsyncKeyState vbKeyF8
    GetAsyncKeyState vbKeyF9
    hotWindow = windowHandle
    ReserveKeys = True
End Function

' Debug.Assert is evaluated only by the IDE, never in a compiled VB6 EXE.
Private Function MarkIDE(ByRef inIDE As Boolean) As Boolean
    inIDE = True
    MarkIDE = True
End Function

Public Function ChooseInputMode(ByVal requested As Long) As Long
    Dim inIDE As Boolean
    Set keySender = Nothing
    ChooseInputMode = 2
    If requested = 2 Then Exit Function
    Debug.Assert MarkIDE(inIDE)
    If requested = 0 And inIDE Then Exit Function

    ' Decide before the first key. Never replay an attempted keystroke.
    On Error Resume Next
    Set keySender = CreateObject("WScript.Shell")
    On Error GoTo 0
    If keySender Is Nothing Then
        If requested = 1 Then ChooseInputMode = -1
    Else
        ChooseInputMode = requested
    End If
End Function

Public Sub ReleaseKeys()
    Set keySender = Nothing
    If hotWindow <> 0 Then
        UnregisterHotKey hotWindow, 81
        UnregisterHotKey hotWindow, 82
        hotWindow = 0
    End If
    targetWindow = 0
    targetFocus = 0
End Sub

Private Function Integrity(ByVal pid As Long) As Long
    Dim proc As Long, token As Long, size As Long, buf(0 To 63) As Long, ptr As Long, rid As Long
    Integrity = -1
    proc = OpenProcess(&H1000&, 0, pid)
    If proc = 0 Then Exit Function
    If OpenProcessToken(proc, 8, token) <> 0 Then
        ' TokenIntegrityLevel contains a mandatory label SID with one RID.
        If GetTokenInformation(token, 25, buf(0), 256, size) <> 0 Then
            ptr = GetSidSubAuthority(buf(0), 0)
            If ptr <> 0 Then
                CopyLong rid, ptr, 4
                Integrity = rid
            End If
        End If
        CloseHandle token
    End If
    CloseHandle proc
End Function

Public Function CheckTarget(ByVal acquire As Boolean) As String
    Dim win As Long, pid As Long, tid As Long, info As GuiInfo, mine As Long, theirs As Long
    CheckTarget = "请切回原来的输入框"
    win = GetForegroundWindow()
    If win = 0 Then Exit Function
    tid = GetWindowThreadProcessId(win, pid)
    If tid = 0 Or pid = GetCurrentProcessId() Then Exit Function
    info.cbSize = LenB(info)
    If GetGUIThreadInfo(tid, info) = 0 Then Exit Function
    If info.focus = 0 Or (info.flags And &H1E&) <> 0 Then Exit Function
    If acquire Then
        mine = Integrity(GetCurrentProcessId())
        theirs = Integrity(pid)
        If mine < 0 Or theirs < 0 Then
            CheckTarget = "无法确认目标权限，已取消"
            Exit Function
        End If
        If theirs > mine Then
            CheckTarget = "目标权限更高，已取消"
            Exit Function
        End If
        targetWindow = win
        targetPid = pid
        targetFocus = info.focus
    End If
    If win = targetWindow And pid = targetPid And info.focus = targetFocus Then CheckTarget = ""
End Function

Private Sub MakeKey(ByRef p As KeyPacket, ByVal key As Long, ByVal flags As Long)
    p.kind = 1
    p.flags = flags
    If (flags And KEY_UNICODE) <> 0 Then
        p.scan = CInt(key)
    Else
        p.vk = CInt(key)
    End If
End Sub

Private Sub Dispatch(ByRef packets() As KeyPacket, ByVal n As Long)
    Dim sent As Long, i As Long, firstRelease As Long
    If CheckTarget(False) <> "" Or ModifiersDown() Or HotPressed(vbKeyF8) Then Err.Raise 5
    sent = SendInput(n, packets(0), LenB(packets(0)))
    If sent <> n Then
        ' A partial write can leave modifiers down. Release only unpaired keys.
        If sent > 0 Then
            firstRelease = n - sent
            If firstRelease < sent Then firstRelease = sent
            For i = firstRelease To n - 1
                SendInput 1, packets(i), LenB(packets(i))
            Next
        End If
        Err.Raise vbObjectError + 701, "SendInput", "按键未完整发送"
    End If
End Sub

Private Sub SendChord(ByVal key As Long, Optional ByVal mod1 As Long = 0, Optional ByVal mod2 As Long = 0)
    Dim p(0 To 5) As KeyPacket, n As Long
    If mod1 <> 0 Then
        MakeKey p(n), mod1, 0
        n = n + 1
    End If
    If mod2 <> 0 Then
        MakeKey p(n), mod2, 0
        n = n + 1
    End If
    MakeKey p(n), key, 0
    MakeKey p(n + 1), key, KEY_UP
    n = n + 2
    If mod2 <> 0 Then
        MakeKey p(n), mod2, KEY_UP
        n = n + 1
    End If
    If mod1 <> 0 Then
        MakeKey p(n), mod1, KEY_UP
        n = n + 1
    End If
    Dispatch p, n
End Sub

Public Sub SendSave(ByVal choice As Long)
    Select Case choice
        Case 0: SendChord vbKeyS, vbKeyControl
        Case 1: SendChord vbKeyS, vbKeyControl, vbKeyShift
        Case 2: SendChord vbKeyS, vbKeyControl, vbKeyMenu
        Case Else: Err.Raise 5
    End Select
End Sub

Public Sub SendCharacter(ByVal ch As String, ByVal mode As Long, ByVal lineMode As Long)
    Dim p(0 To 1) As KeyPacket, spec As String, legacy As Boolean
    If Len(ch) <> 1 Then Err.Raise 5
    If mode = 1 Then
        Select Case ch
            Case vbLf
                Select Case lineMode
                    Case 0: spec = "{ENTER}"
                    Case 1: spec = "+{ENTER}"
                    Case 2: spec = "^{ENTER}"
                    Case Else: Err.Raise 5
                End Select
            Case vbTab: spec = "{TAB}"
            Case Else: spec = LiteralKey(ch)
        End Select
        SendLegacy spec
    ElseIf ch = vbLf Then
        Select Case lineMode
            Case 0: SendChord vbKeyReturn
            Case 1: SendChord vbKeyReturn, vbKeyShift
            Case 2: SendChord vbKeyReturn, vbKeyControl
            Case Else: Err.Raise 5
        End Select
    ElseIf ch = vbTab Then
        SendChord vbKeyTab
    Else
        legacy = (mode = 0 And ch Like "[A-Za-z0-9 ]")
        If legacy Then
            SendLegacy LiteralKey(ch)
        Else
            MakeKey p(0), AscW(ch), KEY_UNICODE
            MakeKey p(1), AscW(ch), KEY_UNICODE Or KEY_UP
            Dispatch p, 2
        End If
    End If
End Sub

Private Sub SendLegacy(ByVal spec As String)
    Dim code As Long
    If CheckTarget(False) <> "" Or ModifiersDown() Or HotPressed(vbKeyF8) Then Err.Raise 5
    On Error GoTo failed
    keySender.SendKeys spec
    Exit Sub
failed:
    code = Err.Number
    Err.Raise code, "SendKeys", "请改用 SendInput"
End Sub
