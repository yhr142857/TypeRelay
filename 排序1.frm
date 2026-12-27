VERSION 5.00
Begin VB.Form Form1
   BackColor = &H00FAF6F3&
   Caption = "文本输入器 3.0"
   ClientHeight = 9645
   ClientWidth = 13350
   ClientLeft = 120
   ClientTop = 480
   BeginProperty Font
      Name = "微软雅黑"
      Size = 9
      Charset = 134
      Weight = 400
      Underline = 0
      Italic = 0
      Strikethrough = 0
   EndProperty
   ScaleHeight = 9645
   ScaleWidth = 13350
   StartUpPosition = 2

   Begin VB.CommandButton cmdRaw
      Left = 300
      Top = 285
      Width = 1635
      Height = 525
      TabIndex = 0
      Caption = "原始文本"
      Style = 1
      BackColor = &H00FFE5C6&
   End
   Begin VB.CommandButton cmdPreview
      Left = 1995
      Top = 285
      Width = 1635
      Height = 525
      TabIndex = 1
      Caption = "输入预览"
      Style = 1
      BackColor = &H00FFFFFF&
   End
   Begin VB.CommandButton cmdSent
      Left = 3690
      Top = 285
      Width = 1455
      Height = 525
      TabIndex = 2
      Caption = "已发送"
      Style = 1
      BackColor = &H00FFFFFF&
      ToolTipText = "只表示系统已接收按键，目标程序的实际内容请自行核对。"
   End
   Begin VB.CommandButton cmdHelp
      Left = 7770
      Top = 285
      Width = 1455
      Height = 525
      TabIndex = 3
      Caption = "使用说明"
      Style = 1
      BackColor = &H00FFFFFF&
   End
   Begin VB.TextBox txtRaw
      Left = 300
      Top = 1005
      Width = 8925
      Height = 5430
      TabIndex = 4
      ForeColor = &H00452D16&
      BeginProperty Font
      Name = "Consolas"
      Size = 11
      Charset = 0
      Weight = 400
      Underline = 0
      Italic = 0
      Strikethrough = 0
   EndProperty
      MultiLine = -1
      ScrollBars = 3
      MaxLength = 65535
   End
   Begin VB.TextBox txtView
      Left = 300
      Top = 1005
      Width = 8925
      Height = 5430
      TabIndex = 5
      ForeColor = &H00654924&
      BeginProperty Font
      Name = "Consolas"
      Size = 11
      Charset = 0
      Weight = 400
      Underline = 0
      Italic = 0
      Strikethrough = 0
   EndProperty
      MultiLine = -1
      ScrollBars = 3
      Locked = -1
      Visible = 0
      BackColor = &H00FCFAF7&
   End
   Begin VB.Label lblStats
      Left = 300
      Top = 6690
      Width = 7125
      Height = 390
      TabIndex = 6
      Caption = ""
      BackStyle = 0
      ForeColor = &H00684D36&
   End
   Begin VB.CommandButton cmdClear
      Left = 7620
      Top = 6570
      Width = 1605
      Height = 525
      TabIndex = 7
      Caption = "清空文本"
      Style = 1
      BackColor = &H00FFFFFF&
   End
   Begin VB.Shape shDivider
      Left = 9480
      Top = 270
      Width = 15
      Height = 6870
      BorderStyle = 0
      FillStyle = 0
      FillColor = &H00F0E7DF&
   End
   Begin VB.Label lblTitle
      Left = 9810
      Top = 285
      Width = 3240
      Height = 465
      TabIndex = 8
      Caption = "输入设置"
      BackStyle = 0
      ForeColor = &H00643D1A&
      BeginProperty Font
      Name = "微软雅黑"
      Size = 13
      Charset = 134
      Weight = 700
      Underline = 0
      Italic = 0
      Strikethrough = 0
   EndProperty
   End
   Begin VB.Label lblMode
      Left = 9810
      Top = 960
      Width = 3195
      Height = 330
      TabIndex = 9
      Caption = "注入方式"
      BackStyle = 0
      ForeColor = &H00684D36&
   End
   Begin VB.ComboBox cmbMode
      Left = 9810
      Top = 1305
      Width = 3240
      Height = 390
      TabIndex = 10
      Style = 2
      ToolTipText = "F5 调试时 Auto 使用 SendInput，编译后可自动混合使用两种方式。"
   End
   Begin VB.Label lblEscape
      Left = 9810
      Top = 1845
      Width = 3240
      Height = 330
      TabIndex = 11
      Caption = "转义处理"
      BackStyle = 0
      ForeColor = &H00684D36&
   End
   Begin VB.ComboBox cmbEscape
      Left = 9810
      Top = 2190
      Width = 3240
      Height = 390
      TabIndex = 12
      Style = 2
      ToolTipText = "输入程序代码时，通常应选择原样输出。"
   End
   Begin VB.Label lblTab
      Left = 9810
      Top = 2730
      Width = 3240
      Height = 330
      TabIndex = 13
      Caption = "Tab 处理"
      BackStyle = 0
      ForeColor = &H00684D36&
   End
   Begin VB.ComboBox cmbTab
      Left = 9810
      Top = 3075
      Width = 3240
      Height = 390
      TabIndex = 14
      Style = 2
      ToolTipText = "真实 Tab 可能切换焦点。"
   End
   Begin VB.Label lblLine
      Left = 9810
      Top = 3615
      Width = 3240
      Height = 330
      TabIndex = 15
      Caption = "换行方式"
      BackStyle = 0
      ForeColor = &H00684D36&
   End
   Begin VB.ComboBox cmbLine
      Left = 9810
      Top = 3960
      Width = 3240
      Height = 390
      TabIndex = 16
      Style = 2
      ToolTipText = "某些网页会在按 Enter 时提交内容。"
   End
   Begin VB.Label lblDelay
      Left = 9810
      Top = 4620
      Width = 1365
      Height = 330
      TabIndex = 17
      Caption = "启动延迟"
      BackStyle = 0
      ForeColor = &H00684D36&
   End
   Begin VB.TextBox txtDelay
      Left = 11235
      Top = 4560
      Width = 1020
      Height = 420
      TabIndex = 18
      ToolTipText = "1 到 60 秒"
      MaxLength = 2
   End
   Begin VB.Label lblSecs
      Left = 12420
      Top = 4620
      Width = 645
      Height = 330
      TabIndex = 19
      Caption = "秒"
      BackStyle = 0
      ForeColor = &H00684D36&
   End
   Begin VB.Label lblSpeed
      Left = 9810
      Top = 5175
      Width = 1365
      Height = 330
      TabIndex = 20
      Caption = "输入间隔"
      BackStyle = 0
      ForeColor = &H00684D36&
   End
   Begin VB.TextBox txtSpeed
      Left = 11235
      Top = 5115
      Width = 1020
      Height = 420
      TabIndex = 21
      ToolTipText = "15 到 5000 毫秒，实际速度受系统计时精度影响。"
      MaxLength = 4
   End
   Begin VB.Label lblMs
      Left = 12420
      Top = 5175
      Width = 680
      Height = 330
      TabIndex = 22
      Caption = "毫秒"
      BackStyle = 0
      ForeColor = &H00684D36&
   End
   Begin VB.CheckBox chkSave
      Left = 9810
      Top = 5790
      Width = 1770
      Height = 525
      TabIndex = 23
      Caption = "自动保存"
      BackColor = &H00FAF6F3&
   End
   Begin VB.CommandButton cmdSave
      Left = 11655
      Top = 5790
      Width = 1395
      Height = 525
      TabIndex = 24
      Caption = "设置…"
      Style = 1
      BackColor = &H00FFFFFF&
   End
   Begin VB.CommandButton cmdReset
      Left = 9810
      Top = 6570
      Width = 3240
      Height = 525
      TabIndex = 25
      Caption = "恢复默认设置"
      Style = 1
      BackColor = &H00FFFFFF&
      ToolTipText = "保留原文，只重置输入和保存参数。"
   End
   Begin VB.Shape shBar
      Left = 300
      Top = 7410
      Width = 12750
      Height = 15
      BorderStyle = 0
      FillStyle = 0
      FillColor = &H00F0E7DF&
   End
   Begin VB.CommandButton cmdStart
      Left = 300
      Top = 7710
      Width = 2130
      Height = 645
      TabIndex = 26
      Caption = "开始输入"
      Style = 1
      BackColor = &H00FFE1B6&
      BeginProperty Font
      Name = "微软雅黑"
      Size = 10
      Charset = 134
      Weight = 700
      Underline = 0
      Italic = 0
      Strikethrough = 0
   EndProperty
   End
   Begin VB.CommandButton cmdPause
      Left = 2580
      Top = 7710
      Width = 1860
      Height = 645
      TabIndex = 27
      Caption = "暂停   F9"
      Style = 1
      BackColor = &H00BAE7FF&
   End
   Begin VB.CommandButton cmdStop
      Left = 4590
      Top = 7710
      Width = 1860
      Height = 645
      TabIndex = 28
      Caption = "停止   F8"
      Style = 1
      BackColor = &H00D4D4FF&
   End
   Begin VB.Label lblHint
      Left = 6660
      Top = 7830
      Width = 6390
      Height = 435
      TabIndex = 29
      Caption = "倒计时结束前，请点到目标输入框。"
      BackStyle = 0
      ForeColor = &H00684D36&
      Alignment = 1
   End
   Begin VB.Shape shTrack
      Left = 300
      Top = 8670
      Width = 11730
      Height = 135
      BorderStyle = 0
      FillStyle = 0
      FillColor = &H00EFE3D9&
   End
   Begin VB.Shape shDone
      Left = 300
      Top = 8670
      Width = 15
      Height = 135
      BorderStyle = 0
      FillStyle = 0
      FillColor = &H00BA7A24&
      Visible = 0
   End
   Begin VB.Label lblPercent
      Left = 12090
      Top = 8550
      Width = 960
      Height = 390
      TabIndex = 30
      Caption = "0%"
      BackStyle = 0
      ForeColor = &H00684D36&
      BeginProperty Font
      Name = "微软雅黑"
      Size = 10
      Charset = 134
      Weight = 700
      Underline = 0
      Italic = 0
      Strikethrough = 0
   EndProperty
      Alignment = 1
   End
   Begin VB.Label lblState
      Left = 300
      Top = 9090
      Width = 6405
      Height = 435
      TabIndex = 31
      Caption = "就绪"
      BackStyle = 0
      ForeColor = &H00995F15&
      BeginProperty Font
      Name = "微软雅黑"
      Size = 9
      Charset = 134
      Weight = 700
      Underline = 0
      Italic = 0
      Strikethrough = 0
   EndProperty
   End
   Begin VB.Label lblCount
      Left = 6825
      Top = 9090
      Width = 6225
      Height = 435
      TabIndex = 32
      Caption = ""
      BackStyle = 0
      ForeColor = &H00684D36&
      Alignment = 1
   End
   Begin VB.Timer tmrRun
      Left = 0
      Top = 0
      Interval = 15
      Enabled = 0
   End
   Begin VB.Menu mnuFile
      Caption = "文件(&F)"
      Begin VB.Menu mnuClear
         Caption = "清空文本"
      End
      Begin VB.Menu mnuExit
         Caption = "退出"
      End
   End
   Begin VB.Menu mnuSettings
      Caption = "设置(&S)"
      Begin VB.Menu mnuSave
         Caption = "自动保存设置..."
      End
      Begin VB.Menu mnuReset
         Caption = "恢复默认设置"
      End
   End
   Begin VB.Menu mnuHelp
      Caption = "帮助(&H)"
      Begin VB.Menu mnuGuide
         Caption = "使用说明"
      End
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const idle As Long = 0
Private Const countdown As Long = 1
Private Const typing As Long = 2
Private Const paused As Long = 3
Private Const saving As Long = 4
Private activeMode As Long
Private shownOffset As Long
Private phase As Long, view As Long, resumePhase As Long
Private ready As Boolean, internalChange As Boolean, resizing As Boolean, busy As Boolean
Private stopRequested As Boolean, pauseRequested As Boolean, wasF9 As Boolean
Private preview As String, payload As String, offset As Long
Private intervalMs As Long, delayMs As Long, sinceKey As Double
Private lastTick As Double, stateTime As Double, lastDraw As Double
Private saveTime As Double, saveChars As Long, saveLines As Long, savedCount As Long
Private savePending As Boolean, acquired As Boolean

Private Sub Form_Load()
    cmbMode.AddItem "Auto   自动选择"
    cmbMode.AddItem "SendKeys   仅英文及符号"
    cmbMode.AddItem "SendInput   Unicode"
    cmbEscape.AddItem "关闭   原样输出"
    cmbEscape.AddItem "解析转义字符"
    cmbEscape.AddItem "生成转义字符"
    cmbTab.AddItem "转换为 4 个空格"
    cmbTab.AddItem "转换为 2 个空格"
    cmbTab.AddItem "转换为 8 个空格"
    cmbTab.AddItem "发送真实 Tab"
    cmbTab.AddItem "忽略 Tab"
    cmbLine.AddItem "Enter"
    cmbLine.AddItem "Shift + Enter"
    cmbLine.AddItem "Ctrl + Enter"
    cmbLine.AddItem "转换为空格"
    cmbLine.AddItem "忽略换行"
    ready = True
    ResetSettings
    SelectView 0
    Form_Resize
End Sub

Private Sub ResetSettings()
    internalChange = True
    cmbMode.ListIndex = 0
    cmbEscape.ListIndex = 0
    cmbTab.ListIndex = 0
    cmbLine.ListIndex = 0
    txtDelay.Text = "3"
    txtSpeed.Text = "50"
    chkSave.Value = vbUnchecked
    DefaultSave
    internalChange = False
    EnableControls
    Rebuild
End Sub

Private Sub Form_Resize()
    Dim dx As Single, dy As Single, delta As Single, c As Control
    If Not ready Or resizing Or WindowState = vbMinimized Then Exit Sub
    resizing = True
    If WindowState = vbNormal Then
        If ScaleWidth < 12300 Then Width = Width + 12300 - ScaleWidth
        If ScaleHeight < 9510 Then Height = Height + 9510 - ScaleHeight
    End If
    dx = ScaleWidth - 13350
    dy = ScaleHeight - 9645
    delta = 9810 + dx - lblTitle.Left
    For Each c In Controls
        Select Case c.Name
            Case "lblTitle", "lblMode", "cmbMode", "lblEscape", "cmbEscape", "lblTab", "cmbTab", "lblLine", "cmbLine", "lblDelay", "txtDelay", "lblSecs", "lblSpeed", "txtSpeed", "lblMs", "chkSave", "cmdSave", "cmdReset"
                c.Left = c.Left + delta
        End Select
    Next
    txtRaw.Move 300, 1005, 8925 + dx, 5430 + dy
    txtView.Move txtRaw.Left, txtRaw.Top, txtRaw.Width, txtRaw.Height
    cmdHelp.Left = 7770 + dx
    cmdClear.Move 7620 + dx, 6570 + dy
    lblStats.Move 300, 6690 + dy, 7125 + dx
    shDivider.Move 9480 + dx, 270, 15, 6870 + dy
    cmdReset.Top = 6570 + dy
    shBar.Move 300, 7410 + dy, 12750 + dx
    cmdStart.Top = 7710 + dy
    cmdPause.Top = cmdStart.Top
    cmdStop.Top = cmdStart.Top
    lblHint.Move 6660, 7830 + dy, 6390 + dx
    shTrack.Move 300, 8670 + dy, 11730 + dx
    shDone.Top = shTrack.Top
    lblPercent.Move 12090 + dx, 8550 + dy
    lblState.Top = 9090 + dy
    lblCount.Move 6825, lblState.Top, 6225 + dx
    resizing = False
    If Not internalChange Then DrawProgress
End Sub

Private Sub SelectView(ByVal choice As Long)
    view = choice
    cmdRaw.BackColor = vbWhite
    cmdPreview.BackColor = vbWhite
    cmdSent.BackColor = vbWhite
    Select Case choice
        Case 0: cmdRaw.BackColor = RGB(198, 229, 255)
        Case 1: cmdPreview.BackColor = RGB(198, 229, 255)
        Case 2: cmdSent.BackColor = RGB(198, 229, 255)
    End Select
    txtRaw.Visible = (view = 0)
    txtView.Visible = (view <> 0)
    If view = 1 Then txtView.Text = DisplayText(preview)
    shownOffset = -1
    If view = 2 Then DrawSent
End Sub

Private Sub DrawSent()
    If shownOffset = offset Then Exit Sub
    txtView.Text = DisplayText(Left$(payload, offset))
    txtView.SelStart = Len(txtView.Text)
    shownOffset = offset
End Sub

Private Sub Rebuild()
    Dim s As String, lines As Long
    If Not ready Or internalChange Or phase <> idle Then Exit Sub
    s = txtRaw.Text
    preview = PrepareText(s, cmbEscape.ListIndex, cmbTab.ListIndex, cmbLine.ListIndex)
    If Len(s) > 0 Then lines = 1 + Len(s) - Len(Replace(s, vbLf, ""))
    lblStats.Caption = "原文 " & CStr(Len(Replace(s, vbCr, ""))) & " 字符    " & lines & " 行     |     待发送 " & Len(preview) & " 字符"
    If view = 1 Then txtView.Text = DisplayText(preview)
    lblState.Caption = "就绪"
    DrawProgress
End Sub

Private Sub DrawProgress()
    Dim total As Long, pct As Double, speed As Long, detail As String
    total = Len(payload)
    If total > 0 Then pct = offset / total
    shDone.Visible = (pct > 0)
    If pct > 0 Then shDone.Width = 15 + (shTrack.Width - 15) * pct
    lblPercent.Caption = CStr(Int(pct * 100)) & "%"
    If phase = idle Then
        If ValidNumber(txtSpeed.Text, 15, 5000) Then speed = CLng(txtSpeed.Text)
        detail = "预计输入 " & Format$(Len(preview) * CDbl(speed) / 1000, "0.0") & " 秒"
        If speed = 0 Then detail = "请输入有效的输入间隔"
        If total > 0 Then detail = "上次 " & offset & "/" & total & "    " & detail
    Else
        detail = offset & " / " & total & "    剩余约 " & Format$((total - offset) * CDbl(intervalMs) / 1000, "0.0") & " 秒"
        If view = 2 Then DrawSent
    End If
    If savedCount > 0 Then detail = detail & "    保存按键 " & savedCount & " 次"
    lblCount.Caption = detail
End Sub

Private Sub EnableControls()
    Dim editable As Boolean
    editable = (phase = idle)
    txtRaw.Locked = Not editable
    cmbMode.Enabled = editable
    cmbEscape.Enabled = editable
    cmbTab.Enabled = editable
    cmbLine.Enabled = editable
    txtDelay.Enabled = editable
    txtSpeed.Enabled = editable
    chkSave.Enabled = editable
    cmdSave.Enabled = editable And chkSave.Value = vbChecked
    cmdReset.Enabled = editable
    cmdClear.Enabled = editable
    cmdStart.Enabled = editable
    cmdHelp.Enabled = editable
    mnuClear.Enabled = editable
    mnuSettings.Enabled = editable
    mnuGuide.Enabled = editable
    cmdStop.Enabled = Not editable
    cmdPause.Enabled = (phase = typing Or phase = paused Or phase = saving)
    cmdPause.Caption = IIf(phase = paused, "继续   F9", "暂停   F9")
    If phase <> countdown Then cmdStart.Caption = "开始输入"
End Sub

Private Sub cmdRaw_Click()
    SelectView 0
End Sub

Private Sub cmdPreview_Click()
    SelectView 1
End Sub

Private Sub cmdSent_Click()
    SelectView 2
End Sub

Private Sub cmdClear_Click()
    If phase <> idle Then Exit Sub
    If Len(txtRaw.Text) > 0 Then
        If MsgBox("清空原文和发送记录？", vbOKCancel Or vbQuestion Or vbDefaultButton2) <> vbOK Then Exit Sub
    End If
    payload = ""
    offset = 0
    savedCount = 0
    SelectView 0
    txtRaw.Text = ""
    Rebuild
    txtRaw.SetFocus
End Sub

Private Sub cmdReset_Click()
    If phase <> idle Then Exit Sub
    ResetSettings
    lblState.Caption = "已恢复默认设置，原文已保留"
End Sub

Private Sub txtRaw_Change()
    Rebuild
End Sub

Private Sub txtSpeed_Change()
    If ready And Not internalChange Then DrawProgress
End Sub

Private Sub cmbEscape_Click()
    Rebuild
End Sub

Private Sub cmbTab_Click()
    Rebuild
End Sub

Private Sub cmbLine_Click()
    Rebuild
End Sub

Private Sub chkSave_Click()
    If internalChange Then Exit Sub
    If chkSave.Value = vbChecked Then
        If Not EditSave() Then chkSave.Value = vbUnchecked
    End If
    EnableControls
End Sub

Private Sub cmdSave_Click()
    If EditSave() Then lblState.Caption = "已更新保存设置"
End Sub

Private Sub cmdHelp_Click()
    Dim s As String
    s = "输入或粘贴原文，先检查预览。点开始，在倒计时内单击目标输入框。" & vbCrLf & vbCrLf
    s = s & "按 F8 停止，F9 暂停或继续。切换窗口或按住修饰键会暂停。恢复前请确认光标位置，网页内不同输入框可能共享焦点。" & vbCrLf & vbCrLf
    s = s & "在 VB6 中按 F5 时，Auto 使用 SendInput。编译后 Auto 对英文和数字优先使用 Windows 脚本宿主的 SendKeys。手动选择 SendKeys 时请使用英文输入法。VB6 文本框使用系统代码页，请核对生僻字和表情。" & vbCrLf & vbCrLf
    s = s & "解析只处理一层 \n、\r、\t、反斜杠和引号。发送代码时建议关闭。回车可能提交表单，Tab 可能切换焦点。保存按键不保证网站保存成功。"
    MsgBox s, vbInformation, "使用说明"
End Sub

Private Sub mnuClear_Click()
    cmdClear_Click
End Sub

Private Sub mnuExit_Click()
    Unload Me
End Sub

Private Sub mnuSave_Click()
    If chkSave.Value = vbChecked Then
        cmdSave_Click
    Else
        chkSave.Value = vbChecked
    End If
End Sub

Private Sub mnuReset_Click()
    cmdReset_Click
End Sub

Private Sub mnuGuide_Click()
    cmdHelp_Click
End Sub

Private Sub cmdStart_Click()
    If phase <> idle Or busy Then Exit Sub
    If Len(preview) = 0 Then
        MsgBox "处理后没有可发送的文本。", vbInformation
        Exit Sub
    End If
    If Not ValidNumber(txtDelay.Text, 1, 60) Or Not ValidNumber(txtSpeed.Text, 15, 5000) Then
        MsgBox "延迟请输入 1 到 60 秒，输入间隔请输入 15 到 5000 毫秒，均为整数。", vbExclamation
        Exit Sub
    End If
    If cmbMode.ListIndex = 1 And Not LegacySafe(preview) Then
        MsgBox "纯 SendKeys 只支持可打印的 ASCII 字符、换行和 Tab。含中文时请选择 Auto 或 SendInput。", vbExclamation
        Exit Sub
    End If
    If InStr(preview, vbTab) > 0 Or InStr(preview, vbLf) > 0 Then
        If MsgBox("换行键可能提交表单，真实 Tab 可能改变光标位置。已确认目标支持当前设置？", vbOKCancel Or vbExclamation Or vbDefaultButton2) <> vbOK Then Exit Sub
    End If
    If Not ReserveKeys(Me.hwnd) Then
        MsgBox "无法注册 F8 或 F9。请先解除快捷键占用。", vbExclamation
        Exit Sub
    End If
    On Error GoTo failed
    activeMode = ChooseInputMode(cmbMode.ListIndex)
    If activeMode < 0 Then
        Finish "SendKeys 组件不可用，请选 SendInput"
        Exit Sub
    End If
    payload = preview
    offset = 0
    intervalMs = CLng(txtSpeed.Text)
    delayMs = CLng(txtDelay.Text) * 1000
    sinceKey = intervalMs
    savedCount = 0
    savePending = False
    ResetCounters
    stopRequested = False
    pauseRequested = False
    acquired = False
    resumePhase = typing
    wasF9 = KeyDownNow(vbKeyF9)
    SelectView 2
    CountdownStart
    DrawProgress
    tmrRun.Enabled = True
    Exit Sub
failed:
    Finish "启动失败 " & Err.Number
End Sub

Private Sub CountdownStart()
    phase = countdown
    stateTime = 0
    lastTick = TickMs()
    lastDraw = lastTick
    lblHint.Caption = "请在倒计时结束前单击目标输入框。"
    lblState.Caption = IIf(acquired, "等待返回原输入框", "等待选择输入框")
    cmdStart.Caption = CStr(delayMs \ 1000) & " 秒后开始"
    EnableControls
End Sub

Private Sub ResetCounters()
    saveTime = 0
    saveChars = 0
    saveLines = 0
End Sub

Private Function ShouldSave() As Boolean
    If chkSave.Value <> vbChecked Then Exit Function
    Select Case SaveRule
        Case 0: ShouldSave = (saveTime >= CDbl(SaveEvery) * 1000)
        Case 1: ShouldSave = (saveChars >= SaveEvery)
        Case 2: ShouldSave = (saveLines >= SaveEvery)
    End Select
    If offset = Len(payload) Then
        If SaveLast Or SaveRule = 3 Then ShouldSave = True
    End If
End Function

Private Sub Finish(ByVal reason As String)
    tmrRun.Enabled = False
    ReleaseKeys
    phase = idle
    If view = 2 Then DrawSent
    EnableControls
    lblHint.Caption = "倒计时结束前，请点到目标输入框。"
    lblState.Caption = reason
    DrawProgress
End Sub

Private Sub PauseNow(ByVal reason As String)
    If phase = saving Or phase = typing Then resumePhase = phase
    phase = paused
    lblState.Caption = reason
    lblHint.Caption = "回到原输入框，确认光标位置后按 F9。"
    EnableControls
    DrawProgress
End Sub

Private Sub ContinueNow()
    If CheckTarget(False) <> "" Or ModifiersDown() Then
        lblState.Caption = "请回到原输入框，松开修饰键再按 F9"
        Exit Sub
    End If
    phase = resumePhase
    lastTick = TickMs()
    stateTime = 0
    lblState.Caption = IIf(phase = saving, "等待保存", "正在输入")
    lblHint.Caption = "F9 暂停或继续，F8 停止。"
    EnableControls
End Sub

Private Sub cmdStop_Click()
    If busy Then
        stopRequested = True
    ElseIf phase <> idle Then
        Finish "已停止"
    End If
End Sub

Private Sub cmdPause_Click()
    If busy Then
        pauseRequested = True
    ElseIf phase = paused Then
        CountdownStart
    ElseIf phase = typing Or phase = saving Then
        PauseNow "已暂停"
    End If
End Sub

Private Sub tmrRun_Timer()
    Dim t As Double, dt As Double, f9 As Boolean, toggle As Boolean, problem As String
    If busy Or phase = idle Then Exit Sub
    On Error GoTo failed
    busy = True
    t = TickMs()
    dt = Elapsed(t, lastTick)
    lastTick = t
    If stopRequested Or HotPressed(vbKeyF8) Then
        Finish "已停止"
        GoTo done
    End If
    f9 = HotPressed(vbKeyF9)
    toggle = (f9 And Not wasF9) Or pauseRequested
    pauseRequested = False
    wasF9 = f9
    If phase = countdown Then
        stateTime = stateTime + dt
        If stateTime < delayMs Then
            cmdStart.Caption = CStr(Int((delayMs - stateTime + 999) / 1000)) & " 秒后开始"
        Else
            problem = CheckTarget(Not acquired)
            If problem <> "" Then
                If acquired Then
                    PauseNow "仍未返回原输入框，已暂停"
                Else
                    If problem = "请切回原来的输入框" Then problem = "未选中外部输入框，已取消"
                    Finish problem
                End If
            Else
                acquired = True
                If ModifiersDown() Then
                    PauseNow "检测到修饰键，已暂停"
                Else
                    ContinueNow
                End If
            End If
        End If
        GoTo done
    End If
    If phase = paused Then
        If toggle Then ContinueNow
        GoTo done
    End If
    If toggle Then
        PauseNow "已暂停"
    ElseIf CheckTarget(False) <> "" Then
        PauseNow "目标或焦点变化，已暂停"
    ElseIf ModifiersDown() Then
        PauseNow "检测到修饰键，已暂停"
    ElseIf dt > 1500 Then
        PauseNow "系统长时间无响应，已暂停"
    ElseIf phase = saving Then
        stateTime = stateTime + dt
        If stateTime >= SaveWait Then
            If offset = Len(payload) Then
                Finish "发送完成，请核对保存结果"
            Else
                phase = typing
                sinceKey = intervalMs
                lblState.Caption = "正在输入"
            End If
        End If
    Else
        PerformStep dt
    End If
    If phase <> idle And phase <> paused And Elapsed(t, lastDraw) >= 150 Then
        DrawProgress
        lastDraw = t
    End If
done:
    busy = False
    Exit Sub
failed:
    Select Case Err.Source
        Case "SendKeys"
            problem = "SendKeys 出错 " & Err.Number & "，请选 SendInput"
        Case "SendInput"
            problem = "SendInput 未完整发送，请核对目标"
        Case Else
            problem = "已停止，错误 " & Err.Number & "，请检查目标"
    End Select
    Finish problem
    Resume done
End Sub

Private Sub PerformStep(ByVal dt As Double)
    Dim ch As String
    If savePending Then
        SendSave SaveKey
        savePending = False
        savedCount = savedCount + 1
        ResetCounters
        phase = saving
        stateTime = 0
        lblState.Caption = "已发送保存快捷键，等待中"
        DrawProgress
        Exit Sub
    End If
    saveTime = saveTime + dt
    sinceKey = sinceKey + dt
    If sinceKey < intervalMs Then
        If saveChars > 0 Then savePending = ShouldSave()
        Exit Sub
    End If
    ch = Mid$(payload, offset + 1, 1)
    SendCharacter ch, activeMode, cmbLine.ListIndex
    offset = offset + 1
    sinceKey = 0
    saveChars = saveChars + 1
    If ch = vbLf Then saveLines = saveLines + 1
    savePending = ShouldSave()
    If stopRequested Then
        Finish "已停止"
    ElseIf offset = Len(payload) And Not savePending Then
        Finish "发送完成，请核对目标文本"
    End If
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    If busy And (UnloadMode = vbFormControlMenu Or UnloadMode = vbFormCode) Then
        Cancel = True
        stopRequested = True
    End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
    tmrRun.Enabled = False
    ReleaseKeys
End Sub
