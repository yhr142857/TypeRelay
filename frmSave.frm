VERSION 5.00
Begin VB.Form frmSave
   BackColor = &H00FAF6F3&
   Caption = "自动保存设置"
   ClientHeight = 5895
   ClientWidth = 5745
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
   ScaleHeight = 5895
   ScaleWidth = 5745
   StartUpPosition = 1
   BorderStyle = 3
   MaxButton = 0
   MinButton = 0
   ShowInTaskbar = 0
   Begin VB.Label lblHeading
      Left = 330
      Top = 240
      Width = 5200
      Height = 435
      TabIndex = 0
      Caption = "快捷键保存"
      BackStyle = 0
      ForeColor = &H00684D36&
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
   Begin VB.Label lblWarning
      Left = 330
      Top = 820
      Width = 5130
      Height = 750
      TabIndex = 1
      Caption = "浏览器可能弹出“另存为”。请先确认目标编辑器支持所选快捷键。程序只能确认按键已发出。"
      BackStyle = 0
      ForeColor = &H00165486&
   End
   Begin VB.Label lblKey
      Left = 330
      Top = 1725
      Width = 1725
      Height = 345
      TabIndex = 2
      Caption = "保存快捷键"
      BackStyle = 0
      ForeColor = &H00684D36&
   End
   Begin VB.ComboBox cmbKey
      Left = 2130
      Top = 1680
      Width = 3270
      Height = 390
      TabIndex = 3
      Style = 2
   End
   Begin VB.Label lblRule
      Left = 330
      Top = 2355
      Width = 1725
      Height = 345
      TabIndex = 4
      Caption = "触发条件"
      BackStyle = 0
      ForeColor = &H00684D36&
   End
   Begin VB.ComboBox cmbRule
      Left = 2130
      Top = 2310
      Width = 3270
      Height = 390
      TabIndex = 5
      Style = 2
   End
   Begin VB.Label lblEvery
      Left = 330
      Top = 2985
      Width = 1725
      Height = 345
      TabIndex = 6
      Caption = "保存间隔"
      BackStyle = 0
      ForeColor = &H00684D36&
   End
   Begin VB.TextBox txtEvery
      Left = 2130
      Top = 2940
      Width = 1710
      Height = 405
      TabIndex = 7
      MaxLength = 6
   End
   Begin VB.Label lblUnit
      Left = 4050
      Top = 2985
      Width = 1350
      Height = 360
      TabIndex = 8
      Caption = "秒"
      BackStyle = 0
      ForeColor = &H00684D36&
   End
   Begin VB.Label lblWait
      Left = 330
      Top = 3615
      Width = 1725
      Height = 345
      TabIndex = 9
      Caption = "保存后等待"
      BackStyle = 0
      ForeColor = &H00684D36&
   End
   Begin VB.TextBox txtWait
      Left = 2130
      Top = 3570
      Width = 1710
      Height = 405
      TabIndex = 10
      MaxLength = 5
   End
   Begin VB.Label lblMs
      Left = 4050
      Top = 3615
      Width = 1350
      Height = 360
      TabIndex = 11
      Caption = "毫秒"
      BackStyle = 0
      ForeColor = &H00684D36&
   End
   Begin VB.CheckBox chkLast
      Left = 330
      Top = 4290
      Width = 4995
      Height = 405
      TabIndex = 12
      Caption = "输入完成后再保存一次"
      BackColor = &H00FAF6F3&
   End
   Begin VB.CommandButton cmdOK
      Left = 2400
      Top = 5010
      Width = 1425
      Height = 540
      TabIndex = 13
      Caption = "确定"
      Style = 1
      BackColor = &H00FFE5C4&
      Default = -1
   End
   Begin VB.CommandButton cmdCancel
      Left = 3975
      Top = 5010
      Width = 1425
      Height = 540
      TabIndex = 14
      Caption = "取消"
      Style = 1
      BackColor = &H00FFFFFF&
      Cancel = -1
   End
End
Attribute VB_Name = "frmSave"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public Accepted As Boolean

Private Sub Form_Load()
    cmbKey.AddItem "Ctrl + S"
    cmbKey.AddItem "Ctrl + Shift + S"
    cmbKey.AddItem "Ctrl + Alt + S"
    cmbRule.AddItem "按输入时间"
    cmbRule.AddItem "按字符数量"
    cmbRule.AddItem "按已完成行数"
    cmbRule.AddItem "仅输入完成后"
    cmbKey.ListIndex = SaveKey
    cmbRule.ListIndex = SaveRule
    txtEvery.Text = CStr(SaveEvery)
    txtWait.Text = CStr(SaveWait)
    chkLast.Value = Abs(CInt(SaveLast))
End Sub

Private Sub cmbRule_Click()
    Dim periodic As Boolean
    periodic = (cmbRule.ListIndex <> 3)
    txtEvery.Enabled = periodic
    chkLast.Enabled = periodic
    lblUnit.Caption = Choose(cmbRule.ListIndex + 1, "秒", "字符", "行", "")
End Sub

Private Sub cmdOK_Click()
    If txtEvery.Enabled And Not ValidNumber(txtEvery.Text, 1, 999999) Then
        MsgBox "保存间隔请输入 1 到 999999 的整数。", vbExclamation
        Exit Sub
    End If
    If Not ValidNumber(txtWait.Text, 100, 10000) Then
        MsgBox "等待时间请输入 100 到 10000 毫秒。", vbExclamation
        Exit Sub
    End If
    SaveKey = cmbKey.ListIndex
    SaveRule = cmbRule.ListIndex
    If txtEvery.Enabled Then SaveEvery = CLng(txtEvery.Text)
    SaveWait = CLng(txtWait.Text)
    SaveLast = (chkLast.Value = vbChecked)
    Accepted = True
    Me.Hide
End Sub

Private Sub cmdCancel_Click()
    Me.Hide
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    If UnloadMode = vbFormControlMenu Then
        Cancel = True
        Me.Hide
    End If
End Sub
