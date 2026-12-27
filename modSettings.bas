Attribute VB_Name = "modSettings"
Option Explicit

' Session only. Never persist the text or auto-enable shortcut sending.
Public SaveKey As Long
Public SaveRule As Long
Public SaveEvery As Long
Public SaveWait As Long
Public SaveLast As Boolean

Public Sub DefaultSave()
    SaveKey = 0
    SaveRule = 0
    SaveEvery = 30
    SaveWait = 500
    SaveLast = True
End Sub

Public Function EditSave() As Boolean
    Dim dlg As New frmSave
    dlg.Show vbModal, Form1
    EditSave = dlg.Accepted
    Unload dlg
    Set dlg = Nothing
End Function
