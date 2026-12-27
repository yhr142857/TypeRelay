Attribute VB_Name = "modText"
Option Explicit

' Decode just one layer. Unknown sequences keep the backslash.
Private Function DecodeOnce(ByVal raw As String) As String
    Dim buf As String, ch As String, i As Long, pos As Long
    buf = Space$(Len(raw))
    i = 1
    Do While i <= Len(raw)
        ch = Mid$(raw, i, 1)
        If ch = "\" And i < Len(raw) Then
            Select Case Mid$(raw, i + 1, 1)
                Case "n": ch = vbLf
                Case "r": ch = vbCr
                Case "t": ch = vbTab
                Case "\", """", "'": ch = Mid$(raw, i + 1, 1)
                Case Else: i = i - 1
            End Select
            i = i + 1
        End If
        pos = pos + 1
        Mid$(buf, pos, 1) = ch
        i = i + 1
    Loop
    DecodeOnce = Left$(buf, pos)
End Function

Public Function PrepareText(ByVal raw As String, ByVal escapeMode As Long, ByVal tabMode As Long, ByVal lineMode As Long) As String
    Dim s As String
    If Len(raw) = 0 Then Exit Function
    s = raw
    If escapeMode = 1 Then s = DecodeOnce(s)
    s = Replace(Replace(s, vbCrLf, vbLf), vbCr, vbLf)
    If escapeMode = 2 Then
        s = Replace(s, "\", "\\")
        s = Replace(s, """", "\" & """")
        s = Replace(s, vbLf, "\n")
        s = Replace(s, vbTab, "\t")
    End If
    Select Case tabMode
        Case 0: s = Replace(s, vbTab, Space$(4))
        Case 1: s = Replace(s, vbTab, Space$(2))
        Case 2: s = Replace(s, vbTab, Space$(8))
        Case 4: s = Replace(s, vbTab, "")
    End Select
    Select Case lineMode
        Case 3: s = Replace(s, vbLf, " ")
        Case 4: s = Replace(s, vbLf, "")
    End Select
    PrepareText = s
End Function

Public Function DisplayText(ByVal s As String) As String
    DisplayText = Replace(s, vbLf, vbCrLf)
End Function

Public Function ValidNumber(ByVal s As String, ByVal smallest As Long, ByVal largest As Long) As Boolean
    If Len(s) < 1 Or Len(s) > 6 Then Exit Function
    If s Like "*[!0-9]*" Then Exit Function
    ValidNumber = (CLng(s) >= smallest And CLng(s) <= largest)
End Function

Public Function LegacySafe(ByVal s As String) As Boolean
    Dim i As Long, n As Long
    For i = 1 To Len(s)
        n = AscW(Mid$(s, i, 1))
        If n <> 9 And n <> 10 And (n < 32 Or n > 126) Then Exit Function
    Next
    LegacySafe = True
End Function

Public Function LiteralKey(ByVal ch As String) As String
    ' Never accept a sequence, macro or user-defined shortcut here.
    If Len(ch) <> 1 Then Err.Raise 5
    If AscW(ch) < 32 Or AscW(ch) > 126 Then Err.Raise 5
    If InStr(1, "+^%~(){}[]", ch, vbBinaryCompare) > 0 Then
        LiteralKey = "{" & ch & "}"
    Else
        LiteralKey = ch
    End If
End Function
