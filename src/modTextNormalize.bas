Attribute VB_Name = "modTextNormalize"
Option Explicit

Public Function NormalizeWhitespace(ByVal value As String) As String
    Dim s As String
    s = Replace(Replace(Replace(value, vbTab, " "), vbCr, " "), vbLf, " ")
    Do While InStr(s, "  ") > 0: s = Replace(s, "  ", " "): Loop
    NormalizeWhitespace = Trim$(LCase$(s))
End Function

Public Function NormalizeAddress(ByVal value As String) As String
    Dim s As String, p As Long
    s = NormalizeWhitespace(value)
    p = InStr(s, "<")
    If p > 0 And InStr(p, s, ">") > p Then s = Mid$(s, p + 1, InStr(p, s, ">") - p - 1)
    NormalizeAddress = Replace(Trim$(s), " ", "")
End Function

Public Function NormalizeRecipients(ByVal value As String) As String
    Dim parts() As String, i As Long, item As String, result As String
    value = Replace(Replace(value, ",", ";"), vbTab, " ")
    parts = Split(value, ";")
    For i = LBound(parts) To UBound(parts)
        item = NormalizeAddress(parts(i))
        If Len(item) > 0 Then
            If Len(result) > 0 Then result = result & ";"
            result = result & item
        End If
    Next
    NormalizeRecipients = result
End Function

Public Function NormalizeSubject(ByVal value As String) As String
    Dim s As String, changed As Boolean, prefixes As Variant, i As Long
    s = NormalizeWhitespace(value)
    prefixes = Array("re:", "fw:", "fwd:")
    Do
        changed = False
        For i = LBound(prefixes) To UBound(prefixes)
            If Left$(s, Len(prefixes(i))) = prefixes(i) Then
                s = Trim$(Mid$(s, Len(prefixes(i)) + 1)): changed = True
            End If
        Next
    Loop While changed
    NormalizeSubject = NormalizePunctuation(s)
End Function

Private Function NormalizePunctuation(ByVal s As String) As String
    Dim i As Long, ch As String, result As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If (ch Like "[a-z0-9@._-]") Then result = result & ch Else result = result & " "
    Next
    NormalizePunctuation = NormalizeWhitespace(result)
End Function

Public Function SubjectTokens(ByVal value As String) As Collection
    Dim result As New Collection, seen As Object, parts() As String, i As Long, token As String
    Set seen = CreateObject("Scripting.Dictionary")
    parts = Split(NormalizeSubject(value), " ")
    For i = LBound(parts) To UBound(parts)
        token = parts(i)
        If Len(token) >= 2 And Not seen.Exists(token) Then seen.Add token, True: result.Add token
    Next
    Set SubjectTokens = result
End Function

Public Function RecipientTokens(ByVal value As String) As Collection
    Dim result As New Collection, seen As Object, parts() As String
    Dim i As Long, recipient As String
    Set seen = CreateObject("Scripting.Dictionary")
    parts = Split(value, ";")
    For i = LBound(parts) To UBound(parts)
        recipient = NormalizeAddress(parts(i))
        If Len(recipient) > 0 And Not seen.Exists(recipient) Then
            seen.Add recipient, True
            result.Add recipient
        End If
    Next
    Set RecipientTokens = result
End Function
