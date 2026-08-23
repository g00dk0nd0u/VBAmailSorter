Attribute VB_Name = "modTextNormalize"
Option Explicit

Public Function NormalizeWhitespace(ByVal value As String) As String
    Dim s As String
    s = FoldFullWidthASCII(value)
    s = Replace(Replace(Replace(s, vbTab, " "), vbCr, " "), vbLf, " ")
    Do While InStr(s, "  ") > 0: s = Replace(s, "  ", " "): Loop
    NormalizeWhitespace = Trim$(LCase$(s))
End Function

Public Function FoldFullWidthASCII(ByVal value As String) As String
    Dim i As Long, codePoint As Long, character As String, result As String
    For i = 1 To Len(value)
        character = Mid$(value, i, 1): codePoint = AscW(character)
        If codePoint < 0 Then codePoint = codePoint + 65536
        If codePoint >= &HFF01& And codePoint <= &HFF5E& Then
            result = result & ChrW$(codePoint - &HFEE0&)
        ElseIf codePoint = &H3000& Then
            result = result & " "
        Else
            result = result & character
        End If
    Next
    FoldFullWidthASCII = result
End Function

Public Function NormalizeAddress(ByVal value As String) As String
    Dim s As String, p As Long, q As Long
    s = NormalizeWhitespace(value)
    p = InStr(s, "<")
    If p > 0 Then
        q = InStr(p, s, ">")
        If q > p Then
            s = Mid$(s, p + 1, q - p - 1)
        End If
    End If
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

Private Function NormalizePunctuation(ByVal value As String) As String
    Dim i As Long, character As String, result As String
    For i = 1 To Len(value)
        character = Mid$(value, i, 1)
        If IsSubjectCharacter(character) Then result = result & character Else result = result & " "
    Next
    NormalizePunctuation = NormalizeWhitespace(result)
End Function

Private Function IsSubjectCharacter(ByVal character As String) As Boolean
    Dim codePoint As Long
    codePoint = AscW(character)
    If codePoint < 0 Then codePoint = codePoint + 65536
    If (codePoint >= 48 And codePoint <= 57) Or (codePoint >= 97 And codePoint <= 122) Then IsSubjectCharacter = True: Exit Function
    If character = "-" Or character = "_" Or character = "." Or character = "@" Then IsSubjectCharacter = True: Exit Function
    If IsJapaneseCodePoint(codePoint) Then IsSubjectCharacter = True: Exit Function
    If (codePoint >= &HFF10& And codePoint <= &HFF19&) Or (codePoint >= &HFF21& And codePoint <= &HFF3A&) Or (codePoint >= &HFF41& And codePoint <= &HFF5A&) Then IsSubjectCharacter = True
End Function

Private Function IsJapaneseCodePoint(ByVal codePoint As Long) As Boolean
    IsJapaneseCodePoint = (codePoint >= &H3040 And codePoint <= &H30FF) Or _
                          (codePoint >= &H3400 And codePoint <= &H4DBF) Or _
                          (codePoint >= &H4E00 And codePoint <= &H9FFF&) Or _
                          (codePoint >= &HFF66& And codePoint <= &HFF9F&)
End Function

Private Function IsJapaneseCharacter(ByVal character As String) As Boolean
    Dim codePoint As Long
    If Len(character) = 0 Then Exit Function
    codePoint = AscW(character)
    If codePoint < 0 Then codePoint = codePoint + 65536
    IsJapaneseCharacter = IsJapaneseCodePoint(codePoint)
End Function

Public Function SubjectTokens(ByVal value As String) As Collection
    Dim result As New Collection, seen As Object, parts() As String
    Dim i As Long, segment As String
    Set seen = CreateObject("Scripting.Dictionary")
    parts = Split(NormalizeSubject(value), " ")
    For i = LBound(parts) To UBound(parts)
        segment = parts(i)
        If Len(segment) >= 2 Then
            AddSubjectToken result, seen, segment
            AddJapaneseNGrams result, seen, segment
        End If
        If result.Count >= MS_MAX_SUBJECT_TOKENS Then Exit For
    Next
    Set SubjectTokens = result
End Function

Private Sub AddJapaneseNGrams(ByVal result As Collection, ByVal seen As Object, ByVal segment As String)
    Dim i As Long, runStart As Long, runLength As Long
    i = 1
    Do While i <= Len(segment)
        If result.Count >= MS_MAX_SUBJECT_TOKENS Then Exit Do
        If IsJapaneseCharacter(Mid$(segment, i, 1)) Then
            runStart = i
            Do While i <= Len(segment)
                If Not IsJapaneseCharacter(Mid$(segment, i, 1)) Then Exit Do
                i = i + 1
            Loop
            runLength = i - runStart
            AddNGrams result, seen, Mid$(segment, runStart, runLength), 2
            AddNGrams result, seen, Mid$(segment, runStart, runLength), 3
        Else
            i = i + 1
        End If
    Loop
End Sub

Private Sub AddNGrams(ByVal result As Collection, ByVal seen As Object, ByVal value As String, ByVal size As Long)
    Dim i As Long
    If Len(value) < size Then Exit Sub
    For i = 1 To Len(value) - size + 1
        AddSubjectToken result, seen, Mid$(value, i, size)
        If result.Count >= MS_MAX_SUBJECT_TOKENS Then Exit For
    Next
End Sub

Private Sub AddSubjectToken(ByVal result As Collection, ByVal seen As Object, ByVal token As String)
    If result.Count >= MS_MAX_SUBJECT_TOKENS Then Exit Sub
    If Not seen.Exists(token) Then seen.Add token, True: result.Add token
End Sub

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
