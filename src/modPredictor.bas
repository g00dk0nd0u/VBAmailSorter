Attribute VB_Name = "modPredictor"
Option Explicit

Public Sub AddMailFeatures(ByVal stats As Object, ByVal mail As clsMailRecord, ByVal destinationKey As String, ByVal weight As Double)
    AddStat stats, "prior", "*", destinationKey, weight
    AddStat stats, "topic", NormalizeSubject(mail.ConversationTopic), destinationKey, weight
    AddStat stats, "sender", NormalizeAddress(mail.SenderAddress), destinationKey, weight
    AddStat stats, "to", NormalizeRecipients(mail.ToText), destinationKey, weight
    AddStat stats, "cc", NormalizeRecipients(mail.CCText), destinationKey, weight
    Dim token As Variant
    For Each token In SubjectTokens(mail.Subject): AddStat stats, "token", CStr(token), destinationKey, weight: Next
End Sub

Private Sub AddStat(ByVal stats As Object, ByVal feature As String, ByVal value As String, ByVal folderKey As String, ByVal amount As Double)
    Dim key As String
    If Len(value) = 0 Then Exit Sub
    key = feature & vbTab & value & vbTab & folderKey
    If stats.Exists(key) Then
        stats(key) = CDbl(stats(key)) + amount
        If CDbl(stats(key)) < 0 Then stats(key) = 0#
    ElseIf amount > 0 Then
        stats.Add key, amount
    End If
End Sub

Public Function RecencyWeight(ByVal received As Date, ByVal nowAt As Date) As Double
    Dim age As Long: age = DateDiff("d", received, nowAt)
    If age < 0 Then age = 0
    RecencyWeight = Exp(-CDbl(age) / 30#)
End Function

Public Function SupportShrink(ByVal support As Double) As Double
    SupportShrink = support / (support + 2#)
End Function

Public Function PredictMail(ByVal mail As clsMailRecord, ByVal stats As Object, ByVal folders As Object) As clsPrediction
    Dim raw As Object, support As Object, key As Variant, p() As String, featureValue As String
    Dim folderKey As String, contribution As Double, weights As Object
    Set raw = CreateObject("Scripting.Dictionary"): Set support = CreateObject("Scripting.Dictionary")
    Set weights = FeatureWeights()
    For Each key In stats.Keys
        p = Split(CStr(key), vbTab)
        If UBound(p) = 2 And folders.Exists(p(2)) Then
            featureValue = FeatureValue(mail, p(0))
            If (p(0) = "token" And TokenExists(mail.Subject, p(1))) Or (p(0) <> "token" And featureValue = p(1)) Then
                folderKey = p(2): contribution = CDbl(stats(key)) * CDbl(weights(p(0)))
                AddNumber raw, folderKey, contribution: AddNumber support, folderKey, CDbl(stats(key))
            End If
        End If
    Next
    Set PredictMail = RankCandidates(raw, support)
End Function

Private Function FeatureWeights() As Object
    Dim d As Object: Set d = CreateObject("Scripting.Dictionary")
    d("topic") = 5#: d("sender") = 3.5: d("to") = 3#: d("token") = 2#: d("cc") = 1#: d("prior") = 0.35
    Set FeatureWeights = d
End Function

Private Function FeatureValue(ByVal m As clsMailRecord, ByVal feature As String) As String
    Select Case feature
        Case "topic": FeatureValue = NormalizeSubject(m.ConversationTopic)
        Case "sender": FeatureValue = NormalizeAddress(m.SenderAddress)
        Case "to": FeatureValue = NormalizeRecipients(m.ToText)
        Case "cc": FeatureValue = NormalizeRecipients(m.CCText)
        Case "prior": FeatureValue = "*"
    End Select
End Function

Private Function TokenExists(ByVal subject As String, ByVal wanted As String) As Boolean
    Dim token As Variant
    For Each token In SubjectTokens(subject)
        If CStr(token) = wanted Then TokenExists = True: Exit Function
    Next
End Function

Private Sub AddNumber(ByVal d As Object, ByVal key As String, ByVal amount As Double)
    If d.Exists(key) Then d(key) = CDbl(d(key)) + amount Else d.Add key, amount
End Sub

Public Function RankCandidates(ByVal raw As Object, ByVal support As Object) As clsPrediction
    Dim result As New clsPrediction, key As Variant, score As Double, maximum As Double
    Dim bestKey As String, secondKey As String, best As Double, second As Double
    For Each key In raw.Keys
        If CDbl(raw(key)) > maximum Then maximum = CDbl(raw(key))
    Next
    If maximum <= 0 Then Set RankCandidates = result: Exit Function
    For Each key In raw.Keys
        'Relative evidence score: deliberately not presented as a probability.
        score = ((CDbl(raw(key)) + 0.25) / (maximum + 0.25)) * SupportShrink(CDbl(support(key)))
        If score > best Then
            second = best: secondKey = bestKey: best = score: bestKey = CStr(key)
        ElseIf score > second Then
            second = score: secondKey = CStr(key)
        End If
    Next
    If best >= MS_MIN_CONFIDENCE Then result.AddCandidate bestKey, best
    If second >= MS_MIN_CONFIDENCE Then result.AddCandidate secondKey, second
    Set RankCandidates = result
End Function

Public Function GroupPredictions(ByVal mails As Collection) As Object
    Dim groups As Object, m As clsMailRecord, key As String, bucket As Collection
    Set groups = CreateObject("Scripting.Dictionary")
    For Each m In mails
        key = m.Prediction.FirstKey: If Len(key) = 0 Then key = "__NO_CANDIDATE__"
        m.GroupKey = key
        If Not groups.Exists(key) Then Set bucket = New Collection: groups.Add key, bucket
        groups(key).Add m
    Next
    Set GroupPredictions = groups
End Function
