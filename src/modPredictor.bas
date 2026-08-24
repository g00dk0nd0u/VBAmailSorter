Attribute VB_Name = "modPredictor"
Option Explicit

Public Sub AddMailFeatures(ByVal stats As Object, ByVal mail As clsMailRecord, ByVal destinationKey As String, ByVal weight As Double)
    Dim value As Variant
    AddStat stats, "prior", "*", destinationKey, weight
    AddStat stats, "subject", NormalizeSubject(mail.Subject), destinationKey, weight
    AddStat stats, "topic", NormalizeSubject(mail.ConversationTopic), destinationKey, weight
    AddStat stats, "sender", NormalizeAddress(mail.SenderAddress), destinationKey, weight
    For Each value In RecipientTokens(mail.ToText)
        AddStat stats, "to", CStr(value), destinationKey, weight
    Next
    For Each value In RecipientTokens(mail.CCText)
        AddStat stats, "cc", CStr(value), destinationKey, weight
    Next
    AddStat stats, "tolist", NormalizeRecipients(mail.ToText), destinationKey, weight
    AddStat stats, "cclist", NormalizeRecipients(mail.CCText), destinationKey, weight
    For Each value In SubjectTokens(mail.Subject)
        AddStat stats, "token", CStr(value), destinationKey, weight
    Next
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

Public Function BuildFeatureIndex(ByVal stats As Object, ByVal folders As Object) As Object
    Dim index As Object, key As Variant, parts() As String
    Dim featureKey As String, destinations As Object
    Set index = CreateObject("Scripting.Dictionary")
    For Each key In stats.Keys
        parts = Split(CStr(key), vbTab)
        If UBound(parts) = 2 And folders.Exists(parts(2)) And IsKnownFeature(parts(0)) Then
            featureKey = parts(0) & vbTab & parts(1)
            If Not index.Exists(featureKey) Then
                Set destinations = CreateObject("Scripting.Dictionary")
                index.Add featureKey, destinations
            End If
            index(featureKey)(parts(2)) = CDbl(stats(key))
        End If
    Next
    Set BuildFeatureIndex = index
End Function

Private Function IsKnownFeature(ByVal feature As String) As Boolean
    Select Case feature
        Case "prior", "subject", "topic", "sender", "to", "cc", "tolist", "cclist", "token": IsKnownFeature = True
    End Select
End Function

Public Function MailFeatureKeys(ByVal mail As clsMailRecord) As Collection
    Dim result As New Collection, seen As Object, value As Variant
    Set seen = CreateObject("Scripting.Dictionary")
    AddFeatureKey result, seen, "prior", "*"
    AddFeatureKey result, seen, "subject", NormalizeSubject(mail.Subject)
    AddFeatureKey result, seen, "topic", NormalizeSubject(mail.ConversationTopic)
    AddFeatureKey result, seen, "sender", NormalizeAddress(mail.SenderAddress)
    For Each value In RecipientTokens(mail.ToText): AddFeatureKey result, seen, "to", CStr(value): Next
    For Each value In RecipientTokens(mail.CCText): AddFeatureKey result, seen, "cc", CStr(value): Next
    AddFeatureKey result, seen, "tolist", NormalizeRecipients(mail.ToText)
    AddFeatureKey result, seen, "cclist", NormalizeRecipients(mail.CCText)
    For Each value In SubjectTokens(mail.Subject): AddFeatureKey result, seen, "token", CStr(value): Next
    Set MailFeatureKeys = result
End Function

Private Sub AddFeatureKey(ByVal result As Collection, ByVal seen As Object, ByVal feature As String, ByVal value As String)
    Dim key As String
    If Len(value) = 0 Then Exit Sub
    key = feature & vbTab & value
    If Not seen.Exists(key) Then seen.Add key, True: result.Add key
End Sub

Public Function PredictMail(ByVal mail As clsMailRecord, ByVal index As Object) As clsPrediction
    Dim content As Object, people As Object, prior As Object, featureKey As Variant
    Dim destinations As Object, folderKey As Variant, feature As String, family As String
    Dim contribution As Double, tokenEvidence As Object, tokenMatches As Object
    Set content = CreateObject("Scripting.Dictionary")
    Set people = CreateObject("Scripting.Dictionary")
    Set prior = CreateObject("Scripting.Dictionary")
    Set tokenEvidence = CreateObject("Scripting.Dictionary")
    Set tokenMatches = CreateObject("Scripting.Dictionary")
    For Each featureKey In MailFeatureKeys(mail)
        If index.Exists(CStr(featureKey)) Then
            feature = Left$(CStr(featureKey), InStr(CStr(featureKey), vbTab) - 1)
            Set destinations = index(CStr(featureKey))
            For Each folderKey In destinations.Keys
                If feature = "token" Then
                    AddNumber tokenEvidence, CStr(folderKey), SupportShrink(CDbl(destinations(folderKey)))
                    AddNumber tokenMatches, CStr(folderKey), 1#
                Else
                    contribution = FeatureWeight(feature) * SupportShrink(CDbl(destinations(folderKey)))
                    family = FeatureFamily(feature)
                    If family = "content" Then AddNumber content, CStr(folderKey), contribution
                    If family = "people" Then AddNumber people, CStr(folderKey), contribution
                    If family = "prior" Then AddNumber prior, CStr(folderKey), contribution
                End If
            Next
        End If
    Next
    AddTokenEvidence content, tokenEvidence, tokenMatches
    Set PredictMail = RankEvidence(content, people, prior)
End Function

Private Sub AddTokenEvidence(ByVal content As Object, ByVal tokenEvidence As Object, ByVal tokenMatches As Object)
    Dim key As Variant
    For Each key In tokenEvidence.Keys
        AddNumber content, CStr(key), (CDbl(tokenEvidence(key)) / CDbl(tokenMatches(key))) * MS_TOKEN_WEIGHT
    Next
End Sub

Private Function FeatureFamily(ByVal feature As String) As String
    If feature = "subject" Then FeatureFamily = "content": Exit Function
    If feature = "topic" Then FeatureFamily = "content": Exit Function
    If feature = "token" Then FeatureFamily = "content": Exit Function
    If feature = "prior" Then FeatureFamily = "prior" Else FeatureFamily = "people"
End Function

Private Function FeatureWeight(ByVal feature As String) As Double
    Select Case feature
        Case "subject": FeatureWeight = MS_EXACT_WEIGHT
        Case "topic": FeatureWeight = MS_TOPIC_WEIGHT
        Case "token": FeatureWeight = MS_TOKEN_WEIGHT
        Case "sender": FeatureWeight = 1.2
        Case "to", "cc": FeatureWeight = 0.45
        Case "tolist", "cclist": FeatureWeight = 0.3
        Case "prior": FeatureWeight = MS_PRIOR_CAP
    End Select
End Function

Private Sub AddNumber(ByVal values As Object, ByVal key As String, ByVal amount As Double)
    If values.Exists(key) Then values(key) = CDbl(values(key)) + amount Else values.Add key, amount
End Sub

Public Function RankEvidence(ByVal content As Object, ByVal people As Object, ByVal prior As Object) As clsPrediction
    Dim result As New clsPrediction, key As Variant, score As Double, bestKey As String
    Dim c As Double, p As Double, r As Double
    result.DecisionReason = "no-content"
    For Each key In content.Keys
        c = BoundedValue(CDbl(content(key)), MS_CONTENT_CAP)
        p = DictionaryValue(people, CStr(key)): If p > MS_PEOPLE_CAP Then p = MS_PEOPLE_CAP
        r = DictionaryValue(prior, CStr(key)): If r > MS_PRIOR_CAP Then r = MS_PRIOR_CAP
        score = c + p + r
        If score > result.BestScore Then
            result.SecondScore = result.BestScore: result.BestScore = score: bestKey = CStr(key)
            result.ContentContribution = c: result.PeopleContribution = p: result.PriorContribution = r
        ElseIf score > result.SecondScore Then
            result.SecondScore = score
        End If
    Next
    If result.ContentContribution < MS_MIN_CONTENT Then Set RankEvidence = result: Exit Function
    If result.BestScore < MS_MIN_SCORE Then result.DecisionReason = "weak": Set RankEvidence = result: Exit Function
    If result.SecondScore > 0 Then
        If result.BestScore - result.SecondScore < MS_MIN_MARGIN Then result.DecisionReason = "ambiguous": Set RankEvidence = result: Exit Function
    End If
    result.DecisionReason = "candidate": result.AddCandidate bestKey, result.BestScore
    Set RankEvidence = result
End Function

Private Function DictionaryValue(ByVal values As Object, ByVal key As String) As Double
    If values.Exists(key) Then DictionaryValue = CDbl(values(key))
End Function

Private Function BoundedValue(ByVal value As Double, ByVal maximum As Double) As Double
    If value > maximum Then BoundedValue = maximum Else BoundedValue = value
End Function
