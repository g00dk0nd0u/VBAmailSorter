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
    Dim contribution As Double, subjectEvidence As Object, topicEvidence As Object
    Dim tokenEvidence As Object, tokenMatches As Object
    Set content = CreateObject("Scripting.Dictionary")
    Set people = CreateObject("Scripting.Dictionary")
    Set prior = CreateObject("Scripting.Dictionary")
    Set subjectEvidence = CreateObject("Scripting.Dictionary")
    Set topicEvidence = CreateObject("Scripting.Dictionary")
    Set tokenEvidence = CreateObject("Scripting.Dictionary")
    Set tokenMatches = CreateObject("Scripting.Dictionary")
    For Each featureKey In MailFeatureKeys(mail)
        If index.Exists(CStr(featureKey)) Then
            feature = Left$(CStr(featureKey), InStr(CStr(featureKey), vbTab) - 1)
            Set destinations = index(CStr(featureKey))
            For Each folderKey In destinations.Keys
                If feature = "subject" Then
                    subjectEvidence(CStr(folderKey)) = FeatureWeight(feature) * SupportShrink(CDbl(destinations(folderKey)))
                ElseIf feature = "topic" Then
                    topicEvidence(CStr(folderKey)) = FeatureWeight(feature) * SupportShrink(CDbl(destinations(folderKey)))
                ElseIf feature = "token" Then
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
    AddPrimaryContentEvidence content, subjectEvidence, topicEvidence
    AddTokenEvidence content, tokenEvidence, tokenMatches
    Set PredictMail = RankEvidence(content, people, prior)
End Function

Private Sub AddPrimaryContentEvidence(ByVal content As Object, ByVal subjectEvidence As Object, ByVal topicEvidence As Object)
    Dim key As Variant, value As Double
    For Each key In subjectEvidence.Keys
        value = CDbl(subjectEvidence(key))
        If topicEvidence.Exists(CStr(key)) Then
            If CDbl(topicEvidence(key)) > value Then value = CDbl(topicEvidence(key))
        End If
        AddNumber content, CStr(key), value
    Next
    For Each key In topicEvidence.Keys
        If Not subjectEvidence.Exists(CStr(key)) Then AddNumber content, CStr(key), CDbl(topicEvidence(key))
    Next
End Sub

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
    Dim result As New clsPrediction, key As Variant, score As Double, bestKey As String, secondKey As String
    Dim tieBestKey As String, tieSecondKey As String, c As Double, bestContent As Double, secondContent As Double
    Dim bestTieScore As Double, secondTieScore As Double
    result.DecisionReason = "no-content"
    For Each key In content.Keys
        c = BoundedValue(CDbl(content(key)), MS_CONTENT_CAP)
        If c > bestContent Then
            secondContent = bestContent: secondKey = bestKey
            bestContent = c: bestKey = CStr(key)
        ElseIf c > secondContent Then
            secondContent = c: secondKey = CStr(key)
        End If
    Next
    SetPredictionEvidence result, bestKey, secondKey, content, people, prior
    If bestContent < MS_MIN_CONTENT Then Set RankEvidence = result: Exit Function
    If bestContent < MS_MIN_SCORE Then result.DecisionReason = "weak": Set RankEvidence = result: Exit Function

    If secondContent > 0 Then
        If bestContent - secondContent < MS_MIN_MARGIN Then
            tieBestKey = vbNullString: tieSecondKey = vbNullString
            For Each key In content.Keys
                c = BoundedValue(CDbl(content(key)), MS_CONTENT_CAP)
                If bestContent - c < MS_MIN_MARGIN Then
                    score = EvidenceTotal(c, people, prior, CStr(key))
                    If score > bestTieScore Then
                        secondTieScore = bestTieScore: tieSecondKey = tieBestKey
                        bestTieScore = score: tieBestKey = CStr(key)
                    ElseIf score > secondTieScore Then
                        secondTieScore = score: tieSecondKey = CStr(key)
                    End If
                End If
            Next
            If bestTieScore - secondTieScore < MS_MIN_MARGIN Then result.DecisionReason = "ambiguous": Set RankEvidence = result: Exit Function
            bestKey = tieBestKey: secondKey = tieSecondKey
        End If
    End If
    SetPredictionEvidence result, bestKey, secondKey, content, people, prior
    result.DecisionReason = "candidate": result.AddCandidate bestKey, result.BestScore
    Set RankEvidence = result
End Function

Private Function EvidenceTotal(ByVal contentValue As Double, ByVal people As Object, ByVal prior As Object, ByVal key As String) As Double
    Dim peopleValue As Double, priorValue As Double
    peopleValue = BoundedValue(DictionaryValue(people, key), MS_PEOPLE_CAP)
    priorValue = BoundedValue(DictionaryValue(prior, key), MS_PRIOR_CAP)
    EvidenceTotal = contentValue + peopleValue + priorValue
End Function

Private Sub SetPredictionEvidence(ByVal result As clsPrediction, ByVal bestKey As String, ByVal secondKey As String, ByVal content As Object, ByVal people As Object, ByVal prior As Object)
    result.ContentContribution = BoundedValue(DictionaryValue(content, bestKey), MS_CONTENT_CAP)
    result.PeopleContribution = BoundedValue(DictionaryValue(people, bestKey), MS_PEOPLE_CAP)
    result.PriorContribution = BoundedValue(DictionaryValue(prior, bestKey), MS_PRIOR_CAP)
    result.BestScore = result.ContentContribution + result.PeopleContribution + result.PriorContribution
    If Len(secondKey) > 0 Then result.SecondScore = EvidenceTotal(BoundedValue(DictionaryValue(content, secondKey), MS_CONTENT_CAP), people, prior, secondKey)
End Sub

Private Function DictionaryValue(ByVal values As Object, ByVal key As String) As Double
    If values.Exists(key) Then DictionaryValue = CDbl(values(key))
End Function

Private Function BoundedValue(ByVal value As Double, ByVal maximum As Double) As Double
    If value > maximum Then BoundedValue = maximum Else BoundedValue = value
End Function
