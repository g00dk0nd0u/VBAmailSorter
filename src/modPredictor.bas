Attribute VB_Name = "modPredictor"
Option Explicit

Public Sub AddMailFeatures(ByVal stats As Object, ByVal mail As clsMailRecord, ByVal destinationKey As String, ByVal weight As Double)
    Dim value As Variant
    AddStat stats, "prior", "*", destinationKey, weight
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
        Case "prior", "topic", "sender", "to", "cc", "tolist", "cclist", "token": IsKnownFeature = True
    End Select
End Function

Public Function MailFeatureKeys(ByVal mail As clsMailRecord) As Collection
    Dim result As New Collection, seen As Object, value As Variant
    Set seen = CreateObject("Scripting.Dictionary")
    AddFeatureKey result, seen, "prior", "*"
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
    Dim raw As Object, support As Object, featureKey As Variant
    Dim destinations As Object, folderKey As Variant, feature As String
    Dim contribution As Double, weights As Object
    Dim tokenTotals As Object, tokenMatches As Object, priorCounts As Object
    Set raw = CreateObject("Scripting.Dictionary"): Set support = CreateObject("Scripting.Dictionary")
    Set tokenTotals = CreateObject("Scripting.Dictionary"): Set tokenMatches = CreateObject("Scripting.Dictionary")
    Set priorCounts = CreateObject("Scripting.Dictionary"): Set weights = FeatureWeights()
    For Each featureKey In MailFeatureKeys(mail)
        If index.Exists(CStr(featureKey)) Then
            feature = Left$(CStr(featureKey), InStr(CStr(featureKey), vbTab) - 1)
            Set destinations = index(CStr(featureKey))
            For Each folderKey In destinations.Keys
                If feature = "prior" Then
                    priorCounts(CStr(folderKey)) = CDbl(destinations(folderKey))
                ElseIf feature = "token" Then
                    AddNumber tokenTotals, CStr(folderKey), CDbl(destinations(folderKey))
                    AddNumber tokenMatches, CStr(folderKey), 1#
                Else
                    contribution = CDbl(destinations(folderKey)) * CDbl(weights(feature))
                    AddNumber raw, CStr(folderKey), contribution
                    AddNumber support, CStr(folderKey), CDbl(destinations(folderKey))
                End If
            Next
        End If
    Next
    AddNormalizedTokenEvidence raw, support, tokenTotals, tokenMatches, CDbl(weights("token"))
    AddBoundedPriorBoost raw, priorCounts, CDbl(weights("prior"))
    Set PredictMail = RankCandidates(raw, support)
End Function

Private Sub AddNormalizedTokenEvidence(ByVal raw As Object, ByVal support As Object, ByVal totals As Object, ByVal matches As Object, ByVal tokenWeight As Double)
    Dim folderKey As Variant, normalizedSupport As Double
    For Each folderKey In totals.Keys
        normalizedSupport = CDbl(totals(folderKey)) / CDbl(matches(folderKey))
        AddNumber raw, CStr(folderKey), normalizedSupport * tokenWeight
        AddNumber support, CStr(folderKey), normalizedSupport
    Next
End Sub

Private Sub AddBoundedPriorBoost(ByVal raw As Object, ByVal priorCounts As Object, ByVal maximumBoost As Double)
    Dim folderKey As Variant, maximum As Double
    For Each folderKey In priorCounts.Keys
        If CDbl(priorCounts(folderKey)) > maximum Then maximum = CDbl(priorCounts(folderKey))
    Next
    If maximum <= 0 Then Exit Sub
    For Each folderKey In priorCounts.Keys
        AddNumber raw, CStr(folderKey), (CDbl(priorCounts(folderKey)) / maximum) * maximumBoost
    Next
End Sub

Private Function FeatureWeights() As Object
    Dim d As Object: Set d = CreateObject("Scripting.Dictionary")
    d("topic") = 5#: d("sender") = 3.5: d("to") = 3#: d("token") = 2#
    d("cc") = 1#: d("tolist") = 0.5: d("cclist") = 0.2: d("prior") = 0.35
    Set FeatureWeights = d
End Function

Private Sub AddNumber(ByVal values As Object, ByVal key As String, ByVal amount As Double)
    If values.Exists(key) Then values(key) = CDbl(values(key)) + amount Else values.Add key, amount
End Sub

Public Function RankCandidates(ByVal raw As Object, ByVal support As Object) As clsPrediction
    Dim result As New clsPrediction, key As Variant, score As Double, maximum As Double
    Dim bestKey As String, secondKey As String, best As Double, second As Double
    For Each key In raw.Keys
        If support.Exists(CStr(key)) Then
            If CDbl(support(key)) > 0 And CDbl(raw(key)) > maximum Then maximum = CDbl(raw(key))
        End If
    Next
    If maximum <= 0 Then Set RankCandidates = result: Exit Function
    For Each key In raw.Keys
        If support.Exists(CStr(key)) Then
            If CDbl(support(key)) > 0 Then
                score = ((CDbl(raw(key)) + 0.25) / (maximum + 0.25)) * SupportShrink(CDbl(support(key)))
                If score > best Then
                    second = best: secondKey = bestKey: best = score: bestKey = CStr(key)
                ElseIf score > second Then
                    second = score: secondKey = CStr(key)
                End If
            End If
        End If
    Next
    If best >= MS_MIN_CONFIDENCE Then result.AddCandidate bestKey, best
    If second >= MS_MIN_CONFIDENCE Then result.AddCandidate secondKey, second
    Set RankCandidates = result
End Function

Public Function GroupPredictions(ByVal mails As Collection) As Object
    Dim groups As Object, mail As clsMailRecord, key As String, bucket As Collection
    Set groups = CreateObject("Scripting.Dictionary")
    For Each mail In mails
        key = mail.Prediction.FirstKey: If Len(key) = 0 Then key = "__NO_CANDIDATE__"
        mail.GroupKey = key
        If Not groups.Exists(key) Then Set bucket = New Collection: groups.Add key, bucket
        AddMailByConfidence groups(key), mail
    Next
    Set GroupPredictions = groups
End Function

Private Sub AddMailByConfidence(ByVal bucket As Collection, ByVal mail As clsMailRecord)
    Dim position As Long, score As Double, existing As clsMailRecord
    score = FirstCandidateScore(mail)
    For position = 1 To bucket.Count
        Set existing = bucket(position)
        If score > FirstCandidateScore(existing) Then
            bucket.Add mail, , position
            Exit Sub
        End If
    Next
    bucket.Add mail
End Sub

Private Function FirstCandidateScore(ByVal mail As clsMailRecord) As Double
    If Not mail.Prediction Is Nothing Then
        If mail.Prediction.Count > 0 Then FirstCandidateScore = CDbl(mail.Prediction.Scores(1))
    End If
End Function

Public Function CountVisiblePredictionGroups(ByVal mails As Collection, ByVal visibleByEntryID As Object) As Long
    Dim groups As Object, mail As clsMailRecord
    Set groups = CreateObject("Scripting.Dictionary")
    For Each mail In mails
        If visibleByEntryID.Exists(mail.EntryID) Then
            If CBool(visibleByEntryID(mail.EntryID)) And Not groups.Exists(mail.GroupKey) Then groups.Add mail.GroupKey, True
        End If
    Next
    CountVisiblePredictionGroups = groups.Count
End Function
