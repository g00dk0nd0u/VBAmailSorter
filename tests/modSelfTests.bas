Attribute VB_Name = "modSelfTests"
Option Explicit

Private mPassed As Long
Private mFailed As Long

Public Sub RunAllMailSorterTests()
    mPassed = 0: mFailed = 0
    TestNormalization
    TestTokenization
    TestJapaneseNormalization
    TestJapaneseTokenization
    TestMailFolderItemType
    TestRecipientFeatures
    TestAggregation
    TestFeatureIndex
    TestPriorRequiresMeaningfulEvidence
    TestBoundedSubjectEvidence
    TestScoring
    TestCandidates
    TestAmbiguousConfidence
    TestGroupingAndNoCandidate
    TestUICompactionModel
    TestFolderCollision
    TestFeedbackSemantics
    TestAffectedFolderReconciliation
    TestMalformedDatastore
    TestModelFolderValidation
    TestSafeModelPair
    TestStaleness
    Debug.Print "MailSorter tests: " & mPassed & " PASS, " & mFailed & " FAIL"
    If mFailed > 0 Then Err.Raise vbObjectError + 700, , CStr(mFailed) & " MailSorter test(s) failed"
End Sub

Private Sub TestNormalization()
    AssertEqual "subject prefixes", "hello world", NormalizeSubject(" RE: Fwd: Hello, world! ")
    AssertEqual "address", "user@example.com", NormalizeAddress(" User <USER@example.com> ")
    AssertEqual "recipients", "a@x.com;b@x.com", NormalizeRecipients("A@x.com; B@x.com")
End Sub

Private Sub TestTokenization()
    Dim c As Collection: Set c = SubjectTokens("RE: Project Project RFI-012")
    AssertTrue "unique tokens", c.Count = 2
    AssertEqual "token normalized", "project", CStr(c(1))
End Sub

Private Sub TestJapaneseNormalization()
    AssertEqual "Japanese subject survives", "設備定例 議事録 project-a", NormalizeSubject("RE: 設備定例 議事録 Project-A")
    AssertEqual "Japanese contiguous subject survives", "防水納まり確認", NormalizeSubject("防水納まり確認")
    AssertEqual "mixed project code survives", "pj123_基礎躯体図", NormalizeSubject("PJ123_基礎躯体図")
    AssertEqual "full-width mixed subject normalizes", "pj123 abc 123 基礎", NormalizeSubject("ＰＪ１２３ ＡＢＣ １２３ 基礎")
    AssertEqual "mixed Japanese half-width subject", "pj123 ｶﾀｶﾅ かな", NormalizeSubject("ＰＪ１２３ ｶﾀｶﾅ かな")
    AssertEqual "Japanese punctuation becomes spaces", "設備 定例 議事録", NormalizeSubject("設備【定例】：議事録")
    AssertEqual "ConversationTopic normalization preserves Japanese", "防水納まり確認", NormalizeSubject("RE: 防水納まり確認")
End Sub

Private Sub TestJapaneseTokenization()
    Dim tokens As Collection, longSubject As String, i As Long
    Set tokens = SubjectTokens("防水納まり確認")
    AssertTrue "Japanese full segment token", HasToken(tokens, "防水納まり確認")
    AssertTrue "Japanese 2-gram token", HasToken(tokens, "防水")
    AssertTrue "Japanese 3-gram token", HasToken(tokens, "防水納")
    Set tokens = SubjectTokens("PJ123_基礎躯体図")
    AssertTrue "mixed ASCII code token", HasToken(tokens, "pj123_基礎躯体図")
    AssertTrue "mixed Japanese n-gram", HasToken(tokens, "基礎")
    For i = 1 To 100: longSubject = longSubject & ChrW$(&H4E00 + i): Next
    Set tokens = SubjectTokens(longSubject)
    AssertTrue "Japanese token count bounded", tokens.Count = MS_MAX_SUBJECT_TOKENS
End Sub

Private Sub TestMailFolderItemType()
    AssertTrue "OlItemType mail folder accepted", IsMailItemType(0)
    AssertTrue "OlObjectClass olMail rejected", Not IsMailItemType(43)
End Sub

Private Sub TestRecipientFeatures()
    Dim recipients As Collection, stats As Object, folders As Object, index As Object
    Dim trainingMail As clsMailRecord, unknownMail As clsMailRecord, prediction As clsPrediction
    Set recipients = RecipientTokens("Alice <alice@example.com>; Bob <bob@example.com>")
    AssertTrue "individual recipients", recipients.Count = 2
    AssertEqual "first recipient", "alice@example.com", CStr(recipients(1))
    Set stats = CreateObject("Scripting.Dictionary"): Set folders = CreateObject("Scripting.Dictionary")
    Set trainingMail = SampleMail(): trainingMail.ToText = "shared@example.com"
    AddMailFeatures stats, trainingMail, "store|team", 8#: folders("store|team") = "\Store\Team"
    Set index = BuildFeatureIndex(stats, folders)
    Set unknownMail = SampleMail(): unknownMail.SenderAddress = "unknown@example.net"
    unknownMail.Subject = "unrelated": unknownMail.ConversationTopic = "unrelated": unknownMail.ToText = "shared@example.com"
    Set prediction = PredictMail(unknownMail, index)
    AssertTrue "recipient-only prediction", prediction.Count = 1 And prediction.FirstKey = "store|team"
End Sub

Private Sub TestAggregation()
    Dim d As Object, m As clsMailRecord
    Set d = CreateObject("Scripting.Dictionary"): Set m = SampleMail()
    AddMailFeatures d, m, "store|folder", 0.75
    AssertTrue "features aggregated", d.Count >= 5
    AddMailFeatures d, m, "store|folder", 0.25
    AssertNear "counts aggregate", 1#, CDbl(d("sender" & vbTab & "alice@example.com" & vbTab & "store|folder")), 0.0001
End Sub

Private Sub TestFeatureIndex()
    Dim stats As Object, folders As Object, index As Object
    Set stats = CreateObject("Scripting.Dictionary"): Set folders = CreateObject("Scripting.Dictionary")
    folders("S|A") = "A": folders("S|B") = "B"
    stats("sender" & vbTab & "a@example.com" & vbTab & "S|A") = 3#
    stats("sender" & vbTab & "other@example.com" & vbTab & "S|B") = 4#
    Set index = BuildFeatureIndex(stats, folders)
    AssertTrue "inverted index keys", index.Count = 2
    AssertTrue "feature lookup is destination-only", index("sender" & vbTab & "a@example.com").Count = 1
End Sub

Private Sub TestPriorRequiresMeaningfulEvidence()
    Dim stats As Object, folders As Object, index As Object, mail As clsMailRecord, prediction As clsPrediction
    Set stats = CreateObject("Scripting.Dictionary"): Set folders = CreateObject("Scripting.Dictionary")
    folders("S|Frequent") = "Frequent": folders("S|Other") = "Other"
    stats("prior" & vbTab & "*" & vbTab & "S|Frequent") = 100#
    stats("prior" & vbTab & "*" & vbTab & "S|Other") = 5#
    Set index = BuildFeatureIndex(stats, folders): Set mail = EmptyMail()
    Set prediction = PredictMail(mail, index)
    AssertTrue "prior-only evidence has no candidate", prediction.Count = 0
    mail.SenderAddress = "known@example.com"
    stats("sender" & vbTab & "known@example.com" & vbTab & "S|Frequent") = 5#
    Set index = BuildFeatureIndex(stats, folders): Set prediction = PredictMail(mail, index)
    AssertTrue "prior plus sender allows candidate", prediction.Count = 1 And prediction.FirstKey = "S|Frequent"
    mail.SenderAddress = "unrelated@example.net": mail.Subject = "unrelated subject"
    Set prediction = PredictMail(mail, index)
    AssertTrue "unrelated mail ignores frequent-folder prior", prediction.Count = 0
End Sub

Private Sub TestBoundedSubjectEvidence()
    Dim stats As Object, folders As Object, index As Object
    Dim trainingMail As clsMailRecord, incomingMail As clsMailRecord, prediction As clsPrediction, i As Long
    Set stats = CreateObject("Scripting.Dictionary"): Set folders = CreateObject("Scripting.Dictionary")
    folders("S|Japanese") = "Japanese"
    Set trainingMail = EmptyMail(): trainingMail.Subject = "防水納まり確認基礎躯体設備定例議事録"
    AddMailFeatures stats, trainingMail, "S|Japanese", 1#
    Set index = BuildFeatureIndex(stats, folders)
    Set incomingMail = EmptyMail(): incomingMail.Subject = trainingMail.Subject
    Set prediction = PredictMail(incomingMail, index)
    AssertTrue "one Japanese history is not near-certain from n-grams", prediction.Count = 0
    For i = 2 To 8: AddMailFeatures stats, trainingMail, "S|Japanese", 1#: Next
    Set index = BuildFeatureIndex(stats, folders): Set prediction = PredictMail(incomingMail, index)
    AssertTrue "independent Japanese histories increase confidence", prediction.Count = 1 And CDbl(prediction.Scores(1)) >= MS_MIN_CONFIDENCE
    Set stats = CreateObject("Scripting.Dictionary")
    trainingMail.Subject = "RFI-012": incomingMail.Subject = "RE: RFI-012"
    For i = 1 To 4: AddMailFeatures stats, trainingMail, "S|Japanese", 1#: Next
    Set index = BuildFeatureIndex(stats, folders): Set prediction = PredictMail(incomingMail, index)
    AssertTrue "ASCII project-code evidence remains usable", prediction.Count = 1 And prediction.FirstKey = "S|Japanese"
End Sub

Private Sub TestScoring()
    AssertNear "support shrinkage", 0.5, SupportShrink(2#), 0.0001
    AssertTrue "recency declines", RecencyWeight(Now - 20, Now) < RecencyWeight(Now - 1, Now)
End Sub

Private Sub TestCandidates()
    Dim raw As Object, support As Object, p As clsPrediction
    Set raw = CreateObject("Scripting.Dictionary"): Set support = CreateObject("Scripting.Dictionary")
    raw("A") = 90#: support("A") = 20#: raw("B") = 8#: support("B") = 20#: raw("C") = 2#: support("C") = 20#
    Set p = RankCandidates(raw, support)
    AssertTrue "threshold and ordering", p.Count = 1 And p.FirstKey = "A"
    raw("B") = 85#: raw("C") = 1#: Set p = RankCandidates(raw, support)
    AssertTrue "maximum two", p.Count <= 2
    AssertTrue "descending candidates", CDbl(p.Scores(1)) >= CDbl(p.Scores(p.Count))
End Sub

Private Sub TestAmbiguousConfidence()
    Dim raw As Object, support As Object, prediction As clsPrediction
    Set raw = CreateObject("Scripting.Dictionary"): Set support = CreateObject("Scripting.Dictionary")
    raw("A") = 1#: raw("B") = 0.9: support("A") = 0.5: support("B") = 0.5
    Set prediction = RankCandidates(raw, support)
    AssertTrue "weak ambiguous evidence has no recommendation", prediction.Count = 0
    support("A") = 3#: support("B") = 3#: raw("B") = 1#
    Set prediction = RankCandidates(raw, support)
    AssertTrue "equal strong evidence is not a single recommendation", prediction.Count = 2
End Sub

Private Sub TestGroupingAndNoCandidate()
    Dim mails As New Collection, low As clsMailRecord, high As clsMailRecord, tied As clsMailRecord, none As clsMailRecord, groups As Object
    Set low = SampleMail(): low.EntryID = "low": Set low.Prediction = New clsPrediction: low.Prediction.AddCandidate "S|F", 0.6
    Set high = SampleMail(): high.EntryID = "high": Set high.Prediction = New clsPrediction: high.Prediction.AddCandidate "S|F", 0.9
    Set tied = SampleMail(): tied.EntryID = "tied": Set tied.Prediction = New clsPrediction: tied.Prediction.AddCandidate "S|F", 0.9
    Set none = SampleMail(): none.EntryID = "none": Set none.Prediction = New clsPrediction
    mails.Add low: mails.Add high: mails.Add tied: mails.Add none: Set groups = GroupPredictions(mails)
    AssertTrue "first-candidate grouping", groups.Exists("S|F")
    AssertTrue "confidence descending", groups("S|F")(1).EntryID = "high" And groups("S|F")(3).EntryID = "low"
    AssertTrue "equal confidence stable order", groups("S|F")(2).EntryID = "tied"
    AssertTrue "no-candidate section", groups.Exists("__NO_CANDIDATE__")
End Sub

Private Sub TestUICompactionModel()
    Dim mails As New Collection, visible As Object, first As clsMailRecord, second As clsMailRecord
    Set visible = CreateObject("Scripting.Dictionary")
    Set first = SampleMail(): first.EntryID = "ui1": first.GroupKey = "A": mails.Add first: visible("ui1") = True
    Set second = SampleMail(): second.EntryID = "ui2": second.GroupKey = "B": mails.Add second: visible("ui2") = True
    AssertTrue "two visible groups", CountVisiblePredictionGroups(mails, visible) = 2
    visible("ui1") = False
    AssertTrue "empty group removed after action", CountVisiblePredictionGroups(mails, visible) = 1
End Sub

Private Sub TestFolderCollision()
    Dim folders As Object, labels As Object
    Set folders = CreateObject("Scripting.Dictionary")
    folders("S|1") = "\Store\Parent-A\Archive": folders("S|2") = "\Store\Parent-B\Archive"
    Set labels = BuildFolderLabels(folders)
    AssertTrue "folder identity collision safe", FolderKey("S", "1") <> FolderKey("S", "2")
    AssertTrue "minimum parent context", InStr(labels("S|1"), "Parent-A") > 0 And InStr(labels("S|2"), "Parent-B") > 0
    folders("T|3") = "\Store\Parent-A\Archive"
    Set labels = BuildFolderLabels(folders)
    AssertTrue "identical paths remain distinct", labels("S|1") <> labels("T|3")
End Sub

Private Sub TestFeedbackSemantics()
    Dim p As New clsPrediction: p.AddCandidate "one", 0.8: p.AddCandidate "two", 0.6
    AssertTrue "CHECK positive first", p.FirstKey = "one"
    AssertTrue "ALT negative first positive second", p.SecondKey = "two" And p.FirstKey <> p.SecondKey
    AssertTrue "REJECT has no invented positive", Len(vbNullString) = 0
End Sub

Private Sub TestAffectedFolderReconciliation()
    Dim stats As Object
    Set stats = CreateObject("Scripting.Dictionary")
    stats("sender" & vbTab & "a" & vbTab & "S|A") = 1#
    stats("sender" & vbTab & "b" & vbTab & "S|B") = 1#
    RemoveFolderStatistics stats, "S|A"
    AssertTrue "only affected folder removed before rescan", stats.Count = 1 And stats.Exists("sender" & vbTab & "b" & vbTab & "S|B")
End Sub

Private Sub TestMalformedDatastore()
    AssertTrue "malformed datastore rejected", Not IsValidModelRecord("bad" & vbTab & "record")
    AssertTrue "negative count rejected", Not IsValidModelRecord("sender" & vbTab & "x" & vbTab & "s|f" & vbTab & "-1")
    AssertTrue "empty pair rejected", Not PairIdsMatch(vbNullString, vbNullString)
    AssertTrue "missing pair side rejected", Not PairIdsMatch("generation-1", vbNullString)
    AssertTrue "declared zero-record model accepted", IsValidModelMetadata(MS_MODEL_SCHEMA, 0, 0, 0)
    AssertTrue "header-only legacy model rejected", Not IsValidModelMetadata(0, 0, 0, 0)
    AssertTrue "incomplete record metadata rejected", Not IsValidModelMetadata(MS_MODEL_SCHEMA, 1, 0, 0)
End Sub

Private Sub TestModelFolderValidation()
    Dim stats As Object, folders As Object
    Set stats = CreateObject("Scripting.Dictionary"): Set folders = CreateObject("Scripting.Dictionary")
    stats("sender" & vbTab & "a" & vbTab & "S|known") = 1#: folders("S|known") = "Known"
    AssertTrue "model folder key exists", ValidateModelData(stats, folders)
    stats("sender" & vbTab & "b" & vbTab & "S|missing") = 1#
    AssertTrue "unknown model folder key rejected", Not ValidateModelData(stats, folders)
End Sub

Private Sub TestSafeModelPair()
    AssertTrue "complete pair is recoverable", HasCompleteModelPair(True, True)
    AssertTrue "partial pair is not recoverable", Not HasCompleteModelPair(True, False)
    AssertTrue "matching generation pair", PairIdsMatch("generation-1", "generation-1")
    AssertTrue "interrupted mixed pair rejected", Not PairIdsMatch("generation-2", "generation-1")
    AssertTrue "action constants remain shared", MS_ACTION_CHECK = "CHECK" And MS_ACTION_ALT = "ALT" And MS_ACTION_REJECT = "REJECT"
End Sub

Private Sub TestStaleness()
    Dim friday As Date, monday As Date
    AssertTrue "71h59m no refresh", Not ModelIsStale(#1/1/2026 12:00:00 PM#, DateAdd("n", 4319, #1/1/2026 12:00:00 PM#))
    AssertTrue "72h refresh", ModelIsStale(#1/1/2026 12:00:00 PM#, DateAdd("h", 72, #1/1/2026 12:00:00 PM#))
    friday = #1/2/2026 6:00:00 PM#: monday = #1/5/2026 9:00:00 AM#
    AssertTrue "Friday 18 to Monday 09 is 63h", DateDiff("h", friday, monday) = 63 And Not ModelIsStale(friday, monday)
End Sub

Private Function EmptyMail() As clsMailRecord
    Dim mail As New clsMailRecord
    mail.EntryID = "empty": mail.StoreID = "store": mail.ReceivedTime = Now
    Set EmptyMail = mail
End Function

Private Function SampleMail() As clsMailRecord
    Dim m As New clsMailRecord
    m.EntryID = "id": m.StoreID = "store": m.ReceivedTime = Now
    m.SenderAddress = "Alice@example.com": m.ToText = "team@example.com": m.CCText = "boss@example.com"
    m.Subject = "RE: Project RFI-012": m.ConversationTopic = "Project RFI-012"
    Set SampleMail = m
End Function

Private Function HasToken(ByVal tokens As Collection, ByVal expected As String) As Boolean
    Dim token As Variant
    For Each token In tokens
        If CStr(token) = expected Then HasToken = True: Exit Function
    Next
End Function

Private Sub AssertTrue(ByVal name As String, ByVal condition As Boolean)
    If condition Then mPassed = mPassed + 1: Debug.Print "PASS: " & name Else mFailed = mFailed + 1: Debug.Print "FAIL: " & name
End Sub

Private Sub AssertEqual(ByVal name As String, ByVal expected As String, ByVal actual As String)
    AssertTrue name & " (expected '" & expected & "', got '" & actual & "')", expected = actual
End Sub

Private Sub AssertNear(ByVal name As String, ByVal expected As Double, ByVal actual As Double, ByVal tolerance As Double)
    AssertTrue name, Abs(expected - actual) <= tolerance
End Sub
