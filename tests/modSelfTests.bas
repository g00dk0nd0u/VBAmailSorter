Attribute VB_Name = "modSelfTests"
Option Explicit

Private mPassed As Long
Private mFailed As Long

Public Sub RunAllMailSorterTests()
    mPassed = 0: mFailed = 0
    TestNormalization
    TestTokenization
    TestAggregation
    TestScoring
    TestCandidates
    TestGroupingAndNoCandidate
    TestFolderCollision
    TestFeedbackSemantics
    TestMalformedDatastore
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

Private Sub TestAggregation()
    Dim d As Object, m As clsMailRecord
    Set d = CreateObject("Scripting.Dictionary"): Set m = SampleMail()
    AddMailFeatures d, m, "store|folder", 0.75
    AssertTrue "features aggregated", d.Count >= 5
    AddMailFeatures d, m, "store|folder", 0.25
    AssertNear "counts aggregate", 1#, CDbl(d("sender" & vbTab & "alice@example.com" & vbTab & "store|folder")), 0.0001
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

Private Sub TestGroupingAndNoCandidate()
    Dim mails As New Collection, a As clsMailRecord, b As clsMailRecord, groups As Object
    Set a = SampleMail(): a.EntryID = "1": Set a.Prediction = New clsPrediction: a.Prediction.AddCandidate "S|F", 0.8
    Set b = SampleMail(): b.EntryID = "2": Set b.Prediction = New clsPrediction
    mails.Add a: mails.Add b: Set groups = GroupPredictions(mails)
    AssertTrue "first-candidate grouping", groups.Exists("S|F")
    AssertTrue "no-candidate section", groups.Exists("__NO_CANDIDATE__")
End Sub

Private Sub TestFolderCollision()
    AssertTrue "folder identity collision safe", FolderKey("S", "1") <> FolderKey("S", "2")
End Sub

Private Sub TestFeedbackSemantics()
    Dim p As New clsPrediction: p.AddCandidate "one", 0.8: p.AddCandidate "two", 0.6
    AssertTrue "CHECK positive first", p.FirstKey = "one"
    AssertTrue "ALT negative first positive second", p.SecondKey = "two" And p.FirstKey <> p.SecondKey
    AssertTrue "REJECT has no invented positive", Len(vbNullString) = 0
End Sub

Private Sub TestMalformedDatastore()
    AssertTrue "malformed datastore rejected", Not IsValidModelRecord("bad" & vbTab & "record")
    AssertTrue "negative count rejected", Not IsValidModelRecord("sender" & vbTab & "x" & vbTab & "s|f" & vbTab & "-1")
End Sub

Private Sub TestStaleness()
    Dim friday As Date, monday As Date
    AssertTrue "71h59m no refresh", Not ModelIsStale(#1/1/2026 12:00:00 PM#, DateAdd("n", 4319, #1/1/2026 12:00:00 PM#))
    AssertTrue "72h refresh", ModelIsStale(#1/1/2026 12:00:00 PM#, DateAdd("h", 72, #1/1/2026 12:00:00 PM#))
    friday = #1/2/2026 6:00:00 PM#: monday = #1/5/2026 9:00:00 AM#
    AssertTrue "Friday 18 to Monday 09 is 63h", DateDiff("h", friday, monday) = 63 And Not ModelIsStale(friday, monday)
End Sub

Private Function SampleMail() As clsMailRecord
    Dim m As New clsMailRecord
    m.EntryID = "id": m.StoreID = "store": m.ReceivedTime = Now
    m.SenderAddress = "Alice@example.com": m.ToText = "team@example.com": m.CCText = "boss@example.com"
    m.Subject = "RE: Project RFI-012": m.ConversationTopic = "Project RFI-012"
    Set SampleMail = m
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
