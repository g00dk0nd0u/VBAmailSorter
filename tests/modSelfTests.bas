Attribute VB_Name = "modSelfTests"
Option Explicit
Option Private Module

Private mPassed As Long
Private mFailed As Long

Public Sub RunAllMailSorterTests()
    mPassed = 0: mFailed = 0
    TestNormalization
    TestTokenization
    TestJapaneseNormalization
    TestJapaneseTokenization
    TestMailFolderItemType
    TestSortableMessages
    TestTrainableFolderIdentity
    TestRecipientFeatures
    TestAggregation
    TestFeatureIndex
    TestPriorRequiresMeaningfulEvidence
    TestBoundedSubjectEvidence
    TestScoring
    TestCandidates
    TestAmbiguousConfidence
    TestPredictorV2Regressions
    TestModelBinding
    TestFinalizeDecisions
    TestReviewStateValidation
    TestLightweightLearningDecisions
    TestFinalizeRecoveryPolicy
    TestFolderCollision
    TestAffectedFolderReconciliation
    TestManualCorrectionLearning
    TestMalformedDatastore
    TestSafeModelPair
    TestStaleness
    TestThreeStageReview
    TestCorrectionReplacementRegressions
    TestCorrectionJournalRetry
    TestCorrectionJournalSourceIsolation
    TestCorrectionJournalUnknownRecords
    Debug.Print "MailSorter tests: " & mPassed & " PASS, " & mFailed & " FAIL"
    If mFailed > 0 Then Err.Raise vbObjectError + 700, , CStr(mFailed) & " MailSorter test(s) failed"
End Sub

Private Sub TestSortableMessages()
    Dim labels As Object
    AssertTrue "standard note is sortable", IsSortableMessageClass("IPM.Note")
    AssertTrue "custom note is sortable", IsSortableMessageClass("IPM.Note.custom")
    AssertTrue "meeting request is sortable", IsSortableMessageClass("IPM.Schedule.Meeting.Request")
    AssertTrue "meeting cancellation is sortable", IsSortableMessageClass("IPM.Schedule.Meeting.Canceled")
    AssertTrue "positive meeting response is sortable", IsSortableMessageClass("IPM.Schedule.Meeting.Resp.Pos")
    AssertTrue "negative meeting response is sortable", IsSortableMessageClass("IPM.Schedule.Meeting.Resp.Neg")
    AssertTrue "tentative meeting response is sortable", IsSortableMessageClass("IPM.Schedule.Meeting.Resp.Tent")
    AssertTrue "meeting forward notification is sortable", IsSortableMessageClass("IPM.Schedule.Meeting.Forward.Notification")
    AssertTrue "calendar appointment is not sortable", Not IsSortableMessageClass("IPM.Appointment")
    AssertTrue "unrelated message class is not sortable", Not IsSortableMessageClass("IPM.Contact")

    AssertTrue "MailItem object class is sortable", IsSortableObjectClass(43)
    AssertTrue "MeetingRequestItem object class is sortable", IsSortableObjectClass(53)
    AssertTrue "MeetingCancellationItem object class is sortable", IsSortableObjectClass(54)
    AssertTrue "negative MeetingResponseItem object class is sortable", IsSortableObjectClass(55)
    AssertTrue "positive MeetingResponseItem object class is sortable", IsSortableObjectClass(56)
    AssertTrue "tentative MeetingResponseItem object class is sortable", IsSortableObjectClass(57)
    AssertTrue "MeetingForwardNotification object class is sortable", IsSortableObjectClass(181)
    AssertTrue "AppointmentItem object class is not sortable", Not IsSortableObjectClass(26)
    AssertTrue "meeting without predicted key remains ordinary training", TrainingExampleWeight(1#, "meeting-batch", vbNullString, "S|Meetings") = 1#
    Set labels = CreateObject("Scripting.Dictionary")
    AssertEqual "meeting no candidate uses normal review workflow", MS_NO_CANDIDATE, PredictionLabel(vbNullString, labels)
    AssertTrue "old mail-only model version is rejected", Not ModelMetadataMatches(#1/1/2026#, "Store-A", "Inbox-A", "2", "Store-A", "Inbox-A", #1/2/2026#)
End Sub

Private Sub TestManualCorrectionLearning()
    Dim stats As Object, mail As clsMailRecord, signature As String
    signature = CorrectionSignature("batch-1", "S|B", "S|A")
    AssertNear "metadata absent has normal weight", 1#, TrainingExampleWeight(1#, vbNullString, vbNullString, "S|A"), 0.0001
    AssertNear "matching prediction has normal weight", 1#, TrainingExampleWeight(1#, "batch-1", "S|A", "S|A"), 0.0001
    AssertTrue "new mismatch is eligible for reconciliation", IsUnlearnedManualCorrection("batch-1", "S|B", "S|A", vbNullString)
    AssertNear "unacknowledged correction stays ordinary", 1#, TrainingExampleWeight(1#, "batch-1", "S|B", "S|A"), 0.0001
    AssertNear "acknowledged correction has stronger weight", 5#, TrainingExampleWeight(1#, "batch-1", "S|B", "S|A", signature), 0.0001
    AssertTrue "identical acknowledged correction is deduplicated", Not IsUnlearnedManualCorrection("batch-1", "S|B", "S|A", signature)
    AssertTrue "later move creates a new correction state", IsUnlearnedManualCorrection("batch-1", "S|B", "S|C", signature)
    AssertNear "no candidate stays ordinary", 1#, TrainingExampleWeight(1#, "batch-1", vbNullString, "S|A"), 0.0001
    AssertNear "predicted key without batch has normal weight", 1#, TrainingExampleWeight(1#, vbNullString, "S|B", "S|A"), 0.0001
    AssertNear "manual correction scales recency", 2.5, TrainingExampleWeight(0.5, "batch-1", "S|B", "S|A", signature), 0.0001
    AssertNear "unread optional metadata has normal weight", 1#, TrainingExampleWeight(1#, vbNullString, vbNullString, "S|A"), 0.0001

    Set stats = CreateObject("Scripting.Dictionary"): Set mail = SampleMail()
    AddMailFeatures stats, mail, "S|A", TrainingExampleWeight(1#, "batch-1", "S|B", "S|A", signature)
    AssertTrue "manual correction creates no negative statistics", Not StatsContainFolder(stats, "S|B")
    AssertNear "broad and lightweight scans share weight rule", 2.5, TrainingExampleWeight(0.5, "batch-1", "S|B", "S|A", signature), 0.0001
End Sub

Private Function StatsContainFolder(ByVal stats As Object, ByVal folderKeyValue As String) As Boolean
    Dim key As Variant
    For Each key In stats.Keys
        If Right$(CStr(key), Len(folderKeyValue) + 1) = vbTab & folderKeyValue Then StatsContainFolder = True: Exit Function
    Next
End Function

Private Sub TestFinalizeRecoveryPolicy()
    Dim affected As Object, batchID As String, storeID As String, sourceEntryID As String
    Dim validState As String, readSucceeded As Boolean
    Set affected = CreateObject("Scripting.Dictionary")
    validState = "#schema" & vbTab & "1" & vbCrLf & "#batch" & vbTab & "batch-1" & vbCrLf & _
        "#store" & vbTab & "store-1" & vbCrLf & "#source" & vbTab & "source-1" & vbCrLf

    AssertTrue "unresolved prevalidation keeps review state", ShouldKeepFinalizeReviewState(False, False)
    AssertTrue "fatal before first move keeps review state", ShouldKeepFinalizeReviewState(False, False)
    AssertTrue "fatal before first move needs no reconciliation", Not ShouldReconcilePartialDestinations(False, affected)

    AddAffectedDestination affected, "S|A"
    AddAffectedDestination affected, "S|B"
    AssertTrue "two moves remain authoritative after fatal failure", MoveRemainsProcessed(True, False)
    AssertTrue "partial fatal keeps review state", ShouldKeepFinalizeReviewState(False, False)
    AssertTrue "partial fatal reconciles successful destinations", ShouldReconcilePartialDestinations(False, affected)
    AssertTrue "partial destinations reconcile without retry state", ShouldReconcilePartialDestinations(False, affected) And Not ShouldAdvertiseFinalizeRetry(False, False)
    AddAffectedDestination affected, "S|A"
    AssertTrue "duplicate successful destination reconciles once", affected.Count = 2

    readSucceeded = ParseReviewState(validState, batchID, storeID, sourceEntryID)
    AssertTrue "matching valid review state advertises retry", ShouldAdvertiseFinalizeRetry(False, ReviewStateMatchesExpected(readSucceeded, batchID, storeID, sourceEntryID, "batch-1", "store-1", "source-1"))
    AssertTrue "missing review state does not advertise retry", Not ShouldAdvertiseFinalizeRetry(False, ReviewStateMatchesExpected(False, vbNullString, vbNullString, vbNullString, "batch-1", "store-1", "source-1"))
    readSucceeded = ParseReviewState("malformed", batchID, storeID, sourceEntryID)
    AssertTrue "malformed review state does not advertise retry", Not ShouldAdvertiseFinalizeRetry(False, ReviewStateMatchesExpected(readSucceeded, batchID, storeID, sourceEntryID, "batch-1", "store-1", "source-1"))
    readSucceeded = ParseReviewState(validState, batchID, storeID, sourceEntryID)
    AssertTrue "different batch does not advertise retry", Not ShouldAdvertiseFinalizeRetry(False, ReviewStateMatchesExpected(readSucceeded, batchID, storeID, sourceEntryID, "batch-2", "store-1", "source-1"))
    AssertTrue "different source does not advertise retry", Not ShouldAdvertiseFinalizeRetry(False, ReviewStateMatchesExpected(readSucceeded, batchID, storeID, sourceEntryID, "batch-1", "store-1", "source-2"))

    AssertTrue "feedback failure permits completed Finalize", ShouldClearFinalizeReviewState(True)
    AssertTrue "feedback failure requires warning", FinalizeWarningRequired(True, 1)
    AssertTrue "reconciliation failure does not undo moves", MoveRemainsProcessed(True, False)
    AssertTrue "reconciliation failure permits state clear", ShouldClearFinalizeReviewState(True)
    AssertTrue "reconciliation failure requires warning", FinalizeWarningRequired(True, 1)
    AssertTrue "warning-only failure needs no retry", Not ShouldKeepFinalizeReviewState(True, True)
    AssertTrue "clear-state failure is not partial retry policy", Not ShouldKeepFinalizeReviewState(True, False)
    AssertTrue "missing state after cleanup is not claimed active", Not ShouldKeepFinalizeReviewState(True, True)
    AssertTrue "successful Finalize clears review state", ShouldClearFinalizeReviewState(True)
    AssertTrue "successful Finalize needs no warning", Not FinalizeWarningRequired(True, 0)

End Sub

Private Sub TestTrainableFolderIdentity()
    Dim excluded As Object
    Set excluded = CreateObject("Scripting.Dictionary")
    excluded(FolderKey("Store-A", "Deleted")) = True
    excluded(FolderKey("Store-A", "Drafts")) = True
    excluded(FolderKey("Store-A", "Junk")) = True
    excluded(FolderKey("Store-A", "Outbox")) = True
    excluded(FolderKey("Store-A", "Sent")) = True

    AssertTrue "training excludes source folder", Not IsTrainableFolderIdentity(FolderKey("Store-A", "Source"), FolderKey("Store-A", "Source"), True, excluded)
    AssertTrue "training excludes same-store Sent Items", Not IsTrainableFolderIdentity(FolderKey("Store-A", "Sent"), FolderKey("Store-A", "Source"), True, excluded)
    AssertTrue "training excludes Deleted Items", Not IsTrainableFolderIdentity(FolderKey("Store-A", "Deleted"), FolderKey("Store-A", "Source"), True, excluded)
    AssertTrue "training excludes Drafts", Not IsTrainableFolderIdentity(FolderKey("Store-A", "Drafts"), FolderKey("Store-A", "Source"), True, excluded)
    AssertTrue "training excludes Junk", Not IsTrainableFolderIdentity(FolderKey("Store-A", "Junk"), FolderKey("Store-A", "Source"), True, excluded)
    AssertTrue "training excludes Outbox", Not IsTrainableFolderIdentity(FolderKey("Store-A", "Outbox"), FolderKey("Store-A", "Source"), True, excluded)
    AssertTrue "training includes ordinary same-store mail folder", IsTrainableFolderIdentity(FolderKey("Store-A", "Projects"), FolderKey("Store-A", "Source"), True, excluded)
    AssertTrue "training excludes non-mail folder", Not IsTrainableFolderIdentity(FolderKey("Store-A", "Calendar"), FolderKey("Store-A", "Source"), False, excluded)
    AssertTrue "same EntryID in another Store remains distinct", IsTrainableFolderIdentity(FolderKey("Store-B", "Sent"), FolderKey("Store-A", "Source"), True, excluded)
    Set excluded = CreateObject("Scripting.Dictionary")
    AssertTrue "missing optional default folder does not reject ordinary folder", IsTrainableFolderIdentity(FolderKey("Store-A", "Archive"), FolderKey("Store-A", "Source"), True, excluded)
End Sub

Private Sub TestReviewStateValidation()
    Dim batchID As String, storeID As String, sourceEntryID As String, validState As String
    validState = "#schema" & vbTab & "1" & vbCrLf & "#batch" & vbTab & "batch-1" & vbCrLf & _
        "#store" & vbTab & "store-1" & vbCrLf & "#source" & vbTab & "source-1" & vbCrLf
    AssertTrue "valid review state parses", ParseReviewState(validState, batchID, storeID, sourceEntryID)
    AssertTrue "valid review fields returned", batchID = "batch-1" And storeID = "store-1" And sourceEntryID = "source-1"
    AssertTrue "empty batch rejected", Not ParseReviewState(Replace(validState, "#batch" & vbTab & "batch-1", "#batch" & vbTab), batchID, storeID, sourceEntryID)
    AssertTrue "empty store rejected", Not ParseReviewState(Replace(validState, "#store" & vbTab & "store-1", "#store" & vbTab), batchID, storeID, sourceEntryID)
    AssertTrue "empty source rejected", Not ParseReviewState(Replace(validState, "#source" & vbTab & "source-1", "#source" & vbTab), batchID, storeID, sourceEntryID)
    AssertTrue "unsupported review schema rejected", Not ParseReviewState(Replace(validState, "#schema" & vbTab & "1", "#schema" & vbTab & "2"), batchID, storeID, sourceEntryID)
    AssertTrue "duplicate review field rejected", Not ParseReviewState(validState & "#batch" & vbTab & "again" & vbCrLf, batchID, storeID, sourceEntryID)
    AssertTrue "partial review state rejected", Not ParseReviewState("#schema" & vbTab & "1" & vbCrLf & "#batch" & vbTab & "batch-1", batchID, storeID, sourceEntryID)
    AssertTrue "malformed review TSV rejected", Not ParseReviewState(Replace(validState, "#store" & vbTab & "store-1", "#store" & vbTab & "store-1" & vbTab & "extra"), batchID, storeID, sourceEntryID)
    AssertTrue "garbage review line rejected", Not ParseReviewState(validState & "garbage" & vbCrLf, batchID, storeID, sourceEntryID)
    AssertTrue "review tmp alone is inactive", Not ReviewStateIsActive(False, validState)
    AssertTrue "failed review write leaves Finalize unavailable", Not ReviewStateIsActive(False, vbNullString)
    AssertTrue "both review files absent is cleared", ReviewStateIsCleared(False, False)
    AssertTrue "stale review tmp is not cleared", Not ReviewStateIsCleared(False, True)
End Sub

Private Sub TestLightweightLearningDecisions()
    Dim affected As Object
    Set affected = CreateObject("Scripting.Dictionary")
    AssertTrue "no moves need no reconciliation", Not LightweightReconciliationRequired(affected)
    AddAffectedDestination affected, "S|A"
    AssertTrue "successful destination needs reconciliation", LightweightReconciliationRequired(affected)
    AddAffectedDestination affected, "S|A"
    AddAffectedDestination affected, "S|B"
    AssertTrue "duplicate destinations collapse", affected.Count = 2
    AssertTrue "learning failure does not undo successful move", MoveRemainsProcessed(True, False)
    AssertTrue "failed move is not processed", Not MoveRemainsProcessed(False, True)
    AssertTrue "lightweight save preserves refresh time", Not LightweightSaveUpdatesRefreshTime()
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
    Dim equipmentRegular As String, minutes As String, waterproof As String, foundationFrame As String
    equipmentRegular = UnicodeChars(&H8A2D&, &H5099&, &H5B9A&, &H4F8B&)
    minutes = UnicodeChars(&H8B70&, &H4E8B&, &H9332&)
    waterproof = UnicodeChars(&H9632&, &H6C34&, &H7D0D&, &H307E&, &H308A&, &H78BA&, &H8A8D&)
    foundationFrame = UnicodeChars(&H57FA&, &H790E&, &H8EAF&, &H4F53&, &H56F3&)

    AssertEqual "Japanese subject survives", equipmentRegular & " " & minutes & " project-a", NormalizeSubject("RE: " & equipmentRegular & " " & minutes & " Project-A")
    AssertEqual "Japanese contiguous subject survives", waterproof, NormalizeSubject(waterproof)
    AssertEqual "mixed project code survives", "pj123_" & foundationFrame, NormalizeSubject("PJ123_" & foundationFrame)
    AssertEqual "Japanese punctuation becomes spaces", UnicodeChars(&H8A2D&, &H5099&) & " " & UnicodeChars(&H5B9A&, &H4F8B&) & " " & minutes, _
        NormalizeSubject(UnicodeChars(&H8A2D&, &H5099&, &H3010&, &H5B9A&, &H4F8B&, &H3011&, &HFF1A&) & minutes)
    AssertEqual "ConversationTopic normalization preserves Japanese", waterproof, NormalizeSubject("RE: " & waterproof)
    AssertEqual "full-width project code", "pj123", NormalizeSubject(UnicodeChars(&HFF30&, &HFF2A&, &HFF11&, &HFF12&, &HFF13&))
    AssertEqual "full-width letters", "abc", NormalizeSubject(UnicodeChars(&HFF21&, &HFF22&, &HFF23&))
    AssertEqual "full-width digits", "123", NormalizeSubject(UnicodeChars(&HFF11&, &HFF12&, &HFF13&))
End Sub

Private Sub TestJapaneseTokenization()
    Dim tokens As Collection, longSubject As String, i As Long
    Dim waterproof As String, foundationFrame As String
    waterproof = UnicodeChars(&H9632&, &H6C34&, &H7D0D&, &H307E&, &H308A&, &H78BA&, &H8A8D&)
    foundationFrame = UnicodeChars(&H57FA&, &H790E&, &H8EAF&, &H4F53&, &H56F3&)

    Set tokens = SubjectTokens(waterproof)
    AssertTrue "Japanese full segment token", HasToken(tokens, waterproof)
    AssertTrue "Japanese 2-gram token", HasToken(tokens, UnicodeChars(&H9632&, &H6C34&))
    AssertTrue "Japanese 3-gram token", HasToken(tokens, UnicodeChars(&H9632&, &H6C34&, &H7D0D&))
    Set tokens = SubjectTokens("PJ123_" & foundationFrame)
    AssertTrue "mixed ASCII code token", HasToken(tokens, "pj123_" & foundationFrame)
    AssertTrue "mixed Japanese n-gram", HasToken(tokens, UnicodeChars(&H57FA&, &H790E&))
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
    AssertTrue "recipient-only prediction rejected", prediction.Count = 0 And prediction.DecisionReason = "no-content"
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
    AssertTrue "prior plus sender still needs content", prediction.Count = 0
    mail.SenderAddress = "unrelated@example.net": mail.Subject = "unrelated subject"
    Set prediction = PredictMail(mail, index)
    AssertTrue "unrelated mail ignores frequent-folder prior", prediction.Count = 0
End Sub

Private Sub TestBoundedSubjectEvidence()
    Dim stats As Object, folders As Object, index As Object
    Dim trainingMail As clsMailRecord, incomingMail As clsMailRecord, prediction As clsPrediction, i As Long
    Set stats = CreateObject("Scripting.Dictionary"): Set folders = CreateObject("Scripting.Dictionary")
    folders("S|Japanese") = "Japanese"
    Set trainingMail = EmptyMail()
    trainingMail.Subject = UnicodeChars(&H9632&, &H6C34&, &H7D0D&, &H307E&, &H308A&, &H78BA&, &H8A8D&, _
        &H57FA&, &H790E&, &H8EAF&, &H4F53&, &H8A2D&, &H5099&, &H5B9A&, &H4F8B&, &H8B70&, &H4E8B&, &H9332&)
    AddMailFeatures stats, trainingMail, "S|Japanese", 1#
    Set index = BuildFeatureIndex(stats, folders)
    Set incomingMail = EmptyMail(): incomingMail.Subject = trainingMail.Subject
    Set prediction = PredictMail(incomingMail, index)
    AssertTrue "one Japanese history is not near-certain from n-grams", prediction.Count = 0
    For i = 2 To 8: AddMailFeatures stats, trainingMail, "S|Japanese", 1#: Next
    Set index = BuildFeatureIndex(stats, folders): Set prediction = PredictMail(incomingMail, index)
    AssertTrue "independent Japanese histories increase confidence", prediction.Count = 1 And CDbl(prediction.Scores(1)) >= MS_MIN_SCORE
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
    Dim content As Object, people As Object, prior As Object, p As clsPrediction
    Set content = CreateObject("Scripting.Dictionary"): Set people = CreateObject("Scripting.Dictionary"): Set prior = CreateObject("Scripting.Dictionary")
    content("A") = 8#: content("B") = 3#: content("C") = 2#
    Set p = RankEvidence(content, people, prior)
    AssertTrue "threshold and ordering", p.Count = 1 And p.FirstKey = "A"
    content("B") = 6#: content("C") = 1#: Set p = RankEvidence(content, people, prior)
    AssertTrue "one candidate only", p.Count = 1 And p.FirstKey = "A"
End Sub

Private Sub TestAmbiguousConfidence()
    Dim content As Object, people As Object, prior As Object, prediction As clsPrediction
    Set content = CreateObject("Scripting.Dictionary"): Set people = CreateObject("Scripting.Dictionary"): Set prior = CreateObject("Scripting.Dictionary")
    content("A") = 2#: content("B") = 1.9
    Set prediction = RankEvidence(content, people, prior)
    AssertTrue "weak ambiguous evidence has no recommendation", prediction.Count = 0
    content("A") = 6#: content("B") = 5.5
    Set prediction = RankEvidence(content, people, prior)
    AssertTrue "equal strong evidence is ambiguous", prediction.Count = 0 And prediction.DecisionReason = "ambiguous"
End Sub

Private Sub TestPredictorV2Regressions()
    Dim content As Object, people As Object, prior As Object, prediction As clsPrediction
    Dim stats As Object, folders As Object, index As Object, training As clsMailRecord, incoming As clsMailRecord, i As Long
    Set content = CreateObject("Scripting.Dictionary"): Set people = CreateObject("Scripting.Dictionary"): Set prior = CreateObject("Scripting.Dictionary")
    content("A") = 7#: content("B") = 5.5: people("A") = 0.2
    For i = 1 To 4
        people("B") = 10# ^ i
        Set prediction = RankEvidence(content, people, prior)
        AssertTrue "stronger content survives growing people history", prediction.Count = 1 And prediction.FirstKey = "A"
    Next
    AssertTrue "people family is capped", prediction.PeopleContribution <= MS_PEOPLE_CAP

    Set content = CreateObject("Scripting.Dictionary"): Set people = CreateObject("Scripting.Dictionary"): Set prior = CreateObject("Scripting.Dictionary")
    content("A") = MS_MIN_CONTENT
    Set prediction = RankEvidence(content, people, prior)
    AssertTrue "weak first place rejected", prediction.Count = 0 And prediction.DecisionReason = "weak"
    Set content = CreateObject("Scripting.Dictionary"): Set people = CreateObject("Scripting.Dictionary"): Set prior = CreateObject("Scripting.Dictionary")
    content("A") = 6#: content("B") = 5.5
    Set prediction = RankEvidence(content, people, prior)
    AssertTrue "close first and second rejected", prediction.Count = 0 And prediction.DecisionReason = "ambiguous"

    Set stats = CreateObject("Scripting.Dictionary"): Set folders = CreateObject("Scripting.Dictionary")
    folders("S|Single") = "Single": Set training = EmptyMail()
    training.Subject = "Project Alpha": training.ConversationTopic = "Project Alpha"
    AddMailFeatures stats, training, "S|Single", 1#
    Set index = BuildFeatureIndex(stats, folders): Set incoming = EmptyMail()
    incoming.Subject = "RE: Project Alpha": incoming.ConversationTopic = "Project Alpha"
    Set prediction = PredictMail(incoming, index)
    AssertTrue "same subject and topic history is not double counted", prediction.Count = 0 And prediction.ContentContribution < MS_MIN_CONTENT

    Set stats = CreateObject("Scripting.Dictionary"): Set folders = CreateObject("Scripting.Dictionary")
    folders("S|Thread") = "Thread": Set training = EmptyMail()
    training.Subject = "Mayer Brown": training.ConversationTopic = "Mayer Brown": training.SenderAddress = "first@example.com"
    For i = 1 To 4: AddMailFeatures stats, training, "S|Thread", 1#: Next
    Set index = BuildFeatureIndex(stats, folders): Set incoming = EmptyMail()
    incoming.Subject = "RE: Mayer Brown": incoming.ConversationTopic = "Mayer Brown": incoming.SenderAddress = "second@example.com"
    Set prediction = PredictMail(incoming, index)
    AssertTrue "same thread subject survives sender change", prediction.Count = 1 And prediction.FirstKey = "S|Thread"
End Sub

Private Sub TestModelBinding()
    AssertTrue "matching fresh model metadata accepted", ModelMetadataMatches(#1/1/2026#, "Store-A", "Inbox-A", MS_PREDICTOR_VERSION, "Store-A", "Inbox-A", #1/2/2026#)
    AssertTrue "different source store rejected", Not ModelMetadataMatches(#1/1/2026#, "Store-A", "Inbox-A", MS_PREDICTOR_VERSION, "Store-B", "Inbox-A", #1/2/2026#)
    AssertTrue "different source entry rejected", Not ModelMetadataMatches(#1/1/2026#, "Store-A", "Inbox-A", MS_PREDICTOR_VERSION, "Store-A", "Inbox-B", #1/2/2026#)
    AssertTrue "different predictor version rejected", Not ModelMetadataMatches(#1/1/2026#, "Store-A", "Inbox-A", "old", "Store-A", "Inbox-A", #1/2/2026#)
    AssertTrue "stale model metadata rejected", Not ModelMetadataMatches(#1/1/2026#, "Store-A", "Inbox-A", MS_PREDICTOR_VERSION, "Store-A", "Inbox-A", #1/4/2026#)
    AssertTrue "empty source store rejected", Not ModelMetadataMatches(#1/1/2026#, vbNullString, "Inbox-A", MS_PREDICTOR_VERSION, "Store-A", "Inbox-A", #1/2/2026#)
    AssertTrue "empty source entry rejected", Not ModelMetadataMatches(#1/1/2026#, "Store-A", vbNullString, MS_PREDICTOR_VERSION, "Store-A", "Inbox-A", #1/2/2026#)
End Sub

Private Sub TestFinalizeDecisions()
    AssertEqual "actively marked current-batch item is kept", "KEEP", FinalizeDecision(True, olFlagMarked, False)
    AssertEqual "no-flag candidate moves", "MOVE", FinalizeDecision(True, olNoFlag, True)
    AssertEqual "completed flag is not KEEP", "MOVE", FinalizeDecision(True, olFlagComplete, True)
    AssertEqual "completed flag without candidate skips", "SKIP", FinalizeDecision(True, olFlagComplete, False)
    AssertEqual "no-flag no-candidate skips only that mail", "SKIP", FinalizeDecision(True, olNoFlag, False)
    AssertEqual "mail outside current batch ignored", "IGNORE", FinalizeDecision(False, olNoFlag, True)
    AssertTrue "state activates only after complete preparation", ShouldActivateReviewState(True, True)
    AssertTrue "partial preparation cannot activate state", Not ShouldActivateReviewState(False, True)
    AssertTrue "missing review view cannot activate state", Not ShouldActivateReviewState(True, False)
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
    AssertTrue "generated empty datastore is valid", HasValidStatsStructure(True, True)
    AssertTrue "header-only datastore is corrupt", Not HasValidStatsStructure(False, True)
End Sub

Private Sub TestSafeModelPair()
    Dim stats As Object, folders As Object
    AssertTrue "complete pair is recoverable", HasCompleteModelPair(True, True)
    AssertTrue "partial pair is not recoverable", Not HasCompleteModelPair(True, False)
    AssertTrue "matching generation pair", PairIdsMatch("generation-1", "generation-1")
    AssertTrue "empty generation pair rejected", Not PairIdsMatch(vbNullString, vbNullString)
    AssertTrue "interrupted mixed pair rejected", Not PairIdsMatch("generation-2", "generation-1")
    Set stats = CreateObject("Scripting.Dictionary"): Set folders = CreateObject("Scripting.Dictionary")
    stats("sender" & vbTab & "a" & vbTab & "S|missing") = 1#
    AssertTrue "dangling model folder key rejected", Not ModelFolderKeysResolve(stats, folders)
    folders("S|missing") = "Folder"
    AssertTrue "model folder key resolves", ModelFolderKeysResolve(stats, folders)
    AssertTrue "valid current pair may replace backup", IsValidatedModelPair(True, True, True, True)
    AssertTrue "missing current pair preserves good backup", Not IsValidatedModelPair(False, False, False, False)
    AssertTrue "mismatched current pair preserves good backup", Not IsValidatedModelPair(True, True, False, True)
    AssertTrue "malformed model preserves good backup", Not IsValidatedModelPair(False, True, True, True)
    AssertTrue "malformed folders preserve good backup", Not IsValidatedModelPair(True, False, True, True)
    AssertTrue "unresolved folder key preserves good backup", Not IsValidatedModelPair(True, True, True, False)
    AssertTrue "valid backup can be restored", IsValidatedModelPair(True, True, True, True)
    AssertTrue "malformed backup is rejected", Not IsValidatedModelPair(False, True, True, True)
    AssertTrue "mismatched backup pair is rejected", Not IsValidatedModelPair(True, True, False, True)
    AssertTrue "zero-record structured model remains valid", HasValidStatsStructure(True, True) And IsValidatedModelPair(True, True, True, True)
    AssertTrue "matching IDs cannot hide malformed active model", Not IsValidatedModelPair(False, True, True, True)
    AssertTrue "validated current pair permits backup candidate", CanStageBackupCandidate(True)
    AssertTrue "invalid current pair cannot replace backup", Not CanStageBackupCandidate(False)
    AssertTrue "unvalidated candidate cannot be promoted", Not CanPromoteBackupCandidate(True, False)
    AssertTrue "first staging failure preserves old backup", BackupFailurePreservesOldPair(True, False, False)
    AssertTrue "second staging failure preserves old backup", BackupFailurePreservesOldPair(True, False, False)
    AssertTrue "first promotion failure retains rollback pair", BackupFailurePreservesOldPair(False, True, True)
    AssertTrue "second promotion failure retains rollback pair", BackupFailurePreservesOldPair(False, True, True)
    AssertTrue "successful promotion produces validated pair", CanPromoteBackupCandidate(True, True)
    AssertTrue "failed startup recovery retains valid rollback pair", RollbackPairMustRemain(True, False)
    AssertTrue "failed startup recovery is not successful", Not CanPromoteBackupCandidate(False, False)
    AssertTrue "later startup can retry retained rollback pair", RollbackPairMustRemain(True, False)
    AssertTrue "restored authoritative pair permits rollback cleanup", Not RollbackPairMustRemain(True, True)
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

Private Function UnicodeChars(ParamArray codePoints() As Variant) As String
    Dim i As Long, result As String
    For i = LBound(codePoints) To UBound(codePoints)
        result = result & ChrW$(CLng(codePoints(i)))
    Next
    UnicodeChars = result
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

Private Sub TestThreeStageReview()
    Dim i As Long, moves As Long, pending As Long, key As String, remaining As Collection
    Set remaining = New Collection
    AssertEqual "automatic effective destination", "S|A", EffectiveDestination("S|A", "AUTO", "S|B")
    AssertEqual "legacy automatic state", "S|A", EffectiveDestination("S|A", "", "")
    AssertEqual "manual overrides prediction", "S|B", EffectiveDestination("S|A", "FOLDER", "S|B")
    AssertEqual "manual supplies missing candidate", "S|B", EffectiveDestination("", "FOLDER", "S|B")
    AssertEqual "manual none prevents move", "", EffectiveDestination("S|A", "NONE", "S|B")
    AssertEqual "restore automatic ignores stale override", "S|A", EffectiveDestination("S|A", "AUTO", "S|B")
    AssertEqual "corrupt mode fails closed", "", EffectiveDestination("S|A", "bad", "S|B")
    For i = 1 To 120
        key = vbNullString
        If i <= 20 Then key = EffectiveDestination("S|A", "AUTO", "")
        If FinalizeDecision(True, olNoFlag, Len(key) > 0) = "MOVE" Then
            moves = moves + 1
        Else
            remaining.Add i
        End If
    Next
    AssertTrue "20 candidates move alongside 100 no-candidates", moves = 20 And remaining.Count = 100
    AssertTrue "partial review and batch preserved", Not ShouldClearFinalizeReviewState(True, remaining.Count)
    moves = 0
    For i = 1 To remaining.Count
        key = vbNullString
        If i <= 10 Then key = EffectiveDestination("", "FOLDER", "S|B")
        If FinalizeDecision(True, olNoFlag, Len(key) > 0) = "MOVE" Then moves = moves + 1 Else pending = pending + 1
    Next
    AssertTrue "retry processes remaining messages only", moves = 10 And pending = 90
    For i = 1 To 3
        AssertEqual "multiple selected items use same override", "S|B", EffectiveDestination("S|A", "FOLDER", "S|B")
    Next
    AssertEqual "KEEP overrides valid destination", "KEEP", FinalizeDecision(True, olFlagMarked, True)
    AssertEqual "other batch ignored", "IGNORE", FinalizeDecision(False, olNoFlag, True)
    AssertEqual "invalid folder skipped", "SKIP", FinalizeDecision(True, olNoFlag, False)
    AssertTrue "all processed clears review", ShouldClearFinalizeReviewState(True, 0)
    AssertTrue "move stays processed after save failure", MoveRemainsProcessed(True, False)
End Sub

Private Sub TestCorrectionReplacementRegressions()
    Dim stats As Object, scanned As Object, emptyScan As Object, affected As Object
    Dim mail As clsMailRecord, signature As String, feature As String
    Set stats = CreateObject("Scripting.Dictionary")
    Set scanned = CreateObject("Scripting.Dictionary")
    Set emptyScan = CreateObject("Scripting.Dictionary")
    Set mail = SampleMail()
    feature = "prior" & vbTab & "*" & vbTab
    ' PR #14: absent signatures must never multiply ordinary history.
    AssertNear "empty signature is not a correction", 1#, TrainingExampleWeight(1#, "", "", "S|A", ""), 0.0001
    signature = CorrectionSignature("batch", "S|A", "S|B")
    AddMailFeatures scanned, mail, "S|B", TrainingExampleWeight(1#, "batch", "S|A", "S|B", signature)
    ' A new item was absent from the cached model: the whole 5x must be present.
    ReplaceFolderStatistics stats, scanned, "S|B"
    AssertNear "first correction is full 5x", 5#, stats(feature & "S|B"), 0.0001
    ReplaceFolderStatistics stats, scanned, "S|B"
    AssertNear "repeat reconciliation adds nothing", 5#, stats(feature & "S|B"), 0.0001
    Set affected = CorrectionAffectedFolders("S|C", signature)
    AssertTrue "later correction repairs old and new destinations", affected.Exists("S|B") And affected.Exists("S|C")
    Set scanned = CreateObject("Scripting.Dictionary")
    signature = CorrectionSignature("batch", "S|A", "S|C")
    AddMailFeatures scanned, mail, "S|C", TrainingExampleWeight(1#, "batch", "S|A", "S|C", signature)
    ReplaceFolderStatistics stats, emptyScan, "S|B"
    ReplaceFolderStatistics stats, scanned, "S|C"
    AssertTrue "old correction contribution removed", Not StatsContainFolder(stats, "S|B")
    AssertNear "new correction contributes once", 5#, stats(feature & "S|C"), 0.0001
    ' A failed save leaves repair intent; replay against stale OR saved data is identical.
    Set stats = CreateObject("Scripting.Dictionary")
    ReplaceFolderStatistics stats, scanned, "S|C"
    ReplaceFolderStatistics stats, scanned, "S|C"
    AssertNear "save-failure replay restores exactly 5x", 5#, stats(feature & "S|C"), 0.0001
    AssertTrue "return to original destination is reconciled", IsUnlearnedManualCorrection("batch", "S|A", "S|A", signature)
    signature = CorrectionSignature("batch", MS_NO_CANDIDATE, "S|C")
    AssertNear "confirmed manual choice from no candidate learns 5x", 5#, TrainingExampleWeight(1#, "batch", MS_NO_CANDIDATE, "S|C", signature), 0.0001
End Sub

Private Sub TestCorrectionJournalRetry()
    Dim fs As Object, path As String, affected As Object, restored As Object
    Dim errorNumber As Long, errorText As String
    On Error GoTo Failed
    Set fs = CreateObject("Scripting.FileSystemObject")
    path = fs.BuildPath(fs.GetSpecialFolder(2), fs.GetTempName)
    Set affected = CorrectionAffectedFolders("S|C", CorrectionSignature("batch", "S|A", "S|B"))
    JournalCorrectionFolders affected, "S", "Source", path
    ' Simulate a failed model save: do not clear repair intent, reopen it on retry.
    Set restored = ReadCorrectionJournal("S", "Source", path)
    AssertTrue "failed save retains both repair destinations", restored.Exists("S|B") And restored.Exists("S|C")
    JournalCorrectionFolders affected, "S", "Source", path
    Set restored = ReadCorrectionJournal("S", "Source", path)
    AssertTrue "repair journal replay deduplicates destinations", restored.Count = 2
    ClearCorrectionJournal "S", "Source", path
    Set restored = ReadCorrectionJournal("S", "Source", path)
    AssertTrue "successful persistence permits repair intent cleanup", restored.Count = 0
    Exit Sub
Failed:
    errorNumber = Err.Number: errorText = Err.Description
    On Error Resume Next
    If Len(path) > 0 Then fs.DeleteFile path, True
    On Error GoTo 0
    Err.Raise errorNumber, , errorText
End Sub

Private Sub TestCorrectionJournalSourceIsolation()
    Dim fs As Object, path As String, affected As Object, restored As Object, stats As Object, scanned As Object
    Dim mail As clsMailRecord, attempt As Long, errorNumber As Long, errorText As String
    On Error GoTo Failed
    Set fs = CreateObject("Scripting.FileSystemObject")
    path = fs.BuildPath(fs.GetSpecialFolder(2), fs.GetTempName)
    Set affected = CreateObject("Scripting.Dictionary")
    affected("A|Dest-A") = True: affected("A|Source-B") = True
    JournalCorrectionFolders affected, "A", "Source-A", path
    ' A: switching Stores must not supply folders to the new model.
    Set restored = ReadCorrectionJournal("B", "Source-B", path)
    AssertTrue "other Store sees no pending destinations", restored.Count = 0
    ' B: a source switch within the same Store is also a different model.
    Set restored = ReadCorrectionJournal("A", "Source-B", path)
    AssertTrue "same Store other source sees no pending destinations", restored.Count = 0
    Set affected = CreateObject("Scripting.Dictionary")
    affected("B|Dest-B") = True
    JournalCorrectionFolders affected, "B", "Source-B", path
    Set affected = CreateObject("Scripting.Dictionary")
    affected("A|Dest-B") = True
    JournalCorrectionFolders affected, "A", "Source-B", path
    ' C/G: three model sources coexist. Saving B clears only B's records.
    ClearCorrectionJournal "B", "Source-B", path
    Set restored = ReadCorrectionJournal("A", "Source-A", path)
    AssertTrue "saving another Store preserves A repair records", restored.Count = 2
    Set restored = ReadCorrectionJournal("A", "Source-B", path)
    AssertTrue "third source repair records survive B cleanup", restored.Count = 1 And restored.Exists("A|Dest-B")
    ClearCorrectionJournal "A", "Source-B", path
    Set restored = ReadCorrectionJournal("A", "Source-A", path)
    AssertTrue "saving same Store other source preserves A", restored.Count = 2
    ' D/E: return to A after failed persistence, replay exact whole contributions.
    AssertTrue "returning to source restores its pending destinations", restored.Exists("A|Dest-A") And restored.Exists("A|Source-B")
    Set stats = CreateObject("Scripting.Dictionary")
    Set scanned = CreateObject("Scripting.Dictionary")
    Set mail = SampleMail()
    AddMailFeatures scanned, mail, "A|Dest-A", TrainingExampleWeight(1#, "batch", "A|Predicted", "A|Dest-A", CorrectionSignature("batch", "A|Predicted", "A|Dest-A"))
    For attempt = 1 To 3
        ReplaceFolderStatistics stats, scanned, "A|Dest-A"
        JournalCorrectionFolders restored, "A", "Source-A", path
    Next
    AssertNear "same source retries never duplicate 5x", 5#, stats("prior" & vbTab & "*" & vbTab & "A|Dest-A"), 0.0001
    ClearCorrectionJournal "A", "Source-A", path
    Set restored = ReadCorrectionJournal("A", "Source-A", path)
    AssertTrue "successful A persistence clears only A", restored.Count = 0
    CleanupTestCorrectionJournal fs, path
    Exit Sub
Failed:
    errorNumber = Err.Number: errorText = Err.Description
    CleanupTestCorrectionJournal fs, path
    Err.Raise errorNumber, , errorText
End Sub

Private Sub TestCorrectionJournalUnknownRecords()
    Dim fs As Object, path As String, stream As Object, restored As Object, affected As Object
    Dim legacy As String, malformed As String, archive As String, current As String
    Dim errorNumber As Long, errorText As String, failedWrite As Boolean
    On Error GoTo Failed
    Set fs = CreateObject("Scripting.FileSystemObject")
    path = fs.BuildPath(fs.GetSpecialFolder(2), fs.GetTempName)
    Set restored = CorrectionJournalFolders(vbNullString, "A", "Source-A")
    AssertTrue "empty journal has no pending destinations", restored.Count = 0
    legacy = "A|Dest-A" & vbCrLf & "A|Source-B" & vbCrLf
    Set stream = fs.CreateTextFile(path, True, True)
    stream.Write legacy: stream.Close
    Set restored = ReadCorrectionJournal("A", "Source-A", path)
    AssertTrue "legacy has no trusted source and is never replayed", restored.Count = 0
    ClearCorrectionJournal "A", "Source-A", path
    Set stream = fs.OpenTextFile(path, 1, False, -1)
    AssertEqual "legacy cleanup never deletes unknown records", legacy, stream.ReadAll
    stream.Close
    Set affected = CreateObject("Scripting.Dictionary"): affected("B|Dest-B") = True
    JournalCorrectionFolders affected, "B", "Source-B", path
    archive = Dir$(path & ".unscoped-*")
    AssertTrue "legacy is quarantined before new scoped writes", Len(archive) > 0
    Set stream = fs.OpenTextFile(fs.BuildPath(fs.GetParentFolderName(path), archive), 1, False, -1)
    AssertEqual "quarantine preserves complete legacy content", legacy, stream.ReadAll
    stream.Close
    malformed = "pending" & vbTab & "A" & vbTab & vbTab & "A|Dest-A" & vbCrLf & _
        "pending" & vbTab & "A" & vbTab & "Source-A" & vbTab & "B|Foreign" & vbCrLf & _
        "pending" & vbTab & "A" & vbTab & "Source-A" & vbTab & "A|Source-A" & vbCrLf & "broken-record" & vbCrLf
    Set stream = fs.OpenTextFile(path, 8, False, -1)
    stream.Write malformed: stream.Close
    Set restored = ReadCorrectionJournal("A", "Source-A", path)
    AssertTrue "corrupt unknown foreign and self destinations never replay", restored.Count = 0
    ClearCorrectionJournal "B", "Source-B", path
    Set stream = fs.OpenTextFile(path, 1, False, -1)
    current = stream.ReadAll: stream.Close
    AssertTrue "clearing known source preserves malformed records", InStr(current, malformed) > 0
    AssertTrue "quarantined legacy survives unrelated source save", fs.FileExists(fs.BuildPath(fs.GetParentFolderName(path), archive))
    ' Inject staging failure. Original mixed-source/unknown records must survive.
    fs.CreateFolder path & ".tmp"
    On Error Resume Next
    JournalCorrectionFolders affected, "B", "Source-B", path
    failedWrite = (Err.Number <> 0)
    Err.Clear
    On Error GoTo Failed
    AssertTrue "journal staging failure is reported", failedWrite
    Set stream = fs.OpenTextFile(path, 1, False, -1)
    AssertEqual "staging failure leaves original records intact", current, stream.ReadAll
    stream.Close
    fs.DeleteFolder path & ".tmp"
    ' A valid-looking record with an unknown file schema remains wholly untrusted.
    Set stream = fs.CreateTextFile(path, True, True)
    stream.Write "#correction-journal" & vbTab & "99" & vbCrLf & "pending" & vbTab & "B" & vbTab & "Source-B" & vbTab & "B|Dest-B" & vbCrLf
    stream.Close
    Set restored = ReadCorrectionJournal("B", "Source-B", path)
    AssertTrue "unknown schema cannot establish source identity", restored.Count = 0
    ClearCorrectionJournal "B", "Source-B", path
    AssertTrue "unknown schema file is retained", fs.FileExists(path)
    CleanupTestCorrectionJournal fs, path
    Exit Sub
Failed:
    errorNumber = Err.Number: errorText = Err.Description
    On Error Resume Next
    stream.Close
    If Len(path) > 0 Then
        If fs.FolderExists(path & ".tmp") Then fs.DeleteFolder path & ".tmp"
    End If
    On Error GoTo 0
    CleanupTestCorrectionJournal fs, path
    Err.Raise errorNumber, , errorText
End Sub

Private Sub CleanupTestCorrectionJournal(ByVal fs As Object, ByVal path As String)
    Dim file As Object, removals As New Collection, value As Variant
    On Error Resume Next
    If Len(path) = 0 Then Exit Sub
    For Each file In fs.GetFolder(fs.GetParentFolderName(path)).Files
        If file.Path = path Or Left$(file.Path, Len(path) + 1) = path & "." Then removals.Add file.Path
    Next
    For Each value In removals
        fs.DeleteFile CStr(value), True
    Next
End Sub
