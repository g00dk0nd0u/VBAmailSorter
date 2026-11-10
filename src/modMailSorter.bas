Attribute VB_Name = "modMailSorter"
Option Explicit

Public Sub RunMailSorter()
    Dim source As Object, mails As Collection, stats As Object, folders As Object, featureIndex As Object
    Dim mail As clsMailRecord, item As Object, labels As Object, batchID As String, folderKey As String, displayValue As String
    Dim preparationStarted As Boolean, allItemsPrepared As Boolean, reviewViewReady As Boolean
    Dim modelLoaded As Boolean, restoredBackup As Boolean, learnedCorrections As Long
    On Error GoTo Failed

    Set source = ActiveSourceFolder()
    If source Is Nothing Then Exit Sub

    If Len(Dir$(DataPath("review.tsv"))) > 0 Then
        MsgBox "An existing review is preserved. Continue adjustment/Finalize or explicitly EndMailSorterReview before starting again.", vbInformation, MS_APP_NAME
        Exit Sub
    End If

    If Not ModelMatchesSource(source.StoreID, source.EntryID, Now) Then
        If Not BuildModel(source, stats, folders) Then Err.Raise vbObjectError + 100, , "Model refresh failed; existing model was not replaced."
        SafeWriteModel stats, folders, True, source.StoreID, source.EntryID
    Else
        modelLoaded = ReadModel(stats, folders, restoredBackup)
        If Not modelLoaded Then
            If Not BuildModel(source, stats, folders) Then Err.Raise vbObjectError + 101, , "Initial model build failed."
            SafeWriteModel stats, folders, True, source.StoreID, source.EntryID
        ElseIf restoredBackup Then
            If Not BuildModel(source, stats, folders) Then Err.Raise vbObjectError + 102, , "Recovered model metadata could not be verified."
            SafeWriteModel stats, folders, True, source.StoreID, source.EntryID
        End If
    End If

    If Not ReconcileManualCorrections(source, stats, folders, learnedCorrections) Then _
        Err.Raise vbObjectError + 103, , "Manual-correction reconciliation failed."
    If learnedCorrections > 0 Then
        SafeWriteModel stats, folders, LightweightSaveUpdatesRefreshTime()
        ClearCorrectionJournal source.StoreID, source.EntryID
    End If

    Set mails = ReadAllMailMetadata(source)
    Set featureIndex = BuildFeatureIndex(stats, folders)
    Set labels = BuildFolderLabels(folders)
    batchID = NewBatchID()
    StartDecisionTrace

    EnsureDestinationFolderField source
    ClearReviewState
    preparationStarted = True

    For Each mail In mails
        Set mail.Prediction = PredictMail(mail, featureIndex)
        folderKey = mail.Prediction.FirstKey
        displayValue = PredictionLabel(folderKey, labels)
        Set item = GetMailItemByIDs(mail.EntryID, mail.StoreID)
        WritePredictionProperties item, batchID, folderKey, displayValue
        If Not PredictionPropertiesMatch(item, batchID, folderKey, displayValue) Then Err.Raise vbObjectError + 127, , "Prediction property verification failed."
        mail.SorterBatchID = batchID
        AppendDecisionTrace mail, displayValue
    Next

    allItemsPrepared = True
    ApplyReviewView source
    reviewViewReady = True
    If Not ShouldActivateReviewState(allItemsPrepared, reviewViewReady) Then Err.Raise vbObjectError + 121, , "Review preparation did not complete."

    WriteReviewState batchID, source.StoreID, source.EntryID
    MsgBox CStr(mails.Count) & " messages are ready for review.", vbInformation, MS_APP_NAME
    Exit Sub
Failed:
    If preparationStarted Then ClearReviewStateSafely
    MsgBox "Mail Sorter could not start: " & Err.Description, vbExclamation, MS_APP_NAME
End Sub

Public Sub FinalizeMailSorter()
    Dim batchID As String, sourceStoreID As String, sourceEntryID As String
    Dim source As Object, item As Object, movedItem As Object, skipped As Long, moved As Long, kept As Long
    Dim folderKey As String, actionName As String, destination As Object, feedbackMail As clsMailRecord
    Dim index As Long, learningFailures As Long, affectedFolders As Object
    Dim moveLoopCompleted As Boolean, reviewStateCleared As Boolean, retryStateAvailable As Boolean
    Dim fatalDescription As String
    On Error GoTo Failed

    If Not ReadReviewState(batchID, sourceStoreID, sourceEntryID) Then
        MsgBox "No active Mail Sorter review batch was found.", vbExclamation, MS_APP_NAME
        Exit Sub
    End If

    Set source = GetFolderByIDs(sourceEntryID, sourceStoreID)
    Set affectedFolders = CreateObject("Scripting.Dictionary")

    For index = source.Items.Count To 1 Step -1
        Set item = source.Items(index)
        If IsMailObject(item) Then
            folderKey = ItemEffectiveDestination(item)
            actionName = FinalizeDecision(ReviewBatchMatches(ItemPropertyText(item, MS_PROP_BATCH_ID), batchID), item.FlagStatus, ValidReviewDestination(folderKey, source))
            If actionName = "SKIP" Then skipped = skipped + 1
            If actionName = "SKIP" And Len(folderKey) > 0 Then
                AppendReviewTrace item.EntryID, sourceStoreID, batchID, folderKey, "invalid-destination"
            End If
            If actionName = "KEEP" Then
                kept = kept + 1
            ElseIf actionName = "MOVE" Then
                Set destination = ResolveDestinationFolder(folderKey)
                Set feedbackMail = New clsMailRecord
                feedbackMail.EntryID = item.EntryID
                feedbackMail.StoreID = sourceStoreID
                Set movedItem = MoveMailItem(item, destination)
                moved = moved + 1
                AddAffectedDestination affectedFolders, folderKey
                If Not ConfirmFinalizedCorrection(movedItem, folderKey, sourceStoreID, sourceEntryID) Then learningFailures = learningFailures + 1
                If Not AppendAcceptedFeedback(feedbackMail, folderKey) Then learningFailures = learningFailures + 1
            End If
        End If
    Next index
    moveLoopCompleted = True

    If LightweightReconciliationRequired(affectedFolders) Then
        If Not ReconcileSuccessfulDestinations(affectedFolders, sourceStoreID, sourceEntryID) Then learningFailures = learningFailures + 1
    End If

    If ShouldClearFinalizeReviewState(moveLoopCompleted, CountPendingReviewItems(source, batchID)) Then
        ClearReviewState
        reviewStateCleared = True
    End If
    If FinalizeWarningRequired(moveLoopCompleted, learningFailures) Then
        MsgBox CStr(moved) & " messages moved; " & CStr(kept) & " flagged messages kept; " & CStr(skipped) & " messages skipped. Learning or persistence could not be fully updated.", vbExclamation, MS_APP_NAME
    Else
        MsgBox CStr(moved) & " messages moved; " & CStr(kept) & " flagged messages kept; " & CStr(skipped) & " messages skipped. Pending messages remain available for adjustment and Finalize.", vbInformation, MS_APP_NAME
    End If
    Exit Sub
Failed:
    fatalDescription = Err.Description
    AppendReviewTrace vbNullString, sourceStoreID, batchID, folderKey, "outlook-error: " & fatalDescription
    If ShouldKeepFinalizeReviewState(moveLoopCompleted, reviewStateCleared) Then
        If ShouldReconcilePartialDestinations(moveLoopCompleted, affectedFolders) Then
            Call ReconcileSuccessfulDestinations(affectedFolders, sourceStoreID, sourceEntryID)
        End If
        retryStateAvailable = ActiveReviewStateMatches(batchID, sourceStoreID, sourceEntryID)
        If ShouldAdvertiseFinalizeRetry(moveLoopCompleted, retryStateAvailable) And moved > 0 Then
            MsgBox "Finalize stopped after " & CStr(moved) & " messages were moved. The active review batch was kept so you can run Finalize again. Already moved messages will not be moved again.", vbExclamation, MS_APP_NAME
        ElseIf ShouldAdvertiseFinalizeRetry(moveLoopCompleted, retryStateAvailable) Then
            MsgBox "Finalize stopped before any messages were moved. The active review batch was kept so you can run Finalize again.", vbExclamation, MS_APP_NAME
        ElseIf moved > 0 Then
            MsgBox "Finalize stopped after " & CStr(moved) & " messages were moved. Those moves were kept, but the review state is no longer available. Run Mail Sorter again for the remaining messages.", vbExclamation, MS_APP_NAME
        Else
            MsgBox "Finalize stopped before any messages were moved, and the review state is no longer available. Run Mail Sorter again for the remaining messages.", vbExclamation, MS_APP_NAME
        End If
    ElseIf moveLoopCompleted And Not reviewStateCleared Then
        MsgBox "All message moves completed, but Mail Sorter could not fully clear the review state.", vbExclamation, MS_APP_NAME
    Else
        MsgBox "Mail Sorter could not finalize: " & fatalDescription, vbExclamation, MS_APP_NAME
    End If
End Sub

Public Sub ChangeMailSorterDestination()
    Dim batchID As String, storeID As String, sourceID As String, mode As String, key As String
    Dim source As Object, selected As Collection, item As Object, changed As Long
    On Error GoTo Failed
    If Not ReadReviewState(batchID, storeID, sourceID) Then
        MsgBox "No active review batch.", vbInformation, MS_APP_NAME
        Exit Sub
    End If
    Set source = GetFolderByIDs(sourceID, storeID)
    Set selected = SelectedReviewItems(batchID, source)
    If selected.Count = 0 Then
        MsgBox "Select messages from the active review batch in its source folder.", vbInformation, MS_APP_NAME
        Exit Sub
    End If
    If Not ChooseReviewDestination(source, mode, key) Then Exit Sub
    If mode = "FOLDER" Then
        If Not ValidReviewDestination(key, source) Then Err.Raise vbObjectError + 142, , "Invalid destination."
    End If
    For Each item In selected
        WriteManualDestination item, mode, key
        changed = changed + 1
    Next
    Exit Sub
Failed:
    MsgBox CStr(changed) & " messages updated before adjustment stopped: " & Err.Description, vbExclamation, MS_APP_NAME
End Sub

Public Sub EndMailSorterReview()
    On Error GoTo Failed
    If MsgBox("End the active review? Pending destination choices will no longer be executable in this batch.", vbQuestion + vbYesNo, MS_APP_NAME) <> vbYes Then Exit Sub
    ClearReviewState
    Exit Sub
Failed:
    MsgBox Err.Description, vbExclamation, MS_APP_NAME
End Sub

Private Function ActiveReviewStateMatches(ByVal expectedBatchID As String, ByVal expectedStoreID As String, ByVal expectedSourceEntryID As String) As Boolean
    Dim actualBatchID As String, actualStoreID As String, actualSourceEntryID As String
    Dim readSucceeded As Boolean
    readSucceeded = ReadReviewState(actualBatchID, actualStoreID, actualSourceEntryID)
    ActiveReviewStateMatches = ReviewStateMatchesExpected(readSucceeded, _
        actualBatchID, actualStoreID, actualSourceEntryID, expectedBatchID, expectedStoreID, expectedSourceEntryID)
End Function

Private Function ReconcileSuccessfulDestinations(ByVal affectedFolders As Object, ByVal sourceStoreID As String, ByVal sourceEntryID As String) As Boolean
    Dim stats As Object, folders As Object, reconciledStats As Object, learned As Long, key As Variant, folder As Object
    Dim refreshedAt As Date, modelStoreID As String, modelSourceID As String, version As String
    On Error GoTo Failed
    If Not ReadModelState(refreshedAt, modelStoreID, modelSourceID, version) Then Exit Function
    If modelStoreID <> sourceStoreID Or modelSourceID <> sourceEntryID Then Exit Function
    If Not ReadModel(stats, folders) Then Exit Function
    If Not ReconcilePendingCorrections(stats, folders, learned, sourceStoreID, sourceEntryID) Then Exit Function
    For Each key In affectedFolders.Keys
        Set folder = ResolveDestinationFolder(CStr(key))
        If folder Is Nothing Then Exit Function
        folders(CStr(key)) = folder.FolderPath
    Next
    If Not ReconcileAffectedFolders(stats, affectedFolders, reconciledStats) Then Exit Function
    SafeWriteModel reconciledStats, folders, LightweightSaveUpdatesRefreshTime()
    ClearCorrectionJournal sourceStoreID, sourceEntryID
    ReconcileSuccessfulDestinations = True
    Exit Function
Failed:
End Function

Private Function AppendAcceptedFeedback(ByVal mail As clsMailRecord, ByVal folderKey As String) As Boolean
    On Error GoTo Failed
    AppendFeedback "ACCEPT", mail, folderKey, vbNullString
    AppendAcceptedFeedback = True
    Exit Function
Failed:
End Function

Private Function NewBatchID() As String
    Randomize
    NewBatchID = Format$(Now, "yyyymmddhhnnss") & "-" & CStr(CLng(Timer * 100)) & "-" & CStr(CLng(Rnd() * 1000000))
End Function

Private Sub WriteReviewState(ByVal batchID As String, ByVal storeID As String, ByVal sourceEntryID As String)
    Dim stream As Object, checkedBatchID As String, checkedStoreID As String, checkedSourceEntryID As String
    On Error GoTo Failed
    Set stream = CreateObject("Scripting.FileSystemObject").CreateTextFile(DataPath("review.tmp"), True, True)
    stream.WriteLine "#schema" & vbTab & "1"
    stream.WriteLine "#batch" & vbTab & SanitizeField(batchID)
    stream.WriteLine "#store" & vbTab & SanitizeField(storeID)
    stream.WriteLine "#source" & vbTab & SanitizeField(sourceEntryID)
    stream.Close
    If Not ParseReviewState(ReadTextFile(DataPath("review.tmp")), checkedBatchID, checkedStoreID, checkedSourceEntryID) Then
        Err.Raise vbObjectError + 124, MS_APP_NAME, "Temporary review state validation failed."
    End If
    If Len(Dir$(DataPath("review.tsv"))) > 0 Then Err.Raise vbObjectError + 125, MS_APP_NAME, "An active review state already exists."
    Name DataPath("review.tmp") As DataPath("review.tsv")
    Exit Sub
Failed:
    On Error Resume Next
    stream.Close
    If Len(Dir$(DataPath("review.tmp"))) > 0 Then Kill DataPath("review.tmp")
    If Len(Dir$(DataPath("review.tsv"))) > 0 Then Kill DataPath("review.tsv")
    On Error GoTo 0
    Err.Raise vbObjectError + 126, MS_APP_NAME, "The review state could not be saved."
End Sub

Private Function ReadReviewState(ByRef batchID As String, ByRef storeID As String, ByRef sourceEntryID As String) As Boolean
    On Error GoTo Nope
    If Len(Dir$(DataPath("review.tsv"))) = 0 Then Exit Function
    ReadReviewState = ParseReviewState(ReadTextFile(DataPath("review.tsv")), batchID, storeID, sourceEntryID)
Nope:
End Function

Private Sub ClearReviewState()
    If Len(Dir$(DataPath("review.tsv"))) > 0 Then Kill DataPath("review.tsv")
    If Len(Dir$(DataPath("review.tmp"))) > 0 Then Kill DataPath("review.tmp")
    If Not ReviewStateIsCleared(Len(Dir$(DataPath("review.tsv"))) > 0, Len(Dir$(DataPath("review.tmp"))) > 0) Then
        Err.Raise vbObjectError + 123, MS_APP_NAME, "The active review state could not be invalidated."
    End If
End Sub

Private Function ReadTextFile(ByVal path As String) As String
    Dim stream As Object
    Set stream = CreateObject("Scripting.FileSystemObject").OpenTextFile(path, 1, False, -1)
    ReadTextFile = stream.ReadAll
    stream.Close
End Function

Private Sub ClearReviewStateSafely()
    On Error Resume Next
    ClearReviewState
    On Error GoTo 0
End Sub
