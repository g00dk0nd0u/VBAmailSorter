Attribute VB_Name = "modReviewLogic"
Option Explicit

Public Function FinalizeDecision(ByVal isCurrentBatch As Boolean, ByVal flagStatus As Long, ByVal hasValidDestination As Boolean) As String
    If Not isCurrentBatch Then FinalizeDecision = "IGNORE": Exit Function
    If flagStatus = olFlagMarked Then FinalizeDecision = "KEEP": Exit Function
    If hasValidDestination Then FinalizeDecision = "MOVE" Else FinalizeDecision = "SKIP"
End Function

Public Function ReviewBatchMatches(ByVal itemBatchID As String, ByVal activeBatchID As String) As Boolean
    If Len(activeBatchID) = 0 Then Exit Function
    ReviewBatchMatches = (itemBatchID = activeBatchID)
End Function

Public Function ShouldActivateReviewState(ByVal allItemsPrepared As Boolean, ByVal reviewViewReady As Boolean) As Boolean
    ShouldActivateReviewState = allItemsPrepared And reviewViewReady
End Function

Public Function ParseReviewState(ByVal contents As String, ByRef batchID As String, ByRef storeID As String, ByRef sourceEntryID As String) As Boolean
    Dim lines() As String, parts() As String, lineIndex As Long
    Dim sawSchema As Boolean, sawBatch As Boolean, sawStore As Boolean, sawSource As Boolean
    batchID = vbNullString: storeID = vbNullString: sourceEntryID = vbNullString
    lines = Split(Replace(Replace(contents, vbCrLf, vbLf), vbCr, vbLf), vbLf)

    For lineIndex = LBound(lines) To UBound(lines)
        If Len(lines(lineIndex)) = 0 Then
            If lineIndex <> UBound(lines) Then Exit Function
        Else
            parts = Split(lines(lineIndex), vbTab)
            If UBound(parts) <> 1 Then Exit Function
            Select Case parts(0)
                Case "#schema"
                    If sawSchema Or parts(1) <> "1" Then Exit Function
                    sawSchema = True
                Case "#batch"
                    If sawBatch Or Len(parts(1)) = 0 Then Exit Function
                    batchID = parts(1): sawBatch = True
                Case "#store"
                    If sawStore Or Len(parts(1)) = 0 Then Exit Function
                    storeID = parts(1): sawStore = True
                Case "#source"
                    If sawSource Or Len(parts(1)) = 0 Then Exit Function
                    sourceEntryID = parts(1): sawSource = True
                Case Else
                    Exit Function
            End Select
        End If
    Next
    ParseReviewState = sawSchema And sawBatch And sawStore And sawSource
End Function

Public Function ReviewStateIsActive(ByVal reviewFileExists As Boolean, ByVal contents As String) As Boolean
    Dim batchID As String, storeID As String, sourceEntryID As String
    If Not reviewFileExists Then Exit Function
    ReviewStateIsActive = ParseReviewState(contents, batchID, storeID, sourceEntryID)
End Function

Public Function ReviewStateIsCleared(ByVal reviewFileExists As Boolean, ByVal temporaryFileExists As Boolean) As Boolean
    ReviewStateIsCleared = Not reviewFileExists And Not temporaryFileExists
End Function

Public Sub AddAffectedDestination(ByVal affectedFolders As Object, ByVal folderKey As String)
    If affectedFolders Is Nothing Then Exit Sub
    If Len(folderKey) > 0 Then affectedFolders(folderKey) = True
End Sub

Public Function LightweightReconciliationRequired(ByVal affectedFolders As Object) As Boolean
    If affectedFolders Is Nothing Then Exit Function
    LightweightReconciliationRequired = (affectedFolders.Count > 0)
End Function

Public Function ShouldClearFinalizeReviewState(ByVal moveLoopCompleted As Boolean, Optional ByVal remaining As Long = 0) As Boolean
    ShouldClearFinalizeReviewState = moveLoopCompleted And remaining = 0
End Function

Public Function ShouldKeepFinalizeReviewState(ByVal moveLoopCompleted As Boolean, ByVal reviewStateCleared As Boolean) As Boolean
    ShouldKeepFinalizeReviewState = Not moveLoopCompleted And Not reviewStateCleared
End Function

Public Function ReviewStateMatchesExpected(ByVal readSucceeded As Boolean, ByVal actualBatchID As String, ByVal actualStoreID As String, ByVal actualSourceEntryID As String, ByVal expectedBatchID As String, ByVal expectedStoreID As String, ByVal expectedSourceEntryID As String) As Boolean
    If Not readSucceeded Then Exit Function
    ReviewStateMatchesExpected = actualBatchID = expectedBatchID And actualStoreID = expectedStoreID And actualSourceEntryID = expectedSourceEntryID
End Function

Public Function ShouldAdvertiseFinalizeRetry(ByVal moveLoopCompleted As Boolean, ByVal activeReviewStateMatches As Boolean) As Boolean
    ShouldAdvertiseFinalizeRetry = Not moveLoopCompleted And activeReviewStateMatches
End Function

Public Function ShouldReconcilePartialDestinations(ByVal moveLoopCompleted As Boolean, ByVal affectedFolders As Object) As Boolean
    ShouldReconcilePartialDestinations = Not moveLoopCompleted And LightweightReconciliationRequired(affectedFolders)
End Function

Public Function FinalizeWarningRequired(ByVal moveLoopCompleted As Boolean, ByVal learningFailures As Long) As Boolean
    FinalizeWarningRequired = moveLoopCompleted And learningFailures > 0
End Function

Public Function MoveRemainsProcessed(ByVal moveSucceeded As Boolean, ByVal learningSucceeded As Boolean) As Boolean
    MoveRemainsProcessed = moveSucceeded
End Function

Public Function LightweightSaveUpdatesRefreshTime() As Boolean
    LightweightSaveUpdatesRefreshTime = False
End Function

Public Function PredictionLabel(ByVal folderKey As String, ByVal labels As Object) As String
    If Len(folderKey) = 0 Then
        PredictionLabel = MS_NO_CANDIDATE
    ElseIf Not labels Is Nothing Then
        If labels.Exists(folderKey) Then PredictionLabel = CStr(labels(folderKey)) Else PredictionLabel = MS_NO_CANDIDATE
    Else
        PredictionLabel = MS_NO_CANDIDATE
    End If
End Function

Public Function EffectiveDestination(ByVal automaticKey As String, ByVal manualMode As String, ByVal manualKey As String) As String
    Select Case manualMode
        Case "", "AUTO": EffectiveDestination = automaticKey
        Case "FOLDER": EffectiveDestination = manualKey
        Case "NONE": EffectiveDestination = vbNullString
        Case Else: EffectiveDestination = vbNullString
    End Select
End Function
