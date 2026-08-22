Attribute VB_Name = "modReviewLogic"
Option Explicit

Public Function FinalizeDecision(ByVal isCurrentBatch As Boolean, ByVal flagStatus As Long, ByVal hasValidDestination As Boolean) As String
    If Not isCurrentBatch Then FinalizeDecision = "IGNORE": Exit Function
    If flagStatus = olFlagMarked Then FinalizeDecision = "KEEP": Exit Function
    If hasValidDestination Then FinalizeDecision = "MOVE" Else FinalizeDecision = "UNRESOLVED"
End Function

Public Function ReviewBatchMatches(ByVal itemBatchID As String, ByVal activeBatchID As String) As Boolean
    If Len(activeBatchID) = 0 Then Exit Function
    ReviewBatchMatches = (itemBatchID = activeBatchID)
End Function

Public Function ShouldActivateReviewState(ByVal allItemsPrepared As Boolean, ByVal reviewViewReady As Boolean) As Boolean
    ShouldActivateReviewState = allItemsPrepared And reviewViewReady
End Function

Public Sub AddAffectedDestination(ByVal affectedFolders As Object, ByVal folderKey As String)
    If affectedFolders Is Nothing Then Exit Sub
    If Len(folderKey) > 0 Then affectedFolders(folderKey) = True
End Sub

Public Function LightweightReconciliationRequired(ByVal affectedFolders As Object) As Boolean
    If affectedFolders Is Nothing Then Exit Function
    LightweightReconciliationRequired = (affectedFolders.Count > 0)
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
