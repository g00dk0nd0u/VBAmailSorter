Attribute VB_Name = "modMailSorter"
Option Explicit

Public Sub RunMailSorter()
    Dim source As Object, mails As Collection, stats As Object, folders As Object, featureIndex As Object
    Dim mail As clsMailRecord, item As Object, labels As Object, batchID As String, folderKey As String
    Dim preparationStarted As Boolean, allItemsPrepared As Boolean, reviewViewReady As Boolean
    On Error GoTo Failed
    Set source = Application.ActiveExplorer.CurrentFolder
    If source Is Nothing Then Exit Sub
    If ModelIsStale(ModelRefreshedAt(), Now) Then
        If Not BuildModel(source, stats, folders) Then Err.Raise vbObjectError + 100, , "Model refresh failed; existing model was not replaced."
        SafeWriteModel stats, folders
    ElseIf Not ReadModel(stats, folders) Then
        If Not BuildModel(source, stats, folders) Then Err.Raise vbObjectError + 101, , "Initial model build failed."
        SafeWriteModel stats, folders
    End If
    Set mails = ReadAllMailMetadata(source)
    Set featureIndex = BuildFeatureIndex(stats, folders)
    Set labels = BuildFolderLabels(folders)
    batchID = NewBatchID()
    EnsureDestinationFolderField source
    ClearReviewState
    preparationStarted = True
    For Each mail In mails
        Set mail.Prediction = PredictMail(mail, featureIndex)
        folderKey = mail.Prediction.FirstKey
        Set item = Application.Session.GetItemFromID(mail.EntryID, mail.StoreID)
        WritePredictionProperties item, batchID, folderKey, PredictionLabel(folderKey, labels)
    Next
    allItemsPrepared = True
    ApplyReviewView Application.ActiveExplorer, source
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
    Dim source As Object, item As Object, unresolved As Long, moved As Long, kept As Long
    Dim folderKey As String, actionName As String, destination As Object, feedbackMail As clsMailRecord
    Dim index As Long, learningFailures As Long, affectedFolders As Object
    On Error GoTo Failed
    If Not ReadReviewState(batchID, sourceStoreID, sourceEntryID) Then
        MsgBox "No active Mail Sorter review batch was found.", vbExclamation, MS_APP_NAME: Exit Sub
    End If
    Set source = Application.Session.GetFolderFromID(sourceEntryID, sourceStoreID)
    Set affectedFolders = CreateObject("Scripting.Dictionary")
    For index = 1 To source.Items.Count
        Set item = source.Items(index)
        If IsMailObject(item) Then
            folderKey = ItemPropertyText(item, MS_PROP_FOLDER_KEY)
            actionName = FinalizeDecision(ItemPropertyText(item, MS_PROP_BATCH_ID) = batchID, item.FlagStatus, IsResolvableFolderKey(folderKey))
            If actionName = "UNRESOLVED" Then unresolved = unresolved + 1
        End If
    Next index
    If unresolved > 0 Then
        MsgBox CStr(unresolved) & " unflagged messages have no destination. Move them manually or flag them, then run Finalize again.", vbExclamation, MS_APP_NAME
        Exit Sub
    End If
    For index = source.Items.Count To 1 Step -1
        Set item = source.Items(index)
        If IsMailObject(item) Then
            folderKey = ItemPropertyText(item, MS_PROP_FOLDER_KEY)
            actionName = FinalizeDecision(ItemPropertyText(item, MS_PROP_BATCH_ID) = batchID, item.FlagStatus, IsResolvableFolderKey(folderKey))
            If actionName = "KEEP" Then
                kept = kept + 1
            ElseIf actionName = "MOVE" Then
                Set destination = ResolveFolder(folderKey)
                Set feedbackMail = New clsMailRecord
                feedbackMail.EntryID = item.EntryID: feedbackMail.StoreID = sourceStoreID
                item.Move destination
                moved = moved + 1
                AddAffectedDestination affectedFolders, folderKey
                If Not AppendAcceptedFeedback(feedbackMail, folderKey) Then learningFailures = learningFailures + 1
            End If
        End If
    Next index
    If LightweightReconciliationRequired(affectedFolders) Then
        If Not ReconcileSuccessfulDestinations(affectedFolders) Then learningFailures = learningFailures + 1
    End If
    ClearReviewState
    If learningFailures > 0 Then
        MsgBox CStr(moved) & " messages moved; " & CStr(kept) & " flagged messages kept. " & CStr(learningFailures) & " learning/persistence operation(s) failed.", vbExclamation, MS_APP_NAME
    Else
        MsgBox CStr(moved) & " messages moved; " & CStr(kept) & " flagged messages kept.", vbInformation, MS_APP_NAME
    End If
    Exit Sub
Failed:
    MsgBox "Mail Sorter could not finalize: " & Err.Description, vbExclamation, MS_APP_NAME
End Sub

Public Sub AddAffectedDestination(ByVal affectedFolders As Object, ByVal folderKey As String)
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

Private Function ReconcileSuccessfulDestinations(ByVal affectedFolders As Object) As Boolean
    Dim stats As Object, folders As Object, reconciledStats As Object
    On Error GoTo Failed
    If Not ReadModel(stats, folders) Then Exit Function
    If Not ReconcileAffectedFolders(stats, affectedFolders, reconciledStats) Then Exit Function
    SafeWriteModel reconciledStats, folders, LightweightSaveUpdatesRefreshTime()
    ReconcileSuccessfulDestinations = True
    Exit Function
Failed:
End Function

Public Function FinalizeDecision(ByVal isCurrentBatch As Boolean, ByVal flagStatus As Long, ByVal hasValidDestination As Boolean) As String
    If Not isCurrentBatch Then FinalizeDecision = "IGNORE": Exit Function
    If flagStatus = olFlagMarked Then FinalizeDecision = "KEEP": Exit Function
    If hasValidDestination Then FinalizeDecision = "MOVE" Else FinalizeDecision = "UNRESOLVED"
End Function

Public Function ShouldActivateReviewState(ByVal allItemsPrepared As Boolean, ByVal reviewViewReady As Boolean) As Boolean
    ShouldActivateReviewState = allItemsPrepared And reviewViewReady
End Function

Private Function AppendAcceptedFeedback(ByVal mail As clsMailRecord, ByVal folderKey As String) As Boolean
    On Error GoTo Failed
    AppendFeedback "ACCEPT", mail, folderKey, vbNullString
    AppendAcceptedFeedback = True
    Exit Function
Failed:
End Function

Private Function IsMailObject(ByVal item As Object) As Boolean
    On Error GoTo Nope
    IsMailObject = (item.Class = 43)
Nope:
End Function

Private Function IsResolvableFolderKey(ByVal folderKey As String) As Boolean
    Dim folder As Object
    If Len(folderKey) = 0 Then Exit Function
    Set folder = ResolveFolder(folderKey)
    IsResolvableFolderKey = Not folder Is Nothing
End Function

Private Function PredictionLabel(ByVal folderKey As String, ByVal labels As Object) As String
    If Len(folderKey) = 0 Then PredictionLabel = MS_NO_CANDIDATE ElseIf labels.Exists(folderKey) Then PredictionLabel = CStr(labels(folderKey)) Else PredictionLabel = MS_NO_CANDIDATE
End Function

Private Sub WritePredictionProperties(ByVal item As Object, ByVal batchID As String, ByVal folderKey As String, ByVal displayValue As String)
    SetItemProperty item, MS_PROP_DESTINATION, displayValue, True
    SetItemProperty item, MS_PROP_FOLDER_KEY, folderKey, False
    SetItemProperty item, MS_PROP_BATCH_ID, batchID, False
    item.Save
End Sub

Private Sub SetItemProperty(ByVal item As Object, ByVal propertyName As String, ByVal value As String, ByVal addToFolderFields As Boolean)
    Dim property As Object
    Set property = item.UserProperties.Find(propertyName, True)
    If property Is Nothing Then Set property = item.UserProperties.Add(propertyName, olText, addToFolderFields)
    property.Value = value
End Sub

Private Function ItemPropertyText(ByVal item As Object, ByVal propertyName As String) As String
    Dim property As Object
    Set property = item.UserProperties.Find(propertyName, True)
    If Not property Is Nothing Then ItemPropertyText = CStr(property.Value)
End Function

Private Sub EnsureDestinationFolderField(ByVal source As Object)
    Dim property As Object
    Set property = source.UserDefinedProperties.Find(MS_PROP_DESTINATION)
    If property Is Nothing Then Set property = source.UserDefinedProperties.Add(MS_PROP_DESTINATION, olText)
End Sub

Private Sub ApplyReviewView(ByVal explorer As Object, ByVal source As Object)
    Dim reviewView As Object, currentView As Object
    On Error Resume Next
    Set reviewView = source.Views.Item(MS_REVIEW_VIEW)
    On Error GoTo Failed
    If reviewView Is Nothing Then
        Set currentView = explorer.CurrentView
        If currentView.ViewType = olTableView Then
            Set reviewView = currentView.Copy(MS_REVIEW_VIEW, olViewSaveOptionThisFolderEveryone)
        Else
            Set reviewView = source.Views.Add(MS_REVIEW_VIEW, olTableView, olViewSaveOptionThisFolderEveryone)
        End If
    End If
    If Not ViewFieldExists(reviewView, MS_PROP_DESTINATION) Then reviewView.ViewFields.Add MS_PROP_DESTINATION
    If Not ViewFieldExists(reviewView, MS_PROP_DESTINATION) Then Err.Raise vbObjectError + 122, , "The destination column was not added to the review view."
    reviewView.Save
    reviewView.Apply
    Exit Sub
Failed:
    Err.Raise vbObjectError + 120, MS_APP_NAME, "The review view could not be created: " & Err.Description
End Sub

Private Function ViewFieldExists(ByVal reviewView As Object, ByVal fieldName As String) As Boolean
    Dim field As Object
    On Error GoTo NotFound
    Set field = reviewView.ViewFields.Item(fieldName)
    ViewFieldExists = Not field Is Nothing
    Exit Function
NotFound:
End Function

Private Function NewBatchID() As String
    Randomize
    NewBatchID = Format$(Now, "yyyymmddhhnnss") & "-" & CStr(CLng(Timer * 100)) & "-" & CStr(CLng(Rnd() * 1000000))
End Function

Private Sub WriteReviewState(ByVal batchID As String, ByVal storeID As String, ByVal sourceEntryID As String)
    Dim stream As Object
    Set stream = CreateObject("Scripting.FileSystemObject").CreateTextFile(DataPath("review.tsv"), True, True)
    stream.WriteLine SanitizeField(batchID) & vbTab & SanitizeField(storeID) & vbTab & SanitizeField(sourceEntryID)
    stream.Close
End Sub

Private Function ReadReviewState(ByRef batchID As String, ByRef storeID As String, ByRef sourceEntryID As String) As Boolean
    Dim stream As Object, line As String, parts() As String
    On Error GoTo Nope
    If Len(Dir$(DataPath("review.tsv"))) = 0 Then Exit Function
    Set stream = CreateObject("Scripting.FileSystemObject").OpenTextFile(DataPath("review.tsv"), 1, False, -1)
    If Not stream.AtEndOfStream Then line = stream.ReadLine
    stream.Close: parts = Split(line, vbTab)
    If UBound(parts) <> 2 Then Exit Function
    batchID = parts(0): storeID = parts(1): sourceEntryID = parts(2)
    ReadReviewState = (Len(batchID) > 0 And Len(storeID) > 0 And Len(sourceEntryID) > 0)
Nope:
End Function

Private Sub ClearReviewState()
    If Len(Dir$(DataPath("review.tsv"))) > 0 Then Kill DataPath("review.tsv")
    If Len(Dir$(DataPath("review.tsv"))) > 0 Then Err.Raise vbObjectError + 123, MS_APP_NAME, "The active review state could not be invalidated."
End Sub

Private Sub ClearReviewStateSafely()
    On Error Resume Next
    ClearReviewState
    On Error GoTo 0
End Sub
