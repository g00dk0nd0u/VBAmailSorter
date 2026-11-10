Attribute VB_Name = "modOutlookReader"
Option Explicit

Public Function ReadAllMailMetadata(ByVal sourceFolder As Object) As Collection
    Dim result As New Collection, table As Object, row As Object, m As clsMailRecord
    Set table = sourceFolder.GetTable
    table.Columns.RemoveAll
    AddColumns table
    Do While Not table.EndOfTable
        Set row = table.GetNextRow
        If IsSortableMessageClass(SafeRow(row, "MessageClass")) Then
            Set m = MailFromRow(row, sourceFolder.StoreID)
            result.Add m
        End If
    Loop
    Set ReadAllMailMetadata = result
End Function

Public Function IsSortableMessageClass(ByVal messageClass As String) As Boolean
    If StrComp(messageClass, "IPM.Note", vbTextCompare) = 0 Then
        IsSortableMessageClass = True
        Exit Function
    End If
    If Len(messageClass) > Len("IPM.Note.") Then
        If StrComp(Left$(messageClass, Len("IPM.Note.")), "IPM.Note.", vbTextCompare) = 0 Then
            IsSortableMessageClass = True
            Exit Function
        End If
    End If
    If Len(messageClass) > Len("IPM.Schedule.Meeting.") Then
        IsSortableMessageClass = (StrComp(Left$(messageClass, Len("IPM.Schedule.Meeting.")), "IPM.Schedule.Meeting.", vbTextCompare) = 0)
    End If
End Function

Private Sub AddColumns(ByVal table As Object)
    Dim names As Variant, n As Variant
    names = Array("EntryID", "MessageClass", "ReceivedTime", "SenderEmailAddress", "SenderName", "To", "CC", "Subject", "ConversationTopic")
    For Each n In names: table.Columns.Add CStr(n): Next
    AddOptionalColumn table, MS_DASL_MANUAL_MODE
    AddOptionalColumn table, MS_DASL_BATCH_ID
    AddOptionalColumn table, MS_DASL_FOLDER_KEY
    AddOptionalColumn table, MS_DASL_LEARNED_CORRECTION
End Sub

Private Sub AddOptionalColumn(ByVal table As Object, ByVal columnName As String)
    ' Named properties are absent on mail that MailSorter has not processed.
    On Error Resume Next
    table.Columns.Add columnName
    On Error GoTo 0
End Sub

Private Function MailFromRow(ByVal row As Object, ByVal storeID As String) As clsMailRecord
    Dim m As New clsMailRecord
    m.EntryID = SafeRow(row, "EntryID"): m.StoreID = storeID
    If IsDate(SafeRow(row, "ReceivedTime")) Then m.ReceivedTime = CDate(SafeRow(row, "ReceivedTime"))
    m.SenderAddress = SafeRow(row, "SenderEmailAddress"): m.SenderName = SafeRow(row, "SenderName")
    m.ToText = SafeRow(row, "To"): m.CCText = SafeRow(row, "CC")
    m.Subject = SafeRow(row, "Subject"): m.ConversationTopic = SafeRow(row, "ConversationTopic")
    m.SorterBatchID = SafeRow(row, MS_DASL_BATCH_ID)
    m.PredictedFolderKey = SafeRow(row, MS_DASL_FOLDER_KEY)
    m.LearnedCorrection = SafeRow(row, MS_DASL_LEARNED_CORRECTION)
    If Len(m.PredictedFolderKey) = 0 And SafeRow(row, MS_DASL_MANUAL_MODE) = "FOLDER" Then m.PredictedFolderKey = MS_NO_CANDIDATE
    Set MailFromRow = m
End Function

Private Function SafeRow(ByVal row As Object, ByVal name As String) As String
    On Error Resume Next: SafeRow = CStr(row(name)): On Error GoTo 0
End Function

Public Function BuildModel(ByVal sourceFolder As Object, ByRef stats As Object, ByRef folders As Object) As Boolean
    Dim scannedFolders As Long, sourceStore As Object, excludedFolderKeys As Object
    Dim sourceFolderKey As String
    Set stats = CreateObject("Scripting.Dictionary"): Set folders = CreateObject("Scripting.Dictionary")
    On Error GoTo Failed
    Set sourceStore = sourceFolder.Store
    sourceFolderKey = FolderKey(sourceFolder.StoreID, sourceFolder.EntryID)
    Set excludedFolderKeys = BuildExcludedFolderKeys(sourceStore)
    If Not ScanFolderTree(sourceStore.GetRootFolder, sourceFolderKey, excludedFolderKeys, stats, folders, Now - MS_TRAINING_DAYS, scannedFolders) Then GoTo Failed
    BuildModel = True
    Exit Function
Failed:
    Set stats = Nothing: Set folders = Nothing
End Function

Private Function ScanFolderTree(ByVal folder As Object, ByVal sourceFolderKey As String, ByVal excludedFolderKeys As Object, ByVal stats As Object, ByVal folders As Object, ByVal sinceAt As Date, ByRef scannedFolders As Long) As Boolean
    Dim child As Object, table As Object, row As Object, m As clsMailRecord, key As String
    On Error GoTo Failed
    key = FolderKey(folder.StoreID, folder.EntryID)
    If IsTrainableFolderIdentity(key, sourceFolderKey, IsMailItemType(folder.DefaultItemType), excludedFolderKeys) Then
        scannedFolders = scannedFolders + 1
        folders(key) = folder.FolderPath
        Set table = folder.GetTable("[ReceivedTime] >= '" & Format$(sinceAt, "ddddd h:nn AMPM") & "'")
        table.Columns.RemoveAll: AddColumns table
        Do While Not table.EndOfTable
            Set row = table.GetNextRow
            If IsSortableMessageClass(SafeRow(row, "MessageClass")) Then
                Set m = MailFromRow(row, folder.StoreID)
                AddTrainingMail stats, m, key, Now
            End If
        Loop
    End If
    For Each child In folder.Folders
        If Not ScanFolderTree(child, sourceFolderKey, excludedFolderKeys, stats, folders, sinceAt, scannedFolders) Then Exit Function
    Next
    ScanFolderTree = True
Failed:
End Function

Private Function BuildExcludedFolderKeys(ByVal sourceStore As Object) As Object
    Dim result As Object, folderTypes As Variant, folderType As Variant
    Set result = CreateObject("Scripting.Dictionary")
    folderTypes = Array(olFolderDeletedItems, olFolderDrafts, olFolderJunk, olFolderOutbox, olFolderSentMail)
    For Each folderType In folderTypes
        AddDefaultFolderKey sourceStore, CLng(folderType), result
    Next
    Set BuildExcludedFolderKeys = result
End Function

Private Sub AddDefaultFolderKey(ByVal sourceStore As Object, ByVal folderType As Long, ByVal excludedFolderKeys As Object)
    Dim specialFolder As Object
    On Error GoTo Unavailable
    Set specialFolder = sourceStore.GetDefaultFolder(folderType)
    If specialFolder Is Nothing Then Exit Sub
    excludedFolderKeys(FolderKey(specialFolder.StoreID, specialFolder.EntryID)) = True
Unavailable:
End Sub

Public Function IsTrainableFolderIdentity(ByVal candidateFolderKey As String, ByVal sourceFolderKey As String, ByVal isMailFolder As Boolean, ByVal excludedFolderKeys As Object) As Boolean
    If Not isMailFolder Then Exit Function
    If candidateFolderKey = sourceFolderKey Then Exit Function
    If Not excludedFolderKeys Is Nothing Then
        If excludedFolderKeys.Exists(candidateFolderKey) Then Exit Function
    End If
    IsTrainableFolderIdentity = True
End Function

Public Function IsMailItemType(ByVal defaultItemType As Long) As Boolean
    IsMailItemType = (defaultItemType = olMailItem)
End Function

Public Function ReconcileAffectedFolders(ByVal currentStats As Object, ByVal affectedFolders As Object, ByRef reconciledStats As Object) As Boolean
    Dim key As Variant, folder As Object, scannedStats As Object
    On Error GoTo Failed
    Set reconciledStats = CloneStatistics(currentStats)
    For Each key In affectedFolders.Keys
        Set folder = ResolveFolder(CStr(key))
        If folder Is Nothing Then GoTo Failed
        Set scannedStats = CreateObject("Scripting.Dictionary")
        ScanOneFolder folder, scannedStats, CStr(key), Now - MS_TRAINING_DAYS
        ReplaceFolderStatistics reconciledStats, scannedStats, CStr(key)
    Next
    ReconcileAffectedFolders = True
    Exit Function
Failed:
    Set reconciledStats = Nothing
End Function

Private Function CloneStatistics(ByVal source As Object) As Object
    Dim result As Object, key As Variant
    Set result = CreateObject("Scripting.Dictionary")
    For Each key In source.Keys: result.Add CStr(key), CDbl(source(key)): Next
    Set CloneStatistics = result
End Function

Public Sub RemoveFolderStatistics(ByVal stats As Object, ByVal folderKeyValue As String)
    Dim removals As New Collection, key As Variant, value As Variant
    For Each key In stats.Keys
        If Right$(CStr(key), Len(folderKeyValue) + 1) = vbTab & folderKeyValue Then removals.Add CStr(key)
    Next
    For Each value In removals: stats.Remove CStr(value): Next
End Sub

Private Sub ScanOneFolder(ByVal folder As Object, ByVal stats As Object, ByVal destinationKey As String, ByVal sinceAt As Date)
    Dim table As Object, row As Object, mail As clsMailRecord
    Set table = folder.GetTable("[ReceivedTime] >= '" & Format$(sinceAt, "ddddd h:nn AMPM") & "'")
    table.Columns.RemoveAll: AddColumns table
    Do While Not table.EndOfTable
        Set row = table.GetNextRow
        If IsSortableMessageClass(SafeRow(row, "MessageClass")) Then
            Set mail = MailFromRow(row, folder.StoreID)
            AddTrainingMail stats, mail, destinationKey, Now
        End If
    Loop
End Sub

Private Sub AddTrainingMail(ByVal stats As Object, ByVal mail As clsMailRecord, ByVal actualFolderKey As String, ByVal nowAt As Date)
    AddMailFeatures stats, mail, actualFolderKey, TrainingExampleWeight(RecencyWeight(mail.ReceivedTime, nowAt), mail.SorterBatchID, mail.PredictedFolderKey, actualFolderKey, mail.LearnedCorrection)
End Sub

Public Function CorrectionSignature(ByVal batchID As String, ByVal predictedFolderKey As String, ByVal actualFolderKey As String) As String
    If Len(batchID) = 0 Or Len(predictedFolderKey) = 0 Or Len(actualFolderKey) = 0 Then Exit Function
    CorrectionSignature = batchID & vbTab & predictedFolderKey & vbTab & actualFolderKey
End Function

Public Function IsUnlearnedManualCorrection(ByVal batchID As String, ByVal predictedFolderKey As String, ByVal actualFolderKey As String, ByVal learnedCorrection As String) As Boolean
    Dim signature As String
    signature = CorrectionSignature(batchID, predictedFolderKey, actualFolderKey)
    IsUnlearnedManualCorrection = (Len(signature) > 0 And (predictedFolderKey <> actualFolderKey Or Len(learnedCorrection) > 0) And learnedCorrection <> signature)
End Function

Public Function TrainingExampleWeight(ByVal normalWeight As Double, ByVal batchID As String, ByVal predictedFolderKey As String, ByVal actualFolderKey As String, Optional ByVal learnedCorrection As String = "") As Double
    Dim signature As String
    TrainingExampleWeight = normalWeight
    If predictedFolderKey = actualFolderKey Then Exit Function
    signature = CorrectionSignature(batchID, predictedFolderKey, actualFolderKey)
    If Len(signature) > 0 And learnedCorrection = signature Then _
        TrainingExampleWeight = normalWeight * MS_MANUAL_CORRECTION_MULTIPLIER
End Function

Public Function ReconcileManualCorrections(ByVal sourceFolder As Object, ByRef stats As Object, ByVal folders As Object, ByRef learnedCount As Long) As Boolean
    Dim excluded As Object, scanned As Long
    On Error GoTo Failed
    Set excluded = BuildExcludedFolderKeys(sourceFolder.Store)
    If Not ScanCorrectionTree(sourceFolder.Store.GetRootFolder, FolderKey(sourceFolder.StoreID, sourceFolder.EntryID), excluded, stats, folders, learnedCount, scanned) Then Exit Function
    ReconcileManualCorrections = ReconcilePendingCorrections(stats, folders, learnedCount, sourceFolder.StoreID, sourceFolder.EntryID)
Failed:
End Function

Public Function ReconcilePendingCorrections(ByRef stats As Object, ByVal folders As Object, ByRef learnedCount As Long, ByVal sourceStoreID As String, ByVal sourceEntryID As String) As Boolean
    Dim affected As Object, rebuilt As Object, key As Variant, folder As Object
    On Error GoTo Failed
    Set affected = ReadCorrectionJournal(sourceStoreID, sourceEntryID)
    If affected.Count > 0 Then
        ' Pending successful destinations may be outside ordinary history exclusions.
        For Each key In affected.Keys
            Set folder = ResolveFolder(CStr(key))
            If folder Is Nothing Then Exit Function
            If Not ScanFolderCorrections(folder, CStr(key), stats, folders, learnedCount, sourceStoreID, sourceEntryID) Then Exit Function
        Next
        Set affected = ReadCorrectionJournal(sourceStoreID, sourceEntryID)
        If Not ReconcileAffectedFolders(stats, affected, rebuilt) Then Exit Function
        Set stats = rebuilt
        For Each key In affected.Keys
            Set folder = ResolveFolder(CStr(key))
            folders(CStr(key)) = folder.FolderPath
        Next
        ' A failed previous save must be retried even when every marker matches.
        If learnedCount = 0 Then learnedCount = 1
    End If
    ReconcilePendingCorrections = True
Failed:
End Function

Private Function ScanCorrectionTree(ByVal folder As Object, ByVal sourceFolderKey As String, ByVal excluded As Object, ByVal stats As Object, ByVal folders As Object, ByRef learnedCount As Long, ByRef scanned As Long) As Boolean
    Dim child As Object, key As String, sourceStoreID As String, sourceEntryID As String
    On Error GoTo Failed
    SplitFolderKey sourceFolderKey, sourceStoreID, sourceEntryID
    key = FolderKey(folder.StoreID, folder.EntryID)
    If IsTrainableFolderIdentity(key, sourceFolderKey, IsMailItemType(folder.DefaultItemType), excluded) Then
        scanned = scanned + 1
        If Not ScanFolderCorrections(folder, key, stats, folders, learnedCount, sourceStoreID, sourceEntryID) Then Exit Function
    End If
    For Each child In folder.Folders
        If Not ScanCorrectionTree(child, sourceFolderKey, excluded, stats, folders, learnedCount, scanned) Then Exit Function
    Next
    ScanCorrectionTree = True
Failed:
End Function

Private Function ScanFolderCorrections(ByVal folder As Object, ByVal actualFolderKey As String, ByVal stats As Object, ByVal folders As Object, ByRef learnedCount As Long, ByVal sourceStoreID As String, ByVal sourceEntryID As String) As Boolean
    Dim table As Object, row As Object, mail As clsMailRecord
    On Error GoTo Failed
    Set table = folder.GetTable("[ReceivedTime] >= '" & Format$(Now - MS_TRAINING_DAYS, "ddddd h:nn AMPM") & "'")
    table.Columns.RemoveAll: AddColumns table
    Do While Not table.EndOfTable
        Set row = table.GetNextRow
        If IsSortableMessageClass(SafeRow(row, "MessageClass")) Then
            Set mail = MailFromRow(row, folder.StoreID)
            If IsUnlearnedManualCorrection(mail.SorterBatchID, mail.PredictedFolderKey, actualFolderKey, mail.LearnedCorrection) Then
                ApplyCorrectionCandidate mail, actualFolderKey, learnedCount, sourceStoreID, sourceEntryID
            End If
        End If
    Loop
    ScanFolderCorrections = True
Failed:
End Function

Private Sub ApplyCorrectionCandidate(ByVal mail As clsMailRecord, ByVal actualFolderKey As String, ByRef learnedCount As Long, ByVal sourceStoreID As String, ByVal sourceEntryID As String)
    Dim item As Object, parent As Object, signature As String, acknowledged As String, predicted As String
    Dim affected As Object
    If Not IsCorrectionDestination(actualFolderKey, sourceStoreID, sourceEntryID) Then Exit Sub
    Set item = GetMailItemByIDs(mail.EntryID, mail.StoreID)
    Set parent = item.Parent
    If FolderKey(parent.StoreID, parent.EntryID) <> actualFolderKey Then Exit Sub
    predicted = ItemPropertyText(item, MS_PROP_FOLDER_KEY)
    If Len(predicted) = 0 And ItemPropertyText(item, MS_PROP_MANUAL_MODE) = "FOLDER" Then predicted = MS_NO_CANDIDATE
    signature = CorrectionSignature(ItemPropertyText(item, MS_PROP_BATCH_ID), predicted, actualFolderKey)
    acknowledged = ItemPropertyText(item, MS_PROP_LEARNED_CORRECTION)
    If Len(signature) = 0 Or acknowledged = signature Then Exit Sub
    Set affected = CorrectionAffectedFolders(actualFolderKey, acknowledged)
    ' Durable repair intent precedes item acknowledgment. Retained until model save succeeds.
    JournalCorrectionFolders affected, sourceStoreID, sourceEntryID
    If Not AcknowledgeManualCorrection(item, signature) Then Err.Raise vbObjectError + 150, , "Correction acknowledgment failed."
    learnedCount = learnedCount + 1
End Sub

Public Function CorrectionAffectedFolders(ByVal actualKey As String, ByVal previousSignature As String) As Object
    Dim result As Object, parts() As String
    Set result = CreateObject("Scripting.Dictionary")
    AddAffectedDestination result, actualKey
    parts = Split(previousSignature, vbTab)
    If UBound(parts) = 2 Then AddAffectedDestination result, parts(2)
    Set CorrectionAffectedFolders = result
End Function

Public Sub ReplaceFolderStatistics(ByVal stats As Object, ByVal scanned As Object, ByVal key As String)
    Dim feature As Variant
    RemoveFolderStatistics stats, key
    For Each feature In scanned.Keys
        If Right$(CStr(feature), Len(key) + 1) = vbTab & key Then stats(CStr(feature)) = CDbl(scanned(feature))
    Next
End Sub

Public Function ConfirmFinalizedCorrection(ByVal item As Object, ByVal actualKey As String, ByVal sourceStoreID As String, ByVal sourceEntryID As String) As Boolean
    Dim mail As New clsMailRecord, folder As Object, ignored As Long, pending As Object
    On Error GoTo Failed
    Set folder = item.Parent
    mail.EntryID = item.EntryID: mail.StoreID = folder.StoreID
    mail.SorterBatchID = ItemPropertyText(item, MS_PROP_BATCH_ID)
    mail.PredictedFolderKey = ItemPropertyText(item, MS_PROP_FOLDER_KEY)
    mail.LearnedCorrection = ItemPropertyText(item, MS_PROP_LEARNED_CORRECTION)
    If Len(mail.PredictedFolderKey) = 0 And ItemPropertyText(item, MS_PROP_MANUAL_MODE) = "FOLDER" Then mail.PredictedFolderKey = MS_NO_CANDIDATE
    If IsUnlearnedManualCorrection(mail.SorterBatchID, mail.PredictedFolderKey, actualKey, mail.LearnedCorrection) Then
        Set pending = CorrectionAffectedFolders(actualKey, mail.LearnedCorrection)
        JournalCorrectionFolders pending, sourceStoreID, sourceEntryID
        ApplyCorrectionCandidate mail, actualKey, ignored, sourceStoreID, sourceEntryID
    End If
    ConfirmFinalizedCorrection = True
    Exit Function
Failed:
    AppendReviewTrace mail.EntryID, mail.StoreID, mail.SorterBatchID, actualKey, "correction-pending"
End Function
