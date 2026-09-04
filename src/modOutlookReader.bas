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
    Dim key As Variant, folder As Object
    On Error GoTo Failed
    Set reconciledStats = CloneStatistics(currentStats)
    For Each key In affectedFolders.Keys
        Set folder = ResolveFolder(CStr(key))
        If folder Is Nothing Then GoTo Failed
        RemoveFolderStatistics reconciledStats, CStr(key)
        ScanOneFolder folder, reconciledStats, CStr(key), Now - MS_TRAINING_DAYS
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
    IsUnlearnedManualCorrection = (Len(signature) > 0 And predictedFolderKey <> actualFolderKey And learnedCorrection <> signature)
End Function

Public Function TrainingExampleWeight(ByVal normalWeight As Double, ByVal batchID As String, ByVal predictedFolderKey As String, ByVal actualFolderKey As String, Optional ByVal learnedCorrection As String = "") As Double
    TrainingExampleWeight = normalWeight
    If predictedFolderKey = actualFolderKey Then Exit Function
    If learnedCorrection = CorrectionSignature(batchID, predictedFolderKey, actualFolderKey) Then _
        TrainingExampleWeight = normalWeight * MS_MANUAL_CORRECTION_MULTIPLIER
End Function

Public Function ReconcileManualCorrections(ByVal sourceFolder As Object, ByVal stats As Object, ByVal folders As Object, ByRef learnedCount As Long) As Boolean
    Dim excluded As Object, scanned As Long
    On Error GoTo Failed
    Set excluded = BuildExcludedFolderKeys(sourceFolder.Store)
    If Not ScanCorrectionTree(sourceFolder.Store.GetRootFolder, FolderKey(sourceFolder.StoreID, sourceFolder.EntryID), excluded, stats, folders, learnedCount, scanned) Then Exit Function
    ReconcileManualCorrections = True
Failed:
End Function

Private Function ScanCorrectionTree(ByVal folder As Object, ByVal sourceFolderKey As String, ByVal excluded As Object, ByVal stats As Object, ByVal folders As Object, ByRef learnedCount As Long, ByRef scanned As Long) As Boolean
    Dim child As Object, key As String
    On Error GoTo Failed
    key = FolderKey(folder.StoreID, folder.EntryID)
    If IsTrainableFolderIdentity(key, sourceFolderKey, IsMailItemType(folder.DefaultItemType), excluded) Then
        scanned = scanned + 1
        If Not ScanFolderCorrections(folder, key, stats, folders, learnedCount) Then Exit Function
    End If
    For Each child In folder.Folders
        If Not ScanCorrectionTree(child, sourceFolderKey, excluded, stats, folders, learnedCount, scanned) Then Exit Function
    Next
    ScanCorrectionTree = True
Failed:
End Function

Private Function ScanFolderCorrections(ByVal folder As Object, ByVal actualFolderKey As String, ByVal stats As Object, ByVal folders As Object, ByRef learnedCount As Long) As Boolean
    Dim table As Object, row As Object, mail As clsMailRecord
    On Error GoTo Failed
    Set table = folder.GetTable("[ReceivedTime] >= '" & Format$(Now - MS_TRAINING_DAYS, "ddddd h:nn AMPM") & "'")
    table.Columns.RemoveAll: AddColumns table
    Do While Not table.EndOfTable
        Set row = table.GetNextRow
        If IsSortableMessageClass(SafeRow(row, "MessageClass")) Then
            Set mail = MailFromRow(row, folder.StoreID)
            If IsUnlearnedManualCorrection(mail.SorterBatchID, mail.PredictedFolderKey, actualFolderKey, mail.LearnedCorrection) Then
                ApplyCorrectionCandidate mail, folder, actualFolderKey, stats, folders, learnedCount
            End If
        End If
    Loop
    ScanFolderCorrections = True
Failed:
End Function

Private Sub ApplyCorrectionCandidate(ByVal mail As clsMailRecord, ByVal folder As Object, ByVal actualFolderKey As String, ByVal stats As Object, ByVal folders As Object, ByRef learnedCount As Long)
    Dim item As Object, parent As Object, signature As String, acknowledged As String
    ' Optional named-property and item access failures make this correction unsafe,
    ' so leave ordinary history intact and continue scanning other messages.
    On Error GoTo UnsafeCorrection
    Set item = GetMailItemByIDs(mail.EntryID, mail.StoreID)
    Set parent = item.Parent
    If FolderKey(parent.StoreID, parent.EntryID) <> actualFolderKey Then Exit Sub
    signature = CorrectionSignature(ItemPropertyText(item, MS_PROP_BATCH_ID), ItemPropertyText(item, MS_PROP_FOLDER_KEY), actualFolderKey)
    acknowledged = ItemPropertyText(item, MS_PROP_LEARNED_CORRECTION)
    If Len(signature) = 0 Or acknowledged = signature Then Exit Sub
    If Not AcknowledgeManualCorrection(item, signature) Then Exit Sub
    mail.LearnedCorrection = signature
    AddMailFeatures stats, mail, actualFolderKey, RecencyWeight(mail.ReceivedTime, Now) * (MS_MANUAL_CORRECTION_MULTIPLIER - 1#)
    folders(actualFolderKey) = folder.FolderPath
    learnedCount = learnedCount + 1
UnsafeCorrection:
End Sub
