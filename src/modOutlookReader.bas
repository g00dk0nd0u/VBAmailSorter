Attribute VB_Name = "modOutlookReader"
Option Explicit

Public LastScanInaccessibleCount As Long
Public LastScanError As String

Public Function ReadLatestMailMetadata(ByVal sourceFolder As Object) As Collection
    Dim result As New Collection, table As Object, row As Object, m As clsMailRecord
    Set table = sourceFolder.GetTable("[MessageClass] = 'IPM.Note'")
    table.Columns.RemoveAll
    AddColumns table
    table.Sort "[ReceivedTime]", True
    Do While Not table.EndOfTable And result.Count < MS_MAX_MESSAGES
        Set row = table.GetNextRow
        Set m = MailFromRow(row, sourceFolder.StoreID)
        result.Add m
    Loop
    Set ReadLatestMailMetadata = result
End Function

Private Sub AddColumns(ByVal table As Object)
    Dim names As Variant, n As Variant
    names = Array("EntryID", "ReceivedTime", "SenderEmailAddress", "SenderName", "To", "CC", "Subject", "ConversationTopic")
    For Each n In names: table.Columns.Add CStr(n): Next
End Sub

Private Function MailFromRow(ByVal row As Object, ByVal storeID As String) As clsMailRecord
    Dim m As New clsMailRecord
    m.EntryID = SafeRow(row, "EntryID"): m.StoreID = storeID
    If IsDate(SafeRow(row, "ReceivedTime")) Then m.ReceivedTime = CDate(SafeRow(row, "ReceivedTime"))
    m.SenderAddress = SafeRow(row, "SenderEmailAddress"): m.SenderName = SafeRow(row, "SenderName")
    m.ToText = SafeRow(row, "To"): m.CCText = SafeRow(row, "CC")
    m.Subject = SafeRow(row, "Subject"): m.ConversationTopic = SafeRow(row, "ConversationTopic")
    Set MailFromRow = m
End Function

Private Function SafeRow(ByVal row As Object, ByVal name As String) As String
    On Error Resume Next: SafeRow = CStr(row(name)): On Error GoTo 0
End Function

Public Function BuildModel(ByVal sourceFolder As Object, ByRef stats As Object, ByRef folders As Object) As Boolean
    Set stats = CreateObject("Scripting.Dictionary"): Set folders = CreateObject("Scripting.Dictionary")
    LastScanInaccessibleCount = 0: LastScanError = vbNullString
    On Error GoTo Failed
    If Not ScanFolderTree(sourceFolder.Store.GetRootFolder, sourceFolder, stats, folders, Now - MS_TRAINING_DAYS) Then GoTo Failed
    BuildModel = True
    Exit Function
Failed:
    If Len(LastScanError) = 0 Then LastScanError = Err.Description
    Debug.Print "Mail Sorter scan failed: " & LastScanError & "; inaccessible folders=" & CStr(LastScanInaccessibleCount)
    Set stats = Nothing: Set folders = Nothing
End Function

Private Function ScanFolderTree(ByVal folder As Object, ByVal source As Object, ByVal stats As Object, ByVal folders As Object, ByVal sinceAt As Date) As Boolean
    Dim child As Object, children As Object, table As Object, row As Object, m As clsMailRecord, key As String
    On Error GoTo Failed
    If IsTrainableFolder(folder, source) Then
        key = FolderKey(folder.StoreID, folder.EntryID): folders(key) = folder.FolderPath
        Set table = folder.GetTable("[ReceivedTime] >= '" & Format$(sinceAt, "ddddd h:nn AMPM") & "' AND [MessageClass] = 'IPM.Note'")
        table.Columns.RemoveAll: AddColumns table
        Do While Not table.EndOfTable
            Set row = table.GetNextRow: Set m = MailFromRow(row, folder.StoreID)
            AddMailFeatures stats, m, key, RecencyWeight(m.ReceivedTime, Now)
        Loop
    End If
    On Error Resume Next
    Set children = folder.Folders
    If Err.Number <> 0 Then
        LastScanInaccessibleCount = LastScanInaccessibleCount + 1
        LastScanError = "A folder could not be enumerated."
        Debug.Print "Mail Sorter inaccessible folder: " & folder.EntryID
        Err.Clear
        Exit Function
    End If
    On Error GoTo Failed
    If Not children Is Nothing Then
        For Each child In children
            If Not ScanFolderTree(child, source, stats, folders, sinceAt) Then Exit Function
        Next
    End If
    ScanFolderTree = True
    Exit Function
Failed:
    LastScanError = Err.Description
End Function

Private Function IsTrainableFolder(ByVal folder As Object, ByVal source As Object) As Boolean
    Dim excluded As Variant, x As Variant
    On Error GoTo No
    If folder.EntryID = source.EntryID Then Exit Function
    If Not IsMailItemType(folder.DefaultItemType) Then Exit Function
    excluded = Array(olFolderDeletedItems, olFolderDrafts, olFolderJunk, olFolderOutbox, olFolderSentMail)
    For Each x In excluded
        If folder.EntryID = Application.Session.GetDefaultFolder(CLng(x)).EntryID Then Exit Function
    Next
    IsTrainableFolder = True
No:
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
    Set table = folder.GetTable("[ReceivedTime] >= '" & Format$(sinceAt, "ddddd h:nn AMPM") & "' AND [MessageClass] = 'IPM.Note'")
    table.Columns.RemoveAll: AddColumns table
    Do While Not table.EndOfTable
        Set row = table.GetNextRow: Set mail = MailFromRow(row, folder.StoreID)
        AddMailFeatures stats, mail, destinationKey, RecencyWeight(mail.ReceivedTime, Now)
    Loop
End Sub

Public Function MoveMail(ByVal mail As clsMailRecord, ByVal destinationKey As String) As Boolean
    Dim item As Object, destination As Object
    On Error GoTo Failed
    Set destination = ResolveFolder(destinationKey): If destination Is Nothing Then Exit Function
    Set item = Application.Session.GetItemFromID(mail.EntryID, mail.StoreID)
    item.Move destination
    MoveMail = True
Failed:
End Function
