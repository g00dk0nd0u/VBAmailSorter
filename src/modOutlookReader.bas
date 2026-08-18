Attribute VB_Name = "modOutlookReader"
Option Explicit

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
    On Error GoTo Failed
    ScanFolderTree sourceFolder.Store.GetRootFolder, sourceFolder, stats, folders, Now - MS_TRAINING_DAYS
    BuildModel = True
    Exit Function
Failed:
    Set stats = Nothing: Set folders = Nothing
End Function

Private Sub ScanFolderTree(ByVal folder As Object, ByVal source As Object, ByVal stats As Object, ByVal folders As Object, ByVal sinceAt As Date)
    Dim child As Object, table As Object, row As Object, m As clsMailRecord, key As String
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
    For Each child In folder.Folders: ScanFolderTree child, source, stats, folders, sinceAt: Next
    On Error GoTo 0
End Sub

Private Function IsTrainableFolder(ByVal folder As Object, ByVal source As Object) As Boolean
    Dim excluded As Variant, x As Variant
    On Error GoTo No
    If folder.EntryID = source.EntryID Then Exit Function
    If folder.DefaultItemType <> olMail Then Exit Function
    excluded = Array(olFolderDeletedItems, olFolderDrafts, olFolderJunk, olFolderOutbox, olFolderSentMail)
    For Each x In excluded
        If folder.EntryID = Application.Session.GetDefaultFolder(CLng(x)).EntryID Then Exit Function
    Next
    IsTrainableFolder = True
No:
End Function

Public Function MoveMail(ByVal mail As clsMailRecord, ByVal destinationKey As String) As Boolean
    Dim item As Object, destination As Object
    On Error GoTo Failed
    Set destination = ResolveFolder(destinationKey): If destination Is Nothing Then Exit Function
    Set item = Application.Session.GetItemFromID(mail.EntryID, mail.StoreID)
    item.Move destination
    MoveMail = True
Failed:
End Function
