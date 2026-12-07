Attribute VB_Name = "modOutlookAdapter"
Option Explicit

Public Function ActiveSourceFolder() As Object
    Set ActiveSourceFolder = Application.ActiveExplorer.CurrentFolder
End Function

Public Function GetMailItemByIDs(ByVal entryID As String, ByVal storeID As String) As Object
    Set GetMailItemByIDs = Application.Session.GetItemFromID(entryID, storeID)
End Function

Public Function GetFolderByIDs(ByVal entryID As String, ByVal storeID As String) As Object
    Set GetFolderByIDs = Application.Session.GetFolderFromID(entryID, storeID)
End Function

Public Function IsMailObject(ByVal item As Object) As Boolean
    On Error GoTo Nope
    IsMailObject = IsSortableObjectClass(CLng(item.Class))
Nope:
End Function

Public Function IsSortableObjectClass(ByVal objectClass As Long) As Boolean
    Select Case objectClass
        Case 43, 53, 54, 55, 56, 57, 181
            IsSortableObjectClass = True
    End Select
End Function

Public Function IsResolvableFolderKey(ByVal folderKey As String) As Boolean
    Dim folder As Object
    If Len(folderKey) = 0 Then Exit Function
    Set folder = ResolveFolder(folderKey)
    IsResolvableFolderKey = Not folder Is Nothing
End Function

Public Function ResolveDestinationFolder(ByVal folderKey As String) As Object
    Set ResolveDestinationFolder = ResolveFolder(folderKey)
End Function

Public Function MoveMailItem(ByVal item As Object, ByVal destination As Object) As Object
    Dim movedItem As Object
    Set movedItem = item.Move(destination)
    Set MoveMailItem = movedItem
End Function

Public Sub WritePredictionProperties(ByVal item As Object, ByVal batchID As String, ByVal folderKey As String, ByVal displayValue As String)
    SetItemProperty item, MS_PROP_MANUAL_MODE, "AUTO", False
    SetItemProperty item, MS_PROP_MANUAL_KEY, vbNullString, False
    SetItemProperty item, MS_PROP_DESTINATION, displayValue, True
    SetItemProperty item, MS_PROP_FOLDER_KEY, folderKey, False
    SetItemProperty item, MS_PROP_BATCH_ID, batchID, False
    item.Save
End Sub

Public Function PredictionPropertiesMatch(ByVal item As Object, ByVal batchID As String, ByVal folderKey As String, ByVal displayValue As String) As Boolean
    If ItemPropertyText(item, MS_PROP_BATCH_ID) <> batchID Then Exit Function
    If ItemPropertyText(item, MS_PROP_FOLDER_KEY) <> folderKey Then Exit Function
    If ItemPropertyText(item, MS_PROP_DESTINATION) <> displayValue Then Exit Function
    PredictionPropertiesMatch = True
End Function

Public Function ItemPropertyText(ByVal item As Object, ByVal propertyName As String) As String
    Dim property As Object
    Set property = item.UserProperties.Find(propertyName, True)
    If Not property Is Nothing Then ItemPropertyText = CStr(property.Value)
End Function

Public Function AcknowledgeManualCorrection(ByVal item As Object, ByVal signature As String) As Boolean
    On Error GoTo Failed
    SetItemProperty item, MS_PROP_LEARNED_CORRECTION, signature, False
    item.Save
    AcknowledgeManualCorrection = (ItemPropertyText(item, MS_PROP_LEARNED_CORRECTION) = signature)
Failed:
End Function

Public Sub EnsureDestinationFolderField(ByVal source As Object)
    Dim property As Object
    Set property = source.UserDefinedProperties.Find(MS_PROP_DESTINATION)
    If property Is Nothing Then Set property = source.UserDefinedProperties.Add(MS_PROP_DESTINATION, olText)
End Sub

Public Sub ApplyReviewView(ByVal source As Object)
    Dim explorer As Object, reviewView As Object, currentView As Object
    Set explorer = Application.ActiveExplorer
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

Private Sub SetItemProperty(ByVal item As Object, ByVal propertyName As String, ByVal value As String, ByVal addToFolderFields As Boolean)
    Dim property As Object
    Set property = item.UserProperties.Find(propertyName, True)
    If property Is Nothing Then Set property = item.UserProperties.Add(propertyName, olText, addToFolderFields)
    property.Value = value
End Sub

Private Function ViewFieldExists(ByVal reviewView As Object, ByVal fieldName As String) As Boolean
    Dim field As Object
    On Error GoTo NotFound
    Set field = reviewView.ViewFields.Item(fieldName)
    ViewFieldExists = Not field Is Nothing
    Exit Function
NotFound:
End Function

Public Function ItemEffectiveDestination(ByVal item As Object) As String
    ItemEffectiveDestination = EffectiveDestination(ItemPropertyText(item, MS_PROP_FOLDER_KEY), _
        ItemPropertyText(item, MS_PROP_MANUAL_MODE), ItemPropertyText(item, MS_PROP_MANUAL_KEY))
End Function

Public Function ValidReviewDestination(ByVal key As String, ByVal source As Object) As Boolean
    Dim destination As Object
    Set destination = ResolveDestinationFolder(key)
    If destination Is Nothing Then Exit Function
    ValidReviewDestination = destination.StoreID = source.StoreID And _
        destination.EntryID <> source.EntryID And IsMailItemType(destination.DefaultItemType)
End Function

Public Function SelectedReviewItems(ByVal batchID As String, ByVal source As Object) As Collection
    Dim result As New Collection, item As Object, parent As Object
    For Each item In Application.ActiveExplorer.Selection
        If IsMailObject(item) Then
            Set parent = item.Parent
            If parent.StoreID = source.StoreID And parent.EntryID = source.EntryID Then
                If ReviewBatchMatches(ItemPropertyText(item, MS_PROP_BATCH_ID), batchID) Then result.Add item
            End If
        End If
    Next
    Set SelectedReviewItems = result
End Function

Public Function ChooseReviewDestination(ByVal source As Object, ByRef mode As String, ByRef key As String) As Boolean
    Dim dialog As frmDestination, folders As Object
    Set folders = CreateObject("Scripting.Dictionary")
    CollectReviewFolders source.Store.GetRootFolder, source, folders
    Set dialog = New frmDestination
    dialog.LoadFolders folders
    dialog.Show vbModal
    ChooseReviewDestination = dialog.Accepted
    If dialog.Accepted Then mode = dialog.SelectedMode: key = dialog.SelectedKey
    Unload dialog
End Function

Private Sub CollectReviewFolders(ByVal folder As Object, ByVal source As Object, ByVal folders As Object)
    Dim child As Object, key As String
    key = FolderKey(folder.StoreID, folder.EntryID)
    If ValidReviewDestination(key, source) Then folders(key) = folder.FolderPath
    For Each child In folder.Folders
        CollectReviewFolders child, source, folders
    Next
End Sub

Public Sub WriteManualDestination(ByVal item As Object, ByVal mode As String, ByVal key As String)
    Dim effective As String, destination As Object, label As String
    effective = EffectiveDestination(ItemPropertyText(item, MS_PROP_FOLDER_KEY), mode, key)
    label = MS_NO_CANDIDATE
    If Len(effective) > 0 Then
        Set destination = ResolveDestinationFolder(effective)
        If destination Is Nothing Then
            If mode = "FOLDER" Then Err.Raise vbObjectError + 140, , "Destination is unavailable."
            label = "(unavailable) " & effective
        Else
            label = destination.FolderPath
        End If
    End If
    SetItemProperty item, MS_PROP_MANUAL_MODE, mode, False
    SetItemProperty item, MS_PROP_MANUAL_KEY, key, False
    SetItemProperty item, MS_PROP_DESTINATION, label, True
    item.Save
    If ItemPropertyText(item, MS_PROP_MANUAL_MODE) <> mode Or ItemPropertyText(item, MS_PROP_MANUAL_KEY) <> key Then _
        Err.Raise vbObjectError + 141, , "Manual destination verification failed."
    AppendReviewTrace item.EntryID, item.Parent.StoreID, ItemPropertyText(item, MS_PROP_BATCH_ID), effective, "manual-" & LCase$(mode)
End Sub

Public Function CountPendingReviewItems(ByVal source As Object, ByVal batchID As String) As Long
    Dim item As Object
    For Each item In source.Items
        If IsMailObject(item) Then
            If ReviewBatchMatches(ItemPropertyText(item, MS_PROP_BATCH_ID), batchID) Then CountPendingReviewItems = CountPendingReviewItems + 1
        End If
    Next
End Function
