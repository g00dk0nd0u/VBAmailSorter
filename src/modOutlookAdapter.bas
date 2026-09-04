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

Public Sub MoveMailItem(ByVal item As Object, ByVal destination As Object)
    item.Move destination
End Sub

Public Sub WritePredictionProperties(ByVal item As Object, ByVal batchID As String, ByVal folderKey As String, ByVal displayValue As String)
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
