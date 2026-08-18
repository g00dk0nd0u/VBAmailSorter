Attribute VB_Name = "modFolderResolver"
Option Explicit

Public Function FolderKey(ByVal storeID As String, ByVal entryID As String) As String
    FolderKey = storeID & "|" & entryID
End Function

Public Sub SplitFolderKey(ByVal key As String, ByRef storeID As String, ByRef entryID As String)
    Dim p As Long: p = InStr(key, "|")
    If p > 0 Then storeID = Left$(key, p - 1): entryID = Mid$(key, p + 1)
End Sub

Public Function ResolveFolder(ByVal key As String) As Object
    Dim sid As String, eid As String
    SplitFolderKey key, sid, eid
    If Len(sid) = 0 Or Len(eid) = 0 Then Exit Function
    On Error Resume Next
    Set ResolveFolder = Application.Session.GetFolderFromID(eid, sid)
    On Error GoTo 0
End Function

Public Function CompactFolderName(ByVal fullPath As String) As String
    Dim parts() As String, s As String
    parts = Split(Replace(fullPath, "/", "\"), "\")
    s = parts(UBound(parts))
    If Len(s) > 18 Then s = Left$(s, 17) & ChrW$(8230)
    CompactFolderName = s
End Function

Public Function FolderDisplayPath(ByVal key As String, ByVal folders As Object) As String
    If folders.Exists(key) Then FolderDisplayPath = CStr(folders(key)) Else FolderDisplayPath = "(unavailable)"
End Function
