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

Public Function BuildFolderLabels(ByVal folders As Object) As Object
    Dim labels As Object, used As Object, key As Variant, other As Variant
    Dim depth As Long, candidate As String, collision As Boolean, baseCandidate As String, suffix As Long
    Set labels = CreateObject("Scripting.Dictionary"): Set used = CreateObject("Scripting.Dictionary")
    For Each key In folders.Keys
        depth = 1
        Do
            candidate = FolderPathSuffix(CStr(folders(key)), depth)
            collision = False
            For Each other In folders.Keys
                If CStr(other) <> CStr(key) Then
                    If StrComp(FolderPathSuffix(CStr(folders(other)), depth), candidate, vbTextCompare) = 0 Then collision = True: Exit For
                End If
            Next
            If Not collision Or depth >= FolderPathPartCount(CStr(folders(key))) Then Exit Do
            depth = depth + 1
        Loop
        baseCandidate = candidate: suffix = 2
        Do While used.Exists(LCase$(candidate))
            candidate = baseCandidate & " (" & CStr(suffix) & ")": suffix = suffix + 1
        Loop
        used.Add LCase$(candidate), True
        labels.Add CStr(key), candidate
    Next
    Set BuildFolderLabels = labels
End Function

Public Function FolderPathSuffix(ByVal fullPath As String, ByVal depth As Long) As String
    Dim parts() As String, i As Long, used As Long, result As String, part As String
    parts = Split(Replace(fullPath, "/", "\"), "\")
    For i = UBound(parts) To LBound(parts) Step -1
        part = Trim$(parts(i))
        If Len(part) > 0 Then
            If Len(result) = 0 Then result = part Else result = part & "\" & result
            used = used + 1
            If used >= depth Then Exit For
        End If
    Next
    FolderPathSuffix = result
End Function

Private Function FolderPathPartCount(ByVal fullPath As String) As Long
    Dim parts() As String, i As Long
    parts = Split(Replace(fullPath, "/", "\"), "\")
    For i = LBound(parts) To UBound(parts)
        If Len(Trim$(parts(i))) > 0 Then FolderPathPartCount = FolderPathPartCount + 1
    Next
End Function

Public Function CompactLabel(ByVal value As String, ByVal maxLength As Long) As String
    If Len(value) > maxLength Then CompactLabel = Left$(value, maxLength - 1) & ChrW$(8230) Else CompactLabel = value
End Function
