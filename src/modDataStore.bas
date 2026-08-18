Attribute VB_Name = "modDataStore"
Option Explicit

Public Function DataDirectory() As String
    Dim base As String
    base = Environ$("LOCALAPPDATA")
    If Len(base) = 0 Then base = Environ$("TEMP")
    DataDirectory = base & "\" & MS_APP_NAME
End Function

Public Sub EnsureDataDirectory()
    If Len(Dir$(DataDirectory(), vbDirectory)) = 0 Then MkDir DataDirectory()
End Sub

Public Function DataPath(ByVal fileName As String) As String
    EnsureDataDirectory
    DataPath = DataDirectory() & "\" & fileName
End Function

Public Function ReadModel(ByRef stats As Object, ByRef folders As Object) As Boolean
    Set stats = CreateObject("Scripting.Dictionary"): Set folders = CreateObject("Scripting.Dictionary")
    ReadModel = ReadStatsFile(DataPath("model.tsv"), stats) And ReadFoldersFile(DataPath("folders.tsv"), folders)
End Function

Public Function IsValidModelRecord(ByVal line As String) As Boolean
    Dim p() As String
    p = Split(line, vbTab)
    If UBound(p) <> 3 Then Exit Function
    If Len(p(0)) = 0 Or Len(p(1)) = 0 Or Len(p(2)) = 0 Then Exit Function
    If Not IsNumeric(p(3)) Then Exit Function
    IsValidModelRecord = (CDbl(p(3)) >= 0)
End Function

Private Function ReadStatsFile(ByVal path As String, ByVal stats As Object) As Boolean
    Dim stream As Object, line As String, p() As String
    On Error GoTo BadFile
    If Len(Dir$(path)) = 0 Then Exit Function
    Set stream = CreateObject("Scripting.FileSystemObject").OpenTextFile(path, 1, False, -1)
    Do While Not stream.AtEndOfStream
        line = stream.ReadLine
        If Len(line) > 0 And Left$(line, 1) <> "#" Then
            If Not IsValidModelRecord(line) Then GoTo BadFile
            p = Split(line, vbTab)
            stats(p(0) & vbTab & p(1) & vbTab & p(2)) = CDbl(p(3))
        End If
    Loop
    stream.Close: ReadStatsFile = True: Exit Function
BadFile:
    On Error Resume Next: stream.Close
    stats.RemoveAll
End Function

Private Function ReadFoldersFile(ByVal path As String, ByVal folders As Object) As Boolean
    Dim stream As Object, line As String, p() As String
    On Error GoTo BadFile
    If Len(Dir$(path)) = 0 Then Exit Function
    Set stream = CreateObject("Scripting.FileSystemObject").OpenTextFile(path, 1, False, -1)
    Do While Not stream.AtEndOfStream
        line = stream.ReadLine
        If Len(line) > 0 Then
            p = Split(line, vbTab): If UBound(p) <> 2 Then GoTo BadFile
            folders(FolderKey(p(0), p(1))) = p(2)
        End If
    Loop
    stream.Close: ReadFoldersFile = True: Exit Function
BadFile:
    On Error Resume Next: stream.Close
    folders.RemoveAll
End Function

Public Sub SafeWriteModel(ByVal stats As Object, ByVal folders As Object, Optional ByVal updateRefreshTime As Boolean = True)
    EnsureDataDirectory
    WriteStats DataPath("model.tmp"), stats
    WriteFolders DataPath("folders.tmp"), folders
    ReplaceFile DataPath("model.tmp"), DataPath("model.tsv")
    ReplaceFile DataPath("folders.tmp"), DataPath("folders.tsv")
    If updateRefreshTime Then WriteState Now
End Sub

Private Sub WriteStats(ByVal path As String, ByVal stats As Object)
    Dim stream As Object, key As Variant, p() As String
    Set stream = CreateObject("Scripting.FileSystemObject").CreateTextFile(path, True, True)
    stream.WriteLine "#feature" & vbTab & "value" & vbTab & "folder-key" & vbTab & "weighted-count"
    For Each key In stats.Keys
        p = Split(CStr(key), vbTab)
        stream.WriteLine p(0) & vbTab & p(1) & vbTab & p(2) & vbTab & CStr(stats(key))
    Next
    stream.Close
End Sub

Private Sub WriteFolders(ByVal path As String, ByVal folders As Object)
    Dim stream As Object, key As Variant, sid As String, eid As String
    Set stream = CreateObject("Scripting.FileSystemObject").CreateTextFile(path, True, True)
    For Each key In folders.Keys
        SplitFolderKey CStr(key), sid, eid
        stream.WriteLine sid & vbTab & eid & vbTab & SanitizeField(CStr(folders(key)))
    Next
    stream.Close
End Sub

Private Sub ReplaceFile(ByVal source As String, ByVal target As String)
    If Len(Dir$(target)) > 0 Then Kill target
    Name source As target
End Sub

Public Sub WriteState(ByVal refreshedAt As Date)
    Dim stream As Object
    Set stream = CreateObject("Scripting.FileSystemObject").CreateTextFile(DataPath("state.tsv"), True, True)
    stream.WriteLine "model_refreshed" & vbTab & Format$(refreshedAt, "yyyy-mm-dd hh:nn:ss")
    stream.Close
End Sub

Public Function ModelRefreshedAt() As Date
    Dim stream As Object, line As String, p() As String
    On Error GoTo Nope
    If Len(Dir$(DataPath("state.tsv"))) = 0 Then Exit Function
    Set stream = CreateObject("Scripting.FileSystemObject").OpenTextFile(DataPath("state.tsv"), 1, False, -1)
    If Not stream.AtEndOfStream Then line = stream.ReadLine
    stream.Close: p = Split(line, vbTab)
    If UBound(p) = 1 And IsDate(p(1)) Then ModelRefreshedAt = CDate(p(1))
Nope:
End Function

Public Function ModelIsStale(ByVal refreshedAt As Date, ByVal atTime As Date) As Boolean
    If refreshedAt = 0 Then ModelIsStale = True Else ModelIsStale = (DateDiff("n", refreshedAt, atTime) >= MS_REFRESH_HOURS * 60#)
End Function

Public Sub AppendFeedback(ByVal actionName As String, ByVal mail As clsMailRecord, ByVal positiveKey As String, ByVal negativeKeys As String)
    Dim stream As Object
    Set stream = CreateObject("Scripting.FileSystemObject").OpenTextFile(DataPath("feedback.tsv"), 8, True, -1)
    stream.WriteLine Format$(Now, "yyyy-mm-dd hh:nn:ss") & vbTab & actionName & vbTab & SanitizeField(mail.EntryID) & vbTab & SanitizeField(positiveKey) & vbTab & SanitizeField(negativeKeys)
    stream.Close
End Sub

Public Function SanitizeField(ByVal value As String) As String
    SanitizeField = Replace(Replace(Replace(value, vbTab, " "), vbCr, " "), vbLf, " ")
End Function
