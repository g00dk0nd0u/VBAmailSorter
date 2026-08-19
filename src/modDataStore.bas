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
    Dim fso As Object
    Set stats = CreateObject("Scripting.Dictionary"): Set folders = CreateObject("Scripting.Dictionary")
    If ReadStatsFile(DataPath("model.tsv"), stats) And ReadFoldersFile(DataPath("folders.tsv"), folders) Then
        If Not PairFilesMatch(DataPath("model.tsv"), DataPath("folders.tsv")) Then GoTo TryBackup
        If Not ValidateModelData(stats, folders) Then GoTo TryBackup
        ReadModel = True
        Exit Function
    End If
TryBackup:
    stats.RemoveAll: folders.RemoveAll
    If ReadStatsFile(DataPath("model.bak"), stats) And ReadFoldersFile(DataPath("folders.bak"), folders) Then
        If Not PairFilesMatch(DataPath("model.bak"), DataPath("folders.bak")) Then Exit Function
        If Not ValidateModelData(stats, folders) Then Exit Function
        Set fso = CreateObject("Scripting.FileSystemObject")
        fso.CopyFile DataPath("model.bak"), DataPath("model.tsv"), True
        fso.CopyFile DataPath("folders.bak"), DataPath("folders.tsv"), True
        ReadModel = True
    End If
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
    Dim schema As Long, records As Long, actualRecords As Long, hasSchema As Boolean, hasRecords As Boolean
    On Error GoTo BadFile
    If Len(Dir$(path)) = 0 Then Exit Function
    Set stream = CreateObject("Scripting.FileSystemObject").OpenTextFile(path, 1, False, -1)
    Do While Not stream.AtEndOfStream
        line = stream.ReadLine
        If Left$(line, 7) = "#schema" Then
            p = Split(line, vbTab): If UBound(p) <> 1 Or Not IsNumeric(p(1)) Then GoTo BadFile
            schema = CLng(p(1)): hasSchema = True
        ElseIf Left$(line, 8) = "#records" Then
            p = Split(line, vbTab): If UBound(p) <> 1 Or Not IsNumeric(p(1)) Then GoTo BadFile
            records = CLng(p(1)): hasRecords = True
        ElseIf Len(line) > 0 And Left$(line, 1) <> "#" Then
            If Not IsValidModelRecord(line) Then GoTo BadFile
            p = Split(line, vbTab)
            stats(p(0) & vbTab & p(1) & vbTab & p(2)) = CDbl(p(3))
            actualRecords = actualRecords + 1
        End If
    Loop
    stream.Close
    ReadStatsFile = hasSchema And hasRecords And IsValidModelMetadata(schema, records, actualRecords, stats.Count)
    If Not ReadStatsFile Then stats.RemoveAll
    Exit Function
BadFile:
    On Error Resume Next: stream.Close
    stats.RemoveAll
End Function

Private Function ReadFoldersFile(ByVal path As String, ByVal folders As Object) As Boolean
    Dim stream As Object, line As String, p() As String
    Dim schema As Long, records As Long, actualRecords As Long, hasSchema As Boolean, hasRecords As Boolean
    On Error GoTo BadFile
    If Len(Dir$(path)) = 0 Then Exit Function
    Set stream = CreateObject("Scripting.FileSystemObject").OpenTextFile(path, 1, False, -1)
    Do While Not stream.AtEndOfStream
        line = stream.ReadLine
        If Left$(line, 7) = "#schema" Then
            p = Split(line, vbTab): If UBound(p) <> 1 Or Not IsNumeric(p(1)) Then GoTo BadFile
            schema = CLng(p(1)): hasSchema = True
        ElseIf Left$(line, 8) = "#records" Then
            p = Split(line, vbTab): If UBound(p) <> 1 Or Not IsNumeric(p(1)) Then GoTo BadFile
            records = CLng(p(1)): hasRecords = True
        ElseIf Len(line) > 0 And Left$(line, 1) <> "#" Then
            p = Split(line, vbTab): If UBound(p) <> 2 Then GoTo BadFile
            If Len(p(0)) = 0 Or Len(p(1)) = 0 Or Len(p(2)) = 0 Then GoTo BadFile
            folders(FolderKey(p(0), p(1))) = p(2)
            actualRecords = actualRecords + 1
        End If
    Loop
    stream.Close
    ReadFoldersFile = hasSchema And hasRecords And IsValidModelMetadata(schema, records, actualRecords, folders.Count)
    If Not ReadFoldersFile Then folders.RemoveAll
    Exit Function
BadFile:
    On Error Resume Next: stream.Close
    folders.RemoveAll
End Function

Public Function PairIdsMatch(ByVal modelPairID As String, ByVal folderPairID As String) As Boolean
    PairIdsMatch = (Len(modelPairID) > 0 And Len(folderPairID) > 0 And modelPairID = folderPairID)
End Function

Public Function ValidateModelData(ByVal stats As Object, ByVal folders As Object) As Boolean
    Dim key As Variant, parts() As String
    For Each key In stats.Keys
        parts = Split(CStr(key), vbTab)
        If UBound(parts) <> 2 Or Len(parts(2)) = 0 Or Not folders.Exists(parts(2)) Then Exit Function
    Next
    ValidateModelData = True
End Function

Public Function IsValidModelMetadata(ByVal schema As Long, ByVal expectedRecords As Long, ByVal actualRecords As Long, ByVal uniqueRecords As Long) As Boolean
    IsValidModelMetadata = (schema = MS_MODEL_SCHEMA And expectedRecords >= 0 And expectedRecords = actualRecords And actualRecords = uniqueRecords)
End Function

Private Function PairFilesMatch(ByVal modelPath As String, ByVal folderPath As String) As Boolean
    PairFilesMatch = PairIdsMatch(ReadPairID(modelPath), ReadPairID(folderPath))
End Function

Private Function ReadPairID(ByVal path As String) As String
    Dim stream As Object, line As String, parts() As String
    On Error GoTo Nope
    Set stream = CreateObject("Scripting.FileSystemObject").OpenTextFile(path, 1, False, -1)
    If Not stream.AtEndOfStream Then line = stream.ReadLine
    stream.Close
    parts = Split(line, vbTab)
    If UBound(parts) = 1 And parts(0) = "#pair" Then ReadPairID = parts(1)
Nope:
End Function

Public Sub SafeWriteModel(ByVal stats As Object, ByVal folders As Object, Optional ByVal updateRefreshTime As Boolean = True)
    Dim checkedStats As Object, checkedFolders As Object, pairID As String
    EnsureDataDirectory
    pairID = Format$(Now, "yyyymmddhhnnss") & CStr(CLng(Timer * 100))
    On Error GoTo Failed
    WriteStats DataPath("model.tmp"), stats, pairID
    WriteFolders DataPath("folders.tmp"), folders, pairID
    Set checkedStats = CreateObject("Scripting.Dictionary")
    Set checkedFolders = CreateObject("Scripting.Dictionary")
    If Not ReadStatsFile(DataPath("model.tmp"), checkedStats) Then Err.Raise vbObjectError + 210, , "Temporary model validation failed"
    If Not ReadFoldersFile(DataPath("folders.tmp"), checkedFolders) Then Err.Raise vbObjectError + 211, , "Temporary folder validation failed"
    If Not PairFilesMatch(DataPath("model.tmp"), DataPath("folders.tmp")) Then Err.Raise vbObjectError + 213, , "Temporary model pair mismatch"
    If Not ValidateModelData(checkedStats, checkedFolders) Then Err.Raise vbObjectError + 214, , "Temporary model folder validation failed"
    BackupCurrentModel
    On Error GoTo RollBack
    ReplaceFile DataPath("model.tmp"), DataPath("model.tsv")
    ReplaceFile DataPath("folders.tmp"), DataPath("folders.tsv")
    If updateRefreshTime Then WriteState Now
    Exit Sub
RollBack:
    RestoreModelBackup
Failed:
    On Error Resume Next
    If Len(Dir$(DataPath("model.tmp"))) > 0 Then Kill DataPath("model.tmp")
    If Len(Dir$(DataPath("folders.tmp"))) > 0 Then Kill DataPath("folders.tmp")
    On Error GoTo 0
    Err.Raise vbObjectError + 212, MS_APP_NAME, "The previous model was retained because saving failed."
End Sub

Private Sub BackupCurrentModel()
    Dim fso As Object: Set fso = CreateObject("Scripting.FileSystemObject")
    If HasCompleteModelPair(Len(Dir$(DataPath("model.tsv"))) > 0, Len(Dir$(DataPath("folders.tsv"))) > 0) Then
        If PairFilesMatch(DataPath("model.tsv"), DataPath("folders.tsv")) Then
            fso.CopyFile DataPath("model.tsv"), DataPath("model.bak"), True
            fso.CopyFile DataPath("folders.tsv"), DataPath("folders.bak"), True
        End If
    ElseIf Not HasCompleteModelPair(Len(Dir$(DataPath("model.bak"))) > 0, Len(Dir$(DataPath("folders.bak"))) > 0) Then
        If Len(Dir$(DataPath("model.bak"))) > 0 Then Kill DataPath("model.bak")
        If Len(Dir$(DataPath("folders.bak"))) > 0 Then Kill DataPath("folders.bak")
    End If
End Sub

Public Function HasCompleteModelPair(ByVal modelExists As Boolean, ByVal foldersExist As Boolean) As Boolean
    HasCompleteModelPair = modelExists And foldersExist
End Function

Private Sub RestoreModelBackup()
    Dim fso As Object: Set fso = CreateObject("Scripting.FileSystemObject")
    On Error Resume Next
    If Len(Dir$(DataPath("model.bak"))) > 0 Then fso.CopyFile DataPath("model.bak"), DataPath("model.tsv"), True ElseIf Len(Dir$(DataPath("model.tsv"))) > 0 Then Kill DataPath("model.tsv")
    If Len(Dir$(DataPath("folders.bak"))) > 0 Then fso.CopyFile DataPath("folders.bak"), DataPath("folders.tsv"), True ElseIf Len(Dir$(DataPath("folders.tsv"))) > 0 Then Kill DataPath("folders.tsv")
    On Error GoTo 0
End Sub

Private Sub WriteStats(ByVal path As String, ByVal stats As Object, ByVal pairID As String)
    Dim stream As Object, key As Variant, p() As String
    Set stream = CreateObject("Scripting.FileSystemObject").CreateTextFile(path, True, True)
    stream.WriteLine "#pair" & vbTab & pairID
    stream.WriteLine "#schema" & vbTab & CStr(MS_MODEL_SCHEMA)
    stream.WriteLine "#records" & vbTab & CStr(stats.Count)
    stream.WriteLine "#feature" & vbTab & "value" & vbTab & "folder-key" & vbTab & "weighted-count"
    For Each key In stats.Keys
        p = Split(CStr(key), vbTab)
        stream.WriteLine p(0) & vbTab & p(1) & vbTab & p(2) & vbTab & CStr(stats(key))
    Next
    stream.Close
End Sub

Private Sub WriteFolders(ByVal path As String, ByVal folders As Object, ByVal pairID As String)
    Dim stream As Object, key As Variant, sid As String, eid As String
    Set stream = CreateObject("Scripting.FileSystemObject").CreateTextFile(path, True, True)
    stream.WriteLine "#pair" & vbTab & pairID
    stream.WriteLine "#schema" & vbTab & CStr(MS_MODEL_SCHEMA)
    stream.WriteLine "#records" & vbTab & CStr(folders.Count)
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
