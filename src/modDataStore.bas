Attribute VB_Name = "modDataStore"
Option Explicit
Option Private Module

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

Public Function ReadModel(ByRef stats As Object, ByRef folders As Object, Optional ByRef restoredBackup As Boolean = False) As Boolean
    Dim fso As Object
    restoredBackup = False
    If TryReadValidatedModelPair(DataPath("model.tsv"), DataPath("folders.tsv"), stats, folders) Then
        ReadModel = True
        Exit Function
    End If
    If TryReadValidatedModelPair(DataPath("model.bak"), DataPath("folders.bak"), stats, folders) Then
        Set fso = CreateObject("Scripting.FileSystemObject")
        fso.CopyFile DataPath("model.bak"), DataPath("model.tsv"), True
        fso.CopyFile DataPath("folders.bak"), DataPath("folders.tsv"), True
        restoredBackup = True
        ReadModel = True
    End If
End Function

Private Function TryReadValidatedModelPair(ByVal modelPath As String, ByVal foldersPath As String, ByRef stats As Object, ByRef folders As Object) As Boolean
    Dim modelParsed As Boolean, foldersParsed As Boolean, pairMatches As Boolean, keysResolve As Boolean
    Set stats = CreateObject("Scripting.Dictionary"): Set folders = CreateObject("Scripting.Dictionary")
    modelParsed = ReadStatsFile(modelPath, stats)
    foldersParsed = ReadFoldersFile(foldersPath, folders)
    If modelParsed And foldersParsed Then
        pairMatches = PairFilesMatch(modelPath, foldersPath)
        keysResolve = ModelFolderKeysResolve(stats, folders)
    End If
    TryReadValidatedModelPair = IsValidatedModelPair(modelParsed, foldersParsed, pairMatches, keysResolve)
    If Not TryReadValidatedModelPair Then stats.RemoveAll: folders.RemoveAll
End Function

Public Function IsValidatedModelPair(ByVal modelParsed As Boolean, ByVal foldersParsed As Boolean, ByVal pairMatches As Boolean, ByVal keysResolve As Boolean) As Boolean
    IsValidatedModelPair = modelParsed And foldersParsed And pairMatches And keysResolve
End Function

Public Function CanStageBackupCandidate(ByVal currentPairValid As Boolean) As Boolean
    CanStageBackupCandidate = currentPairValid
End Function

Public Function CanPromoteBackupCandidate(ByVal currentPairValid As Boolean, ByVal stagedPairValid As Boolean) As Boolean
    CanPromoteBackupCandidate = currentPairValid And stagedPairValid
End Function

Public Function BackupFailurePreservesOldPair(ByVal oldAuthoritativePairValid As Boolean, ByVal rollbackPairValid As Boolean, ByVal promotionStarted As Boolean) As Boolean
    If promotionStarted Then
        BackupFailurePreservesOldPair = rollbackPairValid
    Else
        BackupFailurePreservesOldPair = oldAuthoritativePairValid
    End If
End Function

Public Function RollbackPairMustRemain(ByVal rollbackPairValid As Boolean, ByVal authoritativePairValid As Boolean) As Boolean
    RollbackPairMustRemain = rollbackPairValid And Not authoritativePairValid
End Function

Public Function ModelFolderKeysResolve(ByVal stats As Object, ByVal folders As Object) As Boolean
    Dim key As Variant, parts() As String
    For Each key In stats.Keys
        parts = Split(CStr(key), vbTab)
        If UBound(parts) <> 2 Then Exit Function
        If Not folders.Exists(parts(2)) Then Exit Function
    Next
    ModelFolderKeysResolve = True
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
    Dim stream As Object, line As String, p() As String, sawPair As Boolean, sawSchema As Boolean
    On Error GoTo BadFile
    If Len(Dir$(path)) = 0 Then Exit Function
    Set stream = CreateObject("Scripting.FileSystemObject").OpenTextFile(path, 1, False, -1)
    Do While Not stream.AtEndOfStream
        line = stream.ReadLine
        If Left$(line, 6) = "#pair" & vbTab And Len(Mid$(line, 7)) > 0 Then
            sawPair = True
        ElseIf line = "#feature" & vbTab & "value" & vbTab & "folder-key" & vbTab & "weighted-count" Then
            sawSchema = True
        ElseIf Len(line) > 0 And Left$(line, 1) <> "#" Then
            If Not IsValidModelRecord(line) Then GoTo BadFile
            p = Split(line, vbTab)
            stats(p(0) & vbTab & p(1) & vbTab & p(2)) = CDbl(p(3))
        End If
    Loop
    stream.Close: ReadStatsFile = HasValidStatsStructure(sawPair, sawSchema): Exit Function
BadFile:
    On Error Resume Next: stream.Close
    stats.RemoveAll
End Function

Public Function HasValidStatsStructure(ByVal hasNonEmptyPairID As Boolean, ByVal hasSchemaHeader As Boolean) As Boolean
    HasValidStatsStructure = hasNonEmptyPairID And hasSchemaHeader
End Function

Private Function ReadFoldersFile(ByVal path As String, ByVal folders As Object) As Boolean
    Dim stream As Object, line As String, p() As String, sawPair As Boolean
    On Error GoTo BadFile
    If Len(Dir$(path)) = 0 Then Exit Function
    Set stream = CreateObject("Scripting.FileSystemObject").OpenTextFile(path, 1, False, -1)
    Do While Not stream.AtEndOfStream
        line = stream.ReadLine
        If Left$(line, 6) = "#pair" & vbTab And Len(Mid$(line, 7)) > 0 Then
            sawPair = True
        ElseIf Len(line) > 0 And Left$(line, 1) <> "#" Then
            p = Split(line, vbTab): If UBound(p) <> 2 Then GoTo BadFile
            If Len(p(0)) = 0 Or Len(p(1)) = 0 Or Len(p(2)) = 0 Then GoTo BadFile
            folders(FolderKey(p(0), p(1))) = p(2)
        End If
    Loop
    stream.Close: ReadFoldersFile = sawPair: Exit Function
BadFile:
    On Error Resume Next: stream.Close
    folders.RemoveAll
End Function

Public Function PairIdsMatch(ByVal modelPairID As String, ByVal folderPairID As String) As Boolean
    PairIdsMatch = (Len(modelPairID) > 0 And modelPairID = folderPairID)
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

Public Sub SafeWriteModel(ByVal stats As Object, ByVal folders As Object, Optional ByVal updateRefreshTime As Boolean = True, Optional ByVal sourceStoreID As String = "", Optional ByVal sourceEntryID As String = "")
    Dim checkedStats As Object, checkedFolders As Object, pairID As String
    EnsureDataDirectory
    pairID = Format$(Now, "yyyymmddhhnnss") & CStr(CLng(Timer * 100))
    On Error GoTo Failed
    WriteStats DataPath("model.tmp"), stats, pairID
    WriteFolders DataPath("folders.tmp"), folders, pairID
    If Not TryReadValidatedModelPair(DataPath("model.tmp"), DataPath("folders.tmp"), checkedStats, checkedFolders) Then Err.Raise vbObjectError + 210, , "Temporary model pair validation failed"
    BackupCurrentModel
    On Error GoTo RollBack
    ReplaceFile DataPath("model.tmp"), DataPath("model.tsv")
    ReplaceFile DataPath("folders.tmp"), DataPath("folders.tsv")
    If updateRefreshTime Then WriteState Now, sourceStoreID, sourceEntryID, MS_PREDICTOR_VERSION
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
    Dim fso As Object, stats As Object, folders As Object, checkedStats As Object, checkedFolders As Object
    Dim oldStats As Object, oldFolders As Object, hadValidBackup As Boolean, authoritativeBackupValid As Boolean
    Dim preserveRollbackPair As Boolean
    Set fso = CreateObject("Scripting.FileSystemObject")
    On Error GoTo Failed
    CleanupBackupWorkFiles False
    If TryReadValidatedModelPair(DataPath("model.bak.old"), DataPath("folders.bak.old"), oldStats, oldFolders) Then
        authoritativeBackupValid = TryReadValidatedModelPair(DataPath("model.bak"), DataPath("folders.bak"), checkedStats, checkedFolders)
        preserveRollbackPair = RollbackPairMustRemain(True, authoritativeBackupValid)
        If Not authoritativeBackupValid Then
            If Not RestoreStagedBackupPair Then Err.Raise vbObjectError + 220, , "Previous backup rollback could not be restored"
        End If
        preserveRollbackPair = False
    End If
    CleanupBackupWorkFiles True

    If Not TryReadValidatedModelPair(DataPath("model.tsv"), DataPath("folders.tsv"), stats, folders) Then
        If Not TryReadValidatedModelPair(DataPath("model.bak"), DataPath("folders.bak"), oldStats, oldFolders) Then DeleteBackupPair
        CleanupBackupWorkFiles True
        Exit Sub
    End If

    fso.CopyFile DataPath("model.tsv"), DataPath("model.bak.tmp"), True
    fso.CopyFile DataPath("folders.tsv"), DataPath("folders.bak.tmp"), True
    If Not TryReadValidatedModelPair(DataPath("model.bak.tmp"), DataPath("folders.bak.tmp"), checkedStats, checkedFolders) Then Err.Raise vbObjectError + 215, , "Staged backup pair validation failed"

    hadValidBackup = TryReadValidatedModelPair(DataPath("model.bak"), DataPath("folders.bak"), oldStats, oldFolders)
    If hadValidBackup Then
        fso.CopyFile DataPath("model.bak"), DataPath("model.bak.old"), True
        fso.CopyFile DataPath("folders.bak"), DataPath("folders.bak.old"), True
        If Not TryReadValidatedModelPair(DataPath("model.bak.old"), DataPath("folders.bak.old"), oldStats, oldFolders) Then Err.Raise vbObjectError + 216, , "Backup rollback pair validation failed"
        preserveRollbackPair = True
    Else
        DeleteBackupPair
    End If

    On Error GoTo PromotionFailed
    fso.CopyFile DataPath("model.bak.tmp"), DataPath("model.bak"), True
    fso.CopyFile DataPath("folders.bak.tmp"), DataPath("folders.bak"), True
    If Not TryReadValidatedModelPair(DataPath("model.bak"), DataPath("folders.bak"), checkedStats, checkedFolders) Then Err.Raise vbObjectError + 217, , "Promoted backup pair validation failed"
    preserveRollbackPair = False
    CleanupBackupWorkFiles True
    Exit Sub

PromotionFailed:
    If hadValidBackup Then
        If RestoreStagedBackupPair Then
            preserveRollbackPair = False
            CleanupBackupWorkFiles True
        Else
            CleanupBackupWorkFiles False
        End If
    Else
        DeleteBackupPair
        CleanupBackupWorkFiles True
    End If
    Err.Raise vbObjectError + 218, MS_APP_NAME, "Backup promotion failed."
Failed:
    CleanupBackupWorkFiles Not preserveRollbackPair
    Err.Raise vbObjectError + 219, MS_APP_NAME, "Backup staging failed."
End Sub

Private Function RestoreStagedBackupPair() As Boolean
    Dim fso As Object, stats As Object, folders As Object
    On Error GoTo RestoreFailed
    Set fso = CreateObject("Scripting.FileSystemObject")
    fso.CopyFile DataPath("model.bak.old"), DataPath("model.bak"), True
    fso.CopyFile DataPath("folders.bak.old"), DataPath("folders.bak"), True
    RestoreStagedBackupPair = TryReadValidatedModelPair(DataPath("model.bak"), DataPath("folders.bak"), stats, folders)
    If RestoreStagedBackupPair Then Exit Function
RestoreFailed:
    DeleteBackupPair
End Function

Private Sub DeleteBackupPair()
    On Error Resume Next
    If Len(Dir$(DataPath("model.bak"))) > 0 Then Kill DataPath("model.bak")
    If Len(Dir$(DataPath("folders.bak"))) > 0 Then Kill DataPath("folders.bak")
    On Error GoTo 0
End Sub

Private Sub CleanupBackupWorkFiles(ByVal includeRollbackPair As Boolean)
    On Error Resume Next
    If Len(Dir$(DataPath("model.bak.tmp"))) > 0 Then Kill DataPath("model.bak.tmp")
    If Len(Dir$(DataPath("folders.bak.tmp"))) > 0 Then Kill DataPath("folders.bak.tmp")
    If includeRollbackPair Then
        If Len(Dir$(DataPath("model.bak.old"))) > 0 Then Kill DataPath("model.bak.old")
        If Len(Dir$(DataPath("folders.bak.old"))) > 0 Then Kill DataPath("folders.bak.old")
    End If
    On Error GoTo 0
End Sub

Public Function HasCompleteModelPair(ByVal modelExists As Boolean, ByVal foldersExist As Boolean) As Boolean
    HasCompleteModelPair = modelExists And foldersExist
End Function

Private Sub RestoreModelBackup()
    Dim fso As Object, stats As Object, folders As Object: Set fso = CreateObject("Scripting.FileSystemObject")
    On Error Resume Next
    If TryReadValidatedModelPair(DataPath("model.bak"), DataPath("folders.bak"), stats, folders) Then
        fso.CopyFile DataPath("model.bak"), DataPath("model.tsv"), True
        fso.CopyFile DataPath("folders.bak"), DataPath("folders.tsv"), True
    Else
        If Len(Dir$(DataPath("model.tsv"))) > 0 Then Kill DataPath("model.tsv")
        If Len(Dir$(DataPath("folders.tsv"))) > 0 Then Kill DataPath("folders.tsv")
    End If
    On Error GoTo 0
End Sub

Private Sub WriteStats(ByVal path As String, ByVal stats As Object, ByVal pairID As String)
    Dim stream As Object, key As Variant, p() As String
    Set stream = CreateObject("Scripting.FileSystemObject").CreateTextFile(path, True, True)
    stream.WriteLine "#pair" & vbTab & pairID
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

Public Sub WriteState(ByVal refreshedAt As Date, ByVal sourceStoreID As String, ByVal sourceEntryID As String, ByVal predictorVersion As String)
    Dim stream As Object
    Set stream = CreateObject("Scripting.FileSystemObject").CreateTextFile(DataPath("state.tsv"), True, True)
    stream.WriteLine "model_refreshed" & vbTab & Format$(refreshedAt, "yyyy-mm-dd hh:nn:ss")
    stream.WriteLine "source_store_id" & vbTab & SanitizeField(sourceStoreID)
    stream.WriteLine "source_entry_id" & vbTab & SanitizeField(sourceEntryID)
    stream.WriteLine "predictor_version" & vbTab & SanitizeField(predictorVersion)
    stream.Close
End Sub

Public Function ModelRefreshedAt() As Date
    Dim refreshedAt As Date, sourceStoreID As String, sourceEntryID As String, predictorVersion As String
    If ReadModelState(refreshedAt, sourceStoreID, sourceEntryID, predictorVersion) Then ModelRefreshedAt = refreshedAt
End Function

Public Function ModelMatchesSource(ByVal expectedStoreID As String, ByVal expectedEntryID As String, ByVal atTime As Date) As Boolean
    Dim refreshedAt As Date, sourceStoreID As String, sourceEntryID As String, predictorVersion As String
    If Not ReadModelState(refreshedAt, sourceStoreID, sourceEntryID, predictorVersion) Then Exit Function
    ModelMatchesSource = ModelMetadataMatches(refreshedAt, sourceStoreID, sourceEntryID, predictorVersion, expectedStoreID, expectedEntryID, atTime)
End Function

Public Function ModelMetadataMatches(ByVal refreshedAt As Date, ByVal sourceStoreID As String, ByVal sourceEntryID As String, ByVal predictorVersion As String, ByVal expectedStoreID As String, ByVal expectedEntryID As String, ByVal atTime As Date) As Boolean
    If ModelIsStale(refreshedAt, atTime) Then Exit Function
    If sourceStoreID <> expectedStoreID Then Exit Function
    If sourceEntryID <> expectedEntryID Then Exit Function
    If predictorVersion <> MS_PREDICTOR_VERSION Then Exit Function
    ModelMetadataMatches = True
End Function

Public Function ReadModelState(ByRef refreshedAt As Date, ByRef sourceStoreID As String, ByRef sourceEntryID As String, ByRef predictorVersion As String) As Boolean
    Dim stream As Object, line As String, p() As String, seen As Object
    On Error GoTo Nope
    If Len(Dir$(DataPath("state.tsv"))) = 0 Then Exit Function
    Set seen = CreateObject("Scripting.Dictionary")
    Set stream = CreateObject("Scripting.FileSystemObject").OpenTextFile(DataPath("state.tsv"), 1, False, -1)
    Do While Not stream.AtEndOfStream
        line = stream.ReadLine: p = Split(line, vbTab)
        If UBound(p) <> 1 Then GoTo Nope
        If seen.Exists(p(0)) Then GoTo Nope
        seen.Add p(0), True
        Select Case p(0)
            Case "model_refreshed": If IsDate(p(1)) Then refreshedAt = CDate(p(1)) Else GoTo Nope
            Case "source_store_id": sourceStoreID = p(1)
            Case "source_entry_id": sourceEntryID = p(1)
            Case "predictor_version": predictorVersion = p(1)
            Case Else: GoTo Nope
        End Select
    Loop
    stream.Close
    If refreshedAt = 0 Then Exit Function
    If Len(sourceStoreID) = 0 Then Exit Function
    If Len(sourceEntryID) = 0 Then Exit Function
    If Len(predictorVersion) = 0 Then Exit Function
    ReadModelState = True
Nope:
    On Error Resume Next: stream.Close
End Function

Public Sub StartDecisionTrace()
    Dim stream As Object
    On Error GoTo Failed
    Set stream = CreateObject("Scripting.FileSystemObject").CreateTextFile(DataPath("decision_trace.tsv"), True, True)
    stream.WriteLine "EntryID" & vbTab & "StoreID" & vbTab & "BatchID" & vbTab & "predicted_folder" & vbTab & "best_score" & vbTab & "second_score" & vbTab & "content" & vbTab & "people" & vbTab & "prior" & vbTab & "decision_reason"
    stream.Close
Failed:
End Sub

Public Sub AppendDecisionTrace(ByVal mail As clsMailRecord, ByVal predictedFolder As String)
    Dim stream As Object, p As clsPrediction
    On Error GoTo Failed
    Set p = mail.Prediction
    Set stream = CreateObject("Scripting.FileSystemObject").OpenTextFile(DataPath("decision_trace.tsv"), 8, True, -1)
    stream.WriteLine SanitizeField(mail.EntryID) & vbTab & SanitizeField(mail.StoreID) & vbTab & SanitizeField(mail.SorterBatchID) & vbTab & SanitizeField(predictedFolder) & vbTab & CStr(p.BestScore) & vbTab & CStr(p.SecondScore) & vbTab & CStr(p.ContentContribution) & vbTab & CStr(p.PeopleContribution) & vbTab & CStr(p.PriorContribution) & vbTab & p.DecisionReason
    stream.Close
Failed:
End Sub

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

Public Sub AppendReviewTrace(ByVal entryID As String, ByVal storeID As String, ByVal batchID As String, ByVal key As String, ByVal reason As String)
    Dim stream As Object
    On Error GoTo Failed
    Set stream = CreateObject("Scripting.FileSystemObject").OpenTextFile(DataPath("decision_trace.tsv"), 8, True, -1)
    stream.WriteLine SanitizeField(entryID) & vbTab & SanitizeField(storeID) & vbTab & SanitizeField(batchID) & vbTab & SanitizeField(key) & _
        vbTab & "0" & vbTab & "0" & vbTab & "0" & vbTab & "0" & vbTab & "0" & vbTab & SanitizeField(reason)
    stream.Close
Failed:
End Sub

Private Function ValidCorrectionSource(ByVal sourceStoreID As String, ByVal sourceEntryID As String) As Boolean
    ValidCorrectionSource = ValidCorrectionID(sourceStoreID) And ValidCorrectionID(sourceEntryID)
End Function

Private Function ValidCorrectionID(ByVal value As String) As Boolean
    ValidCorrectionID = Len(value) > 0 And InStr(value, vbTab) = 0 And InStr(value, vbCr) = 0 And _
        InStr(value, vbLf) = 0 And InStr(value, "|") = 0
End Function

Public Function IsCorrectionDestination(ByVal key As String, ByVal sourceStoreID As String, ByVal sourceEntryID As String) As Boolean
    Dim storeID As String, entryID As String
    If Not ValidCorrectionSource(sourceStoreID, sourceEntryID) Then Exit Function
    SplitFolderKey key, storeID, entryID
    IsCorrectionDestination = ValidCorrectionSource(storeID, entryID) And _
        storeID = sourceStoreID And entryID <> sourceEntryID
End Function

Private Function CorrectionJournalLines(ByVal contents As String, ByRef scoped As Boolean) As Collection
    Dim result As New Collection, lines() As String, index As Long, last As Long
    scoped = False
    If Len(contents) = 0 Then
        Set CorrectionJournalLines = result
        Exit Function
    End If
    lines = Split(Replace(Replace(contents, vbCrLf, vbLf), vbCr, vbLf), vbLf)
    If lines(0) = "#correction-journal" & vbTab & "2" Then
        scoped = True
        last = UBound(lines)
        If lines(last) = "" Then last = last - 1
        For index = 1 To last
            result.Add lines(index)
        Next
    End If
    Set CorrectionJournalLines = result
End Function

Private Function CorrectionRecordDestination(ByVal record As String, ByVal sourceStoreID As String, ByVal sourceEntryID As String) As String
    Dim parts() As String
    If Len(record) = 0 Then Exit Function
    parts = Split(record, vbTab)
    If UBound(parts) <> 3 Then Exit Function
    If parts(0) <> "pending" Then Exit Function
    If parts(1) <> sourceStoreID Or parts(2) <> sourceEntryID Then Exit Function
    If IsCorrectionDestination(parts(3), sourceStoreID, sourceEntryID) Then CorrectionRecordDestination = parts(3)
End Function

Public Function CorrectionJournalFolders(ByVal contents As String, ByVal sourceStoreID As String, ByVal sourceEntryID As String) As Object
    Dim result As Object, lines As Collection, scoped As Boolean, record As Variant, key As String
    Set result = CreateObject("Scripting.Dictionary")
    Set lines = CorrectionJournalLines(contents, scoped)
    If scoped And ValidCorrectionSource(sourceStoreID, sourceEntryID) Then
        For Each record In lines
            key = CorrectionRecordDestination(CStr(record), sourceStoreID, sourceEntryID)
            If Len(key) > 0 Then result(key) = True
        Next
    End If
    Set CorrectionJournalFolders = result
End Function

Public Function ReadCorrectionJournal(ByVal sourceStoreID As String, ByVal sourceEntryID As String, Optional ByVal journalPath As String = "") As Object
    If Len(journalPath) = 0 Then journalPath = DataPath("correction_pending.tsv")
    RecoverCorrectionJournal journalPath
    Set ReadCorrectionJournal = CorrectionJournalFolders(ReadCorrectionJournalText(journalPath), sourceStoreID, sourceEntryID)
End Function

Public Sub JournalCorrectionFolders(ByVal folders As Object, ByVal sourceStoreID As String, ByVal sourceEntryID As String, Optional ByVal journalPath As String = "")
    Dim contents As String, lines As Collection, scoped As Boolean, key As Variant, existing As Object
    If Not ValidCorrectionSource(sourceStoreID, sourceEntryID) Then Err.Raise vbObjectError + 151, , "Correction source identity is required."
    If Len(journalPath) = 0 Then journalPath = DataPath("correction_pending.tsv")
    RecoverCorrectionJournal journalPath
    contents = ReadCorrectionJournalText(journalPath)
    Set lines = CorrectionJournalLines(contents, scoped)
    If Not scoped And Len(Dir$(journalPath)) > 0 Then PreserveUnscopedCorrectionJournal journalPath
    Set existing = CorrectionJournalFolders(contents, sourceStoreID, sourceEntryID)
    For Each key In folders.Keys
        If IsCorrectionDestination(CStr(key), sourceStoreID, sourceEntryID) Then
            If Not existing.Exists(CStr(key)) Then
                lines.Add "pending" & vbTab & sourceStoreID & vbTab & sourceEntryID & vbTab & CStr(key)
                existing(CStr(key)) = True
            End If
        End If
    Next
    SaveCorrectionJournal journalPath, lines
End Sub

Public Sub ClearCorrectionJournal(ByVal sourceStoreID As String, ByVal sourceEntryID As String, Optional ByVal journalPath As String = "")
    Dim lines As Collection, retained As New Collection, scoped As Boolean, record As Variant
    If Not ValidCorrectionSource(sourceStoreID, sourceEntryID) Then Err.Raise vbObjectError + 151, , "Correction source identity is required."
    If Len(journalPath) = 0 Then journalPath = DataPath("correction_pending.tsv")
    RecoverCorrectionJournal journalPath
    Set lines = CorrectionJournalLines(ReadCorrectionJournalText(journalPath), scoped)
    ' Legacy/unknown sources are never assigned to the current model or deleted.
    If Not scoped Then Exit Sub
    For Each record In lines
        If Len(CorrectionRecordDestination(CStr(record), sourceStoreID, sourceEntryID)) = 0 Then retained.Add CStr(record)
    Next
    SaveCorrectionJournal journalPath, retained
End Sub

Private Function ReadCorrectionJournalText(ByVal path As String) As String
    Dim stream As Object
    If Len(Dir$(path)) = 0 Then Exit Function
    Set stream = CreateObject("Scripting.FileSystemObject").OpenTextFile(path, 1, False, -1)
    ReadCorrectionJournalText = stream.ReadAll
    stream.Close
End Function

Private Sub PreserveUnscopedCorrectionJournal(ByVal path As String)
    Dim preservedPath As String, fs As Object
    Set fs = CreateObject("Scripting.FileSystemObject")
    Do
        preservedPath = path & ".unscoped-" & fs.GetTempName
    Loop While Len(Dir$(preservedPath)) > 0
    Name path As preservedPath
    AppendReviewTrace vbNullString, vbNullString, vbNullString, preservedPath, "correction-journal-preserved"
End Sub

Private Sub RecoverCorrectionJournal(ByVal path As String)
    Dim lines As Collection, scoped As Boolean
    If Len(Dir$(path & ".previous")) = 0 Then Exit Sub
    If Len(Dir$(path)) > 0 Then
        Set lines = CorrectionJournalLines(ReadCorrectionJournalText(path), scoped)
        If scoped Then
            ' Promotion completed before interruption; retain the old snapshot too.
            PreserveUnscopedCorrectionJournal path & ".previous"
            Exit Sub
        End If
        PreserveUnscopedCorrectionJournal path
    End If
    Name path & ".previous" As path
End Sub

Private Sub SaveCorrectionJournal(ByVal path As String, ByVal lines As Collection)
    Dim stream As Object, record As Variant, contents As String, checked As Collection, scoped As Boolean
    Dim previousMoved As Boolean, promoted As Boolean, errorText As String
    On Error GoTo Failed
    contents = "#correction-journal" & vbTab & "2" & vbCrLf
    For Each record In lines
        contents = contents & CStr(record) & vbCrLf
    Next
    Set stream = CreateObject("Scripting.FileSystemObject").CreateTextFile(path & ".tmp", True, True)
    stream.Write contents
    stream.Close
    If ReadCorrectionJournalText(path & ".tmp") <> contents Then Err.Raise vbObjectError + 151, , "Correction journal verification failed."
    Set checked = CorrectionJournalLines(ReadCorrectionJournalText(path & ".tmp"), scoped)
    If Not scoped Or checked.Count <> lines.Count Then Err.Raise vbObjectError + 151, , "Correction journal schema verification failed."
    If Len(Dir$(path)) > 0 Then
        Name path As path & ".previous"
        previousMoved = True
    End If
    Name path & ".tmp" As path
    promoted = True
    If previousMoved Then Kill path & ".previous"
    Exit Sub
Failed:
    errorText = Err.Description
    On Error Resume Next
    stream.Close
    If previousMoved And Not promoted Then Name path & ".previous" As path
    On Error GoTo 0
    Err.Raise vbObjectError + 151, MS_APP_NAME, "Correction journal save failed: " & errorText
End Sub
