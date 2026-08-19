Attribute VB_Name = "modMailSorter"
Option Explicit

Public Sub RunMailSorter()
    Dim source As Object, mails As Collection, stats As Object, folders As Object, featureIndex As Object
    Dim m As clsMailRecord, form As frmMailSorter
    On Error GoTo Failed
    Set source = Application.ActiveExplorer.CurrentFolder
    If source Is Nothing Then Exit Sub
    If ModelIsStale(ModelRefreshedAt(), Now) Then
        If Not BuildModel(source, stats, folders) Then Err.Raise vbObjectError + 100, , "Model refresh failed; existing model was not replaced."
        SafeWriteModel stats, folders
    ElseIf Not ReadModel(stats, folders) Then
        If Not BuildModel(source, stats, folders) Then Err.Raise vbObjectError + 101, , "Initial model build failed."
        SafeWriteModel stats, folders
    End If
    Set mails = ReadLatestMailMetadata(source)
    Set featureIndex = BuildFeatureIndex(stats, folders)
    For Each m In mails: Set m.Prediction = PredictMail(m, featureIndex): Next
    Set form = New frmMailSorter
    form.LoadData mails, folders, stats
    form.Show
    form.ApplyLightweightUpdates
    Exit Sub
Failed:
    MsgBox "Mail Sorter could not start: " & Err.Description, vbExclamation, MS_APP_NAME
End Sub
