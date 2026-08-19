VERSION 5.00
Begin VB.UserForm frmMailSorter
   Caption         =   "Mail Sorter"
   ClientHeight    =   6000
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   11280
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmMailSorter"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mMails As Collection
Private mFolders As Object
Private mStats As Object
Private mGroups As Object
Private mFolderLabels As Object
Private mRowHandlers As Collection
Private mGroupHandlers As Collection
Private mControlsByMail As Object
Private mControlsByGroup As Object
Private mAffected As Object
Private mDestinations As Object
Private mCanvas As MSForms.Frame

Public Sub LoadData(ByVal mails As Collection, ByVal folders As Object, ByVal stats As Object)
    Set mMails = mails: Set mFolders = folders: Set mStats = stats
    Set mGroups = GroupPredictions(mMails): Set mFolderLabels = BuildFolderLabels(folders)
    Set mRowHandlers = New Collection: Set mGroupHandlers = New Collection
    Set mControlsByMail = CreateObject("Scripting.Dictionary")
    Set mControlsByGroup = CreateObject("Scripting.Dictionary")
    Set mAffected = CreateObject("Scripting.Dictionary")
    Set mDestinations = CreateObject("Scripting.Dictionary")
    Set mCanvas = Me.Controls.Add("Forms.Frame.1", "canvas", True)
    With mCanvas
        .Left = 3: .Top = 3: .Width = Me.InsideWidth - 6: .Height = Me.InsideHeight - 6
        .Caption = vbNullString: .ScrollBars = fmScrollBarsVertical
    End With
    RenderRows
End Sub

Private Sub RenderRows()
    Dim groupKey As Variant, bucket As Collection, mail As clsMailRecord
    Dim names As New Collection, control As MSForms.Control
    For Each groupKey In mGroups.Keys
        Set names = New Collection
        Set control = AddGroupHeader(CStr(groupKey)): names.Add control.Name
        AddColumnHeader names
        mControlsByGroup(CStr(groupKey)) = JoinCollection(names, "|")
        Set bucket = mGroups(groupKey)
        For Each mail In bucket: AddMailRow mail: Next
    Next
    ReflowVisibleRows
End Sub

Private Function AddGroupHeader(ByVal key As String) As MSForms.CommandButton
    Dim button As MSForms.CommandButton, handler As New clsGroupActionHandler
    Dim label As String, fullPath As String
    If key = "__NO_CANDIDATE__" Then
        label = "No suggestion": fullPath = label
    Else
        fullPath = FolderDisplayPath(key, mFolders): label = CStr(mFolderLabels(key))
    End If
    Set button = mCanvas.Controls.Add("Forms.CommandButton.1", "g" & mGroupHandlers.Count, True)
    With button
        .Left = 4: .Width = 145: .Height = 20: .Caption = label
        .ControlTipText = fullPath: .Enabled = (key <> "__NO_CANDIDATE__")
    End With
    Set handler.Button = button: Set handler.Owner = Me: handler.GroupKey = key
    mGroupHandlers.Add handler
    Set AddGroupHeader = button
End Function

Private Sub AddColumnHeader(ByVal names As Collection)
    Dim control As MSForms.Control
    Set control = AddLabel("From", 5, 105, True): names.Add control.Name
    Set control = AddLabel("To", 112, 115, True): names.Add control.Name
    Set control = AddLabel("Subject", 229, 310, True): names.Add control.Name
    Set control = AddLabel("Alt", 541, 110, True): names.Add control.Name
    Set control = AddLabel(ChrW$(10003), 654, 38, True): names.Add control.Name
End Sub

Private Sub AddMailRow(ByVal mail As clsMailRecord)
    Dim names As New Collection, control As MSForms.Control
    Set control = AddLabel(DisplaySender(mail), 5, 105, False): names.Add control.Name
    Set control = AddLabel(CompactText(mail.ToText, 22), 112, 115, False): names.Add control.Name
    Set control = AddLabel(CompactText(mail.Subject, 52), 229, 310, False)
    control.ControlTipText = mail.Subject: names.Add control.Name
    If mail.Prediction.Count > 1 Then
        Set control = AddActionButton(mail, "ALT", CStr(mFolderLabels(mail.Prediction.SecondKey)), 541, 76, &HE8E8E8)
        control.ControlTipText = FolderDisplayPath(mail.Prediction.SecondKey, mFolders): names.Add control.Name
    End If
    Set control = AddActionButton(mail, "REJECT", ChrW$(215), 620, 29, &HE8E8E8): names.Add control.Name
    If mail.Prediction.Count > 0 Then
        Set control = AddActionButton(mail, "CHECK", ChrW$(10003), 654, 38, &HC0FFC0): names.Add control.Name
    End If
    mControlsByMail(mail.EntryID) = JoinCollection(names, "|")
End Sub

Private Function AddLabel(ByVal caption As String, ByVal x As Single, ByVal width As Single, ByVal bold As Boolean) As MSForms.Label
    Dim label As MSForms.Label
    Set label = mCanvas.Controls.Add("Forms.Label.1", "l" & mCanvas.Controls.Count, True)
    With label
        .Left = x: .Width = width: .Height = 16: .Caption = caption
        .WordWrap = False: .Font.Bold = bold
    End With
    Set AddLabel = label
End Function

Private Function AddActionButton(ByVal mail As clsMailRecord, ByVal actionName As String, ByVal caption As String, ByVal x As Single, ByVal width As Single, ByVal color As Long) As MSForms.CommandButton
    Dim button As MSForms.CommandButton, handler As New clsRowActionHandler
    Set button = mCanvas.Controls.Add("Forms.CommandButton.1", "a" & mCanvas.Controls.Count, True)
    With button
        .Left = x: .Width = width: .Height = 20: .Caption = caption: .BackColor = color
    End With
    Set handler.Button = button: Set handler.Owner = Me: Set handler.Mail = mail
    handler.ActionName = actionName: mRowHandlers.Add handler
    Set AddActionButton = button
End Function

Public Sub HandleRowAction(ByVal mail As clsMailRecord, ByVal actionName As String)
    Dim positive As String, negatives As String, moved As Boolean
    Select Case actionName
        Case "CHECK": positive = mail.Prediction.FirstKey: moved = MoveMail(mail, positive)
        Case "ALT": positive = mail.Prediction.SecondKey: negatives = mail.Prediction.FirstKey: moved = MoveMail(mail, positive)
        Case "REJECT"
            negatives = mail.Prediction.FirstKey
            If mail.Prediction.Count > 1 Then negatives = negatives & ";" & mail.Prediction.SecondKey
            moved = True
    End Select
    If Not moved Then MsgBox "The message could not be moved.", vbExclamation, MS_APP_NAME: Exit Sub
    AppendFeedback actionName, mail, positive, negatives
    If Len(positive) > 0 Then
        AddMailFeatures mStats, mail, positive, 1#
        mAffected(positive) = True: mDestinations(positive) = True
    End If
    ApplyNegativeFeedback mail, negatives
    HideMail mail
    ReflowVisibleRows
End Sub

Private Sub ApplyNegativeFeedback(ByVal mail As clsMailRecord, ByVal negativeKeys As String)
    Dim keys() As String, i As Long
    If Len(negativeKeys) = 0 Then Exit Sub
    keys = Split(negativeKeys, ";")
    For i = LBound(keys) To UBound(keys)
        If Len(keys(i)) > 0 Then AddMailFeatures mStats, mail, keys(i), -0.5: mAffected(keys(i)) = True
    Next
End Sub

Public Sub HandleGroupAction(ByVal groupKey As String)
    Dim mail As clsMailRecord, pending As New Collection, value As Variant
    For Each mail In mMails
        If mail.GroupKey = groupKey And MailIsVisible(mail) Then pending.Add mail
    Next
    For Each value In pending: Set mail = value: HandleRowAction mail, "CHECK": Next
End Sub

Private Sub HideMail(ByVal mail As clsMailRecord)
    SetMailControlsVisible mail, False
End Sub

Private Sub SetMailControlsVisible(ByVal mail As clsMailRecord, ByVal visible As Boolean)
    Dim names() As String, i As Long
    If Not mControlsByMail.Exists(mail.EntryID) Then Exit Sub
    names = Split(CStr(mControlsByMail(mail.EntryID)), "|")
    For i = LBound(names) To UBound(names): mCanvas.Controls(names(i)).Visible = visible: Next
End Sub

Private Function MailIsVisible(ByVal mail As clsMailRecord) As Boolean
    Dim names() As String
    If Not mControlsByMail.Exists(mail.EntryID) Then Exit Function
    names = Split(CStr(mControlsByMail(mail.EntryID)), "|")
    MailIsVisible = mCanvas.Controls(names(0)).Visible
End Function

Public Sub ReflowVisibleRows()
    Dim groupKey As Variant, bucket As Collection, mail As clsMailRecord
    Dim y As Single, hasRows As Boolean
    y = 4
    For Each groupKey In mGroups.Keys
        Set bucket = mGroups(groupKey): hasRows = False
        For Each mail In bucket
            If MailIsVisible(mail) Then hasRows = True: Exit For
        Next
        SetGroupControls CStr(groupKey), hasRows, y
        If hasRows Then
            y = y + 40
            For Each mail In bucket
                If MailIsVisible(mail) Then PositionMailControls mail, y: y = y + 23
            Next
            y = y + 5
        End If
    Next
    mCanvas.ScrollHeight = y + 4
End Sub

Private Sub SetGroupControls(ByVal groupKey As String, ByVal visible As Boolean, ByVal y As Single)
    Dim names() As String, i As Long
    names = Split(CStr(mControlsByGroup(groupKey)), "|")
    For i = LBound(names) To UBound(names)
        With mCanvas.Controls(names(i))
            .Visible = visible
            If i = LBound(names) Then .Top = y Else .Top = y + 26
        End With
    Next
End Sub

Private Sub PositionMailControls(ByVal mail As clsMailRecord, ByVal y As Single)
    Dim names() As String, i As Long, control As MSForms.Control
    names = Split(CStr(mControlsByMail(mail.EntryID)), "|")
    For i = LBound(names) To UBound(names)
        Set control = mCanvas.Controls(names(i))
        If TypeName(control) = "Label" Then control.Top = y + 2 Else control.Top = y
    Next
End Sub

Public Sub ApplyLightweightUpdates()
    Dim reconciled As Object
    If mDestinations.Count > 0 Then
        If ReconcileAffectedFolders(mStats, mDestinations, reconciled) Then Set mStats = reconciled
    End If
    If mAffected.Count > 0 Then SafeWriteModel mStats, mFolders, False
End Sub

Private Function DisplaySender(ByVal mail As clsMailRecord) As String
    If Len(mail.SenderName) > 0 Then DisplaySender = CompactText(mail.SenderName, 20) Else DisplaySender = CompactText(mail.SenderAddress, 20)
End Function

Private Function CompactText(ByVal value As String, ByVal maxLength As Long) As String
    value = Replace(Replace(value, vbCr, " "), vbLf, " ")
    CompactText = CompactLabel(value, maxLength)
End Function

Private Function JoinCollection(ByVal values As Collection, ByVal delimiter As String) As String
    Dim value As Variant
    For Each value In values
        If Len(JoinCollection) > 0 Then JoinCollection = JoinCollection & delimiter
        JoinCollection = JoinCollection & CStr(value)
    Next
End Function
