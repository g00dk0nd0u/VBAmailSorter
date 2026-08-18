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
Private mRowHandlers As Collection
Private mGroupHandlers As Collection
Private mControlsByMail As Object
Private mAffected As Object
Private mCanvas As MSForms.Frame

Public Sub LoadData(ByVal mails As Collection, ByVal folders As Object, ByVal stats As Object)
    Set mMails = mails: Set mFolders = folders: Set mStats = stats
    Set mRowHandlers = New Collection: Set mGroupHandlers = New Collection
    Set mControlsByMail = CreateObject("Scripting.Dictionary"): Set mAffected = CreateObject("Scripting.Dictionary")
    Set mCanvas = Me.Controls.Add("Forms.Frame.1", "canvas", True)
    With mCanvas: .Left = 3: .Top = 3: .Width = Me.InsideWidth - 6: .Height = Me.InsideHeight - 6: .Caption = vbNullString: .ScrollBars = fmScrollBarsVertical: End With
    RenderRows
End Sub

Private Sub RenderRows()
    Dim groups As Object, groupKey As Variant, bucket As Collection, m As clsMailRecord, y As Single
    Set groups = GroupPredictions(mMails): y = 4
    For Each groupKey In groups.Keys
        Set bucket = groups(groupKey)
        AddGroupHeader CStr(groupKey), y: y = y + 24
        AddColumnHeader y: y = y + 16
        For Each m In bucket: AddMailRow m, y: y = y + 23: Next
        y = y + 5
    Next
    mCanvas.ScrollHeight = y + 4
End Sub

Private Sub AddGroupHeader(ByVal key As String, ByVal y As Single)
    Dim b As MSForms.CommandButton, h As New clsGroupActionHandler, label As String, full As String
    If key = "__NO_CANDIDATE__" Then label = "No suggestion": full = label Else full = FolderDisplayPath(key, mFolders): label = CompactFolderName(full)
    Set b = mCanvas.Controls.Add("Forms.CommandButton.1", "g" & mGroupHandlers.Count, True)
    With b: .Left = 4: .Top = y: .Width = 115: .Height = 20: .Caption = label: .ControlTipText = full: .Enabled = (key <> "__NO_CANDIDATE__"): End With
    Set h.Button = b: Set h.Owner = Me: h.GroupKey = key: mGroupHandlers.Add h
End Sub

Private Sub AddColumnHeader(ByVal y As Single)
    AddLabel "From", 5, y, 105, True: AddLabel "To", 112, y, 115, True
    AddLabel "Subject", 229, y, 310, True: AddLabel "Alt", 541, y, 110, True: AddLabel ChrW$(10003), 654, y, 38, True
End Sub

Private Sub AddMailRow(ByVal m As clsMailRecord, ByVal y As Single)
    Dim names As New Collection, ctl As MSForms.Control
    Set ctl = AddLabel(DisplaySender(m), 5, y, 105, False): names.Add ctl.Name
    Set ctl = AddLabel(CompactText(m.ToText, 22), 112, y, 115, False): names.Add ctl.Name
    Set ctl = AddLabel(CompactText(m.Subject, 52), 229, y, 310, False): ctl.ControlTipText = m.Subject: names.Add ctl.Name
    If m.Prediction.Count > 1 Then
        Set ctl = AddActionButton(m, "ALT", CompactFolderName(FolderDisplayPath(m.Prediction.SecondKey, mFolders)), 541, y, 76, &HE8E8E8): ctl.ControlTipText = FolderDisplayPath(m.Prediction.SecondKey, mFolders): names.Add ctl.Name
    End If
    Set ctl = AddActionButton(m, "REJECT", ChrW$(215), 620, y, 29, &HE8E8E8): names.Add ctl.Name
    If m.Prediction.Count > 0 Then Set ctl = AddActionButton(m, "CHECK", ChrW$(10003), 654, y, 38, &HC0FFC0): names.Add ctl.Name
    mControlsByMail(m.EntryID) = JoinCollection(names, "|")
End Sub

Private Function AddLabel(ByVal caption As String, ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal bold As Boolean) As MSForms.Label
    Dim l As MSForms.Label
    Set l = mCanvas.Controls.Add("Forms.Label.1", "l" & mCanvas.Controls.Count, True)
    With l: .Left = x: .Top = y + 2: .Width = w: .Height = 16: .Caption = caption: .WordWrap = False: .Font.Bold = bold: End With
    Set AddLabel = l
End Function

Private Function AddActionButton(ByVal m As clsMailRecord, ByVal actionName As String, ByVal caption As String, ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal color As Long) As MSForms.CommandButton
    Dim b As MSForms.CommandButton, h As New clsRowActionHandler
    Set b = mCanvas.Controls.Add("Forms.CommandButton.1", "a" & mCanvas.Controls.Count, True)
    With b: .Left = x: .Top = y: .Width = w: .Height = 20: .Caption = caption: .BackColor = color: End With
    Set h.Button = b: Set h.Owner = Me: Set h.Mail = m: h.ActionName = actionName: mRowHandlers.Add h
    Set AddActionButton = b
End Function

Public Sub HandleRowAction(ByVal m As clsMailRecord, ByVal actionName As String)
    Dim positive As String, negatives As String, moved As Boolean
    Select Case actionName
        Case "CHECK": positive = m.Prediction.FirstKey: moved = MoveMail(m, positive)
        Case "ALT": positive = m.Prediction.SecondKey: negatives = m.Prediction.FirstKey: moved = MoveMail(m, positive)
        Case "REJECT": negatives = m.Prediction.FirstKey
            If m.Prediction.Count > 1 Then negatives = negatives & ";" & m.Prediction.SecondKey
            moved = True
    End Select
    If Not moved Then MsgBox "The message could not be moved.", vbExclamation, MS_APP_NAME: Exit Sub
    AppendFeedback actionName, m, positive, negatives
    If Len(positive) > 0 Then AddMailFeatures mStats, m, positive, 1#: mAffected(positive) = True
    ApplyNegativeFeedback m, negatives
    HideMail m
End Sub

Private Sub ApplyNegativeFeedback(ByVal m As clsMailRecord, ByVal negativeKeys As String)
    Dim keys() As String, i As Long
    If Len(negativeKeys) = 0 Then Exit Sub
    keys = Split(negativeKeys, ";")
    For i = LBound(keys) To UBound(keys)
        If Len(keys(i)) > 0 Then AddMailFeatures mStats, m, keys(i), -0.5: mAffected(keys(i)) = True
    Next
End Sub

Public Sub HandleGroupAction(ByVal groupKey As String)
    Dim m As clsMailRecord
    For Each m In mMails
        If m.GroupKey = groupKey And MailIsVisible(m) Then HandleRowAction m, "CHECK"
    Next
End Sub

Private Sub HideMail(ByVal m As clsMailRecord)
    Dim names() As String, i As Long
    If Not mControlsByMail.Exists(m.EntryID) Then Exit Sub
    names = Split(CStr(mControlsByMail(m.EntryID)), "|")
    For i = LBound(names) To UBound(names): mCanvas.Controls(names(i)).Visible = False: Next
End Sub

Private Function MailIsVisible(ByVal m As clsMailRecord) As Boolean
    Dim names() As String
    If Not mControlsByMail.Exists(m.EntryID) Then Exit Function
    names = Split(CStr(mControlsByMail(m.EntryID)), "|"): MailIsVisible = mCanvas.Controls(names(0)).Visible
End Function

Public Sub ApplyLightweightUpdates()
    If mAffected.Count > 0 Then SafeWriteModel mStats, mFolders, False
End Sub

Private Function DisplaySender(ByVal m As clsMailRecord) As String
    If Len(m.SenderName) > 0 Then DisplaySender = CompactText(m.SenderName, 20) Else DisplaySender = CompactText(m.SenderAddress, 20)
End Function

Private Function CompactText(ByVal s As String, ByVal maxLength As Long) As String
    s = Replace(Replace(s, vbCr, " "), vbLf, " ")
    If Len(s) > maxLength Then CompactText = Left$(s, maxLength - 1) & ChrW$(8230) Else CompactText = s
End Function

Private Function JoinCollection(ByVal values As Collection, ByVal delimiter As String) As String
    Dim v As Variant
    For Each v In values
        If Len(JoinCollection) > 0 Then JoinCollection = JoinCollection & delimiter
        JoinCollection = JoinCollection & CStr(v)
    Next
End Function
