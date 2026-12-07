VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmDestination
   Caption         =   "Mail Sorter destination"
   ClientHeight    =   1440
   ClientWidth     =   7200
   StartUpPosition =   1
End
Attribute VB_Name = "frmDestination"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private WithEvents okButton As MSForms.CommandButton
Private WithEvents cancelButton As MSForms.CommandButton
Private choices As MSForms.ComboBox
Private keys As Collection
Public Accepted As Boolean
Public SelectedMode As String
Public SelectedKey As String

Private Sub UserForm_Initialize()
    Set choices = Me.Controls.Add("Forms.ComboBox.1", "destination")
    choices.Left = 12: choices.Top = 12: choices.Width = 450
    choices.Style = fmStyleDropDownList
    Set okButton = Me.Controls.Add("Forms.CommandButton.1", "confirm")
    okButton.Caption = "OK": okButton.Left = 300: okButton.Top = 48: okButton.Default = True
    Set cancelButton = Me.Controls.Add("Forms.CommandButton.1", "cancel")
    cancelButton.Caption = "Cancel": cancelButton.Left = 384: cancelButton.Top = 48: cancelButton.Cancel = True
End Sub

Public Sub LoadFolders(ByVal folders As Object)
    Dim key As Variant
    Set keys = New Collection
    choices.AddItem "Use original automatic prediction"
    choices.AddItem "(no candidate) - do not move"
    For Each key In folders.Keys
        choices.AddItem CStr(folders(key))
        keys.Add CStr(key)
    Next
    ' No default: opening the dialog cannot silently reset a mixed selection.
    choices.ListIndex = -1
End Sub

Private Sub okButton_Click()
    If choices.ListIndex < 0 Then Exit Sub
    Select Case choices.ListIndex
        Case 0: SelectedMode = "AUTO"
        Case 1: SelectedMode = "NONE"
        Case Else: SelectedMode = "FOLDER": SelectedKey = CStr(keys(choices.ListIndex - 1))
    End Select
    Accepted = True
    Me.Hide
End Sub

Private Sub cancelButton_Click()
    Me.Hide
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = 0 Then Cancel = True: Me.Hide
End Sub
