VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsRowActionHandler"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public WithEvents Button As MSForms.CommandButton
Attribute Button.VB_VarHelpID = -1
Public Owner As frmMailSorter
Public Mail As clsMailRecord
Public ActionName As String

Private Sub Button_Click()
    Owner.HandleRowAction Mail, ActionName
End Sub
