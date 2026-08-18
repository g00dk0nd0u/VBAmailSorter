VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsPrediction"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public FolderKeys As Collection
Public Scores As Collection

Private Sub Class_Initialize()
    Set FolderKeys = New Collection
    Set Scores = New Collection
End Sub

Public Sub AddCandidate(ByVal folderKey As String, ByVal score As Double)
    If FolderKeys.Count >= MS_MAX_CANDIDATES Then Exit Sub
    FolderKeys.Add folderKey
    Scores.Add score
End Sub

Public Property Get Count() As Long
    Count = FolderKeys.Count
End Property

Public Property Get FirstKey() As String
    If FolderKeys.Count > 0 Then FirstKey = CStr(FolderKeys(1))
End Property

Public Property Get SecondKey() As String
    If FolderKeys.Count > 1 Then SecondKey = CStr(FolderKeys(2))
End Property
