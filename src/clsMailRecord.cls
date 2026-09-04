VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsMailRecord"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public EntryID As String
Public StoreID As String
Public ReceivedTime As Date
Public SenderAddress As String
Public SenderName As String
Public ToText As String
Public CCText As String
Public Subject As String
Public ConversationTopic As String
Public SorterBatchID As String
Public PredictedFolderKey As String
Public LearnedCorrection As String
Public Prediction As clsPrediction
