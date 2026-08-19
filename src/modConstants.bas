Attribute VB_Name = "modConstants"
Option Explicit

Public Const MS_APP_NAME As String = "OutlookMailSorter"
Public Const MS_MAX_MESSAGES As Long = 50
Public Const MS_TRAINING_DAYS As Long = 30
Public Const MS_REFRESH_HOURS As Double = 72#
Public Const MS_MIN_CONFIDENCE As Double = 0.5
Public Const MS_MAX_CANDIDATES As Long = 2
Public Const MS_MAX_SUBJECT_TOKENS As Long = 64
Public Const olMailItem As Long = 0
Public Const MS_ACTION_CHECK As String = "CHECK"
Public Const MS_ACTION_ALT As String = "ALT"
Public Const MS_ACTION_REJECT As String = "REJECT"
Public Const MS_MODEL_SCHEMA As Long = 2
Public Const olFolderInbox As Long = 6
Public Const olFolderDeletedItems As Long = 3
Public Const olFolderDrafts As Long = 16
Public Const olFolderJunk As Long = 23
Public Const olFolderOutbox As Long = 4
Public Const olFolderSentMail As Long = 5
