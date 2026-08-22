Attribute VB_Name = "modConstants"
Option Explicit

Public Const MS_APP_NAME As String = "OutlookMailSorter"
Public Const MS_TRAINING_DAYS As Long = 30
Public Const MS_REFRESH_HOURS As Double = 72#
Public Const MS_MIN_CONFIDENCE As Double = 0.5
Public Const MS_MAX_SUBJECT_TOKENS As Long = 64
Public Const MS_REVIEW_VIEW As String = "Mail Sorter Review"
Public Const MS_PROP_DESTINATION As String = "MailSorterDestination"
Public Const MS_PROP_FOLDER_KEY As String = "MailSorterFolderKey"
Public Const MS_PROP_BATCH_ID As String = "MailSorterBatchId"
Public Const MS_NO_CANDIDATE As String = "(no candidate)"
Public Const olMailItem As Long = 0
Public Const olText As Long = 1
Public Const olTableView As Long = 0
Public Const olViewSaveOptionThisFolderEveryone As Long = 0
Public Const olNoFlag As Long = 0
Public Const olFlagComplete As Long = 1
Public Const olFlagMarked As Long = 2
Public Const olFolderInbox As Long = 6
Public Const olFolderDeletedItems As Long = 3
Public Const olFolderDrafts As Long = 16
Public Const olFolderJunk As Long = 23
Public Const olFolderOutbox As Long = 4
Public Const olFolderSentMail As Long = 5
