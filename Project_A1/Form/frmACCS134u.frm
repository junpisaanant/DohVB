VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form frmACCS134u 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Upload รายงานต้นทุนผลผลิต"
   ClientHeight    =   915
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   6030
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   915
   ScaleWidth      =   6030
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdFile 
      Caption         =   "..."
      Height          =   300
      Left            =   5520
      TabIndex        =   2
      Top             =   60
      Width           =   345
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   4740
      TabIndex        =   1
      Top             =   480
      Width           =   1215
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "ตกลง"
      Height          =   375
      Left            =   60
      TabIndex        =   0
      Top             =   480
      Width           =   1215
   End
   Begin EMS.SmartTextBox txtToFile 
      Height          =   315
      Left            =   750
      TabIndex        =   3
      TabStop         =   0   'False
      Top             =   60
      Width           =   4725
      _ExtentX        =   8334
      _ExtentY        =   556
      BorderStyle     =   0
      BorderColor     =   0
      DisableForeColor=   0
      Enabled         =   0   'False
      MaxValue        =   0
      MaxLength       =   0
      ScrollBars      =   0
      TabOnEnter      =   0   'False
      Text            =   ""
      Id              =   ""
      FixLength       =   0
      BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   1320
      Top             =   420
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
   Begin VB.Label lblFile 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ชื่อFile"
      ForeColor       =   &H00FF0000&
      Height          =   255
      Left            =   90
      TabIndex        =   4
      Top             =   120
      Width           =   615
   End
End
Attribute VB_Name = "frmACCS134u"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS134u"
Private Const TITLE_NAME = "Upload รายงานต้นทุนผลผลิต"
Private Const SCREEN_ID = "ACCS134u"
Private conFirm As Boolean
Private sFileName As String
Private mImportOrExportFlag As Boolean

Property Get isConFirm() As Boolean
   isConFirm = conFirm
End Property
Property Let filename(Val As String)
   sFileName = Val
End Property
Property Get filename() As String
   filename = sFileName
End Property
Property Let ImportOrExportFlag(ByVal pVal As Boolean)
   mImportOrExportFlag = pVal
End Property

''-------------------------------------------------------------------------------------------------
''                                           Form_Event
''-------------------------------------------------------------------------------------------------
Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   Dim pTitleDesc As String
   Dim i As Integer

   If Not mImportOrExportFlag Then
      pTitleDesc = "ชื่อ File"
   Else
      pTitleDesc = "ชื่อ File"
   End If
   lblFile.Caption = pTitleDesc
   txtToFile.text = sFileName
   Me.Caption = pTitleDesc & " [" & SCREEN_ID & "]"
   Call InitForm_Style(Me)

   Screen.MousePointer = vbDefault
   conFirm = False
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle


   Set mLock = Nothing
   Screen.MousePointer = vbDefault
   Set frmACCS134u = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


''#################################################################################################
''##########  InterFace  ##########  InterFace  ##########  InterFace  ###########  InterFace  ####
''#################################################################################################
''-------------------------------------------------------------------------------------------------
''                                           Command_Button_Event
''-------------------------------------------------------------------------------------------------

Private Sub cmdChoose_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Trim$(txtToFile.text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblFile.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtToFile.SetFocus
      GoTo BEFORE_EXIT
   End If
   sFileName = txtToFile.text
   conFirm = True
   Me.Hide


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClose_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Me.Hide

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFile_Click()
   Call SelectFile
End Sub

Private Sub SelectFile()
On Error GoTo ErrHandle
Dim PathName As String



   cmdDialog.filename = Replace(sFileName, "/", "_")
   cmdDialog.DialogTitle = "ระบุชื่อ File"
   cmdDialog.InitDir = gAppPathReport
   cmdDialog.DefaultExt = "xls"
   cmdDialog.Flags = cdlOFNOverwritePrompt
   cmdDialog.Filter = "xls (*.xls)|*.xls"
   cmdDialog.FilterIndex = 1

   If Not mImportOrExportFlag Then
      cmdDialog.ShowSave
   Else
      cmdDialog.ShowOpen
   End If


   PathName = cmdDialog.filename

   If PathName = "" Then
      txtToFile.text = ""
      GoTo BEFORE_EXIT
   Else
      txtToFile.text = PathName
      sFileName = PathName
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectFile")
   Err.Raise gErrhandler.LastErrNo, "SelectFile", gErrhandler.LastErrMsg
End Sub

