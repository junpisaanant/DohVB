VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmEMSS232_3 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "นำเข้า File"
   ClientHeight    =   1170
   ClientLeft      =   2985
   ClientTop       =   2220
   ClientWidth     =   5370
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1170
   ScaleWidth      =   5370
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdFile 
      Caption         =   "..."
      Height          =   300
      Left            =   4680
      TabIndex        =   4
      Top             =   217
      Width           =   315
   End
   Begin EMS.SmartTextBox txtToFile 
      Height          =   315
      Left            =   1080
      TabIndex        =   3
      Top             =   210
      Width           =   3495
      _ExtentX        =   6165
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
   Begin VB.CommandButton cmdChoose 
      Caption         =   "ตกลง"
      Height          =   375
      Left            =   120
      TabIndex        =   0
      Top             =   720
      Width           =   1230
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   3960
      TabIndex        =   1
      Top             =   720
      Width           =   1230
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   1440
      Top             =   600
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
   Begin VB.Label lblFile 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      Caption         =   "นำเข้า File"
      ForeColor       =   &H00FF0000&
      Height          =   255
      Left            =   240
      TabIndex        =   2
      Top             =   270
      Width           =   735
   End
End
Attribute VB_Name = "frmEMSS232_3"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS232_3"
Private Const TITLE_NAME = "นำเข้า File"
Private Const SCREEN_ID = "EMSS232_3"
Private conFirm As Boolean
Private sFileName As String
Private mImportOrExportFlag As Boolean

Property Get isConFirm() As Boolean
   isConFirm = conFirm
End Property
Property Let FileName(val As String)
   sFileName = val
End Property
Property Get FileName() As String
   FileName = sFileName
End Property
Property Let ImportOrExportFlag(ByVal pVal As Boolean)
   mImportOrExportFlag = pVal
End Property




Private Sub cmdChoose_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Trim$(txtToFile.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblFile.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtToFile.SetFocus
      GoTo BEFORE_EXIT
   End If
   sFileName = txtToFile.Text
   conFirm = True
   Me.Hide
   
'   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   'txtDocNo.SetFocus
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'#################################################################################################
'##########  InterFace  ##########  InterFace  ##########  InterFace  ###########  InterFace  ####
'#################################################################################################
'-------------------------------------------------------------------------------------------------
'                                           Command_Button_Event
'-------------------------------------------------------------------------------------------------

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


   
   cmdDialog.FileName = Replace(sFileName, "/", "_")
   cmdDialog.DialogTitle = "ระบุชื่อ File"
   cmdDialog.InitDir = gAppPathReport
   cmdDialog.DefaultExt = "csv"
   cmdDialog.Flags = cdlOFNOverwritePrompt
   cmdDialog.Filter = "CSV (*.csv)|*.csv|Text (*.txt)|*.txt"
   cmdDialog.FilterIndex = 1
   
   If Not mImportOrExportFlag Then
      cmdDialog.ShowSave
   Else
      cmdDialog.ShowOpen
   End If
   
   
   PathName = cmdDialog.FileName
   
   If PathName = "" Then
      txtToFile.Text = ""
      GoTo BEFORE_EXIT
   Else
      txtToFile.Text = PathName
      sFileName = PathName
      
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectFile")
   Err.Raise gErrhandler.LastErrNo, "SelectFile", gErrhandler.LastErrMsg
End Sub



'-------------------------------------------------------------------------------------------------
'                                           Form_Event
'-------------------------------------------------------------------------------------------------
Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   Dim pTitleDesc As String
   Dim i As Integer
   
   If Not mImportOrExportFlag Then
      pTitleDesc = "นำลงไฟล์"
   Else
      pTitleDesc = "นำเข้าไฟล์"
   End If
   lblFile.Caption = pTitleDesc
   txtToFile.Text = sFileName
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
   Set frmEMSS232_3 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
