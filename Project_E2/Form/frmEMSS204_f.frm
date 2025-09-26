VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmEMSS204_1 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ตัวอย่างไฟล์"
   ClientHeight    =   1125
   ClientLeft      =   2985
   ClientTop       =   2220
   ClientWidth     =   6075
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1125
   ScaleWidth      =   6075
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   585
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   6045
      Begin VB.CommandButton cmdFile 
         Caption         =   "..."
         Enabled         =   0   'False
         Height          =   375
         Left            =   5430
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   150
         Width           =   375
      End
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   285
         Left            =   120
         TabIndex        =   3
         Top             =   210
         Width           =   1095
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1230
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   180
         Width           =   4155
         _ExtentX        =   7329
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   14737632
         DisableForeColor=   16777215
         Locked          =   -1  'True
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
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "ตกลง"
      Height          =   375
      Left            =   0
      TabIndex        =   0
      Top             =   660
      Width           =   1230
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   4800
      TabIndex        =   1
      Top             =   660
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
End
Attribute VB_Name = "frmEMSS204_1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS204_1"
Private Const TITLE_NAME = "นำลง File"
Private Const SCREEN_ID = "EMSS204_1"
Private bChkBox As Boolean
Private conFirm As Boolean
Private sFileName As String
Private mEnableChkBOx As Boolean
Private mScreen As String

Property Get isChkBox() As Boolean
   isChkBox = IIf(chkToFile.value = vbChecked, True, False)
End Property
Property Get isConFirm() As Boolean
   isConFirm = conFirm
End Property
Property Let filename(val As String)
   sFileName = val
End Property
Property Get filename() As String
   filename = sFileName
End Property
Property Let ENABLE_CHKBOX(ByVal pVal As Boolean)
   mEnableChkBOx = pVal
End Property
Property Let fromSCREEN(ByVal pVal As String)
   mScreen = pVal
End Property

Private Sub chkToFile_Click()
On Error GoTo ErrHandle

   If chkToFile.value = Checked Then
      cmdFile.Enabled = True
      txtToFile.Locked = False
      If Not mEnableChkBOx Then
        If mScreen = "EMSS204" Then
             txtToFile.Text = gAppPathReport & "EC1_Template" & ".xls"
        Else
            txtToFile.Text = gAppPathReport & "Equip_Transfer_Template" & ".xls"
        End If
      Else
         txtToFile.Text = gAppPathReport & SCREEN_ID & ".csv"
      End If
   Else
      cmdFile.Enabled = False
      txtToFile.Text = ""
      txtToFile.Locked = True
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkToFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdChoose_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Trim$(txtToFile.Text) = "" And Not mEnableChkBOx Then
      Call GetResMsg(0, GetMsg(Missing_Data, ""), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtToFile.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtToFile.Text) <> "" Then
      If Not ValidateFileName(Trim$(txtToFile.Text)) Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   sFileName = txtToFile.Text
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

   
   cmdDialog.filename = Replace(sFileName, "/", "_")
   cmdDialog.DialogTitle = "ระบุชื่อ File"
   cmdDialog.InitDir = gAppPathReport
   
   If Not mEnableChkBOx Then
      cmdDialog.DefaultExt = "xls"
      cmdDialog.Filter = "xls (*.xls)|*.xls"
   Else
      cmdDialog.DefaultExt = "csv"
      cmdDialog.Filter = "CSV (*.csv)|*.csv"
   End If
   cmdDialog.Flags = cdlOFNOverwritePrompt
   cmdDialog.FilterIndex = 1
   cmdDialog.ShowSave

   
   PathName = cmdDialog.filename
   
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
   

   txtToFile.Text = sFileName
   Me.Caption = pTitleDesc & " [" & SCREEN_ID & "] " & TITLE_NAME
   Call InitForm_Style(Me)
  
   Screen.MousePointer = vbDefault
   conFirm = False
   
   If Not mEnableChkBOx Then
      chkToFile.ForeColor = vbBlue
      chkToFile.Enabled = False
      chkToFile.value = vbChecked
      If mScreen = "EMSS204" Then
         sFileName = "EC1_Template" & ".xls"
     Else
        sFileName = "Equip_Transfer_Template" & ".xls"
     End If
            
   Else
      chkToFile.ForeColor = vbBlack
 
   End If
   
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
