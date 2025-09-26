VERSION 5.00
Begin VB.Form frmEMSS315p 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "เลือกข้อมูลการพิมพ์"
   ClientHeight    =   2520
   ClientLeft      =   2985
   ClientTop       =   2220
   ClientWidth     =   6615
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2520
   ScaleWidth      =   6615
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame fraMain 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการพิมพ์"
      Height          =   1815
      Left            =   240
      TabIndex        =   2
      Top             =   120
      Width           =   6135
      Begin EMS.SmartTextBox txtYear 
         Height          =   315
         Left            =   1440
         TabIndex        =   6
         Top             =   1320
         Width           =   765
         _ExtentX        =   1349
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   0
         MaxLength       =   4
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
      Begin VB.OptionButton optPrint2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "รายชื่อช่างที่ไม่มีการปรับปรุงเงินเดือน"
         Height          =   375
         Left            =   480
         TabIndex        =   4
         Top             =   840
         Width           =   3975
      End
      Begin VB.OptionButton optPrint1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "รายชื่อช่างในศูนย์เครื่องจักรกล"
         Height          =   375
         Left            =   480
         TabIndex        =   3
         Top             =   360
         Width           =   3975
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปีงบประมาณ"
         Height          =   255
         Left            =   240
         TabIndex        =   5
         Top             =   1350
         Width           =   1095
      End
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "ตกลง"
      Height          =   375
      Left            =   240
      TabIndex        =   0
      Top             =   2040
      Width           =   1230
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   5130
      TabIndex        =   1
      Top             =   2040
      Width           =   1230
   End
End
Attribute VB_Name = "frmEMSS315p"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS315p"
Private Const TITLE_NAME = "เลือกข้อมูลการพิมพ์"
Private Const SCREEN_ID = "EMSS315p"

Private mFlagToFile As Boolean
Private mPathName As String

Public Property Let FlagToFile(flag As Boolean)
   mFlagToFile = flag
End Property

Public Property Let PathName(pName As String)
   mPathName = pName
End Property

Private Sub cmdChoose_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim mClsReport As clsReport
   Dim ErrCode As Long
   Dim sSPID As String
   Dim sDateTime As String
   Dim strReportCaption As String
   Dim strServiceOption As String
   Dim strBudgetYear As String
   
   
   If optPrint2.value Then
      If GetLenght(txtYear.Text) = 0 Then
         MsgBox GetMsg(Missing_Data, "ปีงบประมาณ"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.enabled = True
         If txtYear.enabled Then
            txtYear.SetFocus
         End If
         GoTo BEFORE_EXIT
      ElseIf GetLenght(txtYear.Text) <> 4 Then
         MsgBox GetMsg(Invalid_Data, "ปีงบประมาณ"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.enabled = True
         If txtYear.enabled Then
            txtYear.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   sDateTime = GetServerUserDate(True)
   Set mClsReport = New clsRptEMSR313
   Load frmPreview
   Set mClsReport.VSPrinter = frmPreview.mSVSP

   If optPrint1.value Then
      strServiceOption = "1"
   ElseIf optPrint2.value Then
      strServiceOption = "2"
      If Not Validate_Date("01/01/" & txtYear.Text, True, , , False, False) Then
         MsgBox GetMsg(Invalid_Data, "ปีงบประมาณ"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.enabled = True
         If txtYear.enabled Then
            txtYear.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      strBudgetYear = txtYear.Text
   End If
   
   '===== Service Parameter ==========
   Call mClsReport.AddParam(Trim$(gUser.ORG_ID), "FROM_ORG_ID")
   Call mClsReport.AddParam(Trim$(gUser.ORG_ID), "TO_ORG_ID")
   Call mClsReport.AddParam(Trim$(strServiceOption), "SERVICE_OPTION")
   If optPrint2.value Then
      Call mClsReport.AddParam(Trim$(strBudgetYear), "BUDGET_YEAR")
   End If
   '===== Report Parameter ==========
   Call mClsReport.AddParam(sDateTime, "DATETIME")
   Call mClsReport.AddParam(Trim$(gUser.Org_Code & "-" & gUser.Org_SubCode), "ORG_CODE_SCODE")
   Call mClsReport.AddParam(Trim$(gUser.ORG_NAME), "ORG_NAME")
   Call mClsReport.AddParam(Trim$(gUser.Org_Code & "-" & gUser.Org_SubCode), "ORG_CODE_SCODE_TO")
   Call mClsReport.AddParam(Trim$(gUser.ORG_NAME), "ORG_NAME_TO")

   If mFlagToFile Then
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.FileName = Trim$(mPathName)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If

   If Not mClsReport.Previews(ErrCode) Then GoTo BEFORE_EXIT
   
   Unload Me
  Call Openform_Child(frmPreview, frmMain.hwnd, True)
  
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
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

   Unload Me
      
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

'-------------------------------------------------------------------------------------------------
'                                           Form_Event
'-------------------------------------------------------------------------------------------------
Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   
   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"
   Call InitForm_Style(Me, True, True)
   
   optPrint1.value = True
   cmdChoose.enabled = True
  
   Screen.MousePointer = vbDefault

   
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
   Set frmEMSS315p = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'##################################################################################################
'#####  Process Function  #####  Process Function  #####  Process Function  #####  Process Function
'##################################################################################################
Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
      If TypeOf obj Is MaskEdBox Then
         If obj.Text <> gConstMskDate Then
            obj.Text = gConstMskDate
         End If
      End If
   Next

   cmdChoose.enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optPrint1_Click()
On Error GoTo ErrHandle

   If optPrint1.value Then
      txtYear.Text = ""
      txtYear.enabled = False
      cmdChoose.enabled = True
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optPrint1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optPrint2_Click()
On Error GoTo ErrHandle

   If optPrint2.value Then
      txtYear.Text = ""
      txtYear.enabled = True
      cmdChoose.enabled = False
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optPrint2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_Change()
On Error GoTo ErrHandle
   
   If Len(txtYear.Text) < 4 Then
      cmdChoose.enabled = False
      Exit Sub
   End If
   
   cmdChoose.enabled = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


