VERSION 5.00
Begin VB.Form frmEMSS503_1 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "เพิ่มข้อมูลอนุมัติเครื่องจักรกลซ่อมปรับปรุงสภาพ"
   ClientHeight    =   1785
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   5625
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1785
   ScaleWidth      =   5625
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdExit 
      Caption         =   "ยกเลิก"
      Height          =   390
      Left            =   4380
      TabIndex        =   6
      Top             =   1350
      Width           =   1185
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "ตกลง"
      Height          =   390
      Left            =   30
      TabIndex        =   5
      Top             =   1350
      Width           =   1100
   End
   Begin VB.Frame fra1 
      BackColor       =   &H00FFFFFF&
      Height          =   1245
      Left            =   30
      TabIndex        =   0
      Top             =   0
      Width           =   5565
      Begin VB.OptionButton optN 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ระหว่างปี"
         Height          =   255
         Left            =   1230
         TabIndex        =   2
         Top             =   570
         Width           =   1005
      End
      Begin VB.OptionButton optY 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ประจำปี"
         Height          =   255
         Left            =   210
         TabIndex        =   1
         Top             =   570
         Width           =   1035
      End
      Begin EMS.SmartTextBox txtYear 
         Height          =   315
         Left            =   3300
         TabIndex        =   3
         Top             =   540
         Width           =   660
         _extentx        =   1164
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         inputstyle      =   1
         maxlength       =   4
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         fixlength       =   0
         textfont        =   "frmEMSS503_1.frx":0000
         textfont        =   "frmEMSS503_1.frx":002C
         alignment       =   2
         alignment       =   2
      End
      Begin EMS.SmartTextBox txtPeriod 
         Height          =   315
         Left            =   4680
         TabIndex        =   7
         Top             =   540
         Width           =   660
         _extentx        =   1164
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         inputstyle      =   1
         maxlength       =   4
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         fixlength       =   0
         textfont        =   "frmEMSS503_1.frx":0058
         textfont        =   "frmEMSS503_1.frx":0084
         alignment       =   2
         alignment       =   2
      End
      Begin VB.Label lblPeriod 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ครั้งที่"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   4230
         TabIndex        =   8
         Top             =   570
         Width           =   375
      End
      Begin VB.Label lblYear 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   2370
         TabIndex        =   4
         Top             =   570
         Width           =   870
      End
   End
End
Attribute VB_Name = "frmEMSS503_1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME As String = "frmEMSS503_1"
Private Const SCREEN_ID = "EMSS503_1"
Private Const TITLE_NAME = "เพิ่มข้อมูลอนุมัติเครื่องจักรกลซ่อมปรับปรุงสภาพ"

Private mLock As clsLockUI

Private mPlanApprID As String
Private mBudgetYear As String
Private mSelectOK As Boolean


Public Property Get PlanApprID() As String
   PlanApprID = mPlanApprID
End Property

Public Property Get BudgetYear() As String
   BudgetYear = mBudgetYear
End Property

Public Property Get SelectOK() As Boolean
   SelectOK = mSelectOK
End Property

'================================== EVENT FORM ======================================

Private Sub Form_Load()
On Error GoTo ErrHandle

   Set mLock = New clsLockUI
   Call mLock.init(Me)

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"
   
   Call InitForm_Style(Me, True, True)
   
   optY.value = True
   lblPeriod.ForeColor = CONST_TEXT_BLACK
   txtPeriod.enabled = False
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   Unload Me
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOk_Click()
On Error GoTo ErrHandle
   
   If Not Validate Then
      GoTo BEFORE_EXIT
   End If
   
   If Not InsPlanRepairAppr Then
      GoTo BEFORE_EXIT
   End If
   
   mBudgetYear = Trim$(txtYear.Text)
   mSelectOK = True
   
   Unload Me
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdOk_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function Validate() As Boolean
On Error GoTo ErrHandle
   
   Validate = False
   
   If optN.value = False And optY.value = False Then
      MsgBox GetMsg(Reguire_OptionButton, "ประจำปี หรือ ระหว่างปี"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.enabled = True
      If optY.enabled Then
         optY.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(txtYear.Text) = 0 Then
      MsgBox GetMsg(Missing_Data, "ปีงบประมาณ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.enabled = True
      If txtYear.enabled Then
         txtYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   ElseIf Not IsNumeric(txtYear.Text) Then
      MsgBox GetMsg(Invalid_Data, "ปีงบประมาณ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.enabled = True
      If txtYear.enabled Then
         txtYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   ElseIf Len(txtYear.Text) <> 4 Then
      MsgBox GetMsg(Invalid_Data, "ปีงบประมาณ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.enabled = True
      If txtYear.enabled Then
         txtYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If optN.value = True Then
      If Len(txtPeriod.Text) = 0 Then
         MsgBox GetMsg(Missing_Data, "ครั้งที่"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.enabled = True
         If txtPeriod.enabled Then
            txtPeriod.SetFocus
         End If
         GoTo BEFORE_EXIT
      ElseIf Not IsNumeric(txtPeriod.Text) Then
         MsgBox GetMsg(Invalid_Data, "ครั้งที่"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.enabled = True
         If txtPeriod.enabled Then
            txtPeriod.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   Validate = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate")
   err.Raise gErrhandler.LastErrNo, "Validate", gErrhandler.LastErrMsg
End Function

Private Function InsPlanRepairAppr() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim FlagYear As String

   InsPlanRepairAppr = False

   If optY.value = True Then
      FlagYear = FLAG_Y
   Else
      FlagYear = FLAG_N
   End If
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", Trim$(txtYear.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "FLAG_APPR_YEARLY", FlagYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "PERIOD", Trim$(txtPeriod.Text)) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSASc, "E5_InsPlanRepairAppr", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSASc, rcode) Then GoTo BEFORE_EXIT
   
   mPlanApprID = gSASc.SASDGetValue(rcode, "PLAN_APPR_ID")
   
   InsPlanRepairAppr = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "InsPlanRepairAppr")
   err.Raise gErrhandler.LastErrNo, "InsPlanRepairAppr", gErrhandler.LastErrMsg
End Function


Private Sub optY_Click()
On Error GoTo ErrHandle
   
   lblPeriod.ForeColor = CONST_TEXT_BLACK
   txtPeriod.enabled = False
   txtPeriod.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optY_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optN_Click()
On Error GoTo ErrHandle
   
   lblPeriod.ForeColor = CONST_TEXT_BLUE
   txtPeriod.enabled = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optN_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
