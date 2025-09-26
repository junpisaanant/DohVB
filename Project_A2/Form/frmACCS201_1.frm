VERSION 5.00
Begin VB.Form frmACCS201_1 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ส่งกลับข้อมูลการนำส่งเงิน [ACCS201_1]"
   ClientHeight    =   3105
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   9225
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3105
   ScaleWidth      =   9225
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   3045
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   9170
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Height          =   2325
         Left            =   90
         TabIndex        =   3
         Top             =   90
         Width           =   9030
         Begin EMS.SmartTextBox txtReturnReason 
            Height          =   1575
            Left            =   2040
            TabIndex        =   4
            Top             =   600
            Width           =   6855
            _ExtentX        =   12091
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   0
            MultiLine       =   -1  'True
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
         Begin EMS.SmartTextBox txtReturnDate 
            Height          =   315
            Left            =   2040
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   240
            Width           =   945
            _ExtentX        =   1667
            _ExtentY        =   556
            Alignment       =   2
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
         Begin VB.Label lblOrg 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่ส่งกลับ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1155
            TabIndex        =   7
            Top             =   300
            Width           =   780
         End
         Begin VB.Label lblReturnReason 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เหตุผลการส่งกลับ / รายละเอียดที่ต้องแก้ไข"
            ForeColor       =   &H00FF0000&
            Height          =   435
            Left            =   165
            TabIndex        =   6
            Top             =   600
            Width           =   1770
            WordWrap        =   -1  'True
         End
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ยกเลิก"
         Height          =   375
         Left            =   7785
         TabIndex        =   2
         Top             =   2550
         Width           =   1335
      End
      Begin VB.CommandButton cmdSave 
         Caption         =   "บันทึก"
         Height          =   375
         Left            =   6330
         TabIndex        =   1
         Top             =   2550
         Width           =   1335
      End
   End
End
Attribute VB_Name = "frmACCS201_1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS201_1"
Private Const SCREEN_ID = "ACCS201_1"
Private Const TITLE_NAME = "ส่งกลับข้อมูลการนำส่งเงิน"

Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private mLock As ClsLockUI
Private m_CANCEL As Boolean
Private mSendTreasueyID As String
Private mSendTreasueyNo As String
Private mReturnDate As String
Private mReturnReason As String
Private mBudgetYear As String
Private mEnable As Boolean

Public Property Let P_SEND_TREASURY_ID(sVal As String)
   mSendTreasueyID = sVal
End Property

Public Property Let P_SEND_TREASURY_NO(sVal As String)
   mSendTreasueyNo = sVal
End Property

Public Property Let P_RETURN_DATE(sVal As String)
   mReturnDate = sVal
End Property

Public Property Let P_RETURN_REASON(sVal As String)
   mReturnReason = sVal
End Property

Public Property Let P_BUDGET_YEAR(sVal As String)
   mBudgetYear = sVal
End Property

Public Property Let P_ENABLE(sVal As Boolean)
   mEnable = sVal
End Property

Public Property Get P_CANCEL() As Boolean
   P_CANCEL = m_CANCEL
End Property

'================================= Sub Program =================================

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabindex()
On Error GoTo ErrHandle

   Dim Index As Integer
   
   Index = 0
   txtReturnReason.TabIndex = Index
   Index = Index + 1
   cmdSave.TabIndex = Index
   Index = Index + 1
   cmdCancel.TabIndex = Index
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub SetProperty()
On Error GoTo ErrHandle

   Dim i As Long

   txtReturnReason.Enabled = mEnable
   txtReturnReason.alignment = vbLeftJustify
   txtReturnReason.InputStyle = eNormal
   txtReturnReason.MaxLength = 500
   txtReturnReason.MaxValue = 0
   
  
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetProperty")
   err.Raise gErrhandler.LastErrNo, "SetProperty", gErrhandler.LastErrMsg
End Sub

Private Sub InitData()
On Error GoTo ErrHandle

   Call InitForm_Style(Me, True, True, True)
   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"

   If mEnable Then
        cmdSave.Visible = True
        cmdCancel.Caption = "ยกเลิก"
   Else
        cmdSave.Visible = False
        cmdCancel.Caption = "ออก"
   End If
   
   txtReturnDate.Text = mReturnDate
   txtReturnReason.Text = mReturnReason
   
   m_CANCEL = True
     
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initData")
   err.Raise gErrhandler.LastErrNo, "initData", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
   
   Dim eERR As Enum_ErrorType
   
   If Trim$(txtReturnReason.Text) = "" Then
      MsgBox GetMsg(Missing_Data, lblReturnReason.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtReturnReason.Visible And txtReturnReason.Enabled Then
         txtReturnReason.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
      
   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function SaveData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   
   SaveData = False
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "SEND_TREASURY_ID", mSendTreasueyID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SEND_TREASURY_NO", mSendTreasueyNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RETURN_REASON", txtReturnReason.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT
                  
   If Not modUtil.CallService(gSaSc, "A2_ReturnReceiptRv", pSASD, rcode, CALL_SERVICE_TIMEOUT, Add_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
     
   SaveData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "SaveData")
   err.Raise gErrhandler.LastErrNo, "SaveData", gErrhandler.LastErrMsg
End Function

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle

   m_CANCEL = True
   Call DoExit

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ValidateData Then
      GoTo BEFORE_EXIT
   End If
   
    If Not SaveData Then
     GoTo BEFORE_EXIT
    End If
     
   m_CANCEL = True
   Call DoExit
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSave_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'==================================== Event ====================================

Private Sub Form_Load()
On Error GoTo ErrHandle
   
   Set mLock = New ClsLockUI
   Call mLock.Init(Me)
   
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SetProperty
   Call SetTabindex
   Call InitData

   Call CenterForm(Me)
   mLock.UnlockUI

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





