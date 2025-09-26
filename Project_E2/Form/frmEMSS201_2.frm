VERSION 5.00
Begin VB.Form frmEMSS201_2 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "แสดงรายละเอียดอัตราค่าเช่า"
   ClientHeight    =   1395
   ClientLeft      =   105
   ClientTop       =   675
   ClientWidth     =   6285
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1395
   ScaleWidth      =   6285
   StartUpPosition =   1  'CenterOwner
   Begin VB.CheckBox chkAdjInstalNo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เก็บตามวันที่ในสัญญา"
      Height          =   315
      Index           =   1
      Left            =   1950
      TabIndex        =   0
      Top             =   540
      Width           =   1875
   End
   Begin VB.CheckBox chkAdjInstalNo 
      BackColor       =   &H00FFFFFF&
      Height          =   315
      Index           =   0
      Left            =   3870
      TabIndex        =   1
      Top             =   540
      Width           =   2145
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "ยืนยัน"
      Height          =   375
      Left            =   1950
      TabIndex        =   2
      Top             =   960
      Width           =   1230
   End
   Begin EMS.SmartTextBox txtInstalType 
      Height          =   315
      Left            =   1965
      TabIndex        =   5
      TabStop         =   0   'False
      Top             =   120
      Width           =   1875
      _ExtentX        =   3307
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
   Begin VB.CommandButton cmdEnd 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   3240
      TabIndex        =   3
      Top             =   960
      Width           =   1230
   End
   Begin EMS.SmartTextBox txtAdjInstalNo 
      Height          =   315
      Left            =   4830
      TabIndex        =   6
      TabStop         =   0   'False
      Top             =   120
      Width           =   525
      _ExtentX        =   926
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
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      Caption         =   "ตั้งแต่งวดที่"
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   3960
      TabIndex        =   7
      Top             =   150
      Width           =   825
   End
   Begin VB.Label Label11 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      Caption         =   "แก้ไขงวดการเก็บค่าเช่า"
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   180
      TabIndex        =   4
      Top             =   180
      Width           =   1725
   End
End
Attribute VB_Name = "frmEMSS201_2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS201_2"
Private Const SCREEN_ID = "EMSS201_2"
Private Const TITLE_NAME = "แก้ไขวันที่เก็บค่าเช่า"
Private mCancel As Boolean

Private Const ADJ_INSTAL_NONE = 1
Private Const ADJ_INSTAL_YES = 0
Private m_nLockFilling As Long

Public Property Get pCancel() As Boolean
   pCancel = mCancel
End Property

Private Sub chkAdjInstalNo_Click(Index As Integer)
On Error GoTo ErrHandle
   If IsFilling Then Exit Sub
   
   Call LockFilling
   Select Case Index
      Case ADJ_INSTAL_NONE
            If val(chkAdjInstalNo(ADJ_INSTAL_NONE).value) <> 0 Then
               chkAdjInstalNo(ADJ_INSTAL_YES).value = vbUnchecked
            End If
      Case ADJ_INSTAL_YES
            If val(chkAdjInstalNo(ADJ_INSTAL_YES).value) <> 0 Then
               chkAdjInstalNo(ADJ_INSTAL_NONE).value = vbUnchecked
            End If
   End Select
   
BEFORE_EXIT:
   Call UnLockFilling
   Exit Sub
ErrHandle:
   Call UnLockFilling
   Call gErrhandler.LogError(MODULE_NAME, "chkAdjInstalNo_Click")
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
   
   If Not E2_UpdInstalRent Then GoTo BEFORE_EXIT
   
   mCancel = False
   Me.Hide
   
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
Private Function E2_UpdInstalRent() As Boolean
On Error GoTo ErrHandle
Dim pSASD_In As Long
Dim pSASD_Out As Long

   pSASD_In = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD_In) Then GoTo BEFORE_EXIT
   
'   GET_STRING(in,"RENT_ID",in_rent_id,nul)
'   GET_STRING(in,"USER_NAME",in_user_name,nul)
'   GET_STRING(in,"RENT_KEEP_DAY",in_rent_keep_day,nul)
'   GET_STRING(in,"BUDGET_EQUIP_TYPE",in_budget_equip_type,nul)

   
   If Not SASDAddVar(gSASc, pSASD_In, "RENT_ID", txtInstalType.tag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "RENT_KEEP_DAY", IIf(val(chkAdjInstalNo(0).value) <> 0, "1", "0")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not CallService(gSASc, "E2_UpdInstalRent", pSASD_In, pSASD_Out, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSASc, pSASD_Out) Then GoTo BEFORE_EXIT
  
   
   E2_UpdInstalRent = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E2_UpdInstalRent")
   Err.Raise gErrhandler.LastErrNo, "E2_UpdInstalRent", gErrhandler.LastErrMsg
End Function
Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call InitForm_Style(Me, True, True, True)
   mCancel = True
   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"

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
   Set frmEMSS201_2 = Nothing
End Sub

Private Sub cmdEnd_Click()
   Me.Hide
End Sub


Private Function IsFilling() As Boolean
   IsFilling = (m_nLockFilling > 0)
End Function
Private Sub LockFilling()
   m_nLockFilling = m_nLockFilling + 1
End Sub
Private Sub UnLockFilling()
   m_nLockFilling = m_nLockFilling - 1
End Sub
