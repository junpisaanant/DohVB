VERSION 5.00
Begin VB.Form frmACCL06 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   Caption         =   "รูปแบบการแสดงข้อมูล การลงบัญชี [ACCL06]"
   ClientHeight    =   2100
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   5220
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2100
   ScaleWidth      =   5220
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   4185
      TabIndex        =   4
      Top             =   1680
      Width           =   975
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "ตกลง"
      Height          =   375
      Left            =   60
      TabIndex        =   3
      Top             =   1680
      Width           =   975
   End
   Begin VB.Frame fraSelect 
      BackColor       =   &H00FFFFFF&
      Height          =   1455
      Left            =   60
      TabIndex        =   0
      Top             =   120
      Width           =   5100
      Begin VB.OptionButton optFull 
         BackColor       =   &H00FFFFFF&
         Caption         =   "แสดงคู่บัญชีทั้งหมดที่เกี่ยวข้องกับเอกสารฉบับนี้ (แสดงทุกขั้นตอนการทำงาน)"
         Height          =   495
         Left            =   200
         TabIndex        =   2
         Top             =   720
         Width           =   4575
      End
      Begin VB.OptionButton optOwn 
         BackColor       =   &H00FFFFFF&
         Caption         =   "แสดงเฉพาะคู่บัญชีตามขั้นตอนการทำงานของหน้าจอ"
         Height          =   375
         Left            =   200
         TabIndex        =   1
         Top             =   240
         Width           =   4575
      End
   End
End
Attribute VB_Name = "frmACCL06"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCL06"
Private Const SCREEN_ID = "ACCL06"
Private Const TITLE_NAME = "รูปแบบการแสดงข้อมูล การลงบัญชี"
Private m_Cancel As Boolean
Private mDocID As String
Private mServiceOption As String
Private mNotSelectOwn As Boolean

Public Property Get SelectCancel() As Boolean
   SelectCancel = m_Cancel
End Property

Public Property Get ServiceOption() As String
   ServiceOption = mServiceOption
End Property

Public Property Let P_DOC_ID(sDocId As String)
   mDocID = sDocId
End Property

Public Property Let P_NOT_SELECT_OWN(bNotSelectOwn As Boolean)
   mNotSelectOwn = bNotSelectOwn
End Property

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   
   m_Cancel = True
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

Private Sub cmdOK_Click()
On Error GoTo ErrHandle
Dim frm As frmJournalTracking
Dim test As Boolean
   If Not mLock.LockUI Then
      Exit Sub
   End If

   test = optOwn.value
   If optOwn.value = True Then
      mServiceOption = "T"
   ElseIf optFull.value = True Then
      mServiceOption = "A"
   End If
   
   m_Cancel = False
 
Unload Me
      
BEFORE_EXIT:
   
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearchEX_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"
      
   Call InitForm_Style(Me, True, True)
   Call CenterForm(Me)

   optOwn.value = True

   If mNotSelectOwn = True Then
      optOwn.value = False
      optOwn.Enabled = False

      optFull.value = True
   End If

   m_Cancel = False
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

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub



Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
m_Cancel = True
Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub
