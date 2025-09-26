VERSION 5.00
Begin VB.Form frmACCS507p 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Form1"
   ClientHeight    =   975
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4500
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   975
   ScaleWidth      =   4500
   StartUpPosition =   1  'CenterOwner
   Begin VB.OptionButton optSumFlagA 
      BackColor       =   &H00FFFFFF&
      Caption         =   "งบหลังการปรับปรุง"
      Height          =   285
      Left            =   2400
      TabIndex        =   1
      Top             =   180
      Width           =   1725
   End
   Begin VB.OptionButton optSumFlagB 
      BackColor       =   &H00FFFFFF&
      Caption         =   "งบก่อนการปรับปรุง"
      Height          =   285
      Left            =   480
      TabIndex        =   0
      Top             =   150
      Width           =   1725
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "ตกลง"
      Enabled         =   0   'False
      Height          =   375
      Left            =   60
      TabIndex        =   2
      Top             =   540
      Width           =   1215
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   3270
      TabIndex        =   3
      Top             =   540
      Width           =   1215
   End
End
Attribute VB_Name = "frmACCS507p"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS507p"
Private Const SCREEN_ID = "ACCS507p"
Private Const TITLE_NAME = "ประเภทการประมวลผล"
Private mLock As clsLockUI
'suml_flag
'A = งบหลังการปรับปรุง
'b = งบก่อนการปรับปรุง

Private m_sumflag As String
Private m_Cancel As Boolean

Public Property Get sumflag() As String
   sumflag = m_sumflag
End Property

Public Property Get Cancel() As Boolean
   Cancel = m_Cancel
End Property


Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   Me.Hide
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle
   
   m_Cancel = False
   
   If optSumFlagB Then
      m_sumflag = "B"
   Else
      m_sumflag = "A"
   End If
   Me.Hide
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelect_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"
   Call InitForm_Style(Me, True, True)
   Call CenterForm(Me)
   m_Cancel = True
   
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
