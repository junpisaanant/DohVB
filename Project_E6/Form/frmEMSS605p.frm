VERSION 5.00
Begin VB.Form frmEMSS605p 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "พิมพ์ใบสั่งซื้อ / สั่งจ้าง (พ.1-28)"
   ClientHeight    =   1785
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   3225
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1785
   ScaleWidth      =   3225
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fraDateFormat 
      BackColor       =   &H00FFFFFF&
      Height          =   1215
      Left            =   100
      TabIndex        =   1
      Top             =   100
      Width           =   3015
      Begin VB.OptionButton optType2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ไม่แสดงวันที่จัดทำ พ.1-28"
         Height          =   375
         Left            =   240
         TabIndex        =   3
         Top             =   660
         Width           =   2535
      End
      Begin VB.OptionButton optType1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "แสดงวันที่จัดทำ พ.1-28"
         Height          =   375
         Left            =   240
         TabIndex        =   2
         Top             =   240
         Width           =   2535
      End
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   1900
      TabIndex        =   0
      Top             =   1380
      Width           =   1215
   End
End
Attribute VB_Name = "frmEMSS605p"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME As String = "frmEMSS605p"
Private Const SCREEN_ID = "EMSS605p"
Private Const TITLE_NAME = "พิมพ์ใบสั่งซื้อ / สั่งจ้าง (พ.1-28)"

Private mClsReport As ClsReport

Private mSelected As Boolean
Private mPrintDate As String

'###############################################
'##                                              Property                                                    ##
'###############################################

Public Property Get P_SELECTED() As Boolean
   P_SELECTED = mSelected
End Property

Public Property Get P_PRINT_DATE() As String
   P_PRINT_DATE = mPrintDate
End Property

'###############################################
'##                                          Form Event                                                  ##
'###############################################

Private Sub Form_Load()
On Error GoTo ErrHandle
   
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call InitForm_Style(Me, frmSearch:=False)
   Call SetControlProperty
   Call SetTabIndex
   Call InitialData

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

Private Sub Form_Unload(CANCEL As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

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

'###############################################
'##                                Command Button Event                                    ##
'###############################################

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If optType1.value Then
      mPrintDate = "Y" 'แสดงวันที่จัดทำ พ.1-28
   ElseIf optType2.value Then
      mPrintDate = "N" 'ไม่แสดงวันที่จัดทำ พ.1-28
   End If
   
   mSelected = True

   Me.Hide

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'###############################################
'##                                         Sub & Function                                            ##
'###############################################

Private Sub SetControlProperty()
On Error GoTo ErrHandle

   'Call ResetControlProperty(Me)

   Me.Top = (Screen.Height - Me.Height) / 2
   Me.Left = (Screen.Width - Me.Width) / 2
   Screen.MousePointer = vbDefault

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetControlProperty")
   Err.Raise gErrhandler.LastErrNo, "SetControlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle

   Dim Index As Integer

   Index = 0
   cmdPrint.tabIndex = Index

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub InitialData()
On Error GoTo ErrHandle

   mSelected = False

   Me.Caption = TITLE_NAME '& " [" & SCREEN_ID & "]"

   optType1.value = vbChecked
   optType2.value = vbUnchecked

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialData")
   Err.Raise gErrhandler.LastErrNo, "InitialData", gErrhandler.LastErrMsg
End Sub

