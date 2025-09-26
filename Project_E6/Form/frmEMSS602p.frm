VERSION 5.00
Begin VB.Form frmEMSS602p 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "พิมพ์เอกสาร [EMSS602p]"
   ClientHeight    =   1755
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   4800
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1755
   ScaleWidth      =   4800
   ShowInTaskbar   =   0   'False
   Begin VB.Frame frmRptType 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ประเภทเอกสารที่ต้องการพิมพ์"
      Height          =   1185
      Left            =   80
      TabIndex        =   1
      Top             =   100
      Width           =   4660
      Begin VB.OptionButton optType2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ขอบเขตงาน/รายละเอียดคุณลักษณะเฉพาะ"
         Height          =   375
         Left            =   165
         TabIndex        =   4
         Top             =   720
         Width           =   3375
      End
      Begin VB.OptionButton optType1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "รายละเอียดแสดงชนิดและจำนวนสิ่งของที่ต้องการซื้อ / จ้าง"
         Height          =   375
         Left            =   165
         TabIndex        =   3
         Top             =   300
         Value           =   -1  'True
         Width           =   4335
      End
      Begin VB.OptionButton optType3 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ตารางแสดงราคากลาง (ราคาอ้างอิง) ในการจัดซื้อ"
         Height          =   375
         Left            =   165
         TabIndex        =   2
         Top             =   1140
         Visible         =   0   'False
         Width           =   3735
      End
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   3510
      TabIndex        =   0
      Top             =   1320
      Width           =   1215
   End
End
Attribute VB_Name = "frmEMSS602p"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME As String = "frmEMSS602p"
Private Const SCREEN_ID = "EMSS602p"
Private Const TITLE_NAME = "พิมพ์ใบแนบ"

Private mClsReport As ClsReport

Private mSelected As Boolean
Private mDataFlag As String

'###############################################
'##                                              Property                                                    ##
'###############################################

Public Property Get P_SELECTED() As Boolean
   P_SELECTED = mSelected
End Property

Public Property Get P_DATA_FLAG() As String
   P_DATA_FLAG = mDataFlag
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

   Call InitForm_Style(Me, True, True, frmSearch:=False)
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
      mDataFlag = "G" 'รายละเอียดแสดงชนิดและจำนวนสิ่งของที่ต้องการซื้อ / จ้าง
   ElseIf optType2.value Then
      mDataFlag = "T" 'ขอบเขตงาน/รายละเอียดคุณลักษณะเฉพาะ
'   ElseIf optType3.value Then
'      mDataFlag = "" 'ตารางแสดงราคากลาง (ราคาอ้างอิง) ในการจัดซื้อ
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
  Index = Index + 1
   optType1.tabIndex = Index
  Index = Index + 1
   optType2.tabIndex = Index

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub InitialData()
On Error GoTo ErrHandle

   mSelected = False

   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"

   optType3.Visible = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialData")
   Err.Raise gErrhandler.LastErrNo, "InitialData", gErrhandler.LastErrMsg
End Sub
