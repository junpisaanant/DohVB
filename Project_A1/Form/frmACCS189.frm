VERSION 5.00
Begin VB.Form frmACCS189 
   BackColor       =   &H00FFFFFF&
   Caption         =   "ประเภทการ Export ข้อมูล"
   ClientHeight    =   1455
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5595
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   1455
   ScaleWidth      =   5595
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   4320
      TabIndex        =   2
      Top             =   1020
      Width           =   1245
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "ตกลง"
      Height          =   375
      Left            =   60
      TabIndex        =   1
      Top             =   1020
      Width           =   1245
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   1065
      Left            =   0
      TabIndex        =   0
      Top             =   -90
      Width           =   5655
      Begin VB.OptionButton optExportType 
         BackColor       =   &H00FFFFFF&
         Caption         =   "หน่วยงานเป็นคอลัมน์"
         Height          =   195
         Index           =   1
         Left            =   270
         TabIndex        =   4
         Top             =   660
         Width           =   4065
      End
      Begin VB.OptionButton optExportType 
         BackColor       =   &H00FFFFFF&
         Caption         =   "หน่วยงานเป็นแถว (เพื่อแก้ไขข้อมูล และ "
         Height          =   375
         Index           =   0
         Left            =   270
         TabIndex        =   3
         Top             =   180
         Width           =   5235
      End
   End
End
Attribute VB_Name = "frmACCS189"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME As String = "frmACCS189"
Private Const SCREEN_ID  As String = "ACCS189"
Private Const TITLE_NAME As String = "ประเภทการ Export ข้อมูล"

Private Const ORG_ROW_OPT As Integer = 0
Private Const ORG_COLUMN_OPT As Integer = 1

Private Const ORG_ROW_TYPE As String = "R"
Private Const ORG_COLUMN_TYPE As String = "C"

Private mSelect As Boolean
Private mExportType As String
Private mImportName As String
Private mLock As clsLockUI

Public Property Let P_IMPORT_NAME(val As String)
   mImportName = val
End Property

Public Property Get P_SELECT() As Boolean
   P_SELECT = mSelect
End Property

Public Property Get P_EXPORT_TYPE() As String
   P_EXPORT_TYPE = mExportType
End Property

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   Call DoExit
   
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
   
   Call SelectData
   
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

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Me.tag = SCREEN_ID
   Call InitForm_Style(Me, True, True)
   
   optExportType(ORG_ROW_OPT).Caption = optExportType(ORG_ROW_OPT).Caption & mImportName & ")"
   optExportType(ORG_ROW_OPT).value = True
   
   Call CenterForm(Me)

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

Private Sub SelectData()
On Error GoTo ErrHandle

   If optExportType(ORG_ROW_OPT).value Then
      mExportType = ORG_ROW_TYPE
   ElseIf optExportType(ORG_COLUMN_OPT).value Then
      mExportType = ORG_COLUMN_TYPE
   End If
   
   mSelect = True
   
   Call DoExit
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectData")
   Err.Raise gErrhandler.LastErrNo, "SelectData", gErrhandler.LastErrMsg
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
