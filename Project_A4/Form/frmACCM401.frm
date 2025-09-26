VERSION 5.00
Begin VB.Form frmACCM401 
   BackColor       =   &H80000014&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7275
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11790
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7275
   ScaleWidth      =   11790
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdEnd 
      Caption         =   "กลับเมนูก่อนหน้า"
      Height          =   495
      Left            =   9840
      TabIndex        =   6
      Top             =   6615
      Width           =   1815
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6525
      Left            =   60
      TabIndex        =   7
      Top             =   30
      Width           =   11610
      Begin VB.CommandButton cmdMenu 
         Caption         =   "ลงทะเบียนคุมสินทรัพย์ กลุ่มครุภัณฑ์สำรวจ"
         Height          =   495
         Index           =   5
         Left            =   3645
         TabIndex        =   1
         Top             =   1800
         Width           =   4560
      End
      Begin VB.CommandButton cmdMenu 
         Caption         =   "ลงทะเบียนคุมสินทรัพย์ กลุ่มอาคารสถานที่ กรณีต่อเติมอาคาร"
         Height          =   495
         Index           =   2
         Left            =   3645
         TabIndex        =   3
         Top             =   2940
         Width           =   4560
      End
      Begin VB.CommandButton cmdMenu 
         Caption         =   "ตรวจสอบทะเบียนคุมสินทรัพย์ กลุ่มวัสดุคงเหลือ (อะไหล่)"
         Height          =   495
         Index           =   4
         Left            =   3645
         TabIndex        =   5
         Top             =   4080
         Width           =   4560
      End
      Begin VB.CommandButton cmdMenu 
         Caption         =   "ตรวจสอบทะเบียนคุมสินทรัพย์ กลุ่มเครื่องจักรกล"
         Height          =   495
         Index           =   3
         Left            =   3645
         TabIndex        =   4
         Top             =   3510
         Width           =   4560
      End
      Begin VB.CommandButton cmdMenu 
         Caption         =   "ลงทะเบียนคุมสินทรัพย์ กลุ่มอาคารสถานที่"
         Height          =   495
         Index           =   1
         Left            =   3645
         TabIndex        =   2
         Top             =   2370
         Width           =   4560
      End
      Begin VB.CommandButton cmdMenu 
         Caption         =   "ลงทะเบียนคุมสินทรัพย์ กลุ่มเครื่องใช้สำนักงาน"
         Height          =   495
         Index           =   0
         Left            =   3645
         TabIndex        =   0
         Top             =   1230
         Width           =   4560
      End
   End
End
Attribute VB_Name = "frmACCM401"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCM401"
Private Const SCREEN_ID = "ACCM401"
Private Const TITLE_NAME = "เมนูลงทะเบียนคุมสินทรัพย์"

Private SCREEN_NO As String

Private Enum eMnu
   mnuOffice = 0
   mnuBuilding
   mnuBuildingAdd
   mnuMachine
   mnuMaterial
   mnuSurvey
End Enum

Private Sub cmdClose_Click()
On Error GoTo ErrHandle

   End
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEnd_Click()
On Error GoTo ErrHandle

    Unload Me
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEnd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdMenu_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Select Case Index
      Case eMnu.mnuOffice
         Call Openform_Child(frmACCS401, frmMain.hWnd, True)
      Case eMnu.mnuBuilding
         Call Openform_Child(frmACCS402, frmMain.hWnd, True)
      Case eMnu.mnuBuildingAdd
         Call Openform_Child(frmACCS403, frmMain.hWnd, True)
      Case eMnu.mnuMachine
         Call Openform_Child(frmACCS404, frmMain.hWnd, True)
      Case eMnu.mnuMaterial
         Call Openform_Child(frmACCS405, frmMain.hWnd, True)
      Case eMnu.mnuSurvey
         Call Openform_Child(frmACCS439, frmMain.hWnd, True)
   End Select
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdData_Eng_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

   SCREEN_NO = "ACCM401"
   Me.tag = SCREEN_NO
   
   cmdMenu(eMnu.mnuOffice).tag = "ACCS401"
   cmdMenu(eMnu.mnuBuilding).tag = "ACCS402"
   cmdMenu(eMnu.mnuBuildingAdd).tag = "ACCS403"
   cmdMenu(eMnu.mnuMachine).tag = "ACCS404"
   cmdMenu(eMnu.mnuMaterial).tag = "ACCS405"
   cmdMenu(eMnu.mnuSurvey).tag = "ACCS439"

   Call InitForm_Style(Me, True, True)
   Frame1.BackColor = &HE8EFE0
   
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
   Set frmACCM401 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

