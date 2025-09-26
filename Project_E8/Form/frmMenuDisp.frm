VERSION 5.00
Begin VB.Form frmMenuDisp 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7965
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   13110
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7965
   ScaleWidth      =   13110
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fraMainMenu 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   7245
      Left            =   15
      TabIndex        =   0
      Top             =   -60
      Width           =   11730
      Begin VB.CommandButton cmdSurveyDisposal 
         Caption         =   "จำหน่าย ครุภัณฑ์สำรวจ"
         Height          =   675
         Left            =   3600
         TabIndex        =   3
         Top             =   2160
         Width           =   3720
      End
      Begin VB.CommandButton cmdOffDisposal 
         Caption         =   "จำหน่าย ครุภัณฑ์สำนักงาน"
         Height          =   675
         Left            =   3600
         TabIndex        =   2
         Top             =   1410
         Width           =   3720
      End
      Begin VB.CommandButton cmdBack 
         Caption         =   "กลับสู่เมนูก่อนหน้า"
         Height          =   495
         Left            =   8745
         TabIndex        =   1
         Top             =   6345
         Width           =   1995
      End
      Begin VB.Shape ShapeMain 
         BackColor       =   &H00E0E0E0&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00000000&
         FillColor       =   &H00FFFFFF&
         FillStyle       =   0  'Solid
         Height          =   6885
         Left            =   90
         Top             =   90
         Width           =   11355
      End
   End
End
Attribute VB_Name = "frmMenuDisp"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmMenuDisp"
Private Const SCREEN_ID = "EMSM800"
Private Const TITLE_NAME = "เมนู การจำหน่ายครุภัณฑ์"

Private Const SHAPE_LEFT = 0
Private Const SHAPE_WIDTH = 11710
Private Const SHAPE_TOP = 0
Private Const SHAPE_HEIGTH = 7250

Public Event UnloadForm()

Private WithEvents frmOffEqDispMenu As frmMainMenuD0
Attribute frmOffEqDispMenu.VB_VarHelpID = -1
Private WithEvents frmSurveyEqDispMenu As frmMainMenuD1
Attribute frmSurveyEqDispMenu.VB_VarHelpID = -1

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

   Call ControlPermission
   Call InitForm_Style(Me, , True)
   Call SET_UI
   
   fraMainMenu.BackColor = COLOR_TAB_PANEL
   ShapeMain.FillColor = COLOR_TAB_PANEL
   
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

Private Sub cmdOffDisposal_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not frmOffEqDispMenu Is Nothing Then
      Set frmOffEqDispMenu = Nothing
   End If
   Set frmOffEqDispMenu = New frmMainMenuD0

   Call Openform_Child(frmOffEqDispMenu, frmMain.hwnd, True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOffDisposal_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSurveyDisposal_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not frmSurveyEqDispMenu Is Nothing Then
      Set frmSurveyEqDispMenu = Nothing
   End If
   Set frmSurveyEqDispMenu = New frmMainMenuD1

   Call Openform_Child(frmSurveyEqDispMenu, frmMain.hwnd, True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSurveyDisposal_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdBack_Click()
On Error GoTo ErrHandle

   Unload Me
   RaiseEvent UnloadForm
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdBack_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub frmOffEqDispMenu_UnloadForm()
   On Error GoTo ErrHandle

   If Not frmOffEqDispMenu Is Nothing Then
      Set frmOffEqDispMenu = Nothing
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "frmOffEqDispMenu_UnloadForm")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub frmSurveyEqDispMenu_UnloadForm()
   On Error GoTo ErrHandle

   If Not frmSurveyEqDispMenu Is Nothing Then
      Set frmSurveyEqDispMenu = Nothing
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "frmSurveyEqDispMenu_UnloadForm")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SET_UI()
On Error GoTo ErrHandle
Dim i As Integer
Dim iLeft As Integer
Dim iRight As Integer

Dim lastY As Double
Dim OffsetY As Double
Dim adjPos As Double
Dim adjBackPos As Double
Dim fraColWidth As Double

   ShapeMain.Top = SHAPE_TOP
   ShapeMain.left = SHAPE_LEFT
   ShapeMain.Width = SHAPE_WIDTH
   ShapeMain.Height = SHAPE_HEIGTH
   ShapeMain.BorderStyle = 0
   
   fraMainMenu.Height = ShapeMain.Height - 150
   fraMainMenu.Width = ShapeMain.Width - 200
   fraMainMenu.left = ShapeMain.left + 100
   fraMainMenu.Top = ShapeMain.Top + 100
   
   
   '-----------------------------------------------
   'This code is nothing just arrange the buttons
   '-----------------------------------------------
   adjBackPos = 500
   

   cmdBack.left = (fraMainMenu.left + fraMainMenu.Width) - cmdBack.Width - adjBackPos
   cmdBack.Top = (fraMainMenu.Top + fraMainMenu.Height) - cmdBack.Height - adjBackPos

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SET_UI")
   Err.Raise gErrhandler.LastErrNo, "SET_UI", gErrhandler.LastErrMsg
End Sub

Private Function ControlPermission() As Boolean
   On Error GoTo ErrHandle
   
   Me.tag = "EMSM800-F4"
   cmdOffDisposal.tag = "EMSM800-F5"
   cmdSurveyDisposal.tag = "EMSM800-F6"
   
   Call SetTagPermission(Me, , True)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ControlPermission")
   Err.Raise gErrhandler.LastErrNo, "ControlPermission", gErrhandler.LastErrMsg
End Function
