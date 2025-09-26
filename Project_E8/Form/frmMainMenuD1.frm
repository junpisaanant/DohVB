VERSION 5.00
Begin VB.Form frmMainMenuD1 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   8505
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   13005
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   8505
   ScaleWidth      =   13005
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fraMainMenu 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   7245
      Left            =   15
      TabIndex        =   9
      Top             =   -60
      Width           =   11730
      Begin VB.CommandButton cmdE13Button 
         Caption         =   "บันทึกข้อมูลการจำหน่าย โดยวิธีอื่น"
         Height          =   675
         Index           =   7
         Left            =   5880
         TabIndex        =   7
         Top             =   3420
         Width           =   3705
      End
      Begin VB.CommandButton cmdE13Button 
         Caption         =   "ข้อมูลคณะกรรมการสอบหาข้อเท็จจริง"
         Height          =   675
         Index           =   1
         Left            =   1800
         TabIndex        =   1
         Top             =   1980
         Width           =   3720
      End
      Begin VB.CommandButton cmdE13Button 
         Caption         =   "บันทึกวิธีจำหน่าย"
         Height          =   675
         Index           =   4
         Left            =   5880
         TabIndex        =   4
         Top             =   1200
         Width           =   3720
      End
      Begin VB.CommandButton cmdE13Button 
         Caption         =   "ประกาศขายทอดตลาด"
         Height          =   675
         Index           =   5
         Left            =   5880
         TabIndex        =   5
         Top             =   1950
         Width           =   3705
      End
      Begin VB.CommandButton cmdE13Button 
         Caption         =   "บันทึกข้อมูลผลการขายทอดตลาด"
         Height          =   675
         Index           =   6
         Left            =   5880
         TabIndex        =   6
         Top             =   2670
         Width           =   3705
      End
      Begin VB.CommandButton cmdE13Button 
         Caption         =   "บันทึกอนุมัติ"
         Height          =   675
         Index           =   3
         Left            =   1800
         TabIndex        =   3
         Top             =   3420
         Width           =   3720
      End
      Begin VB.CommandButton cmdE13Button 
         Caption         =   "การตรวจสอบครุภัณฑ์สำรวจ เพื่อจำหน่าย (จน.6)"
         Height          =   675
         Index           =   2
         Left            =   1800
         TabIndex        =   2
         Top             =   2700
         Width           =   3720
      End
      Begin VB.CommandButton cmdE13Button 
         Caption         =   "บัญชีครุภัณฑ์สำรวจ ที่ควรจำหน่าย (จน.5)"
         Height          =   675
         Index           =   0
         Left            =   1800
         TabIndex        =   0
         Top             =   1200
         Width           =   3720
      End
      Begin VB.CommandButton cmdE13Back 
         Caption         =   "กลับสู่เมนูก่อนหน้า"
         Height          =   495
         Left            =   7560
         TabIndex        =   8
         Top             =   5250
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
Attribute VB_Name = "frmMainMenuD1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmMainMenuD1"
Private Const SCREEN_ID = "EMSM800"
Private Const TITLE_NAME = "เมนู การจำหน่ายครุภัณฑ์สำรวจ"

Private Const SHAPE_LEFT = 0
Private Const SHAPE_WIDTH = 11710
Private Const SHAPE_TOP = 0
Private Const SHAPE_HEIGTH = 7250

Private mOBJECT_CODE As String

Private Const CONST_EMSD16 As String = "EMSSD16-"
Private Const CONST_EMSD17 As String = "EMSSD17-"
Private Const CONST_EMSD12 As String = "EMSSD12-"
Private Const CONST_EMSD18 As String = "EMSSD18-"
Private Const CONST_EMSD19 As String = "EMSSD19-"
Private Const CONST_EMSD13 As String = "EMSSD13-"
Private Const CONST_EMSD14 As String = "EMSSD14-"
Private Const CONST_EMSD15 As String = "EMSSD15-"

Private WithEvents frmD01 As frmEMSSD01
Attribute frmD01.VB_VarHelpID = -1
Private WithEvents frmD02 As frmEMSSD02
Attribute frmD02.VB_VarHelpID = -1
Private WithEvents frmD03 As frmEMSSD03
Attribute frmD03.VB_VarHelpID = -1
Private WithEvents frmD04 As frmEMSSD04
Attribute frmD04.VB_VarHelpID = -1
Private WithEvents frmD05 As frmEMSSD05
Attribute frmD05.VB_VarHelpID = -1
Private WithEvents frmD13 As frmEMSSD13
Attribute frmD13.VB_VarHelpID = -1
Private WithEvents frmD14 As frmEMSSD14
Attribute frmD14.VB_VarHelpID = -1
Private WithEvents frmD15 As frmEMSSD15
Attribute frmD15.VB_VarHelpID = -1

Public Event UnloadForm()

Private Enum E13_SCREEN
   SCR_JN5 = 0
   SCR_FACT_DETECTIVE
   SCR_JN6
   SCR_COMMIT_RECORD
   SCR_DISPOSAL_RECORD
   SCR_AUCTION_ANNOUCE
   SCR_AUCTION_RESULT
   SCR_OTHER_RESULT
   SCR_COUNT
End Enum

Public Property Let gOBJECT_CODE(pData As String)
On Error GoTo ErrHandle

   mOBJECT_CODE = pData
   
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_gOBJECT_CODE")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Property

Private Function ControlPermission() As Boolean
   On Error GoTo ErrHandle
   
   Me.tag = "EMSM800-F6"
   cmdE13Button(0).tag = CONST_EMSD16 & gCurrBudgetEquipType
   cmdE13Button(1).tag = CONST_EMSD17 & gCurrBudgetEquipType
   cmdE13Button(2).tag = CONST_EMSD12 & gCurrBudgetEquipType
   cmdE13Button(3).tag = CONST_EMSD18 & gCurrBudgetEquipType
   cmdE13Button(4).tag = CONST_EMSD19 & gCurrBudgetEquipType
   cmdE13Button(5).tag = CONST_EMSD13 & gCurrBudgetEquipType
   cmdE13Button(6).tag = CONST_EMSD14 & gCurrBudgetEquipType
   cmdE13Button(7).tag = CONST_EMSD15 & gCurrBudgetEquipType
   
   Call SetTagPermission(Me, , True)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ControlPermission")
   Err.Raise gErrhandler.LastErrNo, "ControlPermission", gErrhandler.LastErrMsg
End Function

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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   
   Set frmMainMenuD1 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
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
   adjPos = 750
   adjBackPos = 500
   OffsetY = 1500
   lastY = OffsetY
   fraColWidth = fraMainMenu.Width / 2

   'Left Buttons
   For i = cmdE13Button.LBound To (cmdE13Button.count / 2) - 1
      If Not cmdE13Button(i) Is Nothing Then
         cmdE13Button(i).Top = lastY
         cmdE13Button(i).left = ((fraColWidth - cmdE13Button(i).Width) / 2) + adjPos
         
         lastY = lastY + cmdE13Button(i).Height + 200 'Margin
      End If
   Next i
   
   lastY = OffsetY
   For i = i To cmdE13Button.UBound
      If Not cmdE13Button(i) Is Nothing Then
         cmdE13Button(i).Top = lastY
         cmdE13Button(i).left = (((fraColWidth - cmdE13Button(i).Width) / 2) + fraColWidth) - adjPos
      
         lastY = lastY + cmdE13Button(i).Height + 200 'Margin
      End If
   Next i

   cmdE13Back.left = (fraMainMenu.left + fraMainMenu.Width) - cmdE13Back.Width - adjBackPos
   cmdE13Back.Top = (fraMainMenu.Top + fraMainMenu.Height) - cmdE13Back.Height - adjBackPos

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SET_UI")
   Err.Raise gErrhandler.LastErrNo, "SET_UI", gErrhandler.LastErrMsg
End Sub

Private Sub cmdE13Back_Click()
On Error GoTo ErrHandle

   Unload Me
   RaiseEvent UnloadForm
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdE13Back_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdE13Button_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Select Case Index
      Case E13_SCREEN.SCR_JN5
         Set frmD01 = New frmEMSSD01
         frmD01.ObjectCode = CONST_EMSD16 & gCurrBudgetEquipType
         frmD01.ProductType = PRODUCT_TYPE_SURVEY
         Call Openform_Child(frmD01, frmMain.hwnd, True)
      Case E13_SCREEN.SCR_FACT_DETECTIVE
         Set frmD02 = New frmEMSSD02
         frmD02.ObjectCode = CONST_EMSD17 & gCurrBudgetEquipType
         frmD02.ProductType = PRODUCT_TYPE_SURVEY
         Call Openform_Child(frmD02, frmMain.hwnd, True)
      Case E13_SCREEN.SCR_JN6
         Set frmD03 = New frmEMSSD03
         frmD03.ObjectCode = CONST_EMSD12 & gCurrBudgetEquipType
         frmD03.ProductType = PRODUCT_TYPE_SURVEY
         Call Openform_Child(frmD03, frmMain.hwnd, True)
      Case E13_SCREEN.SCR_COMMIT_RECORD
         Set frmD04 = New frmEMSSD04
         frmD04.ObjectCode = CONST_EMSD18 & gCurrBudgetEquipType
         frmD04.ProductType = PRODUCT_TYPE_SURVEY
         Call Openform_Child(frmD04, frmMain.hwnd, True)
      Case E13_SCREEN.SCR_DISPOSAL_RECORD
         Set frmD05 = New frmEMSSD05
         frmD05.ObjectCode = CONST_EMSD19 & gCurrBudgetEquipType
         frmD05.ProductType = PRODUCT_TYPE_SURVEY
         Call Openform_Child(frmD05, frmMain.hwnd, True)
      Case E13_SCREEN.SCR_AUCTION_ANNOUCE
         Set frmD13 = New frmEMSSD13
         frmD13.ObjectCode = CONST_EMSD13 & gCurrBudgetEquipType
         frmD13.ProductType = PRODUCT_TYPE_SURVEY
         Call Openform_Child(frmD13, frmMain.hwnd, True)
      Case E13_SCREEN.SCR_AUCTION_RESULT
         Set frmD14 = New frmEMSSD14
         frmD14.ObjectCode = CONST_EMSD14 & gCurrBudgetEquipType
         Call Openform_Child(frmD14, frmMain.hwnd, True)
      Case E13_SCREEN.SCR_OTHER_RESULT
         Set frmD15 = New frmEMSSD15
         frmD15.ObjectCode = CONST_EMSD15 & gCurrBudgetEquipType
         Call Openform_Child(frmD15, frmMain.hwnd, True)
   End Select

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdE13Button_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub frmD01_UnloadForm()
On Error GoTo ErrHandle

   If Not frmD01 Is Nothing Then
      Set frmD01 = Nothing
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "frmD01_UnloadForm")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub frmD02_UnloadForm()
On Error GoTo ErrHandle

   If Not frmD02 Is Nothing Then
      Set frmD02 = Nothing
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "frmD02_UnloadForm")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub frmD03_UnloadForm()
On Error GoTo ErrHandle

   If Not frmD03 Is Nothing Then
      Set frmD03 = Nothing
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "frmD03_UnloadForm")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub frmD04_UnloadForm()
On Error GoTo ErrHandle

   If Not frmD04 Is Nothing Then
      Set frmD04 = Nothing
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "frmD04_UnloadForm")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub frmD05_UnloadForm()
On Error GoTo ErrHandle

   If Not frmD05 Is Nothing Then
      Set frmD05 = Nothing
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "frmD05_UnloadForm")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub frmD13_UnloadForm()
On Error GoTo ErrHandle

   If Not frmD13 Is Nothing Then
      Set frmD13 = Nothing
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "frmD13_UnloadForm")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub frmD14_UnloadForm()
On Error GoTo ErrHandle

   If Not frmD14 Is Nothing Then
      Set frmD14 = Nothing
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "frmD14_UnloadForm")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub frmD15_UnloadForm()
On Error GoTo ErrHandle

   If Not frmD15 Is Nothing Then
      Set frmD15 = Nothing
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "frmD15_UnloadForm")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

