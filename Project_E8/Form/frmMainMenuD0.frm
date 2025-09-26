VERSION 5.00
Begin VB.Form frmMainMenuD0 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   8745
   ClientLeft      =   345
   ClientTop       =   1830
   ClientWidth     =   13665
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8745
   ScaleWidth      =   13665
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fraMainMenu 
      BackColor       =   &H00FFFFFF&
      Height          =   7245
      Left            =   15
      TabIndex        =   9
      Top             =   -60
      Width           =   11730
      Begin VB.Frame fraOffEqDisposal 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   6705
         Left            =   180
         TabIndex        =   10
         Top             =   180
         Width           =   11175
         Begin VB.CommandButton cmdE13Back 
            Caption         =   "กลับสู่เมนูก่อนหน้า"
            Height          =   495
            Left            =   7290
            TabIndex        =   8
            Top             =   5460
            Width           =   1995
         End
         Begin VB.CommandButton cmdE13Button 
            Caption         =   "บัญชีครุภัณฑ์สำนักงาน ที่ควรจำหน่าย (จน.5)"
            Height          =   675
            Index           =   0
            Left            =   1530
            TabIndex        =   0
            Top             =   1410
            Width           =   3720
         End
         Begin VB.CommandButton cmdE13Button 
            Caption         =   "การตรวจสอบครุภัณฑ์สำนักงาน เพื่อจำหน่าย (จน.6)"
            Height          =   675
            Index           =   2
            Left            =   1530
            TabIndex        =   2
            Top             =   2895
            Width           =   3720
         End
         Begin VB.CommandButton cmdE13Button 
            Caption         =   "บันทึกอนุมัติ"
            Height          =   675
            Index           =   3
            Left            =   1530
            TabIndex        =   3
            Top             =   3630
            Width           =   3720
         End
         Begin VB.CommandButton cmdE13Button 
            Caption         =   "บันทึกข้อมูลผลการขายทอดตลาด"
            Height          =   675
            Index           =   6
            Left            =   5610
            TabIndex        =   6
            Top             =   2880
            Width           =   3705
         End
         Begin VB.CommandButton cmdE13Button 
            Caption         =   "ประกาศขายทอดตลาด"
            Height          =   675
            Index           =   5
            Left            =   5610
            TabIndex        =   5
            Top             =   2160
            Width           =   3705
         End
         Begin VB.CommandButton cmdE13Button 
            Caption         =   "บันทึกวิธีจำหน่าย"
            Height          =   675
            Index           =   4
            Left            =   5610
            TabIndex        =   4
            Top             =   1410
            Width           =   3720
         End
         Begin VB.CommandButton cmdE13Button 
            Caption         =   "ข้อมูลคณะกรรมการสอบหาข้อเท็จจริง"
            Height          =   675
            Index           =   1
            Left            =   1530
            TabIndex        =   1
            Top             =   2160
            Width           =   3720
         End
         Begin VB.CommandButton cmdE13Button 
            Caption         =   "บันทึกข้อมูลการจำหน่าย โดยวิธีอื่น"
            Height          =   675
            Index           =   7
            Left            =   5610
            TabIndex        =   7
            Top             =   3630
            Width           =   3705
         End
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
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "ระบบบริหารเครื่องจักรกล"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   225
      Left            =   0
      TabIndex        =   11
      Top             =   0
      Width           =   3975
   End
End
Attribute VB_Name = "frmMainMenuD0"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmMainMenuD0"
Private Const SCREEN_ID = "EMSM800"
Private Const TITLE_NAME = "เมนู การจำหน่ายครุภัณฑ์สำนักงาน"

Private Const SHAPE_LEFT = 0
Private Const SHAPE_WIDTH = 11710
Private Const SHAPE_TOP = 0
Private Const SHAPE_HEIGTH = 7250

Private mOBJECT_CODE As String

Private Const CONST_EMSD01 As String = "EMSSD01-"
Private Const CONST_EMSD02 As String = "EMSSD02-"
Private Const CONST_EMSD03 As String = "EMSSD03-"
Private Const CONST_EMSD04 As String = "EMSSD04-"
Private Const CONST_EMSD05 As String = "EMSSD05-"
Private Const CONST_EMSD06 As String = "EMSSD06-"
Private Const CONST_EMSD07 As String = "EMSSD07-"
Private Const CONST_EMSD08 As String = "EMSSD08-"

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
Private WithEvents frmD06 As frmEMSSD06
Attribute frmD06.VB_VarHelpID = -1
Private WithEvents frmD07 As frmEMSSD07
Attribute frmD07.VB_VarHelpID = -1
Private WithEvents frmD08 As frmEMSSD08
Attribute frmD08.VB_VarHelpID = -1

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
   
   Me.tag = "EMSM800-F5"
   cmdE13Button(0).tag = CONST_EMSD01 & gCurrBudgetEquipType
   cmdE13Button(1).tag = CONST_EMSD02 & gCurrBudgetEquipType
   cmdE13Button(2).tag = CONST_EMSD03 & gCurrBudgetEquipType
   cmdE13Button(3).tag = CONST_EMSD04 & gCurrBudgetEquipType
   cmdE13Button(4).tag = CONST_EMSD05 & gCurrBudgetEquipType
   cmdE13Button(5).tag = CONST_EMSD06 & gCurrBudgetEquipType
   cmdE13Button(6).tag = CONST_EMSD07 & gCurrBudgetEquipType
   cmdE13Button(7).tag = CONST_EMSD08 & gCurrBudgetEquipType
   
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
   
   fraOffEqDisposal.BackColor = COLOR_TAB_PANEL
   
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
   
   Set frmMainMenuD0 = Nothing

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
   
   fraOffEqDisposal.Height = ShapeMain.Height - 150
   fraOffEqDisposal.Width = ShapeMain.Width - 200
   fraOffEqDisposal.left = ShapeMain.left + 100
   fraOffEqDisposal.Top = ShapeMain.Top + 100
   
   
   '-----------------------------------------------
   'This code is nothing just arrange the buttons
   '-----------------------------------------------
   adjPos = 750
   adjBackPos = 500
   OffsetY = 1500
   lastY = OffsetY
   fraColWidth = fraOffEqDisposal.Width / 2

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

   cmdE13Back.left = (fraOffEqDisposal.left + fraOffEqDisposal.Width) - cmdE13Back.Width - adjBackPos
   cmdE13Back.Top = (fraOffEqDisposal.Top + fraOffEqDisposal.Height) - cmdE13Back.Height - adjBackPos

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
         frmD01.ObjectCode = CONST_EMSD01 & gCurrBudgetEquipType
         frmD01.ProductType = PRODUCT_TYPE_OFFICE
         Call Openform_Child(frmD01, frmMain.hwnd, True)
      Case E13_SCREEN.SCR_FACT_DETECTIVE
         Set frmD02 = New frmEMSSD02
         frmD02.ObjectCode = CONST_EMSD02 & gCurrBudgetEquipType
         frmD02.ProductType = PRODUCT_TYPE_OFFICE
         Call Openform_Child(frmD02, frmMain.hwnd, True)
      Case E13_SCREEN.SCR_JN6
         Set frmD03 = New frmEMSSD03
         frmD03.ObjectCode = CONST_EMSD03 & gCurrBudgetEquipType
         frmD03.ProductType = PRODUCT_TYPE_OFFICE
         Call Openform_Child(frmD03, frmMain.hwnd, True)
      Case E13_SCREEN.SCR_COMMIT_RECORD
         Set frmD04 = New frmEMSSD04
         frmD04.ObjectCode = CONST_EMSD04 & gCurrBudgetEquipType
         frmD04.ProductType = PRODUCT_TYPE_OFFICE
         Call Openform_Child(frmD04, frmMain.hwnd, True)
      Case E13_SCREEN.SCR_DISPOSAL_RECORD
         Set frmD05 = New frmEMSSD05
         frmD05.ObjectCode = CONST_EMSD05 & gCurrBudgetEquipType
         frmD05.ProductType = PRODUCT_TYPE_OFFICE
         Call Openform_Child(frmD05, frmMain.hwnd, True)
      Case E13_SCREEN.SCR_AUCTION_ANNOUCE
         Set frmD06 = New frmEMSSD06
         frmD06.ObjectCode = CONST_EMSD06 & gCurrBudgetEquipType
         frmD06.ProductType = PRODUCT_TYPE_OFFICE
         Call Openform_Child(frmD06, frmMain.hwnd, True)
      Case E13_SCREEN.SCR_AUCTION_RESULT
         Set frmD07 = New frmEMSSD07
         frmD07.ObjectCode = CONST_EMSD07 & gCurrBudgetEquipType
         Call Openform_Child(frmD07, frmMain.hwnd, True)
      Case E13_SCREEN.SCR_OTHER_RESULT
         Set frmD08 = New frmEMSSD08
         frmD08.ObjectCode = CONST_EMSD08 & gCurrBudgetEquipType
         Call Openform_Child(frmD08, frmMain.hwnd, True)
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

Private Sub frmD06_UnloadForm()
On Error GoTo ErrHandle

   If Not frmD06 Is Nothing Then
      Set frmD06 = Nothing
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "frmD06_UnloadForm")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub frmD07_UnloadForm()
On Error GoTo ErrHandle

   If Not frmD07 Is Nothing Then
      Set frmD07 = Nothing
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "frmD07_UnloadForm")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub frmD08_UnloadForm()
On Error GoTo ErrHandle

   If Not frmD08 Is Nothing Then
      Set frmD08 = Nothing
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "frmD08_UnloadForm")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
