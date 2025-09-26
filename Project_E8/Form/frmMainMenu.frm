VERSION 5.00
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmMainMenu 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7320
   ClientLeft      =   825
   ClientTop       =   2955
   ClientWidth     =   11700
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7320
   ScaleWidth      =   11700
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fraMaster 
      BackColor       =   &H00D1F1F0&
      BorderStyle     =   0  'None
      Caption         =   "ข้อมูลหลัก"
      Height          =   5790
      Left            =   6960
      TabIndex        =   22
      Top             =   555
      Visible         =   0   'False
      Width           =   4470
      Begin VB.CommandButton cmdMas5 
         Caption         =   "ข้อมูลเหตุผลการระงับ"
         Height          =   675
         Left            =   405
         TabIndex        =   14
         Top             =   4230
         Width           =   3780
      End
      Begin VB.CommandButton cmdMas4 
         Caption         =   "ข้อมูลเหตุผลการจำหน่าย"
         Height          =   675
         Left            =   360
         TabIndex        =   11
         Top             =   3330
         Width           =   3780
      End
      Begin VB.CommandButton cmdMas3 
         Caption         =   "ข้อมูลวิธีจำหน่ายเครื่องจักรกล"
         Height          =   675
         Left            =   360
         TabIndex        =   8
         Top             =   2430
         Width           =   3780
      End
      Begin VB.CommandButton cmdMas1 
         Caption         =   "ข้อมูลดัชนีราคาผู้บริโภค"
         Height          =   675
         Left            =   360
         TabIndex        =   3
         Top             =   720
         Width           =   3780
      End
      Begin VB.CommandButton cmdMas2 
         Caption         =   "ข้อมูลหลักเกณฑ์การพิจารณาดัชนีสภาพเครื่องจักรกล"
         Height          =   675
         Left            =   360
         TabIndex        =   6
         Top             =   1575
         Width           =   3780
      End
   End
   Begin VB.Frame fraMainMenu 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   7005
      Left            =   105
      TabIndex        =   21
      Top             =   45
      Width           =   11550
      Begin VB.Frame fraIn 
         BackColor       =   &H00F6CB8E&
         BorderStyle     =   0  'None
         Caption         =   "ระบบจำหน่ายเครื่องจักรฯและพัสดุอื่นๆ ในเงินทุนหมุนเวียน"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   5730
         Left            =   390
         TabIndex        =   23
         Top             =   540
         Visible         =   0   'False
         Width           =   5805
         Begin VB.CommandButton cmdOffEqDisposal_Inbud 
            Caption         =   "การจำหน่าย ครุภัณฑ์"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   825
            Left            =   960
            TabIndex        =   7
            Top             =   2280
            Width           =   3780
         End
         Begin VB.CommandButton cmdMenuF 
            BackColor       =   &H00C0E0FF&
            Caption         =   "เครื่องจักรกลอนุมัติจำหน่ายจากศูนย์เครื่องจักรกลอื่น"
            Height          =   495
            Left            =   7260
            MaskColor       =   &H00C0E0FF&
            Style           =   1  'Graphical
            TabIndex        =   15
            Top             =   5160
            Width           =   3975
         End
         Begin VB.CommandButton cmdIn_Bud 
            Caption         =   "การจำหน่าย เครื่องจักรกล"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   825
            Left            =   945
            TabIndex        =   1
            Top             =   420
            Width           =   3780
         End
         Begin VB.CommandButton cmdMaterial_In 
            Caption         =   "การจำหน่าย วัสดุเครื่องจักรกล "
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   825
            Left            =   945
            TabIndex        =   4
            Top             =   1350
            Width           =   3780
         End
         Begin VB.CommandButton cmdQuery 
            Caption         =   "สืบค้นข้อมูล"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   825
            Left            =   945
            TabIndex        =   10
            Top             =   3210
            Width           =   3780
         End
         Begin VB.CommandButton cmdReport 
            Caption         =   "รายงาน"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   825
            Left            =   945
            TabIndex        =   13
            Top             =   4140
            Width           =   3780
         End
      End
      Begin VB.CommandButton cmdLogOut 
         Caption         =   "ออกจากระบบ"
         Height          =   465
         Left            =   2130
         TabIndex        =   18
         Top             =   6435
         Width           =   1860
      End
      Begin VB.CommandButton CmdChangePWD 
         Caption         =   "เปลี่ยนรหัสผ่าน"
         Height          =   465
         Left            =   120
         TabIndex        =   17
         Top             =   6435
         Width           =   1860
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "จบโปรแกรม"
         Height          =   465
         Left            =   9540
         TabIndex        =   19
         Top             =   6435
         Width           =   1860
      End
      Begin EMS_Control.SmartTab smtMainMenu 
         Height          =   375
         Left            =   135
         TabIndex        =   0
         Top             =   130
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   661
         CaptionColor    =   4210752
         BeginProperty CaptionFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         DisableCaptionColor=   14737632
         FocusLineColor  =   0
         MenuStyle       =   0
         FixWidth        =   0   'False
      End
      Begin VB.Frame FraOut 
         BackColor       =   &H00FFFFF5&
         BorderStyle     =   0  'None
         Caption         =   "ระบบจำหน่ายเครื่องจักรฯและพัสดุอื่นๆ นอกเงินทุนหมุนเวียน"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   5790
         Left            =   4080
         TabIndex        =   24
         Top             =   510
         Width           =   5640
         Begin VB.CommandButton cmdMenuB 
            BackColor       =   &H00C0E0FF&
            Caption         =   "เครื่องจักรกลอนุมัติจำหน่ายจากศูนย์เครื่องจักรกลอื่น"
            Height          =   495
            Left            =   7260
            MaskColor       =   &H00C0E0FF&
            Style           =   1  'Graphical
            TabIndex        =   16
            Top             =   5190
            Width           =   3975
         End
         Begin VB.CommandButton cmdOut_Bud 
            Caption         =   "การจำหน่ายเครื่องจักรกล"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   825
            Left            =   765
            TabIndex        =   2
            Top             =   420
            Width           =   3780
         End
         Begin VB.CommandButton cmdMaterial_Out 
            Caption         =   "การจำหน่ายวัสดุเครื่องจักรกล "
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   825
            Left            =   765
            TabIndex        =   5
            Top             =   1500
            Width           =   3780
         End
         Begin VB.CommandButton cmdReport_Out 
            Caption         =   "รายงาน"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   825
            Left            =   765
            TabIndex        =   12
            Top             =   3840
            Width           =   3780
         End
         Begin VB.CommandButton cmdQuery_Out 
            Caption         =   "สืบค้นข้อมูล"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   825
            Left            =   765
            TabIndex        =   9
            Top             =   2670
            Width           =   3780
         End
      End
      Begin VB.Label lblExpire 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H000000FF&
         Height          =   345
         Left            =   4050
         TabIndex        =   25
         Top             =   6540
         Width           =   5445
      End
      Begin VB.Shape Shape1 
         BackColor       =   &H00E0E0E0&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00000000&
         FillColor       =   &H00F6CB8E&
         FillStyle       =   0  'Solid
         Height          =   5820
         Left            =   90
         Top             =   495
         Width           =   10005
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
      TabIndex        =   20
      Top             =   0
      Width           =   3975
   End
   Begin VB.Image imgBorderRight 
      Height          =   8745
      Left            =   11970
      Stretch         =   -1  'True
      Top             =   390
      Width           =   150
   End
End
Attribute VB_Name = "frmMainMenu"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmMainMenu"
Private Const SCREEN_ID = "EMSM800"
Private Const TITLE_NAME = "เมนูหลัก"

Private Const FRAME_LEFT = 100
Private Const BUTT_FRA_LEFT = 1000
Private Const BUTT_FRA_LEFT_CEN = 3700
Private Const FRAME_WIDTH = 11550
Private Const IN_Bud = "ในเงินทุนหมุนเวียน"
Private Const OUT_Bud = "นอกเงินทุนหมุนเวียน"

Private Const CONST_TAB_BUDGET_F = "EMSM800-F"
Private Const CONST_TAB_BUDGET_B = "EMSM800-B"
Private Const CONST_TAB_BUDGET_M = "EMSM800-M"

Private Const CONST_EQUIP_F1 = "EMSM800-F1"
Private Const CONST_PART_F2 = "EMSM800-F2"
Private Const CONST_QUERY_F3 = "EMSM800-F3"
Private Const CONST_OFFEQ_F4 = "EMSM800-F4"
Private Const CONST_REPORT_FR = "EMSR801-F"

Private Const CONST_EQUIP_B1 = "EMSM800-B1"
Private Const CONST_PART_B2 = "EMSM800-B2"
Private Const CONST_QUERY_B3 = "EMSM800-B3"
Private Const CONST_REPORT_BR = "EMSR801-B"

Private Const CONST_MASTER_822 = "EMSS822"
Private Const CONST_MASTER_823 = "EMSS823"
Private Const CONST_MASTER_844 = "EMSS844"
Private Const CONST_MASTER_845 = "EMSS845"
Private Const CONST_MASTER_848 = "EMSS848"

Private WithEvents frmOffEqDisp As frmMenuDisp
Attribute frmOffEqDisp.VB_VarHelpID = -1
'Private WithEvents frmOffEqDis As frmMainMenuD0

Private bAlert As Boolean

Private mJN As String
Private mIn_Out As String

Public Property Let pJN(pData As String)
   mJN = pData
End Property

Public Property Get pJN() As String
   pJN = mJN
End Property

Public Property Let pIn_Out(pData As String)
   mIn_Out = pData
End Property

Public Property Get pIn_Out() As String
   pIn_Out = mIn_Out
End Property

Private Sub CmdChangePWD_Click()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Screen.MousePointer = vbDefault
   frmChangePassword.TempUser = ""
   frmChangePassword.show vbModal

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "CmdChangePWD_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
   On Error GoTo ErrHandle

   If Not MsgBox_UnloadProgram Then GoTo BEFORE_EXIT
   'Call DisConnect(gSASc)
   Call EndProgram
   'Unload frmMain
   'Unload Me
   Call TerminateMain
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdExit_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdIn_Bud_Click()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   'show label ในหรือนอก เงินทุน
   pIn_Out = "" & IN_Bud
   pJN = "จน. 1"
    
   'ให้ show frame เครื่องจักร
   frmMainMenu80.JN_Type = gE8_TYPE_EQUIP & gCurrBudgetEquipType
   frmMainMenu80.gOBJECT_CODE = CONST_EQUIP_F1
   
   Call Openform_Child(frmMainMenu80, frmMain.hwnd, True)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdIn_Bud_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdLogOut_Click()
   On Error GoTo ErrHandle

   If Not modUtil.logOut Then GoTo BEFORE_EXIT
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdLogOut_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdmas1_Click()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   frmEMSS822.gOBJECT_CODE = CONST_MASTER_822
   Call Openform_Child(frmEMSS822, frmMain.hwnd, True)
 
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdmas1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdMas2_Click()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   frmEMSS823.gOBJECT_CODE = CONST_MASTER_823
   Call Openform_Child(frmEMSS823, frmMain.hwnd, True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMas2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdMas3_Click()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   frmEMSS844.gOBJECT_CODE = CONST_MASTER_844
   Call Openform_Child(frmEMSS844, frmMain.hwnd, True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMas3_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdMas4_Click()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
      
   frmEMSS845.gOBJECT_CODE = CONST_MASTER_845
   Call Openform_Child(frmEMSS845, frmMain.hwnd, True)
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMas4_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdMas5_Click()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
      
   frmEMSS848.gOBJECT_CODE = CONST_MASTER_848
   Call Openform_Child(frmEMSS848, frmMain.hwnd, True)
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMas5_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdMaterial_In_Click()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   frmMainMenu80.JN_Type = gE8_TYPE_PART & gCurrBudgetEquipType
   frmMainMenu80.gOBJECT_CODE = CONST_PART_F2
   'show label ในหรือนอก เงินทุน
   pIn_Out = IN_Bud
   pJN = "จน. 5"
    
   Call Openform_Child(frmMainMenu80, , True)
    
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMaterial_In_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdMaterial_Out_Click()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
    
   'show label ในหรือนอก เงินทุน
   pIn_Out = OUT_Bud
   pJN = "จน. 5"
    
   'ให้ show frame เครื่องจักร
   'frmMainMenu80.JN_Type = "Part"
   frmMainMenu80.JN_Type = gE8_TYPE_PART & gCurrBudgetEquipType
   frmMainMenu80.gOBJECT_CODE = CONST_PART_B2
    
   Call Openform_Child(frmMainMenu80, , True)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMaterial_Out_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdMenuB_Click()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim frm As frmEMSS869
   Set frm = New frmEMSS869
   frm.SetBudgetType = gConst_IN_BUDGET
   frm.SetfrmMainMenu = True
   Call Openform_Child(frm, frmMain.hwnd, True)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdReport_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdMenuF_Click()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim frm As frmEMSS869
   Set frm = New frmEMSS869
   frm.SetBudgetType = gConst_FUND
   frm.SetfrmMainMenu = True
   Call Openform_Child(frm, frmMain.hwnd, True)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdReport_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOffEqDisposal_Inbud_Click()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not frmOffEqDisp Is Nothing Then
      Set frmOffEqDisp = Nothing
   End If
   Set frmOffEqDisp = New frmMenuDisp

   Call Openform_Child(frmOffEqDisp, frmMain.hwnd, True)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOffEqDisposal_Inbud_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOut_Bud_Click()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   'show label ในหรือนอก เงินทุน
   pIn_Out = OUT_Bud
   pJN = "จน. 1"
    
   'ให้ show frame เครื่องจักร
   'frmMainMenu80.JN_Type = "Equip"
   frmMainMenu80.JN_Type = gE8_TYPE_EQUIP & gCurrBudgetEquipType
   frmMainMenu80.gOBJECT_CODE = CONST_EQUIP_B1
      
   Call Openform_Child(frmMainMenu80, , True)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOut_Bud_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdQuery_Click()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   'ให้ show frame เครื่องจักร
   'frmMainMenu80.JN_Type = "Query"
   frmMainMenu80.JN_Type = gE8_TYPE_QUERY & gCurrBudgetEquipType
   frmMainMenu80.gOBJECT_CODE = CONST_QUERY_F3
   Call Openform_Child(frmMainMenu80, , True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdQuery_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdQuery_Out_Click()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   'ให้ show frame เครื่องจักร
   '   frmMainMenu80.JN_Type = "Query"
   frmMainMenu80.JN_Type = gE8_TYPE_QUERY & gCurrBudgetEquipType
   frmMainMenu80.gOBJECT_CODE = CONST_QUERY_B3
   Call Openform_Child(frmMainMenu80, , True)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdQuery_Out_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdReport_Click()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   frmEMSSR801.gOBJECT_CODE = CONST_REPORT_FR
   Call Openform_Child(frmEMSSR801, frmMain.hwnd, True)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdReport_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdReport_Out_Click()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
            
   frmEMSSR801.gOBJECT_CODE = CONST_REPORT_BR
   Call Openform_Child(frmEMSSR801, frmMain.hwnd, True)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdReport_Out_Click")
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
   
   frmMain.lblScreenName.Caption = "เมนูหลัก"
   frmMain.lblScreenNameHide.Caption = ""
   frmMain.cStatusBar1.FormNo = SCREEN_ID
   
   Call Refresh_Tab_Control(Me)
   
   fraIn.BackColor = COLOR_TAB_PANEL
   FraOut.BackColor = COLOR_TAB_PANEL
   fraMaster.BackColor = COLOR_TAB_PANEL
   Shape1.FillColor = COLOR_TAB_PANEL
   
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
   smtMainMenu.AddMenu ("งานเงินทุนหมุนเวียน")
   smtMainMenu.AddMenu ("นอกเงินทุนหมุนเวียน")
   smtMainMenu.AddMenu ("ข้อมูลหลัก")
   smtMainMenu.ShowMenu
   Call mLock.UnlockUI
   smtMainMenu.Selected(0) = True
   
   Call ControlPermission
   Call InitForm_Style(Me)
   lblExpire.Caption = glblExpire
   
   bAlert = False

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

Private Function ControlPermission() As Boolean
   On Error GoTo ErrHandle

   '################### TAB F ในเงินทุน ###########################
   cmdIn_Bud.tag = CONST_EQUIP_F1
   cmdMaterial_In.tag = CONST_PART_F2
   cmdQuery.tag = CONST_QUERY_F3
   cmdOffEqDisposal_Inbud.tag = CONST_OFFEQ_F4
   cmdReport.tag = CONST_REPORT_FR
   Call SetTagPermission(Me, CONST_TAB_BUDGET_F, True)
   '################### END TAB F ###########################

   '################### TAB B นอกเงินทุน ###########################
   cmdOut_Bud.tag = CONST_EQUIP_B1
   cmdMaterial_Out.tag = CONST_PART_B2
   cmdQuery_Out.tag = CONST_QUERY_B3
   cmdReport_Out.tag = CONST_REPORT_BR
   Call SetTagPermission(Me, CONST_TAB_BUDGET_B, True)
   '################### END TAB B ###########################

   '################### TAB M ข้อมูลหลัก ###########################
   cmdMas1.tag = CONST_MASTER_822
   cmdMas2.tag = CONST_MASTER_823
   cmdMas3.tag = CONST_MASTER_844
   cmdMas4.tag = CONST_MASTER_845
   cmdMas5.tag = CONST_MASTER_848
   Call SetTagPermission(Me, CONST_TAB_BUDGET_M, True)
   '################### END TAB M ###########################

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ControlPermission")
   Err.Raise gErrhandler.LastErrNo, "ControlPermission", gErrhandler.LastErrMsg
End Function

Private Sub Form_Unload(Cancel As Integer)
   On Error GoTo ErrHandle

   If Not mLock Is Nothing Then Set mLock = Nothing
   Call smtMainMenu.UsrTabTerminate_EX
   Set frmMainMenu = Nothing
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub frmOffEqDisp_UnloadForm()
   On Error GoTo ErrHandle

   If Not frmOffEqDisp Is Nothing Then
      Set frmOffEqDisp = Nothing
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "frmOffEqDisp_UnloadForm")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub smtMainMenu_Click(Index As Integer)
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Index = 0 Then
      fraIn.Visible = True: FraOut.Visible = False: fraMaster.Visible = False
      fraIn.Width = FRAME_WIDTH - 300: fraIn.left = FRAME_LEFT
      
      cmdIn_Bud.left = BUTT_FRA_LEFT_CEN
      cmdMaterial_In.left = BUTT_FRA_LEFT_CEN
      cmdOffEqDisposal_Inbud.left = BUTT_FRA_LEFT_CEN
     
      cmdQuery.left = BUTT_FRA_LEFT_CEN
      cmdReport.left = BUTT_FRA_LEFT_CEN
      
      Shape1.Width = fraIn.Width + 100
      
      gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code
      gCurrBudgetEquipDesc = gBudgetEquipType.NonGov_Desc
      gCurrBudgetType = gBudgetType.NonGov_Code
      gCurrBudgetDesc = gBudgetType.NonGov_Desc
      frmMain.lblBudEquipType = gCurrBudgetEquipDesc
      frmMain.lblScreenName.Caption = TITLE_NAME
      Call ChangeBudgetEquipType(gCurrBudgetEquipType)
      
   ElseIf Index = 1 Then
      fraIn.Visible = False: FraOut.Visible = True: fraMaster.Visible = False
      FraOut.Width = FRAME_WIDTH - 230: FraOut.left = FRAME_LEFT
      cmdOut_Bud.left = BUTT_FRA_LEFT_CEN: cmdMaterial_Out.left = BUTT_FRA_LEFT_CEN
    
      cmdQuery_Out.left = BUTT_FRA_LEFT_CEN: cmdReport_Out.left = BUTT_FRA_LEFT_CEN
      gCurrBudgetEquipType = gBudgetEquipType.Gov_Code
      gCurrBudgetEquipDesc = gBudgetEquipType.Gov_Desc
      gCurrBudgetType = gBudgetType.Gov_Code
      gCurrBudgetDesc = gBudgetType.Gov_Desc
      frmMain.lblBudEquipType = gCurrBudgetEquipDesc
      frmMain.lblScreenName.Caption = TITLE_NAME
      Call ChangeBudgetEquipType(gCurrBudgetEquipType)
      
      If Not bAlert Then
         bAlert = True
         Dim cnt As Long
         cnt = E8_LstWarning
         If cnt > 0 Then
            mLock.UnlockUI
            If MsgBox("พบรายการเครื่องจักรกลที่อนุมัติจำหน่าย จากศูนย์เครื่องจักรกลอื่น " & cnt & _
                  " รายการ ต้องการทำรายการต่อ หรือไม่", vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") _
                  = vbYes Then
               frmEMSS869.SetBudgetType = gCurrBudgetEquipType
               frmEMSS869.SetfrmMainMenu = True
               Load frmEMSS869
               Call Openform_Child(frmEMSS869, frmMain.hwnd, True)
               GoTo BEFORE_EXIT
            End If
         End If
      End If
      
   ElseIf Index = 2 Then
      fraIn.Visible = False: FraOut.Visible = False: fraMaster.Visible = True
      fraMaster.Width = FRAME_WIDTH - 250: fraMaster.left = FRAME_LEFT + 120
      cmdMas1.left = BUTT_FRA_LEFT_CEN: cmdMas2.left = BUTT_FRA_LEFT_CEN
      cmdMas3.left = BUTT_FRA_LEFT_CEN: cmdMas4.left = BUTT_FRA_LEFT_CEN
      cmdMas5.left = BUTT_FRA_LEFT_CEN
      Call ChangeBudgetEquipType("M")
   
      frmMain.lblBudEquipType = ""
      frmMain.lblScreenName.Caption = "เมนูข้อมูลหลัก"
   ElseIf Index = 3 Then
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "tabMain_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function E8_LstWarning() As Integer
   On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim Rowcount As Long
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTION", "1") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_EQUIP_TYPE", IIf(gCurrBudgetEquipType = "", "F", gCurrBudgetEquipType)) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "E8_LstWarning", lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout, , , False) Then GoTo BEFORE_EXIT
   
   Rowcount = val(SASDGetValue(gSaSc, lngSout, "CNT"))
   
   E8_LstWarning = Rowcount

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "LstEqDisposalOrgOth")
   Err.Raise gErrhandler.LastErrNo, "LstEqDisposalOrgOth", gErrhandler.LastErrMsg
End Function


