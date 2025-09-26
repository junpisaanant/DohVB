VERSION 5.00
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmEMSMB01 
   BackColor       =   &H80000014&
   BorderStyle     =   0  'None
   ClientHeight    =   9495
   ClientLeft      =   690
   ClientTop       =   330
   ClientWidth     =   12120
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   9495
   ScaleWidth      =   12120
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   9435
      Left            =   0
      TabIndex        =   3
      Top             =   60
      Width           =   11955
      Begin VB.Frame fraMain 
         BackColor       =   &H00F1E0CD&
         Height          =   6015
         Index           =   0
         Left            =   180
         TabIndex        =   4
         Top             =   405
         Width           =   11505
         Begin VB.CommandButton cmdMenu 
            Caption         =   "ข้อมูลใบเบิกซ่อมของ (พ.4-09)"
            Height          =   585
            Index           =   9
            Left            =   1680
            TabIndex        =   7
            Top             =   1080
            Width           =   4215
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "การสั่งซื้อ / สั่งจ้าง (พ.1-28)"
            Height          =   585
            Index           =   5
            Left            =   6233
            TabIndex        =   16
            Top             =   1440
            Width           =   4215
         End
         Begin VB.CommandButton cmdWarning 
            BackColor       =   &H00C0FFFF&
            Caption         =   "แสดงรายการงานค้างดำเนินการ "
            Height          =   495
            Left            =   8730
            MaskColor       =   &H00C0E0FF&
            Style           =   1  'Graphical
            TabIndex        =   14
            Top             =   5400
            Width           =   2625
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "การตรวจรับพัสดุ (พ.1-28/1)"
            Height          =   585
            Index           =   6
            Left            =   6233
            TabIndex        =   13
            Top             =   2130
            Width           =   4215
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "บันทึกสัญญาซื้อขาย"
            Height          =   585
            Index           =   4
            Left            =   1673
            TabIndex        =   12
            Top             =   4200
            Width           =   4215
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "บันทึกผลการประกวดราคาด้วยวิธีการทางอิเล็กทรอนิกส์"
            Height          =   585
            Index           =   3
            Left            =   1673
            TabIndex        =   11
            Top             =   3510
            Width           =   4215
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "บันทึกบัญชีเปรียบเทียบราคา (พ.1-22)"
            Height          =   585
            Index           =   2
            Left            =   1673
            TabIndex        =   10
            Top             =   2820
            Width           =   4215
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "จัดทำใบจัดซื้อภายในศูนย์เครื่องจักรกล (พ.1-01)"
            Height          =   585
            Index           =   1
            Left            =   1673
            TabIndex        =   9
            Top             =   2130
            Width           =   4215
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "จัดทำใบเบิกของ (พ. 20)"
            Height          =   585
            Index           =   0
            Left            =   1673
            TabIndex        =   8
            Top             =   1440
            Width           =   4215
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "รายงาน"
            Height          =   585
            Index           =   8
            Left            =   6233
            TabIndex        =   6
            Top             =   3510
            Width           =   4215
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "สืบค้น"
            Height          =   585
            Index           =   7
            Left            =   6233
            TabIndex        =   5
            Top             =   2820
            Width           =   4215
         End
         Begin VB.Label Label1 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "ใช้สำหรับเงินทุนหมุนเวียน"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   24
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   600
            Left            =   1680
            TabIndex        =   15
            Top             =   450
            Width           =   8775
         End
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "ออกจากระบบ"
         Height          =   495
         Left            =   8850
         TabIndex        =   1
         Top             =   7230
         Visible         =   0   'False
         Width           =   1815
      End
      Begin VB.CommandButton cmdExitProgram 
         Caption         =   "กลับสู่เมนูก่อนหน้า"
         Height          =   435
         Left            =   10005
         TabIndex        =   0
         Top             =   6525
         Width           =   1665
      End
      Begin EMS_Control.SmartTab stbMainMenu 
         Height          =   375
         Left            =   120
         TabIndex        =   2
         Top             =   0
         Width           =   4155
         _ExtentX        =   7329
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
   End
End
Attribute VB_Name = "frmEMSMB01"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public Event UnloadForm()

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSMB01"
Private Const SCREEN_ID = "EMSMB01"
Private Const TITLE_NAME = "เมนูหลัก"

Private mSCREEN_NO As String

Private mHasWarning As Boolean
Private mPartType As String

Private WithEvents frmB02 As frmEMSMB02
Attribute frmB02.VB_VarHelpID = -1

Private WithEvents frmB01 As frmEMSSB01
Attribute frmB01.VB_VarHelpID = -1
Private WithEvents frmB03 As frmEMSSB03
Attribute frmB03.VB_VarHelpID = -1
Private WithEvents frmB05 As frmEMSSB05
Attribute frmB05.VB_VarHelpID = -1
Private WithEvents frmB08 As frmEMSSB08
Attribute frmB08.VB_VarHelpID = -1
Private WithEvents frmB11 As frmEMSSB11
Attribute frmB11.VB_VarHelpID = -1
Private WithEvents frmB13 As frmEMSSB13
Attribute frmB13.VB_VarHelpID = -1
Private WithEvents frmB22 As frmEMSSB22
Attribute frmB22.VB_VarHelpID = -1
Private WithEvents frmB25 As frmEMSSB25
Attribute frmB25.VB_VarHelpID = -1
Private WithEvents frmB28 As frmEMSSB28
Attribute frmB28.VB_VarHelpID = -1
Private WithEvents frmB29 As frmEMSSB29
Attribute frmB29.VB_VarHelpID = -1

Public Property Let P_PART_TYPE(pVal As String)
   mPartType = pVal
End Property

Public Property Let P_HAS_WARNING(pVal As Boolean)
   mHasWarning = pVal
End Property

Public Sub SetHasWarning(pVal As Boolean)
On Error GoTo ErrHandle

   cmdWarning.Visible = pVal

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetHasWarning")
   Err.Raise gErrhandler.LastErrNo, "SetHasWarning", gErrhandler.LastErrMsg
End Sub

Private Sub InitCtrlProperty()
On Error GoTo ErrHandle
   
   Dim i As Integer
   Dim Index As Integer
   
   Dim isTypeS As Boolean
   
   If gCurrAppPartType = gAppType.App_Part_Type_S Then isTypeS = True
   
   Call SetCtrlProperty(cmdMenu(IIf(isTypeS, cmdMenu.UBound, cmdMenu.LBound)), Index)
   
   For i = 1 To cmdMenu.UBound - 1
      Call SetCtrlProperty(cmdMenu(i), Index)
   Next
   
   Call SetCtrlProperty(cmdWarning, Index)
   Call SetCtrlProperty(cmdExitProgram, Index)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCtrlProperty")
   Err.Raise gErrhandler.LastErrNo, "InitCtrlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub cmdMenu_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Select Case Index
      Case 0
         Set frmB01 = New frmEMSSB01
         Call Openform_Child(frmB01, frmMain.hwnd, True)
      Case 1
         Set frmB03 = New frmEMSSB03
         Call Openform_Child(frmB03, frmMain.hwnd, True)
      Case 2
         Set frmB05 = New frmEMSSB05
         Call Openform_Child(frmB05, frmMain.hwnd, True)
      Case 3
         Set frmB08 = New frmEMSSB08
         Call Openform_Child(frmB08, frmMain.hwnd, True)
      Case 4
         Set frmB11 = New frmEMSSB11
         Call Openform_Child(frmB11, frmMain.hwnd, True)
      Case 5
         Set frmB25 = New frmEMSSB25
         Call Openform_Child(frmB25, frmMain.hwnd, True)
      Case 6
         Set frmB13 = New frmEMSSB13
         Call Openform_Child(frmB13, frmMain.hwnd, True)
      Case 7
         Set frmB02 = New frmEMSMB02
         Call Openform_Child(frmB02, frmMain.hwnd, True)
      Case 8
         Set frmB22 = New frmEMSSB22
         Call Openform_Child(frmB22, frmMain.hwnd, True)
     Case 9
         Set frmB29 = New frmEMSSB29
         Call Openform_Child(frmB29, frmMain.hwnd, True)
   End Select

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMenu_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Set_TabMenu()
On Error GoTo ErrHandle

   With stbMainMenu
      Call .AddMenu(gCurrAppDesc)
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Set_TabMenu")
   Err.Raise gErrhandler.LastErrNo, "Set_TabMenu", gErrhandler.LastErrMsg
End Sub

Private Sub SetTab()
On Error GoTo ErrHandle

   stbMainMenu.DrawImage
   stbMainMenu.Left = 60
   fraMain(0).Top = 350
   fraMain(0).Left = 60

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTab")
   Err.Raise gErrhandler.LastErrNo, "SetTab", gErrhandler.LastErrMsg
End Sub

Private Sub cmdWarning_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Set frmB28 = New frmEMSSB28
   Call Openform_Child(frmB28, frmMain.hwnd, True)
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdWarning_Click")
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
   frmMain.cStatusBar1.FormNo = mSCREEN_NO
   Call SetTab
   Call Refresh_Tab_Control(Me)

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
   
   Dim i As Integer

   gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code
   gCurrBudgetEquipDesc = gBudgetEquipType.NonGov_Desc
   gCurrBudgetType = gBudgetType.NonGov_Code
   gCurrBudgetDesc = gBudgetType.NonGov_Desc
   gSelectBudget = gBudgetType.NonGov_Code
   
   mSCREEN_NO = Format_ScreenNo(SCREEN_ID, gCurrAppPartType)
   Me.tag = mSCREEN_NO
   
   If gCurrAppPartType = gAppType.App_Part_Type_S Then
      cmdMenu(0).Visible = False
      cmdMenu(9).Visible = True
      cmdMenu(9).Top = cmdMenu(0).Top
      cmdMenu(9).Left = cmdMenu(0).Left
      cmdMenu(1).Caption = "จัดทำใบจัดจ้างภายในศูนย์เครื่องจักรกล (พ.1-01)"
      cmdMenu(4).Caption = "บันทึกสัญญาจ้าง"
   Else
      cmdMenu(0).Visible = True
      cmdMenu(9).Visible = False
   End If
   
   Call SetTagButton
   Call InitForm_Style(Me, True, True)
   Call InitCtrlProperty
   Call Set_TabMenu
   
   stbMainMenu.ShowMenu
   
   Call mLock.UnlockUI
   stbMainMenu.Selected(0) = True
   
   For i = fraMain.LBound To fraMain.UBound
      fraMain(i).BackColor = COLOR_TAB_PANEL
   Next i
 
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

   Call stbMainMenu.UsrTabTerminate_EX
   Set mLock = Nothing
   RaiseEvent UnloadForm

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub SetTagButton()
On Error GoTo ErrHandle
   
   Dim partTypeCode As String
   Dim partTypeCodeM As String
   
   Select Case gCurrAppPartType
      Case gAppType.App_Part_Type_E
         partTypeCode = "EMSSB"
         partTypeCodeM = "EMSMB"
   
      Case gAppType.App_Part_Type_P
         partTypeCode = "EMSSC"
         partTypeCodeM = "EMSMC"
         
      Case gAppType.App_Part_Type_S
         partTypeCode = "EMSSE"
         partTypeCodeM = "EMSME"
   End Select

   cmdMenu(0).tag = partTypeCode & "01"
   cmdMenu(1).tag = partTypeCode & "03"
   cmdMenu(2).tag = partTypeCode & "05"
   cmdMenu(3).tag = partTypeCode & "08"
   cmdMenu(4).tag = partTypeCode & "11"
   cmdMenu(5).tag = partTypeCode & "25"
   cmdMenu(6).tag = partTypeCode & "13"
   cmdMenu(7).tag = partTypeCodeM & "02"
   cmdMenu(8).tag = partTypeCode & "22"
   cmdMenu(9).tag = partTypeCode & "29"

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTagButton")
   Err.Raise gErrhandler.LastErrNo, "SetTagButton", gErrhandler.LastErrMsg
End Sub

Private Sub frmB01_UnloadForm()
   Set frmB01 = Nothing
   Call Me.Show
End Sub

Private Sub frmB02_UnloadForm()
   Set frmB02 = Nothing
   Call Me.Show
End Sub

Private Sub frmB03_UnloadForm()
   Set frmB03 = Nothing
   Call Me.Show
End Sub

Private Sub frmB05_UnloadForm()
   Set frmB05 = Nothing
   Call Me.Show
End Sub

Private Sub frmB08_UnloadForm()
   Set frmB08 = Nothing
   Call Me.Show
End Sub

Private Sub frmB11_UnloadForm()
   Set frmB11 = Nothing
   Call Me.Show
End Sub

Private Sub frmB13_UnloadForm()
   Set frmB13 = Nothing
   Call Me.Show
End Sub

Private Sub frmB22_UnloadForm()
   Set frmB22 = Nothing
   Call Me.Show
End Sub

Private Sub frmB25_UnloadForm()
   Set frmB25 = Nothing
   Call Me.Show
End Sub

Private Sub frmB28_UnloadForm()
   Set frmB28 = Nothing
   Call Me.Show
End Sub

Private Sub frmB29_UnloadForm()
   Set frmB29 = Nothing
   Call Me.Show
End Sub


Private Sub stbMainMenu_Click(Index As Integer)
On Error GoTo ErrHandle
Dim iX As Integer

    If Not mLock.LockUI Then
        Exit Sub
    End If

   For iX = 0 To fraMain.count - 1
      fraMain(iX).Visible = CBool(iX = Index)
      fraMain(iX).Left = 60
      fraMain(iX).Top = 350
      fraMain(iX).Width = 11600
      fraMain(iX).Height = 6150
   Next

   frmMain.lblBudEquipType = gCurrBudgetEquipDesc

   Select Case Index
      Case 0
         frmMain.lblScreenName.Caption = TITLE_NAME
      Case 1
         frmMain.lblScreenName.Caption = "เมนู" & gCurrAppDesc
   End Select

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "stbMainMenu_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub CmdChangePWD_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Screen.MousePointer = vbDefault
   frmChangePassword.Show vbModal
   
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
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Me.Hide
   Call Unload(Me)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExitProgram_Click()
On Error GoTo ErrHandle

   Call Unload(Me)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExitProgram_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
