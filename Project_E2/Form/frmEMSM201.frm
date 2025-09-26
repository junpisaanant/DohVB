VERSION 5.00
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmEMSM201 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   8460
   ClientLeft      =   -2325
   ClientTop       =   855
   ClientWidth     =   14130
   LinkTopic       =   "Form1"
   ScaleHeight     =   8460
   ScaleWidth      =   14130
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdLogOut 
      Caption         =   "ออกจากระบบ"
      Height          =   495
      Left            =   2040
      TabIndex        =   37
      Top             =   6620
      Width           =   1815
   End
   Begin VB.CommandButton CmdChangePWD 
      Caption         =   "เปลี่ยนรหัสผ่าน"
      Height          =   495
      Left            =   100
      TabIndex        =   36
      Top             =   6620
      Width           =   1815
   End
   Begin VB.CommandButton cmdExitProgram 
      Caption         =   "จบโปรแกรม"
      Height          =   495
      Left            =   9845
      TabIndex        =   38
      Top             =   6620
      Width           =   1815
   End
   Begin EMS_Control.SmartTab stbMainMenu 
      Height          =   450
      Left            =   45
      TabIndex        =   39
      Top             =   0
      Width           =   8010
      _ExtentX        =   14129
      _ExtentY        =   794
      CaptionColor    =   4210752
      BeginProperty CaptionFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      DisableCaptionColor=   14737632
      FocusLineColor  =   0
      MenuStyle       =   0
      FixWidth        =   0   'False
   End
   Begin VB.Frame fraMain 
      BackColor       =   &H00E8EFE0&
      Height          =   5205
      Index           =   1
      Left            =   330
      TabIndex        =   42
      Top             =   960
      Width           =   10605
      Begin VB.CommandButton cmdMenuM 
         Caption         =   "      ข้อมูลตำแหน่งผู้รับผิดชอบในใบ พ.1-26        สำหรับงานเช่า"
         Height          =   495
         Index           =   9
         Left            =   5880
         TabIndex        =   22
         Top             =   2700
         Width           =   3615
      End
      Begin VB.CommandButton cmdMenuM 
         Caption         =   "ข้อมูลประเภทหน่วยงานของผู้เช่า"
         Height          =   495
         Index           =   6
         Left            =   5880
         TabIndex        =   19
         Top             =   900
         Width           =   3615
      End
      Begin VB.CommandButton cmdMenuM 
         Caption         =   "ข้อมูลทะเบียนผู้เช่านอกกรมทางหลวง"
         Height          =   495
         Index           =   8
         Left            =   5880
         TabIndex        =   21
         Top             =   2100
         Width           =   3615
      End
      Begin VB.CommandButton cmdMenuM 
         Caption         =   "ข้อมูลทะเบียนผู้เช่ากรมทางหลวง"
         Height          =   495
         Index           =   7
         Left            =   5880
         TabIndex        =   20
         Top             =   1500
         Width           =   3615
      End
      Begin VB.CommandButton cmdMenuM 
         Caption         =   "ข้อมูลชื่อตำแหน่งพนักงานขับ/ควบคุม"
         Height          =   495
         Index           =   2
         Left            =   2040
         TabIndex        =   15
         Top             =   2100
         Width           =   3615
      End
      Begin VB.CommandButton cmdMenuM 
         Caption         =   "บัญชีอัตราพนักงานขับ/ควบคุม"
         Height          =   495
         Index           =   1
         Left            =   2040
         TabIndex        =   14
         Top             =   1500
         Width           =   3615
      End
      Begin VB.CommandButton cmdMenuM 
         Caption         =   "บัญชีอัตราค่าเช่า"
         Height          =   495
         Index           =   0
         Left            =   2040
         TabIndex        =   13
         Top             =   900
         Width           =   3615
      End
      Begin VB.CommandButton cmdMenuM 
         Caption         =   "ข้อมูลกลุ่มเครื่องจักรกล"
         Height          =   495
         Index           =   5
         Left            =   2040
         TabIndex        =   18
         Top             =   3300
         Width           =   3615
      End
      Begin VB.CommandButton cmdMenuM 
         Caption         =   "ข้อมูลประเภทงาน"
         Height          =   495
         Index           =   4
         Left            =   2040
         TabIndex        =   17
         Top             =   2700
         Width           =   3615
      End
      Begin VB.CommandButton cmdMenuM 
         Caption         =   "ข้อมูลรหัสค่าเช่า"
         Height          =   495
         Index           =   3
         Left            =   -3270
         TabIndex        =   16
         Top             =   4710
         Visible         =   0   'False
         Width           =   3615
      End
   End
   Begin VB.Frame fraMain 
      BackColor       =   &H00E8EFE0&
      Height          =   6075
      Index           =   2
      Left            =   90
      TabIndex        =   43
      Top             =   360
      Width           =   11235
      Begin VB.CommandButton cmdMenuB 
         BackColor       =   &H00C0E0FF&
         Caption         =   "แสดงรายการงานค้างดำเนินการ "
         Height          =   495
         Index           =   15
         Left            =   8670
         MaskColor       =   &H00C0E0FF&
         Style           =   1  'Graphical
         TabIndex        =   46
         Top             =   5730
         Width           =   2895
      End
      Begin VB.CommandButton cmdMenuB 
         Caption         =   "การสรุปข้อมูลสถิติเช่า/ใช้ เครื่องจักรกล"
         Height          =   495
         Index           =   9
         Left            =   5880
         TabIndex        =   9
         Top             =   2110
         Width           =   3615
      End
      Begin VB.CommandButton cmdMenuB 
         Caption         =   "การขอแก้ไขค่าเช่า"
         Height          =   495
         Index           =   8
         Left            =   5880
         TabIndex        =   8
         Top             =   1505
         Width           =   3615
      End
      Begin VB.CommandButton cmdMenuB 
         Caption         =   "                 การตรวจสอบเครื่องจักรกล                     ที่ไม่มีสัญญาเช่าประจำวัน"
         Height          =   495
         Index           =   6
         Left            =   2040
         TabIndex        =   6
         Top             =   4530
         Width           =   3615
      End
      Begin VB.CommandButton cmdMenuB 
         Caption         =   "การขอใช้เครื่องจักรกล"
         Height          =   495
         Index           =   1
         Left            =   2040
         TabIndex        =   1
         Top             =   1505
         Width           =   3615
      End
      Begin VB.CommandButton cmdMenuB 
         Caption         =   "การประมาณการรายได้ค่าเช่าประจำปี"
         Height          =   495
         Index           =   10
         Left            =   5880
         TabIndex        =   10
         Top             =   2715
         Width           =   3615
      End
      Begin VB.CommandButton cmdMenuB 
         Caption         =   "การรับโอนเครื่องจักรกล"
         Height          =   495
         Index           =   4
         Left            =   2040
         TabIndex        =   4
         Top             =   3320
         Width           =   3615
      End
      Begin VB.CommandButton cmdMenuB 
         Caption         =   "รายงาน"
         Height          =   495
         Index           =   12
         Left            =   5880
         TabIndex        =   12
         Top             =   3925
         Width           =   3615
      End
      Begin VB.CommandButton cmdMenuB 
         Caption         =   "การคำนวณค่าเช่าส่งฝ่ายบัญชี"
         Height          =   495
         Index           =   7
         Left            =   5880
         TabIndex        =   7
         Top             =   900
         Width           =   3615
      End
      Begin VB.CommandButton cmdMenuB 
         Caption         =   "การขอเลิกเช่าเครื่องจักรกล"
         Height          =   495
         Index           =   2
         Left            =   2040
         TabIndex        =   2
         Top             =   2110
         Width           =   3615
      End
      Begin VB.CommandButton cmdMenuB 
         Caption         =   "บันทึกการปฏิบัติงานของเครื่องจักร-ยานพาหนะ"
         Height          =   495
         Index           =   5
         Left            =   2040
         TabIndex        =   5
         Top             =   3925
         Width           =   3615
      End
      Begin VB.CommandButton cmdMenuB 
         Caption         =   "การขอโอนย้ายเครื่องจักรกล"
         Height          =   495
         Index           =   3
         Left            =   2040
         TabIndex        =   3
         Top             =   2715
         Width           =   3615
      End
      Begin VB.CommandButton cmdMenuB 
         Caption         =   "การขอเช่าเครื่องจักรกล"
         Height          =   495
         Index           =   0
         Left            =   2040
         TabIndex        =   0
         Top             =   900
         Width           =   3615
      End
      Begin VB.CommandButton cmdMenuB 
         Caption         =   "การสืบค้นข้อมูล"
         Height          =   495
         Index           =   11
         Left            =   5880
         TabIndex        =   11
         Top             =   3320
         Width           =   3615
      End
      Begin VB.CommandButton cmdMenu 
         Caption         =   "กำหนดบัญชีอัตราค่าเช่าเครื่องจักรกล"
         Height          =   495
         Index           =   10
         Left            =   2040
         TabIndex        =   44
         Top             =   4530
         Width           =   3615
      End
   End
   Begin VB.Frame fraMain 
      BackColor       =   &H00E8EFE0&
      Height          =   6045
      Index           =   0
      Left            =   390
      TabIndex        =   41
      Top             =   360
      Width           =   10935
      Begin VB.CommandButton cmdMenuF 
         BackColor       =   &H00C0E0FF&
         Caption         =   "แสดงรายการงานค้างดำเนินการ "
         Height          =   495
         Index           =   13
         Left            =   8670
         MaskColor       =   &H00C0E0FF&
         Style           =   1  'Graphical
         TabIndex        =   47
         Top             =   5730
         Width           =   2895
      End
      Begin VB.CommandButton cmdMenuF 
         Caption         =   "การสรุปข้อมูลสถิติเช่า/ใช้ เครื่องจักรกล"
         Height          =   495
         Index           =   9
         Left            =   5880
         TabIndex        =   32
         Top             =   2100
         Width           =   3615
      End
      Begin VB.CommandButton cmdMenuF 
         Caption         =   "การขอแก้ไขค่าเช่า"
         Height          =   495
         Index           =   8
         Left            =   5880
         TabIndex        =   31
         Top             =   1500
         Width           =   3615
      End
      Begin VB.CommandButton cmdMenuF 
         Caption         =   "การขอใช้เครื่องจักรกล"
         Height          =   495
         Index           =   1
         Left            =   2040
         TabIndex        =   24
         Top             =   1500
         Width           =   3615
      End
      Begin VB.CommandButton cmdMenuF 
         Caption         =   "                 การตรวจสอบเครื่องจักรกล                     ที่ไม่มีสัญญาเช่าประจำวัน"
         Height          =   495
         Index           =   6
         Left            =   2040
         TabIndex        =   29
         Top             =   4530
         Width           =   3615
      End
      Begin VB.CommandButton cmdMenuF 
         Caption         =   "การประมาณการรายได้ค่าเช่าประจำปี"
         Height          =   495
         Index           =   10
         Left            =   5880
         TabIndex        =   33
         Top             =   2700
         Width           =   3615
      End
      Begin VB.CommandButton cmdMenuF 
         Caption         =   "การสืบค้นข้อมูล"
         Height          =   495
         Index           =   11
         Left            =   5880
         TabIndex        =   34
         Top             =   3300
         Width           =   3615
      End
      Begin VB.CommandButton cmdMenuF 
         Caption         =   "การขอเช่าเครื่องจักรกล"
         Height          =   495
         Index           =   0
         Left            =   2040
         TabIndex        =   23
         Top             =   900
         Width           =   3615
      End
      Begin VB.CommandButton cmdMenuF 
         Caption         =   "การขอโอนย้ายเครื่องจักรกล"
         Height          =   495
         Index           =   3
         Left            =   2040
         TabIndex        =   26
         Top             =   2700
         Width           =   3615
      End
      Begin VB.CommandButton cmdMenuF 
         Caption         =   "บันทึกการปฏิบัติงานของเครื่องจักร-ยานพาหนะ"
         Height          =   495
         Index           =   5
         Left            =   2040
         TabIndex        =   28
         Top             =   3900
         Width           =   3615
      End
      Begin VB.CommandButton cmdMenuF 
         Caption         =   "การขอเลิกเช่าเครื่องจักรกล"
         Height          =   495
         Index           =   2
         Left            =   2040
         TabIndex        =   25
         Top             =   2100
         Width           =   3615
      End
      Begin VB.CommandButton cmdMenuF 
         Caption         =   "การคำนวณค่าเช่าส่งฝ่ายบัญชี"
         Height          =   495
         Index           =   7
         Left            =   5880
         TabIndex        =   30
         Top             =   900
         Width           =   3615
      End
      Begin VB.CommandButton cmdMenuF 
         Caption         =   "รายงาน"
         Height          =   495
         Index           =   12
         Left            =   5880
         TabIndex        =   35
         Top             =   3900
         Width           =   3615
      End
      Begin VB.CommandButton cmdMenuF 
         Caption         =   "การรับโอนเครื่องจักรกล"
         Height          =   495
         Index           =   4
         Left            =   2040
         TabIndex        =   27
         Top             =   3300
         Width           =   3615
      End
   End
   Begin VB.Label lblExpire 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   285
      Left            =   3930
      TabIndex        =   45
      Top             =   6720
      Width           =   5835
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
      Left            =   60
      TabIndex        =   40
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
Attribute VB_Name = "frmEMSM201"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSM201"
Private Const SCREEN_ID = "EMSM201"
Private Const TITLE_NAME = "เมนูหลัก"

Private Const MENU_NAME_0 = "งานเงินทุนหมุนเวียน"
Private Const MENU_NAME_1 = "นอกเงินทุนหมุนเวียน"
Private Const MENU_NAME_2 = "ข้อมูลหลัก"

Private Const CONST_TAB0 = "EMSM201-F"
Private Const CONST_TAB1 = "EMSM201-B"
Private Const CONST_TAB2 = "EMSM201-M"

Private bListWarnedB As Boolean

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

Private Sub cmdDrivePosition_Click()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS287, frmMain.hwnd, True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDrivePosition_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExitProgram_Click()
   On Error GoTo ErrHandle

   If Not MsgBox_UnloadProgram Then GoTo BEFORE_EXIT
   Call DisConnect(gSASc)
   Unload frmMain
   Unload Me
   Call TerminateMain
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExitProgram_Click")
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

Private Sub cmdMenu_Click(Index As Integer)
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   Select Case Index
      Case 0   'กำหนดบัญชีอัตราค่าเช่าเครื่องจักรกล
         Call Openform_Child(frmEMSS232, frmMain.hwnd, True)
      Case 1   'กำหนดอัตราค่าเช่าเครื่องจักรกลกรมทางหลวง

      Case 2   'การขอเช่าเครื่องจักรกล
         Call Openform_Child(frmEMSS201, frmMain.hwnd, True)
      Case 3   'การขอเลิกเช่าเครื่องจักรกล
         Call Openform_Child(frmEMSS202, frmMain.hwnd, True)
      Case 4   'การขอโอนย้ายเครื่องจักรกล
         Dim frm As frmEMSS203
         Set frm = New frmEMSS203
         frm.setSCREEN_ID = Enum_EQUIP_TRAN.SEND
         Load frm
         Call Openform_Child(frm, frmMain.hwnd, True)
      Case 5   'การรับโอนเครื่องจักรกล
         Dim frm3 As frmEMSS203
         Set frm3 = New frmEMSS203
         frm3.setSCREEN_ID = Enum_EQUIP_TRAN.Recieve
         Load frm3
         
         Call Openform_Child(frm3, frmMain.hwnd, True)
      Case 6   'บันทึกการปฏิบัติงานของเครื่องจักร-ยานพาหนะ
         Call Openform_Child(frmEMSS204, frmMain.hwnd, True)
      Case 7   'การคำนวณค่าเช่า
         Call Openform_Child(frmEMSS273, frmMain.hwnd, True)
         'Call Openform_Child(frmEMSS205, frmMain.hwnd, True)
      Case 8   'การสืบค้นข้อมูล
         Call Openform_Child(frmEMSM202, frmMain.hwnd, True)
      Case 9   'รายงาน
         Call Openform_Child(frmEMSS225, frmMain.hwnd, True)
      Case 10   'กำหนดบัญชีอัตราค่าเช่าเครื่องจักรกล
         Call Openform_Child(frmEMSS232, frmMain.hwnd, True)
         'Case 11   'กำหนดอัตราค่าเช่าเครื่องจักรกลกรมทางหลวง
         'Call Openform_Child(frmEMSS207, frmMain.hwnd, True)
      Case 12   'การขอเช่าเครื่องจักรกล
         Call Openform_Child(frmEMSS201, frmMain.hwnd, True)
      Case 13   'การขอเลิกเช่าเครื่องจักรกล
         Call Openform_Child(frmEMSS202, frmMain.hwnd, True)
      Case 14   'การขอโอนย้ายเครื่องจักรกล
         Dim frm2 As frmEMSS203
         Set frm2 = New frmEMSS203
         frm2.setSCREEN_ID = Enum_EQUIP_TRAN.SEND
         Load frm2
         Call Openform_Child(frm2, frmMain.hwnd, True)
      Case 15   'การรับโอนเครื่องจักรกล
         Dim frm4 As frmEMSS203
         Set frm4 = New frmEMSS203
         frm4.setSCREEN_ID = Enum_EQUIP_TRAN.Recieve
         Load frm4
         
         Call Openform_Child(frm4, frmMain.hwnd, True)
      Case 16   'บันทึกการปฏิบัติงานของเครื่องจักร-ยานพาหนะ
         Call Openform_Child(frmEMSS204, frmMain.hwnd, True)
      Case 17   'การคำนวณค่าเช่า
         Call Openform_Child(frmEMSS273, frmMain.hwnd, True)
         'Call Openform_Child(frmEMSS205, frmMain.hwnd, True)
      Case 18   'การสืบค้นข้อมูล
         Call Openform_Child(frmEMSM202, frmMain.hwnd, True)
      Case 19   'รายงาน
         Call Openform_Child(frmEMSS225, frmMain.hwnd, True)
      Case 20   'รายงาน
         Call Openform_Child(frmEMSS294, frmMain.hwnd, True)
      Case 21   '
         Call Openform_Child(frmEMSS205, frmMain.hwnd, True)
      Case 22   '
         Call Openform_Child(frmEMSS295, frmMain.hwnd, True)
      Case 23   '
         Call Openform_Child(frmEMSS276, frmMain.hwnd, True)
      Case 24   '
         Call Openform_Child(frmEMSS276, frmMain.hwnd, True)
      Case 25   '
         Call Openform_Child(frmEMSS279, frmMain.hwnd, True)
      Case 26   '
         Call Openform_Child(frmEMSS294, frmMain.hwnd, True)
      Case 27   '
         Call Openform_Child(frmEMSS279, frmMain.hwnd, True)
      Case 28   '
         Call Openform_Child(frmEMSS205, frmMain.hwnd, True)
      Case 31   '
         Call Openform_Child(frmEMSS295, frmMain.hwnd, True)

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

Private Sub cmdMenuData_Click()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSM203, frmMain.hwnd, True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMenuData_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdMenuB_Click(Index As Integer)
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   Select Case Index
      Case 0   'การขอเช่าเครื่องจักรกล
         Call Openform_Child(frmEMSS201, frmMain.hwnd, True)
      Case 1   'การขอใช้เครื่องจักรกล
         Call Openform_Child(frmEMSS276, frmMain.hwnd, True)
      Case 2   'การขอเลิกเช่าเครื่องจักรกล
         Call Openform_Child(frmEMSS202, frmMain.hwnd, True)
      Case 3   'การขอโอนย้ายเครื่องจักรกล
         Dim frm As frmEMSS203
         Set frm = New frmEMSS203
         frm.setSCREEN_ID = Enum_EQUIP_TRAN.SEND
         Load frm
         Call Openform_Child(frm, frmMain.hwnd, True)
      Case 4   'การรับโอนเครื่องจักรกล
         Dim frm2 As frmEMSS203
         Set frm2 = New frmEMSS203
         frm2.setSCREEN_ID = Enum_EQUIP_TRAN.Recieve
         Load frm2
         Call Openform_Child(frm2, frmMain.hwnd, True)
      Case 5   'บันทึกการปฏิบัติงานของเครื่องจักร-ยานพาหนะ
         Call Openform_Child(frmEMSS204, frmMain.hwnd, True)
      Case 6   'การตรวจสอบเครื่องจักรกลที่ไม่มีสัญญาเช่าประจำวัน
         Call Openform_Child(frmEMSS294, frmMain.hwnd, True)
      Case 7   'การคำนวณค่าเช่าส่งฝ่ายบัญชี
         Call Openform_Child(frmEMSS273, frmMain.hwnd, True)
      Case 8   'การขอแก้ไขค่าเช่า
         Call Openform_Child(frmEMSS279, frmMain.hwnd, True)
      Case 9   'การสรุปข้อมูลสถิติเช่า/ใช้ เครื่องจักรกล
         Call Openform_Child(frmEMSS205, frmMain.hwnd, True)
      Case 10   'การประมาณการรายได้ค่าเช่าประจำปี
         Call Openform_Child(frmEMSS295_V2, frmMain.hwnd, True)
      Case 11   'การสืบค้นข้อมูล
         Call Openform_Child(frmEMSM202, frmMain.hwnd, True)
      Case 12   'รายงาน
         Call Openform_Child(frmEMSS225, frmMain.hwnd, True)
      Case 13   'งานค้าง
         Dim frm250F As frmEMSS250
         Set frm250F = New frmEMSS250
         frm250F.FrmMainMenu = True
         Call Openform_Child(frm250F, frmMain.hwnd, True)
      Case 15   'งานค้าง
         Dim frm250B As frmEMSS250
         Set frm250B = New frmEMSS250
         frm250B.FrmMainMenu = True
         Call Openform_Child(frm250B, frmMain.hwnd, True)
   End Select

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMenuB_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdMenuF_Click(Index As Integer)
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Select Case Index
      Case 0   'การขอเช่าเครื่องจักรกล
         Call Openform_Child(frmEMSS201, frmMain.hwnd, True)
      Case 1   'การขอใช้เครื่องจักรกล
         Call Openform_Child(frmEMSS276, frmMain.hwnd, True)
      Case 2   'การขอเลิกเช่าเครื่องจักรกล
         Call Openform_Child(frmEMSS202, frmMain.hwnd, True)
      Case 3   'การขอโอนย้ายเครื่องจักรกล
         Dim frm As frmEMSS203
         Set frm = New frmEMSS203
         frm.setSCREEN_ID = Enum_EQUIP_TRAN.SEND
         Load frm
         Call Openform_Child(frm, frmMain.hwnd, True)
      Case 4   'การรับโอนเครื่องจักรกล
         Dim frm2 As frmEMSS203
         Set frm2 = New frmEMSS203
         frm2.setSCREEN_ID = Enum_EQUIP_TRAN.Recieve
         Load frm2
         Call Openform_Child(frm2, frmMain.hwnd, True)
      Case 5   'บันทึกการปฏิบัติงานของเครื่องจักร-ยานพาหนะ
         Call Openform_Child(frmEMSS204, frmMain.hwnd, True)
      Case 6   'การตรวจสอบเครื่องจักรกลที่ไม่มีสัญญาเช่าประจำวัน
         Call Openform_Child(frmEMSS294, frmMain.hwnd, True)
      Case 7   'การคำนวณค่าเช่าส่งฝ่ายบัญชี
         Call Openform_Child(frmEMSS273, frmMain.hwnd, True)
      Case 8   'การขอแก้ไขค่าเช่า
         Call Openform_Child(frmEMSS279, frmMain.hwnd, True)
      Case 9   'การสรุปข้อมูลสถิติเช่า/ใช้ เครื่องจักรกล
         Call Openform_Child(frmEMSS205, frmMain.hwnd, True)
      Case 10   'การประมาณการรายได้ค่าเช่าประจำปี
         Call Openform_Child(frmEMSS295_V2, frmMain.hwnd, True)
      Case 11   'การสืบค้นข้อมูล
         Call Openform_Child(frmEMSM202, frmMain.hwnd, True)
      Case 12   'รายงาน
         Call Openform_Child(frmEMSS225, frmMain.hwnd, True)
      Case 13   'งานค้าง
         Dim frm250F As frmEMSS250
         Set frm250F = New frmEMSS250
         frm250F.FrmMainMenu = True
         Call Openform_Child(frm250F, frmMain.hwnd, True)
   End Select

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMenuF_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdP126Position_Click()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS280, frmMain.hwnd, True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdP126Position_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdRateDrive_Click()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS262, frmMain.hwnd, True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdRate_Rent_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdGroup_rent_Click()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS237, frmMain.hwnd, True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdGroup_rent_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdRate_Click()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS210, frmMain.hwnd, True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdRate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdRenterIn_Click()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS264, frmMain.hwnd, True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdRenterIn_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdRenterOut_Click()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS263, frmMain.hwnd, True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdRenterOut_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdRenterType_Click()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS298, frmMain.hwnd, True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdRenterType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdType_job_Click()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS233, frmMain.hwnd, True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdType_job_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdType_Rent_Click()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS209, frmMain.hwnd, True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdType_Rent_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdMenuM_Click(Index As Integer)
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Select Case Index
      Case 0   'บัญชีอัตราค่าเช่า
         Call Openform_Child(frmEMSM201_1, frmMain.hwnd, True)
      Case 1   'บัญชีอัตราพนักงานขับ/ควบคุม
         Call Openform_Child(frmEMSS262, frmMain.hwnd, True)
      Case 2   'ชื่อตำแหน่งพนักงานขับ/ควบคุม
         Call Openform_Child(frmEMSS287, frmMain.hwnd, True)
      Case 3   'ข้อมูลรหัสค่าเช่า
         Call Openform_Child(frmEMSS210, frmMain.hwnd, True)
      Case 4   'ข้อมูลประเภทงาน
         Call Openform_Child(frmEMSS233, frmMain.hwnd, True)
      Case 5   'ข้อมูลกลุ่มเครื่องจักรกล
         Call Openform_Child(frmEMSS237, frmMain.hwnd, True)
      Case 6   'ข้อมูลประเภทหน่วยงานของผู้เช่า
         Call Openform_Child(frmEMSS298, frmMain.hwnd, True)
      Case 7   'ข้อมูลทะเบียนผู้เช่ากรมทางหลวง
         Call Openform_Child(frmEMSS264, frmMain.hwnd, True)
      Case 8   'ข้อมูลทะเบียนผู้เช่านอกกรมทางหลวง
         Call Openform_Child(frmEMSS263, frmMain.hwnd, True)
      Case 9   'ข้อมูลตำแหน่งผู้รับผิดชอบในใบ พ.1-26 สำหรับงานเช่า
         Call Openform_Child(frmEMSS280, frmMain.hwnd, True)
'      Case 10 'ข้อมูลเป้าหมายเช่า/ใช้ เครื่องจักรกล
'         Call Openform_Child(frmEMSS207, frmMain.hwnd, True)
   End Select

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMenuM_Click")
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
   'Call setTab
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

Private Sub Set_TabMenu()
   On Error GoTo ErrHandle

   With stbMainMenu
      Call .AddMenu(MENU_NAME_0)
      Call .AddMenu(MENU_NAME_1)
      Call .AddMenu(MENU_NAME_2)
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Set_TabMenu")
   Err.Raise gErrhandler.LastErrNo, "Set_TabMenu", gErrhandler.LastErrMsg
End Sub

Private Sub setTab()
   On Error GoTo ErrHandle

   stbMainMenu.DrawImage
   
   '//**'งานเงินทุนหมุนเวียน
   '   fraMain(0).BackColor = &HF1E0CD
   '   stbMainMenu.Left = 60
   '   fraMain(0).Top = 350
   '   fraMain(0).Left = 60
   '
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "setTab")
   Err.Raise gErrhandler.LastErrNo, "setTab", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Load()
   On Error GoTo ErrHandle

   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   cmdMenuF(0).tag = "EMSS201-" & gBudgetEquipType.NonGov_Code
   cmdMenuF(1).tag = "EMSS276-" & gBudgetEquipType.NonGov_Code
   cmdMenuF(2).tag = "EMSS202-" & gBudgetEquipType.NonGov_Code
   cmdMenuF(3).tag = "EMSS203-" & gBudgetEquipType.NonGov_Code
   cmdMenuF(4).tag = "EMSS203-" & gBudgetEquipType.NonGov_Code
   cmdMenuF(5).tag = "EMSS204-" & gBudgetEquipType.NonGov_Code
   cmdMenuF(6).tag = "EMSS294-" & gBudgetEquipType.NonGov_Code
   cmdMenuF(7).tag = "EMSS273-" & gBudgetEquipType.NonGov_Code
   cmdMenuF(8).tag = "EMSS279-" & gBudgetEquipType.NonGov_Code
   cmdMenuF(9).tag = "EMSS205-" & gBudgetEquipType.NonGov_Code
   cmdMenuF(10).tag = "EMSS295-" & gBudgetEquipType.NonGov_Code
   cmdMenuF(11).tag = "EMSM202-" & gBudgetEquipType.NonGov_Code
   cmdMenuF(12).tag = "EMSS225-" & gBudgetEquipType.NonGov_Code
   Call SetTagPermission(Me, CONST_TAB0, True)
   
   cmdMenuB(0).tag = "EMSS201-" & gBudgetEquipType.Gov_Code
   cmdMenuB(1).tag = "EMSS276-" & gBudgetEquipType.Gov_Code
   cmdMenuB(2).tag = "EMSS202-" & gBudgetEquipType.Gov_Code
   cmdMenuB(3).tag = "EMSS203-" & gBudgetEquipType.Gov_Code
   cmdMenuB(4).tag = "EMSS203-" & gBudgetEquipType.Gov_Code
   cmdMenuB(5).tag = "EMSS204-" & gBudgetEquipType.Gov_Code
   cmdMenuB(6).tag = "EMSS294-" & gBudgetEquipType.Gov_Code
   cmdMenuB(7).tag = "EMSS273-" & gBudgetEquipType.Gov_Code
   cmdMenuB(8).tag = "EMSS279-" & gBudgetEquipType.Gov_Code
   cmdMenuB(9).tag = "EMSS205-" & gBudgetEquipType.Gov_Code
   cmdMenuB(10).tag = "EMSS295-" & gBudgetEquipType.Gov_Code
   cmdMenuB(11).tag = "EMSM202-" & gBudgetEquipType.Gov_Code
   cmdMenuB(12).tag = "EMSS225-" & gBudgetEquipType.Gov_Code
   Call SetTagPermission(Me, CONST_TAB1, True)
            
   cmdMenuM(0).tag = "EMSM201_1"
   cmdMenuM(1).tag = "EMSS262"
   cmdMenuM(2).tag = "EMSS287"
   cmdMenuM(3).tag = "EMSS298"
   cmdMenuM(4).tag = "EMSS233"
   cmdMenuM(5).tag = "EMSS237"
   cmdMenuM(6).tag = "EMSS298"
   cmdMenuM(7).tag = "EMSS264"
   cmdMenuM(8).tag = "EMSS263"
   cmdMenuM(9).tag = "EMSS280"
   Call SetTagPermission(Me, CONST_TAB2, True)

   Call InitForm_Style(Me, True, True)
   Call Set_TabMenu
   Call stbMainMenu.ShowMenu
   Call mLock.UnlockUI
   stbMainMenu.Selected(0) = True
   cmdLogOut.top = CmdChangePWD.top
   cmdLogOut.Left = CmdChangePWD.Left + CmdChangePWD.Width + 100
   stbMainMenu.ZOrder (1)
   lblExpire.Caption = glblExpire
   
   bListWarnedB = False
   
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

Private Sub SetHide_Head()
   On Error GoTo ErrHandle

   Dim iX As Integer

   '// ไม่แสดง
   For iX = 0 To 2
      fraMain(iX).Visible = False
      fraMain(iX).Left = 60
      fraMain(iX).top = 350
      '      fraMain(iX).BackColor = &HF1E0CD
      fraMain(iX).Width = 11600
      fraMain(iX).Height = 6255
   Next
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetHide_Head")
   Err.Raise gErrhandler.LastErrNo, "SetHide_Head", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
   On Error GoTo ErrHandle

   Call stbMainMenu.UsrTabTerminate_EX
   Set mLock = Nothing
   Set frmEMSM201 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub stbMainMenu_Click(Index As Integer)
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SetHide_Head
   
   Select Case Index
      Case 0
         gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code
         gCurrBudgetEquipDesc = gBudgetEquipType.NonGov_Desc
         gCurrBudgetType = gBudgetType.NonGov_Code
         gCurrBudgetDesc = gBudgetType.NonGov_Desc
         frmMain.lblBudEquipType = gCurrBudgetEquipDesc
         frmMain.lblScreenName.Caption = TITLE_NAME
         gSelectBudget = gBudgetType.NonGov_Code
         fraMain(0).Visible = True
         Call ChangeBudgetEquipType(gCurrBudgetEquipType)
         
      Case 1
         gCurrBudgetEquipType = gBudgetEquipType.Gov_Code
         gCurrBudgetEquipDesc = gBudgetEquipType.Gov_Desc
         gCurrBudgetType = gBudgetType.Gov_Code
         gCurrBudgetDesc = gBudgetType.Gov_Desc
         frmMain.lblBudEquipType = gCurrBudgetEquipDesc
         frmMain.lblScreenName.Caption = TITLE_NAME
         gSelectBudget = gBudgetType.Gov_Code
         fraMain(2).Visible = True
         Call ChangeBudgetEquipType(gCurrBudgetEquipType)
         
         If Not bListWarnedB Then
            If CheckListWraningB() > 0 Then
               If MsgBox("มีงานค้าง ต้องการดำเนินการต่อหรือไม่", vbYesNo, _
                  "แจ้งเตือนงานค้างดำเนินการ") = vbYes Then
                  frmEMSS250.FrmMainMenu = True
                  Call Openform_Child(frmEMSS250, frmMain.hwnd, True)
               End If
            End If
            bListWarnedB = True
         End If

      Case 2
         gCurrBudgetEquipType = ""
         gCurrBudgetEquipDesc = ""
         gCurrBudgetType = ""
         gCurrBudgetDesc = ""
         frmMain.lblBudEquipType.Caption = ""
         frmMain.lblScreenName.Caption = "เมนู" & MENU_NAME_2
         gSelectBudget = ""
         fraMain(1).Visible = True
         Call ChangeBudgetEquipType("M")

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

Private Function CheckListWraningB() As Long
   On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim rowCount As Long
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", "B") Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, "E2_LstWarning", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSASc, rcode, , , False) Then GoTo BEFORE_EXIT
   
   rowCount = val(SASDGetValue(gSASc, rcode, "ROWS"))

   CheckListWraningB = rowCount
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "CheckListWraning")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function
