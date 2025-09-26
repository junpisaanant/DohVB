VERSION 5.00
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmEMSM101 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   9495
   ClientLeft      =   690
   ClientTop       =   330
   ClientWidth     =   12120
   LinkTopic       =   "Form1"
   ScaleHeight     =   9495
   ScaleWidth      =   12120
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   7335
      Left            =   0
      TabIndex        =   19
      Top             =   60
      Width           =   11955
      Begin VB.Frame fraMain 
         BackColor       =   &H00E4EBFC&
         Height          =   6450
         Index           =   1
         Left            =   420
         TabIndex        =   21
         Top             =   1800
         Width           =   11100
         Begin VB.CommandButton cmdMenuM 
            Caption         =   "ข้อมูลอัตราเบี้ยประกันภัย"
            Height          =   495
            Index           =   16
            Left            =   5580
            TabIndex        =   62
            Top             =   3420
            Width           =   3735
         End
         Begin VB.CommandButton cmdMenuM 
            Caption         =   "ข้อมูลลักษณะงานเครื่องจักรกล"
            Height          =   495
            Index           =   15
            Left            =   1560
            TabIndex        =   29
            Top             =   4020
            Width           =   3735
         End
         Begin VB.CommandButton cmdMenuM 
            Caption         =   "ข้อมูลชุดเครื่องจักรกล"
            Height          =   495
            Index           =   5
            Left            =   1560
            TabIndex        =   28
            Top             =   3420
            Width           =   3735
         End
         Begin VB.CommandButton cmdMenuM 
            Caption         =   "ข้อมูลประเภทเงิน"
            Height          =   495
            Index           =   9
            Left            =   5580
            TabIndex        =   33
            Top             =   1020
            Width           =   3735
         End
         Begin VB.CommandButton cmdMenuM 
            Caption         =   "ข้อมูลวิธีการได้มา"
            Height          =   495
            Index           =   8
            Left            =   5580
            TabIndex        =   32
            Top             =   450
            Width           =   3735
         End
         Begin VB.CommandButton cmdMenuM 
            Caption         =   "ข้อมูลรหัสทะเบียน"
            Height          =   495
            Index           =   6
            Left            =   1560
            TabIndex        =   30
            Top             =   4620
            Width           =   3735
         End
         Begin VB.CommandButton cmdMenuM 
            Caption         =   "ข้อมูลรหัสเครื่องยนต์ต้นกำลัง"
            Height          =   495
            Index           =   4
            Left            =   1560
            TabIndex        =   27
            Top             =   2820
            Width           =   3735
         End
         Begin VB.CommandButton cmdMenuM 
            Caption         =   "ข้อมูลรหัสสมรรถนะ"
            Height          =   495
            Index           =   2
            Left            =   1560
            TabIndex        =   25
            Top             =   1620
            Width           =   3735
         End
         Begin VB.CommandButton cmdMenuM 
            Caption         =   "ข้อมูลยี่ห้อเครื่องจักรกล"
            Height          =   495
            Index           =   1
            Left            =   1560
            TabIndex        =   24
            Top             =   1020
            Width           =   3735
         End
         Begin VB.CommandButton cmdMenuM 
            Caption         =   "ข้อมูลรหัสเครื่องจักรกล"
            Height          =   495
            Index           =   0
            Left            =   1560
            TabIndex        =   23
            Top             =   450
            Width           =   3735
         End
         Begin VB.CommandButton cmdMenuM 
            Caption         =   "ข้อมูลรุ่นเครื่องจักรกล"
            Height          =   495
            Index           =   3
            Left            =   1560
            TabIndex        =   26
            Top             =   2220
            Width           =   3735
         End
         Begin VB.CommandButton cmdMenuM 
            Caption         =   "ข้อมูลสาเหตุการ Lock"
            Height          =   495
            Index           =   7
            Left            =   1560
            TabIndex        =   31
            Top             =   5220
            Width           =   3735
         End
         Begin VB.CommandButton cmdMenuM 
            Caption         =   "ข้อมูลทะเบียนบริษัทประกันภัย"
            Height          =   495
            Index           =   14
            Left            =   5580
            TabIndex        =   38
            Top             =   4620
            Width           =   3735
         End
         Begin VB.CommandButton cmdMenuM 
            Caption         =   "ข้อมูลประเภทรถ / ขนาด / ที่นั่ง"
            Height          =   495
            Index           =   13
            Left            =   5580
            TabIndex        =   37
            Top             =   4020
            Width           =   3735
         End
         Begin VB.CommandButton cmdMenuM 
            Caption         =   "ข้อมูลคณะกรรมการตรวจสอบพัสดุคงคลังประจำปี"
            Height          =   495
            Index           =   12
            Left            =   5580
            TabIndex        =   36
            Top             =   2820
            Width           =   3735
         End
         Begin VB.CommandButton cmdMenuM 
            Caption         =   "ข้อมูลทะเบียนรายชื่อเจ้าหน้าที่"
            Height          =   495
            Index           =   11
            Left            =   5580
            TabIndex        =   35
            Top             =   2220
            Width           =   3735
         End
         Begin VB.CommandButton cmdMenuM 
            Caption         =   "ข้อมูลตำแหน่ง"
            Height          =   495
            Index           =   10
            Left            =   5580
            TabIndex        =   34
            Top             =   1620
            Width           =   3735
         End
      End
      Begin VB.Frame fraMain 
         BackColor       =   &H00F9FEDE&
         Height          =   5265
         Index           =   3
         Left            =   -570
         TabIndex        =   44
         Top             =   120
         Visible         =   0   'False
         Width           =   8055
         Begin VB.CommandButton cmdMenuB 
            Caption         =   "ทะเบียนรับส่งงานประกันภัย"
            Height          =   495
            Index           =   10
            Left            =   5640
            TabIndex        =   60
            Top             =   1954
            Width           =   4215
         End
         Begin VB.CommandButton cmdMenuB 
            Caption         =   "การจัดซื้อกรมธรรม์ประกันภัย"
            Height          =   495
            Index           =   9
            Left            =   5640
            TabIndex        =   59
            Top             =   1337
            Width           =   4215
         End
         Begin VB.CommandButton cmdMenuB 
            Caption         =   "การบันทึกสัญญา / หนังสืออนุมัติรับบริจาค"
            Height          =   495
            Index           =   0
            Left            =   1170
            TabIndex        =   58
            Top             =   720
            Width           =   4215
         End
         Begin VB.CommandButton cmdMenuB 
            Caption         =   "การลงทะเบียนเครื่องจักรกล"
            Height          =   495
            Index           =   1
            Left            =   1170
            TabIndex        =   57
            Top             =   1337
            Width           =   4215
         End
         Begin VB.CommandButton cmdMenuB 
            Caption         =   "การโอนย้ายสังกัดเครื่องจักรกล"
            Height          =   495
            Index           =   3
            Left            =   1170
            TabIndex        =   56
            Top             =   2580
            Width           =   4215
         End
         Begin VB.CommandButton cmdMenuB 
            Caption         =   "การสืบค้นข้อมูล"
            Height          =   495
            Index           =   13
            Left            =   5640
            TabIndex        =   55
            Top             =   3805
            Width           =   4215
         End
         Begin VB.CommandButton cmdMenuB 
            Caption         =   "รายงาน"
            Height          =   495
            Index           =   14
            Left            =   5640
            TabIndex        =   54
            Top             =   4422
            Width           =   4215
         End
         Begin VB.CommandButton cmdMenuB 
            Caption         =   "การ Lock / ยกเลิก Lock เครื่องจักรกล"
            Height          =   495
            Index           =   4
            Left            =   1170
            TabIndex        =   53
            Top             =   3188
            Width           =   4215
         End
         Begin VB.CommandButton cmdMenuB 
            Caption         =   "โอนย้ายเครื่องจักรกลนอกเงินทุนฯเข้างานเงินทุนฯ"
            Height          =   495
            Index           =   12
            Left            =   5640
            TabIndex        =   52
            Top             =   3188
            Width           =   4215
         End
         Begin VB.CommandButton cmdMenuB 
            Caption         =   "การต่ออายุภาษีเครื่องจักรกล"
            Height          =   495
            Index           =   8
            Left            =   5640
            TabIndex        =   51
            Top             =   720
            Width           =   4215
         End
         Begin VB.CommandButton cmdMenuB 
            Caption         =   "การตรวจสอบครุภัณฑ์ประจำปี"
            Height          =   495
            Index           =   5
            Left            =   1170
            TabIndex        =   50
            Top             =   3805
            Width           =   4215
         End
         Begin VB.CommandButton cmdMenuB 
            Caption         =   "การตรวจสอบสภาพเครื่องจักรกลระหว่างปี"
            Height          =   495
            Index           =   6
            Left            =   1170
            TabIndex        =   49
            Top             =   4422
            Width           =   4215
         End
         Begin VB.CommandButton cmdMenuB 
            Caption         =   "แก้ไขสัญญา/หนังสืออนุมัติรับบริจาค(ปรับปรุงค่าเสื่อมราคา)"
            Height          =   495
            Index           =   2
            Left            =   1170
            TabIndex        =   48
            Top             =   1954
            Width           =   4215
         End
         Begin VB.CommandButton cmdMenuB 
            Caption         =   "สรุปค่าเสื่อมราคาประจำเดือน"
            Height          =   495
            Index           =   11
            Left            =   5640
            TabIndex        =   47
            Top             =   2571
            Width           =   4215
         End
         Begin VB.CommandButton cmdMenuB 
            Caption         =   "หมายเลขเครื่องยนต์สำรอง"
            Height          =   495
            Index           =   7
            Left            =   1170
            TabIndex        =   46
            Top             =   5040
            Width           =   4215
         End
         Begin VB.CommandButton cmdMenuB 
            BackColor       =   &H00C0E0FF&
            Caption         =   "แสดงรายการงานค้างดำเนินการ "
            Height          =   495
            Index           =   15
            Left            =   8640
            MaskColor       =   &H00C0E0FF&
            Style           =   1  'Graphical
            TabIndex        =   45
            Top             =   5610
            Width           =   2895
         End
      End
      Begin VB.CommandButton CmdChangePWD 
         Caption         =   "เปลี่ยนรหัสผ่าน"
         Height          =   495
         Left            =   60
         TabIndex        =   61
         Top             =   6540
         Width           =   1845
      End
      Begin VB.CommandButton cmdLogOut 
         Caption         =   "ออกจากระบบ"
         Height          =   495
         Left            =   1950
         TabIndex        =   16
         Top             =   6540
         Width           =   1815
      End
      Begin VB.CommandButton cmdExitProgram 
         Caption         =   "จบโปรแกรม"
         Height          =   495
         Left            =   9705
         TabIndex        =   17
         Top             =   6525
         Width           =   1815
      End
      Begin EMS_Control.SmartTab stbMainMenu 
         Height          =   450
         Left            =   120
         TabIndex        =   18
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
         BackColor       =   &H00F1E0CD&
         Height          =   6135
         Index           =   0
         Left            =   510
         TabIndex        =   20
         Top             =   270
         Width           =   10335
         Begin VB.CommandButton cmdMenuF 
            BackColor       =   &H00C0E0FF&
            Caption         =   "แสดงรายการงานค้างดำเนินการ "
            Height          =   495
            Index           =   15
            Left            =   8640
            MaskColor       =   &H00C0E0FF&
            Style           =   1  'Graphical
            TabIndex        =   15
            Top             =   5610
            Width           =   2895
         End
         Begin VB.CommandButton cmdMenuF 
            Caption         =   "สรุปค่าเสื่อมราคาประจำเดือน"
            Height          =   495
            Index           =   11
            Left            =   5640
            TabIndex        =   11
            Top             =   2571
            Width           =   4215
         End
         Begin VB.CommandButton cmdMenuF 
            Caption         =   "หมายเลขเครื่องยนต์สำรอง"
            Height          =   495
            Index           =   7
            Left            =   1170
            TabIndex        =   7
            Top             =   5040
            Width           =   4215
         End
         Begin VB.CommandButton cmdMenuF 
            Caption         =   "บันทึกข้อมูลความต้องการประจำปี"
            Height          =   495
            Index           =   12
            Left            =   5640
            TabIndex        =   12
            Top             =   3188
            Width           =   4215
         End
         Begin VB.CommandButton cmdMenuF 
            Caption         =   "แก้ไขสัญญา/หนังสืออนุมัติรับบริจาค(ปรับปรุงค่าเสื่อมราคา)"
            Height          =   495
            Index           =   2
            Left            =   1170
            TabIndex        =   2
            Top             =   1954
            Width           =   4215
         End
         Begin VB.CommandButton cmdMenuF 
            Caption         =   "การตรวจสอบสภาพเครื่องจักรกลระหว่างปี"
            Height          =   495
            Index           =   6
            Left            =   1170
            TabIndex        =   6
            Top             =   4422
            Width           =   4215
         End
         Begin VB.CommandButton cmdMenuF 
            Caption         =   "การตรวจสอบครุภัณฑ์ประจำปี"
            Height          =   495
            Index           =   5
            Left            =   1170
            TabIndex        =   5
            Top             =   3805
            Width           =   4215
         End
         Begin VB.CommandButton cmdMenuF 
            Caption         =   "การต่ออายุภาษีเครื่องจักรกล"
            Height          =   495
            Index           =   8
            Left            =   5640
            TabIndex        =   8
            Top             =   720
            Width           =   4215
         End
         Begin VB.CommandButton cmdMenuF 
            Caption         =   "ทะเบียนรับส่งงานประกันภัย"
            Height          =   495
            Index           =   10
            Left            =   5640
            TabIndex        =   10
            Top             =   1954
            Width           =   4215
         End
         Begin VB.CommandButton cmdMenuF 
            Caption         =   "การจัดซื้อกรมธรรม์ประกันภัย"
            Height          =   495
            Index           =   9
            Left            =   5640
            TabIndex        =   9
            Top             =   1337
            Width           =   4215
         End
         Begin VB.CommandButton cmdMenuF 
            Caption         =   "การ Lock / ยกเลิก Lock เครื่องจักรกล"
            Height          =   495
            Index           =   4
            Left            =   1170
            TabIndex        =   4
            Top             =   3188
            Width           =   4215
         End
         Begin VB.CommandButton cmdMenuF 
            Caption         =   "รายงาน"
            Height          =   495
            Index           =   14
            Left            =   5640
            TabIndex        =   14
            Top             =   4422
            Width           =   4215
         End
         Begin VB.CommandButton cmdMenuF 
            Caption         =   "การสืบค้นข้อมูล"
            Height          =   495
            Index           =   13
            Left            =   5640
            TabIndex        =   13
            Top             =   3805
            Width           =   4215
         End
         Begin VB.CommandButton cmdMenuF 
            Caption         =   "การโอนย้ายสังกัดเครื่องจักรกล"
            Height          =   495
            Index           =   3
            Left            =   1170
            TabIndex        =   3
            Top             =   2580
            Width           =   4215
         End
         Begin VB.CommandButton cmdMenuF 
            Caption         =   "การลงทะเบียนเครื่องจักรกล"
            Height          =   495
            Index           =   1
            Left            =   1170
            TabIndex        =   1
            Top             =   1337
            Width           =   4215
         End
         Begin VB.CommandButton cmdMenuF 
            Caption         =   "การบันทึกสัญญา / หนังสืออนุมัติรับบริจาค"
            Height          =   495
            Index           =   0
            Left            =   1170
            TabIndex        =   0
            Top             =   720
            Width           =   4215
         End
      End
      Begin VB.Frame fraMain 
         BackColor       =   &H00D1F1F0&
         Height          =   4605
         Index           =   2
         Left            =   360
         TabIndex        =   22
         Top             =   840
         Width           =   10185
         Begin VB.CommandButton cmdMenuC 
            Caption         =   "กำหนดช่วงเวลาการตรวจสอบครุภัณฑ์ประจำปี (นอกเงินทุนหมุนเวียน)"
            Height          =   645
            Index           =   2
            Left            =   3420
            TabIndex        =   41
            Top             =   2115
            Width           =   3615
         End
         Begin VB.CommandButton cmdMenuC 
            Caption         =   "กำหนดช่วงเวลาการตรวจสอบครุภัณฑ์ประจำปี (งานเงินทุนหมุนเวียน)"
            Height          =   645
            Index           =   1
            Left            =   3420
            TabIndex        =   40
            Top             =   1337
            Width           =   3615
         End
         Begin VB.CommandButton cmdMenuC 
            Caption         =   "การวางแผนจัดหาเครื่องจักรกล"
            Height          =   495
            Index           =   0
            Left            =   3420
            TabIndex        =   39
            Top             =   720
            Width           =   3615
         End
         Begin VB.CommandButton cmdMenuC 
            Caption         =   "รายงาน"
            Height          =   495
            Index           =   3
            Left            =   3420
            TabIndex        =   42
            Top             =   2910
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
         Left            =   3840
         TabIndex        =   43
         Top             =   6690
         Width           =   5805
      End
   End
End
Attribute VB_Name = "frmEMSM101"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSM101"
Private Const SCREEN_ID = "EMSM101"
Private Const TITLE_NAME = "เมนูหลัก"
Private Const MENU_NAME_0 = "งานเงินทุนหมุนเวียน"
Private Const MENU_NAME_1 = "นอกเงินทุนหมุนเวียน"
Private Const MENU_NAME_2 = "ข้อมูลหลัก"
Private Const MENU_NAME_3 = "ส่วนกลาง"

Private Const CONST_TAB0 = "EMSM101-F"
Private Const CONST_TAB1 = "EMSM101-B"
Private Const CONST_TAB2 = "EMSM101-M"
Private Const CONST_TAB3 = "EMSM101-C"

Private mBUDGET_EQUIP_TYPE As String

Private mListWarned As Boolean

Private Sub CmdChangePWD_Click()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   Screen.MousePointer = vbDefault
   frmChangePassword.TempUser = ""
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

Private Sub cmdEnd_Click()
   On Error GoTo ErrHandle

   Me.Hide
   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEnd_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdEnd_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdExit_Click()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Me.Hide
   Unload Me
   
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

   If Not MsgBox_UnloadProgram Then GoTo BEFORE_EXIT
   Call DisConnect(gSaSc)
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

Private Sub cmdMenuB_Click(Index As Integer)
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Select Case Index
      Case 0  ' การบันทึกสัญญา/หนังสืออนุมัติรับบริจาค
         Call Openform_Child(frmEMSS101, frmMain.hwnd, True)
      Case 1   'การลงทะเบียนเครื่องจักรกล
         Call Openform_Child(frmEMSS102, frmMain.hwnd, True)
      Case 2   'แก้ไขสัญญา/หนังสืออนุมัติรับบริจาค(ปรับปรุงค่าเสื่อมราคา)
         Call Openform_Child(frmEMSS156, frmMain.hwnd, True)
      Case 3  'การโอนย้ายสังกัดเครื่องจักรกล
         Call Openform_Child(frmEMSS103, frmMain.hwnd, True)
      Case 4  'การ Lock / ยกเลิก Lock เครื่องจักรกล
         Call Openform_Child(frmEMSS104, frmMain.hwnd, True)
      Case 5   'การตรวจสอบครุภัณฑ์
         Call Openform_Child(frmEMSS106, frmMain.hwnd, True)
      Case 6
         Call Openform_Child(frmEMSS149, frmMain.hwnd, True)
      Case 7 '
         Call Openform_Child(frmEMSS196, frmMain.hwnd, True)
      Case 8  'การต่ออายุภาษีเครื่องจักรกล
         Call Openform_Child(frmEMSS155, frmMain.hwnd, True)
      Case 9  'การจัดซื้อกรมธรรม์ประกันภัย
         Call Openform_Child(frmEMSS168, frmMain.hwnd, True)
      Case 10  'ทะเบียนรับ - ส่งงานประกันภัย
         Call Openform_Child(frmEMSS171, frmMain.hwnd, True)
      Case 11  'การคำนวณค่าเสื่อม
         Call Openform_Child(frmEMSS105, frmMain.hwnd, True)
      Case 12 '
         Call Openform_Child(frmEMSS107, frmMain.hwnd, True)
      Case 13  'การสืบค้นข้อมูล
         Call Openform_Child(frmEMSM102, frmMain.hwnd, True)
      Case 14  'รายงาน
         Call Openform_Child(frmEMSS126, frmMain.hwnd, True)
      Case 15 'งานค้าง
         Dim frm180B As frmEMSS180
         Set frm180B = New frmEMSS180
         frm180B.FrmMainMenu = True
         Call Openform_Child(frm180B, frmMain.hwnd, True)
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

Private Sub cmdMenuC_Click(Index As Integer)
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Select Case Index
      Case 0
         Call Openform_Child(frmEMSM104, frmMain.hwnd, True)
      Case 1
         frmEMSS146.LET_BUDGET_EQUIP_TYPE = gBudgetEquipType.NonGov_Code
         Call Openform_Child(frmEMSS146, frmMain.hwnd, True)
      Case 2
         frmEMSS146.LET_BUDGET_EQUIP_TYPE = gBudgetEquipType.Gov_Code
         Call Openform_Child(frmEMSS146, frmMain.hwnd, True)
      Case 3
         Call Openform_Child(frmEMSS126, frmMain.hwnd, True)
   End Select

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMenuC_Click")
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
      Case 0  ' การบันทึกสัญญา/หนังสืออนุมัติรับบริจาค
         Call Openform_Child(frmEMSS101, frmMain.hwnd, True)
      Case 1   'การลงทะเบียนเครื่องจักรกล
         Call Openform_Child(frmEMSS102, frmMain.hwnd, True)
      Case 2   'แก้ไขสัญญา/หนังสืออนุมัติรับบริจาค(ปรับปรุงค่าเสื่อมราคา)
         Call Openform_Child(frmEMSS156, frmMain.hwnd, True)
      Case 3  'การโอนย้ายสังกัดเครื่องจักรกล
         Call Openform_Child(frmEMSS103, frmMain.hwnd, True)
      Case 4  'การ Lock / ยกเลิก Lock เครื่องจักรกล
         Call Openform_Child(frmEMSS104, frmMain.hwnd, True)
      Case 5   'การตรวจสอบครุภัณฑ์
         Call Openform_Child(frmEMSS106, frmMain.hwnd, True)
      Case 6
         Call Openform_Child(frmEMSS149, frmMain.hwnd, True)
      Case 7 '
         Call Openform_Child(frmEMSS196, frmMain.hwnd, True)
      Case 8  'การต่ออายุภาษีเครื่องจักรกล
         Call Openform_Child(frmEMSS155, frmMain.hwnd, True)
      Case 9  'การจัดซื้อกรมธรรม์ประกันภัย
         Call Openform_Child(frmEMSS168, frmMain.hwnd, True)
      Case 10  'ทะเบียนรับ - ส่งงานประกันภัย
         Call Openform_Child(frmEMSS171, frmMain.hwnd, True)
      Case 11  'การคำนวณค่าเสื่อม
         Call Openform_Child(frmEMSS105, frmMain.hwnd, True)
      Case 12 'บันทึกข้อมูลความต้องการประจำปี
         Call Openform_Child(frmEMSS177, frmMain.hwnd, True)
      Case 13  'การสืบค้นข้อมูล
         Call Openform_Child(frmEMSM102, frmMain.hwnd, True)
      Case 14  'รายงาน
         Call Openform_Child(frmEMSS126, frmMain.hwnd, True)
      Case 15 'งานค้าง
         Dim frm180F As frmEMSS180
         Set frm180F = New frmEMSS180
         frm180F.FrmMainMenu = True
         Call Openform_Child(frm180F, frmMain.hwnd, True)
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

Private Sub cmdMenuM_Click(Index As Integer)
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Select Case Index
      Case 0  'ข้อมูลรหัสเครื่องจักรกล
         Call Openform_Child(frmEMSS110, frmMain.hwnd, True)
      Case 1   'ข้อมูลยี่ห้อเครื่องจักรกล
         Call Openform_Child(frmEMSS111, frmMain.hwnd, True)
      Case 2   'ข้อมูลรหัสสมรรถนะ
         Call Openform_Child(frmEMSS112, frmMain.hwnd, True)
      Case 3  'ข้อมูลรุ่นเครื่องจักรกล
         Call Openform_Child(frmEMSS119, frmMain.hwnd, True)
      Case 4  'ข้อมูลรหัสเครื่องยนต์ต้นกำลัง
         Call Openform_Child(frmEMSS113, frmMain.hwnd, True)
      Case 5   'ข้อมูลชุดเครื่องจักรกล
         Call Openform_Child(frmEMSS191, frmMain.hwnd, True)
      Case 6 'ข้อมูลรหัสทะเบียน
         Call Openform_Child(frmEMSS114, frmMain.hwnd, True)
      Case 7 'ข้อมูลสาเหตุการ Lock
         Call Openform_Child(frmEMSS179, frmMain.hwnd, True)
      Case 8  'ข้อมูลวิธีการได้มา
         Call Openform_Child(frmEMSS115, frmMain.hwnd, True)
      Case 9  'ข้อมูลประเภทเงิน
         Call Openform_Child(frmEMSS116, frmMain.hwnd, True)
      Case 10  'ข้อมูลตำแหน่ง
         Call Openform_Child(frmEMSS141, frmMain.hwnd, True)
      Case 11  'ข้อมูลทะเบียนรายชื่อเจ้าหน้าที่
         Call Openform_Child(frmEMSS142, frmMain.hwnd, True)
      Case 12 'ข้อมูลคณะกรรมการตรวจสอบพัสดุคงคลังประจำปี
         Call Openform_Child(frmEMSS144, frmMain.hwnd, True)
      Case 13  'ข้อมูลประเภทรถ / ขนาด / ที่นั่ง
         Call Openform_Child(frmEMSS151, frmMain.hwnd, True)
      Case 14  'ข้อมูลทะเบียนบริษัทประกันภัย
         Call Openform_Child(frmEMSS163, frmMain.hwnd, True)
      Case 15  'ข้อมูลทะเบียนบริษัทประกันภัย
         Call Openform_Child(frmEMSS192, frmMain.hwnd, True)
      Case 16  'ข้อมูลอัตราเบี้ยประกันภัย
         Call Openform_Child(frmEMSS136, frmMain.hwnd, True)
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

Private Sub cmdClose_Click()
   On Error GoTo ErrHandle

   End
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdClose_Click", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Activate()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID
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

Private Sub Set_TabMenu()
   On Error GoTo ErrHandle

   With stbMainMenu
      Call .AddMenu(MENU_NAME_0)
      Call .AddMenu(MENU_NAME_1)
      Call .AddMenu(MENU_NAME_2)
      Call .AddMenu(MENU_NAME_3)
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
   
   '//**'งานเงินทุนหมุนเวียน
   '   fraMain(0).BackColor = &HF1E0CD
   stbMainMenu.Left = 60
   fraMain(0).Top = 350
   fraMain(0).Left = 60
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTab")
   Err.Raise gErrhandler.LastErrNo, "SetTab", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Load()
   On Error GoTo ErrHandle

   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim i As Long

   cmdMenuF(0).tag = "EMSS101-" & gBudgetEquipType.NonGov_Code
   cmdMenuF(1).tag = "EMSS102-" & gBudgetEquipType.NonGov_Code
   cmdMenuF(2).tag = "EMSS156-" & gBudgetEquipType.NonGov_Code
   cmdMenuF(3).tag = "EMSS103-" & gBudgetEquipType.NonGov_Code
   cmdMenuF(4).tag = "EMSS104-" & gBudgetEquipType.NonGov_Code
   cmdMenuF(5).tag = "EMSS106-" & gBudgetEquipType.NonGov_Code
   cmdMenuF(6).tag = "EMSS149-" & gBudgetEquipType.NonGov_Code
   cmdMenuF(7).tag = "EMSS196-" & gBudgetEquipType.NonGov_Code
   cmdMenuF(8).tag = "EMSS155-" & gBudgetEquipType.NonGov_Code
   cmdMenuF(9).tag = "EMSS168-" & gBudgetEquipType.NonGov_Code
   cmdMenuF(10).tag = "EMSS171-" & gBudgetEquipType.NonGov_Code
   cmdMenuF(11).tag = "EMSS105-" & gBudgetEquipType.NonGov_Code
   cmdMenuF(12).tag = "EMSS177-" & gBudgetEquipType.NonGov_Code
   cmdMenuF(13).tag = "EMSM102-" & gBudgetEquipType.NonGov_Code
   cmdMenuF(14).tag = "EMSS126-" & gBudgetEquipType.NonGov_Code
   'cmdMenuF(5).tag = "EMSS106-" & gBudgetEquipType.NonGov_Code
   Call SetTagPermission(Me, CONST_TAB0, True)

   cmdMenuB(0).tag = "EMSS101-" & gBudgetEquipType.Gov_Code
   cmdMenuB(1).tag = "EMSS102-" & gBudgetEquipType.Gov_Code
   cmdMenuB(2).tag = "EMSS156-" & gBudgetEquipType.Gov_Code
   cmdMenuB(3).tag = "EMSS103-" & gBudgetEquipType.Gov_Code
   cmdMenuB(4).tag = "EMSS104-" & gBudgetEquipType.Gov_Code
   cmdMenuB(5).tag = "EMSS106-" & gBudgetEquipType.Gov_Code
   cmdMenuB(6).tag = "EMSS149-" & gBudgetEquipType.Gov_Code
   cmdMenuB(7).tag = "EMSS196-" & gBudgetEquipType.Gov_Code
   cmdMenuB(8).tag = "EMSS155-" & gBudgetEquipType.Gov_Code
   cmdMenuB(9).tag = "EMSS168-" & gBudgetEquipType.Gov_Code
   cmdMenuB(10).tag = "EMSS171-" & gBudgetEquipType.Gov_Code
   cmdMenuB(11).tag = "EMSS105-" & gBudgetEquipType.Gov_Code
   cmdMenuB(12).tag = "EMSS107-" & gBudgetEquipType.Gov_Code
   cmdMenuB(13).tag = "EMSM102-" & gBudgetEquipType.Gov_Code
   cmdMenuB(14).tag = "EMSS126-" & gBudgetEquipType.Gov_Code
   Call SetTagPermission(Me, CONST_TAB1, True)

   cmdMenuM(0).tag = "EMSS110"
   cmdMenuM(1).tag = "EMSS111"
   cmdMenuM(2).tag = "EMSS112"
   cmdMenuM(3).tag = "EMSS119"
   cmdMenuM(4).tag = "EMSS113"
   cmdMenuM(5).tag = "EMSS191"
   cmdMenuM(6).tag = "EMSS114"
   cmdMenuM(7).tag = "EMSS179"
   cmdMenuM(8).tag = "EMSS115"
   cmdMenuM(9).tag = "EMSS116"
   cmdMenuM(10).tag = "EMSS141"
   cmdMenuM(11).tag = "EMSS142"
   cmdMenuM(12).tag = "EMSS144"
   cmdMenuM(16).tag = "EMSS136"
   cmdMenuM(13).tag = "EMSS151"
   cmdMenuM(14).tag = "EMSS163"
   cmdMenuM(15).tag = "EMSS192"
   Call SetTagPermission(Me, CONST_TAB2, True)
   
   cmdMenuC(0).tag = "EMSM104"
   cmdMenuC(1).tag = "EMSS146-F"
   cmdMenuC(2).tag = "EMSS146-B"
   cmdMenuC(3).tag = "EMSS126-C"
   Call SetTagPermission(Me, CONST_TAB3, True)
   
   Call InitForm_Style(Me, True, True)
   Call Set_TabMenu
   stbMainMenu.ShowMenu
   Call mLock.UnlockUI
   stbMainMenu.Selected(0) = True
   
   For i = 0 To fraMain.count - 1
      fraMain(i).BackColor = COLOR_TAB_PANEL
      fraMain(i).Left = 60
      fraMain(i).Top = 350
      fraMain(i).Width = 11600
      fraMain(i).Height = 6150
   Next i
   
   stbMainMenu.ZOrder (1)
   Frame1.ZOrder (0)
   lblExpire.Caption = glblExpire
   
   mListWarned = False
   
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
   Set frmEMSM101 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub stbMainMenu_Click(Index As Integer)
   On Error GoTo ErrHandle

   Dim iX As Integer
    
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   '// ไม่แสดง
   For iX = 0 To 3
      fraMain(iX).Visible = False
   Next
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
         fraMain(3).Visible = True
         Call ChangeBudgetEquipType(gCurrBudgetEquipType)
         
         If Not mListWarned Then
            If ListWarningB() > 0 Then
               If MsgBox("มีงานค้าง ต้องการดำเนินการต่อหรือไม่", vbYesNo, _
                  "แจ้งเตือนงานค้างดำเนินการ") = vbYes Then
                  frmEMSS180.FrmMainMenu = True
                  Call Openform_Child(frmEMSS180, , True)
               End If
            End If
            mListWarned = True
         End If
         
      Case 2
         gCurrBudgetEquipType = ""
         gCurrBudgetEquipDesc = ""
         gCurrBudgetType = ""
         gCurrBudgetDesc = ""
         frmMain.lblScreenName.Caption = "เมนู" & MENU_NAME_2
         frmMain.lblBudEquipType.Caption = ""
         gSelectBudget = ""
         fraMain(1).Visible = True
         Call ChangeBudgetEquipType("M")
      
      Case 3
         gCurrBudgetEquipType = ""
         gCurrBudgetEquipDesc = ""
         gCurrBudgetType = ""
         gCurrBudgetDesc = ""
         frmMain.lblScreenName.Caption = "เมนู" & MENU_NAME_3
         frmMain.lblBudEquipType.Caption = ""
         gSelectBudget = ""
         fraMain(2).Visible = True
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

Private Function ListWarningB() As Long
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim lngRowCount As Long
   Dim sData As String
   Dim rc As Long
   
   'ข้อมูลสำหรับเก็บลง pipe
   Dim out_rc As String
  
   'ตัวเลขบอกลำดับข้อมูลบน pipe
   Dim lng_rc As Long
   Dim blnEOF As Boolean

   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_EQUIP_TYPE", "B") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTION", "2") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "E1_LstWarning", lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_List(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   lngRowCount = val(SASDGetValue(gSaSc, lngSout, row_count))
   
   ListWarningB = lngRowCount

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "CheckEquip")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function
