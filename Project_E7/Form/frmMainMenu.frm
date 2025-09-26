VERSION 5.00
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmMainMenu 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7200
   ClientLeft      =   0
   ClientTop       =   1575
   ClientWidth     =   11880
   LinkTopic       =   "Form3"
   LockControls    =   -1  'True
   ScaleHeight     =   7200
   ScaleWidth      =   11880
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   7035
      Left            =   90
      TabIndex        =   20
      Top             =   0
      Width           =   11655
      Begin VB.Frame Frame2 
         BackColor       =   &H00FDEDE8&
         Height          =   5430
         Left            =   555
         TabIndex        =   21
         Top             =   840
         Width           =   10785
         Begin VB.CommandButton cmdAlertTransfer 
            BackColor       =   &H00C0E0FF&
            Caption         =   "แสดงรายการเอกสารรอรับโอน/รับคืน/รอจำหน่าย"
            Height          =   495
            Index           =   0
            Left            =   6960
            MaskColor       =   &H00C0E0FF&
            Style           =   1  'Graphical
            TabIndex        =   52
            Top             =   4800
            Width           =   3615
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "การรับคืนน้ำมัน"
            Height          =   615
            Index           =   36
            Left            =   3600
            TabIndex        =   45
            Top             =   1800
            Width           =   3195
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "การรับ Component เพื่อซ่อม"
            Height          =   615
            Index           =   33
            Left            =   3600
            TabIndex        =   26
            Top             =   4680
            Width           =   3195
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "การรับ Component เข้าคลังพัสดุ"
            Height          =   615
            Index           =   32
            Left            =   3600
            TabIndex        =   25
            Top             =   3960
            Width           =   3195
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "การรับคืนซากอะไหล่"
            Height          =   615
            Index           =   31
            Left            =   3600
            TabIndex        =   24
            Top             =   3240
            Width           =   3195
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "ใบสั่งจ่ายน้ำมัน พ.1-03 (จากคลังพัสดุ)"
            Height          =   615
            Index           =   28
            Left            =   240
            TabIndex        =   3
            Top             =   2520
            Width           =   3195
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "การจำหน่ายอะไหล่"
            Height          =   615
            Index           =   25
            Left            =   3600
            TabIndex        =   12
            Top             =   360
            Width           =   3195
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "บันทึกใบเบิกพัสดุ (เข้าคลังพัสดุ)"
            Height          =   615
            Index           =   24
            Left            =   6960
            TabIndex        =   10
            Top             =   2520
            Width           =   3195
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "สืบค้น"
            Height          =   615
            Index           =   10
            Left            =   6960
            TabIndex        =   13
            Top             =   3240
            Width           =   3195
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "รายงาน"
            Height          =   615
            Index           =   11
            Left            =   6960
            TabIndex        =   14
            Top             =   3960
            Width           =   3195
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "กำหนดยอดคงเหลือขั้นต่ำ"
            Height          =   615
            Index           =   6
            Left            =   6960
            TabIndex        =   11
            Top             =   1800
            Width           =   3195
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "การจ่ายอะไหล่"
            Height          =   615
            Index           =   2
            Left            =   240
            TabIndex        =   2
            Top             =   1080
            Width           =   3195
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "การตรวจรับอะไหล่ จากการโอน"
            Height          =   615
            Index           =   1
            Left            =   240
            TabIndex        =   1
            Top             =   1800
            Width           =   3195
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "การรับคืนอะไหล่"
            Height          =   615
            Index           =   3
            Left            =   3600
            TabIndex        =   4
            Top             =   2520
            Width           =   3195
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "การโอนย้ายอะไหล่ จากคลัง"
            Height          =   615
            Index           =   4
            Left            =   240
            TabIndex        =   5
            Top             =   3240
            Width           =   3195
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "การสรุปวัสดุประจำงวด"
            Height          =   615
            Index           =   7
            Left            =   6960
            TabIndex        =   7
            Top             =   360
            Width           =   3195
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "ตรวจสอบพัสดุคงคลังประจำปี"
            Height          =   615
            Index           =   8
            Left            =   6960
            TabIndex        =   8
            Top             =   1080
            Width           =   3195
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "การตรวจรับอะไหล่ จากการจัดซื้อ / จัดจ้าง"
            Height          =   615
            Index           =   0
            Left            =   240
            TabIndex        =   0
            Top             =   360
            Width           =   3195
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "                  การโอนย้ายอะไหล่                        จากการซื้อข้ามศูนย์เครื่องจักรกล"
            Height          =   615
            Index           =   5
            Left            =   240
            TabIndex        =   6
            Top             =   3960
            Width           =   3195
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "การปรับยอดคงเหลือ"
            Height          =   615
            Index           =   9
            Left            =   3600
            TabIndex        =   9
            Top             =   1080
            Width           =   3195
         End
      End
      Begin EMS_Control.SmartTab smtMainMenu 
         Height          =   375
         Left            =   615
         TabIndex        =   23
         Top             =   480
         Width           =   1725
         _ExtentX        =   3043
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
      Begin VB.CommandButton cmdExit 
         Caption         =   "จบโปรแกรม"
         Height          =   435
         Left            =   9930
         TabIndex        =   49
         Top             =   6420
         Width           =   1575
      End
      Begin VB.CommandButton CmdChangePWD 
         Caption         =   "เปลี่ยนรหัสผ่าน"
         Height          =   435
         Left            =   210
         TabIndex        =   48
         Top             =   6420
         Width           =   1575
      End
      Begin VB.CommandButton cmdLogOut 
         Caption         =   "ออกจากระบบ"
         Height          =   435
         Left            =   1920
         TabIndex        =   47
         Top             =   6420
         Width           =   1575
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FDEDE8&
         Height          =   5430
         Left            =   555
         TabIndex        =   22
         Top             =   840
         Width           =   10785
         Begin VB.CommandButton cmdAlertTransfer 
            BackColor       =   &H00C0E0FF&
            Caption         =   "แสดงรายการเอกสารรอรับโอน/รับคืน/รอจำหน่าย"
            Height          =   495
            Index           =   1
            Left            =   6960
            MaskColor       =   &H00C0E0FF&
            Style           =   1  'Graphical
            TabIndex        =   51
            Top             =   4860
            Width           =   3615
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "การรับคืนน้ำมัน"
            Height          =   615
            Index           =   37
            Left            =   3600
            TabIndex        =   46
            Top             =   1800
            Width           =   3195
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "                  การโอนย้ายอะไหล่                        จากการซื้อข้ามศูนย์เครื่องจักรกล"
            Height          =   615
            Index           =   35
            Left            =   240
            TabIndex        =   44
            Top             =   3960
            Width           =   3195
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "การตรวจรับอะไหล่ จากการจัดซื้อ / จัดจ้าง"
            Height          =   615
            Index           =   34
            Left            =   240
            TabIndex        =   43
            Top             =   360
            Width           =   3195
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "การปรับยอดคงเหลือ"
            Height          =   615
            Index           =   30
            Left            =   3600
            TabIndex        =   42
            Top             =   1080
            Width           =   3195
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "ตรวจสอบพัสดุคงคลังประจำปี"
            Height          =   615
            Index           =   29
            Left            =   6960
            TabIndex        =   41
            Top             =   1080
            Width           =   3195
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "การสรุปวัสดุประจำงวด"
            Height          =   615
            Index           =   27
            Left            =   6960
            TabIndex        =   40
            Top             =   360
            Width           =   3195
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "การโอนย้ายอะไหล่ จากคลัง"
            Height          =   615
            Index           =   26
            Left            =   240
            TabIndex        =   39
            Top             =   3240
            Width           =   3195
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "การรับคืนอะไหล่"
            Height          =   615
            Index           =   23
            Left            =   3600
            TabIndex        =   38
            Top             =   2520
            Width           =   3195
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "การตรวจรับอะไหล่ จากการโอน"
            Height          =   615
            Index           =   22
            Left            =   240
            TabIndex        =   37
            Top             =   1800
            Width           =   3195
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "การจ่ายอะไหล่"
            Height          =   615
            Index           =   21
            Left            =   240
            TabIndex        =   36
            Top             =   1080
            Width           =   3195
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "กำหนดยอดคงเหลือขั้นต่ำ"
            Height          =   615
            Index           =   20
            Left            =   6960
            TabIndex        =   35
            Top             =   1800
            Width           =   3195
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "รายงาน"
            Height          =   615
            Index           =   19
            Left            =   6960
            TabIndex        =   34
            Top             =   3960
            Width           =   3195
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "สืบค้น"
            Height          =   615
            Index           =   18
            Left            =   6960
            TabIndex        =   33
            Top             =   3240
            Width           =   3195
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "บันทึกเบิกอะไหล่ (เข้าคลังพัสดุ)"
            Height          =   615
            Index           =   17
            Left            =   6960
            TabIndex        =   32
            Top             =   2520
            Width           =   3195
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "การจำหน่ายอะไหล่"
            Height          =   615
            Index           =   16
            Left            =   3600
            TabIndex        =   31
            Top             =   360
            Width           =   3195
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "ใบสั่งจ่ายน้ำมัน พ.1-03 (จากคลังพัสดุ)"
            Height          =   615
            Index           =   15
            Left            =   240
            TabIndex        =   30
            Top             =   2520
            Width           =   3195
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "การรับคืนซากอะไหล่"
            Height          =   615
            Index           =   14
            Left            =   3600
            TabIndex        =   29
            Top             =   3240
            Width           =   3195
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "การรับ Component เข้าคลังพัสดุ"
            Height          =   615
            Index           =   13
            Left            =   3600
            TabIndex        =   28
            Top             =   3960
            Width           =   3195
         End
         Begin VB.CommandButton cmdMenu 
            Caption         =   "การรับ Component เพื่อซ่อม"
            Height          =   615
            Index           =   12
            Left            =   3600
            TabIndex        =   27
            Top             =   4680
            Width           =   3195
         End
      End
      Begin VB.Label lblExpire 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H000000FF&
         Height          =   285
         Left            =   3600
         TabIndex        =   50
         Top             =   6540
         Width           =   6285
      End
   End
   Begin VB.PictureBox picstatus 
      Appearance      =   0  'Flat
      BackColor       =   &H00D37F53&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   405
      Left            =   0
      ScaleHeight     =   405
      ScaleWidth      =   12015
      TabIndex        =   15
      Top             =   8280
      Width           =   12015
      Begin VB.PictureBox txtStaUser 
         BackColor       =   &H000000FF&
         Height          =   1000
         Left            =   0
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   19
         Top             =   0
         Width           =   1000
      End
      Begin VB.PictureBox txtDateTime 
         BackColor       =   &H000000FF&
         Height          =   1000
         Left            =   0
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   18
         Top             =   0
         Width           =   1000
      End
      Begin VB.PictureBox txtStaScreenNo 
         BackColor       =   &H000000FF&
         Height          =   1000
         Left            =   0
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   17
         Top             =   0
         Width           =   1000
      End
      Begin VB.PictureBox txtStaVersion 
         BackColor       =   &H000000FF&
         Height          =   1000
         Left            =   0
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   16
         Top             =   0
         Width           =   1000
      End
   End
   Begin VB.Image ImgBorderRight 
      Height          =   8250
      Left            =   11940
      Top             =   360
      Width           =   75
   End
End
Attribute VB_Name = "frmMainMenu"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public mLogin As Boolean
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmMainMenu"
Private Const FORM_TITLE = "เมนูหลัก"
Private Const SCREEN_ID = "EMSM701"

Private Const MENU_NAME_0 = "งานเงินทุนหมุนเวียน"
Private Const MENU_NAME_1 = "นอกเงินทุนหมุนเวียน"

Private Const CONST_TAB0 = "EMSM701-F"
Private Const CONST_TAB1 = "EMSM701-B"

Private mScreenNo As String

Private bAlert As Boolean

Private Sub cmdAlertTransfer_Click(index As Integer)
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   frmEMSS753.FlagFromLogin = False
   
   Call Openform_Child(frmEMSS753)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAlertTransfer_Click")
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
   
   If Not MsgBox_UnloadProgram Then
      GoTo BEFORE_EXIT
   End If
   
   Call DisConnect(gSASc)
   Unload frmMain
   Unload Me
   Call TerminateMain
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdLogin_Click()
   
   Me.Hide
   Unload Me
   
End Sub

Public Function Login() As Boolean
   
   Login = True
   
End Function

Private Sub cmdLogout_Click()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not modUtil.logOut Then GoTo BEFORE_EXIT
       
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdLogOut_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdMenu_Click(index As Integer)
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Select Case index
      Case 0 'ตรวจรับอะไหล่จากการซื้อ
         Call Openform_Child(frmEMSS701, frmMain.hWnd, True)
      Case 1 'ตรวจรับอะไหล่จากการโอน
         Call Openform_Child(frmEMSS709, frmMain.hWnd, True)
      Case 2 'การจ่ายอะไหล่
         Call Openform_Child(frmEMSS702, frmMain.hWnd, True)
      Case 3 'การรับคืนอะไหล่
         Call Openform_Child(frmEMSS703, frmMain.hWnd, True)
      Case 4 'การโอนย้ายอะไหล่จากคลัง
         Call Openform_Child(frmEMSS704, frmMain.hWnd, True)
      Case 5 'การโอนย้ายอะไหล่จากการซื้ออะไหล่ข้ามหน่วยงาน
         Call Openform_Child(frmEMSS716, frmMain.hWnd, True)
      Case 6 'กำหนดยอดคงเหลือขั้นต่ำ
         Call Openform_Child(frmEMSS705, frmMain.hWnd, True)
      Case 7 'การสรุปวัสดุประจำงวด
         Call Openform_Child(frmEMSS706, frmMain.hWnd, True)
      Case 8 'ตรวจสอบพัสดุคงคลังประจำปี
         Call Openform_Child(frmEMSS707, frmMain.hWnd, True)
      Case 9 'การปรับยอดคงเหลือ
         Call Openform_Child(frmEMSS708, frmMain.hWnd, True)
      Case 10 'สืบค้น
         Call Openform_Child(frmEMSM702, frmMain.hWnd, True)
      Case 11 'รายงาน
         Call Openform_Child(frmEMSS714, frmMain.hWnd, True)
      Case 12 'การรับ Component เพื่อซ่อม
         Call Openform_Child(frmEMSS746, frmMain.hWnd, True)
      Case 13 'การรับ Component เข้าคลังพัสดุ
         Call Openform_Child(frmEMSS744, frmMain.hWnd, True)
      Case 14 'การรับคืนซากอะไหล่
         Call Openform_Child(frmEMSS742, frmMain.hWnd, True)
      Case 15 'การสั่งจ่ายน้ำมัน
         Call Openform_Child(frmEMSS733, frmMain.hWnd, True)
      Case 16 'การจำหน่ายอะไหล่
         Call Openform_Child(frmEMSS729, frmMain.hWnd, True)
      Case 17 'การเบิกอะไหล่เข้าคลัง
         Call Openform_Child(frmEMSS731, frmMain.hWnd, True)
      Case 18 'สืบค้น
         Call Openform_Child(frmEMSM702, frmMain.hWnd, True)
      Case 19 'รายงาน
         Call Openform_Child(frmEMSS714, frmMain.hWnd, True)
      Case 20 'กำหนดยอดคงเหลือขั้นต่ำ
         Call Openform_Child(frmEMSS705, frmMain.hWnd, True)
      Case 21 'การจ่ายอะไหล่
         Call Openform_Child(frmEMSS702, frmMain.hWnd, True)
      Case 22 'ตรวจรับอะไหล่จากการโอน
         Call Openform_Child(frmEMSS709, frmMain.hWnd, True)
      Case 23 'การรับคืนอะไหล่
         Call Openform_Child(frmEMSS703, frmMain.hWnd, True)
      Case 24 'การเบิกอะไหล่เข้าคลัง
         Call Openform_Child(frmEMSS731, frmMain.hWnd, True)
      Case 25 'การจำหน่ายอะไหล่
         Call Openform_Child(frmEMSS729, frmMain.hWnd, True)
      Case 26 'การโอนย้ายอะไหล่จากคลัง
         Call Openform_Child(frmEMSS704, frmMain.hWnd, True)
      Case 27 'การสรุปวัสดุประจำงวด
         Call Openform_Child(frmEMSS706, frmMain.hWnd, True)
      Case 28 'การสั่งจ่ายน้ำมัน
         Call Openform_Child(frmEMSS733, frmMain.hWnd, True)
      Case 29 'ตรวจสอบพัสดุคงคลังประจำปี
         Call Openform_Child(frmEMSS707, frmMain.hWnd, True)
      Case 30 'การปรับยอดคงเหลือ
         Call Openform_Child(frmEMSS708, frmMain.hWnd, True)
      Case 31 'การรับคืนซากอะไหล่
         Call Openform_Child(frmEMSS742, frmMain.hWnd, True)
      Case 32 'การรับ Component เข้าคลังพัสดุ
         Call Openform_Child(frmEMSS744, frmMain.hWnd, True)
      Case 33 'การรับ Component เพื่อซ่อม
         Call Openform_Child(frmEMSS746, frmMain.hWnd, True)
      Case 34 'ตรวจรับอะไหล่จากการซื้อ
         Call Openform_Child(frmEMSS701, frmMain.hWnd, True)
      Case 35 'การโอนย้ายอะไหล่จากการซื้ออะไหล่ข้ามหน่วยงาน
         Call Openform_Child(frmEMSS716, frmMain.hWnd, True)
      Case 36 'การรับคืนน้ำมัน
         Call Openform_Child(frmEMSS749, frmMain.hWnd, True)
      Case 37 'การรับคืนน้ำมัน
         Call Openform_Child(frmEMSS749, frmMain.hWnd, True)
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

Private Sub Form_Activate()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   frmMain.cStatusBar1.FormNo = mScreenNo
   frmMain.lblScreenName.Caption = FORM_TITLE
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
   
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   SystemCode = CONST_SYSTEM_CODE_E7
   gFlagForJob = "S"
   
   cmdMenu(0).tag = "EMSS701-" & gBudgetEquipType.NonGov_Code 'F
   cmdMenu(2).tag = "EMSS702-" & gBudgetEquipType.NonGov_Code
   cmdMenu(1).tag = "EMSS709-" & gBudgetEquipType.NonGov_Code
   cmdMenu(28).tag = "EMSS733-" & gBudgetEquipType.NonGov_Code
   cmdMenu(4).tag = "EMSS704-" & gBudgetEquipType.NonGov_Code
   cmdMenu(5).tag = "EMSS716-" & gBudgetEquipType.NonGov_Code
   cmdMenu(25).tag = "EMSS729-" & gBudgetEquipType.NonGov_Code
   cmdMenu(9).tag = "EMSS708-" & gBudgetEquipType.NonGov_Code
   cmdMenu(36).tag = "EMSS749-" & gBudgetEquipType.NonGov_Code
   cmdMenu(3).tag = "EMSS703-" & gBudgetEquipType.NonGov_Code
   cmdMenu(31).tag = "EMSS742-" & gBudgetEquipType.NonGov_Code
   cmdMenu(32).tag = "EMSS744-" & gBudgetEquipType.NonGov_Code
   cmdMenu(33).tag = "EMSS746-" & gBudgetEquipType.NonGov_Code
   cmdMenu(7).tag = "EMSS706-" & gBudgetEquipType.NonGov_Code
   cmdMenu(8).tag = "EMSS707-" & gBudgetEquipType.NonGov_Code
   cmdMenu(6).tag = "EMSS705-" & gBudgetEquipType.NonGov_Code
   cmdMenu(24).tag = "EMSS731-" & gBudgetEquipType.NonGov_Code
   cmdMenu(10).tag = "EMSM702-" & gBudgetEquipType.NonGov_Code
   cmdMenu(11).tag = "EMSS714-" & gBudgetEquipType.NonGov_Code
   Call SetTagPermission(Me, CONST_TAB0, True)
   
   cmdMenu(34).tag = "EMSS701-" & gBudgetEquipType.Gov_Code 'F
   cmdMenu(21).tag = "EMSS702-" & gBudgetEquipType.Gov_Code
   cmdMenu(22).tag = "EMSS709-" & gBudgetEquipType.Gov_Code
   cmdMenu(15).tag = "EMSS733-" & gBudgetEquipType.Gov_Code
   cmdMenu(26).tag = "EMSS704-" & gBudgetEquipType.Gov_Code
   cmdMenu(35).tag = "EMSS716-" & gBudgetEquipType.Gov_Code
   cmdMenu(16).tag = "EMSS729-" & gBudgetEquipType.Gov_Code
   cmdMenu(30).tag = "EMSS708-" & gBudgetEquipType.Gov_Code
   cmdMenu(37).tag = "EMSS749-" & gBudgetEquipType.Gov_Code
   cmdMenu(23).tag = "EMSS703-" & gBudgetEquipType.Gov_Code
   cmdMenu(14).tag = "EMSS742-" & gBudgetEquipType.Gov_Code
   cmdMenu(13).tag = "EMSS744-" & gBudgetEquipType.Gov_Code
   cmdMenu(12).tag = "EMSS746-" & gBudgetEquipType.Gov_Code
   cmdMenu(27).tag = "EMSS706-" & gBudgetEquipType.Gov_Code
   cmdMenu(29).tag = "EMSS707-" & gBudgetEquipType.Gov_Code
   cmdMenu(20).tag = "EMSS705-" & gBudgetEquipType.Gov_Code
   cmdMenu(17).tag = "EMSS731-" & gBudgetEquipType.Gov_Code
   cmdMenu(18).tag = "EMSM702-" & gBudgetEquipType.Gov_Code
   cmdMenu(19).tag = "EMSS714-" & gBudgetEquipType.Gov_Code
   Call SetTagPermission(Me, CONST_TAB1, True)
   
   Call InitForm_Style(Me, True, True, True)
   Frame2.BackColor = COLOR_TAB_PANEL
   Frame3.BackColor = COLOR_TAB_PANEL

   smtMainMenu.AddMenu ("เงินทุนหมุนเวียน")
   smtMainMenu.AddMenu ("เงินงบประมาณ")

   smtMainMenu.ShowMenu
   smtMainMenu.Selected(0) = True
   
   gFlagForJob = "S"
   
   lblExpire.Caption = glblExpire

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

   Call smtMainMenu.UsrTabTerminate_EX
   Set frmMainMenu = Nothing
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub smtMainMenu_Click(index As Integer)
On Error GoTo ErrHandle

   If index = 0 Then
      mScreenNo = CONST_TAB0
      frmMain.cStatusBar1.FormNo = mScreenNo
      Frame2.Visible = True
      Frame3.Visible = False
      frmMain.lblBudEquipType.Caption = "เงินทุนหมุนเวียน"
      gCurrBudgetType = gBudgetType.NonGov_Code
      gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code
      gCurrBudgetEquipDesc = gBudgetEquipType.NonGov_Desc
      
   ElseIf index = 1 Then
      mScreenNo = CONST_TAB1
      frmMain.cStatusBar1.FormNo = mScreenNo
      Frame2.Visible = False
      Frame3.Visible = True
      frmMain.lblBudEquipType.Caption = "เงินงบประมาณ"
      gCurrBudgetType = gBudgetType.Gov_Code
      gCurrBudgetEquipType = gBudgetEquipType.Gov_Code
      gCurrBudgetEquipDesc = gBudgetEquipType.Gov_Desc
      
      Dim lngSout As Long 'Keep service's output data address
      If Not bAlert Then
         If AlertTransfer(lngSout) Then
            If MsgBox("มีเอกสารการโอน/การคืน/การจำหน่าย ที่รอรับโอน/รับคืน/จำหน่ายอยู่  " & _
                      "ต้องการรับโอน/รับคืน/จำหน่ายหรือไม่", vbYesNo + vbQuestion + vbDefaultButton2, _
                      "แจ้งเตือนเอกสารที่รอรับโอน/รับคืน/จำหน่าย") = vbYes Then
               Load frmEMSS753
               Call frmEMSS753.Init(lngSout)
               Call Openform_Child(frmEMSS753)
            End If
         End If
         bAlert = True
      End If
   End If
   
   Call ChangeBudgetEquipType
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSout, lngSout)
   Exit Sub
ErrHandle:
   Call CallSASDFree(gSASc, lngSout, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "smtMainMenu_Click")
   Err.Raise gErrhandler.LastErrNo, "smtMainMenu_Click", gErrhandler.LastErrMsg
End Sub

Private Function AlertTransfer(ByRef lngSout As Long) As Boolean
   On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim strTmp As String
   
   AlertTransfer = False
   
   strServiceName = "E7_AlertTransfer"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_List(gSASc, lngSout, lngRetCode, strRetMsg, False) Then GoTo BEFORE_EXIT
   
   If lngRetCode = RET_DATA_NOT_FOUND Then GoTo BEFORE_EXIT
   
   AlertTransfer = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AlertTransfer")
   Err.Raise gErrhandler.LastErrNo, "AlertTransfer", gErrhandler.LastErrMsg
End Function
