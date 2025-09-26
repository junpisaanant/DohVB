VERSION 5.00
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmMainMenu 
   AutoRedraw      =   -1  'True
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   6900
   ClientLeft      =   1365
   ClientTop       =   1755
   ClientWidth     =   11565
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6900
   ScaleWidth      =   11565
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Fra1 
      BackColor       =   &H00E8EFE0&
      Height          =   5775
      Index           =   2
      Left            =   120
      TabIndex        =   26
      Top             =   510
      Width           =   11385
      Begin VB.CommandButton cmdWarning 
         BackColor       =   &H00C0E0FF&
         Caption         =   "แสดงรายการงานค้างดำเนินการ "
         Height          =   495
         Index           =   1
         Left            =   8260
         Style           =   1  'Graphical
         TabIndex        =   40
         Top             =   5040
         Width           =   2895
      End
      Begin VB.CommandButton cmdEMSS512B 
         Caption         =   "สรุปค่าใช้จ่ายการซ่อมประจำเดือน"
         Height          =   500
         Left            =   3600
         TabIndex        =   38
         Top             =   2280
         Width           =   3855
      End
      Begin VB.CommandButton cmdEMSMn30 
         Caption         =   "ระบบการบำรุงรักษาและบริการหล่อลื่น"
         Height          =   500
         Left            =   3600
         TabIndex        =   6
         Top             =   1080
         Width           =   3855
      End
      Begin VB.CommandButton cmdEMSMn40 
         Caption         =   "ระบบการซ่อมบำรุง"
         Height          =   500
         Left            =   3600
         TabIndex        =   7
         Top             =   1680
         Width           =   3855
      End
      Begin VB.CommandButton cmdnSearch 
         Caption         =   "สืบค้นข้อมูล"
         Height          =   500
         Left            =   3600
         TabIndex        =   8
         Top             =   2880
         Width           =   3855
      End
      Begin VB.CommandButton cmdnReport 
         Caption         =   "รายงาน"
         Height          =   500
         Left            =   3600
         TabIndex        =   9
         Top             =   3480
         Width           =   3855
      End
   End
   Begin VB.Frame Fra1 
      BackColor       =   &H00E8EFE0&
      Height          =   5775
      Index           =   1
      Left            =   150
      TabIndex        =   29
      Top             =   510
      Width           =   11385
      Begin VB.CommandButton cmdWarning 
         BackColor       =   &H00C0FFFF&
         Caption         =   "แสดงรายการงานค้างดำเนินการ "
         Height          =   495
         Index           =   0
         Left            =   8260
         Style           =   1  'Graphical
         TabIndex        =   39
         Top             =   5040
         Width           =   2895
      End
      Begin VB.CommandButton cmdEMSS512F 
         Caption         =   "สรุปค่าใช้จ่ายการซ่อมประจำเดือน"
         Height          =   500
         Left            =   3600
         TabIndex        =   3
         Top             =   2880
         Width           =   3855
      End
      Begin VB.CommandButton cmdReport 
         Caption         =   "รายงาน"
         Height          =   500
         Left            =   3600
         TabIndex        =   5
         Top             =   4080
         Width           =   3855
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "สืบค้นข้อมูล"
         Height          =   500
         Left            =   3600
         TabIndex        =   4
         Top             =   3480
         Width           =   3855
      End
      Begin VB.CommandButton cmdEMSM40 
         Caption         =   "ระบบการซ่อมบำรุง"
         Height          =   500
         Left            =   3600
         TabIndex        =   1
         Top             =   1680
         Width           =   3855
      End
      Begin VB.CommandButton cmdEMSM50 
         Caption         =   "ระบบการซ่อมปรับปรุงสภาพ"
         Height          =   500
         Left            =   3600
         TabIndex        =   2
         Top             =   2280
         Width           =   3855
      End
      Begin VB.CommandButton cmdEMSM30 
         Caption         =   "ระบบการบำรุงรักษาและบริการหล่อลื่น"
         Height          =   500
         Left            =   3600
         TabIndex        =   0
         Top             =   1080
         Width           =   3855
      End
   End
   Begin VB.CommandButton cmdLogOut 
      Caption         =   "ออกจากระบบ"
      Height          =   435
      Left            =   1830
      TabIndex        =   36
      Top             =   6420
      Width           =   1575
   End
   Begin VB.CommandButton CmdChangePWD 
      Caption         =   "เปลี่ยนรหัสผ่าน"
      Height          =   435
      Left            =   180
      TabIndex        =   24
      Top             =   6420
      Width           =   1575
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "จบโปรแกรม"
      Height          =   435
      Left            =   9900
      TabIndex        =   25
      Top             =   6420
      Width           =   1575
   End
   Begin EMS_Control.SmartTab SmartTab1 
      Height          =   375
      Left            =   300
      TabIndex        =   27
      Top             =   120
      Width           =   4155
      _ExtentX        =   7329
      _ExtentY        =   661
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
   Begin VB.Frame Fra1 
      BackColor       =   &H00E8EFE0&
      Height          =   5775
      Index           =   4
      Left            =   120
      TabIndex        =   31
      Top             =   510
      Width           =   11415
      Begin VB.Frame Frame4 
         BackColor       =   &H00E8EFE0&
         Caption         =   "ข้อมูลหลักระบบการซ่อมปรับปรุงสภาพ"
         Height          =   1650
         Left            =   720
         TabIndex        =   34
         Top             =   3615
         Width           =   4515
         Begin VB.CommandButton cmdEMSS502 
            Caption         =   "กำหนดเวลาบันทึกแผนซ่อมปรับปรุงสภาพประจำปี"
            Height          =   500
            Left            =   300
            TabIndex        =   17
            Top             =   1035
            Width           =   3855
         End
         Begin VB.CommandButton cmdEMSS511 
            Caption         =   "กำหนดวงเงินซ่อมปรับปรุงสภาพ"
            Height          =   500
            Left            =   300
            TabIndex        =   16
            Top             =   435
            Width           =   3855
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00E8EFE0&
         Caption         =   "ข้อมูลหลักระบบการบำรุงรักษาและบริการหล่อลื่น"
         Height          =   2925
         Left            =   720
         TabIndex        =   33
         Top             =   540
         Width           =   4515
         Begin VB.CommandButton cmdEMSS317 
            Caption         =   "Mapping น้ำมัน"
            Height          =   500
            Left            =   300
            TabIndex        =   35
            Top             =   2310
            Width           =   3855
         End
         Begin VB.CommandButton cmdEMSS316 
            Caption         =   "กำหนดชนิดน้ำมัน"
            Height          =   500
            Left            =   300
            TabIndex        =   15
            Top             =   1710
            Width           =   3855
         End
         Begin VB.CommandButton cmdEMSS312 
            Caption         =   "กำหนดรูปแบบบริการหล่อลื่นกับรุ่นและยี่ห้อ"
            Height          =   500
            Left            =   300
            TabIndex        =   14
            Top             =   1110
            Width           =   3855
         End
         Begin VB.CommandButton cmdEMSS311 
            Caption         =   "กำหนดรูปแบบบริการหล่อลื่น"
            Height          =   500
            Left            =   300
            TabIndex        =   13
            Top             =   510
            Width           =   3855
         End
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00E8EFE0&
         Caption         =   "ข้อมูลหลักระบบการซ่อมบำรุง"
         Height          =   4755
         Left            =   6000
         TabIndex        =   32
         Top             =   540
         Width           =   4515
         Begin VB.CommandButton cmdEMSS416 
            Caption         =   "รหัสความก้าวหน้าการซ่อม"
            Height          =   500
            Left            =   360
            TabIndex        =   23
            Top             =   3600
            Width           =   3855
         End
         Begin VB.CommandButton cmdEMSS412 
            Caption         =   "กำหนดรูปแบบการซ่อมบำรุง"
            Height          =   500
            Left            =   360
            TabIndex        =   19
            Top             =   1200
            Width           =   3855
         End
         Begin VB.CommandButton cmdEMSS415 
            Caption         =   "ประเภทการซ่อม"
            Height          =   500
            Left            =   360
            TabIndex        =   22
            Top             =   3000
            Width           =   3855
         End
         Begin VB.CommandButton cmdEMSS414 
            Caption         =   "รูปแบบค่าถ่วงน้ำหนักสภาพเครื่องจักรกลตามระบบ"
            Height          =   500
            Left            =   360
            TabIndex        =   21
            Top             =   2400
            Width           =   3855
         End
         Begin VB.CommandButton cmdEMSS411 
            Caption         =   "กำหนดรหัสระบบ"
            Height          =   500
            Left            =   360
            TabIndex        =   18
            Top             =   600
            Width           =   3855
         End
         Begin VB.CommandButton cmdEMSS413 
            Caption         =   "กำหนดรูปแบบการซ่อมบำรุงกับยี่ห้อ,รุ่น"
            Height          =   500
            Left            =   360
            TabIndex        =   20
            Top             =   1800
            Width           =   3855
         End
      End
   End
   Begin VB.Frame Fra1 
      BackColor       =   &H00E8EFE0&
      Height          =   5775
      Index           =   3
      Left            =   120
      TabIndex        =   28
      Top             =   510
      Width           =   11415
      Begin VB.Frame Frame1 
         BackColor       =   &H00E8EFE0&
         Height          =   2475
         Left            =   3300
         TabIndex        =   30
         Top             =   1440
         Width           =   4515
         Begin VB.CommandButton cmdEMSS313 
            Caption         =   "การกำหนดรถบริการหล่อลื่น"
            Height          =   500
            Left            =   300
            TabIndex        =   12
            Top             =   1620
            Width           =   3855
         End
         Begin VB.CommandButton cmdEMSS314 
            Caption         =   "สิทธิ์การให้บริการกับรหัสบริการ"
            Height          =   500
            Left            =   300
            TabIndex        =   10
            Top             =   420
            Width           =   3855
         End
         Begin VB.CommandButton cmdEMSS315 
            Caption         =   "บันทึกรายชื่อช่าง/เงินเดือน"
            Height          =   500
            Left            =   300
            TabIndex        =   11
            Top             =   1020
            Width           =   3855
         End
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
      Left            =   3510
      TabIndex        =   37
      Top             =   6480
      Width           =   6255
   End
End
Attribute VB_Name = "frmMainMenu"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Const CONST_TAB1 = "EMSM300-F"
Private Const CONST_TAB2 = "EMSM300-B"
Private Const CONST_TAB3 = "EMSM300-P"
Private Const CONST_TAB4 = "EMSM300-C"
Private Const MODULE_NAME = "frmMainMenu"
   
Private mLock As New clsLockUI
Private mScreenNo As String
Private Const FORM_TITLE = "ระบบซ่อม"

Private Sub CmdChangePWD_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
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

Private Sub cmdEMSM30_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   SystemCode = CONST_SYSTEM_CODE_E3
   Call Openform_Child(frmEMSM30, , True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEMSM30_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEMSM40_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   SystemCode = CONST_SYSTEM_CODE_E4
   Call Openform_Child(frmEMSM40, , True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEMSM40_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEMSM50_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSM50, , True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEMSM50_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEMSS317_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS317, , True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEMSS317_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEMSS502_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS502, , True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEMSS502_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEMSS511_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS511, , True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEMSS511_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEMSS512F_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Call Openform_Child(frmEMSS512, , True)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEMSS512F_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEMSS512B_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Call Openform_Child(frmEMSS512, , True)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEMSS512B_Click")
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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSM39, , True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdReport_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSR001, , True)
   
   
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

Private Sub cmdEMSMn30_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   SystemCode = CONST_SYSTEM_CODE_E3
   Call Openform_Child(frmEMSM30, , True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEMSMn30_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEMSMn40_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   SystemCode = CONST_SYSTEM_CODE_E4
   Call Openform_Child(frmEMSM40, , True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEMSMn40_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdnSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSM39, , True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdnSearch_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdnReport_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSR001, , True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdnReport_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEMSS311_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS311, , True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEMSS311_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEMSS312_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS312, , True)
   Call frmEMSS312.txtModelCode.SetFocus
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEMSS312_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEMSS313_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS313, , True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEMSS313_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEMSS314_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS314, , True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEMSS314_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEMSS315_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS315, , True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEMSS315_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEMSS316_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS316, , True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEMSS316_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEMSS411_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS411, , True)
   frmEMSS411.grdData.SetFocus
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEMSS411_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEMSS412_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS412, , True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEMSS412_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEMSS413_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS413, , True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEMSS413_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEMSS414_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS414, , True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEMSS414_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEMSS415_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS415, , True)
   Me.Hide
   frmEMSS415.grdData.SetFocus
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEMSS415_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEMSS416_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS416, , True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEMSS416_Click")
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
   'Call EndProgram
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

Private Sub SelectScreenNo()
On Error GoTo ErrHandle

   If SmartTab1.Selected(1) Then
      mScreenNo = CONST_TAB1
   ElseIf SmartTab1.Selected(2) Then
      mScreenNo = CONST_TAB2
   ElseIf SmartTab1.Selected(3) Then
      mScreenNo = CONST_TAB3
   ElseIf SmartTab1.Selected(4) Then
      mScreenNo = CONST_TAB4
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectScreenNo")
   err.Raise gErrhandler.LastErrNo, "SelectScreenNo", gErrhandler.LastErrMsg
End Sub

Private Sub cmdWarning_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Dim frm As frmEMSS400
   Set frm = New frmEMSS400
   frm.pFromMenu = True
   Call Openform_Child(frm, frmMain.hwnd, True)
   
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
   If Not mLock.lockUI Then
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

   Dim i As Integer
   
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   
   cmdEMSM30.tag = "EMSM30-" & gBudgetEquipType.NonGov_Code
   cmdEMSM40.tag = "EMSM40-" & gBudgetEquipType.NonGov_Code
   cmdEMSM50.tag = "EMSM50-" & gBudgetEquipType.NonGov_Code
   cmdEMSS512F.tag = "EMSS512-" & gBudgetEquipType.NonGov_Code
   cmdSearch.tag = "EMSM39-" & gBudgetEquipType.NonGov_Code
   cmdReport.tag = "EMSR001-" & gBudgetEquipType.NonGov_Code
   
   Call SetTagPermission(Me, CONST_TAB1, True)
   
   cmdEMSMn30.tag = "EMSM30-" & gBudgetEquipType.Gov_Code
   cmdEMSMn40.tag = "EMSM40-" & gBudgetEquipType.Gov_Code
   cmdEMSS512B.tag = "EMSS512-" & gBudgetEquipType.Gov_Code
   cmdnSearch.tag = "EMSM39-" & gBudgetEquipType.Gov_Code
   cmdnReport.tag = "EMSR001-" & gBudgetEquipType.Gov_Code
   
   Call SetTagPermission(Me, CONST_TAB2, True)

   cmdEMSS313.tag = "EMSS313-P"
   cmdEMSS314.tag = "EMSS314-P"
   cmdEMSS315.tag = "EMSS315-P"
   
   Call SetTagPermission(Me, CONST_TAB3, True)
   
   cmdEMSS311.tag = "EMSS311-C"
   cmdEMSS312.tag = "EMSS312-C"
   cmdEMSS411.tag = "EMSS411-C"
   cmdEMSS412.tag = "EMSS412-C"
   cmdEMSS413.tag = "EMSS413-C"
   cmdEMSS414.tag = "EMSS414-C"
   cmdEMSS415.tag = "EMSS415-C"
   cmdEMSS416.tag = "EMSS416-C"
   cmdEMSS316.tag = "EMSS316-C"
   cmdEMSS317.tag = "EMSS317-C"
   
   cmdEMSS502.tag = "EMSS502-C"
   cmdEMSS511.tag = "EMSS511-C"
   
   Call SetTagPermission(Me, CONST_TAB4, True)
   
   Call InitForm_Style(Me)
   Call InitButton
   
   For i = 1 To Fra1.count
      Fra1(i).BackColor = COLOR_TAB_PANEL
      Fra1(i).Left = Fra1(1).Left
      Fra1(i).Top = Fra1(1).Top
   Next i
   
   SmartTab1.AddMenu ("งานเงินทุนหมุนเวียนฯ")
   SmartTab1.AddMenu ("นอกเงินทุนหมุนเวียนฯ")
   SmartTab1.AddMenu ("ข้อมูลหลัก")
   SmartTab1.AddMenu ("ส่วนกลาง")
   SmartTab1.ShowMenu
   SmartTab1.Selected(0) = True
   lblExpire.Caption = glblExpire
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub InitButton()
On Error GoTo ErrHandle
   
   Dim blnCenter As Boolean
   
'   If gUser.Org_Center = "Y" Then
'      blnCenter = True
'   Else
'      blnCenter = False
'   End If
   cmdEMSS311.Enabled = cBoolTag(cmdEMSS311.tag) 'And blnCenter
   cmdEMSS312.Enabled = cBoolTag(cmdEMSS312.tag) 'And blnCenter
   cmdEMSS316.Enabled = cBoolTag(cmdEMSS316.tag) 'And blnCenter
   cmdEMSS511.Enabled = cBoolTag(cmdEMSS511.tag) 'And blnCenter
   cmdEMSS502.Enabled = cBoolTag(cmdEMSS502.tag) 'And blnCenter
   cmdEMSS411.Enabled = cBoolTag(cmdEMSS411.tag) 'And blnCenter
   cmdEMSS412.Enabled = cBoolTag(cmdEMSS412.tag) 'And blnCenter
   cmdEMSS413.Enabled = cBoolTag(cmdEMSS413.tag) 'And blnCenter
   cmdEMSS414.Enabled = cBoolTag(cmdEMSS414.tag) 'And blnCenter
   cmdEMSS415.Enabled = cBoolTag(cmdEMSS415.tag) 'And blnCenter
   cmdEMSS416.Enabled = cBoolTag(cmdEMSS416.tag) 'And blnCenter
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitButton")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

DebugPrint ("****************************")
DebugPrint (Me.name)
   SmartTab1.UsrTabTerminate_EX
DebugPrint ("UsrTabTerminate_EX")
   Set mLock = Nothing
   Set frmMainMenu = Nothing
DebugPrint ("****************************")
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SmartTab1_Click(index As Integer)
On Error GoTo ErrHandle

   Dim i As Integer
   index = index + 1
   For i = 1 To Fra1.count
      If i = index Then
         Fra1(i).Visible = True
      Else
         Fra1(i).Visible = False
      End If
   Next i
   If index = 1 Then
      gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code
      gCurrBudgetEquipDesc = gBudgetEquipType.NonGov_Desc
      gCurrBudgetType = gBudgetEquipType.NonGov_Code
      frmMain.lblBudEquipType.Caption = gCurrBudgetEquipDesc
      mScreenNo = CONST_TAB1
      Call ChangeBudgetEquipType(gCurrBudgetEquipType)
   ElseIf index = 2 Then
      gCurrBudgetEquipType = gBudgetEquipType.Gov_Code
      gCurrBudgetEquipDesc = gBudgetEquipType.Gov_Desc
      gCurrBudgetType = gBudgetEquipType.Gov_Code
      frmMain.lblBudEquipType.Caption = gCurrBudgetEquipDesc
      mScreenNo = CONST_TAB2
      Call ChangeBudgetEquipType(gCurrBudgetEquipType)
   ElseIf index = 3 Then
      gCurrBudgetEquipType = ""
      gCurrBudgetEquipDesc = ""
      gCurrBudgetType = ""
      frmMain.lblBudEquipType.Caption = "ข้อมูลหลัก"
      mScreenNo = CONST_TAB3
      Call ChangeBudgetEquipType("M")
   ElseIf index = 4 Then
      gCurrBudgetEquipType = ""
      gCurrBudgetEquipDesc = ""
      gCurrBudgetType = ""
      frmMain.lblBudEquipType.Caption = "ส่วนกลาง"
      mScreenNo = CONST_TAB4
      Call ChangeBudgetEquipType("M")
   End If
   
   frmMain.cStatusBar1.FormNo = mScreenNo
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SmartTab1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

