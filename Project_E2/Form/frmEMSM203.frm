VERSION 5.00
Begin VB.Form frmEMSM203 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   8460
   ClientLeft      =   105
   ClientTop       =   105
   ClientWidth     =   9990
   LinkTopic       =   "Form1"
   ScaleHeight     =   8460
   ScaleWidth      =   9990
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdGroup_Rent 
      Caption         =   "ข้อมูลกลุ่มค่าเช่า"
      Height          =   495
      Left            =   3420
      TabIndex        =   7
      Top             =   2700
      Width           =   3615
   End
   Begin VB.CommandButton cmdGroup_type 
      Caption         =   "ข้อมูลกลุ่มประเภทเครื่องจักรเอกชน"
      Height          =   495
      Left            =   3420
      TabIndex        =   6
      Top             =   3240
      Width           =   3615
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "กลับเมนูก่อนหน้า"
      Height          =   495
      Left            =   3420
      TabIndex        =   5
      Top             =   4440
      Width           =   3615
   End
   Begin VB.CommandButton cmdGroup_status 
      Caption         =   "ข้อมูลกลุ่มสภาพเครื่องจักรเอกชน"
      Height          =   495
      Left            =   3420
      TabIndex        =   4
      Top             =   3840
      Width           =   3615
   End
   Begin VB.CommandButton cmdType_job 
      Caption         =   "ข้อมูลประเภทงาน"
      Height          =   495
      Left            =   3420
      TabIndex        =   3
      Top             =   2100
      Width           =   3615
   End
   Begin VB.CommandButton cmdRate 
      Caption         =   "ข้อมูลรหัสค่าเช่า"
      Height          =   495
      Left            =   3420
      TabIndex        =   2
      Top             =   1500
      Width           =   3615
   End
   Begin VB.CommandButton cmdType_Rent 
      Caption         =   "ข้อมูลประเภทค่าเช่า"
      Height          =   495
      Left            =   3360
      TabIndex        =   1
      Top             =   6600
      Visible         =   0   'False
      Width           =   3615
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
      TabIndex        =   0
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
Attribute VB_Name = "frmEMSM203"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSM203"
Private Const SCREEN_ID = "EMSM203"
Private Const TITLE_NAME = "เมนูข้อมูลหลัก"
Private Sub cmdExit_Click()
   Unload Me
End Sub

Private Sub cmdGroup_rent_Click()
   Call Openform_Child(frmEMSS237, frmMain.hwnd, True)
End Sub

Private Sub cmdRate_Click()
   Call Openform_Child(frmEMSS210, frmMain.hwnd, True)
End Sub

Private Sub cmdType_job_Click()
   Call Openform_Child(frmEMSS233, frmMain.hwnd, True)
End Sub

Private Sub cmdType_Rent_Click()
   Call Openform_Child(frmEMSS209, frmMain.hwnd, True)
End Sub

Private Sub Form_Activate()

   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID
   
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   Set frmEMSM203 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub
