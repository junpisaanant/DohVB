VERSION 5.00
Begin VB.Form frmMainMenu 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   8460
   ClientLeft      =   105
   ClientTop       =   105
   ClientWidth     =   8805
   LinkTopic       =   "Form1"
   ScaleHeight     =   8460
   ScaleWidth      =   8805
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command1 
      Caption         =   "ข้อมูลหลัก"
      Height          =   495
      Left            =   4200
      TabIndex        =   11
      Top             =   4020
      Width           =   3615
   End
   Begin VB.CommandButton cmbEnd1 
      Caption         =   "ออกจากระบบ"
      Height          =   495
      Left            =   4200
      TabIndex        =   10
      Top             =   6420
      Width           =   3615
   End
   Begin VB.CommandButton cmdLock 
      Caption         =   "การ Lock / ยกเลิก Lock เครื่องจักร"
      Height          =   495
      Left            =   4200
      TabIndex        =   9
      Top             =   2220
      Width           =   3615
   End
   Begin VB.CommandButton cmdEnd 
      Caption         =   "กลับเมนูก่อนหน้า"
      Height          =   495
      Left            =   4200
      TabIndex        =   8
      Top             =   5820
      Width           =   3615
   End
   Begin VB.CommandButton cmdReport 
      Caption         =   "รายงาน"
      Height          =   495
      Left            =   4200
      TabIndex        =   7
      Top             =   5220
      Width           =   3615
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "การสืบค้นข้อมูล"
      Height          =   495
      Left            =   4200
      TabIndex        =   6
      Top             =   4620
      Width           =   3615
   End
   Begin VB.CommandButton cmdChk 
      Caption         =   "การตรวจสอบครุภัณฑ์"
      Height          =   495
      Left            =   4200
      TabIndex        =   5
      Top             =   3420
      Width           =   3615
   End
   Begin VB.CommandButton cmdComp 
      Caption         =   "การคำนวณค่าเสื่อม"
      Height          =   495
      Left            =   4200
      TabIndex        =   4
      Top             =   2820
      Width           =   3615
   End
   Begin VB.CommandButton cmdMove 
      Caption         =   "การโอนย้ายเครื่องจักร"
      Height          =   495
      Left            =   4200
      TabIndex        =   3
      Top             =   1620
      Width           =   3615
   End
   Begin VB.CommandButton cmdIn 
      Caption         =   "การลงทะเบียนเครื่องจักร"
      Height          =   495
      Left            =   4200
      TabIndex        =   2
      Top             =   1020
      Width           =   3615
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "การบันทึกสัญญา / หนังสืออนุมัติรับบริจาค"
      Height          =   495
      Left            =   4200
      TabIndex        =   1
      Top             =   420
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
      Left            =   0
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
Attribute VB_Name = "frmMainMenu"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmMainMenu"
Private Const SCREEN_ID = "EMSM100"
Private Const TITLE_NAME = "เมนูหลัก"

Private Sub cmbEnd1_Click()
   End
End Sub

Private Sub cmdChk_Click()
   Call Openform_Child(frmEMSS106, frmMain.hwnd, True)
End Sub

Private Sub cmdComp_Click()
   Call Openform_Child(frmEMSS105, frmMain.hwnd, True)
End Sub

Private Sub cmdEnd_Click()
    Unload Me
End Sub

Private Sub cmdIn_Click()
   Call Openform_Child(frmEMSS102, frmMain.hwnd, True)
End Sub

Private Sub cmdLock_Click()
   Call Openform_Child(frmEMSS104, frmMain.hwnd, True)
End Sub

Private Sub cmdMove_Click()
   Call Openform_Child(frmEMSS103, frmMain.hwnd, True)
End Sub

Private Sub cmdReport_Click()
   Call Openform_Child(frmEMSS126, frmMain.hwnd, True)
End Sub

Private Sub cmdSave_Click()
    Call Openform_Child(frmEMSS101, frmMain.hwnd, True)
End Sub

Private Sub Form_Activate()
   frmMain.lblScreenName.Caption = TITLE_NAME
End Sub

