VERSION 5.00
Begin VB.Form frmEMSM103 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   8400
   ClientLeft      =   60
   ClientTop       =   0
   ClientWidth     =   15360
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   8400
   ScaleWidth      =   15360
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   7095
      Left            =   60
      TabIndex        =   0
      Top             =   0
      Width           =   11415
      Begin VB.CommandButton cmdType 
         Caption         =   "ข้อมูลประเภทเงิน"
         Height          =   495
         Left            =   3900
         TabIndex        =   11
         Top             =   1200
         Width           =   3615
      End
      Begin VB.CommandButton cmdData_way 
         Caption         =   "ข้อมูลวิธีการได้มา"
         Height          =   495
         Left            =   3900
         TabIndex        =   10
         Top             =   600
         Width           =   3615
      End
      Begin VB.CommandButton cmdInv_Eng 
         Caption         =   "ข้อมูลรหัสทะเบียน"
         Height          =   495
         Left            =   3900
         TabIndex        =   9
         Top             =   0
         Width           =   3615
      End
      Begin VB.CommandButton cmdDetail_id 
         Caption         =   "ข้อมูลรหัสเครื่องยนต์ต้นกำลัง"
         Height          =   495
         Left            =   0
         TabIndex        =   8
         Top             =   1800
         Width           =   3615
      End
      Begin VB.CommandButton cmdEff_id 
         Caption         =   "ข้อมูลรหัสสมรรถนะ"
         Height          =   495
         Left            =   0
         TabIndex        =   7
         Top             =   1200
         Width           =   3615
      End
      Begin VB.CommandButton cmdBrand_id 
         Caption         =   "ข้อมูลรหัสยี่ห้อ"
         Height          =   495
         Left            =   0
         TabIndex        =   6
         Top             =   600
         Width           =   3615
      End
      Begin VB.CommandButton cmdEng_id 
         Caption         =   "ข้อมูลรหัสเครื่องจักร"
         Height          =   495
         Left            =   0
         TabIndex        =   5
         Top             =   0
         Width           =   3615
      End
      Begin VB.CommandButton cmdEnd 
         Caption         =   "กลับเมนูหลัก"
         Height          =   495
         Left            =   3900
         TabIndex        =   4
         Top             =   2400
         Width           =   3615
      End
      Begin VB.CommandButton cmdModel 
         Caption         =   "ข้อมูลรุ่นเครื่องจักร"
         Height          =   495
         Left            =   3900
         TabIndex        =   3
         Top             =   1800
         Width           =   3615
      End
      Begin VB.CommandButton cmdClose 
         Caption         =   "ออกจากระบบ"
         Height          =   495
         Left            =   2400
         TabIndex        =   2
         Top             =   6000
         Visible         =   0   'False
         Width           =   3615
      End
      Begin VB.CommandButton cmdStatus 
         Caption         =   "ข้อมูลรหัสสภาพ"
         Height          =   495
         Left            =   2340
         TabIndex        =   1
         Top             =   5340
         Visible         =   0   'False
         Width           =   3615
      End
   End
End
Attribute VB_Name = "frmEMSM103"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSM103"
Private Const SCREEN_ID = "EMSS103"
Private Const TITLE_NAME = "เมนูข้อมูลหลัก"

Private Sub cmdBrand_id_Click()
   Call Openform_Child(frmEMSS111, frmMain.hwnd, True)
End Sub

Private Sub cmdClose_Click()
   End
End Sub

Private Sub cmdData_way_Click()
   Call Openform_Child(frmEMSS115, frmMain.hwnd, True)
End Sub

Private Sub cmdDetail_id_Click()
   Call Openform_Child(frmEMSS113, frmMain.hwnd, True)
End Sub

Private Sub cmdEff_id_Click()
   ' รหัสสมรรถนะ = efficacious
   Call Openform_Child(frmEMSS112, frmMain.hwnd, True)
End Sub

Private Sub cmdEnd_Click()
    Unload Me
End Sub

Private Sub cmdEng_id_Click()
   Call Openform_Child(frmEMSS110, frmMain.hwnd, True)
End Sub

Private Sub cmdInv_Eng_Click()
   'รหัสทะเบียน = register
   Call Openform_Child(frmEMSS114, frmMain.hwnd, True)
End Sub

Private Sub cmdModel_Click()
   Call Openform_Child(frmEMSS119, frmMain.hwnd, True)
End Sub

Private Sub cmdStatus_Click()
   Call Openform_Child(frmEMSS117, frmMain.hwnd, True)
End Sub

Private Sub cmdType_Click()
   Call Openform_Child(frmEMSS116, frmMain.hwnd, True)
End Sub

Private Sub Form_Activate()
   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID
End Sub

Private Sub Form_Load()
   
'   cmdDate.Picture = LoadResPicture("CALENDAR", 0) 'ใส่รูปให้ปฏิทิน
End Sub

