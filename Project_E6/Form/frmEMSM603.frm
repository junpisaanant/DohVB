VERSION 5.00
Begin VB.Form frmEMSM603 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7365
   ClientLeft      =   60
   ClientTop       =   1575
   ClientWidth     =   11880
   LinkTopic       =   "Form3"
   LockControls    =   -1  'True
   ScaleHeight     =   7365
   ScaleWidth      =   11880
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "ข้อมูลหลัก"
      Height          =   7035
      Left            =   0
      TabIndex        =   5
      Top             =   0
      Width           =   11655
      Begin VB.CommandButton cmdMenu 
         Caption         =   "ข้อมูลรหัสพัสดุ"
         Height          =   615
         Index           =   6
         Left            =   2250
         TabIndex        =   12
         Top             =   2160
         Width           =   3550
      End
      Begin VB.CommandButton cmdMenu 
         Caption         =   "ข้อมูลภาษีมูลค่าเพิ่ม"
         Height          =   615
         Index           =   5
         Left            =   6180
         TabIndex        =   11
         Top             =   3600
         Width           =   3550
      End
      Begin VB.CommandButton cmdMenu 
         Caption         =   "ข้อมูลหน่วยนับ"
         Height          =   615
         Index           =   4
         Left            =   6180
         TabIndex        =   10
         Top             =   2880
         Width           =   3550
      End
      Begin VB.CommandButton cmdMenu 
         Caption         =   "ข้อมูลยี่ห้อพัสดุ"
         Height          =   615
         Index           =   3
         Left            =   2250
         TabIndex        =   9
         Top             =   3600
         Width           =   3550
      End
      Begin VB.CommandButton cmdMenu 
         Caption         =   "ข้อมูลประเภทพัสดุ"
         Height          =   615
         Index           =   2
         Left            =   6180
         TabIndex        =   8
         Top             =   2160
         Width           =   3550
      End
      Begin VB.CommandButton cmdMenu 
         Caption         =   "ข้อมูลทะเบียนผู้จำหน่าย"
         Height          =   615
         Index           =   1
         Left            =   2250
         TabIndex        =   7
         Top             =   2880
         Width           =   3550
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "กลับเมนูก่อนหน้า"
         Height          =   435
         Left            =   10140
         TabIndex        =   6
         Top             =   6480
         Width           =   1395
      End
   End
   Begin VB.PictureBox picstatus 
      Appearance      =   0  'Flat
      BackColor       =   &H00D37F53&
      BorderStyle     =   0  'None
      ForeColor       =   &H00000000&
      Height          =   405
      Left            =   0
      ScaleHeight     =   405
      ScaleWidth      =   12015
      TabIndex        =   0
      Top             =   8280
      Width           =   12015
      Begin VB.PictureBox txtStaUser 
         BackColor       =   &H000000FF&
         Height          =   1000
         Left            =   0
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   4
         Top             =   0
         Width           =   1000
      End
      Begin VB.PictureBox txtDateTime 
         BackColor       =   &H000000FF&
         Height          =   1000
         Left            =   0
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   3
         Top             =   0
         Width           =   1000
      End
      Begin VB.PictureBox txtStaScreenNo 
         BackColor       =   &H000000FF&
         Height          =   1000
         Left            =   0
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   2
         Top             =   0
         Width           =   1000
      End
      Begin VB.PictureBox txtStaVersion 
         BackColor       =   &H000000FF&
         Height          =   1000
         Left            =   0
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   1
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
Attribute VB_Name = "frmEMSM603"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public mLogin As Boolean
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSM603"
Private Const FORM_TITLE = "ข้อมูลหลัก"
Private Const SCREEN_ID = "EMSM603"

Private Sub cmdExit_Click()
   Me.Hide
   Unload Me
End Sub

Public Function Login() As Boolean
   
   Login = True
   
End Function

Private Sub cmdMenu_Click(index As Integer)
   Select Case index
'      Case 0
'         Call Openform_Child(frmEMSS608, frmMain.hwnd, True)
      Case 1
         Call Openform_Child(frmEMSS609, frmMain.hwnd, True)
'         frmMain.lblOrg_name.Caption = "แขวงการทางสระบุรี สำนักทางหลวงที่ 9"
      Case 2
         Call Openform_Child(frmEMSS610, frmMain.hwnd, True)
      Case 3
         Call Openform_Child(frmEMSS611, frmMain.hwnd, True)
      Case 4
         Call Openform_Child(frmEMSS612, frmMain.hwnd, True)
      Case 5
         Call Openform_Child(frmEMSS613, frmMain.hwnd, True)
      Case 6
         Call Openform_Child(frmEMSS634, frmMain.hwnd, True)
   End Select

End Sub

Private Sub Form_Activate()
   frmMain.cStatusBar1.FormNo = SCREEN_ID
   frmMain.lblScreenName.Caption = FORM_TITLE
End Sub

Private Sub Form_Load()
   Frame1.BackColor = COLOR_TAB_PANEL
End Sub
