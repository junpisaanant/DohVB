VERSION 5.00
Begin VB.Form frmEMSM601
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7200
   ClientLeft      =   0
   ClientTop       =   1575
   ClientWidth     =   11880
   LinkTopic       =   "Form3"
   ScaleHeight     =   7200
   ScaleWidth      =   11880
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   7035
      Left            =   0
      TabIndex        =   5
      Top             =   0
      Width           =   11655
      Begin VB.CommandButton cmdMenu 
         Caption         =   "ซ่อมกรณีเร่งด่วน"
         Height          =   375
         Index           =   8
         Left            =   6180
         TabIndex        =   16
         Top             =   3000
         Width           =   1815
      End
      Begin VB.CommandButton cmdMenu 
         Caption         =   "ข้อมูลหลัก"
         Height          =   375
         Index           =   7
         Left            =   6180
         TabIndex        =   15
         Top             =   2400
         Width           =   1815
      End
      Begin VB.CommandButton cmdMenu 
         Caption         =   "รายงาน"
         Height          =   375
         Index           =   6
         Left            =   6180
         TabIndex        =   14
         Top             =   1800
         Width           =   1815
      End
      Begin VB.CommandButton cmdMenu 
         Caption         =   "สืบค้น"
         Height          =   375
         Index           =   5
         Left            =   6180
         TabIndex        =   13
         Top             =   1200
         Width           =   1815
      End
      Begin VB.CommandButton cmdMenu 
         Caption         =   "พ. 1-28 / 1"
         Height          =   375
         Index           =   4
         Left            =   4020
         TabIndex        =   12
         Top             =   3600
         Width           =   1815
      End
      Begin VB.CommandButton cmdMenu 
         Caption         =   "พ. 1-01"
         Height          =   375
         Index           =   1
         Left            =   4020
         TabIndex        =   11
         Top             =   1800
         Width           =   1815
      End
      Begin VB.CommandButton cmdMenu 
         Caption         =   "พ. 20"
         Height          =   375
         Index           =   0
         Left            =   4020
         TabIndex        =   10
         Top             =   1200
         Width           =   1815
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "จบโปรแกรม"
         Height          =   435
         Left            =   10320
         TabIndex        =   9
         Top             =   6420
         Width           =   1155
      End
      Begin VB.CommandButton cmdLogin 
         Caption         =   "ออกจากระบบ"
         Height          =   435
         Left            =   8700
         TabIndex        =   8
         Top             =   6420
         Width           =   1155
      End
      Begin VB.CommandButton cmdMenu 
         Caption         =   "พ. 1-22"
         Height          =   375
         Index           =   2
         Left            =   4020
         TabIndex        =   7
         Top             =   2400
         Width           =   1815
      End
      Begin VB.CommandButton cmdMenu 
         Caption         =   "พ. 1-28"
         Height          =   375
         Index           =   3
         Left            =   4020
         TabIndex        =   6
         Top             =   3000
         Width           =   1815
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
Attribute VB_Name = "frmEMSM601"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public mLogin As Boolean
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSM601"
Private Const FORM_TITLE = "บันทึกงบประมาณรายจ่ายประจำปี"
Private Const SCREEN_ID = ""

Private Sub cmdExit_Click()
   End
End Sub

Private Sub cmdLogin_Click()
   
   Me.Hide
   Unload Me
   
End Sub

Public Function Login() As Boolean
   Login = True
   
End Function

Private Sub cmdMenu_Click(Index As Integer)
   Select Case Index
      Case 0
         Openform_Child frmEMSS601
      Case 1
         Openform_Child frmEMSS602
      Case 2
         Openform_Child frmEMSS603
      Case 3
         Openform_Child frmEMSS604
      Case 4
         Openform_Child frmEMSS605
      Case 5
         Openform_Child frmEMSS606
      Case 6
         Openform_Child frmEMSS607
      Case 7
         Openform_Child frmEMSS608
      Case 8
         Openform_Child frmEMSS610
      Case 9
         Openform_Child frmEMSS611
   End Select
End Sub


Private Sub Form_Load()
   
   frmMain.lblScreenName.Caption = ("เมนูหลัก")
     
End Sub

