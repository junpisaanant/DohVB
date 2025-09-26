VERSION 5.00
Begin VB.Form frmEMSM100 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   9690
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12255
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   ScaleHeight     =   9690
   ScaleWidth      =   12255
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.PictureBox PicClose 
      AutoSize        =   -1  'True
      BorderStyle     =   0  'None
      Height          =   270
      Left            =   11610
      Picture         =   "frmEMSM100.frx":0000
      ScaleHeight     =   270
      ScaleWidth      =   285
      TabIndex        =   9
      Top             =   60
      Width           =   285
   End
   Begin VB.PictureBox picHide 
      AutoSize        =   -1  'True
      BorderStyle     =   0  'None
      Height          =   270
      Left            =   11280
      Picture         =   "frmEMSM100.frx":04B3
      ScaleHeight     =   270
      ScaleWidth      =   285
      TabIndex        =   8
      Top             =   60
      Width           =   285
   End
   Begin VB.PictureBox ImgLogo 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   960
      Left            =   120
      Picture         =   "frmEMSM100.frx":0928
      ScaleHeight     =   960
      ScaleWidth      =   6075
      TabIndex        =   7
      Top             =   420
      Width           =   6075
      Begin VB.Timer tmrClock 
         Interval        =   60000
         Left            =   0
         Top             =   0
      End
   End
   Begin VB.PictureBox Picture1 
      BackColor       =   &H00D37F53&
      BorderStyle     =   0  'None
      Height          =   495
      Left            =   120
      ScaleHeight     =   495
      ScaleWidth      =   11775
      TabIndex        =   5
      Top             =   8520
      Width           =   11775
      Begin EMS.cStatusBar cStatusBar1 
         Height          =   375
         Left            =   0
         TabIndex        =   6
         Top             =   0
         Width           =   11655
         _ExtentX        =   20558
         _ExtentY        =   661
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "จบโปรแกรม"
      Height          =   435
      Left            =   4200
      TabIndex        =   1
      Top             =   4080
      Width           =   2775
   End
   Begin VB.CommandButton cmdLogout 
      Caption         =   "Login ใหม่"
      Height          =   435
      Left            =   4200
      TabIndex        =   0
      Top             =   3360
      Width           =   2775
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
      TabIndex        =   4
      Top             =   0
      Width           =   3975
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      Caption         =   "แขวงการทางสระบุรี กองการก่อสร้างที่ 2"
      BeginProperty Font 
         Name            =   "AngsanaUPC"
         Size            =   15.75
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00808080&
      Height          =   435
      Left            =   8160
      TabIndex        =   3
      Top             =   450
      Width           =   3480
   End
   Begin VB.Label lblScreenName 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      Caption         =   "หน้าจอ"
      BeginProperty Font 
         Name            =   "AngsanaUPC"
         Size            =   20.25
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000C0&
      Height          =   525
      Left            =   8160
      TabIndex        =   2
      Top             =   840
      Width           =   3480
   End
   Begin VB.Image ImgBorderLeft 
      Height          =   8745
      Left            =   0
      Stretch         =   -1  'True
      Top             =   390
      Width           =   135
   End
   Begin VB.Image imgTopbar 
      Height          =   375
      Left            =   0
      Top             =   0
      Width           =   12015
   End
   Begin VB.Image imgBorderRight 
      Height          =   8745
      Left            =   11880
      Stretch         =   -1  'True
      Top             =   360
      Width           =   150
   End
End
Attribute VB_Name = "frmEMSM100"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit


Private Declare Function ReleaseCapture Lib "user32" () As Long
Private Declare Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal hwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, lParam As Any) As Long
Private Const HTCAPTION = 2
Private Const WM_NCLBUTTONDOWN = &HA1

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSM100"
Private Const SCREEN_ID = "EMSM100"
Private Const TITLE_NAME = "ระบบทะเบียนเครื่องจักรกล"


Private Sub cmdExit_Click()
    End
End Sub
Private Sub cmdLogout_Click()
    ' ต้องการให้อยู่บนหน้าหลัก
    Call Openform_Child(frmEMSM101, frmEMSM100.hwnd, True)
End Sub

Private Sub Form_Load()
   ' set ตำแหน่รง หน้าจอ
   cStatusBar1.FormNo = SCREEN_ID
   lblScreenName.Caption = TITLE_NAME
   imgTopbar.Picture = LoadResPicture("TITLE_BAR", 0)
   ImgBorderLeft.Picture = LoadResPicture("VERTICLE_BAR", 0)
   imgBorderRight.Picture = LoadResPicture("VERTICLE_BAR", 0)
   Me.Move 0, 0, ScaleX(SCREEN_WIDTH, vbPixels, vbTwips), ScaleY(SCREEN_HEIGHT, vbPixels, vbTwips)

End Sub

Private Sub MoveForm()
   Dim R As Long
   R = ReleaseCapture()
   R = SendMessage(hwnd, WM_NCLBUTTONDOWN, HTCAPTION, 0)
End Sub

Private Sub imgTopbar_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call MoveForm
End Sub


