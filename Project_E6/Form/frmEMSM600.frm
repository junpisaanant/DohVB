VERSION 5.00
Begin VB.Form frmEMSM600 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   9075
   ClientLeft      =   60
   ClientTop       =   615
   ClientWidth     =   12075
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9075
   ScaleWidth      =   12075
   ShowInTaskbar   =   0   'False
   Begin VB.PictureBox ImgLogo 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   960
      Left            =   105
      ScaleHeight     =   960
      ScaleWidth      =   6075
      TabIndex        =   2
      Top             =   420
      Width           =   6075
   End
   Begin VB.PictureBox picHide 
      AutoSize        =   -1  'True
      BorderStyle     =   0  'None
      Height          =   270
      Left            =   11280
      ScaleHeight     =   270
      ScaleWidth      =   285
      TabIndex        =   4
      Top             =   90
      Width           =   285
   End
   Begin VB.PictureBox PicClose 
      AutoSize        =   -1  'True
      BorderStyle     =   0  'None
      Height          =   270
      Left            =   11610
      ScaleHeight     =   270
      ScaleWidth      =   285
      TabIndex        =   3
      Top             =   90
      Width           =   285
   End
   Begin VB.Timer tmrClock 
      Interval        =   60000
      Left            =   6030
      Top             =   0
   End
   Begin VB.CommandButton cmdLogout 
      Caption         =   "Login ใหม่"
      Height          =   435
      Left            =   4500
      TabIndex        =   1
      Top             =   3600
      Width           =   2775
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "จบโปรแกรม"
      Height          =   435
      Left            =   4500
      TabIndex        =   0
      Top             =   4260
      Width           =   2775
   End
   Begin VB.PictureBox cStatusBar1 
      Height          =   435
      Left            =   60
      ScaleHeight     =   375
      ScaleWidth      =   11835
      TabIndex        =   8
      Top             =   8520
      Width           =   11895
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
      Left            =   150
      TabIndex        =   5
      Top             =   90
      Width           =   3975
   End
   Begin VB.Image imgBorderRight 
      Height          =   8520
      Left            =   11925
      Stretch         =   -1  'True
      Top             =   390
      Width           =   75
   End
   Begin VB.Image imgTopbar 
      Height          =   375
      Left            =   0
      Top             =   0
      Width           =   12015
   End
   Begin VB.Image ImgBorderLeft 
      Height          =   8520
      Left            =   0
      Stretch         =   -1  'True
      Top             =   390
      Width           =   75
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
      TabIndex        =   7
      Top             =   855
      Width           =   3480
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
      TabIndex        =   6
      Top             =   450
      Width           =   3480
   End
End
Attribute VB_Name = "frmEMSM600"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit


Private Declare Function ReleaseCapture Lib "user32" () As Long
Private Declare Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal hwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, lParam As Any) As Long
Private Const HTCAPTION = 2
Private Const WM_NCLBUTTONDOWN = &HA1
Private Const MODULE_NAME = "frmEMSM600"

Private Sub cmdExit_Click()
    End
End Sub
Private Sub cmdLogout_Click()
    Call Openform_Child(frmEMSM600Menu, frmEMSM600.hwnd, True)
End Sub

Private Sub Form_Load()
   
   imgTopbar.Picture = LoadResPicture("TITLE_BAR", 0)
   ImgBorderLeft.Picture = LoadResPicture("VERTICLE_BAR", 0)
   ImgBorderRight.Picture = LoadResPicture("VERTICLE_BAR", 0)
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



