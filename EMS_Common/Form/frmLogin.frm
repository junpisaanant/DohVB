VERSION 5.00
Begin VB.Form frmLogin 
   BorderStyle     =   0  'None
   ClientHeight    =   6825
   ClientLeft      =   60
   ClientTop       =   1575
   ClientWidth     =   11880
   Icon            =   "frmLogin.frx":0000
   LinkTopic       =   "Form3"
   ScaleHeight     =   6825
   ScaleWidth      =   11880
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame1 
      Height          =   6675
      Left            =   120
      TabIndex        =   5
      Top             =   60
      Width           =   11715
      Begin VB.CommandButton Command1 
         Caption         =   "ล้าง"
         Height          =   435
         Left            =   7680
         TabIndex        =   8
         Top             =   5580
         Width           =   1155
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "จบโปรแกรม"
         Height          =   435
         Left            =   10020
         TabIndex        =   7
         Top             =   5580
         Width           =   1155
      End
      Begin VB.CommandButton cmdLogin 
         Caption         =   "ตกลง"
         Height          =   435
         Left            =   6360
         TabIndex        =   6
         Top             =   5580
         Width           =   1155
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
Attribute VB_Name = "frmLogin"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public mLogin As Boolean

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

