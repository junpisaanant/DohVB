VERSION 5.00
Begin VB.Form frmChangePassword 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "เปลี่ยนรหัสผ่าน"
   ClientHeight    =   2535
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4845
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2535
   ScaleWidth      =   4845
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton Command2 
      Appearance      =   0  'Flat
      Caption         =   "ยกเลิก"
      Height          =   360
      Left            =   2520
      MaskColor       =   &H80000012&
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   1845
      WhatsThisHelpID =   2
      Width           =   1170
   End
   Begin VB.CommandButton Command1 
      Appearance      =   0  'Flat
      Caption         =   "ตกลง"
      Height          =   360
      Left            =   1155
      MaskColor       =   &H80000012&
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   1845
      WhatsThisHelpID =   2
      Width           =   1170
   End
End
Attribute VB_Name = "frmChangePassword"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Command1_Click()
   Unload Me
End Sub

Private Sub Command2_Click()
   Unload Me
End Sub

Private Sub Form_Unload(Cancel As Integer)
   Set frmChangePassword = Nothing
End Sub


