VERSION 5.00
Begin VB.Form frmThaiCut 
   Caption         =   "frmThaiCut"
   ClientHeight    =   990
   ClientLeft      =   2085
   ClientTop       =   1845
   ClientWidth     =   1560
   Icon            =   "frmThaiCut.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   990
   ScaleWidth      =   1560
   Begin VB.TextBox Text1 
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "AngsanaUPC"
         Size            =   12
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1005
      Left            =   0
      MultiLine       =   -1  'True
      TabIndex        =   0
      Text            =   "frmThaiCut.frx":1272
      Top             =   0
      Width           =   428
   End
End
Attribute VB_Name = "frmThaiCut"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub Form_Unload(Cancel As Integer)
   Set frmThaiCut = Nothing
End Sub
