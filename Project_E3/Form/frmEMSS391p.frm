VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmEMSS391p 
   Caption         =   "บันทึกลงไฟล์"
   ClientHeight    =   1725
   ClientLeft      =   4005
   ClientTop       =   4380
   ClientWidth     =   5775
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   ScaleHeight     =   1725
   ScaleWidth      =   5775
   StartUpPosition =   1  'CenterOwner
   Begin MSComDlg.CommonDialog dlgPath 
      Left            =   120
      Top             =   1200
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.Frame fra1 
      Height          =   975
      Left            =   60
      TabIndex        =   0
      Top             =   240
      Width           =   5715
      Begin VB.CommandButton cmdPath 
         Caption         =   "..."
         Height          =   300
         Left            =   5280
         TabIndex        =   3
         Top             =   180
         Width           =   300
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ยกเลิก"
         Height          =   300
         Left            =   4500
         TabIndex        =   2
         Top             =   600
         Width           =   1100
      End
      Begin VB.CommandButton cmdSave 
         Caption         =   "บันทึก"
         Height          =   300
         Left            =   3300
         TabIndex        =   1
         Top             =   600
         Width           =   1100
      End
      Begin EMS.SmartTextBox txtPath 
         Height          =   315
         Left            =   900
         TabIndex        =   4
         Top             =   180
         Width           =   4335
         _ExtentX        =   7646
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "บันทึกเป็น"
         Height          =   375
         Left            =   60
         TabIndex        =   5
         Top             =   180
         Width           =   795
      End
   End
End
Attribute VB_Name = "frmEMSS391p"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdCancel_Click()
   Me.Hide
   Unload Me: frmMain.lblScreenName.Caption = "*" 'แก้ปัญหาเฉพาะหน้า Tab หาย
End Sub

Private Sub cmdPath_Click()
   dlgPath.InitDir = txtPath.Text
   dlgPath.ShowSave
   If dlgPath.FileName = "" Then
   Else
      txtPath.Text = dlgPath.FileName
   End If
End Sub

Private Sub cmdSave_Click()
   Me.Hide
   Unload Me: frmMain.lblScreenName.Caption = "*" 'แก้ปัญหาเฉพาะหน้า Tab หาย
End Sub

Private Sub Form_Load()
   txtPath.Text = App.Path
End Sub
