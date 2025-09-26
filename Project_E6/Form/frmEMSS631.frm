VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS631 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   5925
   ClientLeft      =   105
   ClientTop       =   1905
   ClientWidth     =   9525
   LinkTopic       =   "Form3"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5925
   ScaleWidth      =   9525
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   5295
      Left            =   60
      TabIndex        =   11
      Top             =   60
      Width           =   9360
      Begin EMS.SmartTextBox SmartTextBox1 
         Height          =   315
         Left            =   2280
         TabIndex        =   12
         Top             =   225
         Width           =   2415
         _ExtentX        =   4260
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         FixLength       =   0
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
      Begin VB.CommandButton Command2 
         Caption         =   "เพิ่ม -->"
         Height          =   375
         Left            =   4065
         TabIndex        =   1
         Top             =   2460
         Width           =   1230
      End
      Begin VB.CommandButton Command3 
         Caption         =   "<-- ลด"
         Height          =   375
         Left            =   4065
         TabIndex        =   2
         Top             =   3000
         Width           =   1230
      End
      Begin GridEX20.GridEX GridPolice 
         Height          =   4170
         Left            =   120
         TabIndex        =   0
         Top             =   990
         Width           =   3855
         _ExtentX        =   6800
         _ExtentY        =   7355
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         TabKeyBehavior  =   1
         HideSelection   =   2
         HeaderStyle     =   3
         MethodHoldFields=   -1  'True
         AllowEdit       =   0   'False
         BorderStyle     =   3
         GroupByBoxVisible=   0   'False
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "frmEMSS631.frx":0000
         Column(2)       =   "frmEMSS631.frx":016C
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmEMSS631.frx":0298
         FormatStyle(2)  =   "frmEMSS631.frx":03F4
         FormatStyle(3)  =   "frmEMSS631.frx":04A4
         FormatStyle(4)  =   "frmEMSS631.frx":0558
         FormatStyle(5)  =   "frmEMSS631.frx":0630
         FormatStyle(6)  =   "frmEMSS631.frx":06E8
         ImageCount      =   0
         PrinterProperties=   "frmEMSS631.frx":07C8
      End
      Begin GridEX20.GridEX GridEX1 
         Height          =   4170
         Left            =   5370
         TabIndex        =   3
         Top             =   990
         Width           =   3855
         _ExtentX        =   6800
         _ExtentY        =   7355
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         TabKeyBehavior  =   1
         HideSelection   =   2
         HeaderStyle     =   3
         MethodHoldFields=   -1  'True
         AllowEdit       =   0   'False
         BorderStyle     =   3
         GroupByBoxVisible=   0   'False
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "frmEMSS631.frx":09A0
         Column(2)       =   "frmEMSS631.frx":0B0C
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmEMSS631.frx":0C38
         FormatStyle(2)  =   "frmEMSS631.frx":0D94
         FormatStyle(3)  =   "frmEMSS631.frx":0E44
         FormatStyle(4)  =   "frmEMSS631.frx":0EF8
         FormatStyle(5)  =   "frmEMSS631.frx":0FD0
         FormatStyle(6)  =   "frmEMSS631.frx":1088
         ImageCount      =   0
         PrinterProperties=   "frmEMSS631.frx":1168
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "เอกสารในการจัดทำใบขอซื้อ / ขอจ้าง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5880
         TabIndex        =   15
         Top             =   690
         Width           =   2535
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "เอกสารรอการจัดทำใบขอซื้อ / ขอจ้าง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   720
         TabIndex        =   14
         Top             =   690
         Width           =   2505
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ใบขอซื้อ / ขอจ้างเลขที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   720
         TabIndex        =   13
         Top             =   285
         Width           =   1515
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   8190
      TabIndex        =   5
      Top             =   5445
      Width           =   1230
   End
   Begin VB.CommandButton cmdConfirm 
      Caption         =   "ยืนยัน"
      Height          =   375
      Left            =   90
      TabIndex        =   4
      Top             =   5445
      Width           =   1230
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
      TabIndex        =   6
      Top             =   8280
      Width           =   12015
      Begin VB.PictureBox txtStaUser 
         BackColor       =   &H000000FF&
         Height          =   1000
         Left            =   0
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   10
         Top             =   0
         Width           =   1000
      End
      Begin VB.PictureBox txtDateTime 
         BackColor       =   &H000000FF&
         Height          =   1000
         Left            =   0
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   9
         Top             =   0
         Width           =   1000
      End
      Begin VB.PictureBox txtStaScreenNo 
         BackColor       =   &H000000FF&
         Height          =   1000
         Left            =   0
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   8
         Top             =   0
         Width           =   1000
      End
      Begin VB.PictureBox txtStaVersion 
         BackColor       =   &H000000FF&
         Height          =   1000
         Left            =   0
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   7
         Top             =   0
         Width           =   1000
      End
   End
End
Attribute VB_Name = "frmEMSS631"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public mLogin As Boolean
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS631"
Private Const FORM_TITLE = "ใบเบิกข้ามศูนย์เครื่องจักรกล"
Private Const SCREEN_ID = "EMSS631"

Private Sub cmdConfirm_Click()
   
   Me.Hide
   Unload Me

End Sub

Private Sub cmdExit_Click()
   
   Me.Hide
   Unload Me

End Sub

Private Sub Command2_Click()

End Sub

Private Sub Form_Load()

   Me.Caption = FORM_TITLE & " [" & SCREEN_ID & "]"
   
End Sub
