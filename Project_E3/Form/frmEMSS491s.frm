VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS491s 
   BackColor       =   &H00FFFFFF&
   Caption         =   "ค้นหาบันทึกโอนให้หน่วยงานอื่นซ่อมชั่วคราว"
   ClientHeight    =   4935
   ClientLeft      =   4020
   ClientTop       =   3570
   ClientWidth     =   5775
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   ScaleHeight     =   4935
   ScaleWidth      =   5775
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   300
      Left            =   4560
      TabIndex        =   5
      Top             =   60
      Width           =   1100
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   300
      Left            =   4560
      TabIndex        =   2
      Top             =   4560
      Width           =   1100
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   300
      Left            =   120
      TabIndex        =   1
      Top             =   4560
      Width           =   1100
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   3975
      Left            =   120
      TabIndex        =   0
      Top             =   480
      Width           =   5565
      _ExtentX        =   9816
      _ExtentY        =   7011
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      MethodHoldFields=   -1  'True
      AllowColumnDrag =   0   'False
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   3
      Column(1)       =   "frmEMSS491s.frx":0000
      Column(2)       =   "frmEMSS491s.frx":011C
      Column(3)       =   "frmEMSS491s.frx":0238
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS491s.frx":0338
      FormatStyle(2)  =   "frmEMSS491s.frx":0494
      FormatStyle(3)  =   "frmEMSS491s.frx":0544
      FormatStyle(4)  =   "frmEMSS491s.frx":05F8
      FormatStyle(5)  =   "frmEMSS491s.frx":06D0
      FormatStyle(6)  =   "frmEMSS491s.frx":0788
      ImageCount      =   0
      PrinterProperties=   "frmEMSS491s.frx":0868
   End
   Begin EMS.SmartTextBox SmartTextBox21 
      Height          =   315
      Left            =   2580
      TabIndex        =   3
      Top             =   60
      Width           =   495
      _ExtentX        =   873
      _ExtentY        =   556
      BorderStyle     =   0
      BorderColor     =   0
      DisableBackColor=   14936298
      DisableForeColor=   0
      MaxValue        =   0
      MaxLength       =   4
      ScrollBars      =   0
      TabOnEnter      =   0   'False
      Text            =   "2546"
      ForeColor       =   -2147483630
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
   Begin VB.Label Label8 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "ปี"
      Height          =   255
      Left            =   2040
      TabIndex        =   4
      Top             =   60
      Width           =   435
   End
End
Attribute VB_Name = "frmEMSS491s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdClose_Click()
Me.Hide
Unload Me
End Sub

Private Sub cmdSelect_Click()
Me.Hide
Unload Me

End Sub
