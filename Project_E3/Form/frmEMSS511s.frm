VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS511s 
   BackColor       =   &H00FFFFFF&
   Caption         =   "ค้นหารหัสเครื่องจักรกล"
   ClientHeight    =   4935
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5775
   LinkTopic       =   "Form1"
   ScaleHeight     =   4935
   ScaleWidth      =   5775
   StartUpPosition =   1  'CenterOwner
   Begin VB.ComboBox Combo1 
      Height          =   315
      ItemData        =   "frmEMSS511s.frx":0000
      Left            =   600
      List            =   "frmEMSS511s.frx":000A
      Style           =   2  'Dropdown List
      TabIndex        =   4
      Top             =   120
      Width           =   1575
   End
   Begin VB.CommandButton Command1 
      Caption         =   "ปิด"
      Height          =   300
      Left            =   4560
      TabIndex        =   2
      Top             =   4560
      Width           =   1100
   End
   Begin VB.CommandButton cmdAdd 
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
      ColumnsCount    =   2
      Column(1)       =   "frmEMSS511s.frx":002B
      Column(2)       =   "frmEMSS511s.frx":015B
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS511s.frx":025F
      FormatStyle(2)  =   "frmEMSS511s.frx":03BB
      FormatStyle(3)  =   "frmEMSS511s.frx":046B
      FormatStyle(4)  =   "frmEMSS511s.frx":051F
      FormatStyle(5)  =   "frmEMSS511s.frx":05F7
      FormatStyle(6)  =   "frmEMSS511s.frx":06AF
      ImageCount      =   0
      PrinterProperties=   "frmEMSS511s.frx":078F
   End
   Begin EMS.SmartTextBox SmartTextBox21 
      Height          =   315
      Left            =   2220
      TabIndex        =   3
      Top             =   120
      Width           =   2775
      _ExtentX        =   4895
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
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "เรียง"
      Height          =   195
      Left            =   180
      TabIndex        =   5
      Top             =   180
      Width           =   375
   End
End
Attribute VB_Name = "frmEMSS511s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdAdd_Click()
Me.Hide
Unload Me

End Sub

Private Sub Command1_Click()
Me.Hide
Unload Me

End Sub
