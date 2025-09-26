VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS828 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาหมายเลขเครื่องจักรฯ"
   ClientHeight    =   3945
   ClientLeft      =   105
   ClientTop       =   675
   ClientWidth     =   6120
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3945
   ScaleWidth      =   6120
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox cboEng_id 
      Height          =   315
      ItemData        =   "frmEMSS828.frx":0000
      Left            =   705
      List            =   "frmEMSS828.frx":000A
      Style           =   2  'Dropdown List
      TabIndex        =   4
      Top             =   90
      Width           =   1920
   End
   Begin VB.TextBox txtChar 
      Height          =   330
      Left            =   2730
      TabIndex        =   3
      Top             =   90
      Width           =   3045
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   225
      TabIndex        =   1
      Top             =   3465
      Width           =   1230
   End
   Begin VB.CommandButton cmdEnd 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   4410
      TabIndex        =   0
      Top             =   3465
      Width           =   1230
   End
   Begin GridEX20.GridEX GridPolice 
      Height          =   2895
      Left            =   120
      TabIndex        =   2
      Top             =   495
      Width           =   5805
      _ExtentX        =   10239
      _ExtentY        =   5106
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      HideSelection   =   2
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      AllowEdit       =   0   'False
      BorderStyle     =   2
      GroupByBoxVisible=   0   'False
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   3
      Column(1)       =   "frmEMSS828.frx":003B
      Column(2)       =   "frmEMSS828.frx":017F
      Column(3)       =   "frmEMSS828.frx":02D7
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS828.frx":0427
      FormatStyle(2)  =   "frmEMSS828.frx":0583
      FormatStyle(3)  =   "frmEMSS828.frx":0633
      FormatStyle(4)  =   "frmEMSS828.frx":06E7
      FormatStyle(5)  =   "frmEMSS828.frx":07BF
      FormatStyle(6)  =   "frmEMSS828.frx":0877
      ImageCount      =   0
      PrinterProperties=   "frmEMSS828.frx":0957
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "เรียง"
      Height          =   195
      Left            =   270
      TabIndex        =   5
      Top             =   90
      Width           =   345
   End
End
Attribute VB_Name = "frmEMSS828"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS828"
Private Const SCREEN_ID = "EMSS828"
Private Const TITLE_NAME = "ค้นหาหมายเลขเครื่องจักรฯ"

Private Sub cmdChoose_Click()
   Unload Me
End Sub

Private Sub cmdEnd_Click()
   Unload frmEMSS828
End Sub

Private Sub Form_Activate()
   frmEMSS828.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
End Sub

Private Sub Form_Load()
'   frmMain.lblScreenName.Caption = TITLE_NAME
'   cmdDate.Picture = LoadResPicture("CALENDAR", 0) 'ใส่รูปให้ปฏิทิน
End Sub

Private Sub cmdAdd_Click()
'   Call SetButton(Add, frmEMSS828)
End Sub

Private Sub cmdCancel_Click()
'   Call SetButton(Initial, frmEMSS828)
End Sub

Private Sub cmdEdit_Click()
'   Call SetButton(Edit, frmEMSS828)
End Sub

Private Sub cmdExit_Click()
  Unload Me
End Sub

