VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS819 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาครั้งที่/ปี"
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
   Begin VB.ComboBox Combo1 
      Appearance      =   0  'Flat
      Height          =   315
      ItemData        =   "frmEMSS819.frx":0000
      Left            =   3195
      List            =   "frmEMSS819.frx":000D
      TabIndex        =   4
      Top             =   90
      Width           =   960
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
      Column(1)       =   "frmEMSS819.frx":0020
      Column(2)       =   "frmEMSS819.frx":0164
      Column(3)       =   "frmEMSS819.frx":02B4
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS819.frx":03F4
      FormatStyle(2)  =   "frmEMSS819.frx":0550
      FormatStyle(3)  =   "frmEMSS819.frx":0600
      FormatStyle(4)  =   "frmEMSS819.frx":06B4
      FormatStyle(5)  =   "frmEMSS819.frx":078C
      FormatStyle(6)  =   "frmEMSS819.frx":0844
      ImageCount      =   0
      PrinterProperties=   "frmEMSS819.frx":0924
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "ประจำปีงบประมาณ"
      Height          =   195
      Left            =   1710
      TabIndex        =   3
      Top             =   150
      Width           =   1305
   End
End
Attribute VB_Name = "frmEMSS819"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS819"
Private Const SCREEN_ID = "EMSS819"
Private Const TITLE_NAME = "ค้นหาปี/ครั้งที่"

Private Sub cmdChoose_Click()
   Unload Me
End Sub

Private Sub cmdEnd_Click()
   Unload frmEMSS819
End Sub

Private Sub Form_Activate()
   frmEMSS819.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
End Sub

Private Sub Form_Load()
'   frmMain.lblScreenName.Caption = TITLE_NAME
'   cmdDate.Picture = LoadResPicture("CALENDAR", 0) 'ใส่รูปให้ปฏิทิน
End Sub

Private Sub cmdAdd_Click()
'   Call SetButton(Add, frmEMSS819)
End Sub

Private Sub cmdCancel_Click()
'   Call SetButton(Initial, frmEMSS819)
End Sub

Private Sub cmdEdit_Click()
'   Call SetButton(Edit, frmEMSS819)
End Sub

Private Sub cmdExit_Click()
  Unload Me
End Sub

