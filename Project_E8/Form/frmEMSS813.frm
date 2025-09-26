VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS813 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาเลขที่ จน."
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
   Begin VB.TextBox txtChar 
      Height          =   330
      Left            =   2775
      TabIndex        =   4
      Top             =   90
      Width           =   3045
   End
   Begin VB.ComboBox cboEng_id 
      Height          =   315
      ItemData        =   "frmEMSS813.frx":0000
      Left            =   750
      List            =   "frmEMSS813.frx":000A
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   90
      Width           =   1920
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   360
      TabIndex        =   1
      Top             =   3465
      Width           =   1230
   End
   Begin VB.CommandButton cmdEnd 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   4440
      TabIndex        =   0
      Top             =   3465
      Width           =   1230
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   2895
      Left            =   180
      TabIndex        =   2
      Top             =   495
      Width           =   5760
      _ExtentX        =   10160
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
      Column(1)       =   "frmEMSS813.frx":0036
      Column(2)       =   "frmEMSS813.frx":017A
      Column(3)       =   "frmEMSS813.frx":02D6
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS813.frx":041A
      FormatStyle(2)  =   "frmEMSS813.frx":0576
      FormatStyle(3)  =   "frmEMSS813.frx":0626
      FormatStyle(4)  =   "frmEMSS813.frx":06DA
      FormatStyle(5)  =   "frmEMSS813.frx":07B2
      FormatStyle(6)  =   "frmEMSS813.frx":086A
      ImageCount      =   0
      PrinterProperties=   "frmEMSS813.frx":094A
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "เรียง"
      Height          =   195
      Left            =   315
      TabIndex        =   5
      Top             =   90
      Width           =   345
   End
End
Attribute VB_Name = "frmEMSS813"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS813"
Private Const SCREEN_ID = "EMSS813"
Private Const TITLE_NAME = "ค้นหาเลขที่ จน1."

Dim mavarData() As Variant
Dim mRowCount As Long
Private mFrmCaption As String

Public Property Let FrmCaption(pData As String)
   mFrmCaption = pData
End Property

Private Sub cmdChoose_Click()
   Unload Me
End Sub

Private Sub cmdEnd_Click()
   Unload frmEMSS813 '
End Sub

Private Sub Form_Activate()
   frmEMSS813.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
End Sub

Private Sub Form_Load()
'   frmMain.lblScreenName.Caption = TITLE_NAME
'   cmdDate.Picture = LoadResPicture("CALENDAR", 0) 'ใส่รูปให้ปฏิทิน
   frmEMSS813.Caption = mFrmCaption

   mRowCount = 7
    ReDim mavarData(1 To 3, 1 To mRowCount)
    'Filling the dataset
   mavarData(1, 1) = "1": mavarData(2, 1) = "00001": mavarData(3, 1) = "21/11/2546"
   mavarData(1, 2) = "2": mavarData(2, 2) = "00002": mavarData(3, 2) = "22/11/2546"
   GridEX1.ItemCount = mRowCount
End Sub

Private Sub cmdAdd_Click()
  ' Call SetButton(Add, frmEMSS813)
End Sub

Private Sub cmdCancel_Click()
   'Call SetButton(Initial, frmEMSS813)
End Sub

Private Sub cmdEdit_Click()
   'Call SetButton(Edit, frmEMSS813)
End Sub

Private Sub cmdExit_Click()
  Unload Me
End Sub

Private Sub GridEX1_UnboundReadData(ByVal RowIndex As Long, ByVal Bookmark As Variant, ByVal Values As GridEX20.JSRowData)
   Values(1) = mavarData(1, RowIndex)
   Values(2) = mavarData(2, RowIndex)
   Values(3) = mavarData(3, RowIndex)
End Sub
