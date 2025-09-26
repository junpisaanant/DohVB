VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS846 
   Appearance      =   0  'Flat
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "กำหนดครั้งที่พิจจารณาเสนออนุมัติ"
   ClientHeight    =   7095
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   15240
   LinkTopic       =   "Form1"
   ScaleHeight     =   7095
   ScaleWidth      =   15240
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fraButtom 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame4"
      Height          =   510
      Left            =   45
      TabIndex        =   3
      Top             =   6615
      Width           =   11445
      Begin VB.CommandButton cmdPrint 
         Caption         =   "พิมพ์"
         Height          =   375
         Left            =   8685
         TabIndex        =   11
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   4380
         TabIndex        =   10
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ยกเลิก"
         Height          =   375
         Left            =   10125
         TabIndex        =   9
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdSave 
         Caption         =   "บันทึก"
         Height          =   375
         Left            =   8685
         TabIndex        =   8
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "ลบ"
         Height          =   375
         Left            =   2880
         TabIndex        =   7
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdEdit 
         Caption         =   "แก้ไข"
         Height          =   375
         Left            =   1440
         TabIndex        =   6
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdAdd 
         Caption         =   "เพิ่ม"
         Height          =   375
         Left            =   0
         TabIndex        =   5
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "ออก"
         Height          =   375
         Left            =   10080
         TabIndex        =   4
         Top             =   45
         Width           =   1335
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6585
      Left            =   45
      TabIndex        =   0
      Top             =   0
      Width           =   11550
      Begin VB.Frame Frame2 
         BackColor       =   &H00D1F1F0&
         Height          =   1095
         Left            =   180
         TabIndex        =   12
         Top             =   5400
         Width           =   11175
         Begin VB.CheckBox Check1 
            BackColor       =   &H00D1F1F0&
            Caption         =   "ใช้"
            Height          =   240
            Left            =   8235
            TabIndex        =   17
            Top             =   270
            Width           =   555
         End
         Begin EMS.SmartTextBox SmartTextBox2 
            Height          =   315
            Left            =   4050
            TabIndex        =   13
            Top             =   630
            Width           =   4110
            _extentx        =   7250
            _extenty        =   556
            alignment       =   2
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            maxvalue        =   0
            maxlength       =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            fixlength       =   0
            textfont        =   "frmEMSS846.frx":0000
         End
         Begin EMS.SmartTextBox SmartTextBox1 
            Height          =   315
            Left            =   4050
            TabIndex        =   15
            Top             =   225
            Width           =   4110
            _extentx        =   7250
            _extenty        =   556
            alignment       =   2
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            maxvalue        =   0
            maxlength       =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            fixlength       =   0
            textfont        =   "frmEMSS846.frx":002C
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "เหตุผลการระงับ :  "
            ForeColor       =   &H00C00000&
            Height          =   330
            Index           =   1
            Left            =   2520
            TabIndex        =   16
            Top             =   315
            Width           =   1500
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเหตุ :  "
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   2
            Left            =   2520
            TabIndex        =   14
            Top             =   675
            Width           =   1500
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   5550
         Left            =   135
         TabIndex        =   1
         Top             =   180
         Width           =   11310
         Begin GridEX20.GridEX GridEX1 
            Height          =   5055
            Left            =   45
            TabIndex        =   2
            Top             =   90
            Width           =   11175
            _ExtentX        =   19711
            _ExtentY        =   8916
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            HeaderStyle     =   3
            MethodHoldFields=   -1  'True
            AllowEdit       =   0   'False
            BorderStyle     =   3
            GroupByBoxVisible=   0   'False
            RowHeaders      =   -1  'True
            DataMode        =   99
            ColumnHeaderHeight=   285
            IntProp1        =   0
            IntProp2        =   0
            IntProp7        =   0
            FormatStylesCount=   6
            FormatStyle(1)  =   "frmEMSS846.frx":0058
            FormatStyle(2)  =   "frmEMSS846.frx":01B4
            FormatStyle(3)  =   "frmEMSS846.frx":0264
            FormatStyle(4)  =   "frmEMSS846.frx":0318
            FormatStyle(5)  =   "frmEMSS846.frx":03F0
            FormatStyle(6)  =   "frmEMSS846.frx":04A8
            ImageCount      =   0
            PrinterProperties=   "frmEMSS846.frx":0588
         End
      End
   End
End
Attribute VB_Name = "frmEMSS846"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS846"
Private Const SCREEN_ID = "EMSS846"
Private Const TITLE_NAME = "ข้อมูลเหตุผลการระงับ"

Dim mavarData() As Variant
Dim mRowCount As Long


Private Sub cmdAdd_Click()
   Call bSetUI(Add)
   
End Sub

Private Sub cmdCancel_Click()
   Call bSetUI(Initial)
End Sub

Private Sub cmdEdit_Click()
   Call bSetUI(Edit)
End Sub

Private Sub cmdExit_Click()
    Unload frmEMSS846
    Set frmEMSS846 = Nothing
End Sub

Private Sub cmdSave_Click()
   Call bSetUI(Initial)
End Sub

Private Sub Form_Activate()
    frmMain.lblScreenName.Caption = TITLE_NAME
    frmMain.cStatusBar1.FormNo = SCREEN_ID
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Set frmEMSS846 = Nothing
End Sub

Private Sub Form_Load()
   
   Call InitialGrid
   Call bSetUI(Initial)
   Frame2.BackColor = COLOR_TAB_PANEL
   Check1.BackColor = COLOR_TAB_PANEL
End Sub
Private Sub InitialGrid()
Dim i As Long
Dim j As Long
Dim nRows As Long

'GridEX1.เครื่องตัดหญ้าแบบสะพาย
Dim colNew As JSColumn
Dim fmtCon As JSFmtCondition


'col1
   Set colNew = GridEX1.Columns.Add("ลำดับที่", jgexText, , "ลำดับที่")
   colNew.Width = 700
   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
   
'col2
   Set colNew = GridEX1.Columns.Add("รหัส", jgexText, , "")
   colNew.Width = 800
   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
   
  'col3
   Set colNew = GridEX1.Columns.Add("เหตุผลการระงับ", jgexText, , "")
   colNew.Width = 1800
   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
   
'col4
   Set colNew = GridEX1.Columns.Add("หมายเหตุ", jgexText, , "หมายเหตุ")
   colNew.Width = 2900
   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignLeft
   
'col5
   Set colNew = GridEX1.Columns.Add("ผู้บันทึก", jgexText, , "ผู้บันทึก")
   colNew.Width = 1700
   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignLeft
   
'col6
   Set colNew = GridEX1.Columns.Add("วันที่บันทึก", jgexText, , "วันที่บันทึก")
   colNew.Width = 1700
   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
   

   
    mRowCount = 20
    ReDim mavarData(1 To 6, 1 To mRowCount)
    'Filling the dataset
'   mavarData(1, 1) = "1": mavarData(2, 1) = "2545": mavarData(3, 1) = "250.5": mavarData(4, 1) = "": mavarData(5, 1) = "User ID.": mavarData(6, 1) = "31/12/2542" ': mavarData(7, 1) = "": mavarData(8, 1) = "เจ้าหน้าที่สำนักเครื่องกลฯ": mavarData(9, 1) = "31/12/2546"
'   mavarData(1, 2) = "2": mavarData(2, 2) = "2544": mavarData(3, 2) = " 300.5": mavarData(4, 2) = "": mavarData(5, 2) = "User ID.": mavarData(6, 2) = "31/12/2542" ': mavarData(7, 2) = "": mavarData(8, 2) = "เจ้าหน้าที่สำนักเครื่องกลฯ": mavarData(9, 2) = "31/12/2546"
'   mavarData(1, 3) = "3": mavarData(2, 3) = "2543": mavarData(3, 3) = " 450.5": mavarData(4, 3) = "": mavarData(5, 3) = "User ID.": mavarData(6, 3) = "31/12/2543" ': mavarData(7, 3) = "": mavarData(8, 3) = "เจ้าหน้าที่สำนักเครื่องกลฯ": mavarData(9, 3) = "31/12/2546"
'   mavarData(1, 4) = "4": mavarData(2, 4) = "2542": mavarData(3, 4) = " 475.0": mavarData(4, 4) = "": mavarData(5, 4) = "User ID.": mavarData(6, 4) = "31/12/2543" ': mavarData(7, 4) = "": mavarData(8, 4) = "เจ้าหน้าที่สำนักเครื่องกลฯ": mavarData(9, 4) = "31/12/2546"
'   GridEX1.ItemCount = mRowCount
End Sub

Private Sub GridEX1_UnboundReadData(ByVal RowIndex As Long, ByVal Bookmark As Variant, ByVal Values As GridEX20.JSRowData)
   
   Values(1) = mavarData(1, RowIndex)
   Values(2) = mavarData(2, RowIndex)
   Values(3) = mavarData(3, RowIndex)
   Values(4) = mavarData(4, RowIndex)
   Values(5) = mavarData(5, RowIndex)
   Values(6) = mavarData(6, RowIndex)
'   Values(7) = mavarData(7, RowIndex)   พิจารณาอนุมัติ
'   Values(8) = mavarData(8, RowIndex)
'   Values(9) = mavarData(9, RowIndex)
End Sub

Private Function bSetUI(enScrMode As Enum_ScrMode) As Boolean
On Error GoTo ErrHandle
   Select Case enScrMode
      Case Enum_ScrMode.Initial
         cmdAdd.enabled = True
         cmdEdit.enabled = True
         cmdAdd.Visible = True
         cmdEdit.Visible = True
         cmdDelete.Visible = True
         cmdSearch.Visible = False
         cmdPrint.Visible = True
         cmdSave.Visible = False
         cmdCancel.Visible = False
         cmdExit.Visible = True
      Case Enum_ScrMode.Add
         cmdAdd.enabled = False
         cmdEdit.Visible = False
         cmdDelete.Visible = False
         cmdSearch.Visible = False
         cmdPrint.Visible = False
         cmdSave.Visible = True
         cmdCancel.Visible = True
         cmdExit.Visible = False
      Case Enum_ScrMode.Edit
         cmdAdd.Visible = False
         cmdEdit.enabled = False
         cmdDelete.Visible = False
         cmdSearch.Visible = False
         cmdPrint.Visible = False
         cmdSave.Visible = True
         cmdCancel.Visible = True
         cmdExit.Visible = False
   End Select
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "bSetUI")
   Err.Raise gErrhandler.LastErrNo, "bSetUI", gErrhandler.LastErrMsg
End Function

