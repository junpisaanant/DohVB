VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS367 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "เพิ่มรายการคืนน้ำมันหล่อลื่น"
   ClientHeight    =   5925
   ClientLeft      =   2985
   ClientTop       =   2220
   ClientWidth     =   10380
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5925
   ScaleWidth      =   10380
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame fraDetail 
      BackColor       =   &H00FFFFFF&
      Height          =   1755
      Left            =   120
      TabIndex        =   3
      Top             =   3600
      Width           =   10140
      Begin VB.CommandButton cmdPart 
         Caption         =   "..."
         Height          =   300
         Left            =   2565
         TabIndex        =   6
         Top             =   600
         Width           =   315
      End
      Begin EMS.SmartTextBox txtMakeCode 
         Height          =   315
         Left            =   1320
         TabIndex        =   4
         Top             =   240
         Width           =   1215
         _ExtentX        =   2143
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
      Begin EMS.SmartTextBox txtPartCode 
         Height          =   315
         Left            =   1320
         TabIndex        =   9
         Top             =   600
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin EMS.SmartTextBox txtPartName 
         Height          =   315
         Left            =   2910
         TabIndex        =   10
         Top             =   600
         Width           =   4515
         _ExtentX        =   7964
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
      Begin EMS.SmartTextBox txtUnitPrice 
         Height          =   315
         Left            =   3720
         TabIndex        =   12
         Top             =   960
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin EMS.SmartTextBox txtReturnQuantity 
         Height          =   315
         Left            =   6240
         TabIndex        =   14
         Top             =   960
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin EMS.SmartTextBox txtMakeName 
         Height          =   315
         Left            =   2580
         TabIndex        =   15
         Top             =   240
         Width           =   4515
         _ExtentX        =   7964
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
      Begin EMS.SmartTextBox txtUnitName 
         Height          =   315
         Left            =   1320
         TabIndex        =   16
         Top             =   960
         Width           =   1215
         _ExtentX        =   2143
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
      Begin VB.Label lblMapping 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   6300
         TabIndex        =   17
         Top             =   1380
         Width           =   45
      End
      Begin VB.Label lblReturnQuantity 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "จำนวนที่คืน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   5340
         TabIndex        =   13
         Top             =   960
         Width           =   825
      End
      Begin VB.Label lblUnitPrice 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "ราคาต่อหน่วย"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   2700
         TabIndex        =   11
         Top             =   960
         Width           =   960
      End
      Begin VB.Label lblUnitName 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "หน่วยนับ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   615
         TabIndex        =   8
         Top             =   960
         Width           =   645
      End
      Begin VB.Label lblPart 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเลขพัสดุ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   270
         TabIndex        =   7
         Top             =   600
         Width           =   960
      End
      Begin VB.Label lblMake 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสยี่ห้อ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   675
         TabIndex        =   5
         Top             =   240
         Width           =   585
      End
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "ตกลง"
      Height          =   375
      Left            =   60
      TabIndex        =   1
      Top             =   5445
      Width           =   1230
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   9000
      TabIndex        =   2
      Top             =   5445
      Width           =   1230
   End
   Begin GridEX20.GridEX grdData 
      Height          =   3420
      Left            =   90
      TabIndex        =   0
      Top             =   120
      Width           =   10155
      _ExtentX        =   17912
      _ExtentY        =   6033
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      HideSelection   =   2
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      AllowColumnDrag =   0   'False
      AllowEdit       =   0   'False
      BorderStyle     =   2
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmEMSS367.frx":0000
      FormatStyle(2)  =   "frmEMSS367.frx":015C
      FormatStyle(3)  =   "frmEMSS367.frx":020C
      FormatStyle(4)  =   "frmEMSS367.frx":02C0
      FormatStyle(5)  =   "frmEMSS367.frx":0398
      FormatStyle(6)  =   "frmEMSS367.frx":0450
      FormatStyle(7)  =   "frmEMSS367.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmEMSS367.frx":0550
   End
End
Attribute VB_Name = "frmEMSS367"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS367"
Private Const TITLE_NAME = "เพิ่มรายการคืนน้ำมันหล่อลื่น"
Private Const SCREEN_ID = "EMSS367"

Private Const CONST_COL_COUNT = 24

Private Const CONST_PETROL_GRADE_GROUP = 0
Private Const CONST_PETROL_GRADE_CODE = 1
Private Const CONST_PETROL_GRADE_DESC = 2
Private Const CONST_REC_TRANS_DATETIME = 3
Private Const CONST_REF_DOC_RECEIVE = 4
Private Const CONST_UNIT_SHORT_NAME = 5
Private Const CONST_UNIT_PRICE = 6
Private Const CONST_REC_QUANTITY = 7
Private Const CONST_PETROL_TRANS_REC_ID = 8
Private Const CONST_PETROL_GRADE_ID = 9
Private Const CONST_UNIT_ID = 10
Private Const CONST_PETROL_REQ_ID = 11
Private Const CONST_RETURN_PART_ID = 12
Private Const CONST_RETURN_PART_CODE = 13
Private Const CONST_RETURN_PART_NAME = 14
Private Const CONST_RETURN_MAKE_ID = 15
Private Const CONST_RETURN_MAKE_CODE = 16
Private Const CONST_RETURN_MAKE_NAME = 17
Private Const CONST_RETURN_UNIT_ID = 18
Private Const CONST_RETURN_UNIT_NAME = 19
Private Const CONST_RETURN_UNIT_PRICE = 20
Private Const CONST_RETURN_QUANTITY = 21
Private Const CONST_MAP_QTY = 22
Private Const CONST_RETURN_PART_MAP_QTY = 23

Private Const CONST_M_PART_CODE = 0
Private Const CONST_M_PART_NAME = 1
Private Const CONST_M_PART_TYPE_NAME = 2
Private Const CONST_M_UNIT_SHORT_NAME = 3
Private Const CONST_M_MAKE_CODE = 4
Private Const CONST_M_MAKE_NAME = 5
Private Const CONST_M_PART_MODEL = 6
Private Const CONST_M_MAP_QTY = 7
Private Const CONST_M_COMPARE_UNIT_DESC = 8
Private Const CONST_M_PART_ID = 9
Private Const CONST_M_PART_TYPE_CODE = 10
Private Const CONST_M_UNIT_CODE = 11
Private Const CONST_M_PETROL_GRADE_ID = 12

Private mCArray As CGrdArray
Private mCGridEX As CGridEX

Private mPetrolControlID As String
Private mFlagSelected As Boolean
Private mFlagProcessByUser As Boolean
Private mFlagMakeCodeOK As Boolean
Private mFlagPartCodeOK As Boolean
Private mMakeID As String
Private mPartID As String
Private mMapQTY As String

'###############################################
'##                                              Property                                                    ##
'###############################################

Public Property Let PetrolControlID(ID As String)
   mPetrolControlID = ID
End Property

Public Property Get Selected() As Boolean
   Selected = mFlagSelected
End Property

Public Property Get GrdArray() As CGrdArray
   Set GrdArray = mCArray
End Property

'###############################################
'##                                          Form Event                                                  ##
'###############################################

Private Sub Form_Load()
On Error GoTo ErrHandle

   Set mLock = New clsLockUI
   Call mLock.init(Me)
   Call InitForm_Style(Me, True, True)
   
   Call initGrid
   Call InitData
   Call SetTabIndex
   Call SetInitControlProperty

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

'   Set mCArray = Nothing
   Set mCGridEX = Nothing

   Set mLock = Nothing
   Screen.MousePointer = vbDefault
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'###############################################
'##                                Command Button Event                                    ##
'###############################################

Private Sub cmdPart_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmEMSS374
   
   Set frm = New frmEMSS374
   frm.PetrolGradeID = mCArray(grdData.row, CONST_PETROL_GRADE_ID)
   Load frm
   frm.show vbModal, Me
   
   If Not frm.Selected Then
      GoTo BEFORE_EXIT
   End If

   mPartID = frm.DataM(CONST_M_PART_ID)
   txtPartCode.Text = frm.DataM(CONST_M_PART_CODE)
   txtPartName.Text = frm.DataM(CONST_M_PART_NAME)
   txtMakeCode.Text = frm.DataM(CONST_M_MAKE_CODE)
   txtMakeName.Text = frm.DataM(CONST_M_MAKE_NAME)
   txtUnitName.Text = frm.DataM(CONST_M_UNIT_SHORT_NAME)
   mMapQTY = frm.DataM(CONST_M_MAP_QTY)
   
   mFlagPartCodeOK = True
   
BEFORE_EXIT:
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPart_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdChoose_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim i As Integer
   
   If Not ValidateData Then
      GoTo BEFORE_EXIT
   End If
   
   mCArray(grdData.row, CONST_RETURN_MAKE_ID) = mMakeID
   mCArray(grdData.row, CONST_RETURN_MAKE_CODE) = txtMakeCode.Text
   mCArray(grdData.row, CONST_RETURN_MAKE_NAME) = txtMakeName.Text
   mCArray(grdData.row, CONST_RETURN_PART_ID) = mPartID
   mCArray(grdData.row, CONST_RETURN_PART_CODE) = txtPartCode.Text
   mCArray(grdData.row, CONST_RETURN_PART_NAME) = txtPartName.Text
   mCArray(grdData.row, CONST_RETURN_UNIT_NAME) = txtUnitName.Text
   mCArray(grdData.row, CONST_RETURN_UNIT_PRICE) = txtUnitPrice.Text
   mCArray(grdData.row, CONST_RETURN_QUANTITY) = txtReturnQuantity.Text
   mCArray(grdData.row, CONST_MAP_QTY) = mMapQTY
   
   For i = mCArray.ItemCount To 1 Step -1
      If i <> grdData.row Then
         mCArray.Remove (i)
      End If
   Next i
   
   mFlagSelected = True
   Unload Me
    
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClose_Click()
On Error GoTo ErrHandle
   
   mFlagSelected = False
   Unload Me
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'###############################################
'##                                     Common Event                                               ##
'###############################################

Private Sub grdData_SelectionChange()
On Error GoTo ErrHandle
   
   Dim i As Integer
   
   i = grdData.row
   If i <= 0 Then
      GoTo BEFORE_EXIT
   End If
   
   mMakeID = mCArray(i, CONST_RETURN_MAKE_ID)
   txtMakeCode.Text = mCArray(i, CONST_RETURN_MAKE_CODE)
   txtMakeName.Text = mCArray(i, CONST_RETURN_MAKE_NAME)
   mPartID = mCArray(i, CONST_RETURN_PART_ID)
   txtPartCode.Text = mCArray(i, CONST_RETURN_PART_CODE)
   txtPartName.Text = mCArray(i, CONST_RETURN_PART_NAME)
   txtUnitName.Text = mCArray(i, CONST_RETURN_UNIT_NAME)
   txtUnitPrice.Text = Format_Number(mCArray(i, CONST_RETURN_UNIT_PRICE))
   txtReturnQuantity.Text = Format_Number(mCArray(i, CONST_RETURN_QUANTITY), 0)
   mMapQTY = mCArray(i, CONST_MAP_QTY)
   
   Call CalculateMapping

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_SelectionChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPartCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   
   mFlagProcessByUser = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPartCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPartCode_Change()
On Error GoTo ErrHandle

   If Not mFlagProcessByUser Or Not mFlagPartCodeOK Then
      GoTo BEFORE_EXIT
   End If
   
   mPartID = ""
   mMakeID = ""
   txtMakeCode.Text = ""
   txtMakeName.Text = ""
   txtPartCode.Text = ""
   txtPartName.Text = ""
   txtUnitName.Text = ""
   
   mFlagPartCodeOK = False

BEFORE_EXIT:
   mFlagProcessByUser = False
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPartCode_Change")
   err.Raise gErrhandler.LastErrNo, "txtPartCode_Change", gErrhandler.LastErrMsg
End Sub

Private Sub txtReturnQuantity_Change()
On Error GoTo ErrHandle
   
   Call CalculateMapping
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtReturnQuantity_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'###############################################
'##                                         Sub & Function                                            ##
'###############################################

Private Sub InitData()
On Error GoTo ErrHandle
   
   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"
   
   cmdChoose.Enabled = False
   Screen.MousePointer = vbDefault
   
   Call ListPetrolForReturn
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitData")
   err.Raise gErrhandler.LastErrNo, "InitData", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle

   Dim index As Integer
   
   index = 0
   grdData.TabIndex = index
   index = index + 1
   txtMakeCode.TabIndex = index
   index = index + 1
   txtPartCode.TabIndex = index
   index = index + 1
   txtUnitPrice.TabIndex = index
   index = index + 1
   txtReturnQuantity.TabIndex = index
   index = index + 1
   cmdChoose.TabIndex = index
   index = index + 1
   cmdClose.TabIndex = index

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub SetInitControlProperty()
On Error GoTo ErrHandle

   txtMakeCode.MaxLength = 10
   txtPartCode.MaxLength = 20
   txtUnitPrice.MaxValue = 100000000000000#
   txtUnitPrice.alignment = vbRightJustify
   txtUnitPrice.InputStyle = eCurrency
   txtReturnQuantity.MaxValue = 999999
   txtReturnQuantity.alignment = vbRightJustify
   txtReturnQuantity.InputStyle = eNumberHasComma

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetInitControlProperty")
   err.Raise gErrhandler.LastErrNo, "SetInitControlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   
   Set mCGridEX = New CGridEX
   Set mCArray = New CGrdArray
   
   Call Grid_Init_Default(grdData, True, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "กลุ่มน้ำมัน", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสชนิดน้ำมัน", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อชนิดน้ำมัน", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่บันทึก", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสารอ้างอิง", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาต่อหน่วย", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยอดคงเหลือ", 3, jgexAlignRight)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PETROL_TRANS_REC_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PETROL_GRADE_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UNIT_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PETROL_REQ_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "RETURN_PART_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "RETURN_PART_CODE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "RETURN_PART_NAME", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "RETURN_MAKE_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "RETURN_MAKE_CODE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "RETURN_MAKE_NAME", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "RETURN_UNIT_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "RETURN_UNIT_NAME", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "RETURN_UNIT_PRICE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "RETURN_QUANTITY", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "MAP_QTY", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "RETURN_PART_MAP_QTY", 0, jgexAlignCenter, , , False)

   m_TotalWidth = 19
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)

   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)
   Call mCGridEX.Rebind
     
   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True

BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
    err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle

   Dim obj As control
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
      If TypeOf obj Is MaskEdBox Then
         If obj.Text <> gConstMskDate Then
            obj.Text = gConstMskDate
         End If
      End If
   Next

   cmdChoose.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ListPetrolForReturn() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   
   Dim pData() As String
   Dim cls As clsPipeData

   ListPetrolForReturn = False
   
   strServiceName = "E3_LstPetrolForReturn"
   
   mCArray.Clear
   mCGridEX.Rebind

   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   'Add Var
   If Not SASDAddVar(gSASc, lngSin, "PETROL_CONTROL_ID", Trim$(mPetrolControlID)) Then
      GoTo BEFORE_EXIT
   End If

   'Call Service
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_List(gSASc, lngSout, lngRetCode, strRetMsg, False) Then
      GoTo BEFORE_EXIT
   End If
   
   If lngRetCode <> RET_OK Then
      GoTo BEFORE_EXIT
   End If
   
   lngRowCount = val(gSASc.SASDGetValue(lngSout, "ROW_COUNT"))
   lngColCount = val(gSASc.SASDGetValue(lngSout, "COL_COUNT"))
   ReDim pData(CONST_COL_COUNT - 1) As String
   
   Set cls = New clsPipeData
   
   With cls
      If Not .init(gSASc, ColumnPipe, lngRowCount, CONST_COL_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If

      Call .SetValue(CONST_PETROL_GRADE_GROUP, "GROUP_SHORT_NAME")
      Call .SetValue(CONST_PETROL_GRADE_CODE, "PETROL_GRADE_CODE")
      Call .SetValue(CONST_PETROL_GRADE_DESC, "PETROL_GRADE_DESC")
      Call .SetValue(CONST_REC_TRANS_DATETIME, "REC_TRANS_DATETIME")
      Call .SetValue(CONST_REF_DOC_RECEIVE, "REF_DOC_RECEIVE")
      Call .SetValue(CONST_UNIT_SHORT_NAME, "UNIT_SHORT_NAME")
      Call .SetValue(CONST_UNIT_PRICE, "UNIT_PRICE")
      Call .SetValue(CONST_REC_QUANTITY, "REC_QUANTITY")
      Call .SetValue(CONST_PETROL_TRANS_REC_ID, "PETROL_TRANS_REC_ID")
      Call .SetValue(CONST_PETROL_GRADE_ID, "PETROL_GRADE_ID")
      Call .SetValue(CONST_UNIT_ID, "UNIT_ID")
      Call .SetValue(CONST_PETROL_REQ_ID, "PETROL_REQ_ID")
      Call .SetValue(CONST_RETURN_PART_ID, "RETURN_PART_ID")
      Call .SetValue(CONST_RETURN_PART_CODE, "RETURN_PART_CODE")
      Call .SetValue(CONST_RETURN_PART_NAME, "RETURN_PART_NAME")
      Call .SetValue(CONST_RETURN_MAKE_ID, "RETURN_MAKE_ID")
      Call .SetValue(CONST_RETURN_MAKE_CODE, "RETURN_MAKE_CODE")
      Call .SetValue(CONST_RETURN_MAKE_NAME, "RETURN_MAKE_NAME")
      Call .SetValue(CONST_RETURN_UNIT_ID, "RETURN_UNIT_ID")
      Call .SetValue(CONST_RETURN_UNIT_NAME, "RETURN_UNIT_NAME")
      Call .SetValue(CONST_RETURN_UNIT_PRICE, "RETURN_UNIT_PRICE")
      Call .SetValue(CONST_MAP_QTY, "MAP_QTY")
      
      mCArray.Clear

      For i = 0 To lngRowCount - 1
         pData(CONST_PETROL_GRADE_GROUP) = .GetValue(CONST_PETROL_GRADE_GROUP)
         pData(CONST_PETROL_GRADE_CODE) = .GetValue(CONST_PETROL_GRADE_CODE)
         pData(CONST_PETROL_GRADE_DESC) = .GetValue(CONST_PETROL_GRADE_DESC)
         pData(CONST_REC_TRANS_DATETIME) = UserDateToThai(.GetValue(CONST_REC_TRANS_DATETIME))
         pData(CONST_REF_DOC_RECEIVE) = .GetValue(CONST_REF_DOC_RECEIVE)
         pData(CONST_UNIT_SHORT_NAME) = .GetValue(CONST_UNIT_SHORT_NAME)
         pData(CONST_UNIT_PRICE) = Format_Number(.GetValue(CONST_UNIT_PRICE))
         pData(CONST_REC_QUANTITY) = Format_Number(.GetValue(CONST_REC_QUANTITY), 0)
         pData(CONST_PETROL_TRANS_REC_ID) = .GetValue(CONST_PETROL_TRANS_REC_ID)
         pData(CONST_PETROL_GRADE_ID) = .GetValue(CONST_PETROL_GRADE_ID)
         pData(CONST_UNIT_ID) = .GetValue(CONST_UNIT_ID)
         pData(CONST_PETROL_REQ_ID) = .GetValue(CONST_PETROL_REQ_ID)
         pData(CONST_RETURN_PART_ID) = .GetValue(CONST_RETURN_PART_ID)
         pData(CONST_RETURN_PART_CODE) = .GetValue(CONST_RETURN_PART_CODE)
         pData(CONST_RETURN_PART_NAME) = .GetValue(CONST_RETURN_PART_NAME)
         pData(CONST_RETURN_MAKE_ID) = .GetValue(CONST_RETURN_MAKE_ID)
         pData(CONST_RETURN_MAKE_CODE) = .GetValue(CONST_RETURN_MAKE_CODE)
         pData(CONST_RETURN_MAKE_NAME) = .GetValue(CONST_RETURN_MAKE_NAME)
         pData(CONST_RETURN_UNIT_ID) = .GetValue(CONST_RETURN_UNIT_ID)
         pData(CONST_RETURN_UNIT_NAME) = .GetValue(CONST_RETURN_UNIT_NAME)
         pData(CONST_RETURN_UNIT_PRICE) = Format_Number(.GetValue(CONST_RETURN_UNIT_PRICE))
         pData(CONST_MAP_QTY) = .GetValue(CONST_MAP_QTY)
         
         If Not mCArray.Add(pData) Then
            GoTo BEFORE_EXIT
         End If
      Next i
   End With
   
   mCGridEX.Rebind
   
   If mCArray.ItemCount > 0 Then
      cmdChoose.Enabled = True
   Else
      cmdChoose.Enabled = False
   End If
   
   ListPetrolForReturn = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ListPetrolForReturn")
   err.Raise gErrhandler.LastErrNo, "ListPetrolForReturn", gErrhandler.LastErrMsg
End Function

Private Function GetMake() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Long
   Dim strServiceName As String
   
   GetMake = False
   
   strServiceName = "E6_GetMake"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT:
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "MAKE_CODE", Trim$(txtMakeCode.Text)) Then
      GoTo BEFORE_EXIT:
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, lngSout, lngRetCode, strRetMsg) Then
      GoTo BEFORE_EXIT
   End If
   
   If lngRetCode <> RET_OK Then
      GoTo BEFORE_EXIT
   End If
   
   mMakeID = SASDGetValue_Array(gSASc, lngSout, "MAKE_ID", 0)
   txtMakeName.Text = SASDGetValue_Array(gSASc, lngSout, "MAKE_NAME", 0)
   
   GetMake = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetMake")
   err.Raise gErrhandler.LastErrNo, "GetMake", gErrhandler.LastErrMsg
End Function

Private Function GetPart() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Long
   Dim strServiceName As String
   
   GetPart = False
   
   strServiceName = "E6_GetPart"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT:
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "MAKE_ID", Trim$(mMakeID)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "PART_CODE", txtPartCode.Text) Then
      GoTo BEFORE_EXIT:
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, lngSout, lngRetCode, strRetMsg) Then
      GoTo BEFORE_EXIT
   End If
   
   If lngRetCode <> RET_OK Then
      GoTo BEFORE_EXIT
   End If
   
   mPartID = SASDGetValue_Array(gSASc, lngSout, "PART_ID", 0)
   txtPartName.Text = SASDGetValue_Array(gSASc, lngSout, "PART_NAME", 0)
   txtUnitName.Text = SASDGetValue_Array(gSASc, lngSout, "UNIT_SHORT_NAME", 0)
   
   GetPart = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetPart")
   err.Raise gErrhandler.LastErrNo, "GetPart", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   
   ValidateData = False
   
   If Len(Trim$(mPartID)) = 0 Then
      MsgBox GetMsg(Missing_Data, "หมายเลขพัสดุ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtPartCode.Enabled Then
         txtPartCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtUnitPrice.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "ราคาต่อหน่วย"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtUnitPrice.Enabled Then
         txtUnitPrice.SetFocus
      End If
      GoTo BEFORE_EXIT
   ElseIf CDbl(Format_Number(txtUnitPrice.Text, 2, False)) = 0 Then
      MsgBox GetMsg(Invalid_Data, "ราคาต่อหน่วย"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtUnitPrice.Enabled Then
         txtUnitPrice.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtReturnQuantity.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "จำนวนที่คืน"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtReturnQuantity.Enabled Then
         txtReturnQuantity.SetFocus
      End If
      GoTo BEFORE_EXIT
   ElseIf CDbl(Format_Number(txtReturnQuantity.Text, 0, False)) = 0 Then
      MsgBox GetMsg(Invalid_Data, "จำนวนที่คืน"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtReturnQuantity.Enabled Then
         txtReturnQuantity.SetFocus
      End If
      GoTo BEFORE_EXIT
   ElseIf CDbl(txtReturnQuantity.Text) * CDbl(mMapQTY) > CDbl(mCArray(grdData.row, CONST_REC_QUANTITY)) Then
      MsgBox GetMsg(Invalid_Data, "จำนวนที่คืน", " จำนวนที่คืน " & lblMapping.Caption & " ซึ่งต้องไม่มากกว่ายอดคงเหลือ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtReturnQuantity.Enabled Then
         txtReturnQuantity.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
      
   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValiDateData")
   err.Raise gErrhandler.LastErrNo, "ValiDateData", gErrhandler.LastErrMsg
End Function

Private Sub CalculateMapping()
On Error GoTo ErrHandle
   
   If GetLenght(txtUnitName.Text) > 0 And GetLenght(mCArray(grdData.row, CONST_UNIT_SHORT_NAME)) > 0 And GetLenght(txtReturnQuantity.Text) > 0 Then
      lblMapping.Caption = "0 " & txtUnitName.Text & " = 0 " & mCArray(grdData.row, CONST_UNIT_SHORT_NAME)
   Else
      lblMapping.Caption = ""
      GoTo BEFORE_EXIT
   End If
   
   If mMapQTY <> "" Then
      lblMapping.Caption = txtReturnQuantity.Text & " " & txtUnitName.Text & " = " & Format_Number(CDbl(txtReturnQuantity.Text) * CDbl(mMapQTY), 2, True) & " " & mCArray(grdData.row, CONST_UNIT_SHORT_NAME)
   Else
      lblMapping.Caption = "ไม่มีการ Mapping น้ำมัน"
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalculateMapping")
   err.Raise gErrhandler.LastErrNo, "CalculateMapping", gErrhandler.LastErrMsg
End Sub
