VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS175_3 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Form1"
   ClientHeight    =   6915
   ClientLeft      =   615
   ClientTop       =   3375
   ClientWidth     =   11085
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6915
   ScaleWidth      =   11085
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   9660
      TabIndex        =   6
      Top             =   6435
      Width           =   1335
   End
   Begin VB.CommandButton cmdClone 
      Caption         =   "สำเนารูปแบบอัตรากำลัง "
      Height          =   375
      Left            =   5640
      TabIndex        =   4
      Top             =   6435
      Width           =   1965
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1485
      TabIndex        =   1
      Top             =   6435
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2880
      TabIndex        =   2
      Top             =   6435
      Width           =   1335
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4275
      TabIndex        =   3
      Top             =   6435
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8235
      TabIndex        =   5
      Top             =   6435
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   645
      Left            =   90
      TabIndex        =   15
      Top             =   5715
      Width           =   10905
      Begin VB.CommandButton cmdDeleteProgress 
         Caption         =   "ลบรายการ"
         Height          =   330
         Left            =   9450
         TabIndex        =   8
         Top             =   180
         Width           =   1335
      End
      Begin VB.CommandButton cmdAddProgress 
         Caption         =   "เพิ่มรายการ"
         Height          =   330
         Left            =   8055
         TabIndex        =   7
         Top             =   180
         Width           =   1335
      End
   End
   Begin GridEX20.GridEX GridEx 
      Height          =   4590
      Left            =   90
      TabIndex        =   14
      Top             =   1065
      Width           =   10905
      _ExtentX        =   19235
      _ExtentY        =   8096
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      MethodHoldFields=   -1  'True
      GroupByBoxVisible=   0   'False
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmEMSS175_3.frx":0000
      FormatStyle(2)  =   "frmEMSS175_3.frx":015C
      FormatStyle(3)  =   "frmEMSS175_3.frx":020C
      FormatStyle(4)  =   "frmEMSS175_3.frx":02C0
      FormatStyle(5)  =   "frmEMSS175_3.frx":0398
      FormatStyle(6)  =   "frmEMSS175_3.frx":0450
      FormatStyle(7)  =   "frmEMSS175_3.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmEMSS175_3.frx":0550
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00FFFFFF&
      Height          =   990
      Left            =   90
      TabIndex        =   12
      Top             =   45
      Width           =   10905
      Begin EMS.SmartTextBox txtPatternName 
         Height          =   315
         Left            =   2250
         TabIndex        =   9
         Top             =   180
         Width           =   3975
         _ExtentX        =   7011
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   50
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
      Begin EMS.SmartTextBox txtReamark 
         Height          =   315
         Left            =   2250
         TabIndex        =   11
         Top             =   585
         Width           =   7170
         _ExtentX        =   12647
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   250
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
      Begin EMS.SmartTextBox txtProjectQty 
         Height          =   315
         Left            =   8430
         TabIndex        =   10
         Top             =   180
         Width           =   990
         _ExtentX        =   1746
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   0
         MaxLength       =   2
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
      Begin VB.Label lblProjectQty 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "จำนวนหมวดหรือโครงการ"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   2
         Left            =   6600
         TabIndex        =   18
         Top             =   180
         Width           =   1800
      End
      Begin VB.Label lblRemark 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "หมายเหตุ"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   0
         Left            =   1515
         TabIndex        =   17
         Top             =   585
         Width           =   675
      End
      Begin VB.Label lblPatternName 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ชื่อรูปแบบอัตรากำลัง"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   1
         Left            =   765
         TabIndex        =   16
         Top             =   180
         Width           =   1425
      End
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   90
      TabIndex        =   0
      Top             =   6435
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   9660
      TabIndex        =   13
      Top             =   6435
      Width           =   1335
   End
End
Attribute VB_Name = "frmEMSS175_3"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS175_3"
Private Const SCREEN_ID = "EMSS175_3"
Private Const TITLE_NAME = "รูปแบบอัตรากำลัง"

Dim mDataHeader() As String
Dim mDataHeaderCodeArr() As String
Dim mTmpColumnCount As Long
Dim mColumnDefaultCount As Long
Dim mColumnCount As Long

Private Type TypeMode
   Mode As Enum_ScrMode
End Type

Private iMode As TypeMode

Private mGridEX As CGridEX
Private mArray As CgrdArray
Private mGridEX2 As CGridEX
Private mArray2 As CgrdArray
Private mClsReport As clsReport
Private mErrCode As Long
Private Const FilterPic = "CSV (*.csv)|*.csv|Text (*.txt)|*.txt"

Private mConstMachineFormat As String

Private mEQ_FRAME_ID As String

Private BUDGET_EQUIP_TYPE As String
Private ENG_ID_FROM As String
Private ENG_ID_TO As String
Private ORG_ID_FROM As String
Private ORG_ID_TO As String

Private m_Cancel As Boolean

Private Const CONST_COL_COUNT_DEFAULT = 3
Private Const CONST_GRP_NAME = 0
Private Const CONST_GRP_DESC = 1
Private Const CONST_GRP_ID = 2

Private Const CONST_COL_COUNT_HEADER_COLUMN = 2
Private Const CONST_EQ_SET_TYPE_CODE = 0
Private Const CONST_EQ_SET_TYPE_NAME = 1

Private Const CONST_D_PATTERN_D_ID = 0
Private Const CONST_D_EQ_FRAME_GRP_ID = 1
Private Const CONST_D_EQ_FRAME_GRP_NAME = 2
Private Const CONST_D_EQ_SET_TYPE_CODE = 3
Private Const CONST_D_QUANTITY = 4
Private Const CONST_D_EQ_FRAME_GRP_DESC = 5
Private Const CONST_D_COUNT = 6

Private Const CONST_A_COL_COUNT = 3
Private Const CONST_A_EQ_TYPE_CODE = 0
Private Const CONST_A_RENT_GROUP_CODE = 1
Private Const CONST_A_RENT_GROUP_NAME = 2


Private mPatternID As String
Private mPatternName As String
Private mProjectQty As String
Private mRemark As String
Private mCreateUser As String
Private mCreateDatetime As String
Private mUpdateUser As String
Private mUpdateDatetime As String
Private bFlagCanEdit As Boolean

Public Property Let CAN_EDIT(val As Boolean)
   bFlagCanEdit = val
End Property
Public Property Let gEQ_FRAME_ID(pdata As String)
   mEQ_FRAME_ID = pdata
End Property

Public Property Get SelectCancel() As Boolean
   SelectCancel = m_Cancel
End Property


Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   iMode.Mode = Add
   Call SetMode(Me, iMode.Mode)
   Call ClearField

   Call manageObject(iMode.Mode)
   Call manageButton(iMode.Mode)
   mLock.UnlockUI
   txtPatternName.SetFocus
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   'txtBudgetYear.SetFocus
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If iMode.Mode = Add Then
      iMode.Mode = Initial
      Call SetMode(Me, iMode.Mode)
      Call ClearField
      Call manageObject(iMode.Mode)
      Call manageButton(iMode.Mode)
      
   Else
      mArray.Clear
      mGridEX.Rebind
   
      If GetListData Then
         iMode.Mode = Ready
         Call SetMode(Me, iMode.Mode)
         Call manageObject(iMode.Mode)
         Call manageButton(iMode.Mode)
      Else
         iMode.Mode = Ready
         Call SetMode(Me, iMode.Mode)
         Call manageObject(iMode.Mode)
         Call manageButton(iMode.Mode)
      End If

   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAddProgress_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim data() As String
   Dim sEqTypeCode As String
   Dim sRentGroupCode As String
   
   Dim pTmpCodeInGrid As String
   Dim pEqTypeCodeInGrid As String
   Dim pRentGroupCodeInGrid As String
   
   Dim i As Long
   Dim j As Long

   Dim frm As frmEMSS175_4
   Set frm = New frmEMSS175_4
   frm.gEQ_FRAME_ID = mEQ_FRAME_ID
   frm.gCOLUMN_COUNT_CODE = mColumnCount
   frm.gCODE_FOR_CHECKBOX = mArray
      
   Load frm
   frm.Show vbModal

   ReDim data(mColumnCount) As String

   If frm.Cancel Then GoTo BEFORE_EXIT
   mArray.Clear

   For i = 0 To frm.gARRAY_RENT_GROUP.ItemCount - 1
       data(CONST_GRP_NAME) = frm.gARRAY_RENT_GROUP(i + 1, 2)
       data(CONST_GRP_DESC) = frm.gARRAY_RENT_GROUP(i + 1, 3)
       data(CONST_GRP_ID) = frm.gARRAY_RENT_GROUP(i + 1, 4)
       mArray.Add data
   Next i

   mGridEX.Rebind
   
   GridEx.enabled = True
   cmdDeleteProgress.Visible = True
   cmdDeleteProgress.enabled = True
      
BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddProgress_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClone_Click()
On Error GoTo ErrHandle
'Dim s As String
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmEMSS184_1
   Set frm = New frmEMSS184_1
   
   Let frm.gEQ_FRAME_ID = mEQ_FRAME_ID
   
   Load frm
   frm.Show vbModal

   If frm.SelectCancel Then GoTo BEFORE_EXIT
   iMode.Mode = Add
   mPatternID = frm.gPATTERN_ID
   mPatternName = frm.gPATTERN_NAME

   Call ClearField
   
   If GetListData Then

      mGridEX.Rebind
      
      iMode.Mode = Add
      Call SetMode(Me, iMode.Mode)
      Call manageObject(iMode.Mode)
      Call manageButton(iMode.Mode)
      
      cmdAddProgress.Visible = False
      cmdAddProgress.enabled = False
      cmdDeleteProgress.Visible = True
      cmdDeleteProgress.enabled = True
     
   End If

   
BEFORE_EXIT:
   Unload frm
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdClone_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
'Dim s As String
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call MycmdDelete_Click
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDelete_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDeleteProgress_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call GetResMsg(0, GetMsg(Delete_Data_Confirm), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mArray.Remove (GridEx.row)
   mGridEX.Rebind
   
   If mArray.ItemCount <= 0 Then
      cmdDeleteProgress.Visible = False
   End If

   cmdAddProgress.Visible = True
   cmdAddProgress.enabled = True

   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDeleteProgress_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   iMode.Mode = edit
   Call SetMode(Me, iMode.Mode)
   
   Call manageObject(iMode.Mode)
   Call manageButton(iMode.Mode)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   txtPatternName.SetFocus
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
Dim sData As String
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not Validate_Data Then GoTo BEFORE_EXIT

   If iMode.Mode = Add Then
      If Not InsertData Then GoTo BEFORE_EXIT
      iMode.Mode = Ready
      Call SetMode(Me, iMode.Mode)
      Call manageObject(iMode.Mode)
      Call manageButton(iMode.Mode)
   Else
      If Not UpdateData Then GoTo BEFORE_EXIT
      iMode.Mode = Ready
      Call SetMode(Me, iMode.Mode)
      Call manageObject(iMode.Mode)
      Call manageButton(iMode.Mode)
   End If

   Call GetListData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSave_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmEMSS186
   Set frm = New frmEMSS186
   
   Let frm.gEQ_FRAME_ID = mEQ_FRAME_ID
   
   Load frm
   If Not frm.LoadComplete Then GoTo BEFORE_EXIT
   frm.Show vbModal

   If frm.SelectCancel Then GoTo BEFORE_EXIT
   mPatternID = frm.gPATTERN_ID
   mPatternName = frm.gPATTERN_NAME
   mProjectQty = frm.gPROJECT_QTY
   mRemark = frm.gREMARK
   mCreateUser = frm.gCREATE_USER
   mCreateDatetime = frm.gCREATE_DATETIME
   mUpdateUser = frm.gUPDATE_USER
   mUpdateDatetime = frm.gUPDATE_DATETIME
   Call ClearField
   If GetListData Then
      iMode.Mode = Ready
   Else
      iMode.Mode = Ready
   End If
   Call SetMode(Me, iMode.Mode)
   Call manageObject(iMode.Mode)
   Call manageButton(iMode.Mode)
      


BEFORE_EXIT:
   Unload frm
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim i As Integer
   Dim monthName As String

   m_Cancel = False

   iMode.Mode = Initial

   Call InitForm_Style(Me, True, True, True)
   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   Set mGridEX = New CGridEX
   Set mArray = New CgrdArray

   Set mGridEX2 = New CGridEX
   Set mArray2 = New CgrdArray
   
   Call mArray2.init(CONST_COL_COUNT_HEADER_COLUMN)

   Call GetColumnHeader

   Call initGrid

   Call SetMode(Me, iMode.Mode)
   Call manageObject(iMode.Mode)
   
   If Not bFlagCanEdit Then
      cmdAdd.enabled = False
      cmdEdit.enabled = False
      cmdClone.enabled = False
   End If

   cmdAddProgress.Visible = False
   cmdDeleteProgress.Visible = False
   cmdSave.Visible = False
   cmdCancel.Visible = False
   cmdExit.Visible = True

   'Call loadData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set mLock = Nothing
   Set mGridEX = Nothing
   Set mArray = Nothing
   'Set frmEMSS120 = Nothing
  Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   Set frmEMSS120 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub mskNum_id_Change()
On Error GoTo ErrHandle
   mArray.Clear
   mGridEX.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskNum_id_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Dim mHeaderDesc As String
Dim i As Long

Dim pColumnDefaultCount As Long
Dim pColumnHeaderCount As Long
Dim pTotalColumn As Long

Call Grid_Init_Default(GridEx, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสกลุ่มกรอบ", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อกลุ่มกรอบอัตรากำลัง", 1, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "iD", 1, jgexAlignLeft, , , False)

If mTmpColumnCount > 0 Then
   For i = 1 To mTmpColumnCount
      mHeaderDesc = mArray2(i, 1)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, mHeaderDesc, 1, jgexAlignRight)
   Next
End If

m_TotalWidth = 9

Call CrateGrid(GridEx, m_GXColumns, m_TotalWidth, 350)


pColumnDefaultCount = val(CONST_COL_COUNT_DEFAULT)
mColumnDefaultCount = pColumnDefaultCount
pColumnHeaderCount = mTmpColumnCount
'pColumnHeaderCount = val(CONST_COL_COUNT_HEADER_COLUMN)

pTotalColumn = pColumnDefaultCount + pColumnHeaderCount

mColumnCount = pTotalColumn 'ใส่ จำนวน Column ทั้งหมดเพื่อ Render ตอนมี Data

Call mArray.init(mColumnCount)
Call mGridEX.InitObject(GridEx, mArray, , False)
GridEx.Columns(1).Width = 1395
GridEx.Columns(2).Width = 3570

If mTmpColumnCount > 0 Then
   mTmpColumnCount = mTmpColumnCount + pColumnDefaultCount
   For i = 3 To mTmpColumnCount
      GridEx.Columns(i).Width = 2000
      GridEx.Columns(i).EditType = jgexEditTextBox
      GridEx.Columns(i).CellStyle = "ColumnCells"
      GridEx.Columns(i).MaxLength = 2
   Next
End If

mGridEX.AutoSortColumn = False
mGridEX.NotColumnResize = False
GridEx.AllowEdit = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub GridEx_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   'If GridData.COL <> CONST_METER + 1 Then GoTo BEFORE_EXIT
   
   If (KeyAscii < Asc("0") Or KeyAscii > Asc("9")) And KeyAscii <> 8 Then KeyAscii = 0
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridEx_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function GetColumnHeader() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pCode As String
Dim pdata() As String
Dim sDOC_NO As String, sDoc_no_like As String
Dim sDOH_ID As String
Dim sDateFrom As String
Dim sDateTo As String
Dim sFormat As String
Dim sFlagCurrent As String
Dim sFlagCurrentTmp As String
Dim pDataReturn() As String
Dim lngRowCount As Long, lngColCount As Long

Dim RowCount As Long

Dim cls As clsPipeData
Dim i As Long

   GetColumnHeader = False

   mArray2.Clear
   pSASD = gSaSc.SASDAlloc

   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", ACTIVE_CODE) Then GoTo BEFORE_EXIT
   'If Not SASDAddVar(gSaSc, pSASD, "ORDER_NO", Trim$(txtOrderNo.Text)) Then GoTo BEFORE_EXIT

   'If Not CallService(gSaSc, "E1_LstEquipFrame", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "E1_LstEquipSetType", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION + 100, Load_Data_Fail) Then GoTo BEFORE_EXIT


   pCode = SASDGetValue(gSaSc, rcode, "RET_CODE")

   If Not SASDShow_Return_Get(gSaSc, rcode, , , , "ชุดเครื่องจักรกล") Then GoTo BEFORE_EXIT


   sData = SASDGetValue(gSaSc, rcode, "ROW_COUNT")

   RowCount = val(sData)

   Set cls = New clsPipeData
   If Not cls.init(gSaSc, ColumnPipe, RowCount, CONST_COL_COUNT_HEADER_COLUMN, rcode) Then GoTo BEFORE_EXIT

   Call cls.SetValue(CONST_EQ_SET_TYPE_CODE, "EQ_SET_TYPE_CODE")
   Call cls.SetValue(CONST_EQ_SET_TYPE_NAME, "EQ_SET_TYPE_NAME")

   If RowCount < 1 Then GoTo BEFORE_EXIT


   ReDim mDataHeader(CONST_COL_COUNT_HEADER_COLUMN - 1) As String
   ReDim mDataHeaderCodeArr(RowCount) As String

   mTmpColumnCount = RowCount

   For i = 1 To RowCount

      mDataHeader(CONST_EQ_SET_TYPE_CODE) = cls.GetValue(CONST_EQ_SET_TYPE_CODE)
      mDataHeader(CONST_EQ_SET_TYPE_NAME) = cls.GetValue(CONST_EQ_SET_TYPE_NAME)

      mDataHeaderCodeArr(i) = mDataHeader(CONST_EQ_SET_TYPE_CODE)

      mArray2.Add mDataHeader
   Next i

   GetColumnHeader = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetColumnHeader")
   Err.Raise gErrhandler.LastErrNo, "GetColumnHeader", gErrhandler.LastErrMsg
End Function


Private Function Validate_Data() As Boolean
On Error GoTo ErrHandle

   Validate_Data = False

   If Trim$(txtPatternName.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblPatternName(1).Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtPatternName.enabled Then txtPatternName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If mArray.ItemCount <= 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, "รายการอย่างน้อย 1 รายการ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If cmdAddProgress.enabled Then cmdAddProgress.SetFocus
      GoTo BEFORE_EXIT
   End If

   Validate_Data = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Data")
   Err.Raise gErrhandler.LastErrNo, "Validate_Data", gErrhandler.LastErrMsg
End Function


Private Function Input_InsVarData(ByVal pSASD As Long) As Boolean
On Error GoTo ErrHandle
   Dim sFLAG_CURRENT As String
   Dim i As Long
   Dim j As Long
   
   Dim sEqTypeCodeAndRentGroupCode As String
   Dim sEqTypeCode As String
   Dim sRentGroupCode As String
   Dim sRecordCount As Long

   Input_InsVarData = False

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PATTERN_ID", mPatternID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_FRAME_ID", mEQ_FRAME_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PATTERN_NAME", Trim$(txtPatternName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PROJECT_QTY", Trim$(txtProjectQty.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REMARK", Trim$(txtReamark.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT
   ' *************************************************************************************************************
    
   sRecordCount = 0
   Dim pTmpQuantity As Long
   
   For i = 1 To mArray.ItemCount
      pTmpQuantity = 0
      For j = 0 To UBound(mDataHeaderCodeArr) - 1

         If Not SASDAddVar_Array(gSaSc, pSASD, "EQ_FRAME_GRP_ID", mArray.data(i, CONST_GRP_ID), sRecordCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "EQ_SET_TYPE_CODE", mDataHeaderCodeArr(j + 1), sRecordCount) Then GoTo BEFORE_EXIT

         
         pTmpQuantity = pTmpQuantity + val(mArray.data(i, j + CONST_COL_COUNT_DEFAULT))

         If Not SASDAddVar_Array(gSaSc, pSASD, "QUANTITY", val(mArray.data(i, j + CONST_COL_COUNT_DEFAULT)), sRecordCount) Then GoTo BEFORE_EXIT

         sRecordCount = sRecordCount + 1
      Next j
      If pTmpQuantity < 1 Then
         Call GetResMsg(0, GetMsg(No_Data_Match, "รายละเอียดอัตรากำลัง", "ค่าที่ระบุรวมกันต้องมีค่ามากกว่า 0", lblPatternName(1).Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
   Next i
   
   If Not SASDAddVar(gSaSc, pSASD, "RECORD_COUNT", Trim$(str(sRecordCount))) Then
      GoTo BEFORE_EXIT
   End If
   
   Input_InsVarData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Input_InsVarData")
   Err.Raise gErrhandler.LastErrNo, "Input_InsVarData", gErrhandler.LastErrMsg
End Function


Private Function InsertData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String

InsertData = False

   pSASD = gSaSc.SASDAlloc

   'Input Data
   If Not Input_InsVarData(pSASD) Then GoTo BEFORE_EXIT

   'Call Service
   If Not CallService(gSaSc, "E1_InsFramePattern", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT

   'Check Data Return
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   'Call Message Show Add Data Complete
   Call GetResMsg(0, GetMsg(Add_Data_Ready), , vbExclamation, MSG_TITLE_INFORMATION)
   mPatternID = gSaSc.SASDGetValue(rcode, "PATTERN_ID")
InsertData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "InsertData")
   Err.Raise gErrhandler.LastErrNo, "InsertData", gErrhandler.LastErrMsg
End Function


Private Function UpdateData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String

UpdateData = False

   pSASD = gSaSc.SASDAlloc

   'Input Data
   If Not Input_InsVarData(pSASD) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E1_UpdFramePattern", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT

   'Call Message Show Edit Data Complete
   Call GetResMsg(0, GetMsg(Edit_Data_Ready), , vbExclamation, MSG_TITLE_INFORMATION)

   UpdateData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateData")
   Err.Raise gErrhandler.LastErrNo, "UpdateData", gErrhandler.LastErrMsg
End Function


Private Function DeleteData() As Boolean
On Error GoTo ErrHandle
Dim sData As String
Dim pSASD As Long
Dim rcode As Long

DeleteData = False

   pSASD = gSaSc.SASDAlloc

   'Input Data
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "PATTERN_ID", mPatternID) Then GoTo BEFORE_EXIT

   ' Call Service
   If Not CallService(gSaSc, "E1_DelFramePattern", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Delete(gSaSc, rcode) Then GoTo BEFORE_EXIT

   'Call Message Show Add Data Complete
   Call GetResMsg(0, GetMsg(Delete_Data_Ready), , vbExclamation, MSG_TITLE_INFORMATION)

DeleteData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function

Private Function GetListData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim pCode As String
Dim RowCount As Long
Dim Rowcount2 As Long
Dim sData As String
Dim sData2 As String
Dim pdata() As String
Dim pData2() As String
Dim i As Long
Dim j As Long
Dim k As Long
Dim sTmpCode As String

Dim sTmpEqSetTypeCode As String

Dim cls As clsPipeData
Dim cls2 As clsPipeData

   GetListData = False

   mArray.Clear
   mArray2.Clear
   
   
   pSASD = gSaSc.SASDAlloc

   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "PATTERN_ID", mPatternID) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "E1_GetFramePattern", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION + 100, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSaSc, rcode, , , , "รูปแบบอัตรากำลัง") Then GoTo BEFORE_EXIT
   
   ' ********** Get Header **********
   mPatternName = SASDGetValue(gSaSc, rcode, "PATTERN_NAME")
   mProjectQty = SASDGetValue(gSaSc, rcode, "PROJECT_QTY")
   mRemark = SASDGetValue(gSaSc, rcode, "REMARK")
   
   txtPatternName.Text = mPatternName
   txtProjectQty.Text = mProjectQty
   txtReamark.Text = mRemark
   
' ********** Get ข้อมูลชุดเครื่องจักรกล (สำหรับแสดงส่วนของ header ในตาราง)**********
   sData2 = SASDGetValue(gSaSc, rcode, "ROW_COUNT")
   Rowcount2 = val(sData2)

   Set cls2 = New clsPipeData
   If Not cls2.init(gSaSc, ColumnPipe, Rowcount2, CONST_COL_COUNT_HEADER_COLUMN, rcode) Then GoTo BEFORE_EXIT
   
   Call cls2.SetValue(CONST_EQ_SET_TYPE_CODE, "EQ_SET_TYPE_CODE")
   Call cls2.SetValue(CONST_EQ_SET_TYPE_NAME, "EQ_SET_TYPE_NAME")
   
   If Rowcount2 < 1 Then GoTo BEFORE_EXIT
   
   ReDim pData2(CONST_COL_COUNT_HEADER_COLUMN - 1) As String

   For i = 1 To Rowcount2
      pData2(CONST_EQ_SET_TYPE_CODE) = cls2.GetValue(CONST_EQ_SET_TYPE_CODE)
      pData2(CONST_EQ_SET_TYPE_NAME) = cls2.GetValue(CONST_EQ_SET_TYPE_NAME)
      mArray2.Add pData2
   Next i

   
' ********** Get ข้อมูลรายละเอียดอัตรากำลัง**********
   sData = SASDGetValue(gSaSc, rcode, "ROW_COUNT_2")
   RowCount = val(sData)
   
   If RowCount < 1 Then
      Call GetResMsg(0, GetMsg(No_Data_Found, "รายละเอียดรูปแบบอัตรากำลัง"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtPatternName.enabled Then txtPatternName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Set cls = New clsPipeData
   If Not cls.init(gSaSc, ColumnPipe, RowCount, CONST_D_COUNT, rcode) Then GoTo BEFORE_EXIT
   
   Call cls.SetValue(CONST_D_PATTERN_D_ID, "PATTERN_D_ID")
   Call cls.SetValue(CONST_D_EQ_FRAME_GRP_ID, "EQ_FRAME_GRP_ID")
   Call cls.SetValue(CONST_D_EQ_FRAME_GRP_NAME, "EQ_FRAME_GRP_NAME")
   Call cls.SetValue(CONST_D_EQ_SET_TYPE_CODE, "EQ_SET_TYPE_CODE")
   Call cls.SetValue(CONST_D_QUANTITY, "QUANTITY")
   Call cls.SetValue(CONST_D_EQ_FRAME_GRP_DESC, "EQ_FRAME_GRP_DESC")
   
  
   

   ReDim pdata(CONST_D_COUNT - 1) As String
   ReDim pdata(mColumnCount) As String

   i = 0
   j = 0
   k = 0
 
   For i = 1 To RowCount
   
      pdata(CONST_GRP_ID) = cls.GetValue(CONST_D_EQ_FRAME_GRP_ID)
      pdata(CONST_GRP_NAME) = cls.GetValue(CONST_D_EQ_FRAME_GRP_NAME)
      pdata(CONST_GRP_DESC) = cls.GetValue(CONST_D_EQ_FRAME_GRP_DESC)
      sTmpEqSetTypeCode = cls.GetValue(CONST_D_EQ_SET_TYPE_CODE)
      
      For k = 1 To mArray2.ItemCount
         sTmpCode = mArray2(k, CONST_EQ_SET_TYPE_CODE)
         If sTmpEqSetTypeCode = sTmpCode Then
            pdata(mColumnDefaultCount + (k - 1)) = cls.GetValue(CONST_D_QUANTITY)
            Exit For
         End If
      Next k
      
      j = j + 1
      
      If i <> 1 Then
         If j = mArray2.ItemCount Or i = RowCount Then
            mArray.Add pdata
            j = 0
         End If
      Else
      End If
      
      
   Next i

   mGridEX.Rebind
    
    GetListData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetListData")
   Err.Raise gErrhandler.LastErrNo, "GetListData", gErrhandler.LastErrMsg
End Function


Private Sub MycmdDelete_Click()
On Error GoTo ErrHandle
Dim sDetail As String
   
   sDetail = Replace(TITLE_NAME, "ข้อมูล", "")
   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      'mLock.UnlockUI: If txtRenterCode.Enabled Then txtRenterCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Screen.MousePointer = vbHourglass
   
   If Not DeleteData Then GoTo BEFORE_EXIT
   iMode.Mode = Initial

   Call SetMode(Me, iMode.Mode)
   Call ClearField
   Call ClearDataInGrid
   Call manageObject(iMode.Mode)
   Call manageButton(iMode.Mode)

   Screen.MousePointer = vbDefault

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MycmdDelete_Click")
   Err.Raise gErrhandler.LastErrNo, "MycmdDelete_Click", gErrhandler.LastErrMsg
End Sub


Private Sub manageObject(ByVal sMode As Enum_ScrMode)
On Error GoTo ErrHandle
Dim i As Long

If sMode = Add Then

   txtPatternName.enabled = True
   txtProjectQty.enabled = True
   txtReamark.enabled = True
   GridEx.enabled = False
   For i = 3 To mTmpColumnCount
      GridEx.Columns(i).EditType = jgexEditTextBox
      mGridEX.Prompt_Add i
   Next
   mGridEX.Rebind
ElseIf sMode = edit Then
   txtPatternName.enabled = True
   txtProjectQty.enabled = True
   txtReamark.enabled = True
   GridEx.enabled = True
   For i = 3 To mTmpColumnCount
      GridEx.Columns(i).EditType = jgexEditTextBox
      mGridEX.Prompt_Add i
   Next
   mGridEX.Rebind

ElseIf sMode = Initial Then
   txtPatternName.enabled = False
   txtProjectQty.enabled = False
   txtReamark.enabled = False
   GridEx.enabled = True
   For i = 3 To mTmpColumnCount
      GridEx.Columns(i).EditType = jgexEditNone
      mGridEX.Prompt_Clear
   Next
   mGridEX.Rebind

Else 'Ready
   txtPatternName.enabled = False
   txtProjectQty.enabled = False
   txtReamark.enabled = False
   GridEx.enabled = True
   
   For i = 3 To mTmpColumnCount
      GridEx.Columns(i).EditType = jgexEditNone
      mGridEX.Prompt_Clear
   Next
   mGridEX.Rebind

End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "manageButton")
   Err.Raise gErrhandler.LastErrNo, "manageButton", gErrhandler.LastErrMsg
End Sub


Private Sub manageButton(ByVal sMode As Enum_ScrMode)
On Error GoTo ErrHandle

If sMode = Add Then
   cmdAddProgress.Visible = True
   cmdAddProgress.enabled = True
   cmdDeleteProgress.Visible = False

   cmdAdd.Visible = True
   cmdAdd.enabled = False

   cmdEdit.Visible = False
   cmdDelete.Visible = False
   cmdSearch.Visible = False
   cmdClone.Visible = False

   cmdSave.Visible = True
   cmdCancel.Visible = True
   cmdExit.Visible = False

   GridEx.enabled = False
ElseIf sMode = edit Then
   cmdAddProgress.Visible = True
   cmdDeleteProgress.Visible = True

   cmdAdd.Visible = False
   cmdEdit.Visible = True
   cmdEdit.enabled = False
   cmdDelete.Visible = False
   cmdSearch.Visible = False
   cmdClone.Visible = False

   cmdSave.Visible = True
   cmdCancel.Visible = True
   cmdExit.Visible = False
   GridEx.enabled = True

ElseIf sMode = Initial Then
   cmdAddProgress.Visible = False
   cmdDeleteProgress.Visible = False

   cmdAdd.Visible = True
   cmdAdd.enabled = True And bFlagCanEdit
   cmdEdit.Visible = False
   cmdDelete.Visible = False
   cmdSearch.Visible = True
   cmdClone.Visible = True

   cmdSave.Visible = False
   cmdCancel.Visible = False
   cmdExit.Visible = True
   GridEx.enabled = True

Else 'Ready
   cmdAddProgress.Visible = False
   cmdDeleteProgress.Visible = False

   cmdAdd.Visible = True
   cmdEdit.Visible = True
   cmdEdit.enabled = True And bFlagCanEdit
   cmdDelete.Visible = True
   cmdSearch.Visible = True
   cmdClone.Visible = True

   cmdSave.Visible = False
   cmdCancel.Visible = False
   GridEx.enabled = True
   cmdExit.Visible = True

End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "manageButton")
   Err.Raise gErrhandler.LastErrNo, "manageButton", gErrhandler.LastErrMsg
End Sub


Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control

   For Each obj In Me
       If (TypeOf obj Is SmartTextBox) Then
           obj.Text = ""
       End If
   Next obj
   'mCGridEx.Refetch

   mArray.Clear
   mGridEX.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub ClearDataInGrid()
On Error GoTo ErrHandle
Dim obj As control

   mArray.Clear
   mGridEX.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearDataInGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearDataInGrid", gErrhandler.LastErrMsg
End Sub


Private Function FramePatternListFormCopy() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim pCode As String
Dim sData As String
Dim pdata() As String
Dim sEQ_TYPE_CODE As String
Dim sSERVICE_OPTION As String
Dim sOPTION_STATUS As String
Dim i As Long
Dim j As Long
Dim cls As clsPipeData

Dim pTmp1 As String
Dim pTmp2 As String

   FramePatternListFormCopy = False


   pSASD = gSaSc.SASDAlloc

   If Not SASDAddVar(gSaSc, pSASD, "PATTERN_ID", mPatternID) Then GoTo BEFORE_EXIT

   ' Call Service
   If Not CallService(gSaSc, "E1_LstRentGroupForFramePattern", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION + 100, Load_Data_Fail) Then GoTo BEFORE_EXIT

   pCode = SASDGetValue(gSaSc, rcode, "RET_CODE")

   If Not SASDShow_Return_Get(gSaSc, rcode, , , , "กลุ่ม-ประเภทเครื่องจักร") Then GoTo BEFORE_EXIT
   

   sData = SASDGetValue(gSaSc, rcode, "ROW_COUNT")
   RowCount = val(sData)
   
   If RowCount < 1 Then GoTo BEFORE_EXIT
   
   mArray.Clear
   mGridEX.Rebind
   
   Set cls = New clsPipeData
   If Not cls.init(gSaSc, ColumnPipe, RowCount, CONST_A_COL_COUNT, rcode) Then GoTo BEFORE_EXIT
   
   Call cls.SetValue(CONST_A_EQ_TYPE_CODE, "EQ_TYPE_CODE")
   Call cls.SetValue(CONST_A_RENT_GROUP_CODE, "RENT_GROUP_CODE")
   Call cls.SetValue(CONST_A_RENT_GROUP_NAME, "RENT_GROUP_NAME")
   
   'ReDim pData(CONST_COL_COUNT_DEFAULT - 1) As String
 
   ReDim pdata(mColumnCount - 1) As String
 
 
   For i = 1 To RowCount
   
      pTmp1 = cls.GetValue(CONST_A_EQ_TYPE_CODE)
      pTmp2 = cls.GetValue(CONST_A_RENT_GROUP_CODE)
   
   
      pdata(CONST_GRP_NAME) = pTmp1 & "-" & pTmp2
      pdata(CONST_GRP_DESC) = cls.GetValue(CONST_A_RENT_GROUP_NAME)
           
      For j = CONST_COL_COUNT_DEFAULT To mColumnCount - 1
         pdata(j) = ""
      Next j
           
      mArray.Add pdata
   Next i
   
   'mGridEX.Rebind
   'cmdChoose.enabled = True
   
   FramePatternListFormCopy = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "FramePatternListFormCopy")
   Err.Raise gErrhandler.LastErrNo, "FramePatternListFormCopy", gErrhandler.LastErrMsg
End Function


