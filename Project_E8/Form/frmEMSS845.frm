VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS845 
   Appearance      =   0  'Flat
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "กำหนดครั้งที่พิจจารณาเสนออนุมัติ"
   ClientHeight    =   7020
   ClientLeft      =   165
   ClientTop       =   870
   ClientWidth     =   15240
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7020
   ScaleWidth      =   15240
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fraButtom 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame4"
      Height          =   510
      Left            =   45
      TabIndex        =   14
      Top             =   6615
      Width           =   11445
      Begin VB.CommandButton cmdPrint 
         Caption         =   "พิมพ์"
         Height          =   375
         Left            =   7305
         TabIndex        =   8
         Top             =   45
         Visible         =   0   'False
         Width           =   1335
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   4380
         TabIndex        =   7
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ยกเลิก"
         Height          =   375
         Left            =   10095
         TabIndex        =   10
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdSave 
         Caption         =   "บันทึก"
         Height          =   375
         Left            =   8685
         TabIndex        =   9
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "ลบ"
         Height          =   375
         Left            =   2880
         TabIndex        =   6
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdEdit 
         Caption         =   "แก้ไข"
         Height          =   375
         Left            =   1440
         TabIndex        =   5
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdAdd 
         Caption         =   "เพิ่ม"
         Height          =   375
         Left            =   0
         TabIndex        =   4
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "ออก"
         Height          =   375
         Left            =   10080
         TabIndex        =   11
         Top             =   45
         Width           =   1335
      End
   End
   Begin VB.Frame fraMain 
      BackColor       =   &H00FFFFFF&
      Height          =   6585
      Left            =   45
      TabIndex        =   12
      Top             =   0
      Width           =   11550
      Begin VB.Frame fraDetail 
         BackColor       =   &H00D1F1F0&
         Height          =   1050
         Left            =   180
         TabIndex        =   15
         Top             =   5445
         Width           =   11175
         Begin VB.CheckBox ChkUsed 
            BackColor       =   &H00D1F1F0&
            Caption         =   "ใช้"
            Height          =   240
            Left            =   8325
            TabIndex        =   2
            Top             =   270
            Width           =   555
         End
         Begin EMS.SmartTextBox txtMark 
            Height          =   315
            Left            =   4050
            TabIndex        =   3
            Top             =   630
            Width           =   4110
            _ExtentX        =   7250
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
         Begin EMS.SmartTextBox txtReason 
            CausesValidation=   0   'False
            Height          =   315
            Left            =   4050
            TabIndex        =   1
            Top             =   225
            Width           =   4110
            _ExtentX        =   7250
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   100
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
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "เหตุผลการจำหน่าย "
            ForeColor       =   &H00C00000&
            Height          =   330
            Index           =   1
            Left            =   2400
            TabIndex        =   17
            Top             =   285
            Width           =   1620
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเหตุ "
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   2
            Left            =   2520
            TabIndex        =   16
            Top             =   675
            Width           =   1500
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   5460
         Left            =   135
         TabIndex        =   13
         Top             =   180
         Width           =   11310
         Begin GridEX20.GridEX grdEX 
            Height          =   5145
            Left            =   45
            TabIndex        =   0
            Top             =   45
            Width           =   11175
            _ExtentX        =   19711
            _ExtentY        =   9075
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
            FormatStyle(1)  =   "frmEMSS845.frx":0000
            FormatStyle(2)  =   "frmEMSS845.frx":015C
            FormatStyle(3)  =   "frmEMSS845.frx":020C
            FormatStyle(4)  =   "frmEMSS845.frx":02C0
            FormatStyle(5)  =   "frmEMSS845.frx":0398
            FormatStyle(6)  =   "frmEMSS845.frx":0450
            ImageCount      =   0
            PrinterProperties=   "frmEMSS845.frx":0530
         End
      End
   End
End
Attribute VB_Name = "frmEMSS845"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS845"
Private Const SCREEN_ID = "EMSS845"
Private Const TITLE_NAME = "ข้อมูลเหตุผลการจำหน่าย"

Private Errcode As Long

Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private Const CONST_COL_COUNT = 10
Private Const CONST_NO = 0
Private Const CONST_REASON = 1
Private Const CONST_USED = 2
Private Const CONST_MARK = 3
Private Const CONST_USR_CRATE = 4
Private Const CONST_USR_DATE_CRATE = 5
Private Const CONST_USR_EDIT = 6
Private Const CONST_USR_DATE_EDIT = 7
Private Const CONST_REASON_ID = 8
Private Const CONST_CHK_USED = 9


Private Type TypeMode
   Mode As Enum_ScrMode
End Type

Private mScreenMode As TypeMode
Private mServiceName As String
Private mOBJECT_CODE As String

Public Property Let gOBJECT_CODE(pData As String)
      mOBJECT_CODE = pData
End Property

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   mScreenMode.Mode = Add
   Call bSetUI(mScreenMode.Mode)
   ChkUsed.value = CHK_TRUE
   mLock.UnlockUI
   txtReason.SetFocus
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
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
   mScreenMode.Mode = Initial
   Call bSetUI(Initial)
   Call FillData
   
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

Private Sub ListOrderSeq()
On Error GoTo ErrHandle
Dim i As Long

For i = 1 To mCArray.ItemCount
   mCArray.data(i, CONST_NO) = i
Next

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ListOrderSeq")
   Err.Raise gErrhandler.LastErrNo, "ListOrderSeq", gErrhandler.LastErrMsg
End Sub

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Dim iRow As Long

If grdEX.Row > 0 Then
   If mCArray.ItemCount > 0 Then
      iRow = grdEX.Row
      If MsgBox(GetMsg(Delete_Data_Confirm, "เหตุผลการจำหน่าย"), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
         If Not Delete_ToDB Then GoTo BEFORE_EXIT
         mCArray.Remove grdEX.RowIndex(grdEX.Row)
         Call ListOrderSeq
         mCGridEx.Rebind
         If grdEX.ItemCount = 0 Then
            Call bSetUI(Initial)
         Else
           grdEX.Row = iRow
         End If
         Call FillData
         Call Chk_Enable_Cmd
   End If
End If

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

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim lngResult As Long
ValidateData = False

If Trim$(txtReason.Text) = "" Then
   Call GetResMsg(ERR_CODE_DATA_NOT_NULL, "เหตุผลการจำหน่าย", , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   txtReason.SetFocus
   GoTo BEFORE_EXIT
Else
   lngResult = mCArray.FindItem(CONST_REASON, Trim$(txtReason.Text))
      If lngResult > 0 Then
         If mScreenMode.Mode = Edit Then
            If lngResult = grdEX.Row Then
               GoTo STEP1
            End If
         End If
         Call GetResMsg(0, GetMsg(Duplicate_Data, "เหตุผลการจำหน่าย"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtReason.SetFocus
         GoTo BEFORE_EXIT
      End If
End If

STEP1:

ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function


Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   mScreenMode.Mode = Edit
   Call bSetUI(mScreenMode.Mode)
   Call FillData
   mLock.UnlockUI
   txtReason.SetFocus
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

    Unload frmEMSS845

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Set_Focus_Grid(ByVal blnAdd As Boolean, ByVal sData As String)
On Error GoTo ErrHandle
Dim lngResult As Long

If blnAdd Then   ' Case   Add
   lngResult = mCArray.FindItem(CONST_REASON, sData)
   If lngResult > 0 Then
      grdEX.Row = lngResult
   End If
Else     'Case Update
   lngResult = mCArray.FindItem(CONST_REASON_ID, sData)
   If lngResult > 0 Then
      grdEX.Row = lngResult
   End If
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Set_Focus_Grid")
   Err.Raise gErrhandler.LastErrNo, "Set_Focus_Grid", gErrhandler.LastErrMsg
End Sub

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim blnAdd As Boolean
   Dim sCode As String
   
   
   If mScreenMode.Mode = Add Then
      blnAdd = True
      sCode = Trim$(txtReason.Text)
   Else
      blnAdd = False
      sCode = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_REASON_ID))
   End If
   
   If Not ValidateData Then GoTo BEFORE_EXIT
   If blnAdd Then
      If Not Insert_ToDB Then GoTo BEFORE_EXIT
   Else
      If Not Update_ToDB Then GoTo BEFORE_EXIT
   End If
   If Not LoadData(Errcode) Then Call SET_ENABLE_UI(False, cmdExit.Name):    GoTo BEFORE_EXIT
   mScreenMode.Mode = Initial
   Call bSetUI(mScreenMode.Mode)
   Call Set_Focus_Grid(blnAdd, sCode)
   Call FillData
   Call Chk_Enable_Cmd
   mLock.UnlockUI
   If grdEX.enabled Then grdEX.SetFocus
   
   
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

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

    frmMain.lblScreenName.Caption = TITLE_NAME
    frmMain.cStatusBar1.FormNo = SCREEN_ID
    Call HideMainMenu
    
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

    If Not mCArray Is Nothing Then Set mCArray = Nothing
    If Not mCGridEx Is Nothing Then Set mCGridEx = Nothing
    If Not mLock Is Nothing Then Set mLock = Nothing
    Set frmEMSS845 = Nothing
    Call ShowMainMenu
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub SET_UI()
On Error GoTo ErrHandle

fraMain.Left = 100
fraButtom.Left = 100

BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "SET_UI")
    Err.Raise gErrhandler.LastErrNo, "SET_UI", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
Set mLock = New clsLockUI
Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
mScreenMode.Mode = Initial
Call SET_UI
Call InitGrid
'!!! Must Call ControlPermission Before InitForm_Stype !!!
   Call ControlPermission
Call InitForm_Style(Me, True, True, True)

Call bSetUI(mScreenMode.Mode)
If Not LoadData(Errcode) Then Call SET_ENABLE_UI(False, cmdExit.Name):    GoTo BEFORE_EXIT
Call FillData
Call Chk_Enable_Cmd
fraDetail.BackColor = COLOR_TAB_PANEL
ChkUsed.BackColor = COLOR_TAB_PANEL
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

Private Function ControlPermission() As Boolean
On Error GoTo ErrHandle
   Me.tag = mOBJECT_CODE
   cmdAdd.tag = gE8_CMD_ADD
   cmdEdit.tag = gE8_CMD_EDIT
   cmdDelete.tag = gE8_CMD_DELETE
'   Call SetTagPermission(Me, mOBJECT_CODE, True)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ControlPermission")
   Err.Raise gErrhandler.LastErrNo, "ControlPermission", gErrhandler.LastErrMsg
End Function

Private Sub Chk_Enable_Cmd()
On Error GoTo ErrHandle

If grdEX.ItemCount > 0 Then
   cmdEdit.enabled = cBoolTag(cmdEdit.tag)  ' True
   cmdDelete.enabled = cBoolTag(cmdDelete.tag)    'True
Else
   cmdEdit.enabled = False
   cmdDelete.enabled = False
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Chk_Enable_Cmd")
   Err.Raise gErrhandler.LastErrNo, "Chk_Enable_Cmd", gErrhandler.LastErrMsg
End Sub


Private Sub InitGrid()
On Error GoTo ErrHandle

Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(grdEX, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เหตุผลการจำหน่าย", 4, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ใช้/ยกเลิก", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 4, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้สร้าง", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่สร้าง", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้แก้ไข", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่แก้ไข", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ID", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "CHECK USED", 0, jgexAlignCenter, jgexNoButton, , False)
m_TotalWidth = 19
   
Call CrateGrid(grdEX, m_GXColumns, m_TotalWidth)

Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray
Call mCArray.init(10)
Call mCGridEx.InitObject(grdEX, mCArray, , False)

mCGridEx.ColumnFormat(CONST_NO + 1) = cfNumeric
mCGridEx.ColumnFormat(CONST_REASON + 1) = cfNone
mCGridEx.ColumnFormat(CONST_USED + 1) = cfNone
mCGridEx.ColumnFormat(CONST_MARK + 1) = cfNone
mCGridEx.ColumnFormat(CONST_USR_CRATE + 1) = cfNone
mCGridEx.ColumnFormat(CONST_USR_DATE_CRATE + 1) = cfNone
mCGridEx.ColumnFormat(CONST_USR_EDIT + 1) = cfNone
mCGridEx.ColumnFormat(CONST_USR_DATE_EDIT + 1) = cfNone
mCGridEx.AutoSortColumn = False
mCGridEx.NotColumnResize = True



''col1
'   Set colNew = grdEX.Columns.Add("ลำดับที่", jgexText, , "ลำดับที่")
'   colNew.Width = 700
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'  'col3
'   Set colNew = grdEX.Columns.Add("เหตุผลการจำหน่าย", jgexText, , "")
'   colNew.Width = 3200
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   'col4
'   Set colNew = grdEX.Columns.Add("ใช้/ยกเลิก", jgexText, , "")
'   colNew.Width = 1200
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
''col5
'   Set colNew = grdEX.Columns.Add("หมายเหตุ", jgexText, , "หมายเหตุ")
'   colNew.Width = 2600
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignLeft
'
''col6
'   Set colNew = grdEX.Columns.Add("ผู้บันทึก", jgexText, , "ผู้บันทึก")
'   colNew.Width = 1700
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignLeft
'
''col7
'   Set colNew = grdEX.Columns.Add("วันที่บันทึก", jgexText, , "วันที่บันทึก")
'   colNew.Width = 1700
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
   

   
 '   mRowCount = 20
 '   ReDim mavarData(1 To 6, 1 To mRowCount)
    'Filling the dataset
'   mavarData(1, 1) = "1": mavarData(2, 1) = "2545": mavarData(3, 1) = "250.5": mavarData(4, 1) = "": mavarData(5, 1) = "User ID.": mavarData(6, 1) = "31/12/2542" ': mavarData(7, 1) = "": mavarData(8, 1) = "เจ้าหน้าที่สำนักเครื่องกลฯ": mavarData(9, 1) = "31/12/2546"
'   mavarData(1, 2) = "2": mavarData(2, 2) = "2544": mavarData(3, 2) = " 300.5": mavarData(4, 2) = "": mavarData(5, 2) = "User ID.": mavarData(6, 2) = "31/12/2542" ': mavarData(7, 2) = "": mavarData(8, 2) = "เจ้าหน้าที่สำนักเครื่องกลฯ": mavarData(9, 2) = "31/12/2546"
'   mavarData(1, 3) = "3": mavarData(2, 3) = "2543": mavarData(3, 3) = " 450.5": mavarData(4, 3) = "": mavarData(5, 3) = "User ID.": mavarData(6, 3) = "31/12/2543" ': mavarData(7, 3) = "": mavarData(8, 3) = "เจ้าหน้าที่สำนักเครื่องกลฯ": mavarData(9, 3) = "31/12/2546"
'   mavarData(1, 4) = "4": mavarData(2, 4) = "2542": mavarData(3, 4) = " 475.0": mavarData(4, 4) = "": mavarData(5, 4) = "User ID.": mavarData(6, 4) = "31/12/2543" ': mavarData(7, 4) = "": mavarData(8, 4) = "เจ้าหน้าที่สำนักเครื่องกลฯ": mavarData(9, 4) = "31/12/2546"
'   grdEX.ItemCount = mRowCount
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub



Private Function Insert_ToDB() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sReason As String, sMark As String, sUsed As String
Dim sData As String
Dim sDataThai As String

Insert_ToDB = False

sReason = Trim$(txtReason.Text)
sMark = Trim$(txtMark.Text)
If ChkUsed.value = 1 Then sUsed = "Y" Else sUsed = "N"

pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "FLAG_DISPOSAL", "Y") Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "REASON_DISPOSAL_NAME", sReason) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "REMARK", sMark) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "STATUS", sUsed) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "USER_LOGIN", gUserName) Then GoTo BEFORE_EXIT
'If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT

mServiceName = "E8_InsReasonDisposal"
'rcode = gSASc.CallService(mServiceName, pSASD, CALL_SERVICE_TIMEOUT_TRANSECTION)
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
If rcode <= 0 Then
   Call GetResMsg(ERR_CODE_ADD_FAIL, , mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DUPLICATE_DATA Then
   sData = gSaSc.SASDGetValue(rcode, RET_MSG)
   sDataThai = gSaSc.SASDGetValue(rcode, RET_MSG_TH)
   Call GetResMsg(0, GetMsg(Add_Data_Fail, vbNewLine & sDataThai), sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_ADD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

Insert_ToDB = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Insert_ToDB")
   Err.Raise gErrhandler.LastErrNo, "Insert_ToDB", gErrhandler.LastErrMsg
End Function

Private Function Delete_ToDB() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sReasonID As String
Dim sData As String

Delete_ToDB = False
sReasonID = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_REASON_ID))

pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "REASON_DISPOSAL_ID", sReasonID) Then GoTo BEFORE_EXIT
'If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT

mServiceName = "E8_DelReasonDisposal"
'rcode = gSASc.CallService(mServiceName, pSASD, CALL_SERVICE_TIMEOUT_TRANSECTION)
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
If rcode <= 0 Then
   Call GetResMsg(ERR_CODE_DELETE_FAIL, , mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_DELETE_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_DUPLICATE_DATA Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(0, GetMsg(Delete_Data_Fail, vbNewLine & "ข้อมูลนี้ ถูกใช้ในการบันทึกข้อมูลพิจารณาเสนอแล้ว"), sData, vbInformation, MSG_TITLE_INFORMATION)
   GoTo BEFORE_EXIT
End If

Delete_ToDB = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Delete_ToDB")
   Err.Raise gErrhandler.LastErrNo, "Delete_ToDB", gErrhandler.LastErrMsg
End Function


Private Function Update_ToDB() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sReason As String, sMark As String, sUsed As String
Dim sReasonID As String
Dim sData As String
Dim sDataThai As String

Update_ToDB = False
sReasonID = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_REASON_ID))
sReason = Trim$(txtReason.Text)
sMark = Trim$(txtMark.Text)
If ChkUsed.value = 1 Then sUsed = "Y" Else sUsed = "N"

pSASD = gSaSc.SASDAlloc

If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "FLAG_DISPOSAL", "Y") Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "REASON_DISPOSAL_ID", sReasonID) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "REASON_DISPOSAL_NAME", sReason) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "REMARK", sMark) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "STATUS", sUsed) Then GoTo BEFORE_EXIT
'If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT

mServiceName = "E8_UpdReasonDisposal"
'rcode = gSASc.CallService(mServiceName, pSASD, CALL_SERVICE_TIMEOUT_TRANSECTION)
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
If rcode <= 0 Then
   Call GetResMsg(ERR_CODE_EDIT_FAIL, , mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DUPLICATE_DATA Then
   sData = gSaSc.SASDGetValue(rcode, RET_MSG)
   sDataThai = gSaSc.SASDGetValue(rcode, RET_MSG_TH)
   Call GetResMsg(0, GetMsg(edit_Data_Fail, vbNewLine & sDataThai), sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_EDIT_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

Update_ToDB = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Update_ToDB")
   Err.Raise gErrhandler.LastErrNo, "Update_ToDB", gErrhandler.LastErrMsg
End Function


Private Function LoadData(ByRef Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
LoadData = False

mCArray.Clear

pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "FLAG_DISPOSAL", "Y") Then GoTo BEFORE_EXIT
'If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT

mServiceName = "E8_LstReasonDisposal"
'rcode = gSASc.CallService(mServiceName, pSASD, CALL_SERVICE_TIMEOUT)
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
If rcode <= 0 Then
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
      '..............
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, "ROW_COUNT")
Rowcount = val(sData)

ReDim pData(CONST_COL_COUNT - 1) As String

For i = 0 To Rowcount - 1
   pData(CONST_NO) = i + 1
   pData(CONST_REASON_ID) = gSaSc.SASDGetValue(rcode, "REASON_DISPOSAL_ID" & "[" & i & "]")
   pData(CONST_REASON) = gSaSc.SASDGetValue(rcode, "REASON_DISPOSAL_NAME" & "[" & i & "]")
   pData(CONST_MARK) = gSaSc.SASDGetValue(rcode, "REMARK" & "[" & i & "]")
   pData(CONST_CHK_USED) = gSaSc.SASDGetValue(rcode, "STATUS" & "[" & i & "]")
   pData(CONST_USR_CRATE) = gSaSc.SASDGetValue(rcode, "CREATE_USER" & "[" & i & "]")
   pData(CONST_USR_DATE_CRATE) = gSaSc.SASDGetValue(rcode, "CREATE_DATETIME" & "[" & i & "]")
   pData(CONST_USR_EDIT) = gSaSc.SASDGetValue(rcode, "UPDATE_USER" & "[" & i & "]")
   pData(CONST_USR_DATE_EDIT) = gSaSc.SASDGetValue(rcode, "UPDATE_DATETIME" & "[" & i & "]")
   
   pData(CONST_USR_DATE_CRATE) = ThaiDate(pData(CONST_USR_DATE_CRATE))
   pData(CONST_USR_DATE_EDIT) = ThaiDate(pData(CONST_USR_DATE_EDIT))
   
   If Trim$(pData(CONST_CHK_USED)) = "Y" Then
      pData(CONST_USED) = "ใช้"
   Else
      pData(CONST_USED) = "ยกเลิก"
   End If
   mCArray.Add pData
Next

mCGridEx.Rebind
LoadData = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function


Private Sub FillData()
On Error GoTo ErrHandle

If mCArray.ItemCount > 0 Then
   If mScreenMode.Mode <> Add Then
     txtReason.Text = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_REASON)
     txtReason.tag = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_REASON_ID)
     txtMark.Text = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_MARK)
     If Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_CHK_USED)) = "Y" Then
         ChkUsed.value = 1
     Else
         ChkUsed.value = 0
     End If
   End If
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   Err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
End Sub

Private Function bSetUI(enScrMode As Enum_ScrMode) As Boolean
On Error GoTo ErrHandle
Dim UI As control
   Select Case enScrMode
      Case Enum_ScrMode.Initial
         cmdAdd.enabled = cBoolTag(cmdAdd.tag)  'True
         cmdEdit.enabled = cBoolTag(cmdEdit.tag)   ' True
         cmdAdd.Visible = True
         cmdEdit.Visible = True
         cmdDelete.Visible = True
         cmdSearch.Visible = False
'         cmdPrint.Visible = True
         cmdSave.Visible = False
         cmdCancel.Visible = False
         cmdExit.Visible = True
         
         If grdEX.ItemCount > 0 Then
            cmdEdit.enabled = cBoolTag(cmdEdit.tag)    'True
            cmdDelete.enabled = cBoolTag(cmdDelete.tag)   'True
         Else
            cmdEdit.enabled = False
            cmdDelete.enabled = False
         End If
         
         grdEX.enabled = True
         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
               UI.Locked = True
               UI.TabStop = False
               UI.Text = ""
               UI.tag = ""
            ElseIf TypeOf UI Is CheckBox Then
               UI.enabled = False
               UI.TabStop = False
               UI.value = 0
            End If
         Next
         
      Case Enum_ScrMode.Add
      
         cmdAdd.enabled = False
         cmdEdit.Visible = False
         cmdDelete.Visible = False
         cmdSearch.Visible = False
'         cmdPrint.Visible = False
         cmdSave.Visible = True
         cmdCancel.Visible = True
         cmdExit.Visible = False
         grdEX.enabled = False
         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
                  UI.Locked = False
                  UI.TabStop = True
                  UI.Text = ""
                  UI.tag = ""
            ElseIf TypeOf UI Is CheckBox Then
                  UI.enabled = True
                  UI.TabStop = True
                  UI.value = 0
            End If
         Next
         
      Case Enum_ScrMode.Edit
      
         cmdAdd.Visible = False
         cmdEdit.enabled = False
         cmdDelete.Visible = False
         cmdSearch.Visible = False
'         cmdPrint.Visible = False
         cmdSave.Visible = True
         cmdCancel.Visible = True
         cmdExit.Visible = False
         grdEX.enabled = False
         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
                  UI.Locked = False
                  UI.TabStop = True
            ElseIf TypeOf UI Is CheckBox Then
                  UI.enabled = True
                  UI.TabStop = True
            End If
         Next
         
   End Select
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "bSetUI")
   Err.Raise gErrhandler.LastErrNo, "bSetUI", gErrhandler.LastErrMsg
End Function

Private Sub grdEX_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call FillData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdEX_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub TxtMark_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtMark)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "TxtMark_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtReason_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtReason)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtReason_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SET_ENABLE_UI(ByVal pBlnEnabled As Boolean, Optional ByVal pNameNotEnabled As String)
On Error GoTo ErrHandle
Dim UI As control

If Me Is Nothing Then GoTo BEFORE_EXIT

For Each UI In Controls
   If TypeOf UI Is SmartTextBox Then
      UI.enabled = pBlnEnabled
   ElseIf TypeOf UI Is CommandButton Then
      If Trim$(pNameNotEnabled) = UI.Name Then
         UI.enabled = Not pBlnEnabled
      Else
         UI.enabled = pBlnEnabled
      End If
   ElseIf TypeOf UI Is CheckBox Then
      UI.enabled = pBlnEnabled
   ElseIf TypeOf UI Is OptionButton Then
      UI.enabled = pBlnEnabled
   ElseIf TypeOf UI Is GridEX Then
      UI.enabled = pBlnEnabled
   End If
Next

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SET_ENABLE_UI")
   Err.Raise gErrhandler.LastErrNo, "SET_ENABLE_UI", gErrhandler.LastErrMsg
End Sub
