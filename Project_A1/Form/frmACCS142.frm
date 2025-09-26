VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS142 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาข้อมูลผู้ขาย [frmACCS142]"
   ClientHeight    =   7095
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   9495
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7095
   ScaleWidth      =   9495
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   6615
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   9495
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   1185
         Left            =   150
         TabIndex        =   3
         Top             =   120
         Width           =   9225
         Begin VB.CommandButton cmdClearCon 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   285
            Left            =   7740
            TabIndex        =   5
            Top             =   600
            Width           =   1335
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   285
            Left            =   7740
            TabIndex        =   4
            Top             =   255
            Width           =   1335
         End
         Begin EMS.SmartTextBox txtCusCode 
            Height          =   315
            Left            =   1950
            TabIndex        =   7
            Top             =   270
            Width           =   915
            _ExtentX        =   1614
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxLength       =   4
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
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
         Begin EMS.SmartTextBox txtCusName 
            Height          =   315
            Left            =   1950
            TabIndex        =   9
            Top             =   630
            Width           =   4245
            _ExtentX        =   7488
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxLength       =   100
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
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
         Begin VB.Label lblCusName 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชื่อผู้จำหน่าย / ผู้รับจ้าง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   60
            TabIndex        =   10
            Top             =   660
            Width           =   1815
         End
         Begin VB.Label lblCusCode 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "รหัสผู้จำหน่าย / ผู้รับจ้าง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   60
            TabIndex        =   8
            Top             =   300
            Width           =   1815
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   5175
         Left            =   150
         TabIndex        =   6
         Top             =   1380
         Width           =   9210
         _ExtentX        =   16245
         _ExtentY        =   9128
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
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
         FormatStyle(1)  =   "frmACCS142.frx":0000
         FormatStyle(2)  =   "frmACCS142.frx":015C
         FormatStyle(3)  =   "frmACCS142.frx":020C
         FormatStyle(4)  =   "frmACCS142.frx":02C0
         FormatStyle(5)  =   "frmACCS142.frx":0398
         FormatStyle(6)  =   "frmACCS142.frx":0450
         ImageCount      =   0
         PrinterProperties=   "frmACCS142.frx":0530
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   8050
      TabIndex        =   1
      Top             =   6660
      Width           =   1335
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   150
      TabIndex        =   0
      Top             =   6660
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS142"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS142"
Private Const SCREEN_ID = "ACCS142"
Private Const TITLE_NAME = "ค้นหาข้อมูลผู้ขาย"

Private Enum col
   C_ID = 0
   C_CUS_CODE
   C_CUS_NAME
   C_CUS_STATUS
   C_COUNT
End Enum

Private mCGridEX As CGridEX
Private mCArray As CgrdArray

Private mSelected As Boolean
Private mOrgID As String
Private SupplierID As String
Private SupplierCode As String
Private SupplierName As String

Public Property Get P_SUPPLIER_ID() As String
   P_SUPPLIER_ID = SupplierID
End Property

Public Property Let g_Org_ID(value As String)
   mOrgID = value
End Property

Public Property Get P_SUPPLIER_CODE() As String
   P_SUPPLIER_CODE = SupplierCode
End Property

Public Property Get P_SUPPLIER_NAME() As String
   P_SUPPLIER_NAME = SupplierName
End Property

Public Property Get P_SELECTED() As Boolean
   P_SELECTED = mSelected
End Property

'##################################################################
'#                                                                #
'#                        FUNCTION ZONE                           #
'#                                                                #
'##################################################################

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ID", 1, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสผู้จำหน่าย / ผู้รับจ้าง", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อผู้จำหน่าย / ผู้รับจ้าง", 9, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 3, jgexAlignCenter)
   
   m_TotalWidth = 15
   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, GRID_ROW_HEADER_WIDTH)
   Call mCArray.init(col.C_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim rowCount As Long
Dim pData() As String
Dim sServiceName As String
Dim i As Long
Dim cls As clsPipeData

Dim sCusCode As String
Dim sCusName As String

LoadData = False
mCArray.Clear
mCGridEX.Rebind

   sServiceName = "A1_LstSupplier"
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mOrgID) Then GoTo BEFORE_EXIT
   
   If txtCusCode.Text <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "SUPPLIER_CODE", Trim$(txtCusCode.Text)) Then GoTo BEFORE_EXIT
   End If
   
   If txtCusName.Text <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "SUPPLIER_NAME", Trim$(txtCusName.Text)) Then GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   rowCount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
   
   Set cls = New clsPipeData
   Call cls.init(gSaSc, ColumnPipe, rowCount, col.C_COUNT, rcode)
   
   Call cls.SetValue(col.C_ID, "SUPPLIER_ID")
   Call cls.SetValue(col.C_CUS_CODE, "SUPPLIER_CODE")
   Call cls.SetValue(col.C_CUS_NAME, "SUPPLIER_NAME")
   Call cls.SetValue(col.C_CUS_STATUS, "STATUS")
   
   ReDim pData(col.C_COUNT) As String
   
   For i = 0 To rowCount - 1
      pData(col.C_ID) = cls.GetValue(col.C_ID)
      pData(col.C_CUS_CODE) = cls.GetValue(col.C_CUS_CODE)
      pData(col.C_CUS_NAME) = cls.GetValue(col.C_CUS_NAME)
      pData(col.C_CUS_STATUS) = IIf(cls.GetValue(col.C_CUS_STATUS) = "Y", "ใช้", "ไม่ใช้")
      
      mCArray.Add pData
   Next i

mCGridEX.Rebind
LoadData = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
ValidateData = False

   If txtCusCode.Text = "" And txtCusName.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, " เงื่อนไขในการค้นหา "), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtCusCode.Visible = True And txtCusCode.Enabled = True Then
         txtCusCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub InitCtrlProperty()
On Error GoTo ErrHandle
Dim TabIndex As Integer

   Call SetSmartTextBoxProperty(txtCusCode, TabIndex, , , gMaxLengthSupplierCode)
   Call SetSmartTextBoxProperty(txtCusName, TabIndex, , , gMaxLengthName)

   Call SetCtrlProperty(cmdSearch, TabIndex)
   Call SetCtrlProperty(cmdClearCon, TabIndex)

   Call SetCtrlProperty(grdData, TabIndex)

   Call SetCtrlProperty(cmdChoose, TabIndex)
   Call SetCtrlProperty(cmdExit, TabIndex)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetCtrlProperty")
   Err.Raise gErrhandler.LastErrNo, "SetCtrlProperty", gErrhandler.LastErrMsg
End Sub

'##################################################################
'#                                                                #
'#                      CONTROL EVENT ZONE                        #
'#                                                                #
'##################################################################

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   cmdChoose.Enabled = False

   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not LoadData Then GoTo BEFORE_EXIT
   
   cmdChoose.Enabled = True

BEFORE_EXIT:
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

Private Sub cmdClearCon_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim ctl As control

   For Each ctl In Me.Controls
      If ctl.Enabled And Not ctl.name = "mskOrgCode" Then
         If TypeOf ctl Is SmartTextBox Then
            ctl.Text = ""
         ElseIf TypeOf ctl Is MaskEdBox Then
            ctl.Text = gConstMskDate
         End If
      End If
   Next ctl

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdClearCon_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   Call DoExit
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cmdChoose_Click()
On Error GoTo ErrHandle

   SupplierID = Trim$(mCArray.data(grdData.RowIndex(grdData.row), col.C_ID))
   SupplierCode = Trim$(mCArray.data(grdData.RowIndex(grdData.row), col.C_CUS_CODE))
   SupplierName = Trim$(mCArray.data(grdData.RowIndex(grdData.row), col.C_CUS_NAME))
   mSelected = True
   Call DoExit
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_DblClick()
On Error GoTo ErrHandle

   If mCArray.ItemCount <= 0 Then GoTo BEFORE_EXIT
   If grdData.row > grdData.ItemCount Then GoTo BEFORE_EXIT

   SupplierID = Trim$(mCArray.data(grdData.RowIndex(grdData.row), col.C_ID))
   SupplierCode = Trim$(mCArray.data(grdData.RowIndex(grdData.row), col.C_CUS_CODE))
   SupplierName = Trim$(mCArray.data(grdData.RowIndex(grdData.row), col.C_CUS_NAME))
   mSelected = True
   Call DoExit
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'##################################################################
'#                                                                #
'#                       FORM EVENT ZONE                          #
'#                                                                #
'##################################################################

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   
   Me.tag = SCREEN_ID
   Me.Caption = SetFormCaption(TITLE_NAME, SCREEN_ID)
   
   Call InitForm_Style(Me, True, True)
   Call InitGrid
   Call InitCtrlProperty
   
   cmdChoose.Enabled = False
   
   If mOrgID = "" Then mOrgID = gUser.ORG_ID
   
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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmACCS142 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtCusCode_Change()
On Error GoTo ErrHandle

   mCArray.Clear
   mCGridEX.Rebind
   
   cmdChoose.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCusCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtCusName_Change()
On Error GoTo ErrHandle

   mCArray.Clear
   mCGridEX.Rebind

   cmdChoose.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCusName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
