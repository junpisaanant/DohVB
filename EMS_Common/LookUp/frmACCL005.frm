VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCL005 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาข้อมูลผู้จำหน่าย [frmACCL005]"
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
            Height          =   315
            Left            =   7740
            TabIndex        =   5
            Top             =   600
            Width           =   1300
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   315
            Left            =   7740
            TabIndex        =   4
            Top             =   255
            Width           =   1300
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
         FormatStyle(1)  =   "frmACCL005.frx":0000
         FormatStyle(2)  =   "frmACCL005.frx":015C
         FormatStyle(3)  =   "frmACCL005.frx":020C
         FormatStyle(4)  =   "frmACCL005.frx":02C0
         FormatStyle(5)  =   "frmACCL005.frx":0398
         FormatStyle(6)  =   "frmACCL005.frx":0450
         ImageCount      =   0
         PrinterProperties=   "frmACCL005.frx":0530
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
Attribute VB_Name = "frmACCL005"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCL005"
Private Const SCREEN_ID = "ACCL005"
Private Const TITLE_NAME = "ค้นหาข้อมูลผู้จำหน่าย"

Private Enum GCOL
   C_SUPPLIER_CODE
   C_SUPPLIER_NAME
   C_STATUS
   C_SUPPLIER_ID
   C_ADDRESS
   C_PRV_ID
   C_PRV_NAME
   C_POST_CODE
   C_PHONE
   C_FAX
   C_REMARK
   
   C_BOOK_NO
   C_BOOK_NAME
   C_BANK_NAME
   
   C_COUNT
End Enum

Private mCGridEx As CGridEX
Private mCArray As CgrdArray

Private mSelected As Boolean
Private mOrgID As String
Private mSupplierID As String
Private mSupplierCode As String
Private mSupplierName As String
Private mClsSupp As clsSupplier

Public Property Let P_ORG_ID(value As String)
   mOrgID = value
End Property

Public Property Get P_SELECTED() As Boolean
   P_SELECTED = mSelected
End Property

Public Property Get P_SUPPLIER_ID() As String
   P_SUPPLIER_ID = mSupplierID
End Property

Public Property Get P_SUPPLIER_CODE() As String
   P_SUPPLIER_CODE = mSupplierCode
End Property

Public Property Get P_SUPPLIER_NAME() As String
   P_SUPPLIER_NAME = mSupplierName
End Property

Public Property Get P_CLS_SUPPLIER() As clsSupplier
   Set P_CLS_SUPPLIER = mClsSupp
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
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, True, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสผู้จำหน่าย / ผู้รับจ้าง", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อผู้จำหน่าย / ผู้รับจ้าง", 9, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 3, jgexAlignCenter)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "SUPPLIER_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ADDRESS", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PRV_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PRV_NAME", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "POST_CODE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PHONE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "FAX", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "REMARK", 0, jgexAlignCenter, , , False)
   
   m_TotalWidth = 15
   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, GRID_ROW_HEADER_WIDTH)
   Call mCArray.init(GCOL.C_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
   
   Dim lngSin As Long
   Dim lngSout As Long
   Dim rowCount As Long
   Dim pdata() As String
   Dim sServiceName As String
   Dim i As Long
   Dim cls As clsPipeData
   
   Dim sCusCode As String
   Dim sCusName As String
   
   LoadData = False
   mCArray.Clear
   mCGridEx.Rebind

   sServiceName = "A1_LstSupplier"
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", mOrgID) Then GoTo BEFORE_EXIT
   
   If txtCusCode.Text <> "" Then
      If Not SASDAddVar(gSaSc, lngSin, "SUPPLIER_CODE", Trim$(txtCusCode.Text)) Then GoTo BEFORE_EXIT
   End If
   
   If txtCusName.Text <> "" Then
      If Not SASDAddVar(gSaSc, lngSin, "SUPPLIER_NAME", Trim$(txtCusName.Text)) Then GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   rowCount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
   
   Set cls = New clsPipeData
   If Not cls.init(gSaSc, ColumnPipe, rowCount, GCOL.C_COUNT, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   Call cls.SetValue(GCOL.C_SUPPLIER_ID, "SUPPLIER_ID")
   Call cls.SetValue(GCOL.C_SUPPLIER_CODE, "SUPPLIER_CODE")
   Call cls.SetValue(GCOL.C_SUPPLIER_NAME, "SUPPLIER_NAME")
   Call cls.SetValue(GCOL.C_STATUS, "STATUS")
   Call cls.SetValue(GCOL.C_ADDRESS, "ADDRESS")
   Call cls.SetValue(GCOL.C_PRV_ID, "PRV_ID")
   Call cls.SetValue(GCOL.C_PRV_NAME, "PRV_NAME")
   Call cls.SetValue(GCOL.C_POST_CODE, "POST_CODE")
   Call cls.SetValue(GCOL.C_PHONE, "PHONE")
   Call cls.SetValue(GCOL.C_FAX, "FAX")
   Call cls.SetValue(GCOL.C_REMARK, "REMARK")

   Call cls.SetValue(GCOL.C_BOOK_NO, "BOOK_NO")
   Call cls.SetValue(GCOL.C_BOOK_NAME, "BOOK_NAME")
   Call cls.SetValue(GCOL.C_BANK_NAME, "BANK_NAME")

   
   ReDim pdata(GCOL.C_COUNT) As String
   
   For i = 0 To rowCount - 1
      pdata(GCOL.C_SUPPLIER_ID) = cls.GetValue(GCOL.C_SUPPLIER_ID)
      pdata(GCOL.C_SUPPLIER_CODE) = cls.GetValue(GCOL.C_SUPPLIER_CODE)
      pdata(GCOL.C_SUPPLIER_NAME) = cls.GetValue(GCOL.C_SUPPLIER_NAME)
      pdata(GCOL.C_STATUS) = IIf(cls.GetValue(GCOL.C_STATUS) = "Y", "ใช้", "ไม่ใช้")
      pdata(GCOL.C_ADDRESS) = cls.GetValue(GCOL.C_ADDRESS)
      pdata(GCOL.C_PRV_ID) = cls.GetValue(GCOL.C_PRV_ID)
      pdata(GCOL.C_PRV_NAME) = cls.GetValue(GCOL.C_PRV_NAME)
      pdata(GCOL.C_POST_CODE) = cls.GetValue(GCOL.C_POST_CODE)
      pdata(GCOL.C_PHONE) = cls.GetValue(GCOL.C_PHONE)
      pdata(GCOL.C_FAX) = cls.GetValue(GCOL.C_FAX)
      pdata(GCOL.C_REMARK) = cls.GetValue(GCOL.C_REMARK)
      
      pdata(GCOL.C_BOOK_NO) = cls.GetValue(GCOL.C_BOOK_NO)
      pdata(GCOL.C_BOOK_NAME) = cls.GetValue(GCOL.C_BOOK_NAME)
      pdata(GCOL.C_BANK_NAME) = cls.GetValue(GCOL.C_BANK_NAME)
      
      mCArray.Add pdata
   Next i

   mCGridEx.Rebind
   
   LoadData = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub DoExit()
On Error GoTo ErrHandle

   Me.Hide
   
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
      MsgBox GetMsg(Require_Condition), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtCusCode.Visible = True And txtCusCode.Enabled = True Then
         txtCusCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If txtCusCode.Text <> "" Then
      If Not AccValidate_Lengh(txtCusCode.Text, lblCusCode.Caption, 4, 4, True, True) Then
         mLock.UnlockUI
         If txtCusCode.Enabled And txtCusCode.Visible Then
            txtCusCode.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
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
Dim tabIndex As Integer

   Call SetSmartTextBoxProperty(txtCusCode, tabIndex, , , gMaxLengthSupplierCode)
   Call SetSmartTextBoxProperty(txtCusName, tabIndex, , , gMaxLengthName)

   Call SetCtrlProperty(cmdSearch, tabIndex)
   Call SetCtrlProperty(cmdClearCon, tabIndex)

   Call SetCtrlProperty(grdData, tabIndex)

   Call SetCtrlProperty(cmdChoose, tabIndex)
   Call SetCtrlProperty(cmdExit, tabIndex)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetCtrlProperty")
   Err.Raise gErrhandler.LastErrNo, "SetCtrlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub ChooseClick()
On Error GoTo ErrHandle
   
   If grdData.row <= 0 Then
      GoTo BEFORE_EXIT
   End If
   
   mSupplierID = mCArray.data(grdData.rowIndex(grdData.row), GCOL.C_SUPPLIER_ID)
   mSupplierCode = mCArray.data(grdData.rowIndex(grdData.row), GCOL.C_SUPPLIER_CODE)
   mSupplierName = mCArray.data(grdData.rowIndex(grdData.row), GCOL.C_SUPPLIER_NAME)
   
   Set mClsSupp = New clsSupplier
   mClsSupp.P_SUPPLIER_ID = mCArray(grdData.row, GCOL.C_SUPPLIER_ID)
   mClsSupp.P_SUPPLIER_CODE = mCArray(grdData.row, GCOL.C_SUPPLIER_CODE)
   mClsSupp.P_SUPPLIER_NAME = mCArray(grdData.row, GCOL.C_SUPPLIER_NAME)
   mClsSupp.P_ADDRESS = mCArray(grdData.row, GCOL.C_ADDRESS)
   mClsSupp.P_PROVINCE_ID = mCArray(grdData.row, GCOL.C_PRV_ID)
   mClsSupp.P_PROVINCE_NAME = mCArray(grdData.row, GCOL.C_PRV_NAME)
   mClsSupp.P_POST_CODE = mCArray(grdData.row, GCOL.C_POST_CODE)
   mClsSupp.P_PHONE = mCArray(grdData.row, GCOL.C_PHONE)
   mClsSupp.P_FAX = mCArray(grdData.row, GCOL.C_FAX)
   mClsSupp.P_REMARK = mCArray(grdData.row, GCOL.C_REMARK)
   mClsSupp.P_STATUS = mCArray(grdData.row, GCOL.C_STATUS)
   
   mClsSupp.P_GFMIS_BOOK_NO = mCArray(grdData.row, GCOL.C_BOOK_NO)
   mClsSupp.P_GFMIS_BOOK_NAME = mCArray(grdData.row, GCOL.C_BOOK_NAME)
   mClsSupp.P_GFMIS_BANK_NAME = mCArray(grdData.row, GCOL.C_BANK_NAME)
   
   mSelected = True
   Call DoExit
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChooseClick")
   Err.Raise gErrhandler.LastErrNo, "ChooseClick", gErrhandler.LastErrMsg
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

   Call ChooseClick
   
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

   Call ChooseClick
   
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
   
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   
   Me.tag = SCREEN_ID
   Me.Caption = SetFormCaption(TITLE_NAME, SCREEN_ID)
   
   Call InitForm_Style(Me, True, True)
   Call InitGrid
   Call InitCtrlProperty
   
   If mOrgID = "" Then mOrgID = gUser.org_id
   
   cmdChoose.Enabled = False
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
   Set mCGridEx = Nothing
   Set mCArray = Nothing
   Set mClsSupp = Nothing
   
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
   mCGridEx.Rebind
   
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
   mCGridEx.Rebind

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
