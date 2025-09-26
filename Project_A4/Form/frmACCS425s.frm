VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS425s 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาข้อมูล ครุภัณฑ์เครื่องใช้สำนักงาน [ ACCS425s]"
   ClientHeight    =   6810
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   10365
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6810
   ScaleWidth      =   10365
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1460
      Left            =   30
      TabIndex        =   2
      Top             =   60
      Width           =   10275
      Begin VB.ComboBox cboEqtype 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   3000
         Style           =   2  'Dropdown List
         TabIndex        =   13
         Top             =   240
         Width           =   4845
      End
      Begin EMS.SmartTextBox txtEqName 
         Height          =   315
         Left            =   3000
         TabIndex        =   12
         Top             =   960
         Width           =   4815
         _ExtentX        =   8493
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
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
      Begin EMS.SmartTextBox txtEqNoTo 
         Height          =   315
         Left            =   5280
         TabIndex        =   11
         Top             =   600
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxLength       =   3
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
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   365
         Left            =   8850
         TabIndex        =   4
         Top             =   190
         Width           =   1200
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   365
         Left            =   8850
         TabIndex        =   3
         Top             =   600
         Width           =   1200
      End
      Begin EMS.SmartTextBox txtEqNofrom 
         Height          =   315
         Left            =   3000
         TabIndex        =   5
         Top             =   600
         Width           =   1800
         _ExtentX        =   3175
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         InputStyle      =   1
         MaxLength       =   3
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
      Begin VB.Label lblAssetCodeTo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4950
         TabIndex        =   9
         Top             =   660
         Width           =   180
      End
      Begin VB.Label Label106 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อครุภัณฑ์"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   1
         Left            =   2130
         TabIndex        =   8
         Top             =   1020
         Width           =   750
      End
      Begin VB.Label lblAssetCodeFr 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสครุภัณฑ์สำนักงาน"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1440
         TabIndex        =   7
         Top             =   660
         Width           =   1500
      End
      Begin VB.Label lblEqtype 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ประเภทครุภัณฑ์"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1770
         TabIndex        =   6
         Top             =   300
         Width           =   1110
      End
   End
   Begin VB.CommandButton cmdEnd 
      Caption         =   "ปิด"
      Height          =   365
      Left            =   9075
      TabIndex        =   1
      Top             =   6375
      Width           =   1230
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   365
      Left            =   30
      TabIndex        =   0
      Top             =   6375
      Width           =   1230
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4800
      Left            =   30
      TabIndex        =   10
      Top             =   1530
      Width           =   10275
      _ExtentX        =   18124
      _ExtentY        =   8467
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      TabKeyBehavior  =   1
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
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmACCS425s.frx":0000
      FormatStyle(2)  =   "frmACCS425s.frx":015C
      FormatStyle(3)  =   "frmACCS425s.frx":020C
      FormatStyle(4)  =   "frmACCS425s.frx":02C0
      FormatStyle(5)  =   "frmACCS425s.frx":0398
      FormatStyle(6)  =   "frmACCS425s.frx":0450
      FormatStyle(7)  =   "frmACCS425s.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmACCS425s.frx":0550
   End
End
Attribute VB_Name = "frmACCS425s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS425s"
Private Const SCREEN_ID = "ACCS425s"
Private Const TITLE_NAME = "ค้นหาข้อมูล ครุภัณฑ์เครื่องใช้สำนักงาน"


Private mOffTypeData() As OffEqType
Private Enum GCOL
   C_OFF_EQ_TYPE_CODE
   C_OFF_EQ_TYPE_NAME
   C_ASSET_OFF_EQ_CODE
   C_ASSET_OFF_EQ_NAME
   C_ASSET_USEFUL_LIFE
   C_UNIT_SHORT_NAME
   C_USE_FLAG
   C_ASSET_OFF_EQ_ID
   C_INTANGIBLE_FLAG
   C_COUNT
End Enum

Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private mData() As String

Private mSelected As Boolean
Private mOffTypeCode As String
Private mOffTypeName As String
Private mOffEQCode As String
Private mOffEqID As String
Private mOffEqName As String
Private mUsefullife As String
Private mUnitName As String
Private mUseFlag As String
Private mIntangibleflag As String
Private mRptCondition As Boolean
Private mOffTypeFr As String
Private mOffTypeTo As String

'###############################################
'##                                              Property                                                    ##
'###############################################

Public Property Let P_DATA(ByVal rowCount As Integer, ByRef pData() As String)
   ReDim mData(GCOL.C_COUNT, rowCount) As String
   mData = pData
   Call LoadDataEX(rowCount)
   Call SetFormEx
End Property

Public Property Let RptCondition(pData As Boolean)
   mRptCondition = pData
End Property

Public Property Let OffTypeFr(pData As String)
   mOffTypeFr = pData
End Property

Public Property Let OffTypeTo(pData As String)
   mOffTypeTo = pData
End Property

Public Property Get P_SELECTED() As Boolean
   P_SELECTED = mSelected
End Property

Public Property Get P_OFF_EQ_TYPE_CODE() As String
   P_OFF_EQ_TYPE_CODE = mOffTypeCode
End Property

Public Property Get P_OFF_EQ_TYPE_NAME() As String
   P_OFF_EQ_TYPE_NAME = mOffTypeName
End Property

Public Property Get P_ASSET_OFF_EQ_CODE() As String
   P_ASSET_OFF_EQ_CODE = mOffEQCode
End Property

Public Property Get P_ASSET_OFF_EQ_ID() As String
   P_ASSET_OFF_EQ_ID = mOffEqID
End Property

Public Property Get P_ASSET_OFF_EQ_NAME() As String
   P_ASSET_OFF_EQ_NAME = mOffEqName
End Property

Public Property Get P_UNIT_SHORT_NAME() As String
   P_UNIT_SHORT_NAME = mUnitName
End Property

Public Property Get P_USE_FLAG() As String
   P_USE_FLAG = mUseFlag
End Property

Public Property Get P_ASSET_USEFUL_LIFE() As String
   P_ASSET_USEFUL_LIFE = mUsefullife
End Property

Public Property Get P_INTANGIBLE_FLAG() As String
   P_INTANGIBLE_FLAG = mIntangibleflag
End Property


Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   
   Call ClearCondition
   Call ClearGrid
   
   If mRptCondition Then
      Call CtrlSetFocus(txtEqNofrom)
   Else
      Call CtrlSetFocus(cboEqtype)
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cmdEnd_Click()
On Error GoTo ErrHandle
   
   mSelected = False
   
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

'###############################################
'##                                          Form Event                                                  ##
'###############################################

Private Sub Form_Load()
On Error GoTo ErrHandle

   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.lockUI Then Exit Sub

   Call InitForm_Style(Me, blnSetGrid:=True)
   Call InitialGrid
   Call SetControlProperty
   Call SetTabIndex
   Call InitialData

   If mRptCondition Then
        lblEqtype.Visible = False
        cboEqtype.Visible = False
   Else
        lblEqtype.Visible = True
        cboEqtype.Visible = True
   End If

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

'###############################################
'##                                Command Button Event                                    ##
'###############################################

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If Not ValidateCondition Then
      GoTo BEFORE_EXIT
   End If
   
   If Not ListAssetDoc Then
      GoTo BEFORE_EXIT
   End If
   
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



Private Sub cmdChoose_Click()
On Error GoTo ErrHandle

   Call ChooseClick
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   
   mSelected = False
   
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


'###############################################
'##                                     Common Event                                               ##
'###############################################


Private Sub grdData_DblClick()
On Error GoTo ErrHandle

   Call ChooseClick
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboEqtype_Click()
On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboEqtype_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEqNofrom_Change()
On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEqNofrom_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEqNofrom_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtEqNofrom)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEqNofrom_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEqNoTo_Change()
On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEqNoTo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEqNoTo_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtEqNoTo)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEqNoTo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEqName_Change()
On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEqName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEqName_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtEqName)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEqName_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'###############################################
'##                                         Sub & Function                                            ##
'###############################################

Private Sub InitialGrid()
On Error GoTo ErrHandle
   
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, False, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสประเภทครุภัณฑ์", 15, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทครุภัณฑ์", 30, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสครุภัณฑ์สำนักงาน", 18, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อครุภัณฑ์", 30, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อายุการใช้งาน", 13, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 13, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 12, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สินทรัพย์ไม่มีตัวตน", 18, jgexAlignCenter)

   m_TotalWidth = 100

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(GCOL.C_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialGrid")
   Err.Raise gErrhandler.LastErrNo, "InitialGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SetControlProperty()
On Error GoTo ErrHandle

   Dim obj As control
   Dim i As Integer
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.alignMent = vbLeftJustify
         obj.inputStyle = eNormal
         obj.maxLength = 0
         obj.MaxValue = 0
         obj.TabStop = True
      ElseIf TypeOf obj Is MaskEdBox Then
         obj.TabStop = True
      ElseIf TypeOf obj Is CommandButton Then
         obj.TabStop = True
      ElseIf TypeOf obj Is ComboBox Then
         obj.TabStop = True
      End If
   Next
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetControlProperty")
   Err.Raise gErrhandler.LastErrNo, "SetControlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle
   
   Dim Index As Integer
   
    Index = 0
   cboEqtype.tabIndex = Index
   Index = Index + 1

   txtEqNofrom.tabIndex = Index
   Index = Index + 1
   txtEqNoTo.tabIndex = Index
   Index = Index + 1
   txtEqName.tabIndex = Index
   Index = Index + 1
   
   cmdSearch.tabIndex = Index
   Index = Index + 1
   cmdCancel.tabIndex = Index
   Index = Index + 1
   grdData.tabIndex = Index
   Index = Index + 1
   cmdChoose.tabIndex = Index
   Index = Index + 1
   cmdEnd.tabIndex = Index

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub InitialData()
On Error GoTo ErrHandle
   
   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"
   Screen.MousePointer = vbDefault
   mSelected = False
   cmdChoose.Enabled = False
   Call LoadCboData
   
   txtEqNofrom.maxLength = 3
   txtEqNoTo.maxLength = 3
   txtEqName.maxLength = 100
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialData")
   Err.Raise gErrhandler.LastErrNo, "InitialData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearCondition()
On Error GoTo ErrHandle
   
 cboEqtype.listindex = 0
 txtEqNofrom.Text = ""
 txtEqNoTo.Text = ""
 txtEqName.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearData")
   Err.Raise gErrhandler.LastErrNo, "ClearData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle
   
   If mCArray.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If
   
   mCArray.Clear
   mCGridEx.Rebind
   
   cmdChoose.Enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ChooseClick()
On Error GoTo ErrHandle
   
   If mCArray.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If
   
   mSelected = True
   mOffTypeCode = mCArray(grdData.row, GCOL.C_OFF_EQ_TYPE_CODE)
   mOffTypeName = mCArray(grdData.row, GCOL.C_OFF_EQ_TYPE_NAME)
   mOffEQCode = mCArray(grdData.row, GCOL.C_ASSET_OFF_EQ_CODE)
   mOffEqID = mCArray(grdData.row, GCOL.C_ASSET_OFF_EQ_ID)
   mOffEqName = mCArray(grdData.row, GCOL.C_ASSET_OFF_EQ_NAME)
   
   mUseFlag = mCArray(grdData.row, GCOL.C_USE_FLAG)
   mUsefullife = mCArray(grdData.row, GCOL.C_ASSET_USEFUL_LIFE)
   mUnitName = mCArray(grdData.row, GCOL.C_UNIT_SHORT_NAME)
   mIntangibleflag = mCArray(grdData.row, GCOL.C_INTANGIBLE_FLAG)
   
   Unload Me
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChooesClick")
   Err.Raise gErrhandler.LastErrNo, "ChooesClick", gErrhandler.LastErrMsg
End Sub

Private Function ValidateCondition() As Boolean
On Error GoTo ErrHandle
   
   Dim enErrType As Enum_ErrorType
   
   ValidateCondition = False
   
   
   If Not AccValidate_TextBox_FromTo(txtEqNofrom, txtEqNoTo, lblAssetCodeFr.Caption, lblAssetCodeFr.Caption & " ถึง", , False) Then
         mLock.UnlockUI
         txtEqNofrom.SetFocus
         GoTo BEFORE_EXIT
   End If
   ValidateCondition = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateCondition")
   Err.Raise gErrhandler.LastErrNo, "ValidateCondition", gErrhandler.LastErrMsg
End Function

Private Function ListAssetDoc() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim strData() As String
   Dim cls As clsPipeData

   ListAssetDoc = False
   
   strServiceName = "A4_SrhAssetOffEq"
   
   mCArray.Clear
   mCGridEx.Rebind

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If mRptCondition Then
        If Not SASDAddVar(gSaSc, lngSin, "OFF_EQ_TYPE_ID", "") Then GoTo BEFORE_EXIT
        If Not SASDAddVar(gSaSc, lngSin, "OFF_EQ_TYPE_FR", mOffTypeFr) Then GoTo BEFORE_EXIT
        If Not SASDAddVar(gSaSc, lngSin, "OFF_EQ_TYPE_TO", mOffTypeTo) Then GoTo BEFORE_EXIT
   Else
        If Not SASDAddVar(gSaSc, lngSin, "OFF_EQ_TYPE_ID", mOffTypeData(cboEqtype.listindex).id) Then GoTo BEFORE_EXIT
        If Not SASDAddVar(gSaSc, lngSin, "OFF_EQ_TYPE_FR", "") Then GoTo BEFORE_EXIT
        If Not SASDAddVar(gSaSc, lngSin, "OFF_EQ_TYPE_TO", "") Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSaSc, lngSin, "ASSET_OFF_EQ_CODE_FROM", txtEqNofrom.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ASSET_OFF_EQ_CODE_TO", txtEqNoTo.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ASSET_OFF_EQ_NAME", txtEqName.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "USE_FLAG", "Y") Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If

   lngRowCount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
   lngColCount = val(SASDGetValue(gSaSc, lngSout, "COL_COUNT"))
   ReDim strData(GCOL.C_COUNT) As String
   Set cls = New clsPipeData
   
   With cls
      If Not .init(gSaSc, columnpipe, lngRowCount, GCOL.C_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If

      Call .SetValue(GCOL.C_ASSET_OFF_EQ_ID, "ASSET_OFF_EQ_ID")
      Call .SetValue(GCOL.C_ASSET_OFF_EQ_CODE, "ASSET_OFF_EQ_CODE")
      Call .SetValue(GCOL.C_ASSET_OFF_EQ_NAME, "ASSET_OFF_EQ_NAME")
      Call .SetValue(GCOL.C_OFF_EQ_TYPE_CODE, "OFF_EQ_TYPE_CODE")
      Call .SetValue(GCOL.C_OFF_EQ_TYPE_NAME, "OFF_EQ_TYPE_NAME")
      Call .SetValue(GCOL.C_ASSET_USEFUL_LIFE, "ASSET_USEFUL_LIFE")
      Call .SetValue(GCOL.C_UNIT_SHORT_NAME, "UNIT_SHORT_NAME")
      Call .SetValue(GCOL.C_USE_FLAG, "USE_FLAG")
      Call .SetValue(GCOL.C_INTANGIBLE_FLAG, "INTANGIBLE_FLAG")


      For i = 1 To lngRowCount
                  strData(GCOL.C_ASSET_OFF_EQ_ID) = .GetValue(GCOL.C_ASSET_OFF_EQ_ID)
                  strData(GCOL.C_ASSET_OFF_EQ_CODE) = .GetValue(GCOL.C_ASSET_OFF_EQ_CODE)
                  strData(GCOL.C_ASSET_OFF_EQ_NAME) = .GetValue(GCOL.C_ASSET_OFF_EQ_NAME)
                  strData(GCOL.C_OFF_EQ_TYPE_CODE) = .GetValue(GCOL.C_OFF_EQ_TYPE_CODE)
                  strData(GCOL.C_OFF_EQ_TYPE_NAME) = .GetValue(GCOL.C_OFF_EQ_TYPE_NAME)
                  strData(GCOL.C_ASSET_USEFUL_LIFE) = Format_Number(.GetValue(GCOL.C_ASSET_USEFUL_LIFE), 0)
                  strData(GCOL.C_UNIT_SHORT_NAME) = .GetValue(GCOL.C_UNIT_SHORT_NAME)
                  strData(GCOL.C_USE_FLAG) = .GetValue(GCOL.C_USE_FLAG)
                  strData(GCOL.C_INTANGIBLE_FLAG) = .GetValue(GCOL.C_INTANGIBLE_FLAG)
                  
                  If strData(GCOL.C_INTANGIBLE_FLAG) = "Y" Then
                     strData(GCOL.C_INTANGIBLE_FLAG) = "เป็น"
                  Else
                     strData(GCOL.C_INTANGIBLE_FLAG) = "ไม่เป็น"
                  End If
                  
                  If strData(GCOL.C_USE_FLAG) = "Y" Then
                  strData(GCOL.C_USE_FLAG) = "ใช้งาน"
                  mCArray.Add (strData)
                  Else: If strData(GCOL.C_USE_FLAG) = "N" Then strData(GCOL.C_USE_FLAG) = "ยกเลิก"
                  End If
                  
                 ' If Not mCArray.Add(strData) Then
                 '    GoTo BEFORE_EXIT
                 ' End If
      Next i
   End With
   
   mCGridEx.Rebind
   
   ListAssetDoc = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ListAssetDoc")
   Err.Raise gErrhandler.LastErrNo, "ListAssetDoc", gErrhandler.LastErrMsg
End Function

Private Function LoadCboData() As Boolean
On Error GoTo ErrHandle


  Call LoadCboOffEqType(cboEqtype, mOffTypeData, False)
  cboEqtype.listindex = 0
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadCboData")
   Err.Raise gErrhandler.LastErrNo, "LoadCboData", gErrhandler.LastErrMsg
End Function

Private Sub LoadDataEX(ByVal rowCount As Integer)
   Dim i As Long
   Dim strData(GCOL.C_COUNT) As String
   mCArray.Clear
   For i = 0 To rowCount
        strData(GCOL.C_ASSET_OFF_EQ_ID) = mData(GCOL.C_ASSET_OFF_EQ_ID, i)
        strData(GCOL.C_ASSET_OFF_EQ_CODE) = mData(GCOL.C_ASSET_OFF_EQ_CODE, i)
        strData(GCOL.C_ASSET_OFF_EQ_NAME) = mData(GCOL.C_ASSET_OFF_EQ_NAME, i)
        strData(GCOL.C_OFF_EQ_TYPE_CODE) = mData(GCOL.C_OFF_EQ_TYPE_CODE, i)
        strData(GCOL.C_OFF_EQ_TYPE_NAME) = mData(GCOL.C_OFF_EQ_TYPE_NAME, i)
        strData(GCOL.C_ASSET_USEFUL_LIFE) = Format_Number(mData(GCOL.C_ASSET_USEFUL_LIFE, i), 0)
        strData(GCOL.C_UNIT_SHORT_NAME) = mData(GCOL.C_UNIT_SHORT_NAME, i)
        strData(GCOL.C_USE_FLAG) = mData(GCOL.C_USE_FLAG, i)
        strData(GCOL.C_INTANGIBLE_FLAG) = mData(GCOL.C_INTANGIBLE_FLAG, i)
                  
        If strData(GCOL.C_INTANGIBLE_FLAG) = "Y" Then
           strData(GCOL.C_INTANGIBLE_FLAG) = "เป็น"
        Else
           strData(GCOL.C_INTANGIBLE_FLAG) = "ไม่เป็น"
        End If
                  
        If strData(GCOL.C_USE_FLAG) = "Y" Then
            strData(GCOL.C_USE_FLAG) = "ใช้งาน"
            mCArray.Add (strData)
        End If
   Next i
   mCGridEx.Rebind
End Sub

Private Sub SetFormEx()
    Frame1.Enabled = False
    Frame1.Visible = False
    grdData.Top = 30
    grdData.Height = grdData.Height + 1500
    cmdChoose.Enabled = True
End Sub
