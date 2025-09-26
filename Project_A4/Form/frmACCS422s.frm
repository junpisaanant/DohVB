VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS422s 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "ค้นหาข้อมูล ครุภัณฑ์สำรวจ [ACCS422s]"
   ClientHeight    =   6810
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   10365
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6810
   ScaleWidth      =   10365
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   30
      TabIndex        =   12
      Top             =   6390
      Width           =   1230
   End
   Begin VB.CommandButton cmdEnd 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   9075
      TabIndex        =   11
      Top             =   6390
      Width           =   1230
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1245
      Left            =   30
      TabIndex        =   0
      Top             =   0
      Width           =   10275
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   375
         Left            =   8900
         TabIndex        =   5
         Top             =   690
         Width           =   1215
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   8900
         TabIndex        =   4
         Top             =   240
         Width           =   1215
      End
      Begin VB.ComboBox cboSurveyType 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   1680
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   330
         Width           =   3645
      End
      Begin EMS.SmartTextBox txtAssetSurveyCodeName 
         Height          =   315
         Left            =   1680
         TabIndex        =   2
         Top             =   705
         Width           =   3615
         _ExtentX        =   6376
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
      Begin EMS.SmartTextBox txtAssetSurveyCodeTo 
         Height          =   315
         Left            =   7800
         TabIndex        =   3
         Top             =   705
         Width           =   795
         _ExtentX        =   1402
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
      Begin EMS.SmartTextBox txtAssetSurveyCodeFr 
         Height          =   315
         Left            =   6600
         TabIndex        =   6
         Top             =   705
         Width           =   795
         _ExtentX        =   1402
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
      Begin VB.Label lblSurveyType 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ประเภทครุภัณฑ์"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   450
         TabIndex        =   10
         Top             =   390
         Width           =   1110
      End
      Begin VB.Label Label104 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสครุภัณฑ์"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   1
         Left            =   5700
         TabIndex        =   9
         Top             =   765
         Width           =   840
      End
      Begin VB.Label Label106 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อครุภัณฑ์"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   1
         Left            =   810
         TabIndex        =   8
         Top             =   765
         Width           =   750
      End
      Begin VB.Label Label113 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   1
         Left            =   7520
         TabIndex        =   7
         Top             =   765
         Width           =   180
      End
   End
   Begin GridEX20.GridEX grdData 
      Height          =   5040
      Left            =   30
      TabIndex        =   13
      Top             =   1290
      Width           =   10275
      _ExtentX        =   18124
      _ExtentY        =   8890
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
      FormatStyle(1)  =   "frmACCS422s.frx":0000
      FormatStyle(2)  =   "frmACCS422s.frx":015C
      FormatStyle(3)  =   "frmACCS422s.frx":020C
      FormatStyle(4)  =   "frmACCS422s.frx":02C0
      FormatStyle(5)  =   "frmACCS422s.frx":0398
      FormatStyle(6)  =   "frmACCS422s.frx":0450
      FormatStyle(7)  =   "frmACCS422s.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmACCS422s.frx":0550
   End
End
Attribute VB_Name = "frmACCS422s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS422s"
Private Const SCREEN_ID = "ACCS422s"
Private Const TITLE_NAME = "ค้นหาข้อมูล ครุภัณฑ์สำรวจ"


Private mSurveyTypeData() As OffEqType

Private Enum GCOL
   C_SURVEY_TYPE_CODE
   C_SURVEY_TYPE_NAME
   C_ASSET_SURVEY_CODE
   C_ASSET_SURVEY_NAME
   C_USEFUL_LIFE
   C_UNIT_NAME
   C_USE_FLAG
   C_ASSET_SURVEY_ID
   C_COUNT
End Enum

Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private mData() As String

Private mSelected As Boolean
Private mSurveyTypeCode As String
Private mSurveyTypeName As String
Private mAssetSurveyCode As String
Private mAssetSurveyID As String
Private mAssetSurveyName As String
Private mUsefullife As String
Private mUnitName As String
Private mUseflag As String
Private mRptCondition As Boolean
Private mSurveyTypeFr As String
Private mSurveyTypeTo As String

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

Public Property Let SurveyTypeFr(pData As String)
   mSurveyTypeFr = pData
End Property

Public Property Let SurveyTypeTo(pData As String)
   mSurveyTypeTo = pData
End Property

Public Property Get P_SELECTED() As Boolean
   P_SELECTED = mSelected
End Property

Public Property Get P_SURVEY_TYPE_CODE() As String
   P_SURVEY_TYPE_CODE = mSurveyTypeCode
End Property

Public Property Get P_SURVEY_TYPE_NAME() As String
   P_SURVEY_TYPE_NAME = mSurveyTypeName
End Property

Public Property Get P_ASSET_SURVEY_CODE() As String
   P_ASSET_SURVEY_CODE = mAssetSurveyCode
End Property

Public Property Get P_ASSET_SURVEY_ID() As String
   P_ASSET_SURVEY_ID = mAssetSurveyID
End Property

Public Property Get P_ASSET_SURVEY_NAME() As String
   P_ASSET_SURVEY_NAME = mAssetSurveyName
End Property

Public Property Get P_UNIT_NAME() As String
   P_UNIT_NAME = mUnitName
End Property

Public Property Get P_USE_FLAG() As String
   P_USE_FLAG = mUseflag
End Property

Public Property Get P_USEFUL_LIFE() As String
   P_USEFUL_LIFE = mUsefullife
End Property


Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   
   Call ClearCondition
   Call ClearGrid
   cboSurveyType.SetFocus
   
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
        lblSurveyType.Visible = False
        cboSurveyType.Visible = False
   Else
        lblSurveyType.Visible = True
        cboSurveyType.Visible = True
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
   
   If Not A4_LstAssetSurvey Then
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

Private Sub cboSurveyType_Click()
On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboSurveyType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAssetSurveyCodeFr_Change()
On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAssetSurveyCodeFr_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAssetSurveyCodeFr_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtAssetSurveyCodeFr)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAssetSurveyCodeFr_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAssetSurveyCodeTo_Change()
On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAssetSurveyCodeTo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAssetSurveyCodeTo_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtAssetSurveyCodeTo)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAssetSurveyCodeTo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAssetSurveyCodeName_Change()
On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAssetSurveyCodeName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAssetSurveyCodeName_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtAssetSurveyCodeName)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAssetSurveyCodeName_GotFocus")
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

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสประเภทครุภัณฑ์", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทครุภัณฑ์", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสครุภัณฑ์", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อครุภัณฑ์", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อายุการใช้งาน", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ID", 0, jgexAlignCenter, , , False)

   m_TotalWidth = 25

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
   cboSurveyType.tabIndex = Index
   Index = Index + 1

   txtAssetSurveyCodeName.tabIndex = Index
   Index = Index + 1
   txtAssetSurveyCodeFr.tabIndex = Index
   Index = Index + 1
   txtAssetSurveyCodeTo.tabIndex = Index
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
   
   txtAssetSurveyCodeFr.maxLength = 3
   txtAssetSurveyCodeTo.maxLength = 3
   txtAssetSurveyCodeName.maxLength = 100
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialData")
   Err.Raise gErrhandler.LastErrNo, "InitialData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearCondition()
On Error GoTo ErrHandle
   
 cboSurveyType.listindex = 0
 txtAssetSurveyCodeFr.Text = ""
 txtAssetSurveyCodeTo.Text = ""
 txtAssetSurveyCodeName.Text = ""
   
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
   mSurveyTypeCode = mCArray(grdData.row, GCOL.C_SURVEY_TYPE_CODE)
   mSurveyTypeName = mCArray(grdData.row, GCOL.C_SURVEY_TYPE_NAME)
   mAssetSurveyCode = mCArray(grdData.row, GCOL.C_ASSET_SURVEY_CODE)
   mAssetSurveyID = mCArray(grdData.row, GCOL.C_ASSET_SURVEY_ID)
   mAssetSurveyName = mCArray(grdData.row, GCOL.C_ASSET_SURVEY_NAME)
   
   mUseflag = mCArray(grdData.row, GCOL.C_USE_FLAG)
   mUsefullife = mCArray(grdData.row, GCOL.C_USEFUL_LIFE)
   mUnitName = mCArray(grdData.row, GCOL.C_UNIT_NAME)
   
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
   
   
   If Not AccValidate_TextBox_FromTo(txtAssetSurveyCodeFr, txtAssetSurveyCodeTo, "รหัสครุภัณฑ์ จาก", "รหัสครุภัณฑ์ ถึง", , False) Then
         mLock.UnlockUI
         txtAssetSurveyCodeFr.SetFocus
         GoTo BEFORE_EXIT
   End If
   ValidateCondition = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateCondition")
   Err.Raise gErrhandler.LastErrNo, "ValidateCondition", gErrhandler.LastErrMsg
End Function

Private Function A4_LstAssetSurvey() As Boolean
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

   A4_LstAssetSurvey = False
   
   strServiceName = "A4_LstAssetSurvey"
   
   mCArray.Clear
   mCGridEx.Rebind

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If mRptCondition Then
        If Not SASDAddVar(gSaSc, lngSin, "SURVEY_TYPE_ID", "") Then GoTo BEFORE_EXIT
        If Not SASDAddVar(gSaSc, lngSin, "SURVEY_TYPE_FR", mSurveyTypeFr) Then GoTo BEFORE_EXIT
        If Not SASDAddVar(gSaSc, lngSin, "SURVEY_TYPE_TO", mSurveyTypeTo) Then GoTo BEFORE_EXIT
   Else
        If Not SASDAddVar(gSaSc, lngSin, "SURVEY_TYPE_ID", mSurveyTypeData(cboSurveyType.listindex).id) Then GoTo BEFORE_EXIT
        If Not SASDAddVar(gSaSc, lngSin, "SURVEY_TYPE_FR", "") Then GoTo BEFORE_EXIT
        If Not SASDAddVar(gSaSc, lngSin, "SURVEY_TYPE_TO", "") Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSaSc, lngSin, "SURVEY_CODE_FR", Trim$(txtAssetSurveyCodeFr.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "SURVEY_CODE_TO", Trim$(txtAssetSurveyCodeTo.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "SURVEY_NAME", Trim$(txtAssetSurveyCodeName.Text)) Then GoTo BEFORE_EXIT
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

      Call .SetValue(GCOL.C_ASSET_SURVEY_ID, "ASSET_SURVEY_ID")
      Call .SetValue(GCOL.C_ASSET_SURVEY_CODE, "ASSET_SURVEY_CODE")
      Call .SetValue(GCOL.C_ASSET_SURVEY_NAME, "ASSET_SURVEY_NAME")
      Call .SetValue(GCOL.C_SURVEY_TYPE_CODE, "SURVEY_TYPE_CODE")
      Call .SetValue(GCOL.C_SURVEY_TYPE_NAME, "SURVEY_TYPE_NAME")
      Call .SetValue(GCOL.C_USEFUL_LIFE, "USEFUL_LIFE")
      Call .SetValue(GCOL.C_UNIT_NAME, "UNIT_NAME")
      Call .SetValue(GCOL.C_USE_FLAG, "USE_FLAG")

      For i = 1 To lngRowCount
                  strData(GCOL.C_ASSET_SURVEY_ID) = .GetValue(GCOL.C_ASSET_SURVEY_ID)
                  strData(GCOL.C_ASSET_SURVEY_CODE) = .GetValue(GCOL.C_ASSET_SURVEY_CODE)
                  strData(GCOL.C_ASSET_SURVEY_NAME) = .GetValue(GCOL.C_ASSET_SURVEY_NAME)
                  strData(GCOL.C_SURVEY_TYPE_CODE) = .GetValue(GCOL.C_SURVEY_TYPE_CODE)
                  strData(GCOL.C_SURVEY_TYPE_NAME) = .GetValue(GCOL.C_SURVEY_TYPE_NAME)
                  strData(GCOL.C_USEFUL_LIFE) = Format_Number(.GetValue(GCOL.C_USEFUL_LIFE), 0)
                  strData(GCOL.C_UNIT_NAME) = .GetValue(GCOL.C_UNIT_NAME)
                  strData(GCOL.C_USE_FLAG) = .GetValue(GCOL.C_USE_FLAG)
                 
                  If strData(GCOL.C_USE_FLAG) = "Y" Then
                    strData(GCOL.C_USE_FLAG) = "ใช้งาน"
                    mCArray.Add (strData)
                  Else: If strData(GCOL.C_USE_FLAG) = "N" Then strData(GCOL.C_USE_FLAG) = "ยกเลิก"
                  End If
                  
      Next i
   End With
   
   mCGridEx.Rebind
   
   A4_LstAssetSurvey = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "A4_LstAssetSurvey")
   Err.Raise gErrhandler.LastErrNo, "A4_LstAssetSurvey", gErrhandler.LastErrMsg
End Function

Private Function LoadCboData() As Boolean
On Error GoTo ErrHandle


  Call LoadCboSurveyType(cboSurveyType, mSurveyTypeData, False)
  cboSurveyType.listindex = 0
   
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
        strData(GCOL.C_ASSET_SURVEY_ID) = mData(GCOL.C_ASSET_SURVEY_ID, i)
        strData(GCOL.C_ASSET_SURVEY_CODE) = mData(GCOL.C_ASSET_SURVEY_CODE, i)
        strData(GCOL.C_ASSET_SURVEY_NAME) = mData(GCOL.C_ASSET_SURVEY_NAME, i)
        strData(GCOL.C_SURVEY_TYPE_CODE) = mData(GCOL.C_SURVEY_TYPE_CODE, i)
        strData(GCOL.C_SURVEY_TYPE_NAME) = mData(GCOL.C_SURVEY_TYPE_NAME, i)
        strData(GCOL.C_USEFUL_LIFE) = Format_Number(mData(GCOL.C_USEFUL_LIFE, i), 0)
        strData(GCOL.C_UNIT_NAME) = mData(GCOL.C_UNIT_NAME, i)
        strData(GCOL.C_USE_FLAG) = mData(GCOL.C_USE_FLAG, i)
                  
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

