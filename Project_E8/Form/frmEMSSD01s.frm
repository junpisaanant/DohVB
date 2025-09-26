VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSSD01s 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาจน. 5"
   ClientHeight    =   5340
   ClientLeft      =   2685
   ClientTop       =   2070
   ClientWidth     =   8385
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5340
   ScaleWidth      =   8385
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1155
      Left            =   60
      TabIndex        =   7
      Top             =   120
      Width           =   8235
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   6780
         TabIndex        =   2
         Top             =   240
         Width           =   1335
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   375
         Left            =   6780
         TabIndex        =   3
         Top             =   645
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtDocNo 
         Height          =   315
         Left            =   5220
         TabIndex        =   1
         Top             =   435
         Width           =   1425
         _ExtentX        =   2514
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         MaxValue        =   0
         MaxLength       =   40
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
      Begin EMS.SmartTextBox txtYear 
         Height          =   315
         Left            =   2025
         TabIndex        =   0
         Top             =   450
         Width           =   705
         _ExtentX        =   1244
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         InputStyle      =   1
         MaxValue        =   0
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
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ประจำปีงบประมาณ "
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   645
         TabIndex        =   9
         Top             =   495
         Width           =   1350
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่บันทึกข้อความ จน.5 "
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3345
         TabIndex        =   8
         Top             =   480
         Width           =   1785
      End
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   5
      Top             =   4860
      Width           =   1230
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   7080
      TabIndex        =   6
      Top             =   4860
      Width           =   1230
   End
   Begin GridEX20.GridEX gridEx 
      Height          =   3465
      Left            =   60
      TabIndex        =   4
      Top             =   1335
      Width           =   8205
      _ExtentX        =   14473
      _ExtentY        =   6112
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
      RowHeaders      =   -1  'True
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSSD01s.frx":0000
      FormatStyle(2)  =   "frmEMSSD01s.frx":015C
      FormatStyle(3)  =   "frmEMSSD01s.frx":020C
      FormatStyle(4)  =   "frmEMSSD01s.frx":02C0
      FormatStyle(5)  =   "frmEMSSD01s.frx":0398
      FormatStyle(6)  =   "frmEMSSD01s.frx":0450
      ImageCount      =   0
      PrinterProperties=   "frmEMSSD01s.frx":0530
   End
End
Attribute VB_Name = "frmEMSSD01s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSSD01s"
Private Const TITLE_NAME = "ค้นหาเลขที่บันทึกข้อความ จน.5"
Private Const SCREEN_ID = "EMSSD01s"

Private mCArray As CgrdArray
Private mCGridEx As CGridEX

'################ JN1 #######################

Private Enum GCOL
   C_BUDGET_YEAR
   C_DOC_NO
   C_DOC_DATE
   C_CREATE_USER
   C_CREATE_DATE
   C_UPDATE_USER
   C_UPDATE_DATE
   
   C_ORG_CODE
   C_ORG_SUBCODE
   C_PRODUCT_TYPE
   C_JN5_ID
   C_ORG_NAME
   
   C_COUNT
End Enum

Private mServiceName As String
Private mDlgResult As VbMsgBoxResult

Private m_strJN5_ID As String
Private m_strPRODUCT_TYPE As String
Private m_blnALL_ORG As Boolean
Private m_strBUDGET_YEAR As String
Private m_strDOC_NO As String
Private m_strDOC_DATE As String
Private m_strORG_FULLCODE As String
Private m_strORG_NAME As String
Private m_strSearchOption As String

Public Property Let gSearchOption(ByVal strValue As String)
   m_strSearchOption = strValue
End Property

Public Property Let PRODUCT_TYPE(strValue As String)
   m_strPRODUCT_TYPE = strValue
End Property

Public Property Let ALL_ORG(strValue As Boolean)
   m_blnALL_ORG = strValue
End Property

Public Property Get BUDGET_YEAR() As String
   BUDGET_YEAR = m_strBUDGET_YEAR
End Property

Public Property Get DOC_DATE() As String
   DOC_DATE = m_strDOC_DATE
End Property

Public Property Get DOC_NO() As String
   DOC_NO = m_strDOC_NO
End Property

Public Property Get JN5_ID() As String
   JN5_ID = m_strJN5_ID
End Property

Public Property Get PRODUCT_TYPE() As String
   PRODUCT_TYPE = m_strPRODUCT_TYPE
End Property

Public Property Get ORG_FULLCODE() As String
   ORG_FULLCODE = m_strORG_FULLCODE
End Property

Public Property Get ORG_NAME() As String
   ORG_NAME = m_strORG_NAME
End Property

Public Property Get gDialogResult() As VbMsgBoxResult
   gDialogResult = mDlgResult
End Property

Public Sub ClearScreen()
   On Error GoTo ErrHandle

   txtDocNo.Text = ""
   txtYear.Text = ""

   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEx.Rebind
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearScreen")
   Err.Raise gErrhandler.LastErrNo, "ClearScreen", gErrhandler.LastErrMsg
End Sub

Private Sub DoExit()
   On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Function FillData() As Boolean
   On Error GoTo ErrHandle

   FillData = False

   m_strJN5_ID = Trim$(mCArray.data(gridEx.RowIndex(gridEx.Row), GCOL.C_JN5_ID))
   m_strBUDGET_YEAR = Trim$(mCArray.data(gridEx.RowIndex(gridEx.Row), GCOL.C_BUDGET_YEAR))
   m_strDOC_NO = Trim$(mCArray.data(gridEx.RowIndex(gridEx.Row), GCOL.C_DOC_NO))
   m_strDOC_DATE = Trim$(mCArray.data(gridEx.RowIndex(gridEx.Row), GCOL.C_DOC_DATE))

   m_strORG_FULLCODE = Trim$(mCArray.data(gridEx.RowIndex(gridEx.Row), GCOL.C_ORG_CODE)) & Trim$(mCArray.data(gridEx.RowIndex(gridEx.Row), GCOL.C_ORG_SUBCODE))
   m_strORG_NAME = Trim$(mCArray.data(gridEx.RowIndex(gridEx.Row), GCOL.C_ORG_NAME))
   m_strPRODUCT_TYPE = Trim$(mCArray.data(gridEx.RowIndex(gridEx.Row), GCOL.C_PRODUCT_TYPE))
   
   FillData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   Err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
End Function

Private Sub InitGrid()
   On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Call Grid_Init_Default(gridEx, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบประมาณ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่บันทึกข้อความ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้สร้าง", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่สร้าง", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้แก้ไข", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่แก้ไข", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "JN5_ID", 0, jgexAlignLeft, , , False)
   m_TotalWidth = 18
   
   Call CrateGrid(gridEx, m_GXColumns, m_TotalWidth)

   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   Call mCArray.init(GCOL.C_COUNT)
   Call mCGridEx.InitObject(gridEx, mCArray, , False)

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
   Dim sServiceName As String
   
   Dim lngRowCount As Long, lngI As Long
   Dim pData() As String
   Dim cls As clsPipeData
   
   Dim sBudgetYear As String
   Dim sJN5_NO As String
   
   LoadData = False
   mCArray.Clear
   
   sBudgetYear = Trim$(txtYear.Text)
   sJN5_NO = Trim$(txtDocNo.Text)
   
   ' Call Service Staff -----------------------------------
   sServiceName = "E13_LstJN5"
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   If m_blnALL_ORG Then
      If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", "") Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "PRODUCT_TYPE", m_strPRODUCT_TYPE) Then GoTo BEFORE_EXIT

   If sBudgetYear <> "" Then
      If Not SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", sBudgetYear) Then GoTo BEFORE_EXIT
   End If
   
   If sJN5_NO <> "" Then
      If Not SASDAddVar(gSaSc, lngSin, "DOC_NO", sJN5_NO) Then GoTo BEFORE_EXIT
   End If
   
   If m_strSearchOption <> "" Then
      If Not SASDAddVar(gSaSc, lngSin, "STATE", m_strSearchOption) Then GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   lngRowCount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
   If lngRowCount = 0 Then GoTo BEFORE_EXIT
   
   
   ReDim pData(GCOL.C_COUNT) As String
   Set cls = New clsPipeData
   With cls
   
      If Not .init(gSaSc, ColumnPipe, lngRowCount, GCOL.C_COUNT, lngSout) Then GoTo BEFORE_EXIT
   
      Call .SetValue(GCOL.C_BUDGET_YEAR, "BUDGET_YEAR")
      Call .SetValue(GCOL.C_DOC_NO, "DOC_NO")
      Call .SetValue(GCOL.C_DOC_DATE, "DOC_DATE")
      
      Call .SetValue(GCOL.C_CREATE_USER, "JN5_CREATE_USER")
      Call .SetValue(GCOL.C_CREATE_DATE, "JN5_CREATE_DATETIME")
      
      Call .SetValue(GCOL.C_UPDATE_USER, "JN5_UPDATE_USER")
      Call .SetValue(GCOL.C_UPDATE_DATE, "JN5_UPDATE_DATETIME")
      
      Call .SetValue(GCOL.C_ORG_CODE, "ORG_CODE")
      Call .SetValue(GCOL.C_ORG_SUBCODE, "ORG_SUBCODE")
      Call .SetValue(GCOL.C_PRODUCT_TYPE, "PRODUCT_TYPE")
      
      Call .SetValue(GCOL.C_JN5_ID, "JN5_ID")
      Call .SetValue(GCOL.C_ORG_NAME, "ORG_NAME")

      For lngI = 1 To lngRowCount
      
         pData(GCOL.C_BUDGET_YEAR) = .GetValue(GCOL.C_BUDGET_YEAR)
         
         pData(GCOL.C_DOC_NO) = .GetValue(GCOL.C_DOC_NO)
         pData(GCOL.C_DOC_DATE) = ThaiDate(.GetValue(GCOL.C_DOC_DATE))
         
         pData(GCOL.C_CREATE_USER) = .GetValue(GCOL.C_CREATE_USER)
         pData(GCOL.C_CREATE_DATE) = ThaiDate(.GetValue(GCOL.C_CREATE_DATE))
         
         pData(GCOL.C_UPDATE_USER) = .GetValue(GCOL.C_UPDATE_USER)
         pData(GCOL.C_UPDATE_DATE) = ThaiDate(.GetValue(GCOL.C_UPDATE_DATE))
         
         pData(GCOL.C_ORG_CODE) = .GetValue(GCOL.C_ORG_CODE)
         pData(GCOL.C_ORG_SUBCODE) = .GetValue(GCOL.C_ORG_SUBCODE)
         pData(GCOL.C_PRODUCT_TYPE) = .GetValue(GCOL.C_PRODUCT_TYPE)
         
         pData(GCOL.C_JN5_ID) = .GetValue(GCOL.C_JN5_ID)
         pData(GCOL.C_ORG_NAME) = .GetValue(GCOL.C_ORG_NAME)
         
         mCArray.Add pData
      
      Next lngI

   End With
   
   mCGridEx.Rebind
   
   LoadData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub SetLocalMode(ScrMode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case ScrMode
   
      Case Initial
         
         cmdOk.enabled = False
         gridEx.enabled = False
      
      Case Ready
      
         cmdOk.enabled = True
         gridEx.enabled = True
      
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
   On Error GoTo ErrHandle

   ValidateData = False

   If Trim$(txtYear.Text) = "" And Trim$(txtDocNo.Text) = "" Then
      Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Year(txtYear, False) Then
      mLock.UnlockUI
      txtYear.SetFocus
      GoTo BEFORE_EXIT
   End If

   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub Form_Activate()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   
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

Private Sub Form_Load()
   On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call InitForm_Style(Me, True, True, True)
   Call SET_UI
   Call InitGrid
   
   Call ClearScreen
   Call SetLocalMode(Initial)
   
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
   If Not mCArray Is Nothing Then Set mCArray = Nothing
   If Not mCGridEx Is Nothing Then Set mCGridEx = Nothing
   If Not mLock Is Nothing Then Set mLock = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub SET_UI()
   On Error GoTo ErrHandle

   Call CenterForm(Me)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SET_UI")
   Err.Raise gErrhandler.LastErrNo, "SET_UI", gErrhandler.LastErrMsg
End Sub

Private Sub cmdClear_Click()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call ClearScreen
   Call SetLocalMode(Initial)
   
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

Private Sub cmdExit_Click()
   On Error GoTo ErrHandle

   mDlgResult = vbCancel
   Call DoExit

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdExit_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdOk_Click()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If mCArray.ItemCount > 0 Then
      If Not FillData Then GoTo BEFORE_EXIT
      mDlgResult = vbOK
      Call DoExit
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOk_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSearch_Click()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not LoadData Then GoTo BEFORE_EXIT
   
   Call SetLocalMode(Ready)
   
   mLock.UnlockUI
   If gridEx.Visible And gridEx.EditMode Then
      gridEx.SetFocus
   End If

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

Private Sub gridEx_DblClick()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   mDlgResult = vbOK
   Call FillData
   Call DoExit

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdEX_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub gridEx_KeyDown(KeyCode As Integer, Shift As Integer)
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If KeyCode = vbKeyReturn Then
      mDlgResult = vbOK
      Call FillData
      Call DoExit
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdEX_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_Change()
   On Error GoTo ErrHandle

   mCArray.Clear
   mCGridEx.Rebind
   
   Call SetLocalMode(Initial)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_Change()
   On Error GoTo ErrHandle

   mCArray.Clear
   mCGridEx.Rebind
   Call SetLocalMode(Initial)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
