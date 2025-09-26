VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS427s 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   5505
   ClientLeft      =   105
   ClientTop       =   675
   ClientWidth     =   8550
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5505
   ScaleWidth      =   8550
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdEnd 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   7215
      TabIndex        =   2
      Top             =   5060
      Width           =   1230
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   120
      TabIndex        =   1
      Top             =   5060
      Visible         =   0   'False
      Width           =   1230
   End
   Begin GridEX20.GridEX GridData 
      Height          =   4605
      Left            =   120
      TabIndex        =   0
      Top             =   420
      Width           =   8325
      _ExtentX        =   14684
      _ExtentY        =   8123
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
      ColumnsCount    =   3
      Column(1)       =   "frmACCS427s.frx":0000
      Column(2)       =   "frmACCS427s.frx":0148
      Column(3)       =   "frmACCS427s.frx":02A4
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmACCS427s.frx":03CC
      FormatStyle(2)  =   "frmACCS427s.frx":0528
      FormatStyle(3)  =   "frmACCS427s.frx":05D8
      FormatStyle(4)  =   "frmACCS427s.frx":068C
      FormatStyle(5)  =   "frmACCS427s.frx":0764
      FormatStyle(6)  =   "frmACCS427s.frx":081C
      ImageCount      =   0
      PrinterProperties=   "frmACCS427s.frx":08FC
   End
   Begin EMS.SmartTextBox txtOrg_id 
      Height          =   315
      Left            =   1320
      TabIndex        =   3
      TabStop         =   0   'False
      Top             =   60
      Width           =   915
      _ExtentX        =   1614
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
   Begin EMS.SmartTextBox txtOrg_Name 
      Height          =   315
      Left            =   2280
      TabIndex        =   5
      TabStop         =   0   'False
      Top             =   60
      Width           =   4215
      _ExtentX        =   7435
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
   Begin VB.Label Label2 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "หน่วยงาน"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   525
      TabIndex        =   4
      Top             =   120
      Width           =   690
   End
End
Attribute VB_Name = "frmACCS427s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS427s"
Private Const SCREEN_ID = "ACCS427s"
Private Const TITLE_NAME = "ค้นหาการตรวจสอบครุภัณฑ์สำนักงาน"

Private Const FLAG_AUDIT_C_CODE As String = "C"
Private Const FLAG_AUDIT_O_CODE As String = "O"
Private Const FLAG_AUDIT_C_DESC As String = "ยืนยันการตรวจสอบ"
Private Const FLAG_AUDIT_O_DESC As String = "จัดทำข้อมูล"

Private mGridEX As CGridEX
Private mArray As CgrdArray

Private dlgResult As VbMsgBoxResult
Private mFromLoad As Boolean

Private mOffEqAuditId As String

Private Enum COL
   C_BUDGET_YEAR
   C_AUDIT_DATE_FROM
   C_AUDIT_DATE_TO
   C_STATUS_DESC

   C_OFF_EQ_AUDIT_ID
   C_ORG_ID
   C_ORG_CODE
   C_ORG_SUBCODE
   C_ORG_NAME
   C_BUDGET_TYPE
   C_STATUS

   C_COUNT
End Enum

Public Property Get getOffEqAuditId() As String
   getOffEqAuditId = mOffEqAuditId
End Property

Public Property Get getDlgResult() As VbMsgBoxResult
   getDlgResult = dlgResult
End Property

Private Function LoadData() As Boolean
   On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   Dim lngRowCount As Long
   Dim clsPipe As clsPipeData
   Dim pData() As String
   Dim i As Long
 
   LoadData = False

   lngSin = gSaSc.SASDAlloc
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "A4_LstOffEqAudit", lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   lngRowCount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
   
   mArray.Clear
   ReDim pData(COL.C_COUNT - 1) As String
   Set clsPipe = New clsPipeData
   With clsPipe
   
      Call .init(gSaSc, ColumnPipe, lngRowCount, COL.C_COUNT, lngSout)
      Call .SetValue(COL.C_OFF_EQ_AUDIT_ID, "OFF_EQ_AUDIT_ID")
      Call .SetValue(COL.C_ORG_ID, "ORG_ID")
      Call .SetValue(COL.C_ORG_CODE, "ORG_CODE")
      Call .SetValue(COL.C_ORG_SUBCODE, "ORG_SUBCODE")
      Call .SetValue(COL.C_ORG_NAME, "ORG_NAME")
      Call .SetValue(COL.C_BUDGET_TYPE, "BUDGET_TYPE")
      Call .SetValue(COL.C_BUDGET_YEAR, "BUDGET_YEAR")
      Call .SetValue(COL.C_AUDIT_DATE_FROM, "AUDIT_DATE_FROM")
      Call .SetValue(COL.C_AUDIT_DATE_TO, "AUDIT_DATE_TO")
      Call .SetValue(COL.C_STATUS, "STATUS")
   
      For i = 1 To lngRowCount
      
         pData(COL.C_OFF_EQ_AUDIT_ID) = .GetValue(COL.C_OFF_EQ_AUDIT_ID)
         pData(COL.C_ORG_ID) = .GetValue(COL.C_ORG_ID)
         pData(COL.C_ORG_CODE) = .GetValue(COL.C_ORG_CODE)
         pData(COL.C_ORG_SUBCODE) = .GetValue(COL.C_ORG_SUBCODE)
         pData(COL.C_ORG_NAME) = .GetValue(COL.C_ORG_NAME)
         pData(COL.C_BUDGET_TYPE) = .GetValue(COL.C_BUDGET_TYPE)
         pData(COL.C_BUDGET_YEAR) = .GetValue(COL.C_BUDGET_YEAR)
         pData(COL.C_AUDIT_DATE_FROM) = ThaiDate(.GetValue(COL.C_AUDIT_DATE_FROM))
         pData(COL.C_AUDIT_DATE_TO) = ThaiDate(.GetValue(COL.C_AUDIT_DATE_TO))
         pData(COL.C_STATUS) = .GetValue(COL.C_STATUS)
         
         If pData(COL.C_STATUS) = FLAG_AUDIT_C_CODE Then
            pData(COL.C_STATUS_DESC) = FLAG_AUDIT_C_DESC
            
         ElseIf pData(COL.C_STATUS) = FLAG_AUDIT_O_CODE Then
            pData(COL.C_STATUS_DESC) = FLAG_AUDIT_O_DESC
         
         End If
      
         mArray.Add pData
      
      Next i
   
   End With

   mGridEX.Rebind

   LoadData = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function MyChooseClick() As Boolean
   On Error GoTo ErrHandle

   MyChooseClick = False

   If mArray.ItemCount <> 0 Then
      mOffEqAuditId = mArray.data(GridData.rowindex(GridData.row), COL.C_OFF_EQ_AUDIT_ID)
      dlgResult = vbOK
      Unload Me
   Else
      Call GetResMsg(ERR_CODE_NO_DATA, , , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      GoTo BEFORE_EXIT
   End If

   MyChooseClick = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyChooseClick")
   Err.Raise gErrhandler.LastErrNo, "MyChooseClick", gErrhandler.LastErrMsg
End Function

Private Sub SetText()
   On Error GoTo ErrHandle
   
   txtOrg_id.Text = Format_Org(gUser.Org_Code & gUser.Org_SubCode)
   txtOrg_Name.Text = gUser.org_name
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetText")
   Err.Raise gErrhandler.LastErrNo, "SetText", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
   On Error GoTo ErrHandle
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Call Grid_Init_Default(GridData, True, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบประมาณ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เริ่มต้น", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่สิ้นสุด", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 4, jgexAlignLeft)

   m_TotalWidth = 13

   Call CrateGrid(GridData, m_GXColumns, m_TotalWidth, 100)

   Call mArray.init(COL.C_COUNT)
   Call mGridEX.InitObject(GridData, mArray, , False)

   mGridEX.AutoSortColumn = False
   mGridEX.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Activate()
   On Error GoTo ErrHandle

   mLock.UnlockUI
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   Err.Raise gErrhandler.LastErrNo, "Form_Activate", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Load()
   On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   
   Call InitForm_Style(Me, True, True, True)
   
   mFromLoad = True
   
   Set mGridEX = New CGridEX
   Set mArray = New CgrdArray
   
   Call SetText
   Call initGrid
   
   dlgResult = vbCancel
   
   If mFromLoad Then
      If Not LoadData Then
         mArray.Clear
         mGridEX.Rebind
         GoTo BEFORE_EXIT
      Else
         mFromLoad = False
         If mArray.ItemCount > 0 Then
            cmdChoose.Visible = True
            cmdChoose.Enabled = True
         Else
            cmdChoose.Visible = True
            cmdChoose.Enabled = False
         End If
      End If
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

Private Sub Form_Unload(Cancel As Integer)
   On Error GoTo ErrHandle
   
   Set mLock = Nothing
   Set mGridEX = Nothing
   Set mArray = Nothing
   Set frmACCS427s = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub GridData_DblClick()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If Not MyChooseClick Then GoTo BEFORE_EXIT

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "GridData_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub GridData_KeyDown(KeyCode As Integer, Shift As Integer)
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If KeyCode = 13 Then
      If Not MyChooseClick Then GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "GridData_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdChoose_Click()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If Not MyChooseClick Then GoTo BEFORE_EXIT
   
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

Private Sub cmdEnd_Click()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Unload Me
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEnd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

