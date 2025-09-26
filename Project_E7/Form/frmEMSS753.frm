VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS753 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   9345
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   14145
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   9345
   ScaleWidth      =   14145
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   5
      Top             =   6630
      Width           =   1100
   End
   Begin VB.Frame fraMain 
      BackColor       =   &H00E8EFE0&
      Height          =   6555
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   11700
      Begin GridEX20.GridEX grdData 
         Height          =   5775
         Left            =   90
         TabIndex        =   0
         Top             =   675
         Width           =   11505
         _ExtentX        =   20294
         _ExtentY        =   10186
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         HeaderStyle     =   2
         MethodHoldFields=   -1  'True
         BorderStyle     =   3
         GroupByBoxVisible=   0   'False
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         ColumnsCount    =   2
         Column(1)       =   "frmEMSS753.frx":0000
         Column(2)       =   "frmEMSS753.frx":00C8
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmEMSS753.frx":016C
         FormatStyle(2)  =   "frmEMSS753.frx":02C8
         FormatStyle(3)  =   "frmEMSS753.frx":0378
         FormatStyle(4)  =   "frmEMSS753.frx":042C
         FormatStyle(5)  =   "frmEMSS753.frx":0504
         FormatStyle(6)  =   "frmEMSS753.frx":05BC
         ImageCount      =   0
         PrinterProperties=   "frmEMSS753.frx":069C
      End
      Begin EMS.SmartTextBox txtOrgCode 
         Height          =   315
         Left            =   1620
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   270
         Width           =   585
         _ExtentX        =   1032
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
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Left            =   2280
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   270
         Width           =   3585
         _ExtentX        =   6324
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
      Begin VB.Label lblOrg 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ศูนย์เครื่องจักรกล"
         Height          =   195
         Left            =   240
         TabIndex        =   4
         Top             =   270
         Width           =   1260
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10395
      TabIndex        =   1
      Top             =   6630
      Width           =   1100
   End
End
Attribute VB_Name = "frmEMSS753"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS753"
Private Const FORM_TITLE = "รายการเอกสารที่รอรับโอน/รับคืน/จำหน่าย"
Private Const SCREEN_ID = "EMSS753"

Private Const CONST_COL_COUNT = 14

Private Const CONST_SEQUENCE = 0
Private Const CONST_OPERATION = 1
Private Const CONST_FROM_ORG = 2
Private Const CONST_ARREAR_TYPE_DESC = 3
Private Const CONST_DOC_NO = 4
Private Const CONST_DOC_DATE = 5
Private Const CONST_BUDGET_TYPE_DESC = 6
Private Const CONST_ARREAR_ID = 7
Private Const CONST_FROM_ORG_ID = 8
Private Const CONST_FROM_ORG_CODE = 9
Private Const CONST_FROM_ORG_SUBCODE = 10
Private Const CONST_FROM_ORG_NAME = 11
Private Const CONST_BUDGET_TYPE = 12
Private Const CONST_ARREAR_TYPE = 13

Private Const CONST_ARREAR_TYPE_P = "P"
Private Const CONST_ARREAR_TYPE_E = "E"
Private Const CONST_ARREAR_TYPE_O = "O"
Private Const CONST_ARREAR_TYPE_Q = "Q"
Private Const CONST_ARREAR_TYPE_R = "R"
Private Const CONST_ARREAR_TYPE_S = "S"
Private Const CONST_ARREAR_TYPE_T = "T"
Private Const CONST_ARREAR_TYPE_D = "D"
Private Const CONST_ARREAR_TYPE_A = "A"
Private Const CONST_ARREAR_TYPE_P_DESC = "โอนพัสดุ"
Private Const CONST_ARREAR_TYPE_E_DESC = "โอนเครื่องจักร"
Private Const CONST_ARREAR_TYPE_O_DESC = "โอนพัสดุจากการซื้อข้ามหน่วยงาน"
Private Const CONST_ARREAR_TYPE_Q_DESC = "คืนน้ำมัน"
Private Const CONST_ARREAR_TYPE_R_DESC = "คืนอะไหล่"
Private Const CONST_ARREAR_TYPE_S_DESC = "คืนซากอะไหล่"
Private Const CONST_ARREAR_TYPE_T_DESC = "ส่ง Component เข้าคลังพัสดุ"
Private Const CONST_ARREAR_TYPE_D_DESC = "จำหน่ายอะไหล่"
Private Const CONST_ARREAR_TYPE_A_DESC = "ยืนยันจำหน่ายอะไหล่"

Private Const CONST_OPERATION_TRANSFER = "ต้องทำการตรวจรับอะไหล่ จากการโอน"
Private Const CONST_OPERATION_RETURN = "ต้องทำการยืนยันการรับคืน"
Private Const CONST_OPERATION_DISPOSAL = "ต้องทำการบันทึกจำหน่ายอะไหล่"
Private Const CONST_OPERATION_APPR_DIS = "ต้องทำการยืนยันจำหน่ายอะไหล่"

Private mCGridEx As CGridEX
Private mCArray As CGrdArray

Private mFlagFromLogin As Boolean

'###############################################
'##                                              Property                                                    ##
'###############################################

Public Property Let FlagFromLogin(flag As Boolean)
   mFlagFromLogin = flag
End Property

'###############################################
'##                                          Form Event                                                  ##
'###############################################

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.cStatusBar1.FormNo = Me.tag
   frmMain.lblScreenName.Caption = FORM_TITLE

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
    
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   
   Me.tag = SCREEN_ID & "-C"
   cmdChoose.tag = "CHOOSE"
   Call InitForm_Style(Me)
   
   Call InitGrid
   Call SetInitControlProperty
   Call SetTabIndex
   Call InitData

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   Err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mCArray = Nothing
   Set mCGridEx = Nothing
   Set frmEMSS753 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

'###############################################
'##                                Command Button Event                                    ##
'###############################################

Private Sub cmdChoose_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ChooseClick
   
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

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   
   Unload Me
   
   If mFlagFromLogin Then
      Call Openform_Child(frmMainMenu)
   End If
   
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
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ChooseClick
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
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
   
   txtOrgCode.Text = Format_Org(gUser.ORG_FULLCODE)
   txtOrgName.Text = gUser.Org_Name
   
   If Not mFlagFromLogin Then
      Call RefreshData
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitData")
   Err.Raise gErrhandler.LastErrNo, "InitData", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle
   
   Dim index As Integer
   
   index = 0
   txtOrgCode.TabIndex = index
   index = index + 1
   txtOrgName.TabIndex = index
   index = index + 1
   grdData.TabIndex = index
   index = index + 1
   cmdChoose.TabIndex = index
   index = index + 1
   cmdExit.TabIndex = index
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub SetInitControlProperty()
On Error GoTo ErrHandle
   
   txtOrgCode.maxLength = 0
   txtOrgCode.alignment = vbCenter
   txtOrgName.maxLength = 0
   txtOrgName.alignment = vbLeftJustify
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetInitControlProperty")
   Err.Raise gErrhandler.LastErrNo, "SetInitControlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx = New CGridEX
   Set mCArray = New CGrdArray

   Call Grid_Init_Default(grdData, True, True, True)

'   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 1, jgexAlignCenter)
'   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "งาน", 3, jgexAlignLeft)
'   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทการโอน", 4, jgexAlignLeft)
'   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสาร", 4, jgexAlignLeft)
'   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เอกสาร", 2, jgexAlignCenter)
'   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่โอน", 2, jgexAlignCenter)
'   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกลที่โอน", 5, jgexAlignLeft)
'
'   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "TRANS_ID", 0, jgexAlignCenter, , , False)
'   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "FROM_ORG_ID", 0, jgexAlignCenter, , , False)
'   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "FROM_ORG_CODE", 0, jgexAlignCenter, , , False)
'   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "FROM_ORG_SUBCODE", 0, jgexAlignCenter, , , False)
'   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "FROM_ORG_NAME", 0, jgexAlignCenter, , , False)
'   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "BUDGET_TYPE", 0, jgexAlignCenter, , , False)
'   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "TRANS_TYPE", 0, jgexAlignCenter, , , False)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "การดำเนินการ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกลต้นสังกัด/ที่แจ้งเรื่อง", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทเอกสาร", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสาร", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เอกสาร", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทเงิน", 3, jgexAlignLeft)

   m_TotalWidth = 23

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.Init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , True)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   grdData.AllowEdit = False
   grdData.ColumnAutoResize = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitgrdData")
   Err.Raise gErrhandler.LastErrNo, "InitgrdData", gErrhandler.LastErrMsg
End Sub

Public Function Init(lngSout As Long) As Boolean
On Error GoTo ErrHandle
   
   Init = False
   
   Dim pData(CONST_COL_COUNT) As String
   Dim cls As clsPipeData
   Dim lngRowCount As Long
   Dim i As Long
   
   Set cls = New clsPipeData
   lngRowCount = val(SASDGetValue(gSASc, lngSout, "ROW_COUNT"))
   
   If lngRowCount <= 0 Then
      GoTo BEFORE_EXIT
   End If
   
   With cls
      If Not .Init(gSASc, ColumnPipe, lngRowCount, CONST_COL_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If
      
      
      Call .SetValue(CONST_BUDGET_TYPE, "BUDGET_TYPE")
      Call .SetValue(CONST_ARREAR_TYPE, "ARREAR_TYPE")
      Call .SetValue(CONST_DOC_NO, "DOC_NO")
      Call .SetValue(CONST_DOC_DATE, "DOC_DATE")
      Call .SetValue(CONST_ARREAR_ID, "ARREAR_ID")
      Call .SetValue(CONST_FROM_ORG_ID, "FROM_ORG_ID")
      Call .SetValue(CONST_FROM_ORG_CODE, "FROM_ORG_CODE")
      Call .SetValue(CONST_FROM_ORG_SUBCODE, "FROM_ORG_SUBCODE")
      Call .SetValue(CONST_FROM_ORG_NAME, "FROM_ORG_NAME")
      
      mCArray.Clear
      For i = 0 To lngRowCount - 1
         pData(CONST_SEQUENCE) = i + 1
         pData(CONST_BUDGET_TYPE) = .GetValue(CONST_BUDGET_TYPE)
         pData(CONST_BUDGET_TYPE_DESC) = DecodeBudgetType(pData(CONST_BUDGET_TYPE))
         pData(CONST_ARREAR_TYPE) = .GetValue(CONST_ARREAR_TYPE)
         pData(CONST_ARREAR_TYPE_DESC) = DecodeArrearType(pData(CONST_ARREAR_TYPE))
         pData(CONST_DOC_NO) = .GetValue(CONST_DOC_NO)
         pData(CONST_DOC_DATE) = ThaiDate(.GetValue(CONST_DOC_DATE))
         pData(CONST_ARREAR_ID) = .GetValue(CONST_ARREAR_ID)
         pData(CONST_FROM_ORG_ID) = .GetValue(CONST_FROM_ORG_ID)
         pData(CONST_FROM_ORG_CODE) = .GetValue(CONST_FROM_ORG_CODE)
         pData(CONST_FROM_ORG_SUBCODE) = .GetValue(CONST_FROM_ORG_SUBCODE)
         pData(CONST_FROM_ORG_NAME) = .GetValue(CONST_FROM_ORG_NAME)
         pData(CONST_FROM_ORG) = pData(CONST_FROM_ORG_CODE) & "-" & pData(CONST_FROM_ORG_SUBCODE) & " " & pData(CONST_FROM_ORG_NAME)
         pData(CONST_OPERATION) = DecodeOperation(pData(CONST_ARREAR_TYPE))
         
         mCArray.Add (pData)
      Next i
      
      mCGridEx.Rebind
      
   End With
   
   If mCArray.ItemCount > 0 Then
      cmdChoose.Enabled = True
   Else
      cmdChoose.Enabled = False
   End If
   
   Init = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Init")
   Err.Raise gErrhandler.LastErrNo, "Init", gErrhandler.LastErrMsg
End Function

Private Function DecodeBudgetType(BUDGET_TYPE As String)
On Error GoTo ErrHandle

   Select Case BUDGET_TYPE
      Case gBudgetType.Gov_Code
         DecodeBudgetType = gBudgetType.Gov_Desc
      Case gBudgetType.NonGov_Code
         DecodeBudgetType = gBudgetType.NonGov_Desc
   End Select

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeBudgetType")
   Err.Raise gErrhandler.LastErrNo, "DecodeBudgetType", gErrhandler.LastErrMsg
End Function

Private Function DecodeOperation(value As String) As String
On Error GoTo ErrHandle
   
   Select Case value
      Case CONST_ARREAR_TYPE_P, CONST_ARREAR_TYPE_E, CONST_ARREAR_TYPE_O
         DecodeOperation = CONST_OPERATION_TRANSFER
      Case CONST_ARREAR_TYPE_Q, CONST_ARREAR_TYPE_R, CONST_ARREAR_TYPE_S, CONST_ARREAR_TYPE_T
         DecodeOperation = CONST_OPERATION_RETURN
      Case CONST_ARREAR_TYPE_D
         DecodeOperation = CONST_OPERATION_DISPOSAL
       Case CONST_ARREAR_TYPE_A
         DecodeOperation = CONST_OPERATION_APPR_DIS
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeOperation")
   Err.Raise gErrhandler.LastErrNo, "DecodeOperation", gErrhandler.LastErrMsg
End Function

Private Function DecodeArrearType(value As String) As String
On Error GoTo ErrHandle

   Select Case value
      Case CONST_ARREAR_TYPE_P
         DecodeArrearType = CONST_ARREAR_TYPE_P_DESC
      Case CONST_ARREAR_TYPE_E
         DecodeArrearType = CONST_ARREAR_TYPE_E_DESC
      Case CONST_ARREAR_TYPE_O
         DecodeArrearType = CONST_ARREAR_TYPE_O_DESC
      Case CONST_ARREAR_TYPE_Q
         DecodeArrearType = CONST_ARREAR_TYPE_Q_DESC
      Case CONST_ARREAR_TYPE_R
         DecodeArrearType = CONST_ARREAR_TYPE_R_DESC
      Case CONST_ARREAR_TYPE_S
         DecodeArrearType = CONST_ARREAR_TYPE_S_DESC
      Case CONST_ARREAR_TYPE_T
         DecodeArrearType = CONST_ARREAR_TYPE_T_DESC
      Case CONST_ARREAR_TYPE_D
         DecodeArrearType = CONST_ARREAR_TYPE_D_DESC
       Case CONST_ARREAR_TYPE_A
         DecodeArrearType = CONST_ARREAR_TYPE_A_DESC
   End Select

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeTransType")
   Err.Raise gErrhandler.LastErrNo, "DecodeTransType", gErrhandler.LastErrMsg
End Function

Private Sub ChooseClick()
On Error GoTo ErrHandle
   
   Dim Frm As Form
   
   If grdData.row <= 0 Then
      GoTo BEFORE_EXIT
   End If
   
   gCurrBudgetType = mCArray(grdData.row, CONST_BUDGET_TYPE)
   gCurrBudgetEquipType = mCArray(grdData.row, CONST_BUDGET_TYPE)
   
   Select Case mCArray(grdData.row, CONST_ARREAR_TYPE)
      Case CONST_ARREAR_TYPE_P, CONST_ARREAR_TYPE_E, CONST_ARREAR_TYPE_O
         Set Frm = New frmEMSS709
         Frm.DocNo = mCArray(grdData.row, CONST_DOC_NO)
         Frm.TransType = mCArray(grdData.row, CONST_ARREAR_TYPE)
         Frm.FlagFrom753 = True
         
      Case CONST_ARREAR_TYPE_Q
         Set Frm = New frmEMSS749
         Frm.DocNo = mCArray(grdData.row, CONST_DOC_NO)
         Frm.FlagFrom753 = True

      Case CONST_ARREAR_TYPE_R
         Set Frm = New frmEMSS703
         Frm.DocNo = mCArray(grdData.row, CONST_DOC_NO)
         Frm.FlagFrom753 = True
         
      Case CONST_ARREAR_TYPE_S
         Set Frm = New frmEMSS742
         Frm.DocNo = mCArray(grdData.row, CONST_DOC_NO)
         Frm.FlagFrom753 = True
         
      Case CONST_ARREAR_TYPE_T
         Set Frm = New frmEMSS744
         Frm.DocNo = mCArray(grdData.row, CONST_DOC_NO)
         Frm.FlagFrom753 = True
         
       Case CONST_ARREAR_TYPE_D
         Set Frm = New frmEMSS729
         Frm.DocState = "D"
         Frm.DocNo = mCArray(grdData.row, CONST_DOC_NO)
         Frm.DocId = mCArray(grdData.row, CONST_ARREAR_ID)
         Frm.FlagFrom753 = True
         
       Case CONST_ARREAR_TYPE_A
         Set Frm = New frmEMSS729
         Frm.DocState = "A"
         Frm.DocNo = mCArray(grdData.row, CONST_DOC_NO)
         Frm.DocId = mCArray(grdData.row, CONST_ARREAR_ID)
         Frm.FlagFrom753 = True
         
   End Select
   
   If gCurrBudgetType = gBudgetType.NonGov_Code Then
      frmMain.lblBudEquipType.Caption = "เงินทุนหมุนเวียน"
      gCurrBudgetType = gBudgetType.NonGov_Code
      gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code
      gCurrBudgetEquipDesc = gBudgetEquipType.NonGov_Desc
   ElseIf gCurrBudgetType = gBudgetType.Gov_Code Then
      frmMain.lblBudEquipType.Caption = "เงินงบประมาณ"
      gCurrBudgetType = gBudgetType.Gov_Code
      gCurrBudgetEquipType = gBudgetEquipType.Gov_Code
      gCurrBudgetEquipDesc = gBudgetEquipType.Gov_Desc
   End If
   
   Call ChangeBudgetEquipType
   
   Call Openform_Child(Frm)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChooseClick")
   Err.Raise gErrhandler.LastErrNo, "ChooseClick", gErrhandler.LastErrMsg
End Sub

Private Function AlertTransfer() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim strTmp As String
   
   Dim pData(CONST_COL_COUNT) As String
   Dim cls As clsPipeData
   Dim lngRowCount As Long
   Dim i As Long
   
   AlertTransfer = False
   
   strServiceName = "E7_AlertTransfer"
   
   mCArray.Clear
   mCGridEx.Rebind
   
   lngSin = gSASc.SASDAlloc
   If Not SASDClear(gSASc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_List(gSASc, lngSout, lngRetCode, strRetMsg, False) Then GoTo BEFORE_EXIT
  
   If lngRetCode <> RET_OK Then GoTo BEFORE_EXIT

   
   Set cls = New clsPipeData
   lngRowCount = val(SASDGetValue(gSASc, lngSout, "ROW_COUNT"))
   
   If lngRowCount <= 0 Then GoTo BEFORE_EXIT
   
   With cls
      If Not .Init(gSASc, ColumnPipe, lngRowCount, CONST_COL_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(CONST_BUDGET_TYPE, "BUDGET_TYPE")
      Call .SetValue(CONST_ARREAR_TYPE, "ARREAR_TYPE")
      Call .SetValue(CONST_DOC_NO, "DOC_NO")
      Call .SetValue(CONST_DOC_DATE, "DOC_DATE")
      Call .SetValue(CONST_ARREAR_ID, "ARREAR_ID")
      Call .SetValue(CONST_FROM_ORG_ID, "FROM_ORG_ID")
      Call .SetValue(CONST_FROM_ORG_CODE, "FROM_ORG_CODE")
      Call .SetValue(CONST_FROM_ORG_SUBCODE, "FROM_ORG_SUBCODE")
      Call .SetValue(CONST_FROM_ORG_NAME, "FROM_ORG_NAME")
      
      mCArray.Clear
      For i = 0 To lngRowCount - 1
         pData(CONST_SEQUENCE) = i + 1
         pData(CONST_BUDGET_TYPE) = .GetValue(CONST_BUDGET_TYPE)
         pData(CONST_BUDGET_TYPE_DESC) = DecodeBudgetType(pData(CONST_BUDGET_TYPE))
         pData(CONST_ARREAR_TYPE) = .GetValue(CONST_ARREAR_TYPE)
         pData(CONST_ARREAR_TYPE_DESC) = DecodeArrearType(pData(CONST_ARREAR_TYPE))
         pData(CONST_DOC_NO) = .GetValue(CONST_DOC_NO)
         pData(CONST_DOC_DATE) = ThaiDate(.GetValue(CONST_DOC_DATE))
         pData(CONST_ARREAR_ID) = .GetValue(CONST_ARREAR_ID)
         pData(CONST_FROM_ORG_ID) = .GetValue(CONST_FROM_ORG_ID)
         pData(CONST_FROM_ORG_CODE) = .GetValue(CONST_FROM_ORG_CODE)
         pData(CONST_FROM_ORG_SUBCODE) = .GetValue(CONST_FROM_ORG_SUBCODE)
         pData(CONST_FROM_ORG_NAME) = .GetValue(CONST_FROM_ORG_NAME)
         pData(CONST_FROM_ORG) = pData(CONST_FROM_ORG_CODE) & "-" & pData(CONST_FROM_ORG_SUBCODE) & " " & pData(CONST_FROM_ORG_NAME)
         pData(CONST_OPERATION) = DecodeOperation(pData(CONST_ARREAR_TYPE))
         
         mCArray.Add (pData)
      Next i
      
      mCGridEx.Rebind
      
   End With
   
   AlertTransfer = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "AlertTransfer")
   Err.Raise gErrhandler.LastErrNo, "AlertTransfer", gErrhandler.LastErrMsg
End Function

Public Sub RefreshData()
On Error GoTo ErrHandle
   
   If mFlagFromLogin Then
      frmMain.lblBudEquipType.Caption = ""
      gCurrBudgetType = ""
      gCurrBudgetEquipType = ""
      gCurrBudgetEquipDesc = ""
   End If
   
   Call AlertTransfer
   
   If mCArray.ItemCount > 0 Then
      cmdChoose.Enabled = True
   Else
      cmdChoose.Enabled = False
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RefreshData")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

