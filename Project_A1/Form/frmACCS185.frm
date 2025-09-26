VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS185 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   BorderStyle     =   0  'None
   ClientHeight    =   7515
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12180
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7515
   ScaleWidth      =   12180
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10320
      TabIndex        =   2
      Top             =   6630
      Width           =   1335
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   30
      TabIndex        =   1
      Top             =   6630
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6555
      Left            =   30
      TabIndex        =   0
      Top             =   30
      Width           =   11625
      Begin EMS.SmartTextBox txtOrgCode 
         Height          =   315
         Left            =   960
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   210
         Width           =   765
         _extentx        =   1349
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         enabled         =   0   'False
         maxlength       =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   "###-##"
         id              =   ""
         fixlength       =   0
         textfont        =   "frmACCS185.frx":0000
      End
      Begin GridEX20.GridEX grdData 
         Height          =   5790
         Left            =   150
         TabIndex        =   3
         Top             =   630
         Width           =   11295
         _ExtentX        =   19923
         _ExtentY        =   10213
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         RowHeight       =   19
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
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmACCS185.frx":002C
         FormatStyle(2)  =   "frmACCS185.frx":0188
         FormatStyle(3)  =   "frmACCS185.frx":0238
         FormatStyle(4)  =   "frmACCS185.frx":02EC
         FormatStyle(5)  =   "frmACCS185.frx":03C4
         FormatStyle(6)  =   "frmACCS185.frx":047C
         FormatStyle(7)  =   "frmACCS185.frx":055C
         ImageCount      =   0
         PrinterProperties=   "frmACCS185.frx":057C
      End
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Left            =   1800
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   210
         Width           =   5925
         _extentx        =   10451
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         enabled         =   0   'False
         maxlength       =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmACCS185.frx":0754
      End
      Begin VB.Label Label1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "หน่วยงาน"
         Height          =   225
         Left            =   150
         TabIndex        =   6
         Top             =   255
         Width           =   765
      End
   End
End
Attribute VB_Name = "frmACCS185"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME As String = "frmACCS185"
Private Const SCREEN_ID As String = "ACCS185"
Private Const TITLE_NAME As String = "รายการงานค้างดำเนินการ "
Private Const SERVICE_CODE_DETAIL As String = "DETAIL"

Private iMode As Enum_ScrMode

Private Enum GCOL
   C_WARN_DESC = 0
   C_ORG_NAME
   C_WARN_DOC_NO
   C_WARN_DOC_DATE
   C_WARN_TYPE
   C_BUDGET_YEAR
   C_ORG_ID
   C_WARN_ID
   C_COUNT
End Enum

Private Enum enum_WarningType
   COST_PLAN_FROM_MIS = 0
   F101_FROM_E6
   F101_FROM_E10
   F128_FROM_E6
   F128_FROM_E10
   BRANCH_BUDGET_AVAIL
   RETURN_BUDGET_AVAIL
   BORROW_TO_MAKE_PV
   F128_FROM_E11
   F101_FROM_E11
   APPR_TRANSFER_MONEY
End Enum

Private mCArray As CgrdArray
Private mCGridEX As CGridEX
Private lngSout As Long
Private bFormMainMenu As Boolean

Public Event UnloadForm()

Private frmGoto As Object

Private WithEvents frmBranchBudget As frmACCS101
Attribute frmBranchBudget.VB_VarHelpID = -1
Private WithEvents frmReserve As frmACCS104
Attribute frmReserve.VB_VarHelpID = -1
Private WithEvents frmReturnBudget As frmACCS137
Attribute frmReturnBudget.VB_VarHelpID = -1
Private WithEvents frmPV As frmACCS109
Attribute frmPV.VB_VarHelpID = -1
Private WithEvents frmDebitMoney As frmACCS107
Attribute frmDebitMoney.VB_VarHelpID = -1
Private WithEvents frmCostPlanDtl As frmACCS132_1
Attribute frmCostPlanDtl.VB_VarHelpID = -1
Private WithEvents frmTransfer As frmACCS108_n
Attribute frmTransfer.VB_VarHelpID = -1

Public Property Let P_SASD_OUT(pVal As Long)
   lngSout = pVal
End Property

Public Property Let P_FORM_MAIN_MENU(pVal As Boolean)
   bFormMainMenu = pVal
End Property

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, True, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายละเอียด", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อหน่วยงาน หรือ ผู้แจ้ง", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสาร", 1, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เอกสาร", 1, jgexAlignCenter)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "WARN_TYPE", 1, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "BUDGET_YEAR", 1, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ORG_ID", 1, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "WARN_ID", 1, jgexAlignLeft, , , False)
   
   m_TotalWidth = 4
   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, GRID_ROW_HEADER_WIDTH)
   Call mCArray.init(GCOL.C_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub InitCtrlProperty()
On Error GoTo ErrHandle
Dim i As Integer

   Call SetSmartTextBoxProperty(txtOrgCode, i, True)
   Call SetSmartTextBoxProperty(txtOrgName, i, True)
   Call SetCtrlProperty(grdData, i)
   Call SetCtrlProperty(cmdSelect, i)
   Call SetCtrlProperty(cmdExit, i)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCtrlProperty")
   Err.Raise gErrhandler.LastErrNo, "InitCtrlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode(ScrMode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case ScrMode
      Case Initial
         grdData.Enabled = False
         cmdSelect.Enabled = False
      Case Ready
         grdData.Enabled = True
         cmdSelect.Enabled = True
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
Dim StillHasWarning As Boolean

   If Not bFormMainMenu Then
      Load frmACCM101
      Call Openform_Child(frmACCM101, frmMain.hWnd, True)
   End If
   
   Unload Me
   RaiseEvent UnloadForm

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SelectData()
On Error GoTo ErrHandle
Dim GridRow As Integer
Dim WarningType As String
Dim WarningDocNO As String
Dim WarningID As String
Dim WarningBudgetYear As String
Dim WarningOrgID As String
Dim reqType As String
Dim cOrg As clsOrg

   GridRow = grdData.row
   
   If GridRow <= 0 And GridRow > mCArray.ItemCount Then GoTo BEFORE_EXIT
   
   WarningBudgetYear = mCArray(GridRow, GCOL.C_BUDGET_YEAR)
   WarningDocNO = mCArray(GridRow, GCOL.C_WARN_DOC_NO)
   WarningType = mCArray(GridRow, GCOL.C_WARN_TYPE)
   WarningID = mCArray(GridRow, GCOL.C_WARN_ID)
   WarningOrgID = mCArray(GridRow, GCOL.C_ORG_ID)
   
   Select Case WarningType
      Case COST_PLAN_FROM_MIS
         If Not CheckScreenPermission(gA1_FORM_MENU_TAB2_CODE, gA1_FORM_SEARCH_COST_PLAN_CODE) Then
            GoTo BEFORE_EXIT
         End If
         
         If Not CheckScreenPermission(gA1_FORM_SEARCH_COST_PLAN_CODE, SERVICE_CODE_DETAIL, "ดูรายละเอียด") Then
            GoTo BEFORE_EXIT
         End If
         
         Set frmCostPlanDtl = New frmACCS132_1
         Set frmGoto = frmCostPlanDtl
         
         frmGoto.CostPlanId = WarningID
         
         Load frmGoto
         
      Case F101_FROM_E6, F101_FROM_E10, F101_FROM_E11
         If Not CheckScreenPermission(gA1_FORM_MENU_TAB0_CODE, gA1_FORM_RESERVE_MONEY_CODE) Then
            GoTo BEFORE_EXIT
         End If
         
         If Not CheckScreenPermission(gA1_FORM_RESERVE_MONEY_CODE, SERVICE_CODE_ADD, "เพิ่ม") Then
            GoTo BEFORE_EXIT
         End If
         
         Set frmReserve = New frmACCS104
         Set frmGoto = frmReserve
         
         frmGoto.P_FLAG = True
         Load frmGoto
         
         frmGoto.P_F101_NO = WarningDocNO
         frmGoto.P_F101_ID = WarningID
         
         Select Case WarningType
            Case F101_FROM_E6
               reqType = gDOC_REQ_TYPE_E6
               
            Case F101_FROM_E10
               reqType = gDOC_REQ_TYPE_E10
               
            Case F101_FROM_E11
               reqType = gDOC_REQ_TYPE_E11
         End Select
         
         frmGoto.P_F101_TYPE = reqType
         frmGoto.lblF101.Caption = "เลขที่ พ.1-01"
         frmGoto.lblDateF101.Caption = "วันที่ พ.1-01"
         frmGoto.lblReqNo.Visible = True
         frmGoto.txtReqNo.Visible = True
         
         If (reqType = gDOC_REQ_TYPE_E6 Or reqType = gDOC_REQ_TYPE_E10 Or reqType = gDOC_REQ_TYPE_E11) Then
            frmGoto.cmdDetail.Visible = True
            frmGoto.cmdDetail.Enabled = True
         Else
            frmGoto.cmdDetail.Visible = False
            frmGoto.cmdDetail.Enabled = False
         End If
         
         If Not frmGoto.GetF101 Then
            Set frmGoto = Nothing
            Set frmReserve = Nothing
            GoTo BEFORE_EXIT
         End If
      
      Case F128_FROM_E6, F128_FROM_E10, F128_FROM_E11
         If Not CheckScreenPermission(gA1_FORM_MENU_TAB0_CODE, gA1_FORM_DEBIT_MONEY_CODE) Then
            GoTo BEFORE_EXIT
         End If
      
         If Not CheckScreenPermission(gA1_FORM_DEBIT_MONEY_CODE, SERVICE_CODE_ADD, "เพิ่ม") Then
            GoTo BEFORE_EXIT
         End If
      
         If Not GetOrgById(cOrg, WarningOrgID) Then
            GoTo BEFORE_EXIT
         End If
         
         Dim docReqType As String
         
         Select Case WarningType
            Case F128_FROM_E6
               docReqType = gDOC_REQ_TYPE_E6
            
            Case F128_FROM_E10
               docReqType = gDOC_REQ_TYPE_E10
            
            Case F128_FROM_E11
               docReqType = gDOC_REQ_TYPE_E11
         End Select
         
         Set frmDebitMoney = New frmACCS107
         Set frmGoto = frmDebitMoney
         Dim pDebitRefData As clsDebitRefDoc
         Set pDebitRefData = New clsDebitRefDoc
         
         pDebitRefData.BUDGET_YEAR = WarningBudgetYear
         pDebitRefData.REF_DOC_NO = WarningDocNO
         pDebitRefData.REF_DOC_ID = WarningID
         pDebitRefData.REF_DOC_TYPE = gREF_DOC_TYPE_F128
         pDebitRefData.DOC_REQ_TYPE = docReqType
         pDebitRefData.ORG_ID = cOrg.ORG_ID
         pDebitRefData.Org_Code = cOrg.ORG_FULLCODE
         pDebitRefData.Org_Name = cOrg.Org_Name
         
         frmGoto.P_REF_DOC_DATA = pDebitRefData
         frmGoto.P_FRM_SRH_DEBIT = True ' เนียนไปก่อนนะ
         
         Load frmGoto
         If Not frmGoto.Prepare_ForDebitMoney Then GoTo BEFORE_EXIT
         
         Set pDebitRefData = Nothing
         
      Case BRANCH_BUDGET_AVAIL
         If Not CheckScreenPermission(gA1_FORM_MENU_TAB0_CODE, gA1_FORM_RECV_BRANCH_BUDGET_CODE) Then
            GoTo BEFORE_EXIT
         End If
         
         Set frmBranchBudget = New frmACCS101
         Set frmGoto = frmBranchBudget
         
         frmGoto.P_BUDGET_YEAR = WarningBudgetYear
         
         Load frmGoto 'โหลดก่อน เพราะฟังก์ชั่นต่อไป ต้องไปแตะ Control
         
         Call frmGoto.SetHighlightGridRow_By_ID(WarningID)
         Call frmGoto.SetCboBudgetYear(WarningBudgetYear)
         
      Case RETURN_BUDGET_AVAIL
         If Not CheckScreenPermission(gA1_FORM_MENU_TAB2_CODE, gA1_FORM_RECV_RETURN_BUDGET_CODE) Then
            GoTo BEFORE_EXIT
         End If
         
         Set frmReturnBudget = New frmACCS137
         Set frmGoto = frmReturnBudget
         
         Load frmGoto
         If Not frmGoto.LoadReturnBudget_EX(WarningBudgetYear) Then
            Set frmGoto = Nothing
            Set frmReturnBudget = Nothing
            GoTo BEFORE_EXIT
         End If
      
      Case BORROW_TO_MAKE_PV
         If Not CheckScreenPermission(gA1_FORM_MENU_TAB0_CODE, gA1_FORM_PV_CODE) Then
            GoTo BEFORE_EXIT
         End If
         
         If Not CheckScreenPermission(gA1_FORM_PV_CODE, SERVICE_CODE_ADD, "เพิ่ม") Then
            GoTo BEFORE_EXIT
         End If
         
         Set frmPV = New frmACCS109
         Set frmGoto = frmPV
         
         Load frmGoto
         
         If Not frmPV.SetReadyToBorrow(WarningID, WarningDocNO) Then
            Set frmGoto = Nothing
            Set frmPV = Nothing
            GoTo BEFORE_EXIT
         End If
         
         Case APPR_TRANSFER_MONEY   'อนุมัติถัวจ่ายเงิน
            If Not CheckScreenPermission(gA1_FORM_MENU_TAB0_CODE, gA1_FORM_TRANSFER_MONEY) Then
               GoTo BEFORE_EXIT
            End If
            
            If Not CheckScreenPermission(gA1_FORM_TRANSFER_MONEY, SERVICE_CODE_APPROVE, "อนุมัติการถัวจ่าย") Then
               GoTo BEFORE_EXIT
            End If
            
            Set frmTransfer = New frmACCS108_n
            Set frmGoto = frmTransfer

            Load frmGoto

            If Not frmTransfer.SetReadyToApprove(WarningID) Then
               Set frmGoto = Nothing
               Set frmTransfer = Nothing
               GoTo BEFORE_EXIT
            End If
         
   End Select

   Call Openform_Child(frmGoto, frmMain.hWnd, True)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectData")
   Err.Raise gErrhandler.LastErrNo, "SelectData", gErrhandler.LastErrMsg
End Sub

Private Sub grdData_DblClick()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SelectData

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

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SelectData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelect_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.cStatusBar1.FormNo = SCREEN_ID
   frmMain.lblScreenName.Caption = TITLE_NAME

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function LoadDataIntoGrid(ByVal lngSout As Long) As Boolean
On Error GoTo ErrHandle
Dim Rowcount As Long
Dim i As Long
Dim cls As clsPipeData

   mCArray.Clear
   mCGridEX.Rebind

   Rowcount = val(SASDGetValue(gSaSc, lngSout, row_count))
   ReDim pData(GCOL.C_COUNT) As String
   
   Set cls = New clsPipeData
   
   With cls
   
      Call .init(gSaSc, columnpipe, Rowcount, GCOL.C_COUNT, lngSout)
   
      Call .SetValue(GCOL.C_WARN_DESC, "WARN_DESC")
      Call .SetValue(GCOL.C_ORG_NAME, "ORG_NAME")
      Call .SetValue(GCOL.C_WARN_DOC_NO, "WARN_DOC_NO")
      Call .SetValue(GCOL.C_WARN_TYPE, "WARN_TYPE")
      Call .SetValue(GCOL.C_BUDGET_YEAR, "BUDGET_YEAR")
      Call .SetValue(GCOL.C_ORG_ID, "ORG_ID")
      Call .SetValue(GCOL.C_WARN_ID, "WARN_ID")
      Call .SetValue(GCOL.C_WARN_DOC_DATE, "WARN_DOC_DATE")
      
      For i = 0 To Rowcount - 1
      
         pData(GCOL.C_WARN_DESC) = .GetValue(GCOL.C_WARN_DESC)
         pData(GCOL.C_ORG_NAME) = .GetValue(GCOL.C_ORG_NAME)
         pData(GCOL.C_WARN_DOC_NO) = .GetValue(GCOL.C_WARN_DOC_NO)
         pData(GCOL.C_WARN_DOC_DATE) = ThaiDate(.GetValue(GCOL.C_WARN_DOC_DATE))
         pData(GCOL.C_WARN_TYPE) = .GetValue(GCOL.C_WARN_TYPE)
         pData(GCOL.C_BUDGET_YEAR) = .GetValue(GCOL.C_BUDGET_YEAR)
         pData(GCOL.C_ORG_ID) = .GetValue(GCOL.C_ORG_ID)
         pData(GCOL.C_WARN_ID) = .GetValue(GCOL.C_WARN_ID)

         mCArray.Add pData
               
      Next i

   End With
   
   mCGridEX.Rebind

   LoadDataIntoGrid = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataIntoGrid")
   Err.Raise gErrhandler.LastErrNo, "LoadDataIntoGrid", gErrhandler.LastErrMsg
End Function

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   mLock.init Me
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call InitForm_Style(Me, True, True)
   Call initGrid
   Call InitCtrlProperty
   
   txtOrgCode.text = Format_OrgAddress(gUser.ORG_FULLCODE)
   txtOrgName.text = gUser.Org_Name

   iMode = Initial
   Call SetLocalMode(iMode)

   If lngSout = 0 Then 'Not Load Yet
      If Not A1_LoadWarningData(lngSout) Then GoTo BEFORE_EXIT
   End If
   
   If Not LoadDataIntoGrid(lngSout) Then GoTo BEFORE_EXIT
   
   iMode = Ready
   Call SetLocalMode(iMode)
   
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

   Set mCArray = Nothing
   Set mCGridEX = Nothing
   Set frmGoto = Nothing
   
   If Not frmBranchBudget Is Nothing Then Set frmBranchBudget = Nothing
   If Not frmReserve Is Nothing Then Set frmReserve = Nothing
   If Not frmDebitMoney Is Nothing Then Set frmDebitMoney = Nothing
   If Not frmPV Is Nothing Then Set frmPV = Nothing
   If Not frmReturnBudget Is Nothing Then Set frmReturnBudget = Nothing
   If Not frmCostPlanDtl Is Nothing Then Set frmCostPlanDtl = Nothing
   If Not frmTransfer Is Nothing Then Set frmTransfer = Nothing
   
   Set mLock = Nothing
   Set frmACCS185 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearResault()
On Error GoTo ErrHandle

   iMode = Initial
   Call SetLocalMode(iMode)

   mCArray.Clear
   mCGridEX.Rebind

   Set frmGoto = Nothing
   If Not A1_LoadWarningData(lngSout) Then GoTo BEFORE_EXIT
   If Not LoadDataIntoGrid(lngSout) Then GoTo BEFORE_EXIT
   
   iMode = Ready
   Call SetLocalMode(iMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearResault")
   Err.Raise gErrhandler.LastErrNo, "ClearResault", gErrhandler.LastErrMsg
End Sub

Private Sub frmBranchBudget_UnloadForm()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   ClearResault
   Set frmBranchBudget = Nothing
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "frmBranchBudget_UnloadForm")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub frmDebitMoney_UnloadForm()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   ClearResault
   Set frmDebitMoney = Nothing

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "frmDebitMoney_UnloadForm")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub frmPV_UnloadForm()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   ClearResault
   Set frmPV = Nothing

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "frmPV_UnloadForm")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub frmReserve_UnloadForm()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   ClearResault
   Set frmReserve = Nothing

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "frmReserve_UnloadForm")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub frmReturnBudget_UnloadForm()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   ClearResault
   Set frmReturnBudget = Nothing

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "frmReturnBudget_UnloadForm")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub frmCostPlanDtl_UnloadForm()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   ClearResault
   Set frmCostPlanDtl = Nothing
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "frmCostPlanDtl_UnloadForm")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub frmTransfer_UnloadForm()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   ClearResault
   Set frmTransfer = Nothing
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "frmTransfer_UnloadForm")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

