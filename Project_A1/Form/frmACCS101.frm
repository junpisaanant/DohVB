VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS101 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7365
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11940
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7365
   ScaleWidth      =   11940
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdDetailAccount 
      Caption         =   "รายละเอียดการลงบัญชี"
      Height          =   375
      Left            =   1380
      TabIndex        =   13
      Top             =   6740
      Width           =   2025
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10350
      TabIndex        =   8
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdDetail 
      Caption         =   "รายละเอียด"
      Height          =   375
      Left            =   0
      TabIndex        =   7
      Top             =   6740
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6795
      Left            =   0
      TabIndex        =   9
      Top             =   -90
      Width           =   11715
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   1185
         Left            =   120
         TabIndex        =   10
         Top             =   120
         Width           =   11460
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   300
            Left            =   9900
            TabIndex        =   4
            Top             =   330
            Width           =   1335
         End
         Begin VB.CommandButton cmdClearCon 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   300
            Left            =   9900
            TabIndex        =   5
            Top             =   705
            Width           =   1335
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Enabled         =   0   'False
            Height          =   315
            Left            =   3615
            TabIndex        =   1
            TabStop         =   0   'False
            Top             =   330
            Width           =   375
         End
         Begin VB.ComboBox cboBudgetYear 
            Height          =   315
            Left            =   2850
            Style           =   2  'Dropdown List
            TabIndex        =   3
            Top             =   705
            Width           =   1215
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Left            =   4035
            TabIndex        =   2
            TabStop         =   0   'False
            Top             =   330
            Width           =   3900
            _ExtentX        =   6879
            _ExtentY        =   556
            BackColor       =   14737632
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
         Begin MSMask.MaskEdBox mskOrgCode 
            Height          =   315
            Left            =   2850
            TabIndex        =   0
            Top             =   330
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            Enabled         =   0   'False
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วยงาน "
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   2040
            TabIndex        =   12
            Top             =   390
            Width           =   735
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1905
            TabIndex        =   11
            Top             =   765
            Width           =   870
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   5295
         Left            =   150
         TabIndex        =   6
         Top             =   1380
         Width           =   11460
         _ExtentX        =   20214
         _ExtentY        =   9340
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
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmACCS101.frx":0000
         FormatStyle(2)  =   "frmACCS101.frx":015C
         FormatStyle(3)  =   "frmACCS101.frx":020C
         FormatStyle(4)  =   "frmACCS101.frx":02C0
         FormatStyle(5)  =   "frmACCS101.frx":0398
         FormatStyle(6)  =   "frmACCS101.frx":0450
         FormatStyle(7)  =   "frmACCS101.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS101.frx":0550
      End
   End
End
Attribute VB_Name = "frmACCS101"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS101"
Private Const SCREEN_ID = gA1_FORM_RECV_BRANCH_BUDGET_CODE
Private Const TITLE_NAME = "สืบค้นเงินโอนขายบิล"

Private Const TEXT_STAGE_S_Y = "รับเงินแล้ว"
Private Const TEXT_STAGE_S = "ส่งให้ภูมิภาค"
Private Const TEXT_STAGE_S_L = "รอรับเงินโอนขายบิล"
Private Const TEXT_STAGE_D = "ร่าง"

Private Const FLAG_STAGE_S = "S"
Private Const FLAG_STAGE_D = "D"

Public Event UnloadForm()

Private Enum DTLSEQ
   C_BRANCH_BUDGET_D_ID = 0
   C_ORG_FULLCODE
   C_ORG_NAME
   C_SEND_DATE
   C_TOTAL_AMT
   C_RECEIVE_DATE
   C_STAGE
   C_RECEIVE_FLAG
   C_COUNT
End Enum

Private Enum GRDCOL
   C_BRANCH_BUDGET_D_ID = 0
   C_RECEIVE_FLAG
   C_ORG_CODE_NAME
   C_SEND_DATE
   C_TOTAL_AMT
   C_RECEIVE_DATE
   C_STAGE
   C_COUNT
End Enum

Private mbFirstLoad As Boolean

Private mOrgID As String
Private mBudgetYear As String
Private mCOrg As clsOrg
Private MainMode As Enum_ScrMode

Private mCGridEX As CGridEX
Private mCArray As CgrdArray

Private bMachineDo As Boolean

Public Property Let P_BUDGET_YEAR(pVal As String)
   mBudgetYear = pVal
End Property

Public Sub SetCboBudgetYear(pBudgetYear As String)
On Error GoTo ErrHandle
bMachineDo = True
   cboBudgetYear.text = pBudgetYear
bMachineDo = False
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetCboBudgetYear")
   Err.Raise gErrhandler.LastErrNo, "SetCboBudgetYear", gErrhandler.LastErrMsg
End Sub

Public Sub SetHighlightGridRow_By_ID(pBranchBudget_D_ID As String)
On Error GoTo ErrHandle

   grdData.row = mCArray.FindPattern(GRDCOL.C_BRANCH_BUDGET_D_ID, pBranchBudget_D_ID)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "HighlightGridRow_By_ID")
   Err.Raise gErrhandler.LastErrNo, "HighlightGridRow_By_ID", gErrhandler.LastErrMsg
End Sub

'##################################################################
'#                                                                #
'#                        FUNCTION ZONE                           #
'#                                                                #
'##################################################################

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "BBD_ID", 1, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "RX_FLAG", 1, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยงาน", 8, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่บันทึกโอนเงิน", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่รับเงินโอนตามระบบ GFMIS", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 4, jgexAlignCenter)
   
   m_TotalWidth = 24
   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, GRID_ROW_HEADER_WIDTH)
   Call mCArray.init(GRDCOL.C_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)
      
   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function LoadData(Optional ShowMsgErr As Boolean = True) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim pData() As String
Dim i As Long
Dim sServiceName As String
Dim sBudgetYear As String
Dim cls As clsPipeData

Dim sStage As String
Dim sRecieveFlag As String

LoadData = False
   mCArray.Clear
   mCGridEX.Rebind
   
   sServiceName = "A1_LstBranchBudgetD"
   
   If Not mBudgetYear = "" Then
      sBudgetYear = mBudgetYear
   Else
      sBudgetYear = IIf(cboBudgetYear.text = "", gUser.Default_Budget_Year, cboBudgetYear.text)
   End If
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mCOrg.ORG_ID) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , ShowMsgErr) Then GoTo BEFORE_EXIT
   
   RowCount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))

   Set cls = New clsPipeData
   Call cls.init(gSaSc, ColumnPipe, RowCount, DTLSEQ.C_COUNT, rcode)
   
   Call cls.SetValue(DTLSEQ.C_BRANCH_BUDGET_D_ID, "BRANCH_BUDGET_D_ID")
   Call cls.SetValue(DTLSEQ.C_ORG_FULLCODE, "ORG_FULLCODE")
   Call cls.SetValue(DTLSEQ.C_ORG_NAME, "ORG_NAME")
   Call cls.SetValue(DTLSEQ.C_SEND_DATE, "SEND_DOC_DATE")
   Call cls.SetValue(DTLSEQ.C_TOTAL_AMT, "TOTAL_AMT")
   Call cls.SetValue(DTLSEQ.C_RECEIVE_DATE, "RECEIVE_DATE")
   Call cls.SetValue(DTLSEQ.C_STAGE, "STAGE")
   Call cls.SetValue(DTLSEQ.C_RECEIVE_FLAG, "RECEIVE_FLAG")

   ReDim pData(GRDCOL.C_COUNT - 1) As String
   For i = 0 To RowCount - 1
   
      pData(GRDCOL.C_BRANCH_BUDGET_D_ID) = cls.GetValue(DTLSEQ.C_BRANCH_BUDGET_D_ID)
      pData(GRDCOL.C_ORG_CODE_NAME) = Format_OrgAddress(cls.GetValue(DTLSEQ.C_ORG_FULLCODE)) & Space(1) & cls.GetValue(DTLSEQ.C_ORG_NAME)
      pData(GRDCOL.C_SEND_DATE) = ThaiDate(cls.GetValue(DTLSEQ.C_SEND_DATE))
      pData(GRDCOL.C_TOTAL_AMT) = Format_Number(cls.GetValue(DTLSEQ.C_TOTAL_AMT))
      pData(GRDCOL.C_RECEIVE_DATE) = ThaiDate(cls.GetValue(DTLSEQ.C_RECEIVE_DATE))
            
      sStage = cls.GetValue(DTLSEQ.C_STAGE)
      sRecieveFlag = cls.GetValue(DTLSEQ.C_RECEIVE_FLAG)
      
      If sStage = FLAG_STAGE_S And sRecieveFlag = "Y" Then
         pData(GRDCOL.C_STAGE) = TEXT_STAGE_S_Y
      ElseIf sStage = FLAG_STAGE_S And gUser.IsOrgCenter Then
         pData(GRDCOL.C_STAGE) = TEXT_STAGE_S
      ElseIf sStage = FLAG_STAGE_S And Not gUser.IsOrgCenter Then
         pData(GRDCOL.C_STAGE) = TEXT_STAGE_S_L
      ElseIf sStage = FLAG_STAGE_D Then
         pData(GRDCOL.C_STAGE) = TEXT_STAGE_D
      End If
      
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

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
ValidateData = False

      If mskOrgCode.text <> gConstOrgAddressFormat Then
         If Not GetOrg_Acc(mCOrg, mskOrgCode, ALL_ORG) Then GoTo BEFORE_EXIT
         txtOrgName.text = mCOrg.Org_Name
      Else
         Call GetResMsg(0, GetMsg(Missing_Data, " " & "รหัสหน่วยงาน" & " "), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If mskOrgCode.Visible = True And mskOrgCode.Enabled = True Then
            mskOrgCode.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If cboBudgetYear.text = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, " " & "ปีงบประมาณ" & " "), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If cboBudgetYear.Visible = True And cboBudgetYear.Enabled = True Then
            cboBudgetYear.SetFocus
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

Private Sub SetLocalMode(Mode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case (Mode)
      Case Initial
         cmdDetail.Enabled = False
         grdData.Enabled = False
         cmdDetailAccount.Visible = False
         cmdDetailAccount.Enabled = False
         
         If gUser.ORG_CENTER = "Y" Then
            mskOrgCode.Enabled = True
            cmdFind.Enabled = True
         Else
            mskOrgCode.Enabled = False
            cmdFind.Enabled = False
         End If
         
      Case Ready
         grdData.Enabled = True
'         cmdDetailAccount.Visible = True
'         cmdDetailAccount.Enabled = True
         
         If (gUser.ORG_CENTER = "Y") Or (gUser.ORG_ID = mCOrg.ORG_ID) Then 'And mCOrg.ORG_CENTER = "Y"
            If mCArray(grdData.row, GRDCOL.C_STAGE) <> CONST_TEXT_DOC_STAGE_D Then
               cmdDetail.Enabled = cBoolTag(cmdDetail.tag)
            End If
         End If
         
         cmdSearch.Enabled = cBoolTag(cmdSearch.tag)
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub cmdClearCon_Click()
On Error GoTo ErrHandle

   If gUser.ORG_CENTER = "Y" Then
      mskOrgCode.text = gConstOrgAddressFormat
      txtOrgName.text = ""
   End If
   
   mCArray.Clear
   mCGridEX.Rebind
   
   If cboBudgetYear.ListCount > 0 Then
      cboBudgetYear.listindex = 0
   Else
      cboBudgetYear.listindex = -1
   End If
      
   MainMode = Initial
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClearCon_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function InitCtrlProperty()
On Error GoTo ErrHandle
Dim TabIndex As Integer
TabIndex = 0

   Call SetCtrlProperty(mskOrgCode, TabIndex)
   Call SetCtrlProperty(cmdFind, TabIndex)
   
   Call SetSmartTextBoxProperty(txtOrgName, TabIndex, True)
   
   Call SetCtrlProperty(cboBudgetYear, TabIndex)
   Call SetCtrlProperty(cmdSearch, TabIndex)
   Call SetCtrlProperty(cmdClearCon, TabIndex)
   Call SetCtrlProperty(grdData, TabIndex)
   Call SetCtrlProperty(cmdDetail, TabIndex)
   Call SetCtrlProperty(cmdExit, TabIndex)
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetCtrl_TabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetCtrl_TabIndex", gErrhandler.LastErrMsg
End Function

'##################################################################
'#                                                                #
'#                      CONTROL EVENT ZONE                        #
'#                                                                #
'##################################################################

Private Sub cmdDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim frm As frmACCS101_1
   Set frm = New frmACCS101_1
   
   frm.P_BRANCH_BUDGET_D_ID = mCArray(grdData.row, GRDCOL.C_BRANCH_BUDGET_D_ID)
   frm.P_ORG_FULL_CODE = mskOrgCode.text
   frm.Show vbModal
   Call Unload(frmACCS101_1)
   
   Set frmACCS101_1 = Nothing
   
   If Not LoadData Then GoTo BEFORE_EXIT
   
   MainMode = Ready
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   
BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDetailAccount_Click()
On Error GoTo ErrHandle
Dim frm2 As frmJournalTracking
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set frm2 = New frmJournalTracking
  If Not frm2.SelectCancel Then
      
         frm2.P_ORG_ID = gUser.ORG_ID
         frm2.P_ORG_CENTER = gUser.ORG_CENTER
         frm2.P_DOC_TYPE = "A101"
         frm2.P_DOC_ID = mCArray(grdData.row, GRDCOL.C_BRANCH_BUDGET_D_ID)
         frm2.P_SERVICE_OPTION = "T"
         frm2.P_APP_CODE = "A1"
         Load frm2
         Call Openform_Child(frm2, frmMain.hWnd, True)
   End If
 
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDetailAccount_Click")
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

Private Sub cmdFind_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not OnCmdOrgClick(mskOrgCode, txtOrgName, mCOrg) Then GoTo BEFORE_EXIT
   
   If mCOrg.ORG_ID = "Y" Then
      If Not LoadDataCBO_BudgetYear(cboBudgetYear, B_CENTER_BUDGET, mCOrg.ORG_ID) Then GoTo BEFORE_EXIT
   Else
      If Not LoadDataCBO_BudgetYear(cboBudgetYear, B_BRANCH_BUDGET, mCOrg.ORG_ID) Then GoTo BEFORE_EXIT
   End If
   
   mCArray.Clear
   mCGridEX.Rebind

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFind_Click")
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

   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not LoadData Then GoTo BEFORE_EXIT
   
   MainMode = Ready
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   
   If (gUser.ORG_CENTER = "Y" And mCOrg.ORG_CENTER = "Y") Or (gUser.ORG_ID = mCOrg.ORG_ID) Then
      If mCArray(grdData.row, GRDCOL.C_STAGE) <> CONST_TEXT_DOC_STAGE_D Then
         cmdDetail.Enabled = cBoolTag(cmdDetail.tag)
      End If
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

Private Sub cboBudgetYear_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If bMachineDo Then GoTo BEFORE_EXIT

   mCArray.Clear
   mCGridEX.Rebind
   
   MainMode = Initial
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboBudgetYear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_SelectionChange()
On Error GoTo ErrHandle

   If mCArray(grdData.row, GRDCOL.C_STAGE) = TEXT_STAGE_S_Y Then
      cmdDetailAccount.Visible = True
      cmdDetailAccount.Enabled = True
   Else
      cmdDetailAccount.Visible = False
      cmdDetailAccount.Enabled = False
   End If
   

   If mCArray(grdData.row, GRDCOL.C_STAGE) = TEXT_STAGE_D Then
      cmdDetail.Enabled = False
   Else
      If grdData.ItemCount > 0 Then
         If gUser.ORG_ID = mCOrg.ORG_ID Then
            cmdDetail.Enabled = cBoolTag(cmdDetail.tag)
         Else
            cmdDetail.Enabled = False
         End If
      End If
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_SelectionChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskOrgCode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not KeyCode = 13 Then GoTo BEFORE_EXIT
   
   If Not GetOrg_Acc(mCOrg, mskOrgCode, ALL_ORG) Then GoTo BEFORE_EXIT
   txtOrgName.text = mCOrg.Org_Name
   
   If Not LoadDataCBO_BudgetYear(cboBudgetYear, B_BRANCH_BUDGET, mCOrg.ORG_ID) Then GoTo BEFORE_EXIT

   cboBudgetYear.listindex = 0

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtOrgName.text = ""
   cboBudgetYear.Clear
   
   cmdDetail.Enabled = False

   mCArray.Clear
   mCGridEX.Rebind

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_Change")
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

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID
  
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
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   Set mCOrg = New clsOrg
   
   Me.tag = SCREEN_ID
   cmdDetail.tag = "DETAIL"
   cmdSearch.tag = "SEARCH"
   
   MainMode = Initial
   
   Call InitForm_Style(Me, True, True)
   Call initGrid
   Call InitCtrlProperty
   
   'Default Value
   mskOrgCode.text = Format_OrgAddress(gUser.ORG_FULLCODE)
   txtOrgName.text = gUser.Org_Name
   
   If Not GetOrg_Acc(mCOrg, mskOrgCode, ALL_ORG) Then GoTo BEFORE_EXIT
   
   If gUser.ORG_CENTER = "Y" Then
      If Not LoadDataCBO_BudgetYear(cboBudgetYear, B_BRANCH_BUDGET, mCOrg.ORG_ID) Then GoTo BEFORE_EXIT
      
      mskOrgCode.Enabled = True
      cmdFind.Enabled = True
      cmdDetail.Enabled = False
      
      If gUser.ORG_CENTER = mCOrg.ORG_CENTER Then
         cmdDetail.Enabled = cBoolTag(cmdDetail.tag)
      End If
   Else
      If Not LoadDataCBO_BudgetYear(cboBudgetYear, B_BRANCH_BUDGET, mCOrg.ORG_ID) Then GoTo BEFORE_EXIT
      
      mskOrgCode.Enabled = False
      cmdFind.Enabled = False
      cmdDetail.Enabled = cBoolTag(cmdDetail.tag)
   End If
   
   cboBudgetYear.listindex = 0
      
   If LoadData(False) Then
      MainMode = Ready
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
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

Private Sub DoExit()
On Error GoTo ErrHandle

   RaiseEvent UnloadForm
   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmACCS101 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
