VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS107s 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ข้อมูลการหักเงินงบประมาณ [frmACCS107s]"
   ClientHeight    =   7155
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   8670
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7155
   ScaleWidth      =   8670
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   19
      Top             =   6735
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   7260
      TabIndex        =   20
      Top             =   6735
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6795
      Left            =   60
      TabIndex        =   21
      Top             =   -90
      Width           =   8535
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   1815
         Left            =   90
         TabIndex        =   22
         Top             =   120
         Width           =   8355
         Begin VB.ComboBox cboBudgetYear 
            Height          =   315
            Left            =   1785
            Style           =   2  'Dropdown List
            TabIndex        =   1
            Top             =   210
            Width           =   1275
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Left            =   2550
            TabIndex        =   4
            TabStop         =   0   'False
            Top             =   585
            Width           =   375
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   315
            Left            =   6870
            TabIndex        =   16
            Top             =   585
            Width           =   1335
         End
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Index           =   1
            Left            =   5955
            Style           =   1  'Graphical
            TabIndex        =   11
            TabStop         =   0   'False
            Top             =   990
            Width           =   375
         End
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Index           =   0
            Left            =   2970
            Style           =   1  'Graphical
            TabIndex        =   8
            TabStop         =   0   'False
            Top             =   990
            Width           =   375
         End
         Begin VB.CommandButton cmdClearCon 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   315
            Left            =   6870
            TabIndex        =   17
            Top             =   990
            Width           =   1335
         End
         Begin EMS.SmartTextBox txtF128No 
            Height          =   315
            Left            =   1785
            TabIndex        =   13
            Top             =   1380
            Width           =   1575
            _extentx        =   2778
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disablebackcolor=   16777215
            disableforecolor=   0
            maxlength       =   20
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS107s.frx":0000
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   0
            Left            =   1785
            TabIndex        =   7
            Top             =   990
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   1
            Left            =   4755
            TabIndex        =   10
            Top             =   990
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Left            =   2970
            TabIndex        =   5
            Top             =   585
            Width           =   3375
            _extentx        =   5953
            _extenty        =   556
            backcolor       =   14737632
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            maxvalue        =   0
            maxlength       =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   "สำนักเครื่องกลและสื่อสาร"
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS107s.frx":002C
         End
         Begin MSMask.MaskEdBox mskOrgCode 
            Height          =   315
            Left            =   1785
            TabIndex        =   3
            Top             =   585
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtPVNo 
            Height          =   315
            Left            =   4755
            TabIndex        =   15
            Top             =   1380
            Width           =   1575
            _extentx        =   2778
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disablebackcolor=   16777215
            disableforecolor=   0
            maxlength       =   20
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS107s.frx":0058
         End
         Begin VB.Label lblBudgetYear 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ปีงบประมาณ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   810
            TabIndex        =   0
            Top             =   270
            Width           =   870
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่ใบสำคัญจ่าย"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3435
            TabIndex        =   14
            Top             =   1440
            Width           =   1230
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วยงาน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   975
            TabIndex        =   2
            Top             =   645
            Width           =   690
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่ พ.1-28"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   795
            TabIndex        =   12
            Top             =   1440
            Width           =   870
         End
         Begin VB.Label lblDateTo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4485
            TabIndex        =   9
            Top             =   1050
            Width           =   180
         End
         Begin VB.Label lblDateFr 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่หักเงิน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   870
            TabIndex        =   6
            Top             =   1050
            Width           =   795
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   4725
         Left            =   90
         TabIndex        =   18
         Top             =   1980
         Width           =   8355
         _ExtentX        =   14737
         _ExtentY        =   8334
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
         FormatStyle(1)  =   "frmACCS107s.frx":0084
         FormatStyle(2)  =   "frmACCS107s.frx":01E0
         FormatStyle(3)  =   "frmACCS107s.frx":0290
         FormatStyle(4)  =   "frmACCS107s.frx":0344
         FormatStyle(5)  =   "frmACCS107s.frx":041C
         FormatStyle(6)  =   "frmACCS107s.frx":04D4
         FormatStyle(7)  =   "frmACCS107s.frx":05B4
         ImageCount      =   0
         PrinterProperties=   "frmACCS107s.frx":05D4
      End
   End
End
Attribute VB_Name = "frmACCS107s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS107s"
Private Const SCREEN_ID = "ACCS107s"
Private Const TITLE_NAME = "ข้อมูลการหักเงินงบประมาณ"
Private CountAct As Long

Private Enum COL
   C_DEBIT_DATE = 0
   C_REF_TYPE
   C_DOC_NO
   C_TOTAL_AMT
   
   C_DEBIT_ID
   C_PAY_PERIOD_NO
   C_DOC_REQ_TYPE
   C_COUNT
End Enum

Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private mCOrg As clsOrg

Private blckOrg As Boolean

Private MainMode As Enum_ScrMode

Dim mSelected As Boolean
Dim mDebitID As String
Dim bHasRecord As Boolean
Private cusCode As String
Private cusName As String

Private mCurrBudgetYear As String

Public Property Get P_DEBIT_ID() As String
   P_DEBIT_ID = mDebitID
End Property

Public Property Get P_SELECTED() As Boolean
   P_SELECTED = mSelected
End Property

Public Property Let P_LOCK_ORG(lck_org As Boolean)
   blckOrg = lck_org
End Property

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

   Call Grid_Init_Default(grdData, True, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่หักเงิน", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เอกสาร", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 4, jgexAlignRight)
   
   m_TotalWidth = 17
   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, GRID_ROW_HEADER_WIDTH)
   Call mCArray.Init(COL.C_COUNT)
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
Dim i As Long
Dim sServiceName As String
Dim cls As clsPipeData

Dim sDateFr As String, sDateTo As String
Dim sF128No As String
Dim sPVNo As String

LoadData = False
mCArray.Clear
mCGridEX.Rebind
 
   sServiceName = "A1_LstDebitMoney"
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   sDateFr = DateDMY2YMD(mskDate(0).text)
   sDateTo = DateDMY2YMD(mskDate(1).text)
   sF128No = txtF128No.text
   sPVNo = txtPVNo.text
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mCOrg.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DEBIT_DATE_FR", sDateFr) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DEBIT_DATE_TO", sDateTo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", cboBudgetYear.text) Then GoTo BEFORE_EXIT
   
   If sF128No <> "" Then If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", sF128No) Then GoTo BEFORE_EXIT
   If sPVNo <> "" Then If Not SASDAddVar(gSaSc, pSASD, "PV_NO", sPVNo) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   rowCount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
   
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, ColumnPipe, rowCount, COL.C_COUNT, rcode)
   
   Call cls.SetValue(COL.C_DEBIT_ID, "DEBIT_ID")
   Call cls.SetValue(COL.C_DOC_REQ_TYPE, "DOC_REQ_TYPE")
   Call cls.SetValue(COL.C_DEBIT_DATE, "DEBIT_DATE")
   Call cls.SetValue(COL.C_REF_TYPE, "REF_TYPE")
   Call cls.SetValue(COL.C_DOC_NO, "DOC_NO")
   Call cls.SetValue(COL.C_TOTAL_AMT, "TOTAL_AMT")
   
   Call cls.SetValue(COL.C_PAY_PERIOD_NO, "PAY_PERIOD_NO")
   
   ReDim pData(COL.C_COUNT) As String
   
   For i = 0 To rowCount - 1
      pData(COL.C_DEBIT_ID) = cls.GetValue(COL.C_DEBIT_ID)
      pData(COL.C_DOC_REQ_TYPE) = cls.GetValue(COL.C_DOC_REQ_TYPE)
      pData(COL.C_DEBIT_DATE) = ThaiDate(cls.GetValue(COL.C_DEBIT_DATE))
      pData(COL.C_REF_TYPE) = IIf(cls.GetValue(COL.C_REF_TYPE) = gREF_DOC_TYPE_PV, gREF_DOC_TYPE_TEXT_PV, gREF_DOC_TYPE_TEXT_F128)
      
      pData(COL.C_TOTAL_AMT) = Format_Number(cls.GetValue(COL.C_TOTAL_AMT))
      
      pData(COL.C_PAY_PERIOD_NO) = cls.GetValue(COL.C_PAY_PERIOD_NO)
      pData(COL.C_DOC_NO) = FormatDocNoWithPayPeriodNo(cls.GetValue(COL.C_DOC_NO), pData(COL.C_PAY_PERIOD_NO))
      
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
Dim WhichError As Enum_ErrorType
ValidateData = False

   If mskOrgCode.text <> gConstOrgAddressFormat Then
      If Not GetOrg_Acc(mCOrg, mskOrgCode, ALL_ORG) Then GoTo BEFORE_EXIT
      txtOrgName.text = mCOrg.ORG_NAME
   Else
      Call GetResMsg(0, GetMsg(Missing_Data, lblOrg.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If mskOrgCode.Visible = True And mskOrgCode.Enabled = True Then
         mskOrgCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_FromTo_Ex(mskDate(0), mskDate(1), lblDateFr.Caption, "วันที่หักเงิน " & lblDateTo.Caption, False, False, , WhichError) Then
      Select Case WhichError
         Case ERR_TYPE_FROM
            If mskDate(IDX.I_FR).Visible And mskDate(IDX.I_TO).Enabled Then
               mskDate(IDX.I_FR).SetFocus
            End If
         Case ERR_TYPE_TO
            If mskDate(IDX.I_TO).Visible And mskDate(IDX.I_TO).Enabled Then
               mskDate(IDX.I_TO).SetFocus
            End If
         End Select
      GoTo BEFORE_EXIT
   End If
   
ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub ClearGrid()
On Error GoTo ErrHandle

   If mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   
   mCArray.Clear
   mCGridEX.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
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

Private Sub InitCtrlProperty()
On Error GoTo ErrHandle
Dim TabIndex As Integer
TabIndex = 0

   Call SetCtrlProperty(cboBudgetYear, TabIndex)
   Call SetCtrlProperty(mskOrgCode, TabIndex)
   Call SetCtrlProperty(cmdFind, TabIndex)
   
   Call SetSmartTextBoxProperty(txtOrgName, TabIndex, True)
   
   Call SetCtrlProperty(mskDate(IDX.I_FR), TabIndex)
   Call SetCtrlProperty(cmdCalen(IDX.I_FR), TabIndex)
   Call SetCtrlProperty(mskDate(IDX.I_TO), TabIndex)
   Call SetCtrlProperty(cmdCalen(IDX.I_TO), TabIndex)
   
   Call SetSmartTextBoxProperty(txtF128No, TabIndex, , , gMaxLengthDocNo)
   Call SetSmartTextBoxProperty(txtPVNo, TabIndex, , , gMaxLengthDocNo)
   
   Call SetCtrlProperty(cmdSearch, TabIndex)
   Call SetCtrlProperty(cmdClearCon, TabIndex)
   
   Call SetCtrlProperty(grdData, TabIndex)
   
   Call SetCtrlProperty(cmdSelect, TabIndex)
   Call SetCtrlProperty(cmdExit, TabIndex)
  
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCtrlProperty")
   Err.Raise gErrhandler.LastErrNo, "InitCtrlProperty", gErrhandler.LastErrMsg
End Sub

'##################################################################
'#                                                                #
'#                      CONTROL EVENT ZONE                        #
'#                                                                #
'##################################################################

Private Sub cmdClearCon_Click()
On Error GoTo ErrHandle

   If cboBudgetYear.ListCount > 0 Then
      cboBudgetYear.listindex = 0
   Else
      cboBudgetYear.listindex = -1
   End If

   If gUser.ORG_CENTER = "Y" Then
      mskOrgCode.text = gConstOrgAddressFormat
      txtOrgName.text = ""
   End If
   
   mskDate(IDX.I_FR).text = gConstMskDate
   mskDate(IDX.I_TO).text = gConstMskDate
   
   txtF128No.text = ""
   txtPVNo.text = ""
   
   MainMode = Initial
   Call ClearGrid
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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   MainMode = Initial
   Call SetLocalMode(MainMode)

   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not LoadData Then GoTo BEFORE_EXIT
   
   MainMode = Ready
   Call SetLocalMode(MainMode)

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle

   mDebitID = mCArray(grdData.RowIndex(grdData.row), COL.C_DEBIT_ID)
   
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

   mDebitID = mCArray(grdData.RowIndex(grdData.row), COL.C_DEBIT_ID)
   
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

   If Not OnCmdOrgClick(mskOrgCode, txtOrgName, mCOrg, ALL_ORG) Then GoTo BEFORE_EXIT
   If mCOrg.ORG_CENTER = "Y" Then
      Call LoadDataCBO_BudgetYear(cboBudgetYear, B_CENTER_BUDGET, mCOrg.ORG_ID)
   Else
      Call LoadDataCBO_BudgetYear(cboBudgetYear, B_BRANCH_BUDGET, mCOrg.ORG_ID)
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

Private Sub cboBudgetYear_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If mCurrBudgetYear = cboBudgetYear.text Then GoTo BEFORE_EXIT
   
   MainMode = Initial
   Call ClearGrid
   Call SetLocalMode(MainMode)

   mCurrBudgetYear = cboBudgetYear.text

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

Private Sub cmdCalen_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClickCalendar(mskDate(index))
   If Not mLock Is Nothing Then mLock.UnlockUI
   If mskDate(index).Enabled Then mskDate(index).SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCalen_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_Change(index As Integer)
On Error GoTo ErrHandle

   MainMode = Initial
   Call ClearGrid
   Call SetLocalMode(MainMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_GotFocus(index As Integer)
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDate(index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_Change()
On Error GoTo ErrHandle

   txtOrgName.text = ""
   
   MainMode = Initial
   Call ClearGrid
   Call SetLocalMode(MainMode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_Change")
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

Private Sub mskOrgCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT

   If Not GetOrg_Acc(mCOrg, mskOrgCode, ALL_ORG) Then GoTo BEFORE_EXIT
   txtOrgName.text = mCOrg.ORG_NAME
   If mCOrg.ORG_CENTER = "Y" Then
      Call LoadDataCBO_BudgetYear(cboBudgetYear, B_CENTER_BUDGET, mCOrg.ORG_ID)
   Else
      Call LoadDataCBO_BudgetYear(cboBudgetYear, B_BRANCH_BUDGET, mCOrg.ORG_ID)
   End If
   
   mCArray.Clear
   mCGridEX.Rebind

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF128No_Change()
On Error GoTo ErrHandle

   MainMode = Initial
   Call ClearGrid
   Call SetLocalMode(MainMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtF128No_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF128No_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtF128No)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtF128No_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPvNo_Change()
On Error GoTo ErrHandle

   MainMode = Initial
   Call ClearGrid
   Call SetLocalMode(MainMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPVNo_Click")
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
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   Set mCOrg = New clsOrg
   
   Me.tag = SCREEN_ID
   Me.Caption = SetFormCaption(TITLE_NAME, SCREEN_ID)
   
   Call InitForm_Style(Me, True, True)
   Call initGrid
   Call InitCtrlProperty
   Call LoadP2PicCalen(cmdCalen(IDX.I_FR), cmdCalen(IDX.I_TO))

   mskOrgCode.text = Format_OrgAddress(gUser.ORG_FULLCODE)
   txtOrgName.text = gUser.ORG_NAME
   mCOrg.ORG_ID = gUser.ORG_ID
   mCOrg.ORG_CENTER = gUser.ORG_CENTER

   If gUser.ORG_CENTER = "Y" Then
      Call LoadDataCBO_BudgetYear(cboBudgetYear, B_CENTER_BUDGET, mCOrg.ORG_ID)
   Else
      Call LoadDataCBO_BudgetYear(cboBudgetYear, B_BRANCH_BUDGET, mCOrg.ORG_ID)
   End If

   If blckOrg Then
      cmdFind.Enabled = False
      mskOrgCode.Enabled = False
      txtOrgName.Enabled = False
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
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmACCS107s = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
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

Private Sub txtPvNo_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtPVNo)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPVNo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
