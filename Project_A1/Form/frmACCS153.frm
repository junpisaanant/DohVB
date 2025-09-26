VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS153 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ข้อมูลการลงบัญชี [ACCS153]"
   ClientHeight    =   5535
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   10140
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5535
   ScaleWidth      =   10140
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   5415
      Left            =   60
      TabIndex        =   0
      Top             =   60
      Width           =   10035
      Begin VB.CommandButton cmdExit 
         Caption         =   "ปิด"
         Height          =   375
         Left            =   8520
         TabIndex        =   2
         Top             =   4890
         Width           =   1335
      End
      Begin VB.CommandButton cmdSave 
         Caption         =   "บันทึก"
         Height          =   375
         Left            =   120
         TabIndex        =   1
         Top             =   4890
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtDetail 
         Height          =   735
         Left            =   1920
         TabIndex        =   3
         Top             =   4050
         Width           =   7935
         _ExtentX        =   3836
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   14737632
         DisableForeColor=   16777215
         MultiLine       =   -1  'True
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
      Begin GridEX20.GridEX grdData 
         Height          =   3735
         Left            =   180
         TabIndex        =   4
         Top             =   90
         Width           =   9645
         _ExtentX        =   17013
         _ExtentY        =   6588
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         PreviewRowLines =   3
         TabKeyBehavior  =   1
         HeaderStyle     =   2
         MethodHoldFields=   -1  'True
         SelectionStyle  =   1
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ItemCount       =   1
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmACCS153.frx":0000
         FormatStyle(2)  =   "frmACCS153.frx":00E0
         FormatStyle(3)  =   "frmACCS153.frx":023C
         FormatStyle(4)  =   "frmACCS153.frx":02EC
         FormatStyle(5)  =   "frmACCS153.frx":03A0
         FormatStyle(6)  =   "frmACCS153.frx":0478
         FormatStyle(7)  =   "frmACCS153.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS153.frx":0550
      End
      Begin VB.Label lblDetail 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รายละเอียดการลงบัญชี"
         Height          =   195
         Left            =   240
         TabIndex        =   5
         Top             =   4050
         Width           =   1590
      End
   End
End
Attribute VB_Name = "frmACCS153"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS153"
Private Const SCREEN_ID = "ACCS153"
Private Const TITLE_NAME = "ข้อมูลการลงบัญชี"

Private Const PAGE_CODE_ACC101_1 = "101_1"
Private Const PAGE_CODE_ACC133 = "133"

Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private iMode As Enum_ScrMode
Private bFromLoad As Boolean

Private Enum GRDCOL
   C_DATE = 0
   C_DESC
   C_ACC_CODE
   C_DEBIT
   C_CREDIT
   
   C_COUNT
End Enum

Private pHeaderData() As String
Private mCDetailData As CgrdArray

Private pPageDataRowCount As String

Private mOperated As Boolean
Private mOptions As String
Private mBrachBudgetID As String
Private mBranchBudgetD_ID As String

Public Property Let P_OPTION_STATUS(pData As String)
   mOptions = pData
End Property

Public Property Let P_HDR_DATA(pData() As String)
Dim i As Integer
ReDim pPageData(UBound(pData)) As String

   For i = LBound(pData) To UBound(pData)
      pPageData(i) = pData(i)
   Next i
   
End Property

Public Property Let P_DTL_DATA(mCArr As CgrdArray)
   Call CloneCGridArray(mCArr, mCDetailData)
End Property

Public Property Get P_OPERATED() As Boolean
   P_OPERATED = mOperated
End Property

Public Property Let P_BRANCH_BUDGET_ID(sBranchBudget As String)
   mBrachBudgetID = sBranchBudget
End Property

Public Property Let P_BRANCH_BUDGET_D_ID(sBranchBudgetD_ID As String)
   mBranchBudgetD_ID = sBranchBudgetD_ID
End Property

'================================= Function Zone ==================================

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ACC_ID", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายการ", 9, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่บัญชี", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เดบิต", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เครดิต", 2, jgexAlignRight)
   
   m_TotalWidth = 18
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, GRID_ROW_HEADER_WIDTH)
   Call mCArray.Init(GRDCOL.C_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function FrmLoadByOption() As Boolean
On Error GoTo ErrHandle
Dim pData() As String
ReDim pData(GRDCOL.C_COUNT) As String
Dim sDate As String
Dim sDesc As String
Dim sTtAmt As String
Dim sBudgetYear As String
Dim i As Integer
FrmLoadByOption = False




FrmLoadByOption = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FrmLoadByOption")
   Err.Raise gErrhandler.LastErrNo, "FrmLoadByOption", gErrhandler.LastErrMsg
End Function

Private Function PrepairACCJournal() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RecordCount As Long
Dim sServiceName As String
Dim sJournalDesc As String
Dim sTotalAmt As String
Dim cls As clsPipeData
Dim pData() As String
PrepairACCJournal = False
   
'   sServiceName = "A5_LstPrepareJournal"
'   sTotalAmt = mCDetailData(mCDetailData.ItemCount - 1, 9)
'   sJournalDesc = "โอนขายบิลครั้งที่" & cboSendNo.text & "ปีงบประมาณ " & cboBudgetYear.text & _
'                  " จำนวน " & sTotalAmt & " บาท"
'
'   pSASD = gSaSc.SASDAlloc
'   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
'
'   If Not SASDAddVar(gSaSc, pSASD, "RECORD_COUNT_N", "1") Then GoTo BEFORE_EXIT
'
'   'ส่วน Header
'   If Not SASDAddVar_Array(gSaSc, pSASD, "BUDGET_YEAR", cboBudgetYear.text, 0) Then GoTo BEFORE_EXIT
'   If Not SASDAddVar_Array(gSaSc, pSASD, "ORG_ID", gUser.Org_ID, 0) Then GoTo BEFORE_EXIT
'   If Not SASDAddVar_Array(gSaSc, pSASD, "JOURNAL_DATE", mskSendDate.text, 0) Then GoTo BEFORE_EXIT
'   If Not SASDAddVar_Array(gSaSc, pSASD, "JOURNAL_DESC", sJournalDesc, 0) Then GoTo BEFORE_EXIT
'   If Not SASDAddVar_Array(gSaSc, pSASD, "EF_TYPE", "EF18", 0) Then GoTo BEFORE_EXIT
'
'   If Not SASDAddVar_Array(gSaSc, pSASD, "RECORD_COUNT_P", "2", 0) Then GoTo BEFORE_EXIT
'
'   'ส่วน Debit
'   If Not SASDAddVar_Array_2D(gSaSc, pSASD, "JR_FLAG", "D", 0, 0) Then GoTo BEFORE_EXIT
'   If Not SASDAddVar_Array_2D(gSaSc, pSASD, "JR_AMT", sTotalAmt, 0, 0) Then GoTo BEFORE_EXIT
'   If Not SASDAddVar_Array_2D(gSaSc, pSASD, "MAP_ACC_CODE", "M280", 0, 0) Then GoTo BEFORE_EXIT
'
'   'ส่วน Credit
'   If Not SASDAddVar_Array_2D(gSaSc, pSASD, "JR_FLAG", "C", 1, 0) Then GoTo BEFORE_EXIT
'   If Not SASDAddVar_Array_2D(gSaSc, pSASD, "JR_AMT", sTotalAmt, 1, 0) Then GoTo BEFORE_EXIT
'   If Not SASDAddVar_Array_2D(gSaSc, pSASD, "MAP_ACC_CODE", "M290", 1, 0) Then GoTo BEFORE_EXIT
'
'   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
'   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
'
'   RecordCount = val(SASDGetValue(mSasc, rcode, "RECORD_COUNT"))
'   pData(ACCJOU.C_JOU_DATE) = GetServerUserDate()
'
'   For i = 0 To RecordCount - 1
'      pData(ACCJOU.C_ACC_NAME) = ""
'      pData(ACCJOU.C_ACC_CODE) = ""
'      pData(ACCJOU.C_DR_AMT) = ""
'      pData(ACCJOU.C_CR_AMT) = ""
'   Next i
   
PrepairACCJournal = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrepairACCJournal")
   Err.Raise gErrhandler.LastErrNo, "PrepairACCJournal", gErrhandler.LastErrMsg
End Function

Private Function UpdBranchBudgetStage() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sServiceName As String
UpdBranchBudgetStage = False

'   sServiceName = "A1_UpdBranchBudgetStage"
'
'   pSASD = gSaSc.SASDAlloc
'   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
'
'   If Not SASDAddVar(gSaSc, pSASD, "BRANCH_BUDGET_ID", mBrachBudgetID) Then GoTo BEFORE_EXIT
'   If Not SASDAddVar(gSaSc, pSASD, "TO_STAGE", "S") Then GoTo BEFORE_EXIT
'
'   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, edit_Data_Fail) Then GoTo BEFORE_EXIT
'
'   If Not SASDShow_Return_Update(gSaSc, rcode, , "อะไรไม่รู้") Then GoTo BEFORE_EXIT

UpdBranchBudgetStage = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UpdateBranchBudgetStage")
   Err.Raise gErrhandler.LastErrNo, "UpdateBranchBudgetStage", gErrhandler.LastErrMsg
End Function

Private Function UpdBranchBudgetDStage() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sServiceName As String
UpdBranchBudgetDStage = False

'   sServiceName = "A1_UpdBranchBudgetDStage"
'
'   pSASD = gSaSc.SASDAlloc
'   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
'
'   If Not SASDAddVar(gSaSc, pSASD, "BRANCH_BUDGET_D_ID", mBranchBudgetD_ID) Then GoTo BEFORE_EXIT
'   If Not SASDAddVar(gSaSc, pSASD, "TO_RECEIVE_FLAG", IIf(pPageData(PAGEDAT.C_FLAG) = ACC153_FLAG_APPROVE, "Y", "N")) Then GoTo BEFORE_EXIT
'   If Not SASDAddVar(gSaSc, pSASD, "RECEIVE_DATE", pPageData(PAGEDAT.C_RECEIVE_DATE)) Then GoTo BEFORE_EXIT
'   If Not SASDAddVar(gSaSc, pSASD, "RECEIVE_DOC_NO", pPageData(PAGEDAT.C_RECEIVE_DOC_NO)) Then GoTo BEFORE_EXIT
'   If Not SASDAddVar(gSaSc, pSASD, "REMARK", pPageData(PAGEDAT.C_REMARK)) Then GoTo BEFORE_EXIT
'
'   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, edit_Data_Fail) Then GoTo BEFORE_EXIT
'   If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT

UpdBranchBudgetDStage = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UpdBranchBudgetDStage")
   Err.Raise gErrhandler.LastErrNo, "UpdBranchBudgetDStage", gErrhandler.LastErrMsg
End Function

'================================= Sub Program ==================================

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control

   For Each obj In Me
       If (TypeOf obj Is SmartTextBox) Then
           obj.text = ""
       End If
   Next obj

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub cmdSave_Click()
On Error GoTo ErrHandle

   Select Case mOptions
      Case PAGE_CODE_ACC101_1
         If Not UpdBranchBudgetDStage Then GoTo BEFORE_EXIT
         mOperated = True
         MsgBox ("รับเงินโอนขายบิล เรียบร้อยแล้ว")
         
         Call DoExit
      Case PAGE_CODE_ACC133
         If Not UpdBranchBudgetStage Then GoTo BEFORE_EXIT
         mOperated = True
         MsgBox ("ส่ง เงินโอนขายบิล ให้ภูมิภาคเรียบร้อยแล้ว")
         Call DoExit
      Case "ACCS107"
      
         'FUNCTION ลงบัญชี ของ หักเงิน
      
         mOperated = True
         MsgBox ("ส่ง เงินโอนขายบิล ให้ภูมิภาคเรียบร้อยแล้ว")
         Call DoExit
      End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSave_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'================================================================================

'==================================== Event ====================================

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   
   Me.tag = SCREEN_ID
'   cmdAdd.Tag = "ADD"
'   cmdEdit.Tag = "EDIT"
'   cmdDelete.Tag = "DELETE"
   
   Call InitForm_Style(Me, True, True)
   Call initGrid
   If Not FrmLoadByOption Then GoTo BEFORE_EXIT
   
   If Not grdData.ItemCount > 0 Then
      Call ClearField
      iMode = Initial
   Else
      iMode = Ready
      bFromLoad = False
   End If
   
'   Call SetMode(Me, iMode)
'   Call SetButton(iMode)
'   cmdSearch.Visible = False
   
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

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID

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

'===============================================================================

'================================= Button =================================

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

'==========================================================================


