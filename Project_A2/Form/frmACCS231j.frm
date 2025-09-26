VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS231j 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ข้อมูลการลงบัญชี [ACCS231j]"
   ClientHeight    =   5265
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   10365
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5265
   ScaleWidth      =   10365
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   4770
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   10400
      Begin VB.CommandButton cmdEditDetail 
         Caption         =   "แก้ไขรายการ"
         Height          =   375
         Left            =   8910
         TabIndex        =   3
         Top             =   3915
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtDescription 
         Height          =   735
         Left            =   1920
         TabIndex        =   4
         Top             =   3915
         Width           =   6945
         _ExtentX        =   12250
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         MaxValue        =   0
         MaxLength       =   500
         MultiLine       =   -1  'True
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
      Begin GridEX20.GridEX grdData 
         Height          =   3735
         Left            =   120
         TabIndex        =   5
         Top             =   120
         Width           =   10120
         _ExtentX        =   17859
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
         FormatStyle(1)  =   "frmACCS231j.frx":0000
         FormatStyle(2)  =   "frmACCS231j.frx":00E0
         FormatStyle(3)  =   "frmACCS231j.frx":023C
         FormatStyle(4)  =   "frmACCS231j.frx":02EC
         FormatStyle(5)  =   "frmACCS231j.frx":03A0
         FormatStyle(6)  =   "frmACCS231j.frx":0478
         FormatStyle(7)  =   "frmACCS231j.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS231j.frx":0550
      End
      Begin VB.Label lblDetail 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รายละเอียดการลงบัญชี"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   240
         TabIndex        =   6
         Top             =   3930
         Width           =   1590
      End
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   120
      TabIndex        =   1
      Top             =   4830
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   8910
      TabIndex        =   0
      Top             =   4830
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS231j"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS231j"
Private Const SCREEN_ID = "ACCS231j"
Private Const TITLE_NAME = "ข้อมูลการลงบัญชี"

Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private mLock As ClsLockUI

Private mBUDGET_YEAR As String
Private mORG_ID As String
Private mMAPPING_TYPE As String
Private mMAPPING_DATE As String
Private mINV_ID As String
Private mDCC_ID As String
Private mREC_COUNT As String
Private mRCP_ID() As String
Private mTOT_MAP_AMT() As String
Private mTOT_MAP_RB_AMT() As String
Private mCN_DCC_ID() As String
Private mRB_WD_ID() As String

Private m_CANCEL As Boolean
Private m_ShowFalg As String

Private Enum COL
   C_JOURNAL_DATE
   C_ACC_NAME
   C_ACC_CODE
   C_DR_AMT
   C_CR_AMT
   C_HILIGHT_FLAG
   C_ACC_ID
   C_JOURNAL_DESCRIPTION
   C_EF_TYPE
   C_JR_ORG_ID
   C_HEADER_FLAG
   C_COUNT
End Enum

'------------------ INPUT -----------------
Public Property Let pBudgetYear(pVal As String)
   mBUDGET_YEAR = pVal
End Property

Public Property Let pOrgId(pVal As String)
   mORG_ID = pVal
End Property

Public Property Let pMappingType(pVal As String)
   mMAPPING_TYPE = pVal
End Property

Public Property Let pMappingDate(pVal As String)
   mMAPPING_DATE = pVal
End Property

Public Property Let pInvId(pVal As String)
   mINV_ID = pVal
End Property

Public Property Let pDccId(pVal As String)
   mDCC_ID = pVal
End Property

Public Property Let pRecCount(pVal As String)
   mREC_COUNT = pVal
End Property

Public Property Let pRcpId(pVal() As String)
   mRCP_ID = pVal
End Property

Public Property Let pTotMapAmt(pVal() As String)
   mTOT_MAP_AMT = pVal
End Property

Public Property Let pTotMapRbAmt(pVal() As String)
   mTOT_MAP_RB_AMT = pVal
End Property

Public Property Let pCnDccId(pVal() As String)
   mCN_DCC_ID = pVal
End Property

Public Property Let pRbWdId(pVal() As String)
   mRB_WD_ID = pVal
End Property

'------------------ OUTPUT -----------------
Public Property Get pCancel() As Boolean
   pCancel = m_CANCEL
End Property

Public Property Get pJournal() As CgrdArray
   Call CloneCGridArray(mCArray, pJournal)
End Property

Public Property Get pShowFalg() As String
   pShowFalg = m_ShowFalg
End Property

'================================= Sub Program =================================

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle

   Dim Index As Integer
   
   Index = 0
   grdData.TabIndex = Index
   Index = Index + 1
   txtDescription.TabIndex = Index
   Index = Index + 1
   cmdSave.TabIndex = Index
   Index = Index + 1
   cmdExit.TabIndex = Index
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub SetProperty()
On Error GoTo ErrHandle

   txtDescription.alignment = vbLeftJustify
   txtDescription.MaxLength = 250
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetProperty")
   err.Raise gErrhandler.LastErrNo, "SetProperty", gErrhandler.LastErrMsg
End Sub

Private Sub InitData()
On Error GoTo ErrHandle

   Call InitForm_Style(Me, True, True, True)
   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"

   Call CenterForm(Me)
   m_CANCEL = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initData")
   err.Raise gErrhandler.LastErrNo, "initData", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   Dim fmtCon As JSFmtCondition
   
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายการ", 8, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่บัญชี", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เดบิต", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เครดิต", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "Flag", 0, jgexAlignRight, , , False)
      
   m_TotalWidth = 20
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   
   Call mCArray.Init(COL.C_COUNT)
      
   Call mCGridEx.InitObject(grdData, mCArray, , False)


   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   
   Set fmtCon = grdData.FmtConditions.Add(COL.C_HILIGHT_FLAG + 1, jgexEqual, "Y")
   fmtCon.FormatStyle.BackColor = &HC0FFFF

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Public Function LoadData(Optional bFrom231 As Boolean = False) As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim recCount As Long
   Dim pData(COL.C_COUNT) As String
   Dim i As Long
   Dim j As Long
   Dim cls As clsPipeData
   Dim sShowFlag As String
   Dim sTmpMoneyType As String
   Dim bFirst As Boolean
      
   LoadData = False
      
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "MAPPING_TYPE", mMAPPING_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "MAPPING_DATE", mMAPPING_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INV_ID", mINV_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DCC_ID", mDCC_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REC_COUNT", mREC_COUNT) Then GoTo BEFORE_EXIT
   
   For i = 0 To val(mREC_COUNT) - 1
      If mMAPPING_TYPE = "R" Then
         If Not SASDAddVar_Array(gSaSc, pSASD, "CN_DCC_ID", mCN_DCC_ID(i), i) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "RB_WD_ID", mRB_WD_ID(i), i) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "TOT_MAP_AMT", mTOT_MAP_AMT(i), i) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "TOT_MAP_RB_AMT", mTOT_MAP_RB_AMT(i), i) Then GoTo BEFORE_EXIT
      Else
         If Not SASDAddVar_Array(gSaSc, pSASD, "RCP_ID", mRCP_ID(i), i) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "TOT_MAP_AMT", mTOT_MAP_AMT(i), i) Then GoTo BEFORE_EXIT
      End If
   Next i
   
   If Not modUtil.CallService(gSaSc, "A2_LstMappingJR", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   sShowFlag = SASDGetValue(gSaSc, rcode, "SHOW_FLAG")
   m_ShowFalg = sShowFlag
   
   If sShowFlag = "N" Then
      GoTo BEFORE_EXIT
   ElseIf bFrom231 Then
      LoadData = True
      GoTo BEFORE_EXIT
   End If
   
   recCount = val(SASDGetValue(gSaSc, rcode, "REC_COUNT"))
   mCArray.Clear

   For i = 0 To recCount - 1
      RowCount = val(SASDGetValue_Array(gSaSc, rcode, row_count, i))
      
      Set cls = New clsPipeData
      If Not cls.Init(gSaSc, ColumnPipe, RowCount, COL.C_COUNT, rcode) Then
         GoTo BEFORE_EXIT
      End If
      
      Call cls.SetValue(COL.C_ACC_ID, "ACC_ID[" & i & "]")
      Call cls.SetValue(COL.C_ACC_CODE, "ACC_CODE[" & i & "]")
      Call cls.SetValue(COL.C_ACC_NAME, "ACC_NAME[" & i & "]")
      Call cls.SetValue(COL.C_DR_AMT, "DR_AMT[" & i & "]")
      Call cls.SetValue(COL.C_CR_AMT, "CR_AMT[" & i & "]")
      
      For j = 1 To RowCount
         If j = 1 Then
            pData(COL.C_JOURNAL_DATE) = ThaiDate(SASDGetValue_Array(gSaSc, rcode, "JOURNAL_DATE", i))
         Else
            pData(COL.C_JOURNAL_DATE) = ""
         End If
         
         pData(COL.C_ACC_NAME) = cls.GetValue(COL.C_ACC_NAME)
         pData(COL.C_ACC_CODE) = cls.GetValue(COL.C_ACC_CODE)
         pData(COL.C_DR_AMT) = Format_Money(cls.GetValue(COL.C_DR_AMT))
         pData(COL.C_CR_AMT) = Format_Money(cls.GetValue(COL.C_CR_AMT))
         pData(COL.C_ACC_ID) = cls.GetValue(COL.C_ACC_ID)
         pData(COL.C_JOURNAL_DESCRIPTION) = SASDGetValue_Array(gSaSc, rcode, "JOURNAL_DESCRIPTION", i)
         pData(COL.C_EF_TYPE) = SASDGetValue_Array(gSaSc, rcode, "EF_TYPE", i)
         pData(COL.C_JR_ORG_ID) = SASDGetValue_Array(gSaSc, rcode, "JR_ORG_ID", i)
         
         If pData(COL.C_JR_ORG_ID) <> gUser.ORG_ID Then
            pData(COL.C_HILIGHT_FLAG) = "Y"
         Else
            pData(COL.C_HILIGHT_FLAG) = ""
         End If
         
         pData(COL.C_HEADER_FLAG) = i
         
         If pData(COL.C_DR_AMT) <> "-" Then
            If sTmpMoneyType = "D" Then
               bFirst = False
            Else
               bFirst = True
            End If
            sTmpMoneyType = "D"
         End If
         
         If pData(COL.C_CR_AMT) <> "-" Then
            If sTmpMoneyType = "C" Then
               bFirst = False
            Else
               bFirst = True
            End If
            sTmpMoneyType = "C"
         End If
         
         pData(COL.C_ACC_NAME) = Format_Cr_Dr(pData(COL.C_ACC_NAME), sTmpMoneyType, bFirst)
   
         mCArray.Add pData
      Next j
      
      pData(COL.C_JOURNAL_DATE) = ""
      pData(COL.C_ACC_NAME) = pData(COL.C_JOURNAL_DESCRIPTION)
      pData(COL.C_ACC_CODE) = ""
      pData(COL.C_DR_AMT) = ""
      pData(COL.C_CR_AMT) = ""
      pData(COL.C_ACC_ID) = ""
      pData(COL.C_JOURNAL_DESCRIPTION) = pData(COL.C_JOURNAL_DESCRIPTION)
      pData(COL.C_EF_TYPE) = ""
      pData(COL.C_JR_ORG_ID) = ""
'      pData(COL.C_HILIGHT_FLAG) = ""
      pData(COL.C_HEADER_FLAG) = i
      
      mCArray.Add pData
   Next i
   
   mCGridEx.Rebind

   LoadData = True

BEFORE_EXIT:
   Set cls = Nothing
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub SelectData()
On Error GoTo ErrHandle

   If Not mCArray.ItemCount > 0 Then
      GoTo BEFORE_EXIT
   End If
   If Not grdData.row > 0 Then
      GoTo BEFORE_EXIT
   End If
   
   m_CANCEL = False
   
   Call DoExit

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectData")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEditDetail_Click()
On Error GoTo ErrHandle

   Call changeJournalDescription
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEditDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub changeJournalDescription()
On Error GoTo ErrHandle
   
   Dim i As Long
   Dim sHeaderFlag As String
   Dim sRow As Long
   
   If Not AccValidate_Lengh(txtDescription.Text, lblDetail.Caption, 1, 250, True) Then
      mLock.UnlockUI
      If txtDescription.Visible And txtDescription.Enabled Then
         txtDescription.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   sRow = grdData.row
   sHeaderFlag = mCArray(grdData.row, COL.C_HEADER_FLAG)
   
   For i = 1 To mCArray.ItemCount
      If mCArray(i, COL.C_HEADER_FLAG) = sHeaderFlag Then
         mCArray(i, COL.C_JOURNAL_DESCRIPTION) = Trim$(txtDescription.Text)
         If mCArray(i, COL.C_ACC_ID) = "" Then
            mCArray(i, COL.C_ACC_NAME) = Trim$(txtDescription.Text)
         End If
      End If
   Next i
   
   mCGridEx.Rebind
   grdData.row = sRow
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "changeJournalDecription")
   err.Raise gErrhandler.LastErrNo, "changeJournalDecription", gErrhandler.LastErrMsg
End Sub

Private Sub cmdSave_Click()
On Error GoTo ErrHandle

   Call SelectData
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSave_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'==================================== Event ====================================

Private Sub Form_Load()
On Error GoTo ErrHandle
   
   Set mLock = New ClsLockUI
   Call mLock.Init(Me)
   
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call initGrid
   Call SetProperty
   Call SetTabIndex
   Call InitData
   
   If Not LoadData Then
      GoTo BEFORE_EXIT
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

'==================================== Button ====================================

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   m_CANCEL = True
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

Private Sub grdData_SelectionChange()
On Error GoTo ErrHandle

   If Not grdData.row > 0 Then
      GoTo BEFORE_EXIT
   End If
   
   If Not mCArray.ItemCount > 0 Then
      GoTo BEFORE_EXIT
   End If
   
   txtDescription.Text = mCArray(grdData.row, COL.C_JOURNAL_DESCRIPTION)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_SelectionChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
