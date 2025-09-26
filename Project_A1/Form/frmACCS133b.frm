VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS133b 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาข้อมูลเงินโอนขายบิล เพื่อส่งให้ภูมิภาค, ยกเลิกการส่งให้ภูมิภาค"
   ClientHeight    =   5520
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   8475
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5520
   ScaleWidth      =   8475
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   5175
      Left            =   0
      TabIndex        =   2
      Top             =   -60
      Width           =   8475
      Begin GridEX20.GridEX grdData 
         Height          =   4875
         Left            =   60
         TabIndex        =   3
         Top             =   180
         Width           =   8325
         _ExtentX        =   14684
         _ExtentY        =   8599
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
         FormatStyle(1)  =   "frmACCS133b.frx":0000
         FormatStyle(2)  =   "frmACCS133b.frx":015C
         FormatStyle(3)  =   "frmACCS133b.frx":020C
         FormatStyle(4)  =   "frmACCS133b.frx":02C0
         FormatStyle(5)  =   "frmACCS133b.frx":0398
         FormatStyle(6)  =   "frmACCS133b.frx":0450
         FormatStyle(7)  =   "frmACCS133b.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS133b.frx":0550
      End
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   345
      Left            =   30
      TabIndex        =   0
      Top             =   5130
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   345
      Left            =   7140
      TabIndex        =   1
      Top             =   5130
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS133b"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI

Private Const MODULE_NAME = "frmACCS133b"
Private Const SCREEN_ID = "ACCS133b"
Private Const TITLE_NAME = "ข้อมูลเงินโอนขายบิล"

Private mCArray As CgrdArray
Private mCGridEX As CGridEX

Private Const SEND_OPTION As String = "S"
Private Const CANCEL_OPTION As String = "C"

Private mServiceOption As String
Private mBranchBudgetId As String
Private mSelect As Boolean

'----- OUTPUT -----
Private mOrgID As String
Private mSendDocDate As String
Private mJournalId As String
Private mTotalAmt As String
Private mBranchBudgetDIdArray As CgrdArray

Private Enum COL
   C_GFMIS_DATE = 0
   C_SEND_DOC_NO
   C_ORG_FULLNAME
   C_TOTAL_AMT
   C_STATUS
   C_ORG_CODE
   C_ORG_SUBCODE
   C_ORG_NAME
   C_BRANCH_BUDGET_D_ID
   C_BRANCH_BUDGET_ID
   C_SEND_JOURNAL_ID
   C_SEND_DOC_DATE
   C_ORG_ID
   C_COUNT
End Enum

'##################################################################
'#                                                                #
'#                        PROPERTIES ZONE                         #
'#                                                                #
'##################################################################

Public Property Let P_SERVICE_OPTION(Val As String)
   mServiceOption = Val
End Property

Public Property Let P_BRANCH_BUDGET_ID(Val As String)
   mBranchBudgetId = Val
End Property

Public Property Get P_SELECT() As Boolean
   P_SELECT = mSelect
End Property

Public Property Get P_SEND_DOC_DATE() As String
   P_SEND_DOC_DATE = mSendDocDate
End Property

Public Property Get P_ORG_ID() As String
   P_ORG_ID = mOrgID
End Property

Public Property Get P_JOURNAL_ID() As String
   P_JOURNAL_ID = mJournalId
End Property

Public Property Get P_TOTAL_AMT() As String
   P_TOTAL_AMT = mTotalAmt
End Property

Public Property Get P_BRANCH_BUDGET_D_ID() As CgrdArray
   Call CloneCGridArray(mBranchBudgetDIdArray, P_BRANCH_BUDGET_D_ID)
End Property

'##################################################################
'#                                                                #
'#                         FUNCTION ZONE                          #
'#                                                                #
'##################################################################

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Dim i As String

Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, True, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่บันทึกเงินโอน GFMIS", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ GFMIS", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยงาน", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 3, jgexAlignLeft)

   m_TotalWidth = 18
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, GRID_ROW_HEADER_WIDTH)
   Call mCArray.Init(COL.C_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)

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
   Dim Rowcount As Long
   Dim pData(COL.C_COUNT) As String
   Dim i As Long
   Dim cls As clsPipeData
   Dim sTmpSendDate As String
   Dim sTmpJournalID As String

   LoadData = False

   mCArray.Clear
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", mServiceOption) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BRANCH_BUDGET_ID", mBranchBudgetId) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A1_LstBranchBudgetForSend", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   Rowcount = Val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
      
   
   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, ColumnPipe, Rowcount, COL.C_COUNT, rcode) Then
      GoTo BEFORE_EXIT
   End If

   Call cls.SetValue(COL.C_SEND_DOC_NO, "SEND_DOC_NO")
   Call cls.SetValue(COL.C_SEND_DOC_DATE, "SEND_DOC_DATE")
   Call cls.SetValue(COL.C_TOTAL_AMT, "TOTAL_AMT")
   Call cls.SetValue(COL.C_STATUS, "STATUS")
   Call cls.SetValue(COL.C_ORG_CODE, "ORG_CODE")
   Call cls.SetValue(COL.C_ORG_SUBCODE, "ORG_SUBCODE")
   Call cls.SetValue(COL.C_ORG_NAME, "ORG_NAME")
   Call cls.SetValue(COL.C_BRANCH_BUDGET_D_ID, "BRANCH_BUDGET_D_ID")
   Call cls.SetValue(COL.C_BRANCH_BUDGET_ID, "BRANCH_BUDGET_ID")
   Call cls.SetValue(COL.C_SEND_JOURNAL_ID, "SEND_JOURNAL_ID")
   Call cls.SetValue(COL.C_ORG_ID, "ORG_ID")
     
   For i = 1 To Rowcount
      pData(COL.C_SEND_DOC_DATE) = ThaiDate(cls.GetValue(COL.C_SEND_DOC_DATE))
      pData(COL.C_SEND_DOC_NO) = cls.GetValue(COL.C_SEND_DOC_NO)
      pData(COL.C_TOTAL_AMT) = Format_Money(cls.GetValue(COL.C_TOTAL_AMT))
      pData(COL.C_STATUS) = cls.GetValue(COL.C_STATUS)
      pData(COL.C_ORG_CODE) = cls.GetValue(COL.C_ORG_CODE)
      pData(COL.C_ORG_SUBCODE) = cls.GetValue(COL.C_ORG_SUBCODE)
      pData(COL.C_ORG_NAME) = cls.GetValue(COL.C_ORG_NAME)
      pData(COL.C_BRANCH_BUDGET_D_ID) = cls.GetValue(COL.C_BRANCH_BUDGET_D_ID)
      pData(COL.C_BRANCH_BUDGET_ID) = cls.GetValue(COL.C_BRANCH_BUDGET_ID)
      pData(COL.C_SEND_JOURNAL_ID) = cls.GetValue(COL.C_SEND_JOURNAL_ID)
      pData(COL.C_ORG_ID) = cls.GetValue(COL.C_ORG_ID)
      pData(COL.C_ORG_FULLNAME) = pData(COL.C_ORG_CODE) & "-" & pData(COL.C_ORG_SUBCODE) & " " & _
                                                                     Trim$(pData(COL.C_ORG_NAME))
      
      Select Case pData(COL.C_STATUS)
         Case "D"
            pData(COL.C_STATUS) = "ร่าง"
         Case "S"
            pData(COL.C_STATUS) = "ส่งให้ภูมิภาค"
         Case "R"
            pData(COL.C_STATUS) = "รับเงินโอนขายบิลแล้ว"
      End Select
      
      pData(COL.C_GFMIS_DATE) = pData(COL.C_SEND_DOC_DATE)
      
      If mServiceOption = SEND_OPTION Then
         If pData(COL.C_SEND_DOC_DATE) = sTmpSendDate Then
            pData(COL.C_GFMIS_DATE) = ""
         End If
         sTmpSendDate = pData(COL.C_SEND_DOC_DATE)
      ElseIf mServiceOption = CANCEL_OPTION Then
         If pData(COL.C_SEND_JOURNAL_ID) = sTmpJournalID Then
            pData(COL.C_GFMIS_DATE) = ""
         End If
         sTmpJournalID = pData(COL.C_SEND_JOURNAL_ID)
      End If
      
      mCArray.Add pData
   Next i
      
   LoadData = True

BEFORE_EXIT:
   mCGridEX.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

'##################################################################
'#                                                                #
'#                        BUTTON EVENT ZONE                       #
'#                                                                #
'##################################################################

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call DoExit

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle

   Call SelectData
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelect_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SelectData()
On Error GoTo ErrHandle
   
   Dim tmpDate As String
   Dim dblTotalAmt As String
   Dim tmpJournalID As String
   Dim strBranchBudgetDID(1) As String
   Dim i As Long
   
   If Not grdData.row > 0 Then
      GoTo BEFORE_EXIT
   End If
   
   Set mBranchBudgetDIdArray = New CgrdArray
   Call mBranchBudgetDIdArray.Init(1)
   
   mSendDocDate = mCArray(grdData.row, COL.C_SEND_DOC_DATE)
   mOrgID = mCArray(grdData.row, COL.C_ORG_ID)
   mJournalId = mCArray(grdData.row, COL.C_SEND_JOURNAL_ID)
   
   tmpDate = mSendDocDate
   tmpJournalID = mJournalId
   
   dblTotalAmt = 0
   mBranchBudgetDIdArray.Clear
   For i = 1 To mCArray.ItemCount
      If mServiceOption = SEND_OPTION Then
         If mCArray(i, COL.C_SEND_DOC_DATE) = tmpDate Then
            dblTotalAmt = dblTotalAmt + CDbl(Unformat_Money(mCArray(i, COL.C_TOTAL_AMT)))
            strBranchBudgetDID(0) = mCArray(i, COL.C_BRANCH_BUDGET_D_ID)
            mBranchBudgetDIdArray.Add strBranchBudgetDID
         End If
      ElseIf mServiceOption = CANCEL_OPTION Then
         If mCArray(i, COL.C_SEND_JOURNAL_ID) = tmpJournalID Then
            dblTotalAmt = dblTotalAmt + CDbl(Unformat_Money(mCArray(i, COL.C_TOTAL_AMT)))
            strBranchBudgetDID(0) = mCArray(i, COL.C_BRANCH_BUDGET_D_ID)
            mBranchBudgetDIdArray.Add strBranchBudgetDID
         End If
      End If
   Next i
   
   mTotalAmt = Format_Money(str(dblTotalAmt))
   
   mSelect = True
   
   Call DoExit
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectData")
   Err.Raise gErrhandler.LastErrNo, "SelectData", gErrhandler.LastErrMsg
End Sub

'##################################################################
'#                                                                #
'#                       CONTROL EVEN ZONE                        #
'#                                                                #
'##################################################################

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   
   If Not mLock.LockUI Then
      Exit Sub
   End If


   Call InitForm_Style(Me, True, True)
   Call initGrid
   
   Me.Caption = SetFormCaption(TITLE_NAME, SCREEN_ID)
   
   If Not LoadData Then
      mLock.UnlockUI
      cmdSelect.Enabled = False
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

Private Sub DoExit()
On Error GoTo ErrHandle
   
   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub grdData_DblClick()
On Error GoTo ErrHandle

   Call SelectData
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
