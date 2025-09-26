VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS229t 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "¢éÍÁÙÅ´Í¡àºÕéÂà§Ô¹½Ò¡¸¹Ò¤ÒÃ [ACCS229t]"
   ClientHeight    =   2790
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   8115
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2790
   ScaleWidth      =   8115
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdExit 
      Caption         =   "»Ô´"
      Height          =   375
      Left            =   6840
      TabIndex        =   1
      Top             =   2340
      Width           =   1215
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "àÅ×Í¡"
      Height          =   375
      Left            =   30
      TabIndex        =   0
      Top             =   2340
      Width           =   1215
   End
   Begin GridEX20.GridEX grdData 
      Height          =   2205
      Left            =   30
      TabIndex        =   2
      Top             =   30
      Width           =   8010
      _ExtentX        =   14129
      _ExtentY        =   3889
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
      FormatStyle(1)  =   "frmACCS229t.frx":0000
      FormatStyle(2)  =   "frmACCS229t.frx":015C
      FormatStyle(3)  =   "frmACCS229t.frx":020C
      FormatStyle(4)  =   "frmACCS229t.frx":02C0
      FormatStyle(5)  =   "frmACCS229t.frx":0398
      FormatStyle(6)  =   "frmACCS229t.frx":0450
      FormatStyle(7)  =   "frmACCS229t.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmACCS229t.frx":0550
   End
End
Attribute VB_Name = "frmACCS229t"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS229t"
Private Const SCREEN_ID = "ACCS229t"
Private Const TITLE_NAME = "¢éÍÁÙÅ´Í¡àºÕéÂà§Ô¹½Ò¡¸¹Ò¤ÒÃ"

Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private mLock As ClsLockUI

Private mOrgId As String
Private mBudgetYear As String
Private mRevenueTypeId As String
Private mSelectedArray As CgrdArray
Private m_CANCEL As Boolean

Private sBankTransId  As String
Private sBookBankId As String
Private sBookBankNo As String
Private sBookBankName As String
Private sInsSeqNo As String
Private sTransAmt As String
Private sRcpId As String
Private sRcpNo As String

Private pSelectedBB() As Variant

Private Enum COL
   C_BANK_TRANS_ID
   C_BOOK_BANK_ID
   C_RCP_ID
   C_BOOK_BANK_NO
   C_BOOK_BANK_NAME
   C_TRANS_DATE
   C_INS_SEQ_NO
   C_RCP_NO
   C_TRANS_AMT
   C_COUNT
End Enum

Public Property Let P_ORG_ID(pValue As String)
   mOrgId = pValue
End Property

Public Property Let P_BUDGET_YEAR(pValue As String)
   mBudgetYear = pValue
End Property

Public Property Let P_SELECTED_ARRAY(pValue() As Variant)
   pSelectedBB = pValue
End Property

'************* OUTPUT *************

Public Property Get P_SELECT_CANCEL() As Boolean
   P_SELECT_CANCEL = m_CANCEL
End Property

Public Property Get P_BANK_TRANS_ID() As String
   P_BANK_TRANS_ID = sBankTransId
End Property

Public Property Get P_BOOK_BANK_ID() As String
   P_BOOK_BANK_ID = sBookBankId
End Property

Public Property Get P_BOOK_BANK_NO() As String
   P_BOOK_BANK_NO = sBookBankNo
End Property

Public Property Get P_BOOK_BANK_NAME() As String
   P_BOOK_BANK_NAME = sBookBankName
End Property

Public Property Get P_INS_SEQ_NO() As String
   P_INS_SEQ_NO = sInsSeqNo
End Property

Public Property Get P_TRANS_AMT() As String
   P_TRANS_AMT = sTransAmt
End Property

Public Property Get P_RCP_ID() As String
   P_RCP_ID = sRcpId
End Property

Public Property Get P_RCP_NO() As String
   P_RCP_NO = sRcpNo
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
   cmdSelect.TabIndex = Index
   Index = Index + 1
   cmdExit.TabIndex = Index
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub InitData()
On Error GoTo ErrHandle

   Call InitForm_Style(Me, True, True, True)
   Me.Caption = "¢éÍÁÙÅ´Í¡àºÕéÂà§Ô¹½Ò¡¸¹Ò¤ÒÃ" & Space(1) & "[" & SCREEN_ID & "]"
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
   
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)
  
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ÃËÑÊÍéÒ§ÍÔ§¡ÒÃ¹Ó½Ò¡à§Ô¹", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ÃËÑÊÍéÒ§ÍÔ§ÊÁØ´ºÑ­ªÕ¸¹Ò¤ÒÃ", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ÃËÑÊÍéÒ§ÍÔ§ãºàÊÃç¨ÃÑºà§Ô¹", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "àÅ¢·ÕèÊÁØ´ºÑ­ªÕ¸¹Ò¤ÒÃ", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ª×èÍÊÁØ´ºÑ­ªÕ¸¹Ò¤ÒÃ", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ÇÑ¹·Õè¶Í¹à§Ô¹´Í¡àºÕéÂ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "´Í¡ºÕéÂ§Ç´·Õè", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ÍéÒ§ÍÔ§ãºàÊÃç¨ÃÑºà§Ô¹àÅ¢·Õè", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "¨Ó¹Ç¹à§Ô¹", 3, jgexAlignRight)
   
   Call mCArray.Init(COL.C_COUNT)
   
   m_TotalWidth = 20
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
         
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim pData() As String
   Dim i As Long
   Dim j As Long
   Dim cls As clsPipeData
   Dim lngMinusColCheck As Integer
      
   LoadData = False

   mCArray.Clear
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mOrgId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
                     
   If Not modUtil.CallService(gSaSc, "A2_LstBankTransForSend", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT

   lngMinusColCheck = 1
   
   Set cls = New clsPipeData
   
   Rowcount = val(SASDGetValue(gSaSc, rcode, row_count))
   ReDim pData(COL.C_COUNT) As String
      
      If Not cls.Init(gSaSc, columnpipe, Rowcount, COL.C_COUNT, rcode) Then GoTo BEFORE_EXIT
           
      Call cls.SetValue(COL.C_BANK_TRANS_ID, "BANK_TRANS_ID")
      Call cls.SetValue(COL.C_BOOK_BANK_ID, "BOOK_BANK_ID")
      Call cls.SetValue(COL.C_RCP_ID, "RCP_ID")
      Call cls.SetValue(COL.C_BOOK_BANK_NO, "BOOK_BANK_NO")
      Call cls.SetValue(COL.C_BOOK_BANK_NAME, "BOOK_BANK_NAME")
      Call cls.SetValue(COL.C_TRANS_DATE, "TRANS_DATE")
      Call cls.SetValue(COL.C_INS_SEQ_NO, "INS_SEQ_NO")
      Call cls.SetValue(COL.C_RCP_NO, "RCP_NO")
      Call cls.SetValue(COL.C_TRANS_AMT, "TRANS_AMT")
      
      For i = 0 To Rowcount - 1
         pData(COL.C_BANK_TRANS_ID) = cls.GetValue(COL.C_BANK_TRANS_ID)
         pData(COL.C_BOOK_BANK_ID) = cls.GetValue(COL.C_BOOK_BANK_ID)
         pData(COL.C_RCP_ID) = cls.GetValue(COL.C_RCP_ID)
         pData(COL.C_BOOK_BANK_NO) = Format_BookBankNo(cls.GetValue(COL.C_BOOK_BANK_NO))
         pData(COL.C_BOOK_BANK_NAME) = cls.GetValue(COL.C_BOOK_BANK_NAME)
         pData(COL.C_TRANS_DATE) = ThaiDate(cls.GetValue(COL.C_TRANS_DATE))
         pData(COL.C_INS_SEQ_NO) = cls.GetValue(COL.C_INS_SEQ_NO)
         pData(COL.C_RCP_NO) = cls.GetValue(COL.C_RCP_NO)
         pData(COL.C_TRANS_AMT) = Format_Money(cls.GetValue(COL.C_TRANS_AMT))
         
         For j = 1 To UBound(pSelectedBB)
            If pSelectedBB(j - 1) = pData(COL.C_BANK_TRANS_ID) Then
               GoTo NEXT_LOOP
            End If
         Next j
         
         mCArray.Add pData
NEXT_LOOP:
      Next i

   If mCArray.ItemCount > 0 Then
      cmdSelect.Enabled = True
   Else
      cmdSelect.Enabled = False
   End If
   
   LoadData = True

BEFORE_EXIT:
   mCGridEx.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle
 
   Dim iRow As Long
   iRow = grdData.RowIndex(grdData.Row)
   
    If Not mCArray.ItemCount > 0 Then GoTo BEFORE_EXIT
    If Not grdData.Row > 0 Then GoTo BEFORE_EXIT
   
   sBankTransId = mCArray(iRow, COL.C_BANK_TRANS_ID)
   sBookBankId = mCArray(iRow, COL.C_BOOK_BANK_ID)
   sBookBankNo = mCArray(iRow, COL.C_BOOK_BANK_NO)
   sBookBankName = mCArray(iRow, COL.C_BOOK_BANK_NAME)
   sInsSeqNo = mCArray(iRow, COL.C_INS_SEQ_NO)
   sTransAmt = mCArray(iRow, COL.C_TRANS_AMT)
   sRcpId = mCArray(iRow, COL.C_RCP_ID)
   sRcpNo = mCArray(iRow, COL.C_RCP_NO)
   m_CANCEL = False
   
   Call DoExit
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelect_Click")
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
   Call SetTabIndex
   Call InitData

   Call CenterForm(Me)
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

Private Sub grdData_DblClick()
On Error GoTo ErrHandle
Dim iRow As Long
   iRow = grdData.RowIndex(grdData.Row)
   
    If Not mCArray.ItemCount > 0 Then GoTo BEFORE_EXIT
    If Not grdData.Row > 0 Then GoTo BEFORE_EXIT
   
   sBankTransId = mCArray(iRow, COL.C_BANK_TRANS_ID)
   sBookBankId = mCArray(iRow, COL.C_BOOK_BANK_ID)
   sBookBankNo = mCArray(iRow, COL.C_BOOK_BANK_NO)
   sBookBankName = mCArray(iRow, COL.C_BOOK_BANK_NAME)
   sInsSeqNo = mCArray(iRow, COL.C_INS_SEQ_NO)
   sTransAmt = mCArray(iRow, COL.C_TRANS_AMT)
   sRcpId = mCArray(iRow, COL.C_RCP_ID)
   sRcpNo = mCArray(iRow, COL.C_RCP_NO)
   
   m_CANCEL = False
   
   Call DoExit
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

