VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsAccJournal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME = "clsAccJournal"

Private Type JNDetail
   accId  As String
   mapAccCode As String
   revenueTypeId As String
   expDId  As String
   jrFlag  As String
   jrAmt  As String
   drAmt As String
   crAmt As String
End Type

Private Type JNHeader
   budgetYear As String
   OrgId As String
   journalId As String
   journalDate As String
   journalDesc As String
   efType As String
   Item() As JNDetail
   journalGroup As String
End Type

Private mNormalJournal As Enum_ClsAcc_ServiceName
Private mCount As Long
Private mDetailCount As Long
Private mDataHeader() As JNHeader
Private mPSASDA2_LstReceiptJR As Long
Private mPSASDA1_LstAdjustBankBalanceJR As Long
Private mPSASDA2_LstCBRefundJR As Long
Private mPSASDA2_LstWithdrawJr As Long
Private mIsCanceled As Boolean

Private Enum COL
   JOURNAL_DATE = 0
   JOURNAL_DETAIL
   acc_code
   DR_AMT
   CR_AMT
   ACC_ID
   JOURNAL_DESCRIPTION
   acc_name
   JOURNAL_GROUP
   status
   JR_FLAG
   JR_AMT
   count
End Enum

Public Sub Initialize(Optional pJournalOption As Enum_ClsAcc_ServiceName = Normal)
On Error GoTo ErrHandle

   mNormalJournal = pJournalOption
   mCount = 0
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Initialize")
   err.Raise gErrhandler.LastErrNo, "Initialize", gErrhandler.LastErrMsg
End Sub

Public Function GetDetailCount(Index As Long) As Long
On Error GoTo ErrHandle

   GetDetailCount = UBound(mDataHeader(Index).Item)
   
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetDetailCount")
   err.Raise gErrhandler.LastErrNo, "GetDetailCount", gErrhandler.LastErrMsg
End Function

Public Function GetHeaderCount() As Long
On Error GoTo ErrHandle

      GetHeaderCount = UBound(mDataHeader)

   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetHeaderCount")
   err.Raise gErrhandler.LastErrNo, "GetHeaderCount", gErrhandler.LastErrMsg
End Function

Public Function isCanceled() As Boolean
On Error GoTo ErrHandle

   isCanceled = mIsCanceled
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "isCanceled")
   err.Raise gErrhandler.LastErrNo, "isCanceled", gErrhandler.LastErrMsg
End Function

Public Sub AddJrDetail(jtFlag As String, jrAmt As String, sAccId As String, _
                        sMapAccCode As String, sRevenutTId As String, expDId As String)
On Error GoTo ErrHandle
   
   Dim i As Long
   mDetailCount = mDetailCount + 1
   i = mDetailCount
   ReDim Preserve mDataHeader(mCount).Item(i) As JNDetail
   
   mDataHeader(mCount).Item(i).accId = sAccId
   mDataHeader(mCount).Item(i).mapAccCode = sMapAccCode
   mDataHeader(mCount).Item(i).revenueTypeId = sRevenutTId
   mDataHeader(mCount).Item(i).expDId = expDId
   mDataHeader(mCount).Item(i).jrFlag = jtFlag
   mDataHeader(mCount).Item(i).jrAmt = jrAmt
   
   If jtFlag = "C" Then
      mDataHeader(mCount).Item(i).drAmt = ""
      mDataHeader(mCount).Item(i).crAmt = jrAmt
   Else
      mDataHeader(mCount).Item(i).drAmt = jrAmt
      mDataHeader(mCount).Item(i).crAmt = ""
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddJrDetail")
   err.Raise gErrhandler.LastErrNo, "AddJrDetail", gErrhandler.LastErrMsg
End Sub

Private Function Addvar_Special(ByRef pSASD As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim j As Long
Dim detailCount As Long

   detailCount = GetDetailCount(1)
   If Not SASDAddVar(gSaSc, pSASD, "JOURNAL_DESCRIPTION", mDataHeader(1).journalDesc) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "JOURNAL_ID", mDataHeader(1).journalId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "JOURNAL_DATE", mDataHeader(1).journalDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EF_TYPE", mDataHeader(1).efType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REC_COUNT", detailCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "JOURNAL_RECORD_COUNT", detailCount) Then GoTo BEFORE_EXIT
   
   For j = 1 To detailCount
      
      If Not SASDAddVar_Array(gSaSc, pSASD, "ACC_ID", mDataHeader(1).Item(j).accId, j - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "DR_AMT", Unformat_Money(mDataHeader(1).Item(j).drAmt), j - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "CR_AMT", Unformat_Money(mDataHeader(1).Item(j).crAmt), j - 1) Then GoTo BEFORE_EXIT
   Next j
   Addvar_Special = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Addvar_Special")
   err.Raise gErrhandler.LastErrNo, "Addvar_Special", gErrhandler.LastErrMsg
End Function

Private Function Addvar_SendJR(ByRef pSASD As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim j As Long
Dim detailCount As Long

   For i = 1 To UBound(mDataHeader)
      detailCount = GetDetailCount(i)
      If Not SASDAddVar_Array(gSaSc, pSASD, "JOURNAL_DESCRIPTION", mDataHeader(i).journalDesc, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "JOURNAL_ID", mDataHeader(i).journalId, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "JOURNAL_DATE", mDataHeader(i).journalDate, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "EF_TYPE", mDataHeader(i).efType, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "JR_BUDGET_YEAR", mDataHeader(i).budgetYear, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "JOURNAL_RECORD_COUNT", detailCount, i - 1) Then GoTo BEFORE_EXIT
      For j = 1 To detailCount
         
         If Not SASDAddVar_Array(gSaSc, pSASD, "ACC_ID[" & i - 1 & "]", mDataHeader(i).Item(j).accId, j - 1) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "DR_AMT[" & i - 1 & "]", Unformat_Money(mDataHeader(i).Item(j).drAmt), j - 1) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "CR_AMT[" & i - 1 & "]", Unformat_Money(mDataHeader(i).Item(j).crAmt), j - 1) Then GoTo BEFORE_EXIT
      Next j
      
   Next i
   If Not SASDAddVar(gSaSc, pSASD, "JOURNAL_ROW_COUNT", UBound(mDataHeader)) Then GoTo BEFORE_EXIT
   
   Addvar_SendJR = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Addvar_SendJR")
   err.Raise gErrhandler.LastErrNo, "Addvar_SendJR", gErrhandler.LastErrMsg
End Function

Private Function Addvar_AdjustBankBalanceJR(ByRef pSASD As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim j As Long
Dim detailCount As Long

   For i = 1 To UBound(mDataHeader)
      detailCount = GetDetailCount(i)
      If Not SASDAddVar_Array(gSaSc, pSASD, "JOURNAL_DESCRIPTION", mDataHeader(i).journalDesc, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "JOURNAL_GROUP", mDataHeader(i).journalGroup, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "JOURNAL_ID", mDataHeader(i).journalId, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "JOURNAL_DATE", mDataHeader(i).journalDate, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "EF_TYPE", mDataHeader(i).efType, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "JOURNAL_RECORD_COUNT", detailCount, i - 1) Then GoTo BEFORE_EXIT
      For j = 1 To detailCount
         
         If Not SASDAddVar_Array(gSaSc, pSASD, "ACC_ID[" & i - 1 & "]", mDataHeader(i).Item(j).accId, j - 1) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "DR_AMT[" & i - 1 & "]", Unformat_Money(mDataHeader(i).Item(j).drAmt), j - 1) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "CR_AMT[" & i - 1 & "]", Unformat_Money(mDataHeader(i).Item(j).crAmt), j - 1) Then GoTo BEFORE_EXIT
      Next j
      
   Next i
   If Not SASDAddVar(gSaSc, pSASD, "JOURNAL_ROW_COUNT", UBound(mDataHeader)) Then GoTo BEFORE_EXIT
   
   Addvar_AdjustBankBalanceJR = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Addvar_AdjustBankBalanceJR")
   err.Raise gErrhandler.LastErrNo, "Addvar_AdjustBankBalanceJR", gErrhandler.LastErrMsg
End Function

Public Function AddVar_InsAcc(ByRef pSASD As Long, Optional b1Haeder As Boolean = False) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim j As Long
Dim detailCount As Long
   AddVar_InsAcc = False
      
   If (mNormalJournal <> Normal Or b1Haeder) And (mNormalJournal <> A2_LstSendJR) And (mNormalJournal <> A2_LstCBRefundJR Or b1Haeder) And (mNormalJournal <> A2_LstReceiptRvJR Or b1Haeder) And (mNormalJournal <> A2_LstDefaultJR Or b1Haeder) And (mNormalJournal <> A1_LstAdjustBankBalanceJR) And (mNormalJournal <> A2_LstReceiptJR) And mNormalJournal <> A2_LstWithdrawJr Then
      AddVar_InsAcc = Addvar_Special(pSASD)
      GoTo BEFORE_EXIT
   ElseIf mNormalJournal = A2_LstSendJR Or mNormalJournal = A2_LstDefaultJR Or (mNormalJournal = A2_LstReceiptJR) Or mNormalJournal = A2_LstWithdrawJr Or mNormalJournal = A2_LstReceiptRvJR Then
      AddVar_InsAcc = Addvar_SendJR(pSASD)
      GoTo BEFORE_EXIT
   ElseIf mNormalJournal = A1_LstAdjustBankBalanceJR Then
      AddVar_InsAcc = Addvar_AdjustBankBalanceJR(pSASD)
      GoTo BEFORE_EXIT
   End If
   
   For i = 1 To mCount
      detailCount = GetDetailCount(i)
      If Not SASDAddVar_Array(gSaSc, pSASD, "JOURNAL_DESCRIPTION", mDataHeader(i).journalDesc, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "JOURNAL_ID", mDataHeader(i).journalId, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "JOURNAL_DATE", mDataHeader(i).journalDate, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "EF_TYPE", mDataHeader(i).efType, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "JOURNAL_RECORD_COUNT", detailCount, i - 1) Then GoTo BEFORE_EXIT
      For j = 1 To detailCount
         
         If Not SASDAddVar_Array(gSaSc, pSASD, "ACC_ID[" & i - 1 & "]", mDataHeader(i).Item(j).accId, j - 1) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "DR_AMT[" & i - 1 & "]", Unformat_Money(mDataHeader(i).Item(j).drAmt), j - 1) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "CR_AMT[" & i - 1 & "]", Unformat_Money(mDataHeader(i).Item(j).crAmt), j - 1) Then GoTo BEFORE_EXIT
      Next j
      
   Next i
   If Not SASDAddVar(gSaSc, pSASD, "JOURNAL_ROW_COUNT", mCount) Then GoTo BEFORE_EXIT
AddVar_InsAcc = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar_InsAcc")
   err.Raise gErrhandler.LastErrNo, "AddVar_InsAcc", gErrhandler.LastErrMsg
End Function

Private Function AddVar_2(ByRef pSASD As Long) As Boolean
On Error GoTo ErrHandle

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REF_DOC_ID", mDataHeader(1).journalId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_TYPE", mDataHeader(1).efType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", mDataHeader(1).journalDesc) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE", mDataHeader(1).journalDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mDataHeader(1).budgetYear) Then GoTo BEFORE_EXIT
      
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar_2")
   err.Raise gErrhandler.LastErrNo, "AddVar_2", gErrhandler.LastErrMsg
End Function

Private Function AddVar(ByRef pSASD As Long) As Boolean
On Error GoTo ErrHandle
   Dim i As Long
   Dim j As Long
   Dim detailCount As Long
   
      
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   For i = 1 To mCount
      detailCount = GetDetailCount(i)
      
      If Not SASDAddVar_Array(gSaSc, pSASD, "BUDGET_YEAR", mDataHeader(i).budgetYear, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "ORG_ID", mDataHeader(i).OrgId, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "JOURNAL_DATE", mDataHeader(i).journalDate, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "JOURNAL_DESC", mDataHeader(i).journalDesc, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "RECORD_COUNT_P", detailCount, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "EF_TYPE", mDataHeader(i).efType, i - 1) Then GoTo BEFORE_EXIT

      For j = 1 To detailCount
         
         If Not SASDAddVar_Array(gSaSc, pSASD, "ACC_ID[" & i - 1 & "]", mDataHeader(i).Item(j).accId, j - 1) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "MAP_ACC_CODE[" & i - 1 & "]", mDataHeader(i).Item(j).mapAccCode, j - 1) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "REVENUE_TYPE_ID[" & i - 1 & "]", mDataHeader(i).Item(j).revenueTypeId, j - 1) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "EXP_D_ID[" & i - 1 & "]", mDataHeader(i).Item(j).expDId, j - 1) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "JR_FLAG[" & i - 1 & "]", mDataHeader(i).Item(j).jrFlag, j - 1) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "JR_AMT[" & i - 1 & "]", mDataHeader(i).Item(j).jrAmt, j - 1) Then GoTo BEFORE_EXIT
      Next j
      
   Next i
   If Not SASDAddVar(gSaSc, pSASD, "RECORD_COUNT_N", mCount) Then GoTo BEFORE_EXIT
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar")
   err.Raise gErrhandler.LastErrNo, "AddVar", gErrhandler.LastErrMsg
End Function

Public Function ShowLookUpAccJR() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim i As Long
Dim j As Long
Dim count  As Long
Dim sJournamDesc() As String
Dim sJournalDate() As String
Dim sJournalGroup() As String
Dim sJrBudgetYear() As String
Dim sEfType() As String
Dim outArray As CgrdArray

ShowLookUpAccJR = False

   Dim frm As frmACCL001
   Set frm = New frmACCL001
   Set outArray = New CgrdArray
   
   If mNormalJournal = Normal Then
      Call AddVar(pSASD)
   ElseIf mNormalJournal = A2_LstDefaultJR Then
      pSASD = mPSASDA2_LstReceiptJR
   ElseIf mNormalJournal = A2_LstReceiptJR Then
      pSASD = mPSASDA2_LstReceiptJR
   ElseIf mNormalJournal = A2_LstReceiptRvJR Then
      pSASD = mPSASDA2_LstReceiptJR
   ElseIf mNormalJournal = A2_LstSendJR Then
      pSASD = mPSASDA2_LstReceiptJR
   ElseIf mNormalJournal = A1_LstAdjustBankBalanceJR Then
      pSASD = mPSASDA1_LstAdjustBankBalanceJR
   ElseIf mNormalJournal = A2_LstCBRefundJR Then
      pSASD = mPSASDA2_LstCBRefundJR
   ElseIf mNormalJournal = A2_LstEMPRefundJR Then
      pSASD = mPSASDA2_LstCBRefundJR
   ElseIf mNormalJournal = A2_LstWithdrawJr Then
      pSASD = mPSASDA2_LstWithdrawJr
   End If
   
   frm.SASD = pSASD
   frm.JournalNormal = mNormalJournal
   Load frm
   If Not frm.LoadComplete Then GoTo BEFORE_EXIT
   
    frm.Show vbModal
   
   mIsCanceled = frm.Cancel
   If frm.Cancel Then GoTo BEFORE_EXIT
   sEfType = frm.gEF_TYPE
   sJournamDesc = frm.gJOURNAL_DESC
   sJournalDate = frm.gJOURNAL_DATE
   sJournalGroup = frm.gJOURNAL_GROUP
   sJrBudgetYear = frm.gJR_BUDGET_YEAR
   Set outArray = frm.gMARRAY
   
'   If mNormalJournal = A2_LstSendJR Then
'   If mNormalJournal = A2_LstDefaultJR Then
'      ShowLookUpAccJR = GetValue_SendJR(outArray, sJournamDesc, sEfType)
'      GoTo BEFORE_EXIT
'   End If
   
'   If mNormalJournal = A2_LstSendJR Then
'      ShowLookUpAccJR = GetValue_SendTreasuryJR(outArray, sJournamDesc, sEfType, sJournalDate, sJrBudgetYear)
'      GoTo BEFORE_EXIT
   If mNormalJournal = A2_LstSendJR Or mNormalJournal = A2_LstDefaultJR Or mNormalJournal = A2_LstReceiptJR Or mNormalJournal = A2_LstWithdrawJr Or mNormalJournal = A2_LstReceiptRvJR Then
      ShowLookUpAccJR = GetValue_SendJR(outArray, sJournamDesc, sEfType, sJournalDate, sJrBudgetYear)
      GoTo BEFORE_EXIT
   ElseIf mNormalJournal = A1_LstAdjustBankBalanceJR Then
      ShowLookUpAccJR = GetValue_AdjustBankBalanceJR(outArray, sJournamDesc, sEfType, sJournalDate, sJournalGroup)
      GoTo BEFORE_EXIT
   End If
   
   count = 1
   For i = 1 To mCount
      mDataHeader(i).journalDesc = sJournamDesc(i)
      
      If mNormalJournal <> Normal Then mDataHeader(i).efType = sEfType(i)
      If mNormalJournal = A2_LstReceiptJR Or mNormalJournal = A2_LstReceiptRvJR Or mNormalJournal = A2_LstSendJR Or mNormalJournal = A2_LstDefaultJR Then
         mDataHeader(i).journalDesc = sJournamDesc(i)
      End If
      If mNormalJournal = A2_LstSendJR Or mNormalJournal = A2_LstReceiptRvJR Then
         mDataHeader(i).journalDate = sJournalDate(i)
      End If
      ReDim mDataHeader(i).Item(1) As JNDetail
      For j = 1 To outArray.ItemCount
         If outArray(count, COL.JOURNAL_DESCRIPTION) = outArray(count, COL.JOURNAL_DETAIL) Then
            count = count + 1
            Exit For
         End If
         If outArray(count, COL.ACC_ID) = "" Then
            
            GoTo NEXT_LOOP
         End If
         
         ReDim Preserve mDataHeader(i).Item(j) As JNDetail
         If Not mNormalJournal Then ReDim Preserve mDataHeader(mCount).Item(j) As JNDetail
     
         mDataHeader(i).Item(j).accId = outArray(count, COL.ACC_ID)
         mDataHeader(i).Item(j).drAmt = Unformat_Money(outArray(count, COL.DR_AMT))
         mDataHeader(i).Item(j).crAmt = Unformat_Money(outArray(count, COL.CR_AMT))
         
NEXT_LOOP:
         count = count + 1
      Next j
   Next i
   
ShowLookUpAccJR = True
BEFORE_EXIT:
   Unload frm
   Exit Function
ErrHandle:
   
   Call gErrhandler.LogError(MODULE_NAME, "ShowLookUpAccJR")
   err.Raise gErrhandler.LastErrNo, "ShowLookUpAccJR", gErrhandler.LastErrMsg
End Function

Private Function GetValue_SendTreasuryJR(outArray As CgrdArray, sJournamDesc() As String, sEfType() As String, sJournalDate() As String, sJrBudgetYear() As String) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim countHeader  As Long
Dim countDetail  As Long
   
   countHeader = 1
   countDetail = 1
   mDataHeader(countHeader).efType = sEfType(countHeader)
   mDataHeader(countHeader).journalDesc = sJournamDesc(countHeader)
   mDataHeader(countHeader).journalDate = DateDMY2YMD(sJournalDate(countHeader))
   mDataHeader(countHeader).budgetYear = sJrBudgetYear(countHeader)
   
   For i = 1 To outArray.ItemCount
      If outArray(i, COL.ACC_ID) = "" Then
         GoTo NEXT_LOOP
      End If
      
      ReDim Preserve mDataHeader(countHeader).Item(countDetail) As JNDetail
      
      mDataHeader(countHeader).Item(countDetail).accId = outArray(i, COL.ACC_ID)
      mDataHeader(countHeader).Item(countDetail).drAmt = Unformat_Money(outArray(i, COL.DR_AMT))
      mDataHeader(countHeader).Item(countDetail).crAmt = Unformat_Money(outArray(i, COL.CR_AMT))
       
       
NEXT_LOOP:
       
      If outArray(i, COL.JOURNAL_DESCRIPTION) = outArray(i, COL.JOURNAL_DETAIL) And i <> outArray.ItemCount Then
           countHeader = countHeader + 1
           countDetail = 1
           ReDim Preserve mDataHeader(countHeader) As JNHeader
           
           mDataHeader(countHeader).efType = sEfType(countHeader)
           mDataHeader(countHeader).journalDesc = sJournamDesc(countHeader)
           mDataHeader(countHeader).journalDate = DateDMY2YMD(sJournalDate(countHeader)) 'mDataHeader(countHeader - 1).journalDate
           mDataHeader(countHeader).budgetYear = sJrBudgetYear(countHeader)
           mDataHeader(countHeader).OrgId = mDataHeader(countHeader - 1).OrgId
         
      Else
        countDetail = countDetail + 1
      End If
         
      
   Next i
   GetValue_SendTreasuryJR = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetValue_SendTreasuryJR")
   err.Raise gErrhandler.LastErrNo, "GetValue_SendTreasuryJR", gErrhandler.LastErrMsg
End Function

Private Function GetValue_SendJR(outArray As CgrdArray, sJournamDesc() As String, sEfType() As String, sJournalDate() As String, sJrBudgetYear() As String) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim countHeader  As Long
Dim countDetail  As Long
Dim hasJrBgYear As String
   
   hasJrBgYear = "N"
   countHeader = 1
   countDetail = 1
   mDataHeader(countHeader).efType = sEfType(countHeader)
   mDataHeader(countHeader).journalDesc = sJournamDesc(countHeader)
   mDataHeader(countHeader).journalDate = DateDMY2YMD(sJournalDate(countHeader))
   
   If mNormalJournal = A2_LstSendJR Then
        mDataHeader(countHeader).budgetYear = sJrBudgetYear(countHeader)
   End If
   
   For i = 1 To outArray.ItemCount
      If outArray(i, COL.ACC_ID) = "" Then
         GoTo NEXT_LOOP
      End If
      
      ReDim Preserve mDataHeader(countHeader).Item(countDetail) As JNDetail
      
      mDataHeader(countHeader).Item(countDetail).accId = outArray(i, COL.ACC_ID)
      mDataHeader(countHeader).Item(countDetail).drAmt = Unformat_Money(outArray(i, COL.DR_AMT))
      mDataHeader(countHeader).Item(countDetail).crAmt = Unformat_Money(outArray(i, COL.CR_AMT))
       
       
NEXT_LOOP:
       
      If outArray(i, COL.JOURNAL_DESCRIPTION) = outArray(i, COL.JOURNAL_DETAIL) And i <> outArray.ItemCount Then
           countHeader = countHeader + 1
           countDetail = 1
           ReDim Preserve mDataHeader(countHeader) As JNHeader
           
           mDataHeader(countHeader).efType = sEfType(countHeader)
           mDataHeader(countHeader).journalDesc = sJournamDesc(countHeader)
           mDataHeader(countHeader).journalDate = DateDMY2YMD(sJournalDate(countHeader)) 'mDataHeader(countHeader - 1).journalDate
           If mNormalJournal = A2_LstSendJR Then
               mDataHeader(countHeader).budgetYear = sJrBudgetYear(countHeader)
           Else
                mDataHeader(countHeader).budgetYear = mDataHeader(countHeader - 1).budgetYear
           End If
           
           mDataHeader(countHeader).OrgId = mDataHeader(countHeader - 1).OrgId
         
      Else
        countDetail = countDetail + 1
      End If
         
      
   Next i
   GetValue_SendJR = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetValue_SendJR")
   err.Raise gErrhandler.LastErrNo, "GetValue_SendJR", gErrhandler.LastErrMsg
End Function

Private Function GetValue_AdjustBankBalanceJR(outArray As CgrdArray, sJournamDesc() As String, sEfType() As String, sJournalDate() As String, sJournalGroup() As String) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim countHeader  As Long
Dim countDetail  As Long
   
   countHeader = 1
   countDetail = 1
   mDataHeader(countHeader).efType = sEfType(countHeader)
   mDataHeader(countHeader).journalDesc = sJournamDesc(countHeader)
   mDataHeader(countHeader).journalDate = DateDMY2YMD(sJournalDate(countHeader))
   mDataHeader(countHeader).journalGroup = sJournalGroup(countHeader)
      
   For i = 1 To outArray.ItemCount
      If outArray(i, COL.ACC_ID) = "" Then
         GoTo NEXT_LOOP
      End If
      
      ReDim Preserve mDataHeader(countHeader).Item(countDetail) As JNDetail
      
      mDataHeader(countHeader).Item(countDetail).accId = outArray(i, COL.ACC_ID)
      mDataHeader(countHeader).Item(countDetail).drAmt = Unformat_Money(outArray(i, COL.DR_AMT))
      mDataHeader(countHeader).Item(countDetail).crAmt = Unformat_Money(outArray(i, COL.CR_AMT))
       
       
NEXT_LOOP:
       
      If outArray(i, COL.JOURNAL_DESCRIPTION) = outArray(i, COL.JOURNAL_DETAIL) And i <> outArray.ItemCount Then
           countHeader = countHeader + 1
           countDetail = 1
           ReDim Preserve mDataHeader(countHeader) As JNHeader
           
           mDataHeader(countHeader).efType = sEfType(countHeader)
           mDataHeader(countHeader).journalDesc = sJournamDesc(countHeader)
           mDataHeader(countHeader).journalDate = DateDMY2YMD(sJournalDate(countHeader)) 'mDataHeader(countHeader - 1).journalDate
           mDataHeader(countHeader).journalGroup = sJournalGroup(countHeader)
           mDataHeader(countHeader).budgetYear = mDataHeader(countHeader - 1).budgetYear
           mDataHeader(countHeader).OrgId = mDataHeader(countHeader - 1).OrgId
         
      Else
        countDetail = countDetail + 1
      End If
               
   Next i
   
   GetValue_AdjustBankBalanceJR = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetValue_AdjustBankBalanceJR")
   err.Raise gErrhandler.LastErrNo, "GetValue_AdjustBankBalanceJR", gErrhandler.LastErrMsg
End Function

Public Function AddVar_A2_LstCBRefundJR(pSASD) As Boolean
On Error GoTo ErrHandle

   mPSASDA2_LstCBRefundJR = pSASD
   AddVar_A2_LstCBRefundJR = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar_A2_LstCBRefundJR")
   err.Raise gErrhandler.LastErrNo, "AddVar_A2_LstCBRefundJR", gErrhandler.LastErrMsg
End Function

Public Function AddVar_A2_LstReceiptJR(pSASD) As Boolean
On Error GoTo ErrHandle
   mPSASDA2_LstReceiptJR = pSASD
   AddVar_A2_LstReceiptJR = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar_A2_LstReceiptJR")
   err.Raise gErrhandler.LastErrNo, "AddVar_A2_LstReceiptJR", gErrhandler.LastErrMsg
End Function

Public Function AddVar_A2_LstWithdrawJr(pSASD) As Boolean
On Error GoTo ErrHandle
   mPSASDA2_LstWithdrawJr = pSASD
   AddVar_A2_LstWithdrawJr = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar_A2_LstWithdrawJr")
   err.Raise gErrhandler.LastErrNo, "AddVar_A2_LstWithdrawJr", gErrhandler.LastErrMsg
End Function

Public Function AddVar_A1_LstAdjustBankBalanceJR(pSASD) As Boolean
On Error GoTo ErrHandle
   mPSASDA1_LstAdjustBankBalanceJR = pSASD
   AddVar_A1_LstAdjustBankBalanceJR = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar_A1_LstAdjustBankBalanceJR")
   err.Raise gErrhandler.LastErrNo, "AddVar_A1_LstAdjustBankBalanceJR", gErrhandler.LastErrMsg
End Function

Public Sub AddHeader(sBudgetYear As String, sOrgID As String, sJournalDate As String, sJournalDesc As String, sEfType As String, Optional sJournalId As String = "", Optional sJournalGroup As String = "")
On Error GoTo ErrHandle
   
   mCount = mCount + 1
   mDetailCount = 0
   ReDim Preserve mDataHeader(mCount) As JNHeader
   mDataHeader(mCount).budgetYear = sBudgetYear
   mDataHeader(mCount).OrgId = sOrgID
   mDataHeader(mCount).journalDate = sJournalDate
   mDataHeader(mCount).journalDesc = sJournalDesc
   mDataHeader(mCount).journalId = sJournalId
   mDataHeader(mCount).efType = sEfType
   mDataHeader(mCount).journalGroup = sJournalGroup
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddHeader")
   err.Raise gErrhandler.LastErrNo, "AddHeader", gErrhandler.LastErrMsg
End Sub

Public Function GetJournalDesc(Index As Long) As String
On Error GoTo ErrHandle

   GetJournalDesc = mDataHeader(Index).journalDesc

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetJournalDesc")
   err.Raise gErrhandler.LastErrNo, "GetJournalDesc", gErrhandler.LastErrMsg
End Function

Private Sub Class_Terminate()
On Error GoTo ErrHandle
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
   err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
End Sub
