VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSRA07"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Const SCREEN_ID As String = "EMSRA07"
Private Const MODULE_NAME As String = "clsRptEMSRA07"

Private Const CONST_CONDITION_FORMAT As String = "<7|<93;"
Private Const CONST_HEADER_FORMAT As String = "^10|^25|^10|^12|^12|^19|^11;"
Private Const CONST_DETAIL_FORMAT As String = "^10|<25|^10|<12|<12|<19|^11;"

Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mReportName As String

Private mCol() As Long
Private curY As Long
Private mCondition As String
Private mCArray As CgrdArray

Private Const CONST_ADJ_Y As Double = 100

Private Const CONST_STATAUS_O As String = "สร้าง"
Private Const CONST_STATAUS_A As String = "อนุมัติ"
Private Const CONST_STATAUS_P As String = "จัดซื้อ"
Private Const CONST_STATAUS_C As String = "ปิด"
Private Const CONST_STATAUS_X As String = "ยกเลิก"

Private Const CON_FLAG_PARTIAL_REC_Y As String = "จ่ายบางส่วน"
Private Const CON_FLAG_PARTIAL_REC_N As String = "ไม่ได้จ่ายบางส่วน"

Private mOrgCodeFr As String
Private mOrgCodeTo As String
Private mRecDateFR As String
Private mRecDateTO As String
Private mStatus As String

Private mFlagNewOrg As Boolean
Private mCurrentRec As Long
Private mFlagLastPage As Boolean

Private Enum TCOL
   C_ORG_ID = 0
   C_ORG_CODE
   C_ORG_SUBCODE
   C_ORG_NAME
   C_F102_NO
   C_F102_DATE
   C_SECTION_FROM
   C_SECTION_TO
   C_SECTION_NAME
   C_STATUS
   C_FLAG_PARTIAL_REC
   C_PURCHASE_DESC

   C_COUNT
End Enum

Public Property Let P_CONDITION(pValue As String)
   mCondition = pValue
End Property

Public Property Let P_ORG_CODE_FR(pValue As String)
   mOrgCodeFr = pValue
End Property

Public Property Let P_ORG_CODE_TO(pValue As String)
   mOrgCodeTo = pValue
End Property

Public Property Let P_REC_DATE_FR(pValue As String)
   mRecDateFR = pValue
End Property

Public Property Let P_REC_DATE_TO(pValue As String)
   mRecDateTO = pValue
End Property

Public Property Let P_STATUS(pValue As String)
   mStatus = pValue
End Property

Public Property Set SetVsp(RHS As SVSP)
   Set mVSP = RHS
End Property

Public Property Get GetVSP() As SVSP
   Set GetVSP = mVSP
End Property

Private Sub Class_Initialize()
On Error GoTo ErrHandle

   Set mCArray = New CgrdArray
   Call mCArray.init(TCOL.C_COUNT)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle

   Set mCArray = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
   Err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
End Sub

Private Function GetData(Optional lngErrCode As Long) As Boolean
On Error GoTo ErrHandle
Dim lngSin As Long
Dim lngSout As Long
Dim sServiceName As String

Dim pData() As String
Dim i As Long
Dim RowCount As Long
Dim cls As clsPipeData

GetData = False

   sServiceName = "E10_RepEMSRA07"

   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "ORG_CODE_FR", mOrgCodeFr) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_CODE_TO", mOrgCodeTo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "REC_DATE_FR", mRecDateFR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "REC_DATE_TO", mRecDateTO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "STATUS", mStatus) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngErrCode) Then GoTo BEFORE_EXIT
   
   RowCount = val(SASDGetValue(gSaSc, lngSout, ROW_COUNT))
   
   Set cls = New clsPipeData
   ReDim pData(TCOL.C_COUNT) As String

   With cls
   
      Call .init(gSaSc, ColumnPipe, RowCount, TCOL.C_COUNT, lngSout)
      
      Call .SetValue(TCOL.C_ORG_ID, "ORG_ID")
      Call .SetValue(TCOL.C_ORG_CODE, "ORG_CODE")
      Call .SetValue(TCOL.C_ORG_SUBCODE, "ORG_SUBCODE")
      Call .SetValue(TCOL.C_ORG_NAME, "ORG_NAME")
      Call .SetValue(TCOL.C_F102_NO, "F102_NO")
      Call .SetValue(TCOL.C_F102_DATE, "F102_DATE")
      Call .SetValue(TCOL.C_SECTION_FROM, "SECTION_FROM")
      Call .SetValue(TCOL.C_SECTION_TO, "SECTION_TO")
      Call .SetValue(TCOL.C_SECTION_NAME, "SECTION_NAME")
      Call .SetValue(TCOL.C_STATUS, "STATUS")
      Call .SetValue(TCOL.C_FLAG_PARTIAL_REC, "FLAG_PARTIAL_REC")
      Call .SetValue(TCOL.C_PURCHASE_DESC, "PURCHASE_DESC")
      
      For i = 0 To RowCount - 1
         pData(TCOL.C_ORG_ID) = .GetValue(TCOL.C_ORG_ID)
         pData(TCOL.C_ORG_CODE) = .GetValue(TCOL.C_ORG_CODE)
         pData(TCOL.C_ORG_SUBCODE) = .GetValue(TCOL.C_ORG_SUBCODE)
         pData(TCOL.C_ORG_NAME) = .GetValue(TCOL.C_ORG_NAME)
         pData(TCOL.C_F102_NO) = .GetValue(TCOL.C_F102_NO)
         pData(TCOL.C_F102_DATE) = .GetValue(TCOL.C_F102_DATE)
         pData(TCOL.C_SECTION_FROM) = .GetValue(TCOL.C_SECTION_FROM)
         pData(TCOL.C_SECTION_TO) = .GetValue(TCOL.C_SECTION_TO)
         pData(TCOL.C_SECTION_NAME) = .GetValue(TCOL.C_SECTION_NAME)
         pData(TCOL.C_STATUS) = .GetValue(TCOL.C_STATUS)
         pData(TCOL.C_FLAG_PARTIAL_REC) = .GetValue(TCOL.C_FLAG_PARTIAL_REC)
         pData(TCOL.C_PURCHASE_DESC) = .GetValue(TCOL.C_PURCHASE_DESC)

         mCArray.Add pData
      Next i
   End With

   GetData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Sub mVSP_EndPage()
On Error GoTo ErrHandle
Dim sPrint As String
Dim sFormat As String

   With mVSP
      
      If .SaveFile Then
         If Not mFlagLastPage Then
            If Not .CancelPrintFile Then .CancelPrintFile = True
         End If
      End If
      
      Call PrintFooterGlobal(mVSP, SCREEN_ID)
      
      If .SaveFile Then
         If .CancelPrintFile Then .CancelPrintFile = False
      End If
      
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle

   If mVSP.CurrentPage > 1 Then  ' Check ให้ print ลง file เฉพาะหน้าแรก
      If mVSP.SaveFile Then
         If Not mVSP.CancelPrintFile Then mVSP.CancelPrintFile = True
      End If
   End If

   Call PrintHeaderGlobal(mVSP, "รายงานสรุปใบเบิกตามช่วงเวลาที่กำหนด", "", "")
   Call PrintCondition
   Call PrintHeaderTable
   
   If mVSP.CurrentPage > 1 Then  ' Check ให้ print ลง file เฉพาะหน้าแรก
      If mVSP.SaveFile Then
         If mVSP.CancelPrintFile Then mVSP.CancelPrintFile = False
      End If
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_newpage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_newpage", gErrhandler.LastErrMsg
End Sub

Private Sub PrintCondition()
On Error GoTo ErrHandle
Dim fb As Boolean
Dim fz As Long
Dim tb As Long
Dim pw As Long
Dim strPrint As String
Dim strFormat As String

   With mVSP

      fb = .FontBold
      fz = .FontSize
      tb = .TableBorder
      
      .TableBorder = tbNone
      .FontSize = 12
      .FontBold = False
      
      Call .AddTable("100|;", "", "เงื่อนไข : " & mCondition & "|;", mCol())
      
      .FontBold = fb
      .FontSize = fz
      .TableBorder = tb
   
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintCondition")
   Err.Raise gErrhandler.LastErrNo, "PrintCondition", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeaderTable()
On Error GoTo ErrHandle
Dim fb As Boolean
Dim fz As Long
Dim tb As Long
Dim pw As Long
Dim strPrint As String

Dim strOrgCodeName As String

   With mVSP

      fb = .FontBold
      fz = .FontSize
      tb = .TableBorder
      
      .TableBorder = tbAll
      .FontSize = 12
      .FontBold = False
      
      If .CurrentPage = 1 Then mFlagNewOrg = True
   
      If mFlagNewOrg Then
         strOrgCodeName = "ศูนย์เครื่องจักรกล " & mCArray(mCurrentRec + 1, TCOL.C_ORG_CODE) _
                                          & "-" & mCArray(mCurrentRec + 1, TCOL.C_ORG_SUBCODE) _
                                        & " : " & mCArray(mCurrentRec + 1, TCOL.C_ORG_NAME)

         mFlagNewOrg = False
      
         tb = .TableBorder
         .TableBorder = tbNone
         
         Call .AddTable("<100|;", "", strOrgCodeName & "|", mCol())
         
         .TableBorder = tb
      
      End If

      strPrint = "ลำดับ|เลขที่ใบเบิก|วันที่จัดทำ|จาก|ถึง|หน่วยงาน|สถานะ"
      
      Call .AddTable(CONST_HEADER_FORMAT, "", strPrint, mCol())

      .FontBold = fb
      .FontSize = fz
      .TableBorder = tb
   
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeadTable")
   Err.Raise gErrhandler.LastErrNo, "PrintHeadTable", gErrhandler.LastErrMsg
End Sub

Public Function ShowData(Optional ByRef pErrCode As Long) As Boolean
On Error GoTo ErrHandle
Dim RecordCount As Long

Dim strPrint As String
Dim strFormat As String

Dim mStatus As String

Dim NowOrgID As String
Dim OldOrgID As String

Dim tb As TableBorderSettings

Dim i As Long

   With mVSP

      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      .MarginBottom = G_MARGINBOTTOM
      .MarginTop = G_MARGINTOP
      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL
      .TableBorder = tbAll
   
      Call GetData(pErrCode)
   
      RecordCount = mCArray.ItemCount
      
      .StartDoc
         
         mFlagLastPage = False
         
         For i = 0 To RecordCount - 1
            NowOrgID = mCArray(i + 1, TCOL.C_ORG_ID)
            
            If OldOrgID <> NowOrgID Then
               OldOrgID = NowOrgID
               mCurrentRec = i
               mFlagNewOrg = True
               
               If i <> 0 Then .NewPage
               
            End If
            
            Select Case mCArray(i + 1, TCOL.C_STATUS)
               Case "O"
                  mStatus = CONST_STATAUS_O
               Case "A"
                  mStatus = CONST_STATAUS_A
               Case "P"
                  mStatus = CONST_STATAUS_P
               Case "C"
                  mStatus = CONST_STATAUS_C
               Case "X"
                  mStatus = CONST_STATAUS_X
            End Select
            
            strPrint = i + 1 & _
                       "|" & mCArray(i + 1, TCOL.C_F102_NO) & _
                       "|" & ThaiDate(mCArray(i + 1, TCOL.C_F102_DATE)) & _
                       "|" & mCArray(i + 1, TCOL.C_SECTION_FROM) & _
                       "|" & mCArray(i + 1, TCOL.C_SECTION_TO) & _
                       "|" & mCArray(i + 1, TCOL.C_SECTION_NAME) & _
                       "|" & mStatus
            
            Call .AddTable_MAdj(CONST_DETAIL_FORMAT, strPrint, mCol(), "|||0.90|0.90|0.90|")
            
         Next i
         
         mFlagLastPage = True
         
      .EndDoc
   
   End With
   
   Call PrintOverlayPageNo(mVSP, , 820) 'Only for EMSRA07
   
   ShowData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowReport")
   Err.Raise gErrhandler.LastErrNo, "ShowReport", gErrhandler.LastErrMsg
End Function
