VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSRA06"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Const SCREEN_ID As String = "EMSRA06"
Private Const MODULE_NAME As String = "clsRptEMSRA06"

Private Const CONST_CONDITION_FORMAT As String = "<7|<78|>15;"

Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mReportName As String

Private mCol() As Long
Private curY As Long
Private mCondition As String
Private mCArray As CgrdArray

Private Const CONST_ADJ_Y As Double = 100

Private mBudgetYear As String
Private mBudgetMonth As String
Private mFlagRequest As String
Private mOrgCodeFr As String
Private mOrgCodeTo As String

Private mFlagLastPage As Boolean

Private Enum TCOL
   C_ORG_ID = 0
   C_ORG_CODE
   C_ORG_SUBCODE
   C_ORG_NAME
   C_COUNT_102
   C_COUNT_101
   C_COUNT_128
   C_COUNT_128_1

   C_COUNT
End Enum

Private Enum TOTAL_DOC
   C_F102 = 0
   C_F101
   C_F128
   C_F128_1
   C_OP_F101
   C_OP_F128
   C_OP_F128_1
   
   C_TOTAL
   
   C_COUNT
End Enum

Public Property Let P_CONDITION(pValue As String)
   mCondition = pValue
End Property

Public Property Let P_BUDGET_YEAR(pValue As String)
   mBudgetYear = pValue
End Property

Public Property Let P_BUDGET_MONTH(pValue As String)
   mBudgetMonth = pValue
End Property

Public Property Let P_FLAG_REQUEST(pValue As String)
   mFlagRequest = pValue
End Property

Public Property Let P_ORG_CODE_FR(pValue As String)
   mOrgCodeFr = pValue
End Property

Public Property Let P_ORG_CODE_TO(pValue As String)
   mOrgCodeTo = pValue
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

   sServiceName = "E10_RepEMSRA06"

   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_MONTH", mBudgetMonth) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "FLAG_REQUEST", mFlagRequest) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_CODE_FR", mOrgCodeFr) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_CODE_TO", mOrgCodeTo) Then GoTo BEFORE_EXIT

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
      
      Call .SetValue(TCOL.C_COUNT_102, "COUNT_F102")
      Call .SetValue(TCOL.C_COUNT_101, "COUNT_F101")
      Call .SetValue(TCOL.C_COUNT_128, "COUNT_F128")
      Call .SetValue(TCOL.C_COUNT_128_1, "COUNT_F128_1")
      
      For i = 0 To RowCount - 1
           
         pData(TCOL.C_ORG_ID) = .GetValue(TCOL.C_ORG_ID)
         pData(TCOL.C_ORG_CODE) = .GetValue(TCOL.C_ORG_CODE)
         pData(TCOL.C_ORG_SUBCODE) = .GetValue(TCOL.C_ORG_SUBCODE)
         pData(TCOL.C_ORG_NAME) = .GetValue(TCOL.C_ORG_NAME)
         
         pData(TCOL.C_COUNT_102) = .GetValue(TCOL.C_COUNT_102)
         pData(TCOL.C_COUNT_101) = .GetValue(TCOL.C_COUNT_101)
         pData(TCOL.C_COUNT_128) = .GetValue(TCOL.C_COUNT_128)
         pData(TCOL.C_COUNT_128_1) = .GetValue(TCOL.C_COUNT_128_1)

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
Dim iMonthIndex As Integer
Dim sMonthName As String
Dim HeaderRptLine2 As String

   If mVSP.CurrentPage > 1 Then  ' Check ให้ print ลง file เฉพาะหน้าแรก
      If mVSP.SaveFile Then
         If Not mVSP.CancelPrintFile Then mVSP.CancelPrintFile = True
      End If
   End If
   If mBudgetMonth = "" Then
      HeaderRptLine2 = ""
   Else
      HeaderRptLine2 = "ประจำเดือน" & " " & LongMonthTH(val(mBudgetMonth)) & " " & mBudgetYear
   End If
   
   Call PrintHeaderGlobal(mVSP, "รายงานสรุปการจัดซื้อ / จัดจ้าง", HeaderRptLine2, "")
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
      
      .StartTable
         
         Call .AddTable(CONST_CONDITION_FORMAT, "", "เงื่อนไข : |" & mCondition & "|หน่วยนับ : ใบ", mCol())

      .EndTable
      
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
Dim strFormat As String
   With mVSP

      fb = .FontBold
      fz = .FontSize
      tb = .TableBorder
      
      .TableBorder = tbAll
      .FontSize = 12
      .FontBold = False
   
      .StartTable

         strFormat = "^11|^8|^12|^13|^9|^12|^12|^12|^12;"
         
         strPrint = "รหัสศูนย์ เครื่องจักรกล|จำนวน" & vbCrLf & "ใบเบิก|ดำเนินการจัดซื้อ" & vbCrLf & "(พ. 1-01)" & _
                    "|ออกใบสั่งซื้อ" & vbCrLf & "(พ. 1-28)|ส่งของ / ตรวจรับ|อยู่ระหว่างดำเนินการ|||"
   
         Call .AddTable(strFormat, "", strPrint, mCol(), , , , , False)
         
         strFormat = "^11|^8|^12|^13|^9|^12|^12|^12|^12;"
         strPrint = "|||||รอดำเนินการ" & vbCrLf & "จัดซื้อ|รอออกใบสั่งซื้อ|รอส่งของ / " & vbCrLf & "ตรวจรับ|รวม" 'AUN Modified At 2012-03-29 เพิ่มคำว่า รอ
         Call .AddTable(strFormat, "", strPrint, mCol())
         
         Call .TableCell(2, tcRowSpan, 1, 1, 2, 1)
         Call .TableCell(2, tcRowSpan, 1, 2, 2, 2)
         Call .TableCell(2, tcRowSpan, 1, 3, 2, 3)
         Call .TableCell(2, tcRowSpan, 1, 4, 2, 4)
         Call .TableCell(2, tcRowSpan, 1, 5, 2, 5)

         Call .TableCell(4, tcColSpan, 1, 6, 1, 9)
         
      .EndTable
      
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

Dim lngTotal() As Long

Dim lngTotal102 As Long, lngTotal101 As Long, lngTotal128 As Long, lngTotal1281 As Long
Dim lngOpTotal101 As Long, lngOpTotalF128 As Long, lngOpTotalF1281 As Long
Dim lngTotalOp As Long

Dim i As Long, j As Long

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
         
         ReDim lngTotal(TOTAL_DOC.C_COUNT) As Long
         For i = 0 To RecordCount - 1
            strFormat = "^11|^8|^12|^13|^9|^12|^12|^12|^12;"
         
            lngTotal102 = val(mCArray(i + 1, TCOL.C_COUNT_102))
            lngTotal101 = val(mCArray(i + 1, TCOL.C_COUNT_101))
            lngTotal128 = val(mCArray(i + 1, TCOL.C_COUNT_128))
            lngTotal1281 = val(mCArray(i + 1, TCOL.C_COUNT_128_1))
            
            lngOpTotal101 = lngTotal102 - lngTotal101
            lngOpTotalF128 = lngTotal101 - lngTotal128
            lngOpTotalF1281 = lngTotal128 - lngTotal1281
            
            lngTotalOp = lngOpTotal101 + lngOpTotalF128 + lngOpTotalF1281
            
            lngTotal(TOTAL_DOC.C_F102) = lngTotal(TOTAL_DOC.C_F102) + lngTotal102
            lngTotal(TOTAL_DOC.C_F101) = lngTotal(TOTAL_DOC.C_F101) + lngTotal101
            lngTotal(TOTAL_DOC.C_F128) = lngTotal(TOTAL_DOC.C_F128) + lngTotal128
            lngTotal(TOTAL_DOC.C_F128_1) = lngTotal(TOTAL_DOC.C_F128_1) + lngTotal1281
            
            lngTotal(TOTAL_DOC.C_OP_F101) = lngTotal(TOTAL_DOC.C_OP_F101) + lngOpTotal101
            lngTotal(TOTAL_DOC.C_OP_F128) = lngTotal(TOTAL_DOC.C_OP_F128) + lngOpTotalF128
            lngTotal(TOTAL_DOC.C_OP_F128_1) = lngTotal(TOTAL_DOC.C_OP_F128_1) + lngOpTotalF1281
            lngTotal(TOTAL_DOC.C_TOTAL) = lngTotal(TOTAL_DOC.C_TOTAL) + lngTotalOp
            
            strPrint = "" & mCArray(i + 1, TCOL.C_ORG_CODE) & "-" & mCArray(i + 1, TCOL.C_ORG_SUBCODE) & _
                      "|" & lngTotal102 & _
                      "|" & lngTotal101 & _
                      "|" & lngTotal128 & _
                      "|" & lngTotal1281 & _
                      "|" & lngOpTotal101 & _
                      "|" & lngOpTotalF128 & _
                      "|" & lngOpTotalF1281 & _
                      "|" & lngTotalOp
                      
                      
            Call .AddTable(strFormat, "", strPrint, mCol())
         
         Next i
         
         .TableBorder = tbNone
         strFormat = "^11|^!8|^!12|^!13|^!9|^!12|^!12|^!12|^!12;"
         strPrint = "|" & "รวม" & _
                    "|" & lngTotal(TOTAL_DOC.C_F101) & "|" & lngTotal(TOTAL_DOC.C_F128) & _
                    "|" & lngTotal(TOTAL_DOC.C_F128_1) & "|" & lngTotal(TOTAL_DOC.C_OP_F101) & _
                    "|" & lngTotal(TOTAL_DOC.C_OP_F128) & "|" & lngTotal(TOTAL_DOC.C_OP_F128_1) & _
                    "|" & lngTotal(TOTAL_DOC.C_TOTAL)
         
         Call .AddTable(strFormat, "", strPrint, mCol())
         
         Call DrawLineHorizonSpecial(mVSP, mCol(), strFormat, 3, 9)
         
         .TableBorder = tbAll
         
         mFlagLastPage = True
      .EndDoc
   
   End With
   
   Call PrintOverlayPageNo(mVSP, , 820) 'Only for EMSRA06
   
   ShowData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowReport")
   Err.Raise gErrhandler.LastErrNo, "ShowReport", gErrhandler.LastErrMsg
End Function
