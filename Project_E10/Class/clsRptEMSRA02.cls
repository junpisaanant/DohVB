VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSRA02"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Const SCREEN_ID As String = "EMSRA02"
Private Const MODULE_NAME As String = "clsRptEMSRA02"

Private Const CONST_HEADER_FORMAT As String = "^9|^20|^16|^7|^10|^4|^7|^7|^7|^12"
Private Const CONST_DETAIL_FORMAT As String = "^9|<20|<16|^7|>10|^4|>7|>7|>7|<12"
Private Const CONST_CONDITION_FORMAT As String = "<7|<78|<15;"

Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mReportName As String

Private mcol() As Long
Private curY As Long
Private mCondition As String

Private mcArray As CgrdArray
Private mCArrayD As CgrdArray
Private mCollection As Collection

Private mReportPage As Long

Private Const CONST_ADJ_Y As Double = 75

Private Enum THCOL
   C_INV_ID = 0
   C_ORG_ID
   C_ORG_CODE
   C_ORG_SUBCODE
   C_ORG_NAME
   C_OFFICE_MAT_TYPE_ID
   C_OFFICE_MAT_TYPE_CODE
   C_OFFICE_MAT_TYPE_NAME
   C_OFFICE_MAT_ID
   C_OFFICE_MAT_CODE
   C_OFFICE_MAT_NAME
   C_UNIT_ID
   C_UNIT_CODE
   C_UNIT_SHORT_NAME
   C_OFFICE_MAT_SIZE
   C_LOWER_LIMIT
   C_UPPER_LIMIT
   C_WAREHOUSE
   
   C_ROW_COUNT_D

   C_COUNT
End Enum

Private Enum TDCOL
   C_INV_D_ID = 0
   C_INV_ID
   C_UNIT_ID
   C_UNIT_CODE
   C_UNIT_SHORT_NAME
   C_TXN_TYPE
   C_TXN_DATE
   C_QUANTITY
   C_UNIT_PRICE
   C_REF_DOC_NO
   C_REF_DESC
   
   C_COUNT
End Enum

Private mOrgID As String
Private mBudgetYear As String
Private mPaymentPeriod As String
Private mOfficeMatTypeCodeFr As String
Private mOfficeMatTypeCodeTo As String
Private mOfficeMatId As String
Private mOfficeMatCode As String

Public Property Let P_ORG_ID(pValue As String)
   mOrgID = pValue
End Property

Public Property Let P_BUDGET_YEAR(pValue As String)
   mBudgetYear = pValue
End Property

Public Property Let P_PAYMENT_PERIOD(pValue As String)
   mPaymentPeriod = pValue
End Property

Public Property Let P_OFFICE_MAT_TYPE_CODE_FR(pValue As String)
   mOfficeMatTypeCodeFr = pValue
End Property

Public Property Let P_OFFICE_MAT_TYPE_CODE_TO(pValue As String)
   mOfficeMatTypeCodeTo = pValue
End Property

Public Property Let P_OFFICE_MAT_ID(pValue As String)
   mOfficeMatId = pValue
End Property

Public Property Let P_OFFICE_MAT_CODE(pValue As String)
   mOfficeMatCode = pValue
End Property

Public Property Set SetVsp(RHS As SVSP)
   Set mVSP = RHS
End Property

Public Property Get GetVSP() As SVSP
   Set GetVSP = mVSP
End Property

Private Sub Class_Initialize()
On Error GoTo ErrHandle

   Set mcArray = New CgrdArray
'   Set mCArrayD = New CgrdArray
   
   Call mcArray.init(THCOL.C_COUNT)
'   Call mCArrayD.init(TDCOL.C_COUNT)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle

   Set mcArray = Nothing
   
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
Dim i As Long, j As Long
Dim RowCount As Long
Dim RowCountD As Long
Dim cls As clsPipeData
Dim cls_d As clsPipeData

GetData = False

   sServiceName = "E10_RepEMSRA02"

   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", mOrgID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "PAYMENT_PERIOD", mPaymentPeriod) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "OFFICE_MAT_TYPE_CODE_FR", mOfficeMatTypeCodeFr) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "OFFICE_MAT_TYPE_CODE_TO", mOfficeMatTypeCodeTo) Then GoTo BEFORE_EXIT
   If Not Trim$(mOfficeMatId) = "" Then
      If Not SASDAddVar(gSaSc, lngSin, "OFFICE_MAT_ID", mOfficeMatId) Then GoTo BEFORE_EXIT
   Else
      If Not Trim$(mOfficeMatCode) = "" Then
         If Not SASDAddVar(gSaSc, lngSin, "OFFICE_MAT_CODE", mOfficeMatCode) Then GoTo BEFORE_EXIT
      End If
   End If

   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngErrCode) Then GoTo BEFORE_EXIT
   
   RowCount = val(SASDGetValue(gSaSc, lngSout, row_count))
   
   Set cls = New clsPipeData
   Set mCollection = New Collection

   With cls
   
      Call .init(gSaSc, ColumnPipe, RowCount, THCOL.C_COUNT, lngSout)
      
      Call .SetValue(THCOL.C_INV_ID, "INV_ID")
      Call .SetValue(THCOL.C_ORG_ID, "ORG_ID")
      Call .SetValue(THCOL.C_ORG_CODE, "ORG_CODE")
      Call .SetValue(THCOL.C_ORG_SUBCODE, "ORG_SUBCODE")
      Call .SetValue(THCOL.C_ORG_NAME, "ORG_NAME")
      Call .SetValue(THCOL.C_OFFICE_MAT_TYPE_ID, "OFFICE_MAT_TYPE_ID")
      Call .SetValue(THCOL.C_OFFICE_MAT_TYPE_CODE, "OFFICE_MAT_TYPE_CODE")
      Call .SetValue(THCOL.C_OFFICE_MAT_TYPE_NAME, "OFFICE_MAT_TYPE_NAME")
      Call .SetValue(THCOL.C_OFFICE_MAT_ID, "OFFICE_MAT_ID")
      Call .SetValue(THCOL.C_OFFICE_MAT_CODE, "OFFICE_MAT_CODE")
      Call .SetValue(THCOL.C_OFFICE_MAT_NAME, "OFFICE_MAT_NAME")
      Call .SetValue(THCOL.C_UNIT_ID, "UNIT_ID")
      Call .SetValue(THCOL.C_UNIT_CODE, "UNIT_CODE")
      Call .SetValue(THCOL.C_UNIT_SHORT_NAME, "UNIT_SHORT_NAME")
      Call .SetValue(THCOL.C_OFFICE_MAT_SIZE, "OFFICE_MAT_SIZE")
      Call .SetValue(THCOL.C_LOWER_LIMIT, "LOWER_LIMIT")
      Call .SetValue(THCOL.C_UPPER_LIMIT, "UPPER_LIMIT")
      Call .SetValue(THCOL.C_WAREHOUSE, "WAREHOUSE")
      
      Call .SetValue(THCOL.C_ROW_COUNT_D, "ROW_COUNT_D")
      
      For i = 0 To RowCount - 1
         ReDim pData(THCOL.C_COUNT) As String
         
         pData(THCOL.C_INV_ID) = .GetValue(THCOL.C_INV_ID)
         pData(THCOL.C_ORG_ID) = .GetValue(THCOL.C_ORG_ID)
         pData(THCOL.C_ORG_CODE) = .GetValue(THCOL.C_ORG_CODE)
         pData(THCOL.C_ORG_SUBCODE) = .GetValue(THCOL.C_ORG_SUBCODE)
         pData(THCOL.C_ORG_NAME) = .GetValue(THCOL.C_ORG_NAME)
         pData(THCOL.C_OFFICE_MAT_TYPE_ID) = .GetValue(THCOL.C_OFFICE_MAT_TYPE_ID)
         pData(THCOL.C_OFFICE_MAT_TYPE_CODE) = .GetValue(THCOL.C_OFFICE_MAT_TYPE_CODE)
         pData(THCOL.C_OFFICE_MAT_TYPE_NAME) = .GetValue(THCOL.C_OFFICE_MAT_TYPE_NAME)
         pData(THCOL.C_OFFICE_MAT_ID) = .GetValue(THCOL.C_OFFICE_MAT_ID)
         pData(THCOL.C_OFFICE_MAT_CODE) = .GetValue(THCOL.C_OFFICE_MAT_CODE)
         pData(THCOL.C_OFFICE_MAT_NAME) = .GetValue(THCOL.C_OFFICE_MAT_NAME)
         pData(THCOL.C_UNIT_ID) = .GetValue(THCOL.C_UNIT_ID)
         pData(THCOL.C_UNIT_CODE) = .GetValue(THCOL.C_UNIT_CODE)
         pData(THCOL.C_UNIT_SHORT_NAME) = .GetValue(THCOL.C_UNIT_SHORT_NAME)
         pData(THCOL.C_OFFICE_MAT_SIZE) = .GetValue(THCOL.C_OFFICE_MAT_SIZE)
         pData(THCOL.C_LOWER_LIMIT) = .GetValue(THCOL.C_LOWER_LIMIT)
         pData(THCOL.C_UPPER_LIMIT) = .GetValue(THCOL.C_UPPER_LIMIT)
         pData(THCOL.C_WAREHOUSE) = .GetValue(THCOL.C_WAREHOUSE)

         RowCountD = val(.GetValue(THCOL.C_ROW_COUNT_D))
         
         mcArray.Add pData
         
         Set cls_d = New clsPipeData
         ReDim pData(TDCOL.C_COUNT) As String
         
         With cls_d
         
            Call .init(gSaSc, ColumnPipe, RowCount, TDCOL.C_COUNT, lngSout)

            Call .SetValue(TDCOL.C_INV_D_ID, "INV_D_ID[" & i & "]")
            Call .SetValue(TDCOL.C_INV_ID, "INV_ID[" & i & "]")
            Call .SetValue(TDCOL.C_UNIT_ID, "UNIT_ID[" & i & "]")
            Call .SetValue(TDCOL.C_UNIT_CODE, "UNIT_CODE[" & i & "]")
            Call .SetValue(TDCOL.C_UNIT_SHORT_NAME, "UNIT_SHORT_NAME[" & i & "]")
            Call .SetValue(TDCOL.C_TXN_TYPE, "TXN_TYPE[" & i & "]")
            Call .SetValue(TDCOL.C_TXN_DATE, "TXN_DATE[" & i & "]")
            Call .SetValue(TDCOL.C_QUANTITY, "QUANTITY[" & i & "]")
            Call .SetValue(TDCOL.C_UNIT_PRICE, "UNIT_PRICE[" & i & "]")
            Call .SetValue(TDCOL.C_REF_DOC_NO, "REF_DOC_NO[" & i & "]")
            Call .SetValue(TDCOL.C_REF_DESC, "REF_DESC[" & i & "]")
            
            Set mCArrayD = New CgrdArray
            Call mCArrayD.init(TDCOL.C_COUNT)
            mCArrayD.Clear
            
            For j = 0 To RowCountD - 1
            
               pData(TDCOL.C_INV_D_ID) = .GetValue(TDCOL.C_INV_D_ID)
               pData(TDCOL.C_INV_ID) = .GetValue(TDCOL.C_INV_ID)
               pData(TDCOL.C_UNIT_ID) = .GetValue(TDCOL.C_UNIT_ID)
               pData(TDCOL.C_UNIT_CODE) = .GetValue(TDCOL.C_UNIT_CODE)
               pData(TDCOL.C_UNIT_SHORT_NAME) = .GetValue(TDCOL.C_UNIT_SHORT_NAME)
               pData(TDCOL.C_TXN_TYPE) = .GetValue(TDCOL.C_TXN_TYPE)
               pData(TDCOL.C_TXN_DATE) = ThaiDate(.GetValue(TDCOL.C_TXN_DATE))
               pData(TDCOL.C_QUANTITY) = Format_Number(.GetValue(TDCOL.C_QUANTITY), 0)
               pData(TDCOL.C_UNIT_PRICE) = Format_Number(.GetValue(TDCOL.C_UNIT_PRICE), , , True)
               pData(TDCOL.C_REF_DOC_NO) = .GetValue(TDCOL.C_REF_DOC_NO)
               pData(TDCOL.C_REF_DESC) = .GetValue(TDCOL.C_REF_DESC)
               
               mCArrayD.Add pData
            
            Next j
            
            Call mCollection.Add(mCArrayD)

         End With
         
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
         If Not .CancelPrintFile Then .CancelPrintFile = True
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

'   If mVSP.CurrentPage > 1 Then  ' Check ให้ print ลง file เฉพาะหน้าแรก
'      If mVSP.SaveFile Then
'         If Not mVSP.CancelPrintFile Then mVSP.CancelPrintFile = True
'      End If
'   End If

   Call PrintHeaderReport
   Call PrintHeaderReportData
   Call PrintHeaderTable
   
'   If mVSP.CurrentPage > 1 Then  ' Check ให้ print ลง file เฉพาะหน้าแรก
'      If mVSP.SaveFile Then
'         If mVSP.CancelPrintFile Then mVSP.CancelPrintFile = False
'      End If
'   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_newpage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_newpage", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeaderReport()
On Error GoTo ErrHandle
Dim fb As Boolean
Dim fz As Long
Dim tb As Long
Dim pw As Long
Dim tempCY As Double
Dim TempEndYHeader As Double
Dim temppsStyle As PenStyleSettings
Dim strprint As String
Dim strFormat As String

Dim Heigth1Row As Double
Dim HeigthCallRow As Double

Dim sOrgName As String

   With mVSP
   
      fb = .FontBold
      fz = .FontSize
      tb = .TableBorder
      temppsStyle = .penStyle
      
      .TableBorder = tbNone
      .FontSize = 12
      .FontBold = False
      .penStyle = psDot

      tempCY = .currentY
      
      Call PrintHeaderGlobal(mVSP, "บัญชีวัสดุ", "", "", , , "<30|^40|<30;", , , , , False)
      
      .currentY = tempCY
      
      .FontSize = G_FONTSIZEDETAIL
      
      strFormat = "<30|^40|^30;"
      Call .AddTable(strFormat, "", "||พ.2-02", mcol())
      
      strFormat = "<30|^40|<10|^20;"
      Call .AddTable(strFormat, "", "||ส่วนราชการ|กรมทางหลวง", mcol())
      
      tempCY = .currentY
      .currentY = .currentY - CONST_ADJ_Y
      
      Call DrawLineHorizonSpecial(mVSP, mcol(), strFormat, 4, 4)
      .currentY = tempCY

      strFormat = "<30|^40|<30;"
      Call CalTable(mVSP, mcol(), strFormat, "||หน่วยงาน " & mcArray(mReportPage + 1, THCOL.C_ORG_NAME), HeigthCallRow)
      Call CalTable(mVSP, mcol(), strFormat, "||", Heigth1Row)

      tempCY = .currentY
      
      sOrgName = mcArray(mReportPage + 1, THCOL.C_ORG_NAME)
      Call .AddTable(strFormat, "", "||หน่วยงาน " & IIf(sOrgName = "", " ", sOrgName), mcol())
      
      TempEndYHeader = .currentY
      
      strFormat = "<30|<40|<7|<23;"
      If HeigthCallRow > Heigth1Row Then
         .currentY = tempCY + Heigth1Row
         .currentY = .currentY - CONST_ADJ_Y
         Call DrawLineHorizonSpecial(mVSP, mcol(), strFormat, 4, 4)
         .currentY = .currentY + Heigth1Row
         Call DrawLineHorizonSpecial(mVSP, mcol(), strFormat, 3, 4)
      Else
         .currentY = tempCY
         .currentY = .currentY + Heigth1Row - CONST_ADJ_Y
         Call DrawLineHorizonSpecial(mVSP, mcol(), strFormat, 4, 4)
      End If
      
      .currentY = TempEndYHeader
      
      .penStyle = temppsStyle
      .FontBold = fb
      .FontSize = fz
      .TableBorder = tb
   
   End With


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderReport")
   Err.Raise gErrhandler.LastErrNo, "PrintHeaderReport", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeaderReportData()
On Error GoTo ErrHandle
Dim fb As Boolean
Dim fz As Long
Dim tb As Long
Dim pw As Long
Dim tempCY As Double
Dim temppsStyle As PenStyleSettings
Dim strprint As String
Dim strFormat As String

   With mVSP
   
      fb = .FontBold
      fz = .FontSize
      tb = .TableBorder
      temppsStyle = .penStyle
      
      .TableBorder = tbNone
      .FontSize = 12
      .FontBold = False
      .penStyle = psDot
      
      strFormat = "<7|^7|<13|<43|<5|<25;"
      strprint = "ประเภท|" & mcArray(mReportPage + 1, THCOL.C_OFFICE_MAT_TYPE_CODE) & _
                 "|" & "ชื่อหรือชนิดวัสดุ|" & mcArray(mReportPage + 1, THCOL.C_OFFICE_MAT_NAME) & _
                 "|" & "รหัส|" & mcArray(mReportPage + 1, THCOL.C_OFFICE_MAT_CODE) & ";"

      Call .AddTable_MAdj(strFormat, strprint, mcol(), "0|0|0|0.9|0|0")
      
      tempCY = .currentY
      .currentY = .currentY - CONST_ADJ_Y
      Call DrawLineHorizonSpecial(mVSP, mcol, strFormat, 2, 2)
      Call DrawLineHorizonSpecial(mVSP, mcol, strFormat, 4, 4)
      Call DrawLineHorizonSpecial(mVSP, mcol, strFormat, 6, 6)
      
      .currentY = tempCY
      
      strFormat = "<13|<57|<12|^18;"
      strprint = "ขนาดหรือลักษณะ|" & mcArray(mReportPage + 1, THCOL.C_OFFICE_MAT_SIZE) & _
                 "|" & "จำนวนอย่างสูง|" & mcArray(mReportPage + 1, THCOL.C_UPPER_LIMIT) & ";"

      Call .AddTable_MAdj(strFormat, strprint, mcol(), "0|0.9|0|0")
      
      tempCY = .currentY
      .currentY = .currentY - CONST_ADJ_Y
      Call DrawLineHorizonSpecial(mVSP, mcol, strFormat, 2, 2)
      Call DrawLineHorizonSpecial(mVSP, mcol, strFormat, 4, 4)
      
      .currentY = tempCY

      strFormat = "<10|^15|<5|<40|<12|^18;"
      strprint = "หน่วยที่นับ|" & mcArray(mReportPage + 1, THCOL.C_UNIT_SHORT_NAME) & _
                 "|" & "ที่เก็บ|" & mcArray(mReportPage + 1, THCOL.C_WAREHOUSE) & _
                 "|" & "จำนวนอย่างต่ำ|" & mcArray(mReportPage + 1, THCOL.C_LOWER_LIMIT) & ";"
      
      Call .AddTable_MAdj(strFormat, strprint, mcol(), "0|0.9|0|0.9|0|0")
      
      tempCY = .currentY
      .currentY = .currentY - CONST_ADJ_Y
      Call DrawLineHorizonSpecial(mVSP, mcol, strFormat, 2, 2)
      Call DrawLineHorizonSpecial(mVSP, mcol, strFormat, 4, 4)
      Call DrawLineHorizonSpecial(mVSP, mcol, strFormat, 6, 6)
      
      .currentY = tempCY

      .penStyle = temppsStyle
      .FontBold = fb
      .FontSize = fz
      .TableBorder = tb
   
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderReportData")
   Err.Raise gErrhandler.LastErrNo, "PrintHeaderReportData", gErrhandler.LastErrMsg
End Sub

Private Sub PrintCondition()
On Error GoTo ErrHandle
Dim fb As Boolean
Dim fz As Long
Dim tb As Long
Dim pw As Long
Dim strprint As String
Dim strFormat As String

   With mVSP

      fb = .FontBold
      fz = .FontSize
      tb = .TableBorder
      
      .TableBorder = tbAll
      .FontSize = 12
      .FontBold = False
      
      .StartTable
         
         Call .AddTable(CONST_CONDITION_FORMAT, "", "เงื่อนไข : |" & mCondition, mcol())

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
Dim strprint As String
Dim strFormat As String

   With mVSP

      fb = .FontBold
      fz = .FontSize
      tb = .TableBorder
      
      .TableBorder = tbAll
      .FontSize = 12
      .FontBold = False
      
      'Table
      .StartTable
      
         strFormat = "^10|^18|^15|^7|^15|^8|^8|^8|^11;"
      
         strprint = "วันเดือนปี|รับจาก/จ่ายให้|เลขที่เอกสาร|หน่วยนับ|ราคาต่อหน่วย (บาท)|จำนวน|||หมายเหตุ;"
         Call .AddTable(strFormat, "", strprint, mcol())
         
         strprint = "|||||รับ|จ่าย|คงเหลือ|;"
         Call .AddTable(strFormat, "", strprint, mcol())
         
         Call .TableCell(2, tcRowSpan, 1, 1, 2, 1)
         Call .TableCell(2, tcRowSpan, 1, 2, 2, 2)
         Call .TableCell(2, tcRowSpan, 1, 3, 2, 3)
         Call .TableCell(2, tcRowSpan, 1, 4, 2, 4)
         Call .TableCell(2, tcRowSpan, 1, 5, 2, 5)
         
         Call .TableCell(3, tcColSpan, 1, 6, 1, 8)
      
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

Dim strprint As String
Dim strFormat As String

Dim RemainQuantity As Long
Dim strPrintQuantity As String
Dim TxnType As String

Dim dSpaceRemain As Double
Dim dRowRemain As Long
Dim dCal1Row As Double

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
   
      RecordCount = mcArray.ItemCount
      
      .StartDoc
           'strFormat = "^10|~<18|~<15| <7|>13|^2|>8|>8|>8|^11;"
            strFormat = "^10|~<18|~<15| <7|>15   |>8|>8|>8|^11;"
            
            Call CalTable(mVSP, mcol(), "<100|;", "|", dCal1Row)
            
            For i = 0 To mcArray.ItemCount - 1
            
               Call CloneCGridArray(mCollection.Item(i + 1), mCArrayD)
               RemainQuantity = 0
               
               For j = 0 To mCArrayD.ItemCount - 1
                  TxnType = mCArrayD(j + 1, TDCOL.C_TXN_TYPE)
                  If TxnType = "F" Then
                     mCArrayD(j + 1, TDCOL.C_REF_DESC) = "ยอดยกมา"
                     RemainQuantity = RemainQuantity + mCArrayD(j + 1, TDCOL.C_QUANTITY)
                     strPrintQuantity = "||" & Format_Number(mCArrayD(j + 1, TDCOL.C_QUANTITY), 0)
                  ElseIf TxnType = "R" Then
                     RemainQuantity = RemainQuantity + mCArrayD(j + 1, TDCOL.C_QUANTITY)
                     strPrintQuantity = "" & Format_Number(mCArrayD(j + 1, TDCOL.C_QUANTITY), 0) & "||" & Format_Number(RemainQuantity, 0)
                  ElseIf TxnType = "P" Then
                     RemainQuantity = RemainQuantity - mCArrayD(j + 1, TDCOL.C_QUANTITY)
                     strPrintQuantity = "|" & Format_Number(mCArrayD(j + 1, TDCOL.C_QUANTITY), 0) & "|" & Format_Number(RemainQuantity, 0)
                  End If
               
                  strprint = mCArrayD(j + 1, TDCOL.C_TXN_DATE) & _
                             "|" & mCArrayD(j + 1, TDCOL.C_REF_DESC) & _
                             "|" & mCArrayD(j + 1, TDCOL.C_REF_DOC_NO) & _
                             "|" & mCArrayD(j + 1, TDCOL.C_UNIT_SHORT_NAME) & _
                             "|" & mCArrayD(j + 1, TDCOL.C_UNIT_PRICE) & _
                             "|" & strPrintQuantity & _
                             "|" & "" 'Remark
                             
                             '"|" & "-" & _ insert before quantity
                             
                  Call .AddTable(strFormat, "", strprint, mcol())
               Next j
               
               dSpaceRemain = .PageHeight - (.currentY + .MarginBottom + .MarginTop)
               dRowRemain = dSpaceRemain / dCal1Row
               
               For j = 0 To dRowRemain
                  Call .AddTable(strFormat, "", "||||||||", mcol())
               Next j
               
               mReportPage = mReportPage + 1
               If i <> mcArray.ItemCount - 1 Then .NewPage
               
               
            Next i
      
      .EndDoc
   
   End With
   
   Call PrintOverlayPageNoForm(mVSP, , 1348, taLeftBottom)  'Only for EMSRA02
   
   ShowData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowReport")
   Err.Raise gErrhandler.LastErrNo, "ShowReport", gErrhandler.LastErrMsg
End Function
