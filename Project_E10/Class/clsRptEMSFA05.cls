VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSFA05"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "clsRptEMSFA05"
Private Const SCREEN_ID = "EMSFA05"
Private Const TITLE_NAME = "ใบสั่งซื้อ / ใบสั่งจ้าง"

Private Enum GCOL
   C_SEQUENCE
   C_QUANTITY
   C_UNIT_SHORT_NAME
   C_OFFICE_MAT_MAKE_CODE
   C_OFFICE_MAT_CODE
   C_OFFICE_MAT_NAME
   C_MADE_IN
   C_Price
   C_TOTAL_PRICE
   C_OFFICE_MAT_ID
   C_OFFICE_MAT_MAKE_ID
   C_OFFICE_MAT_MAKE_NAME
   C_UNIT_ID
   C_UNIT_CODE
   C_UNIT_NAME
   C_COUNT
End Enum

Private Const COLUMN_FORMAT  As String = "^6|^6|^8|^56|^24;"
Private Const COLUMN_FORMAT2  As String = "^6|^6|^8|^56|^11|^13;"
Private Const DETAIL_FORMAT  As String = "^6|>6|<8|<56|>11|>13;"

Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mcArray As CgrdArray
Private mcol() As Long

Private mF128ID As String
Private mF101ID As String
Private mOrgID As String
Private mOrgCode As String
Private mOrgName As String
Private mOrgAddress As String
Private mF128No As String
Private mF128Date As String
Private mBudgetYear As String
Private mF101No As String
Private mF101Date As String
Private mReqType As String
Private mProcureMethod As String
Private mF102No As String
Private mF102Date As String
Private mSupplierID As String
Private mSupplierCode As String
Private mSupplierName As String
Private mAddress As String
Private mSupplierProvince As String
Private mAuthName As String
Private mAuthPos As String
Private mConsignLoc As String
Private mConsignPeriod As String
Private mConsignPeriodType As String
Private mFinePercent As String
Private mFinePerDay As String
Private mDesc1 As String
Private mDesc2 As String
Private mRemark1 As String
Private mRemark2 As String
Private mRemark3 As String
Private mRemark4 As String
Private mRemark5 As String
Private mGFMISAccNo As String
Private mGFMISAccName As String
Private mGFMISBankName As String
Private mDocStatus As String
Private mVatType As String
Private mVatRate As String
Private mVatAmount As String
Private mTotalAmountNoVat As String
Private mTotalAmount As String

Private mTotalQuantity As Long
Private mHaveAttachment As Boolean
Private mSignatureHeight As Double
Private mPrintDate As String


' ========== PROPERTY =========='

Public Property Let P_F128_ID(value As String)
   mF128ID = value
End Property

Public Property Let P_PRINT_DATE(value As String)
   mPrintDate = value
End Property

Public Property Set P_VSP(value As SVSP)
   Set mVSP = value
End Property


' ========== CLASS EVENT ========== '
Private Sub Class_Initialize()
On Error GoTo ErrHandle
   
   Set mcArray = New CgrdArray
   mcArray.init (GCOL.C_COUNT)
   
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


' ========== VSP EVENT ========== '
Private Sub mVSP_EndPage()
On Error GoTo ErrHandle
   
   Dim strprint As String
   Dim strformat As String
   
   With mVSP
      
      Call PrintSignature
      
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle
   
   Dim strprint As String
   Dim strformat As String
   
   Dim blnFontBold As Boolean
   Dim intFontSize As Integer
   Dim tbsTableBorder As TableBorderSettings
   
   With mVSP
      
      blnFontBold = .FontBold
      intFontSize = .FontSize
      tbsTableBorder = .TableBorder
      
      Call PrintReportHeader
      Call PrintTableHeader
      
      .FontBold = blnFontBold
      .FontSize = intFontSize
      .TableBorder = tbsTableBorder
      
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub


' ========== FUNCTION ========== '
Public Function Preview() As Boolean
On Error GoTo ErrHandle
   
   Preview = False
   
   If Not Operate Then
      GoTo BEFORE_EXIT
   End If

   Preview = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Preview")
   Err.Raise gErrhandler.LastErrNo, "Preview", gErrhandler.LastErrMsg
End Function

Private Function DecodeConsignPeriodType(value As String) As String
On Error GoTo ErrHandle
   
   Select Case value
      Case CONSIGN_PERIOD_TYPE_W
         DecodeConsignPeriodType = CONSIGN_PERIOD_TYPE_W_DESC
      Case CONSIGN_PERIOD_TYPE_N
         DecodeConsignPeriodType = CONSIGN_PERIOD_TYPE_N_DESC
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeConsignPeriodType")
   Err.Raise gErrhandler.LastErrNo, "DecodeConsignPeriodType", gErrhandler.LastErrMsg
End Function

Private Function GetData() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim strData() As String
   Dim cls As clsPipeData
   
   Dim strOrgID As String
   Dim strF128ID As String
   
   GetData = False
   
   strServiceName = "E10_GetF128"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strOrgID = gUser.ORG_ID
   strF128ID = mF128ID
   
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "F128_ID", strF128ID) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg) Then GoTo BEFORE_EXIT
   
   mF128ID = SASDGetValue(gSaSc, lngSout, "F128_ID")
   mF101ID = SASDGetValue(gSaSc, lngSout, "F101_ID")
   mOrgID = SASDGetValue(gSaSc, lngSout, "ORG_ID")
   mOrgCode = SASDGetValue(gSaSc, lngSout, "ORG_CODE")
   mOrgName = SASDGetValue(gSaSc, lngSout, "ORG_NAME")
   mOrgAddress = GetAddress(gSaSc, lngSout, ABBR_ADDRESS)
   mF128No = SASDGetValue(gSaSc, lngSout, "F128_NO")
   mF128Date = ThaiDate(SASDGetValue(gSaSc, lngSout, "F128_DATE"))
   mBudgetYear = SASDGetValue(gSaSc, lngSout, "BUDGET_YEAR")
   mF101No = SASDGetValue(gSaSc, lngSout, "F101_NO")
   mF101Date = ThaiDate(SASDGetValue(gSaSc, lngSout, "F101_DATE"))
   mReqType = SASDGetValue(gSaSc, lngSout, "REQ_TYPE")
   mProcureMethod = SASDGetValue(gSaSc, lngSout, "PROCURE_METHOD")
   mF102No = SASDGetValue(gSaSc, lngSout, "F102_NO")
   mF102Date = SASDGetValue(gSaSc, lngSout, "F102_DATE")
   
   mSupplierID = SASDGetValue(gSaSc, lngSout, "SUPPLIER_ID")
   mSupplierCode = SASDGetValue(gSaSc, lngSout, "SUPPLIER_CODE")
   mSupplierName = SASDGetValue(gSaSc, lngSout, "SUPPLIER_NAME")
   mAddress = SASDGetValue(gSaSc, lngSout, "ADDRESS")
   mSupplierProvince = SASDGetValue(gSaSc, lngSout, "SUPPLIER_PROVINCE")
   mAuthName = SASDGetValue(gSaSc, lngSout, "AUTH_NAME")
   mAuthPos = SASDGetValue(gSaSc, lngSout, "AUTH_POS")
   mConsignLoc = SASDGetValue(gSaSc, lngSout, "CONSIGN_LOC")
   mConsignPeriod = SASDGetValue(gSaSc, lngSout, "CONSIGN_PERIOD")
   mConsignPeriodType = DecodeConsignPeriodType(SASDGetValue(gSaSc, lngSout, "CONSIGN_PERIOD_TYPE"))
   mFinePercent = SASDGetValue(gSaSc, lngSout, "FINE_PERCENT")
   mFinePerDay = SASDGetValue(gSaSc, lngSout, "FINE_PERDAY")
   mDesc1 = SASDGetValue(gSaSc, lngSout, "DESC1")
   mDesc2 = SASDGetValue(gSaSc, lngSout, "DESC2")
   mRemark1 = SASDGetValue(gSaSc, lngSout, "REMARK1")
   mRemark2 = SASDGetValue(gSaSc, lngSout, "REMARK2")
   mRemark3 = SASDGetValue(gSaSc, lngSout, "REMARK3")
   mRemark4 = SASDGetValue(gSaSc, lngSout, "REMARK4")
   mRemark5 = SASDGetValue(gSaSc, lngSout, "REMARK5")
   mGFMISAccNo = SASDGetValue(gSaSc, lngSout, "GFMIS_ACC_NO")
   mGFMISAccName = SASDGetValue(gSaSc, lngSout, "GFMIS_ACC_NAME")
   mGFMISBankName = SASDGetValue(gSaSc, lngSout, "GFMIS_BANK_NAME")
   mDocStatus = SASDGetValue(gSaSc, lngSout, "DOC_STATUS")
   mVatType = SASDGetValue(gSaSc, lngSout, "VAT_TYPE")
   mVatRate = SASDGetValue(gSaSc, lngSout, "VAT_RATE")
   mVatAmount = Format_Number(SASDGetValue(gSaSc, lngSout, "VAT_AMOUNT"), 2, True)
   mTotalAmountNoVat = Format_Number(SASDGetValue(gSaSc, lngSout, "TOT_AMOUNT_NOVAT"), 2, True)
   mTotalAmount = Format_Number(SASDGetValue(gSaSc, lngSout, "TOT_AMOUNT"), 2, True)
   
   lngRowCount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
   lngColCount = val(SASDGetValue(gSaSc, lngSout, "COL_COUNT"))

   ReDim strData(GCOL.C_COUNT) As String
   Set cls = New clsPipeData

   With cls
      If Not .init(gSaSc, ColumnPipe, lngRowCount, GCOL.C_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(GCOL.C_OFFICE_MAT_ID, "OFFICE_MAT_ID")
      Call .SetValue(GCOL.C_OFFICE_MAT_CODE, "OFFICE_MAT_CODE")
      Call .SetValue(GCOL.C_OFFICE_MAT_NAME, "OFFICE_MAT_NAME")
      Call .SetValue(GCOL.C_SEQUENCE, "F128_ORDER_N")
      Call .SetValue(GCOL.C_OFFICE_MAT_MAKE_ID, "OFFICE_MAT_MAKE_ID")
      Call .SetValue(GCOL.C_OFFICE_MAT_MAKE_CODE, "OFFICE_MAT_MAKE_CODE")
      Call .SetValue(GCOL.C_OFFICE_MAT_MAKE_NAME, "OFFICE_MAT_MAKE_NAME")
      Call .SetValue(GCOL.C_UNIT_ID, "UNIT_ID")
      Call .SetValue(GCOL.C_UNIT_CODE, "UNIT_CODE")
      Call .SetValue(GCOL.C_UNIT_SHORT_NAME, "UNIT_SHORT_NAME")
      Call .SetValue(GCOL.C_UNIT_NAME, "UNIT_NAME")
      Call .SetValue(GCOL.C_QUANTITY, "QUANTITY")
      Call .SetValue(GCOL.C_Price, "PRICE")
      Call .SetValue(GCOL.C_MADE_IN, "MADE_IN")

      For i = 1 To lngRowCount
         strData(GCOL.C_SEQUENCE) = .GetValue(GCOL.C_SEQUENCE)
         strData(GCOL.C_OFFICE_MAT_ID) = .GetValue(GCOL.C_OFFICE_MAT_ID)
         strData(GCOL.C_OFFICE_MAT_CODE) = .GetValue(GCOL.C_OFFICE_MAT_CODE)
         strData(GCOL.C_OFFICE_MAT_NAME) = .GetValue(GCOL.C_OFFICE_MAT_NAME)
         strData(GCOL.C_OFFICE_MAT_MAKE_ID) = .GetValue(GCOL.C_OFFICE_MAT_MAKE_ID)
         strData(GCOL.C_OFFICE_MAT_MAKE_CODE) = .GetValue(GCOL.C_OFFICE_MAT_MAKE_CODE)
         strData(GCOL.C_OFFICE_MAT_MAKE_NAME) = .GetValue(GCOL.C_OFFICE_MAT_MAKE_NAME)
         strData(GCOL.C_UNIT_ID) = .GetValue(GCOL.C_UNIT_ID)
         strData(GCOL.C_UNIT_CODE) = .GetValue(GCOL.C_UNIT_CODE)
         strData(GCOL.C_UNIT_SHORT_NAME) = .GetValue(GCOL.C_UNIT_SHORT_NAME)
         strData(GCOL.C_UNIT_NAME) = .GetValue(GCOL.C_UNIT_NAME)
         strData(GCOL.C_QUANTITY) = Format_Number(.GetValue(GCOL.C_QUANTITY), 0, True)
         strData(GCOL.C_Price) = Format_Number(.GetValue(GCOL.C_Price), 2, True)
         strData(GCOL.C_MADE_IN) = .GetValue(GCOL.C_MADE_IN)
         strData(GCOL.C_TOTAL_PRICE) = Format_Number(CDbl(strData(GCOL.C_Price)) * CDbl(strData(GCOL.C_QUANTITY)), 2, True)

         If Not mcArray.Add(strData) Then
            GoTo BEFORE_EXIT
         End If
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

Private Function Operate() As Boolean
On Error GoTo ErrHandle
   
   Dim strformat As String
   Dim strprint As String
   Dim i As Integer
   Dim dblTextHeight As Double
   Dim dblTmpY As Double
   Dim intFontSize As Integer

   Operate = False
   
   With mVSP
      If Not GetData() Then
         GoTo BEFORE_EXIT
      End If
      
      .MarginTop = 550
      .MarginBottom = 1000
      .MarginLeft = 550
      .MarginRight = 550
      .Orientation = orPortrait
      
      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      
      .StartDoc (True)
      
      mSignatureHeight = CalculateSignatureHeight
      
      If Not CheckReportHeight Then
         mHaveAttachment = True
      Else
         mHaveAttachment = False
      End If
      
      Select Case mHaveAttachment
         Case True
            .TableBorder = tbAll
            
            strformat = DETAIL_FORMAT
            If Len(mDesc1) <> 0 Then
               strprint = "|||" & mDesc1 & "||;"
               Call .AddTable(strformat, "", strprint, mcol)
            End If
            If Len(mDesc2) <> 0 Then
               strprint = "|||" & mDesc2 & "||;"
               Call .AddTable(strformat, "", strprint, mcol)
            End If
            
            strprint = "|||ดังรายละเอียดแนบ||;"
            Call .AddTable(strformat, "", strprint, mcol)
            
            .TableBorder = tbNone
            
            Call PrintDetailSummary
            
            .TableBorder = tbAll
            
            If Len(mRemark1) <> 0 Then
               strprint = "|||" & mRemark1 & "||;"
               Call .AddTable(strformat, "", strprint, mcol)
            End If
            If Len(mRemark2) <> 0 Then
               strprint = "|||" & mRemark2 & "||;"
               Call .AddTable(strformat, "", strprint, mcol)
            End If
            If Len(mRemark3) <> 0 Then
               strprint = "|||" & mRemark3 & "||;"
               Call .AddTable(strformat, "", strprint, mcol)
            End If
            If Len(mRemark4) <> 0 Then
               strprint = "|||" & mRemark4 & "||;"
               Call .AddTable(strformat, "", strprint, mcol)
            End If
            If Len(mRemark5) <> 0 Then
               strprint = "|||" & mRemark5 & "||;"
               Call .AddTable(strformat, "", strprint, mcol, , , , , , , , , , "|||0.9||")
            End If
            
            .TableBorder = tbNone
            
            Call PrintAgreement
            
            .NewPage
            
            Call PrintTableDetail
            Call PrintDetailSummary
            
         Case False
            .TableBorder = tbAll
            
            strformat = DETAIL_FORMAT
            If Len(mDesc1) <> 0 Then
               strprint = "|||" & mDesc1 & "||;"
               Call .AddTable(strformat, "", strprint, mcol)
            End If
            If Len(mDesc2) <> 0 Then
               strprint = "|||" & mDesc2 & "||;"
               Call .AddTable(strformat, "", strprint, mcol)
            End If
            
            .TableBorder = tbNone
            
            Call PrintTableDetail
            Call PrintDetailSummary
            
            .TableBorder = tbAll
            
            If Len(mRemark1) <> 0 Then
               strprint = "|||" & mRemark1 & "||;"
               Call .AddTable(strformat, "", strprint, mcol)
            End If
            If Len(mRemark2) <> 0 Then
               strprint = "|||" & mRemark2 & "||;"
               Call .AddTable(strformat, "", strprint, mcol)
            End If
            If Len(mRemark3) <> 0 Then
               strprint = "|||" & mRemark3 & "||;"
               Call .AddTable(strformat, "", strprint, mcol)
            End If
            If Len(mRemark4) <> 0 Then
               strprint = "|||" & mRemark4 & "||;"
               Call .AddTable(strformat, "", strprint, mcol)
            End If
            If Len(mRemark5) <> 0 Then
               strprint = "|||" & mRemark5 & "||;"
               Call .AddTable(strformat, "", strprint, mcol, , , , , , , , , , "|||0.9||")
            End If
            
            .TableBorder = tbNone
            
            Call PrintAgreement
            
      End Select
      
      
      .EndDoc
      
   End With

   Operate = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function

Private Sub PrintReportHeader()
On Error GoTo ErrHandle
   
   Dim strprint As String
   Dim strformat As String
   Dim dblTmpY As Double
   
   With mVSP
      
      .TableBorder = tbNone
      
      If Not mHaveAttachment Then
         strformat = "<40|^20|>40;"
         strprint = "||แบบ พ.1-28;"
         Call .AddTable(strformat, "", strprint, mcol)
         strprint = "||เริ่มใช้ 9 ก.พ. 41;"
         Call .AddTable(strformat, "", strprint, mcol)
         
         strprint = "|กรมทางหลวง|;"
         .StartTable
         Call .AddTable(strformat, "", strprint, mcol)
         Call .TableCell(True, tcFontBold, 1, 2)
         Call .TableCell(16, tcFontSize, 1, 2)
         .EndTable
         
         strprint = "เลขที่  " & mF128No & "|" & TITLE_NAME & "|หน่วยงาน  " & mOrgName & ";"
         .StartTable
         Call .AddTable(strformat, "", strprint, mcol)
         Call .TableCell(True, tcFontBold, 1, 2)
         Call .TableCell(14, tcFontSize, 1, 2)
         .EndTable
         Call DrawLineStrikethrough(5450, 6200, 4620, 5300, 180)
         
         strformat = "<35|^5|>60;"
         If mPrintDate = "Y" Then 'แสดงวันที่จัดทำ พ.1-28
                strprint = "วันที่  " & ThaiLongDate(DateDMY2YMD(mF128Date)) & "||" & mOrgAddress & ";"
         Else 'ไม่แสดงวันที่จัดทำ พ.1-28
                strprint = "วันที่  ||" & mOrgAddress & ";"
         End If
         Call .AddTable(strformat, "", strprint, mcol)
         
         strformat = "<35|^5|<60;"
         strprint = "ถึง  " & mSupplierName & "||ที่อยู่  " & mAddress & CStr(IIf(mSupplierProvince <> "", " " & mSupplierProvince, "")) & ";"
         Call .AddTable(strformat, "", strprint, mcol)
         strprint = "อ้างถึง  " & mF101No & "||;"
         Call .AddTable(strformat, "", strprint, mcol)
         
         strformat = "^3|<52|<45;"
         strprint = "|กรมทางหลวงโดย  " & mAuthName & "|ตำแหน่ง  " & mAuthPos & ";"
         Call .AddTable(strformat, "", strprint, mcol)
         
         strformat = "<100|;"
         strprint = "ตกลงซื้อ/จ้าง จากท่านซึ่งเป็นราคารวมภาษีมูลค่าเพิ่ม  ตลอดจนภาษีอากรอื่นๆ  และค่าใช้จ่ายทั้งปวงแล้ว  ตามรายการดังต่อไปนี้|;"
         Call .AddTable(strformat, "", strprint, mcol)
         Call DrawLineStrikethrough(630, 930, 400, 620, 160)
         
      Else
         strformat = "^100|;"
         Select Case mReqType
            Case F101_REQ_TYPE_REC_PAY, F101_REQ_TYPE_STOCK
               strprint = "รายละเอียดแสดงชนิดและจำนวนสิ่งของที่ต้องการแนบ ใบสั่งซื้อตกลงการจัดซื้อพัสดุ|;"
            Case Else
               strprint = "รายละเอียดแสดงชนิดและจำนวนสิ่งของที่ต้องการแนบ ใบสั่งจ้างตกลงการจัดซื้อพัสดุ|;"
         End Select
         Call .AddTable(strformat, "", strprint, mcol)
         
         strformat = "<100|;"
         If mPrintDate = "Y" Then 'แสดงวันที่จัดทำ พ.1-28
                strprint = "เลขที่  " & mF128No & "    ลงวันที่  " & ThaiLongDate(DateDMY2YMD(mF128Date)) & "|;"
         Else 'ไม่แสดงวันที่จัดทำ พ.1-28
                strprint = "เลขที่  " & mF128No & "    ลงวันที่  |;"
         End If
         
         Call .AddTable(strformat, "", strprint, mcol)
         strprint = "ใบเบิกเลขที่  " & mF102No & "|;"
         Call .AddTable(strformat, "", strprint, mcol)
         
      End If
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintReportHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintReportHeader", gErrhandler.LastErrMsg
End Sub

Private Sub PrintTableHeader()
On Error GoTo ErrHandle
   
   Dim strprint As String
   Dim strformat As String
   Dim dblStartY As Double
   
   With mVSP
      
      dblStartY = .currentY
      strformat = COLUMN_FORMAT
      Call DrawLineHorizonSpecial(mVSP, mcol, strformat, 1, 5)
      .TableBorder = tbColumns
      strprint = "ลำดับ|จำนวน|หน่วยนับ|รายการ|ราคา;"
      Call .AddTable(strformat, "", strprint, mcol)
      Call DrawLineHorizonSpecial(mVSP, mcol, strformat, 5, 5)
      
      strformat = COLUMN_FORMAT2
      strprint = "ที่||||หน่วยละ|รวม;"
      Call .AddTable(strformat, "", strprint, mcol)
      Call DrawLineHorizonSpecial(mVSP, mcol, strformat, 1, 6)
      
      Call DrawLineVerticalSpecial(mVSP, mcol, strformat, 1, dblStartY, .currentY)
      Call DrawLineVerticalSpecial(mVSP, mcol, strformat, 7, dblStartY, .currentY)
      
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintTableHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintTableHeader", gErrhandler.LastErrMsg
End Sub

Private Sub PrintTableDetail()
On Error GoTo ErrHandle

   Dim strformat As String
   Dim strprint As String
   Dim i As Integer
   Dim dblStartY As Double
   Dim lngTotalQuantity As Long
   Dim dblTextHeight As Double

   With mVSP

      .TableBorder = tbAll
      dblTextHeight = 0
      dblTextHeight = dblTextHeight + (mSignatureHeight * 2.75)

      strformat = DETAIL_FORMAT
      For i = 1 To mcArray.ItemCount
         strprint = mcArray(i, GCOL.C_SEQUENCE) & "|" _
                        & mcArray(i, GCOL.C_QUANTITY) & "|" _
                        & mcArray(i, GCOL.C_UNIT_SHORT_NAME) & "|" _
                        & ConcatOffMatDetail(mcArray(i, GCOL.C_OFFICE_MAT_CODE), mcArray(i, GCOL.C_OFFICE_MAT_NAME), mcArray(i, GCOL.C_OFFICE_MAT_MAKE_NAME), mcArray(i, GCOL.C_MADE_IN)) & "|" _
                        & mcArray(i, GCOL.C_Price) & "|" _
                        & mcArray(i, GCOL.C_TOTAL_PRICE) & ";"

         If mHaveAttachment And i + 1 > mcArray.ItemCount Then
            If Not CheckAttachmentHeight(strprint) Then
               .NewPage
            End If
         End If

         Call .AddTable(strformat, "", strprint, mcol, , , , , , True, , dblTextHeight)
      Next i

      .TableBorder = tbNone

   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintTableDetail")
   Err.Raise gErrhandler.LastErrNo, "PrintTableDetail", gErrhandler.LastErrMsg
End Sub

Private Sub PrintDetailSummary()
On Error GoTo ErrHandle
   
   Dim strformat As String
   Dim strprint As String
   Dim blnFontBold As Boolean
   
   With mVSP
      
      .TableBorder = tbAll
      
      strformat = "^6|>6|<8|>56|>11|>13;"
      strprint = "|||รวมเป็นเงินทั้งสิ้น||" & mTotalAmount & ";"
      Call .AddTable(strformat, "", strprint, mcol)
      strprint = "|||ราคาสินค้า||" & mTotalAmountNoVat & ";"
      Call .AddTable(strformat, "", strprint, mcol)
      strprint = "|||ภาษีมูลค่าเพิ่ม  " & mVatRate & "  %||" & mVatAmount & ";"
      Call .AddTable(strformat, "", strprint, mcol)
      strprint = "|||รวมทั้งสิ้น  " & Trim$(CStr(mcArray.ItemCount)) & "  จำนวน  " & mTotalQuantity & "  หน่วย" & Space$(10) & "รวมเป็นเงินทั้งสิ้น||" & mTotalAmount & ";"
      Call .AddTable(strformat, "", strprint, mcol)
      
      blnFontBold = .FontBold
      .FontBold = True
      strprint = "|||(" & ConvertBathtoString(CDbl(mTotalAmount)) & ")||;"
      Call .AddTable(strformat, "", strprint, mcol)
      .FontBold = blnFontBold
      
      .TableBorder = tbNone
      
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetailSummary")
   Err.Raise gErrhandler.LastErrNo, "PrintDetailSummary", gErrhandler.LastErrMsg
End Sub

Private Sub PrintAgreement()
On Error GoTo ErrHandle
   
   Dim strformat As String
   Dim strprint As String
   Dim dblTmpY As Double
   
   With mVSP
      
      strformat = "<100|^0;"
      strprint = "|;"
      Call .AddTable(strformat, "", strprint, mcol)
      strprint = "และมีข้อตกลงเกี่ยวกับการซื้อ/การจ้าง  ไว้ต่อกันดังนี้|;"
      Call .AddTable(strformat, "", strprint, mcol)
      Call DrawLineStrikethrough(1960, 2470, 1460, 1920, 160)
      
      dblTmpY = .currentY
      .FreeLine
      Call DrawLineStrikethrough(1380, 1930, 950, 1350, 160)
      .currentY = dblTmpY
      strprint = Space$(14) & "1. ผู้ขาย/ผู้รับจ้าง  ตกลงจะส่งมอบสิ่งของให้แก่ทางกรมทางหลวง  ณ " & mConsignLoc & "|;"
      Call .AddTable_MAdj(strformat, strprint, mcol, "0.95|")
      strprint = "ภายใน  " & mConsignPeriod & "  " & mConsignPeriodType & "  นับตั้งแต่วันถัดจากวันรับใบสั่ง|;"
      Call .AddTable(strformat, "", strprint, mcol)
      
      strprint = Space$(14) & "2. ถ้าผู้ขาย/ผู้รับจ้าง  ไม่ส่งของหรือส่งของไม่ถูกต้องครบถ้วน  ตามรายการและหรือเวลาที่กำหนดไว้ตามใบสั่ง  กรมทางหลวงมีสิทธิบอกเลิกใบสั่งนี้ทั้งหมด|;"
      Call .AddTable(strformat, "", strprint, mcol)
      Call DrawLineStrikethrough(1550, 2100, 1140, 1500, 160)
      strprint = "หรือแต่บางส่วนได้และผู้ขาย/ผู้รับจ้าง ยินยอมรับผิดชอบใช้ค่าเสียหายอันเกิดจากการที่ผู้ขาย/ผู้รับจ้าง  ผิดข้อตกลงตามใบสั่งและหรือราคาที่เพิ่มขึ้นจากราคาที่กำหนด|;"
      Call .AddTable(strformat, "", strprint, mcol)
      Call DrawLineStrikethrough(1870, 2410, 1460, 1820, 160)
      Call DrawLineStrikethrough(5825, 6370, 5420, 5780, 160)
      strprint = "ไว้ในข้อตกลงนี้  เนื่องจากการซื้อ/การจ้าง ใหม่ให้แก่กรมทางหลวงโดยสิ้นเชิง|;"
      Call .AddTable(strformat, "", strprint, mcol)
      Call DrawLineStrikethrough(2150, 2680, 1680, 2110, 160)
      
      strprint = Space$(14) & "3. ในกรณีผู้ขาย/ผู้รับจ้าง  ส่งของล่วงพ้นกำหนดก็ดี  หรือกรมทางหลวงใช้สิทธิบอกเลิกใบสั่ง  เมื่อพ้นกำหนดเวลาส่งของแล้วก็ดี  ผู้ขาย/ผู้รับจ้าง  ยินยอมให้|;"
      Call .AddTable(strformat, "", strprint, mcol)
      Call DrawLineStrikethrough(1840, 2370, 1420, 1800, 160)
      Call DrawLineStrikethrough(9190, 9730, 8780, 9150, 160)
      strprint = "กรมทางหลวงปรับเป็นรายวัน  ดังต่อไปนี้|;"
      Call .AddTable(strformat, "", strprint, mcol)
       
       Select Case mReqType
         Case F101_REQ_TYPE_REC_PAY, F101_REQ_TYPE_STOCK
            strprint = Space$(18) & "3.1 การซื้อ  ในอัตราร้อยละ  " & Format_Number(mFinePercent, 2) & "  ของราคาสิ่งของที่ยังไม่ได้รับมอบ|;"
            Call .AddTable(strformat, "", strprint, mcol)
            strprint = Space$(18) & "3.2 การจ้าง ในอัตราร้อยละ  --  ของค่างาน/ร้อยละ  --  ของค่างานที่ยังไม่ได้รับมอบ  แต่ต้องไม่ต่ำกว่าวันละ  100 บาท|;"
            Call .AddTable(strformat, "", strprint, mcol)
         Case Else
            strprint = Space$(18) & "3.1 การซื้อ  ในอัตราร้อยละ  --  ของราคาสิ่งของที่ยังไม่ได้รับมอบ|;"
            Call .AddTable(strformat, "", strprint, mcol)
            strprint = Space$(18) & "3.2 การจ้าง ในอัตราร้อยละ  " & Format_Number(mFinePerDay, 2) & "  ของค่างาน/ร้อยละ  " & mFinePercent & "  ของค่างานที่ยังไม่ได้รับมอบ  แต่ต้องไม่ต่ำกว่าวันละ  100 บาท|;"
            Call .AddTable(strformat, "", strprint, mcol)
       End Select
      
      strprint = "ทั้งนี้นับตั้งแต่วันถัดจากวันครบกำหนดจนถึงวันที่ผู้ขาย/ผู้รับจ้าง  ได้นำสิ่งของมาส่งให้แก่กรมทางหลวงจนถูกต้องครบถ้วนและหรือจนถึงวันที่กรมทางหลวงบอกเลิกใบสั่ง|;"
      Call .AddTable(strformat, "", strprint, mcol)
      Call DrawLineStrikethrough(3480, 4030, 3070, 3440, 160)
      
      strprint = Space$(14) & "4. ใบสั่งซื้อ/ใบสั่งจ้าง นี้ ทำขึ้นสองฉบับ  มีข้อความตรงกัน ผู้ซื้อ/ผู้ว่าจ้าง เก็บไว้ 1 ฉบับ  และผู้ขาย/ผู้รับจ้าง เก็บไว้ 1 ฉบับ|;"
      Call .AddTable(strformat, "", strprint, mcol)
      Call DrawLineStrikethrough(1550, 2140, 980, 1500, 160)
      Call DrawLineStrikethrough(4780, 5310, 4450, 4750, 160)
      Call DrawLineStrikethrough(6990, 7530, 6570, 6940, 160)
      
      strformat = "^60|^35|^5;"
      strprint = "||;"
      Call .AddTable(strformat, "", strprint, mcol)
      strprint = "|ได้รับใบสั่งวันที่...........................................................|;"
      Call .AddTable(strformat, "", strprint, mcol)
      
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintAgreement")
   Err.Raise gErrhandler.LastErrNo, "PrintAgreement", gErrhandler.LastErrMsg
End Sub

Private Sub PrintSignature()
On Error GoTo ErrHandle
   Dim strformat As String
   Dim strprint As String
   Dim tbBorder As Long
   
   With mVSP
      tbBorder = .TableBorder
      .TableBorder = tbNone
      .currentY = .PageHeight - .MarginBottom - mSignatureHeight
      
      strformat = "^45|^10|^45;"
      strprint = "(ลงนาม)...........................................................ผู้ซื้อ/ผู้ว่าจ้าง||(ลงนาม)...........................................................ผู้ขาย/ผู้รับจ้าง"
      Call .AddTable(strformat, "", strprint, mcol)

      Call DrawLineStrikethrough(3465 + 250, 3970 + 250, 3130, 3420, 160)
      Call DrawLineStrikethrough(9990 - 300, 10510 - 300, 9560, 9940, 160)
      
      strprint = "( " & mAuthName & " )||(...........................................................);"
      Call .AddTable(strformat, "", strprint, mcol)
      
      strprint = mAuthPos & "||;"
      Call .AddTable(strformat, "", strprint, mcol)
      .TableBorder = tbBorder
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintSignature")
   Err.Raise gErrhandler.LastErrNo, "PrintSignature", gErrhandler.LastErrMsg
End Sub

Private Function CheckReportHeight() As Boolean
On Error GoTo ErrHandle
   
   Dim strformat As String
   Dim strprint As String
   Dim i As Integer
   Dim dblTextHeight As Double
   Dim blnFontBold As Boolean
   
   CheckReportHeight = False
   
   With mVSP
   
      dblTextHeight = 0
      mTotalQuantity = 0
      
      strformat = DETAIL_FORMAT
      
      ' รายการซื้อ/จ้าง
      If Len(mDesc1) <> 0 Then
         strprint = "|||" & mDesc1 & "||;"
         Call CalTable(mVSP, mcol, strformat, strprint, dblTextHeight)
      End If
      
      If Len(mDesc2) <> 0 Then
         strprint = "|||" & mDesc2 & "||;"
         Call CalTable(mVSP, mcol, strformat, strprint, dblTextHeight)
      End If
      
      For i = 1 To mcArray.ItemCount
         strprint = mcArray(i, GCOL.C_SEQUENCE) & "|" _
                        & mcArray(i, GCOL.C_QUANTITY) & "|" _
                        & mcArray(i, GCOL.C_UNIT_SHORT_NAME) & "|" _
                        & ConcatOffMatDetail(mcArray(i, GCOL.C_OFFICE_MAT_CODE), mcArray(i, GCOL.C_OFFICE_MAT_NAME), mcArray(i, GCOL.C_OFFICE_MAT_MAKE_NAME), mcArray(i, GCOL.C_MADE_IN)) & "|" _
                        & mcArray(i, GCOL.C_Price) & "|" _
                        & mcArray(i, GCOL.C_TOTAL_PRICE) & ";"
         Call CalTable(mVSP, mcol, strformat, strprint, dblTextHeight)
         mTotalQuantity = mTotalQuantity + CLng(mcArray(i, GCOL.C_QUANTITY))
      Next i
      
      strformat = "^6|>6|<8|>56|>11|>13;"
      strprint = "|||รวมเป็นเงินทั้งสิ้น||" & mTotalAmount & ";"
      Call CalTable(mVSP, mcol, strformat, strprint, dblTextHeight)
      strprint = "|||ราคาสินค้า||" & mTotalAmountNoVat & ";"
      Call CalTable(mVSP, mcol, strformat, strprint, dblTextHeight)
      strprint = "|||ภาษีมูลค่าเพิ่ม  " & mVatRate & "  %||" & mVatAmount & ";"
      Call CalTable(mVSP, mcol, strformat, strprint, dblTextHeight)
      strprint = "|||รวมทั้งสิ้น  " & Trim$(CStr(mcArray.ItemCount)) & "  จำนวน  " & mTotalQuantity & "  หน่วย" & Space$(10) & "รวมเป็นเงินทั้งสิ้น||" & mTotalAmount & ";"
      Call CalTable(mVSP, mcol, strformat, strprint, dblTextHeight)
      
      blnFontBold = .FontBold
      .FontBold = True
      strprint = "|||(" & ConvertBathtoString(CDbl(mTotalAmount)) & ")||;"
      Call CalTable(mVSP, mcol, strformat, strprint, dblTextHeight)
      .FontBold = blnFontBold
      
      If Len(mRemark1) <> 0 Then
         strprint = "|||" & mRemark1 & "||;"
         Call CalTable(mVSP, mcol, strformat, strprint, dblTextHeight)
      End If
      
      If Len(mRemark2) <> 0 Then
         strprint = "|||" & mRemark2 & "||;"
         Call CalTable(mVSP, mcol, strformat, strprint, dblTextHeight)
      End If
      
      If Len(mRemark3) <> 0 Then
         strprint = "|||" & mRemark3 & "||;"
         Call CalTable(mVSP, mcol, strformat, strprint, dblTextHeight)
      End If
      
      If Len(mRemark4) <> 0 Then
         strprint = "|||" & mRemark4 & "||;"
         Call CalTable(mVSP, mcol, strformat, strprint, dblTextHeight)
      End If
      
      If Len(mRemark5) <> 0 Then
         strprint = "|||" & mRemark5 & "||;"
         Call CalTable(mVSP, mcol, strformat, strprint, dblTextHeight)
      End If
      
      ' ข้อตกลงการซื้อ/จ้าง
      strformat = "<100|^0;"
      strprint = "|;"
      Call CalTable(mVSP, mcol, strformat, strprint, dblTextHeight)
      strprint = "และมีข้อตกลงเกี่ยวกับการซื้อ/การจ้าง  ไว้ต่อกันดังนี้|;"
      Call CalTable(mVSP, mcol, strformat, strprint, dblTextHeight)
      
      strprint = Space$(14) & "1. ผู้ขาย/ผู้รับจ้าง  ตกลงจะส่งมอบสิ่งของให้แก่ทางกรมทางหลวง  ณ " & mConsignLoc & "|;"
      Call CalTable(mVSP, mcol, strformat, strprint, dblTextHeight)
      strprint = "ภายใน  " & mConsignPeriod & "  " & mConsignPeriodType & "  นับตั้งแต่วันถัดจากวันรับใบสั่ง|;"
      Call CalTable(mVSP, mcol, strformat, strprint, dblTextHeight)
      
      strprint = Space$(14) & "2. ถ้าผู้ขาย/ผู้รับจ้าง  ไม่ส่งของหรือส่งของไม่ถูกต้องครบถ้วน  ตามรายการและหรือเวลาที่กำหนดไว้ตามใบสั่ง  กรมทางหลวงมีสิทธิบอกเลิกใบสั่งนี้ทั้งหมด|;"
      Call CalTable(mVSP, mcol, strformat, strprint, dblTextHeight)
      strprint = "หรือแต่บางส่วนได้และผู้ขาย/ผู้รับจ้าง ยินยอมรับผิดชอบใช้ค่าเสียหายอันเกิดจากการที่ผู้ขาย/ผู้รับจ้าง  ผิดข้อตกลงตามใบสั่งและหรือราคาที่เพิ่มขึ้นจากราคาที่กำหนด|;"
      Call CalTable(mVSP, mcol, strformat, strprint, dblTextHeight)
      strprint = "ไว้ในข้อตกลงนี้  เนื่องจากการซื้อ/การจ้าง ใหม่ให้แก่กรมทางหลวงโดยสิ้นเชิง|;"
      Call CalTable(mVSP, mcol, strformat, strprint, dblTextHeight)
      
      strprint = Space$(14) & "3. ในกรณีผู้ขาย/ผู้รับจ้าง  ส่งของล่วงพ้นกำหนดก็ดี  หรือกรมทางหลวงใช้สิทธิบอกเลิกใบสั่ง  เมื่อพ้นกำหนดเวลาส่งของแล้วก็ดี  ผู้ขาย/ผู้รับจ้าง  ยินยอมให้|;"
      Call CalTable(mVSP, mcol, strformat, strprint, dblTextHeight)
      strprint = "กรมทางหลวงปรับเป็นรายวัน  ดังต่อไปนี้|;"
      Call CalTable(mVSP, mcol, strformat, strprint, dblTextHeight)
       
       Select Case mReqType
         Case F101_REQ_TYPE_REC_PAY, F101_REQ_TYPE_STOCK
            strprint = Space$(18) & "3.1 การซื้อ  ในอัตราร้อยละ  " & mFinePercent & "  ของราคาสิ่งของที่ยังไม่ได้รับมอบ|;"
            Call CalTable(mVSP, mcol, strformat, strprint, dblTextHeight)
            strprint = Space$(18) & "3.2 การจ้าง ในอัตราวันละ  --  บาทของค่างาน/ร้อยละ  --  ของค่างานที่ยังไม่ได้รับมอบ  แต่ต้องไม่ต่ำกว่าวันละ  100 บาท|;"
            Call CalTable(mVSP, mcol, strformat, strprint, dblTextHeight)
         Case Else
            strprint = Space$(18) & "3.1 การซื้อ  ในอัตราร้อยละ  --  ของราคาสิ่งของที่ยังไม่ได้รับมอบ|;"
            Call CalTable(mVSP, mcol, strformat, strprint, dblTextHeight)
            strprint = Space$(18) & "3.2 การจ้าง ในอัตราวันละ  " & mFinePerDay & "  บาทของค่างาน/ร้อยละ  " & mFinePercent & "  ของค่างานที่ยังไม่ได้รับมอบ  แต่ต้องไม่ต่ำกว่าวันละ  100 บาท|;"
            Call CalTable(mVSP, mcol, strformat, strprint, dblTextHeight)
       End Select
      
      strprint = "ทั้งนี้นับตั้งแต่วันถัดจากวันครบกำหนดจนถึงวันที่ผู้ขาย/ผู้รับจ้าง  ได้นำสิ่งของมาส่งให้แก่กรมทางหลวงจนถูกต้องครบถ้วนและหรือจนถึงวันที่กรมทางหลวงบอกเลิกใบสั่ง|;"
      Call CalTable(mVSP, mcol, strformat, strprint, dblTextHeight)
      
      strprint = Space$(14) & "4. ใบสั่งซื้อ/ใบสั่งจ้าง นี้ ทำขึ้นสองฉบับ  มีข้อความตรงกัน ผู้ซื้อ/ผู้ว่าจ้าง เก็บไว้ 1 ฉบับ  และผู้ขาย/ผู้รับจ้าง เก็บไว้ 1 ฉบับ|;"
      Call CalTable(mVSP, mcol, strformat, strprint, dblTextHeight)
      
      strformat = "^60|^35|^5;"
      strprint = "|||;"
      Call CalTable(mVSP, mcol, strformat, strprint, dblTextHeight)
      strprint = "|ได้รับใบสั่งวันที่...........................................................|;"
      Call CalTable(mVSP, mcol, strformat, strprint, dblTextHeight)
      strprint = "|||;"
      Call CalTable(mVSP, mcol, strformat, strprint, dblTextHeight)
      
      ' ลงนามส่วนท้าย
      dblTextHeight = dblTextHeight + mSignatureHeight
      
      If Not CheckNotExceedPage(mVSP, dblTextHeight) Then
         GoTo BEFORE_EXIT
      End If
   End With
   
   CheckReportHeight = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalculateText")
   Err.Raise gErrhandler.LastErrNo, "CalculateText", gErrhandler.LastErrMsg
End Function

Private Function CheckAttachmentHeight(pPrint As String) As Boolean
On Error GoTo ErrHandle
   
   Dim strformat As String
   Dim strprint As String
   Dim blnFontBold As Boolean
   Dim dblTextHeight As Double
   
   CheckAttachmentHeight = False
   
   With mVSP
      
      dblTextHeight = 0
      
      strformat = DETAIL_FORMAT
      strprint = pPrint
      Call CalTable(mVSP, mcol, strformat, strprint, dblTextHeight)
      
      strformat = "^6|>6|<8|>56|>11|>13;"
      strprint = "|||รวมเป็นเงินทั้งสิ้น||" & mTotalAmount & ";"
      Call CalTable(mVSP, mcol, strformat, strprint, dblTextHeight)
      strprint = "|||ราคาสินค้า||" & mTotalAmountNoVat & ";"
      Call CalTable(mVSP, mcol, strformat, strprint, dblTextHeight)
      strprint = "|||ภาษีมูลค่าเพิ่ม  " & mVatRate & "  %||" & mVatAmount & ";"
      Call CalTable(mVSP, mcol, strformat, strprint, dblTextHeight)
      strprint = "|||รวมทั้งสิ้น  " & Trim$(CStr(mcArray.ItemCount)) & "  จำนวน  " & mTotalQuantity & "  หน่วย" & Space$(10) & "รวมเป็นเงินทั้งสิ้น||" & mTotalAmount & ";"
      Call CalTable(mVSP, mcol, strformat, strprint, dblTextHeight)
      
      blnFontBold = .FontBold
      .FontBold = True
      strprint = "|||(" & ConvertBathtoString(CDbl(mTotalAmount)) & ")||;"
      Call CalTable(mVSP, mcol, strformat, strprint, dblTextHeight)
      .FontBold = blnFontBold
      
      strprint = "|||||;"
      Call CalTable(mVSP, mcol, strformat, strprint, dblTextHeight)
      
      dblTextHeight = dblTextHeight + mSignatureHeight
      
      If Not CheckNotExceedPage(mVSP, dblTextHeight) Then
         GoTo BEFORE_EXIT
      End If
   End With
   
   CheckAttachmentHeight = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckAttachmentHeight")
   Err.Raise gErrhandler.LastErrNo, "CheckAttachmentHeight", gErrhandler.LastErrMsg
End Function

Private Function CalculateSignatureHeight() As Double
On Error GoTo ErrHandle
   
   Dim strformat As String
   Dim strprint As String
   Dim dblTextHeight As Double
   
   dblTextHeight = 0
   
   strformat = "^45|^10|^45;"
   strprint = "(ลงนาม)...........................................................ผู้ซื้อ/ผู้ว่าจ้าง||(ลงนาม)...........................................................ผู้ขาย/ผู้รับจ้าง"
   Call CalTable(mVSP, mcol, strformat, strprint, dblTextHeight)
   
   strprint = "( " & mAuthName & " )||(...........................................................);"
   Call CalTable(mVSP, mcol, strformat, strprint, dblTextHeight)
   
   strprint = mAuthPos & "||;"
   Call CalTable(mVSP, mcol, strformat, strprint, dblTextHeight)
   
   CalculateSignatureHeight = dblTextHeight
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalculateSignatureHeight")
   Err.Raise gErrhandler.LastErrNo, "CalculateSignatureHeight", gErrhandler.LastErrMsg
End Function

Private Sub DrawLineStrikethrough(x1_1 As Double, x1_2 As Double, x2_1 As Double, x2_2 As Double, adjustY As Double)
On Error GoTo ErrHandle
   
   Dim intPenWidth As Integer
   
   With mVSP
      
      intPenWidth = .PenWidth
      .PenWidth = 10
      
      Select Case mReqType
         Case F101_REQ_TYPE_REC_PAY, F101_REQ_TYPE_STOCK
            Call .DrawLine(.MarginLeft + x1_1, .currentY - adjustY, .MarginLeft + x1_2, .currentY - adjustY)
            
         Case Else
            Call .DrawLine(.MarginLeft + x2_1, .currentY - adjustY, .MarginLeft + x2_2, .currentY - adjustY)
                       
      End Select
      
      .PenWidth = intPenWidth
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DrawLineStrikethrough")
   Err.Raise gErrhandler.LastErrNo, "DrawLineStrikethrough", gErrhandler.LastErrMsg
End Sub
