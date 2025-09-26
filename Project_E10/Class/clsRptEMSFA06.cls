VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSFA06"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "clsRptEMSFA06"
Private Const SCREEN_ID = "EMSFA06"
Private Const TITLE_NAME = "แบบใบตรวจรับพัสดุ"

Private Enum GCOL
   C_F102_NO
   C_F102_DATE
   C_COUNT
End Enum

Private Const CHECKBOX_YES As String = "þ"
Private Const CHECKBOX_NO As String = "o"

Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mCArray As CgrdArray
Private mCol() As Long

Private mF128ID As String
Private mF1281No As String
Private mF1281Date As String
Private mF128No As String
Private mF128Date As String
Private mF102Desc As String
Private mReqType As String
Private mProcureMethod As String
Private mOfficeMatType As String
Private mSupplierName As String
Private mExpireDate As String
Private mConsignLoc As String
Private mFineFlag As String
Private mConsigneeName As String
Private mConsigneePos As String
Private mConsigneeDate As String
Private mCommittee1Name As String
Private mCommittee1Pos As String
Private mCommittee1Res As String
Private mCommittee2Name As String
Private mCommittee2Pos As String
Private mCommittee2Res As String
Private mCommittee3Name As String
Private mCommittee3Pos As String
Private mCommittee3Res As String
Private mBudgetYear As String
Private mPlanName As String
Private mPlanCode As String
Private mFundCode As String
Private mMoneyCode As String
Private mActName As String
Private mActCode As String
Private mBudgetName As String
Private mBudgetCode As String
Private mFundReserveNo As String
Private mAmount As String
Private mGFNo As String
Private mGFDate As String
Private mPONo As String


' ========== PROPERTY =========='

Public Property Let P_F128_ID(value As String)
   mF128ID = value
End Property

Public Property Set P_VSP(value As SVSP)
   Set mVSP = value
End Property


' ========== CLASS EVENT ========== '

Private Sub Class_Initialize()
On Error GoTo ErrHandle
   
   Set mCArray = New CgrdArray
   Call mCArray.init(GCOL.C_COUNT)
   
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


' ========== VSP EVENT ========== '

Private Sub mVSP_EndPage()
On Error GoTo ErrHandle
   
   Dim strFormat As String
   Dim strPrint As String
   
   With mVSP
      
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle
   
   Dim strFormat As String
   Dim strPrint As String
   Dim blnFontBold As Boolean
   Dim intFontSize As Integer
   Dim tbsTableBorder As TableBorderSettings
   
   With mVSP
      
      blnFontBold = .FontBold
      intFontSize = .FontSize
      tbsTableBorder = .TableBorder
      
      If .CurrentPage = 1 Then
         Call PrintReportHeader
      End If
      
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

Private Function DecodeReqType(value As String) As String
On Error GoTo ErrHandle
   
   Select Case value
      Case F101_REQ_TYPE_REC_PAY
         DecodeReqType = F128_REQ_TYPE_REC_PAY_DESC
      Case F101_REQ_TYPE_STOCK
         DecodeReqType = F128_REQ_TYPE_STOCK_DESC
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeReqType")
   Err.Raise gErrhandler.LastErrNo, "DecodeReqType", gErrhandler.LastErrMsg
End Function

Private Function DecodeProcureMethod(value As String) As String
On Error GoTo ErrHandle
   
   Select Case value
      Case PROCURE_METHOD_DEAL
         DecodeProcureMethod = PROCURE_METHOD_DEAL_DESC
      Case PROCURE_METHOD_QUATATION
         DecodeProcureMethod = PROCURE_METHOD_QUATATION_DESC
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeProcureMethod")
   Err.Raise gErrhandler.LastErrNo, "DecodeProcureMethod", gErrhandler.LastErrMsg
End Function

Private Function DecodeCommitteeRes(value As String) As String
On Error GoTo ErrHandle
   
   Select Case value
      Case COMMITTEE_RES_A
         DecodeCommitteeRes = COMMITTEE_RES_A_DESC
      Case COMMITTEE_RES_B
         DecodeCommitteeRes = COMMITTEE_RES_B_DESC
      Case COMMITTEE_RES_C
         DecodeCommitteeRes = COMMITTEE_RES_C_DESC
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeCommittee3Res")
   Err.Raise gErrhandler.LastErrNo, "DecodeCommittee3Res", gErrhandler.LastErrMsg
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
   
   Dim strOrgID As String
   Dim strF128ID As String
   
   GetData = False
   
   strServiceName = "E10_GetF128_1"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strOrgID = gUser.ORG_ID
   strF128ID = mF128ID
   
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "F128_ID", strF128ID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg) Then
      GoTo BEFORE_EXIT
   End If
   
   mF128ID = SASDGetValue(gSaSc, lngSout, "F128_ID")
   mF1281No = SASDGetValue(gSaSc, lngSout, "F128_1_NO")
   mF1281Date = ThaiDate(SASDGetValue(gSaSc, lngSout, "F128_1_DATE"))
   mF128No = SASDGetValue(gSaSc, lngSout, "F128_NO")
   mF128Date = ThaiShortDate(SASDGetValue(gSaSc, lngSout, "F128_DATE"))
   
   lngRowCount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
   lngColCount = val(SASDGetValue(gSaSc, lngSout, "COL_COUNT"))
   ReDim strData(GCOL.C_COUNT) As String
   
   For i = 0 To lngRowCount - 1
      strData(GCOL.C_F102_NO) = SASDGetValue_Array(gSaSc, lngSout, "F102_NO", i)
      strData(GCOL.C_F102_DATE) = ThaiShortDate(SASDGetValue_Array(gSaSc, lngSout, "F102_DATE", i))
      
      If Not mCArray.Add(strData) Then
         GoTo BEFORE_EXIT
      End If
   Next i
   
   mReqType = DecodeReqType(SASDGetValue(gSaSc, lngSout, "REQ_TYPE"))
'   mProcureMethod = DecodeProcureMethod(SASDGetValue(gSaSc, lngSout, "PROCURE_METHOD"))
   mProcureMethod = SASDGetValue(gSaSc, lngSout, "PROCURE_METHOD_DESC")
   mSupplierName = SASDGetValue(gSaSc, lngSout, "SUPPLIER_NAME")
   mOfficeMatType = SASDGetValue(gSaSc, lngSout, "OFFICE_MAT_TYPE")
   mExpireDate = ThaiShortDate(SASDGetValue(gSaSc, lngSout, "EXPIRE_DATE"))
   mConsignLoc = SASDGetValue(gSaSc, lngSout, "CONSIGN_LOC")
   
   mFineFlag = SASDGetValue(gSaSc, lngSout, "FINE_FLAG")
   mConsigneeName = SASDGetValue(gSaSc, lngSout, "CONSIGNEE_NAME")
   mConsigneePos = SASDGetValue(gSaSc, lngSout, "CONSIGNEE_POS")
   mConsigneeDate = ThaiDate(SASDGetValue(gSaSc, lngSout, "CONSIGNEE_DATE"))
   
   mCommittee1Name = SASDGetValue(gSaSc, lngSout, "COMMITTEE1_NAME")
   mCommittee1Pos = SASDGetValue(gSaSc, lngSout, "COMMITTEE1_POS")
   mCommittee1Res = DecodeCommitteeRes(SASDGetValue(gSaSc, lngSout, "COMMITTEE1_RES"))
   mCommittee2Name = SASDGetValue(gSaSc, lngSout, "COMMITTEE2_NAME")
   mCommittee2Pos = SASDGetValue(gSaSc, lngSout, "COMMITTEE2_POS")
   mCommittee2Res = DecodeCommitteeRes(SASDGetValue(gSaSc, lngSout, "COMMITTEE2_RES"))
   mCommittee3Name = SASDGetValue(gSaSc, lngSout, "COMMITTEE3_NAME")
   mCommittee3Pos = SASDGetValue(gSaSc, lngSout, "COMMITTEE3_POS")
   mCommittee3Res = DecodeCommitteeRes(SASDGetValue(gSaSc, lngSout, "COMMITTEE3_RES"))
   
   mBudgetYear = SASDGetValue(gSaSc, lngSout, "BUDGET_YEAR")
   mPlanName = SASDGetValue(gSaSc, lngSout, "PLAN_NAME")
   mPlanCode = SASDGetValue(gSaSc, lngSout, "PLAN_CODE")
   mFundCode = SASDGetValue(gSaSc, lngSout, "FUND_CODE")
   mMoneyCode = SASDGetValue(gSaSc, lngSout, "MONEY_CODE")
   mActName = SASDGetValue(gSaSc, lngSout, "ACT_NAME")
   mActCode = SASDGetValue(gSaSc, lngSout, "ACT_CODE")
   mBudgetName = SASDGetValue(gSaSc, lngSout, "BUDGET_NAME")
   mBudgetCode = SASDGetValue(gSaSc, lngSout, "BUDGET_CODE")
   mFundReserveNo = SASDGetValue(gSaSc, lngSout, "FUND_RESERVE_NO")
   mAmount = Format_Number(SASDGetValue(gSaSc, lngSout, "AMOUNT"))
   mGFNo = SASDGetValue(gSaSc, lngSout, "GF_NO")
   mGFDate = ThaiDate(SASDGetValue(gSaSc, lngSout, "GF_DATE"))
   mPONo = SASDGetValue(gSaSc, lngSout, "PO_NO")
   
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
   
   Dim strFormat As String
   Dim strPrint As String
   Dim i As Integer
   Dim lngLineCount As Long
   Dim strRetData() As String
   Dim strTmp As String
   Dim dblStartY As Double
   Dim dblStartY2 As Double
   Dim strBdYear As String

   Operate = False
   
   With mVSP
      If Not GetData() Then
         GoTo BEFORE_EXIT
      End If
      
      .MarginTop = G_MARGINTOP
      .MarginBottom = 500
      .MarginLeft = 500
      .MarginRight = 500
      .Orientation = orPortrait
      
      .FontName = G_FONTNAMEDETAIL
      .FontSize = 14
      .FontBold = G_FONTBOLDDETAIL
      
      .StartDoc (True)
      
         strFormat = "<60|<40;"
         strPrint = "1.  สัญญา/ใบสั่งซื้อ/ใบสั่งจ้างเลขที่  " & mF128No & "|ลงวันที่  " & mF128Date & ";"
         Call .AddTable(strFormat, "", strPrint, mCol)
         
         'strFormat = "<45|<55;"
         strFormat = "<45|<20|<35;"
         strPrint = "2.  " & mReqType & "  โดยวิธี  " & mProcureMethod & "|ประเภท  " & mOfficeMatType & "|" & "ผู้ขาย/ผู้รับจ้าง  " & mSupplierName & ";"
         'Call .AddTable(strFormat, "", strPrint, mCol)
         Call .AddTable_MAdj(strFormat, strPrint, mCol, "0.92|0.92|0.92")
         lngLineCount = 0
         strFormat = "<100|;"
         strPrint = "3.  ใบเบิก  "
         For i = 1 To mCArray.ItemCount
            If i <> 1 Then strPrint = strPrint & ", "
            strTmp = strPrint & "เลขที่ " & mCArray(i, GCOL.C_F102_NO) & " ลงวันที่ " & mCArray(i, GCOL.C_F102_DATE) & "|;"
            Call CalText(mVSP, strFormat, strTmp, 1, strRetData)
            If UBound(strRetData) > lngLineCount Then
               strPrint = strPrint & vbCrLf
               lngLineCount = lngLineCount + 1
            End If
            
            strPrint = strPrint & "เลขที่ " & mCArray(i, GCOL.C_F102_NO) & " ลงวันที่ " & mCArray(i, GCOL.C_F102_DATE)
         Next i
         
         strPrint = strPrint & "|;"
         Call .AddTable(strFormat, "", strPrint, mCol)
      
         strPrint = "4.  วันสิ้นสุดการส่งมอบพัสดุ/งาน  " & mExpireDate & "|;"
         Call .AddTable(strFormat, "", strPrint, mCol)
         strPrint = "5.  ตรวจรับแล้วส่งพัสดุไปที่  " & mConsignLoc & "|;"
         Call .AddTable(strFormat, "", strPrint, mCol)
         
         
         ' ส่วนที่ 1
         strFormat = "<100|;"
         strPrint = "ส่วนที่ 1.  สำหรับคณะกรรมการตรวจรับพัสดุ|;"
         .StartTable
         Call .AddTable(strFormat, "", strPrint, mCol)
         Call .TableCell(True, tcFontBold, 1, 1)
         Call .TableCell(16, tcFontSize, 1, 1)
         .EndTable
         
         dblStartY = .currentY
         
         Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 1, 1)
         strPrint = Space$(14) & "คณะกรรมการตรวจรับพัสดุได้ทำการตรวจรับพัสดุที่จัดซื้อ/จัดจ้าง  ตามสัญญา / ใบสั่งซื้อ/จ้าง  ข้างต้น  ไว้ถูกต้องครบถ้วนแล้ว|;"
         Call .AddTable(strFormat, "", strPrint, mCol)
         
         strFormat = "^28|^2|<35|^2|<33;"
         Select Case mFineFlag
            Case FLAG_Y
               strPrint = "|" & CHECKBOX_YES & "|มีค่าปรับ|" & CHECKBOX_NO & "|ไม่มีค่าปรับ;"
            Case FLAG_N
               strPrint = "|" & CHECKBOX_NO & "|มีค่าปรับ|" & CHECKBOX_YES & "|ไม่มีค่าปรับ;"
         End Select
         .StartTable
         Call .AddTable(strFormat, "", strPrint, mCol)
         Call .TableCell("Wingdings", tcFontName, 1, 2)
         Call .TableCell("Wingdings", tcFontName, 1, 4)
         .EndTable
         
         strFormat = "^100|;"
         If Len(mConsigneeDate) <> 0 Then
            strPrint = "ตรวจรับเมื่อวันที่  " & Left$(mConsigneeDate, 2) & "  เดือน  " & LongMonthTH(Mid$(mConsigneeDate, 4, 2)) & "  พ.ศ.  " & Right$(mConsigneeDate, 4) & "|;"
         Else
            strPrint = "ตรวจรับเมื่อวันที่ ..........  เดือน ...............................  พ.ศ. .................|;"
         End If
         Call .AddTable(strFormat, "", strPrint, mCol)
         
         .FreeLine
         strPrint = "ลงนาม ................................................................ " & mCommittee1Res & "|;"
         Call .AddTable(strFormat, "", strPrint, mCol)
         
         If mCommittee1Name = "" Then
            mCommittee1Name = "......................................................"
         End If
         If mCommittee2Name = "" Then
            mCommittee2Name = "......................................................"
         End If
         If mCommittee3Name = "" Then
            mCommittee3Name = "......................................................"
         End If
         If mCommittee1Pos = "" Then
            mCommittee1Pos = "......................................................................"
         End If
         If mCommittee2Pos = "" Then
            mCommittee2Pos = "......................................................................"
         End If
         If mCommittee3Pos = "" Then
            mCommittee3Pos = "......................................................................"
         End If
         If mBudgetYear = "" Then
            mBudgetYear = "..................."
         End If
         
         strPrint = "( " & mCommittee1Name & " )  ตำแหน่ง  " & mCommittee1Pos & "|;"
         Call .AddTable(strFormat, "", strPrint, mCol)
         
         .FreeLine
         
         strFormat = "^50|^50;"
         strPrint = "ลงนาม  ................................................................... กรรมการ|" & "ลงนาม  ................................................................... กรรมการ;"
         Call .AddTable(strFormat, "", strPrint, mCol)
         strPrint = "( " & mCommittee2Name & " )|( " & mCommittee3Name & " );"
         Call .AddTable(strFormat, "", strPrint, mCol)
         strPrint = "ตำแหน่ง  " & mCommittee2Pos & "|ตำแหน่ง  " & mCommittee3Pos & ";"
         Call .AddTable(strFormat, "", strPrint, mCol)
         
         .FreeLine
         Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 1, 2)
         Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 1, dblStartY, .currentY)
         Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 3, dblStartY, .currentY)
         .FreeLine
         
         
         ' ส่วนที่ 2
'         If Not CheckReportHeight Then
'            .NewPage
'         End If
         
         strFormat = "<100|;"
         strPrint = "ส่วนที่ 2.  สำหรับเจ้าหน้าที่พัสดุ|;"
         .StartTable
         Call .AddTable(strFormat, "", strPrint, mCol)
         Call .TableCell(True, tcFontBold, 1, 1)
         Call .TableCell(16, tcFontSize, 1, 1)
         .EndTable
         
         dblStartY = .currentY
         
         Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 1, 1)
         
         .TableBorder = tbAll
         strFormat = "^4|^30|^4|^62;"
         strPrint = "ก.|สำหรับเจ้าหน้าที่หน่วยงานผู้รับพัสดุ|ข.|สำหรับเจ้าหน้าที่หน่วยงานผู้ทำสัญญา;"
         Call .AddTable(strFormat, "", strPrint, mCol)
         
         .TableBorder = tbNone
         strFormat = "<34|^66;"
         strPrint = "|ปีงบประมาณ  " & mBudgetYear & ";"
         Call .AddTable(strFormat, "", strPrint, mCol)
         Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 2, 2)
         
         dblStartY2 = .currentY
         
         strFormat = "<34|^45|^21;"
         strPrint = Space$(14) & "ข้าพเจ้า  ได้รับพัสดุ / งานจ้าง  ที่|รายการ|รหัส;"
         Call .AddTable(strFormat, "", strPrint, mCol)
         Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 2, 3)
         
         If Len(mPlanName) = 0 Then
            mPlanName = strDup(80, ".")
         End If
         If Len(mPlanCode) = 0 Then
            mPlanCode = strDup(20, ".")
         End If
         
         strFormat = "<34|<45|^21;"
         strPrint = Space$(3) & "คณะกรรมการตรวจรับพัสดุตามส่วนที่  1" & vbCrLf & Space$(3) & "ไว้ถูกต้องครบถ้วนแล้ว|แผนงาน  " & mPlanName & "|" & mPlanCode & ";"
         Call .AddTable_MAdj(strFormat, strPrint, mCol, "|0.95|")
         
         If Len(mFundCode) = 0 Then
            mFundCode = strDup(20, ".")
         End If
         
         strPrint = "|รหัสศูนย์ต้นทุน|" & mFundCode & ";"
         Call .AddTable(strFormat, "", strPrint, mCol)
         
         If Len(mMoneyCode) = 0 Then
            mMoneyCode = strDup(20, ".")
         End If
         
         strPrint = "|รหัสแหล่งของเงิน|" & mMoneyCode & ";"
         Call .AddTable(strFormat, "", strPrint, mCol)
         
         strPrint = "(ลงนาม)......................................................|รายการผูกพันงบประมาณ |;"
         Call .AddTable(strFormat, "", strPrint, mCol)
         
         If Len(mConsigneeName) = 0 Then
            mConsigneeName = strDup(50, ".")
         End If
         If Len(mActName) = 0 Then
            mActName = strDup(69, ".")
         End If
         If Len(mActCode) = 0 Then
            mActCode = strDup(20, ".")
         End If
         
         strFormat = "^34|<45|^21;"
         strPrint = "( " & mConsigneeName & " )|รหัสกิจกรรมหลัก  " & mActName & "|" & mActCode & ";"
         Call .AddTable_MAdj(strFormat, strPrint, mCol, "|0.95|")
         
         If Len(mConsigneePos) = 0 Then
            mConsigneePos = strDup(40, ".")
         End If
         If Len(mBudgetName) = 0 Then
            mBudgetName = strDup(70, ".")
         End If
         If Len(mBudgetCode) = 0 Then
            mBudgetCode = strDup(20, ".")
         End If
         
         strPrint = "ตำแหน่ง  " & mConsigneePos & "|รหัสงบประมาณ  " & mBudgetName & "|" & mBudgetCode & ";"
         Call .AddTable_MAdj(strFormat, strPrint, mCol, "0.95|0.95|")
         
         If Len(mFundReserveNo) = 0 Then
            mFundReserveNo = strDup(20, ".")
         End If
         If Len(mConsigneeDate) <> 0 Then
            strPrint = "วันที่ " & Left$(mConsigneeDate, 2) & "  เดือน " & LongMonthTH(Mid$(mConsigneeDate, 4, 2)) & "  พ.ศ. " & Right$(mConsigneeDate, 4) & "|เลขที่เอกสารสำรองเงิน|" & mFundReserveNo & ";"
         Else
            strPrint = "วันที่ .....  เดือน ................  พ.ศ. .........|เลขที่เอกสารสำรองเงิน|" & mFundReserveNo & ";"
         End If
         
         Call .AddTable_MAdj(strFormat, strPrint, mCol, "||1.05")
         Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 3, dblStartY2, .currentY)
         Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 2, 3)
         
         strFormat = "<34|<10|^51|<5;"
         strPrint = "|จำนวนเงิน|" & mAmount & "|บาท;"
         Call .AddTable(strFormat, "", strPrint, mCol)
         
         If Len(mGFNo) = 0 Then
            mGFNo = strDup(65, ".")
         End If
         If Len(mGFDate) = 0 Then
            mGFDate = strDup(30, ".")
         End If
         
         strFormat = "<34|<10|<30|^10|^16;"
         strPrint = "|เลขที่ GF|" & mGFNo & "|ลงวันที่|" & mGFDate & ";"
         Call .AddTable(strFormat, "", strPrint, mCol)
         
         If Len(mPONo) = 0 Then
            mPONo = strDup(128, ".")
         End If
         
         strFormat = "<34|<10|<56;"
         strPrint = "|" & "เลขที่ PO|" & mPONo & ";"
         Call .AddTable(strFormat, "", strPrint, mCol)
         
         strFormat = "^34|<46|^20;"
         Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 1, dblStartY, .currentY)
         Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 2, dblStartY, .currentY)
         Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 4, dblStartY, .currentY)
         Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 1, 3)
         
         strFormat = ">15|^1|<84;"
         strPrint = "จัดทำ 3 ฉบับ||ฉบับที่ 1  หน่วยงานผู้เบิก - จ่ายเงิน;"
         Call .AddTable(strFormat, "", strPrint, mCol)
         strPrint = "||ฉบับที่ 2  หน่วยงานพัสดุไว้ลงบัญชีวัสดุ / ทะเบียนครุภัณฑ์;"
         Call .AddTable(strFormat, "", strPrint, mCol)
         strPrint = "||ฉบับที่ 3  ผู้ขาย / ผู้รับจ้าง;"
         Call .AddTable(strFormat, "", strPrint, mCol)
         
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
   
   Dim strPrint As String
   Dim strFormat As String
   
   With mVSP
      
      .TableBorder = tbNone
      
      .FontSize = 12
      strFormat = "^30|^40|>30;"
      strPrint = "||พ. 1-28/1;"
      Call .AddTable(strFormat, "", strPrint, mCol)
      
      strPrint = "|" & TITLE_NAME & "|กรมทางหลวง;"
      .StartTable
      Call .AddTable(strFormat, "", strPrint, mCol)
      Call .TableCell(True, tcFontBold, 1, 2)
      Call .TableCell(16, tcFontSize, 1, 2)
      .EndTable
      
      strPrint = "||เริ่มใช้ 19 ธ.ค. 45;"
      Call .AddTable(strFormat, "", strPrint, mCol)
      
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintReportHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintReportHeader", gErrhandler.LastErrMsg
End Sub

Private Function CheckReportHeight() As Boolean
On Error GoTo ErrHandle
   
   Dim strFormat As String
   Dim strPrint As String
   Dim dblTextHeight As Double
   Dim intFontSize As Integer
   Dim blnFontBold As Boolean
   Dim strTmp1 As String
   Dim strTmp2 As String
   Dim strTmp3 As String
   
   CheckReportHeight = False
   
   With mVSP
      
      dblTextHeight = 0
      
      intFontSize = .FontSize
      blnFontBold = .FontBold
      .FontSize = 16
      .FontBold = True
      strFormat = "<100|;"
      strPrint = "ส่วนที่ 2.  สำหรับเจ้าหน้าที่พัสดุ|;"
      Call CalTable(mVSP, mCol, strFormat, strPrint, dblTextHeight)
      .FontSize = intFontSize
      .FontBold = blnFontBold
      
      strFormat = "^4|^30|^4|^62;"
      strPrint = "ก.|สำหรับเจ้าหน้าที่หน่วยงานผู้รับพัสดุ|ข.|สำหรับเจ้าหน้าที่หน่วยงานผู้ทำสัญญา;"
      Call CalTable(mVSP, mCol, strFormat, strPrint, dblTextHeight)
      
      strFormat = "<34|^66;"
      strPrint = "|ปีงบประมาณ  " & mBudgetYear & ";"
      Call CalTable(mVSP, mCol, strFormat, strPrint, dblTextHeight)
      
      strFormat = "<34|<45|^21;"
      strPrint = Space$(14) & "ข้าพเจ้า  ได้รับพัสดุ / งานจ้าง  ที่|รายการ|รหัส;"
      Call CalTable(mVSP, mCol, strFormat, strPrint, dblTextHeight)
      
      If Len(mPlanName) = 0 Then
         strTmp1 = strDup(90, ".")
      Else
         strTmp1 = mPlanName
      End If
      If Len(mPlanCode) = 0 Then
         strTmp2 = strDup(20, ".")
      Else
         strTmp2 = mPlanCode
      End If
      
      strFormat = "<34|<45|<21;"
      strPrint = Space$(3) & "คณะกรรมการตรวจรับพัสดุตามส่วนที่  1|แผนงาน  " & strTmp1 & "|" & strTmp2 & ";"
      Call CalTable(mVSP, mCol, strFormat, strPrint, dblTextHeight)
      strPrint = Space$(3) & "ไว้ถูกต้องครบถ้วนแล้ว||;"
      Call CalTable(mVSP, mCol, strFormat, strPrint, dblTextHeight)
      
      If Len(mFundCode) = 0 Then
         strTmp1 = strDup(20, ".")
      Else
         strTmp1 = mFundCode
      End If
      
      strPrint = "|รหัสศูนย์ต้นทุน|" & strTmp1 & ";"
      Call CalTable(mVSP, mCol, strFormat, strPrint, dblTextHeight)
      
      If Len(mMoneyCode) = 0 Then
         strTmp1 = strDup(20, ".")
      Else
         strTmp1 = mMoneyCode
      End If
      
      strPrint = "|รหัสแหล่งของเงิน|" & strTmp1 & ";"
      Call CalTable(mVSP, mCol, strFormat, strPrint, dblTextHeight)
      
      strPrint = "(ลงนาม)......................................................|รายการผูกพันงบประมาณ |;"
      Call CalTable(mVSP, mCol, strFormat, strPrint, dblTextHeight)
      
      If Len(mConsigneeName) = 0 Then
         strTmp1 = strDup(50, ".")
      Else
         strTmp1 = mConsigneeName
      End If
      If Len(mActName) = 0 Then
         strTmp2 = strDup(75, ".")
      Else
         strTmp2 = mActName
      End If
      If Len(mActCode) = 0 Then
         strTmp3 = strDup(20, ".")
      Else
         strTmp3 = mActCode
      End If
      
      strFormat = "^34|<45|^21;"
      strPrint = "( " & strTmp1 & " )|รหัสกิจกรรมหลัก  " & strTmp2 & "|" & strTmp3 & ";"
      Call CalTable(mVSP, mCol, strFormat, strPrint, dblTextHeight)
      
      If Len(mConsigneePos) = 0 Then
         strTmp1 = strDup(40, ".")
      Else
         strTmp1 = mConsigneePos
      End If
      If Len(mBudgetName) = 0 Then
         strTmp2 = strDup(77, ".")
      Else
         strTmp2 = mBudgetName
      End If
      If Len(mBudgetCode) = 0 Then
         strTmp3 = strDup(20, ".")
      Else
         strTmp3 = mBudgetCode
      End If
      
      strPrint = "ตำแหน่ง  " & strTmp1 & "|รหัสงบประมาณ  " & strTmp2 & "|" & strTmp3 & ";"
      Call CalTable(mVSP, mCol, strFormat, strPrint, dblTextHeight)
      
      If Len(mFundReserveNo) = 0 Then
         strTmp1 = strDup(20, ".")
      Else
         strTmp1 = mFundReserveNo
      End If
      If Len(mConsigneeDate) <> 0 Then
         strPrint = "วันที่ " & Left$(mConsigneeDate, 2) & "  เดือน " & LongMonthTH(Mid$(mConsigneeDate, 4, 2)) & "  พ.ศ. " & Right$(mConsigneeDate, 4) & "|เลขที่เอกสารสำรองเงิน|" & strTmp1 & ";"
      Else
         strPrint = "วันที่ .....  เดือน ................  พ.ศ. .........|เลขที่เอกสารสำรองเงิน|" & strTmp1 & ";"
      End If
      
      Call CalTable(mVSP, mCol, strFormat, strPrint, dblTextHeight)
      
      strFormat = "<34|<10|^51|<5;"
      strPrint = "|จำนวนเงิน|" & mAmount & "|บาท;"
      Call CalTable(mVSP, mCol, strFormat, strPrint, dblTextHeight)
      
      If Len(mGFNo) = 0 Then
         strTmp1 = strDup(65, ".")
      Else
         strTmp1 = mGFNo
      End If
      If Len(mGFDate) = 0 Then
         strTmp2 = strDup(30, ".")
      Else
         strTmp2 = mGFDate
      End If
      
      strFormat = "<34|<10|^30|^8|^17;"
      strPrint = "|เลขที่ GF|" & strTmp1 & "|ลงวันที่|" & strTmp2 & ";"
      Call CalTable(mVSP, mCol, strFormat, strPrint, dblTextHeight)
      
      If Len(mPONo) = 0 Then
         strTmp1 = strDup(124, ".")
      End If
      
      strFormat = "<34|<10|^56;"
      strPrint = "|" & "เลขที่ PO|" & strTmp1 & ";"
      Call CalTable(mVSP, mCol, strFormat, strPrint, dblTextHeight)
      
      strFormat = ">15|^2|<83;"
      strPrint = "จัดทำ 3 ฉบับ||ฉบับที่ 1  หน่วยงานผู้เบิก - จ่ายเงิน;"
      Call CalTable(mVSP, mCol, strFormat, strPrint, dblTextHeight)
      strPrint = "||ฉบับที่ 2  หน่วยงานพัสดุไว้ลงบัญชีวัสดุ / ทะเบียนครุภัณฑ์;"
      Call CalTable(mVSP, mCol, strFormat, strPrint, dblTextHeight)
      strPrint = "||ฉบับที่ 3  ผู้ขาย / ผู้รับจ้าง;"
      Call CalTable(mVSP, mCol, strFormat, strPrint, dblTextHeight)
      
      If Not CheckNotExceedPage(mVSP, dblTextHeight) Then
         GoTo BEFORE_EXIT
      End If
   End With
   
   CheckReportHeight = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckReportHeight")
   Err.Raise gErrhandler.LastErrNo, "CheckReportHeight", gErrhandler.LastErrMsg
End Function

Private Function strDup(pAmount As Long, dup As String) As String
On Error GoTo ErrHandle
   
   Dim i As Long
   Dim s As String
   
   For i = 1 To pAmount
      s = s & dup
   Next i
   
   strDup = s
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "strDup")
   Err.Raise gErrhandler.LastErrNo, "strDup", gErrhandler.LastErrMsg
End Function
