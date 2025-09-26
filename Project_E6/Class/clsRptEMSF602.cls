VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 1  'vbDataSource
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSF602"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements ClsReport
Private Const MODULE_NAME = "clsRptEMSF602"   'ใบแนบ พ1-22
Private Const SCREEN_ID = "EMSF602"
Private Const TITLE_NAME = "บัญชีเปรียบเทียบราคา"
Private Const C_ORIENTATION = orLandscape

Private Const COLUMN_FORMAT  As String = "^5|^6|^6|^18|^8|^8|^8|^76" & VSP_NEW_LINE
Private Const COLUMN_FORMAT1  As String = "^5|^6|^6|^18|^8|^8|^8|^19|^19|^19|^19" & VSP_NEW_LINE
Private Const COLUMN_FORMAT2  As String = "^5|^6|^6|^18|^8|^8|^8|^9|^10|^9|^10|^9|^10|^9|^10" & VSP_NEW_LINE
Private Const DETAIL_FORMAT  As String = "^5|>6|<6|<18|>8|^8|^8|>9|>10|>9|>10|>9|>10|>9|>10" & VSP_NEW_LINE

Private Const Supp_per_Page As Long = 4

Private Const CONST_COL_COUNT = 21
Private Const CONST_SUPPLIER_ID = 0
Private Const CONST_SUPPLIER_CODE = 1
Private Const CONST_SUPPLIER_NAME = 2
Private Const CONST_QUANTITY = 3
Private Const CONST_UNIT_NAME = 4
Private Const CONST_PART_ID = 5
Private Const CONST_PART_NAME = 6
Private Const CONST_OLD_PRICE_MNY = 7
Private Const CONST_OFFER_PRICE = 8
Private Const CONST_NEGO_PRICE = 9
Private Const CONST_NEGO_PRICE1 = 10
Private Const CONST_NEGO_PRICE2 = 11
Private Const CONST_OFFER_PRICE_MNY = 12
Private Const CONST_NEGO_PRICE_MNY = 13
Private Const CONST_NEGO_PRICE_MNY1 = 14
Private Const CONST_NEGO_PRICE_MNY2 = 15
Private Const CONST_LAST_PRICE = 16
Private Const CONST_PART_CODE = 17
Private Const CONST_SUM_TOTAL = 18
'22/04/2548
Private Const CONST_VAT_TYPE = 19
Private Const CONST_VAT_RATE = 20
'22/04/2548

Private F122_ID As String
Private F122_NO As String
Private F122_DATE As String
Private BID_DATE As String
Private BID_TIME As String
Private Req_Type As String
Private REMARK As String
Private PROCURE_METHOD_DESC As String
Private PROCURE_METHOD As String

Private mCgrdArray As CgrdArray
Private mArray As CgrdArray
Private mExcel As Object
Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean
Private m_PWidth As Long
Private m_LWidth As Long
Private m_strFormats(5) As String
Dim RowCount As Long
Dim rcode As Long
Dim pData() As String
Dim pCol() As Long
Dim strformat As String
Dim strprint As String
Dim pDataReturn() As String
Dim Tot_Supplier As Long
Dim ToT_Page_Supp As Long
Dim Row_index As Long
Dim Flag_more_Supply As Boolean
Dim mCurr_Page_supply As Long
Dim mCurrent_X As Double
Dim mCurrent_Y As Double
Dim mOver_Page_Point As Double
Private SUM_TOTAL() As Double

'22/04/2548
Private mVAT_TYPE As String
Private mVAT_RATE As String
'22/04/2548


Private Sub Class_Initialize()
On Error GoTo ErrHandle
    mblnPrintHeader = True
    mblnNewPage = True
    mblnBfooter = True
    
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
    Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle
   Call ClearParam
   Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
    Err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
End Sub

Private Sub clsReport_AddParam(ByVal varItem As Variant, ByVal strName As String)
On Error GoTo ErrHandle
    Call mParam.Add(varItem, strName)
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError("MODULE_NAME", "clsReport_AddParam")
    Err.Raise gErrhandler.LastErrNo, "clsReport_AddParam", gErrhandler.LastErrMsg
End Sub

Private Property Set clsReport_CGridArray(RHS As CgrdArray)
   
'   Set mcgrdArray = RHS
'   mcgrdArray.Init (CONST_COL_COUNT)
   
End Property

Private Property Let clsReport_CGridArrayIndex(RHS As Long)

End Property

Private Sub clsReport_ClearParam()
On Error GoTo ErrHandle
    Call ClearParam
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "clsReport_ClearParam")
    Err.Raise gErrhandler.LastErrNo, "clsReport_ClearParam", gErrhandler.LastErrMsg
End Sub

Private Sub ClearParam()
On Error GoTo ErrHandle
    Dim i As Integer
    For i = 1 To mParam.count
        mParam.Remove 1
    Next i
    Set mParam = Nothing
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "ClearParam")
    Err.Raise gErrhandler.LastErrNo, "ClearParam", gErrhandler.LastErrMsg
End Sub
Private Property Set clsReport_Excel(RHS As Object)
On Error GoTo ErrHandle
   Set mExcel = RHS
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_Excel")
   Err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_Excel", gErrhandler.LastErrMsg
End Property

Private Function clsReport_ExcelPrint(Errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mExcel Is Nothing Then Exit Function
   clsReport_ExcelPrint = ExcelPrint(Errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ExcelPrint")
   Err.Raise gErrhandler.LastErrNo, "clsReport_ExcelPrint", gErrhandler.LastErrMsg
End Function

Public Function ExcelPrint(Errcode As Long) As Boolean
On Error GoTo ErrHandle
   ExcelPrint = False
   
   ExcelPrint = True
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ExcelPrint")
   Err.Raise gErrhandler.LastErrNo, "ExcelPrint", gErrhandler.LastErrMsg
End Function

Private Property Set clsReport_VSPrinter(RHS As SVSP)
On Error GoTo ErrHandle
   Set mVSP = RHS
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_VSPrinter")
   Err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_VSPrinter", gErrhandler.LastErrMsg
End Property

Private Function clsReport_Previews(Errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Previews = Previews(Errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(Errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Prints = Prints(Errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function
Public Function Previews(Errcode As Long) As Boolean
On Error GoTo ErrHandle
   
   If Not Operate(Errcode) Then
      Previews = False
      GoTo BEFORE_EXIT
   End If
   Previews = True

   
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   Err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Public Function Prints(Errcode As Long) As Boolean
On Error GoTo ErrHandle
   'Prints = Operate(False, ErrCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   Err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg
End Function


Private Sub mVSP_NewPage()
On Error GoTo ErrHandle
   Dim TextAlign As TextAlignSettings
   Dim blnFBold As Boolean
   Dim blnFItalic As Boolean
   Dim blnFUnderLine As Boolean
   Dim intFSize As Integer
   Dim tblBorder As TableBorderSettings
   Dim strbudgetname As String
   Dim strMonthName As String
    Dim strYear As String
   Dim strDate As String
   Dim pCol() As Long
   Dim sDate As String
   Dim sMonth As String
   Dim sYear As String
   Dim mBID_DATE As String
   Dim mF122_DATE As String
   With mVSP
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder

      If Not mblnNewPage Then Exit Sub
      
      .TableBorder = tbNone
      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP
      .FontBold = False
      Call printfooter
      
      .FontSize = 10
      .TextAlign = taRightTop
      .Text = "พ. 1-22" & vbCrLf
      .Text = "กรมทางหลวง" & vbCrLf
      .Text = "เริ่มใช้ 19 ธ.ค. 2545" & vbCrLf
      
      .FontSize = 18
      .FontBold = True
      .TextAlign = taCenterTop
      .Text = TITLE_NAME
      
      .FontSize = 12
      .FontBold = False
      .TextAlign = taRightTop
      .Text = "แผ่นที่   " & .CurrentPage & vbCrLf
      
      .FontSize = 14
      .FontBold = False
      .TextAlign = taCenterTop
      
      sDate = Left$(F122_DATE, 2)
      sMonth = Mid$(F122_DATE, 4, 2)
      sYear = Right$(F122_DATE, 4)
      mF122_DATE = sYear & "-" & sMonth & "-" & sDate
      '.Text = "ประกาศสอบราคา / ประกาศประกวดราคาอิเล็กทรอนิกส์ที่ " & F122_NO & "  เมื่อวันที่ " & ThaiShortDate(mF122_DATE) & vbCrLf
      .Text = PROCURE_METHOD_DESC & " ที่ " & F122_NO & "  เมื่อวันที่ " & ThaiShortDate(mF122_DATE) & vbCrLf
      
      sDate = Left$(BID_DATE, 2)
      sMonth = Mid$(BID_DATE, 4, 2)
      sYear = Right$(BID_DATE, 4)
      mBID_DATE = sYear & "-" & sMonth & "-" & sDate
      .Text = "พิจารณาผล / เปิดซองวันที่  " & ThaiShortDate(mBID_DATE) & "  เวลา  " & BID_TIME & " น." & vbCrLf
      
      
      Call PrintHeader

      
      .TableBorder = tblBorder
      .FontSize = intFSize
      .FontBold = blnFBold

   End With

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub




Private Function GetData(Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim lngRowCount As Long, lngColCount As Long
Dim pSASD As Long
Dim rcode As Long
Dim i As Long
Dim sData As String
   GetData = False


   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", mParam("BUDGET_TYPE")) Then GoTo BEFORE_EXIT        'รหัสประเภทเงิน
   If Not SASDAddVar(gSASc, pSASD, "F122_NO", mParam("F122_NO")) Then GoTo BEFORE_EXIT        'เดือน
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", mParam("ORG_ID")) Then GoTo BEFORE_EXIT  'ประเภทการขอซื้อ/จ้าง
   ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E6_GetF122", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
    
   If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT
   
'   Output Data
   F122_ID = SASDGetValue(gSASc, rcode, "F122_ID")
   F122_NO = SASDGetValue(gSASc, rcode, "F122_NO")
   F122_DATE = SASDGetValue(gSASc, rcode, "F122_DATE")
   BID_DATE = SASDGetValue(gSASc, rcode, "BID_DATE")
   BID_TIME = SASDGetValue(gSASc, rcode, "BID_TIME")
   Req_Type = SASDGetValue(gSASc, rcode, "REQ_TYPE")
   REMARK = SASDGetValue(gSASc, rcode, "REMARK")
   PROCURE_METHOD = SASDGetValue(gSASc, rcode, "PROCURE_METHOD")
   PROCURE_METHOD_DESC = SASDGetValue(gSASc, rcode, "PROCURE_METHOD_DESC")
   
   sData = gSASc.SASDGetValue(rcode, "ROWS")
   RowCount = val(sData)
   Tot_Supplier = RowCount
   Call PageTotal_Supply(ToT_Page_Supp)
   ReDim pData(0 To CONST_COL_COUNT - 1) As String
   Set mCgrdArray = New CgrdArray
   mCgrdArray.init (CONST_COL_COUNT)
   mCgrdArray.Clear

      For i = 0 To RowCount - 1
         pData(CONST_SUPPLIER_ID) = SASDGetValue_Array(gSASc, rcode, "SUPPLIER_ID", i)
         pData(CONST_SUPPLIER_CODE) = SASDGetValue_Array(gSASc, rcode, "SUPPLIER_CODE", i)
         pData(CONST_SUPPLIER_NAME) = SASDGetValue_Array(gSASc, rcode, "SUPPLIER_NAME", i)
         '22/04/2548
         pData(CONST_VAT_TYPE) = SASDGetValue_Array(gSASc, rcode, "VAT_TYPE", i)
         pData(CONST_VAT_RATE) = SASDGetValue_Array(gSASc, rcode, "VAT_RATE", i)
         '22/04/2548
         mCgrdArray.Add pData
      Next i
   
   GetData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Function Getdata_F122_D(Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim lngRowCount As Long, lngColCount As Long
Dim pSASD As Long
Dim rcode As Long
Dim i As Long
Dim sData As String
Dim REC_BEFORE As String
   Getdata_F122_D = False
   
   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSASc, pSASD, "F122_ID", F122_ID) Then GoTo BEFORE_EXIT
   ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT

'   rcode = gSASc.CallService("E6_FrmF122_D", pSASD, 360)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E6_FrmF122_D" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSASc, "E6_FrmF122_D", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   'Check data
    
   If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT
   
'   Output Data
   
   lngColCount = SASDGetValue(gSASc, rcode, COL_COUNT)
   ReDim pDataReturn(0 To lngColCount - 1) As String
   
   sData = gSASc.SASDGetValue(rcode, row_count)
   RowCount = val(sData)
   
   Set mArray = New CgrdArray
   mArray.init (CONST_COL_COUNT)
   mArray.Clear

'   Output Data
      For i = 1 To RowCount
         Call GetData_Record_Array(gSASc, rcode, pDataReturn, i - 1)
         
         pData(CONST_SUPPLIER_ID) = pDataReturn(2)
         pData(CONST_SUPPLIER_NAME) = pDataReturn(4)
         
         pData(CONST_PART_ID) = pDataReturn(8)
         pData(CONST_PART_CODE) = pDataReturn(9)
         pData(CONST_PART_NAME) = pDataReturn(10)
         pData(CONST_UNIT_NAME) = pDataReturn(13)
         pData(CONST_QUANTITY) = pDataReturn(17)
         pData(CONST_LAST_PRICE) = val(pDataReturn(22))
         
         pData(CONST_OFFER_PRICE) = pDataReturn(18)
         pData(CONST_NEGO_PRICE) = pDataReturn(19)
         pData(CONST_NEGO_PRICE1) = pDataReturn(20)
         pData(CONST_NEGO_PRICE2) = pDataReturn(21)
         
         pData(CONST_OFFER_PRICE_MNY) = val(pData(CONST_QUANTITY)) * val(pData(CONST_OFFER_PRICE))
         pData(CONST_NEGO_PRICE_MNY) = val(pData(CONST_QUANTITY)) * val(pData(CONST_NEGO_PRICE))
         pData(CONST_NEGO_PRICE_MNY1) = val(pData(CONST_QUANTITY)) * val(pData(CONST_NEGO_PRICE1))
         pData(CONST_NEGO_PRICE_MNY2) = val(pData(CONST_QUANTITY)) * val(pData(CONST_NEGO_PRICE2))

         If pData(CONST_NEGO_PRICE2) > 0 Then
            pData(CONST_OFFER_PRICE_MNY) = 0
            pData(CONST_NEGO_PRICE_MNY) = 0
            pData(CONST_NEGO_PRICE_MNY1) = 0
         ElseIf pData(CONST_NEGO_PRICE1) > 0 Then
            pData(CONST_OFFER_PRICE_MNY) = 0
            pData(CONST_NEGO_PRICE_MNY) = 0
         ElseIf pData(CONST_NEGO_PRICE) > 0 Then
            pData(CONST_OFFER_PRICE_MNY) = 0
         End If
         pData(CONST_SUM_TOTAL) = val(pData(CONST_OFFER_PRICE_MNY)) + val(pData(CONST_NEGO_PRICE_MNY)) + val(pData(CONST_NEGO_PRICE_MNY1)) + val(pData(CONST_NEGO_PRICE_MNY2))
         
         
         
         mArray.Add pData
      Next i
      
   Getdata_F122_D = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Getdata_F122_D")
   Err.Raise gErrhandler.LastErrNo, "Getdata_F122_D", gErrhandler.LastErrMsg
End Function

Private Function Getdata_F122_Service(Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim lngRowCount As Long, lngColCount As Long
Dim pSASD As Long
Dim rcode As Long
Dim i As Long
Dim sData As String
Dim REC_BEFORE As String
   Getdata_F122_Service = False
   
   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSASc, pSASD, "F122_ID", F122_ID) Then GoTo BEFORE_EXIT
   ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT

'   rcode = gSASc.CallService("E6_FrmF122_Service", pSASD, 360)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E6_FrmF122_Service" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSASc, "E6_FrmF122_Service", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
    
   If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT
   
'   Output Data
   
   lngColCount = SASDGetValue(gSASc, rcode, COL_COUNT)
   ReDim pDataReturn(0 To lngColCount - 1) As String
   
   sData = gSASc.SASDGetValue(rcode, row_count)
   RowCount = val(sData)
   
   Set mArray = New CgrdArray
   mArray.init (CONST_COL_COUNT)
   mArray.Clear

'   Output Data
      For i = 1 To RowCount
         Call GetData_Record_Array(gSASc, rcode, pDataReturn, i - 1)
         pData(CONST_SUPPLIER_ID) = pDataReturn(2)
         pData(CONST_SUPPLIER_NAME) = pDataReturn(4)
         pData(CONST_PART_NAME) = pDataReturn(8)
         pData(CONST_UNIT_NAME) = pDataReturn(9)
         pData(CONST_QUANTITY) = pDataReturn(10)
         pData(CONST_OFFER_PRICE) = pDataReturn(11)
         pData(CONST_NEGO_PRICE) = pDataReturn(12)
         pData(CONST_NEGO_PRICE1) = pDataReturn(13)
         pData(CONST_NEGO_PRICE2) = pDataReturn(14)
         pData(CONST_OFFER_PRICE_MNY) = val(pData(CONST_QUANTITY)) * val(pData(CONST_OFFER_PRICE))
         pData(CONST_NEGO_PRICE_MNY) = val(pData(CONST_QUANTITY)) * val(pData(CONST_NEGO_PRICE))
         pData(CONST_NEGO_PRICE_MNY1) = val(pData(CONST_QUANTITY)) * val(pData(CONST_NEGO_PRICE1))
         pData(CONST_NEGO_PRICE_MNY2) = val(pData(CONST_QUANTITY)) * val(pData(CONST_NEGO_PRICE2))
         
         If pData(CONST_NEGO_PRICE2) > 0 Then
            pData(CONST_OFFER_PRICE_MNY) = 0
            pData(CONST_NEGO_PRICE_MNY) = 0
            pData(CONST_NEGO_PRICE_MNY1) = 0
         ElseIf pData(CONST_NEGO_PRICE1) > 0 Then
            pData(CONST_OFFER_PRICE_MNY) = 0
            pData(CONST_NEGO_PRICE_MNY) = 0
         ElseIf pData(CONST_NEGO_PRICE) > 0 Then
            pData(CONST_OFFER_PRICE_MNY) = 0
         End If
         
         'pData(CONST_SUM_TOTAL) = val(pData(CONST_OFFER_PRICE_MNY)) + val(pData(CONST_NEGO_PRICE_MNY)) + val(pData(CONST_NEGO_PRICE_MNY1)) + val(pData(CONST_NEGO_PRICE_MNY2))
         
         
         mArray.Add pData
      Next i

   
   Getdata_F122_Service = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Getdata_F122_Service")
   Err.Raise gErrhandler.LastErrNo, "Getdata_F122_Service", gErrhandler.LastErrMsg
End Function

Private Function Operate(Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
   
   Operate = False
   
       If Not GetData(Errcode) Then Exit Function

      With mVSP
         .TableSep = VSP_TABLE_SEP
         .newlineSymbol = VSP_NEW_LINE
         .MarginTop = 500
         .MarginBottom = G_MARGINBOTTOM
         .MarginLeft = 350
         .MarginRight = 450
         .Orientation = C_ORIENTATION
         m_PWidth = mVSP.PageWidth
         m_LWidth = m_PWidth - mVSP.MarginLeft - mVSP.MarginRight
'/////////////////////////////////StartDoc//////////////////////////////////////
         
         mCurr_Page_supply = 1
         .StartDoc (True)
         .FontName = G_FONTNAMEDETAIL
         .FontSize = 12
         .FontBold = G_FONTBOLDDETAIL
         mOver_Page_Point = .PageHeight - .MarginBottom
      
         If Req_Type = gFlagForRepair.Repair Or Req_Type = gFlagForRepair.Stock Then
            If Not Getdata_F122_D(Errcode) Then Exit Function
         ElseIf Req_Type = gFlagForRepair.Private Then
            If Not Getdata_F122_Service(Errcode) Then Exit Function
         End If
         Call PrintDetail
         .EndDoc
'///////////////////////////////  EndDoc  ///////////////////////////////////
      End With
   
   Operate = True


BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function



Private Sub PrintDetail()
On Error GoTo ErrHandle
Dim m As Long
Dim j As Long
Dim Errcode As Long
Dim startY As Double
Dim mnull As Boolean
Dim mCurrent_Page As Long
Dim pStart_Sup As Long
Dim pEnd_sup As Long
Dim X As Long
Dim ret As Boolean

     With mVSP
         
         .TableBorder = tbAll
         Flag_more_Supply = False                                 'set flag ของร้านค้าหลายร้าน ( > 4)
         Call Cal_Supplier(mCurr_Page_supply, pStart_Sup, pEnd_sup)  'คำนวณหาร้านค้าเริ่มต้น ,สุดท้ายของหน้านั้น
         ReDim SUM_TOTAL(pStart_Sup To pEnd_sup) As Double
         For m = 1 To mArray.ItemCount
            mnull = True
            Row_index = Row_index + 1                             'index ของรายการ
            startY = .currentY
            mCurrent_Page = .CurrentPage
            Call Print_Part_Name(Row_index, m)                    'เก็บค่า str รายการก่อนทำการพิมพ์
'====================print data 1 row==============================
                  'Call mVSP.AddTable(DETAIL_FORMAT, "", strprint, pCol(), , , , , False)                'พิมพ์รายการ
                  'If mCurrent_Page = .CurrentPage Then
                  '   .currentY = startY
                  'Else
                  '   .currentY = mCurrent_Y
                  'End If
                  For j = CONST_OFFER_PRICE To CONST_NEGO_PRICE2
                     
                     If Req_Type = gFlagForRepair.Repair Or Req_Type = gFlagForRepair.Stock Then
                        ret = Check_Col_null(m, j, mArray(m, CONST_PART_ID))
                     ElseIf Req_Type = gFlagForRepair.Private Then
                        ret = Check_Col_null(m, j, mArray(m, CONST_PART_NAME))
                      End If
                                          
                     If Not ret Then
                        'Call DrawLineHorizonSpecial(mVSP, pCol, COLUMN_FORMAT, 8, 8)
                        Call Conc_Str_Per_ROW(pStart_Sup, m, j)                                                          'เก็บค่า string  ก่อนทำการพิมพ์
                        'Call mvsp.AddTable(DETAIL_FORMAT, "", strprint, pCol())                'พิมพ์
                        Call mVSP.AddTable_MAdj(DETAIL_FORMAT, strprint, pCol(), "|||0.92|||||||||||")
                        mnull = False
                        strprint = "|||ราคาที่ต่อรองแล้ว||||"
                     End If
                  Next j
'===================================================================

            If mnull = True Then
               'strprint = "|||||||"
               strprint = strprint & "" & "|" & "" & "|"
               strprint = strprint & "" & "|" & "" & "|"
               strprint = strprint & "" & "|" & "" & "|"
               strprint = strprint & "" & "|" & "" & "|"
               Call .AddTable(DETAIL_FORMAT, "", strprint, pCol())
            End If
            m = (m + Tot_Supplier) - 1                            'ทำการเพิ่ม record โดยการบวกกับจำนวนร้านค้า
         Next m
            If mnull = False Then
               Call Print_sum_Total(pStart_Sup)                               'พิมพ์ผลรวมของร้านค้า
            End If
            
            If ToT_Page_Supp > 1 Then                          'ถ้าพิมพ์รายการหมดแล้วร้านค้ามากกว่า 4
               Flag_more_Supply = True
               mCurr_Page_supply = mCurr_Page_supply + 1       'เพิ่มตัวแปรของ หน้าร้านค้า เพื่อจะได้นำค่านี้ไปคำนวนหา ร้านค้าเริ่มต้น และสุดท้าย
               .NewPage                                        'ขึ้นหน้าใหม่
               Call PrintDetail2      ' เรียกฟังก์ชัน เพื่อพิมพ์ร้านค้าที่ 5 เป็นต้นไป
            End If
      End With


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   Err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeader()
On Error GoTo ErrHandle
Dim dblLastY As Double
Dim lpos() As Long
Dim pCol() As Long
Dim tbdTemp As TableBorderSettings
Dim sTableHead As String
Dim i As Long
Dim pfirst_sup As Long
Dim plast_sup As Long
   If Not mblnPrintHeader Then Exit Sub

         
      mVSP.FontSize = 12
      mVSP.TableBorder = tbBottom
      mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY + 30, mVSP.MarginLeft + m_LWidth, mVSP.currentY + 30
      dblLastY = mVSP.currentY
      mVSP.TableBorder = tbColumns
      m_strFormats(1) = VSP_CalTable(COLUMN_FORMAT, m_LWidth, lpos(), VSP_NEW_LINE)
      sTableHead = "|||||||รายชื่อผู้เสนอราคา" & VSP_NEW_LINE
      Call mVSP.AddTable(m_strFormats(1), "", sTableHead, pCol())
      Call DrawLineHorizonSpecial(mVSP, pCol, COLUMN_FORMAT, 8, 8)
      m_strFormats(2) = VSP_CalTable(COLUMN_FORMAT1, m_LWidth, lpos(), VSP_NEW_LINE)
      If Tot_Supplier <> 0 Then
         Call Cal_Supplier(mCurr_Page_supply, pfirst_sup, plast_sup)    'คำนวณหาร้านค้าเริ่มต้นของหน้า
         
         For i = pfirst_sup To plast_sup
            If i = pfirst_sup Then
               sTableHead = "ลำดับ|จำนวน||||วงเงิน||" & mCgrdArray(i, CONST_SUPPLIER_NAME) & "|"
            Else
               sTableHead = sTableHead & mCgrdArray(i, CONST_SUPPLIER_NAME) & "|"
            End If
         Next i
            Do Until i >= plast_sup + 1
               sTableHead = sTableHead & "|"
               i = i + 1
            Loop
            sTableHead = sTableHead & "" & VSP_NEW_LINE
      Else
         sTableHead = "ลำดับ|จำนวน||||วงเงิน|||||" & VSP_NEW_LINE
      End If
      
      
      
      Call mVSP.AddTable(m_strFormats(2), "", sTableHead, pCol())
      Call DrawLineHorizonSpecial(mVSP, pCol, COLUMN_FORMAT1, 8, 11)
      m_strFormats(3) = VSP_CalTable(COLUMN_FORMAT2, m_LWidth, lpos(), VSP_NEW_LINE)
      sTableHead = "ที่|ต้องการ|หน่วย|รายการ|ราคาเดิม|งบประมาณ|ราคากลาง|หน่วยละ|รวม|หน่วยละ|รวม|หน่วยละ|รวม|หน่วยละ|รวม" & VSP_NEW_LINE
      Call mVSP.AddTable(m_strFormats(3), "", sTableHead, pCol())
      
      sTableHead = "||||(บาท)|(บาท)|(บาท)|(บาท)|(บาท)|(บาท)|(บาท)|(บาท)|(บาท)|(บาท)|(บาท)" & VSP_NEW_LINE
      Call mVSP.AddTable(m_strFormats(3), "", sTableHead, pCol())
      
      mVSP.DrawLine mVSP.MarginLeft, dblLastY, mVSP.MarginLeft, mVSP.currentY
      mVSP.DrawLine mVSP.MarginLeft + m_LWidth, dblLastY, mVSP.MarginLeft + m_LWidth, mVSP.currentY
      mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.MarginLeft + m_LWidth, mVSP.currentY
   
      mCurrent_Y = mVSP.currentY
      mVSP.TableBorder = tbNone
      
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub


Private Sub Print_Part_Name(pIndex As Long, mRow As Long)    'พิมพ์รายการสินค้า
On Error GoTo ErrHandle
   
      If Req_Type <> gFlagForRepair.Private Then
         strprint = pIndex & "|" & FormatNumber(mArray(mRow, CONST_QUANTITY), 0) & "|" & mArray(mRow, CONST_UNIT_NAME) & "|" & mArray(mRow, CONST_PART_CODE) & " " & mArray(mRow, CONST_PART_NAME) & "|"
         If val(mArray(mRow, CONST_LAST_PRICE)) <> 0 Then
            strprint = strprint & FormatNumber(mArray(mRow, CONST_LAST_PRICE), 2) & "|||"
         Else
            strprint = strprint & "|||"
         End If
      Else
         strprint = pIndex & "|" & FormatNumber(mArray(mRow, CONST_QUANTITY), 0) & "|" & mArray(mRow, CONST_UNIT_NAME) & "|" & mArray(mRow, CONST_PART_NAME) & "|"
         strprint = strprint & "|||"
      End If
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Print_Part_Name")
   Err.Raise gErrhandler.LastErrNo, "Print_Part_Name", gErrhandler.LastErrMsg
End Sub

Private Function Check_Col_null(pRow As Long, pColumn As Long, pSuply_ID As String) As Boolean     'func สำหรับคำนวณหาค่า null ของ ราคาต่อรอง
On Error GoTo ErrHandle
Dim X As Long
Dim Chkflagnull As Boolean
Dim DataIndex As Integer

   Check_Col_null = False

   If Req_Type = gFlagForRepair.Repair Or Req_Type = gFlagForRepair.Stock Then
      DataIndex = CONST_PART_ID
   ElseIf Req_Type = gFlagForRepair.Private Then
      DataIndex = CONST_PART_NAME
   End If
   
   For X = 1 To mArray.ItemCount
      If pSuply_ID = mArray(X, DataIndex) Then
         If mArray(X, pColumn) = 0 Then
            Chkflagnull = True
         Else
            Chkflagnull = False
            Exit For
         End If
      End If
   Next X
   If Chkflagnull = True Then
      Check_Col_null = True
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Check_Col_null")
   Err.Raise gErrhandler.LastErrNo, "Check_Col_null", gErrhandler.LastErrMsg
End Function

Private Sub printfooter()
On Error GoTo ErrHandle
Dim yy As String
Dim XX As String
Dim pCol() As Long
   
   mVSP.FontSize = 12
   yy = mVSP.currentY
   XX = mVSP.currentX
   mVSP.currentX = mVSP.MarginLeft
   mVSP.currentY = mVSP.PageHeight - mVSP.MarginBottom + 50
   mVSP.TextAlign = taLeftMiddle
   mVSP.Text = "หมายเหตุ " & REMARK
   mVSP.currentX = XX
   mVSP.currentY = yy
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "printfooter")
   Err.Raise gErrhandler.LastErrNo, "printfooter", gErrhandler.LastErrMsg
End Sub


Private Function N02Dash(pString As Variant, Optional pformat As String, Optional ReplaceStr As String = "-") As String
On Error GoTo ErrHandle
   If val(Replace(pString, ",", "")) = 0 Then
      N02Dash = ReplaceStr
   Else
      If Len(pformat) > 0 Then
         N02Dash = Format$(pString, pformat)
      Else
         N02Dash = pString
      End If
   End If
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "N02Dash")
   Err.Raise gErrhandler.LastErrNo, "N02Dash", gErrhandler.LastErrMsg
End Function

Private Function CDbl_EX(strTEMP As String) As Double
On Error GoTo ErrHandle
   
   If Trim$(strTEMP) = "" Then
      CDbl_EX = "0"
      GoTo BEFORE_EXIT
   End If
   
   CDbl_EX = CDbl(strTEMP)
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CDbl_EX")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub Print_sum_Total(pstart As Long)
On Error GoTo ErrHandle
Dim Supp As Long
Dim i, j As Long
Dim strVAT_TYPE As String
Dim strVAT_RATE As String
Dim strPRICE As String
Dim strPRICE_NOVAT As String
Dim strVAT_AMOUNT As String

   For j = 1 To 3
   
        '@@@@@@ Supplier 1
        i = 0
        i = i + 1
        
        Supp = pstart
        strVAT_TYPE = mCgrdArray(Supp, CONST_VAT_TYPE)
        strVAT_RATE = mCgrdArray(Supp, CONST_VAT_RATE)
       
        If SUM_TOTAL(Supp) > 0 Then

                
            If strVAT_TYPE = "V" Then
                
                strPRICE = Format_Number(SUM_TOTAL(Supp), 2, True)
                strPRICE_NOVAT = Format_Number(((CDbl_EX(strPRICE) * 100) / (100 + CDbl_EX(strVAT_RATE))), 2, True)
                strVAT_AMOUNT = Format_Number((CDbl_EX(strPRICE) - CDbl_EX(strPRICE_NOVAT)), 2, True)
                
                If j = 1 Then
                   strprint = "|||||||||"
                ElseIf j = 2 Then
                   strprint = "|||||||||"
                ElseIf j = 3 Then
                   strprint = "|||||||ราคารวมภาษี|" & strPRICE & "|"
                End If
                
            ElseIf strVAT_TYPE = "E" Then
            
                strPRICE_NOVAT = Format_Number(SUM_TOTAL(Supp), 2, True)
                strVAT_AMOUNT = Format_Number(((CDbl_EX(strVAT_RATE) * CDbl_EX(strPRICE_NOVAT)) / 100), 2, True)
                strPRICE = Format_Number((CDbl_EX(strPRICE_NOVAT) + CDbl_EX(strVAT_AMOUNT)), 2, True)
            
                If j = 1 Then
                   strprint = "|||||||ราคาสินค้า|" & strPRICE_NOVAT & "|"
                ElseIf j = 2 Then
                   strprint = "|||||||ภาษี " & strVAT_RATE & " %|" & strVAT_AMOUNT & "|"
                ElseIf j = 3 Then
                   strprint = "|||||||รวมเป็นเงิน|" & strPRICE & "|"
                End If
                
            ElseIf strVAT_TYPE = "N" Then
                If j = 1 Then
                   strprint = "|||||||||"
                ElseIf j = 2 Then
                   strprint = "|||||||||"
                ElseIf j = 3 Then
                   strprint = "|||||||รวมเป็นเงิน|" & Format_Number(SUM_TOTAL(Supp), 2) & "|"
                End If
            End If
        Else
                   strprint = "|||||||||"
        End If
        
        '@@@@@@ Supplier 2
        i = i + 1
          
        Supp = Supp + 1
        strVAT_TYPE = mCgrdArray(Supp, CONST_VAT_TYPE)
        strVAT_RATE = mCgrdArray(Supp, CONST_VAT_RATE)
        
        If SUM_TOTAL(Supp) > 0 Then
           'strprint = strprint & "รวม" & "|" & Format_Number(SUM_TOTAL(Supp), 2) & "|"
                      
            If strVAT_TYPE = "V" Then
                
                strPRICE = Format_Number(SUM_TOTAL(Supp), 2, True)
                strPRICE_NOVAT = Format_Number(((CDbl_EX(strPRICE) * 100) / (100 + CDbl_EX(strVAT_RATE))), 2, True)
            strVAT_AMOUNT = Format_Number((CDbl_EX(strPRICE) - CDbl_EX(strPRICE_NOVAT)), 2, True)
                
                If j = 1 Then
                   strprint = strprint & "||"
                ElseIf j = 2 Then
                   strprint = strprint & "||"
                ElseIf j = 3 Then
                   strprint = strprint & "ราคารวมภาษี|" & strPRICE & "|"
                End If
                
            ElseIf strVAT_TYPE = "E" Then
            
                strPRICE_NOVAT = Format_Number(SUM_TOTAL(Supp), 2, True)
                strVAT_AMOUNT = Format_Number(((CDbl_EX(strVAT_RATE) * CDbl_EX(strPRICE_NOVAT)) / 100), 2, True)
                strPRICE = Format_Number((CDbl_EX(strPRICE_NOVAT) + CDbl_EX(strVAT_AMOUNT)), 2, True)
            
                If j = 1 Then
                   strprint = strprint & "ราคาสินค้า|" & strPRICE_NOVAT & "|"
                ElseIf j = 2 Then
                   strprint = strprint & "ภาษี " & strVAT_RATE & " %|" & strVAT_AMOUNT & "|"
                ElseIf j = 3 Then
                   strprint = strprint & "รวมเป็นเงิน|" & strPRICE & "|"
                End If
            ElseIf strVAT_TYPE = "N" Then
                If j = 1 Then
                   strprint = strprint & "||"
                ElseIf j = 2 Then
                   strprint = strprint & "||"
                ElseIf j = 3 Then
                   strprint = strprint & "รวมเป็นเงิน|" & Format_Number(SUM_TOTAL(Supp), 2) & "|"
                End If
            End If
           
        Else
           strprint = strprint & "||"
        End If
        
        '@@@@@@ Supplier 3
        i = i + 1
        
        Supp = Supp + 1
        strVAT_TYPE = mCgrdArray(Supp, CONST_VAT_TYPE)
        strVAT_RATE = mCgrdArray(Supp, CONST_VAT_RATE)
        
        If SUM_TOTAL(Supp) > 0 Then
           If strVAT_TYPE = "V" Then
                
                strPRICE = Format_Number(SUM_TOTAL(Supp), 2, True)
                strPRICE_NOVAT = Format_Number(((CDbl_EX(strPRICE) * 100) / (100 + CDbl_EX(strVAT_RATE))), 2, True)
            strVAT_AMOUNT = Format_Number((CDbl_EX(strPRICE) - CDbl_EX(strPRICE_NOVAT)), 2, True)
                
                If j = 1 Then
                   strprint = strprint & "||"
                ElseIf j = 2 Then
                   strprint = strprint & "||"
                ElseIf j = 3 Then
                   strprint = strprint & "ราคารวมภาษี|" & strPRICE & "|"
                End If
            ElseIf strVAT_TYPE = "E" Then
            
                strPRICE_NOVAT = Format_Number(SUM_TOTAL(Supp), 2, True)
                strVAT_AMOUNT = Format_Number(((CDbl_EX(strVAT_RATE) * CDbl_EX(strPRICE_NOVAT)) / 100), 2, True)
                strPRICE = Format_Number((CDbl_EX(strPRICE_NOVAT) + CDbl_EX(strVAT_AMOUNT)), 2, True)
            
                If j = 1 Then
                   strprint = strprint & "ราคาสินค้า|" & strPRICE_NOVAT & "|"
                ElseIf j = 2 Then
                   strprint = strprint & "ภาษี " & strVAT_RATE & " %|" & strVAT_AMOUNT & "|"
                ElseIf j = 3 Then
                   strprint = strprint & "รวมเป็นเงิน|" & strPRICE & "|"
                End If
            ElseIf strVAT_TYPE = "N" Then
                If j = 1 Then
                   strprint = strprint & "||"
                ElseIf j = 2 Then
                   strprint = strprint & "||"
                ElseIf j = 3 Then
                   strprint = strprint & "รวมเป็นเงิน|" & Format_Number(SUM_TOTAL(Supp), 2) & "|"
                End If
            End If
        Else
           strprint = strprint & "||"
        End If
        
        '@@@@@@ Supplier 4
        i = i + 1
        
        Supp = Supp + 1
        strVAT_TYPE = mCgrdArray(Supp, CONST_VAT_TYPE)
        strVAT_RATE = mCgrdArray(Supp, CONST_VAT_RATE)
        
        If SUM_TOTAL(Supp) > 0 Then
           If strVAT_TYPE = "V" Then
                
                strPRICE = Format_Number(SUM_TOTAL(Supp), 2, True)
                strPRICE_NOVAT = Format_Number(((CDbl_EX(strPRICE) * 100) / (100 + CDbl_EX(strVAT_RATE))), 2, True)
            strVAT_AMOUNT = Format_Number((CDbl_EX(strPRICE) - CDbl_EX(strPRICE_NOVAT)), 2, True)
                
                If j = 1 Then
                   strprint = strprint & "||"
                ElseIf j = 2 Then
                   strprint = strprint & "||"
                ElseIf j = 3 Then
                   strprint = strprint & "ราคารวมภาษี|" & strPRICE & "|"
                End If
            ElseIf strVAT_TYPE = "E" Then
            
                strPRICE_NOVAT = Format_Number(SUM_TOTAL(Supp), 2, True)
                strVAT_AMOUNT = Format_Number(((CDbl_EX(strVAT_RATE) * CDbl_EX(strPRICE_NOVAT)) / 100), 2, True)
                strPRICE = Format_Number((CDbl_EX(strPRICE_NOVAT) + CDbl_EX(strVAT_AMOUNT)), 2, True)
            
                If j = 1 Then
                   strprint = strprint & "ราคาสินค้า|" & strPRICE_NOVAT & "|"
                ElseIf j = 2 Then
                   strprint = strprint & "ภาษี " & strVAT_RATE & " %|" & strVAT_AMOUNT & "|"
                ElseIf j = 3 Then
                   strprint = strprint & "รวมเป็นเงิน|" & strPRICE & "|"
                End If
            ElseIf strVAT_TYPE = "N" Then
                If j = 1 Then
                   strprint = strprint & "||"
                ElseIf j = 2 Then
                   strprint = strprint & "||"
                ElseIf j = 3 Then
                   strprint = strprint & "รวมเป็นเงิน|" & Format_Number(SUM_TOTAL(Supp), 2) & "|"
                End If
            End If
        Else
           strprint = strprint & "||"
        End If
        
        'If strprint <> "|||||||||||||||" Then
           Call mVSP.AddTable(DETAIL_FORMAT, "", strprint, pCol, , , , , False)
        'End If
    
   Next j
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Print_Sum_Total")
   Err.Raise gErrhandler.LastErrNo, "Print_Sum_Total", gErrhandler.LastErrMsg
End Sub

Private Function Conc_Str_Per_ROW(ByRef pstart As Long, ByRef pRow As Long, ByRef pcolj As Long)    'ต่อ str ในราคาเดียวกัน และจะรวมกับร้านอื่นๆ
On Error GoTo ErrHandle
Dim s As Long

                  
                  s = pstart
                  'strprint = "|||||||"

                     strprint = strprint & N02Dash(mArray(pRow, pcolj), "#,##0.00") & "|" & N02Dash(mArray(pRow, pcolj + 4), "#,##0.00") & "|"
                     SUM_TOTAL(s) = SUM_TOTAL(s) + Format(mArray(pRow, pcolj + 4), "###0.00")
   '============================================================================

                  s = s + 1
                  If Not (s > Tot_Supplier) Then
                     strprint = strprint & N02Dash(mArray(pRow + 1, pcolj), "#,##0.00") & "|" & N02Dash(mArray(pRow + 1, pcolj + 4), "#,##0.00") & "|"
                     SUM_TOTAL(s) = SUM_TOTAL(s) + Format(mArray(pRow + 1, pcolj + 4))
                  Else
                     strprint = strprint & "||"
                  End If

   '============================================================================
                  s = s + 1
                  If Not (s > Tot_Supplier) Then
                     strprint = strprint & N02Dash(mArray(pRow + 2, pcolj), "#,##0.00") & "|" & N02Dash(mArray(pRow + 2, pcolj + 4), "#,##0.00") & "|"
                     SUM_TOTAL(s) = SUM_TOTAL(s) + Format(mArray(pRow + 2, pcolj + 4))
                  Else
                     strprint = strprint & "||"
                  End If

   '============================================================================
                  s = s + 1
                  If Not (s > Tot_Supplier) Then
                     strprint = strprint & N02Dash(mArray(pRow + 3, pcolj), "#,##0.00") & "|" & N02Dash(mArray(pRow + 3, pcolj + 4), "#,##0.00") & "|"
                    SUM_TOTAL(s) = SUM_TOTAL(s) + Format(mArray(pRow + 3, pcolj + 4))
                  Else
                     strprint = strprint & "||"
                  End If
               
               

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Conc_Str_Per_ROW")
   Err.Raise gErrhandler.LastErrNo, "Conc_Str_Per_ROW", gErrhandler.LastErrMsg
End Function

Private Sub Cal_Supplier(ByRef pPage As Long, ByRef pfirst As Long, ByRef plast As Long)   'คำนวณหาค่าเริ่มต้น ,สุดท้าย ของหน้านั้นๆ
On Error GoTo ErrHandle
      pfirst = ((pPage - 1) * 4) + 1
      plast = pPage * 4
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Cal_Supplier")
   Err.Raise gErrhandler.LastErrNo, "Cal_Supplier", gErrhandler.LastErrMsg
End Sub

Private Sub PrintDetail2()      'สำหรับพิมพ์ข้อมูลที่ มีร้านค้ามากกว่า 4 ร้านโดยจะต้องส่งค่า
On Error GoTo ErrHandle
Dim m As Long
Dim j As Long
Dim Errcode As Long
Dim startY As Double
Dim mnull As Boolean
Dim mCurrent_Page As Long
Dim pCur_page_Supply As Long
Dim pStart_Sup As Long
Dim pEnd_sup As Long
Dim ret As Boolean

     With mVSP
         Row_index = 0
         Call Cal_Supplier(mCurr_Page_supply, pStart_Sup, pEnd_sup)
         ReDim SUM_TOTAL(pStart_Sup To pEnd_sup) As Double
         If Flag_more_Supply = True Then
            For m = pStart_Sup To mArray.ItemCount
               mnull = True
               Row_index = Row_index + 1
               startY = .currentY
               mCurrent_Page = .CurrentPage
               Call Print_Part_Name(Row_index, m)                                                              'เก็บค่า string  ก่อนทำการพิมพ์
               'Call mVSP.AddTable(DETAIL_FORMAT, "", strprint, pCol(), , , , , False)                'พิมพ์
               'If mCurrent_Page = .CurrentPage Then
               '   .currentY = startY
               'Else
               '   .currentY = mCurrent_Y
               'End If
               For j = CONST_OFFER_PRICE To CONST_NEGO_PRICE2
               
                  If Req_Type = gFlagForRepair.Repair Or Req_Type = gFlagForRepair.Stock Then
                     ret = Check_Col_null(m, j, mArray(m, CONST_PART_ID))
                  ElseIf Req_Type = gFlagForRepair.Private Then
                     ret = Check_Col_null(m, j, mArray(m, CONST_PART_NAME))
                  End If
            
                  If Not ret Then
                     'Call DrawLineHorizonSpecial(mVSP, pCol, COLUMN_FORMAT, 8, 8)
                     Call Conc_Str_Per_ROW(pStart_Sup, m, j)                                                          'เก็บค่า string  ก่อนทำการพิมพ์
                     Call mVSP.AddTable(DETAIL_FORMAT, "", strprint, pCol())                'พิมพ์
                     mnull = False
                     strprint = "|||ราคาที่ต่อรองแล้ว||||"
                  End If
               Next j
               If mnull = True Then
                  strprint = strprint & "" & "|" & "" & "|"
                  strprint = strprint & "" & "|" & "" & "|"
                  strprint = strprint & "" & "|" & "" & "|"
                  strprint = strprint & "" & "|" & "" & "|"
                  Call .AddTable(DETAIL_FORMAT, "", strprint, pCol())
               End If
               m = (m + Tot_Supplier) - 1
            Next m
            If mnull = False Then
               Call Print_sum_Total(pStart_Sup)                               'พิมพ์ผลรวมของร้านค้า
            End If
            If ToT_Page_Supp > mCurr_Page_supply Then
                  Flag_more_Supply = True
                  mCurr_Page_supply = mCurr_Page_supply + 1       'เพิ่มตัวแปรของ หน้าร้านค้า เพื่อจะได้นำค่านี้ไปคำนวนหา ร้านค้าเริ่มต้น และสุดท้าย
                  .NewPage
                  Call PrintDetail2     ' เรียกฟังก์ชัน เพื่อพิมพ์ร้านค้าที่ 5 เป็นต้นไป
            End If
         End If
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail2")
   Err.Raise gErrhandler.LastErrNo, "PrintDetail2", gErrhandler.LastErrMsg
End Sub

Private Function CheckNewPageOfReport2(ByRef pVSP As SVSP, ByRef pCol() As Long, ByVal pformat As String, ByVal pData As String, ByVal pFooterPosition As Double) As Boolean
On Error GoTo ErrHandle
Dim tmpFormat As String
   With pVSP
         CheckNewPageOfReport2 = False
         tmpFormat = VSP_CalTable(pformat, .PageWidth - .MarginLeft - .MarginRight, pCol, VSP_NEW_LINE)
         .CalcTable = tmpFormat & pData
         If .currentY + .TextHei > pFooterPosition Then
            CheckNewPageOfReport2 = True
         End If
   End With
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckNewPageOfReport2")
   Err.Raise gErrhandler.LastErrNo, "CheckNewPageOfReport2", gErrhandler.LastErrMsg
End Function

Private Sub PageTotal_Supply(ByRef pVal As Long)
On Error GoTo ErrHandle
Dim pNum As Long
Dim pfoat As Long
Dim strNum As String
   strNum = CStr(Format$(val(Tot_Supplier / Supp_per_Page), "##0.00"))
   pNum = CLng(Left$(strNum, InStr(1, strNum, ".") - 1))
   pfoat = CLng(Right$(strNum, 2))
   If pfoat > 0 Then
      pNum = pNum + 1
   End If
   pVal = pNum

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PageTotal_Supply")
   Err.Raise gErrhandler.LastErrNo, "PageTotal_Supply", gErrhandler.LastErrMsg
End Sub

