VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 1  'vbDataSource
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSFA20"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Option Base 1

Implements clsReport
Private Const MODULE_NAME = "clsRptEMSFA20"   'ใบแนบ พ1-22
Private Const SCREEN_ID = "EMSFA20"
Private Const TITLE_NAME = "บัญชีเปรียบเทียบราคา"
Private Const T_ORIENTATION = orLandscape

Private Const COLUMN_FORMAT  As String = "^5|^6|^6|^18|^8|^8|^8|^76" & VSP_NEW_LINE
Private Const COLUMN_FORMAT1  As String = "^5|^6|^6|^18|^8|^8|^8|^19|^19|^19|^19" & VSP_NEW_LINE
Private Const COLUMN_FORMAT2  As String = "^5|^6|^6|^18|^8|^8|^8|^9|^10|^9|^10|^9|^10|^9|^10" & VSP_NEW_LINE
Private Const DETAIL_FORMAT  As String = "^5|>6|<6|<18|>8|^8|^8|>9|>10|>9|>10|>9|>10|>9|>10" & VSP_NEW_LINE

Private Const Supp_per_Page As Long = 4

Private Enum mCol ' Master Columns
   M_SUPPLIER_ID = 0
   m_SUPPLIER_CODE
   m_SUPPLIER_NAME
   M_SUPPLIER_ADDRESS
   
   m_VAT_TYPE
   m_VAT_RATE
   M_COUNT
End Enum

Private Enum TCOL
   T_SUPPLIER_ID = 0
   T_SUPPLIER_CODE '1
   T_SUPPLIER_NAME '2
   T_QUANTITY '3
   T_UNIT_SHORT_NAME '4
   T_OFFICE_MAT_ID '5
   T_OFFICE_MAT_NAME '6
   T_OLD_PRICE_MNY '7
   T_OFFER_PRICE '8
   T_NEGO_PRICE '9
   T_NEGO_PRICE1 '10
   T_NEGO_PRICE2 '11
   T_OFFER_PRICE_MNY '12
   T_NEGO_PRICE_MNY '13
   T_NEGO_PRICE_MNY1 '14
   T_NEGO_PRICE_MNY2 '15
   T_LAST_PRICE '16
   T_OFFICE_MAT_CODE '17
   T_SUM_TOTAL '18
   
   T_VAT_TYPE '19
   T_VAT_RATE '20
   T_COUNT '21
End Enum

Private F122_ID As String
Private F122_NO As String
Private F122_DATE As String
Private BID_DATE As String
Private BID_TIME As String
Private REMARK As String
Private PROCURE_METHOD As String
Private PROCURE_METHOD_DESC As String

Private mCMasterArr As CgrdArray
Private mcArray As CgrdArray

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

Private mVAT_TYPE As String
Private mVAT_RATE As String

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

Private Function clsReport_ExcelPrint(erlngSout As Long) As Boolean
   On Error GoTo ErrHandle
   If mExcel Is Nothing Then Exit Function
   clsReport_ExcelPrint = ExcelPrint(erlngSout)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ExcelPrint")
   Err.Raise gErrhandler.LastErrNo, "clsReport_ExcelPrint", gErrhandler.LastErrMsg
End Function

Public Function ExcelPrint(erlngSout As Long) As Boolean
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

Private Function clsReport_Previews(erlngSout As Long) As Boolean
   On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Previews = Previews(erlngSout)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(erlngSout As Long) As Boolean
   On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Prints = Prints(erlngSout)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function

Public Function Previews(erlngSout As Long) As Boolean
   On Error GoTo ErrHandle
   
   If Not Operate(erlngSout) Then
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

Public Function Prints(erlngSout As Long) As Boolean
   On Error GoTo ErrHandle
   
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   Err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg
End Function

Private Sub mVSP_NewPage()
   On Error GoTo ErrHandle
   Dim blnFBold As Boolean
   Dim intFSize As Integer
   Dim tblBorder As TableBorderSettings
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
      Call PrintFooter
      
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
      
      mF122_DATE = ThaiShortDate(F122_DATE)
'      .Text = "ประกาศสอบราคา / ประกาศประกวดราคาที่ " & F122_NO & "  เมื่อวันที่ " & mF122_DATE & vbCrLf
      Select Case PROCURE_METHOD
      Case PROCURE_METHOD_E_BIDDING, PROCURE_METHOD_E_MARKET, PROCURE_METHOD_NEGOTIATION
         .Text = PROCURE_METHOD_DESC & " ที่ " & F122_NO & "  เมื่อวันที่ " & mF122_DATE & vbCrLf
      Case PROCURE_METHOD_CHOOSE
         .Text = "วิธีคัดเลือก ที่ " & F122_NO & "  เมื่อวันที่ " & mF122_DATE & vbCrLf
      Case Else
         .Text = "ประกาศ" & PROCURE_METHOD_DESC & " ที่ " & F122_NO & "  เมื่อวันที่ " & mF122_DATE & vbCrLf
      End Select

      mBID_DATE = ThaiShortDate(BID_DATE)
      .Text = "พิจารณาผล/เปิดซองวันที่  " & mBID_DATE & "  เวลา  " & BID_TIME & " น." & vbCrLf
      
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

Private Function GetData(erlngSout As Long) As Boolean
   On Error GoTo ErrHandle
   Dim lngRowCount As Long, lngColCount As Long
   Dim lngSin As Long
   Dim lngSout As Long
   
   Dim i As Long
   Dim clsPipe As clsPipeData
   
   GetData = False

   lngSin = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "F122_ID", mParam("F122_ID")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", mParam("ORG_ID")) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "E10_GetF122", lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   F122_ID = SASDGetValue(gSaSc, lngSout, "F122_ID")
   F122_NO = SASDGetValue(gSaSc, lngSout, "F122_NO")
   F122_DATE = SASDGetValue(gSaSc, lngSout, "F122_DATE")
   BID_DATE = SASDGetValue(gSaSc, lngSout, "BID_DATE")
   BID_TIME = SASDGetValue(gSaSc, lngSout, "BID_TIME")
   REMARK = SASDGetValue(gSaSc, lngSout, "REMARK")
   
   PROCURE_METHOD = SASDGetValue(gSaSc, lngSout, "PROCURE_METHOD")
   PROCURE_METHOD_DESC = SASDGetValue(gSaSc, lngSout, "PROCURE_METHOD_DESC")
   
   lngRowCount = val(gSaSc.SASDGetValue(lngSout, "ROW_COUNT"))
   Tot_Supplier = lngRowCount
   
   Call PageTotal_Supply(ToT_Page_Supp)
   
   ReDim pData(0 To mCol.M_COUNT - 1) As String
   If Not mCMasterArr Is Nothing Then Set mCMasterArr = Nothing 'Free old memory
   If Not clsPipe Is Nothing Then Set clsPipe = Nothing
   
   Set mCMasterArr = New CgrdArray
   mCMasterArr.init (mCol.M_COUNT)
   mCMasterArr.Clear
   
   Set clsPipe = New clsPipeData
   With clsPipe
      
      If Not .init(gSaSc, ColumnPipe, lngRowCount, mCol.M_COUNT, lngSout) Then GoTo BEFORE_EXIT
      
      Call .SetValue(mCol.M_SUPPLIER_ID, "SUPPLIER_ID")
      Call .SetValue(mCol.m_SUPPLIER_CODE, "SUPPLIER_CODE")
      Call .SetValue(mCol.m_SUPPLIER_NAME, "SUPPLIER_NAME")
      Call .SetValue(mCol.M_SUPPLIER_ADDRESS, "SUPPLIER_ADDRESS")
      
      Call .SetValue(mCol.m_VAT_TYPE, "VAT_TYPE")
      Call .SetValue(mCol.m_VAT_RATE, "VAT_RATE")
      
      For i = 1 To lngRowCount
      
         pData(M_SUPPLIER_ID) = .GetValue(M_SUPPLIER_ID)
         pData(m_SUPPLIER_CODE) = .GetValue(m_SUPPLIER_CODE)
         pData(m_SUPPLIER_NAME) = .GetValue(m_SUPPLIER_NAME)
         pData(M_SUPPLIER_ADDRESS) = .GetValue(M_SUPPLIER_ADDRESS)
         
         pData(m_VAT_TYPE) = .GetValue(m_VAT_TYPE)
         pData(m_VAT_RATE) = .GetValue(m_VAT_RATE)
            
         mCMasterArr.Add pData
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

Private Function Getdata_F122_D(erlngSout As Long) As Boolean
   On Error GoTo ErrHandle
   Dim lngRowCount As Long, lngColCount As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim i As Long
   Dim pData() As String
   Dim RET_BEFORE As String
   
   Dim clsPipe As clsPipeData
   
   Getdata_F122_D = False
   
   lngSin = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "F122_ID", F122_ID) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "E10_frmF122_D", lngSin, lngSout, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   lngColCount = val(SASDGetValue(gSaSc, lngSout, COL_COUNT))
   lngRowCount = val(SASDGetValue(gSaSc, lngSout, row_count))
   
   ReDim pDataReturn(0 To lngColCount - 1) As String
   ReDim pData(0 To TCOL.T_COUNT - 1) As String
   
   'Free old memory
   Set mcArray = Nothing
   Set clsPipe = Nothing
   
   Set mcArray = New CgrdArray
   mcArray.init (TCOL.T_COUNT)
   mcArray.Clear
   
   Set clsPipe = New clsPipeData
   With clsPipe
   
      If Not .init(gSaSc, ColumnPipe, lngRowCount, lngColCount, lngSout) Then GoTo BEFORE_EXIT
      
      Call .SetValue(TCOL.T_SUPPLIER_ID, "SUPPLIER_ID")
      Call .SetValue(TCOL.T_SUPPLIER_CODE, "SUPPLIER_CODE")
      Call .SetValue(TCOL.T_SUPPLIER_NAME, "SUPPLIER_NAME")
      
      Call .SetValue(TCOL.T_LAST_PRICE, "LAST_PRICE")
      Call .SetValue(TCOL.T_NEGO_PRICE1, "NEGO_PRICE_1")
      Call .SetValue(TCOL.T_NEGO_PRICE2, "NEGO_PRICE_2")
      Call .SetValue(TCOL.T_OFFER_PRICE, "OFFER_PRICE")
      Call .SetValue(TCOL.T_OFFICE_MAT_CODE, "OFFICE_MAT_CODE")
      Call .SetValue(TCOL.T_OFFICE_MAT_ID, "OFFICE_MAT_ID")
      Call .SetValue(TCOL.T_OFFICE_MAT_NAME, "OFFICE_MAT_NAME")
      Call .SetValue(TCOL.T_QUANTITY, "QUANTITY")
      Call .SetValue(TCOL.T_SUM_TOTAL, "SUM_TOTAL")
      Call .SetValue(TCOL.T_UNIT_SHORT_NAME, "UNIT_SHORT_NAME")
      Call .SetValue(TCOL.T_VAT_RATE, "VAT_RATE")
      Call .SetValue(TCOL.T_VAT_TYPE, "VAT_TYPE")
      
      For i = 1 To lngRowCount
      
         pData(TCOL.T_SUPPLIER_ID) = .GetValue(TCOL.T_SUPPLIER_ID)
         pData(TCOL.T_SUPPLIER_CODE) = .GetValue(TCOL.T_SUPPLIER_CODE)
         pData(TCOL.T_SUPPLIER_NAME) = .GetValue(TCOL.T_SUPPLIER_NAME)
         pData(TCOL.T_QUANTITY) = .GetValue(TCOL.T_QUANTITY)
         pData(TCOL.T_UNIT_SHORT_NAME) = .GetValue(TCOL.T_UNIT_SHORT_NAME)
         pData(TCOL.T_OFFICE_MAT_ID) = .GetValue(TCOL.T_OFFICE_MAT_ID)
         pData(TCOL.T_OFFICE_MAT_NAME) = .GetValue(TCOL.T_OFFICE_MAT_NAME)
         pData(TCOL.T_OFFER_PRICE) = .GetValue(TCOL.T_OFFER_PRICE)
         pData(TCOL.T_NEGO_PRICE) = 0
         pData(TCOL.T_NEGO_PRICE1) = .GetValue(TCOL.T_NEGO_PRICE1)
         pData(TCOL.T_NEGO_PRICE2) = .GetValue(TCOL.T_NEGO_PRICE2)
         pData(TCOL.T_LAST_PRICE) = .GetValue(TCOL.T_LAST_PRICE)
         pData(TCOL.T_OFFICE_MAT_CODE) = .GetValue(TCOL.T_OFFICE_MAT_CODE)
         pData(TCOL.T_SUM_TOTAL) = .GetValue(TCOL.T_SUM_TOTAL)
         pData(TCOL.T_VAT_TYPE) = .GetValue(TCOL.T_VAT_TYPE)
         pData(TCOL.T_VAT_RATE) = .GetValue(TCOL.T_VAT_RATE)
         
         pData(TCOL.T_OFFER_PRICE_MNY) = val(pData(TCOL.T_QUANTITY)) * val(pData(TCOL.T_OFFER_PRICE))
         pData(TCOL.T_NEGO_PRICE_MNY) = val(pData(TCOL.T_QUANTITY)) * val(pData(TCOL.T_NEGO_PRICE))
         pData(TCOL.T_NEGO_PRICE_MNY1) = val(pData(TCOL.T_QUANTITY)) * val(pData(TCOL.T_NEGO_PRICE1))
         pData(TCOL.T_NEGO_PRICE_MNY2) = val(pData(TCOL.T_QUANTITY)) * val(pData(TCOL.T_NEGO_PRICE2))
            
         If pData(TCOL.T_NEGO_PRICE2) > 0 Then
            pData(TCOL.T_OFFER_PRICE_MNY) = 0
            pData(TCOL.T_NEGO_PRICE_MNY) = 0
            pData(TCOL.T_NEGO_PRICE_MNY1) = 0
         ElseIf pData(TCOL.T_NEGO_PRICE1) > 0 Then
            pData(TCOL.T_OFFER_PRICE_MNY) = 0
            pData(TCOL.T_NEGO_PRICE_MNY) = 0
         ElseIf pData(TCOL.T_NEGO_PRICE) > 0 Then
            pData(TCOL.T_OFFER_PRICE_MNY) = 0
         End If
         
         pData(TCOL.T_SUM_TOTAL) = val(pData(TCOL.T_OFFER_PRICE_MNY)) + val(pData(TCOL.T_NEGO_PRICE_MNY)) + val(pData(TCOL.T_NEGO_PRICE_MNY1)) + val(pData(TCOL.T_NEGO_PRICE_MNY2))
         
         mcArray.Add pData
      Next i
   
   End With
      
   Getdata_F122_D = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "Getdata_F122_D")
   Err.Raise gErrhandler.LastErrNo, "Getdata_F122_D", gErrhandler.LastErrMsg
End Function

Private Function Operate(erlngSout As Long) As Boolean
   On Error GoTo ErrHandle
   Dim i As Long
   
   Operate = False
   
   If Not GetData(erlngSout) Then Exit Function

   With mVSP
      .TableSep = VSP_TABLE_SEP
      .newlineSymbol = VSP_NEW_LINE
      .MarginTop = 500
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = 350
      .MarginRight = 450
      .Orientation = T_ORIENTATION
      m_PWidth = mVSP.PageWidth
      m_LWidth = m_PWidth - mVSP.MarginLeft - mVSP.MarginRight
         
      mCurr_Page_supply = 1
      .StartDoc (True)
      .FontName = G_FONTNAMEDETAIL
      .FontSize = 12
      .FontBold = G_FONTBOLDDETAIL
      mOver_Page_Point = .PageHeight - .MarginBottom
      
      If Not Getdata_F122_D(erlngSout) Then Exit Function
      
      Call PrintDetail
      
      .EndDoc
      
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
   Dim erlngSout As Long
   Dim startY As Double
   Dim mnull As Boolean
   Dim mCurrent_Page As Long
   Dim pStart_Sup As Long
   Dim pEnd_sup As Long
   Dim X As Long
   With mVSP
         
      .TableBorder = tbAll
      
      Flag_more_Supply = False '-------------------------------------------- set flag ของร้านค้าหลายร้าน ( > 4)
      Call Cal_Supplier(mCurr_Page_supply, pStart_Sup, pEnd_sup) ' --------- คำนวณหาร้านค้าเริ่มต้น ,สุดท้ายของหน้านั้น
      ReDim SUM_TOTAL(pStart_Sup To pEnd_sup) As Double
      For m = 1 To mcArray.ItemCount
         mnull = True
         Row_index = Row_index + 1 '---------------------------------------- index ของรายการ
         startY = .currentY
         mCurrent_Page = .CurrentPage
         
         Call Print_OFFICE_MAT_NAME(Row_index, m) '------------------------- เก็บค่า str รายการก่อนทำการพิมพ์

         For j = TCOL.T_OFFER_PRICE To TCOL.T_NEGO_PRICE2
                     
            If Not Check_Col_null(m, j, mcArray(m, TCOL.T_OFFICE_MAT_ID)) Then
               
               Call ConT_Str_Per_ROW(pStart_Sup, m, j) '-------------------- เก็บค่า string  ก่อนทำการพิมพ์
               Call .AddTable_MAdj(DETAIL_FORMAT, strprint, pCol(), "|||0.90|||||||||||") '---- พิมพ์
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
         m = (m + Tot_Supplier) - 1 '--------------------------------------- ทำการเพิ่ม record โดยการบวกกับจำนวนร้านค้า
      Next m
      If mnull = False Then
         Call Print_sum_Total(pStart_Sup) '--------------------------------- พิมพ์ผลรวมของร้านค้า
      End If
            
      If ToT_Page_Supp > 1 Then '------------------------------------------- ถ้าพิมพ์รายการหมดแล้วร้านค้ามากกว่า 4
         Flag_more_Supply = True
         mCurr_Page_supply = mCurr_Page_supply + 1 '--------- เพิ่มตัวแปรของ หน้าร้านค้า เพื่อจะได้นำค่านี้ไปคำนวนหา ร้านค้าเริ่มต้น และสุดท้าย
         .NewPage '--------------------------------------------------------- ขึ้นหน้าใหม่
         Call PrintDetail2 '------------------------------------------------ เรียกฟังก์ชัน เพื่อพิมพ์ร้านค้าที่ 5 เป็นต้นไป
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
      Call Cal_Supplier(mCurr_Page_supply, pfirst_sup, plast_sup)
         
      For i = pfirst_sup To plast_sup
         If i = pfirst_sup Then
            sTableHead = "ลำดับ|จำนวน||||วงเงิน||" & mCMasterArr(i, mCol.m_SUPPLIER_NAME) & "|"
         Else
            sTableHead = sTableHead & mCMasterArr(i, mCol.m_SUPPLIER_NAME) & "|"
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

Private Sub Print_OFFICE_MAT_NAME(pIndex As Long, mRow As Long)
   On Error GoTo ErrHandle
                        
   strprint = pIndex & "|" & FormatNumber(mcArray(mRow, TCOL.T_QUANTITY), 0) _
                     & "|" & mcArray(mRow, TCOL.T_UNIT_SHORT_NAME) _
                     & "|" & mcArray(mRow, TCOL.T_OFFICE_MAT_CODE) _
                     & " " & mcArray(mRow, TCOL.T_OFFICE_MAT_NAME) & "|"
                     
   strprint = strprint & "|||"
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Print_OFFICE_MAT_NAME")
   Err.Raise gErrhandler.LastErrNo, "Print_OFFICE_MAT_NAME", gErrhandler.LastErrMsg
End Sub

Private Function Check_Col_null(pRow As Long, pColumn As Long, pSuply_ID As String) As Boolean
   On Error GoTo ErrHandle
   Dim X As Long
   Dim Chkflagnull As Boolean
   Check_Col_null = False
   
   For X = 1 To mcArray.ItemCount
      If pSuply_ID = mcArray(X, TCOL.T_OFFICE_MAT_ID) Then
         If mcArray(X, pColumn) = 0 Then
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

Private Sub PrintFooter()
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

Private Function CDBL_EX(strTemp As String) As Double
   On Error GoTo ErrHandle
   
   If Trim$(strTemp) = "" Then
      CDBL_EX = "0"
      GoTo BEFORE_EXIT
   End If
   
   CDBL_EX = CDbl(strTemp)
   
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
   Dim strPrice As String
   Dim strPRICE_NOVAT As String
   Dim strVAT_AMOUNT As String

   For j = 1 To 3
      
      
      i = 0
      i = i + 1
        
      Supp = pstart
      strVAT_TYPE = mCMasterArr(Supp, mCol.m_VAT_TYPE)
      strVAT_RATE = mCMasterArr(Supp, mCol.m_VAT_RATE)
       
      If SUM_TOTAL(Supp) > 0 Then
                
         If strVAT_TYPE = VAT_TYPE_INCLUDE_VAT Then
                
            strPrice = Format_Number(SUM_TOTAL(Supp), 2, True)
            strPRICE_NOVAT = Format_Number(((CDBL_EX(strPrice) * 100) / (100 + CDBL_EX(strVAT_RATE))), 2, True)
            strVAT_AMOUNT = Format_Number((CDBL_EX(strPrice) - CDBL_EX(strPRICE_NOVAT)), 2, True)
                
            If j = 1 Then
               strprint = "|||||||||"
            ElseIf j = 2 Then
               strprint = "|||||||||"
            ElseIf j = 3 Then
               strprint = "|||||||ราคารวมภาษี|" & strPrice & "|"
            End If
                
         ElseIf strVAT_TYPE = VAT_TYPE_EXCLUDE_VAT Then
            
            strPRICE_NOVAT = Format_Number(SUM_TOTAL(Supp), 2, True)
            strVAT_AMOUNT = Format_Number(((CDBL_EX(strVAT_RATE) * CDBL_EX(strPRICE_NOVAT)) / 100), 2, True)
            strPrice = Format_Number((CDBL_EX(strPRICE_NOVAT) + CDBL_EX(strVAT_AMOUNT)), 2, True)
            
            If j = 1 Then
               strprint = "|||||||ราคาสินค้า|" & strPRICE_NOVAT & "|"
            ElseIf j = 2 Then
               strprint = "|||||||ภาษี " & strVAT_RATE & " %|" & strVAT_AMOUNT & "|"
            ElseIf j = 3 Then
               strprint = "|||||||รวมเป็นเงิน|" & strPrice & "|"
            End If
                
         ElseIf strVAT_TYPE = VAT_TYPE_NO_VAT Then
         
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
      
      i = i + 1
      
      Supp = Supp + 1
      strVAT_TYPE = mCMasterArr(Supp, mCol.m_VAT_TYPE)
      strVAT_RATE = mCMasterArr(Supp, mCol.m_VAT_RATE)
        
      If SUM_TOTAL(Supp) > 0 Then
         
         If strVAT_TYPE = VAT_TYPE_INCLUDE_VAT Then
            
            strPrice = Format_Number(SUM_TOTAL(Supp), 2, True)
            strPRICE_NOVAT = Format_Number(((CDBL_EX(strPrice) * 100) / (100 + CDBL_EX(strVAT_RATE))), 2, True)
            strVAT_AMOUNT = Format_Number((CDBL_EX(strPrice) - CDBL_EX(strPRICE_NOVAT)), 2, True)
                
            If j = 1 Then
               strprint = strprint & "||"
            ElseIf j = 2 Then
               strprint = strprint & "||"
            ElseIf j = 3 Then
               strprint = strprint & "ราคารวมภาษี|" & strPrice & "|"
            End If
                
         ElseIf strVAT_TYPE = VAT_TYPE_EXCLUDE_VAT Then
            
            strPRICE_NOVAT = Format_Number(SUM_TOTAL(Supp), 2, True)
            strVAT_AMOUNT = Format_Number(((CDBL_EX(strVAT_RATE) * CDBL_EX(strPRICE_NOVAT)) / 100), 2, True)
            strPrice = Format_Number((CDBL_EX(strPRICE_NOVAT) + CDBL_EX(strVAT_AMOUNT)), 2, True)
            
            If j = 1 Then
               strprint = strprint & "ราคาสินค้า|" & strPRICE_NOVAT & "|"
            ElseIf j = 2 Then
               strprint = strprint & "ภาษี " & strVAT_RATE & " %|" & strVAT_AMOUNT & "|"
            ElseIf j = 3 Then
               strprint = strprint & "รวมเป็นเงิน|" & strPrice & "|"
            End If
         ElseIf strVAT_TYPE = VAT_TYPE_NO_VAT Then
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
      
      i = i + 1
      
      Supp = Supp + 1
      strVAT_TYPE = mCMasterArr(Supp, mCol.m_VAT_TYPE)
      strVAT_RATE = mCMasterArr(Supp, mCol.m_VAT_RATE)
        
      If SUM_TOTAL(Supp) > 0 Then
         If strVAT_TYPE = VAT_TYPE_INCLUDE_VAT Then
                
            strPrice = Format_Number(SUM_TOTAL(Supp), 2, True)
            strPRICE_NOVAT = Format_Number(((CDBL_EX(strPrice) * 100) / (100 + CDBL_EX(strVAT_RATE))), 2, True)
            strVAT_AMOUNT = Format_Number((CDBL_EX(strPrice) - CDBL_EX(strPRICE_NOVAT)), 2, True)
                
            If j = 1 Then
               strprint = strprint & "||"
            ElseIf j = 2 Then
               strprint = strprint & "||"
            ElseIf j = 3 Then
               strprint = strprint & "ราคารวมภาษี|" & strPrice & "|"
            End If
         ElseIf strVAT_TYPE = VAT_TYPE_EXCLUDE_VAT Then
            
            strPRICE_NOVAT = Format_Number(SUM_TOTAL(Supp), 2, True)
            strVAT_AMOUNT = Format_Number(((CDBL_EX(strVAT_RATE) * CDBL_EX(strPRICE_NOVAT)) / 100), 2, True)
            strPrice = Format_Number((CDBL_EX(strPRICE_NOVAT) + CDBL_EX(strVAT_AMOUNT)), 2, True)
            
            If j = 1 Then
               strprint = strprint & "ราคาสินค้า|" & strPRICE_NOVAT & "|"
            ElseIf j = 2 Then
               strprint = strprint & "ภาษี " & strVAT_RATE & " %|" & strVAT_AMOUNT & "|"
            ElseIf j = 3 Then
               strprint = strprint & "รวมเป็นเงิน|" & strPrice & "|"
            End If
         ElseIf strVAT_TYPE = VAT_TYPE_NO_VAT Then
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
      
      i = i + 1
        
      Supp = Supp + 1
      strVAT_TYPE = mCMasterArr(Supp, mCol.m_VAT_TYPE)
      strVAT_RATE = mCMasterArr(Supp, mCol.m_VAT_RATE)
        
      If SUM_TOTAL(Supp) > 0 Then
         If strVAT_TYPE = VAT_TYPE_INCLUDE_VAT Then
                
            strPrice = Format_Number(SUM_TOTAL(Supp), 2, True)
            strPRICE_NOVAT = Format_Number(((CDBL_EX(strPrice) * 100) / (100 + CDBL_EX(strVAT_RATE))), 2, True)
            strVAT_AMOUNT = Format_Number((CDBL_EX(strPrice) - CDBL_EX(strPRICE_NOVAT)), 2, True)
                
            If j = 1 Then
               strprint = strprint & "||"
            ElseIf j = 2 Then
               strprint = strprint & "||"
            ElseIf j = 3 Then
               strprint = strprint & "ราคารวมภาษี|" & strPrice & "|"
            End If
         ElseIf strVAT_TYPE = VAT_TYPE_EXCLUDE_VAT Then
            
            strPRICE_NOVAT = Format_Number(SUM_TOTAL(Supp), 2, True)
            strVAT_AMOUNT = Format_Number(((CDBL_EX(strVAT_RATE) * CDBL_EX(strPRICE_NOVAT)) / 100), 2, True)
            strPrice = Format_Number((CDBL_EX(strPRICE_NOVAT) + CDBL_EX(strVAT_AMOUNT)), 2, True)
            
            If j = 1 Then
               strprint = strprint & "ราคาสินค้า|" & strPRICE_NOVAT & "|"
            ElseIf j = 2 Then
               strprint = strprint & "ภาษี " & strVAT_RATE & " %|" & strVAT_AMOUNT & "|"
            ElseIf j = 3 Then
               strprint = strprint & "รวมเป็นเงิน|" & strPrice & "|"
            End If
         ElseIf strVAT_TYPE = VAT_TYPE_NO_VAT Then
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
      
      Call mVSP.AddTable(DETAIL_FORMAT, "", strprint, pCol, , , , , False)
   
   Next j
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Print_Sum_Total")
   Err.Raise gErrhandler.LastErrNo, "Print_Sum_Total", gErrhandler.LastErrMsg
End Sub

Private Function ConT_Str_Per_ROW(ByRef pstart As Long, ByRef pRow As Long, ByRef pcolj As Long)
   On Error GoTo ErrHandle
   Dim s As Long
                  
   s = pstart

   strprint = strprint & Format_Money(mcArray(pRow, pcolj)) & "|" & Format_Money(mcArray(pRow, pcolj + 4)) & "|"
   SUM_TOTAL(s) = SUM_TOTAL(s) + val(mcArray(pRow, pcolj + 4))

   s = s + 1
   If Not (s > Tot_Supplier) Then
      strprint = strprint & Format_Money(mcArray(pRow + 1, pcolj)) & "|" & Format_Money(mcArray(pRow + 1, pcolj + 4)) & "|"
      SUM_TOTAL(s) = SUM_TOTAL(s) + val(mcArray(pRow + 1, pcolj + 4))
   Else
      strprint = strprint & "||"
   End If
   
   s = s + 1
   If Not (s > Tot_Supplier) Then
      strprint = strprint & Format_Money(mcArray(pRow + 2, pcolj)) & "|" & Format_Money(mcArray(pRow + 2, pcolj + 4)) & "|"
      SUM_TOTAL(s) = SUM_TOTAL(s) + val(mcArray(pRow + 2, pcolj + 4))
   Else
      strprint = strprint & "||"
   End If
   
   s = s + 1
   If Not (s > Tot_Supplier) Then
      strprint = strprint & Format_Money(mcArray(pRow + 3, pcolj)) & "|" & Format_Money(mcArray(pRow + 3, pcolj + 4)) & "|"
      SUM_TOTAL(s) = SUM_TOTAL(s) + val(mcArray(pRow + 3, pcolj + 4))
   Else
      strprint = strprint & "||"
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ConT_Str_Per_ROW")
   Err.Raise gErrhandler.LastErrNo, "ConT_Str_Per_ROW", gErrhandler.LastErrMsg
End Function

Private Sub Cal_Supplier(ByRef pPage As Long, ByRef pfirst As Long, ByRef plast As Long)
   On Error GoTo ErrHandle
   
   pfirst = ((pPage - 1) * 4) + 1
   plast = pPage * 4
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Cal_Supplier")
   Err.Raise gErrhandler.LastErrNo, "Cal_Supplier", gErrhandler.LastErrMsg
End Sub

Private Sub PrintDetail2()
   On Error GoTo ErrHandle
   Dim m As Long
   Dim j As Long
   Dim erlngSout As Long
   Dim startY As Double
   Dim mnull As Boolean
   Dim mCurrent_Page As Long
   Dim pCur_page_Supply As Long
   Dim pStart_Sup As Long
   Dim pEnd_sup As Long
   With mVSP
      Row_index = 0
      Call Cal_Supplier(mCurr_Page_supply, pStart_Sup, pEnd_sup)
      ReDim SUM_TOTAL(pStart_Sup To pEnd_sup) As Double
      If Flag_more_Supply = True Then
         For m = pStart_Sup To mcArray.ItemCount
            mnull = True
            Row_index = Row_index + 1
            startY = .currentY
            mCurrent_Page = .CurrentPage
            Call Print_OFFICE_MAT_NAME(Row_index, m)
            
            For j = TCOL.T_OFFER_PRICE To TCOL.T_NEGO_PRICE2
               If Not Check_Col_null(m, j, mcArray(m, TCOL.T_OFFICE_MAT_ID)) Then
                  
                  Call ConT_Str_Per_ROW(pStart_Sup, m, j)
                  Call mVSP.AddTable(DETAIL_FORMAT, "", strprint, pCol())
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
            Call Print_sum_Total(pStart_Sup)
         End If
         If ToT_Page_Supp > mCurr_Page_supply Then
            Flag_more_Supply = True
            mCurr_Page_supply = mCurr_Page_supply + 1
            .NewPage
            Call PrintDetail2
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

