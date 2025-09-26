VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR413"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport

Private Const MODULE_NAME = "clsRptACCR413"
Private Const SCREEN_ID = "ACCR413"
Private Const TITLE_NAME = "ทะเบียนคุมทรัพย์สิน"
Private Const C_ORIENTATION = orLandscape

Private C_HEAD_FILE_FORMAT As String
Private COLUMN_FORMAT  As String
Private COLUMN_FORMAT2  As String
Private DETAIL_FORMAT As String

Private mCArray As CgrdArray
Private mCArray2 As CgrdArray
Private mExcel As Object
Private WithEvents mvsp As SVSP
Attribute mvsp.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean
Private m_PWidth As Long
Private m_LWidth As Long
Dim stmp As String
Private sFirst_date As String
Private sLast_date As String

Dim check As Double
Dim RowCount As Long
Dim tmpi As Long
Dim tmphead As String

Private mOffEqTypeName As String
Private mOffEqNo As String
Private mOffEqProperty As String
Private mOffEqModel As String
Private mMakeName As String
Private mSellerName As String
Private mSellerAddress As String
Private mSellerTelNo As String
Private mBudgetType As String
Private mReceiveMethod As String

Private Enum COL
   C_TYPE_NAME
   C_ASSET_NO
   C_PROPERTY_DESC
   C_MODEL_DESC
   C_SELLER_NAME
   C_SELLER_ADDRESS
   C_SELLER_TEL_NO
   C_BUDGET_TYPE
   C_RECEIVE_METHOD
   C_ASSET_NAME
   C_RECEIVE_DATE
   C_DOC_NO
   C_DOC_DATE
   C_USEFUL_LIFE
   C_DEPREC_VALUE
   C_MONTH_COUNT
   C_PRICE
   C_MAKE_NAME
   C_ITEM_ID
   C_COUNT
End Enum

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
   Set mCArray = Nothing
   Set mCArray2 = Nothing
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

Private Function clsReport_ExcelPrint(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mExcel Is Nothing Then Exit Function
   clsReport_ExcelPrint = ExcelPrint(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ExcelPrint")
   Err.Raise gErrhandler.LastErrNo, "clsReport_ExcelPrint", gErrhandler.LastErrMsg
End Function

Public Function ExcelPrint(errcode As Long) As Boolean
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
   Set mvsp = RHS
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_VSPrinter")
   Err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_VSPrinter", gErrhandler.LastErrMsg
End Property

Private Function clsReport_Previews(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mvsp Is Nothing Then Exit Function
   clsReport_Previews = Previews(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mvsp Is Nothing Then Exit Function
   clsReport_Prints = Prints(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function

Public Function Previews(errcode As Long) As Boolean
On Error GoTo ErrHandle
       
      Call GetData(errcode)
         If errcode = RET_OK Or errcode = RET_DATA_NOT_FOUND Then
            Call PrintDetail
            Previews = True
         End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   Err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Public Function Prints(errcode As Long) As Boolean
On Error GoTo ErrHandle


   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   Err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg
End Function

Private Function GetData(errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim pData() As String
Dim pSASD As Long
Dim rcode As Long
Dim i As Long
Dim j As Long
Dim cls As clsPipeData
Dim RowCount As Long

GetData = False

   Set mCArray = New CgrdArray
   Call mCArray.init(COL.C_COUNT)
   Set cls = New clsPipeData
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   
   If Not SASDAddVar(gSaSc, pSASD, "DATA_GROUP", mParam("DATA_GROUP")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ASSET_TYPE_ID", mParam("ASSET_TYPE_ID")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REC_DATE_FR", DateDMY2YMD(mParam("REC_DATE_FR"))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REC_DATE_TO", DateDMY2YMD(mParam("REC_DATE_TO"))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ASSET_NO_FR", mParam("ASSET_NO_FR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ASSET_NO_TO", mParam("ASSET_NO_TO")) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A4_RepACCR413", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   

'   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   RowCount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))

   Set cls = New clsPipeData
   Call cls.init(gSaSc, ColumnPipe, RowCount, COL.C_COUNT, rcode)
   Call cls.SetValue(COL.C_TYPE_NAME, "TYPE_NAME")
   Call cls.SetValue(COL.C_ASSET_NO, "ASSET_NO")
   Call cls.SetValue(COL.C_PROPERTY_DESC, "PROPERTY_DESC")
   Call cls.SetValue(COL.C_MODEL_DESC, "MODEL_DESC")
   Call cls.SetValue(COL.C_SELLER_NAME, "SELLER_NAME")
   Call cls.SetValue(COL.C_SELLER_ADDRESS, "SELLER_ADDRESS")
   Call cls.SetValue(COL.C_SELLER_TEL_NO, "SELLER_TEL_NO")
   Call cls.SetValue(COL.C_BUDGET_TYPE, "BUDGET_TYPE")
   Call cls.SetValue(COL.C_RECEIVE_METHOD, "RECEIVE_METHOD")
   Call cls.SetValue(COL.C_ASSET_NAME, "ASSET_NAME")
   Call cls.SetValue(COL.C_RECEIVE_DATE, "RECEIVE_DATE")
   Call cls.SetValue(COL.C_DOC_NO, "DOC_NO")
   Call cls.SetValue(COL.C_DOC_DATE, "DOC_DATE")
   Call cls.SetValue(COL.C_PRICE, "PRICE")
   Call cls.SetValue(COL.C_USEFUL_LIFE, "USEFUL_LIFE")
   Call cls.SetValue(COL.C_DEPREC_VALUE, "DEPREC_VALUE")
   Call cls.SetValue(COL.C_MONTH_COUNT, "MONTH_COUNT")
   Call cls.SetValue(COL.C_MAKE_NAME, "MAKE_NAME")
   Call cls.SetValue(COL.C_ITEM_ID, "ITEM_ID")

'    'Output
   For i = 0 To RowCount - 1
      ReDim pData(COL.C_COUNT) As String
      ReDim pData(0 To COL.C_COUNT) As String
      pData(COL.C_TYPE_NAME) = cls.GetValue(COL.C_TYPE_NAME)
      pData(COL.C_ASSET_NO) = cls.GetValue(COL.C_ASSET_NO)
      pData(COL.C_PROPERTY_DESC) = cls.GetValue(COL.C_PROPERTY_DESC)
      pData(COL.C_MODEL_DESC) = cls.GetValue(COL.C_MODEL_DESC)
      pData(COL.C_SELLER_NAME) = cls.GetValue(COL.C_SELLER_NAME)
      pData(COL.C_SELLER_ADDRESS) = cls.GetValue(COL.C_SELLER_ADDRESS)
      pData(COL.C_SELLER_TEL_NO) = cls.GetValue(COL.C_SELLER_TEL_NO)
      pData(COL.C_BUDGET_TYPE) = cls.GetValue(COL.C_BUDGET_TYPE)
      pData(COL.C_RECEIVE_METHOD) = cls.GetValue(COL.C_RECEIVE_METHOD)
      pData(COL.C_ASSET_NAME) = cls.GetValue(COL.C_ASSET_NAME)
      pData(COL.C_RECEIVE_DATE) = ThaiDate(cls.GetValue(COL.C_RECEIVE_DATE))
      pData(COL.C_DOC_NO) = cls.GetValue(COL.C_DOC_NO)
      pData(COL.C_DOC_DATE) = ThaiDate(cls.GetValue(COL.C_DOC_DATE))
      pData(COL.C_PRICE) = cls.GetValue(COL.C_PRICE)
      pData(COL.C_USEFUL_LIFE) = cls.GetValue(COL.C_USEFUL_LIFE)
      pData(COL.C_DEPREC_VALUE) = cls.GetValue(COL.C_DEPREC_VALUE)
      pData(COL.C_MONTH_COUNT) = cls.GetValue(COL.C_MONTH_COUNT)
      pData(COL.C_MAKE_NAME) = cls.GetValue(COL.C_MAKE_NAME)
      pData(COL.C_ITEM_ID) = cls.GetValue(COL.C_ITEM_ID)
      
      mCArray.Add pData
   Next i

   GetData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Sub PrintDetail()
On Error GoTo ErrHandle
   Dim pic As IPictureDisp
   Dim i As Long
   Dim strprint As String
   Dim pcol() As Long
   Dim tmpDate As String
   Dim strDate As String
   Dim oldReqname As String
   Dim count As Long
   
   Dim itemID As String
   Dim offEqNo As String
   Dim deprecAccr As Double
   Dim assetNetValue As Double
   Dim price As Double
   Dim deprecValue As Double
   Dim strPrice As String
   Dim seqNo As Integer
   Dim currY As Double
   Dim strLife As String

      C_HEAD_FILE_FORMAT = "^100|;"
      COLUMN_FORMAT = "^7|^8|^20|^5|^8|^8|^5|^7|^8|^8|^8|^8|;"
      DETAIL_FORMAT = "^7|<8|<20|^5|>8|>8|^5|>7|>8|>8|>8|<8|;"

     With mvsp
      .Orientation = C_ORIENTATION
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      
      m_PWidth = mvsp.PageWidth
      m_LWidth = m_PWidth - mvsp.MarginLeft - mvsp.MarginRight
      
      mOffEqTypeName = mCArray(1, COL.C_TYPE_NAME)
      mOffEqNo = mCArray(1, COL.C_ASSET_NO)
      mOffEqProperty = mCArray(1, COL.C_PROPERTY_DESC)
      mOffEqModel = mCArray(1, COL.C_MODEL_DESC)
      mMakeName = mCArray(1, COL.C_MAKE_NAME)
      mSellerName = mCArray(1, COL.C_SELLER_NAME)
      mSellerAddress = mCArray(1, COL.C_SELLER_ADDRESS)
      mSellerTelNo = mCArray(1, COL.C_SELLER_TEL_NO)
      mBudgetType = mCArray(1, COL.C_BUDGET_TYPE)
      mReceiveMethod = mCArray(1, COL.C_RECEIVE_METHOD)
      
'/////////////////////////////////StartDoc//////////////////////////////////////
      .StartDoc (True)
      
         .FontName = G_FONTNAMEDETAIL
         .FontSize = G_FONTSIZEDETAIL
         .FontBold = G_FONTBOLDDETAIL
         .TableBorder = tbColumns
         count = 0

         .FontBold = False

      '=======================================
         offEqNo = mCArray(1, COL.C_ASSET_NO)
         itemID = mCArray(1, COL.C_ITEM_ID)
         deprecValue = 0
         deprecAccr = 0
         assetNetValue = ToDbl(mCArray(1, COL.C_PRICE))
         strPrice = Format_Money2(mCArray(1, COL.C_PRICE))
         seqNo = 0
         For i = 1 To mCArray.ItemCount
            If itemID <> mCArray(i, COL.C_ITEM_ID) Then
               Call DrawLineHorizonSpecial(mvsp, pcol(), DETAIL_FORMAT, 1, 12)
                mOffEqTypeName = mCArray(i, COL.C_TYPE_NAME)
                mOffEqNo = mCArray(i, COL.C_ASSET_NO)
                mOffEqProperty = mCArray(i, COL.C_PROPERTY_DESC)
                mOffEqModel = mCArray(i, COL.C_MODEL_DESC)
                mMakeName = mCArray(i, COL.C_MAKE_NAME)
                mSellerName = mCArray(i, COL.C_SELLER_NAME)
                mSellerAddress = mCArray(i, COL.C_SELLER_ADDRESS)
                mSellerTelNo = mCArray(i, COL.C_SELLER_TEL_NO)
                mBudgetType = mCArray(i, COL.C_BUDGET_TYPE)
                mReceiveMethod = mCArray(i, COL.C_RECEIVE_METHOD)
               mvsp.NewPage
               deprecValue = 0
               deprecAccr = 0
               assetNetValue = ToDbl(mCArray(i, COL.C_PRICE))
               strPrice = Format_Money2(mCArray(i, COL.C_PRICE))
               seqNo = 0
            End If
            
            seqNo = seqNo + 1
            offEqNo = mCArray(i, COL.C_ASSET_NO)
            itemID = mCArray(i, COL.C_ITEM_ID)
            
            If seqNo = 2 Then
               deprecValue = ToDbl(mCArray(i, COL.C_DEPREC_VALUE))
               deprecAccr = ToDbl(mCArray(i, COL.C_DEPREC_VALUE))
               assetNetValue = assetNetValue - deprecValue
               deprecValue = 0
            ElseIf seqNo > 2 Then
               deprecValue = ToDbl(mCArray(i, COL.C_DEPREC_VALUE))
               deprecAccr = deprecAccr + ToDbl(mCArray(i, COL.C_DEPREC_VALUE))
               assetNetValue = assetNetValue - deprecValue
            End If
            
            currY = .currentY
            
            strprint = mCArray(i, COL.C_RECEIVE_DATE) & "|" & _
                        mCArray(i, COL.C_DOC_NO) & vbNewLine & mCArray(i, COL.C_DOC_DATE) & "|" & _
                        mCArray(i, COL.C_ASSET_NAME) & "|" & _
                        IIf(seqNo = 1, "1|", "|") & _
                        strPrice & "|" & _
                        strPrice & "|" & _
                        mCArray(i, COL.C_USEFUL_LIFE) & "|" & _
                        "|" & _
                        Format_Money2("" & deprecValue) & "|" & _
                        Format_Money2("" & deprecAccr) & "|" & _
                        Format_Money2("" & assetNetValue) & "|" & _
                        ";"
            strPrice = ""
            Call .AddTable_MAdj(DETAIL_FORMAT, strprint, pcol(), "")
            Call DrawLineVerticalSpecial(mvsp, pcol(), DETAIL_FORMAT, 1, currY, .currentY)
            Call DrawLineVerticalSpecial(mvsp, pcol(), DETAIL_FORMAT, 13, currY, .currentY)
            check = i

                mOffEqTypeName = mCArray(i, COL.C_TYPE_NAME)
                mOffEqNo = mCArray(i, COL.C_ASSET_NO)
                mOffEqProperty = mCArray(i, COL.C_PROPERTY_DESC)
                mOffEqModel = mCArray(i, COL.C_MODEL_DESC)
                mMakeName = mCArray(i, COL.C_MAKE_NAME)
                mSellerName = mCArray(i, COL.C_SELLER_NAME)
                mSellerAddress = mCArray(i, COL.C_SELLER_ADDRESS)
                mSellerTelNo = mCArray(i, COL.C_SELLER_TEL_NO)
                mBudgetType = mCArray(i, COL.C_BUDGET_TYPE)
                mReceiveMethod = mCArray(i, COL.C_RECEIVE_METHOD)

          Next i
         
         Call DrawLineHorizonSpecial(mvsp, pcol(), DETAIL_FORMAT, 1, 12)
'==========================================================


         
      .EndDoc
      Call PrintOverlayPageNo(mvsp)
      
   '///////////////////////////////  EndDoc  ///////////////////////////////////
   End With


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   Err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
End Sub

Private Sub mvsp_EndPage()
   Call PrintFooterGlobal(mvsp, SCREEN_ID)
End Sub

Private Sub mvsp_NewPage()
On Error GoTo ErrHandle
   Dim TextAlign As TextAlignSettings
   Dim blnFItalic As Boolean
   Dim blnFUnderLine As Boolean
   Dim blnFBold As Boolean
   Dim intFSize As Integer
   Dim tblBorder As TableBorderSettings
   Dim strTmp As String
   Dim strDate As String
   Dim pcol() As Long
   Dim strFormat As String
   Dim i As Integer
   Dim Wingdings2 As String
   Dim currY As Variant

   Wingdings2 = "Wingdings 2"

   With mvsp
      
            
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder
      
      .FontName = G_FONTNAMETOP
      
      .TableBorder = tbNone
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = False
      currY = .currentY
      .currentY = 150

      Call .AddTable("85|>15;", "", "|พ 3-01;", pcol())
      Call .AddTable("85|>15;", "", "|เริ่มใช้ ส.ค.2546;", pcol())

      .currentY = currY
      
      .FontSize = G_FONTSIZETOP + 2
      .FontBold = G_FONTBOLDTOP

      Call .AddTable("^100|;", "", "ทะเบียนคุมทรัพย์สิน|;", pcol())
      
      .FontSize = G_SRH_FONTSIZEHEADER
      .FontBold = False
      
      
      
      Call .AddTable(">85|<15|;", "", "ส่วนราชการ|กรมทางหลวง;", pcol())
      Call .AddTable(">85|<15|;", "", "หน่วยงาน|สำนักเครื่องกลและสื่อสาร;", pcol())
      
      strTmp = "ประเภท|" & mOffEqTypeName & "|รหัส|" & mOffEqNo & "|ลักษณะ/คุณสมบัติ|" & mOffEqProperty & "|รุ่นแบบ|" & mOffEqModel & "|ยี่ห้อ|" & mMakeName & ";"
      Call .AddTable("<5|<20|<5|<15|<10|<15|<5|<10|<3|<12;", "", strTmp, pcol())
      
      strTmp = "สถานที่ตั้ง/หน่วยงานผู้รับผิดชอบ|" & _
               gUser.Org_ADDR_NO & _
               IIf(Len(gUser.Org_ADDR_MOO) <> 0, " หมู่ " & gUser.Org_ADDR_MOO, "") & _
               IIf(Len(gUser.Org_ADDR_ROAD) <> 0, "ถนน" & gUser.Org_ADDR_ROAD, "") & _
               " " & gUser.Org_ADDR_TUMBON & " " & gUser.Org_ADDR_AMPHUR & " " & gUser.PRV_NAME & " " & gUser.Org_ADDR_POSTCODE & _
               "|ชื่อผู้ขาย/ผู้รับจ้าง/ผู้บริจาค|" & mSellerName & ";"
      Call .AddTable("<17|<33|<15|<35;", "", strTmp, pcol())
      
      strTmp = "ที่อยู่|" & mSellerAddress & "|โทร|" & mSellerTelNo & ";"
      Call .AddTable("<10|<40|<10|<40;", "", strTmp, pcol())
      
      .StartTable
         strFormat = "<8|<3|<12|<3|<12|<3|<12|<3|<12|<3|<12|<3|<14;"
         strTmp = "ประเภทเงิน||เงินงบประมาณ||เงินนอกงบประมาณ||เงินบริจาค/เงินช่วยเหลือ||อื่นๆ||||;"
         Call .AddTable(strFormat, "", strTmp, pcol())
         For i = 1 To 4
            If val(mBudgetType) = i Then
               Call .TableCell(Chr(82), tcText, 1, i * 2)
               Call .TableCell(Wingdings2, tcFontName, 1, i * 2)
            Else
               Call .TableCell(Chr(163), tcText, 1, i * 2)
               Call .TableCell(Wingdings2, tcFontName, 1, i * 2)
            End If
         Next
         strTmp = "วิธีการได้มา||ตกลงราคา||สอบราคา||ประกวดราคา||วิธีพิเศษ||รับบริจาค||อื่นๆ;"
         Call .AddTable(strFormat, "", strTmp, pcol())
         For i = 1 To 6
            If val(mReceiveMethod) = i Then
               Call .TableCell(Chr(82), tcText, 2, i * 2)
               Call .TableCell(Wingdings2, tcFontName, 2, i * 2)
            Else
               Call .TableCell(Chr(163), tcText, 2, i * 2)
               Call .TableCell(Wingdings2, tcFontName, 2, i * 2)
            End If
         Next
      
      
      .EndTable
      
'      .StartTable
'         Call .AddTable("^25|^50|>25|;", "", "||วันที่พิมพ์" & GetServerUserDate(True) & ";", pcol())
'         Call .TableCell(False, tcFontBold, 1, 3)
'         Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 3)
'      .EndTable

      Call .FreeLine
      
'      .FontSize = G_FONTSIZETOP - 4
'      strTmp = "เงื่อนไข :  ปีงบประมาณ " & mParam("BUDGET_YEAR")
'      strTmp = strTmp & "|;"

      .TableBorder = tbAll
      
      strTmp = "วันเดือนปี|ที่เอกสาร|รายการ|จำนวน หน่วย|ราคาต่อหน่วย/ชุด/กลุ่ม|มูลค่ารวม|อายุ ใช้งาน|อัตรา" & vbNewLine & "ค่าเสื่อมราคา|ค่าเสื่อมราคา ประจำปี|ค่าเสื่อมราคา สะสม|มูลค่าสุทธิ|หมายเหตุ;"
      Call .AddTable(COLUMN_FORMAT, "", strTmp, pcol())

       'If check <= mCArray.ItemCount Then Call PrintHeader
      .TableBorder = tblBorder
      .FontSize = intFSize
      .FontBold = blnFBold
   End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mvsp_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mvsp_NewPage", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeader()
On Error GoTo ErrHandle


Dim pcol() As Long
Dim tbdTemp As TableBorderSettings
Dim strprint  As String
Dim sTableHead As String

Dim i As Long
   If Not mblnPrintHeader Then Exit Sub
   
   With mvsp
   mvsp.FontName = G_FONTNAMEHEADER
   mvsp.FontSize = G_FONTSIZEHEADER
   mvsp.FontBold = True
   tbdTemp = mvsp.TableBorder
   mvsp.TableBorder = tbAll
   
      
      
   strprint = "ลำดับที่|รายการ|ยอดคงเหลือ (บาท)"
   Call .AddTable_MAdj(COLUMN_FORMAT, strprint, pcol(), "")
   End With

   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub












