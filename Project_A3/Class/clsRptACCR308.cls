VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR308"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport

Private Const MODULE_NAME = "clsRptACCR308"
Private Const SCREEN_ID = "ACCR308"
Private Const TITLE_NAME = "ทะเบียนคุมฏีกาจ่าย"
Private Const C_ORIENTATION = orLandscape

Private C_HEAD_FILE_FORMAT As String   '= "<100;"
Private COLUMN_FORMAT  As String  '= "^4|^7|^8|^8|^12|^26|^26|^9;"
Private DETAIL_FORMAT As String '= "^!10|^!50|<!20|^!20;"

Private mCArray As CgrdArray
Private mExcel As Object
Private WithEvents mvsp As SVSP
Attribute mvsp.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean
Private m_PWidth As Long
Private m_LWidth As Long
Private sLAST_DATE As String

Dim Rowcount As Long
Dim tmpi As Long
Dim tmphead As String

Dim isLastPage As Boolean


Private Enum COL
   REQ_NO
   SAP_R3_NO
   TOTAL_DOC_AMT
   TOTAL_DOC_AMT_NOVAT
   TOTAL_TAX_AMT
   TOTAL_FINE_AMT
   TOTAL_REQ_AMT
   CHEQUE_NO
   PAY_DATE
   SELLER_RECEIPT_NO
   SELLER_RECEIPT_DATE
   TAX_DOC_NO
   REQ_NAME
   MONEY_RECEIVE_DATE
   PAY_SAP_R3_NO
   Req_Type
   SELLER_RECEIPT_DATE_TO
   count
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

Private Function clsReport_ExcelPrint(errCode As Long) As Boolean
On Error GoTo ErrHandle
   If mExcel Is Nothing Then Exit Function
   clsReport_ExcelPrint = ExcelPrint(errCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ExcelPrint")
   Err.Raise gErrhandler.LastErrNo, "clsReport_ExcelPrint", gErrhandler.LastErrMsg
End Function

Public Function ExcelPrint(errCode As Long) As Boolean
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

Private Function clsReport_Previews(errCode As Long) As Boolean
On Error GoTo ErrHandle
   If mvsp Is Nothing Then Exit Function
   clsReport_Previews = Previews(errCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(errCode As Long) As Boolean
On Error GoTo ErrHandle
   If mvsp Is Nothing Then Exit Function
   clsReport_Prints = Prints(errCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function
Public Function Previews(errCode As Long) As Boolean
On Error GoTo ErrHandle

'   Set mcgrdArray = New CgrdArray
       
     Call GetData(errCode)
   If errCode = RET_OK Or errCode = RET_DATA_NOT_FOUND Then
     Call PrintDetail
     Previews = True
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   Err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Public Function Prints(errCode As Long) As Boolean
On Error GoTo ErrHandle
   'Prints = Operate(False, ErrCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   Err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg
End Function

Private Function GetData(errCode As Long) As Boolean
On Error GoTo ErrHandle
Dim pData() As String
Dim pSASD As Long
Dim rcode As Long
Dim i As Long
Dim j As Long
Dim cls As clsPipeData
Dim Rowcount As Long

GetData = False

   Set mCArray = New CgrdArray
   Call mCArray.Init(COL.count)
   Set cls = New clsPipeData
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mParam("ORG_ID")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FROM_DATE", DateDMY2YMD(mParam("FROM_DATE"))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TO_DATE", DateDMY2YMD(mParam("TO_DATE"))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FROM_REQ_NO", mParam("FROM_REQ_NO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TO_REQ_NO", mParam("TO_REQ_NO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REQ_TYPE", mParam("REQ_TYPE")) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A3_RptACCR308", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   
    'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   Rowcount = val(SASDGetValue(gSaSc, rcode, "RECORD_CNT"))
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, ColumnPipe, Rowcount, COL.count, rcode)
   Call cls.SetValue(COL.REQ_NO, "REQ_NO")
   Call cls.SetValue(COL.SAP_R3_NO, "SAP_R3_NO")
   Call cls.SetValue(COL.TOTAL_DOC_AMT, "TOTAL_DOC_AMT")
   Call cls.SetValue(COL.TOTAL_DOC_AMT_NOVAT, "TOTAL_DOC_AMT_NOVAT")
   Call cls.SetValue(COL.TOTAL_TAX_AMT, "TOTAL_TAX_AMT")
   Call cls.SetValue(COL.TOTAL_FINE_AMT, "TOTAL_FINE_AMT")
   Call cls.SetValue(COL.TOTAL_REQ_AMT, "TOTAL_REQ_AMT")
   Call cls.SetValue(COL.CHEQUE_NO, "CHEQUE_NO")
   Call cls.SetValue(COL.PAY_DATE, "PAY_DATE")
   Call cls.SetValue(COL.SELLER_RECEIPT_NO, "SELLER_RECEIPT_NO")
   Call cls.SetValue(COL.SELLER_RECEIPT_DATE, "SELLER_RECEIPT_DATE")
   Call cls.SetValue(COL.TAX_DOC_NO, "TAX_DOC_NO")
   Call cls.SetValue(COL.REQ_NAME, "REQ_NAME")
   Call cls.SetValue(COL.MONEY_RECEIVE_DATE, "MONEY_RECEIVE_DATE")
   Call cls.SetValue(COL.PAY_SAP_R3_NO, "PAY_SAP_R3_NO")
   Call cls.SetValue(COL.Req_Type, "REQ_TYPE")
   Call cls.SetValue(COL.SELLER_RECEIPT_DATE_TO, "SELLER_RECEIPT_DATE_TO")
   
   'Output
   For i = 0 To Rowcount - 1
      ReDim pData(COL.count) As String
      ReDim pData(0 To COL.count) As String
      pData(COL.REQ_NO) = cls.GetValue(COL.REQ_NO)
      pData(COL.SAP_R3_NO) = cls.GetValue(COL.SAP_R3_NO)
      pData(COL.TOTAL_DOC_AMT) = cls.GetValue(COL.TOTAL_DOC_AMT)
      pData(COL.TOTAL_DOC_AMT_NOVAT) = cls.GetValue(COL.TOTAL_DOC_AMT_NOVAT)
      pData(COL.TOTAL_TAX_AMT) = cls.GetValue(COL.TOTAL_TAX_AMT)
      pData(COL.TOTAL_FINE_AMT) = cls.GetValue(COL.TOTAL_FINE_AMT)
      pData(COL.TOTAL_REQ_AMT) = cls.GetValue(COL.TOTAL_REQ_AMT)
      pData(COL.CHEQUE_NO) = cls.GetValue(COL.CHEQUE_NO)
      pData(COL.PAY_DATE) = cls.GetValue(COL.PAY_DATE)
      pData(COL.SELLER_RECEIPT_NO) = cls.GetValue(COL.SELLER_RECEIPT_NO)
      pData(COL.SELLER_RECEIPT_DATE) = cls.GetValue(COL.SELLER_RECEIPT_DATE)
      pData(COL.TAX_DOC_NO) = cls.GetValue(COL.TAX_DOC_NO)
      pData(COL.REQ_NAME) = cls.GetValue(COL.REQ_NAME)
      pData(COL.MONEY_RECEIVE_DATE) = cls.GetValue(COL.MONEY_RECEIVE_DATE)
      pData(COL.PAY_SAP_R3_NO) = cls.GetValue(COL.PAY_SAP_R3_NO)
      pData(COL.Req_Type) = cls.GetValue(COL.Req_Type)
      pData(COL.SELLER_RECEIPT_DATE_TO) = cls.GetValue(COL.SELLER_RECEIPT_DATE_TO)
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
   Dim oldReqNo As String
   Dim count As Long
   Dim COLUMN_ADJUST As String
   Dim rcpDateTo As String

   C_HEAD_FILE_FORMAT = "^100|;"
   COLUMN_FORMAT = "^3|^7|^7|^7|^6|^5|^4|^7|^5|^6|^7|^6|^4|^8|^5|^6|^!7;"
   DETAIL_FORMAT = "^3|^7|^7|>7|>6|>5|>4|>7|^5|^6|<7|^6|^4|<8|^5|^6|^7;"
   COLUMN_ADJUST = "0|0|0|0|0|0|0|0|0|0.95|0|0.95|0|0.9|0|0|0|;"

   With mvsp
      .Orientation = C_ORIENTATION
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = 400  'G_MARGINLEFT
      .MarginRight = 300 'G_MARGINRIGHT
      
      m_PWidth = mvsp.PageWidth
      m_LWidth = m_PWidth - mvsp.MarginLeft - mvsp.MarginRight
      
      '/////////////////////////////////StartDoc//////////////////////////////////////
      .StartDoc (True)
      
      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL - 1
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbAll
      count = 1
         
      For i = 1 To mCArray.ItemCount
         
         If oldReqNo <> mCArray(i, COL.REQ_NO) Then
            oldReqNo = mCArray(i, COL.REQ_NO)
            strprint = count & "|" & mCArray(i, COL.REQ_NO) & "|" & mCArray(i, COL.SAP_R3_NO) & _
                    "|" & Format_Money(mCArray(i, COL.TOTAL_DOC_AMT)) & "|" & Format_Money( _
                    mCArray(i, COL.TOTAL_DOC_AMT_NOVAT)) & "|" & Format_Money(mCArray(i, _
                    COL.TOTAL_TAX_AMT)) & "|" & Format_Money(mCArray(i, COL.TOTAL_FINE_AMT)) & "|"
            count = count + 1
         Else
            strprint = "|||||||"
         End If
                                  
         If mCArray(i, COL.SELLER_RECEIPT_DATE_TO) <> "" And mCArray(i, _
                 COL.SELLER_RECEIPT_DATE_TO) <> mCArray(i, COL.SELLER_RECEIPT_DATE) Then
            rcpDateTo = ", " & ThaiShortDate2(mCArray(i, COL.SELLER_RECEIPT_DATE_TO))
         Else
            rcpDateTo = ""
         End If
            
         strprint = strprint + Format_Money(mCArray(i, COL.TOTAL_REQ_AMT)) & "|" & mCArray(i, _
                 COL.CHEQUE_NO) & "|" & ThaiShortDate2(mCArray(i, COL.PAY_DATE)) & "|" & mCArray( _
                 i, COL.SELLER_RECEIPT_NO) & "|" & ThaiShortDate2(mCArray(i, _
                 COL.SELLER_RECEIPT_DATE)) & rcpDateTo & "|" & mCArray(i, COL.TAX_DOC_NO) & "|" & _
                 IIf(Trim$(mCArray(i, COL.REQ_NAME)) = ",", "", mCArray(i, COL.REQ_NAME)) & "||" _
                 & ThaiShortDate2(mCArray(i, COL.MONEY_RECEIVE_DATE)) & "|" & mCArray(i, _
                 COL.PAY_SAP_R3_NO) & "|;"
   
         'Call .AddTable_MAdj(DETAIL_FORMAT, strprint, pcol(), COLUMN_ADJUST)
         Call .AddTable(DETAIL_FORMAT, "", strprint, pcol(), blEnableNewThaiCutManual:=True, AdjFormat:=COLUMN_ADJUST)

      Next i
      
      isLastPage = True
      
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
   mvsp.CancelPrintFile = Not isLastPage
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
   Dim strBudget As String
   Dim strDate As String
   Dim pcol() As Long
   Dim strFormat As String
   
   With mvsp
      If .CurrentPage <> 1 Then
         .CancelPrintFile = True
      End If
   
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder
      
      
      .TableBorder = tbNone
      
      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP + 4
      .FontBold = G_FONTBOLDTOP


      Call .AddTable("^100|;", "", "ทะเบียนคุมฎีกาจ่าย|;", pcol())
      
      .StartTable
         Call .AddTable("^26|^48|>26|;", "", "|" & mParam("ORG_NAME") & "|วันที่พิมพ์ : " & GetServerUserDate(True) & ";", pcol())

         Call .TableCell(False, tcFontBold, 1, 3)
         Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 3)
      .EndTable

      If mParam("FROM_DATE") <> gConstMskDate Or mParam("TO_DATE") <> gConstMskDate Then
         Call .AddTable("^100|;", "", "วันที่จ่าย " & ThaiLongDate(DateDMY2YMD(mParam("FROM_DATE"))) & IIf(mParam("FROM_DATE") = mParam("TO_DATE"), "", " - " & ThaiLongDate(DateDMY2YMD(mParam("TO_DATE")))) & "|;", pcol())
      End If
   
      Call .FreeLine
      
      .FontSize = G_FONTSIZETOP - 4
      .FontBold = False
      strDate = "เงื่อนไข :"
      If mParam("FROM_REQ_NO") <> "" Then strDate = strDate & " เลขที่ฎีกา " & mParam("FROM_REQ_NO") & IIf(mParam("FROM_REQ_NO") = mParam("TO_REQ_NO"), "", " ถึง " & mParam("TO_REQ_NO"))
      If mParam("FROM_REQ_NO") <> "" And mParam("REQ_TYPE") <> "" Then strDate = strDate & ", "
      If mParam("REQ_TYPE") <> "" Then strDate = strDate & "ประเภท  " & mParam("REQ_TYPE_NAME")
      Call .AddTable("<100|;", "", strDate & "|;", pcol())
      Call PrintHeader

      .TableBorder = tblBorder
      .FontSize = intFSize
      .FontBold = blnFBold
      
      .CancelPrintFile = False
      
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
Dim startY As Double

Dim i As Long
   If Not mblnPrintHeader Then Exit Sub
   
   
   mvsp.FontName = G_FONTNAMEHEADER
   mvsp.FontSize = G_FONTSIZEHEADER - 1
   mvsp.FontBold = True
   startY = mvsp.currentY
   tbdTemp = mvsp.TableBorder
   mvsp.TableBorder = tbColumns
   mvsp.TextAlign = taCenterMiddle
   
   mvsp.StartTable
   
   
      Call DrawLineHorizonSpecial(mvsp, pcol(), COLUMN_FORMAT, 1, 17)
      strprint = "ลำ|เลขที่|เลขที่|จำนวนเงิน|มูลค่า|ภาษีหัก|ค่าปรับ|จำนวนเงิน|เลขที่เช็ค|วันที่โอน|เลขที่|วันที่|เลขที่|ผู้รับเงิน|รายมือ|วันที่|เลขที่|"
      Call mvsp.AddTable(COLUMN_FORMAT, "", strprint, pcol())
      strprint = "ดับ|ฎีกา|เอกสาร|ขอเบิก|สินค้า|หัก ณ||ที่ขอรับ||/วันที่เช็ค|ใบเสร็จ|ใบเสร็จ|ใบ||ชื่อ|รับเช็ค|เอกสาร|"
      Call mvsp.AddTable(COLUMN_FORMAT, "", strprint, pcol())
      strprint = "ที่||ตั้งเบิก||/บริการ|ที่จ่าย|||||รับเงิน|รับเงิน|รับรอง||ผู้รับเงิน||จ่าย|"
      Call mvsp.AddTable(COLUMN_FORMAT, "", strprint, pcol())
      strprint = "||(ขบ03)||||||||||ภาษี||||(ขจ05)|"
      Call mvsp.AddTable(COLUMN_FORMAT, "", strprint, pcol())
     
   mvsp.EndTable
   
   Call DrawLineVerticalSpecial(mvsp, pcol(), COLUMN_FORMAT, 1, startY, mvsp.currentY)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub





