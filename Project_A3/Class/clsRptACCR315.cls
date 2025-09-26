VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR315"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport

Private Const MODULE_NAME = "clsRptACCR315"
Private Const SCREEN_ID = "ACCR315"
Private Const TITLE_NAME = "รายงานภาษีซื้อ"
Private Const C_ORIENTATION = orPortrait

Private C_HEAD_FILE_FORMAT As String   '= "<100;"
Private COLUMN_FORMAT  As String  '= "^4|^7|^8|^8|^12|^26|^26|^9;"
Private COLUMN_FORMAT2  As String  '= "^4|^7|^8|^8|^12|^26|^26|^9;"
Private COLUMN_FORMAT3  As String
Private DETAIL_FORMAT As String '= "^!10|^!50|<!20|^!20;"
Private HEAD_FORMAT As String
Private mCArray_Detail As CgrdArray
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
Private mCollection As Collection
Dim rowCount As Long
Dim tmpSUM As Long
Dim tmpTaxID As String
Dim sTmpStr As String


Private Enum COL
ORG_NAME
TAX_ID
ROW_COUNT_D
SELLER_RECEIPT_DATE
SELLER_RECEIPT_NO
supplier_name
DOC_AMT
VAT_AMT
count
End Enum

Private Enum COL_DETAIL
acc_code = 0
DR_AMT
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
Dim cls2 As clsPipeData
Dim rowCount As Long
Dim rowcount2 As Long

GetData = False
   
   Set mCArray_Detail = New CgrdArray
   Set mCArray = New CgrdArray
   Set mCollection = New Collection
   
   Call mCArray.Init(COL.count)
   Call mCArray_Detail.Init(COL_DETAIL.count)
   Set cls = New clsPipeData
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mParam("ORG_ID")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "YYYY", mParam("YYYY")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "MM", mParam("MM")) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A3_RptACCR315", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
     'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   rowCount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT_D"))
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, ColumnPipe, rowCount, COL.count, rcode)
   Call cls.SetValue(COL.ORG_NAME, "ORG_NAME")
   Call cls.SetValue(COL.TAX_ID, "TAX_ID")
   Call cls.SetValue(COL.ROW_COUNT_D, "ROW_COUNT_D")
   Call cls.SetValue(COL.SELLER_RECEIPT_DATE, "SELLER_RECEIPT_DATE")
   Call cls.SetValue(COL.SELLER_RECEIPT_NO, "SELLER_RECEIPT_NO")
   Call cls.SetValue(COL.supplier_name, "SUPPLIER_NAME")
   Call cls.SetValue(COL.DOC_AMT, "DOC_AMT")
   Call cls.SetValue(COL.VAT_AMT, "VAT_AMT")
   

     
   'Output

   For i = 0 To rowCount - 1
      ReDim pData(COL.count) As String
      ReDim pData(0 To COL.count) As String
      pData(COL.ORG_NAME) = cls.GetValue(COL.ORG_NAME)
      pData(COL.TAX_ID) = cls.GetValue(COL.TAX_ID)
      pData(COL.ROW_COUNT_D) = cls.GetValue(COL.ROW_COUNT_D)
      pData(COL.SELLER_RECEIPT_DATE) = cls.GetValue(COL.SELLER_RECEIPT_DATE)
      pData(COL.SELLER_RECEIPT_NO) = cls.GetValue(COL.SELLER_RECEIPT_NO)
      pData(COL.supplier_name) = cls.GetValue(COL.supplier_name)
      pData(COL.DOC_AMT) = cls.GetValue(COL.DOC_AMT)
      pData(COL.VAT_AMT) = cls.GetValue(COL.VAT_AMT)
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
Private Function Format_TaxId(sData As String) As String
On Error GoTo ErrHandle
Dim i As Long
Dim out As String
   out = ""
   For i = 1 To Len(sData)
      If out <> "" Then out = out & "|"
      out = out & Mid$(sData, i, 1)
   Next i
   Format_TaxId = out
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Format_TaxID")
   Err.Raise gErrhandler.LastErrNo, "Format_TaxID", gErrhandler.LastErrMsg
End Function

Private Sub PrintDetail()
On Error GoTo ErrHandle
Dim pic As IPictureDisp
Dim count As Long
Dim CheckRow As Long
Dim i As Long
Dim CHEQUE_AMT_Sum As Double
Dim strprint As String
Dim stmp As String
Dim pcol() As Long
Dim Sumdoc As String
Dim Sumvat As String
Dim tmpbbId As String
Dim sSum1 As String
Dim sSum2 As String
      C_HEAD_FILE_FORMAT = "^100|;"
      COLUMN_FORMAT = "!0|^7|^28|^35|^15|^!15;"
      COLUMN_FORMAT2 = "!0|^7|^13|^15|^35|^15|^!15;"
      COLUMN_FORMAT3 = "0|^7|^13|^15|^!35|>!15|>!15;"
      DETAIL_FORMAT = "!0|^7|^13|<15|<35|>15|>!15;"

     With mvsp
      .Orientation = C_ORIENTATION
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      
      m_PWidth = mvsp.PageWidth
      m_LWidth = m_PWidth - mvsp.MarginLeft - mvsp.MarginRight
      count = 1
      tmpTaxID = ""
      tmpTaxID = mCArray(1, COL.TAX_ID)
'/////////////////////////////////StartDoc//////////////////////////////////////
      .StartDoc (True)
         
         .FontName = G_FONTNAMEDETAIL
         .FontSize = 12 'G_FONTSIZEDETAIL
         .FontBold = G_FONTBOLDDETAIL
         .TableBorder = tbColumns
         
         
         
         For i = 1 To mCArray.ItemCount
         
         stmp = mCArray(i, COL.DOC_AMT)
         Sumdoc = str$(val(Sumdoc) + val(stmp))
         
         stmp = mCArray(i, COL.VAT_AMT)
         Sumvat = str$(val(Sumvat) + val(stmp))

            strprint = "|" & count & "|" & ThaiDate(mCArray(i, COL.SELLER_RECEIPT_DATE)) & "|" & _
                           mCArray(i, COL.SELLER_RECEIPT_NO) & "|" & _
                           mCArray(i, COL.supplier_name) & "|" & Format_Money(mCArray(i, COL.DOC_AMT)) & "|" & _
                           Format_Money(mCArray(i, COL.VAT_AMT)) & "|;"
                           
        Call .AddTable_MAdj(DETAIL_FORMAT, strprint, pcol(), "")

        count = count + 1

         Next i
         
         'Call .AddTable(">75|>25|;", "", "รวม " & count & " ฉบับ |" & Format_Money(CStr(CHEQUE_AMT_Sum)) & "|;", pcol())
        If i <> 10 Then
            For i = mCArray.ItemCount + 1 To 30
            Call .AddTable(COLUMN_FORMAT2, "", "|||||" & "|" & "|;", pcol())
            Next i
        End If
        
        Call DrawLineHorizonSpecial(mvsp, pcol(), COLUMN_FORMAT2, 1, 7)
        sSum1 = Format_Money(Sumdoc)
        sSum2 = Format_Money(Sumvat)
        If sSum1 = "-" Then sSum1 = ""
        If sSum2 = "-" Then sSum2 = ""
        .TableBorder = tbNone
        Call .AddTable(COLUMN_FORMAT3, "", "||||รวม |" & sSum1 & "|" & sSum2 & "|;", pcol())
         Call DrawLineHorizonSpecial(mvsp, pcol(), COLUMN_FORMAT2, 6, 7)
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
   Dim strBudget As String
   Dim strDate As String
   Dim pcol() As Long
   Dim strFormat As String
   
   With mvsp
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder
      
      
      .TableBorder = tbNone
      
      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP + 4
      .FontBold = G_FONTBOLDTOP


      Call .AddTable("^100|;", "", "รายงานภาษีซื้อ|;", pcol())
      
          .StartTable
         Call .AddTable_MAdj("^26|^48|>26|;", "|" & "เดือนภาษี " & LongMonthTH(mParam("MM")) & " ปี " & mParam("YYYY") & "|วันที่พิมพ์ : " & GetServerUserDate(True) & ";", pcol(), "0|0|1.5")
         Call .TableCell(False, tcFontBold, 1, 3)
         Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 3)
      .EndTable
     
      Call .FreeLine
      
       .FontName = G_FONTNAMEDETAIL
       .FontSize = 12 'G_FONTSIZEDETAIL
       .FontBold = G_FONTBOLDDETAIL
      
      strFormat = "<20|^30|15|<35|;"
      Call .AddTable(strFormat, "", "ชื่อผู้ประกอบการ|" & mParam("ORG_NAME") & "|" & "|เลขประจำตัวผู้เสียภาษีอากร|;", pcol())
      Call DrawDotUnderLine(mvsp, strFormat, 2)
      Call .FreeLine
      
        '----------------------------------------------------------------------------------------------------------------
        
        If tmpTaxID <> "" Then
       strFormat = "<20|^30|!10|^!4|^!4|^!4|^!4|^!4|^!4|^!4|^!4|^!4|^!4|;"
       Call DrawLineHorizonSpecial(mvsp, pcol(), "<20|^30|!10|!4|!4|!4|!4|!4|!4|!4|!4|!4|!4|;", 4, 13)
       Call .AddTable(strFormat, "", "|||" & Format_TaxId(tmpTaxID) & ";", pcol())
       Call DrawLineHorizonSpecial(mvsp, pcol(), "<20|^30|!10|!4|!4|!4|!4|!4|!4|!4|!4|!4|!4|;", 4, 13)
       Call .FreeLine
       End If
      
        '----------------------------------------------------------------------------------------------------------------
      strFormat = "<20|^30|!10|!4|^!20|!4|^12|;"
       Call DrawLineHorizonSpecial(mvsp, pcol(), "<20|^30|!10|!4|^!20|!4|^12|;", 4, 4)
       Call DrawLineHorizonSpecial(mvsp, pcol(), "<20|^30|!10|!4|^!20|!4|^12|;", 6, 6)
      Call .AddTable(strFormat, "", "ชื่อสถานประกอบการ|" & mParam("ORG_NAME") & "|" & "||สำนักงานใหญ่||สาขาที่|;", pcol())
      Call DrawDotUnderLine(mvsp, strFormat, 2)
      Call DrawLineHorizonSpecial(mvsp, pcol(), "<20|^30|!10|!4|^!20|!4|^12|;", 4, 4)
      Call DrawLineHorizonSpecial(mvsp, pcol(), "<20|^30|!10|!4|^!20|!4|^12|;", 6, 6)
      Call .FreeLine
      
      '----------------------------------------------------------------------------------------------------------------
      
      Call DrawLineHorizonSpecial(mvsp, pcol(), "<20|^30|!10|!4|^!20|!4|^12|;", 6, 7)
      strFormat = "<20|^30|10|4|^!20|!4|!4|!4|!4|;"
      Call .AddTable(strFormat, "", "||" & "||||||;", pcol())
      Call DrawLineHorizonSpecial(mvsp, pcol(), "<20|^30|!10|!4|^!20|!4|^12|;", 6, 7)
      
      Call .FreeLine
      
        '----------------------------------------------------------------------------------------------------------------
      Call PrintHeader
      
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
   
   
   mvsp.FontName = G_FONTNAMEHEADER
   mvsp.FontSize = G_FONTSIZEHEADER
   mvsp.FontBold = True
   
   tbdTemp = mvsp.TableBorder
   mvsp.TableBorder = tbColumns
   
   
   Call DrawLineHorizonSpecial(mvsp, pcol(), COLUMN_FORMAT2, 1, 7)
   strprint = "|ลำดับที่|ใบกำกับภาษี|ชื่อผู้ขายสินค้า/ผู้ให้บริการ|มูลค่าสินค้า|จำนวนเงิน"
   Call mvsp.AddTable(COLUMN_FORMAT, "", strprint, pcol())
   Call DrawLineHorizonSpecial(mvsp, pcol(), COLUMN_FORMAT2, 3, 4)
   strprint = "||วัน เดือน ปี|เล่มที่/เลขที่||หรือบริการ|ภาษีมูลค่าเพิ่ม"
   Call mvsp.AddTable(COLUMN_FORMAT2, "", strprint, pcol())
   Call DrawLineHorizonSpecial(mvsp, pcol(), COLUMN_FORMAT2, 1, 7)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub



   


