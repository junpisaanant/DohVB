VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR311"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport

Private Const MODULE_NAME = "clsRptACCR311"
Private Const SCREEN_ID = "ACCR311"
Private Const TITLE_NAME = "ทะเบียนคุมสัญญาการยืมเงิน"
Private Const C_ORIENTATION = orLandscape

Private C_HEAD_FILE_FORMAT As String   '= "<100;"
Private COLUMN_FORMAT  As String  '= "^4|^7|^8|^8|^12|^26|^26|^9;"
Private COLUMN_FORMAT2  As String  '= "^4|^7|^8|^8|^12|^26|^26|^9;"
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

Dim rowCount As Long
Dim tmpi As Long
Dim tmphead As String

Dim isLastPage As Boolean

Private Enum COL
   BORROW_ID
   BORROW_DOC_NO
   BORROW_DOC_DATE
   BORROW_DESC
   APPROVE_AMT
   BORROW_NAME
   RV_AMT
   RV_DATE
   RV_NO
   RCP_AMT
   RCP_DATE
   RCP_NO
   TOTAL_REQ_AMT
   REQ_NO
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
Dim rowCount As Long

GetData = False

   Set mCArray = New CgrdArray
   Call mCArray.Init(COL.count)
   Set cls = New clsPipeData
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mParam("ORG_ID")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FROM_DOC_DATE", DateDMY2YMD(mParam("FROM_DOC_DATE"))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TO_DOC_DATE", DateDMY2YMD(mParam("TO_DOC_DATE"))) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A3_RptACCR311", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   
   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   rowCount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, ColumnPipe, rowCount, COL.count, rcode)
   Call cls.SetValue(COL.BORROW_ID, "BORROW_ID")
   Call cls.SetValue(COL.BORROW_DOC_NO, "BORROW_DOC_NO")
   Call cls.SetValue(COL.BORROW_DOC_DATE, "BORROW_DOC_DATE")
   Call cls.SetValue(COL.BORROW_DESC, "BORROW_DESC")
   Call cls.SetValue(COL.APPROVE_AMT, "APPROVE_AMT")
   Call cls.SetValue(COL.BORROW_NAME, "BORROW_NAME")
   Call cls.SetValue(COL.RV_AMT, "RV_AMT")
   Call cls.SetValue(COL.RV_DATE, "RV_DATE")
   Call cls.SetValue(COL.RV_NO, "RV_NO")
   Call cls.SetValue(COL.RCP_AMT, "RCP_AMT")
   Call cls.SetValue(COL.RCP_DATE, "RCP_DATE")
   Call cls.SetValue(COL.RCP_NO, "RCP_NO")
   Call cls.SetValue(COL.TOTAL_REQ_AMT, "TOTAL_REQ_AMT")
   Call cls.SetValue(COL.REQ_NO, "REQ_NO")
   

   'Output
   For i = 0 To rowCount - 1
      ReDim pData(COL.count) As String
      ReDim pData(0 To COL.count) As String
      pData(COL.BORROW_ID) = cls.GetValue(COL.BORROW_ID)
      pData(COL.BORROW_DOC_NO) = cls.GetValue(COL.BORROW_DOC_NO)
      pData(COL.BORROW_DOC_DATE) = cls.GetValue(COL.BORROW_DOC_DATE)
      pData(COL.BORROW_DESC) = cls.GetValue(COL.BORROW_DESC)
      pData(COL.APPROVE_AMT) = cls.GetValue(COL.APPROVE_AMT)
      pData(COL.BORROW_NAME) = cls.GetValue(COL.BORROW_NAME)
      pData(COL.RV_AMT) = cls.GetValue(COL.RV_AMT)
      pData(COL.RV_DATE) = cls.GetValue(COL.RV_DATE)
      pData(COL.RV_NO) = cls.GetValue(COL.RV_NO)
      pData(COL.RCP_AMT) = cls.GetValue(COL.RCP_AMT)
      pData(COL.RCP_DATE) = cls.GetValue(COL.RCP_DATE)
      pData(COL.RCP_NO) = cls.GetValue(COL.RCP_NO)
      pData(COL.TOTAL_REQ_AMT) = cls.GetValue(COL.TOTAL_REQ_AMT)
      pData(COL.REQ_NO) = cls.GetValue(COL.REQ_NO)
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
   Dim sMoney1 As String
   Dim sMoney2 As String
   Dim sMoney3 As String
   Dim sMoney4 As String

   C_HEAD_FILE_FORMAT = "^100|;"
   COLUMN_FORMAT = "^6|^8|^8|^6|^8|^6|^6|^6|^6|^6|^6|^6|^6|^!6;"              '"^0|^6|^8|^8|^6|^8|^6|^6|^6|^6|^6|^6|^6|^6|^!6;"
   COLUMN_FORMAT2 = "^6|^8|^8|^6|^8|^18|^0|^0|^18|^0|^0|^6|^6|^!6;"       '"^0|^6|^8|^8|^6|^8|^18|^18|^6|^6|^!6;"
   DETAIL_FORMAT = "^6|<8|<8|>6|<8|>6|^6|^6|>6|^6|^6|>6|^6|^6;"

   With mvsp
      .Orientation = C_ORIENTATION
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = 500
      .MarginRight = 500
      
      m_PWidth = mvsp.PageWidth
      m_LWidth = m_PWidth - mvsp.MarginLeft - mvsp.MarginRight
      
      '/////////////////////////////////StartDoc//////////////////////////////////////
      .StartDoc (True)
      
      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbAll
      count = 1
  
      For i = 1 To mCArray.ItemCount
          
         sMoney1 = Format_Money(mCArray(i, COL.APPROVE_AMT))
         sMoney2 = Format_Money(mCArray(i, COL.RV_AMT))
         sMoney3 = Format_Money(mCArray(i, COL.RCP_AMT))
         sMoney4 = Format_Money(mCArray(i, COL.TOTAL_REQ_AMT))
                           
         If sMoney1 = "-" Then sMoney1 = ""
         If sMoney2 = "-" Then sMoney2 = ""
         If sMoney3 = "-" Then sMoney3 = ""
         If sMoney4 = "-" Then sMoney4 = ""
                           
         strprint = ThaiShortDate2(mCArray(i, COL.BORROW_DOC_DATE)) & "|" & mCArray(i, _
                 COL.BORROW_DOC_NO) & "|" & mCArray(i, COL.BORROW_NAME) & "|" & sMoney1 & "|" & _
                 mCArray(i, COL.BORROW_DESC) & "|" & sMoney2 & "|" & ThaiShortDate2(mCArray(i, _
                 COL.RV_DATE)) & "|" & mCArray(i, COL.RV_NO) & "|" & sMoney3 & "|" & _
                 ThaiShortDate2(mCArray(i, COL.RCP_DATE)) & "|" & mCArray(i, COL.RCP_NO) & "|" & _
                 sMoney4 & "|" & mCArray(i, COL.REQ_NO) & "||;"

         Call .AddTable_MAdj(DETAIL_FORMAT, strprint, pcol(), "0|0|0.9|0|0.9|0|0|0.9|0|0|0|0|0|0")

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


      Call .AddTable("^100|;", "", "ทะเบียนคุมสัญญาการยืมเงิน|;", pcol())
      
      .StartTable
         Call .AddTable("^26|^48|>26|;", "", "|" & mParam("ORG_NAME") & " ปีงบประมาณ " & GetBudgetYear(mParam("FROM_DOC_DATE")) & "|วันที่พิมพ์ : " & GetServerUserDate(True) & ";", pcol())

         Call .TableCell(False, tcFontBold, 1, 3)
         Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 3)
      .EndTable

      Call .AddTable("^100|;", "", "วันที่ " & ThaiLongDate(DateDMY2YMD(mParam("FROM_DOC_DATE"))) & IIf(mParam("FROM_DOC_DATE") = mParam("TO_DOC_DATE"), "", " - " & ThaiLongDate(DateDMY2YMD(mParam("TO_DOC_DATE")))) & "|;", pcol())
      Call .FreeLine
      
      .FontSize = G_FONTSIZETOP - 4
      .FontBold = False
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
   mvsp.FontSize = G_FONTSIZEHEADER
   mvsp.FontBold = True
   
   tbdTemp = mvsp.TableBorder
   mvsp.TableBorder = tbColumns
   startY = mvsp.currentY
   
   Call DrawLineHorizonSpecial(mvsp, pcol(), DETAIL_FORMAT, 1, 14)
   strprint = "วันที่สัญญา|เลขที่สัญญา|ผู้ยืม|จำนวน|รายละเอียด|ชดใช้ใบสำคัญ (ใบรับใบสำคัญ)|||คืนเงินสด (ใบเสร็จรับเงิน)|||จำนวนเงิน|เลขที่ฎีกา|หมายเหตุ"
   Call mvsp.AddTable(COLUMN_FORMAT2, "", strprint, pcol())
   
   Call DrawLineHorizonSpecial(mvsp, pcol(), DETAIL_FORMAT, 6, 11)
   strprint = "|เงินยืม||เงินยืม||จำนวนเงิน|วันที่|เลขที่|จำนวนเงิน|วันที่|เลขที่|เบิกจริง||"
   Call mvsp.AddTable(COLUMN_FORMAT, "", strprint, pcol())
   
   Call DrawLineHorizonSpecial(mvsp, pcol(), DETAIL_FORMAT, 1, 14)
   Call DrawLineVerticalSpecial(mvsp, pcol(), DETAIL_FORMAT, 1, startY, mvsp.currentY)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub


