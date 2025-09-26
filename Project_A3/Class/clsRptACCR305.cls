VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR305"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport

Private Const MODULE_NAME = "clsRptACCR305"
Private Const SCREEN_ID = "ACCR305"
Private Const TITLE_NAME = "ทะเบียนคุมใบสำคัญจ่าย/ใบจัดซื้อจัดจ้าง"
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

Dim rowCount As Long
Dim tmpi As Long

Dim isLastPage As Boolean

Private Enum COL
   VL_ID
   DOC_RECEIVE_DATE
   doc_no
   DOC_DATE
   REQ_NAME
   REQ_AMT
   REQ_NO
   DEBIT_ACC_CODE
   DEBIT_AMT
   PAY_PERIOD_NO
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
   If Not SASDAddVar(gSaSc, pSASD, "FROM_DATE", DateDMY2YMD(mParam("FROM_DATE"))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TO_DATE", DateDMY2YMD(mParam("TO_DATE"))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REQ_NO", mParam("REQ_NO")) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A3_RptACCR305", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   rowCount = val(SASDGetValue(gSaSc, rcode, "RECORD_CNT"))
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, ColumnPipe, rowCount, COL.count, rcode)
   Call cls.SetValue(COL.VL_ID, "VL_ID")
   Call cls.SetValue(COL.DOC_RECEIVE_DATE, "DOC_RECEIVE_DATE")
   Call cls.SetValue(COL.doc_no, "DOC_NO")
   Call cls.SetValue(COL.DOC_DATE, "DOC_DATE")
   Call cls.SetValue(COL.REQ_NAME, "REQ_NAME")
   Call cls.SetValue(COL.REQ_AMT, "REQ_AMT")
   Call cls.SetValue(COL.REQ_NO, "REQ_NO")
   Call cls.SetValue(COL.DEBIT_ACC_CODE, "DEBIT_ACC_CODE")
   Call cls.SetValue(COL.DEBIT_AMT, "DEBIT_AMT")
   Call cls.SetValue(COL.PAY_PERIOD_NO, "PAY_PERIOD_NO")
   
   'Output
   For i = 0 To rowCount - 1
      ReDim pData(COL.count) As String
      ReDim pData(0 To COL.count) As String
      pData(COL.VL_ID) = cls.GetValue(COL.VL_ID)
      pData(COL.DOC_RECEIVE_DATE) = cls.GetValue(COL.DOC_RECEIVE_DATE)
      pData(COL.doc_no) = cls.GetValue(COL.doc_no)
      pData(COL.DOC_DATE) = cls.GetValue(COL.DOC_DATE)
      pData(COL.REQ_NAME) = cls.GetValue(COL.REQ_NAME)
      pData(COL.REQ_AMT) = cls.GetValue(COL.REQ_AMT)
      pData(COL.REQ_NO) = cls.GetValue(COL.REQ_NO)
      pData(COL.DEBIT_ACC_CODE) = cls.GetValue(COL.DEBIT_ACC_CODE)
      pData(COL.DEBIT_AMT) = cls.GetValue(COL.DEBIT_AMT)
      pData(COL.PAY_PERIOD_NO) = cls.GetValue(COL.PAY_PERIOD_NO)
      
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
   Dim pic            As IPictureDisp
   Dim i              As Long
   Dim strprint       As String
   Dim pcol()         As Long
   Dim tmpDate        As String
   Dim strDate        As String
   Dim totalReqRemark As String
   Dim oldDoc_no      As String
   Dim count          As Long
   C_HEAD_FILE_FORMAT = "^100|;"
   COLUMN_FORMAT = "^5|^10|^17|^28|^10|^10|^20;"
   DETAIL_FORMAT = "^5|^10|<17|<28|>10|^10|<20;"

   With mvsp
      .Orientation = C_ORIENTATION
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      
      m_PWidth = mvsp.PageWidth
      m_LWidth = m_PWidth - mvsp.MarginLeft - mvsp.MarginRight
      
      '/////////////////////////////////StartDoc//////////////////////////////////////
      .StartDoc (True)
      
      .FontName = G_FONTNAMEDETAIL
      .FontSize = 12 'G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbAll
      count = 1
         
      If Len(mCArray(1, COL.DEBIT_ACC_CODE)) > 0 Then
         totalReqRemark = totalReqRemark & mCArray(1, COL.DEBIT_ACC_CODE) & " = " & Format_Money(mCArray(1, COL.DEBIT_AMT))
      End If
         
      For i = 1 To mCArray.ItemCount
                                  
         If mCArray(i, COL.VL_ID) = mCArray(i + 1, COL.VL_ID) Then
            If Len(mCArray(i + 1, COL.DEBIT_ACC_CODE)) > 0 Then
               totalReqRemark = totalReqRemark & " " & mCArray(i + 1, COL.DEBIT_ACC_CODE) & " = " & Format_Money(mCArray(i + 1, COL.DEBIT_AMT))
            End If
         
         ElseIf mCArray(i, COL.VL_ID) <> mCArray(i + 1, COL.VL_ID) Then
            strprint = count & "|" & ThaiShortDate2(mCArray(i, COL.DOC_RECEIVE_DATE)) & "|" & FormatDocNoWithPayPeriodNo(mCArray(i, COL.doc_no) & " - " & ThaiShortDate2(mCArray(i, COL.DOC_DATE)), mCArray(i, COL.PAY_PERIOD_NO)) & "|" & mCArray(i, COL.REQ_NAME) & "|" & Format_Money(mCArray(i, COL.REQ_AMT)) & "|" & mCArray(i, COL.REQ_NO) & "|" & totalReqRemark & "|;"
         
         End If
                                                    
         If mCArray(i, COL.VL_ID) <> mCArray(i + 1, COL.VL_ID) Then
            Call .AddTable_MAdj(DETAIL_FORMAT, strprint, pcol(), "")
            count = count + 1
            If Len(mCArray(i + 1, COL.DEBIT_ACC_CODE)) > 0 Then
               totalReqRemark = mCArray(i + 1, COL.DEBIT_ACC_CODE) & " = " & Format_Money(mCArray(i + 1, COL.DEBIT_AMT))
            Else
               totalReqRemark = ""
            End If
         End If
 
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


      Call .AddTable("^100|;", "", "ทะเบียนคุมใบสำคัญจ่าย / ใบจัดซื้อจัดจ้าง|;", pcol())
      
      .StartTable
         strDate = ""
         If mParam("FROM_DATE") <> gConstMskDate Then strDate = IIf(mParam("FROM_DATE") = mParam("TO_DATE"), "ประจำวันที่ ", "ตั้งแต่วันที่") & ThaiLongDate(DateDMY2YMD(mParam("FROM_DATE"))) & IIf(mParam("FROM_DATE") = mParam("TO_DATE"), "", " - " & ThaiLongDate(DateDMY2YMD(mParam("TO_DATE"))))
         
         Call .AddTable("^26|^48|>26|;", "", "|" & strDate & "|วันที่พิมพ์ : " & GetServerUserDate(True) & ";", pcol())
         
         Call .TableCell(False, tcFontBold, 1, 3)
         Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 3)
      .EndTable
     
      'Call .AddTable("^100|;", "", mParam("ORG_NAME") & "|;", pcol())
      Call .FreeLine
      
      .FontSize = G_FONTSIZETOP - 4
      .FontBold = False
      strDate = "เงื่อนไข : "
      
      If mParam("REQ_NO") <> "" Then strDate = strDate & " เลขที่ฎีกา " & mParam("REQ_NO")
      strDate = strDate & "|;"
      Call .AddTable("<100|;", "", strDate, pcol())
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

Dim i As Long
   If Not mblnPrintHeader Then Exit Sub
   
   
   mvsp.FontName = G_FONTNAMEHEADER
   mvsp.FontSize = G_FONTSIZEHEADER
   mvsp.FontBold = True
   
   tbdTemp = mvsp.TableBorder
   mvsp.TableBorder = tbAll
   
   strprint = "ลำดับที่|วันที่รับเอกสาร|เลขที่ใบสำคัญ - วันที่|ผู้เบิก|จำนวนเงินขอเบิก" & vbCrLf & "(บาท)|เลขที่ฎีกา|หมายเหตุ"
   Call mvsp.AddTable(COLUMN_FORMAT, "", strprint, pcol())
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub



