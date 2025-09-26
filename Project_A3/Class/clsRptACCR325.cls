VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR325"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport

Private Const MODULE_NAME = "clsRptACCR325"
Private Const SCREEN_ID = "ACCR325"
Private Const TITLE_NAME = "สรุปหนังสือรับรองภาษีหัก ณ ที่จ่าย"
Private Const C_ORIENTATION = orPortrait

Private C_HEAD_FILE_FORMAT As String
Private COLUMN_FORMAT  As String
Private COLUMN_FORMAT2  As String
Private DETAIL_FORMAT As String

Private mCArray_Data As CgrdArray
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
Dim stmp As String
Dim tmpArray As CgrdArray

Dim strThaiDate As String

Dim isLastPage As Boolean

Dim tmpi As Long
Dim tmphead As String
Dim iHeader As Integer

Private Enum COL_DATA
   TAX_DOC_NO = 0
   TAX_DATE
   REQ_NAME
   EXC_VAT_AMT
   TAX_AMT
   COUNT_DATA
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
   Set mCArray_Data = Nothing
   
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
Dim cls As clsPipeData
Dim rowCount As Long
Dim from_date As String
Dim to_date As String

GetData = False
   
   Set mCArray_Data = New CgrdArray

   Call mCArray_Data.Init(COL_DATA.COUNT_DATA)
   
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mParam("ORG_ID")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "YEAR", mParam("YEAR")) Then GoTo BEFORE_EXIT
   
   If mParam("FROM_DATE") <> gConstMskDate Then
      from_date = DateDMY2YMD(mParam("FROM_DATE"))
      If Not SASDAddVar(gSaSc, pSASD, "FROM_DATE", from_date) Then GoTo BEFORE_EXIT
   End If
   If mParam("TO_DATE") <> gConstMskDate Then
      to_date = DateDMY2YMD(mParam("TO_DATE"))
      If Not SASDAddVar(gSaSc, pSASD, "TO_DATE", to_date) Then GoTo BEFORE_EXIT
   End If
   If Not CallService(gSaSc, "A3_RptACCR325", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
  
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   Set cls = New clsPipeData
   
   rowCount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
   Call cls.Init(gSaSc, ColumnPipe, rowCount, COL_DATA.COUNT_DATA, rcode)

   ReDim pData(0 To COL_DATA.COUNT_DATA) As String
   For i = 0 To rowCount - 1
   
      Call cls.SetValue(COL_DATA.TAX_DOC_NO, "TAX_DOC_NO")
      Call cls.SetValue(COL_DATA.TAX_DATE, "TAX_DATE")
      Call cls.SetValue(COL_DATA.REQ_NAME, "REQ_NAME")
      Call cls.SetValue(COL_DATA.EXC_VAT_AMT, "EXC_VAT_AMT")
      Call cls.SetValue(COL_DATA.TAX_AMT, "TAX_AMT")

      pData(COL_DATA.TAX_DOC_NO) = cls.GetValue(COL_DATA.TAX_DOC_NO)
      pData(COL_DATA.TAX_DATE) = cls.GetValue(COL_DATA.TAX_DATE)
      pData(COL_DATA.REQ_NAME) = cls.GetValue(COL_DATA.REQ_NAME)
      pData(COL_DATA.EXC_VAT_AMT) = cls.GetValue(COL_DATA.EXC_VAT_AMT)
      pData(COL_DATA.TAX_AMT) = cls.GetValue(COL_DATA.TAX_AMT)

      mCArray_Data.Add pData
      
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

Dim i As Long
Dim strprint As String
Dim pcol() As Long

      C_HEAD_FILE_FORMAT = "^100|;"
      COLUMN_FORMAT = "^10|^15|^15|^30|^15|^15;"
      DETAIL_FORMAT = "^10|^15|^15|<30|>15|>15;"

     With mvsp
      .Orientation = C_ORIENTATION
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      
      m_PWidth = mvsp.PageWidth
      m_LWidth = m_PWidth - mvsp.MarginLeft - mvsp.MarginRight
      
      iHeader = 1
      
'/////////////////////////////////StartDoc//////////////////////////////////////
     .StartDoc (True)
        
       .FontName = G_FONTNAMEDETAIL
       .FontSize = 12 'G_FONTSIZEDETAIL
       .FontBold = G_FONTBOLDDETAIL
       .TableBorder = tbAll
        
        For i = 1 To mCArray_Data.ItemCount
          
          .TableBorder = tbAll
          .FontBold = G_FONTBOLDDETAIL
          
          strprint = i & ".|"
          strprint = strprint & mCArray_Data(i, COL_DATA.TAX_DOC_NO) & "|"
          strprint = strprint & ThaiShortDate(mCArray_Data(i, COL_DATA.TAX_DATE)) & "|"
          strprint = strprint & mCArray_Data(i, COL_DATA.REQ_NAME) & "|"
          strprint = strprint & Format_Money(mCArray_Data(i, COL_DATA.EXC_VAT_AMT)) & "|"
          strprint = strprint & Format_Money(mCArray_Data(i, COL_DATA.TAX_AMT)) & ";"
          
          Call .AddTable_MAdj(DETAIL_FORMAT, strprint, pcol(), "")
          
        Next i
        
        isLastPage = True
        
     .EndDoc
      
     Call PrintOverlayPageNo(mvsp)
      
     End With

   '///////////////////////////////  EndDoc  ///////////////////////////////////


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

   Dim pcol() As Long
   Dim tblBorder As TableBorderSettings
   Dim intFSize As Integer
   Dim blnFBold As Boolean
   Dim strtemp As String
   
   With mvsp
      If .CurrentPage <> 1 Then
         .CancelPrintFile = True
      End If
   
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder
      
      .TableBorder = tbNone
      
      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP
      .FontBold = G_FONTBOLDTOP
    
      Call .AddTable("^20|^55|>25|;", "", "|" & TITLE_NAME & "||;", pcol())
      .StartTable
      If mParam("FROM_DATE") <> gConstMskDate And mParam("TO_DATE") <> gConstMskDate Then
         .FontSize = G_FONTSIZEPAGEDATE
         Call .AddTable("^20|^55|>25|;", "", "|ตั้งแต่วันที่ " & CStr(CInt(Mid$(mParam( _
                 "FROM_DATE"), 1, 2))) & " " & LongMonthTH(Mid$(mParam("FROM_DATE"), 4, 2)) & " " _
                 & Mid$(mParam("FROM_DATE"), 7, 4) & " - " & CStr(CInt(Mid$(mParam("TO_DATE"), 1, _
                 2))) & " " & LongMonthTH(Mid$(mParam("TO_DATE"), 4, 2)) & " " & Mid$(mParam( _
                 "TO_DATE"), 7, 4) & "|วันที่พิมพ์ : " & GetServerUserDate(True) & ";", pcol())
         Call .TableCell(False, tcFontBold, 1, 3)
         Call .TableCell(G_FONTSIZETOP, tcFontSize, 1, 2)
      Else
         Call .AddTable(">100|;", "", "วันที่พิมพ์ : " & GetServerUserDate(True) & "|;", pcol())
         Call .TableCell(False, tcFontBold, 1, 1)
         Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 1)
      End If
      .EndTable
      Call .FreeLine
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
   Dim fbTemp As Boolean
   Dim strprint  As String
   Dim sTableHead As String
   
   Dim i As Long
   If Not mblnPrintHeader Then Exit Sub
   
   With mvsp
      .FontName = G_FONTNAMEHEADER
      .FontSize = G_FONTSIZEHEADER
      
      tbdTemp = .TableBorder
      fbTemp = .FontBold
      i = iHeader
      
      .FontBold = True
      .TableBorder = tbAll
      .StartTable
      strprint = "ลำดับที่|เลขที่ออกหนังสือ" & vbCrLf & "รับรอง|วันที่ออกหนังสือ" & vbCrLf & "รับรอง|ชื่อ บริษัท/ห้าง/ร้าน|จำนวนเงิน" & vbCrLf & "(ฐานภาษี)|จำนวนเงินภาษี" & vbCrLf & "หัก ณ ที่จ่าย;"
      Call .AddTable_MAdj(COLUMN_FORMAT, strprint, pcol(), "")
      .EndTable
      .TableBorder = tbdTemp
      .FontBold = fbTemp
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub








