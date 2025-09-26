VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR327"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Option Base 1

Implements clsReport

Private Const MODULE_NAME = "clsRptACCR327"
Private Const SCREEN_ID = "ACCR327"
Private Const TITLE_NAME = "ทะเบียนคุมใบสำคัญนำส่งเงินนอกงบประมาณ"
Private Const C_ORIENTATION = orLandscape

Private C_HEAD_FILE_FORMAT As String
Private COLUMN_FORMAT      As String
Private COLUMN_FORMAT2     As String
Private HEADER_FORMAT      As String
Private DETAIL_FORMAT      As String
Private mCArray            As CgrdArray
Private mExcel             As Object
Private WithEvents mvsp    As SVSP
Attribute mvsp.VB_VarHelpID = -1
Private mParam             As New Collection
Private mblnPrintHeader    As Boolean
Private mblnNewPage        As Boolean
Private mblnBfooter        As Boolean


Private Const CONST_BUDGET_YEAR As String = "BUDGET_YEAR"
Private Const CONST_ORG_ID As String = "ORG_ID"
Private Const CONST_DATE_FR As String = "DATE_FR"
Private Const CONST_DATE_TO As String = "DATE_TO"
Private Const CONST_SRH_OPT As String = "SRH_OPTION"

Private isLastPage As Boolean

Private Enum COL
   'FIRST LINE
   C_GROUP_NAME = 1
   C_REF_DOC_NO
   C_SEND_AMT
   C_PAY_IN_NO
   C_GF10_NO
   C_GF13_NO
   C_GF16_NO
   C_JE4_NO
   C_R7_NO
   C_RX_NO
   C_JE3_NO
   
   'SECOND LINE
   C_SEND_TYPE_NAME
   C_GFMIS_ACC_CODE
   C_REF_DOC_DATE
   
   C_COUNT
End Enum

Private Property Set clsReport_CGridArray(RHS As CgrdArray)
   
   '   Set mcgrdArray = RHS
   '   mcgrdArray.Init (CONST_COL_COUNT)
   
End Property

Private Property Let clsReport_CGridArrayIndex(RHS As Long)

End Property

Private Property Set clsReport_Excel(RHS As Object)
   On Error GoTo ErrHandle
   Set mExcel = RHS
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_Excel")
   Err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_Excel", gErrhandler.LastErrMsg
End Property

Private Property Set clsReport_VSPrinter(RHS As SVSP)
   On Error GoTo ErrHandle
   Set mvsp = RHS
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_VSPrinter")
   Err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_VSPrinter", gErrhandler.LastErrMsg
End Property

Public Function ExcelPrint(errCode As Long) As Boolean
   On Error GoTo ErrHandle
   ExcelPrint = False
   
   ExcelPrint = True
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ExcelPrint")
   Err.Raise gErrhandler.LastErrNo, "ExcelPrint", gErrhandler.LastErrMsg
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

Private Function GetData(errCode As Long) As Boolean
   On Error GoTo ErrHandle
   Dim pData()  As String
   Dim lngSin   As Long
   Dim lngSout  As Long
   Dim i        As Long
   Dim j        As Long
   Dim cls      As clsPipeData
   Dim rowCount As Long

   GetData = False

   Set mCArray = New CgrdArray
   Call mCArray.Init(COL.C_COUNT)
   
   lngSin = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, CONST_BUDGET_YEAR, mParam(CONST_BUDGET_YEAR)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, CONST_ORG_ID, mParam(CONST_ORG_ID)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, CONST_DATE_FR, mParam(CONST_DATE_FR)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, CONST_DATE_TO, mParam(CONST_DATE_TO)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, CONST_SRH_OPT, mParam(CONST_SRH_OPT)) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "A3_RptACCR327", lngSin, lngSout, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   'Check data
   
   
   rowCount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
   
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, ColumnPipe, rowCount, COL.C_COUNT, lngSout)
   
   Call cls.SetValue(COL.C_GROUP_NAME, "GROUP_NAME")
   Call cls.SetValue(COL.C_REF_DOC_NO, "REF_DOC_NO")
   Call cls.SetValue(COL.C_SEND_AMT, "SEND_AMT")
   Call cls.SetValue(COL.C_PAY_IN_NO, "PAY_IN_NO")
   Call cls.SetValue(COL.C_GF10_NO, "GF10_NO")
   Call cls.SetValue(COL.C_GF13_NO, "GF13_NO")
   Call cls.SetValue(COL.C_GF16_NO, "GF16_NO")
   Call cls.SetValue(COL.C_JE4_NO, "JE4_NO")
   Call cls.SetValue(COL.C_R7_NO, "R7_NO")
   Call cls.SetValue(COL.C_RX_NO, "RX_NO")
   Call cls.SetValue(COL.C_JE3_NO, "JE3_NO")
   Call cls.SetValue(COL.C_SEND_TYPE_NAME, "SEND_TYPE_NAME")
   Call cls.SetValue(COL.C_GFMIS_ACC_CODE, "GFMIS_ACC_CODE")
   Call cls.SetValue(COL.C_REF_DOC_DATE, "REF_DOC_DATE")
   
   'Output
   ReDim pData(0 To COL.C_COUNT) As String
   For i = 1 To rowCount
   
      pData(COL.C_GROUP_NAME) = cls.GetValue(COL.C_GROUP_NAME)
      pData(COL.C_REF_DOC_NO) = cls.GetValue(COL.C_REF_DOC_NO)
      pData(COL.C_SEND_AMT) = cls.GetValue(COL.C_SEND_AMT)
      pData(COL.C_PAY_IN_NO) = cls.GetValue(COL.C_PAY_IN_NO)
      pData(COL.C_GF10_NO) = cls.GetValue(COL.C_GF10_NO)
      pData(COL.C_GF13_NO) = cls.GetValue(COL.C_GF13_NO)
      pData(COL.C_GF16_NO) = cls.GetValue(COL.C_GF16_NO)
      pData(COL.C_JE4_NO) = cls.GetValue(COL.C_JE4_NO)
      pData(COL.C_R7_NO) = cls.GetValue(COL.C_R7_NO)
      pData(COL.C_RX_NO) = cls.GetValue(COL.C_RX_NO)
      pData(COL.C_JE3_NO) = cls.GetValue(COL.C_JE3_NO)
      pData(COL.C_SEND_TYPE_NAME) = cls.GetValue(COL.C_SEND_TYPE_NAME)
      pData(COL.C_GFMIS_ACC_CODE) = cls.GetValue(COL.C_GFMIS_ACC_CODE)
      pData(COL.C_REF_DOC_DATE) = cls.GetValue(COL.C_REF_DOC_DATE)
      
      mCArray.Add pData
   Next i
   
   GetData = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Sub PrintDetail()
   On Error GoTo ErrHandle
   Dim pic            As IPictureDisp
   Dim strprint       As String
   Dim pcol()         As Long
   Dim tmpDate        As String
   Dim strDate        As String
   Dim totalReqRemark As String
   Dim oldReqname     As String
   Dim count          As Long
   Dim detailIndex    As Long
   Dim i As Long
   
   Dim firstLine As String
   Dim secondLine As String

   HEADER_FORMAT = "^36|^66|^90|^74|^90|^264|^0|^0|^!292|^0|^0|^!0;"
   COLUMN_FORMAT = "^!36|^66|^90|^74|^90|^88|^88|^88|^73|^73|^73|^!73;"
   DETAIL_FORMAT = "^36|^66|^90|>74|^90|^88|^88|^88|^73|^73|^73|^73;"

   With mvsp
      .Orientation = C_ORIENTATION
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = 300
      .MarginRight = 300
      
      '      m_PWidth = mvsp.PageWidth
      '      m_LWidth = m_PWidth - mvsp.MarginLeft - mvsp.MarginRight
      
      '/////////////////////////////////StartDoc//////////////////////////////////////
      .StartDoc (True)
      
      .FontName = G_FONTNAMEDETAIL
      .FontSize = 12 'G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbAll
      
      'Call PrintHeader
      
      For i = 1 To mCArray.ItemCount
            firstLine = i & "|" _
               & mCArray(i, COL.C_GROUP_NAME) & "|" _
               & mCArray(i, COL.C_REF_DOC_NO) & "|" _
               & Format_Number(mCArray(i, COL.C_SEND_AMT)) & "|" _
               & mCArray(i, COL.C_PAY_IN_NO) & "|" _
               & mCArray(i, COL.C_GF10_NO) & "|" _
               & mCArray(i, COL.C_GF13_NO) & "|" _
               & mCArray(i, COL.C_GF16_NO) & "|" _
               & mCArray(i, COL.C_JE4_NO) & "|" _
               & mCArray(i, COL.C_R7_NO) & "|" _
               & mCArray(i, COL.C_RX_NO) & "|" _
               & mCArray(i, COL.C_JE3_NO) & ";"
                        
         secondLine = "|" & mCArray(i, COL.C_SEND_TYPE_NAME) & "|" & mCArray(i, _
                 COL.C_GFMIS_ACC_CODE) & "|" & "|" & ThaiShortDate(mCArray(i, _
                 COL.C_REF_DOC_DATE)) & "|" & "|||||||;"
            
         Call .AddTable_MAdj(DETAIL_FORMAT, firstLine, pcol(), "||||||||||||")
         Call .AddTable_MAdj(DETAIL_FORMAT, secondLine, pcol(), "||||||||||||")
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

Private Sub PrintHeader()
   On Error GoTo ErrHandle

   Dim curY       As Double
   Dim pcol()     As Long
   Dim tbdTemp    As TableBorderSettings
   Dim strprint   As String
   Dim sTableHead As String
   Dim i  As Long
   Dim startY As Double
   
   If Not mblnPrintHeader Then Exit Sub
   
   mvsp.FontName = G_FONTNAMEHEADER
   mvsp.FontSize = G_FONTSIZEHEADER
   mvsp.FontBold = True
   
   tbdTemp = mvsp.TableBorder
   mvsp.TableBorder = tbColumns
   startY = mvsp.currentY
        
   Call DrawLineHorizonSpecial(mvsp, pcol(), HEADER_FORMAT, 1, 12)
   strprint = "ลำดับที่|หมวด|เอกสารอ้างอิง(งท)|จำนวนเงิน|เอกสารอ้างอิง|นำส่งรายได้|||นำเงินเบิกเกินส่งคืน|||;"
   Call mvsp.AddTable(HEADER_FORMAT, "", strprint, pcol())
   Call DrawLineHorizonSpecial(mvsp, pcol(), HEADER_FORMAT, 6, 12)
   
   strprint = "||||วันที่นำส่ง|เลข RB(นส01)|เลข R2(นส02-2)|เลข RX(นส0-2)|เลข JE4(BD)|เลข R7(นส02-2)|เลข RX(นส0-2)|เลข JE3(BE);"
   Call mvsp.AddTable(COLUMN_FORMAT, "", strprint, pcol())
   Call DrawLineVerticalSpecial(mvsp, pcol(), HEADER_FORMAT, 1, startY, mvsp.currentY)
   
   
'   With mvsp
'
'      .FontName = G_FONTNAMEHEADER
'      .FontSize = G_FONTSIZEHEADER
'      .FontBold = True
'
'      .TableBorder = tbAll
'
'      .StartTable
'
'      HEADER_FORMAT = "^36|^66|^90|^74|^90|^88|^88|^88|^73|^73|^73|^73;"
'
'      Call .AddTable(HEADER_FORMAT, "", "ลำดับที่|หมวด|เอกสารอ้างอิง(งท)|เงิน|เอกสารอ้างอิง|นำส่งรายได้|||นำเงินเบิกเกินส่งคืน|||;", pcol())
'      Call .AddTable(HEADER_FORMAT, "", "||||วันที่นำส่ง|เลข RB(นส01)|เลข R2(นส02-2)|เลข RX(นส0-2)|เลข JE4(BD)|เลข R7(นส02-2)|เลข RX(นส0-2)|เลข JE3(BE);", pcol())
'
'      Call .TableCell(2, tcRowSpan, 1, 1, 2, 1)
'      Call .TableCell(2, tcRowSpan, 1, 2, 2, 2)
'      Call .TableCell(2, tcRowSpan, 1, 3, 2, 3)
'      Call .TableCell(2, tcRowSpan, 1, 4, 2, 4)
'
'      Call .TableCell(3, tcColSpan, 1, 6, 1, 8)
'      Call .TableCell(4, tcColSpan, 1, 9, 1, 12)
'
'      .EndTable
'
'   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub

Private Function clsReport_ExcelPrint(errCode As Long) As Boolean
   On Error GoTo ErrHandle
   If mExcel Is Nothing Then Exit Function
   clsReport_ExcelPrint = ExcelPrint(errCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ExcelPrint")
   Err.Raise gErrhandler.LastErrNo, "clsReport_ExcelPrint", gErrhandler.LastErrMsg
End Function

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

Private Sub clsReport_ClearParam()
   On Error GoTo ErrHandle
   Call ClearParam
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ClearParam")
   Err.Raise gErrhandler.LastErrNo, "clsReport_ClearParam", gErrhandler.LastErrMsg
End Sub

Private Sub mvsp_EndPage()
   mvsp.CancelPrintFile = Not isLastPage
   Call PrintFooterGlobal(mvsp, SCREEN_ID)
End Sub

Private Sub mvsp_NewPage()
   On Error GoTo ErrHandle
   Dim TextAlign     As TextAlignSettings
   Dim blnFItalic    As Boolean
   Dim blnFUnderLine As Boolean
   Dim blnFBold      As Boolean
   Dim intFSize      As Integer
   Dim tblBorder     As TableBorderSettings
   Dim strBudget     As String
   Dim strDate       As String
   Dim pcol()        As Long
   Dim strFormat     As String
   Dim strParam As String
   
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

      Call .AddTable("^100|;", "", TITLE_NAME & " ปี " & mParam(CONST_BUDGET_YEAR) & "|;", pcol())
      
      .FontSize = G_FONTSIZETOP - 4
      .FontBold = False

      .StartTable
      Call .AddTable(">100|;", "", "วันที่พิมพ์ : " & GetServerUserDate(True) & "|;", pcol())
      Call .TableCell(False, tcFontBold, 1, 1)
      Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 1)
      .EndTable
      
      '      Call .FreeLine

      strParam = "เงื่อนไข :  "
      strParam = strParam & " ประเภท: "
      
      Select Case mParam("SRH_OPTION")
         Case "1": strParam = strParam & "ทั้งหมด"
         Case "2": strParam = strParam & "นำส่งรายได้"
         Case "3": strParam = strParam & "นำส่งเบิกเกินส่งคืน"
      End Select
      
      If mParam("ORG_ID") <> "" Then
         strParam = strParam & ", หน่วยงาน: " & mParam("ORG_CODE") & " " & mParam("ORG_NAME")
      End If
      
      If mParam("DATE_FR") <> "" Then
         strParam = strParam & ", วันที่: " & ThaiDate(mParam("DATE_FR"))
      End If
      
      If mParam("DATE_TO") <> "" And mParam("DATE_TO") <> mParam("DATE_FR") Then
         strParam = strParam & " - " & ThaiDate(mParam("DATE_TO"))
      End If
               
      strParam = strParam & "|;"
      Call .AddTable("<100|;", "", strParam, pcol())
      '      Call .FreeLine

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

