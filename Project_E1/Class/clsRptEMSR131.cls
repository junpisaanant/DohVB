VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR131"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Option Base 1

Implements clsReport

Private Const MODULE_NAME = "clsRptEMSR131"
Private Const SCREEN_ID = "EMSR131"
Private Const TITLE_NAME = "รายงานบัญชีรถขออนุมัติจัดทำประกันภัย"

Private Const C_ORIENTATION = orLandscape
Private Const C_HEAD_FILE_FORMAT As String = "<15|^60|>25;"
Private Const COLUMN_FORMAT  As String = "^4|^7|^10|^13|^10|^6|^7|^10|^7|^6|^9|^8;"
Private Const DETAIL_FORMAT  As String = "^4|^7|<10|<13|<10|^6|^7|<10|^7|>6|>9|<8;"
Private Const COLUMN_ORG_ID  As String = "<4|96;"

Private Const CONST_COL_COUNT = 13
Private Const CONST_DOH_NO = 0
Private Const CONST_EQ_TYPE_CODE = 1
Private Const CONST_EQ_TYPE_NAME = 2
Private Const CONST_EQ_MAKE_NAME = 3
Private Const CONST_CHASSIS_NUM = 4
Private Const CONST_ENGINE_NUM = 5
Private Const CONST_LICENSE_NUM = 6
Private Const CONST_LICENSE_DATE = 7
Private Const CONST_INSUR_PRICE_NAME = 8
Private Const CONST_ORG_FULLCODE = 9
Private Const CONST_EQ_STATUS_NAME = 10
Private Const CONST_UTLZ = 11
Private Const CONST_UTLZ_2 = 12

Private WithEvents mvsp As SVSP
Attribute mvsp.VB_VarHelpID = -1
Private mExcel As Object
Private mParam As New Collection

Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean

Private mArray As CgrdArray
Private m_PWidth As Long
Private m_LWidth As Long
Private Rowcount As Long
Private flaglastrec As Boolean

Private FromDate As String
Private ToDate As String
Private BudgetYear As String
Private month As String
Private Year As String
Private tmpYear As String
Private txtEngId_From As String
Private txtEngId_To As String
Private mskOrgid_from As String
Private txtOrgName_From As String
Private mskOrgid_To As String
Private txtOrgName_To As String
Private StartDate As String
Private EndDate As String
Private Status As String

Private TITLE_NAME2 As String
Private strGroup As String
Private FlagEQ As String

Private mExportData As String
Private mOverlayY As Double

Private Function GetBudgetYear(pMonth As String, pYear As String) As String
On Error GoTo ErrHandle

   Dim FromYear As String
   Dim ToYear As String
'   Dim TmpMonth As String

   ToYear = Right$(pYear, 2)

   If pMonth <> "11" And pMonth <> "12" Then
      FromYear = CInt(ToYear) - 1
   Else
      FromYear = ToYear
   End If
   
   If pMonth = "01" Then
      ToYear = CInt(ToYear) - 1
      GetBudgetYear = "(" & ShortMonthTH(10) & "/" & FromYear & " - " & ShortMonthTH(12) & "/" & ToYear & ")"
   Else
   
      If pMonth <> "10" And pMonth <> "11" And pMonth <> "12" Then
         pMonth = Mid$(pMonth, 2, 1)
      End If
   
      GetBudgetYear = "(" & ShortMonthTH(10) & "/" & FromYear & " - " & ShortMonthTH(CInt(pMonth) - 1) & "/" & ToYear & ")"
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetBudgetYear")
   err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub mvsp_NewPage()
On Error GoTo ErrHandle
Dim strFontName As String
Dim intFSize As Integer
Dim blnFBold As Boolean
Dim blnFUnderLine As Boolean
Dim tblBorder As TableBorderSettings
Dim strDate As String
Dim pcol() As Long
   
   With mvsp
   
      strFontName = .FontName
      intFSize = .FontSize
      blnFBold = .FontBold
      blnFUnderLine = .FontUnderline
      tblBorder = .TableBorder
   
      If Not mblnNewPage Then Exit Sub
      
      .CancelPrintFile = .SaveFile And IIf(.CurrentPage > 1, True, False)
      
      ' ======= Default Report Head  ================
      mOverlayY = .currentY
      
      .TableBorder = tbNone
   
      ' ROW 1
      .FontName = G_FONTNAMETOP
   
      strDate = GetReportDateTime
      
      .StartTable
      Call .AddTable(C_HEAD_FILE_FORMAT, "", "|" & TITLE_NAME & "|" & ";", pcol(), , , , , , True)
      Call .TableCell(True, tcFontBold, 1, 2)
      Call .TableCell(16, tcFontSize, 1, 2)
      Call .TableCell(14, tcFontSize, 1, 3)
      .EndTable
      
      month = Mid$(strDate, 18, 2)
      tmpYear = Mid$(strDate, 21, 4)
      BudgetYear = GetBudgetYear(month, tmpYear)
      
      FromDate = Mid$(strDate, 14, 11)
      Year = Mid$(strDate, 21, 4)
      Year = CInt(Year) - 1
      TITLE_NAME2 = "บัญชีรถ ขออนุมัติจัดทำประกันภัย ณ วันที่ " & FromDate

      .StartTable
      Call .AddTable(C_HEAD_FILE_FORMAT, "", "|" & TITLE_NAME2 & "|" & strDate & ";", pcol(), , , , , False, True)
      Call .TableCell(True, tcFontBold, 1, 2)
      Call .TableCell(16, tcFontSize, 1, 2)
      Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 3)
      .EndTable
      
      Call print_condition
      Call PrintHeader
   
      .CancelPrintFile = False
   
      .FontName = strFontName
      .FontSize = intFSize
      .FontBold = blnFBold
      .FontUnderline = blnFUnderLine
      .TableBorder = tblBorder
   End With

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeader()
On Error GoTo ErrHandle
Dim strFontName As String
Dim intFSize As Integer
Dim blnFBold As Boolean
Dim blnFUnderLine As Boolean
Dim tblBorder As TableBorderSettings

Dim sFormats(5) As String
Dim sTableHead As String
Dim lpos() As Long
Dim pcol() As Long
Dim dblLastY As Double
Dim y2 As Double

Dim i As Long
   
   If Not mblnPrintHeader Then Exit Sub
   
   With mvsp
      strFontName = .FontName
      intFSize = .FontSize
      blnFBold = .FontBold
      blnFUnderLine = .FontUnderline
      tblBorder = .TableBorder
   
      .FontName = G_FONTNAMEHEADER
      .FontSize = 12 'G_FONTSIZEHEADER
      .FontBold = G_FONTBOLDHEADER
      
      mvsp.TableBorder = tbNone
      sTableHead = strGroup & "|;"
      
      .ForceExportData = False
      
      Call mvsp.AddTable("<100|;", "", sTableHead, pcol(), , , , , False)
      
      .ForceExportData = True
      
      dblLastY = .currentY
      
      Call DrawLineHorizonSpecial(mvsp, pcol(), COLUMN_FORMAT, 1, 12)
      
      sFormats(1) = VSP_CalTable(COLUMN_FORMAT, m_LWidth, lpos())
      sTableHead = "ลำดับ|หมายเลข|ยี่ห้อ|หมายเลขตัวรถ|หมายเลขเครื่องยนต์|เลขทะเบียน|วันที่สิ้นสุด|ประเภท|รหัสศูนย์|Utilization|Utilization|สถานะ;"
      
      Call .AddExportCol("รหัส")
      Call .AddTable(sFormats(1), "", sTableHead, pcol(), , , , , False)
      y2 = .currentY

      Year = "(" & Year & ")"
      sFormats(2) = VSP_CalTable(COLUMN_FORMAT, m_LWidth, lpos())
      sTableHead = "ที่|เครื่องจักรกล|เครื่องจักรกล||||ความคุ้มครอง|รถ/ขนาด/ที่นั่ง|เครื่องจักรกล|" & Year & "|" & BudgetYear & "|" & ";"
      
      Call .AddExportCol("เครื่องจักรกล")
      Call .AddTable(sFormats(2), "", sTableHead, pcol(), , , , , False)
      Call DrawLineHorizonSpecial(mvsp, pcol(), COLUMN_FORMAT, 1, 12)
      For i = 1 To 13
         Call DrawLineVerticalSpecial(mvsp, pcol(), COLUMN_FORMAT, i, .currentY, dblLastY)
      Next i

      .FontName = strFontName
      .FontSize = intFSize
      .FontBold = blnFBold
      .FontUnderline = blnFUnderLine
      .TableBorder = tblBorder
   End With

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub

Private Function Operate(errCode As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim strprint As String
Dim pcol() As Long
Dim Row_id As Long
   Operate = False

   If Not GetData(errCode) Then GoTo BEFORE_EXIT
   With mvsp
      .Orientation = C_ORIENTATION
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT

      m_PWidth = .PageWidth
      m_LWidth = m_PWidth - .MarginLeft - .MarginRight

      .FontName = G_FONTNAMEDETAIL
      .FontSize = 12 'G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL

      flaglastrec = False
      .StartDoc
      
      For i = 1 To Rowcount
         Row_id = Row_id + 1

         .TableBorder = tbAll
         
         If FlagEQ <> mArray(i, CONST_EQ_TYPE_CODE) Then
            strGroup = "รหัสเครื่องจักรกล : " & mArray(i, CONST_EQ_TYPE_CODE) & " [ " & mArray(i, CONST_EQ_TYPE_NAME) & " ]"
            FlagEQ = mArray(i, CONST_EQ_TYPE_CODE)
            .NewPage
         End If
         
         strprint = Format(i, "#,##0") & "|" & _
            mArray(i, CONST_DOH_NO) & "|" & _
            mArray(i, CONST_EQ_MAKE_NAME) & "|" & _
            mArray(i, CONST_CHASSIS_NUM) & "|" & _
            mArray(i, CONST_ENGINE_NUM) & "|" & _
            mArray(i, CONST_LICENSE_NUM) & "|" & _
            mArray(i, CONST_LICENSE_DATE) & "|" & _
            mArray(i, CONST_INSUR_PRICE_NAME) & "|" & _
            mArray(i, CONST_ORG_FULLCODE) & "|" & _
            mArray(i, CONST_UTLZ) & "|" & _
            mArray(i, CONST_UTLZ_2) & "|" & _
            mArray(i, CONST_EQ_STATUS_NAME) & ";"
         
         Call .AddExportCol(mArray(i, CONST_EQ_TYPE_CODE) & " [ " & mArray(i, CONST_EQ_TYPE_NAME) & " ]")
         Call .AddTable_MAdj(DETAIL_FORMAT, strprint, pcol(), "0|0|0.9|0|0|0|0|0|0|0|0|0")

         .DrawLine mvsp.MarginLeft, mvsp.currentY, mvsp.MarginLeft + m_LWidth, mvsp.currentY
      Next i

      flaglastrec = True
      .EndDoc

   End With

   Call modUtil.PrintOverlayPageNo(mvsp, , mOverlayY)

   Operate = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
End Function

Private Function GetData(errCode As Long) As Boolean
On Error GoTo ErrHandle

   Dim strSOption As String
   Dim pSASD As Long
   Dim sData As String
   Dim lngRowCount As Long, lngColCount As Long
   Dim pData() As String, pDataReturn() As String
   Dim rcode As Long
   Dim i As Long

   GetData = False

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If mParam("FROM_ORG_CODE") <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "FROM_ORG_CODE", Replace$(mParam("FROM_ORG_CODE"), "-", "")) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSaSc, pSASD, "FROM_ORG_CODE", "") Then GoTo BEFORE_EXIT
   End If
   If mParam("TO_ORG_CODE") <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "TO_ORG_CODE", Replace$(mParam("TO_ORG_CODE"), "-", "")) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSaSc, pSASD, "TO_ORG_CODE", "") Then GoTo BEFORE_EXIT
   End If
   
   If mParam("FROM_EQ_TYPE_CODE") <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "FROM_EQ_TYPE_CODE", mParam("FROM_EQ_TYPE_CODE")) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSaSc, pSASD, "FROM_EQ_TYPE_CODE", "") Then GoTo BEFORE_EXIT
   End If
   If mParam("TO_EQ_TYPE_CODE") <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "TO_EQ_TYPE_CODE", mParam("TO_EQ_TYPE_CODE")) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSaSc, pSASD, "TO_EQ_TYPE_CODE", "") Then GoTo BEFORE_EXIT
   End If
   
   If mParam("FROM_EXP_DATE") <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "FROM_EXP_DATE", mParam("FROM_EXP_DATE")) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSaSc, pSASD, "FROM_EXP_DATE", "") Then GoTo BEFORE_EXIT
   End If
   If mParam("TO_EXP_DATE") <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "TO_EXP_DATE", mParam("TO_EXP_DATE")) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSaSc, pSASD, "TO_EXP_DATE", "") Then GoTo BEFORE_EXIT
   End If

   If mParam("SRH_OPTION") <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "SRH_OPTION", mParam("SRH_OPTION")) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSaSc, pSASD, "SRH_OPTION", "") Then GoTo BEFORE_EXIT
   End If

   If Not CallService(gSaSc, "E1_RepEMSR131", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, errCode) Then
      If errCode <> RET_DATA_NOT_FOUND Then
         GoTo BEFORE_EXIT
      Else
         GetData = True
         GoTo BEFORE_EXIT
      End If
   End If

   lngRowCount = val(SASDGetValue(gSaSc, rcode, "ROWS"))
   lngColCount = val(SASDGetValue(gSaSc, rcode, "COLUMNS"))
   ReDim pDataReturn(0 To lngColCount - 1) As String
   ReDim pData(0 To CONST_COL_COUNT - 1) As String

   sData = gSaSc.SASDGetValue(rcode, "ROWS")
   Rowcount = val(sData)

   Set mArray = New CgrdArray
   Call mArray.init(CONST_COL_COUNT)
   Call mArray.Clear

   For i = 0 To Rowcount - 1
      Call GetData_Record_Array(gSaSc, rcode, pDataReturn, i)
      
      pData(CONST_DOH_NO) = Format_Machine(pDataReturn(CONST_DOH_NO))
      pData(CONST_EQ_TYPE_CODE) = pDataReturn(CONST_EQ_TYPE_CODE)
      pData(CONST_EQ_TYPE_NAME) = pDataReturn(CONST_EQ_TYPE_NAME)
      pData(CONST_EQ_MAKE_NAME) = pDataReturn(CONST_EQ_MAKE_NAME)
      pData(CONST_CHASSIS_NUM) = pDataReturn(CONST_CHASSIS_NUM)
      pData(CONST_ENGINE_NUM) = pDataReturn(CONST_ENGINE_NUM)
      pData(CONST_LICENSE_NUM) = pDataReturn(CONST_LICENSE_NUM)
      pData(CONST_LICENSE_DATE) = ThaiDate(pDataReturn(CONST_LICENSE_DATE), False)
      pData(CONST_INSUR_PRICE_NAME) = pDataReturn(CONST_INSUR_PRICE_NAME)
      pData(CONST_ORG_FULLCODE) = Format_Org(pDataReturn(CONST_ORG_FULLCODE))
      pData(CONST_EQ_STATUS_NAME) = pDataReturn(CONST_EQ_STATUS_NAME)
      pData(CONST_UTLZ) = Format(pDataReturn(CONST_UTLZ), "#,##0.00")
      pData(CONST_UTLZ_2) = Format(pDataReturn(CONST_UTLZ_2), "#,##0.00")
      
      mArray.Add pData()
   Next i
   
   strGroup = "รหัสเครื่องจักรกล : " & mArray(1, CONST_EQ_TYPE_CODE) & " [ " & mArray(1, CONST_EQ_TYPE_NAME) & " ]"
   FlagEQ = mArray(1, CONST_EQ_TYPE_CODE)
   
   GetData = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Sub print_condition()
On Error GoTo ErrHandle
Dim strprintcon As String
Dim pcol() As Long
Dim strFormat As String

   strFormat = "<100|;"
   strprintcon = "เงื่อนไข : "

   If mParam("FROM_ORG_CODE") <> "" And mParam("TO_ORG_CODE") <> "" And mParam("FROM_ORG_CODE") <> mParam("TO_ORG_CODE") Then
      mskOrgid_from = mParam("FROM_ORG_CODE")
      txtOrgName_From = mParam("FROM_ORG_NAME")
      mskOrgid_To = mParam("TO_ORG_CODE")
      txtOrgName_To = mParam("TO_ORG_NAME")
      strprintcon = strprintcon & " ศูนย์เครื่องจักรกลต้นสังกัด " & mskOrgid_from & " " & txtOrgName_From
      strprintcon = strprintcon & " ถึง " & mskOrgid_To & " " & txtOrgName_To & ","
   ElseIf mParam("FROM_ORG_CODE") <> "" And mParam("TO_ORG_CODE") <> "" Then
      mskOrgid_from = mParam("FROM_ORG_CODE")
      txtOrgName_From = mParam("FROM_ORG_NAME")
      strprintcon = strprintcon & " ศูนย์เครื่องจักรกลต้นสังกัด " & mskOrgid_from & " " & txtOrgName_From & " ,"
   End If

   If mParam("FROM_EQ_TYPE_CODE") <> "" And mParam("TO_EQ_TYPE_CODE") <> "" And mParam("FROM_EQ_TYPE_CODE") <> mParam("TO_EQ_TYPE_CODE") Then
      txtEngId_From = mParam("FROM_EQ_TYPE_CODE")
      txtEngId_To = mParam("TO_EQ_TYPE_CODE")
      strprintcon = strprintcon & " รหัสเครื่องจักรกล " & txtEngId_From
      strprintcon = strprintcon & " ถึง " & txtEngId_To & " ,"
   ElseIf mParam("FROM_EQ_TYPE_CODE") <> "" And mParam("TO_EQ_TYPE_CODE") = "" Then
      txtEngId_From = mParam("FROM_EQ_TYPE_CODE")
      strprintcon = strprintcon & " รหัสเครื่องจักรกล " & txtEngId_From & " ,"
   End If

   If mParam("FROM_EXP_DATE") <> "" And mParam("TO_EXP_DATE") <> "" And mParam("FROM_EXP_DATE") <> mParam("TO_EXP_DATE") Then
      StartDate = ThaiDate(mParam("FROM_EXP_DATE"))
      EndDate = ThaiDate(mParam("TO_EXP_DATE"))
      strprintcon = strprintcon & " วันที่คุ้มครอง " & StartDate
      strprintcon = strprintcon & " ถึง " & EndDate & ","
   ElseIf mParam("FROM_EXP_DATE") <> "" And mParam("TO_EXP_DATE") = "" Then
      StartDate = ThaiDate(mParam("FROM_EXP_DATE"))
      strprintcon = strprintcon & " วันที่คุ้มครอง : " & StartDate & " ,"
   End If

   If mParam("SRH_OPTION_NAME") <> "" Then
      Status = mParam("SRH_OPTION_NAME")
      strprintcon = strprintcon & " ดัชนีสภาพเครื่องจักรกล : " & Status & " ,"
   End If

   If Right$(strprintcon, 1) = "," Then strprintcon = Left$(strprintcon, Len(strprintcon) - 1)
   strprintcon = strprintcon & "|;"
   
   Call mvsp.AddTable(strFormat, "", strprintcon, pcol())

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "print_condition")
   err.Raise gErrhandler.LastErrNo, "print_condition", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Initialize()
On Error GoTo ErrHandle
    mblnPrintHeader = True
    mblnNewPage = True
    mblnBfooter = True
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
    err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle
   Call ClearParam
   Set mArray = Nothing
   Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
    err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
End Sub

Private Sub clsReport_AddParam(ByVal varItem As Variant, ByVal strName As String)
On Error GoTo ErrHandle
    Call mParam.Add(varItem, strName)
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError("MODULE_NAME", "clsReport_AddParam")
    err.Raise gErrhandler.LastErrNo, "clsReport_AddParam", gErrhandler.LastErrMsg
End Sub

Private Sub clsReport_ClearParam()
On Error GoTo ErrHandle
    Call ClearParam
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "clsReport_ClearParam")
    err.Raise gErrhandler.LastErrNo, "clsReport_ClearParam", gErrhandler.LastErrMsg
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
    err.Raise gErrhandler.LastErrNo, "ClearParam", gErrhandler.LastErrMsg
End Sub

Private Property Set clsReport_CGridArray(RHS As CgrdArray)
End Property

Private Property Let clsReport_CGridArrayIndex(RHS As Long)
End Property

Private Property Set clsReport_Excel(RHS As Object)
On Error GoTo ErrHandle
   Set mExcel = RHS
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_Excel")
   err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_Excel", gErrhandler.LastErrMsg
End Property

Private Function clsReport_ExcelPrint(errCode As Long) As Boolean
On Error GoTo ErrHandle
   If mExcel Is Nothing Then Exit Function
   clsReport_ExcelPrint = ExcelPrint(errCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ExcelPrint")
   err.Raise gErrhandler.LastErrNo, "clsReport_ExcelPrint", gErrhandler.LastErrMsg
End Function

Public Function ExcelPrint(errCode As Long) As Boolean
On Error GoTo ErrHandle
   ExcelPrint = False
   
   ExcelPrint = True
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ExcelPrint")
   err.Raise gErrhandler.LastErrNo, "ExcelPrint", gErrhandler.LastErrMsg
End Function

Private Property Set clsReport_VSPrinter(RHS As SVSP)
On Error GoTo ErrHandle
   Set mvsp = RHS
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_VSPrinter")
   err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_VSPrinter", gErrhandler.LastErrMsg
End Property

Private Function clsReport_Previews(errCode As Long) As Boolean
On Error GoTo ErrHandle
   If mvsp Is Nothing Then Exit Function
   clsReport_Previews = Previews(errCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(errCode As Long) As Boolean
On Error GoTo ErrHandle
   If mvsp Is Nothing Then Exit Function
   clsReport_Prints = Prints(errCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function

Public Function Previews(errCode As Long) As Boolean
On Error GoTo ErrHandle

   Set mArray = New CgrdArray
   
   If Not Operate(errCode) Then
      Previews = False
      GoTo BEFORE_EXIT
   End If
   Previews = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Public Function Prints(errCode As Long) As Boolean
On Error GoTo ErrHandle
   'Prints = Operate(False, ErrCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg
End Function

Private Sub mvsp_EndPage()
On Error GoTo ErrHandle
   
   If mvsp.SaveFile Then
      If Not mvsp.CancelPrintFile Then mvsp.CancelPrintFile = True
   End If
      
   If flaglastrec = True Then mvsp.CancelPrintFile = False
      
   Call PrintFooter
      
   If mvsp.SaveFile Then
      If mvsp.CancelPrintFile Then mvsp.CancelPrintFile = False
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub

Private Sub PrintFooter()
On Error GoTo ErrHandle
Dim strFontName As String
Dim intFSize As Integer
Dim blnFBold As Boolean
Dim blnFUnderLine As Boolean
Dim tblBorder As TableBorderSettings

Dim yy As Long
Dim XX As Long

   With mvsp
      strFontName = .FontName
      intFSize = .FontSize
      blnFBold = .FontBold
      blnFUnderLine = .FontUnderline
      tblBorder = .TableBorder
      
      .FontName = G_FONTNAMEBOTTOM
      .FontSize = 12 'G_FONTSIZEBOTTOM
      .FontBold = G_FONTBOLDBOTTOM

      yy = .currentY
      XX = .currentX
      .currentX = .MarginLeft
      .currentY = .PageHeight - .MarginBottom + 50
      .DrawLine .MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY
      .TextAlign = taLeftMiddle
      .Text = "รหัสรายงาน : " & SCREEN_ID
      .TextAlign = taCenterMiddle
      .Text = "กรมทางหลวง"
      .TextAlign = taRightMiddle
      .Text = "ผู้พิมพ์ : " & gUser.UserName & " (" & gUser.Org_Code & "-" & gUser.Org_SubCode & ")"
      .currentX = XX
      .currentY = yy
      
      .FontName = strFontName
      .FontSize = intFSize
      .FontBold = blnFBold
      .FontUnderline = blnFUnderLine
      .TableBorder = tblBorder
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "printfooter")
   err.Raise gErrhandler.LastErrNo, "printfooter", gErrhandler.LastErrMsg
End Sub

