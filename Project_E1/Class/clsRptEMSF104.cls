VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSF104"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport
Private Const MODULE_NAME = "clsRptEMSF104"
Private Const SCREEN_ID = "EMSF104"
Private Const TITLE_NAME = "รายงานผลการตรวจสอบครุภัณฑ์เครื่องจักร / ยานพาหนะ ประจำปีงบประมาณ"
Private Const TITLE_NAME2 = "หน่วยงาน"
Private Const C_ORIENTATION = orLandscape

'Private Const FOOTER_HEI As Double = 3800
Private Const FOOTER_HEI As Double = 4900
Private Const C_HEAD_FILE_FORMAT As String = "<20|^55|>25;"

Private COLUMN_FORMAT   As String
Private COLUMN_FORMAT1   As String
Private DETAIL_FORMAT   As String
Private SUMTOTAL_FORMAT   As String
         
Private Const CONST_ADJ_Y = 100

Private Const CONST_COL_COUNT = 11
Private Const CONST_ORG_ID = 0
Private Const CONST_ORG_CODE = 1
Private Const CONST_ORG_NAME = 2
Private Const CONST_COMM1_NAME = 3
Private Const CONST_COMM1_POS = 4
Private Const CONST_COMM2_NAME = 5
Private Const CONST_COMM2_POS = 6
Private Const CONST_COMM3_NAME = 7
Private Const CONST_COMM3_POS = 8
Private Const CONST_AUDIT_DATE_FROM = 9
Private Const CONST_AUDIT_DATE_TO = 10

Private Const CONST_ORG_ID2 = 0
Private Const CONST_DOH_NO = 1
Private Const CONST_F_DOH_NO = 2
Private Const CONST_CHASSIS_NUM = 3
Private Const CONST_ENGINE_CUR_NUM = 4
Private Const CONST_EQ_STATUS = 5
Private Const CONST_EQ_STATUS_LOST = 6
Private Const CONST_RENT_LATEST_DATE = 7
Private Const CONST_JN2_DOC_DATE = 8
Private Const CONST_EQ_IND_ID = 9
Private Const CONST_EQ_IND_DATE = 10
Private Const CONST_FLAG_OPINION = 11
Private Const CONST_REMARK = 12
Private Const CONST_METER = 13
Private Const CONST_LICENSE_NUM = 14
Private Const CONST_COL_COUNT2 = 15

Private Const SUM_STATUS = 0
Private Const SUM_STATUS_LOST = 1
Private Const SUM_INDEX0 = 2
Private Const SUM_INDEX1 = 3
Private Const SUM_INDEX2 = 4
Private Const SUM_INDEX3 = 5
Private Const SUM_INDEX4 = 6
Private Const SUM_INDEX5 = 7
Private Const SUM_E_STATUS = 8
Private Const SUM_COMMENT1 = 9
Private Const SUM_COMMENT2 = 10
Private Const SUM_COMMENT3 = 11
Private Const COUNT_SUM = 12

Private mArray As CgrdArray
Private mArray2 As CgrdArray
Private mExcel As Object
Private WithEvents mvsp As SVSP
Attribute mvsp.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean
Private m_PWidth As Long
Private m_LWidth As Long
Private m_strHdrTables(5) As String
Private m_strFormats(5) As String
Private OldOrg_ID As String
Private OldOrg_CODE As String
Private OldOrg_NAME As String
Dim Rowcount As Long
Dim Rowcount2 As Long
Dim rcode As Long
Dim pData() As String
Dim mSumTotal() As Long
Dim strprint As String
Dim pDataReturn() As String
Dim mStartYHeader As Double
Dim mLastYofPage As Double
Dim Row_index As Long
Dim pcol() As Long
Dim flgsave_pr_Head As Boolean
Dim mIndex As Long
Dim tot_Record As Long
Private bPrintSign As Boolean
'Dim flag_last_rec As Boolean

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
   Set mArray = Nothing
   Set mArray2 = Nothing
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
   'Set mcgrdArray = RHS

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

   Set mArray = New CgrdArray
   Set mArray2 = New CgrdArray
   
   If Not Operate(errCode) Then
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

Public Function Prints(errCode As Long) As Boolean
   On Error GoTo ErrHandle

   Prints = Operate(errCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   Err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg
End Function

Private Sub mvsp_EndPage()
   On Error GoTo ErrHandle
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub

Private Sub mvsp_NewPage()
   On Error GoTo ErrHandle

   Dim TextAlign As TextAlignSettings
   Dim blnFBold As Boolean
   Dim blnFItalic As Boolean
   Dim blnFUnderLine As Boolean
   Dim intFSize As Integer
   Dim tblBorder As TableBorderSettings
   Dim strOrgdesc As String
   Dim strReportCode As String
   Dim strReportName As String
   Dim strDate As String
   Dim pcol() As Long
   
   With mvsp
      
      'TextAlign = mVSP.TextAlign
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder

      If Not mblnNewPage Then Exit Sub
      
      ' ======= Default Report Head  ================
      
      .TableBorder = tbNone
         
      strOrgdesc = OldOrg_NAME & "  รหัส  " & Format_Org(OldOrg_CODE)
      
      .CancelPrintFile = .SaveFile And IIf(.CurrentPage > 1, True, False)
      
      Call PrintHeaderGlobal(mvsp, TITLE_NAME & " " & mParam("BUDGET_YEAR"), strOrgdesc, "", , True)
      Call PrintHeader
      
      .CancelPrintFile = False
      
      .TableBorder = tblBorder
      .FontSize = intFSize
      .FontBold = blnFBold

   End With

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeader()
   On Error GoTo ErrHandle

   Dim dblLastY As Double
   Dim lpos() As Long
   Dim pcol() As Long
   Dim tbdTemp As TableBorderSettings
   Dim sTableHead As String
   Dim m_Y2 As Double
   Dim a As Long
   Dim sTemp As String
   Dim sTemp1 As String

'   COLUMN_FORMAT = "^35|^110|^60|^85|^85|^120|^192|^50|^60|^183|^50;"
'   COLUMN_FORMAT1 = "^35|^110|^60|^85|^85|^40|^25|^55|^32|^32|^32|^32|^32|^32|^50|^60|^43|^40|^40|^60|^50;"
   
   sTemp = COLUMN_FORMAT
   sTemp1 = COLUMN_FORMAT1

   If Not mblnPrintHeader Then Exit Sub
   
   mvsp.FontName = G_FONTNAMEHEADER
   mvsp.FontSize = 12 'G_FONTSIZEHEADER
   mvsp.FontBold = G_FONTBOLDHEADER
   tbdTemp = mvsp.TableBorder
   dblLastY = mvsp.currentY

   Call DrawLineHorizonSpecial(mvsp, pcol, sTemp, 1, 11)
      
   '///////////////////////////////
      
   m_strFormats(1) = VSP_CalTable(sTemp, m_LWidth, lpos())
   sTableHead = "|||||ผลการตรวจสอบ|สภาพเป็นดัชนี|มิเตอร์|วันที่|ความเห็นของคณะกรรมการ|หมาย;"
   Call mvsp.AddTable(m_strFormats(1), "", sTableHead, pcol())
   m_Y2 = mvsp.currentY
   Call DrawLineHorizonSpecial(mvsp, pcol(), sTemp, 6, 7)
   Call DrawLineHorizonSpecial(mvsp, pcol(), sTemp, 10, 10)
   m_strFormats(2) = VSP_CalTable(sTemp1, m_LWidth, lpos())
   sTableHead = "ราย|หมายเลขรหัสกรม|หมายเลข|หมายเลขคัชซีส์|หมายเลข|มีอยู่|สูญ|วันที่|5|4|3|2|1|0||ตรวจ|อนุมัติ|สมควร|สมควร|หมดความ|เหตุ;"
   Call mvsp.AddTable(m_strFormats(2), "", sTableHead, pcol())
   sTableHead = "การ||ทะเทียน|(หมายเลขตัวรถ)|เครื่องยนต์|จริง |ไป|ใช้งาน||||||||สภาพ|จำ|เก็บ/|จำ|จำเป็นสม|;"
   Call mvsp.AddTable(m_strFormats(2), "", sTableHead, pcol())
   sTableHead = "ที่|||||ระบุ||ครั้ง|||||||||หน่าย|ซ่อมไว้|หน่าย|ควรโอนให้|;"
   Call mvsp.AddTable(m_strFormats(2), "", sTableHead, pcol())
   sTableHead = "|||||สถานะ||สุดท้าย||||||||||ใช้งาน||หน่วยงาน|;"
   Call mvsp.AddTable(m_strFormats(2), "", sTableHead, pcol())
   sTableHead = "|||||||||||||||||||อื่น|;"
   Call mvsp.AddTable(m_strFormats(2), "", sTableHead, pcol())
            
   For a = 1 To 11
      Call DrawLineVerticalSpecial(mvsp, pcol(), sTemp, a, mvsp.currentY, dblLastY)
   Next a
      
   Call mvsp.DrawLine(mvsp.PageWidth - mvsp.MarginRight, mvsp.currentY, mvsp.PageWidth - mvsp.MarginRight, dblLastY)
   Call DrawLineVerticalSpecial(mvsp, pcol(), sTemp1, 5, mvsp.currentY, m_Y2)
   Call DrawLineVerticalSpecial(mvsp, pcol(), sTemp1, 6, mvsp.currentY, m_Y2)
   Call DrawLineVerticalSpecial(mvsp, pcol(), sTemp1, 7, mvsp.currentY, m_Y2)
   Call DrawLineVerticalSpecial(mvsp, pcol(), sTemp1, 8, mvsp.currentY, m_Y2)
   Call DrawLineVerticalSpecial(mvsp, pcol(), sTemp1, 9, mvsp.currentY, m_Y2)
   Call DrawLineVerticalSpecial(mvsp, pcol(), sTemp1, 10, mvsp.currentY, m_Y2)
   Call DrawLineVerticalSpecial(mvsp, pcol(), sTemp1, 11, mvsp.currentY, m_Y2)
   Call DrawLineVerticalSpecial(mvsp, pcol(), sTemp1, 12, mvsp.currentY, m_Y2)
   Call DrawLineVerticalSpecial(mvsp, pcol(), sTemp1, 13, mvsp.currentY, m_Y2)
   Call DrawLineVerticalSpecial(mvsp, pcol(), sTemp1, 14, mvsp.currentY, m_Y2)
   Call DrawLineVerticalSpecial(mvsp, pcol(), sTemp1, 17, mvsp.currentY, m_Y2)
   Call DrawLineVerticalSpecial(mvsp, pcol(), sTemp1, 18, mvsp.currentY, m_Y2)
   Call DrawLineVerticalSpecial(mvsp, pcol(), sTemp1, 19, mvsp.currentY, m_Y2)
   Call DrawLineVerticalSpecial(mvsp, pcol(), sTemp1, 20, mvsp.currentY, m_Y2)
   
   Call DrawLineHorizonSpecial(mvsp, pcol, sTemp, 1, 11)
   mvsp.TableBorder = tbNone
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub

Private Function GetData(errCode As Long) As Boolean
   On Error GoTo ErrHandle

   Dim strSOption As String
   Dim pSASD As Long
   Dim sData As String
   Dim lngRowCount As Long, lngColCount As Long
   Dim pData() As String, pDataReturn() As String
   Dim lngRowCount2 As Long, lngColCount2 As Long
   Dim pData2() As String, pDataReturn2() As String
   Dim i, j As Long
   Dim sAuditType As String
   GetData = False
   
   sAuditType = "Y"
   
   pSASD = gSaSc.SASDAlloc
    
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", mParam("BUDGET_EQUIP_TYPE")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "AUDIT_TYPE", sAuditType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_FROM", mParam("ORG_CODE_FROM")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_TO", mParam("ORG_CODE_TO")) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E1_RepEMSF104", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode, errCode) Then
      If errCode <> RET_DATA_NOT_FOUND Then
         GoTo BEFORE_EXIT
      Else
         GetData = True
         GoTo BEFORE_EXIT
      End If
   End If
   
   lngRowCount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
   lngColCount = val(SASDGetValue(gSaSc, rcode, "COL_COUNT"))
   ReDim pDataReturn(0 To lngColCount - 1) As String
   ReDim pData(0 To CONST_COL_COUNT - 1) As String
   sData = gSaSc.SASDGetValue(rcode, "ROW_COUNT")
   Rowcount = val(sData)

   lngRowCount2 = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT_2"))
   lngColCount2 = val(SASDGetValue(gSaSc, rcode, "COL_COUNT_2"))
   ReDim pDataReturn2(0 To lngColCount2 - 1) As String
   ReDim pData2(0 To CONST_COL_COUNT2 - 1) As String
   sData = gSaSc.SASDGetValue(rcode, "ROW_COUNT_2")
   Rowcount2 = val(sData)
   
   Set mArray = New CgrdArray
   Set mArray2 = New CgrdArray
   mArray.init (CONST_COL_COUNT)
   mArray2.init (CONST_COL_COUNT2)
   mArray.Clear
   mArray2.Clear
   For i = 0 To Rowcount - 1
      Call GetData_Record_Array(gSaSc, rcode, pDataReturn, i)
      pData(CONST_ORG_ID) = pDataReturn(CONST_ORG_ID)
      pData(CONST_ORG_CODE) = pDataReturn(CONST_ORG_CODE)
      pData(CONST_ORG_NAME) = pDataReturn(CONST_ORG_NAME)
         
      pData(CONST_COMM1_NAME) = pDataReturn(CONST_COMM1_NAME)
      pData(CONST_COMM1_POS) = pDataReturn(CONST_COMM1_POS)
      pData(CONST_COMM2_NAME) = pDataReturn(CONST_COMM2_NAME)
      pData(CONST_COMM2_POS) = pDataReturn(CONST_COMM2_POS)
      pData(CONST_COMM3_NAME) = pDataReturn(CONST_COMM3_NAME)
      pData(CONST_COMM3_POS) = pDataReturn(CONST_COMM3_POS)
      pData(CONST_AUDIT_DATE_FROM) = pDataReturn(CONST_AUDIT_DATE_FROM)
      pData(CONST_AUDIT_DATE_TO) = pDataReturn(CONST_AUDIT_DATE_TO)
      mArray.Add pData()
   Next i
      
   OldOrg_CODE = mArray.data(1, CONST_ORG_CODE)
   OldOrg_NAME = mArray.data(1, CONST_ORG_NAME)

   For j = 0 To Rowcount2 - 1

      Call GetData_Record_Array_2(gSaSc, rcode, pDataReturn2, j)
      pData2(CONST_ORG_ID2) = pDataReturn2(CONST_ORG_ID2)
      pData2(CONST_DOH_NO) = pDataReturn2(CONST_DOH_NO) 'SASDGetValue_Array(gSASc, rcode, "DOH_NO", i)
      pData2(CONST_F_DOH_NO) = pDataReturn2(CONST_F_DOH_NO) 'SASDGetValue_Array(gSASc, rcode, "CHASSIS_NUM", i)
      pData2(CONST_CHASSIS_NUM) = pDataReturn2(CONST_CHASSIS_NUM) 'SASDGetValue_Array(gSASc, rcode, "ENGINE_NUM", i)
      pData2(CONST_ENGINE_CUR_NUM) = pDataReturn2(CONST_ENGINE_CUR_NUM) 'SASDGetValue_Array(gSASc, rcode, "ENGINE_CUR_NUM", i)
      pData2(CONST_EQ_STATUS) = pDataReturn2(CONST_EQ_STATUS) 'SASDGetValue_Array(gSASc, rcode, "EQ_STATUS", i)
      pData2(CONST_EQ_STATUS_LOST) = pDataReturn2(CONST_EQ_STATUS_LOST) 'SASDGetValue_Array(gSASc, rcode, "EQ_STATUS_LOST", i)
      pData2(CONST_RENT_LATEST_DATE) = pDataReturn2(CONST_RENT_LATEST_DATE) 'SASDGetValue_Array(gSASc, rcode, "RENT_LATEST_DATE", i)
      pData2(CONST_JN2_DOC_DATE) = pDataReturn2(CONST_JN2_DOC_DATE) 'SASDGetValue_Array(gSASc, rcode, "EQ_IND_ID", i)
      pData2(CONST_EQ_IND_ID) = pDataReturn2(CONST_EQ_IND_ID) 'SASDGetValue_Array(gSASc, rcode, "JN2_DOC_DATE", i)
      pData2(CONST_EQ_IND_DATE) = pDataReturn2(CONST_EQ_IND_DATE)
      pData2(CONST_FLAG_OPINION) = pDataReturn2(CONST_FLAG_OPINION) 'SASDGetValue_Array(gSASc, rcode, "FLAG_OPINION", i)
      pData2(CONST_REMARK) = pDataReturn2(CONST_REMARK) 'SASDGetValue_Array(gSASc, rcode, "REMARK", i)
      pData2(CONST_METER) = pDataReturn2(CONST_METER) 'SASDGetValue_Array(gSASc, rcode, "REMARK", i)
      pData2(CONST_LICENSE_NUM) = pDataReturn2(CONST_LICENSE_NUM)
      mArray2.Add pData2()

   Next j
   OldOrg_ID = mArray2.data(1, CONST_ORG_ID2)
   
   GetData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Function Operate(errCode As Long) As Boolean
   On Error GoTo ErrHandle

   Dim tmpOrgCode As String
   Dim tmpOrgName As String
   Dim tmpOrgId As String
   Dim i As Long
   Dim j As Long

   Operate = False
   'COLUMN_FORMAT = "^35|^110|^60|^85|^85|^120|^192|^50|^60|^183|^50;"
   'COLUMN_FORMAT1 = "^35|^110|^60|^85|^85|^40|^25|^55|^32|^32|^32|^32|^32|^32|^50|^60|^43|^40|^40|^60|^50;"
   'DETAIL_FORMAT = "^35|^110|^60|<85|<85|^40|^25|^55|^32|^32|^32|^32|^32|^32|>50|^60|^43|^40|^40|^60|<50;"
   'SUMTOTAL_FORMAT = ">375|^40|^25|^55|>32|>32|>32|>32|>32|>32|>50|>60|>43|>40|>40|>60|<50;"
    COLUMN_FORMAT = "^34|^110|^60|^123|^93|^120|^168|^48|^55|^176|^47;"
    COLUMN_FORMAT1 = "^34|^110|^60|^123|^93|^40|^25|^55|^28|^28|^28|^28|^28|^28|^48|^55|^36|^40|^40|^60|^47;"
    DETAIL_FORMAT = "^34|^110|^60|<123|<93|^40|^25|^55|^28|^28|^28|^28|^28|^28|>48|^55|^36|^40|^40|^60|<47;"
    SUMTOTAL_FORMAT = ">420|^40|^25|^55|>28|>28|>28|>28|>28|>28|>48|>55|>36|>40|>40|>60|<47;"

   If Not GetData(errCode) Then GoTo BEFORE_EXIT
      
   With mvsp
      .Orientation = C_ORIENTATION
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT - 50
      .MarginRight = G_MARGINRIGHT - 50
      
      m_PWidth = mvsp.PageWidth
      m_LWidth = m_PWidth - mvsp.MarginLeft - mvsp.MarginRight
      
      ReDim mSumTotal(SUM_STATUS To SUM_COMMENT3) As Long
      '/////////////////////////////////StartDoc//////////////////////////////////////

      .StartDoc (True)

      .FontName = G_FONTNAMEDETAIL
      .FontSize = 12 'G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbAll
      tmpOrgId = OldOrg_ID
      For i = 1 To Rowcount2
         Row_index = Row_index + 1
         If i = 1 Then
            
            Call PrintDetail(i)
            tot_Record = tot_Record + 1
'*/==== other record===================================================
         Else
            If OldOrg_ID <> mArray2.data(i + 1, CONST_ORG_ID2) And i + 1 < mArray2.ItemCount And tmpOrgId <> mArray2.data(i + 1, CONST_ORG_ID2) Then
               tmpOrgId = mArray2.data(i + 1, CONST_ORG_ID2)
               Call PrintDetail(i + 1, False)
            End If
            
            If OldOrg_ID <> mArray2.data(i, CONST_ORG_ID2) Then
               For j = 1 To mArray.ItemCount
                  If mArray(j, CONST_ORG_ID) = mArray2(i, CONST_ORG_ID2) Then
                     OldOrg_ID = mArray2.data(i, CONST_ORG_ID2)
                        
                     tmpOrgCode = mArray.data(j, CONST_ORG_CODE)
                     tmpOrgName = mArray.data(j, CONST_ORG_NAME)
                        
                     Exit For
                  End If
               Next j
               Call Print_sum
               tot_Record = 0
               Call Clear_sumTotal
               Row_index = 1
               OldOrg_CODE = tmpOrgCode
               OldOrg_NAME = tmpOrgName
               .NewPage
               
            End If
            
            Call PrintDetail(i)
            tot_Record = tot_Record + 1
         End If

      Next i
      
      Call Print_sum
      .TableBorder = tbNone
      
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

Private Sub PrintDetail(i As Long, Optional bAddtable As Boolean = True)
   On Error GoTo ErrHandle

   Dim strprint As String
   Dim strFormat As String
   Dim sDetail As String
   Dim txtHi As Double
   sDetail = DETAIL_FORMAT

   strprint = Format(Row_index, "#,##0") & "|" & Format_DohId(mArray2(i, CONST_F_DOH_NO))
   strprint = strprint & "|" & mArray2(i, CONST_LICENSE_NUM)
   strprint = strprint & "|" & mArray2(i, CONST_CHASSIS_NUM) & "|" & mArray2(i, CONST_ENGINE_CUR_NUM)
            
   If mArray2(i, CONST_EQ_STATUS_LOST) = "Y" Then
      strprint = strprint & "|" & mArray2(i, CONST_EQ_STATUS) & "|X"
      mSumTotal(SUM_STATUS_LOST) = mSumTotal(SUM_STATUS_LOST) + 1
   ElseIf mArray2(i, CONST_EQ_STATUS_LOST) = "N" Then
      If mArray2(i, CONST_EQ_STATUS) <> "A" And mArray2(i, CONST_EQ_STATUS) <> "C" Then
         If mArray2(i, CONST_RENT_LATEST_DATE) <> "" Then
            strprint = strprint & "|" & mArray2(i, CONST_EQ_STATUS) & "(A)" & "|"
         Else
            strprint = strprint & "|" & mArray2(i, CONST_EQ_STATUS) & "|"
         End If
      Else
         strprint = strprint & "|" & mArray2(i, CONST_EQ_STATUS) & "|"
      End If
      mSumTotal(SUM_STATUS) = mSumTotal(SUM_STATUS) + 1
   End If
            
   strprint = strprint & "|" & ThaiDate_Shot(mArray2(i, CONST_RENT_LATEST_DATE))
            
   If mArray2(i, CONST_EQ_IND_ID) = 0 Then
      strprint = strprint & "||||||X"
      mSumTotal(SUM_INDEX0) = mSumTotal(SUM_INDEX0) + 1
            
   ElseIf mArray2(i, CONST_EQ_IND_ID) = 1 Then
      strprint = strprint & "|||||X|"
      mSumTotal(SUM_INDEX1) = mSumTotal(SUM_INDEX1) + 1
            
   ElseIf mArray2(i, CONST_EQ_IND_ID) = 2 Then
      strprint = strprint & "||||X||"
      mSumTotal(SUM_INDEX2) = mSumTotal(SUM_INDEX2) + 1
            
   ElseIf mArray2(i, CONST_EQ_IND_ID) = 3 Then
      strprint = strprint & "|||X|||"
      mSumTotal(SUM_INDEX3) = mSumTotal(SUM_INDEX3) + 1
            
   ElseIf mArray2(i, CONST_EQ_IND_ID) = 4 Then
      strprint = strprint & "||X||||"
      mSumTotal(SUM_INDEX4) = mSumTotal(SUM_INDEX4) + 1
            
   ElseIf mArray2(i, CONST_EQ_IND_ID) = 5 Then
      strprint = strprint & "|X|||||"
      mSumTotal(SUM_INDEX5) = mSumTotal(SUM_INDEX5) + 1
            
   Else
      strprint = strprint & "||||||"
   End If
            
   strprint = strprint & "|" & mArray2(i, CONST_METER) & "|" & ThaiDate_Shot(mArray2(i, CONST_EQ_IND_DATE))
            
   If mArray2(i, CONST_EQ_STATUS) = "E" Then
        strprint = strprint & "|X"
        mSumTotal(SUM_E_STATUS) = mSumTotal(SUM_E_STATUS) + 1
   Else
        strprint = strprint & "|"
   End If
   
   If mArray2(i, CONST_FLAG_OPINION) = "1" Then
      strprint = strprint & "|X||"
      mSumTotal(SUM_COMMENT1) = mSumTotal(SUM_COMMENT1) + 1
               
   ElseIf mArray2(i, CONST_FLAG_OPINION) = "2" Then
      strprint = strprint & "||X|"
      mSumTotal(SUM_COMMENT2) = mSumTotal(SUM_COMMENT2) + 1
               
   ElseIf mArray2(i, CONST_FLAG_OPINION) = "3" Then
      strprint = strprint & "|||X"
      mSumTotal(SUM_COMMENT3) = mSumTotal(SUM_COMMENT3) + 1
               
   Else
      strprint = strprint & "|||"
   End If
            
   strprint = strprint & "|" & mArray2(i, CONST_REMARK)
            
   txtHi = 0
   Call CalTable(mvsp, pcol(), sDetail, strprint, txtHi)
                        
   If Not bAddtable Or i = mArray2.ItemCount Then If mvsp.currentY + txtHi + FOOTER_HEI > mvsp.PageHeight - mvsp.MarginBottom Then bPrintSign = False: mvsp.NewPage
   
   If bAddtable Then Call mvsp.AddTable_MAdj(sDetail, strprint, pcol(), "0|0|0|0|0.93|0|0|0|0|0|0|0|0|0|0|0|0|0|0|0|0")

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   Err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
End Sub

Private Sub Print_sum()
   On Error GoTo ErrHandle

   Dim strprint As String
   Dim tot As Long
   Dim sSum As String

   sSum = SUMTOTAL_FORMAT

   If mvsp.currentY + FOOTER_HEI > mvsp.PageHeight - mvsp.MarginBottom Then bPrintSign = False: mvsp.NewPage
'   SUMTOTAL_FORMAT = ">410|^40|^25|^55|>32|>32|>32|>32|>32|>32|>50|>60|>43|>40|>40|>60|<50;"
   strprint = "รวมทั้งสิ้นจำนวน" & Space$(2) & tot_Record & Space$(2) & "รายการ" & Space$(1) & "|" & mSumTotal(SUM_STATUS) - mSumTotal(SUM_STATUS_LOST) & "|" & _
      mSumTotal(SUM_STATUS_LOST) & "||" & mSumTotal(SUM_INDEX5) & "|" & _
      mSumTotal(SUM_INDEX4) & "|" & mSumTotal(SUM_INDEX3) & "|" & _
      mSumTotal(SUM_INDEX2) & "|" & mSumTotal(SUM_INDEX1) & "|" & _
      mSumTotal(SUM_INDEX0) & "|||" & mSumTotal(SUM_E_STATUS) & "|" & _
      mSumTotal(SUM_COMMENT1) & "|" & mSumTotal(SUM_COMMENT2) & "|" & mSumTotal(SUM_COMMENT3) & "|;"
   Call mvsp.AddTable(sSum, "", strprint, pcol())

   Call Print_Last
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Print_sum")
   Err.Raise gErrhandler.LastErrNo, "Print_sum", gErrhandler.LastErrMsg
End Sub

Private Sub Clear_sumTotal()
   On Error GoTo ErrHandle
      
   mSumTotal(SUM_STATUS) = 0
   mSumTotal(SUM_STATUS_LOST) = 0
   mSumTotal(SUM_INDEX5) = 0
   mSumTotal(SUM_INDEX4) = 0
   mSumTotal(SUM_INDEX3) = 0
   mSumTotal(SUM_INDEX2) = 0
   mSumTotal(SUM_INDEX1) = 0
   mSumTotal(SUM_INDEX0) = 0
   mSumTotal(SUM_E_STATUS) = 0
   mSumTotal(SUM_COMMENT1) = 0
   mSumTotal(SUM_COMMENT2) = 0
   mSumTotal(SUM_COMMENT3) = 0

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Clear_sumTotal")
   Err.Raise gErrhandler.LastErrNo, "Clear_sumTotal", gErrhandler.LastErrMsg
End Sub

Private Sub Print_Last()
   Dim strFormat As String
   Dim strprint As String
   Dim strprint2 As String
   Dim bufhight As Double
   Dim tmpPen As Long
   Dim tmpBorder As TableBorderSettings
   Dim y1 As Long
   Dim txHi As Double

   With mvsp
      tmpPen = .penStyle
      bufhight = .currentY
      tmpBorder = .TableBorder
      strFormat = "<20|<30|30|20;"

      .TableBorder = tbNone
      
      strprint = "กรณีได้รับเครื่องจักรใหม่ในปีงบประมาณที่ผ่านมาให้ระบุวันที่ได้รับด้วย|"
      Call mvsp.AddTable("<100|", "", strprint, pcol())
      
      txHi = 0
      strprint = "|||;"
      Call CalTable(mvsp, pcol(), strFormat, strprint, txHi)
      Call mvsp.AddTable(strFormat, "", strprint, pcol(), , , , , False)
      
      strprint = "คำอธิบาย สถานะเครื่องจักรกล|สถานะ A = อยู่ระหว่างเช่าใช้งาน,|สถานะ B = อยู่ระหว่างซ่อมในโรงงาน,|สถานะ C = อยู่ระหว่างรอการเช่าใช้งาน;"
      strprint2 = "|สถานะ D = เสนออนุมัติจำหน่ายและรออนุมัติ,|สถานะ E = อนุมัติจำหน่ายแล้ว,|สถานะ F = อยู่ระหว่าง Lock เครื่องจักร;"
      Call CalTable(mvsp, pcol(), strFormat, strprint, txHi)
      Call CalTable(mvsp, pcol(), strFormat, strprint2, txHi)
      Call NewPageIfOverFlow(strFormat, strprint, strprint2)
      Call mvsp.AddTable(strFormat, "", strprint, pcol(), , , , , False)
      Call mvsp.AddTable(strFormat, "", strprint2, pcol(), , , , , False)
      
      strprint = "|สถานะ J = ซ่อมแต่ใช้งานได้||;"
      Call mvsp.AddTable(strFormat, "", strprint, pcol(), , , , , False)
      
      strprint = "|||;"
      Call CalTable(mvsp, pcol(), strFormat, strprint, txHi)
      Call mvsp.AddTable(strFormat, "", strprint, pcol(), , , , , False)
      
      strFormat = ">20|^10|^5|^10|^5|^20|>5|^15|<10;"
      strprint = "คณะกรรมการเริ่มทำการตรวจสอบวันที่|" & _
         ThaiDate(mArray.data(1, CONST_AUDIT_DATE_FROM)) & _
         "|เสร็จวันที่|" & ThaiDate(mArray.data(1, CONST_AUDIT_DATE_TO)) & _
         "|||ลงชื่อ|" & _
         "|ประธานกรรมการ;"
         
      strprint2 = "||||||(|" & mArray.data(1, CONST_COMM1_NAME) & "|);"
      Call NewPageIfOverFlow(strFormat, strprint, strprint2)
      Call CalTable(mvsp, pcol(), strFormat, strprint, txHi)
      Call .AddTable(strFormat, "", strprint, pcol())
      
      .penStyle = psDot
      y1 = mvsp.currentY
      .currentY = .currentY - CONST_ADJ_Y
      Call DrawLineHorizonSpecial(mvsp, pcol(), strFormat, 2, 2)
      Call DrawLineHorizonSpecial(mvsp, pcol(), strFormat, 4, 4)
      Call DrawLineHorizonSpecial(mvsp, pcol(), strFormat, 8, 8)
      .currentY = y1
      .penStyle = tmpPen
      
      Call CalTable(mvsp, pcol(), strFormat, strprint, txHi)
      Call .AddTable(strFormat, "", strprint2, pcol())

      .penStyle = psDot
      y1 = mvsp.currentY
      .currentY = .currentY - CONST_ADJ_Y
      Call DrawLineHorizonSpecial(mvsp, pcol(), strFormat, 8, 8)
      .currentY = y1
      .penStyle = tmpPen
      
      strprint = "||||||||;"
      Call CalTable(mvsp, pcol(), strFormat, strprint, txHi)
      Call .AddTable(strFormat, "", strprint, pcol())

      strprint = "||||||ลงชื่อ||กรรมการ;"
      strprint2 = "||||||(|" & mArray.data(1, CONST_COMM2_NAME) & "|);"
      Call NewPageIfOverFlow(strFormat, strprint, strprint2)
      Call CalTable(mvsp, pcol(), strFormat, strprint, txHi)
      Call .AddTable(strFormat, "", strprint, pcol())
      
      .penStyle = psDot
      y1 = mvsp.currentY
      .currentY = .currentY - CONST_ADJ_Y
      Call DrawLineHorizonSpecial(mvsp, pcol(), strFormat, 8, 8)
      .currentY = y1
      .penStyle = tmpPen
      
      Call CalTable(mvsp, pcol(), strFormat, strprint, txHi)
      Call .AddTable(strFormat, "", strprint2, pcol())

      .penStyle = psDot
      y1 = mvsp.currentY
      .currentY = .currentY - CONST_ADJ_Y
      Call DrawLineHorizonSpecial(mvsp, pcol(), strFormat, 8, 8)
      .currentY = y1
      .penStyle = tmpPen
      
      strprint = "||||||||;"
      Call CalTable(mvsp, pcol(), strFormat, strprint, txHi)
      Call .AddTable(strFormat, "", strprint, pcol())

      strprint = "||||||ลงชื่อ||กรรมการ;"
      strprint2 = "||||||(|" & mArray.data(1, CONST_COMM3_NAME) & "|);"
      Call NewPageIfOverFlow(strFormat, strprint, strprint2)
      Call CalTable(mvsp, pcol(), strFormat, strprint, txHi)
      Call .AddTable(strFormat, "", strprint, pcol())
      
      .penStyle = psDot
      y1 = mvsp.currentY
      .currentY = .currentY - CONST_ADJ_Y
      Call DrawLineHorizonSpecial(mvsp, pcol(), strFormat, 8, 8)
      .currentY = y1
      .penStyle = tmpPen
      
      Call CalTable(mvsp, pcol(), strFormat, strprint, txHi)
      Call .AddTable(strFormat, "", strprint2, pcol())

      .penStyle = psDot
      y1 = mvsp.currentY
      mvsp.currentY = mvsp.currentY - CONST_ADJ_Y
      Call DrawLineHorizonSpecial(mvsp, pcol(), strFormat, 8, 8)
      mvsp.currentY = y1
      mvsp.penStyle = tmpPen
      
      bufhight = bufhight - .currentY
      .penStyle = tmpPen
      .TableBorder = tmpBorder
   End With
   bPrintSign = False
End Sub

Private Sub NewPageIfOverFlow(strFormat As String, strprint As String, strprint2 As String)
   Dim tmpFormat As String
   Dim tmpH As Long
   With mvsp
      tmpFormat = VSP_CalTable(strFormat, .PageWidth - .MarginLeft - .MarginRight, pcol)
      .CalcTable = tmpFormat & strprint & strprint2
      If .currentY + .TextHei > .PageHeight - .MarginBottom Then
         Call .NewPage
         .Text = vbNewLine
      End If
   End With

BEFORE_EXIT:
End Sub
