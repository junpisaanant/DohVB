VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR132"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Option Base 1
Implements clsReport

Private Const MODULE_NAME = "clsRptEMSR132"
Private Const SCREEN_ID = "EMSR132"
Private Const TITLE_NAME = "สรุปค่าเสื่อมราคาเครื่องจักร ประจำปีงบประมาณ "
Private Const TITLE_NAME2 = "เครื่องจักรกลประเภท"
Private Const C_ORIENTATION = orLandscape

Private Const NEW_LINE = ";" ' VSP NEW LINE SYMBOL

Private C_HEAD_FILE_FORMAT As String
Private C_HEAD_EXPORT_FORMAT As String

Private COLUMN_FORMAT  As String
Private DETAIL_FORMAT  As String
Private TOTAL_FORMAT As String

Private EXPORT_COLUMN_FORMAT  As String
Private EXPORT_DETAIL_FORMAT  As String
Private EXPORT_TOTAL_FORMAT As String

Private Rowcount As Long
Private Rowcount2 As Long

Private flaglastrec As Boolean
Private flagOrg As Boolean

Private mArray As CgrdArray
Private mArray2 As CgrdArray
Private mExcel As Object
Private WithEvents mvsp As SVSP
Attribute mvsp.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mSumTotal() As Double
Private OldDoh_no As String
Private mYear As String
Private mMonth As String
Private mOrgLastCondition As String
Private mOrgCondition As String
Private mOrgCode As String
Private mCol() As Long

Private yy As Long
Private Row_id As Long
Private mStartYHeader As Double
Private mLastYofPage As Double

Private assetFoward As Double
Private assetOfMonth  As Double
Private sumAsset As Double
Private totalAssetForward As Double
Private totalAssetOfmonth As Double
Private totalAssetInc As Double
Private totalAssetDec As Double
Private totalSumAsset As Double

Private deprecFoward  As Double
Private deprecValue As Double
Private sumDeprec As Double
Private totalDeprecFoward As Double
Private totalDeprecValue As Double
Private totalSumDeprec As Double

Private assetOfMonth2  As Double
Private deprecValue2 As Double
Private totalAssetOfMonth2 As Double
Private totalDeprecValue2 As Double

Private summary As Double
Private totalSummary As Double
Private totalEQCount As Double

Private lastAssetForward As Double
Private lastAssetOfmonth As Double
Private lastAssetInc As Double
Private lastAssetDec As Double
Private lastSumAsset As Double

Private lastDeprecFoward As Double
Private lastDeprecValue As Double
Private lastSumDeprec As Double

Private lastAssetOfMonth2 As Double
Private lastDeprecValue2 As Double
Private lastSummary As Double
Private lastEQCount As Double

Private mFromDate As String
Private mToDate As String
Private mHeaderTableCondition As String

Private mOverlayY As Double
Private mPrintTotal  As Boolean

Private Enum COL
   CONST_RENT_GROUP_CODE = 0
   CONST_RENT_GROUP_NAME
   CONST_EQ_COUNT
   CONST_ASSET_FORWARD
   CONST_ASSET_OF_MONTH
   CONST_SUM_ASSET
   CONST_DEPREC_FORWARD
   CONST_DEPREC_VALUE
   CONST_DEPREC_ACCR
   CONST_SUM_ALL
   CONST_ORG_CODE
   CONST_ORG_NAME
   CONST_ASSET_INC
   CONST_ASSET_DEC
   CONST_COL_COUNT
End Enum

Private Enum COL2
   CONST_RENT_GROUP_CODE2 = 0
   CONST_ASSET_OF_MONTH2
   CONST_DEPREC_VALUE2
   CONST_ORG_CODE2
   CONST_ASSET_INC2
   CONST_ASSET_DEC2
   CONST_COL_COUNT2
End Enum

Private Sub Class_Initialize()
On Error GoTo ErrHandle
    
    mblnPrintHeader = True
    mblnNewPage = True
    
BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
    Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle
   
   Call ClearParam
   Set mArray = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
    Err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
End Sub

Private Sub clsReport_AddParam(ByVal varItem As Variant, ByVal strName As String)
On Error GoTo ErrHandle
    
    Call mParam.Add(varItem, strName)
    
BEFORE_EXIT:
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
    
BEFORE_EXIT:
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
    
BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "ClearParam")
    Err.Raise gErrhandler.LastErrNo, "ClearParam", gErrhandler.LastErrMsg
End Sub

Private Property Set clsReport_Excel(RHS As Object)
On Error GoTo ErrHandle
   
   Set mExcel = RHS
   
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_Excel")
   Err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_Excel", gErrhandler.LastErrMsg
End Property

Private Function clsReport_ExcelPrint(errcode As Long) As Boolean
On Error GoTo ErrHandle
   
   clsReport_ExcelPrint = False
   
   If mExcel Is Nothing Then GoTo BEFORE_EXIT
   If Not ExcelPrint(errcode) Then GoTo BEFORE_EXIT
   
   clsReport_ExcelPrint = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ExcelPrint")
   Err.Raise gErrhandler.LastErrNo, "clsReport_ExcelPrint", gErrhandler.LastErrMsg
End Function

Public Function ExcelPrint(errcode As Long) As Boolean
On Error GoTo ErrHandle
   
   ExcelPrint = False
   
   ExcelPrint = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ExcelPrint")
   Err.Raise gErrhandler.LastErrNo, "ExcelPrint", gErrhandler.LastErrMsg
End Function

Private Property Set clsReport_VSPrinter(RHS As SVSP)
On Error GoTo ErrHandle
   
   Set mvsp = RHS
   
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_VSPrinter")
   Err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_VSPrinter", gErrhandler.LastErrMsg
End Property

Private Function clsReport_Previews(errcode As Long) As Boolean
On Error GoTo ErrHandle
   
   clsReport_Previews = False
   
   If mvsp Is Nothing Then GoTo BEFORE_EXIT
   If Not Previews(errcode) Then GoTo BEFORE_EXIT
   
   clsReport_Previews = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(errcode As Long) As Boolean
On Error GoTo ErrHandle
   
   clsReport_Prints = False
   
   If mvsp Is Nothing Then GoTo BEFORE_EXIT
   If Not Prints(errcode) Then GoTo BEFORE_EXIT
   
   clsReport_Prints = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function

Public Function Previews(errcode As Long) As Boolean
On Error GoTo ErrHandle
   
   Previews = False
   
   Set mArray = New CgrdArray
   Set mArray2 = New CgrdArray
   
   If Not GetData(errcode) Then GoTo BEFORE_EXIT
   If Not Operate(True, errcode) Then GoTo BEFORE_EXIT
   
   Previews = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   Err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Public Function Prints(errcode As Long) As Boolean
On Error GoTo ErrHandle
   
   Prints = False
   
   If Not Operate(False, errcode) Then GoTo BEFORE_EXIT
   
   Prints = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   Err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg
End Function

Private Sub mVSP_EndPage()
On Error GoTo ErrHandle

   mvsp.CancelPrintFile = Not flagOrg
   
   If mArray.ItemCount > 0 Then Call PrintTotal(mPrintTotal)
   
   mvsp.CancelPrintFile = mvsp.SaveFile And Not flaglastrec
   
   Call PrintFooterGlobal(mvsp, SCREEN_ID)
   
   Call DrawLineVerticalSpecial(mvsp, mCol, COLUMN_FORMAT, 1, mvsp.currentY, mStartYHeader)

   mvsp.CancelPrintFile = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle
   
   Dim blnFBold As Boolean
   Dim blnFItalic As Boolean
   Dim blnFUnderLine As Boolean
   Dim intFSize As Integer
   Dim tblBorder As TableBorderSettings
   Dim strtype As String
   Dim strReportCode As String
   Dim strReportName As String
   Dim strDate As String

   Dim mOrgtask As String
   Dim sCondition As String
   
   Dim printData As String
   Dim exportData As String
   
   C_HEAD_FILE_FORMAT = "<26|^53|>21" & NEW_LINE
   C_HEAD_EXPORT_FORMAT = "<60|^40|" & NEW_LINE
   
   With mvsp
      
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder

      If Not mblnNewPage Then Exit Sub
      
      .CancelPrintFile = .SaveFile And IIf(.CurrentPage > 1, True, False)
      
      If mParam("RENT_COND_CODE") = g_REND_TYPE Then
         strtype = frmEMSS126.optIn.Caption
      ElseIf mParam("RENT_COND_CODE") = g_SUPPORT_TYPE Then
         strtype = frmEMSS126.optOut.Caption
      End If
      
      sCondition = "เงื่อนไข: "
             
      If mParam("BUDGET_EQUIP_TYPE") = gBudgetEquipType.NonGov_Code Then
         sCondition = sCondition & "ประเภทเงินเครื่องจักรกล งานเงินทุนหมุนเวียน"
      ElseIf mParam("BUDGET_EQUIP_TYPE") = gBudgetEquipType.Gov_Code Then
         sCondition = sCondition & "ประเภทเงินเครื่องจักรกล นอกเงินทุนหมุนเวียน"
      Else
         sCondition = sCondition & "ประเภทเงินเครื่องจักรกล ทั้งหมด"
      End If
      
      ' ======= Default Report Head  ================
      mOverlayY = .currentY
      
      .TableBorder = tbNone
      
      .FontName = G_FONTNAMETOP
      strDate = GetReportDateTime
      
      .FontSize = G_FONTSIZETOP
      
      exportData = TITLE_NAME & mYear & " " & mMonth & "|" & NEW_LINE
      printData = "|" & exportData
      
      .ForceExportData = False
      .ForcePrintData = True
      
      .StartTable
         Call .AddTable(C_HEAD_FILE_FORMAT, "", printData, mCol)
         Call .TableCell(G_FONTBOLDTOP, tcFontBold, 1, 2)
      .EndTable
      
      .ForceExportData = True
      .ForcePrintData = False
      
      Call .AddTable(C_HEAD_EXPORT_FORMAT, "", exportData, mCol)
      
      If mParam("ORG_TASK_NAME") <> "" Then
         mOrgtask = "   ประเภทงาน : " & mParam("ORG_TASK_NAME")
      End If
      
      exportData = TITLE_NAME2 & " : " & strtype & mOrgtask & "|" & strDate & NEW_LINE
      printData = "|" & exportData
      
      .ForceExportData = False
      .ForcePrintData = True
      
      .StartTable
         Call .AddTable(C_HEAD_FILE_FORMAT, "", printData, mCol)
         Call .TableCell(G_FONTBOLDTOP, tcFontBold, 1, 2)
         Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 3)
      .EndTable
      
      .ForceExportData = True
      .ForcePrintData = False
      
      Call .AddTable(C_HEAD_EXPORT_FORMAT, "", exportData, mCol)
            
      exportData = "ศูนย์เครื่องจักรกล : " & mOrgCondition & "|" & NEW_LINE
      printData = "|" & exportData
      
      .ForceExportData = False
      .ForcePrintData = True
      
      .StartTable
         Call .AddTable(C_HEAD_FILE_FORMAT, "", printData, mCol)
         Call .TableCell(G_FONTBOLDTOP, tcFontBold, 1, 2)
      .EndTable
      
      printData = sCondition & "||" & NEW_LINE
      exportData = printData
      
      .FontSize = G_FONTSIZEDETAIL
      
      Call .AddTable(C_HEAD_FILE_FORMAT, "", printData, mCol)
      
      .ForceExportData = True
      .ForcePrintData = False
      
      Call .AddTable(C_HEAD_FILE_FORMAT, "", exportData, mCol)
      
      .ForcePrintData = True
      
      Call PrintHeader
      
      .TableBorder = tblBorder
      .FontSize = intFSize
      .FontBold = blnFBold

      .CancelPrintFile = False
   
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeader()
On Error GoTo ErrHandle

   Dim tbdTemp As TableBorderSettings
   
   Dim printData As String
   Dim exportData As String

   If Not mblnPrintHeader Then Exit Sub
   
   COLUMN_FORMAT = "^!4|^!16|^!4|^!6|^!9|^!8|^!8|^!9|^!9|^!9|^!9|^!9" & NEW_LINE
   EXPORT_COLUMN_FORMAT = "^8|^!4|^!14|^!4|^!6|^!8|^!8|^!8|^!8|^!8|^!8|^!8|^!8" & NEW_LINE
   
   With mvsp
   
      .FontName = G_FONTNAMEHEADER
      .FontSize = G_FONTSIZEHEADER
      .FontBold = G_FONTBOLDHEADER
      tbdTemp = .TableBorder
      
      .TableBorder = tbTop
      mStartYHeader = .currentY + 20
      
      Call DrawLineHorizonSpecial(mvsp, mCol, COLUMN_FORMAT, 1, 12)
      
      printData = "ลำดับ|รายละเอียดเครื่องจักร|รหัส|จำนวน|ทรัพย์สินยกมา|ทรัพย์สินเพิ่ม|ทรัพย์สินลด|รวมทรัพย์สิน|ค่าเสื่อมราคายกมา|ค่าเสื่อมราคา|ค่าเสื่อมราคาสะสม|ทรัพย์สินสุทธิ" & NEW_LINE
      exportData = "ศูนย์|" & printData
      
      .ForceExportData = False
      .ForcePrintData = True
      
      Call .AddTable(COLUMN_FORMAT, "", printData, mCol(), , , , , False)
      
      .ForceExportData = True
      .ForcePrintData = False
      
      Call .AddTable(EXPORT_COLUMN_FORMAT, "", exportData, mCol())
      
      .TableBorder = tbColumns
      
      printData = "ที่||กลุ่ม|คัน /| " & Internal2THShortDate(mFromDate) & "|ระหว่างปี|ระหว่างปี| " & Internal2THShortDate(mToDate) & "|" & Internal2THShortDate(mFromDate) & "|ปี " & mYear & "|ณ 30 ก.ย." & yy & "|ณ " & Internal2THShortDate(mToDate) & NEW_LINE
      exportData = "เครื่องจักรกล|" & printData
      
      .ForceExportData = False
      .ForcePrintData = True
      
      Call .AddTable(COLUMN_FORMAT, "", printData, mCol(), , , , , False)
      
      .ForceExportData = True
      .ForcePrintData = False
      
      Call .AddTable(EXPORT_COLUMN_FORMAT, "", exportData, mCol())
      
      printData = "||ค่าเช่า|เครื่อง||||||||" & NEW_LINE
      exportData = "|" & printData
      
      .ForceExportData = False
      .ForcePrintData = True
      
      Call .AddTable(COLUMN_FORMAT, "", printData, mCol(), , , , , False)
      
      .ForceExportData = True
      .ForcePrintData = False
      
      Call .AddTable(EXPORT_COLUMN_FORMAT, "", exportData, mCol())
      
      .ForcePrintData = True
      
      Call DrawLineHorizonSpecial(mvsp, mCol, COLUMN_FORMAT, 1, 12)
      
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub

Private Function GetData(errcode As Long) As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim sData As String
   Dim lngRowCount As Long, lngColCount As Long
   Dim lngRowCount2 As Long, lngColCount2 As Long
   Dim pData() As String, pDataReturn() As String
   Dim pData2() As String, pDataReturn2() As String
   Dim i As Long
   Dim strPrint As String

   Dim cls As clsPipeData
   Dim cls2 As clsPipeData

   GetData = False
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   mMonth = ""
   
   If mParam("MONTH_SRH_FROM") <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "MONTH_SRH_FROM", mParam("MONTH_SRH_FROM")) Then GoTo BEFORE_EXIT
      mMonth = "เดือน" & LongMonthTH(val(mParam("MONTH_SRH_FROM")))
      mHeaderTableCondition = "เดือน"
   Else
      mHeaderTableCondition = "ปี"
   End If
            
   If mParam("MONTH_SRH_TO") <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "MONTH_SRH_TO", mParam("MONTH_SRH_TO")) Then GoTo BEFORE_EXIT
      mMonth = mMonth & " - " & LongMonthTH(val(mParam("MONTH_SRH_TO")))
   End If
 
   If Not SASDAddVar(gSaSc, pSASD, "FROM_ORG_CODE", mParam("FROM_ORG_CODE")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TO_ORG_CODE", mParam("TO_ORG_CODE")) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_TASK_CODE", mParam("ORG_TASK_CODE")) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", mParam("BUDGET_EQUIP_TYPE")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_COND_CODE", mParam("RENT_COND_CODE")) Then GoTo BEFORE_EXIT
   If mParam("BUDGET_YEAR") <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, "E1_RepEMSR132", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, errcode) Then
      If errcode <> RET_DATA_NOT_FOUND Then
         GoTo BEFORE_EXIT
      Else
         GetData = True
         GoTo BEFORE_EXIT
      End If
   End If
   
   Set mArray = New CgrdArray
   mArray.init (COL.CONST_COL_COUNT)
   mArray.Clear
   
   Set mArray2 = New CgrdArray
   mArray2.init (CONST_COL_COUNT2)
   mArray2.Clear
   
   lngRowCount = val(SASDGetValue(gSaSc, rcode, row_count))
   lngRowCount2 = val(SASDGetValue(gSaSc, rcode, ROW_COUNT_2))
   
   ReDim pData(0 To COL.CONST_COL_COUNT - 1) As String
 
   mFromDate = SASDGetValue(gSaSc, rcode, "FROM_DATE")
   mToDate = SASDGetValue(gSaSc, rcode, "TO_DATE")
   
   Set cls = New clsPipeData
   Set cls2 = New clsPipeData
   If lngRowCount > 0 Then
      If Not cls.init(gSaSc, ColumnPipe, lngRowCount, COL.CONST_COL_COUNT, rcode) Then GoTo BEFORE_EXIT
      Call cls.SetValue(COL.CONST_RENT_GROUP_NAME, "RENT_GROUP_NAME")
      Call cls.SetValue(COL.CONST_RENT_GROUP_CODE, "RENT_GROUP_CODE")
      Call cls.SetValue(COL.CONST_EQ_COUNT, "EQ_COUNT")
      Call cls.SetValue(COL.CONST_ASSET_FORWARD, "ASSET_FORWARD")
      Call cls.SetValue(COL.CONST_ASSET_OF_MONTH, "ASSET_OF_MONTH")
      Call cls.SetValue(COL.CONST_DEPREC_FORWARD, "DEPREC_FORWARD")
      Call cls.SetValue(COL.CONST_DEPREC_VALUE, "DEPREC_VALUE")
      Call cls.SetValue(COL.CONST_DEPREC_FORWARD, "DEPREC_FORWARD")
      Call cls.SetValue(COL.CONST_DEPREC_VALUE, "DEPREC_VALUE")
      Call cls.SetValue(COL.CONST_ORG_CODE, "ORG_FULLCODE")
      Call cls.SetValue(COL.CONST_ORG_NAME, "ORG_NAME")
      Call cls.SetValue(COL.CONST_ASSET_INC, "ASSET_INC")
      Call cls.SetValue(COL.CONST_ASSET_DEC, "ASSET_DEC")
   End If
   If lngRowCount2 > 0 Then
      If Not cls2.init(gSaSc, ColumnPipe, lngRowCount2, CONST_COL_COUNT2, rcode) Then GoTo BEFORE_EXIT
      Call cls2.SetValue(CONST_RENT_GROUP_CODE2, "RENT_GROUP_CODE2")
      Call cls2.SetValue(CONST_ASSET_OF_MONTH2, "ASSET_OF_MONTH2")
      Call cls2.SetValue(CONST_DEPREC_VALUE2, "DEPREC_VALUE2")
      Call cls2.SetValue(CONST_ORG_CODE2, "ORG_FULLCODE2")
      Call cls2.SetValue(CONST_ASSET_INC2, "ASSET_INC2")
      Call cls2.SetValue(CONST_ASSET_DEC2, "ASSET_DEC2")
   End If

   mArray.Clear
   
   For i = 1 To lngRowCount
      pData(COL.CONST_RENT_GROUP_NAME) = cls.GetValue(COL.CONST_RENT_GROUP_NAME)
      pData(COL.CONST_RENT_GROUP_CODE) = cls.GetValue(COL.CONST_RENT_GROUP_CODE)
      pData(COL.CONST_EQ_COUNT) = cls.GetValue(COL.CONST_EQ_COUNT)
      pData(COL.CONST_ASSET_FORWARD) = cls.GetValue(COL.CONST_ASSET_FORWARD)
      pData(COL.CONST_ASSET_OF_MONTH) = cls.GetValue(COL.CONST_ASSET_OF_MONTH)
      pData(COL.CONST_DEPREC_FORWARD) = cls.GetValue(COL.CONST_DEPREC_FORWARD)
      pData(COL.CONST_DEPREC_VALUE) = cls.GetValue(COL.CONST_DEPREC_VALUE)
      pData(COL.CONST_ORG_CODE) = cls.GetValue(COL.CONST_ORG_CODE)
      pData(COL.CONST_ORG_NAME) = cls.GetValue(COL.CONST_ORG_NAME)
      pData(COL.CONST_ASSET_INC) = cls.GetValue(COL.CONST_ASSET_INC)
      pData(COL.CONST_ASSET_DEC) = cls.GetValue(COL.CONST_ASSET_DEC)
      mArray.Add pData
   Next i
   
   ReDim pData(0 To CONST_COL_COUNT2 - 1) As String
   mArray2.Clear
   For i = 1 To lngRowCount2
      pData(CONST_RENT_GROUP_CODE2) = cls2.GetValue(CONST_RENT_GROUP_CODE2)
      pData(CONST_ASSET_OF_MONTH2) = cls2.GetValue(CONST_ASSET_OF_MONTH2)
      pData(CONST_DEPREC_VALUE2) = cls2.GetValue(CONST_DEPREC_VALUE2)
      pData(CONST_ORG_CODE2) = cls2.GetValue(CONST_ORG_CODE2)
      pData(CONST_ASSET_INC2) = cls2.GetValue(CONST_ASSET_INC2)
      pData(CONST_ASSET_DEC2) = cls2.GetValue(CONST_ASSET_DEC2)
      mArray2.Add pData
   
   Next i
   
   mOrgCode = mArray(1, COL.CONST_ORG_CODE)
   mOrgCondition = "[" & Format_Org(mOrgCode) & "] " & mArray(1, COL.CONST_ORG_NAME)
   
   GetData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Function Operate(blnPreview As Boolean, errcode As Long) As Boolean
On Error GoTo ErrHandle
   
   Operate = False
   
   Dim i As Long
   Dim j As Long
   
   Dim printData As String
   Dim exportData As String
   
   Dim haveAsset2 As Boolean

   Dim assetInc  As Double
   Dim assetDec  As Double
   Dim assetInc2  As Double
   Dim assetDec2  As Double
   Dim eqCount  As Double
   
   DETAIL_FORMAT = "^!4|<!16|^!4|>!6|>!9|>!8|>!8|>!9|>!9|>!9|>!9|>!9" & NEW_LINE
   EXPORT_DETAIL_FORMAT = "^4|^!4|<!12|^!4|>!6|>!9|>!8|>!8|>!9|>!9|>!9|>!9|>!9" & NEW_LINE
   
   flaglastrec = False
   
   With mvsp
      .newlineSymbol = NEW_LINE
      .TableSep = "|" & NEW_LINE
      
      .Orientation = C_ORIENTATION
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      
      mYear = mParam("BUDGET_YEAR")
      yy = right$(mYear, 2)
      .StartDoc
      
      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      
      totalAssetOfmonth = 0
      totalAssetOfMonth2 = 0
      totalSumAsset = 0
      totalDeprecFoward = 0
      totalDeprecValue = 0
      totalDeprecValue2 = 0
      totalSumDeprec = 0
      totalSummary = 0
      totalAssetForward = 0
      totalEQCount = 0
      totalAssetInc = 0
      totalAssetDec = 0

      lastAssetForward = 0
      lastAssetOfmonth = 0
      lastSumAsset = 0
      lastDeprecFoward = 0
      lastDeprecValue = 0
      lastSumDeprec = 0
      lastAssetOfMonth2 = 0
      lastDeprecValue2 = 0
      lastSummary = 0
      lastEQCount = 0
      eqCount = 0
      
      For i = 1 To mArray.ItemCount
         Row_id = Row_id + 1
         haveAsset2 = False
         flagOrg = False
         
         assetFoward = val(mArray(i, COL.CONST_ASSET_FORWARD))
         assetOfMonth = val(mArray(i, COL.CONST_ASSET_OF_MONTH))
         
         If val(mArray(i, COL.CONST_ASSET_OF_MONTH)) > 0 Then
            assetInc = val(mArray(i, COL.CONST_ASSET_OF_MONTH))

         Else
            assetDec = val(mArray(i, COL.CONST_ASSET_OF_MONTH))
         End If
         
         deprecValue = val(mArray(i, COL.CONST_DEPREC_VALUE))
         deprecFoward = val(mArray(i, COL.CONST_DEPREC_FORWARD))
         eqCount = val(mArray(i, COL.CONST_EQ_COUNT))

         assetOfMonth2 = 0
         deprecValue2 = 0
         
         For j = 1 To mArray2.ItemCount
           If mArray(i, COL.CONST_RENT_GROUP_CODE) = mArray2(j, CONST_RENT_GROUP_CODE2) And _
              mArray(i, COL.CONST_ORG_CODE) = mArray2(j, CONST_ORG_CODE2) Then
              assetOfMonth2 = val(mArray2(j, CONST_ASSET_OF_MONTH2))
              deprecValue2 = val(mArray2(j, CONST_DEPREC_VALUE2))
              assetInc2 = val(mArray2(j, CONST_ASSET_INC2))
              assetDec2 = val(mArray2(j, CONST_ASSET_DEC2))
              
              haveAsset2 = True
               If mOrgCode = mArray(i, COL.CONST_ORG_CODE) Then Exit For
           End If
         Next j
         
         If mOrgCode <> mArray(i, COL.CONST_ORG_CODE) Then
            flagOrg = True
            
            mOrgLastCondition = mOrgCondition
            mOrgCode = mArray(i, COL.CONST_ORG_CODE)
            mOrgCondition = "[" & Format_Org(mOrgCode) & "] " & mArray(i, COL.CONST_ORG_NAME)
            
            .NewPage
            
            Row_id = 1
            totalAssetOfmonth = 0
            totalAssetOfMonth2 = 0
            totalSumAsset = 0
            totalDeprecFoward = 0
            totalDeprecValue = 0
            totalDeprecValue2 = 0
            totalSumDeprec = 0
            totalSummary = 0
            totalAssetForward = 0
            totalEQCount = 0
         End If
         
         sumAsset = assetFoward + assetOfMonth
         sumDeprec = deprecFoward + deprecValue2 + deprecValue
         summary = sumAsset - sumDeprec
'         assetInc = assetInc + assetInc2
'         assetDec = assetDec + assetDec2
         totalEQCount = totalEQCount + eqCount

         totalAssetOfmonth = assetOfMonth + totalAssetOfmonth
         totalAssetOfMonth2 = assetOfMonth2 + totalAssetOfMonth2
         totalSumAsset = sumAsset + totalSumAsset
         totalDeprecFoward = deprecFoward + totalDeprecFoward
         totalDeprecValue = deprecValue + totalDeprecValue
         totalDeprecValue2 = deprecValue2 + totalDeprecValue2
         totalSumDeprec = sumDeprec + totalSumDeprec
         totalSummary = summary + totalSummary
         totalAssetForward = assetFoward + totalAssetForward
         totalAssetInc = assetInc + totalAssetInc
         totalAssetDec = assetDec + totalAssetDec
         
         lastAssetForward = lastAssetForward + assetFoward
         lastAssetOfmonth = lastAssetOfmonth + assetOfMonth
         lastAssetInc = lastAssetInc + assetInc
         lastAssetDec = lastAssetDec + assetDec
         lastSumAsset = lastSumAsset + sumAsset
         lastDeprecFoward = lastDeprecFoward + deprecFoward
         lastDeprecValue = lastDeprecValue + deprecValue
         lastSumDeprec = lastSumDeprec + sumDeprec
         lastAssetOfMonth2 = lastAssetOfMonth2 + assetOfMonth2
         lastDeprecValue2 = lastDeprecValue2 + deprecValue2
         lastSummary = lastSummary + summary
         lastEQCount = lastEQCount + eqCount

         '         "ลำดับที่|รายละเอียดเครื่องจักรกล|รหัสกลุ่มค่าเช่า|จำนวน คัน / เครื่อง|ทรัพย์สินยกมา|ทรัพย์สินเพิ่ม|ทรัพย์สินลด|รวมสินทรัพย์|ค่าเสื่อมราคายกมา|ค่าเลื่อมราคา ปี|ค่าเสื่อมสะสม|ทรัพย์สินสุทธิ"
         printData = Row_id & "|" & mArray(i, COL.CONST_RENT_GROUP_NAME) & "|" & mArray(i, COL.CONST_RENT_GROUP_CODE) & "|" & _
                     Format_Number(mArray(i, COL.CONST_EQ_COUNT), 0) & "|" & FormatAccChkMinus(assetFoward) & "|" & _
                     FormatAccChkMinus(assetInc) & "|" & FormatAccChkMinus(assetDec) & "|" & _
                     FormatAccChkMinus(sumAsset) & "|" & FormatAccChkMinus(deprecFoward) & "|" & _
                     FormatAccChkMinus(deprecValue) & "|" & FormatAccChkMinus(sumDeprec) & "|" & FormatAccChkMinus(summary) & NEW_LINE
                     
         exportData = mOrgCondition & "|" & printData
                              
         .ForceExportData = False
         .ForcePrintData = True

         Call .AddTable(DETAIL_FORMAT, "", printData, mCol(), , , , , , True)
         If i <> mArray.ItemCount Then
            If mOrgCode = mArray(i + 1, COL.CONST_ORG_CODE) Then
               mPrintTotal = Not CheckNewPage(mvsp, DETAIL_FORMAT, printData, -1 * (.MarginTop))
            End If
         Else
            mPrintTotal = Not CheckNewPage(mvsp, DETAIL_FORMAT, printData, -1 * (.MarginTop))
         End If

         .ForceExportData = True
         .ForcePrintData = False
                              
         Call .AddTable(EXPORT_DETAIL_FORMAT, "", exportData, mCol())
         
         If haveAsset2 Then
            printData = "|||||||||" & FormatAccChkMinus(deprecValue2) & "||" & NEW_LINE
            exportData = mOrgCondition & "|" & printData
            
            .ForceExportData = False
            .ForcePrintData = True

            Call .AddTable(DETAIL_FORMAT, "", printData, mCol(), , , , , , True)
            If i <> mArray.ItemCount Then
               If mOrgCode = mArray(i + 1, COL.CONST_ORG_CODE) Then
                  mPrintTotal = Not CheckNewPage(mvsp, DETAIL_FORMAT, printData, -1 * (.MarginTop))
               End If
            End If

            .ForceExportData = True
            .ForcePrintData = False
                                 
            Call .AddTable(EXPORT_DETAIL_FORMAT, "", exportData, mCol())
         End If
         
         Call DrawLineHorizonSpecial(mvsp, mCol, DETAIL_FORMAT, 1, 12)
         
         .ForcePrintData = True
      Next i
         
      If mArray.ItemCount > 0 Then
         flaglastrec = True
         flagOrg = True
         
         mOrgLastCondition = mOrgCondition
      End If
         
      .EndDoc
   
   End With

   Call PrintOverlayPageNo(mvsp, , mOverlayY)
   
   Operate = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function

Private Function FormatAccChkMinus(value As Double) As String
On Error GoTo ErrHandle
   
   If value < 0 Then
      FormatAccChkMinus = "(" & Format_Number(value * -1) & ")"
   Else
      FormatAccChkMinus = Format_Number(value)
   End If
      
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FormatAccChkMinus")
   Err.Raise gErrhandler.LastErrNo, "FormatAccChkMinus", gErrhandler.LastErrMsg
End Function

Private Sub PrintTotal(Optional ByVal isPrintTotal As Boolean = False)
On Error GoTo ErrHandle
   
   Dim printData As String
   Dim exportData As String
   
   Dim tmpData As String
   
   TOTAL_FORMAT = ">!24|>!6|>!9|>!8|>!8|>!9|>!9|>!9|>!9|>!9" & NEW_LINE
   EXPORT_TOTAL_FORMAT = ">!17|>7|>7|>7|>!6|>!7|>!7|>!7|>!7|>!7|>!7|>!7|>!7" & NEW_LINE
      
   With mvsp
      Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY)
                        
      printData = "รวม|"
      exportData = "รวม " & mOrgLastCondition & "||||"
      
      tmpData = Format_Number(totalEQCount, 0) & "|" & _
                FormatAccChkMinus(totalAssetForward) & "|" & _
                FormatAccChkMinus(totalAssetInc) & "|" & _
                FormatAccChkMinus(totalAssetDec) & "|" & _
                FormatAccChkMinus(totalSumAsset) & "|" & _
                FormatAccChkMinus(totalDeprecFoward) & "|" & _
                FormatAccChkMinus(totalDeprecValue - totalDeprecValue2) & "|" & _
                FormatAccChkMinus(totalSumDeprec) & "|" & _
                FormatAccChkMinus(totalSummary) & NEW_LINE
                  
      printData = printData & tmpData
      exportData = exportData & tmpData
      
      .ForceExportData = False
      .ForcePrintData = True

      If isPrintTotal Then
         Call .AddTable(TOTAL_FORMAT, "", printData, mCol(), , , , , , True)
         mPrintTotal = Not CheckNewPage(mvsp, TOTAL_FORMAT, printData, -1 * (.MarginTop))
      End If

      .ForceExportData = True
      .ForcePrintData = False
                  
      Call .AddTable(EXPORT_TOTAL_FORMAT, "", exportData, mCol())
      
      .ForcePrintData = True

      Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY)
         
      If flaglastrec Then
         printData = "รวมทั้งสิ้น|"
         exportData = printData & "|||"
              
         tmpData = Format_Number(lastEQCount, 0) & "|" & _
                   FormatAccChkMinus(lastAssetForward) & "|" & _
                   FormatAccChkMinus(lastAssetInc) & "|" & _
                   FormatAccChkMinus(lastAssetDec) & "|" & _
                   FormatAccChkMinus(lastSumAsset) & "|" & _
                   FormatAccChkMinus(lastDeprecFoward) & "|" & _
                   FormatAccChkMinus(lastDeprecValue - lastDeprecValue2) & "|" & _
                   FormatAccChkMinus(lastSumDeprec) & "|" & _
                   FormatAccChkMinus(lastSummary) & NEW_LINE
         
         printData = printData & tmpData
         exportData = exportData & tmpData
         
         .ForceExportData = False
         .ForcePrintData = True

         Call .AddTable(TOTAL_FORMAT, "", printData, mCol(), , , , , , True)

         .ForceExportData = True
         .ForcePrintData = False
                     
         Call .AddTable(EXPORT_TOTAL_FORMAT, "", exportData, mCol())
         
         .ForcePrintData = True
         
         Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY)
      
      End If
      mLastYofPage = .currentY
      
   End With
     
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintTotal")
   Err.Raise gErrhandler.LastErrNo, "PrintTotal", gErrhandler.LastErrMsg
End Sub
