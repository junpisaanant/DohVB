VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR103_2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport
Private Const MODULE_NAME = "clsRptEMSR103_2"
Private Const SCREEN_ID = "EMSR103_2"
Private Const TITLE_NAME = "สรุปค่าเสื่อมราคาเครื่องจักร ประจำปีงบประมาณ "
Private Const TITLE_NAME2 = "เครื่องจักรกลประเภท"
Private Const C_ORIENTATION = orLandscape

Private Const C_HEAD_FILE_FORMAT As String = "<24|^53|>23;"
Private Const C_HEAD_FILE_FORMAT1 As String = "<77|>23;"
Private Const COLUMN_FORMAT  As String = "^!4|^!16|^!5|^!5|^!9|^!8|^!8|^!9|^!9|^!9|^!9|^!9;"
'Private Const DETAIL_FORMAT  As String = "^!4|<!20|^!6|>!6|>!9|>!9|>!9|>!10|>!8|>!10|>!9;"
'Private Const DETAIL_FORMAT  As String = "^!4|^!19|^!6|>!6|>!9|>!7|>!7|>!7|>!9|>!8|>!9|>!9;"
Private Const DETAIL_FORMAT  As String = "^!4|^!16|^!5|>!5|>!9|>!8|>!8|>!9|>!9|>!9|>!9|>!9;"
Private Const SUMTOTAL_FORMAT As String = ">!30|>!6|>!9|>!9|>!9|>!10|>!8|>!10|>!9;"

'Private Const CONST_COL_COUNT = 10
'Private Const CONST_RENT_GROUP_CODE = 0
'Private Const CONST_RENT_GROUP_NAME = 1
'Private Const CONST_EQ_COUNT = 2
'Private Const CONST_ASSET_FORWARD = 3
'Private Const CONST_ASSET_OF_MONTH  = 4
'Private Const CONST_SUM_ASSET = 5
'Private Const CONST_DEPREC_FORWARD = 6
'Private Const CONST_DEPREC_VALUE = 7
'Private Const CONST_DEPREC_ACCR = 8
'Private Const CONST_SUM_ALL = 9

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
   CONST_ASSET_INC
   CONST_ASSET_DEC
   CONST_COL_COUNT
End Enum

Private Const CONST_COL_COUNT2 = 5
Private Const CONST_RENT_GROUP_CODE2 = 0
Private Const CONST_ASSET2 = 1
Private Const CONST_DEPREC_VALUE2 = 2
Private Const CONST_ASSET_INC2 = 3
Private Const CONST_ASSET_DEC2 = 4

Dim Rowcount As Long
Dim Rowcount2 As Long

Private mArray As CgrdArray
Private mArray2 As CgrdArray
Private mExcel As Object
Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mSumTotal() As Double
Private OldDoh_no As String
Private mYear As String
Private yy As Long
Dim Row_id As Long
Dim FlagLastrow As Boolean
Dim mStartYHeader As Double
Dim mLastYofPage As Double

Private assetFoward As Double
Private assetOfMonth  As Double
Private sumAsset As Double
Private totalAssetForward As Double
Private totalAssetOfmonth As Double
Private totalSumAsset As Double
Private totalAssetInc As Double
Private totalAssetDec As Double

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
Private totalAssetInc2 As Double
Private totalAssetDec2 As Double

Private summary As Double
Private totalSummary As Double
Private totalEQCount As Double

Private mFromDate As String
Private mToDate As String
Private mHeaderTableCondition As String
Dim flaglastrec As Boolean
Private budgetEquipTypeName As String

Private mOverlayY As Double

Private Sub Class_Initialize()
   On Error GoTo ErrHandle
   mblnPrintHeader = True
   mblnNewPage = True
    
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
   On Error GoTo ErrHandle
   Call ClearParam
   Set mArray = Nothing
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

Private Function clsReport_ExcelPrint(Errcode As Long) As Boolean
   On Error GoTo ErrHandle
   If mExcel Is Nothing Then Exit Function
   clsReport_ExcelPrint = ExcelPrint(Errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ExcelPrint")
   Err.Raise gErrhandler.LastErrNo, "clsReport_ExcelPrint", gErrhandler.LastErrMsg
End Function

Public Function ExcelPrint(Errcode As Long) As Boolean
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
   Set mVSP = RHS
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_VSPrinter")
   Err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_VSPrinter", gErrhandler.LastErrMsg
End Property

Private Function clsReport_Previews(Errcode As Long) As Boolean
   On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Previews = Previews(Errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(Errcode As Long) As Boolean
   On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Prints = Prints(Errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function

Public Function Previews(Errcode As Long) As Boolean
   On Error GoTo ErrHandle

   Set mArray = New CgrdArray
   Set mArray2 = New CgrdArray
   If Not GetData(Errcode) Then
      Previews = False
      GoTo BEFORE_EXIT
   End If
   If Not Operate(True, Errcode) Then
   
   End If
   Previews = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   Err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Public Function Prints(Errcode As Long) As Boolean
   On Error GoTo ErrHandle
   Prints = Operate(False, Errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   Err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg
End Function

Private Sub mVSP_EndPage()
   On Error GoTo ErrHandle
   Dim pCol() As Long
   
   If mVSP.SaveFile Then
      If Not mVSP.CancelPrintFile Then mVSP.CancelPrintFile = True
   End If
   
   If flaglastrec = True Then mVSP.CancelPrintFile = False
   
   Call PrintFooter
   
   If mVSP.SaveFile Then
      If mVSP.CancelPrintFile Then mVSP.CancelPrintFile = False
   End If
   Call DrawLineVerticalSpecial(mVSP, pCol, COLUMN_FORMAT, 1, mVSP.currentY, mStartYHeader)

   '   If mLastYofPage > 0 Then
   '      Call mVSP.DrawLine(mVSP.MarginLeft, mStartYHeader, mVSP.MarginLeft, mLastYofPage)
   '   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_NewPage()
   On Error GoTo ErrHandle
   Dim TextAlign As TextAlignSettings
   Dim blnFBold As Boolean
   Dim blnFItalic As Boolean
   Dim blnFUnderLine As Boolean
   Dim intFSize As Integer
   Dim tblBorder As TableBorderSettings
   Dim strtype As String
   Dim strReportCode As String
   Dim strReportName As String
   Dim strDate As String
   Dim pCol() As Long
   Dim strSortItem As String
   Dim mOrgtask As String
   Dim sCondition As String
   
   sCondition = "เงื่อนไข: ประเภทเงินเครื่องจักรกล " & budgetEquipTypeName
   
   If mParam("MONTH") <> "" Then
      sCondition = sCondition & ", เดือน " & LongMonthTH(val(mParam("MONTH")))
   End If
   
   With mVSP
      
      'TextAlign = mVSP.TextAlign
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder

      If Not mblnNewPage Then Exit Sub
      
      If .CurrentPage > 1 Then  ' Check ให้ print ลง file เฉพาะหน้าแรก
         If .SaveFile Then
            If Not .CancelPrintFile Then .CancelPrintFile = True
         End If
      End If
      
      If mParam("RENT_COND_CODE") = g_REND_TYPE Then
         strtype = frmEMSS126.optIn.Caption
      ElseIf mParam("RENT_COND_CODE") = g_SUPPORT_TYPE Then
         strtype = frmEMSS126.optOut.Caption
      End If
      '      strSortItem = frmEMSS126.cboSort.List(frmEMSS126.cboSort.ListIndex)
      
      ' ======= Default Report Head  ================
      
      mOverlayY = .currentY
      
      .TableBorder = tbNone
      
      .FontName = G_FONTNAMETOP
      strDate = GetServerUserDate(True)
      mOrgtask = ""
      If mParam("ORG_TASK_NAME") <> "" Then
         mOrgtask = "   ประเภทงาน : " & mParam("ORG_TASK_NAME")
      End If
      
      .StartTable
      '      Call .AddTable(C_HEAD_FILE_FORMAT, "", gCurrBudgetEquipDesc & "|" & TITLE_NAME & mYear & "|" & ";", pCol, , , , , , True)
      Call .AddTable(C_HEAD_FILE_FORMAT, "", "|" & TITLE_NAME & mYear & "|" & ";", pCol, , , , , , True)
      Call .TableCell(16, tcFontSize, 1, 1, 1, 2)
      Call .TableCell(True, tcFontBold, 1, 2)
      Call .TableCell(14, tcFontSize, 1, 3)
      .EndTable
      
      .StartTable
      Call .AddTable(C_HEAD_FILE_FORMAT, "", "|" & TITLE_NAME2 & " : " & strtype & mOrgtask & "|" & "วันที่พิมพ์ : " & strDate & ";", pCol, , , , , False, True)
      Call .TableCell(16, tcFontSize, 1, 2)
      Call .TableCell(True, tcFontBold, 1, 2)
      Call .TableCell(12, tcFontSize, 1, 3)
      .EndTable
      
      '      ========= NEW
      .StartTable
      Call .AddTable("<53|^24|>23;", "", sCondition & "||" & ";", pCol, , , , , , True)
      Call .TableCell(12, tcFontSize, 1, 2)
      Call .TableCell(True, tcFontBold, 1, 2)
      Call .TableCell(12, tcFontSize, 1, 3)
      .EndTable
      
      mOrgtask = ""
      Call PrintHeader
      
      .TableBorder = tblBorder
      .FontSize = intFSize
      .FontBold = blnFBold

      If .CurrentPage > 1 Then  ' Check ให้ print ลง file เฉพาะหน้าแรก
         If .SaveFile Then
            If .CancelPrintFile Then .CancelPrintFile = False
         End If
      End If
   
   End With

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeader()
   On Error GoTo ErrHandle

   Dim pCol() As Long
   Dim tbdTemp As TableBorderSettings
   Dim sTableHead As String
   'Dim sTemp As String

   '   sTemp = "^!4|^!20|^!6|^!7|^!9|^!9|^!9|^!10|^!8|^!10|^!9;"
   '   sTemp = "^!4|^!19|^!6|^!6|^!9|^!7|^!7|^!7|^!9|^!8|^!9|^!9;"
   '   sTemp = "^!4|^!16|^!5|^!5|^!9|^!8|^!8|^!9|^!9|^!9|^!9|^!9;"

   If Not mblnPrintHeader Then Exit Sub

   mVSP.FontName = G_FONTNAMEHEADER
   mVSP.FontSize = 12
   mVSP.FontBold = G_FONTBOLDHEADER
   tbdTemp = mVSP.TableBorder
   
   mVSP.TableBorder = tbTop
   mStartYHeader = mVSP.currentY + 20
   '
   '   sTableHead = "ลำดับ|รายละเอียดเครื่องจักร|รหัส|จำนวน|ทรัพย์สินยกมา|ทรัพย์สินเพิ่ม|ทรัพย์สินลด|รวมทรัพย์สิน|ค่าเสื่อมราคายกมา|ค่าเสื่อมราคา|ค่าเสื่อมราคาสะสม|ทรัพย์สินสุทธิ;"
   '   Call mVSP.AddTable(sTemp, "", sTableHead, pCol(), , , , , False)
   '
   '   sTableHead = "ที่||กลุ่ม|คัน /| " & Internal2THShortDate(mFromDate) & "|ระหว่างปี|ระหว่างปี| " & Internal2THShortDate(mToDate) & "|" & Internal2THShortDate(mFromDate) & "|ปี " & mYear & "|ณ 30 ก.ย." & yy & "|ณ " & Internal2THShortDate(mToDate) & ";"
   '   mVSP.TableBorder = tbBottom
   '   Call mVSP.AddTable(sTemp, "", sTableHead, pCol(), , , , , False)
   ''   Call DrawLineVerticalSpecial(mVSP, pCol, COLUMN_FORMAT, 1, mVSP.currentY, mStartYHeader)
   '
   '
   '   mVSP.TableBorder = tbColumns
   '   sTableHead = "||ค่าเช่า|เครื่อง||||||||;"
   '   Call mVSP.AddTable(sTemp, "", sTableHead, pCol(), , , , , False)
   '   Call DrawLineVerticalSpecial(mVSP, pCol, COLUMN_FORMAT, 1, mVSP.currentY, mStartYHeader)
   
   '   mVSP.TableBorder = tbColumns
   Call DrawLineHorizonSpecial(mVSP, pCol, COLUMN_FORMAT, 1, 12)
   sTableHead = "ลำดับ|รายละเอียดเครื่องจักร|รหัส|จำนวน|ทรัพย์สินยกมา|ทรัพย์สินเพิ่ม|ทรัพย์สินลด|รวมทรัพย์สิน|ค่าเสื่อมราคายกมา|ค่าเสื่อมราคา|ค่าเสื่อมราคาสะสม|ทรัพย์สินสุทธิ;"
   Call mVSP.AddTable(COLUMN_FORMAT, "", sTableHead, pCol(), , , , , False)
   
   mVSP.TableBorder = tbColumns
   sTableHead = "ที่||กลุ่ม|คัน /| " & Internal2THShortDate(mFromDate) & "|ระหว่างปี|ระหว่างปี| " & Internal2THShortDate(mToDate) & "|" & Internal2THShortDate(mFromDate) & "|ปี " & mYear & "|ณ 30 ก.ย." & yy & "|ณ " & Internal2THShortDate(mToDate) & ";"
   Call mVSP.AddTable(COLUMN_FORMAT, "", sTableHead, pCol(), , , , , False)
   
   mVSP.TableBorder = tbColumns
   sTableHead = "||ค่าเช่า|เครื่อง||||||||;"
   Call mVSP.AddTable(COLUMN_FORMAT, "", sTableHead, pCol(), , , , , False)
   Call DrawLineHorizonSpecial(mVSP, pCol, COLUMN_FORMAT, 1, 12)
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub

Private Function GetData(Errcode As Long) As Boolean
   On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim sData As String
   Dim lngRowCount As Long, lngColCount As Long
   Dim lngRowCount2 As Long, lngColCount2 As Long
   Dim pData() As String, pDataReturn() As String
   Dim pData2() As String, pDataReturn2() As String
   Dim i As Long
   Dim strprint As String
   Dim pCol() As Long
   Dim cls As clsPipeData
   Dim cls2 As clsPipeData

   GetData = False
   
   pSASD = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If mParam("MONTH") <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "MONTH", mParam("MONTH")) Then GoTo BEFORE_EXIT
      mHeaderTableCondition = "เดือน"
   Else
      mHeaderTableCondition = "ปี"
   End If
   
   If mParam("BUDGET_EQUIP_TYPE") = "F" Then
      budgetEquipTypeName = "งานเงินทุนหมุนเวียน"
   ElseIf mParam("BUDGET_EQUIP_TYPE") = "B" Then
      budgetEquipTypeName = "นอกเงินทุนหมุนเวียน"
   Else
      budgetEquipTypeName = "ทั้งหมด"
   End If
         
   If Not SASDAddVar(gSaSc, pSASD, "ORG_TASK_CODE", mParam("ORG_TASK_CODE")) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", mParam("BUDGET_EQUIP_TYPE")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_COND_CODE", mParam("RENT_COND_CODE")) Then GoTo BEFORE_EXIT
   If mParam("BUDGET_YEAR") <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, "E1_RepEMSR103_2", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, Errcode) Then
      If Errcode <> RET_DATA_NOT_FOUND Then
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
      Call cls.SetValue(COL.CONST_ASSET_INC, "ASSET_INC")
      Call cls.SetValue(COL.CONST_ASSET_DEC, "ASSET_DEC")
   End If
   
   If lngRowCount2 > 0 Then
      If Not cls2.init(gSaSc, ColumnPipe, lngRowCount2, CONST_COL_COUNT2, rcode) Then GoTo BEFORE_EXIT
      Call cls2.SetValue(CONST_RENT_GROUP_CODE2, "RENT_GROUP_CODE2")
      Call cls2.SetValue(CONST_ASSET2, "ASSET_OF_MONTH2")
      Call cls2.SetValue(CONST_DEPREC_VALUE2, "DEPREC_VALUE2")
      Call cls.SetValue(CONST_ASSET_INC2, "ASSET_INC2")
      Call cls.SetValue(CONST_ASSET_DEC2, "ASSET_DEC2")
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
      pData(COL.CONST_ASSET_INC) = cls.GetValue(COL.CONST_ASSET_INC)
      pData(COL.CONST_ASSET_DEC) = cls.GetValue(COL.CONST_ASSET_DEC)
      mArray.Add pData
   Next i
   
   ReDim pData(0 To CONST_COL_COUNT2 - 1) As String
   mArray2.Clear
   For i = 1 To lngRowCount2
      pData(CONST_RENT_GROUP_CODE2) = cls2.GetValue(CONST_RENT_GROUP_CODE2)
      pData(CONST_ASSET2) = cls2.GetValue(CONST_ASSET2)
      pData(CONST_DEPREC_VALUE2) = cls2.GetValue(CONST_DEPREC_VALUE2)
      pData(CONST_ASSET_INC2) = cls2.GetValue(CONST_ASSET_INC2)
      pData(CONST_ASSET_DEC2) = cls2.GetValue(CONST_ASSET_DEC2)
      mArray2.Add pData
   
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

Private Function Operate(blnPreview As Boolean, Errcode As Long) As Boolean
   On Error GoTo ErrHandle
   Dim i As Long, j As Long
   Dim strprint As String
   Dim pCol() As Long
   Dim haveAsset2 As Boolean
   Dim sDetail As String
   Dim assetInc  As Double
   Dim assetDec  As Double
   Dim assetInc2  As Double
   Dim assetDec2  As Double

   '   sDetail = "^!4|<!20|^!6|>!7|>!9|>!9|>!9|>!10|>!8|>!10|>!9;"
   '   sDetail = "^!4|<!19|^!6|>!6|>!9|>!7|>!7|>!7|>!9|>!8|>!9|>!9;"
   sDetail = "^!4|<!16|^!5|>!5|>!9|>!8|>!8|>!9|>!9|>!9|>!9|>!9;"
   
   With mVSP
      .Orientation = C_ORIENTATION
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      
      mYear = mParam("BUDGET_YEAR")
      yy = Right$(mYear, 2)
      .StartDoc
      
      .FontName = G_FONTNAMEDETAIL
      .FontSize = 12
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
      totalAssetInc2 = 0
      totalAssetDec2 = 0
      
      For i = 1 To mArray.ItemCount
         Row_id = Row_id + 1
         haveAsset2 = False
         
         assetFoward = val(mArray(i, COL.CONST_ASSET_FORWARD)) - val(mArray(i, COL.CONST_ASSET_OF_MONTH))
         assetOfMonth = val(mArray(i, COL.CONST_ASSET_OF_MONTH))
         assetInc = val(mArray(i, COL.CONST_ASSET_INC))
         assetDec = val(mArray(i, COL.CONST_ASSET_DEC))
         
         deprecValue = val(mArray(i, COL.CONST_DEPREC_VALUE))
         deprecFoward = val(mArray(i, COL.CONST_DEPREC_FORWARD))
         
         assetOfMonth2 = 0
         deprecValue2 = 0
         
         For j = 1 To mArray2.ItemCount
            If mArray(i, COL.CONST_RENT_GROUP_CODE) = mArray2(j, CONST_RENT_GROUP_CODE2) Then
               assetOfMonth2 = val(mArray2(j, CONST_ASSET2))
               deprecValue2 = val(mArray2(j, CONST_DEPREC_VALUE2))
               assetInc2 = val(mArray2(j, CONST_ASSET_INC2))
               assetDec2 = val(mArray2(j, CONST_ASSET_DEC2))
               haveAsset2 = True
               Exit For
            End If
         Next j
         
         sumAsset = assetFoward + assetOfMonth + assetOfMonth2
         sumDeprec = deprecFoward + deprecValue2 + deprecValue
         summary = sumAsset - sumDeprec
         totalEQCount = totalEQCount + val(mArray(i, COL.CONST_EQ_COUNT))
         assetInc = assetInc + assetInc2
         assetDec = assetDec + assetDec2
         
         '& Format_Number() & "|"
         
         '         "ลำดับที่|รายละเอียดเครื่องจักรกล|รหัสกลุ่มค่าเช่า|จำนวน คัน / เครื่อง|ทรัพย์สินยกมา|ทรัพย์สินเพิ่ม|ทรัพย์สินลด|รวมสินทรัพย์|ค่าเสื่อมราคายกมา|ค่าเลื่อมราคา ปี|ค่าเสื่อมสะสม|ทรัพย์สินสุทธิ;"
         strprint = Row_id & "|" & mArray(i, COL.CONST_RENT_GROUP_NAME) & "|" & mArray(i, COL.CONST_RENT_GROUP_CODE) & "|" & _
            Format_Number(totalEQCount, 0) & "|"
                     
         If CStr(assetFoward) = "0" Then
            strprint = strprint & "|"
         Else
            strprint = strprint & Format_Money(CStr(assetFoward)) & "|"
         End If
         If CStr(assetInc) = "0" Then
            strprint = strprint & "|"
         Else
            strprint = strprint & Format_Money(CStr(assetInc)) & "|"
         End If
         If CStr(assetDec) = "0" Then
            strprint = strprint & "|"
         Else
            strprint = strprint & Format_Money(CStr(assetDec)) & "|"
         End If
         If CStr(sumAsset) = "0" Then
            strprint = strprint & "|"
         Else
            strprint = strprint & Format_Money(CStr(sumAsset)) & "|"
         End If
         If CStr(deprecFoward) = "0" Then
            strprint = strprint & "|"
         Else
            strprint = strprint & Format_Money(CStr(deprecFoward)) & "|"
         End If
         If CStr(deprecValue) = "0" Then
            strprint = strprint & "|"
         Else
            strprint = strprint & Format_Money(CStr(deprecValue)) & "|"
         End If
         If CStr(sumDeprec) = "0" Then
            strprint = strprint & "|"
         Else
            strprint = strprint & Format_Money(CStr(sumDeprec)) & "|"
         End If
         If CStr(summary) = "0" Then
            strprint = strprint & ";"
         Else
            strprint = strprint & Format_Money(CStr(summary)) & ";"
         End If

         Call .AddTable(sDetail, "", strprint, pCol(), , , , , , True)
         
         If haveAsset2 Then
            If CStr(deprecValue2) = "0" Then
               strprint = "|||||||||||;"
            Else
               strprint = "||||||||" & Format_Money(CStr(deprecValue2)) & "|||;"
            End If
         
            Call .AddTable(sDetail, "", strprint, pCol(), , , , , , True)
         End If
         
         totalAssetOfmonth = assetOfMonth + totalAssetOfmonth
         totalAssetInc = assetInc + totalAssetInc
         totalAssetDec = assetDec + totalAssetDec
         totalAssetOfMonth2 = assetOfMonth2 + totalAssetOfMonth2
         totalSumAsset = sumAsset + totalSumAsset
         totalDeprecFoward = deprecFoward + totalDeprecFoward
         totalDeprecValue = deprecValue + totalDeprecValue
         totalDeprecValue2 = deprecValue2 + totalDeprecValue2
         totalSumDeprec = sumDeprec + totalSumDeprec
         totalSummary = summary + totalSummary
         totalAssetForward = assetFoward + totalAssetForward
         Call DrawLineHorizonSpecial(mVSP, pCol, DETAIL_FORMAT, 1, 12)
      Next i
      If mArray.ItemCount > 0 Then
         FlagLastrow = True
         Call Print_Sum_Total
      End If
      .EndDoc
   
   End With
   
   Call modUtil.PrintOverlayPageNo(mVSP, , mOverlayY)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function

Private Sub PrintFooter()
   On Error GoTo ErrHandle
   Dim yy As String
   Dim XX As String
   Dim pCol() As Long
   Dim strprint  As String
   Dim strfontsize As String

   strfontsize = mVSP.FontSize
   mVSP.FontName = G_FONTNAMEBOTTOM
   mVSP.FontSize = G_FONTSIZEBOTTOM
   mVSP.FontBold = G_FONTBOLDBOTTOM
   yy = mVSP.currentY
   XX = mVSP.currentX
   mVSP.currentX = mVSP.MarginLeft
   mVSP.currentY = mVSP.PageHeight - mVSP.MarginBottom + 50
   mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   mVSP.TextAlign = taLeftMiddle
   mVSP.Text = "รหัสรายงาน : " & SCREEN_ID
   mVSP.TextAlign = taCenterMiddle
   mVSP.Text = "กรมทางหลวง"
   mVSP.TextAlign = taRightMiddle
   mVSP.Text = "ผู้พิมพ์ : " & gUser.UserName & " (" & gUser.Org_Code & "-" & gUser.Org_SubCode & ")"
   mVSP.currentX = XX
   mVSP.currentY = yy
   mVSP.FontSize = strfontsize

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "printfooter")
   Err.Raise gErrhandler.LastErrNo, "printfooter", gErrhandler.LastErrMsg
End Sub

Private Sub Print_Sum_Total()
   On Error GoTo ErrHandle
   Dim strprintSum As String
   Dim pCol() As Long
   Dim sSum As String

   sSum = ">!25|>!5|>!9|>!8|>!8|>!9|>!9|>!9|>!9|>!9;"
   '   sSum = ">!29|>!6|>!9|>!7|>!7|>!7|>!9|>!8|>!9|>!9;"
      
   mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY

   strprintSum = "รวม" & "|" & totalEQCount & "|"
                    
   If CStr(totalAssetForward) = "0" Then
      strprintSum = strprintSum & "|"
   Else
      strprintSum = strprintSum & Format_Money(CStr(totalAssetForward)) & "|"
   End If
   If CStr(totalAssetInc) = "0" Then
      strprintSum = strprintSum & "|"
   Else
      strprintSum = strprintSum & Format_Money(CStr(totalAssetInc)) & "|"
   End If
   If CStr(totalAssetDec) = "0" Then
      strprintSum = strprintSum & "|"
   Else
      strprintSum = strprintSum & Format_Money(CStr(totalAssetDec)) & "|"
   End If
   If CStr(totalSumAsset) = "0" Then
      strprintSum = strprintSum & "|"
   Else
      strprintSum = strprintSum & Format_Money(CStr(totalSumAsset)) & "|"
   End If
   If CStr(totalDeprecFoward) = "0" Then
      strprintSum = strprintSum & "|"
   Else
      strprintSum = strprintSum & Format_Money(CStr(totalDeprecFoward)) & "|"
   End If
   If CStr(totalDeprecValue - totalDeprecValue2) = "0" Then
      strprintSum = strprintSum & "|"
   Else
      strprintSum = strprintSum & Format_Money(CStr(totalDeprecValue - totalDeprecValue2)) & "|"
   End If
   If CStr(totalSumDeprec) = "0" Then
      strprintSum = strprintSum & "|"
   Else
      strprintSum = strprintSum & Format_Money(CStr(totalSumDeprec)) & "|"
   End If
   If CStr(totalSummary) = "0" Then
      strprintSum = strprintSum & ";"
   Else
      strprintSum = strprintSum & Format_Money(CStr(totalSummary)) & ";"
   End If
                    
   Call mVSP.AddTable(sSum, "", strprintSum, pCol(), , , , , , True)

   mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
     
   mLastYofPage = mVSP.currentY
     
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Print_Sum_Total")
   Err.Raise gErrhandler.LastErrNo, "Print_Sum_Total", gErrhandler.LastErrMsg
End Sub

