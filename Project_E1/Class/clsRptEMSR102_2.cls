VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSR102_2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport
Private Const MODULE_NAME = "clsRptEMSR102"
Private Const SCREEN_ID = "EMSR102"
Private Const TITLE_NAME = "ค่าเสื่อมราคาเครื่องจักรกล ประจำปีงบประมาณ "
Private Const TITLE_NAME2 = "เครื่องจักรกลประเภท"
Private Const C_ORIENTATION = orLandscape

Private Const C_HEAD_FILE_FORMAT As String = "<25|^50|>25;"
'                                          1   2   3   4   5   6   7   8  9   10  11  12  13   14
Private Const COLUMN_FORMAT  As String = "^!3|^0|^!8|^!4|^!6|^!4|^!9|^!8|^!9|^!8|^!8|^!8|^!9|^!6|^!10;"
Private Const DETAIL_FORMAT  As String = "^!3|^0|^!8|!^4|!^6|!^4|!>9|!>8|!>9|!>8|!>8|!>8|!>9|!^6|<!10;"
'                                          1-5   6   7   8   9  10   11  12  13  14
Private Const SUMTOTAL_FORMAT As String = "!<25|!>9|!>8|!>9|!>8|!>8|!>8|!>9|!^6|!^10;"


Private Const CONST_COL_COUNT = 14
Private Const CONST_DOH_ID = 0
Private Const CONST_DOH_NO = 1
Private Const CONST_EQ_YY = 2
Private Const CONST_ORG_ID = 3
Private Const CONST_Org_FullCode = 4
Private Const CONST_ECO_LIFE_DOH = 5
Private Const CONST_ASSET_FORWARD = 6
Private Const CONST_ASSET_OF_MONTH = 7
Private Const CONST_DEPREC_FORWARD = 8
Private Const CONST_DEPREC_VALUE = 9
Private Const CONST_DATE_TYPE = 10
Private Const CONST_REF_DATE = 11
Private Const CONST_RENT_GROUP_NAME = 12
Private Const CONST_RENT_GROUP_CODE = 13


Private Const CONST_COL_COUNT2 = 4
Private Const CONST_DOH_ID2 = 0
Private Const CONST_DOH_NO2 = 1
Private Const CONST_ASSET_OF_MONTH2 = 2
Private Const CONST_DEPREC_VALUE2 = 3

Private Const CONST_COL_COUNT3 = 9
Private Const CONST_DOH_ID3 = 0
Private Const CONST_DOH_NO3 = 1
Private Const CONST_OVERHAUL_ID3 = 2
Private Const CONST_EQ_YY3 = 3
Private Const CONST_ASSET_FORWARD3 = 4
Private Const CONST_ASSET_OF_MONTH3 = 5
Private Const CONST_DEPREC_FORWARD3 = 6
Private Const CONST_DEPREC_VALUE3 = 7
Private Const CONST_ECO_LIFE_DOH3 = 8


Private Const CONST_COL_COUNT4 = 4
Private Const CONST_DOH_ID4 = 0
Private Const CONST_DOH_NO4 = 1
Private Const CONST_ASSET_OF_MONTH4 = 2
Private Const CONST_DEPREC_VALUE4 = 3


Private assetFoward As Double
Private assetOfMonth As Double
Private sumAsset As Double
Private deprecFoward As Double
Private deprecValue As Double
Private sumDeprec As Double
Private deprecValue2 As Double
Private assetOfMonth2 As Double
Private assetFoward3 As Double
Private assetOfMonth3 As Double
Private sumAsset3 As Double
Private deprecFoward3 As Double
Private deprecValue3 As Double
Private sumDeprec3 As Double
Private deprecValue4 As Double
Private assetOfMonth4 As Double

Private summary As Double

Private sumAssetFoward As Double
Private sumAssetOfMonth As Double
Private sumSumAsset As Double
Private sumDeprecFoward As Double
Private sumDeprecValue As Double
Private sumDeprecValue2 As Double
Private sumSumDeprec As Double
Private sumAssetOfMonth2 As Double
Private sumAssetFoward3 As Double
Private sumSumAsset3 As Double
Private sumAssetOfMonth3 As Double
Private sumDeprecFoward3 As Double
Private sumDeprecValue3 As Double
Private sumDeprecValue4 As Double
Private sumAssetOfMonth4 As Double
Private sumSumDeprec3 As Double
Private sumSummary As Double
Private countDoh As Long


Private totalSummary As Double
Private totalAssetFoward As Double
Private totalAssetOfmonth As Double
Private totalSumAsset As Double
Private totalDeprecFoward As Double
Private totalDeprecValue As Double
Private totalDeprecValue2 As Double
Private totalSumDeprec As Double
Private totalAssetOfMonth2 As Double
Private totalAssetFoward3 As Double
Private totalAssetOfMonth3 As Double
Private totalSumAsset3 As Double
Private totalDeprecFoward3 As Double
Private totalDeprecValue3 As Double
Private totalDeprecValue4 As Double
Private totalSumDeprec3 As Double
Private totalAssetOfMonth4 As Double


Private mArray As CgrdArray
Private mArray2 As CgrdArray
Private mArray3 As CgrdArray
Private mArray4 As CgrdArray
Private mExcel As Object
Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mSumTotal() As Double
Private mYear As String
Private mMonth As String

Private yy As Long
Dim Row_id As Long
Dim FlagLastrow As Boolean
Dim mStartYHeader As Double
Dim mLastYofPage As Double
Dim flaglastrec As Boolean
Private mFromDate As String
Private mToDate As String
Private mRentCondition As String
Private mOldRentCode As String
Private mRentCode As String
Private mHeaderTableCondition As String
Private mFlagChangeGroup  As Boolean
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

Private Function clsReport_ExcelPrint(ErrCode As Long) As Boolean
On Error GoTo ErrHandle
   If mExcel Is Nothing Then Exit Function
   clsReport_ExcelPrint = ExcelPrint(ErrCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ExcelPrint")
   Err.Raise gErrhandler.LastErrNo, "clsReport_ExcelPrint", gErrhandler.LastErrMsg
End Function

Public Function ExcelPrint(ErrCode As Long) As Boolean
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

Private Function clsReport_Previews(ErrCode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Previews = Previews(ErrCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(ErrCode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Prints = Prints(ErrCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function
Public Function Previews(ErrCode As Long) As Boolean
On Error GoTo ErrHandle

   Set mArray = New CgrdArray
   
   If Not Operate(True, ErrCode) Then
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

Public Function Prints(ErrCode As Long) As Boolean
On Error GoTo ErrHandle
   Prints = Operate(False, ErrCode)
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
   
   If mArray.ItemCount > 0 And mFlagChangeGroup Then
      Call Print_Sum_Total
      mFlagChangeGroup = False
   End If
      
   Call PrintFooter
   
   If mVSP.SaveFile Then
      If mVSP.CancelPrintFile Then mVSP.CancelPrintFile = False
   End If
   Call DrawLineVerticalSpecial(mVSP, pCol, COLUMN_FORMAT, 1, mVSP.currentY, mStartYHeader)
   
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
   Dim strprint As String
   Dim strDate As String
   Dim pCol() As Long
   Dim mOrgtask As String
   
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
      
      mOverlayY = .currentY
      
      ' ======= Default Report Head  ================
      
      .TableBorder = tbNone
      .FontName = G_FONTNAMETOP
           
      mOrgtask = ""
      If mParam("ORG_TASK_NAME") <> "" Then
         mOrgtask = "   ประเภทงาน : " & mParam("ORG_TASK_NAME")
      End If
           
      strprint = gCurrBudgetEquipDesc & "|" & TITLE_NAME & mYear & "|" & "" & ";"
      .StartTable
         Call .AddTable(C_HEAD_FILE_FORMAT, "", strprint, pCol(), , , , , , True)
         Call .TableCell(16, tcFontSize, 1, 1, 1, 2)
         Call .TableCell(True, tcFontBold, 1, 2)
         Call .TableCell(14, tcFontSize, 1, 3)
      .EndTable
      
      strDate = GetServerUserDate(True)
      strprint = "|" & TITLE_NAME2 & " : " & strtype & mOrgtask & "|" & "วันที่พิมพ์ : " & strDate & ";"
      .StartTable
         Call .AddTable(C_HEAD_FILE_FORMAT, "", strprint, pCol(), , , , , False, True)
         Call .TableCell(16, tcFontSize, 1, 2)
         Call .TableCell(True, tcFontBold, 1, 2)
         Call .TableCell(14, tcFontSize, 1, 3)
      .EndTable
      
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


   If Not mblnPrintHeader Then Exit Sub
   
   
   mVSP.FontName = G_FONTNAMEHEADER
   mVSP.FontSize = 12
   mVSP.FontBold = G_FONTBOLDHEADER
   tbdTemp = mVSP.TableBorder
   
   mVSP.TableBorder = tbNone
   sTableHead = "เงื่อนไข : " & mRentCondition & "|;"
   Call mVSP.AddTable("<100|;", "", sTableHead, pCol(), , , , , False)
   
   mVSP.TableBorder = tbTop
   mStartYHeader = mVSP.currentY
   
   
   sTableHead = "ลำ|รหัสกลุ่มค่าเช่า|หมายเลข|ปี|หน่วยงาน|อายุ|ทรัพย์สินยกมา|ทรัพย์สิน|รวมทรัพย์สิน|ค่าเสื่อมราคา|ค่าเสื่อมราคา|ค่าเสื่อมราคา|ทรัพย์สินสุทธิ|วันที่ได้มา/|หมายเหตุ;"
   Call mVSP.AddTable(COLUMN_FORMAT, "", sTableHead, pCol(), , , , , False)
   

   mVSP.TableBorder = tbNone
   sTableHead = "ดับ||เครื่องจักรกล|||การ|" & Internal2THShortDate(mFromDate) & "|เพิ่ม/ลด|ณ " & Internal2THShortDate(mToDate) & "|ยกมา|ปี " & mYear & "|สะสม|ณ " & Internal2THShortDate(mToDate) & "|จำหน่าย|;"
   Call mVSP.AddTable(COLUMN_FORMAT, "", sTableHead, pCol(), , , , , False)
   
   mVSP.TableBorder = tbBottom

   sTableHead = "ที่|||||ใช้งาน||ระหว่าง" & mHeaderTableCondition & "||" & Internal2THShortDate(mFromDate) & "||ณ " & Internal2THShortDate(mToDate) & "|||;"
   mVSP.TableBorder = tbBottom
   Call mVSP.AddTable(COLUMN_FORMAT, "", sTableHead, pCol(), , , , , False)
   Call DrawLineVerticalSpecial(mVSP, pCol, COLUMN_FORMAT, 1, mVSP.currentY, mStartYHeader)
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub


Private Function GetData(ErrCode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim Rowcount As Long
Dim lngRowCount As Long, lngColCount As Long
Dim lngRowCount2 As Long, lngColCount2 As Long
Dim lngRowCount3 As Long, lngColCount3 As Long
Dim lngRowCount4 As Long, lngColCount4 As Long
Dim pData() As String, pDataReturn() As String
Dim i As Long
Dim strprint As String
Dim pCol() As Long
Dim sMsgThai As String
Dim cls As clsPipeData
Dim cls2 As clsPipeData
Dim cls3 As clsPipeData
Dim cls4 As clsPipeData

   GetData = False
   
   pSASD = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   
   If mParam("MONTH") <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "MONTH", mParam("MONTH")) Then GoTo BEFORE_EXIT
      mMonth = " เดือน " & LongMonthTH(val(mParam("MONTH")))
      mHeaderTableCondition = "เดือน"
   Else
      mHeaderTableCondition = "ปี"
   End If
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_TASK_CODE", mParam("ORG_TASK_CODE")) Then GoTo BEFORE_EXIT
   

   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", mParam("BUDGET_EQUIP_TYPE")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_COND_CODE", mParam("RENT_COND_CODE")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
     
   If mParam("EQ_TYPE_CODE_FROM") <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_FROM", mParam("EQ_TYPE_CODE_FROM")) Then GoTo BEFORE_EXIT
   End If
   If mParam("EQ_TYPE_CODE_TO") <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_TO", mParam("EQ_TYPE_CODE_TO")) Then GoTo BEFORE_EXIT
   End If

   If Not CallService(gSaSc, "E1_RepEMSR102_2", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode, ErrCode) Then
      If ErrCode <> RET_DATA_NOT_FOUND Then
         GoTo BEFORE_EXIT
      Else
         GetData = True
         GoTo BEFORE_EXIT
      End If
   End If
   
   
   
   lngRowCount = val(SASDGetValue(gSaSc, rcode, "ROWS"))
   lngColCount = val(SASDGetValue(gSaSc, rcode, "COLUMN"))

   lngRowCount2 = val(SASDGetValue(gSaSc, rcode, "ROWS2"))
   lngColCount2 = val(SASDGetValue(gSaSc, rcode, "COLUMN_2"))

   lngRowCount3 = val(SASDGetValue(gSaSc, rcode, "ROWS3"))
   lngColCount3 = val(SASDGetValue(gSaSc, rcode, "COLUMN_3"))

   lngRowCount4 = val(SASDGetValue(gSaSc, rcode, "ROWS4"))
   lngColCount4 = val(SASDGetValue(gSaSc, rcode, "COLUMN_4"))

   mFromDate = SASDGetValue(gSaSc, rcode, "FROM_DATE")
   mToDate = SASDGetValue(gSaSc, rcode, "TO_DATE")


   Set mArray = New CgrdArray
   mArray.init (CONST_COL_COUNT)
   Set mArray2 = New CgrdArray
   mArray2.init (CONST_COL_COUNT2)
   Set mArray3 = New CgrdArray
   mArray3.init (CONST_COL_COUNT3)
   Set mArray4 = New CgrdArray
   mArray4.init (CONST_COL_COUNT4)
   
   
   ReDim pData(0 To CONST_COL_COUNT - 1) As String
   
  If lngRowCount > 0 Then
      Set cls = New clsPipeData
      If Not cls.init(gSaSc, ColumnPipe, lngRowCount, CONST_COL_COUNT, rcode) Then GoTo BEFORE_EXIT

      Call cls.SetValue(CONST_ORG_ID, "ORG_ID1")
      Call cls.SetValue(CONST_Org_FullCode, "ORG_FULLCODE1")
      
      Call cls.SetValue(CONST_DOH_ID, "DOH_ID1")
      Call cls.SetValue(CONST_DOH_NO, "DOH_NO1")
      Call cls.SetValue(CONST_EQ_YY, "EQ_YY1")
      Call cls.SetValue(CONST_ECO_LIFE_DOH, "ECO_LIFE_DOH1")
      Call cls.SetValue(CONST_ASSET_FORWARD, "ASSET_FORWARD1")
      Call cls.SetValue(CONST_ASSET_OF_MONTH, "ASSET_OF_MONTH1")
      Call cls.SetValue(CONST_DEPREC_FORWARD, "DEPREC_FORWARD1")
      Call cls.SetValue(CONST_DEPREC_VALUE, "DEPREC_VALUE1")
      Call cls.SetValue(CONST_DATE_TYPE, "DATE_TYPE1")
      Call cls.SetValue(CONST_REF_DATE, "REF_DATE1")
      
      Call cls.SetValue(CONST_RENT_GROUP_NAME, "RENT_GROUP_NAME1")
      Call cls.SetValue(CONST_RENT_GROUP_CODE, "RENT_GROUP_CODE1")

   End If

   If lngRowCount2 > 0 Then
      Set cls2 = New clsPipeData
      If Not cls2.init(gSaSc, ColumnPipe, lngRowCount2, CONST_COL_COUNT2, rcode) Then GoTo BEFORE_EXIT
      Call cls2.SetValue(CONST_DOH_ID2, "DOH_ID2")
      Call cls2.SetValue(CONST_DOH_NO2, "DOH_NO2")
      Call cls2.SetValue(CONST_ASSET_OF_MONTH2, "ASSET_OF_MONTH2")
      Call cls2.SetValue(CONST_DEPREC_VALUE2, "DEPREC_VALUE2")
   End If

   If lngRowCount3 > 0 Then
      Set cls3 = New clsPipeData
      If Not cls3.init(gSaSc, ColumnPipe, lngRowCount3, CONST_COL_COUNT3, rcode) Then GoTo BEFORE_EXIT

      Call cls3.SetValue(CONST_DOH_ID3, "DOH_ID3")
      Call cls3.SetValue(CONST_DOH_NO3, "DOH_NO3")
      Call cls3.SetValue(CONST_EQ_YY3, "EQ_YY3")
      Call cls3.SetValue(CONST_ECO_LIFE_DOH3, "ECO_LIFE_DOH3")
      Call cls3.SetValue(CONST_ASSET_FORWARD3, "ASSET_FORWARD3")
      Call cls3.SetValue(CONST_ASSET_OF_MONTH3, "ASSET_OF_MONTH3")
      Call cls3.SetValue(CONST_DEPREC_FORWARD3, "DEPREC_FORWARD3")
      Call cls3.SetValue(CONST_DEPREC_VALUE3, "DEPREC_VALUE3")
      
   End If


   If lngRowCount4 > 0 Then
      Set cls4 = New clsPipeData
      If Not cls4.init(gSaSc, ColumnPipe, lngRowCount4, CONST_COL_COUNT4, rcode) Then GoTo BEFORE_EXIT

      Call cls4.SetValue(CONST_DOH_ID4, "DOH_ID4")
      Call cls4.SetValue(CONST_DOH_NO4, "DOH_NO4")
      Call cls4.SetValue(CONST_ASSET_OF_MONTH4, "ASSET_OF_MONTH4")
      Call cls4.SetValue(CONST_DEPREC_VALUE4, "DEPREC_VALUE4")

   End If


   mArray.Clear
   mArray2.Clear
   mArray3.Clear
   mArray4.Clear
    ReDim pData(0 To CONST_COL_COUNT - 1) As String

   For i = 1 To lngRowCount
      pData(CONST_ORG_ID) = cls.GetValue(CONST_ORG_ID)
      pData(CONST_Org_FullCode) = cls.GetValue(CONST_Org_FullCode)
      pData(CONST_DOH_ID) = cls.GetValue(CONST_DOH_ID)
      pData(CONST_DOH_NO) = cls.GetValue(CONST_DOH_NO)
      pData(CONST_EQ_YY) = cls.GetValue(CONST_EQ_YY)
      pData(CONST_ECO_LIFE_DOH) = cls.GetValue(CONST_ECO_LIFE_DOH)
      pData(CONST_ASSET_FORWARD) = cls.GetValue(CONST_ASSET_FORWARD)
      pData(CONST_ASSET_OF_MONTH) = cls.GetValue(CONST_ASSET_OF_MONTH)
      pData(CONST_DEPREC_FORWARD) = cls.GetValue(CONST_DEPREC_FORWARD)
      pData(CONST_DEPREC_VALUE) = cls.GetValue(CONST_DEPREC_VALUE)
      pData(CONST_DATE_TYPE) = cls.GetValue(CONST_DATE_TYPE)
      pData(CONST_REF_DATE) = cls.GetValue(CONST_REF_DATE)
      pData(CONST_RENT_GROUP_NAME) = cls.GetValue(CONST_RENT_GROUP_NAME)
      pData(CONST_RENT_GROUP_CODE) = cls.GetValue(CONST_RENT_GROUP_CODE)
      mArray.Add pData
   Next i

   ReDim pData(0 To CONST_COL_COUNT2 - 1) As String
   For i = 1 To lngRowCount2
      pData(CONST_DOH_ID2) = cls2.GetValue(CONST_DOH_ID2)
      pData(CONST_DOH_NO2) = cls2.GetValue(CONST_DOH_NO2)
      pData(CONST_ASSET_OF_MONTH2) = cls2.GetValue(CONST_ASSET_OF_MONTH2)
      pData(CONST_DEPREC_VALUE2) = cls2.GetValue(CONST_DEPREC_VALUE2)
      mArray2.Add pData
   Next i

   ReDim pData(0 To CONST_COL_COUNT3 - 1) As String
   For i = 1 To lngRowCount3
      pData(CONST_DOH_ID3) = cls3.GetValue(CONST_DOH_ID3)
      pData(CONST_DOH_NO3) = cls3.GetValue(CONST_DOH_NO3)
      pData(CONST_EQ_YY3) = cls3.GetValue(CONST_EQ_YY3)
      pData(CONST_ECO_LIFE_DOH3) = cls3.GetValue(CONST_ECO_LIFE_DOH3)
      pData(CONST_ASSET_FORWARD3) = cls3.GetValue(CONST_ASSET_FORWARD3)
      pData(CONST_ASSET_OF_MONTH3) = cls3.GetValue(CONST_ASSET_OF_MONTH3)
      pData(CONST_DEPREC_FORWARD3) = cls3.GetValue(CONST_DEPREC_FORWARD3)
      pData(CONST_DEPREC_VALUE3) = cls3.GetValue(CONST_DEPREC_VALUE3)
      mArray3.Add pData
   Next i


   ReDim pData(0 To CONST_COL_COUNT4 - 1) As String
   For i = 1 To lngRowCount4
      pData(CONST_DOH_ID4) = cls4.GetValue(CONST_DOH_ID4)
      pData(CONST_DOH_NO4) = cls4.GetValue(CONST_DOH_NO4)
      pData(CONST_ASSET_OF_MONTH4) = cls4.GetValue(CONST_ASSET_OF_MONTH4)
      pData(CONST_DEPREC_VALUE4) = cls4.GetValue(CONST_DEPREC_VALUE4)

      mArray4.Add pData
   Next i
   
   
   
   mRentCondition = "[" & mArray(1, CONST_RENT_GROUP_CODE) & "] " & mArray(1, CONST_RENT_GROUP_NAME)
   mRentCode = mArray(1, CONST_RENT_GROUP_CODE)
   mOldRentCode = mArray(1, CONST_RENT_GROUP_CODE)
   GetData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function


Private Function Operate(blnPreview As Boolean, ErrCode As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim j As Long
Dim k As Long
Dim strprint As String
Dim strprint2 As String
Dim pCol() As Long
Dim pmachine As String
Dim haveAsset2 As Boolean
Dim haveAsset4 As Boolean
Dim isExitForOutput4 As Boolean

   Operate = False
   
   If Not GetData(ErrCode) Then Exit Function
   mFlagChangeGroup = False

   With mVSP
      .Orientation = C_ORIENTATION
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      
      
      flaglastrec = False
      mYear = mParam("BUDGET_YEAR")
      yy = Right$(mYear, 2)
'===============startdoc===========================
      .StartDoc
      .TableBorder = tbNone
      .FontName = G_FONTNAMEDETAIL
      .FontSize = 12
      .FontBold = G_FONTBOLDDETAIL
      
      
      summary = 0
      Call ClearSum
      Call ClearTotal

      For i = 1 To mArray.ItemCount
         
         pmachine = Format_Machine(mArray(i, CONST_DOH_NO))
         If Right$(pmachine, 1) = "-" Then
            pmachine = Left$(pmachine, Len(pmachine) - 1)
         End If
         
         Row_id = Row_id + 1
         assetFoward = val(mArray(i, CONST_ASSET_FORWARD)) - val(mArray(i, CONST_ASSET_OF_MONTH))
         assetOfMonth = val(mArray(i, CONST_ASSET_OF_MONTH))
         
         deprecFoward = val(mArray(i, CONST_DEPREC_FORWARD))
         deprecValue = val(mArray(i, CONST_DEPREC_VALUE))
         
         haveAsset2 = False
         assetOfMonth2 = 0
         deprecValue2 = 0
         For j = 1 To mArray2.ItemCount
            If mArray(i, CONST_DOH_NO) = mArray2(j, CONST_DOH_NO2) Then
               assetOfMonth2 = val(mArray2(j, CONST_ASSET_OF_MONTH2))
               deprecValue2 = val(mArray2(j, CONST_DEPREC_VALUE2))
               haveAsset2 = True
               Exit For
            End If
         Next j
         
         
                  
         If mRentCode <> mArray(i, CONST_RENT_GROUP_CODE) Then
            mRentCondition = "[" & mArray(i, CONST_RENT_GROUP_CODE) & "] " & mArray(i, CONST_RENT_GROUP_NAME)
            mRentCode = mArray(i, CONST_RENT_GROUP_CODE)
            mFlagChangeGroup = True
             .NewPage
            mOldRentCode = mArray(i, CONST_RENT_GROUP_CODE)
            Call ClearSum
         End If
         
         countDoh = countDoh + 1
         
         '============ summary section ===============
         sumAssetFoward = assetFoward + sumAssetFoward
         sumAssetOfMonth = assetOfMonth + sumAssetOfMonth
         sumDeprecFoward = deprecFoward + sumDeprecFoward
         sumDeprecValue = deprecValue + sumDeprecValue
         
         totalAssetFoward = totalAssetFoward + assetFoward
         totalAssetOfmonth = totalAssetOfmonth + assetOfMonth
         totalDeprecFoward = totalDeprecFoward + deprecFoward
         totalDeprecValue = totalDeprecValue + deprecValue
         
         sumAsset = assetFoward + assetOfMonth + assetOfMonth2
         sumDeprec = deprecFoward + deprecValue2 + deprecValue
         
         summary = sumAsset - sumDeprec
         
         sumSumAsset = sumAsset + sumSumAsset
         sumSumDeprec = sumDeprec + sumSumDeprec
         sumSummary = sumSummary + summary
         
         totalSumAsset = totalSumAsset + sumAsset
         totalSumDeprec = totalSumDeprec + sumDeprec
         totalSummary = totalSummary + summary
         
      '============ end summary section ===============
                  
         strprint = countDoh & "|" & mOldRentCode & "|" & Format_Machine(mArray(i, CONST_DOH_NO)) & "|" & _
                  mArray(i, CONST_EQ_YY) & "|" & Format_Org(mArray(i, CONST_Org_FullCode)) & "|" & _
                  mArray(i, CONST_ECO_LIFE_DOH) & "|" & FormatAccChkMinus(assetFoward) & "|" & _
                  FormatAccChkMinus(assetOfMonth) & "|" & FormatAccChkMinus(sumAsset) & "|" & _
                  FormatAccChkMinus(deprecFoward) & "|" & FormatAccChkMinus(deprecValue) & "|" & _
                  FormatAccChkMinus(sumDeprec) & "|" & FormatAccChkMinus(summary) & "|" & _
                  ThaiShortDate(mArray(i, CONST_REF_DATE)) & "|" & GetDrprecRemark(mArray(i, CONST_DATE_TYPE), assetFoward, assetOfMonth, deprecValue) & ";"
         Call .AddTable(DETAIL_FORMAT, "", strprint, pCol(), , , , , , True, True)

         If haveAsset2 Then
          strprint = "|||||||" & FormatAccChkMinus(assetOfMonth2) & "|||" & FormatAccChkMinus(deprecValue2) & "||||;"
          Call .AddTable(DETAIL_FORMAT, "", strprint, pCol(), , , , , , True)
         End If
         
         mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
        
          
         isExitForOutput4 = False
         For j = 1 To mArray3.ItemCount
         
            If mArray(i, CONST_DOH_NO) = mArray3(j, CONST_DOH_NO3) Then
               isExitForOutput4 = True
               assetFoward3 = val(mArray3(j, CONST_ASSET_FORWARD3)) - val(mArray3(j, CONST_ASSET_OF_MONTH3))
               assetOfMonth3 = val(mArray3(j, CONST_ASSET_OF_MONTH3))
             
               deprecFoward3 = val(mArray3(j, CONST_DEPREC_FORWARD3))
               deprecValue3 = val(mArray3(j, CONST_DEPREC_VALUE3))
       
               assetOfMonth4 = 0
               deprecValue4 = 0
               haveAsset4 = False
               
               For k = 1 To mArray4.ItemCount
                  If mArray3(k, CONST_DOH_NO3) = mArray4(k, CONST_DOH_NO4) Then
                     assetOfMonth4 = val(mArray4(j, CONST_ASSET_OF_MONTH4))
                     deprecValue4 = val(mArray4(j, CONST_DEPREC_VALUE4))
                     haveAsset4 = True
                     Exit For
                  End If
               Next k
               
               
         
         
               
               sumAssetFoward3 = sumAssetFoward3 + assetFoward3
               sumAssetOfMonth3 = sumAssetOfMonth3 + assetOfMonth3
               sumDeprecFoward3 = sumDeprecFoward3 + deprecFoward3
               sumDeprecValue3 = sumDeprecValue3 + deprecValue3
               
               totalAssetFoward3 = totalAssetFoward3 + assetFoward3
               totalAssetOfMonth3 = totalAssetOfMonth3 + assetOfMonth3
               totalDeprecFoward3 = totalDeprecFoward3 + deprecFoward3
               totalDeprecValue3 = totalDeprecValue3 + deprecValue3
               
               sumAsset3 = assetFoward3 + assetOfMonth3 + assetOfMonth4
               sumDeprec3 = deprecFoward3 + deprecValue4 + deprecValue3
               summary = sumAsset3 - sumDeprec3
               
               sumSumAsset3 = sumSumAsset3 + sumAsset3
               sumAssetOfMonth4 = sumAssetOfMonth4 + assetOfMonth4
               sumDeprecValue4 = sumDeprecValue4 + deprecValue4
               
               totalSumAsset3 = totalSumAsset3 + sumAsset3
               totalAssetOfMonth4 = totalAssetOfMonth4 + assetOfMonth4
               totalDeprecValue4 = totalDeprecValue4 + deprecValue4
               
               
               
               
               '============ summary section ===============
               sumAssetFoward = sumAssetFoward3 + sumAssetFoward
               sumAssetOfMonth = sumAssetOfMonth3 + sumAssetOfMonth
               sumDeprecFoward = sumDeprecFoward3 + sumDeprecFoward
               sumDeprecValue = sumDeprecValue3 + sumDeprecValue
               
               totalAssetFoward = totalAssetFoward + assetFoward3
               totalAssetOfmonth = totalAssetOfmonth + assetOfMonth3
               totalDeprecFoward = totalDeprecFoward + deprecFoward3
               totalDeprecValue = totalDeprecValue + deprecValue3
               
               sumAsset = assetFoward + sumAsset3
               sumDeprec = deprecFoward + sumDeprec3
               
               'summary = sumAsset - sumDeprec
                              
               sumSumAsset = sumSumAsset3 + sumSumAsset
               'sumSumDeprec = sumDeprec + sumSumDeprec
               sumSummary = sumSummary + summary
               
               totalSumAsset = totalSumAsset + sumAsset
               totalSumDeprec = totalSumDeprec + sumDeprec
               totalSummary = totalSummary + summary
         
               '============ end summary section ===============
               
               
               
               strprint = "||ปรับปรุงสภาพ|" & _
                  mArray3(j, CONST_EQ_YY3) & "||" & _
                  mArray3(j, CONST_ECO_LIFE_DOH3) & "|" & FormatAccChkMinus(assetFoward3) & "|" & _
                  FormatAccChkMinus(assetOfMonth3) & "|" & FormatAccChkMinus(sumAsset3) & "|" & _
                  FormatAccChkMinus(deprecFoward3) & "|" & FormatAccChkMinus(deprecValue3) & "|" & _
                  FormatAccChkMinus(sumDeprec3) & "|" & FormatAccChkMinus(summary) & "|" & _
                  ThaiShortDate(mArray(i, CONST_REF_DATE)) & "|;"
                  
               
               Call .AddTable(DETAIL_FORMAT, "", strprint, pCol(), , , , , , True)

               If haveAsset4 Then
                  strprint = "|||||||" & FormatAccChkMinus(assetOfMonth4) & "|||" & FormatAccChkMinus(deprecValue4) & "||||;"
                  Call .AddTable(DETAIL_FORMAT, "", strprint, pCol(), , , , , , True)
               End If
                   
               mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
                    
          
            ElseIf isExitForOutput4 Then
                Exit For
            End If
         Next j
         
      Next i
      
      FlagLastrow = True
      mFlagChangeGroup = True
      flaglastrec = True
      .EndDoc
   
   End With
   
   Call modUtil.PrintOverlayPageNo(mVSP, , mOverlayY)


   Operate = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function
Private Sub ClearTotal()
On Error GoTo ErrHandle
   totalSummary = 0
   totalAssetFoward = 0
   totalAssetOfmonth = 0
   totalDeprecFoward = 0
   totalDeprecValue = 0
   totalDeprecValue2 = 0
   totalAssetOfMonth2 = 0
   totalAssetFoward3 = 0
   totalAssetOfMonth3 = 0
   totalDeprecFoward3 = 0
   totalDeprecValue3 = 0
   totalDeprecValue4 = 0
   totalAssetOfMonth4 = 0
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearTotal")
   Err.Raise gErrhandler.LastErrNo, "ClearTotal", gErrhandler.LastErrMsg
End Sub
Private Sub ClearSum()
On Error GoTo ErrHandle
   sumAssetFoward = 0
   sumAssetOfMonth = 0
   sumDeprecFoward = 0
   sumDeprecValue = 0
   sumDeprecValue2 = 0
   sumAssetOfMonth2 = 0
   sumAssetFoward3 = 0
   sumAssetOfMonth3 = 0
   sumDeprecFoward3 = 0
   sumDeprecValue3 = 0
   sumDeprecValue4 = 0
   sumAssetOfMonth4 = 0
   sumSumAsset = 0
   sumSumAsset3 = 0
   sumSumDeprec = 0
   sumSumDeprec3 = 0
   sumSummary = 0
   countDoh = 0

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearSum")
   Err.Raise gErrhandler.LastErrNo, "ClearSum", gErrhandler.LastErrMsg
End Sub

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
Dim cRow As String
Dim tmp As Boolean

      If FlagLastrow = True Then
         cRow = Row_id
      Else
         cRow = Row_id - 1
      End If
      
'      mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
     
      mVSP.TableBorder = tbAll
      tmp = mVSP.FontBold
      mVSP.FontBold = True
      strprintSum = "รวมรหัสเครื่องจักร " & mOldRentCode & " มีเครื่องจักร " & Format_Number(countDoh, 0) & " เครื่อง/คัน" & "|" & _
                    Format_Number(sumAssetFoward) & "|" & _
                    Format_Number(sumAssetOfMonth) & "|" & _
                    Format_Number(sumSumAsset) & "|" & _
                    Format_Number(sumDeprecFoward) & "|" & _
                    Format_Number(sumDeprecValue) & "|" & _
                    Format_Number(sumSumDeprec) & "|" & _
                    Format_Number(sumSummary) & "||;"
      Call mVSP.AddTable(SUMTOTAL_FORMAT, "", strprintSum, pCol(), , , , , , True)
     mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
     
   
     If flaglastrec Then
         strprintSum = "รวมเครื่องจักรทั้งหมด " & Format_Number(cRow, 0) & " เครื่อง/คัน" & "|" & _
                       Format_Number(totalAssetFoward) & "|" & _
                       Format_Number(totalAssetOfmonth) & "|" & _
                       Format_Number(totalSumAsset) & "|" & _
                       Format_Number(totalDeprecFoward) & "|" & _
                       Format_Number(totalDeprecValue) & "|" & _
                       Format_Number(totalSumDeprec) & "|" & _
                       Format_Number(totalSummary) & "||;"
         Call mVSP.AddTable(SUMTOTAL_FORMAT, "", strprintSum, pCol(), , , , , , True)
         mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
     
     End If
     
     
     mLastYofPage = mVSP.currentY
     
     mVSP.FontBold = tmp
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Print_Sum_Total")
   Err.Raise gErrhandler.LastErrNo, "Print_Sum_Total", gErrhandler.LastErrMsg
End Sub

