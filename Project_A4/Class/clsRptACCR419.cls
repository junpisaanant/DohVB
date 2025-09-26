VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR419"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport

Private Const MODULE_NAME = "clsRptACCR419"
Private Const SCREEN_ID = "ACCR419+ACCR421"
Private Const TITLE_NAME = "รายงานสรุปค่าเสื่อมราคา ครุภัณฑ์{ProductType} (รูปแบบที่ 2)"
Private Const C_ORIENTATION = orLandscape

Private Const KEY_PRODUCT_TYPE = "{ProductType}"

Private C_HEAD_FILE_FORMAT As String
Private COLUMN_FORMAT  As String
Private DETAIL_FORMAT As String
Private SUM_DETAIL_FORMAT As String

Private mCArray As CgrdArray
Private mExcel As Object
Private WithEvents mvsp As SVSP
Attribute mvsp.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean
Private mblnLastRecord As Boolean

Private Enum GCOL
   C_EQ_TYPE_NAME
   C_EQ_TYPE_CODE
   C_BEF_CNT
   C_NEW_CNT
   C_SOLD_CNT
   C_ASSET_VALUE
   C_ASSET_INC
   C_ASSET_DEC
   C_TOT_ASSET
   C_DEPREC_FORWARD
   C_DEPREC_VALUE
   C_DEPREC_SOLD
   C_DEPREC_ACCR
   C_ASSET_NET
   C_COUNT
End Enum

Private mScreenID As String
Private mFirstDate As String
Private mEndDate As String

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

Private Function clsReport_ExcelPrint(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mExcel Is Nothing Then Exit Function
   clsReport_ExcelPrint = ExcelPrint(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ExcelPrint")
   Err.Raise gErrhandler.LastErrNo, "clsReport_ExcelPrint", gErrhandler.LastErrMsg
End Function

Public Function ExcelPrint(errcode As Long) As Boolean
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

Private Function clsReport_Previews(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mvsp Is Nothing Then Exit Function
   clsReport_Previews = Previews(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mvsp Is Nothing Then Exit Function
   clsReport_Prints = Prints(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function

Public Function Previews(errcode As Long) As Boolean
On Error GoTo ErrHandle

'   Set mcgrdArray = New CgrdArray
       
      Call GetData
      If errcode = RET_OK Or errcode = RET_DATA_NOT_FOUND Then
         Call PrintDetail
         Previews = True
      End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   Err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Public Function Prints(errcode As Long) As Boolean
On Error GoTo ErrHandle
   'Prints = Operate(False, ErrCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   Err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg
End Function

Private Function GetData() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Long
   Dim j As Long
   Dim cls As clsPipeData
   Dim pData() As String
   Dim iRowCount As Long

   GetData = False

   Set mCArray = New CgrdArray
   Call mCArray.init(GCOL.C_COUNT)
   Set cls = New clsPipeData
   lngSin = gSaSc.SASDAlloc
   
   Select Case mParam("PRODUCT_TYPE")
      Case PRODUCT_TYPE_OFFICE
         strServiceName = "A4_RepACCR419"
         mScreenID = "ACCR419"
      Case PRODUCT_TYPE_SURVEY
         strServiceName = "A4_RepACCR421"
         mScreenID = "ACCR421"
      Case Else
         Call MsgBox(GetMsg(Invalid_Data, "Product Type"), vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
   End Select
   
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   '=== Input Data
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "INTANGIBLE_FLAG", mParam("INTANGIBLE_FLAG")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "MONTH_FR", mParam("MONTH_FR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "MONTH_TO", mParam("MONTH_TO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "TYPE_CODE_FR", mParam("TYPE_CODE_FR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "TYPE_CODE_TO", mParam("TYPE_CODE_TO")) Then GoTo BEFORE_EXIT
   If mParam("PRODUCT_TYPE") = PRODUCT_TYPE_OFFICE Then
        If Not SASDAddVar(gSaSc, lngSin, "ASSET_OFF_EQ_ID", mParam("ASSET_ID")) Then GoTo BEFORE_EXIT
   Else
        If Not SASDAddVar(gSaSc, lngSin, "ASSET_SURVEY_ID", mParam("ASSET_ID")) Then GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   '=== Check data
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   iRowCount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
   mFirstDate = ThaiShortDate2(SASDGetValue(gSaSc, lngSout, "FIRST_DATE"))
   mEndDate = ThaiShortDate2(SASDGetValue(gSaSc, lngSout, "END_DATE"))
   
   Set cls = New clsPipeData
   Call cls.init(gSaSc, ColumnPipe, iRowCount, GCOL.C_COUNT, lngSout)
   
   Select Case mParam("PRODUCT_TYPE")
      Case PRODUCT_TYPE_OFFICE
         Call cls.SetValue(GCOL.C_EQ_TYPE_CODE, "OFF_EQ_TYPE_CODE")
         Call cls.SetValue(GCOL.C_EQ_TYPE_NAME, "OFF_EQ_TYPE_NAME")
      Case PRODUCT_TYPE_SURVEY
         Call cls.SetValue(GCOL.C_EQ_TYPE_CODE, "SURVEY_TYPE_CODE")
         Call cls.SetValue(GCOL.C_EQ_TYPE_NAME, "SURVEY_TYPE_NAME")
   End Select
   
   Call cls.SetValue(GCOL.C_BEF_CNT, "BEF_CNT")
   Call cls.SetValue(GCOL.C_NEW_CNT, "NEW_CNT")
   Call cls.SetValue(GCOL.C_SOLD_CNT, "SOLD_CNT")
   Call cls.SetValue(GCOL.C_ASSET_VALUE, "ASSET_VALUE")
   Call cls.SetValue(GCOL.C_ASSET_INC, "ASSET_INC")
   Call cls.SetValue(GCOL.C_ASSET_DEC, "ASSET_DEC")
   Call cls.SetValue(GCOL.C_TOT_ASSET, "TOT_ASSET")
   Call cls.SetValue(GCOL.C_DEPREC_FORWARD, "DEPREC_FORWARD")
   Call cls.SetValue(GCOL.C_DEPREC_VALUE, "DEPREC_VALUE")
   Call cls.SetValue(GCOL.C_DEPREC_SOLD, "DEPREC_SOLD")
   Call cls.SetValue(GCOL.C_DEPREC_ACCR, "DEPREC_ACCR")
   Call cls.SetValue(GCOL.C_ASSET_NET, "ASSET_NET")
   
   '=== Output Data
   ReDim pData(0 To GCOL.C_COUNT) As String
   For i = 0 To iRowCount - 1
      pData(GCOL.C_EQ_TYPE_NAME) = cls.GetValue(GCOL.C_EQ_TYPE_NAME)
      pData(GCOL.C_EQ_TYPE_CODE) = cls.GetValue(GCOL.C_EQ_TYPE_CODE)
      pData(GCOL.C_BEF_CNT) = cls.GetValue(GCOL.C_BEF_CNT)
      pData(GCOL.C_NEW_CNT) = cls.GetValue(GCOL.C_NEW_CNT)
      pData(GCOL.C_SOLD_CNT) = cls.GetValue(GCOL.C_SOLD_CNT)
      pData(GCOL.C_ASSET_VALUE) = cls.GetValue(GCOL.C_ASSET_VALUE)
      pData(GCOL.C_ASSET_INC) = cls.GetValue(GCOL.C_ASSET_INC)
      pData(GCOL.C_ASSET_DEC) = cls.GetValue(GCOL.C_ASSET_DEC)
      pData(GCOL.C_TOT_ASSET) = cls.GetValue(GCOL.C_TOT_ASSET)
      pData(GCOL.C_DEPREC_FORWARD) = cls.GetValue(GCOL.C_DEPREC_FORWARD)
      pData(GCOL.C_DEPREC_VALUE) = cls.GetValue(GCOL.C_DEPREC_VALUE)
      pData(GCOL.C_DEPREC_SOLD) = cls.GetValue(GCOL.C_DEPREC_SOLD)
      pData(GCOL.C_DEPREC_ACCR) = cls.GetValue(GCOL.C_DEPREC_ACCR)
      pData(GCOL.C_ASSET_NET) = cls.GetValue(GCOL.C_ASSET_NET)
      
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

   Dim i As Long
   Dim strprint As String
   Dim pcol() As Long
   
   Dim iSumBefCnt As Integer
   Dim iSumNewCnt As Integer
   Dim iSumSoldCnt As Integer
   Dim dSumAssetValue As Double
   Dim dSumAssetInc As Double
   Dim dSumAssetDec As Double
   Dim dSumTotAsset As Double
   Dim dSumDeprecForward As Double
   Dim dSumDeprecValue As Double
   Dim dSumDeprecSold As Double
   Dim dSumDeprecAccr As Double
   Dim dSumAssetNet As Double
   
   C_HEAD_FILE_FORMAT = "^100|" & VSP_NEW_LINE
   COLUMN_FORMAT = "!0|^11|^5|^4|^4|^4|^8|^8|^8|^8|^8|^8|^8|^8|^!8" & VSP_NEW_LINE
   DETAIL_FORMAT = "!0|<11|^5|>4|>4|>4|>8|>8|>8|>8|>8|>8|>8|>8|>!8" & VSP_NEW_LINE
   SUM_DETAIL_FORMAT = "!0|^0|>16|>4|>4|>4|>8|>8|>8|>8|>8|>8|>8|>8|>!8" & VSP_NEW_LINE

   With mvsp
      .Orientation = C_ORIENTATION
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      
      .newlineSymbol = VSP_NEW_LINE
      .TableSep = VSP_TABLE_SEP
      
'/////////////////////////////////StartDoc//////////////////////////////////////
      .StartDoc (True)
      
      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL - 2
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbAll
      .FontBold = False

      '=======================================
      mblnLastRecord = False
      
      iSumBefCnt = 0
      iSumNewCnt = 0
      iSumSoldCnt = 0
      dSumAssetValue = 0
      dSumAssetInc = 0
      dSumAssetDec = 0
      dSumTotAsset = 0
      dSumDeprecForward = 0
      dSumDeprecValue = 0
      dSumDeprecSold = 0
      dSumDeprecAccr = 0
      dSumAssetNet = 0
      For i = 1 To mCArray.ItemCount
         iSumBefCnt = iSumBefCnt + CInt(mCArray(i, GCOL.C_BEF_CNT))
         iSumNewCnt = iSumNewCnt + CInt(mCArray(i, GCOL.C_NEW_CNT))
         iSumSoldCnt = iSumSoldCnt + CInt(mCArray(i, GCOL.C_SOLD_CNT))
         dSumAssetValue = dSumAssetValue + CDbl(mCArray(i, GCOL.C_ASSET_VALUE))
         dSumAssetInc = dSumAssetInc + CDbl(mCArray(i, GCOL.C_ASSET_INC))
         dSumAssetDec = dSumAssetDec + CDbl(mCArray(i, GCOL.C_ASSET_DEC))
         dSumTotAsset = dSumTotAsset + CDbl(mCArray(i, GCOL.C_TOT_ASSET))
         dSumDeprecForward = dSumDeprecForward + CDbl(mCArray(i, GCOL.C_DEPREC_FORWARD))
         dSumDeprecValue = dSumDeprecValue + CDbl(mCArray(i, GCOL.C_DEPREC_VALUE))
         dSumDeprecSold = dSumDeprecSold + CDbl(mCArray(i, GCOL.C_DEPREC_SOLD))
         dSumDeprecAccr = dSumDeprecAccr + CDbl(mCArray(i, GCOL.C_DEPREC_ACCR))
         dSumAssetNet = dSumAssetNet + CDbl(mCArray(i, GCOL.C_ASSET_NET))
         
         strprint = "|" _
            & mCArray(i, GCOL.C_EQ_TYPE_NAME) & "|" _
            & mCArray(i, GCOL.C_EQ_TYPE_CODE) & "|" _
            & Format_Money(mCArray(i, GCOL.C_BEF_CNT), 0) & "|" _
            & Format_Money(mCArray(i, GCOL.C_NEW_CNT), 0) & "|" _
            & Format_Money(mCArray(i, GCOL.C_SOLD_CNT), 0) & "|" _
            & Format_Money(mCArray(i, GCOL.C_ASSET_VALUE)) & "|" _
            & Format_Money(mCArray(i, GCOL.C_ASSET_INC)) & "|" _
            & Format_Money(mCArray(i, GCOL.C_ASSET_DEC)) & "|" _
            & Format_Money(mCArray(i, GCOL.C_TOT_ASSET)) & "|" _
            & Format_Money(mCArray(i, GCOL.C_DEPREC_FORWARD)) & "|" _
            & Format_Money(mCArray(i, GCOL.C_DEPREC_VALUE)) & "|" _
            & Format_Money(mCArray(i, GCOL.C_DEPREC_SOLD)) & "|" _
            & Format_Money(mCArray(i, GCOL.C_DEPREC_ACCR)) & "|" _
            & Format_Money(mCArray(i, GCOL.C_ASSET_NET))
            
            Call .AddTable_MAdj(DETAIL_FORMAT, strprint, pcol(), "")
      Next i
      
      .FontBold = True
      strprint = "||" _
         & "รวม" & "|" _
         & Format_Money(CStr(iSumBefCnt), 0) & "|" _
         & Format_Money(CStr(iSumNewCnt), 0) & "|" _
         & Format_Money(CStr(iSumSoldCnt), 0) & "|" _
         & Format_Money(CStr(dSumAssetValue)) & "|" _
         & Format_Money(CStr(dSumAssetInc)) & "|" _
         & Format_Money(CStr(dSumAssetDec)) & "|" _
         & Format_Money(CStr(dSumTotAsset)) & "|" _
         & Format_Money(CStr(dSumDeprecForward)) & "|" _
         & Format_Money(CStr(dSumDeprecValue)) & "|" _
         & Format_Money(CStr(dSumDeprecSold)) & "|" _
         & Format_Money(CStr(dSumDeprecAccr)) & "|" _
         & Format_Money(CStr(dSumAssetNet))
      Call .AddTable_MAdj(SUM_DETAIL_FORMAT, strprint, pcol(), "")


         
         mblnLastRecord = True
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
On Error GoTo ErrHandle
   
   mvsp.CancelPrintFile = mvsp.SaveFile And Not mblnLastRecord
   
   Call PrintFooterGlobal(mvsp, mScreenID)
   
   mvsp.CancelPrintFile = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mvsp_EndPage")
   Err.Raise gErrhandler.LastErrNo, "mvsp_EndPage", gErrhandler.LastErrMsg
End Sub

Private Sub mvsp_NewPage()
On Error GoTo ErrHandle
   Dim TextAlign As TextAlignSettings
   Dim blnFItalic As Boolean
   Dim blnFUnderLine As Boolean
   Dim blnFBold As Boolean
   Dim intFSize As Integer
   Dim tblBorder As TableBorderSettings
   Dim strTmp As String
   Dim strDate As String
   Dim pcol() As Long
   Dim strFormat As String
   Dim strTitleName As String
   
   Dim blnHaveData As Boolean
   
   With mvsp
   
      .CancelPrintFile = .SaveFile And IIf(.CurrentPage > 1, True, False)
   
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder
      
      
      .TableBorder = tbNone
      
      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP + 4
      .FontBold = G_FONTBOLDTOP
      
      strTitleName = Replace(TITLE_NAME, KEY_PRODUCT_TYPE, GetProductTypeDesc())
      Call .AddTable("^100|" & VSP_NEW_LINE, "", strTitleName & "|" & VSP_NEW_LINE, pcol())
      strTmp = "|ปีงบประมาณ " & mParam("BUDGET_YEAR")
         
      .StartTable
         Call .AddTable("^30|^40|>30|" & VSP_NEW_LINE, "", strTmp & "|วันที่พิมพ์ " & GetServerUserDate(True) & VSP_NEW_LINE, pcol())
         Call .TableCell(False, tcFontBold, 1, 3)
         Call .TableCell(G_FONTSIZEPAGEDATE, tcFontSize, 1, 3)
      .EndTable

      Call .FreeLine
      
      .FontSize = G_FONTSIZETOP - 4
      .FontBold = False
      
      blnHaveData = False
      strTmp = "เงื่อนไข : "
      
      If mParam("INTANGIBLE_FLAG") <> "" Then
         strTmp = strTmp & IIf(blnHaveData, ", ", "")
         strTmp = strTmp & "ประเภท " & IIf(mParam("INTANGIBLE_FLAG") = EQ_ASSET_TYPE_GENERAL, EQ_ASSET_TYPE_GENERAL_DESC, EQ_ASSET_TYPE_INTANGIBLE_DESC)
         blnHaveData = True
      End If
      
      If mParam("MONTH_FR") <> "" Then
         strTmp = strTmp & IIf(blnHaveData, ", ", "")
         strTmp = strTmp & "เดือน " & LongMonthTH(mParam("MONTH_FR")) & IIf(mParam("MONTH_TO") <> mParam("MONTH_FR"), " - " & LongMonthTH(mParam("MONTH_TO")), "")
         blnHaveData = True
      End If
      
      If mParam("TYPE_CODE_FR") <> "" Then
         strTmp = strTmp & IIf(blnHaveData, ", ", "")
         strTmp = strTmp & "รหัสประเภทครุภัณฑ์ " & mParam("TYPE_CODE_FR") & " : " & mParam("TYPE_NAME_FR") & IIf(mParam("TYPE_NAME_TO") <> mParam("TYPE_NAME_FR"), " ถึง " & mParam("TYPE_CODE_TO") & " : " & mParam("TYPE_NAME_TO"), "")
         blnHaveData = True
      End If
      
      If mParam("ASSET_ID") <> "" Then
         strTmp = strTmp & IIf(blnHaveData, ", ", "")
         strTmp = strTmp & "รหัสครุภัณฑ์ " & mParam("ASSET_CODE") & " : " & mParam("ASSET_NAME")
         blnHaveData = True
      End If
      
      strTmp = strTmp & "|" & VSP_NEW_LINE

      Call .AddTable("<100|" & VSP_NEW_LINE, "", strTmp, pcol())
      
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
   Dim sColTmp1 As String
   Dim sColTmp2 As String
   
   Dim i As Long
   If Not mblnPrintHeader Then Exit Sub
   
   With mvsp
   mvsp.FontName = G_FONTNAMEHEADER
   mvsp.FontSize = G_FONTSIZEHEADER - 2
   mvsp.FontBold = True
   tbdTemp = mvsp.TableBorder
   mvsp.TableBorder = tbColumns
  
   Call DrawLineHorizonSpecial(mvsp, pcol(), COLUMN_FORMAT, 1, 15)
   strprint = "|รายละเอียด|รหัส|จำนวน|จำนวน|จำนวน|ทรัพย์สินยกมา|ทรัพย์สินเพิ่ม|ทรัพย์สินลด|รวมทรัพย์สิน|ค่าเสื่อมราคา|ค่าเสื่อมราคา|ค่าเสื่อมราคา|ค่าเสื่อมราคา|ทรัพย์สินสุทธิ"
   Call .AddTable_MAdj(COLUMN_FORMAT, strprint, pcol(), "")
   
   If mParam("MONTH_FR") <> "" Then
      sColTmp1 = "ระหว่างเดือน"
      sColTmp2 = "เดือน " & ShortMonthTH(mParam("MONTH_FR")) & IIf(mParam("MONTH_TO") <> mParam("MONTH_FR"), "-" & ShortMonthTH(mParam("MONTH_TO")), "")
   Else
      sColTmp1 = "ระหว่างปี"
      sColTmp2 = "ปี " & mParam("BUDGET_YEAR")
   End If
   
   strprint = "|ครุภัณฑ์" & GetProductTypeDesc() & "|||รับเพิ่ม|ขาย|" & mFirstDate & "|" & sColTmp1 & "|" & sColTmp1 & "|ณ " & mEndDate & "|สะสมยกมา|" & sColTmp2 & "|ลดลงจาก|สะสม ณ|ณ " & mEndDate
   Call .AddTable_MAdj(COLUMN_FORMAT, strprint, pcol(), "")
   strprint = "|" & "|||||||||" & mFirstDate & "||การขาย|" & mEndDate & "|"
   Call .AddTable_MAdj(COLUMN_FORMAT, strprint, pcol(), "")

   Call DrawLineHorizonSpecial(mvsp, pcol(), COLUMN_FORMAT, 1, 15)

   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub


Private Function CalTextHeight(ByVal textFormat As String, ByVal textCal As String) As Double
    Dim pcol() As Long
    mvsp.CalcTable = VSP_CalTable(textFormat, mvsp.PageWidth - mvsp.MarginLeft - mvsp.MarginRight, pcol(), VSP_NEW_LINE) & textCal
    CalTextHeight = mvsp.TextHei
End Function

Private Function GetProductTypeDesc() As String
On Error GoTo ErrHandle
   
   Dim sDesc As String
   
   Select Case mParam("PRODUCT_TYPE")
      Case PRODUCT_TYPE_OFFICE
         sDesc = PRODUCT_TYPE_OFFICE_DESC
      Case PRODUCT_TYPE_SURVEY
         sDesc = PRODUCT_TYPE_SURVEY_DESC
      Case Else
         sDesc = ""
   End Select
   
   GetProductTypeDesc = sDesc
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetProductTypeDesc")
   Err.Raise gErrhandler.LastErrNo, "GetProductTypeDesc", gErrhandler.LastErrMsg
End Function









