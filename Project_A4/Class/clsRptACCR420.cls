VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR420"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport

Private mRptDpFormular As clsRptDpFormular
Private Const MODULE_NAME = "clsRptACCR420"
Private Const SCREEN_ID = "ACCR420+ACCR422"
Private Const TITLE_NAME = "รายงานรายละเอียดสรุปค่าเสื่อมราคา ครุภัณฑ์{ProductType} (รูปแบบที่ 2)"
Private Const C_ORIENTATION = orLandscape

Private Const KEY_PRODUCT_TYPE = "{ProductType}"

Private C_HEAD_FILE_FORMAT As String
Private COLUMN_FORMAT  As String
Private DETAIL_FORMAT As String
Private SUM_DETAIL_FORMAT As String

Private mCArray As CgrdArray
Private mCArray2 As CgrdArray
Private mExcel As Object
Private WithEvents mvsp As SVSP
Attribute mvsp.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnPrintFormular As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean
Private mblnLastRecord As Boolean

Private Enum GCOL
   C_EQ_NO
   C_EQ_USEFUL_LIFE
   C_ASSET_BEF
   C_ASSET_INC
   C_ASSET_DEC
   C_TOT_ASSET
   C_DEPREC_FORWARD
   C_DEPREC_VALUE
   C_DEPREC_SOLD
   C_DEPREC_ACCR
   C_ASSET_NET
   C_RECEIPT_DATE
   C_DISPOSAL_DATE
   C_REMARK
   C_DEPREC_RATE
   C_COUNT
End Enum

Private Enum DCOL
   C_RATE_CODE
   C_DESCRIPTION
   C_DCOUNT
End Enum

Private mScreenID As String
Private mFirstDate As String
Private mEndDate As String

Private Sub Class_Initialize()
On Error GoTo ErrHandle

   Set mRptDpFormular = New clsRptDpFormular
   'Set mRptDpFormular.clsReport_VSPrinter = mvsp
   mblnPrintHeader = True
   mblnNewPage = True
   mblnBfooter = True
   mblnPrintFormular = False
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle
   
   Call ClearParam
   Set mCArray = Nothing
   Set mCArray2 = Nothing
   Set mRptDpFormular = Nothing
   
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
   Dim cls2 As clsPipeData
   Dim pData() As String
   Dim iRowCount As Long
   Dim iRowCount2 As Long

   GetData = False

   Set mCArray = New CgrdArray
   Call mCArray.init(GCOL.C_COUNT)
   Set cls = New clsPipeData
   
   Set mCArray2 = New CgrdArray
   Call mCArray2.init(DCOL.C_DCOUNT)
   Set cls2 = New clsPipeData
   lngSin = gSaSc.SASDAlloc
   
   Select Case mParam("PRODUCT_TYPE")
      Case PRODUCT_TYPE_OFFICE
         strServiceName = "A4_RepACCR420"
         mScreenID = "ACCR420"
      Case PRODUCT_TYPE_SURVEY
         strServiceName = "A4_RepACCR422"
         mScreenID = "ACCR422"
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
   If Not SASDAddVar(gSaSc, lngSin, "PRODUCT_NO", mParam("PRODUCT_NO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "REC_DATE_FR", mParam("REC_DATE_FR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "REC_DATE_TO", mParam("REC_DATE_TO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DIS_DATE_FR", mParam("DIS_DATE_FR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DIS_DATE_TO", mParam("DIS_DATE_TO")) Then GoTo BEFORE_EXIT
   
   If mParam("PRODUCT_TYPE") = PRODUCT_TYPE_OFFICE Then
        If Not SASDAddVar(gSaSc, lngSin, "ASSET_OFF_EQ_ID", mParam("ASSET_ID")) Then GoTo BEFORE_EXIT
   Else
        If Not SASDAddVar(gSaSc, lngSin, "ASSET_SURVEY_ID", mParam("ASSET_ID")) Then GoTo BEFORE_EXIT
   End If
     
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   '=== Check data
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   iRowCount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
   iRowCount2 = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT_2"))
   mFirstDate = ThaiShortDate2(SASDGetValue(gSaSc, lngSout, "FIRST_DATE"))
   mEndDate = ThaiShortDate2(SASDGetValue(gSaSc, lngSout, "END_DATE"))
   
   Set cls = New clsPipeData
   Call cls.init(gSaSc, ColumnPipe, iRowCount, GCOL.C_COUNT, lngSout)
   
   Select Case mParam("PRODUCT_TYPE")
      Case PRODUCT_TYPE_OFFICE
         Call cls.SetValue(GCOL.C_EQ_NO, "OFF_EQ_NO")
         Call cls.SetValue(GCOL.C_EQ_USEFUL_LIFE, "OFF_EQ_USEFUL_LIFE")
      Case PRODUCT_TYPE_SURVEY
         Call cls.SetValue(GCOL.C_EQ_NO, "SURVEY_NO")
         Call cls.SetValue(GCOL.C_EQ_USEFUL_LIFE, "USEFUL_LIFE")
   End Select
   
   Call cls.SetValue(GCOL.C_ASSET_BEF, "ASSET_BEF")
   Call cls.SetValue(GCOL.C_ASSET_INC, "ASSET_INC")
   Call cls.SetValue(GCOL.C_ASSET_DEC, "ASSET_DEC")
   Call cls.SetValue(GCOL.C_TOT_ASSET, "TOT_ASSET")
   Call cls.SetValue(GCOL.C_DEPREC_FORWARD, "DEPREC_FORWARD")
   Call cls.SetValue(GCOL.C_DEPREC_VALUE, "DEPREC_VALUE")
   Call cls.SetValue(GCOL.C_DEPREC_SOLD, "DEPREC_SOLD")
   Call cls.SetValue(GCOL.C_DEPREC_ACCR, "DEPREC_ACCR")
   Call cls.SetValue(GCOL.C_ASSET_NET, "ASSET_NET")
   Call cls.SetValue(GCOL.C_RECEIPT_DATE, "RECEIPT_DATE")
   Call cls.SetValue(GCOL.C_DISPOSAL_DATE, "DISPOSAL_DATE")
   Call cls.SetValue(GCOL.C_REMARK, "REMARK")
   Call cls.SetValue(GCOL.C_DEPREC_RATE, "DEPREC_RATE")
    
    '=== Output Data
   ReDim pData(0 To GCOL.C_COUNT) As String
   For i = 0 To iRowCount - 1
      pData(GCOL.C_EQ_NO) = cls.GetValue(GCOL.C_EQ_NO)
      pData(GCOL.C_EQ_USEFUL_LIFE) = cls.GetValue(GCOL.C_EQ_USEFUL_LIFE)
      pData(GCOL.C_ASSET_BEF) = cls.GetValue(GCOL.C_ASSET_BEF)
      pData(GCOL.C_ASSET_INC) = cls.GetValue(GCOL.C_ASSET_INC)
      pData(GCOL.C_ASSET_DEC) = cls.GetValue(GCOL.C_ASSET_DEC)
      pData(GCOL.C_TOT_ASSET) = cls.GetValue(GCOL.C_TOT_ASSET)
      pData(GCOL.C_DEPREC_FORWARD) = cls.GetValue(GCOL.C_DEPREC_FORWARD)
      pData(GCOL.C_DEPREC_VALUE) = cls.GetValue(GCOL.C_DEPREC_VALUE)
      pData(GCOL.C_DEPREC_SOLD) = cls.GetValue(GCOL.C_DEPREC_SOLD)
      pData(GCOL.C_DEPREC_ACCR) = cls.GetValue(GCOL.C_DEPREC_ACCR)
      pData(GCOL.C_ASSET_NET) = cls.GetValue(GCOL.C_ASSET_NET)
      pData(GCOL.C_RECEIPT_DATE) = ThaiShortDate2(cls.GetValue(GCOL.C_RECEIPT_DATE))
      pData(GCOL.C_DISPOSAL_DATE) = ThaiShortDate2(cls.GetValue(GCOL.C_DISPOSAL_DATE))
      pData(GCOL.C_REMARK) = cls.GetValue(GCOL.C_REMARK)
      pData(GCOL.C_DEPREC_RATE) = cls.GetValue(GCOL.C_DEPREC_RATE)
      
      mCArray.Add pData
   Next i

   Set cls2 = New clsPipeData
   Call cls2.init(gSaSc, ColumnPipe, iRowCount2, DCOL.C_DCOUNT, lngSout)
   Call cls2.SetValue(DCOL.C_RATE_CODE, "RATE_CODE")
   Call cls2.SetValue(DCOL.C_DESCRIPTION, "DESCRIPTION")
   '=== Output รายละเอียดวิธีการคิดค่าเสื่อมราคาสินทรัพย์
   ReDim pData(0 To DCOL.C_DCOUNT) As String
   For i = 0 To iRowCount2 - 1
      pData(DCOL.C_RATE_CODE) = cls2.GetValue(DCOL.C_RATE_CODE)
      pData(DCOL.C_DESCRIPTION) = cls2.GetValue(DCOL.C_DESCRIPTION)
      
      mCArray2.Add pData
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
   
   Dim iCntAssetDec As Integer
   Dim dSumAssetBef As Double
   Dim dSumAssetInc As Double
   Dim dSumAssetDec As Double
   Dim dSumTotAsset As Double
   Dim dSumDeprecForward As Double
   Dim dSumDeprecValue As Double
   Dim dSumDeprecSold As Double
   Dim dSumDeprecAccr As Double
   Dim dSumAssetNet As Double
   Dim sRemark As String
   
   C_HEAD_FILE_FORMAT = "^100|" & VSP_NEW_LINE
   COLUMN_FORMAT = "!0|^3|^8|^4|^7|^7|^7|^7|^7|^7|^7|^7|^7|^6|^6|^!6" & VSP_NEW_LINE
   DETAIL_FORMAT = "!0|^3|^8|^4|>7|>7|>7|>7|>7|>7|>7|>7|>7|^6|^6|^!6" & VSP_NEW_LINE
   SUM_DETAIL_FORMAT = "!0|^0|^0|^15|>7|>7|>7|>7|>7|>7|>7|>7|>7|^6|^6|^!6" & VSP_NEW_LINE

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
      
      iCntAssetDec = 0
      dSumAssetBef = 0
      dSumAssetInc = 0
      dSumAssetDec = 0
      dSumTotAsset = 0
      dSumDeprecForward = 0
      dSumDeprecValue = 0
      dSumDeprecSold = 0
      dSumDeprecAccr = 0
      dSumAssetNet = 0
      For i = 1 To mCArray.ItemCount
         dSumAssetBef = dSumAssetBef + (CDbl(mCArray(i, GCOL.C_ASSET_BEF)) * 100)
         dSumAssetInc = dSumAssetInc + (CDbl(mCArray(i, GCOL.C_ASSET_INC)) * 100)
         dSumAssetDec = dSumAssetDec + (CDbl(mCArray(i, GCOL.C_ASSET_DEC)) * 100)
         dSumTotAsset = dSumTotAsset + (CDbl(mCArray(i, GCOL.C_TOT_ASSET)) * 100)
         dSumDeprecForward = dSumDeprecForward + (CDbl(mCArray(i, GCOL.C_DEPREC_FORWARD)) * 100)
         dSumDeprecValue = dSumDeprecValue + (CDbl(mCArray(i, GCOL.C_DEPREC_VALUE)) * 100)
         dSumDeprecSold = dSumDeprecSold + (CDbl(mCArray(i, GCOL.C_DEPREC_SOLD)) * 100)
         dSumDeprecAccr = dSumDeprecAccr + (CDbl(mCArray(i, GCOL.C_DEPREC_ACCR)) * 100)
         dSumAssetNet = dSumAssetNet + (CDbl(mCArray(i, GCOL.C_ASSET_NET)) * 100)
         sRemark = mCArray(i, GCOL.C_DEPREC_RATE)
         If mCArray(i, GCOL.C_REMARK) <> "" Then
              If sRemark <> "" Then sRemark = sRemark & " / "
              sRemark = sRemark & mCArray(i, GCOL.C_REMARK)
         End If
         
         strprint = "|" _
            & CStr(i) & "|" _
            & mCArray(i, GCOL.C_EQ_NO) & "|" _
            & mCArray(i, GCOL.C_EQ_USEFUL_LIFE) & "|" _
            & Format_Money(mCArray(i, GCOL.C_ASSET_BEF)) & "|" _
            & Format_Money(mCArray(i, GCOL.C_ASSET_INC)) & "|" _
            & Format_Money(mCArray(i, GCOL.C_ASSET_DEC)) & "|" _
            & Format_Money(mCArray(i, GCOL.C_TOT_ASSET)) & "|" _
            & Format_Money(mCArray(i, GCOL.C_DEPREC_FORWARD)) & "|" _
            & Format_Money(mCArray(i, GCOL.C_DEPREC_VALUE)) & "|" _
            & Format_Money(mCArray(i, GCOL.C_DEPREC_SOLD)) & "|" _
            & Format_Money(mCArray(i, GCOL.C_DEPREC_ACCR)) & "|" _
            & Format_Money(mCArray(i, GCOL.C_ASSET_NET)) & "|" _
            & mCArray(i, GCOL.C_RECEIPT_DATE) & "|" _
            & mCArray(i, GCOL.C_DISPOSAL_DATE) & "|" _
            & sRemark
            
            Call .AddTable_MAdj(DETAIL_FORMAT, strprint, pcol(), "")
            
            If CDbl(mCArray(i, GCOL.C_ASSET_DEC)) <> 0 Then
               iCntAssetDec = iCntAssetDec + 1
            End If
      Next i
      
      .FontBold = True
      strprint = "|||" _
         & "รวม" & "|" _
         & Format_Money(CStr(dSumAssetBef / 100)) & "|" _
         & Format_Money(CStr(dSumAssetInc / 100)) & "|" _
         & Format_Money(CStr(dSumAssetDec / 100)) & "|" _
         & Format_Money(CStr(dSumTotAsset / 100)) & "|" _
         & Format_Money(CStr(dSumDeprecForward / 100)) & "|" _
         & Format_Money(CStr(dSumDeprecValue / 100)) & "|" _
         & Format_Money(CStr(dSumDeprecSold / 100)) & "|" _
         & Format_Money(CStr(dSumDeprecAccr / 100)) & "|" _
         & Format_Money(CStr(dSumAssetNet / 100)) & "|" _
         & "||"
      Call .AddTable_MAdj(SUM_DETAIL_FORMAT, strprint, pcol(), "")

      .FontBold = False
      .TableBorder = tbNone
      strprint = "รวมครุภัณฑ์" & GetProductTypeDesc() & " " & Format_Number(CStr(mCArray.ItemCount), 0) & " - " & Format_Number(CStr(iCntAssetDec), 0) & " = " & Format_Number(CStr(mCArray.ItemCount - iCntAssetDec), 0) & "|"
      Call .AddTable_MAdj("<100|", strprint, pcol(), "")

        mblnLastRecord = True
        mblnPrintHeader = False
        
         .NewPage
        
        Call PrintDeprecFormular
            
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

Private Sub PrintDeprecFormular()
On Error GoTo ErrHandle

'   Set mRptDpFormular.clsReport_VSPrinter = frmPreview.mSVSP
   Call mRptDpFormular.PrintDeprecFormular(mblnPrintFormular, mvsp, mCArray2)

'   Dim i As Long
'   Dim strprint As String
'   Dim pcol() As Long
'
'   Dim sRateCode As String
'   Dim dblTextHieght As Double
'   Dim dblTmpLine As Double
'
'   C_HEAD_FILE_FORMAT = "^100|" & VSP_NEW_LINE
'   COLUMN_FORMAT = "^!0|^8|^!92;" & VSP_NEW_LINE
'   DETAIL_FORMAT = "^!0|^8|<!92;" & VSP_NEW_LINE
'
'   mblnPrintFormular = True
'   With mvsp
'
'      .FontName = G_FONTNAMEDETAIL
'      .FontSize = G_FONTSIZEDETAIL + 2
'      .FontBold = G_FONTBOLDDETAIL
'      .TableBorder = tbColumns
'      .FontBold = False
'
'      sRateCode = ""
'      For i = 1 To mCArray2.ItemCount
'            If sRateCode <> mCArray2(i, DCOL.C_RATE_CODE) Then
'              Call DrawLineHorizonSpecial(mvsp, pcol, DETAIL_FORMAT, 1, 3)
'               sRateCode = mCArray2(i, DCOL.C_RATE_CODE)
'            Else
'               sRateCode = ""
'            End If
'
'            strprint = "|" & sRateCode & "|" & mCArray2(i, DCOL.C_DESCRIPTION)
'            dblTextHieght = 0
'            Call CalTable(mvsp, pcol, DETAIL_FORMAT, strprint, dblTextHieght)
'            If i + 1 = mCArray2.ItemCount And (.currentY + (dblTextHieght * 4)) > (.PageHeight - _
'                    .MarginBottom) Then
'              Call DrawLineHorizonSpecial(mvsp, pcol, DETAIL_FORMAT, 1, 3)
'               .NewPage
'            End If
'
'            Call .AddTable_MAdj(DETAIL_FORMAT, strprint, pcol, "0|0|0.96")
'
'            sRateCode = mCArray2(i, DCOL.C_RATE_CODE)
'            dblTmpLine = .currentY
'
'      Next i
'
'      .currentY = dblTmpLine
'      Call DrawLineHorizonSpecial(mvsp, pcol, DETAIL_FORMAT, 1, 3)
'
'   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDeprecFormular")
   Err.Raise gErrhandler.LastErrNo, "PrintDeprecFormular", gErrhandler.LastErrMsg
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
   
        If Not mblnPrintFormular Then
            .CancelPrintFile = .SaveFile And IIf(.CurrentPage > 1, True, False) And IIf(mblnPrintHeader = False, False, True)
        Else
            .CancelPrintFile = .SaveFile And IIf(.CurrentPage > 1, True, False)
        End If
        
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
      
      .FontSize = G_FONTSIZETOP - 4
      .FontBold = False
      Call .FreeLine
      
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
         strTmp = strTmp & "รหัสประเภทครุภัณฑ์ " & mParam("TYPE_CODE_FR") & " : " & mParam("TYPE_NAME_FR") & IIf(mParam("TYPE_CODE_TO") <> mParam("TYPE_CODE_FR"), " ถึง " & mParam("TYPE_CODE_TO") & " : " & mParam("TYPE_NAME_TO"), "")
         blnHaveData = True
      End If
      
      If mParam("PRODUCT_NO") <> "" Then
         strTmp = strTmp & IIf(blnHaveData, ", ", "")
         strTmp = strTmp & "หมายเลขครุภัณฑ์ : " & mParam("PRODUCT_NO")
         blnHaveData = True
      End If
      
      If mParam("REC_DATE_FR") <> "" Then
         strTmp = strTmp & IIf(blnHaveData, ", ", "")
         'strTmp = strTmp & "วันที่ตรวจรับ : " & UserDateToThai(mParam("REC_DATE_FR")) & IIf(mParam("REC_DATE_TO") <> mParam("REC_DATE_FR"), " ถึง " & UserDateToThai(mParam("REC_DATE_TO")), "")
         strTmp = strTmp & "วันที่ตรวจรับ : " & UserDateToThai(mParam("REC_DATE_FR")) & " ถึง " & UserDateToThai(mParam("REC_DATE_TO"))
         blnHaveData = True
      End If
      
      If mParam("DIS_DATE_FR") <> "" Then
         strTmp = strTmp & IIf(blnHaveData, ", ", "")
         'strTmp = strTmp & "วันที่จำหน่าย : " & UserDateToThai(mParam("DIS_DATE_FR")) & IIf(mParam("DIS_DATE_TO") <> mParam("DIS_DATE_FR"), " ถึง " & UserDateToThai(mParam("DIS_DATE_TO")), "")
         strTmp = strTmp & "วันที่จำหน่าย : " & UserDateToThai(mParam("DIS_DATE_FR")) & " ถึง " & UserDateToThai(mParam("DIS_DATE_TO"))
         blnHaveData = True
      End If
      
      If mParam("ASSET_ID") <> "" Then
         strTmp = strTmp & IIf(blnHaveData, ", ", "")
         strTmp = strTmp & "รหัสครุภัณฑ์ " & mParam("ASSET_CODE") & " : " & mParam("ASSET_NAME")
         blnHaveData = True
      End If
      
      strTmp = strTmp & "|" & VSP_NEW_LINE

      If Not mblnLastRecord Then
          Call .AddTable("<100|" & VSP_NEW_LINE, "", strTmp, pcol())
          Call PrintHeader
      Else
            Call PrintHeaderFormular
      End If
      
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
  
   Call DrawLineHorizonSpecial(mvsp, pcol(), COLUMN_FORMAT, 1, 16)
   strprint = "|ลำดับ|หมายเลข|อายุ|ทรัพย์สินยกมา|ทรัพย์สินเพิ่ม|ทรัพย์สินลด|รวมทรัพย์สิน|ค่าเสื่อมราคา|ค่าเสื่อมราคา|ค่าเสื่อมราคา|ค่าเสื่อมราคา|ทรัพย์สินสุทธิ|วันที่ได้มา|วันที่จำหน่าย|บัญชีอัตรา"
   Call .AddTable_MAdj(COLUMN_FORMAT, strprint, pcol(), "")
   
   If mParam("MONTH_FR") <> "" Then
      sColTmp1 = "ระหว่างเดือน"
      sColTmp2 = "เดือน " & ShortMonthTH(mParam("MONTH_FR")) & IIf(mParam("MONTH_TO") <> mParam("MONTH_FR"), "-" & ShortMonthTH(mParam("MONTH_TO")), "")
   Else
      sColTmp1 = "ระหว่างปี"
      sColTmp2 = "ปี " & mParam("BUDGET_YEAR")
   End If
   
   strprint = "|ที่|ครุภัณฑ์|การ|" & mFirstDate & "|" & sColTmp1 & "|" & sColTmp1 & "|ณ|ยกมา|" & sColTmp2 & "|สะสมลดลง|สะสม ณ|ณ|||ค่าเสื่อม/"
   Call .AddTable_MAdj(COLUMN_FORMAT, strprint, pcol(), "")
   strprint = "|||ใช้งาน||||" & mEndDate & "|" & mFirstDate & "||จากการขาย|" & mEndDate & "|" & mEndDate & "|||หมายเหตุ"
   Call .AddTable_MAdj(COLUMN_FORMAT, strprint, pcol(), "")

   Call DrawLineHorizonSpecial(mvsp, pcol(), COLUMN_FORMAT, 1, 16)

   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeaderFormular()
On Error GoTo ErrHandle

   Call mRptDpFormular.PrintHeaderFormular(mvsp)

'   Dim pcol() As Long
'   Dim tbdTemp As TableBorderSettings
'   Dim strprint  As String
'   Dim sTableHead As String
'   Dim i As Long
'
'   C_HEAD_FILE_FORMAT = "^100|" & VSP_NEW_LINE
'   COLUMN_FORMAT = "^!0|^8|^!92" & VSP_NEW_LINE
'   DETAIL_FORMAT = "^!0|^8|<!92" & VSP_NEW_LINE
'
'   With mvsp
'        .FontName = G_FONTNAMEHEADER
'        .FontSize = G_FONTSIZEHEADER + 2
'        .FontBold = False
'        tbdTemp = .TableBorder
'        .TableBorder = tbNone
'
'        strprint = "การคิดค่าเสื่อมราคาสินทรัพย์|"
'        Call .AddTable_MAdj("<100|", strprint, pcol(), "")
'
'        .FontBold = True
'        .TableBorder = tbAll
'
'        strprint = "|รหัสบัญชี" & vbCrLf & "อัตราค่าเสื่อม" & "|วิธีการคิดค่าเสื่อมราคาสินทรัพย์"
'        Call .AddTable_MAdj(COLUMN_FORMAT, strprint, pcol(), "")
'
'   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderFormular")
   Err.Raise gErrhandler.LastErrNo, "PrintHeaderFormular", gErrhandler.LastErrMsg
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
