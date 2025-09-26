VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSF301"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements clsReport
Private Const MODULE_NAME As String = "clsRptEMSF301"
Private Const REPORT_NAME As String = "ค่าเครื่องจักรกล ของกรมทางหลวง"
Private Const REPORT_NAME2 As String = "แผนงาน ผลงานการบริการหล่อลื่นเครื่องจักรกล"

Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mStrNow As String
Private mCArrReport As CGrdArray

Private mStrPrint As String
Private mStrFormat As String
Private mCol() As Long

Private mLineDiff As Double
Private mPrintArea As Double
Private mStartYofHeader As Double 'Y position begin of header
Private mStartYofHeader2 As Double
Private mLastYofPage As Double 'Y position after print record each page
Private mblPrintLeftLine As Boolean

Private mBudgetEquipTypeDesc As String

Private Const DATE_RANGE1 = "1 - 8"
Private Const DATE_RANGE2 = "9 - 16"
Private Const DATE_RANGE3 = "17 - 24"
Private Const DATE_RANGE4 = "25 - 31"

Private mlngMaxDate As Long

Private Const CONST_COL_COUNT = 50
Private Const CONST_NO = 0
Private Const CONST_DOH_NO = 1
Private Const CONST_METER_DEFINE = 2
'Private Const CONST_METER_ACTUAL_TD = 3
Private Const CONST_METER_ACTUAL_T = 3
Private Const CONST_SERVICE_CODE = 4
Private Const CONST_ORG_CODE_SCODE_OWNER = 5

Private Const CONST_TD00 = 5
Private Const CONST_TD01 = CONST_TD00 + 1
Private Const CONST_TD02 = CONST_TD00 + 2
Private Const CONST_TD03 = CONST_TD00 + 3
Private Const CONST_TD04 = CONST_TD00 + 4
Private Const CONST_TD05 = CONST_TD00 + 5
Private Const CONST_TD06 = CONST_TD00 + 6
Private Const CONST_TD07 = CONST_TD00 + 7
Private Const CONST_TD08 = CONST_TD00 + 8
Private Const CONST_TD09 = CONST_TD00 + 9
Private Const CONST_TD10 = CONST_TD00 + 10
Private Const CONST_TD11 = CONST_TD00 + 11
Private Const CONST_TD12 = CONST_TD00 + 12
Private Const CONST_TD13 = CONST_TD00 + 13
Private Const CONST_TD14 = CONST_TD00 + 14
Private Const CONST_TD15 = CONST_TD00 + 15
Private Const CONST_TD16 = CONST_TD00 + 16
Private Const CONST_TD17 = CONST_TD00 + 17
Private Const CONST_TD18 = CONST_TD00 + 18
Private Const CONST_TD19 = CONST_TD00 + 19
Private Const CONST_TD20 = CONST_TD00 + 20
Private Const CONST_TD21 = CONST_TD00 + 21
Private Const CONST_TD22 = CONST_TD00 + 22
Private Const CONST_TD23 = CONST_TD00 + 23
Private Const CONST_TD24 = CONST_TD00 + 24
Private Const CONST_TD25 = CONST_TD00 + 25
Private Const CONST_TD26 = CONST_TD00 + 26
Private Const CONST_TD27 = CONST_TD00 + 27
Private Const CONST_TD28 = CONST_TD00 + 28
Private Const CONST_TD29 = CONST_TD00 + 29
Private Const CONST_TD30 = CONST_TD00 + 30
Private Const CONST_TD31 = CONST_TD00 + 31


Private Const CONST_SERVICE_TH_NAME = 37
Private Const CONST_MODEL_CODE = 38
Private Const CONST_LUBRICATE_CYCLE = 39
Private Const CONST_OBSTACLE = 40

Private Const CONST_CREATE_USER = 41
Private Const CONST_CREATE_DATE = 42
Private Const CONST_UPDATE_USER = 43
Private Const CONST_UPDATE_DATE = 44
Private Const CONST_DOH_ID = 45
Private Const CONST_SERVICE_TABLE_ID = 46
Private Const CONST_METER_LAST_DATE = 47
Private Const CONST_ORG_PRV_OPERATE = 48
Private Const CONST_T31 = 49

Private Const CONST_FORMAT_REPORT_HEADER = "<30|^40|>30" & VSP_NEW_LINE
Private Const CONST_FORMAT_DETAIL_RANGE4_31 = "  ^!4|^!14|>!7|^!6|>!7 |>!7 |>!7 |>!7 |>!7|>!7|>!7|^!8|^!12" & VSP_NEW_LINE '13 col
Private Const CONST_FORMAT_DETAIL_RANGE4_30 = "  ^!4|^!14|>!7|^!6|>!8 |>!8 |>!8 |>!8 |>!8|>!8    |^!9|^!12" & VSP_NEW_LINE '12 col
Private Const CONST_FORMAT_DETAIL_RANGE4_29 = "  ^!4|^!14|>!7|^!6|>!9 |>!9 |>!9 |>!9 |>!9        |^!9|^!15" & VSP_NEW_LINE '11 col
Private Const CONST_FORMAT_DETAIL_RANGE4_28 = "  ^!4|^!14|>!7|^!6|>!10|>!10|>!10|>!10            |^!9|^!20" & VSP_NEW_LINE '10 col
Private Const CONST_FORMAT_FOOTER_FIX_RANGE4_31 = "<!38               |^!21          |^!21       |^!20" & VSP_NEW_LINE
Private Const CONST_FORMAT_FOOTER_FIX_RANGE4_30 = "<!47                    |^!16     |^!16       |^!21" & VSP_NEW_LINE
Private Const CONST_FORMAT_FOOTER_FIX_RANGE4_29 = "<!40               |^!18     |^!18            |^!24" & VSP_NEW_LINE
Private Const CONST_FORMAT_FOOTER_FIX_RANGE4_28 = "<!31          |^!20     |^!20                 |^!29" & VSP_NEW_LINE


Private Const CONST_FORMAT_DETAIL_RANGE123 = "^!4|^!10|>!7|^!6|>!7|>!7|>!7|>!7|>!7|>!7|>!7|>!7|^!8|^!9" & VSP_NEW_LINE '14 col
Private Const CONST_FORMAT_FOOTER_FIX_RANGE123 = "<!41                |^!21       |^!21       |^!17" & VSP_NEW_LINE
Private Const CONST_FORMAT_TABLE_HEADER_RANGE4_31 = " ^!4|^!14|^!7|^!6|^!49                       |^!8|^!12" & VSP_NEW_LINE '7 cols
Private Const CONST_FORMAT_TABLE_HEADER2_RANGE4_31 = "^!4|^!14|^!7|^!6|^!7|^!7|^!7|^!7|^!7|^!7|^!7|^!8|^!12" & VSP_NEW_LINE '13 cols
Private Const CONST_FORMAT_TABLE_HEADER_RANGE4_30 = " ^!4|^!14|^!7|^!6|^!48                       |^!9|^!12" & VSP_NEW_LINE '7 cols
Private Const CONST_FORMAT_TABLE_HEADER2_RANGE4_30 = "^!4|^!14|^!7|^!6|^!8|^!8|^!8|^!8|^!8|^!8    |^!9|^!12" & VSP_NEW_LINE '12 cols
Private Const CONST_FORMAT_TABLE_HEADER_RANGE4_29 = " ^!4|^!14|^!7|^!6|^!45                       |^!9|^!15" & VSP_NEW_LINE '7 cols
Private Const CONST_FORMAT_TABLE_HEADER2_RANGE4_29 = "^!4|^!14|^!7|^!6|^!9|^!9|^!9|^!9|^!9        |^!9|^!15" & VSP_NEW_LINE '11 cols
Private Const CONST_FORMAT_TABLE_HEADER_RANGE4_28 = " ^!4|^!14|^!7|^!6|^!40                       |^!9|^!20" & VSP_NEW_LINE '7 cols
Private Const CONST_FORMAT_TABLE_HEADER2_RANGE4_28 = "^!4|^!14|^!7|^!6|^!10|^!10|^!10|^!10        |^!9|^!20" & VSP_NEW_LINE '13 cols

Private Const CONST_FORMAT_TABLE_HEADER_RANGE123 = " ^!4|^!10|^!7|^!6|^!56                           |^!8|^!9" & VSP_NEW_LINE '7 cols
Private Const CONST_FORMAT_TABLE_HEADER2_RANGE123 = "^!4|^!10|^!7|^!6|^!7|^!7|^!7|^!7|^!7|^!7|^!7|^!7|^!8|^!9" & VSP_NEW_LINE '14 cols

Private Const CONST_FIX_HEIGHT = 1670

Private Sub Class_Initialize()
On Error GoTo ErrHandle
   
   mblnPrintHeader = True
   
   mblnNewPage = True
   mStrNow = Left$(GetServerUserDate(True), 16)
   
   mLineDiff = 324
   
   If gCurrBudgetEquipType = gBudgetEquipType.Gov_Code Then
      mBudgetEquipTypeDesc = gBudgetEquipType.Gov_Desc
   ElseIf gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then
      mBudgetEquipTypeDesc = gBudgetEquipType.NonGov_Desc
   End If
   
   Set mCArrReport = New CGrdArray
   mCArrReport.init (CONST_COL_COUNT)
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle

   Call ClearParam
   Set mCArrReport = Nothing
   Exit Sub
   
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
    err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
End Sub


Private Property Let clsReport_CGridArrayIndex(RHS As Long)

End Property

Private Property Set clsReport_VSPrinter(RHS As SVSP)
On Error GoTo ErrHandle
   Set mVSP = RHS
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_VSPrinter")
   err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_VSPrinter", gErrhandler.LastErrMsg
End Property

Private Property Set clsReport_CGridArray(RHS As CGrdArray)
End Property

Private Sub clsReport_AddParam(ByVal Item As Variant, ByVal Key As String)
On Error GoTo ErrHandle
    Call mParam.Add(Item, Key)
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "clsReport_AddParam")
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

Private Function clsReport_ExcelPrint(errcode As Long) As Boolean
End Function

Private Function clsReport_Previews(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Previews = Previews(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg

End Function

Private Function clsReport_Prints(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Prints = Prints(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg

End Function






Private Function Previews(errcode As Long) As Boolean
On Error GoTo ErrHandle
   Previews = Operate(True, errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Private Function Prints(errcode As Long) As Boolean
On Error GoTo ErrHandle
   Prints = Operate(False, errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg

End Function

Private Function GetData(errcode As Long) As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim j As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim pData() As String
   Dim strTempD As String
   Dim strTempT As String
   Dim lngCount As Long

   GetData = False
   
   strServiceName = "E3_GetPlan"
   
   mCArrReport.Clear
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, lngSin, "YEAR_MONTH", mParam("YEAR_MONTH")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "PLAN_ORG_ID", mParam("PLAN_ORG_ID")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "SP_ID", mParam("SP_ID")) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSASc, lngSout, lngRetCode, , True) Then GoTo BEFORE_EXIT
   
   lngCount = val(gSASc.SASDGetValue(lngSout, "RECORD_COUNT"))
   ReDim pData(CONST_COL_COUNT - 1) As String
   
   
   For i = 1 To lngCount
   
      lngRow = i - 1

      pData(CONST_NO) = CStr(i)
      pData(CONST_DOH_NO) = Format_Machine(SASDGetValue_Array(gSASc, lngSout, "DOH_NO", lngRow), True)
      pData(CONST_METER_DEFINE) = SASDGetValue_Array(gSASc, lngSout, "METER_DEFINE_T", lngRow)
      strTempD = SASDGetValue_Array(gSASc, lngSout, "METER_ACTUAL_D", lngRow)
      strTempT = SASDGetValue_Array(gSASc, lngSout, "METER_ACTUAL_T", lngRow)
      pData(CONST_METER_ACTUAL_T) = FormatMeter(strTempT, strTempD)
      
      pData(CONST_SERVICE_CODE) = SASDGetValue_Array(gSASc, lngSout, "SERVICE_CODE", lngRow)
      pData(CONST_ORG_CODE_SCODE_OWNER) = Format_OrgAddress(SASDGetValue_Array(gSASc, lngSout, "ORG_CODE_SCODE_OWNER", lngRow), True)
      
      For j = 1 To 31
         
         strTempD = SASDGetValue_Array(gSASc, lngSout, "D" & Format$(CStr(j), "00"), lngRow)
         strTempT = SASDGetValue_Array(gSASc, lngSout, "T" & Format$(CStr(j), "00"), lngRow)
         pData(CONST_TD00 + j) = FormatMeter(strTempT, strTempD)
         
      Next j
      
      pData(CONST_SERVICE_TH_NAME) = SASDGetValue_Array(gSASc, lngSout, "SERVICE_TH_NAME", lngRow)
      pData(CONST_OBSTACLE) = SASDGetValue_Array(gSASc, lngSout, "OBSTACLE", lngRow)
      
      pData(CONST_LUBRICATE_CYCLE) = SASDGetValue_Array(gSASc, lngSout, "LUBRICATE_CYCLE", lngRow)
      pData(CONST_MODEL_CODE) = SASDGetValue_Array(gSASc, lngSout, "MODEL_CODE", lngRow)
      
      
      pData(CONST_DOH_ID) = SASDGetValue_Array(gSASc, lngSout, "DOH_ID", lngRow)
      pData(CONST_CREATE_USER) = SASDGetValue_Array(gSASc, lngSout, "CREATE_USER", lngRow)
      pData(CONST_CREATE_DATE) = SASDGetValue_Array(gSASc, lngSout, "CREATE_DATE", lngRow)
      pData(CONST_UPDATE_USER) = SASDGetValue_Array(gSASc, lngSout, "UPDATE_USER", lngRow)
      pData(CONST_UPDATE_DATE) = SASDGetValue_Array(gSASc, lngSout, "UPDATE_DATE", lngRow)
      
      pData(CONST_SERVICE_TABLE_ID) = SASDGetValue_Array(gSASc, lngSout, "SERVICE_TABLE_ID", lngRow)
      pData(CONST_METER_LAST_DATE) = SASDGetValue_Array(gSASc, lngSout, "METER_LAST_DATE", lngRow)
      pData(CONST_ORG_PRV_OPERATE) = SASDGetValue_Array(gSASc, lngSout, "ORG_PRV_OPERATE", lngRow)
      pData(CONST_T31) = SASDGetValue_Array(gSASc, lngSout, "T31", lngRow)

      If Not mCArrReport.Add(pData) Then
         GoTo BEFORE_EXIT
      End If
      
   Next i
   
   
   
   GetData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Function Operate(blnPreview As Boolean, errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim strFormat As String
Dim strprint As String
Dim startYRemark As Double



   Operate = False
   
   If Not GetData(errcode) Then GoTo BEFORE_EXIT
   
   
   mlngMaxDate = GetMaxDay(Right$(mParam("YEAR_MONTH"), 2), Left$(mParam("YEAR_MONTH"), 4))
   
   
   
   
With mVSP

   .Orientation = orLandscape
   .MarginLeft = G_MARGINLEFT
   .MarginRight = G_MARGINRIGHT
   .MarginTop = G_MARGINTOP
   .MarginBottom = G_MARGINBOTTOM
   .newlineSymbol = VSP_NEW_LINE
   .TableSep = VSP_TABLE_SEP
   mPrintArea = .PageWidth - .MarginLeft - .MarginRight
   
   .StartDoc (True)
   
   .FontName = G_FONTNAMEDETAIL
   .FontSize = 12 'G_FONTSIZEDETAIL
   .FontBold = G_FONTBOLDDETAIL
   
   If mParam("PRINT_DATE") = DATE_RANGE4 Then
      If mlngMaxDate = 28 Then
         strFormat = CONST_FORMAT_DETAIL_RANGE4_28
      ElseIf mlngMaxDate = 29 Then
         strFormat = CONST_FORMAT_DETAIL_RANGE4_29
      ElseIf mlngMaxDate = 30 Then
         strFormat = CONST_FORMAT_DETAIL_RANGE4_30
      ElseIf mlngMaxDate = 31 Then
         strFormat = CONST_FORMAT_DETAIL_RANGE4_31
      End If
      
   Else
      strFormat = CONST_FORMAT_DETAIL_RANGE123 '14 col
   End If
   
   
   mblPrintLeftLine = True
   
   For i = 1 To mCArrReport.ItemCount
      
      
      strprint = mCArrReport(i, CONST_NO) & "|" & _
                mCArrReport(i, CONST_DOH_NO) & "|" & _
                mCArrReport(i, CONST_METER_DEFINE) & _
                IIf(Len(mCArrReport(i, CONST_METER_ACTUAL_T)) > 0, "/", "") & mCArrReport(i, CONST_METER_ACTUAL_T) & "|" & _
                mCArrReport(i, CONST_SERVICE_CODE) & "|"
      If mParam("PRINT_DATE") = DATE_RANGE1 Then
         strprint = strprint & mCArrReport(i, CONST_TD01) & "|" & _
                  mCArrReport(i, CONST_TD02) & "|" & _
                  mCArrReport(i, CONST_TD03) & "|" & _
                  mCArrReport(i, CONST_TD04) & "|" & _
                  mCArrReport(i, CONST_TD05) & "|" & _
                  mCArrReport(i, CONST_TD06) & "|" & _
                  mCArrReport(i, CONST_TD07) & "|" & _
                  mCArrReport(i, CONST_TD08) & "|"
      ElseIf mParam("PRINT_DATE") = DATE_RANGE2 Then
         strprint = strprint & mCArrReport(i, CONST_TD09) & "|" & _
                  mCArrReport(i, CONST_TD10) & "|" & _
                  mCArrReport(i, CONST_TD11) & "|" & _
                  mCArrReport(i, CONST_TD12) & "|" & _
                  mCArrReport(i, CONST_TD13) & "|" & _
                  mCArrReport(i, CONST_TD14) & "|" & _
                  mCArrReport(i, CONST_TD15) & "|" & _
                  mCArrReport(i, CONST_TD16) & "|"
      ElseIf mParam("PRINT_DATE") = DATE_RANGE3 Then
         strprint = strprint & mCArrReport(i, CONST_TD17) & "|" & _
                  mCArrReport(i, CONST_TD18) & "|" & _
                  mCArrReport(i, CONST_TD19) & "|" & _
                  mCArrReport(i, CONST_TD20) & "|" & _
                  mCArrReport(i, CONST_TD21) & "|" & _
                  mCArrReport(i, CONST_TD22) & "|" & _
                  mCArrReport(i, CONST_TD23) & "|" & _
                  mCArrReport(i, CONST_TD24) & "|"
      ElseIf mParam("PRINT_DATE") = DATE_RANGE4 Then
         strprint = strprint & mCArrReport(i, CONST_TD25) & "|" & _
                  mCArrReport(i, CONST_TD26) & "|" & _
                  mCArrReport(i, CONST_TD27) & "|"
         If mlngMaxDate >= 28 Then
            strprint = strprint & mCArrReport(i, CONST_TD28) & "|"
         End If
         If mlngMaxDate >= 29 Then
            strprint = strprint & mCArrReport(i, CONST_TD29) & "|"
         End If
         If mlngMaxDate >= 30 Then
            strprint = strprint & mCArrReport(i, CONST_TD30) & "|"
         End If
         If mlngMaxDate >= 31 Then
            strprint = strprint & mCArrReport(i, CONST_TD31) & "|"
         End If
      End If
      
      If Len(mCArrReport(i, CONST_SERVICE_TH_NAME)) > 0 Then
         strprint = strprint & mCArrReport(i, CONST_SERVICE_TH_NAME) & "|" & _
                    mCArrReport(i, CONST_OBSTACLE) & VSP_NEW_LINE
      Else
         strprint = strprint & "|" & _
                    mCArrReport(i, CONST_OBSTACLE) & VSP_NEW_LINE
      End If
      

      Call .AddTable(strFormat, "", strprint, mCol)
      
      mLastYofPage = .currentY
      
   Next i
   
      
   .currentY = .currentY + (mLineDiff / 2)
   
   'Height of remark from  /* to */  = 1980 twips
   If .currentY + CONST_FIX_HEIGHT > .PageHeight - .MarginBottom Then 'Check have space for print remark
      Call .NewPage
   End If
   .currentY = .PageHeight - .MarginBottom - CONST_FIX_HEIGHT
   startYRemark = .currentY
   
   mblPrintLeftLine = False
   
   Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginLeft, .currentY) 'top line  of remark
   
   '/* draw line column of last page */
   If mParam("PRINT_DATE") = DATE_RANGE4 Then
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 1, mStartYofHeader, .currentY)
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 2, mStartYofHeader, .currentY)
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 3, mStartYofHeader, .currentY)
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 4, mStartYofHeader, .currentY)
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 5, mStartYofHeader2, .currentY)
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 6, mStartYofHeader2, .currentY)
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 7, mStartYofHeader2, .currentY)
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 8, mStartYofHeader2, .currentY)
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 9, mStartYofHeader2, .currentY)
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 10, mStartYofHeader2, .currentY)
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 11, mStartYofHeader2, .currentY)
      If mlngMaxDate > 28 Then
         Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 12, mStartYofHeader2, .currentY)
      End If
      If mlngMaxDate > 29 Then
         Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 13, mStartYofHeader, .currentY)
      End If
      If mlngMaxDate > 30 Then
         Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 14, mStartYofHeader, .currentY)
      End If
   Else
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 1, mStartYofHeader, .currentY)
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 2, mStartYofHeader, .currentY)
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 3, mStartYofHeader, .currentY)
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 4, mStartYofHeader, .currentY)
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 5, mStartYofHeader2, .currentY)
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 6, mStartYofHeader2, .currentY)
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 7, mStartYofHeader2, .currentY)
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 8, mStartYofHeader2, .currentY)
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 9, mStartYofHeader2, .currentY)
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 10, mStartYofHeader2, .currentY)
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 11, mStartYofHeader2, .currentY)
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 12, mStartYofHeader2, .currentY)
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 13, mStartYofHeader, .currentY)
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 14, mStartYofHeader, .currentY)
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 15, mStartYofHeader, .currentY)
   End If
   
   
   .FontName = G_FONTNAMEBOTTOM
   .FontSize = G_FONTSIZEBOTTOM
   .FontBold = G_FONTBOLDBOTTOM
   
   
   '============== Start Fix Position ======================
   If mParam("PRINT_DATE") = DATE_RANGE4 Then
      If mlngMaxDate = 28 Then
         strFormat = CONST_FORMAT_FOOTER_FIX_RANGE4_28
      ElseIf mlngMaxDate = 29 Then
         strFormat = CONST_FORMAT_FOOTER_FIX_RANGE4_29
      ElseIf mlngMaxDate = 30 Then
         strFormat = CONST_FORMAT_FOOTER_FIX_RANGE4_30
      ElseIf mlngMaxDate = 31 Then
         strFormat = CONST_FORMAT_FOOTER_FIX_RANGE4_31
      End If
   Else
      strFormat = CONST_FORMAT_FOOTER_FIX_RANGE123
   End If
   
   '/*
   
   
   strprint = "หมายเหตุ|||" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   strprint = "|(" & String$(45, ".") & ")|(" & String$(43, ".") & ")|(" & String$(40, ".") & ")" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   strprint = "|ผู้ทำรายงาน|ผู้อนุมัติแผน|ผู้ประเมิน" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   strprint = "|วันที่.....เดือน..........พ.ศ.....|วันที่.....เดือน..........พ.ศ.....|วันที่.....เดือน..........พ.ศ....." & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
'   strPrint = "|||;"
'   Call .AddTable(strFormat, "", strPrint, mCol)
   
   Call .DrawLine(.MarginLeft, startYRemark, .MarginLeft, .currentY)      'left line  of remark
   Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginLeft, .currentY) 'bottom line  of remark
   '*/
      
   .EndDoc
   
   Call PrintOverlayPageNo(mVSP)
End With
   
   Operate = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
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
    err.Raise gErrhandler.LastErrNo, "ClearParam", gErrhandler.LastErrMsg
End Sub


Private Sub mVSP_EndPage()
On Error GoTo ErrHandle
Dim strFormat As String

'/* Print Left Line of Auto new page
With mVSP
   If mblPrintLeftLine = True Then
      Call DrawLineVerticalSpecial(mVSP, mCol, "<1|<99" & VSP_NEW_LINE, 1, mStartYofHeader, mLastYofPage) 'left line  of header ,data
   End If
End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle
Dim strFormat As String
Dim strprint As String
Dim LastY As Double

   If Not mblnNewPage Then GoTo BEFORE_EXIT
   
With mVSP
   .FontName = G_FONTNAMETOP
   .FontSize = G_FONTSIZETOP
   .FontBold = G_FONTBOLDTOP
   
   LastY = .currentY
   
   strFormat = CONST_FORMAT_REPORT_HEADER
   strprint = "|" & mBudgetEquipTypeDesc & REPORT_NAME & "|"
   Call .AddTable(strFormat, "", strprint, mCol)
   
'   .FontName = G_FONTNAMEPAGEDATE
'   .FontSize = G_FONTSIZEPAGEDATE
'   .FontBold = G_FONTBOLDPAGEDATE
'   .currentY = lastY
'   strPrint = "||" & "หน้าที่" & space$(1) & .CurrentPage
'   Call .AddTable(strFormat, "", strPrint, mCol)
   
   
   LastY = .currentY
   
   .FontName = G_FONTNAMETOP
   .FontSize = G_FONTSIZETOP
   .FontBold = G_FONTBOLDTOP
   strprint = "|" & REPORT_NAME2 & "|"
   Call .AddTable(strFormat, "", strprint, mCol)
   
   .FontName = G_FONTNAMEPAGEDATE
   .FontSize = G_FONTSIZEPAGEDATE
   .FontBold = G_FONTBOLDPAGEDATE
   .currentY = LastY
   strprint = "||" & "วันที่พิมพ์ :" & space$(1) & mStrNow
   Call .AddTable(strFormat, "", strprint, mCol)
   
      
   LastY = .currentY
   
   .FontName = G_FONTNAMETOP
   .FontSize = G_FONTSIZETOP
   .FontBold = G_FONTBOLDTOP
   strprint = "|" & "วันที่" & space$(1) & mParam("PRINT_DATE") & space$(1) & mParam("PRINT_MONTH") & space$(1) & "พ.ศ." & space$(1) & mParam("PRINT_YEAR") & "|"
   Call .AddTable(strFormat, "", strprint, mCol)
   
   .FontName = G_FONTNAMEPAGEDATE
   .FontSize = G_FONTSIZEPAGEDATE
   .FontBold = G_FONTBOLDPAGEDATE
   .currentY = LastY
   strprint = "ศูนย์เครื่องจักรกล" & space$(1) & mParam("ORG_CODE") & ":" & space$(2) & mParam("ORG_NAME") & "||"
   Call .AddTable(strFormat, "", strprint, mCol)
   
   .currentY = .currentY + 100
   
        
   Call PrintHeader
   
   
   .FontName = G_FONTNAMEDETAIL
   .FontSize = 12 'G_FONTSIZEDETAIL
   .FontBold = G_FONTBOLDDETAIL
   
End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub




Private Sub PrintHeader()
On Error GoTo ErrHandle

   If Not mblnPrintHeader Then GoTo BEFORE_EXIT

With mVSP
   
   .FontName = G_FONTNAMEHEADER
   .FontSize = 12 'G_FONTSIZEHEADER
   .FontBold = G_FONTBOLDHEADER
   
   mStartYofHeader = .currentY

   Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY) 'top line of header
   
   
   If mParam("PRINT_DATE") = DATE_RANGE4 Then
      If mlngMaxDate = 28 Then
         mStrFormat = CONST_FORMAT_TABLE_HEADER_RANGE4_28
      ElseIf mlngMaxDate = 29 Then
         mStrFormat = CONST_FORMAT_TABLE_HEADER_RANGE4_29
      ElseIf mlngMaxDate = 30 Then
         mStrFormat = CONST_FORMAT_TABLE_HEADER_RANGE4_30
      ElseIf mlngMaxDate = 31 Then
         mStrFormat = CONST_FORMAT_TABLE_HEADER_RANGE4_31
      End If
      
   Else
      mStrFormat = CONST_FORMAT_TABLE_HEADER_RANGE123
   End If
   
   
   

   mStrPrint = "ลำดับ|หมายเลขเครื่องจักร|กำหนดบริการ|รหัสบริการ|มิเตอร์ กม./ชม. หรือ วัน|หน่วยบริการ|อุปสรรค" & VSP_NEW_LINE
   Call .AddTable(mStrFormat, "", mStrPrint, mCol)
  
   mStartYofHeader2 = .currentY
   
   If mParam("PRINT_DATE") = DATE_RANGE1 Then
      mStrFormat = CONST_FORMAT_TABLE_HEADER2_RANGE123
      Call DrawLineHorizonSpecial(mVSP, mCol, mStrFormat, 5, 12)
      mStrPrint = "ที่|ยานพาหนะ|/ทำจริง|รหัสระบบ|1|2|3|4|5|6|7|8||" & VSP_NEW_LINE
      
   ElseIf mParam("PRINT_DATE") = DATE_RANGE2 Then
      mStrFormat = CONST_FORMAT_TABLE_HEADER2_RANGE123
      Call DrawLineHorizonSpecial(mVSP, mCol, mStrFormat, 5, 12)
      mStrPrint = "ที่|ยานพาหนะ|/ทำจริง|รหัสระบบ|9|10|11|12|13|14|15|16||" & VSP_NEW_LINE
      
   ElseIf mParam("PRINT_DATE") = DATE_RANGE3 Then
      mStrFormat = CONST_FORMAT_TABLE_HEADER2_RANGE123
      Call DrawLineHorizonSpecial(mVSP, mCol, mStrFormat, 5, 12)
      mStrPrint = "ที่|ยานพาหนะ|/ทำจริง|รหัสระบบ|17|18|19|20|21|22|23|24||" & VSP_NEW_LINE
      
   ElseIf mParam("PRINT_DATE") = DATE_RANGE4 Then
   
      If mlngMaxDate = 28 Then
         mStrFormat = CONST_FORMAT_TABLE_HEADER2_RANGE4_28
         Call DrawLineHorizonSpecial(mVSP, mCol, mStrFormat, 5, 8)
         mStrPrint = "ที่|ยานพาหนะ|/ทำจริง|รหัสระบบ|25|26|27|28||" & VSP_NEW_LINE
      ElseIf mlngMaxDate = 29 Then
         mStrFormat = CONST_FORMAT_TABLE_HEADER2_RANGE4_29
         Call DrawLineHorizonSpecial(mVSP, mCol, mStrFormat, 5, 9)
         mStrPrint = "ที่|ยานพาหนะ|/ทำจริง|รหัสระบบ|25|26|27|28|29||" & VSP_NEW_LINE
      ElseIf mlngMaxDate = 30 Then
         mStrFormat = CONST_FORMAT_TABLE_HEADER2_RANGE4_30
         Call DrawLineHorizonSpecial(mVSP, mCol, mStrFormat, 5, 10)
         mStrPrint = "ที่|ยานพาหนะ|/ทำจริง|รหัสระบบ|25|26|27|28|29|30||" & VSP_NEW_LINE
      ElseIf mlngMaxDate = 31 Then
         mStrFormat = CONST_FORMAT_TABLE_HEADER2_RANGE4_31
         Call DrawLineHorizonSpecial(mVSP, mCol, mStrFormat, 5, 11)
         mStrPrint = "ที่|ยานพาหนะ|/ทำจริง|รหัสระบบ|25|26|27|28|29|30|31||" & VSP_NEW_LINE
      End If
      
   End If
   
   Call .AddTable(mStrFormat, "", mStrPrint, mCol)
   Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginLeft, .currentY) 'top line  of data
   
   
End With
   
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub


