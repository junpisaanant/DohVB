VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSF303"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements clsReport
Private Const MODULE_NAME As String = "clsRptEMSF303"
Private Const REPORT_NAME As String = "ใบสั่งการบริการหล่อลื่น"

Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mdteNow As Date
Private mCArrReport As CGrdArray


Private mCol() As Long

Private mPosX As Double 'X position for report title
Private mPrintArea As Double
Private mLineDiff As Double
Private mStartYofHeader As Double 'Y position begin of header
Private mStartYofHeader2 As Double
Private mStartYofPageNo As Double 'Y position of page no
Private mLastYofPage As Double 'Y position after print record each page

Private mblPrintLeftLine As Boolean

Private mBudgetEquipTypeDesc As String

Private Const CONST_DOC_STATUS_CLOSE = "ปิด"
Private Const CONST_DOC_STATUS_OPEN = "ยังไม่ปิด"
Private Const CONST_DOC_STATUS_NULL = ""

'/* Variable  for service E3_GetServiceOrder return

Private Const CONST_COL_COUNT = 17
Private Const CONST_ORDER = 0
Private Const CONST_DOH_NO = 1
Private Const CONST_SERVICE_CODE = 2
Private Const CONST_ORG_CODE_SCODE_RENT = 3
Private Const CONST_ORG_CODE_SCODE_OWNER = 4
Private Const CONST_METER_DEFINE = 5
Private Const CONST_METER_ACTUAL_TD = 6
Private Const CONST_DOC_STATUS = 7
Private Const CONST_OBSTACLE = 8

Private Const CONST_ORG_NAME_OWNER = 9
Private Const CONST_ORG_NAME_RENT = 10
Private Const CONST_SERVICE_ORDER_D_ID = 11
Private Const CONST_DOH_ID = 12
Private Const CONST_LUBRICATE_CYCLE = 13
Private Const CONST_ORG_ID_OWNER = 14
Private Const CONST_ORG_ID_RENT = 15
Private Const CONST_SERVICE_TABLE_ID = 16

Private mServiceOrderID As String
Private mOrgCode As String
Private mOrgName As String
Private mDocNO As String
Private mDocDate As String
Private mBudgetYear As String
Private mServiceType As String
Private mServiceTypeDesc As String
Private mOrderName As String
Private mDOHCarNo As String
Private mRecordCount As String






Private Sub Class_Initialize()
On Error GoTo ErrHandle
   
   mblnPrintHeader = True
   mblnNewPage = True
   mdteNow = Now
   
   mLineDiff = 324
   
   Set mCArrReport = New CGrdArray
   mCArrReport.init (CONST_COL_COUNT)
   
   If gCurrBudgetEquipType = gBudgetEquipType.Gov_Code Then
      mBudgetEquipTypeDesc = gBudgetEquipType.Gov_Desc
   ElseIf gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then
      mBudgetEquipTypeDesc = gBudgetEquipType.NonGov_Desc
   End If
   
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


Private Function Operate(blnPreview As Boolean, errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim pYOrderName As Double 'Y position of Order name
Dim page As Integer
Dim strFormat As String
Dim strprint As String
Dim keepY As Long
Dim tempMarginTop As Long
Dim tempMarginLeft As Long


   Operate = False
   If Not GetData(errcode) Then Exit Function
   
      
' /* Test Layout */
'   mCArrReport.Clear
'   Dim pData(0 To 16) As String
'   Dim j As Long
'   For i = 1 To 25
'      For j = 0 To 16
'         pData(j) = "xxx"
'      Next j
'   mCArrReport.Add (pData)
'   Next i
   
   
   mPosX = 6.35 * 1440 '8730
   
With mVSP
   .PaperSize = pprA4
   .Orientation = orPortrait
   .MarginLeft = G_MARGINLEFT
   .MarginRight = G_MARGINRIGHT
   .MarginTop = G_MARGINTOP
   .MarginBottom = G_MARGINBOTTOM
   .newlineSymbol = VSP_NEW_LINE
   .TableSep = VSP_TABLE_SEP
   
   
   mPrintArea = .PageWidth - .MarginLeft - .MarginRight
   
   .StartDoc (True)

   
   .TableBorder = tbNone    'tbColumns
   
  

   .FontName = G_FONTNAMEDETAIL
   .FontSize = 12 'G_FONTSIZEDETAIL
   .FontBold = G_FONTBOLDDETAIL
   
   mblPrintLeftLine = True
   
   For i = 1 To mCArrReport.ItemCount
      
      strFormat = "^!6|^!16|^!10|>!10|>!13|^!45" & VSP_NEW_LINE
      
      strprint = mCArrReport(i, CONST_ORDER) & "|" & _
                mCArrReport(i, CONST_DOH_NO) & "|" & _
                mCArrReport(i, CONST_SERVICE_CODE) & "|" & _
                mCArrReport(i, CONST_METER_DEFINE) & "|" & _
                mCArrReport(i, CONST_METER_ACTUAL_TD) & "|" & _
                mCArrReport(i, CONST_OBSTACLE) & VSP_NEW_LINE
      Call .AddTable(strFormat, "", strprint, mCol)

      mLastYofPage = .currentY

   Next i
   
   'size remark from /* to */  = 1944 twips
   If .currentY + 2200 > .PageHeight - .MarginBottom Then 'Check have space for print remark
      Call .NewPage
   End If
   .currentY = .PageHeight - .MarginBottom - 2200

   mblPrintLeftLine = False

   Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginLeft, .currentY) 'bottom line  of data

   '/* print column line of last page */
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 1, mStartYofHeader, .currentY)
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 2, mStartYofHeader, .currentY)
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 3, mStartYofHeader, .currentY)
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 4, mStartYofHeader2, .currentY)
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 5, mStartYofHeader2, .currentY)
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 6, mStartYofHeader, .currentY)
   Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 7, mStartYofHeader, .currentY)
    


   '/*
   .FontName = G_FONTNAMEBOTTOM
   .FontSize = G_FONTSIZEBOTTOM
   .FontBold = G_FONTBOLDBOTTOM
   .currentY = .currentY + mLineDiff 'line feed
   keepY = .currentY
   .TableBorder = tbNone
   .TextAlign = taLeftBottom
   .currentX = .MarginLeft
   .Text = "หมายเหตุ"

   .currentX = .MarginLeft
   .currentY = .currentY + mLineDiff
   .Text = "ต้นฉบับ  หัวหน้าหน่วยงานบริการหล่อลื่นส่งกลับยังผู้สั่งทันทีที่ทำงานเสร็จ"

   .currentX = .MarginLeft
   .currentY = .currentY + mLineDiff
   .Text = "สำเนาฉบับที่  1  หัวหน้าหน่วยบริการหล่อลื่น"
   
   
   .currentX = .MarginLeft
   .currentY = .currentY + mLineDiff
   .Text = "สำเนาฉบับที่  2  รส.ทล./ชขท."
   
   pYOrderName = .currentY

'   Call .DrawLine(4.7 * 1440, pYOrderName, .PageWidth - .MarginLeft, pYOrderName) 'under line of order name
'   .currentX = 6 * 1440
'   .currentY = pYOrderName + (mLineDiff / 2)
'   .Text = "ผู้สั่ง"
'   .currentX = 5.5 * 1440 '5 * 1440
'   .currentY = pYOrderName + (mLineDiff / 2) + mLineDiff
'' .Text = "หัวหน้างานสายบริการหล่อลื่นฝ่ายช่างกล แขวง/ศูนย์ฯ"
'   .Text = "หัวหน้าหน่วยบริการหล่อลื่น"

   tempMarginTop = .MarginTop
   tempMarginLeft = .MarginLeft
   .MarginLeft = 4 * 1440
   If Len(mOrderName) > 60 Then
      .currentY = keepY + mLineDiff
   Else
      .currentY = keepY + (2 * mLineDiff)
   End If
   strFormat = "<1|^5|>1" & VSP_NEW_LINE
   strprint = "ลงชื่อ|" & space(20) & "|ผู้สั่ง" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   Call .DrawLine(4.4 * 1440, .currentY - (mLineDiff / 3), 7.4 * 1440, .currentY - (mLineDiff / 3))  'under line of order name
   strFormat = "<1|^20|>1" & VSP_NEW_LINE
   If mOrderName <> "" Then
      strprint = "|( " & mOrderName & " )|" & VSP_NEW_LINE
   Else
      strprint = "(|" & mOrderName & "|)" & VSP_NEW_LINE
   End If
   Call .AddTable(strFormat, "", strprint, mCol)
   strprint = "|หัวหน้าหน่วยบริการหล่อลื่น|" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   .MarginTop = tempMarginTop
   .MarginLeft = tempMarginLeft

   .currentX = .MarginLeft
   .currentY = pYOrderName + mLineDiff
   .Text = "สำเนาฉบับที่  3  พัสดุแขวงฯ/สทล/ศูนย์ฯ"

   .currentX = .MarginLeft
   .currentY = pYOrderName + (mLineDiff * 2)
   .Text = "สำเนาฉบับที่  4  ผู้สั่ง"
   '*/
   
  
   .EndDoc
   
   
   For page = 1 To .PageCount
      .StartOverlay page
      '.currentY = (1 * 1440)
      .currentY = mStartYofPageNo
      .currentX = (7 * 1440)
      .FontName = G_FONTNAMEPAGEDATE
      .FontSize = G_FONTSIZEPAGEDATE
      .FontBold = G_FONTBOLDPAGEDATE
      .Text = .PageCount & " หน้า"
      
      .EndOverlay
   Next page
   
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


Private Function GetData(errcode As Long) As Boolean
On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim pData(0 To CONST_COL_COUNT - 1) As String

   Dim strStatus As String
   Dim strMeterT As String
   Dim strMeterD As String
   Dim i As Long
   Dim lngRow As Long

   GetData = False

   strServiceName = "E3_GetServiceOrder"

   lngSin = gSASc.SASDAlloc

   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", mParam("ORG_ID")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "DOC_NO", mParam("DOC_NO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", mParam("BUDGET_EQUIP_TYPE")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", mParam("SERVICE_OPTION")) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSASc, lngSout, , , True) Then GoTo BEFORE_EXIT
   

   'Get Report Header
   mServiceOrderID = SASDGetValue(gSASc, lngSout, "SERVICE_ORDER_ID")
   mOrgCode = Format_OrgAddress(SASDGetValue(gSASc, lngSout, "ORG_CODE_SCODE_ORDER"), True)
   mOrgName = SASDGetValue(gSASc, lngSout, "ORG_NAME")
   mDocNO = SASDGetValue(gSASc, lngSout, "DOC_NO")
   mDocDate = UserDateToThai(SASDGetValue(gSASc, lngSout, "DOC_DATE"), True)
   mBudgetYear = SASDGetValue(gSASc, lngSout, "BUDGED_YEAR")
   mServiceType = SASDGetValue(gSASc, lngSout, "SERVICE_TYPE")
   mServiceTypeDesc = GetServiceTypeDesc2(mServiceType)
   mOrderName = SASDGetValue(gSASc, lngSout, "ORDER_NAME")
   mDOHCarNo = SASDGetValue(gSASc, lngSout, "DOH_NO_CAR")
   If Len(mDOHCarNo) = gBudgetEquipType.Gov_DOH_NO_Lenght Then
      mDOHCarNo = FormatMask(mDOHCarNo, gConstMachineMask8)
   ElseIf Len(mDOHCarNo) = gBudgetEquipType.NonGov_DOH_NO_Lenght Then
      mDOHCarNo = FormatMask(mDOHCarNo, gConstMachineMask9)
   End If

   'Get Report Detail
   mRecordCount = val(gSASc.SASDGetValue(lngSout, "RECORD_COUNT"))

   For i = 1 To mRecordCount

      lngRow = i - 1

      pData(CONST_ORDER) = CStr(i)
      pData(CONST_DOH_ID) = SASDGetValue_Array(gSASc, lngSout, "DOH_ID", lngRow)
      pData(CONST_DOH_NO) = SASDGetValue_Array(gSASc, lngSout, "DOH_NO", lngRow)
      If Len(pData(CONST_DOH_NO)) = gBudgetEquipType.Gov_DOH_NO_Lenght Then
         pData(CONST_DOH_NO) = FormatMask(pData(CONST_DOH_NO), gConstMachineMask8)
      ElseIf Len(pData(CONST_DOH_NO)) = gBudgetEquipType.NonGov_DOH_NO_Lenght Then
         pData(CONST_DOH_NO) = FormatMask(pData(CONST_DOH_NO), gConstMachineMask9)
      End If
      pData(CONST_SERVICE_CODE) = SASDGetValue_Array(gSASc, lngSout, "SERVICE_CODE", lngRow)
      pData(CONST_METER_DEFINE) = SASDGetValue_Array(gSASc, lngSout, "METER_DEFINE", lngRow)

      strStatus = SASDGetValue_Array(gSASc, lngSout, "DOC_STATUS", lngRow)
      If strStatus = gReqStatus.Open Then
         pData(CONST_DOC_STATUS) = CONST_DOC_STATUS_OPEN
      ElseIf strStatus = gReqStatus.Close Then
         pData(CONST_DOC_STATUS) = CONST_DOC_STATUS_CLOSE
      Else
         pData(CONST_DOC_STATUS) = CONST_DOC_STATUS_NULL
      End If

      pData(CONST_OBSTACLE) = SASDGetValue_Array(gSASc, lngSout, "OBSTACLE", lngRow)
      pData(CONST_ORG_ID_OWNER) = SASDGetValue_Array(gSASc, lngSout, "ORG_ID_OWNER", lngRow)
      pData(CONST_ORG_CODE_SCODE_OWNER) = Format_OrgAddress(SASDGetValue_Array(gSASc, lngSout, "ORG_CODE_SCODE_OWNER", lngRow))
      pData(CONST_ORG_NAME_OWNER) = SASDGetValue_Array(gSASc, lngSout, "ORG_NAME_OWNER", lngRow)
      pData(CONST_ORG_ID_RENT) = SASDGetValue_Array(gSASc, lngSout, "ORG_ID_RENT", lngRow)
      pData(CONST_ORG_CODE_SCODE_RENT) = Format_OrgAddress(SASDGetValue_Array(gSASc, lngSout, "ORG_CODE_SCODE_RENT", lngRow))
      pData(CONST_ORG_NAME_RENT) = SASDGetValue_Array(gSASc, lngSout, "ORG_NAME_RENT", lngRow)

      pData(CONST_SERVICE_ORDER_D_ID) = SASDGetValue_Array(gSASc, lngSout, "SERVICE_ORDER_D_ID", lngRow)
      pData(CONST_LUBRICATE_CYCLE) = SASDGetValue_Array(gSASc, lngSout, "LUBRICATE_CYCLE", lngRow)
      pData(CONST_SERVICE_TABLE_ID) = SASDGetValue_Array(gSASc, lngSout, "SERVICE_TABLE_ID", lngRow)

      strMeterT = SASDGetValue_Array(gSASc, lngSout, "METER_ACTUAL_T", lngRow)
      strMeterD = SASDGetValue_Array(gSASc, lngSout, "METER_ACTUAL_D", lngRow)
      pData(CONST_METER_ACTUAL_TD) = FormatMeter(strMeterT, strMeterD)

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


Private Sub PrintHeader()
On Error GoTo ErrHandle
Dim strprint As String
Dim strFormat As String

   If Not mblnPrintHeader Then GoTo BEFORE_EXIT

With mVSP
   
   .FontName = G_FONTNAMEHEADER
   .FontSize = 12 'G_FONTSIZEHEADER
   .FontBold = G_FONTBOLDHEADER
   
   mStartYofHeader = .currentY
   
   Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginRight, .currentY) 'top line of header
   strFormat = "^!6|^!16|^!33|^!45" & VSP_NEW_LINE
   strprint = "||การบริการหล่อลื่น|||" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   strFormat = "^!6|^!16|^!10|^!10|^!13|^!45" & VSP_NEW_LINE
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 3, 5)
   
   mStartYofHeader2 = .currentY
   
   strprint = "ลำดับ|หมายเลขเครื่องจักร/||มิเตอร์|มิเตอร์|ให้ชี้แจงอุปสรรคโดยย่อ" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   strprint = "ที่|ยานพาหนะ|รหัสบริการ|ที่กำหนด|ที่ทำการบริการ|(อุบัติเหตุ,รอวัสดุ,รอตรวจสอบ,รอซ่อม ฯลฯ)" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   strprint = "|||กม./ชม./วัน|กม./ชม./วัน|" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
       
   Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginLeft, .currentY) 'top line  of data
   

   
End With
   
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub



Private Sub mVSP_EndPage()
On Error GoTo ErrHandle
Dim strFormat As String

'/* Print Left Line
With mVSP
   If mblPrintLeftLine = True Then
      strFormat = "^!6|^!16|^!10|>!10|>!13|^!45" & VSP_NEW_LINE
      Call DrawLineVerticalSpecial(mVSP, mCol, strFormat, 1, mStartYofHeader, mLastYofPage) 'left line  of header ,data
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
Dim LastY As Double
Dim strprint As String
Dim strFormat As String
Dim strTemp As String

   If Not mblnNewPage Then GoTo BEFORE_EXIT
   
With mVSP
   
   .FontName = G_FONTNAMETOP
   .FontSize = G_FONTSIZETOP
   .FontBold = G_FONTBOLDTOP
   LastY = .currentY
   strFormat = "<20|^60|<20" & VSP_NEW_LINE
   strprint = "|" & REPORT_NAME & "|" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   strFormat = "<20|^60|<!10|^!7|^3" & VSP_NEW_LINE
   .FontName = G_FONTNAMEPAGEDATE
   .FontSize = G_FONTSIZEPAGEDATE
   .FontBold = G_FONTBOLDPAGEDATE
   .currentY = LastY
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 4, 4)
   strprint = mBudgetEquipTypeDesc & "||พ.6-08|SD-5|" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 4, 4)
   
   strFormat = "<20|^60|<20" & VSP_NEW_LINE
   .FontName = G_FONTNAMETOP
   .FontSize = G_FONTSIZETOP
   .FontBold = G_FONTBOLDTOP
   LastY = .currentY
   If mServiceType = "B" Then
      strprint = "|" & "สำหรับ" & space$(1) & mServiceTypeDesc & space$(2) & mDOHCarNo & "|" & VSP_NEW_LINE
   Else
      strprint = "|" & "สำหรับ" & space$(1) & mServiceTypeDesc & "|" & VSP_NEW_LINE
   End If
   Call .AddTable(strFormat, "", strprint, mCol)
   
   .FontName = G_FONTNAMEPAGEDATE
   .FontSize = G_FONTSIZEPAGEDATE
   .FontBold = G_FONTBOLDPAGEDATE
   .currentY = LastY
   strprint = "||กรมทางหลวง" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   strprint = "||เริ่มใช้ 1 ก.พ. 2526" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   mStartYofPageNo = .currentY
   
   strFormat = "<40|<40|<20" & VSP_NEW_LINE
   strprint = "||หน้าที่" & space$(1) & mVSP.CurrentPage & space$(1) & "ของ" & space$(6) & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   strprint = "จาก" & space$(2) & mOrgCode & space$(2) & mOrgName & "|เลขที่" & space$(2) & mDocNO & "|สำเนาฉบับที่" & space$(2) & "" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   
   If mServiceType = "B" Then
      strprint = "ถึง" & space$(2) & mServiceTypeDesc & "|หมายเลขรถบริการ" & space$(2) & mDOHCarNo & "|วันที่" & space$(2) & mDocDate & VSP_NEW_LINE
   Else
      strprint = "ถึง" & space$(2) & mServiceTypeDesc & "||วันที่" & space$(2) & mDocDate & VSP_NEW_LINE
   End If
   Call .AddTable(strFormat, "", strprint, mCol)
     
   .currentY = .currentY + mLineDiff 'line feed
   
   PrintHeader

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



