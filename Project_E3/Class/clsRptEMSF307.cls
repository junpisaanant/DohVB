VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSF307"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements clsReport
Private Const MODULE_NAME As String = "clsRptEMSF307"
Private Const REPORT_NAME As String = "ตารางการบำรุงรักษาและบริการหล่อลื่น"

Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mdteNow As Date

Private mCArrPart As CGrdArray
Private mCArrEquip As CGrdArray
Private mCArrTool As CGrdArray
Private mCArrEngineer As CGrdArray
Private mCArrPetrol As CGrdArray

Private mTotalCost As Double

Private mCol() As Long

Private mLineDiff As Double

Private mBudgetEquipTypeDesc  As String

Private Const DETAIL_TYPE_EQUIPMENT_FLAG = "E"
Private Const DETAIL_TYPE_TOOL_FLAG = "T"

Private Const BOXCHECKYES = "þ"
Private Const BOXCHECKNO = "o"

Private Const BOXCHECKYES_VALUE = 1
Private Const BOXCHECKNO_VALUE = 0

Private Const MAX_PETROL = 20 '27


'/* variable for service E3_GetServiceTable return

Private Const CONST_EQ_COUNT = 3
Private Const CONST_EQ_SELECT = 0
Private Const CONST_EQ_DESC = 1
Private Const CONST_EQ_ID = 2

Private Const CONST_TOOL_COUNT = 3
Private Const CONST_TOOL_SELECT = 0
Private Const CONST_TOOL_DESC = 1
Private Const CONST_TOOL_ID = 2

Private Const CONST_PART_COUNT = 8
Private Const CONST_PART_ORDER = 0
Private Const CONST_PDOC_NO = 1
Private Const CONST_MAKE_CODE = 2
Private Const CONST_PART_CODE = 3
Private Const CONST_PART_NAME = 4
Private Const CONST_PART_TYPE_CODE = 5
Private Const CONST_UNIT_NAME = 6
Private Const CONST_QUANTITY = 7

Private Const CONST_ENG_COUNT = 8
Private Const CONST_ENG_ORDER = 0
Private Const CONST_CARD_ID = 1
Private Const CONST_FIRSTLAST_NAME = 2
Private Const CONST_HOUR = 3

Private Const CONST_FIRST_NAME = 4
Private Const CONST_LAST_NAME = 5
Private Const CONST_ENGINEER_ID = 6
Private Const CONST_UNIT_COST = 7

Private Const CONST_PETROL_COUNT = 5
Private Const CONST_PETROL_QUANTITY = 0
Private Const CONST_PETROL_DESC = 1
Private Const CONST_PETROL_CODE = 2
Private Const CONST_API_CODE = 3
Private Const CONST_SAE_CODE = 4


Private mMeterDefine As String
Private mMeterActual As String
Private mDohNo As String
Private mBudgetEquipType As String
Private mServiceOrderDocNo As String
Private mServiceCode As String
Private mDriverName As String
Private mDocDate As String
Private mServiceType As String
Private mDOHCar As String
Private mRemarkEQ As String
Private mRemarkTool As String
Private mRemark As String
Private mFlagForE4 As String
Private mServiceBossName As String
Private mCheckName1 As String
Private mCheckName2 As String
Private mCheckDateTime As String
Private mOrgCodeSCode As String
Private mOrgName As String
Private mOrgCodeSCodeOperate As String
Private mOrgNameOperate As String
Private mEQTypeName As String

Private mStartYPetrol As Double 'Y position of print petrol
Private mStartYHead As Double 'Y position of print Head
Private mStartYLeftContent As Double  'Y Position of ส่วนเครื่องจักร
Private mStartYSign As Double   'Y position of Sign Content
Private pStartYofRect As Double
Private mCurY As Double


Private Sub Class_Initialize()
On Error GoTo ErrHandle
   
   mblnPrintHeader = True
   mblnNewPage = True
   mdteNow = Now
   
   mLineDiff = 324
   
   Set mCArrEngineer = New CGrdArray
   Set mCArrEquip = New CGrdArray
   'Set mCArrPart = New CgrdArray
   Set mCArrTool = New CGrdArray
   Set mCArrPetrol = New CGrdArray
   
   mCArrEngineer.init (CONST_ENG_COUNT)
   mCArrEquip.init (CONST_EQ_COUNT)
   'mCArrPart.Init(CONST_PART_COUNT)
   mCArrTool.init (CONST_TOOL_COUNT)
   mCArrPetrol.init (CONST_PETROL_COUNT)
   
   mBudgetEquipTypeDesc = GetBudgetEquiptTypeDesc(gCurrBudgetEquipType)
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle

   Call ClearParam
   
   Set mCArrEngineer = Nothing
   Set mCArrEquip = Nothing
   Set mCArrPart = Nothing
   Set mCArrTool = Nothing
   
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

Private Function CheckBoxYesNO(pFlag As String) As String
On Error GoTo ErrHandle
   
   If pFlag = "Y" Then
      CheckBoxYesNO = BOXCHECKYES
   Else
      CheckBoxYesNO = BOXCHECKNO
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckBoxYesNO")
   err.Raise gErrhandler.LastErrNo, "CheckBoxYesNO", gErrhandler.LastErrMsg
End Function

Private Function GetData(errcode As Long) As Boolean
On Error GoTo ErrHandle
   Dim i As Long
   Dim j As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim lngRetCode As Long
   Dim lngCount As Long
   
   Dim strServiceName As String
   Dim pDataEquip() As String
   Dim pDataTool() As String
   Dim pDataPart() As String
   Dim pDataEng() As String
   Dim pDataPetrol() As String
   
   Dim pMeterDefineT As String
   Dim pMeterDefineD As String
   Dim pMeterActualT As String
   Dim pMeterActualD As String
   Dim strDetailType As String
   Dim strServiceDesc As String
   Dim strStatus As String
   Dim strServiceTableDetailID As String
   
   GetData = False
         
   strServiceName = "E3_GetServiceTable"
   
   mCArrEquip.Clear
   mCArrTool.Clear
'   mCArrPart.Clear
   mCArrEngineer.Clear
   
   
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_TABLE_ID", mParam("SERVICE_TABLE_ID")) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, lngSout, lngRetCode, , True) Then
      GoTo BEFORE_EXIT
   End If
   
   ReDim pDataEquip(CONST_EQ_COUNT - 1) As String
   ReDim pDataTool(CONST_TOOL_COUNT - 1) As String
   ReDim pDataPart(CONST_PART_COUNT - 1) As String
   ReDim pDataEng(CONST_ENG_COUNT - 1) As String
   ReDim pDataPetrol(CONST_PETROL_COUNT - 1) As String
   
'   mServiceOrderDetailID = gSASc.SASDGetValue(lngSout, "SERVICE_ORDER_D_ID")
'   mDohID = gSASc.SASDGetValue(lngSout, "DOH_ID")

   mBudgetEquipType = gSASc.SASDGetValue(lngSout, "BUDGET_EQUIP_TYPE")
   mEQTypeName = gSASc.SASDGetValue(lngSout, "EQ_TYPE_NAME")
   mDohNo = Format_Machine(gSASc.SASDGetValue(lngSout, "DOH_NO"), True)
   mServiceOrderDocNo = gSASc.SASDGetValue(lngSout, "SERVICE_ORDER_DOC_NO")
   mServiceType = GetServiceTypeDesc2(gSASc.SASDGetValue(lngSout, "SERVICE_TYPE"))
   If gSASc.SASDGetValue(lngSout, "DOH_NO_CAR") <> "" Then
      mDOHCar = Format_Machine(gSASc.SASDGetValue(lngSout, "DOH_NO_CAR"), True)
   End If
   mDriverName = gSASc.SASDGetValue(lngSout, "DRIVER_NAME")
   
   
   
   pMeterDefineT = gSASc.SASDGetValue(lngSout, "METER_DEFINE")
   pMeterDefineD = gSASc.SASDGetValue(lngSout, "METER_DEFINE_D")
   If Len(pMeterDefineD) > 0 And pMeterDefineT <> pMeterDefineD Then
      mMeterDefine = FormatMeter(Format(pMeterDefineT, "#,##0"), Format(pMeterDefineD, "#,##0"))
   Else
      mMeterDefine = Format(pMeterDefineT, "#,##0")
   End If
   
   mServiceCode = gSASc.SASDGetValue(lngSout, "SERVICE_CODE")
   mDocDate = UserDateToThai(gSASc.SASDGetValue(lngSout, "DOC_DATE"), True)
   mOrgCodeSCodeOperate = Format_OrgAddress(gSASc.SASDGetValue(lngSout, "ORG_CODE_SCODE_OPERATE"), True)
   mOrgNameOperate = gSASc.SASDGetValue(lngSout, "ORG_NAME_OPERATE")
   mOrgCodeSCode = Format_OrgAddress(gSASc.SASDGetValue(lngSout, "ORG_CODE_SCODE"), True)
   mOrgName = gSASc.SASDGetValue(lngSout, "ORG_NAME")
   
   pMeterActualT = gSASc.SASDGetValue(lngSout, "METER_ACTUAL_T")
   pMeterActualD = gSASc.SASDGetValue(lngSout, "METER_ACTUAL_D")
   If Len(pMeterActualD) > 0 And pMeterActualT <> pMeterActualD Then
      mMeterActual = "(" & Format(pMeterActualD, "#,##0") & ")" & Format(pMeterActualT, "#,##0")
   Else
      mMeterActual = Format(pMeterActualT, "#,##0")
   End If
   
   mRemarkEQ = gSASc.SASDGetValue(lngSout, "REMARK_EQ")
   mRemarkTool = gSASc.SASDGetValue(lngSout, "REMARK_TOOL")
   mRemark = gSASc.SASDGetValue(lngSout, "REMARK")
   
   
   mFlagForE4 = gSASc.SASDGetValue(lngSout, "FLAG_FOR_E4")
   mServiceBossName = gSASc.SASDGetValue(lngSout, "SERVICE_BOSS_NAME")
'   chkDocStatus.Value = IIf(gSASc.SASDGetValue(lngSout, "DOC_STATUS") = gReqStatus.Close, 1, 0)
   mCheckDateTime = UserDateToThai(gSASc.SASDGetValue(lngSout, "CHECK_DATETIME"))
   mCheckName1 = gSASc.SASDGetValue(lngSout, "CHECK_NAME1")
   mCheckName2 = gSASc.SASDGetValue(lngSout, "CHECK_NAME2")
   
   
   lngCount = val(gSASc.SASDGetValue(lngSout, "RECORD_COUNT_N"))
   For i = 1 To lngCount
      
      lngRow = i - 1
         
      strDetailType = SASDGetValue_Array(gSASc, lngSout, "DETAIL_TYPE", lngRow)
      strServiceDesc = SASDGetValue_Array(gSASc, lngSout, "SERVICE_DESC", lngRow)
      strServiceTableDetailID = SASDGetValue_Array(gSASc, lngSout, "SERVICE_TABLE_D_ID", lngRow)
      strStatus = SASDGetValue_Array(gSASc, lngSout, "STATUS", lngRow)
      
      If strDetailType = DETAIL_TYPE_EQUIPMENT_FLAG Then
         pDataEquip(CONST_EQ_SELECT) = strStatus
         pDataEquip(CONST_EQ_DESC) = strServiceDesc
         pDataEquip(CONST_EQ_ID) = strServiceTableDetailID
         If Not mCArrEquip.Add(pDataEquip) Then
            GoTo BEFORE_EXIT
         End If
      Else
         pDataTool(CONST_TOOL_SELECT) = strStatus
         pDataTool(CONST_TOOL_DESC) = strServiceDesc
         pDataTool(CONST_TOOL_ID) = strServiceTableDetailID
         If Not mCArrTool.Add(pDataTool) Then
            GoTo BEFORE_EXIT
         End If
      End If

   Next i
   
'   lngCount = val(gSASc.SASDGetValue(lngSout, "RECORD_COUNT_P"))
'   For i = 1 To lngCount
'
'      lngRow = i - 1
'
'      pDataPart(CONST_PART_ORDER) = CStr(i)
'      pDataPart(CONST_PDOC_NO) = SASDGetValue_Array(gSASc, lngSout, "PDOC_NO", lngRow)
'      pDataPart(CONST_MAKE_CODE) = SASDGetValue_Array(gSASc, lngSout, "MAKE_CODE", lngRow)
'      pDataPart(CONST_PART_CODE) = SASDGetValue_Array(gSASc, lngSout, "PART_CODE", lngRow)
'      pDataPart(CONST_PART_NAME) = SASDGetValue_Array(gSASc, lngSout, "PART_NAME", lngRow)
'      pDataPart(CONST_PART_TYPE_CODE) = SASDGetValue_Array(gSASc, lngSout, "PART_TYPE_CODE", lngRow)
'      pDataPart(CONST_UNIT_NAME) = SASDGetValue_Array(gSASc, lngSout, "UNIT_NAME", lngRow)
'      pDataPart(CONST_QUANTITY) = SASDGetValue_Array(gSASc, lngSout, "QUANTITY", lngRow)
'
'      If Not mCArrayPart.Add(pDataPart) Then
'         GoTo BEFORE_EXIT
'      End If
'
'   Next i
   
   lngCount = val(gSASc.SASDGetValue(lngSout, "RECORD_COUNT_M"))
   For i = 1 To lngCount

      lngRow = i - 1
      
      pDataEng(CONST_ENG_ORDER) = CStr(i)
      pDataEng(CONST_CARD_ID) = FormatMask(SASDGetValue_Array(gSASc, lngSout, "CARD_ID", lngRow), gConstCardIDMask)
      pDataEng(CONST_FIRST_NAME) = SASDGetValue_Array(gSASc, lngSout, "FIRSTNAME", lngRow)
      pDataEng(CONST_LAST_NAME) = SASDGetValue_Array(gSASc, lngSout, "LASTNAME", lngRow)
      pDataEng(CONST_FIRSTLAST_NAME) = pDataEng(CONST_FIRST_NAME) & " " & pDataEng(CONST_LAST_NAME)
      pDataEng(CONST_HOUR) = SASDGetValue_Array(gSASc, lngSout, "MAN_HOUR", lngRow)
      pDataEng(CONST_ENGINEER_ID) = SASDGetValue_Array(gSASc, lngSout, "ENGINEER_ID", lngRow)
      pDataEng(CONST_UNIT_COST) = SASDGetValue_Array(gSASc, lngSout, "UNIT_COST", lngRow)

      If Not mCArrEngineer.Add(pDataEng) Then
         GoTo BEFORE_EXIT
      End If
      
      
      mTotalCost = mTotalCost + (val(Format(pDataEng(CONST_HOUR), "###0.00")) * val(Format(pDataEng(CONST_UNIT_COST), "###0.00")))
      
   Next i
   
         
   lngCount = val(gSASc.SASDGetValue(lngSout, "RECORD_COUNT_Q"))
   For i = 1 To lngCount

      lngRow = i - 1
      
      pDataPetrol(CONST_PETROL_QUANTITY) = Format_PetrolQuantity(SASDGetValue_Array(gSASc, lngSout, "PETROL_QUANTITY", lngRow))
      pDataPetrol(CONST_PETROL_DESC) = SASDGetValue_Array(gSASc, lngSout, "PETROL_GRADE_DESC", lngRow)
      pDataPetrol(CONST_PETROL_CODE) = SASDGetValue_Array(gSASc, lngSout, "PETROL_GRADE_CODE", lngRow)
      pDataPetrol(CONST_API_CODE) = SASDGetValue_Array(gSASc, lngSout, "API_CODE", lngRow)
      pDataPetrol(CONST_SAE_CODE) = SASDGetValue_Array(gSASc, lngSout, "SAE_CODE", lngRow)

      If Not mCArrPetrol.Add(pDataPetrol) Then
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
Dim strprint As String
Dim strFormat As String

Dim pStartYofRectNewPage As Double
Dim pTmpY As Double
Dim i As Long
Dim strTemp As String
Dim curPage As Integer
Dim TextHeight As Double
Dim iPetrolCount As Integer

   Operate = False
   
   If Not GetData(errcode) Then GoTo BEFORE_EXIT
   
With mVSP
   .PaperSize = pprA4
   .Orientation = orPortrait
   .MarginLeft = G_MARGINLEFT
   .MarginRight = G_MARGINRIGHT
   .MarginTop = G_MARGINTOP
   .MarginBottom = G_MARGINBOTTOM
   .newlineSymbol = VSP_NEW_LINE
   .TableSep = VSP_TABLE_SEP
   .StartDoc (True)
   
   .FontName = G_FONTNAMEDETAIL
   .FontSize = 12 'G_FONTSIZEDETAIL
   .FontBold = G_FONTBOLDDETAIL
   
   
   '/* Print Equiptment
   .FontUnderline = True
   strprint = "|ส่วนเครื่องจักร|" & VSP_NEW_LINE
   strFormat = "<3|<77|<20" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   .FontUnderline = False
   
   For i = 1 To mCArrEquip.ItemCount
   
      strFormat = "<3|<77|<3|<17" & VSP_NEW_LINE
      strprint = CheckBoxYesNO(mCArrEquip(i, 0)) & "|" & mCArrEquip(i, 1) & "||" & VSP_NEW_LINE
      
      TextHeight = 0
      Call CalTable(mVSP, mCol, strFormat, strprint, TextHeight)
      If .currentY + (TextHeight * 2) > .PageHeight - .MarginBottom Then
         .NewPage
      End If
      
      .StartTable
      Call .AddTable(strFormat, "", strprint, mCol)
      Call .TableCell("Wingdings", tcFontName, 1, 1)
      .EndTable

   
   Next i
   
   .FontUnderline = True
   strFormat = "<3|<2|<65|<30" & VSP_NEW_LINE
   strprint = "||บริการเพิ่มเติมส่วนเครื่องจักร|" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   .FontUnderline = False

   strprint = "||" & mRemarkEQ & "||" & VSP_NEW_LINE

   Call .AddTable(strFormat, "", strprint, mCol)
   
   
   '/* Print Tool
   .FontUnderline = True
   strprint = "|ส่วนอุปกรณ์|" & VSP_NEW_LINE
   strFormat = "<3|<77|<20" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   .FontUnderline = False
   
   For i = 1 To mCArrTool.ItemCount
      strFormat = "<3|<77|<3|<17" & VSP_NEW_LINE
      strprint = CheckBoxYesNO(mCArrTool(i, 0)) & "|" & mCArrTool(i, 1) & "||" & VSP_NEW_LINE
      
      TextHeight = 0
      Call CalTable(mVSP, mCol, strFormat, strprint, TextHeight)
      If .currentY + (TextHeight * 2) > .PageHeight - .MarginBottom Then
         .NewPage
      End If
      
      .StartTable
      Call .AddTable(strFormat, "", strprint, mCol)
      Call .TableCell("Wingdings", tcFontName, 1, 1)
      .EndTable
   Next i
   
   .FontUnderline = True
   strFormat = "<3|<2|<65|<30" & VSP_NEW_LINE
   strprint = "||บริการเพิ่มเติมส่วนอุปกรณ์|" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   .FontUnderline = False
   

   strprint = "||" & mRemarkTool & "||" & VSP_NEW_LINE

   Call .AddTable(strFormat, "", strprint, mCol)
   
   '/* Print Petrol
   .currentY = mStartYPetrol
   
   strprint = "||น้ำมันหล่อลื่น" & VSP_NEW_LINE
   strFormat = "<3|<!70|<!27" & VSP_NEW_LINE
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 3, 3)
   Call .AddTable(strFormat, "", strprint, mCol)
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 3, 3)
   
   strFormat = "<3|<70|>7|<!20" & VSP_NEW_LINE
   iPetrolCount = 0
   For i = 1 To mCArrPetrol.ItemCount   'MAX_PETROL
      If Len(mCArrPetrol(i, CONST_PETROL_QUANTITY)) <> 0 Then
         pStartYofRect = .currentY
         curPage = .CurrentPage
         
         'Calculate Table [PETROL]
         TextHeight = 0
         strprint = "||" & "" & "|" & mCArrPetrol(i, CONST_API_CODE) & VSP_NEW_LINE
         Call CalculateTable(strFormat, strprint, TextHeight)
         strprint = "||" & "" & "|" & mCArrPetrol(i, CONST_SAE_CODE) & VSP_NEW_LINE
         Call CalculateTable(strFormat, strprint, TextHeight)
         
         If .currentY + TextHeight > .PageHeight - .MarginBottom Then
            Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 3, 4)
            .NewPage
            strFormat = "<3|<!70|<!27" & VSP_NEW_LINE
            strprint = "||น้ำมันหล่อลื่น" & VSP_NEW_LINE
            Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 3, 3)
            Call .AddTable(strFormat, "", strprint, mCol)
            Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 3, 3)
            
         End If
         'End Calculate Table [PETROL]
         
         strFormat = "<3|<70|>7|<!20" & VSP_NEW_LINE
         strprint = "||" & "" & "|" & mCArrPetrol(i, CONST_API_CODE) & VSP_NEW_LINE
         Call .AddTable(strFormat, "", strprint, mCol)
         
         pTmpY = .currentY
         .currentY = .currentY - 150
         strprint = "||" & mCArrPetrol(i, CONST_PETROL_QUANTITY) & "|" & VSP_NEW_LINE
         Call .AddTable(strFormat, "", strprint, mCol)
         .currentY = pTmpY
         
         strprint = "||" & "" & "|" & mCArrPetrol(i, CONST_SAE_CODE) & VSP_NEW_LINE
         Call .AddTable(strFormat, "", strprint, mCol)
         Call DrawRectangle(mVSP, mCol, strFormat, pStartYofRect, .currentY, 3)
         iPetrolCount = iPetrolCount + 1
      End If
   Next i
   
   If iPetrolCount = 0 Then
      strprint = "|||" & VSP_NEW_LINE
      pStartYofRect = .currentY
      Call .AddTable(strFormat, "", strprint, mCol)
      Call .AddTable(strFormat, "", strprint, mCol)
      Call DrawRectangle(mVSP, mCol, strFormat, pStartYofRect, .currentY, 3)
   End If
   
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 3, 4)

   .currentY = .currentY + 100
   
   'Calculate Table if exceed page size [SIGN]
   TextHeight = 0
   
   strFormat = "<3|<!70|<12|<3|<!12" & VSP_NEW_LINE
   strprint = "||ข้อเสนอแนะ|" & CheckBoxYesNO(mFlagForE4) & "|" & "แจ้งซ่อมบำรุง" & VSP_NEW_LINE
   Call CalculateTable(strFormat, strprint, TextHeight)
   
   strFormat = "<3|<!70|<!27" & VSP_NEW_LINE
   strprint = "||" & "  " & mRemark & VSP_NEW_LINE
   Call CalculateTable(strFormat, strprint, TextHeight)
   
   strprint = "||" & VSP_NEW_LINE
   Call CalculateTable(strFormat, strprint, TextHeight)
   Call CalculateTable(strFormat, strprint, TextHeight)
   
   strFormat = "<3|<70|^1|^25|^1" & VSP_NEW_LINE
   If mServiceBossName <> "" Then
      strprint = "||" & "|(" & mServiceBossName & ")|" & VSP_NEW_LINE
   Else
      strprint = "||" & "(|" & mServiceBossName & "|)" & VSP_NEW_LINE
   End If
   Call CalculateTable(strFormat, strprint, TextHeight)
   
   strprint = "|||" & "หัวหน้าหน่วยบริการหล่อลื่น" & "|" & VSP_NEW_LINE
   Call CalculateTable(strFormat, strprint, TextHeight)
   
   strFormat = "<3|<70|<27" & VSP_NEW_LINE
   strprint = "||" & "ตรวจสอบและลงนาม" & VSP_NEW_LINE
   Call CalculateTable(strFormat, strprint, TextHeight)
   
   strprint = "||" & VSP_NEW_LINE
   Call CalculateTable(strFormat, strprint, TextHeight)
   Call CalculateTable(strFormat, strprint, TextHeight)
   
   strFormat = "<3|<70|^1|^25|^1" & VSP_NEW_LINE
   If mCheckName1 <> "" Then
      strprint = "||" & "|(" & mCheckName1 & ")|" & VSP_NEW_LINE
   Else
      strprint = "||" & "(|" & mCheckName1 & "|)" & VSP_NEW_LINE
   End If
   Call CalculateTable(strFormat, strprint, TextHeight)
   
   strprint = "|||" & "ผอ.ขท./ช่างผู้ควบคุม" & "|" & VSP_NEW_LINE
   Call CalculateTable(strFormat, strprint, TextHeight)
   
   strprint = "||||" & VSP_NEW_LINE
   Call CalculateTable(strFormat, strprint, TextHeight)
   Call CalculateTable(strFormat, strprint, TextHeight)
   
   If mCheckName2 <> "" Then
      strprint = "||" & "|(" & mCheckName2 & ")|" & VSP_NEW_LINE
   Else
      strprint = "||" & "(|" & mCheckName2 & "|)" & VSP_NEW_LINE
   End If
   Call CalculateTable(strFormat, strprint, TextHeight)
   
   strprint = "|||" & "PS/FDR" & "|" & VSP_NEW_LINE
   Call CalculateTable(strFormat, strprint, TextHeight)
   
   If Len(mCheckDateTime) > 0 Then
      strprint = "|||วันที่ " & val(mID(mCheckDateTime, 1, 2)) & " เดือน" & space$(2) & ShortMonthTH(val(mID(mCheckDateTime, 4, 5))) & " พ.ศ." & space$(2) & Right$(mCheckDateTime, 4) & "|" & VSP_NEW_LINE
   Else
      strprint = "|||วันที่ " & space$(5) & " เดือน" & space$(2) & space$(10) & " พ.ศ." & space$(5) & "|" & VSP_NEW_LINE
   End If
   Call CalculateTable(strFormat, strprint, TextHeight)
   
   If .currentY + TextHeight > .PageHeight - .MarginBottom Then
      mStartYSign = mStartYPetrol
      .NewPage
   Else
      mStartYSign = .currentY
   End If
   'End Calculate Table [SIGN]
   
   'ข้อเสนอแนะ + ตรวจสอบและลงนาม
   .currentY = mStartYSign
   
   strFormat = "<3|<!70|<!27" & VSP_NEW_LINE
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 3, 3)
   
   strprint = "||ข้อเสนอแนะ|" & CheckBoxYesNO(mFlagForE4) & "|" & "แจ้งซ่อมบำรุง" & VSP_NEW_LINE
   strFormat = "<3|<!70|<12|<3|<!12" & VSP_NEW_LINE
   .StartTable
      Call .AddTable(strFormat, "", strprint, mCol)
      Call .TableCell("Wingdings", tcFontName, 1, 4)
   .EndTable

'   .currentY = .currentY + 50 '100

   strFormat = "<3|<!70|<!27" & VSP_NEW_LINE
   strprint = "||" & "  " & mRemark & VSP_NEW_LINE
   Call .AddTable_MAdj(strFormat, strprint, mCol, "1|1|0.96")
   
   strprint = "||" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   Call .AddTable(strFormat, "", strprint, mCol)
   
   strFormat = "<3|<!70|^3|^21|^!3" & VSP_NEW_LINE
   If mServiceBossName <> "" Then
      strprint = "||" & " |(" & mServiceBossName & ")| " & VSP_NEW_LINE
   Else
      strprint = "||" & " (|" & mServiceBossName & "|) " & VSP_NEW_LINE
   End If
   Call .AddTable(strFormat, "", strprint, mCol)

   strprint = "|||" & "หัวหน้าหน่วยบริการหล่อลื่น" & "|" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)

   strFormat = "<3|<!70|<!27" & VSP_NEW_LINE
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 3, 3)

'   .currentY = .currentY + 100

   strprint = "||" & "ตรวจสอบและลงนาม" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)


   strprint = "||" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   Call .AddTable(strFormat, "", strprint, mCol)

   strFormat = "<3|<!70|^3|^21|^!3" & VSP_NEW_LINE
   If mCheckName1 <> "" Then
      strprint = "||" & "|(" & mCheckName1 & ")|" & VSP_NEW_LINE
   Else
      strprint = "||" & "(|" & mCheckName1 & "|)" & VSP_NEW_LINE
   End If
   Call .AddTable(strFormat, "", strprint, mCol)

   strprint = "|||" & "ผอ.ขท./ช่างผู้ควบคุม" & "|" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)


   strprint = "||||" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   Call .AddTable(strFormat, "", strprint, mCol)

   If mCheckName2 <> "" Then
      strprint = "||" & "|(" & mCheckName2 & ")|" & VSP_NEW_LINE
   Else
      strprint = "||" & "(|" & mCheckName2 & "|)" & VSP_NEW_LINE
   End If
   Call .AddTable(strFormat, "", strprint, mCol)

   strprint = "|||" & "PS/FDR" & "|" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)



   If Len(mCheckDateTime) > 0 Then
      strTemp = "|||วันที่ " & val(mID(mCheckDateTime, 1, 2)) & " เดือน" & space$(2) & ShortMonthTH(val(mID(mCheckDateTime, 4, 5))) & " พ.ศ." & space$(2) & Right$(mCheckDateTime, 4) & "|" & VSP_NEW_LINE
   Else
      strTemp = "|||วันที่ " & space$(5) & " เดือน" & space$(2) & space$(10) & " พ.ศ." & space$(5) & "|" & VSP_NEW_LINE
   End If
   Call .AddTable(strFormat, "", strTemp, mCol)
   
   strFormat = "<3|<70|<27" & VSP_NEW_LINE
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 3, 3)
   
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


Private Sub PrintHeader()
On Error GoTo ErrHandle

   If Not mblnPrintHeader Then GoTo BEFORE_EXIT

    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub



Private Sub mVSP_NewPage()
On Error GoTo ErrHandle
Dim strTemp As String
Dim strFormat As String
Dim strprint As String
Dim pFontUnderLine As Boolean
Dim pFontName As String
Dim pFontSize As Integer
Dim pFontBold As Boolean
Dim mStartYEngineer As Double
Dim cntEngineer As Integer
Dim i As Integer

   If Not mblnNewPage Then GoTo BEFORE_EXIT

With mVSP
   
   pFontUnderLine = .FontUnderline
   pFontName = .FontName
   pFontSize = .FontSize
   pFontBold = .FontBold
   
   .FontUnderline = False
   
   .FontName = G_FONTNAMETOP
   .FontSize = G_FONTSIZETOP
   .FontBold = G_FONTBOLDTOP

   mCurY = .currentY
   strFormat = "<9|^82|<9" & VSP_NEW_LINE
   strprint = "|" & REPORT_NAME & "|" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   .FontName = G_FONTNAMEPAGEDATE
   .FontSize = 12 'G_FONTSIZEPAGEDATE
   .FontBold = G_FONTBOLDPAGEDATE
   
   .currentY = mCurY
   strFormat = "<18|^73|<9" & VSP_NEW_LINE
   strprint = mBudgetEquipTypeDesc & "||" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)


   .currentY = .currentY + mLineDiff  'line feed

   mStartYHead = .currentY
   pStartYofRect = mStartYPetrol

   Call .DrawLine(.MarginLeft, .currentY, .PageWidth - .MarginLeft, .currentY) 'top line  of Head


   strFormat = "<39|<21|<!13|<!27" & VSP_NEW_LINE
   strprint = "อ้างอิงเอกสาร พ.6-08 เลขที่" & space$(1) & mServiceOrderDocNo & "||ศูนย์เครื่องจักรกล" & space$(1) & mOrgCodeSCode & "|หน่วยบริการ" & space$(1) & mServiceType & space$(1) & mDOHCar & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)

   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 4, 4)

   strFormat = "<39|<21|<!13|<!20|>!7" & VSP_NEW_LINE
   strprint = "ประเภทเครื่องจักรกล" & space$(1) & mEQTypeName & "|" & "กำหนดบริการ" & space$(1) & mMeterDefine & "|สถานที่" & space$(1) & mOrgCodeSCodeOperate & "|พนักงานหล่อลื่น" & "|" & "ชั่วโมง" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   mStartYEngineer = .currentY    'ตำแหน่ง Y เริ่มพิมพ์ พนักงานหล่อลื่น
   
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 4, 5)

   strFormat = "<39|<21|<!13|<!20|>!7" & VSP_NEW_LINE
   strprint = "หมายเลขเครื่องจักรกล" & space$(1) & mDohNo & "|" & "มิเตอร์" & space$(1) & mMeterActual & "|วันที่" & space$(1) & mDocDate & "||" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)


   '           "<39|<21|<!13|<!20|>!7;"
   strFormat = "<39|<!34    |<!20|>!7" & VSP_NEW_LINE
   strprint = "รหัสบริการ" & space$(1) & mServiceCode & "|" & "พ.ขับ/พ.ควบคุม" & space$(1) & mDriverName & "||" & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   
   Call .FreeLine
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 1, 2) 'bottom line  of Head
   Call .DrawLine(.MarginLeft, .currentY, .MarginLeft, mStartYHead)   'left line  of Head
   
   mStartYLeftContent = .currentY
   
   'พนักงานหล่อลื่น
   If mCArrEngineer.ItemCount > 0 Then
      .currentY = mStartYEngineer
      cntEngineer = 0
      For i = 1 To mCArrEngineer.ItemCount
         strprint = "||" & i & "." & space$(1) & mCArrEngineer(i, CONST_FIRSTLAST_NAME) & "|" & mCArrEngineer(i, CONST_HOUR) & VSP_NEW_LINE
         Call .AddTable(strFormat, "", strprint, mCol)
         cntEngineer = cntEngineer + 1
      Next i
      If cntEngineer < 3 Then
         For i = cntEngineer To 2
            strprint = "|||" & VSP_NEW_LINE
            Call .AddTable(strFormat, "", strprint, mCol)
         Next i
      End If
      Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 3, 4)
   Else
      .currentY = mStartYEngineer
      For i = 1 To 3
         strprint = "|||" & VSP_NEW_LINE
         Call .AddTable(strFormat, "", strprint, mCol)
      Next i
      Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 3, 4)
   End If
   
   strFormat = "<39|<!34    |<!10|>!17" & VSP_NEW_LINE
   strprint = "|" & "|รวมค่าแรง|" & Format(mTotalCost, "#,##0.00") & VSP_NEW_LINE
   Call .AddTable(strFormat, "", strprint, mCol)
   Call DrawLineHorizonSpecial(mVSP, mCol, strFormat, 3, 4)

   .currentY = .currentY + (mLineDiff / 2)
   
   mStartYPetrol = .currentY

   Call PrintHeader
   
   'Left Content  Position
   .currentY = mStartYLeftContent
   Call .FreeLine
   
   .FontUnderline = pFontUnderLine
   .FontName = pFontName
   .FontSize = pFontSize
   .FontBold = pFontBold
   
   
   
End With

   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub

Private Sub CalculateTable(ByVal strFormat As String, ByVal strprint As String, ByRef TextHeight As Double)
On Error GoTo ErrHandle
   
   With mVSP
      .CalcTable = VSP_CalTable(strFormat, .PageWidth - .MarginLeft - .MarginRight, mCol, VSP_NEW_LINE) & strprint

      TextHeight = TextHeight + .TextHei
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalculateTable")
   err.Raise gErrhandler.LastErrNo, "CalculateTable", gErrhandler.LastErrMsg
End Sub
